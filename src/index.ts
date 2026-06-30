import { FastMCP } from "fastmcp";
import { z } from "zod";
import { execFileSync } from "child_process";
import { writeFileSync, unlinkSync } from "fs";
import { tmpdir } from "os";
import { join } from "path";

const mcp = new FastMCP({
  name: "power-automate-mcp",
  version: "1.0.0",
});

// --- API constants -----------------------------------------------------------
// Power Automate is NOT on Microsoft Graph. It lives on the Power Platform APIs,
// which are two different token audiences ("resources"):
//   - BAP  (api.bap.microsoft.com)  -> environments admin
//   - Flow (service.flow.microsoft.com) -> flows, runs, connections
// The Azure CLI can mint tokens for both because we authorize as ourselves acting
// on our OWN flows. All calls MUST go through `az rest` (it is CAE / conditional
// access aware -- a raw bearer token gets 401'd on locked-down tenants).
const BAP_RESOURCE = "https://api.bap.microsoft.com/";
const FLOW_RESOURCE = "https://service.flow.microsoft.com/";
const BAP_API = "https://api.bap.microsoft.com";
const FLOW_API = "https://api.flow.microsoft.com";
const BAP_API_VERSION = "2020-06-01";
const FLOW_API_VERSION = "2016-11-01";

// Optional default environment so flow tools can be called without repeating the
// (long) environment id every time. Discover ids with `list-environments`.
const DEFAULT_ENV = process.env.POWER_AUTOMATE_ENV || "";

// --- az rest helper ----------------------------------------------------------
// Calls the Azure CLI via execFileSync with an ARGUMENT ARRAY (no shell), so
// values like the URL never go through cmd.exe / sh -- this removes the shell
// quoting and command-injection surface entirely (`&`, `"`, `|`, `>` etc. in a
// URL or id are passed verbatim as a single argv entry). The request body still
// goes via a temp file referenced with `@file`, which keeps large/freeform JSON
// off the command line altogether.
function azRest(
  method: string,
  url: string,
  resource: string,
  body?: unknown,
): string {
  const args = ["rest", "--method", method, "--url", url, "--resource", resource];
  let tmpFile: string | undefined;
  if (body !== undefined) {
    tmpFile = join(tmpdir(), `pa-mcp-${process.pid}-${counter()}.json`);
    writeFileSync(tmpFile, JSON.stringify(body));
    args.push("--body", `@${tmpFile}`);
    args.push("--headers", "Content-Type=application/json");
  }
  try {
    return execFileSync("az", args, {
      encoding: "utf-8",
      maxBuffer: 50 * 1024 * 1024,
      // On Windows `az` is a batch script (az.cmd) that CreateProcess cannot run
      // directly, so a shell is required. With shell:true Node DOES build a
      // command line from these args, so the argv array alone is not a hard
      // injection barrier here -- the guarantee comes from assertSafeId() below,
      // which rejects any identifier containing shell metacharacters before it
      // ever reaches a URL. On non-Windows, az is directly executable and runs
      // with no shell at all.
      shell: process.platform === "win32",
    });
  } catch (error) {
    throw new Error(`az rest failed: ${(error as Error).message}`);
  } finally {
    if (tmpFile) {
      try {
        unlinkSync(tmpFile);
      } catch {
        /* best effort */
      }
    }
  }
}

// Monotonic counter for temp-file names (Date.now()/Math.random() are avoided so
// concurrent calls in the same millisecond never collide).
let _counter = 0;
function counter(): number {
  return _counter++;
}

// Every value that gets interpolated into an az rest URL (environment ids, flow
// GUIDs, run ids, action and trigger names) must match this conservative charset.
// Real Power Platform ids are GUIDs or names like "Default-<guid>" / "manual" /
// "Recurrence", so this never rejects a legitimate value -- but it does reject
// anything carrying shell metacharacters (`& | > " ' ; $` etc.), which is what
// closes the injection path on platforms where `az` must run via a shell.
const SAFE_ID = /^[A-Za-z0-9._-]+$/;
function assertSafeId(kind: string, value: string): string {
  if (!SAFE_ID.test(value)) {
    throw new Error(
      `Invalid ${kind} '${value}': only letters, digits, '.', '_' and '-' are allowed.`,
    );
  }
  return value;
}

function resolveEnv(env?: string): string {
  const resolved = env || DEFAULT_ENV;
  if (!resolved) {
    throw new Error(
      "No environment id. Pass `environment`, or set POWER_AUTOMATE_ENV. " +
        "Use `list-environments` to discover ids.",
    );
  }
  return assertSafeId("environment", resolved);
}

function flowsBase(env: string): string {
  return `${FLOW_API}/providers/Microsoft.ProcessSimple/environments/${env}/flows`;
}

// =============================================================================
// Environments (BAP)
// =============================================================================
mcp.addTool({
  name: "list-environments",
  description:
    "List all Power Platform environments you can access (id, display name, " +
    "isDefault). Use the returned `name` as the `environment` for flow tools.",
  parameters: z.object({}),
  execute: async () => {
    const url = `${BAP_API}/providers/Microsoft.BusinessAppPlatform/environments?api-version=${BAP_API_VERSION}`;
    const result = JSON.parse(azRest("GET", url, BAP_RESOURCE));
    const slim = (result.value || []).map((e: any) => ({
      name: e.name,
      displayName: e.properties?.displayName,
      isDefault: e.properties?.isDefault ?? false,
      location: e.location,
    }));
    return JSON.stringify(slim, null, 2);
  },
});

// =============================================================================
// Flows
// =============================================================================
mcp.addTool({
  name: "list-flows",
  description:
    "List cloud flows in an environment (internal name, display name, state, " +
    "trigger summary). State 'Started' = enabled, 'Stopped' = disabled.",
  parameters: z.object({
    environment: z
      .string()
      .optional()
      .describe("Environment id (defaults to POWER_AUTOMATE_ENV)"),
  }),
  execute: async ({ environment }) => {
    const env = resolveEnv(environment);
    const url = `${flowsBase(env)}?api-version=${FLOW_API_VERSION}`;
    const result = JSON.parse(azRest("GET", url, FLOW_RESOURCE));
    const slim = (result.value || []).map((f: any) => ({
      name: f.name,
      displayName: f.properties?.displayName,
      state: f.properties?.state,
      createdTime: f.properties?.createdTime,
      lastModifiedTime: f.properties?.lastModifiedTime,
    }));
    return JSON.stringify(slim, null, 2);
  },
});

mcp.addTool({
  name: "get-flow",
  description:
    "Get the full record for one flow, including its workflow `definition` " +
    "(triggers + actions) and `connectionReferences`. Use this before update-flow.",
  parameters: z.object({
    flow: z.string().describe("The flow internal name (a GUID, from list-flows)"),
    environment: z
      .string()
      .optional()
      .describe("Environment id (defaults to POWER_AUTOMATE_ENV)"),
  }),
  execute: async ({ flow, environment }) => {
    const env = resolveEnv(environment);
    const url = `${flowsBase(env)}/${assertSafeId("flow", flow)}?api-version=${FLOW_API_VERSION}`;
    return azRest("GET", url, FLOW_RESOURCE);
  },
});

mcp.addTool({
  name: "get-flow-definition",
  description:
    "Get just the workflow definition (triggers + actions JSON) for one flow, " +
    "for inspecting/editing logic without the surrounding metadata.",
  parameters: z.object({
    flow: z.string().describe("The flow internal name (a GUID, from list-flows)"),
    environment: z
      .string()
      .optional()
      .describe("Environment id (defaults to POWER_AUTOMATE_ENV)"),
  }),
  execute: async ({ flow, environment }) => {
    const env = resolveEnv(environment);
    const url = `${flowsBase(env)}/${assertSafeId("flow", flow)}?api-version=${FLOW_API_VERSION}`;
    const result = JSON.parse(azRest("GET", url, FLOW_RESOURCE));
    return JSON.stringify(result.properties?.definition ?? {}, null, 2);
  },
});

mcp.addTool({
  name: "create-flow",
  description:
    "Create a new cloud flow. `definition` is a Logic Apps workflow JSON " +
    "(triggers + actions). `connectionReferences` must bind to EXISTING connector " +
    "connections (the API will not mint OAuth connections for you -- see " +
    "list-connections). Connector-less flows (recurrence + HTTP) need no references.",
  parameters: z.object({
    displayName: z.string().describe("Display name for the new flow"),
    definitionJson: z
      .string()
      .describe("Workflow definition as a JSON string (schema/triggers/actions)"),
    connectionReferencesJson: z
      .string()
      .optional()
      .describe("connectionReferences as a JSON string (omit for connector-less flows)"),
    state: z
      .enum(["Started", "Stopped"])
      .optional()
      .describe("Initial state (default Started)"),
    environment: z
      .string()
      .optional()
      .describe("Environment id (defaults to POWER_AUTOMATE_ENV)"),
  }),
  execute: async ({
    displayName,
    definitionJson,
    connectionReferencesJson,
    state,
    environment,
  }) => {
    const env = resolveEnv(environment);
    const properties: Record<string, unknown> = {
      displayName,
      state: state ?? "Started",
      definition: JSON.parse(definitionJson),
    };
    if (connectionReferencesJson) {
      properties.connectionReferences = JSON.parse(connectionReferencesJson);
    }
    const url = `${flowsBase(env)}?api-version=${FLOW_API_VERSION}`;
    return azRest("POST", url, FLOW_RESOURCE, { properties });
  },
});

mcp.addTool({
  name: "update-flow",
  description:
    "Update a flow by PATCHing its properties. Provide the FULL desired " +
    "properties object (displayName, state, connectionReferences, definition) as " +
    "JSON -- a typical edit is get-flow, tweak properties, send them back here.",
  parameters: z.object({
    flow: z.string().describe("The flow internal name (a GUID)"),
    propertiesJson: z
      .string()
      .describe("The flow's `properties` object as a JSON string"),
    environment: z
      .string()
      .optional()
      .describe("Environment id (defaults to POWER_AUTOMATE_ENV)"),
  }),
  execute: async ({ flow, propertiesJson, environment }) => {
    const env = resolveEnv(environment);
    const url = `${flowsBase(env)}/${assertSafeId("flow", flow)}?api-version=${FLOW_API_VERSION}`;
    const result = azRest("PATCH", url, FLOW_RESOURCE, {
      properties: JSON.parse(propertiesJson),
    });
    return result || "Flow updated successfully";
  },
});

mcp.addTool({
  name: "enable-flow",
  description: "Enable (start) a flow so its triggers fire. Sets state to Started.",
  parameters: z.object({
    flow: z.string().describe("The flow internal name (a GUID)"),
    environment: z
      .string()
      .optional()
      .describe("Environment id (defaults to POWER_AUTOMATE_ENV)"),
  }),
  execute: async ({ flow, environment }) => {
    const env = resolveEnv(environment);
    const url = `${flowsBase(env)}/${assertSafeId("flow", flow)}/start?api-version=${FLOW_API_VERSION}`;
    const result = azRest("POST", url, FLOW_RESOURCE);
    return result || "Flow enabled (Started)";
  },
});

mcp.addTool({
  name: "disable-flow",
  description: "Disable (stop) a flow so its triggers stop firing. Sets state to Stopped.",
  parameters: z.object({
    flow: z.string().describe("The flow internal name (a GUID)"),
    environment: z
      .string()
      .optional()
      .describe("Environment id (defaults to POWER_AUTOMATE_ENV)"),
  }),
  execute: async ({ flow, environment }) => {
    const env = resolveEnv(environment);
    const url = `${flowsBase(env)}/${assertSafeId("flow", flow)}/stop?api-version=${FLOW_API_VERSION}`;
    const result = azRest("POST", url, FLOW_RESOURCE);
    return result || "Flow disabled (Stopped)";
  },
});

mcp.addTool({
  name: "delete-flow",
  description: "Delete a flow permanently. This cannot be undone.",
  parameters: z.object({
    flow: z.string().describe("The flow internal name (a GUID)"),
    environment: z
      .string()
      .optional()
      .describe("Environment id (defaults to POWER_AUTOMATE_ENV)"),
  }),
  execute: async ({ flow, environment }) => {
    const env = resolveEnv(environment);
    const url = `${flowsBase(env)}/${assertSafeId("flow", flow)}?api-version=${FLOW_API_VERSION}`;
    azRest("DELETE", url, FLOW_RESOURCE);
    return "Flow deleted successfully";
  },
});

// =============================================================================
// Triggers / on-demand runs
// =============================================================================
mcp.addTool({
  name: "list-flow-triggers",
  description:
    "List a flow's triggers (name + type). Use the trigger name with run-flow.",
  parameters: z.object({
    flow: z.string().describe("The flow internal name (a GUID)"),
    environment: z
      .string()
      .optional()
      .describe("Environment id (defaults to POWER_AUTOMATE_ENV)"),
  }),
  execute: async ({ flow, environment }) => {
    const env = resolveEnv(environment);
    const url = `${flowsBase(env)}/${assertSafeId("flow", flow)}/triggers?api-version=${FLOW_API_VERSION}`;
    const result = JSON.parse(azRest("GET", url, FLOW_RESOURCE));
    const slim = (result.value || []).map((t: any) => ({
      name: t.name,
      type: t.properties?.definition?.type ?? t.type,
    }));
    return JSON.stringify(slim, null, 2);
  },
});

mcp.addTool({
  name: "run-flow",
  description:
    "Trigger a flow on demand. The trigger name is usually 'manual' (button/instant " +
    "flows) or 'Recurrence' (scheduled flows) -- use list-flow-triggers if unsure.",
  parameters: z.object({
    flow: z.string().describe("The flow internal name (a GUID)"),
    triggerName: z
      .string()
      .optional()
      .describe("Trigger to fire (default 'manual')"),
    environment: z
      .string()
      .optional()
      .describe("Environment id (defaults to POWER_AUTOMATE_ENV)"),
  }),
  execute: async ({ flow, triggerName, environment }) => {
    const env = resolveEnv(environment);
    const trigger = assertSafeId("trigger", triggerName || "manual");
    const url = `${flowsBase(env)}/${assertSafeId("flow", flow)}/triggers/${trigger}/run?api-version=${FLOW_API_VERSION}`;
    const result = azRest("POST", url, FLOW_RESOURCE);
    return result || `Triggered '${trigger}' run`;
  },
});

// =============================================================================
// Run history / diagnostics
// =============================================================================
mcp.addTool({
  name: "list-runs",
  description:
    "List recent runs of a flow (status, start/end time, error). Use this as a " +
    "health probe -- a latest Failed run or a stale newest startTime means the flow " +
    "has silently died.",
  parameters: z.object({
    flow: z.string().describe("The flow internal name (a GUID)"),
    top: z.number().optional().describe("Max runs to return (default 20)"),
    environment: z
      .string()
      .optional()
      .describe("Environment id (defaults to POWER_AUTOMATE_ENV)"),
  }),
  execute: async ({ flow, top, environment }) => {
    const env = resolveEnv(environment);
    const url = `${flowsBase(env)}/${assertSafeId("flow", flow)}/runs?api-version=${FLOW_API_VERSION}&$top=${top ?? 20}`;
    const result = JSON.parse(azRest("GET", url, FLOW_RESOURCE));
    const slim = (result.value || []).map((r: any) => ({
      name: r.name,
      status: r.properties?.status,
      startTime: r.properties?.startTime,
      endTime: r.properties?.endTime,
      error: r.properties?.error,
    }));
    return JSON.stringify(slim, null, 2);
  },
});

mcp.addTool({
  name: "get-run",
  description: "Get the full record for one run, including status and any top-level error.",
  parameters: z.object({
    flow: z.string().describe("The flow internal name (a GUID)"),
    run: z.string().describe("The run id (from list-runs)"),
    environment: z
      .string()
      .optional()
      .describe("Environment id (defaults to POWER_AUTOMATE_ENV)"),
  }),
  execute: async ({ flow, run, environment }) => {
    const env = resolveEnv(environment);
    const url = `${flowsBase(env)}/${assertSafeId("flow", flow)}/runs/${assertSafeId("run", run)}?api-version=${FLOW_API_VERSION}`;
    return azRest("GET", url, FLOW_RESOURCE);
  },
});

mcp.addTool({
  name: "list-run-actions",
  description:
    "List the per-action results of a run (status + inputsLink/outputsLink SAS " +
    "URLs). This is the main way to debug a failed run: find the failed action " +
    "and inspect its inputs/outputs via the SAS links.",
  parameters: z.object({
    flow: z.string().describe("The flow internal name (a GUID)"),
    run: z.string().describe("The run id"),
    environment: z
      .string()
      .optional()
      .describe("Environment id (defaults to POWER_AUTOMATE_ENV)"),
  }),
  execute: async ({ flow, run, environment }) => {
    const env = resolveEnv(environment);
    const url = `${flowsBase(env)}/${assertSafeId("flow", flow)}/runs/${assertSafeId("run", run)}/actions?api-version=${FLOW_API_VERSION}`;
    const result = JSON.parse(azRest("GET", url, FLOW_RESOURCE));
    const slim = (result.value || []).map((a: any) => ({
      name: a.name,
      status: a.properties?.status,
      code: a.properties?.code,
      error: a.properties?.error,
      inputsLink: a.properties?.inputsLink?.uri,
      outputsLink: a.properties?.outputsLink?.uri,
    }));
    return JSON.stringify(slim, null, 2);
  },
});

// =============================================================================
// Connections (for binding connectionReferences when creating/updating flows)
// =============================================================================
mcp.addTool({
  name: "list-connections",
  description:
    "List the connector connections in an environment (id, connector, display " +
    "name, status). Use these ids to build the connectionReferences for create-flow " +
    "/ update-flow -- e.g. the shared_office365 connection for mail/calendar Graph calls.",
  parameters: z.object({
    environment: z
      .string()
      .optional()
      .describe("Environment id (defaults to POWER_AUTOMATE_ENV)"),
  }),
  execute: async ({ environment }) => {
    const env = resolveEnv(environment);
    const url = `${FLOW_API}/providers/Microsoft.ProcessSimple/environments/${env}/connections?api-version=${FLOW_API_VERSION}`;
    const result = JSON.parse(azRest("GET", url, FLOW_RESOURCE));
    const slim = (result.value || []).map((c: any) => ({
      name: c.name,
      connector: c.properties?.apiId,
      displayName: c.properties?.displayName,
      status: c.properties?.statuses?.map((s: any) => s.status),
      createdTime: c.properties?.createdTime,
    }));
    return JSON.stringify(slim, null, 2);
  },
});

mcp.start({ transportType: "stdio" });
