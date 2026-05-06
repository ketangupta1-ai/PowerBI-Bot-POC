/*
  Power BI Agentic Bot — server.js
  Uses OpenAI-compatible SDK → LiteLLM gateway (Claude Sonnet or GPT)
  Power BI MCP endpoint is called DIRECTLY from this server using the user's
  Bearer token — no Anthropic beta MCP passthrough needed.

  .env required:
    OPENAI_API_KEY=sk-...
    OPENAI_BASE_URL=https://imllm.intermesh.net/v1
    LLM_MODEL=openai/gpt-5.4   (or whatever model your gateway exposes)

    MS_CLIENT_ID=...
    MS_CLIENT_SECRET=...
    MS_TENANT_ID=...
    SESSION_SECRET=...
*/

const express = require("express");
const crypto = require("crypto");
const dotenv = require("dotenv");
const OpenAI = require("openai");

dotenv.config();

const app = express();
const port = 3000;

// ── LiteLLM-compatible OpenAI client ─────────────────────────────────────────
const openai = new OpenAI({
  apiKey: process.env.OPENAI_API_KEY,
  baseURL: process.env.OPENAI_BASE_URL,
});

const MODEL = process.env.LLM_MODEL || "openai/gpt-4o";

// ── Microsoft OAuth config ────────────────────────────────────────────────────
const MS_CLIENT_ID = process.env.MS_CLIENT_ID || "";
const MS_CLIENT_SECRET = process.env.MS_CLIENT_SECRET || "";
const MS_TENANT_ID = process.env.MS_TENANT_ID || "common";
const REDIRECT_URI = "http://localhost:3000/auth/callback";

const SCOPES = [
  "https://analysis.windows.net/powerbi/api/Dataset.Read.All",
  "https://analysis.windows.net/powerbi/api/Report.Read.All",
  "https://analysis.windows.net/powerbi/api/Workspace.Read.All",
  "offline_access",
].join(" ");

const PBI_MCP_URL = "https://api.fabric.microsoft.com/v1/mcp/powerbi";

// ── In-memory session store ───────────────────────────────────────────────────
const sessions = new Map();

function makeSessionId() {
  return crypto.randomBytes(24).toString("hex");
}
function getSession(req) {
  const sid = req.cookies?.sid;
  return sid ? sessions.get(sid) : null;
}
function setSession(res, data) {
  const sid = makeSessionId();
  sessions.set(sid, data);
  res.cookie("sid", sid, { httpOnly: true, sameSite: "lax", maxAge: 8 * 60 * 60 * 1000 });
  return sid;
}

// ── Token refresh ─────────────────────────────────────────────────────────────
async function refreshAccessToken(session) {
  if (!session.refreshToken) throw new Error("No refresh token available.");
  const body = new URLSearchParams({
    client_id: MS_CLIENT_ID,
    client_secret: MS_CLIENT_SECRET,
    grant_type: "refresh_token",
    refresh_token: session.refreshToken,
    scope: SCOPES,
  });
  const res = await fetch(
    `https://login.microsoftonline.com/${MS_TENANT_ID}/oauth2/v2.0/token`,
    { method: "POST", headers: { "Content-Type": "application/x-www-form-urlencoded" }, body }
  );
  if (!res.ok) {
    const err = await res.json().catch(() => ({}));
    throw new Error(`Token refresh failed: ${err.error_description || res.status}`);
  }
  const json = await res.json();
  session.accessToken = json.access_token;
  session.refreshToken = json.refresh_token || session.refreshToken;
  session.expiresAt = Date.now() + (json.expires_in - 60) * 1000;
  return session.accessToken;
}

async function getValidToken(session) {
  if (!session?.accessToken) throw new Error("Not authenticated.");
  if (Date.now() < (session.expiresAt || 0)) return session.accessToken;
  return refreshAccessToken(session);
}

// ─────────────────────────────────────────────────────────────────────────────
// Power BI MCP — direct JSON-RPC caller
// We skip the Anthropic MCP beta passthrough entirely.
// The MCP protocol is JSON-RPC 2.0, so we call it directly with fetch().
// ─────────────────────────────────────────────────────────────────────────────

const mcpToolsCache = new Map(); // keyed by last 16 chars of token

// Parse MCP response — the Power BI MCP server returns SSE format:
//   event: message\ndata: {"result":{...}}
// We extract the JSON from the data: line.
function parseMcpResponse(text) {
  // If it looks like SSE (contains "data:"), extract the data line
  if (text.includes("data:")) {
    const lines = text.split("\n");
    for (const line of lines) {
      const trimmed = line.trim();
      if (trimmed.startsWith("data:")) {
        const jsonStr = trimmed.slice(5).trim();
        try { return JSON.parse(jsonStr); }
        catch { /* try next line */ }
      }
    }
    throw new Error(`Could not extract JSON from SSE response: ${text.slice(0, 300)}`);
  }
  // Plain JSON fallback
  return JSON.parse(text);
}

async function callMcpMethod(method, params, accessToken) {
  const body = {
    jsonrpc: "2.0",
    id: crypto.randomUUID(),
    method,
    params: params || {},
  };

  console.log(`[mcp →] ${method}`, JSON.stringify(params || {}).slice(0, 150));

  const res = await fetch(PBI_MCP_URL, {
    method: "POST",
    headers: {
      "Content-Type": "application/json",
      "Accept": "application/json, text/event-stream",
      "Authorization": `Bearer ${accessToken}`,
    },
    body: JSON.stringify(body),
  });

  const text = await res.text();

  if (!res.ok) {
    console.error(`[mcp ✗] ${res.status}`, text.slice(0, 300));
    throw new Error(`MCP ${res.status}: ${text.slice(0, 200)}`);
  }

  let json;
  try { json = parseMcpResponse(text); }
  catch (e) { throw new Error(`MCP parse failed: ${e.message} | raw: ${text.slice(0, 200)}`); }

  if (json.error) throw new Error(`MCP error: ${json.error.message || JSON.stringify(json.error)}`);

  console.log(`[mcp ←] ${method} OK`);
  return json.result;
}

async function getMcpTools(accessToken) {
  const cacheKey = accessToken.slice(-16);
  if (mcpToolsCache.has(cacheKey)) return mcpToolsCache.get(cacheKey);
  const result = await callMcpMethod("tools/list", {}, accessToken);
  const tools = result?.tools || [];
  mcpToolsCache.set(cacheKey, tools);
  console.log(`[mcp] ${tools.length} tools available:`, tools.map(t => t.name).join(", "));
  return tools;
}

async function executeMcpTool(toolName, toolArgs, accessToken) {
  return callMcpMethod("tools/call", { name: toolName, arguments: toolArgs || {} }, accessToken);
}

// Convert MCP tool schema → OpenAI function tool format
function mcpToolToOpenAI(mcpTool) {
  return {
    type: "function",
    function: {
      name: mcpTool.name,
      description: mcpTool.description || "",
      parameters: mcpTool.inputSchema || { type: "object", properties: {} },
    },
  };
}

// ─────────────────────────────────────────────────────────────────────────────
// Power BI REST API — discover all workspaces + semantic models with their GUIDs
// ─────────────────────────────────────────────────────────────────────────────

const workspaceCache = new Map();

async function discoverWorkspacesAndModels(accessToken) {
  const cacheKey = accessToken.slice(-16);
  if (workspaceCache.has(cacheKey)) return workspaceCache.get(cacheKey);

  console.log("[discovery] Fetching workspaces and semantic models...");
  try {
    const wsRes = await fetch("https://api.powerbi.com/v1.0/myorg/groups?$top=100", {
      headers: { Authorization: `Bearer ${accessToken}` },
    });
    if (!wsRes.ok) throw new Error(`Workspaces API ${wsRes.status}`);
    const wsData = await wsRes.json();
    const workspaces = wsData.value || [];

    const result = [];
    for (const ws of workspaces) {
      try {
        const dsRes = await fetch(
          `https://api.powerbi.com/v1.0/myorg/groups/${ws.id}/datasets`,
          { headers: { Authorization: `Bearer ${accessToken}` } }
        );
        if (!dsRes.ok) continue;
        const dsData = await dsRes.json();
        const datasets = (dsData.value || []).map(ds => ({
          datasetId: ds.id, datasetName: ds.name,
          workspaceId: ws.id, workspaceName: ws.name,
        }));
        result.push(...datasets);
      } catch { /* skip */ }
    }

    console.log(`[discovery] Found ${result.length} semantic models across ${workspaces.length} workspaces`);
    workspaceCache.set(cacheKey, result);
    return result;
  } catch (err) {
    console.error("[discovery] Failed:", err.message);
    return [];
  }
}

// ─────────────────────────────────────────────────────────────────────────────
// Agentic turn — LLM via LiteLLM + direct Power BI MCP calls
// ─────────────────────────────────────────────────────────────────────────────

async function agenticTurn(userMessage, history, accessToken, onToken) {

  // Discover all semantic models — build a catalog for the system prompt
  const allModels = await discoverWorkspacesAndModels(accessToken);
  let catalogText = "";
  if (allModels.length > 0) {
    catalogText = "\n\nAVAILABLE SEMANTIC MODELS (always use datasetId as artifactId in tool calls):\n";
    catalogText += allModels.map(m =>
      `- Name: "${m.datasetName}" | Workspace: "${m.workspaceName}" | artifactId: ${m.datasetId}`
    ).join("\n");
    catalogText += "\n\nIMPORTANT: Always use the artifactId (GUID) shown above — NEVER pass a name as artifactId.";
    catalogText += "\nAlways mention which report/model the data came from in your answer.";
  } else {
    catalogText = "\n\nNo semantic models were discovered automatically.";
  }

  const systemPrompt = `You are a senior analytics assistant connected to the user\'s Power BI workspace.

You have access to Power BI tools. Use them to:
- Retrieve dataset schemas using GetSemanticModelSchema
- Generate and execute DAX queries using GenerateQuery or ExecuteQuery

Response formatting rules (STRICTLY FOLLOW):
- Use plain prose. Do NOT use markdown bold (**text**), headers (##), or bullet asterisks.
- For lists, use a simple dash (-) prefix or numbered lines.
- Never wrap metric names in double asterisks.
- Keep answers concise. One sentence for context, then the data, then source.

Chart rendering:
- When the user asks for a chart, trend, graph, or visual — AND you have time-series or categorical data — emit a special JSON block at the END of your response, after the text summary.
- The block must be on its own line, exactly: CHART_JSON:{"type":"line","title":"...","labels":[...],"datasets":[{"label":"...","data":[...]}]}
- "type" can be "line", "bar", or "pie". Use "line" for time-series data.
- Do NOT wrap it in markdown code fences. Just the raw CHART_JSON: prefix then valid JSON.
- Always include the text summary before the CHART_JSON block.

Guidelines:
- NEVER ask the user for dataset IDs or workspace IDs — you already have them in the catalog below.
- Pick the most relevant semantic model from the catalog based on the user\'s question.
- Always fetch real data before stating numbers. Never invent figures.
- State the time period and source model at the end of your answer.
- If a query errors, correct the DAX and retry automatically.
- Prefer GenerateQuery when unsure of the schema.

Trend reporting:
- For every metric you return, also fetch the equivalent prior period value and show the change inline.
- Format: "X units (+12% vs last month ↑)" or "X units (-8% vs prior quarter ↓)".
- If the change is under 2%, note it as roughly flat. If prior period data is unavailable, say so.
- Run the prior-period DAX query automatically — never skip it or ask the user for it.` + catalogText;

  // Load MCP tools and convert to OpenAI function format
  let tools = [];
  try {
    const mcpTools = await getMcpTools(accessToken);
    tools = mcpTools.map(mcpToolToOpenAI);
    if (tools.length === 0) {
      console.warn("[tools] WARNING: 0 tools loaded from Power BI MCP — model will not be able to query data");
    } else {
      console.log("[tools] Loaded tools:", tools.map(t => t.function.name).join(", "));
    }
  } catch (err) {
    console.error("[tools] FAILED to load MCP tools:", err.message);
    console.error("[tools] The model will respond without any Power BI access");
  }

  const messages = [
    { role: "system", content: systemPrompt },
    ...history.filter((m) => ["user", "assistant"].includes(m.role) && m.content),
    { role: "user", content: userMessage },
  ];

  // Token tracking across all iterations of this request
  const tokenUsage = { prompt: 0, completion: 0, total: 0, iterations: 0 };
  const requestStart = Date.now();

  // Agentic loop
  for (let iteration = 0; iteration < 8; iteration++) {
    tokenUsage.iterations++;
    console.log(`[agent] iteration ${iteration + 1}, messages: ${messages.length}`);

    const response = await openai.chat.completions.create({
      model: MODEL,
      messages,
      tools: tools.length > 0 ? tools : undefined,
      tool_choice: tools.length > 0 ? "auto" : undefined,
      stream: false,
    });

    // Accumulate token usage
    if (response.usage) {
      tokenUsage.prompt += response.usage.prompt_tokens || 0;
      tokenUsage.completion += response.usage.completion_tokens || 0;
      tokenUsage.total += response.usage.total_tokens || 0;
      console.log(`[tokens] iter ${iteration + 1}: prompt=${response.usage.prompt_tokens} completion=${response.usage.completion_tokens} total=${response.usage.total_tokens}`);
    }

    const choice = response.choices[0];
    const message = choice.message;
    const stopReason = choice.finish_reason;

    console.log(`[agent] finish_reason=${stopReason} tool_calls=${message.tool_calls?.length || 0}`);

    messages.push(message);

    // No tool calls -> final answer, stream it and return immediately
    if (!message.tool_calls || message.tool_calls.length === 0) {
      const text = message.content || "(No response)";
      const elapsed = ((Date.now() - requestStart) / 1000).toFixed(1);
      console.log(`\n[tokens] ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━`);
      console.log(`[tokens] Request  : "${userMessage.slice(0, 60)}"`);
      console.log(`[tokens] Iters    : ${tokenUsage.iterations}`);
      console.log(`[tokens] Prompt   : ${tokenUsage.prompt}`);
      console.log(`[tokens] Completion: ${tokenUsage.completion}`);
      console.log(`[tokens] Total    : ${tokenUsage.total}`);
      console.log(`[tokens] Elapsed  : ${elapsed}s`);
      console.log(`[tokens] ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━\n`);
      for (const word of text.split(" ")) {
        onToken(word + " ");
        await new Promise((r) => setTimeout(r, 8));
      }
      return;
    }

    // Execute each tool call directly against Power BI MCP
    const toolResults = [];
    for (const toolCall of message.tool_calls) {
      const toolName = toolCall.function.name;
      let toolArgs = {};
      try { toolArgs = JSON.parse(toolCall.function.arguments); } catch { /* empty */ }

      console.log(`[tool ->] ${toolName}`, JSON.stringify(toolArgs).slice(0, 200));

      let resultContent;
      try {
        const result = await executeMcpTool(toolName, toolArgs, accessToken);
        resultContent = JSON.stringify(result);
        console.log(`[tool <-] ${toolName} OK, result: ${resultContent.slice(0, 150)}`);
      } catch (err) {
        resultContent = `Error calling ${toolName}: ${err.message}`;
        console.error(`[tool x] ${toolName}:`, err.message);
      }

      toolResults.push({
        role: "tool",
        tool_call_id: toolCall.id,
        content: resultContent,
      });
    }

    messages.push(...toolResults);
  }

  // Fallback if max iterations reached — still log tokens
  const elapsed = ((Date.now() - requestStart) / 1000).toFixed(1);
  console.log(`\n[tokens] ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━`);
  console.log(`[tokens] MAX ITERS HIT: "${userMessage.slice(0, 60)}"`);
  console.log(`[tokens] Iters    : ${tokenUsage.iterations}`);
  console.log(`[tokens] Prompt   : ${tokenUsage.prompt}`);
  console.log(`[tokens] Completion: ${tokenUsage.completion}`);
  console.log(`[tokens] Total    : ${tokenUsage.total}`);
  console.log(`[tokens] Elapsed  : ${elapsed}s`);
  console.log(`[tokens] ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━\n`);
  onToken("I reached the maximum number of reasoning steps. Please try rephrasing your question.");
}

// ─────────────────────────────────────────────────────────────────────────────
// Express middleware
// ─────────────────────────────────────────────────────────────────────────────

app.use(express.json());

app.use((req, _, next) => {
  req.cookies = {};
  const header = req.headers.cookie || "";
  header.split(";").forEach((pair) => {
    const [k, ...v] = pair.trim().split("=");
    if (k) req.cookies[k.trim()] = decodeURIComponent(v.join("=").trim());
  });
  next();
});

// ─────────────────────────────────────────────────────────────────────────────
// Routes
// ─────────────────────────────────────────────────────────────────────────────

app.get("/", (_, res) => res.sendFile(__dirname + "/index.html"));

app.get("/auth/status", (req, res) => {
  const session = getSession(req);
  const configured = !!(MS_CLIENT_ID && MS_CLIENT_SECRET);
  res.json({ authenticated: !!(session?.accessToken), userName: session?.userName || null, configured });
});

app.get("/auth/login", (req, res) => {
  if (!MS_CLIENT_ID) return res.status(500).send("MS_CLIENT_ID not configured in .env");
  const state = crypto.randomBytes(16).toString("hex");
  res.cookie("oauth_state", state, { httpOnly: true, maxAge: 10 * 60 * 1000 });
  const params = new URLSearchParams({
    client_id: MS_CLIENT_ID,
    response_type: "code",
    redirect_uri: REDIRECT_URI,
    response_mode: "query",
    scope: SCOPES,
    state,
  });
  res.redirect(`https://login.microsoftonline.com/${MS_TENANT_ID}/oauth2/v2.0/authorize?${params}`);
});

app.get("/auth/callback", async (req, res) => {
  const { code, state, error, error_description } = req.query;
  if (error) return res.send(`<h2>Auth error: ${error}</h2><p>${error_description || ""}</p><a href="/">Go back</a>`);

  const storedState = req.cookies?.oauth_state;
  if (!storedState || storedState !== state)
    return res.status(400).send("Invalid OAuth state. Please try logging in again.");

  try {
    const body = new URLSearchParams({
      client_id: MS_CLIENT_ID,
      client_secret: MS_CLIENT_SECRET,
      code,
      grant_type: "authorization_code",
      redirect_uri: REDIRECT_URI,
      scope: SCOPES,
    });
    const tokenRes = await fetch(
      `https://login.microsoftonline.com/${MS_TENANT_ID}/oauth2/v2.0/token`,
      { method: "POST", headers: { "Content-Type": "application/x-www-form-urlencoded" }, body }
    );
    if (!tokenRes.ok) {
      const err = await tokenRes.json().catch(() => ({}));
      throw new Error(err.error_description || `Token exchange failed: ${tokenRes.status}`);
    }
    const tokens = await tokenRes.json();

    let userName = "User";
    try {
      const payload = JSON.parse(Buffer.from(tokens.id_token.split(".")[1], "base64").toString());
      userName = payload.name || payload.preferred_username || "User";
    } catch { /* ignore */ }

    const session = {
      accessToken: tokens.access_token,
      refreshToken: tokens.refresh_token,
      expiresAt: Date.now() + (tokens.expires_in - 60) * 1000,
      userName,
    };
    setSession(res, session);
    res.clearCookie("oauth_state");
    res.redirect("/");
  } catch (err) {
    console.error("[auth/callback]", err.message);
    res.status(500).send(`Auth failed: ${err.message} <a href="/">Go back</a>`);
  }
});

app.get("/auth/logout", (req, res) => {
  const sid = req.cookies?.sid;
  if (sid) sessions.delete(sid);
  res.clearCookie("sid");
  res.redirect("/");
});

app.post("/chat", async (req, res) => {
  const { message, history } = req.body || {};
  if (!message || typeof message !== "string")
    return res.status(400).json({ error: "message is required" });

  let accessToken;
  try {
    const session = getSession(req);
    accessToken = await getValidToken(session);
    const sid = req.cookies?.sid;
    if (sid) sessions.set(sid, session);
  } catch (err) {
    return res.status(401).json({ error: "Not authenticated. Please log in.", needsAuth: true });
  }

  res.setHeader("Content-Type", "text/event-stream");
  res.setHeader("Cache-Control", "no-cache");
  res.setHeader("Connection", "keep-alive");
  res.flushHeaders();

  try {
    await agenticTurn(
      message,
      Array.isArray(history) ? history : [],
      accessToken,
      (token) => res.write(`data: ${JSON.stringify({ token })}\n\n`)
    );
    res.write("data: [DONE]\n\n");
  } catch (err) {
    console.error("[/chat]", err.message);
    const isAuthErr = /401|403|unauthorized|forbidden/i.test(err.message);
    res.write(`data: ${JSON.stringify({ error: err.message, needsAuth: isAuthErr })}\n\n`);
  } finally {
    res.end();
  }
});

// ─────────────────────────────────────────────────────────────────────────────
// Startup
// ─────────────────────────────────────────────────────────────────────────────

app.listen(port, () => {
  console.log(`\nPower BI bot → http://localhost:${port}`);
  console.log(`Model        : ${MODEL}`);
  console.log(`Gateway      : ${process.env.OPENAI_BASE_URL}`);
  if (!MS_CLIENT_ID || !MS_CLIENT_SECRET) {
    console.warn("\n⚠️  MS_CLIENT_ID / MS_CLIENT_SECRET not set.");
  } else {
    console.log(`✓  OAuth configured (tenant: ${MS_TENANT_ID})`);
  }
  if (!process.env.OPENAI_API_KEY) console.warn("⚠️  OPENAI_API_KEY not set.");
});