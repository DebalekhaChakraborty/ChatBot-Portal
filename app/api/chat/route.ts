// app/api/chat/route.ts
import { NextRequest, NextResponse } from "next/server";
import { PROJECTS } from "../../../config/projects";
import path from "path";

type AdkFunctionResponse = {
  name?: string;
  response?: any;
};

type AdkContentPart = {
  text?: string;
  functionResponse?: AdkFunctionResponse;
  function_response?: AdkFunctionResponse;
};

type AdkContent = {
  role?: string;
  parts?: AdkContentPart[];
};

type AdkEvent = {
  id?: string;
  content?: AdkContent;
};

type ChatRequestBody = {
  projectId?: string;
  message?: string;
  sessionId?: string;
  filePath?: string;
  persona?: {
    user_principal_name?: string;
    name?: string;
    email?: string;
    aad_object_id?: string;
    [key: string]: any;
  } | null;
};

// -----------------------------
// Env helpers
// -----------------------------
function envInt(name: string, def: number): number {
  const v = process.env[name];
  if (!v) return def;
  const n = parseInt(v, 10);
  return Number.isFinite(n) ? n : def;
}

function envBool(name: string, def = false): boolean {
  const v = (process.env[name] || "").trim().toLowerCase();
  if (!v) return def;
  return v === "1" || v === "true" || v === "yes" || v === "on";
}

function log(...args: any[]) {
  console.log("[chat.route]", new Date().toISOString(), ...args);
}

// -----------------------------
// Timestamped correlation id (readable)
// Format: <project>_YYYYMMDD_HHMMSS_<8hex>
// -----------------------------
function makeProjectJobId(projectId: string): string {
  const d = new Date();
  const yyyy = d.getUTCFullYear();
  const mm = String(d.getUTCMonth() + 1).padStart(2, "0");
  const dd = String(d.getUTCDate()).padStart(2, "0");
  const hh = String(d.getUTCHours()).padStart(2, "0");
  const mi = String(d.getUTCMinutes()).padStart(2, "0");
  const ss = String(d.getUTCSeconds()).padStart(2, "0");
  const ts = `${yyyy}${mm}${dd}_${hh}${mi}${ss}`;

  // 8 hex chars
  const rand = Math.random().toString(16).slice(2, 10).padEnd(8, "0").slice(0, 8);
  const safePrefix = (projectId || "job").toLowerCase().replace(/[^a-z0-9_]/g, "_");
  return `${safePrefix}_${ts}_${rand}`;
}

// -----------------------------
// JSON extraction from assistant text (fallback)
// -----------------------------
function tryParseJsonObject(text: string): any | null {
  const t = (text || "").trim();
  if (!t) return null;
  if ((t.startsWith("{") && t.endsWith("}")) || (t.startsWith("[") && t.endsWith("]"))) {
    try {
      return JSON.parse(t);
    } catch {
      return null;
    }
  }
  return null;
}

function extractEmbeddedJson(text: string): any | null {
  if (!text) return null;

  const first = text.indexOf("{");
  const last = text.lastIndexOf("}");
  if (first === -1 || last === -1 || last <= first) return null;

  let candidate = text.slice(first, last + 1).trim();
  try {
    return JSON.parse(candidate);
  } catch {
    for (let i = last; i > first; i--) {
      candidate = text.slice(first, i).trim();
      if (!candidate.endsWith("}")) continue;
      try {
        return JSON.parse(candidate);
      } catch {
        continue;
      }
    }
  }
  return null;
}

// -----------------------------
// Attachments normalization (+ jobId)
// -----------------------------
function normalizeAttachments(obj: any): {
  jobId?: string;
  charts: Record<string, string>;
  outputCsvPath?: string;
  outputCsvFilename?: string;
  llmInsights?: any;
  summaryText?: string;
} {
  const charts: Record<string, string> = {};
  let outputCsvPath: string | undefined;
  let llmInsights: any | undefined;
  let summaryText: string | undefined;
  let jobId: string | undefined;

  if (obj && typeof obj === "object") {
    jobId = obj.job_id || obj.jobId || obj.meta?.job_id || obj.progress?.job_id;

    const c = obj.charts || obj.attachments?.charts || {};
    if (c && typeof c === "object") {
      for (const [k, v] of Object.entries(c)) {
        if (typeof v === "string" && v.trim()) charts[k] = v;
      }
    }

    outputCsvPath =
      obj.output_csv_path ||
      obj.outputCsvPath ||
      obj.attachments?.output_csv_path ||
      obj.attachments?.outputCsvPath;

    const explicitFilename =
      obj.output_csv_filename ||
      obj.outputCsvFilename ||
      obj.attachments?.output_csv_filename ||
      obj.attachments?.outputCsvFilename;

    llmInsights =
      obj.llm_insights ||
      obj.llmInsights ||
      obj.attachments?.llm_insights ||
      obj.attachments?.llmInsights;

    summaryText =
      obj.summary_text ||
      obj.summaryText ||
      obj.attachments?.summary_text ||
      obj.attachments?.summaryText;

    const outputCsvFilename = explicitFilename || (outputCsvPath ? path.basename(outputCsvPath) : undefined);
    return { jobId, charts, outputCsvPath, outputCsvFilename, llmInsights, summaryText };
  }

  const outputCsvFilename = outputCsvPath ? path.basename(outputCsvPath) : undefined;
  return { jobId, charts, outputCsvPath, outputCsvFilename, llmInsights, summaryText };
}

function normalizeToolPayload(payload: any): any {
  if (payload == null) return payload;
  if (typeof payload === "string") {
    const t = payload.trim();
    if (!t) return payload;
    try {
      return JSON.parse(t);
    } catch {
      return payload;
    }
  }
  return payload;
}

function pickToolPayloadText(payload: any): string {
  if (!payload) return "";
  if (typeof payload === "string") return payload.trim();
  const candidates = [
    payload.user_message,
    payload.message,
    payload.text,
    payload.summary,
    payload.error,
    payload.details?.summary,
    payload.details?.details?.error_message,
    payload.details?.details?.error,
    payload.action_result?.details?.summary,
    payload.action_result?.summary,
    payload.action_result?.error,
  ];
  for (const c of candidates) {
    if (typeof c === "string" && c.trim()) return c.trim();
  }
  return "";
}

function normalizeBaseUrl(baseUrl: string): string {
  const forceIpv4 = envBool("ADK_FORCE_IPV4_LOCALHOST", false);
  if (!forceIpv4) return baseUrl;
  return baseUrl.replace("http://localhost:", "http://127.0.0.1:").replace("https://localhost:", "https://127.0.0.1:");
}

// -----------------------------
// Main handler
// -----------------------------
export async function POST(req: NextRequest) {
  const maxWallMs = envInt("ADK_ROUTE_MAX_WALL_MS", 900000);
  const started = Date.now();

  try {
    const body = (await req.json()) as ChatRequestBody;
    const { projectId, message, sessionId: incomingSessionId, persona, filePath } = body || {};

    if (!projectId) return NextResponse.json({ error: "Missing projectId" }, { status: 400 });
    if (!message || !message.trim()) return NextResponse.json({ error: "Message cannot be empty" }, { status: 400 });

    const project = PROJECTS.find((p) => p.id === projectId);
    if (!project) return NextResponse.json({ error: `Unknown projectId: ${projectId}` }, { status: 400 });

    const baseUrl = normalizeBaseUrl(project.apiBaseUrl);
    const appName = project.appName;

    const userId = persona?.user_principal_name || persona?.email || "anonymous@local";
    const sessionId = incomingSessionId || `${userId}-${Date.now().toString(36)}`;

    // Seed a generic correlation id; tools may return their own job id.
    const jobIdSeed = makeProjectJobId(projectId);

    // Ensure session exists
    const sessionUrl = `${baseUrl}/apps/${encodeURIComponent(appName)}/users/${encodeURIComponent(
      userId
    )}/sessions/${encodeURIComponent(sessionId)}`;
    const sessionRes = await fetch(sessionUrl, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({}),
    });

    if (!sessionRes.ok) {
      const text = await sessionRes.text();
      if (!text.includes("Session already exists")) {
        return NextResponse.json({ error: "Failed to create ADK session", detail: text }, { status: 500 });
      }
    }

    const runUrl = `${baseUrl}${project.chatPath || "/run_sse"}`;

    // Send BOTH shapes for ADK compatibility: session.state + top-level keys
    const stateInner = {
      ...(persona ? { persona } : {}),
      uploads: filePath ? { filePath } : undefined,
      job_id: jobIdSeed,
      metadata: {
        projectId,
        channel: "adk-portal-web",
        job_id: jobIdSeed,
      },
    };

    const stateDeltaPayload = {
      session: { state: stateInner },
      ...stateInner,
    };

    const augmentedMessage = filePath
      ? `${message}\n\n[job_id]: ${jobIdSeed}\n[uploaded_file_path]: ${filePath}`
      : `${message}\n\n[job_id]: ${jobIdSeed}`;

    const adkPayload: any = {
      appName,
      userId,
      sessionId,
      newMessage: { role: "user", parts: [{ text: augmentedMessage }] },
      streaming: true,
      state_delta: stateDeltaPayload,
      stateDelta: stateDeltaPayload,
    };

    const adkRes = await fetch(runUrl, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(adkPayload),
    });

    if (!adkRes.ok) {
      const text = await adkRes.text();
      return NextResponse.json({ error: "ADK backend error", detail: text }, { status: adkRes.status });
    }

    // Read SSE/NDJSON events (best effort)
    const events: AdkEvent[] = [];
    const reader = adkRes.body?.getReader();
    if (!reader) return NextResponse.json({ error: "ADK /run_sse returned no body" }, { status: 500 });

    const decoder = new TextDecoder();
    let buffer = "";
    let streamError: string | null = null;

    try {
      while (true) {
        if (Date.now() - started > maxWallMs) {
          streamError = `route wall-time exceeded (${maxWallMs}ms)`;
          try {
            reader.cancel();
          } catch {}
          break;
        }

        const { value, done } = await reader.read();
        if (done) break;

        buffer += decoder.decode(value, { stream: true });

        let newlineIndex: number;
        while ((newlineIndex = buffer.indexOf("\n")) !== -1) {
          let line = buffer.slice(0, newlineIndex).trim();
          buffer = buffer.slice(newlineIndex + 1);

          if (!line) continue;
          if (line.startsWith("data:")) line = line.slice("data:".length).trim();
          if (!line) continue;

          try {
            events.push(JSON.parse(line) as AdkEvent);
          } catch {
            // ignore parse errors
          }
        }
      }
    } catch (e: any) {
      streamError = e?.message || "terminated";
    }

    // 1) assistant text
    const assistantTexts: string[] = [];
    for (const ev of events) {
      if (ev.content?.role === "user") continue;
      for (const part of ev.content?.parts || []) {
        if (part.text && part.text.trim()) assistantTexts.push(part.text);
      }
    }

    // 2) tool payloads
    const rawToolPayloads: any[] = [];
    for (const ev of events) {
      for (const part of ev.content?.parts || []) {
        const fr = part.functionResponse || part.function_response;
        if (fr?.response) rawToolPayloads.push(fr.response);
      }
    }
    const toolPayloads = rawToolPayloads.map(normalizeToolPayload);

    const NO_TEXT_REPLY = "[No text content returned by ADK]";
    let bestText = "";
    for (const t of assistantTexts) if (t.length > bestText.length) bestText = t;
    const toolText = toolPayloads.map(pickToolPayloadText).filter((t) => t.trim().length > 0).join("\n");
    const rawReply = bestText.trim() || toolText.trim() || NO_TEXT_REPLY;

    if (rawReply === NO_TEXT_REPLY) {
      const lastTool = toolPayloads.length ? toolPayloads[toolPayloads.length - 1] : null;
      const lastToolKeys =
        lastTool && typeof lastTool === "object" ? Object.keys(lastTool as Record<string, any>).slice(0, 20) : [];
      log("No text content returned by ADK", {
        projectId,
        appName,
        sessionId,
        eventsCount: events.length,
        assistantTextParts: assistantTexts.length,
        toolPayloadsCount: toolPayloads.length,
        lastToolType: typeof lastTool,
        lastToolKeys,
      });
    }

    // Start with seeded job id, but allow tool-provided jobId to override it
    let merged = normalizeAttachments({ job_id: jobIdSeed });

    for (const payload of toolPayloads) {
      const n = normalizeAttachments(payload);

      const hasAttachments =
        (n.charts && Object.keys(n.charts).length > 0) || !!n.outputCsvPath || !!n.llmInsights || !!n.summaryText;

      if (hasAttachments) {
        const effectiveJobId = n.jobId || merged.jobId || jobIdSeed;

        merged = {
          ...merged,
          ...n,
          jobId: effectiveJobId,
          charts: n.charts && Object.keys(n.charts).length > 0 ? n.charts : merged.charts,
        };
      }
    }

    // 3) fallback parse JSON from assistant reply
    if (Object.keys(merged.charts).length === 0 && !merged.outputCsvPath && !merged.llmInsights) {
      const direct = tryParseJsonObject(rawReply);
      const embedded = direct || extractEmbeddedJson(rawReply);
      if (embedded) {
        const n = normalizeAttachments(embedded);
        const effectiveJobId = n.jobId || merged.jobId || jobIdSeed;
        merged = {
          ...merged,
          ...n,
          jobId: effectiveJobId,
          charts: n.charts && Object.keys(n.charts).length > 0 ? n.charts : merged.charts,
        };
      }
    }

    const finalHasResults =
      Object.keys(merged.charts || {}).length > 0 || !!merged.outputCsvFilename || !!merged.llmInsights || !!merged.outputCsvPath;

    // Reply synthesis
    let replyToSend = rawReply;

    if (replyToSend === NO_TEXT_REPLY && finalHasResults) {
      replyToSend = merged.summaryText || "Analysis completed. Results are ready below (charts + download link).";
    }

    if (streamError && !finalHasResults) {
      replyToSend = `${replyToSend || NO_TEXT_REPLY}\n\n[Note] The backend stream ended early (${streamError}).`;
    }
    if (!replyToSend) replyToSend = NO_TEXT_REPLY;

    return NextResponse.json({
      reply: replyToSend,
      jobId: merged.jobId || jobIdSeed, // return effective job id (tool overrides seed)
      charts: merged.charts,
      outputCsvFilename:
        merged.outputCsvFilename || (merged.outputCsvPath ? path.basename(merged.outputCsvPath) : undefined),
      llmInsights: merged.llmInsights,
      rawEvents: events,
      sessionId,
      filePath: filePath || null,
    });
  } catch (err: any) {
    const msg = err?.message || "Internal server error";
    return NextResponse.json({ error: "Internal server error", detail: msg }, { status: 500 });
  }
}
