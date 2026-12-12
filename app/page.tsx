"use client";

import { useEffect, useMemo, useRef, useState } from "react";
import { PublicClientApplication, AccountInfo } from "@azure/msal-browser";
import { PROJECTS } from "../config/projects";

type ChatAttachment =
  | {
      kind: "image";
      name: string;
      sizeKb: number;
      previewUrl: string; // object URL for thumbnail + chat history
    }
  | {
      kind: "file";
      name: string;
      sizeKb: number;
    };

type ChatMessage = {
  id: string;
  from: "user" | "bot";
  text: string;
  attachment?: ChatAttachment;
  charts?: Record<string, string>;
  outputCsvFilename?: string;
  jobId?: string;
};

type Persona = {
  user_principal_name: string;
  name?: string;
  email?: string;
  aad_object_id?: string;
};

type ChatApiResponse = {
  reply?: string;
  sessionId?: string;
  jobId?: string;

  charts?: Record<string, string>;
  outputCsvFilename?: string;

  error?: string;
  detail?: string;
};

const clientId = process.env.NEXT_PUBLIC_AZURE_AD_CLIENT_ID || "";
const tenantId = process.env.NEXT_PUBLIC_AZURE_AD_TENANT_ID || "";

declare global {
  interface Window {
    Plotly?: any;
  }
}

function stripAnswerThinking(text: string) {
  if (!text) return "";
  return text.replace(/<thinking>[\s\S]*?<\/thinking>/gi, "").replace(/<\/?answer>/gi, "").trim();
}

function escapeHtml(s: string) {
  return s.replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll(">", "&gt;");
}

function basicFormatToHtml(text: string) {
  const safe = escapeHtml(stripAnswerThinking(text));
  return safe
    .replace(/```([\s\S]*?)```/g, (_m, code) => `<pre><code>${code}</code></pre>`)
    .replace(/`([^`]+)`/g, "<code>$1</code>")
    .replace(/\*\*([^*]+)\*\*/g, "<strong>$1</strong>")
    .replace(/\n/g, "<br/>");
}

function extractPlotlyJsonUrls(text: string): string[] {
  const urls: string[] = [];
  const re = /!\[[^\]]*\]\((\/static\/charts\/[^)]+\.json)\)/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(text)) !== null) urls.push(m[1]);
  return urls;
}

function PlotlyJsonChart({ backendBase, jsonPath }: { backendBase: string; jsonPath: string }) {
  const idRef = useRef(`chart-${Math.random().toString(36).slice(2)}`);

  useEffect(() => {
    let cancelled = false;

    async function run() {
      if (!window.Plotly) return;

      const proxyUrl = `/api/proxy?backendBase=${encodeURIComponent(backendBase)}&path=${encodeURIComponent(jsonPath)}`;
      const r = await fetch(proxyUrl);
      if (!r.ok) return;
      const graph = await r.json();

      if (cancelled) return;
      const el = document.getElementById(idRef.current);
      if (!el) return;

      const layout = { ...(graph.layout || {}), autosize: true };
      window.Plotly.newPlot(el, graph.data || [], layout, { responsive: true, displayModeBar: "hover" });
    }

    run().catch(() => {});
    return () => {
      cancelled = true;
    };
  }, [backendBase, jsonPath]);

  return <div id={idRef.current} className="plotly-chart" style={{ width: "100%" }} />;
}

export default function HomePage() {
  const [projectId, setProjectId] = useState<string>(PROJECTS[0]?.id || "itsd");
  const selectedProject = useMemo(() => PROJECTS.find((p) => p.id === projectId)!, [projectId]);

  const [messages, setMessages] = useState<ChatMessage[]>([
    {
      id: crypto.randomUUID(),
      from: "bot",
      text: "Hello! Select an agent and ask me anything.",
    },
  ]);

  const [input, setInput] = useState("");
  const [loading, setLoading] = useState(false);
  // Never reuse an ADK session across agents. This keeps the Service Desk and
  // Collaboration Support conversations isolated even though they share this UI.
  const [sessionIds] = useState<Record<string, string>>(() =>
    Object.fromEntries(PROJECTS.map((project) => [project.id, crypto.randomUUID()]))
  );

  const chatScrollRef = useRef<HTMLDivElement | null>(null);

  // File upload state
  const [selectedFile, setSelectedFile] = useState<File | null>(null);
  const [selectedFilePreviewUrl, setSelectedFilePreviewUrl] = useState<string | null>(null);

  // MSAL auth
  const [msalApp, setMsalApp] = useState<PublicClientApplication | null>(null);
  const [account, setAccount] = useState<AccountInfo | null>(null);
  const [authError, setAuthError] = useState<string | null>(null);

  // Loading screen (Data-Analyst style)
  const [showLoader, setShowLoader] = useState(true);
  const [loaderPercent, setLoaderPercent] = useState(0);
  const [hydrated, setHydrated] = useState(false);

  const loginConfigured = !!clientId && !!tenantId;

  useEffect(() => {
    setHydrated(true);
  }, []);

  useEffect(() => {
    if (!hydrated) return;

    let p = 0;
    const t = setInterval(() => {
      p += Math.random() * 18;
      if (p >= 100) {
        p = 100;
        clearInterval(t);
        setTimeout(() => setShowLoader(false), 250);
      }
      setLoaderPercent(Math.floor(p));
    }, 90);
    return () => clearInterval(t);
  }, [hydrated]);

  // Cleanup selected preview URL if user changes selection (we revoke old URLs on change/remove)
  useEffect(() => {
    return () => {
      // NOTE: We deliberately do NOT revoke URLs stored inside chat messages here.
      // Those are needed for history preview. If you implement "Clear Chat", revoke them there.
      if (selectedFilePreviewUrl) URL.revokeObjectURL(selectedFilePreviewUrl);
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  // Init MSAL
  useEffect(() => {
    if (!clientId || !tenantId) {
      setAuthError(
        "Azure AD is not configured. Set NEXT_PUBLIC_AZURE_AD_CLIENT_ID and NEXT_PUBLIC_AZURE_AD_TENANT_ID in .env.local."
      );
      return;
    }

    const instance = new PublicClientApplication({
      auth: {
        clientId,
        authority: `https://login.microsoftonline.com/${tenantId}`,
        redirectUri: window.location.origin,
      },
      cache: { cacheLocation: "localStorage", storeAuthStateInCookie: false },
    });

    (async () => {
      try {
        await instance.initialize();
        const res = await instance.handleRedirectPromise();

        if (res?.account) {
          instance.setActiveAccount(res.account);
          setAccount(res.account);
        } else {
          const accounts = instance.getAllAccounts();
          if (accounts.length > 0) {
            instance.setActiveAccount(accounts[0]);
            setAccount(accounts[0]);
          }
        }
      } catch (err: any) {
        setAuthError(`Auth init error: ${err.message || String(err)}`);
      } finally {
        setMsalApp(instance);
      }
    })();
  }, []);

  const persona: Persona | null = account
    ? {
        user_principal_name: account.username,
        name: account.name,
        email: account.username,
        aad_object_id: account.localAccountId,
      }
    : null;

  async function handleLogin() {
    setAuthError(null);
    if (!msalApp) return setAuthError("MSAL not initialized yet. Try again.");

    try {
      const result = await msalApp.loginPopup({
        scopes: ["User.Read"],
        prompt: "select_account",
      });
      if (result.account) {
        msalApp.setActiveAccount(result.account);
        setAccount(result.account);
      }
    } catch (err: any) {
      setAuthError(`Login error: ${err.message || String(err)}`);
    }
  }

  async function handleLogout() {
    setAuthError(null);
    if (!msalApp) return;

    try {
      const active = msalApp.getActiveAccount();
      await msalApp.logoutPopup({ account: active || undefined });
      setAccount(null);
      setMessages([
        {
          id: crypto.randomUUID(),
          from: "bot",
          text: "Signed out. Sign in again to continue.",
        },
      ]);

      // clear selection + preview
      if (selectedFilePreviewUrl) {
        URL.revokeObjectURL(selectedFilePreviewUrl);
      }
      setSelectedFilePreviewUrl(null);
      setSelectedFile(null);

      setInput("");
    } catch (err: any) {
      setAuthError(`Logout error: ${err.message || String(err)}`);
    }
  }

  // Upload to backend via portal /api/upload proxy
  async function uploadSelectedFileToBackend(file: File): Promise<string> {
    const form = new FormData();
    form.append("file", file);
    form.append("projectId", projectId);

    const res = await fetch("/api/upload", { method: "POST", body: form });
    const data = await res.json();

    if (!res.ok || !data?.ok) throw new Error(data?.error || "Upload failed");

    const fp = data.filePath || data.file_path;
    if (!fp) throw new Error("Upload succeeded but backend did not return filePath");

    return fp as string;
  }

  // Auto-scroll
  useEffect(() => {
    if (!chatScrollRef.current) return;
    chatScrollRef.current.scrollTop = chatScrollRef.current.scrollHeight;
  }, [messages.length, loading]);

  async function sendMessage(text?: string) {
    const msg = (text ?? input).trim();
    if (!msg || !persona) return;

    // Build attachment snapshot for chat history (ChatGPT-like)
    let attachment: ChatAttachment | undefined = undefined;
    if (selectedFile) {
      const sizeKb = Math.round(selectedFile.size / 1024);

      if (selectedFile.type?.startsWith("image/") && selectedFilePreviewUrl) {
        attachment = {
          kind: "image",
          name: selectedFile.name,
          sizeKb,
          previewUrl: selectedFilePreviewUrl,
        };
      } else {
        attachment = {
          kind: "file",
          name: selectedFile.name,
          sizeKb,
        };
      }
    }

    setInput("");
    setMessages((prev) => [...prev, { id: crypto.randomUUID(), from: "user", text: msg, attachment }]);
    setLoading(true);

    try {
      let filePath: string | undefined = undefined;

      if (selectedFile) {
        filePath = await uploadSelectedFileToBackend(selectedFile);

        // Clear selection. IMPORTANT: do NOT revoke preview URL here,
        // because we stored it in message history for rendering.
        setSelectedFile(null);
        setSelectedFilePreviewUrl(null);
      }

      const res = await fetch("/api/chat", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          projectId,
          message: msg,
          sessionId: sessionIds[projectId] || crypto.randomUUID(),
          persona,
          filePath,
        }),
      });

      const data = (await res.json()) as ChatApiResponse;

      if (!res.ok) {
        setMessages((prev) => [
          ...prev,
          { id: crypto.randomUUID(), from: "bot", text: `Error: ${data?.error || "Request failed"}\n${data?.detail || ""}` },
        ]);
      } else {
        setMessages((prev) => [
          ...prev,
          {
            id: crypto.randomUUID(),
            from: "bot",
            text: data.reply || "[No reply]",
            charts: data.charts || undefined,
            outputCsvFilename: data.outputCsvFilename,
            jobId: data.jobId,
          },
        ]);
      }
    } catch (err: any) {
      setMessages((prev) => [...prev, { id: crypto.randomUUID(), from: "bot", text: `Error calling API: ${err.message}` }]);
    } finally {
      setLoading(false);
    }
  }

  const backendBaseUrl = selectedProject.apiBaseUrl;

  return (
    <>
      {hydrated && showLoader && (
        <div id="loading-screen">
          <div className="loader-content">
            <div className="loader-ring"></div>
            <svg className="loader-logo" xmlns="http://www.w3.org/2000/svg" viewBox="0 0 512 512" aria-label="logo" role="img">
              <g>
                <path
                  d="M 347.39 273.55 C342.15,274.88 333.51,276.26 328.18,276.61 L 318.50 277.26 L 321.57 273.88 C330.43,264.12 330.33,257.74 321.15,247.75 L 318.63 245.00 L 323.56 244.98 C329.28,244.96 340.33,242.77 346.93,240.35 C349.44,239.43 355.16,236.50 359.63,233.84 C382.55,220.22 396.40,193.80 394.65,167.02 C393.87,154.92 392.18,148.74 386.57,137.41 C376.84,117.75 357.68,103.10 335.79,98.59 C329.26,97.24 319.02,97.00 268.79,96.98 L 209.50 96.96 L 206.20 92.99 C199.42,84.83 199.41,77.22 206.18,69.54 L 210.25 64.90 L 273.88 65.23 L 337.50 65.56 L 347.21 68.21 C366.71,73.54 382.56,82.77 396.08,96.68 C410.22,111.21 418.63,125.89 423.79,145.00 C426.07,153.42 426.36,156.38 426.34,171.00 C426.32,185.64 426.01,188.62 423.66,197.48 C418.45,217.05 407.84,234.49 392.20,249.19 C379.84,260.81 364.30,269.26 347.39,273.55 Z"
                  fill="rgb(54,166,86)"
                />
                <path
                  d="M 176.00 243.45 C185.63,245.51 319.30,245.60 334.57,243.64 C330.39,244.45 326.35,244.97 323.56,244.98 L 318.63 245.00 L 321.15 247.75 C330.33,257.74 330.43,264.12 321.57,273.88 L 319.20 276.49 L 259.50 276.62 C216.60,276.72 178.84,276.40 175.58,275.92 C153.68,272.64 134.40,263.04 117.75,247.14 C85.16,216.00 75.91,167.61 94.76,126.88 C100.17,115.20 105.81,107.09 115.42,97.16 C127.23,84.97 141.53,75.88 157.01,70.71 C159.92,69.74 162.23,68.95 164.57,68.31 C172.10,66.25 180.04,65.70 209.68,65.55 L 206.18 69.54 C199.41,77.22 199.42,84.83 206.20,92.99 L 209.50 96.96 L 223.07 96.97 C199.38,97.21 180.30,97.75 176.33,98.57 C160.76,101.78 150.20,107.63 138.50,119.52 C126.73,131.47 120.61,143.34 118.04,159.19 C115.82,172.87 117.48,186.61 122.95,199.89 C131.88,221.53 152.41,238.39 176.00,243.45 Z"
                  fill="rgb(67,134,241)"
                />

                {/* ✅ These 2 circles are the “eyes” that blink via CSS */}
                <circle className="eye eye-left" cx="195" cy="170" r="18" fill="rgb(67,134,241)" />
                <circle className="eye eye-right" cx="320" cy="170" r="18" fill="rgb(67,134,241)" />

                <path
                  d="M 360.24 434.70 C348.46,439.88 336.02,429.35 338.48,416.27 C339.36,411.54 343.01,407.97 367.25,388.10 C377.56,379.64 386.00,372.58 386.00,372.41 C386.00,372.23 383.81,370.38 381.14,368.30 C375.32,363.74 357.50,348.92 347.42,340.25 C339.40,333.35 337.40,329.50 338.31,322.72 C338.91,318.27 341.16,314.72 345.39,311.56 C347.44,310.03 349.65,309.50 353.97,309.50 C358.90,309.50 360.42,309.96 363.77,312.50 C371.24,318.15 413.40,353.49 419.36,359.10 C425.05,364.46 425.33,364.96 425.78,370.41 C426.41,377.99 424.36,382.23 417.16,388.20 C410.84,393.44 395.82,405.99 376.11,422.50 C368.89,428.55 361.75,434.04 360.24,434.70 Z"
                  fill="rgb(233,66,54)"
                />
                <path
                  d="M 262.76 433.33 C259.23,435.97 251.41,436.53 247.32,434.44 C245.57,433.55 241.30,430.35 237.82,427.33 C234.34,424.31 228.35,419.29 224.51,416.17 C220.66,413.05 213.52,407.12 208.65,403.00 C203.77,398.88 198.31,394.36 196.50,392.96 C185.17,384.22 182.00,379.74 182.00,372.50 L 182.00 372.48 C182.00,370.89 182.00,369.60 182.24,368.35 C183.26,363.00 188.68,358.48 217.41,334.50 C242.66,313.42 246.46,310.08 250.61,309.58 C251.39,309.48 252.19,309.49 253.14,309.50 C253.42,309.50 253.71,309.50 254.03,309.50 C258.35,309.50 260.56,310.03 262.61,311.56 C266.84,314.72 269.09,318.27 269.69,322.72 C270.60,329.51 268.60,333.35 260.57,340.25 C253.27,346.51 228.57,367.17 224.14,370.71 L 221.77 372.60 L 231.91 380.83 C237.48,385.35 243.05,389.90 244.27,390.93 C245.50,391.96 250.89,396.48 256.26,400.96 C268.31,411.02 269.50,412.74 269.50,420.13 C269.50,426.27 267.82,429.55 262.76,433.33 Z"
                  fill="rgb(233,66,54)"
                />
                <path
                  d="M 151.62 444.44 C149.06,446.35 147.36,446.51 128.18,446.68 C102.58,446.89 99.26,446.16 92.36,438.84 C90.90,437.28 89.74,436.18 88.83,434.91 C85.48,430.21 85.49,423.13 85.50,381.59 C85.50,378.88 85.50,376.02 85.50,373.00 C85.50,318.01 85.52,317.46 87.66,313.50 C90.22,308.77 95.13,303.95 100.00,301.38 C102.98,299.80 106.43,299.48 123.35,299.17 C134.27,298.98 144.74,299.10 146.62,299.46 C157.82,301.56 162.60,316.70 154.85,325.52 C150.81,330.12 146.99,330.99 130.75,330.99 L 117.00 331.00 L 117.00 414.86 L 132.93 415.18 C147.17,415.47 149.15,415.72 151.62,417.56 C156.90,421.51 158.50,424.67 158.47,431.05 C158.43,437.41 156.82,440.55 151.62,444.44 Z"
                  fill="rgb(248,188,8)"
                />
              </g>
            </svg>
            <div className="loader-percentage">{loaderPercent}%</div>
          </div>
          <div className="loader-credit">TATA Consultancy Services • BFSI CBO • AI & AUTOMATION COE</div>
        </div>
      )}

      <div className="background-glow"></div>

      <div className="app-container">
        {/* Sidebar */}
        <div className="sidebar">
          <div className="logo">
            <img src="/static/logo.png" alt="Agent Dev Kit" className="logo-image" />
            <div className="logo-text-group">
              <span className="logo-subtitle">Agentic AI Powered</span>
              <span className="logo-title">Virtual Assistant</span>
            </div>
          </div>

          <div className="info-section">
            <h3>
              <i className="fa-solid fa-layer-group"></i> Project Overview
            </h3>
            <p>Select an agent from the dropdown and start chatting. Upload files when needed.</p>
          </div>

          {/* Agent dropdown */}
          <div className="info-section">
            <h3>
              <i className="fa-solid fa-diagram-project"></i> Select Agent
            </h3>
            <select
              value={projectId}
              onChange={(e) => {
                setProjectId(e.target.value);
                setMessages([
                  {
                    id: crypto.randomUUID(),
                    from: "bot",
                    text: `Switched to: ${PROJECTS.find((p) => p.id === e.target.value)?.name || e.target.value}`,
                  },
                ]);

                // clear selection + preview on agent switch
                if (selectedFilePreviewUrl) URL.revokeObjectURL(selectedFilePreviewUrl);
                setSelectedFilePreviewUrl(null);
                setSelectedFile(null);
              }}
              style={{ width: "100%", padding: 10, borderRadius: 12 }}
            >
              {PROJECTS.map((p) => (
                <option key={p.id} value={p.id}>
                  {p.name}
                </option>
              ))}
            </select>
            <div style={{ marginTop: 8, fontSize: 12, color: "#9aa0a6" }}>{selectedProject.description || ""}</div>
          </div>

          {/* AD user card */}
          <div className="developer-card">
            <div className="card-header">
              <div className="card-image-container">
                <img src="/static/profile_mine.png" alt="profile" className="card-image" />
              </div>
              <div className="card-info">
                <h2 className="dev-name-large">{persona?.name || "Not signed in"}</h2>
                <p className="dev-role">{persona?.email || "—"}</p>
              </div>
            </div>

            <div className="card-stats">
              {persona ? (
                <button className="follow-btn" onClick={handleLogout}>
                  Sign out <i className="fa-solid fa-right-from-bracket"></i>
                </button>
              ) : (
                <button className="follow-btn" onClick={handleLogin} disabled={!loginConfigured}>
                  Sign in <i className="fa-solid fa-right-to-bracket"></i>
                </button>
              )}
            </div>

            {authError && <div style={{ marginTop: 10, color: "#ef4444", fontSize: 12 }}>{authError}</div>}
          </div>

          <div className="status-indicator-sidebar">
            <span className="dot"></span> System Online
          </div>
        </div>

        {/* Main content */}
        <div className="main-content">
          <div className="top-slogans">
            Multi Agent Portal <span className="divider">:</span> Upload + Charts <span className="divider">:</span>
            Persona-aware
          </div>

          <main className="chat-container">
            <div id="chat-history" className="chat-history" ref={chatScrollRef}>
              {messages.map((m) => {
                const isUser = m.from === "user";
                const plotlyUrls = !isUser ? extractPlotlyJsonUrls(m.text) : [];

                const downloadHref =
                  !isUser && m.outputCsvFilename
                    ? `/api/download?backendBase=${encodeURIComponent(backendBaseUrl)}&jobId=${encodeURIComponent(
                        m.jobId || ""
                      )}&filename=${encodeURIComponent(m.outputCsvFilename)}`
                    : null;

                return (
                  <div key={m.id} className={`message ${isUser ? "user-message" : "system-message"}`}>
                    {!isUser && (
                      <div className="avatar">
                        <img src="/static/logo.png" alt="Bot" className="avatar-icon" />
                      </div>
                    )}

                    <div className="content">
                      {isUser ? (
                        <div>
                          <div>{m.text}</div>

                          {m.attachment?.kind === "image" && (
                            <div className="message-image-container">
                              <img className="message-image" src={m.attachment.previewUrl} alt={m.attachment.name} />
                            </div>
                          )}

                          {m.attachment?.kind === "file" && (
                            <div className="file-attachment-chip" title={m.attachment.name}>
                              <i className="fa-solid fa-paperclip"></i>
                              <span className="file-attachment-name">{m.attachment.name}</span>
                              <span className="file-attachment-size">{m.attachment.sizeKb} KB</span>
                            </div>
                          )}
                        </div>
                      ) : (
                        <>
                          <div dangerouslySetInnerHTML={{ __html: basicFormatToHtml(m.text) }} />

                          {/* Plotly JSON charts referenced in markdown */}
                          {plotlyUrls.length > 0 && (
                            <div style={{ marginTop: 12, display: "grid", gap: 12 }}>
                              {plotlyUrls.map((u) => (
                                <div key={u} className="table-container" style={{ padding: 12 }}>
                                  <PlotlyJsonChart backendBase={backendBaseUrl} jsonPath={u} />
                                </div>
                              ))}
                            </div>
                          )}

                          {/* Base64 charts returned as attachments */}
                          {m.charts && Object.keys(m.charts).length > 0 && (
                            <div style={{ marginTop: 12, display: "grid", gap: 12 }}>
                              {Object.entries(m.charts).map(([k, v]) => (
                                <div key={k} className="table-container" style={{ padding: 12 }}>
                                  <div style={{ fontSize: 13, fontWeight: 600, marginBottom: 8 }}>{k}</div>
                                  <img src={`data:image/jpeg;base64,${v}`} alt={k} style={{ width: "100%", borderRadius: 10 }} />
                                </div>
                              ))}
                            </div>
                          )}

                          {downloadHref && (
                            <div style={{ marginTop: 10 }}>
                              <a className="follow-btn" href={downloadHref}>
                                Download CSV <i className="fa-solid fa-download"></i>
                              </a>
                            </div>
                          )}
                        </>
                      )}
                    </div>

                    {isUser && (
                      <div className="avatar">
                        <i className="fa-solid fa-user"></i>
                      </div>
                    )}
                  </div>
                );
              })}

              {loading && (
                <div className="message system-message">
                  <div className="avatar">
                    <img src="/static/logo.png" alt="Bot" className="avatar-icon" />
                  </div>
                  <div className="content">
                    <div className="typing-dots">
                      <div className="typing-dot"></div>
                      <div className="typing-dot"></div>
                      <div className="typing-dot"></div>
                    </div>
                  </div>
                </div>
              )}
            </div>

            {/* Input area */}
            <div className="input-area">
              <div className="suggestions-container">
                <div className="suggestion-chip" onClick={() => sendMessage("What can you do?")}>
                  What can you do?
                </div>
                <div className="suggestion-chip" onClick={() => sendMessage("List the tools/sub-agents available")}>
                  Tools
                </div>
                <div className="suggestion-chip" onClick={() => sendMessage("Show an example workflow")}>
                  Example workflow
                </div>
              </div>

              <form
                id="chat-form"
                onSubmit={(e) => {
                  e.preventDefault();
                  sendMessage();
                }}
              >
                <div className="input-wrapper">
                  <input
                    type="text"
                    id="user-input"
                    placeholder={persona ? "Ask something..." : "Sign in to chat..."}
                    autoComplete="off"
                    value={input}
                    onChange={(e) => setInput(e.target.value)}
                    disabled={!persona || loading}
                  />

                  {/* Attach file */}
                  <label
                    title="Attach file"
                    style={{
                      display: "flex",
                      alignItems: "center",
                      padding: "0 10px",
                      cursor: persona && !loading ? "pointer" : "not-allowed",
                      opacity: persona && !loading ? 1 : 0.5,
                    }}
                  >
                    <i className="fa-solid fa-paperclip"></i>
                    <input
                      type="file"
                      accept="image/*,.csv,.xlsx,.xls,.txt,.json,.pdf"
                      style={{ display: "none" }}
                      disabled={!persona || loading}
                      onChange={(e) => {
                        const f = e.target.files?.[0] || null;

                        // cleanup old preview URL
                        if (selectedFilePreviewUrl) {
                          URL.revokeObjectURL(selectedFilePreviewUrl);
                          setSelectedFilePreviewUrl(null);
                        }

                        setSelectedFile(f);

                        // create preview URL if it's an image
                        if (f && f.type?.startsWith("image/")) {
                          const url = URL.createObjectURL(f);
                          setSelectedFilePreviewUrl(url);
                        }
                      }}
                    />
                  </label>

                  <button type="submit" id="send-btn" disabled={!persona || loading}>
                    <i className="fa-solid fa-paper-plane"></i>
                  </button>
                </div>

                {/* ChatGPT-like attachment preview row */}
                {selectedFile && (
                  <div className="attachment-preview-row">
                    {selectedFilePreviewUrl ? (
                      <img className="attachment-thumb" src={selectedFilePreviewUrl} alt="preview" />
                    ) : (
                      <div className="attachment-file-icon">
                        <i className="fa-solid fa-file"></i>
                      </div>
                    )}

                    <div className="attachment-meta">
                      <div className="attachment-name">{selectedFile.name}</div>
                      <div className="attachment-size">{Math.round(selectedFile.size / 1024)} KB</div>
                    </div>

                    <button
                      type="button"
                      className="attachment-remove"
                      onClick={() => {
                        setSelectedFile(null);
                        if (selectedFilePreviewUrl) {
                          URL.revokeObjectURL(selectedFilePreviewUrl);
                          setSelectedFilePreviewUrl(null);
                        }
                      }}
                      title="Remove attachment"
                    >
                      <i className="fa-solid fa-xmark"></i>
                    </button>
                  </div>
                )}
              </form>
            </div>
          </main>
        </div>
      </div>
    </>
  );
}
