import { useEffect, useMemo, useRef, useState } from "react";
import type { AccountInfo } from "@azure/msal-browser";
import { PublicClientApplication } from "@azure/msal-browser";
import { appConfig } from "./config";
import "./App.css";

type SavedReport = {
  id: string;
  name: string;
  prompt: string;
  description: string;
  html: string;
  extractedSpec?: ExtractedReportSpec;
  createdOn: string;
};

type ConversationMessage = {
  role: "user" | "assistant";
  content: string;
};

type GenerateApiPayload = {
  title?: string;
  description?: string;
  detail?: string;
  error?: string;
  html?: string;
  result?: unknown;
  response?: unknown;
  output?: unknown;
};

type ExtractedQuery = {
  name: string;
  entitySet: string;
  select?: string[];
  filter?: string;
  orderBy?: string;
  top?: number;
};

type ExtractedSection = {
  id: string;
  title: string;
  kind: "chart" | "table" | "text";
};

type ExtractedReportSpec = {
  format: "reportSpec.v0-html-extracted";
  source: "html";
  title: string;
  description?: string;
  queries: ExtractedQuery[];
  sections: ExtractedSection[];
};

const STORAGE_KEY = "reporting-react-app-v1";

function extractHtml(payload: GenerateApiPayload, rawBody: string): string {
  if (typeof payload.html === "string" && payload.html.trim()) {
    return payload.html;
  }

  const nestedCandidates = [payload.result, payload.response, payload.output];
  for (const candidate of nestedCandidates) {
    if (!candidate) {
      continue;
    }

    if (typeof candidate === "string") {
      try {
        const parsed = JSON.parse(candidate) as { html?: string };
        if (typeof parsed.html === "string" && parsed.html.trim()) {
          return parsed.html;
        }
      } catch {
        if (candidate.trim().startsWith("<")) {
          return candidate;
        }
      }
      continue;
    }

    if (typeof candidate === "object") {
      const nested = candidate as { html?: unknown };
      if (typeof nested.html === "string" && nested.html.trim()) {
        return nested.html;
      }
    }
  }

  if (rawBody.trim().startsWith("<!DOCTYPE html") || rawBody.trim().startsWith("<html") || rawBody.trim().startsWith("<")) {
    return rawBody;
  }

  return "";
}

function sanitizeHtmlForPreview(html: string): string {
  if (!html) {
    return html;
  }

  return html
    .replace(/^\s*\/\/#\s*sourceMappingURL=.*$/gim, "")
    .replace(/\/\*#\s*sourceMappingURL=.*?\*\//gims, "")
    .replace(/<meta\s+http-equiv=["']Content-Security-Policy["'][^>]*>/gi, "")
    .replace(/<script\b([^>]*?)\ssrc=["']https?:\/\/(?!daisyco\.crm\.dynamics\.com)[^"']+["']([^>]*)><\/script>/gi, "");
}

function extractReportSpecFromHtml(html: string, fallbackTitle: string, fallbackDescription: string): ExtractedReportSpec {
  const parser = new DOMParser();
  const doc = parser.parseFromString(html, "text/html");

  const title =
    doc.querySelector("h1")?.textContent?.trim() ||
    doc.querySelector("title")?.textContent?.trim() ||
    fallbackTitle ||
    "Untitled Report";

  const headingNodes = Array.from(doc.querySelectorAll("h3"));
  const sections: ExtractedSection[] = headingNodes
    .map((node, index) => {
      const text = node.textContent?.trim() || "Section";
      const card = node.closest(".chart-card, .table-card");
      const kind: ExtractedSection["kind"] =
        card?.classList.contains("table-card") ? "table" : card ? "chart" : "text";
      return {
        id: `section-${index + 1}`,
        title: text,
        kind,
      };
    })
    .filter((section, index, all) => all.findIndex((value) => value.title === section.title) === index);

  const scriptContent = Array.from(doc.querySelectorAll("script"))
    .map((node) => node.textContent || "")
    .join("\n");

  const queryMatches: string[] = [];
  const regexPatterns = [
    /fetchAll\(`([^`]+)`\)/g,
    /fetchAll\("([^"]+)"\)/g,
    /fetch\(`([^`]*\/api\/data\/v9\.2[^`]*)`/g,
    /fetch\("([^"]*\/api\/data\/v9\.2[^"]*)"/g,
  ];

  for (const pattern of regexPatterns) {
    let match: RegExpExecArray | null = pattern.exec(scriptContent);
    while (match) {
      if (match[1]) {
        queryMatches.push(match[1]);
      }
      match = pattern.exec(scriptContent);
    }
  }

  const queryBase = `${appConfig.dataverseOrgUrl}/api/data/v9.2`;
  const parsedQueries: ExtractedQuery[] = [];

  for (const rawQuery of queryMatches) {
    const normalized = rawQuery.replace(/\$\{BASE\}/g, queryBase);
    try {
      const url = new URL(normalized, queryBase);
      const marker = "/api/data/v9.2/";
      const markerIndex = url.pathname.toLowerCase().indexOf(marker);
      if (markerIndex < 0) {
        continue;
      }

      const entitySet = url.pathname.slice(markerIndex + marker.length).split("/")[0];
      if (!entitySet) {
        continue;
      }

      const query: ExtractedQuery = {
        name: `${entitySet}-${parsedQueries.length + 1}`,
        entitySet,
      };

      const select = url.searchParams.get("$select");
      if (select) {
        query.select = select.split(",").map((field) => field.trim()).filter(Boolean);
      }

      const filter = url.searchParams.get("$filter");
      if (filter) {
        query.filter = filter;
      }

      const orderBy = url.searchParams.get("$orderby");
      if (orderBy) {
        query.orderBy = orderBy;
      }

      const top = url.searchParams.get("$top");
      if (top && !Number.isNaN(Number(top))) {
        query.top = Number(top);
      }

      parsedQueries.push(query);
    } catch {
      continue;
    }
  }

  const dedupedQueries = parsedQueries.filter(
    (query, index, all) =>
      all.findIndex(
        (candidate) =>
          candidate.entitySet === query.entitySet &&
          candidate.filter === query.filter &&
          candidate.orderBy === query.orderBy &&
          candidate.top === query.top,
      ) === index,
  );

  return {
    format: "reportSpec.v0-html-extracted",
    source: "html",
    title,
    description: fallbackDescription || undefined,
    queries: dedupedQueries,
    sections,
  };
}

function injectPreviewAuth(html: string, accessToken: string): string {
  const sanitizedHtml = sanitizeHtmlForPreview(html);
  if (!accessToken) {
    return sanitizedHtml;
  }

  const safeOrg = JSON.stringify(appConfig.dataverseOrgUrl);
  const safeToken = JSON.stringify(accessToken);
  const script =
    "<script>(function(){" +
    `var O=${safeOrg};` +
    `var T=${safeToken};` +
    "var F=window.fetch;window.fetch=function(u,o){var s=(typeof u==='string'||u instanceof URL)?String(u):(u&&u.url?String(u.url):String(u));var b=(u&&u instanceof Request)?{method:u.method,headers:u.headers,mode:u.mode,credentials:u.credentials,cache:u.cache,redirect:u.redirect,referrer:u.referrer,referrerPolicy:u.referrerPolicy,integrity:u.integrity,keepalive:u.keepalive,signal:u.signal}:{},n=Object.assign({},b,o||{});if(O&&s.startsWith(O)){var h=new Headers(n.headers||{});h.set('Authorization','Bearer '+T);n.headers=h;n.credentials='omit';n.mode='cors';}if(u&&u instanceof Request){return F.call(this,new Request(s,n));}return F.call(this,s,n);};" +
    "var XO=XMLHttpRequest.prototype.open;var XS=XMLHttpRequest.prototype.send;XMLHttpRequest.prototype.open=function(m,u){this.__u=String(u||'');return XO.apply(this,arguments);};XMLHttpRequest.prototype.send=function(){if(O&&this.__u&&this.__u.startsWith(O)){this.withCredentials=false;this.setRequestHeader('Authorization','Bearer '+T);}return XS.apply(this,arguments);};" +
    "})();</" +
    "script>";

  const headRegex = /<head[^>]*>/i;
  if (headRegex.test(sanitizedHtml)) {
    return sanitizedHtml.replace(headRegex, (match) => `${match}\n${script}`);
  }

  const bodyRegex = /<body[^>]*>/i;
  if (bodyRegex.test(sanitizedHtml)) {
    return sanitizedHtml.replace(bodyRegex, (match) => `${match}\n${script}`);
  }

  return `${script}${sanitizedHtml}`;
}

function App() {
  const isMountedRef = useRef(true);
  const [savedReports, setSavedReports] = useState<SavedReport[]>([]);
  const [currentReportId, setCurrentReportId] = useState<string | null>(null);
  const [promptInput, setPromptInput] = useState("");
  const [currentPrompt, setCurrentPrompt] = useState("");
  const [currentTitle, setCurrentTitle] = useState("");
  const [currentDescription, setCurrentDescription] = useState("");
  const [currentHtml, setCurrentHtml] = useState("");
  const [currentExtractedSpec, setCurrentExtractedSpec] = useState<ExtractedReportSpec | null>(null);
  const [conversationMessages, setConversationMessages] = useState<ConversationMessage[]>([]);
  const [isLoading, setIsLoading] = useState(false);
  const [errorText, setErrorText] = useState("");
  const [accessToken, setAccessToken] = useState("");
  const [signedInUser, setSignedInUser] = useState("");
  const [authError, setAuthError] = useState("");
  const [isSigningIn, setIsSigningIn] = useState(false);
  const [isFullscreen, setIsFullscreen] = useState(false);
  const [showDiagnostics, setShowDiagnostics] = useState(false);

  const reportApiUrl = useMemo(() => import.meta.env.VITE_REPORT_API_URL || "/api/generate-report", []);

  const msalApp = useMemo(() => {
    if (!appConfig.msalClientId) {
      return null;
    }

    return new PublicClientApplication({
      auth: {
        clientId: appConfig.msalClientId,
        authority: `https://login.microsoftonline.com/${appConfig.tenantId}`,
        redirectUri: window.location.origin + window.location.pathname,
      },
      cache: {
        cacheLocation: "localStorage",
      },
    });
  }, []);

  const isEditMode = currentHtml.length > 0;

  useEffect(() => {
    isMountedRef.current = true;
    return () => {
      isMountedRef.current = false;
    };
  }, []);

  useEffect(() => {
    const stored = localStorage.getItem(STORAGE_KEY);
    if (!stored) {
      return;
    }

    try {
      const parsed = JSON.parse(stored) as SavedReport[];
      setSavedReports(Array.isArray(parsed) ? parsed : []);
    } catch {
      setSavedReports([]);
    }
  }, []);

  useEffect(() => {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(savedReports));
  }, [savedReports]);

  useEffect(() => {
    let mounted = true;

    async function restoreSession() {
      if (!msalApp) {
        return;
      }

      try {
        await msalApp.initialize();
        const redirectResult = await msalApp.handleRedirectPromise();
        if (redirectResult?.account && mounted) {
          const redirectedToken = await acquireDataverseToken(redirectResult.account);
          setSignedInUser(redirectResult.account.username || redirectResult.account.name || "Signed in");
          setAccessToken(redirectedToken);
          return;
        }

        const accounts = msalApp.getAllAccounts();
        if (accounts.length === 0) {
          return;
        }

        const account = accounts[0];
        const token = await acquireDataverseToken(account);
        if (!mounted) {
          return;
        }

        setSignedInUser(account.username || account.name || "Signed in");
        setAccessToken(token);
      } catch (error) {
        if (mounted) {
          setAuthError(error instanceof Error ? error.message : "Authentication setup failed");
        }
      }
    }

    void restoreSession();
    return () => {
      mounted = false;
    };
  }, [msalApp]);

  async function acquireDataverseToken(account: AccountInfo) {
    if (!msalApp) {
      return "";
    }

    const scopes = [`${appConfig.dataverseOrgUrl}/.default`];
    try {
      const response = await msalApp.acquireTokenSilent({ account, scopes });
      return response.accessToken;
    } catch {
      const response = await msalApp.acquireTokenPopup({ account, scopes });
      return response.accessToken;
    }
  }

  async function handleSignIn() {
    if (!msalApp) {
      setAuthError("MSAL client is missing. Set VITE_MSAL_CLIENT_ID in .env.local.");
      return;
    }

    setIsSigningIn(true);
    setAuthError("");

    try {
      await msalApp.initialize();
      const scopes = [`${appConfig.dataverseOrgUrl}/.default`];
      await msalApp.loginRedirect({ scopes });
    } catch (error) {
      if (isMountedRef.current) {
        setAuthError(error instanceof Error ? `Sign-in failed: ${error.message}` : "Sign-in failed");
      }
    } finally {
      if (isMountedRef.current) {
        setIsSigningIn(false);
      }
    }
  }

  function startNewReport() {
    setCurrentReportId(null);
    setCurrentPrompt("");
    setCurrentTitle("");
    setCurrentDescription("");
    setCurrentHtml("");
    setCurrentExtractedSpec(null);
    setConversationMessages([]);
    setPromptInput("");
    setErrorText("");
  }

  async function handleGenerate() {
    const prompt = promptInput.trim();
    if (!prompt) {
      return;
    }

    setIsLoading(true);
    setErrorText("");

    const nextMessages = isEditMode
      ? [...conversationMessages, { role: "user" as const, content: prompt }]
      : [{ role: "user" as const, content: prompt }];

    try {
      const body = isEditMode
        ? {
            orgUrl: appConfig.dataverseOrgUrl,
            messages: nextMessages,
            currentHtml,
            expectedResponse: "html",
          }
        : {
            orgUrl: appConfig.dataverseOrgUrl,
            prompt,
            expectedResponse: "html",
          };

      const response = await fetch(reportApiUrl, {
        method: "POST",
        headers: {
          "Content-Type": "application/json",
          ...(appConfig.functionsKey ? { "x-functions-key": appConfig.functionsKey } : {}),
        },
        body: JSON.stringify(body),
      });

      const rawBody = await response.text();
      let data: GenerateApiPayload = {};
      if (rawBody) {
        try {
          data = JSON.parse(rawBody) as GenerateApiPayload;
        } catch {
          data = {};
        }
      }

      if (!response.ok) {
        const detailText = typeof data.detail === "string" ? data.detail : undefined;
        const error = typeof data.error === "string" ? data.error : undefined;
        throw new Error(
          detailText ||
            error ||
            `Failed to generate report (HTTP ${response.status}${rawBody ? `: ${rawBody.slice(0, 300)}` : ""})`,
        );
      }

      const generatedHtml = extractHtml(data, rawBody);
      if (!generatedHtml) {
        throw new Error(`Generate endpoint returned success without HTML. Response preview: ${rawBody.slice(0, 240)}`);
      }

      const generatedTitle = (typeof data.title === "string" && data.title.trim()) ? data.title : "Untitled Report";
      const generatedDescription = typeof data.description === "string" ? data.description : "";
      const extractedSpec = extractReportSpecFromHtml(generatedHtml, generatedTitle, generatedDescription);

      setCurrentHtml(generatedHtml);
      setCurrentExtractedSpec(extractedSpec);
      setCurrentTitle(generatedTitle);
      setCurrentDescription(generatedDescription);
      if (!isEditMode) {
        setCurrentPrompt(prompt);
      }

      setConversationMessages([...nextMessages, { role: "assistant", content: "Updated HTML report" }]);
      setPromptInput("");
    } catch (error) {
      const message = error instanceof Error ? error.message : "Unexpected error";
      if (isMountedRef.current) {
        if (message.toLowerCase().includes("failed to fetch")) {
          const usesRelativeApi = reportApiUrl.startsWith("/");
          if (usesRelativeApi) {
            setErrorText(
              `Failed to reach API at ${reportApiUrl}. Verify Vite proxy target is reachable (${appConfig.proxyApiTarget || "http://localhost:7071"}).`,
            );
          } else {
            setErrorText(
              `Failed to reach API at ${reportApiUrl}. This is likely CORS or network blocking from browser. Prefer VITE_REPORT_API_URL=/api/generate-report with VITE_PROXY_API_TARGET set.`,
            );
          }
        } else if (message.includes("HTTP 401") || message.includes("HTTP 403")) {
          setErrorText(`${message} — authentication is required for this call.`);
        } else if (message.includes("HTTP 500")) {
          setErrorText(
            `${message} — backend failed. Verify Azure Function logs, required env variables, and VITE_FUNCTIONS_KEY if this endpoint is key-protected.`,
          );
        } else {
          setErrorText(message);
        }
      }
    } finally {
      if (isMountedRef.current) {
        setIsLoading(false);
      }
    }
  }

  function handleSaveLocal() {
    if (!currentHtml) {
      return;
    }

    if (currentReportId) {
      setSavedReports((reports) =>
        reports.map((report) =>
          report.id === currentReportId
            ? {
                ...report,
                name: currentTitle || report.name,
                prompt: currentPrompt,
                description: currentDescription,
                html: currentHtml,
                extractedSpec: currentExtractedSpec || report.extractedSpec,
              }
            : report,
        ),
      );
      return;
    }

    const report: SavedReport = {
      id: crypto.randomUUID(),
      name: currentTitle || "Untitled Report",
      prompt: currentPrompt,
      description: currentDescription,
      html: currentHtml,
      extractedSpec: currentExtractedSpec || undefined,
      createdOn: new Date().toISOString(),
    };

    setSavedReports((prev) => [report, ...prev]);
    setCurrentReportId(report.id);
  }

  function loadReport(report: SavedReport) {
    setCurrentReportId(report.id);
    setCurrentPrompt(report.prompt);
    setCurrentTitle(report.name);
    setCurrentDescription(report.description);
    setCurrentHtml(report.html);
    setCurrentExtractedSpec(report.extractedSpec || extractReportSpecFromHtml(report.html, report.name, report.description));
    setConversationMessages([
      { role: "user", content: report.prompt },
      { role: "assistant", content: "Loaded saved report" },
    ]);
    setErrorText("");
  }

  function deleteReport(id: string) {
    setSavedReports((prev) => prev.filter((report) => report.id !== id));
    if (currentReportId === id) {
      startNewReport();
    }
  }

  function useExamplePrompt(text: string) {
    setPromptInput(text);
  }

  function downloadCurrentReport() {
    if (!currentHtml) {
      return;
    }
    const blob = new Blob([currentHtml], { type: "text/html" });
    const url = URL.createObjectURL(blob);
    const anchor = document.createElement("a");
    anchor.href = url;
    anchor.download = (currentTitle || "report").replace(/[^a-z0-9]/gi, "_").toLowerCase() + ".html";
    document.body.appendChild(anchor);
    anchor.click();
    document.body.removeChild(anchor);
    URL.revokeObjectURL(url);
  }

  function downloadExtractedSpec() {
    if (!currentExtractedSpec) {
      return;
    }

    const blob = new Blob([JSON.stringify(currentExtractedSpec, null, 2)], { type: "application/json" });
    const url = URL.createObjectURL(blob);
    const anchor = document.createElement("a");
    anchor.href = url;
    anchor.download = (currentTitle || "report-spec").replace(/[^a-z0-9]/gi, "_").toLowerCase() + ".json";
    document.body.appendChild(anchor);
    anchor.click();
    document.body.removeChild(anchor);
    URL.revokeObjectURL(url);
  }

  return (
    <div className="app-container">
      <aside className="left-panel">
        <div className="app-header">
          <h1>AI Report Builder</h1>
          <div className="app-subtitle">React Expanded SPA</div>
        </div>

        <div className="saved-reports-section">
          <h3>Saved Reports</h3>
          <div className="saved-reports-list">
            {savedReports.length === 0 && (
              <div className="empty-state-small">No reports yet. Describe one below to get started.</div>
            )}
            {savedReports.map((report) => (
              <div
                key={report.id}
                className={`report-item ${currentReportId === report.id ? "active" : ""}`}>
                <div className="report-item-info" onClick={() => loadReport(report)}>
                  <div className="report-item-name">{report.name}</div>
                  {report.description && <div className="report-item-desc">{report.description}</div>}
                  <div className="report-item-date">{new Date(report.createdOn).toLocaleString()}</div>
                </div>
                <button className="delete-btn" onClick={() => deleteReport(report.id)}>
                  ×
                </button>
              </div>
            ))}
          </div>
        </div>

        <div className="divider" />

        <div className="prompt-section">
          <div className={`prompt-section-header ${isEditMode ? "visible" : ""}`}>
            <span className="edit-mode-label">Editing report</span>
            <button className="new-report-link" onClick={startNewReport}>+ New Report</button>
          </div>

          <textarea
            className="prompt-textarea"
            value={promptInput}
            onChange={(event) => setPromptInput(event.target.value)}
            placeholder={isEditMode ? "Describe changes to the report..." : "Describe the report you want..."}
          />

          <div className={`example-prompts ${isEditMode ? "hidden" : ""}`}>
            <span className="example-prompts-label">Try an example</span>
            <button
              className="example-prompt-chip"
              onClick={() =>
                useExamplePrompt(
                  "A dashboard showing new leads by source, status reason breakdown, and conversion rate over the last 90 days.",
                )
              }>
              Leads dashboard with conversion trend
            </button>
            <button
              className="example-prompt-chip"
              onClick={() =>
                useExamplePrompt(
                  "An opportunity pipeline dashboard with stage breakdown, expected revenue by close date, and win/loss trends.",
                )
              }>
              Opportunity pipeline dashboard
            </button>
          </div>

          <button className="generate-btn" onClick={handleGenerate} disabled={isLoading}>
            {isLoading ? "Working..." : isEditMode ? "Update" : "Generate"}
          </button>
        </div>
      </aside>

      <section className="right-panel">
        <div className={`toolbar ${currentHtml || errorText ? "visible" : ""}`}>
          <span className="toolbar-title">{currentTitle || "Report Preview"}</span>
          <button className="toolbar-btn secondary" onClick={() => setShowDiagnostics((prev) => !prev)}>
            {showDiagnostics ? "Hide Debug" : "Show Debug"}
          </button>
          {!accessToken && (
            <button className="toolbar-btn secondary" onClick={handleSignIn} disabled={isSigningIn}>
              {isSigningIn ? "Signing in..." : "Sign in"}
            </button>
          )}
          <button className="toolbar-btn primary" onClick={handleSaveLocal} disabled={!currentHtml}>Save</button>
          <button className="toolbar-btn secondary" onClick={downloadCurrentReport} disabled={!currentHtml}>Download</button>
          <button className="toolbar-btn secondary" onClick={downloadExtractedSpec} disabled={!currentExtractedSpec}>Download JSON</button>
          <button
            className="toolbar-btn secondary"
            onClick={() => setIsFullscreen((prev) => !prev)}
            disabled={!currentHtml}>
            {isFullscreen ? "Exit Full" : "Full Screen"}
          </button>
        </div>

        {showDiagnostics && (
          <div className="diagnostics-panel">
            <div className="diagnostics-row"><strong>API URL:</strong> <span>{reportApiUrl}</span></div>
            <div className="diagnostics-row"><strong>Proxy API Target:</strong> <span>{appConfig.proxyApiTarget || "(not set)"}</span></div>
            <div className="diagnostics-row"><strong>Function Key Set:</strong> <span>{appConfig.functionsKey ? "Yes" : "No"}</span></div>
            <div className="diagnostics-row"><strong>Response Mode:</strong> <span>HTML only</span></div>
            <div className="diagnostics-row"><strong>Dataverse Token Present:</strong> <span>{accessToken ? "Yes" : "No"}</span></div>
            <div className="diagnostics-row"><strong>Signed In User:</strong> <span>{signedInUser || "Not signed in"}</span></div>
            <div className="diagnostics-row"><strong>Extracted Query Count:</strong> <span>{currentExtractedSpec?.queries.length || 0}</span></div>
            <div className="diagnostics-row"><strong>Extracted Section Count:</strong> <span>{currentExtractedSpec?.sections.length || 0}</span></div>
          </div>
        )}
        {authError && <div className="error-display visible"><div className="error-message">{authError}</div></div>}
        {errorText && <div className="error-display visible"><div className="error-message">{errorText}</div></div>}

        {!currentHtml && !errorText && (
          <div className="empty-state">
            <div className="empty-state-icon">📊</div>
            <p>Enter a prompt to generate an HTML report</p>
          </div>
        )}

        {currentHtml && (
          <div className={`report-container ${isFullscreen ? "fullscreen" : ""}`}>
            <iframe
              title="Report Preview"
              id="reportFrame"
              srcDoc={injectPreviewAuth(currentHtml, accessToken)}
              sandbox="allow-scripts allow-same-origin allow-popups allow-popups-to-escape-sandbox"
            />
          </div>
        )}
      </section>
    </div>
  );
}

export default App;
