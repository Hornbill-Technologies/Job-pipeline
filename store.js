/* Job Pipeline — Microsoft sign-in (MSAL, with Teams nested app auth) + SharePoint list storage via Microsoft Graph. */
window.Store = (() => {
  const C = window.PIPELINE_CONFIG || {};
  const SCOPES = ["User.Read", "Sites.ReadWrite.All"];
  const GRAPH = "https://graph.microsoft.com/v1.0";
  let pca = null, account = null, teamsCtx = null, inTeams = false;
  let siteId = null, listIds = {}, itemIds = new Map(), cfgItemId = null;

  const base = location.origin + location.pathname.replace(/[^/]*$/, "");

  async function initTeams() {
    if (!window.microsoftTeams) return;
    try {
      await Promise.race([microsoftTeams.app.initialize(), new Promise((_, r) => setTimeout(() => r(new Error("timeout")), 3000))]);
      teamsCtx = await microsoftTeams.app.getContext();
      inTeams = true;
      try { microsoftTeams.app.notifySuccess(); } catch (e) {}
    } catch (e) { inTeams = false; }
  }

  async function initMsal() {
    if (!window.msal) throw new Error("Sign-in library failed to load.");
    const conf = {
      auth: { clientId: C.clientId, authority: "https://login.microsoftonline.com/" + C.tenantId, redirectUri: base + "redirect.html" },
      cache: { cacheLocation: "localStorage" }
    };
    if (inTeams && msal.createNestablePublicClientApplication) {
      pca = await msal.createNestablePublicClientApplication(conf);   // falls back to standard auth where NAA isn't supported
    } else if (msal.PublicClientApplication.createPublicClientApplication) {
      pca = await msal.PublicClientApplication.createPublicClientApplication(conf);
    } else {
      pca = new msal.PublicClientApplication(conf); await pca.initialize();
    }
    account = pca.getActiveAccount() || pca.getAllAccounts()[0] || null;
  }

  const loginHint = () => teamsCtx && teamsCtx.user && (teamsCtx.user.loginHint || teamsCtx.user.userPrincipalName);

  async function token(interactive) {
    if (account) {
      try { return (await pca.acquireTokenSilent({ scopes: SCOPES, account })).accessToken; } catch (e) {}
    }
    if (loginHint()) {
      try { const r = await pca.ssoSilent({ scopes: SCOPES, loginHint: loginHint() }); setAcct(r.account); return r.accessToken; } catch (e) {}
    }
    if (!interactive) { const err = new Error("Sign-in needed"); err.needSignIn = true; throw err; }
    const r = await pca.acquireTokenPopup({ scopes: SCOPES, loginHint: loginHint() || undefined });
    setAcct(r.account); return r.accessToken;
  }
  function setAcct(a) { account = a; try { pca.setActiveAccount(a); } catch (e) {} }

  async function g(method, path, body, interactive) {
    const t = await token(interactive);
    const r = await fetch(path.startsWith("http") ? path : GRAPH + path, {
      method, headers: { Authorization: "Bearer " + t, "Content-Type": "application/json" },
      body: body ? JSON.stringify(body) : undefined
    });
    if (r.status === 204) return null;
    const j = await r.json().catch(() => null);
    if (!r.ok) { const e = new Error((j && j.error && j.error.message) || ("HTTP " + r.status)); e.status = r.status; throw e; }
    return j;
  }

  async function resolveSite() {
    const url = C.siteUrl || (teamsCtx && teamsCtx.sharePointSite && teamsCtx.sharePointSite.teamSiteUrl);
    if (!url) throw new Error("No SharePoint site found. Add the app as a tab in a Team channel, or set siteUrl in config.js.");
    const u = new URL(url);
    const path = u.pathname.replace(/\/$/, "");
    const s = await g("GET", path ? `/sites/${u.hostname}:${path}` : `/sites/${u.hostname}`);
    siteId = s.id;
    return url;
  }

  async function ensureList(name) {
    try { const l = await g("GET", `/sites/${siteId}/lists/${encodeURIComponent(name)}`); return l.id; }
    catch (e) {
      if (e.status !== 404) throw e;
      const l = await g("POST", `/sites/${siteId}/lists`, {
        displayName: name,
        columns: [{ name: "Data", text: { allowMultipleLines: true, textType: "plain" } }],
        list: { template: "genericList" }
      });
      return l.id;
    }
  }

  async function allItems(listId) {
    let url = `/sites/${siteId}/lists/${listId}/items?expand=fields(select=Title,Data)&$top=500`, out = [];
    while (url) { const j = await g("GET", url); out = out.concat(j.value || []); url = j["@odata.nextLink"] || null; }
    return out;
  }

  return {
    get inTeams() { return inTeams; },
    get teamsContext() { return teamsCtx; },
    get userName() { return (account && (account.name || account.username)) || (teamsCtx && teamsCtx.user && teamsCtx.user.userPrincipalName) || ""; },

    async init() {
      await initTeams();
      if (!C.clientId || /^0{8}-/.test(C.clientId)) throw new Error("The app isn't configured yet: set clientId and tenantId in config.js.");
      await initMsal();
    },
    async connect(interactive) {
      await token(interactive);
      const url = await resolveSite();
      listIds.jobs = await ensureList(C.jobsList || "PipelineJobs");
      listIds.cfg = await ensureList(C.configList || "PipelineConfig");
      // A missing change log must not stop the app; addLog/loadLog try again and report the error.
      try { listIds.log = await ensureList(C.logList || "PipelineLog"); } catch (e) {}
      return url;
    },
    async load() {
      const [ji, ci] = await Promise.all([allItems(listIds.jobs), allItems(listIds.cfg)]);
      const jobs = [];
      itemIds = new Map();
      for (const it of ji) {
        const f = it.fields || {};
        try { const j = JSON.parse(f.Data || "null"); if (j && f.Title) { j.id = f.Title; j.tasks = j.tasks || []; jobs.push(j); itemIds.set(f.Title, it.id); } } catch (e) {}
      }
      let cfg = null;
      const c = ci.find(it => it.fields && it.fields.Title === "main");
      if (c) { cfgItemId = c.id; try { cfg = JSON.parse(c.fields.Data || "null"); } catch (e) {} }
      return { jobs, cfg };
    },
    async saveJob(job) {
      const data = JSON.stringify(Object.assign({}, job, { id: undefined }));
      const itemId = itemIds.get(job.id);
      if (itemId) await g("PATCH", `/sites/${siteId}/lists/${listIds.jobs}/items/${itemId}/fields`, { Data: data });
      else { const r = await g("POST", `/sites/${siteId}/lists/${listIds.jobs}/items`, { fields: { Title: job.id, Data: data } }); itemIds.set(job.id, r.id); }
    },
    async deleteJob(id) {
      const itemId = itemIds.get(id);
      if (itemId) { await g("DELETE", `/sites/${siteId}/lists/${listIds.jobs}/items/${itemId}`); itemIds.delete(id); }
    },
    async addLog(entry) {
      if (!listIds.log) listIds.log = await ensureList(C.logList || "PipelineLog");
      const title = String(entry.no || entry.job || entry.area || "change").slice(0, 200);
      await g("POST", `/sites/${siteId}/lists/${listIds.log}/items`, { fields: { Title: title, Data: JSON.stringify(entry) } });
    },
    async loadLog() {
      if (!listIds.log) listIds.log = await ensureList(C.logList || "PipelineLog");
      const out = [];
      for (const it of await allItems(listIds.log)) {
        try { const e = JSON.parse((it.fields || {}).Data || "null"); if (e) out.push(e); } catch (x) {}
      }
      return out;
    },
    async saveCfg(cfg) {
      const data = JSON.stringify(cfg);
      if (cfgItemId) await g("PATCH", `/sites/${siteId}/lists/${listIds.cfg}/items/${cfgItemId}/fields`, { Data: data });
      else { const r = await g("POST", `/sites/${siteId}/lists/${listIds.cfg}/items`, { fields: { Title: "main", Data: data } }); cfgItemId = r.id; }
    }
  };
})();
