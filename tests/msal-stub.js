// MSAL ปลอม ควบคุมผ่าน localStorage['__msalCfg'] บันทึกการเรียกไว้ใน localStorage['__msalLog']
window.msal = (() => {
  class InteractionRequiredAuthError extends Error {}
  const C = () => JSON.parse(localStorage.getItem('__msalCfg') || '{}');
  const log = (...a) => { const L = JSON.parse(localStorage.getItem('__msalLog') || '[]'); L.push(a); localStorage.setItem('__msalLog', JSON.stringify(L)); };
  class PublicClientApplication {
    constructor(cfg){ log('ctor', cfg.auth.clientId, cfg.auth.authority, cfg.auth.redirectUri); }
    async initialize(){ if (C().initThrows) throw new Error('init broke'); }
    async handleRedirectPromise(){ if (C().redirectThrows) throw new Error('user_cancelled: User cancelled the flow.'); return null; }
    getAllAccounts(){ return C().accounts || []; }
    async acquireTokenSilent(req){
      const q = C().silentQueue || []; let m = q.length ? q.shift() : (C().silent || 'ok');
      if (q.length || (C().silentQueue || []).length){ const c = C(); c.silentQueue = q; localStorage.setItem('__msalCfg', JSON.stringify(c)); }
      log('silent', m, !!req.forceRefresh);
      if (m === 'ire') throw new InteractionRequiredAuthError('interaction_required');
      if (m === 'net') throw new Error('no_network_connectivity');
      return {accessToken: 'TOKEN'};
    }
    async acquireTokenRedirect(){ log('acquireTokenRedirect'); }
    async loginRedirect(){ log('loginRedirect'); }
  }
  return {PublicClientApplication, InteractionRequiredAuthError};
})();
