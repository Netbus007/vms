/* PPAI CENTRAL AUTHENTICATION — shared by all protected pages */
(function (w, d) {
  'use strict';
  var API_URL = 'https://script.google.com/macros/s/AKfycbx9oBehFO9PApRCvdLTl7adSc4VRKfGvGOHJ5LsAVdnzQXEif0caZA_MJOZX3qKLFmLIA/exec';
  var LOGIN_URL = 'https://alamidaman.github.io/vms/admin/';
  var TOKEN_KEY = 'PPAI_SESSION_TOKEN';
  function request(params) {
    return new Promise(function(resolve, reject) {
      var cb = 'ppaiAuth_' + Date.now() + '_' + Math.floor(Math.random()*100000);
      var script = d.createElement('script'), settled = false;
      var timer = w.setTimeout(function(){finish(new Error('Semakan login tamat masa.'));},15000);
      function finish(err, data) {
        if (settled) return; settled = true; w.clearTimeout(timer); delete w[cb]; script.remove();
        err ? reject(err) : resolve(data);
      }
      w[cb] = function(data){finish(null,data);};
      script.onerror = function(){finish(new Error('Tidak dapat menghubungi pengesahan login PPAI.'));};
      script.src = API_URL + '?' + new URLSearchParams(Object.assign({},params,{callback:cb})).toString();
      d.head.appendChild(script);
    });
  }
  function redirect(clear) {
    if (clear) sessionStorage.removeItem(TOKEN_KEY);
    w.location.replace(LOGIN_URL);
  }
  var incoming = new URL(w.location.href).searchParams.get('token');
  if (incoming) {
    sessionStorage.setItem(TOKEN_KEY, incoming);
    var clean = new URL(w.location.href); clean.searchParams.delete('token');
    w.history.replaceState({}, d.title, clean.pathname + clean.search + clean.hash);
  }
  var token = sessionStorage.getItem(TOKEN_KEY) || '';
  var ready = (async function(){
    if (!token) { redirect(false); throw new Error('Sila log masuk terlebih dahulu.'); }
    var result = await request({action:'api', task:'me', token:token});
    if (!result || result.success !== true || !result.user) {
      redirect(true); throw new Error('Sesi login tidak sah atau telah tamat.');
    }
    w.PPAI_USER = result.user;
    return result.user;
  })();
  w.PPAIAuth = {
    ready: ready,
    getToken: function(){ return sessionStorage.getItem(TOKEN_KEY) || ''; },
    getUser: function(){ return w.PPAI_USER || null; },
    request: request,
    logout: async function(){
      var t = sessionStorage.getItem(TOKEN_KEY) || '';
      try { if (t) await request({action:'api',task:'logout',token:t}); } catch(e) {}
      redirect(true);
    },
    loginUrl: LOGIN_URL
  };
})(window, document);
