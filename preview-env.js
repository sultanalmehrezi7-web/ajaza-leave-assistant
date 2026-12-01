/* Local preview adapter: runs Logic.gs in the browser with localStorage instead of Google Sheets. */
(function () {
  var KEY = 'ajaza_preview_db_v1', OUT = 'ajaza_preview_outbox_v1', AIK = 'ajaza_gemini_key';
  function p2(n) { return ('0' + n).slice(-2); }
  function today() { var d = new Date(); return d.getFullYear() + '-' + p2(d.getMonth() + 1) + '-' + p2(d.getDate()); }
  function save() { try { localStorage.setItem(KEY, JSON.stringify(data)); } catch (e) { } }
  function load() {
    try { var j = JSON.parse(localStorage.getItem(KEY)); if (j && j.Requests) return j; } catch (e) { }
    var d = LMS.seed(today()); d.seededOn = today(); return d;
  }
  var data = load(); save();
  var db = {
    all: function (t) { return (data[t] || []).map(function (r) { return Object.assign({}, r); }); },
    insert: function (t, o) { (data[t] = data[t] || []).push(Object.assign({}, o)); save(); },
    update: function (t, f, id, patch) {
      var r = (data[t] || []).filter(function (x) { return String(x[f]).toUpperCase() === String(id).toUpperCase(); })[0];
      if (!r) return false; Object.assign(r, patch); save(); return true;
    }
  };
  var sessions = {
    get: function (k) { try { return sessionStorage.getItem('ajz_' + k); } catch (e) { return null; } },
    put: function (k, v) { try { sessionStorage.setItem('ajz_' + k, String(v)); } catch (e) { } },
    del: function (k) { try { sessionStorage.removeItem('ajz_' + k); } catch (e) { } }
  };
  function outbox() { try { return JSON.parse(localStorage.getItem(OUT)) || []; } catch (e) { return []; } }
  function mail(m) {
    var o = outbox();
    o.unshift({ id: Date.now() + '-' + o.length, at: new Date().toISOString(), to: m.to, subject: m.subject, html: m.html, intendedFor: m.intendedFor });
    try { localStorage.setItem(OUT, JSON.stringify(o.slice(0, 60))); } catch (e) { }
  }
  // Your Gemini key for the LOCAL preview only. Don't share this file; delete the key after the course.
  var DEFAULT_KEY = ''; // add your own key in Preview settings, never commit it
  function key() { try { var k = localStorage.getItem(AIK); return k === null ? DEFAULT_KEY : k; } catch (e) { return DEFAULT_KEY; } }
  function gemini(req) { // synchronous request keeps Logic.gs identical to the Apps Script version
    var x = new XMLHttpRequest();
    x.open('POST', 'https://generativelanguage.googleapis.com/v1beta/models/' + encodeURIComponent(req.model) + ':generateContent?key=' + encodeURIComponent(key()), false);
    x.setRequestHeader('Content-Type', 'application/json');
    x.send(JSON.stringify(LMS.geminiBody(req)));
    if (x.status !== 200) throw new Error('Gemini HTTP ' + x.status + ': ' + String(x.responseText).slice(0, 200));
    var json = JSON.parse(x.responseText);
    return req.raw ? json : LMS.geminiText(json);
  }
  function env() {
    return {
      db: db, today: today,
      stamp: function () { var d = new Date(); return today() + ' ' + p2(d.getHours()) + ':' + p2(d.getMinutes()); },
      uuid: function () { return (window.crypto && crypto.randomUUID) ? crypto.randomUUID() : Math.random().toString(36).slice(2) + Date.now().toString(36); },
      sessions: sessions, mail: mail, ai: key() ? gemini : null, calendar: null,
      appUrl: function () { return ''; }, platform: 'Local preview'
    };
  }
  window.LocalServer = {
    call: function (n, t, p) { return LMS.handle(env(), n, t, p); },
    outbox: outbox,
    clearOutbox: function () { localStorage.removeItem(OUT); },
    reset: function () { data = LMS.seed(today()); data.seededOn = today(); save(); localStorage.removeItem(OUT); },
    getKey: key,
    setKey: function (k) { if (k) localStorage.setItem(AIK, k); else localStorage.removeItem(AIK); },
    data: function () { return data; }
  };
})();
