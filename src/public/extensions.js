// extensions.js — mail-hub 面板扩展：统一收件
//
// boot.js 在启动流程末尾动态插入 <script src="/extensions.js">，
// 缺失时服务端返回空脚本，所以这个文件可以不存在，也不影响上游功能。
// 本扩展只读：仅调用 /api 的 GET 接口，不写任何服务端数据。

(function () {
  'use strict';
  if (window.__MHU_UNIFIED_LOADED__) return;
  window.__MHU_UNIFIED_LOADED__ = '1.0.0';

  var PREFIX = 'mhu';
  var CFG = {
    concurrency: 3,      // 同时请求的账号数，别调太高，Outlook Graph 会限流
    perAccount: 10,      // 每个账号拉最近多少封
    refreshMs: 30000,    // 自动刷新间隔
    maxAccounts: 25      // 默认最多拉多少个账号（可在界面里改）
  };

  var state = {
    accounts: [],
    rows: [],
    filterAcct: '',
    q: '',
    auto: localStorage.getItem(PREFIX + '.auto') === '1',
    maxAccounts: Number(localStorage.getItem(PREFIX + '.max')) || CFG.maxAccounts,
    loading: false,
    expanded: '',
    lastAt: 0,
    failed: []
  };

  /* ---------------- 基础工具 ---------------- */

  function getToken() {
    return localStorage.getItem('token') || sessionStorage.getItem('token') || '';
  }

  function api(path, opts) {
    opts = opts || {};
    var token = getToken();
    if (!token) return Promise.reject(new Error('未登录：请先在面板用管理员密钥登录'));
    var headers = { 'Content-Type': 'application/json' };
    headers['Authorization'] = 'Bearer ' + token;
    if (opts.headers) Object.keys(opts.headers).forEach(function (k) { headers[k] = opts.headers[k]; });
    return fetch('/api' + path, {
      method: opts.method || 'GET',
      headers: headers,
      body: opts.body,
      cache: 'no-store',
      signal: AbortSignal.timeout(opts.timeout || 20000)
    }).then(function (res) {
      if (res.status === 401) throw new Error('401 密钥失效，请重新登录面板');
      return res.json().catch(function () { return {}; }).then(function (data) {
        if (!res.ok) throw new Error(data.error || ('HTTP ' + res.status));
        return data;
      });
    });
  }

  function pool(items, limit, worker) {
    var i = 0;
    var runners = [];
    var n = Math.min(limit, items.length);
    for (var k = 0; k < n; k++) {
      runners.push((function () {
        function next() {
          if (i >= items.length) return Promise.resolve();
          var idx = i++;
          return Promise.resolve(worker(items[idx], idx)).then(next, next);
        }
        return next();
      })());
    }
    return Promise.all(runners);
  }

  function esc(s) {
    return String(s == null ? '' : s)
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  }

  function shortFrom(from) {
    if (!from) return '(未知发件人)';
    var m = /^\s*"?([^"<]*?)"?\s*<([^>]+)>\s*$/.exec(from);
    if (m) return (m[1] || m[2]).trim() || m[2];
    return from.trim();
  }

  function fmtTime(iso) {
    var d = new Date(iso);
    if (!iso || isNaN(d.getTime())) return '—';
    function p(n) { return n < 10 ? '0' + n : '' + n; }
    return p(d.getMonth() + 1) + '-' + p(d.getDate()) + ' ' + p(d.getHours()) + ':' + p(d.getMinutes());
  }

  function stamp() {
    var d = new Date();
    function p(n) { return n < 10 ? '0' + n : '' + n; }
    return p(d.getHours()) + ':' + p(d.getMinutes()) + ':' + p(d.getSeconds());
  }

  /* ---------------- 验证码提取 ---------------- */

  function extractCode(subject, excerpt) {
    var text = [subject || '', excerpt || ''].join('\n');
    if (!text.trim()) return '';

    var labeled = /(?:验证码|校验码|动态码|确认码|安全码|verification\s*code|passcode|one[-\s]*time\s*code|\bcode\b|\bpin\b)[^A-Za-z0-9]{0,14}([A-Za-z0-9]{4,8})/i.exec(text);
    if (labeled) return labeled[1].toUpperCase();

    var six = /(^|[^0-9])(\d{6})([^0-9]|$)/.exec(text);
    if (six) return six[2];

    var mixed = /(^|[^A-Za-z0-9])((?=[A-Za-z0-9]{6,8}(?:[^A-Za-z0-9]|$))(?=[^A-Za-z0-9]*[A-Za-z])(?=[^A-Za-z0-9]*[0-9])[A-Za-z0-9]{6,8})([^A-Za-z0-9]|$)/.exec(text);
    if (mixed) return mixed[2].toUpperCase();

    return '';
  }

  /* ---------------- 数据加载 ---------------- */

  function load() {
    if (state.loading) return Promise.resolve();
    state.loading = true;
    state.failed = [];
    setStatus('正在读取账号列表…');

    return api('/outlook/accounts').then(function (data) {
      var accounts = (data.accounts || []).filter(function (a) {
        return ['invalid', 'no_token', 'pending_oauth'].indexOf(a.token_status) === -1;
      });
      accounts.sort(function (a, b) {
        return String(b.token_renewed_at || b.last_checked_at || '').localeCompare(String(a.token_renewed_at || a.last_checked_at || ''));
      });
      state.accounts = accounts;
      renderAccountOptions();

      var take = accounts.slice(0, Math.max(1, state.maxAccounts));
      setStatus('正在拉取 ' + take.length + '/' + accounts.length + ' 个账号的收件…');

      var all = [];
      var done = 0;
      return pool(take, CFG.concurrency, function (a) {
        return api('/outlook/accounts/' + encodeURIComponent(a.email) + '/mailbox?limit=' + CFG.perAccount)
          .then(function (box) {
            (box.messages || []).forEach(function (m) {
              all.push({
                key: a.email + '|' + m.id,
                acct: a.email,
                id: m.id,
                from: m.from || '',
                subject: m.subject || '(无主题)',
                excerpt: m.excerpt || '',
                receivedAt: m.receivedAt || '',
                recipient: m.recipientAddress || '',
                code: extractCode(m.subject, m.excerpt)
              });
            });
          })
          .catch(function (err) {
            state.failed.push(a.email + ': ' + (err && err.message ? err.message : '失败'));
          })
          .then(function () {
            done++;
            setStatus('正在拉取 ' + done + '/' + take.length + ' 个账号…');
          });
      }).then(function () {
        all.sort(function (x, y) {
          var tx = Date.parse(x.receivedAt) || 0;
          var ty = Date.parse(y.receivedAt) || 0;
          if (tx !== ty) return ty - tx;
          return x.key < y.key ? -1 : 1;
        });
        state.rows = all;
        state.lastAt = Date.now();
        renderRows();
        var msg = take.length + ' 个账号 · ' + all.length + ' 封 · ' + stamp() + ' 更新';
        if (state.failed.length) msg += ' · ' + state.failed.length + ' 个失败';
        setStatus(msg, state.failed);
      });
    }).catch(function (err) {
      setStatus('加载失败：' + (err && err.message ? err.message : err), [String(err && err.message)]);
    }).then(function () {
      state.loading = false;
    });
  }

  /* ---------------- 界面 ---------------- */

  var root, listEl, statusEl, acctSel, qInput, autoBox, maxInput;

  function build() {
    root = document.createElement('div');
    root.className = 'mhu-root';
    root.innerHTML = [
      '<button class="mhu-fab" type="button" title="统一收件">',
      '  <span class="mhu-fab-ico">✉</span><span>统一收件</span>',
      '</button>',
      '<div class="mhu-overlay" hidden>',
      '  <div class="mhu-panel" role="dialog" aria-label="统一收件">',
      '    <header class="mhu-head">',
      '      <div class="mhu-title">统一收件<span class="mhu-sub">所有 Outlook 账号的最新邮件</span></div>',
      '      <button class="mhu-x" type="button" title="关闭">×</button>',
      '    </header>',
      '    <div class="mhu-bar">',
      '      <select class="mhu-sel" title="按邮箱筛选"></select>',
      '      <input class="mhu-q" type="search" placeholder="搜发件人 / 主题 / 验证码">',
      '      <label class="mhu-auto"><input type="checkbox"> 自动刷新</label>',
      '      <label class="mhu-max" title="最多拉取多少个账号">上限<input type="number" min="1" step="1"></label>',
      '      <button class="mhu-btn mhu-refresh" type="button">刷新</button>',
      '    </div>',
      '    <div class="mhu-cols">',
      '      <span>时间</span><span>收件邮箱</span><span>发件人</span><span>主题</span><span>验证码</span>',
      '    </div>',
      '    <div class="mhu-list"></div>',
      '    <footer class="mhu-status"></footer>',
      '  </div>',
      '</div>'
    ].join('');

    document.body.appendChild(root);

    listEl = root.querySelector('.mhu-list');
    statusEl = root.querySelector('.mhu-status');
    acctSel = root.querySelector('.mhu-sel');
    qInput = root.querySelector('.mhu-q');
    autoBox = root.querySelector('.mhu-auto input');
    maxInput = root.querySelector('.mhu-max input');

    autoBox.checked = state.auto;
    maxInput.value = String(state.maxAccounts);

    root.querySelector('.mhu-fab').addEventListener('click', open);
    root.querySelector('.mhu-x').addEventListener('click', close);
    root.querySelector('.mhu-refresh').addEventListener('click', function () { load(); });

    acctSel.addEventListener('change', function () {
      state.filterAcct = acctSel.value;
      renderRows();
    });

    qInput.addEventListener('input', function () {
      state.q = qInput.value;
      renderRows();
    });

    autoBox.addEventListener('change', function () {
      state.auto = autoBox.checked;
      localStorage.setItem(PREFIX + '.auto', state.auto ? '1' : '0');
      schedule();
    });

    maxInput.addEventListener('change', function () {
      var v = Math.max(1, Math.min(500, Number(maxInput.value) || CFG.maxAccounts));
      state.maxAccounts = v;
      maxInput.value = String(v);
      localStorage.setItem(PREFIX + '.max', String(v));
      load();
    });

    document.addEventListener('keydown', function (e) {
      if (e.key === 'Escape' && !root.querySelector('.mhu-overlay').hidden) close();
    });

    root.querySelector('.mhu-overlay').addEventListener('click', function (e) {
      if (e.target === root.querySelector('.mhu-overlay')) close();
    });

    renderAccountOptions();
    setStatus('点「刷新」开始拉取');
  }

  function open() {
    root.querySelector('.mhu-overlay').hidden = false;
    document.documentElement.style.overflow = 'hidden';
    var token = getToken();
    if (!token) {
      setStatus('未登录：请先在面板用管理员密钥登录，再回来点刷新', ['no token']);
      return;
    }
    if (!state.rows.length && !state.loading) load();
    schedule();
  }

  function close() {
    root.querySelector('.mhu-overlay').hidden = true;
    document.documentElement.style.overflow = '';
    if (state.timer) { clearTimeout(state.timer); state.timer = null; }
  }

  function schedule() {
    if (state.timer) { clearTimeout(state.timer); state.timer = null; }
    if (!state.auto) return;
    if (root.querySelector('.mhu-overlay').hidden) return;
    state.timer = setTimeout(function () {
      load().then(function () { schedule(); });
    }, CFG.refreshMs);
  }

  function renderAccountOptions() {
    var html = ['<option value="">全部邮箱（' + state.accounts.length + '）</option>'];
    state.accounts.forEach(function (a) {
      html.push('<option value="' + esc(a.email) + '">' + esc(a.email) + '</option>');
    });
    acctSel.innerHTML = html.join('');
    acctSel.value = state.filterAcct;
  }

  function currentRows() {
    var q = state.q.trim().toLowerCase();
    return state.rows.filter(function (r) {
      if (state.filterAcct && r.acct !== state.filterAcct) return false;
      if (!q) return true;
      return (r.from + ' ' + r.subject + ' ' + r.code + ' ' + r.acct + ' ' + r.recipient).toLowerCase().indexOf(q) !== -1;
    });
  }

  function renderRows() {
    var rows = currentRows();
    if (!rows.length) {
      listEl.innerHTML = '<div class="mhu-empty">' + (state.rows.length ? '没有匹配的邮件' : '还没有数据，点刷新') + '</div>';
      return;
    }
    var out = [];
    for (var i = 0; i < rows.length; i++) {
      var r = rows[i];
      out.push(
        '<div class="mhu-row" data-key="' + esc(r.key) + '">' +
        '<span class="mhu-t">' + fmtTime(r.receivedAt) + '</span>' +
        '<span class="mhu-a" title="' + esc(r.acct) + '">' + esc(r.acct) + '</span>' +
        '<span class="mhu-f" title="' + esc(r.from) + '">' + esc(shortFrom(r.from)) + '</span>' +
        '<span class="mhu-s" title="' + esc(r.subject) + '">' + esc(r.subject) + '</span>' +
        (r.code
          ? '<span class="mhu-c"><button class="mhu-code" type="button" data-code="' + esc(r.code) + '" title="点击复制">' + esc(r.code) + '</button></span>'
          : '<span class="mhu-c mhu-nocode">—</span>') +
        '</div>'
      );
    }
    listEl.innerHTML = out.join('');
  }

  function setStatus(text, errors) {
    statusEl.textContent = text || '';
    statusEl.title = errors && errors.length ? errors.join('\n') : '';
    statusEl.classList.toggle('mhu-bad', !!(errors && errors.length));
  }

  /* ---------------- 正文展开 ---------------- */

  function onListClick(e) {
    var codeBtn = e.target.closest('.mhu-code');
    if (codeBtn) {
      e.stopPropagation();
      var code = codeBtn.getAttribute('data-code');
      navigator.clipboard.writeText(code).then(function () {
        codeBtn.textContent = '已复制';
        setTimeout(function () { codeBtn.textContent = code; }, 900);
      }).catch(function () {});
      return;
    }

    var row = e.target.closest('.mhu-row');
    if (!row) return;
    var key = row.getAttribute('data-key');
    var found = state.rows.filter(function (r) { return r.key === key; })[0];
    if (!found) return;

    if (state.expanded === key) {
      var old = listEl.querySelector('.mhu-detail');
      if (old) old.remove();
      state.expanded = '';
      return;
    }

    var prev = listEl.querySelector('.mhu-detail');
    if (prev) prev.remove();
    state.expanded = key;

    var box = document.createElement('div');
    box.className = 'mhu-detail';
    box.innerHTML = '<div class="mhu-loading">正在读取正文…</div>';
    row.insertAdjacentElement('afterend', box);

    api('/outlook/accounts/' + encodeURIComponent(found.acct) + '/mailbox/' + encodeURIComponent(found.id), { timeout: 25000 })
      .then(function (d) {
        var body = d.html || '';
        var text = d.text || '';
        box.innerHTML = '';
        var meta = document.createElement('div');
        meta.className = 'mhu-meta';
        meta.textContent = (d.from || found.from) + ' · ' + (d.subject || found.subject) + (found.recipient ? ' · 收件人 ' + found.recipient : '');
        box.appendChild(meta);

        var frame = document.createElement('iframe');
        frame.className = 'mhu-frame';
        frame.setAttribute('sandbox', 'allow-same-origin');
        frame.srcdoc = body || ('<pre style="white-space:pre-wrap;font:14px/1.6 system-ui">' + esc(text) + '</pre>');
        frame.addEventListener('load', function () {
          try {
            var h = frame.contentDocument.documentElement.scrollHeight;
            frame.style.height = Math.min(Math.max(160, h + 16), Math.round(window.innerHeight * 0.6)) + 'px';
          } catch (err) { frame.style.height = '320px'; }
        });
        box.appendChild(frame);
      })
      .catch(function (err) {
        box.innerHTML = '<div class="mhu-loading mhu-bad">正文读取失败：' + esc(err.message) + '</div>';
      });
  }

  /* ---------------- 样式 ---------------- */

  function style() {
    if (document.getElementById('mhu-style')) return;
    var css = [
      '.mhu-root{--bg:#fff;--fg:#1b1c1f;--mut:#6b7280;--line:#e7e8ec;--soft:#f6f7f9;--acc:#2f6fed;--bad:#c0392b;',
      'font:14px/1.45 -apple-system,BlinkMacSystemFont,"Segoe UI","PingFang SC","Microsoft YaHei",sans-serif;}',
      '@media (prefers-color-scheme:dark){.mhu-root{--bg:#17181c;--fg:#e8e9ec;--mut:#9aa0a8;--line:#2c2e34;--soft:#1f2126;--acc:#6f9bff;--bad:#ff8a7a;}}',
      '.mhu-fab{position:fixed;right:22px;bottom:22px;z-index:2147483000;display:flex;align-items:center;gap:8px;',
      'padding:11px 16px;border:1px solid var(--line);border-radius:999px;background:var(--bg);color:var(--fg);',
      'box-shadow:0 8px 24px rgba(0,0,0,.16);cursor:pointer;font:inherit;}',
      '.mhu-fab:hover{border-color:var(--acc);color:var(--acc);}',
      '.mhu-fab-ico{font-size:16px;}',
      '.mhu-overlay{position:fixed;inset:0;z-index:2147483001;background:rgba(8,10,14,.42);backdrop-filter:blur(3px);',
      'display:flex;align-items:center;justify-content:center;}',
      '.mhu-overlay[hidden]{display:none;}',
      '.mhu-panel{width:min(1180px,96vw);height:min(86vh,900px);background:var(--bg);color:var(--fg);',
      'border:1px solid var(--line);border-radius:16px;box-shadow:0 24px 64px rgba(0,0,0,.3);display:flex;flex-direction:column;overflow:hidden;}',
      '.mhu-head{display:flex;align-items:center;justify-content:space-between;padding:14px 18px;border-bottom:1px solid var(--line);}',
      '.mhu-title{font-weight:650;font-size:15px;display:flex;align-items:baseline;gap:10px;}',
      '.mhu-sub{font-weight:400;font-size:12px;color:var(--mut);}',
      '.mhu-x{width:32px;height:32px;border:0;border-radius:8px;background:transparent;color:var(--mut);font-size:20px;cursor:pointer;}',
      '.mhu-x:hover{background:var(--soft);color:var(--fg);}',
      '.mhu-bar{display:flex;align-items:center;gap:10px;padding:10px 18px;border-bottom:1px solid var(--line);flex-wrap:wrap;}',
      '.mhu-sel,.mhu-q,.mhu-max input{height:32px;border:1px solid var(--line);border-radius:8px;background:var(--bg);color:var(--fg);',
      'font:inherit;font-size:13px;padding:0 8px;outline:none;}',
      '.mhu-sel{max-width:280px;}',
      '.mhu-q{flex:1;min-width:180px;}',
      '.mhu-sel:focus,.mhu-q:focus,.mhu-max input:focus{border-color:var(--acc);}',
      '.mhu-auto,.mhu-max{display:flex;align-items:center;gap:6px;font-size:12px;color:var(--mut);white-space:nowrap;}',
      '.mhu-max input{width:64px;}',
      '.mhu-btn{height:32px;padding:0 14px;border:1px solid var(--line);border-radius:8px;background:var(--bg);color:var(--fg);',
      'font:inherit;font-size:13px;cursor:pointer;}',
      '.mhu-btn:hover{border-color:var(--acc);color:var(--acc);}',
      '.mhu-cols,.mhu-row{display:grid;grid-template-columns:88px 190px 150px minmax(0,1fr) 96px;gap:10px;align-items:center;}',
      '.mhu-cols{padding:8px 18px;font-size:11px;letter-spacing:.04em;text-transform:uppercase;color:var(--mut);border-bottom:1px solid var(--line);}',
      '.mhu-list{flex:1;overflow:auto;}',
      '.mhu-row{padding:9px 18px;border-bottom:1px solid var(--line);cursor:pointer;font-size:13px;}',
      '.mhu-row:hover{background:var(--soft);}',
      '.mhu-row>span{overflow:hidden;text-overflow:ellipsis;white-space:nowrap;}',
      '.mhu-t{color:var(--mut);font-variant-numeric:tabular-nums;font-size:12px;}',
      '.mhu-a{color:var(--mut);font-size:12px;}',
      '.mhu-s{color:var(--fg);}',
      '.mhu-code{border:1px solid var(--acc);background:transparent;color:var(--acc);border-radius:6px;padding:2px 8px;',
      'font:600 12px/1.6 ui-monospace,SFMono-Regular,Menlo,monospace;cursor:pointer;letter-spacing:.06em;}',
      '.mhu-code:hover{background:var(--acc);color:#fff;}',
      '.mhu-nocode{color:var(--mut);font-size:12px;}',
      '.mhu-detail{padding:0 18px 14px;background:var(--soft);border-bottom:1px solid var(--line);}',
      '.mhu-meta{padding:10px 0;font-size:12px;color:var(--mut);word-break:break-all;}',
      '.mhu-frame{width:100%;height:320px;border:1px solid var(--line);border-radius:8px;background:#fff;}',
      '.mhu-loading{padding:14px 0;font-size:13px;color:var(--mut);}',
      '.mhu-empty{padding:40px 18px;text-align:center;color:var(--mut);font-size:13px;}',
      '.mhu-status{padding:8px 18px;border-top:1px solid var(--line);font-size:12px;color:var(--mut);}',
      '.mhu-status.mhu-bad{color:var(--bad);}',
      '.mhu-bad{color:var(--bad)!important;}',
      '@media (max-width:720px){.mhu-cols,.mhu-row{grid-template-columns:70px 1fr 84px;}.mhu-a,.mhu-cols span:nth-child(2){display:none;}}'
    ].join('');
    var el = document.createElement('style');
    el.id = 'mhu-style';
    el.textContent = css;
    document.head.appendChild(el);
  }

  /* ---------------- 启动 ---------------- */

  function boot() {
    if (!document.body || document.querySelector('.mhu-root')) return;
    style();
    build();
    listEl.addEventListener('click', onListClick);
  }

  // 扩展到得比登录早：先等 token 出现，再注入界面
  function whenAuthed() {
    if (!getToken()) {
      setTimeout(whenAuthed, 1500);
      return;
    }
    boot();
  }

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', whenAuthed);
  } else {
    whenAuthed();
  }

  // SPA 重渲染或退出再登录后，入口掉了就补回来
  setInterval(function () {
    if (!getToken()) return;
    if (!document.querySelector('.mhu-root') && document.body) boot();
  }, 4000);
})();
