// extensions.js — mail-hub 面板扩展：统一收件（边栏版）
//
// boot.js 在启动流程末尾动态插入 <script src="/extensions.js">，
// 缺失时服务端返回空脚本，所以这个文件可以不存在，也不影响上游功能。
// 本扩展：前端只读；唯一后端调用是 GET /api/outlook/ext/credentials（管理员态只读）。

(function () {
  'use strict';
  if (window.__MHU_UNIFIED_LOADED__) return;
  window.__MHU_UNIFIED_LOADED__ = '2.0.0';

  var PREFIX = 'mhu';
  var PAGE_SIZE = 10;   // 「全部」每页条数
  var LATEST = 5;       // 「最后 5 封」

  var SERVICES = [
    { id: 'outlook', label: 'Outlook 账号' },
    { id: 'icloud', label: 'iCloud 别名' },
    { id: 'inbox', label: '临时邮箱' }
  ];

  var state = {
    svc: localStorage.getItem(PREFIX + '.svc') || 'outlook',
    view: 'latest',
    q: '',
    accounts: {},          // svc -> [{ id, label, sub, badge }]
    picked: {},            // svc -> id
    rows: [],
    nextToken: null,
    truncated: false,
    creds: null,           // email -> password（懒加载）
    seq: 0,
    loading: false
  };

  /* ---------------- 基础工具 ---------------- */

  /*
   * Outlook 读信有「全渠道共享」的轮询配额：服务端 rate-limiter 的 pollPerMinute=30，
   * 且一次 mailbox 列表请求实际消耗 2 个（Inbox + Junk 各读一次上游）。
   * 即全站每分钟最多约 15 次刷新，超了就是 429 "Outlook poll rate limit exceeded"。
   * 这里两个对策：60 秒结果缓存（来回切邮箱不打网络）+ 客户端配额排队（不去撞 429）。
   */
  var CACHE_TTL = 60 * 1000;
  var POLL_WINDOW = 60 * 1000;
  var POLL_MAX_REQ = 12;        // 12 × 2 = 24，留 6 点余量给面板原生页面和别的客户端
  // 自检钩子：控制台执行 __MHU_QUOTA__ 可确认当前加载的是哪一版限速参数
  window.__MHU_QUOTA__ = { max: POLL_MAX_REQ, windowMs: POLL_WINDOW, ttlMs: CACHE_TTL };
  var cache = {};               // key -> { at, rows, nextToken, truncated }
  var reqLog = [];              // 最近一分钟的请求时间戳
  var chain = Promise.resolve();

  function cacheKey(acct) {
    return state.svc + '|' + acct.id + '|' + state.view;
  }

  function quotaWait() {
    if (state.svc !== 'outlook') return 0;
    var now = Date.now();
    reqLog = reqLog.filter(function (t) { return now - t < POLL_WINDOW; });
    if (reqLog.length < POLL_MAX_REQ) return 0;
    return POLL_WINDOW - (now - reqLog[0]) + 300;
  }

  // 串行 + 配额排队：任何时刻都不会把渠道配额打满
  function enqueue(fn) {
    var run = chain.then(function () {
      var wait = quotaWait();
      return new Promise(function (done) { setTimeout(done, wait); }).then(function () {
        if (state.svc === 'outlook') reqLog.push(Date.now());
        return fn();
      });
    });
    chain = run.then(function () {}, function () {});
    return run;
  }

  function getToken() {
    return localStorage.getItem('token') || sessionStorage.getItem('token') || '';
  }

  function api(path, opts) {
    opts = opts || {};
    var token = getToken();
    if (!token) return Promise.reject(new Error('未登录：请先在面板用管理员密钥登录'));
    var headers = { 'Content-Type': 'application/json', Authorization: 'Bearer ' + token };
    if (opts.headers) Object.keys(opts.headers).forEach(function (k) { headers[k] = opts.headers[k]; });
    return fetch('/api' + path, {
      method: opts.method || 'GET',
      headers: headers,
      body: opts.body,
      cache: 'no-store',
      signal: AbortSignal.timeout(opts.timeout || 30000)
    }).then(function (res) {
      if (res.status === 401) throw new Error('401 密钥失效，请重新登录面板');
      if (res.status === 403) throw new Error('403 需要管理员密钥');
      return res.json().catch(function () { return {}; }).then(function (data) {
        if (!res.ok) {
          var err = new Error(data.error || ('HTTP ' + res.status));
          err.status = res.status;
          err.retryAfter = data.retryAfter || null;
          throw err;
        }
        return data;
      });
    });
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

  function copyText(text, btn) {
    if (!text) return;
    var done = function () {
      if (!btn) return;
      var old = btn.getAttribute('data-label') || btn.textContent;
      btn.setAttribute('data-label', old);
      btn.textContent = '已复制';
      btn.classList.add('mhu-ok');
      setTimeout(function () {
        btn.textContent = old;
        btn.classList.remove('mhu-ok');
      }, 900);
    };
    if (navigator.clipboard && navigator.clipboard.writeText) {
      navigator.clipboard.writeText(text).then(done, function () { fallbackCopy(text, done); });
    } else {
      fallbackCopy(text, done);
    }
  }

  function fallbackCopy(text, done) {
    var ta = document.createElement('textarea');
    ta.value = text;
    ta.style.cssText = 'position:fixed;top:-100px;opacity:0';
    document.body.appendChild(ta);
    ta.select();
    try { document.execCommand('copy'); done(); } catch (e) {}
    ta.remove();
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

  /* ---------------- 渠道账号 ---------------- */

  function loadAccounts(svc) {
    if (svc === 'outlook') {
      return api('/outlook/accounts').then(function (d) {
        return (d.accounts || [])
          .filter(function (a) { return ['invalid', 'no_token', 'pending_oauth'].indexOf(a.token_status) === -1; })
          .sort(function (a, b) {
            return String(b.token_renewed_at || b.last_checked_at || '')
              .localeCompare(String(a.token_renewed_at || a.last_checked_at || ''));
          })
          .map(function (a) {
            return {
              id: a.email,
              label: a.email,
              sub: a.account_type === 'long' ? '长期账号' : a.account_type === 'short' ? '短期账号' : '',
              badge: a.token_status === 'valid' ? 'ok' : 'warn'
            };
          });
      });
    }
    if (svc === 'icloud') {
      return api('/icloud/addresses').then(function (d) {
        return (d.addresses || []).map(function (a) {
          return {
            id: a.hme,
            label: a.hme,
            sub: a.state || '',
            badge: a.state === 'active' ? 'ok' : ''
          };
        });
      });
    }
    return api('/inboxes?pageSize=100').then(function (d) {
      return (d.inboxes || []).map(function (i) {
        return {
          id: i.id,
          label: i.address,
          sub: i.provider + ' · ' + i.status,
          badge: i.status === 'active' ? 'ok' : ''
        };
      });
    });
  }

  function currentAccounts() {
    return state.accounts[state.svc] || [];
  }

  function currentAccount() {
    var list = currentAccounts();
    var id = state.picked[state.svc];
    for (var i = 0; i < list.length; i++) if (list[i].id === id) return list[i];
    return list[0] || null;
  }

  /* ---------------- 邮件拉取 ---------------- */

  function normMessage(acctId, m) {
    return {
      key: acctId + '|' + m.id,
      acct: acctId,
      id: m.id,
      from: m.from || '',
      subject: m.subject || '(无主题)',
      excerpt: m.excerpt || '',
      receivedAt: m.receivedAt || '',
      recipient: m.recipientAddress || '',
      code: extractCode(m.subject, m.excerpt)
    };
  }

  function sortRows(rows) {
    rows.sort(function (x, y) {
      var tx = Date.parse(x.receivedAt) || 0;
      var ty = Date.parse(y.receivedAt) || 0;
      if (tx !== ty) return ty - tx;
      return x.key < y.key ? -1 : 1;
    });
    return rows;
  }

  function mailboxPath(acct, token) {
    if (state.svc === 'outlook') {
      var limit = state.view === 'latest' ? LATEST : PAGE_SIZE;
      var p = '/outlook/accounts/' + encodeURIComponent(acct.id) + '/mailbox?limit=' + limit;
      if (token) p += '&pageToken=' + encodeURIComponent(token);
      return p;
    }
    if (state.svc === 'icloud') {
      return '/icloud/addresses/' + encodeURIComponent(acct.id) + '/messages';
    }
    return '/inbox/' + encodeURIComponent(acct.id) + '/messages';
  }

  function loadMessages(opts) {
    opts = opts || {};
    var acct = currentAccount();
    var seq = ++state.seq;

    if (!acct) {
      state.rows = [];
      state.nextToken = null;
      state.truncated = false;
      renderMain();
      renderRows();
      setStatus('这个渠道还没有邮箱');
      return Promise.resolve();
    }

    var append = !!opts.append;
    var force = !!opts.force;
    var key = cacheKey(acct);

    if (!append && !force) {
      var hit = cache[key];
      if (hit && Date.now() - hit.at < CACHE_TTL) {
        state.rows = hit.rows;
        state.nextToken = hit.nextToken;
        state.truncated = hit.truncated;
        state.loading = false;
        renderRows();
        setStatus(state.rows.length + ' 封 · ' + Math.round((Date.now() - hit.at) / 1000) + ' 秒前取的（点刷新重取）');
        return Promise.resolve();
      }
    }

    if (!append) {
      state.rows = [];
      state.nextToken = null;
      state.truncated = false;
      renderRows();
    }

    state.loading = true;
    var queued = quotaWait();
    if (queued > 0) {
      setStatus('渠道配额快满（每分钟 30 次），排队 ' + Math.ceil(queued / 1000) + ' 秒…');
    } else {
      setStatus(append ? '正在加载下一页…' : '正在读取 ' + acct.label + ' …');
    }

    return enqueue(function () {
      // 排队期间用户又点了别的邮箱：这次请求已经过期，直接丢弃，不浪费配额
      if (seq !== state.seq) return null;
      return api(mailboxPath(acct, append ? state.nextToken : null), { timeout: 60000 });
    })
      .then(function (d) {
        if (seq !== state.seq || !d) return;
        var list = d.messages || (d.message ? [d.message] : []);
        var rows = list.map(function (m) { return normMessage(acct.id, m); });

        if (state.svc === 'outlook') {
          state.nextToken = d.nextPageToken || null;
          state.truncated = !!d.truncated;
          state.rows = sortRows(append ? state.rows.concat(rows) : rows);
          if (state.view === 'latest') state.rows = state.rows.slice(0, LATEST);
        } else {
          state.nextToken = null;
          state.truncated = false;
          state.rows = sortRows(rows);
          if (state.view === 'latest') state.rows = state.rows.slice(0, LATEST);
        }

        if (!append) {
          cache[key] = { at: Date.now(), rows: state.rows, nextToken: state.nextToken, truncated: state.truncated };
        }
        renderRows();
        var msg = state.rows.length + ' 封 · ' + stamp() + ' 更新';
        if (state.view === 'all' && state.truncated) msg += ' · 还有更多';
        setStatus(msg);
      })
      .catch(function (err) {
        if (seq !== state.seq) return;
        if (err && err.status === 429) {
          var until = err.retryAfter ? Date.parse(err.retryAfter) : 0;
          var secs = until > Date.now() ? Math.ceil((until - Date.now()) / 1000) + 1 : 20;
          setStatus('渠道配额已满（Outlook 全渠道 30 次/分钟，读一次信算 2 次）。' + secs + ' 秒后自动重试…', true);
          renderRows(true, '配额已满，' + secs + ' 秒后自动重试');
          setTimeout(function () {
            if (state.seq === seq) loadMessages({ force: true });
          }, secs * 1000);
          return;
        }
        setStatus('读取失败：' + (err && err.message ? err.message : err), true);
        renderRows(true, err && err.message);
      })
      .then(function () {
        if (seq === state.seq) state.loading = false;
      });
  }

  function loadCredentials() {
    if (state.creds) return Promise.resolve(state.creds);
    return api('/outlook/ext/credentials', { timeout: 20000 })
      .then(function (d) {
        var map = {};
        (d.credentials || []).forEach(function (r) { map[r.email] = r.password || ''; });
        state.creds = map;
        return map;
      })
      .catch(function () {
        state.creds = {};
        return state.creds;
      });
  }

  /* ---------------- 界面骨架 ---------------- */

  var root, svcSel, qInput, acctListEl, addrTextEl, listEl, statusEl, viewBtns, moreBtn, copyPassBtn;

  function build() {
    root = document.createElement('div');
    root.className = 'mhu-root';
    root.innerHTML = [
      '<button class="mhu-fab" type="button" title="统一收件"><span class="mhu-fab-ico">✉</span><span>统一收件</span></button>',
      '<div class="mhu-overlay" hidden><div class="mhu-shell" role="dialog" aria-label="统一收件">',
      '  <aside class="mhu-side">',
      '    <div class="mhu-side-top">',
      '      <select class="mhu-svc" title="切换渠道"></select>',
      '      <input class="mhu-q" type="search" placeholder="搜索邮箱">',
      '    </div>',
      '    <div class="mhu-accts"></div>',
      '    <div class="mhu-side-foot"><span class="mhu-count"></span></div>',
      '  </aside>',
      '  <main class="mhu-main">',
      '    <header class="mhu-main-head">',
      '      <div class="mhu-addr-row">',
      '        <span class="mhu-addr" title="">—</span>',
      '        <div class="mhu-copy">',
      '          <button class="mhu-btn mhu-copy-mail" type="button" title="复制邮箱地址">复制邮箱</button>',
      '          <button class="mhu-btn mhu-copy-pass" type="button" title="复制账号密码">复制密码</button>',
      '        </div>',
      '        <button class="mhu-x" type="button" title="关闭">×</button>',
      '      </div>',
      '      <div class="mhu-views">',
      '        <div class="mhu-seg">',
      '          <button class="mhu-seg-btn" type="button" data-view="latest">最后 5 封</button>',
      '          <button class="mhu-seg-btn" type="button" data-view="all">全部</button>',
      '        </div>',
      '        <button class="mhu-btn mhu-refresh" type="button">刷新</button>',
      '      </div>',
      '    </header>',
      '    <div class="mhu-cols"><span>时间</span><span>发件人</span><span>主题</span><span>验证码</span></div>',
      '    <div class="mhu-list"></div>',
      '    <div class="mhu-more-wrap"><button class="mhu-btn mhu-more" type="button" hidden>加载更多</button></div>',
      '    <footer class="mhu-status"></footer>',
      '  </main>',
      '</div></div>'
    ].join('');

    document.body.appendChild(root);

    svcSel = root.querySelector('.mhu-svc');
    qInput = root.querySelector('.mhu-q');
    acctListEl = root.querySelector('.mhu-accts');
    addrTextEl = root.querySelector('.mhu-addr');
    listEl = root.querySelector('.mhu-list');
    statusEl = root.querySelector('.mhu-status');
    viewBtns = root.querySelectorAll('.mhu-seg-btn');
    moreBtn = root.querySelector('.mhu-more');
    copyPassBtn = root.querySelector('.mhu-copy-pass');

    svcSel.innerHTML = SERVICES.map(function (s) {
      return '<option value="' + s.id + '">' + esc(s.label) + '</option>';
    }).join('');
    svcSel.value = state.svc;

    root.querySelector('.mhu-fab').addEventListener('click', open);
    root.querySelector('.mhu-x').addEventListener('click', close);
    root.querySelector('.mhu-refresh').addEventListener('click', function () { loadMessages({ force: true }); });

    moreBtn.addEventListener('click', function () {
      if (!state.nextToken) return;
      moreBtn.disabled = true;
      loadMessages({ append: true }).then(function () { moreBtn.disabled = false; });
    });

    svcSel.addEventListener('change', function () {
      state.svc = svcSel.value;
      localStorage.setItem(PREFIX + '.svc', state.svc);
      state.rows = [];
      state.nextToken = null;
      enterService();
    });

    qInput.addEventListener('input', function () {
      state.q = qInput.value;
      renderAccounts();
    });

    Array.prototype.forEach.call(viewBtns, function (btn) {
      btn.addEventListener('click', function () {
        var v = btn.getAttribute('data-view');
        if (v === state.view) return;
        state.view = v;
        renderViewButtons();
        loadMessages();          // 切视图触发一次刷新
      });
    });

    root.querySelector('.mhu-copy-mail').addEventListener('click', function () {
      var acct = currentAccount();
      if (acct) copyText(acct.label, root.querySelector('.mhu-copy-mail'));
    });

    copyPassBtn.addEventListener('click', function () {
      var acct = currentAccount();
      if (!acct) return;
      if (state.svc !== 'outlook') {
        setStatus('这个渠道没有账号密码（别名/临时地址）', true);
        return;
      }
      var btn = copyPassBtn;
      btn.disabled = true;
      loadCredentials().then(function (map) {
        btn.disabled = false;
        var pw = map[acct.label];
        if (!pw) {
          setStatus('库里没有这个账号的密码（导入时未写 password 字段）', true);
          return;
        }
        copyText(pw, btn);
        setStatus('密码已复制');
      });
    });

    acctListEl.addEventListener('click', function (e) {
      var item = e.target.closest('.mhu-acct');
      if (!item) return;
      state.picked[state.svc] = item.getAttribute('data-id');
      renderAccounts();
      loadMessages();
    });

    document.addEventListener('keydown', function (e) {
      if (e.key === 'Escape' && !root.querySelector('.mhu-overlay').hidden) close();
    });

    root.querySelector('.mhu-overlay').addEventListener('click', function (e) {
      if (e.target === root.querySelector('.mhu-overlay')) close();
    });

    renderViewButtons();
    renderAccounts();
    setStatus('点「刷新」开始拉取');
  }

  function renderViewButtons() {
    Array.prototype.forEach.call(viewBtns, function (btn) {
      btn.classList.toggle('on', btn.getAttribute('data-view') === state.view);
    });
  }

  function renderAccounts() {
    var list = currentAccounts();
    var q = state.q.trim().toLowerCase();
    var picked = state.picked[state.svc];

    if (!picked && list.length) {
      picked = list[0].id;
      state.picked[state.svc] = picked;
    }

    var shown = q ? list.filter(function (a) {
      return (a.label + ' ' + (a.sub || '')).toLowerCase().indexOf(q) !== -1;
    }) : list;

    if (!shown.length) {
      acctListEl.innerHTML = '<div class="mhu-side-empty">' +
        (list.length ? '没有匹配的邮箱' : '这个渠道还没有邮箱') + '</div>';
    } else {
      acctListEl.innerHTML = shown.map(function (a) {
        return '<button class="mhu-acct' + (a.id === picked ? ' on' : '') + '" type="button" data-id="' + esc(a.id) + '">' +
          '<span class="mhu-dot ' + (a.badge || '') + '"></span>' +
          '<span class="mhu-acct-txt"><span class="mhu-acct-label" title="' + esc(a.label) + '">' + esc(a.label) + '</span>' +
          (a.sub ? '<span class="mhu-acct-sub">' + esc(a.sub) + '</span>' : '') + '</span>' +
          '</button>';
      }).join('');
    }

    root.querySelector('.mhu-count').textContent = list.length + ' 个邮箱';
    renderMain();
  }

  function renderMain() {
    var acct = currentAccount();
    addrTextEl.textContent = acct ? acct.label : '—';
    addrTextEl.title = acct ? acct.label : '';
    copyPassBtn.hidden = state.svc !== 'outlook';
    root.querySelector('.mhu-copy-mail').disabled = !acct;
    copyPassBtn.disabled = !acct;
  }

  function renderRows(error, errMsg) {
    if (error) {
      listEl.innerHTML = '<div class="mhu-empty mhu-bad">' + esc(errMsg || '读取失败') + '</div>';
    } else if (!state.rows.length) {
      listEl.innerHTML = '<div class="mhu-empty">' + (state.loading ? '正在读取…' : '没有邮件') + '</div>';
    } else {
      listEl.innerHTML = state.rows.map(function (r) {
        return '<div class="mhu-row" data-key="' + esc(r.key) + '">' +
          '<span class="mhu-t">' + fmtTime(r.receivedAt) + '</span>' +
          '<span class="mhu-f" title="' + esc(r.from) + '">' + esc(shortFrom(r.from)) + '</span>' +
          '<span class="mhu-s" title="' + esc(r.subject) + '">' + esc(r.subject) + '</span>' +
          (r.code
            ? '<span class="mhu-c"><button class="mhu-code" type="button" data-code="' + esc(r.code) + '" title="点击复制">' + esc(r.code) + '</button></span>'
            : '<span class="mhu-c mhu-nocode">—</span>') +
          '</div>';
      }).join('');
    }
    moreBtn.hidden = !(state.view === 'all' && state.svc === 'outlook' && state.truncated && state.nextToken);
    if (!moreBtn.hidden) moreBtn.textContent = '加载更多（已显示 ' + state.rows.length + ' 封）';
    state.expanded = '';
  }

  function setStatus(text, bad) {
    statusEl.textContent = text || '';
    statusEl.classList.toggle('mhu-bad', !!bad);
  }

  /* ---------------- 正文展开 ---------------- */

  function detailPath(row) {
    if (state.svc === 'outlook') {
      return '/outlook/accounts/' + encodeURIComponent(row.acct) + '/mailbox/' + encodeURIComponent(row.id);
    }
    if (state.svc === 'icloud') {
      return '/icloud/addresses/' + encodeURIComponent(row.acct) + '/messages/' + encodeURIComponent(row.id);
    }
    return '/inbox/' + encodeURIComponent(row.acct) + '/messages/' + encodeURIComponent(row.id);
  }

  function onListClick(e) {
    var codeBtn = e.target.closest('.mhu-code');
    if (codeBtn) {
      e.stopPropagation();
      copyText(codeBtn.getAttribute('data-code'), codeBtn);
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

    api(detailPath(found), { timeout: 40000 })
      .then(function (raw) {
        var d = raw && raw.message ? raw.message : (raw || {});
        var body = d.html || '';
        var text = d.text || '';
        box.innerHTML = '';
        var meta = document.createElement('div');
        meta.className = 'mhu-meta';
        meta.textContent = (d.from || found.from) + ' · ' + (d.subject || found.subject) +
          (found.recipient ? ' · 收件人 ' + found.recipient : '');
        box.appendChild(meta);

        var frame = document.createElement('iframe');
        frame.className = 'mhu-frame';
        frame.setAttribute('sandbox', 'allow-same-origin');
        frame.srcdoc = body || ('<pre style="white-space:pre-wrap;font:14px/1.6 system-ui">' + esc(text) + '</pre>');
        frame.addEventListener('load', function () {
          try {
            var h = frame.contentDocument.documentElement.scrollHeight;
            frame.style.height = Math.min(Math.max(160, h + 16), Math.round(window.innerHeight * 0.55)) + 'px';
          } catch (err) { frame.style.height = '320px'; }
        });
        box.appendChild(frame);
      })
      .catch(function (err) {
        box.innerHTML = '<div class="mhu-loading mhu-bad">正文读取失败：' + esc(err && err.message) + '</div>';
      });
  }

  /* ---------------- 打开 / 关闭 ---------------- */

  // 进入当前渠道：列表没拉过就先拉，拉过就直接读信。
  // 切渠道必须走这里，否则换到没缓存过的渠道只会显示「还没有邮箱」。
  function enterService() {
    var svc = state.svc;
    renderAccounts();
    if (state.accounts[svc]) {
      renderMain();
      loadMessages();
      if (svc === 'outlook') loadCredentials();
      return Promise.resolve();
    }
    setStatus('正在读取邮箱列表…');
    var seq = ++state.seq;
    return loadAccounts(svc)
      .then(function (list) {
        if (seq !== state.seq) return;
        state.accounts[svc] = list;
        renderAccounts();
        loadMessages();
        if (svc === 'outlook') loadCredentials();
      })
      .catch(function (err) {
        if (seq !== state.seq) return;
        renderAccounts();
        listEl.innerHTML = '';
        setStatus('读取邮箱列表失败：' + (err && err.message ? err.message : err), true);
      });
  }

  function open() {
    root.querySelector('.mhu-overlay').hidden = false;
    document.documentElement.style.overflow = 'hidden';
    if (!getToken()) {
      setStatus('未登录：请先在面板用管理员密钥登录', true);
      return;
    }
    enterService();
  }

  function close() {
    root.querySelector('.mhu-overlay').hidden = true;
    document.documentElement.style.overflow = '';
  }

  /* ---------------- 样式 ---------------- */

  function style() {
    if (document.getElementById('mhu-style')) return;
    var css = [
      '.mhu-root{--bg:#fff;--fg:#1b1c1f;--mut:#6b7280;--line:#e7e8ec;--soft:#f6f7f9;--acc:#2f6fed;--bad:#c0392b;--ok:#12805c;',
      'font:14px/1.45 -apple-system,BlinkMacSystemFont,"Segoe UI","PingFang SC","Microsoft YaHei",sans-serif;}',
      '@media (prefers-color-scheme:dark){.mhu-root{--bg:#17181c;--fg:#e8e9ec;--mut:#9aa0a8;--line:#2c2e34;--soft:#1f2126;--acc:#6f9bff;--bad:#ff8a7a;--ok:#4ecb9a;}}',
      '.mhu-fab{position:fixed;right:22px;bottom:22px;z-index:2147483000;display:flex;align-items:center;gap:8px;',
      'padding:11px 16px;border:1px solid var(--line);border-radius:999px;background:var(--bg);color:var(--fg);',
      'box-shadow:0 8px 24px rgba(0,0,0,.16);cursor:pointer;font:inherit;}',
      '.mhu-fab:hover{border-color:var(--acc);color:var(--acc);}',
      '.mhu-fab-ico{font-size:16px;}',
      '.mhu-overlay{position:fixed;inset:0;z-index:2147483001;background:rgba(8,10,14,.42);backdrop-filter:blur(3px);display:flex;align-items:center;justify-content:center;}',
      '.mhu-overlay[hidden]{display:none;}',
      '.mhu-shell{display:flex;width:min(1240px,97vw);height:min(88vh,940px);background:var(--bg);color:var(--fg);',
      'border:1px solid var(--line);border-radius:16px;box-shadow:0 24px 64px rgba(0,0,0,.3);overflow:hidden;}',

      /* 边栏 */
      '.mhu-side{flex:0 0 272px;width:272px;display:flex;flex-direction:column;background:var(--soft);border-right:1px solid var(--line);min-width:0;}',
      '.mhu-side-top{padding:12px 12px 10px;border-bottom:1px solid var(--line);display:flex;flex-direction:column;gap:8px;}',
      '.mhu-svc{height:34px;width:100%;border:1px solid var(--line);border-radius:8px;background:var(--bg);color:var(--fg);',
      'font:inherit;font-size:13px;padding:0 8px;outline:none;cursor:pointer;}',
      '.mhu-q{height:32px;width:100%;border:1px solid var(--line);border-radius:8px;background:var(--bg);color:var(--fg);',
      'font:inherit;font-size:13px;padding:0 10px;outline:none;box-sizing:border-box;}',
      '.mhu-svc:focus,.mhu-q:focus{border-color:var(--acc);}',
      '.mhu-accts{flex:1;overflow:auto;padding:6px;}',
      '.mhu-acct{display:flex;align-items:center;gap:8px;width:100%;text-align:left;padding:8px 9px;border:0;border-radius:8px;',
      'background:transparent;color:var(--fg);font:inherit;cursor:pointer;border-left:2px solid transparent;}',
      '.mhu-acct:hover{background:var(--bg);}',
      '.mhu-acct.on{background:var(--bg);border-left-color:var(--acc);}',
      '.mhu-dot{flex:0 0 6px;width:6px;height:6px;border-radius:50%;background:var(--mut);opacity:.45;}',
      '.mhu-dot.ok{background:var(--ok);opacity:1;}',
      '.mhu-dot.warn{background:#e0a800;opacity:1;}',
      '.mhu-acct-txt{min-width:0;display:flex;flex-direction:column;}',
      '.mhu-acct-label{font-size:12.5px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;}',
      '.mhu-acct-sub{font-size:11px;color:var(--mut);overflow:hidden;text-overflow:ellipsis;white-space:nowrap;}',
      '.mhu-side-empty{padding:24px 12px;text-align:center;color:var(--mut);font-size:12.5px;}',
      '.mhu-side-foot{padding:8px 12px;border-top:1px solid var(--line);font-size:11.5px;color:var(--mut);}',

      /* 右侧 */
      '.mhu-main{flex:1;display:flex;flex-direction:column;min-width:0;}',
      '.mhu-main-head{padding:12px 16px 10px;border-bottom:1px solid var(--line);display:flex;flex-direction:column;gap:10px;}',
      '.mhu-addr-row{display:flex;align-items:center;gap:10px;}',
      '.mhu-addr{font-weight:650;font-size:15px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;min-width:0;}',
      '.mhu-copy{display:flex;gap:6px;margin-left:auto;}',
      '.mhu-x{width:30px;height:30px;border:0;border-radius:8px;background:transparent;color:var(--mut);font-size:20px;cursor:pointer;flex:0 0 auto;}',
      '.mhu-x:hover{background:var(--soft);color:var(--fg);}',
      '.mhu-views{display:flex;align-items:center;gap:10px;}',
      '.mhu-seg{display:inline-flex;border:1px solid var(--line);border-radius:8px;overflow:hidden;}',
      '.mhu-seg-btn{height:30px;padding:0 12px;border:0;background:var(--bg);color:var(--mut);font:inherit;font-size:12.5px;cursor:pointer;}',
      '.mhu-seg-btn+.mhu-seg-btn{border-left:1px solid var(--line);}',
      '.mhu-seg-btn:hover{color:var(--fg);}',
      '.mhu-seg-btn.on{background:var(--acc);color:#fff;}',
      '.mhu-btn{height:30px;padding:0 12px;border:1px solid var(--line);border-radius:8px;background:var(--bg);color:var(--fg);',
      'font:inherit;font-size:12.5px;cursor:pointer;white-space:nowrap;}',
      '.mhu-btn:hover{border-color:var(--acc);color:var(--acc);}',
      '.mhu-btn:disabled{opacity:.5;cursor:default;}',
      '.mhu-ok{color:var(--ok)!important;border-color:var(--ok)!important;}',
      '.mhu-refresh{margin-left:auto;}',

      /* 列表 */
      '.mhu-cols,.mhu-row{display:grid;grid-template-columns:88px 150px minmax(0,1fr) 96px;gap:10px;align-items:center;}',
      '.mhu-cols{padding:8px 16px;font-size:11px;letter-spacing:.04em;text-transform:uppercase;color:var(--mut);border-bottom:1px solid var(--line);}',
      '.mhu-list{flex:1;overflow:auto;}',
      '.mhu-row{padding:9px 16px;border-bottom:1px solid var(--line);cursor:pointer;font-size:13px;}',
      '.mhu-row:hover{background:var(--soft);}',
      '.mhu-row>span{overflow:hidden;text-overflow:ellipsis;white-space:nowrap;}',
      '.mhu-t{color:var(--mut);font-variant-numeric:tabular-nums;font-size:12px;}',
      '.mhu-f{color:var(--fg);font-size:12.5px;}',
      '.mhu-s{color:var(--fg);}',
      '.mhu-code{border:1px solid var(--acc);background:transparent;color:var(--acc);border-radius:6px;padding:2px 8px;',
      'font:600 12px/1.6 ui-monospace,SFMono-Regular,Menlo,monospace;cursor:pointer;letter-spacing:.06em;}',
      '.mhu-code:hover{background:var(--acc);color:#fff;}',
      '.mhu-nocode{color:var(--mut);font-size:12px;}',
      '.mhu-detail{padding:0 16px 14px;background:var(--soft);border-bottom:1px solid var(--line);}',
      '.mhu-meta{padding:10px 0;font-size:12px;color:var(--mut);word-break:break-all;}',
      '.mhu-frame{width:100%;height:320px;border:1px solid var(--line);border-radius:8px;background:#fff;}',
      '.mhu-loading{padding:14px 0;font-size:13px;color:var(--mut);}',
      '.mhu-empty{padding:40px 16px;text-align:center;color:var(--mut);font-size:13px;}',
      '.mhu-more-wrap{display:flex;justify-content:center;padding:10px;}',
      '.mhu-more-wrap .mhu-more[hidden]{display:none;}',
      '.mhu-status{padding:8px 16px;border-top:1px solid var(--line);font-size:12px;color:var(--mut);}',
      '.mhu-status.mhu-bad{color:var(--bad);}',
      '.mhu-bad{color:var(--bad)!important;}',

      '@media (max-width:760px){',
      '.mhu-side{flex:0 0 200px;width:200px;}',
      '.mhu-cols,.mhu-row{grid-template-columns:64px minmax(0,1fr) 78px;}',
      '.mhu-f,.mhu-cols span:nth-child(2){display:none;}',
      '.mhu-copy .mhu-btn{padding:0 8px;font-size:11.5px;}',
      '}'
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
