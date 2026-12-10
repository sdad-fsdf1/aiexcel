// ================== 基础工具 ==================
const $ = (id) => document.getElementById(id);

let currentUser = null;
let mode = 'formula';
let META = { categories: [], modes: [], quick_tags: {} };
let lastAutoPrompt = '';
let currentImage = null;
let currentFileInfo = null;
let lastTemplateId = '';
let lastPrompt = '';
let lastResult = null;
let fbVote = 'down';

function escapeHtml(s) {
  return String(s == null ? '' : s)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
}

function toast(msg) {
  const t = $('toast');
  if (!t) return;
  t.textContent = msg; t.classList.remove('hidden');
  setTimeout(() => t.classList.add('hidden'), 2000);
}

async function api(path, opts = {}) {
  const res = await fetch(path, {
    credentials: 'same-origin',
    headers: { 'Content-Type': 'application/json' },
    ...opts,
  });
  let json = null;
  try { json = await res.json(); } catch (e) {}
  return { res, json };
}

// ================== 登录态 ==================
function showAuth() {
  $('authScreen')?.classList.remove('hidden');
  $('appMain')?.classList.add('hidden');
  $('logoutBtn')?.classList.add('hidden');
  $('shareBtn')?.classList.add('hidden');
  $('historyBtn')?.classList.add('hidden');
  $('packBtn')?.classList.add('hidden');
  if ($('quotaPanel')) $('quotaPanel').textContent = '';
  if ($('userInfo')) $('userInfo').textContent = '';
}

function showApp() {
  $('authScreen')?.classList.add('hidden');
  $('appMain')?.classList.remove('hidden');
  $('logoutBtn')?.classList.remove('hidden');
  $('shareBtn')?.classList.remove('hidden');
  $('historyBtn')?.classList.remove('hidden');
  $('packBtn')?.classList.remove('hidden');
  renderUserInfo();
}

function renderUserInfo() {
  if (!currentUser) return;
  const ui = $('userInfo');
  if (ui) ui.textContent = '👤 ' + (currentUser.phone || currentUser.username || '');
  const q = $('quotaPanel');
  if (!q) return;
  if (currentUser.pro) {
    q.innerHTML = '👑 <b>Pro</b> · 无限次';
    q.classList.add('is-pro');
  } else {
    const t = currentUser.text_left != null ? currentUser.text_left : currentUser.trials_left;
    q.innerHTML = `📝 文本 <b>${t}</b>/${currentUser.text_limit || 3} · 📷 图片 <b>${currentUser.vision_left}</b>/${currentUser.vision_limit || 1}`;
    q.classList.remove('is-pro');
  }
}

async function init() {
  const { json } = await api('/api/me');
  if (json && json.logged_in) {
    currentUser = json;
    showApp();
    await loadMeta();
  } else {
    showAuth();
  }
}

// ================== 登录 / 注册（手机号） ==================
let authMode = 'login';

function syncAuthMode() {
  $('authSubmit').textContent = authMode === 'login' ? '登录' : '注册';
  $('codeRow').classList.toggle('hidden', authMode !== 'register');
  $('authError').textContent = '';
  $('authPassword').placeholder = authMode === 'login' ? '密码' : '设置密码（至少 4 位）';
}

document.querySelectorAll('.auth-tab').forEach(tab => {
  tab.addEventListener('click', () => {
    document.querySelectorAll('.auth-tab').forEach(t => t.classList.remove('active'));
    tab.classList.add('active');
    authMode = tab.dataset.tab;
    syncAuthMode();
  });
});
syncAuthMode();

// 获取验证码（演示环境：后端直接返回验证码并自动填入）
let codeTimer = null;
$('sendCodeBtn').addEventListener('click', async () => {
  const phone = $('authPhone').value.trim();
  if (!/^1[3-9]\d{9}$/.test(phone)) { $('authError').textContent = '请输入正确的 11 位手机号'; return; }
  const { res, json } = await api('/api/send_code', {
    method: 'POST', body: JSON.stringify({ phone }),
  });
  if (!res.ok) { $('authError').textContent = (json && json.error) || '发送失败'; return; }
  $('authError').textContent = '';
  if (json.dev_code) {
    $('authCode').value = json.dev_code;
    toast('演示环境验证码：' + json.dev_code + '（已自动填入）');
  } else {
    toast('验证码已发送');
  }
  let left = 60;
  $('sendCodeBtn').disabled = true;
  $('sendCodeBtn').textContent = left + 's';
  clearInterval(codeTimer);
  codeTimer = setInterval(() => {
    left -= 1;
    if (left <= 0) {
      clearInterval(codeTimer);
      $('sendCodeBtn').disabled = false;
      $('sendCodeBtn').textContent = '获取验证码';
    } else {
      $('sendCodeBtn').textContent = left + 's';
    }
  }, 1000);
});

async function doAuth() {
  const phone = $('authPhone').value.trim();
  const password = $('authPassword').value;
  const err = $('authError');
  if (!phone) { err.textContent = '请输入手机号'; return; }
  if (authMode === 'register' && !/^1[3-9]\d{9}$/.test(phone)) {
    err.textContent = '请输入正确的 11 位手机号'; return;
  }
  if (!password) { err.textContent = '请输入密码'; return; }
  err.textContent = '';
  let url, payload;
  if (authMode === 'login') {
    url = '/api/login';
    payload = { phone, password };
  } else {
    url = '/api/register';
    payload = { phone, code: $('authCode').value.trim(), password };
  }
  const { res, json } = await api(url, { method: 'POST', body: JSON.stringify(payload) });
  if (res.ok && json && json.logged_in) {
    currentUser = json;
    showApp();
    await loadMeta();
    toast(authMode === 'login' ? '登录成功' : '注册成功，已自动登录');
  } else {
    err.textContent = (json && json.error) || '操作失败';
  }
}
$('authSubmit').addEventListener('click', doAuth);
$('authPassword').addEventListener('keydown', (e) => { if (e.key === 'Enter') doAuth(); });
$('authPhone').addEventListener('keydown', (e) => { if (e.key === 'Enter') doAuth(); });

$('logoutBtn').addEventListener('click', async () => {
  await api('/api/logout', { method: 'POST' });
  currentUser = null;
  showAuth();
  $('result')?.classList.add('hidden');
  toast('已退出登录');
});

// ================== 模板库 + Tab ==================
async function loadMeta() {
  const { json } = await api('/api/templates');
  if (!json) return;
  META = json;
  renderTabs();
  renderSidebar();
  renderTags();
  updatePlaceholder();
}

function renderTabs() {
  const box = $('modeTabs');
  box.innerHTML = META.modes.map(m =>
    `<button class="mode-tab ${m.key === mode ? 'active' : ''}" data-mode="${m.key}">
       <span class="mode-icon">${m.icon}</span>${escapeHtml(m.label)}
     </button>`).join('');
  box.querySelectorAll('.mode-tab').forEach(btn => {
    btn.addEventListener('click', () => setMode(btn.dataset.mode));
  });
}

function renderSidebar() {
  const box = $('tplTree');
  box.innerHTML = META.categories.map(cat => `
    <div class="tpl-cat">
      <div class="tpl-cat-head">${cat.icon} ${escapeHtml(cat.name)}</div>
      ${cat.items.map(it => `
        <div class="tpl-item" data-id="${it.id}">
          <div class="tpl-item-title">${escapeHtml(it.title)}</div>
          <div class="tpl-item-sub">${it.mode === 'formula' ? '公式' : it.mode === 'vba' ? 'VBA' : it.mode === 'regex' ? '正则' : '透视表'}</div>
        </div>`).join('')}
    </div>`).join('');
  box.querySelectorAll('.tpl-item').forEach(el => {
    el.addEventListener('click', () => applyTemplate(el.dataset.id));
  });
}

function applyTemplate(id) {
  for (const cat of META.categories) {
    const it = cat.items.find(x => x.id === id);
    if (!it) continue;
    setMode(it.mode);
    $('prompt').value = it.prompt;
    lastAutoPrompt = it.prompt;
    lastTemplateId = it.id;
    const hint = $('schemaHint');
    if (it.schema) {
      hint.textContent = '📋 ' + it.schema;
      hint.classList.remove('hidden');
    } else {
      hint.classList.add('hidden');
    }
    document.querySelectorAll('.tpl-item').forEach(x => x.classList.toggle('active', x.dataset.id === id));
    // 手机上选完模板后自动收起模板库，避免挡住输入框
    const panel = $('tplPanel');
    if (panel && window.matchMedia('(max-width:860px)').matches) {
      panel.open = false;
      $('prompt').scrollIntoView({ behavior: 'smooth', block: 'center' });
    }
    $('prompt').focus({ preventScroll: true });
    return;
  }
}

function renderTags() {
  const items = META.quick_tags[mode] || [];
  $('tags').innerHTML = items.map(([label, p]) =>
    `<span class="tag" data-prompt="${escapeHtml(p)}">${escapeHtml(label)}</span>`).join('');
  $('tags').querySelectorAll('.tag').forEach(tag => {
    tag.addEventListener('click', () => {
      $('prompt').value = tag.dataset.prompt;
      lastAutoPrompt = tag.dataset.prompt;
    });
  });
}

function updatePlaceholder() {
  const m = (META.modes || []).find(x => x.key === mode);
  if (m) $('prompt').placeholder = m.placeholder;
}

function setMode(next) {
  mode = next;
  if ($('prompt').value.trim() === lastAutoPrompt && lastAutoPrompt) {
    $('prompt').value = '';
    lastAutoPrompt = '';
  }
  document.querySelectorAll('.mode-tab').forEach(b =>
    b.classList.toggle('active', b.dataset.mode === mode));
  renderTags();
  updatePlaceholder();
  $('result')?.classList.add('hidden');
  $('schemaHint')?.classList.add('hidden');
  lastTemplateId = '';
}

// ================== 拍照 / 截图 / 文件 ==================
function setImage(file) {
  if (!file || !file.type || !file.type.startsWith('image/')) { toast('请选择图片文件'); return; }
  if (file.size > 6 * 1024 * 1024) { toast('图片太大，请压缩到 6MB 以内'); return; }
  currentImage = file;
  $('previewImg').src = URL.createObjectURL(file);
  $('imgName').textContent = file.name || '截图';
  $('imgPreview').classList.remove('hidden');
}

function clearImage() {
  currentImage = null;
  $('fileInput').value = '';
  $('imgPreview').classList.add('hidden');
  $('previewImg').removeAttribute('src');
}

$('shotBtn').addEventListener('click', () => $('fileInput').click());
$('fileInput').addEventListener('change', (e) => {
  const f = e.target.files && e.target.files[0];
  if (f) setImage(f);
});
$('removeImg').addEventListener('click', clearImage);
$('prompt').addEventListener('paste', (e) => {
  const items = e.clipboardData && e.clipboardData.items;
  if (!items) return;
  for (const it of items) {
    if (it.type && it.type.startsWith('image/')) {
      const f = it.getAsFile();
      if (f) { setImage(f); e.preventDefault(); }
      return;
    }
  }
});

$('uploadBtn').addEventListener('click', () => $('docInput').click());
$('docInput').addEventListener('change', (e) => {
  const f = e.target.files && e.target.files[0];
  if (f) uploadDoc(f);
});

async function uploadDoc(file) {
  const fd = new FormData();
  fd.append('file', file);
  toast('正在解析文件结构…');
  try {
    const r = await fetch('/api/upload', { method: 'POST', body: fd, credentials: 'same-origin' });
    const j = await r.json();
    if (!r.ok) { toast(j.error || '解析失败'); return; }
    currentFileInfo = j;
    const sheetTxt = (j.sheets && j.sheets.length) ? `共 ${j.sheets.length} 个工作表` : '';
    let summary = '';
    if (j.summary) {
      summary = `${sheetTxt ? sheetTxt + '；' : ''}识别到的表头：${j.summary}`;
    } else if (j.preview) {
      summary = `PDF 文本预览：${String(j.preview).slice(0, 260)}…`;
    } else {
      summary = '未能自动识别表头，请手动补充列名。';
    }
    $('fileSummary').textContent = `${j.filename}（${j.kind.toUpperCase()}）— ${summary}`;
    $('schemaEdit').value = j.summary || '';
    $('fileConfirm').classList.remove('hidden');
    $('schemaHint').classList.add('hidden');
    toast('文件解析完成，请确认表头');
  } catch (e) {
    toast('上传失败，请检查服务');
  }
}

$('removeFile').addEventListener('click', () => {
  currentFileInfo = null;
  $('docInput').value = '';
  $('fileConfirm').classList.add('hidden');
  $('schemaEdit').value = '';
});

// ================== 生成 ==================
$('genBtn').addEventListener('click', () => runGenerate());

async function runGenerate(schemaOverride, forceText) {
  if (!currentUser) { showAuth(); return; }
  const prompt = $('prompt').value.trim();
  if (!prompt && !currentImage) { toast('请输入需求，或上传截图/文件'); return; }

  const useVision = currentImage && !forceText;
  const btn = $('genBtn');
  btn.disabled = true; btn.textContent = useVision ? '识别中...' : '生成中...';
  try {
    let res, json;
    if (useVision) {
      const fd = new FormData();
      fd.append('image', currentImage);
      fd.append('prompt', prompt);
      const r = await fetch('/api/vision', { method: 'POST', body: fd, credentials: 'same-origin' });
      res = r;
      try { json = await r.json(); } catch (e) { json = null; }
      if (res.status === 503 && json && json.code === 'NO_VISION_KEY') {
        renderVisionSetup(json); return;
      }
    } else {
      let schema = schemaOverride;
      if (schema == null) {
        schema = $('fileConfirm').classList.contains('hidden') ? '' : $('schemaEdit').value.trim();
      }
      const r = await api('/api/generate', {
        method: 'POST',
        body: JSON.stringify({ prompt, mode, schema, template_id: lastTemplateId }),
      });
      res = r.res; json = r.json;
    }

    if (res.status === 401) { showAuth(); toast('请先登录'); return; }
    if (res.status === 402 || (json && json.code === 'TRIALS_EXHAUSTED')) {
      openPackShop((json && json.error) || '今日免费额度已用完');
      return;
    }
    if (!res.ok) { toast((json && json.error) || '生成失败'); return; }

    lastPrompt = prompt;
    lastResult = json;
    renderResult(json);
    if (json.pro != null) currentUser.pro = !!json.pro;
    if (json.text_left != null) currentUser.text_left = json.text_left;
    if (json.vision_left != null) currentUser.vision_left = json.vision_left;
    if (json.trials_left != null) currentUser.trials_left = json.trials_left;
    renderUserInfo();
  } catch (e) {
    toast('网络错误，请检查服务是否启动');
  } finally {
    btn.disabled = false; btn.textContent = '✨ 生成';
  }
}

// ================== 结果渲染 ==================
function codeCard(title, code, cls = '') {
  const id = 'code-' + Math.random().toString(36).slice(2, 8);
  return `<div class="card">
    <h3>${title}</h3>
    <div class="code-wrap ${cls}">
      <pre><code id="${id}">${escapeHtml(code)}</code></pre>
      <button class="copy-btn" data-copy="${id}">📋 一键复制</button>
    </div>
  </div>`;
}

function explainCard(list) {
  if (!list || !list.length) return '';
  return `<div class="card"><h3>💬 白话解释</h3><ul class="explain">
    ${list.map(e => `<li><b>${escapeHtml(e.fragment)}</b>${escapeHtml(e.meaning)}</li>`).join('')}
  </ul></div>`;
}

function stepsCard(title, steps) {
  if (!steps || !steps.length) return '';
  return `<div class="card"><h3>${title}</h3><ol class="steps">
    ${steps.map((s, i) => {
      if (typeof s === 'string') return `<li><b>第 ${i + 1} 步</b><span>${escapeHtml(s)}</span></li>`;
      return `<li><b>${escapeHtml(s.action)}</b><span>${escapeHtml(s.detail || '')}</span></li>`;
    }).join('')}
  </ol></div>`;
}

function renderResult(d) {
  const box = $('result');
  let html = '';

  if (d.notice && d.notice.kind) {
    const kind = d.notice.kind;
    const icon = kind === 'clarify' ? '🤔' : kind === 'blocked' ? '🛑' : '🚧';
    const cls = kind === 'blocked' ? 'notice-blocked' : 'notice-info';
    const qs = d.notice.questions || [];
    html += `<div class="card notice-card ${cls}">
      <h3>${icon} ${escapeHtml(d.notice.title || '提示')}</h3>
      <p class="notice-msg">${escapeHtml(d.notice.message || '')}</p>
      ${qs.length ? `<ul class="tips">${qs.map(q => `<li>${escapeHtml(q)}</li>`).join('')}</ul>` : ''}
    </div>`;
  } else if (d.mode === 'vision') {
    html += `<div class="card vision-card"><h3>📷 ${escapeHtml(d.title || '识表结果')}</h3>
      <p class="vision-analysis">${escapeHtml(d.analysis || '')}</p></div>`;
    // 识别结果确认（防呆）
    html += `<div class="card confirm-card"><h3>✅ 表格识别结果确认</h3>
      <p class="fc-tip">AI 识别可能有误（合并单元格/模糊），请核对下面列结构，改好后可重新生成。</p>
      <textarea id="visionSchema" rows="2">${escapeHtml(d.analysis || '')}</textarea>
      <button id="visionRegen" class="gen-btn small-btn" type="button">按修正后的表头重新生成</button>
    </div>`;
    if (d.formula) html += codeCard('📐 公式', d.formula);
    html += explainCard(d.explanation);
    html += stepsCard('🪜 操作步骤', d.steps);
    if (d.pitfalls && d.pitfalls.length) {
      html += `<div class="card pitfall-card"><h3>⚠️ 防坑提示</h3><ul class="tips">
        ${d.pitfalls.map(t => `<li>${escapeHtml(t)}</li>`).join('')}</ul></div>`;
    }
  } else if (d.mode === 'formula') {
    html += codeCard('📐 公式', d.formula || '') +
      `<div class="card meta-card"><span class="meta">分类：${escapeHtml(d.category || '通用')}</span></div>` +
      explainCard(d.explanation) +
      `<div class="card wps-card"><h3>🇨🇳 WPS / 中文版 Excel 兼容</h3>
        <p class="wps-tip">WPS 表格支持中文函数名，可直接使用下面的公式：</p>
        <div class="code-wrap"><pre><code id="wpsCode">${escapeHtml(d.wps_formula || '')}</code></pre>
        <button class="copy-btn" data-copy="wpsCode">📋 一键复制</button></div></div>`;
  } else if (d.mode === 'vba') {
    html += `<div class="card"><h3>⚙️ ${escapeHtml(d.title || 'VBA 宏')}</h3>
      <p class="meta">复制后按 Alt+F11 → 插入模块 → 粘贴 → F5 运行</p></div>`;
    html += codeCard('📜 宏代码', d.code || '', 'vba');
    html += explainCard(d.explanation);
    if (d.usage) html += `<div class="card usage-card"><h3>🛠 使用说明</h3><p>${escapeHtml(d.usage)}</p></div>`;
  } else if (d.mode === 'regex') {
    html += `<div class="card"><h3>🔣 ${escapeHtml(d.title || '正则表达式')}</h3>
      <p class="meta">标志：${escapeHtml(d.flags || 'g')}</p></div>`;
    html += codeCard('🧩 正则', d.pattern || '');
    html += explainCard(d.explanation);
    if (d.examples && d.examples.length) {
      html += `<div class="card"><h3>🧪 测试效果</h3>
        ${d.examples.map(ex => `
          <div class="regex-ex">
            <div class="regex-src">${escapeHtml(ex.text)}</div>
            <div class="regex-hits">${(ex.matches || []).length
              ? ex.matches.map(m => `<span class="hit">${escapeHtml(m)}</span>`).join('')
              : '<span class="no-hit">无匹配</span>'}</div>
          </div>`).join('')}
      </div>`;
    }
    if (d.usage) html += `<div class="card usage-card"><h3>🛠 使用说明</h3><p>${escapeHtml(d.usage)}</p></div>`;
  } else if (d.mode === 'pivot') {
    html += `<div class="card"><h3>📊 ${escapeHtml(d.title || '数据透视表步骤')}</h3></div>`;
    if (d.layout) {
      html += `<div class="card"><h3>🧭 字段放置</h3><div class="pivot-layout">
        ${Object.entries(d.layout).map(([k, v]) =>
          `<div class="pivot-row"><span class="pivot-k">${escapeHtml(k)}</span><span class="pivot-v">${escapeHtml(v)}</span></div>`).join('')}
      </div></div>`;
    }
    html += stepsCard('🪜 操作步骤', d.steps);
    if (d.tips && d.tips.length) {
      html += `<div class="card usage-card"><h3>💡 小贴士</h3><ul class="tips">
        ${d.tips.map(t => `<li>${escapeHtml(t)}</li>`).join('')}</ul></div>`;
    }
  }

  // 傻瓜式操作指南 + 防坑
  if (d.guide) {
    html += stepsCard('🧑‍🏫 小白操作步骤', d.guide.beginner_steps || []);
    if ((d.guide.pitfalls || []).length) {
      html += `<div class="card pitfall-card"><h3>⚠️ 防坑提示</h3><ul class="tips">
        ${d.guide.pitfalls.map(t => `<li>${escapeHtml(t)}</li>`).join('')}</ul></div>`;
    }
  }
  if (d.extras) {
    Object.entries(d.extras).forEach(([k, v]) => {
      html += `<div class="card"><h3>🧩 ${escapeHtml(k)}</h3><ol class="steps">
        ${(v || []).map((s, i) => `<li><b>第 ${i + 1} 步</b><span>${escapeHtml(s)}</span></li>`).join('')}
      </ol></div>`;
    });
  }

  // 反馈
  html += `<div class="card feedback-card">
    <span class="fb-q">这个结果对你有帮助吗？</span>
    <button class="fb-btn up" data-vote="up">👍 完美解决</button>
    <button class="fb-btn down" data-vote="down">👎 没看懂 / 公式报错</button>
  </div>`;

  box.innerHTML = html;
  box.classList.remove('hidden');

  box.querySelectorAll('.copy-btn').forEach(btn => {
    btn.addEventListener('click', () => {
      const el = $(btn.dataset.copy);
      if (!el) return;
      navigator.clipboard.writeText(el.textContent).then(() => {
        const old = btn.textContent; btn.textContent = '已复制 ✓';
        setTimeout(() => btn.textContent = old, 1500);
      });
    });
  });

  const regen = $('visionRegen');
  if (regen) {
    regen.addEventListener('click', () => {
      const val = ($('visionSchema')?.value || '').trim();
      runGenerate(val, true);
    });
  }

  box.querySelectorAll('.fb-btn').forEach(btn => {
    btn.addEventListener('click', () => {
      if (btn.dataset.vote === 'up') {
        sendFeedback('up', '');
      } else {
        fbVote = 'down';
        $('fbText').value = '';
        $('fbModal').classList.remove('hidden');
      }
    });
  });

  box.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
}

function renderVisionSetup(info) {
  const box = $('result');
  box.innerHTML = `<div class="card vision-card"><h3>📷 拍照识表 · 功能已就绪（待配置密钥）</h3>
    <p class="vision-analysis">${escapeHtml(info.error || '')}</p>
    <p class="vision-hint">${escapeHtml(info.hint || '')}</p>
    <div class="code-wrap"><pre><code>${escapeHtml(JSON.stringify(info.env_example || {}, null, 2))}</code></pre></div>
    <p class="meta">填到项目下的 vision.env 后重启 start.bat 即可。</p>
  </div>`;
  box.classList.remove('hidden');
  box.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
}

// ================== 反馈 ==================
async function sendFeedback(vote, comment) {
  await api('/api/feedback', {
    method: 'POST',
    body: JSON.stringify({
      vote, comment,
      mode: lastResult ? lastResult.mode : mode,
      prompt: lastPrompt,
    }),
  });
  toast(vote === 'up' ? '感谢反馈 👍' : '已记录，我们会改进');
}

$('fbSubmit').addEventListener('click', async () => {
  const text = $('fbText').value.trim();
  await sendFeedback(fbVote, text);
  $('fbModal').classList.add('hidden');
});
$('fbClose').addEventListener('click', () => $('fbModal').classList.add('hidden'));

// ================== 分享 ==================
$('shareBtn').addEventListener('click', async () => {
  const { json } = await api('/api/share');
  if (json && json.lan_url) {
    $('shareUrl').value = json.lan_url;
    $('shareModal').classList.remove('hidden');
  } else {
    toast('获取分享地址失败');
  }
});
$('shareCopy').addEventListener('click', () => {
  navigator.clipboard.writeText($('shareUrl').value).then(() => toast('已复制局域网地址'));
});
$('shareClose').addEventListener('click', () => $('shareModal').classList.add('hidden'));

// ================== 历史记录 ==================
$('historyBtn').addEventListener('click', openHistory);

async function openHistory() {
  const { json } = await api('/api/history');
  const box = $('historyList');
  const items = (json && json.items) || [];
  if (!items.length) {
    box.innerHTML = '<p class="history-empty">还没有历史记录，先去生成一次吧～</p>';
  } else {
    box.innerHTML = items.map(it => `
      <div class="history-item" data-id="${it.id}">
        <div class="hi-top">
          <span class="hi-mode">${modeLabel(it.mode)}</span>
          <span class="hi-time">${escapeHtml(it.time)}</span>
        </div>
        <div class="hi-prompt">${escapeHtml(it.prompt || '')}</div>
        <div class="hi-title">${escapeHtml(it.title || '')}</div>
      </div>`).join('');
    box.querySelectorAll('.history-item').forEach(el => {
      el.addEventListener('click', () => loadHistory(el.dataset.id));
    });
  }
  $('historyModal').classList.remove('hidden');
}

function modeLabel(m) {
  return ({ formula: '📐 公式', vba: '⚙️ VBA', regex: '🔣 正则', pivot: '📊 透视表', vision: '📷 识表' })[m] || '方案';
}

async function loadHistory(id) {
  const { res, json } = await api('/api/history/' + id);
  if (!res.ok || !json) { toast('记录加载失败'); return; }
  lastPrompt = json.prompt || '';
  lastResult = json.result || null;
  renderResult(json.result || {});
  $('historyModal').classList.add('hidden');
  if (json.prompt) $('prompt').value = json.prompt;
}

$('historyClose').addEventListener('click', () => $('historyModal').classList.add('hidden'));

// ================== 支付 ==================
// ================== 场景包商店 ==================
$('packBtn').addEventListener('click', () => openPackShop(''));

async function openPackShop(hint) {
  const { json } = await api('/api/products');
  const box = $('packList');
  if (!json || !json.products) { toast('加载场景包失败'); return; }
  const purchased = json.purchased || [];
  $('packHint').textContent = hint
    ? hint + '，可解锁场景包继续使用（含无限次生成）'
    : '一次买断，含全套公式/宏 + 无限次生成';
  box.innerHTML = json.products.map(p => {
    const owned = purchased.includes(p.id);
    return `<div class="pack-card ${owned ? 'owned' : ''}">
      <div class="pack-head">
        <b>${escapeHtml(p.name)}</b>
        <span class="pack-price">¥${p.price}</span>
      </div>
      <p class="pack-desc">${escapeHtml(p.desc)}</p>
      <div class="pack-tags">${(p.tags || []).map(t => `<span>${escapeHtml(t)}</span>`).join('')}</div>
      <img class="pack-qr" src="/api/pay_qr?pack=${encodeURIComponent(p.id)}&t=${Date.now()}" alt="收款二维码" />
      <button class="gen-btn small-btn pack-buy" data-buy="${p.id}" data-price="${p.price}" ${owned ? 'data-owned="1"' : ''}>
        ${owned ? '✅ 已解锁 · 查看内容' : `扫码支付 ¥${p.price} · 获取订单号`}
      </button>
    </div>`;
  }).join('');
  box.querySelectorAll('.pack-buy').forEach(btn => {
    btn.addEventListener('click', () => buyPack(btn.dataset.buy, btn.dataset.owned === '1'));
  });
  $('payModal').classList.remove('hidden');
}

let currentOrder = null;

async function buyPack(pid, owned) {
  if (owned) { openPack(pid); return; }
  const { res, json } = await api('/api/order/create', {
    method: 'POST', body: JSON.stringify({ pack_id: pid }),
  });
  if (!res.ok) { toast((json && json.error) || '创建订单失败'); return; }
  if (json.already) {
    currentUser = { ...currentUser, pro: true };
    renderUserInfo();
    openPack(pid);
    return;
  }
  showOrderPanel(json.order);
}

function showOrderPanel(order) {
  currentOrder = order;
  $('orderAmount').textContent = '¥' + order.amount;
  $('orderNo').value = order.id;
  $('orderStatus').textContent = '状态：等待付款核对（付款备注务必填 ' + order.id + '）';
  $('orderModal').classList.remove('hidden');
}

async function refreshOrder() {
  if (!currentOrder) return;
  const { res, json } = await api('/api/order/' + currentOrder.id);
  if (!res.ok) { toast((json && json.error) || '查询失败'); return; }
  if (json.status === 'paid') {
    $('orderStatus').textContent = '状态：✅ 已确认到账，已为你开通';
    toast('🎉 已开通，正在打开内容');
    currentUser = { ...currentUser, pro: true };
    renderUserInfo();
    setTimeout(() => {
      $('orderModal').classList.add('hidden');
      openPack(json.pack_id);
    }, 800);
  } else {
    toast('还没查到到账，请稍等 1 分钟再试');
  }
}

$('orderCopy').addEventListener('click', () => {
  navigator.clipboard.writeText($('orderNo').value).then(() => toast('订单号已复制'));
});
$('orderRefresh').addEventListener('click', refreshOrder);
$('orderClose').addEventListener('click', () => $('orderModal').classList.add('hidden'));

async function openPack(pid) {
  const { res, json } = await api('/api/pack/' + pid);
  if (!res.ok) { toast((json && json.error) || '加载失败'); return; }
  $('payModal').classList.add('hidden');
  $('packContentTitle').textContent = json.product.name;
  $('packContentDesc').textContent = json.product.desc + '（已解锁，可无限次生成）';
  let html = '';
  if (json.formulas && json.formulas.length) {
    html += `<h3 class="pc-h">📐 公式（${json.formulas.length} 个）</h3><div class="pf-list">`;
    json.formulas.forEach((f, i) => {
      html += `<div class="pf-item">
        <div class="pf-title">${i + 1}. ${escapeHtml(f.title)}</div>
        <code class="pf-code">${escapeHtml(f.formula)}</code>
        <div class="pf-note">${escapeHtml(f.note || '')}</div>
      </div>`;
    });
    html += '</div>';
  }
  if (json.vba && json.vba.length) {
    html += `<h3 class="pc-h">⚙️ VBA 宏（${json.vba.length} 个）</h3>`;
    json.vba.forEach((v, i) => {
      const cid = 'pack-code-' + i;
      html += `<div class="pv-item">
        <div class="pf-title">${i + 1}. ${escapeHtml(v.title)}</div>
        <div class="code-wrap vba"><pre><code id="${cid}">${escapeHtml(v.code)}</code></pre>
        <button class="copy-btn" data-copy="${cid}">📋 复制</button></div>
      </div>`;
    });
  }
  if (json.demo) {
    html += `<a class="demo-dl" href="/api/pack/${pid}/demo.xlsx">⬇️ 下载带假数据的测试表（.xlsx）</a>`;
  }
  $('packContentBody').innerHTML = html;
  $('packContentBody').querySelectorAll('.copy-btn').forEach(btn => {
    btn.addEventListener('click', () => {
      const el = $(btn.dataset.copy);
      if (!el) return;
      navigator.clipboard.writeText(el.textContent).then(() => {
        const o = btn.textContent; btn.textContent = '已复制 ✓';
        setTimeout(() => btn.textContent = o, 1500);
      });
    });
  });
  $('packContentModal').classList.remove('hidden');
}

$('packContentClose').addEventListener('click', () => $('packContentModal').classList.add('hidden'));
$('closeModal').addEventListener('click', () => $('payModal').classList.add('hidden'));

// 手机端默认收起模板库，把首屏让给输入框
if (window.matchMedia('(max-width:860px)').matches) {
  const tplPanel = $('tplPanel');
  if (tplPanel) tplPanel.open = false;
}

init();
