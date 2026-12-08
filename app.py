# -*- coding: utf-8 -*-
import os, sys, time, socket, json, threading, secrets, re, base64
from typing import Any
from flask import Flask, request, jsonify, session, send_from_directory, send_file
from werkzeug.security import generate_password_hash, check_password_hash

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import formula_engine
import generators
import packs

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
USERS_FILE = os.path.join(BASE_DIR, 'users.json')
ORDERS_FILE = os.path.join(BASE_DIR, 'orders.json')
ADMIN_TOKEN_FILE = os.path.join(BASE_DIR, '.admin_token')
SECRET_FILE = os.path.join(BASE_DIR, '.secret_key')
ENV_FILE = os.path.join(BASE_DIR, 'vision.env')


def _load_env_file():
    """从项目内 vision.env 读取配置（KEY=VALUE），不覆盖已有环境变量。"""
    if not os.path.exists(ENV_FILE):
        return
    try:
        with open(ENV_FILE, 'r', encoding='utf-8') as f:
            for line in f:
                line = line.strip()
                if not line or line.startswith('#') or '=' not in line:
                    continue
                k, v = line.split('=', 1)
                k = k.strip()
                v = v.strip().strip('"').strip("'")
                if k and v and not os.environ.get(k):
                    os.environ[k] = v
    except Exception:
        pass


_load_env_file()

app = Flask(__name__, static_folder='static', template_folder='templates')


def _load_secret():
    """session 签名密钥：优先环境变量，其次持久化本地文件，最后随机生成。
    避免硬编码密钥导致源码泄露即可伪造 session。"""
    key = os.environ.get('EXCEL_SECRET_KEY')
    if key:
        return key
    if os.path.exists(SECRET_FILE):
        try:
            with open(SECRET_FILE, 'r', encoding='utf-8') as f:
                k = f.read().strip()
                if k:
                    return k
        except Exception:
            pass
    k = secrets.token_hex(32)
    try:
        with open(SECRET_FILE, 'w', encoding='utf-8') as f:
            f.write(k)
    except Exception:
        pass
    return k


app.secret_key = _load_secret()
# session cookie 安全属性（HTTP 部署不设 secure，否则浏览器不回传 cookie）
app.config.update(
    SESSION_COOKIE_HTTPONLY=True,   # 禁止 JS 读取 cookie，防 XSS 窃会话
    SESSION_COOKIE_SAMESITE='Lax',  # 防 CSRF
    PERMANENT_SESSION_LIFETIME=86400 * 7,  # 登录态保留 7 天
)

# 免费额度（差异化）：纯文本 3 次/天，图片识别 1 次/天
FREE_TEXT_DAILY = 3
FREE_VISION_DAILY = 1
# 后端 IP 兜底限流（防脚本刷爆），单 IP 每日上限
IP_DAILY_CAP = 50
# 登录失败限流：同一 IP+用户名 10 分钟内最多失败 5 次（防暴力破解）
LOGIN_FAIL_WINDOW = 600
LOGIN_FAIL_MAX = 5
# 注册频率限制：同一 IP 1 小时内最多注册 5 个账号（防批量刷号）
REG_WINDOW = 3600
REG_MAX = 5
# 用户名允许的字符：中文、字母、数字、下划线，2-20 位
USERNAME_RE = re.compile(r'^[\w\u4e00-\u9fa5]{2,20}$')
# 手机号：1 开头、第二位 3-9、共 11 位
PHONE_RE = re.compile(r'^1[3-9]\d{9}$')
# 短信验证码（演示环境）：phone -> (code, expire_ts, last_send_ts)
_sms_codes = {}

_lock = threading.Lock()
_users = {}            # username -> {hash, pro, trials:{date:n}}
_ip_usage = {}         # ip -> [timestamp,...]
_login_fails = {}      # (ip, username) -> [timestamp,...]
_reg_ips = {}          # ip -> [timestamp,...]
_last_day = time.strftime('%Y-%m-%d')


def _trim_window(lst, window):
    cutoff = time.time() - window
    return [t for t in lst if t > cutoff]


def _now_day():
    return time.strftime('%Y-%m-%d')


def _load_users():
    global _users
    if os.path.exists(USERS_FILE):
        try:
            with open(USERS_FILE, 'r', encoding='utf-8') as f:
                _users = json.load(f)
        except Exception:
            _users = {}
    else:
        _users = {}


def _save_users():
    try:
        with open(USERS_FILE, 'w', encoding='utf-8') as f:
            json.dump(_users, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


_load_users()


# ============================== 订单 / 人工核销 ==============================
def _load_orders():
    global _orders
    if os.path.exists(ORDERS_FILE):
        try:
            with open(ORDERS_FILE, 'r', encoding='utf-8') as f:
                _orders = json.load(f)
        except Exception:
            _orders = []
    else:
        _orders = []


def _save_orders():
    try:
        with open(ORDERS_FILE, 'w', encoding='utf-8') as f:
            json.dump(_orders, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


def _admin_token():
    """管理后台口令：优先环境变量 ADMIN_TOKEN，其次本地 .admin_token，最后自动生成。"""
    tok = os.environ.get('ADMIN_TOKEN')
    if tok:
        return tok
    if os.path.exists(ADMIN_TOKEN_FILE):
        try:
            with open(ADMIN_TOKEN_FILE, 'r', encoding='utf-8') as f:
                t = f.read().strip()
                if t:
                    return t
        except Exception:
            pass
    t = secrets.token_urlsafe(24)
    try:
        with open(ADMIN_TOKEN_FILE, 'w', encoding='utf-8') as f:
            f.write(t)
    except Exception:
        pass
    return t


def _admin_ok(token):
    return bool(token) and secrets.compare_digest(str(token), _admin_token())


_orders = []
_load_orders()


def _usage_today(username):
    """返回今日用量字典 {'text': n, 'vision': m}，跨天自动清零。"""
    u = _users.setdefault(username, {})
    today = _now_day()
    usage = u.setdefault('usage', {})
    for d in list(usage.keys()):
        if d != today:
            del usage[d]
    cur = usage.setdefault(today, {'text': 0, 'vision': 0})
    # 兼容旧结构：trials:{date: n} 视为 text 用量
    trials = u.pop('trials', None)
    if isinstance(trials, dict):
        old = trials.get(today, 0)
        if isinstance(old, int) and old > cur.get('text', 0):
            cur['text'] = old
    return cur


def _quota_left(username, kind):
    """kind: text / vision。返回剩余次数（Pro 返回 9999）。"""
    u = _users.get(username, {})
    if bool(u.get('pro')):
        return 9999
    used = _usage_today(username).get(kind, 0)
    limit = FREE_VISION_DAILY if kind == 'vision' else FREE_TEXT_DAILY
    return max(0, limit - used)


def _consume_quota(username, kind):
    _usage_today(username)[kind] = _usage_today(username).get(kind, 0) + 1
    _save_users()


def _add_history(username, mode, prompt, result):
    """记录一次生成（内容 + 解决方案），每人最多保留 50 条。"""
    u = _users.setdefault(username, {})
    hist = u.setdefault('history', [])
    item = {
        'id': secrets.token_hex(8),
        'time': time.strftime('%Y-%m-%d %H:%M:%S'),
        'mode': mode,
        'prompt': (prompt or '')[:500],
        'result': result,
    }
    hist.insert(0, item)
    del hist[50:]
    _save_users()


def _check_ip_quota(ip):
    global _last_day
    today = _now_day()
    if today != _last_day:
        _ip_usage.clear()
        _last_day = today
    _ip_usage[ip] = _trim_window(_ip_usage.get(ip, []), 86400)
    return IP_DAILY_CAP - len(_ip_usage[ip])


def _consume_ip(ip):
    _ip_usage.setdefault(ip, []).append(time.time())


def _login_too_many_fails(ip, username):
    """检查该 IP+用户名是否在窗口期内失败次数超限。"""
    key = (ip, username.lower())
    _login_fails[key] = _trim_window(_login_fails.get(key, []), LOGIN_FAIL_WINDOW)
    return len(_login_fails[key]) >= LOGIN_FAIL_MAX


def _record_login_fail(ip, username):
    key = (ip, username.lower())
    _login_fails.setdefault(key, []).append(time.time())


def _clear_login_fails(ip, username):
    _login_fails.pop((ip, username.lower()), None)


def _reg_too_often(ip):
    _reg_ips[ip] = _trim_window(_reg_ips.get(ip, []), REG_WINDOW)
    return len(_reg_ips[ip]) >= REG_MAX


def _record_reg(ip):
    _reg_ips.setdefault(ip, []).append(time.time())


def _client_ip():
    fwd = request.headers.get('X-Forwarded-For')
    if fwd:
        return fwd.split(',')[0].strip()
    return request.remote_addr


def _current_user():
    return session.get('username')


def _user_status(username):
    u = _users.get(username, {})
    pro = bool(u.get('pro'))
    return {
        'logged_in': True,
        'username': username,
        'phone': username,
        'pro': pro,
        'text_left': 9999 if pro else _quota_left(username, 'text'),
        'text_limit': FREE_TEXT_DAILY,
        'vision_left': 9999 if pro else _quota_left(username, 'vision'),
        'vision_limit': FREE_VISION_DAILY,
        'trials_left': 9999 if pro else _quota_left(username, 'text'),
        'daily_limit': FREE_TEXT_DAILY,
    }


@app.route('/')
def index():
    return send_from_directory('templates', 'index.html')


@app.route('/api/me')
def me():
    username = _current_user()
    if not username or username not in _users:
        return jsonify({'logged_in': False})
    return jsonify(_user_status(username))


def _send_code_impl(phone):
    """生成 6 位验证码，5 分钟有效；同一手机号 60 秒内不可重复获取。"""
    now = time.time()
    rec = _sms_codes.get(phone)
    if rec and now - rec[2] < 60:
        return None, int(60 - (now - rec[2]))
    code = '%06d' % secrets.randbelow(1000000)
    _sms_codes[phone] = (code, now + 300, now)
    return code, 0


def _verify_code(phone, code):
    rec = _sms_codes.get(phone)
    if not rec:
        return False
    if time.time() > rec[1]:
        return False
    if not secrets.compare_digest(rec[0], str(code).strip()):
        return False
    _sms_codes.pop(phone, None)
    return True


@app.route('/api/send_code', methods=['POST'])
def send_code():
    body = request.get_json(silent=True) or {}
    phone = (body.get('phone') or '').strip()
    if not PHONE_RE.match(phone):
        return jsonify({'error': '请输入正确的 11 位手机号'}), 400
    code, wait = _send_code_impl(phone)
    if not code:
        return jsonify({'error': f'请 {wait} 秒后再获取验证码', 'code': 'SMS_TOO_OFTEN'}), 429
    # 生产环境应在此调用短信服务商；演示环境直接返回验证码
    return jsonify({'ok': True, 'dev_code': code,
                    'message': '演示环境：验证码已生成（未真实发送短信）'})


@app.route('/api/register', methods=['POST'])
def register():
    body = request.get_json(silent=True) or {}
    phone = (body.get('phone') or '').strip()
    code = (body.get('code') or '').strip()
    password = body.get('password') or ''
    ip = _client_ip()
    if not PHONE_RE.match(phone):
        return jsonify({'error': '请输入正确的 11 位手机号'}), 400
    if not _verify_code(phone, code):
        return jsonify({'error': '验证码错误或已过期'}), 400
    if len(password) < 4 or len(password) > 64:
        return jsonify({'error': '密码需 4-64 位'}), 400
    if _reg_too_often(ip):
        return jsonify({'error': '注册过于频繁，请稍后再试', 'code': 'REG_LIMIT'}), 429
    with _lock:
        if phone in _users:
            return jsonify({'error': '该手机号已注册，请直接登录'}), 409
        _users[phone] = {
            'hash': generate_password_hash(password),
            'pro': False,
            'usage': {},
            'history': [],
        }
        _save_users()
        _record_reg(ip)
    session['username'] = phone
    session.permanent = True
    return jsonify({'ok': True, **_user_status(phone)})


@app.route('/api/login', methods=['POST'])
def login():
    body = request.get_json(silent=True) or {}
    phone = (body.get('phone') or body.get('username') or '').strip()
    password = body.get('password') or ''
    ip = _client_ip()
    # 暴力破解防护：失败次数超限则直接拒绝（无论密码是否正确）
    if _login_too_many_fails(ip, phone):
        return jsonify({'error': '失败次数过多，请 10 分钟后再试', 'code': 'LOGIN_LOCKED'}), 429
    u = _users.get(phone)
    if not u or not check_password_hash(u['hash'], password):
        _record_login_fail(ip, phone)
        return jsonify({'error': '手机号或密码错误'}), 401
    _clear_login_fails(ip, phone)
    session['username'] = phone
    session.permanent = True
    return jsonify({'ok': True, **_user_status(phone)})


@app.route('/api/logout', methods=['POST'])
def logout():
    session.pop('username', None)
    return jsonify({'ok': True})


@app.route('/api/templates')
def templates():
    """模板库 + Tab 配置 + 各模式快捷标签。"""
    return jsonify({
        'categories': generators.TEMPLATES,
        'modes': generators.MODES,
        'quick_tags': generators.QUICK_TAGS,
    })


@app.route('/api/vision', methods=['POST'])
def vision():
    """拍照/截图识表：调用视觉大模型，返回表结构分析 + 方案。"""
    username = _current_user()
    if not username or username not in _users:
        return jsonify({'error': '请先登录', 'code': 'NOT_LOGGED_IN'}), 401

    file = request.files.get('image')
    question = (request.form.get('prompt') or '').strip()
    if not file or not file.filename:
        return jsonify({'error': '请先上传表格截图'}), 400
    data = file.read()
    if len(data) > 6 * 1024 * 1024:
        return jsonify({'error': '图片太大，请压缩到 6MB 以内'}), 400

    # 视觉模型配置：优先智谱（GLM-4V-Flash 目前免费），其次通用 OpenAI 兼容
    vision_key = os.environ.get('VISION_API_KEY') or os.environ.get('ZHIPU_API_KEY')
    generic_key = os.environ.get('OPENAI_API_KEY') or os.environ.get('DASHSCOPE_API_KEY')
    key = vision_key or generic_key
    if not key:
        return jsonify({
            'error': '视觉模型未配置',
            'code': 'NO_VISION_KEY',
            'hint': '推荐智谱 GLM-4V-Flash（当前免费）：到 https://bigmodel.cn 注册并创建 API Key，'
                    '填到项目下的 vision.env 文件里（VISION_API_KEY=你的Key），保存后重启 start.bat 即可。',
            'env_example': {
                'VISION_API_KEY': '你的智谱Key',
                'VISION_BASE_URL': 'https://open.bigmodel.cn/api/paas/v4',
                'VISION_MODEL': 'glm-4v-flash（免费）',
            },
        }), 503

    if os.environ.get('VISION_BASE_URL'):
        base_url = os.environ.get('VISION_BASE_URL')
    elif vision_key:
        base_url = 'https://open.bigmodel.cn/api/paas/v4'  # 智谱默认
    else:
        base_url = os.environ.get('OPENAI_BASE_URL')
    model_name = os.environ.get('VISION_MODEL') or ''
    if not model_name:
        model_name = 'glm-4v-flash' if (vision_key and not os.environ.get('VISION_BASE_URL')) else 'gpt-4o-mini'

    u = _users[username]
    pro = bool(u.get('pro'))
    ip = _client_ip()
    if _check_ip_quota(ip) <= 0:
        return jsonify({'error': '请求过于频繁，请稍后再试', 'code': 'IP_LIMIT'}), 429
    if not pro:
        if _quota_left(username, 'vision') <= 0:
            return jsonify({'error': '今日图片识别次数已用完（1 次/天）', 'code': 'TRIALS_EXHAUSTED'}), 402

    try:
        from openai import OpenAI
        client = OpenAI(api_key=key, base_url=base_url)
        mime = file.mimetype or 'image/png'
        b64 = base64.b64encode(data).decode('ascii')
        system_prompt = (
            '你是资深 Excel/WPS 办公专家。用户会上传一张表格截图并描述需求。'
            '[规则0 图片有效性] 如果图片模糊、空白、纯色、截图不完整或明显不是表格，'
            '必须返回 {"invalid_image":true,"reason":"原因","suggestion":"请上传清晰的表格截图"}，'
            '禁止编造任何表头、列名或公式。'
            '[规则1 结构] analysis 必须是一段中文字符串，描述识别到的表头与关键列，不要返回对象或数组。'
            '[规则2 不编造] 只使用截图里真实出现的列名；截图中没有的列不能出现在公式里。'
            '[规则3 版本兼容] 公式必须兼容 WPS 与 Excel 2019 及以下，禁止只用 TEXTSPLIT/TEXTBEFORE 等 365 专属函数。'
            '[规则4 安全] 不输出删除整表数据、调用系统命令的代码。'
            '只返回 JSON，不要多余文字，字段：'
            'title(简短标题), analysis(字符串，识别到的表结构与关键列说明), '
            'formula(可选，Excel公式，没有就空字符串), '
            'explanation(数组，元素为{fragment,meaning}，解释公式或关键点), '
            'steps(数组，元素为{action,detail}，给出傻瓜式操作步骤), '
            'pitfalls(字符串数组，防坑提示)。'
        )
        user_text = question or '请识别这张表格的结构，并告诉我如何用公式或透视表实现需求。'
        resp = client.chat.completions.create(
            model=model_name,
            messages=[
                {'role': 'system', 'content': system_prompt},
                {'role': 'user', 'content': [
                    {'type': 'text', 'text': user_text},
                    {'type': 'image_url', 'image_url': {'url': f'data:{mime};base64,{b64}'}},
                ]},
            ],
            temperature=0.2,
        )
        raw = resp.choices[0].message.content or ''
        raw = re.sub(r'^```(?:json)?', '', raw.strip())
        raw = re.sub(r'```$', '', raw).strip()
        result = json.loads(raw)

        # 模型判定图片无效：直接友好拒绝，不扣额度、不写入历史
        if result.get('invalid_image'):
            return jsonify({
                'error': result.get('suggestion') or '这张图我没看清，请上传清晰的表格截图',
                'code': 'INVALID_IMAGE',
                'reason': result.get('reason') or '',
            }), 400

        # 结构兜底：analysis 必须是字符串（模型有时返回 {headers,key_columns}）
        analysis = result.get('analysis')
        if isinstance(analysis, dict):
            parts = []
            if analysis.get('headers'):
                parts.append('表头：' + ' / '.join(str(h) for h in analysis['headers']))
            if analysis.get('key_columns'):
                parts.append('关键列：' + ' / '.join(str(k) for k in analysis['key_columns']))
            result['analysis'] = '；'.join(parts)
        elif not isinstance(analysis, str):
            result['analysis'] = ''

        # 清理空白的解释项
        result['explanation'] = [
            e for e in (result.get('explanation') or [])
            if isinstance(e, dict) and (e.get('fragment') or '').strip()
        ]

        # 什么都没识别出来：不硬塞公式
        if not result['analysis'].strip() and not (result.get('formula') or '').strip() \
                and not result.get('steps'):
            return jsonify({
                'error': '没能从这张图里识别出表格结构，请换一张更清晰、表头完整的截图',
                'code': 'INVALID_IMAGE',
            }), 400

        result['mode'] = 'vision'
    except json.JSONDecodeError:
        return jsonify({'error': '这张图识别失败（返回格式异常），请换一张更清晰的截图再试',
                        'code': 'VISION_BAD_JSON'}), 502
    except Exception as e:
        return jsonify({'error': f'视觉模型调用失败：{e}'}), 502

    with _lock:
        if not pro:
            _consume_quota(username, 'vision')
        _consume_ip(ip)
        _add_history(username, 'vision', question, result)

    status = _user_status(username)
    result['trials_left'] = status['trials_left']
    result['text_left'] = status['text_left']
    result['vision_left'] = status['vision_left']
    result['pro'] = pro
    return jsonify(result)


@app.route('/api/generate', methods=['POST'])
def generate():
    username = _current_user()
    if not username or username not in _users:
        return jsonify({'error': '请先登录', 'code': 'NOT_LOGGED_IN'}), 401

    body = request.get_json(silent=True) or {}
    prompt = (body.get('prompt') or '').strip()
    mode = (body.get('mode') or 'formula').strip()
    schema = (body.get('schema') or '').strip()
    template_id = (body.get('template_id') or '').strip()
    if mode not in ('formula', 'vba', 'regex', 'pivot'):
        mode = 'formula'
    if not prompt:
        return jsonify({'error': '请输入你的需求描述'}), 400
    if len(prompt) > 2000:
        return jsonify({'error': '描述太长了，请精简到 2000 字以内'}), 400
    # 注入表格结构（来自上传文件识别或用户确认后的表头）
    if schema:
        prompt = prompt + '\n表格结构：' + schema[:1000]

    u = _users[username]
    pro = bool(u.get('pro'))

    # IP 兜底限流
    ip = _client_ip()
    if _check_ip_quota(ip) <= 0:
        return jsonify({'error': '当前网络请求过于频繁，请稍后再试', 'code': 'IP_LIMIT'}), 429

    if not pro:
        if _quota_left(username, 'text') <= 0:
            return jsonify({'error': '今日文本生成次数已用完（3 次/天）', 'code': 'TRIALS_EXHAUSTED'}), 402

    result: dict
    if mode == 'formula':
        llm = formula_engine.try_llm(prompt, generators.persona_for(template_id))
        if isinstance(llm, dict) and (llm.get('notice') or llm.get('formula')):
            result = llm
        else:
            result = formula_engine.generate(prompt)
        result['mode'] = 'formula'
    else:
        gen = generators.generate(mode, prompt)
        if not gen:
            return jsonify({'error': '该模式暂时无法处理，请换个描述'}), 400
        result = gen

    with _lock:
        # 反问/拦截/超纲这类“引导提示”不消耗生成额度
        if not pro and not result.get('notice'):
            _consume_quota(username, 'text')
        _consume_ip(ip)
        _add_history(username, mode, prompt, result)

    status = _user_status(username)
    result['trials_left'] = status['trials_left']
    result['text_left'] = status['text_left']
    result['vision_left'] = status['vision_left']
    result['pro'] = pro
    return jsonify(result)


@app.route('/api/upload', methods=['POST'])
def upload():
    """上传 Excel / CSV / PDF，仅解析表结构（不消耗生成额度）。"""
    username = _current_user()
    if not username or username not in _users:
        return jsonify({'error': '请先登录', 'code': 'NOT_LOGGED_IN'}), 401
    f = request.files.get('file')
    if not f or not f.filename:
        return jsonify({'error': '请选择文件'}), 400
    name = f.filename
    ext = name.rsplit('.', 1)[-1].lower() if '.' in name else ''
    if ext not in ('xlsx', 'xlsm', 'csv', 'pdf'):
        return jsonify({'error': '目前支持 .xlsx / .xlsm / .csv / .pdf'}), 400
    data = f.read()
    if len(data) > 10 * 1024 * 1024:
        return jsonify({'error': '文件太大，请控制在 10MB 以内'}), 400

    try:
        if ext in ('xlsx', 'xlsm'):
            return jsonify(_parse_excel(data, name))
        if ext == 'csv':
            return jsonify(_parse_csv(data, name))
        return jsonify(_parse_pdf(data, name))
    except Exception as e:
        return jsonify({'error': f'文件解析失败：{e}'}), 400


def _parse_excel(data, name):
    from openpyxl import load_workbook
    import io
    wb = load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    sheets = []
    headers, sample = [], []
    for si, sheet in enumerate(wb.worksheets):
        ws: Any = sheet
        rows = []
        for i, row in enumerate(ws.iter_rows(values_only=True)):
            rows.append(['' if v is None else str(v) for v in row])
            if i >= 6:
                break
        if si == 0 and rows:
            headers = [h for h in rows[0]]
            sample = rows[1:6]
        sheets.append({'name': ws.title, 'rows': ws.max_row or 0, 'cols': ws.max_column or 0})
        if si >= 4:
            break
    wb.close()
    return {'kind': 'excel', 'filename': name, 'sheets': sheets,
            'headers': headers, 'sample': sample, 'summary': _schema_text(headers)}


def _parse_csv(data, name):
    import io, csv
    text = None
    for enc in ('utf-8-sig', 'utf-8', 'gbk'):
        try:
            text = data.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    if text is None:
        text = data.decode('utf-8', errors='ignore')
    rows = list(csv.reader(io.StringIO(text)))
    headers = rows[0] if rows else []
    return {'kind': 'csv', 'filename': name, 'sheets': [],
            'headers': headers, 'sample': rows[1:6], 'summary': _schema_text(headers)}


def _parse_pdf(data, name):
    import io
    from pypdf import PdfReader
    reader = PdfReader(io.BytesIO(data))
    pages = min(len(reader.pages), 3)
    texts = []
    for i in range(pages):
        try:
            texts.append(reader.pages[i].extract_text() or '')
        except Exception:
            pass
    content = '\n'.join(texts).strip()
    headers = []
    for line in content.splitlines():
        cols = [c for c in re.split(r'\s{2,}|\t', line.strip()) if c]
        if len(cols) >= 2:
            headers = cols
            break
    preview = content[:1200]
    return {'kind': 'pdf', 'filename': name, 'sheets': [],
            'headers': headers, 'sample': [], 'summary': _schema_text(headers) or preview,
            'preview': preview, 'pages': len(reader.pages)}


def _schema_text(headers):
    if not headers:
        return ''
    letters = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ'
    parts = []
    for i, h in enumerate(headers[:12]):
        h = str(h).strip() or f'列{i + 1}'
        col = letters[i] if i < 26 else f'列{i + 1}'
        parts.append(f'{col}列 {h}')
    return ' | '.join(parts)


@app.route('/api/feedback', methods=['POST'])
def feedback():
    """收集 👍/👎 反馈，用于优化 Prompt。"""
    username = _current_user()
    if not username:
        return jsonify({'error': '请先登录'}), 401
    body = request.get_json(silent=True) or {}
    item = {
        'time': time.strftime('%Y-%m-%d %H:%M:%S'),
        'username': username,
        'vote': 'up' if body.get('vote') == 'up' else 'down',
        'mode': (body.get('mode') or '')[:20],
        'prompt': (body.get('prompt') or '')[:1000],
        'comment': (body.get('comment') or '')[:1000],
    }
    fb_file = os.path.join(BASE_DIR, 'feedback.json')
    with _lock:
        arr = []
        if os.path.exists(fb_file):
            try:
                with open(fb_file, 'r', encoding='utf-8') as fp:
                    arr = json.load(fp)
            except Exception:
                arr = []
        arr.append(item)
        try:
            with open(fb_file, 'w', encoding='utf-8') as fp:
                json.dump(arr, fp, ensure_ascii=False, indent=2)
        except Exception:
            return jsonify({'error': '保存反馈失败'}), 500
    return jsonify({'ok': True})


@app.route('/api/share')
def share():
    """返回局域网分享地址。"""
    if not _current_user():
        return jsonify({'error': '请先登录'}), 401
    ip = get_local_ip()
    return jsonify({'lan_url': f'http://{ip}:5000', 'port': 5000,
                    'local_url': 'http://127.0.0.1:5000'})


@app.route('/api/history')
def history_list():
    username = _current_user()
    if not username or username not in _users:
        return jsonify({'error': '请先登录'}), 401
    hist = _users.get(username, {}).get('history', [])
    items = []
    for h in hist:
        r = h.get('result') or {}
        items.append({
            'id': h.get('id'), 'time': h.get('time'), 'mode': h.get('mode'),
            'prompt': h.get('prompt'),
            'title': r.get('title') or r.get('category') or r.get('formula') or '',
        })
    return jsonify({'items': items, 'total': len(items)})


@app.route('/api/history/<hid>')
def history_detail(hid):
    username = _current_user()
    if not username or username not in _users:
        return jsonify({'error': '请先登录'}), 401
    for h in _users.get(username, {}).get('history', []):
        if h.get('id') == hid:
            return jsonify(h)
    return jsonify({'error': '记录不存在或已删除'}), 404


@app.route('/api/history/<hid>', methods=['DELETE'])
def history_delete(hid):
    username = _current_user()
    if not username or username not in _users:
        return jsonify({'error': '请先登录'}), 401
    with _lock:
        u = _users.get(username, {})
        hist = u.get('history', [])
        u['history'] = [h for h in hist if h.get('id') != hid]
        _save_users()
    return jsonify({'ok': True})


def _find_qr_file(pid):
    """按优先顺序查找收款码图片：pay_<包>.png > pay_qr.png（兼容 .jpg/.jpeg）。"""
    static_dir = os.path.join(BASE_DIR, 'static')
    names = []
    if pid:
        names += [f'pay_{pid}.png', f'pay_{pid}.jpg', f'pay_{pid}.jpeg']
    names += ['pay_qr.png', 'pay_qr.jpg', 'pay_qr.jpeg']
    for n in names:
        if os.path.exists(os.path.join(static_dir, n)):
            return n
    return None


@app.route('/api/pay_qr')
def pay_qr():
    """支付二维码：优先用 static/pay_qr.png（或 pay_<包>.png），否则动态生成。"""
    pid = (request.args.get('pack') or '').strip()
    name = _find_qr_file(pid)
    if name:
        return send_from_directory(os.path.join(BASE_DIR, 'static'), name)
    if pid:
        content = (os.environ.get('PAY_QR_CONTENT_' + pid.upper())
                   or os.environ.get('PAY_QR_CONTENT')
                   or f'https://example.com/pay/{pid}')
    else:
        content = os.environ.get('PAY_QR_CONTENT') or 'https://example.com/pay/pro'
    try:
        import qrcode, io
        img = qrcode.make(content)
        buf = io.BytesIO()
        img.save(buf, format='PNG')
        buf.seek(0)
        return send_file(buf, mimetype='image/png')
    except Exception as e:
        return jsonify({'error': f'二维码生成失败：{e}'}), 500


@app.route('/api/products')
def products():
    username = _current_user()
    if not username or username not in _users:
        return jsonify({'error': '请先登录'}), 401
    purchased = list(_users.get(username, {}).get('packs', {}).keys())
    return jsonify({'products': packs.PRODUCTS, 'purchased': purchased})


@app.route('/api/order/create', methods=['POST'])
def order_create():
    """下单：生成唯一订单号，用户付款时把它填进微信“添加备注”，便于人工核对。"""
    username = _current_user()
    if not username or username not in _users:
        return jsonify({'error': '请先登录'}), 401
    body = request.get_json(silent=True) or {}
    pid = (body.get('pack_id') or '').strip()
    prod = packs.get_product(pid)
    if not prod:
        return jsonify({'error': '场景包不存在'}), 404
    if pid in _users.get(username, {}).get('packs', {}):
        return jsonify({'ok': True, 'already': True, 'pack_id': pid, **_user_status(username)})
    with _lock:
        # 同一用户同一场景包复用未支付订单，避免刷单
        for o in _orders:
            if o['username'] == username and o['pack_id'] == pid and o['status'] == 'pending':
                return jsonify({'ok': True, 'order': o})
        order = {
            'id': 'EX' + secrets.token_hex(3).upper(),
            'username': username,
            'pack_id': pid,
            'pack_name': prod['name'],
            'amount': prod['price'],
            'status': 'pending',
            'created_at': time.strftime('%Y-%m-%d %H:%M:%S'),
        }
        _orders.insert(0, order)
        _save_orders()
    return jsonify({'ok': True, 'order': order})


@app.route('/api/order/<oid>')
def order_detail(oid):
    username = _current_user()
    if not username:
        return jsonify({'error': '请先登录'}), 401
    for o in _orders:
        if o['id'] == oid and o['username'] == username:
            return jsonify(o)
    return jsonify({'error': '订单不存在'}), 404


@app.route('/api/admin/orders')
def admin_orders():
    token = request.args.get('token') or request.headers.get('X-Admin-Token')
    if not _admin_ok(token):
        return jsonify({'error': '管理员口令错误'}), 403
    with _lock:
        return jsonify({'items': _orders[:200]})


@app.route('/api/admin/approve', methods=['POST'])
def admin_approve():
    token = request.args.get('token') or request.headers.get('X-Admin-Token')
    if not _admin_ok(token):
        return jsonify({'error': '管理员口令错误'}), 403
    body = request.get_json(silent=True) or {}
    oid = (body.get('order_id') or '').strip()
    with _lock:
        for o in _orders:
            if o['id'] != oid:
                continue
            if o['status'] == 'paid':
                return jsonify({'ok': True, 'order': o})
            u = _users.get(o['username'])
            if not u:
                return jsonify({'error': '下单用户已不存在'}), 404
            u.setdefault('packs', {})[o['pack_id']] = time.strftime('%Y-%m-%d %H:%M:%S')
            u['pro'] = True
            o['status'] = 'paid'
            o['paid_at'] = time.strftime('%Y-%m-%d %H:%M:%S')
            _save_users()
            _save_orders()
            return jsonify({'ok': True, 'order': o})
    return jsonify({'error': '订单不存在'}), 404


@app.route('/admin')
def admin_page():
    """人工核销后台（口令通过 ?token= 传入）。"""
    return send_from_directory('templates', 'admin.html')


@app.route('/api/pack/<pid>')
def pack_detail(pid):
    username = _current_user()
    if not username or username not in _users:
        return jsonify({'error': '请先登录'}), 401
    prod = packs.get_product(pid)
    data = packs.get_pack(pid)
    if not prod or not data:
        return jsonify({'error': '场景包不存在'}), 404
    purchased = pid in _users.get(username, {}).get('packs', {})
    if not purchased:
        return jsonify({'error': '尚未购买该场景包', 'code': 'NEED_BUY'}), 402
    return jsonify({
        'ok': True, 'product': prod,
        'formulas': [{'title': t, 'formula': f, 'note': n} for t, f, n in data['formulas']],
        'vba': [{'title': t, 'code': c} for t, c in data['vba']],
        'demo': bool(data.get('demo')),
    })


@app.route('/api/pack/<pid>/demo.xlsx')
def pack_demo(pid):
    username = _current_user()
    if not username or username not in _users:
        return jsonify({'error': '请先登录'}), 401
    if pid != 'hr' or pid not in _users.get(username, {}).get('packs', {}):
        return jsonify({'error': '无权限下载'}), 403
    from openpyxl import Workbook
    import io
    wb = Workbook()
    ws: Any = wb.active
    ws.title = 'HR示例数据'
    ws.append(['员工姓名', '身份证号', '部门', '入职日期', '应发工资', '迟到次数', '旷工次数'])
    fake = [
        ('张三', '110101199003071234', '财务部', '2019-03-01', 12000, 2, 0),
        ('李四', '44030119851231002X', '人事部', '2021-07-15', 9000, 1, 1),
        ('王五', '320102199208121111', '销售部', '2018-11-20', 15000, 4, 0),
        ('赵六', '510104199506053333', '技术部', '2022-02-10', 18000, 0, 0),
        ('孙七', '330106198711224444', '财务部', '2020-05-06', 11000, 3, 0),
        ('周八', '420106199901015555', '销售部', '2023-01-09', 8000, 1, 0),
        ('吴九', '370102199310106666', '技术部', '2017-09-18', 20000, 0, 1),
        ('郑十', '610103199712127777', '人事部', '2024-04-01', 7500, 2, 0),
    ]
    for row in fake:
        ws.append(list(row))
    for col, width in zip('ABCDEFG', [12, 24, 12, 14, 12, 10, 10]):
        ws.column_dimensions[col].width = width
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(
        buf,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        as_attachment=True,
        download_name='HR示例数据.xlsx',
    )


application = app


def get_local_ip():
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        s.connect(('8.8.8.8', 80))
        ip = s.getsockname()[0]
        s.close()
        return ip
    except Exception:
        return '127.0.0.1'


if __name__ == '__main__':
    from waitress import serve
    ip = get_local_ip()
    print('=' * 52)
    print('  AI 写 Excel 公式  已启动')
    print('  本机访问:   http://127.0.0.1:5000')
    print(f'  局域网访问: http://{ip}:5000   (同一网络下别人电脑用这个)')
    print(f'  收款核销后台: http://127.0.0.1:5000/admin?token={_admin_token()}')
    print('  （把这个后台地址保存好，别人付款后在这里一键开通）')
    print('=' * 52)
    serve(app, host='0.0.0.0', port=5000)
