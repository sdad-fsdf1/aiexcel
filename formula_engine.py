# -*- coding: utf-8 -*-
"""规则引擎：大白话 -> Excel 公式 + 逐片段白话解释 + WPS 中文版函数映射。"""
import re

# 英文函数名 -> WPS / 中文版 Excel 函数名
WPS_MAP = {
    'SUMIFS': '多条件求和', 'AVERAGEIFS': '多条件平均值', 'COUNTIFS': '多条件计数',
    'SUMIF': '条件求和', 'COUNTIF': '条件计数', 'AVERAGEIF': '条件平均值',
    'VLOOKUP': '垂直查找', 'HLOOKUP': '水平查找', 'XLOOKUP': '查找',
    'INDEX': '索引', 'MATCH': '匹配', 'IFS': '多条件', 'IF': '如果',
    'SUBTOTAL': '分类汇总', 'SUMPRODUCT': '乘积和', 'SUM': '求和',
    'AVERAGE': '平均值', 'COUNT': '计数', 'COUNTA': '非空计数',
    'MAX': '最大值', 'MIN': '最小值', 'ROUND': '四舍五入', 'ROUNDUP': '向上取整',
    'ROUNDDOWN': '向下取整', 'INT': '取整', 'ABS': '绝对值', 'MOD': '求余',
    'AND': '且', 'OR': '或', 'NOT': '非', 'LEFT': '左截取', 'RIGHT': '右截取',
    'MID': '中间截取', 'LEN': '长度', 'CONCAT': '合并', 'CONCATENATE': '合并',
    'TEXT': '转文本', 'TODAY': '今天', 'NOW': '现在', 'DATEDIF': '日期间隔',
    'RANK': '排名', 'LARGE': '第k大值', 'SMALL': '第k小值',
    'IFERROR': '容错', 'SLN': '直线折旧', 'DB': '固定余额折旧', 'SYD': '年数总和折旧',
}

# 领域边界：明显不属于 Excel/WPS 表格范畴的需求
_OUT_OF_SCOPE = [
    '爬虫', '写诗', '作诗', '写一首', '写首', '小说', '讲个笑话', '笑话',
    '作文', '情书', '歌词', '翻译成', '讲个故事', '算命', '星座', '菜谱',
    '旅游攻略', '写代码', '编个故事',
]

# 领域关键词：用于判断“模糊输入”是否真的没有一个可识别的业务点
_DOMAIN_WORDS = [
    '求和', '总和', '合计', '加总', '总计', '汇总', '平均', '均值',
    '最大', '最高', '最小', '最低', '计数', '统计', '数量', '多少',
    '占比', '百分比', '%', '增长', '差', '减', '利润', '剩余', '结余',
    '如果', '满足', '条件', '判断', '是否', '筛选', '排序', '排名',
    '查找', '匹配', '对账', '核对', '勾稽', '提取', '分列', '合并',
    '去重', '重复', '唯一', '折旧', '残值', '个税', '所得税', '税',
    '工资', '工龄', '年假', '考勤', '迟到', '旷工', '打卡', '加班',
    '身份证', '生日', '出生', '性别', '年龄', '退休', '生肖', '日期',
    '金额', 'ROI', '投产', '阶梯', '提成', '档位', '部门', '地区',
    '客户', '销售', '库存', '订单', '公式', '函数', '透视', '换行',
]


def _notice(kind, title, message, questions=None):
    """统一的“不生成公式”提示卡：clarify 反问 / out_of_scope 超纲。"""
    return {
        'notice': {
            'kind': kind,
            'title': title,
            'message': message,
            'questions': questions or [],
        },
        'explanation': [],
    }


# 解析 “A列是销售额” 这类描述，建立 名称->列字母 映射
def parse_columns(text):
    mapping = {}
    for m in re.finditer(r'([A-Za-z]{1,3})\s*列(?:是|为|[:：]|\s)\s*([^\s,，。；;、]+)', text):
        mapping[m.group(2)] = m.group(1).upper()
    return mapping

def _col_for(cols, *keywords):
    for name, c in cols.items():
        if any(k in name for k in keywords):
            return c
    return None

def to_wps(formula):
    out = formula
    for en in sorted(WPS_MAP, key=len, reverse=True):
        out = re.sub(r'\b' + en + r'\b', WPS_MAP[en], out, flags=re.IGNORECASE)
    return out

# 给函数片段生成白话解释
def explain_function(func):
    f = func.upper()
    return {
        'SUM': '求和：把括号里的所有数字加起来。',
        'AVERAGE': '平均值：总和除以个数。',
        'COUNT': '计数：统计区域里数字的个数。',
        'MAX': '最大值：返回区域里最大的数。',
        'MIN': '最小值：返回区域里最小的数。',
        'IF': '如果：条件成立返回一个值，否则返回另一个值。',
        'IFS': '多条件：依次判断多个条件，命中哪个就返回对应结果。',
        'SUMIF': '条件求和：满足指定条件的才加总。',
        'SUMIFS': '多条件求和：同时满足多个条件的才加总。',
        'COUNTIF': '条件计数：统计满足条件的单元格个数。',
        'VLOOKUP': '垂直查找：在某列找一个值，找到后返回同行指定列的内容。',
        'XLOOKUP': '查找：VLOOKUP 的升级版，更灵活、不会因插列出错。',
        'INDEX': '索引：根据行列号取单元格内容。',
        'MATCH': '匹配：找一个值在区域里的位置（第几行/列）。',
        'ROUND': '四舍五入：按指定小数位取整。',
        'AND': '且：多个条件同时成立。',
        'OR': '或：多个条件任一成立。',
        'FALSE': '精确匹配：必须完全相等才算找到。',
        'TRUE': '近似匹配：找不到精确值时返回小于它的最大值（需首列升序）。',
        '0': '在查找类函数中表示“精确匹配”。',
    }.get(f, f'{func}：Excel 内置函数。')

def _explain_formula(formula):
    funcs = re.findall(r'\b[A-Z]{2,}(?=\()', formula.upper())
    seen, out = set(), []
    for f in funcs:
        if f not in seen:
            seen.add(f)
            out.append({'fragment': f, 'meaning': explain_function(f)})
    if 'FALSE' in formula.upper():
        out.append({'fragment': 'FALSE', 'meaning': explain_function('FALSE')})
    return out

def generate(prompt):
    text = prompt.strip()
    low = text.lower()
    cols = parse_columns(text)
    formula = None
    category = '通用'

    # ===== 0. 领域边界：非 Excel 需求直接引导回本工具范围 =====
    if any(k in low for k in _OUT_OF_SCOPE):
        return _notice(
            'out_of_scope', '这个需求不在表格工具的范围里',
            '我专注 Excel / WPS 办公：公式、VBA 宏、正则提取、透视表步骤。'
            '写诗、爬虫、聊天这类需求请用通用 AI 助手。',
            questions=['如果你其实是想处理表格，可以换成：A列是什么 | 想算出什么结果'],
        )

    # ===== 0a. 模糊输入：没有可识别业务点时不瞎编公式，先反问 =====
    if not cols and len(text) <= 30 and not any(k in text for k in _DOMAIN_WORDS):
        return _notice(
            'clarify', '再多说一句，我才能算准',
            '你的描述里我没找到“算什么”和“在哪一列”，随便给个公式你会用不了，所以先确认两件事：',
            questions=[
                '① 数据在哪几列？例如：A列是姓名，B列是工资',
                '② 想得到什么结果？例如：算出每人实发工资 / 统计每个部门人数',
            ],
        )

    # 0-0. 退休年龄 / 生肖（必须在身份证之前，避免被生日场景截走）
    if any(k in text for k in ['退休', '生肖']):
        items = []
        if '退休' in text:
            items.append(('退休年龄', '=IF(C2="男",60,IF(D2="干部",55,50))',
                          '男满60岁退休；女干部55岁、女工人50岁。C2 是性别、D2 是身份（干部/工人）。'))
        if '生肖' in text:
            if '身份证' in text:
                items.append(('生肖', '=MID("鼠牛虎兔龙蛇马羊猴鸡狗猪",MOD(MID(B2,7,4)-4,12)+1,1)',
                              '从身份证第7位取4位出生年份，按“年份-4 对12取余”定位生肖。'))
            else:
                items.append(('生肖', '=MID("鼠牛虎兔龙蛇马羊猴鸡狗猪",MOD(YEAR(B2)-4,12)+1,1)',
                              '用出生年份对12取余，在12生肖字符串里取对应字符。'))
        data = _pack(items[0][1], '退休/生肖')
        data['explanation'] = [{'fragment': f'{lab}：{f}', 'meaning': m} for lab, f, m in items] \
            + data['explanation'] \
            + [{'fragment': '💡 使用提示', 'meaning': '我国退休政策正在渐进式调整，具体年龄口径请以单位/当地社保最新规定为准。'}]
        return data

    # 0-0b. 两列金额对不上，找差异行（含条件格式）
    if any(k in text for k in ['对不上', '差异', '不一致']) and any(k in text for k in ['金额', '对账', '核对']):
        data = _pack('=IF(ROUND(B2,2)<>ROUND(C2,2),"差异","")', '差异行定位',
                     extra_hint='B2、C2 是两列待比对金额；ROUND(...,2) 先统一保留两位小数，避免浮点误差误报。')
        data['guide'] = {
            'beginner_steps': [
                '在 D2 输入上面的公式，回车后双击右下角填充柄向下填充。',
                '选中 D 列 → 开始 → 条件格式 → 突出显示单元格规则 → 等于 → 输入“差异” → 设为红底红字。',
                '点 D 列筛选按钮，只勾选“差异”，即筛出所有对不上的行。',
                '若要标红整行：选中 A:D → 条件格式 → 新建规则 → 使用公式 → 输入 =$D2="差异" → 设填充色。',
            ],
            'pitfalls': [
                '金额列若含文本（如“1,200元”）需先清洗成纯数字，否则会全部判断为差异。',
                'ROUND 只保留 2 位小数，若业务要求 4 位请改成 ROUND(...,4)。',
            ],
        }
        return data

    # 0-1. 身份证号提取生日 / 性别 / 年龄
    if '身份证' in text:
        items = []
        if any(k in text for k in ['出生', '生日', '日期']):
            items.append(('出生日期', '=TEXT(MID(B2,7,8),"0000-00-00")',
                          '从身份证第 7 位起截取 8 位（YYYYMMDD），再用 TEXT 格式化成日期。'))
        if '性别' in text:
            items.append(('性别', '=IF(MOD(MID(B2,17,1),2)=1,"男","女")',
                          '取第 17 位（倒数第 2 位）数字，奇数为男、偶数为女。'))
        if '年龄' in text:
            items.append(('年龄', '=DATEDIF(TEXT(MID(B2,7,8),"0000-00-00"),TODAY(),"Y")',
                          '用出生日期与今天做日期间隔，第三参数 "Y" 表示按整年计算年龄。'))
        if not items:
            items.append(('出生日期', '=TEXT(MID(B2,7,8),"0000-00-00")',
                          '从身份证第 7 位起截取 8 位并格式化为日期。'))
        data = _pack(items[0][1], '身份证提取')
        data['explanation'] = [{'fragment': f'{lab}：{f}', 'meaning': m} for lab, f, m in items] \
            + data['explanation'] \
            + [{'fragment': '💡 使用提示', 'meaning': 'B2 是身份证号所在单元格，若在其它列请整体替换列字母，再向下填充。'}]
        return data

    # 0-2. 工龄算年假
    if '年假' in text or ('工龄' in text and '假' in text):
        return _pack('=IF(C2<1,0,IF(C2<10,5,IF(C2<20,10,15)))', '年假计算',
                     extra_hint='C2 是工龄（年）：不满1年0天、1~10年5天、10~20年10天、20年以上15天；按公司制度改数字即可。')

    # 0-2b. 工资核算（应发 - 迟到/旷工/请假扣款），必须排在考勤统计之前
    if any(k in text for k in ['实发', '应发', '工资']) and \
       any(k in text for k in ['扣', '迟到', '旷工', '请假']):
        late = re.search(r'迟到[^0-9]{0,20}?扣\s*(\d+)', text)
        absent = re.search(r'旷工[^0-9]{0,20}?扣\s*(\d+)', text)
        days = re.search(r'工资\s*[/／]\s*(\d+)', text)
        late_fee = late.group(1) if late else '50'
        absent_fee = absent.group(1) if absent else '200'
        month_days = days.group(1) if days else '22'
        main = f'=ROUND(B2-C2*{late_fee}-D2*{absent_fee}-E2*B2/{month_days},2)'
        data = _pack(
            main, '实发工资计算',
            extra_hint=f'B2 应发工资，C2 迟到次数（每次扣 {late_fee}），'
                       f'D2 旷工次数（每次扣 {absent_fee}），E2 请假天数（按 B2/{month_days} 扣日薪）。')
        if '建议谈话' in text or '谈话' in text or '超过3' in text:
            data['explanation'].insert(0, {
                'fragment': 'G列 谈话提醒：=IF(D2>3,"建议谈话","")',
                'meaning': '旷工天数大于 3 天时显示“建议谈话”，否则留空；阈值按公司制度改 IF 里的 3。',
            })
        data['explanation'].insert(0, {
            'fragment': f'F列 实发工资：{main}',
            'meaning': '应发工资减去迟到、旷工、请假三项扣款；ROUND 保留两位小数，避免浮点误差。',
        })
        return data

    # 0-3. 考勤统计（迟到 / 旷工）
    if any(k in text for k in ['考勤', '迟到', '旷工', '打卡']):
        return _pack('=COUNTIFS(A:A,"张三",C:C,"迟到")', '考勤统计',
                     extra_hint='A:A 是姓名列，C:C 是考勤状态列；统计旷工把 "迟到" 换成 "旷工"，换人改 "张三"。')

    # 0-4a. 年终奖单独计税（不是工资薪金七级累进，必须排在个税之前）
    if any(k in text for k in ['年终奖', '年终奖金', '全年一次性']):
        return _pack(
            '=IF(B2<=36000,B2*0.03,IF(B2<=144000,1080+(B2-36000)*0.1,11880+(B2-144000)*0.2))',
            '年终奖个税（分段累进）',
            extra_hint='B2 为年终奖金额，按你给的三档分段累进：≤36000 全额 3%；'
                      '36000~144000 的部分 10%（扣速算 1080）；超过 144000 的部分 20%（扣速算 11880）。'
                      '若你们按“全年一次性奖金”法定算法（先除以 12 找税率，再全额×税率-速算扣除数），用公式：'
                      '=ROUND(B2*LOOKUP(B2/12,{0,3000,12000,25000,35000,55000,80000},{0.03,0.1,0.2,0.25,0.3,0.35,0.45})'
                      '-LOOKUP(B2/12,{0,3000,12000,25000,35000,55000,80000},{0,210,1410,2660,4410,7160,15160}),2)')

    # 0-4. 阶梯个税
    if any(k in text for k in ['个税', '所得税', '累进', '税率']):
        return _pack('=ROUND(MAX((B2-5000)*{0.03,0.1,0.2,0.25,0.3,0.35,0.45}-{0,210,1410,2660,4410,7160,15160},0),2)',
                     '个税计算',
                     extra_hint='B2 为应发工资；这是“5000 起征点 + 七级超额累进”的经典写法，{ } 内依次是各级税率与速算扣除数。')

    # 0-5. 固定资产折旧
    if any(k in text for k in ['折旧', '残值', '固定资产']):
        return _pack('=SLN(B2,C2,D2*12)', '折旧计算',
                     extra_hint='SLN(原值, 残值, 折旧年限) 是直线法；D2*12 把“年”换算成“月”，得到每月折旧额。')

    # 0-6. 跨表对账
    if any(k in text for k in ['对账', '核对', '勾稽']):
        return _pack('=IFERROR(VLOOKUP(A2,Sheet2!A:B,2,FALSE),"未匹配")', '跨表对账',
                     extra_hint='找不到时返回“未匹配”；把 Sheet2!A:B 换成对方表格区域，2 表示取第 2 列金额。')

    # 0-7. ROI 投产比
    if 'roi' in text.lower() or '投产' in text:
        return _pack('=(B2-A2)/A2', 'ROI 投产比',
                     extra_hint='ROI =（成交金额 - 投放成本）/ 投放成本；A2 成本、B2 成交，结果是小数，可设为百分比格式。')

    # 0-8. 去重计数
    if any(k in text for k in ['去重', '不重复', '唯一值']):
        return _pack('=SUMPRODUCT((A2:A100<>"")/COUNTIF(A2:A100,A2:A100&""))', '去重计数',
                     extra_hint='统计 A2:A100 里不重复的个数；区域按实际数据范围改，且不要包含空行。')

    # 0-9. 提取第 N 个邮箱 / 手机号（必须先于“跨表查找”，否则会被 VLOOKUP 截走）
    nth = re.search(r'第\s*([0-9一二三四五六七八九十]+)\s*个', text)
    if nth and any(k in text for k in ['邮箱', '手机', '电话', '号码']):
        n_raw = nth.group(1)
        cn = {'一': 1, '二': 2, '三': 3, '四': 4, '五': 5,
              '六': 6, '七': 7, '八': 8, '九': 9, '十': 10}
        n = int(n_raw) if n_raw.isdigit() else cn.get(n_raw, 1)
        formula = ('=TRIM(MID(SUBSTITUTE(SUBSTITUTE(A2,"，",","),",",REPT(" ",100)),'
                   f'({n}-1)*100+1,100))')
        data = _pack(formula, f'提取第 {n} 个',
                     extra_hint=f'A2 是存放多个邮箱/手机号的单元格，要求它们用逗号隔开（中英文逗号都行）。'
                                f'这条公式取第 {n} 段；如果号码混在句子里没有统一分隔符，建议先用'
                                f'“数据 → 分列”按分隔符拆成多列，再用 INDEX 取第 {n} 列。')
        data['guide'] = {
            'beginner_steps': [
                '先把同一个单元格里的多个邮箱/手机号统一成英文逗号分隔（用 Ctrl+H 替换“，”为“,”）。',
                '在目标单元格粘贴上面的公式，回车即可得到第 ' + str(n) + ' 个。',
                '如果一列有多个单元格要处理，双击公式右下角的填充柄向下填充。',
            ],
            'pitfalls': [
                '分隔符不统一（有的空格、有的分号）时结果会错位，先统一分隔符。',
                'Excel 2019 及以下不支持 TEXTSPLIT / TEXTBEFORE，本公式用的 MID + SUBSTITUTE 各版本通用。',
            ],
        }
        return data

    # 1. 跨表查找 / 匹配（“提取”不再算跨表，避免把普通提取需求误判成 VLOOKUP）
    if any(k in text for k in ['匹配', '查找', 'vlookup', '跨表', '库存']) and \
       not any(k in text for k in ['第', '文本', '字符串']):
        formula = '=IFERROR(VLOOKUP(A2,Sheet2!A:B,2,FALSE),"未找到")'
        return _pack(formula, '跨表匹配',
                     extra_hint='把 Sheet2!A:B 换成你的数据源区域，2 表示返回第 2 列；IFERROR 让找不到时显示“未找到”。')

    # 2. 阶梯提成 / 分段
    if any(k in text for k in ['阶梯', '提成', '分段', '档位']):
        formula = '=IF(B2<=10000,B2*0.05,IF(B2<=30000,B2*0.08,B2*0.12))'
        return _pack(formula, '阶梯计算',
                     extra_hint='B2 为业绩单元格：≤1万提5%、1~3万提8%、>3万提12%，按需改金额和比例。')

    # 3. 多条件求和
    _sum_words = ['求和', '总和', '合计', '加总', '总计']
    if (any(w in text for w in _sum_words) and any(k in text for k in ['条件', '且', '并且', '同时', '多条件'])) or '多条件求和' in text:
        formula = '=SUMIFS(C:C,A:A,"华东",B:B,">1000")'
        return _pack(formula, '多条件求和',
                     extra_hint='C:C 是要求和的列，A:A、B:B 是条件列，条件用双引号包裹，可继续追加更多条件对。')

    # 4. 差 / 利润 / 剩余
    if any(k in text for k in ['利润', '剩余', '结余']):
        minus = _col_for(cols, '成本', '支出', '费用', '扣') or 'B'
        base = _col_for(cols, '销售额', '收入', '金额', '总价', '原价') or 'A'
        formula = f'={base}2-{minus}2' if base != minus else '=A2-B2'
        category = '差额计算'
    elif any(k in text for k in ['减', '差', '减去']):
        formula = '=A2-B2'
        category = '差额计算'

    # 5. 百分比 / 占比
    elif any(k in text for k in ['占比', '百分比', '%', '增长率']):
        formula = '=B2/SUM(B:B)'
        category = '占比/百分比'

    # 6. 求和
    elif any(k in text for k in ['求和', '合计', '总计', '加总', '总和']):
        c = list(cols.values())[0] if cols else 'A'
        formula = f'=SUM({c}2:{c}100)'
        category = '求和'

    # 7. 平均
    elif any(k in text for k in ['平均', '均值']):
        c = list(cols.values())[0] if cols else 'A'
        formula = f'=AVERAGE({c}2:{c}100)'
        category = '平均值'

    # 8. 最大/最小
    elif any(k in text for k in ['最大', '最高']):
        c = list(cols.values())[0] if cols else 'A'
        formula = f'=MAX({c}2:{c}100)'
        category = '最大值'
    elif any(k in text for k in ['最小', '最低']):
        c = list(cols.values())[0] if cols else 'A'
        formula = f'=MIN({c}2:{c}100)'
        category = '最小值'

    # 9. 条件判断
    elif any(k in text for k in ['如果', '满足', '条件', '判断', '是否']):
        c = list(cols.values())[0] if cols else 'A'
        formula = f'=IF({c}2>=60,"及格","不及格")'
        category = '条件判断'

    # 10. 计数
    elif any(k in text for k in ['计数', '数量', '多少个', '统计']):
        c = list(cols.values())[0] if cols else 'A'
        formula = f'=COUNT({c}2:{c}100)'
        category = '计数'

    else:
        # 有列信息但识别不出运算意图时，不瞎给占位公式，先反问
        return _notice(
            'clarify', '还差一个关键动作',
            '我看到了你描述的数据列，但不确定你要做什么运算，先别急着套公式：',
            questions=[
                '要算出什么？求和 / 平均 / 占比 / 找差异 / 条件判断（及格、超标…）',
                '结果放在哪一列？例如：C列显示每人利润',
            ],
        )

    return _pack(formula, category)

def _pack(formula, category, extra_hint=None):
    expl = _explain_formula(formula)
    # 没有函数的纯算术公式，补一条结构说明，避免解释区空白
    if not expl:
        meaning = '这是一个基础算术公式：直接对单元格做加减乘除运算，把公式里的单元格引用（如 A2、B2）换成你表格里实际的单元格即可。'
        if '+' in formula: meaning += ' 其中 “+” 表示相加。'
        if '-' in formula: meaning += ' 其中 “-” 表示相减。'
        if '*' in formula: meaning += ' 其中 “*” 表示相乘。'
        if '/' in formula: meaning += ' 其中 “/” 表示相除。'
        expl = [{'fragment': '🧮 公式结构', 'meaning': meaning}]
    data = {
        'category': category,
        'formula': formula,
        'wps_formula': to_wps(formula),
        'explanation': expl,
    }
    if extra_hint:
        data['explanation'].append({'fragment': '💡 使用提示', 'meaning': extra_hint})
    return data

# —— 可选：若配置了真实大模型 Key，则优先调用 ——
def try_llm(prompt, persona=''):
    try:
        import os, json
        key = os.environ.get('OPENAI_API_KEY') or os.environ.get('DASHSCOPE_API_KEY')
        if not key:
            return None
        from openai import OpenAI
        client = OpenAI(api_key=key, base_url=os.environ.get('OPENAI_BASE_URL'))
        system = (
            '你是 Excel/WPS 公式专家，只服务表格相关需求。只返回 JSON，不要多余文字。\n'
            '[规则1 信息不足先反问] 若用户没说明"算什么"或"数据在哪列"，不要生成公式，'
            '返回 {"notice":{"kind":"clarify","title":"再多说一句","message":"...","questions":["①...","②..."]}}。\n'
            '[规则2 领域边界] 若需求与表格无关（写诗、爬虫、聊天等），返回 '
            '{"notice":{"kind":"out_of_scope","title":"超出范围","message":"我只做 Excel 公式/VBA/正则/透视表"}}。\n'
            '[规则3 版本兼容] 正常返回字段：formula（可用新版函数）、wps_formula（必须兼容 WPS 与 Excel 2019 及以下，'
            '如 TEXTBEFORE→LEFT+FIND、TEXTAFTER→MID+FIND、XLOOKUP→INDEX+MATCH）、'
            'explanation（数组[{fragment,meaning}]）、category。禁止只给新版函数。\n'
            '[规则4 安全] 不输出任何删除整表数据、调用系统命令的公式或代码。\n'
            '[规则5 不编造] 禁止用 A2/B2 占位符糊弄；涉及的列必须与用户描述一致。'
        )
        if persona:
            system = persona + '\n' + system
        resp = client.chat.completions.create(
            model=os.environ.get('LLM_MODEL', 'gpt-4o-mini'),
            messages=[
                {'role': 'system', 'content': system},
                {'role': 'user', 'content': prompt},
            ],
            temperature=0.2,
        )
        return json.loads(resp.choices[0].message.content or '')
    except Exception:
        return None
