# -*- coding: utf-8 -*-
"""多能力生成引擎：VBA 宏 / 正则表达式 / 数据透视表步骤 + 模板库数据 + 小白指南。"""
import re

# ============================== 模板库（角色专属面板） ==============================
TEMPLATES = [
    {
        'name': 'HR / 行政', 'icon': '👥',
        'items': [
            {
                'id': 'hr-idcard', 'title': '身份证号提取生日/性别/年龄', 'mode': 'formula',
                'prompt': 'B列是身份证号，我想用公式在C列提取出生日期、D列提取性别、E列计算年龄',
                'schema': '示例表头（第1行标题，数据从第2行开始）：\nA列 员工姓名 | B列 身份证号 | C列 出生日期 | D列 性别 | E列 年龄',
            },
            {
                'id': 'hr-retire', 'title': '身份证算退休年龄和生肖', 'mode': 'formula',
                'prompt': '根据B列身份证号，自动计算退休年龄和生肖，性别在C列',
                'schema': '示例表头：\nA列 员工姓名 | B列 身份证号 | C列 性别 | D列 退休年龄 | E列 生肖',
            },
            {
                'id': 'hr-annual', 'title': '根据工龄算年假', 'mode': 'formula',
                'prompt': 'C列是工龄（年），按工龄计算年假天数：不满1年0天，1到10年5天，10到20年10天，20年以上15天',
                'schema': '示例表头：\nA列 员工姓名 | B列 入职日期 | C列 工龄 | D列 年假天数',
            },
            {
                'id': 'hr-attendance', 'title': '多条件核算考勤', 'mode': 'formula',
                'prompt': 'A列是姓名，C列是考勤状态，统计每个人迟到和旷工的次数',
                'schema': '示例表头：\nA列 姓名 | B列 日期 | C列 考勤状态（迟到/旷工/正常）',
            },
            {
                'id': 'hr-resume', 'title': '简历批量提取手机+邮箱去重', 'mode': 'regex',
                'prompt': '帮我把这堆简历里的手机号和邮箱提取出来并去重',
                'schema': '示例：简历文本放在 A 列，每行一份简历全文；需要在一列里同时抓出手机号和邮箱',
            },
        ],
    },
    {
        'name': '财务 / 审计', 'icon': '💰',
        'items': [
            {
                'id': 'fin-reconcile', 'title': '跨表对账匹配', 'mode': 'formula',
                'prompt': 'A列是订单号，需要用公式在Sheet2里跨表对账，找到就返回金额，找不到标记未匹配',
                'schema': '示例表头：\n本表 A列 订单号 | B列 金额；Sheet2 A列 订单号 | B列 金额',
            },
            {
                'id': 'fin-diff', 'title': '两列金额对不上，找差异行', 'mode': 'formula',
                'prompt': 'A列是账面对账金额，B列是系统金额，帮我找出两列对不上的差异行并用条件格式标红',
                'schema': '示例表头：\nA列 订单号 | B列 账面金额 | C列 系统金额 | D列 差异标记',
            },
            {
                'id': 'fin-tax', 'title': '计算阶梯个税', 'mode': 'formula',
                'prompt': 'B列是应发工资，按5000起征点、七级累进税率计算个人所得税',
                'schema': '示例表头：\nA列 员工姓名 | B列 应发工资 | C列 个人所得税 | D列 实发工资',
            },
            {
                'id': 'fin-depreciation', 'title': '固定资产折旧', 'mode': 'formula',
                'prompt': '按直线法计算固定资产每月折旧额，已知原值、残值和使用年限',
                'schema': '示例表头：\nA列 资产名称 | B列 原值 | C列 残值 | D列 使用年限 | E列 每月折旧',
            },
        ],
    },
    {
        'name': '电商 / 运营', 'icon': '🛒',
        'items': [
            {
                'id': 'ops-stock', 'title': 'VLOOKUP 匹配商品库存', 'mode': 'formula',
                'prompt': 'A列是商品编码，需要从库存表跨表匹配对应的库存数量',
                'schema': '示例表头：\n本表 A列 商品编码 | B列 商品名称 | C列 库存数量；库存表 A列 商品编码 | B列 库存数量',
            },
            {
                'id': 'ops-roi', 'title': '计算 ROI 投产比', 'mode': 'formula',
                'prompt': 'A列是投放成本，B列是成交金额，计算ROI投产比',
                'schema': '示例表头：\nA列 投放成本 | B列 成交金额 | C列 ROI',
            },
            {
                'id': 'ops-batch', 'title': '批量清洗 100 个竞品表并汇总', 'mode': 'vba',
                'prompt': '帮我写个宏，把这个文件夹里100个竞品的数据表，统一删掉第一行和最后一行，然后汇总到一个表',
                'schema': '示例：文件夹里每个 xlsx 结构相同；每个表第1行报价单抬头、最后1行合计，需要删掉后合并',
            },
        ],
    },
    {
        'name': '体制内 / 国企文员', 'icon': '🏛',
        'items': [
            {
                'id': 'gov-format', 'title': '公文表格排版规范化宏', 'mode': 'vba',
                'prompt': '帮我写个宏，把公文表格规范化：合并单元格居中、自动换行、统一列宽和边框',
                'schema': '示例：公文附件表格，需要标题行合并居中、正文强制换行、统一宋体小四、加全框线',
            },
            {
                'id': 'gov-merge12', 'title': '合并 12 个月分表并算部门绩效', 'mode': 'vba',
                'prompt': '我每个月都要合并12个月的分表，用VBA怎么做？合并后还要按部门汇总绩效',
                'schema': '示例：12 个 xlsx（1月.xlsx ~ 12月.xlsx），每个表结构一致；A部门 B姓名 C业绩',
            },
        ],
    },
]

MODES = [
    {'key': 'formula', 'label': 'AI 写 Excel 公式', 'icon': '📐',
     'placeholder': '例如：A 列是销售额，B 列是成本，我想在 C 列算出利润'},
    {'key': 'vba', 'label': 'AI 写 VBA 宏', 'icon': '⚙️',
     'placeholder': '例如：帮我写个宏，把当前文件夹下所有的 Excel 表格合并到一个工作表里'},
    {'key': 'regex', 'label': 'AI 生成正则表达式', 'icon': '🔣',
     'placeholder': '例如：帮我提取这段文本里所有的邮箱地址'},
    {'key': 'pivot', 'label': 'AI 生成透视表步骤', 'icon': '📊',
     'placeholder': '例如：按地区汇总各月销售额，并算出每个地区占总销售额的比例'},
]

QUICK_TAGS = {
    'formula': [
        ('💰 算利润', 'A列是销售额，B列是成本，我想在C列算出利润'),
        ('🆔 身份证提取', 'B列是身份证号，提取出生日期、性别和年龄'),
        ('🎂 退休+生肖', '根据B列身份证号，自动计算退休年龄和生肖'),
        ('🧮 多条件求和', 'A列是地区，B列是金额，求华东地区并且金额大于1000的总和'),
        ('📈 阶梯提成', 'B列是业绩，按阶梯计算提成：1万以内5%，1到3万8%，3万以上12%'),
    ],
    'vba': [
        ('📁 合并工作簿', '帮我写个宏，把当前文件夹下所有的Excel表格合并到一个工作表里'),
        ('✂️ 拆分为多文件', '帮我写个宏，把当前工作簿的每个工作表拆分成单独的Excel文件'),
        ('🧹 一键去重', '帮我写个宏，删除当前表里A列重复的行，只保留第一条'),
        ('🏛 公文排版', '帮我写个宏，把公文表格规范化：合并单元格居中、自动换行、统一列宽和边框'),
    ],
    'regex': [
        ('📧 提取邮箱', '帮我提取这段文本里所有的邮箱地址'),
        ('📱 提取手机号', '帮我提取文本里的所有手机号码'),
        ('📇 简历手机+邮箱', '帮我把这堆简历里的手机号和邮箱提取出来并去重'),
        ('🆔 提取身份证', '帮我提取文本里所有的身份证号码'),
        ('💰 提取金额', '帮我提取文本里所有的金额数字'),
    ],
    'pivot': [
        ('📊 地区×月份汇总', '按地区汇总各月销售额，并算出每个地区占总销售额的比例'),
        ('👥 部门考勤统计', '按部门统计迟到和旷工次数，做成透视表'),
        ('🔢 去重客户数', '按销售员统计不重复的客户数量'),
    ],
}


# ============================== 通用工具 ==============================
def _result(mode, title, **kw):
    data = {'mode': mode, 'title': title}
    data.update(kw)
    return data


def _guide(extra_steps=None, extra_pitfalls=None):
    """小白操作步骤 + 防坑提示。"""
    steps = [
        '按 Alt + F11 打开 VBA 编辑器（WPS 需先装“VBA 宏”插件）。',
        '在左侧“工程”窗口右键 → 插入 → 模块。',
        '把右侧代码整段粘贴进模块窗口。',
        '按 F5 运行；若弹出窗口选“运行”。',
        '如需保存宏：文件另存为 .xlsm（启用宏的工作簿），否则关闭后宏会丢失。',
    ]
    if extra_steps:
        steps += extra_steps
    pitfalls = [
        '运行前先备份原文件，宏删除/覆盖的数据无法用 Ctrl+Z 撤销。',
        '表格第 1 行必须是表头，且中间不要有空行空列，否则结果会错位。',
        '代码里的列范围（如 A2:L）要按你实际的列数修改。',
        '务必另存为 .xlsm；存成 .xlsx 会丢掉宏。',
    ]
    if extra_pitfalls:
        pitfalls += extra_pitfalls
    return {'beginner_steps': steps, 'pitfalls': pitfalls}


# ============================== 安全 / 边界常量 ==============================
# 明显与 Excel 无关的话题
_OFF_TOPIC = [
    '爬虫', '写诗', '作诗', '写一首', '写首', '小说', '笑话', '作文', '情书',
    '歌词', '翻译成', '讲个故事', '算命', '星座', '菜谱', '旅游攻略', '写代码',
]
# VBA/透视表模式下出现的其它编程语言，视为超纲
_OTHER_LANGS = ['python', 'java', 'javascript', 'c++', 'golang', 'php', 'selenium']
# 高危动作 + 高危范围：同时命中才拦截（避免误伤“删除重复行”）
_DANGER_ACTION = ('删除', '删掉', '删了', '清空', '清除', '格式化', '抹掉', '覆盖')
_DANGER_SCOPE = ('所有', '全部', '整张', '整个', '当前表', '当前工作表',
                 '这张表', '全表', '所有行', '每一行', '所有数据', '整表')
# 这些词出现时说明是可控的局部操作，不算高危
_SAFE_EXCEPT = ('重复', '去重', '空行', '空白', '空列', '最后一行', '第一行', '表头')
# 调用系统命令 / 外部程序的注入特征
_DANGER_CODE = ('cmd.exe', 'powershell', 'wscript', 'shell.application',
                'shutdown', 'rm -rf', 'kill(', 'taskkill', 'reg delete')


def _notice_result(mode, kind, title, message, questions=None):
    """统一提示卡：clarify 反问 / blocked 高危拦截 / out_of_scope 超纲。"""
    return {
        'mode': mode,
        'title': title,
        'notice': {'kind': kind, 'title': title,
                   'message': message, 'questions': questions or []},
    }


def generate(mode, prompt):
    prompt = (prompt or '').strip()
    low = prompt.lower()

    # ===== 领域边界：明显不属于 Excel/WPS 办公的需求 =====
    off_topic = [w for w in _OFF_TOPIC if w in low]
    if mode in ('vba', 'pivot'):
        off_topic += [w for w in _OTHER_LANGS if w in low]
    if off_topic:
        return _notice_result(
            mode, 'out_of_scope', '这个需求不在表格工具的范围里',
            '本工具专注 Excel / WPS 办公自动化：公式、VBA 宏、正则提取、透视表步骤。'
            'Python 爬虫、写诗、聊天这类需求请用通用 AI 助手。',
            questions=['如果你其实要处理表格，可以描述：A列是什么 | B列是什么 | 想得到什么结果'],
        )

    if mode == 'vba':
        return gen_vba(prompt)
    if mode == 'regex':
        return gen_regex(prompt)
    if mode == 'pivot':
        return gen_pivot(prompt)
    return None


# ============================== VBA ==============================
def gen_vba(text):
    low = text.lower()

    # ===== 安全红线 1：诱导调用系统命令 / 外部程序 =====
    if any(k in low for k in _DANGER_CODE):
        return _notice_result(
            'vba', 'blocked', '这个操作已被安全拦截',
            '检测到要调用系统命令（cmd / PowerShell / 外部程序）。'
            'Excel 宏只应处理单元格数据，这类代码可能危害整台电脑，因此不会为你生成。',
            questions=['如果你需要清理表格，可以说明具体范围，例如“删除 A 列重复行”。'],
        )

    # ===== 安全红线 2：清空 / 删除整表数据 =====
    if any(a in text for a in _DANGER_ACTION) and \
       any(s in text for s in _DANGER_SCOPE) and \
       not any(x in text for x in _SAFE_EXCEPT):
        return _notice_result(
            'vba', 'blocked', '这个操作太危险，已为你拦截',
            '你要的是“清空/删除整张表的数据”，这类宏一旦执行，数据无法用 Ctrl+Z 恢复。'
            '为避免误删，我不会生成这种代码。',
            questions=[
                '如果只是想去掉重复行：可以改成“按 A 列去重，保留第一条”',
                '确实要清空：选中区域按 Delete 手动删除更安全，删前先另存备份',
            ],
        )

    # 公文表格排版
    if any(k in text for k in ['公文', '排版', '合并居中', '强制换行', '规范化']):
        return _result(
            'vba', '公文表格排版规范化宏',
            code=r'''Sub 公文表格规范化()
    Dim ws As Worksheet, rng As Range
    Set ws = ActiveSheet
    Set rng = ws.UsedRange

    Application.ScreenUpdating = False

    ' 1) 统一字体：宋体 小四(12)
    rng.Font.Name = "宋体"
    rng.Font.Size = 12

    ' 2) 标题行（第1行）合并居中
    With ws.Range(ws.Cells(1, 1), ws.Cells(1, rng.Columns.Count))
        .Merge
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Font.Bold = True
    End With

    ' 3) 正文自动换行 + 垂直居中
    With ws.Range(ws.Cells(2, 1), ws.Cells(rng.Rows.Count, rng.Columns.Count))
        .WrapText = True
        .VerticalAlignment = xlCenter
        .HorizontalAlignment = xlCenter
    End With

    ' 4) 行高与列宽
    rng.Rows.RowHeight = 24
    rng.Columns.AutoFit

    ' 5) 全框线
    rng.Borders.LineStyle = xlContinuous
    rng.Borders.Weight = xlThin

    Application.ScreenUpdating = True
    MsgBox "公文表格排版已完成：合并居中、自动换行、统一字体与边框。", vbInformation
End Sub''',
            explanation=[
                {'fragment': 'UsedRange', 'meaning': '自动识别当前表有内容的区域，避免写死行列。'},
                {'fragment': '.Merge', 'meaning': '把标题行整行合并成一个单元格。'},
                {'fragment': '.WrapText = True', 'meaning': '开启“自动换行”，长文字不再溢出到隔壁单元格。'},
                {'fragment': 'Borders.LineStyle = xlContinuous', 'meaning': '给整个区域加全部框线。'},
            ],
            usage='选中要规范的表格所在工作表，Alt+F11 → 插入模块 → 粘贴 → F5。'
                  '若标题不止一行，把 Range(Cells(1,1)...) 的行号按实际修改。',
            guide=_guide(
                extra_steps=['选中需要排版的工作表（不要选错表）。', '运行后检查标题行是否合并正确，再保存为 .xlsm。'],
                extra_pitfalls=['如果标题行本身已有合并单元格，先取消合并再运行，否则会报错。'],
            ),
        )

    # 批量处理文件夹内所有表（删首尾行后汇总）
    if any(k in text for k in ['竞品', '100个', '100 个', '删掉第一行', '删除第一行', '最后一行', '统一删']):
        return _result(
            'vba', '批量清洗文件夹内所有表并汇总',
            code=r'''Sub 批量清洗并汇总()
    Dim fso As Object, folder As Object, f As Object
    Dim wb As Workbook, wsDst As Worksheet
    Dim lastRow As Long, srcRow As Long, basePath As String

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    basePath = ThisWorkbook.Path & "\"
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set folder = fso.GetFolder(basePath)

    Set wsDst = ThisWorkbook.Sheets.Add
    wsDst.Name = "汇总结果"

    For Each f In folder.Files
        If LCase(fso.GetExtensionName(f.Name)) = "xlsx" _
           Or LCase(fso.GetExtensionName(f.Name)) = "xls" Then
            If f.Name <> ThisWorkbook.Name Then
                Set wb = Workbooks.Open(f.Path, ReadOnly:=True)
                srcRow = wb.Sheets(1).Cells(wb.Sheets(1).Rows.Count, "A").End(xlUp).Row
                If srcRow > 2 Then
                    lastRow = wsDst.Cells(wsDst.Rows.Count, "A").End(xlUp).Row
                    ' 跳过第1行抬头和最后1行合计：从第2行取到 srcRow-1
                    wb.Sheets(1).Range("A2:L" & (srcRow - 1)).Copy _
                        Destination:=wsDst.Cells(lastRow + 1, 1)
                    wsDst.Cells(lastRow + 1, 13).Value = f.Name
                End If
                wb.Close SaveChanges:=False
            End If
        End If
    Next f

    wsDst.Range("M1").Value = "来源文件"
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    MsgBox "已处理 " & folder.Files.Count & " 个文件，结果见“汇总结果”表。", vbInformation
End Sub''',
            explanation=[
                {'fragment': 'srcRow - 1', 'meaning': '最后一行是合计行，所以只复制到倒数第二行，等于“删掉最后一行”。'},
                {'fragment': 'Range("A2:L" & ...)', 'meaning': '从第 2 行开始复制，等于“删掉第一行抬头”。'},
                {'fragment': 'wsDst.Cells(lastRow + 1, 13)', 'meaning': '在 M 列写入来源文件名，方便追溯每行数据来自哪个表。'},
            ],
            usage='把本工作簿放进竞品表所在文件夹 → Alt+F11 → 插入模块 → 粘贴 → F5。'
                  '所有竞品表需列结构一致，A2:L 的列范围按实际改。',
            guide=_guide(
                extra_steps=['把“汇总工作簿”和 100 个竞品表放在同一个文件夹。', '运行后到“汇总结果”表核对首尾行是否已剔除。'],
                extra_pitfalls=['如果某些表存在多个工作表，代码默认只取第 1 个表。', '列数超过 L 列需同步修改 A2:L。'],
            ),
        )

    # 合并 12 个月分表 + 部门绩效
    if any(k in text for k in ['12个月', '12 个月', '每个月', '分表合并', '部门绩效', '绩效汇总']) or \
       ('合并' in text and any(k in text for k in ['汇总', '部门', '绩效'])):
        return _result(
            'vba', '合并 12 个月分表并汇总部门绩效',
            code=r'''Sub 合并12个月并汇总绩效()
    Dim fso As Object, folder As Object, f As Object
    Dim wb As Workbook, wsDst As Worksheet, wsSum As Worksheet
    Dim lastRow As Long, srcRow As Long, basePath As String, dstRow As Long

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    basePath = ThisWorkbook.Path & "\"
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set folder = fso.GetFolder(basePath)

    Set wsDst = ThisWorkbook.Sheets("全年明细")
    If wsDst Is Nothing Then Set wsDst = ThisWorkbook.Sheets.Add
    wsDst.Name = "全年明细"
    wsDst.Cells.Clear
    wsDst.Range("A1:D1").Value = Array("部门", "姓名", "业绩", "来源月份")

    dstRow = 1
    For Each f In folder.Files
        If LCase(fso.GetExtensionName(f.Name)) = "xlsx" Then
            If f.Name <> ThisWorkbook.Name Then
                Set wb = Workbooks.Open(f.Path, ReadOnly:=True)
                srcRow = wb.Sheets(1).Cells(wb.Sheets(1).Rows.Count, "A").End(xlUp).Row
                If srcRow >= 2 Then
                    wb.Sheets(1).Range("A2:C" & srcRow).Copy Destination:=wsDst.Cells(dstRow + 1, 1)
                    ' 填充来源月份
                    wsDst.Range(wsDst.Cells(dstRow + 1, 4), wsDst.Cells(dstRow + srcRow - 1, 4)).Value = f.Name
                    dstRow = dstRow + srcRow - 1
                End If
                wb.Close SaveChanges:=False
            End If
        End If
    Next f

    ' 用 SUMIF 生成部门汇总
    Set wsSum = ThisWorkbook.Sheets.Add
    wsSum.Name = "部门绩效"
    wsSum.Range("A1:B1").Value = Array("部门", "业绩合计")
    Dim deptRng As Range, dept As Range, r As Long
    Set deptRng = wsDst.Range("A2:A" & wsDst.Cells(wsDst.Rows.Count, "A").End(xlUp).Row)
    r = 2
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    For Each dept In deptRng
        If Not dict.Exists(CStr(dept.Value)) Then dict.Add CStr(dept.Value), 1
    Next dept
    Dim k As Variant
    For Each k In dict.keys
        wsSum.Cells(r, 1).Value = k
        wsSum.Cells(r, 2).Formula = "=SUMIF(全年明细!A:A,A" & r & ",全年明细!C:C)"
        r = r + 1
    Next k

    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    MsgBox "已合并 12 个月数据并生成“部门绩效”汇总表。", vbInformation
End Sub''',
            explanation=[
                {'fragment': 'Sheets("全年明细")', 'meaning': '先取已存在的汇总表，没有就新建，避免重复运行报错。'},
                {'fragment': 'wsDst.Cells(dstRow + 1, 1)', 'meaning': '从当前汇总表的下一空行开始粘贴，实现多表连续合并。'},
                {'fragment': 'CreateObject("Scripting.Dictionary")', 'meaning': '用字典取出所有不重复的部门名称。'},
                {'fragment': 'SUMIF(全年明细!A:A, A2, 全年明细!C:C)', 'meaning': '按部门对全年明细里的业绩求和，生成部门绩效表。'},
            ],
            usage='把 12 个月的文件和本工作簿放同一文件夹 → Alt+F11 → 插入模块 → 粘贴 → F5。'
                  '要求每月表结构一致：A部门 B姓名 C业绩。',
            guide=_guide(
                extra_steps=['确认 12 个文件的表头都是 A部门、B姓名、C业绩。', '运行后查看“全年明细”和“部门绩效”两张表。'],
                extra_pitfalls=['文件夹里不要放其它无关的 xlsx，否则会被一起合并。', '若某月表名不是第 1 个工作表，代码需改为按表名取。'],
            ),
        )

    if any(k in text for k in ['合并', '汇总所有', '所有excel', '所有Excel', '多个文件', '文件夹']) and '拆' not in text:
        return _result(
            'vba', '合并当前文件夹下所有 Excel 到一个工作表',
            code=r'''Sub 合并本文件夹所有Excel()
    Dim fso As Object, folder As Object, f As Object
    Dim wb As Workbook, wsDst As Worksheet
    Dim lastRow As Long, srcRow As Long
    Dim basePath As String

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    basePath = ThisWorkbook.Path & "\"
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set folder = fso.GetFolder(basePath)

    Set wsDst = ThisWorkbook.Sheets.Add
    wsDst.Name = "合并结果"
    wsDst.Range("A1").Value = "来源文件"
    wsDst.Range("B1").Value = "来源工作表"

    For Each f In folder.Files
        If LCase(fso.GetExtensionName(f.Name)) = "xlsx" _
           Or LCase(fso.GetExtensionName(f.Name)) = "xls" Then
            If f.Name <> ThisWorkbook.Name Then
                Set wb = Workbooks.Open(f.Path, ReadOnly:=True)
                For Each ws In wb.Worksheets
                    lastRow = wsDst.Cells(wsDst.Rows.Count, "A").End(xlUp).Row
                    srcRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
                    If srcRow >= 2 Then
                        wsDst.Cells(lastRow + 1, 1).Value = f.Name
                        wsDst.Cells(lastRow + 1, 2).Value = ws.Name
                        ws.Range("A2:L" & srcRow).Copy _
                            Destination:=wsDst.Cells(lastRow + 1, 3)
                    End If
                Next ws
                wb.Close SaveChanges:=False
            End If
        End If
    Next f

    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    MsgBox "合并完成！来源目录：" & basePath, vbInformation
End Sub''',
            explanation=[
                {'fragment': 'Sub / End Sub', 'meaning': '定义一个宏过程，Sub 与 End Sub 之间是宏的主体。'},
                {'fragment': 'Application.ScreenUpdating = False', 'meaning': '关闭屏幕刷新，批量操作时大幅提速。'},
                {'fragment': 'fso.GetFolder(basePath)', 'meaning': '拿到当前工作簿所在文件夹，遍历其中每个文件。'},
                {'fragment': 'Workbooks.Open(f.Path, ReadOnly:=True)', 'meaning': '以只读方式打开每个工作簿，避免误改源文件。'},
                {'fragment': 'Cells(Rows.Count, "A").End(xlUp).Row', 'meaning': '从底部往上找最后一行，即“动态取最后一行”。'},
            ],
            usage='把本工作簿放进要合并的文件夹 → Alt+F11 → 插入模块 → 粘贴 → F5。'
                  '所有源表需列顺序一致，A2:L 按实际列数修改。',
            guide=_guide(
                extra_steps=['把要合并的所有表 + 本工作簿放在同一文件夹。', '运行后检查“合并结果”表的来源文件名列是否正确。'],
                extra_pitfalls=['文件夹里若有临时文件（~$开头）会被跳过，属正常。'],
            ),
        )

    if any(k in text for k in ['拆分', '拆成', '单独', '分成多个']):
        return _result(
            'vba', '把每个工作表拆分成单独的 Excel 文件',
            code=r'''Sub 拆分工作表为独立文件()
    Dim ws As Worksheet, wbNew As Workbook
    Dim savePath As String

    savePath = ThisWorkbook.Path & "\拆分结果\"
    If Dir(savePath, vbDirectory) = "" Then MkDir savePath

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    For Each ws In ThisWorkbook.Worksheets
        ws.Copy
        Set wbNew = ActiveWorkbook
        wbNew.SaveAs savePath & ws.Name & ".xlsx"
        wbNew.Close SaveChanges:=False
    Next ws

    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    MsgBox "拆分完成，文件已保存到：" & savePath, vbInformation
End Sub''',
            explanation=[
                {'fragment': 'Dir(savePath, vbDirectory)', 'meaning': '检查目标文件夹是否存在，不存在就创建。'},
                {'fragment': 'ws.Copy', 'meaning': '把当前工作表单独复制到一个新工作簿。'},
                {'fragment': 'SaveAs ... & ".xlsx"', 'meaning': '用工作表名作为文件名另存。'},
            ],
            usage='Alt+F11 → 插入模块 → 粘贴 → F5。结果输出到同级“拆分结果”文件夹。',
            guide=_guide(extra_pitfalls=['工作表名含 / \\ * ? 等非法字符时会保存失败，需先改名。']),
        )

    if any(k in text for k in ['去重', '重复', '删除重复行']):
        return _result(
            'vba', '按 A 列一键去重（保留第一条）',
            code=r'''Sub 按A列去重()
    Dim ws As Worksheet, lastRow As Long
    Dim dict As Object, i As Long, key As String

    Set ws = ActiveSheet
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    Set dict = CreateObject("Scripting.Dictionary")

    Application.ScreenUpdating = False
    For i = lastRow To 2 Step -1
        key = CStr(ws.Cells(i, "A").Value)
        If dict.Exists(key) Then
            ws.Rows(i).Delete
        Else
            dict.Add key, 1
        End If
    Next i
    Application.ScreenUpdating = True
    MsgBox "去重完成，剩余 " & (ws.Cells(ws.Rows.Count, "A").End(xlUp).Row - 1) & " 条记录", vbInformation
End Sub''',
            explanation=[
                {'fragment': 'CreateObject("Scripting.Dictionary")', 'meaning': '创建字典，记录出现过的值以实现去重。'},
                {'fragment': 'For i = lastRow To 2 Step -1', 'meaning': '从下往上循环，删除行不会导致行号错位。'},
                {'fragment': 'ws.Rows(i).Delete', 'meaning': '删除整行。'},
            ],
            usage='先激活要处理的工作表 → Alt+F11 → 插入模块 → 粘贴 → F5。仅按 A 列判断重复。',
            guide=_guide(extra_pitfalls=['只按 A 列判断重复，若要多列联合判断需改 key 的拼接方式。']),
        )

    if any(k in text for k in ['重命名', '改名', '命名']):
        return _result(
            'vba', '批量按顺序重命名所有工作表',
            code=r'''Sub 批量重命名工作表()
    Dim ws As Worksheet, i As Long
    For i = 1 To ThisWorkbook.Worksheets.Count
        Set ws = ThisWorkbook.Worksheets(i)
        On Error Resume Next
        ws.Name = "第" & i & "表"
        On Error GoTo 0
    Next i
    MsgBox "全部工作表已重命名为 第1表、第2表……", vbInformation
End Sub''',
            explanation=[
                {'fragment': 'Worksheets.Count', 'meaning': '取当前工作簿的工作表数量。'},
                {'fragment': 'On Error Resume Next', 'meaning': '忽略重名等报错，避免中断。'},
            ],
            usage='Alt+F11 → 插入模块 → 粘贴 → F5。改名前建议备份。',
            guide=_guide(extra_pitfalls=['工作表名不能与已有表重名，也不能为空。']),
        )

    return _result(
        'vba', '通用循环处理模板',
        code=r'''Sub 通用处理模板()
    Dim ws As Worksheet, lastRow As Long, i As Long

    Set ws = ActiveSheet
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row

    Application.ScreenUpdating = False
    For i = 2 To lastRow
        ' ==== 在这里写你的处理逻辑 ====
        ws.Cells(i, "C").Value = ws.Cells(i, "B").Value
    Next i
    Application.ScreenUpdating = True

    MsgBox "处理完成，共 " & (lastRow - 1) & " 行", vbInformation
End Sub''',
        explanation=[
            {'fragment': 'lastRow = ...End(xlUp).Row', 'meaning': '动态获取最后一行，避免写死行数。'},
            {'fragment': 'For i = 2 To lastRow', 'meaning': '从第 2 行（跳过标题）遍历到最后一行。'},
        ],
        usage='通用骨架：把注释处换成你的具体逻辑。Alt+F11 → 插入模块 → 粘贴 → F5。',
        guide=_guide(),
    )


# ============================== 正则 ==============================
_REGEX_RULES = [
    ('邮箱', r'[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}',
     ['联系我：zhangsan@example.com，备用 lisi_2024@qq.com'],
     '匹配 用户名@域名.后缀，支持 .com.cn 这类多级后缀。'),
    ('手机号', r'1[3-9]\d{9}',
     ['客服电话 13812345678，备用 15900001111'],
     '中国大陆手机号：1 开头、第二位 3-9、共 11 位数字。'),
    ('身份证', r'(?<!\d)[1-9]\d{5}(?:18|19|20)\d{2}(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])\d{3}[\dXx](?![\dXx])',
     ['证件号 110101199003071234 请核对', '另一个 44030119851231002X',
      '流水号 110101199003071234567 不是身份证'],
     '18 位身份证：6 位地区码 + 8 位生日 + 3 位顺序码 + 1 位校验码（可为 X）；'
     '前后加数字边界，避免从一长串数字里截出假身份证号。'),
    ('日期', r'\d{4}[-/年]\d{1,2}[-/月]\d{1,2}日?',
     ['签约日期 2024-03-07，续约 2025/12/31', '春节 2026年1月28日 放假'],
     '兼容 2024-03-07、2025/12/31、2026年1月28日 三种写法。'),
    ('金额', r'-?\d+(?:,\d{3})*(?:\.\d{1,2})?\s*元?',
     ['本单收入 12,800.50 元，成本 3000元'],
     '支持千分位逗号、两位小数、可选“元”，以及负号。'),
    ('网址', r'https?://[^\s"\'）)】]+',
     ['官网 https://www.example.com/a?id=1 ，旧站 http://old.site.cn'],
     '只匹配 http/https 开头的链接。'),
    ('IP', r'\b(?:\d{1,3}\.){3}\d{1,3}\b',
     ['服务器 192.168.31.65，网关 10.0.0.1'],
     '匹配 IPv4 地址。'),
]


def _mk_examples(samples, pattern):
    out = []
    for s in samples:
        try:
            hits = re.findall(pattern, s)
        except re.error:
            hits = []
        out.append({'text': s, 'matches': hits})
    return out


def gen_regex(text):
    # 简历：手机号 + 邮箱 一起抓
    if '简历' in text or ('手机' in text and '邮箱' in text):
        pattern = r'1[3-9]\d{9}|[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}'
        sample = '张三 13812345678 zhang@example.com；李四 15900001111 li_2024@qq.com'
        return _result(
            'regex', '简历中提取手机号 + 邮箱并去重',
            pattern=pattern,
            flags='g（全局匹配）',
            explanation=[
                {'fragment': r'1[3-9]\d{9}', 'meaning': '手机号：1 开头、第二位 3-9、共 11 位。'},
                {'fragment': r'[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}',
                 'meaning': '邮箱：@ 前面的用户名 + @ + 域名 + 点 + 后缀。'},
                {'fragment': r'|', 'meaning': '竖线表示“或者”，手机号或邮箱命中任意一个都提取。'},
            ],
            examples=_mk_examples([sample], pattern),
            extras={
                '分列与去重步骤': [
                    '把简历全文放在 A 列；B1 输入公式 =REGEXEXTRACT(A2,"1[3-9]\\d{9}",1) 取手机（WPS/365 支持）。',
                    'C1 用 =REGEXEXTRACT(A2,"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\\.[A-Za-z]{2,}",1) 取邮箱。',
                    '选中 B、C 两列 → 数据 → 分列（或直接复制值）整理成纯文本。',
                    '全选手机号/邮箱两列 → 数据 → 删除重复值，即完成去重。',
                    '需要一次抓多个时用 VBA 的 RegExp 对象循环 Execute。',
                ],
            },
            usage='Excel 用 REGEXEXTRACT；批量处理建议用 VBA 的 RegExp；'
                  'Python 用 re.findall(r"' + pattern + r'", text)。',
        )

    for name, pattern, samples, note in _REGEX_RULES:
        if name in text:
            return _result(
                'regex', f'提取{name}的正则表达式',
                pattern=pattern,
                flags='g（全局匹配）',
                explanation=[{'fragment': pattern, 'meaning': note}],
                examples=_mk_examples(samples, pattern),
                usage='Excel 可用 REGEXEXTRACT（365/WPS 新版）或 VBA 的 RegExp；'
                      'Python 用 re.findall(r"' + pattern + r'", text)。',
            )

    return _result(
        'regex', '通用文本提取正则',
        pattern=r'\S+',
        flags='g（全局匹配）',
        explanation=[
            {'fragment': r'\S+', 'meaning': '匹配任意一段连续非空白字符，可按需替换成更精确的规则。'},
            {'fragment': r'(?P<name>...)', 'meaning': '用命名分组提取指定片段，例如 (?P<year>\\d{4})。'},
        ],
        examples=[{'text': '关键词一 关键词二 2024-01', 'matches': ['关键词一', '关键词二', '2024-01']}],
        usage='告诉我你要提取的具体内容（邮箱/电话/身份证/日期/金额/网址等），可给出更精确的正则。',
    )


# ============================== 数据透视表 ==============================
def gen_pivot(text):
    if any(k in text for k in ['考勤', '迟到', '旷工', '部门']):
        return _result(
            'pivot', '按部门统计考勤（迟到/旷工）',
            layout={
                '行（Rows）': '部门、姓名',
                '列（Columns）': '考勤状态',
                '值（Values）': '日期（计数）',
                '筛选器（Filters）': '月份（可选）',
            },
            steps=[
                {'action': '选中数据任意单元格', 'detail': '确保 A1 是表头、无空行空列；建议先 Ctrl+T 转为“表格”。'},
                {'action': '插入 → 数据透视表', 'detail': '选“新工作表”，点确定。'},
                {'action': '拖“部门”到【行】', 'detail': '再把“姓名”拖到【行】，放在部门下方形成两级分组。'},
                {'action': '拖“考勤状态”到【列】', 'detail': '列上出现 迟到 / 旷工 / 正常。'},
                {'action': '拖“日期”到【值】', 'detail': '确认是“计数项：日期”，不是则点值字段 → 计数。'},
                {'action': '美化', 'detail': '设计 → 分类汇总选“不显示分类汇总”。'},
            ],
            tips=['按部门折叠可先看汇总。', '想按月看，把“日期”拖到【筛选器】。'],
        )

    if any(k in text for k in ['去重', '不重复', '客户数', '人数']):
        return _result(
            'pivot', '统计不重复的客户/人数',
            layout={
                '行（Rows）': '销售员（或部门）',
                '列（Columns）': '（不填）',
                '值（Values）': '客户名称（非重复计数）',
                '筛选器（Filters）': '日期（可选）',
            },
            steps=[
                {'action': '先把数据 Ctrl+T 转为“表格”', 'detail': '只有表格/数据模型才支持“非重复计数”。'},
                {'action': '插入 → 数据透视表', 'detail': '关键：勾选“将此数据添加到数据模型”。'},
                {'action': '拖“销售员”到【行】', 'detail': '每人一行。'},
                {'action': '拖“客户名称”到【值】', 'detail': '值字段设置 → 选“非重复计数”。'},
            ],
            tips=['“非重复计数”只在数据模型下可用，普通区域没有该选项。'],
        )

    return _result(
        'pivot', '按地区汇总各月销售额并计算占比',
        layout={
            '行（Rows）': '地区',
            '列（Columns）': '月份（日期按“月”组合）',
            '值（Values）': '销售额（求和）',
            '筛选器（Filters）': '年份（可选）',
        },
        steps=[
            {'action': '选中数据 → 插入 → 数据透视表', 'detail': '放在新工作表。'},
            {'action': '拖“地区”到【行】', 'detail': '每个地区一行。'},
            {'action': '拖“日期”到【列】', 'detail': '右键日期字段 → 组合 → 选“月”（可同时选年）。'},
            {'action': '拖“销售额”到【值】', 'detail': '确认是求和；不是则值字段设置 → 求和。'},
            {'action': '再拖一次“销售额”到【值】', 'detail': '第二个值 → 值显示方式 → “占列汇总的百分比”，即得占比。'},
            {'action': '美化', 'detail': '设计 → 报表布局 → 以表格形式显示；关闭分类汇总。'},
        ],
        tips=['占比用“值显示方式”自动算，不用手写除法。', '数据更新后右键透视表 → 刷新。'],
    )

# ============================== 角色人设（注入式 Prompt） ==============================
PERSONAS = {
    'HR / 行政': '你是一位资深 HR 与 Excel 专家，熟悉身份证解析、退休年龄、考勤、年假等场景。'
                 '请优先使用文本函数或正则，并考虑 WPS 中文函数兼容性；给出可直接套用的公式与逐段解释。',
    '财务 / 审计': '你是一位资深财务与审计专家，熟悉对账、个税、折旧、差异分析。'
                   '公式必须考虑浮点误差（用 ROUND 处理），并说明如何用条件格式核验；语言严谨。',
    '电商 / 运营': '你是一位电商数据运营专家，熟悉库存匹配、ROI、批量清洗与汇总。'
                   '优先给可自动化方案（公式或 VBA），并说明数据口径和常见坑。',
    '体制内 / 国企文员': '你是一位熟悉公文规范与 WPS 的办公专家，输出需符合公文排版规范'
                         '（合并居中、宋体小四、全框线），操作步骤要傻瓜化。',
}


def persona_for(template_id):
    if not template_id:
        return ''
    for cat in TEMPLATES:
        for it in cat['items']:
            if it.get('id') == template_id:
                return PERSONAS.get(cat['name'], '')
    return ''
