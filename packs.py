# -*- coding: utf-8 -*-
"""场景包：内容目录 + 商品信息。"""

PRODUCTS = [
    {
        'id': 'hr', 'name': 'HR 考勤 / 薪酬自动化包', 'price': 9.9,
        'desc': '20 个特定公式 + 5 个常用 VBA 宏 + 一份带假数据的测试表',
        'tags': ['身份证解析', '考勤统计', '年假 / 个税', '薪酬核算'],
        'demo': True,
    },
    {
        'id': 'ecom', 'name': '电商运营批量处理包', 'price': 19.9,
        'desc': '批量合并、批量改格式等 6 个 VBA 宏 + 10 个运营常用公式',
        'tags': ['批量合并', '批量改格式', '批量拆分', '去重汇总'],
        'demo': False,
    },
]


HR_FORMULAS = [
    ('身份证提取出生日期', '=TEXT(MID(B2,7,8),"0000-00-00")', '从第 7 位截取 8 位并转成日期。'),
    ('身份证提取性别', '=IF(MOD(MID(B2,17,1),2)=1,"男","女")', '第 17 位奇数为男、偶数为女。'),
    ('身份证计算年龄', '=DATEDIF(TEXT(MID(B2,7,8),"0000-00-00"),TODAY(),"Y")', '出生日期到今天的整年数。'),
    ('身份证提取生肖', '=MID("鼠牛虎兔龙蛇马羊猴鸡狗猪",MOD(MID(B2,7,4)-4,12)+1,1)', '按出生年份取生肖。'),
    ('退休年龄', '=IF(D2="男",60,IF(E2="干部",55,50))', '男 60；女干部 55、女工人 50（按最新政策调整）。'),
    ('工龄（年）', '=DATEDIF(C2,TODAY(),"Y")', '入职日期到今天的整年数。'),
    ('年假天数', '=IF(C2<1,0,IF(C2<10,5,IF(C2<20,10,15)))', '不满 1 年 0 天，1-10 年 5 天，10-20 年 10 天，20 年以上 15 天。'),
    ('迟到次数', '=COUNTIFS($A:$A,A2,$C:$C,"迟到")', '按姓名统计迟到次数。'),
    ('旷工次数', '=COUNTIFS($A:$A,A2,$C:$C,"旷工")', '按姓名统计旷工次数。'),
    ('考勤异常合计', '=COUNTIFS($A:$A,A2,$C:$C,"迟到")+COUNTIFS($A:$A,A2,$C:$C,"旷工")', '迟到 + 旷工。'),
    ('本月应出勤天数', '=NETWORKDAYS(DATE(2026,12,1),DATE(2026,12,31))', '排除周末的工作日天数（可加节假日参数）。'),
    ('缺勤扣款', '=ROUND(D2/21.75*E2,2)', '月薪 ÷ 21.75 × 缺勤天数。'),
    ('加班费', '=ROUND(D2/21.75/8*F2*1.5,2)', '时薪 × 加班小时 × 1.5 倍。'),
    ('个人所得税', '=ROUND(MAX((B2-5000)*{0.03,0.1,0.2,0.25,0.3,0.35,0.45}-{0,210,1410,2660,4410,7160,15160},0),2)', '5000 起征点 + 七级超额累进。'),
    ('实发工资', '=B2-C2-D2', '应发 - 社保 - 个税。'),
    ('社保个人部分', '=ROUND(B2*0.105,2)', '按 10.5% 估算，按当地比例改。'),
    ('部门平均工资', '=AVERAGEIF(C:C,"财务部",B:B)', '按部门求平均。'),
    ('工资排名', '=RANK(B2,$B$2:$B$100)', '在本部门/全表中排名。'),
    ('合同到期提醒', '=IF(DATEDIF(TODAY(),C2,"d")<=30,"即将到期","")', '30 天内到期提醒。'),
    ('试用期到期提醒', '=IF(TODAY()>=EDATE(D2,3),"可转正","")', '入职满 3 个月提示转正。'),
]

HR_VBA = [
    ('考勤表一键清洗', r'''Sub 考勤表清洗()
    Dim ws As Worksheet, i As Long, lastRow As Long
    Set ws = ActiveSheet
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    Application.ScreenUpdating = False
    For i = lastRow To 2 Step -1
        If Trim(ws.Cells(i, "A").Value) = "" Then ws.Rows(i).Delete
    Next i
    ws.Range("A1").CurrentRegion.Borders.LineStyle = xlContinuous
    Application.ScreenUpdating = True
    MsgBox "清洗完成，共保留 " & (ws.Cells(ws.Rows.Count, "A").End(xlUp).Row - 1) & " 行", vbInformation
End Sub'''),
    ('自动计算迟到分钟数', r'''Sub 计算迟到分钟()
    Dim ws As Worksheet, i As Long, lastRow As Long
    Dim stdTime As Date, actual As Date
    Set ws = ActiveSheet
    stdTime = TimeValue("09:00:00")
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    For i = 2 To lastRow
        If IsDate(ws.Cells(i, "B").Value) Then
            actual = ws.Cells(i, "B").Value
            If actual > stdTime Then
                ws.Cells(i, "C").Value = DateDiff("n", stdTime, actual)
            Else
                ws.Cells(i, "C").Value = 0
            End If
        End If
    Next i
    MsgBox "迟到分钟数已写入 C 列", vbInformation
End Sub'''),
    ('工资条按人拆分', r'''Sub 生成工资条()
    Dim ws As Worksheet, wsNew As Worksheet, i As Long, lastRow As Long
    Set ws = ActiveSheet
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    For i = 2 To lastRow
        Set wsNew = ThisWorkbook.Sheets.Add
        ws.Range("A1:H1").Copy Destination:=wsNew.Range("A1")
        ws.Range(ws.Cells(i, 1), ws.Cells(i, 8)).Copy Destination:=wsNew.Range("A2")
        wsNew.Name = "工资条_" & ws.Cells(i, "A").Value
    Next i
    MsgBox "已为 " & (lastRow - 1) & " 位员工生成工资条", vbInformation
End Sub'''),
    ('月度考勤汇总', r'''Sub 考勤汇总()
    Dim ws As Worksheet, d As Worksheet, lastRow As Long, r As Long
    Set ws = ActiveSheet
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    Set d = ThisWorkbook.Sheets.Add
    d.Name = "考勤汇总"
    d.Range("A1:C1").Value = Array("姓名", "迟到次数", "旷工次数")
    Dim dict As Object, name As String
    Set dict = CreateObject("Scripting.Dictionary")
    For r = 2 To lastRow
        name = CStr(ws.Cells(r, "A").Value)
        If Not dict.Exists(name) Then dict.Add name, dict.Count + 2
    Next r
    Dim k As Variant
    For Each k In dict.keys
        d.Cells(dict(k), 1).Value = k
        d.Cells(dict(k), 2).Formula = "=COUNTIFS('" & ws.Name & "'!A:A,A" & dict(k) & ",'" & ws.Name & "'!C:C,""迟到"")"
        d.Cells(dict(k), 3).Formula = "=COUNTIFS('" & ws.Name & "'!A:A,A" & dict(k) & ",'" & ws.Name & "'!C:C,""旷工"")"
    Next k
    MsgBox "汇总完成", vbInformation
End Sub'''),
    ('身份证批量提取生日/性别/年龄', r'''Sub 身份证批量提取()
    Dim ws As Worksheet, i As Long, lastRow As Long, id As String
    Set ws = ActiveSheet
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    For i = 2 To lastRow
        id = Trim(CStr(ws.Cells(i, "B").Value))
        If Len(id) = 18 Then
            ws.Cells(i, "C").Value = DateSerial(Mid(id, 7, 4), Mid(id, 11, 2), Mid(id, 13, 2))
            ws.Cells(i, "D").Value = IIf(CLng(Mid(id, 17, 1)) Mod 2 = 1, "男", "女")
            ws.Cells(i, "E").Value = DateDiff("yyyy", ws.Cells(i, "C").Value, Date)
        End If
    Next i
    MsgBox "生日/性别/年龄已写入 C/D/E 列", vbInformation
End Sub'''),
]

ECOM_FORMULAS = [
    ('ROI 投产比', '=(B2-A2)/A2', '（成交 - 成本）/ 成本。'),
    ('库存匹配', '=IFERROR(VLOOKUP(A2,库存表!A:B,2,FALSE),"未找到")', '跨表取库存数量。'),
    ('去重客户数', '=SUMPRODUCT((A2:A100<>"")/COUNTIF(A2:A100,A2:A100&""))', '统计不重复客户。'),
    ('销售额汇总', '=SUMIF(A:A,"华东",C:C)', '按地区汇总。'),
    ('客单价', '=IFERROR(B2/C2,0)', '销售额 / 订单数。'),
    ('转化率', '=IFERROR(D2/B2,0)', '成交数 / 访客数。'),
    ('同比增长', '=IFERROR((B2-A2)/A2,"")', '（本期 - 同期）/ 同期。'),
    ('销售额排名', '=RANK(C2,$C$2:$C$100)', '全表排名，重复值并列。'),
    ('动销率', '=IFERROR(B2/A2,0)', '有销量 SKU / 总 SKU。'),
    ('库销比', '=IFERROR(B2/C2,0)', '库存 / 销量，越小周转越快。'),
]

ECOM_VBA = [
    ('批量合并文件夹所有表', r'''Sub 合并所有工作簿()
    Dim fso As Object, folder As Object, f As Object
    Dim wb As Workbook, dst As Worksheet, lastRow As Long, srcRow As Long
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set folder = fso.GetFolder(ThisWorkbook.Path & "\")
    Set dst = ThisWorkbook.Sheets.Add
    dst.Name = "合并结果"
    dst.Range("A1").Value = "来源文件"
    For Each f In folder.Files
        If LCase(fso.GetExtensionName(f.Name)) = "xlsx" And f.Name <> ThisWorkbook.Name Then
            Set wb = Workbooks.Open(f.Path, ReadOnly:=True)
            srcRow = wb.Sheets(1).Cells(wb.Sheets(1).Rows.Count, "A").End(xlUp).Row
            If srcRow >= 2 Then
                lastRow = dst.Cells(dst.Rows.Count, "A").End(xlUp).Row
                dst.Cells(lastRow + 1, 1).Value = f.Name
                wb.Sheets(1).Range("A2:L" & srcRow).Copy Destination:=dst.Cells(lastRow + 1, 2)
            End If
            wb.Close False
        End If
    Next f
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    MsgBox "合并完成", vbInformation
End Sub'''),
    ('批量删首尾行并汇总', r'''Sub 清洗并汇总()
    Dim fso As Object, folder As Object, f As Object
    Dim wb As Workbook, dst As Worksheet, lastRow As Long, srcRow As Long
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set folder = fso.GetFolder(ThisWorkbook.Path & "\")
    Set dst = ThisWorkbook.Sheets.Add
    dst.Name = "汇总"
    For Each f In folder.Files
        If LCase(fso.GetExtensionName(f.Name)) = "xlsx" And f.Name <> ThisWorkbook.Name Then
            Set wb = Workbooks.Open(f.Path, ReadOnly:=True)
            srcRow = wb.Sheets(1).Cells(wb.Sheets(1).Rows.Count, "A").End(xlUp).Row
            If srcRow > 2 Then
                lastRow = dst.Cells(dst.Rows.Count, "A").End(xlUp).Row
                wb.Sheets(1).Range("A2:L" & (srcRow - 1)).Copy Destination:=dst.Cells(lastRow + 1, 1)
            End If
            wb.Close False
        End If
    Next f
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    MsgBox "已跳过每个表的首行和末行并汇总", vbInformation
End Sub'''),
    ('批量统一格式', r'''Sub 批量统一格式()
    Dim ws As Worksheet
    Application.ScreenUpdating = False
    For Each ws In ThisWorkbook.Worksheets
        With ws.UsedRange
            .Font.Name = "微软雅黑"
            .Font.Size = 10
            .Borders.LineStyle = xlContinuous
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
        End With
        ws.Rows(1).Font.Bold = True
        ws.Rows(1).Interior.Color = RGB(221, 235, 247)
        ws.Columns.AutoFit
        ws.Activate
        ActiveWindow.FreezePanes = False
        ws.Range("A2").Select
        ActiveWindow.FreezePanes = True
    Next ws
    Application.ScreenUpdating = True
    MsgBox "所有工作表格式已统一", vbInformation
End Sub'''),
    ('批量拆分工作表为独立文件', r'''Sub 拆分工作表()
    Dim ws As Worksheet, wbNew As Workbook
    Dim p As String
    p = ThisWorkbook.Path & "\拆分结果\"
    If Dir(p, vbDirectory) = "" Then MkDir p
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    For Each ws In ThisWorkbook.Worksheets
        ws.Copy
        Set wbNew = ActiveWorkbook
        wbNew.SaveAs p & ws.Name & ".xlsx"
        wbNew.Close False
    Next ws
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    MsgBox "拆分完成：" & p, vbInformation
End Sub'''),
    ('批量重命名工作表', r'''Sub 重命名工作表()
    Dim i As Long
    For i = 1 To ThisWorkbook.Worksheets.Count
        On Error Resume Next
        ThisWorkbook.Worksheets(i).Name = "第" & i & "表"
        On Error GoTo 0
    Next i
    MsgBox "已按顺序重命名", vbInformation
End Sub'''),
    ('按 A 列去重', r'''Sub 按A列去重()
    Dim ws As Worksheet, i As Long, lastRow As Long
    Dim dict As Object, k As String
    Set ws = ActiveSheet
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    Set dict = CreateObject("Scripting.Dictionary")
    For i = lastRow To 2 Step -1
        k = CStr(ws.Cells(i, "A").Value)
        If dict.Exists(k) Then
            ws.Rows(i).Delete
        Else
            dict.Add k, 1
        End If
    Next i
    MsgBox "去重完成，剩余 " & (ws.Cells(ws.Rows.Count, "A").End(xlUp).Row - 1) & " 行", vbInformation
End Sub'''),
]

PACKS = {
    'hr': {'formulas': HR_FORMULAS, 'vba': HR_VBA, 'demo': True},
    'ecom': {'formulas': ECOM_FORMULAS, 'vba': ECOM_VBA, 'demo': False},
}


def get_product(pid):
    for p in PRODUCTS:
        if p['id'] == pid:
            return p
    return None


def get_pack(pid):
    return PACKS.get(pid)
