Attribute VB_Name = "模块1"
Option Explicit

'====================================
' 功能说明：计算每台车的平均使用率
' 数据来源：Sheet0中的车辆使用数据
' 输出结果：在"日平均使用率"Sheet中展示
' 日期范围：最近3个月
'====================================
Sub CalculateUsageRate()

    '--------------------------------------------------------------
    ' 变量声明
    '--------------------------------------------------------------
    Dim wsSource As Worksheet       ' 源数据工作表（Sheet0）
    Dim wsTarget As Worksheet       ' 目标工作表（日平均使用率）
    Dim wsHoliday As Worksheet      ' 调休工作表
    Dim dictCarData As Object       ' 字典：存储每台车的工作时长总和
    Dim dictCarDays As Object       ' 字典：存储每台车的有记录日期
    Dim dictWorkdays As Object      ' 字典：存储调休表中的工作日
    Dim dictHolidays As Object      ' 字典：存储调休表中的休息日
    Dim lastRow As Long             ' 源数据的最后一行
    Dim i As Long                   ' 循环计数器
    Dim carId As String             ' 内部车号
    Dim useDate As Date             ' 使用日期
    Dim workHours As Double         ' 工作时长
    Dim startDate As Date           ' 开始日期
    Dim endDate As Date             ' 结束日期
    Dim usageRate As Double         ' 使用率
    Dim carKeys As Variant          ' 车辆号数组（用于排序）
    Dim j As Integer                ' 排序循环计数器
    Dim temp As Variant             ' 排序时临时变量
    Dim targetRow As Long           ' 目标表当前行号
    Dim dayDict As Object           ' 临时字典：用于日期去重
    Dim datesStr As String          ' 日期字符串（拼接用）
    Dim dateParts As Variant        ' 日期字符串分割后的数组
    Dim uniqueDates As Object       ' 去重后的日期字典
    Dim d As Integer                ' 内层循环计数器
    Dim totalHours As Double        ' 工作时长总和
    Dim workDays As Integer         ' 使用天数
    Dim holidayLastRow As Long      ' 调休表最后一行
    Dim currentDate As String       ' 当前处理的日期字符串

    '--------------------------------------------------------------
    ' 第一步：设置日期范围（最近3个月）
    '--------------------------------------------------------------
    endDate = Date                              ' 结束日期设为今天
    startDate = DateAdd("m", -3, endDate)      ' 开始日期为3个月前

    Application.EnableEvents = False
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    '--------------------------------------------------------------
    ' 第二步：初始化字典对象
    ' dictCarData: 键=车号, 值=工作时长总和
    ' dictCarDays: 键=车号, 值=日期字符串（用|分隔）
    ' dictWorkdays: 键=日期, 值=1（调休表中的工作日）
    ' dictHolidays: 键=日期, 值=1（调休表中的休息日）
    '--------------------------------------------------------------
    Set dictCarData = CreateObject("Scripting.Dictionary")
    Set dictCarDays = CreateObject("Scripting.Dictionary")
    Set dictWorkdays = CreateObject("Scripting.Dictionary")
    Set dictHolidays = CreateObject("Scripting.Dictionary")
    
    ' 读取调休表（如果存在）
    On Error Resume Next
    Set wsHoliday = ThisWorkbook.Sheets("调休")
    If Not wsHoliday Is Nothing Then
        ' 读取A列（工作日）
        holidayLastRow = wsHoliday.Cells(wsHoliday.Rows.Count, 1).End(xlUp).Row
        For i = 2 To holidayLastRow
            If wsHoliday.Cells(i, 1).Value <> "" Then
                currentDate = Format(wsHoliday.Cells(i, 1).Value, "yyyy-mm-dd")
                dictWorkdays(currentDate) = 1
            End If
        Next i
        
        ' 读取B列（休息日）
        holidayLastRow = wsHoliday.Cells(wsHoliday.Rows.Count, 2).End(xlUp).Row
        For i = 2 To holidayLastRow
            If wsHoliday.Cells(i, 2).Value <> "" Then
                currentDate = Format(wsHoliday.Cells(i, 2).Value, "yyyy-mm-dd")
                dictHolidays(currentDate) = 1
            End If
        Next i
    End If
    On Error GoTo 0

    '--------------------------------------------------------------
    ' 第三步：读取源数据
    '--------------------------------------------------------------
    Set wsSource = ThisWorkbook.Sheets("Sheet0")  ' 指定源数据表
    ' 获取A列最后一行位置（数据量约34万行）
    lastRow = wsSource.Cells(wsSource.Rows.Count, 1).End(xlUp).Row

    '--------------------------------------------------------------
    ' 第四步：遍历数据，筛选日期范围内的记录
    '--------------------------------------------------------------
    For i = 2 To lastRow
        carId = Trim(CStr(wsSource.Cells(i, 4).Value))  ' D列：内部车号

        ' 判断G列（使用日期）是否为空
        If wsSource.Cells(i, 7).Value <> "" Then
            useDate = CDate(wsSource.Cells(i, 7).Value)  ' 转换日期格式

            ' 判断是否在指定的日期范围内
            If useDate >= startDate And useDate <= endDate Then
                workHours = CDbl(wsSource.Cells(i, 8).Value)  ' H列：工作时长（小时）

                ' 将工作时长累加到对应车辆的字典中
                If dictCarData.Exists(carId) Then
                    dictCarData(carId) = dictCarData(carId) + workHours
                Else
                    dictCarData.Add carId, workHours
                End If

                ' 将使用日期记录到字典中（用于后续去重统计天数）
                If dictCarDays.Exists(carId) Then
                    ' 已有记录，追加新日期
                    dictCarDays(carId) = dictCarDays(carId) & "|" & Format(useDate, "yyyy-mm-dd") & "|"
                Else
                    ' 新增记录
                    dictCarDays.Add carId, "|" & Format(useDate, "yyyy-mm-dd") & "|"
                End If
            End If
        End If
    Next i

    '--------------------------------------------------------------
    ' 第五步：计算每台车的实际使用天数（日期去重）
    '--------------------------------------------------------------
    carKeys = dictCarDays.Keys  ' 获取所有车号
    For j = 0 To UBound(carKeys)
        carId = carKeys(j)
        datesStr = dictCarDays(carId)  ' 获取该车的日期字符串

        ' 将日期字符串按|分割成数组
        dateParts = Split(datesStr, "|")

        ' 使用字典对日期进行去重
        Set uniqueDates = CreateObject("Scripting.Dictionary")
        For d = 1 To UBound(dateParts) - 1
            If dateParts(d) <> "" Then
                currentDate = dateParts(d)
                
                ' 判断是否为工作日的逻辑：
                ' 1. 优先检查调休表中的工作日（A列）
                ' 2. 如果不在工作日表中，检查是否在休息日表中（B列）
                ' 3. 如果都不在，根据是否是周一到周五判断
                If dictWorkdays.Exists(currentDate) Then
                    ' 属于调休表中的工作日
                    uniqueDates(currentDate) = 1
                ElseIf Not dictHolidays.Exists(currentDate) Then
                    ' 不属于调休表中的休息日，且不是调休的工作日
                    ' 按常规判断：周一到周五为工作日
                    If Weekday(CDate(currentDate), vbMonday) <= 5 Then
                        uniqueDates(currentDate) = 1
                    End If
                End If
                
            End If
        Next d

        ' 将去重后的日期数量存回字典
        dictCarDays(carId) = uniqueDates.Count
    Next j

    '--------------------------------------------------------------
    ' 第六步：创建输出Sheet
    '--------------------------------------------------------------
    ' 删除已存在的"日平均使用率"Sheet（如果存在）
    On Error Resume Next
    Application.DisplayAlerts = False          ' 禁用删除确认对话框
    ThisWorkbook.Sheets("日平均使用率").Delete  ' 删除旧Sheet
    Application.DisplayAlerts = True           ' 恢复对话框
    On Error Goto 0

        ' 在最后位置创建新Sheet
        Set wsTarget = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
        wsTarget.Name = "日平均使用率"              ' 设置Sheet名称

        '--------------------------------------------------------------
        ' 第七步：写入表头
        '--------------------------------------------------------------
        wsTarget.Cells(1, 1).Value = "车辆"        ' A1：车辆
        wsTarget.Cells(1, 2).Value = "使用率"      ' B1：使用率
        wsTarget.Cells(1, 1).Font.Bold = True      ' 表头加粗
        wsTarget.Cells(1, 2).Font.Bold = True

        '--------------------------------------------------------------
        ' 第八步：对车号进行升序排序（冒泡排序）
        '--------------------------------------------------------------
        carKeys = dictCarData.Keys
        For j = 0 To UBound(carKeys)
            For i = 0 To UBound(carKeys) - j - 1
                If carKeys(i) > carKeys(i + 1) Then
                    ' 交换位置
                    temp = carKeys(i)
                    carKeys(i) = carKeys(i + 1)
                    carKeys(i + 1) = temp
                End If
            Next i
        Next j

        '--------------------------------------------------------------
        ' 第九步：计算使用率并写入数据
        ' 使用率公式：工作时长总和 / (使用天数 * 8小时)
        '--------------------------------------------------------------
        targetRow = 2  ' 数据从第2行开始（第1行是表头）

        For j = 0 To UBound(carKeys)
            carId = carKeys(j)

            ' 获取该车的工作时长总和
            totalHours = dictCarData(carId)
            ' 获取该车的使用天数
            workDays = dictCarDays(carId)

            ' 计算使用率
            If workDays > 0 Then
                ' 使用率 = 分子 / 分母
                ' 分子：工作时长总和
                ' 分母：使用天数 × 8小时
                usageRate = totalHours / (workDays * 8)
            Else
                usageRate = 0  ' 无使用记录时使用率为0
            End If

            ' 写入车辆号
            wsTarget.Cells(targetRow, 1).Value = carId
            ' 写入使用率（百分比格式）
            wsTarget.Cells(targetRow, 2).Value = usageRate
            wsTarget.Cells(targetRow, 2).NumberFormat = "0.00%"

            targetRow = targetRow + 1  ' 下一行
        Next j

        '--------------------------------------------------------------
        ' 第十步：调整格式
        '--------------------------------------------------------------
        wsTarget.Columns("A:A").AutoFit      ' A列自动调整列宽
        wsTarget.Columns("B:B").ColumnWidth = 12  ' B列固定宽度

        '--------------------------------------------------------------
        ' 完成提示
        '--------------------------------------------------------------
        MsgBox "计算完成！" & Chr(10) & _
        "日期范围：" & Format(startDate, "yyyy-mm-dd") & " 至 " & Format(endDate, "yyyy-mm-dd") & Chr(10) & _
        "共计算 " & (targetRow - 2) & " 台车的使用率。", vbInformation, "提示"

        '--------------------------------------------------------------
        ' 释放内存
        '--------------------------------------------------------------
        Set dictCarData = Nothing
        Set dictCarDays = Nothing
        Set dayDict = Nothing
        Set dictWorkdays = Nothing
        Set dictHolidays = Nothing
        
        Application.ScreenUpdating = True
        Application.EnableEvents = True
        Application.Calculation = xlCalculationAutomatic

End Sub
