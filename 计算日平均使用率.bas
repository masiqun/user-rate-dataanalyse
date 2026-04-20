Attribute VB_Name = "模块1"
Option Explicit

'=======================================================================
' 功能说明：计算每台车的平均使用率
'
' 【数据来源】
'  - 主数据表：Sheet0（包含约34万条车辆使用记录）
'  - 调休配置表：调休（定义工作日和休息日）
'
' 【输出结果】
'  - 新建工作表：日平均使用率
'  - 包含字段：车辆、使用率（百分比格式）
'
' 【计算逻辑】
'  - 分子：指定日期范围内各车辆的工作时长总和（H列）
'  - 分母：指定日期范围内各车辆实际有记录的工作日天数
'  - 公式：使用率 = 分子 / (分母 × 8小时/天)
'
' 【工作日判断优先级】
'  1. 调休表A列（工作日）：如包含该日期，直接计为工作日
'  2. 调休表B列（休息日）：如包含该日期，不计入
'  3. 常规判断：周一至周五（Weekday <= 5）计为工作日
'
' 【注意事项】
'  - 日期范围从调休表C2和D2单元格获取
'  - 处理数据量较大（约34万行），已启用性能优化
'  - 执行前请确保Sheet0和调休表存在
'=======================================================================
Sub CalculateUsageRate()

    '--------------------------------------------------------------
    ' 【变量声明区域】
    ' 按功能分组声明所有变量，便于阅读和维护
    '--------------------------------------------------------------

    ' === 工作表相关变量 ===
    Dim wsSource As Worksheet       ' 源数据工作表对象（Sheet0）
    Dim wsTarget As Worksheet       ' 结果输出工作表对象（日平均使用率）
    Dim wsHoliday As Worksheet      ' 调休配置表对象（包含工作日和休息日定义）

    ' === 字典对象变量（核心数据结构） ===
    Dim dictCarData As Object       ' 车辆工作时长字典：Key=内部车号，Value=工作时长总和
    Dim dictCarDays As Object       ' 车辆日期字典：Key=内部车号，Value=日期字符串（用|分隔）
    Dim dictWorkdays As Object      ' 调休工作日字典：Key=日期，Value=1（标识该日期为调休工作日）
    Dim dictHolidays As Object      ' 调休休息日字典：Key=日期，Value=1（标识该日期为调休休息日）

    ' === 循环与计数器变量 ===
    Dim lastRow As Long             ' 源数据表最后一行编号
    Dim i As Long                   ' 外层循环计数器（遍历源数据）
    Dim j As Integer                ' 中层循环计数器（遍历车辆/排序）
    Dim d As Integer                ' 内层循环计数器（遍历日期）
    Dim targetRow As Long           ' 结果输出表当前行号

    ' === 数据处理变量 ===
    Dim carId As String             ' 内部车号（D列）
    Dim useDate As Date             ' 使用日期（G列）
    Dim workHours As Double         ' 工作时长（H列，单位：小时）
    Dim startDate As Date           ' 计算起始日期（从调休表C2获取）
    Dim endDate As Date             ' 计算结束日期（从调休表D2获取）
    Dim usageRate As Double         ' 最终计算出的使用率（0~1之间的小数）
    Dim totalHours As Double        ' 某车辆的工作时长总和（分子）
    Dim workDays As Integer         ' 某车辆的实际工作日天数（分母）

    ' === 数组与临时变量 ===
    Dim carKeys As Variant          ' 车辆号数组（提取自字典Keys，用于排序）
    Dim temp As Variant             ' 冒泡排序时的临时交换变量
    Dim dayDict As Object           ' 临时字典（未使用，保留为占位）
    Dim datesStr As String          ' 拼接的日期字符串（格式：|2026-01-01|2026-01-02|...|）
    Dim dateParts As Variant        ' 分割后的日期数组（由Split函数生成）
    Dim uniqueDates As Object       ' 去重后的日期字典（用于统计唯一工作日天数）
    Dim holidayLastRow As Long      ' 调休表最后一行编号
    Dim currentDate As String       ' 当前处理的日期字符串（格式：yyyy-mm-dd）

    '--------------------------------------------------------------
    ' 【第一步：获取计算日期范围】
    ' 从调休表中读取起始和结束日期
    '--------------------------------------------------------------
    
    ' 从调休表C2单元格读取结束日期，并转换为Date类型
    endDate = CDate(ThisWorkbook.Sheets("调休").Cells(2, 4))
    ' 从调休表D2单元格读取开始日期，并转换为Date类型
    startDate = CDate(ThisWorkbook.Sheets("调休").Cells(2, 3))

    '--------------------------------------------------------------
    ' 【性能优化设置】
    ' 禁用Excel自动功能，大幅提升大数据处理速度
    '--------------------------------------------------------------
    Application.EnableEvents = False    ' 禁用事件触发：避免每次单元格操作触发Worksheet_Change等事件
    Application.ScreenUpdating = False ' 禁用屏幕刷新：避免每次写入单元格时更新屏幕显示
    Application.Calculation = xlCalculationManual ' 手动计算模式：避免每次修改单元格时重算整个工作簿的公式

    '--------------------------------------------------------------
    ' 【第二步：初始化字典对象并读取调休配置】
    ' 字典是VBA中最高效的查找和去重数据结构
    '--------------------------------------------------------------
    
    ' 创建所有需要的字典对象（使用Scripting.Dictionary）
    Set dictCarData = CreateObject("Scripting.Dictionary")
    Set dictCarDays = CreateObject("Scripting.Dictionary")
    Set dictWorkdays = CreateObject("Scripting.Dictionary")
    Set dictHolidays = CreateObject("Scripting.Dictionary")

    ' 读取调休表配置（使用错误处理防止表不存在时崩溃）
    On Error Resume Next
    Set wsHoliday = ThisWorkbook.Sheets("调休")
    
    ' 仅当调休表存在时才读取配置
    If Not wsHoliday Is Nothing Then
        ' === 读取A列：调休工作日 ===
        holidayLastRow = wsHoliday.Cells(wsHoliday.Rows.Count, 1).End(xlUp).Row
        For i = 2 To holidayLastRow
            If wsHoliday.Cells(i, 1).Value <> "" Then
                ' 统一日期格式为 yyyy-mm-dd，作为字典Key
                currentDate = Format(wsHoliday.Cells(i, 1).Value, "yyyy-mm-dd")
                dictWorkdays(currentDate) = 1
            End If
        Next i

        ' === 读取B列：调休休息日 ===
        holidayLastRow = wsHoliday.Cells(wsHoliday.Rows.Count, 2).End(xlUp).Row
        For i = 2 To holidayLastRow
            If wsHoliday.Cells(i, 2).Value <> "" Then
                currentDate = Format(wsHoliday.Cells(i, 2).Value, "yyyy-mm-dd")
                dictHolidays(currentDate) = 1
            End If
        Next i
    End If
    On Error GoTo 0  ' 恢复默认错误处理

    '--------------------------------------------------------------
    ' 【第三步：定位源数据】
    ' 关联Sheet0并确定数据范围
    '--------------------------------------------------------------
    Set wsSource = ThisWorkbook.Sheets("Sheet0")
    ' 获取A列最后一行（假设A列有连续数据），用于确定循环范围
    lastRow = wsSource.Cells(wsSource.Rows.Count, 1).End(xlUp).Row

    '--------------------------------------------------------------
    ' 【第四步：遍历源数据，筛选并累加】
    ' 核心数据处理循环：遍历34万行数据，按日期范围筛选并聚合
    '--------------------------------------------------------------
    For i = 2 To lastRow
        ' 提取内部车号（D列），去除首尾空格
        carId = Trim(CStr(wsSource.Cells(i, 4).Value))

        ' 跳过使用日期为空的行（G列）
        If wsSource.Cells(i, 7).Value <> "" Then
            ' 转换使用日期为Date类型
            useDate = CDate(wsSource.Cells(i, 7).Value)

            ' 仅处理指定日期范围内的记录
            If useDate >= startDate And useDate <= endDate Then
                ' 提取工作时长（H列），转换为Double类型
                workHours = CDbl(wsSource.Cells(i, 8).Value)

                ' === 累加工作时长到车辆字典 ===
                If dictCarData.Exists(carId) Then
                    ' 车号已存在，累加工作时长
                    dictCarData(carId) = dictCarData(carId) + workHours
                Else
                    ' 车号不存在，新增记录
                    dictCarData.Add carId, workHours
                End If

                ' === 记录使用日期到日期字典 ===
                If dictCarDays.Exists(carId) Then
                    ' 车号已存在，追加日期字符串（用|包裹，便于分割）
                    dictCarDays(carId) = dictCarDays(carId) & "|" & Format(useDate, "yyyy-mm-dd") & "|"
                Else
                    ' 车号不存在，新增日期字符串
                    dictCarDays.Add carId, "|" & Format(useDate, "yyyy-mm-dd") & "|"
                End If
            End If
        End If
    Next i

    '--------------------------------------------------------------
    ' 【第五步：计算每台车的实际工作日天数】
    ' 日期去重 + 工作日判断
    '--------------------------------------------------------------
    carKeys = dictCarDays.Keys  ' 从字典提取所有车辆号数组
    
    ' 遍历每辆车进行日期处理
    For j = 0 To UBound(carKeys)
        carId = carKeys(j)
        datesStr = dictCarDays(carId)  ' 获取该车的日期拼接字符串

        ' 按|分割字符串为日期数组
        dateParts = Split(datesStr, "|")

        ' 创建新字典用于日期去重
        Set uniqueDates = CreateObject("Scripting.Dictionary")

        ' 遍历日期数组（注意：Split产生的数组首尾是空字符串，所以从1到UBound-1）
        For d = 1 To UBound(dateParts) - 1
            If dateParts(d) <> "" Then
                currentDate = dateParts(d)

                ' === 工作日判断逻辑（按优先级） ===
                If dictWorkdays.Exists(currentDate) Then
                    ' 优先级1：属于调休表工作日，直接计入
                    uniqueDates(currentDate) = 1
                ElseIf Not dictHolidays.Exists(currentDate) Then
                    ' 优先级2：不属于调休表休息日，继续判断
                    ' 优先级3：常规判断：周一至周五（vbMonday参数让周一=1，周日=7）
                    If Weekday(CDate(currentDate), vbMonday) <= 5 Then
                        uniqueDates(currentDate) = 1
                    End If
                End If
            End If
        Next d

        ' 将去重后的工作日数量存回字典（替换原有的日期字符串）
        dictCarDays(carId) = uniqueDates.Count
    Next j

    '--------------------------------------------------------------
    ' 【第六步：准备输出工作表】
    ' 删除旧表并创建新表
    '--------------------------------------------------------------
    
    ' 删除已存在的结果表（使用错误处理防止表不存在时报错）
    On Error Resume Next
    Application.DisplayAlerts = False          ' 禁用删除确认对话框
    ThisWorkbook.Sheets("日平均使用率").Delete  ' 删除旧表
    Application.DisplayAlerts = True           ' 恢复对话框设置
    On Error GoTo 0

    ' 在所有工作表最后位置创建新表
    Set wsTarget = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
    wsTarget.Name = "日平均使用率"  ' 设置表名

    '--------------------------------------------------------------
    ' 【第七步：写入表头】
    ' 设置输出格式和标题
    '--------------------------------------------------------------
    wsTarget.Cells(1, 1).Value = "车辆"        ' A1单元格：车辆列标题
    wsTarget.Cells(1, 2).Value = "使用率"      ' B1单元格：使用率列标题
    wsTarget.Cells(1, 1).Font.Bold = True      ' A1字体加粗
    wsTarget.Cells(1, 2).Font.Bold = True      ' B1字体加粗

    '--------------------------------------------------------------
    ' 【第八步：车辆号排序（冒泡排序算法）】
    ' 按字母升序排列车辆号
    '
    ' 【算法思路】
    ' - 重复遍历待排序数组
    ' - 每次比较相邻两个元素，如顺序错误则交换
    ' - 每轮结束后，最大元素"冒泡"到数组末尾
    ' - 时间复杂度：O(n²)，适合小规模排序
    '--------------------------------------------------------------
    carKeys = dictCarData.Keys  ' 重新获取车辆号数组
    For j = 0 To UBound(carKeys)
        ' 内层循环：已排序的部分（末尾）不再比较
        For i = 0 To UBound(carKeys) - j - 1
            ' 比较相邻两个元素，如前>后则交换（升序）
            If carKeys(i) > carKeys(i + 1) Then
                temp = carKeys(i)
                carKeys(i) = carKeys(i + 1)
                carKeys(i + 1) = temp
            End If
        Next i
    Next j

    '--------------------------------------------------------------
    ' 【第九步：计算使用率并输出结果】
    ' 核心公式：使用率 = 工作时长总和 / (工作日天数 × 8小时)
    '--------------------------------------------------------------
    targetRow = 2  ' 从第2行开始写入（第1行是表头）

    ' 遍历排序后的车辆号数组
    For j = 0 To UBound(carKeys)
        carId = carKeys(j)

        ' 获取分子和分母
        totalHours = dictCarData(carId)  ' 分子：工作时长总和
        workDays = dictCarDays(carId)    ' 分母：工作日天数

        ' 计算使用率（防止除零错误）
        If workDays > 0 Then
            usageRate = totalHours / (workDays * 8)
        Else
            usageRate = 0  ' 无工作日记录时使用率为0
        End If

        ' === 写入结果到工作表 ===
        wsTarget.Cells(targetRow, 1).Value = carId  ' A列：车辆号
        wsTarget.Cells(targetRow, 2).Value = usageRate  ' B列：使用率（小数）
        wsTarget.Cells(targetRow, 2).NumberFormat = "0.00%"  ' 格式化为百分比，保留2位小数

        targetRow = targetRow + 1  ' 移动到下一行
    Next j

    '--------------------------------------------------------------
    ' 【第十步：格式优化】
    ' 美化输出表格
    '--------------------------------------------------------------
    wsTarget.Columns("A:A").AutoFit      ' A列自动调整宽度以适应内容
    wsTarget.Columns("B:B").ColumnWidth = 12  ' B列固定宽度为12

    '--------------------------------------------------------------
    ' 【完成提示】
    ' 显示执行结果摘要
    '--------------------------------------------------------------
    MsgBox "计算完成！" & Chr(10) & _
    "日期范围：" & Format(startDate, "yyyy-mm-dd") & " 至 " & Format(endDate, "yyyy-mm-dd") & Chr(10) & _
    "共计算 " & (targetRow - 2) & " 台车的使用率。", vbInformation, "计算完成提示"

    '--------------------------------------------------------------
    ' 【清理与恢复】
    ' 释放对象内存，恢复Excel设置
    '--------------------------------------------------------------
    
    ' 显式释放所有对象引用（虽然VBA有自动垃圾回收，但显式释放是良好习惯）
    Set dictCarData = Nothing
    Set dictCarDays = Nothing
    Set dayDict = Nothing
    Set dictWorkdays = Nothing
    Set dictHolidays = Nothing
    Set wsSource = Nothing
    Set wsTarget = Nothing
    Set wsHoliday = Nothing
    
    ' 恢复Excel应用程序设置
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    Application.Calculation = xlCalculationAutomatic

End Sub
