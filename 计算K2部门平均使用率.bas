Attribute VB_Name = "模块1"
Option Explicit

'=======================================================================
' 文件名称：计算K2部门平均使用率 2.bas
'
' 功能说明：
'   根据Sheet0中的车辆使用数据，计算各K2部门的平均使用率及车辆数量
'
' 【K2部门标记规则】（按优先级顺序）
'   规则1：默认规则
'     - 对于"EGR-1"、"EGR-2"等格式
'     - 提取"-"前的前三位字符
'     - 标记为"K2部门" + 前三位，例如"EGR-1" → "K2部门EGR"
'
'   规则2：EPF前缀规则（优先级高于规则1）
'     - 若数据前三位为"EPF"，则取前四位
'     - 例如"EPFA-2"和"EPFA-3" → "K2部门EPFA"
'     - 例如"EPFB-1" → "K2部门EPFB"
'
'   规则3：两位字符规则（优先级高于规则1）
'     - 若"-"前仅有两位字符，则直接使用这两位
'     - 例如"EX-1" → "K2部门EX"
'     - 例如"AB-3" → "K2部门AB"
'
' 【数据来源】
'   - 主数据表：Sheet0（包含约34万条车辆使用记录）
'   - 调休配置表：调休（定义工作日和休息日）
'
' 【输出结果】
'   - 新建工作表：K2部门平均使用率
'   - 包含字段：K2部门标识、平均使用率（百分比格式）、车辆数量（整数）
'
' 【计算逻辑】
'   1. 分子：指定日期范围内该K2部门所有车辆的工作时长总和
'   2. 分母：指定日期范围内该K2部门所有车辆的去重工作日天数之和
'   3. 公式：使用率 = 分子 / (分母 × 8小时/天)
'   4. 车辆数量：该K2部门在指定日期范围内使用的不同车辆数量
'
' 【车辆级别日期去重说明】
'   - 需区分不同车辆的使用记录
'   - 对每台车辆的使用日期独立进行去重处理
'   - 基于每辆车去重后的有效工作日数进行汇总
'
' 【工作日判断优先级】
'   1. 调休表A列（工作日）：如包含该日期，直接计为工作日
'   2. 调休表B列（休息日）：如包含该日期，不计入
'   3. 常规判断：周一至周五（Weekday <= 5）计为工作日
'
' 【使用说明】
'   1. 确保Sheet0和调休表存在
'   2. 在Excel中按Alt+F11打开VBA编辑器
'   3. 导入本.bas文件到VBA项目
'   4. 按Alt+F8，选择CalculateK2DepartmentUsageRate，运行
'
' 【注意事项】
'   - 日期范围从调休表C2（开始日期）和D2（结束日期）获取
'   - 处理数据量较大（约34万行），已启用性能优化
'   - 输出结果按K2部门标识字母升序排列
'=======================================================================
Sub CalculateK2DepartmentUsageRate()

    '=================================================================
    ' 过程名称：CalculateK2DepartmentUsageRate
    ' 功能描述：计算K2部门的平均使用率及车辆数量
    ' 返回值：无（直接在Excel工作表中输出结果）
    '
    ' 算法概述：
    '   1. 从调休表读取日期范围和工作日/休息日配置
    '   2. 遍历Sheet0数据，按"K2部门标识|车号"组合键聚合工作时长和日期
    '   3. 统计K2部门的车辆数量
    '   4. 对每辆车的日期独立去重，得到每辆车的有效工作日数
    '   5. 汇总各车辆工作日数到K2部门级别
    '   6. 计算K2部门使用率并输出到新工作表
    '=================================================================

    '--------------------------------------------------------------
    ' 【变量声明区域】
    ' 按功能分组声明所有变量，提高代码可读性
    '--------------------------------------------------------------

    ' === 工作表对象 ===
    Dim wsSource As Worksheet       ' 源数据工作表（Sheet0）
    Dim wsTarget As Worksheet       ' 结果输出工作表（K2部门平均使用率）
    Dim wsHoliday As Worksheet      ' 调休配置表（包含工作日和休息日定义）

    ' === 字典对象（核心数据结构） ===
    Dim dictDeptCarHours As Object    ' 存储"K2部门标识|车号"的工作时长总和
    Dim dictDeptCarDays As Object     ' 存储"K2部门标识|车号"的日期字符串（用|分隔）
    Dim dictDeptCarWorkDays As Object ' 存储"K2部门标识|车号"去重后的工作日天数
    Dim dictDeptTotalDays As Object   ' 存储K2部门的总工作日天数（汇总各车辆）
    Dim dictDeptCarCount As Object    ' 存储K2部门下不同车辆的数量
    Dim dictWorkdays As Object        ' 调休工作日字典：Key=日期，Value=1
    Dim dictHolidays As Object        ' 调休休息日字典：Key=日期，Value=1

    ' === 循环与计数变量 ===
    Dim lastRow As Long             ' 源数据表最后一行编号
    Dim i As Long                   ' 外层循环计数器（遍历源数据行）
    Dim j As Integer                ' 中层循环计数器（遍历K2部门/排序）
    Dim d As Integer                ' 内层循环计数器（遍历日期）
    Dim k As Integer                ' 内层循环计数器（遍历K2部门车辆）
    Dim targetRow As Long           ' 结果输出表当前行号

    ' === 数据处理变量 ===
    Dim deptName As String          ' 部门名称（C列）
    Dim carId As String             ' 内部车号（D列）
    Dim carDeptKey As String        ' 组合键：K2部门标识与车号用"|"连接
    Dim useDate As Date             ' 使用日期（G列）
    Dim workHours As Double         ' 工作时长（H列，单位：小时）
    Dim startDate As Date           ' 计算起始日期（从调休表C2获取）
    Dim endDate As Date             ' 计算结束日期（从调休表D2获取）
    Dim usageRate As Double         ' 最终计算出的使用率（0~1之间）
    Dim totalHours As Double        ' K2部门工作时长总和（分子）
    Dim workDays As Integer         ' K2部门汇总工作日天数（分母）
    Dim carCount As Integer         ' K2部门下车辆数量

    ' === 数组与临时变量 ===
    Dim deptKeys As Variant         ' K2部门标识数组（提取自字典Keys，用于排序）
    Dim carKeys As Variant          ' "K2部门标识|车号"组合键数组
    Dim temp As Variant             ' 冒泡排序时的临时交换变量
    Dim datesStr As String          ' 拼接的日期字符串（格式：|2026-01-01|2026-01-02|...|）
    Dim dateParts As Variant        ' 分割后的日期数组（由Split函数生成）
    Dim uniqueDates As Object       ' 去重后的日期字典（用于统计唯一工作日天数）
    Dim holidayLastRow As Long      ' 调休表最后一行编号
    Dim currentDate As String       ' 当前处理的日期字符串（格式：yyyy-mm-dd）

    '--------------------------------------------------------------
    ' 【第一步：获取计算日期范围】
    ' 从调休表中读取起始和结束日期
    '--------------------------------------------------------------

    ' 从调休表C2单元格读取开始日期
    startDate = CDate(ThisWorkbook.Sheets("调休").Cells(2, 3))
    ' 从调休表D2单元格读取结束日期
    endDate = CDate(ThisWorkbook.Sheets("调休").Cells(2, 4))

    '--------------------------------------------------------------
    ' 【第二步：性能优化设置】
    ' 禁用Excel自动功能，大幅提升大数据处理速度
    '--------------------------------------------------------------
    Application.EnableEvents = False            ' 禁用事件触发
    Application.ScreenUpdating = False          ' 禁用屏幕刷新
    Application.Calculation = xlCalculationManual ' 切换为手动计算模式

    '--------------------------------------------------------------
    ' 【第三步：初始化字典对象并读取调休配置】
    ' 字典是VBA中最高效的键值对数据结构，支持O(1)时间复杂度的查找
    '--------------------------------------------------------------

    ' 创建所有字典对象（使用Late Binding方式，无需引用Microsoft Scripting Runtime）
    Set dictDeptCarHours = CreateObject("Scripting.Dictionary")
    Set dictDeptCarDays = CreateObject("Scripting.Dictionary")
    Set dictDeptCarWorkDays = CreateObject("Scripting.Dictionary")
    Set dictDeptTotalDays = CreateObject("Scripting.Dictionary")
    Set dictDeptCarCount = CreateObject("Scripting.Dictionary")
    Set dictWorkdays = CreateObject("Scripting.Dictionary")
    Set dictHolidays = CreateObject("Scripting.Dictionary")

    '--------------------------------------------------------------
    ' 【第四步：读取调休表配置】
    ' 读取工作日和休息日定义，用于后续工作日判断
    '--------------------------------------------------------------
    On Error Resume Next  ' 错误处理：防止调休表不存在时崩溃
    Set wsHoliday = ThisWorkbook.Sheets("调休")

    If Not wsHoliday Is Nothing Then
        ' === 读取A列：调休工作日（优先级最高） ===
        holidayLastRow = wsHoliday.Cells(wsHoliday.Rows.Count, 1).End(xlUp).Row
        For i = 2 To holidayLastRow
            If wsHoliday.Cells(i, 1).Value <> "" Then
                ' 统一转换为yyyy-mm-dd格式，便于后续比较
                currentDate = Format(wsHoliday.Cells(i, 1).Value, "yyyy-mm-dd")
                dictWorkdays(currentDate) = 1
            End If
        Next i

        ' === 读取B列：调休休息日（优先级高于常规判断） ===
        holidayLastRow = wsHoliday.Cells(wsHoliday.Rows.Count, 2).End(xlUp).Row
        For i = 2 To holidayLastRow
            If wsHoliday.Cells(i, 2).Value <> "" Then
                currentDate = Format(wsHoliday.Cells(i, 2).Value, "yyyy-mm-dd")
                dictHolidays(currentDate) = 1
            End If
        Next i
    End If
    On Error Goto 0  ' 恢复默认错误处理

        '--------------------------------------------------------------
        ' 【第五步：定位源数据】
        ' 关联Sheet0并确定数据范围
        '--------------------------------------------------------------
        Set wsSource = ThisWorkbook.Sheets("Sheet0")
        ' 获取A列最后一行（End(xlUp)快速定位连续数据区域的最后一行）
        lastRow = wsSource.Cells(wsSource.Rows.Count, 1).End(xlUp).Row

        '--------------------------------------------------------------
        ' 【第六步：遍历源数据，按"K2部门标识|车号"维度聚合】
        ' 核心数据处理循环：遍历约34万行数据
        '
        ' 【K2部门标识提取规则】（按优先级顺序）
        '   规则1（默认）：取"-"前的前三位字符，标记为"K2部门XXX"
        '     例如："EGR-1" → "K2部门EGR"
        '
        '   规则2（EPF前缀）：若前三位为"EPF"，则取前四位，标记为"K2部门EPFX"
        '     例如："EPFA-2" → "K2部门EPFA"
        '     例如："EPFB-1" → "K2部门EPFB"
        '
        '   规则3（两位字符）：若"-"前仅有两字符，直接使用这两位，标记为"K2部门XX"
        '     例如："EX-1" → "K2部门EX"
        '     例如："AB-3" → "K2部门AB"
        '--------------------------------------------------------------
        For i = 2 To lastRow
            ' 提取部门名称（C列）和车号（D列）
            deptName = Trim(CStr(wsSource.Cells(i, 3).Value))
            carId = Trim(CStr(wsSource.Cells(i, 4).Value))

            ' === K2部门标识提取逻辑 ===
            Dim deptKey As String
            Dim hyphenPos As Integer
            Dim prefix As String

            hyphenPos = InStr(deptName, "-")

            If hyphenPos > 0 Then
                ' 找到"-"的位置，提取"-"前面的部分
                prefix = Left(deptName, hyphenPos - 1)

                ' 规则2（优先级1）：EPF前缀规则 - 前三位为"EPF"时取四位
                If Len(prefix) >= 3 And Left(prefix, 3) = "EPF" Then
                    deptKey = "K2部门" & Left(prefix, 4)
                    ' 规则3（优先级2）："-"前仅两位时直接使用
                Elseif Len(prefix) = 2 Then
                    deptKey = "K2部门" & prefix
                    ' 规则1（默认）：取前三位
                Elseif Len(prefix) >= 3 Then
                    deptKey = "K2部门" & Left(prefix, 3)
                Else
                    ' 异常情况：前缀少于两位，直接使用原值
                    deptKey = "K2部门" & prefix
                End If
            Else
                ' 没有"-"的异常数据，使用原值
                If Len(deptName) >= 3 Then
                    deptKey = "K2部门" & Left(deptName, 3)
                Else
                    deptKey = "K2部门" & deptName
                End If
            End If

            ' 组合键：使用"|"分隔，因为K2部门标识和车号本身不包含该字符
            carDeptKey = deptKey & "|" & carId

            ' 仅处理有使用日期的记录（G列非空）
            If wsSource.Cells(i, 7).Value <> "" Then
                useDate = CDate(wsSource.Cells(i, 7).Value)

                ' 仅处理指定日期范围内的记录
                If useDate >= startDate And useDate <= endDate Then
                    workHours = CDbl(wsSource.Cells(i, 8).Value)

                    ' === 累加工作时长到"K2部门标识|车号"字典 ===
                    If dictDeptCarHours.Exists(carDeptKey) Then
                        dictDeptCarHours(carDeptKey) = dictDeptCarHours(carDeptKey) + workHours
                    Else
                        dictDeptCarHours.Add carDeptKey, workHours
                    End If

                    ' === 记录使用日期到字典（用于后续车辆级别去重） ===
                    If dictDeptCarDays.Exists(carDeptKey) Then
                        ' 已有记录，追加新日期（用"|"包裹便于分割）
                        dictDeptCarDays(carDeptKey) = dictDeptCarDays(carDeptKey) & "|" & Format(useDate, "yyyy-mm-dd") & "|"
                    Else
                        ' 新增记录
                        dictDeptCarDays.Add carDeptKey, "|" & Format(useDate, "yyyy-mm-dd") & "|"

                        ' === 统计车辆数量（使用K2部门标识） ===
                        ' 每当遇到新的"K2部门标识|车号"组合时，说明该K2部门新增了一辆车
                        If dictDeptCarCount.Exists(deptKey) Then
                            dictDeptCarCount(deptKey) = dictDeptCarCount(deptKey) + 1
                        Else
                            dictDeptCarCount.Add deptKey, 1
                        End If
                    End If
                End If
            End If
        Next i

        '--------------------------------------------------------------
        ' 【第七步：车辆级别日期去重 → 汇总到K2部门级别】
        ' 【核心算法】先按车辆独立去重，再汇总到K2部门级别
        '
        ' 算法步骤：
        '   1. 遍历每个"K2部门标识|车号"组合
        '   2. 对每辆车的日期字符串按"|"分割
        '   3. 使用字典对日期进行去重（同时判断是否为工作日）
        '   4. 将该车辆的有效工作日数存入dictDeptCarWorkDays
        '   5. 累加到dictDeptTotalDays（K2部门级别）
        '--------------------------------------------------------------
        carKeys = dictDeptCarDays.Keys  ' 获取所有"K2部门标识|车号"组合键

        ' 遍历每个"K2部门标识|车号"组合
        For k = 0 To UBound(carKeys)
            carDeptKey = carKeys(k)
            datesStr = dictDeptCarDays(carDeptKey)  ' 获取该车辆的日期字符串

            ' 按"|"分割字符串为数组
            ' 注意：Split结果的首尾元素是空字符串，所以遍历从1到UBound-1
            dateParts = Split(datesStr, "|")

            ' 创建临时字典用于日期去重
            Set uniqueDates = CreateObject("Scripting.Dictionary")

            ' 遍历分割后的日期数组
            For d = 1 To UBound(dateParts) - 1
                If dateParts(d) <> "" Then
                    currentDate = dateParts(d)

                    ' === 工作日判断逻辑（按优先级） ===
                    If dictWorkdays.Exists(currentDate) Then
                        ' 优先级1：该日期在调休表工作日中，直接计入
                        uniqueDates(currentDate) = 1
                    Elseif Not dictHolidays.Exists(currentDate) Then
                        ' 优先级2：该日期不在调休表休息日中
                        ' 优先级3：按常规判断（周一至周五为工作日）
                        If Weekday(CDate(currentDate), vbMonday) <= 5 Then
                            uniqueDates(currentDate) = 1
                        End If
                    End If
                End If
            Next d

            ' 将该车辆去重后的工作日天数存入字典
            dictDeptCarWorkDays(carDeptKey) = uniqueDates.Count

            ' 从组合键中提取K2部门标识（取"|"左侧部分）
            deptName = Left(carDeptKey, InStr(carDeptKey, "|") - 1)

            ' 汇总到K2部门级别的工作日天数
            If dictDeptTotalDays.Exists(deptName) Then
                dictDeptTotalDays(deptName) = dictDeptTotalDays(deptName) + uniqueDates.Count
            Else
                dictDeptTotalDays.Add deptName, uniqueDates.Count
            End If
        Next k

        '--------------------------------------------------------------
        ' 【第八步：创建输出工作表】
        ' 删除旧表（如存在）并创建新的结果表
        '--------------------------------------------------------------

        ' 错误处理：防止表不存在时报错
        On Error Resume Next
        Application.DisplayAlerts = False          ' 禁用删除确认对话框
        ThisWorkbook.Sheets("K2部门平均使用率").Delete  ' 删除旧表
        Application.DisplayAlerts = True           ' 恢复对话框
        On Error Goto 0

            ' 在所有工作表之后创建新表
            Set wsTarget = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
            wsTarget.Name = "K2部门平均使用率"  ' 设置表名

            '--------------------------------------------------------------
            ' 【第九步：写入表头】
            ' 设置输出格式和标题行样式
            '--------------------------------------------------------------
            With wsTarget
                .Cells(1, 1).Value = "K2部门"       ' A1：K2部门列标题
                .Cells(1, 2).Value = "使用率"     ' B1：使用率列标题
                .Cells(1, 3).Value = "车辆数量"   ' C1：车辆数量列标题
                .Cells(1, 1).Font.Bold = True     ' 表头字体加粗
                .Cells(1, 2).Font.Bold = True
                .Cells(1, 3).Font.Bold = True
            End With

            '--------------------------------------------------------------
            ' 【第十步：K2部门标识排序（冒泡排序）】
            ' 按字母升序排列，确保输出结果整齐有序
            '
            ' 【冒泡排序算法说明】
            ' - 外层循环控制遍历轮数（n个元素需要n-1轮）
            ' - 内层循环比较相邻元素，顺序错误则交换
            ' - 每轮结束后，最大元素"冒泡"到数组末尾
            ' - 时间复杂度：O(n²)，适合小规模数据（K2部门数量通常较少）
            '--------------------------------------------------------------
            deptKeys = dictDeptTotalDays.Keys  ' 重新获取K2部门标识数组
            For j = 0 To UBound(deptKeys)
                ' 内层循环：已排序部分（末尾j个元素）不需要再比较
                For i = 0 To UBound(deptKeys) - j - 1
                    If deptKeys(i) > deptKeys(i + 1) Then
                        ' 交换位置（升序排列）
                        temp = deptKeys(i)
                        deptKeys(i) = deptKeys(i + 1)
                        deptKeys(i + 1) = temp
                    End If
                Next i
            Next j

            '--------------------------------------------------------------
            ' 【第十一步：计算使用率并输出结果（含车辆数量）】
            ' 核心公式：使用率 = 工作时长总和 / (工作日天数 × 8小时)
            '
            ' 【注意事项】
            ' - 分子需遍历所有"K2部门标识|车号"组合键，筛选出属于当前K2部门的
            ' - 分母直接使用dictDeptTotalDays中已汇总的值
            ' - 使用率格式化为百分比，保留2位小数
            ' - 车辆数量从dictDeptCarCount获取
            '--------------------------------------------------------------
            targetRow = 2  ' 数据从第2行开始（第1行是表头）

            For j = 0 To UBound(deptKeys)
                deptName = deptKeys(j)

                ' === 计算分子：遍历该K2部门下所有车辆的工作时长总和 ===
                totalHours = 0
                carKeys = dictDeptCarHours.Keys
                For k = 0 To UBound(carKeys)
                    carDeptKey = carKeys(k)
                    ' 检查该车辆是否属于当前K2部门
                    If Left(carDeptKey, InStr(carDeptKey, "|") - 1) = deptName Then
                        totalHours = totalHours + dictDeptCarHours(carDeptKey)
                    End If
                Next k

                ' === 获取分母：K2部门汇总工作日天数 ===
                workDays = dictDeptTotalDays(deptName)

                ' === 获取车辆数量 ===
                If dictDeptCarCount.Exists(deptName) Then
                    carCount = dictDeptCarCount(deptName)
                Else
                    carCount = 0
                End If

                ' === 计算使用率（防止除零错误） ===
                If workDays > 0 Then
                    usageRate = totalHours / (workDays * 8)
                Else
                    usageRate = 0  ' 无工作日记录时使用率为0
                End If

                ' === 写入结果到工作表 ===
                wsTarget.Cells(targetRow, 1).Value = deptName              ' A列：K2部门标识
                wsTarget.Cells(targetRow, 2).Value = usageRate             ' B列：使用率（小数值）
                wsTarget.Cells(targetRow, 2).NumberFormat = "0.00%"       ' 格式化为百分比
                wsTarget.Cells(targetRow, 3).Value = carCount             ' C列：车辆数量（整数）
                wsTarget.Cells(targetRow, 3).NumberFormat = "0"            ' 格式化为整数

                targetRow = targetRow + 1  ' 移动到下一行
            Next j

            '--------------------------------------------------------------
            ' 【第十二步：格式优化】
            ' 美化输出表格的列宽和样式
            '--------------------------------------------------------------
            wsTarget.Columns("A:A").AutoFit      ' A列自动调整宽度
            wsTarget.Columns("B:B").ColumnWidth = 12  ' B列固定宽度
            wsTarget.Columns("C:C").ColumnWidth = 10  ' C列固定宽度

            '--------------------------------------------------------------
            ' 【第十三步：显示完成提示】
            ' 提供执行结果摘要信息
            '--------------------------------------------------------------
            MsgBox "计算完成！" & Chr(10) & _
            "日期范围：" & Format(startDate, "yyyy-mm-dd") & " 至 " & Format(endDate, "yyyy-mm-dd") & Chr(10) & _
            "共计算 " & (targetRow - 2) & " 个K2部门的使用率及车辆数量。" & Chr(10) & _
            "说明：已按车辆分别去重后汇总", vbInformation, "K2部门平均使用率计算"

            '--------------------------------------------------------------
            ' 【第十四步：清理与资源释放】
            ' 释放对象内存，恢复Excel应用程序设置
            '
            ' 【最佳实践】
            ' - 虽然VBA有自动垃圾回收，但显式释放是良好习惯
            ' - 恢复设置很重要，确保用户后续操作正常
            '--------------------------------------------------------------

            ' 释放字典对象
            Set dictDeptCarHours = Nothing
            Set dictDeptCarDays = Nothing
            Set dictDeptCarWorkDays = Nothing
            Set dictDeptTotalDays = Nothing
            Set dictDeptCarCount = Nothing
            Set dictWorkdays = Nothing
            Set dictHolidays = Nothing
            Set uniqueDates = Nothing

            ' 释放工作表对象
            Set wsSource = Nothing
            Set wsTarget = Nothing
            Set wsHoliday = Nothing

            ' 恢复Excel应用程序设置
            Application.ScreenUpdating = True
            Application.EnableEvents = True
            Application.Calculation = xlCalculationAutomatic

End Sub
