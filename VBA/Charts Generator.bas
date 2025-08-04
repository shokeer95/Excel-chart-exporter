Attribute VB_Name = "Module1"
Sub RunNetworkAlertCharts()

    Dim wsControl As Worksheet
    Dim wsData As Worksheet
    Dim wbData As Workbook
    Dim rawFile As String
    Dim lastRow As Long
    Dim importSheetName As String
    Dim tempWb As Workbook
    Dim dataRange As Range
    
    ' Step 1: Create control sheet or clean if it exists
    On Error Resume Next
    Application.DisplayAlerts = False
    Worksheets("Control").Delete
    Application.DisplayAlerts = True
    On Error GoTo 0

    Set wsControl = ThisWorkbook.Sheets.Add
    wsControl.Name = "Control"
    wsControl.Range("A1").Value = "Click the button below to generate charts"
    
    ' Add Run button
    Dim btn As Button
    Set btn = wsControl.Buttons.Add(Left:=100, Top:=40, Width:=100, Height:=30)
    With btn
        .Caption = "Run"
        .OnAction = "ImportAndGenerateCharts"
    End With
End Sub

Sub ImportAndGenerateCharts()

    Dim fd As FileDialog
    Dim selectedFile As String
    Dim dataWb As Workbook
    Dim importWs As Worksheet
    Dim mainWs As Worksheet
    Dim lastRow As Long
    Dim dataRange As Range
    Dim alertDateCol As String, deptCol As String, severityCol As String
    Dim tempDataWs As Worksheet
    
    ' Step 1: Prompt to select raw file
    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    fd.Title = "Select the Raw Alert Tracker File"
    fd.Filters.Clear
    fd.Filters.Add "Excel Files", "*.xls; *.xlsx; *.xlsm"
    
    If fd.Show <> -1 Then
        MsgBox "No file selected. Process cancelled.", vbExclamation
        Exit Sub
    End If
    
    selectedFile = fd.SelectedItems(1)
    Set dataWb = Workbooks.Open(selectedFile)
    Set importWs = dataWb.Sheets(1)
    
    ' Step 2: Copy raw data to a temp sheet in this workbook
    On Error Resume Next
    Application.DisplayAlerts = False
    ThisWorkbook.Sheets("RawData").Delete
    Application.DisplayAlerts = True
    On Error GoTo 0
    
    Set tempDataWs = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
    tempDataWs.Name = "RawData"
    
    Dim sourceRange As Range
    Set sourceRange = importWs.UsedRange
    
    Dim i As Long, j As Long
    For i = 1 To sourceRange.Rows.Count
        For j = 1 To sourceRange.Columns.Count
            With tempDataWs.Cells(i, j)
                .Value = sourceRange.Cells(i, j).Value
                .NumberFormat = sourceRange.Cells(i, j).NumberFormat ' Copy formatting too
            End With
        Next j
    Next i

    
    dataWb.Close False
    
    ' Step 3: Identify columns
    Dim headerRow As Range
    Set headerRow = tempDataWs.Rows(1)
    
    For i = 1 To headerRow.Columns.Count
        If Trim(UCase(headerRow.Cells(1, i).Value)) = "ALARM DATE & TIME" Then alertDateCol = Split(Cells(1, i).Address, "$")(1)
        If Trim(UCase(headerRow.Cells(1, i).Value)) = "DEPARTMENT" Then deptCol = Split(Cells(1, i).Address, "$")(1)
        If Trim(UCase(headerRow.Cells(1, i).Value)) = "ALERT SEVERITY" Then severityCol = Split(Cells(1, i).Address, "$")(1)
    Next i
    
    If alertDateCol = "" Or deptCol = "" Or severityCol = "" Then
        MsgBox "Required columns not found (Alarm Date & Time, Department, Alert Severity).", vbCritical
        Exit Sub
    End If
    
    ' Now we will call a function to start processing and chart generation for Last 30 days charts
    Call GenerateLast30DaysCharts(alertDateCol, deptCol, severityCol)
    
    ' Then we will call a function to start processing and chart generation for Current Month charts
    Call GenerateCurrentMonthCharts(alertDateCol, deptCol, severityCol)
    
     ' Then we will call a function to start processing and chart generation for YTD charts
    Call GenerateYTDCharts(alertDateCol, deptCol, severityCol)
    
    'Export all charts to a PDF file
    Call ExportAllChartsToPDF

    
End Sub

Sub GenerateLast30DaysCharts(alertDateCol As String, deptCol As String, severityCol As String)

    Dim i As Long
    Dim dt As Date
    Dim dept As String
    Dim alertDate As String
    
    Dim wsRaw As Worksheet
    Set wsRaw = ThisWorkbook.Sheets("RawData")

    Dim maxDate As Date
    maxDate = DateSerial(1900, 1, 1) ' very old date for initialization

    Dim tempDate As Date
    For i = 2 To wsRaw.Cells(wsRaw.Rows.Count, alertDateCol).End(xlUp).Row
        If IsDate(wsRaw.Cells(i, alertDateCol).Value) Then
            tempDate = Int(CDate(wsRaw.Cells(i, alertDateCol).Value))
            If tempDate > maxDate Then maxDate = tempDate
        End If
    Next i

    
    Dim wsChart As Worksheet
    On Error Resume Next
    Application.DisplayAlerts = False
    ThisWorkbook.Sheets("Charts_Daily").Delete
    Application.DisplayAlerts = True
    On Error GoTo 0
    Set wsChart = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
    wsChart.Name = "Charts_Daily"
    
    Dim lastRow As Long
    lastRow = wsRaw.Cells(wsRaw.Rows.Count, 1).End(xlUp).Row
    
    ' Create dictionaries
    Dim dictDaily As Object, dictDept As Object
    Set dictDaily = CreateObject("Scripting.Dictionary")
    Set dictDept = CreateObject("Scripting.Dictionary")
    
    
    ' Step 1: Loop through rows and count alerts by date and department
    For i = 2 To lastRow
        alertDate = wsRaw.Range(alertDateCol & i).Value
        If IsDate(alertDate) Then
            dt = Int(CDate(alertDate)) ' Truncate time part
                        If dt >= maxDate - 29 And dt <= maxDate Then
                dept = CleanString(wsRaw.Range(deptCol & i).Value)
                
                ' Daily total
                If Not dictDaily.exists(dt) Then
                    dictDaily(dt) = 1
                Else
                    dictDaily(dt) = dictDaily(dt) + 1
                End If
                
                ' Daily per department
                If Not dictDept.exists(dt) Then
                    Set dictDept(dt) = CreateObject("Scripting.Dictionary")
                End If
                If dictDept(dt).exists(dept) Then
                    dictDept(dt)(dept) = dictDept(dt)(dept) + 1
                Else
                    dictDept(dt)(dept) = 1
                End If
            End If
        End If
    Next i
    
    ' If no data found, exit
    If dictDaily.Count = 0 Then
        MsgBox "No alerts found in the last 30 days.", vbExclamation
        Exit Sub
    End If

    ' Step 2: Output Daily Total to sheet
    Dim r As Long
    r = 1
    wsChart.Cells(r, 1).Value = "Date"
    wsChart.Cells(r, 2).Value = "Alert Count"
    r = r + 1
    
    Dim sortedKeys() As Variant
    sortedKeys = SortDictionaryKeys(dictDaily)
    
    Dim k
    For Each k In sortedKeys
        wsChart.Cells(r, 1).Value = k
        wsChart.Cells(r, 1).NumberFormat = "dd-mmm"
        wsChart.Cells(r, 2).Value = dictDaily(k)
        r = r + 1
    Next k
    
    ' Step 3: Create Chart 1: Daily Alerts Trend
    Dim cht As ChartObject
    Set cht = wsChart.ChartObjects.Add(Left:=50, Top:=20, Width:=610, Height:=413)
    With cht.Chart
        .ChartType = xlColumnClustered
        .SetSourceData Source:=wsChart.Range("A1:B" & r - 1)
        .HasTitle = True
        .ChartTitle.Text = "DAILY ALERTS TREND"
        .Axes(xlCategory).TickLabels.Orientation = 45
        
        ' Remove Vertical axis (category axis)
        .Axes(xlValue).HasTitle = False
        .Axes(xlValue).HasMajorGridlines = False
        .Axes(xlValue).TickLabels.Delete
        
        ' Remove horizontal gridlines (guidelines)
        .Axes(xlCategory).MajorGridlines.Delete
        
        ' Remove legend
        .HasLegend = False
        
        ' Format series (columns) blue with white data labels centered
        With .SeriesCollection(1)
            .Format.Fill.ForeColor.RGB = RGB(47, 85, 151) ' blue color
            .HasDataLabels = True
            With .DataLabels
                .ShowValue = True
                .Position = xlLabelPositionCenter
                .Font.Color = RGB(255, 255, 255) ' white
            End With
        
        ' AutoFit all used columns in the chart sheet
        wsChart.Columns.AutoFit

        
        End With
        
        ' Chart title font color - normal gray
        .ChartTitle.Format.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(75, 75, 75) ' medium gray
        
        ' Chart outline (border) - light gray
        .ChartArea.Format.Line.Visible = msoTrue
        .ChartArea.Format.Line.ForeColor.RGB = RGB(200, 200, 200) ' light gray
        
        ' Horizontal axis line color - light gray
        .Axes(xlCategory).Format.Line.ForeColor.RGB = RGB(200, 200, 200)
        
        ' Horizontal axis text color - light gray
        .Axes(xlCategory).TickLabels.Font.Color = RGB(100, 100, 100)
        
        ' Adjust font size of Data Labels
        Dim ser As Series
        For Each ser In cht.Chart.SeriesCollection
            If ser.HasDataLabels Then
                With ser.DataLabels.Font
                    .Size = 8
                End With
            End If
        Next ser

        
        ' (If horizontal axis is removed, skip the last line or apply to category axis if visible)
    End With


    ' --- Step 4: Daily Department-wise Table with fixed + new departments ---
    
    r = r + 2
    wsChart.Cells(r, 1).Value = "Date"
    
    ' Fixed department order and colors
    Dim fixedDeptOrder As Variant
    fixedDeptOrder = Array("NETWORK", "SYSTEM ADMIN", "DATABASE", "IT SECURITY", "DATA CENTER", "VIRTUALIZATION", "APPLICATIONS", "CALL CENTER")
    
    Dim deptColors As Variant
    ReDim deptColors(0 To 7)
    deptColors(0) = RGB(91, 155, 213)      ' Network - light blue
    deptColors(1) = RGB(237, 125, 49)      ' System admin - orange
    deptColors(2) = RGB(112, 48, 160)       ' Database - purble
    deptColors(3) = RGB(255, 129, 0)       ' IT Security - light orange
    deptColors(4) = RGB(180, 199, 231)     ' Datacenter - light purple
    deptColors(5) = RGB(112, 173, 71)       ' Virtualization - green
    deptColors(6) = RGB(39, 95, 146)     ' Applications - navy blue
    deptColors(7) = RGB(158, 72, 14)     ' Call Center - brown

    
    ' Collect all departments from dictDept keys
    Dim allDeptsDict As Object
    Set allDeptsDict = CreateObject("Scripting.Dictionary")
    
    Dim dDict As Object, dKey As Variant
    
    For Each k In dictDept.keys
        Set dDict = dictDept(k)
        For Each dKey In dDict.keys
            If Not allDeptsDict.exists(dKey) Then
                allDeptsDict.Add dKey, True
            End If
        Next dKey
    Next k
    
    ' Prepare final ordered list: fixed first, then new departments (sorted)
    Dim newDepts As Collection
    Set newDepts = New Collection
    
    Dim dep As Variant
    For Each dep In allDeptsDict.keys
        Dim foundDept As Boolean
        foundDept = False
        Dim idx As Long
        For idx = LBound(fixedDeptOrder) To UBound(fixedDeptOrder)
            If StrComp(fixedDeptOrder(idx), dep, vbTextCompare) = 0 Then
                foundDept = True
                Exit For
            End If
        Next idx
        If Not foundDept Then
            newDepts.Add dep
        End If
    Next dep
    
    ' Sort new departments alphabetically
    Dim sortedNewDepts() As String
    If newDepts.Count > 0 Then
        ReDim sortedNewDepts(1 To newDepts.Count)
        For i = 1 To newDepts.Count
            sortedNewDepts(i) = newDepts(i)
        Next i
        ' Sort alphabetically
        Call BubbleSort(sortedNewDepts)
    End If

    
    If newDepts.Count > 1 Then
        Dim swapped As Boolean, tempStr As String
        Do
            swapped = False
            For i = 1 To UBound(sortedNewDepts) - 1
                If StrComp(sortedNewDepts(i), sortedNewDepts(i + 1), vbTextCompare) > 0 Then
                    tempStr = sortedNewDepts(i)
                    sortedNewDepts(i) = sortedNewDepts(i + 1)
                    sortedNewDepts(i + 1) = tempStr
                    swapped = True
                End If
            Next i
        Loop While swapped
    End If
    
    ' Final department list = fixed + new
    Dim finalDeptList() As String
    
    If newDepts.Count > 0 Then
        ReDim finalDeptList(0 To UBound(fixedDeptOrder) + newDepts.Count)
        
        ' Copy fixed departments
        For i = LBound(fixedDeptOrder) To UBound(fixedDeptOrder)
            finalDeptList(i) = fixedDeptOrder(i)
        Next i
        
        ' Append new departments (sorted)
        For i = 1 To newDepts.Count
            finalDeptList(UBound(fixedDeptOrder) + i) = sortedNewDepts(i)
        Next i
    Else
        ReDim finalDeptList(0 To UBound(fixedDeptOrder))
        
        ' Only fixed departments
        For i = LBound(fixedDeptOrder) To UBound(fixedDeptOrder)
            finalDeptList(i) = fixedDeptOrder(i)
        Next i
    End If

    
    ' Map department to column index in table
    Dim deptList As Object
    Set deptList = CreateObject("Scripting.Dictionary")
    For i = 0 To UBound(finalDeptList)
        wsChart.Cells(r, i + 2).Value = finalDeptList(i) ' Headers
        deptList.Add finalDeptList(i), i + 2
    Next i
    
    ' Fill department-wise data
    Dim rowStart As Long: rowStart = r + 1
    Dim curRow As Long: curRow = rowStart
    
    For Each k In sortedKeys
        wsChart.Cells(curRow, 1).Value = k
        wsChart.Cells(curRow, 1).NumberFormat = "dd-mmm"
        Set dDict = dictDept(k)
        
        ' Initialize all dept cells to zero
        For i = 0 To UBound(finalDeptList)
            wsChart.Cells(curRow, deptList(finalDeptList(i))).Value = 0
        Next i
        
        For Each dKey In dDict.keys
            If deptList.exists(CleanString(dKey)) Then
                wsChart.Cells(curRow, deptList(CleanString(dKey))).Value = dDict(dKey)
            End If
        Next dKey
        curRow = curRow + 1
    Next k
    
    ' --- Step 5: Chart 2 - Daily Alerts by Department ---
    
    Dim cht2 As ChartObject
    Set cht2 = wsChart.ChartObjects.Add(Left:=700, Top:=20, Width:=610, Height:=413)
    With cht2.Chart
        .ChartType = xlColumnClustered
        .SetSourceData Source:=wsChart.Range(wsChart.Cells(r, 1), wsChart.Cells(curRow - 1, UBound(finalDeptList) + 2))
        .HasTitle = True
        DoEvents ' Give Excel time to register the ChartTitle object
        If Not cht2.Chart.HasTitle Then cht2.Chart.HasTitle = True
        cht2.Chart.ChartTitle.Text = "DAILY ALERTS TREND DEPARTMENT WISE"
        .Axes(xlCategory).TickLabels.Orientation = 45
        .Axes(xlCategory).TickLabels.Font.Size = 8
        
        ' Remove vertical axis (category axis)
        .Axes(xlValue).HasTitle = False
        .Axes(xlValue).HasMajorGridlines = False
        .Axes(xlValue).TickLabels.Delete
        
        ' Remove horizontal gridlines (guidelines)
        .Axes(xlCategory).MajorGridlines.Delete
        
        ' Position legend on top
        .HasLegend = True
        .Legend.Position = xlLegendPositionTop
        
        ' Chart title font color - normal gray
        .ChartTitle.Format.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(75, 75, 75) ' medium gray
        
        ' Chart outline (border) - light gray
        .ChartArea.Format.Line.Visible = msoTrue
        .ChartArea.Format.Line.ForeColor.RGB = RGB(200, 200, 200) ' light gray
        
        ' Horizontal axis line color - light gray
        .Axes(xlCategory).Format.Line.ForeColor.RGB = RGB(200, 200, 200)
        
        ' Horizontal axis text color - light gray
        .Axes(xlCategory).TickLabels.Font.Color = RGB(100, 100, 100)
        
        ' Add data labels outside end on all series
        For Each ser In .SeriesCollection
            ser.HasDataLabels = True
            ser.DataLabels.Position = xlLabelPositionOutsideEnd
            
            ' ? Hide data labels with zero value
            Dim pt As Point
            For i = 1 To ser.Points.Count
                If ser.Points(i).DataLabel.Text = "0" Then
                    ser.Points(i).DataLabel.Text = "" ' Make it blank
                End If
            Next i
        Next ser
        
        ' AutoFit all used columns in the chart sheet
        wsChart.Columns.AutoFit
        
        ' Adjust font size of Data Labels
        For Each ser In cht2.Chart.SeriesCollection
            If ser.HasDataLabels Then
                With ser.DataLabels.Font
                    .Size = 6
                End With
            End If
        Next ser
    
        ' --- Set colors for fixed departments ---
        For i = 0 To UBound(finalDeptList)
            Dim colorRGB As Long
            Dim seriesIndex As Long
            seriesIndex = i + 1
            If i <= UBound(fixedDeptOrder) Then
                colorRGB = deptColors(i)
            Else
                ' For new departments, assign a default color or random color
                colorRGB = RGB(128, 128, 128) ' Gray for new departments (you can randomize here if you want)
            End If
            
            If seriesIndex <= .SeriesCollection.Count Then
                .SeriesCollection(seriesIndex).Format.Fill.ForeColor.RGB = colorRGB
            End If
        Next i
    
    End With



    MsgBox "Charts generated successfully in 'Charts_Daily'!", vbInformation

End Sub


Function SortDictionaryKeys(dict As Object) As Variant
    Dim keys() As Variant
    Dim i As Long, j As Long, temp
    
    keys = dict.keys
    For i = LBound(keys) To UBound(keys) - 1
        For j = i + 1 To UBound(keys)
            If keys(i) > keys(j) Then
                temp = keys(i)
                keys(i) = keys(j)
                keys(j) = temp
            End If
        Next j
    Next i
    SortDictionaryKeys = keys
End Function

Sub GenerateCurrentMonthCharts(alertDateCol As String, deptCol As String, severityCol As String)

    Dim wsRaw As Worksheet
    Set wsRaw = ThisWorkbook.Sheets("RawData")
    
    Dim maxDate As Date
    maxDate = DateSerial(1900, 1, 1)
    
    Dim i As Long, lastRow As Long
    lastRow = wsRaw.Cells(wsRaw.Rows.Count, alertDateCol).End(xlUp).Row
    
    ' Find max alert date (date only)
    For i = 2 To lastRow
        If IsDate(wsRaw.Cells(i, alertDateCol).Value) Then
            Dim dt As Date
            dt = Int(CDate(wsRaw.Cells(i, alertDateCol).Value))
            If dt > maxDate Then maxDate = dt
        End If
    Next i
    
    If maxDate = DateSerial(1900, 1, 1) Then
        MsgBox "No valid dates found in RawData.", vbExclamation
        Exit Sub
    End If
    
    Dim currentYear As Integer: currentYear = Year(maxDate)
    Dim currentMonth As Integer: currentMonth = Month(maxDate)
    Dim currentMonthName As String
    currentMonthName = UCase(Format(maxDate, "MMMM"))
    
    ' Dictionaries for counts
    Dim dictDept As Object, dictSeverity As Object
    Set dictDept = CreateObject("Scripting.Dictionary")
    Set dictSeverity = CreateObject("Scripting.Dictionary")
    
    ' Count alerts in current month by department and severity
    For i = 2 To lastRow
        If IsDate(wsRaw.Cells(i, alertDateCol).Value) Then
            dt = Int(CDate(wsRaw.Cells(i, alertDateCol).Value))
            If Year(dt) = currentYear And Month(dt) = currentMonth Then
                Dim dept As String
                dept = CleanString(wsRaw.Cells(i, deptCol).Value)
                Dim sev As String
                sev = CleanString(wsRaw.Cells(i, severityCol).Value)
                
                ' Count dept
                If dept <> "" Then
                    If dictDept.exists(dept) Then
                        dictDept(dept) = dictDept(dept) + 1
                    Else
                        dictDept(dept) = 1
                    End If
                End If
                
                ' Count severity
                If sev <> "" Then
                    If dictSeverity.exists(sev) Then
                        dictSeverity(sev) = dictSeverity(sev) + 1
                    Else
                        dictSeverity(sev) = 1
                    End If
                End If
            End If
        End If
    Next i
    
    If dictDept.Count = 0 Then
        MsgBox "No alerts found in the current month.", vbExclamation
        Exit Sub
    End If
    
    ' Create a new sheet for these charts
    Dim wsChart As Worksheet
    On Error Resume Next
    Application.DisplayAlerts = False
    ThisWorkbook.Sheets("Charts_CurrentMonth").Delete
    Application.DisplayAlerts = True
    On Error GoTo 0
    
    Set wsChart = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
    wsChart.Name = "Charts_CurrentMonth"
    
    ' === Step 1: Fixed department order and color setup ===
    Dim fixedDeptOrder As Variant
    fixedDeptOrder = Array("NETWORK", "SYSTEM ADMIN", "DATABASE", "IT SECURITY", "DATA CENTER", "VIRTUALIZATION", "APPLICATIONS", "CALL CENTER")
    
    
    Dim newDepts As Object
    Set newDepts = CreateObject("Scripting.Dictionary")
    
    ' Find new departments
    For Each key In dictDept.keys
        If IsError(Application.Match(key, fixedDeptOrder, 0)) Then
            newDepts(key) = True
        End If
    Next key
    
    ' Sort new departments
    Dim sortedNewDepts() As String
    If newDepts.Count > 0 Then
        ReDim sortedNewDepts(1 To newDepts.Count)
        Dim idx As Long: idx = 1
        For Each key In newDepts
            sortedNewDepts(idx) = key
            idx = idx + 1
        Next key
        Call BubbleSort(sortedNewDepts)
    End If
    
    ' Merge final department list
    Dim finalDeptList() As String
    ReDim finalDeptList(0 To UBound(fixedDeptOrder) + newDepts.Count)
    For i = 0 To UBound(fixedDeptOrder)
        finalDeptList(i) = fixedDeptOrder(i)
    Next i
    If newDepts.Count > 0 Then
        For idx = 1 To newDepts.Count
            finalDeptList(UBound(fixedDeptOrder) + idx) = sortedNewDepts(idx)
        Next idx
    End If
    
    ' === Step 2: Output ordered data to worksheet ===
    wsChart.Cells(1, 1).Value = "Department"
    wsChart.Cells(1, 2).Value = "Alert Count"
    r = 2
    For i = 0 To UBound(finalDeptList)
        key = finalDeptList(i)
        wsChart.Cells(r, 1).Value = key
        If dictDept.exists(key) Then
            wsChart.Cells(r, 2).Value = dictDept(key)
        Else
            wsChart.Cells(r, 2).Value = 0
        End If
        r = r + 1
    Next i
    
    ' === Step 3: Create Department Chart with colors and no label for 0 ===
    Dim chtDept As ChartObject
    Set chtDept = wsChart.ChartObjects.Add(Left:=20, Top:=20, Width:=590, Height:=413)
    
    With chtDept.Chart
        .ChartType = xlColumnClustered
        .SetSourceData Source:=wsChart.Range("A1:B" & r - 1)
        .HasTitle = True
        .ChartTitle.Text = "ALERTS TREND DEPARTMENT WISE - " & currentMonthName
        .Axes(xlCategory).TickLabels.Orientation = 0
        .Axes(xlCategory).CategoryType = xlCategoryScale
        .HasLegend = False
    
        ' Visual formatting
        .Axes(xlValue).HasTitle = False
        .Axes(xlValue).HasMajorGridlines = False
        .Axes(xlValue).TickLabels.Delete
        .Axes(xlCategory).HasMajorGridlines = True
        .Axes(xlCategory).MajorGridlines.Format.Line.ForeColor.RGB = RGB(211, 211, 211)
        .Axes(xlCategory).TickLabels.Font.Color = RGB(100, 100, 100)
        .Axes(xlCategory).TickLabels.Font.Size = 8
        .ChartTitle.Format.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(64, 64, 64)
        .ChartArea.Format.Line.ForeColor.RGB = RGB(211, 211, 211)
    
        ' Color each column and add data labels
        Set ser = .SeriesCollection(1)
        ser.HasDataLabels = True
        ser.DataLabels.Position = xlLabelPositionCenter
        ser.DataLabels.Format.TextFrame2.TextRange.Font.Bold = msoTrue
        ser.DataLabels.Format.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(0, 0, 0)
    
        ' Set single color for all columns
        ser.Format.Fill.ForeColor.RGB = RGB(91, 155, 213) ' e.g., light blue
        ser.Format.Fill.Solid
        
        ' Loop only to blank out labels with 0
        For i = 1 To ser.Points.Count
            If ser.Points(i).HasDataLabel Then
                If ser.Points(i).DataLabel.Text = "0" Then
                    ser.Points(i).DataLabel.Text = ""
                End If
            End If
        Next i

    
        ' Font size
        For Each ser In chtDept.Chart.SeriesCollection
            If ser.HasDataLabels Then
                With ser.DataLabels.Font
                    .Size = 12
                End With
            End If
        Next ser
    
        wsChart.Columns.AutoFit
    End With

    
    ' === Output severity data in correct format for clustered chart ===
    Dim colStart As Long: colStart = 4
    Dim colIndex As Long: colIndex = colStart + 1
    wsChart.Cells(1, colStart).Value = "Month"
    wsChart.Cells(2, colStart).Value = currentMonthName
    
    Dim sevKey As Variant
    For Each sevKey In dictSeverity.keys
        wsChart.Cells(1, colIndex).Value = sevKey
        wsChart.Cells(2, colIndex).Value = dictSeverity(sevKey)
        colIndex = colIndex + 1
    Next sevKey
    
    Dim sevColEnd As Long: sevColEnd = colIndex - 1
    
    ' === Create Chart ===
    Dim chtSev As ChartObject
    Set chtSev = wsChart.ChartObjects.Add(Left:=700, Top:=20, Width:=590, Height:=413)
    
    With chtSev.Chart
        .ChartType = xlColumnClustered
        .SetSourceData Source:=wsChart.Range(wsChart.Cells(1, colStart), wsChart.Cells(2, sevColEnd))
        .PlotBy = xlColumns
        
        .HasTitle = True
        .ChartTitle.Text = "ALERTS TREND SEVERITY WISE - " & currentMonthName
        .ChartTitle.Format.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(64, 64, 64)
        .ChartArea.Format.Line.ForeColor.RGB = RGB(211, 211, 211)
    
        ' Legend on top
        .HasLegend = True
        .Legend.Position = xlLegendPositionTop
    
        ' Hide horizontal axis labels (Month)
        With .Axes(xlCategory)
            .HasMajorGridlines = True
            .MajorGridlines.Format.Line.ForeColor.RGB = RGB(211, 211, 211)
            .TickLabels.Font.Color = RGB(255, 255, 255)
            .Format.Line.Visible = msoFalse
        End With
    
        ' Vertical axis for gridlines only
        With .Axes(xlValue)
            .HasMajorGridlines = False
            .TickLabels.Font.Color = RGB(255, 255, 255)
            .Format.Line.Visible = msoFalse
        End With
    
        ' Data labels
        For Each ser In .SeriesCollection
            ser.HasDataLabels = True
            ser.DataLabels.Position = xlLabelPositionCenter
            ser.DataLabels.Font.Color = RGB(255, 255, 255) ' white
        Next ser
        
        ' Set custom colors for severity levels
        For Each ser In .SeriesCollection
            Dim severityName As String
            severityName = UCase(ser.Name)
            
            Select Case severityName
                Case "CRITICAL"
                    ser.Format.Fill.ForeColor.RGB = RGB(253, 116, 31) ' Dark orange
                Case "WARNING"
                    ser.Format.Fill.ForeColor.RGB = RGB(250, 193, 20) ' Light Orange
                Case "INFORMATION"
                    ser.Format.Fill.ForeColor.RGB = RGB(165, 165, 165) ' Gray
                Case Else
                    ser.Format.Fill.ForeColor.RGB = RGB(44, 160, 44) ' Green
            End Select
        Next ser

        
        ' AutoFit all used columns in the chart sheet
        wsChart.Columns.AutoFit
        
        ' Adjust font size of Data Labels
        For Each ser In chtSev.Chart.SeriesCollection
            If ser.HasDataLabels Then
                With ser.DataLabels.Font
                    .Size = 10
                End With
            End If
        Next ser
        
    End With


    
    MsgBox "Current month department and severity charts generated and formatted in 'Charts_CurrentMonth'!", vbInformation

End Sub

Sub GenerateYTDCharts(alertDateCol As String, deptCol As String, severityCol As String)

    Dim wsRaw As Worksheet
    Set wsRaw = ThisWorkbook.Sheets("RawData")
    
    Dim maxDate As Date
    maxDate = DateSerial(1900, 1, 1)
    
    Dim i As Long, lastRow As Long
    lastRow = wsRaw.Cells(wsRaw.Rows.Count, alertDateCol).End(xlUp).Row
    
    ' Find max alert date (date only)
    For i = 2 To lastRow
        If IsDate(wsRaw.Cells(i, alertDateCol).Value) Then
            Dim dt As Date
            dt = Int(CDate(wsRaw.Cells(i, alertDateCol).Value))
            If dt > maxDate Then maxDate = dt
        End If
    Next i
    
    If maxDate = DateSerial(1900, 1, 1) Then
        MsgBox "No valid dates found in RawData.", vbExclamation
        Exit Sub
    End If
    
    Dim currentYear As Integer: currentYear = Year(maxDate)
    
    ' Dictionaries:
    ' For monthly total alerts: dictMonthly(date) = count
    ' For monthly alerts per department: dictMonthlyDept(date)(dept) = count
    ' For YTD total alerts per department: dictYTDDept(dept) = count
    ' For monthly alerts per severity: dictMonthlySev(date)(sev) = count
    
    Dim dictMonthly As Object, dictMonthlyDept As Object, dictYTDDept As Object, dictMonthlySev As Object
    Set dictMonthly = CreateObject("Scripting.Dictionary")
    Set dictMonthlyDept = CreateObject("Scripting.Dictionary")
    Set dictYTDDept = CreateObject("Scripting.Dictionary")
    Set dictMonthlySev = CreateObject("Scripting.Dictionary")
    
    Dim alertDate As Date, monthKey As String
    Dim dept As String, sev As String
    
    For i = 2 To lastRow
        If IsDate(wsRaw.Cells(i, alertDateCol).Value) Then
            alertDate = Int(CDate(wsRaw.Cells(i, alertDateCol).Value))
            If Year(alertDate) = currentYear Then
                monthKey = Format(alertDate, "YYYY-MM")
                
                ' Monthly total alerts
                If Not dictMonthly.exists(monthKey) Then
                    dictMonthly(monthKey) = 1
                Else
                    dictMonthly(monthKey) = dictMonthly(monthKey) + 1
                End If
                
                ' Monthly alerts per department
                dept = CleanString(wsRaw.Cells(i, deptCol).Value)
                If dept <> "" Then
                    If Not dictMonthlyDept.exists(monthKey) Then
                        Set dictMonthlyDept(monthKey) = CreateObject("Scripting.Dictionary")
                    End If
                    If dictMonthlyDept(monthKey).exists(dept) Then
                        dictMonthlyDept(monthKey)(dept) = dictMonthlyDept(monthKey)(dept) + 1
                    Else
                        dictMonthlyDept(monthKey)(dept) = 1
                    End If
                    
                    ' YTD total alerts per department
                    If dictYTDDept.exists(dept) Then
                        dictYTDDept(dept) = dictYTDDept(dept) + 1
                    Else
                        dictYTDDept(dept) = 1
                    End If
                End If
                
                ' Monthly alerts per severity
                sev = Trim(wsRaw.Cells(i, severityCol).Value)
                If sev <> "" Then
                    If Not dictMonthlySev.exists(monthKey) Then
                        Set dictMonthlySev(monthKey) = CreateObject("Scripting.Dictionary")
                    End If
                    If dictMonthlySev(monthKey).exists(sev) Then
                        dictMonthlySev(monthKey)(sev) = dictMonthlySev(monthKey)(sev) + 1
                    Else
                        dictMonthlySev(monthKey)(sev) = 1
                    End If
                End If
            End If
        End If
    Next i
    
    ' Sort month keys ascending
    Dim monthKeys() As Variant
    monthKeys = dictMonthly.keys
    Call QuickSortStrings(monthKeys, LBound(monthKeys), UBound(monthKeys))
    
    ' Get unique dept and severity lists for columns in monthlyDept and monthlySev
    Dim deptList As Object: Set deptList = CreateObject("Scripting.Dictionary")
    Dim sevList As Object: Set sevList = CreateObject("Scripting.Dictionary")
    
    Dim m As Variant
    For Each m In dictMonthlyDept.keys
        Dim dDict As Object: Set dDict = dictMonthlyDept(m)
        Dim dKey As Variant
        For Each dKey In dDict.keys
            If Not deptList.exists(dKey) Then deptList(dKey) = True
        Next dKey
    Next m
    
    For Each m In dictMonthlySev.keys
        Dim sDict As Object: Set sDict = dictMonthlySev(m)
        Dim sKey As Variant
        For Each sKey In sDict.keys
            If Not sevList.exists(sKey) Then sevList(sKey) = True
        Next sKey
    Next m
    
    ' Convert deptList and sevList keys to arrays (sorted alphabetically)
    Dim deptArr() As Variant, sevArr() As Variant
    deptArr = deptList.keys
    sevArr = sevList.keys
    Call QuickSortStrings(deptArr, LBound(deptArr), UBound(deptArr))
    Call QuickSortStrings(sevArr, LBound(sevArr), UBound(sevArr))
    
    ' Create / Clear chart sheet
    Dim wsChart As Worksheet
    On Error Resume Next
    Application.DisplayAlerts = False
    ThisWorkbook.Sheets("Charts_YTD").Delete
    Application.DisplayAlerts = True
    On Error GoTo 0
    
    Set wsChart = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
    wsChart.Name = "Charts_YTD"
    
    Dim r As Long, c As Long
    
    ' --- Chart 1: Monthly Alerts Trend (Total) ---
    Dim fullMonths As Variant
    fullMonths = Array("JANUARY", "FEBRUARY", "MARCH", "APRIL", "MAY", "JUNE", _
                       "JULY", "AUGUST", "SEPTEMBER", "OCTOBER", "NOVEMBER", "DECEMBER")
    
    wsChart.Cells(1, 1).Value = "Month"
    wsChart.Cells(1, 2).Value = "Alert Count"
    
    r = 2
    Dim mIdx As Long
    For mIdx = 1 To 12
        wsChart.Cells(r, 1).Value = fullMonths(mIdx - 1)
        monthKey = currentYear & "-" & Format(mIdx, "00")
        If dictMonthly.exists(monthKey) Then
            wsChart.Cells(r, 2).Value = dictMonthly(monthKey)
        Else
            wsChart.Cells(r, 2).Value = 0
        End If
        r = r + 1
    Next mIdx

    
    Dim cht1 As ChartObject
    Set cht1 = wsChart.ChartObjects.Add(Left:=20, Top:=20, Width:=590, Height:=413)
    With cht1.Chart
        .ChartType = xlColumnClustered
        .SetSourceData wsChart.Range("A1:B13") ' adjust dynamically if needed
        .HasTitle = True
        .ChartTitle.Text = "MONTHLY ALERTS TREND"
        
        ' Title color: Dark Gray
        .ChartTitle.Format.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(64, 64, 64)
        
        .HasLegend = False
    
        ' Remove horizontal guidelines (from value axis)
        If .Axes(xlValue).HasMajorGridlines Then
            .Axes(xlValue).HasMajorGridlines = False
        End If
        .Axes(xlValue).Delete
    
        ' Add vertical guidelines from category axis
        .Axes(xlCategory).HasMajorGridlines = True
        .Axes(xlCategory).MajorGridlines.Format.Line.ForeColor.RGB = RGB(211, 211, 211) ' Light gray
    
        ' Format category axis labels (month names)
        With .Axes(xlCategory)
            .TickLabels.Font.Color = RGB(128, 128, 128) ' Medium gray
            .TickLabels.Font.Bold = False
            .TickLabels.Orientation = 0
        End With
    
        ' Chart border (outline)
        .ChartArea.Format.Line.Visible = msoTrue
        .ChartArea.Format.Line.ForeColor.RGB = RGB(211, 211, 211) ' Light gray
    
        ' Data labels on columns
        Dim s As Series
        Set s = .SeriesCollection(1)
        s.HasDataLabels = True
        With s.DataLabels
            .Position = xlLabelPositionCenter
            .Format.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(0, 0, 0) ' Black text
            .Format.TextFrame2.TextRange.Font.Bold = False
        End With
        
        ' Remove data labels where value is zero
        For i = 1 To s.Points.Count
            If s.Values(i) = 0 Then
                s.DataLabels(i).Delete
            End If
        Next i
        
        ' Set column fill color (e.g., blue)
        s.Format.Fill.ForeColor.RGB = RGB(47, 85, 151) ' Blue color

        
        ' AutoFit all used columns in the chart sheet
        wsChart.Columns.AutoFit
        
        ' Adjust font size of Data Labels
        For Each ser In cht1.Chart.SeriesCollection
            If ser.HasDataLabels Then
                With ser.DataLabels.Font
                    .Size = 10
                End With
            End If
        Next ser
        
    End With

    
    ' --- Chart 2: Monthly Alerts Trend Department Wise ---
    
    ' --- Populate dictMonthlyDept (month ? dept counts) ---
    Set dictMonthlyDept = CreateObject("Scripting.Dictionary")
    
    Dim rawDept As String
    Set wsRaw = ThisWorkbook.Sheets("RawData")
    
    lastRow = wsRaw.Cells(wsRaw.Rows.Count, alertDateCol).End(xlUp).Row
    
    For iRow = 2 To lastRow
        If IsDate(wsRaw.Cells(iRow, alertDateCol).Value) Then
            alertDate = Int(CDate(wsRaw.Cells(iRow, alertDateCol).Value))
            If Year(alertDate) = currentYear Then  ' use current year
                monthKey = Format(alertDate, "yyyy-mm")
                rawDept = CleanString(wsRaw.Cells(iRow, deptCol).Value)
                
                Dim monthDict As Object
                If Not dictMonthlyDept.exists(monthKey) Then
                    Set monthDict = CreateObject("Scripting.Dictionary")
                    dictMonthlyDept.Add monthKey, monthDict
                Else
                    Set monthDict = dictMonthlyDept(monthKey)
                End If
                
                If rawDept <> "" Then
                    If monthDict.exists(rawDept) Then
                        monthDict(rawDept) = monthDict(rawDept) + 1
                    Else
                        monthDict.Add rawDept, 1
                    End If
                End If
            End If
        End If
    Next iRow

    
    ' --- Chart 2: Monthly Alerts Trend Department Wise ---

    Dim fixedDeptOrder As Variant
    fixedDeptOrder = Array("NETWORK", "SYSTEM ADMIN", "DATABASE", "IT SECURITY", "DATA CENTER", "VIRTUALIZATION", "APPLICATIONS", "CALL CENTER")
    
    Dim deptColors(0 To 7) As Long
    deptColors(0) = RGB(91, 155, 213)
    deptColors(1) = RGB(237, 125, 49)
    deptColors(2) = RGB(112, 48, 160)
    deptColors(3) = RGB(255, 129, 0)
    deptColors(4) = RGB(180, 199, 231)
    deptColors(5) = RGB(112, 173, 71)
    deptColors(6) = RGB(39, 95, 146)
    deptColors(7) = RGB(158, 72, 14)
    
    
    wsChart.Cells(1, 4).Value = "Month"
    For j = 0 To UBound(fixedDeptOrder)
        wsChart.Cells(1, 5 + j).Value = fixedDeptOrder(j)
    Next j
    
    r = 2
    For monthNum = 1 To 12
        monthKey = Format(DateSerial(Year(Date), monthNum, 1), "yyyy-mm")
        wsChart.Cells(r, 4).Value = Format(DateSerial(Year(Date), monthNum, 1), "mmmm")
        wsChart.Cells(r, 4).Font.Bold = True
        
        For j = 0 To UBound(fixedDeptOrder)
            Dim deptName As String
            deptName = fixedDeptOrder(j)
            If dictMonthlyDept.exists(monthKey) Then
                If dictMonthlyDept(monthKey).exists(deptName) Then
                    wsChart.Cells(r, 5 + j).Value = dictMonthlyDept(monthKey)(deptName)
                Else
                    wsChart.Cells(r, 5 + j).Value = 0
                End If
            Else
                wsChart.Cells(r, 5 + j).Value = 0
            End If
        Next j
        
        r = r + 1
    Next monthNum
    
    Dim cht2 As ChartObject
    Set cht2 = wsChart.ChartObjects.Add(Left:=700, Top:=20, Width:=590, Height:=413)
    
    With cht2.Chart
        .ChartType = xlColumnClustered
        .SetSourceData wsChart.Range(wsChart.Cells(1, 4), wsChart.Cells(r - 1, 5 + UBound(fixedDeptOrder)))
        .HasTitle = True
        .ChartTitle.Text = "MONTHLY ALERTS TREND DEPARTMENT WISE"
        .ChartTitle.Format.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(64, 64, 64)
        .HasLegend = True
        .Legend.Position = xlLegendPositionTop
    
        With .Axes(xlCategory)
            .CategoryType = xlCategoryScale
            .TickLabels.Font.Color = RGB(128, 128, 128)
            .TickLabels.Orientation = 0
        End With
        
        If .Axes(xlValue).HasMajorGridlines Then .Axes(xlValue).HasMajorGridlines = False
        .Axes(xlValue).Delete
        
        .ChartArea.Format.Line.Visible = msoTrue
        .ChartArea.Format.Line.ForeColor.RGB = RGB(211, 211, 211)
        
        For Each ser In .SeriesCollection
            ser.HasDataLabels = True
            With ser.DataLabels
                .Position = xlLabelPositionOutsideEnd
                .Font.Color = RGB(0, 0, 0)
                .Font.Size = 8
            End With
            For i = 1 To ser.Points.Count
                If ser.Points(i).DataLabel.Text = "0" Then ser.Points(i).DataLabel.Text = ""
            Next i
        Next ser
        
        For j = 1 To .SeriesCollection.Count
            .SeriesCollection(j).Format.Fill.ForeColor.RGB = deptColors(j - 1)
        Next j
    End With
    
    wsChart.Columns.AutoFit

    
    ' --- Chart 3: Alerts Trend Department Wise YTD (total per dept) ---
    Dim fixedDeptYTDOrder As Variant
    fixedDeptYTDOrder = Array("NETWORK", "APPLICATIONS", "DATA CENTER", "DATABASE", "IT SECURITY", "SYSTEM ADMIN", "VIRTUALIZATION", "CALL CENTER")
    
    Dim deptColorsYTD(0 To 7) As Long
    deptColorsYTD(0) = RGB(91, 155, 213)      ' NETWORK
    deptColorsYTD(1) = RGB(39, 95, 146)       ' APPLICATIONS
    deptColorsYTD(2) = RGB(180, 199, 231)     ' DATA CENTER
    deptColorsYTD(3) = RGB(112, 48, 160)      ' DATABASE
    deptColorsYTD(4) = RGB(255, 129, 0)       ' IT SECURITY
    deptColorsYTD(5) = RGB(237, 125, 49)      ' SYSTEM ADMIN
    deptColorsYTD(6) = RGB(112, 173, 71)      ' VIRTUALIZATION
    deptColorsYTD(7) = RGB(158, 72, 14)       ' CALL CENTER
    
    ' Write headers
    wsChart.Cells(1, 13).Value = "Department"
    wsChart.Cells(1, 14).Value = "Alert Count"
    
    ' Populate department YTD counts in fixed order
    r = 2
    For i = 0 To UBound(fixedDeptYTDOrder)
        deptName = fixedDeptYTDOrder(i)
        wsChart.Cells(r, 13).Value = deptName
        If dictYTDDept.exists(CleanString(deptName)) Then
            wsChart.Cells(r, 14).Value = dictYTDDept(CleanString(deptName))
        Else
            wsChart.Cells(r, 14).Value = 0
        End If
        r = r + 1
    Next i
    
    ' Create Chart 3
    Dim cht3 As ChartObject
    Set cht3 = wsChart.ChartObjects.Add(Left:=20, Top:=500, Width:=590, Height:=413)
    With cht3.Chart
        .ChartType = xlColumnClustered
        .SetSourceData wsChart.Range("M1:N" & r - 1)
        .HasTitle = True
        .ChartTitle.Text = "ALERTS TREND DEPARTMENT WISE_ YTD"
        .Axes(xlCategory).TickLabels.Orientation = 0
    
        ' Title color
        .ChartTitle.Format.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(64, 64, 64)
    
        ' Vertical axis formatting
        With .Axes(xlValue)
            .HasMajorGridlines = True
            .MajorGridlines.Format.Line.ForeColor.RGB = RGB(211, 211, 211)
            .Format.Line.Visible = msoFalse
        End With
    
        ' Category axis formatting
        With .Axes(xlCategory)
            .TickLabels.Font.Color = RGB(128, 128, 128)
        End With
    
        ' Data labels
        With .SeriesCollection(1)
            .HasDataLabels = True
            With .DataLabels
                .Position = xlLabelPositionCenter
                .Font.Color = RGB(0, 0, 0)
                .Font.Bold = False
            End With
        End With
    
        ' Apply custom department colors
        .SeriesCollection(1).Points(1).Format.Fill.ForeColor.RGB = deptColorsYTD(0)
        .SeriesCollection(1).Points(2).Format.Fill.ForeColor.RGB = deptColorsYTD(1)
        .SeriesCollection(1).Points(3).Format.Fill.ForeColor.RGB = deptColorsYTD(2)
        .SeriesCollection(1).Points(4).Format.Fill.ForeColor.RGB = deptColorsYTD(3)
        .SeriesCollection(1).Points(5).Format.Fill.ForeColor.RGB = deptColorsYTD(4)
        .SeriesCollection(1).Points(6).Format.Fill.ForeColor.RGB = deptColorsYTD(5)
        .SeriesCollection(1).Points(7).Format.Fill.ForeColor.RGB = deptColorsYTD(6)
        .SeriesCollection(1).Points(8).Format.Fill.ForeColor.RGB = deptColorsYTD(7)
    
        ' Chart border
        .ChartArea.Format.Line.ForeColor.RGB = RGB(211, 211, 211)
        .HasLegend = False
    End With
    
    ' Autofit columns
    wsChart.Columns("M:N").AutoFit


    
    ' --- Chart 4: Monthly Alerts Trend Severity Wise ---
    wsChart.Cells(1, 16).Value = "Month"
    For c = 0 To UBound(sevArr)
        wsChart.Cells(1, 17 + c).Value = sevArr(c)
    Next c
    
    r = 2
    For monthNum = 1 To 12
        
        monthKey = Format(DateSerial(currentYear, monthNum, 1), "yyyy-mm")
        
        ' Write full month name uppercase, e.g. "JANUARY"
        wsChart.Cells(r, 16).Value = UCase(Format(DateSerial(currentYear, monthNum, 1), "mmmm"))
        wsChart.Cells(r, 16).Font.Bold = True
        
        For c = 0 To UBound(sevArr)
            If dictMonthlySev.exists(monthKey) Then
                If dictMonthlySev(monthKey).exists(sevArr(c)) Then
                    wsChart.Cells(r, 17 + c).Value = dictMonthlySev(monthKey)(sevArr(c))
                Else
                    wsChart.Cells(r, 17 + c).Value = ""  ' Blank if no data
                End If
            Else
                wsChart.Cells(r, 17 + c).Value = ""      ' Blank if no data
            End If
        Next c
        r = r + 1
    Next monthNum
    
    Dim cht4 As ChartObject
    Set cht4 = wsChart.ChartObjects.Add(Left:=700, Top:=500, Width:=590, Height:=413)
    With cht4.Chart
        .ChartType = xlColumnClustered
        .SetSourceData wsChart.Range(wsChart.Cells(1, 16), wsChart.Cells(r - 1, 17 + UBound(sevArr)))
        .HasTitle = True
        .ChartTitle.Text = "MONTHLY ALERTS TREND SEVERITY WISE"
        .Axes(xlCategory).TickLabels.Orientation = 0
        
        ' Title color: Dark Gray
        .ChartTitle.Format.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(64, 64, 64)
    
        ' Vertical axis (keep numbers, remove axis line)
        With .Axes(xlValue)
            .HasMajorGridlines = True
            .MajorGridlines.Format.Line.ForeColor.RGB = RGB(211, 211, 211) ' light gray guidelines
            .Format.Line.Visible = msoFalse ' hide axis line
        End With
    
        ' Horizontal axis formatting (month names)
        With .Axes(xlCategory)
            .CategoryType = xlCategoryScale
            .TickLabels.Font.Color = RGB(128, 128, 128) ' medium gray
            .TickLabels.Font.Bold = False
            .TickLabels.Font.Size = 8
            ' Remove number format here; already set as full month in cells
        End With
    
        ' Data labels: all series
        For Each ser In .SeriesCollection
            With ser
                .HasDataLabels = True
                With .DataLabels
                    .Position = xlLabelPositionInsideEnd
                    .Font.Color = RGB(0, 0, 0)
                    .Font.Bold = False
                End With
            End With
        Next ser
        
       ' Apply custom fill colors based on severity name
        For Each ser In .SeriesCollection
            Dim sevName As String
            sevName = UCase(ser.Name)
            
            Select Case sevName
                Case "CRITICAL"
                    ser.Format.Fill.ForeColor.RGB = RGB(253, 116, 31) ' Dark orange
                Case "WARNING"
                    ser.Format.Fill.ForeColor.RGB = RGB(250, 193, 20) ' Light Orange
                Case "INFORMATION"
                    ser.Format.Fill.ForeColor.RGB = RGB(165, 165, 165) ' Gray
                Case Else
                    ser.Format.Fill.ForeColor.RGB = RGB(44, 160, 44) ' Green
            End Select
        Next ser
 
        
        ' Legend
        .HasLegend = True
        .Legend.Position = xlLegendPositionBottom
    
        ' Chart border
        .ChartArea.Format.Line.ForeColor.RGB = RGB(211, 211, 211) ' light gray
        
        ' AutoFit all used columns in the chart sheet
        wsChart.Columns.AutoFit
        
       ' Adjust font size of Data Labels
        For Each ser In cht4.Chart.SeriesCollection
            If ser.HasDataLabels Then
                With ser.DataLabels.Font
                    .Size = 6
                End With
            End If
        Next ser
        
    End With

    MsgBox "YTD charts generated in 'Charts_YTD' sheet.", vbInformation

End Sub


' QuickSort helper for sorting string arrays (months, dept, sev)
Sub QuickSortStrings(arr As Variant, first As Long, last As Long)
    Dim pivot As String
    Dim i As Long, j As Long
    Dim temp As String
    
    If first >= last Then Exit Sub
    pivot = arr((first + last) \ 2)
    i = first
    j = last
    
    Do While i <= j
        Do While arr(i) < pivot
            i = i + 1
        Loop
        Do While arr(j) > pivot
            j = j - 1
        Loop
        If i <= j Then
            temp = arr(i)
            arr(i) = arr(j)
            arr(j) = temp
            i = i + 1
            j = j - 1
        End If
    Loop
    
    If first < j Then QuickSortStrings arr, first, j
    If i < last Then QuickSortStrings arr, i, last
End Sub


' Helper function to clean strings
Function CleanString(ByVal str As String) As String
    CleanString = Trim(Replace(Replace(UCase(str), "  ", " "), vbTab, " "))
End Function

Sub ExportAllChartsToPDF()
    Dim wsList As Variant
    wsList = Array("Charts_Daily", "Charts_CurrentMonth", "Charts_YTD")

    Dim wsTemp As Worksheet
    Dim chtObj As ChartObject
    Dim pdfPath As String
    Dim wsName As Variant
    Dim pastedShape As Shape
    Dim chartCount As Long, currentChart As Long

    ' Chart size in points (1 inch = 72 points)
    Const ChartWidthPoints As Double = 8.2 * 72
    Const ChartHeightPoints As Double = 5.75 * 72

    ' Page size for Letter Landscape
    Const PageWidthPts As Double = 11 * 72      ' 792 pts
    Const PageHeightPts As Double = 8.5 * 72    ' 612 pts

    ' Delete existing temp sheet
    On Error Resume Next
    Application.DisplayAlerts = False
    ThisWorkbook.Sheets("TempChartExport").Delete
    Application.DisplayAlerts = True
    On Error GoTo 0

    ' Create new sheet
    Set wsTemp = ThisWorkbook.Sheets.Add(After:=Sheets(Sheets.Count))
    wsTemp.Name = "TempChartExport"
    wsTemp.Cells.Clear

    ' Setup page
    With wsTemp.PageSetup
        .PaperSize = xlPaperLetter
        .Orientation = xlLandscape
        .LeftMargin = Application.InchesToPoints(0.5)
        .RightMargin = Application.InchesToPoints(0.5)
        .TopMargin = Application.InchesToPoints(0.5)
        .BottomMargin = Application.InchesToPoints(0.5)
        .Zoom = False
    End With

    ' Count total charts
    chartCount = 0
    For Each wsName In wsList
        Set wsTemp = ThisWorkbook.Sheets(wsName)
        chartCount = chartCount + wsTemp.ChartObjects.Count
    Next wsName

    ' Back to temp sheet
    Set wsTemp = ThisWorkbook.Sheets("TempChartExport")

    ' Fit output to 1 page wide and chartCount pages tall
    With wsTemp.PageSetup
        .FitToPagesWide = 1
        .FitToPagesTall = chartCount
    End With

    ' Clear all breaks
    Dim pb As HPageBreak
    For Each pb In wsTemp.HPageBreaks
        pb.Delete
    Next pb

    currentChart = 0

    For Each wsName In wsList
        Dim ws As Worksheet
        Set ws = ThisWorkbook.Sheets(wsName)

        For Each chtObj In ws.ChartObjects
            chtObj.Chart.CopyPicture Appearance:=xlScreen, Format:=xlPicture
            wsTemp.Activate
            wsTemp.Range("A1").Select
            DoEvents

            wsTemp.Paste
            Set pastedShape = wsTemp.Shapes(wsTemp.Shapes.Count)

            ' Calculate printable area and centering
            Dim marginLeftPts As Double, marginTopPts As Double
            Dim printableWidthPts As Double, printableHeightPts As Double

            With wsTemp.PageSetup
                marginLeftPts = .LeftMargin
                marginTopPts = .TopMargin
                printableWidthPts = PageWidthPts - .LeftMargin - .RightMargin
                printableHeightPts = PageHeightPts - .TopMargin - .BottomMargin
            End With

            Dim leftPos As Double, topPos As Double
            leftPos = marginLeftPts + (printableWidthPts - ChartWidthPoints) / 2
            topPos = marginTopPts + (printableHeightPts - ChartHeightPoints) / 2 + currentChart * PageHeightPts

            With pastedShape
                .LockAspectRatio = msoFalse
                .Width = ChartWidthPoints
                .Height = ChartHeightPoints
                .Left = leftPos
                .Top = topPos
            End With

            currentChart = currentChart + 1
        Next chtObj
    Next wsName

    ' Export as PDF
    pdfPath = ThisWorkbook.Path & "\All_Charts_Export.pdf"
    wsTemp.ExportAsFixedFormat Type:=xlTypePDF, Filename:=pdfPath, Quality:=xlQualityStandard

    MsgBox "Charts exported successfully to PDF:" & vbCrLf & pdfPath, vbInformation
End Sub


' Helper function to check if sheet exists
Function SheetExists(sheetName As String) As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets(sheetName)
    SheetExists = Not ws Is Nothing
    On Error GoTo 0
End Function



Sub BubbleSort(arr() As String)
    Dim i As Long, j As Long
    Dim temp As String
    For i = LBound(arr) To UBound(arr) - 1
        For j = i + 1 To UBound(arr)
            If arr(i) > arr(j) Then
                temp = arr(i)
                arr(i) = arr(j)
                arr(j) = temp
            End If
        Next j
    Next i
End Sub


