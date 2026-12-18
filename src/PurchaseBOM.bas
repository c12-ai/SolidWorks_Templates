Option Explicit

' SOLIDWORKS VBA, PurchaseBOM.main. Excel uses late binding.
Public Sub main()
    On Error GoTo Failed
    Dim swApp As Object, swModel As Object, cfg As Object, root As Object
    Dim fs As Object, rows As Object, template As String, output As String
    Dim asmPath As String, missing As Long, message As String
    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc
    If swModel Is Nothing Then Err.Raise 5, , "请打开装配体。"
    If swModel.GetType <> 2 Then Err.Raise 5, , "请先激活装配体，再导出采购 BOM。"
    asmPath = swModel.GetPathName
    If Len(asmPath) = 0 Then Err.Raise 5, , "请先保存装配体。"

    Set fs = CreateObject("Scripting.FileSystemObject")
    template = fs.BuildPath(fs.GetParentFolderName(swApp.GetCurrentMacroPathName), "..\BOM\采购计划表.xlsx")
    template = fs.GetAbsolutePathName(template)
    If Not fs.FileExists(template) Then Err.Raise 53, , "找不到模板 " & template
    output = fs.BuildPath(fs.GetParentFolderName(asmPath), _
             fs.GetBaseName(asmPath) & "_采购计划表_" & Format$(Now, "yyyymmdd_hhnnss") & ".xlsx")
    If fs.FileExists(output) Then Err.Raise 58, , "输出文件已存在，请稍后重试。"

    Set cfg = swModel.ConfigurationManager.ActiveConfiguration
    Set root = cfg.GetRootComponent3(True)
    If root Is Nothing Then Err.Raise 5, , "请完整解析装配体。"
    Set rows = CreateObject("Scripting.Dictionary")
    rows.CompareMode = vbTextCompare
    Visit root, rows
    If rows.Count = 0 Then Err.Raise 5, , "当前配置没有可导出的零件。"
    WritePlan rows, template, output, missing
    message = cfg.Name & "，共 " & rows.Count & " 行。" & vbCrLf & output
    If missing > 0 Then message = message & vbCrLf & missing & " 行缺少零件名、图号或规格，请核对。"
    Notify swApp, message, vbInformation
    Exit Sub
Failed:
    message = Err.Description
    Notify swApp, "导出失败，请检查以下信息。" & vbCrLf & message, vbExclamation
End Sub

Private Sub Notify(ByVal app As Object, ByVal message As String, ByVal icon As Long)
    On Error Resume Next
    app.Frame.SetStatusBarText Replace(message, vbCrLf, "  ")
    MsgBox message, icon, "C12 导出采购 BOM"
End Sub

Private Sub Visit(ByVal parent As Object, ByVal rows As Object)
    Dim children As Variant, component As Variant, excluded As Variant, model As Object
    Dim sourcePath As String, config As String, key As String, item As Object
    If parent.GetHiddenUnloadedChildrenCount > 0 Then Err.Raise 5, , "请先加载隐藏的子项。"
    children = parent.GetChildren
    If Not IsArray(children) Then Err.Raise 5, , "无法读取装配组件，请完整解析。"
    For Each component In children
        If component.IsSuppressed Then GoTo SkipItem
        excluded = component.GetExcludeFromBOM2(1, Empty) ' swThisConfiguration
        If Not IsArray(excluded) Then Err.Raise 5, , "无法判断排除状态 " & component.Name2
        If UBound(excluded) <> LBound(excluded) Then Err.Raise 5, , "配置不明确 " & component.Name2
        If CBool(excluded(LBound(excluded))) Then GoTo SkipItem
        Set model = component.GetModelDoc2
        If model Is Nothing Then Err.Raise 5, , "请先完整解析 " & component.Name2
        If component.IsSpeedPak Then Err.Raise 5, , "请改用完整配置 " & component.Name2
        If model.GetType = 2 Then
            Visit component, rows
        Else
            sourcePath = component.GetPathName
            config = component.ReferencedConfiguration
            If model.GetType <> 1 Or Len(sourcePath) = 0 Or Len(config) = 0 Then Err.Raise 5, , "无法识别 " & component.Name2
            key = sourcePath & vbNullChar & config
            If Not rows.Exists(key) Then
                Set item = ReadPart(model, config)
                item.Add "sourcePath", sourcePath
                item.Add "config", config
                item.Add "count", 0&
                rows.Add key, item
            End If
            Set item = rows(key)
            item("count") = item("count") + 1
        End If
SkipItem:
    Next
End Sub

Private Function ReadPart(ByVal model As Object, ByVal config As String) As Object
    Dim configProps As Object, fileProps As Object, item As Object, field As Variant
    Dim raw As String, resolved As String, evaluated As Boolean, linked As Boolean, status As Long
    Set item = CreateObject("Scripting.Dictionary")
    Set configProps = model.Extension.CustomPropertyManager(config)
    Set fileProps = model.Extension.CustomPropertyManager("")
    For Each field In Split("零件类型 零件名 图号 规格/型号 品牌 供应商 单位 备注 存货类型 物料大类 物料小类 采购链接 所属单元 重量")
        status = configProps.Get6(CStr(field), False, raw, resolved, evaluated, linked)
        If status = 1 Then status = fileProps.Get6(CStr(field), False, raw, resolved, evaluated, linked)
        If status = 1 Then
            item.Add field, Empty
        ElseIf status <> 2 Or Not evaluated Then
            Err.Raise 5, , model.GetTitle & " 无法求值 " & field & "，请重建后再试。"
        Else
            item.Add field, Trim$(resolved)
        End If
    Next
    Set ReadPart = item
End Function

Private Sub WritePlan(ByVal rows As Object, ByVal template As String, ByVal output As String, ByRef missing As Long)
    On Error GoTo Failed
    Dim xl As Object, book As Object, sheet As Object, fs As Object, item As Object
    Dim a() As Variant, b() As Variant, key As Variant, title As Variant, expected As Variant
    Dim i As Long, last As Long, finish As Long, reason As String
    Set fs = CreateObject("Scripting.FileSystemObject")
    ReDim a(1 To rows.Count, 1 To 10)
    ReDim b(1 To rows.Count, 1 To 5)
    For Each key In rows.Keys
        Set item = rows(key)
        i = i + 1
        a(i, 1) = i
        a(i, 2) = item("存货类型")
        a(i, 3) = item("物料大类")
        a(i, 4) = item("物料小类")
        a(i, 5) = item("零件名")
        If Len(a(i, 5)) = 0 Then a(i, 5) = fs.GetBaseName(item("sourcePath"))
        a(i, 6) = item("图号")
        If Len(a(i, 6)) = 0 Or (item("零件类型") = "外购件" And Len(item("规格/型号")) > 0) Then a(i, 6) = item("规格/型号")
        If Len(item("零件名")) = 0 Or Len(a(i, 6)) = 0 Then missing = missing + 1
        a(i, 7) = item("品牌")
        a(i, 8) = item("供应商")
        a(i, 9) = item("count")
        a(i, 10) = item("单位")
        b(i, 1) = item("备注")
        b(i, 2) = item("采购链接")
        b(i, 3) = item("config")
        If Len(item("重量")) > 0 Then
            If Not IsNumeric(item("重量")) Then Err.Raise 5, , a(i, 5) & " 重量应填写纯数字或留空。"
            b(i, 4) = CDbl(item("重量"))
        End If
        b(i, 5) = item("所属单元")
    Next

    Set xl = CreateObject("Excel.Application")
    xl.DisplayAlerts = False
    xl.EnableEvents = False
    xl.AutomationSecurity = 3
    Set book = xl.Workbooks.Open(template, 0, True)
    Set sheet = book.Worksheets("气动元器件")
    expected = Split("序号 存货类型 物料大类 物料小类 名称 规格型号/图号 品牌 默认供应商 数量 单位 单价 价格 备注1 采购链接 备注3 重量 所属单元")
    With sheet
        title = .Range("A2:Q2").Value2
        For i = 0 To UBound(expected)
            If title(1, i + 1) <> expected(i) Then Err.Raise 5, , "请核对采购表表头 " & expected(i)
        Next
        If .Range("L40").Formula <> "=SUM(L4:L39)" Or .Range("AD1").Formula <> "=SUM(AD4:AD302)" _
            Or .Range("AD2").Value2 <> "采购金额（含税）" Then Err.Raise 5, , "采购模板合计位置已变更。"
        last = rows.Count + 3
        finish = IIf(last > 500, last, 500)
        .Range("L39").Copy .Range("L40")
        .Range("L1").Formula = "=SUM(L4:L" & finish & ")"
        .Range("AD1").Formula = "=SUM(AD4:AD" & finish & ")"
        If last > 500 Then .Range("A500:AW500").Copy .Range("A501:AW" & last)
        .Range("B4:H" & last & ",J4:J" & last & ",M4:O" & last & ",Q4:Q" & last).NumberFormat = "@"
        .Range("A4:J" & last).Value2 = a
        .Range("M4:Q" & last).Value2 = b
        If Not (.Range("A4:J" & last).HasFormula = False And .Range("M4:Q" & last).HasFormula = False) _
            Or IsNull(.Range("A4:J" & last).HasFormula) Or IsNull(.Range("M4:Q" & last).HasFormula) Then Err.Raise 5, , "物料数据中出现公式。"
        .Columns("B").ColumnWidth = 16
        .Columns("C").ColumnWidth = 22
        .Columns("O").ColumnWidth = 18
        .Columns("Q").ColumnWidth = 16
        .Range("B4:H" & last & ",M4:Q" & last).WrapText = True
        .Range("A4:Q" & last).EntireRow.AutoFit
        .Calculate
    End With
    If fs.FileExists(output) Then Err.Raise 58, , "输出文件已经存在。"
    book.SaveCopyAs output
CleanUp:
    On Error Resume Next
    If Not book Is Nothing Then book.Close False
    If Not xl Is Nothing Then xl.Quit
    On Error GoTo 0
    If Len(reason) > 0 Then Err.Raise 5, , reason
    Exit Sub
Failed:
    reason = Err.Description
    Resume CleanUp
End Sub
