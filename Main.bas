Attribute VB_Name = "Main"
Option Explicit

'===============================================================================
' МОДУЛЬ: Main
' Описание: Главные процедуры генерации заявок
' Версия: 2.0 - улучшенная структура и обработка ошибок
'===============================================================================

'-------------------------------------------------------------------------------
' Генерация форм заявок для всех активных шаблонов (кроме ОХ)
'-------------------------------------------------------------------------------
Public Sub GenerateForms()
    Dim stateManager As New ApplicationStateManager
    Dim progress As New ProgressBar
    
    On Error GoTo ErrorHandler
    
    stateManager.BeginOptimization
    Logger.LogInfo "Начало генерации форм", "Main.GenerateForms"
    
    Dim ctx As New Context
    Dim tmplSettings As New Template
    Dim templateMgr As New TemplateManager
    
    ' Подсчитываем активные шаблоны
    Dim totalTemplates As Long
    totalTemplates = CountActiveTemplates(ctx, TemplateStandard)
    
    If totalTemplates = 0 Then
        MsgBox "Не найдено активных шаблонов!", vbInformation
        GoTo CleanUp
    End If
    
    progress.Initialize totalTemplates, "Генерация форм"
    
    Dim templateRow As Range
    Dim processedCount As Long
    
    For Each templateRow In ctx.Templates.DataBodyRange.Rows
        tmplSettings.Bind templateRow.Row, templateRow
        
        If Not tmplSettings.IsActive Then GoTo NextTemplate
        If IsOHTemplate(tmplSettings.FilePath) Then GoTo NextTemplate
        
        processedCount = processedCount + 1
        progress.UpdateCaption "Шаблон " & processedCount, tmplSettings.FilePath
        
        ProcessTemplateCustomers ctx, tmplSettings, templateMgr, progress
        progress.Increment
        
NextTemplate:
    Next templateRow
    
    progress.Complete "Обработано: " & processedCount
    
CleanUp:
    templateMgr.CloseAll
    stateManager.EndOptimization
    Exit Sub
    
ErrorHandler:
    Logger.LogException "Main.GenerateForms"
    MsgBox "Ошибка: " & Err.Description, vbCritical
    Resume CleanUp
End Sub

'-------------------------------------------------------------------------------
' Копирование продуктов во все активные шаблоны
'-------------------------------------------------------------------------------
Public Sub CopyProductsToTemplates()
    Dim stateManager As New ApplicationStateManager
    Dim progress As New ProgressBar
    
    On Error GoTo ErrorHandler
    
    stateManager.BeginOptimization
    
    Dim ctx As New Context
    Dim tmplSettings As New Template
    Dim templateMgr As New TemplateManager
    
    progress.Initialize ctx.Templates.DataBodyRange.Rows.Count, "Копирование продуктов"
    
    Dim templateRow As Range
    Dim rowIndex As Long
    
    For Each templateRow In ctx.Templates.DataBodyRange.Rows
        tmplSettings.Bind templateRow.Row, templateRow
        rowIndex = rowIndex + 1
        
        Utils.SetStatusColor ctx.RangeTemplates.Cells(rowIndex, 1), StatusDefault
        
        If tmplSettings.IsActive Then
            Utils.SetStatusColor ctx.RangeTemplates.Cells(rowIndex, 1), StatusProcessing
            CopyProductsToSingleTemplate ctx, tmplSettings, templateMgr.GetWorkbook(tmplSettings)
            Utils.SetStatusColor ctx.RangeTemplates.Cells(rowIndex, 1), StatusComplete
        End If
        
        progress.Increment
    Next templateRow
    
    progress.Complete "Готово"
    
CleanUp:
    templateMgr.CloseAll
    stateManager.EndOptimization
    Exit Sub
    
ErrorHandler:
    Logger.LogException "Main.CopyProductsToTemplates"
    Resume CleanUp
End Sub

'===============================================================================
' ПРИВАТНЫЕ МЕТОДЫ
'===============================================================================

Private Sub ProcessTemplateCustomers(ByVal ctx As Context, ByVal tmplSettings As Template, _
                                     ByVal templateMgr As TemplateManager, ByVal progress As ProgressBar)
    On Error GoTo ErrorHandler
    
    Dim templateWb As Workbook
    Set templateWb = templateMgr.GetWorkbook(tmplSettings)
    
    Dim customers As Range
    Set customers = tmplSettings.Customers
    If customers Is Nothing Then Exit Sub
    
    Dim customer As Range
    Dim customerNum As Long
    
    For Each customer In customers.Rows
        If customer.Row = 1 Then GoTo NextCustomer
        
        customerNum = customerNum + 1
        If customerNum > Constants.DEBUG_CUSTOMERS_LIMIT Then Exit For
        
        progress.SubCaption = "Клиент " & customerNum
        ProcessSingleCustomer ctx, tmplSettings, templateWb, customer
        
NextCustomer:
    Next customer
    Exit Sub
    
ErrorHandler:
    Logger.LogException "ProcessTemplateCustomers"
End Sub

Private Sub ProcessSingleCustomer(ByVal ctx As Context, ByVal tmplSettings As Template, _
                                  ByVal templateWb As Workbook, ByVal customer As Range)
    On Error GoTo ErrorHandler
    
    Dim outputDir As String
    outputDir = BuildOutputPath(ctx, tmplSettings)
    
    If Not FileSystemUtils.CreateFolders(outputDir) Then Exit Sub
    
    WriteCustomerData ctx, templateWb, customer.Value2
    
    Dim loReceivers As ListObject
    Set loReceivers = WriteReceiversData(ctx, templateWb, _
        Format(customer.Cells(1, 1), "0000000"), tmplSettings.Clusters)
    
    If Not loReceivers Is Nothing Then
        WriteFeedersData ctx, templateWb, Utils.UniqueColumn(loReceivers, Constants.LS_RECEIVERS_ID)
    End If
    
    Dim filePath As String
    filePath = outputDir & "Заявка на " & Format(ctx.PriceDate, "mmmm yyyy") & " " & _
               customer.Value2(1, 2) & " " & customer.Value2(1, 11) & ".xlsx"
    
    templateWb.SaveCopyAs filePath
    Exit Sub
    
ErrorHandler:
    Logger.LogException "ProcessSingleCustomer"
End Sub

Private Sub CopyProductsToSingleTemplate(ByVal ctx As Context, ByVal tmplSettings As Template, _
                                         ByVal templateWb As Workbook)
    On Error GoTo ErrorHandler
    
    If tmplSettings.IsNTMK Then WriteProductsToSheet ctx, templateWb, tmplSettings, Constants.WS_PRODUCTS_NTMK
    If tmplSettings.IsNKMK Then WriteProductsToSheet ctx, templateWb, tmplSettings, Constants.WS_PRODUCTS_NKMK
    If tmplSettings.IsZCMK Then WriteProductsToSheet ctx, templateWb, tmplSettings, Constants.WS_PRODUCTS_ZCMK
    
    templateWb.Save
    Exit Sub
    
ErrorHandler:
    Logger.LogException "CopyProductsToSingleTemplate"
End Sub

Private Sub WriteProductsToSheet(ByVal ctx As Context, ByVal templateWb As Workbook, _
                                 ByVal tmplSettings As Template, ByVal companySheetName As String)
    On Error Resume Next
    
    Dim wsDestination As Worksheet
    Set wsDestination = templateWb.Sheets(GetDestinationSheetName(companySheetName))
    If wsDestination Is Nothing Then Exit Sub
    
    On Error GoTo 0
    
    tmplSettings.SetCompanyContext companySheetName
    
    Dim sourceRange As Range
    Set sourceRange = GetProductSourceRange(ctx, tmplSettings, companySheetName)
    
    wsDestination.Cells.ClearContents
    
    If Not sourceRange Is Nothing Then
        sourceRange.Copy
        wsDestination.Range("A1").PasteSpecial xlPasteValues
        Application.CutCopyMode = False
        wsDestination.Range("I:N").ClearContents
    End If
End Sub

Private Function GetProductSourceRange(ByVal ctx As Context, ByVal tmplSettings As Template, _
                                       ByVal companySheetName As String) As Range
    Select Case companySheetName
        Case Constants.WS_PRODUCTS_NTMK
            Set GetProductSourceRange = ctx.ProductsNTMK(tmplSettings.IsRF, tmplSettings.IsSNG, _
                tmplSettings.IsBuilding, tmplSettings.IsProm, tmplSettings.IsTransport, tmplSettings.IsMetiz)
        Case Constants.WS_PRODUCTS_NKMK
            Set GetProductSourceRange = ctx.ProductsNKMK(tmplSettings.IsRF, tmplSettings.IsSNG, _
                tmplSettings.IsBuilding, tmplSettings.IsProm, tmplSettings.IsTransport, tmplSettings.IsMetiz)
        Case Constants.WS_PRODUCTS_ZCMK
            Set GetProductSourceRange = ctx.ProductsZCMK(tmplSettings.IsRF, tmplSettings.IsSNG, _
                tmplSettings.IsBuilding, tmplSettings.IsProm, tmplSettings.IsTransport, tmplSettings.IsMetiz)
    End Select
End Function

Private Function GetDestinationSheetName(ByVal companySheetName As String) As String
    Select Case companySheetName
        Case Constants.WS_PRODUCTS_NTMK: GetDestinationSheetName = "НТМК"
        Case Constants.WS_PRODUCTS_NKMK: GetDestinationSheetName = "НКМК"
        Case Constants.WS_PRODUCTS_ZCMK: GetDestinationSheetName = "ЗСМК"
    End Select
End Function

Private Function BuildOutputPath(ByVal ctx As Context, ByVal tmplSettings As Template) As String
    BuildOutputPath = FileSystemUtils.EnsureTrailingSlash( _
        ctx.OutputDirectory & Format(ctx.PriceDate, "yyyy mm mmmm") & "\" & tmplSettings.OutputDirectory)
End Function

Private Sub WriteCustomerData(ByVal ctx As Context, ByVal templateWb As Workbook, ByVal customerData As Variant)
    Dim rCustomer As Range
    Set rCustomer = templateWb.Sheets(Constants.WS_CUSTOMER).Cells
    
    rCustomer(1, 2) = customerData(1, 1): rCustomer(2, 2) = customerData(1, 2)
    rCustomer(3, 2) = customerData(1, 3): rCustomer(4, 2) = customerData(1, 4)
    rCustomer(5, 2) = customerData(1, 6): rCustomer(10, 2) = customerData(1, 11)
    rCustomer(2, 5) = customerData(1, 15)
    rCustomer(5, 5) = customerData(1, 9): rCustomer(5, 6) = customerData(1, 10)
    rCustomer(6, 5) = customerData(1, 7): rCustomer(6, 6) = customerData(1, 8)
    rCustomer(13, 5) = customerData(1, 12): rCustomer(14, 5) = customerData(1, 13)
    rCustomer(15, 5) = customerData(1, 14)
    rCustomer(9, 5) = ctx.PriceDate: rCustomer(10, 5) = ctx.PriceDate
    
    Dim safekeepers As Range
    Set safekeepers = ctx.GetSafekeepers(CStr(customerData(1, 1)))
    If Not safekeepers Is Nothing Then Utils.CopyValues safekeepers, rCustomer(2, 11)
End Sub

Private Function WriteReceiversData(ByVal ctx As Context, ByVal templateWb As Workbook, _
                                    ByVal customerId As String, ByVal Clusters As Variant) As ListObject
    On Error GoTo ErrorHandler
    
    Dim wsReceivers As Worksheet
    Set wsReceivers = templateWb.Sheets(Constants.WS_RECEIVERS)
    
    Dim loReceivers As ListObject
    Set loReceivers = wsReceivers.ListObjects(1)
    
    Utils.SafeClear loReceivers.DataBodyRange
    
    Dim rowIdx As Long: rowIdx = 2
    Dim cluster As Variant
    
    For Each cluster In Clusters
        Dim sourceData As Range
        Set sourceData = ctx.GetReceivers(customerId, CStr(cluster))
        If Not sourceData Is Nothing Then
            Utils.CopyValues sourceData, wsReceivers.Cells(rowIdx, 1)
            rowIdx = rowIdx + sourceData.Rows.Count
        End If
    Next cluster
    
    If rowIdx = 2 Then rowIdx = 3
    loReceivers.Resize Range(wsReceivers.Cells(1, 1), wsReceivers.Cells(rowIdx - 1, loReceivers.ListColumns.Count))
    
    Set WriteReceiversData = loReceivers
    Exit Function
    
ErrorHandler:
    Set WriteReceiversData = Nothing
End Function

Private Sub WriteFeedersData(ByVal ctx As Context, ByVal templateWb As Workbook, ByVal Receivers As Variant)
    On Error GoTo ErrorHandler
    
    Dim wsFeeders As Worksheet
    Set wsFeeders = templateWb.Sheets(Constants.WS_FEEDERS)
    
    Dim loFeeders As ListObject
    Set loFeeders = wsFeeders.ListObjects(1)
    
    Utils.SafeClear loFeeders.DataBodyRange
    
    Dim rowIdx As Long: rowIdx = 2
    Dim receiver As Variant
    
    For Each receiver In Receivers
        Dim sourceData As Range
        Set sourceData = ctx.GetFeeders(Right(CStr(receiver), 7))
        If Not sourceData Is Nothing Then
            Utils.CopyValues sourceData, wsFeeders.Cells(rowIdx, 1)
            rowIdx = rowIdx + sourceData.Rows.Count
        End If
    Next receiver
    
    If rowIdx = 2 Then rowIdx = 3
    loFeeders.Resize Range(wsFeeders.Cells(1, 1), wsFeeders.Cells(rowIdx - 1, loFeeders.ListColumns.Count))
    Utils.SortByColumn loFeeders, loFeeders.ListColumns(1).Name, True
    Exit Sub
    
ErrorHandler:
End Sub

Private Function CountActiveTemplates(ByVal ctx As Context, ByVal templateType As TemplateType) As Long
    Dim count As Long
    Dim tmplSettings As New Template
    Dim templateRow As Range
    
    For Each templateRow In ctx.Templates.DataBodyRange.Rows
        tmplSettings.Bind templateRow.Row, templateRow
        If tmplSettings.IsActive Then
            If templateType = TemplateStandard And Not IsOHTemplate(tmplSettings.FilePath) Then count = count + 1
            If templateType = TemplateOH And IsOHTemplate(tmplSettings.FilePath) Then count = count + 1
        End If
    Next templateRow
    
    CountActiveTemplates = count
End Function

Private Function IsOHTemplate(ByVal FilePath As String) As Boolean
    IsOHTemplate = InStr(1, FilePath, "Шаблон", vbTextCompare) > 0 And InStr(1, FilePath, "ОХ", vbTextCompare) > 0
End Function
