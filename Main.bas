Attribute VB_Name = "Main"
Option Explicit

'===============================================================================
' МОДУЛЬ: Main
' Описание: Главные процедуры генерации заявок
'===============================================================================

'-------------------------------------------------------------------------------
' Генерация форм заявок для всех активных шаблонов
'-------------------------------------------------------------------------------
Public Sub GenerateForms()
    Dim stateManager As New ApplicationStateManager
    
    On Error GoTo ErrorHandler
    
    stateManager.SaveApplicationState
    stateManager.DisableApplicationFeatures
    
    Dim ctx As New Context
    Dim tmplSettings As New template
    Dim templateMgr As New TemplateManager
    Dim progress As New progressBar
    
    Dim templateRow As Range
    For Each templateRow In ctx.Templates.DataBodyRange.Rows
        
        tmplSettings.Bind templateRow.row, templateRow
        
        If Not tmplSettings.IsActive Then GoTo NextTemplate
        
        If tmplSettings.filePath Like "*Шаблон*ОХ*" Then GoTo NextTemplate
        
        progress.Initialize tmplSettings.Customers.Rows.count, _
            "Шаблон в строке #" & templateRow.row
        
        Dim customer As Range
        For Each customer In tmplSettings.Customers.Rows
            
            If customer.row > Constants.DEBUG_CUSTOMERS_LIMIT Then Exit For
            Debug.Print customer.Cells(customer.row, 2).value
            ' Пропускаем заголовок
            If customer.row > 1 Then
                ProcessCustomer ctx, tmplSettings, templateMgr.GetWorkbook(tmplSettings), customer
            End If
            
            progress.Increment
        Next customer
           
NextTemplate:
    Next templateRow
    
Finally:
    templateMgr.CloseAll
    stateManager.RestoreApplicationState
    Exit Sub
    
ErrorHandler:
    Debug.Print "GenerateForms Error: " & Err.Description & " at line " & Erl
    Resume Finally
End Sub

'-------------------------------------------------------------------------------
' Копирование продуктов во все активные шаблоны
'-------------------------------------------------------------------------------
Public Sub CopyProductsToTemplates()
    Dim stateManager As New ApplicationStateManager
    
    On Error GoTo ErrorHandler
    
    stateManager.SaveApplicationState
    stateManager.DisableApplicationFeatures
    
    Dim ctx As New Context
    Dim tmplSettings As New template
    Dim templateMgr As New TemplateManager
    Dim progress As New progressBar
    
    Dim templateRow As Range
    Dim rowIndex As Long
    rowIndex = 0
    
    For Each templateRow In ctx.Templates.DataBodyRange.Rows
        tmplSettings.Bind templateRow.row, templateRow
        rowIndex = rowIndex + 1
        
        RangeUtils.SetStatusColor ctx.RangeTemplates.Cells(rowIndex, 1), StatusDefault
        
        If Not tmplSettings.IsActive Then GoTo NextTemplate
        
        progress.Initialize 3, "Шаблон #" & templateRow.row
        RangeUtils.SetStatusColor ctx.RangeTemplates.Cells(rowIndex, 1), StatusProcessing
        
        CopyProductsToSingleTemplate ctx, tmplSettings, templateMgr.GetWorkbook(tmplSettings)
        
        progress.Increment
        RangeUtils.SetStatusColor ctx.RangeTemplates.Cells(rowIndex, 1), StatusComplete
        
NextTemplate:
    Next templateRow
    
Finally:
    templateMgr.CloseAll
    stateManager.RestoreApplicationState
    Exit Sub
    
ErrorHandler:
    Debug.Print "CopyProductsToTemplates Error: " & Err.Description & " at line " & Erl
    Resume Finally
End Sub

'-------------------------------------------------------------------------------
' Копирование продуктов в один шаблон
'-------------------------------------------------------------------------------
Private Sub CopyProductsToSingleTemplate(ByVal ctx As Context, _
                                         ByVal tmplSettings As template, _
                                         ByVal templateWb As Workbook)
    On Error GoTo ErrorHandler
    
    If tmplSettings.IsNTMK Then
        WriteProductsToSheet ctx, templateWb, tmplSettings, Constants.WS_PRODUCTS_NTMK
    End If
    
    If tmplSettings.IsNKMK Then
        WriteProductsToSheet ctx, templateWb, tmplSettings, Constants.WS_PRODUCTS_NKMK
    End If
    
    If tmplSettings.IsZCMK Then
        WriteProductsToSheet ctx, templateWb, tmplSettings, Constants.WS_PRODUCTS_ZCMK
    End If
    
    templateWb.Save
    Exit Sub
    
ErrorHandler:
    Debug.Print "CopyProductsToSingleTemplate Error: " & Err.Description & _
                ", Template: " & templateWb.Name
End Sub

'-------------------------------------------------------------------------------
' Запись продуктов на лист шаблона
'-------------------------------------------------------------------------------
Private Sub WriteProductsToSheet(ByVal ctx As Context, _
                                 ByVal templateWb As Workbook, _
                                 ByVal tmplSettings As template, _
                                 ByVal companySheetName As String)
    
    On Error GoTo SheetNotFound
    
    Dim destSheetName As String
    destSheetName = GetDestinationSheetName(companySheetName)
    
    Dim wsDestination As Worksheet
    Set wsDestination = templateWb.sheets(destSheetName)
    
    On Error GoTo ErrorHandler
    
    ' Устанавливаем контекст компании для фильтров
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
    
    Exit Sub
    
SheetNotFound:
    MsgBox "Лист " & destSheetName & " не найден в " & templateWb.Name, vbExclamation
    Exit Sub
    
ErrorHandler:
    Debug.Print "WriteProductsToSheet Error: " & Err.Description & " at line " & Erl
End Sub

'-------------------------------------------------------------------------------
' Получение исходного диапазона продуктов
'-------------------------------------------------------------------------------
Private Function GetProductSourceRange(ByVal ctx As Context, _
                                       ByVal tmplSettings As template, _
                                       ByVal companySheetName As String) As Range
    
    Select Case companySheetName
        Case Constants.WS_PRODUCTS_NTMK
            Set GetProductSourceRange = ctx.ProductsNTMK( _
                tmplSettings.IsRF, tmplSettings.IsSNG, tmplSettings.IsBuilding, _
                tmplSettings.IsProm, tmplSettings.IsTransport, tmplSettings.IsMetiz)
                
        Case Constants.WS_PRODUCTS_NKMK
            Set GetProductSourceRange = ctx.ProductsNKMK( _
                tmplSettings.IsRF, tmplSettings.IsSNG, tmplSettings.IsBuilding, _
                tmplSettings.IsProm, tmplSettings.IsTransport, tmplSettings.IsMetiz)
                
        Case Constants.WS_PRODUCTS_ZCMK
            Set GetProductSourceRange = ctx.ProductsZCMK( _
                tmplSettings.IsRF, tmplSettings.IsSNG, tmplSettings.IsBuilding, _
                tmplSettings.IsProm, tmplSettings.IsTransport, tmplSettings.IsMetiz)
                
        Case Else
            Set GetProductSourceRange = Nothing
    End Select
End Function

'-------------------------------------------------------------------------------
' Получение имени целевого листа по компании
'-------------------------------------------------------------------------------
Private Function GetDestinationSheetName(ByVal companySheetName As String) As String
    Select Case companySheetName
        Case Constants.WS_PRODUCTS_NTMK: GetDestinationSheetName = "НТМК"
        Case Constants.WS_PRODUCTS_NKMK: GetDestinationSheetName = "НКМК"
        Case Constants.WS_PRODUCTS_ZCMK: GetDestinationSheetName = "ЗСМК"
        Case Else: GetDestinationSheetName = ""
    End Select
End Function

'-------------------------------------------------------------------------------
' Обработка одного клиента - генерация формы
'-------------------------------------------------------------------------------
Private Sub ProcessCustomer(ByVal ctx As Context, _
                            ByVal tmplSettings As template, _
                            ByVal templateWb As Workbook, _
                            ByVal customer As Range)
    On Error GoTo ErrorHandler
    
    Dim outputDir As String
    outputDir = BuildOutputPath(ctx, tmplSettings)
    
    If Not FileSystemUtils.CreateFolders(outputDir) Then Exit Sub
    
    ' Заполняем данные клиента
    WriteCustomerData ctx, templateWb, customer.Value2
    
    ' Заполняем грузополучателей
    Dim loReceivers As ListObject
    Set loReceivers = WriteReceiversData(ctx, templateWb, _
        Format(customer.Cells(1, 1), "0000000"), tmplSettings.Clusters)
    
    ' Заполняем подъездные пути
    WriteFeedersData ctx, templateWb, _
        ListObjectUtils.UniqueColumn(loReceivers, Constants.LS_RECEIVERS_ID)
    
    ' Формируем имя файла и сохраняем
    Dim period As String
    period = Format(ctx.PriceDate, "mmmm yyyy")
    
    Dim filePath As String
    filePath = outputDir & "Заявка на " & period & " " & _
               customer.Value2(1, 2) & " " & customer.Value2(1, 11) & ".xlsx"
    
    templateWb.SaveCopyAs filePath
    Exit Sub
    
ErrorHandler:
    Debug.Print "ProcessCustomer Error: " & Err.Description & _
                ", Customer: " & customer.Value2(1, 1)
End Sub

'-------------------------------------------------------------------------------
' Формирование пути для сохранения
'-------------------------------------------------------------------------------
Private Function BuildOutputPath(ByVal ctx As Context, _
                                 ByVal tmplSettings As template) As String
    
    Dim basePath As String
    basePath = ctx.OutputDirectory & Format(ctx.PriceDate, "yyyy mm mmmm") & "\"
    basePath = basePath & tmplSettings.OutputDirectory
    
    BuildOutputPath = FileSystemUtils.EnsureTrailingSlash(basePath)
End Function

'-------------------------------------------------------------------------------
' Запись данных клиента в шаблон
'-------------------------------------------------------------------------------
Private Sub WriteCustomerData(ByVal ctx As Context, _
                              ByVal templateWb As Workbook, _
                              ByVal customerData As Variant)
    
    Dim rCustomer As Range
    Set rCustomer = templateWb.sheets(Constants.WS_CUSTOMER).Cells
    
    ' Основные данные
    rCustomer(1, 2) = customerData(1, 1)    ' код дебитора
    rCustomer(2, 2) = customerData(1, 2)    ' наименование
    rCustomer(3, 2) = customerData(1, 3)    ' ИНН
    rCustomer(4, 2) = customerData(1, 4)    ' ОКПО
    rCustomer(5, 2) = customerData(1, 6)    ' Юр адрес
    rCustomer(10, 2) = customerData(1, 11)  ' Договор
    
    ' Контакты
    rCustomer(2, 5) = customerData(1, 15)   ' канал сбыта
    rCustomer(5, 5) = customerData(1, 9)    ' подписант код
    rCustomer(5, 6) = customerData(1, 10)   ' подписант ФИО
    rCustomer(6, 5) = customerData(1, 7)    ' ответственный код
    rCustomer(6, 6) = customerData(1, 8)    ' ответственный ФИО
    
    ' Условия
    rCustomer(13, 5) = customerData(1, 12)  ' инкотермс
    rCustomer(14, 5) = customerData(1, 13)  ' условие платежа
    rCustomer(15, 5) = customerData(1, 14)  ' валюта
    
    ' Даты
    rCustomer(9, 5) = ctx.PriceDate
    rCustomer(10, 5) = ctx.PriceDate
    
    ' Хранители
    Dim safekeepers As Range
    Set safekeepers = ctx.GetSafekeepers(CStr(customerData(1, 1)))
    
    If Not safekeepers Is Nothing Then
        RangeUtils.CopyValues safekeepers, rCustomer(2, 11)
    End If
End Sub

'-------------------------------------------------------------------------------
' Запись грузополучателей
'-------------------------------------------------------------------------------
Private Function WriteReceiversData(ByVal ctx As Context, _
                                    ByVal templateWb As Workbook, _
                                    ByVal customerId As String, _
                                    ByVal Clusters As Variant) As ListObject
    
    On Error GoTo ErrorHandler
    
    Dim wsReceivers As Worksheet
    Set wsReceivers = templateWb.sheets(Constants.WS_RECEIVERS)
    
    Dim loReceivers As ListObject
    Set loReceivers = wsReceivers.ListObjects(1)
    
    ' Очищаем существующие данные
    RangeUtils.SafeClear loReceivers.DataBodyRange
    
    Dim rowIdx As Long
    rowIdx = 2
    
    Dim cluster As Variant
    For Each cluster In Clusters
        Dim sourceData As Range
        Set sourceData = ctx.GetReceivers(customerId, CStr(cluster))
        
        If Not sourceData Is Nothing Then
            RangeUtils.CopyValues sourceData, wsReceivers.Cells(rowIdx, 1)
            rowIdx = rowIdx + sourceData.Rows.count
        End If
    Next cluster
    
    ' Изменяем размер таблицы
    If rowIdx = 2 Then rowIdx = 3
    loReceivers.Resize Range(wsReceivers.Cells(1, 1), _
                            wsReceivers.Cells(rowIdx - 1, loReceivers.ListColumns.count))
    
    Set WriteReceiversData = loReceivers
    Exit Function
    
ErrorHandler:
    Debug.Print "WriteReceiversData Error: " & Err.Description & " at line " & Erl
    Set WriteReceiversData = Nothing
End Function

'-------------------------------------------------------------------------------
' Запись подъездных путей
'-------------------------------------------------------------------------------
Private Sub WriteFeedersData(ByVal ctx As Context, _
                             ByVal templateWb As Workbook, _
                             ByVal Receivers As Variant)
    On Error GoTo ErrorHandler
    
    Dim wsFeeders As Worksheet
    Set wsFeeders = templateWb.sheets(Constants.WS_FEEDERS)
    
    Dim loFeeders As ListObject
    Set loFeeders = wsFeeders.ListObjects(1)
    
    RangeUtils.SafeClear loFeeders.DataBodyRange
    
    Dim rowIdx As Long
    rowIdx = 2
    
    Dim receiver As Variant
    For Each receiver In Receivers
        Dim sourceData As Range
        Set sourceData = ctx.GetFeeders(Right(CStr(receiver), 7))
        
        If Not sourceData Is Nothing Then
            RangeUtils.CopyValues sourceData, wsFeeders.Cells(rowIdx, 1)
            rowIdx = rowIdx + sourceData.Rows.count
        End If
    Next receiver
    
    ' Изменяем размер и сортируем
    If rowIdx = 2 Then rowIdx = 3
    loFeeders.Resize Range(wsFeeders.Cells(1, 1), _
                          wsFeeders.Cells(rowIdx - 1, loFeeders.ListColumns.count))
    
    ListObjectUtils.SortByColumn loFeeders, loFeeders.ListColumns(1).Name, True
    Exit Sub
    
ErrorHandler:
    Debug.Print "WriteFeedersData Error: " & Err.Description & " at line " & Erl
End Sub

'-------------------------------------------------------------------------------
' Очистка пробелов в данных (утилита)
'-------------------------------------------------------------------------------
Public Sub TrimAllData()
    Dim stateManager As New ApplicationStateManager
    
    On Error GoTo ErrorHandler
    
    stateManager.SaveApplicationState
    stateManager.DisableApplicationFeatures
    
    Dim progress As New progressBar
    progress.Initialize ActiveWorkbook.sheets.count, "Очистка данных"
    
    Dim ws As Worksheet
    For Each ws In ActiveWorkbook.sheets
        progress.caption = ws.Name & " " & ws.UsedRange.Address
        
        Dim cell As Range
        For Each cell In ws.UsedRange
            If Not cell.HasFormula Then
                cell.Value2 = Trim(cell.Value2)
            End If
        Next cell
        
        progress.Increment
    Next ws
    
Finally:
    stateManager.RestoreApplicationState
    Exit Sub
    
ErrorHandler:
    Debug.Print "TrimAllData Error: " & Err.Description & " at line " & Erl
    Resume Finally
End Sub
