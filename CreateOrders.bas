Attribute VB_Name = "CreateOrders"
Option Explicit

'===============================================================================
' МОДУЛЬ: CreateOrders
' Описание: Автоматизация генерации заявок ОХ из Excel
' Версия: 4.0 - использует общие компоненты, без дублирования
'===============================================================================

Private Const MODULE_NAME As String = "CreateOrders"

' Типы данных для заказчика
Private Type CustomerInfo
    Code As String
    Name As String
    INN As String
    OKPO As String
    Address As String
    Contract As String
    SalesChannel As String
    OrderNumber As String
    ResponsibleCode As String
    ResponsibleName As String
    SignerCode As String
    SignerName As String
    Incoterms As String
    PaymentTerms As String
    Currency As String
End Type

' Ссылки на листы
Private Type WorksheetRefs
    CommonData As Worksheet
    Customers As Worksheet
    Recipients As Worksheet
    Senders As Worksheet
End Type

'===============================================================================
' ГЛАВНАЯ ПРОЦЕДУРА
'===============================================================================

'''
''' Генерация заявок ОХ
'''
Public Sub ГенерацияЗаявок()
    Dim stateManager As New ApplicationStateManager
    
    On Error GoTo ErrorHandler
    
    stateManager.SaveApplicationState
    stateManager.DisableApplicationFeatures
    
    ' Проверяем наличие основной книги
    If Not WorkbookUtils.IsWorkbookOpen(Constants.CO_MAIN_WORKBOOK) Then
        MsgBox "Рабочая книга '" & Constants.CO_MAIN_WORKBOOK & "' не открыта!", _
               vbExclamation, "Ошибка"
        GoTo CleanExit
    End If
    
    Dim wbMain As Workbook
    Set wbMain = Workbooks(Constants.CO_MAIN_WORKBOOK)
    
    Dim wsCommon As Worksheet
    Set wsCommon = WorkbookUtils.GetWorksheetSafe(wbMain, Constants.CO_SHEET_COMMON_DATA)
    
    If wsCommon Is Nothing Then
        MsgBox "Лист '" & Constants.CO_SHEET_COMMON_DATA & "' не найден!", _
               vbExclamation, "Ошибка"
        GoTo CleanExit
    End If
    
    ' Обрабатываем все заявки
    ProcessAllRequests wsCommon, wbMain
    
    MsgBox "Генерация заявок завершена успешно!", vbInformation, "Готово"
    
CleanExit:
    stateManager.RestoreApplicationState
    Exit Sub
    
ErrorHandler:
    Logger.LogException MODULE_NAME & ".ГенерацияЗаявок"
    MsgBox "Произошла ошибка: " & Err.Description, vbCritical, "Ошибка"
    Resume CleanExit
End Sub

'===============================================================================
' ОБРАБОТКА ЗАЯВОК
'===============================================================================

'''
''' Обрабатывает все заявки в таблице
'''
Private Sub ProcessAllRequests(ByVal wsCommon As Worksheet, ByVal wbMain As Workbook)
    Dim totalRequests As Long
    totalRequests = CountActiveRequests(wsCommon)
    
    If totalRequests = 0 Then
        MsgBox "Не найдено активных заявок для обработки!", vbInformation, "Информация"
        Exit Sub
    End If
    
    Dim progress As New ProgressBar
    progress.Initialize totalRequests, "Подготовка...", True, True, True
    
    Dim currentRow As Long
    Dim totalProcessed As Long
    
    currentRow = Constants.CO_DATA_START_ROW
    totalProcessed = 0
    
    Do While Not CellUtils.IsEmptyCell(wsCommon.Cells(currentRow, 1))
        
        ' Проверяем флаг обработки и фильтр ОХ
        If IsActiveOHRequest(wsCommon, currentRow) Then
            progress.UpdateCaption "Обработка строки " & currentRow
            
            If ProcessSingleRequest(wsCommon, wbMain, currentRow) Then
                totalProcessed = totalProcessed + 1
            End If
            
            progress.Increment
        End If
        
        currentRow = currentRow + 1
    Loop
    
    progress.Complete "Обработано заявок: " & totalProcessed
    Logger.LogInfo MODULE_NAME, "Total processed: " & totalProcessed
End Sub

'''
''' Проверяет, является ли строка активной заявкой ОХ
'''
Private Function IsActiveOHRequest(ByVal wsCommon As Worksheet, ByVal row As Long) As Boolean
    IsActiveOHRequest = (wsCommon.Cells(row, 1).Value = 1) And _
                        (wsCommon.Cells(row, 2).Value Like Constants.TEMPLATE_FILTER_OH)
End Function

'''
''' Подсчитывает количество активных заявок
'''
Private Function CountActiveRequests(ByVal wsCommon As Worksheet) As Long
    Dim currentRow As Long
    Dim count As Long
    
    currentRow = Constants.CO_DATA_START_ROW
    count = 0
    
    Do While Not CellUtils.IsEmptyCell(wsCommon.Cells(currentRow, 1))
        If IsActiveOHRequest(wsCommon, currentRow) Then
            count = count + 1
        End If
        currentRow = currentRow + 1
    Loop
    
    CountActiveRequests = count
End Function

'''
''' Обрабатывает одну заявку
'''
Private Function ProcessSingleRequest(ByVal wsCommon As Worksheet, _
                                       ByVal wbMain As Workbook, _
                                       ByVal requestRow As Long) As Boolean
    On Error GoTo ErrorHandler
    
    Dim sheets As WorksheetRefs
    
    ' Получаем ссылки на необходимые листы
    Set sheets.CommonData = wsCommon
    Set sheets.Customers = WorkbookUtils.GetWorksheetSafe(wbMain, _
        CStr(wsCommon.Cells(requestRow, 4).Value))
    Set sheets.Recipients = WorkbookUtils.GetWorksheetSafe(wbMain, _
        CStr(wsCommon.Cells(requestRow, 5).Value))
    Set sheets.Senders = WorkbookUtils.GetWorksheetSafe(wbMain, Constants.CO_SHEET_SENDERS)
    
    ' Проверяем наличие всех листов
    If Not ValidateWorksheets(sheets) Then
        Logger.LogWarning MODULE_NAME, "Missing sheets for row " & requestRow
        ProcessSingleRequest = False
        Exit Function
    End If
    
    ' Подсчитываем клиентов
    Dim customerCount As Long
    customerCount = CountCustomers(sheets.Customers)
    
    ' Обрабатываем всех заказчиков
    Dim customerRow As Long
    Dim customerNum As Long
    customerRow = Constants.CO_CUSTOMER_START_ROW
    customerNum = 0
    
    Do While Not CellUtils.IsEmptyCell(sheets.Customers.Cells(customerRow, 1))
        customerNum = customerNum + 1
        ProcessCustomerOrder sheets, requestRow, customerRow
        customerRow = customerRow + 1
    Loop
    
    ProcessSingleRequest = True
    Exit Function
    
ErrorHandler:
    Logger.LogException MODULE_NAME & ".ProcessSingleRequest", "Row: " & requestRow
    ProcessSingleRequest = False
End Function

'===============================================================================
' ОБРАБОТКА ДАННЫХ ЗАКАЗЧИКА
'===============================================================================

'''
''' Обрабатывает заказ для одного заказчика
'''
Private Sub ProcessCustomerOrder(ByRef sheets As WorksheetRefs, _
                                  ByVal requestRow As Long, _
                                  ByVal customerRow As Long)
    On Error GoTo ErrorHandler
    
    Dim orderPath As String
    orderPath = CStr(sheets.CommonData.Cells(requestRow, 2).Value)
    
    If Not FileSystemUtils.FileExists(orderPath) Then
        Logger.LogWarning MODULE_NAME, "Template not found: " & orderPath
        Exit Sub
    End If
    
    ' Открываем шаблон
    Dim wbOrder As Workbook
    Set wbOrder = WorkbookUtils.OpenWorkbookSafe(orderPath)
    If wbOrder Is Nothing Then Exit Sub
    
    ' Заполняем данные
    FillOrderData wbOrder, sheets, requestRow, customerRow
    
    ' Сохраняем и закрываем файл
    SaveAndCloseOrder wbOrder, sheets, requestRow, customerRow
    
    Exit Sub
    
ErrorHandler:
    Logger.LogException MODULE_NAME & ".ProcessCustomerOrder"
    If Not wbOrder Is Nothing Then
        wbOrder.Close saveChanges:=False
    End If
End Sub

'''
''' Заполняет все данные в заявке
'''
Private Sub FillOrderData(ByVal wbOrder As Workbook, _
                          ByRef sheets As WorksheetRefs, _
                          ByVal requestRow As Long, _
                          ByVal customerRow As Long)
    
    FillCustomerData wbOrder, sheets.Customers, customerRow, sheets.CommonData, requestRow
    FillRecipientsData wbOrder, sheets.Recipients, sheets.Customers, customerRow
    FillSendersData wbOrder, sheets.Senders, sheets.Customers, customerRow
End Sub

'''
''' Заполняет данные заказчика в заявке
'''
Private Sub FillCustomerData(ByVal wbOrder As Workbook, _
                             ByVal wsCustomers As Worksheet, _
                             ByVal customerRow As Long, _
                             ByVal wsCommon As Worksheet, _
                             ByVal requestRow As Long)
    
    Dim wsCustomerData As Worksheet
    Set wsCustomerData = WorkbookUtils.GetWorksheetSafe(wbOrder, Constants.CO_SHEET_CUSTOMER_DATA)
    
    If wsCustomerData Is Nothing Then Exit Sub
    
    ' Создаём объект с данными заказчика
    Dim customer As CustomerInfo
    customer = LoadCustomerInfo(wsCustomers, customerRow)
    
    ' Заполняем лист
    With wsCustomerData
        .Cells(1, 2).Value = customer.Code
        .Cells(2, 2).Value = customer.Name
        .Cells(3, 2).Value = customer.INN
        .Cells(4, 2).Value = customer.OKPO
        .Cells(5, 2).Value = customer.Address
        .Cells(10, 2).Value = customer.Contract
        
        .Cells(2, 5).Value = customer.SalesChannel
        .Cells(3, 5).Value = customer.OrderNumber
        
        .Cells(5, 5).Value = customer.SignerCode
        .Cells(5, 6).Value = customer.SignerName
        .Cells(6, 5).Value = customer.ResponsibleCode
        .Cells(6, 6).Value = customer.ResponsibleName
        
        .Cells(13, 5).Value = customer.Incoterms
        .Cells(14, 5).Value = customer.PaymentTerms
        .Cells(15, 5).Value = customer.Currency
        
        Dim orderDate As Date
        orderDate = CellUtils.SafeDateValue(wsCommon.Cells(2, 3))
        .Cells(9, 5).Value = orderDate
        .Cells(10, 5).Value = orderDate
        
        .Range("E9:E10").NumberFormat = "dd.mm.yyyy"
    End With
End Sub

'''
''' Загружает информацию о заказчике из строки
'''
Private Function LoadCustomerInfo(ByVal ws As Worksheet, ByVal row As Long) As CustomerInfo
    Dim info As CustomerInfo
    
    With info
        .Code = CellUtils.SafeCellValue(ws.Cells(row, 1))
        .Name = CellUtils.SafeCellValue(ws.Cells(row, 2))
        .INN = CellUtils.SafeCellValue(ws.Cells(row, 3))
        .OKPO = CellUtils.SafeCellValue(ws.Cells(row, 4))
        .Address = CellUtils.SafeCellValue(ws.Cells(row, 6))
        .Contract = CellUtils.SafeCellValue(ws.Cells(row, 11))
        .SalesChannel = CellUtils.SafeCellValue(ws.Cells(row, 15))
        .OrderNumber = CellUtils.SafeCellValue(ws.Cells(row, 16))
        .ResponsibleCode = CellUtils.SafeCellValue(ws.Cells(row, 7))
        .ResponsibleName = CellUtils.SafeCellValue(ws.Cells(row, 8))
        .SignerCode = CellUtils.SafeCellValue(ws.Cells(row, 9))
        .SignerName = CellUtils.SafeCellValue(ws.Cells(row, 10))
        .Incoterms = CellUtils.SafeCellValue(ws.Cells(row, 12))
        .PaymentTerms = CellUtils.SafeCellValue(ws.Cells(row, 13))
        .Currency = CellUtils.SafeCellValue(ws.Cells(row, 14))
    End With
    
    LoadCustomerInfo = info
End Function

'''
''' Заполняет данные грузополучателей
'''
Private Sub FillRecipientsData(ByVal wbOrder As Workbook, _
                               ByVal wsRecipients As Worksheet, _
                               ByVal wsCustomers As Worksheet, _
                               ByVal customerRow As Long)
    
    Dim wsRecipientsData As Worksheet
    Set wsRecipientsData = WorkbookUtils.GetWorksheetSafe(wbOrder, Constants.CO_SHEET_RECIPIENTS)
    
    If wsRecipientsData Is Nothing Then Exit Sub
    
    Dim customerCode As String
    customerCode = CellUtils.SafeCellValue(wsCustomers.Cells(customerRow, 1))
    
    Dim foundCells As Collection
    Set foundCells = CellUtils.FindAllCells(wsRecipients, _
        Constants.CO_SEARCH_COLUMN_CUSTOMER, customerCode)
    
    If foundCells.Count = 0 Then Exit Sub
    
    Dim writeRow As Long
    Dim cell As Range
    
    writeRow = Constants.CO_RECIPIENT_START_ROW
    
    For Each cell In foundCells
        WriteRecipientRow wsRecipientsData, wsRecipients, writeRow, cell.Row
        writeRow = writeRow + 1
    Next cell
End Sub

'''
''' Записывает одну строку грузополучателя
'''
Private Sub WriteRecipientRow(ByVal wsDest As Worksheet, _
                              ByVal wsSource As Worksheet, _
                              ByVal destRow As Long, _
                              ByVal sourceRow As Long)
    With wsDest
        .Cells(destRow, 1).Value = CellUtils.SafeCellValue(wsSource.Cells(sourceRow, 7))
        .Cells(destRow, 2).Value = CellUtils.SafeCellValue(wsSource.Cells(sourceRow, 8))
        .Cells(destRow, 3).Value = CellUtils.SafeCellValue(wsSource.Cells(sourceRow, 9))
        .Cells(destRow, 4).Value = CellUtils.SafeCellValue(wsSource.Cells(sourceRow, 10))
        .Cells(destRow, 5).Value = CellUtils.SafeCellValue(wsSource.Cells(sourceRow, 11))
        .Cells(destRow, 6).Value = CellUtils.SafeCellValue(wsSource.Cells(sourceRow, 13))
        .Cells(destRow, 7).Value = CellUtils.SafeCellValue(wsSource.Cells(sourceRow, 15))
        .Cells(destRow, 8).Value = CellUtils.SafeCellValue(wsSource.Cells(sourceRow, 14))
        .Cells(destRow, 9).Value = CellUtils.SafeCellValue(wsSource.Cells(sourceRow, 18))
        .Cells(destRow, 10).Value = CellUtils.SafeCellValue(wsSource.Cells(sourceRow, 16))
        
        ' Составной ключ
        .Cells(destRow, 11).Value = CStr(.Cells(destRow, 2).Value) & "#" & _
                                     CStr(.Cells(destRow, 1).Value)
        
        .Cells(destRow, 12).Value = CellUtils.SafeCellValue(wsSource.Cells(sourceRow, 25))
        .Cells(destRow, 13).Value = CellUtils.SafeCellValue(wsSource.Cells(sourceRow, 28))
    End With
End Sub

'''
''' Заполняет данные отправителей
'''
Private Sub FillSendersData(ByVal wbOrder As Workbook, _
                            ByVal wsSenders As Worksheet, _
                            ByVal wsCustomers As Worksheet, _
                            ByVal customerRow As Long)
    
    Dim wsCustomerData As Worksheet
    Set wsCustomerData = WorkbookUtils.GetWorksheetSafe(wbOrder, Constants.CO_SHEET_CUSTOMER_DATA)
    
    If wsCustomerData Is Nothing Then Exit Sub
    
    Dim customerCode As String
    customerCode = CellUtils.SafeCellValue(wsCustomers.Cells(customerRow, 1))
    
    Dim foundCells As Collection
    Set foundCells = CellUtils.FindAllCells(wsSenders, _
        Constants.CO_SEARCH_COLUMN_SENDER, customerCode)
    
    If foundCells.Count = 0 Then Exit Sub
    
    Dim writeRow As Long
    Dim cell As Range
    
    writeRow = 1
    
    For Each cell In foundCells
        wsCustomerData.Cells(writeRow, 11).Value = _
            CellUtils.SafeCellValue(wsSenders.Cells(cell.Row, 1))
        writeRow = writeRow + 1
    Next cell
End Sub

'===============================================================================
' СОХРАНЕНИЕ И ЗАКРЫТИЕ
'===============================================================================

'''
''' Сохраняет и закрывает рабочую книгу заявки
'''
Private Sub SaveAndCloseOrder(ByVal wbOrder As Workbook, _
                              ByRef sheets As WorksheetRefs, _
                              ByVal requestRow As Long, _
                              ByVal customerRow As Long)
    On Error GoTo ErrorHandler
    
    ' Сортируем данные грузополучателей
    SortRecipientsData wbOrder
    
    ' Формируем имя файла
    Dim fileName As String
    fileName = GenerateFileName(sheets, requestRow, customerRow)
    
    ' Создаём папку
    Dim folderPath As String
    folderPath = FileSystemUtils.ParentFolder(fileName)
    
    If Not FileSystemUtils.CreateFolders(folderPath) Then
        Logger.LogError MODULE_NAME, "Failed to create folder: " & folderPath
        GoTo CleanExit
    End If
    
    ' Выбираем лист для показа
    On Error Resume Next
    wbOrder.Sheets(Constants.CO_SHEET_ITEMS).Select
    On Error GoTo ErrorHandler
    
    ' Сохраняем файл
    wbOrder.SaveAs fileName:=fileName, _
                   FileFormat:=xlOpenXMLWorkbook, _
                   CreateBackup:=False
    
    Logger.LogDebug MODULE_NAME, "Saved: " & fileName
    
CleanExit:
    wbOrder.Close saveChanges:=False
    Exit Sub
    
ErrorHandler:
    Logger.LogException MODULE_NAME & ".SaveAndCloseOrder"
    Resume CleanExit
End Sub

'''
''' Сортирует данные грузополучателей
'''
Private Sub SortRecipientsData(ByVal wbOrder As Workbook)
    On Error Resume Next
    
    Dim wsRecipients As Worksheet
    Set wsRecipients = wbOrder.Sheets(Constants.CO_SHEET_RECIPIENTS)
    
    If wsRecipients Is Nothing Then Exit Sub
    
    Dim lastRow As Long
    lastRow = RangeUtils.GetLastRow(wsRecipients, 2)
    
    If lastRow < 2 Then Exit Sub
    
    With wsRecipients.Sort
        .SortFields.Clear
        .SortFields.Add Key:=wsRecipients.Range("B2:B" & lastRow), _
                       SortOn:=xlSortOnValues, _
                       Order:=xlAscending
        .SetRange wsRecipients.Range("A1:N" & lastRow)
        .Header = xlYes
        .Apply
    End With
End Sub

'''
''' Генерирует имя файла для сохранения
'''
Private Function GenerateFileName(ByRef sheets As WorksheetRefs, _
                                  ByVal requestRow As Long, _
                                  ByVal customerRow As Long) As String
    
    Dim basePath As String
    Dim subFolder As String
    
    basePath = CellUtils.SafeCellValue(sheets.CommonData.Cells(3, 3))
    subFolder = CellUtils.SafeCellValue(sheets.CommonData.Cells(requestRow, 3))
    
    ' Объединяем пути
    Dim fullPath As String
    fullPath = FileSystemUtils.CombinePath(basePath, subFolder)
    
    Dim orderDate As Date
    orderDate = CellUtils.SafeDateValue(sheets.CommonData.Cells(2, 3))
    
    Dim monthName As String
    monthName = Format(orderDate, "mmmm yyyy")
    
    Dim customerName As String
    Dim contractNumber As String
    customerName = CellUtils.SafeCellValue(sheets.Customers.Cells(customerRow, 2))
    contractNumber = CellUtils.SafeCellValue(sheets.Customers.Cells(customerRow, 11))
    
    GenerateFileName = fullPath & "\Заявка на " & monthName & " " & _
                      customerName & " " & contractNumber & ".xlsx"
End Function

'===============================================================================
' ВСПОМОГАТЕЛЬНЫЕ ФУНКЦИИ
'===============================================================================

'''
''' Проверяет наличие всех необходимых листов
'''
Private Function ValidateWorksheets(ByRef sheets As WorksheetRefs) As Boolean
    ValidateWorksheets = Not (sheets.CommonData Is Nothing Or _
                              sheets.Customers Is Nothing Or _
                              sheets.Recipients Is Nothing Or _
                              sheets.Senders Is Nothing)
End Function

'''
''' Подсчитывает количество клиентов
'''
Private Function CountCustomers(ByVal wsCustomers As Worksheet) As Long
    Dim row As Long
    Dim count As Long
    
    row = Constants.CO_CUSTOMER_START_ROW
    count = 0
    
    Do While Not CellUtils.IsEmptyCell(wsCustomers.Cells(row, 1))
        count = count + 1
        row = row + 1
    Loop
    
    CountCustomers = count
End Function
