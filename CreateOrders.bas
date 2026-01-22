Attribute VB_Name = "CreateOrders"
Option Explicit

' ================================================================
' МОДУЛЬ: CreateOrders_Refactored
' ОПИСАНИЕ: Автоматизация генерации заявок из Excel
' ВЕРСИЯ: 2.0
' ДАТА: 2024
' ================================================================

' -------------------- КОНСТАНТЫ --------------------

' Имена листов
Private Const SHEET_COMMON_DATA As String = "Шаблоны"
Private Const SHEET_CUSTOMER_DATA As String = "Данные заказчика"
Private Const SHEET_RECIPIENTS As String = "Спр(ГрПолучатели)"
Private Const SHEET_ITEMS As String = "Позиции заявки"
Private Const SHEET_SENDERS As String = "ОтправителиОХ"

' Имя основной рабочей книги
Private Const MAIN_WORKBOOK As String = "Мастер шаблон ТК-2_new v 201.xlsb"

' Начальная строка данных
Private Const DATA_START_ROW As Long = 7
Private Const CUSTOMER_START_ROW As Long = 2
Private Const RECIPIENT_START_ROW As Long = 3

' Колонки для поиска
Private Const SEARCH_COLUMN_CUSTOMER As String = "U:U"
Private Const SEARCH_COLUMN_SENDER As String = "B:B"

' -------------------- ТИПЫ ДАННЫХ --------------------

' Структура для хранения ссылок на листы
Private Type WorksheetRefs
    CommonData As Worksheet
    Customers As Worksheet
    Recipients As Worksheet
    Senders As Worksheet
End Type

' Структура для хранения данных заказчика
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

' -------------------- ГЛАВНАЯ ПРОЦЕДУРА --------------------

'''
''' Главная процедура генерации заявок
''' Обрабатывает все активные заявки в таблице
'''
Public Sub ГенерацияЗаявок()
    On Error GoTo ErrorHandler
    
    ' Отключаем обновление экрана для ускорения работы
    Call OptimizeExcelSettings(True)
    
    Dim wbMain As Workbook
    Dim wsCommon As Worksheet
    
    ' Проверяем наличие основной рабочей книги
    If Not IsWorkbookOpen(MAIN_WORKBOOK) Then
        MsgBox "Рабочая книга '" & MAIN_WORKBOOK & "' не открыта!", vbExclamation, "Ошибка"
        GoTo CleanExit
    End If
    
    Set wbMain = Workbooks(MAIN_WORKBOOK)
    Set wsCommon = GetWorksheetSafe(wbMain, SHEET_COMMON_DATA)
    
    If wsCommon Is Nothing Then
        MsgBox "Лист '" & SHEET_COMMON_DATA & "' не найден!", vbExclamation, "Ошибка"
        GoTo CleanExit
    End If
    
    ' Обрабатываем все заявки
    Call ProcessAllRequests(wsCommon)
    
    MsgBox "Генерация заявок завершена успешно!", vbInformation, "Готово"
    
CleanExit:
    Call OptimizeExcelSettings(False)
    Exit Sub
    
ErrorHandler:
    Dim errorMsg As String
    errorMsg = "Произошла ошибка при генерации заявок:" & vbNewLine & _
               "Ошибка: " & Err.Description & vbNewLine & _
               "Номер: " & Err.Number
    
    If Erl > 0 Then errorMsg = errorMsg & vbNewLine & "Строка: " & Erl
    
    MsgBox errorMsg, vbCritical, "Критическая ошибка"
    Resume CleanExit
End Sub

' -------------------- ОБРАБОТКА ЗАЯВОК --------------------

'''
''' Обрабатывает все заявки в таблице
'''
Private Sub ProcessAllRequests(wsCommon As Worksheet)
    Dim currentRow As Long
    Dim totalProcessed As Long
    
    currentRow = DATA_START_ROW
    totalProcessed = 0
    
    ' Цикл по всем строкам с данными
    Do While Not IsEmptyCell(wsCommon.Cells(currentRow, 1))
        ' Проверяем флаг обработки (колонка 1 = 1)
        If wsCommon.Cells(currentRow, 1).value = 1 And _
           wsCommon.Cells(currentRow, 2).value Like "*Шаблон*ОХ*" Then
        Debug.Print wsCommon.Cells(currentRow, 2).value
        
            If ProcessSingleRequest(wsCommon, currentRow) Then
                totalProcessed = totalProcessed + 1
            End If
        End If
        currentRow = currentRow + 1
    Loop
    
    Debug.Print "Обработано заявок: " & totalProcessed
End Sub

'''
''' Обрабатывает одну заявку
'''
Private Function ProcessSingleRequest(wsCommon As Worksheet, requestRow As Long) As Boolean
    On Error GoTo ErrorHandler
    
    Dim sheets As WorksheetRefs
    Dim wbMain As Workbook
    
    Set wbMain = Workbooks(MAIN_WORKBOOK)
    
    ' Получаем ссылки на необходимые листы
    With sheets
        Set .CommonData = wsCommon
        Set .Customers = GetWorksheetSafe(wbMain, CStr(wsCommon.Cells(requestRow, 4).value))
        Set .Recipients = GetWorksheetSafe(wbMain, CStr(wsCommon.Cells(requestRow, 5).value))
        Set .Senders = GetWorksheetSafe(wbMain, SHEET_SENDERS)
    End With
    
    ' Проверяем наличие всех листов
    If Not ValidateWorksheets(sheets) Then
        ProcessSingleRequest = False
        Exit Function
    End If
    
    ' Обрабатываем всех заказчиков
    Dim customerRow As Long
    customerRow = CUSTOMER_START_ROW
    
    Do While Not IsEmptyCell(sheets.Customers.Cells(customerRow, 1))
        Call ProcessCustomerOrder(sheets, requestRow, customerRow)
        customerRow = customerRow + 1
    Loop
    
    ProcessSingleRequest = True
    Exit Function
    
ErrorHandler:
    Debug.Print "Ошибка обработки заявки в строке " & requestRow & ": " & Err.Description
    ProcessSingleRequest = False
End Function

' -------------------- ОБРАБОТКА ДАННЫХ ЗАКАЗЧИКА --------------------

'''
''' Обрабатывает заказ для одного заказчика
'''
Private Sub ProcessCustomerOrder(sheets As WorksheetRefs, requestRow As Long, customerRow As Long)
    On Error GoTo ErrorHandler
    
    Dim wbOrder As Workbook
    Dim orderPath As String
    
    ' Получаем путь к шаблону заявки
    orderPath = CStr(sheets.CommonData.Cells(requestRow, 2).value)
    
    If Not FileExists(orderPath) Then
        MsgBox "Файл шаблона не найден: " & orderPath, vbExclamation, "Ошибка"
        Exit Sub
    End If
    
    ' Открываем шаблон
    Set wbOrder = OpenWorkbookSafe(orderPath)
    If wbOrder Is Nothing Then Exit Sub
    
    ' Заполняем данные
    Call FillOrderData(wbOrder, sheets, requestRow, customerRow)
    
    ' Сохраняем и закрываем файл
    Call SaveAndCloseOrder(wbOrder, sheets, requestRow, customerRow)
    
    Exit Sub
    
ErrorHandler:
    Debug.Print "Ошибка обработки заказчика: " & Err.Description
    If Not wbOrder Is Nothing Then
        wbOrder.Close saveChanges:=False
    End If
End Sub

'''
''' Заполняет все данные в заявке
'''
Private Sub FillOrderData(wbOrder As Workbook, sheets As WorksheetRefs, _
                         requestRow As Long, customerRow As Long)
    
    ' Заполняем данные заказчика
    Call FillCustomerData(wbOrder, sheets.Customers, customerRow, sheets.CommonData, requestRow)
    
    ' Заполняем грузополучателей
    Call FillRecipientsData(wbOrder, sheets.Recipients, sheets.Customers, customerRow)
    
    ' Заполняем отправителей
    Call FillSendersData(wbOrder, sheets.Senders, sheets.Customers, customerRow)
    
End Sub

'''
''' Заполняет данные заказчика в заявке
'''
Private Sub FillCustomerData(wbOrder As Workbook, wsCustomers As Worksheet, _
                            customerRow As Long, wsCommon As Worksheet, requestRow As Long)
    
    Dim wsCustomerData As Worksheet
    Set wsCustomerData = GetWorksheetSafe(wbOrder, SHEET_CUSTOMER_DATA)
    
    If wsCustomerData Is Nothing Then Exit Sub
    
    ' Создаем объект с данными заказчика для лучшей читаемости
    Dim customer As CustomerInfo
    With customer
        .Code = SafeCellValue(wsCustomers.Cells(customerRow, 1))
        .Name = SafeCellValue(wsCustomers.Cells(customerRow, 2))
        .INN = SafeCellValue(wsCustomers.Cells(customerRow, 3))
        .OKPO = SafeCellValue(wsCustomers.Cells(customerRow, 4))
        .Address = SafeCellValue(wsCustomers.Cells(customerRow, 6))
        .Contract = SafeCellValue(wsCustomers.Cells(customerRow, 11))
        .SalesChannel = SafeCellValue(wsCustomers.Cells(customerRow, 15))
        .OrderNumber = SafeCellValue(wsCustomers.Cells(customerRow, 16))
        .ResponsibleCode = SafeCellValue(wsCustomers.Cells(customerRow, 7))
        .ResponsibleName = SafeCellValue(wsCustomers.Cells(customerRow, 8))
        .SignerCode = SafeCellValue(wsCustomers.Cells(customerRow, 9))
        .SignerName = SafeCellValue(wsCustomers.Cells(customerRow, 10))
        .Incoterms = SafeCellValue(wsCustomers.Cells(customerRow, 12))
        .PaymentTerms = SafeCellValue(wsCustomers.Cells(customerRow, 13))
        .Currency = SafeCellValue(wsCustomers.Cells(customerRow, 14))
    End With
    
    ' Заполняем лист с данными заказчика
    With wsCustomerData
        ' Основные данные
        .Cells(1, 2).value = customer.Code
        .Cells(2, 2).value = customer.Name
        .Cells(3, 2).value = customer.INN
        .Cells(4, 2).value = customer.OKPO
        .Cells(5, 2).value = customer.Address
        .Cells(10, 2).value = customer.Contract
        
        ' Дополнительные данные
        .Cells(2, 5).value = customer.SalesChannel
        .Cells(3, 5).value = customer.OrderNumber
        
        ' Ответственные лица
        .Cells(5, 5).value = customer.SignerCode
        .Cells(5, 6).value = customer.SignerName
        .Cells(6, 5).value = customer.ResponsibleCode
        .Cells(6, 6).value = customer.ResponsibleName
        
        ' Условия поставки
        .Cells(13, 5).value = customer.Incoterms
        .Cells(14, 5).value = customer.PaymentTerms
        .Cells(15, 5).value = customer.Currency
        
        ' Даты
        Dim orderDate As Date
        orderDate = SafeDateValue(wsCommon.Cells(2, 3))
        .Cells(9, 5).value = orderDate  ' Дата цены
        .Cells(10, 5).value = orderDate ' Дата поставки
        
        ' Форматирование дат
        .Range("E9:E10").NumberFormat = "dd.mm.yyyy"
    End With
End Sub

'''
''' Заполняет данные грузополучателей
'''
Private Sub FillRecipientsData(wbOrder As Workbook, wsRecipients As Worksheet, _
                              wsCustomers As Worksheet, customerRow As Long)
    
    Dim wsRecipientsData As Worksheet
    Set wsRecipientsData = GetWorksheetSafe(wbOrder, SHEET_RECIPIENTS)
    
    If wsRecipientsData Is Nothing Then Exit Sub
    
    Dim customerCode As String
    customerCode = SafeCellValue(wsCustomers.Cells(customerRow, 1))
    
    ' Ищем все записи для данного заказчика
    Dim foundCells As Collection
    Set foundCells = FindAllCells(wsRecipients, SEARCH_COLUMN_CUSTOMER, customerCode)
    
    If foundCells.Count = 0 Then Exit Sub
    
    ' Заполняем данные грузополучателей
    Dim writeRow As Long
    Dim cell As Range
    
    writeRow = RECIPIENT_START_ROW
    
    For Each cell In foundCells
        With wsRecipientsData
            .Cells(writeRow, 1).value = SafeCellValue(wsRecipients.Cells(cell.row, 7))   ' Код
            .Cells(writeRow, 2).value = SafeCellValue(wsRecipients.Cells(cell.row, 8))   ' Наименование
            .Cells(writeRow, 3).value = SafeCellValue(wsRecipients.Cells(cell.row, 9))   ' Наименование полное
            .Cells(writeRow, 4).value = SafeCellValue(wsRecipients.Cells(cell.row, 10))  ' Адрес
            .Cells(writeRow, 5).value = SafeCellValue(wsRecipients.Cells(cell.row, 11))  ' Код МПС
            .Cells(writeRow, 6).value = SafeCellValue(wsRecipients.Cells(cell.row, 13))  ' ОКПО
            .Cells(writeRow, 7).value = SafeCellValue(wsRecipients.Cells(cell.row, 15))  ' Станция
            .Cells(writeRow, 8).value = SafeCellValue(wsRecipients.Cells(cell.row, 14))  ' Код станции
            .Cells(writeRow, 9).value = SafeCellValue(wsRecipients.Cells(cell.row, 18))  ' Область
            .Cells(writeRow, 10).value = SafeCellValue(wsRecipients.Cells(cell.row, 16)) ' ЖД
            
            ' Формируем составной ключ
            Dim compositeKey As String
            compositeKey = CStr(.Cells(writeRow, 2).value) & "#" & CStr(.Cells(writeRow, 1).value)
            .Cells(writeRow, 11).value = compositeKey
            
            .Cells(writeRow, 12).value = SafeCellValue(wsRecipients.Cells(cell.row, 25)) ' Класс
            .Cells(writeRow, 13).value = SafeCellValue(wsRecipients.Cells(cell.row, 28)) ' Страна
        End With
        
        writeRow = writeRow + 1
    Next cell
End Sub

'''
''' Заполняет данные отправителей
'''
Private Sub FillSendersData(wbOrder As Workbook, wsSenders As Worksheet, _
                           wsCustomers As Worksheet, customerRow As Long)
    
    Dim wsCustomerData As Worksheet
    Set wsCustomerData = GetWorksheetSafe(wbOrder, SHEET_CUSTOMER_DATA)
    
    If wsCustomerData Is Nothing Then Exit Sub
    
    Dim customerCode As String
    customerCode = SafeCellValue(wsCustomers.Cells(customerRow, 1))
    
    ' Ищем все записи для данного заказчика
    Dim foundCells As Collection
    Set foundCells = FindAllCells(wsSenders, SEARCH_COLUMN_SENDER, customerCode)
    
    If foundCells.Count = 0 Then Exit Sub
    
    ' Заполняем коды отправителей
    Dim writeRow As Long
    Dim cell As Range
    
    writeRow = 1
    
    For Each cell In foundCells
        wsCustomerData.Cells(writeRow, 11).value = SafeCellValue(wsSenders.Cells(cell.row, 1))
        writeRow = writeRow + 1
    Next cell
End Sub

' -------------------- СОХРАНЕНИЕ И ЗАКРЫТИЕ --------------------

'''
''' Сохраняет и закрывает рабочую книгу заявки
'''
Private Sub SaveAndCloseOrder(wbOrder As Workbook, sheets As WorksheetRefs, _
                             requestRow As Long, customerRow As Long)
    On Error GoTo ErrorHandler
    
    ' Сортируем данные грузополучателей
    Call SortRecipientsData(wbOrder)
    
    ' Формируем имя файла
    Dim fileName As String
    fileName = GenerateFileName(sheets, requestRow, customerRow)
    
    ' Создаем папку если необходимо
    Dim folderPath As String
    folderPath = GetFolderFromPath(fileName)
    
    If Not CreateFolderStructure(folderPath) Then
        MsgBox "Не удалось создать папку: " & folderPath, vbExclamation, "Ошибка"
        GoTo CleanExit
    End If
    
    ' Выбираем лист для показа при открытии
    On Error Resume Next
    wbOrder.sheets(SHEET_ITEMS).Select
    On Error GoTo ErrorHandler
    
    ' Сохраняем файл
    wbOrder.SaveAs fileName:=fileName, _
                   FileFormat:=xlOpenXMLWorkbook, _
                   CreateBackup:=False
    
    Debug.Print "Файл сохранен: " & fileName
    
CleanExit:
    wbOrder.Close saveChanges:=False
    Exit Sub
    
ErrorHandler:
    MsgBox "Ошибка при сохранении файла: " & Err.Description, vbCritical, "Ошибка"
    Resume CleanExit
End Sub

'''
''' Сортирует данные грузополучателей
'''
Private Sub SortRecipientsData(wbOrder As Workbook)
    On Error Resume Next
    
    Dim wsRecipients As Worksheet
    Set wsRecipients = wbOrder.sheets(SHEET_RECIPIENTS)
    
    If wsRecipients Is Nothing Then Exit Sub
    
    Dim lastRow As Long
    lastRow = GetLastRow(wsRecipients, 2)
    
    If lastRow < 2 Then Exit Sub
    
    With wsRecipients.Sort
        .SortFields.Clear
        .SortFields.Add key:=wsRecipients.Range("B2:B" & lastRow), _
                       SortOn:=xlSortOnValues, _
                       Order:=xlAscending
        .SetRange wsRecipients.Range("A1:N" & lastRow)
        .header = xlYes
        .Apply
    End With
End Sub

'''
''' Генерирует имя файла для сохранения
'''
Private Function GenerateFileName(sheets As WorksheetRefs, _
                                 requestRow As Long, customerRow As Long) As String
    
    Dim basePath As String
    Dim subFolder As String
    Dim monthName As String
    Dim customerName As String
    Dim contractNumber As String
    
    ' Получаем компоненты имени файла
    basePath = SafeCellValue(sheets.CommonData.Cells(3, 3))
    subFolder = SafeCellValue(sheets.CommonData.Cells(requestRow, 3))
    
    ' Форматируем месяц
    Dim orderDate As Date
    orderDate = SafeDateValue(sheets.CommonData.Cells(2, 3))
    monthName = Format(orderDate, "mmmm yyyy")
    
    ' Получаем данные заказчика
    customerName = SafeCellValue(sheets.Customers.Cells(customerRow, 2))
    contractNumber = SafeCellValue(sheets.Customers.Cells(customerRow, 11))
    
    ' Формируем полный путь
    GenerateFileName = basePath & "\" & subFolder & "\Заявка на " & monthName & " " & _
                      customerName & " " & contractNumber & ".xlsx"
End Function

' -------------------- ВСПОМОГАТЕЛЬНЫЕ ФУНКЦИИ --------------------

'''
''' Оптимизирует настройки Excel для ускорения работы
'''
Private Sub OptimizeExcelSettings(optimize As Boolean)
    With Application
        .ScreenUpdating = Not optimize
        .EnableEvents = Not optimize
        .displayAlerts = Not optimize
        If optimize Then
            .Calculation = xlCalculationManual
        Else
            .Calculation = xlCalculationAutomatic
        End If
    End With
End Sub

'''
''' Проверяет, открыта ли рабочая книга
'''
Private Function IsWorkbookOpen(wbName As String) As Boolean
    On Error Resume Next
    IsWorkbookOpen = Not (Workbooks(wbName) Is Nothing)
    On Error GoTo 0
End Function

'''
''' Безопасно получает лист из рабочей книги
'''
Private Function GetWorksheetSafe(wb As Workbook, sheetName As String) As Worksheet
    On Error Resume Next
    Set GetWorksheetSafe = wb.sheets(sheetName)
    On Error GoTo 0
End Function

'''
''' Проверяет наличие всех необходимых листов
'''
Private Function ValidateWorksheets(sheets As WorksheetRefs) As Boolean
    ValidateWorksheets = Not (sheets.CommonData Is Nothing Or _
                              sheets.Customers Is Nothing Or _
                              sheets.Recipients Is Nothing Or _
                              sheets.Senders Is Nothing)
End Function

'''
''' Проверяет, пуста ли ячейка
'''
Private Function IsEmptyCell(cell As Range) As Boolean
    IsEmptyCell = (Len(Trim(CStr(cell.value))) = 0)
End Function

'''
''' Безопасно получает значение ячейки
'''
Private Function SafeCellValue(cell As Range) As String
    On Error Resume Next
    SafeCellValue = CStr(cell.value)
    If Err.Number <> 0 Then SafeCellValue = ""
    On Error GoTo 0
End Function

'''
''' Безопасно получает дату из ячейки
'''
Private Function SafeDateValue(cell As Range) As Date
    On Error Resume Next
    SafeDateValue = CDate(cell.value)
    If Err.Number <> 0 Then SafeDateValue = Date
    On Error GoTo 0
End Function

'''
''' Проверяет существование файла
'''
Private Function FileExists(filePath As String) As Boolean
    On Error Resume Next
    FileExists = (Len(Dir(filePath)) > 0)
    On Error GoTo 0
End Function

'''
''' Безопасно открывает рабочую книгу
'''
Private Function OpenWorkbookSafe(filePath As String) As Workbook
    On Error Resume Next
    Set OpenWorkbookSafe = Workbooks.Open(fileName:=filePath, UpdateLinks:=False)
    On Error GoTo 0
End Function

'''
''' Находит все ячейки с заданным значением
'''
Private Function FindAllCells(ws As Worksheet, searchRange As String, searchValue As String) As Collection
    Dim result As New Collection
    Dim foundCell As Range
    Dim firstAddress As String
    
    Set foundCell = ws.Range(searchRange).Find(What:=searchValue, LookAt:=xlWhole)
    
    If Not foundCell Is Nothing Then
        firstAddress = foundCell.Address
        Do
            result.Add foundCell
            Set foundCell = ws.Range(searchRange).FindNext(foundCell)
        Loop While Not foundCell Is Nothing And foundCell.Address <> firstAddress
    End If
    
    Set FindAllCells = result
End Function

'''
''' Получает номер последней заполненной строки
'''
Private Function GetLastRow(ws As Worksheet, column As Long) As Long
    On Error Resume Next
    GetLastRow = ws.Cells(ws.Rows.Count, column).End(xlUp).row
    If GetLastRow < 1 Then GetLastRow = 1
    On Error GoTo 0
End Function

'''
''' Извлекает путь к папке из полного пути к файлу
'''
Private Function GetFolderFromPath(fullPath As String) As String
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    GetFolderFromPath = fso.GetParentFolderName(fullPath)
    Set fso = Nothing
End Function

'''
''' Создает структуру папок по указанному пути
'''
Private Function CreateFolderStructure(folderPath As String) As Boolean
    On Error GoTo ErrorHandler
    
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    
    ' Если папка уже существует - выходим
    If fso.FolderExists(folderPath) Then
        CreateFolderStructure = True
        Set fso = Nothing
        Exit Function
    End If
    
    ' Нормализуем путь
    folderPath = Replace(folderPath, "/", "\")
    
    ' Создаем папки рекурсивно
    Dim pathParts As Variant
    Dim currentPath As String
    Dim i As Integer
    
    pathParts = Split(folderPath, "\")
    
    ' Начинаем с диска (C:, D: и т.д.)
    currentPath = pathParts(0)
    
    ' Создаем каждую папку в пути
    For i = 1 To UBound(pathParts)
        currentPath = currentPath & "\" & pathParts(i)
        
        If Not fso.FolderExists(currentPath) Then
            fso.CreateFolder currentPath
        End If
    Next i
    
    CreateFolderStructure = True
    Set fso = Nothing
    Exit Function
    
ErrorHandler:
    CreateFolderStructure = False
    Set fso = Nothing
End Function

' -------------------- ДОПОЛНИТЕЛЬНЫЕ УТИЛИТЫ --------------------

'''
''' Логирует сообщение в Immediate Window с временной меткой
'''
Private Sub LogMessage(message As String)
    Debug.Print Format(Now, "yyyy-mm-dd hh:mm:ss") & " | " & message
End Sub

'''
''' Показывает прогресс выполнения в статус-баре
'''
Private Sub ShowProgress(current As Long, total As Long, Optional prefix As String = "Обработка")
    Application.StatusBar = prefix & ": " & current & " из " & total & _
                           " (" & Format(current / total * 100, "0") & "%)"
End Sub

'''
''' Очищает статус-бар
'''
Private Sub ClearProgress()
    Application.StatusBar = False
End Sub


