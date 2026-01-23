Attribute VB_Name = "Utils"
Option Explicit

'===============================================================================
' МОДУЛЬ: Utils
' Описание: Универсальные утилиты для работы с Excel
' Версия: 2.0 - объединение RangeUtils, ListObjectUtils, WorkbookUtils
'===============================================================================

' =============================================================================
' РАБОТА С ДИАПАЗОНАМИ (RANGE)
' =============================================================================

'-------------------------------------------------------------------------------
' Копирование значений диапазона (без форматирования)
'-------------------------------------------------------------------------------
Public Sub CopyValues(ByVal source As Range, ByVal destination As Range)
    If source Is Nothing Then Exit Sub
    If destination Is Nothing Then Exit Sub
    
    destination.Resize(source.Rows.Count, source.Columns.Count).Value = source.Value
End Sub

'-------------------------------------------------------------------------------
' Безопасная очистка диапазона
'-------------------------------------------------------------------------------
Public Sub SafeClear(ByVal rng As Range, Optional ByVal clearType As String = "contents")
    If rng Is Nothing Then Exit Sub
    
    On Error Resume Next
    
    Select Case LCase(clearType)
        Case "contents": rng.ClearContents
        Case "formats": rng.ClearFormats
        Case "all": rng.Clear
        Case Else: rng.ClearContents
    End Select
    
    On Error GoTo 0
End Sub

'-------------------------------------------------------------------------------
' Получение последней заполненной строки
'-------------------------------------------------------------------------------
Public Function GetLastRow(ByVal ws As Worksheet, Optional ByVal column As Variant = 1) As Long
    On Error Resume Next
    
    Dim col As Long
    
    If IsNumeric(column) Then
        col = CLng(column)
    Else
        col = ws.Range(CStr(column) & "1").column
    End If
    
    GetLastRow = ws.Cells(ws.Rows.Count, col).End(xlUp).Row
    
    If Err.Number <> 0 Or GetLastRow < 1 Then GetLastRow = 1
    
    On Error GoTo 0
End Function

'-------------------------------------------------------------------------------
' Получение последней заполненной колонки
'-------------------------------------------------------------------------------
Public Function GetLastColumn(ByVal ws As Worksheet, Optional ByVal Row As Long = 1) As Long
    On Error Resume Next
    
    GetLastColumn = ws.Cells(Row, ws.Columns.Count).End(xlToLeft).column
    
    If Err.Number <> 0 Or GetLastColumn < 1 Then GetLastColumn = 1
    
    On Error GoTo 0
End Function

'-------------------------------------------------------------------------------
' Проверка, пуст ли диапазон
'-------------------------------------------------------------------------------
Public Function IsRangeEmpty(ByVal rng As Range) As Boolean
    If rng Is Nothing Then
        IsRangeEmpty = True
        Exit Function
    End If
    
    On Error Resume Next
    IsRangeEmpty = (Application.WorksheetFunction.CountA(rng) = 0)
    On Error GoTo 0
End Function

'-------------------------------------------------------------------------------
' Безопасное получение значения ячейки
'-------------------------------------------------------------------------------
Public Function SafeGetValue(ByVal rng As Range, Optional ByVal defaultValue As Variant = "") As Variant
    If rng Is Nothing Then
        SafeGetValue = defaultValue
        Exit Function
    End If
    
    On Error Resume Next
    SafeGetValue = rng.Value
    
    If Err.Number <> 0 Then
        SafeGetValue = defaultValue
    End If
    
    On Error GoTo 0
End Function

'-------------------------------------------------------------------------------
' Установка цвета статуса
'-------------------------------------------------------------------------------
Public Sub SetStatusColor(ByVal rng As Range, ByVal status As StatusColor)
    If rng Is Nothing Then Exit Sub
    
    Dim themeColor As XlThemeColor
    
    Select Case status
        Case StatusColor.StatusDefault: themeColor = xlThemeColorDark1
        Case StatusColor.StatusProcessing: themeColor = xlThemeColorAccent6
        Case StatusColor.StatusComplete: themeColor = xlThemeColorAccent3
        Case Else: Exit Sub
    End Select
    
    With rng.Interior
        .Pattern = xlSolid
        .PatternColorIndex = xlAutomatic
        .themeColor = themeColor
        .TintAndShade = 0.6
        .PatternTintAndShade = 0
    End With
End Sub

' =============================================================================
' РАБОТА С ТАБЛИЦАМИ (LISTOBJECT)
' =============================================================================

'-------------------------------------------------------------------------------
' Получение уникальных значений из колонки таблицы
'-------------------------------------------------------------------------------
Public Function UniqueColumn(ByVal lo As ListObject, ByVal columnName As String) As Variant
    If lo Is Nothing Then
        UniqueColumn = Array()
        Exit Function
    End If
    
    On Error Resume Next
    
    Dim column As ListColumn
    Set column = lo.ListColumns(columnName)
    
    If column Is Nothing Or column.DataBodyRange Is Nothing Then
        UniqueColumn = Array()
        Exit Function
    End If
    
    On Error GoTo 0
    
    Dim uniqueValues As Object
    Set uniqueValues = CreateObject("Scripting.Dictionary")
    
    Dim values As Variant
    Dim Value As Variant
    
    values = column.DataBodyRange.Value2
    
    If Not IsArray(values) Then
        uniqueValues(CStr(values)) = 1
    Else
        For Each Value In values
            If Not IsEmpty(Value) Then
                uniqueValues(CStr(Value)) = 1
            End If
        Next Value
    End If
    
    UniqueColumn = uniqueValues.Keys
End Function

'-------------------------------------------------------------------------------
' Сортировка таблицы по колонке
'-------------------------------------------------------------------------------
Public Sub SortByColumn(ByVal lo As ListObject, ByVal columnName As String, _
                        Optional ByVal ascending As Boolean = True)
    
    If lo Is Nothing Then Exit Sub
    If lo.DataBodyRange Is Nothing Then Exit Sub
    
    On Error Resume Next
    
    Dim column As ListColumn
    Set column = lo.ListColumns(columnName)
    
    If column Is Nothing Then Exit Sub
    
    On Error GoTo 0
    
    Dim sortOrder As XlSortOrder
    sortOrder = IIf(ascending, xlAscending, xlDescending)
    
    With lo.Sort
        .SortFields.Clear
        .SortFields.Add column.Range, xlSortOnValues, sortOrder
        .Header = xlYes
        .Apply
    End With
End Sub

' =============================================================================
' РАБОТА С КНИГАМИ (WORKBOOK)
' =============================================================================

'-------------------------------------------------------------------------------
' Проверка, открыта ли книга
'-------------------------------------------------------------------------------
Public Function IsWorkbookOpen(ByVal wbName As String) As Boolean
    On Error Resume Next
    IsWorkbookOpen = Not (Workbooks(wbName) Is Nothing)
    On Error GoTo 0
End Function

'-------------------------------------------------------------------------------
' Безопасное получение листа
'-------------------------------------------------------------------------------
Public Function GetWorksheetSafe(ByVal wb As Workbook, ByVal sheetName As String) As Worksheet
    On Error Resume Next
    Set GetWorksheetSafe = wb.Sheets(sheetName)
    On Error GoTo 0
End Function

'-------------------------------------------------------------------------------
' Проверка существования листа
'-------------------------------------------------------------------------------
Public Function SheetExists(ByVal wb As Workbook, ByVal sheetName As String) As Boolean
    On Error Resume Next
    
    If wb Is Nothing Then
        SheetExists = False
        Exit Function
    End If
    
    Dim ws As Worksheet
    Set ws = wb.Sheets(sheetName)
    
    SheetExists = Not (ws Is Nothing)
    
    On Error GoTo 0
End Function

'-------------------------------------------------------------------------------
' Безопасное удаление листа
'-------------------------------------------------------------------------------
Public Function DeleteSheetIfExists(ByVal wb As Workbook, ByVal sheetName As String) As Boolean
    On Error Resume Next
    
    If wb Is Nothing Then
        DeleteSheetIfExists = False
        Exit Function
    End If
    
    Dim ws As Worksheet
    Set ws = wb.Sheets(sheetName)
    
    If ws Is Nothing Then
        DeleteSheetIfExists = True
        Exit Function
    End If
    
    Dim displayAlerts As Boolean
    displayAlerts = Application.DisplayAlerts
    Application.DisplayAlerts = False
    ws.Delete
    Application.DisplayAlerts = displayAlerts
    
    DeleteSheetIfExists = (Err.Number = 0)
    On Error GoTo 0
End Function

'-------------------------------------------------------------------------------
' Безопасное открытие книги
'-------------------------------------------------------------------------------
Public Function OpenWorkbookSafe(ByVal filePath As String) As Workbook
    On Error Resume Next
    Set OpenWorkbookSafe = Workbooks.Open(FileName:=filePath, UpdateLinks:=False)
    On Error GoTo 0
End Function

' =============================================================================
' РАБОТА С ЯЧЕЙКАМИ - БЕЗОПАСНЫЕ ФУНКЦИИ
' =============================================================================

'-------------------------------------------------------------------------------
' Безопасное получение строкового значения
'-------------------------------------------------------------------------------
Public Function SafeCellValue(ByVal cell As Range) As String
    On Error Resume Next
    SafeCellValue = CStr(cell.Value)
    If Err.Number <> 0 Then SafeCellValue = ""
    On Error GoTo 0
End Function

'-------------------------------------------------------------------------------
' Безопасное получение даты
'-------------------------------------------------------------------------------
Public Function SafeDateValue(ByVal cell As Range) As Date
    On Error Resume Next
    SafeDateValue = CDate(cell.Value)
    If Err.Number <> 0 Then SafeDateValue = Date
    On Error GoTo 0
End Function

'-------------------------------------------------------------------------------
' Проверка пустой ячейки
'-------------------------------------------------------------------------------
Public Function IsEmptyCell(ByVal cell As Range) As Boolean
    IsEmptyCell = (Len(Trim(CStr(cell.Value))) = 0)
End Function

' =============================================================================
' ПОИСК В ДИАПАЗОНАХ
' =============================================================================

'-------------------------------------------------------------------------------
' Поиск всех ячеек с заданным значением
'-------------------------------------------------------------------------------
Public Function FindAllCells(ByVal ws As Worksheet, ByVal searchRange As String, _
                             ByVal searchValue As String) As Collection
    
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
