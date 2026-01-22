Attribute VB_Name = "ListObjectUtils"
Option Explicit

'===============================================================================
' МОДУЛЬ: ListObjectUtils
' Описание: Утилиты для работы с таблицами Excel (ListObject)
'===============================================================================

'-------------------------------------------------------------------------------
' Получение уникальных значений из колонки таблицы
' @param lo - таблица ListObject
' @param columnName - имя колонки
' @return массив уникальных значений
'-------------------------------------------------------------------------------
Public Function UniqueColumn(ByVal lo As ListObject, _
                             ByVal columnName As String) As Variant
    
    If lo Is Nothing Then
        UniqueColumn = Array()
        Exit Function
    End If
    
    On Error Resume Next
    
    Dim column As ListColumn
    Set column = lo.ListColumns(columnName)
    
    If column Is Nothing Then
        UniqueColumn = Array()
        Exit Function
    End If
    
    If column.DataBodyRange Is Nothing Then
        UniqueColumn = Array()
        Exit Function
    End If
    
    On Error GoTo 0
    
    Dim uniqueValues As New Scripting.Dictionary
    Dim values As Variant
    Dim value As Variant
    
    values = column.DataBodyRange.Value2
    
    ' Обработка одиночной ячейки
    If Not IsArray(values) Then
        uniqueValues(CStr(values)) = 1
    Else
        For Each value In values
            If Not IsEmpty(value) Then
                uniqueValues(CStr(value)) = 1
            End If
        Next value
    End If
    
    UniqueColumn = uniqueValues.keys
End Function

'-------------------------------------------------------------------------------
' Копирование заголовков таблицы
' @param lo - исходная таблица
' @param destination - ячейка назначения
' @param skipColumns - количество колонок для пропуска слева
'-------------------------------------------------------------------------------
Public Sub CopyHeader(ByVal lo As ListObject, _
                      ByVal destination As Range, _
                      Optional ByVal skipColumns As Long = 0)
    
    If lo Is Nothing Then Exit Sub
    If destination Is Nothing Then Exit Sub
    If lo.HeaderRowRange Is Nothing Then Exit Sub
    
    Dim header As Range
    Set header = lo.HeaderRowRange
    
    Dim headerSize As Long
    headerSize = header.Columns.count - skipColumns
    
    If headerSize <= 0 Then Exit Sub
    
    destination.Resize(1, headerSize).Value2 = _
        header.OFFSET(0, skipColumns).Resize(1, headerSize).Value2
End Sub

'-------------------------------------------------------------------------------
' Очистка данных таблицы (сохраняя структуру)
' @param lo - таблица для очистки
'-------------------------------------------------------------------------------
Public Sub ClearData(ByVal lo As ListObject)
    If lo Is Nothing Then Exit Sub
    
    On Error Resume Next
    
    If Not lo.DataBodyRange Is Nothing Then
        lo.DataBodyRange.Clear
    End If
    
    On Error GoTo 0
End Sub

'-------------------------------------------------------------------------------
' Изменение размера таблицы
' @param lo - таблица
' @param newRowCount - новое количество строк данных
'-------------------------------------------------------------------------------
Public Sub ResizeTable(ByVal lo As ListObject, ByVal newRowCount As Long)
    If lo Is Nothing Then Exit Sub
    If newRowCount < 1 Then newRowCount = 1
    
    Dim ws As Worksheet
    Set ws = lo.Parent
    
    Dim headerRow As Long
    headerRow = lo.HeaderRowRange.row
    
    Dim startCol As Long
    startCol = lo.Range.column
    
    Dim endCol As Long
    endCol = startCol + lo.ListColumns.count - 1
    
    Dim newRange As Range
    Set newRange = ws.Range( _
        ws.Cells(headerRow, startCol), _
        ws.Cells(headerRow + newRowCount, endCol))
    
    On Error Resume Next
    lo.Resize newRange
    On Error GoTo 0
End Sub

'-------------------------------------------------------------------------------
' Добавление строки в таблицу
' @param lo - таблица
' @param values - массив значений для новой строки
' @return номер добавленной строки
'-------------------------------------------------------------------------------
Public Function AddRow(ByVal lo As ListObject, _
                       ByVal values As Variant) As Long
    
    If lo Is Nothing Then
        AddRow = 0
        Exit Function
    End If
    
    Dim newRow As ListRow
    Set newRow = lo.ListRows.Add
    
    Dim i As Long
    Dim colCount As Long
    colCount = lo.ListColumns.count
    
    If IsArray(values) Then
        For i = LBound(values) To Application.Min(UBound(values), colCount - 1)
            newRow.Range.Cells(1, i + 1).value = values(i)
        Next i
    Else
        newRow.Range.Cells(1, 1).value = values
    End If
    
    AddRow = newRow.Index
End Function

'-------------------------------------------------------------------------------
' Поиск значения в колонке таблицы
' @param lo - таблица
' @param columnName - имя колонки для поиска
' @param searchValue - искомое значение
' @return номер строки или 0 если не найдено
'-------------------------------------------------------------------------------
Public Function FindInColumn(ByVal lo As ListObject, _
                             ByVal columnName As String, _
                             ByVal searchValue As Variant) As Long
    
    If lo Is Nothing Then
        FindInColumn = 0
        Exit Function
    End If
    
    On Error Resume Next
    
    Dim column As ListColumn
    Set column = lo.ListColumns(columnName)
    
    If column Is Nothing Then
        FindInColumn = 0
        Exit Function
    End If
    
    If column.DataBodyRange Is Nothing Then
        FindInColumn = 0
        Exit Function
    End If
    
    On Error GoTo 0
    
    Dim foundCell As Range
    Set foundCell = column.DataBodyRange.Find( _
        What:=searchValue, _
        LookIn:=xlValues, _
        LookAt:=xlWhole)
    
    If foundCell Is Nothing Then
        FindInColumn = 0
    Else
        FindInColumn = foundCell.row - lo.HeaderRowRange.row
    End If
End Function

'-------------------------------------------------------------------------------
' Получение значения ячейки таблицы по строке и колонке
' @param lo - таблица
' @param rowIndex - индекс строки (1-based относительно данных)
' @param columnName - имя колонки
' @return значение ячейки
'-------------------------------------------------------------------------------
Public Function GetCellValue(ByVal lo As ListObject, _
                             ByVal rowIndex As Long, _
                             ByVal columnName As String) As Variant
    
    If lo Is Nothing Then
        GetCellValue = Empty
        Exit Function
    End If
    
    On Error Resume Next
    
    Dim column As ListColumn
    Set column = lo.ListColumns(columnName)
    
    If column Is Nothing Then
        GetCellValue = Empty
        Exit Function
    End If
    
    If column.DataBodyRange Is Nothing Then
        GetCellValue = Empty
        Exit Function
    End If
    
    If rowIndex < 1 Or rowIndex > lo.ListRows.count Then
        GetCellValue = Empty
        Exit Function
    End If
    
    GetCellValue = column.DataBodyRange.Cells(rowIndex, 1).value
    
    On Error GoTo 0
End Function

'-------------------------------------------------------------------------------
' Применение сортировки к таблице
' @param lo - таблица
' @param columnName - имя колонки для сортировки
' @param ascending - по возрастанию (True) или убыванию (False)
'-------------------------------------------------------------------------------
Public Sub SortByColumn(ByVal lo As ListObject, _
                        ByVal columnName As String, _
                        Optional ByVal ascending As Boolean = True)
    
    If lo Is Nothing Then Exit Sub
    If lo.DataBodyRange Is Nothing Then Exit Sub
    
    On Error Resume Next
    
    Dim column As ListColumn
    Set column = lo.ListColumns(columnName)
    
    If column Is Nothing Then Exit Sub
    
    On Error GoTo 0
    
    Dim sortOrder As XlSortOrder
    If ascending Then
        sortOrder = xlAscending
    Else
        sortOrder = xlDescending
    End If
    
    With lo.Sort
        .SortFields.Clear
        .SortFields.Add column.Range, xlSortOnValues, sortOrder
        .header = xlYes
        .Apply
    End With
End Sub
