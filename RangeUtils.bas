Attribute VB_Name = "RangeUtils"
Option Explicit

'===============================================================================
' МОДУЛЬ: RangeUtils
' Описание: Утилиты для работы с диапазонами Excel
'===============================================================================

'-------------------------------------------------------------------------------
' Копирование значений диапазона (без форматирования)
' @param source - исходный диапазон
' @param destination - ячейка назначения (левый верхний угол)
'-------------------------------------------------------------------------------
Public Sub CopyValues(ByVal source As Range, ByVal destination As Range)
    If source Is Nothing Then Exit Sub
    If destination Is Nothing Then Exit Sub
    
    destination.Resize(source.Rows.count, source.Columns.count).value = source.value
End Sub

'-------------------------------------------------------------------------------
' Копирование значений с использованием буфера обмена (с форматированием)
' @param source - исходный диапазон
' @param destination - ячейка назначения
' @param pasteType - тип вставки (по умолчанию - только значения)
'-------------------------------------------------------------------------------
Public Sub CopyWithClipboard(ByVal source As Range, _
                             ByVal destination As Range, _
                             Optional ByVal pasteType As XlPasteType = xlPasteValues)
    
    If source Is Nothing Then Exit Sub
    If destination Is Nothing Then Exit Sub
    
    source.Copy
    destination.PasteSpecial pasteType
    Application.CutCopyMode = False
End Sub

'-------------------------------------------------------------------------------
' Очистка диапазона с проверкой на Nothing
' @param rng - диапазон для очистки
' @param clearType - тип очистки: "contents", "formats", "all"
'-------------------------------------------------------------------------------
Public Sub SafeClear(ByVal rng As Range, _
                     Optional ByVal clearType As String = "contents")
    
    If rng Is Nothing Then Exit Sub
    
    On Error Resume Next
    
    Select Case LCase(clearType)
        Case "contents"
            rng.ClearContents
        Case "formats"
            rng.ClearFormats
        Case "all"
            rng.Clear
        Case Else
            rng.ClearContents
    End Select
    
    On Error GoTo 0
End Sub

'-------------------------------------------------------------------------------
' Получение последней заполненной строки в колонке
' @param ws - лист
' @param column - номер или буква колонки
' @return номер последней строки с данными
'-------------------------------------------------------------------------------
Public Function GetLastRow(ByVal ws As Worksheet, _
                           Optional ByVal column As Variant = 1) As Long
    
    On Error Resume Next
    
    Dim col As Long
    
    If IsNumeric(column) Then
        col = CLng(column)
    Else
        col = ws.Range(CStr(column) & "1").column
    End If
    
    GetLastRow = ws.Cells(ws.Rows.count, col).End(xlUp).row
    
    If Err.Number <> 0 Then GetLastRow = 1
    
    On Error GoTo 0
End Function

'-------------------------------------------------------------------------------
' Получение последней заполненной колонки в строке
' @param ws - лист
' @param row - номер строки
' @return номер последней колонки с данными
'-------------------------------------------------------------------------------
Public Function GetLastColumn(ByVal ws As Worksheet, _
                              Optional ByVal row As Long = 1) As Long
    
    On Error Resume Next
    
    GetLastColumn = ws.Cells(row, ws.Columns.count).End(xlToLeft).column
    
    If Err.Number <> 0 Then GetLastColumn = 1
    
    On Error GoTo 0
End Function

'-------------------------------------------------------------------------------
' Проверка, пуст ли диапазон
' @param rng - проверяемый диапазон
' @return True если диапазон пуст или Nothing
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
' @param rng - ячейка
' @param defaultValue - значение по умолчанию при ошибке
' @return значение ячейки или defaultValue
'-------------------------------------------------------------------------------
Public Function SafeGetValue(ByVal rng As Range, _
                             Optional ByVal defaultValue As Variant = "") As Variant
    
    If rng Is Nothing Then
        SafeGetValue = defaultValue
        Exit Function
    End If
    
    On Error Resume Next
    SafeGetValue = rng.value
    
    If Err.Number <> 0 Then
        SafeGetValue = defaultValue
    End If
    
    On Error GoTo 0
End Function

'-------------------------------------------------------------------------------
' Объединение нескольких диапазонов
' @param ranges - ParamArray диапазонов
' @return объединённый диапазон или Nothing
'-------------------------------------------------------------------------------
Public Function UnionRanges(ParamArray ranges() As Variant) As Range
    Dim result As Range
    Dim rng As Variant
    
    For Each rng In ranges
        If Not rng Is Nothing Then
            If TypeOf rng Is Range Then
                If result Is Nothing Then
                    Set result = rng
                Else
                    Set result = Union(result, rng)
                End If
            End If
        End If
    Next rng
    
    Set UnionRanges = result
End Function

'-------------------------------------------------------------------------------
' Применение цвета фона к диапазону
' @param rng - диапазон
' @param colorIndex - индекс цвета темы
' @param tintAndShade - оттенок (-1 до 1)
'-------------------------------------------------------------------------------
Public Sub SetBackgroundColor(ByVal rng As Range, _
                              ByVal themeColor As XlThemeColor, _
                              Optional ByVal tintAndShade As Double = 0.6)
    
    If rng Is Nothing Then Exit Sub
    
    With rng.Interior
        .Pattern = xlSolid
        .PatternColorIndex = xlAutomatic
        .themeColor = themeColor
        .tintAndShade = tintAndShade
        .PatternTintAndShade = 0
    End With
End Sub

'-------------------------------------------------------------------------------
' Установка цвета статуса (удобная обёртка)
' @param rng - ячейка
' @param status - StatusColor enum
'-------------------------------------------------------------------------------
Public Sub SetStatusColor(ByVal rng As Range, ByVal status As StatusColor)
    Dim themeColor As XlThemeColor
    
    Select Case status
        Case StatusColor.StatusDefault
            themeColor = xlThemeColorDark1
        Case StatusColor.StatusProcessing
            themeColor = xlThemeColorAccent6
        Case StatusColor.StatusComplete
            themeColor = xlThemeColorAccent3
        Case Else
            Exit Sub
    End Select
    
    SetBackgroundColor rng, themeColor
End Sub
