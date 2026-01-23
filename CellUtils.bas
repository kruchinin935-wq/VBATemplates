Attribute VB_Name = "CellUtils"
Option Explicit

'===============================================================================
' МОДУЛЬ: CellUtils
' Описание: Утилиты для безопасной работы с ячейками
' Версия: 1.0
'===============================================================================

'-------------------------------------------------------------------------------
' Проверяет, пуста ли ячейка
'-------------------------------------------------------------------------------
Public Function IsEmptyCell(ByVal cell As Range) As Boolean
    If cell Is Nothing Then
        IsEmptyCell = True
    Else
        IsEmptyCell = (Len(Trim(CStr(cell.Value))) = 0)
    End If
End Function

'-------------------------------------------------------------------------------
' Безопасно получает строковое значение ячейки
'-------------------------------------------------------------------------------
Public Function SafeCellValue(ByVal cell As Range, _
                              Optional ByVal defaultValue As String = "") As String
    On Error Resume Next
    
    If cell Is Nothing Then
        SafeCellValue = defaultValue
        Exit Function
    End If
    
    SafeCellValue = CStr(cell.Value)
    
    If Err.Number <> 0 Then
        SafeCellValue = defaultValue
    End If
    
    On Error GoTo 0
End Function

'-------------------------------------------------------------------------------
' Безопасно получает числовое значение ячейки
'-------------------------------------------------------------------------------
Public Function SafeNumericValue(ByVal cell As Range, _
                                  Optional ByVal defaultValue As Double = 0) As Double
    On Error Resume Next
    
    If cell Is Nothing Then
        SafeNumericValue = defaultValue
        Exit Function
    End If
    
    SafeNumericValue = CDbl(cell.Value)
    
    If Err.Number <> 0 Then
        SafeNumericValue = defaultValue
    End If
    
    On Error GoTo 0
End Function

'-------------------------------------------------------------------------------
' Безопасно получает дату из ячейки
'-------------------------------------------------------------------------------
Public Function SafeDateValue(ByVal cell As Range, _
                               Optional ByVal defaultValue As Date = 0) As Date
    On Error Resume Next
    
    If cell Is Nothing Then
        If defaultValue = 0 Then
            SafeDateValue = Date
        Else
            SafeDateValue = defaultValue
        End If
        Exit Function
    End If
    
    SafeDateValue = CDate(cell.Value)
    
    If Err.Number <> 0 Then
        If defaultValue = 0 Then
            SafeDateValue = Date
        Else
            SafeDateValue = defaultValue
        End If
    End If
    
    On Error GoTo 0
End Function

'-------------------------------------------------------------------------------
' Безопасно получает логическое значение
'-------------------------------------------------------------------------------
Public Function SafeBoolValue(ByVal cell As Range, _
                               Optional ByVal defaultValue As Boolean = False) As Boolean
    On Error Resume Next
    
    If cell Is Nothing Then
        SafeBoolValue = defaultValue
        Exit Function
    End If
    
    SafeBoolValue = CBool(cell.Value)
    
    If Err.Number <> 0 Then
        SafeBoolValue = defaultValue
    End If
    
    On Error GoTo 0
End Function

'-------------------------------------------------------------------------------
' Находит все ячейки с заданным значением
'-------------------------------------------------------------------------------
Public Function FindAllCells(ByVal ws As Worksheet, _
                             ByVal searchRange As String, _
                             ByVal searchValue As String) As Collection
    Dim result As New Collection
    Dim foundCell As Range
    Dim firstAddress As String
    
    On Error Resume Next
    
    Set foundCell = ws.Range(searchRange).Find(What:=searchValue, LookAt:=xlWhole)
    
    If Not foundCell Is Nothing Then
        firstAddress = foundCell.Address
        Do
            result.Add foundCell
            Set foundCell = ws.Range(searchRange).FindNext(foundCell)
        Loop While Not foundCell Is Nothing And foundCell.Address <> firstAddress
    End If
    
    On Error GoTo 0
    
    Set FindAllCells = result
End Function

'-------------------------------------------------------------------------------
' Находит первую ячейку с заданным значением
'-------------------------------------------------------------------------------
Public Function FindFirstCell(ByVal ws As Worksheet, _
                              ByVal searchRange As String, _
                              ByVal searchValue As String) As Range
    On Error Resume Next
    Set FindFirstCell = ws.Range(searchRange).Find(What:=searchValue, LookAt:=xlWhole)
    On Error GoTo 0
End Function
