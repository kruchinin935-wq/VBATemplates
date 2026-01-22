Attribute VB_Name = "WorkbookUtils"
Option Explicit

'===============================================================================
' МОДУЛЬ: WorkbookUtils
' Описание: Утилиты для работы с книгами Excel
'===============================================================================

'-------------------------------------------------------------------------------
' Безопасное удаление листа
'-------------------------------------------------------------------------------
Public Function DeleteSheetIfExists(ByVal wb As Workbook, _
                                    ByVal sheetName As String) As Boolean
    On Error Resume Next
    
    If wb Is Nothing Then
        DeleteSheetIfExists = False
        Exit Function
    End If
    
    Dim ws As Worksheet
    Set ws = wb.sheets(sheetName)
    
    If ws Is Nothing Then
        DeleteSheetIfExists = True
        Exit Function
    End If
    
    Dim displayAlerts As Boolean
    displayAlerts = Application.displayAlerts
    Application.displayAlerts = False
    ws.Delete
    Application.displayAlerts = displayAlerts
    
    DeleteSheetIfExists = (Err.Number = 0)
    On Error GoTo 0
End Function

'-------------------------------------------------------------------------------
' Добавление листа в конец книги
'-------------------------------------------------------------------------------
Public Function AddSheetLast(ByVal wb As Workbook, _
                             Optional ByVal sheetName As String = "") As Worksheet
    
    If wb Is Nothing Then Exit Function
    
    Dim newSheet As Worksheet
    Set newSheet = wb.sheets.Add(After:=wb.sheets(wb.sheets.Count))
    
    If Len(sheetName) > 0 Then
        On Error Resume Next
        newSheet.Name = sheetName
        On Error GoTo 0
    End If
    
    Set AddSheetLast = newSheet
End Function

'-------------------------------------------------------------------------------
' Проверка существования листа
'-------------------------------------------------------------------------------
Public Function SheetExists(ByVal wb As Workbook, _
                            ByVal sheetName As String) As Boolean
    On Error Resume Next
    If wb Is Nothing Then Exit Function
    Dim ws As Worksheet
    Set ws = wb.sheets(sheetName)
    SheetExists = Not (ws Is Nothing)
    On Error GoTo 0
End Function

'-------------------------------------------------------------------------------
' Показ всех листов книги
'-------------------------------------------------------------------------------
Public Sub ShowAllSheets(ByVal wb As Workbook)
    If wb Is Nothing Then Exit Sub
    Dim ws As Worksheet
    On Error Resume Next
    For Each ws In wb.Worksheets
        ws.Visible = xlSheetVisible
    Next ws
    On Error GoTo 0
End Sub
