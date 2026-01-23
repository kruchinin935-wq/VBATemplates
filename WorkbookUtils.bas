Attribute VB_Name = "WorkbookUtils"
Option Explicit

'===============================================================================
' МОДУЛЬ: WorkbookUtils
' Описание: Утилиты для работы с книгами Excel
' Версия: 2.0
'===============================================================================

'-------------------------------------------------------------------------------
' Проверяет, открыта ли рабочая книга
'-------------------------------------------------------------------------------
Public Function IsWorkbookOpen(ByVal wbName As String) As Boolean
    On Error Resume Next
    IsWorkbookOpen = Not (Workbooks(wbName) Is Nothing)
    On Error GoTo 0
End Function

'-------------------------------------------------------------------------------
' Безопасно получает лист из рабочей книги
'-------------------------------------------------------------------------------
Public Function GetWorksheetSafe(ByVal wb As Workbook, _
                                  ByVal sheetName As String) As Worksheet
    On Error Resume Next
    Set GetWorksheetSafe = wb.Sheets(sheetName)
    On Error GoTo 0
End Function

'-------------------------------------------------------------------------------
' Безопасно открывает рабочую книгу
'-------------------------------------------------------------------------------
Public Function OpenWorkbookSafe(ByVal filePath As String, _
                                  Optional ByVal updateLinks As Boolean = False, _
                                  Optional ByVal readOnly As Boolean = False) As Workbook
    On Error Resume Next
    Set OpenWorkbookSafe = Workbooks.Open( _
        Filename:=filePath, _
        UpdateLinks:=updateLinks, _
        ReadOnly:=readOnly)
    On Error GoTo 0
End Function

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
' Добавление листа в конец книги
'-------------------------------------------------------------------------------
Public Function AddSheetLast(ByVal wb As Workbook, _
                              Optional ByVal sheetName As String = "") As Worksheet
    
    If wb Is Nothing Then Exit Function
    
    Dim newSheet As Worksheet
    Set newSheet = wb.Sheets.Add(After:=wb.Sheets(wb.Sheets.Count))
    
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
    Set ws = wb.Sheets(sheetName)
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

'-------------------------------------------------------------------------------
' Скрытие всех листов кроме указанного
'-------------------------------------------------------------------------------
Public Sub HideAllSheetsExcept(ByVal wb As Workbook, _
                               ByVal visibleSheetName As String)
    If wb Is Nothing Then Exit Sub
    
    Dim ws As Worksheet
    
    On Error Resume Next
    For Each ws In wb.Worksheets
        If ws.Name <> visibleSheetName Then
            ws.Visible = xlSheetHidden
        Else
            ws.Visible = xlSheetVisible
        End If
    Next ws
    On Error GoTo 0
End Sub

'-------------------------------------------------------------------------------
' Получает или создаёт лист
'-------------------------------------------------------------------------------
Public Function GetOrCreateSheet(ByVal wb As Workbook, _
                                  ByVal sheetName As String) As Worksheet
    
    If wb Is Nothing Then Exit Function
    
    On Error Resume Next
    
    Dim ws As Worksheet
    Set ws = wb.Sheets(sheetName)
    
    If ws Is Nothing Then
        Set ws = AddSheetLast(wb, sheetName)
    End If
    
    Set GetOrCreateSheet = ws
    
    On Error GoTo 0
End Function
