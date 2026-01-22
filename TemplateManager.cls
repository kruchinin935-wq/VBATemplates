VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "TemplateManager"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'===============================================================================
' КЛАСС: TemplateManager
' Описание: Управление кэшем открытых книг-шаблонов
'===============================================================================

Private m_workbookCache As Scripting.Dictionary
Private m_defaultIsAddin As Boolean

'===============================================================================
' ПУБЛИЧНЫЕ МЕТОДЫ
'===============================================================================

'-------------------------------------------------------------------------------
' Получение книги шаблона (с кэшированием)
' @param template - объект Template с путём к файлу
' @param isAddin - открыть как надстройку (скрыто)
' @return Workbook - открытая книга шаблона
'-------------------------------------------------------------------------------
Public Function GetWorkbook(ByVal template As template, _
                            Optional ByVal isAddin As Boolean = True) As Workbook
    
    Dim path As String
    path = template.filePath
    
    If Len(path) = 0 Then
        Err.Raise vbObjectError + 2001, "TemplateManager.GetWorkbook", _
            "Путь к шаблону не указан"
    End If
    
    Dim wb As Workbook
    
    ' Проверяем кэш
    If m_workbookCache.Exists(path) Then
        Set wb = m_workbookCache(path)
        
        ' Проверяем, что книга всё ещё открыта
        If Not IsWorkbookOpen(wb) Then
            m_workbookCache.Remove path
            Set wb = Nothing
        End If
    End If
    
    ' Открываем если не в кэше
    If wb Is Nothing Then
        Set wb = OpenWorkbook(path)
        Set m_workbookCache(path) = wb
    End If
    
    ' Устанавливаем режим отображения
    wb.isAddin = isAddin
    
    Set GetWorkbook = wb
End Function

'-------------------------------------------------------------------------------
' Проверка, открыта ли книга с указанным путём
'-------------------------------------------------------------------------------
Public Function IsTemplateOpen(ByVal path As String) As Boolean
    If m_workbookCache.Exists(path) Then
        IsTemplateOpen = IsWorkbookOpen(m_workbookCache(path))
    Else
        IsTemplateOpen = False
    End If
End Function

'-------------------------------------------------------------------------------
' Закрытие всех открытых шаблонов
' @param saveChanges - сохранять ли изменения перед закрытием
'-------------------------------------------------------------------------------
Public Sub CloseAll(Optional ByVal saveChanges As Boolean = False)
    Dim path As Variant
    Dim wb As Workbook
    
    For Each path In m_workbookCache.keys
        Set wb = m_workbookCache(path)
        
        If IsWorkbookOpen(wb) Then
            On Error Resume Next
            wb.Close saveChanges
            On Error GoTo 0
        End If
        
        Set wb = Nothing
    Next path
    
    m_workbookCache.RemoveAll
End Sub

'-------------------------------------------------------------------------------
' Закрытие конкретного шаблона
'-------------------------------------------------------------------------------
Public Sub CloseTemplate(ByVal path As String, _
                         Optional ByVal saveChanges As Boolean = False)
    
    If Not m_workbookCache.Exists(path) Then Exit Sub
    
    Dim wb As Workbook
    Set wb = m_workbookCache(path)
    
    If IsWorkbookOpen(wb) Then
        On Error Resume Next
        wb.Close saveChanges
        On Error GoTo 0
    End If
    
    m_workbookCache.Remove path
End Sub

'-------------------------------------------------------------------------------
' Сохранение всех открытых шаблонов
'-------------------------------------------------------------------------------
Public Sub SaveAll()
    Dim path As Variant
    Dim wb As Workbook
    
    For Each path In m_workbookCache.keys
        Set wb = m_workbookCache(path)
        
        If IsWorkbookOpen(wb) Then
            On Error Resume Next
            wb.Save
            On Error GoTo 0
        End If
    Next path
End Sub

'-------------------------------------------------------------------------------
' Количество открытых шаблонов
'-------------------------------------------------------------------------------
Public Property Get count() As Long
    count = m_workbookCache.count
End Property

'===============================================================================
' ПРИВАТНЫЕ МЕТОДЫ
'===============================================================================

'-------------------------------------------------------------------------------
' Открытие книги шаблона
'-------------------------------------------------------------------------------
Private Function OpenWorkbook(ByVal path As String) As Workbook
    On Error GoTo ErrorHandler
    
    Dim wb As Workbook
    
    ' Пытаемся открыть файл
    Set wb = Workbooks.Open( _
        fileName:=path, _
        UpdateLinks:=False, _
        ReadOnly:=False, _
        IgnoreReadOnlyRecommended:=True)
    
    If Not wb Is Nothing Then
        Set OpenWorkbook = wb
        Exit Function
    End If
    
    ' Если не удалось открыть, пробуем найти уже открытую книгу по имени
    Dim fileName As String
    fileName = ExtractFileName(path)
    
    On Error Resume Next
    Set wb = Workbooks(fileName)
    On Error GoTo 0
    
    If Not wb Is Nothing Then
        Set OpenWorkbook = wb
        Exit Function
    End If
    
ErrorHandler:
    Err.Raise vbObjectError + 2002, "TemplateManager.OpenWorkbook", _
        "Не удалось открыть шаблон: " & path & vbCrLf & _
        "Ошибка: " & Err.Description
End Function

'-------------------------------------------------------------------------------
' Проверка, что книга всё ещё открыта
'-------------------------------------------------------------------------------
Private Function IsWorkbookOpen(ByVal wb As Workbook) As Boolean
    On Error Resume Next
    
    If wb Is Nothing Then
        IsWorkbookOpen = False
        Exit Function
    End If
    
    Dim testName As String
    testName = wb.Name
    
    IsWorkbookOpen = (Err.Number = 0)
    
    On Error GoTo 0
End Function

'-------------------------------------------------------------------------------
' Извлечение имени файла из полного пути
'-------------------------------------------------------------------------------
Private Function ExtractFileName(ByVal path As String) As String
    Dim pos As Long
    pos = InStrRev(path, "\")
    
    If pos > 0 Then
        ExtractFileName = Mid(path, pos + 1)
    Else
        ExtractFileName = path
    End If
End Function

'===============================================================================
' ИНИЦИАЛИЗАЦИЯ/ЗАВЕРШЕНИЕ
'===============================================================================

Private Sub Class_Initialize()
    Set m_workbookCache = New Scripting.Dictionary
    m_defaultIsAddin = True
End Sub

Private Sub Class_Terminate()
    CloseAll False
    Set m_workbookCache = Nothing
End Sub


