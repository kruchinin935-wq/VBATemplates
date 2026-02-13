Attribute VB_Name = "VBATools"
Option Explicit

'===============================================================================
' МОДУЛЬ: ExportVBA
' Описание: Экспорт VBA модулей для контроля версий
'===============================================================================

'-------------------------------------------------------------------------------
' Экспорт всех модулей VBA в указанную папку
' @param exportPath - путь для экспорта (по умолчанию - папка книги)
'-------------------------------------------------------------------------------
Sub ExportAllModules()
    On Error GoTo ErrorHandler
    Dim exportPath As String
    ' Определяем путь экспорта
    If Len(exportPath) = 0 Then
        exportPath = ThisWorkbook.path & "\VBA_Export\"  'ThisWorkbook.path &
    End If
    
    ' Создаём папку если не существует
    If Not FileSystemUtils.FolderExists(exportPath) Then
        FileSystemUtils.CreateFolders exportPath
    End If
    
    Dim component As VBComponent
    Dim fileName As String
    Dim extension As String
    
    For Each component In ThisWorkbook.VBProject.VBComponents
        
        ' Определяем расширение по типу компонента
        Select Case component.Type
            Case vbext_ct_StdModule
                extension = ".bas"
            Case vbext_ct_ClassModule
                extension = ".cls"
            Case vbext_ct_MSForm
                extension = ".frm"
            Case vbext_ct_Document
                extension = ".cls"
            Case Else
                extension = ".txt"
        End Select
        
        fileName = exportPath & component.Name & extension
        
        On Error Resume Next
        component.Export fileName
        
        If Err.Number = 0 Then
            Debug.Print "Exported: " & component.Name
        Else
            Debug.Print "Failed: " & component.Name & " - " & Err.Description
            Err.Clear
        End If
        On Error GoTo ErrorHandler
        
    Next component
    
    MsgBox "Экспорт завершён в:" & vbCrLf & exportPath, vbInformation
    Exit Sub
    
ErrorHandler:
    MsgBox "Ошибка экспорта: " & Err.Description, vbCritical
End Sub
Sub DeleteAllVBAModules()
    Dim vbProj As VBIDE.VBProject
    Dim vbComp As VBIDE.VBComponent
    Dim i As Long
    
    ' Запрашиваем подтверждение из-за необратимости действия
    If MsgBox("Это удалит ВСЕ модули VBA (модули, классы, формы)." & vbCrLf & _
              "Продолжить?", vbYesNo + vbCritical, "Внимание!") <> vbYes Then Exit Sub
    
    Set vbProj = ThisWorkbook.VBProject
    
    ' Проходим по всем компонентам в обратном порядке (для безопасного удаления)
    For i = vbProj.VBComponents.count To 1 Step -1
    

        
            Set vbComp = vbProj.VBComponents(i)
            If vbComp.Name <> "VBATools" Then
            ' Определяем тип компонента и удаляем разрешенные типы
                Select Case vbComp.Type
                    Case vbext_ct_StdModule, vbext_ct_ClassModule, vbext_ct_MSForm
                        ' Удаляем модуль
                        vbProj.VBComponents.Remove vbComp
                    Case vbext_ct_Document
                        ' Для листов и книги не удаляем сам объект, но очищаем код
                        'vbComp.CodeModule.DeleteLines 1, vbComp.CodeModule.CountOfLines
                End Select
        End If
    Next i
    
    MsgBox "Все модули удалены (код листов и ThisWorkbook очищен).", vbInformation
End Sub


