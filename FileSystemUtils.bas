Attribute VB_Name = "FileSystemUtils"
Option Explicit

'===============================================================================
' МОДУЛЬ: FileSystemUtils
' Описание: Утилиты для работы с файловой системой
'===============================================================================

'-------------------------------------------------------------------------------
' Создание вложенных папок (рекурсивно)
' @param path - полный путь к папке
' @return True если успешно создано или уже существует
'-------------------------------------------------------------------------------
Public Function CreateFolders(ByVal path As String) As Boolean
    On Error GoTo ErrorHandler
    
    ' Удаляем завершающий слэш если есть
    If Right(path, 1) = "\" Then
        path = Left(path, Len(path) - 1)
    End If
    
    ' Проверяем существование
    If FolderExists(path) Then
        CreateFolders = True
        Exit Function
    End If
    
    ' Используем стек для обхода пути
    Dim pathStack(0 To 20) As String
    Dim stackTop As Long
    Dim maxIterations As Long
    
    stackTop = 0
    maxIterations = 20
    pathStack(stackTop) = path
    
    On Error Resume Next
    
    Do
        Err.Clear
        MkDir pathStack(stackTop)
        
        If Err.Number = 76 Then  ' Path not found - нужно создать родительскую папку
            If stackTop >= UBound(pathStack) Then
                ' Защита от бесконечного цикла
                CreateFolders = False
                Exit Function
            End If
            
            ' Добавляем родительскую папку в стек
            pathStack(stackTop + 1) = ParentFolder(pathStack(stackTop))
            stackTop = stackTop + 1
            
        ElseIf Err.Number = 0 Or Err.Number = 75 Then  ' Успех или уже существует
            stackTop = stackTop - 1
        Else
            ' Другая ошибка
            CreateFolders = False
            Exit Function
        End If
        
        maxIterations = maxIterations - 1
        
    Loop Until stackTop < 0 Or maxIterations <= 0
    
    On Error GoTo 0
    
    CreateFolders = (stackTop < 0)
    Exit Function
    
ErrorHandler:
    Debug.Print "CreateFolders Error: " & Err.Description
    CreateFolders = False
End Function

'-------------------------------------------------------------------------------
' Проверка существования папки
' @param path - путь к папке
' @return True если папка существует
'-------------------------------------------------------------------------------
Public Function FolderExists(ByVal path As String) As Boolean
    On Error Resume Next
    FolderExists = (GetAttr(path) And vbDirectory) = vbDirectory
    On Error GoTo 0
End Function

'-------------------------------------------------------------------------------
' Проверка существования файла
' @param path - путь к файлу
' @return True если файл существует
'-------------------------------------------------------------------------------
Public Function FileExists(ByVal path As String) As Boolean
    On Error Resume Next
    FileExists = (GetAttr(path) And vbDirectory) = 0
    If Err.Number <> 0 Then FileExists = False
    On Error GoTo 0
End Function

'-------------------------------------------------------------------------------
' Получение родительской папки
' @param path - путь
' @return путь к родительской папке
'-------------------------------------------------------------------------------
Public Function ParentFolder(ByVal path As String) As String
    Dim pos As Long
    
    ' Удаляем завершающий слэш
    If Right(path, 1) = "\" Then
        path = Left(path, Len(path) - 1)
    End If
    
    pos = InStrRev(path, "\")
    
    If pos > 0 Then
        ParentFolder = Left(path, pos - 1)
    Else
        ParentFolder = ""
    End If
End Function

'-------------------------------------------------------------------------------
' Извлечение имени файла из пути
' @param path - полный путь
' @return имя файла с расширением
'-------------------------------------------------------------------------------
Public Function ExtractFileName(ByVal path As String) As String
    Dim pos As Long
    pos = InStrRev(path, "\")
    
    If pos > 0 Then
        ExtractFileName = Mid(path, pos + 1)
    Else
        ExtractFileName = path
    End If
End Function

'-------------------------------------------------------------------------------
' Извлечение расширения файла
' @param path - путь или имя файла
' @return расширение без точки
'-------------------------------------------------------------------------------
Public Function GetFileExtension(ByVal path As String) As String
    Dim fileName As String
    Dim pos As Long
    
    fileName = ExtractFileName(path)
    pos = InStrRev(fileName, ".")
    
    If pos > 0 Then
        GetFileExtension = Mid(fileName, pos + 1)
    Else
        GetFileExtension = ""
    End If
End Function

'-------------------------------------------------------------------------------
' Извлечение имени файла без расширения
' @param path - путь или имя файла
' @return имя без расширения
'-------------------------------------------------------------------------------
Public Function GetFileNameWithoutExtension(ByVal path As String) As String
    Dim fileName As String
    Dim pos As Long
    
    fileName = ExtractFileName(path)
    pos = InStrRev(fileName, ".")
    
    If pos > 0 Then
        GetFileNameWithoutExtension = Left(fileName, pos - 1)
    Else
        GetFileNameWithoutExtension = fileName
    End If
End Function

'-------------------------------------------------------------------------------
' Объединение путей
' @param basePath - базовый путь
' @param subPath - подпуть или имя файла
' @return объединённый путь
'-------------------------------------------------------------------------------
Public Function CombinePath(ByVal basePath As String, _
                            ByVal subPath As String) As String
    
    ' Удаляем слэш в конце basePath
    If Len(basePath) > 0 And Right(basePath, 1) = "\" Then
        basePath = Left(basePath, Len(basePath) - 1)
    End If
    
    ' Удаляем слэш в начале subPath
    If Len(subPath) > 0 And Left(subPath, 1) = "\" Then
        subPath = Mid(subPath, 2)
    End If
    
    If Len(basePath) = 0 Then
        CombinePath = subPath
    ElseIf Len(subPath) = 0 Then
        CombinePath = basePath
    Else
        CombinePath = basePath & "\" & subPath
    End If
End Function

'-------------------------------------------------------------------------------
' Гарантирует наличие слэша в конце пути
' @param path - путь
' @return путь со слэшем в конце
'-------------------------------------------------------------------------------
Public Function EnsureTrailingSlash(ByVal path As String) As String
    If Len(path) > 0 And Right(path, 1) <> "\" Then
        EnsureTrailingSlash = path & "\"
    Else
        EnsureTrailingSlash = path
    End If
End Function

'-------------------------------------------------------------------------------
' Безопасное удаление файла
' @param path - путь к файлу
' @return True если файл удалён или не существовал
'-------------------------------------------------------------------------------
Public Function SafeDeleteFile(ByVal path As String) As Boolean
    On Error Resume Next
    
    If Not FileExists(path) Then
        SafeDeleteFile = True
        Exit Function
    End If
    
    Kill path
    SafeDeleteFile = (Err.Number = 0)
    
    On Error GoTo 0
End Function
