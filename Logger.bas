Attribute VB_Name = "Logger"
Option Explicit

'===============================================================================
' МОДУЛЬ: Logger
' Описание: Централизованное логирование с уровнями и форматированием
' Версия: 1.0
'===============================================================================

Private m_minLevel As LogLevel
Private m_enableFileLog As Boolean
Private m_logFilePath As String

'-------------------------------------------------------------------------------
' Инициализация логгера
'-------------------------------------------------------------------------------
Public Sub Initialize(Optional ByVal minLevel As LogLevel = LogInfo, _
                      Optional ByVal enableFileLog As Boolean = False, _
                      Optional ByVal logFilePath As String = "")
    m_minLevel = minLevel
    m_enableFileLog = enableFileLog
    
    If Len(logFilePath) > 0 Then
        m_logFilePath = logFilePath
    Else
        m_logFilePath = ThisWorkbook.Path & "\vba_log.txt"
    End If
End Sub

'-------------------------------------------------------------------------------
' Логирование сообщения
'-------------------------------------------------------------------------------
Public Sub Log(ByVal level As LogLevel, ByVal source As String, ByVal message As String)
    If level < m_minLevel Then Exit Sub
    
    Dim formattedMessage As String
    formattedMessage = FormatLogMessage(level, source, message)
    
    ' Вывод в Immediate Window
    Debug.Print formattedMessage
    
    ' Вывод в файл если включено
    If m_enableFileLog Then
        WriteToFile formattedMessage
    End If
End Sub

'-------------------------------------------------------------------------------
' Сокращённые методы логирования
'-------------------------------------------------------------------------------
Public Sub LogDebug(ByVal source As String, ByVal message As String)
    Log LogLevel.LogDebug, source, message
End Sub

Public Sub LogInfo(ByVal source As String, ByVal message As String)
    Log LogLevel.LogInfo, source, message
End Sub

Public Sub LogWarning(ByVal source As String, ByVal message As String)
    Log LogLevel.LogWarning, source, message
End Sub

Public Sub LogError(ByVal source As String, ByVal message As String)
    Log LogLevel.LogError, source, message
End Sub

'-------------------------------------------------------------------------------
' Логирование ошибки с деталями
'-------------------------------------------------------------------------------
Public Sub LogException(ByVal source As String, _
                        Optional ByVal additionalInfo As String = "")
    Dim message As String
    message = "Error #" & Err.Number & ": " & Err.Description
    
    If Erl > 0 Then
        message = message & " (Line: " & Erl & ")"
    End If
    
    If Len(additionalInfo) > 0 Then
        message = message & " | " & additionalInfo
    End If
    
    Log LogLevel.LogError, source, message
End Sub

'-------------------------------------------------------------------------------
' Форматирование сообщения
'-------------------------------------------------------------------------------
Private Function FormatLogMessage(ByVal level As LogLevel, _
                                   ByVal source As String, _
                                   ByVal message As String) As String
    Dim levelStr As String
    
    Select Case level
        Case LogLevel.LogDebug: levelStr = "DEBUG"
        Case LogLevel.LogInfo: levelStr = "INFO "
        Case LogLevel.LogWarning: levelStr = "WARN "
        Case LogLevel.LogError: levelStr = "ERROR"
        Case Else: levelStr = "???"
    End Select
    
    FormatLogMessage = Format(Now, "yyyy-mm-dd hh:mm:ss") & " | " & _
                       levelStr & " | " & source & " | " & message
End Function

'-------------------------------------------------------------------------------
' Запись в файл
'-------------------------------------------------------------------------------
Private Sub WriteToFile(ByVal message As String)
    On Error Resume Next
    
    Dim fileNum As Integer
    fileNum = FreeFile
    
    Open m_logFilePath For Append As #fileNum
    Print #fileNum, message
    Close #fileNum
    
    On Error GoTo 0
End Sub
