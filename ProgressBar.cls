VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ProgressBar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'===============================================================================
' КЛАСС: ProgressBar
' Описание: Визуальный индикатор прогресса в статусной строке Excel
'===============================================================================

Private Const BAR_LENGTH As Long = 40
Private Const CHAR_FILLED As Long = &H25A0   ' ¦
Private Const CHAR_EMPTY As Long = &H25A1    ' ?

Private m_currentValue As Long
Private m_maxValue As Long
Private m_caption As String
Private m_startTime As Double
Private m_showPercent As Boolean
Private m_showETA As Boolean

'-------------------------------------------------------------------------------
' Инициализация прогресс-бара
'-------------------------------------------------------------------------------
Public Sub Initialize(ByVal maxValue As Long, _
                      Optional ByVal caption As String = "", _
                      Optional ByVal showPercent As Boolean = True, _
                      Optional ByVal showETA As Boolean = False)
    
    If maxValue <= 0 Then maxValue = 1
    
    m_maxValue = maxValue
    m_currentValue = 0
    m_caption = caption
    m_showPercent = showPercent
    m_showETA = showETA
    m_startTime = Timer
    
    Render
End Sub

'-------------------------------------------------------------------------------
' Увеличивает счётчик на 1 и обновляет отображение
'-------------------------------------------------------------------------------
Public Sub Increment(Optional ByVal stepValue As Long = 1)
    m_currentValue = m_currentValue + stepValue
    
    If m_currentValue > m_maxValue Then
        m_currentValue = m_maxValue
    End If
    
    Render
End Sub

'-------------------------------------------------------------------------------
' Устанавливает текущее значение напрямую
'-------------------------------------------------------------------------------
Public Sub SetValue(ByVal value As Long)
    m_currentValue = value
    
    If m_currentValue < 0 Then m_currentValue = 0
    If m_currentValue > m_maxValue Then m_currentValue = m_maxValue
    
    Render
End Sub

'-------------------------------------------------------------------------------
' Устанавливает подпись
'-------------------------------------------------------------------------------
Public Property Let caption(ByVal value As String)
    m_caption = value
    Render
End Property

Public Property Get caption() As String
    caption = m_caption
End Property

'-------------------------------------------------------------------------------
' Возвращает текущий прогресс в процентах
'-------------------------------------------------------------------------------
Public Property Get percentComplete() As Double
    If m_maxValue = 0 Then
        percentComplete = 0
    Else
        percentComplete = (m_currentValue / m_maxValue) * 100
    End If
End Property

'-------------------------------------------------------------------------------
' Отрисовка прогресс-бара
'-------------------------------------------------------------------------------
Private Sub Render()
    Dim filledCount As Long
    Dim emptyCount As Long
    Dim progressBar As String
    Dim statusText As String
    
    If m_maxValue > 0 Then
        filledCount = CLng((BAR_LENGTH * m_currentValue) / m_maxValue)
    Else
        filledCount = 0
    End If
    
    emptyCount = BAR_LENGTH - filledCount
    
    progressBar = String(filledCount, ChrW(CHAR_FILLED)) & _
                  String(emptyCount, ChrW(CHAR_EMPTY))
    
    statusText = progressBar
    
    If m_showPercent Then
        statusText = statusText & " " & Format(percentComplete, "0") & "%"
    End If
    
    If m_showETA And m_currentValue > 0 Then
        statusText = statusText & " ETA: " & FormatETA()
    End If
    
    If Len(m_caption) > 0 Then
        statusText = statusText & " | " & m_caption
    End If
    
    Application.StatusBar = statusText
End Sub

'-------------------------------------------------------------------------------
' Вычисление оставшегося времени
'-------------------------------------------------------------------------------
Private Function FormatETA() As String
    Dim elapsedSeconds As Double
    Dim remainingSeconds As Double
    Dim remainingItems As Long
    
    elapsedSeconds = Timer - m_startTime
    remainingItems = m_maxValue - m_currentValue
    
    If m_currentValue > 0 Then
        remainingSeconds = (elapsedSeconds / m_currentValue) * remainingItems
    Else
        remainingSeconds = 0
    End If
    
    If remainingSeconds < 60 Then
        FormatETA = Format(remainingSeconds, "0") & "с"
    ElseIf remainingSeconds < 3600 Then
        FormatETA = Format(remainingSeconds \ 60, "0") & "м " & _
                    Format(remainingSeconds Mod 60, "0") & "с"
    Else
        FormatETA = Format(remainingSeconds \ 3600, "0") & "ч " & _
                    Format((remainingSeconds Mod 3600) \ 60, "0") & "м"
    End If
End Function

'-------------------------------------------------------------------------------
' Сброс и скрытие прогресс-бара
'-------------------------------------------------------------------------------
Public Sub Reset()
    m_currentValue = 0
    m_maxValue = 0
    m_caption = ""
    Application.StatusBar = False
End Sub

'-------------------------------------------------------------------------------
' Завершение работы с прогресс-баром
'-------------------------------------------------------------------------------
Public Sub Complete(Optional ByVal message As String = "Готово!")
    m_currentValue = m_maxValue
    m_caption = message
    Render
    
    ' Небольшая пауза для отображения финального состояния
    DoEvents
End Sub

Private Sub Class_Terminate()
    Application.StatusBar = False
End Sub


