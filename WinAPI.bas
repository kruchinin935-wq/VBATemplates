Attribute VB_Name = "WinAPI"
Option Explicit

'===============================================================================
' ћќƒ”Ћ№: WinAPI
' ќписание: ќбъ€влени€ Windows API дл€ 32/64-битных систем
'===============================================================================

#If VBA7 Then
    ' ƒл€ 64-битных систем (Office 2010+)
    Public Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As LongPtr)
    Public Declare PtrSafe Function GetTickCount Lib "kernel32" () As Long
#Else
    ' ƒл€ 32-битных систем
    Public Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
    Public Declare Function GetTickCount Lib "kernel32" () As Long
#End If

'-------------------------------------------------------------------------------
' ѕауза выполнени€ (обЄртка дл€ Sleep)
' @param milliseconds - врем€ паузы в миллисекундах
'-------------------------------------------------------------------------------
Public Sub Pause(ByVal milliseconds As Long)
    Sleep milliseconds
End Sub
