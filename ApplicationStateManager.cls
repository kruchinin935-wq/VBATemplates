VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ApplicationStateManager"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'===============================================================================
' КЛАСС: ApplicationStateManager
' Описание: Управление состоянием Application и Workbook для оптимизации
'           производительности при массовых операциях
'===============================================================================

' --- Состояние Application ---
Private Type TApplicationState
    AlertBeforeOverwriting As Boolean
    AskToUpdateLinks As Boolean
    AutomationSecurity As MsoAutomationSecurity
    displayAlerts As Boolean
    EnableAnimations As Boolean
    EnableEvents As Boolean
    EnableLargeOperationAlert As Boolean
    BackgroundChecking As Boolean
    EvaluateToError As Boolean
    TextDate As Boolean
    NumberAsText As Boolean
    InconsistentFormula As Boolean
    OmittedCells As Boolean
    UnlockedFormulaCells As Boolean
    ListDataValidation As Boolean
    IgnoreRemoteRequests As Boolean
    Interactive As Boolean
    ScreenUpdating As Boolean
    ShowStartupDialog As Boolean
    Visible As Boolean
    Calculation As XlCalculation
End Type

' --- Состояние Workbook ---
Private Type TWorkbookState
    DoNotPromptForConvert As Boolean
    EnableAutoRecover As Boolean
    KeepChangeHistory As Boolean
End Type

Private m_appState As TApplicationState
Private m_wbState As TWorkbookState
Private m_workbook As Workbook
Private m_isAppStateSaved As Boolean
Private m_isWbStateSaved As Boolean

'-------------------------------------------------------------------------------
' Сохраняет текущее состояние Application
'-------------------------------------------------------------------------------
Public Sub SaveApplicationState()
    With Application
        m_appState.AlertBeforeOverwriting = .AlertBeforeOverwriting
        m_appState.AskToUpdateLinks = .AskToUpdateLinks
        m_appState.AutomationSecurity = .AutomationSecurity
        m_appState.displayAlerts = .displayAlerts
        m_appState.EnableAnimations = .EnableAnimations
        m_appState.EnableEvents = .EnableEvents
        m_appState.EnableLargeOperationAlert = .EnableLargeOperationAlert
        
        With .ErrorCheckingOptions
            m_appState.BackgroundChecking = .BackgroundChecking
            m_appState.EvaluateToError = .EvaluateToError
            m_appState.TextDate = .TextDate
            m_appState.NumberAsText = .NumberAsText
            m_appState.InconsistentFormula = .InconsistentFormula
            m_appState.OmittedCells = .OmittedCells
            m_appState.UnlockedFormulaCells = .UnlockedFormulaCells
            m_appState.ListDataValidation = .ListDataValidation
        End With
        
        m_appState.IgnoreRemoteRequests = .IgnoreRemoteRequests
        m_appState.Interactive = .Interactive
        m_appState.ScreenUpdating = .ScreenUpdating
        m_appState.ShowStartupDialog = .ShowStartupDialog
        m_appState.Visible = .Visible
        m_appState.Calculation = .Calculation
    End With
    
    m_isAppStateSaved = True
End Sub

'-------------------------------------------------------------------------------
' Восстанавливает сохранённое состояние Application
'-------------------------------------------------------------------------------
Public Sub RestoreApplicationState()
    If Not m_isAppStateSaved Then Exit Sub
    
    With Application
        .AlertBeforeOverwriting = m_appState.AlertBeforeOverwriting
        .AskToUpdateLinks = m_appState.AskToUpdateLinks
        .AutomationSecurity = m_appState.AutomationSecurity
        .displayAlerts = m_appState.displayAlerts
        .EnableAnimations = m_appState.EnableAnimations
        .EnableEvents = m_appState.EnableEvents
        .EnableLargeOperationAlert = m_appState.EnableLargeOperationAlert
        
        With .ErrorCheckingOptions
            .BackgroundChecking = m_appState.BackgroundChecking
            .EvaluateToError = m_appState.EvaluateToError
            .TextDate = m_appState.TextDate
            .NumberAsText = m_appState.NumberAsText
            .InconsistentFormula = m_appState.InconsistentFormula
            .OmittedCells = m_appState.OmittedCells
            .UnlockedFormulaCells = m_appState.UnlockedFormulaCells
            .ListDataValidation = m_appState.ListDataValidation
        End With
        
        .IgnoreRemoteRequests = m_appState.IgnoreRemoteRequests
        .Interactive = m_appState.Interactive
        .ScreenUpdating = m_appState.ScreenUpdating
        .ShowStartupDialog = m_appState.ShowStartupDialog
        .Visible = m_appState.Visible
        .Calculation = m_appState.Calculation
    End With
    
    Application.StatusBar = False
End Sub

'-------------------------------------------------------------------------------
' Отключает все функции Application для максимальной производительности
'-------------------------------------------------------------------------------
Public Sub DisableApplicationFeatures()
    With Application
        .AlertBeforeOverwriting = False
        .AskToUpdateLinks = False
        .AutomationSecurity = msoAutomationSecurityForceDisable
        .displayAlerts = False
        .EnableAnimations = False
        .EnableEvents = False
        .EnableLargeOperationAlert = False
        
        With .ErrorCheckingOptions
            .BackgroundChecking = False
            .EvaluateToError = False
            .TextDate = False
            .NumberAsText = False
            .InconsistentFormula = False
            .OmittedCells = False
            .UnlockedFormulaCells = False
            .ListDataValidation = False
        End With
        
        .IgnoreRemoteRequests = True
        .Interactive = False
        .ScreenUpdating = False
        .ShowStartupDialog = False
        .Calculation = xlCalculationManual
    End With
End Sub

'-------------------------------------------------------------------------------
' Включает все функции Application (стандартное состояние)
'-------------------------------------------------------------------------------
Public Sub EnableApplicationFeatures()
    With Application
        .AlertBeforeOverwriting = True
        .AskToUpdateLinks = True
        .AutomationSecurity = msoAutomationSecurityByUI
        .displayAlerts = True
        .EnableAnimations = True
        .EnableEvents = True
        .EnableLargeOperationAlert = True
        .IgnoreRemoteRequests = True
        .Interactive = True
        .ScreenUpdating = True
        .Calculation = xlCalculationAutomatic
    End With
End Sub

'-------------------------------------------------------------------------------
' Сохраняет состояние книги
'-------------------------------------------------------------------------------
Public Sub SaveWorkbookState(wb As Workbook)
    Set m_workbook = wb
    
    With wb
        m_wbState.DoNotPromptForConvert = .DoNotPromptForConvert
        m_wbState.EnableAutoRecover = .EnableAutoRecover
        m_wbState.KeepChangeHistory = .KeepChangeHistory
    End With
    
    m_isWbStateSaved = True
End Sub

'-------------------------------------------------------------------------------
' Восстанавливает состояние книги
'-------------------------------------------------------------------------------
Public Sub RestoreWorkbookState()
    If Not m_isWbStateSaved Then Exit Sub
    If m_workbook Is Nothing Then Exit Sub
    
    With m_workbook
        .DoNotPromptForConvert = m_wbState.DoNotPromptForConvert
        .EnableAutoRecover = m_wbState.EnableAutoRecover
        .KeepChangeHistory = m_wbState.KeepChangeHistory
    End With
End Sub

'-------------------------------------------------------------------------------
' Отключает функции книги для производительности
'-------------------------------------------------------------------------------
Public Sub DisableWorkbookFeatures(wb As Workbook)
    With wb
        .DoNotPromptForConvert = True
        .EnableAutoRecover = False
        .KeepChangeHistory = False
    End With
End Sub

'-------------------------------------------------------------------------------
' Выполняет действие с отключёнными функциями Application
' Автоматически восстанавливает состояние после выполнения
'-------------------------------------------------------------------------------
Public Sub ExecuteWithDisabledFeatures(callback As String, Optional callbackModule As String = "Main")
    On Error GoTo ErrorHandler
    
    SaveApplicationState
    DisableApplicationFeatures
    
    Application.Run callbackModule & "." & callback
    
Finally:
    RestoreApplicationState
    Exit Sub
    
ErrorHandler:
    Debug.Print "ExecuteWithDisabledFeatures Error: " & Err.Description
    Resume Finally
End Sub

Private Sub Class_Terminate()
    If m_isAppStateSaved Then RestoreApplicationState
    If m_isWbStateSaved Then RestoreWorkbookState
End Sub

