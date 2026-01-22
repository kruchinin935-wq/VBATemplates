VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Template"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'===============================================================================
' КЛАСС: Template
' Описание: Представление настроек шаблона заявки
'===============================================================================

' --- Индексы колонок настроек ---
Private Enum TemplateColumn
    ColActive = 1
    ColFilePath = 2
    ColOutputDir = 3
    ColCustomersSheet = 4
    ColReceiversSheet = 5
    ColCompany = 6
    ColRegion = 7
    ColClusters = 8
    ColNTMK = 9
    ColZCMK = 10
    ColNKMK = 11
    ' Колонки фильтров начинаются с 12 и зависят от выбранной компании
    ColFilterBase = 12
End Enum

Private m_row As Range
Private m_id As Long
Private m_columnShift As Long

'===============================================================================
' ПУБЛИЧНЫЕ МЕТОДЫ
'===============================================================================

'-------------------------------------------------------------------------------
' Привязка к строке настроек
'-------------------------------------------------------------------------------
Public Sub Bind(ByVal id As Long, ByVal row As Range)
    m_id = id
    Set m_row = row
    m_columnShift = 0
End Sub

'-------------------------------------------------------------------------------
' Установка смещения колонок для выбранной компании
'-------------------------------------------------------------------------------
Public Sub SetCompanyContext(ByVal companyName As String)
    Select Case companyName
        Case Constants.WS_PRODUCTS_NTMK
            m_columnShift = Constants.SHIFT_NTMK
        Case Constants.WS_PRODUCTS_NKMK
            m_columnShift = Constants.SHIFT_NKMK
        Case Constants.WS_PRODUCTS_ZCMK
            m_columnShift = Constants.SHIFT_ZCMK
        Case Else
            m_columnShift = Constants.SHIFT_NTMK
    End Select
End Sub

'===============================================================================
' СВОЙСТВА - ОСНОВНЫЕ
'===============================================================================

Public Property Get id() As Long
    id = m_id
End Property

Public Property Get IsActive() As Boolean
    IsActive = GetCellValue(TemplateColumn.ColActive) = "1"
End Property

Public Property Get filePath() As String
    filePath = CStr(GetCellValue(TemplateColumn.ColFilePath))
End Property

Public Property Get OutputDirectory() As String
    OutputDirectory = CStr(GetCellValue(TemplateColumn.ColOutputDir))
End Property

'===============================================================================
' СВОЙСТВА - ФЛАГИ КОМПАНИЙ
'===============================================================================

Public Property Get IsNTMK() As Boolean
    IsNTMK = IsYes(GetCellValue(TemplateColumn.ColNTMK))
End Property

Public Property Get IsNKMK() As Boolean
    IsNKMK = IsYes(GetCellValue(TemplateColumn.ColNKMK))
End Property

Public Property Get IsZCMK() As Boolean
    IsZCMK = IsYes(GetCellValue(TemplateColumn.ColZCMK))
End Property

'===============================================================================
' СВОЙСТВА - ФЛАГИ ФИЛЬТРОВ (зависят от выбранной компании)
'===============================================================================

Public Property Get IsRF() As Boolean
    IsRF = IsYes(GetCellValue(TemplateColumn.ColFilterBase + m_columnShift))
End Property

Public Property Get IsSNG() As Boolean
    IsSNG = IsYes(GetCellValue(TemplateColumn.ColFilterBase + 1 + m_columnShift))
End Property

Public Property Get IsBuilding() As Boolean
    IsBuilding = IsYes(GetCellValue(TemplateColumn.ColFilterBase + 2 + m_columnShift))
End Property

Public Property Get IsProm() As Boolean
    IsProm = IsYes(GetCellValue(TemplateColumn.ColFilterBase + 3 + m_columnShift))
End Property

Public Property Get IsTransport() As Boolean
    IsTransport = IsYes(GetCellValue(TemplateColumn.ColFilterBase + 4 + m_columnShift))
End Property

Public Property Get IsMetiz() As Boolean
    IsMetiz = IsYes(GetCellValue(TemplateColumn.ColFilterBase + 5 + m_columnShift))
End Property

'===============================================================================
' СВОЙСТВА - ДИАПАЗОНЫ ДАННЫХ
'===============================================================================

'-------------------------------------------------------------------------------
' Диапазон с данными клиентов
'-------------------------------------------------------------------------------
Public Property Get Customers() As Range
    Dim sheetName As String
    sheetName = CStr(GetCellValue(TemplateColumn.ColCustomersSheet))
    
    On Error Resume Next
    Set Customers = ThisWorkbook.sheets(sheetName).UsedRange
    On Error GoTo 0
End Property

'-------------------------------------------------------------------------------
' Диапазон с данными получателей
'-------------------------------------------------------------------------------
Public Property Get Receivers() As Range
    Dim sheetName As String
    sheetName = CStr(GetCellValue(TemplateColumn.ColReceiversSheet))
    
    On Error Resume Next
    Set Receivers = ThisWorkbook.sheets(sheetName).UsedRange
    On Error GoTo 0
End Property

'-------------------------------------------------------------------------------
' Диапазон продуктов НТМК
'-------------------------------------------------------------------------------
Public Property Get ProductNTMK() As Range
    On Error Resume Next
    Set ProductNTMK = ThisWorkbook.sheets(Constants.WS_PRODUCTS_NTMK).UsedRange
    On Error GoTo 0
End Property

'-------------------------------------------------------------------------------
' Массив ключей кластеров
'-------------------------------------------------------------------------------
Public Property Get Clusters() As Variant
    Dim rawClusters As Variant
    Dim company As String
    Dim region As String
    Dim clusterList As String
    Dim result As Variant
    Dim i As Long
    
    company = CStr(GetCellValue(TemplateColumn.ColCompany))
    region = CStr(GetCellValue(TemplateColumn.ColRegion))
    clusterList = CStr(GetCellValue(TemplateColumn.ColClusters))
    
    rawClusters = Split(clusterList, ",")
    
    ' Формируем составные ключи: company:region:cluster
    For i = LBound(rawClusters) To UBound(rawClusters)
        rawClusters(i) = company & ":" & region & ":" & Trim(rawClusters(i))
    Next i
    
    Clusters = rawClusters
End Property

'===============================================================================
' ПРИВАТНЫЕ МЕТОДЫ
'===============================================================================

'-------------------------------------------------------------------------------
' Получение значения ячейки по индексу колонки
'-------------------------------------------------------------------------------
Private Function GetCellValue(ByVal columnIndex As Long) As Variant
    If m_row Is Nothing Then
        GetCellValue = Empty
    Else
        GetCellValue = m_row.Value2(1, columnIndex)
    End If
End Function

'-------------------------------------------------------------------------------
' Проверка значения "да" (без учёта регистра)
'-------------------------------------------------------------------------------
Private Function IsYes(ByVal value As Variant) As Boolean
    If IsEmpty(value) Then
        IsYes = False
    Else
        IsYes = UCase(CStr(value)) = Constants.FILTER_VALUE_YES_UPPER
    End If
End Function

Private Sub Class_Terminate()
    Set m_row = Nothing
End Sub

