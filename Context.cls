VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Context"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'===============================================================================
' КЛАСС: Context
' Описание: Контекст приложения - централизованный доступ к данным и настройкам
'===============================================================================

' --- Ссылки на настройки ---
Private m_priceDateCell As Range
Private m_outputDirCell As Range

' --- Таблицы данных ---
Private m_templatesTable As ListObject
Private m_templatesRange As Range
Private m_receiversTable As ListObject
Private m_feedersTable As ListObject

' --- Таблицы продуктов по компаниям ---
Private m_productsNTMK As ListObject
Private m_productsNKMK As ListObject
Private m_productsZCMK As ListObject

' --- Индексированные диапазоны для быстрого поиска ---
Private m_receiversIndex As GroupedRange
Private m_feedersIndex As GroupedRange
Private m_safekeepersIndex As GroupedRange

Private m_isInitialized As Boolean

'===============================================================================
' СВОЙСТВА
'===============================================================================

'-------------------------------------------------------------------------------
' Дата прайса (последний день месяца)
'-------------------------------------------------------------------------------
Public Property Get PriceDate() As Date
    If m_priceDateCell Is Nothing Then
        PriceDate = WorksheetFunction.EoMonth(Date, 0)
    Else
        PriceDate = WorksheetFunction.EoMonth(m_priceDateCell.Value2, 0)
    End If
End Property

'-------------------------------------------------------------------------------
' Директория для сохранения результатов
'-------------------------------------------------------------------------------
Public Property Get OutputDirectory() As String
    Dim path As String
    
    If m_outputDirCell Is Nothing Then
        path = ThisWorkbook.path
    Else
        path = CStr(m_outputDirCell.Value2)
    End If
    
    ' Гарантируем наличие слэша в конце
    If Len(path) > 0 And Right(path, 1) <> "\" Then
        path = path & "\"
    End If
    
    OutputDirectory = path
End Property

'-------------------------------------------------------------------------------
' Таблица шаблонов
'-------------------------------------------------------------------------------
Public Property Get Templates() As ListObject
    Set Templates = m_templatesTable
End Property

'-------------------------------------------------------------------------------
' Диапазон настроек
'-------------------------------------------------------------------------------
Public Property Get RangeTemplates() As Range
    Set RangeTemplates = m_templatesRange
End Property

'-------------------------------------------------------------------------------
' Таблица грузополучателей
'-------------------------------------------------------------------------------
Public Property Get Receivers() As ListObject
    Set Receivers = m_receiversTable
End Property

'-------------------------------------------------------------------------------
' Таблица подъездных путей
'-------------------------------------------------------------------------------
Public Property Get Feeders() As ListObject
    Set Feeders = m_feedersTable
End Property

'===============================================================================
' МЕТОДЫ ПОЛУЧЕНИЯ ПРОДУКТОВ
'===============================================================================

'-------------------------------------------------------------------------------
' Универсальный метод получения отфильтрованных продуктов
'-------------------------------------------------------------------------------
Public Property Get ProductsList(ByVal companyName As String, _
                                 Optional ByVal IsRF As Boolean = False, _
                                 Optional ByVal IsSNG As Boolean = False, _
                                 Optional ByVal IsBuilding As Boolean = False, _
                                 Optional ByVal IsProm As Boolean = False, _
                                 Optional ByVal IsTransport As Boolean = False, _
                                 Optional ByVal IsMetiz As Boolean = False) As Range
    
    Select Case companyName
        Case Constants.WS_PRODUCTS_NTMK
            Set ProductsList = ProductsNTMK(IsRF, IsSNG, IsBuilding, IsProm, IsTransport, IsMetiz)
        Case Constants.WS_PRODUCTS_NKMK
            Set ProductsList = ProductsNKMK(IsRF, IsSNG, IsBuilding, IsProm, IsTransport, IsMetiz)
        Case Constants.WS_PRODUCTS_ZCMK
            Set ProductsList = ProductsZCMK(IsRF, IsSNG, IsBuilding, IsProm, IsTransport, IsMetiz)
        Case Else
            Set ProductsList = Nothing
    End Select
End Property

'-------------------------------------------------------------------------------
' Продукты НТМК с фильтрацией
'-------------------------------------------------------------------------------
Public Property Get ProductsNTMK(Optional ByVal IsRF As Boolean = False, _
                                 Optional ByVal IsSNG As Boolean = False, _
                                 Optional ByVal IsBuilding As Boolean = False, _
                                 Optional ByVal IsProm As Boolean = False, _
                                 Optional ByVal IsTransport As Boolean = False, _
                                 Optional ByVal IsMetiz As Boolean = False) As Range
    
    Set ProductsNTMK = GetFilteredProducts(m_productsNTMK, _
        IsRF, IsSNG, IsBuilding, IsProm, IsTransport, IsMetiz)
End Property

'-------------------------------------------------------------------------------
' Продукты НКМК с фильтрацией
'-------------------------------------------------------------------------------
Public Property Get ProductsNKMK(Optional ByVal IsRF As Boolean = False, _
                                 Optional ByVal IsSNG As Boolean = False, _
                                 Optional ByVal IsBuilding As Boolean = False, _
                                 Optional ByVal IsProm As Boolean = False, _
                                 Optional ByVal IsTransport As Boolean = False, _
                                 Optional ByVal IsMetiz As Boolean = False) As Range
    
    Set ProductsNKMK = GetFilteredProducts(m_productsNKMK, _
        IsRF, IsSNG, IsBuilding, IsProm, IsTransport, IsMetiz)
End Property

'-------------------------------------------------------------------------------
' Продукты ЗСМК с фильтрацией
'-------------------------------------------------------------------------------
Public Property Get ProductsZCMK(Optional ByVal IsRF As Boolean = False, _
                                 Optional ByVal IsSNG As Boolean = False, _
                                 Optional ByVal IsBuilding As Boolean = False, _
                                 Optional ByVal IsProm As Boolean = False, _
                                 Optional ByVal IsTransport As Boolean = False, _
                                 Optional ByVal IsMetiz As Boolean = False) As Range
    
    Set ProductsZCMK = GetFilteredProducts(m_productsZCMK, _
        IsRF, IsSNG, IsBuilding, IsProm, IsTransport, IsMetiz)
End Property

'===============================================================================
' МЕТОДЫ ПОИСКА ДАННЫХ
'===============================================================================

'-------------------------------------------------------------------------------
' Получение грузополучателей по ID клиента и кластеру
'-------------------------------------------------------------------------------
Public Function GetReceivers(ByVal customerId As String, _
                             ByVal cluster As String) As Range
    
    Dim compositeKey As String
    compositeKey = cluster & ":" & customerId
    
    Set GetReceivers = m_receiversIndex.GetGroup(compositeKey, False)
End Function

'-------------------------------------------------------------------------------
' Получение подъездных путей по ID получателя
'-------------------------------------------------------------------------------
Public Function GetFeeders(ByVal receiverId As String) As Range
    Set GetFeeders = m_feedersIndex.GetGroup(receiverId, True)
End Function

'-------------------------------------------------------------------------------
' Получение хранителей по ID клиента
'-------------------------------------------------------------------------------
Public Function GetSafekeepers(ByVal customerId As String) As Range
    Set GetSafekeepers = m_safekeepersIndex.GetGroup(customerId, False)
End Function

'===============================================================================
' ПРИВАТНЫЕ МЕТОДЫ
'===============================================================================

'-------------------------------------------------------------------------------
' Фильтрация продуктов по критериям
'-------------------------------------------------------------------------------
Private Function GetFilteredProducts(ByVal lo As ListObject, _
                                     ByVal IsRF As Boolean, _
                                     ByVal IsSNG As Boolean, _
                                     ByVal IsBuilding As Boolean, _
                                     ByVal IsProm As Boolean, _
                                     ByVal IsTransport As Boolean, _
                                     ByVal IsMetiz As Boolean) As Range
    
    If lo Is Nothing Then Exit Function
    
    ' Сброс предыдущих фильтров
    If lo.AutoFilter.FilterMode Then
        lo.AutoFilter.ShowAllData
    End If
    
    ' Применение фильтров
    Dim filterFlags As Variant
    Dim filterColumns As Variant
    Dim i As Long
    
    filterFlags = Array(IsRF, IsSNG, IsBuilding, IsProm, IsTransport, IsMetiz)
    filterColumns = Array(ProductFilterColumn.FilterRF, _
                          ProductFilterColumn.FilterSNG, _
                          ProductFilterColumn.FilterBuilding, _
                          ProductFilterColumn.FilterProm, _
                          ProductFilterColumn.FilterTransport, _
                          ProductFilterColumn.FilterMetiz)
    
    For i = LBound(filterFlags) To UBound(filterFlags)
        If filterFlags(i) Then
            lo.Range.AutoFilter Field:=filterColumns(i), Criteria1:=Constants.FILTER_VALUE_YES
        End If
    Next i
    
    On Error Resume Next
    Set GetFilteredProducts = lo.Range.SpecialCells(xlCellTypeVisible)
    On Error GoTo 0
End Function

'===============================================================================
' ИНИЦИАЛИЗАЦИЯ
'===============================================================================

Private Sub Class_Initialize()
    On Error GoTo ErrorHandler
    
    ' Именованные диапазоны настроек
    Set m_priceDateCell = Range("PriceDate")
    Set m_outputDirCell = Range("OutputDir")
    
    ' Таблицы продуктов
    Set m_productsNTMK = GetListObject(Constants.WS_PRODUCTS_NTMK)
    Set m_productsNKMK = GetListObject(Constants.WS_PRODUCTS_NKMK)
    Set m_productsZCMK = GetListObject(Constants.WS_PRODUCTS_ZCMK)
    
    ' Таблица шаблонов
    Set m_templatesTable = GetListObject(Constants.WS_TEMPLATES)
    Set m_templatesRange = Range(Constants.RANGE_SETTINGS)
    
    ' Таблица грузополучателей с индексом
    Set m_receiversTable = GetListObject(Constants.WS_RECEIVERS)
    Set m_receiversIndex = New GroupedRange
    If Not m_receiversTable.DataBodyRange Is Nothing Then
        m_receiversIndex.Bind m_receiversTable.DataBodyRange
    End If
    
    ' Таблица подъездных путей с индексом
    Set m_feedersTable = GetListObject(Constants.WS_FEEDERS)
    Set m_feedersIndex = New GroupedRange
    If Not m_feedersTable.DataBodyRange Is Nothing Then
        m_feedersIndex.Bind m_feedersTable.DataBodyRange
    End If
    
    ' Индекс хранителей
    Set m_safekeepersIndex = New GroupedRange
    Dim safekeepersTable As ListObject
    Set safekeepersTable = GetListObject(Constants.WS_SAFEKEEPING)
    If Not safekeepersTable Is Nothing Then
        If Not safekeepersTable.DataBodyRange Is Nothing Then
            m_safekeepersIndex.Bind safekeepersTable.DataBodyRange
        End If
    End If
    
    m_isInitialized = True
    Exit Sub
    
ErrorHandler:
    Debug.Print "Context.Class_Initialize Error: " & Err.Description
    m_isInitialized = False
End Sub

'-------------------------------------------------------------------------------
' Вспомогательная функция получения ListObject по имени листа
'-------------------------------------------------------------------------------
Private Function GetListObject(ByVal sheetName As String) As ListObject
    On Error Resume Next
    
    Dim ws As Worksheet
    Set ws = ThisWorkbook.sheets(sheetName)
    
    If Not ws Is Nothing Then
        If ws.ListObjects.Count > 0 Then
            Set GetListObject = ws.ListObjects(1)
        End If
    End If
    
    On Error GoTo 0
End Function

Private Sub Class_Terminate()
    Set m_priceDateCell = Nothing
    Set m_outputDirCell = Nothing
    Set m_templatesTable = Nothing
    Set m_templatesRange = Nothing
    Set m_receiversTable = Nothing
    Set m_feedersTable = Nothing
    Set m_productsNTMK = Nothing
    Set m_productsNKMK = Nothing
    Set m_productsZCMK = Nothing
    Set m_receiversIndex = Nothing
    Set m_feedersIndex = Nothing
    Set m_safekeepersIndex = Nothing
End Sub


