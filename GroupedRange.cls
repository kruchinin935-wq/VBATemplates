VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "GroupedRange"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'===============================================================================
' КЛАСС: GroupedRange
' Описание: Индексированный доступ к группам строк по ключу первой колонки
'           Использует битовую упаковку для хранения позиции и размера группы
'===============================================================================

' Константы для битовой арифметики
' OFFSET определяет максимальный размер группы (2048 строк)
Private Const BITS_FOR_COUNT As Long = 11
Private Const OFFSET As Long = 2048         ' 2^11
Private Const COUNT_MASK As Long = 2047     ' OFFSET - 1

Private m_sourceRange As Range
Private m_columnCount As Long
Private m_groupIndex As Scripting.Dictionary
Private m_isBound As Boolean

'-------------------------------------------------------------------------------
' Привязка к диапазону данных и построение индекса
'-------------------------------------------------------------------------------
Public Sub Bind(ByVal source As Range)
    If source Is Nothing Then
        Err.Raise vbObjectError + 1001, "GroupedRange.Bind", _
            "Исходный диапазон не может быть Nothing"
    End If
    
    Set m_sourceRange = source
    m_columnCount = source.Columns.count
    
    BuildIndex
    m_isBound = True
End Sub

'-------------------------------------------------------------------------------
' Получение группы строк по ключу
' @param key - ключ группы (значение из первой колонки)
' @param includeKeyColumn - включать ли колонку ключа в результат
' @return Range с найденными строками или Nothing
'-------------------------------------------------------------------------------
Public Function GetGroup(ByVal key As String, _
                         Optional ByVal includeKeyColumn As Boolean = True) As Range
    
    If Not m_isBound Then
        Err.Raise vbObjectError + 1002, "GroupedRange.GetGroup", _
            "Диапазон не привязан. Сначала вызовите Bind()"
    End If
    
    If m_groupIndex Is Nothing Then Exit Function
    If Not m_groupIndex.Exists(key) Then Exit Function
    
    Dim packedValue As Long
    packedValue = m_groupIndex.Item(key)
    
    If packedValue = 0 Then Exit Function
    
    Dim startRow As Long
    Dim rowCount As Long
    
    ' Распаковка: startRow = packedValue \ OFFSET, rowCount = packedValue And COUNT_MASK
    startRow = packedValue \ OFFSET
    rowCount = packedValue And COUNT_MASK
    
    If includeKeyColumn Then
        Set GetGroup = m_sourceRange.OFFSET(startRow - 1, 0).Resize(rowCount, m_columnCount)
    Else
        Set GetGroup = m_sourceRange.OFFSET(startRow - 1, 1).Resize(rowCount, m_columnCount - 1)
    End If
End Function

'-------------------------------------------------------------------------------
' Проверка существования группы
'-------------------------------------------------------------------------------
Public Function HasGroup(ByVal key As String) As Boolean
    If Not m_isBound Then Exit Function
    If m_groupIndex Is Nothing Then Exit Function
    
    HasGroup = m_groupIndex.Exists(key)
End Function

'-------------------------------------------------------------------------------
' Возвращает количество групп
'-------------------------------------------------------------------------------
Public Property Get GroupCount() As Long
    If m_groupIndex Is Nothing Then
        GroupCount = 0
    Else
        GroupCount = m_groupIndex.count
    End If
End Property

'-------------------------------------------------------------------------------
' Возвращает массив всех ключей
'-------------------------------------------------------------------------------
Public Property Get AllKeys() As Variant
    If m_groupIndex Is Nothing Then
        AllKeys = Array()
    Else
        AllKeys = m_groupIndex.keys
    End If
End Property

'-------------------------------------------------------------------------------
' Построение индекса групп
' Упаковывает позицию начала группы и количество строк в одно Long-значение
'-------------------------------------------------------------------------------
Private Sub BuildIndex()
    Set m_groupIndex = New Scripting.Dictionary
    
    If m_sourceRange Is Nothing Then Exit Sub
    If m_sourceRange.Rows.count = 0 Then Exit Sub
    
    Dim keyValues As Variant
    keyValues = m_sourceRange.Columns(1).Value2
    
    ' Для одиночной ячейки
    If Not IsArray(keyValues) Then
        m_groupIndex(CStr(keyValues)) = OFFSET + 1
        Exit Sub
    End If
    
    Dim rowCount As Long
    rowCount = UBound(keyValues, 1)
    
    If rowCount = 0 Then Exit Sub
    
    Dim currentKey As String
    Dim previousKey As String
    Dim groupStartRow As Long
    Dim packedValue As Long
    Dim i As Long
    
    previousKey = CStr(keyValues(1, 1))
    groupStartRow = 1
    packedValue = OFFSET + 1  ' Начинаем с row=1, count=1
    
    For i = 2 To rowCount
        currentKey = CStr(keyValues(i, 1))
        
        If currentKey <> previousKey Then
            ' Сохраняем предыдущую группу
            m_groupIndex(previousKey) = packedValue
            
            ' Начинаем новую группу
            previousKey = currentKey
            groupStartRow = i
            packedValue = i * OFFSET + 1
        Else
            ' Увеличиваем счётчик текущей группы
            packedValue = packedValue + 1
        End If
    Next i
    
    ' Сохраняем последнюю группу
    m_groupIndex(previousKey) = packedValue
End Sub

'-------------------------------------------------------------------------------
' Очистка ресурсов
'-------------------------------------------------------------------------------
Public Sub Clear()
    Set m_sourceRange = Nothing
    Set m_groupIndex = Nothing
    m_columnCount = 0
    m_isBound = False
End Sub

Private Sub Class_Initialize()
    Set m_groupIndex = New Scripting.Dictionary
End Sub

Private Sub Class_Terminate()
    Clear
End Sub


