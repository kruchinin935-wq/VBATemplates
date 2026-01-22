Attribute VB_Name = "Constants"
Option Explicit

'===============================================================================
' МОДУЛЬ: Constants
' Описание: Централизованное хранение всех констант проекта
'===============================================================================

' --- Имена листов ---
Public Const WS_RECEIVERS As String = "Грузополучатели"
Public Const WS_FEEDERS As String = "Подъездные пути"
Public Const WS_ORDER As String = "Позиции заявки"
Public Const WS_TEMPLATES As String = "Шаблоны"
Public Const WS_CUSTOMER As String = "Данные заказчика"
Public Const WS_SAFEKEEPING As String = "ОтправителиОХ"

' --- Компании-производители ---
Public Const WS_PRODUCTS_NTMK As String = "НТМК"
Public Const WS_PRODUCTS_NKMK As String = "НКМК"
Public Const WS_PRODUCTS_ZCMK As String = "ЗСМК"

' --- Колонки для продуктов ---
Public Const LAST_COLUMN_NTMK As String = "K"
Public Const LAST_COLUMN_NKMK As String = "I"
Public Const LAST_COLUMN_ZCMK As String = "M"
Public Const OFFSET_COLUMN As Long = 10

' --- Именованные диапазоны и таблицы ---
Public Const TBL_RECEIVERS As String = "ГП_для_заявки"
Public Const TBL_FEEDERS As String = ""
Public Const LS_RECEIVERS As String = "ТГрузополучатель"
Public Const LS_RECEIVERS_ID As String = "Идентификатор"
Public Const LS_FEEDERS As String = "ТПодъездныеПути"
Public Const RANGE_SETTINGS As String = "Настройки"

' --- Смещения колонок по компаниям ---
Public Const SHIFT_NTMK As Long = 0
Public Const SHIFT_NKMK As Long = 12
Public Const SHIFT_ZCMK As Long = 6

' --- Технические константы ---
Public Const FLD_RECEIVERS_ID_LENGTH As Long = 7
Public Const DEBUG_CUSTOMERS_LIMIT As Long = 1000
Public Const FILTER_VALUE_YES As String = "да"
Public Const FILTER_VALUE_YES_UPPER As String = "ДА"

' --- Перечисление цветов статуса ---
Public Enum StatusColor
    StatusDefault = 1
    StatusProcessing = 2
    StatusComplete = 3
End Enum

' --- Перечисление колонок фильтра продуктов ---
Public Enum ProductFilterColumn
    FilterRF = 9
    FilterSNG = 10
    FilterBuilding = 11
    FilterProm = 12
    FilterTransport = 13
    FilterMetiz = 14
End Enum
