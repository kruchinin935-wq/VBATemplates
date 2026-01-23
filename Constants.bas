Attribute VB_Name = "Constants"
Option Explicit

'===============================================================================
' МОДУЛЬ: Constants
' Описание: Централизованное хранение всех констант проекта
' Версия: 2.0
'===============================================================================

' ============================================================================
' ИМЕНА ЛИСТОВ
' ============================================================================
Public Const WS_RECEIVERS As String = "Грузополучатели"
Public Const WS_FEEDERS As String = "Подъездные пути"
Public Const WS_ORDER As String = "Позиции заявки"
Public Const WS_TEMPLATES As String = "Шаблоны"
Public Const WS_CUSTOMER As String = "Данные заказчика"
Public Const WS_SAFEKEEPING As String = "ОтправителиОХ"

' ============================================================================
' КОМПАНИИ-ПРОИЗВОДИТЕЛИ
' ============================================================================
Public Const WS_PRODUCTS_NTMK As String = "НТМК"
Public Const WS_PRODUCTS_NKMK As String = "НКМК"
Public Const WS_PRODUCTS_ZCMK As String = "ЗСМК"

' ============================================================================
' КОЛОНКИ ДЛЯ ПРОДУКТОВ
' ============================================================================
Public Const LAST_COLUMN_NTMK As String = "K"
Public Const LAST_COLUMN_NKMK As String = "I"
Public Const LAST_COLUMN_ZCMK As String = "M"
Public Const OFFSET_COLUMN As Long = 10

' ============================================================================
' ИМЕНОВАННЫЕ ДИАПАЗОНЫ И ТАБЛИЦЫ
' ============================================================================
Public Const TBL_RECEIVERS As String = "ГП_для_заявки"
Public Const TBL_FEEDERS As String = ""
Public Const LS_RECEIVERS As String = "ТГрузополучатель"
Public Const LS_RECEIVERS_ID As String = "Идентификатор"
Public Const LS_FEEDERS As String = "ТПодъездныеПути"
Public Const RANGE_SETTINGS As String = "Настройки"

' ============================================================================
' СМЕЩЕНИЯ КОЛОНОК ПО КОМПАНИЯМ
' ============================================================================
Public Const SHIFT_NTMK As Long = 0
Public Const SHIFT_NKMK As Long = 12
Public Const SHIFT_ZCMK As Long = 6

' ============================================================================
' ТЕХНИЧЕСКИЕ КОНСТАНТЫ
' ============================================================================
Public Const FLD_RECEIVERS_ID_LENGTH As Long = 7
Public Const DEBUG_CUSTOMERS_LIMIT As Long = 1000
Public Const FILTER_VALUE_YES As String = "да"
Public Const FILTER_VALUE_YES_UPPER As String = "ДА"

' ============================================================================
' КОНСТАНТЫ ДЛЯ CreateOrders
' ============================================================================
Public Const CO_SHEET_COMMON_DATA As String = "Шаблоны"
Public Const CO_SHEET_CUSTOMER_DATA As String = "Данные заказчика"
Public Const CO_SHEET_RECIPIENTS As String = "Спр(ГрПолучатели)"
Public Const CO_SHEET_ITEMS As String = "Позиции заявки"
Public Const CO_SHEET_SENDERS As String = "ОтправителиОХ"
Public Const CO_MAIN_WORKBOOK As String = "Мастер шаблон ТК-2_new v 201.xlsb"
Public Const CO_DATA_START_ROW As Long = 7
Public Const CO_CUSTOMER_START_ROW As Long = 2
Public Const CO_RECIPIENT_START_ROW As Long = 3
Public Const CO_SEARCH_COLUMN_CUSTOMER As String = "U:U"
Public Const CO_SEARCH_COLUMN_SENDER As String = "B:B"

' ============================================================================
' ШАБЛОНЫ ФИЛЬТРОВ
' ============================================================================
Public Const TEMPLATE_FILTER_OH As String = "*Шаблон*ОХ*"

' ============================================================================
' ПЕРЕЧИСЛЕНИЯ
' ============================================================================

' Цвета статуса обработки
Public Enum StatusColor
    StatusDefault = 1
    StatusProcessing = 2
    StatusComplete = 3
    StatusError = 4
End Enum

' Колонки фильтра продуктов
Public Enum ProductFilterColumn
    FilterRF = 9
    FilterSNG = 10
    FilterBuilding = 11
    FilterProm = 12
    FilterTransport = 13
    FilterMetiz = 14
End Enum

' Уровни логирования
Public Enum LogLevel
    LogDebug = 0
    LogInfo = 1
    LogWarning = 2
    LogError = 3
End Enum
