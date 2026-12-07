Attribute VB_Name = "modConst"
Option Explicit

'===============================================================================
' モジュール名: modConst
' 概要        : ツール全体で使用する定数およびユーザー定義型を定義する。
'===============================================================================

'--- シート名 ---
Public Const SHEET_MAIN As String = "main"
Public Const SHEET_TYPE As String = "type"
Public Const SHEET_DATA As String = "data"
Public Const SHEET_MANUAL As String = "使い方"

'--- main シート 上部設定セル番地 ---
Public Const CELL_RECORD_COUNT As String = "D3"
Public Const CELL_FILE_NAME As String = "D4"
Public Const CELL_ADD_TIMESTAMP As String = "D5"
Public Const CELL_EXTENSION As String = "D6"
Public Const CELL_HAS_HEADER As String = "D7"
Public Const CELL_DELIMITER_TYPE As String = "G3"
Public Const CELL_CUSTOM_DELIMITER As String = "H3"
Public Const CELL_ENCODING As String = "G4"
Public Const CELL_NEWLINE As String = "G5"
Public Const CELL_QUOTE_MODE As String = "G6"
Public Const CELL_OUTPUT_FOLDER As String = "I4"

'--- main シート 項目定義テーブル範囲・列番号 ---
Public Const DEF_HEADER_ROW As Long = 11
Public Const DEF_START_ROW As Long = 12
Public Const DEF_END_ROW As Long = 211
Public Const MAX_COLUMNS As Long = 200

Public Const COL_NO As Long = 1
Public Const COL_ENABLED As Long = 2
Public Const COL_NAME As Long = 3
Public Const COL_DATA_TYPE As Long = 4
Public Const COL_LENGTH As Long = 5
Public Const COL_FORMAT As Long = 6
Public Const COL_MIN_VAL As Long = 7
Public Const COL_MAX_VAL As Long = 8
Public Const COL_OPTIONS As Long = 9
Public Const COL_REF_VALUE As Long = 10
Public Const COL_UNIQUE As Long = 11
Public Const COL_NULL_RATE As Long = 12
Public Const COL_NOTE As Long = 13

'--- 全15データ型名定数 ---
Public Const TYPE_SEQUENCE As String = "連番"
Public Const TYPE_INTEGER As String = "整数"
Public Const TYPE_DECIMAL As String = "小数"
Public Const TYPE_BOOLEAN As String = "真偽値"
Public Const TYPE_DATE As String = "日付"
Public Const TYPE_TIME As String = "時刻"
Public Const TYPE_RAND_STR As String = "ランダム文字列"
Public Const TYPE_FIXED As String = "固定値"
Public Const TYPE_FULL_NAME As String = "氏名"
Public Const TYPE_ADDRESS As String = "住所"
Public Const TYPE_ZIP_CODE As String = "郵便番号"
Public Const TYPE_EMAIL As String = "メールアドレス"
Public Const TYPE_PHONE As String = "電話番号"
Public Const TYPE_DICT_LIST As String = "辞書リスト"
Public Const TYPE_FORMULA As String = "Excel数式"

'--- 標準辞書名定数 ---
Public Const DICT_LAST_NAME As String = "姓"
Public Const DICT_FIRST_NAME As String = "名"
Public Const DICT_PREF As String = "住所_都道府県"
Public Const DICT_CITY As String = "住所_市区町村"
Public Const DICT_BUILDING As String = "建物名"

'--- マーク・選択肢・制限定数 ---
Public Const MARK_CHECK As String = "○"
Public Const QUOTE_FIXED_LABEL As String = "一律付与("")"
Public Const MAX_RECORD_COUNT As Long = 100000
Public Const FORMULA_WARN_THRESHOLD As Long = 10000
Public Const UNIQUE_RETRY_LIMIT As Long = 1000

'--- Office参照設定不要の定数 ---
Public Const DLG_FOLDER_PICKER As Long = 4

'--- テンプレート (.tdt) 定数 ---
Public Const TDT_TOOL_NAME As String = "ExcelTestDataGenerator"
Public Const TDT_FORMAT_VERSION As String = "1.1"
Public Const TDT_EXTENSION As String = "tdt"

'--- ツール設定構造体 ---
Public Type tAppConfig
    RecordCountStr As String
    RecordCount As Long
    FileName As String
    AddTimestamp As String
    Extension As String
    HasHeader As String
    DelimiterType As String
    CustomDelimiter As String
    Encoding As String
    NewlineCode As String
    OutputFolder As String
End Type

'--- 項目定義1行分の構造体 ---
Public Type tColumnDef
    RowIndex As Long
    EnabledStr As String
    IsEnabled As Boolean
    ColName As String
    DataType As String
    LengthStr As String
    LengthVal As Long
    FormatStr As String
    MinVal As String
    MaxVal As String
    OptionsStr As String
    RefValue As String
    UniqueStr As String
    IsUnique As Boolean
    NullRateStr As String
    NullRate As Double
    Note As String
    ParsedOptions As Object
    OutputColIndex As Long
End Type
