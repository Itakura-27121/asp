Attribute VB_Name = "SFE220_数式"
'************************************************************************
'*  モジュール名  : SFE220_数式
'*  機能概要      : 見積ＣＳＶ編集Excelで使用している数式のモジュール
'*  備考          :
'*  更新履歴      : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*                : Rev 13.10.9  No.13_017 国分(商品検索改修) 各種改修 by 吉村
'************************************************************************
'明細行オフセット
Private Const C_MEISAI_ROW_OFFSET As Integer = 35
'明細最大項目数
Private Const C_MEISAI_MAX = 9999

'************************************************************************
'*  関数名    : Function GetValue
'*  機能概要  : 項目名と表示用のテキストから値を取得する
'*  引数      : ByVal vName : 項目名
'*            : ByVal vText : 表示用のテキスト
'*  戻り値    : 値
'*  備考      :
'*  更新履歴  : Rev 13.10.9  No.13_017 国分(商品検索改修) 各種改修 新規作成 by 吉村
'************************************************************************
Function GetValue(ByVal vName As String, ByVal vText As String) As String
    Dim TypeDefinition As New TypeDefinition
    GetValue = TypeDefinition.cfGetValue(vName, vText)
End Function

'************************************************************************
'*  関数名    : Function GetText
'*  機能概要  : 項目名と値から表示用のテキストを取得する
'*  引数      : ByVal vName  : 項目名
'*            : ByVal vValue : 値
'*  戻り値    : 表示用のテキスト
'*  備考      :
'*  更新履歴  : Rev 13.10.9  No.13_017 国分(商品検索改修) 各種改修 新規作成 by 吉村
'************************************************************************
Function GetText(ByVal vName As String, ByVal vValue As String) As String
    Dim TypeDefinition As New TypeDefinition
    GetText = TypeDefinition.cfGetText(vName, vValue)
End Function

'************************************************************************
'*  関数名    : Function 明細行番号
'*  機能概要  : 明細行番号を計算するExcel数式用関数
'*  引数      : ByVal vSheetName : シート名
'*            : ByVal vRow : 行番号
'*  戻り値    : 計算結果
'*  備考      :
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Function 明細行番号(ByVal vSheetName As String, ByVal vRow As Long) As Variant
    明細行番号 = ""
    'If ThisWorkbook.Sheets(vSheetName).Cells(vRow, 5).Value <> "" Then
        If vRow > C_MEISAI_ROW_OFFSET Then
            If vRow > C_MEISAI_ROW_OFFSET + C_MEISAI_MAX Then
                明細行番号 = "×"
            Else
                明細行番号 = vRow - C_MEISAI_ROW_OFFSET
            End If
        End If
    'End If
End Function

'************************************************************************
'*  関数名    : Function Calculate売上総利益額
'*  機能概要  : 売上総利益額を計算するExcel数式用関数
'*  引数      : ByVal vSheetName : シート名
'*            : ByVal vRow       : 行番号
'*  備考      :
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Function Calculate売上総利益額(ByVal vSheetName As String, ByVal vRow As Long) As Variant
    Dim xResult As Currency
    Dim xSheet As Worksheet
    Dim xTanka As Currency
    Dim xNouka As Currency
    Set xSheet = ThisWorkbook.Sheets(vSheetName)
    If xSheet.Cells(vRow, 20) = "" Or xSheet.Cells(vRow, 21) = "" Then
        Calculate売上総利益額 = ""
    Else
        '（納価 - 売上割戻） - （生販単価 - 仕入割戻 - 仕入条件① - 仕入条件② - 約定条件① - 約定条件②）
        xTanka = xSheet.Cells(vRow, 20).Value
        xNouka = xSheet.Cells(vRow, 21).Value
        xResult = xNouka
        xResult = xResult - CaluculateSub(xSheet, vRow, xNouka, 32, 33) '売上割戻
        xResult = xResult - xTanka
        xResult = xResult + CaluculateSub(xSheet, vRow, xTanka, 22, 23) '仕入割戻
        xResult = xResult + CaluculateSub(xSheet, vRow, xTanka, 24, 25) '仕入条件①
        xResult = xResult + CaluculateSub(xSheet, vRow, xTanka, 26, 27) '仕入条件②
        xResult = xResult + CaluculateSub(xSheet, vRow, xNouka, 28, 29) '約定条件①
        xResult = xResult + CaluculateSub(xSheet, vRow, xNouka, 30, 31) '約定条件②
        Calculate売上総利益額 = xResult
    End If
End Function

'************************************************************************
'*  関数名    : Function Calculate売上総利益率
'*  機能概要  : 売上総利益率を計算するExcel数式用関数
'*  引数      : ByVal vSheetName : シート名
'*            : ByVal vRow : 行番号
'*  戻り値    : 計算結果
'*  備考      :
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Function Calculate売上総利益率(ByVal vSheetName As String, ByVal vRow As Long) As Variant
    Dim xResult As Currency
    Dim xSheet As Worksheet
    Set xSheet = ThisWorkbook.Sheets(vSheetName)
    If xSheet.Cells(vRow, 20) = "" Or xSheet.Cells(vRow, 21) = "" Or xSheet.Cells(vRow, 21).Value = 0 Then
        Calculate売上総利益率 = ""
    Else
        '（売上総利益 / 納価） * 100
        xResult = (xSheet.Cells(vRow, 38).Value / xSheet.Cells(vRow, 21).Value) * 100
        Calculate売上総利益率 = xResult
    End If
End Function

'************************************************************************
'*  関数名    : Function Calculate限界利益額
'*  機能概要  : 限界利益額を計算するExcel数式用関数
'*  引数      : ByVal vSheetName : シート名
'*            : ByVal vRow : 行番号
'*  戻り値    : 計算結果
'*  備考      :
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Function Calculate限界利益額(ByVal vSheetName As String, ByVal vRow As Long) As Variant
    Dim xResult As Currency
    Dim xSheet As Worksheet
    Dim xNouka As Currency
    Set xSheet = ThisWorkbook.Sheets(vSheetName)
    If xSheet.Cells(vRow, 20) = "" Or xSheet.Cells(vRow, 21) = "" Then
        Calculate限界利益額 = ""
    Else
        '（売上総利益 + 役務収益 - 物流費）
        xNouka = xSheet.Cells(vRow, 21).Value
        xResult = xSheet.Cells(vRow, 38).Value
        xResult = xResult + CaluculateSub(xSheet, vRow, xNouka, 34, 35) '役務収益
        xResult = xResult - CaluculateSub(xSheet, vRow, xNouka, 36, 37) '物流費
        Calculate限界利益額 = xResult
    End If
End Function

'************************************************************************
'*  関数名    : Function Calculate限界利益率
'*  機能概要  : e限界利益率を計算するExcel数式用関数
'*  引数      : ByVal vSheetName : シート名
'*            : ByVal vRow : 行番号
'*  戻り値    : 計算結果
'*  備考      :
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Function Calculate限界利益率(ByVal vSheetName As String, ByVal vRow As Long) As Variant
    Dim xResult As Currency
    Dim xSheet As Worksheet
    Set xSheet = ThisWorkbook.Sheets(vSheetName)
    If xSheet.Cells(vRow, 20) = "" Or xSheet.Cells(vRow, 21) = "" Or xSheet.Cells(vRow, 21).Value = 0 Then
        Calculate限界利益率 = ""
    Else
        '（限界利益 / 納価） * 100
        xResult = (xSheet.Cells(vRow, 40).Value / xSheet.Cells(vRow, 21).Value) * 100
        Calculate限界利益率 = xResult
    End If
End Function

'************************************************************************
'*  関数名    : Private Function CaluculateSub
'*  機能概要  : 個別計算処理のサブルーチン
'*  引数      : ByVal vSheet : ワークシート
'*            : ByVal vRow         : 行番号
'*            : ByVal vBaseKingaku : 基準金額（生販単価または納価）
'*            : ByVal vCalcTypeCol : 区分の列インデックス（セル値は"率"or"額"）
'*            : ByVal vValueCol    : 値の列インデックス
'*  戻り値    : 計算結果
'*  備考      :
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Private Function CaluculateSub(ByVal vSheet As Worksheet, ByVal vRow As Long, ByVal vBaseKingaku As Currency, ByVal vCalcTypeCol As Integer, ByVal vValueCol As Integer) As Currency
    Dim TypeDefinition As New TypeDefinition
    Dim xResult As Currency
    If vSheet.Cells(vRow, vValueCol) = "" Then
        xResult = 0
    Else
        If vSheet.Cells(vRow, vCalcTypeCol).Value = TypeDefinition.cfGetText("率額区分", "2") Then
            '固定額
            xResult = vSheet.Cells(vRow, vValueCol)
        Else
            '率(%)
            xResult = vBaseKingaku * vSheet.Cells(vRow, vValueCol) / 100
        End If
    End If
    CaluculateSub = xResult
End Function

