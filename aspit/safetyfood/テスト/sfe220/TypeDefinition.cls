VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "TypeDefinition"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
'************************************************************************
'*  クラス名  : TypeDefinition
'*  機能概要  : TypeDefシートの情報をまとめたクラス
'*  備考      :
'*  更新履歴  : Rev 13.10.9  No.13_017 国分(商品検索改修) 各種改修 新規作成 by 吉村
'************************************************************************

'************************************************************************
'*  関数名    : Public Function cfGetValue
'*  機能概要  : 項目名と表示用のテキストから値を取得する
'*  引数      : ByVal vName : 項目名
'*            : ByVal vText : 表示用のテキスト
'*  戻り値    : 値
'*  備考      :
'*  更新履歴  : Rev 13.10.9  No.13_017 国分(商品検索改修) 各種改修 新規作成 by 吉村
'************************************************************************
Public Function cfGetValue(ByVal vName As String, ByVal vText As String) As String
    Dim xValue As String
    xValue = ""
    
    Select Case vName
    Case "見積先"
        Select Case vText
        Case "得意先"
            xValue = "1"
        Case "量販店"
            xValue = "2"
        End Select
    Case "発行区分"
        Select Case vText
        Case "未発行"
            xValue = "0"
        Case "発行済"
            xValue = "1"
        End Select
    Case "単位"
        Select Case vText
        Case "バラ"
            xValue = "1"
        Case "ＰＣ"
            xValue = "2"
        Case "ＣＳ"
            xValue = "3"
        Case "甲"
            xValue = "4"
        End Select
    Case "温度帯"
        Select Case vText
        Case "常温"
            xValue = "1"
        Case "冷蔵"
            xValue = "2"
        Case "冷凍"
            xValue = "3"
        Case "冷チル"
            xValue = "4"
        Case "超冷凍"
            xValue = "5"
        Case "その他"
            xValue = "9"
        End Select
    Case "賞味期間単位"
        Select Case vText
        Case "年"
            xValue = "1"
        Case "ヶ月"
            xValue = "2"
        Case "日"
            xValue = "3"
        End Select
    Case "配送ロット数単位"
        Select Case vText
        Case "バラ"
            xValue = "1"
        Case "ＰＣ"
            xValue = "2"
        Case "ＣＳ"
            xValue = "3"
        Case "甲"
            xValue = "4"
        End Select
    Case "PBNBサイン"
        Select Case vText
        Case "ＰＢ"
            xValue = "1"
        Case "ＮＢ"
            xValue = "2"
        End Select
    Case "配送形態"
        Select Case vText
        Case "直送のみ"
            xValue = "1"
        Case "倉出のみ"
            xValue = "2"
        Case "直送＋倉出"
            xValue = "3"
        End Select
    Case "率額区分"
        Select Case vText
        Case "率"
            xValue = "1"
        Case "額"
            xValue = "2"
        End Select
    Case "返品可否"
        Select Case vText
        Case "未入力"
            xValue = ""
        Case "可"
            xValue = "1"
        Case "否"
            xValue = "2"
        End Select
    Case "規格書取得有無"
        Select Case vText
        Case "未入力"
            xValue = ""
        Case "有"
            xValue = "1"
        Case "無"
            xValue = "2"
        End Select
    Case "採用情報"
        Select Case vText
        Case "未入力"
            xValue = ""
        Case "採用"
            xValue = "1"
        Case "不採用"
            xValue = "2"
        End Select
    End Select
    
    cfGetValue = xValue
End Function

'************************************************************************
'*  関数名    : Public Function cfGetText
'*  機能概要  : 項目名と値から表示用のテキストを取得する
'*  引数      : ByVal vName  : 項目名
'*            : ByVal vValue : 値
'*  戻り値    : 表示用のテキスト
'*  備考      :
'*  更新履歴  : Rev 13.10.9  No.13_017 国分(商品検索改修) 各種改修 新規作成 by 吉村
'************************************************************************
Public Function cfGetText(ByVal vName As String, ByVal vValue As String) As String
    Dim xText As String
    xText = ""
    
    Select Case vName
    Case "見積先"
        Select Case vValue
        Case "1"
            xText = "得意先"
        Case "2"
            xText = "量販店"
        End Select
    Case "発行区分"
        Select Case vValue
        Case "0"
            xText = "未発行"
        Case "1"
            xText = "発行済"
        End Select
    Case "単位"
        Select Case vValue
        Case "1"
            xText = "バラ"
        Case "2"
            xText = "ＰＣ"
        Case "3"
            xText = "ＣＳ"
        Case "4"
            xText = "甲"
        End Select
    Case "温度帯"
        Select Case vValue
        Case "1"
            xText = "常温"
        Case "2"
            xText = "冷蔵"
        Case "3"
            xText = "冷凍"
        Case "4"
            xText = "冷チル"
        Case "5"
            xText = "超冷凍"
        Case "9"
            xText = "その他"
        End Select
    Case "賞味期間単位"
        Select Case vValue
        Case "1"
            xText = "年"
        Case "2"
            xText = "ヶ月"
        Case "3"
            xText = "日"
        End Select
    Case "配送ロット数単位"
        Select Case vValue
        Case "1"
            xText = "バラ"
        Case "2"
            xText = "ＰＣ"
        Case "3"
            xText = "ＣＳ"
        Case "4"
            xText = "甲"
        End Select
    Case "PBNBサイン"
        Select Case vValue
        Case "1"
            xText = "ＰＢ"
        Case "2"
            xText = "ＮＢ"
        End Select
    Case "配送形態"
        Select Case vValue
        Case "1"
            xText = "直送のみ"
        Case "2"
            xText = "倉出のみ"
        Case "3"
            xText = "直送＋倉出"
        End Select
    Case "率額区分"
        Select Case vValue
        Case "1"
            xText = "率"
        Case "2"
            xText = "額"
        End Select
    Case "返品可否"
        Select Case vValue
        Case ""
            xText = "未入力"
        Case "1"
            xText = "可"
        Case "2"
            xText = "否"
        End Select
    Case "規格書取得有無"
        Select Case vValue
        Case ""
            xText = "未入力"
        Case "1"
            xText = "有"
        Case "2"
            xText = "無"
        End Select
    Case "採用情報"
        Select Case vValue
        Case ""
            xText = "未入力"
        Case "1"
            xText = "採用"
        Case "2"
            xText = "不採用"
        End Select
    End Select
    
    cfGetText = xText
End Function

'************************************************************************
'*  関数名    : Public Function cfIsValidText
'*  機能概要  : 項目名に対し、表示用のテキスト妥当かどうか検証する
'*  引数      : ByVal vName  : 項目名
'*            : ByVal vText : 表示用のテキスト
'*  戻り値    : 適正なテキストの場合True
'*  備考      :
'*  更新履歴  : Rev 13.10.9  No.13_017 国分(商品検索改修) 各種改修 新規作成 by 吉村
'************************************************************************
Public Function cfIsValidText(ByVal vName As String, ByVal vText As String) As Boolean
    Dim xValue As Boolean
    xValue = False
    
    Select Case vName
    Case "見積先"
        Select Case vText
        Case "得意先", "量販店"
            xValue = True
        End Select
    Case "発行区分"
        Select Case vText
        Case "未発行", "発行済"
            xValue = True
        End Select
    Case "単位"
        Select Case vText
        Case "", "バラ", "ＰＣ", "ＣＳ", "甲"
            xValue = True
        End Select
    Case "温度帯"
        Select Case vText
        Case "", "常温", "冷蔵", "冷凍", "冷チル", "超冷凍", "その他"
            xValue = True
        End Select
    Case "賞味期間単位"
        Select Case vText
        Case "", "年", "ヶ月", "日"
            xValue = True
        End Select
    Case "配送ロット数単位"
        Select Case vText
        Case "", "バラ", "ＰＣ", "ＣＳ", "甲"
            xValue = True
        End Select
    Case "PBNBサイン"
        Select Case vText
        Case "", "ＰＢ", "ＮＢ"
            xValue = True
        End Select
    Case "配送形態"
        Select Case vText
        Case "", "直送のみ", "倉出のみ", "直送＋倉出"
            xValue = True
        End Select
    Case "率額区分"
        Select Case vText
        Case "", "率", "額"
            xValue = True
        End Select
    Case "返品可否"
        Select Case vText
        Case "", "未入力", "可", "否"
            xValue = True
        End Select
    Case "規格書取得有無"
        Select Case vText
        Case "", "未入力", "有", "無"
            xValue = True
        End Select
    Case "採用情報"
        Select Case vText
        Case "", "未入力", "採用", "不採用"
            xValue = True
        End Select
    End Select
    
    cfIsValidText = xValue
End Function

'************************************************************************
'*  関数名    : Public Function cfIs得意先
'*  機能概要  : 見積先の指定が得意先かどうか検証する
'*  引数      : ByVal vText : 見積先のテキスト
'*  戻り値    : 得意先の場合True
'*  備考      :
'*  更新履歴  : Rev 13.10.9  No.13_017 国分(商品検索改修) 各種改修 新規作成 by 吉村
'************************************************************************
Public Function cfIs得意先(ByVal vText As String) As Boolean
    If "得意先" = vText Then
        cfIs得意先 = True
    Else
        cfIs得意先 = False
    End If
End Function

'************************************************************************
'*  関数名    : Public Function cfIs採用
'*  機能概要  : 採用情報の指定が採用かどうか検証する
'*  引数      : ByVal vText : 採用情報のテキスト
'*  戻り値    : 採用の場合True
'*  備考      :
'*  更新履歴  : Rev 13.10.9  No.13_017 国分(商品検索改修) 各種改修 新規作成 by 吉村
'************************************************************************
Public Function cfIs採用(ByVal vText As String) As Boolean
    If "採用" = vText Then
        cfIs採用 = True
    Else
        cfIs採用 = False
    End If
End Function

