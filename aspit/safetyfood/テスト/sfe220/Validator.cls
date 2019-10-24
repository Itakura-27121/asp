VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Validator"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
'************************************************************************
'*  クラス名  : Validator
'*  機能概要  : 入力チェック共通関数をまとめたクラス
'*  備考      :
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Const C_HANKAKU_TXT = "ｱｲｳｴｵｶｷｸｹｺｻｼｽｾｿﾀﾁﾂﾃﾄﾅﾆﾇﾈﾉﾊﾋﾌﾍﾎﾏﾐﾑﾒﾓﾔﾕﾖﾗﾘﾙﾚﾛﾜｦﾝｧｨｩｪｫｯｬｭｮｰ､｡｢｣ﾞﾟ･"

'************************************************************************
'*  関数名    : Public Sub csValidateCommaAndQuote
'*  機能概要  : カンマ（,）、シングルクォート（'）、ダブルクォート（"）を取り除く
'*  引数      : ByVal vRange : 対象セル
'*  備考      :
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Public Sub csValidateCommaAndQuote(ByVal vRange As Range)
    vRange.Value = Replace(Replace(Replace(vRange.Value, ",", ""), "'", ""), """", "")
End Sub

'************************************************************************
'*  関数名    : Public Function cfValidateIsBlank
'*  機能概要  : ブランクチェック
'*  引数      : ByVal vSheet : ワークシート
'*            : ByVal vRange : 対象セル
'*            : ByVal vName  : エラーメッセージ用の名称
'*  戻り値    : True:正常時、False:エラー時
'*  備考      : csValidateCommaAndQuoteも呼び出す
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Public Function cfValidateIsBlank(ByVal vSheet As Worksheet, ByVal vRange As Range, ByVal vName As String) As Boolean
    cfValidateIsBlank = False
    Call csValidateCommaAndQuote(vRange)
    If IsNull(vRange.Value) Or vRange.Value = "" Then
        vSheet.Select
        vRange.Select
        MsgBox vName & "を入力してください"
        Exit Function
    End If
    cfValidateIsBlank = True
End Function

'************************************************************************
'*  関数名    : Private Function cfLenB
'*  機能概要  : 全角文字を2として、文字の長さを数える
'*  引数      : ByVal vStrValue : 文字列
'*  戻り値    : 文字の長さ
'*  備考      :
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Private Function cfLenB(ByVal vStrValue) As Integer
    Dim xCount As Integer
    Dim xChar As String
    Dim xAscCodeHex As String
    Dim xIdx As Integer
    xCount = 0
    If Len(vStrValue) = 0 Then
        cfLenB = 0
        Exit Function
    End If
    '1文字ずつ処理
    For xIdx = 1 To Len(vStrValue)
        xCount = xCount + 1
        xChar = Mid(vStrValue, xIdx, 1)
        xAscCodeHex = Hex(Asc(xChar))
        If Len(xAscCodeHex) > 2 Then
            If InStr(C_HANKAKU_TXT, xChar) = 0 Then
                xCount = xCount + 1
            End If
        End If
    Next
    cfLenB = xCount
End Function

'************************************************************************
'*  関数名    : Public Function cfValidateHankakuLength
'*  機能概要  : 半角文字数チェック
'*  引数      : ByVal vSheet : ワークシート
'*            : ByVal vRange     : 対象セル
'*            : ByVal vMaxLength : 最大文字数
'*  戻り値    : True:正常時、False:エラー時
'*  備考      : 全角・文字数超過はエラー
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Public Function cfValidateHankakuLength(ByVal vSheet As Worksheet, ByVal vRange As Range, ByVal vMaxLength As Integer) As Boolean
    Dim xValue As String
    cfValidateHankakuLength = False
    Call csValidateCommaAndQuote(vRange)
    xValue = vRange.Value
    '全角はエラー
    If Len(xValue) <> cfLenB(xValue) Then
        vSheet.Select
        vRange.Select
        MsgBox "半角で入力してください"
        Exit Function
    End If
    '文字数超過はエラー
    If Len(CStr(xValue)) > vMaxLength Then
        vSheet.Select
        vRange.Select
        MsgBox "半角" & CStr(vMaxLength) & "文字以内で入力してください"
        Exit Function
    End If
    cfValidateHankakuLength = True
End Function

'************************************************************************
'*  関数名    : Public Function cfValidateZenkakuLength
'*  機能概要  : 半角文字数チェック
'*  引数      : ByVal vSheet : ワークシート
'*            : ByVal vRange     : 対象セル
'*            : ByVal vMaxLength : 最大バイト数
'*  戻り値    : True:正常時、False:エラー時
'*  備考      : 全角は２バイト・文字数超過はエラー
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Public Function cfValidateZenkakuLength(ByVal vSheet As Worksheet, ByVal vRange As Range, ByVal vMaxLength As Integer) As Boolean
    Dim xValue As String
    cfValidateZenkakuLength = False
    Call csValidateCommaAndQuote(vRange)
    xValue = vRange.Value
    '文字数超過はエラー
    If cfLenB(CStr(xValue)) > vMaxLength Then
        vSheet.Select
        vRange.Select
        MsgBox "全角" & CStr(CInt(vMaxLength / 2)) & "文字以内で入力してください"
        Exit Function
    End If
    cfValidateZenkakuLength = True
End Function

'************************************************************************
'*  関数名    : Public Function cfValidateIsNumeric
'*  機能概要  : 数値チェック
'*  引数      : ByVal vSheet : ワークシート
'*            : ByVal vRange     : 対象セル
'*            : ByVal vKetaSeisu : 整数部桁数
'*            : ByVal vKetaShosu : 小数部桁数
'*            : ByVal vPositiveOnly : 正数チェック要否
'*  戻り値    : True:正常時、False:エラー時
'*  備考      :
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Public Function cfValidateIsNumeric(ByVal vSheet As Worksheet, ByVal vRange As Range, ByVal vKetaSeisu As Integer, ByVal vKetaShosu As Integer, ByVal vPositiveOnly As Boolean) As Boolean
    Dim xStrValue As String
    Dim xStrValue2 As String
    Dim xChar As String
    Dim xIdx As Integer
    cfValidateIsNumeric = False
    xStrValue = vRange.Value
    If xStrValue = "" Then
        'エラーとしない
        cfValidateIsNumeric = True
        Exit Function
    End If
    If Not (IsNumeric(xStrValue)) Then
        vSheet.Select
        vRange.Select
        MsgBox "正しい数値を入力してください"
        Exit Function
    End If
    If Left(xStrValue, 1) = "-" Then
        xStrValue = Mid(xStrValue, 2, Len(xStrValue) - 1)
    End If
    For xIdx = 1 To Len(xStrValue)
        xChar = Mid(xStrValue, xIdx, 1)
        If InStr("0123456789.", xChar) = 0 Then
            vSheet.Select
            vRange.Select
            MsgBox "正しい数値を入力してください"
            Exit Function
        End If
    Next
    If InStr(xStrValue, ".") > 0 Then
        xStrValue2 = Left(xStrValue, InStr(xStrValue, ".") - 1)
        If (Len(xStrValue2) > vKetaSeisu) Then
            vSheet.Select
            vRange.Select
            MsgBox "規定以上の数値を入力しています"
            Exit Function
        End If
        If vKetaShosu > 0 Then
            xStrValue2 = Mid(xStrValue, InStr(xStrValue, ".") + 1, Len(xStrValue) - InStr(xStrValue, "."))
            If (Len(xStrValue2) > vKetaShosu) Then
                vSheet.Select
                vRange.Select
                MsgBox "小数部分は" & vKetaShosu & "桁以内です"
                Exit Function
            End If
        Else
            vSheet.Select
            vRange.Select
            MsgBox "小数は入力できません"
            Exit Function
        End If
    Else
        If (Len(xStrValue) > vKetaSeisu) Then
            vSheet.Select
            vRange.Select
            MsgBox "規定以上の数値を入力しています"
            Exit Function
        End If
    End If
    If vPositiveOnly Then
        If Not (cfValidateMinus(vSheet, vRange)) Then
            Exit Function
        End If
    End If
    
    cfValidateIsNumeric = True
End Function

'************************************************************************
'*  関数名    : Public Function cfValidateMinus
'*  機能概要  : マイナスチェック
'*  引数      : ByVal vSheet : ワークシート
'*            : ByVal vRange     : 対象セル
'*  戻り値    : True:正常時、False:エラー時
'*  備考      :
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Public Function cfValidateMinus(ByVal vSheet As Worksheet, ByVal vRange As Range) As Boolean
    cfValidateMinus = False
    If Left(vRange.Value, 1) = "-" Then
        vSheet.Select
        vRange.Select
        MsgBox "正しい数値を入力してください"
        Exit Function
    End If
    cfValidateMinus = True
End Function

'************************************************************************
'*  関数名    : Public Function cfValidateIsDate
'*  機能概要  : 日付妥当性チェック
'*  引数      : ByVal vSheet : ワークシート
'*            : ByVal vRange     : 対象セル
'*  戻り値    : True:正常時、False:エラー時
'*  備考      :
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Public Function cfValidateIsDate(ByVal vSheet As Worksheet, ByVal vRange As Range) As Boolean
    Dim xDate As Date
    cfValidateIsDate = False
    If vRange.Value = "" Then
        'エラーとしない
        cfValidateIsDate = True
        Exit Function
    End If
    If Not (IsDate(vRange.Value)) Then
        vSheet.Select
        vRange.Select
        MsgBox "日付の設定が誤っています。" & vbCrLf & """YYYY/MM/DD""形式で入力してください。"
        Exit Function
    End If
    'YYYY/MM/DD書式に矯正
    vRange.Value = FormatDateTime(vRange.Value, vbShortDate)
    cfValidateIsDate = True
End Function
