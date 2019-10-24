VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "MitsumoriValidator"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'************************************************************************
'*  クラス名  : MitsumoriValidator
'*  機能概要  : 見積書の入力チェック処理をまとめたクラス
'*  備考      :
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*            : Rev 13.10.9  No.13_017 国分(商品検索改修) 各種改修 by 吉村
'************************************************************************
'アップロードフォーマットにおける明細項目数
Private Const C_MEISAI_COLUMN_SIZE As Integer = 53
'テンプレートシートにおける明細行オフセット
Private Const C_MEISAI_ROW_OFFSET As Integer = 35
'明細最大項目数
Private Const C_MEISAI_MAX = 9999

'************************************************************************
'*  関数名    : Private Sub Class_Initialize
'*  機能概要  : コンストラクタ（特に処理なし）
'*  引数      : なし
'*  備考      :
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Private Sub Class_Initialize()

End Sub

'************************************************************************
'*  関数名    : Private Sub Class_Terminate
'*  機能概要  : デストラクタ（特に処理なし）
'*  引数      : なし
'*  備考      :
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Private Sub Class_Terminate()

End Sub

'************************************************************************
'*  関数名    : Public Property Get MeisaiCount
'*  機能概要  : TargetWorkSheetから明細項目数を取得する
'*  引数      : ByVal vSheet : ワークシート
'*  備考      : 全項目空白な行のひとつ前を
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Public Property Get MeisaiCount(ByVal vSheet As Worksheet)
    Dim xFlg As Boolean
    Dim xRow As Integer
    Dim xIdx As Integer
    
    For MeisaiCount = 0 To Rows.Count - C_MEISAI_ROW_OFFSET - 1
        xFlg = True
        xRow = C_MEISAI_ROW_OFFSET + 1 + MeisaiCount
        For xIdx = 0 To C_MEISAI_COLUMN_SIZE - 1
            If vSheet.Cells(xRow, xIdx + 2) <> "" Then
                xFlg = False
                Exit For
            End If
        Next
        If xFlg Then
            Exit Property
        End If
    Next
End Property

'************************************************************************
'*  関数名    : Public Sub ClearMeisai
'*  機能概要  : TargetWorkSheetの明細をクリアする
'*  引数      : ByVal vSheet : ワークシート
'*  備考      :
'*  更新履歴  : Rev 13.10.9  No.13_017 国分(商品検索改修) 各種改修 新規作成 by 吉村
'************************************************************************
Public Sub ClearMeisai(ByVal vSheet As Worksheet)
    If Rows.Count > C_MEISAI_ROW_OFFSET Then
        vSheet.Range((C_MEISAI_ROW_OFFSET + 1) & ":" & (vSheet.Rows.Count)).Delete
    End If
End Sub

'************************************************************************
'*  関数名    : Public Function ValidateSheet
'*  機能概要  : シート単位の入力チェックを行う。
'*  引数      : ByVal vSheet      : ワークシート
'*            : ByVal vFirstSheet : 先頭のワークシート
'*  戻り値    : 正常時:True、エラー時:False
'*  備考      :
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*            : Rev 13.10.9  No.13_017 国分(商品検索改修) 各種改修 by 吉村
'************************************************************************
Public Function ValidateSheet(ByVal vSheet As Worksheet, ByVal vFirstSheet As Worksheet) As Boolean
    Dim xMeisaiCount As Long
    Dim xRowIdx As Long
    
    ValidateSheet = False
    
    If Not (ValidateLabel(vSheet)) Then
        vSheet.Select
        vSheet.Range("$A$1").Select
        MsgBox "行や列の不正な追加・削除が行われているため、処理を続行できません。" & vbCrLf & "シートを最初から作成しなおしてください。"
        Exit Function
    End If
    
    If Not (ValidateHeader(vSheet, vFirstSheet)) Then
        Exit Function
    End If
    
    xMeisaiCount = MeisaiCount(vSheet)
    If xMeisaiCount > C_MEISAI_MAX Then
        vSheet.Select
        vSheet.Range("$B$" & (C_MEISAI_ROW_OFFSET + C_MEISAI_MAX + 1)).Select
        MsgBox "明細項目が多すぎます。" & vbCrLf & "明細項目は" & C_MEISAI_MAX & "件までです。"
        Exit Function
    End If
    
    For xRowIdx = 1 To xMeisaiCount
        If Not (ValidateMeisai(vSheet, xRowIdx)) Then
            Exit Function
        End If
    Next

    ValidateSheet = True
End Function

'************************************************************************
'*  関数名    : Public Function ValidateLabel
'*  機能概要  : ラベルが正しいかどうかチェックを行う。
'*  引数      : ByVal vSheet      : ワークシート
'*  戻り値    : 正常時:True、エラー時:False
'*  備考      :
'*  更新履歴  : Rev 13.10.9  No.13_017 国分(商品検索改修) 各種改修 新規作成 by 吉村
'************************************************************************
Public Function ValidateLabel(ByVal vSheet As Worksheet) As Boolean
    ValidateLabel = False
    If vSheet.Range("D2").Value = "" Then Exit Function
    If vSheet.Range("B6").Value <> "操作" Then Exit Function
    If vSheet.Range("B7").Value <> "見積書番号" Then Exit Function
    If vSheet.Range("B8").Value <> "会計単位　※必須" Then Exit Function
    If vSheet.Range("B9").Value <> "見積先　※必須" Then Exit Function
    If vSheet.Range("B10").Value <> "得意先CD　※必須" Then Exit Function
    If vSheet.Range("B11").Value <> "得意先表示名　※必須" Then Exit Function
    If vSheet.Range("B12").Value <> "得意先担当者名　※必須" Then Exit Function
    If vSheet.Range("B13").Value <> "提出日　※必須" Then Exit Function
    If vSheet.Range("B14").Value <> "単価基準日　※必須" Then Exit Function
    If vSheet.Range("B15").Value <> "見積有効期限" Then Exit Function
    If vSheet.Range("B16").Value <> "納品場所" Then Exit Function
    If vSheet.Range("B17").Value <> "支払条件" Then Exit Function
    If vSheet.Range("B18").Value <> "見積者会社名/部署名" Then Exit Function
    If vSheet.Range("B19").Value <> "見積者名" Then Exit Function
    If vSheet.Range("B20").Value <> "見積者住所" Then Exit Function
    If vSheet.Range("B21").Value <> "見積者TEL" Then Exit Function
    If vSheet.Range("B22").Value <> "見積者FAX" Then Exit Function
    If vSheet.Range("B23").Value <> "見積者メールアドレス" Then Exit Function
    If vSheet.Range("B24").Value <> "摘要" Then Exit Function
    If vSheet.Range("B27").Value <> "備考（キーワード）" Then Exit Function
    If vSheet.Range("B28").Value <> "発行区分　※必須" Then Exit Function
    If vSheet.Range("B34").Value <> "国分商品コード" Then Exit Function
    If vSheet.Range("C34").Value <> "得意先商品コード" Then Exit Function
    If vSheet.Range("D34").Value <> "JANコード" Then Exit Function
    If vSheet.Range("E34").Value <> "メーカー" Then Exit Function
    If vSheet.Range("G34").Value <> "商品名称" & vbLf & "※必須" Then Exit Function
    If vSheet.Range("H34").Value <> "規格" Then Exit Function
    If vSheet.Range("I34").Value <> "入数" Then Exit Function
    If vSheet.Range("J34").Value <> "単位" Then Exit Function
    If vSheet.Range("K34").Value <> "温度帯" Then Exit Function
    If vSheet.Range("L34").Value <> "賞味期間" Then Exit Function
    If vSheet.Range("N34").Value <> "配送ロット数" Then Exit Function
    If vSheet.Range("P34").Value <> "PBサイン" Then Exit Function
    If vSheet.Range("Q34").Value <> "配送形態" Then Exit Function
    If vSheet.Range("R34").Value <> "仕入先" Then Exit Function
    If vSheet.Range("T34").Value <> "生販単価" Then Exit Function
    If vSheet.Range("U34").Value <> "納価" Then Exit Function
    If vSheet.Range("V34").Value <> "仕入割戻" Then Exit Function
    If vSheet.Range("X34").Value <> "仕入条件1" Then Exit Function
    If vSheet.Range("Z34").Value <> "仕入条件2" Then Exit Function
    If vSheet.Range("AB34").Value <> "約定条件1" Then Exit Function
    If vSheet.Range("AD34").Value <> "約定条件2" Then Exit Function
    If vSheet.Range("AF34").Value <> "売上割戻" Then Exit Function
    If vSheet.Range("AH34").Value <> "役務収益" Then Exit Function
    If vSheet.Range("AJ34").Value <> "物流費" Then Exit Function
    If vSheet.Range("AL34").Value <> "売上総利益額" Then Exit Function
    If vSheet.Range("AM34").Value <> "売上総利益率" Then Exit Function
    If vSheet.Range("AN34").Value <> "限界利益額" Then Exit Function
    If vSheet.Range("AO34").Value <> "限界利益率" Then Exit Function
    If vSheet.Range("AP34").Value <> "備考" Then Exit Function
    If vSheet.Range("AQ34").Value <> "備考（キーワード）" Then Exit Function
    If vSheet.Range("AR34").Value <> "初回入庫日" Then Exit Function
    If vSheet.Range("AS34").Value <> "初回在庫数" Then Exit Function
    If vSheet.Range("AT34").Value <> "在庫先" Then Exit Function
    If vSheet.Range("AU34").Value <> "出庫単位" Then Exit Function
    If vSheet.Range("AV34").Value <> "返品可否" Then Exit Function
    If vSheet.Range("AX34").Value <> "規格書取得有無" Then Exit Function
    If vSheet.Range("AZ34").Value <> "採用情報" Then Exit Function
    If vSheet.Range("E35").Value <> "コード" Then Exit Function
    If vSheet.Range("F35").Value <> "表示名称" Then Exit Function
    If vSheet.Range("L35").Value <> "値" Then Exit Function
    If vSheet.Range("M35").Value <> "単位" Then Exit Function
    If vSheet.Range("N35").Value <> "値" Then Exit Function
    If vSheet.Range("O35").Value <> "単位" Then Exit Function
    If vSheet.Range("R35").Value <> "コード" Then Exit Function
    If vSheet.Range("S35").Value <> "表示名称" Then Exit Function
    If vSheet.Range("V35").Value <> "区分" Then Exit Function
    If vSheet.Range("W35").Value <> "値" Then Exit Function
    If vSheet.Range("X35").Value <> "区分" Then Exit Function
    If vSheet.Range("Y35").Value <> "値" Then Exit Function
    If vSheet.Range("Z35").Value <> "区分" Then Exit Function
    If vSheet.Range("AA35").Value <> "値" Then Exit Function
    If vSheet.Range("AB35").Value <> "区分" Then Exit Function
    If vSheet.Range("AC35").Value <> "値" Then Exit Function
    If vSheet.Range("AD35").Value <> "区分" Then Exit Function
    If vSheet.Range("AE35").Value <> "値" Then Exit Function
    If vSheet.Range("AF35").Value <> "区分" Then Exit Function
    If vSheet.Range("AG35").Value <> "値" Then Exit Function
    If vSheet.Range("AH35").Value <> "区分" Then Exit Function
    If vSheet.Range("AI35").Value <> "値" Then Exit Function
    If vSheet.Range("AJ35").Value <> "区分" Then Exit Function
    If vSheet.Range("AK35").Value <> "値" Then Exit Function
    If vSheet.Range("AW35").Value <> "コメント" Then Exit Function
    If vSheet.Range("AY35").Value <> "コメント" Then Exit Function
    If vSheet.Range("BA35").Value <> "コメント" Then Exit Function
    If vSheet.Range("BB35").Value <> "採用日" Then Exit Function
    
    ValidateLabel = True
End Function

'************************************************************************
'*  関数名    : Public Function ValidateHeader
'*  機能概要  : ヘッダ項目の入力チェックを行う。
'*  引数      : ByVal vSheet      : ワークシート
'*            : ByVal vFirstSheet : 先頭のワークシート
'*  戻り値    : 正常時:True、エラー時:False
'*  備考      :
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*            : Rev 13.10.9  No.13_017 国分(商品検索改修) 各種改修 by 吉村
'************************************************************************
Public Function ValidateHeader(ByVal vSheet As Worksheet, ByVal vFirstSheet As Worksheet) As Boolean
    Dim Validator As New Validator
    Dim TypeDefinition As New TypeDefinition
    Dim xRange As Range
    
    ValidateHeader = False
    
    '見積書番号(保護かけてある)
    Set xRange = vSheet.Range("$D$7")
    Call Validator.csValidateCommaAndQuote(xRange)
    '会計単位
    Set xRange = vSheet.Range("$D$8")
    If vSheet.Name = vFirstSheet.Name Then
        '先頭のシート
        If Not (Validator.cfValidateIsBlank(vSheet, xRange, "会計単位")) Then
            Exit Function
        End If
        If Not (Validator.cfValidateHankakuLength(vSheet, xRange, 2)) Then
            Exit Function
        End If
    Else
        '先頭のシートと同一でなければならない
        If xRange.Value <> vFirstSheet.Range("$D$8").Value Then
            vSheet.Select
            xRange.Select
            MsgBox "会計単位の異なる見積書を同時にアップロードする事はできません"
            Exit Function
        End If
    End If
    '見積先
    Set xRange = vSheet.Range("$D$9")
    If Not (TypeDefinition.cfIsValidText("見積先", xRange.Value)) Then
        vSheet.Select
        xRange.Select
        MsgBox "見積先の値が不正です"
        Exit Function
    End If
    '得意先CD
    Set xRange = vSheet.Range("$D$10")
    If Not (Validator.cfValidateIsBlank(vSheet, xRange, "得意先CD")) Then
        Exit Function
    End If
    If TypeDefinition.cfIs得意先(vSheet.Range("$D$9").Value) Then
        If Not (Validator.cfValidateHankakuLength(vSheet, xRange, 8)) Then
            Exit Function
        End If
    Else
        If Not (Validator.cfValidateHankakuLength(vSheet, xRange, 4)) Then
            Exit Function
        End If
    End If
    '得意先表示名
    Set xRange = vSheet.Range("$D$11")
    If Not (Validator.cfValidateIsBlank(vSheet, xRange, "得意先表示名")) Then
        Exit Function
    End If
    If Not (Validator.cfValidateZenkakuLength(vSheet, xRange, 50)) Then
        Exit Function
    End If
    '得意先担当者名
    Set xRange = vSheet.Range("$D$12")
    If Not (Validator.cfValidateIsBlank(vSheet, xRange, "得意先担当者名")) Then
        Exit Function
    End If
    If Not (Validator.cfValidateZenkakuLength(vSheet, xRange, 50)) Then
        Exit Function
    End If
    '提出日
    Set xRange = vSheet.Range("$D$13")
    If Not (Validator.cfValidateIsBlank(vSheet, xRange, "提出日")) Then
        Exit Function
    End If
    If Not (Validator.cfValidateIsDate(vSheet, xRange)) Then
        Exit Function
    End If
    '単価基準日
    Set xRange = vSheet.Range("$D$14")
    If Not (Validator.cfValidateIsBlank(vSheet, xRange, "単価基準日")) Then
        Exit Function
    End If
    If Not (Validator.cfValidateIsDate(vSheet, xRange)) Then
        Exit Function
    End If
    '見積有効期限
    Set xRange = vSheet.Range("$D$15")
    If Not (Validator.cfValidateZenkakuLength(vSheet, xRange, 100)) Then
        Exit Function
    End If
    '納品場所
    Set xRange = vSheet.Range("$D$16")
    If Not (Validator.cfValidateZenkakuLength(vSheet, xRange, 100)) Then
        Exit Function
    End If
    '支払条件
    Set xRange = vSheet.Range("$D$17")
    If Not (Validator.cfValidateZenkakuLength(vSheet, xRange, 100)) Then
        Exit Function
    End If
    '見積者住所
    Set xRange = vSheet.Range("$D$20")
    If Not (Validator.cfValidateZenkakuLength(vSheet, xRange, 100)) Then
        Exit Function
    End If
    Set xRange = vSheet.Range("$D$18")
    If Not (Validator.cfValidateZenkakuLength(vSheet, xRange, 100)) Then
        Exit Function
    End If
    '見積者名
    Set xRange = vSheet.Range("$D$19")
    If Not (Validator.cfValidateZenkakuLength(vSheet, xRange, 100)) Then
        Exit Function
    End If
    '見積者TEL
    Set xRange = vSheet.Range("$D$21")
    If Not (Validator.cfValidateHankakuLength(vSheet, xRange, 15)) Then
        Exit Function
    End If
    '見積者FAX
    Set xRange = vSheet.Range("$D$22")
    If Not (Validator.cfValidateHankakuLength(vSheet, xRange, 15)) Then
        Exit Function
    End If
    '見積者メールアドレス
    Set xRange = vSheet.Range("$D$23")
    If Not (Validator.cfValidateHankakuLength(vSheet, xRange, 100)) Then
        Exit Function
    End If
    '摘要
    Set xRange = vSheet.Range("$D$24")
    If Not (Validator.cfValidateZenkakuLength(vSheet, xRange, 200)) Then
        Exit Function
    End If
    '備考 (キーワード)
    Set xRange = vSheet.Range("$D$27")
    If Not (Validator.cfValidateZenkakuLength(vSheet, xRange, 100)) Then
        Exit Function
    End If
    '発行区分
    Set xRange = vSheet.Range("$D$28")
    If Not (TypeDefinition.cfIsValidText("発行区分", xRange.Value)) Then
        vSheet.Select
        xRange.Select
        MsgBox "発行区分の値が不正です"
        Exit Function
    End If
    
    ValidateHeader = True
End Function

'************************************************************************
'*  関数名    : Public Function ValidateMeisai
'*  機能概要  : 明細項目の入力チェックを行う。
'*  引数      : ByVal vSheet : ワークシート
'*            : ByVal vRowIdx : 明細行インデックス（1～）
'*  戻り値    : 正常時:True、エラー時:False
'*  備考      :
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*            : Rev 13.10.9  No.13_017 国分(商品検索改修) 各種改修 by 吉村
'************************************************************************
Public Function ValidateMeisai(ByVal vSheet As Worksheet, ByVal vRowIdx As Long) As Boolean
    Dim Validator As New Validator
    Dim TypeDefinition As New TypeDefinition
    Dim xRow As Long
    Dim xRange As Variant
    
    ValidateMeisai = False
    
    xRow = C_MEISAI_ROW_OFFSET + vRowIdx
    '国分商品コード(KKコード)
    Set xRange = vSheet.Cells(xRow, 2)
    If Not (Validator.cfValidateHankakuLength(vSheet, xRange, 7)) Then
        Exit Function
    End If
    '見積先商品コード(得意先商品コード)
    Set xRange = vSheet.Cells(xRow, 3)
    If Not (Validator.cfValidateHankakuLength(vSheet, xRange, 20)) Then
        Exit Function
    End If
    'JANコード
    Set xRange = vSheet.Cells(xRow, 4)
    If Not (Validator.cfValidateHankakuLength(vSheet, xRange, 13)) Then
        Exit Function
    End If
    'メーカーコード
    Set xRange = vSheet.Cells(xRow, 5)
    If Not (Validator.cfValidateHankakuLength(vSheet, xRange, 5)) Then
        Exit Function
    End If
    'メーカー表示名称
    Set xRange = vSheet.Cells(xRow, 6)
    If Not (Validator.cfValidateZenkakuLength(vSheet, xRange, 50)) Then
        Exit Function
    End If
    '商品名称
    Set xRange = vSheet.Cells(xRow, 7)
    If Not (Validator.cfValidateIsBlank(vSheet, xRange, "商品名称")) Then
        Exit Function
    End If
    If Not (Validator.cfValidateZenkakuLength(vSheet, xRange, 40)) Then
        Exit Function
    End If
    '規格
    Set xRange = vSheet.Cells(xRow, 8)
    If Not (Validator.cfValidateZenkakuLength(vSheet, xRange, 12)) Then
        Exit Function
    End If
    '入数
    Set xRange = vSheet.Cells(xRow, 9)
    If Not (Validator.cfValidateIsNumeric(vSheet, xRange, 4, 0, True)) Then
        Exit Function
    End If
    '単位
    Set xRange = vSheet.Cells(xRow, 10)
    If Not (TypeDefinition.cfIsValidText("単位", xRange.Value)) Then
        vSheet.Select
        xRange.Select
        MsgBox "単位の値が不正です"
        Exit Function
    End If
    '温度帯
    Set xRange = vSheet.Cells(xRow, 11)
    If Not (TypeDefinition.cfIsValidText("温度帯", xRange.Value)) Then
        vSheet.Select
        xRange.Select
        MsgBox "温度帯の値が不正です"
        Exit Function
    End If
    '賞味期間
    Set xRange = vSheet.Cells(xRow, 12)
    If vSheet.Cells(xRow, 13).Value <> "" Then
        If Not (Validator.cfValidateIsBlank(vSheet, xRange, "賞味期間")) Then
            Exit Function
        End If
    End If
    If Not (Validator.cfValidateIsNumeric(vSheet, xRange, 4, 0, True)) Then
        Exit Function
    End If
    '賞味期間単位
    Set xRange = vSheet.Cells(xRow, 13)
    If vSheet.Cells(xRow, 12).Value <> "" Then
        If TypeDefinition.cfGetValue("賞味期間単位", xRange.Value) = "" Then
            vSheet.Select
            xRange.Select
            MsgBox "賞味期間単位が未選択です"
            Exit Function
        End If
    End If
    If Not (TypeDefinition.cfIsValidText("賞味期間単位", xRange.Value)) Then
        vSheet.Select
        xRange.Select
        MsgBox "賞味期間単位の値が不正です"
        Exit Function
    End If
    '配送ロット数
    Set xRange = vSheet.Cells(xRow, 14)
    If vSheet.Cells(xRow, 15).Value <> "" Then
        If Not (Validator.cfValidateIsBlank(vSheet, xRange, "配送ロット数")) Then
            Exit Function
        End If
    End If
    If Not (Validator.cfValidateZenkakuLength(vSheet, xRange, 30)) Then
        Exit Function
    End If
    '配送ロット数単位
    Set xRange = vSheet.Cells(xRow, 15)
    If vSheet.Cells(xRow, 14).Value <> "" Then
        If TypeDefinition.cfGetValue("配送ロット数単位", xRange.Value) = "" Then
            vSheet.Select
            xRange.Select
            MsgBox "配送ロット数単位が未選択です"
            Exit Function
        End If
    End If
    If Not (TypeDefinition.cfIsValidText("配送ロット数単位", xRange.Value)) Then
        vSheet.Select
        xRange.Select
        MsgBox "配送ロット数単位の値が不正です"
        Exit Function
    End If
    'PBNBサイン(PBサイン)
    Set xRange = vSheet.Cells(xRow, 16)
    If Not (TypeDefinition.cfIsValidText("PBNBサイン", xRange.Value)) Then
        vSheet.Select
        xRange.Select
        MsgBox "PBサインの値が不正です"
        Exit Function
    End If
    '配送形態
    Set xRange = vSheet.Cells(xRow, 17)
    If Not (TypeDefinition.cfIsValidText("配送形態", xRange.Value)) Then
        vSheet.Select
        xRange.Select
        MsgBox "配送形態の値が不正です"
        Exit Function
    End If
    '仕入先コード
    Set xRange = vSheet.Cells(xRow, 18)
    If Not (Validator.cfValidateHankakuLength(vSheet, xRange, 6)) Then
        Exit Function
    End If
    '仕入先表示名称
    Set xRange = vSheet.Cells(xRow, 19)
    If Not (Validator.cfValidateZenkakuLength(vSheet, xRange, 50)) Then
        Exit Function
    End If
    '生販単価
    Set xRange = vSheet.Cells(xRow, 20)
    If TypeDefinition.cfIs採用(vSheet.Cells(xRow, 52).Value) Then
        If Not (Validator.cfValidateIsBlank(vSheet, xRange, "生販単価")) Then
            Exit Function
        End If
    End If
    If Not (Validator.cfValidateIsNumeric(vSheet, xRange, 7, 2, True)) Then
        Exit Function
    End If
    '納価
    Set xRange = vSheet.Cells(xRow, 21)
    If TypeDefinition.cfIs採用(vSheet.Cells(xRow, 52).Value) Then
        If Not (Validator.cfValidateIsBlank(vSheet, xRange, "納価")) Then
            Exit Function
        End If
    End If
    If Not (Validator.cfValidateIsNumeric(vSheet, xRange, 7, 2, True)) Then
        Exit Function
    End If
    '仕入割戻区分
    Set xRange = vSheet.Cells(xRow, 22)
    If xRange.Value = "" Then
        If vSheet.Cells(xRow, 23).Value <> "" Then
            vSheet.Select
            xRange.Select
            MsgBox "仕入割戻区分が未選択です"
            Exit Function
        End If
    Else
        If Not (TypeDefinition.cfIsValidText("率額区分", xRange.Value)) Then
            vSheet.Select
            xRange.Select
            MsgBox "仕入割戻区分の値が不正です"
            Exit Function
        End If
    End If
    '仕入割戻
    Set xRange = vSheet.Cells(xRow, 23)
    If Not (Validator.cfValidateIsNumeric(vSheet, xRange, 7, 2, False)) Then
        Exit Function
    End If
    '仕入条件1区分
    Set xRange = vSheet.Cells(xRow, 24)
    If xRange.Value = "" Then
        If vSheet.Cells(xRow, 25).Value <> "" Then
            vSheet.Select
            xRange.Select
            MsgBox "仕入条件1区分が未選択です"
            Exit Function
        End If
    Else
        If Not (TypeDefinition.cfIsValidText("率額区分", xRange.Value)) Then
            vSheet.Select
            xRange.Select
            MsgBox "仕入条件1区分の値が不正です"
            Exit Function
        End If
    End If
    '仕入条件1
    Set xRange = vSheet.Cells(xRow, 25)
    If Not (Validator.cfValidateIsNumeric(vSheet, xRange, 7, 2, False)) Then
        Exit Function
    End If
    '仕入条件2区分
    Set xRange = vSheet.Cells(xRow, 26)
    If xRange.Value = "" Then
        If vSheet.Cells(xRow, 27).Value <> "" Then
            vSheet.Select
            xRange.Select
            MsgBox "仕入条件2区分が未選択です"
            Exit Function
        End If
    Else
        If Not (TypeDefinition.cfIsValidText("率額区分", xRange.Value)) Then
            vSheet.Select
            xRange.Select
            MsgBox "仕入条件2区分の値が不正です"
            Exit Function
        End If
    End If
    '仕入条件2
    Set xRange = vSheet.Cells(xRow, 27)
    If Not (Validator.cfValidateIsNumeric(vSheet, xRange, 7, 2, False)) Then
        Exit Function
    End If
    '約定条件1区分
    Set xRange = vSheet.Cells(xRow, 28)
    If xRange.Value = "" Then
        If vSheet.Cells(xRow, 29).Value <> "" Then
            vSheet.Select
            xRange.Select
            MsgBox "約定条件1区分が未選択です"
            Exit Function
        End If
    Else
        If Not (TypeDefinition.cfIsValidText("率額区分", xRange.Value)) Then
            vSheet.Select
            xRange.Select
            MsgBox "約定条件1区分の値が不正です"
            Exit Function
        End If
    End If
    '約定条件1
    Set xRange = vSheet.Cells(xRow, 29)
    If Not (Validator.cfValidateIsNumeric(vSheet, xRange, 7, 2, False)) Then
        Exit Function
    End If
    '約定条件2区分
    Set xRange = vSheet.Cells(xRow, 30)
    If xRange.Value = "" Then
        If vSheet.Cells(xRow, 31).Value <> "" Then
            vSheet.Select
            xRange.Select
            MsgBox "約定条件2区分が未選択です"
            Exit Function
        End If
    Else
        If Not (TypeDefinition.cfIsValidText("率額区分", xRange.Value)) Then
            vSheet.Select
            xRange.Select
            MsgBox "約定条件2区分の値が不正です"
            Exit Function
        End If
    End If
    '約定条件2
    Set xRange = vSheet.Cells(xRow, 31)
    If Not (Validator.cfValidateIsNumeric(vSheet, xRange, 7, 2, False)) Then
        Exit Function
    End If
    '売上割戻区分
    Set xRange = vSheet.Cells(xRow, 32)
    If xRange.Value = "" Then
        If vSheet.Cells(xRow, 33).Value <> "" Then
            vSheet.Select
            xRange.Select
            MsgBox "売上割戻区分が未選択です"
            Exit Function
        End If
    Else
        If Not (TypeDefinition.cfIsValidText("率額区分", xRange.Value)) Then
            vSheet.Select
            xRange.Select
            MsgBox "売上割戻区分の値が不正です"
            Exit Function
        End If
    End If
    '売上割戻
    Set xRange = vSheet.Cells(xRow, 33)
    If Not (Validator.cfValidateIsNumeric(vSheet, xRange, 7, 2, False)) Then
        Exit Function
    End If
    '役務収益区分
    Set xRange = vSheet.Cells(xRow, 34)
    If xRange.Value = "" Then
        If vSheet.Cells(xRow, 35).Value <> "" Then
            vSheet.Select
            xRange.Select
            MsgBox "役務収益区分が未選択です"
            Exit Function
        End If
    Else
        If Not (TypeDefinition.cfIsValidText("率額区分", xRange.Value)) Then
            vSheet.Select
            xRange.Select
            MsgBox "役務収益区分の値が不正です"
            Exit Function
        End If
    End If
    '役務収益
    Set xRange = vSheet.Cells(xRow, 35)
    If Not (Validator.cfValidateIsNumeric(vSheet, xRange, 7, 2, False)) Then
        Exit Function
    End If
    '物流費区分
    Set xRange = vSheet.Cells(xRow, 36)
    If xRange.Value = "" Then
        If vSheet.Cells(xRow, 37).Value <> "" Then
            vSheet.Select
            xRange.Select
            MsgBox "物流費区分が未選択です"
            Exit Function
        End If
    Else
        If Not (TypeDefinition.cfIsValidText("率額区分", xRange.Value)) Then
            vSheet.Select
            xRange.Select
            MsgBox "物流費区分の値が不正です"
            Exit Function
        End If
    End If
    '物流費
    Set xRange = vSheet.Cells(xRow, 37)
    If Not (Validator.cfValidateIsNumeric(vSheet, xRange, 7, 2, False)) Then
        Exit Function
    End If
    '売上総利益額
    vSheet.Cells(xRow, 38).Formula = "=Calculate売上総利益額($D$2, ROW())"
    Set xRange = vSheet.Cells(xRow, 38)
    If xRange.Value <> "" Then
        If CCur(xRange.Value) >= 10000000 Or CCur(xRange.Value) <= -10000000 Then
            vSheet.Select
            xRange.Select
            MsgBox "計算結果が異常です" & vbCrLf & "入力内容を確認してください"
            Exit Function
        End If
    End If
    '売上総利益率
    vSheet.Cells(xRow, 39).Formula = "=Calculate売上総利益率($D$2, ROW())"
    Set xRange = vSheet.Cells(xRow, 39)
    If xRange.Value <> "" Then
        If CCur(xRange.Value) >= 10000000 Or CCur(xRange.Value) <= -10000000 Then
            vSheet.Select
            xRange.Select
            MsgBox "計算結果が異常です" & vbCrLf & "入力内容を確認してください"
            Exit Function
        End If
    End If
    '限界利益額
    vSheet.Cells(xRow, 40).Formula = "=Calculate限界利益額($D$2, ROW())"
    Set xRange = vSheet.Cells(xRow, 40)
    If xRange.Value <> "" Then
        If CCur(xRange.Value) >= 10000000 Or CCur(xRange.Value) <= -10000000 Then
            vSheet.Select
            xRange.Select
            MsgBox "計算結果が異常です" & vbCrLf & "入力内容を確認してください"
            Exit Function
        End If
    End If
    '限界利益率
    vSheet.Cells(xRow, 41).Formula = "=Calculate限界利益率($D$2, ROW())"
    Set xRange = vSheet.Cells(xRow, 41)
    If xRange.Value <> "" Then
        If CCur(xRange.Value) >= 10000000 Or CCur(xRange.Value) <= -10000000 Then
            vSheet.Select
            xRange.Select
            MsgBox "計算結果が異常です" & vbCrLf & "入力内容を確認してください"
            Exit Function
        End If
    End If
    '備考
    Set xRange = vSheet.Cells(xRow, 42)
    If Not (Validator.cfValidateZenkakuLength(vSheet, xRange, 100)) Then
        Exit Function
    End If
    'キーワード
    Set xRange = vSheet.Cells(xRow, 43)
    If Not (Validator.cfValidateZenkakuLength(vSheet, xRange, 100)) Then
        Exit Function
    End If
    '初回入庫日
    Set xRange = vSheet.Cells(xRow, 44)
    If Not (Validator.cfValidateZenkakuLength(vSheet, xRange, 30)) Then
        Exit Function
    End If
    '初回在庫数
    Set xRange = vSheet.Cells(xRow, 45)
    If Not (Validator.cfValidateZenkakuLength(vSheet, xRange, 30)) Then
        Exit Function
    End If
    '在庫先
    Set xRange = vSheet.Cells(xRow, 46)
    If Not (Validator.cfValidateZenkakuLength(vSheet, xRange, 50)) Then
        Exit Function
    End If
    '出庫単位
    Set xRange = vSheet.Cells(xRow, 47)
    If Not (Validator.cfValidateZenkakuLength(vSheet, xRange, 30)) Then
        Exit Function
    End If
    '返品可否
    Set xRange = vSheet.Cells(xRow, 48)
    If Not (TypeDefinition.cfIsValidText("返品可否", xRange.Value)) Then
        vSheet.Select
        xRange.Select
        MsgBox "返品可否の値が不正です"
        Exit Function
    End If
    '返品可否(コメント)
    Set xRange = vSheet.Cells(xRow, 49)
    If Not (Validator.cfValidateZenkakuLength(vSheet, xRange, 50)) Then
        Exit Function
    End If
    '規格書取得有無
    Set xRange = vSheet.Cells(xRow, 50)
    If Not (TypeDefinition.cfIsValidText("規格書取得有無", xRange.Value)) Then
        vSheet.Select
        xRange.Select
        MsgBox "規格書取得有無の値が不正です"
        Exit Function
    End If
    '規格書取得有無(コメント)
    Set xRange = vSheet.Cells(xRow, 51)
    If Not (Validator.cfValidateZenkakuLength(vSheet, xRange, 50)) Then
        Exit Function
    End If
    '採用情報
    Set xRange = vSheet.Cells(xRow, 52)
    If Not (TypeDefinition.cfIsValidText("採用情報", xRange.Value)) Then
        vSheet.Select
        xRange.Select
        MsgBox "採用情報の値が不正です"
        Exit Function
    End If
    '採用情報（コメント）
    Set xRange = vSheet.Cells(xRow, 53)
    If Not (Validator.cfValidateZenkakuLength(vSheet, xRange, 50)) Then
        Exit Function
    End If
    '採用日
    Set xRange = vSheet.Cells(xRow, 54)
    If TypeDefinition.cfIs採用(vSheet.Cells(xRow, 52).Value) Then
        If Not (Validator.cfValidateIsBlank(vSheet, xRange, "採用日付")) Then
            Exit Function
        End If
    End If
    If Not (Validator.cfValidateIsDate(vSheet, xRange)) Then
        Exit Function
    End If
    
    ValidateMeisai = True
End Function

