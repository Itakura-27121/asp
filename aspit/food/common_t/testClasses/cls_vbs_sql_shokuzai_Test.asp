<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ForTest.aspとクラスaspをINCLUDEすること)
'************************************************************************
%>
<!--#INCLUDE FILE="../include_ForTest.asp"-->
<!--#INCLUDE FILE="../vbs_sql_shokuzai.asp"-->
<%
'************************************************************************
'*  ファイル名  : cls_vbs_sql_shokuzai_Test.asp
'*  機能概要    : 「vbs_sql_shokuzai.asp」のテストasp
'*  備考        : 
'*  更新履歴    : Rev 17.10.4 新規作成 by 鈴木
'************************************************************************
Dim apclsObject             'テスト対象のクラスオブジェクト
Dim apintTestPatternID      'テストパターンID
Dim apstrTestPatternName    'テストパターン名称
Dim apstrReferenceSQL       '結果確認用のＳＱＬを記載
Dim apstrResultMesage       'テスト結果メッセージ
Dim aplngKigyoCd            '対象企業CD
Dim aplngTenpoCd            '対象店舗CD

    'グローバル変数初期化
    SESSION("PROCID") = "TEST" '※固定
    agstrLogName = "cls_vbs_sql_shokuzai_Test"
    agblnDebugMode = True
    
    'テストパターン指定
    apintTestPatternID = Request("testID")
    aplngKigyoCd       = Request("kigyoCd")
    aplngTenpoCd       = Request("tenpoCd")
    
    '--------------------------------------------------
    ' メイン処理呼び出し
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then
        'クラスオブジェクト生成
        Set apclsObject = New Argument_TenpoShiyoShokuzai
        
        'テスト実行
        Call asMain()
        
        'オブジェクト解放
        Set apclsObject = Nothing
        
        'DB接続解除
        Call cfCloseDatabase
        
    Else
        'DB接続エラー
        Response.Write "データベース接続エラー"
    End If


'************************************************************************
'*  関数名      : Sub asSetInput()
'*  機能概要    : テストパターン別のパラメータをセット
'*  引数        : 無し
'*  備考        : 
'************************************************************************
Sub asSetInput()
    
    '企業CD、店舗CD指定
    apclsObject.Condition_KigyoCd = aplngKigyoCd
    apclsObject.Condition_TenpoCd = aplngTenpoCd
    
    '--------------------------------------------------
    ' テストパターン別パラメータセット
    '--------------------------------------------------
    'テストパターンに応じてCase句を増やす
    Select Case apintTestPatternID
        Case 1
            apstrTestPatternName = "全項目取得"
            apclsObject.Select_KigyoItem = True
            apclsObject.Select_ShiiresakiItem = True
            apclsObject.Select_HaisoPatternCd = True
            apclsObject.Select_BaikaItem = True
            apclsObject.Select_HacchuAmountLimit = True
        Case 2
            apstrTestPatternName = "企業項目のみ取得"
            apclsObject.Select_KigyoItem = True
        Case 3
            apstrTestPatternName = "仕入先項目のみ取得"
            apclsObject.Select_ShiiresakiItem = True
        Case 4
            apstrTestPatternName = "配送ﾊﾟﾀｰﾝのみ取得"
            apclsObject.Select_HaisoPatternCd = True
        Case 5
            apstrTestPatternName = "売価項目のみ取得"
            apclsObject.Select_BaikaItem = True
        Case 6
            apstrTestPatternName = "発注量制御項目のみ取得"
            apclsObject.Select_HacchuAmountLimit = True
        Case Else
            apstrTestPatternName = "該当テストパターン無し"
            
    End Select
    
    '--------------------------------------------------
    ' 結果確認用のＳＱＬを記載（※パターンによって分かれる場合は条件分岐を入れること）
    '--------------------------------------------------
    apstrReferenceSQL = ""
    apstrReferenceSQL = apstrReferenceSQL & "SELECT *"
    apstrReferenceSQL = apstrReferenceSQL & "  FROM (" & cfGetSubQuery_TenpoShiyoShokuzai(apclsObject) & ") 店舗食材"
    apstrReferenceSQL = apstrReferenceSQL & " WHERE 企業CD = " & aplngKigyoCd
    apstrReferenceSQL = apstrReferenceSQL & "   AND 店舗CD = " & aplngTenpoCd
    If apintTestPatternID = 1 Then
        '全項目取得時は並び順をそろえる
        apstrReferenceSQL = apstrReferenceSQL & " ORDER BY 企業CD,店舗CD,企業食材CD,開始日,仕入先CD,食材ID,食材ID枝番,配送ﾊﾟﾀｰﾝCD"
    End If

End Sub

'************************************************************************
'*  関数名      : Sub asMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'************************************************************************
Sub asMain()
    'パターン別入力セット
    Call asSetInput()
    'テスト実施
    Call asExecTest()
    '結果HTML作成
    Call asCreateHTML()
End Sub

'************************************************************************
'*  関数名      : Sub asExecTest()
'*  機能概要    : テスト実施
'*  引数        : 無し
'*  備考        : 
'************************************************************************
Sub asExecTest()
    
    apstrResultMesage = ""
    
    If apstrTestPatternName = "該当テストパターン無し" Then
        apstrResultMesage = apstrResultMesage & "<p>"
        apstrResultMesage = apstrResultMesage & agstrLogName  & "<br>"
        apstrResultMesage = apstrResultMesage & "テストパターン：(" & apintTestPatternID & ")" & apstrTestPatternName & "<br>"
        apstrResultMesage = apstrResultMesage & "実行なし"
        apstrResultMesage = apstrResultMesage & "<p>"
        Exit Sub
    End If
    
    '処理実行
    'Call apclsObject.Execute()
    
    apstrResultMesage = apstrResultMesage & "<p>"
    apstrResultMesage = apstrResultMesage & agstrLogName  & "<br>"
    apstrResultMesage = apstrResultMesage & "テストパターン：(" & apintTestPatternID & ")" & apstrTestPatternName & "<br>"
    apstrResultMesage = apstrResultMesage & "実行時エラー："
    'Select Case apclsObject.DBResult.Code
    'Case SQL_SUCCESS
        'ＯＫ
        apstrResultMesage = apstrResultMesage & "無し<br>"
        apstrResultMesage = apstrResultMesage & "実行結果が正しいかどうかはデータベースを確認してください。"
        apstrResultMesage = apstrResultMesage & "</p>"
        apstrResultMesage = apstrResultMesage & "<p>"
        apstrResultMesage = apstrResultMesage & "確認用のＳＱＬ例：<br>"
        apstrResultMesage = apstrResultMesage & "<textarea>" & apstrReferenceSQL & "</textarea>"
        apstrResultMesage = apstrResultMesage & "</p>"
    'Case Else
    '    'SQL_NG
    '    apstrResultMesage = apstrResultMesage & "<span class='error'>有り</span><br>"
    '    apstrResultMesage = apstrResultMesage & "詳しいエラー内容はログ等を参照して下さい。"
    '    apstrResultMesage = apstrResultMesage & "</p>"
    '    apstrResultMesage = apstrResultMesage & "<p>"
    '    If apclsObject.DBResult.IsSystemRetryPossible() Then
    '        '現在アクセスが集中しているか、処理に時間がかかっている可能性があります。
    '        '大変申し訳ありませんが、 しばらく時間をあけてから再度実行してください。
    '        '※検索条件がある場合は項目を絞り込んでから再度実行してください。
    '        apstrResultMesage = apstrResultMesage & MSG_ERR001
    '    Else
    '        '内部的なエラーが発生しているため
    '        'データベースサーバーに接続できません。
    '        '大変申し訳ありませんが、しばらく時間をあけて頂くか
    '        'ヘルプデスク（0120-453-016）までご連絡ください。
    '        apstrResultMesage = apstrResultMesage & MSG_ERR057
    '    End If
    '    apstrResultMesage = apstrResultMesage & "</p>"
    'End Select
    
End Sub

'************************************************************************
'*  関数名      : Sub asCreateHTML()
'*  機能概要    : 結果HTML作成
'*  引数        : 無し
'*  備考        : 
'************************************************************************
Sub asCreateHTML()
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<!DOCTYPE html>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta http-equiv="Pragma" content="no-cache">
<meta http-equiv="Cache-Control" content="no-cache">
<meta http-equiv="Expires" content="0">
<title>テストasp</title>
<style>
textarea{width:600px;height:300px;}
span.error{color:red;}
</style>
</head>
<body>
    <h1>テスト結果</h1>
    <div>
        <% = apstrResultMesage %>
    </div>
<script>
(function () {
    var xList = document.querySelectorAll("textarea");
    for (var xIdx = 0; xIdx < xList.length; xIdx++) {
        xList[xIdx].onfocus = function(){this.select()};
    }
}());
</script>
</body>
</html>
<%
End Sub
%>
