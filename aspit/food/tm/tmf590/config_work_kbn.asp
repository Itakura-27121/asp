<%@ Language=VBScript %>
<% Option Explicit %>
<!-- config_work_kbn -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->		<% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_sub.asp"-->		<% 'VBScript標準関数ファイル（任意追加機能） %>
<!--#INCLUDE FILE="../../common/javascript.asp"-->				<% 'JavaScript標準関数ファイル %>
<!--#INCLUDE FILE="../../common/javacheck.asp"-->				<% 'javascript標準関数ファイル(スクリプト作成) %>
<!--#INCLUDE FILE="../../common/format.asp"-->					<% 'format関数ファイル(スクリプト作成) %>
<!--#INCLUDE FILE="../../common_t/vbs_html.asp"-->				<% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../common_t/vbs_sql.asp"-->				<% '共通SQL定義ファイル %>
<!--#INCLUDE FILE="0common_vbscript.asp"-->
<%
'************************************************************************
'*	ファイル名		: config_work_kbn.asp
'*	版数			: 001
'*	機能概要		: 勤怠基本マスタ：勤務区分設定画面処理
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　　　	: Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'*	　　　　　　	: Rev 15.8.10  Cookie値Includeの対応y by 藤本
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim apstrWorkKbnNm_7	'勤務区分名称：7
Dim apstrWorkKbnNm_8	'勤務区分名称：8
Dim apstrWorkKbnNm_9	'勤務区分名称：9
Dim apintShubetsu_7		'種別：7
Dim apintShubetsu_8		'種別：8
Dim apintShubetsu_9		'種別：9

	'メイン処理
	Call asMain

Sub asMain()
'************************************************************************
'*	関数名			: Sub asMain 
'*	版数			: 001
'*	機能概要		: メイン処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　　　	: Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xListCnt
Dim xListTbl()
Dim xIdx

	'セッションチェック
	If Not(cfValidateSessionConnection) Then
		Exit Sub
	End If
	
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	
	agstrTitle = P_CON_TITLE_CONFIG_WORK_KBN
	agstrUserId = CStr(Session("LogonID"))
	agstrKigyoCd = CStr(Session("wk_ComCD"))
	'ヘッダ表示制御
	agblnImgTimeZoneVisible = True
	agblnImgWorkKbnVisible = True
	apblnImgInputCtrlKbnVisible = true
	apblnImgTimeInputCtrlKbnVisible = true
	apblnImgWorkShiftTime = True
	
	'DB接続
	If Not(cfConnectDatabase) Then
		agstrMessage = MSG_ERR001
		'エラーログ
		Call csOutputLogTxt(err.number, "asMain(config_work_kbn.asp):" & err.Description, "Error", P_CON_LOG_NAME)
		Call asGotoErrorPage
		Response.End()
		Exit Sub
	End If
	
	'更新処理
	If Request("hidUpdate") = "true" Then

        Call csCollectOperationLog("勤務区分設定更新")

		If Not(afUpdateMeisai()) Then
			Call cfCloseDatabase
			Call asGotoErrorPage
			Response.End()
			Exit Sub
		End If
		
		'DB切断
		Call cfCloseDatabase
		
		'更新が終了しました
		Call asMake_Html_Message(MSG_INF003, "")
		Response.End()
		Exit Sub
	Else

        Call csCollectOperationLog("初期表示")

		'明細リスト作成
		If Not(afGetMeisaiList(xListTbl, xListCnt)) Then
			Call cfCloseDatabase
			Call asGotoErrorPage
			Response.End()
			Exit Sub
		End If
		apstrWorkKbnNm_7 = ""
		apstrWorkKbnNm_8 = ""
		apstrWorkKbnNm_9 = ""
		apintShubetsu_7 = 0
		apintShubetsu_8 = 0
		apintShubetsu_9 = 0
		If xListCnt > 0 Then
			For xIdx = LBound(xListTbl, 2) To UBound(xListTbl, 2)
				Select Case CLng(xListTbl(0, xIdx))
				Case 7
					apstrWorkKbnNm_7 = CStr(xListTbl(1, xIdx))
					apintShubetsu_7 = CLng(xListTbl(2, xIdx))
				Case 8
					apstrWorkKbnNm_8 = CStr(xListTbl(1, xIdx))
					apintShubetsu_8 = CLng(xListTbl(2, xIdx))
				Case 9
					apstrWorkKbnNm_9 = CStr(xListTbl(1, xIdx))
					apintShubetsu_9 = CLng(xListTbl(2, xIdx))
				End Select
			Next
		End If
		
		'DB切断
		Call cfCloseDatabase
		
		'ヘッダ表示制御
		agblnImgUpdateVisible = True
		
		'勤務区分設定画面表示
		Call asMake_Html
	End If
	
End Sub

Sub asMake_Html()
'************************************************************************
'*	関数名			: Sub asMake_Html
'*	版数			: 001
'*	機能概要		: HTML作成
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　　　	: Rev 15.8.10  Cookie値Includeの対応y by 藤本
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta name="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title><% = P_CON_TITLE %></title>
<%	Call csIncludeCommonCssHtmlHeader() %>
<link rel="StyleSheet" type="text/css" href="<% = TM_CSS %>">
<link rel="StyleSheet" type="text/css" href="<% = P_CON_CSS_TMF590 %>">
<%	Call csIncludeCommonJavascriptHtmlHeader_FixKeyCookie() %>
<script type="text/javascript" src="<% = P_CON_JS_TMF590_CONFIG_WORK_KBN %>"></script>
<script Language="JavaScript">
<!--
var xKigyoCd = <% = agstrKigyoCd %>;
	
	history.forward();
	
/**
 * 初期ロード処理
 */
$(document).ready(function(){
	// コマンドボタン表示制御
	$("#imgTimeZone").toggle(<% = cfBoolToJs(agblnImgTimeZoneVisible) %>);
	$("#imgWorkKbn").toggle(<% = cfBoolToJs(agblnImgWorkKbnVisible) %>);
	$("#imgInputCtrlKbn").toggle(<% = cfBoolToJs(apblnImgInputCtrlKbnVisible) %>);
	$("#imgTimeInputCtrlKbn").toggle(<% = cfBoolToJs(apblnImgTimeInputCtrlKbnVisible) %>);
	$("#imgWorkShiftTime").toggle(<% = cfBoolToJs(apblnImgWorkShiftTime) %>);
	$("#imgDelete").toggle(<% = cfBoolToJs(agblnImgDeleteVisible) %>);
	$("#imgUpdate").toggle(<% = cfBoolToJs(agblnImgUpdateVisible) %>);
});

//文字数をカウント(全角は2文字)
<%	Call csFuncChkLength %>

//SQL文チェック
<%	Call csFuncChkSQL %>
//-->
</script>
</head>
<body>
<div class="divHeader">
	<div class="divCommand">
		<%'コマンド用のASPファイルをインクルード%>
		<!--#INCLUDE FILE="command.asp"-->
	</div>
	<div class="divTitle">
		<%'コマンド用のASPファイルをインクルード%>
		<!--#INCLUDE FILE="title.asp"-->
	</div>
</div>  
<div class="divMain">
	<%'メイン用のASPファイルをインクルード%>
	<!--#INCLUDE FILE="config_work_kbn_main.asp"-->
</div>
<% 'ポップアップ時背景 %>
<%	Call csCommonDivHtml() %>
</body>
</html>
<%
End Sub

Function afUpdateMeisai()
'************************************************************************
'*	関数名			: Function afUpdateMeisai
'*	版数			: 001
'*	機能概要		: データの更新
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xWorkKbnNm
Dim xShubetsu
Dim xValue
Dim xIdx
Dim xRecCnt
Dim xResultCode
	
	afUpdateMeisai = False
	
	If agblnDummyMode Then
		'ダミー時は処理なし
		afUpdateMeisai = True
		Exit Function
	End If
	
	objConn.BeginTrans			'トランザクション
	
	'SQL文
	For xIdx = 7 To 9
		xWorkKbnNm = Request("txtWorkKbnNm_" & xIdx)
		xShubetsu = Request("rdoShubetsu_" & xIdx)
		If xWorkKbnNm = "" Then
			'削除
			xStr = "DELETE FROM M_勤怠基本勤務区分設定"
			xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd
			xStr = xStr & "   AND 区分 = " & xIdx
		Else
			xStr = "SELECT"
			xStr = xStr & "  区分"
			xStr = xStr & " FROM"
			xStr = xStr & "  M_勤怠基本勤務区分設定"
			xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd
			xStr = xStr & "   AND 区分 = " & xIdx
			Call asOutputDebugModeSqlLogTxt("afUpdateMeisai(config_work_kbn.asp)")

            xResultCode = cfSelectFirstData_CPT(xStr, Nothing, xValue, "afUpdateMeisai(config_work_kbn.asp)", P_CON_LOG_NAME, agblnDegugMode)
            Select Case xResultCode
            Case SQL_SUCCESS
				'更新
				xStr = "UPDATE M_勤怠基本勤務区分設定"
				xStr = xStr & " SET 名称='" & xWorkKbnNm & "'"
				xStr = xStr & ", 種別=" & xShubetsu
				xStr = xStr & ", ﾕｰｻﾞID='" & agstrUserId & "'"
				xStr = xStr & ", 更新日付='" & agstrCreateDate & "'"
				xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd
				xStr = xStr & "   AND 区分 = " & xIdx
            Case SQL_DATA_NONE
				'登録
				xStr = "INSERT INTO M_勤怠基本勤務区分設定"
				xStr = xStr & " (企業CD, 区分, 名称, 種別, ﾕｰｻﾞID, 更新日付)"
				xStr = xStr & " VALUES"
				xStr = xStr & " (" & agstrKigyoCd
				xStr = xStr & ", " & xIdx
				xStr = xStr & ", '" & xWorkKbnNm & "'"
				xStr = xStr & ", " & xShubetsu
				xStr = xStr & ", '" & agstrUserId & "'"
				xStr = xStr & ", '" & agstrCreateDate & "')"
            Case Else
                'SQL_NG
                If cfSystemRetryPossible(xResultCode) Then
	    	        agstrMessage = MSG_ERR001
                Else
	    	        agstrMessage = MSG_ERR057
                End If
		        Exit Function
            End Select
		End If
		Call asOutputDebugModeSqlLogTxt("afUpdateMeisai(config_work_kbn.asp)")
		
		'SQL実行
        xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afUpdateMeisai(config_work_kbn.asp)", P_CON_LOG_NAME, agblnDegugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
    		    agstrMessage = MSG_ERR001
            Else
    		    agstrMessage = MSG_ERR057
            End If
		    Exit Function
        End Select
		
		Call csInsLog(1, xStr, xRecCnt, ERR.NUMBER, ERR.DESCRIPTION, False)
	Next
	
	objConn.CommitTrans		'コミット
	
	afUpdateMeisai = True
	
End Function

Function afGetMeisaiList(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetMeisaiList
'*	版数			: 001
'*	機能概要		: 明細リスト取得処理
'*	引数			: ByRef rListTbl：科目リストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xResultCode
	
	afGetMeisaiList = False
	
	If agblnDummyMode Then
		'ダミーデータ
		rListCnt = 0
		Erase rListTbl
		afGetMeisaiList = True
		Exit Function
	End If
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & "  区分"
	xStr = xStr & " ,名称"
	xStr = xStr & " ,種別"
	xStr = xStr & " FROM"
	xStr = xStr & "  M_勤怠基本勤務区分設定"
	xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd
	xStr = xStr & " ORDER BY"
	xStr = xStr & "  区分"
	Call asOutputDebugModeSqlLogTxt("afUpdateMeisai(config_work_kbn.asp)")

    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, rListCnt, rListTbl, "afGetMeisaiList(config_work_kbn.asp)", P_CON_LOG_NAME, agblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		rListCnt = 0
		Erase rListTbl
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
    		agstrMessage = MSG_ERR001
        Else
    		agstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select
	
	afGetMeisaiList = True
	
End Function
%>
