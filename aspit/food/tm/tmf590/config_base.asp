<!-- config_base -->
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
<!--#INCLUDE FILE="../tmf590/search_tenpo/default.asp"-->
<!--#INCLUDE FILE="0common_vbscript.asp"-->
<%
'************************************************************************
'*	ファイル名		: config_base.asp
'*	版数			: 001
'*	機能概要		: 勤怠基本マスタ：基本設定画面処理
'*	備考			: default.aspから即INCLUDEされる
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　		: 2011/09/02 Rev 11.9.2   勤怠応援先人件費対応 by 橋本
'*	　　　　		: Rev 11.12.14 新勤怠管理対応 by 高木
'*					: Rev 12.9.21  新勤怠管理(4次) 項目追加(ｺﾒﾝﾄ入力方法、ﾒｰﾙﾊﾟｽﾜｰﾄﾞ)、仕様追加 by 高木
'*					: Rev 12.9.21  新勤怠管理(4次) 基本設定更新時に「Z_従業員情報更新管理」を更新 by 高木
'*	　　　　		: Rev 14.4.24  日付切替区分追加 by 樋野
'*	　　　　		: Rev 14.8.27  研修情報項目の追加 by 藤本
'*					: Rev 14.10.17 人件費累計開始日 by 藤本
'*	　　　　		: Rev 15.6.8   応援交通費対応 by 田中
'*	　　　　　　	: Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'*	　　　　　　	: Rev 15.8.10  Cookie値Includeの対応y by 藤本
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim apKintaiCnt			'勤怠基本マスタ件数(0 or 1)
Dim apKintaiTbl()		'勤怠基本マスタデータ
Dim apShiftCnt			'シフト基本マスタ件数(0 or 1)
Dim apShiftTbl()		'シフト基本マスタデータ
Dim apKigyoShuseiCnt	'企業修正マスタ件数(0 or 1)
Dim apKigyoShuseiTbl()	'企業修正マスタデータ
Dim aplngTravelCost		'交通費
Dim apblnShowFCConfig	'FC店舗設定表示フラグ
Dim apShiftCtrlCnt		'シフトコントロールマスタ件数(0 or 1)
Dim apShiftCtrlTbl()	'シフトコントロールマスタデータ

'マスタ情報
'-- M_勤怠基本
Dim apintShimebi	    '締日
Dim apintGetsudoFlg	    '月度ﾌﾗｸﾞ
Dim apintShimebiPa	    '締日PA
Dim apintGetsudoFlgPa	'月度ﾌﾗｸﾞPA
Dim apintJinkenhiTekiyo	'人件費適用区分
Dim apintJinkenhiMarume	'人件費まるめ区分
Dim apintKeisanHasuu	'金額計算端数
Dim apintGekkyuKeijo	'月給計上
Dim apintKotsuhiKeijo	'交通費計上
'-- M_企業修正
Dim apintFcTenpoKbn	    'FC店舗設定
'-- M_勤怠基本交通費
Dim apLngKotsuhi	    '交通費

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
'*	　　　　		: Rev 11.12.14 新勤怠管理対応 by 高木
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xRecordCount		'M_単価時間設定のレコード件数
Dim xTankaStartTime(3)	'M_単価時間設定の単価１～４開始時間
Dim xNightKbn(3)		'M_単価時間設定の深夜区分１～４
Dim xTenpoCdTravelCost	'M_勤怠基本交通費へ登録用の店舗コード一覧
Dim xTenpoCdCountTanka	'M_勤怠基本ｶｳﾝﾄ単価設定へ登録用の店舗コード一覧
Dim xIdx
	
	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not(cfValidateSessionConnection()) Then
		Exit Sub
	End If
	
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	
	agstrTitle = P_CON_TITLE
	agstrUserId = CStr(Session("LogonID"))
	agstrKigyoCd = CStr(Session("wk_ComCD"))
	agstrTenpoCd = CStr(Session("wk_BrcCD"))
	
	'DB接続
	If Not(cfConnectDatabase) Then
		agstrMessage = MSG_ERR001
		'エラーログ
		Call csOutputLogTxt(err.number, "asMain(config_base.asp):" & err.Description, "Error", P_CON_LOG_NAME)
		Call asGotoErrorPage
		Response.End()
		Exit Sub
	End If

	'ヘッダ表示制御
	If afCheckExistKintaiKihon Then
		agblnImgTimeZoneVisible = True
		agblnImgWorkKbnVisible = True
		apblnImgInputCtrlKbnVisible = true
		apblnImgTimeInputCtrlKbnVisible = true
		apblnImgWorkShiftTime = true
	End If
	
	If Request("hidUpdate") = "true" Then
        Call csCollectOperationLog("更新処理")

        '再計算対象ワーク登録処理
		If Not(afMakeWk_Saikeisan) Then
			Call cfCloseDatabase
			Call asGotoErrorPage
			Response.End()
			Exit Sub
		End If

		'更新処理
		
		objConn.BeginTrans
		
		' M_単価時間設定データの件数取得
		If Not(afGet_TankaJikanSetteiCount(xRecordCount)) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Call asGotoErrorPage
			Response.End()
			Exit Sub
		End If
		
		If xRecordCount > 0 Then
			' M_単価時間設定データの取得
			If Not(afGet_TankaTime(xTankaStartTime, xNightKbn)) Then
				objConn.RollbackTrans
				Call cfCloseDatabase
				Call asGotoErrorPage
				Response.End()
				Exit Sub
			End If
		Else
			' M_勤怠基本から単価時間設定データの取得
			If Not(afGet_TankaTime_Kintai(xTankaStartTime, xNightKbn)) Then
				objConn.RollbackTrans
				Call cfCloseDatabase
				Call asGotoErrorPage
				Response.End()
				Exit Sub
			End If
			' M_単価時間設定の登録
			If Not(afInsert_TankaTime(xTankaStartTime, xNightKbn)) Then
				objConn.RollbackTrans
				Call cfCloseDatabase
				Call asGotoErrorPage
				Response.End()
				Exit Sub
			End If
		End If
		
		' M_勤怠基本の登録or更新
		If Not(afUpdate_Kintai(xTankaStartTime, xNightKbn)) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Call asGotoErrorPage
			Response.End()
			Exit Sub
		End If
		' M_ｼﾌﾄ基本の登録or更新
		If Not(afUpdate_Shift(xTankaStartTime, xNightKbn)) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Call asGotoErrorPage
			Response.End()
			Exit Sub
		End If
		' M_企業修正の登録or更新
		If Not(afUpdate_KigyoShusei()) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Call asGotoErrorPage
			Response.End()
			Exit Sub
		End If
		' M_勤怠基本交通費の登録or更新
		If Not(afUpdate_TravelCost()) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Call asGotoErrorPage
			Response.End()
			Exit Sub
		End If
		' M_ｼﾌﾄｺﾝﾄﾛｰﾙの登録or更新
		If Not(afUpdate_ShiftCtrl()) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Call asGotoErrorPage
			Response.End()
			Exit Sub
		End If
		
		' Z_従業員情報更新管理の登録or更新
		If Not(afUpdate_ZyuGyoinInfoUpdateCtrl()) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Call asGotoErrorPage
			Response.End()
			Exit Sub
		End If

        '再計算対象を実テーブルに登録
        '----人件費
        If Not afInsert_KintaiSaikeisanJinkenhi Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Call asGotoErrorPage
			Response.End()
			Exit Sub
		End If
        '----交通費
        If Not afInsert_KintaiSaikeisanKotsuhi Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Call asGotoErrorPage
			Response.End()
			Exit Sub
		End If
		
		objConn.CommitTrans
		
		'DB切断
		Call cfCloseDatabase
		
		'ヘッダ表示制御
		agblnImgTimeZoneVisible = True
		agblnImgWorkKbnVisible = True
		apblnImgInputCtrlKbnVisible = true
		apblnImgTimeInputCtrlKbnVisible = true
		apblnImgWorkShiftTime = true
		
		'更新が終了しました
		Call asMake_Html_Message(MSG_INF003, "")
		Response.End()
		Exit Sub
	Else
        Call csCollectOperationLog("初期表示")

		'勤怠基本マスタデータ取得
		If Not(afGetKintaiData(apKintaiTbl, apKintaiCnt)) Then
			Call cfCloseDatabase
			Call asGotoErrorPage
			Response.End()
			Exit Sub
		End If
		'シフト基本マスタデータ取得
		If Not(afGetShiftData(apShiftTbl, apShiftCnt)) Then
			Call cfCloseDatabase
			Call asGotoErrorPage
			Response.End()
			Exit Sub
		End If
		'企業修正マスタデータ取得
		If Not(afGetKigyoShuseiData(apKigyoShuseiTbl, apKigyoShuseiCnt)) Then
			Call cfCloseDatabase
			Call asGotoErrorPage
			Response.End()
			Exit Sub
		End If
		'交通費取得
		If Not(afGetTravelCost(aplngTravelCost)) Then
			Call cfCloseDatabase
			Call asGotoErrorPage
			Response.End()
			Exit Sub
		End If
		'FC店舗設定表示フラグ取得
		If Not(afGetShowFCConfig(apblnShowFCConfig)) Then
			Call cfCloseDatabase
			Call asGotoErrorPage
			Response.End()
			Exit Sub
		End If
		'シフトコントロールマスタデータ取得
		If Not(afGetShiftCtrlData(apShiftCtrlTbl, apShiftCtrlCnt)) Then
			Call cfCloseDatabase
			Call asGotoErrorPage
			Response.End()
			Exit Sub
		End If
		
		'DB切断
		Call cfCloseDatabase
		
		'ヘッダ表示制御
		agblnImgUpdateVisible = True
		
		'基本設定画面表示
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
'*	　　　　		: 2014/04/24 Rev 14.4.24  日付切替区分追加 by 樋野
'*	　　　　　　	: Rev 15.8.10  Cookie値Includeの対応y by 藤本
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
<script type="text/javascript" src="<% = P_CON_JS_ECL %>"></script>
<script type="text/javascript" src="<% = P_CON_JS_TMF590_SEARCH_TENPO %>"></script>
<script type="text/javascript" src="<% = P_CON_JS_TMF590_CONFIG_BASE %>"></script>
<script type="text/javascript" language="JavaScript">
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
	asjLoadCookieData();
	asjOnclickKyukeiDakokuKbn();
	asjOnclickAnalyzeTime_Tani();
	asjOnchangeDayChange();
});

//数値チェック（桁指定あり）
<%	Call csFuncIsNumeric2 %>

//文字数をカウント(全角は2文字)
<%	Call csFuncChkLength %>

//SQL文チェック
<%	Call csFuncChkSQL %>

//全角文字から半角文字へ変換
<%	Call csFuncToHankaku %>

//コードチェック(数字のみ許可)
<%	Call csFuncIsCode %>

//数値大小比較チェック
<%	Call csFuncNumcompare %>
//-->
</script>
<%	'クッキー操作関数 %>
<%	Call csFixKeyCookie %>
</head>
<body>
<div id="divBody">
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
	<!--#INCLUDE FILE="config_base_main.asp"-->
</div>
<% 'ポップアップ時背景 %>
<%	Call csCommonDivHtml() %>
</div>
</body>
</html>
<%
End Sub

Function afCheckExistKintaiKihon()
'************************************************************************
'*	関数名			: Function afCheckExistKintaiKihon
'*	版数			: 001
'*	機能概要		: 勤怠基本マスタデータ存在チェック処理
'*	引数			: なし
'*	戻り値			: 勤怠基本マスタデータ存在有無
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xTemp
Dim xResultCode
	
	afCheckExistKintaiKihon = False
	
	If agblnDummyMode Then
		'ダミーデータ
		afCheckExistKintaiKihon = True
		Exit Function
	End If
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & "  企業CD"
	xStr = xStr & " FROM M_勤怠基本"
	xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd

    xResultCode = cfSelectFirstData_CPT(xStr, Nothing, xTemp, "afCheckExistKintaiKihon(config_base.asp)", P_CON_LOG_NAME, agblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
    		agstrMessage = MSG_ERR001
        Else
    		agstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select
	
	afCheckExistKintaiKihon = True
	
End Function

Function afGet_TankaJikanSetteiCount(ByRef rValue)
'************************************************************************
'*	関数名			: Function afGet_TankaJikanSetteiCount
'*	版数			: 001
'*	機能概要		: M_単価時間設定データの件数取得
'*	引数			: ByRef rValue：M_単価時間設定のレコード件数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xResultCode
	
	afGet_TankaJikanSetteiCount = False
	
	If agblnDummyMode Then
		'ダミー時は処理なし
		rValue = 0
		afGet_TankaJikanSetteiCount = True
		Exit Function
	End If
	
	'SQL文
	xStr = "SELECT COUNT([適用区分])"
	xStr = xStr & " FROM [M_単価時間設定]"
	xStr = xStr & " WHERE [企業CD] = " & agstrKigyoCd
	xStr = xStr & "   AND [業態CD] = 0"
	xStr = xStr & "   AND [店舗CD] = 0"
	xStr = xStr & "   AND [適用区分] = 0"
	Call asOutputDebugModeSqlLogTxt("afGet_TankaJikanSetteiCount(config_base.asp)")

    xResultCode = cfSelectFirstData_CPT(xStr, Nothing, rValue, "afGet_TankaJikanSetteiCount(config_base.asp)", P_CON_LOG_NAME, agblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		rValue = 0
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
    		agstrMessage = MSG_ERR001
        Else
		    agstrMessage = MSG_ERR057
        End If
	    Exit Function
    End Select
	
	afGet_TankaJikanSetteiCount = True
	
End Function

Function afGet_TankaTime(ByRef rTankaStartTime(), ByRef rNightKbn())
'************************************************************************
'*	関数名			: Function afGet_TankaTime
'*	版数			: 001
'*	機能概要		: M_単価時間設定データの取得
'*	引数			: ByRef rTankaStartTime：M_単価時間設定の単価１～４開始時間(OUT)
'*					: ByRef rNightKbn：M_単価時間設定の深夜区分１～４(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xListCnt
Dim xListTbl()
Dim xIdx
Dim xResultCode
	
	afGet_TankaTime = False
	
	If agblnDummyMode Then
		'ダミー時は処理なし
		afGet_TankaTime = True
		Exit Function
	End If
	
	'SQL文(M_単価時間設定からデータ取得)
	xStr = "SELECT"
	xStr = xStr & "  [単価1開始時間]"
	xStr = xStr & ", [単価2開始時間]"
	xStr = xStr & ", [単価3開始時間]"
	xStr = xStr & ", [単価4開始時間]"
	xStr = xStr & ", [深夜区分1]"
	xStr = xStr & ", [深夜区分2]"
	xStr = xStr & ", [深夜区分3]"
	xStr = xStr & ", [深夜区分4]"
	xStr = xStr & " FROM [M_単価時間設定]"
	xStr = xStr & " WHERE [企業CD] = " & agstrKigyoCd
	xStr = xStr & "   AND [業態CD] = 0"
	xStr = xStr & "   AND [店舗CD] = 0"
	xStr = xStr & "   AND [適用区分] = 0"
	Call asOutputDebugModeSqlLogTxt("afGet_TankaTime(config_base.asp)")

    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, xListCnt, xListTbl, "afGet_TankaTime(config_base.asp)", P_CON_LOG_NAME, agblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		For xIdx = 0 To 3
			rTankaStartTime(xIdx) = xListTbl(xIdx, 0)
			rNightKbn(xIdx)       = xListTbl(xIdx + 4, 0)
		Next
    Case SQL_DATA_NONE
		agstrMessage = MSG_ERR002
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
    		agstrMessage = MSG_ERR001
        Else
    		agstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select
	
	afGet_TankaTime = True
	
End Function

Function afGet_TankaTime_Kintai(ByRef rTankaStartTime(), ByRef rNightKbn())
'************************************************************************
'*	関数名			: Function afGet_TankaTime_Kintai
'*	版数			: 001
'*	機能概要		: M_勤怠基本から単価時間設定データの取得
'*	引数			: ByRef rTankaStartTime：M_単価時間設定の単価１～４開始時間(OUT)
'*					: ByRef rNightKbn：M_単価時間設定の深夜区分１～４(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xListCnt
Dim xListTbl()
Dim xIdx
Dim xResultCode
	
	afGet_TankaTime_Kintai = False
	
	If agblnDummyMode Then
		'ダミー時は処理なし
		afGet_TankaTime_Kintai = True
		Exit Function
	End If
	
	'SQL文(M_勤怠基本から単価時間設定データ取得)
	xStr = "SELECT"
	xStr = xStr & "  単価1開始時間"
	xStr = xStr & ", 単価2開始時間"
	xStr = xStr & ", 単価3開始時間"
	xStr = xStr & ", 単価4開始時間"
	xStr = xStr & ", 深夜区分1"
	xStr = xStr & ", 深夜区分2"
	xStr = xStr & ", 深夜区分3"
	xStr = xStr & ", 深夜区分4"
	xStr = xStr & " FROM M_勤怠基本"
	xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd
	Call asOutputDebugModeSqlLogTxt("afGet_TankaTime_Kintai(config_base.asp)")

    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, xListCnt, xListTbl, "afGet_TankaTime_Kintai(config_base.asp)", P_CON_LOG_NAME, agblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		For xIdx = 0 To 3
			rTankaStartTime(xIdx) = xListTbl(xIdx, 0)
			rNightKbn(xIdx)       = xListTbl(xIdx + 4, 0)
		Next
    Case SQL_DATA_NONE
		'規定値適用
		rTankaStartTime(0) = "05:00"
		rTankaStartTime(1) = "22:00"
		rTankaStartTime(2) = ""
		rTankaStartTime(3) = ""
		rNightKbn(0) = "0"
		rNightKbn(1) = "1"
		rNightKbn(2) = "0"
		rNightKbn(3) = "0"
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
	    	agstrMessage = MSG_ERR001
        Else
		    agstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select
	
	afGet_TankaTime_Kintai = True
	
End Function

Function afInsert_TankaTime(ByVal vTankaStartTime(), ByVal vNightKbn())
'************************************************************************
'*	関数名			: Function afInsert_TankaTime
'*	版数			: 001
'*	機能概要		: M_単価時間設定の登録
'*	引数			: ByVal vTankaStartTime：M_単価時間設定の単価１～４開始時間(IN)
'*					: ByVal vNightKbn：M_単価時間設定の深夜区分１～４(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xRecCnt
Dim xResultCode
	
	afInsert_TankaTime = False
	
	If agblnDummyMode Then
		'ダミー時は処理なし
		afInsert_TankaTime = True
		Exit Function
	End If
	
	'SQL文(M_単価時間設定の登録)
	xStr = "INSERT INTO M_単価時間設定"
	xStr = xStr & " (企業CD, 業態CD, 店舗CD, 適用区分"
	xStr = xStr & ", 単価1開始時間, 単価1UP設定, 単価1UP設定区分, 深夜区分1"
	xStr = xStr & ", 単価2開始時間, 単価2UP設定, 単価2UP設定区分, 深夜区分2"
	xStr = xStr & ", 単価3開始時間, 単価3UP設定, 単価3UP設定区分, 深夜区分3"
	xStr = xStr & ", 単価4開始時間, 単価4UP設定, 単価4UP設定区分, 深夜区分4"
	xStr = xStr & ", 残業UP設定, 残業UP設定区分, 特殊日付FROM, 特殊日付TO, 基本単価UP設定, 基本単価UP設定区分"
	xStr = xStr & ", ﾕｰｻﾞID, 更新日付)"
	xStr = xStr & " VALUES"
	xStr = xStr & " (" & agstrKigyoCd & ", 0, 0, 0"
	xStr = xStr & ", '" & vTankaStartTime(0) & "', 0, 1," & vNightKbn(0)
	xStr = xStr & ", '" & vTankaStartTime(1) & "', 0, 1," & vNightKbn(1)
	xStr = xStr & ", '" & vTankaStartTime(2) & "', 0, 1," & vNightKbn(2)
	xStr = xStr & ", '" & vTankaStartTime(3) & "', 0, 1," & vNightKbn(3)
	xStr = xStr & ", 0, 1, '', '', 0, 0"
	xStr = xStr & ", '" & agstrUserId  & "', '" & agstrCreateDate  & "')"
	Call asOutputDebugModeSqlLogTxt("afInsert_TankaTime(config_base.asp)")
	
	'M_単価時間設定更新
    xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afInsert_TankaTime(config_base.asp)", P_CON_LOG_NAME, agblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
    		agstrMessage = MSG_ERR001
		    Call csInsLog(1, xStr, 0, ERR.NUMBER, ERR.DESCRIPTION, False)
        Else
    		agstrMessage = MSG_ERR057
		    Call csInsLog(1, xStr, 0, ERR.NUMBER, ERR.DESCRIPTION, False)
        End If
        Exit Function
    End Select

	Call csInsLog(1, xStr, xRecCnt, ERR.NUMBER, ERR.DESCRIPTION, False)
	
	afInsert_TankaTime = True
	
End Function

Function afUpdate_Kintai(ByVal vTankaStartTime(), ByVal vNightKbn())
'************************************************************************
'*	関数名			: Function afUpdate_Kintai
'*	版数			: 001
'*	機能概要		: M_勤怠基本の登録or更新
'*	引数			: ByVal vTankaStartTime：M_単価時間設定の単価１～４開始時間(IN)
'*					: ByVal vNightKbn：M_単価時間設定の深夜区分１～４(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　		: 2011/09/02 Rev 11.9.2   勤怠応援先人件費対応 by 橋本
'*	　　　　		: 2014/04/24 Rev 14.4.24  日付切替区分追加 by 樋野
'*	　　　　		: 2014/07/15 Rev 14.7.15  勤怠データ（時間）の端数処理機能追加 by 安田
'*					: 2014/10/17 Rev 14.10.17 人件費累計開始日の追加 by 藤本
'*	　　　　		: 2014/06/08 Rev 15.6.8   応援交通費対応 by 田中
'*	　　　　		: 2015/08/10 Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xstrDayChangeTime
Dim xRecCnt
Dim xDayChangeKbn
Dim xResultCode
	
	afUpdate_Kintai = False
	
	If agblnDummyMode Then
		'ダミー時は処理なし
		afUpdate_Kintai = True
		Exit Function
	End If
	
	xstrDayChangeTime = Request("selDayChangeTime_Hour") & ":" & Request("selDayChangeTime_Minute")
	
	If xstrDayChangeTime = "00:00" Then
	    xDayChangeKbn = 0
	Else
	    xDayChangeKbn = Request("rdoDayChangeKbn")
	End If    
	
	'SQL文(有無チェック)
	xStr = "SELECT"
	xStr = xStr & "  企業CD"
	xStr = xStr & " FROM M_勤怠基本"
	xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd
    xResultCode = cfIsExistData_CPT(xStr, Nothing, "afUpdate_Kintai(config_base.asp)", P_CON_LOG_NAME, agblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		'更新
		xStr = "UPDATE [M_勤怠基本]"
		xStr = xStr & " SET"
		xStr = xStr & "  [締日] = " & Request("selKintaiShimebiShain")
		xStr = xStr & ", [月度ﾌﾗｸﾞ] = " & Request("rdoKintaiGatsudoFlgShain")
		xStr = xStr & ", [締日PA] = " & Request("selKintaiShimebiPA")
		xStr = xStr & ", [月度ﾌﾗｸﾞPA] = " & Request("rdoKintaiGatsudoFlgPA")
		xStr = xStr & ", [日付切替時刻] = '" & xstrDayChangeTime & "'"
		xStr = xStr & ", [単価1開始時間] = '" & vTankaStartTime(0)  & "'"
		xStr = xStr & ", [深夜区分1] = " & vNightKbn(0)
		xStr = xStr & ", [単価2開始時間] = '" & vTankaStartTime(1)  & "'"
		xStr = xStr & ", [深夜区分2] = " & vNightKbn(1)
		xStr = xStr & ", [単価3開始時間] = '" & vTankaStartTime(2)  & "'"
		xStr = xStr & ", [深夜区分3] = " & vNightKbn(2)
		xStr = xStr & ", [単価4開始時間] = '" & vTankaStartTime(3)  & "'"
		xStr = xStr & ", [深夜区分4] = " & vNightKbn(3)
		xStr = xStr & ", [金額計算端数] = " & Request("rdoJinkenhiHasuu")
		xStr = xStr & ", [出勤時間] = " & Request("selShukkinTime")
		xStr = xStr & ", [休憩時間] = " & Request("selKyukeiTime")
		xStr = xStr & ", [WEB修正区分] = " & Request("rdoModifyWebKbn")
		xStr = xStr & ", [EXE修正区分] = " & Request("rdoModifyExeKbn")
		xStr = xStr & ", [退勤時間設定区分] = " & Request("rdoTaikinTimeKbn")
		xStr = xStr & ", [人件費まるめ区分] = " & Request("rdoJinkenhiMarume")
		xStr = xStr & ", [人件費適用区分] = " & Request("rdoJinkenhiTekiyou")
		xStr = xStr & ", [ｼﾌﾄ反映ﾌﾗｸﾞ] = " & Request("rdoShiftHaneiFlg")
		xStr = xStr & ", [ｶｳﾝﾄ1名称] = '" & Request("txtCountNm1") & "'"
		xStr = xStr & ", [ｶｳﾝﾄ2名称] = '" & Request("txtCountNm2") & "'"
		xStr = xStr & ", [ｶｳﾝﾄ3名称] = '" & Request("txtCountNm3") & "'"
		xStr = xStr & ", [本部承認区分] = " & Request("rdoStaffRegistCheckFlg")
		xStr = xStr & ", [新旧勤怠管理区分] = 1"
		xStr = xStr & ", [休憩打刻区分] = " & Request("rdoKyukeiDakokuKbn")
		xStr = xStr & ", [休憩設定時間1] = " & cfNullToZero(Request("selKyukeiConfigTime1"))
		xStr = xStr & ", [休憩設定時間2] = " & cfNullToZero(Request("selKyukeiConfigTime2"))
		xStr = xStr & ", [休憩時間まるめ区分] = " & Request("rdoKyukeiMarume")
		xStr = xStr & ", [人件費表示時給者] = " & cfNullToZero(Request("chkJinkenhiJikyu"))
		xStr = xStr & ", [人件費表示日給者] = " & cfNullToZero(Request("chkJinkenhiNikkyu"))
		xStr = xStr & ", [人件費表示月給者] = " & cfNullToZero(Request("chkJinkenhiGekkyu"))
		xStr = xStr & ", [月給計上] = " & Request("rdoGekkyuKeijo")
		xStr = xStr & ", [交通費計上] = " & Request("rdoTravelCostKeijo")
		xStr = xStr & ", [日付切替区分] = " & xDayChangeKbn 
		xStr = xStr & ", [退勤時間] = " & Request("selTaikinTime")
		xStr = xStr & ", [研修完了時処理区分] = 0" '& cfStrNullToNULL(Request("rdoKensyuKanryoji"))
		xStr = xStr & ", [社員研修期間区分] = " & cfStrNullToNULL(Request("rdoKensyuKikan_Syain"))
		If(Request("rdoKensyuKikan_Syain")="0")Then
			xStr = xStr & ", [社員研修在籍期間月日区分] = " & cfStrNullToNULL(Request("GatuhiTanni_Syain"))
		Else
			xStr = xStr & ", [社員研修在籍期間月日区分] = 0 "
		End If
		xStr = xStr & ", [社員研修期間] = " &  cfStrNullToNULL(Request("KensyuKikan_Syain"))
		xStr = xStr & ", [パート研修期間区分] = " & cfStrNullToNULL(Request("rdoKensyuKikan_Part"))
		If(Request("rdoKensyuKikan_Part")="0")Then
			xStr = xStr & ", [パート研修在籍期間月日区分] = " & cfStrNullToNULL(Request("GatuhiTanni_Part"))
		Else
			xStr = xStr & ", [パート研修在籍期間月日区分] = 0 "
		End If
		xStr = xStr & ", [パート研修期間] = " &  cfStrNullToNULL(Request("KensyuKikan_Part"))
		xStr = xStr & ", [アルバイト研修期間区分] = " & cfStrNullToNULL(Request("rdoKensyuKikan_Arbeit"))
		If(Request("rdoKensyuKikan_Arbeit")="0")Then
			xStr = xStr & ", [アルバイト研修在籍期間月日区分] = " & cfStrNullToNULL(Request("GatuhiTanni_Arbeit"))
		Else
			xStr = xStr & ", [アルバイト研修在籍期間月日区分] = 0 "
		End If
		xStr = xStr & ", [アルバイト研修期間] = " &  cfStrNullToNULL(Request("KensyuKikan_Arbeit"))
		xStr = xStr & ", [人件費累計開始日] = " & cfStrNullToNULL(Request("selJinkenRuikeiKaisiGetuShain"))
		xStr = xStr & ", [人件費累計開始日PA] = " & cfStrNullToNULL(Request("selJinkenRuikeiKaisiGetuPA"))
		xStr = xStr & ", [交通費加算区分] = " & Request("rdoTravelCost")
		xStr = xStr & ", [交通費支払元] = " & Request("rdoTravelCostFutan")
		xStr = xStr & ", [部署管理単位] = " & Request("rdoBusyoKanriTaniFlg")
		xStr = xStr & ", [時間表示方法] = " & Request("rdoJikanHyoujiMethod")
		xStr = xStr & ", [ﾕｰｻﾞID] = '" & agstrUserId & "'"
		xStr = xStr & ", [更新日付] = '" & agstrCreateDate & "'"
		xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd
    Case SQL_DATA_NONE
		'登録
		xStr = "INSERT INTO [M_勤怠基本]"
		xStr = xStr & "([企業CD]"
		xStr = xStr & ",[締日]"
		xStr = xStr & ",[月度ﾌﾗｸﾞ]"
		xStr = xStr & ",[締日PA]"
		xStr = xStr & ",[月度ﾌﾗｸﾞPA]"
		xStr = xStr & ",[日付切替時刻]"
		xStr = xStr & ",[単価1開始時間]"
		xStr = xStr & ",[深夜区分1]"
		xStr = xStr & ",[単価2開始時間]"
		xStr = xStr & ",[深夜区分2]"
		xStr = xStr & ",[単価3開始時間]"
		xStr = xStr & ",[深夜区分3]"
		xStr = xStr & ",[単価4開始時間]"
		xStr = xStr & ",[深夜区分4]"
		xStr = xStr & ",[金額計算端数]"
		xStr = xStr & ",[深夜残業率]"
		xStr = xStr & ",[休出残業率]"
		xStr = xStr & ",[出勤時間]"
		xStr = xStr & ",[出勤まるめ]"
		xStr = xStr & ",[遅刻時間]"
		xStr = xStr & ",[遅刻まるめ]"
		xStr = xStr & ",[早退時間]"
		xStr = xStr & ",[早退まるめ]"
		xStr = xStr & ",[休憩時間]"
		xStr = xStr & ",[休憩まるめ]"
		xStr = xStr & ",[普通残業上限]"
		xStr = xStr & ",[深夜残業上限]"
		xStr = xStr & ",[休出残業上限]"
		xStr = xStr & ",[普通残業端数]"
		xStr = xStr & ",[普通残業まるめ]"
		xStr = xStr & ",[深夜残業端数]"
		xStr = xStr & ",[深夜残業まるめ]"
		xStr = xStr & ",[休出残業端数]"
		xStr = xStr & ",[休出残業まるめ]"
		xStr = xStr & ",[WEB修正区分]"
		xStr = xStr & ",[EXE修正区分]"
		xStr = xStr & ",[退勤時間設定区分]"
		xStr = xStr & ",[人件費まるめ区分]"
		xStr = xStr & ",[人件費適用区分]"
		xStr = xStr & ",[ｼﾌﾄ反映ﾌﾗｸﾞ]"
		xStr = xStr & ",[ｶｳﾝﾄ1名称]"
		xStr = xStr & ",[ｶｳﾝﾄ2名称]"
		xStr = xStr & ",[ｶｳﾝﾄ3名称]"
		xStr = xStr & ",[本部承認区分]"
		xStr = xStr & ",[新旧勤怠管理区分]"
		xStr = xStr & ",[休憩打刻区分]"
		xStr = xStr & ",[休憩設定時間1]"
		xStr = xStr & ",[休憩設定時間2]"
		'xStr = xStr & ",[静紋最大登録数]"
		xStr = xStr & ",[休憩時間まるめ区分]"
		xStr = xStr & ",[人件費表示時給者]"
		xStr = xStr & ",[人件費表示日給者]"
		xStr = xStr & ",[人件費表示月給者]"
		xStr = xStr & ",[月給計上]"
		xStr = xStr & ",[交通費計上]"
		xStr = xStr & ",[日付切替区分]"
		xStr = xStr & ",[退勤時間]"
		xStr = xStr & ",[研修完了時処理区分]"
		xStr = xStr & ",[社員研修期間区分]"
		xStr = xStr & ",[社員研修在籍期間月日区分]"
		xStr = xStr & ",[社員研修期間]"
		xStr = xStr & ",[パート研修期間区分]"
		xStr = xStr & ",[パート研修在籍期間月日区分]"
		xStr = xStr & ",[パート研修期間]"
		xStr = xStr & ",[アルバイト研修期間区分]"
		xStr = xStr & ",[アルバイト研修在籍期間月日区分]"
		xStr = xStr & ",[アルバイト研修期間]"
		xStr = xStr & ",[人件費累計開始日] "
		xStr = xStr & ",[人件費累計開始日PA] "
		xStr = xStr & ",[交通費加算区分] "
		xStr = xStr & ",[交通費支払元] "
		xStr = xStr & ",[部署管理単位] "
		xStr = xStr & ",[時間表示方法] "
		xStr = xStr & ",[ﾕｰｻﾞID]"
		xStr = xStr & ",[更新日付])"
		xStr = xStr & "VALUES"
		xStr = xStr & "(" & agstrKigyoCd						'<企業CD, numeric,>
		xStr = xStr & "," & Request("selKintaiShimebiShain")	'<締日, numeric,>
		xStr = xStr & "," & Request("rdoKintaiGatsudoFlgShain")	'<月度ﾌﾗｸﾞ, numeric,>
		xStr = xStr & "," & Request("selKintaiShimebiPA")		'<締日PA, numeric,>
		xStr = xStr & "," & Request("rdoKintaiGatsudoFlgPA")	'<月度ﾌﾗｸﾞPA, numeric,>
		xStr = xStr & ",'" & xstrDayChangeTime & "'"			'<日付切替時刻, varchar(5),>
		xStr = xStr & ",'" & vTankaStartTime(0) & "'"			'<単価1開始時間, varchar(5),>
		xStr = xStr & "," & vNightKbn(0)						'<深夜区分1, numeric,>
		xStr = xStr & ",'" & vTankaStartTime(1) & "'"			'<単価2開始時間, varchar(5),>
		xStr = xStr & "," & vNightKbn(1)						'<深夜区分2, numeric,>
		xStr = xStr & ",'" & vTankaStartTime(2) & "'"			'<単価3開始時間, varchar(5),>
		xStr = xStr & "," & vNightKbn(2)						'<深夜区分3, numeric,>
		xStr = xStr & ",'" & vTankaStartTime(3) & "'"			'<単価4開始時間, varchar(5),>
		xStr = xStr & "," & vNightKbn(3)						'<深夜区分4, numeric,>
		xStr = xStr & "," & Request("rdoJinkenhiHasuu")			'<金額計算端数, numeric,>
		xStr = xStr & ",0"										'<深夜残業率, money,>
		xStr = xStr & ",0"										'<休出残業率, money,>
		xStr = xStr & "," & Request("selShukkinTime")			'<出勤時間, numeric,>
		xStr = xStr & ",0"										'<出勤まるめ, numeric,>
		xStr = xStr & ",15"										'<遅刻時間, numeric,>
		xStr = xStr & ",0"										'<遅刻まるめ, numeric,>
		xStr = xStr & ",15"										'<早退時間, numeric,>
		xStr = xStr & ",0"										'<早退まるめ, numeric,>
		xStr = xStr & "," & Request("selKyukeiTime")			'<休憩時間, numeric,>
		xStr = xStr & ",0"										'<休憩まるめ, numeric,>
		xStr = xStr & ",0"										'<普通残業上限, money,>
		xStr = xStr & ",0"										'<深夜残業上限, money,>
		xStr = xStr & ",0"										'<休出残業上限, money,>
		xStr = xStr & ",0"										'<普通残業端数, numeric,>
		xStr = xStr & ",0"										'<普通残業まるめ, numeric,>
		xStr = xStr & ",0"										'<深夜残業端数, numeric,>
		xStr = xStr & ",0"										'<深夜残業まるめ, numeric,>
		xStr = xStr & ",0"										'<休出残業端数, numeric,>
		xStr = xStr & ",0"										'<休出残業まるめ, numeric,>
		xStr = xStr & "," & Request("rdoModifyWebKbn")			'<WEB修正区分, numeric,>
		xStr = xStr & "," & Request("rdoModifyExeKbn")			'<EXE修正区分, numeric,>
		xStr = xStr & "," & Request("rdoTaikinTimeKbn")			'<退勤時間設定区分, numeric,>
		xStr = xStr & "," & Request("rdoJinkenhiMarume")		'<人件費まるめ区分, numeric,>
		xStr = xStr & "," & Request("rdoJinkenhiTekiyou")		'<人件費適用区分, numeric,>
		xStr = xStr & "," & Request("rdoShiftHaneiFlg")			'<ｼﾌﾄ反映ﾌﾗｸﾞ, numeric,>
		xStr = xStr & ",'" & Request("txtCountNm1") & "'"		'<ｶｳﾝﾄ1名称, varchar(10),>
		xStr = xStr & ",'" & Request("txtCountNm2") & "'"		'<ｶｳﾝﾄ2名称, varchar(10),>
		xStr = xStr & ",'" & Request("txtCountNm3") & "'"		'<ｶｳﾝﾄ3名称, varchar(10),>
		xStr = xStr & "," & Request("rdoStaffRegistCheckFlg")	'<本部承認区分, numeric,>
		xStr = xStr & ",1"										'<新旧勤怠管理区分, numeric,>
		xStr = xStr & "," & Request("rdoKyukeiDakokuKbn")						'<休憩打刻区分, numeric,>
		xStr = xStr & "," & cfNullToZero(Request("selKyukeiConfigTime1"))		'<休憩設定時間1, numeric,>
		xStr = xStr & "," & cfNullToZero(Request("selKyukeiConfigTime2"))		'<休憩設定時間2, numeric,>
		'xStr = xStr & ",2"										'<静紋最大登録数, numeric,>
		xStr = xStr & "," & Request("rdoKyukeiMarume")			'<休憩時間まるめ区分, numeric,>
		xStr = xStr & "," & cfNullToZero(Request("chkJinkenhiJikyu"))	'<人件費表示時給者, numeric,>
		xStr = xStr & "," & cfNullToZero(Request("chkJinkenhiNikkyu"))	'<人件費表示日給者, numeric,>
		xStr = xStr & "," & cfNullToZero(Request("chkJinkenhiGekkyu"))	'<人件費表示月給者, numeric,>
		xStr = xStr & "," & Request("rdoGekkyuKeijo")			'<月給計上, numeric,>
		xStr = xStr & "," & Request("rdoTravelCostKeijo")		'<交通費計上, numeric,>
		xStr = xStr & "," & xDayChangeKbn           	        '<日付切替区分, numeric,>
		xStr = xStr & "," & Request("selTaikinTime")			'<退勤時間, numeric,>
		xStr = xStr & "," & cfStrNullToNULL(Request("rdoKensyuKanryoji"))			'<研修完了時処理区分, numeric,>
		xStr = xStr & "," & cfStrNullToNULL(Request("rdoKensyuKikan_Syain"))		'<社員研修期間区分, numeric,>
		If(Request("rdoKensyuKikan_Syain")="0")Then
			xStr = xStr & "," & cfStrNullToNULL(Request("GatuhiTanni_Syain"))			'<社員研修在籍期間月日区分, numeric,>
		Else
			xStr = xStr & ", 0 "
		End If
		xStr = xStr & "," & cfStrNullToNULL(Request("KensyuKikan_Syain"))			'<社員研修期間, numeric,>
		xStr = xStr & "," & cfStrNullToNULL(Request("rdoKensyuKikan_Part"))			'<パート研修期間区分, numeric,>
		
		If(Request("rdoKensyuKikan_Part")="0")Then
			xStr = xStr & "," & cfStrNullToNULL(Request("GatuhiTanni_Part"))			'<パート研修在籍期間月日区分, numeric,>
		Else
			xStr = xStr & ", 0 "
		End If
		xStr = xStr & "," & cfStrNullToNULL(Request("KensyuKikan_Part"))			'<パート研修期間, numeric,>
		xStr = xStr & "," & cfStrNullToNULL(Request("rdoKensyuKikan_Arbeit"))		'<アルバイト研修期間区分, numeric,>
		
		If(Request("rdoKensyuKikan_Arbeit")="0")Then
			xStr = xStr & "," & cfStrNullToNULL(Request("GatuhiTanni_Arbeit"))			'<アルバイト研修在籍期間月日区分, numeric,>
		Else
			xStr = xStr & ", 0 "
		End If
		xStr = xStr & "," & cfStrNullToNULL(Request("KensyuKikan_Arbeit"))			'<アルバイト研修期間, numeric,>
		xStr = xStr & "," & cfStrNullToNULL(Request("selJinkenRuikeiKaisiGetuShain"))	'<人件費累計開始日   numeric>
		xStr = xStr & "," & cfStrNullToNULL(Request("selJinkenRuikeiKaisiGetuPA"))		'<人件費累計開始日PA numeric>
		xStr = xStr & "," & Request("rdoTravelCost")		                            '<交通費加算区分, numeric,>
		xStr = xStr & "," & Request("rdoTravelCostFutan")		                        '<交通費支払元, numeric,>
		xStr = xStr & "," & Request("rdoBusyoKanriTaniFlg")		                        '<部署管理単位, numeric,>
		xStr = xStr & "," & Request("rdoJikanHyoujiMethod")		                        '<時間表示方法, numeric,>
		xStr = xStr & ",'" & agstrUserId & "'"					'<ﾕｰｻﾞID, varchar(8),>
		xStr = xStr & ",'" & agstrCreateDate & "')"				'<更新日付, varchar(19),>
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
    		agstrMessage = MSG_ERR001
        Else
    		agstrMessage = MSG_ERR057
        End If
        Exit Function
    End Select
	
	Call asOutputDebugModeSqlLogTxt("afUpdate_Kintai(config_base.asp)")

	'UPDATE実行
    xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afUpdate_Kintai(config_base.asp)", P_CON_LOG_NAME, agblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
	    	agstrMessage = MSG_ERR001
		    Call csInsLog(1, xStr, 0, ERR.NUMBER, ERR.DESCRIPTION, False)
        Else
	    	agstrMessage = MSG_ERR057
		    Call csInsLog(1, xStr, 0, ERR.NUMBER, ERR.DESCRIPTION, False)
        End If
	    Exit Function
    End Select
	
	Call csInsLog(1, xStr, xRecCnt, ERR.NUMBER, ERR.DESCRIPTION, False)
	
	afUpdate_Kintai = True
	
End Function

Function afUpdate_Shift(ByVal vTankaStartTime(), ByVal vNightKbn())
'************************************************************************
'*	関数名			: Function afUpdate_Shift
'*	版数			: 001
'*	機能概要		: M_ｼﾌﾄ基本の登録or更新
'*	引数			: ByVal vTankaStartTime：M_単価時間設定の単価１～４開始時間(IN)
'*					: ByVal vNightKbn：M_単価時間設定の深夜区分１～４(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　		: 2011/09/02 Rev 11.9.2   勤怠応援先人件費対応 by 橋本
'*	　　　　		: Rev 11.12.14 新勤怠管理対応（申請開始～週初曜日 追加） by 高木
'*					: Rev 12.9.21  新勤怠管理(4次) 項目追加(ｺﾒﾝﾄ入力方法、ﾒｰﾙﾊﾟｽﾜｰﾄﾞ)、仕様追加 by 高木
'*	　　　　　　	: Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xstrShiftBeginTime
Dim xstrShiftEndTime
Dim xstrShinseiKikanKbn
Dim xRecCnt
Dim xResultCode
	
	afUpdate_Shift = False
	
	If agblnDummyMode Then
		'ダミー時は処理なし
		afUpdate_Shift = True
		Exit Function
	End If
	
	xstrShiftBeginTime = Request("selShiftBeginTime_Hour") & ":" & cfNullToDefault(Request("selShiftBeginTime_Minute"), "00")
	xstrShiftEndTime = Request("selShiftEndTime_Hour") & ":" & cfNullToDefault(Request("selShiftEndTime_Minute"), "00")
	
	select case CLng(Request("selShinseiKaishiKbn"))
	case 1, 2
		xstrShinseiKikanKbn = Request("selShinseiKikanKbn_Week")
	case 3
		xstrShinseiKikanKbn = Request("selShinseiKikanKbn_Month")
	case else
		xstrShinseiKikanKbn = Request("selShinseiKikanKbn_No")
	end select		

	
	'SQL文(有無チェック)
	xStr = "SELECT"
	xStr = xStr & "  企業CD"
	xStr = xStr & " FROM M_ｼﾌﾄ基本"
	xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd
    xResultCode = cfIsExistData_CPT(xStr, Nothing, "afUpdate_Shift(config_base.asp)", P_CON_LOG_NAME, agblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		'更新
		xStr = "UPDATE [M_ｼﾌﾄ基本]"
		xStr = xStr & " SET"
		xStr = xStr & "  [出力時間区分] = " & Request("rdoOutputTime_Tani")
		xStr = xStr & ", [分析時間単位] = " & Request("rdoAnalyzeTime_Tani")
		xStr = xStr & ", [開始時間] = '" & xstrShiftBeginTime & "'"
		xStr = xStr & ", [終了時間] = '" & xstrShiftEndTime & "'"
		xStr = xStr & ", [単価1時間] = '" & vTankaStartTime(0) & "'"
		xStr = xStr & ", [単価2時間] = '" & vTankaStartTime(1) & "'"
		xStr = xStr & ", [単価3時間] = '" & vTankaStartTime(2) & "'"
		xStr = xStr & ", [単価4時間] = '" & vTankaStartTime(3) & "'"
		xStr = xStr & ", [必要人数区分] = " & Request("rdoNeedCountKbn")
		xStr = xStr & ", [申請開始区分] = " & Request("selShinseiKaishiKbn")
		xStr = xStr & ", [申請期間区分] = " & xstrShinseiKikanKbn
		xStr = xStr & ", [週初曜日] = " & Request("rdoWeekStartDay")
		xStr = xStr & ", [ｺﾒﾝﾄ入力方法] = " & Request("rdoCommentInputType")
		xStr = xStr & ", [ﾒｰﾙﾊﾟｽﾜｰﾄﾞ] = " & Request("rdoMailPassword")
		xStr = xStr & ", [ﾕｰｻﾞID] = '" & agstrUserId & "'"
		xStr = xStr & ", [更新日付] = '" & agstrCreateDate & "'"
		xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd
    Case SQL_DATA_NONE
		'登録
		xStr = "INSERT INTO [M_ｼﾌﾄ基本]"
		xStr = xStr & "([企業CD]"
		xStr = xStr & ",[出力時間区分]"
		xStr = xStr & ",[分析時間単位]"
		xStr = xStr & ",[開始時間]"
		xStr = xStr & ",[終了時間]"
		xStr = xStr & ",[単価1時間]"
		xStr = xStr & ",[単価2時間]"
		xStr = xStr & ",[単価3時間]"
		xStr = xStr & ",[単価4時間]"
		xStr = xStr & ",[必要人数区分]"
		xStr = xStr & ",[申請開始区分]"
		xStr = xStr & ",[申請期間区分]"
		xStr = xStr & ",[週初曜日]"
		xStr = xStr & ",[ｺﾒﾝﾄ入力方法]"
		xStr = xStr & ",[ﾒｰﾙﾊﾟｽﾜｰﾄﾞ]"
		xStr = xStr & ",[ﾕｰｻﾞID]"
		xStr = xStr & ",[更新日付])"
		xStr = xStr & "VALUES"
		xStr = xStr & "(" & agstrKigyoCd					'<企業CD, numeric,>
		xStr = xStr & "," & Request("rdoOutputTime_Tani")	'<出力時間区分, numeric,>
		xStr = xStr & "," & Request("rdoAnalyzeTime_Tani")	'<分析時間単位, numeric,>
		xStr = xStr & ",'" & xstrShiftBeginTime & "'"		'<開始時間, varchar(5),>
		xStr = xStr & ",'" & xstrShiftEndTime & "'"			'<終了時間, varchar(5),>
		xStr = xStr & ",'" & vTankaStartTime(0) & "'"		'<単価1時間, varchar(5),>
		xStr = xStr & ",'" & vTankaStartTime(1) & "'"		'<単価2時間, varchar(5),>
		xStr = xStr & ",'" & vTankaStartTime(2) & "'"		'<単価3時間, varchar(5),>
		xStr = xStr & ",'" & vTankaStartTime(3) & "'"		'<単価4時間, varchar(5),>
		xStr = xStr & "," & Request("rdoNeedCountKbn")		'<必要人数区分, numeric,>
		xStr = xStr & "," & Request("selShinseiKaishiKbn")	'<申請開始区分, numeric,>
		xStr = xStr & "," & xstrShinseiKikanKbn				'<申請期間区分, numeric,>
		xStr = xStr & "," & Request("rdoWeekStartDay")		'<週初曜日, numeric,>
		xStr = xStr & "," & Request("rdoCommentInputType")	'<ｺﾒﾝﾄ入力方法, numeric,>
		xStr = xStr & "," & Request("rdoMailPassword")		'<ﾒｰﾙﾊﾟｽﾜｰﾄﾞ, numeric,>
		xStr = xStr & ",'" & agstrUserId & "'"				'<ﾕｰｻﾞID, varchar(8),>
		xStr = xStr & ",'" & agstrCreateDate & "')"			'<更新日付, varchar(19),>
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
    		agstrMessage = MSG_ERR001
        Else
    		agstrMessage = MSG_ERR057
        End If
	    Exit Function
    End Select
	Call asOutputDebugModeSqlLogTxt("afUpdate_Shift(config_base.asp)")

	'UPDATE実行
    xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afUpdate_Shift(config_base.asp)", P_CON_LOG_NAME, agblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
	    	agstrMessage = MSG_ERR001
		    Call csInsLog(1, xStr, 0, ERR.NUMBER, ERR.DESCRIPTION, False)
        Else
	    	agstrMessage = MSG_ERR057
		    Call csInsLog(1, xStr, 0, ERR.NUMBER, ERR.DESCRIPTION, False)
        End If
	    Exit Function
    End Select
	
	Call csInsLog(1, xStr, xRecCnt, ERR.NUMBER, ERR.DESCRIPTION, False)
	
	afUpdate_Shift = True
	
End Function

Function afUpdate_KigyoShusei()
'************************************************************************
'*	関数名			: Function afUpdate_KigyoShusei
'*	版数			: 001
'*	機能概要		: M_企業修正の登録or更新
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　		: 2011/09/02 Rev 11.9.2   勤怠応援先人件費対応 by 橋本
'*	　　　　		: Rev 11.12.14 新勤怠管理対応（勤怠確認区分 追加） by 高木
'*	　　　　		: Rev 12.4.6   新勤怠管理(2次) 「合計シフト人数表示」項目追加 by 高木
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xRecCnt
Dim xResultCode
	
	afUpdate_KigyoShusei = False
	
	If agblnDummyMode Then
		'ダミー時は処理なし
		afUpdate_KigyoShusei = True
		Exit Function
	End If
	
	'SQL文(有無チェック)
	xStr = "SELECT"
	xStr = xStr & "  企業CD"
	xStr = xStr & " FROM M_企業修正"
	xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd
    xResultCode = cfIsExistData_CPT(xStr, Nothing, "afUpdate_KigyoShusei(config_base.asp)", P_CON_LOG_NAME, agblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		'更新
		xStr = "UPDATE [M_企業修正]"
		xStr = xStr & " SET"
		xStr = xStr & "  [勤怠修正区分] = " & Request("rdoKintaiShuseiKbn")
		xStr = xStr & ", [勤怠応援区分] = " & Request("rdoKintaiOuenKbn")
		xStr = xStr & ", [ＦＣ店舗設定] = " & cfNullToZero(Request("chkFCTenpoKbn"))
		xStr = xStr & ", [勤怠確認区分] = " & Request("rdoDataCheckFlg")
		xStr = xStr & ", [合計ｼﾌﾄ人数表示区分] = " & Request("rdoTotalShiftNinzuKbn")
		xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd
    Case SQL_DATA_NONE
		'登録
		xStr = "INSERT INTO [M_企業修正]"
		xStr = xStr & "([企業CD]"
		xStr = xStr & ",[勤怠修正区分]"
		xStr = xStr & ",[勤怠応援区分]"
		xStr = xStr & ",[ＦＣ店舗設定]"
		xStr = xStr & ",[勤怠確認区分]"
		xStr = xStr & ",[合計ｼﾌﾄ人数表示区分])"
		xStr = xStr & "VALUES"
		xStr = xStr & "(" & agstrKigyoCd								'<企業CD, numeric,>
		xStr = xStr & "," & Request("rdoKintaiShuseiKbn")				'<勤怠修正区分, numeric,>
		xStr = xStr & "," & Request("rdoKintaiOuenKbn")					'<勤怠応援区分, numeric,>
		xStr = xStr & "," & cfNullToZero(Request("chkFCTenpoKbn"))		'<ＦＣ店舗設定, numeric,>
		xStr = xStr & "," & Request("rdoDataCheckFlg")					'<勤怠修正区分, numeric,>
		xStr = xStr & "," & Request("rdoTotalShiftNinzuKbn") & ")"		'<合計ｼﾌﾄ人数表示区分, numeric,>
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
    		agstrMessage = MSG_ERR001
        Else
    		agstrMessage = MSG_ERR057
        End If
        Exit Function
    End Select
	
	Call asOutputDebugModeSqlLogTxt("afUpdate_KigyoShusei(config_base.asp)")

	'UPDATE実行
    xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afUpdate_KigyoShusei(config_base.asp)", P_CON_LOG_NAME, agblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
	    	agstrMessage = MSG_ERR001
		    Call csInsLog(1, xStr, 0, ERR.NUMBER, ERR.DESCRIPTION, False)
        Else
	    	agstrMessage = MSG_ERR057
		    Call csInsLog(1, xStr, 0, ERR.NUMBER, ERR.DESCRIPTION, False)
        End If
	    Exit Function
    End Select
	
	Call csInsLog(1, xStr, xRecCnt, ERR.NUMBER, ERR.DESCRIPTION, False)
	
	afUpdate_KigyoShusei = True
	
End Function

Function afUpdate_TravelCost()
'************************************************************************
'*	関数名			: Function afUpdate_TravelCost
'*	版数			: 001
'*	機能概要		: M_勤怠基本交通費の登録or更新
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　		: 2011/09/02 Rev 11.9.2   勤怠応援先人件費対応 by 橋本
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xValue
Dim xTenpoCd
Dim xTemp
Dim xRecCnt
Dim xResultCode
	
	afUpdate_TravelCost = False
	
	If agblnDummyMode Then
		'ダミー時は処理なし
		afUpdate_TravelCost = True
		Exit Function
	End If
	
	xValue = cfNullToZero(Request("txtTravelCost"))
	xTenpoCd = 0
	
	If CLng(xValue) = 0 Then
		'削除
		xStr = "DELETE FROM [M_勤怠基本交通費]"
		xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd
		xStr = xStr & "   AND 店舗CD = " & xTenpoCd
	Else
		xStr = "SELECT"
		xStr = xStr & "  企業CD"
		xStr = xStr & " FROM M_勤怠基本交通費"
		xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd
		xStr = xStr & "   AND 店舗CD = " & xTenpoCd
		Call asOutputDebugModeSqlLogTxt("afUpdate_TravelCost(config_base.asp)")

        xResultCode = cfSelectFirstData_CPT(xStr, Nothing, xTemp, "afUpdate_TravelCost(config_base.asp)", P_CON_LOG_NAME, agblnDegugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
			'更新
			xStr = "UPDATE [M_勤怠基本交通費]"
			xStr = xStr & " SET"
			xStr = xStr & "  [交通費] = " & xValue
			xStr = xStr & ", [ﾕｰｻﾞID] = '" & agstrUserId & "'"
			xStr = xStr & ", [更新日付] = '" & agstrCreateDate & "'"
			xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd
			xStr = xStr & "   AND 店舗CD = " & xTenpoCd
        Case SQL_DATA_NONE, SQL_DATA_DEL
			'登録
			xStr = "INSERT INTO [M_勤怠基本交通費]"
			xStr = xStr & "([企業CD]"
			xStr = xStr & ",[店舗CD]"
			xStr = xStr & ",[交通費]"
			xStr = xStr & ",[ﾕｰｻﾞID]"
			xStr = xStr & ",[更新日付])"
			xStr = xStr & "VALUES"
			xStr = xStr & "(" & agstrKigyoCd			'<企業CD, numeric,>
			xStr = xStr & "," & xTenpoCd				'<店舗CD, numeric,>
			xStr = xStr & "," & xValue					'<交通費, money,>
			xStr = xStr & ",'" & agstrUserId & "'"		'<ﾕｰｻﾞID, varchar(8),>
			xStr = xStr & ",'" & agstrCreateDate & "')"	'<更新日付, varchar(19),>
        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
			    agstrMessage = MSG_ERR001
			    Call csInsLog(1, xStr, 0, ERR.NUMBER, ERR.DESCRIPTION, False)
            Else
			    agstrMessage = MSG_ERR057
			    Call csInsLog(1, xStr, 0, ERR.NUMBER, ERR.DESCRIPTION, False)
            End If
			Exit Function
        End Select
		
	End If
	Call asOutputDebugModeSqlLogTxt("afUpdate_TravelCost(config_base.asp)")

    xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afUpdate_TravelCost(config_base.asp)", P_CON_LOG_NAME, agblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
    		agstrMessage = MSG_ERR001
		    Call csInsLog(1, xStr, 0, ERR.NUMBER, ERR.DESCRIPTION, False)
        Else
    		agstrMessage = MSG_ERR057
		    Call csInsLog(1, xStr, 0, ERR.NUMBER, ERR.DESCRIPTION, False)
        End If
		Exit Function
    End Select
	
	Call csInsLog(1, xStr, xRecCnt, ERR.NUMBER, ERR.DESCRIPTION, False)
	
	afUpdate_TravelCost = True
	
End Function

Function afUpdate_ShiftCtrl()
'************************************************************************
'*	関数名			: Function afUpdate_ShiftCtrl
'*	機能概要		: M_ｼﾌﾄｺﾝﾄﾛｰﾙの登録or更新
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.12.14 新規作成 by 高木
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xRecCnt
Dim xResultCode
	
	afUpdate_ShiftCtrl = False
	
	If agblnDummyMode Then
		'ダミー時は処理なし
		afUpdate_ShiftCtrl = True
		Exit Function
	End If
	
	'SQL文(有無チェック)
	xStr = "SELECT"
	xStr = xStr & "  企業CD"
	xStr = xStr & " FROM M_ｼﾌﾄｺﾝﾄﾛｰﾙ"
	xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd
	xStr = xStr & "   AND 店舗CD = 0"	'--- 当画面では企業設定のみのため

    xResultCode = cfIsExistData_CPT(xStr, Nothing, "afUpdate_ShiftCtrl(config_base.asp)", P_CON_LOG_NAME, agblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		'更新
		xStr = "UPDATE [M_ｼﾌﾄｺﾝﾄﾛｰﾙ]"
		xStr = xStr & " SET"
		xStr = xStr & "  [ｼﾌﾄ申請締] = " & Request("selShinseiKikan")
		xStr = xStr & ", [ｼﾌﾄ申請締区分] = " & Request("rdoShinseiKigenKbn")
		xStr = xStr & ", [ﾕｰｻﾞID] = '" & agstrUserId & "'"
		xStr = xStr & ", [更新日付] = '" & agstrCreateDate & "'"
		xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd
		xStr = xStr & "   AND 店舗CD = 0"	'--- 当画面では企業設定のみのため
    Case SQL_DATA_NONE
		'登録
		xStr = "INSERT INTO [M_ｼﾌﾄｺﾝﾄﾛｰﾙ]"
		xStr = xStr & "([企業CD]"
		xStr = xStr & ",[店舗CD]"
		xStr = xStr & ",[ｼﾌﾄ申請締]"
		xStr = xStr & ",[ｼﾌﾄ申請締区分]"
		xStr = xStr & ",[ﾕｰｻﾞID]"
		xStr = xStr & ",[更新日付])"
		xStr = xStr & "VALUES"
		xStr = xStr & "(" & agstrKigyoCd					'<企業CD, numeric,>
		xStr = xStr & ",0"									'<店舗CD, numeric,>
		xStr = xStr & "," & Request("selShinseiKikan")		'<ｼﾌﾄ申請締, numeric,>
		xStr = xStr & "," & Request("rdoShinseiKigenKbn")	'<ｼﾌﾄ申請締区分, numeric,>
		xStr = xStr & ",'" & agstrUserId & "'"				'<ﾕｰｻﾞID, varchar(8),>
		xStr = xStr & ",'" & agstrCreateDate & "')"			'<更新日付, varchar(19),>
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
    		agstrMessage = MSG_ERR001
        Else
    		agstrMessage = MSG_ERR057
        End If
	    Exit Function
    End Select
	Call asOutputDebugModeSqlLogTxt("afUpdate_ShiftCtrl(config_base.asp)")

    xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afUpdate_ShiftCtrl(config_base.asp)", P_CON_LOG_NAME, agblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
    		agstrMessage = MSG_ERR001
		    Call csInsLog(1, xStr, 0, ERR.NUMBER, ERR.DESCRIPTION, False)
        Else
    		agstrMessage = MSG_ERR057
		    Call csInsLog(1, xStr, 0, ERR.NUMBER, ERR.DESCRIPTION, False)
        End If
		Exit Function
    End Select
	
	Call csInsLog(1, xStr, xRecCnt, ERR.NUMBER, ERR.DESCRIPTION, False)
	
	afUpdate_ShiftCtrl = True
	
End Function

Function afUpdate_ZyuGyoinInfoUpdateCtrl()
'************************************************************************
'*	関数名			: Function afUpdate_ZyuGyoinInfoUpdateCtrl
'*	機能概要		: Z_従業員情報更新管理の登録or更新
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.9.21 新規作成 by 高木
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xListCnt
Dim xListTbl()
Dim xIdx
Dim xRecCnt
Dim xDatetime
Dim xResultCode
	
	afUpdate_ZyuGyoinInfoUpdateCtrl = False
	
	If agblnDummyMode Then
		'ダミー時は処理なし
		afUpdate_ZyuGyoinInfoUpdateCtrl = True
		Exit Function
	End If
	
	xDatetime = agstrCreateDate

	xStr = ""
	xStr = xStr & " SELECT"
	xStr = xStr & "		企業CD"
	xStr = xStr & "		,店舗CD"
	xStr = xStr & " FROM VM_店舗別勤怠設定"
	xStr = xStr & " WHERE 参照企業CD = " & agstrKigyoCd

    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, xListCnt, xListTbl, "afUpdate_ZyuGyoinInfoUpdateCtrl(config_base.asp)", P_CON_LOG_NAME, agblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
    		agstrMessage = MSG_ERR001
        Else
	    	agstrMessage = MSG_ERR057
        End If
		Exit Function	
    End Select

	for xIdx = 0 to Ubound(xListTbl, 2)
	
		xStr = "SELECT"
		xStr = xStr & "  企業CD"
		xStr = xStr & " FROM Z_従業員情報更新管理"
		xStr = xStr & " WHERE 企業CD = " & xListTbl(0, xIdx)
		xStr = xStr & "   AND 店舗CD = " & xListTbl(1, xIdx)

        xResultCode = cfIsExistData_CPT(xStr, Nothing, "afUpdate_ZyuGyoinInfoUpdateCtrl(config_base.asp)", P_CON_LOG_NAME, agblnDegugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
			'更新
			xStr = "UPDATE [Z_従業員情報更新管理]"
			xStr = xStr & " SET"
			xStr = xStr & " [ﾕｰｻﾞID] = '" & agstrUserId & "'"
			xStr = xStr & ", [更新日付] = '" & xDatetime & "'"
			xStr = xStr & " WHERE 企業CD = " & xListTbl(0, xIdx)
			xStr = xStr & "   AND 店舗CD = " & xListTbl(1, xIdx)
        Case SQL_DATA_NONE
			'登録
			xStr = "INSERT INTO [Z_従業員情報更新管理]"
			xStr = xStr & "([企業CD]"
			xStr = xStr & ",[店舗CD]"
			xStr = xStr & ",[ﾕｰｻﾞID]"
			xStr = xStr & ",[更新日付])"
			xStr = xStr & "VALUES"
			xStr = xStr & "(" & xListTbl(0, xIdx)				'<企業CD, numeric,>
			xStr = xStr & "," & xListTbl(1, xIdx)				'<店舗CD, numeric,>
			xStr = xStr & ",'" & agstrUserId & "'"				'<ﾕｰｻﾞID, varchar(8),>
			xStr = xStr & ",'" & xDatetime & "')"				'<更新日付, varchar(19),>
        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
    		    agstrMessage = MSG_ERR001
            Else
    		    agstrMessage = MSG_ERR057
            End If
 	        Exit Function
       End Select
		Call asOutputDebugModeSqlLogTxt("afUpdate_ZyuGyoinInfoUpdateCtrl(config_base.asp)")
	
		'UPDATE実行
        xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afUpdate_ZyuGyoinInfoUpdateCtrl(config_base.asp)", P_CON_LOG_NAME, agblnDegugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
    		    agstrMessage = MSG_ERR001
		        Call csInsLog(1, xStr, 0, ERR.NUMBER, ERR.DESCRIPTION, False)
            Else
    		    agstrMessage = MSG_ERR057
		        Call csInsLog(1, xStr, 0, ERR.NUMBER, ERR.DESCRIPTION, False)
            End If
		    Exit Function
        End Select
	
		Call csInsLog(1, xStr, xRecCnt, ERR.NUMBER, ERR.DESCRIPTION, False)
	next

	afUpdate_ZyuGyoinInfoUpdateCtrl = True
	
End Function

Function afGetKintaiData(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetKintaiData
'*	版数			: 001
'*	機能概要		: 勤怠基本マスタデータ取得処理
'*	引数			: ByRef rListTbl：勤怠基本マスタデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　		: 2011/09/02 Rev 11.9.2   勤怠応援先人件費対応 by 橋本
'*	　　　　		: Rev 12.7.2 人件費表示時給者・日給者・月給者初期値変更 by 西野
'*	　　　　		: 2014/07/15 Rev 14.7.15  勤怠データ（時間）の端数処理機能追加 by 安田
'*	　　　　		: 2015/06/08 Rev 15.6.8   応援交通費対応 by 田中
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xResultCode
	
	afGetKintaiData = False
	
	If agblnDummyMode Then
		'ダミーデータ
		Erase rListTbl
		rListCnt = 0
		afGetKintaiData = True
		Exit Function
	End If
	
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & "  締日"
	xStr = xStr & ", 月度ﾌﾗｸﾞ"
	xStr = xStr & ", 締日PA"
	xStr = xStr & ", 月度ﾌﾗｸﾞPA"
	xStr = xStr & ", 日付切替時刻"
	xStr = xStr & ", 本部承認区分"
	xStr = xStr & ", WEB修正区分"
	xStr = xStr & ", EXE修正区分"
	xStr = xStr & ", 出勤時間"
	xStr = xStr & ", 休憩時間"
	xStr = xStr & ", 休憩時間まるめ区分"
	xStr = xStr & ", 人件費まるめ区分"
	xStr = xStr & ", 金額計算端数"
	xStr = xStr & ", ISNULL(人件費表示時給者,1)"
	xStr = xStr & ", ISNULL(人件費表示日給者,1)"
	xStr = xStr & ", ISNULL(人件費表示月給者,1)"
	xStr = xStr & ", 月給計上"
	xStr = xStr & ", 交通費計上"
	xStr = xStr & ", 休憩打刻区分"
	xStr = xStr & ", 休憩設定時間1"
	xStr = xStr & ", 休憩設定時間2"
	xStr = xStr & ", 退勤時間設定区分"
	xStr = xStr & ", ｶｳﾝﾄ1名称"
	xStr = xStr & ", ｶｳﾝﾄ2名称"
	xStr = xStr & ", ｶｳﾝﾄ3名称"
	xStr = xStr & ", 人件費適用区分"
	xStr = xStr & ", ｼﾌﾄ反映ﾌﾗｸﾞ"
	xStr = xStr & ", 日付切替区分"
	xStr = xStr & ", 退勤時間"
	xStr = xStr & ", 研修完了時処理区分"
	xStr = xStr & ", 社員研修期間区分"
	xStr = xStr & ", 社員研修在籍期間月日区分"
	xStr = xStr & ", 社員研修期間"
	xStr = xStr & ", パート研修期間区分"
	xStr = xStr & ", パート研修在籍期間月日区分"
	xStr = xStr & ", パート研修期間"
	xStr = xStr & ", アルバイト研修期間区分"
	xStr = xStr & ", アルバイト研修在籍期間月日区分"
	xStr = xStr & ", アルバイト研修期間"
	xStr = xStr & ", 人件費累計開始日"
	xStr = xStr & ", 人件費累計開始日PA "
	xStr = xStr & ", 交通費加算区分 "
	xStr = xStr & ", 交通費支払元 "
	xStr = xStr & ", 部署管理単位 "
	xStr = xStr & ", 時間表示方法 "
	xStr = xStr & " FROM M_勤怠基本"
	xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd
	Call asOutputDebugModeSqlLogTxt("afGetKintaiData(config_base.asp)")

    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, rListCnt, rListTbl, "afGetKintaiData(config_base.asp)", P_CON_LOG_NAME, agblnDegugMode)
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
	
	afGetKintaiData = True
	
End Function

Function afGetShiftData(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetShiftData
'*	版数			: 001
'*	機能概要		: シフト基本マスタデータ取得処理
'*	引数			: ByRef rListTbl：シフト基本マスタデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　		: Rev 11.12.14 新勤怠管理対応（申請開始区分～週初曜日 追加） by 高木
'*					: Rev 12.9.21  新勤怠管理(4次) 項目追加(ｺﾒﾝﾄ入力方法、ﾒｰﾙﾊﾟｽﾜｰﾄﾞ)、仕様追加 by 高木
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xResultCode
	
	afGetShiftData = False
	
	If agblnDummyMode Then
		'ダミーデータ
		Erase rListTbl
		rListCnt = 0
		afGetShiftData = True
		Exit Function
	End If
	
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & "  出力時間区分"
	xStr = xStr & ", 分析時間単位"
	xStr = xStr & ", 開始時間"
	xStr = xStr & ", 終了時間"
	xStr = xStr & ", 必要人数区分"
	xStr = xStr & ", 申請開始区分"
	xStr = xStr & ", 申請期間区分"
	xStr = xStr & ", 週初曜日"
	xStr = xStr & ", ｺﾒﾝﾄ入力方法"
	xStr = xStr & ", ﾒｰﾙﾊﾟｽﾜｰﾄﾞ"
	xStr = xStr & " FROM M_ｼﾌﾄ基本"
	xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd
	Call asOutputDebugModeSqlLogTxt("afGetShiftData(config_base.asp)")

    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, rListCnt, rListTbl, "afGetShiftData(config_base.asp)", P_CON_LOG_NAME, agblnDegugMode)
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
	
	afGetShiftData = True
	
End Function

Function afGetKigyoShuseiData(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetKigyoShuseiData
'*	版数			: 001
'*	機能概要		: 企業修正マスタデータ取得処理
'*	引数			: ByRef rListTbl：企業修正マスタデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　		: Rev 11.12.14 新勤怠管理対応（勤怠確認区分 追加） by 高木
'*	　　　　		: Rev 12.4.6   新勤怠管理(2次) 「合計シフト人数表示」項目追加 by 高木
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xResultCode
	
	afGetKigyoShuseiData = False
	
	If agblnDummyMode Then
		'ダミーデータ
		Erase rListTbl
		rListCnt = 0
		afGetKigyoShuseiData = True
		Exit Function
	End If
	
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & "  勤怠修正区分"
	xStr = xStr & ", 勤怠応援区分"
	xStr = xStr & ", ＦＣ店舗設定"
	xStr = xStr & ", 勤怠確認区分"
	xStr = xStr & ", 合計ｼﾌﾄ人数表示区分"
	xStr = xStr & " FROM M_企業修正"
	xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd
	Call asOutputDebugModeSqlLogTxt("afGetKigyoShuseiData(config_base.asp)")

    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, rListCnt, rListTbl, "afGetKigyoShuseiData(config_base.asp)", P_CON_LOG_NAME, agblnDegugMode)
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
	
	afGetKigyoShuseiData = True
	
End Function

Function afGetTravelCost(ByRef rValue)
'************************************************************************
'*	関数名			: Function afGetTravelCost
'*	版数			: 001
'*	機能概要		: 勤怠基本交通費マスタデータ取得処理
'*	引数			: ByRef rValue：交通費データ(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xResultCode
	
	afGetTravelCost = False
	
	If agblnDummyMode Then
		'ダミーデータ
		rValue = 0
		afGetTravelCost = True
		Exit Function
	End If
	
	
	'SQL文
	xStr = "SELECT 交通費"
	xStr = xStr & " FROM M_勤怠基本交通費"
	xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd
	xStr = xStr & "   AND 店舗CD = 0"' & agstrTenpoCd 
	Call asOutputDebugModeSqlLogTxt("afGetTravelCost(config_base.asp)")

    xResultCode = cfSelectFirstData_CPT(xStr, Nothing, rValue, "afGetTravelCost(config_base.asp)", P_CON_LOG_NAME, agblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		rValue = 0
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
    		agstrMessage = MSG_ERR001
        Else
	    	agstrMessage = MSG_ERR057
        End If
		Exit Function	
    End Select
	
	afGetTravelCost = True
	
End Function

Function afGetShowFCConfig(ByRef rValue)
'************************************************************************
'*	関数名			: Function afGetShowFCConfig
'*	版数			: 001
'*	機能概要		: FC店舗設定表示フラグ取得処理
'*	引数			: ByRef rValue：FC店舗設定表示フラグ(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xTemp
Dim xResultCode
	
	afGetShowFCConfig = False
		
	If agblnDummyMode Then
		'ダミーデータ
		rValue = False
		afGetShowFCConfig = True
		Exit Function
	End If
	
	
	'SQL文
	xStr = "SELECT 店舗CD"
	xStr = xStr & " FROM M_店舗"
	xStr = xStr & " WHERE 企業CD <> " & agstrKigyoCd
	xStr = xStr & "   AND (FCｵｰﾅｰ企業CD = " & agstrKigyoCd & ")"
	Call asOutputDebugModeSqlLogTxt("afGetShowFCConfig(config_base.asp)")

    xResultCode = cfSelectFirstData_CPT(xStr, Nothing, xTemp, "afGetShowFCConfig(config_base.asp)", P_CON_LOG_NAME, agblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		rValue = True
    Case SQL_DATA_NONE
		rValue = False
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
    		agstrMessage = MSG_ERR001
        Else
	    	agstrMessage = MSG_ERR057
        End If
		Exit Function	
    End Select
	
	afGetShowFCConfig = True
	
End Function

Function afGetShiftCtrlData(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetShiftData
'*	機能概要		: シフトコントロールマスタデータ取得処理
'*	引数			: ByRef rListTbl：シフトコントロールマスタデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	　　　　		: Rev 11.12.14 新規作成 by 高木
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xResultCode
	
	afGetShiftCtrlData = False
	
	If agblnDummyMode Then
		'ダミーデータ
		Erase rListTbl
		rListCnt = 0
		afGetShiftCtrlData = True
		Exit Function
	End If
	
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & "  ｼﾌﾄ申請締"
	xStr = xStr & ", ｼﾌﾄ申請締区分"
	xStr = xStr & " FROM M_ｼﾌﾄｺﾝﾄﾛｰﾙ"
	xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd
	xStr = xStr & "   AND 店舗CD = 0"	'--- 当画面では企業設定のみのため
	Call asOutputDebugModeSqlLogTxt("afGetShiftCtrlData(config_base.asp)")

    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, rListCnt, rListTbl, "afGetShiftCtrlData(config_base.asp)", P_CON_LOG_NAME, agblnDegugMode)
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
	
	afGetShiftCtrlData = True
	
End Function

Function afMakeWk_Saikeisan()
'************************************************************************
'*	関数名			: Function afMakeWk_Saikeisan
'*	版数			: 001
'*	機能概要		: 再計算対象のワーク登録
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xShoribi        '処理日
Dim xKonGetsudo     '今月度
Dim xKonGetsudoPa   '今月度PA
Dim xGetsudo        '対象月度
Dim xGetsudoPa      '対象月度PA
Dim xGetsudoFrom    '月度開始日
Dim xGetsudoTo      '月度終了日
Dim xGetsudoFromPa  '月度開始日PA
Dim xGetsudoToPa    '月度終了日PA
Dim xIdx
Dim xCnt

	afMakeWk_Saikeisan = False

    '勤怠基本マスタの取得
    If Not afGet_KintaiM(xCnt) Then Exit Function

    If xCnt = 0 Then
        afMakeWk_Saikeisan = True
        Exit Function
    End If

    '変更有無のチェック
    If Not afIs_Change Then 
    	afMakeWk_Saikeisan = True
        Exit Function
    End If

    '処理日を設定
    xShoribi = Format(agstrCreateDate, "YYYY/MM/DD")

    '今月度の取得
	Call csGetGetudo(xShoribi, apintShimebi, apintGetsudoFlg, xKonGetsudo)
    '今月度PAの取得
	Call csGetGetudo(xShoribi, apintShimebiPa, apintGetsudoFlgPa, xKonGetsudoPa)

    '月度単位のループ
	For xIdx = 2 To 0 Step -1
        '対象月度の設定
        xGetsudo = Format(Dateadd("m", -xIdx, xKonGetsudo),"YYYY/MM")
        xGetsudoPa = Format(Dateadd("m", -xIdx, xKonGetsudoPa),"YYYY/MM")

        '対象月度開始日、終了日の取得
	    Call csGetGetudoDate(xGetsudo, apintShimebi, apintGetsudoFlg, xGetsudoFrom, xGetsudoTo)
	    Call csGetGetudoDate(xGetsudoPa, apintShimebiPa, apintGetsudoFlgPa, xGetsudoFromPa, xGetsudoToPa)

        '今月度の場合、月度終了日に処理日を設定
        If xIdx = 0 Then
            xGetsudoTo = xShoribi
            xGetsudoToPa = xShoribi
        End If

        '人件費再計算対象をワークテーブルに登録
        '----社員
        '社員の人件費関連に変更があった場合
        '→締日
        '→月度ﾌﾗｸﾞ
        '→FC店舗区分
        '→人件費適用
        '→人件費丸め
        '→金額計算端数
        '→月給計上
        If _
            apintShimebi        <> CLng(Request("selKintaiShimebiShain"))       Or _
            apintGetsudoFlg     <> CLng(Request("rdoKintaiGatsudoFlgShain"))    Or _
            apintFcTenpoKbn     <> CLng(cfNullToZero(Request("chkFCTenpoKbn"))) Or _
            apintJinkenhiTekiyo <> CLng(Request("rdoJinkenhiTekiyou"))          Or _
            apintJinkenhiMarume <> CLng(Request("rdoJinkenhiMarume"))           Or _
            apintKeisanHasuu    <> CLng(Request("rdoJinkenhiHasuu"))            Or _
            apintGekkyuKeijo    <> CLng(Request("rdoGekkyuKeijo")) _
        Then
            '----人件費
            If Not afInsert_KintaiSaikeisanJinkenhi_Work(xGetsudo, xGetsudoFrom, xGetsudoTo, True) Then Exit Function
        End If
        '---- PA
        'PAの人件費関連に変更があった場合
        '→締日PA
        '→月度ﾌﾗｸﾞPA
        '→FC店舗区分
        '→人件費適用
        '→人件費丸め
        '→金額計算端数
        '→月給計上
        If _
            apintShimebiPa       <> CLng(Request("selKintaiShimebiPA"))     Or _
            apintGetsudoFlgPa    <> CLng(Request("rdoKintaiGatsudoFlgPA"))  Or _
            apintFcTenpoKbn      <> CLng(cfNullToZero(Request("chkFCTenpoKbn")))  Or _
            apintJinkenhiTekiyo  <> CLng(Request("rdoJinkenhiTekiyou"))     Or _
            apintJinkenhiMarume  <> CLng(Request("rdoJinkenhiMarume"))      Or _
            apintKeisanHasuu     <> CLng(Request("rdoJinkenhiHasuu"))       Or _
            apintGekkyuKeijo     <> CLng(Request("rdoGekkyuKeijo")) _
        Then
            '----人件費
            If Not afInsert_KintaiSaikeisanJinkenhi_Work(xGetsudoPa, xGetsudoFromPa, xGetsudoToPa, False) Then Exit Function

        End If

       '交通費再計算対象をワークテーブルに登録
        '----社員
        '社員の交通費関連に変更があった場合
        '→締日
        '→月度ﾌﾗｸﾞ
        '→FC店舗区分
        '→交通費計上
        '→交通費
        If _
            apintShimebi        <> CLng(Request("selKintaiShimebiShain"))       Or _
            apintGetsudoFlg     <> CLng(Request("rdoKintaiGatsudoFlgShain"))    Or _
            apintFcTenpoKbn     <> CLng(cfNullToZero(Request("chkFCTenpoKbn"))) Or _
            apintKotsuhiKeijo   <> CLng(Request("rdoTravelCostKeijo"))          Or _
            apLngKotsuhi        <> CLng(cfNullToZero(Request("txtTravelCost"))) _
        Then
            '----交通費
            If Not afInsert_KintaiSaikeisanKotsuhi_Work(xGetsudo, xGetsudoFrom, xGetsudoTo, True) Then Exit Function
        End If

        '---- PA
        'PAの交通費関連に変更があった場合
        '→締日PA
        '→月度ﾌﾗｸﾞPA
        '→FC店舗区分
        '→交通費計上
        '→交通費
        If _
            apintShimebiPa      <> CLng(Request("selKintaiShimebiPA"))          Or _
            apintGetsudoFlgPa   <> CLng(Request("rdoKintaiGatsudoFlgPA"))       Or _
            apintFcTenpoKbn     <> CLng(cfNullToZero(Request("chkFCTenpoKbn"))) Or _
            apintKotsuhiKeijo   <> CLng(Request("rdoTravelCostKeijo"))          Or _
            apLngKotsuhi        <> CLng(cfNullToZero(Request("txtTravelCost"))) _
        Then
            '----交通費
            If Not afInsert_KintaiSaikeisanKotsuhi_Work(xGetsudoPa, xGetsudoFromPa, xGetsudoToPa, False) Then Exit Function
        End If
	Next

	afMakeWk_Saikeisan = True
	
End Function

Function afGet_KintaiM(ByRef rCnt)
'************************************************************************
'*	関数名			: Function afGet_KintaiM
'*	版数			: 001
'*	機能概要		: 勤怠基本マスタ情報の取得
'*	引数			: rCnt：データ件数
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xListCnt
Dim xListTbl()
Dim xIdx
Dim xResultCode
	
	afGet_KintaiM = False
	
	If agblnDummyMode Then
		'ダミー時は処理なし
		afGet_KintaiM = True
		Exit Function
	End If
	
	'SQL文(M_勤怠基本、M_企業修正、M_勤怠基本交通費からデータ取得)
	xStr = "SELECT"
	xStr = xStr & "  [M_勤怠基本].[締日]"
	xStr = xStr & ", [M_勤怠基本].[月度ﾌﾗｸﾞ]"
	xStr = xStr & ", [M_勤怠基本].[締日PA]"
	xStr = xStr & ", [M_勤怠基本].[月度ﾌﾗｸﾞPA]"
	xStr = xStr & ", [M_勤怠基本].[人件費適用区分]"
	xStr = xStr & ", [M_勤怠基本].[人件費まるめ区分]"
	xStr = xStr & ", [M_勤怠基本].[金額計算端数]"
	xStr = xStr & ", [M_勤怠基本].[月給計上]"
	xStr = xStr & ", [M_勤怠基本].[交通費計上]"
	xStr = xStr & ", ISNULL([M_企業修正].[FC店舗設定], 0)"
	xStr = xStr & ", ISNULL([M_勤怠基本交通費].[交通費], 0)"
	xStr = xStr & " FROM [M_勤怠基本] WITH(NOLOCK)"
	xStr = xStr & " LEFT JOIN [M_企業修正] WITH(NOLOCK)"
	xStr = xStr & " ON [M_勤怠基本].[企業CD] = [M_企業修正].[企業CD]"
	xStr = xStr & " LEFT JOIN [M_勤怠基本交通費] WITH(NOLOCK)"
	xStr = xStr & " ON [M_勤怠基本].[企業CD] = [M_勤怠基本交通費].[企業CD]"
	xStr = xStr & " AND [M_勤怠基本交通費].[店舗CD] = 0"
	xStr = xStr & " WHERE [M_勤怠基本].[企業CD] = " & agstrKigyoCd

	Call asOutputDebugModeSqlLogTxt("afGet_KintaiM(config_base.asp)")

    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, xListCnt, xListTbl, "afGet_KintaiM(config_base.asp)", P_CON_LOG_NAME, agblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        rCnt = xListCnt
        apintShimebi        = CLng(xListTbl(0, 0))
        apintGetsudoFlg     = CLng(xListTbl(1, 0))
        apintShimebiPa      = CLng(xListTbl(2, 0))
        apintGetsudoFlgPa   = CLng(xListTbl(3, 0))
        apintJinkenhiTekiyo = CLng(xListTbl(4, 0))
        apintJinkenhiMarume = CLng(xListTbl(5, 0))
        apintKeisanHasuu    = CLng(xListTbl(6, 0))
        apintGekkyuKeijo    = CLng(xListTbl(7, 0))
        apintKotsuhiKeijo   = CLng(xListTbl(8, 0))
        apintFcTenpoKbn     = CLng(xListTbl(9, 0))
        apLngKotsuhi        = CLng(xListTbl(10, 0))
    Case SQL_DATA_NONE
        rCnt = 0
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
    		agstrMessage = MSG_ERR001
        Else
    		agstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select
	
	afGet_KintaiM = True
	
End Function

Function afIs_Change()
'************************************************************************
'*	関数名			: Function afIs_Change
'*	版数			: 001
'*	機能概要		: 変更有無のチェック
'*	引数			: なし
'*	戻り値			: True:変更有時、False:変更無時
'*	備考			:
'*	更新履歴		: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
	
	If agblnDummyMode Then
		'ダミー時は処理なし
    	afIs_Change = False
		Exit Function
	End If

    If _
        apintShimebi         = CLng(Request("selKintaiShimebiShain"))       And _
        apintGetsudoFlg      = CLng(Request("rdoKintaiGatsudoFlgShain"))    And _
        apintShimebiPa       = CLng(Request("selKintaiShimebiPA"))          And _
        apintGetsudoFlgPa    = CLng(Request("rdoKintaiGatsudoFlgPA"))       And _
        apintJinkenhiTekiyo  = CLng(Request("rdoJinkenhiTekiyou"))          And _
        apintJinkenhiMarume  = CLng(Request("rdoJinkenhiMarume"))           And _
        apintKeisanHasuu     = CLng(Request("rdoJinkenhiHasuu"))            And _
        apintGekkyuKeijo     = CLng(Request("rdoGekkyuKeijo"))              And _
        apintKotsuhiKeijo    = CLng(Request("rdoTravelCostKeijo"))          And _
        apintFcTenpoKbn      = CLng(cfNullToZero(Request("chkFCTenpoKbn"))) And _
        apLngKotsuhi         = CLng(cfNullToZero(Request("txtTravelCost"))) _
    Then
        afIs_Change = False '変更無
    Else
        afIs_Change = True  '変更有
    End If
	
End Function

Function afInsert_KintaiSaikeisanJinkenhi_Work(ByVal vGetsudo, ByVal vGetsudoFrom, ByVal vGetsudoTo, ByVal vIsShain)
'************************************************************************
'*	関数名			: Function afInsert_KintaiSaikeisanJinkenhi_Work
'*	機能概要		: WM_再計算対象社員の登録(人件費)
'*	引数			: vGetsudo     ：月度
'*	    			: vGetsudoFrom ：月度開始日
'*	    			: vGetsudoTo   ：月度終了日
'*	    			: vIsShain     ：社員=True, 社員以外=False
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xStr
Dim xRecCnt
Dim xResultCode
Dim xFcChg
	
	afInsert_KintaiSaikeisanJinkenhi_Work = False
	
	If agblnDummyMode Then
		'ダミー時は処理なし
		afInsert_KintaiSaikeisanJinkenhi_Work = True
		Exit Function
	End If
	
    xStr = "INSERT INTO [WM_再計算対象社員] ("
	xStr = xStr & afGet_WkInsertColumnSql
	xStr = xStr & ")"
	xStr = xStr & " SELECT"
	xStr = xStr & afGet_WkSelectValueSql(vGetsudo, vGetsudoFrom, vGetsudoTo, P_CON_SAIKEISANKBN_JINKENHI)
	xStr = xStr & " FROM ("
    'FC店舗設定の変更があった場合
    If apintFcTenpoKbn      <> CLng(cfNullToZero(Request("chkFCTenpoKbn"))) Then
        xFcChg = True
    Else
        xFcChg = False
    End If
   	xStr = xStr & " " & afGet_ShinkyuShaniSelectSql(vGetsudoFrom, True, xFcChg, "", "") & ") TMP_社員"

    xStr = xStr & "  WHERE"
  	xStr = xStr & "  [TMP_社員].[参照企業CD] = " & agstrKigyoCd

	xStr = xStr & " AND "
    If vIsShain Then
	    xStr = xStr & "  [TMP_社員].[社員区分] = " & P_CON_SHAINKBN_SHAIN
    Else
	    xStr = xStr & "  [TMP_社員].[社員区分] <> " & P_CON_SHAINKBN_SHAIN
    End If

    'B_勤怠締集計Fに存在しない
	xStr = xStr & " AND"
	xStr = xStr & "  NOT EXISTS ("
	xStr = xStr & afGet_ShimeShukeiFSelectSql(vGetsudo)
	xStr = xStr & "  )"
    'B_勤怠再計算対象Fに存在しない
	xStr = xStr & " AND"
	xStr = xStr & "  NOT EXISTS ("
	xStr = xStr & afGet_SaikeisanTaishoSelectSql(vGetsudo, P_CON_SAIKEISANKBN_JINKENHI)
	xStr = xStr & "  )"
    
    'FC店舗設定のみ変更があった場合
    If _
        apintFcTenpoKbn      <> CLng(cfNullToZero(Request("chkFCTenpoKbn")))    And _
        apintShimebi         = CLng(Request("selKintaiShimebiShain"))           And _
        apintGetsudoFlg      = CLng(Request("rdoKintaiGatsudoFlgShain"))        And _
        apintShimebiPa       = CLng(Request("selKintaiShimebiPA"))              And _
        apintGetsudoFlgPa    = CLng(Request("rdoKintaiGatsudoFlgPA"))           And _
        apintJinkenhiTekiyo  = CLng(Request("rdoJinkenhiTekiyou"))              And _
        apintJinkenhiMarume  = CLng(Request("rdoJinkenhiMarume"))               And _
        apintKeisanHasuu     = CLng(Request("rdoJinkenhiHasuu"))                And _
        apintGekkyuKeijo     = CLng(Request("rdoGekkyuKeijo")) _
    Then
    	xStr = xStr & " AND"
	    xStr = xStr & "  [TMP_社員].[参照企業CD] <> [TMP_社員].[企業CD]  "
    End If

   '給与区分が月給に関わる項目のみ変更があった場合
    If _
        ( _
        apintShimebi        <> CLng(Request("selKintaiShimebiShain"))       Or _
        apintGetsudoFlg     <> CLng(Request("rdoKintaiGatsudoFlgShain"))    Or _
        apintShimebiPa      <> CLng(Request("selKintaiShimebiPA"))          Or _
        apintGetsudoFlgPa   <> CLng(Request("rdoKintaiGatsudoFlgPA"))       Or _
        apintGekkyuKeijo    <> CLng(Request("rdoGekkyuKeijo")) _
        ) And _
       apintJinkenhiTekiyo  = CLng(Request("rdoJinkenhiTekiyou"))           And _
       apintJinkenhiMarume  = CLng(Request("rdoJinkenhiMarume"))            And _
       apintKeisanHasuu     = CLng(Request("rdoJinkenhiHasuu"))             And _
       apintFcTenpoKbn      = CLng(cfNullToZero(Request("chkFCTenpoKbn"))) _
    Then
    	xStr = xStr & "    AND"
	    xStr = xStr & "      [TMP_社員].[給与区分] = " & P_CON_KYUYOKBN_GEKKYU
    End If

    xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afInsert_KintaiSaikeisanJinkenhi_Work(config_base.asp)", P_CON_LOG_NAME, agblnDegugMode)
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
	
	afInsert_KintaiSaikeisanJinkenhi_Work = True
	
End Function


Function afInsert_KintaiSaikeisanKotsuhi_Work(ByVal vGetsudo, ByVal vGetsudoFrom, ByVal vGetsudoTo, ByVal vIsShain)
'************************************************************************
'*	関数名			: Function afInsert_KintaiSaikeisanKotsuhi_Work
'*	機能概要		: WM_再計算対象社員の登録(交通費)
'*	引数			: vGetsudo     ：月度
'*	    			: vGetsudoFrom ：月度開始日
'*	    			: vGetsudoTo   ：月度終了日
'*	    			: vIsShain     ：社員=True, 社員以外=False
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xStr
Dim xStrWk
Dim xRecCnt
Dim xResultCode
Dim xFcChg
    	
	afInsert_KintaiSaikeisanKotsuhi_Work = False
	
	If agblnDummyMode Then
		'ダミー時は処理なし
		afInsert_KintaiSaikeisanKotsuhi_Work = True
		Exit Function
	End If
	
    xStr = "INSERT INTO [WM_再計算対象社員] ("
	xStr = xStr & afGet_WkInsertColumnSql
	xStr = xStr & ")"
	xStr = xStr & " SELECT"
	xStr = xStr & afGet_WkSelectValueSql(vGetsudo, vGetsudoFrom, vGetsudoTo, P_CON_SAIKEISANKBN_KOTSUHI)
	xStr = xStr & " FROM ("
    'FC店舗設定の変更があった場合
    If apintFcTenpoKbn      <> CLng(cfNullToZero(Request("chkFCTenpoKbn"))) Then
        xFcChg = True
    Else
        xFcChg = False
    End If
   	xStr = xStr & " " & afGet_ShinkyuShaniSelectSql(vGetsudoFrom, True, xFcChg, "", "") & ") TMP_社員"
    'M_勤怠基本交通費.交通費変更有
    If apLngKotsuhi <> CLng(cfNullToZero(Request("txtTravelCost"))) Then
    	xStr = xStr & " LEFT JOIN ("
    	xStr = xStr & "  SELECT [M_勤怠基本交通費].[企業CD]"
    	xStr = xStr & "       , [M_勤怠基本交通費].[交通費]"
    	xStr = xStr & "  FROM"
    	xStr = xStr & "    [M_勤怠基本交通費] WITH(NOLOCK)"
	    xStr = xStr & "    WHERE"
	    xStr = xStr & "      [M_勤怠基本交通費].[店舗CD]  = 0 "
    	xStr = xStr & " ) TMP_交通費企業"
    	xStr = xStr & " ON "
	    xStr = xStr & "  [TMP_社員].[参照企業CD] = [TMP_交通費企業].[企業CD]"
    	xStr = xStr & " LEFT JOIN ("
    	xStr = xStr & "  SELECT [M_勤怠基本交通費].[企業CD]"
    	xStr = xStr & "       , [M_勤怠基本交通費].[店舗CD]"
    	xStr = xStr & "       , [M_勤怠基本交通費].[交通費]"
    	xStr = xStr & "  FROM"
    	xStr = xStr & "    [M_勤怠基本交通費] WITH(NOLOCK)"
    	xStr = xStr & " ) TMP_交通費店舗"
    	xStr = xStr & " ON "
	    xStr = xStr & "  [TMP_社員].[企業CD] = [TMP_交通費店舗].[企業CD]"
	    xStr = xStr & " AND"
	    xStr = xStr & "  [TMP_社員].[現店舗CD] = [TMP_交通費店舗].[店舗CD]"
    End If
    xStr = xStr & "  WHERE"
    If vIsShain Then
	    xStr = xStr & "  [TMP_社員].[社員区分] = " & P_CON_SHAINKBN_SHAIN
    Else
	    xStr = xStr & "  [TMP_社員].[社員区分] <> " & P_CON_SHAINKBN_SHAIN
    End If
	xStr = xStr & " AND "
  	xStr = xStr & "  [TMP_社員].[参照企業CD] = " & agstrKigyoCd

    'B_勤怠締集計Fに存在しない
	xStr = xStr & " AND"
	xStr = xStr & "  NOT EXISTS ("
	xStr = xStr & afGet_ShimeShukeiFSelectSql(vGetsudo)
	xStr = xStr & "  )"
    'B_勤怠再計算対象Fに存在しない
	xStr = xStr & " AND"
	xStr = xStr & "  NOT EXISTS ("
	xStr = xStr & afGet_SaikeisanTaishoSelectSql(vGetsudo, P_CON_SAIKEISANKBN_KOTSUHI)
	xStr = xStr & "  )"

    'FC店舗設定のみ変更があった場合
    If apintFcTenpoKbn      <> CLng(cfNullToZero(Request("chkFCTenpoKbn"))) And _
       apintShimebi         = CLng(Request("selKintaiShimebiShain"))        And _
       apintGetsudoFlg      = CLng(Request("rdoKintaiGatsudoFlgShain"))     And _
       apintShimebiPa       = CLng(Request("selKintaiShimebiPA"))           And _
       apintGetsudoFlgPa    = CLng(Request("rdoKintaiGatsudoFlgPA"))        And _
       apintKotsuhiKeijo    = CLng(Request("rdoTravelCostKeijo"))           And _
       apLngKotsuhi         = CLng(cfNullToZero(Request("txtTravelCost"))) _
    Then
    	xStr = xStr & " AND"
	    xStr = xStr & "   [TMP_社員].[参照企業CD] <> [TMP_社員].[企業CD] "

    '交通費区分が月単位に関わる項目、もしくは交通費(上限)に変更があった場合
    Else
        xStrWk = ""
       '交通費区分が月単位に関わる項目の変更があった場合
        If apintShimebi        <> CLng(Request("selKintaiShimebiShain"))    Or _
           apintGetsudoFlg     <> CLng(Request("rdoKintaiGatsudoFlgShain")) Or _
           apintShimebiPa      <> CLng(Request("selKintaiShimebiPA"))       Or _
           apintGetsudoFlgPa   <> CLng(Request("rdoKintaiGatsudoFlgPA"))    Or _
           apintKotsuhiKeijo   <> CLng(Request("rdoTravelCostKeijo")) _
        Then
	        xStrWk = xStrWk & "      [TMP_社員].[交通費区分] = " & P_CON_KOTSUHIKBN_TSUKI
        End If
       '交通費(上限)の変更があった場合
        If apLngKotsuhi         <> CLng(cfNullToZero(Request("txtTravelCost"))) Then
            If xStrWk <> "" Then
                xStrWk = xStrWk & " OR "
            End If
	        xStrWk = xStrWk & "      [TMP_社員].[交通費区分] = " & P_CON_KOTSUHIKBN_HIARI
    	    xStrWk = xStrWk & "    AND"
	        xStrWk = xStrWk & "      [TMP_社員].[交通費上限] = 0"
    	    xStrWk = xStrWk & "    AND ("
	        xStrWk = xStrWk & "      [TMP_社員].[交通費] > 0"
    	    xStrWk = xStrWk & "      OR"
	        xStrWk = xStrWk & "      [TMP_社員].[新交通費] > 0"
    	    xStrWk = xStrWk & "    )"
    	    xStrWk = xStrWk & "    AND"
	        xStrWk = xStrWk & "      [TMP_交通費店舗].[交通費] IS NULL"
        End If
   	    If xStrWk <> "" Then
            xStr = xStr & " AND ("& xStrWk & ")"
        End If
    End If

    xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afInsert_KintaiSaikeisanKotsuhi_Work(config_base.asp)", P_CON_LOG_NAME, agblnDegugMode)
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
	
	afInsert_KintaiSaikeisanKotsuhi_Work = True
	
End Function

Function afInsert_KintaiSaikeisanJinkenhi()
'************************************************************************
'*	関数名			: Function afInsert_KintaiSaikeisanJinkenhi
'*	機能概要		: B_勤怠再計算対象の登録(人件費)
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xStr
Dim xRecCnt
Dim xResultCode
	
	afInsert_KintaiSaikeisanJinkenhi = False
	
	If agblnDummyMode Then
		'ダミー時は処理なし
		afInsert_KintaiSaikeisanJinkenhi = True
		Exit Function
	End If
	
    xStr = "INSERT INTO [B_勤怠再計算対象]"
	xStr = xStr & "([企業CD]"
	xStr = xStr & ",[社員CD]"
	xStr = xStr & ",[対象月度]"
	xStr = xStr & ",[入力元区分]"
	xStr = xStr & ",[再計算対象区分])"
	xStr = xStr & " SELECT"
	xStr = xStr & "  [WM_再計算対象社員].[企業CD]"
	xStr = xStr & ", [WM_再計算対象社員].[社員CD]"
	xStr = xStr & ", [WM_再計算対象社員].[対象月度]"
	xStr = xStr & ", [WM_再計算対象社員].[入力元区分]"
	xStr = xStr & ", [WM_再計算対象社員].[再計算対象区分]"
	xStr = xStr & " FROM"
	xStr = xStr & "  [WM_再計算対象社員] WITH(NOLOCK)"
	xStr = xStr & " WHERE"
	xStr = xStr & "  [WM_再計算対象社員].[SESSIONID] = '" & agstrSessionId & "'"
	xStr = xStr & " AND"
	xStr = xStr & "  [WM_再計算対象社員].[作成日時] = '" & agstrCreateDate & "'"
	xStr = xStr & " AND"
	xStr = xStr & "  [WM_再計算対象社員].[サーバー名] = '" & agstrServerName & "'"
	xStr = xStr & " AND"
	xStr = xStr & "  [WM_再計算対象社員].[入力元区分] = " & P_CON_INPUTKBN_KINTAI
	xStr = xStr & " AND"
	xStr = xStr & "  [WM_再計算対象社員].[再計算対象区分] = " & P_CON_SAIKEISANKBN_JINKENHI
	xStr = xStr & " AND"
	xStr = xStr & "  EXISTS ("
	xStr = xStr & "    SELECT *"
	xStr = xStr & "    FROM"
	xStr = xStr & "      [B_勤怠F] WITH(NOLOCK)"
	xStr = xStr & "    WHERE"
	xStr = xStr & "      [B_勤怠F].[企業CD]  =[WM_再計算対象社員].[企業CD] "
	xStr = xStr & "    AND"
	xStr = xStr & "      [B_勤怠F].[社員CD] = [WM_再計算対象社員].[社員CD] "
	xStr = xStr & "    AND"
	xStr = xStr & "      [B_勤怠F].[年月日] BETWEEN [WM_再計算対象社員].[対象月度開始日] AND [WM_再計算対象社員].[対象月度終了日]"
	xStr = xStr & "  )"
    '人件費適用区分のみ変更があった場合
    If apintJinkenhiTekiyo  <> CLng(Request("rdoJinkenhiTekiyou")) And _
       apintFcTenpoKbn      = CLng(cfNullToZero(Request("chkFCTenpoKbn"))) And _
       apintShimebi         = CLng(Request("selKintaiShimebiShain")) And _
       apintGetsudoFlg      = CLng(Request("rdoKintaiGatsudoFlgShain")) And _
       apintShimebiPa       = CLng(Request("selKintaiShimebiPA")) And _
       apintGetsudoFlgPa    = CLng(Request("rdoKintaiGatsudoFlgPA")) And _
       apintJinkenhiMarume  = CLng(Request("rdoJinkenhiMarume")) And _
       apintKeisanHasuu     = CLng(Request("rdoJinkenhiHasuu")) And _
       apintGekkyuKeijo     = CLng(Request("rdoGekkyuKeijo")) _
    Then
	    xStr = xStr & " AND"
	    xStr = xStr & "  EXISTS ("
	    xStr = xStr & "    SELECT *"
	    xStr = xStr & "    FROM"
	    xStr = xStr & "      [B_応援F] WITH(NOLOCK)"
	    xStr = xStr & "    WHERE"
	    xStr = xStr & "      [B_応援F].[企業CD]  =[WM_再計算対象社員].[企業CD] "
	    xStr = xStr & "    AND"
	    xStr = xStr & "      [B_応援F].[社員CD] = [WM_再計算対象社員].[社員CD] "
	    xStr = xStr & "    AND"
	    xStr = xStr & "      [B_応援F].[年月日] BETWEEN [WM_再計算対象社員].[対象月度開始日] AND [WM_再計算対象社員].[対象月度終了日]"
	    xStr = xStr & "  )"
    End If
    '給与費区分が日給に関わる項目の変更があった場合
    If (apintJinkenhiMarume  <> CLng(Request("rdoJinkenhiMarume"))          Or _
        apintKeisanHasuu     <> CLng(Request("rdoJinkenhiHasuu")))          And _
        apintJinkenhiTekiyo  = CLng(Request("rdoJinkenhiTekiyou"))          And _
        apintFcTenpoKbn      = CLng(cfNullToZero(Request("chkFCTenpoKbn"))) And _
        apintShimebi         = CLng(Request("selKintaiShimebiShain"))       And _
        apintGetsudoFlg      = CLng(Request("rdoKintaiGatsudoFlgShain"))    And _
        apintShimebiPa       = CLng(Request("selKintaiShimebiPA"))          And _
        apintGetsudoFlgPa    = CLng(Request("rdoKintaiGatsudoFlgPA"))       And _
        apintGekkyuKeijo     = CLng(Request("rdoGekkyuKeijo")) _
    Then
	    xStr = xStr & " AND ("
    	xStr = xStr & "    [WM_再計算対象社員].[給与区分] IN (" & P_CON_KYUYOKBN_GEKKYU & ", " & P_CON_KYUYOKBN_JIKYU & ")"
	    xStr = xStr & "   OR ("
    	xStr = xStr & "    [WM_再計算対象社員].[給与区分] = " & P_CON_KYUYOKBN_NIKKYU
	    xStr = xStr & "   AND"
	    xStr = xStr & "     EXISTS ("
	    xStr = xStr & "       SELECT *"
	    xStr = xStr & "       FROM"
	    xStr = xStr & "         [B_応援F] WITH(NOLOCK)"
	    xStr = xStr & "       WHERE"
	    xStr = xStr & "         [B_応援F].[企業CD]  =[WM_再計算対象社員].[企業CD] "
	    xStr = xStr & "       AND"
	    xStr = xStr & "         [B_応援F].[社員CD] = [WM_再計算対象社員].[社員CD] "
	    xStr = xStr & "       AND"
	    xStr = xStr & "         [B_応援F].[年月日] BETWEEN [WM_再計算対象社員].[対象月度開始日] AND [WM_再計算対象社員].[対象月度終了日]"
	    xStr = xStr & "     )"
	    xStr = xStr & "   )"
	    xStr = xStr & " )"
    End If

    xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afInsert_KintaiSaikeisanJinkenhi(config_base.asp)", P_CON_LOG_NAME, agblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        If xRecCnt > 0 Then
            agblnSaikeisanFlg = True
        End If
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
    		agstrMessage = MSG_ERR001
        Else
    		agstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select
	
	afInsert_KintaiSaikeisanJinkenhi = True
	
End Function

Function cfStrNullToNULL(vValue)
'************************************************************************
'*  関数名      : Function cfStrNullToNULL
'*  機能概要    : vValueがNullまたは""の場合に文字列"NULL"を返却する(SQL用)
'*  引数        : vValue:元の値
'*  戻り値      : 元の値、または"NULL"
'*  備考        :
'*  更新履歴    : Rev 14.8.27  新規作成 by 藤本
'************************************************************************
	cfStrNullToNULL = cfIIf(IsNull(vValue) Or vValue = "", "NULL", vValue)
End Function


%>
