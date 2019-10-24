<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 12.7.12 -->
<%
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="const.asp"-->
<!--#INCLUDE FILE="common.asp"-->
<!--#INCLUDE FILE="common_js.asp"-->
<!--#INCLUDE FILE="error.asp"-->
<!--#INCLUDE FILE="meisai.asp"-->
<!--#INCLUDE FILE="meisai_js.asp"-->
<!--#INCLUDE FILE="search_js.asp"-->
<%
'************************************************************************
'*  ファイル名　: default.asp
'*  機能概要　　: 初期画面表示
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.7.12 新規作成 by 神田
'************************************************************************

	SESSION("PROCID") = "TMFF10"

	'メイン
	Call asMain()

	'HTML表示
	Call asHtmlMain()


Sub asMain()


	'****************************************

	'	初期共通処理

	'****************************************
	'セッションの値設定
	Call cfSessionSet

	'セッションチェック
	If Not cfSessionChk() Then Exit Sub

	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))



	'****************************************

	'	各値の設定

	'****************************************
	'エラーCD初期化
	aplngErrorCd = 0
	'フェーズ設定
	apstrPhase = CStr(Request("hidPhase"))
	'企業CD
	aplngKigyoCode = CLng(Session("wk_ComCD"))

	'検索部値設定(引継項目)
	apstrSearchDispMaxCnt = CStr(Trim(Request("hidSearchDispMaxCnt")))'表示件数
	apstrSearchCdFrom     = CStr(Trim(Request("hidSearchCdFrom")))	'パターンCD(From)
	apstrSearchCdTo       = CStr(Trim(Request("hidSearchCdTo")))	'パターンCD(To)
	apstrSearchCdType     = CStr(Trim(Request("hidSearchCdType")))	'0:値指定/1:範囲指定
	apstrSearchPatternNm  = CStr(Trim(Request("hidSearchNm")))	'パターン名称
	apstrSearchNmType     = CStr(Trim(Request("hidSearchNmType")))	'0:曖昧/1:完全一致/2:前方一致/3:後方一致
	apstrSearchTime       = CStr(Trim(Request("hidSearchTime")))	'時間[hh:mm]
	'検索部値設定(初期値)
	If apstrSearchDispMaxCnt = "" Then
		apstrSearchDispMaxCnt = "15"'表示件数
	End If
	If apstrSearchCdType = "" Then
		apstrSearchCdType     = "0"	'0:値指定/1:範囲指定
	End If
	If apstrSearchNmType = "" Then
		apstrSearchNmType     = "0"	'0:曖昧/1:完全一致/2:前方一致/3:後方一致
	End If
	'明細部値設定(引継項目)
	apintPatternCode     = CStr(Trim(Request("hidPatternCode")))	'ﾊﾟﾀｰﾝCD
	apstrPatternName     = CStr(Trim(Request("hidPatternName")))	'ﾊﾟﾀｰﾝ名称
	apstrPatternTimeFrom = CStr(Trim(Request("hidPatternTimeFrom")))'ﾊﾟﾀｰﾝ時刻(From)[hh:mm]
	apstrPatternTimeTo   = CStr(Trim(Request("hidPatternTimeTo")))	'ﾊﾟﾀｰﾝ時刻(To)[hh:mm]



	'DB接続
	If Not cfConnectDatabase() Then
		'DB接続エラー
		aplngErrorCd = 99
		'エラーログ
		Call csOutputLogTxt(err.number, "asMain(default.asp):" & err.Description, "Error", SESSION("PROCID"))
		Exit Sub
	End If

	'****************************************

	'	データ取得や登録・更新・削除処理

	'****************************************
	Select Case apstrPhase
		Case P_CON_PHASE_SELECT
		'選択したパターン情報を取得する
			If Not afGetSelectPatternData() Then
				Call cfCloseDatabase()
				Exit Sub
			End If

		Case P_CON_PHASE_NEW
		'新規登録画面をセット
			apintPatternCode     = ""	'ﾊﾟﾀｰﾝCD
			apstrPatternName     = ""	'ﾊﾟﾀｰﾝ名称
			apstrPatternTimeFrom = ""	'ﾊﾟﾀｰﾝ時刻(From)[hh:mm]
			apstrPatternTimeTo   = ""	'ﾊﾟﾀｰﾝ時刻(To)[hh:mm]

		Case P_CON_PHASE_COPY
		'複写登録画面をセット

		Case P_CON_PHASE_INSERT
		'新規登録処理
			If Not afInsertData() Then
				Call cfCloseDatabase()
				Exit Sub
			End If
			aplngErrorCd = P_CON_ERR_DATA_INSERT

		Case P_CON_PHASE_UPDATE
		'更新処理
			If Not afUpdateData() Then
				Call cfCloseDatabase()
				Exit Sub
			End If
			aplngErrorCd = P_CON_ERR_DATA_UPDATE

		Case P_CON_PHASE_DELETE
		'削除処理
			If Not afDeleteData() Then
				Call cfCloseDatabase()
				Exit Sub
			End If
			aplngErrorCd = P_CON_ERR_DATA_DELETE

	End Select



	'DB接続解除
	Call cfCloseDatabase()

End Sub
%>

<%
Sub asHtmlMain()
'************************************************************************
'*  関数名　　: Sub asHtmlMain()
'*  機能概要　: メインHTML作成処理
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.7.12 新規作成 by 神田
'************************************************************************

	If apstrMeisaiMessage <> "" Then
		apstrPhase = P_CON_PHASE_NEW
	End If

	'ボタン表示非表示制御
	apblnBtnNew         = True
	apblnBtnSearchAgain = True
	apblnBtnCopy        = True
	apblnBtnDelete      = True
	apblnBtnUpdate      = True
	Select Case apstrPhase
		Case "", P_CON_PHASE_INSERT, P_CON_PHASE_UPDATE, P_CON_PHASE_DELETE
		'初期表示・登録・更新・削除処理
			apblnBtnCopy   = False
			apblnBtnDelete = False
			apblnBtnUpdate = False

		Case P_CON_PHASE_SELECT
		'シフトパターン選択
			If Cstr(SESSION("ComType")) <> CON_ASPIT Then
				'管理者以外は使用不可
				apblnBtnDelete = False
			End If

		Case P_CON_PHASE_NEW, P_CON_PHASE_COPY
		'新規登録画面表示,複写登録画面表示
			apblnBtnCopy   = False
			apblnBtnDelete = False
	End Select
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta name="GENERATOR" Content="Microsoft Visual Studio 6.0">
<%'* 共通部分のJavaScript / css *
Call csIncludeCommonCssHtmlHeader()
Call csIncludeCommonJavascriptHtmlHeader()%>
<script type="text/javascript" src="../../common/javascript/ecl.js"></script>
<%'* 個別のJavaScript *
Call asJavaScript_Common()
Call asJavaScript_Search()
Call asJavaScript_Meisai()%>
<%'クッキー操作関数
Call csGetCookie()
Call csSetCookie()%>
<!-- 共通CSS -->
<link rel="StyleSheet" type="text/css" href="<% = TM_CSS %>">
<link rel="StyleSheet" type="text/css" href="tmff10.css">
<title><% = P_CON_TITLE %></title>
</head>

<body>

<div class="divHeader">
	<div class="divCommand">
		<!--#INCLUDE FILE="command.asp"-->
	</div>
	<div class="divTitle">
		<!--#INCLUDE FILE="title.asp"-->
	</div>
</div>

<div class="divMain">
<%	Select Case apstrPhase
		Case P_CON_PHASE_SELECT, P_CON_PHASE_NEW, P_CON_PHASE_COPY

			'明細表示する
			Call asMakeHtml_SelectResult()

	End Select

	If aplngErrorCd <> 0 And apstrMeisaiMessage = "" Then
		'エラー画面
		Call asMakeHtml_Error()
	End If%>
</div>

<% '【POPUP】パターン検索部 %>
<div id="divSearchArea" class="PopupWrapper">
	<!--#INCLUDE FILE="search.asp"-->
</div>


<%'値引継のための項目%>
<form action="default.asp" method="post" name="frmMain" onsubmit="return false;">
	<input type="hidden" name="hidPhase" value="<%=CStr(Trim(Request("hidPhase")))%>">
	<%'検索条件保持用hidden %>
	<input type="hidden" name="hidSearchDispMaxCnt" value="<%=Request("hidSearchDispMaxCnt")%>"><%'表示件数%>
	<input type="hidden" name="hidSearchCdFrom"     value="<%=Request("hidSearchCdFrom")%>">	<%'パターンCD(From)%>
	<input type="hidden" name="hidSearchCdTo"       value="<%=Request("hidSearchCdTo")%>">		<%'パターンCD(To)%>
	<input type="hidden" name="hidSearchCdType"     value="<%=Request("hidSearchCdType")%>">	<%'0:値指定/1:範囲指定%>
	<input type="hidden" name="hidSearchNm"         value="<%=Request("hidSearchNm")%>">		<%'パターン名称%>
	<input type="hidden" name="hidSearchNmType"     value="<%=Request("hidSearchNmType")%>">	<%'0:曖昧/1:完全一致/2:前方一致/3:後方一致%>
	<input type="hidden" name="hidSearchTime"       value="<%=Request("hidSearchTime")%>">		<%'時間[hh:mm]%>
	<input type="hidden" name="hidSearchHoukou"     value="<%=Request("hidSearchHoukou")%>">	<%'検索方向%>
	<input type="hidden" name="hidSearchRecNm"      value="<%=Request("hidSearchRecNm")%>">		<%'レコードナンバー%>
	<input type="hidden" name="hidSearchDisplayFlg" value="<%=CStr(Trim(Request("hidSearchDisplayFlg")))%>"><%'検索画面レイヤー表示フラグ(0,'':表示/1:非表示)%>
	<input type="hidden" name="hidSearchExecuteFlg" value="<%=CStr(Trim(Request("hidSearchExecuteFlg")))%>"><%'検索実行フラグ(0,'':実行しない/1:実行する)%>
	<%'明細画面用hidden%>
	<input type="hidden" name="hidPatternCode"      value="<%=CStr(Trim(Request("hidPatternCode")))%>">		<%'パターンコード%>
	<input type="hidden" name="hidPatternName"      value="<%=CStr(Trim(Request("hidPatternName")))%>">		<%'パターン名称%>
	<input type="hidden" name="hidPatternTimeFrom"  value="<%=CStr(Trim(Request("hidPatternTimeFrom")))%>">	<%'パターン名称%>
	<input type="hidden" name="hidPatternTimeTo"    value="<%=CStr(Trim(Request("hidPatternTimeTo")))%>">	<%'パターン名称%>
	<%'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()%>
</form>

<%	'共通DIV
	Call csCommonDivHtml() %>

</body>
</html>
<%
End Sub
%>