<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->              <%'format関数ファイル(スクリプト作成)'%>
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->          <%'共通HTML定義ファイル'%>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"--> <%'VBScript標準関数ファイル（HTML用機能）'%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/kigyo/KigyoSelect.asp"-->       <%' 企業セレクトボックス%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox/kigyo/KigyoSelect_js.asp"-->    <%' 企業セレクトボックス%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect.asp"-->       <%' 店舗セレクトボックス%>

<!--#INCLUDE FILE="../tbf080/common_vbs.asp"-->
<!--#INCLUDE FILE="../tbf080/common_js.asp"-->
<!--#INCLUDE FILE="../tbf080/command.asp"-->
<!--#INCLUDE FILE="../tbf080/kensaku.asp"-->
<!--#INCLUDE FILE="../tbf080/kensaku_js.asp"-->
<!--#INCLUDE FILE="../tbf080/title.asp"-->
<!--#INCLUDE FILE="../tbf080/error.asp"-->
<%
'************************************************************************
'*  ファイル名  : common.asp
'*  機能概要    : 初期画面表示
'*  備考        : common.aspとしdefault.aspを別ファイルで作成（Rev 11.12.22）
'*  更新履歴    : Rev 11.5.9   新規作成 by 神田
'*              : Rev 11.12.22 新勤怠管理対応 by 高木
'*              : Rev 15.1.26  include修正＆コードチェック対応 by 吉村
'*              : Rev 15.8.31  №15_035 店舗ごとに部署作成・時間表記対応 by 福岡
'*				: Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************


	'メイン
	Call asMain

	'DB切断
	Call cfCloseDatabase
	
	Call asMainHtml

Sub asMain()

	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk() Then Exit Sub

	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	
	apstrID			= Cstr(Session("PROCID"))
	apstrUserId		= CStr(Session("LogonID"))
	aplngKigyoCd	= CStr(Session("wk_ComCD"))
	apintFcKbn		= CLng(Right(Session("PROCID"),1))
	apintTenpoKbn	= 9
	
	apintErrCd		= 0

	Call csCollectOperationLog("初期画面表示")

	'DB接続
	If Not cfConnectDatabase() Then
		apintErrCd = -99
		exit sub
	End If

	'検索条件の日付ﾃﾞｰﾀ取得
	If (afGetHiduke=False) Then
		apintErrCd = -99
		exit sub
	End if

	'店舗一覧をワークに登録
	If Not cfCheckSelectBoxMaster(apintFcKbn, aplngKigyoCd, apstrUserId, False) Then
		apstrMessage = MSG_ERR001
		apintErrCd = -99
		exit sub
	End If
	
	'企業リストの存在チェック
	If Not cfIsExsistKigyoList(apintFcKbn, aplngKigyoCd, apstrUserId, apintTenpoKbn, apstrKitenbi, False) Then
		'店舗リストが存在しません
		apstrMessage = Replace(MSG_INF006,"{0}","企業マスタ")
		apintErrCd = -99
		exit sub
	End If

	'ﾘｽﾄﾃﾞｰﾀの存在ﾁｪｯｸ
	If Not cfIsExsistTenpoList(apintFcKbn, aplngKigyoCd, apstrUserId, apintTenpoKbn, apstrKitenbi, False) Then
		'店舗リストが存在しません
		apstrMessage = Replace(MSG_INF006,"{0}","店舗マスタ")
		apintErrCd = -99
		exit sub
	End If
	
	Call asMain_Kensaku()	'--- 検索部のDB処理
	
end sub

Sub asMainHtml()
'************************************************************************
'*  関数名　　		: Sub asMainHtml() 
'*  機能概要　		: html作成
'*  戻り値　　		: 無し
'*  備考　　　		:
'*	更新履歴		: Rev 11.12.14 新規作成 by 高木
'*                  : Rev 15.8.31  №15_035 店舗ごとに部署作成・時間表記対応 by 福岡
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<script type="text/javascript" src="../../common/javascript/ecl.js"></script>
<%
'* 共通部分のJavaScript / css *
Call csIncludeCommonCssHtmlHeader()
Call csIncludeCommonJavascriptHtmlHeader_FixKeyCookie()
Call csIncludeKigyoSelectHeader()
'* 個別のJavaScript *
Call asCreateJavascript_common
Call asCreateJavascript_kensaku
%>
<!--<script type="text/javascript" src="../tbf080/common.js"></script>-->
<!-- 共通CSS -->
<link rel="StyleSheet" type="text/css" href="<% = TB_CSS %>">
<link rel="StyleSheet" type="text/css" href="../tbf080/tbf080.css">
<title>勤怠締</title>
</head>
<body>

<div class="divHeader">

	<div class="divCommand">
		<%Call asMakeHtml_Command()%>
	</div>

	<div class="divTitle" style="width:820px;">
		<%Call asMakeHtml_Title()%>
	</div>
	
</div>

<div class="divMain">
	
	<%
	if apintErrCd = 0 then
	%>
		<%'検索部%>
		<div id="divKensaku" style="width:820px; margin-bottom:10px;">
			<%Call asMakeHtml_Kensaku()%>
		</div>
		<%'明細部%>
		<div id="divMeisai" style="width:820px;">
		</div>
		<%
		'--- 隠し処理エリア（確認解除処理）
		%>
		<div id="divWorkErea">
		</div>

		<%'検索待機中画像
		Call csCommonAjaxWaitHtml()%>

	<%
	else
		'--- エラー
		Call asEditError(apintErrCd)
	end if
	%>
</div>

<%Call csCommonDivHtml()%>

</body>
</html>
<%
End Sub
%>
