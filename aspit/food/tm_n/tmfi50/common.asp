<!-- common.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/selectbox/include.asp"-->
<!--#INCLUDE FILE="../../common_t/layer/detailanalyze/include.asp"-->

<%'■個別includeﾌｧｲﾙの読み込み%>
<!--#INCLUDE FILE="include.asp"-->

<!--#INCLUDE FILE="kensaku.asp"-->
<!--#INCLUDE FILE="kensaku_js.asp"-->
<!--#INCLUDE FILE="meisai_execute.asp"-->
<!--#INCLUDE FILE="message.asp"-->
<!--#INCLUDE FILE="const.asp"-->
<%
'************************************************************************
'*  ファイル名　  : common.asp
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.11.7 新規作成 by 井上
'*  　　　　　　　: Rev 13.2.19 発注分類・中分類・適正在庫用項目を追加 by 神田
'************************************************************************


'************************************************************************
' 変数定義
'************************************************************************
Dim apstrSessionID	'SESSIONID
Dim aplngKigyoCd	'ﾛｸﾞｲﾝ企業ｺｰﾄﾞ
Dim aplngTenpoCd	'ﾛｸﾞｲﾝ店舗ｺｰﾄﾞ
Dim apstrLogonId	'ﾛｸﾞｲﾝﾕｰｻﾞID
Dim apintErrorCd	'ｴﾗｰｺｰﾄﾞ
Dim apstrPGID		'プログラムID

Dim apintFcKbn		'FC区分
Dim apstrKiten		'基点日
Dim apstrPhase		'ﾌｪｲｽﾞ
%>

<%
Sub asMainInit()
'************************************************************************
'*  関数名		: Sub asMainInit()
'*  機能概要	: 初期処理
'*  引数		: 
'*  備考		:
'*  更新履歴　　: Rev 12.11.7 新規作成 by 井上
'************************************************************************

	'変数の初期化
	apintErrorCd   = 0
	apstrSessionID = Session.SessionID
	aplngKigyoCd   = Trim(CStr(Session("wk_ComCD")))
	aplngTenpoCd   = Trim(CStr(Session("wk_BrcCD")))
	apstrPGID      = SESSION("PROCID")
	apintFcKbn     = CInt(Right(Trim(CStr(Session("PROCID"))),1))
	apstrLogonId   = Session("LOGONID")
	
	apstrPhase = CStr(Request("hidPhase"))		'--- ﾌｪｲｽﾞ
	If apstrPhase = "" Then
		apstrPhase = P_CON_PHASE_SEARCH
	End If
	
	'DB接続
	If Not cfConnectDatabase() Then
		apintErrorCd = SQL_NG
		Exit Sub
	End If
	
	'基点日を設定
	apstrKiten = left(cfSetDatetime(),10)
	
	'店舗一覧をワークに登録
	If Not cfCheckSelectBoxMaster(apintFcKbn, aplngKigyoCd, apstrLogonId, False) Then
		apintErrorCd = SQL_NG
		Exit sub
	End If
	
	'ﾘｽﾄﾃﾞｰﾀの存在ﾁｪｯｸ
	If Not cfIsExsistTenpoList(apintFcKbn, aplngKigyoCd, apstrLogonId, 9, apstrKiten, False) Then
		'店舗リストが存在しません
		apintErrorCd = 2
		Exit Sub
	End If
		
	'更新時、更新処理を実行
	If apstrPhase = P_CON_PHASE_UPDATE Then
		If Not afMain_Update() Then Exit Sub	'--- 更新処理
	End If
	
	'DB接続解除
	Call cfCloseDatabase()

End Sub
%>

<%
Sub asCreateHTML()
'************************************************************************
'*  関数名		: Sub asCreateHTML()
'*  機能概要	: HTML画面表示
'*  備考		:
'*  更新履歴　　: Rev 12.11.7 新規作成 by 井上
'*  　　　　　　: Rev 13.2.19 発注分類・中分類・適正在庫用項目を追加 by 神田
'************************************************************************
%>
<html>
<title><%= P_CON_TITLE %></title>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<%' マスタ系共通CSS %>
<link rel="StyleSheet" type="text/css" href="<% = TM_CSS %>">
<%' 独自CSS %>
<link rel="StyleSheet" type="text/css" href="tmfi50.css">
<script type="text/javascript" src="<% = P_CON_JS_ECL %>"></script>
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
<% '共通CSS、JavaScriptファイルInclude
	Call csIncludeCommonCssHtmlHeader()
	Call csIncludeCommonJavascriptHtmlHeader()
	'クッキー操作関数呼出
	Call csGetCookie
	Call csSetCookie
	'個別JavaScript関数呼出
	Call asCreateJavascriptForSearch()
	'*** 各種ｾﾚｸﾄﾎﾞｯｸｽ使用時必要ﾌﾟﾛｼｰｼﾞｬ ***
	Call csIncludeGyotaiSelectHeader()
	Call csIncludeTenpoSelectHeader()
	Call csIncludeTenpoSearchHeader()
	Call csIncludeHacchuBunruiSelectHeader()
	Call csIncludeShiiresakiSelectHeader()
	Call csIncludeShiiresakiSearchHeader()
	Call csIncludeDaiBunruiSelectHeader()
	Call csIncludeChuBunruiSelectHeader()
%>
</head>
  
<% If apintErrorCd = 0 Or apstrPhase = P_CON_PHASE_UPDATE Then %>
	<body onload="asjLoadCookie();asjSetImgUpdateDisplay(0);">
<% Else 
   '画面初期表示時のｴﾗｰ発生時、全ｺﾏﾝﾄﾞﾎﾞﾀﾝを非表示に設定する %>
	<body onload="asjSetItemHide()">
<% End  If %>
	<div id="idDivMain">
		<div class="divHeader">
			<div class="divCommand">
				<%'コマンド用のASPファイルをインクルード%>
				<!--#INCLUDE FILE="command.asp"-->
			</div>
			<div class="divTitle" style="width:<%=P_CON_FRAME_WIDTH%>;">
				<%'タイトル用のASPファイルをインクルード%>
				<!--#INCLUDE FILE="title.asp"-->
			</div>
		</div>    
		<div class="divMain">
<%		If apintErrorCd = 0 Or apstrPhase = P_CON_PHASE_UPDATE Then
			Select Case apstrPhase
			Case P_CON_PHASE_SEARCH		'--- 検索実行
				'検索部作成
				Call asMakeSearchHTML()
			Case P_CON_PHASE_UPDATE		'--- 更新
				'検索部作成
				Call asMakeSearchHTML()
			End Select
		Else
			'ｴﾗｰﾒｯｾｰｼﾞ表示
			Call asEditMessage(apintErrorCd)
		End If

			'--- 明細部%>
			<div id="divMeisai" style="width:100%;">
<%		If apintErrorCd = 0 Then
			If apstrPhase = P_CON_PHASE_UPDATE Then		'--- 更新
				'ﾒｯｾｰｼﾞ表示
				Call asEditMessage(1)
			End If
		Else
			If apstrPhase = P_CON_PHASE_UPDATE Then		'--- 更新
				'ｴﾗｰﾒｯｾｰｼﾞ表示
				Call asEditMessage(apintErrorCd)
			End If
		End If 
%>			</div>
			<%'--- ワークテーブル更新画面%>
			<div id="divWorkUpdate" style="width:100%;"></div>
			<%'--- 複写画面%>
			<div id="divCopy" class="PopupWrapper divCopyArea"></div>
<%			'検索待機中画像
			Call csCommonAjaxWaitHtml()%>
		</div>
	
<%		'ポップアップ時背景 & カレンダー
		Call csCommonDivHtmlSecond()

		'【POPUP】検索画面
		'--- 店舗%>
		<input type="hidden" id="idSearch_Tenpo_LayerTop"  name="Search_Tenpo_LayerTop"  value="50">
		<input type="hidden" id="idSearch_Tenpo_LayerLeft" name="Search_Tenpo_LayerLeft" value="50">
<%		Call csCreateTenpoSearchHtml()
		'--- 仕入先%>
		<input type="hidden" id="idSearch_Shiiresaki_LayerTop"  name="Search_Shiiresaki_LayerTop"  value="50">
		<input type="hidden" id="idSearch_Shiiresaki_LayerLeft" name="Search_Shiiresaki_LayerLeft" value="50">
<%		Call csCreateShiiresakiSearchHtml()
		'--- 店舗(複写登録、複写元)%>
		<input type="hidden" id="idSearch_TenpoCopyMotoSecond_LayerTop"  name="Search_TenpoCopyMotoSecond_LayerTop"  value="50">
		<input type="hidden" id="idSearch_TenpoCopyMotoSecond_LayerLeft" name="Search_TenpoCopyMotoSecond_LayerLeft" value="50">
<%		Call csCreateTenpoCopyMotoSecondSearchHtml()
		'--- 店舗(複写登録、複写先)%>
		<input type="hidden" id="idSearch_TenpoCopySakiSecond_LayerTop"  name="Search_TenpoCopySakiSecond_LayerTop"  value="50">
		<input type="hidden" id="idSearch_TenpoCopySakiSecond_LayerLeft" name="Search_TenpoCopySakiSecond_LayerLeft" value="50">
<%		Call csCreateTenpoCopySakiSecondSearchHtml()%>

	</div>
</body>
</html>
<%
End Sub
%>