<!-- download_default_View.asp -->

<%
'************************************************************************
'*  ファイル名	: download_default_View.asp
'*  版数		: 001
'*  機能概要	: ダウンロード時初期表示画面のロジック処理
'*  備考		: 
'*	更新履歴	: Rev 11.11.14 新規作成 by 高木
'************************************************************************
%>

<%
Sub asCreateDownLoadDefaultHtml()
'************************************************************************
'*  関数名		: Sub asCreateDownLoadDefaultHtml()
'*  版数		: 001
'*  機能概要	: 初期表示画面のHTML作成
'*  引数		: 無し
'*  備考		:
'*	更新履歴	: Rev 11.11.14 新規作成 by 高木
'************************************************************************
Dim xMainCSS

	If CStr(Session("WK_ComType")) = CON_SIIRE Then
		xMainCSS = TG_CSS
	Else
		xMainCSS = TH_CSS
	End If

%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta http-equiv="Pragma" content="no-cache">
<meta http-equiv="Cache-Control" content="no-cache">
<meta http-equiv="Expires" content="0">
<script type="text/javascript" src="../../common/javascript/ecl.js"></script>
<%
Call csIncludeCommonCssHtmlHeader()
Call csIncludeCommonJavascriptHtmlHeader()
Call csSetCookie()
Call csGetCookie()
'表示画面別のヘッダファイル
If apstrMessage = "" Then
	Select Case apintDefault_ShoriMode
		Case 0	'ダウンロード条件入力画面用
			Call asCreateDLJyokenJavascript()
			
			'*** 各種ｾﾚｸﾄﾎﾞｯｸｽ、検索ﾚｲﾔｰ使用時必要ﾌﾟﾛｼｰｼﾞｬ ***
			If CStr(Session("wk_ComType")) = CON_SIIRE Then
			'--- 仕入先	
				Call csIncludeCK_KigyoSelectHeader()		'--- 企業選択用
				Call csIncludeCK_KigyoSearchHeader()		'--- 企業検索用
			Else
			'--- 本部・店舗
				Call csIncludeCK_ShiiresakiSelectHeader()	'--- 仕入先選択用
				Call csIncludeCK_ShiiresakiSearchHeader()	'--- 仕入先検索用
				Call csIncludeDaiBunruiSelectHeader()		'--- 大分類選択用
			End If
			Call csIncludeCK_EigyosyoSelectHeader()			'--- 営業所選択用

			'--- ﾀﾞｳﾝﾛｰﾄﾞﾎﾞﾀﾝ表示制御
			apblnShowDownloadBtn = True
			
		Case 1 'ダウンロード処理画面用
			Call asCreateDownloadJavascript()

			'--- ﾀﾞｳﾝﾛｰﾄﾞﾎﾞﾀﾝ表示制御
			apblnShowDownloadBtn = False
	End Select
End If
%>
<link rel="StyleSheet" type="text/css" href="<%= xMainCSS %>">
<link rel="StyleSheet" type="text/css" href="<% = P_CON_CSS_PATH %>">
<title><%= apstrTitle %></title>
</head>
<body>

<div class="divHeader">

	<%'コマンド画面%>
	<div class="divCommand">
	<!--#INCLUDE FILE="../thf330/command.asp"-->
	</div>

	<%'タイトル画面%>
	<div class="divTitle">
	<!--#INCLUDE FILE="../thf330/title.asp"-->
	</div>

</div>

<div class="divMain">
	
	<%
	If apstrMessage = "" Then
		Select Case apintDefault_ShoriMode
			Case 0
				'--- ﾀﾞｳﾝﾛｰﾄﾞ用条件入力画面表示
				Call asCreateDLjyokenHtml()
			Case 1
				'ダウンロード処理画面
				Call asCreateDownloadHtml()
		End Select
	Else
		Call asMake_MessageHtml(apstrMessage)
	End If
	%>

</div>

<%'【POPUP】検索画面%>
<%	'--- 仕入先
%>	<input type="hidden" id="idSearch_CK_Shiiresaki_LayerTop"  name="idSearch_CK_Shiiresaki_LayerTop" value="50">
	<input type="hidden" id="idSearch_CK_Shiiresaki_LayerLeft" name="idSearch_CK_Shiiresaki_LayerLeft" value="50">
<%	Call csCreateCK_ShiiresakiSearchHtml()
	'--- 企業
%>	<input type="hidden" id="idSearch_CK_Kigyo_LayerTop"  name="idSearch_CK_Kigyo_LayerTop" value="50">
	<input type="hidden" id="idSearch_CK_Kigyo_LayerLeft" name="idSearch_CK_Kigyo_LayerLeft" value="50">
<%	Call csCreateCK_KigyoSearchHtml()
	
	'共通使用div読込み用
	Call csCommonDivHtml
%>

</body>
</html>
<%	
End Sub
%>