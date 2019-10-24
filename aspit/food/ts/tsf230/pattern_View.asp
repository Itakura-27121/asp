<!-- pattern_View.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: pattern_View.asp
'*	機能概要		: 会計連携ダウンロード：会計連携パターン設定HTML
'*	備考			: 
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'*					: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'************************************************************************

Sub asCreatePatternHtml(ByVal vStep)
'************************************************************************
'*	関数名			: Sub asCreatePatternHtml
'*	機能概要		: 会計連携パターン設定の処理画面作成
'*	引数			: ByVal vStep：ステップ1～3の区分
'*	備考			:
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'*					: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'************************************************************************
Dim xLblShoriMode
	If vStep = 2 Or vStep = 3 Then
		Select Case CStr(Request("hidShoriMode"))
		Case "1"
			xLblShoriMode = "(編集)"
		Case "2"
			xLblShoriMode = "(複写)"
		Case Else
			xLblShoriMode = ""
		End Select
	Else
		xLblShoriMode = ""
	End If
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta http-equiv="Pragma" content="no-cache">
<meta http-equiv="Cache-Control" content="no-cache">
<meta http-equiv="Expires" content="0">
<%
Call csIncludeCommonCssHtmlHeader()
%>
<link rel="StyleSheet" type="text/css" href="<% = TS_CSS %>">
<link rel="StyleSheet" type="text/css" href="<% = P_CON_CSS_PATH %>">
<title><% = apstrTitle %></title>
</head>
<body>

<div class="divHeader">

	<%'コマンド画面%>
	<div class="divCommand">
	<!--#INCLUDE FILE="../tsf230/command.asp"-->
	</div>

	<%'タイトル画面%>
	<div class="divTitle"><% apstrTitle = apstrTitle & xLblShoriMode %>
	<!--#INCLUDE FILE="../tsf230/title.asp"-->
	</div>

</div>

<div class="divMain">
	
	<%
	Select Case vStep
	Case 1
		Call asCreatePatternHtml_1()
	Case 2
		Call asCreatePatternHtml_2()
	Case 3
		Call asCreatePatternHtml_3()
	Case 4
		Call asCreatePatternHtml_4()
	Case 5
		Call asCreatePatternHtml_5()
	End Select
	%>

</div>

<div id="idUploadHistoryLayer" class="PopupWrapper" style="width: 650px;">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
	<div class="divTitleBox1">
		<div class="divTitleBox2">
			<div class="divTitleBox3">定期出力実行履歴</div>
		</div>
	</div>
	<div id="idUploadHistoryLayerMeisai" style="margin-top: 10px;">
	</div>
</div>

<%'Ajax処理待ちレイヤー%>
<div id="idAjaxResultBlock" style="display:none">
</div>
<img id="imgAjaxWait" src="<%= G_CON_IMG_ICON_AJAX_WAIT%>">
<div id="idAjaxWaitBlock">&nbsp;</div>


<%'【POPUP】検索画面%>
<%	'--- 仕入先
%>	<input type="hidden" id="idSearch_Shiiresaki_LayerTop"  name="idSearch_Shiiresaki_LayerTop" value="50">
	<input type="hidden" id="idSearch_Shiiresaki_LayerLeft" name="idSearch_Shiiresaki_LayerLeft" value="50">
<%	Call csCreateShiiresakiSearchHtml()
	'--- FCｼﾞｰ
%>	<input type="hidden" id="idSearch_FCOwner_LayerTop"  name="idSearch_FCOwner_LayerTop" value="50">
	<input type="hidden" id="idSearch_FCOwner_LayerLeft" name="idSearch_FCOwner_LayerLeft" value="50">
<%	Call csCreateFCOwnerSearchHtml()
	'--- FCｻﾞｰｰ
%>	<input type="hidden" id="idSearch_FCSor_LayerTop"  name="idSearch_FCSor_LayerTop" value="50">
	<input type="hidden" id="idSearch_FCSor_LayerLeft" name="idSearch_FCSor_LayerLeft" value="50">
<%	Call csCreateFCSorSearchHtml()
	'--- 店舗
%>	<input type="hidden" id="idSearch_Tenpo_LayerTop"  name="idSearch_Tenpo_LayerTop" value="50">
	<input type="hidden" id="idSearch_Tenpo_LayerLeft" name="idSearch_Tenpo_LayerLeft" value="50">
<%	Call csCreateTenpoSearchHtml()%>
<%'共通使用div読込み用%>
<% Call csCommonDivHtml()%>

</body>
<%  Call asCreateJavascriptHtml_Common() %>
<%	Call csIncludeCommonJavascriptHtmlHeader_FixKeyCookie() %>
<script type="text/javascript" language="JavaScript">
<!--
	history.forward();
	
<%
	Call asCreatePatternJavascript(vStep)
%>
//-->
</script>
<% 
	Call csIncludeShiiresakiSelectHeader()	'--- 仕入先検索用
	Call csIncludeShiiresakiSearchHeader()	'--- 仕入先選択用
	Call csIncludeFCOwnerSearchHeader()		'--- FCｼﾞｰ検索用
	Call csIncludeFCOwnerSelectHeader()		'--- FCｼﾞｰ選択用
	Call csIncludeKigyoSelectHeader()
	Call csIncludeFCSorSearchHeader()		'--- FCｻﾞｰ検索用
	Call csIncludeTenpoSelectHeader()
	Call csIncludeTenpoSearchHeader()
%>
</html>
<%
End Sub
%>