<!-- default_view.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../thf390/include.asp"-->
<!--#INCLUDE FILE="../thf390/kensaku_view.asp"-->
<!--#INCLUDE FILE="../thf390/common_js.asp"-->
<!--#INCLUDE FILE="../thf390/kensaku_common_js.asp"-->
<!--#INCLUDE FILE="../thf390/title_js.asp"-->
<!--#INCLUDE FILE="hacchubunrui/HacchuBunruiSelect.asp"-->
<!--#INCLUDE FILE="hacchubunrui/HacchuBunruiSelect_js.asp"-->

<%
'************************************************************************
'*  ファイル名  : default_view.asp
'*  機能概要    : 初期画面の表示
'*  備考        : 
'*  更新履歴    : Rev 12.10.22 新規作成 by tamura
'*              : Rev 14.2.14  棚卸未実施、未検品/使用数ﾏｲﾅｽチェック機能追加(M_棚卸カレンダー加味) by tamura
'*              : Rev 14.7.2   確認処理の追加対応 by 吉村
'************************************************************************
%>

<%
Sub asCreateDefaultHtml()
'************************************************************************
'*  関数名      : Sub asCreateDefaultHtml()
'*  機能概要    : 初期表示画面のHTML作成
'*  備考        :
'*  更新履歴    : Rev 12.10.22 新規作成 by tamura
'*              : Rev 14.7.2   確認処理の追加対応 by 吉村
'************************************************************************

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
	Call asCreateTitleJavascript()
	Call asCreateCommonJavascript()
	'Call asCreateKensakuJavascript()
	Call asJavaScript_PC
	
	Call csIncludeTenpoSelectHeader()		'--- 店舗選択用
	Call csIncludeTenpoSearchHeader()		'--- 店舗検索用
	Call csIncludeShiiresakiSelectHeader()	'--- 仕入先選択用
	Call csIncludeShiiresakiSearchHeader()	'--- 仕入先検索用
	Call csIncludeBumonSelectHeader()		'--- 部門選択用
	Call asIncludeHacchuBunruiSelectHeader()'--- 発注分類選択用

End If
%>
<link rel="StyleSheet" type="text/css" href="<%= TH_CSS %>">
<link rel="StyleSheet" type="text/css" href="<% = P_CON_CSS_thf390 %>">
<title><%= P_CON_TITLE %></title>
</head>
<body>

<div class="divHeader">
	<%'コマンド画面%>
	<div class="divCommand">
	<!--#INCLUDE FILE="../thf390/command.asp"-->
	</div>

	<%'タイトル画面%>
	<div class="divTitle">
	<!--#INCLUDE FILE="../thf390/title_view.asp"-->
	</div>
</div>
<div class="divMain">
	<%
	If apstrMessage = "" Then
		'--- 検索画面表示
		Call asCreateKensakuHtml
		%><div id="divUpdate" style="width:100%;" style="display:none;"></div><%
		'--- 明細部
		%><div id="divMeisai" style="width:100%;" style="display:none;"></div><%
		%><div id="divCheckTanaoroshi" style="width:100%;" style="display:none;"></div><%
		%><div id="divBatch" style="width:100%;"></div><%
		'--- 検索待機中画像
		Call csCommonAjaxWaitHtml()
		'--- 共通使用div読込み用
		Call csCommonDivHtml
		
		'【POPUP】検索画面
		'--- 店舗
		%><input type="hidden" id="idSearch_Tenpo_LayerTop"  name="Search_Tenpo_LayerTop"  value="50"><%
		%><input type="hidden" id="idSearch_Tenpo_LayerLeft" name="Search_Tenpo_LayerLeft" value="50"><%
		Call csCreateTenpoSearchHtml()
		
		'--- 仕入先
		%><input type="hidden" id="idSearch_Shiiresaki_LayerTop"  name="idSearch_Shiiresaki_LayerTop" value="50"><%
		%><input type="hidden" id="idSearch_Shiiresaki_LayerLeft" name="idSearch_Shiiresaki_LayerLeft" value="50"><%
		Call csCreateShiiresakiSearchHtml()
		
	Else
		Call asMake_MessageHtml(apstrMessage)
	End If
	%>
</div>
<div id="divZenTanaoroshiSet" style="width:100%;"></div>

</body>
</html>
<%	
End Sub
%>
