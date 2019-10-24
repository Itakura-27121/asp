<!-- download_default_View.asp -->

<%
'************************************************************************
'*  ファイル名	: download_default_View.asp
'*  版数		: 001
'*  機能概要	: ダウンロード時初期表示画面のロジック処理
'*  備考		: 
'*  更新履歴　　: Rev 11.11.7 新規作成 by 高木
'*				: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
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
'*  更新履歴　　: Rev 11.11.7 新規作成 by 高木
'*				: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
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
Call csIncludeCommonJavascriptHtmlHeader_FixKeyCookie()
Call csFixKeyCookie()
Call asCreateJavascriptHtml_Common()
'表示画面別のヘッダファイル
If apstrMessage = "" Then
	Select Case apintDefault_ShoriMode
		Case 0	'ダウンロード条件入力画面用
			Call asCreateDLJyokenJavascript()
			
			'*** 各種ｾﾚｸﾄﾎﾞｯｸｽ、検索ﾚｲﾔｰ使用時必要ﾌﾟﾛｼｰｼﾞｬ ***
			Call csIncludeShiiresakiSelectHeader()	'--- 仕入先検索用
			Call csIncludeShiiresakiSearchHeader()	'--- 仕入先選択用
			Call csIncludeFCOwnerSearchHeader()		'--- FCｼﾞｰ検索用
			Call csIncludeFCOwnerSelectHeader()		'--- FCｼﾞｰ選択用
			Call csIncludeKigyoSelectHeader()
			Call csIncludeFCSorSearchHeader()		'--- FCｻﾞｰ検索用
			Call csIncludeTenpoSelectHeader()
			Call csIncludeTenpoSearchHeader()
			'--- ﾀﾞｳﾝﾛｰﾄﾞﾎﾞﾀﾝ表示制御
			apblnShowDownloadBtn = True
			
		Case 1 'ダウンロード処理画面用
			Call asCreateDownloadJavascript()

			'--- ﾀﾞｳﾝﾛｰﾄﾞﾎﾞﾀﾝ表示制御
			apblnShowDownloadBtn = False
	End Select
End If
%>
<link rel="StyleSheet" type="text/css" href="<%= TS_CSS%>">
<link rel="StyleSheet" type="text/css" href="<%= P_CON_CSS_PATH%>">
<title>会計連携ダウンロード</title>
</head>
<body>

<div class="divHeader">

	<%'コマンド画面%>
	<div class="divCommand">
	<!--#INCLUDE FILE="../tsf230/command.asp"-->
	</div>

	<%'タイトル画面%>
	<div class="divTitle">
	<!--#INCLUDE FILE="../tsf230/title.asp"-->
	</div>

</div>

<div id="idCommonMessageBlock" style="display:none; margin-top:20px; margin-bottom:20px;">
	<div class="forMessage" id="spanJyokenMessage" style="width:900px; text-align:center;"></div>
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
<%	Call csCreateTenpoSearchHtml()

	'共通使用div読込み用
	Call csCommonDivHtml
%>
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
</body>
</html>
<%	
End Sub
%>