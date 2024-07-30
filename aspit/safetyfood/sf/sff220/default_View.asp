<!-- default_View.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_View.asp
'*  機能概要    : 見積入力：HTML出力asp
'*  備考        : 
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*              : Rev 13.9.17  No.13_017 国分(商品検索改修) 見積情報更新後リンクを追加 by 吉村
'*  			: Rev 24.06.17 V2A9-856 iOS17・Android13対応 by メーダーヴィ
'************************************************************************

Sub asCreateErrorHtml()
'************************************************************************
'*  関数名      : Sub asCreateErrorHtml
'*  機能概要    : 初期処理エラー時のHTML出力
'*  引数        : なし
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
	'内部変数apstrMessageで分岐する
	Call asCreateHtml()
End Sub

Sub asCreateHtml()
'************************************************************************
'*  関数名      : Sub asCreateHtml
'*  機能概要    : 見積入力のHTML出力
'*  引数        : なし
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*              : Rev 13.9.17  No.13_017 国分(商品検索改修) 見積情報更新後リンクを追加 by 吉村
'*  			: Rev 24.06.17 V2A9-856 iOS17・Android13対応 by メーダーヴィ
'************************************************************************
Dim xMainCSS
Dim xSubCSS
	xMainCSS = SF_CSS
	xSubCSS = "../sff220/sff220.css?202407301643"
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
<link rel="StyleSheet" type="text/css" href="<% = xMainCSS %>">
<link rel="StyleSheet" type="text/css" href="<% = xSubCSS %>">
<style type="text/css">
<!--
.imgCalender2 {
	display: block;
	float  : left;
	width  : <% = cfIIf(cfEqDeviceType(G_CON_DEVICE_PC), "15px", "20px") %>;
	height : <% = cfIIf(cfEqDeviceType(G_CON_DEVICE_PC), "16px", "21px") %>;
	margin-top : <% = cfIIf(cfEqDeviceType(G_CON_DEVICE_PC), "1px", "2px") %>;
}
#imgShohinInfo {
	display: block;
	float  : right;
	margin-top : <% = cfIIf(cfEqDeviceType(G_CON_DEVICE_PC), "1px", "2px") %>;
	margin-right : 20px;
}
-->
</style>
<title><% = apstrTitle %></title>
</head>
<body>
<div class="divHeader">
	<table>
	<tr height="80px">
		<td>
			<%'コマンド画面%>
			<div class="divCommand" style="z-index:11;">
			<!--#INCLUDE FILE="../sff220/command.asp"-->
			</div>
		</td>
	</tr>
	<tr>
		<td>
			<%'タイトル画面%>
			<div class="divTitle" style="width:500px;">
			<!--#INCLUDE FILE="../sff220/title.asp"-->
			</div>
		</td>
	</tr>
	</table>
</div>

<div id="divReport" class="clearfix nodisp"></div>
<div id="divEstimate_Message" class="<% = cfIIf(apblnIsError, "", "nodisp") %>">
	<table width="90%" height="50px">
	<tr>
		<td width="90%" height="50px" align="center" valign="middle">
			<span id="idMessage" class="forMessage"><% = apstrMessage %></span>
			<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			<div id="idMessageLink" class="nodisp" style="margin-top: 5px;">
				<span class="forLinkText" onclick="asjOpenPopupPrintRenrakuHyoLayer(3, $('#hidEstimateNo').val(), '');">新規採用明細または、内容が変更された採用済み明細のみで連絡票出力</span>
			</div>
			<% End If %>
		</td>
	</tr>
	</table>
</div>
<div class="divMain" id="divMain">
	<%'メイン部分：中身はAjaxにて%>
</div>
<%'初期パラメータ%>
<input type="hidden" id="hidDefaultLastSessionId"   value="<% = apstrLastSessionId %>" />
<input type="hidden" id="hidDefaultLastCreateDated" value="<% = apstrLastCreateDate %>" />
<input type="hidden" id="hidDefaultTransitFlag"     value="<% = apintTransitFlag %>" />
<input type="hidden" id="hidDefaultEstimateNo"      value="<% = apstrEstimateNo %>" />
<input type="hidden" id="hidDefaultWkCreateDate"    value="<% = apstrWkCreateDate %>" />
<%'Ajaxタイムアウトメッセージ用%>
<div id="divTimeout" class="nodisp">
	<%	Call asMake_MessageHtml_Height(MSG_ERR001, "300px") %>
</div>
<%'見積書出力レイヤー%>
<div id="idPrintEstimateLayer" class="sff220PopupLayer PopupWrapper" style="width: 500px;">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_right img_button PopupCloser">
	<div class="divTitleBox1">
		<div class="divTitleBox2">
			<div class="divTitleBox3">見積書選択</div>
		</div>
	</div>
	<div id="idPrintEstimateLayerMeisai">
	</div>
</div>
<%'ダウンロードレイヤー%>
<div id="idDownloadLayer" class="sff220PopupLayer PopupWrapper" style="width: 500px;">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_right img_button PopupCloser">
	<div class="divTitleBox1">
		<div class="divTitleBox2">
			<div class="divTitleBox3">ダウンロード</div>
		</div>
	</div>
	<div id="idDownloadLayerMeisai">
	</div>
</div>
<%'連絡票出力レイヤー%>
<div id="idPrintRenrakuHyoLayer" class="sff220PopupLayer PopupWrapper" style="width: 500px;">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_right img_button PopupCloser">
	<div class="divTitleBox1">
		<div class="divTitleBox2">
			<div class="divTitleBox3">連絡票出力</div>
		</div>
	</div>
	<div id="idPrintRenrakuHyoLayerMeisai">
	</div>
</div>
<%'商品情報確認レイヤー%>
<div id="idShohinInfoLayer" class="sff220PopupLayer PopupWrapperSecond" style="width: 600px;">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_right img_button PopupCloserSecond">
	<div class="divTitleBox1">
		<div class="divTitleBox2">
			<div class="divTitleBox3">商品情報確認</div>
			　商品マスタに誤りがある場合は、マスタ変更申請をして下さい
		</div>
	</div>
	<div id="idShohinInfoLayerMeisai">
	</div>
</div>
<%'参考価格表示レイヤー%>
<div id="idSankouKakakuLayer" class="sff220PopupLayer PopupWrapperSecond" style="width: 930px;">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_right img_button PopupCloserSecond">
	<div class="divTitleBox1">
		<div class="divTitleBox2">
			<div class="divTitleBox3">参考価格実績</div>
		</div>
	</div>
	<div id="idSankouKakakuLayerMeisai">
	</div>
</div>
<%'担当者選択レイヤー%>
<div id="idTantoLayer" class="sff220PopupLayer PopupWrapper" style="width: 600px;">
	<div class="common_search_div_title">
		<div class="common_search_divArrow" style="float:left;">&gt;&gt;</div>
		<div style="float:left;">担当者選択</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" class="img_button PopupCloser" style="float:right;" alt="閉じる">
		<div style="clear:both;">
		</div>
	</div>
	<div id="idTantoLayerMeisai">
	</div>
</div>
<%'明細情報入力レイヤー%>
<div id="idInputMeisaiLayer" class="sff220PopupLayer PopupWrapper" style="width: 930px;">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_right img_button PopupCloser">
	<div class="divTitleBox1">
		<div class="divTitleBox2">
			<div class="divTitleBox3">見積明細入力</div>
		</div>
	</div>
	<div id="idInputMeisaiLayerMeisai">
	</div>
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_right img_button PopupCloser">
</div>
<%
	''検索待機中画像
	'下記で代替 Call csCommonAjaxWaitHtml()
%>
<div id="idAjaxResultBlock" style="display:none">
</div>
<img id="imgAjaxWait" src="<%= G_CON_IMG_ICON_AJAX_WAIT%>">
<div id="idAjaxWaitBlock">&nbsp;</div>
<%	If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
<iframe src="../../../food/common_t/vbs_null.asp" id="idAjaxWaitBlockIFrame"></iframe>
<iframe src="../../../food/common_t/vbs_null.asp" id="idCommandBackgroundIFrame" style="width: 800px; height: 87px;">
</iframe>
<%
	End If
	
	'共通使用div読込み用
	Call csCommonDivHtmlSecond()
	'得意先検索レイヤー用
	Call asCreateTokuisakiSearchHtml()
	'量販店検索レイヤー用
	Call asCreateRyohantenSearchHtml()
	'メーカー検索レイヤー用
	Call asCreateMakerSearchHtml()
	'仕入先検索レイヤー用
	Call asCreateShiiresakiSearchHtml()
	
	'JavaScript関連
	Call asCreateEstimateJavascript()
%>
</body>
</html>
<%
End Sub
%>

