<!-- ranking_js -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: ranking_js.asp
'*	機能概要		: ランキング表示画面
'*	備考			: 
'*	更新履歴		: Rev 11.6.17  新規作成 by 吉村
'************************************************************************

Sub asMake_RankingJavaScript()
'************************************************************************
'*	関数名			: Sub asMake_RankingJavaScript
'*	機能概要		: ランキング表示画面のJavaScript作成
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.6.17  新規作成 by 吉村
'************************************************************************

'************************************************************************
'*	Javascript関数名: -
'*	機能概要		: 初期ロード処理・コマンドボタン定義
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.6.17  新規作成 by 吉村
'************************************************************************
%>
$(document).ready(function(){
	// コマンドボタン表示制御
	$("#imgConfig").toggle(<% = cfBoolToJs(apblnImgConfigVisible) %>);
	$("#imgUserConfig").toggle(<% = cfBoolToJs(apblnImgUserConfigVisible) %>);
	$("#imgDelete").toggle(false);
	$("#imgUpdate").toggle(false);
	// 画面初期設定
	asjChangeContents();
	
	// 必要なHTMLをロードする
	$(".divContent").map(function() {
		var xFile = $(this).find(".htmlFile").val();
		$(this).load("<% = P_CON_RANK_HTML_ASP %>", {HtmlFile : xFile});
	});
});
$(function() {
	// ○コマンド左側
	// 環境設定ボタン押下時処理
	$("#imgConfig").click(function(){
		asjConfig();
	});
	// ユーザ設定ボタン押下時処理
	$("#imgUserConfig").click(function(){
		asjUserConfig();
	});
})
<%
'------ ○コマンド左側

'************************************************************************
'*	Javascript関数名: asjConfig
'*	機能概要		: 環境設定画面に移動
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.6.17  新規作成 by 吉村
'************************************************************************
%>
function asjConfig() {
	frmMove.hidMode.value = <% = P_CON_MODE_CONFIG %>;
	frmMove.hidPhase.value = <% = P_CON_PHASE_INIT %>;
	frmMove.submit();
	return true;
}
<%
'************************************************************************
'*	Javascript関数名: asjUserConfig
'*	機能概要		: ユーザ設定画面に移動
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.6.17  新規作成 by 吉村
'************************************************************************
%>
function asjUserConfig() {
	frmMove.hidMode.value = <% = P_CON_MODE_USER_CONFIG %>;
	frmMove.hidPhase.value = <% = P_CON_PHASE_INIT %>;
	frmMove.submit();
	return true;
}
<%
'************************************************************************
'*	Javascript関数名: asjChangeContents
'*	機能概要		: 商品アクセスランキング・注目のキーワードの切替
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.6.17  新規作成 by 吉村
'************************************************************************
%>
function asjChangeContents() {
	var xAccessType;
	var xKikan;
	var xAccessUrl;
	var xKeywordUrl;
	
	if ($("#rdoAccessType_0").val() != undefined) {
		xAccessType = $("input[name=rdoAccessType]:checked").val();
	} else {
		xAccessType = 1;
	}
	xKikan = $("#selKikan").val();
	$(".divContent").toggle(false);
	$("#AccessRank_" + xKikan + "_" + xAccessType).toggle(true);
	$("#KeyWordRank_" + xKikan + "_" + xAccessType).toggle(true);
}
<%
'************************************************************************
'*	Javascript関数名: asjPopupShohinInfo
'*	機能概要		: 商品アクセスランキング・注目のキーワードの切替
'*	引数			: xJIcode：JIコード
'*	備考			:
'*	更新履歴		: Rev 11.10.13  新規作成 by 吉村
'************************************************************************
%>
function asjPopupShohinInfo(xJIcode) {
	frmShohinInfo.hidJICode.value = xJIcode;
	frmShohinInfo.submit();
}
<%
End Sub
%>
