<!-- config_js -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: config_js.asp
'*	機能概要		: 環境設定画面
'*	備考			: 
'*	更新履歴		: Rev 11.6.17  新規作成 by 吉村
'************************************************************************

Sub asMake_ConfigJavaScript()
'************************************************************************
'*	関数名			: Sub asMake_ConfigJavaScript
'*	機能概要		: 環境設定画面のJavaScript作成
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
	$("#imgUpdate").toggle(<% = cfBoolToJs(apblnImgUpdateVisible) %>);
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
	
	// ○コマンド右側
	// 更新ボタン押下時処理
	$("#imgUpdate").click(function(){
		asjUpdate();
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
'*	Javascript関数名: asjUpdate
'*	機能概要		: 更新処理呼び出し
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.6.17  新規作成 by 吉村
'************************************************************************
%>
function asjUpdate() {
	<%'TOPURLのSQLチェック・必須チェック・長さチェック%>
	if (!csFuncChkSQL(frmMain.txtTopURL)) {
		return false;
	}
	if (frmMain.rdoTopButtonCtl[1].checked) {
		if (!csFuncIsBlank(frmMain.txtTopURL, "TOPURL")) {
			return false;
		}
	}
	if (!csFuncChkLength(frmMain.txtTopURL, 100)) {
		return false;
	}
	frmMain.hidPhase.value = <% = P_CON_PHASE_UPDATE %>;
	frmMain.submit();
	return true;
}
<%
	'ブランクチェック及びSQL文チェック
	Call csFuncIsBlank()
	'SQL文チェック
	Call csFuncChkSQL()
	'文字数をカウント(全角は2文字)
	Call csFuncChkLength()
End Sub
%>
