<!-- message -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: message.asp
'*	機能概要		: メッセージ画面
'*	備考			: 
'*	更新履歴		: Rev 11.6.17  新規作成 by 吉村
'************************************************************************

Sub asMake_MessageHtml()
'************************************************************************
'*	関数名			: Sub asMake_MessageHtml
'*	機能概要		: メッセージ画面のHTML作成
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.6.17  新規作成 by 吉村
'************************************************************************
%>
<div>
	<table width="90%" height="200px">
	<tr>
		<td width="90%" height="200px" align="center" valign="middle">
			<span class="forMessage"><% = apstrMessage %></span>
			<%
				If apstrDetail <> "" And apblnDegugMode Then
					Response.Write "<tr><td><textarea style='width:100%;height:200px;'>" & apstrDetail & "</textarea></td></tr>"
				End If
			%>
		</td>
	</tr>
	</table>
</div>
<%
End Sub

Sub asMake_MessageJavaScript()
'************************************************************************
'*	関数名			: Sub asMake_MessageJavaScript
'*	機能概要		: メッセージ画面のJavaScript作成
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.6.17  新規作成 by 吉村
'************************************************************************
%>
/**
 * 初期ロード処理
 */
$(document).ready(function(){
	// コマンドボタン表示制御
	$("#imgConfig").toggle(<% = cfBoolToJs(apblnImgConfigVisible) %>);
	$("#imgUserConfig").toggle(<% = cfBoolToJs(apblnImgUserConfigVisible) %>);
	$("#imgDelete").toggle(false);
	$("#imgUpdate").toggle(false);
});
/**
 *機能概要：コマンドボタン定義
 */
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
//------ ○コマンド左側
/**
 *機能概要：環境設定画面に移動
 */
function asjConfig() {
	frmMove.hidMode.value = <% = P_CON_MODE_CONFIG %>;
	frmMove.hidPhase.value = <% = P_CON_PHASE_INIT %>;
	frmMove.submit();
	return true;
}
/**
 *機能概要：ユーザ設定画面に移動
 */
function asjUserConfig() {
	frmMove.hidMode.value = <% = P_CON_MODE_USER_CONFIG %>;
	frmMove.hidPhase.value = <% = P_CON_PHASE_INIT %>;
	frmMove.submit();
	return true;
}
<%
End Sub
%>
