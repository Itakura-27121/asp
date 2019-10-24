<!-- guidance_js.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
Sub asCreateJavascriptHtml_IncludeGuidance()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_IncludeGuidance()
'*  機能概要    : ガイダンス表示部のJavascript関数を出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.11.19 新規作成 by森川
'************************************************************************
%>
<script type="text/javascript">
<!--
<%
'************************************************************************
'*  JS関数名    : asChangeGuidanceDisplay
'*  機能概要    : ガイダンスの表示設定
'*  引数        : 0または省略:切替、1:表示化、-1:非表示化
'*  備考        : 無し
'*  更新履歴    : Rev 13.11.19 新規作成 by森川
'************************************************************************
%>
var apblnDisplayGuidance = false;
function asChangeGuidanceDisplay(vFlg) {
	switch (vFlg) {
		case 1:
			apblnDisplayGuidance = false;
			break;
		case -1:
			apblnDisplayGuidance = true;
			break;
	}
	if (apblnDisplayGuidance) {
		asGuidanceAction(<% = P_CON_GUIDANCE_FIRST %>, false, null);
		$("#divGuidance").hide();
		$("#idGuidanceLink").html("入力ガイダンス(分からない方はコチラをクリック)");
		apblnDisplayGuidance = false;
	} else {
		apGuidanceCmd = "Default";
		asGuidanceAction(<% = P_CON_GUIDANCE_FIRST %>, false, null)
		$("#divGuidance").show();
		$("#idGuidanceLink").html("入力ガイダンス終了");
		apblnDisplayGuidance = true;
	}
}
<%
'************************************************************************
'*  JS関数名    : asChangeGuidanceDisplayReset
'*  機能概要    : ガイダンスの表示リセット
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 13.11.19 新規作成 by森川
'************************************************************************
%>
function asChangeGuidanceDisplayReset() {
	if (apblnDisplayGuidance) {
		asChangeGuidanceDisplay(1);
	}
}
<%
'************************************************************************
'*  JS関数名    : asOnChangeGuidanceSelect
'*  機能概要    : ガイダンスセレクトの変更時処理
'*  引数        : vId : 識別ID
'*  備考        : 無し
'*  更新履歴    : Rev 13.11.19 新規作成 by森川
'************************************************************************
%>
 function asOnChangeGuidanceSelect(vId) {
 	if (vId == "<%' = P_CON_GUIDANCE_FINISH %>") {
 		return false;
 	}
 	
 	asGuidanceAction(vId, false, null);
 	
 }

<%
'************************************************************************
'*  JS関数名    : asActionFormForGuidance
'*  機能概要    : 画面アクションに対するガイダンスの変更処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 13.11.19 新規作成 by森川
'************************************************************************
%>
 function asActionFormForGuidance() {
 	if (!apblnDisplayGuidance) {
 		return;
 	}
 	switch ($(document.activeElement).attr("name")) {

 		case "rdoStatus":
 			asGuidanceAction(<% = P_CON_GUIDANCE_STATUS %>, false, null);
 			break;
 		case "selShiiresaki":
 			asGuidanceAction(<% = P_CON_GUIDANCE_SHIIRESAKI %>, false, null);
 			break;
		case "From_Year":
 		case "From_Month":
 		case "From_Day":
 		case "Calender_From":
 		case "To_Year":
 		case "To_Month":
 		case "To_Day":
 		case "Calender_To":
 			asGuidanceAction(<% = P_CON_GUIDANCE_TAISYOKIKAN %>, false, null);
 			break;
 		case "txtSyokuzaiCode_From":
 		case "txtSyokuzaiCode_To":
 		case "txtSyokuzaiCode":
 		case "rdoSyokuzaiCode":
 			asGuidanceAction(<% = P_CON_GUIDANCE_SYOKUZAICODE %>, false, null);
 			break;
 		case "txtSyokuzaiName":
 			asGuidanceAction(<% = P_CON_GUIDANCE_SYOKUZAIMEISYO %>, false, null);
 			break;
  		case "selDaibunrui":
 			asGuidanceAction(<% = P_CON_GUIDANCE_DAIBUNRUI %>, false, null);
 			break;
   		case "selChubunrui":
 			asGuidanceAction(<% = P_CON_GUIDANCE_CHUBUNRUI %>, false, null);
 			break;
 		case "rdoSort":
 			asGuidanceAction(<% = P_CON_GUIDANCE_SORT %>, false, null);
 			break;
 	}
 }
<%
'************************************************************************
'*  JS関数名    : asGuidanceAction
'*  機能概要    : ガイダンスの処理
'*  引数        : vId      : 現在を示す識別ID
'*              : vNextFlg : 次へ進む場合true
'*              : vValue   : 選択値
'*  備考        : 無し
'*  更新履歴    : Rev 13.11.19 新規作成 by森川
'************************************************************************
%>
var apGuidanceId = <% = P_CON_GUIDANCE_FIRST %>;
var apGuidanceCmd = "Default";
function asGuidanceAction(vId, vNextFlg, vValue) {

	<%'現在のガイダンスHTMLの非表示化 %>
	$(".divGuidance_" + apGuidanceId).hide();

	<%'現在の選択ラベルの色を戻す %>
	$("#GuidSearch_" + apGuidanceId).removeClass("cell_header_select");

	if (vId != null) {
		apGuidanceId = vId - 0;
	}
		
	<%'次のIDの取得 %>
	if (vNextFlg) {
		switch (apGuidanceId) {
		case <% = P_CON_GUIDANCE_FIRST %>:	<%'初期表示 %>
			apGuidanceId = <% = P_CON_GUIDANCE_STATUS %>;
			break;
		case <% = P_CON_GUIDANCE_STATUS %>:	<%'ステータス %>
			$("#rdoStatus_" + vValue).click();
			apGuidanceId = <% = P_CON_GUIDANCE_SHIIRESAKI %>;
			break;
		case <% = P_CON_GUIDANCE_SHIIRESAKI %>:	<%'仕入先 %>
			apGuidanceId = <% = P_CON_GUIDANCE_TAISYOKIKAN %>;
			break;
		case <% = P_CON_GUIDANCE_TAISYOKIKAN %>:	<%'対象期間 %>
			apGuidanceId = vValue-0;
			break;
		case <% = P_CON_GUIDANCE_SYOKUZAICODE %>:	<%'食材コード %>
			apGuidanceId = <% = P_CON_GUIDANCE_SYOKUZAIMEISYO %>;
			break;
		case <% = P_CON_GUIDANCE_SYOKUZAIMEISYO %>:	<%'食材名称 %>
			apGuidanceId = vValue-0;
			break;
		case <% = P_CON_GUIDANCE_DAIBUNRUI %>:	<%'大分類名 %>
			apGuidanceId = <% = P_CON_GUIDANCE_CHUBUNRUI %>;
			break;
		case <% = P_CON_GUIDANCE_CHUBUNRUI %>:	<%'中分類名 %>
			apGuidanceId = <% = P_CON_GUIDANCE_SORT %>;
			break;
		}
	}
	<%'ガイダンスセレクトの選択を変更 %>
	$("#selGuidanceSelection").val(apGuidanceId);
	<%'新しいIDの選択ラベルの色を変更 %>
	$("#GuidSearch_" + (apGuidanceId - 0)).addClass("cell_header_select");

	<%'新しいIDのガイダンスHTMLの表示 %>
	$(".divGuidance_" + apGuidanceId).show();
}
// -->
</script>
<%
End Sub
%>
