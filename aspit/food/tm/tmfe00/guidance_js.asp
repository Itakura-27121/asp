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
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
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
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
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
		$("#idGuidanceLink").html("出力条件入力ガイダンス(分からない方はコチラをクリック)");
		apblnDisplayGuidance = false;
	} else {
		apGuidanceCmd = "Default";
		$("#selGuidanceSelection").html($("#selGuidanceSelection_Default").html());
		asGuidanceAction(<% = P_CON_GUIDANCE_FIRST %>, false, null)
		$("#divGuidance").show();
		$("#idGuidanceLink").html("出力条件入力ガイダンス終了");
		apblnDisplayGuidance = true;
	}
}
<%
'************************************************************************
'*  JS関数名    : asChangeGuidanceDisplayReset
'*  機能概要    : ガイダンスの表示リセット
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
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
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function asOnChangeGuidanceSelect(vId) {
	if (vId == "<% = P_CON_GUIDANCE_FINISH %>") {
		return false;
	}
	if (afValidateGuidance(vId)) {
		asGuidanceAction(vId, false, null);
	} else {
		alert("指定された項目は表示されていないため移動できません");
		$("#selGuidanceSelection").val(apGuidanceId);
		return false;
	}
}
<%
'************************************************************************
'*  JS関数名    : afValidateGuidance
'*  機能概要    : ガイダンスセレクトの変更内容判定処理
'*  引数        : vId : 識別ID
'*  戻り値      : 適正な場合true
'*  備考        : 無し
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function afValidateGuidance(vId) {
	var xHacchuBunruiTani = $("input[name=rdoSearch_HacchuBunruiTani]:checked").val();
	var xSupportTani = $("input[name=rdoSearch_SupportTani]:checked").val();
	var xSupportPattern = $("input[name=rdoSupportPattern]:checked").val();
	var xRegistMethod = $("input[name=rdoRegistMethod]:checked").val();
	switch (xHacchuBunruiTani) {
	case "<% = P_CON_HACCHU_BUNRUI_TANI_GYOTAI %>":
		if (vId - 0 == <% = P_CON_GUIDANCE_TENPO %>) {
			return false;
		}
		break;
	case "<% = P_CON_HACCHU_BUNRUI_TANI_TENPO %>":
		if (vId - 0 == <% = P_CON_GUIDANCE_GYOTAI %>) {
			return false;
		}
		break;
	}
	if (xSupportPattern == "<% = P_CON_SUPPORT_PATTERN_RECIPE_SHOKUZAI %>") {
		switch (vId - 0) {
		case <% = P_CON_GUIDANCE_RECIPE_UPDATE_DATE %>:	<%'レシピ更新日 %>
			if (xRegistMethod != <% = P_CON_REGIST_METHOD_ADD %>) {
				return false;
			}
			break;
		case <% = P_CON_GUIDANCE_DELETE_JYOKEN %>:	<%'削除条件 %>
		case <% = P_CON_GUIDANCE_TAISHO_KIKAN %>:	<%'実績データ対象期間 %>
		case <% = P_CON_GUIDANCE_BUMON %>:	<%'部門 %>
			return false;
		}
	} else {
		switch (vId - 0) {
		case <% = P_CON_GUIDANCE_DELETE_JYOKEN %>:	<%'削除条件 %>
			if (xRegistMethod == <% = P_CON_REGIST_METHOD_ADD %>) {
				return false;
			}
			break;
		case <% = P_CON_GUIDANCE_MEISAI_DISPLAY_TANI %>:	<%'明細表示単位 %>
		case <% = P_CON_GUIDANCE_MENU_GROUP %>:	<%'メニューグループ %>
		case <% = P_CON_GUIDANCE_MENU_BUMON %>:	<%'メニュー部門 %>
		case <% = P_CON_GUIDANCE_MENU_BUNRUI_1 %>:	<%'メニュー分類１ %>
		case <% = P_CON_GUIDANCE_MENU_BUNRUI_2 %>:	<%'メニュー分類２ %>
		case <% = P_CON_GUIDANCE_MENU_CODE %>:	<%'メニューコード %>
		case <% = P_CON_GUIDANCE_MENU_NAME %>:	<%'メニュー名称 %>
		case <% = P_CON_GUIDANCE_RECIPE_UPDATE_DATE %>:	<%'レシピ更新日 %>
		case <% = P_CON_GUIDANCE_MENU_KIKAN %>:	<%'利用可能メニュー %>
			return false;
		}
	}
	return true;
}
<%
'************************************************************************
'*  JS関数名    : asActionFormForGuidance
'*  機能概要    : 画面アクションに対するガイダンスの変更処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function asActionFormForGuidance() {
	if (!apblnDisplayGuidance) {
		return;
	}
	switch ($(document.activeElement).attr("name")) {
	case "rdoSearch_HacchuBunruiTani":
		asGuidanceAction(<% = P_CON_GUIDANCE_HACCHU_BUNRUI_TANI %>, false, null);
		break;
	case "rdoSearch_SupportTani":
		asGuidanceAction(<% = P_CON_GUIDANCE_SUPPORT_TANI %>, false, null);
		break;
	case "selGyotai":
		asGuidanceAction(<% = P_CON_GUIDANCE_GYOTAI %>, false, null);
		break;
	case "selTenpo":
		asGuidanceAction(<% = P_CON_GUIDANCE_TENPO %>, false, null);
		break;
	case "selHacchuBunrui":
		asGuidanceAction(<% = P_CON_GUIDANCE_HACCHU_BUNRUI %>, false, null);
		break;
	case "rdoSupportPattern":
		asGuidanceAction(<% = P_CON_GUIDANCE_SUPPORT_PATTERN %>, false, null);
		break;
	case "rdoRegistMethod":
		asGuidanceAction(<% = P_CON_GUIDANCE_REGIST_METHOD %>, false, null);
		break;
	case "rdoDeleteJyoken":
		asGuidanceAction(<% = P_CON_GUIDANCE_DELETE_JYOKEN %>, false, null);
		break;
	case "rdoMeisaiDisplayTani":
		asGuidanceAction(<% = P_CON_GUIDANCE_MEISAI_DISPLAY_TANI %>, false, null);
		break;
	case "selDisplayCount":
		asGuidanceAction(<% = P_CON_GUIDANCE_DISPLAY_COUNT %>, false, null);
		break;
	case "selMenuGroup":
		asGuidanceAction(<% = P_CON_GUIDANCE_MENU_GROUP %>, false, null);
		break;
	case "selMenuBumon":
		asGuidanceAction(<% = P_CON_GUIDANCE_MENU_BUMON %>, false, null);
		break;
	case "selMenuBunrui1":
		asGuidanceAction(<% = P_CON_GUIDANCE_MENU_BUNRUI_1 %>, false, null);
		break;
	case "selMenuBunrui2":
		asGuidanceAction(<% = P_CON_GUIDANCE_MENU_BUNRUI_2 %>, false, null);
		break;
	case "txtMenuCodeFrom":
	case "txtMenuCodeTo":
	case "txtMenuCode":
	case "rdoMenuCodeShiteiMethod":
		asGuidanceAction(<% = P_CON_GUIDANCE_MENU_CODE %>, false, null);
		break;
	case "txtMenuName":
		asGuidanceAction(<% = P_CON_GUIDANCE_MENU_NAME %>, false, null);
		break;
	case "selRecipeUpdateDate_Y":
	case "selRecipeUpdateDate_M":
	case "selRecipeUpdateDate_D":
		asGuidanceAction(<% = P_CON_GUIDANCE_RECIPE_UPDATE_DATE %>, false, null);
		break;
	case "selMenuKikanF_Y":
	case "selMenuKikanF_M":
	case "selMenuKikanF_D":
	case "selMenuKikanT_Y":
	case "selMenuKikanT_M":
	case "selMenuKikanT_D":
		asGuidanceAction(<% = P_CON_GUIDANCE_MENU_KIKAN %>, false, null);
		break;
	case "selTaishoKikanF_Y":
	case "selTaishoKikanF_M":
	case "selTaishoKikanF_D":
	case "selTaishoKikanT_Y":
	case "selTaishoKikanT_M":
	case "selTaishoKikanT_D":
		asGuidanceAction(<% = P_CON_GUIDANCE_TAISHO_KIKAN %>, false, null);
		break;
	case "selBumon":
		asGuidanceAction(<% = P_CON_GUIDANCE_BUMON %>, false, null);
		break;
	case "selShiiresaki":
		asGuidanceAction(<% = P_CON_GUIDANCE_SHIIRESAKI %>, false, null);
		break;
	case "selDaiBunrui":
		asGuidanceAction(<% = P_CON_GUIDANCE_DAI_BUNRUI %>, false, null);
		break;
	case "selChuBunrui":
		asGuidanceAction(<% = P_CON_GUIDANCE_CHU_BUNRUI %>, false, null);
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
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
var apGuidanceId = <% = P_CON_GUIDANCE_FIRST %>;
var apGuidanceCmd = "Default";
function asGuidanceAction(vId, vNextFlg, vValue) {
	var xHacchuBunruiTani = $("input[name=rdoSearch_HacchuBunruiTani]:checked").val();
	var xSupportTani = $("input[name=rdoSearch_SupportTani]:checked").val();
	var xSupportPattern = $("input[name=rdoSupportPattern]:checked").val();
	var xRegistMethod = $("input[name=rdoRegistMethod]:checked").val();
	<%'現在のガイダンスHTMLの非表示化 %>
	switch (apGuidanceId) {
	case <% = P_CON_GUIDANCE_SUPPORT_TANI %>:	<%'支援単位 %>
		$(".divGuidance_<% = P_CON_GUIDANCE_SUPPORT_TANI_GYOTAI %>").hide();
		$(".divGuidance_<% = P_CON_GUIDANCE_SUPPORT_TANI_TENPO %>").hide();
		break;
	default:
		$(".divGuidance_" + apGuidanceId).hide();
		break;
	}
	<%'現在の選択ラベルの色を戻す %>
	switch (apGuidanceId) {
	case <% = P_CON_GUIDANCE_GYOTAI %>:	<%'業態 %>
		$("#thSearch_<% = P_CON_GUIDANCE_GYOTAI_INDIVIDUAL %>").removeClass("cell_header_select");
		$("#thSearch_<% = P_CON_GUIDANCE_GYOTAI_COMMON %>").removeClass("cell_header_select");
		break;
	case <% = P_CON_GUIDANCE_TENPO %>:	<%'店舗 %>
		$("#thSearch_<% = P_CON_GUIDANCE_TENPO_INDIVIDUAL %>").removeClass("cell_header_select");
		$("#thSearch_<% = P_CON_GUIDANCE_TENPO_COMMON %>").removeClass("cell_header_select");
		break;
	case <% = P_CON_GUIDANCE_HACCHU_BUNRUI %>:	<%'発注分類 %>
		$("#thSearch_<% = P_CON_GUIDANCE_HACCHU_BUNRUI_GYOTAI_INDIVIDUAL %>").removeClass("cell_header_select");
		$("#thSearch_<% = P_CON_GUIDANCE_HACCHU_BUNRUI_TENPO_INDIVIDUAL %>").removeClass("cell_header_select");
		$("#thSearch_<% = P_CON_GUIDANCE_HACCHU_BUNRUI_GYOTAI_COMMON %>").removeClass("cell_header_select");
		$("#thSearch_<% = P_CON_GUIDANCE_HACCHU_BUNRUI_TENPO_COMMON %>").removeClass("cell_header_select");
		break;
	case <% = P_CON_GUIDANCE_DISPLAY_COUNT %>:	<%'表示件数 %>
		$("#thSearch_<% = P_CON_GUIDANCE_DISPLAY_COUNT_FOR_NYUSHUKKO %>").removeClass("cell_header_select");
		$("#thSearch_<% = P_CON_GUIDANCE_DISPLAY_COUNT_FOR_RECIPE %>").removeClass("cell_header_select");
		break;
	case <% = P_CON_GUIDANCE_SHIIRESAKI %>:	<%'仕入先 %>
		$("#thSearch_<% = P_CON_GUIDANCE_SHIIRESAKI_FOR_NYUSHUKKO %>").removeClass("cell_header_select");
		$("#thSearch_<% = P_CON_GUIDANCE_SHIIRESAKI_FOR_RECIPE %>").removeClass("cell_header_select");
		break;
	default:
		$("#thSearch_" + apGuidanceId).removeClass("cell_header_select");
		break;
	}
	if (vId != null) {
		apGuidanceId = vId - 0;
	}
	<%'次のIDの取得 %>
	if (vNextFlg) {
		switch (apGuidanceId) {
		case <% = P_CON_GUIDANCE_FIRST %>:	<%'初期表示 %>
			apGuidanceCmd = vValue;
			$("#selGuidanceSelection").html($("#selGuidanceSelection_" + apGuidanceCmd).html());
			switch (apGuidanceCmd) {
			case "CmdJyokenRegist":
			case "CmdPatternRegist":
			case "CmdObPattern":
				apGuidanceId = <% = P_CON_GUIDANCE_HACCHU_BUNRUI_TANI %>;
				break;
			case "CmdHistory":
				apGuidanceId = <% = P_CON_GUIDANCE_FINISH_HISTORY %>;
				break;
			}
			break;
		case <% = P_CON_GUIDANCE_HACCHU_BUNRUI_TANI %>:	<%'発注分類設定単位 %>
			$("#rdoSearch_HacchuBunruiTani_" + vValue).click();
			asChangeHacchuBunruiSupportTani(true);
			xHacchuBunruiTani = $("input[name=rdoSearch_HacchuBunruiTani]:checked").val();
			apGuidanceId = <% = P_CON_GUIDANCE_SUPPORT_TANI %>;
			break;
		case <% = P_CON_GUIDANCE_SUPPORT_TANI %>:	<%'支援単位 %>
			$("#rdoSearch_SupportTani_" + vValue).click();
			asChangeHacchuBunruiSupportTani(true);
			xSupportTani = $("input[name=rdoSearch_SupportTani]:checked").val();
			switch (xHacchuBunruiTani) {
			case "<% = P_CON_HACCHU_BUNRUI_TANI_GYOTAI %>":
				apGuidanceId = <% = P_CON_GUIDANCE_GYOTAI %>;
				break;
			case "<% = P_CON_HACCHU_BUNRUI_TANI_TENPO %>":
				apGuidanceId = <% = P_CON_GUIDANCE_TENPO %>;
				break;
			}
			break;
		case <% = P_CON_GUIDANCE_GYOTAI %>:	<%'業態 %>
			apGuidanceId = <% = P_CON_GUIDANCE_HACCHU_BUNRUI %>;
			break;
		case <% = P_CON_GUIDANCE_TENPO %>:	<%'店舗 %>
			apGuidanceId = <% = P_CON_GUIDANCE_HACCHU_BUNRUI %>;
			break;
		case <% = P_CON_GUIDANCE_HACCHU_BUNRUI %>:	<%'発注分類 %>
			apGuidanceId = <% = P_CON_GUIDANCE_SUPPORT_PATTERN %>;
			break;
		case <% = P_CON_GUIDANCE_SUPPORT_PATTERN %>:	<%'支援パターン %>
			$("#rdoSupportPattern_" + vValue).click();
			asChangeSupportPattern();
			xSupportPattern = $("input[name=rdoSupportPattern]:checked").val();
			apGuidanceId = <% = P_CON_GUIDANCE_REGIST_METHOD %>;
			break;
		case <% = P_CON_GUIDANCE_REGIST_METHOD %>:	<%'登録方法 %>
			$("#rdoRegistMethod_" + vValue).click();
			asChangeSupportPattern();
			xRegistMethod = $("input[name=rdoRegistMethod]:checked").val();
			switch (xSupportPattern) {
			case "<%=P_CON_SUPPORT_PATTERN_NYUSHUKKO%>":
			case "<%=P_CON_SUPPORT_PATTERN_NYUSHUKKO_PLUS%>":
				switch (xRegistMethod) {
				case "<%=P_CON_REGIST_METHOD_ADD%>":
					apGuidanceId = <% = P_CON_GUIDANCE_DISPLAY_COUNT %>;
					break;
				case "<%=P_CON_REGIST_METHOD_DELETE%>":
				case "<%=P_CON_REGIST_METHOD_ADD_DEL%>":
					apGuidanceId = <% = P_CON_GUIDANCE_DELETE_JYOKEN %>;
					break;
				}
				break;
			case "<%=P_CON_SUPPORT_PATTERN_RECIPE_SHOKUZAI%>":
				apGuidanceId = <% = P_CON_GUIDANCE_MEISAI_DISPLAY_TANI %>;
				break;
			}
			break;
		case <% = P_CON_GUIDANCE_DELETE_JYOKEN %>:	<%'削除条件 %>
			apGuidanceId = <% = P_CON_GUIDANCE_DISPLAY_COUNT %>;
			break;
		case <% = P_CON_GUIDANCE_MEISAI_DISPLAY_TANI %>:	<%'明細表示単位 %>
			$("#rdoMeisaiDisplayTani_" + vValue).click();
			apGuidanceId = <% = P_CON_GUIDANCE_DISPLAY_COUNT %>;
			break;
		case <% = P_CON_GUIDANCE_DISPLAY_COUNT %>:	<%'表示件数 %>
			switch (apGuidanceCmd) {
			case "CmdJyokenRegist":
				switch (xSupportPattern) {
				case "<%=P_CON_SUPPORT_PATTERN_NYUSHUKKO%>":
				case "<%=P_CON_SUPPORT_PATTERN_NYUSHUKKO_PLUS%>":
					apGuidanceId = <% = P_CON_GUIDANCE_TAISHO_KIKAN %>;
					break;
				case "<%=P_CON_SUPPORT_PATTERN_RECIPE_SHOKUZAI%>":
					apGuidanceId = <% = P_CON_GUIDANCE_MENU_GROUP %>;
					break;
				}
				break;
			case "CmdPatternRegist":
				apGuidanceId = <% = P_CON_GUIDANCE_FINISH_PATTERN_REGIST %>;
				break;
			case "CmdObPattern":
				apGuidanceId = <% = P_CON_GUIDANCE_FINISH_OB_PATTERN %>;
				break;
			case "CmdHistory":
				apGuidanceId = <% = P_CON_GUIDANCE_FINISH_HISTORY %>;
				break;
			default:
				apGuidanceId = <% = P_CON_GUIDANCE_FINISH_JYOKEN_REGIST %>;
				break;
			}
			break;
		case <% = P_CON_GUIDANCE_MENU_GROUP %>:	<%'メニューグループ %>
			apGuidanceId = <% = P_CON_GUIDANCE_MENU_BUMON %>;
			break;
		case <% = P_CON_GUIDANCE_MENU_BUMON %>:	<%'メニュー部門 %>
			apGuidanceId = <% = P_CON_GUIDANCE_MENU_BUNRUI_1 %>;
			break;
		case <% = P_CON_GUIDANCE_MENU_BUNRUI_1 %>:	<%'メニュー分類１ %>
			apGuidanceId = <% = P_CON_GUIDANCE_MENU_BUNRUI_2 %>;
			break;
		case <% = P_CON_GUIDANCE_MENU_BUNRUI_2 %>:	<%'メニュー分類２ %>
			apGuidanceId = <% = P_CON_GUIDANCE_MENU_CODE %>;
			break;
		case <% = P_CON_GUIDANCE_MENU_CODE %>:	<%'メニューコード %>
			apGuidanceId = <% = P_CON_GUIDANCE_MENU_NAME %>;
			break;
		case <% = P_CON_GUIDANCE_MENU_NAME %>:	<%'メニュー名称 %>
			switch (xRegistMethod) {
			case "<%=P_CON_REGIST_METHOD_ADD%>":
				apGuidanceId = <% = P_CON_GUIDANCE_RECIPE_UPDATE_DATE %>;
				break;
			case "<%=P_CON_REGIST_METHOD_DELETE%>":
			case "<%=P_CON_REGIST_METHOD_ADD_DEL%>":
				apGuidanceId = <% = P_CON_GUIDANCE_MENU_KIKAN %>;
				break;
			}
			break;
		case <% = P_CON_GUIDANCE_RECIPE_UPDATE_DATE %>:	<%'レシピ更新日 %>
			$("#selRecipeUpdateDate_Y").val(vValue.substring(0, 4));
			$("#selRecipeUpdateDate_M").val(vValue.substring(5, 7));
			$("#selRecipeUpdateDate_D").val(vValue.substring(8, 10));
			apGuidanceId = <% = P_CON_GUIDANCE_MENU_KIKAN %>;
			break;
		case <% = P_CON_GUIDANCE_MENU_KIKAN %>:	<%'利用可能メニュー %>
			$("#selMenuKikanF_Y").val(vValue.substring(0, 4));
			$("#selMenuKikanF_M").val(vValue.substring(5, 7));
			$("#selMenuKikanF_D").val(vValue.substring(8, 10));
			$("#selMenuKikanT_Y").val("    ");
			$("#selMenuKikanT_M").val("  ");
			$("#selMenuKikanT_D").val("  ");
			apGuidanceId = <% = P_CON_GUIDANCE_SHIIRESAKI %>;
			break;
		case <% = P_CON_GUIDANCE_TAISHO_KIKAN %>:	<%'実績データ対象期間 %>
			$("#selTaishoKikanF_Y").val(vValue.substring(0, 4));
			$("#selTaishoKikanF_M").val(vValue.substring(5, 7));
			$("#selTaishoKikanF_D").val(vValue.substring(8, 10));
			$("#selTaishoKikanT_Y").val("<% = Left(apstrSystemDate, 4) %>");
			$("#selTaishoKikanT_M").val("<% = Mid(apstrSystemDate, 6, 2) %>");
			$("#selTaishoKikanT_D").val("<% = Mid(apstrSystemDate, 9, 2) %>");
			apGuidanceId = <% = P_CON_GUIDANCE_BUMON %>;
			break;
		case <% = P_CON_GUIDANCE_BUMON %>:	<%'部門 %>
			apGuidanceId = <% = P_CON_GUIDANCE_SHIIRESAKI %>;
			break;
		case <% = P_CON_GUIDANCE_SHIIRESAKI %>:	<%'仕入先 %>
			apGuidanceId = <% = P_CON_GUIDANCE_DAI_BUNRUI %>;
			break;
		case <% = P_CON_GUIDANCE_DAI_BUNRUI %>:	<%'食材大分類 %>
			apGuidanceId = <% = P_CON_GUIDANCE_CHU_BUNRUI %>;
			break;
		case <% = P_CON_GUIDANCE_CHU_BUNRUI %>:	<%'食材中分類 %>
			switch (apGuidanceCmd) {
			case "CmdJyokenRegist":
				apGuidanceId = <% = P_CON_GUIDANCE_FINISH_JYOKEN_REGIST %>;
				break;
			case "CmdPatternRegist":
				apGuidanceId = <% = P_CON_GUIDANCE_FINISH_PATTERN_REGIST %>;
				break;
			case "CmdObPattern":
				apGuidanceId = <% = P_CON_GUIDANCE_FINISH_OB_PATTERN %>;
				break;
			case "CmdHistory":
				apGuidanceId = <% = P_CON_GUIDANCE_FINISH_HISTORY %>;
				break;
			default:
				apGuidanceId = <% = P_CON_GUIDANCE_FINISH_JYOKEN_REGIST %>;
				$("#selGuidanceSelection").html($("#selGuidanceSelection_CmdJyokenRegist").html());
				break;
			}
			break;
		}
	}
	<%'新しいIDがガイダンスセレクトにない場合変更 %>
	if (apGuidanceCmd == "CmdPatternRegist" || apGuidanceCmd == "CmdObPattern") {
		switch (apGuidanceId) {
		case <% = P_CON_GUIDANCE_MENU_GROUP %>:	<%'メニューグループ %>
		case <% = P_CON_GUIDANCE_MENU_GROUP %>:	<%'メニューグループ %>
		case <% = P_CON_GUIDANCE_MENU_BUMON %>:	<%'メニュー部門 %>
		case <% = P_CON_GUIDANCE_MENU_BUNRUI_1 %>:	<%'メニュー分類１ %>
		case <% = P_CON_GUIDANCE_MENU_BUNRUI_2 %>:	<%'メニュー分類２ %>
		case <% = P_CON_GUIDANCE_MENU_CODE %>:	<%'メニューコード %>
		case <% = P_CON_GUIDANCE_MENU_NAME %>:	<%'メニュー名称 %>
		case <% = P_CON_GUIDANCE_RECIPE_UPDATE_DATE %>:	<%'レシピ更新日 %>
		case <% = P_CON_GUIDANCE_MENU_KIKAN %>:	<%'利用可能メニュー %>
		case <% = P_CON_GUIDANCE_TAISHO_KIKAN %>:	<%'実績データ対象期間 %>
		case <% = P_CON_GUIDANCE_BUMON %>:	<%'部門 %>
		case <% = P_CON_GUIDANCE_SHIIRESAKI %>:	<%'仕入先 %>
		case <% = P_CON_GUIDANCE_DAI_BUNRUI %>:	<%'食材大分類 %>
		case <% = P_CON_GUIDANCE_CHU_BUNRUI %>:	<%'食材中分類 %>
			apGuidanceCmd = "Default";
			$("#selGuidanceSelection").html($("#selGuidanceSelection_Default").html());
			break;
		}
	}
	<%'ガイダンスセレクトの選択を変更 %>
	$("#selGuidanceSelection").val(apGuidanceId);
	<%'新しいIDの選択ラベルの色を変更 %>
	switch (apGuidanceId) {
	case <% = P_CON_GUIDANCE_GYOTAI %>:	<%'業態 %>
		switch (xSupportTani) {
		case "<%=P_CON_SUPPORT_TANI_INDIVIDUAL%>":	<%'業態個別 %>
			$("#thSearch_<% = P_CON_GUIDANCE_GYOTAI_INDIVIDUAL %>").addClass("cell_header_select");
			break;
		case "<%=P_CON_SUPPORT_TANI_COMMON%>":	<%'業態共通 %>
			$("#thSearch_<% = P_CON_GUIDANCE_GYOTAI_COMMON %>").addClass("cell_header_select");
			break;
		}
		break;
	case <% = P_CON_GUIDANCE_TENPO %>:	<%'店舗 %>
		switch (xSupportTani) {
		case "<%=P_CON_SUPPORT_TANI_INDIVIDUAL%>":	<%'店舗個別 %>
			$("#thSearch_<% = P_CON_GUIDANCE_TENPO_INDIVIDUAL %>").addClass("cell_header_select");
			break;
		case "<%=P_CON_SUPPORT_TANI_COMMON%>":	<%'店舗共通 %>
			$("#thSearch_<% = P_CON_GUIDANCE_TENPO_COMMON %>").addClass("cell_header_select");
			break;
		}
		break;
	case <% = P_CON_GUIDANCE_HACCHU_BUNRUI %>:	<%'発注分類 %>
		switch (xSupportTani) {
		case "<%=P_CON_SUPPORT_TANI_INDIVIDUAL%>":
			switch (xHacchuBunruiTani) {
			case "<%=P_CON_HACCHU_BUNRUI_TANI_GYOTAI%>":	<%'業態個別 %>
				$("#thSearch_<% = P_CON_GUIDANCE_HACCHU_BUNRUI_GYOTAI_INDIVIDUAL %>").addClass("cell_header_select");
				break;
			case "<%=P_CON_HACCHU_BUNRUI_TANI_TENPO%>":	<%'店舗個別 %>
				$("#thSearch_<% = P_CON_GUIDANCE_HACCHU_BUNRUI_TENPO_INDIVIDUAL %>").addClass("cell_header_select");
				break;
			}
			break;
		case "<%=P_CON_SUPPORT_TANI_COMMON%>":
			switch (xHacchuBunruiTani) {
			case "<%=P_CON_HACCHU_BUNRUI_TANI_GYOTAI%>":	<%'業態共通 %>
				$("#thSearch_<% = P_CON_GUIDANCE_HACCHU_BUNRUI_GYOTAI_COMMON %>").addClass("cell_header_select");
				break;
			case "<%=P_CON_HACCHU_BUNRUI_TANI_TENPO%>":	<%'店舗共通 %>
				$("#thSearch_<% = P_CON_GUIDANCE_HACCHU_BUNRUI_TENPO_COMMON %>").addClass("cell_header_select");
				break;
			}
			break;
		}
		break;
	case <% = P_CON_GUIDANCE_DISPLAY_COUNT %>:	<%'表示件数 %>
		switch (xSupportPattern) {
		case "<%=P_CON_SUPPORT_PATTERN_NYUSHUKKO%>":
		case "<%=P_CON_SUPPORT_PATTERN_NYUSHUKKO_PLUS%>":
			$("#thSearch_<% = P_CON_GUIDANCE_DISPLAY_COUNT_FOR_NYUSHUKKO %>").addClass("cell_header_select");
			break;
		case "<%=P_CON_SUPPORT_PATTERN_RECIPE_SHOKUZAI%>":
			$("#thSearch_<% = P_CON_GUIDANCE_DISPLAY_COUNT_FOR_RECIPE %>").addClass("cell_header_select");
			break;
		}
		break;
	case <% = P_CON_GUIDANCE_SHIIRESAKI %>:	<%'仕入先 %>
		switch (xSupportPattern) {
		case "<%=P_CON_SUPPORT_PATTERN_NYUSHUKKO%>":
		case "<%=P_CON_SUPPORT_PATTERN_NYUSHUKKO_PLUS%>":
			$("#thSearch_<% = P_CON_GUIDANCE_SHIIRESAKI_FOR_NYUSHUKKO %>").addClass("cell_header_select");
			break;
		case "<%=P_CON_SUPPORT_PATTERN_RECIPE_SHOKUZAI%>":
			$("#thSearch_<% = P_CON_GUIDANCE_SHIIRESAKI_FOR_RECIPE %>").addClass("cell_header_select");
			break;
		}
		break;
	default:
		$("#thSearch_" + apGuidanceId).addClass("cell_header_select");
		break;
	}
	<%'新しいIDのガイダンスHTMLの表示 %>
	switch (apGuidanceId) {
	case <% = P_CON_GUIDANCE_SUPPORT_TANI %>:	<%'支援単位 %>
		switch (xHacchuBunruiTani) {
		case "<% = P_CON_HACCHU_BUNRUI_TANI_GYOTAI %>":
			$(".divGuidance_<% = P_CON_GUIDANCE_SUPPORT_TANI_GYOTAI %>").show();
			break;
		case "<% = P_CON_HACCHU_BUNRUI_TANI_TENPO %>":
			$(".divGuidance_<% = P_CON_GUIDANCE_SUPPORT_TANI_TENPO %>").show();
			break;
		}
		break;
	default:
		$(".divGuidance_" + apGuidanceId).show();
		break;
	}
}
// -->
</script>
<%
End Sub
%>

