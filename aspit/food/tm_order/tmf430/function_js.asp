<!-- function_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Common()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Common()
'*  機能概要    : default_js.aspから６画面で共通に使用する関数を分離
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 14.1.28 フジファミリーズ「食材情報検索」対応 by 内田
'************************************************************************
%>
<script type="text/javascript">
<!--

$(function(){
	//---------------------------------------------------
	// タブ押下イベントに処理をバインド
	//---------------------------------------------------
	$("#divTab table.tbl_TabHead").click(function () {
		afChangeTab($(this).attr("id").substring(4));
	});
	afChangeTab("Main");
})
<%
'************************************************************************
'*  JS関数名    : afChangeTab
'*  機能概要    : タブ切り替え
'*  引数        : vToTabKey : 遷移先タブのキー（"Main" or "Use" or "Recipe" or "Haisou"）
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
%>
var apDisplayTab = "Main";
function afChangeTab(vToTabKey) {
	<%' 現在のタブの入力内容チェック %>
	if (!afCheckInputTab(apDisplayTab)) {
		return;
	}
	<%' 指定タブへ移動できるかチェック %>
	if (!afTabMoveCheck(vToTabKey)){
		return;
	}
	<%' タブ間データ移送処理 %>
	asCopyTabData(apDisplayTab, vToTabKey)
	<%' タブ切替処理 %>
	$("#idShokuzaiNamingRule").toggle(vToTabKey == "Main" && $("#hidRegistRule_ShokuzaiNamingRule").val() != "");
	apDisplayTab = vToTabKey;
	$("div.divTabMeisai").hide();
	$("td.cell_tab").removeClass("cell_tab_on, cell_tab_off");
	$("td.cell_tab").addClass("cell_tab_off");
	$("#div" + vToTabKey).show();
	$("#cell" + vToTabKey).removeClass("cell_tab_off");
	$("#cell" + vToTabKey).addClass("cell_tab_on");
}
<%
'************************************************************************
'*  JS関数名    : afCheckInputTab
'*  機能概要    : 指定されたタブの入力内容チェック処理
'*  引数        : vFromTabKey : 遷移元タブのキー（"Main" or "Use" or "Recipe" or "Haisou"）
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
%>
function afCheckInputTab(vFromTabKey){
	return true;
}
<%
'************************************************************************
'*  JS関数名    : afTabMoveCheck
'*  機能概要    : 指定されたタブへ移動するために必要なチェック処理
'*  引数        : vToTabKey : 遷移先タブのキー（"Main" or "Use" or "Recipe" or "Haisou"）
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
%>
function afTabMoveCheck(vToTabKey){
	return true;
}
<%
'************************************************************************
'*  JS関数名    : asCopyTabData
'*  機能概要    : タブ間データ移送処理
'*  引数        : vFromTabKey : 遷移元タブのキー（"Main" or "Use" or "Recipe" or "Haisou"）
'*              : vToTabKey : 遷移先タブのキー（"Main" or "Use" or "Recipe" or "Haisou"）
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
%>
function asCopyTabData(vFromTabKey, vToTabKey){
	if (vToTabKey != "Main") {
		if ($("#txtKigyoShokuzaiCdSuffix").length == 1) {
			$("#lblKigyoShokuzaiCd_" + vToTabKey).text($("#idKigyoShokuzaiCdPrefix").text() + $("#txtKigyoShokuzaiCdSuffix").val());
		}
		$("#lblKigyoShokuzaiName_" + vToTabKey).text($("#txtKigyoShokuzaiName").val());
		$("#lblKigyoShokuzaiKanaName_" + vToTabKey).text($("#txtKigyoShokuzaiKanaName").val());
		if ($("#selHanseihinKubun").length == 1) {
			$("#lblHanseihinKubunName_" + vToTabKey).text($("#selHanseihinKubun option:selected").text());
		}
	}
	if ($("#selTankaTani").length == 1) {
		if (cfNullToDefault($("#selHanseihinKubun").val(), $("#hidHanseihinKubun").val()) == "<% = P_CON_HANSEIHIN_KUBUN_SHOKUZAI %>") {
			$("#lblTankaTani_" + vToTabKey).text($("#selTankaTani option:selected").text());
		} else {
			$("#lblTankaTani_" + vToTabKey).text($("#selHanseihinZaikoTani option:selected").text());
		}
	}
	if (vToTabKey == "Haisou") {
		if (cfNullToDefault($("#selHanseihinKubun").val(), $("#hidHanseihinKubun").val()) == "<% = P_CON_HANSEIHIN_KUBUN_SHOKUZAI %>") {
			if ($("#txtOldHonbuBaika").length > 0) {
				$("#tblHaisou_GenkaRefer").hide();
				$("#tblHaisou_BaikaRefer").show();
				$("#idHaisou_OldHonbuBaika").text($("#txtOldHonbuBaika").val());
				$("#idHaisou_OldTenpoBaika").text($("#idOldTenpoBaikaResult").text());
				$("#idHaisou_NewHonbuBaika").text($("#txtNewHonbuBaika").val());
				$("#idHaisou_NewTenpoBaika").text($("#idNewTenpoBaikaResult").text());
			}
		} else {
			if ($("#txtOldHanseihinGenka").length > 0) {
				$("#tblHaisou_BaikaRefer").hide();
				$("#tblHaisou_GenkaRefer").show();
				$("#idHaisou_OldHanseihinGenka").text($("#txtOldHanseihinGenka").val());
				$("#idHaisou_NewHanseihinGenka").text($("#txtNewHanseihinGenka").val());
			}
		}
	}
}
<%
'--------------------------------------------------
' リセット処理
'--------------------------------------------------
%>
<%
'************************************************************************
'*  JS関数名    : asReset_Main()
'*  機能概要    : 基本情報タブのリセット処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 14. 4.15 商品ｽﾃｰﾀｽ「却下」を考慮、半製品取扱開始日・終了日の項目追加 by 安田
'*              : Rev 14.6.20  「M_食材登録ﾙｰﾙ.商品情報管理更新権限区分」追加対応 by 森川
'*              : Rev 18.7.17  No.18_027 小分け対象区分 追加対応 by 松尾み
'************************************************************************
%>
function asReset_Main() {
	$("#txtKigyoShokuzaiCdSuffix").val("<% = apstrKigyoShokuzaiCdSuffix %>");
	$("#txtShokuzaiOyaCd").val("<% = apstrShokuzaiOyaCd %>");
	$("#txtKigyoShokuzaiName").val("<% = apstrKigyoShokuzaiName %>");
	$("#txtKigyoShokuzaiKanaName").val("<% = apstrKigyoShokuzaiKanaName %>");
	$("#selHanseihinKubun").val("<% = apintHanseihinKubun %>");
	ag_idChuBunruiSelector_SetValue = "<% = apintChuBunruiCd %>";
	ag_idChuBunruiSelector_InitFlag = true;
	$("#idDaiBunruiSelector").val("<% = apintDaiBunruiCd %>");
	$("#idDaiBunruiSelector").change();
	$("#selShiireKubun").val("<% = apintShiireKubun %>");
	$("#selKeihiKubun").val("<% = apintKeihiKubun %>");
	$("input[name=rdoShohinInfoKanri]").val(["<% = apintShohinInfoKanriKubun %>"]);
	$("#selTanabanCd").val("<% = apintTanabanCd %>");
	$("#selShohinKubun").val("<% = apintShohinKubun %>");
	$("#txtJishaKanriKoumoku").val("<% = apstrJishaKanriKoumoku %>");
	$("input[name=rdoLossKanriTaishoKubun]").val(["<% = apintLossKanriTaishoKubun %>"]);
	$("input[name=rdoKowakeTaishoKubun]").val(["<% = apintKowakeTaishoKubun %>"]);
	
	<% If aplngShiiresakiCd = 0 Then %>
	$("#selShiiresakiCd").val($("#selShiiresakiCd option:first").val());
	<% Else %>
	$("#selShiiresakiCd").val("<% = aplngShiiresakiCd %>");
	<% End If %>
	$("#txtGyoshaShokuzaiCd").val("<% = apstrGyoshaShokuzaiCd %>");
	$("#txtGyoshaShokuzaiName").val("<% = apstrGyoshaShokuzaiName %>");
	$("#txtGyoshaShokuzaiKanaName").val("<% = apstrGyoshaShokuzaiKanaName %>");
	$("#txtKikakuName").val("<% = apstrKikakuName %>");
	$("#txtKikakuKanaName").val("<% = apstrKikakuKanaName %>");
	$("#selHaisouPatternCd").val("<% = apintHaisouPatternCd %>");
	$("#hidOptionalHaisouPattern").val("<% = apstrOptionalHaisouPattern %>");
	$("#idOptionalHaisouPattern").text("<% = apstrOptionalHaisouPatternName %>");
	$("#txtUsableDateFrom_Y").val("<% = cfYear(afFormatDateString(apstrUsableDateFrom)) %>");
	$("#selUsableDateFrom_M").val("<% = cfMonth(afFormatDateString(apstrUsableDateFrom)) %>");
	$("#selUsableDateFrom_D").val("<% = cfDay(afFormatDateString(apstrUsableDateFrom)) %>");
	$("#txtUsableDateTo_Y").val("<% = cfYear(afFormatDateString(apstrUsableDateTo)) %>");
	$("#selUsableDateTo_M").val("<% = cfMonth(afFormatDateString(apstrUsableDateTo)) %>");
	$("#selUsableDateTo_D").val("<% = cfDay(afFormatDateString(apstrUsableDateTo)) %>");
	$("#hidEnableTanka_2").val("<% = cfIIf(apblnEnableTanka_2, 1, 0) %>");
	$("#hidEnableTanka_3").val("<% = cfIIf(apblnEnableTanka_3, 1, 0) %>");
	<%
	'if ($("img.img_button[name='imgModifyData']").css("visibility") == "visible") {
	'	$("#Edit_Header").show();
	'	$("#Reflect_Header").hide();
	'	$("tr.Edit_Baika").hide();
	'	$("#imgEditTanka").show();
	'}
	%>
	$("#hidReflectTanka").val("<% = cfIIf(apblnReflectTanka, 1, 0) %>");
	$("#hidReflectTanka_2").val("<% = cfIIf(apblnReflectTanka_2, 1, 0) %>");
	$("#hidReflectTanka_3").val("<% = cfIIf(apblnReflectTanka_3, 1, 0) %>");
	$("#txtOldHonbuBaika").val("<% = afFormatDecimal(apcurOldHonbuBaika, 2) %>");
	$("#txtOldHonbuBaika_2").val("<% = afFormatDecimal(apcurOldHonbuBaika_2, 2) %>");
	$("#txtOldHonbuBaika_3").val("<% = afFormatDecimal(apcurOldHonbuBaika_3, 2) %>");
	$("#txtNewHonbuBaika").val("<% = afFormatDecimal(apcurNewHonbuBaika, 2) %>");
	$("#txtNewHonbuBaika_2").val("<% = afFormatDecimal(apcurNewHonbuBaika_2, 2) %>");
	$("#txtNewHonbuBaika_3").val("<% = afFormatDecimal(apcurNewHonbuBaika_3, 2) %>");
	$("#txtOldTenpoBaika").val("<% = afFormatDecimal(apcurOldTenpoBaika, 2) %>");
	$("#txtOldTenpoBaika_2").val("<% = afFormatDecimal(apcurOldTenpoBaika_2, 2) %>");
	$("#txtOldTenpoBaika_3").val("<% = afFormatDecimal(apcurOldTenpoBaika_3, 2) %>");
	$("#txtNewTenpoBaika").val("<% = afFormatDecimal(apcurNewTenpoBaika, 2) %>");
	$("#txtNewTenpoBaika_2").val("<% = afFormatDecimal(apcurNewTenpoBaika_2, 2) %>");
	$("#txtNewTenpoBaika_3").val("<% = afFormatDecimal(apcurNewTenpoBaika_3, 2) %>");
	$("#selOldTenpoTankaTekiyouKubun").val("<% = apintOldTenpoTankaTekiyouKubun %>");
	$("#selOldTenpoTankaTekiyouKubun_2").val("<% = apintOldTenpoTankaTekiyouKubun_2 %>");
	$("#selOldTenpoTankaTekiyouKubun_3").val("<% = apintOldTenpoTankaTekiyouKubun_3 %>");
	$("#selNewTenpoTankaTekiyouKubun").val("<% = apintNewTenpoTankaTekiyouKubun %>");
	$("#selNewTenpoTankaTekiyouKubun_2").val("<% = apintNewTenpoTankaTekiyouKubun_2 %>");
	$("#selNewTenpoTankaTekiyouKubun_3").val("<% = apintNewTenpoTankaTekiyouKubun_3 %>");
	$("#txtNewTankaBeginDate_Y").val("<% = cfYear(afFormatDateString(apstrNewTankaBeginDate)) %>");
	$("#selNewTankaBeginDate_M").val("<% = cfMonth(afFormatDateString(apstrNewTankaBeginDate)) %>");
	$("#selNewTankaBeginDate_D").val("<% = cfDay(afFormatDateString(apstrNewTankaBeginDate)) %>");
	$("#idAreaOldHonbuBaika_ReadOnly").html(cfNumericToCommaString($("#hidOldHonbuBaika").val(), 2));
	$("#idAreaOldTenpoBaika_ReadOnly").html(afGetTenpoBaikaReadOnlyById("hidOldHonbuBaika", "hidOldTenpoBaika", "hidOldTenpoTankaTekiyouKubun"));
	$("#idAreaNewTankaBeginDate_ReadOnly").html($("#hidNewTankaBeginDate").val());
	$("#idAreaNewHonbuBaika_ReadOnly").html(cfNumericToCommaString($("#hidNewHonbuBaika").val(), 2));
	$("#idAreaNewTenpoBaika_ReadOnly").html(afGetTenpoBaikaReadOnlyById("hidNewHonbuBaika", "hidNewTenpoBaika", "hidNewTenpoTankaTekiyouKubun"));
	$("#idAreaOldHonbuBaika_2_ReadOnly").html(cfNumericToCommaString($("#hidOldHonbuBaika_2").val(), 2));
	$("#idAreaOldTenpoBaika_2_ReadOnly").html(afGetTenpoBaikaReadOnlyById("hidOldHonbuBaika_2", "hidOldTenpoBaika_2", "hidOldTenpoTankaTekiyouKubun_2"));
	$("#idAreaNewHonbuBaika_2_ReadOnly").html(cfNumericToCommaString($("#hidNewHonbuBaika_2").val(), 2));
	$("#idAreaNewTenpoBaika_2_ReadOnly").html(afGetTenpoBaikaReadOnlyById("hidNewHonbuBaika_2", "hidNewTenpoBaika_2", "hidNewTenpoTankaTekiyouKubun_2"));
	$("#idAreaOldHonbuBaika_3_ReadOnly").html(cfNumericToCommaString($("#hidOldHonbuBaika_3").val(), 2));
	$("#idAreaOldTenpoBaika_3_ReadOnly").html(afGetTenpoBaikaReadOnlyById("hidOldHonbuBaika_3", "hidOldTenpoBaika_3", "hidOldTenpoTankaTekiyouKubun_3"));
	$("#idAreaNewHonbuBaika_3_ReadOnly").html(cfNumericToCommaString($("#hidNewHonbuBaika_3").val(), 2));
	$("#idAreaNewTenpoBaika_3_ReadOnly").html(afGetTenpoBaikaReadOnlyById("hidNewHonbuBaika_3", "hidNewTenpoBaika_3", "hidNewTenpoTankaTekiyouKubun_3"));
	$("#idPrevOldHonbuBaika").text(cfNumericToCommaString($("#hidPrevOldHonbuBaika").val(), 2));
	$("#idPrevOldTenpoBaika").text(cfNumericToCommaString($("#hidPrevOldTenpoBaika").val(), 2));
	$("#idPrevNewTankaBeginDate").text($("#hidPrevNewTankaBeginDate").val());
	$("#idPrevNewHonbuBaika").text(cfNumericToCommaString($("#hidPrevNewHonbuBaika").val(), 2));
	$("#idPrevNewTenpoBaika").text(cfNumericToCommaString($("#hidPrevNewTenpoBaika").val(), 2));
	$("#idPrevOldHonbuBaika_2").text(cfNumericToCommaString($("#hidPrevOldHonbuBaika_2").val(), 2));
	$("#idPrevOldTenpoBaika_2").text(cfNumericToCommaString($("#hidPrevOldTenpoBaika_2").val(), 2));
	$("#idPrevNewHonbuBaika_2").text(cfNumericToCommaString($("#hidPrevNewHonbuBaika_2").val(), 2));
	$("#idPrevNewTenpoBaika_2").text(cfNumericToCommaString($("#hidPrevNewTenpoBaika_2").val(), 2));
	$("#idPrevOldHonbuBaika_3").text(cfNumericToCommaString($("#hidPrevOldHonbuBaika_3").val(), 2));
	$("#idPrevOldTenpoBaika_3").text(cfNumericToCommaString($("#hidPrevOldTenpoBaika_3").val(), 2));
	$("#idPrevNewHonbuBaika_3").text(cfNumericToCommaString($("#hidPrevNewHonbuBaika_3").val(), 2));
	$("#idPrevNewTenpoBaika_3").text(cfNumericToCommaString($("#hidPrevNewTenpoBaika_3").val(), 2));
	$("#txtEdit_NewTankaBeginDate_Y").val("");
	$("#selEdit_NewTankaBeginDate_M").val("");
	$("#selEdit_NewTankaBeginDate_D").val("");
	$("#txtEdit_NewHonbuBaika").val("");
	$("#txtEdit_NewTenpoBaika").val("");
	$("#selEdit_NewTenpoTankaTekiyouKubun").val(<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU %>);
	$("#txtEdit_NewHonbuBaika_2").val("");
	$("#txtEdit_NewTenpoBaika_2").val("");
	$("#selEdit_NewTenpoTankaTekiyouKubun_2").val(<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU %>);
	$("#txtEdit_NewHonbuBaika_3").val("");
	$("#txtEdit_NewTenpoBaika_3").val("");
	$("#selEdit_NewTenpoTankaTekiyouKubun_3").val(<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU %>);
	$("#selHacchuTani").val("<% = apintHacchuTani %>");
	$("#selHacchuTani_2").val("<% = apintHacchuTani_2 %>");
	$("#selHacchuTani_3").val("<% = apintHacchuTani_3 %>");
	$("#txtHacchuIrisu").val("<% = afFormatDecimal(apcurHacchuIrisu, 3) %>");
	$("#txtHacchuIrisu_2").val("<% = afFormatDecimal(apcurHacchuIrisu_2, 3) %>");
	$("#txtHacchuIrisu_3").val("<% = afFormatDecimal(apcurHacchuIrisu_3, 3) %>");
	$("#txtShokuzaiBikou").val("<% = afConvertTextForJavaScript(apstrShokuzaiBikou) %>");
	$("#txtShokuzaiBikou_2").val("<% = afConvertTextForJavaScript(apstrShokuzaiBikou_2) %>");
	$("#txtShokuzaiBikou_3").val("<% = afConvertTextForJavaScript(apstrShokuzaiBikou_3) %>");
	$("#selTankaTani").val("<% = apintTankaTani %>");
	$("input[name=rdoDecimalHacchu]").val(["<% = apintDecimalHacchu %>"]);
	$("#selTaxKubun").val("<% = apintTaxKubun %>");
	$("#selHacchuKubun").val("<% = apintHacchuKubun %>");
	$("#selButsuryuKubun").val("<% = apintButsuryuKubun %>");
	$("#selShokuchiKubun").val("<% = apintShokuchiKubun %>");
	$("#selShokuchiKubun").change();
	$("#selSoubahinKubun").val("<% = apintSoubahinKubun %>");
	$("#txtNewHanseihinBeginDate_Y").val("<% = cfYear(afFormatDateString(apstrNewHanseihinBeginDate)) %>");
	$("#selNewHanseihinBeginDate_M").val("<% = cfMonth(afFormatDateString(apstrNewHanseihinBeginDate)) %>");
	$("#selNewHanseihinBeginDate_D").val("<% = cfDay(afFormatDateString(apstrNewHanseihinBeginDate)) %>");
	$("#txtHanseihinUsableBeginDateFrom_Y").val("<% = cfYear(afFormatDateString(apstrHanseihinUsableBeginDateFrom)) %>");
	$("#selHanseihinUsableBeginDateFrom_M").val("<% = cfMonth(afFormatDateString(apstrHanseihinUsableBeginDateFrom)) %>");
	$("#selHanseihinUsableBeginDateFrom_D").val("<% = cfDay(afFormatDateString(apstrHanseihinUsableBeginDateFrom)) %>");
	$("#txtHanseihinUsableBeginDateTo_Y").val("<% = cfYear(afFormatDateString(apstrHanseihinUsableBeginDateTo)) %>");
	$("#selHanseihinUsableBeginDateTo_M").val("<% = cfMonth(afFormatDateString(apstrHanseihinUsableBeginDateTo)) %>");
	$("#selHanseihinUsableBeginDateTo_D").val("<% = cfDay(afFormatDateString(apstrHanseihinUsableBeginDateTo)) %>");
	$("#txtOldHanseihinGenka").val("<% = afFormatDecimal(apcurOldHanseihinGenka, 2) %>");
	$("#txtNewHanseihinGenka").val("<% = afFormatDecimal(apcurNewHanseihinGenka, 2) %>");
	$("#selHanseihinZaikoTani").val("<% = apintHonbuZaikoTani %>");
}
<%
'************************************************************************
'*  JS関数名    : asClear_UseTab()
'*  機能概要    : 食材使用設定情報タブのクリア処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
%>
function asClear_UseTab() {
	var xValue = csGetCookie("DisplayCount");
	if (xValue == "" || xValue == "undefined") {
		xValue = "<% = apintMaxCount %>";
	}
	$("#selDisplayCount").val(xValue);
	$("input[name=rdoShokuzaiUseSelect]").val(["<% = P_CON_SHOKUZAI_USE_SELECT_ALL %>"]);
	$("#txtUseTab_Meisai_CodeFrom").val("");
	$("#txtUseTab_Meisai_CodeTo").val("");
	$("#txtUseTab_Meisai_CodeTo").attr("disabled", "disabled").addClass("txtDisabled");
	$("input[name=txtUseTab_Meisai_CodeMethod]").val(["<% = P_CON_CODE_METHOD_VALUE %>"]);
	$("#txtUseTab_Meisai_Name").val("");
	$("input[name=rdoUseTab_Meisai_Method]").val(["<% = P_CON_NAME_METHOD_FUZZY_SEARCH %>"]);
}
<%
'************************************************************************
'*  JS関数名    : asReset_Recipe()
'*  機能概要    : レシピ情報タブのリセット処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
%>
function asReset_Recipe() {
	$("#selChouriTani").val("<% = apintChouriTani %>");
	$("#txtChouriRate").val("<% = afFormatDecimal(apcurChouriRate, 3) %>");
	$("#txtHaikiRate").val("<% = afFormatDecimal(apcurHaikiRate, 1) %>");
}
<%
'************************************************************************
'*  JS関数名    : asReset_Haisou()
'*  機能概要    : 配送部門情報タブのリセット処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
%>
function asReset_Haisou() {
	$("#selHaisouBumon").val("<% = apintHaisouBumonIdx %>");
	$("#selHonbuHaisouPatternCd").val("<% = apintHonbuHaisouPatternCd %>");
	$("#hidHonbuOptionalHaisouPattern").val("<% = apstrHonbuOptionalHaisouPattern %>");
	$("#idHonbuOptionalHaisouPattern").text("<% = apstrHonbuOptionalHaisouPatternName %>");
	$("#selHonbuHacchuTani").val("<% = apintHonbuHacchuTani %>");
	$("#txtHonbuHacchuIrisu").val("<% = afFormatDecimal(apcurHonbuHacchuIrisu, 3) %>");
	$("#selHonbuZaikoTani").val("<% = apintHonbuZaikoTani %>");
	$("#txtNewFurikaeTankaBeginDate_Y").val("<% = cfYear(afFormatDateString(apstrNewFurikaeTankaBeginDate)) %>");
	$("#selNewFurikaeTankaBeginDate_M").val("<% = cfMonth(afFormatDateString(apstrNewFurikaeTankaBeginDate)) %>");
	$("#selNewFurikaeTankaBeginDate_D").val("<% = cfDay(afFormatDateString(apstrNewFurikaeTankaBeginDate)) %>");
	$("#txtOldFurikaeTanka").val("<% = afFormatDecimal(apcurOldFurikaeTanka, 2) %>");
	$("#txtNewFurikaeTanka").val("<% = afFormatDecimal(apcurNewFurikaeTanka, 2) %>");
	$("#selOldFurikaeTankaTekiyouKubun").val("<% = apintOldFurikaeTankaTekiyouKubun %>");
	$("#selNewFurikaeTankaTekiyouKubun").val("<% = apintNewFurikaeTankaTekiyouKubun %>");
	asChangeHaisouBumon();
	asCalculateBaika("OldFurikaeTanka");
	asCalculateBaika("NewFurikaeTanka");
	asChangeNewFurikaeTankaBeginDate();
}
<%
'--------------------------------------------------
' 基本情報タブ
'--------------------------------------------------
%>

<%
'************************************************************************
'*  JS関数名    : asOverWriteTenpoTanka()
'*  機能概要    : 店舗単価上書き処理
'*  引数        : vObj : アクション起点オブジェクト
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
%>
function asOverWriteTenpoTanka(vObj) {
	var xIdTenpoBaika;
	var xIdTekiyouKubun;
	switch (vObj.id) {
	case "txtOldHonbuBaika":
		xIdTenpoBaika = "txtOldTenpoBaika";
		xIdTekiyouKubun = "selOldTenpoTankaTekiyouKubun";
		break;
	case "txtOldHonbuBaika_2":
		xIdTenpoBaika = "txtOldTenpoBaika_2";
		xIdTekiyouKubun = "selOldTenpoTankaTekiyouKubun_2";
		break;
	case "txtOldHonbuBaika_3":
		xIdTenpoBaika = "txtOldTenpoBaika_3";
		xIdTekiyouKubun = "selOldTenpoTankaTekiyouKubun_3";
		break;
	case "txtNewHonbuBaika":
		xIdTenpoBaika = "txtNewTenpoBaika";
		xIdTekiyouKubun = "selNewTenpoTankaTekiyouKubun";
		break;
	case "txtNewHonbuBaika_2":
		xIdTenpoBaika = "txtNewTenpoBaika_2";
		xIdTekiyouKubun = "selNewTenpoTankaTekiyouKubun_2";
		break;
	case "txtNewHonbuBaika_3":
		xIdTenpoBaika = "txtNewTenpoBaika_3";
		xIdTekiyouKubun = "selNewTenpoTankaTekiyouKubun_3";
		break;
	}
	if ($("#hidForceReflectTenpoTankaKubun").val() == "1") {
		$("#" + xIdTenpoBaika).val(vObj.value);
		$("#" + xIdTekiyouKubun).val("<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU %>");
	} else {
		if ($("#" + xIdTekiyouKubun).val() == "<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU %>") {
			if ($("#" + xIdTenpoBaika).val() == "" || $("#" + xIdTenpoBaika).val() - 0 == 0) {
				$("#" + xIdTenpoBaika).val(vObj.value);
			}
		}
	}
}
<%
'************************************************************************
'*  JS関数名    : asEditTanka()
'*  機能概要    : 編集用表示
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
%>
function asEditTanka() {
	$("#Edit_Header").hide();
	$("#Reflect_Header").show();
	$("tr.Edit_Baika").show();
	$("#imgEditTanka").hide();
}
<%
'************************************************************************
'*  JS関数名    : asModifyData()
'*  機能概要    : データ修正
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
%>
function asModifyData() {
	$("img.img_button[name='imgModifyData']").css("visibility", "hidden");
	$("tr.Edit_Baika").hide();
	$("#Edit_Header").hide();
	$("#Reflect_Header").hide();
	$("#idAreaOldHonbuBaika_ReadOnly").hide();
	$("#idAreaOldTenpoBaika_ReadOnly").hide();
	$("#idAreaNewTankaBeginDate_ReadOnly").hide();
	$("#idAreaNewHonbuBaika_ReadOnly").hide();
	$("#idAreaNewTenpoBaika_ReadOnly").hide();
	$("#idAreaHacchuTani_ReadOnly").hide();
	$("#idAreaHacchuIrisu_ReadOnly").hide();
	$("#idAreaShokuzaiBikou_ReadOnly").hide();
	$("#idAreaOldHonbuBaika_2_ReadOnly").hide();
	$("#idAreaOldTenpoBaika_2_ReadOnly").hide();
	$("#idAreaNewHonbuBaika_2_ReadOnly").hide();
	$("#idAreaNewTenpoBaika_2_ReadOnly").hide();
	$("#idAreaHacchuTani_2_ReadOnly").hide();
	$("#idAreaHacchuIrisu_2_ReadOnly").hide();
	$("#idAreaShokuzaiBikou_2_ReadOnly").hide();
	$("#idAreaOldHonbuBaika_3_ReadOnly").hide();
	$("#idAreaOldTenpoBaika_3_ReadOnly").hide();
	$("#idAreaNewHonbuBaika_3_ReadOnly").hide();
	$("#idAreaNewTenpoBaika_3_ReadOnly").hide();
	$("#idAreaHacchuTani_3_ReadOnly").hide();
	$("#idAreaHacchuIrisu_3_ReadOnly").hide();
	$("#idAreaShokuzaiBikou_3_ReadOnly").hide();
	$("#idAreaHonbuHacchuTani_ReadOnly").hide();
	$("#idAreaHonbuHacchuIrisu_ReadOnly").hide();
	$("#idAreaTankaTani_ReadOnly").hide();
	$("#idAreaDecimalHacchu_ReadOnly").hide();
	$("#idAreaTaxKubun_ReadOnly").hide();
	$("#idAreaHacchuKubun_ReadOnly").hide();
	$("#idAreaButsuryuKubun_ReadOnly").hide();
	$("#idAreaShokuchiKubun_ReadOnly").hide();
	$("#idAreaSoubahinKubun_ReadOnly").hide();
	$("#idAreaOldHonbuBaika_Editable").show();
	$("#idAreaOldTenpoBaika_Editable").show();
	$("#idAreaNewTankaBeginDate_Editable").show();
	$("#idAreaNewHonbuBaika_Editable").show();
	$("#idAreaNewTenpoBaika_Editable").show();
	$("#idAreaHacchuTani_Editable").show();
	$("#idAreaHacchuIrisu_Editable").show();
	$("#idAreaShokuzaiBikou_Editable").show();
	$("#idAreaOldHonbuBaika_2_Editable").show();
	$("#idAreaOldTenpoBaika_2_Editable").show();
	$("#idAreaNewHonbuBaika_2_Editable").show();
	$("#idAreaNewTenpoBaika_2_Editable").show();
	$("#idAreaHacchuTani_2_Editable").show();
	$("#idAreaHacchuIrisu_2_Editable").show();
	$("#idAreaShokuzaiBikou_2_Editable").show();
	$("#idAreaOldHonbuBaika_3_Editable").show();
	$("#idAreaOldTenpoBaika_3_Editable").show();
	$("#idAreaNewHonbuBaika_3_Editable").show();
	$("#idAreaNewTenpoBaika_3_Editable").show();
	$("#idAreaHacchuTani_3_Editable").show();
	$("#idAreaHacchuIrisu_3_Editable").show();
	$("#idAreaShokuzaiBikou_3_Editable").show();
	$("#idAreaTankaTani_Editable").show();
	$("#idAreaDecimalHacchu_Editable").show();
	$("#idAreaTaxKubun_Editable").show();
	$("#idAreaHacchuKubun_Editable").show();
	$("#idAreaButsuryuKubun_Editable").show();
	$("#idAreaShokuchiKubun_Editable").show();
	$("#idAreaSoubahinKubun_Editable").show();
	<%'フラグ立てる%>
	$("#hidModifyData").val("1");
}
<%
'************************************************************************
'*  JS関数名    : asReflectTanka()
'*  機能概要    : 単価変更反映処理
'*  引数        : vName : ボタン名称（"imgReflectTanka" or "imgReflectTanka_1" or "imgReflectTanka_2" or "imgReflectTanka_3"）
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
%>
function asReflectTanka(vName) {
	var xSuf;
	switch (vName) {
	case "imgReflectTanka":
	case "imgReflectTanka_1":
		xSuf = ""
		break;
	case "imgReflectTanka_2":
		xSuf = "_2"
		break;
	case "imgReflectTanka_3":
		xSuf = "_3"
		break;
	}
	<%'入力チェック%>
	if (!afValidate_Action_ByKey("Edit_NewTankaBeginDate")) { return; }
	if (!afValidate_Action_ByKey("Edit_NewHonbuBaika" + xSuf)) { return; }
	if (!afValidate_Action_ByKey("Edit_NewTenpoBaika" + xSuf)) { return; }
	
	if ($("#hidReflectTanka" + xSuf).val() == "0") {
		<%'前回～～に設定・・・しない
		'$("#idPrevOldHonbuBaika" + xSuf).text(cfNumericToCommaString($("#hidCurrent_OldHonbuBaika" + xSuf).val(), 2));
		'$("#idPrevOldTenpoBaika" + xSuf).text(afCulculateTankaTekiyou("hidCurrent_OldHonbuBaika" + xSuf, "hidCurrent_OldTenpoBaika" + xSuf, "hidCurrent_OldTenpoTankaTekiyouKubun" + xSuf));
		'$("#idPrevNewTankaBeginDate").text($("#hidCurrent_NewTankaBeginDate").val());
		'$("#idPrevNewHonbuBaika" + xSuf).text(cfNumericToCommaString($("#hidCurrent_NewHonbuBaika" + xSuf).val(), 2));
		'$("#idPrevNewTenpoBaika" + xSuf).text(afCulculateTankaTekiyou("hidCurrent_NewHonbuBaika" + xSuf, "hidCurrent_NewTenpoBaika" + xSuf, "hidCurrent_NewTenpoTankaTekiyouKubun" + xSuf));
		'%>
		
		<%'～～旧売価に設定%>
		if ($("#hidExistNewForReflect").val() == "1") {
			$("#txtOldHonbuBaika" + xSuf).val($("#txtNewHonbuBaika" + xSuf).val());
			$("#txtOldTenpoBaika" + xSuf).val($("#txtNewTenpoBaika" + xSuf).val());
			$("#selOldTenpoTankaTekiyouKubun" + xSuf).val($("#selNewTenpoTankaTekiyouKubun" + xSuf).val());
			$("#idAreaOldHonbuBaika" + xSuf + "_ReadOnly").html($("#idAreaNewHonbuBaika" + xSuf + "_ReadOnly").html());
			$("#idAreaOldTenpoBaika" + xSuf + "_ReadOnly").html($("#idAreaNewTenpoBaika" + xSuf + "_ReadOnly").html());
		}
	}
	
	<%'～～新売価に設定%>
	$("#txtNewTankaBeginDate_Y").val($("#txtEdit_NewTankaBeginDate_Y").val());
	$("#selNewTankaBeginDate_M").val($("#selEdit_NewTankaBeginDate_M").val());
	$("#selNewTankaBeginDate_D").val($("#selEdit_NewTankaBeginDate_D").val());
	$("#txtNewHonbuBaika" + xSuf).val($("#txtEdit_NewHonbuBaika" + xSuf).val());
	$("#txtNewTenpoBaika" + xSuf).val($("#txtEdit_NewTenpoBaika" + xSuf).val());
	$("#selNewTenpoTankaTekiyouKubun" + xSuf).val($("#selEdit_NewTenpoTankaTekiyouKubun" + xSuf).val());
	$("#idAreaNewTankaBeginDate_ReadOnly").html(afGetDateByKey("Edit_NewTankaBeginDate"));
	$("#idAreaNewHonbuBaika" + xSuf + "_ReadOnly").html(cfNumericToCommaString($("#txtEdit_NewHonbuBaika" + xSuf).val() - 0, 2));
	$("#idAreaNewTenpoBaika" + xSuf + "_ReadOnly").html(afGetTenpoBaikaReadOnlyById("txtEdit_NewHonbuBaika" + xSuf, "txtEdit_NewTenpoBaika" + xSuf, "selEdit_NewTenpoTankaTekiyouKubun" + xSuf));
	
	<%'フラグ立てる%>
	$("#hidReflectTanka" + xSuf).val("1");
	
	<%'再初期化%>
	$("#txtEdit_NewHonbuBaika" + xSuf).val("");
	$("#txtEdit_NewTenpoBaika" + xSuf).val("");
	$("#selEdit_NewTenpoTankaTekiyouKubun" + xSuf).val(<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU %>);
	asCalculateBaika();
	asChangeWeekDayName("NewTankaBeginDate")
	asChangeWeekDayName("Edit_NewTankaBeginDate");
}
function afGetDateByKey(vKey) {
	return $("#txt" + vKey + "_Y").val() + "/" + $("#sel" + vKey + "_M").val() + "/" + $("#sel" + vKey + "_D").val();
}
function afGetTenpoBaikaReadOnlyById(vIdHonbu, vIdKeyTenpo, vIdTekiyou) {
	var xTenpoBaika = cfNumericToCommaString($("#" + vIdKeyTenpo).val() - 0, 2)
	var xTenpoBaikaResult = afCulculateTankaTekiyou(vIdHonbu, vIdKeyTenpo, vIdTekiyou);
	var xTankaTekiyouKubunName;
	switch ($("#" + vIdTekiyou).val() - 0) {
	case <% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_UP_RATE %>:
		xTankaTekiyouKubunName = "<% = afGetTenpoTankaTekiyouKubunName(P_CON_TENPO_TANKA_TEKIYOU_KUBUN_UP_RATE) %>";
		break;
	case <% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_UP_GAKU %>:
		xTankaTekiyouKubunName = "<% = afGetTenpoTankaTekiyouKubunName(P_CON_TENPO_TANKA_TEKIYOU_KUBUN_UP_GAKU) %>";
		break;
	case <% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU %>:
		xTankaTekiyouKubunName = "<% = afGetTenpoTankaTekiyouKubunName(P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU) %>";
		break;
	}
	return xTenpoBaika + "（" + xTenpoBaikaResult + "）<br />（" + xTankaTekiyouKubunName + "）";
}
<%
'************************************************************************
'*  JS関数名    : asCalculateBaika()
'*  機能概要    : 売価計算
'*  引数        : vKey : 項目指定用キー
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
%>
function asCalculateBaika(vKey) {
	if ((vKey == undefined) || (vKey == "OldHonbuBaika") || (vKey == "OldTenpoBaika") || (vKey == "OldTenpoTankaTekiyouKubun")) {
		$("#idOldTenpoBaikaResult").text(afCulculateTankaTekiyou("txtOldHonbuBaika", "txtOldTenpoBaika", "selOldTenpoTankaTekiyouKubun"));
	}
	if ((vKey == undefined) || (vKey == "OldHonbuBaika_2") || (vKey == "OldTenpoBaika_2") || (vKey == "OldTenpoTankaTekiyouKubun_2")) {
		$("#idOldTenpoBaikaResult_2").text(afCulculateTankaTekiyou("txtOldHonbuBaika_2", "txtOldTenpoBaika_2", "selOldTenpoTankaTekiyouKubun_2"));
	}
	if ((vKey == undefined) || (vKey == "OldHonbuBaika_3") || (vKey == "OldTenpoBaika_3") || (vKey == "OldTenpoTankaTekiyouKubun_3")) {
		$("#idOldTenpoBaikaResult_3").text(afCulculateTankaTekiyou("txtOldHonbuBaika_3", "txtOldTenpoBaika_3", "selOldTenpoTankaTekiyouKubun_3"));
	}
	
	if ((vKey == undefined) || (vKey == "NewHonbuBaika") || (vKey == "NewTenpoBaika") || (vKey == "NewTenpoTankaTekiyouKubun")) {
		$("#idNewTenpoBaikaResult").text(afCulculateTankaTekiyou("txtNewHonbuBaika", "txtNewTenpoBaika", "selNewTenpoTankaTekiyouKubun"));
	}
	if ((vKey == undefined) || (vKey == "NewHonbuBaika_2") || (vKey == "NewTenpoBaika_2") || (vKey == "NewTenpoTankaTekiyouKubun_2")) {
		$("#idNewTenpoBaikaResult_2").text(afCulculateTankaTekiyou("txtNewHonbuBaika_2", "txtNewTenpoBaika_2", "selNewTenpoTankaTekiyouKubun_2"));
	}
	if ((vKey == undefined) || (vKey == "NewHonbuBaika_3") || (vKey == "NewTenpoBaika_3") || (vKey == "NewTenpoTankaTekiyouKubun_3")) {
		$("#idNewTenpoBaikaResult_3").text(afCulculateTankaTekiyou("txtNewHonbuBaika_3", "txtNewTenpoBaika_3", "selNewTenpoTankaTekiyouKubun_3"));
	}
	
	if ((vKey == undefined) || (vKey == "Edit_NewHonbuBaika") || (vKey == "Edit_NewTenpoBaika")) {
		$("#idEdit_NewTenpoBaikaResult").text(afCulculateTankaTekiyou("txtEdit_NewHonbuBaika", "txtEdit_NewTenpoBaika", "selEdit_NewTenpoTankaTekiyouKubun"));
	}
	if ((vKey == undefined) || (vKey == "Edit_NewHonbuBaika_2") || (vKey == "Edit_NewTenpoBaika_2")) {
		$("#idEdit_NewTenpoBaikaResult_2").text(afCulculateTankaTekiyou("txtEdit_NewHonbuBaika_2", "txtEdit_NewTenpoBaika_2", "selEdit_NewTenpoTankaTekiyouKubun_2"));
	}
	if ((vKey == undefined) || (vKey == "Edit_NewHonbuBaika_3") || (vKey == "Edit_NewTenpoBaika_3")) {
		$("#idEdit_NewTenpoBaikaResult_3").text(afCulculateTankaTekiyou("txtEdit_NewHonbuBaika_3", "txtEdit_NewTenpoBaika_3", "selEdit_NewTenpoTankaTekiyouKubun_3"));
	}
	
	if ((vKey == undefined) || (vKey == "OldHonbuBaika") || (vKey == "OldHanseihinGenka") || (vKey == "OldFurikaeTanka") || (vKey == "OldFurikaeTankaTekiyouKubun")) {
		if (cfNullToDefault($("#selHanseihinKubun").val(), $("#hidHanseihinKubun").val()) == "<% = P_CON_HANSEIHIN_KUBUN_SHOKUZAI %>") {
		} else {
		}
	}
	if ((vKey == undefined) || (vKey == "NewHonbuBaika") || (vKey == "NewHanseihinGenka") || (vKey == "NewFurikaeTanka") || (vKey == "NewFurikaeTankaTekiyouKubun")) {
		if (cfNullToDefault($("#selHanseihinKubun").val(), $("#hidHanseihinKubun").val()) == "<% = P_CON_HANSEIHIN_KUBUN_SHOKUZAI %>") {
		} else {
		}
	}
}
<%
'************************************************************************
'*  JS関数名    : afCulculateTankaTekiyou()
'*  機能概要    : 金額計算処理
'*  引数        : vIdBaseKingaku       : 基準金額項目のID
'*              : vIdValue             : 指定値項目のID
'*              : vIdTankaTekiyouKubun : 単価適用区分項目のID
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
%>
function afCulculateTankaTekiyou(vIdBaseKingaku, vIdValue, vIdTankaTekiyouKubun) {
	var xBaseKingaku = $("#" + vIdBaseKingaku).val() - 0;
	var xValue = $("#" + vIdValue).val() - 0;
	var xTankaTekiyouKubun = $("#" + vIdTankaTekiyouKubun).val() - 0;
	return afCulculateTankaTekiyouValue(xBaseKingaku, xValue, xTankaTekiyouKubun);
}
function afCulculateTankaTekiyouValue(xBaseKingaku, xValue, xTankaTekiyouKubun) {
	var xKingaku = 0;
	switch(xTankaTekiyouKubun) {
	case <% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_UP_RATE %>:
		xKingaku = xBaseKingaku * (100 + xValue) / 100;
		break;
	case <% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_UP_GAKU %>:
		xKingaku = xBaseKingaku + xValue;
		break;
	case <% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU %>:
		xKingaku = xValue;
		break;
	}
	var xResult = cfNumericToCommaString(xKingaku, 2);
	if (xResult == "NaN") {
		xResult = "0";
	}
	return xResult;
}

<%
'************************************************************************
'*  JS関数名    : asChangeShokuchiKubun()
'*  機能概要    : 諸口区分変更時の処理
'*  引数        : vObj : アクション起点オブジェクト
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
%>
function asChangeShokuchiKubun(vObj) {
	switch (vObj.value) {
	case "<% = P_CON_SHOKUCHI_KUBUN_IPPAN %>":
		$("#selSoubahinKubun").removeAttr("disabled");
		asSetTankaN(($("#hidEnableTanka_2").val() == 1), ($("#hidEnableTanka_3").val() == 1));
		break;
	case "<% = P_CON_SHOKUCHI_KUBUN_SHOKUCHI %>":
		if (($("#hidEnableTanka_2").val() == 1) || ($("#hidEnableTanka_3").val() == 1)) {
			if (!confirm("「諸口」を選択の場合、複数の単価を設定することはできません。表示を削除しますがよろしいですか？")) {
				vObj.value = "<% = P_CON_SHOKUCHI_KUBUN_IPPAN %>"
				return;
			}
		}
		$("#selSoubahinKubun").attr("disabled", "disabled");
		asSetTankaN(false, false);
		break;
	}
}
<%
'************************************************************************
'*  JS関数名    : asOnChangeShohinInfoKanriKubun
'*  機能概要    : 商品情報管理区分変更時の処理
'*  引数        : 無し
'*  備考        : 関連付け食材がある場合、関連付けを削除してよいか確認する
'*              : Rev 14.6.20  「M_食材登録ﾙｰﾙ.商品情報管理更新権限区分」追加対応 by 森川
'************************************************************************
%>
function asOnChangeShohinInfoKanriKubun() {
	var xintShohinInfoKanriKubun = $("input[name=rdoShohinInfoKanri]:checked").val();
    if (xintShohinInfoKanriKubun == "<%=P_CON_SHOHININFO_KANRI_KUBUN_NOTCOVERED %>"){
        <% If apblnShowShowShohinInfo Then %>
        if (!confirm("関連食材の設定を破棄します。よろしいですか？")){
            $("input[name=rdoShohinInfoKanri]").val(["<%=P_CON_SHOHININFO_KANRI_KUBUN_COVERED %>"]);
            return;
        }
        <% End If %>
    }
}
<%
'************************************************************************
'*  JS関数名    : asOpenCalendar()
'*  機能概要    : 日付変更処理（取扱開始日）
'*  引数        : vKey         : 項目指定用キー
'*              : vTitle       : タイトル名(項目名)
'*              : vCallBackFnc : 日付選択時に実行する関数
'*              : vTop         : Topからの表示位置
'*              : vLeft        : Leftからの表示位置
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
%>
function asOpenCalendar(vKey, vTitle, vCallBackFnc, vTop, vLeft) {
	csSetCalender("txt" + vKey + "_Y", "sel" + vKey + "_M", "sel" + vKey + "_D", vTitle, "", vCallBackFnc, "1900", "2999", vTop, vLeft);
}
<%
'************************************************************************
'*  JS関数名    : asChangeWeekDayName()
'*  機能概要    : 日付変更による曜日処理
'*  引数        : vKey         : 項目指定用キー
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 14. 4.15 商品ｽﾃｰﾀｽ「却下」を考慮、半製品取扱開始日・終了日の項目追加 by 安田
'************************************************************************
%>
function asChangeWeekDayName(vKey) {
	cfSetWeekdayName_ById("txt" + vKey + "_Y","sel" + vKey + "_M","sel" + vKey + "_D","id" + vKey + "_Weekday");
}
function asChangeUsableDateFrom() {
	asChangeWeekDayName("UsableDateFrom");
}
function asChangeUsableDateTo() {
	asChangeWeekDayName("UsableDateTo");
}
function asChangeNewTankaBeginDate() {
	asChangeWeekDayName("NewTankaBeginDate");
	var xFlg = (($("#txtNewTankaBeginDate_Y").val() != "") || ($("#selNewTankaBeginDate_M").val() != "") || ($("#selNewTankaBeginDate_D").val() != ""));
	$("#imgRequiredNewHonbuBaika").toggle(xFlg);
	$("#imgRequiredNewHonbuBaika_2").toggle(xFlg);
	$("#imgRequiredNewHonbuBaika_3").toggle(xFlg);
	$("#imgRequiredNewTenpoBaika").toggle(xFlg);
	$("#imgRequiredNewTenpoBaika_2").toggle(xFlg);
	$("#imgRequiredNewTenpoBaika_3").toggle(xFlg);
}
function asChangeEdit_NewTankaBeginDate() {
	if ($("#idEdit_NewTankaBeginDate_Weekday").length > 0) {
		asChangeWeekDayName("Edit_NewTankaBeginDate");
	}
}
function asChangeNewHanseihinBeginDate() {
	asChangeWeekDayName("NewHanseihinBeginDate");
}
function asChangeHanseihinUsableBeginDateFrom() {
	asChangeWeekDayName("HanseihinUsableBeginDateFrom");
}
function asChangeHanseihinUsableBeginDateTo() {
	asChangeWeekDayName("HanseihinUsableBeginDateTo");
}
function asChangeNewFurikaeTankaBeginDate() {
	asChangeWeekDayName("NewFurikaeTankaBeginDate");
	var xFlg = (($("#txtNewFurikaeTankaBeginDate_Y").val() != "") || ($("#selNewFurikaeTankaBeginDate_M").val() != "") || ($("#selNewFurikaeTankaBeginDate_D").val() != ""));
	$("#imgRequiredNewFurikaeTanka").toggle(xFlg);
}



<%
'************************************************************************
'*  JS関数名    : asPageMove_UseTab_Meisai
'*  機能概要    : 食材使用設定情報タブの明細部のページ遷移時の実行処理（ajax画面更新）
'*  引数        : vObj : ページ遷移アクション起点オブジェクト
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
%>
function asPageMove_UseTab_Meisai(vObj) {
	var xintPageHoukou = 1;
	var xlngRcdNumber = $("#hidUseTab_Meisai_RcdNumber").val();
	var xintMaxCount = $("#hidUseTab_Meisai_MaxCount").val();
	switch (vObj.id) {
	case "imgUseTab_Meisai_PagePrev2":
		xlngRcdNumber = ($("#hidUseTab_Meisai_MaxCount").val() - 0) * (-1);
		break;
	case "imgUseTab_Meisai_PagePrev":
		xintPageHoukou = 2;
		break;
	case "selUseTab_Meisai_Page":
		xlngRcdNumber = ($("#hidUseTab_Meisai_MaxCount").val() - 0) * (vObj.value - 2);
		break;
	case "imgUseTab_Meisai_PageNext":
		break;
	case "imgUseTab_Meisai_PageNext2":
		xlngRcdNumber = ($("#hidUseTab_Meisai_MaxCount").val() - 0) * ($("#hidUseTab_Meisai_PageMax").val() - 2);
		break;
	case "selUseTab_Meisai_DisplayCount":
		xlngRcdNumber = (vObj.value - 0) * (-1);
		xintMaxCount = vObj.value;
		csSetCookie("DisplayCount", xintMaxCount);
		break;
	case "imgSearch_UseTab":
		xintPageHoukou = 0;
		xlngRcdNumber = 0;
		xintMaxCount = $("#selDisplayCount").val();
		csSetCookie("DisplayCount", xintMaxCount);
		break;
	}
	
	var xstrCheckDataList = new Array();
	$(".chkUseTab_MeisaiMain_Flg").each(function() {
		if ($(this).attr("checked")) {
			xstrCheckDataList.push($(this).val() + ":1");
		} else {
			xstrCheckDataList.push($(this).val() + ":0");
		}
	});
	
	<%' divUseTab_MeisaiへのAjax呼出 %>
	var xDataMap = {
		  strLogName					: "<% = apstrLogName %>"
		, lngRcdNumber					: xlngRcdNumber
		, intPageHoukou					: xintPageHoukou
		, intMaxCount					: xintMaxCount
		, strCreateDate					: $("#hidWorkCreateDate").val()
		, strCheckDataList				: afGetUseTabCheckDataList()
		, intShiyouShokuzaiSetteiKubun	: $("#hidUseTab_Meisai_ShiyouShokuzaiSetteiKubun").val()
		, intReadOnly					: <% = apintReadOnly %>
	}
	xDataMap["intShiyouShokuzaiSetteiKubun"] = $("#hidShiyouShokuzaiSetteiKubun").val();
	if (vObj.id == "imgSearch_UseTab") {
		<%'コードFrom/To：不正文字チェック・数値チェック(4,0)・大小チェック%>
		var xintCodeFrom;
		var xintCodeTo;
		cfValidateSQL_ById("txtUseTab_Meisai_CodeFrom");
		if (!cfValidateIsNumeric2_ById("txtUseTab_Meisai_CodeFrom", 4, 0)) {
			return;
		}
		xintCodeFrom = $("#txtUseTab_Meisai_CodeFrom").val()
		if ($("input[name=txtUseTab_Meisai_CodeMethod]:checked").val() == "<%=P_CON_CODE_METHOD_VALUE%>") {
			xintCodeTo = $("#txtUseTab_Meisai_CodeFrom").val()
		} else {
			cfValidateSQL_ById("txtUseTab_Meisai_CodeTo");
			if (!cfValidateIsNumeric2_ById("txtUseTab_Meisai_CodeTo", 4, 0)) {
				return;
			}
			if (!cfValidateNumCompare_ById("txtUseTab_Meisai_CodeFrom", "txtUseTab_Meisai_CodeTo")) {
				return;
			}
			xintCodeTo = $("#txtUseTab_Meisai_CodeTo").val()
		}
		<%'名称：不正文字チェック・桁数ﾁｪｯｸ(50) %>
		cfValidateSQL_ById("txtUseTab_Meisai_Name");
		if (!cfValidateZenkakuLength_ById("txtUseTab_Meisai_Name", 50)) {
			return;
		}
		xDataMap["intShokuzaiUseSelect"] = $("input[name=rdoShokuzaiUseSelect]:checked").val();
		xDataMap["intCodeFrom"]			 = xintCodeFrom;
		xDataMap["intCodeTo"]			 = xintCodeTo;
		xDataMap["strName"]				 = afAjaxSearch_EscapeSJIS($("#txtUseTab_Meisai_Name").val())
		xDataMap["intMethod"]			 = $("input[name=rdoUseTab_Meisai_Method]:checked").val();
		xDataMap["blnIsSearch"]			 = 1;
	} else {
		xDataMap["intShokuzaiUseSelect"] = $("#hidUseTab_Meisai_ShokuzaiUseSelect").val();
		xDataMap["intCodeFrom"]			 = $("#hidUseTab_Meisai_CodeFrom").val();
		xDataMap["intCodeTo"]			 = $("#hidUseTab_Meisai_CodeTo").val();
		xDataMap["strName"]				 = afAjaxSearch_EscapeSJIS($("#hidUseTab_Meisai_Name").val())
		xDataMap["intMethod"]			 = $("#hidUseTab_Meisai_Method").val();
		xDataMap["blnIsSearch"]			 = 0;
	}
	asDebugShowMap(xDataMap, "asPageMove_UseTab_Meisai");
	asReDisplay_UseTab_Meisai(xDataMap);
}
<%
'************************************************************************
'*  JS関数名    : afGetUseTabCheckDataList
'*  機能概要    : 食材使用設定情報タブの選択リストカンマ区切り文字列の取得
'*  引数        : 無し
'*  戻り値      : 食材使用設定情報タブの選択リストカンマ区切り文字列
'*  備考        : 
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function afGetUseTabCheckDataList() {
	var xstrCheckDataList = new Array();
	$(".chkUseTab_MeisaiMain_Flg").each(function() {
		if ($(this).attr("checked")) {
			xstrCheckDataList.push($(this).val() + ":1");
		} else {
			xstrCheckDataList.push($(this).val() + ":0");
		}
	});
	return xstrCheckDataList.join();
}
<%
'************************************************************************
'*  JS関数名    : asReDisplay_UseTab_Meisai
'*  機能概要    : 食材使用設定情報タブのdivUseTab_Meisaiの再表示（ajax画面更新）
'*  引数        : vDataMap : キーと値の組み合わせデータ
'*  備考        : 
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
%>
var xscrollTop;
function asReDisplay_UseTab_Meisai(vDataMap) {
	xscrollTop = (document.documentElement.scrollTop || document.body.scrollTop);
	// 明細Divをクリア
	$("#divUseTab_Meisai").html("");
	$("#divUseTab_Meisai").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()

	// Ajax実行
	csAspitLoad({
	    selector   : "#divUseTab_Meisai"
        ,name       : "asReDisplay_UseTab_Meisai"
        ,procid     : "<%=SESSION("PROCID")%>"
        ,url        : "../tmf430/useTab_Meisai_ajax_redisplay.asp"
        ,data       : vDataMap
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            switch (responseText) {
                case 'err':	// エラー
                    afShowMessage("<%= MSG_ERR057%>");
                    break;
                case 'timeout':	// タイムアウト
                    afShowMessage("<%= MSG_ERR001%>");
                    break;
                case 'data_del':	// 検索データ削除
                    afShowMessage("<%= MSG_ERR002%>");
                    break;
                case 'data_none':	// 検索データ無し
                    afShowMessage("<%= MSG_INF007%>");
                    break;
                default:	// 正常終了
                    $("#idUseTab_SearchJyoken_Close").show();
                    $("#idUseTab_SearchJyoken_Open").hide();
                    $("#divUseTab_Meisai").show();
                    break;
            }
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            // ajaxエラー
            afShowMessage("<%= MSG_ERR057%>");
            <%If apblnConst_DebugMode Then%>
            // エラー内容をHTML表示
            $("#divUseTab_Meisai").html(responseText);
            $("#divUseTab_Meisai").show();
            <%End If%>
        }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            // ajaxWait画面非表示化
            afAjaxWaitHide();
            $(window).scrollTop(xscrollTop);
        }
	});

}

<%
'************************************************************************
'*  JS関数名    : asToggle_UseTab_MeisaiMain_Flg
'*  機能概要    : 食材使用設定情報タブ明細部のチェックボックス押下時の処理
'*  引数        : vChecked  : チェックが有効か無効か
'*              : vGyotaiCd : 業態CD
'*              : vTenpoCd  : 店舗CD
'*  備考        : 
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function asToggle_UseTab_MeisaiMain_Flg(vChecked, vGyotaiCd, vTenpoCd) {
	if (vTenpoCd == "0") {
		$("td.cell_UseTab_Meisai_" + vGyotaiCd + "_0").toggleClass("cell_field_no_use", !vChecked).toggleClass("cell_field_gyotai", vChecked);
		if (vChecked) {
			$("td.cell_UseTab_Meisai_" + vGyotaiCd).each(
				function() {
					$(this).toggleClass("cell_field_no_use", !$(this).parent().find("input.chkUseTab_MeisaiMain_Flg").attr("checked"));
				}
			);
		} else {
			$("td.cell_UseTab_Meisai_" + vGyotaiCd).toggleClass("cell_field_no_use", true);
		}
	} else {
		if ($("td.cell_UseTab_Meisai_" + vGyotaiCd + "_0 input.chkUseTab_MeisaiMain_Flg").length > 0) {
			if ($("td.cell_UseTab_Meisai_" + vGyotaiCd + "_0 input.chkUseTab_MeisaiMain_Flg").attr("checked")) {
				$("td.cell_UseTab_Meisai_" + vGyotaiCd + "_" + vTenpoCd).toggleClass("cell_field_no_use", !vChecked);
			}
		} else {
			$("td.cell_UseTab_Meisai_" + vGyotaiCd + "_" + vTenpoCd).toggleClass("cell_field_no_use", !vChecked);
		}
	}
}
<%
'************************************************************************
'*  JS関数名    : asToggleAll_UseTab_MeisaiMain_Flg
'*  機能概要    : 食材使用設定情報タブ明細部の全選択・全選択解除押下時の処理
'*  引数        : vChecked  : チェックが有効か無効か
'*  備考        : 
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function asToggleAll_UseTab_MeisaiMain_Flg(vChecked) {
	$("#tblUseTab_MeisaiMain td.cell_UseTab_Meisai_Gyotai").toggleClass("cell_field_no_use", !vChecked).toggleClass("cell_field_gyotai", vChecked);
	$("#tblUseTab_MeisaiMain td.cell_UseTab_Meisai_Tenpo").toggleClass("cell_field_no_use", !vChecked);
}
<%
'************************************************************************
'*  JS関数名    : asOnChangeShiiresaki
'*  機能概要    : 仕入先変更時の処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 14.1.28 フジファミリーズ「食材情報検索」対応 by 内田
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
%>
function asOnChangeShiiresaki() {
	<% If apintDefault_ShoriMode = P_CON_SHORI_MODE_KIGYO_SHOKUZAI_NEW Or apintDefault_ShoriMode = P_CON_SHORI_MODE_KIGYO_SHOKUZAI_FDB Then %>
	$("#idOptionalHaisouPattern").text("");
	<% End If %>
	
	<%' idRuleInfomationへのAjax呼出 %>
	var xlngShiiresakiCd;
	if (cfNullToDefault($("#selHanseihinKubun").val(), $("#hidHanseihinKubun").val()) == "<% = P_CON_HANSEIHIN_KUBUN_SHOKUZAI %>") {
		xlngShiiresakiCd = $("#selShiiresakiCd").val();
	} else {
		xlngShiiresakiCd = 0;
	}
	var xDataMap = {
		  strLogName		: "<% = apstrLogName %>"
		, lngShokuzaiId		: <% = aplngShokuzaiId %>
		, lngShiiresakiCd	: xlngShiiresakiCd
	}
	asDebugShowMap(xDataMap, "asOnChangeShiiresaki");
	// ajaxWait画像を表示
	afAjaxWaitShow()

    // Ajax実行
	csAspitLoad({
	    selector   : "#idRuleInfomation"
        ,name       : "asOnChangeShiiresaki"
        ,procid     : "<%=SESSION("PROCID")%>"
        ,url        : "../tmf430/ruleInfomation_ajax.asp"
        ,data       : xDataMap
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            switch(responseText) {
            case "<% = G_CON_RESULT_CODE_NG %>":
                afShowMessage("<%= MSG_ERR057%>");
                afHideHtml();
                break;
            case "<% = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE %>":
                afShowMessage("<%= MSG_ERR001%>");
                afHideHtml();
                break;
            default:
                // ルール表示
                $("#idShokuzaiNamingRule").toggle($("#hidRegistRule_ShokuzaiNamingRule").val() != "");
                // ルール変更反映
                if ($("#txtKigyoShokuzaiCdSuffix").length == 1) {
                    if ($("#hidRegistRule_IsAutoNumber").val() == "True") {
                        var xLblKigyoShokuzaiCd = "自動採番";
                        if ($("#hidRegistRule_IsAutoNumberGyoshaShokuzaiCd").val() == "True") {
                            if ($("#txtGyoshaShokuzaiCd").length != 1) {
                                xLblKigyoShokuzaiCd = $("#hidRegistRule_KigyoShokuzaiCdPrefix").val() + $("#hidGyoshaShokuzaiCd").val();
                            }
                        }
                        $("#idKigyoShokuzaiCdPrefix").text(xLblKigyoShokuzaiCd);
                        $("#txtKigyoShokuzaiCdSuffix").val("");
                        $("#txtKigyoShokuzaiCdSuffix").hide();
                        $("#imgKigyoShokuzaiCdRequired").hide();
                        $("#imgKigyoShokuzaiCdRegStatusCheck").hide();
                    } else {
                        $("#idKigyoShokuzaiCdPrefix").text($("#hidRegistRule_KigyoShokuzaiCdPrefix").val());
                        var xMaxLengthOld = $("#txtKigyoShokuzaiCdSuffix").attr("maxlength") - 0;
                        var xSuffixLength = $("#hidRegistRule_KigyoShokuzaiCdSuffixLength").val() - 0;
                        if ($("#txtKigyoShokuzaiCdSuffix").val().length > xSuffixLength) {
                            $("#txtKigyoShokuzaiCdSuffix").val("");
                        }
                        if (xMaxLengthOld != xSuffixLength) {
                            $("#txtKigyoShokuzaiCdSuffix").attr("maxlength", xSuffixLength);
                            $("#txtKigyoShokuzaiCdSuffix").removeClass("txtNum" + xMaxLengthOld);
                            $("#txtKigyoShokuzaiCdSuffix").addClass("txtNum" + xSuffixLength);
                        }
                        $("#txtKigyoShokuzaiCdSuffix").show();
                        $("#imgKigyoShokuzaiCdRequired").show();
                        $("#imgKigyoShokuzaiCdRegStatusCheck").show();
                    }
                }
                // N価使用区分反映
                if ($("#hidUseNKaKubun").val() == "True") {
                    $("#tblTanka").removeClass("tblTabMeisai");
                    $("#divTanka0Header").hide();
                    $("#divTanka1Header").show();
                    $("#idTankaHeader1").attr("width", "219px");
                    asSetTankaN(($("#hidEnableTanka_2").val() == 1), ($("#hidEnableTanka_3").val() == 1));
                } else {
                    $("#tblTanka").addClass("tblTabMeisai");
                    $("#divTanka0Header").show();
                    $("#divTanka1Header").hide();
                    $("#idTankaHeader1").removeAttr("width");
                    $("td.cell_tanka2").hide();
                    $("td.cell_tanka3").hide();
                }
                asCalculateBaika();
		
                //編集可否
                var xEditable = true;
                var xEnableKikaku = true;
                <% If apintDefault_ShoriMode = P_CON_SHORI_MODE_SHOKUZAI_SHONIN Or apintDefault_ShoriMode = P_CON_SHORI_MODE_KIGYO_SHOKUZAI_SHOKUZAI Then %>
                if ($("#hidRegistRule_<% = cfIIf(apintDataMode = DATA_INS_INS, "IsRegistShiiresakiOnly", "IsUpdateShiiresakiOnly") %>").val() == "True") {
                    xEditable = false;
                }
                if (xEditable) {
                    <%'データ修正可%>
                    if ($("#hidModifyData").val() == "1") {
                        asModifyData();
                    } else {
                        $("img.img_button[name='imgModifyData']").css("visibility", "visible");
                        if ($("#imgEditTanka").css("display") == "none") {
                            asEditTanka();
                        } else {
                            $("#Edit_Header").show();
                        }
                    }
                } else {
                    <%'データ修正不可%>
                    $("img.img_button[name='imgModifyData']").css("visibility", "hidden");
                    $("#Edit_Header").hide();
                    $("#imgAddTanka2").hide();
                    $("#imgAddTanka3").hide();
                    $("#imgDeleteTanka2").hide();
                    $("#imgDeleteTanka3").hide();
                    $("#imgAddTanka2").css("visibility", "hidden");
                    $("#imgAddTanka3").css("visibility", "hidden");
                    $("#imgDeleteTanka2").css("visibility", "hidden");
                    $("#imgDeleteTanka3").css("visibility", "hidden");
                }
                xEnableKikaku = ($("#hidEnableKikaku").val() == "True")
                <% End If %>
		
                //企業規格委任
                if (xEnableKikaku) {
                    <%'編集表示%>
                    $("#idAreaKikakuName_Editable").show();
                    $("#idAreaKikakuKanaName_Editable").show();
                    $("#hidKikakuName").val("");
                    $("#hidKikakuKanaName").val("");
                    <%'ラベル非表示%>
                    $("#idAreaKikakuName_ReadOnly").hide();
                    $("#idAreaKikakuKanaName_ReadOnly").hide();
                    <%'編集可否制御%>
                    $("#txtKikakuName").removeAttr("disabled");
                    $("#txtKikakuKanaName").removeAttr("disabled");
                } else {
                    <%'ラベル表示%>
                    $("#idAreaKikakuName_ReadOnly").show();
                    $("#idAreaKikakuKanaName_ReadOnly").show();
                    <%'編集非表示%>
                    $("#idAreaKikakuName_Editable").hide();
                    $("#idAreaKikakuKanaName_Editable").hide();
                    <%'編集可否制御%>
                    $("#txtKikakuName").val("");
                    $("#txtKikakuKanaName").val("");
                    $("#txtKikakuName").attr("disabled", "true");
                    $("#txtKikakuKanaName").attr("disabled", "true");
                }
                break;
            }
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            // ajaxエラー
            afShowMessage("<%= MSG_ERR057%>");
            afHideHtml();
            <%If apblnConst_DebugMode Then%>
            // エラー内容をHTML表示
            $("#idRuleInfomation").html(responseText);
            <%End If%>
        }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            // ajaxWait画面非表示化
            afAjaxWaitHide();
        }
	});

}

<%
'************************************************************************
'*  JS関数名    : asSetTankaN
'*  機能概要    : Ｎ価利用設定を行う
'*  引数        : vEnableTanka2 : 単価２を有効にする場合true
'*              : vEnableTanka3 : 単価３を有効にする場合true
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
%>
function asSetTankaN(vEnableTanka2, vEnableTanka3) {
	if (vEnableTanka2) {
		$("#imgAddTanka2").hide();
		$("#imgDeleteTanka2").show();
		$("#imgReflectTanka_2").show();
		$("td.cell_tanka2 input").removeAttr("disabled").removeClass("txtDisabled");
		$("td.cell_tanka2 textarea").removeAttr("disabled").removeClass("txtDisabled");
		$("td.cell_tanka2 select").removeAttr("disabled").removeClass("txtDisabled");
	} else {
		var xShowAddTanka2 = ($("#hidShokuchiKubun").val() == "<% = P_CON_SHOKUCHI_KUBUN_IPPAN %>");
		if ($("#selShokuchiKubun").length > 0) {
			xShowAddTanka2 = ($("#selShokuchiKubun").val() == "<% = P_CON_SHOKUCHI_KUBUN_IPPAN %>");
		}
		$("#imgAddTanka2").toggle(xShowAddTanka2);
		$("#imgDeleteTanka2").hide();
		$("#imgReflectTanka_2").hide();
		$("td.cell_tanka2 input").attr("disabled","disabled").addClass("txtDisabled");
		$("td.cell_tanka2 textarea").attr("disabled","disabled").addClass("txtDisabled");
		$("td.cell_tanka2 select").attr("disabled","disabled").addClass("txtDisabled");
		$("td.cell_tanka2 input").val("0.00");
		$("#txtHacchuIrisu_2").val("1.000");
		$("#txtShokuzaiBikou_2").val("");
		$("#txtEdit_NewHonbuBaika_2").val("");
		$("#txtEdit_NewTenpoBaika_2").val("");
		$("#selOldTenpoTankaTekiyouKubun_2").val(<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU %>);
		$("#selNewTenpoTankaTekiyouKubun_2").val(<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU %>);
		$("#selHacchuTani_2").val($("#selHacchuTani_2>option:first").val());
		asCalculateBaika("OldHonbuBaika_2");
		asCalculateBaika("NewHonbuBaika_2");
		$("#idAreaOldHonbuBaika_2_ReadOnly").text("");
		$("#idAreaOldTenpoBaika_2_ReadOnly").text("");
		$("#idAreaNewHonbuBaika_2_ReadOnly").text("");
		$("#idAreaNewTenpoBaika_2_ReadOnly").text("");
		$("#idAreaPrevOldHonbuBaika_2_ReadOnly").text("");
		$("#idAreaPrevOldTenpoBaika_2_ReadOnly").text("");
		$("#idAreaPrevNewHonbuBaika_2_ReadOnly").text("");
		$("#idAreaPrevNewTenpoBaika_2_ReadOnly").text("");
		$("#idAreaHacchuTani_2_ReadOnly").text("");
		$("#idAreaHacchuIrisu_2_ReadOnly").text("");
		$("#idAreaShokuzaiBikou_2_ReadOnly").text("");
	}
	if (vEnableTanka2 || vEnableTanka3) {
		$("td.cell_tanka2").show();
	} else {
		$("td.cell_tanka2").hide();
	}
	if (vEnableTanka3) {
		$("#imgAddTanka3").hide();
		$("#imgDeleteTanka3").show();
		$("td.cell_tanka3").show();
		$("td.cell_tanka3 input").removeAttr("disabled").removeClass("txtDisabled");
		$("td.cell_tanka3 textarea").removeAttr("disabled").removeClass("txtDisabled");
		$("td.cell_tanka3 select").removeAttr("disabled").removeClass("txtDisabled");
	} else {
		$("#imgAddTanka3").show();
		$("#imgDeleteTanka3").hide();
		$("td.cell_tanka3").hide();
		$("td.cell_tanka3 input").attr("disabled","disabled").addClass("txtDisabled");
		$("td.cell_tanka3 textarea").attr("disabled","disabled").addClass("txtDisabled");
		$("td.cell_tanka3 select").attr("disabled","disabled").addClass("txtDisabled");
		$("td.cell_tanka3 input").val("0.00");
		$("#txtHacchuIrisu_3").val("1.000");
		$("#txtShokuzaiBikou_3").val("");
		$("#txtEdit_NewHonbuBaika_3").val("");
		$("#txtEdit_NewTenpoBaika_3").val("");
		$("#selOldTenpoTankaTekiyouKubun_3").val(<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU %>);
		$("#selNewTenpoTankaTekiyouKubun_3").val(<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU %>);
		$("#selHacchuTani_3").val($("#selHacchuTani_3>option:first").val());
		asCalculateBaika("OldHonbuBaika_3");
		asCalculateBaika("NewHonbuBaika_3");
		$("#idAreaOldHonbuBaika_3_ReadOnly").text("");
		$("#idAreaOldTenpoBaika_3_ReadOnly").text("");
		$("#idAreaNewHonbuBaika_3_ReadOnly").text("");
		$("#idAreaNewTenpoBaika_3_ReadOnly").text("");
		$("#idAreaPrevOldHonbuBaika_3_ReadOnly").text("");
		$("#idAreaPrevOldTenpoBaika_3_ReadOnly").text("");
		$("#idAreaPrevNewHonbuBaika_3_ReadOnly").text("");
		$("#idAreaPrevNewTenpoBaika_3_ReadOnly").text("");
		$("#idAreaHacchuTani_3_ReadOnly").text("");
		$("#idAreaHacchuIrisu_3_ReadOnly").text("");
		$("#idAreaShokuzaiBikou_3_ReadOnly").text("");
	}
	<% If apintDefault_ShoriMode = P_CON_SHORI_MODE_SHOKUZAI_SHONIN Or apintDefault_ShoriMode = P_CON_SHORI_MODE_KIGYO_SHOKUZAI_SHOKUZAI Then %>
	if (vEnableTanka3) {
		<% If apintReadOnly = 0 Then %>
		$("#tblTanka").css("width", "<% = P_CON_BAIKA_TABLE_WIDTH_3 %>");
		<% Else %>
		$("#tblTanka").css("width", "<% = P_CON_BAIKA_TABLE_WIDTH_READONLY_3 %>");
		<% End If %>
	} else {
		if (vEnableTanka2) {
			<% If apintReadOnly = 0 Then %>
			$("#tblTanka").css("width", "<% = P_CON_BAIKA_TABLE_WIDTH_2 %>");
			<% Else %>
			$("#tblTanka").css("width", "<% = P_CON_BAIKA_TABLE_WIDTH_READONLY_2 %>");
			<% End If %>
		} else {
			<% If apintReadOnly = 0 Then %>
			$("#tblTanka").css("width", "<% = P_CON_BAIKA_TABLE_WIDTH_1 %>");
			<% Else %>
			$("#tblTanka").css("width", "<% = P_CON_BAIKA_TABLE_WIDTH_READONLY_1 %>");
			<% End If %>
		}
	}
	<% Else %>
	if (vEnableTanka3) {
		$("#tblTanka").css("width", "<% = P_CON_BAIKA_TABLE_WIDTH_NEW_3 %>");
	} else {
		if (vEnableTanka2) {
			$("#tblTanka").css("width", "<% = P_CON_BAIKA_TABLE_WIDTH_NEW_2 %>");
		} else {
			$("#tblTanka").css("width", "<% = P_CON_BAIKA_TABLE_WIDTH_NEW_1 %>");
		}
	}
	<% End If %>
	$("#hidEnableTanka_2").val(vEnableTanka2 ? 1 : 0)
	$("#hidEnableTanka_3").val(vEnableTanka3 ? 1 : 0)
}
<%
'************************************************************************
'*  JS関数名    : asOnChangeHaisouPatternCd
'*  機能概要    : 仕入先配送パターン変更時の処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
%>
function asOnChangeHaisouPatternCd() {
	if ($("#selHaisouPatternCd > option").length > 1) {
		$("#trOptionalHaisouPattern").show();
	} else {
		$("#trOptionalHaisouPattern").hide();
	}
}
<%
'************************************************************************
'*  JS関数名    : asChangeHaisouBumon
'*  機能概要    : 配送部門変更時の処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
%>
function asChangeHaisouBumon() {
	if ($("#selHaisouBumon").val() > 0) {
		$("#selHonbuHaisouPatternCd").removeAttr("disabled");
		$("#imgAddHonbuOptionalHaisouPattern").show();
		$("#selHonbuHacchuTani").removeAttr("disabled");
		$("#txtHonbuHacchuIrisu").removeAttr("disabled");
		$("#selHonbuZaikoTani").removeAttr("disabled");
		$("#selHonbuHacchuTani").removeAttr("disabled");
		$("#txtNewFurikaeTankaBeginDate_Y").removeAttr("disabled");
		$("#selNewFurikaeTankaBeginDate_M").removeAttr("disabled");
		$("#selNewFurikaeTankaBeginDate_D").removeAttr("disabled");
		$("#imgNewFurikaeTankaBeginDate_Calender").show();
		$("#imgNewFurikaeTankaBeginDate_Calender_Disabled").hide();
		$("#txtOldFurikaeTanka").removeAttr("disabled");
		$("#txtNewFurikaeTanka").removeAttr("disabled");
		$("#selOldFurikaeTankaTekiyouKubun").removeAttr("disabled");
		$("#selNewFurikaeTankaTekiyouKubun").removeAttr("disabled");
	} else {
		$("#selHonbuHaisouPatternCd").attr("disabled","disabled");
		$("#imgAddHonbuOptionalHaisouPattern").hide();
		$("#selHonbuHacchuTani").attr("disabled","disabled");
		$("#txtHonbuHacchuIrisu").attr("disabled","disabled");
		$("#selHonbuZaikoTani").attr("disabled","disabled");
		$("#selHonbuHacchuTani").attr("disabled","disabled");
		$("#txtNewFurikaeTankaBeginDate_Y").attr("disabled","disabled");
		$("#selNewFurikaeTankaBeginDate_M").attr("disabled","disabled");
		$("#selNewFurikaeTankaBeginDate_D").attr("disabled","disabled");
		$("#imgNewFurikaeTankaBeginDate_Calender").hide();
		$("#imgNewFurikaeTankaBeginDate_Calender_Disabled").show();
		$("#txtOldFurikaeTanka").attr("disabled","disabled");
		$("#txtNewFurikaeTanka").attr("disabled","disabled");
		$("#selOldFurikaeTankaTekiyouKubun").attr("disabled","disabled");
		$("#selNewFurikaeTankaTekiyouKubun").attr("disabled","disabled");
	}
	asChangeZaikoTani();
}
<%
'************************************************************************
'*  JS関数名    : asChangeZaikoTani
'*  機能概要    : 在庫単位変更時の処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
%>
function asChangeZaikoTani() {
	if ($("#selHanseihinZaikoTani").length == 1) {
		if ($("#selHaisouBumon").val() > 0) {
			$("#selHanseihinZaikoTani").val($("#selHonbuZaikoTani").val());
			$("#lblHanseihinZaikoTani").text($("#selHonbuZaikoTani option:selected").text());
			$("#selHanseihinZaikoTani").attr("disabled","disabled");
			$("#selHanseihinZaikoTani").hide();
		} else {
			$("#selHanseihinZaikoTani").show();
			$("#selHanseihinZaikoTani").removeAttr("disabled");
			$("#lblHanseihinZaikoTani").text("");
			$("#selHonbuZaikoTani").val($("#selHanseihinZaikoTani").val());
		}
	}
	asCompareTankaZaikoTani();
}
<%
'************************************************************************
'*  JS関数名    : asCompareTankaZaikoTani
'*  機能概要    : 在庫単位・単価単位の比較処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
%>
function asCompareTankaZaikoTani() {
	if ($("#selTankaTani").length > 0 && $("#selHanseihinKubun").val() != "<% = P_CON_HANSEIHIN_KUBUN_HANSEIHIN %>" && $("#selHaisouBumon").val() > 0) {
		if ($("#selHonbuZaikoTani").val() == $("#selTankaTani").val()) {
			$("#lblHonbuZaikoTaniAlert").hide();
		} else {
			$("#lblHonbuZaikoTaniAlert").show();
		}
	} else {
		$("#lblHonbuZaikoTaniAlert").hide();
	}
}

<%
'************************************************************************
'*  JS関数名    : afValidate_Action
'*  機能概要    : 入力チェック処理
'*  引数        : vName : コマンドボタン名称（"imgCmdApprove" or "imgCmdReject" or "imgCmdUpdate" or "imgCmdDelete"）
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
%>
function afValidate_Action(vName) {
	var xTabBackUp = apDisplayTab
	
	switch(vName) {
	case "imgCmdApprove":
	case "imgCmdUpdate":
		afChangeTab("Main")
		if (!afValidate_Action_MainTab()) {
			return false;
		}
		afChangeTab("Use");
		if (!afValidate_Action_UseTab()) {
			return false;
		}
		afChangeTab("Recipe");
		if (!afValidate_Action_RecipeTab()) {
			return false;
		}
		afChangeTab("Haisou");
		if (!afValidate_Action_HaisouTab()) {
			return false;
		}
		afChangeTab(xTabBackUp);
		break;
	}
	switch(vName) {
	case "imgCmdApprove":
	case "imgCmdUpdate":
		if (!afValidate_Action_ByKey("ReflectTanka")) { return false; }
		if ($("#hidEnableTanka_2").val() == "1") {
			if (!afValidate_Action_ByKey("ReflectTanka_2")) { return false; }
		}
		if ($("#hidEnableTanka_3").val() == "1") {
			if (!afValidate_Action_ByKey("ReflectTanka_3")) { return false; }
		}
		break;
	case "imgCmdReject":
		break;
	case "imgCmdDelete":
		break;
	}
	return true;
}
<%
'************************************************************************
'*  JS関数名    : afValidate_Action_MainTab
'*  機能概要    : 入力チェック処理(基本設定タブ)
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 14. 4.15 商品ｽﾃｰﾀｽ「却下」を考慮、半製品取扱開始日・終了日の項目追加 by 安田
'*              : Rev 15.11.30  共通セレクト項目の値が空の場合、エラーとなるように対応 by 森川
'************************************************************************
%>
var xExistOldTankaZero = false;
var xExistOldTankaNotZero = false;
var xExistNewTankaZero = false;
var xExistNewTankaNotZero = false;
function afValidate_Action_MainTab() {
	xExistOldTankaZero = false;
	xExistOldTankaNotZero = false;
	xExistNewTankaZero = false;
	xExistNewTankaNotZero = false;
	
	if ($("#hidRegistRule_IsAutoNumber").val() != "True") {
		if (!afValidate_Action_ByKey("KigyoShokuzaiCd")) { return false; }
	}
	if (!afValidate_Action_ByKey("ShokuzaiOyaCd")) { return false; }
	if (!afValidate_Action_ByKey("KigyoShokuzaiName")) { return false; }
	if (!afValidate_Action_ByKey("KigyoShokuzaiKanaName")) { return false; }
	<% If apintDefault_ShoriMode <> P_CON_SHORI_MODE_KIGYO_SHOKUZAI_NEW And apintDefault_ShoriMode <> P_CON_SHORI_MODE_KIGYO_SHOKUZAI_FDB Then %>
	if (!afValidate_Action_ByKey("UsableDateFrom")) { return false; }
	if (!afValidate_Action_ByKey("UsableDateTo")) { return false; }
	<% End If %>
	if (!afValidate_Action_ByKey("DaiBunruiSelector")) { return false; }
	if (!afValidate_Action_ByKey("ChuBunruiSelector")) { return false; }
	if (!afValidate_Action_ByKey("JishaKanriKoumoku")) { return false; }
	if (cfNullToDefault($("#selHanseihinKubun").val(), $("#hidHanseihinKubun").val()) == "<% = P_CON_HANSEIHIN_KUBUN_SHOKUZAI %>") {
		if (!afValidate_Action_ByKey("GyoshaShokuzaiCd")) { return false; }
		if (!afValidate_Action_ByKey("GyoshaShokuzaiName")) { return false; }
		if (!afValidate_Action_ByKey("GyoshaShokuzaiKanaName")) { return false; }
		if (!afValidate_Action_ByKey("KikakuName")) { return false; }
		if (!afValidate_Action_ByKey("KikakuKanaName")) { return false; }
		if (!afValidate_HaisouPattern("HaisouPatternCd")) { return false; }
		<% If apintDefault_ShoriMode = P_CON_SHORI_MODE_KIGYO_SHOKUZAI_NEW Or apintDefault_ShoriMode = P_CON_SHORI_MODE_KIGYO_SHOKUZAI_FDB Then %>
		if (!afValidate_Action_ByKey("UsableDateFrom")) { return false; }
		if (!afValidate_Action_ByKey("UsableDateTo")) { return false; }
		<% End If %>
		if (!afValidate_Action_ByKey("OldHonbuBaika")) { return false; }
		if (!afValidate_Action_ByKey("OldTenpoBaika")) { return false; }
		if (!afValidate_Action_ByKey("NewHonbuBaika")) { return false; }
		if (!afValidate_Action_ByKey("NewTenpoBaika")) { return false; }
		if ($("#hidEnableTanka_2").val() == "1") {
			if (!afValidate_Action_ByKey("OldHonbuBaika_2")) { return false; }
			if (!afValidate_Action_ByKey("OldTenpoBaika_2")) { return false; }
			if (!afValidate_Action_ByKey("NewHonbuBaika_2")) { return false; }
			if (!afValidate_Action_ByKey("NewTenpoBaika_2")) { return false; }
		}
		if ($("#hidEnableTanka_3").val() == "1") {
			if (!afValidate_Action_ByKey("OldHonbuBaika_3")) { return false; }
			if (!afValidate_Action_ByKey("OldTenpoBaika_3")) { return false; }
			if (!afValidate_Action_ByKey("NewHonbuBaika_3")) { return false; }
			if (!afValidate_Action_ByKey("NewTenpoBaika_3")) { return false; }
		}
		if (!afValidate_Action_ByKey("NewTankaBeginDate")) { return false; }
		if (!afValidate_Action_ByKey("OldTankaZero")) { return false; }
		if (!afValidate_Action_ByKey("NewTankaZero")) { return false; }
		if (!afValidate_Action_ByKey("HacchuIrisu")) { return false; }
		if (!afValidate_Action_ByKey("ShokuzaiBikou")) { return false; }
		if ($("#hidEnableTanka_2").val() == "1") {
			if (!afValidate_Action_ByKey("HacchuIrisu_2")) { return false; }
			if (!afValidate_Action_ByKey("ShokuzaiBikou_2")) { return false; }
		}
		if ($("#hidEnableTanka_3").val() == "1") {
			if (!afValidate_Action_ByKey("HacchuIrisu_3")) { return false; }
			if (!afValidate_Action_ByKey("ShokuzaiBikou_3")) { return false; }
		}
		if ($("#hidEnableTanka_2").val() == "1" || $("#hidEnableTanka_3").val() == "1") {
			if (!afValidate_Action_ByKey("OldTenpoTankaTekiyouKubun")) { return false; }
			if (!afValidate_Action_ByKey("NewTenpoTankaTekiyouKubun")) { return false; }
		}
	} else {
		if (!afValidate_Action_ByKey("NewHanseihinBeginDate")) { return false; }
		if (!afValidate_Action_ByKey("OldHanseihinGenka")) { return false; }
		if (!afValidate_Action_ByKey("NewHanseihinGenka")) { return false; }
		if (!afValidate_Action_ByKey("HanseihinUsableBeginDateFrom")) { return false; }
		if (!afValidate_Action_ByKey("HanseihinUsableBeginDateTo")) { return false; }
	}
	
	return true;
}
<%
'************************************************************************
'*  JS関数名    : afValidate_Action_UseTab
'*  機能概要    : 入力チェック処理(食材使用設定情報タブ)
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
%>
function afValidate_Action_UseTab() {
	return true;
}
<%
'************************************************************************
'*  JS関数名    : afValidate_Action_RecipeTab
'*  機能概要    : 入力チェック処理(レシピ情報タブ)
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
%>
function afValidate_Action_RecipeTab() {
	if (!afValidate_Action_ByKey("ChouriRate")) { return false; }
	if (!afValidate_Action_ByKey("HaikiRate")) { return false; }
	
	return true;
}
<%
'************************************************************************
'*  JS関数名    : afValidate_Action_HaisouTab
'*  機能概要    : 入力チェック処理(配送部門情報タブ)
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.11.30  共通セレクト項目の値が空の場合、エラーとなるように対応 by 森川
'************************************************************************
%>
function afValidate_Action_HaisouTab() {
    if (!afValidate_Action_ByKey("HaisouBumon")) { return false; }
	if (!afValidate_HaisouPattern("HonbuHaisouPatternCd")) { return false; }
	if ($("#selHaisouBumon").val() > 0) {
		if (!afValidate_Action_ByKey("HonbuHacchuIrisu")) { return false; }
		if (!afValidate_Action_ByKey("NewFurikaeTankaBeginDate")) { return false; }
		if (!afValidate_Action_ByKey("OldFurikaeTanka")) { return false; }
		if (!afValidate_Action_ByKey("NewFurikaeTanka")) { return false; }
	}
	
	return true;
}
<%
'************************************************************************
'*  JS関数名    : afValidate_Action_ByKey
'*  機能概要    : 入力チェック処理(項目指定)
'*  引数        : vKey : 項目指定用キー
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 14. 4.15 商品ｽﾃｰﾀｽ「却下」を考慮、半製品取扱開始日・終了日の項目追加 by 安田
'*              : Rev 14. 8.20 「半製品取扱開始日・終了日」の表示対応 by 末永
'*              : Rev 15.11.30  共通セレクト項目の値が空の場合、エラーとなるように対応 by 森川
'************************************************************************
%>
function afValidate_Action_ByKey(vKey) {
	var xTmp;
	var xName;
	var xId;
	var xIdYear;
	var xIdMonth;
	var xIdDate;
	var $xObj;
	var xCurrent;
	var xRequired;
	var xValue;
	
	switch (vKey) {
	case "KigyoShokuzaiCd":
		<%'*-- 企業食材コード：必須ﾁｪｯｸ,食材ｺｰﾄﾞﾁｪｯｸ,桁数ﾁｪｯｸ,範囲ﾁｪｯｸ %>
		if ($("#txtKigyoShokuzaiCdSuffix").length == 1) {
			if (!cfValidateIsSyokuzaiCd_ById("txtKigyoShokuzaiCdSuffix", "企業食材コード", false)) {
				return false;
			}
			<%
			If apintDefault_ShoriMode = P_CON_SHORI_MODE_SHOKUZAI_SHONIN Or _
			   apintDefault_ShoriMode = P_CON_SHORI_MODE_KIGYO_SHOKUZAI_NEW Or _
			   apintDefault_ShoriMode = P_CON_SHORI_MODE_KIGYO_SHOKUZAI_FDB Then
			%>
			if ($("#hidRegistRule_KigyoShokuzaiCdKetaKubun").val() == "2") {
				if ($("#txtKigyoShokuzaiCdSuffix").val().length > ($("#hidRegistRule_KigyoShokuzaiCdSuffixLength").val() - 0)) {
					alert("食材登録ルール設定の桁数" + $("#hidRegistRule_KigyoShokuzaiCdLength").val() + "桁以上の値が入力されています。（※頭文字込み）");
					asFocus($("#txtKigyoShokuzaiCdSuffix"))
					return false;
				}
			}
			if ($("#hidRegistRule_CodeRangeKubun").val() == "2") {
				var xKigyoShokuzaiCdSuffix = $("#txtKigyoShokuzaiCdSuffix").val();
				xKigyoShokuzaiCdSuffix = "0000000000000" + xKigyoShokuzaiCdSuffix;
				xKigyoShokuzaiCdSuffix = xKigyoShokuzaiCdSuffix.substring(xKigyoShokuzaiCdSuffix.length - ($("#hidRegistRule_KigyoShokuzaiCdSuffixLength").val() - 0));
				$("#txtKigyoShokuzaiCdSuffix").val(xKigyoShokuzaiCdSuffix);
				if ($("#txtKigyoShokuzaiCdSuffix").val() < $("#hidRegistRule_CodeRangeFrom").val()
				 || $("#txtKigyoShokuzaiCdSuffix").val() > $("#hidRegistRule_CodeRangeTo").val()) {
					alert("食材登録ルール設定の使用コード範囲外のコードが入力されています。");
					asFocus($("#txtKigyoShokuzaiCdSuffix"))
					return false;
				}
			}
			<%
			End If
			%>
		}
		break;
	case "ShokuzaiOyaCd":
		<%'*-- 食材親コード：食材ｺｰﾄﾞﾁｪｯｸ,一致ﾁｪｯｸ %>
		if ($("#txtShokuzaiOyaCd").length == 1) {
			if ($("#txtShokuzaiOyaCd").val() != "") {
				if (!cfValidateIsSyokuzaiCd_ById("txtShokuzaiOyaCd", "食材親コード", true)) {
					return false;
				}
				var xKigyoShokuzaiCd = $("#hidKigyoShokuzaiCd").val();
				if ($("#txtKigyoShokuzaiCdSuffix").length == 1) {
					xKigyoShokuzaiCd = $("#idKigyoShokuzaiCdPrefix").text() + $("#txtKigyoShokuzaiCdSuffix").val();
				}
				if (xKigyoShokuzaiCd == $("#txtShokuzaiOyaCd").val()) {
					alert("食材自身を親コードとして登録することはできません。");
					asFocus($("#txtShokuzaiOyaCd"))
					return false;
				}
			}
		}
		break;
	case "KigyoShokuzaiName":
		<%'*-- 企業食材名称：必須ﾁｪｯｸ,桁数ﾁｪｯｸ(50),カンマ入力ＮＧ %>
		if ($("#txtKigyoShokuzaiName").length == 1) {
			if (!cfValidateIsBlank_ById("txtKigyoShokuzaiName", "企業食材名称")) {
				return false;
			}
			if (!cfValidateZenkakuLength_ById("txtKigyoShokuzaiName", 50)) {
				return false;
			}
			if (!cfValidateRejectComma_ById("txtKigyoShokuzaiName")) {
				return false;
			}
		}
		break;
	case "KigyoShokuzaiKanaName":
		<%'*-- 企業食材ｶﾅ名称：必須ﾁｪｯｸ,桁数ﾁｪｯｸ(30),カンマ入力ＮＧ %>
		if ($("#txtKigyoShokuzaiKanaName").length == 1) {
			if (!cfValidateIsBlank_ById("txtKigyoShokuzaiKanaName", "企業食材ｶﾅ名称")) {
				return false;
			}
			if (!cfValidateHankakuLength_ById("txtKigyoShokuzaiKanaName", 30)) {
				return false;
			}
			if (!cfValidateRejectComma_ById("txtKigyoShokuzaiKanaName")) {
				return false;
			}
		}
		break;
	case "UsableDateFrom":
		<%'*-- 取扱開始日：必須ﾁｪｯｸ、日付ﾁｪｯｸ,範囲ﾁｪｯｸ,大小ﾁｪｯｸ %>
		if ($("#txtUsableDateFrom_Y").length == 1) {
			if (!cfValidateIsBlank_ById("txtUsableDateFrom_Y", "取扱開始日")) {
				return false;
			}
			if ($("#txtUsableDateFrom_Y").val() != "" || $("#selUsableDateFrom_M").val() != "" || $("#selUsableDateFrom_D").val() != "") {
				if (!cfValidateIsDate_ById("txtUsableDateFrom_Y", "selUsableDateFrom_M", "selUsableDateFrom_D")) {
					return false;
				}
				xTmp = $("#txtUsableDateFrom_Y").val() - 0;
				if (xTmp < 1900 || xTmp > 2999) {
					alert(MSG_ERR012);
					asFocus($("#txtUsableDateFrom_Y"))
					return false;
				}
				xTmp = $("#txtUsableDateFrom_Y").val() + "/" + $("#selUsableDateFrom_M").val() + "/" + $("#selUsableDateFrom_D").val();
				if (xTmp < $("#hidCurrent_UsableDateFrom").val()) {
					alert("取扱開始日が業者取扱開始日以降の日付を入力してください。");
				}
			}
		}
		break;
	case "UsableDateTo":
		<%'*-- 取扱終了日：日付ﾁｪｯｸ,範囲ﾁｪｯｸ,大小ﾁｪｯｸ %>
		if ($("#txtUsableDateTo_Y").length == 1) {
			if ($("#txtUsableDateTo_Y").val() != "" || $("#selUsableDateTo_M").val() != "" || $("#selUsableDateTo_D").val() != "") {
				if (!cfValidateIsDate_ById("txtUsableDateTo_Y", "selUsableDateTo_M", "selUsableDateTo_D")) {
					return false;
				}
				xTmp = $("#txtUsableDateTo_Y").val() - 0;
				if (xTmp < 1900 || xTmp > 2999) {
					alert(MSG_ERR012);
					asFocus($("#txtUsableDateTo_Y"))
					return false;
				}
				
				if(!cfValidateDateCompare_ById("txtUsableDateFrom_Y", "selUsableDateFrom_M", "selUsableDateFrom_D","txtUsableDateTo_Y", "selUsableDateTo_M", "selUsableDateTo_D")){
				    return false;
				}
				
				xTmp = $("#txtUsableDateTo_Y").val() + "/" + $("#selUsableDateTo_M").val() + "/" + $("#selUsableDateTo_D").val();
				if (xTmp > cfNullToDefault($("#hidCurrent_UsableDateTo").val(), "<% = P_CON_DATE_ALL_9 %>")) {
					alert("取扱終了日が業者取扱終了日以前の日付を入力してください。");
				}
			}
		}
		break;
	case "DaiBunruiSelector":
		<%'*-- 大分類：必須ﾁｪｯｸ・空白チェック %>
		if ($("#idDaiBunruiSelector").length == 1) {
		    if (!cfValidateSelected_ById("idDaiBunruiSelector","大分類")) {
				return false;
			}
		}
		break;
	case "ChuBunruiSelector":
	        <%'*-- 中分類：空白チェック %>
	        if ($("#idChuBunruiSelector").length == 1) {
	            if (!cfValidateSelected_ById("idChuBunruiSelector","中分類","")) {
	                return false;
	            }
	        }
	        break;
	case "HaisouBumon":
	        <%'*-- 配送部門CD：空白チェック %>
	        if ($("#selHaisouBumon").length == 1) {
	            if (!cfValidateSelected_ById("selHaisouBumon","配送部門","")) {
	                return false;
	            }
	        }
	        break;
	case "JishaKanriKoumoku":
		<%'*-- 自社管理項目：不正文字ﾁｪｯｸ,桁数ﾁｪｯｸ %>
		if ($("#txtJishaKanriKoumoku").length == 1) {
			cfValidateSQL_ById("txtJishaKanriKoumoku");
			if (!cfValidateZenkakuLength_ById("txtJishaKanriKoumoku", 50)) {
				return false;
			}
		}
		break;
	case "GyoshaShokuzaiCd":
		<%'*-- 業者食材コード：必須ﾁｪｯｸ,食材ｺｰﾄﾞﾁｪｯｸ %>
		if ($("#txtGyoshaShokuzaiCd").length == 1) {
			if (!cfValidateIsSyokuzaiCd_ById("txtGyoshaShokuzaiCd", "業者食材コード", false)) {
				return false;
			}
		}
		break;
	case "GyoshaShokuzaiName":
		<%'*-- 業者食材名称：必須ﾁｪｯｸ,桁数ﾁｪｯｸ(50),カンマ入力ＮＧ %>
		if ($("#txtGyoshaShokuzaiName").length == 1) {
			if (!cfValidateIsBlank_ById("txtGyoshaShokuzaiName", "業者食材名称")) {
				return false;
			}
			if (!cfValidateZenkakuLength_ById("txtGyoshaShokuzaiName", 50)) {
				return false;
			}
			if (!cfValidateRejectComma_ById("txtGyoshaShokuzaiName")) {
				return false;
			}
		}
		break;
	case "GyoshaShokuzaiKanaName":
		<%'*-- 業者食材ｶﾅ名称：必須ﾁｪｯｸ,桁数ﾁｪｯｸ(50),カンマ入力ＮＧ %>
		if ($("#txtGyoshaShokuzaiKanaName").length == 1) {
			if (!cfValidateIsBlank_ById("txtGyoshaShokuzaiKanaName", "業者食材ｶﾅ名称")) {
				return false;
			}
			if (!cfValidateHankakuLength_ById("txtGyoshaShokuzaiKanaName", 30)) {
				return false;
			}
			if (!cfValidateRejectComma_ById("txtGyoshaShokuzaiKanaName")) {
				return false;
			}
		}
		break;
	case "KikakuName":
		<%'*-- 規格：不正文字ﾁｪｯｸ,桁数ﾁｪｯｸ %>
		if ($("#txtKikakuName").length == 1) {
			cfValidateSQL_ById("txtKikakuName");
			if (!cfValidateZenkakuLength_ById("txtKikakuName", 20)) {
				return false;
			}
		}
		break;
	case "KikakuKanaName":
		<%'*-- 規格ｶﾅ名称：不正文字ﾁｪｯｸ,桁数ﾁｪｯｸ %>
		if ($("#txtKikakuKanaName").length == 1) {
			cfValidateSQL_ById("txtKikakuKanaName");
			if (!cfValidateHankakuLength_ById("txtKikakuKanaName", 20)) {
				return false;
			}
		}
		break;
	case "OldHonbuBaika":
	case "OldTenpoBaika":
	case "OldHonbuBaika_2":
	case "OldTenpoBaika_2":
	case "OldHonbuBaika_3":
	case "OldTenpoBaika_3":
		<%'*-- 本部売価・店舗売価・本部売価(単価２)・店舗売価(単価２)・本部売価(単価３)・店舗売価(単価３)：必須ﾁｪｯｸ,数値ﾁｪｯｸ(8,2)・ﾏｲﾅｽﾁｪｯｸ・諸口要件 %>
		switch (vKey) {
		case "OldHonbuBaika":
			xName = "本部売価";
			xId = "txtOldHonbuBaika";
			xTmp = "<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU %>";
			break;
		case "OldTenpoBaika":
			xName = "店舗売価";
			xId = "txtOldTenpoBaika";
			xTmp = $("#selOldTenpoTankaTekiyouKubun").val();
			break;
		case "OldHonbuBaika_2":
			xName = "本部売価(単価２)";
			xId = "txtOldHonbuBaika_2";
			xTmp = "<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU %>";
			break;
		case "OldTenpoBaika_2":
			xName = "店舗売価(単価２)";
			xId = "txtOldTenpoBaika_2";
			xTmp = $("#selOldTenpoTankaTekiyouKubun_2").val();
			break;
		case "OldHonbuBaika_3":
			xName = "本部売価(単価３)";
			xId = "txtOldHonbuBaika_3";
			xTmp = "<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU %>";
			break;
		case "OldTenpoBaika_3":
			xName = "店舗売価(単価３)";
			xId = "txtOldTenpoBaika_3";
			xTmp = $("#selOldTenpoTankaTekiyouKubun_3").val();
			break;
		}
		$xObj = $("#" + xId);
		if ($xObj.length == 1) {
			if (!cfValidateIsBlank_ById(xId, xName)) {
				return false;
			}
			if (xTmp == "<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_UP_RATE %>") {
				if (!cfValidateIsNumeric2_ById(xId, 3, 2)) {
					return false;
				}
			} else {
				if (!cfValidateIsNumeric2_ById(xId, 7, 2)) {
					return false;
				}
			}
			if (!cfValidateMinus_ById(xId)) {
				return false;
			}
			xValue = $xObj.val() - 0;
			if (xValue == 0) {
				switch (xTmp) {
				case "<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU %>":
					xExistOldTankaZero = true;
					break;
				}
			} else {
				xExistOldTankaNotZero = true;
				var xShokuchiKubun = $("#hidShokuchiKubun").val();
				if ($("#selShokuchiKubun").length == 1) {
					xShokuchiKubun = $("#selShokuchiKubun").val();
				}
				if (xShokuchiKubun == "<% = P_CON_SHOKUCHI_KUBUN_SHOKUCHI %>") {
					alert("諸口の場合、単価は0を設定してください。");
					asFocus($xObj)
					return false;
				}
			}
		}
		break;
	case "NewHonbuBaika":
	case "NewTenpoBaika":
	case "NewHonbuBaika_2":
	case "NewTenpoBaika_2":
	case "NewHonbuBaika_3":
	case "NewTenpoBaika_3":
	case "Edit_NewHonbuBaika":
	case "Edit_NewHonbuBaika_2":
	case "Edit_NewHonbuBaika_3":
	case "Edit_NewTenpoBaika":
	case "Edit_NewTenpoBaika_2":
	case "Edit_NewTenpoBaika_3":
		<%'*-- 本部新売価・店舗新売価・本部新売価(単価２)・店舗新売価(単価２)・本部新売価(単価３)・店舗新売価(単価３)・新本部売価(編集用)・新店舗売価(編集用)：必須ﾁｪｯｸ,数値ﾁｪｯｸ(8,2)・諸口要件 %>
		switch (vKey) {
		case "NewHonbuBaika":
			xName = "本部新売価";
			xId = "txtNewHonbuBaika";
			xTmp = "<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU %>";
			xRequired = ($("#txtNewTankaBeginDate_Y").val() != "" || $("#selNewTankaBeginDate_M").val() != "" || $("#selNewTankaBeginDate_D").val() != "");
			break;
		case "NewTenpoBaika":
			xName = "店舗新売価";
			xId = "txtNewTenpoBaika";
			xTmp = $("#selNewTenpoTankaTekiyouKubun").val();
			xRequired = ($("#txtNewTankaBeginDate_Y").val() != "" || $("#selNewTankaBeginDate_M").val() != "" || $("#selNewTankaBeginDate_D").val() != "");
			break;
		case "NewHonbuBaika_2":
			xName = "本部新売価(単価２)";
			xId = "txtNewHonbuBaika_2";
			xTmp = "<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU %>";
			xRequired = ($("#txtNewTankaBeginDate_Y").val() != "" || $("#selNewTankaBeginDate_M").val() != "" || $("#selNewTankaBeginDate_D").val() != "");
			break;
		case "NewTenpoBaika_2":
			xName = "店舗新売価(単価２)";
			xId = "txtNewTenpoBaika_2";
			xTmp = $("#selNewTenpoTankaTekiyouKubun_2").val();
			xRequired = ($("#txtNewTankaBeginDate_Y").val() != "" || $("#selNewTankaBeginDate_M").val() != "" || $("#selNewTankaBeginDate_D").val() != "");
			break;
		case "NewHonbuBaika_3":
			xName = "本部新売価(単価３)";
			xId = "txtNewHonbuBaika_3";
			xTmp = "<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU %>";
			xRequired = ($("#txtNewTankaBeginDate_Y").val() != "" || $("#selNewTankaBeginDate_M").val() != "" || $("#selNewTankaBeginDate_D").val() != "");
			break;
		case "NewTenpoBaika_3":
			xName = "店舗新売価(単価３)";
			xId = "txtNewTenpoBaika_3";
			xTmp = $("#selNewTenpoTankaTekiyouKubun_3").val();
			xRequired = ($("#txtNewTankaBeginDate_Y").val() != "" || $("#selNewTankaBeginDate_M").val() != "" || $("#selNewTankaBeginDate_D").val() != "");
			break;
		case "Edit_NewHonbuBaika":
			xName = "新本部売価";
			xId = "txtEdit_NewHonbuBaika";
			xTmp = "<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU %>";
			xRequired = true;
			break;
		case "Edit_NewHonbuBaika_2":
			xName = "新本部売価(単価２)";
			xId = "txtEdit_NewHonbuBaika_2";
			xTmp = "<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU %>";
			xRequired = true;
			break;
		case "Edit_NewHonbuBaika_3":
			xName = "新本部売価(単価３)";
			xId = "txtEdit_NewHonbuBaika_3";
			xTmp = "<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU %>";
			xRequired = true;
			break;
		case "Edit_NewTenpoBaika":
			xName = "新店舗売価";
			xId = "txtEdit_NewTenpoBaika";
			xTmp = $("#selEdit_NewTenpoTankaTekiyouKubun").val();
			xRequired = true;
			break;
		case "Edit_NewTenpoBaika_2":
			xName = "新店舗売価(単価２)";
			xId = "txtEdit_NewTenpoBaika_2";
			xTmp = $("#selEdit_NewTenpoTankaTekiyouKubun_2").val();
			xRequired = true;
			break;
		case "Edit_NewTenpoBaika_3":
			xName = "新店舗売価(単価３)";
			xId = "txtEdit_NewTenpoBaika_3";
			xTmp = $("#selEdit_NewTenpoTankaTekiyouKubun_3").val();
			xRequired = true;
			break;
		}
		$xObj = $("#" + xId);
		if ($xObj.length == 1) {
			if (xRequired) {
				if (!cfValidateIsBlank_ById(xId, xName)) {
					return false;
				}
			}
			if ($xObj.val() != "") {
				if (xTmp == "<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_UP_RATE %>") {
					if (!cfValidateIsNumeric2_ById(xId, 3, 2)) {
						return false;
					}
				} else {
					if (!cfValidateIsNumeric2_ById(xId, 7, 2)) {
						return false;
					}
				}
				if (!cfValidateMinus_ById(xId)) {
					return false;
				}
				xValue = $xObj.val() - 0;
				if (xValue == 0) {
					switch (xTmp) {
					case "<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU %>":
						xExistNewTankaZero = true;
						break;
					}
				} else {
					xExistNewTankaNotZero = true;
					var xShokuchiKubun = $("#hidShokuchiKubun").val();
					if ($("#selShokuchiKubun").length == 1) {
						xShokuchiKubun = $("#selShokuchiKubun").val();
					}
					if (xShokuchiKubun == "<% = P_CON_SHOKUCHI_KUBUN_SHOKUCHI %>") {
						alert("諸口の場合、単価は0を設定してください。");
						asFocus($xObj)
						return false;
					}
				}
			}
		}
		break;
	case "OldTankaZero":
		<%'*-- 旧売価：単価０円ﾁｪｯｸ %>
		if (xExistOldTankaZero && xExistOldTankaNotZero) {
			alert("売価の設定でいずれかの売価を０設定した場合、その他の売価項目は０以外設定できません。※旧売価情報");
			asFocus($("#txtOldHonbuBaika"))
			return false;
		}
		break;
	case "NewTankaZero":
		<%'*-- 新売価：単価０円ﾁｪｯｸ %>
		if (xExistNewTankaZero && xExistNewTankaNotZero) {
			alert("売価の設定でいずれかの売価を０設定した場合、その他の売価項目は０以外設定できません。※新売価情報");
			asFocus($("#txtNewHonbuBaika"))
			return false;
		}
		break;
	case "OldTenpoTankaTekiyouKubun":
		<%'*-- 店舗旧単価適用区分：一致ﾁｪｯｸ(警告のみ) %>
		$xObj = $("#selOldTenpoTankaTekiyouKubun");
		xTmp = $xObj.val();
		if ($("#hidEnableTanka_2").val() == "1") {
			if (xTmp != $("#selOldTenpoTankaTekiyouKubun_2").val()) {
				if (confirm("単価適用区分が異なりますがよろしいですか？※旧売価情報")) {
					break;
				} else {
					asFocus($xObj)
					return false;
				}
			}
		}
		if ($("#hidEnableTanka_3").val() == "1") {
			if (xTmp != $("#selOldTenpoTankaTekiyouKubun_3").val()) {
				if (confirm("単価適用区分が異なりますがよろしいですか？※旧売価情報")) {
					break;
				} else {
					asFocus($xObj)
					return false;
				}
			}
		}
		break;
	case "NewTenpoTankaTekiyouKubun":
		<%'*-- 店舗新単価適用区分：一致ﾁｪｯｸ(警告のみ) %>
		$xObj = $("#selNewTenpoTankaTekiyouKubun");
		xTmp = $xObj.val();
		if ($("#hidEnableTanka_2").val() == "1") {
			if (xTmp != $("#selNewTenpoTankaTekiyouKubun_2").val()) {
				if (confirm("単価適用区分が異なりますがよろしいですか？※新売価情報")) {
					break;
				} else {
					asFocus($xObj);
					return false;
				}
			}
		}
		if ($("#hidEnableTanka_3").val() == "1") {
			if (xTmp != $("#selNewTenpoTankaTekiyouKubun_3").val()) {
				if (confirm("単価適用区分が異なりますがよろしいですか？※新売価情報")) {
					break;
				} else {
					asFocus($xObj);
					return false;
				}
			}
		}
		break;
	case "NewTankaBeginDate":
	case "NewHanseihinBeginDate":
	case "NewFurikaeTankaBeginDate":
	case "HanseihinUsableBeginDateFrom":
	case "HanseihinUsableBeginDateTo":
		<%'*-- 新単価開始日・新半製品開始日・新振替単価開始日・半製品取扱開始日・半製品取扱終了日：日付ﾁｪｯｸ,範囲ﾁｪｯｸ %>
		xRequired = false;
		switch (vKey) {
		case "NewTankaBeginDate":
			xName = "新単価開始日";
			xIdYear  = "txtNewTankaBeginDate_Y";
			xIdMonth = "selNewTankaBeginDate_M";
			xIdDate  = "selNewTankaBeginDate_D";
			if ($("#txtNewHonbuBaika").val() - 0 != 0 || $("#txtNewTenpoBaika").val() - 0 != 0) {
				xRequired = true;
			}
			if ($("#hidEnableTanka_2").val() == "1") {
				if ($("#txtNewHonbuBaika_2").val() - 0 != 0 || $("#txtNewTenpoBaika_2").val() - 0 != 0) {
					xRequired = true;
				}
			}
			if ($("#hidEnableTanka_3").val() == "1") {
				if ($("#txtNewHonbuBaika_3").val() - 0 != 0 || $("#txtNewTenpoBaika_3").val() - 0 != 0) {
					xRequired = true;
				}
			}
			break;
		case "NewHanseihinBeginDate":
			xName = "新半製品開始日";
			xIdYear  = "txtNewHanseihinBeginDate_Y";
			xIdMonth = "selNewHanseihinBeginDate_M";
			xIdDate  = "selNewHanseihinBeginDate_D";
			if ($("#txtNewHanseihinGenka").val() - 0 != 0) {
				xRequired = true;
			}
			break;
		case "NewFurikaeTankaBeginDate":
			xName = "新振替単価開始日";
			xIdYear  = "txtNewFurikaeTankaBeginDate_Y";
			xIdMonth = "selNewFurikaeTankaBeginDate_M";
			xIdDate  = "selNewFurikaeTankaBeginDate_D";
			if ($("#txtNewFurikaeTanka").val() - 0 != 0) {
				xRequired = true;
			}
			break;
		case "HanseihinUsableBeginDateFrom":
			xName = "半製品取扱開始日";
			xIdYear  = "txtHanseihinUsableBeginDateFrom_Y";
			xIdMonth = "selHanseihinUsableBeginDateFrom_M";
			xIdDate  = "selHanseihinUsableBeginDateFrom_D";
			break;
		case "HanseihinUsableBeginDateTo":
			xName = "半製品取扱終了日";
			xIdYear  = "txtHanseihinUsableBeginDateTo_Y";
			xIdMonth = "selHanseihinUsableBeginDateTo_M";
			xIdDate  = "selHanseihinUsableBeginDateTo_D";
	        if(!cfValidateDateCompare_ById("txtHanseihinUsableBeginDateFrom_Y", "selHanseihinUsableBeginDateFrom_M", "selHanseihinUsableBeginDateFrom_D",
	            "txtHanseihinUsableBeginDateTo_Y", "selHanseihinUsableBeginDateTo_M", "selHanseihinUsableBeginDateTo_D")){
	            return false;
	        }
			break;
		}
		if (!xRequired) {
			xRequired = ($("#" + xIdYear).val() != "" || $("#" + xIdMonth).val() != "" || $("#" + xIdDate).val() != "");
		}
		if ($("#" + xIdYear).length == 1) {
			if (xRequired) {
				if (!cfValidateIsBlank_ById(xIdYear, xName)) {
					return false;
				}
				if (!cfValidateIsDate_ById(xIdYear, xIdMonth, xIdDate)) {
					return false;
				}
				xTmp = $("#" + xIdYear).val() - 0;
				if (xTmp < 1900 || xTmp > 2999) {
					alert(MSG_ERR012);
					asFocus($("#" + xIdYear))
					return false;
				}
			}
		}
		break;
	case "Edit_NewTankaBeginDate":
		<%'*-- 新単価開始日 ※編集用：日付ﾁｪｯｸ,範囲ﾁｪｯｸ,大小ﾁｪｯｸ %>
		<% If Not(apblnEnableReflectTanka) Then %>
		alert("登録済みの新単価開始日が未来の日付で、まだ適用されていないため、単価の反映はできません。");
		return false;
		<% Else %>
		xName = "新単価開始日";
		xIdYear  = "txtEdit_NewTankaBeginDate_Y";
		xIdMonth = "selEdit_NewTankaBeginDate_M";
		xIdDate  = "selEdit_NewTankaBeginDate_D";
		<% End If %>
		if ($("#" + xIdYear).length == 1) {
			if (!cfValidateIsBlank_ById(xIdYear, xName)) {
				return false;
			}
			if (!cfValidateIsDate_ById(xIdYear, xIdMonth, xIdDate)) {
				return false;
			}
			xTmp = $("#" + xIdYear).val() - 0;
			if (xTmp < 1900 || xTmp > 2999) {
				alert(MSG_ERR012);
				asFocus($("#" + xIdYear))
				return false;
			}
			<%'登録データの新単価開始日 < 単価変更入力の新単価開始日 であること %>
			xTmp = $("#" + xIdYear).val() + "/" + $("#" + xIdMonth).val() + "/" +$("#" + xIdDate).val();
			if ("<% = apstrOld_NewTankaBeginDate %>" >= xTmp) {
				alert("登録しようとしている新単価開始日は、登録済みの新単価開始日以前の日付となるため、単価の反映はできません。");
				asFocus($("#" + xIdYear))
				return false;
			}
		}
		break;
	case "HacchuIrisu":
	case "HacchuIrisu_2":
	case "HacchuIrisu_3":
	case "HonbuHacchuIrisu":
		<%'*-- 発注入数・発注入数(単価２)・発注入数(単価３)・(本部)発注入数：必須ﾁｪｯｸ,数値ﾁｪｯｸ(6,3) %>
		switch (vKey) {
		case "HacchuIrisu":
			xName = "発注入数";
			xId = "txtHacchuIrisu";
			break;
		case "HacchuIrisu_2":
			xName = "発注入数(単価２)";
			xId = "txtHacchuIrisu_2";
			break;
		case "HacchuIrisu_3":
			xName = "発注入数(単価３)";
			xId = "txtHacchuIrisu_3";
			break;
		case "HonbuHacchuIrisu":
			xName = "発注入数";
			xId = "txtHonbuHacchuIrisu";
			break;
		}
		if ($("#" + xId).length == 1) {
			if (!cfValidateIsBlank_ById(xId, xName)) {
				return false;
			}
			if (!cfValidateIsNumeric2_ById(xId, 6, 3)) {
				return false;
			}
			if (!cfValidateMinus_ById(xId)) {
				return false;
			}
			var $HacchuIrisu = $("#" + xId)
			if ($HacchuIrisu.val() <= 0) {
				alert(xName + "に0以下の数値は入力できません。");
				if(!$HacchuIrisu.attr("disabled")){
					asFocus($HacchuIrisu);
				}
				return false;
			}
		}
		break;
	case "ShokuzaiBikou":
	case "ShokuzaiBikou_2":
	case "ShokuzaiBikou_3":
		<%'*-- 食材備考：不正文字ﾁｪｯｸ,桁数ﾁｪｯｸ %>
		switch (vKey) {
		case "ShokuzaiBikou":
			xId = "txtShokuzaiBikou";
			break;
		case "ShokuzaiBikou_2":
			xId = "txtShokuzaiBikou_2";
			break;
		case "ShokuzaiBikou_3":
			xId = "txtShokuzaiBikou_3";
			break;
		}
		if ($("#" + xId).length == 1) {
			cfValidateSQL_ById(xId);
			if (!cfValidateZenkakuLength_ById(xId, 100)) {
				return false;
			}
		}
		break;
	case "OldHanseihinGenka":
		<%'*-- 半製品原価：数値ﾁｪｯｸ(8,2) %>
		if ($("#txtOldHanseihinGenka").length == 1) {
			if ($("#txtOldHanseihinGenka").val() != "") {
				if (!cfValidateIsNumeric2_ById("txtOldHanseihinGenka", 8, 2)) {
					return false;
				}
				if (!cfValidateMinus_ById("txtOldHanseihinGenka")) {
					return false;
				}
			}
		}
		break;
	case "NewHanseihinGenka":
		<%'*-- 新半製品原価：数値ﾁｪｯｸ(8,2) %>
		if ($("#txtNewHanseihinGenka").length == 1) {
			if ($("#txtNewHanseihinGenka").val() != "") {
				if (!cfValidateIsNumeric2_ById("txtNewHanseihinGenka", 8, 2)) {
					return false;
				}
				if (!cfValidateMinus_ById("txtNewHanseihinGenka")) {
					return false;
				}
			}
		}
		break;
	case "ChouriRate":
		<%'*-- 調理倍率：必須ﾁｪｯｸ,数値ﾁｪｯｸ(6,3) %>
		if ($("#txtChouriRate").length == 1) {
			if (!cfValidateIsBlank_ById("txtChouriRate", "調理倍率")) {
				return false;
			}
			if (!cfValidateIsNumeric2_ById("txtChouriRate", 6, 3)) {
				return false;
			}
			if (!cfValidateMinus_ById("txtChouriRate")) {
				return false;
			}
		}
		break;
	case "HaikiRate":
		<%'*-- 廃棄率：必須ﾁｪｯｸ,数値ﾁｪｯｸ(2,1) %>
		if ($("#txtHaikiRate").length == 1) {
			if (!cfValidateIsBlank_ById("txtHaikiRate", "廃棄率")) {
				return false;
			}
			if (!cfValidateIsNumeric2_ById("txtHaikiRate", 2, 1)) {
				return false;
			}
			if (!cfValidateMinus_ById("txtHaikiRate")) {
				return false;
			}
		}
		break;
	case "OldFurikaeTanka":
		<%'*-- 振替単価：必須ﾁｪｯｸ,数値ﾁｪｯｸ(8,2) %>
		if ($("#txtOldFurikaeTanka").length == 1) {
			if (!cfValidateIsBlank_ById("txtOldFurikaeTanka", "振替単価")) {
				return false;
			}
			if ($("#selOldFurikaeTankaTekiyouKubun").val() == "<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_UP_RATE %>") {
				if (!cfValidateIsNumeric2_ById("txtOldFurikaeTanka", 3, 2)) {
					return false;
				}
			} else {
				if (!cfValidateIsNumeric2_ById("txtOldFurikaeTanka", 8, 2)) {
					return false;
				}
			}
			if (!cfValidateMinus_ById("txtOldFurikaeTanka")) {
				return false;
			}
		}
		break;
	case "NewFurikaeTanka":
		<%'*-- 新振替単価：必須ﾁｪｯｸ,数値ﾁｪｯｸ(8,2) %>
		if ($("#txtNewFurikaeTanka").length == 1) {
			if ($("#txtNewFurikaeTankaBeginDate_Y").val() != "" || $("#selNewFurikaeTankaBeginDate_M").val() != "" || $("#selNewFurikaeTankaBeginDate_D").val() != "") {
				if (!cfValidateIsBlank_ById("txtNewFurikaeTanka", "新振替単価")) {
					return false;
				}
			}
			if ($("#selNewFurikaeTankaTekiyouKubun").val() == "<% = P_CON_TENPO_TANKA_TEKIYOU_KUBUN_UP_RATE %>") {
				if (!cfValidateIsNumeric2_ById("txtNewFurikaeTanka", 3, 2)) {
					return false;
				}
			} else {
				if (!cfValidateIsNumeric2_ById("txtNewFurikaeTanka", 8, 2)) {
					return false;
				}
			}
			if (!cfValidateMinus_ById("txtNewFurikaeTanka")) {
				return false;
			}
		}
		break;
	case "ReflectTanka":
	case "ReflectTanka_2":
	case "ReflectTanka_3":
		<% If apintDefault_ShoriMode = P_CON_SHORI_MODE_SHOKUZAI_SHONIN Or apintDefault_ShoriMode = P_CON_SHORI_MODE_KIGYO_SHOKUZAI_SHOKUZAI Then %>
		<%'*-- 単価変更反映：反映漏れ警告 %>
		if ($("#hidModifyData").val() == "0") {
			if ($("#txtEdit_NewTankaBeginDate_Y").val() != "" || $("#selEdit_NewTankaBeginDate_M").val() != "" || $("#selEdit_NewTankaBeginDate_D").val() != "") {
				xTmp = "単価変更反映されていませんがよろしいですか（単価%1）？\n"
				xTmp = xTmp + "単価変更を反映させるためには、「キャンセル」を押し、\n"
				xTmp = xTmp + "食材単価変更支援の「単価変更反映」ボタンを押してください。";
				switch (vKey) {
				case "ReflectTanka":
					if ($("#txtEdit_NewHonbuBaika").val() != "" || $("#txtEdit_NewTenpoBaika").val() != "") {
						if (!confirm(xTmp.replace("%1", "１"))) {
							return false;
						}
					}
					break;
				case "ReflectTanka_2":
					if ($("#txtEdit_NewHonbuBaika_2").val() != "" || $("#txtEdit_NewTenpoBaika_2").val() != "") {
						if (!confirm(xTmp.replace("%1", "２"))) {
							return false;
						}
					}
					break;
				case "ReflectTanka_3":
					if ($("#txtEdit_NewHonbuBaika_3").val() != "" || $("#txtEdit_NewTenpoBaika_3").val() != "") {
						if (!confirm(xTmp.replace("%1", "３"))) {
							return false;
						}
					}
					break;
				}
			}
		}
		<% End If %>
		break;
	}
	return true;
}
<%
'************************************************************************
'*  JS関数名    : afValidate_HaisouPattern
'*  機能概要    : 配送パターン変更時の処理
'*  引数        : vKey : 項目指定用キー
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
%>
function afValidate_HaisouPattern(vKey) {
	var xJQueryObj;
	var xTempList;
	var xHaisouPatternCd;
	switch (vKey) {
	case "HaisouPatternCd":
		xJQueryObj = $("#selHaisouPatternCd")
		xTempList = $("#hidOptionalHaisouPattern").val();
		break;
	case "HonbuHaisouPatternCd":
		xJQueryObj = $("#selHonbuHaisouPatternCd")
		xTempList = $("#hidHonbuOptionalHaisouPattern").val();
		break;
	}
	if (xJQueryObj.length == 1) {
	    if (xJQueryObj.is(":visible")){
	        if (!cfValidateSelected_jQueryObj(xJQueryObj,"配送パターン","")) {
	            return false;
	        }
	    }
		xHaisouPatternCd = xJQueryObj.val();
		var xstrCodeList = xTempList.split(",");
		for (xIdx in xstrCodeList) {
			if (xHaisouPatternCd == xstrCodeList[xIdx]) {
				alert("選択の配送パターンは、追加配送パターンとして設定済みです。");
				asFocus(xJQueryObj);
				return false;
			}
		}
	}
	return true;
}
<%
'************************************************************************
'*  JS関数名    : asFocus
'*  機能概要    : フォーカス設定用
'*  引数        : xJQueryObj:jQueryオブジェクト
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
%>
function asFocus(xJQueryObj) {
	<% If cfEqDeviceType(G_CON_DEVICE_ANDROID) Then %>
	setTimeout(function(){xJQueryObj.focus();}, 600);
	<% Else %>
	xJQueryObj.focus();
	<% End If %>
}
<%
'************************************************************************
'*  JS関数名    : asOpenShohinWindow()
'*  機能概要    : FDB商品情報登録画面表示処理
'*  引数        : vName : コマンドボタン名称（"imgCmdRegistShohinInfo" or "imgCmdShowShohinInfo"）
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 14.6.20  「M_食材登録ﾙｰﾙ.商品情報管理更新権限区分」追加対応 by 森川
'************************************************************************
%>
var apWindowShohinInfo;
function asOpenShohinWindow(vName) {
var xProgramName;   <%'遷移先画面名 %>
    <%'商品情報管理区分が「対象外」の場合は処理を抜ける %>
    var xintShohinInfoKanriKubun;
    if ($("input[name=rdoShohinInfoKanri]").length>0){
        xintShohinInfoKanriKubun = $("input[name=rdoShohinInfoKanri]:checked").val();
    }else{
        xintShohinInfoKanriKubun = $("#hidShohinInfoKanriKubun").val();
    }
    if (xintShohinInfoKanriKubun == "<%=P_CON_SHOHININFO_KANRI_KUBUN_NOTCOVERED %>"){
        switch(vName) {
	    case "imgCmdRegistShohinInfo":
		    xProgramName = '商品情報登録';
		    break;
	    case "imgCmdShowShohinInfo":
		    xProgramName = '商品情報表示';
		    break;
	    }
        alert("商品情報管理区分が対象外のため" + xProgramName + "はできません");
        return;
    }
    
	if (apWindowShohinInfo != null && !apWindowShohinInfo.closed) {
		apWindowShohinInfo.close();
	}
	apWindowShohinInfo
		= window.open("../../../food/common_t/vbs_null.asp"
					, "WindowShohinInfo"
					, "width=1010,height=650,toolbar=no,menubar=no,location=no,scrollbars=yes,status=yes,resizable=yes");
	switch(vName) {
	case "imgCmdRegistShohinInfo":
		frmOpenRegistShohinInfo.submit();
		break;
	case "imgCmdShowShohinInfo":
		frmOpenShowShohinInfo.submit();
		break;
	}
	return true;
}

<%
'************************************************************************
'*  JS関数名    : asOpenConfigWindow()
'*  機能概要    : 設定系画面表示処理
'*  引数        : vName : コマンドボタン名称（"imgCmdRegistGyoshaShokuzai" or "imgCmdSettingShiiresaki"）
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
%>
var apWindowConfig;
function asOpenConfigWindow(vName) {
	switch(vName) {
	case "imgCmdRegistGyoshaShokuzai":
		break;
	case "imgCmdSettingShiiresaki":
		break;
	}
	if (apWindowConfig != null && !apWindowConfig.closed) {
		apWindowConfig.close();
	}
	apWindowConfig
		= window.open("../../../food/common_t/vbs_null.asp"
					, "WindowConfig"
					, "width=1000,height=600,toolbar=no,menubar=no,location=no,scrollbars=yes,status=yes,resizable=yes");
	switch(vName) {
	case "imgCmdRegistGyoshaShokuzai":
		frmOpenRegistGyoshaShokuzai.hidKigyoShokuzaiCd.value = $("#hidKigyoShokuzaiCd").val();
		frmOpenRegistGyoshaShokuzai.hidStartMode.value = 2;
		frmOpenRegistGyoshaShokuzai.submit();
		break;
	case "imgCmdSettingShiiresaki":
		frmOpenSettingShiiresaki.hidStartMode.value = 2;
		frmOpenSettingShiiresaki.submit();
		break;
	}
}

<%
'************************************************************************
'*  JS関数名    : asOpenGyotaiTenpoListWindow()
'*  機能概要    : 業態店舗リスト画面表示処理
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
%>
function asOpenGyotaiTenpoListWindow() {
	if (apWindowConfig != null && !apWindowConfig.closed) {
		apWindowConfig.close();
	}
	apWindowConfig
		= window.open("../../../food/common_t/vbs_null.asp"
					, "WindowConfig"
					, "width=800,height=600,toolbar=no,menubar=no,location=no,scrollbars=yes,status=yes,resizable=yes");
	frmOpenGyotaiTenpoList.hidStartMode.value = 2;
	frmOpenGyotaiTenpoList.submit();
}

<%
'************************************************************************
'*  JS関数名    : asOnUnload()
'*  機能概要    : アンロード時処理
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
%>
function asOnUnload() {
	if (apWindowShohinInfo != null && !apWindowShohinInfo.closed) {
		apWindowShohinInfo.close();
	}
	if (apWindowConfig != null && !apWindowConfig.closed) {
		apWindowConfig.close();
	}
}

<%
'************************************************************************
'*  JS関数名    : asOpenPopupOptionalHaisouPatternLayer()
'*  機能概要    : 追加配送パターン設定レイヤ画面画面表示処理
'*  引数        : vBtnName : ボタン名称（"imgAddOptionalHaisouPattern" or "imgAddHonbuOptionalHaisouPattern"）
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
%>
function asOpenPopupOptionalHaisouPatternLayer(vBtnName) {
	<%'明細Divをクリア %>
	$("#idOptionalHaisouPatternLayerMeisai").html("");
	$("#idOptionalHaisouPatternLayer").hide();
	<%'ajaxWait画像を表示 %>
	afAjaxWaitShow();
	<%'Ajax実行 %>
	var xDataMap = {
		  strLogName : "<% = apstrLogName %>"
		, strBtnName : vBtnName
	}
	switch (vBtnName) {
	case "imgAddOptionalHaisouPattern":
		xDataMap["lngShiiresakiCd"] = $("#selShiiresakiCd").val();
		xDataMap["intHaisouPatternCd"] = $("#selHaisouPatternCd").val();
		xDataMap["strOptionalHaisouPattern"] = $("#hidOptionalHaisouPattern").val();
		break;
	case "imgAddHonbuOptionalHaisouPattern":
		xDataMap["intHonbuHaisouPatternCd"] = $("#selHonbuHaisouPatternCd").val();
		xDataMap["strHonbuOptionalHaisouPattern"] = $("#hidHonbuOptionalHaisouPattern").val();
		break;
	}
	asDebugShowMap(xDataMap, "asOpenPopupOptionalHaisouPatternLayer");
	csAspitLoad({
	    selector   : "#idOptionalHaisouPatternLayerMeisai"
        ,name       : "asOpenPopupOptionalHaisouPatternLayer"
        ,procid     : "<%=SESSION("PROCID")%>"
        ,url        : "../tmf430/optionalHaisouPattern_layer_ajax.asp"
        ,data       : xDataMap
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            <%'レイヤーを表示%>
            afShowLayer("idOptionalHaisouPatternLayer");
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            <%'ajaxエラー%>
            afShowMessage("<%= MSG_ERR057%>");
            <%If apblnConst_DebugMode Then%>
            <%'エラー内容をHTML表示%>
            $("#idOptionalHaisouPatternLayerMeisai").html(responseText);
            $("#idOptionalHaisouPatternLayerMeisai").show();
            afShowLayer("idOptionalHaisouPatternLayer");
            <%End If%>
        }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            <%'ajaxWait画面非表示化%>
            afAjaxWaitHide();
        }
	});

}

<%
'************************************************************************
'*  JS関数名    : asSaveOptionalHaisouPattern()
'*  機能概要    : 追加配送パターン設定の仮保存処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
%>
function asSaveOptionalHaisouPattern() {
	var xCount = 0;
	var xstrCheckCodeList = new Array();
	var xstrCheckNameList = new Array();
	$("input.chkHaisouPattern_Flg:checked").each(function() {
		xstrCheckCodeList.push($("#hidHaisouPatternCode_" + $(this).val()).val());
		xstrCheckNameList.push($("#hidHaisouPatternName_" + $(this).val()).val());
		xCount++;
	});
	if (xCount > 4) {
		alert("追加配送パターンの選択は４つまでです。");
		return;
	}
	switch ($("#hidHaisouPattern_BtnName").val()) {
	case "imgAddOptionalHaisouPattern":
		$("#hidOptionalHaisouPattern").val(xstrCheckCodeList.join());
		$("#idOptionalHaisouPattern").text(xstrCheckNameList.join());
		break;
	case "imgAddHonbuOptionalHaisouPattern":
		$("#hidHonbuOptionalHaisouPattern").val(xstrCheckCodeList.join());
		$("#idHonbuOptionalHaisouPattern").text(xstrCheckNameList.join());
		break;
	}
	$("#idOptionalHaisouPatternLayerMeisaiData").hide();
	$("#idOptionalHaisouPatternLayerMeisaiMessage").show();
}

// -->
</script>
<%
End Sub
%>
