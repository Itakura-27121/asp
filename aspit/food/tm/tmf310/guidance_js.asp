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
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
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
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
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
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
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
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
function asOnChangeGuidanceSelect(vId) {
	if (vId == "<% = P_CON_GUIDANCE_FINISH %>") {
		return false;
	}
	if (afValidateGuidance(vId)) {
		asGuidanceAction(vId, false, null);
	} else {
		alert("指定された項目は選択できません");
		$("#selGuidanceSelection").val(apGuidanceId);
		return false;
	}
}
<%
'************************************************************************
'*  JS関数名    : afValidateGuidance_
'*  機能概要    : ガイダンスセレクトの変更内容判定処理
'*  引数        : vId : 識別ID
'*  戻り値      : 適正な場合true
'*  備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
function afValidateGuidance(vId) {
	<%if apintRecipePhase = P_CON_SHORI_MODE_MENU then%>
	<%'ﾒﾆｭｰﾚｼﾋﾟ%>
		var xMeisaiTani = $("input[name=rdoMeisaiTani]:checked").val();
		switch (xMeisaiTani) {
		case "<% = P_CON_MENUTANI_GYOTAI %>":
			if (vId - 0 == <% = P_CON_GUIDANCE_TENPO %>) {
				return false;
			}
			break;
		case "<% = P_CON_MENUTANI_TENPO %>":
			if (vId - 0 == <% = P_CON_GUIDANCE_GYOTAI %>) {
				return false;
			}
			break;
		}
	<%else%>
	<%'半製品ﾚｼﾋﾟ%>
		var xRecipeTani = $("input[name=rdoRecipeTani]:checked").val();
		switch (xRecipeTani) {
		case "<% = P_CON_HANSEIHIN_RECIPETANI_KIGYO %>":
			if (vId - 0 == <% = P_CON_GUIDANCE_TENPO %>) {
				return false;
			}
			break;
		}
	<%end if%>
	return true;
}
<%
'************************************************************************
'*  JS関数名    : asActionFormForGuidance
'*  機能概要    : 画面アクションに対するガイダンスの変更処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
function asActionFormForGuidance() {
	if (!apblnDisplayGuidance) {
		return;
	}
	switch ($(document.activeElement).attr("name")) {
		<%if apintRecipePhase = P_CON_SHORI_MODE_MENU then%>
		<%'ﾒﾆｭｰﾚｼﾋﾟ%>
			case "rdoMeisaiTani":
				asGuidanceAction(<% = P_CON_GUIDANCE_MEISAITANI %>, false, null);
				break;
			case "selGyotaiList":
				asGuidanceAction(<% = P_CON_GUIDANCE_GYOTAI %>, false, null);
				break;
			case "selTenpoList":
				asGuidanceAction(<% = P_CON_GUIDANCE_TENPO %>, false, null);
				break;
			case "selMenuGroup":
				asGuidanceAction(<% = P_CON_GUIDANCE_MENUGROUP %>, false, null);
				break;
			case "selMenuBumon":
				asGuidanceAction(<% = P_CON_GUIDANCE_MENUBUMON %>, false, null);
				break;
			case "selMenuBunrui1":
				asGuidanceAction(<% = P_CON_GUIDANCE_MENUBUNRUI1 %>, false, null);
				break;
			case "selMenuBunrui2":
				asGuidanceAction(<% = P_CON_GUIDANCE_MENUBUNRUI2 %>, false, null);
				break;
			case "txtMenuCodeFrom":
			case "txtMenuCodeTo":
			case "txtMenuCodeTextArea":
			case "rdoMenuCode":
				asGuidanceAction(<% = P_CON_GUIDANCE_MENUCODE %>, false, null);
				break;
			case "txtMenuName":
				asGuidanceAction(<% = P_CON_GUIDANCE_MENUMEISYO %>, false, null);
				break;
			case "Taisyo_Year":
			case "Taisyo_Month":
			case "Taisyo_Day":
			case "Calender":
				asGuidanceAction(<% = P_CON_GUIDANCE_TAISYOBI %>, false, null);
				break;
			case "SyokuzaiShitei":
				asGuidanceAction(<% = P_CON_GUIDANCE_SYOKUZAISITEI %>, false, null);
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
	<%else%>
			case "rdoRecipeTani":
				asGuidanceAction(<% = P_CON_GUIDANCE_HANSEIHIN_RECIPETANI %>, false, null);
				break;
			case "selTenpoList":
				asGuidanceAction(<% = P_CON_GUIDANCE_HANSEIHIN_TENPO %>, false, null);
				break;
			case "txtMenuCodeFrom":
			case "txtMenuCodeTo":
			case "txtMenuCodeTextArea":
			case "rdoMenuCode":
				asGuidanceAction(<% = P_CON_GUIDANCE_HANSEIHIN_CODE %>, false, null);
				break;
			case "txtMenuName":
				asGuidanceAction(<% = P_CON_GUIDANCE_HANSEIHIN_MEISYO %>, false, null);
				break;
			case "selDaiBunrui":
				asGuidanceAction(<% = P_CON_GUIDANCE_HANSEIHIN_DAIBUNRUI %>, false, null);
				break;
			case "selChuBunrui":
				asGuidanceAction(<% = P_CON_GUIDANCE_HANSEIHIN_CHUBUNRUI %>, false, null);
				break;
			case "rdoHaisobumonTani":
				asGuidanceAction(<% = P_CON_GUIDANCE_HANSEIHIN_HAISOBUMON %>, false, null);
				break;
			case "idTaisyoYear":
			case "idTaisyoMonth":
			case "idTaisyoDay":
			case "Calender":
				asGuidanceAction(<% = P_CON_GUIDANCE_HANSEIHIN_TAISYOBI %>, false, null);
				break;
			case "SyokuzaiShitei":
				asGuidanceAction(<% = P_CON_GUIDANCE_HANSEIHIN_SYOKUZAISITEI %>, false, null);
				break;
			case "txtSyokuzaiCode_From":
			case "txtSyokuzaiCode_To":
			case "txtSyokuzaiCode":
			case "rdoSyokuzaiCode":
				asGuidanceAction(<% = P_CON_GUIDANCE_HANSEIHIN_SYOKUZAICODE %>, false, null);
				break;
			case "txtSyokuzaiName":
				asGuidanceAction(<% = P_CON_GUIDANCE_HANSEIHIN_SYOKUZAIMEISYO %>, false, null);
				break;
	<%end if%>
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
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
var apGuidanceId = <% = P_CON_GUIDANCE_FIRST %>;
var apGuidanceCmd = "Default";
function asGuidanceAction(vId, vNextFlg, vValue) {

	<%'現在のガイダンスHTMLの非表示化 %>
	$(".divGuidance_" + apGuidanceId).hide();

	<%'現在の選択ラベルの色を戻す %>
	$("#thSearch_" + apGuidanceId).removeClass("cell_header_select");

	if (vId != null) {
		apGuidanceId = vId - 0;
	}

	<%if apintRecipePhase = P_CON_SHORI_MODE_MENU then%>
	<%'ﾒﾆｭｰﾚｼﾋﾟ%>
		var xMeisaiTani = $("input[name=rdoMeisaiTani]:checked").val();
		
		<%'次のIDの取得 %>
		if (vNextFlg) {
			switch (apGuidanceId) {
			case <% = P_CON_GUIDANCE_FIRST %>:	<%'初期表示 %>
				apGuidanceId = <% = P_CON_GUIDANCE_MEISAITANI %>;
				break;
			case <% = P_CON_GUIDANCE_MEISAITANI %>:	<%'明細単位 %>
				$("#rdoMeisaiTani_" + vValue).click();
				asChangeSetteiTani(vValue - 0);
				switch (vValue - 0) {
					case  <% = P_CON_MENUTANI_GYOTAITENPO%>:	<%'業態/店舗%>
						apGuidanceId = <% = P_CON_GUIDANCE_GYOTAI %>;
						break;
					case  <% = P_CON_MENUTANI_GYOTAI%>:			<%'業態ﾒﾆｭｰ%>
						apGuidanceId = <% = P_CON_GUIDANCE_GYOTAI %>;
						break;
					case  <% = P_CON_MENUTANI_TENPO%>:			<%'店舗ﾒﾆｭｰ%>
						apGuidanceId = <% = P_CON_GUIDANCE_TENPO %>;
						break;
				}
				break;
			case <% = P_CON_GUIDANCE_GYOTAI %>:	<%'業態名 %>
				switch (xMeisaiTani - 0) {
					case  <% = P_CON_MENUTANI_GYOTAITENPO%>:	<%'業態/店舗%>
						apGuidanceId = <% = P_CON_GUIDANCE_TENPO %>;
						break;
					case  <% = P_CON_MENUTANI_GYOTAI%>:			<%'業態ﾒﾆｭｰ%>
						apGuidanceId = <% = P_CON_GUIDANCE_MENUTYUSYUTUJOKEN %>;
						break;
					case  <% = P_CON_MENUTANI_TENPO%>:			<%'店舗ﾒﾆｭｰ (通常ここにはこないはず)%>
						apGuidanceId = <% = P_CON_GUIDANCE_MENUTYUSYUTUJOKEN %>;
						break;
				}
				break;
			case <% = P_CON_GUIDANCE_TENPO %>:
				apGuidanceId = <% = P_CON_GUIDANCE_MENUTYUSYUTUJOKEN %>;
				break;
			case <% = P_CON_GUIDANCE_MENUTYUSYUTUJOKEN %>:
				apGuidanceId = <% = P_CON_GUIDANCE_MENUGROUP %>;
				break;
			case <% = P_CON_GUIDANCE_MENUGROUP %>:
				apGuidanceId = <% = P_CON_GUIDANCE_MENUBUMON %>;
				break;
			case <% = P_CON_GUIDANCE_MENUBUMON %>:
				apGuidanceId = <% = P_CON_GUIDANCE_MENUBUNRUI1 %>;
				break;
			case <% = P_CON_GUIDANCE_MENUBUNRUI1 %>:
				apGuidanceId = <% = P_CON_GUIDANCE_MENUBUNRUI2 %>;
				break;
			case <% = P_CON_GUIDANCE_MENUBUNRUI2 %>:
				apGuidanceId = <% = P_CON_GUIDANCE_MENUCODE %>;
				break;
			case <% = P_CON_GUIDANCE_MENUCODE %>:
				apGuidanceId = <% = P_CON_GUIDANCE_MENUMEISYO %>;
				break;
			case <% = P_CON_GUIDANCE_MENUMEISYO %>:
				apGuidanceId = <% = P_CON_GUIDANCE_TAISYOBI %>;
				break;
			case <% = P_CON_GUIDANCE_TAISYOBI %>:
				apGuidanceId = <% = P_CON_GUIDANCE_SYOKUZAISITEI %>;
				break;
			case <% = P_CON_GUIDANCE_SYOKUZAISITEI %>:
				apGuidanceId = <% = P_CON_GUIDANCE_SYOKUZAICODE %>;
				break;
			case <% = P_CON_GUIDANCE_SYOKUZAICODE %>:
				apGuidanceId = <% = P_CON_GUIDANCE_SYOKUZAIMEISYO %>;
				break;
			}
		}
	<%else%>
		var xMeisaiTani = $("input[name=rdoRecipeTani]:checked").val();
		
		<%'次のIDの取得 %>
		if (vNextFlg) {
			switch (apGuidanceId) {
			case <% = P_CON_GUIDANCE_HANSEIHIN_FIRST %>:	<%'初期表示 %>
				<%if cint(apintHanseihinKanriKbn) = P_CON_HANSEIHIN_RECIPE_SETTEI_TANI_TENPO then%>
					apGuidanceId = <% = P_CON_GUIDANCE_HANSEIHIN_RECIPETANI %>;
				<%else%>
					apGuidanceId = <% = P_CON_GUIDANCE_HANSEIHIN_TYUSYUTUJOKEN %>;
				<%end if%>				
				break;
			case <% = P_CON_GUIDANCE_HANSEIHIN_RECIPETANI %>:	<%'レシピ単位 %>
				$("#rdoRecipeTani_" + (vValue - 0 + 1)).click();
				asChangeSetteiTani(vValue - 0);
				switch(vValue - 0){
					case <%=P_CON_HANSEIHIN_RECIPETANI_KIGYO%>:
						apGuidanceId = <% = P_CON_GUIDANCE_HANSEIHIN_TYUSYUTUJOKEN %>;
						break;
					case <%=P_CON_HANSEIHIN_RECIPETANI_TENPO%>:
						apGuidanceId = <% = P_CON_GUIDANCE_HANSEIHIN_TENPO %>;
						break;
				}
				break;
			case  <% = P_CON_GUIDANCE_HANSEIHIN_TENPO%>:			<%'店舗ﾒﾆｭｰ%>
				apGuidanceId = <% = P_CON_GUIDANCE_HANSEIHIN_TYUSYUTUJOKEN %>;
				break;
			case <% = P_CON_GUIDANCE_HANSEIHIN_TYUSYUTUJOKEN %>:	<%'半製品抽出条件 %>
				apGuidanceId = <% = P_CON_GUIDANCE_HANSEIHIN_CODE %>;
				break;
			case <% = P_CON_GUIDANCE_HANSEIHIN_CODE %>:
				apGuidanceId = <% = P_CON_GUIDANCE_HANSEIHIN_MEISYO %>;
				break;
			case <% = P_CON_GUIDANCE_HANSEIHIN_MEISYO %>:
				apGuidanceId = <% = P_CON_GUIDANCE_HANSEIHIN_TAISYOBI %>;
				break;
			case <% = P_CON_GUIDANCE_HANSEIHIN_TAISYOBI %>:
				apGuidanceId = <% = P_CON_GUIDANCE_HANSEIHIN_DAIBUNRUI %>;
				break;
			case <% = P_CON_GUIDANCE_HANSEIHIN_DAIBUNRUI %>:
				apGuidanceId = <% = P_CON_GUIDANCE_HANSEIHIN_CHUBUNRUI %>;
				break;
			case <% = P_CON_GUIDANCE_HANSEIHIN_CHUBUNRUI %>:
				apGuidanceId = <% = P_CON_GUIDANCE_HANSEIHIN_HAISOBUMON %>;
				break;
			case <% = P_CON_GUIDANCE_HANSEIHIN_HAISOBUMON %>:
				$("#rdoHaisobumonTani_" + (vValue - 0)).click();
				apGuidanceId = <% = P_CON_GUIDANCE_HANSEIHIN_SYOKUZAISITEI %>;
				break;
			case <% = P_CON_GUIDANCE_HANSEIHIN_SYOKUZAISITEI %>:
				apGuidanceId = <% = P_CON_GUIDANCE_HANSEIHIN_SYOKUZAICODE %>;
				break;
			case <% = P_CON_GUIDANCE_HANSEIHIN_SYOKUZAICODE %>:
				apGuidanceId = <% = P_CON_GUIDANCE_HANSEIHIN_SYOKUZAIMEISYO %>;
				break;
			}
		}
	<%end if%>
		
	<%'ガイダンスセレクトの選択を変更 %>
	$("#selGuidanceSelection").val(apGuidanceId);
	<%'新しいIDの選択ラベルの色を変更 %>
	$("#thSearch_" + (apGuidanceId - 0)).addClass("cell_header_select");

	<%'新しいIDのガイダンスHTMLの表示 %>
	$(".divGuidance_" + apGuidanceId).show();
}
// -->
</script>
<%
End Sub
%>
