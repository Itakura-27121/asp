<!-- obPatternDetail_layer_ajax_js.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
Sub asCreateJavascriptHtml_ObPatternDetail_Layer()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_ObPatternDetail_Layer() 
'*  機能概要    : ＯＢ登録パターン設定レイヤのJavascriptを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
<script type="text/javascript">
<!--
var apblnIsModify_ObPatternDetail = false;
<%
'************************************************************************
'*  JS関数名    : asChangePatternDetailLayer_Item
'*  機能概要    : 入力項目変更時の処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function asChangePatternDetailLayer_Item() {
	<% If apintSearch_SupportPattern = P_CON_SUPPORT_PATTERN_RECIPE_SHOKUZAI Then %>
	if (!ag_idPatternDetailLayer_MenuGroupSelector_InitFlag
	 && !ag_idPatternDetailLayer_MenuBumonSelector_InitFlag
	 && !ag_idPatternDetailLayer_MenuBunrui1Selector_InitFlag
	 && !ag_idPatternDetailLayer_MenuBunrui2Selector_InitFlag
	 && !ag_idPatternDetailLayer_ShiiresakiSelector_InitFlag
	 && !ag_idPatternDetailLayer_DaiBunruiSelector_InitFlag
	 && !ag_idPatternDetailLayer_ChuBunruiSelector_InitFlag) {
		apblnIsModify_ObPatternDetail = true;
	}
	<% Else %>
	if (!ag_idPatternDetailLayer_BumonSelector_InitFlag
	 && !ag_idPatternDetailLayer_ShiiresakiSelector_InitFlag
	 && !ag_idPatternDetailLayer_DaiBunruiSelector_InitFlag
	 && !ag_idPatternDetailLayer_ChuBunruiSelector_InitFlag) {
		apblnIsModify_ObPatternDetail = true;
	}
	<% End If %>
}
<%
'************************************************************************
'*  JS関数名    : asOpenPopupObPatternDetailLayer 
'*  機能概要    : 『編集』ボタン押下時の実行処理（レイヤ表示・ajax）
'*  引数        : vIdx : 行INDEX
'*  備考        : 無し
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function asOpenPopupObPatternDetailLayer(vIdx) {
	if ($("#hidObMeisai_PatternId_" + vIdx).val() - 0 > 0) {
		if (!confirm("選択された発注分類は、既に設定済みです。設定を変更しますか？")) {
			return;
		}
	}
	// 明細Divをクリア
	$("#idObPatternDetailLayerMeisai").html("");
	$("#idObPatternDetailLayer").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow();
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	var xDataMap = {
		  strLogName          : "<% = apstrLogName %>"
		, intIdx              : vIdx
		, strPatternId        : $("#hidObMeisai_PatternId_" + vIdx).val()
		, intHacchuBunruiTani : <% = apintSearch_HacchuBunruiTani %>
		, intGyotaiTenpoCd    : $("#hidObMeisai_GyotaiTenpoCd_" + vIdx).val()
		, strGyotaiTenpoName  : afAjaxSearch_EscapeSJIS($("#hidObMeisai_GyotaiTenpoName_" + vIdx).val())
		, intHacchuBunruiCd   : $("#hidObMeisai_HacchuBunruiCd_" + vIdx).val()
		, strHacchuBunruiName : afAjaxSearch_EscapeSJIS($("#hidObMeisai_HacchuBunruiName_" + vIdx).val())
		, intSupportTani      : <% = apintSearch_SupportTani %>
		, intSupportPattern   : <% = apintSearch_SupportPattern %>
		, intRegistMethod     : <% = apintSearch_RegistMethod %>
		, strDeleteJyokenKikan: "<% = apstrSearch_DeleteJyokenKikan %>"
	}
	$("#idObPatternDetailLayerMeisai").load
		(  "../tmfe00/obPatternDetail_layer_ajax.asp"
		  , xDataMap
		  , function(text, status) {asOpenPopupObPatternDetailLayer_CallBack(text, status);}
		);
}
function asOpenPopupObPatternDetailLayer_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		switch (text) {
			case 'err':	// エラー
				afShowMessage("<%= MSG_ERR001%>");
				break;
			case 'data_none':	// 検索データ無し
				afShowMessage("<%= MSG_INF007%>");
				break;
			default:	// 正常終了
				// レイヤーを表示
				asChangePatternDetailLayer_DeleteJyoken();
				asChangePatternDetailLayer_MenuCodeShiteiMethod();
				apblnIsModify_ObPatternDetail = false;
				afConfirmClosePopup = function() {
					if (apblnIsModify_ObPatternDetail) {
						return confirm("編集内容は破棄されますがよろしいですか？");
					}
					return true;
				};
				afShowLayer("idObPatternDetailLayer");
				break;
		}
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#idObPatternDetailLayerMeisai").html(text);
		$("#idObPatternDetailLayerMeisai").show();
		afShowLayer("idObPatternDetailLayer");
		<%End If%>
	}
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}

<%
'************************************************************************
'*  JS関数名    : afValidate_ObPatternDetailLayer
'*  機能概要    : 入力チェック処理
'*  引数        : 無し
'*  備考        : true:入力チェックOK、false:入力チェックNG
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function afValidate_ObPatternDetailLayer() {
	var xSupportPattern = $("#hidObMeisaiDetailLayer_SupportPattern").val();
	var xValues;
	if (xSupportPattern == <% = P_CON_SUPPORT_PATTERN_RECIPE_SHOKUZAI %>) {
		<%'メニューグループ：必須チェック%>
		xValues = $("#idPatternDetailLayer_MenuGroupSelector").val() || [];
		if (xValues.length == 0) {
			<%'メニューグループを選択してください%>
			alert(cfReplaceMessage(MSG_ERR001, "メニューグループ"));
			$("#idPatternDetailLayer_MenuGroupSelector").focus();
			return false;
		}
		<%'メニュー部門：必須チェック%>
		xValues = $("#idPatternDetailLayer_MenuBumonSelector").val() || [];
		if (xValues.length == 0) {
			<%'メニュー部門を選択してください%>
			alert(cfReplaceMessage(MSG_ERR001, "メニュー部門"));
			$("#idPatternDetailLayer_MenuBumonSelector").focus();
			return false;
		}
		<%'メニュー分類１：必須チェック%>
		xValues = $("#idPatternDetailLayer_MenuBunrui1Selector").val() || [];
		if (xValues.length == 0) {
			<%'メニュー分類１を選択してください%>
			alert(cfReplaceMessage(MSG_ERR001, "メニュー分類１"));
			$("#idPatternDetailLayer_MenuBunrui1Selector").focus();
			return false;
		}
		<%'メニュー分類２：必須チェック%>
		xValues = $("#idPatternDetailLayer_MenuBunrui2Selector").val() || [];
		if (xValues.length == 0) {
			<%'メニュー分類２を選択してください%>
			alert(cfReplaceMessage(MSG_ERR001, "メニュー分類２"));
			$("#idPatternDetailLayer_MenuBunrui2Selector").focus();
			return false;
		}
		switch($("input[name='rdoPatternDetailLayer_MenuCodeShiteiMethod']:checked").val() - 0) {
		case <%=P_CON_SHITEI_METHOD_RANGE%>:
		case <%=P_CON_SHITEI_METHOD_VALUE%>:
		case <%=P_CON_SHITEI_METHOD_PREFIX_SEARCH%>:
			<%'メニューコードFrom/To：不正文字チェック・大小チェック%>
			cfValidateSQL_ById("txtPatternDetailLayer_MenuCodeFrom");
			cfConvertToHankaku_ById("txtPatternDetailLayer_MenuCodeFrom");
			if (!cfValidateHankakuLength_ById("txtPatternDetailLayer_MenuCodeFrom", 14)) {
				return false;
			}
			if ($("input[name='rdoPatternDetailLayer_MenuCodeShiteiMethod']:checked").val() - 0 == <%=P_CON_SHITEI_METHOD_RANGE%>) {
				cfValidateSQL_ById("txtPatternDetailLayer_MenuCodeTo");
				cfConvertToHankaku_ById("txtPatternDetailLayer_MenuCodeTo");
				if (!cfValidateHankakuLength_ById("txtPatternDetailLayer_MenuCodeTo", 14)) {
					return false;
				}
				if ($("#txtPatternDetailLayer_MenuCodeFrom").val() != "" && $("#txtPatternDetailLayer_MenuCodeTo").val() != "") {
					if ($("#txtPatternDetailLayer_MenuCodeFrom").val() > $("#txtPatternDetailLayer_MenuCodeTo").val()) {
						alert("メニューコードの範囲指定が誤っています");
						$("#txtPatternDetailLayer_MenuCodeFrom").focus();
						return;
					}
				}
			} else {
				$("#txtPatternDetailLayer_MenuCodeTo").val("");
			}
			break;
		case <%=P_CON_SHITEI_METHOD_MULTIPLE%>:
			<%'メニューコード：不正文字チェック・桁数チェック%>
			cfValidateSQL_ById("txtPatternDetailLayer_MenuCode");
			cfConvertToHankaku_ById("txtPatternDetailLayer_MenuCode");
			var xArray = $("#txtPatternDetailLayer_MenuCode").val().replace(/\r\n/g, ",").replace(/\r/g, ",").replace(/\n/g, ",").split(",");
			for (var xIdx in xArray) {
				if (xArray[xIdx] != "") {
					$("#txtMenuCodeTemp").val(jQuery.trim(xArray[xIdx]));
					if (!cfValidateHankakuLength_ById("txtMenuCodeTemp", 14)) {
						$("#txtPatternDetailLayer_MenuCode").focus();
						return false;
					}
				} else {
					xArray.splice(xIdx, 1);
				}
			}
			if (xArray.length > <% = P_CON_MAX_MENU_CODE_MULTIPLE %>) {
				alert("<% = P_CON_MAX_MENU_CODE_MULTIPLE %>件まで指定可能です");
				$("#txtPatternDetailLayer_MenuCode").focus();
				return false;
			}
			break;
		}
		<%'メニュー名称：不正文字ﾁｪｯｸ%>
		cfValidateSQL_ById("txtPatternDetailLayer_MenuName");
		if (!cfValidateZenkakuLength_ById("txtPatternDetailLayer_MenuName", 50)) {
			return false;
		}
	} else {
		<%'部門：必須チェック%>
		xValues = $("#idPatternDetailLayer_BumonSelector").val() || [];
		if (xValues.length == 0) {
			<%'部門を選択してください%>
			alert(cfReplaceMessage(MSG_ERR001, "部門"));
			$("#idPatternDetailLayer_BumonSelector").focus();
			return false;
		}
	}
	<%'仕入先：必須チェック%>
	xValues = $("#idPatternDetailLayer_ShiiresakiSelector").val() || [];
	if (xValues.length == 0) {
		<%'仕入先を選択してください%>
		alert(cfReplaceMessage(MSG_ERR001, "仕入先"));
		$("#idPatternDetailLayer_ShiiresakiSelector").focus();
		return false;
	}
	<%'食材大分類：必須チェック%>
	xValues = $("#idPatternDetailLayer_DaiBunruiSelector").val() || [];
	if (xValues.length == 0) {
		<%'食材大分類を選択してください%>
		alert(cfReplaceMessage(MSG_ERR001, "食材大分類"));
		$("#idPatternDetailLayer_DaiBunruiSelector").focus();
		return false;
	}
	<%'食材中分類：必須チェック%>
	xValues = $("#idPatternDetailLayer_ChuBunruiSelector").val() || [];
	if (xValues.length == 0) {
		<%'食材中分類を選択してください%>
		alert(cfReplaceMessage(MSG_ERR001, "食材中分類"));
		$("#idPatternDetailLayer_ChuBunruiSelector").focus();
		return false;
	}
	return true;
}
<%
'************************************************************************
'*  JS関数名    : asUpdateObPatternDetailLayer
'*  機能概要    : 『更新』ボタン押下時の実行処理（ajax）
'*  引数        : vIdx       : 行INDEX
'*              : vPatternId : パターンID
'*  備考        : 無し
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function asUpdateObPatternDetailLayer(vIdx, vPatternId) {
	if (!afValidate_ObPatternDetailLayer()) {
		return;
	}
	if (!confirm($("#hidObMeisaiDetailLayer_ConfirmMessage").val())) {
		return;
	}
	
	var xDataMap = {
		  strLogName                : "<% = apstrLogName %>"
		, intIdx                    : vIdx
		, strPatternId              : vPatternId
		, intHacchuBunruiTani       : $("#hidObMeisaiDetailLayer_HacchuBunruiTani").val()
		, intGyotaiTenpoCd          : $("#hidObMeisaiDetailLayer_GyotaiTenpoCd").val()
		, intHacchuBunruiCd         : $("#hidObMeisaiDetailLayer_HacchuBunruiCd").val()
		, intSupportTani            : $("#hidObMeisaiDetailLayer_SupportTani").val()
		, intSupportPattern         : $("#hidObMeisaiDetailLayer_SupportPattern").val()
		, intRegistMethod           : $("#hidObMeisaiDetailLayer_RegistMethod").val()
		, intMenuCodeShiteiMethod   : $("input[name=rdoPatternDetailLayer_MenuCodeShiteiMethod]:checked").val()
		, strMenuCodeFrom           : $("#txtPatternDetailLayer_MenuCodeFrom").val()
		, strMenuCodeTo             : $("#txtPatternDetailLayer_MenuCodeTo").val()
		, strMenuName               : afAjaxSearch_EscapeSJIS($("#txtPatternDetailLayer_MenuName").val())
		, intRecipeUpdDateShitei    : $("input[name=rdoPatternDetailLayer_RecipeUpdDateShitei]:checked").val()
		, intAvailableMenu          : $("input[name=rdoPatternDetailLayer_AvailableMenu]:checked").val()
		, intDeleteJyoken           : $("input[name=rdoPatternDetailLayer_DeleteJyoken]:checked").val()
		, strDeleteJyokenKikan      : $("#selPatternDetailLayer_DeleteJyokenKikan").val()
		, strTaishoKikan            : $("#selPatternDetailLayer_TaishoKikan").val()
		, strMenuCode               : $("#txtPatternDetailLayer_MenuCode").val()
	}
	if ($("#hidObMeisaiDetailLayer_SupportPattern").val() == "<% = P_CON_SUPPORT_PATTERN_RECIPE_SHOKUZAI %>") {
		xDataMap["strMenuGroup"]    = $("#idPatternDetailLayer_MenuGroupSelector").val().join(", ");
		xDataMap["strMenuBumon"]    = $("#idPatternDetailLayer_MenuBumonSelector").val().join(", ");
		xDataMap["strMenuBunrui1"]  = $("#idPatternDetailLayer_MenuBunrui1Selector").val().join(", ");
		xDataMap["strMenuBunrui2"]  = $("#idPatternDetailLayer_MenuBunrui2Selector").val().join(", ");
		xDataMap["strBumon"]        = "0"
		xDataMap["strShiiresaki"]   = $("#idPatternDetailLayer_ShiiresakiSelector").val().join(", ");
		xDataMap["strDaiBunrui"]    = $("#idPatternDetailLayer_DaiBunruiSelector").val().join(", ");
		xDataMap["strChuBunrui"]    = $("#idPatternDetailLayer_ChuBunruiSelector").val().join(", ");
	} else {
		xDataMap["strMenuGroup"]    = "0"
		xDataMap["strMenuBumon"]    = "0"
		xDataMap["strMenuBunrui1"]  = "0"
		xDataMap["strMenuBunrui2"]  = "0"
		xDataMap["strBumon"]        = $("#idPatternDetailLayer_BumonSelector").val().join(", ");
		xDataMap["strShiiresaki"]   = $("#idPatternDetailLayer_ShiiresakiSelector").val().join(", ");
		xDataMap["strDaiBunrui"]    = $("#idPatternDetailLayer_DaiBunruiSelector").val().join(", ");
		xDataMap["strChuBunrui"]    = $("#idPatternDetailLayer_ChuBunruiSelector").val().join(", ");
	}
	// 明細Divをクリア
	$("#idObPatternDetailLayerMeisai").html("");
	// ajaxWait画像を表示
	afAjaxWaitShow();
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#idObPatternDetailLayerMeisai").load
		(  "../tmfe00/obPatternDetail_layer_ajax_update.asp"
		  , xDataMap
		  , function(text, status) {asUpdateObPatternDetailLayer_CallBack(text, status);}
		);
}
function asUpdateObPatternDetailLayer_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		afShowMessage($("#hidObPatternDetail_layer_ajax_update_Message").val());
		if ($("#hidObPatternDetail_layer_ajax_update_Result").val() == "<% = SQL_SUCCESS %>") {
			var xIdx = $("#hidObPatternDetail_layer_ajax_update_Idx").val();
			var xPatternId = $("#hidObPatternDetail_layer_ajax_update_PatternId").val();
			$("#hidObMeisai_PatternId_" + xIdx).val(xPatternId);
			$("#idObMeisai_Setting_" + xIdx).html("済");
			$("#imgObMeisai_Delete_" + xIdx).show();
		}
		apblnIsModify_ObPatternDetail = false;
		cfClosePopup();
	} else {
		// ajaxエラー
		$("#idObPatternDetailLayerMeisai").html(afDecorateMessage("<%= MSG_ERR001%>"));
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#idObPatternDetailLayerMeisai").html(afDecorateMessage("<%= MSG_ERR001%>") + "<br>" + text);
		<%End If%>
	}
	// 一番上にScrollTopさせる
	$(window).scrollTop(0);
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}

<%
'************************************************************************
'*  JS関数名    : asChangePatternDetailLayer_DeleteJyoken
'*  機能概要    : 削除条件ラジオ変更時の表示設定
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function asChangePatternDetailLayer_DeleteJyoken() {
	if ($("input[name=rdoPatternDetailLayer_DeleteJyoken]:checked").val() == "<%=P_CON_DELETE_JYOKEN_AFTER%>") {
		$("#selPatternDetailLayer_DeleteJyokenKikan").removeAttr("disabled");
	} else {
		$("#selPatternDetailLayer_DeleteJyokenKikan").attr("disabled","disabled");
	}
	asChangePatternDetailLayer_Item();
}

<%
'************************************************************************
'*  JS関数名    : asChangePatternDetailLayer_MenuCodeShiteiMethod
'*  機能概要    : メニューコード・指定方法の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function asChangePatternDetailLayer_MenuCodeShiteiMethod() {
	var xMenuCodeShiteiMethod = $("input[name=rdoPatternDetailLayer_MenuCodeShiteiMethod]:checked").val();
	switch (xMenuCodeShiteiMethod) {
	case "<%=P_CON_SHITEI_METHOD_VALUE%>":
	case "<%=P_CON_SHITEI_METHOD_PREFIX_SEARCH%>":
		//値指定 or 前方一致
		$("#txtPatternDetailLayer_MenuCodeFrom").removeAttr("disabled");
		$("#txtPatternDetailLayer_MenuCodeTo").attr("disabled", "disabled");
		$("#txtPatternDetailLayer_MenuCode").attr("disabled", "disabled");
		$("#txtPatternDetailLayer_MenuCodeFrom").removeClass("txtDisabled");
		$("#txtPatternDetailLayer_MenuCodeTo").addClass("txtDisabled");
		$("#txtPatternDetailLayer_MenuCode").addClass("txtDisabled");
		$("#idPatternDetailLayer_MenuCodeTextArea").hide();
		$("#idPatternDetailLayer_MenuCodeText").show();
		break;
	case "<%=P_CON_SHITEI_METHOD_MULTIPLE%>":
		//複数指定
		$("#txtPatternDetailLayer_MenuCodeFrom").attr("disabled", "disabled");
		$("#txtPatternDetailLayer_MenuCodeTo").attr("disabled", "disabled");
		$("#txtPatternDetailLayer_MenuCode").removeAttr("disabled");
		$("#txtPatternDetailLayer_MenuCodeFrom").addClass("txtDisabled");
		$("#txtPatternDetailLayer_MenuCodeTo").addClass("txtDisabled");
		$("#txtPatternDetailLayer_MenuCode").removeClass("txtDisabled");
		$("#idPatternDetailLayer_MenuCodeText").hide();
		$("#idPatternDetailLayer_MenuCodeTextArea").show();
		break;
	case "<%=P_CON_SHITEI_METHOD_RANGE%>":
		//範囲指定
		$("#txtPatternDetailLayer_MenuCodeFrom").removeAttr("disabled");
		$("#txtPatternDetailLayer_MenuCodeTo").removeAttr("disabled");
		$("#txtPatternDetailLayer_MenuCode").attr("disabled", "disabled");
		$("#txtPatternDetailLayer_MenuCodeFrom").removeClass("txtDisabled");
		$("#txtPatternDetailLayer_MenuCodeTo").removeClass("txtDisabled");
		$("#txtPatternDetailLayer_MenuCode").addClass("txtDisabled");
		$("#idPatternDetailLayer_MenuCodeTextArea").hide();
		$("#idPatternDetailLayer_MenuCodeText").show();
		break;
	}
	asChangePatternDetailLayer_Item();
}
// -->
</script>
<%
End Sub
%>
