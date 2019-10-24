<!-- menuMeisai_js.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
Sub asCreateJavascriptHtml_MenuMeisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_MenuMeisai() 
'*  機能概要    : メニュー別明細画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	
	'--------------------------------------------------
	' メニュー別明細画面JS関数
	'--------------------------------------------------
	Call asCreateJavascriptHtml_IncludeCommonSelect()
	Call asCreateJavascriptHtml_IncludeSearch()
	Call asCreateJavascriptHtml_IncludeGuidance()
%>
<script type="text/javascript">
<!--

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼%>

$(function(){
	
	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------
	$(".img_button").live("click", function(){
	
		// 全画像ボタンをdisabled化
		$(".img_button").attr("disabled", "true");
		
		// name属性からどの画像ボタンが押下されたかを判断
		var xName = $(this).attr("name");
		var xTop;
		var xLeft;
		switch (xName) {
			case "imgReDisplay": // 『再表示』（ボタン）
				<%'入力検索条件チェック処理 %>
				if (!afValidate_MenuMeisai()) {
					break;
				}
				<%'ajaxで明細再表示 %>
				asOnClickReDisplay();
				break;
			case "imgPatternJyoken": // 『閉じる』or『開く』（ボタン）
				asChangePatternJyokenDisplay(0);
				break;
			case "imgPatternJyoken_RecipeUpdateDate_Calender": // 『レシピ更新日』（カレンダー）
				if ($("#divSearch").css("display") == "none") {
					xTop = 100;
				} else {
					if ($("input[name=rdoSupportPattern]:checked").val() == "<%=P_CON_SUPPORT_PATTERN_RECIPE_SHOKUZAI%>") {
						xTop = 840;
					} else {
						xTop = 620;
					}
				}
				xLeft = 60;
				csSetCalender("selPatternJyoken_RecipeUpdateDate_Y", "selPatternJyoken_RecipeUpdateDate_M", "selPatternJyoken_RecipeUpdateDate_D"
							, "レシピ更新日", "", null, "<%=Year(Now)-2%>", "<%=Year(Now)+1%>", xTop, xLeft);
				break;
			case "imgPatternJyoken_MenuKikanF_Calender": // 『利用可能メニュー期間(From)』（カレンダー）
				if ($("#divSearch").css("display") == "none") {
					xTop = 180;
				} else {
					if ($("input[name=rdoSupportPattern]:checked").val() == "<%=P_CON_SUPPORT_PATTERN_RECIPE_SHOKUZAI%>") {
						xTop = 920;
					} else {
						xTop = 700;
					}
				}
				xLeft = 60;
				csSetCalender("selPatternJyoken_MenuKikanF_Y", "selPatternJyoken_MenuKikanF_M", "selPatternJyoken_MenuKikanF_D"
							, "利用可能メニュー期間(From)", "", null, "<%=Year(Now)-2%>", "<%=Year(Now)+1%>", xTop, xLeft);
				break;
			case "imgPatternJyoken_MenuKikanT_Calender": // 『利用可能メニュー期間(To)』（カレンダー）
				if ($("#divSearch").css("display") == "none") {
					xTop = 180;
				} else {
					if ($("input[name=rdoSupportPattern]:checked").val() == "<%=P_CON_SUPPORT_PATTERN_RECIPE_SHOKUZAI%>") {
						xTop = 920;
					} else {
						xTop = 700;
					}
				}
				xLeft = 500;
				csSetCalender("selPatternJyoken_MenuKikanT_Y", "selPatternJyoken_MenuKikanT_M", "selPatternJyoken_MenuKikanT_D"
							, "利用可能メニュー期間(To)", "", null, "<%=Year(Now)-2%>", "<%=Year(Now)+1%>", xTop, xLeft);
				break;
			default: <%' 共通コマンド処理（default_js.asp内） %>
				asCommonCommandDispatch(xName);
				break;
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
		
	});
	//---------------------------------------------------
	// ガイダンスリンクとその他divSearch内要素の押下イベントに処理をバインド
	//---------------------------------------------------
	<%' 共通HTMLイベントバインド処理（default_js.asp内） %>
	asBindEventCommonHtml();
	
	// 発注分類明細画面遷移リンク
	$("#idMoveMenuMeisaiToHacchuBunruiLink").live("click", function(){
		<%'フォームの送信 %>
		asOnClickMoveMenuMeisaiToHacchuBunruiLink();
	});
	// パターン条件変更押下
	$("#idPatternJyoken").click(function(){
		asChangePatternJyokenDisplay(0);
	});
	// レシピ更新日チェックボックス押下
	$("#chkPatternJyoken_RecipeUpdateDateFlg").click(function(){
		asChangeRecipeUpdateDateFlg();
	});
	// 利用可能メニューチェックボックス押下
	$("#chkPatternJyoken_MenuKikanFlg").click(function(){
		asChangeMenuKikanFlg();
	});
	if ($("#hidMenuMeisai_CountCurrent").size()) {
		// 選択件数の取得
		$("#hidMenuMeisai_CountCurrent").val($("input.chkMenuMeisaiMain_Flg:checked").length);
	}
	// コマンドボタンの表示制御
	$("img[name=imgCmdJyokenRegist]").css("display", "block");
	$("img[name=imgCmdPatternRegist]").css("display", "block");
	$("img[name=imgCmdObPattern]").css("display", "block");
	$("img[name=imgCmdHistory]").css("display", "block");
	
	// コマンド部の横幅調整
	csSetCommandWidth();
	
	// タイトル部の表示制御
	asChangeKensakuDisplay(-1);
	
	// divSearch内要素の表示制御
	asReset(false);
	
	// その他要素の表示制御
	<% If apintSearch_DisplayPattern = P_CON_DISPLAY_PATTERN_CMD_PATTERN_REGIST Then %>
	asChangePatternJyokenDisplay(1);
	asChangeRecipeUpdateDateFlg();
	asChangeMenuKikanFlg();
	<% End If %>
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>

<%
'************************************************************************
'*  JS関数名    : asChangePatternJyokenDisplay
'*  機能概要    : 検索条件入力部の表示設定
'*  引数        : 0または省略:切替、1:表示化、-1:非表示化
'*  備考        : 無し
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function asChangePatternJyokenDisplay(vFlg) {
	var xblnFlg = ($("#imgPatternJyoken").attr("alt") == "閉じる");
	switch (vFlg) {
		case 1:
			xblnFlg = false;
			break;
		case -1:
			xblnFlg = true;
			break;
	}
	if (xblnFlg) {
		$("#tblPatternJyoken").hide();
		$("#imgReDisplay").hide();
		<%' 画像はOPENの画像に %>
		$("#imgPatternJyoken").attr("src", "<%=G_CON_IMG_BTN_TOGGLE2_OPEN%>")
		$("#imgPatternJyoken").attr("alt", "開く")
	} else {
		$("#tblPatternJyoken").show();
		$("#imgReDisplay").show();
		<%' 画像はCLOSEの画像に %>
		$("#imgPatternJyoken").attr("src", "<%=G_CON_IMG_BTN_TOGGLE2_CLOSE%>")
		$("#imgPatternJyoken").attr("alt", "閉じる")
	}
}

<%
'************************************************************************
'*  JS関数名    : asChangeRecipeUpdateDateFlg
'*  機能概要    : レシピ更新日チェックボックス押下時の処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function asChangeRecipeUpdateDateFlg() {
	if ($("#chkPatternJyoken_RecipeUpdateDateFlg").checked()){
		$("#selPatternJyoken_RecipeUpdateDate_Y").removeAttr("disabled");
		$("#selPatternJyoken_RecipeUpdateDate_M").removeAttr("disabled");
		$("#selPatternJyoken_RecipeUpdateDate_D").removeAttr("disabled");
		$("#imgPatternJyoken_RecipeUpdateDate_Calender_Disabled").hide();
		$("#imgPatternJyoken_RecipeUpdateDate_Calender").show();
	} else {
		$("#selPatternJyoken_RecipeUpdateDate_Y").attr("disabled","disabled");
		$("#selPatternJyoken_RecipeUpdateDate_M").attr("disabled","disabled");
		$("#selPatternJyoken_RecipeUpdateDate_D").attr("disabled","disabled");
		$("#imgPatternJyoken_RecipeUpdateDate_Calender").hide();
		$("#imgPatternJyoken_RecipeUpdateDate_Calender_Disabled").show();
	}
}

<%
'************************************************************************
'*  JS関数名    : asChangeMenuKikanFlg
'*  機能概要    : 利用可能メニューチェックボックス押下時の処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function asChangeMenuKikanFlg() {
	if ($("#chkPatternJyoken_MenuKikanFlg").checked()){
		$("#selPatternJyoken_MenuKikanF_Y").removeAttr("disabled");
		$("#selPatternJyoken_MenuKikanF_M").removeAttr("disabled");
		$("#selPatternJyoken_MenuKikanF_D").removeAttr("disabled");
		$("#imgPatternJyoken_MenuKikanF_Calender_Disabled").hide();
		$("#imgPatternJyoken_MenuKikanF_Calender").show();
		$("#selPatternJyoken_MenuKikanT_Y").removeAttr("disabled");
		$("#selPatternJyoken_MenuKikanT_M").removeAttr("disabled");
		$("#selPatternJyoken_MenuKikanT_D").removeAttr("disabled");
		$("#imgPatternJyoken_MenuKikanT_Calender_Disabled").hide();
		$("#imgPatternJyoken_MenuKikanT_Calender").show();
	} else {
		$("#selPatternJyoken_MenuKikanF_Y").attr("disabled","disabled");
		$("#selPatternJyoken_MenuKikanF_M").attr("disabled","disabled");
		$("#selPatternJyoken_MenuKikanF_D").attr("disabled","disabled");
		$("#imgPatternJyoken_MenuKikanF_Calender").hide();
		$("#imgPatternJyoken_MenuKikanF_Calender_Disabled").show();
		$("#selPatternJyoken_MenuKikanT_Y").attr("disabled","disabled");
		$("#selPatternJyoken_MenuKikanT_M").attr("disabled","disabled");
		$("#selPatternJyoken_MenuKikanT_D").attr("disabled","disabled");
		$("#imgPatternJyoken_MenuKikanT_Calender").hide();
		$("#imgPatternJyoken_MenuKikanT_Calender_Disabled").show();
	}
}

<%
'************************************************************************
'*  JS関数名    : afValidate_MenuMeisai
'*  機能概要    : 入力チェック処理
'*  引数        : 無し
'*  備考        : true:入力チェックOK、false:入力チェックNG
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function afValidate_MenuMeisai() {
	<%'レシピ更新日：妥当性チェック%>
	if ($("#selPatternJyoken_RecipeUpdateDate_Y").val() != "    " || $("#selPatternJyoken_RecipeUpdateDate_M").val() != "  " || $("#selPatternJyoken_RecipeUpdateDate_D").val() != "  ") {
		if (!cfValidateIsDate_ById("selPatternJyoken_RecipeUpdateDate_Y", "selPatternJyoken_RecipeUpdateDate_M", "selPatternJyoken_RecipeUpdateDate_D")) {
			return false;
		}
	}
	<%'利用可能メニュー：妥当性チェック・大小チェック%>
	if ($("#selPatternJyoken_MenuKikanF_Y").val() != "    " || $("#selPatternJyoken_MenuKikanF_M").val() != "  " || $("#selPatternJyoken_MenuKikanF_D").val() != "  ") {
		if (!cfValidateIsDate_ById("selPatternJyoken_MenuKikanF_Y", "selPatternJyoken_MenuKikanF_M", "selPatternJyoken_MenuKikanF_D")) {
			return false;
		}
	}
	if ($("#selPatternJyoken_MenuKikanT_Y").val() != "    " || $("#selPatternJyoken_MenuKikanT_M").val() != "  " || $("#selPatternJyoken_MenuKikanT_D").val() != "  ") {
		if (!cfValidateIsDate_ById("selPatternJyoken_MenuKikanT_Y", "selPatternJyoken_MenuKikanT_M", "selPatternJyoken_MenuKikanT_D")) {
			return false;
		}
	}
	if ($("#selPatternJyoken_MenuKikanF_Y").val() != "    " && $("#selPatternJyoken_MenuKikanF_M").val() != "  " && $("#selPatternJyoken_MenuKikanF_D").val() != "  "
	 && $("#selPatternJyoken_MenuKikanT_Y").val() != "    " && $("#selPatternJyoken_MenuKikanT_M").val() != "  " && $("#selPatternJyoken_MenuKikanT_D").val() != "  ") {
		if (!cfValidateDateCompare_ById("selPatternJyoken_MenuKikanF_Y", "selPatternJyoken_MenuKikanF_M", "selPatternJyoken_MenuKikanF_D", 
										"selPatternJyoken_MenuKikanT_Y", "selPatternJyoken_MenuKikanT_M", "selPatternJyoken_MenuKikanT_D")) {
			return false;
		}
	}
	return true;
}
<%
'************************************************************************
'*  JS関数名    : asOnClickReDisplay
'*  機能概要    : 『再表示』ボタン押下時の実行処理（ajax画面更新）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function asOnClickReDisplay() {
	var xstrRecipeUpdateDate = "";
	var xstrMenuKikanF = "";
	var xstrMenuKikanT = "";
	if ($("#chkPatternJyoken_RecipeUpdateDateFlg").checked()){
		if ($("#selPatternJyoken_RecipeUpdateDate_Y").val() == "    " || $("#selPatternJyoken_RecipeUpdateDate_M").val() == "  " || $("#selPatternJyoken_RecipeUpdateDate_D").val() == "  ") {
			xstrRecipeUpdateDate = "0000/00/00"
		} else {
			xstrRecipeUpdateDate = $("#selPatternJyoken_RecipeUpdateDate_Y").val() + "/" + $("#selPatternJyoken_RecipeUpdateDate_M").val() + "/" + $("#selPatternJyoken_RecipeUpdateDate_D").val();
		}
	}
	if ($("#chkPatternJyoken_MenuKikanFlg").checked()){
		if ($("#selPatternJyoken_MenuKikanF_Y").val() == "    " || $("#selPatternJyoken_MenuKikanF_M").val() == "  " || $("#selPatternJyoken_MenuKikanF_D").val() == "  ") {
			xstrMenuKikanF = "0000/00/00"
		} else {
			xstrMenuKikanF = $("#selPatternJyoken_MenuKikanF_Y").val() + "/" + $("#selPatternJyoken_MenuKikanF_M").val() + "/" + $("#selPatternJyoken_MenuKikanF_D").val();
		}
		if ($("#selPatternJyoken_MenuKikanT_Y").val() == "    " || $("#selPatternJyoken_MenuKikanT_M").val() == "  " || $("#selPatternJyoken_MenuKikanT_D").val() == "  ") {
			xstrMenuKikanT = "9999/99/99"
		} else {
			xstrMenuKikanT = $("#selPatternJyoken_MenuKikanT_Y").val() + "/" + $("#selPatternJyoken_MenuKikanT_M").val() + "/" + $("#selPatternJyoken_MenuKikanT_D").val();
		}
	}
	// divMenuMeisaiへのAjax呼出
	var xDataMap = {
		  strLogName             : "<% = apstrLogName %>"
		, intHacchuBunruiTani    : <% = apintSearch_HacchuBunruiTani %>
		, intSupportTani         : <% = apintSearch_SupportTani %>
		, intGyotaiTenpoCd       : <% = apintSearch_GyotaiTenpoCd %>
		, intHacchuBunruiCd      : <% = apintSearch_HacchuBunruiCd %>
		, intSupportPattern      : <% = apintSearch_SupportPattern %>
		, intRegistMethod        : <% = apintSearch_RegistMethod %>
		, strCreateDate          : ""
		, blnRecipeUpdateDateFlg : ($("#chkPatternJyoken_RecipeUpdateDateFlg").checked() ? 1 : 0)
		, blnMenuKikanFlg        : ($("#chkPatternJyoken_MenuKikanFlg").checked() ? 1 : 0)
		, strRecipeUpdateDate    : xstrRecipeUpdateDate
		, strMenuKikanF          : xstrMenuKikanF
		, strMenuKikanT          : xstrMenuKikanT
		, intPageHoukou          : 0
		, intMaxCount            : $("#hidMenuMeisai_MaxCount").val()
		, lngRcdNumber           : 0
		, strCheckDataList       : ""
	}
	asReDisplay_MenuMeisai(xDataMap);
}
<%
'************************************************************************
'*  JS関数名    : onChange_MenuMeisai_DisplayCount
'*  機能概要    : 明細部の表示件数変更時の実行処理（ajax画面更新）
'*  引数        : vintMaxCount : データ表示件数
'*  備考        : 無し
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function onChange_MenuMeisai_DisplayCount(vintMaxCount) {
	var xstrCheckDataList = new Array();
	$(".chkMenuMeisaiMain_Flg").each(function() {
		var xItem = $("#hidMenuMeisaiMain_Code_" + $(this).val()).val() + "\t" + afAjaxSearch_EscapeSJIS($("#hidMenuMeisaiMain_Text_" + $(this).val()).val()) + "\t";
		if ($(this).attr("checked")) {
			xstrCheckDataList.push(xItem + "1");
		} else {
			xstrCheckDataList.push(xItem + "0");
		}
	});
	// divMenuMeisaiへのAjax呼出
	var xDataMap = {
		  strLogName          : "<% = apstrLogName %>"
		, intHacchuBunruiTani : <% = apintSearch_HacchuBunruiTani %>
		, intSupportTani      : <% = apintSearch_SupportTani %>
		, intGyotaiTenpoCd    : <% = apintSearch_GyotaiTenpoCd %>
		, intHacchuBunruiCd   : <% = apintSearch_HacchuBunruiCd %>
		, intSupportPattern   : <% = apintSearch_SupportPattern %>
		, intRegistMethod     : <% = apintSearch_RegistMethod %>
		, strCreateDate       : $("#hidMenuMeisai_CreateDate").val()
		, strRecipeUpdateDate : ""
		, strMenuKikanF       : ""
		, strMenuKikanT       : ""
		, intPageHoukou       : 0
		, intMaxCount         : vintMaxCount
		, strMethod           : "onChange_MenuMeisai_DisplayCount"
		, lngRcdNumber        : 0
		, strCheckDataList    : xstrCheckDataList.join("\n")
	}
	asReDisplay_MenuMeisai(xDataMap);
}
<%
'************************************************************************
'*  JS関数名    : asPageMove_MenuMeisai
'*  機能概要    : 明細部のページ遷移時の実行処理（ajax画面更新）
'*  引数        : vObj : ページ遷移アクション起点オブジェクト
'*	備考        : 無し
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function asPageMove_MenuMeisai(vObj) {
	var xintPageHoukou;
	var xlngRcdNumber = $("#hidMenuMeisai_RcdNumber").val();
	switch (vObj.id) {
	case "imgMenuMeisai_PagePrev2":
		xintPageHoukou = 1;
		xlngRcdNumber = ($("#hidMenuMeisai_MaxCount").val() - 0) * (-1);
		break;
	case "imgMenuMeisai_PagePrev":
		xintPageHoukou = 2;
		break;
	case "selMenuMeisai_Page":
		xintPageHoukou = 1;
		xlngRcdNumber = ($("#hidMenuMeisai_MaxCount").val() - 0) * (vObj.value - 2);
		break;
	case "imgMenuMeisai_PageNext":
		xintPageHoukou = 1;
		break;
	case "imgMenuMeisai_PageNext2":
		xintPageHoukou = 1;
		xlngRcdNumber = ($("#hidMenuMeisai_MaxCount").val() - 0) * ($("#hidMenuMeisai_PageMax").val() - 2);
		break;
	}
	
	var xstrCheckDataList = new Array();
	$(".chkMenuMeisaiMain_Flg").each(function() {
		var xItem = $("#hidMenuMeisaiMain_Code_" + $(this).val()).val() + "\t" + afAjaxSearch_EscapeSJIS($("#hidMenuMeisaiMain_Text_" + $(this).val()).val()) + "\t";
		if ($(this).attr("checked")) {
			xstrCheckDataList.push(xItem + "1");
		} else {
			xstrCheckDataList.push(xItem + "0");
		}
	});
	
	// divMenuMeisaiへのAjax呼出
	var xDataMap = {
		  strLogName          : "<% = apstrLogName %>"
		, intHacchuBunruiTani : <% = apintSearch_HacchuBunruiTani %>
		, intSupportTani      : <% = apintSearch_SupportTani %>
		, intGyotaiTenpoCd    : <% = apintSearch_GyotaiTenpoCd %>
		, intHacchuBunruiCd   : <% = apintSearch_HacchuBunruiCd %>
		, intSupportPattern   : <% = apintSearch_SupportPattern %>
		, intRegistMethod     : <% = apintSearch_RegistMethod %>
		, strCreateDate       : $("#hidMenuMeisai_CreateDate").val()
		, strRecipeUpdateDate : ""
		, strMenuKikanF       : ""
		, strMenuKikanT       : ""
		, intPageHoukou       : xintPageHoukou
		, intMaxCount         : $("#hidMenuMeisai_MaxCount").val()
		, strMethod           : "asPageMove_MenuMeisai"
		, lngRcdNumber        : xlngRcdNumber
		, strCheckDataList    : xstrCheckDataList.join("\n")
	}
	asReDisplay_MenuMeisai(xDataMap);
}
<%
'************************************************************************
'*  JS関数名    : asReDisplay_MenuMeisai
'*  機能概要    : divMenuMeisaiの再表示（ajax画面更新）
'*  引数        : vDataMap : キーと値の組み合わせデータ
'*  備考        : 無し
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function asReDisplay_MenuMeisai(vDataMap) {
	// 明細Divをクリア
	$("#divMenuMeisai").html("");
	$("#divMenuMeisai").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	//asDebugShowMap(vDataMap);
	$("#divMenuMeisai").load
		(  "../tmfe00/menuMeisai_ajax_redisplay.asp"
		  , vDataMap
		  , function(text, status) {asReDisplay_MenuMeisai_CallBack(text, status);}
		);
}
function asReDisplay_MenuMeisai_CallBack(text, status) {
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
			$("#hidMenuMeisai_CountCurrent").val($("input.chkMenuMeisaiMain_Flg:checked").length);
			$("#divMenuMeisai").show();
			break;
		}
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#divMenuMeisai").html(text);
		$("#divMenuMeisai").show();
		<%End If%>
	}
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}
<%
'************************************************************************
'*  JS関数名    : asOnClickMoveMenuMeisaiToHacchuBunruiLink
'*  機能概要    : 『発注分類明細画面遷移リンク』押下時の実行処理（submit画面遷移）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function asOnClickMoveMenuMeisaiToHacchuBunruiLink() {
	<%' 選択件数チェック  %>
	var xCountSelected = $("#hidMenuMeisai_CountSelected").val() - $("#hidMenuMeisai_CountCurrent").val() + $("input.chkMenuMeisaiMain_Flg:checked").length;
	if (xCountSelected <= 0) {
		alert(MSG_ERR008_2);
		return;
	}
	
	$("#hidMoveMenuMeisaiToHacchuBunruiLink_CreateDate").val($("#hidMenuMeisai_CreateDate").val());
	var xstrCheckDataList = new Array();
	$(".chkMenuMeisaiMain_Flg").each(function() {
		var xItem = $("#hidMenuMeisaiMain_Code_" + $(this).val()).val() + "\t" + afAjaxSearch_EscapeSJIS($("#hidMenuMeisaiMain_Text_" + $(this).val()).val()) + "\t";
		if ($(this).attr("checked")) {
			xstrCheckDataList.push(xItem + "1");
		} else {
			xstrCheckDataList.push(xItem + "0");
		}
	});
	
	// divMenuMeisaiへのAjax呼出
	var xDataMap = {
		  strLogName          : "<% = apstrLogName %>"
		, intHacchuBunruiTani : <% = apintSearch_HacchuBunruiTani %>
		, intSupportTani      : <% = apintSearch_SupportTani %>
		, intGyotaiTenpoCd    : <% = apintSearch_GyotaiTenpoCd %>
		, intHacchuBunruiCd   : <% = apintSearch_HacchuBunruiCd %>
		, intSupportPattern   : <% = apintSearch_SupportPattern %>
		, intRegistMethod     : <% = apintSearch_RegistMethod %>
		, strCreateDate       : $("#hidMenuMeisai_CreateDate").val()
		, strRecipeUpdateDate : ""
		, strMenuKikanF       : ""
		, strMenuKikanT       : ""
		, intPageHoukou       : 0
		, intMaxCount         : 0
		, strMethod           : "asOnClickMoveMenuMeisaiToHacchuBunruiLink"
		, lngRcdNumber        : 0
		, strCheckDataList    : xstrCheckDataList.join("\n")
	}
	// 明細Divをクリア
	$("#divMenuMeisai").html("");
	$("#divMenuMeisai").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divMenuMeisai").load
		(  "../tmfe00/menuMeisai_ajax_redisplay.asp"
		  , xDataMap
		  , function(text, status) {asOnClickMoveMenuMeisaiToHacchuBunruiLink_CallBack(text, status);}
		);
}
function asOnClickMoveMenuMeisaiToHacchuBunruiLink_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	
	// 処理結果確認
	if (status == "success") {
		switch (text) {
		case 'ok':	// 画面遷移してOK
			$("#frmMoveMenuMeisaiToHacchuBunruiLink input.hidMenuMeisai_Search").each(function() {
				$(this).attr("name", $(this).attr("id").substring(14)); <%' 14 = "hidMenuMeisai_".length %>
			});
			frmMoveMenuMeisaiToHacchuBunruiLink.submit();
			return;
		default:	// エラーメッセージ表示
			$("#divMenuMeisai").show();
			break;
		}
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#divMenuMeisai").html(text);
		$("#divMenuMeisai").show();
		<%End If%>
	}
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}
// -->
</script>
<%
End Sub
%>
