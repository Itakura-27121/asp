<!-- search_js.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
Sub asCreateJavascriptHtml_Search()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Search()
'*  機能概要    : 初期表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	
	'--------------------------------------------------
	' 初期表示画面JS関数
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
		<%' 共通コマンド処理（search_js.asp内） %>
		asCommonCommandDispatch(xName);
		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
		
	});
	
	//---------------------------------------------------
	// ガイダンスリンクとその他divSearch内要素の押下イベントに処理をバインド
	//---------------------------------------------------
	<%' 共通HTMLイベントバインド処理（search_js.asp内） %>
	asBindEventCommonHtml();
	
	// コマンドボタンの表示制御
	$("img[name=imgCmdJyokenRegist]").show();
	$("img[name=imgCmdPatternRegist]").show();
	$("img[name=imgCmdObPattern]").show();
	$("img[name=imgCmdHistory]").show();
	
	// コマンド部の横幅調整
	csSetCommandWidth();
	
	// タイトル部の表示制御
	asChangeKensakuDisplay(1);
	asChangeGuidanceDisplay(-1);
	
	// divSearch内要素の表示制御
	asReset(false);
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>
// -->
</script>
<%
End Sub

Sub asCreateJavascriptHtml_IncludeSearch()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_IncludeSearch()
'*  機能概要    : 初期表示画面のJavascript関数を出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
<script type="text/javascript">
<!--
<%
'************************************************************************
'*  JS関数名    : asCommonCommandDispatch
'*  機能概要    : 共通に存在するコマンドの振り分け処理
'*  引数        : vName : 押下されたコマンドボタン名
'*  備考        : 無し
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function asCommonCommandDispatch(vName) {
	switch (vName) {
		case "imgCmdJyokenRegist": // 『条件指定登録』（コマンド）
		case "imgCmdPatternRegist": // 『ﾊﾟﾀｰﾝ利用登録』（コマンド）
			<%'入力検索条件チェック処理 %>
			if (!afValidate_Search(vName)) {
				break;
			}
			<%'メニュー明細画面はレシピ登録食材のみ %>
			if ($("input[name=rdoSupportPattern]:checked").val() != "<% = P_CON_SUPPORT_PATTERN_RECIPE_SHOKUZAI %>") {
				$("input[name=rdoMeisaiDisplayTani]").val(["<% = P_CON_MEISAI_DISPLAY_TANI_HACCHU_BUNRUI %>"]);
			}
			<%'クッキー保存 %>
			csSetCookie("rdoSearch_HacchuBunruiTani", $("input[name=rdoSearch_HacchuBunruiTani]:checked").val());
			csSetCookie("rdoSearch_SupportTani", $("input[name=rdoSearch_SupportTani]:checked").val());
			csSetCookie("rdoSupportPattern", $("input[name=rdoSupportPattern]:checked").val());
			csSetCookie("rdoRegistMethod", $("input[name=rdoRegistMethod]:checked").val());
			csSetCookie("rdoMeisaiDisplayTani", $("input[name=rdoMeisaiDisplayTani]:checked").val());
			if ($("input[name=rdoSupportPattern]:checked").val() == "<%=P_CON_SUPPORT_PATTERN_RECIPE_SHOKUZAI%>") {
				csSetCookie("selDisplayCount", $("#selDisplayCount_ForRecipe").val());
			} else {
				csSetCookie("selDisplayCount", $("#selDisplayCount_ForNyushukko").val());
			}
			csSetCookie("rdoDeleteJyoken", $("input[name=rdoDeleteJyoken]:checked").val());
			csSetCookie("selDeleteJyokenKikan", $("#selDeleteJyokenKikan").val());
			<%'フォームの送信 %>
			if ($("input[name=rdoMeisaiDisplayTani]:checked").val() == "<%= P_CON_MEISAI_DISPLAY_TANI_MENU %>") {
				$("#hidKensaku_ShoriMode").val( "<%= P_CON_SHORI_MODE_MENU_MEISAI %>" );
			} else {
				$("#hidKensaku_ShoriMode").val( "<%= P_CON_SHORI_MODE_HACCHU_BUNRUI_MEISAI %>" );
			}
			if (vName == "imgCmdJyokenRegist") {
				$("#hidKensaku_DisplayPattern").val( "<%= P_CON_DISPLAY_PATTERN_CMD_JYOKEN_REGIST %>" );
			} else {
				$("#hidKensaku_DisplayPattern").val( "<%= P_CON_DISPLAY_PATTERN_CMD_PATTERN_REGIST %>" );
			}
			frmSearch.submit();
			break;
		case "imgCmdObPattern": // 『OB登録ﾊﾟﾀｰﾝ設定』（コマンド）
			<%'クッキー保存 %>
			csSetCookie("rdoSearch_HacchuBunruiTani", $("input[name=rdoSearch_HacchuBunruiTani]:checked").val());
			csSetCookie("rdoSearch_SupportTani", $("input[name=rdoSearch_SupportTani]:checked").val());
			csSetCookie("rdoSupportPattern", $("input[name=rdoSupportPattern]:checked").val());
			csSetCookie("rdoRegistMethod", $("input[name=rdoRegistMethod]:checked").val());
			csSetCookie("rdoMeisaiDisplayTani", $("input[name=rdoMeisaiDisplayTani]:checked").val());
			if ($("input[name=rdoSupportPattern]:checked").val() == "<%=P_CON_SUPPORT_PATTERN_RECIPE_SHOKUZAI%>") {
				csSetCookie("selDisplayCount", $("#selDisplayCount_ForRecipe").val());
			} else {
				csSetCookie("selDisplayCount", $("#selDisplayCount_ForNyushukko").val());
			}
			csSetCookie("rdoDeleteJyoken", $("input[name=rdoDeleteJyoken]:checked").val());
			csSetCookie("selDeleteJyokenKikan", $("#selDeleteJyokenKikan").val());
			asOnClickCmdObPattern();
			break;
		case "imgCmdHistory": // 『作成支援実行履歴』（コマンド）
			asOpenPopupHistoryLayer();
			break;
		case "imgRecipeUpdateDate_Calender": // 『レシピ更新日』（カレンダー）
			csSetCalender("selRecipeUpdateDate_Y", "selRecipeUpdateDate_M", "selRecipeUpdateDate_D", "レシピ更新日", "", null, "<%=Year(Now)-2%>", "<%=Year(Now)+1%>", 420, 60);
			break;
		case "imgMenuKikanF_Calender": // 『利用可能メニュー期間(From)』（カレンダー）
			csSetCalender("selMenuKikanF_Y", "selMenuKikanF_M", "selMenuKikanF_D", "利用可能メニュー期間(From)", "", null, "<%=Year(Now)-2%>", "<%=Year(Now)+1%>", 460, 60);
			break;
		case "imgMenuKikanT_Calender": // 『利用可能メニュー期間(To)』（カレンダー）
			csSetCalender("selMenuKikanT_Y", "selMenuKikanT_M", "selMenuKikanT_D", "利用可能メニュー期間(To)", "", null, "<%=Year(Now)-2%>", "<%=Year(Now)+1%>", 460, 500);
			break;
		case "imgTaishoKikanF_Calender": // 『実績データ対象期間(From)』（カレンダー）
			csSetCalender("selTaishoKikanF_Y", "selTaishoKikanF_M", "selTaishoKikanF_D", "実績データ対象期間(From)", "", null, "<%=Year(Now)-2%>", "<%=Year(Now)+1%>", 190, 60);
			break;
		case "imgTaishoKikanT_Calender": // 『実績データ対象期間(To)』（カレンダー）
			csSetCalender("selTaishoKikanT_Y", "selTaishoKikanT_M", "selTaishoKikanT_D", "実績データ対象期間(To)", "", null, "<%=Year(Now)-2%>", "<%=Year(Now)+1%>", 200, 500);
			break;
		case "imgReset": // 『入力リセット』（ボタン）
			asReset(true);
			break;
	}
}
<%
'************************************************************************
'*  JS関数名    : asBindEventCommonHtml
'*  機能概要    : 共通に存在するHTMLイベントのバインド処理
'*  引数        : 無し
'*  備考        : 要素が動的に増えたりしないのでliveでなくclick(fn)を使用
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function asBindEventCommonHtml() {
	// ガイダンスリンク
	$("#idGuidanceLink").click(asChangeGuidanceDisplay);
	// ガイダンス用のイベント発動
	$("#idFrmSearch input").click(asActionFormForGuidance);
	$("#idFrmSearch textarea").click(asActionFormForGuidance);
	$("#idFrmSearch select").change(asActionFormForGuidance);
	// 発注分類設定単位・支援単位
	$("input[name=rdoSearch_HacchuBunruiTani], input[name=rdoSearch_SupportTani]").click(function(){asChangeHacchuBunruiSupportTani(true)});
	// 支援パターン・登録方法・削除条件
	$("input[name=rdoSupportPattern], input[name=rdoRegistMethod], input[name=rdoDeleteJyoken]").click(asChangeSupportPattern);
	// メニューコード・指定方法
	$("input[name=rdoMenuCodeShiteiMethod]").click(asChangeMenuCodeShiteiMethod);
}
<%
'************************************************************************
'*  JS関数名    : asReset
'*  機能概要    : リセット処理（入力リセット・初期表示）
'*  引数        : vResetFlg : 入力リセット押下時はtrue、初期表示時はfalse
'*  備考        : 無し
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function asReset(vResetFlg) {
	if (vResetFlg) {
		// selectの中身もクリアする
		frmSearch.reset();
	}
	// Cookie値で初期化
	var xValue;
	<% If apblnSearch_ExistGyotai Then %>
	<%		If apblnSearch_ExistTenpo Then %>
	xValue = asGetCookieWithDefault("rdoSearch_HacchuBunruiTani", "<% = P_CON_HACCHU_BUNRUI_TANI_GYOTAI %>");
	<%		Else %>
	xValue = "<% = P_CON_HACCHU_BUNRUI_TANI_GYOTAI %>";
	<%		End If %>
	<% Else %>
	xValue = "<% = P_CON_HACCHU_BUNRUI_TANI_TENPO %>";
	<% End If %>
	$("input[name=rdoSearch_HacchuBunruiTani]").val([xValue]);
	xValue = asGetCookieWithDefault("rdoSearch_SupportTani", "<% = P_CON_SUPPORT_TANI_INDIVIDUAL %>");
	$("input[name=rdoSearch_SupportTani]").val([xValue]);
	xValue = asGetCookieWithDefault("rdoSupportPattern", "<% = P_CON_SUPPORT_PATTERN_NYUSHUKKO %>");
	<% If apblnSearch_DisplayRecipe Then %>
	$("input[name=rdoSupportPattern]").val([xValue]);
	<% Else %>
	if (xValue == "<% = P_CON_SUPPORT_PATTERN_RECIPE_SHOKUZAI %>") {
		$("input[name=rdoSupportPattern]").val(["<% = P_CON_SUPPORT_PATTERN_NYUSHUKKO %>"]);
	} else {
		$("input[name=rdoSupportPattern]").val([xValue]);
	}
	<% End If %>
	xValue = asGetCookieWithDefault("rdoRegistMethod", "<% = P_CON_REGIST_METHOD_ADD %>");
	$("input[name=rdoRegistMethod]").val([xValue]);
	xValue = asGetCookieWithDefault("rdoMeisaiDisplayTani", "<% = P_CON_MEISAI_DISPLAY_TANI_HACCHU_BUNRUI %>");
	$("input[name=rdoMeisaiDisplayTani]").val([xValue]);
	xValue = asGetCookieWithDefault("selDisplayCount", "<% = P_CON_MAX_COUNT_DEFAULT %>");
	$("#selDisplayCount_ForRecipe").val(xValue);
	$("#selDisplayCount_ForNyushukko").val(xValue);
	xValue = asGetCookieWithDefault("rdoDeleteJyoken", "<% = P_CON_DELETE_JYOKEN_NONE %>");
	$("input[name=rdoDeleteJyoken]").val([xValue]);
	xValue = asGetCookieWithDefault("selDeleteJyokenKikan", "<% = P_CON_DELETE_JYOKEN_KIKAN_DEFAULT %>");
	$("#selDeleteJyokenKikan").val(xValue);
	
	// 画面表示項目の表示制御
	asChangeHacchuBunruiSupportTani(vResetFlg);
	asChangeSupportPattern();
	asChangeMenuCodeShiteiMethod();
	asChangeGuidanceDisplayReset();
}
function asGetCookieWithDefault(vKey, vDefault) {
	var xValue = csGetCookie(vKey);
	return ((xValue == "" || xValue == "undefined") ? vDefault : xValue);
}
<%
'************************************************************************
'*  JS関数名    : asChangeKensakuDisplay
'*  機能概要    : 検索条件入力部の表示設定
'*  引数        : 0または省略:切替、1:表示化、-1:非表示化
'*  備考        : 無し
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function asChangeKensakuDisplay(vFlg) {
	var xblnFlg = ($("#divSearch").css("display") == "block");
	switch (vFlg) {
		case 1:
			xblnFlg = false;
			break;
		case -1:
			xblnFlg = true;
			break;
	}
	if (xblnFlg){
		asChangeGuidanceDisplay(-1);
		$("#idGuidanceLink").css("visibility","hidden");
		$("#divSearch").hide();
		//画像はOPENの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA%>'
		document.imgSearchLayer.alt = '出力条件を表示します'
	}else{
		$("#idGuidanceLink").css("visibility","visible");
		$("#divSearch").show();
		//画像はCLOSEの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA%>'
		document.imgSearchLayer.alt = '出力条件を非表示にします'
	}
}
<%
'************************************************************************
'*  JS関数名    : asChangeHacchuBunruiSupportTani
'*  機能概要    : 発注分類設定単位・支援単位の変更時処理
'*  引数        : vResetFlg : 入力リセット押下時はtrue、初期表示時はfalse
'*  備考        : 無し
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function asChangeHacchuBunruiSupportTani(vResetFlg) {
	var xHacchuBunruiTani = $("input[name=rdoSearch_HacchuBunruiTani]:checked").val();
	var xSupportTani = $("input[name=rdoSearch_SupportTani]:checked").val();
	$(".trSearch_Tani").hide();
	$(".trSearch_Tani input").attr("disabled","disabled");
	switch (xHacchuBunruiTani) {
	case "<%=P_CON_HACCHU_BUNRUI_TANI_GYOTAI%>":
		$(".lblHacchuBunruiTani").html("業態");
		break;
	case "<%=P_CON_HACCHU_BUNRUI_TANI_TENPO%>":
		$(".lblHacchuBunruiTani").html("店舗");
		break;
	}
	$("#idGyotaiSelector").attr("name","disabled");
	$("#idTenpoSelector").attr("name","disabled");
	$("#idGyotaiSelector_Common").attr("name","disabled");
	$("#idTenpoSelector_Common").attr("name","disabled");
	$("#idHacchuBunruiSelector_Gyotai").attr("name","disabled");
	$("#idHacchuBunruiSelector_Tenpo").attr("name","disabled");
	$("#idHacchuBunruiSelector_GyotaiCommon").attr("name","disabled");
	$("#idHacchuBunruiSelector_TenpoCommon").attr("name","disabled");
	switch (xSupportTani) {
	case "<%=P_CON_SUPPORT_TANI_INDIVIDUAL%>":
		switch (xHacchuBunruiTani) {
		case "<%=P_CON_HACCHU_BUNRUI_TANI_GYOTAI%>":
			//業態個別
			$("#trSearch_GyotaiIndividual").show();
			$("#trSearch_GyotaiIndividual input").removeAttr("disabled");
			$("#idHacchuBunruiSelector_Gyotai").attr("name","selHacchuBunrui");
			$("#idGyotaiSelector").attr("name","selGyotai");
			if (ag_idHacchuBunruiSelector_Gyotai_LoadFlag) {
				ag_idHacchuBunruiSelector_Gyotai_DisabledFlag = false;
			} else {
				$("#idHacchuBunruiSelector_Gyotai").removeAttr("disabled");
			}
			if (ag_idGyotaiSelector_LoadFlag) {
				ag_idGyotaiSelector_DisabledFlag = false;
			} else {
				$("#idGyotaiSelector").removeAttr("disabled");
				if (vResetFlg) {
					$("#idGyotaiSelector").val(0);
					$("#idGyotaiSelector").change();
				}
			}
			break;
		case "<%=P_CON_HACCHU_BUNRUI_TANI_TENPO%>":
			//店舗個別
			$("#trSearch_TenpoIndividual").show();
			$("#trSearch_TenpoIndividual input").removeAttr("disabled");
			$("#idHacchuBunruiSelector_Tenpo").attr("name","selHacchuBunrui");
			$("#idTenpoSelector").attr("name","selTenpo");
			if (ag_idHacchuBunruiSelector_Tenpo_LoadFlag) {
				ag_idHacchuBunruiSelector_Tenpo_DisabledFlag = false;
			} else {
				$("#idHacchuBunruiSelector_Tenpo").removeAttr("disabled");
			}
			if (ag_idTenpoSelector_LoadFlag) {
				ag_idTenpoSelector_DisabledFlag = false;
			} else {
				$("#idTenpoSelector").removeAttr("disabled");
				if (vResetFlg) {
					$("#idTenpoSelector").val(0);
					$("#idTenpoSelector").change();
				}
			}
			break;
		}
		break;
	case "<%=P_CON_SUPPORT_TANI_COMMON%>":
		switch (xHacchuBunruiTani) {
		case "<%=P_CON_HACCHU_BUNRUI_TANI_GYOTAI%>":
			//業態共通
			$("#trSearch_GyotaiCommon").show();
			$("#trSearch_GyotaiCommon input").removeAttr("disabled");
			$("#idHacchuBunruiSelector_GyotaiCommon").attr("name","selHacchuBunrui");
			$("#idGyotaiSelector_Common").attr("name","selGyotai");
			if (ag_idHacchuBunruiSelector_GyotaiCommon_LoadFlag) {
				ag_idHacchuBunruiSelector_GyotaiCommon_DisabledFlag = false;
			} else {
				$("#idHacchuBunruiSelector_GyotaiCommon").removeAttr("disabled");
			}
			if (ag_idGyotaiSelector_Common_LoadFlag) {
				ag_idGyotaiSelector_Common_DisabledFlag = false;
			} else {
				$("#idGyotaiSelector_Common").removeAttr("disabled");
				if (vResetFlg) {
					$("#idGyotaiSelector_Common").val(0);
					$("#idGyotaiSelector_Common").change();
				}
			}
			break;
		case "<%=P_CON_HACCHU_BUNRUI_TANI_TENPO%>":
			//店舗共通
			$("#trSearch_TenpoCommon").show();
			$("#trSearch_TenpoCommon input").removeAttr("disabled");
			$("#idHacchuBunruiSelector_TenpoCommon").attr("name","selHacchuBunrui");
			$("#idTenpoSelector_Common").attr("name","selTenpo");
			if (ag_idHacchuBunruiSelector_TenpoCommon_LoadFlag) {
				ag_idHacchuBunruiSelector_TenpoCommon_DisabledFlag = false;
			} else {
				$("#idHacchuBunruiSelector_TenpoCommon").removeAttr("disabled");
			}
			if (ag_idTenpoSelector_Common_LoadFlag) {
				ag_idTenpoSelector_Common_DisabledFlag = false;
			} else {
				$("#idTenpoSelector_Common").removeAttr("disabled");
				if (vResetFlg) {
					$("#idTenpoSelector_Common").val(0);
					$("#idTenpoSelector_Common").change();
				}
			}
			break;
		}
		break;
	}
}

<%
'************************************************************************
'*  JS関数名    : asChangeSupportPattern
'*  機能概要    : 支援パターンの変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function asChangeSupportPattern() {
	var xSupportPattern = $("input[name=rdoSupportPattern]:checked").val();
	var xRegistMethod = $("input[name=rdoRegistMethod]:checked").val();
	if (xSupportPattern == "<%=P_CON_SUPPORT_PATTERN_RECIPE_SHOKUZAI%>" || xRegistMethod == "<%=P_CON_REGIST_METHOD_ADD%>") {
		$("#trSearch_DeleteJyoken").hide();
		$("#trSearch_DeleteJyoken input, #trSearch_DeleteJyoken select").attr("disabled","disabled");
		$("select[name=selDeleteJyokenKikan]").val(asGetCookieWithDefault("selDeleteJyokenKikan", "<% = P_CON_DELETE_JYOKEN_KIKAN_DEFAULT %>"));
	} else {
		$("#trSearch_DeleteJyoken").show();
		$("#trSearch_DeleteJyoken input, #trSearch_DeleteJyoken select").removeAttr("disabled");
		if ($("input[name=rdoDeleteJyoken]:checked").val() == "<% = P_CON_DELETE_JYOKEN_NONE %>") {
			$("#selDeleteJyokenKikan").attr("disabled","disabled");
		} else {
			$("#selDeleteJyokenKikan").removeAttr("disabled");
		}
	}
	if (xSupportPattern == "<%=P_CON_SUPPORT_PATTERN_RECIPE_SHOKUZAI%>") {
		$(".tblSearch_ForNyushukko").hide();
		$(".tblSearch_ForNyushukko input, .tblSearch_ForNyushukko select").attr("disabled","disabled");
		$("#idShiiresakiSelector_ForNyushukko").attr("name","disabled");
		$("#idShiiresakiSelector_ForRecipe").attr("name","selShiiresaki");
		$(".tblSearch_ForRecipe").show();
		$(".tblSearch_ForRecipe input, .tblSearch_ForRecipe select").removeAttr("disabled");
		if (xRegistMethod == "<%=P_CON_REGIST_METHOD_ADD%>") {
			$("#selRecipeUpdateDate_Y, #selRecipeUpdateDate_M, #selRecipeUpdateDate_D, #btnRecipeUpdateDate_Clear").removeAttr("disabled");
			$("#imgRecipeUpdateDate_Calender_Disabled").hide();
			$("#imgRecipeUpdateDate_Calender").show();
		} else {
			$("#selRecipeUpdateDate_Y, #selRecipeUpdateDate_M, #selRecipeUpdateDate_D, #btnRecipeUpdateDate_Clear").attr("disabled","disabled");
			$("#imgRecipeUpdateDate_Calender").hide();
			$("#imgRecipeUpdateDate_Calender_Disabled").show();
		}
		asChangeMenuCodeShiteiMethod();
	} else {
		$(".tblSearch_ForRecipe").hide();
		$(".tblSearch_ForRecipe input, .tblSearch_ForRecipe select").attr("disabled","disabled");
		$("#idShiiresakiSelector_ForRecipe").attr("name","disabled");
		$("#idShiiresakiSelector_ForNyushukko").attr("name","selShiiresaki");
		$(".tblSearch_ForNyushukko").show();
		$(".tblSearch_ForNyushukko input, .tblSearch_ForNyushukko select").removeAttr("disabled");
	}
}

<%
'************************************************************************
'*  JS関数名    : asChangeMenuCodeShiteiMethod
'*  機能概要    : メニューコード・指定方法の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function asChangeMenuCodeShiteiMethod() {
	var xMenuCodeShiteiMethod = $("input[name=rdoMenuCodeShiteiMethod]:checked").val();
	switch (xMenuCodeShiteiMethod) {
	case "<%=P_CON_SHITEI_METHOD_VALUE%>":
	case "<%=P_CON_SHITEI_METHOD_PREFIX_SEARCH%>":
		//値指定 or 前方一致
		$("#txtMenuCodeFrom").removeAttr("disabled");
		$("#txtMenuCodeTo").attr("disabled", "disabled");
		$("#txtMenuCode").attr("disabled", "disabled");
		$("#txtMenuCodeFrom").removeClass("txtDisabled");
		$("#txtMenuCodeTo").addClass("txtDisabled");
		$("#txtMenuCode").addClass("txtDisabled");
		$("#idMenuCodeTextArea").hide();
		$("#idMenuCodeText").show();
		break;
	case "<%=P_CON_SHITEI_METHOD_MULTIPLE%>":
		//複数指定
		$("#txtMenuCodeFrom").attr("disabled", "disabled");
		$("#txtMenuCodeTo").attr("disabled", "disabled");
		$("#txtMenuCode").removeAttr("disabled");
		$("#txtMenuCodeFrom").addClass("txtDisabled");
		$("#txtMenuCodeTo").addClass("txtDisabled");
		$("#txtMenuCode").removeClass("txtDisabled");
		$("#idMenuCodeText").hide();
		$("#idMenuCodeTextArea").show();
		break;
	case "<%=P_CON_SHITEI_METHOD_RANGE%>":
		//範囲指定
		$("#txtMenuCodeFrom").removeAttr("disabled");
		$("#txtMenuCodeTo").removeAttr("disabled");
		$("#txtMenuCode").attr("disabled", "disabled");
		$("#txtMenuCodeFrom").removeClass("txtDisabled");
		$("#txtMenuCodeTo").removeClass("txtDisabled");
		$("#txtMenuCode").addClass("txtDisabled");
		$("#idMenuCodeTextArea").hide();
		$("#idMenuCodeText").show();
		break;
	}
}

<%
'************************************************************************
'*  JS関数名    : afValidate_Search
'*  機能概要    : 入力チェック処理
'*  引数        : vName : コマンドボタン名称（"imgCmdJyokenRegist" or "imgCmdPatternRegist"）
'*  備考        : true:入力チェックOK、false:入力チェックNG
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function afValidate_Search(vName) {
	var xSupportPattern = $("input[name='rdoSupportPattern']:checked").val();
	var xValues;
	if (vName == "imgCmdJyokenRegist") {
		if (xSupportPattern == <% = P_CON_SUPPORT_PATTERN_RECIPE_SHOKUZAI %>) {
			<%'メニューグループ：必須チェック%>
			xValues = $("#idMenuGroupSelector").val() || [];
			if (xValues.length == 0) {
				<%'メニューグループを選択してください%>
				alert(cfReplaceMessage(MSG_ERR001, "メニューグループ"));
				$("#idMenuGroupSelector").focus();
				return false;
			}
			<%'メニュー部門：必須チェック%>
			xValues = $("#idMenuBumonSelector").val() || [];
			if (xValues.length == 0) {
				<%'メニュー部門を選択してください%>
				alert(cfReplaceMessage(MSG_ERR001, "メニュー部門"));
				$("#idMenuBumonSelector").focus();
				return false;
			}
			<%'メニュー分類１：必須チェック%>
			xValues = $("#idMenuBunrui1Selector").val() || [];
			if (xValues.length == 0) {
				<%'メニュー分類１を選択してください%>
				alert(cfReplaceMessage(MSG_ERR001, "メニュー分類１"));
				$("#idMenuBunrui1Selector").focus();
				return false;
			}
			<%'メニュー分類２：必須チェック%>
			xValues = $("#idMenuBunrui2Selector").val() || [];
			if (xValues.length == 0) {
				<%'メニュー分類２を選択してください%>
				alert(cfReplaceMessage(MSG_ERR001, "メニュー分類２"));
				$("#idMenuBunrui2Selector").focus();
				return false;
			}
			switch($("input[name='rdoMenuCodeShiteiMethod']:checked").val() - 0) {
			case <%=P_CON_SHITEI_METHOD_RANGE%>:
			case <%=P_CON_SHITEI_METHOD_VALUE%>:
			case <%=P_CON_SHITEI_METHOD_PREFIX_SEARCH%>:
				<%'メニューコードFrom/To：不正文字チェック・大小チェック%>
				cfValidateSQL_ById("txtMenuCodeFrom");
				cfConvertToHankaku_ById("txtMenuCodeFrom");
				if (!cfValidateHankakuLength_ById("txtMenuCodeFrom", 14)) {
					return false;
				}
				if ($("input[name='rdoMenuCodeShiteiMethod']:checked").val() - 0 == <%=P_CON_SHITEI_METHOD_RANGE%>) {
					cfValidateSQL_ById("txtMenuCodeTo");
					cfConvertToHankaku_ById("txtMenuCodeTo");
					if (!cfValidateHankakuLength_ById("txtMenuCodeTo", 14)) {
						return false;
					}
					if ($("#txtMenuCodeFrom").val() != "" && $("#txtMenuCodeTo").val() != "") {
						if ($("#txtMenuCodeFrom").val() > $("#txtMenuCodeTo").val()) {
							alert("メニューコードの範囲指定が誤っています");
							$("#txtMenuCodeFrom").focus();
							return;
						}
					}
				} else {
					$("#txtMenuCodeTo").val("");
				}
				break;
			case <%=P_CON_SHITEI_METHOD_MULTIPLE%>:
				<%'メニューコード：不正文字チェック・桁数チェック・指定数チェック%>
				cfValidateSQL_ById("txtMenuCode");
				cfConvertToHankaku_ById("txtMenuCode");
				var xArray = $("#txtMenuCode").val().replace(/\r\n/g, ",").replace(/\r/g, ",").replace(/\n/g, ",").split(",");
				for (var xIdx in xArray) {
					if (xArray[xIdx] != "") {
						$("#txtMenuCodeTemp").val(jQuery.trim(xArray[xIdx]));
						if (!cfValidateHankakuLength_ById("txtMenuCodeTemp", 14)) {
							$("#txtMenuCode").focus();
							return false;
						}
					} else {
						xArray.splice(xIdx, 1);
					}
				}
				if (xArray.length > <% = P_CON_MAX_MENU_CODE_MULTIPLE %>) {
					alert("<% = P_CON_MAX_MENU_CODE_MULTIPLE %>件まで指定可能です");
					$("#txtMenuCode").focus();
					return false;
				}
				break;
			}
			<%'メニュー名称：不正文字ﾁｪｯｸ%>
			cfValidateSQL_ById("txtMenuName");
			if (!cfValidateZenkakuLength_ById("txtMenuName", 50)) {
				return false;
			}
			<%'レシピ更新日：妥当性チェック%>
			if ($("#selRecipeUpdateDate_Y").val() != "    " || $("#selRecipeUpdateDate_M").val() != "  " || $("#selRecipeUpdateDate_D").val() != "  ") {
				if (!cfValidateIsDate_ById("selRecipeUpdateDate_Y", "selRecipeUpdateDate_M", "selRecipeUpdateDate_D")) {
					return false;
				}
			}
			<%'利用可能メニュー：妥当性チェック・大小チェック%>
			if ($("#selMenuKikanF_Y").val() != "    " || $("#selMenuKikanF_M").val() != "  " || $("#selMenuKikanF_D").val() != "  ") {
				if (!cfValidateIsDate_ById("selMenuKikanF_Y", "selMenuKikanF_M", "selMenuKikanF_D")) {
					return false;
				}
			}
			if ($("#selMenuKikanT_Y").val() != "    " || $("#selMenuKikanT_M").val() != "  " || $("#selMenuKikanT_D").val() != "  ") {
				if (!cfValidateIsDate_ById("selMenuKikanT_Y", "selMenuKikanT_M", "selMenuKikanT_D")) {
					return false;
				}
			}
			if ($("#selMenuKikanF_Y").val() != "    " && $("#selMenuKikanF_M").val() != "  " && $("#selMenuKikanF_D").val() != "  "
			 && $("#selMenuKikanT_Y").val() != "    " && $("#selMenuKikanT_M").val() != "  " && $("#selMenuKikanT_D").val() != "  ") {
				if (!cfValidateDateCompare_ById("selMenuKikanF_Y", "selMenuKikanF_M", "selMenuKikanF_D", "selMenuKikanT_Y", "selMenuKikanT_M", "selMenuKikanT_D")) {
					return false;
				}
			}
			<%'仕入先：必須チェック%>
			xValues = $("#idShiiresakiSelector_ForRecipe").val() || [];
			if (xValues.length == 0) {
				<%'仕入先を選択してください%>
				alert(cfReplaceMessage(MSG_ERR001, "仕入先"));
				$("#idShiiresakiSelector_ForRecipe").focus();
				return false;
			}
			$("#idBumonSelector").val([0]);
		} else {
			<%'実績データ対象期間：妥当性チェック・大小チェック%>
			if ($("#selTaishoKikanF_Y").val() != "    " || $("#selTaishoKikanF_M").val() != "  " || $("#selTaishoKikanF_D").val() != "  ") {
				if (!cfValidateIsDate_ById("selTaishoKikanF_Y", "selTaishoKikanF_M", "selTaishoKikanF_D")) {
					return false;
				}
			}
			if ($("#selTaishoKikanT_Y").val() != "    " || $("#selTaishoKikanT_M").val() != "  " || $("#selTaishoKikanT_D").val() != "  ") {
				if (!cfValidateIsDate_ById("selTaishoKikanT_Y", "selTaishoKikanT_M", "selTaishoKikanT_D")) {
					return false;
				}
			}
			if ($("#selTaishoKikanF_Y").val() != "    " && $("#selTaishoKikanF_M").val() != "  " && $("#selTaishoKikanF_D").val() != "  "
			 && $("#selTaishoKikanT_Y").val() != "    " && $("#selTaishoKikanT_M").val() != "  " && $("#selTaishoKikanT_D").val() != "  ") {
				if (!cfValidateDateCompare_ById("selTaishoKikanF_Y", "selTaishoKikanF_M", "selTaishoKikanF_D", "selTaishoKikanT_Y", "selTaishoKikanT_M", "selTaishoKikanT_D")) {
					return false;
				}
			}
			<%'部門：必須チェック%>
			xValues = $("#idBumonSelector").val() || [];
			if (xValues.length == 0) {
				<%'部門を選択してください%>
				alert(cfReplaceMessage(MSG_ERR001, "部門"));
				$("#idBumonSelector").focus();
				return false;
			}
			<%'仕入先：必須チェック%>
			xValues = $("#idShiiresakiSelector_ForNyushukko").val() || [];
			if (xValues.length == 0) {
				<%'仕入先を選択してください%>
				alert(cfReplaceMessage(MSG_ERR001, "仕入先"));
				$("#idShiiresakiSelector_ForNyushukko").focus();
				return false;
			}
			$("#idMenuGroupSelector").val([0]);
			$("#idMenuBumonSelector").val([0]);
			$("#idMenuBunrui1Selector").val([0]);
			$("#idMenuBunrui2Selector").val([0]);
			$("#txtMenuCodeFrom").val("");
			$("#txtMenuCodeTo").val("");
			$("#txtMenuCode").val("");
			$("#txtMenuName").val("");
		}
		<%'食材大分類：必須チェック%>
		xValues = $("#idDaiBunruiSelector").val() || [];
		if (xValues.length == 0) {
			<%'食材大分類を選択してください%>
			alert(cfReplaceMessage(MSG_ERR001, "食材大分類"));
			$("#idDaiBunruiSelector").focus();
			return false;
		}
		<%'食材中分類：必須チェック%>
		xValues = $("#idChuBunruiSelector").val() || [];
		if (xValues.length == 0) {
			<%'食材中分類を選択してください%>
			alert(cfReplaceMessage(MSG_ERR001, "食材中分類"));
			$("#idChuBunruiSelector").focus();
			return false;
		}
	}
	return true;
}
<%
'************************************************************************
'*  JS関数名    : asOnClickCmdObPattern
'*  機能概要    : 『OB登録ﾊﾟﾀｰﾝ設定』コマンドボタン押下時の実行処理（submit画面遷移）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function asOnClickCmdObPattern() {
	$("#hidKensaku_ShoriMode").val( "<%= P_CON_SHORI_MODE_OB_PATTERN %>" );
	frmSearch.submit();
}
<%
'************************************************************************
'*  JS関数名    : asOpenPopupHistoryLayer
'*  機能概要    : 『作成支援実行履歴』コマンドボタン押下時の実行処理（レイヤ表示・ajax）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function asOpenPopupHistoryLayer() {
	// 明細Divをクリア
	$("#idHistoryLayerMeisai").html("");
	$("#idHistoryLayer").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#idHistoryLayerMeisai").load
		(  "../tmfe00/history_layer_ajax.asp"
		  , { strLogName : "<% = apstrLogName %>"}
		  , function(text, status) {asOpenPopupHistoryLayer_CallBack(text, status);}
		);
}
function asOpenPopupHistoryLayer_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		// レイヤーを表示
		afShowLayer("idHistoryLayer");
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#idHistoryLayerMeisai").html(text);
		$("#idHistoryLayerMeisai").show();
		afShowLayer("idHistoryLayer");
		<%End If%>
	}
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}
<%
'************************************************************************
'*  JS関数名    : asOnClickSupportExecuteDate
'*  機能概要    : 『作成支援実行日時』（オーダーブック作成支援実行履歴）リンク押下時の実行処理（submit画面遷移）
'*  引数        : vShoriId          : 処理ID
'*              : vHacchuBunruiTani : 発注分類設定単位
'*              : vSupportTani      : 支援単位
'*              : vSupportPattern   : 支援パターン
'*              : vRegistMethod     : 登録方法
'*  備考        : 無し
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function asOnClickSupportExecuteDate(vShoriId, vHacchuBunruiTani, vSupportTani, vSupportPattern, vRegistMethod) {
	frmMoveHistoryToHacchuBunruiMeisai.hidShoriId.value = vShoriId;
	$("#hidMoveHistory_rdoSearch_HacchuBunruiTani").val(vHacchuBunruiTani);
	$("#hidMoveHistory_rdoSearch_SupportTani").val(vSupportTani);
	$("#hidMoveHistory_rdoSupportPattern").val(vSupportPattern);
	$("#hidMoveHistory_rdoRegistMethod").val(vRegistMethod);
	$("#frmMoveHistoryToHacchuBunruiMeisai input.hidMoveHistory").each(function() {
		$(this).attr("name", $(this).attr("id").substring(15)); <%' 15 = "hidMoveHistory_".length %>
	});
	frmMoveHistoryToHacchuBunruiMeisai.submit();
}
<%
'************************************************************************
'*  JS関数名    : asOnClickFileSupportResult
'*	機能概要    : 『作成支援結果』（オーダーブック作成支援実行履歴）押下時の実行処理（CSVダウンロード）
'*  引数        : vShoriId          : 処理ID
'*              : vHacchuBunruiTani : 発注分類設定単位
'*  備考        : 無し
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function asOnClickFileSupportResult(vShoriId, vHacchuBunruiTani) {
	frmHistoryToDownload.hidHacchuBunruiTani.value = vHacchuBunruiTani;
	frmHistoryToDownload.hidShoriId.value = vShoriId;
	frmHistoryToDownload.hidDownloadType.value = <% = P_CON_DOWNLOAD_TYPE_SUPPORT_RESULT %>;
	frmHistoryToDownload.submit();
}
<%
'************************************************************************
'*  JS関数名    : asOnClickFileObRegistResult
'*	機能概要    : 『OB反映結果』（オーダーブック作成支援実行履歴）押下時の実行処理（CSVダウンロード）
'*  引数        : vShoriId          : 処理ID
'*              : vHacchuBunruiTani : 発注分類設定単位
'*  備考        : 無し
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function asOnClickFileObRegistResult(vShoriId, vHacchuBunruiTani) {
	frmHistoryToDownload.hidHacchuBunruiTani.value = vHacchuBunruiTani;
	frmHistoryToDownload.hidShoriId.value = vShoriId;
	frmHistoryToDownload.hidDownloadType.value = <% = P_CON_DOWNLOAD_TYPE_OBREGIST_RESULT %>;
	frmHistoryToDownload.submit();
}
// -->
</script>
<%
End Sub
%>
