<!-- foodInfo_layer_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_FoodInfo_Layer()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_FoodInfo_Layer()
'*  機能概要    : 食材情報設定レイヤのJavaScriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 19.2.12  No.19_003 店舗価格マスタ一覧表示の不具合対応(s-912) by 末永
'************************************************************************
	'業者大分類セレクトボックスを利用
	Call csIncludeGyoshaDaiBunruiSelectHeader_TN("selDaiBunrui_FoodInfo", apblnConst_DebugMode)
	'業者中分類セレクトボックスを利用
	Call csIncludeGyoshaChuBunruiSelectHeader_TN("selChuBunrui_FoodInfo", apblnConst_DebugMode)
	'業者小分類セレクトボックスを利用
	Call csIncludeGyoshaShoBunruiSelectHeader_TN("selShoBunrui_FoodInfo", apblnConst_DebugMode)
	'発注先仕入先テキスト検索を利用
	Call csIncludeHacchuSakiShiiresakiTextHeader_TN("txtOldShiiresakiCode_FoodInfo", apblnConst_DebugMode)
	Call csIncludeHacchuSakiShiiresakiTextHeader_TN("txtNewShiiresakiCode_FoodInfo", apblnConst_DebugMode)
%>
<script type="text/javascript">
<!--

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼'%>

$(function(){
	
	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------
	$("#idFoodInfoLayerMeisai img.img_button").click(function(){
		
		// 全画像ボタンをdisabled化
		$(".img_button").prop("disabled", true);
		
		// name属性からどの画像ボタンが押下されたかを判断
		var xName = $(this).attr("name");
		switch (xName) {
			case "imgSave_FoodInfoLayer":	// 『一時保存』
				// 入力検索条件をチェック
				if (!afValidateInput_FoodInfoLayer()) {
					break;
				}
				
				// 一時保存
				asSave_FoodInfoLayer();
				break;
		    case "imgUpdate_FoodInfoLayer":	// 『更新』
		        // 入力検索条件をチェック
		        if (!afValidateInput_FoodInfoLayer()) {
		            break;
		        }
		        if (!confirm(MSG_COMF003)) {
		            break;
		        }
		        // 更新
		        asUpdate_FoodInfoLayer();
				break;
			case "imgNewShiiresakiBeginDate_Calender":	// 『新発注先仕入先開始日』（カレンダー）
				csSetCalender("txtNewShiiresakiBeginDate_Y", "selNewShiiresakiBeginDate_M", "selNewShiiresakiBeginDate_D"
							, "新発注先仕入先開始日", "", asChangeNewShiiresakiBeginDate, "<% = P_CON_MIN_YEAR %>", "<% = P_CON_MAX_YEAR %>", 100, 100);
				break;
			case "imgDisconDate_Calender":	// 『取扱終了日』（カレンダー）
				csSetCalender("selDisconDate_Y", "selDisconDate_M", "selDisconDate_D"
							, "取扱終了日", "", asChangeDisconDate, "<% = P_CON_MIN_YEAR %>", "<% = P_CON_MAX_YEAR %>", 100, 100);
				break;
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").prop("disabled", false);
		
	})
	<%'カレンダーの設定 '%>
	$("#txtNewShiiresakiBeginDate_Y, #selNewShiiresakiBeginDate_M, #selNewShiiresakiBeginDate_D").change(asChangeNewShiiresakiBeginDate);
	$("#selDisconDate_Y, #selDisconDate_M, #selDisconDate_D").change(asChangeDisconDate);
	<%'曜日表示 '%>
	asChangeNewShiiresakiBeginDate();
	asChangeDisconDate();
	<%'閉じる前の確認要求(共通関数を上書き) '%>
	cfConfirmClosePopup = function() {
		var xFlgModify = false;
		if ($("#txtShokuzaiName_FoodInfo").val() !== cfConfirmClosePopup.myShokuzaiName) {
			xFlgModify = true;
		}
		if ($("#txtShokuzaiKanaName_FoodInfo").val() !== cfConfirmClosePopup.myShokuzaiKanaName) {
			xFlgModify = true;
		}
		if ($("#txtKikaku_FoodInfo").val() !== cfConfirmClosePopup.myKikaku) {
			xFlgModify = true;
		}
		if ($("#txtIrisu_FoodInfo").val() - 0 !== cfConfirmClosePopup.myIrisu) {
			xFlgModify = true;
		}
		if ($("#selDaiBunrui_FoodInfo").val() !== cfConfirmClosePopup.myDaiBunrui) {
			xFlgModify = true;
		}
		if ($("#selChuBunrui_FoodInfo").val() !== cfConfirmClosePopup.myChuBunrui) {
			xFlgModify = true;
		}
		if ($("#selShoBunrui_FoodInfo").val() !== cfConfirmClosePopup.myShoBunrui) {
			xFlgModify = true;
		}
		if ($("#txtOldShiiresakiCode_FoodInfo").val() !== cfConfirmClosePopup.myOldShiiresakiCode) {
			xFlgModify = true;
		}
		if ($("#txtNewShiiresakiCode_FoodInfo").val() !== cfConfirmClosePopup.myNewShiiresakiCode) {
			xFlgModify = true;
		}
		if ($("#selOldShiiresakiCode_FoodInfo").val() !== cfConfirmClosePopup.myOldShiiresakiCd_Aspit) {
			xFlgModify = true;
		}
		if ($("#selNewShiiresakiCode_FoodInfo").val() !== cfConfirmClosePopup.myNewShiiresakiCd_Aspit) {
			xFlgModify = true;
		}
		if ($("#txtNewShiiresakiBeginDate_Y").val() !== cfConfirmClosePopup.myNewShiiresakiBeginDate_Y) {
			xFlgModify = true;
		}
		if ($("#selNewShiiresakiBeginDate_M").val() !== cfConfirmClosePopup.myNewShiiresakiBeginDate_M) {
			xFlgModify = true;
		}
		if ($("#selNewShiiresakiBeginDate_D").val() !== cfConfirmClosePopup.myNewShiiresakiBeginDate_D) {
			xFlgModify = true;
		}
		if ($("#selChokuKuraKubun_FoodInfo").val() !== cfConfirmClosePopup.myChokuKuraKubun) {
			xFlgModify = true;
		}
		if ($("#txtKeyword_FoodInfo").val() !== cfConfirmClosePopup.myKeyword) {
			xFlgModify = true;
		}
		if ($("#txtBikou_FoodInfo").val() !== cfConfirmClosePopup.myBikou) {
			xFlgModify = true;
		}
		if ($("#selDisconDate_Y").val() !== cfConfirmClosePopup.myDisconDate_Y) {
			xFlgModify = true;
		}
		if ($("#selDisconDate_M").val() !== cfConfirmClosePopup.myDisconDate_M) {
			xFlgModify = true;
		}
		if ($("#selDisconDate_D").val() !== cfConfirmClosePopup.myDisconDate_D) {
			xFlgModify = true;
		}
		if (xFlgModify) {
			if (!confirm(MSG_COMF010)) {
				return false;
			}
		}
		cfConfirmClosePopup = function() {return true};
		return true;
	};
	cfConfirmClosePopup.myShokuzaiName = $("#txtShokuzaiName_FoodInfo").val();
	cfConfirmClosePopup.myShokuzaiKanaName = $("#txtShokuzaiKanaName_FoodInfo").val();
	cfConfirmClosePopup.myKikaku = $("#txtKikaku_FoodInfo").val();
	cfConfirmClosePopup.myIrisu = $("#txtIrisu_FoodInfo").val() - 0;
	cfConfirmClosePopup.myDaiBunrui = $("#selDaiBunrui_FoodInfo_InitValue").val();
	cfConfirmClosePopup.myChuBunrui = $("#selChuBunrui_FoodInfo_InitValue").val();
	cfConfirmClosePopup.myShoBunrui = $("#selShoBunrui_FoodInfo_InitValue").val();
	cfConfirmClosePopup.myOldShiiresakiCode = $("#txtOldShiiresakiCode_FoodInfo").val();
	cfConfirmClosePopup.myNewShiiresakiCode = $("#txtNewShiiresakiCode_FoodInfo").val();
	cfConfirmClosePopup.myOldShiiresakiCd_Aspit = $("#txtOldShiiresakiCode_FoodInfo_InitValue").val();
	cfConfirmClosePopup.myNewShiiresakiCd_Aspit = $("#txtNewShiiresakiCode_FoodInfo_InitValue").val();
	cfConfirmClosePopup.myNewShiiresakiBeginDate_Y = $("#txtNewShiiresakiBeginDate_Y").val();
	cfConfirmClosePopup.myNewShiiresakiBeginDate_M = $("#selNewShiiresakiBeginDate_M").val();
	cfConfirmClosePopup.myNewShiiresakiBeginDate_D = $("#selNewShiiresakiBeginDate_D").val();
	cfConfirmClosePopup.myChokuKuraKubun = $("#selChokuKuraKubun_FoodInfo").val();
	cfConfirmClosePopup.myKeyword = $("#txtKeyword_FoodInfo").val();
	cfConfirmClosePopup.myBikou = $("#txtBikou_FoodInfo").val();
	cfConfirmClosePopup.myDisconDate_Y = $("#selDisconDate_Y").val();
	cfConfirmClosePopup.myDisconDate_M = $("#selDisconDate_M").val();
	cfConfirmClosePopup.myDisconDate_D = $("#selDisconDate_D").val();
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲'%>


<%'
'************************************************************************
'*	JS関数名    : afValidateInput_FoodInfoLayer
'*	機能概要    : 食材情報設定レイヤの入力チェック
'*	引数        : 無し
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 19.2.12  No.19_003 店舗価格マスタ一覧表示の不具合対応(s-912) by 末永
'************************************************************************
%>
function afValidateInput_FoodInfoLayer() {
	var $xText;
	var $xSelect;
	<%'食材名・禁則チェック・必須チェック・全角文字数チェック(50) '%>
	$xText = $("#txtShokuzaiName_FoodInfo");
	if (!cfValidateIsBlank_jQueryObj($xText, "食材名")) {
		return false;
	}
	if (!cfValidateZenkakuLength_jQueryObj($xText, 50)) {
		return false;
	}
	<%'食材ｶﾅ名・禁則チェック・必須チェック・半角文字数チェック(50) '%>
	$xText = $("#txtShokuzaiKanaName_FoodInfo");
	if (!cfValidateIsBlank_jQueryObj($xText, "食材ｶﾅ名")) {
		return false;
	}
	if (!cfValidateHankakuLength_jQueryObj($xText, 50)) {
		return false;
	}
	<%'規格・禁則チェック・全角文字数チェック(20) '%>
	$xText = $("#txtKikaku_FoodInfo");
	cfValidateSQL_jQueryObj($xText);
	if (!cfValidateZenkakuLength_jQueryObj($xText, 20)) {
		return false;
	}
	<%'入数・必須チェック・数値チェック(4,3) '%>
	$xText = $("#txtIrisu_FoodInfo");
	if (!cfValidateIsBlank_jQueryObj($xText, "入数")) {
		return false;
	}
	if (!cfValidateIsNumeric2_jQueryObj($xText, 4, 3)) {
		return false;
	}
	if (!cfValidateMinus_jQueryObj($xText)) {
		return false;
	}
	<%'大分類・必須チェック '%>
	if ($("#selDaiBunrui_FoodInfo").val() == 0) {
		alert("大分類を選択してください");
		$("#selDaiBunrui_FoodInfo").focus();
		return false;
	}
	<%'中分類・必須チェック '%>
	if ($("#selChuBunrui_FoodInfo").val() == 0) {
		alert("中分類を選択してください");
		$("#selChuBunrui_FoodInfo").focus();
		return false;
	}
	<%'小分類・必須チェック '%>
	if ($("#selShoBunrui_FoodInfo").val() == 0) {
		alert("小分類を選択してください");
		$("#selShoBunrui_FoodInfo").focus();
		return false;
	}
	<%'旧発注先仕入先・必須チェック '%>
	$xText = $("#txtOldShiiresakiCode_FoodInfo");
	$xSelect = $("#selOldShiiresakiCode_FoodInfo");
	if (!cfValidateIsBlank_jQueryObj($xText, "旧発注先仕入先")) {
		return false;
	}
	if ($xText.val() == "" || $xSelect.val() == "" || $xSelect.val() == null) {
		alert("旧発注先仕入先を選択してください");
		$xSelect.focus();
		return false;
	}
	<%'新発注先仕入先・相関必須チェック '%>
	$xText = $("#txtNewShiiresakiCode_FoodInfo");
	$xSelect = $("#selNewShiiresakiCode_FoodInfo");
	cfValidateSQL_jQueryObj($xText);
	if ($xText.val() == "" || $xSelect.val() == "" || $xSelect.val() == null) {
		if ($("#txtNewShiiresakiBeginDate_Y").val() != "" || $("#selNewShiiresakiBeginDate_M").val() != "99" || $("#selNewShiiresakiBeginDate_D").val() != "99") {
			alert("新発注先仕入先を選択してください");
			$xText.focus();
			return false;
		}
	} else {
		<%'新発注先仕入先開始日・年必須チェック・日付妥当性チェック・最小年＆最大年チェック '%>
		$xText = $("#txtNewShiiresakiBeginDate_Y");
		if (!cfValidateIsBlank_jQueryObj($xText, "新発注先仕入先開始日")) {
			return false;
		}
		if (!cfValidateIsDate_ById("txtNewShiiresakiBeginDate_Y", "selNewShiiresakiBeginDate_M", "selNewShiiresakiBeginDate_D")) {
			return false;
		}
		if (!cfValidateYearRange_jQueryObj($xText)) {
			return false;
		}
	}
	<%'検索用キーワード・禁則チェック・全角文字数チェック(100) '%>
	$xText = $("#txtKeyword_FoodInfo");
	cfValidateSQL_jQueryObj($xText);
	if (!cfValidateZenkakuLength_jQueryObj($xText, 100)) {
		return false;
	}
	<%'発注入力時備考・禁則チェック・全角文字数チェック(100) '%>
	$xText = $("#txtBikou_FoodInfo");
	cfValidateSQL_jQueryObj($xText);
	if (!cfValidateZenkakuLength_jQueryObj($xText, 100)) {
		return false;
	}
	<%'取扱終了日・日付妥当性チェック '%>
	if ($("#selDisconDate_Y").val() != "9999" || $("#selDisconDate_M").val() != "99" || $("#selDisconDate_D").val() != "99") {
		if (!cfValidateIsDate_ById("selDisconDate_Y", "selDisconDate_M", "selDisconDate_D")) {
			return false;
		}
	}
	return true;
}

<%'
'************************************************************************
'*	JS関数名    : asSave_FoodInfoLayer
'*	機能概要    : 一時保存ボタン押下時処理（食材情報設定レイヤ）
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function asSave_FoodInfoLayer() {
	$("#idFoodInfoLayerMessage").html("");
	$("#idFoodInfoLayerMessage").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	var xstrNewShiiresakiBeginDate = $("#txtNewShiiresakiBeginDate_Y").val() + "/" + $("#selNewShiiresakiBeginDate_M").val() + "/" + $("#selNewShiiresakiBeginDate_D").val();
	var xstrDisconDate = $("#selDisconDate_Y").val() + "/" + $("#selDisconDate_M").val() + "/" + $("#selDisconDate_D").val();
	if (xstrNewShiiresakiBeginDate == "/99/99") {
		xstrNewShiiresakiBeginDate = "9999/99/99"
	}
	var xDataMap = {
		  strLogName				: "<% = apstrLogName %>"
		 ,intSearchMode				: <% = P_CON_SEARCH_MODE_NEW %>
		 ,strWorkCreateDate			: "<% = apstrWorkCreateDate %>"
		 ,strShokuzaiCode			: "<% = apstrShokuzaiCode %>"
		 ,strShokuzaiName			: afAjaxSearch_EscapeSJIS($("#txtShokuzaiName_FoodInfo").val())
		 ,strShokuzaiKanaName		: afAjaxSearch_EscapeSJIS($("#txtShokuzaiKanaName_FoodInfo").val())
		 ,strKikaku					: afAjaxSearch_EscapeSJIS($("#txtKikaku_FoodInfo").val())
		 ,strIrisu					: $("#txtIrisu_FoodInfo").val()
		 ,strDaiBunruiCode			: $("#selDaiBunrui_FoodInfo").val()
		 ,strDaiBunruiName			: afAjaxSearch_EscapeSJIS($("#selDaiBunrui_FoodInfo option:selected").text())
		 ,strChuBunruiCode			: $("#selChuBunrui_FoodInfo").val()
		 ,strChuBunruiName			: afAjaxSearch_EscapeSJIS($("#selChuBunrui_FoodInfo option:selected").text())
		 ,strShoBunruiCode			: $("#selShoBunrui_FoodInfo").val()
		 ,strShoBunruiName			: afAjaxSearch_EscapeSJIS($("#selShoBunrui_FoodInfo option:selected").text())
		 ,strOldShiiresakiCd_Aspit	: $("#selOldShiiresakiCode_FoodInfo").val()
		 ,strNewShiiresakiCd_Aspit	: $("#selNewShiiresakiCode_FoodInfo").val()
		 ,strOldShiiresakiCode		: $("#txtOldShiiresakiCode_FoodInfo").val()
		 ,strNewShiiresakiCode		: $("#txtNewShiiresakiCode_FoodInfo").val()
		 ,strNewShiiresakiBeginDate	: xstrNewShiiresakiBeginDate
		 ,strChokuKuraKubun			: $("#selChokuKuraKubun_FoodInfo").val()
		 ,strKeyword				: afAjaxSearch_EscapeSJIS($("#txtKeyword_FoodInfo").val())
		 ,strBikou					: afAjaxSearch_EscapeSJIS($("#txtBikou_FoodInfo").val())
		 ,strDisconDate				: xstrDisconDate
	}
	asDebugShowMap(xDataMap, "asSave_FoodInfoLayer")
	$("#idFoodInfoLayerMessage").load
		(  "../tmf720/foodInfo_layer_ajax_update.asp"
		  , xDataMap
		  , function(text, status) {asSave_FoodInfoLayer_CallBack(text, status);}
		);
}
function asSave_FoodInfoLayer_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		var xResult = $("#hidFoodInfoLayerUpdate_Result").val();
		if (xResult == "0") {
			<%'正常→レイヤを閉じて明細リロード '%>
			cfConfirmClosePopup = function() {return true};
			cfClosePopup();
			asReDisplay_Meisai("updateWorkTable");
			return;
		} else {
			switch (xResult - 0) {
			case 1:
				$("#txtOldShiiresakiCode_FoodInfo").focus();
				break;
			case 2:
				$("#txtNewShiiresakiCode_FoodInfo").focus();
				break;
			}
			$("#idFoodInfoLayerMessage").show();
		}
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%End If%>
	}
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}

<%'
'************************************************************************
'*	JS関数名    : asUpdate_FoodInfoLayer
'*	機能概要    : 更新ボタン押下時処理（食材情報設定レイヤ）
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 19.2.12  No.19_003 店舗価格マスタ一覧表示の不具合対応(s-912) by 末永
'************************************************************************
%>
function asUpdate_FoodInfoLayer() {
	$("#idFoodInfoLayerMessage").html("");
	$("#idFoodInfoLayerMessage").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	var xstrNewShiiresakiBeginDate = $("#txtNewShiiresakiBeginDate_Y").val() + "/" + $("#selNewShiiresakiBeginDate_M").val() + "/" + $("#selNewShiiresakiBeginDate_D").val();
	var xstrDisconDate = $("#selDisconDate_Y").val() + "/" + $("#selDisconDate_M").val() + "/" + $("#selDisconDate_D").val();
	if (xstrNewShiiresakiBeginDate == "/99/99") {
		xstrNewShiiresakiBeginDate = "9999/99/99"
	}
	var xDataMap = {
		  strLogName				: "<% = apstrLogName %>"
		 ,intSearchMode				: <% = P_CON_SEARCH_MODE_UPDATE %>
		 ,strWorkCreateDate			: "<% = apstrWorkCreateDate %>"
		 ,strShokuzaiCode			: "<% = apstrShokuzaiCode %>"
		 ,strShokuzaiName			: afAjaxSearch_EscapeSJIS($("#txtShokuzaiName_FoodInfo").val())
		 ,strShokuzaiKanaName		: afAjaxSearch_EscapeSJIS($("#txtShokuzaiKanaName_FoodInfo").val())
		 ,strKikaku					: afAjaxSearch_EscapeSJIS($("#txtKikaku_FoodInfo").val())
		 ,strIrisu					: $("#txtIrisu_FoodInfo").val()
		 ,strDaiBunruiCode			: $("#selDaiBunrui_FoodInfo").val()
		 ,strDaiBunruiName			: afAjaxSearch_EscapeSJIS($("#selDaiBunrui_FoodInfo option:selected").text())
		 ,strChuBunruiCode			: $("#selChuBunrui_FoodInfo").val()
		 ,strChuBunruiName			: afAjaxSearch_EscapeSJIS($("#selChuBunrui_FoodInfo option:selected").text())
		 ,strShoBunruiCode			: $("#selShoBunrui_FoodInfo").val()
		 ,strShoBunruiName			: afAjaxSearch_EscapeSJIS($("#selShoBunrui_FoodInfo option:selected").text())
		 ,strOldShiiresakiCd_Aspit	: $("#selOldShiiresakiCode_FoodInfo").val()
		 ,strNewShiiresakiCd_Aspit	: $("#selNewShiiresakiCode_FoodInfo").val()
		 ,strOldShiiresakiCode		: $("#txtOldShiiresakiCode_FoodInfo").val()
		 ,strNewShiiresakiCode		: $("#txtNewShiiresakiCode_FoodInfo").val()
		 ,strNewShiiresakiBeginDate	: xstrNewShiiresakiBeginDate
		 ,strChokuKuraKubun			: $("#selChokuKuraKubun_FoodInfo").val()
		 ,strKeyword				: afAjaxSearch_EscapeSJIS($("#txtKeyword_FoodInfo").val())
		 ,strBikou					: afAjaxSearch_EscapeSJIS($("#txtBikou_FoodInfo").val())
		 ,strDisconDate				: xstrDisconDate
	}
    //新旧仕入先リストの不正値最終チェックを実施
	if (xDataMap["strOldShiiresakiCd_Aspit"] == null) {
	    alert("旧発注先仕入先を選択してください");
	    $("#selOldShiiresakiCode_FoodInfo").focus();
	    afAjaxWaitHide();
	    return false;
	}    
	if (xDataMap["strNewShiiresakiCd_Aspit"] == null) {
	    if ($("#txtNewShiiresakiBeginDate_Y").val() != "" || $("#selNewShiiresakiBeginDate_M").val() != "99" || $("#selNewShiiresakiBeginDate_D").val() != "99") {
	        alert("新発注先仕入先を選択してください");
	        $("#selNewShiiresakiCode_FoodInfo").focus();
	        afAjaxWaitHide();
	        return false;
	    }
	}    
	asDebugShowMap(xDataMap, "asSave_FoodInfoLayer")
	$("#idFoodInfoLayerMessage").load
		(  "../tmf720/foodInfo_layer_ajax_update.asp"
		  , xDataMap
		  , function(text, status) {asUpdate_FoodInfoLayer_CallBack(text, status);}
		);
}
function asUpdate_FoodInfoLayer_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		$(window).scrollTop(0);
		var xResult = $("#hidFoodInfoLayerUpdate_Result").val();
		if (xResult == "0") {
			//<%'正常→明細リロード '%> 要望により再検索処理を封印
			//asReDisplay_Meisai({"id":"updateWorkTable"});
			<%'閉じる前の確認要求用の値を更新 '%>
			cfConfirmClosePopup.myShokuzaiName = $("#txtShokuzaiName_FoodInfo").val();
			cfConfirmClosePopup.myShokuzaiKanaName = $("#txtShokuzaiKanaName_FoodInfo").val();
			cfConfirmClosePopup.myKikaku = $("#txtKikaku_FoodInfo").val();
			cfConfirmClosePopup.myIrisu = $("#txtIrisu_FoodInfo").val() - 0;
			cfConfirmClosePopup.myDaiBunrui = $("#selDaiBunrui_FoodInfo").val();
			cfConfirmClosePopup.myChuBunrui = $("#selChuBunrui_FoodInfo").val();
			cfConfirmClosePopup.myShoBunrui = $("#selShoBunrui_FoodInfo").val();
			cfConfirmClosePopup.myOldShiiresakiCode = $("#txtOldShiiresakiCode_FoodInfo").val();
			cfConfirmClosePopup.myNewShiiresakiCode = $("#txtNewShiiresakiCode_FoodInfo").val();
			cfConfirmClosePopup.myOldShiiresakiCd_Aspit = $("#selOldShiiresakiCode_FoodInfo").val();
			cfConfirmClosePopup.myNewShiiresakiCd_Aspit = $("#selNewShiiresakiCode_FoodInfo").val();
			cfConfirmClosePopup.myNewShiiresakiBeginDate_Y = $("#txtNewShiiresakiBeginDate_Y").val();
			cfConfirmClosePopup.myNewShiiresakiBeginDate_M = $("#selNewShiiresakiBeginDate_M").val();
			cfConfirmClosePopup.myNewShiiresakiBeginDate_D = $("#selNewShiiresakiBeginDate_D").val();
			cfConfirmClosePopup.myChokuKuraKubun = $("#selChokuKuraKubun_FoodInfo").val();
			cfConfirmClosePopup.myKeyword = $("#txtKeyword_FoodInfo").val();
			cfConfirmClosePopup.myBikou = $("#txtBikou_FoodInfo").val();
			cfConfirmClosePopup.myDisconDate_Y = $("#selDisconDate_Y").val();
			cfConfirmClosePopup.myDisconDate_M = $("#selDisconDate_M").val();
			cfConfirmClosePopup.myDisconDate_D = $("#selDisconDate_D").val();
		} else {
			switch (xResult - 0) {
			case 1:
				$("#txtOldShiiresakiCode_FoodInfo").focus();
				break;
			case 2:
				$("#txtNewShiiresakiCode_FoodInfo").focus();
				break;
			}
		}
		$("#idFoodInfoLayerMessage").show();
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%End If%>
	}
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}
<%'
'************************************************************************
'*	JS関数名    : asChangeNewShiiresakiBeginDate
'*	機能概要    : 新発注先仕入先開始日変更時の曜日取得処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function asChangeNewShiiresakiBeginDate() {
	cfSetWeekdayName_ById("txtNewShiiresakiBeginDate_Y","selNewShiiresakiBeginDate_M","selNewShiiresakiBeginDate_D","idNewShiiresakiBeginDate_Weekday");
}
<%'
'************************************************************************
'*	JS関数名    : asChangeDisconDate
'*	機能概要    : 取扱終了日変更時の曜日取得処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function asChangeDisconDate() {
	cfSetWeekdayName_ById("selDisconDate_Y","selDisconDate_M","selDisconDate_D","idDisconDate_Weekday");
}

// -->
</script>
<%
End Sub
%>
