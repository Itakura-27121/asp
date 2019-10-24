<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 17.1.10  No.16_073 国分直送システム利用部署追加対応 by 江崎
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
	'業者大分類セレクトボックスを利用
	Call csIncludeGyoshaDaiBunruiSelectHeader_TN("selDaiBunrui", apblnConst_DebugMode)
	'業者中分類セレクトボックスを利用
	Call csIncludeGyoshaChuBunruiSelectHeader_TN("selChuBunrui", apblnConst_DebugMode)
	'業者小分類セレクトボックスを利用
	Call csIncludeGyoshaShoBunruiSelectHeader_TN("selShoBunrui", apblnConst_DebugMode)
	'発注先仕入先テキスト検索を利用
	Call csIncludeHacchuSakiShiiresakiTextHeader_TN("txtShiiresakiCode_Input", apblnConst_DebugMode)
	'発注先仕入先(新)テキスト検索を利用
	Call csIncludeHacchuSakiShiiresakiTextHeader_TN("txtShiiresakiCode_Input_New", apblnConst_DebugMode)
	'発注先仕入先検索レイヤーを利用
	Call csIncludeHacchuSakiShiiresakiSearchHeader_TN(True, apblnConst_DebugMode)
%>

<script type="text/javascript">
<!--

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼'%>

$(function(){
	
	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------
	$(document).on("click", "img.img_button", function() {
		
		<%'全画像ボタンをdisabled化 '%>
		$(".img_button").prop("disabled", true);
		
		// name属性からどの画像ボタンが押下されたかを判断
		var xName = $(this).attr("name");
		switch (xName) {
			case "imgCmdSearch":	// 『検索実行』（コマンド）
				$(window).scrollTop(0);
				// クッキー値保存
				csSetCookie("selDisplayCount", $("#selDisplayCount").val());
				csSetCookie("rdoSortOrder", $("#frmKensaku input[name=rdoSortOrder]:checked").val());
				
				// 入力検索条件をチェック
				if (!afValidateInput()) {
					break;
				}
				if ($("#hidRequireConfirm").val() == "True") {
					if (!confirm(MSG_COMF010)) {
						break;
					}
				}
				// 検索実行
				asMeisaiSearch();
				break;
			case "imgCmdInsert":	// 『新規登録』（コマンド）
				$(window).scrollTop(0);
				
				// 検索実行
				asShowNewLayer();
				break;
			case "imgCmdUpdate":	// 『更新』（コマンド）
				$(window).scrollTop(0);
				
				// 更新実行
				asMeisaiUpdate();
				break;
			case "imgKijunDate_Calender":	// 『基準日』（カレンダー）
				csSetCalender("selKijunDate_Y", "selKijunDate_M", "selKijunDate_D", "基準日", "", asChangeKijunDate, "<% = P_CON_MIN_YEAR %>", "<% = P_CON_MAX_YEAR %>", 100, 100);
				break;
			case "imgReset":	// 『入力リセット』
				if (confirm(MSG_COMF016)) {
					asInitialize(true);
				}
				break;
			case "imgSearch_NewLayer":	// 『検索』（新規登録レイヤ）
				// 入力検索条件をチェック
				if (!afValidateInput_NewLayer()) {
					break;
				}
				if ($("#hidRequireConfirm").val() == "True") {
					if (!confirm(MSG_COMF010)) {
						break;
					}
				}
				asMeisaiSearch_NewLayer();
				break;
			case "imgClear_NewLayer":	// 『クリア』（新規登録レイヤ）
				asClear_NewLayer();
				break;
		}
		
		<%'全画像ボタンのDisabled解除 '%>
		$(".img_button").prop("disabled", false);
		
	});
	
	<%'食材コード・指定方法 '%>
	$("input[name=rdoShokuzaiCodeShiteiMethod]").click(asChangeShokuzaiCodeShiteiMethod);
	<%'仕入先コード・指定方法 '%>
	$("input[name=rdoShiiresakiCodeShiteiMethod]").click(asChangeShiiresakiCodeShiteiMethod);
	<%'カレンダーの設定 '%>
	$("#selKijunDate_Y, #selKijunDate_M, #selKijunDate_D").change(asChangeKijunDate);
	<%'表示初期化処理 '%>
	asInitialize(false);
    
	
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲'%>


<%'
'************************************************************************
'*	JS関数名    : asInitialize
'*	機能概要    : 表示初期化処理
'*	引数        : vResetFlg : リセットフラグ
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function asInitialize(vResetFlg) {
	frmKensaku.reset();
	$("#selDisplayCount").val(asGetCookieWithDefault("selDisplayCount", <% = apintDisplayCount %>));
	$("#frmKensaku input[name=rdoSortOrder]").val([asGetCookieWithDefault("rdoSortOrder", <% = apintSortOrder %>)]);
	asChangeShokuzaiCodeShiteiMethod();
	asChangeShiiresakiCodeShiteiMethod();
	asChangeKijunDate();
	asSetKensakuDisplay(1);
	if (!vResetFlg) {
		// コマンドボタンの表示制御
		$("img[name=imgCmdSearch]").show();
		$("img[name=imgCmdInsert]").show();
		
		// コマンド部の横幅調整
		csSetCommandWidth();
	}
}
function asGetCookieWithDefault(vKey, vDefault) {
	var xValue = csGetCookie(vKey);
	return ((xValue == "" || xValue == "undefined") ? vDefault : xValue);
}
<%'
'************************************************************************
'*	JS関数名    : afValidateInput
'*	機能概要    : 検索条件入力部の入力チェック
'*	引数        : 無し
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function afValidateInput(){
	var xMethod;
	var $xCodeFrom;
	var $xCodeTo;
	var $xText;
	var $xTemp;
	var xArray;
	<%'食材コード：禁則チェック・食材コードチェック・半角文字数チェック(13)・大小比較チェック '%>
	xMethod = $("#frmKensaku input[name=rdoShokuzaiCodeShiteiMethod]:checked").val();
	switch(xMethod) {
	case "<% = P_CON_SHITEI_METHOD_RANGE %>":
	case "<% = P_CON_SHITEI_METHOD_VALUE %>":
	case "<% = P_CON_SHITEI_METHOD_PREFIX_SEARCH %>":
		$xCodeFrom = $("#txtShokuzaiCodeFrom");
		$xCodeTo = $("#txtShokuzaiCodeTo");
		cfValidateSQL_jQueryObj($xCodeFrom);
		if (!cfValidateHankakuLength_jQueryObj($xCodeFrom, 13)) {
			return false;
		}
		if (!cfValidateIsSyokuzaiCd_jQueryObj($xCodeFrom, "食材コード", true)) {
			return false;
		}
		if (xMethod == "<% = P_CON_SHITEI_METHOD_RANGE %>") {
			cfValidateSQL_jQueryObj($xCodeTo);
			if (!cfValidateHankakuLength_jQueryObj($xCodeTo, 13)) {
				return false;
			}
			if (!cfValidateIsSyokuzaiCd_jQueryObj($xCodeTo, "食材コード", true)) {
				return false;
			}
			if ($xCodeFrom.val() != "" && $xCodeTo.val() != "") {
				if ($xCodeFrom.val() > $xCodeTo.val()) {
					alert("食材コードの範囲指定が誤っています");
					$xCodeFrom.focus();
					return false;
				}
			}
		} else {
			$xCodeTo.val("");
		}
		break;
	case "<% = P_CON_SHITEI_METHOD_MULTIPLE %>":
		$xText = $("#txtShokuzaiCode")
		$xTemp = $("#txtShokuzaiCodeTemp")
		cfValidateSQL_jQueryObj($xText);
		cfConvertToHankaku_jQueryObj($xText);
		xArray = $xText.val().replace(/\r\n/g, ",").replace(/\r/g, ",").replace(/\n/g, ",").split(",");
		for (var xIdx in xArray) {
			if (xArray[xIdx] != "") {
				$xTemp.val(jQuery.trim(xArray[xIdx]));
				if (!cfValidateIsSyokuzaiCd_jQueryObj($xTemp, "食材コード", true)) {
					$xText.focus();
					return false;
				}
				if (!cfValidateHankakuLength_jQueryObj($xTemp, 13)) {
					$xText.focus();
					return false;
				}
			} else {
				xArray.splice(xIdx, 1);
			}
		}
		if (xArray.length > <% = P_CON_MAX_CODE_MULTIPLE %>) {
			alert("<% = P_CON_MAX_CODE_MULTIPLE %>件まで指定可能です");
			$xText.focus();
			return false;
		}
		break;
	}
	<%'食材名：禁則チェック・全角文字数チェック(50) '%>
	$xText = $("#txtShokuzaiName")
	cfValidateSQL_jQueryObj($xText);
	if (!cfValidateZenkakuLength_jQueryObj($xText, 50)) {
		return false;
	}
	<%'規格：禁則チェック・全角文字数チェック(20) '%>
	$xText = $("#txtKikaku")
	cfValidateSQL_jQueryObj($xText);
	if (!cfValidateZenkakuLength_jQueryObj($xText, 20)) {
		return false;
	}
	<%'仕入先コード：禁則チェック・食材コードチェック・半角文字数チェック(20)・大小比較チェック '%>
	xMethod = $("#frmKensaku input[name=rdoShiiresakiCodeShiteiMethod]:checked").val();
	switch(xMethod) {
	case "<% = P_CON_SHITEI_METHOD_RANGE %>":
	case "<% = P_CON_SHITEI_METHOD_VALUE %>":
	case "<% = P_CON_SHITEI_METHOD_PREFIX_SEARCH %>":
		$xCodeFrom = $("#txtShiiresakiCodeFrom")
		$xCodeTo = $("#txtShiiresakiCodeTo")
		cfValidateSQL_jQueryObj($xCodeFrom);
		if (!cfValidateIsSyokuzaiCd_jQueryObj($xCodeFrom, "仕入先コード", true)) {
			return false;
		}
		if (!cfValidateHankakuLength_jQueryObj($xCodeFrom, 20)) {
			return false;
		}
		if (xMethod == "<% = P_CON_SHITEI_METHOD_RANGE %>") {
			cfValidateSQL_jQueryObj($xCodeTo);
			if (!cfValidateIsSyokuzaiCd_jQueryObj($xCodeTo, "仕入先コード", true)) {
				return false;
			}
			if (!cfValidateHankakuLength_jQueryObj($xCodeTo, 20)) {
				return false;
			}
			if ($xCodeFrom.val() != "" && $xCodeTo.val() != "") {
				if ($xCodeFrom.val() > $xCodeTo.val()) {
					alert("仕入先コードの範囲指定が誤っています");
					$xCodeFrom.focus();
					return false;
				}
			}
		} else {
			$xCodeTo.val("");
		}
		break;
	case "<% = P_CON_SHITEI_METHOD_MULTIPLE %>":
		$xText = $("#txtShiiresakiCode")
		$xTemp = $("#txtShiiresakiCodeTemp")
		cfValidateSQL_jQueryObj($xText);
		cfConvertToHankaku_jQueryObj($xText);
		xArray = $xText.val().replace(/\r\n/g, ",").replace(/\r/g, ",").replace(/\n/g, ",").split(",");
		for (var xIdx in xArray) {
			if (xArray[xIdx] != "") {
				$xTemp.val(jQuery.trim(xArray[xIdx]));
				if (!cfValidateIsSyokuzaiCd_jQueryObj($xTemp, "仕入先コード", true)) {
					$xText.focus();
					return false;
				}
				if (!cfValidateHankakuLength_jQueryObj($xTemp, 20)) {
					$xText.focus();
					return false;
				}
			} else {
				xArray.splice(xIdx, 1);
			}
		}
		if (xArray.length > <% = P_CON_MAX_CODE_MULTIPLE %>) {
			alert("<% = P_CON_MAX_CODE_MULTIPLE %>件まで指定可能です");
			$xText.focus();
			return false;
		}
		break;
	}
	<%'仕入先名：禁則チェック・全角文字数チェック(50) '%>
	$xText = $("#txtShiiresakiName")
	cfValidateSQL_jQueryObj($xText);
	if (!cfValidateZenkakuLength_jQueryObj($xText, 50)) {
		return false;
	}
	<%'基準日：日付妥当性チェック '%>
	if (!cfValidateIsDate_ById("selKijunDate_Y", "selKijunDate_M", "selKijunDate_D")) {
		return false;
	}
	return true;
}
<%'
'************************************************************************
'*  JS関数名    : asChangeShokuzaiCodeShiteiMethod
'*  機能概要    : 食材コード・指定方法の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function asChangeShokuzaiCodeShiteiMethod() {
	var xShokuzaiCodeShiteiMethod = $("input[name=rdoShokuzaiCodeShiteiMethod]:checked").val();
	switch (xShokuzaiCodeShiteiMethod) {
	case "<%=P_CON_SHITEI_METHOD_VALUE%>":
	case "<%=P_CON_SHITEI_METHOD_PREFIX_SEARCH%>":
		//値指定 or 前方一致
		$("#txtShokuzaiCodeFrom").prop("disabled", false).removeClass("txtDisabled");
		$("#txtShokuzaiCodeTo").prop("disabled", true).addClass("txtDisabled");
		$("#txtShokuzaiCode").prop("disabled", true).addClass("txtDisabled");
		$("#idShokuzaiCodeTextArea").hide();
		$("#idShokuzaiCodeText").show();
		break;
	case "<%=P_CON_SHITEI_METHOD_MULTIPLE%>":
		//複数指定
		$("#txtShokuzaiCodeFrom").prop("disabled", true).addClass("txtDisabled");
		$("#txtShokuzaiCodeTo").prop("disabled", true).addClass("txtDisabled");
		$("#txtShokuzaiCode").prop("disabled", false).removeClass("txtDisabled");
		$("#idShokuzaiCodeText").hide();
		$("#idShokuzaiCodeTextArea").show();
		break;
	case "<%=P_CON_SHITEI_METHOD_RANGE%>":
		//範囲指定
		$("#txtShokuzaiCodeFrom").prop("disabled", false).removeClass("txtDisabled");
		$("#txtShokuzaiCodeTo").prop("disabled", false).removeClass("txtDisabled");
		$("#txtShokuzaiCode").prop("disabled", true).addClass("txtDisabled");
		$("#idShokuzaiCodeTextArea").hide();
		$("#idShokuzaiCodeText").show();
		break;
	}
}
<%'
'************************************************************************
'*  JS関数名    : asChangeShiiresakiCodeShiteiMethod
'*  機能概要    : 仕入先コード・指定方法の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function asChangeShiiresakiCodeShiteiMethod() {
	var xShiiresakiCodeShiteiMethod = $("input[name=rdoShiiresakiCodeShiteiMethod]:checked").val();
	switch (xShiiresakiCodeShiteiMethod) {
	case "<%=P_CON_SHITEI_METHOD_VALUE%>":
	case "<%=P_CON_SHITEI_METHOD_PREFIX_SEARCH%>":
		//値指定 or 前方一致
		$("#txtShiiresakiCodeFrom").prop("disabled", false).removeClass("txtDisabled");
		$("#txtShiiresakiCodeTo").prop("disabled", true).addClass("txtDisabled");
		$("#txtShiiresakiCode").prop("disabled", true).addClass("txtDisabled");
		$("#idShiiresakiCodeTextArea").hide();
		$("#idShiiresakiCodeText").show();
		break;
	case "<%=P_CON_SHITEI_METHOD_MULTIPLE%>":
		//複数指定
		$("#txtShiiresakiCodeFrom").prop("disabled", true).addClass("txtDisabled");
		$("#txtShiiresakiCodeTo").prop("disabled", true).addClass("txtDisabled");
		$("#txtShiiresakiCode").prop("disabled", false).removeClass("txtDisabled");
		$("#idShiiresakiCodeText").hide();
		$("#idShiiresakiCodeTextArea").show();
		break;
	case "<%=P_CON_SHITEI_METHOD_RANGE%>":
		//範囲指定
		$("#txtShiiresakiCodeFrom").prop("disabled", false).removeClass("txtDisabled");
		$("#txtShiiresakiCodeTo").prop("disabled", false).removeClass("txtDisabled");
		$("#txtShiiresakiCode").prop("disabled", true).addClass("txtDisabled");
		$("#idShiiresakiCodeTextArea").hide();
		$("#idShiiresakiCodeText").show();
		break;
	}
}
<%'
'************************************************************************
'*	JS関数名    : asChangeKijunDate
'*	機能概要    : 基準日変更時の曜日取得処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function asChangeKijunDate() {
	cfSetWeekdayName_ById("selKijunDate_Y","selKijunDate_M","selKijunDate_D","idKijunDate_Weekday");
}

<%'
'************************************************************************
'*	JS関数名    : asMeisaiSearch
'*	機能概要    : 検索実行(ajax)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function asMeisaiSearch() {
	// 明細Divをクリア
	$("img[name=imgCmdUpdate]").hide();
	$("#divMeisai").html("");
	$("#divMeisai").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	var xDataMap = {
		  strLogName		: "<% = apstrLogName %>"
		 ,hidSearchMode		: <% = P_CON_SEARCH_MODE_UPDATE %>
		 ,intChokuKuraKubun	: $("#divKensaku input[name=rdoChokuKuraKubun]:checked").val()
		 ,intDisplayCount	: $("#selDisplayCount").val()
		 ,intSortOrder		: $("#divKensaku input[name=rdoSortOrder]:checked").val()
		 ,strShokuzaiCodeFrom		: $("#txtShokuzaiCodeFrom").val()
		 ,strShokuzaiCodeTo			: $("#txtShokuzaiCodeTo").val()
		 ,strShokuzaiCode			: $("#txtShokuzaiCode").val()
		 ,intShokuzaiCodeMethod		: $("#divKensaku input[name=rdoShokuzaiCodeShiteiMethod]:checked").val()
		 ,strShokuzaiName			: afAjaxSearch_EscapeSJIS($("#txtShokuzaiName").val())
		 ,strKikaku					: afAjaxSearch_EscapeSJIS($("#txtKikaku").val())
		 ,intDaiBunrui				: $("#selDaiBunrui").val()
		 ,intChuBunrui				: $("#selChuBunrui").val()
		 ,intShoBunrui				: $("#selShoBunrui").val()
		 ,strShiiresakiCodeFrom		: $("#txtShiiresakiCodeFrom").val()
		 ,strShiiresakiCodeTo		: $("#txtShiiresakiCodeTo").val()
		 ,strShiiresakiCode			: $("#txtShiiresakiCode").val()
		 ,intShiiresakiCodeMethod	: $("#divKensaku input[name=rdoShiiresakiCodeShiteiMethod]:checked").val()
		 ,strShiiresakiName			: afAjaxSearch_EscapeSJIS($("#txtShiiresakiName").val())
		 ,intIncludeDiscon			: ($("#chkIncludeDiscon").prop("checked") ? 1 : 0)
		 ,strKijunDate				: $("#selKijunDate_Y").val() + "/" + $("#selKijunDate_M").val() + "/" + $("#selKijunDate_D").val()
	}
	asDebugShowMap(xDataMap, "asMeisaiSearch")
	$("#divMeisai").load
		(  "../tmf720/meisai_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiSearch_CallBack(text, status);}
		);
}
function asMeisaiSearch_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		// 明細Divを表示
		$("#divMeisai").show();
		// 更新ボタンの表示制御
		$("img[name=imgCmdUpdate]").toggle($("#hidShowCmdUpdate").val() === "True");
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%Else%>
		if (window.console) {
			window.console.log(text);
		}
		<%End If%>
	}
	// 検索条件入力部非表示化
	asSetKensakuDisplay(0);
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}

<%'
'************************************************************************
'*	JS関数名    : asChangeHacchusakiShiiresaki
'*	機能概要    : 発注仕入先変更時処理
'*	引数        : vObj_1:発注仕入先セレクトボックス(this)
'*              : vObj_2:発注仕入先セレクトボックス(自分以外)
'*	備考        : 無し
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 17.1.10  No.16_073 国分直送システム利用部署追加対応 by 江崎
'************************************************************************
%>
function asChangeHacchusakiShiiresaki(vObj_1, vObj_2) {
    var xCount = 0;

    if ($(vObj_2).is(':hidden')){
        xCount++;
    } else {
        if ($(vObj_2).val() != "") {
            xCount++;
        }
    }

    if ($(vObj_1).val() != "") {
        xCount++;
    }

    $(vObj_1).parent().parent().find("td").toggleClass("cell_field_error", (xCount != 2));
}
<%'
'************************************************************************
'*	JS関数名    : asShowNewLayer
'*	機能概要    : 新規登録レイヤ表示
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function asShowNewLayer() {
	afShowLayer("idNewLayer");
	asSetKensakuDisplay(0);
}

<%'
'************************************************************************
'*	JS関数名    : asMeisaiUpdate
'*	機能概要    : 更新実行(ajax)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 17.1.10  No.16_073 国分直送システム利用部署追加対応 by 江崎
'************************************************************************
%>
function asMeisaiUpdate() {
	if (!confirm(MSG_COMF002)) {
		return;
	}
	$("img[name=imgCmdUpdate]").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	var xDataMap = {
		  strLogName		: "<% = apstrLogName %>"
		 ,strWorkCreateDate	: $("#hidWorkCreateDate").val()
	}
	var xArray = new Array();
	$("#divSearchResult input.hidMeisai_Index").each(function() {
		var xIdx = $(this).val();
		xArray.push(xIdx);
		xDataMap["lngShiiresakiCd_" + xIdx]			     = $("#hidShiiresakiCd_" + xIdx).val();
		xDataMap["strShokuzaiCd_" + xIdx]			     = $("#hidShokuzaiCd_" + xIdx).val();
		xDataMap["lngHacchusakiShiiresaki_" + xIdx]	     = $("#selHacchusakiShiiresaki_" + xIdx).val();
		xDataMap["lngHacchusakiShiiresaki_New_" + xIdx]	 = $("#selHacchusakiShiiresaki_New_" + xIdx).val();
	});
	xDataMap["arrIndex"] = xArray.join(",");
	asDebugShowMap(xDataMap, "asMeisaiUpdate")
	$("#divMeisai").load
		(  "../tmf720/meisai_ajax_update.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiUpdate_CallBack(text, status);}
		);
}
function asMeisaiUpdate_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		// 明細Divを表示
		$("#divMeisai").show();
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%Else%>
		if (window.console) {
			window.console.log(text);
		}
		<%End If%>
	}
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}

<%'
'************************************************************************
'*	JS関数名    : asMeisaiSearch_NewLayer
'*	機能概要    : 検索ボタン押下時処理（新規登録レイヤ）
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 17.1.10  No.16_073 国分直送システム利用部署追加対応 by 江崎
'************************************************************************
%>
function asMeisaiSearch_NewLayer() {
	// レイヤーを非表示
	cfClosePopup();
	// 明細Divをクリア
	$("img[name=imgCmdUpdate]").hide();
	$("#divMeisai").html("");
	$("#divMeisai").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	var xDataMap = {
		  strLogName		    : "<% = apstrLogName %>"
		 ,hidSearchMode		    : <% = P_CON_SEARCH_MODE_NEW %>
		 ,strShokuzaiCode	    : $("#txtShokuzaiCode_NewLayer").val()
		 ,lngShiiresakiCode	    : $("#selShiiresakiCode_Input").val()
		 ,lngShiiresakiCode_New	: $("#selShiiresakiCode_Input_New").val()
		 ,intChokuKuraKubun	    : $("#selChokuKuraKubun_NewLayer").val()
		 ,intDisplayCount	    : $("#selDisplayCount_NewLayer").val()
		 ,intSortOrder		    : $("#idNewLayerMeisai input[name=rdoSortOrder_NewLayer]:checked").val()
	}
	asDebugShowMap(xDataMap, "asMeisaiSearch_NewLayer");
	$("#divMeisai").load
		(  "../tmf720/meisai_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiSearch_CallBack(text, status);}
		);
}

<%'
'************************************************************************
'*	JS関数名    : afValidateInput_NewLayer
'*	機能概要    : 検索条件入力部の入力チェック（新規登録レイヤ）
'*	引数        : 無し
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function afValidateInput_NewLayer(){
	var $xText;
	var $xTemp;
	var xArray;
	var xEmpty = true;
	<%'食材コード：禁則チェック・食材コードチェック・半角文字数チェック(13)・大小比較チェック '%>
	$xText = $("#txtShokuzaiCode_NewLayer")
	$xTemp = $("#txtShokuzaiCodeTemp_NewLayer")
	cfValidateSQL_jQueryObj($xText);
	cfConvertToHankaku_jQueryObj($xText);
	xArray = $xText.val().replace(/\r\n/g, ",").replace(/\r/g, ",").replace(/\n/g, ",").split(",");
	for (var xIdx in xArray) {
		if (xArray[xIdx] != "") {
			$xTemp.val(jQuery.trim(xArray[xIdx]));
			if (!cfValidateIsSyokuzaiCd_jQueryObj($xTemp, "食材コード", true)) {
				$xText.focus();
				return false;
			}
			if (!cfValidateHankakuLength_jQueryObj($xTemp, 13)) {
				$xText.focus();
				return false;
			}
			xEmpty = false;
		} else {
			xArray.splice(xIdx, 1);
		}
	}
	if (xEmpty) {
		alert("食材コードを入力してください");
		$xText.focus();
		return false;
	}
	if (xArray.length > <% = P_CON_MAX_CODE_MULTIPLE %>) {
		alert("<% = P_CON_MAX_CODE_MULTIPLE %>件まで指定可能です");
		$xText.focus();
		return false;
	}
	return true;
}

<%'
'************************************************************************
'*	JS関数名    : asClear_NewLayer
'*	機能概要    : クリアボタン押下時処理（新規登録レイヤ）
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 17.1.10  No.16_073 国分直送システム利用部署追加対応 by 江崎
'************************************************************************
%>
function asClear_NewLayer() {
	$("#txtShokuzaiCode_NewLayer").val("");
	$("#txtShiiresakiCode_Input").val("");
	cfExecuteTextSearch_txtShiiresakiCode_Input();
	<% If aplngHacchuShiireStringKbn = P_CON_HACCHU_SIIRE_KUBUN_SIIRESAKI Then %>
	$("#txtShiiresakiCode_Input_New").val("");
	cfExecuteTextSearch_txtShiiresakiCode_Input_New();
    <% End If %>
	$("#selChokuKuraKubun_NewLayer").val("<% = P_CON_CHOKU_KURA_KUBUN_CHOKUSOU %>");
	$("#selDisplayCount_NewLayer").val("<% = P_CON_MAX_COUNT_DEFAULT %>");
	$("#idNewLayerMeisai input[name=rdoSortOrder_NewLayer]").val([<% = P_CON_SORT_ORDER_SHOKUZAI %>]);
}

<%'
'************************************************************************
'*	JS関数名    : asReDisplay_Meisai
'*	機能概要    : 明細再表示処理（明細表示部）
'*	引数        : vObj : イベント発生元オブジェクト
'*	備考        : 無し
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 17.1.10  No.16_073 国分直送システム利用部署追加対応 by 江崎
'************************************************************************
%>
function asReDisplay_Meisai(vObj) {
    var xId = "";
    if (vObj != undefined) {
        if ((vObj == "updateWorkTable")||(vObj == "Layer_Disp")) {
            xId = vObj;
        } else {
            xId = vObj.id;
        }
    }
	var xDataMap = {
		  strLogName		: "<% = apstrLogName %>"
		 ,hidSearchMode		: $("#hidSearchMode").val()
		 ,intChokuKuraKubun	: $("#hidChokuKuraKubun").val()
		 ,intDisplayCount	: $("#hidDisplayCount").val()
		 ,intSortOrder		: $("#hidSortOrder").val()
		 ,intRecordStatus	: $("#hidRecordStatus").val()
		 ,strWorkCreateDate	: $("#hidWorkCreateDate").val()
		 ,intCurrentPage	: $("#hidCurrentPage").val()
		 ,strSourceId		: xId
	}
	switch (xId) {
	case "imgHacchuBunruiMeisai_PagePrev2":	<%'先頭ページに戻る'%>
		xDataMap["intCurrentPage"] = 1;
		break;
	case "imgHacchuBunruiMeisai_PagePrev":	<%'前ページに戻る'%>
		xDataMap["intCurrentPage"] = xDataMap["intCurrentPage"] - 1;
		break;
	case "selHacchuBunruiMeisai_Page":	<%'指定ページへ移動'%>
		xDataMap["intCurrentPage"] = vObj.value;
		break;
	case "imgHacchuBunruiMeisai_PageNext":	<%'次ページに進む'%>
		xDataMap["intCurrentPage"] = xDataMap["intCurrentPage"] - 0 + 1
		break;
	case "imgHacchuBunruiMeisai_PageNext2":	<%'最終ページに進む'%>
		xDataMap["intCurrentPage"] = $("#hidMaxPage").val();
		break;
	case "selDisplayCount_Search":	<%'表示件数変更'%>
		xDataMap["intCurrentPage"] = 1;
		xDataMap["intDisplayCount"] = vObj.value;
		break;
	case "selRecordStatus_Search":	<%'表示対象変更'%>
		xDataMap["intCurrentPage"] = 1;
		xDataMap["intRecordStatus"] = vObj.value;
		break;
	}
	var xArray = new Array();
	$("#divSearchResult input.hidMeisai_Index").each(function() {
		var xIdx = $(this).val();
		xArray.push(xIdx);
		xDataMap["lngShiiresakiCd_" + xIdx]			     = $("#hidShiiresakiCd_" + xIdx).val();
		xDataMap["strShokuzaiCd_" + xIdx]			     = $("#hidShokuzaiCd_" + xIdx).val();
		xDataMap["lngHacchusakiShiiresaki_" + xIdx]	     = $("#selHacchusakiShiiresaki_" + xIdx).val();
		xDataMap["lngHacchusakiShiiresaki_New_" + xIdx]	 = $("#selHacchusakiShiiresaki_New_" + xIdx).val();
	});
	xDataMap["arrIndex"] = xArray.join(",");
	asDebugShowMap(xDataMap, "asReDisplay_Meisai");

	// 明細Divをクリア
	$("#divMeisai").html("");
	$("#divMeisai").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divMeisai").load
		(  "../tmf720/meisai_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiSearch_CallBack(text, status);}
		);
}

<%'
'************************************************************************
'*	JS関数名    : asShowFoodInfoLayer
'*	機能概要    : 食材情報設定レイヤ表示
'*	引数        : vIdx : 行INDEX
'*	備考        : 無し
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 17.1.10  No.16_073 国分直送システム利用部署追加対応 by 江崎
'************************************************************************
%>
function asShowFoodInfoLayer(vIdx) {
    var xSearchMode = $("#hidSearchMode").val();
    var xWorkCreateDate = $("#hidWorkCreateDate").val();
    var xShokuzaiCode = $("#hidShokuzaiCode_" + vIdx).val();
    var xShiiresaki_Disp_Code = $("#hidShiiresaki_Disp_Code_" + vIdx).val();
    var xShiiresaki_Disp_Code_New = $("#hidShiiresaki_Disp_Code_New_" + vIdx).val();
    var xHacchusakiShiiresaki = $("#selHacchusakiShiiresaki_" + vIdx).val();
    var xHacchusakiShiiresaki_New = $("#selHacchusakiShiiresaki_New_" + vIdx).val();

    // 明細画面の内容を更新
    asReDisplay_Meisai("Layer_Disp");

	// 明細Divをクリア
	$("#idFoodInfoLayerMeisai").html("");
	$("#idFoodInfoLayer").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	var xDataMap = {
	    strLogName		            : "<% = apstrLogName %>"
     ,intSearchMode		            : xSearchMode
     ,strWorkCreateDate	            : xWorkCreateDate
     ,strShokuzaiCode	            : xShokuzaiCode
     ,lngShiiresaki_Disp_Code   	: xShiiresaki_Disp_Code
     ,lngShiiresaki_Disp_Code_New  	: xShiiresaki_Disp_Code_New
	 ,lngHacchusakiShiiresaki	    : xHacchusakiShiiresaki
	 ,lngHacchusakiShiiresaki_New	: xHacchusakiShiiresaki_New
	}

	asDebugShowMap(xDataMap, "asShowFoodInfoLayer")
	$("#idFoodInfoLayerMeisai").load
		(  "../tmf720/foodInfo_layer_ajax.asp"
		  , xDataMap
		  , function(text, status) {asShowFoodInfoLayer_CallBack(text, status);}
		);
}
function asShowFoodInfoLayer_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		// レイヤーを表示
		afShowLayer("idFoodInfoLayer");
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%Else%>
		if (window.console) {
			window.console.log(text);
		}
		<%End If%>
	}
	// 検索条件入力部非表示化
	asSetKensakuDisplay(0);
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}
<%'
'************************************************************************
'*	JS関数名    : asChangeKensakuDisplay
'*	機能概要    : 検索条件入力部の表示切替
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function asChangeKensakuDisplay() {
	if (document.getElementById('divKensaku').style.display == 'none'){
		//表示させる
		asSetKensakuDisplay(1);
	} else {
		//非表示にする
		asSetKensakuDisplay(0);
	}
}
<%'
'************************************************************************
'*	JS関数名    : asSetKensakuDisplay
'*	機能概要    : 検索条件入力部の表示設定
'*	引数        : 0:非表示化、0以外:表示化
'*	備考        : 無し
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function asSetKensakuDisplay(vFlg) {
	if (vFlg == 0){
		document.getElementById('divKensaku').style.display = 'none';
		//画像はOPENの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA%>'
		document.imgSearchLayer.alt = '検索条件を開く'
		document.imgSearchLayer.title = '検索条件を開く'
	}else{
		$("#idMainWrapper").css("display","");
		$("#idTenpoSelector").css("display","");
		$("#idKigyoSelector").css("display","");
		$("#divKensaku").toggle()
		document.getElementById('divKensaku').style.display = 'block';
		//画像はCLOSEの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA%>'
		document.imgSearchLayer.alt = '検索条件を閉じる'
		document.imgSearchLayer.title = '検索条件を閉じる'
	}
}
// -->
</script>
<%
End Sub
%>
