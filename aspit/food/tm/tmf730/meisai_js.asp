<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
	'仕入先発注企業セレクトボックスを利用
	Call csIncludeShiiresakiHacchuKigyoSelectHeader_TN("selKigyo", apblnConst_DebugMode)
	'業者大分類セレクトボックスを利用
	Call csIncludeGyoshaDaiBunruiSelectHeader_TN("selDaiBunrui", apblnConst_DebugMode)
	'業者中分類セレクトボックスを利用
	Call csIncludeGyoshaChuBunruiSelectHeader_TN("selChuBunrui", apblnConst_DebugMode)
	'業者小分類セレクトボックスを利用
	Call csIncludeGyoshaShoBunruiSelectHeader_TN("selShoBunrui", apblnConst_DebugMode)
	'仕入先発注企業検索レイヤーを利用
	Call csIncludeShiiresakiHacchuKigyoSearchHeader_TN(False, apblnConst_DebugMode)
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
		
		<%'name属性からどの画像ボタンが押下されたかを判断 '%>
		var xName = $(this).attr("name");
		switch (xName) {
			case "imgCmdSearch":	<%'『検索実行』（コマンド） '%>
				<%'一番上にスクロールさせる '%>
				$(window).scrollTop(0);
				
				<%'クッキー値保存 '%>
				csSetCookie("selDisplayCount", $("#selDisplayCount").val());
				
				<%'入力検索条件を検証する '%>
				if (!afValidateInput()) {
					break;
				}
				
				<%'検索実行 '%>
				asMeisaiSearch();
				break;
			case "imgCmdPreview1":	<%'『オーダーブック』（コマンド） '%>
				<%'一番上にスクロールさせる '%>
				$(window).scrollTop(0);
				
				<%'帳票出力 '%>
				asPreview1();
				break;
			case "imgCmdPreview2":	<%'『受注条件一覧』（コマンド） '%>
				<%'一番上にスクロールさせる '%>
				$(window).scrollTop(0);
				
				<%'帳票出力 '%>
				asPreview2();
				break;
			case "imgCmdPdfDownload":	<%'『PDFダウンロード』（コマンド） '%>
				<%'一番上にスクロールさせる '%>
				$(window).scrollTop(0);
				
				<%'PDFダウンロード '%>
				asPdfDownload();
				break;
			case "imgCmdUpload":	<%'『アップロード』（コマンド） '%>
				<%'一番上にスクロールさせる '%>
				$(window).scrollTop(0);
				
				<%'アップロードレイヤ表示表示 '%>
				asOpenPopupUploadLayer();
				break;
			case "imgCmdUpdateHistory":	<%'『アップロード履歴』（コマンド） '%>
				<%'一番上にスクロールさせる '%>
				$(window).scrollTop(0);
				
				<%'アップロード履歴レイヤ表示表示 '%>
				asOpenPopupUploadHistoryLayer();
				break;
			case "imgCmdCsvDownload":	<%'『ダウンロード』（コマンド） '%>
				frmMeisaiDownload.submit();
				break;
			case "imgCmdUpdate":	<%'『更新』（コマンド） '%>
				<%'一番上にスクロールさせる '%>
				$(window).scrollTop(0);
				
				<%'入力検索条件を検証する '%>
				if (!afValidateInput_MeisaiSearch()) {
					break;
				}
				if (!confirm(MSG_COMF003)) {
					break;
				}
				
				<%'明細更新実行 '%>
				asUpdate_Meisai();
				break;
			case "imgLastUpdateDate_Calender":	<%' 『最終更新日』（カレンダー） '%>
				csSetCalender("txtLastUpdateDate_Y", "selLastUpdateDate_M", "selLastUpdateDate_D", "最終更新日", "", asChangeLastUpdateDate, "1900", "<% = Year(Now) %>", 170, 80);
				break;
			case "imgKijunDate_Calender":	<%' 『基準日』（カレンダー） '%>
				csSetCalender("selKijunDate_Y", "selKijunDate_M", "selKijunDate_D", "基準日", "", asChangeKijunDate, "<% = P_CON_MIN_YEAR %>", "<% = P_CON_MAX_YEAR %>", 510, 80);
				break;
			case "imgShiteiNashi":	<%' 『指定無し』（ボタン） '%>
				$("#txtLastUpdateDate_Y").val("");
				$("#selLastUpdateDate_M").val("99");
				$("#selLastUpdateDate_D").val("99");
				asChangeLastUpdateDate();
				break;
			case "imgReset":	<%' 『入力リセット』（ボタン） '%>
				if (confirm(MSG_COMF016)) {
					asInitialize(true);
				}
				break;
		}
		
		<%'全画像ボタンのDisabled解除 '%>
		$(".img_button").prop("disabled", false);
		
	});
	
	<%'企業名 '%>
	$("#selKigyo").change(asChangeKigyo);
	<%'仕入先コード・指定方法 '%>
	$("input[name=rdoShiiresakiCodeShiteiMethod]").click(asChangeShiiresakiCodeShiteiMethod);
	<%'食材コード・指定方法 '%>
	$("input[name=rdoShokuzaiCodeShiteiMethod]").click(asChangeShokuzaiCodeShiteiMethod);
	<%'カレンダーの設定 '%>
	$("#txtLastUpdateDate_Y, #selLastUpdateDate_M, #selLastUpdateDate_D").change(asChangeLastUpdateDate);
	$("#selKijunDate_Y, #selKijunDate_M, #selKijunDate_D").change(asChangeKijunDate);
	
	<%'表示初期化処理 '%>
	asInitialize(false);
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲'%>


<%'
'************************************************************************
'*  JS関数名    : asInitialize
'*  機能概要    : 表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function asInitialize(vResetFlg) {
	frmKensaku.reset();
	$("#selDisplayCount").val(asGetCookieWithDefault("selDisplayCount", <% = apintDisplayCount %>));
	asChangeShiiresakiCodeShiteiMethod();
	asChangeShokuzaiCodeShiteiMethod();
	asChangeLastUpdateDate();
	asChangeKijunDate();
	asToggleDivKensaku(true);
	if (!vResetFlg) {
		<%'コマンドボタンの表示制御 '%>
		$("img[name=imgCmdSearch]").show();
		$("img[name=imgCmdPreview1]").show();
		$("img[name=imgCmdPreview2]").show();
		$("img[name=imgCmdPdfDownload]").show();
		$("img[name=imgCmdUpload]").show();
		$("img[name=imgCmdUpdateHistory]").show();
		
		<%'コマンド部の横幅調整 '%>
		csSetCommandWidth();
	}
}
function asGetCookieWithDefault(vKey, vDefault) {
	var xValue = csGetCookie(vKey);
	return ((xValue == "" || xValue == "undefined") ? vDefault : xValue);
}

<%'
'************************************************************************
'*  JS関数名    : afValidateInput
'*  機能概要    : 入力検索条件を検証する
'*  引数        : 無し
'*  備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function afValidateInput() {
	var xMethod;
	var $xObj;
	var $xCodeFrom;
	var $xCodeTo;
	var $xText;
	var $xTemp;
	var xArray;
	var xTempValue;
	<%'企業名：必須チェック '%>
	$xObj = $("#selKigyo");
	if ($xObj.val() === "0") {
		alert(cfReplaceMessage(MSG_ERR001, "企業名"));
		$xObj.focus();
		return false;
	}
	<%'仕入先コード：禁則チェック・食材コードチェック・半角文字数チェック(20)・大小比較チェック '%>
	xMethod = $("#frmKensaku input[name=rdoShiiresakiCodeShiteiMethod]:checked").val();
	switch(xMethod) {
	case "<% = P_CON_SHITEI_METHOD_RANGE %>":
	case "<% = P_CON_SHITEI_METHOD_VALUE %>":
	case "<% = P_CON_SHITEI_METHOD_PREFIX_SEARCH %>":
		$xCodeFrom = $("#txtShiiresakiCodeFrom");
		$xCodeTo = $("#txtShiiresakiCodeTo");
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
		$xText = $("#txtShiiresakiCode");
		$xTemp = $("#txtShiiresakiCodeTemp");
		cfValidateSQL_jQueryObj($xText);
		cfConvertToHankaku_jQueryObj($xText);
		xArray = $xText.val().replace(/\r\n/g, ",").replace(/\r/g, ",").replace(/\n/g, ",").split(",");
		for (var xIdx in xArray) {
			xTempValue = xArray[xIdx].trim();
			if (xTempValue != "") {
				$xTemp.val(xTempValue);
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
		$xText.val(xArray.join("\n"));
		break;
	}
	<%'仕入先名：禁則チェック・全角文字数チェック(50) '%>
	$xText = $("#txtShiiresakiName");
	cfValidateSQL_jQueryObj($xText);
	if (!cfValidateZenkakuLength_jQueryObj($xText, 50)) {
		return false;
	}
	<%'最終更新日：日付妥当性チェック・未来日チェック '%>
	if ($("#txtLastUpdateDate_Y").val() !== "" || $("#selLastUpdateDate_M").val() !== "99" || $("#selLastUpdateDate_D").val() !== "99") {
		if (!cfValidateIsDate_ById("txtLastUpdateDate_Y", "selLastUpdateDate_M", "selLastUpdateDate_D")) {
			return false;
		}
		if (!cfValidateNotFutureDate_ById("txtLastUpdateDate_Y", "selLastUpdateDate_M", "selLastUpdateDate_D")) {
			return false;
		}
	}
	<%'食材コード：禁則チェック・食材コードチェック・半角文字数チェック(20)・大小比較チェック '%>
	xMethod = $("#frmKensaku input[name=rdoShokuzaiCodeShiteiMethod]:checked").val();
	switch(xMethod) {
	case "<% = P_CON_SHITEI_METHOD_RANGE %>":
	case "<% = P_CON_SHITEI_METHOD_VALUE %>":
	case "<% = P_CON_SHITEI_METHOD_PREFIX_SEARCH %>":
		$xCodeFrom = $("#txtShokuzaiCodeFrom");
		$xCodeTo = $("#txtShokuzaiCodeTo");
		cfValidateSQL_jQueryObj($xCodeFrom);
		if (!cfValidateHankakuLength_jQueryObj($xCodeFrom, 20)) {
			return false;
		}
		if (!cfValidateIsSyokuzaiCd_jQueryObj($xCodeFrom, "食材コード", true)) {
			return false;
		}
		if (xMethod == "<% = P_CON_SHITEI_METHOD_RANGE %>") {
			cfValidateSQL_jQueryObj($xCodeTo);
			if (!cfValidateHankakuLength_jQueryObj($xCodeTo, 20)) {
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
		$xText = $("#txtShokuzaiCode");
		$xTemp = $("#txtShokuzaiCodeTemp");
		cfValidateSQL_jQueryObj($xText);
		cfConvertToHankaku_jQueryObj($xText);
		xArray = $xText.val().replace(/\r\n/g, ",").replace(/\r/g, ",").replace(/\n/g, ",").split(",");
		for (var xIdx in xArray) {
			xTempValue = xArray[xIdx].trim();
			if (xTempValue != "") {
				$xTemp.val(xTempValue);
				if (!cfValidateIsSyokuzaiCd_jQueryObj($xTemp, "食材コード", true)) {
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
		$xText.val(xArray.join("\n"));
		break;
	}
	<%'食材名：禁則チェック・全角文字数チェック(50) '%>
	$xText = $("#txtShokuzaiName");
	cfValidateSQL_jQueryObj($xText);
	if (!cfValidateZenkakuLength_jQueryObj($xText, 50)) {
		return false;
	}
	<%'規格：禁則チェック・全角文字数チェック(20) '%>
	$xText = $("#txtKikaku");
	cfValidateSQL_jQueryObj($xText);
	if (!cfValidateZenkakuLength_jQueryObj($xText, 20)) {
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
'*	JS関数名    : asChangeKensakuDisplay
'*	機能概要    : 検索条件入力部の表示切替
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function asChangeKensakuDisplay() {
	asToggleDivKensaku($("#divKensaku").css("display") !== "block");
}
<%'
'************************************************************************
'*  JS関数名    : asToggleDivKensaku
'*  機能概要    : 検索条件入力部の表示設定
'*  引数        : vFlg：true:表示する、false:非表示にする
'*  備考        : 無し
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function asToggleDivKensaku(vFlg) {
	$("#divKensaku").toggle(vFlg);
	<%'画像を変更 '%>
	if (vFlg) {
		$("#idSearchLayer").attr("title","検索条件を閉じる")
						   .attr("alt","検索条件を閉じる")
						   .attr("src","<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA%>");
						   
	} else {
		$("#idSearchLayer").attr("title","検索条件を開く")
						   .attr("alt","検索条件を開く")
						   .attr("src","<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA%>");
	}
}
<%'
'************************************************************************
'*  JS関数名    : asChangeKigyo
'*  機能概要    : 企業名セレクトの変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
var apstrLastUpdateDate_ForPreview = "";
function asChangeKigyo() {
	var xKigyoCd = $("#selKigyo").val();
	if (xKigyoCd === "0") {
		$("#selDisplayPattern").val(<% = apintDisplayPattern %>);
		$("#frmKensaku input[name=rdoDisplayCodeType]").val([<% = apintDisplayCodeType %>]);
		$("#frmKensaku input[name=intOutputUnit]").val([<% = apintOutputUnit %>]);
		$("#idTitle_LastUpdateDate_Detail").val("");
		$("#idTitle_LastUpdateDate").hide();
		$("#txtLastUpdateDate_Y").val("");
		$("#selLastUpdateDate_M").val("99");
		$("#selLastUpdateDate_D").val("99");
		asChangeLastUpdateDate();
		apstrLastUpdateDate_ForPreview = ""
		return;
	}
	<%' Ajax実行 '%>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	var xDataMap = {
		  strLogName	: "<% = apstrLogName %>"
		, lngKigyoCd	: xKigyoCd
	}
	asDebugShowMap(xDataMap, "asChangeKigyo")
	$("#idChangeKigyoJSON").load
		(  "../tmf730/meisai_ajax_changeKigyo.asp"
		  , xDataMap
		  , function(text, status) {asChangeKigyo_CallBack(text, status);}
		);
}
function asChangeKigyo_CallBack(text, status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 '%>
	if (status === "success") {
		try {
			var xResult = $.parseJSON(text);
			$("#selDisplayPattern").val(xResult.intDisplayPattern);
			$("#frmKensaku input[name=rdoDisplayCodeType]").val([xResult.intDisplayCodeType]);
			$("#frmKensaku input[name=intOutputUnit]").val([xResult.intOutputUnit]);
			$("#idTitle_LastUpdateDate_Detail").text(xResult.strLastUpdateDate);
			$("#idTitle_LastUpdateDate").toggle(xResult.strLastUpdateDate !== "");
			$("#txtLastUpdateDate_Y").val(xResult.strLastUpdateDate_Y);
			$("#selLastUpdateDate_M").val(xResult.strLastUpdateDate_M);
			$("#selLastUpdateDate_D").val(xResult.strLastUpdateDate_D);
			asChangeLastUpdateDate();
			apstrLastUpdateDate_ForPreview = xResult.strLastUpdateDate_R;
		} catch (e) {
			afShowMessage("<%= MSG_ERR001%>");
			if (window.console) {
				window.console.log(e);
				window.console.log(text);
			}
		}
	} else {
		<%' ajaxエラー '%>
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		<%'エラー内容を明細部に表示 '%>
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%Else%>
		<%'F12開発者ツールのコンソールにエラー内容を出力 '%>
		if (window.console) {
			window.console.log(text);
		}
		<%End If%>
	}
	<%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
	afAjaxWaitHide();
}
<%'
'************************************************************************
'*  JS関数名    : asChangeShiiresakiCodeShiteiMethod
'*  機能概要    : 仕入先コード・指定方法の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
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
'*  JS関数名    : asChangeShokuzaiCodeShiteiMethod
'*  機能概要    : 食材コード・指定方法の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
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
'*	JS関数名    : asChangeLastUpdateDate
'*	機能概要    : 最終更新日変更時の曜日取得処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function asChangeLastUpdateDate() {
	cfSetWeekdayName_ById("txtLastUpdateDate_Y","selLastUpdateDate_M","selLastUpdateDate_D","idLastUpdateDate_Weekday");
}
<%'
'************************************************************************
'*	JS関数名    : asChangeKijunDate
'*	機能概要    : 基準日変更時の曜日取得処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function asChangeKijunDate() {
	cfSetWeekdayName_ById("selKijunDate_Y","selKijunDate_M","selKijunDate_D","idKijunDate_Weekday");
}

<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function asMeisaiSearch() {
	<%' 明細Divをクリア・非表示・コマンドボタンも非表示 '%>
	$("#divMeisai").html("");
	$("#divMeisai").hide();
	$("img[name=imgCmdCsvDownload]").hide();
	$("img[name=imgCmdUpdate]").hide();
	<%' ajaxWait画像を表示 '%>
	afAjaxWaitShow()
	<%' Ajax実行 '%>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	var xstrLastUpdateDate = $("#txtLastUpdateDate_Y").val() + "/" + $("#selLastUpdateDate_M").val() + "/" + $("#selLastUpdateDate_D").val();
	var xstrKijunDate = $("#selKijunDate_Y").val() + "/" + $("#selKijunDate_M").val() + "/" + $("#selKijunDate_D").val();
	if (xstrLastUpdateDate == "/99/99") {
		xstrLastUpdateDate = "9999/99/99"
	}
	var xDataMap = {
		  strLogName				: "<% = apstrLogName %>"
		 ,lngKigyoCd				: $("#selKigyo").val()
		 ,strShiiresakiCodeFrom		: $("#txtShiiresakiCodeFrom").val()
		 ,strShiiresakiCodeTo		: $("#txtShiiresakiCodeTo").val()
		 ,strShiiresakiCode			: $("#txtShiiresakiCode").val()
		 ,intShiiresakiCodeMethod	: $("#frmKensaku input[name=rdoShiiresakiCodeShiteiMethod]:checked").val()
		 ,strShiiresakiName			: afAjaxSearch_EscapeSJIS($("#txtShiiresakiName").val())
		 ,strLastUpdateDate			: xstrLastUpdateDate
		 ,intToriatsukaiKubun		: $("#frmKensaku input[name=rdoToriatsukaiKubun]:checked").val()
		 ,strShokuzaiCodeFrom		: $("#txtShokuzaiCodeFrom").val()
		 ,strShokuzaiCodeTo			: $("#txtShokuzaiCodeTo").val()
		 ,strShokuzaiCode			: $("#txtShokuzaiCode").val()
		 ,intShokuzaiCodeMethod		: $("#frmKensaku input[name=rdoShokuzaiCodeShiteiMethod]:checked").val()
		 ,strShokuzaiName			: afAjaxSearch_EscapeSJIS($("#txtShokuzaiName").val())
		 ,strKikaku					: afAjaxSearch_EscapeSJIS($("#txtKikaku").val())
		 ,intDaiBunrui				: $("#selDaiBunrui").val()
		 ,intChuBunrui				: $("#selChuBunrui").val()
		 ,intShoBunrui				: $("#selShoBunrui").val()
		 ,intRegistStatus			: $("#frmKensaku input[name=rdoRegistStatus]:checked").val()
		 ,intDisplayCount			: $("#selDisplayCount").val()
		 ,intDisplayPattern			: $("#selDisplayPattern").val()
		 ,intDisplayCodeType		: $("#frmKensaku input[name=rdoDisplayCodeType]:checked").val()
		 ,strKijunDate				: xstrKijunDate
	}
	asDebugShowMap(xDataMap, "asMeisaiSearch")
	$("#divMeisai").load
		(  "../tmf730/meisai_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiSearch_CallBack(text, status);}
		);
}
function asMeisaiSearch_CallBack(text, status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 '%>
	if (status === "success") {
		switch ($("#hidMeisaiSearchResult").val() - 0) {
		case 0:
			$("#divMeisai").show();
			$("img[name=imgCmdCsvDownload]").show();
			$("img[name=imgCmdUpdate]").show();
			break;
		case 1:
			afShowMessage("<%= MSG_INF007 %>");
			break;
		default:
			afShowMessage("<%= MSG_ERR001 %>");
			break;
		}
	} else {
		<%' ajaxエラー '%>
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		<%'エラー内容を明細部に表示 '%>
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%Else%>
		<%'F12開発者ツールのコンソールにエラー内容を出力 '%>
		if (window.console) {
			window.console.log(text);
		}
		<%End If%>
	}
	<%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
	asToggleDivKensaku(false);
	afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : afValidateInput_MeisaiSearch
'*  機能概要    : 入力検索条件を検証する(明細表示部)
'*  引数        : 無し
'*  備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function afValidateInput_MeisaiSearch() {
	var xResult = true;
	$("#divResult_MeisaiSearch input.hidKeyOrder").each(function() {
		var xKeyOrder = $(this).val();
		var $xObj;
		<%'出力順：数値チェック '%>
		$xObj = $("#txtSortOrder_" + xKeyOrder);
		if (!cfValidateIsNumeric_jQueryObj($xObj)) {
			xResult = false;
			return false;
		}
		if (!cfValidateMinus_jQueryObj($xObj)) {
			xResult = false;
			return false;
		}
		<%'企業食材コード：禁則チェック・食材コードチェック・半角文字数チェック(13) '%>
		$xObj = $("#txtKigyoShokuzaiCode_" + xKeyOrder);
		cfValidateSQL_jQueryObj($xObj);
		if (!cfValidateHankakuLength_jQueryObj($xObj, 13)) {
			xResult = false;
			return false;
		}
		if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj, "企業食材コード", true)) {
			xResult = false;
			return false;
		}
		<%'オーダーブック表示備考：禁則チェック・カンマチェック・全角文字数チェック(100) '%>
		$xObj = $("#txtBikou_" + xKeyOrder);
		cfValidateSQL_jQueryObj($xObj);
		cfValidateComma_jQueryObj($xObj);
		if (!cfValidateZenkakuLength_jQueryObj($xObj, 100)) {
			xResult = false;
			return false;
		}
	});
	return xResult;
}

<%'
'************************************************************************
'*	JS関数名    : asReDisplay_MeisaiSearch
'*	機能概要    : 明細再表示処理（明細表示部）
'*	引数        : vObj : イベント発生元オブジェクト
'*	備考        : 無し
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function asReDisplay_MeisaiSearch(vObj) {
	<%'入力検索条件を検証する '%>
	if (!afValidateInput_MeisaiSearch()) {
		return;
	}
	var xId = "";
	if (vObj != undefined) {
		xId = vObj.id;
	}
	var xDataMap = {
		  strLogName				: "<% = apstrLogName %>"
		 ,lngKigyoCd				: $("#hidKigyoCd").val()
		 ,intDisplayCount			: $("#hidDisplayCount").val()
		 ,intDisplayPattern			: $("#hidDisplayPattern").val()
		 ,intDisplayCodeType		: $("#hidDisplayCodeType").val()
		 ,strWorkCreateDate			: $("#hidWorkCreateDate").val()
		 ,intCurrentPage			: $("#hidCurrentPage").val()
		 ,lngDisplayShiiresakiCode	: $("#hidDisplayShiiresakiCode").val()
		 ,intDisplaySelectionFlag	: $("#hidDisplaySelectionFlag").val()
		 ,strKijunDate				: $("#hidKijunDate").val()
		 ,strSourceId				: xId
	}
	var xArray = new Array();
	$("#divResult_MeisaiSearch input.hidKeyOrder").each(function() {
		var xKeyOrder = $(this).val();
		xArray.push(xKeyOrder);
		xDataMap["intSelectionFlag_" + xKeyOrder]	 = ($("#chkSelectionFlag_" + xKeyOrder).prop("checked") ? 1 : 0);
		xDataMap["intSortOrder_" + xKeyOrder]		 = $("#txtSortOrder_" + xKeyOrder).val();
		xDataMap["strKigyoShokuzaiCd_" + xKeyOrder]	 = $("#txtKigyoShokuzaiCode_" + xKeyOrder).val();
		xDataMap["strBikou_" + xKeyOrder]			 = afAjaxSearch_EscapeSJIS($("#txtBikou_" + xKeyOrder).val());
		xDataMap["intChokuKuraKubunSP_" + xKeyOrder] = $("#selChokuKuraKubun_" + xKeyOrder).val();
	});
	xDataMap["arrKeyOrder"] = xArray.join(",");
	switch (xId) {
	case "imgPagePrev2_MeisaiSearch":	<%'先頭ページに戻る'%>
		xDataMap["intCurrentPage"] = 1;
		break;
	case "imgPagePrev_MeisaiSearch":	<%'前ページに戻る'%>
		xDataMap["intCurrentPage"] = xDataMap["intCurrentPage"] - 1;
		break;
	case "selPage_MeisaiSearch":	<%'指定ページへ移動'%>
		xDataMap["intCurrentPage"] = vObj.value;
		break;
	case "imgPageNext_MeisaiSearch":	<%'次ページに進む'%>
		xDataMap["intCurrentPage"] = xDataMap["intCurrentPage"] - 0 + 1
		break;
	case "imgPageNext2_MeisaiSearch":	<%'最終ページに進む'%>
		xDataMap["intCurrentPage"] = $("#hidMaxPage").val();
		break;
	case "selDisplayCount_MeisaiSearch":	<%'表示件数変更'%>
		xDataMap["intCurrentPage"] = 1;
		xDataMap["intDisplayCount"] = vObj.value;
		break;
	case "selDisplayShiiresakiCode_MeisaiSearch":	<%'表示対象仕入先'%>
		xDataMap["intCurrentPage"] = 1;
		xDataMap["lngDisplayShiiresakiCode"] = vObj.value;
		break;
	case "imgSelectPart_MeisaiSearch":	<%'選択分'%>
		xDataMap["intCurrentPage"] = 1;
		xDataMap["intDisplaySelectionFlag"] = <% = P_CON_DISPLAY_SELECTION_FLAG_TRUE %>;
		break;
	case "imgSelectPartFalse_MeisaiSearch":	<%'未選択分'%>
		xDataMap["intCurrentPage"] = 1;
		xDataMap["intDisplaySelectionFlag"] = <% = P_CON_DISPLAY_SELECTION_FLAG_FALSE %>;
		break;
	case "imgSelectPartAll_MeisaiSearch":	<%'全件'%>
		xDataMap["intCurrentPage"] = 1;
		xDataMap["intDisplaySelectionFlag"] = <% = P_CON_DISPLAY_SELECTION_FLAG_ALL %>;
		break;
	}
	asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch");
	<%' 明細Divをクリア・非表示 '%>
	$("#divMeisai").html("");
	$("#divMeisai").hide();
	<%' ajaxWait画像を表示 '%>
	afAjaxWaitShow()
	<%' Ajax実行 '%>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divMeisai").load
		(  "../tmf730/meisai_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiSearch_CallBack(text, status);}
		);
}

<%'
'************************************************************************
'*	JS関数名    : asUpdate_Meisai
'*	機能概要    : 明細更新処理（明細表示部）
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function asUpdate_Meisai() {
	var xDataMap = {
		  strLogName				: "<% = apstrLogName %>"
		 ,lngKigyoCd				: $("#hidKigyoCd").val()
		 ,strWorkCreateDate			: $("#hidWorkCreateDate").val()
	}
	var xArray = new Array();
	$("#divResult_MeisaiSearch input.hidKeyOrder").each(function() {
		var xKeyOrder = $(this).val();
		xArray.push(xKeyOrder);
		xDataMap["intSelectionFlag_" + xKeyOrder]	 = ($("#chkSelectionFlag_" + xKeyOrder).prop("checked") ? 1 : 0);
		xDataMap["intSortOrder_" + xKeyOrder]		 = $("#txtSortOrder_" + xKeyOrder).val();
		xDataMap["strKigyoShokuzaiCd_" + xKeyOrder]	 = $("#txtKigyoShokuzaiCode_" + xKeyOrder).val();
		xDataMap["strBikou_" + xKeyOrder]			 = afAjaxSearch_EscapeSJIS($("#txtBikou_" + xKeyOrder).val());
		xDataMap["intChokuKuraKubunSP_" + xKeyOrder] = $("#selChokuKuraKubun_" + xKeyOrder).val();
	});
	xDataMap["arrKeyOrder"] = xArray.join(",");
	asDebugShowMap(xDataMap, "asUpdate_Meisai");
	<%' 明細Divをクリア・非表示・コマンドボタンも非表示 '%>
	$("#divMeisai").html("");
	$("#divMeisai").hide();
	$("img[name=imgCmdCsvDownload]").hide();
	$("img[name=imgCmdUpdate]").hide();
	<%' ajaxWait画像を表示 '%>
	afAjaxWaitShow()
	<%' Ajax実行 '%>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divMeisai").load
		(  "../tmf730/meisai_ajax_update.asp"
		  , xDataMap
		  , function(text, status) {asUpdate_Meisai_CallBack(text, status);}
		);
}
function asUpdate_Meisai_CallBack(text, status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 '%>
	if (status === "success") {
		try {
			var xResult = $.parseJSON(text);
			afShowMessage(xResult.strResultMessage);
			if (xResult.intResultCode === 0) {
				$("#idTitle_LastUpdateDate_Detail").text(xResult.strLastUpdateDate);
				$("#idTitle_LastUpdateDate").toggle(true);
				apstrLastUpdateDate_ForPreview = xResult.strLastUpdateDate_R;
			}
		} catch (e) {
			afShowMessage("<%= MSG_ERR001%>");
			if (window.console) {
				window.console.log(e);
			}
		}
	} else {
		<%' ajaxエラー '%>
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		<%'エラー内容を明細部に表示 '%>
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%Else%>
		<%'F12開発者ツールのコンソールにエラー内容を出力 '%>
		if (window.console) {
			window.console.log(text);
		}
		<%End If%>
	}
	<%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
	asToggleDivKensaku(false);
	afAjaxWaitHide();
}


<%'
'************************************************************************
'*  JS関数名    : asPreview1
'*  機能概要    : 帳票出力（オーダーブック）処理(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function asPreview1() {
	<%'企業の選択が必須 '%>
	var $xObj = $("#selKigyo");
	if ($xObj.val() === "0") {
		alert(cfReplaceMessage(MSG_ERR001, "企業名"));
		$xObj.focus();
		return;
	}
	<%' 帳票Divをクリア・非表示 '%>
	$("#divReport").html("");
	$("#divReport").hide();
	<%' ajaxWait画像を表示 '%>
	afAjaxWaitShow()
	<%' Ajax実行 '%>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	var xstrKijunDate = $("#selKijunDate_Y").val() + "/" + $("#selKijunDate_M").val() + "/" + $("#selKijunDate_D").val();
	var xDataMap = {
		  strLogName				: "<% = apstrLogName %>"
		 ,lngKigyoCd				: $xObj.val()
		 ,strPdfType				: "<% = P_CON_PDF_TYPE_ORDERBOOK %>"
		 ,strLastUpdateDate			: afAjaxSearch_EscapeSJIS(apstrLastUpdateDate_ForPreview)
		 ,intDisplayPattern			: $("#selDisplayPattern").val()
		 ,intDisplayCodeType		: $("#frmKensaku input[name=rdoDisplayCodeType]:checked").val()
		 ,intOutputUnit				: $("#frmKensaku input[name=intOutputUnit]:checked").val()
		 ,strKijunDate				: xstrKijunDate
	}
	asDebugShowMap(xDataMap, "asPreview1")
	$("#divReport").load
		(  "../tmf730/preview_ajax.asp"
		  , xDataMap
		  , function(text, status) {asPreview_CallBack(text, status);}
		);
}

<%'
'************************************************************************
'*  JS関数名    : asPreview2
'*  機能概要    : 帳票出力（受注条件一覧）処理(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function asPreview2() {
	<%'企業の選択が必須 '%>
	var $xObj = $("#selKigyo");
	if ($xObj.val() === "0") {
		alert(cfReplaceMessage(MSG_ERR001, "企業名"));
		$xObj.focus();
		return;
	}
	<%' 帳票Divをクリア・非表示 '%>
	$("#divReport").html("");
	$("#divReport").hide();
	<%' ajaxWait画像を表示 '%>
	afAjaxWaitShow()
	<%' Ajax実行 '%>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	var xstrKijunDate = $("#selKijunDate_Y").val() + "/" + $("#selKijunDate_M").val() + "/" + $("#selKijunDate_D").val();
	var xDataMap = {
		  strLogName				: "<% = apstrLogName %>"
		 ,lngKigyoCd				: $xObj.val()
		 ,strPdfType				: "<% = P_CON_PDF_TYPE_JUCHU_JOKEN_ICHIRAN %>"
		 ,strLastUpdateDate			: afAjaxSearch_EscapeSJIS(apstrLastUpdateDate_ForPreview)
		 ,intDisplayPattern			: $("#selDisplayPattern").val()
		 ,intDisplayCodeType		: $("#frmKensaku input[name=rdoDisplayCodeType]:checked").val()
		 ,strKijunDate				: xstrKijunDate
	}
	asDebugShowMap(xDataMap, "asPreview2")
	$("#divReport").load
		(  "../tmf730/preview_ajax.asp"
		  , xDataMap
		  , function(text, status) {asPreview_CallBack(text, status);}
		);
}

<%
'************************************************************************
'*  JS関数名    : asPreview_CallBack
'*  機能概要    : 帳票出力後処理(コールバック)
'*  引数        : text:応答テキスト
'*              : status:結果ステータス
'*  備考        : 無し
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function asPreview_CallBack(text, status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 '%>
	if (status === "success") {
		try {
			var xResult = $.parseJSON(text);
			if (xResult.strMessage === "") {
				<%' 帳票表示 '%>
				var xUrl = "";
				xUrl = xUrl + "../tmf730/pop_pdf.asp";
				xUrl = xUrl + "?hidPdfFileName=" + xResult.strPdfName;
				xUrl = xUrl + "&hidPdfType=" + xResult.strPdfType;
				var xOption = ""
				xOption = xOption + "width=900,height=600,left=50,top=50";
				xOption = xOption + ",menubar=no,toolbar=no,location=no,status=no,resizable=no,scrollbars=no";
				window.open(xUrl, "", xOption)
			} else {
				<%' エラーメッセージ表示 '%>
				afShowMessage(xResult.strMessage);
				asToggleDivKensaku(false);
			}
		} catch (e) {
			afShowMessage("<%= MSG_ERR001%>");
			asToggleDivKensaku(false);
			if (window.console) {
				window.console.log(e);
			}
		}
	} else {
		<%' ajaxエラー '%>
		afShowMessage("<%= MSG_ERR001%>");
		asToggleDivKensaku(false);
		<%If apblnConst_DebugMode Then%>
		<%'エラー内容をメッセージ部に表示 '%>
		$("#divReport").html(text);
		$("#divReport").show();
		<%Else%>
		<%'F12開発者ツールのコンソールにエラー内容を出力 '%>
		if (window.console) {
			window.console.log(text);
		}
		<%End If%>
	}
	<%' ajaxWait画面非表示化 '%>
	afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asPdfDownload
'*  機能概要    : PDFダウンロード処理(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function asPdfDownload() {
	<%'企業の選択が必須 '%>
	var $xObj = $("#selKigyo");
	if ($xObj.val() === "0") {
		alert(cfReplaceMessage(MSG_ERR001, "企業名"));
		$xObj.focus();
		return;
	}
	<%' 帳票Divをクリア・非表示 '%>
	$("#divReport").html("");
	$("#divReport").hide();
	<%' ajaxWait画像を表示 '%>
	afAjaxWaitShow()
	<%' Ajax実行 '%>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	var xstrKijunDate = $("#selKijunDate_Y").val() + "/" + $("#selKijunDate_M").val() + "/" + $("#selKijunDate_D").val();
	var xDataMap = {
		  strLogName				: "<% = apstrLogName %>"
		 ,lngKigyoCd				: $xObj.val()
		 ,strKigyoName				: afAjaxSearch_EscapeSJIS($("#selKigyo option:selected").text())
		 ,strPdfType				: "<% = P_CON_PDF_TYPE_PDF_DOWNLOAD %>"
		 ,strLastUpdateDate			: afAjaxSearch_EscapeSJIS(apstrLastUpdateDate_ForPreview)
		 ,intDisplayPattern			: $("#selDisplayPattern").val()
		 ,intDisplayCodeType		: $("#frmKensaku input[name=rdoDisplayCodeType]:checked").val()
		 ,intOutputUnit				: $("#frmKensaku input[name=intOutputUnit]:checked").val()
		 ,strKijunDate				: xstrKijunDate
	}
	asDebugShowMap(xDataMap, "asPdfDownload")
	$("#divReport").load
		(  "../tmf730/preview_ajax.asp"
		  , xDataMap
		  , function(text, status) {asPdfDownload_CallBack(text, status);}
		);
}
function asPdfDownload_CallBack(text, status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 '%>
	if (status === "success") {
		try {
			var xResult = $.parseJSON(text);
			if (xResult.strMessage === "") {
				<%' ダウンロード処理 '%>
				frmPdfDownloadFile.hidZipFile.value = xResult.strPdfName;
				frmPdfDownloadFile.hidDLName.value = $("#selKigyo option:selected").text();
				frmPdfDownloadFile.submit();
			} else {
				<%' エラーメッセージ表示 '%>
				afShowMessage(xResult.strMessage);
				asToggleDivKensaku(false);
			}
		} catch (e) {
			afShowMessage("<%= MSG_ERR001%>");
			asToggleDivKensaku(false);
			if (window.console) {
				window.console.log(e);
			}
		}
	} else {
		<%' ajaxエラー '%>
		afShowMessage("<%= MSG_ERR001%>");
		asToggleDivKensaku(false);
		<%If apblnConst_DebugMode Then%>
		<%'エラー内容をメッセージ部に表示 '%>
		$("#divReport").html(text);
		$("#divReport").show();
		<%Else%>
		<%'F12開発者ツールのコンソールにエラー内容を出力 '%>
		if (window.console) {
			window.console.log(text);
		}
		<%End If%>
	}
	<%' ajaxWait画面非表示化 '%>
	afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asOpenPopupUploadLayer
'*  機能概要    : アップロードレイヤ表示(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function asOpenPopupUploadLayer() {
	<%' レイヤ明細部をクリア・非表示 '%>
	$("#idUploadLayerMeisai").html("");
	$("#idUploadLayer").hide();
	<%' ajaxWait画像を表示 '%>
	afAjaxWaitShow()
	<%' Ajax実行 '%>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	var xDataMap = {
		  strLogName	: "<% = apstrLogName %>"
	}
	asDebugShowMap(xDataMap, "asOpenPopupUploadLayer")
	$("#idUploadLayerMeisai").load
		(  "../tmf730/upload_layer_ajax.asp"
		  , xDataMap
		  , function(text, status) {asOpenPopupUploadLayer_CallBack(text, status);}
		);
}
function asOpenPopupUploadLayer_CallBack(text, status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 '%>
	if (status == "success") {
		<%' レイヤーを表示 '%>
		afShowLayer("idUploadLayer");
	} else {
		<%' ajaxエラー '%>
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		<%'エラー内容を明細部に表示 '%>
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%Else%>
		<%'F12開発者ツールのコンソールにエラー内容を出力 '%>
		if (window.console) {
			window.console.log(text);
		}
		<%End If%>
	}
	<%' ajaxWait画面非表示化 '%>
	afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asOpenPopupUploadHistoryLayer
'*  機能概要    : アップロード履歴レイヤ表示(ajax)
'*  引数        : vstrShoriId     : 処理ID
'*  備考        : 無し
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function asOpenPopupUploadHistoryLayer(vstrShoriId) {
	if (vstrShoriId == undefined) {
		vstrShoriId = "0"
	}
	<%' レイヤ明細部をクリア・非表示 '%>
	$("#idUploadHistoryLayerMeisai").html("");
	$("#idUploadLayer").hide();
	<%' ajaxWait画像を表示 '%>
	afAjaxWaitShow()
	<%' Ajax実行 '%>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	var xDataMap = {
		  strLogName	: "<% = apstrLogName %>"
		, strShoriId	: vstrShoriId
	}
	asDebugShowMap(xDataMap, "asOpenPopupUploadHistoryLayer")
	$("#idUploadHistoryLayerMeisai").load
		(  "../tmf730/uploadHistory_layer_ajax.asp"
		  , xDataMap
		  , function(text, status) {asOpenPopupUploadHistoryLayer_CallBack(text, status);}
		);
}
function asOpenPopupUploadHistoryLayer_CallBack(text, status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 '%>
	if (status == "success") {
		<%' レイヤーを表示 '%>
		afShowLayer("idUploadHistoryLayer");
		var xReloadShoriId = $("#hidUploadHistoryLayer_ReloadShoriId").val();
		if (xReloadShoriId != "0") {
			<%' 5秒後にリロード '%>
			setTimeout("asOpenPopupUploadHistoryLayer(" + xReloadShoriId + ")", 5000);
		}
	} else {
		<%' ajaxエラー '%>
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		<%'エラー内容を明細部に表示 '%>
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%Else%>
		<%'F12開発者ツールのコンソールにエラー内容を出力 '%>
		if (window.console) {
			window.console.log(text);
		}
		<%End If%>
	}
	<%' ajaxWait画面非表示化 '%>
	afAjaxWaitHide();
}
<%
'************************************************************************
'*  JS関数名    : asDownloadFile
'*  機能概要    : アップロード履歴レイヤでのファイルダウンロード処理
'*  引数        : vShoriId  : 処理ID
'*              : vFileType : ファイル種別(1:バックアップファイル、2:エラーファイル)
'*  備考        : 無し
'*  更新履歴    : Rev 14.2.7   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function asDownloadFile(vShoriId, vFileType) {
	$("#hidUploadHistoryLayer_DownloadFile_ShoriId").val(vShoriId);
	$("#hidUploadHistoryLayer_DownloadFile_FileType").val(vFileType);
	frmUploadHistoryLayer_DownloadFile.submit();
}
// -->
</script>
<%
End Sub
%>
