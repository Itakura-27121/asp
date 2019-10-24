<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
	'業者大分類セレクトボックスを利用
	Call csIncludeGyoshaDaiBunruiSelectHeader_TN("intDaiBunrui", apblnConst_DebugMode)
	'業者中分類セレクトボックスを利用
	Call csIncludeGyoshaChuBunruiSelectHeader_TN("intChuBunrui", apblnConst_DebugMode)
	'業者小分類セレクトボックスを利用
	Call csIncludeGyoshaShoBunruiSelectHeader_TN("intShoBunrui", apblnConst_DebugMode)
	'仕入先発注企業セレクトボックスを利用
	Call csIncludeShiiresakiHacchuKigyoSelectHeader_TN("lngKigyo", apblnConst_DebugMode)
	'仕入先発注店舗セレクトボックスを利用
	Call csIncludeShiiresakiHacchuTenpoSelectHeader_TN("intTenpo", apblnConst_DebugMode)
	'仕入先発注企業検索レイヤーを利用
	Call csIncludeShiiresakiHacchuKigyoSearchHeader_TN(False, apblnConst_DebugMode)
	'仕入先発注店舗検索レイヤーを利用
	Call csIncludeShiiresakiHacchuTenpoSearchHeader_TN(False, apblnConst_DebugMode)
	
	
	'JavaScriptを出力
	Call asCreateJavascriptHtml_InsertRecord_Layer()
%>

<script type="text/javascript">
<!--


<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼'%>

var apKensakuParameter;
var apMeisaiParameter;
var apNouhinbi;
var apObKijunbi;
var apMoment;
var apTimer;

$(function(){
	<%'ParameterObj取得 '%>
	apKensakuParameter = cfCreateParameterObj("frmKensaku");
	apKensakuParameter.addCookieDef("intDisplayCount");
	apKensakuParameter.addCookieDef("intDisplayOrder");
	apMeisaiParameter = cfCreateParameterObj();
	<%'DateObj取得 '%>
	apNouhinbi = cfCreateDateObj("dateNouhinbi", "納品日");
	apObKijunbi = cfCreateDateObj("dateObKijunbi", "基準日");
	<%'基準日は納品日に連動する '%>
	(function() {
		var _tmpFunc = apNouhinbi.setWeekName;
		apNouhinbi.setWeekName = function() {
			_tmpFunc();
			$("#dateObKijunbi_Y").val($("#dateNouhinbi_Y").val());
			$("#dateObKijunbi_M").val($("#dateNouhinbi_M").val());
			$("#dateObKijunbi_D").val($("#dateNouhinbi_D").val());
			apObKijunbi.setWeekName();
		};
	})();
	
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
				
				<%'入力検索条件を検証する '%>
				if (!afValidateInput(xName)) {
					break;
				}
				if ($("#hidMeisaiSearchResult").val() === "0") {
					if (!confirm(MSG_COMF010)) {
						break;
					}
				}
				
				<%'クッキー値保存 '%>
				apKensakuParameter.saveCookie();
				
				<%'検索実行 '%>
				asMeisaiSearch();
				break;
			case "imgCmdUpdate":	<%'『更新』（コマンド） '%>
				<%'一番上にスクロールさせる '%>
				$(window).scrollTop(0);
				
				<%'入力値を検証する '%>
				if (!afValidateInput_MeisaiSearch()) {
					break;
				}
				if (!confirm(MSG_COMF003)) {
					break;
				}
				
				<%'明細更新実行 '%>
				asUpdate_Meisai();
				break;
			case "imgCmdHacchuKakutei":	<%'『発注確定』（コマンド） '%>
				<%'一番上にスクロールさせる '%>
				$(window).scrollTop(0);
				
				<%'入力検索条件を検証する '%>
				if (!afValidateInput(xName)) {
					break;
				}
				if ($("#hidMeisaiSearchResult").val() === "0") {
					if (!confirm(MSG_COMF010)) {
						break;
					}
				}
				
				<%'発注確定・検索実行'%>
				asHacchuKakuteiSearch(0);
				break;
			case "imgCmdKakutei":	<%'『確定』（コマンド） '%>
				<%'一番上にスクロールさせる '%>
				$(window).scrollTop(0);
				
				if (!confirm("発注確定してよろしいですか？")) {
					break;
				}
				
				<%'発注確定実行 '%>
				asHacchuKakuteiExecute();
				break;
			case "imgCmdHacchuKakuteiHistory":	<%'『発注確定履歴』（コマンド） '%>
				<%'一番上にスクロールさせる '%>
				$(window).scrollTop(0);
				
				if ($("#hidMeisaiSearchResult").val() === "0") {
					if (!confirm(MSG_COMF010)) {
						break;
					}
				}
				
				<%'発注確定履歴・検索実行'%>
				asHacchuKakuteiHistory();
				break;
			case "imgAddRow":	<%'『行追加』（ボタン） '%>
				asAddRow();
				break;
			case "imgNouhinbi_Calender":	<%' 『更新日付(From)』（カレンダー） '%>
				apNouhinbi.showCalendar();
				break;
			case "imgObKijunbi_Calender":	<%' 『更新日付(To)』（カレンダー） '%>
				apObKijunbi.showCalendar();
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
	<%'画面遷移リンク '%>
	$(document).on("click", "#idLinkDownload", asMoveDownload);
	<%'発注元伝票番号 '%>
	$("#tdHeadHacchuMotoDenpyoNo").click(asOpenPopupHacchuMotoDenpyoNoListLayer);
	<%'納品日指定区分 '%>
	$("input[name=intNouhinbiKubun]").click(asChangeNouhinbiKubun);
	<%'仕入先コード・指定方法 '%>
	$("input[name=intShiiresakiCodeShiteiMethod]").click(asChangeShiiresakiCodeShiteiMethod);
	<%'食材コード・指定方法 '%>
	$("input[name=intShokuzaiCodeShiteiMethod]").click(asChangeShokuzaiCodeShiteiMethod);
	<%'表示順 '%>
	$("input[name=intDisplayOrder]").click(asChangeDisplayOrder);
	<%'カレンダーの設定 '%>
	$("#dateNouhinbi_Y, #dateNouhinbi_M, #dateNouhinbi_D").change(apNouhinbi.setWeekName);
	$("#dateObKijunbi_Y, #dateObKijunbi_M, #dateObKijunbi_D").change(apObKijunbi.setWeekName);
	<%'削除ボタンのマウスON/OFF'%>
	$(document).on("mouseenter", "#divResult_MeisaiSearch img.imgMeisaiDelete", function(event) {
		$(this).attr("src","<%=P_CON_IMG_BTN_SUB_DELETE_ON%>");
	});
	$(document).on("mouseleave", "#divResult_MeisaiSearch img.imgMeisaiDelete", function(event) {
		$(this).attr("src","<%=P_CON_IMG_BTN_SUB_DELETE_OFF%>");
	});
	
	<%'表示初期化処理 '%>
	asInitialize(false);
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲'%>


<%
'************************************************************************
'*  JS関数名    : asInitialize
'*  機能概要    : 表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
'%>
function asInitialize(vResetFlg) {
	if (vResetFlg) {
		<%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
		frmKensaku.reset();
		<%'キーワードの追加行を削除'%>
		$("#idKeyword li.addedKeyword").remove();
		var xCount = $("#intKeywordCount").val() - 0;
		for (var xIdx = 3; xIdx < xCount; xIdx++) {
			apKensakuParameter.removeFormDef("strKeyword_" + xIdx);
		}
		$("#intKeywordCount").val(3);
	}
	<%'クッキー値の適用 '%>
	$("#intDisplayCount").val(csLoadCookie("intDisplayCount", <% = apintDisplayCount %>));
	$("input[name=intDisplayOrder]").val([csLoadCookie("intDisplayOrder", <% = apintDisplayOrder %>)]);
	<%'表示制御 '%>
	asChangeNouhinbiKubun();
	asChangeShiiresakiCodeShiteiMethod();
	asChangeShokuzaiCodeShiteiMethod();
	asChangeDisplayOrder();
	apNouhinbi.setWeekName();
	apObKijunbi.setWeekName();
	asToggleDivKensaku(true);
	if (!vResetFlg) {
		asStartTimer("<% = cfFormatDateTime(Now) %>");
		<%'コマンドボタンの表示制御 '%>
		$("img[name=imgCmdSearch]").show();
		$("img[name=imgCmdHacchuKakutei]").show();
		$("img[name=imgCmdHacchuKakuteiHistory]").show();
		
		<%'コマンド部の横幅調整 '%>
		csSetCommandWidth();
	}
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput
'*  機能概要    : 入力検索条件を検証する
'*  引数        : vName : 押下コマンド名
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 14.9.18   納品先店舗が空白時の処理追加 by 末永
'************************************************************************
%>
function afValidateInput(vName){
	var $xObj;
	var $xObj2;
	var $xY;
	var $xM;
	var $xD;
	var xMethod;
	var xArray;
	var xTempValue;
	var xIdx;
	<%'企業：必須チェック'%>
	$xObj = $("#lngKigyo");
	if ($xObj.val() === "0") {
		alert("企業を選択してください");
		$xObj.focus();
		return false;
	}
	if (vName != "imgCmdHacchuKakutei") {
	    <%'店舗：必須チェック'%>
	    $xObj = $("#intTenpo");
	    if ($xObj.val() === "0") {
		    alert("店舗を選択してください");
		    $xObj.focus();
		    return false;
	    }
	}
	if (vName === "imgCmdSearch") {
		<%'発注元伝票番号：禁則チェック・半角英数チェック・半角文字数チェック(18) '%>
		$xObj = $("#strHacchuMotoDenpyoNo");
		cfValidateSQL_jQueryObj($xObj);
		if ($xObj.val() !== "") {
			//if ($xObj.val().match(/[^a-zA-Z0-9]/)) {
			//	alert("不正な文字が使用されています");
			//	csFocus($xObj);
			//	return false;
			//}
			if (!cfValidateHankakuLength_jQueryObj($xObj, 18)) {
				return false;
			}
		}
		
		<%'納品日：日付妥当性チェック・過去日付チェック'%>
		<%
		Dim xBaseDate	'4時より前は前日を基準日とする'
		xBaseDate = cfIIf(Hour(Now) < 4, cfFormatDateYMD(DateAdd("d", -1, Now)), cfFormatDateYMD(Now))
		%>
		if ($("input[name=intNouhinbiKubun]:checked").val() === "<%=P_CON_NOUHINBI_KUBUN_SHITEIBI%>") {
			$xY = $("#dateNouhinbi_Y");
			$xM = $("#dateNouhinbi_M");
			$xD = $("#dateNouhinbi_D");
			if ($xY.val() != "" && $xM.val() != "" && $xD.val() != "") {
				if (!cfValidateIsDate_jQueryObj($xY, $xM, $xD)) {
					return false;
				}
				if ($xY.val() + "/" + $xM.val() + "/" + $xD.val() < "<% = xBaseDate %>") {
					alert("納品日に過去日は入力できません。");
					$xY.focus();
					return false;
				}
			}
		}
		
		<%'仕入先コード：食材コードチェック・半角文字数チェック(20)・大小比較チェック '%>
		xMethod = $("#frmKensaku input[name=intShiiresakiCodeShiteiMethod]:checked").val();
		switch(xMethod) {
		case "<% = G_CON_SHITEI_METHOD_RANGE %>":
		case "<% = G_CON_SHITEI_METHOD_VALUE %>":
		case "<% = G_CON_SHITEI_METHOD_PREFIX_SEARCH %>":
			$xObj = $("#strShiiresakiCodeFrom");
			$xObj2 = $("#strShiiresakiCodeTo");
			cfValidateSQL_jQueryObj($xObj);
			if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj, "仕入先コード", true)) {
				return false;
			}
			if (!cfValidateHankakuLength_jQueryObj($xObj, 20)) {
				return false;
			}
			if (xMethod == "<% = G_CON_SHITEI_METHOD_RANGE %>") {
				cfValidateSQL_jQueryObj($xObj2);
				if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj2, "仕入先コード", true)) {
					return false;
				}
				if (!cfValidateHankakuLength_jQueryObj($xObj2, 20)) {
					return false;
				}
				if ($xObj.val() != "" && $xObj2.val() != "") {
					if ($xObj.val() > $xObj2.val()) {
						alert("仕入先コードの範囲指定が誤っています");
						$xObj.focus();
						return false;
					}
				}
			} else {
				$xObj2.val("");
			}
			break;
		case "<% = G_CON_SHITEI_METHOD_MULTIPLE %>":
			$xObj = $("#strShiiresakiCode");
			$xObj2 = $("#strShiiresakiCodeTemp");
			cfValidateSQL_jQueryObj($xObj);
			cfConvertToHankaku_jQueryObj($xObj);
			<%'空白削除・配列に分解・空行削除'%>
			xArray = $xObj.val().replace(/ |　/g, "").split(/\r\n|\r|\n/);
			xArray = _.filter(xArray, function(str) {return (str != "")});
			$xObj.val(xArray.join("\n"));
			for (xIdx in xArray) {
				xTempValue = xArray[xIdx].trim();
				if (xTempValue != "") {
					$xObj2.val(xTempValue);
					if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj2, "仕入先コード", true)) {
						$xObj.focus();
						return false;
					}
					if (!cfValidateHankakuLength_jQueryObj($xObj2, 20)) {
						$xObj.focus();
						return false;
					}
				} else {
					xArray.splice(xIdx, 1);
				}
			}
			if (xArray.length > <% = P_CON_MAX_CODE_MULTIPLE %>) {
				alert("<% = P_CON_MAX_CODE_MULTIPLE %>件まで指定可能です");
				$xObj.focus();
				return false;
			}
			$xObj.val(xArray.join("\n"));
			break;
		}
		
		<%'仕入先名：禁則チェック・全角文字数チェック(50) '%>
		$xObj = $("#strShiiresakiName");
		cfValidateSQL_jQueryObj($xObj);
		if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
			return false;
		}
		
		<%'食材コード：食材コードチェック・半角文字数チェック(20)・大小比較チェック '%>
		xMethod = $("#frmKensaku input[name=intShokuzaiCodeShiteiMethod]:checked").val();
		switch(xMethod) {
		case "<% = G_CON_SHITEI_METHOD_RANGE %>":
		case "<% = G_CON_SHITEI_METHOD_VALUE %>":
		case "<% = G_CON_SHITEI_METHOD_PREFIX_SEARCH %>":
			$xObj = $("#strShokuzaiCodeFrom");
			$xObj2 = $("#strShokuzaiCodeTo");
			cfValidateSQL_jQueryObj($xObj);
			if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj, "食材コード", true)) {
				return false;
			}
			if (!cfValidateHankakuLength_jQueryObj($xObj, 20)) {
				return false;
			}
			if (xMethod == "<% = G_CON_SHITEI_METHOD_RANGE %>") {
				cfValidateSQL_jQueryObj($xObj2);
				if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj2, "食材コード", true)) {
					return false;
				}
				if (!cfValidateHankakuLength_jQueryObj($xObj2, 20)) {
					return false;
				}
				if ($xObj.val() != "" && $xObj2.val() != "") {
					if ($xObj.val() > $xObj2.val()) {
						alert("食材コードの範囲指定が誤っています");
						$xObj.focus();
						return false;
					}
				}
			} else {
				$xObj2.val("");
			}
			break;
		case "<% = G_CON_SHITEI_METHOD_MULTIPLE %>":
			$xObj = $("#strShokuzaiCode");
			$xObj2 = $("#strShokuzaiCodeTemp");
			cfValidateSQL_jQueryObj($xObj);
			cfConvertToHankaku_jQueryObj($xObj);
			<%'空白削除・配列に分解・空行削除'%>
			xArray = $xObj.val().replace(/ |　/g, "").split(/\r\n|\r|\n/);
			xArray = _.filter(xArray, function(str) {return (str != "")});
			$xObj.val(xArray.join("\n"));
			for (xIdx in xArray) {
				xTempValue = xArray[xIdx].trim();
				if (xTempValue != "") {
					$xObj2.val(xTempValue);
					if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj2, "食材コード", true)) {
						$xObj.focus();
						return false;
					}
					if (!cfValidateHankakuLength_jQueryObj($xObj2, 20)) {
						$xObj.focus();
						return false;
					}
				} else {
					xArray.splice(xIdx, 1);
				}
			}
			if (xArray.length > <% = P_CON_MAX_CODE_MULTIPLE %>) {
				alert("<% = P_CON_MAX_CODE_MULTIPLE %>件まで指定可能です");
				$xObj.focus();
				return false;
			}
			$xObj.val(xArray.join("\n"));
			break;
		}
		
		<%'キーワード：禁則チェック・全角文字数チェック(50) '%>
		var xCount = $("#intKeywordCount").val() - 0;
		for (xIdx = 0; xIdx < xCount; xIdx++) {
			$xObj = $("#strKeyword_" + xIdx);
			cfValidateSQL_jQueryObj($xObj);
			if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
				return false;
			}
		}
		
		<%'オーダーブック基準日：日付妥当性チェック'%>
		if ($("input[name=intDisplayOrder]:checked").val() === "<%=P_CON_DISPLAY_ORDER_OB_OUTPUT_SORT%>") {
			$xY = $("#dateObKijunbi_Y");
			$xM = $("#dateObKijunbi_M");
			$xD = $("#dateObKijunbi_D");
			if ($xY.val() != "" && $xM.val() != "" && $xD.val() != "") {
				if (!cfValidateIsDate_jQueryObj($xY, $xM, $xD)) {
					return false;
				}
			}
		}
	}
	
	return true;
}

<%'
'************************************************************************
'*	JS関数名    : asStartTimer
'*	機能概要    : 現在時刻表示の開始
'*	引数        : vCurrentTime : サーバ時間
'*	備考        : 無し
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function asStartTimer(vCurrentTime) {
	if (apTimer) {
		asStopTimer();
	}
	apMoment = moment(vCurrentTime, "YYYY/MM/DD HH:mm:ss");
	$("#idTitle_CurrentTime_Detail").text(apMoment.format("HH:mm"));
	$("#idTitle_CurrentTime").show();
	apTimer = setInterval(function(){
		apMoment = apMoment.add("seconds", 1);
		$("#idTitle_CurrentTime_Detail").text(apMoment.format("HH:mm"));
	} , 1000);
}
<%'
'************************************************************************
'*	JS関数名    : asStopTimer
'*	機能概要    : 現在時刻表示の終了
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function asStopTimer() {
	clearInterval(apTimer);
	$("#idTitle_CurrentTime_Detail").val("");
	$("#idTitle_CurrentTime").hide();
	apTimer = null;
}
<%'
'************************************************************************
'*	JS関数名    : asChangeKensakuDisplay
'*	機能概要    : 検索条件入力部の表示切替
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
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
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function asToggleDivKensaku(vFlg) {
	$("#divKensaku").toggle(vFlg);
	<%'画像を変更 '%>
	if (vFlg) {
		$("#idSearchLayer").attr("title","検索条件を閉じる")
						   .attr("alt","検索条件を閉じる")
						   .attr("src","<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TN%>");
						   
	} else {
		$("#idSearchLayer").attr("title","検索条件を開く")
						   .attr("alt","検索条件を開く")
						   .attr("src","<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TN%>");
	}
}
<%'
'************************************************************************
'*  JS関数名    : asChangeNouhinbiKubun
'*  機能概要    : 納品日指定区分の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function asChangeNouhinbiKubun() {
	switch ($("input[name=intNouhinbiKubun]:checked").val()) {
	case "<%=P_CON_NOUHINBI_KUBUN_SHITEIBI%>":
		$("#dateNouhinbi_Y").prop("disabled", false);
		$("#dateNouhinbi_M").prop("disabled", false);
		$("#dateNouhinbi_D").prop("disabled", false);
		$("#imgNouhinbi_Calender_Disabled").hide();
		$("#imgNouhinbi_Calender").show();
		break;
	case "<%=P_CON_NOUHINBI_KUBUN_CHOKKIN%>":
		$("#dateNouhinbi_Y").prop("disabled", true);
		$("#dateNouhinbi_M").prop("disabled", true);
		$("#dateNouhinbi_D").prop("disabled", true);
		$("#imgNouhinbi_Calender_Disabled").show();
		$("#imgNouhinbi_Calender").hide();
		break;
	}
}
<%'
'************************************************************************
'*  JS関数名    : asChangeShiiresakiCodeShiteiMethod
'*  機能概要    : 仕入先コード・指定方法の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function asChangeShiiresakiCodeShiteiMethod() {
	var xShiiresakiCodeShiteiMethod = $("input[name=intShiiresakiCodeShiteiMethod]:checked").val();
	switch (xShiiresakiCodeShiteiMethod) {
	case "<%=G_CON_SHITEI_METHOD_VALUE%>":
	case "<%=G_CON_SHITEI_METHOD_PREFIX_SEARCH%>":
		//値指定 or 前方一致
		$("#strShiiresakiCodeFrom").prop("disabled", false).removeClass("txtDisabled");
		$("#strShiiresakiCodeTo").prop("disabled", true).addClass("txtDisabled");
		$("#strShiiresakiCode").prop("disabled", true).addClass("txtDisabled");
		$("#idShiiresakiCodeTextArea").hide();
		$("#idShiiresakiCodeText").show();
		break;
	case "<%=G_CON_SHITEI_METHOD_MULTIPLE%>":
		//複数指定
		$("#strShiiresakiCodeFrom").prop("disabled", true).addClass("txtDisabled");
		$("#strShiiresakiCodeTo").prop("disabled", true).addClass("txtDisabled");
		$("#strShiiresakiCode").prop("disabled", false).removeClass("txtDisabled");
		$("#idShiiresakiCodeText").hide();
		$("#idShiiresakiCodeTextArea").show();
		break;
	case "<%=G_CON_SHITEI_METHOD_RANGE%>":
		//範囲指定
		$("#strShiiresakiCodeFrom").prop("disabled", false).removeClass("txtDisabled");
		$("#strShiiresakiCodeTo").prop("disabled", false).removeClass("txtDisabled");
		$("#strShiiresakiCode").prop("disabled", true).addClass("txtDisabled");
		$("#idShiiresakiCodeTextArea").hide();
		$("#idShiiresakiCodeText").show();
		break;
	}
}

<%
'************************************************************************
'*  JS関数名    : asChangeShokuzaiCodeShiteiMethod
'*  機能概要    : 食材コード・指定方法の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 15.4.23   No.14_048 国分受発注４次 食材コード指定順への対応 by 藤本
'************************************************************************
'%>
function asChangeShokuzaiCodeShiteiMethod() {
	var xShokuzaiCodeShiteiMethod = $("input[name=intShokuzaiCodeShiteiMethod]:checked").val();
	switch (xShokuzaiCodeShiteiMethod) {
	case "<%=G_CON_SHITEI_METHOD_VALUE%>":
	case "<%=G_CON_SHITEI_METHOD_PREFIX_SEARCH%>":
		//値指定 or 前方一致
		$("#strShokuzaiCodeFrom").prop("disabled", false).removeClass("txtDisabled");
		$("#strShokuzaiCodeTo").prop("disabled", true).addClass("txtDisabled");
		$("#strShokuzaiCode").prop("disabled", true).addClass("txtDisabled");
		$("#idShokuzaiCodeTextArea").hide();
		$("#idShokuzaiCodeText").show();
		asSwitchShokuzaiShiteiJunDisable(true);
		break;
	case "<%=G_CON_SHITEI_METHOD_MULTIPLE%>":
		//複数指定
		$("#strShokuzaiCodeFrom").prop("disabled", true).addClass("txtDisabled");
		$("#strShokuzaiCodeTo").prop("disabled", true).addClass("txtDisabled");
		$("#strShokuzaiCode").prop("disabled", false).removeClass("txtDisabled");
		$("#idShokuzaiCodeText").hide();
		$("#idShokuzaiCodeTextArea").show();
		asSwitchShokuzaiShiteiJunDisable(false);
		break;
	case "<%=G_CON_SHITEI_METHOD_RANGE%>":
		//範囲指定
		$("#strShokuzaiCodeFrom").prop("disabled", false).removeClass("txtDisabled");
		$("#strShokuzaiCodeTo").prop("disabled", false).removeClass("txtDisabled");
		$("#strShokuzaiCode").prop("disabled", true).addClass("txtDisabled");
		$("#idShokuzaiCodeTextArea").hide();
		$("#idShokuzaiCodeText").show();
		asSwitchShokuzaiShiteiJunDisable(true);
		break;
	}
}

<%
'************************************************************************
'*  JS関数名    : asSwitchShokuzaiShiteiJunDisable
'*  機能概要    : 表示順のラジオボタン"食材コード指定順"の活性/非活性制御を行う
'*  引数        : true : Disable(非活性)にする   false : Disable解除(活性化)
'*  備考        : 無し
'*  更新履歴    : Rev 15.4.23  新規作成 by 藤本
'************************************************************************
'%>
function asSwitchShokuzaiShiteiJunDisable(vDisableFlg) {
	$("#intDisplayOrder_<%=P_CON_DISPLAY_ORDER_SHOKUZAI_CODE_SHITEI%>").prop("disabled",vDisableFlg);
	if( vDisableFlg == true && $("input[name=intDisplayOrder]:checked").val() == "<%=P_CON_DISPLAY_ORDER_SHOKUZAI_CODE_SHITEI%>" ){
		$("input[name=intDisplayOrder]").val(['<%=P_CON_DISPLAY_ORDER_OB_OUTPUT_SORT%>']);
		asChangeDisplayOrder();
	}
}

<%'
'************************************************************************
'*  JS関数名    : asChangeDisplayOrder
'*  機能概要    : 表示順の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function asChangeDisplayOrder() {
	switch ($("input[name=intDisplayOrder]:checked").val()) {
	case "<%=P_CON_DISPLAY_ORDER_OB_OUTPUT_SORT%>":
		$("input[name=intOrderbookKubun]").prop("disabled", true)
										  .val(["<%=P_CON_ORDERBOOK_KUBUN_INCLUDE%>"]);
		$("#dateObKijunbi_Y").prop("disabled", false);
		$("#dateObKijunbi_M").prop("disabled", false);
		$("#dateObKijunbi_D").prop("disabled", false);
		$("#imgObKijunbi_Calender_Disabled").hide();
		$("#imgObKijunbi_Calender").show();
		break;
	default:
		$("input[name=intOrderbookKubun]").prop("disabled", false);
		$("#dateObKijunbi_Y").prop("disabled", true);
		$("#dateObKijunbi_M").prop("disabled", true);
		$("#dateObKijunbi_D").prop("disabled", true);
		$("#imgObKijunbi_Calender_Disabled").show();
		$("#imgObKijunbi_Calender").hide();
		break;
	}
}

<%
'************************************************************************
'*  JS関数名    : asAddRow
'*  機能概要    : 行追加処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
'%>
function asAddRow() {
	var xCount = $("#intKeywordCount").val() - 0;
	var $xClone = $("#idKeywordBase li").clone();
	$xClone.find("input").attr("id","strKeyword_" + xCount);
	$xClone.appendTo("#idKeyword");
	apKensakuParameter.addFormDefById("strKeyword_" + xCount);
	$("#intKeywordCount").val(xCount + 1);
}

<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function asMeisaiSearch() {
	<%' タイトル部クリア '%>
	$("#idTitle_LastUpdateDate_Detail").val("");
	$("#idTitle_LastUpdateDate").hide();
	<%' 明細Div・コマンドボタンを非表示 '%>
	$("#divMeisai").hide();
	$("img[name=imgCmdUpdate]").hide();
	$("img[name=imgCmdKakutei]").hide();
	<%' ajaxWait画像を表示 '%>
	afAjaxWaitShow();
	<%'パラメータ取得 '%>
	var xCount = $("#intKeywordCount").val() - 0;
	for (var xIdx = 3; xIdx < xCount; xIdx++) {
		apMeisaiParameter.addFormDefById("strKeyword_" + xIdx);
	}
	var xDataMap = apKensakuParameter.getDataMap();
	xDataMap["apTableMeisaiSearchHeight"] = afGetTableMeisaiSearchHeight();
	asDebugShowMap(xDataMap, "asMeisaiSearch")
	<%' 明細Divをクリア '%>
	$("#divMeisai").html("");
	$("#divDownload").html("");
	<%' Ajax実行 '%>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divMeisai").load
		(  "../tnf000/meisai_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiSearch_CallBack(text, status);}
		);
}
function asMeisaiSearch_CallBack(text, status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 '%>
	if (status === "success") {
		var xMeisaiSearchResult = $("#hidMeisaiSearchResult").val() - 0;
		switch (xMeisaiSearchResult) {
		case <% = G_CON_RESULT_CODE_SUCCESSFUL %>:
		case <% = G_CON_RESULT_CODE_NO_DATA %>:
			<%' タイトル部表示 '%>
			asStartTimer($("#hidCurrentTime").val());
			var xLastUpdateDate = $("#hidLastUpdateDate").val();
			$("#idTitle_LastUpdateDate_Detail").text(xLastUpdateDate);
			$("#idTitle_LastUpdateDate").toggle(xLastUpdateDate !== "");
			<%'明細Div・コマンドボタンを表示 '%>
			$("#divMeisai").show();
			if (xMeisaiSearchResult == 0) {
				$("img[name=imgCmdUpdate]").show();
			}
			<%' 食材コード無し行追加レイヤー内、納品先項目タイトルの更新 '%>
			$("#tdNouhinsaki").html($("#strNouhinsaki").val());
			<%'明細ParameterObjの初期化 '%>
			asConsoleLog("明細ParameterObjの初期化");
			apMeisaiParameter.initialize();
			apMeisaiParameter.addFormDefById("intCurrentPage");
			apMeisaiParameter.addFormDefById("intMeisaiDisplayCount");
			apMeisaiParameter.addFormDefById("strWorkCreateDate");
			apMeisaiParameter.addFormDefById("lngRecordCnt");
			apMeisaiParameter.addFormDefById("hidCurrentPage");
			apMeisaiParameter.addFormDefById("hidMaxPage");
			apMeisaiParameter.addFormDefById("hidKigyo");
			apMeisaiParameter.addFormDefById("hidTenpo");
			apMeisaiParameter.addFormDefById("hidHacchuMotoDenpyoNo");
			apMeisaiParameter.addFormDefById("hidNouhinbiKubun");
			apMeisaiParameter.addFormDefById("hidNouhinbi");
			apMeisaiParameter.addFormDefById("hidDisplayOrder");
			apMeisaiParameter.addFormDefById("blnIsHoliday");
			apMeisaiParameter.addFormDefById("strSourceId");
			apMeisaiParameter.addFormDefById("strNouhinsaki");
			apMeisaiParameter.addFormDefById("hidShokuzaiCodeShiteiCsv");
			apMeisaiParameter.addFormDefById("hidShokuzaiCodeKubun");
			var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
			for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
				apMeisaiParameter.addFormDefById("lngMotoShiiresaki_" + xIdx);
				apMeisaiParameter.addFormDefById("strShokuzaiCode_" + xIdx);
				apMeisaiParameter.addFormDefById("strShokuzaiName_" + xIdx);
				apMeisaiParameter.addFormDefById("lngSakiShiiresaki_" + xIdx);
				apMeisaiParameter.addFormDefById("curHacchuAmount_" + xIdx);
				apMeisaiParameter.addFormDefById("intTaniKubun_" + xIdx);
				apMeisaiParameter.addFormDefById("intChokuKuraKubun_" + xIdx);
			}
			asConsoleLog("明細ParameterObjの初期化完了");
			break;
		case <% = P_CON_RESULT_CODE_REQUIRE_DENPYONO %>:
			afShowMessage("選択された納品先は『発注元伝票番号』の入力が必須です");
			break;
		case <% = P_CON_RESULT_CODE_SHIME_SUMI_DENPYONO %>:
			afShowMessage("入力された『発注元伝票番号』は既に締が行われています");
			break;
		default:
			<%' エラー '%>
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
		<%End If%>
		<%'F12開発者ツールのコンソールにエラー内容を出力 '%>
		if (window.console) {
			window.console.log(text);
		}
	}
	<%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
	asToggleDivKensaku(false);
	afAjaxWaitHide();
}
<%
'************************************************************************
'*  JS関数名    : afValidateInput_MeisaiSearch
'*  機能概要    : 入力検索条件を検証する(明細表示部)
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function afValidateInput_MeisaiSearch() {
	var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
	var $xObj;
	for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
		<%'発注数量：数値チェック(5,0)・正数チェック '%>
		$xObj = $("#curHacchuAmount_" + xIdx);
		if (!cfValidateIsNumeric2_jQueryObj($xObj, 5, 0)) {
			return false;
		}
		if (!cfValidateMinus_jQueryObj($xObj)) {
			return false;
		}
	}
	return true;
}
<%
'************************************************************************
'*  JS関数名    : afGetTableMeisaiSearchHeight
'*  機能概要    : 明細テーブル高さを計算して取得する
'*  引数        : 無し
'*  戻り値      : 明細テーブル高さ
'*  備考        : 無し
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function afGetTableMeisaiSearchHeight() {
	var xHeight = $(window).height() - <% = P_CON_TABLE_MEISAI_SEARCH_HEIGHT_OFFSET %>;
	if (xHeight < <% = P_CON_TABLE_MEISAI_SEARCH_HEIGHT_MIN %>) {
		xHeight = <% = P_CON_TABLE_MEISAI_SEARCH_HEIGHT_MIN %>;
	}
	return xHeight + "px";
}
<%'
'************************************************************************
'*	JS関数名    : asReDisplay_MeisaiSearch
'*	機能概要    : 明細再表示処理（明細表示部）
'*	引数        : vObj : イベント発生元オブジェクト
'*	備考        : 無し
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'*  更新履歴    : Rev 14.9.18   No.14_024 国分(受発注) 発注有データのみの表示機能追加 by 末永
'************************************************************************
%>
function asReDisplay_MeisaiSearch(vObj) {
    var xOrderFlg = 0;
    <%'発注データ有のチェックボックスの状態を保存 '%>
    if ($("#idOrder_ExistsOnly").val() == 1) {
	    xOrderFlg = 1;
	}
	<%'入力値を検証する '%>
	if (!afValidateInput_MeisaiSearch()) {
		return;
	}
	if (vObj != undefined) {
		$("#strSourceId").val(vObj.id);
		switch (vObj.id) {
		case "imgPagePrev2_MeisaiSearch":	<%'先頭ページに戻る'%>
			$("#hidCurrentPage").val(1);
			break;
		case "imgPagePrev_MeisaiSearch":	<%'前ページに戻る'%>
			$("#hidCurrentPage").val($("#intCurrentPage").val() - 1);
			break;
		case "intCurrentPage":				<%'指定ページへ移動'%>
			$("#hidCurrentPage").val($("#intCurrentPage").val());
			break;
		case "imgPageNext_MeisaiSearch":	<%'次ページに進む'%>
			$("#hidCurrentPage").val($("#intCurrentPage").val() - 0 + 1);
			break;
		case "imgPageNext2_MeisaiSearch":	<%'最終ページに進む'%>
			$("#hidCurrentPage").val($("#hidMaxPage").val());
			break;
		case "intMeisaiDisplayCount":		<%'表示件数変更'%>
			$("#hidCurrentPage").val(1);
			break;
		case "idInsertRecordLayer":			<%'食材コード無し行追加'%>
			$("#hidCurrentPage").val(1);
			break;
		case "idOrder_ExistsOnly":          <%'発注有りのみの表示か否か'%>
			$("#hidCurrentPage").val(1);
			if (vObj.value == 0) {
			    xOrderFlg = 1;
			} else {
			    xOrderFlg = 0;
			}
			break;
		}
	}
	<%' 明細Div・コマンドボタンを非表示 '%>
	$("#divMeisai").hide();
	$("img[name=imgCmdUpdate]").hide();
	$("img[name=imgCmdKakutei]").hide();
	<%' ajaxWait画像を表示 '%>
	asConsoleLog("ajaxWait画像を表示");
	afAjaxWaitShow()
	<%' パラメータ取得 '%>
	<%'apMeisaiParameterの初期化(パラメータ項目設定)は、asMeisaiSearch_CallBack内で実施。'%>
	asConsoleLog("パラメータ取得");
	var xDataMap = apMeisaiParameter.getDataMap();
	xDataMap["intDisplayCount"] = xDataMap["intMeisaiDisplayCount"];
	xDataMap["intCurrentPage"] = xDataMap["hidCurrentPage"];
	xDataMap["lngKigyo"] = xDataMap["hidKigyo"];
	xDataMap["intTenpo"] = xDataMap["hidTenpo"];
	xDataMap["strHacchuMotoDenpyoNo"] = xDataMap["hidHacchuMotoDenpyoNo"];
	xDataMap["intNouhinbiKubun"] = xDataMap["hidNouhinbiKubun"];
	xDataMap["dateNouhinbi"] = xDataMap["hidNouhinbi"];
	xDataMap["intDisplayOrder"] = xDataMap["hidDisplayOrder"];
	xDataMap["apTableMeisaiSearchHeight"] = afGetTableMeisaiSearchHeight();
	xDataMap["intOrderExistsOnly"] = xOrderFlg;
	asConsoleLog("パラメータ取得完了");
	asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch");
	<%' 明細Divをクリア '%>
	asConsoleLog("明細Divをクリア");
	$("#divMeisai").html("");
	<%' Ajax実行 '%>
	asConsoleLog("Ajax実行");
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divMeisai").load
		(  "../tnf000/meisai_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiSearch_CallBack(text, status);}
		);
}

<%'
'************************************************************************
'*  JS関数名    : asDelete_MeisaiSearch
'*  機能概要    : 明細の削除ボタン押下時処理(ajax)
'*  引数        : vIdx : 行INDEX
'*  備考        : 無し
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function asDelete_MeisaiSearch(vIdx) {
	<%'入力値を検証する '%>
	if (!afValidateInput_MeisaiSearch()) {
		return;
	}
	if ($("#curHacchuAmount_" + vIdx).val() - 0 != 0) {
		if (!confirm("発注数量が入力されていますが削除してよろしいですか？")) {
			return;
		}
	}
	<%' 明細Div・コマンドボタンを非表示 '%>
	$("#divMeisai").hide();
	$("img[name=imgCmdUpdate]").hide();
	$("img[name=imgCmdKakutei]").hide();
	<%' ajaxWait画像を表示 '%>
	afAjaxWaitShow();
	<%' パラメータ取得（asReDisplay_MeisaiSearchに準じるが1ページ目へ遷移） '%>
	var xDataMap = apMeisaiParameter.getDataMap();
	xDataMap["strSourceId"] = "imgDelete_MeisaiSearch";
	xDataMap["intIndex"] = vIdx;
	xDataMap["intDisplayCount"] = xDataMap["intMeisaiDisplayCount"];
	xDataMap["intCurrentPage"] = 1;
	xDataMap["lngKigyo"] = xDataMap["hidKigyo"];
	xDataMap["intTenpo"] = xDataMap["hidTenpo"];
	xDataMap["strHacchuMotoDenpyoNo"] = xDataMap["hidHacchuMotoDenpyoNo"];
	xDataMap["intNouhinbiKubun"] = xDataMap["hidNouhinbiKubun"];
	xDataMap["dateNouhinbi"] = xDataMap["hidNouhinbi"];
	xDataMap["intDisplayOrder"] = xDataMap["hidDisplayOrder"];
	xDataMap["apTableMeisaiSearchHeight"] = afGetTableMeisaiSearchHeight();
	asDebugShowMap(xDataMap, "asDelete_MeisaiSearch")
	<%' 明細Divをクリア '%>
	$("#divMeisai").html("");
	<%' Ajax実行 '%>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divMeisai").load
		(  "../tnf000/meisai_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiSearch_CallBack(text, status);}
		);
}

<%'
'************************************************************************
'*  JS関数名    : asUpdate_Meisai
'*  機能概要    : 明細更新処理（明細表示部）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function asUpdate_Meisai() {
	<%' 明細Div・コマンドボタンを非表示 '%>
	$("#divMeisai").hide();
	$("img[name=imgCmdUpdate]").hide();
	$("img[name=imgCmdKakutei]").hide();
	<%' ajaxWait画像を表示 '%>
	asConsoleLog("ajaxWait画像を表示");
	afAjaxWaitShow()
	<%' パラメータ取得 '%>
	asConsoleLog("パラメータ取得");
	var xDataMap = apMeisaiParameter.getDataMap();
	xDataMap["lngKigyo"] = xDataMap["hidKigyo"];
	xDataMap["intTenpo"] = xDataMap["hidTenpo"];
	xDataMap["strHacchuMotoDenpyoNo"] = xDataMap["hidHacchuMotoDenpyoNo"];
	asConsoleLog("パラメータ取得完了");
	asDebugShowMap(xDataMap, "asUpdate_Meisai");
	<%' 明細Divをクリア '%>
	asConsoleLog("明細Divをクリア");
	$("#divMeisai").html("");
	asConsoleLog("Ajax実行");
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divMeisai").load
		(  "../tnf000/meisai_ajax_update.asp"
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
		    apMeisaiParameter = cfCreateParameterObj();
			var xResult = $.parseJSON(text);
			afShowMessage(xResult.strResultMessage);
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
		<%End If%>
		<%'F12開発者ツールのコンソールにエラー内容を出力 '%>
		if (window.console) {
			window.console.log(text);
		}
	}
	<%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
	asToggleDivKensaku(false);
	afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asMoveDownload
'*  機能概要    : 画面遷移リンク
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function asMoveDownload() {
	frmMoveDownload.submit();
}
<%'
'************************************************************************
'*  JS関数名    : asOpenPopupHacchuMotoDenpyoNoListLayer
'*  機能概要    : 発注元伝票番号表示レイヤー表示(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function asOpenPopupHacchuMotoDenpyoNoListLayer() {
	<%'入力検索条件を検証する '%>
	if (!afValidateInput("asOpenPopupHacchuMotoDenpyoNoListLayer")) {
		return;
	}
	<%' 発注元伝票番号表示レイヤーを非表示 '%>
	$("#idHacchuMotoDenpyoNoListLayer").hide();
	<%' ajaxWait画像を表示 '%>
	afAjaxWaitShow()
	<%'パラメータ取得 '%>
	var xDataMap = apKensakuParameter.getDataMap();
	asDebugShowMap(xDataMap, "asOpenPopupHacchuMotoDenpyoNoListLayer")
	<%' レイヤ明細Divをクリア '%>
	$("#idHacchuMotoDenpyoNoListLayerMeisai").html("");
	<%' Ajax実行 '%>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#idHacchuMotoDenpyoNoListLayerMeisai").load
		(  "../tnf000/hacchuMotoDenpyoNoList_layer_ajax.asp"
		  , xDataMap
		  , function(text, status) {asOpenPopupHacchuMotoDenpyoNoListLayer_CallBack(text, status);}
		);

}
function asOpenPopupHacchuMotoDenpyoNoListLayer_CallBack(text, status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 '%>
	if (status === "success") {
		<%' レイヤーを表示 '%>
		afShowLayer("idHacchuMotoDenpyoNoListLayer");
	} else {
		<%' ajaxエラー '%>
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		<%'エラー内容を明細部に表示 '%>
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%End If%>
		<%'F12開発者ツールのコンソールにエラー内容を出力 '%>
		if (window.console) {
			window.console.log(text);
		}
	}
	<%' ajaxWait画面非表示化 '%>
	afAjaxWaitHide();
}
<%
'************************************************************************
'*  JS関数名    : asSetHacchuMotoDenpyoNoFromLayer
'*  機能概要    : 発注元伝票番号設定処理
'*  引数        : vDenpyoNo : 発注元伝票番号
'*  引数        : vNouhinbi : 納品日
'*  備考        : 無し
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function asSetHacchuMotoDenpyoNoFromLayer(vDenpyoNo, vNouhinbi) {
	var xMoment = moment(vNouhinbi, "YYYY/MM/DD");
	$("#strHacchuMotoDenpyoNo").val(vDenpyoNo);
	$("input[name=intNouhinbiKubun]").val([<% = P_CON_NOUHINBI_KUBUN_SHITEIBI %>]);
	$("#dateNouhinbi_Y").val(xMoment.format("YYYY"));
	$("#dateNouhinbi_M").val(xMoment.format("MM"));
	$("#dateNouhinbi_D").val(xMoment.format("DD"));
	asChangeNouhinbiKubun();
	apNouhinbi.setWeekName();
	cfClosePopup();
}
<%'
'************************************************************************
'*  JS関数名    : asOpenPopupInsertRecordLayer
'*  機能概要    : 食材コード無し行追加レイヤー表示(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 15.4.23  No.14_048 国分受発注４次 Ajax処理を削除 by 藤本
'************************************************************************
%>
function asOpenPopupInsertRecordLayer() {
	<%'入力値を検証する '%>
	if (!afValidateInput_MeisaiSearch()) {
		return;
	}
	<%' 食材コード無し行追加レイヤーを非表示 '%>
	$("#idInsertRecordLayer").hide();
	
	<%' 食材コード無し行追加レイヤのリセット処理 '%>
	frmInsertRecord.reset();
	apInsertParameter.initialize();
	cfExecuteTextSearch_strHacchuSakiShiiresakiText_InsertRecord();
	$("#idMessageBlock_InsertRecord").hide();
	$("#divInsertRecord").show();
	
	<%' 行追加している行が以前の分で残っている場合は行削除(初期表示行は1行のみ) '%>
	$(".InsertRecord_CloneRow").remove();
	$("#intRecordCount_InsertRecord").val("1");
	
	<%' 食材コード無し行追加レイヤーを表示 '%>
	afShowLayer("idInsertRecordLayer");
}

<%'
'************************************************************************
'*  JS関数名    : asOpenPopupInputBikouLayer
'*  機能概要    : 発注書備考入力レイヤー表示(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function asOpenPopupInputBikouLayer() {
	<%' 発注書備考入力レイヤーを非表示 '%>
	$("#idInputBikouLayer").hide();
	<%' ajaxWait画像を表示 '%>
	afAjaxWaitShow()
	<%'パラメータ取得 '%>
	var xDataMap = apMeisaiParameter.getDataMap();
	xDataMap["lngKigyo"] = xDataMap["hidKigyo"];
	xDataMap["intTenpo"] = xDataMap["hidTenpo"];
	xDataMap["strHacchuMotoDenpyoNo"] = xDataMap["hidHacchuMotoDenpyoNo"];
	asDebugShowMap(xDataMap, "asOpenPopupInputBikouLayer")
	<%' レイヤ明細Divをクリア '%>
	$("#idInputBikouLayerMeisai").html("");
	<%' Ajax実行 '%>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#idInputBikouLayerMeisai").load
		(  "../tnf000/inputBikou_layer_ajax.asp"
		  , xDataMap
		  , function(text, status) {asOpenPopupInputBikouLayer_CallBack(text, status);}
		);
}
function asOpenPopupInputBikouLayer_CallBack(text, status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 '%>
	if (status === "success") {
		<%' レイヤーを表示 '%>
		afShowLayer("idInputBikouLayer");
	} else {
		<%' ajaxエラー '%>
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		<%'エラー内容を明細部に表示 '%>
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%End If%>
		<%'F12開発者ツールのコンソールにエラー内容を出力 '%>
		if (window.console) {
			window.console.log(text);
		}
	}
	<%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
	asToggleDivKensaku(false);
	afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asOpenPopupDisplayAmountOrderedLayer
'*  機能概要    : 発注済数量表示レイヤー表示(ajax)
'*  引数        : vIdx : 行INDEX
'*  備考        : 無し
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function asOpenPopupDisplayAmountOrderedLayer(vIdx) {
	<%' 発注済数量表示レイヤーを非表示 '%>
	$("#idDisplayAmountOrderedLayer").hide();
	<%' ajaxWait画像を表示 '%>
	afAjaxWaitShow()
	<%'パラメータ取得 '%>
	var xDataMap = cfCreateParameterObj("idMeisaiRecord_" + vIdx).getDataMap();
	xDataMap["strWorkCreateDate"] = $("#strWorkCreateDate").val();
	xDataMap["lngKigyo"] = $("#hidKigyo").val();
	xDataMap["intTenpo"] = $("#hidTenpo").val();
	xDataMap["strHacchuMotoDenpyoNo"] = $("#hidHacchuMotoDenpyoNo").val();
	xDataMap["intIndex"] = vIdx;
	xDataMap["strNouhinsaki"] = afAjaxSearch_EscapeSJIS($("#strNouhinsaki").val());
	asDebugShowMap(xDataMap, "asOpenPopupDisplayAmountOrderedLayer")
	<%' レイヤ明細Divをクリア '%>
	$("#idDisplayAmountOrderedLayerMeisai").html("");
	<%' Ajax実行 '%>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#idDisplayAmountOrderedLayerMeisai").load
		(  "../tnf000/displayAmountOrdered_layer_ajax.asp"
		  , xDataMap
		  , function(text, status) {asOpenPopupDisplayAmountOrderedLayer_CallBack(text, status);}
		);
}
function asOpenPopupDisplayAmountOrderedLayer_CallBack(text, status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 '%>
	if (status === "success") {
		<%' レイヤーを表示 '%>
		afShowLayer("idDisplayAmountOrderedLayer");
	} else {
		<%' ajaxエラー '%>
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		<%'エラー内容を明細部に表示 '%>
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%End If%>
		<%'F12開発者ツールのコンソールにエラー内容を出力 '%>
		if (window.console) {
			window.console.log(text);
		}
	}
	<%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
	asToggleDivKensaku(false);
	afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asHacchuKakuteiSearch
'*  機能概要    : 発注確定・検索実行(ajax)
'*  引数        : vUpdateFlg:納品日変更後の呼び出しか否か(True:1 False:0)
'*  備考        : 無し
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function asHacchuKakuteiSearch(vUpdateFlg) {
	<%' タイトル部クリア '%>
	$("#idTitle_LastUpdateDate_Detail").val("");
	$("#idTitle_LastUpdateDate").hide();
	<%' 明細Div・コマンドボタンを非表示 '%>
	$("#divMeisai").hide();
	$("img[name=imgCmdUpdate]").hide();
	$("img[name=imgCmdKakutei]").hide();
	<%' ajaxWait画像を表示 '%>
	afAjaxWaitShow();
	<%'パラメータ取得 '%>
	var xDataMap = apKensakuParameter.getDataMap();
    if (vUpdateFlg == 1) {
        xDataMap["intDisplayCount"] = $("#intMeisaiDisplayCount").val();
	}
	asDebugShowMap(xDataMap, "asHacchuKakuteiSearch")
	<%' 明細Divをクリア '%>
	$("#divMeisai").html("");
	$("#divDownload").html("");
	<%' Ajax実行 '%>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divMeisai").load
		(  "../tnf000/hacchuKakutei_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asHacchuKakuteiSearch_CallBack(text, status);}
		);
}
function asHacchuKakuteiSearch_CallBack(text, status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 '%>
	if (status === "success") {
		var xKakuteiSearchResult = $("#hidMeisaiSearchResult").val() - 0;
		switch (xKakuteiSearchResult) {
		case 0:
		case 1:
			asStartTimer($("#hidCurrentTime").val());
			<%'明細Div・コマンドボタンを表示 '%>
			$("#divMeisai").show();
			if (xKakuteiSearchResult == 0) {
				$("img[name=imgCmdKakutei]").show();
			}
			<%'明細ParameterObjの初期化 '%>
			asConsoleLog("明細ParameterObjの初期化");
			apMeisaiParameter.initialize();
			apMeisaiParameter.addFormDefById("intCurrentPage");
			apMeisaiParameter.addFormDefById("intMeisaiDisplayCount");
			apMeisaiParameter.addFormDefById("strWorkCreateDate");
			apMeisaiParameter.addFormDefById("lngRecordCnt");
			apMeisaiParameter.addFormDefById("hidCurrentPage");
			apMeisaiParameter.addFormDefById("hidMaxPage");
			apMeisaiParameter.addFormDefById("hidKigyo");
			apMeisaiParameter.addFormDefById("hidTenpo");
			apMeisaiParameter.addFormDefById("strChokkinHacchuShimeTime");
			apMeisaiParameter.addFormDefById("strChokkinHacchuShimeDate");	
			apMeisaiParameter.addFormDefById("strChokkinHacchuShimeWeek");
			apMeisaiParameter.addFormDefById("strSourceId");
			var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
			for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
				apMeisaiParameter.addFormDefById("lngSakiShiiresaki_" + xIdx);
				apMeisaiParameter.addFormDefById("strSakiShiiresakiName_" + xIdx);
				apMeisaiParameter.addFormDefById("strHacchuMotoDenpyoNo_" + xIdx);
				apMeisaiParameter.addFormDefById("strNouhinbi_" + xIdx);
				apMeisaiParameter.addFormDefById("intNouhinsakiTenpoCd_" + xIdx);
				apMeisaiParameter.addFormDefById("strNouhinsakiName_" + xIdx);
				apMeisaiParameter.addFormDefById("blnKakuteiFlg_" + xIdx);
			}
			asConsoleLog("明細ParameterObjの初期化完了");
			break;
		default:
			<%' エラー '%>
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
		<%End If%>
		<%'F12開発者ツールのコンソールにエラー内容を出力 '%>
		if (window.console) {
			window.console.log(text);
		}
	}
	<%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
	asToggleDivKensaku(false);
	afAjaxWaitHide();
}

<%'
'************************************************************************
'*	JS関数名    : asReDisplay_HacchuKakuteiSearch
'*	機能概要    : 明細再表示処理（明細表示部）
'*	引数        : vObj : イベント発生元オブジェクト
'*	備考        : 無し
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function asReDisplay_HacchuKakuteiSearch(vObj) {
	if (vObj != undefined) {
		$("#strSourceId").val(vObj.id);
		switch (vObj.id) {
		case "imgPagePrev2_HacchuKakuteiSearch":	<%'先頭ページに戻る'%>
			$("#hidCurrentPage").val(1);
			break;
		case "imgPagePrev_HacchuKakuteiSearch":	<%'前ページに戻る'%>
			$("#hidCurrentPage").val($("#intCurrentPage").val() - 1);
			break;
		case "intCurrentPage":				<%'指定ページへ移動'%>
			$("#hidCurrentPage").val($("#intCurrentPage").val());
			break;
		case "imgPageNext_HacchuKakuteiSearch":	<%'次ページに進む'%>
			$("#hidCurrentPage").val($("#intCurrentPage").val() - 0 + 1);
			break;
		case "imgPageNext2_HacchuKakuteiSearch":	<%'最終ページに進む'%>
			$("#hidCurrentPage").val($("#hidMaxPage").val());
			break;
		case "intMeisaiDisplayCount":		<%'表示件数変更'%>
			$("#hidCurrentPage").val(1);
			break;
		case "idInsertRecordLayer":			<%'食材コード無し行追加'%>
			$("#hidCurrentPage").val(1);
			break;
		}
	}
	<%' 明細Div・コマンドボタンを非表示 '%>
	$("#divMeisai").hide();
	$("img[name=imgCmdUpdate]").hide();
	$("img[name=imgCmdKakutei]").hide();
	<%' ajaxWait画像を表示 '%>
	asConsoleLog("ajaxWait画像を表示");
	afAjaxWaitShow()
	<%' パラメータ取得 '%>
	<%'apMeisaiParameterの初期化(パラメータ項目設定)は、asHacchuKakuteiSearch_CallBack内で実施。'%>
	asConsoleLog("パラメータ取得");
	var xDataMap = apMeisaiParameter.getDataMap();
	xDataMap["intDisplayCount"] = xDataMap["intMeisaiDisplayCount"];
	xDataMap["intCurrentPage"] = xDataMap["hidCurrentPage"];
	xDataMap["lngKigyo"] = xDataMap["hidKigyo"];
	xDataMap["intTenpo"] = xDataMap["hidTenpo"];
	asConsoleLog("パラメータ取得完了");
	asDebugShowMap(xDataMap, "asReDisplay_HacchuKakuteiSearch");
	<%' 明細Divをクリア '%>
	asConsoleLog("明細Divをクリア");
	$("#divMeisai").html("");
	<%' Ajax実行 '%>
	asConsoleLog("Ajax実行");
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divMeisai").load
		(  "../tnf000/hacchuKakutei_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asHacchuKakuteiSearch_CallBack(text, status);}
		);
}

<%'
'************************************************************************
'*  JS関数名    : asHacchuKakuteiExecute
'*  機能概要    : 発注確定・確定処理実行
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function asHacchuKakuteiExecute() {
	<%' 明細Div・コマンドボタンを非表示 '%>
	$("#divMeisai").hide();
	$("img[name=imgCmdUpdate]").hide();
	$("img[name=imgCmdKakutei]").hide();
	<%' ajaxWait画像を表示 '%>
	asConsoleLog("ajaxWait画像を表示");
	afAjaxWaitShow()
	<%' パラメータ取得 '%>
	asConsoleLog("パラメータ取得");
	var xDataMap = apMeisaiParameter.getDataMap();
	xDataMap["lngKigyo"] = xDataMap["hidKigyo"];
	xDataMap["intTenpo"] = xDataMap["hidTenpo"];
	asConsoleLog("パラメータ取得完了");
	asDebugShowMap(xDataMap, "asHacchuKakuteiExecute");
	<%' 明細Divをクリア '%>
	asConsoleLog("明細Divをクリア");
	$("#divMeisai").html("");
	asConsoleLog("Ajax実行");
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divMeisai").load
		(  "../tnf000/hacchuKakutei_ajax_update.asp"
		  , xDataMap
		  , function(text, status) {asHacchuKakuteiExecute_CallBack(text, status);}
		);
}
function asHacchuKakuteiExecute_CallBack(text, status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 '%>
	if (status === "success") {
		try {
    		apMeisaiParameter = cfCreateParameterObj();
			var xResult = $.parseJSON(text);
			if (xResult.intResultCode == 0) {
				asHacchuKakuteiHistory({
					 strLogName 	: $("#strLogName").val()
					,blnFromKakutei	: 1
					,strCreateDate	: xResult.strCreateDate
					,strServerName	: xResult.strServerName
				});
				return;
			} else {
				afShowMessage(xResult.strResultMessage);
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
		<%End If%>
		<%'F12開発者ツールのコンソールにエラー内容を出力 '%>
		if (window.console) {
			window.console.log(text);
		}
	}
	<%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
	asToggleDivKensaku(false);
	afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asHacchuKakuteiHistory
'*  機能概要    : 発注確定履歴・検索実行(ajax)
'*  引数        : vDataMap : Ajax送信用パラメータ
'*  備考        : 無し
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function asHacchuKakuteiHistory(vDataMap) {
	<%' タイトル部クリア '%>
	$("#idTitle_LastUpdateDate_Detail").val("");
	$("#idTitle_LastUpdateDate").hide();
	<%' 明細Div・コマンドボタンを非表示 '%>
	$("#divMeisai").hide();
	$("img[name=imgCmdUpdate]").hide();
	$("img[name=imgCmdKakutei]").hide();
	<%' ajaxWait画像を表示 '%>
	afAjaxWaitShow();
	<%'パラメータ取得 '%>
	var xDataMap;
	if (vDataMap) {
		xDataMap = vDataMap;
	} else {
		xDataMap = {
			 strLogName 	: $("#strLogName").val()
			,blnFromKakutei	: 0
		};
	}
	asDebugShowMap(xDataMap, "asHacchuKakuteiHistory")
	<%' 明細Divをクリア '%>
	$("#divMeisai").html("");
	$("#divDownload").html("");
	<%' Ajax実行 '%>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divMeisai").load
		(  "../tnf000/hacchuKakuteiHistory_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asHacchuKakuteiHistory_CallBack(text, status);}
		);
}
function asHacchuKakuteiHistory_Reload() {
	if ($("#hidRequireReload").val() - 0 == 1) {
		asHacchuKakuteiHistory({
			 strLogName 	: $("#strLogName").val()
			,blnFromKakutei	: 1
			,strCreateDate	: $("#strCreateDate").val()
			,strServerName	: $("#strServerName").val()
		});
	}
}
function asHacchuKakuteiHistory_CallBack(text, status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 '%>
	if (status === "success") {
		var xHistoryResult = $("#hidHistoryResult").val() - 0;
		switch (xHistoryResult) {
		case 0:
			asStartTimer($("#hidCurrentTime").val());
			<%'明細Divを表示 '%>
			$("#divMeisai").show();
			if ($("#hidRequireReload").val() - 0 == 1) {
				window.setTimeout(asHacchuKakuteiHistory_Reload, 5000);
			}
			break;
		case 1:
			asStartTimer($("#hidCurrentTime").val());
			<%' データ無し '%>
			afShowMessage("<%= MSG_INF007 %>");
			break;
		default:
			<%' エラー '%>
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
		<%End If%>
		<%'F12開発者ツールのコンソールにエラー内容を出力 '%>
		if (window.console) {
			window.console.log(text);
		}
	}
	<%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
	asToggleDivKensaku(false);
	afAjaxWaitHide();
}

<%
'************************************************************************
'*	JS関数名    : imgDenpyoSyuseiOver
'*	機能概要    : 伝票修正画像マウスオーバーイベント処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.9.18 新規作成 by 末永
'************************************************************************
%>
function imgDenpyoSyuseiOver(vIdx){
	$("#imgHenkou_Data_" + vIdx).attr("src","<%=P_CON_IMG_BTN_SYUSEI_ON%>");
}
<%
'************************************************************************
'*	JS関数名    : imgDenpyoSyuseiOut
'*	機能概要    : 伝票修正画像マウスアウトイベント処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.9.18 新規作成 by 末永
'************************************************************************
%>
function imgDenpyoSyuseiOut(vIdx){
	$("#imgHenkou_Data_" + vIdx).attr("src","<%=P_CON_IMG_BTN_SYUSEI%>");
}

<%
'************************************************************************
'*  JS関数名    : asExecute_DownLoad
'*  機能概要    : CSVダウンロード(ajax)
'*  引数        : vDenpyoNo : 伝票番号
'*  引数        : vNouhinbi : 納品日
'*  備考        : 無し
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function asExecute_DownLoad(vDenpyoNo, vNouhinbi) {
	<%' ajaxWait画像を表示 '%>
	afAjaxWaitShow();
	<%'パラメータ取得 '%>
	var xDataMap = {
		 strLogName			: $("#strLogName").val()
		,strDenpyoNumber	: vDenpyoNo
		,strCreateNouhinbi	: vNouhinbi
		,intDivideKubun		: 9
		,strProcId			: "TNF000"
	};
	asDebugShowMap(xDataMap, "asExecute_DownLoad")
	<%' 送信処理用Divをクリア '%>
	$("#divDownload").html("");
	<%' Ajax実行 '%>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divDownload").load
		(  "../tnf040/meisai_ajax_download.asp"
		  , xDataMap
		  , function(text, status) {asExecute_DownLoad_CallBack(text, status);}
		);
}
function asExecute_DownLoad_CallBack(text, status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 '%>
	if (status === "success") {
		switch($("#hidMeisaiDownloadResult").val()){
		case "<%=P_CON_BATCH_DOWNLOAD_SUCCESS %>"     : <%'正常終了 '%>
			afAjaxWaitHide();
			frmMeisaiDownload.submit();
			break;
		default: <%'異常終了 '%>
			<%'結果表示 '%>
			$("#divDownload").show();
			afAjaxWaitHide();
			break;
		}
	} else {
		<%' ajaxエラー '%>
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		<%'エラー内容を明細部に表示 '%>
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%End If%>
		<%'F12開発者ツールのコンソールにエラー内容を出力 '%>
		if (window.console) {
			window.console.log(text);
		}
	}
}

<%'
'************************************************************************
'*  JS関数名    : asOpenPopupDenpyoChangeLayer
'*  機能概要    : 発注元伝票番号・納品日変更レイヤー表示(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.9.18    No.14_024 国分(受発注) by 末永
'************************************************************************
%>
function asOpenPopupDenpyoChangeLayer(vIdx) {

	<%' 食材コード無し行追加レイヤーを非表示 '%>
	$("#idChangeDenpyoLayer").hide();
	<%' ajaxWait画像を表示 '%>
	afAjaxWaitShow()
	<%'パラメータ取得 '%>
	var xDataMap = apMeisaiParameter.getDataMap();	
	if (xDataMap["hidKigyo"] !== undefined) {
	    xDataMap["strNouhinsaki"]               = xDataMap["hidKigyo"];
	    xDataMap["lngShiiresakiCd"]             = xDataMap["lngSakiShiiresaki_" + vIdx];
	    xDataMap["strShiiresakiName"]           = xDataMap["strSakiShiiresakiName_" + vIdx];
	    xDataMap["intNouhinsakiTenpoCd"]        = xDataMap["intNouhinsakiTenpoCd_" + vIdx];
	    xDataMap["strNouhinsakiName"]           = xDataMap["strNouhinsakiName_" + vIdx];	
	    xDataMap["strDenpyoNumber"]             = xDataMap["strHacchuMotoDenpyoNo_" + vIdx];
	    xDataMap["strNouhinbi"]                 = xDataMap["strNouhinbi_" + vIdx];	
	} else {
	    xDataMap["strNouhinsaki"]               = xDataMap["hidlngNouhinsakiKigyoCd"];
	    xDataMap["lngShiiresakiCd"]             = xDataMap["hidlngShiiresakiCd"];
	    xDataMap["strShiiresakiName"]           = xDataMap["hidstrShiiresakiName"];
	    xDataMap["intNouhinsakiTenpoCd"]        = xDataMap["hidintNouhinsakiTenpoCd"];
	    xDataMap["strNouhinsakiName"]           = xDataMap["hidstrNouhinsakiName"];	
	    xDataMap["strDenpyoNumber"]             = xDataMap["strBeforeDenpyoNumber"];
	    xDataMap["strNouhinbi"]                 = xDataMap["dateBeforeNouhinbi"];		
	}
	asDebugShowMap(xDataMap, "asOpenPopupDenpyoChangeLayer")
	<%' レイヤ明細Divをクリア '%>
	$("#idChangeDenpyoLayerMeisai").html("");
	<%' Ajax実行 '%>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#idChangeDenpyoLayerMeisai").load
		(  "../tnf000/changeDenpyo_layer_ajax.asp"
		  , xDataMap
		  , function(text, status) {asOpenPopupDenpyoChangeLayer_CallBack(text, status);}
		);
}
function asOpenPopupDenpyoChangeLayer_CallBack(text, status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 '%>
	if (status === "success") {
		<%' レイヤーを表示 '%>
		afShowLayer("idChangeDenpyoLayer");
	} else {
		<%' ajaxエラー '%>
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		<%'エラー内容を明細部に表示 '%>
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%End If%>
		<%'F12開発者ツールのコンソールにエラー内容を出力 '%>
		if (window.console) {
			window.console.log(text);
		}
	}
	<%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
	asToggleDivKensaku(false);
	afAjaxWaitHide();
}

// -->
</script>
<%
End Sub
%>
