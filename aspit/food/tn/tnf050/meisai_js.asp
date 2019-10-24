<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
'************************************************************************

	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
	
	'■セレクトボックス
	'--中帳合
	Call csIncludeHacchuMotoShiiresakiSelectHeader_TN("lngHacchuMotoShiiresaki", apblnConst_DebugMode)
	'--企業
	Call csIncludeShiiresakiHacchuKigyoSelectHeader_TN("lngShiiresakiHacchuKigyo", apblnConst_DebugMode)
	'--店舗
	Call csIncludeShiiresakiHacchuTenpoSelectHeader_TN("lngShiiresakiHacchuTenpo", apblnConst_DebugMode)
	
	'■検索レイヤー
	'--中帳合
	Call csIncludeHacchuMotoShiiresakiSearchHeader_TN(False, apblnConst_DebugMode)
	'--企業
	Call csIncludeShiiresakiHacchuKigyoSearchHeader_TN(False, apblnConst_DebugMode)
	'--店舗
	Call csIncludeShiiresakiHacchuTenpoSearchHeader_TN(False, apblnConst_DebugMode)
	'--食材
	Call csIncludeShiiresakiHacchuShokuzaiSearchHeader_TN(False, apblnConst_DebugMode)
%>

<script type="text/javascript">
<!--


<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼%>

var apKensakuParameter;
var apMeisaiParameter;
var apShiteiDateFrom;
var apShiteiDateTo;


$(function(){
	<%'ParameterObj取得 %>
	apKensakuParameter = cfCreateParameterObj("frmKensaku");
	apKensakuParameter.addCookieDef("intDisplayCount");
	apKensakuParameter.addCookieDef("intDisplayOrder");
	apMeisaiParameter = cfCreateParameterObj();
	<%'DateObj取得 %>
	apShiteiDateFrom = cfCreateDateObj("dateShiteiDateFrom","","","<%=P_CON_MIN_YEAR %>","<%=P_CON_MAX_YEAR %>");
	apShiteiDateTo   = cfCreateDateObj("dateShiteiDateTo","","","<%=P_CON_MIN_YEAR %>","<%=P_CON_MAX_YEAR %>");
	
	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------
	$(document).on("click", "img.img_button", function() {
		
		<%'全画像ボタンをdisabled化 '%>
		$(".img_button").prop("disabled", true);
		
		<%'name属性からどの画像ボタンが押下されたかを判断 %>
		var xName = $(this).attr("name");
		switch (xName) {
			case "imgCmdSearch":	<%'『検索実行』（コマンド） %>
				<%'一番上にスクロールさせる %>
				$(window).scrollTop(0);
				
				<%'クッキー値保存 %>
				apKensakuParameter.saveCookie();
				
				<%'入力検索条件を検証する %>
				if (!afValidateInput()) {
					break;
				}
				<%'編集中の明細行の有無を確認%>
				if (!afValidateChangeFlg()) {
					break;
				}
				<%'検索実行 %>
				asMeisaiSearch();
				break;

			case "imgCmdCheck":	<%'『確認』（コマンド） %>
				<%'一番上にスクロールさせる %>
				$(window).scrollTop(0);
				
				<%'入力値を検証する %>
				if (!afValidateInput_MeisaiSearch()) {
					break;
				}
				
				
				<%'明細確認実行 %>
				asCheck_Meisai();
				break;
			case "imgCmdBack":		<%'『戻る』（コマンド）%>
			    <%'一番上にスクロールさせる %>
				$(window).scrollTop(0);
				
				<%'編集中の明細行の有無を確認%>
				if (!afValidateChangeFlg()) {
					break;
				}
				
				<%'検索結果再表示 %>
				asBack_MeisaiSearch();
				break;
			case "imgCmdUpdate":	<%'『更新』（コマンド） %>
				<%'一番上にスクロールさせる %>
				$(window).scrollTop(0);
				
				<%'更新対象行のチェック %>
				if (!afValidateUpdateDataExist()){
				    break;
				}
				
				if (!confirm(MSG_COMF003)) {
					break;
				}
				
				<%'明細更新実行 %>
				asUpdate_Meisai();
				break;
			case "imgShiteiDateFrom_Calender":	<%' 『発注日／納品日』From（カレンダー） %>
				apShiteiDateFrom.showCalendar();
				break;
			case "imgShiteiDateTo_Calender":	<%' 『発注日／納品日』To（カレンダー） %>
				apShiteiDateTo.showCalendar();
				break;
			case "imgShiteiNashi":	<%' 『指定無し』（ボタン） %>
				$("#dateShiteiDateFrom_Y").val("");
				$("#dateShiteiDateFrom_M").val("");
				$("#dateShiteiDateFrom_D").val("");
				$("#dateShiteiDateTo_Y").val("");
				$("#dateShiteiDateTo_M").val("");
				$("#dateShiteiDateTo_D").val("");
				apShiteiDateFrom.setWeekName();
				apShiteiDateTo.setWeekName();
				break;
			
			case "imgReset":	<%' 『入力リセット』（ボタン） %>
				if (confirm(MSG_COMF016)) {
					asInitialize(true);
				}
				break;
		}
		
		<%'全画像ボタンのDisabled解除 '%>
		$(".img_button").prop("disabled", false);
		
	})
	<%'発注日／納品日 %>
	$("input[name = intShiteiDateKubun]").change(function (){
	    asOnchangeShiteiDateRadio(this.value);
	});
	<%'コード・指定方法 %>
	$(".rdoShiteiMethod").change(function (){
	    asChangeCodeShiteiMethod(this.name);
	});
	<%'カレンダーの設定 %>
	$("#dateShiteiDateFrom_Y, #dateShiteiDateFrom_M, #dateShiteiDateFrom_D").change(apShiteiDateFrom.setWeekName);
	$("#dateShiteiDateTo_Y, #dateShiteiDateTo_M, #dateShiteiDateTo_D").change(apShiteiDateTo.setWeekName);
	
	<%'表示初期化処理 %>
	asInitialize(false);
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>


<%
'************************************************************************
'*  JS関数名    : asInitialize
'*  機能概要    : 表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
'************************************************************************
%>
function asInitialize(vResetFlg) {
	if (vResetFlg) {
		<%'フォームコンポーネントの初期化(セレクト共通部品も初期化) %>
		frmKensaku.reset();
	}
	<%'クッキー値の適用 %>
	$("#intDisplayCount").val(csLoadCookie("intDisplayCount", <% = apintDisplayCount %>));
	$("input[name=intDisplayOrder]").val([csLoadCookie("intDisplayOrder", <% = apintDisplayOrder %>)]);
	<%'表示制御 %>
	asOnchangeShiteiDateRadio(<%=apintShiteiDateKubun %>);
	asChangeCodeShiteiMethod("intShiiresakiCodeShiteiMethod");
	asChangeCodeShiteiMethod("intDenpyoNumberShiteiMethod");
	apShiteiDateFrom.setWeekName();
	apShiteiDateTo.setWeekName();
	asToggleDivKensaku(true);
	if (!vResetFlg) {
		<%'コマンドボタンの表示制御 %>
		$("img[name=imgCmdSearch]").show();
		
		<%'コマンド部の横幅調整 %>
		csSetCommandWidth();
	}
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput
'*  機能概要    : 入力検索条件を検証する
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
'************************************************************************
%>
function afValidateInput(){
	
	<%'発注日/納品日：日付妥当性チェック・大小比較チェック %>
	var $xFromY = $("#dateShiteiDateFrom_Y");
	var $xFromM = $("#dateShiteiDateFrom_M");
	var $xFromD = $("#dateShiteiDateFrom_D");
	var $xToY = $("#dateShiteiDateTo_Y");
	var $xToM = $("#dateShiteiDateTo_M");
	var $xToD = $("#dateShiteiDateTo_D");
	<%if apstrComType = CON_ASPIT Then %>
	    if ($xFromY.val() != ""){
	        <%'From年・数値チェック %>
	        if (!cfValidateIsNumeric_jQueryObj($xFromY)) {
		        return false;
	        }
	        <%'From年・範囲チェック %>
	        if (!cfValidateYearRange_jQueryObj($xFromY)) {
		        return false;
	        }
	    }
	    if ($xToY.val() != ""){
	        <%'To年・数値チェック %>
	        if (!cfValidateIsNumeric_jQueryObj($xToY)) {
		        return false;
	        }
	        <%'To年・範囲チェック %>
	        if (!cfValidateYearRange_jQueryObj($xToY)) {
		        return false;
	        }
	    }
	<%End If %>
	if ($xFromY.val() != "" || $xFromM.val() != "" || $xFromD.val() != "") {
		if (!cfValidateIsDate_jQueryObj($xFromY, $xFromM, $xFromD)) {
			return false;
		}
	}
	if ($xToY.val() != "" || $xToM.val() != "" || $xToD.val() != "") {
		if (!cfValidateIsDate_jQueryObj($xToY, $xToM, $xToD)) {
			return false;
		}
		if ($xFromY.val() != "" && $xFromM.val() != "" && $xFromD.val() != "") {
			if (!cfValidateDateCompare_jQueryObj($xFromY,$xFromM,$xFromD,$xToY,$xToM,$xToD)) {
				return false;
			}
		}
	}
	
	<%'仕入先コード：コードチェック・半角文字数チェック(20)・大小比較チェック %>
	var $xObj;
	var $xObj2;
	var xMethod;
	xMethod = $("#frmKensaku input[name=intShiiresakiCodeShiteiMethod]:checked").val();
	switch(xMethod) {
	case "<% = G_CON_SHITEI_METHOD_RANGE %>":
	case "<% = G_CON_SHITEI_METHOD_VALUE %>":
	case "<% = G_CON_SHITEI_METHOD_PREFIX_SEARCH %>":
		$xObj = $("#strShiiresakiCodeFrom");
		$xObj2 = $("#strShiiresakiCodeTo");
		cfValidateSQL_jQueryObj($xObj);
		if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj,"",true)) {
			return false;
		}
		if (!cfValidateHankakuLength_jQueryObj($xObj, 20)) {
			return false;
		}
		if (xMethod == "<% = G_CON_SHITEI_METHOD_RANGE %>") {
			cfValidateSQL_jQueryObj($xObj2);
			if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj2,"",true)) {
				return false;
			}
			if (!cfValidateHankakuLength_jQueryObj($xObj2, 20)) {
				return false;
			}
			if ($xObj.val() != "" && $xObj2.val() != "") {
				if ($xObj.val() > $xObj2.val()) {
					alert("コードの範囲指定が誤っています");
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
		var xArray = $xObj.val().replace(/\r\n/g, ",").replace(/\r/g, ",").replace(/\n/g, ",").split(",");
		for (var xIdx in xArray) {
			xTempValue = xArray[xIdx].trim();
			if (xTempValue != "") {
				$xObj2.val(xTempValue);
				if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj2,"",true)) {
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
	<%'仕入先名：禁則チェック・全角文字数チェック(50) %>
	$xObj = $("#strShiiresakiName");
	cfValidateSQL_jQueryObj($xObj);
	if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
		return false;
	}

	<%'伝票番号：コードチェック・半角文字数チェック(18)・大小比較チェック %>
	
	xMethod = $("#frmKensaku input[name=intDenpyoNumberShiteiMethod]:checked").val();
	switch(xMethod) {
	case "<% = G_CON_SHITEI_METHOD_RANGE %>":
	case "<% = G_CON_SHITEI_METHOD_VALUE %>":
	case "<% = G_CON_SHITEI_METHOD_PREFIX_SEARCH %>":
		$xObj = $("#strDenpyoNumberFrom");
		$xObj2 = $("#strDenpyoNumberTo");
		cfValidateSQL_jQueryObj($xObj);
		if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj,"",true)) {
			return false;
		}
		if (!cfValidateHankakuLength_jQueryObj($xObj, 18)) {
			return false;
		}
		if (xMethod == "<% = G_CON_SHITEI_METHOD_RANGE %>") {
			cfValidateSQL_jQueryObj($xObj2);
			if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj2,"",true)) {
				return false;
			}
			if (!cfValidateHankakuLength_jQueryObj($xObj2, 18)) {
				return false;
			}
			if ($xObj.val() != "" && $xObj2.val() != "") {
				if ($xObj.val() > $xObj2.val()) {
					alert("コードの範囲指定が誤っています");
					$xObj.focus();
					return false;
				}
			}
		} else {
			$xObj2.val("");
		}
		break;
	case "<% = G_CON_SHITEI_METHOD_MULTIPLE %>":
		$xObj = $("#strDenpyoNumber");
		$xObj2 = $("#strDenpyoNumberTemp");
		cfValidateSQL_jQueryObj($xObj);
		cfConvertToHankaku_jQueryObj($xObj);
		var xArray = $xObj.val().replace(/\r\n/g, ",").replace(/\r/g, ",").replace(/\n/g, ",").split(",");
		for (var xIdx in xArray) {
			xTempValue = xArray[xIdx].trim();
			if (xTempValue != "") {
				$xObj2.val(xTempValue);
				if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj2,"",true)) {
					$xObj.focus();
					return false;
				}
				if (!cfValidateHankakuLength_jQueryObj($xObj2, 18)) {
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
	
	
	<%'食材名：禁則チェック・全角文字数チェック(50) %>
	$xObj = $("#strShokuzaiName");
	cfValidateSQL_jQueryObj($xObj);
	if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
		return false;
	}
	
	
	
	return true;
}


<%
'************************************************************************
'*	JS関数名    : asChangeKensakuDisplay
'*	機能概要    : 検索条件入力部の表示切替
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
'************************************************************************
%>
function asChangeKensakuDisplay() {
	asToggleDivKensaku($("#divKensaku").css("display") !== "block");
}
<%
'************************************************************************
'*  JS関数名    : asToggleDivKensaku
'*  機能概要    : 検索条件入力部の表示設定
'*  引数        : vFlg：true:表示する、false:非表示にする
'*  備考        : 無し
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
'************************************************************************
%>
function asToggleDivKensaku(vFlg) {
	$("#divKensaku").toggle(vFlg);
	<%'画像を変更 %>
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
<%
'************************************************************************
'*	JS関数名    : asOnchangeShiteiDateRadio
'*	機能概要    : 出力形式変更時の処理
'*	引数        : 1:発注日選択時　1以外:納品日選択時
'*	備考        : 
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
'************************************************************************
%>
function asOnchangeShiteiDateRadio(vFlg) {
	if (vFlg == "<%=P_CON_SHITEI_DATE_HACCHU %>"){
	    //通常明細選択時の表示
	    $("#ShiteiDateLbl").text("発注日");
	    apShiteiDateFrom.name = "発注日(From)";
	    apShiteiDateTo.name = "発注日(To)";
    }else{
        //４伝票明細選択時の表示
        $("#ShiteiDateLbl").text("納品日");
        apShiteiDateFrom.name = "納品日(From)";
	    apShiteiDateTo.name = "納品日(To)";
    }
}

<%
'************************************************************************
'*  JS関数名    : asChangeCodeShiteiMethod
'*  機能概要    : コード・指定方法の変更時処理
'*  引数        : jrdoName  :ラジオボタンのname
'*  備考        : 無し
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
'************************************************************************
%>
function asChangeCodeShiteiMethod(jrdoName) {    
    var xTempTextName;
    
    switch (jrdoName){
        case "intShiiresakiCodeShiteiMethod":   <%'仕入先コード %>
            xTempTextName = "ShiiresakiCode";
            break;
        case "intDenpyoNumberShiteiMethod":     <%'伝票番号 %>
            xTempTextName = "DenpyoNumber";
            break;
    }
	
	var xTempCodeShiteiMethod = $("input[name=" + jrdoName + "]:checked").val();
	
	switch (xTempCodeShiteiMethod) {
	case "<%=G_CON_SHITEI_METHOD_VALUE%>":
	case "<%=G_CON_SHITEI_METHOD_PREFIX_SEARCH%>":
		//値指定 or 前方一致
		$("#str" + xTempTextName + "From").prop("disabled", false).removeClass("txtDisabled");
		$("#str" + xTempTextName + "To").prop("disabled", true).addClass("txtDisabled");
		$("#str" + xTempTextName ).prop("disabled", true).addClass("txtDisabled");
		$("#id" + xTempTextName + "TextArea").hide();
		$("#id" + xTempTextName + "Text").show();
		break;
	case "<%=G_CON_SHITEI_METHOD_MULTIPLE%>":
		//複数指定
		$("#str" + xTempTextName + "From").prop("disabled", true).addClass("txtDisabled");
		$("#str" + xTempTextName + "To").prop("disabled", true).addClass("txtDisabled");
		$("#str" + xTempTextName ).prop("disabled", false).removeClass("txtDisabled");
		$("#id" + xTempTextName + "Text").hide();
		$("#id" + xTempTextName + "TextArea").show();
		break;
	case "<%=G_CON_SHITEI_METHOD_RANGE%>":
		//範囲指定
		$("#str" + xTempTextName + "From").prop("disabled", false).removeClass("txtDisabled");
		$("#str" + xTempTextName + "To").prop("disabled", false).removeClass("txtDisabled");
		$("#str" + xTempTextName ).prop("disabled", true).addClass("txtDisabled");
		$("#id" + xTempTextName + "TextArea").hide();
		$("#id" + xTempTextName + "Text").show();
		break;
	}
}


<%
'************************************************************************
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
'************************************************************************
%>
function asMeisaiSearch() {
	<%' 明細Div・コマンドボタンを非表示 %>
	$("#divMeisai").hide();
	$("img[name=imgCmdCheck]").hide();
	$("img[name=imgCmdBack]").hide();
	$("img[name=imgCmdUpdate]").hide();
	<%' ajaxWait画像を表示 %>
	afAjaxWaitShow()
	<%'パラメータ取得 %>
	var xDataMap = apKensakuParameter.getDataMap();
	asDebugShowMap(xDataMap, "asMeisaiSearch")
	<%' 明細Divをクリア %>
	$("#divMeisai").html("");
	<%' Ajax実行 %>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divMeisai").load
		(  "../tnf050/meisai_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiSearch_CallBack(text, status);}
		);
}
function asMeisaiSearch_CallBack(text, status) {
	<%' セッション切れチェック %>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 %>
	if (status === "success") {
		<%'明細Divを表示 %>
		$("#divMeisai").show();
		switch ($("#hidMeisaiAjaxResult").val() - 0) {
		case 0:
		    <%'コマンドボタンを表示 %>
			$("img[name=imgCmdCheck]").show();
			<%'明細ParameterObjの初期化 %>
			asConsoleLog("明細ParameterObjの初期化");
			apMeisaiParameter.initialize();
			apMeisaiParameter.addFormDefById("intCurrentPage");
			apMeisaiParameter.addFormDefById("intMeisaiDisplayCount");
			apMeisaiParameter.addFormDefById("strWorkCreateDate");
			apMeisaiParameter.addFormDefById("lngRecordCnt");
			apMeisaiParameter.addFormDefById("hidCurrentPage");
			apMeisaiParameter.addFormDefById("hidMaxPage");
			apMeisaiParameter.addFormDefById("strSourceId");
			var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
			for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
				apMeisaiParameter.addFormDefById("strInputShokuzaiCd_" + xIdx);
				apMeisaiParameter.addFormDefById("intRecordMeisai_" + xIdx);
				apMeisaiParameter.addFormDefById("intChangeFlg_" + xIdx);
			}
			asConsoleLog("明細ParameterObjの初期化完了");
			break;
		}
	} else {
		<%' ajaxエラー %>
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		<%'エラー内容を明細部に表示 %>
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%End If%>
		<%'F12開発者ツールのコンソールにエラー内容を出力 %>
		if (window.console) {
			window.console.log(text);
		}
	}
	<%' 検索条件入力部非表示化・ajaxWait画面非表示化 %>
	asToggleDivKensaku(false);
	afAjaxWaitHide();
}

<%
'************************************************************************
'*	JS関数名    : asOnChange_MeisaiInput
'*	機能概要    : 明細入力項目変更時の処理
'*  引数        : vIdx : インデックス
'*	備考        : 
'*  更新履歴    : Rev 14.4.4 新規作成 by森川
'************************************************************************
%>
function asOnChange_MeisaiInput(vIdx){
    //変更フラグを1:Trueにする
    $("#intChangeFlg_"+vIdx).val(1);
    //変更データ存在フラグを1にする
    $("#intChangeDataExistFlg").val(1);
}
<%
'************************************************************************
'*	JS関数名    : asClickAll_Select_Cancel
'*	機能概要    :  全選択・解除押下時処理
'*	引数        : 0:全選択解除  1:全選択
'*	備考        : 
'*  更新履歴    : Rev 14.4.4 新規作成 by森川
'************************************************************************
%>
function asClickAll_Select_Cancel(jFlg){
    var xMeisaiDataCount = $("#lngRecordCnt").val() - 0;
    if (jFlg == 0) {
    //全選択解除時
        for (var jIdx = 0; jIdx < (xMeisaiDataCount) ; jIdx++) {
            if (!($("#blnUpdateFlg_" + jIdx).css("display") == "none")){
                $("#blnUpdateFlg_" + jIdx).prop("checked",false);
                asOnChange_MeisaiInput(jIdx);
            }
        }
    } else {
    //全選択時
        for (var jIdx = 0; jIdx < (xMeisaiDataCount) ; jIdx++) {
            if (!($("#blnUpdateFlg_" + jIdx).css("display") == "none")){
                $("#blnUpdateFlg_" + jIdx).prop("checked",true);
                asOnChange_MeisaiInput(jIdx);
            }
        }
    }
}
<%
'************************************************************************
'*	JS関数名    : afValidateChangeFlg
'*	機能概要    : 明細の変更行の有無を確認
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*	備考        : 
'*  更新履歴    : Rev 14.4.4 新規作成 by森川
'************************************************************************
%>
function afValidateChangeFlg(){
    
    if ($("#intChangeDataExistFlg").length < 1){
        return true;
    }

    //変更行があればアラートを表示
    if ($("#intChangeDataExistFlg").val() == "1"){
        if (!confirm("<%=MSG_COMF008 %>")){
            return false;
        }
    }
    return true;
    
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput_MeisaiSearch
'*  機能概要    : 明細入力内容を検証する(明細表示部)
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
'************************************************************************
%>
function afValidateInput_MeisaiSearch() {
	var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
	var $xObj;
	for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
		<%'食材CD：コードチェック・半角文字数チェック(20) %>
		$xObj = $("#strInputShokuzaiCd_" + xIdx);
		cfValidateSQL_jQueryObj($xObj);
		if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj,"",true)) {
			return false;
		}
		if (!cfValidateHankakuLength_jQueryObj($xObj, 20)) {
			return false;
		}
		
	}
	return true;
}

<%
'************************************************************************
'*	JS関数名    : asReDisplay_MeisaiSearch
'*	機能概要    : 明細再表示処理（明細表示部）
'*	引数        : vObj : イベント発生元オブジェクト
'*	備考        : 無し
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
'************************************************************************
%>
function asReDisplay_MeisaiSearch(vObj) {
	<%'明細タイプの取得 %>
	var jMeisaiType = $("#hidMeisaiType").val();
	<%'入力値を検証する %>
	if (jMeisaiType == "<%=P_CON_MEISAI_TYPE_SEARCH%>"){
	    if (!afValidateInput_MeisaiSearch()) {
		    <%'セレクトボックスの変更をリセット %>
		    $("#intCurrentPage").val($("#hidCurrentPage").val());
		    $("#intMeisaiDisplayCount").val($("#hidMeisaiDisplayCount").val());
		    return;
	    }
	}
	if (vObj != undefined) {
		$("#strSourceId").val(vObj.id);
		switch (vObj.id) {
		case "imgPagePrev2_MeisaiSearch":	<%'先頭ページに戻る%>
			$("#hidCurrentPage").val(1);
			break;
		case "imgPagePrev_MeisaiSearch":	<%'前ページに戻る%>
			$("#hidCurrentPage").val($("#intCurrentPage").val() - 1);
			break;
		case "intCurrentPage":				<%'指定ページへ移動%>
			$("#hidCurrentPage").val($("#intCurrentPage").val());
			break;
		case "imgPageNext_MeisaiSearch":	<%'次ページに進む%>
			$("#hidCurrentPage").val($("#intCurrentPage").val() - 0 + 1);
			break;
		case "imgPageNext2_MeisaiSearch":	<%'最終ページに進む%>
			$("#hidCurrentPage").val($("#hidMaxPage").val());
			break;
		case "intMeisaiDisplayCount":		<%'表示件数変更%>
			$("#hidCurrentPage").val(1);
			break;
		}
	}
	<%' 明細Div・コマンドボタンを非表示 %>
	$("#divMeisai").hide();
	
	if (jMeisaiType =="<%=P_CON_MEISAI_TYPE_SEARCH%>"){
	    $("img[name=imgCmdCheck]").hide();
	}else{
	    $("img[name=imgCmdUpdate]").hide();
	    $("img[name=imgCmdBack]").hide(); 
	}
	<%' ajaxWait画像を表示 %>
	asConsoleLog("ajaxWait画像を表示");
	afAjaxWaitShow()
	<%' パラメータ取得 %>
	<%'apMeisaiParameterの初期化(パラメータ項目探索)は、asMeisaiSearch_CallBack内で実施。'%>
	asConsoleLog("パラメータ取得");
	var xDataMap = apMeisaiParameter.getDataMap();
	xDataMap["intDisplayCount"] = xDataMap["intMeisaiDisplayCount"];
	xDataMap["intCurrentPage"] = xDataMap["hidCurrentPage"];
	asConsoleLog("パラメータ取得完了");
	asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch");
	<%' 明細Divをクリア %>
	asConsoleLog("明細Divをクリア");
	$("#divMeisai").html("");
	<%' Ajax実行 %>
	asConsoleLog("Ajax実行");
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	<%'明細タイプによる処理の分岐 %>
	if (jMeisaiType =="<%=P_CON_MEISAI_TYPE_SEARCH %>" ){
	    $("#divMeisai").load
		    (  "../tnf050/meisai_ajax_search.asp"
		      , xDataMap
		      , function(text, status) {asMeisaiSearch_CallBack(text, status);}
		    );
	}else{
	    $("#divMeisai").load
		    (  "../tnf050/meisai_ajax_check.asp"
		      , xDataMap
		      , function(text, status) {asCheck_Meisai_CallBack(text, status);}
		    );
	}
}

<%
'************************************************************************
'*  JS関数名    : asCheck_Meisai
'*  機能概要    : 明細確認処理（明細表示部）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
'************************************************************************
%>
function asCheck_Meisai() {
	<%' 明細Div・コマンドボタンを非表示 %>
	$("#divMeisai").hide();
	$("img[name=imgCmdCheck]").hide();
	
	<%' ajaxWait画像を表示 %>
	asConsoleLog("ajaxWait画像を表示");
	afAjaxWaitShow()
	
	<%'パラメータ情報の変更 %>
	$("#hidCurrentPage").val(1);
	
	<%' パラメータ取得 %>
	asConsoleLog("パラメータ取得");
	var xDataMap = apMeisaiParameter.getDataMap();
	xDataMap["intCurrentPage"] = xDataMap["hidCurrentPage"];
	xDataMap["intDisplayCount"] = xDataMap["intMeisaiDisplayCount"];
	asConsoleLog("パラメータ取得完了");
	asDebugShowMap(xDataMap, "asCheck_Meisai");
	
	<%' 明細Divをクリア %>
	asConsoleLog("明細Divをクリア");
	$("#divMeisai").html("");
	asConsoleLog("Ajax実行");
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divMeisai").load
		(  "../tnf050/meisai_ajax_check.asp"
		  , xDataMap
		  , function(text, status) {asCheck_Meisai_CallBack(text, status);}
		);
}
function asCheck_Meisai_CallBack(text, status) {
	<%' セッション切れチェック %>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 %>
	if (status === "success") {
	    <%'明細Divを表示 %>
	    $("#divMeisai").show();
	    switch ($("#hidMeisaiAjaxResult").val() - 0) {
		case 0:
		    <%'コマンドボタンを表示 %>
		    $("img[name=imgCmdUpdate]").show();
		    $("img[name=imgCmdBack]").show();
		    <%'明細ParameterObjの初期化 %>
		    asConsoleLog("明細ParameterObjの初期化");
		    apMeisaiParameter.initialize();
		    apMeisaiParameter.addFormDefById("intCurrentPage");
		    apMeisaiParameter.addFormDefById("intMeisaiDisplayCount");
		    apMeisaiParameter.addFormDefById("strWorkCreateDate");
		    apMeisaiParameter.addFormDefById("lngRecordCnt");
		    apMeisaiParameter.addFormDefById("hidCurrentPage");
		    apMeisaiParameter.addFormDefById("hidMaxPage");
		    apMeisaiParameter.addFormDefById("blnExplanationDispFlg");
		    apMeisaiParameter.addFormDefById("strSourceId");
		    var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
		    for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
			    apMeisaiParameter.addFormDefById("blnUpdateFlg_" + xIdx);
			    apMeisaiParameter.addFormDefById("intRecordMeisai_" + xIdx);
			    apMeisaiParameter.addFormDefById("intChangeFlg_" + xIdx);
		    }
		    asConsoleLog("明細ParameterObjの初期化完了");
		    break;
		case <%=P_CON_ERROR_CODE_TARGETDATA_NONE %>:
			<%' データ無し %>
			<%'コマンドボタンを表示 %>
			$("img[name=imgCmdBack]").show();
			<%'明細ParameterObjの初期化 %>
		    asConsoleLog("明細ParameterObjの初期化");
		    apMeisaiParameter.initialize();
		    apMeisaiParameter.addFormDefById("intCurrentPage");
		    apMeisaiParameter.addFormDefById("intMeisaiDisplayCount");
		    apMeisaiParameter.addFormDefById("strWorkCreateDate");
		    apMeisaiParameter.addFormDefById("hidCurrentPage");
		    apMeisaiParameter.addFormDefById("strSourceId");
		    asConsoleLog("明細ParameterObjの初期化完了");
		    break;
		}
	} else {
		<%' ajaxエラー %>
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		<%'エラー内容を明細部に表示 %>
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%End If%>
		<%'F12開発者ツールのコンソールにエラー内容を出力 %>
		if (window.console) {
			window.console.log(text);
		}
	}
	<%' 検索条件入力部非表示化・ajaxWait画面非表示化 %>
	asToggleDivKensaku(false);
	afAjaxWaitHide();
}
<%
'************************************************************************
'*	JS関数名    : afValidateUpdateDataExist
'*	機能概要    : 更新対象データがあることを確認
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*	備考        : 
'*  更新履歴    : Rev 14.4.4 新規作成 by森川
'************************************************************************
%>
function afValidateUpdateDataExist(){
    
    //更新対象行がなければアラートを表示
    if ($("#intUpdateDataExistFlg").val() == "0"){
        <%'現在表示ページのチェックボックスを確認 %>
        var xTempUpdateExistFlg = false;
        $(".blnUpdateFlg").each(function(){
            if (this.checked){
               xTempUpdateExistFlg = true;
               return;
            }
        });
        
        if (!xTempUpdateExistFlg){
            alert('更新対象が存在しません');
            return false;
        }
    }
    return true;
    
}
<%
'************************************************************************
'*  JS関数名    : asUpdate_Meisai
'*  機能概要    : 明細更新処理（明細表示部）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
'************************************************************************
%>
function asUpdate_Meisai() {
	<%' 明細Div・コマンドボタンを非表示 %>
	$("#divMeisai").hide();
	$("img[name=imgCmdUpdate]").hide();
	$("img[name=imgCmdBack]").hide();
	<%' ajaxWait画像を表示 %>
	asConsoleLog("ajaxWait画像を表示");
	afAjaxWaitShow()
	
	<%' パラメータ取得 %>
	asConsoleLog("パラメータ取得");
	var xDataMap = apMeisaiParameter.getDataMap();
	asConsoleLog("パラメータ取得完了");
	asDebugShowMap(xDataMap, "asUpdate_Meisai");
	
	<%' 明細Divをクリア %>
	asConsoleLog("明細Divをクリア");
	$("#divMeisai").html("");
	asConsoleLog("Ajax実行");
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divMeisai").load
		(  "../tnf050/meisai_ajax_update.asp"
		  , xDataMap
		  , function(text, status) {asUpdate_Meisai_CallBack(text, status);}
		);
}
function asUpdate_Meisai_CallBack(text, status) {
	<%' セッション切れチェック %>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 %>
	if (status === "success") {
	    <%'明細Divを表示 %>
	    $("#divMeisai").show();
		$("img[name=imgCmdUpdate]").hide();
	} else {
		<%' ajaxエラー %>
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		<%'エラー内容を明細部に表示 %>
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%End If%>
		<%'F12開発者ツールのコンソールにエラー内容を出力 %>
		if (window.console) {
			window.console.log(text);
		}
	}
	<%' 検索条件入力部非表示化・ajaxWait画面非表示化 %>
	asToggleDivKensaku(false);
	afAjaxWaitHide();
}

<%
'************************************************************************
'*	JS関数名    : asBack_MeisaiSearch
'*	機能概要    : 明細再表示処理（明細表示部）
'*	引数        : vObj : イベント発生元オブジェクト
'*	備考        : 無し
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
'************************************************************************
%>
function asBack_MeisaiSearch(vObj) {
    <%' 明細Div・コマンドボタンを非表示 %>
	$("#divMeisai").hide();
	$("img[name=imgCmdUpdate]").hide();
	$("img[name=imgCmdBack]").hide();
	
	<%' ajaxWait画像を表示 %>
	asConsoleLog("ajaxWait画像を表示");
	afAjaxWaitShow()
	
	<%'パラメータ情報の変更 %>
	$("#strSourceId").val("imgCmdBack");
	$("#hidCurrentPage").val(1);
	
	<%' パラメータ取得 %>
	<%'apMeisaiParameterの初期化(パラメータ項目探索)は、asMeisaiSearch_CallBack内で実施。'%>
	asConsoleLog("パラメータ取得");
	var xDataMap = apMeisaiParameter.getDataMap();
	xDataMap["intDisplayCount"] = xDataMap["intMeisaiDisplayCount"];
	xDataMap["intCurrentPage"] = xDataMap["hidCurrentPage"];
	asConsoleLog("パラメータ取得完了");
	asDebugShowMap(xDataMap, "asBack_MeisaiSearch");
	<%' 明細Divをクリア %>
	asConsoleLog("明細Divをクリア");
	$("#divMeisai").html("");
	<%' Ajax実行 %>
	asConsoleLog("Ajax実行");
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divMeisai").load
		(  "../tnf050/meisai_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiSearch_CallBack(text, status);}
		);
}
// -->
</script>
<%
End Sub
%>
