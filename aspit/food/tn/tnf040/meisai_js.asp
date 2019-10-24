<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev14.5.14　No.12_012 国分(受発注) 新規作成 by 森川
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
	apKensakuParameter.addCookieDef("intShiteiDateKubun");
	apMeisaiParameter = cfCreateParameterObj();
	<%'DateObj取得 %>
	apShiteiDateFrom = cfCreateDateObj("dateShiteiDateFrom","発注日");
	apShiteiDateTo   = cfCreateDateObj("dateShiteiDateTo","発注日To");
	
	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------
	$(document).on("click", "img.img_button", function() {
		
		<%'全画像ボタンをdisabled化 %>
		$(".img_button").prop("disabled", "true");
		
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
				
				<%'検索実行 %>
				asMeisaiSearch();
				break;

			case "imgShiteiDateFrom_Calender":	<%' 『発注日／納品日』From（カレンダー） %>
				apShiteiDateFrom.showCalendar();
				break;
				
			case "imgShiteiDateTo_Calender":	<%' 『発注日／納品日』To（カレンダー） %>
				apShiteiDateTo.showCalendar();
				break;
				
			case "imgReset":	<%' 『入力リセット』（ボタン） %>
				if (confirm(MSG_COMF016)) {
					asInitialize(true);
				}
				break;
		}
		
		<%'全画像ボタンのDisabled解除 %>
		$(".img_button").prop("disabled", false);
		
	})
	<%'発注日／納品日 %>
	$("input[name = intShiteiDateKubun]").change(function (){
	    asOnchangeShiteiDateRadio(this.value);
	});
	<%'単日指定／範囲指定 %>
	$("input[name = intDateRangeKubun]").change(function (){
	    asOnchangeDateRangeRadio(this.value);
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
'*  更新履歴    : Rev14.5.14　No.12_012 国分(受発注) 新規作成 by 森川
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
	$("input[name=intShiteiDateKubun]").val([csLoadCookie("intShiteiDateKubun", <% = apintShiteiDateKubun %>)]);
	<%'表示制御 %>
	asOnchangeShiteiDateRadio($("input[name=intShiteiDateKubun]:checked").val());
	asOnchangeDateRangeRadio("<%=P_CON_DATE_RANGE_KUBUN_RANGE %>");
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
'*  更新履歴    : Rev14.5.14　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
%>
function afValidateInput(){
	
	<%'発注日/納品日：日付妥当性チェック・未来日付チェック・大小比較チェック %>
	var $xFromY = $("#dateShiteiDateFrom_Y");
	var $xFromM = $("#dateShiteiDateFrom_M");
	var $xFromD = $("#dateShiteiDateFrom_D");
	var $xToY = $("#dateShiteiDateTo_Y");
	var $xToM = $("#dateShiteiDateTo_M");
	var $xToD = $("#dateShiteiDateTo_D");
    <%if apstrComType = CON_ASPIT Then %>
        <%'From年・数値チェック %>
	    if (!cfValidateIsNumeric_jQueryObj($xFromY)) {
		    return false;
	    }
	    <%'From年・範囲チェック %>
	    if (!cfValidateYearRange_jQueryObj($xFromY)) {
		    return false;
	    }
	    if ($("input[name=intDateRangeKubun]:checked").val() == "<%=P_CON_DATE_RANGE_KUBUN_RANGE %>"){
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
	<%'From・妥当性チェック %>
	if (!cfValidateIsDate_jQueryObj($xFromY, $xFromM, $xFromD)) {
		return false;
	}
	if ($("input[name=intShiteiDateKubun]:checked").val() == "<%=P_CON_SHITEI_DATE_HACCHU %>"){
	    <%'From・未来日付チェック %>
	    <%
		Dim xBaseDate	'4時より前は前日を基準日とする'
		xBaseDate = cfIIf(Hour(Now) < 4, cfFormatDateYMD(DateAdd("d", -1, Now)), cfFormatDateYMD(Now))
		%>
		if ($xFromY.val() + "/" + $xFromM.val() + "/" + $xFromD.val() > "<% = xBaseDate %>") {
			alert("発注日に未来日は入力できません。");
			$xFromY.focus();
			return false;
		}
	}
	if ($("input[name=intDateRangeKubun]:checked").val() == "<%=P_CON_DATE_RANGE_KUBUN_RANGE %>"){
	    <%'To・妥当性チェック %>
	    if (!cfValidateIsDate_jQueryObj($xToY, $xToM, $xToD)) {
		    return false;
	    }
	    if ($("input[name=intShiteiDateKubun]:checked").val() == "<%=P_CON_SHITEI_DATE_HACCHU %>"){
	        <%'To・未来日付チェック %>
		    if ($xToY.val() + "/" + $xToM.val() + "/" + $xToD.val() > "<% = xBaseDate %>") {
			    alert("発注日に未来日は入力できません。");
			    $xToY.focus();
			    return false;
		    }
	    }
	    <%'範囲チェック %>
	    if (!cfValidateDateCompare_jQueryObj($xFromY,$xFromM,$xFromD,$xToY,$xToM,$xToD)) {
		    return false;
	    }
	    
	}
	
	
	<%'仕入先コード：コードチェック・半角文字数チェック(20)・大小比較チェック %>
	var $xObj;
	var $xObj2;
	var xMethod = $("#frmKensaku input[name=intShiiresakiCodeShiteiMethod]:checked").val();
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
		$("#strShiiresakiCodeTo").val("");
		break;
	}
	<%'仕入先名：禁則チェック・全角文字数チェック(50) %>
	$xObj = $("#strShiiresakiName");
	cfValidateSQL_jQueryObj($xObj);
	if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
		return false;
	}

	<%'伝票番号：コードチェック・半角文字数チェック(18)・大小比較チェック %>
	var $xObj;
	var $xObj2;
	var xMethod = $("#frmKensaku input[name=intDenpyoNumberShiteiMethod]:checked").val();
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
		$("#strDenpyoNumberTo").val("");
		break;
	}	
	
	
	return true;
}


<%
'************************************************************************
'*	JS関数名    : asChangeKensakuDisplay
'*	機能概要    : 検索条件入力部の表示切替
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev14.5.14　No.12_012 国分(受発注) 新規作成 by 森川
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
'*  更新履歴    : Rev14.5.14　No.12_012 国分(受発注) 新規作成 by 森川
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
'*	機能概要    : 指定日変更時の処理
'*	引数        : 1:発注日選択時　1以外:納品日選択時
'*	備考        : 
'*  更新履歴    : Rev14.5.14　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
%>
function asOnchangeShiteiDateRadio(vFlg) {
	
	var xRangeKubun = $("input[name=intDateRangeKubun]:checked").val();
    var xLbl;
    if (xRangeKubun =="<%=P_CON_DATE_RANGE_KUBUN_RANGE %>"){
        xLbl = "From"
    }else{
        xLbl = ""
    }
	
	if (vFlg == "<%=P_CON_SHITEI_DATE_HACCHU %>"){
	    //【発注日】
	    $("#ShiteiDateLbl").text("発注日");
	    apShiteiDateFrom = cfCreateDateObj("dateShiteiDateFrom","発注日" + xLbl,"","<%=P_CON_MIN_YEAR %>","<%=P_CON_MAX_YEAR %>");
	    apShiteiDateTo   = cfCreateDateObj("dateShiteiDateTo","発注日To","","<%=P_CON_MIN_YEAR %>","<%=P_CON_MAX_YEAR %>");
    }else{
        //【納品日】
        $("#ShiteiDateLbl").text("納品日");
	    apShiteiDateFrom = cfCreateDateObj("dateShiteiDateFrom","納品日" + xLbl,"","<%=P_CON_MIN_YEAR %>","<%=P_CON_MAX_YEAR %>");
	    apShiteiDateTo   = cfCreateDateObj("dateShiteiDateTo","納品日To","","<%=P_CON_MIN_YEAR %>","<%=P_CON_MAX_YEAR %>");
    }
}

<%
'************************************************************************
'*	JS関数名    : asOnchangeDateRangeRadio
'*	機能概要    : 指定日範囲変更時の処理
'*	引数        : 1:単日選択時　1以外:範囲選択時
'*	備考        : 
'*  更新履歴    : Rev14.5.14　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
%>
function asOnchangeDateRangeRadio(vFlg) {
    
    if (vFlg == "<%=P_CON_DATE_RANGE_KUBUN_A_DAY %>"){
	    //【単日指定】
		$("#dateShiteiDateTo_Y").prop("disabled", true);
		$("#dateShiteiDateTo_M").prop("disabled", true);
		$("#dateShiteiDateTo_D").prop("disabled", true);
        $("#imgCalendarOn").hide();
        $("#imgCalendarOff").show();
        <%'カレンダータイトルの変更%>
        switch($("input[name=intShiteiDateKubun]:checked").val()){
            case "<%=P_CON_SHITEI_DATE_HACCHU%>":   <%'【発注日】%>
                apShiteiDateFrom.name = "発注日";
                break;
            case "<%=P_CON_SHITEI_DATE_NOUHIN%>":   <%'【納品日】%>
                apShiteiDateFrom.name = "納品日";
                break;
        }
	}else{
	    //【範囲指定】
		$("#dateShiteiDateTo_Y").prop("disabled", false);
		$("#dateShiteiDateTo_M").prop("disabled", false);
		$("#dateShiteiDateTo_D").prop("disabled", false);
        $("#imgCalendarOn").show();
        $("#imgCalendarOff").hide();
        <%'カレンダータイトルの変更%>
        switch($("input[name=intShiteiDateKubun]:checked").val()){
        case "<%=P_CON_SHITEI_DATE_HACCHU%>":   <%'【発注日】%>
            apShiteiDateFrom.name = "発注日From";
            break;
        case "<%=P_CON_SHITEI_DATE_NOUHIN%>":   <%'【納品日】%>
            apShiteiDateFrom.name = "納品日From";
            break;
        }
	}
}

<%
'************************************************************************
'*  JS関数名    : asChangeCodeShiteiMethod
'*  機能概要    : コード・指定方法の変更時処理
'*  引数        : jrdoName  :ラジオボタンのname
'*  備考        : 無し
'*  更新履歴    : Rev14.5.14　No.12_012 国分(受発注) 新規作成 by 森川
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
'*  更新履歴    : Rev14.5.14　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
%>
function asMeisaiSearch() {
	<%' 明細Divを非表示 %>
	$("#divMeisai").hide();
	$("#divDownload").hide();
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
		(  "../tnf040/meisai_ajax_search.asp"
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
		switch ($("#hidMeisaiSearchResult").val() - 0) {
		case 0:
			<%'明細ParameterObjの初期化 %>
			asConsoleLog("明細ParameterObjの初期化");
			apMeisaiParameter.initialize();
			apMeisaiParameter.addFormDefById("intCurrentPage");
			apMeisaiParameter.addFormDefById("intMeisaiDisplayCount");
			apMeisaiParameter.addFormDefById("strWorkCreateDate");
			apMeisaiParameter.addFormDefById("lngRecordCnt");
			apMeisaiParameter.addFormDefById("hidCurrentPage");
			apMeisaiParameter.addFormDefById("hidMaxPage");
			apMeisaiParameter.addFormDefById("hidDispOrder");
			apMeisaiParameter.addFormDefById("hidDivideKubun");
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
	
	<%'ダウンロードボタン押下後の場合 %>
	if ($("#hidMeisaiDownloadResult").length == 1) {
	    if ($("#hidMeisaiDownloadResult").val() == <%=P_CON_BATCH_DOWNLOAD_SUCCESS %>) {
	        $("#hidMeisaiDownloadResult").val("");
	        <%'form submit %>
	        frmMeisaiDownload.submit();
	    }
	}
}

<%
'************************************************************************
'*	JS関数名    : asReDisplay_MeisaiSearch
'*	機能概要    : 明細再表示処理（明細表示部）
'*	引数        : vObj_Id : イベント発生元オブジェクトのID
'*	備考        : 無し
'*  更新履歴    : Rev14.5.14　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
%>
function asReDisplay_MeisaiSearch(vObj_Id) {
    
    $("#divDownload").hide();
    
	if (vObj_Id != undefined) {
		$("#strSourceId").val(vObj_Id);
		switch (vObj_Id) {
		case "imgPagePrev2_MeisaiSearch":	<%'先頭ページに戻る%>
			$("#hidCurrentPage").val(1);
			break;
		case "imgPagePrev_MeisaiSearch":	<%'前ページに戻る%>
			$("#hidCurrentPage").val($("#intCurrentPage").val() - 1);
			break;
		case "btnReDownLoad":				<%'再ダウンロード%>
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
    $("#divMeisai").load
	    (  "../tnf040/meisai_ajax_search.asp"
	      , xDataMap
	      , function(text, status) {asMeisaiSearch_CallBack(text, status);}
	    );
}

<%
'************************************************************************
'*	JS関数名    : afOnMouseOverButtonImage
'*	機能概要    : 画像マウスオーバーイベント処理
'*	引数        : vbtnType : ボタンタイプ
'*	            : vIdx : インデックス
'*	備考        : 無し
'*  更新履歴    : Rev14.5.14　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
%>
function afOnMouseOverButtonImage(vbtnType, vIdx){
	switch(vbtnType){
	case "<%=P_CON_BUTTON_TYPE_DOWNLOAD_MEISAI %>" :
	    //送信ボタン時（明細）
	    $("#idDownLoad_" + vIdx).attr("src","<%=P_CON_IMG_BTN_DOWNLOAD_ON%>");
	    break;
	case "<%=P_CON_BUTTON_TYPE_REDOWNLOAD_MEISAI %>" :
		//再送信ボタン時（明細）
		$("#idDownLoad_" + vIdx).attr("src","<%=P_CON_IMG_BTN_RE_DOWNLOAD_ON%>");
		break;

	}
}
<%
'************************************************************************
'*	JS関数名    : afOnMouseOutButtonImage
'*	機能概要    : 画像マウスアウトイベント処理
'*	引数        : vbtnType : ボタンタイプ
'*	            : vIdx : インデックス
'*	備考        : 無し
'*  更新履歴    : Rev14.5.14　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
%>
function afOnMouseOutButtonImage(vbtnType, vIdx){
	switch(vbtnType){
	case "<%=P_CON_BUTTON_TYPE_DOWNLOAD_MEISAI %>" :
	    //送信ボタン時（明細）
	    $("#idDownLoad_" + vIdx).attr("src","<%=P_CON_IMG_BTN_DOWNLOAD_OFF%>");
	    break;
	case "<%=P_CON_BUTTON_TYPE_REDOWNLOAD_MEISAI %>" :
		//再送信ボタン時（明細）
		$("#idDownLoad_" + vIdx).attr("src","<%=P_CON_IMG_BTN_RE_DOWNLOAD_OFF%>");
		break;
	}
}

<%
'************************************************************************
'*	JS関数名    : asExecute_DownLoad
'*	機能概要    : ダウンロード処理
'*	引数        : vRecordNumber : 行番号
'*	            : vDivideKubun  : 伝票分割区分（伝票データの場合は"9"）
'*	備考        : 無し
'*  更新履歴    : Rev14.5.14　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
%>
function asExecute_DownLoad(vRecordNumber, vDivideKubun) {
    
    <%'一番上にスクロールさせる %>
	$(window).scrollTop(0);
		
	<%' ajaxWait画像を表示 %>
	afAjaxWaitShow();
	
	<%'パラメータ取得 %>
	var xDataMap = {
		  strLogName		    : "<% = apstrLogName %>"
		 ,strWorkCreateDate     : $("#strWorkCreateDate").val()
		 ,lngRecordNumber  	    : vRecordNumber
		 ,intDivideKubun   	    : vDivideKubun
	}
	
	asDebugShowMap(xDataMap, "asExecute_DownLoad")
	<%' 送信処理用Divをクリア %>
	$("#divDownload").html("");
	<%' Ajax実行 %>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divDownload").load
		(  "../tnf040/meisai_ajax_download.asp"
		  , xDataMap
		  , function(text, status) {asExecute_DownLoad_CallBack(text, status);}
		);
}
function asExecute_DownLoad_CallBack(text, status) {
	<%' セッション切れチェック %>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 %>
	if (status === "success") {
	    switch($("#hidMeisaiDownloadResult").val()){
	        case "<%=P_CON_BATCH_DOWNLOAD_SUCCESS %>"     : <%'正常終了 %>
	            <%'明細を再読み込み %>
	            asReDisplay_MeisaiSearch("intCurrentPage");
	            break;
	        default: <%'異常終了 %>
	            <%'結果表示 %>
	            $("#divDownload").show();
	            afAjaxWaitHide();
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
	    afAjaxWaitHide();
	}
	<%' 検索条件入力部非表示化 %>
	asToggleDivKensaku(false);
	
}



// -->
</script>
<%
End Sub
%>
