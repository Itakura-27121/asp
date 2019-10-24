<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'*              : Rev14.7.22　受注確定書一括送信機能追加 by 森川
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
			case "imgCmdSearch":	                <%'『検索実行』（コマンド） %>
			case "imgCmdJuchuKakutei_AllTransmit":	<%'『受注確定書一括送信』（コマンド） %>
				<%'一番上にスクロールさせる %>
				$(window).scrollTop(0);
				
				<%'クッキー値保存 %>
				apKensakuParameter.saveCookie();
				
				<%'入力検索条件を検証する %>
				if (!afValidateInput_Search()) {
					break;
				}
				
				<%'明細表示タイプをセット %>
				if (xName == "imgCmdSearch"){
				    $("#hidMeisaiType").val("<%=P_CON_MEISAI_TYPE_SEARCH%>");
				} else {
				    $("#hidMeisaiType").val("<%=P_CON_MEISAI_TYPE_ALLTRANSMIT%>");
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
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'*              : Rev14.7.22　受注確定書一括送信機能追加 by 森川
'*              : Rev15.3.18　検索条件に発注元伝票番号、企業食材コードを追加 by 藤本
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
	asChangeCodeShiteiMethod("intShokuzaiCodeShiteiMethod");
	apShiteiDateFrom.setWeekName();
	apShiteiDateTo.setWeekName();
	if (!vResetFlg) {
		<%'コマンドボタンの表示制御 %>
		$("img[name=imgCmdSearch]").show();
		$("img[name=imgCmdJuchuKakutei_AllTransmit]").show();
		
		<%'コマンド部の横幅調整 %>
		csSetCommandWidth();
		<%if apintBackFlg = 1 Then %>
		    <%'検索条件部を非表示 %>
		    asToggleDivKensaku(false);
		    <%'明細部を表示 %>
		    $("#divMeisai").show();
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
			apMeisaiParameter.addFormDefById("strSourceId");
			asConsoleLog("明細ParameterObjの初期化完了");
		<%Else %>
		    <%'検索条件部を表示 %>
		    asToggleDivKensaku(true);
		<%End if %>
	}
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput_Search
'*  機能概要    : 入力検索条件を検証する
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'*              : Rev15.3.18　検索条件に発注元伝票番号、企業食材コードを追加 by 藤本
'************************************************************************
%>
function afValidateInput_Search(){
	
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
	    <%'大小比較チェック %>
	    if (!cfValidateDateCompare_jQueryObj($xFromY,$xFromM,$xFromD,$xToY,$xToM,$xToD)) {
		    return false;
	    }
	    
	}
	
	<%'仕入先コード：コードチェック・半角文字数チェック(20)・大小比較チェック %>
	if( !afValidateCodeHankakuDaishoChk("ShiiresakiCode",20) ){
		return false;
	}
	
	<%'仕入先名：禁則チェック・全角文字数チェック(50) %>
	$xObj = $("#strShiiresakiName");
	cfValidateSQL_jQueryObj($xObj);
	if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
		return false;
	}

	<%'伝票番号：コードチェック・半角文字数チェック(18)・大小比較チェック %>
	if( !afValidateCodeHankakuDaishoChk("DenpyoNumber",18)){
		return false;
	}
	
	<%'食材コード：コードチェック・半角文字数チェック(自社コード:20文字 / 企業食材コード:13文字)・大小比較チェック %>
	if( $("input[name=intShokuzaiCodeShiteiKubun]:checked").val() == "<% cwStr(P_CON_SHOKUZAI_CODE_JISHA) %>" ){
		if( !afValidateCodeHankakuDaishoChk("ShokuzaiCode",20)) {
			return false;
		}
	}else{
		if( !afValidateCodeHankakuDaishoChk("ShokuzaiCode",13)) {
			return false;
		}
	}
	
	return true;
}


<%
'************************************************************************
'*	JS関数名    : afValidateCodeHankakuDaishoChk
'*	機能概要    : コードチェック・半角文字数チェック(変数：vintMojisu)・大小比較チェック
'*              : の、コード指定部分チェックに共通するチェックを行う
'*	引数        : vstrObjName : 先頭の"str"と末尾の"From","To"を除いたオブジェクトのname
'*	            :  vintMojisu : 半角文字数チェックで使う制限文字数
'*	備考        : 無し
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'*              : Rev15.3.18　検索条件に発注元伝票番号、企業食材コードを追加 by 藤本
'************************************************************************
%>
function afValidateCodeHankakuDaishoChk(vstrObjName,vintMojisu) {
	<%'コードチェック・半角文字数チェック(vintMojisuの値)・大小比較チェック %>
	var $xObj;
	var $xObj2;
	var xMethod = $("#frmKensaku input[name=int" + vstrObjName + "ShiteiMethod]:checked").val();
	switch(xMethod) {
	case "<% = G_CON_SHITEI_METHOD_RANGE %>":
	case "<% = G_CON_SHITEI_METHOD_VALUE %>":
	case "<% = G_CON_SHITEI_METHOD_PREFIX_SEARCH %>":
		$xObj = $("#str" + vstrObjName + "From");
		$xObj2 = $("#str" + vstrObjName + "To");
		cfValidateSQL_jQueryObj($xObj);
		if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj,"",true)) {
			return false;
		}
		if (!cfValidateHankakuLength_jQueryObj($xObj, vintMojisu)) {
			return false;
		}
		if (xMethod == "<% = G_CON_SHITEI_METHOD_RANGE %>") {
			cfValidateSQL_jQueryObj($xObj2);
			if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj2,"",true)) {
				return false;
			}
			if (!cfValidateHankakuLength_jQueryObj($xObj2, vintMojisu)) {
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
		$xObj = $("#str" + vstrObjName);
		$xObj2 = $("#str" + vstrObjName + "Temp");
		cfValidateSQL_jQueryObj($xObj);
		cfConvertToHankaku_jQueryObj($xObj);
		var xArray = $xObj.val().replace(/\r\n/g, ",").replace(/\r/g, ",").replace(/\n/g, ",").split(",");
        xArray = _.filter(xArray, function(str) {return (str != "")});
        $xObj.val(xArray.join("\n"));
		for (var xIdx in xArray) {
			xTempValue = xArray[xIdx].trim();
			if (xTempValue != "") {
				$xObj2.val(xTempValue);
				if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj2,"",true)) {
					$xObj.focus();
					return false;
				}
				if (!cfValidateHankakuLength_jQueryObj($xObj2, vintMojisu)) {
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
		$("#str" + vstrObjName + "To").val("");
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
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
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
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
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
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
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
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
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
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
%>
function asChangeCodeShiteiMethod(jrdoName) {    
    var xTempTextName;
    
    switch (jrdoName){
        case "intShiiresakiCodeShiteiMethod":   <%'仕入先コード %>
            xTempTextName = "ShiiresakiCode";
            break;
        case "intDenpyoNumberShiteiMethod":     <%'発注No %>
            xTempTextName = "DenpyoNumber";
            break;
        case "intShokuzaiCodeShiteiMethod":     <%'食材コード %>
            xTempTextName = "ShokuzaiCode";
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
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'*              : Rev14.7.22　受注確定書一括送信機能追加 by 森川
'************************************************************************
%>
function asMeisaiSearch() {
	<%' 明細Divを非表示 %>
	$("#divMeisai").hide();
	$("#divTransmit").hide();
	<%' ajaxWait画像を表示 %>
	afAjaxWaitShow()
	<%'パラメータ取得 %>
	var xDataMap = apKensakuParameter.getDataMap();
	asDebugShowMap(xDataMap, "asMeisaiSearch")
	<%' 明細Divをクリア %>
	$("#divMeisai").html("");
	$("#divTransmit").html("");
	<%' Ajax実行 %>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divMeisai").load
		(  "../tnf060/meisai_ajax_search.asp"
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
		<%'指定の位置にスクロールさせる（送信後の再表示時以外は一番上） %>
		$(window).scrollTop($("#hidScrollTop").val()-0);
		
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
			apMeisaiParameter.addFormDefById("strSourceId");
			apMeisaiParameter.addFormDefById("hidMeisaiType");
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
	<%'スクロール位置のリセット %>
	$("#hidScrollTop").val(0);
	<%' 検索条件入力部非表示化・ajaxWait画面非表示化 %>
	asToggleDivKensaku(false);
	afAjaxWaitHide();
}

<%
'************************************************************************
'*	JS関数名    : asReDisplay_MeisaiSearch
'*	機能概要    : 明細再表示処理（明細表示部）
'*	引数        : vObj_Id : イベント発生元オブジェクトのID
'*	備考        : 無し
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
%>
function asReDisplay_MeisaiSearch(vObj_Id) {

	if (vObj_Id != undefined) {
		$("#strSourceId").val(vObj_Id);
		switch (vObj_Id) {
		case "imgPagePrev2_MeisaiSearch":	<%'先頭ページに戻る%>
			$("#hidCurrentPage").val(1);
			break;
		case "imgPagePrev_MeisaiSearch":	<%'前ページに戻る%>
			$("#hidCurrentPage").val($("#intCurrentPage").val() - 1);
			break;
		case "btnReTransmission":			<%'再送信%>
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
	$("#divTransmit").hide();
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
	    (  "../tnf060/meisai_ajax_search.asp"
	      , xDataMap
	      , function(text, status) {asMeisaiSearch_CallBack(text, status);}
	    );
}

<%
'************************************************************************
'*	JS関数名    : afOnMouseOverButtonImage
'*	機能概要    : 画像マウスオーバーイベント処理
'*	引数        : vbtnType : ボタンタイプ
'*	            : vSoushinKubun : 送信先区分
'*	            : vIdx : インデックス
'*	備考        : 無し
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
%>
function afOnMouseOverButtonImage(vbtnType, vSoushinKubun, vIdx){
	switch(vbtnType){
	case "<%=P_CON_BUTTON_TYPE_TRANSMIT_MEISAI %>" :
	    //送信ボタン時（明細）
	    $("#idTransmit_" + vSoushinKubun + '_' + vIdx).attr("src","<%=P_CON_IMG_BTN_TRANSMIT_ON%>");
	    break;
	case "<%=P_CON_BUTTON_TYPE_RETRANSMIT_MEISAI %>" :
		//再送信ボタン時（明細）
		$("#idTransmit_" + vSoushinKubun + '_' + vIdx).attr("src","<%=P_CON_IMG_BTN_RE_TRANSMIT_ON%>");
		break;
	case "<%=P_CON_BUTTON_TYPE_TRANSMIT_LAYER %>" :
	    //送信ボタン時（レイヤー）
	    $("#img_Transmit_Layer").attr("src","<%=P_CON_IMG_BTN_TRANSMIT_ON%>");
	    break;
	}
}
<%
'************************************************************************
'*	JS関数名    : afOnMouseOutButtonImage
'*	機能概要    : 画像マウスアウトイベント処理
'*	引数        : vbtnType : ボタンタイプ
'*	            : vSoushinKubun : 送信先区分
'*	            : vIdx : インデックス
'*	備考        : 無し
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
%>
function afOnMouseOutButtonImage(vbtnType, vSoushinKubun, vIdx){
	switch(vbtnType){
	case "<%=P_CON_BUTTON_TYPE_TRANSMIT_MEISAI %>" :
	    //送信ボタン時（明細）
	    $("#idTransmit_" + vSoushinKubun + '_' + vIdx).attr("src","<%=P_CON_IMG_BTN_TRANSMIT_OFF%>");
	    break;
	case "<%=P_CON_BUTTON_TYPE_RETRANSMIT_MEISAI %>" :
		//再送信ボタン時（明細）
		$("#idTransmit_" + vSoushinKubun + '_' + vIdx).attr("src","<%=P_CON_IMG_BTN_RE_TRANSMIT_OFF%>");
		break;
	case "<%=P_CON_BUTTON_TYPE_TRANSMIT_LAYER %>" :
	    //送信ボタン時（レイヤー）
	    $("#img_Transmit_Layer").attr("src","<%=P_CON_IMG_BTN_TRANSMIT_OFF%>");
	    break;
	}
}

<%
'************************************************************************
'*  JS関数名    : asOnclickDenpyoNumber
'*  機能概要    : 伝票番号（リンク）押下時の処理
'*  引数        : vDenpyoNo        : 伝票番号
'*              : vCreateNouhinbi  : 伝票作成時納品日
'*  備考        : TNF070への画面遷移処理
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
%>
function asOnclickDenpyoNumber(vDenpyoNo, vCreateNouhinbi) {
    
    <%'ページ遷移用引数のセット %>
    frmGotoTNF070.hidWkCreateDate.value   = $("#strWorkCreateDate").val();
    frmGotoTNF070.hidDenpyoNo.value       = vDenpyoNo;
    frmGotoTNF070.hidCreateNouhinbi.value = vCreateNouhinbi;
    frmGotoTNF070.hidDispCount.value      = $("#intMeisaiDisplayCount").val();
    frmGotoTNF070.hidCurrentPage.value    = $("#hidCurrentPage").val();
    frmGotoTNF070.hidDispOrder.value      = $("#hidDispOrder").val();
    
    frmGotoTNF070.submit();

}

<%
'************************************************************************
'*  JS関数名    : afConfirm_Transmit
'*  機能概要    : 送信前の確認メッセージを表示する
'*  引数        : vDenpyoNo     : 伝票番号
'*              : vSoushinName  : 送信先区分(FAX/MAIL)
'*              : vMethod       : 送信方法(FAX/MAIL)
'*              : vContact      : 送信先
'*              : vIndex        : 明細インデックス（受注確定書一括送信時に使用）
'*  戻り値      : 確認結果（true/false）
'*  備考        : 無し
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'*              : Rev14.7.22　受注確定書一括送信機能追加 by 森川
'************************************************************************
%>
function afConfirm_Transmit(vDenpyoNo, vSoushinName, vMethod, vContact, vIndex){

    var xMessage;
    var xSoushinInfo;   <%'受注確定書 or 発注書 %>
    
    if ($("#hidMeisaiType").val() == "<%=P_CON_MEISAI_TYPE_SEARCH %>"){
    <%'検索押下時の明細から送信する場合 %>
        if (vSoushinName == "Hacchusaki" ){
            xSoushinInfo = "発注書";
        }else{
            xSoushinInfo = "受注確定書";
        }
        
        xMessage = "下記の内容で" + xSoushinInfo + "を送信してもよろしいですか？\n"
        xMessage = xMessage + "伝票番号：" + vDenpyoNo + "\n"
        xMessage = xMessage + "送信方法：" + vMethod + "\n"
        xMessage = xMessage + "送信先：" + vContact + "\n"
    }else{
    <%'受注確定書一括送信押下時の明細から送信する場合 %>
        xMessage = "下記の内容で受注確定書を送信してもよろしいですか？\n"
        xMessage = xMessage + "受注確定書送信先名：" + $("#hidJuchuKakuteiAll_Soushinsaki_" + vIndex ).val() + "\n"
        xMessage = xMessage + "発注日：" + $("#hidJuchuKakuteiAll_Hacchubi_" + vIndex ).val() + "\n"
        xMessage = xMessage + "納品日：" + $("#hidJuchuKakuteiAll_Nouhinbi_" + vIndex ).val() + "\n"
        xMessage = xMessage + "発注元伝票番号：" + $("#hidJuchuKakuteiAll_ReceivedDenpyoNumber_" + vIndex ).val() + "\n"
        xMessage = xMessage + "送信方法：" + vMethod + "\n"
        xMessage = xMessage + "送信先：" + vContact + "\n"
    }
    
    return confirm(xMessage);
}

<%
'************************************************************************
'*  JS関数名    : asMeisaiTransmit
'*  機能概要    : 送信実行(ajax)
'*  引数        : vSoushinName   : 送信先区分
'*	　　        : vDenpyoNo      : 伝票番号
'*	　　        : vCreateNouhinbi: 伝票作成時納品日
'*	　　        : vKidouKubun    : 起動区分（0:明細 1:レイヤー）
'*  備考        : 無し
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'*              : Rev14.7.22　受注確定書一括送信機能追加 by 森川
'************************************************************************
%>
function asMeisaiTransmit(vSoushinName, vDenpyoNo, vCreateNouhinbi, vKidouKubun) {
	
	<%'スクロール位置の取得 %>
	var xscroll = $(window).scrollTop();
    $("#hidScrollTop").val(xscroll);
    
    <%'一番上にスクロールさせる %>
	$(window).scrollTop(0);
	
	<%' ajaxWait画像を表示 %>
	afAjaxWaitShow();
	<%'送信先情報の取得（レイヤーから起動時のみ） %>
	var jSoushinMethodKubun = 0;
	var jSoushinsaki        = "";
	if (vKidouKubun == "<%=P_CON_TRANSMIT_KIDOU_KUBUN_LAYER %>"){
	    jSoushinMethodKubun = $("#selTransmitMethod").val();
	    jSoushinsaki        = $("#strTransmitLayer_Soushinsaki").val();
	}
	<%'パラメータ取得 %>
	var xDataMap = {
		  strLogName		    : "<% = apstrLogName %>"
		 ,strWorkCreateDate     : $("#strWorkCreateDate").val()
		 ,intMeisaiType         : $("#hidMeisaiType").val()
		 ,strSoushinName   	    : vSoushinName
		 ,strDenpyoNo   	    : vDenpyoNo
		 ,strCreateNouhinbi     : vCreateNouhinbi
		 ,intSoushinMethod      : jSoushinMethodKubun
		 ,strSoushinsaki        : jSoushinsaki
	}
	asDebugShowMap(xDataMap, "asMeisaiTransmit")
	<%' 送信処理用Divをクリア %>
	$("#divTransmit").html("");
	<%' Ajax実行 %>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divTransmit").load
		(  "../tnf060/meisai_ajax_transmit.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiTransmit_CallBack(text, status, vKidouKubun);}
		);
}
function asMeisaiTransmit_CallBack(text, status, vKidouKubun) {
	<%' セッション切れチェック %>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 %>
	if (status === "success") {
	    
	    if (vKidouKubun == "<%=P_CON_TRANSMIT_KIDOU_KUBUN_LAYER %>"){
	        <%'レイヤーを閉じる %>
	        cfClosePopup();
	    }
	    switch($("#hidMeisaiTransmitResult").val()){
	        case "<%=P_CON_BATCH_TRANSMIT_UNPROCESSED %>" : <%'未処理 %>
	            <%'処理結果をﾘﾛｰﾄﾞ %>
	            window.setTimeout(asMeisaiTransmit_ReLoad, 5000);
	            break;
	        case "<%=P_CON_ERROR_CODE_ERROR_ELSE %>" : <%'異常終了 %>
	            $("#divTransmit").show();
	            afAjaxWaitHide();
	            break;
	        default: <%'処理終了 %>
	            <%'明細を再読み込み %>
	            asReDisplay_MeisaiSearch("intCurrentPage");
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

<%
'************************************************************************
'*  JS関数名    : asMeisaiTransmit_ReLoad
'*  機能概要    : 送信処理結果再読み込み(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'*              : Rev14.7.22　受注確定書一括送信機能追加 by 森川
'************************************************************************
%>
function asMeisaiTransmit_ReLoad() {
		
	<%' ajaxWait画像を表示 %>
	afAjaxWaitShow();
	<%'パラメータ取得 %>
	var xDataMap = {
		  strLogName		    : "<% = apstrLogName %>"
		 ,strWorkCreateDate     : $("#strWorkCreateDate").val()
		 ,intMeisaiType         : $("#hidMeisaiType").val()
		 ,strSeverName   	    : $("#hidTransmitServerName").val()
		 ,strDenpyoNo           : $("#hidTransmitDenpyoNumber").val()
		 ,strCreateNouhinbi     : $("#hidTransmitCreateNouhinbi").val()
		 ,strSoushinName        : $("#hidTransmitSoushinName").val()
		 ,strTransmitDate       : $("#hidTransmitDate").val()
	}
	asDebugShowMap(xDataMap, "asMeisaiTransmit_ReLoad")
	<%' 送信処理用Divをクリア %>
	$("#divTransmit").html("");
	<%' Ajax実行 %>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divTransmit").load
		(  "../tnf060/meisai_ajax_transmit.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiTransmit_CallBack(text, status, <%=P_CON_TRANSMIT_KIDOU_KUBUN_MEISAI %>);}
		);
}
<%
'************************************************************************
'*	JS関数名    : afShowTransmitLayer
'*	機能概要    : 送信先指定レイヤ表示
'*	引数        : vSoushinName   : 送信先区分
'*	　　        : vDenpyoNo      : 伝票番号
'*	　　        : vCreateNouhinbi: 伝票作成時納品日
'*              : vIndex        : 明細インデックス（受注確定書一括送信時に使用）
'*	備考        : 無し
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'*              : Rev14.7.22　受注確定書一括送信機能追加 by 森川
'************************************************************************
%>
function afShowTransmitLayer(vSoushinName, vDenpyoNo, vCreateNouhinbi, vIndex) {
	
	<%' 明細Div・新規登録レイヤ・コマンドボタンを非表示 '%>
	$("#idTransmitLayer").hide();
	<%' ajaxWait画像を表示 '%>
	afAjaxWaitShow()
	<%'パラメータ取得 '%>
	var xDataMap = {
		  strLogName		    : "<% = apstrLogName %>"
		 ,strWorkCreateDate     : $("#strWorkCreateDate").val()
		 ,intMeisaiType         : $("#hidMeisaiType").val()
		 ,strSoushinName   	    : vSoushinName
		 ,strDenpyoNo   	    : vDenpyoNo
		 ,strCreateNouhinbi     : vCreateNouhinbi
	}
	if ($("#hidMeisaiType").val() == "<%=P_CON_MEISAI_TYPE_ALLTRANSMIT %>"){
	    xDataMap["intIndex"] = vIndex;
	    xDataMap["strJuchuKakuteiSoushinsakiName"] = afAjaxSearch_EscapeSJIS($("#hidJuchuKakuteiAll_Soushinsaki_" + vIndex ).val());
	    xDataMap["strJuchuKakuteiHacchubi"] = $("#hidJuchuKakuteiAll_Hacchubi_" + vIndex ).val();
	    xDataMap["strJuchuKakuteiNouhinbi"] = $("#hidJuchuKakuteiAll_Nouhinbi_" + vIndex ).val();
	    xDataMap["strJuchuKakuteiReceivedDenpyoNumber"] = $("#hidJuchuKakuteiAll_ReceivedDenpyoNumber_" + vIndex ).val();
	}
	asDebugShowMap(xDataMap, "afShowTransmitLayer")
	<%' 明細Div・レイヤ明細Divをクリア '%>
	$("#idTransmitLayerMeisai").html("");
	<%' Ajax実行 '%>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#idTransmitLayerMeisai").load
		(  "../tnf060/transmit_layer_ajax.asp"
		  , xDataMap
		  , function(text, status) {afShowTransmitLayer_CallBack(text, status);}
		);
}
function afShowTransmitLayer_CallBack(text, status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 '%>
	if (status === "success") {
		<%' レイヤーを表示 '%>
		afShowLayer("idTransmitLayer");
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
