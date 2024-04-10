<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
'*              : Rev 18.10.31 全営業所の受注予定照会DL機能(s-895) by 石川
'*              : Rev 23.4.28 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'*              : Rev 24.4.5 V2A9-1037 Fullstar 、チャットBOT埋め込み対応の件(help-11339) by 阿部
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
	'企業セレクトを使用
	Call csIncludeKigyoSelectHeader_Shiiresaki("strKigyoCd", apblnConst_DebugMode)
	'企業検索レイヤーを利用
	Call csIncludeKigyoSearchHeader_Shiiresaki(False, apblnConst_DebugMode)
	'営業所セレクトを使用
	Call csIncludeEigyoshoSelectHeader_Shiiresaki("idEigyoshoSelector", apblnConst_DebugMode)
	'営業所検索レイヤーを利用
	Call csIncludeEigyoshoSearchHeader_Shiiresaki(False, apblnConst_DebugMode)
	'仕分グループセレクト
	Call csIncludeShiwakeGroupSelectHeader_Shiiresaki("strShiwakeGroupCd",apblnConst_DebugMode)
	'配送ﾊﾟﾀｰﾝセレクト
	Call csIncludeShiiresakiHaisouPatternSelectHeader_Shiiresaki("strHaisouPatternCd",apblnConst_DebugMode)
%>

<script type="text/javascript">
<!--


<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼'%>

var apKensakuParameter;
var apMeisaiParameter;
var apNouhinbiFrom;
var apNouhinbiTo;

$(function(){
    //チャットBOT
    (function (c, n, s) {
        if (c[n] === void 0) {c['ULObject'] = n;
            c[n] = c[n] || function () {(c[n].q = c[n].q || []).push(arguments)};
            c[n].l = 1 * new Date();var e = document.createElement('script');
            e.async = 1;e.src = s + "/chatbot.js";
            var t = document.getElementsByTagName('script')[0];t.parentNode.insertBefore(e, t);}
    })(window, 'ul_widget', 'https://support-widget.userlocal.jp');
    ul_widget('init', { 'id': '8b8f9609164a451eb206', 'lg_id': '' });

	<%'ParameterObj取得 '%>
	apKensakuParameter = cfCreateParameterObj("frmKensaku");
	apKensakuParameter.addCookieDef("intOutputTanni");
	apKensakuParameter.addCookieDef("intShokuzaiCodeShiteiMethod");
	apKensakuParameter.addCookieDef("intJuchuKakuteiKubun");
	apKensakuParameter.addCookieDef("intShukeiTanni");
	apKensakuParameter.addCookieDef("intOutputMethod");
	apKensakuParameter.addCookieDef("intOutputOrder");
	apKensakuParameter.addCookieDef("intDisplayTanni");
	apMeisaiParameter = cfCreateParameterObj();
	<%'DateObj取得 '%>
	apNouhinbiFrom = cfCreateDateObj("dateNouhinbiFrom", "<%=apstrNouhinbiLbl %>(From)", "", "<%=cfIIf(apstrComType = CON_ASPIT, 1900, P_CON_MIN_YEAR) %>", "<%=cfIIf(apstrComType = CON_ASPIT, 2999, P_CON_MAX_YEAR) %>");
	apNouhinbiTo = cfCreateDateObj("dateNouhinbiTo", "<%=apstrNouhinbiLbl %>(To)", "", "<%=cfIIf(apstrComType = CON_ASPIT, 1900, P_CON_MIN_YEAR) %>", "<%=cfIIf(apstrComType = CON_ASPIT, 2999, P_CON_MAX_YEAR) %>");
	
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
				if (!afValidateInput()) {
					break;
				}
				
				<%'クッキー値保存 '%>
				apKensakuParameter.saveCookie();
								
				
				<%'検索実行 '%>
				asMeisaiSearch();
				break;
			case "imgCmdPreview":	<%'『プレビュー』（コマンド） '%>
				<%'一番上にスクロールさせる '%>
				$(window).scrollTop(0);
				
				<%'入力検索条件を検証する '%>
				if (!afValidateInput()) {
					break;
				}
				
				<%'クッキー値保存 '%>
				apKensakuParameter.saveCookie();
				
				<%'プレビュー実行 '%>
				asPreview();
				break;
			
			case "imgCmdDownload":	<%'『ダウンロード』（コマンド） '%>
				<%'ダウンロード処理 '%>
				<%'一番上にスクロールさせる '%>
				$(window).scrollTop(0);
				
				<%'クッキー値保存 '%>
				apKensakuParameter.saveCookie();
				
				<%'入力検索条件を検証する '%>
				if (!afValidateInput()) {
					break;
				}
				
				<%'ダウンロード実行 '%>
				asDownload();
				break;
			
			case "imgCmdOrdersByStore":	<%'『店舗別受注状況』（コマンド） '%>
				<%'店舗別受注状況 '%>
				asReDisplay_MeisaiSearch("imgCmdOrdersByStore");
				break;
			
			case "imgCmdOrdersContents": <%'『受注明細』（コマンド） '%>
				<%'受注明細 '%>
				asReDisplay_MeisaiSearch("imgCmdOrdersContents");
			    break;

		    case "imgCmdOrdersInquiry":	<%'『受注照会』（コマンド） '%>
                <%'受注照会 '%>
                <%'一番上にスクロールさせる '%>
                $(window).scrollTop(0);
				
		        <%'クッキー値保存 '%>
				apKensakuParameter.saveCookie();
				
		        frmOrdersInquiry.submit();
		        break;

			case "imgNouhinbiFrom_Calender":	<%' 『納品日(From)』（カレンダー） '%>
				apNouhinbiFrom.showCalendar();
				break;
			case "imgNouhinbiTo_Calender":	<%' 『納品日(To)』（カレンダー） '%>
				apNouhinbiTo.showCalendar();
				break;
			case "imgReset":	<%' 『入力リセット』（ボタン） '%>
				if (confirm(MSG_COMF016)) {
					asInitialize(true);
				}
				break;
		}
		
		<%'全画像ボタンのDisabled解除 '%>
		$(".img_button").prop("disabled", false);
		
	})
	<%'コード・指定方法 '%>
	$("input[name=intShokuzaiCodeShiteiMethod]").click(asChangeShokuzaiCodeShiteiMethod);
	<%'カレンダーの設定 '%>
	$("#dateNouhinbiFrom_Y, #dateNouhinbiFrom_M, #dateNouhinbiFrom_D").change(apNouhinbiFrom.setWeekName);
	$("#dateNouhinbiTo_Y, #dateNouhinbiTo_M, #dateNouhinbiTo_D").change(apNouhinbiTo.setWeekName);
	
	<%'配送ﾊﾟﾀｰﾝ毎の改ページラジオ変更時 '%>
    $("input[name = intKaiPageHaisouPattern]").change(function (){
	    asOnChangeKaiPageHaisouPattern(this.value);
	});
	
	<%'集計単位変更時 '%>
    $("input[name = intShukeiTanni]").change(function (){
	    asOnChangeShukeiTanni(this.value);
	});
	
	<%'出力方法変更時 '%>
    $("input[name = intOutputMethod]").change(function (){
	    asOnChangeOutputMethod(this.value);
	});
	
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
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
'************************************************************************
%>
function asInitialize(vResetFlg) {
	if (vResetFlg) {
		<%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
		frmKensaku.reset();
	}
	<%'クッキー値の適用 '%>
	$("input[name='intOutputTanni']").val([csLoadCookie("intOutputTanni", <% = apintOutputTanni %>)]);
	$("input[name='intShokuzaiCodeShiteiMethod']").val([csLoadCookie("intShokuzaiCodeShiteiMethod", <% = apintShokuzaiCodeMethod %>)]);
	$("input[name='intJuchuKakuteiKubun']").val([csLoadCookie("intJuchuKakuteiKubun", <% = apintJuchuKakuteiKubun %>)]);
	$("input[name='intShukeiTanni']").val([csLoadCookie("intShukeiTanni", <% = apintShukeiTanni %>)]);
	$("input[name='intOutputMethod']").val([csLoadCookie("intOutputMethod", <% = apintOutputMethod %>)]);
	asOnChangeShukeiTanni($("input[name='intShukeiTanni']:checked").val());
	asOnChangeOutputMethod($("input[name='intOutputMethod']:checked").val());
	$("input[name='intOutputOrder']").val([csLoadCookie("intOutputOrder", <% = apintOutputOrder %>)]);
	$("input[name='intDisplayTanni']").val([csLoadCookie("intDisplayTanni", <% = apintDisplayTanni %>)]);
	<%'表示制御 '%>
	asOnChangeKaiPageHaisouPattern($("input[name='intKaiPageHaisouPattern']:checked").val());
	asChangeShokuzaiCodeShiteiMethod();
	apNouhinbiFrom.setWeekName();
	apNouhinbiTo.setWeekName();
	asToggleDivKensaku(true);
		
	if (!vResetFlg) {
		<%'コマンドボタンの表示制御 '%>
		$("img[name=imgCmdSearch]").show();
		$("img[name=imgCmdPreview]").show();
		$("img[name=imgCmdDownload]").show();
		
		<%'コマンド部の横幅調整 '%>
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
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
'************************************************************************
%>
function afValidateInput(){
	
	<%'企業セレクト：必須チェック '%>
	if($("#strKigyoCd").val()==null){
	    alert("企業名を選択してください");
	    csFocus($("#strKigyoCd"));
	    return false;
	}
	
	<%'配送ﾊﾟﾀｰﾝセレクト：必須チェック '%>
	if($("#strHaisouPatternCd").val()==null){
	    alert("配送ﾊﾟﾀｰﾝ名を選択してください");
	    csFocus($("#strHaisouPatternCd"));
	    return false;
	}
	
	<%'更新日付：日付妥当性チェック・大小比較チェック '%>
	var $xFromY = $("#dateNouhinbiFrom_Y");
	var $xFromM = $("#dateNouhinbiFrom_M");
	var $xFromD = $("#dateNouhinbiFrom_D");
	var $xToY = $("#dateNouhinbiTo_Y");
	var $xToM = $("#dateNouhinbiTo_M");
	var $xToD = $("#dateNouhinbiTo_D");
	<%if apstrComType = CON_ASPIT Then %>
        <%'From年・数値チェック %>
	    if (!cfValidateIsNumeric_jQueryObj($xFromY)) {
	        return false;
	    }
	    <%'From年・範囲チェック %>
	    if (!cfValidateYearRange_jQueryObj($xFromY)) {
	        return false;
	    }
	    <%'To年・数値チェック %>
	    if (!cfValidateIsNumeric_jQueryObj($xToY)) {
	        return false;
	    }
	    <%'To年・範囲チェック %>
	    if (!cfValidateYearRange_jQueryObj($xToY)) {
	        return false;
	    }
	<%End If %>
	<%'From・妥当性チェック %>
	if (!cfValidateIsDate_jQueryObj($xFromY, $xFromM, $xFromD)) {
		return false;
	}
	<%'To・妥当性チェック %>
	if (!cfValidateIsDate_jQueryObj($xToY, $xToM, $xToD)) {
		return false;
	}
	<%'日付大小チェック %>
	if (!cfValidateDateCompare_jQueryObj($xFromY,$xFromM,$xFromD,$xToY,$xToM,$xToD)) {
		return false;
	}
	<%'FromTo範囲チェック(1か月以内)' %>
	var jFrom;
	var jTo;
	jFrom = new Date(parseInt($xFromY.val()), $xFromM.val(), $xFromD.val());
	jTo = new Date(parseInt($xToY.val()), $xToM.val()-1, $xToD.val());
	if (jFrom <= jTo){
		csFocus($xFromY);
		alert(MSG_ERR019);
		return false;
	}
	
	<%'コード：コードチェック・半角文字数チェック(13)・大小比較チェック '%>
	var $xObj;
	var $xObj2;
	var xMethod = $("#frmKensaku input[name=intShokuzaiCodeShiteiMethod]:checked").val();
	switch(xMethod) {
	case "<% = G_CON_SHITEI_METHOD_RANGE %>":
	case "<% = G_CON_SHITEI_METHOD_VALUE %>":
	case "<% = G_CON_SHITEI_METHOD_PREFIX_SEARCH %>":
		$xObj = $("#strShokuzaiCodeFrom");
		$xObj2 = $("#strShokuzaiCodeTo");
		cfValidateSQL_jQueryObj($xObj);
		if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj,"",true)) {
			return false;
		}
		if (!cfValidateHankakuLength_jQueryObj($xObj, 13)) {
			return false;
		}
		if (xMethod == "<% = G_CON_SHITEI_METHOD_RANGE %>") {
			cfValidateSQL_jQueryObj($xObj2);
			if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj2,"",true)) {
			    return false;
		    }
		    if (!cfValidateHankakuLength_jQueryObj($xObj2, 13)) {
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
		$xObj = $("#strShokuzaiCode");
		$xObj2 = $("#strShokuzaiCodeTemp");
		cfValidateSQL_jQueryObj($xObj);
		cfConvertToHankaku_jQueryObj($xObj);
		<%'空白削除・配列に分解'%>
		var xArray = $xObj.val().replace(/ |　/g, "").split(/\r\n|\r|\n/);
		xArray = _.filter(xArray, function(str) {return (str != "")});
		$xObj.val(xArray.join("\n"));
		for (var xIdx in xArray) {
			var xTempValue = xArray[xIdx].trim();
			if (xTempValue != "") {
				$xObj2.val(xTempValue);
				if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj2,"",true)) {
			        csFocus($xObj);
			        return false;
		        }
		        if (!cfValidateHankakuLength_jQueryObj($xObj2, 13)) {
			        csFocus($xObj);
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
	<%'食材名称：禁則チェック・全角文字数チェック(50) '%>
	$xObj = $("#strShokuzaiName");
	cfValidateSQL_jQueryObj($xObj);
	if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
		return false;
	}
	
	<%'--*企業セレクト、配送ﾊﾟﾀｰﾝセレクトで"選択無し"が選択されている場合→"選択無し"のみを選択した状態にする' %>
	var xstrKigyo = "," + $("#strKigyoCd").val();
	if (xstrKigyo.indexOf(",0,") >= 0){
	    $("#strKigyoCd").val("0");
	}
	var xstrHaisouPattern = "," + $("#strHaisouPatternCd").val();
	if (xstrHaisouPattern.indexOf(",-999,") >= 0){
	    $("#strHaisouPatternCd").val("-999");
	}
	
	return true;
}


<%'
'************************************************************************
'*	JS関数名    : asChangeKensakuDisplay
'*	機能概要    : 検索条件入力部の表示切替
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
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
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
'************************************************************************
%>
function asToggleDivKensaku(vFlg) {
	$("#divKensaku").toggle(vFlg);
	<%'画像を変更 '%>
	if (vFlg) {
		$("#idSearchLayer").attr("title","検索条件を閉じる")
						   .attr("alt","検索条件を閉じる")
						   .attr("src","<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TJ%>");
						   
	} else {
		$("#idSearchLayer").attr("title","検索条件を開く")
						   .attr("alt","検索条件を開く")
						   .attr("src","<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TJ%>");
	}
}
<%'
'************************************************************************
'*  JS関数名    : asChangeShokuzaiCodeShiteiMethod
'*  機能概要    : コード・指定方法の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
'************************************************************************
%>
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
		break;
	case "<%=G_CON_SHITEI_METHOD_MULTIPLE%>":
		//複数指定
		$("#strShokuzaiCodeFrom").prop("disabled", true).addClass("txtDisabled");
		$("#strShokuzaiCodeTo").prop("disabled", true).addClass("txtDisabled");
		$("#strShokuzaiCode").prop("disabled", false).removeClass("txtDisabled");
		$("#idShokuzaiCodeText").hide();
		$("#idShokuzaiCodeTextArea").show();
		break;
	case "<%=G_CON_SHITEI_METHOD_RANGE%>":
		//範囲指定
		$("#strShokuzaiCodeFrom").prop("disabled", false).removeClass("txtDisabled");
		$("#strShokuzaiCodeTo").prop("disabled", false).removeClass("txtDisabled");
		$("#strShokuzaiCode").prop("disabled", true).addClass("txtDisabled");
		$("#idShokuzaiCodeTextArea").hide();
		$("#idShokuzaiCodeText").show();
		break;
	}
}
<%'
'************************************************************************
'*  JS関数名    : asOnChangeKaiPageHaisouPattern
'*  機能概要    : 配送ﾊﾟﾀｰﾝ毎の改ページラジオ変更時処理
'*  引数        : vValue : ラジオボタン選択値(IN)
'*  備考        : 無し
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
'************************************************************************
%>
function asOnChangeKaiPageHaisouPattern(vValue){
    if (vValue == "1"){
        <%'改ページする場合→配送ﾊﾟﾀｰﾝセレクト活性化' %>
        $("#strHaisouPatternCd").prop("disabled", false);
    }else{
        <%'改ページしない場合→配送ﾊﾟﾀｰﾝセレクト非活性化' %>
        $("#strHaisouPatternCd").val("-999");
        $("#strHaisouPatternCd").prop("disabled", true);
    }
}
<%'
'************************************************************************
'*  JS関数名    : asOnChangeShukeiTanni
'*  機能概要    : 集計単位の変更時処理
'*  引数        : vValue : 集計単位選択値(IN)
'*  備考        : 無し
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
'************************************************************************
%>
function asOnChangeShukeiTanni(vValue){
    if (vValue == "<%=P_CON_SHUKEI_TANNI_KIKAN%>"){
        <%'【期間集計】の場合' %>
        $(".cell_OutputOrder").hide();
        $("#td_OutputMethodRadio").attr("colspan",3);
    } else {
        <%'【納品日単位】の場合' %>
        if ($("input[name='intOutputMethod']:checked").val() != "<%=P_CON_OUTPUT_METHOD_EACH_SHOKUZAI %>"){
            $(".cell_OutputOrder").show();
            $("#td_OutputMethodRadio").attr("colspan",1);
        }
    }
}
<%'
'************************************************************************
'*  JS関数名    : asOnChangeOutputMethod
'*  機能概要    : 出力方法の変更時処理
'*  引数        : vValue : 出力方法選択値(IN)
'*  備考        : 無し
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
'************************************************************************
%>
function asOnChangeOutputMethod(vValue){
    
    switch(vValue){
        case "<%=P_CON_OUTPUT_METHOD_SHOKUZAI_EACH_TENPO %>":
            <%'【食材別・納品先店舗毎】' %>
            $("#OutputMethod_TenpoShokuzai").hide();
            $("#OutputMethod_ShokuzaiTenpo").show();
            $("#intOutputOrder_" + <%=P_CON_OUTPUT_ORDER_NOUHINBI_SHOKUZAI_TENPO %>).prop("checked", true);
            
            if ($("input[name='intShukeiTanni']:checked").val() == "<%=P_CON_SHUKEI_TANNI_NOUHINBI %>"){
                $(".cell_OutputOrder").show();
                $("#td_OutputMethodRadio").attr("colspan",1);
            }
            break;
        case "<%=P_CON_OUTPUT_METHOD_TENPO_EACH_SHOKUZAI %>":
            <%'【納品先店舗別・食材毎】' %>
            $("#OutputMethod_ShokuzaiTenpo").hide();
            $("#OutputMethod_TenpoShokuzai").show();
            $("#intOutputOrder_" + <%=P_CON_OUTPUT_ORDER_NOUHINBI_TENPO_SHOKUZAI %>).prop("checked", true);
            
            if ($("input[name='intShukeiTanni']:checked").val() == "<%=P_CON_SHUKEI_TANNI_NOUHINBI %>"){
                $(".cell_OutputOrder").show();
                $("#td_OutputMethodRadio").attr("colspan",1);
            }
            break;
        case "<%=P_CON_OUTPUT_METHOD_EACH_SHOKUZAI %>":
            <%'【納品先に関わらず・食材毎】' %>
            $(".cell_OutputOrder").hide();
            $("#td_OutputMethodRadio").attr("colspan",3);
            break;
    }
}
<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
'************************************************************************
%>
function asMeisaiSearch() {
	<%' 明細Div・コマンドボタンを非表示 '%>
	$("#divMeisai").hide();
	$("img[name=imgCmdOrdersByStore]").hide();
	$("img[name=imgCmdOrdersContents]").hide();
	<%' ajaxWait画像を表示 '%>
	afAjaxWaitShow();
	<%'パラメータ取得 '%>
	var xDataMap = apKensakuParameter.getDataMap();
	xDataMap["strShiwakeGroupName"] = afAjaxSearch_EscapeSJIS($("#strShiwakeGroupCd :selected").text()) ;
	asDebugShowMap(xDataMap, "asMeisaiSearch")
	<%' 明細Divをクリア '%>
	$("#divMeisai").html(""); 
	<%' Ajax実行 '%>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divMeisai").load
		(  "../tjr240/meisai_ajax_search.asp"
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
		case <% = G_CON_RESULT_CODE_SUCCESSFUL %>:
			
			<%'明細Div・コマンドボタンを表示 '%>
			$("#divMeisai").show();
			switch($("#hidTmpOutputTanni").val()){
			    case "<%=P_CON_OUTPUT_TANNI_KIGYO %>":
			        <%'【企業別受注状況】の場合' %>
			        $("img[name=imgCmdOrdersByStore]").show();
			        $("img[name=imgCmdOrdersContents]").show();
			        break;
			    case "<%=P_CON_OUTPUT_TANNI_TENPO %>":
			        <%'【店舗別受注状況】の場合' %>
			        $("img[name=imgCmdOrdersContents]").show();
			        break;
			}
			<%'明細ParameterObjの初期化 '%>
			asConsoleLog("明細ParameterObjの初期化");
			apMeisaiParameter.initialize();
			apMeisaiParameter.addFormDefById("strWorkCreateDate");
			apMeisaiParameter.addFormDefById("hidNouhinbiLbl");
			apMeisaiParameter.addFormDefById("lngRecordCnt");
			apMeisaiParameter.addFormDefById("strSourceId");
			apMeisaiParameter.addFormDefById("hidKaiPageHaisouPattern");
			apMeisaiParameter.addFormDefById("hidJuchuKakuteiKubun");
			apMeisaiParameter.addFormDefById("hidShukeiTanni");
			apMeisaiParameter.addFormDefById("hidOutputMethod");
			apMeisaiParameter.addFormDefById("hidOutputOrder");
			apMeisaiParameter.addFormDefById("hidDisplayTanni");
			if ($("#hidTmpOutputTanni").val() !="<%=P_CON_OUTPUT_TANNI_MEISAI %>"){
			    var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
			    for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
			        apMeisaiParameter.addFormDefById("blnCheckFlg_" + xIdx);
			        apMeisaiParameter.addFormDefById("hidKigyoCd_" + xIdx);
			        apMeisaiParameter.addFormDefById("hidTenpoCd_" + xIdx);
			        apMeisaiParameter.addFormDefById("hidHaisouPatternCd_" + xIdx);
			        apMeisaiParameter.addFormDefById("hidNouhinbi_" + xIdx);
			    }
			}
			asConsoleLog("明細ParameterObjの初期化完了");
			break;
		case <% = G_CON_RESULT_CODE_NO_DATA %>:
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
'*  JS関数名    : afValidateInput_MeisaiSearch
'*  機能概要    : 入力検索条件を検証する(明細表示部)
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
'************************************************************************
%>
function afValidateInput_MeisaiSearch() {
	var xCheckCnt = 0;  //選択されたチェックボックスの数
    var xOutputTanni = $("#hidTmpOutputTanni").val();
    
    <%'受注明細表示時はチェック不要' %>
    if (xOutputTanni == "<%=P_CON_OUTPUT_TANNI_MEISAI %>"){
        return true;
    }
    
    $(".blnCheckFlg").each(function(){
	    if ($(this).prop("checked")){
            xCheckCnt = xCheckCnt + 1;
	    }
    });
    <%'チェックボックスが一つ以上選択されていること' %>
    if (xCheckCnt == 0){
        if (xOutputTanni == "<%=P_CON_OUTPUT_TANNI_KIGYO %>"){
            alert("1つ以上企業を選択してください");
        }else{
            alert("1つ以上店舗を選択してください");
        }
        
        return false;
    }
	return true;
}

<%'
'************************************************************************
'*	JS関数名    : asReDisplay_MeisaiSearch
'*	機能概要    : 明細再表示処理（明細表示部）
'*	引数        : vObj : イベント発生元オブジェクト
'*	備考        : 無し
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
'************************************************************************
%>
function asReDisplay_MeisaiSearch(vObj_Name) {
	<%'入力値を検証する '%>
    if(!afValidateInput_MeisaiSearch()){
        return;
    }
    
    $("#strSourceId").val(vObj_Name);

    switch (vObj_Name){
        case "imgCmdOrdersByStore":
        case "imgCmdOrdersContents":
	    <%' 明細Div・コマンドボタンを非表示 '%>
	    $("#divMeisai").hide();
	    $("img[name=imgCmdOrdersByStore]").hide();
	    $("img[name=imgCmdOrdersContents]").hide();
	    break;
	}
	<%' ajaxWait画像を表示 '%>
	asConsoleLog("ajaxWait画像を表示");
	afAjaxWaitShow();
	<%' パラメータ取得 '%>
	<%'apMeisaiParameterの初期化(パラメータ項目探索)は、asMeisaiSearch_CallBack内で実施。'%>
	asConsoleLog("パラメータ取得");
	var xDataMap = apMeisaiParameter.getDataMap();
    xDataMap["intKaiPageHaisouPattern"] = xDataMap["hidKaiPageHaisouPattern"];
    xDataMap["intJuchuKakuteiKubun"] = xDataMap["hidJuchuKakuteiKubun"];
	xDataMap["intShukeiTanni"] = xDataMap["hidShukeiTanni"];
	xDataMap["intOutputMethod"] = xDataMap["hidOutputMethod"];
	xDataMap["intOutputOrder"] = xDataMap["hidOutputOrder"];
	xDataMap["intDisplayTanni"] = xDataMap["hidDisplayTanni"];
	
	asConsoleLog("パラメータ取得完了");
	asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch");
	
	<%' Ajax実行 '%>
	asConsoleLog("Ajax実行");
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	switch (vObj_Name){
	    case "imgbtnPDFSelect":
	        <%' 帳票Divをクリア・非表示 '%>
	        $("#divReport").html("");
	        $("#divReport").load
		        (  "../tjr240/preview_ajax.asp"
		          , xDataMap
		          , function(text, status) {asPreview_CallBack(text, status);}
		        );
	        break;
	    case "imgbtnDownloadSub":
	        <%' DL用Divをクリア・非表示 '%>
	        $("#divDownload").html("");
	        $("#divDownload").load
		        (  "../tjr240/download_ajax.asp"
		          , xDataMap
		          , function(text, status) {asDownload_CallBack(text, status);}
		        );
	        break;
	    default:
	        <%' 明細結果Divをクリア '%>
	        asConsoleLog("明細結果Divをクリア");
	        $("#divResult_MeisaiSearch").html("");
	        $("#divResult_MeisaiSearch").load
		        (  "../tjr240/meisai_ajax_search.asp"
		          , xDataMap
		          , function(text, status) {asMeisaiSearch_CallBack(text, status);}
		        );
		    break;
	}
}
<%'
'************************************************************************
'*  JS関数名    : asDownload
'*  機能概要    : ダウンロード実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
'************************************************************************
%>
function asDownload() {
	<%' 明細Div・コマンドボタンを非表示 '%>
	$("#divMeisai").hide();
	$("img[name=imgCmdOrdersByStore]").hide();
	$("img[name=imgCmdOrdersContents]").hide();
	<%' ajaxWait画像を表示 '%>
	afAjaxWaitShow();
	<%'パラメータ取得 '%>
	var xDataMap = apKensakuParameter.getDataMap();
	asDebugShowMap(xDataMap, "asDownload")
	<%' 明細Divをクリア '%>
	$("#divMeisai").html("");
	$("#divDownload").html("");
	<%' Ajax実行 '%>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divDownload").load
		(  "../tjr240/download_ajax.asp"
		  , xDataMap
		  , function(text, status) {asDownload_CallBack(text, status);}
		);
}
function asDownload_CallBack(text, status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 '%>
	if (status === "success") {
		switch ($("#hidDownloadResult").val() - 0) {
		case <% = G_CON_RESULT_CODE_SUCCESSFUL %>:
			asDownloadMeisai();
			break;
		case <% = G_CON_RESULT_CODE_NO_DATA %>:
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


<%'
'************************************************************************
'*  JS関数名    : asDownloadMeisai
'*  機能概要    : ダウンロード処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
'************************************************************************
%>
function asDownloadMeisai() {
	frmDownload.submit();
}



<%'
'************************************************************************
'*  JS関数名    : asPreview
'*  機能概要    : プレビュー前処理(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
'************************************************************************
%>
function asPreview() {
    <%' 明細Div・コマンドボタンを非表示 '%>
	$("#divMeisai").hide();
	$("img[name=imgCmdOrdersByStore]").hide();
	$("img[name=imgCmdOrdersContents]").hide();
	<%' ajaxWait画像を表示 '%>
	afAjaxWaitShow();
	<%' 明細Div、帳票Divをクリア・非表示 '%>
	$("#divMeisai").html("");
	$("#divReport").html("");
	$("#divReport").hide();
	<%' Ajax実行 '%>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	<%'パラメータ取得 '%>
	var xDataMap = apKensakuParameter.getDataMap();
	asDebugShowMap(xDataMap, "asPreview")
	$("#divReport").load
		(  "../tjr240/preview_ajax.asp"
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
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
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
				xUrl = xUrl + "../tjr240/pop_pdf.asp";
				xUrl = xUrl + "?hidPdfFileName=" + xResult.strPdfName;
				xUrl = xUrl + "&hidPdfType=" + xResult.strPdfType;
				var xOption = ""
				xOption = xOption + "width=900,height=600,left=50,top=50";
				xOption = xOption + ",menubar=no,toolbar=no,location=no,status=no,resizable=yes,scrollbars=no";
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
		<%End If%>
		<%'F12開発者ツールのコンソールにエラー内容を出力 '%>
		if (window.console) {
			window.console.log(text);
		}
	}
	<%' ajaxWait画面非表示化 '%>
	afAjaxWaitHide();
}



// -->
</script>
<%
End Sub
%>
