<!-- ouen_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : ouen_js.asp
'*  機能概要    : 応援入力：応援入力画面JavaScript
'*  備考        : 
'*  更新履歴    : Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*              : Rev 14.5.22  勤怠日付切替対応 by 高木
'*              : Rev 15.6.8   応援交通費対応 by 田中
'*              : Rev 15.9.8   №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*              : Rev 15.10.5  部署管理単位が１つ以上店舗単位管理の場合、従業員検索の部署セレクトが店舗連動するように修正 by 吉村
'*              : Rev 15.10.07 №15_035 店舗ごとに部署作成・時間表記対応 部署セレクトの部署管理単位対応 by 佐藤
'*              : Rev 15.11.10 №15_053 勤怠強制更新対応 by 佐藤
'*              : Rev 18.9.26  No.18_049 タイムアウト・内部エラー改善(s-894) by 松尾み
'*              : Rev 20.3.19  No.113  店舗ログオン時応援先店舗に紐付く部署が表示されるようにする改修 by 力久
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No9 by 吉村
'************************************************************************

Sub asCreateOuenJavascript(ByVal vShoriMode)
'************************************************************************
'*  関数名      : Sub asCreateOuenJavascript
'*  機能概要    : 応援入力画面のJavaScript定義
'*  引数        : ByVal vShoriMode：1:初期表示,2:検索結果画面
'*  備考        :
'*  更新履歴    : Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*              : Rev 15.9.8   №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*              : Rev 15.10.5  部署管理単位が１つ以上店舗単位管理の場合、従業員検索の部署セレクトが店舗連動するように修正 by 吉村
'************************************************************************

	Call csIncludeCommonJavascriptHtmlHeader()
	If apintFcMode = 1 Then
		'企業セレクトを使用
		Call csIncludeKigyoSelectHeader()
	End If
	'店舗セレクト・店舗検索を使用
	Call csIncludeTenpoSelectHeader()
	Call csIncludeTenpoSearchHeader()
	'部署セレクトを使用
    Call csIncludeBushoSelectHeader_Param("idBushoSelectorDummy", False)
    '従業員検索レイヤーを利用
    Call csIncludeJugyoinSearchHeader_Param(False, apblnDegugMode, True, False)
	
	'カンマ編集用
	Call cfTextFormatNumber()
%>
<script type="text/javascript" language="JavaScript">
<!--
	history.forward();
	
<%
'************************************************************************
'*  JS関数名    : afAjaxWaitShow
'*  機能概要    : ajaxWait画像の表示
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.5  新規作成 by 吉村
'************************************************************************
%>
function afAjaxWaitShow() {
    $("#Ajax_divWait").show();
}
<%
'************************************************************************
'*  JS関数名    : afAjaxWaitHide
'*  機能概要    : ajaxWait画像の非表示
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.5  新規作成 by 吉村
'************************************************************************
%>
function afAjaxWaitHide() {
	$("#Ajax_divWait").hide();
}
<%'JS関数afAjaxSearch_EscapeSJISの追加'%>
$(function(){
    var script_tag     = document.createElement("script");
    script_tag.type    = "text/javascript";
    script_tag.src     = "../../../food/common_t/js_ajax_escape.js";
    $("body").append(script_tag);
});

<%
	If apblnShowActionBtn Then
	'●●●Javascript関数定義ここから
%>
$(function() {
	// 検索実行ボタン押下時処理
	$("#imgSearchExecute").click(function(){
		asjSearchExecute();
	});
	
	// 新規登録ボタン押下時処理
	$("#imgInsert").click(function(){
		asjInsert();
	});
	
	// 出力条件指定ボタン押下時処理
	$("#idSearchLayer").click(function(){
		asjToggleSearchLayer();
	});
	
	// エラーデータのみ表示チェックボックス選択変更時
	$("#chkOnlyError").click(function(){
		asjChangeOnlyError();
	})

    //部署ｾﾚｸﾄ(Dummy)変更時処理
	$("#idBushoSelectorDummy").change(function(){
	    asjChangeBusho();
	});	

    // 応援先部署不明エラーデータラジオボタン選択変更時
	$("*[name=rdoInputOuenErr]").click(function(){
	    asjChangeOuenError();
	})

	// 検索条件ラジオボタン選択変更時
	$("*[name=rdoSearchJyoken]").click(function(){
		asjChangeSearchJyoken();
	})
	// 対象期間セレクト変更時処理
	$("#idTargetKikanArea select, #idTargetKikanArea input").change(function(){
		asjChangeKikan();
	})
    // 対象期間Toセレクト変更時処理
    $("#idTargetKikanArea_To select, #idTargetKikanArea_To input").change(function(){
        asjChangeKikan_To();
    })

	<%	If apintWebModifyKbn = 2 Then %>
	$("#imgInsert").hide();
	<%	End If %>
	
	// 初期処理
	asjInitialize(true);
	<%	If vShoriMode = 1 Then %>
	    asjToggleSearchLayer();
	<%	End If %>

	<%	If vShoriMode = 2 Then %>
	    $("#divMeisai").show();
	<%	End If %>





})
<%
'************************************************************************
'*	Javascript関数名: asjReset
'*	機能概要		: リセットボタン押下時処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*                  : Rev 15.9.08  №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'************************************************************************
%>
function asjReset() {

    frmKensaku.reset();

	$("#selDispMaxCnt").val(10);
	$("input[name=chkOnlyError]").val([""])
	$("input[name=rdoSearchJyoken]").val(["1"])
	$("#selYear").val(<% = apstrDefGatsudoY %>);
	$("#selMonth").val('<% = apstrDefGatsudoM %>');
	$("#selDay").val('<% = apstrDefDateD %>');
	$("#selYear_To").val(<% = apstrDefGatsudoY %>);
	$("#selMonth_To").val('<% = apstrDefGatsudoM %>');
	$("#selDay_To").val('<% = apstrDefDateD %>');
    $("input[name=rdoInputOuenErr]").val(["1"])

	<%	If apintFcMode = 1 Then %>
	if ($("#idKigyoSelector").size() > 0) {
		$("#idKigyoSelector").val($("#idKigyoSelector>option:first").val());
	}
	<%	End If %>
	$("input[name=rdoInputTenpo]").val(["1"])
	<%	If Not(Trim(CStr(Session("wk_ComType"))) = CON_TENPO) Then %>
	if ($("#idTenpoSelector").size() > 0) {
		$("#idTenpoSelector").val(0);
	}
	<%	End If %>
	$("input[name=rdoShowShainKbn]").val(["9"])
	$("#txtJyugyoin").val("");
	$("#idJyugyoinName").html("");
	$("input[name=rdoSortOrder]").val(["1"])
	asjInitialize(false);
}
<%
'************************************************************************
'*	Javascript関数名: asjInitialize
'*	機能概要		: 初期化時処理
'*	引数			: vFirst：初期表示時フラグ
'*	備考			:
'*	更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'************************************************************************
%>
function asjInitialize(vFirst) {
    asjChangeOnlyError();
	asjChangeSearchJyoken(vFirst);

	<% If cfEqAndroid2() Then 'Android2.x系の場合に処理の追加 %>
	cfPostOpenPopup = function() {
		if ($("#divKensaku").css("display") == "none") {
			asjToggleSearchLayer();
		}
		$("#selDispMaxCnt").hide();
		$("#selYear").hide();
		$("#selMonth").hide();
		$("#selDay").hide();
		<%	If apintFcMode = 1 Then %>
		$("#idKigyoSelector").hide();
		<%	End If %>
		<%	If Not(Trim(CStr(Session("wk_ComType"))) = CON_TENPO) Then %>
		$("#idTenpoSelector").hide();
		<%	End If %>
		$("#imgBtnPrev").hide();
		$("#imgSearchShainNext").hide();
		$("#selPage").hide();
	};
	cfPreClosePopup = function() {
		$("#selDispMaxCnt").show();
		$("#selYear").show();
		$("#selMonth").show();
		$("#selDay").show();
		<%	If apintFcMode = 1 Then %>
		$("#idKigyoSelector").hide();
		<%	End If %>
		<%	If Not(Trim(CStr(Session("wk_ComType"))) = CON_TENPO) Then %>
		$("#idTenpoSelector").show();
		<%	End If %>
		$("#imgBtnPrev").show();
		$("#imgSearchShainNext").show();
		$("#selPage").show();
	};
	<% End If %>

}
<%
'************************************************************************
'*	Javascript関数名: asjToggleSearchLayer
'*	機能概要		: 出力条件指定ボタン押下時処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'************************************************************************
%>
function asjToggleSearchLayer() {
	$("#divKensaku").toggle();
	if ($("#divKensaku").css("display") == "block") {
		$(".divMessageHtmlBlock").html("");
		$("#idSearchLayer").attr("src", "<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TB%>");
		$("#idSearchLayer").attr("alt", "出力条件を非表示にします");
	} else {
		$("#idSearchLayer").attr("src", "<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TB%>");
		$("#idSearchLayer").attr("alt", "出力条件を表示します");
	}
}
<%
'************************************************************************
'*	Javascript関数名: asjChangeBusho
'*	機能概要		: 部署ｾﾚｸﾄ(Dummy)変更時処理
'*	引数			: なし
'*	備考			:
'*                  : Rev 15.9.08  №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*                  : Rev 15.10.07 №15_035 店舗ごとに部署作成・時間表記対応 店舗選択なしの場合の部署管理単位対応 by 佐藤
'************************************************************************
%>
function asjChangeBusho() {

    //部署管理単位
    if ($("#idBushoSelectorDummy_FlagManageBusho").val() == 1) {
        //店舗単位
        $("#idOuenErrArea").show();
        
    } else {
        if ($("#idTenpoSelector").val() != "0") {
            //企業単位
            $("#idOuenErrArea").hide();
        }else{
            if ($("#hidOnlyKigyoBusho").val() == 'True') {
                //企業単位
                $("#idOuenErrArea").hide();
            }else{
                //店舗単位
                $("#idOuenErrArea").show();
            }

        }
    }

    asjChangeOnlyError();

}
<%
'************************************************************************
'*	Javascript関数名: asjChangeOnlyError
'*	機能概要		: エラーデータのみ表示チェックボックス選択変更時処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*                  : Rev 15.9.08 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'************************************************************************
%>
function asjChangeOnlyError() {
    
    
    if ($("#chkOnlyError").checked()) {
        //チェックあり
        $("#idSearchJyokenArea").hide();
        $("#idTargetKikanArea").hide();
        $("#idShowShainKbnArea").hide();
        $("#idTargetKikanArea_To").hide();

        $("#rdoInputOuenErr_1").prop("disabled",false);
        $("#rdoInputOuenErr_2").prop("disabled",false);

        asjChangeSearchJyoken(true);

        asjChangeOuenError();

    } else {
        //チェックなし
        $("#idSearchJyokenArea").show();
        $("#idTargetKikanArea").show();
        $("#idShowShainKbnArea").show();
        $("#idTargetKikanArea_To").hide();

        $("#rdoInputOuenErr_1").prop("disabled",true);
        $("#rdoInputOuenErr_2").prop("disabled",true);

        asjChangeSearchJyoken(true);
    }

}
<%
'************************************************************************
'*	Javascript関数名: asjChangeOuenError
'*	機能概要		: 応援先部署不明エラーデータラジオボタン選択変更時処理
'*	引数			: なし
'*	備考			:
'*                  : Rev 15.9.08 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'************************************************************************
%>
function asjChangeOuenError() {

    if ($("#rdoInputOuenErr_1").checked()) {
        //含める
        $("#idTargetKikanArea").show();
        $("#idTargetKikanArea_Day").show();
        $("#idLabelMonth").html("月");
        $("#idTargetKikanArea_To").show();
        asjChangeKikan_To();

    }else{
        //含めない
        $("#idTargetKikanArea").hide();     
        $("#idTargetKikanArea_To").hide();  

    }


}

<%
'************************************************************************
'*	Javascript関数名: asjChangeSearchJyoken
'*	機能概要		: 検索条件ラジオボタン選択変更時処理
'*	引数			: vKeepFlg：値保持フラグ
'*	備考			:
'*	更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'************************************************************************
%>
function asjChangeSearchJyoken(vKeepFlg) {

    if ($("#rdoSearchJyoken_1").checked()) {
        $("#idTargetKikanArea_Day").hide();
        $("#idLabelMonth").html("月度");
        if (!vKeepFlg) {
            $("#selYear").val($("#hidDefGatsudoY").val());
            $("#selMonth").val($("#hidDefGatsudoM").val());
        }
    } else {
        $("#idTargetKikanArea_Day").show();
        $("#idLabelMonth").html("月");
        if (!vKeepFlg) {
            $("#selYear").val($("#hidDefDateY").val());
            $("#selMonth").val($("#hidDefDateM").val());
            $("#selDay").val($("#hidDefDateD").val());
        }
    }
    asjChangeKikan();

 	
}
<%
'************************************************************************
'*	Javascript関数名: asjChangeKikan
'*	機能概要		: 期間変更時処理。従業員年月日初期値の設定。
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'************************************************************************
%>
function asjChangeKikan() {
	afSetWeekDay();
	if ($("#rdoSearchJyoken_1").checked()) {
		/* 年度開始日取得をやめて、当月初日に固定
		//年度開始日の取得
		var xShimeDay = $("#hidShimeDay").val() - 0;
		if (xShimeDay == 99) {*/
			$("#hidJyugyoinDefaultYear").val($("#selYear").val());
			$("#hidJyugyoinDefaultMonth").val($("#selMonth").val());
			$("#hidJyugyoinDefaultDay").val("01");
		/*} else {
			var xYear = $("#selYear").val() - 0;
			var xMonth = $("#selMonth").val() - 0;
			var xDay = xShimeDay;
			if ($("#hidGatsudoFlg").val() == "1") {
				if (xMonth == 1) {
					xYear -= 1;
					xMonth = 12;
				} else {
					xMonth -= 1;
				}
			}
			var xDate = new Date(xYear, xMonth - 1, xDay);
			xDate.setTime(xDate.getTime() + (24 * 3600 * 1000));
			var xYear;
			if (xDate.getFullYear) {
				xYear = xDate.getFullYear();
			} else {
				xYear = xDate.getYear();
				if (xYear < 1900) xYear += 1900;
				if (xYear < 1950) xYear += 100;
			}
			var xMonth = xDate.getMonth() + 1;
			if (xMonth < 10) {
				xMonth = "0" + xMonth;
			}
			var xDay = xDate.getDate();
			if (xDay < 10) {
				xDay = "0" + xDay;
			}
			$("#hidJyugyoinDefaultYear").val(xYear);
			$("#hidJyugyoinDefaultMonth").val(xMonth);
			$("#hidJyugyoinDefaultDay").val(xDay);
		}*/
	} else {
		$("#hidJyugyoinDefaultYear").val($("#selYear").val());
		$("#hidJyugyoinDefaultMonth").val($("#selMonth").val());
		$("#hidJyugyoinDefaultDay").val($("#selDay").val());
	}
}

<%
'************************************************************************
'*	Javascript関数名: asjChangeKikan_To
'*	機能概要		: 期間TO変更時処理。
'*	引数			: なし
'*	備考			:
'*                  : Rev 15.9.08 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'************************************************************************
%>
function asjChangeKikan_To() {
    cfSetWeekdayName_ById("selYear_To","selMonth_To","selDay_To","idWeekDay_To")

}
<%
'************************************************************************
'*	Javascript関数名: afSetWeekDay
'*	機能概要		: 曜日の設定
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'************************************************************************
%>
function afSetWeekDay() {
	cfSetWeekdayName_ById("selYear","selMonth","selDay","idWeekDay")
}

<%
'************************************************************************
'*	Javascript関数名: asjSearchExecute
'*	機能概要		: 検索実行ボタン押下時処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*  更新履歴		: Rev 14.5.22 勤怠日付切替対応 by 高木
'*                  : Rev 15.9.08  №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'************************************************************************
%>
function asjSearchExecute() {
    var J_MIN_YEAR = 1900;
    var J_MAX_YEAR = 2999;


    <%'テキストの場合の数値チェック%>
	cfConvertToHankaku_ById("selYear");
	if (!cfValidateIsCode_ById("selYear")) {
		return false;
	}
	if ($("#rdoSearchJyoken_2").checked()) {
	    <%'日付の場合：年月日妥当性チェック・未来日チェック%>
	    if (!cfValidateIsDate_ById("selYear", "selMonth", "selDay")) {
	        return false;
	    }

	    //▼ Rev 14.5.22 勤怠日付切替対応 edit 高木
	    //-- 未来日チェック変更（※日付切替区分対応）
	    /*		if (!cfValidateNotFutureDate_ById("selYear", "selMonth", "selDay")) {
                    return false;
                }
        */
	    var xDate = frmKensaku.selYear.value + "/" + frmKensaku.selMonth.value + "/" + frmKensaku.selDay.value;
	    if ($("#hidDate").val() < xDate){
	        alert("未来データの入力できません。");
	        frmKensaku.selYear.focus();
	        return false;
	    }
	    //▲ Rev 14.5.22 勤怠日付切替対応 edit 高木
	}else{

	    //管理者の場合の年の最小値チェック
	    if (frmKensaku.selYear.value < J_MIN_YEAR){
	        frmKensaku.selYear.focus();
	        alert(MSG_ERR012);
	        return false;
	    }	

	    if (J_MAX_YEAR < frmKensaku.selYear.value){
	        frmKensaku.selYear.focus();
	        alert(MSG_ERR012);
	        return false;
	    }

	}


    //応援エラーを含む場合にチェック追加
	if ($("#chkOnlyError").checked() && $("#rdoInputOuenErr_1").checked()) {
	    <%'テキストの場合の数値チェック%>
	    cfConvertToHankaku_ById("selYear_To");
	    if (!cfValidateIsCode_ById("selYear_To")) {
	        return false;
	    }

	    //妥当性チェック
	    <%'日付の場合：年月日妥当性チェック・未来日チェック%>
	    if (!cfValidateIsDate_ById("selYear_To", "selMonth_To", "selDay_To")) {
	        return false;
	    }
	  
	    //未来日チェック
	    var xDate = frmKensaku.selYear_To.value + "/" + frmKensaku.selMonth_To.value + "/" + frmKensaku.selDay_To.value;
	    if ($("#hidDate").val() < xDate){
	        alert("未来データの入力できません。");
	        frmKensaku.selYear_To.focus();
	        return false;
	    }

	    //大小チェク
	    <%'対象期間：大小チェック'%>
		if (!cfValidateDateCompare_jQueryObj($("#selYear"),$("#selMonth"),$("#selDay"),$("#selYear_To"),$("#selMonth_To"),$("#selDay_To"))) {
	        return false;
	    }
	}

	<%'従業員CDの正整数チェック%>
	cfConvertToHankaku_ById("txtJyugyoin");
	if (!cfValidateIsCode_ById("txtJyugyoin")) {
		return false;
	}
	
	frmKensaku.submit();
}
<%
'************************************************************************
'*  JS関数名    : asjInsert
'*  機能概要    : 新規登録ボタン押下時処理
'*  引数        : なし
'*  備考        :
'*  更新履歴    : Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*              : Rev 15.10.5  日付妥当性チェック追加 by 吉村
'*              : Rev 15.10.07 №15_035 店舗ごとに部署作成・時間表記対応 部署セレクトの部署管理単位対応 by 佐藤
'*  		    : Rev 15.11.10 №15_053 勤怠強制更新対応 by 佐藤
'*  		    : Rev 18.9.26  No.18_049 タイムアウト・内部エラー改善(s-894) by 松尾み
'************************************************************************
%>
function asjInsert() {
<%
Select Case apintWebModifyKbn
Case 0	'修正可
Case 1	'P/Aのみ修正可
	%>
	if ($("input[name=rdoShowShainKbn]:checked").val() != 1) {
		alert("従業員にPA選択時のみ入力できます。");
		return false;
	}
	<%
Case 2	'修正不可
	%>
	alert("店舗では入力できません。");
	return false;
	<%
End Select
%>
	if ($("#chkOnlyError").checked()) {
		alert("エラーデータのみ表示時は登録はできません。");
		return false;
	}
	var xKigyoCd		 = $("#idKigyoSelector").val();
	var xNengappi		 = $("#selYear").val() + "/" + $("#selMonth").val();
	if ($("input[name=rdoSearchJyoken]:checked").val() == "2") {
		xNengappi = xNengappi + "/" + $("#selDay").val();
		if (!cfValidateIsDate_jQueryObj($("#selYear"), $("#selMonth"), $("#selDay"))) {
			return false;
		}
	}
	var xInputTenpo		 = $("input[name=rdoInputTenpo]:checked").val();
	var xTenpoIdx		 = $("#idTenpoSelector").val();
	var xDefaultTenpoIdx = $("#idSelect_Tenpo_InitValue").val();
	var xShowShainKbn	 = $("input[name=rdoShowShainKbn]:checked").val();
	var xOnlyKigyoBusho	 = $("#hidOnlyKigyoBusho").val();

	$(".divMessageHtmlBlock").html("");
	$("#divOuenDetailArea").html("");
	// 応援入力詳細を擬似ポップアップ表示
	cfOpenPopup("divOuenDetailArea");

    // ajax設定
	var xDataMap = {
	        Mode         : 0
          , KigyoCd      : xKigyoCd
          , ShainCd      : 0
          , Nengappi     : xNengappi
          , OuenTimeFrom : ""
          , OuenTimeTo   : ""
          , InputTenpo   : xInputTenpo
          , TenpoIdx     : (xTenpoIdx == null) ? xDefaultTenpoIdx : xTenpoIdx
          , ShainKbn     : (xShowShainKbn == 1) ? 1 : 0
          , ShowShainKbn : xShowShainKbn
          , OnlyKigyoBusho : xOnlyKigyoBusho
	}

    // 応援設定画面読込み開始
	csAspitLoad({
	    selector   : "#divOuenDetailArea"
        ,name       : "asjInsert"
        ,url        : "../tbf010/ouen_detail_Ajax.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : afShowPopupDetail_CallBack // 正常系処理
        ,error      : afShowPopupDetail_CallBack // Ajaxエラー時処理
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
	    }
    });
}
<%
'************************************************************************
'*	Javascript関数名: afShowPopupDetail_CallBack
'*	機能概要		: Ajaxコールバック処理
'*	引数			: text:応答テキスト
'*					: status:結果ステータス
'*	備考			:
'*	更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'************************************************************************
%>
function afShowPopupDetail_CallBack(responseText, textStatus, jqXHR) {

	// Wait画像非表示
    $("#Ajax_divWait").hide();

    if (textStatus == "success") {
	    // 通信成功
	} else {
		// 通信失敗
		alert(MSG_ERR010);
		<% If apblnDegugMode Then %>
		alert(text.substring(2880));
		<% End If %>
	}
}
<%
'************************************************************************
'*	Javascript関数名: asjLoadShainSelect
'*	機能概要		: 従業員セレクトの再読み込み処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*  		        : Rev 15.11.10 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
%>
var apShainSelect_LoadFlag  = false;	// ロード中フラグ
function asjLoadShainSelect() {
	var xKigyoCd		 = $("#hidKigyoCd").val();
	var xNengappi		 = $("#selSubDate").val();
	var xTenpoCd		 = $("#selSubOuenMotoTenpo").val();
	var xShowShainKbn	 = $("#hidShowShainKbn").val();
	var xShainCd		 = $("#selSubShain").val();
	
	// ロード中の場合処理を抜ける
	if (apShainSelect_LoadFlag) { return; }
	apShainSelect_LoadFlag = true;
	
	// 従業員セレクト無効化
	$("#selSubShain").attr("disabled", "disabled");
	$("#selSubShain").html("<option value=0></option>")
	

    // Ajax処理実施
	var xDataMap = {
	         KigyoCd      : xKigyoCd
		   , Nengappi     : xNengappi
		   , TenpoCd      : xTenpoCd
		   , ShowShainKbn : xShowShainKbn
		   , ShainCd      : xShainCd
	}   

	csAspitLoad({
	    selector   : "#selSubShain"
        ,name       : "asjLoadShainSelect"
        ,url        : "../tbf010/ouen_detail_shain_Ajax.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            //セレクト無効化解除
            $("#selSubShain").removeAttr("disabled");
            //応援先店舗選択
            asjLoadOuenSakiTenpo();
	    }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
	    }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            apShainSelect_LoadFlag = false;
        }
    });

}
<%
'************************************************************************
'*	Javascript関数名: asjLoadKintaiKihon
'*	機能概要		: 勤怠基本情報の再読み込み処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*                  : Rev 14. 7.16 勤怠データ（退勤時間）の端数処理機能追加 by 安田
'*                  : Rev 15.9.08  №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*  		        : Rev 15.11.10 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
%>
var apKintaiKihon_LoadFlag  = false;	// ロード中フラグ
function asjLoadKintaiKihon() {
	var xKigyoCd		 = $("#hidKigyoCd").val();
	var xTenpoCd		 = $("#selSubOuenMotoTenpo").val();
	
	// ロード中の場合処理を抜ける
	if (apKintaiKihon_LoadFlag) { return; }
	apKintaiKihon_LoadFlag = true;
	
    // Ajax処理実施
	var xDataMap = {
	         KigyoCd  : xKigyoCd
		   , TenpoCd  : xTenpoCd
	}   

	csAspitLoad({
	    selector   : "#idSubKintaiKihon"
        ,name       : "asjLoadKintaiKihon"
        ,url        : "../tbf010/ouen_detail_kintaikihon_Ajax.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            apKintaiKihon_LoadFlag = false;

            asjRoundTimeF("txtSubOuenTimeF",0);
            asjRoundTimeT("txtSubOuenTimeT",1);

            asjOnChangeTenpo();
	    }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
	    }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
	    }
    });



}
<%
'************************************************************************
'*	Javascript関数名: asjLoadOuenSakiTenpoIndex
'*	機能概要		: 応援先の店舗表示順から店舗CDを取得
'*	引数			: なし
'*	備考			:
'*  更新履歴        : Rev 15.9.08  №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*  		        : Rev 15.11.10 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
%>
var apKintaiKihon_LoadFlag  = false;	// ロード中フラグ
function asjLoadOuenSakiTenpoIndex() {
    var xKigyoCd		 = $("#hidKigyoCd").val();
    var xTenpoIndex		 = $("#selSubOuenSakiTenpoCd").val();

    // ロード中の場合処理を抜ける
    if (apKintaiKihon_LoadFlag) { return; }
    apKintaiKihon_LoadFlag = true;
	
    // Ajax処理実施
    var xDataMap = {
        KigyoCd     : xKigyoCd
		  , TenpoIdx    : xTenpoIndex
    }   

    csAspitLoad({
        selector   : "#idHidOuenSakiTenpoCd"
        ,name       : "asjLoadOuenSakiTenpoIndex"
        ,url        : "../tbf010/ouen_detail_tenpocd_Ajax.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
        }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            apKintaiKihon_LoadFlag = false;
        }
    });

}
<%
'************************************************************************
'*	Javascript関数名: asjLoadOuenSakiTenpo
'*	機能概要		: 応援先店舗セレクトの再読み込み処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*	                : Rev 15.6.8   応援交通費対応 by 田中
'*                  : Rev 15.9.08  №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*  		        : Rev 15.11.10 №15_053 勤怠強制更新対応 by 佐藤
'*                  : Rev 20.3.19  No.113  店舗ログオン時応援先店舗に紐付く部署が表示されるようにする改修 by 力久
'************************************************************************
%>
var apOuenSakiTenpoSelect_LoadFlag  = false;	<%'ロード中フラグ %>
function asjLoadOuenSakiTenpo() {
	var xKigyoCd		 = $("#hidKigyoCd").val();
	var xNengappi		 = $("#selSubDate").val();
	var xShainCd		 = $("#selSubShain").val();
	var xSakiTenpoCd	 = $("#selSubOuenSakiTenpoCd").val();


	<%'セレクトボックスでない場合処理を抜ける %>
	if (!cfIsSelectBox("selSubOuenSakiTenpoCd")) { return; }
	

	if (xShainCd == 0) {
		$("#selSubOuenSakiTenpoCd").attr("disabled", "disabled");
		$("#selSubOuenSakiTenpoCd").html("<option value=" + xSakiTenpoCd + "></option>")
		$("#selSubOuenSakiTenpoCd").removeAttr("disabled");
		return;
	}
	
	<%'ロード中の場合処理を抜ける %>
	if (apOuenSakiTenpoSelect_LoadFlag) { return; }
	apOuenSakiTenpoSelect_LoadFlag = true;
	
	<%'応援先店舗セレクト無効化 %>
	$("#selSubOuenSakiTenpoCd").attr("disabled", "disabled");
	$("#selSubOuenSakiTenpoCd").html("<option value=0></option>")
	<%'Ajax処理実施 %>
	var xDataMap = {
	    KigyoCd      : xKigyoCd
		   , Nengappi     : xNengappi
		   , ShainCd      : xShainCd
		   , SakiTenpoCd  : xSakiTenpoCd
	}   

	csAspitLoad({
	    selector   : "#selSubOuenSakiTenpoCd"
        ,name       : "asjLoadOuenSakiTenpo"
        ,url        : "../tbf010/ouen_detail_saki_tenpo_Ajax.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
	        $("#selSubOuenSakiTenpoCd").removeAttr("disabled");
	        $("#selSubOuenSakiTenpoCd").trigger("change");

            //確定した従業員CDで自店交通費と応援交通費を取得設定
	        asjLoadOuenKotuhi();
	    }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
	    }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
	        apOuenSakiTenpoSelect_LoadFlag = false;
	    }
    });



}
<%
'************************************************************************
'*  関数名      : asjLoadOuenKotuhi
'*  機能概要    : 日付/従業員/応援先店舗変更時の交通費再取得処理
'*  引数        : なし
'*  備考        : 自店交通費、応援交通費、交通費支払元を再取得する
'*  更新履歴    : Rev 15.6.8 新規作成 応援交通費対応 by 田中
'*              : Rev 15.9.08 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*              : Rev 15.11.10 №15_053 勤怠強制更新対応 by 佐藤
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No9 by 吉村
'************************************************************************
%>
function asjLoadOuenKotuhi() {
    var xKigyoCd		    = $("#hidKigyoCd").val();
    var xNengappi		    = $("#selSubDate").val();
    var xShainCd		    = $("#selSubShain").val();
    var xMotoTenpoCd	    = $("#selSubOuenMotoTenpo").val();
    var xSakiTenpoCd	    = $("#selSubOuenSakiTenpoCd").val();
    var xJitenKotuhiMstFlg  = $("#hidJitenKotuhiMstFlg").val();
    var xMotoTenpoCdPast    = $("#hidMotoTenpoCdPast").val();
    var xShainCdPast        = $("#hidShainCdPast").val();
    var xHidNengappi        = $("#hidSubDatePast").val();

    <%'Ajax処理実施 %>
    var xDataMap = {
        KigyoCd      : xKigyoCd
		   , Nengappi     : xNengappi
		   , ShainCd      : xShainCd
		   , MotoTenpoCd  : xMotoTenpoCd
		   , SakiTenpoCd  : xSakiTenpoCd
           , JitenKotuhiMstFlg : xJitenKotuhiMstFlg
           , MotoTenpoCdPast : xMotoTenpoCdPast
           , ShainCdPast : xShainCdPast
		   , HidNengappi  : xHidNengappi
    }   

    csAspitLoad({
         selector   : "#idOuenKotuhi"
        ,name       : "asjLoadOuenKotuhi"
        ,url        : "../tbf010/ouen_detail_tenpo_kotuhi_Ajax.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            //自店交通費
        if (xMotoTenpoCdPast == xMotoTenpoCd && xShainCdPast == xShainCd){
            //応援先店舗だけ変わった場合は、自店交通費は保持値のまま
        }else{
            //再取得した情報をセット
            $("#txtJitenKotuhi").val($("#hidJitenKotuhi").val());
        }
            //自店交通費(年月日が変わった場合も)
        if (xNengappi != xHidNengappi){
            //再取得した情報をセット
            $("#txtJitenKotuhi").val($("#hidJitenKotuhi").val());
        }
        asjOnblurJitenKotuhi();
            //応援交通費
        $("#txtSubTravelCost").val($("#hidOuenKotuhi").val());
        asjOnblurSubTravelCost();
            //交通費支払元
        if ($("#hidKotuhiSiharaimoto").val() == 0){
            $("input[name=rdoSubTravelCostKbn]").val(["0"]);

        }else{
            $("input[name=rdoSubTravelCostKbn]").val(["1"]);
        }
            //自店交通費表示制御
        if ($("#hidKotuhiKubun").val() == 1 || $("#hidKotuhiKubun").val() == 2){
            $("#idJitenTitle, #idJitenKingaku, #idJitenNote").removeClass("nodisp");
        }else{
            $("#idJitenTitle, #idJitenKingaku, #idJitenNote").addClass("nodisp");
        }
            //交通費加算区分
        $("#hidKotuhiKasanKubun").val($("#hidKotuhiKasanKubunReget").val());
            //所属店舗
        $("#hidSyainTenpoCd").val($("#hidSyainTenpoCdReget").val());
            //所属部署
        $("#hidSyainBushoCd").val($("#hidSyainBushoCdReget").val());
            //前回応援元店舗
        $("#hidMotoTenpoCdPast").val($("#hidMotoTenpoCdPastReget").val());
            //前回従業員CD
        $("#hidShainCdPast").val($("#hidShainCdPastReget").val());
            //前回年月日
        $("#hidSubDatePast").val($("#hidSubDatePastReget").val());

            //最新の応援先店舗、応援元店舗を比較し、入力制御する
        asjOnChangeTenpo();

    }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
    }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
    }
});



}
<%
'************************************************************************
'*	Javascript関数名: asjOnChangeTenpo
'*	機能概要		: 店舗変更時の処理
'*	引数			: なし
'*	備考			: 応援元店舗と応援先店舗が同一か否かチェックする
'*	更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*                  : Rev 15.9.08 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'************************************************************************
%>
function asjOnChangeTenpo() {

    var xSubOuenMotoTenpoCd = $("#selSubOuenMotoTenpo").val();
    var xSubOuenSakiTenpoCd = $("#hidOuenSakiTenpoCd").val();

    if (xSubOuenMotoTenpoCd == xSubOuenSakiTenpoCd) {
		$("#hidSubTravelCostKbn").removeAttr("disabled");
		$("input[name=rdoSubTravelCostKbn]").val(["0"]);
		$("#rdoSubTravelCostKbn_0").attr("disabled", "disabled");
		$("#rdoSubTravelCostKbn_1").attr("disabled", "disabled");
	} else {
	    $("#hidSubTravelCostKbn").attr("disabled", "disabled");
		$("#rdoSubTravelCostKbn_0").removeAttr("disabled");
		$("#rdoSubTravelCostKbn_1").removeAttr("disabled");
    }

}

<%
'************************************************************************
'*	Javascript関数名: asjOnfocusSubTravelCost
'*	機能概要		: 交通費のフォーカス時処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'************************************************************************
%>
function asjOnfocusSubTravelCost() {
	var xTmp = cfChgStrToNum($("#txtSubTravelCost").val());
	if (xTmp != null) {
		$("#txtSubTravelCost").val(xTmp);
	}
	if (isNaN(xTmp)) {
		$("#txtSubTravelCost").val(0);
	}
}
<%
'************************************************************************
'*	Javascript関数名: asjOnblurSubTravelCost
'*	機能概要		: 交通費のフォーカスロスト時処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*	          		: Rev 15.6.8   応援交通費対応(8桁→5桁) by 田中
'************************************************************************
%>
function asjOnblurSubTravelCost() {
	var xTmp = cfChgStrToNum($("#txtSubTravelCost").val());
	if (xTmp == null || isNaN(xTmp)) {
		$("#txtSubTravelCost").val(0);
	} else {
		cfTextFormatNumber($("#txtSubTravelCost").get()[0],5,0,1,true)
	}
}
<%
'************************************************************************
'*	Javascript関数名: asjOnfocusJitenKotuhi
'*	機能概要		: 自店交通費のフォーカス時処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 15.6.8 新規作成 応援交通費対応 by 田中
'************************************************************************
%>
function asjOnfocusJitenKotuhi() {
    var xTmp = cfChgStrToNum($("#txtJitenKotuhi").val());
    if (xTmp != null) {
        $("#txtJitenKotuhi").val(xTmp);
    }
    if (isNaN(xTmp)) {
        $("#txtJitenKotuhi").val(0);
    }
}
<%
'************************************************************************
'*	Javascript関数名: asjOnblurJitenKotuhi
'*	機能概要		: 自店交通費のフォーカスロスト時処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 15.6.8 新規作成 応援交通費対応 by 田中
'************************************************************************
%>
function asjOnblurJitenKotuhi() {
    var xTmp = cfChgStrToNum($("#txtJitenKotuhi").val());
    if (xTmp == null || isNaN(xTmp)) {
        $("#txtJitenKotuhi").val(0);
    } else {
        cfTextFormatNumber($("#txtJitenKotuhi").get()[0],5,0,1,true)
    }
}
<%
		If vShoriMode = 2 Then
'************************************************************************
'*	Javascript関数名: asjMovePrevPage
'*	機能概要		: ページ遷移：前のデータ
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'************************************************************************
%>
function asjMovePrevPage() {
	frmMeisai.hidPageHoukou.value = 2;
	frmMeisai.submit();
	return true;
}
<%
'************************************************************************
'*	Javascript関数名: asjMoveNextPage
'*	機能概要		: ページ遷移：次のデータ
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'************************************************************************
%>
function asjMoveNextPage() {
	frmMeisai.hidPageHoukou.value = 1;
	frmMeisai.submit();
	return true;
}
<%
'************************************************************************
'*	Javascript関数名: asjMovePage
'*	機能概要		: ページ遷移：指定ページ
'*	引数			: xPage:ページ番号
'*	備考			:
'*	更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'************************************************************************
%>
function asjMovePage(xPage) {
	frmMeisai.hidPageHoukou.value = 1;
	frmMeisai.hidRcdNumber.value = <% = apOuenMaxCount %> * (xPage - 2);
	frmMeisai.submit();
	return true;
}
<%
'************************************************************************
'*	Javascript関数名: afShowPopupDetail
'*	機能概要		: 詳細ポップアップレイヤの表示
'*	引数			: xIdx:行INDEX
'*	備考			:
'*	更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*                  : Rev 15.10.07 №15_035 店舗ごとに部署作成・時間表記対応 部署セレクトの部署管理単位対応 by 佐藤
'*  		        : Rev 15.11.10 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
%>
function afShowPopupDetail(xIdx) {
	var xKigyoCd		 = $("#hidKigyoCd_" + xIdx).val();
	var xShainCd		 = $("#hidShainCd_" + xIdx).val();
	var xNengappi		 = $("#hidNengappi_" + xIdx).val();
	var xOuenTimeFrom	 = $("#hidOuenTimeFrom_" + xIdx).val();
	var xOuenTimeTo		 = $("#hidOuenTimeTo_" + xIdx).val();
	var xInputTenpo		 = $("input[name=rdoInputTenpo]:checked").val();
	var xTenpoIdx		 = $("#idTenpoSelector").val();
	var xShainKbn		 = $("#hidShainKbn_" + xIdx).val();
	var xOnlyKigyoBusho	 = $("#hidOnlyKigyoBusho").val();
	
	$(".divMessageHtmlBlock").html("");
	$("#divOuenDetailArea").html("");
	// 応援入力詳細を擬似ポップアップ表示
	cfOpenPopup("divOuenDetailArea");

    // 応援設定画面読込み開始
	var xDataMap = {
	         Mode         : 1
		   , KigyoCd      : xKigyoCd
		   , ShainCd      : xShainCd
		   , Nengappi     : xNengappi
		   , OuenTimeFrom : xOuenTimeFrom
		   , OuenTimeTo   : xOuenTimeTo
		   , InputTenpo   : xInputTenpo
		   , TenpoIdx     : xTenpoIdx
		   , ShainKbn     : xShainKbn
		   , ShowShainKbn : (xShainKbn == 0) ? 0 : 1
		   , OnlyKigyoBusho : xOnlyKigyoBusho
	}   

	csAspitLoad({
	    selector   : "#divOuenDetailArea"
        ,name       : "afShowPopupDetail"
        ,url        : "../tbf010/ouen_detail_Ajax.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : afShowPopupDetail_CallBack // 正常系処理
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
	    }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
        }
    });

}
<%
'************************************************************************
'*	Javascript関数名: asjDelete
'*	機能概要		: 削除ボタン押下時処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*                  : Rev 15.6.8 応援交通費対応 by 田中
'************************************************************************
%>
function asjDelete() {

    //交通費加算区分判定
    if ($("#hidKotuhiKasanKubun").val() == "1") {
        //保存処理へ
    }else{
        //他の応援データがないとき、自店交通費のセット処理を行う
        if ($("#hidTatenOuenDataCnt").val() == 1) {
            //交通費区分が日単位か日単位(上限あり)の場合
            if ($("#hidKotuhiKubun").val() == 1 || $("#hidKotuhiKubun").val() == 2){
                //自店交通費=0
                if ($("#txtJitenKotuhi").val().replace(/,/g, "") == 0) {
                    if (confirm("自店交通費をマスタからセットしますか？")) {
                        $("#txtJitenKotuhi").val($("#hidJitenKotuhiMst").val());
                    }
                }
            }
        }
    }

	if (!confirm(MSG_COMF004)) {
		return;
	}
	$("#txtJitenKotuhi").val($("#txtJitenKotuhi").val().replace(/,/g, ""));

	frmOuenInput.hidShoriMode.value = 4;
	frmOuenInput.submit();
}
<%
		End If
'************************************************************************
'*	Javascript関数名: asjSave
'*	機能概要		: 保存処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*	                : Rev 15.6.8   応援交通費対応 by 田中
'*                  : Rev 15.9.08 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'************************************************************************
%>
function asjSave() {

	if ($("#selSubShain").size() > 0) {
		// 従業員名：必須チェック
		if ($("#selSubShain").val() == "0") {
			alert("従業員名が未選択です。勤怠データが存在する日付・応援元店舗名を選択してください。");
			$("#selSubDate").focus();
			return false;
		}
	}



	// 交通費：必須チェック・数値チェック・負数チェック・整数チェック・5桁チェック
	asjOnfocusSubTravelCost();
	if (!cfValidateIsBlank_ById("txtSubTravelCost", "交通費")) {
		return false;
	}
	if (!cfValidateIsNumeric2_ById("txtSubTravelCost", 5, 0)) {
		return false;
	}
	if (!cfValidateMinus_ById("txtSubTravelCost")) {
		return false;
	}

	asjOnblurSubTravelCost();
    // 自店交通費：必須チェック・数値チェック・負数チェック・整数チェック・5桁チェック
	asjOnfocusJitenKotuhi();
	if (!cfValidateIsBlank_ById("txtJitenKotuhi", "自店交通費")) {
	    return false;
	}
	if (!cfValidateIsNumeric2_ById("txtJitenKotuhi", 5, 0)) {
	    return false;
	}
	if (!cfValidateMinus_ById("txtJitenKotuhi")) {
	    return false;
	}
	asjOnblurJitenKotuhi();

    //応援先店舗必須チェック
	if ($("#selSubOuenSakiTenpoCd").val() == "0") {
	    alert("応援先店舗名を選択してください。");
	    $("#selSubOuenSakiTenpoCd").focus();
	    return false;
	}

    //部署必須チェック
	if ($("#selSubOuenSakiBusho").val() == null) {
	    alert("部署名を選択してください。");
	    $("#selSubOuenSakiBusho").focus();
	    return false;
	}

    // 開始時刻：必須チェック
	if (!cfValidateIsBlank_ById("txtSubOuenTimeF", "開始時刻")) {
	    return false;
	}
    // 終了時刻：必須チェック
	if (!cfValidateIsBlank_ById("txtSubOuenTimeT", "終了時刻")) {
	    return false;
	}


    //応援先応援元同一チェック
	var xselSubOuenSakiBusho = $("#selSubOuenSakiBusho").val();
	xselSubOuenSakiBusho = xselSubOuenSakiBusho.substring(xselSubOuenSakiBusho.length - 0, 8);
	

	if ($("#selSubOuenMotoTenpo").val() == $("#hidOuenSakiTenpoCd").val() && cfChgStrToNum($("#hidSyainBushoCd").val()) == cfChgStrToNum(xselSubOuenSakiBusho)){
	    alert("所属店舗・所属部署への応援入力はできません。 ");
	    $("#selSubOuenSakiTenpoCd").focus();
	    return false;
    }


    //交通費加算区分判定
	if ($("#hidKotuhiKasanKubun").val() == "1") {
	    //保存処理へ
	}else{
	    //自店交通費が表示されている場合のみ以下チェックを実施
	    if ($("#hidKotuhiKubun").val() == 1 || $("#hidKotuhiKubun").val() == 2){
	        //新規登録時、他店への応援(応援先店舗が所属店舗ではない)の場合、MSG表示
	        if ($("#hidSyainTenpoCd").val() != $("#hidOuenSakiTenpoCd").val() && $("#hidMode").val() == 0){
	            if ($("#txtJitenKotuhi").val().replace(/,/g, "") > 0) {
	                if (confirm("自店交通費をクリアしてもよろしいですか？")) {
	                    $("#hidJitenKotuhi").val(0);
	                    $("#txtJitenKotuhi").val(0);
	                }
	            }
	        }else if ($("#hidSyainTenpoCd").val() != $("#hidOuenSakiTenpoCd").val() && $("#hidMode").val() != 0){
	            //既存登録時、他店への応援(応援先店舗が所属店舗ではない)の場合、MSG表示
	            if ($("#txtJitenKotuhi").val().replace(/,/g, "") > 0) {
	                if (confirm("自店交通費をクリアしてもよろしいですか？")) {
	                    $("#hidJitenKotuhi").val(0);
	                    $("#txtJitenKotuhi").val(0);
	                }
	            }
	        }else{
	        }
	    }
	}

	if (!confirm(MSG_COMF002)) {
		return;
	}

	frmOuenInput.hidShoriMode.value = 3;
	frmOuenInput.submit();
	return true;
}
<%
'************************************************************************
'*	Javascript関数名: asjRoundTimeF
'*	機能概要		: 時間丸め処理(開始時刻)
'*	引数			: xId:開始時間のID
'*					: xRoundFlg:0:切り上げ,1:切り捨て
'*	備考			:
'*	更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*                  : Rev 14. 7.16 勤怠データ（退勤時間）の端数処理機能追加 by 安田
'************************************************************************
%>
function asjRoundTimeF(xId,xRoundFlg) {
    
	var xRoundTime = 1;
	if ($("#hidRoundTimeF").val()) {

		xRoundTime = $("#hidRoundTimeF").val();
	}

	return cfValidateIsTime2_ById(xId, xRoundTime, xRoundFlg);
}

<%
'************************************************************************
'*	Javascript関数名: asjRoundTimeT
'*	機能概要		: 時間丸め処理(終了時刻)
'*	引数			: xId:終了時間のID
'*					: xRoundFlg:0:切り上げ,1:切り捨て
'*	備考			:
'*	更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*                  : Rev 14. 7.16 勤怠データ（退勤時間）の端数処理機能追加 by 安田
'************************************************************************
%>
function asjRoundTimeT(xId,xRoundFlg) {
	var xRoundTime = 1;
	if ($("#hidRoundTimeT").val()) {
		xRoundTime = $("#hidRoundTimeT").val();
	}
	return cfValidateIsTime2_ById(xId, xRoundTime, xRoundFlg);
}
<%
	End If
	'●●●Javascript関数定義ここまで
%>
//-->
</script>
<%
End Sub
%>
