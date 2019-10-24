<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"
%>


<%
Sub asMeisaiJavascript()
'************************************************************************
'*  関数名		: Sub asMeisaiJavascript() 
'*  機能概要	: 明細画面のJavascriptを生成する
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 11.5.6   新規作成 by 鈴木
'*  			: Rev 12.3.27  年月日のプルダウン化 by 吉村
'*  			: Rev 13.4.1 売上ﾎﾟｰﾀﾙ改修（予算達成表示、月度累計の予算比表示の選択機能追加） by 高木
'*				: Rev 15.8.28 コメント入力改修 by 末永
'*				: Rev 16.10.6 No.16_050 売上カレンダーコメント入力数の拡大対応 by 力久
'************************************************************************

	'エラー発生時はJavascriptを読み込まない
	If apintPortal_ErrorCd <> 0 Then Exit Sub
	
	'共通のJavascriptを読み込み
	Call csIncludeKigyoSelectHeader()
	Call csIncludeTenpoPortalSelectHeader()
	Call csIncludeTenpoPortalSearchHeader()
	Call csSetFixKeyCookieDdown()
	Call csFixKeyCookie()
	Call asMeisaiJavascript_Common()
	
%>
<script type="text/javascript">
<!--

$(function(){
	
	<%If (apintPortal_FcMode = 0) And (Trim(CStr(Session("wk_ComType"))) = "4") Then%>
	
	// 自店舗Indexをセット
	agstrMeisai_TenpoCsv = <%= cfGetLogonTenpoIndex(apintPortal_FcMode, Trim(CStr(Session("wk_ComCd"))), Trim(CStr(Session("wk_BrcCd"))), Trim(CStr(Session("LogonId"))), True)%>;
	// カレンダー作成Ajax起動
	afLoadCalendar(0);
	// 日報部作成Ajax起動
	afLoadNippou(0, 0);
	
	<%Else%>
	
	// 選択店舗変更時処理
	$("#idTenpoPortalSelector").change(function(){

		// 出力対象店舗のCSVを取得
		agstrMeisai_TenpoCsv = $(this).val();
		if ($(this).val() == "0") {
			agstrMeisai_TenpoCsv = "";
			$("#idTenpoPortalSelector").find("option").each(function(){
				if ($(this).val() != "0") {
					agstrMeisai_TenpoCsv = agstrMeisai_TenpoCsv + ',' + $(this).val();
				}
			});
			if (agstrMeisai_TenpoCsv != "") {
				agstrMeisai_TenpoCsv = agstrMeisai_TenpoCsv.replace(",", "");
			}
		}
		
		// カレンダー作成Ajax起動
		afLoadCalendar($("#idHidShiftMonth").val());
		// 日報部作成Ajax起動
		afLoadNippou($("#idHidShiftMonth").val(), $("#idHidShiftDay").val());
	})
	
    <%End If%>
    
    // カレンダーのリンククリック時処理
    $(".CalendarLink").live("click", function(){
		var xLinkUrl = $("#hidCalendarLinkUrl_" + $(this).attr("id").split("_")[1]).val();
		var xUriageDate = $("#hidCalendarLinkDate_" + $(this).attr("id").split("_")[1]).val();
		afMovePage(xLinkUrl, xUriageDate);
	});
	// カレンダーのコメントアイコンクリック時処理
    $(".CalendarCommentImage").live("click", function(){
    	var xIndex = $(this).attr("id").split("_")[1];
    	var xUriageDate = $("#hidCalendarLinkDate_" + xIndex).val();
    	afOpenCommentInputArea(xIndex, xUriageDate);
	});
	
    // 日報のリンククリック時処理
    $(".NippouLink").live("click", function(){
		var xLinkUrl = $("#" + $(this).attr("id").replace("Link_", "LinkUrl_")).val();
		var xUriageDate = $("#idHidNippouDate").val();
		afMovePage(xLinkUrl, xUriageDate);
	});
	
	// カレンダー・日報のヘッダ押下字処理
	$(".ShiftButtonPrev").live("click", function(){
		switch ($(this).attr("alt")) {
			case "前の月度へ":
				afLoadCalendar($("#hidCalendarHeaderPrevShiftMonth").val());
				afLoadNippouGatsudo($("#hidCalendarHeaderPrevShiftMonth").val());
				break;
			case "前の日へ":
				if ($("#hidNippouHeaderPrevGatsudoFlg").val() == "true") {
					afLoadCalendar($("#hidNippouHeaderPrevShiftMonth").val());
				}
				afLoadNippou($("#hidNippouHeaderPrevShiftMonth").val(), $("#hidNippouHeaderPrevShiftDay").val());
				break;
		}
	});
	$(".ShiftButtonNext").live("click", function(){
		switch ($(this).attr("alt")) {
			case "次の月度へ":
				afLoadCalendar($("#hidCalendarHeaderNextShiftMonth").val());
				afLoadNippouGatsudo($("#hidCalendarHeaderNextShiftMonth").val());
				break;
			case "次の日へ":
				if ($("#hidNippouHeaderNextGatsudoFlg").val() == "true") {
					afLoadCalendar($("#hidNippouHeaderNextShiftMonth").val());
				}
				afLoadNippou($("#hidNippouHeaderNextShiftMonth").val(), $("#hidNippouHeaderNextShiftDay").val());
				break;
		}
	});
	<%'jQuery.liveはchangeイベントサポートしないのでベタに書く
	'$(".CalendarHeaderSelect").live("change", function(){
	'	afChangeCalendarHeader();
	'});
	'$(".NippouHeaderSelect").live("change", function(){
	'	afChangeNippouHeader();
	'});
	'%>
})

// 再読込みトリガを無効化
function afLoadTrigerOff() {
	$("#idCalendarHeader").find("img").hide();
	$("#idNippouHeader").find("img").hide();
}

// 再読込みトリガを有効化
function afLoadTrigerOn() {
	$("#idCalendarHeader").find("img").show();
	$("#idNippouHeader").find("img").show();
}

//-------------------------------------------------
// カレンダー部セレクトのchangeイベント
//-------------------------------------------------
function afChangeCalendarHeader() {
	var xDefaultMonth = $("#idHidDefaultMonth").val();
	var xDefaultValue = (xDefaultMonth.substr(0, 4) * 12) + (xDefaultMonth.substr(5, 2) - 0);
	var xSelectValue = ($("#idCalendarHeaderY").val() * 12) + ($("#idCalendarHeaderM").val() - 0);
	var xDiffGatsudo = xSelectValue - xDefaultValue;
	afLoadCalendar(xDiffGatsudo);
	afLoadNippouGatsudo(xDiffGatsudo);
}

//-------------------------------------------------
// 日報セレクトのchangeイベント
//-------------------------------------------------
function afChangeNippouHeader() {
	//月度
	var xDefaultValue = ($("#idHidDefaultMonth").val().substr(0, 4) * 12) + ($("#idHidDefaultMonth").val().substr(5, 2) - 0);
	var xSelectGatsudo = cfGetGetudo($("#idNippouHeaderY").val(), $("#idNippouHeaderM").val(), $("#idNippouHeaderD").val(), $("#idHidKessanDay").val(), $("#idHidGatsudoFlag").val());
	var xTmpValue = (xSelectGatsudo.substr(0, 4) * 12) + (xSelectGatsudo.substr(5, 2) - 0);
	var xDiffGatsudo = xTmpValue - xDefaultValue;
	if ($("#hidNippouHeaderShiftMonth").val() - xDiffGatsudo != 0) {
		afLoadCalendar(xDiffGatsudo);
	}
	//日報
	afLoadNippouGatsudo(xDiffGatsudo);
}

//-------------------------------------------------
// カレンダー部HTMLの読込み
//-------------------------------------------------
function afLoadCalendar(xShiftMonth) {
	// 再読込みトリガを無効化
	afLoadTrigerOff();
	// シフト月数を保存
	$("#idHidShiftMonth").val(xShiftMonth);
	// カレンダと連動するグラフ部の再読込み
	afLoadGraph(xShiftMonth);
	// Ajax処理実施
	$.ajaxSetup({timeout:20000, type:"GET"});
	$("#idCalendarWrapper").load
		(  "../taf000/meisai_Ajax_Calendar.asp"
		 , {  hidLogonKigyoCd		: <%= Trim(CStr(Session("wk_ComCd")))%>
			, hidLogonKigyoType		: <%= Trim(CStr(Session("wk_ComType")))%>
			, hidLogonUserId		: '<%= Trim(CStr(Session("LogonID")))%>'
			, hidSelKigyoCd			: afGetSelKigyoCd()
			, hidTenpoIndexCsv		: agstrMeisai_TenpoCsv
			, hidFcMode				: '<%= Right(Trim(CStr(Session("PROCID"))), 1)%>'
			, hidGatsudo			: $("#idHidDefaultMonth").val()
			, hidKessanDay			: $("#idHidKessanDay").val()
			, hidGatsudoFlag		: $("#idHidGatsudoFlag").val()
			, hidShiftMonth			: xShiftMonth
			, hidBunsekiKingaku		: <%= apintMeisai_BunsekiKingaku%>
			, hidFlagSmartPhone		: 0
			, hidDefaultDay			: $("#idHidDefaultDay").val()
			, hidDefDispDateSetting	: $("#idHidDefDispDateSetting").val()
           }
         , function(text, status) {afLoadCalendar_CallBack(text, status);}
        );
}
// カレンダー部HTMLの読込み(コールバック)
function afLoadCalendar_CallBack(text, status) {
	if (!csSessionCheck_Ajax(text)) {return;}
	// 再読込みトリガを有効化
	afLoadTrigerOn();
}

//-------------------------------------------------
// グラフ部HTMLの読込み(カレンダ部と連動)
//-------------------------------------------------
function afLoadGraph(xShiftMonth) {
	// Ajax処理実施
	$.ajaxSetup({timeout:20000, type:"GET"});
	$("#idGraphWrapper").load
		(  "../taf000/meisai_Ajax_Graph.asp"
		 , {  hidLogonKigyoCd    : <%= Trim(CStr(Session("wk_ComCd")))%>
			, hidLogonKigyoType  : <%= Trim(CStr(Session("wk_ComType")))%>
			, hidLogonUserId     : '<%= Trim(CStr(Session("LogonID")))%>'
			, hidSelKigyoCd      : afGetSelKigyoCd()
			, hidTenpoIndexCsv   : agstrMeisai_TenpoCsv
			, hidFcMode          : '<%= Right(Trim(CStr(Session("PROCID"))), 1)%>'
			, hidDefaultYear     : $("#idHidDefaultYear").val()
			, hidDefaultMonth    : $("#idHidDefaultMonth").val()
			, hidNendoStartMonth : $("#idHidNendoStartMonth").val()
			, hidShiftMonth      : xShiftMonth
			, hidBunsekiKingaku  : <%= apintMeisai_BunsekiKingaku%>
           }
         , function(text, status) {afLoadGraph_CallBack(text, status);}
        );
}
// グラフ部HTMLの読込み(コールバック)
function afLoadGraph_CallBack(text, status) {
	if (!csSessionCheck_Ajax(text)) {return;}
}

//-------------------------------------------------
// 日報部HTMLの読込み
//-------------------------------------------------
function afLoadNippouGatsudo(xShiftGatsudo) {
	if ($("#idNippouHeaderY").size() > 0) {
		var xKessanDay = $("#idHidKessanDay").val() - 0;				<%'決算日%>
		var xDefaultDay = $("#idHidDefaultDay").val().substr(8, 2) - 0;	<%'初期表示日付(日)%>
		var xDayValue = $("#idNippouHeaderD").val() - 0;				<%'日報の日付セレクト(日)%>
		var xShiftGatsudo = xShiftGatsudo - 0;
		var xDiffDay;
		if (xDayValue == 99) {
			xDiffDay = 99;
		} else {
			<%'年月特定用の値（0年1月を0として起算）%>
			var xTmpValue = ($("#idHidDefaultDay").val().substr(0, 4) * 12) + ($("#idHidDefaultDay").val().substr(5, 2) - 1);
			if (xKessanDay < xDayValue || xKessanDay == 99) {
				xTmpValue = xTmpValue + xShiftGatsudo;
			} else {
				xTmpValue = xTmpValue + xShiftGatsudo + 1;
			}
			var xDayOfMonth = cfGetDayOfMonth(parseInt(xTmpValue / 12), (xTmpValue % 12) + 1);
			<%'alert("当月：" + parseInt(xTmpValue / 12) + "年" + ((xTmpValue % 12) + 1) + "月は" + xDayOfMonth + "日");%>
			xTmpValue--;
			var xDayOfPrevMonth = cfGetDayOfMonth(parseInt(xTmpValue / 12), (xTmpValue % 12) + 1);
			<%'alert("前月：" + parseInt(xTmpValue / 12) + "年" + ((xTmpValue % 12) + 1) + "月は" + xDayOfPrevMonth + "日");%>
			if (xDayValue > xDayOfMonth) {
				xDayValue = xDayOfMonth;
			}
			if (xDefaultDay < xKessanDay) {
				if (xKessanDay < xDayValue) {
					xDiffDay = xDayValue - (xDefaultDay + xDayOfPrevMonth);
				} else {
					xDiffDay = xDayValue - xDefaultDay;
				}
			} else {
				if (xKessanDay < xDayValue) {
					xDiffDay = xDayValue - xDefaultDay;
				} else {
					xDiffDay = xDayValue - (xDefaultDay - xDayOfPrevMonth);
				}
			}
		}
		afLoadNippou(xShiftGatsudo, xDiffDay)
	} else {
		afLoadNippou(xShiftGatsudo, $("#idHidShiftDay").val())
	}
}
function afLoadNippou(xShiftMonth, xShiftDay) {
	// 再読込みトリガを無効化
	afLoadTrigerOff();
	// シフト日数を保存
	$("#idHidShiftDay").val(xShiftDay);
	// 日報と連動するコメント部の再読込み
	afLoadComment(xShiftMonth, xShiftDay);
	// Ajax処理実施
	$.ajaxSetup({timeout:20000, type:"GET"});
	$("#idNippouWrapper").load
		(  "../taf000/meisai_Ajax_Nippou.asp"
		 , {  hidLogonKigyoCd   : <%= Trim(CStr(Session("wk_ComCd")))%>
			, hidLogonKigyoType : <%= Trim(CStr(Session("wk_ComType")))%>
			, hidLogonUserId    : '<%= Trim(CStr(Session("LogonID")))%>'
			, hidSelKigyoCd     : afGetSelKigyoCd()
			, hidTenpoIndexCsv  : agstrMeisai_TenpoCsv
			, hidFcMode         : '<%= Right(Trim(CStr(Session("PROCID"))), 1)%>'
			, hidDefaultDay     : $("#idHidDefaultDay").val()
			, hidKessanDay      : $("#idHidKessanDay").val()
			, hidShiftMonth     : xShiftMonth
			, hidShiftDay       : xShiftDay
			, hidBunsekiKingaku : <%= apintMeisai_BunsekiKingaku%>
           }
         , function(text, status) {afLoadNippou_CallBack(text, status);}
        );
}
// 日報部HTMLの読込み(コールバック)
function afLoadNippou_CallBack(text, status) {
	if (!csSessionCheck_Ajax(text)) {return;}
	// 再読込みトリガを有効化
	afLoadTrigerOn();
}

//-------------------------------------------------
// コメント部HTMLの読込み(日報部と連動)
//-------------------------------------------------
function afLoadComment(xShiftMonth, xShiftDay) {
	// Ajax処理実施
	$.ajaxSetup({timeout:20000, type:"GET"});
	$("#idCommentWrapper").load
		(  "../taf000/meisai_Ajax_Comment.asp"
		 , {  hidLogonKigyoCd   : <%= Trim(CStr(Session("wk_ComCd")))%>
			, hidLogonKigyoType : <%= Trim(CStr(Session("wk_ComType")))%>
			, hidLogonUserId    : '<%= Trim(CStr(Session("LogonID")))%>'
			, hidSelKigyoCd     : afGetSelKigyoCd()
			, hidTenpoIndexCsv  : agstrMeisai_TenpoCsv
			, hidFcMode         : '<%= Right(Trim(CStr(Session("PROCID"))), 1)%>'
			, hidDefaultDay     : $("#idHidDefaultDay").val()
			, hidShiftMonth     : xShiftMonth
			, hidShiftDay       : xShiftDay
           }
         , function(text, status) {afLoadComment_CallBack(text, status);}
        );
}
// コメント部HTMLの読込み(コールバック)
function afLoadComment_CallBack(text, status) {
	if (!csSessionCheck_Ajax(text)) {return;}
}

//-------------------------------------------------
// コメント入力画面を開く
//-------------------------------------------------
function afOpenCommentInputArea(xIndex, xTargetDay) {
	// コメント入力部を再読込み
	$.ajaxSetup({timeout:20000, type:"GET"});
	$("#idCommentInputBody").load
		(  "../taf000/meisai_Ajax_CommentInput.asp"
		 , {  hidLogonKigyoCd   : <%= Trim(CStr(Session("wk_ComCd")))%>
			, hidLogonKigyoType : <%= Trim(CStr(Session("wk_ComType")))%>
			, hidLogonUserId    : '<%= Trim(CStr(Session("LogonID")))%>'
			, hidFcMode         : '<%= Right(Trim(CStr(Session("PROCID"))), 1)%>'
			, hidTenpoIndex     : agstrMeisai_TenpoCsv
			, hidKessanDay      : $("#idHidKessanDay").val()
			, hidTargetDay      : xTargetDay
			, hidIndex			: xIndex
			, hidWeekDay		: $("#hidCalenderLinkWeekDate_" + xIndex).val()
           }
         , function(text, status) {afOpenCommentInputArea_CallBack(text, status);}
        );
}
// コメント入力部を再読込み(コールバック)
function afOpenCommentInputArea_CallBack(text, status) {
    if (!csSessionCheck_Ajax(text)) {return;}
    //読み込んだコメントの文字数カウント
    $("#idHonbuCommentTextarea").trigger('onkeyup');
    $("#idTenpoCommentTextarea").trigger('onkeyup');
	// コメント入力画面をポップアップ
	cfOpenPopup('idCommentInputWrapper');
}

//-------------------------------------------------
// コメント登録処理
//-------------------------------------------------
function afRegistComment(xHonbuFlag, xTargetTenpoIndex, xTargetDate) {
	// コメントチェック
	var xHonbuFlag;
	var xObj;
	var xIndex = $("#hidCommentIndex").val();
	if (xHonbuFlag == true) {
		xObj = $("#idHonbuCommentTextarea")[0];
		xHonbuFlag = 1;
	} else {
		xObj = $("#idTenpoCommentTextarea")[0];
		xHonbuFlag = 0
	}
	cfValidateSQL_jQueryObj($(xObj));
	if (afValidateZenkakuLength_jQueryObj(xObj, <%cwStr(P_CON_INPUT_COMMENT_LIMIT)%>) == false) {return;}
	var xValue=$(xObj).val();
	while(xValue.charAt(0)==" "||xValue.charAt(0)=="　" || xValue.charAt(0)=="\n"){xValue = xValue.slice(1,99)}
	if ($("#hidCommentUpdDate").val() == "") {
	    if (xValue == ""){
	        alert("コメントを入力してください");
	        csFocus($(xObj));
	        return;
	    }
	}
	if (xValue=="") {
	    if (xHonbuFlag == true) {
	        $("#idHonbuCommentTextarea").val(xValue);
	    } else {
	        $("#idTenpoCommentTextarea").val(xValue);
	    }
	}

	// 登録処理実行
	$.ajaxSetup({timeout:20000, type:"GET"});
	$("#idCommentRegistDummy").load
		(  "../taf000/meisai_Ajax_CommentRegist.asp"
		 , {  hidLogonKigyoCd   : <%= Trim(CStr(Session("wk_ComCd")))%>
			, hidLogonKigyoType : <%= Trim(CStr(Session("wk_ComType")))%>
			, hidLogonUserId    : '<%= Trim(CStr(Session("LogonID")))%>'
			, hidFcMode         : '<%= Right(Trim(CStr(Session("PROCID"))), 1)%>'
			, hidTenpoIndex     : xTargetTenpoIndex
			, hidTargetDay      : xTargetDate
			, hidHonbuFlag      : xHonbuFlag
			, hidComment        : afUriagePortal_EscapeSJIS(xObj.value)
           }
         , function(text, status) {afRegistComment_CallBack(text, status, xIndex);}
        );
}
// コメント入力部を再読込み(コールバック)
function afRegistComment_CallBack(text, status, xIndex) {
	if (!csSessionCheck_Ajax(text)) {return;}
	$("#idCommentRegistDummy").hide();
	if ((status == "success") && (text.indexOf("success") != -1)) {
		// 黒板をリロード
		afLoadComment($("#idHidShiftMonth").val(), $("#idHidShiftDay").val());
		// メッセージ表示
		alert("登録が完了しました");
		//コメントアイコン変更
		if (text.indexOf("check") != -1) {
			$("#idCalendarCommentImage_" + xIndex).attr("src","../taf000/images/comment_exist.gif");
		} else {
			$("#idCalendarCommentImage_" + xIndex).attr("src","../taf000/images/comment_not_exist.gif");
		}
	}
}


// カレンダーツールチップの表示切替
function afCalendarToolTipShow(xCellIndex) {
	var xLeft = window.event.clientX + (document.documentElement.scrollLeft || document.body.scrollLeft);
	var xTop  = window.event.clientY + (document.documentElement.scrollTop  || document.body.scrollTop);
	$("#idCalendarToolTip").css("left", xLeft);
	$("#idCalendarToolTip").css("top",  xTop);
	$("#idCalendarToolTip").html($("#idCalendarCellInfo_" + xCellIndex).html());
	$("#idCalendarToolTip").show();
}
function afCalendarToolTipHide() {
	$("#idCalendarToolTip").hide();
}


// -->
</script>
<%
End Sub
%>


<%
Sub asMeisaiJavascript_ForSmartPhone()
'************************************************************************
'*  関数名		: Sub asMeisaiJavascript_ForSmartPhone() 
'*  機能概要	: 明細画面のJavascriptを生成する(フレーム無し)
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 11.5.6   新規作成 by 鈴木
'*  			: Rev 12.3.27  年月日のプルダウン化 by 吉村
'*				: Rev 15.8.28 コメント入力改修 by 末永
'************************************************************************
	
	'エラー発生時はJavascriptを読み込まない
	If apintPortal_ErrorCd <> 0 Then Exit Sub
	
	'共通のJavascriptを読み込み
	Call csIncludeKigyoSelectHeader()
	Call csIncludeTenpoPortalSelectHeader()
	Call csIncludeTenpoPortalSearchHeader()
	Call csSetFixKeyCookieDdown()
	Call csFixKeyCookie()
	Call asMeisaiJavascript_Common()
%>
<script type="text/javascript">
<!--

$(function(){
	
	<%If (apintPortal_FcMode = 0) And (Trim(CStr(Session("wk_ComType"))) = "4") Then%>
	
	// 自店舗Indexをセット
	agstrMeisai_TenpoCsv = <%= cfGetLogonTenpoIndex(apintPortal_FcMode, Trim(CStr(Session("wk_ComCd"))), Trim(CStr(Session("wk_BrcCd"))), Trim(CStr(Session("LogonId"))), True)%>;
	// カレンダー作成Ajax起動
	afLoadCalendar(0);
	
	<%Else%>
	
	// 選択店舗変更時処理
	$("#idTenpoPortalSelector").change(function(){
		// 出力対象店舗のCSVを取得
		agstrMeisai_TenpoCsv= $(this).val();
		if ($(this).val() == "0") {
			agstrMeisai_TenpoCsv = "";
			$("#idTenpoPortalSelector").find("option").each(function(){
				if ($(this).val() != "0") {
					agstrMeisai_TenpoCsv = agstrMeisai_TenpoCsv + ',' + $(this).val();
				}
			});
			if (agstrMeisai_TenpoCsv != "") {
				agstrMeisai_TenpoCsv = agstrMeisai_TenpoCsv.replace(",", "");
			}
		}
		// カレンダー作成Ajax起動
		afLoadCalendar($("#idHidShiftMonth").val());
	})
	
    <%End If%>

    
})

// 再読込みトリガを無効化
function afLoadTrigerOff() {
	$("#idCalendarHeader img").hide();
}

// 再読込みトリガを有効化
function afLoadTrigerOn() {
	$("#idCalendarHeader img").show();
}

//-------------------------------------------------
// カレンダー部セレクトのchangeイベント
//-------------------------------------------------
function afChangeCalendarHeader() {
	var xDefaultValue = ($("#idHidDefaultMonth").val().substr(0, 4) * 12) + ($("#idHidDefaultMonth").val().substr(5, 2) - 0);
	var xTmpValue = ($("#idCalendarHeaderY").val() * 12) + ($("#idCalendarHeaderM").val() - 0);
	var xDiffGatsudo = xTmpValue - xDefaultValue;
	afLoadCalendar(xDiffGatsudo);
}

//-------------------------------------------------
// カレンダー部HTMLの読込み
//-------------------------------------------------
function afLoadCalendar(xShiftMonth) {
	// 再読込みトリガを無効化
	afLoadTrigerOff();
	// シフト月数を保存
	$("#idHidShiftMonth").val(xShiftMonth);
	// Ajax処理実施
	$.ajaxSetup({timeout:20000, type:"GET"});
	$("#idCalendarWrapper").load
		(  "../taf000/meisai_Ajax_Calendar.asp"
		 , {  hidLogonKigyoCd		: <%= Trim(CStr(Session("wk_ComCd")))%>
			, hidLogonKigyoType		: <%= Trim(CStr(Session("wk_ComType")))%>
			, hidLogonUserId		: '<%= Trim(CStr(Session("LogonID")))%>'
			, hidSelKigyoCd			: 0
			, hidTenpoIndexCsv		: agstrMeisai_TenpoCsv
			, hidFcMode				: '<%= apintPortal_FcMode%>'
			, hidGatsudo			: $("#idHidDefaultMonth").val()
			, hidKessanDay			: $("#idHidKessanDay").val()
			, hidGatsudoFlag		: $("#idHidGatsudoFlag").val()
			, hidShiftMonth			: xShiftMonth
			, hidBunsekiKingaku		: <%= apintMeisai_BunsekiKingaku%>
			, hidFlagSmartPhone		: 1
			, hidDefaultDay			: $("#idHidDefaultDay").val()
			, hidDefDispDateSetting	: $("#idHidDefDispDateSetting").val()
           }
         , function(text, status) {afLoadCalendar_CallBack(text, status);}
        );
}
// カレンダー部HTMLの読込み(コールバック)
function afLoadCalendar_CallBack(text, status) {
	if (!csSessionCheck_Ajax(text)) {return;}
	// 再読込みトリガを有効化
	afLoadTrigerOn();
}


//-------------------------------------------------
// コメント入力画面を開く
//-------------------------------------------------
function afOpenCommentInputArea(xIndex, xTargetDay) {
	// コメント入力部を再読込み
	$.ajaxSetup({timeout:20000, type:"GET"});
	$("#idCommentInputBody").load
		(  "../taf000/meisai_Ajax_CommentInput.asp"
		 , {  hidLogonKigyoCd   : <%= Trim(CStr(Session("wk_ComCd")))%>
			, hidLogonKigyoType : <%= Trim(CStr(Session("wk_ComType")))%>
			, hidLogonUserId    : '<%= Trim(CStr(Session("LogonID")))%>'
			, hidFcMode         : <%= apintPortal_FcMode%>
			, hidTenpoIndex     : agstrMeisai_TenpoCsv
			, hidKessanDay      : $("#idHidKessanDay").val()
			, hidTargetDay      : xTargetDay
			, hidIndex			: xIndex
           }
         , function(text, status) {afOpenCommentInputArea_CallBack(text, status);}
        );
}
// コメント入力部を再読込み(コールバック)
function afOpenCommentInputArea_CallBack(text, status) {
    if (!csSessionCheck_Ajax(text)) {return;}
    //読み込んだコメントの文字数カウント
    $("#idHonbuCommentTextarea").trigger('onkeyup');
    $("#idTenpoCommentTextarea").trigger('onkeyup');
    // コメント入力画面をポップアップ
	cfOpenPopup('idCommentInputWrapper');
	//-- 表示位置調整
	var jTop;
	var xIndex = $("#hidCommentIndex").val();
	if (xIndex != 99){
		$("#idHidClickComment").val(xIndex);
		jTop	= $("#idCalendarCommentImage_" + xIndex).position().top - 50;
		$("#idCommentInputWrapper").css("top",jTop);
	} else {
		xIndex = $("#idHidClickComment").val();
		jTop	= $("#idCalendarCommentImage_" + xIndex).position().top - 50;
		$("#idCommentInputWrapper").css("top",jTop);
	}
}

//-------------------------------------------------
// コメント登録処理
//-------------------------------------------------
function afRegistComment(xHonbuFlag, xTargetTenpoIndex, xTargetDate) {
	// コメントチェック
	var xHonbuFlag;
	var xObj;
	var xIndex = $("#hidCommentIndex").val();
	if (xHonbuFlag == true) {
		xObj = $("#idHonbuCommentTextarea")[0];
		xHonbuFlag = 1;
	} else {
		xObj = $("#idTenpoCommentTextarea")[0];
		xHonbuFlag = 0
	}
	cfValidateSQL_jQueryObj($(xObj));
	if (afValidateZenkakuLength_jQueryObj(xObj, <%cwStr(P_CON_INPUT_COMMENT_LIMIT)%>) == false) {return;}
	var xValue=$(xObj).val();
	while(xValue.charAt(0)==" "||xValue.charAt(0)=="　" || xValue.charAt(0)=="\n"){xValue = xValue.slice(1,99)}
	if ($("#hidCommentUpdDate").val() == "") {
	    if (xValue == ""){
	        alert("コメントを入力してください");
	        csFocus($(xObj));
	        return;
	    }
	}
	if (xValue=="") {
	    if (xHonbuFlag == true) {
	        $("#idHonbuCommentTextarea").val(xValue);
	    } else {
	        $("#idTenpoCommentTextarea").val(xValue);
	    }
	}

	// 登録処理実行
	$.ajaxSetup({timeout:20000, type:"GET"});
	$("#idCommentRegistDummy").load
		(  "../taf000/meisai_Ajax_CommentRegist.asp"
		 , {  hidLogonKigyoCd   : <%= Trim(CStr(Session("wk_ComCd")))%>
			, hidLogonKigyoType : <%= Trim(CStr(Session("wk_ComType")))%>
			, hidLogonUserId    : '<%= Trim(CStr(Session("LogonID")))%>'
			, hidFcMode         : <%= apintPortal_FcMode%>
			, hidTenpoIndex     : xTargetTenpoIndex
			, hidTargetDay      : xTargetDate
			, hidHonbuFlag      : xHonbuFlag
			, hidComment        : afUriagePortal_EscapeSJIS(xObj.value)
           }
         , function(text, status) {afRegistComment_CallBack(text, status, xIndex);}
        );
}
// コメント入力部を再読込み(コールバック)
function afRegistComment_CallBack(text, status, xIndex) {
	if (!csSessionCheck_Ajax(text)) {return;}
	$("#idCommentRegistDummy").hide();
	if ((status == "success") && (text.indexOf("success") != -1)) {
		alert("登録が完了しました");
		//コメントアイコン変更
		if (text.indexOf("check") != -1) {
			$("#idCalendarCommentImage_" + xIndex).attr("src","../taf000/images/comment_exist.gif");
		} else {
			$("#idCalendarCommentImage_" + xIndex).attr("src","../taf000/images/comment_not_exist.gif");
		}
	}
}

// -->
</script>
<%
End Sub
%>





<%
Sub asMeisaiJavascript_Common()
'************************************************************************
'*  関数名		: Sub asMeisaiJavascript_Common() 
'*  機能概要	: 明細画面のJavascriptを生成する(共通)
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 11.5.6 新規作成 by 鈴木
'*  			: Rev 13.1.16  直営/FC別の表示機能追加 by 井上
'*				: Rev 15.8.28 コメント入力改修 by 末永
'************************************************************************
%>
<script type="text/javascript">
<!--

$(function(){
	var xCommentIdx;	
	// コメント入力の前へボタン押下時処理
	$("#idCommentInputHeader_Prev input").live("click", function(){
		$(this).attr("disabled", true);
		$("#idCommentInputHeader_Next input").attr("disabled", true);
		<% If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then %>
			afOpenCommentInputArea(parseInt($("#hidCommentIndex").val()) - 1, $("#hidCommentPrevDate").val(),99);
		<% Else %>
			if ($("#hidCommentWeekDay").val() == 1) {
				xCommentIdx = parseInt($("#hidCommentIndex").val()) - 2
			} else {
				xCommentIdx = parseInt($("#hidCommentIndex").val()) - 1
			}
			afOpenCommentInputArea(xCommentIdx,$("#hidCommentPrevDate").val());
		<% End If %>
	});
	// コメント入力の次へボタン押下時処理
	$("#idCommentInputHeader_Next input").live("click", function(){
		$(this).attr("disabled", true);
		$("#idCommentInputHeader_Prev input").attr("disabled", true);
		<% If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then %>
			afOpenCommentInputArea(parseInt($("#hidCommentIndex").val()) + 1, $("#hidCommentNextDate").val(),99);
		<% Else %>
			if ($("#hidCommentWeekDay").val() == 7) {
				xCommentIdx = parseInt($("#hidCommentIndex").val()) + 2
			} else {
				xCommentIdx = parseInt($("#hidCommentIndex").val()) + 1
			}
			afOpenCommentInputArea(xCommentIdx,$("#hidCommentNextDate").val());
		<% End If %>
	});
	// コメント入力の更新ボタン押下時処理
	$("#idCommentInputUpdateWrapper img").live("click", function(){
		var xHonbuFlag  = ($("#hidCommentHonbuFlag").val() == "true");
		var xTenpoIndex = $("#hidCommentTenpoIndex").val();
		var xTargetDate = $("#hidCommentTargetDate").val();
		afRegistComment(xHonbuFlag, xTenpoIndex, xTargetDate);
	});
	
})

// 表示中の店舗IndexのCsv
var agstrMeisai_TenpoCsv;

// ドリルダウン用にクッキー値保存
function afSetDDownCookie(xUriageDate) {
	kensakudata = new Array(); 
	kensakudata['selFromYear']    = xUriageDate.split("/")[0];
	kensakudata['selFromMonth']   = xUriageDate.split("/")[1];
	kensakudata['selFromDay']     = xUriageDate.split("/")[2];
	kensakudata['selToYear']      = xUriageDate.split("/")[0];
	kensakudata['selToMonth']     = xUriageDate.split("/")[1];
	kensakudata['selToDay']       = xUriageDate.split("/")[2];
	kensakudata['rdoDateJyoken']  = 3;
	kensakudata['rdoDateKikan']   = 1;
	kensakudata['rdoShuturyoku']  = 0;
	kensakudata['KigyoCd']        = afGetSelKigyoCd();
	kensakudata['TenpoCd']        = agstrMeisai_TenpoCsv;
	kensakudata['TenpoList']      = $("#idSelect_Tenpo_InitTenpoList").val();
	<% If (apintPortal_FcMode = 0) And (Trim(CStr(Session("wk_ComType"))) <> "4") Then%>
		kensakudata['TenpoSelectKbn']  = $("#idTenpoPortalSelector option:selected").attr("name").split("_")[1];
		kensakudata['TenpoFcKigyokei'] = $("#idTenpoPortalSelector option:selected").attr("name").split("_")[2];
		kensakudata['MeisaiselKigyo']  = $("#idTenpoSelectOption_0_" + agstrMeisai_TenpoCsv.split(",")[0]).attr("name").split("_")[2];
		kensakudata['MeisaiselTenpo']  = $("#idTenpoSelectOption_0_" + agstrMeisai_TenpoCsv.split(",")[0]).attr("name").split("_")[3];
	<% ElseIf (apintPortal_FcMode <> 0) Then %>
		kensakudata['MeisaiselKigyo']  = $("#idTenpoSelectOption_" + agstrMeisai_TenpoCsv.split(",")[0]).attr("name").split("_")[1];
		kensakudata['MeisaiselTenpo']  = $("#idTenpoSelectOption_" + agstrMeisai_TenpoCsv.split(",")[0]).attr("name").split("_")[2];
	<% End If %>
	kensakudata['nextSearchExecuteFlg'] = 1;
	kensakudata['hidMasterStartDate'] = $("#idHidKitenDay").val();
	csSetCookieDdown(kensakudata, 0, 0);
}

// 他画面への遷移
function afMovePage(xLinkUrl, xUriageDate) {
	afSetDDownCookie(xUriageDate);
	// 遷移フォームを実行
	frmJump.action = xLinkUrl;
	frmJump.submit();
}

// 選択中の企業CDを取得
function afGetSelKigyoCd() {
	if ($("#idKigyoSelector").size() != 0) {
		return $("#idKigyoSelector").val();
	} else {
		return 0;
	}
}
    
<%
'************************************************************************
'*	JS関数名    : asWordsCount
'*	機能概要    : コメント文字数のカウント
'*	引数        : vValue : コメント
'*	備考        : 無し
'*  更新履歴    : Rev 16.10.6 新規作成 by 力久
'************************************************************************
%>
function asWordsCount(vValue){
    var xByteLength = afCountLength(vValue);
    var xBigCount = xByteLength - vValue.length;
    var xSmallCount = vValue.length - xBigCount;
    var xSumCount = xBigCount + Math.ceil(xSmallCount / 2);
    $("#idCommentInputWordsCountSum").text(xSumCount);
    if (xSumCount > <%cwStr(P_CON_INPUT_COMMENT_LIMIT)%> / 2){
        $("#idCommentInputWordsCountSum").addClass("forMessage");
    }else{        
        $("#idCommentInputWordsCountSum").removeClass("forMessage");
    }
}
    
<%
'************************************************************************
'*	JS関数名    : afCountLength
'*	機能概要    : strのバイト数計算
'*	引数        : str : 文字列
'*	備考        : 無し
'*  更新履歴    : Rev 16.10.6 新規作成 by 力久
'************************************************************************
%>
function afCountLength(str) { 
    var r = 0; 
    for (var i = 0; i < str.length; i++) { 
        var c = str.charCodeAt(i); 
        // Shift_JIS: 0x0 ～ 0x80, 0xa0 , 0xa1 ～ 0xdf , 0xfd ～ 0xff 
        // Unicode : 0x0 ～ 0x80, 0xf8f0, 0xff61 ～ 0xff9f, 0xf8f1 ～ 0xf8f3 
        if ( (c >= 0x0 && c < 0x81) || (c == 0xf8f0) || (c >= 0xff61 && c < 0xffa0) || (c >= 0xf8f1 && c < 0xf8f4)) { 
            r += 1; 
        } else { 
            r += 2; 
        } 
        //改行コードの文字数追加
        <% If Not cfGetBrowserName() = "Internet Explorer" Then %>
            if (c == 10){
                r += 1; 
            }
        <% End If %>
    } 
    return r; 
} 

<%
'************************************************************************
'*	JS関数名    : afValidateZenkakuLength_jQueryObj
'*	機能概要    : コメントの最大長チェック
'*	引数        : $Obj      : チェックするテキストボックスのオブジェクト
'*	            : maxLength : 文字列の最大長
'*	備考        : 無し
'*  更新履歴    : Rev 16.10.6 新規作成 by 力久
'************************************************************************
%>
function afValidateZenkakuLength_jQueryObj(txtBox,maxLength) {
    var xValue=txtBox.value;
    var cnt = 0;
    for(var i=0; i<xValue.length; i++){
        var c = xValue.charCodeAt(i);
        // Shift_JIS: 0x0 ～ 0x80, 0xa0 , 0xa1 ～ 0xdf , 0xfd ～ 0xff 
        // Unicode : 0x0 ～ 0x80, 0xf8f0, 0xff61 ～ 0xff9f, 0xf8f1 ～ 0xf8f3 
        if ( (c >= 0x0 && c < 0x81) || (c == 0xf8f0) || (c >= 0xff61 && c < 0xffa0) || (c >= 0xf8f1 && c < 0xf8f4)) { 
            cnt += 1; 
        } else { 
            cnt += 2; 
        } 
        //改行コードの文字数追加
        <% If Not cfGetBrowserName() = "Internet Explorer" Then %>
            if (c == 10){
                cnt += 1; 
            }
        <% End If %>
    }
    if (cnt > maxLength){
        alert("全角"+parseInt(maxLength / 2) + "文字以内で入力してください(半角は2文字で1文字カウント)");
        <%'ロックされていない場合のみセットフォーカス%>
        if(txtBox.disabled == false){
            txtBox.focus();
        }
        return false;
    }
    return true;
}

<%Call csFuncChkSQL%>
<%Call csFuncChkLength%>

// -->
</script>
<%
End Sub
%>

