<!-- Rev 15.8.28 meisai_js.asp -->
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
'*  更新履歴	: Rev 12.10.16 新規作成  by 井上
'*				: Rev 15.8.28 コメント入力改修 by 末永
'*				: Rev 16.10.6 No.16_050 売上カレンダーコメント入力数の拡大対応 by 力久
'************************************************************************

	'エラー発生時はJavascriptを読み込まない
	If apintPortal_ErrorCd <> 0 Then Exit Sub
	
	'共通のJavascriptを読み込み
	Call csIncludeKigyoSelectHeader()         '企業セレクトボックス
	Call csIncludeTenpoPortalSelectHeader()   'ポータル用店舗セレクトボックス
	Call csIncludeTenpoPortalSearchHeader()   'ポータル用店舗セレクトボックス(検索)
	Call csSetCookieDdown()
	Call csSetCookie()
	Call csGetCookie()
	Call asMeisaiJavascript_Common()
	
%>
<script type="text/javascript">
<!--

$(function(){
	
	<%If (apintPortal_FcMode = 0) And (Trim(CStr(Session("wk_ComType"))) = "4") Then%>
	
	// 自店舗Indexをセット
	jMeisai_TenpoCsv = <%= cfGetLogonTenpoIndex(apintPortal_FcMode, Trim(CStr(Session("wk_ComCd"))), Trim(CStr(Session("wk_BrcCd"))), Trim(CStr(Session("LogonId"))), True)%>;
	// カレンダー作成Ajax起動
	asjLoadCalendar(0);
	// コメント部作成Ajax起動
	asjLoadComment(0, 0);
	
	<%Else%>
	
	// 選択店舗変更時処理
	$("#idTenpoPortalSelector").change(function(){
		
		// 出力対象店舗のCSVを取得
		jMeisai_TenpoCsv = $(this).val();
		if ($(this).val() == "0") {
			jMeisai_TenpoCsv = "";
			$("#idTenpoPortalSelector").find("option").each(function(){
				if ($(this).val() != "0") {
					jMeisai_TenpoCsv = jMeisai_TenpoCsv + ',' + $(this).val();
				}
			});
			if (jMeisai_TenpoCsv != "") {
				jMeisai_TenpoCsv = jMeisai_TenpoCsv.replace(",", "");
			}
		}
		
		// カレンダー作成Ajax起動
		asjLoadCalendar($("#idHidShiftMonth").val());
		// コメント部作成Ajax起動
		asjLoadComment($("#idHidShiftMonth").val(), $("#idHidShiftDay").val());
	})
		
    <%End If%>
    
	// カレンダーのコメントアイコンクリック時処理
    $(".CalendarCommentImage").live("click", function(){
    	var xIndex = $(this).attr("id").split("_")[1];
    	var xUriageDate = $("#hidCalendarLinkDate_" + xIndex).val();
    	asjOpenCommentInputArea(xIndex, xUriageDate);
	});
		
	// カレンダー・コメント部のヘッダ押下時処理
	$(".ShiftButtonPrev").live("click", function(){
		switch ($(this).attr("alt")) {
			case "前の月度へ":
				asjLoadCalendar($("#hidCalendarHeaderPrevShiftMonth").val());
				asjLoadCommentGatsudo($("#hidCalendarHeaderPrevShiftMonth").val());
				break;
			case "前の日へ":
				if ($("#hidCommentHeaderPrevGatsudoFlg").val() == "true") {
					asjLoadCalendar($("#hidCommentHeaderPrevShiftMonth").val());
				}
				asjLoadComment($("#hidCommentHeaderPrevShiftMonth").val(), $("#hidCommentHeaderPrevShiftDay").val());
				break;
		}
	});
	$(".ShiftButtonNext").live("click", function(){
		switch ($(this).attr("alt")) {
			case "次の月度へ":
				asjLoadCalendar($("#hidCalendarHeaderNextShiftMonth").val());
				asjLoadCommentGatsudo($("#hidCalendarHeaderNextShiftMonth").val());
				break;
			case "次の日へ":
				if ($("#hidCommentHeaderNextGatsudoFlg").val() == "true") {
					asjLoadCalendar($("#hidCommentHeaderNextShiftMonth").val());
				}
				asjLoadComment($("#hidCommentHeaderNextShiftMonth").val(), $("#hidCommentHeaderNextShiftDay").val());
				break;
		}
	});
	
	// コメント入力の前へボタン押下時処理
	$("#idCommentInputHeader_Prev input").live("click", function(){
		$(this).attr("disabled", true);
		$("#idCommentInputHeader_Next input").attr("disabled", true);
		var xCommentIdx;
		if ($("#hidCommentWeekDay").val() == 1) {
			xCommentIdx = parseInt($("#hidCommentIndex").val()) - 2
		} else {
			xCommentIdx = parseInt($("#hidCommentIndex").val()) - 1
		}
		asjOpenCommentInputArea(xCommentIdx,$("#hidCommentPrevDate").val());
	});
	// コメント入力の次へボタン押下時処理
	$("#idCommentInputHeader_Next input").live("click", function(){
		$(this).attr("disabled", true);
		$("#idCommentInputHeader_Prev input").attr("disabled", true);
		var xCommentIdx;
		if ($("#hidCommentWeekDay").val() == 7) {
			xCommentIdx = parseInt($("#hidCommentIndex").val()) + 2
		} else {
			xCommentIdx = parseInt($("#hidCommentIndex").val()) + 1
		}
		asjOpenCommentInputArea(xCommentIdx,$("#hidCommentNextDate").val());
	});
		
	<%'jQuery.liveはchangeイベントサポートしないのでベタに書く
	'$(".CalendarHeaderSelect").live("change", function(){
	'	asjChangeCalendarHeader();
	'});
	'$(".CommentHeaderSelect").live("change", function(){
	'	asjChangeCommentHeader();
	'});
	'%>
})

// 再読込みトリガを無効化
function asjLoadTrigerOff() {
	$("#idCalendarHeader").find("img").hide();
	$("#idCommentHeader").find("img").hide();
}

// 再読込みトリガを有効化
function asjLoadTrigerOn() {
	$("#idCalendarHeader").find("img").show();
	$("#idCommentHeader").find("img").show();
}

//-------------------------------------------------
// カレンダー部セレクトのchangeイベント
//-------------------------------------------------
function asjChangeCalendarHeader() {
	var jDefaultMonth = $("#idHidDefaultMonth").val();
	var jDefaultValue = (jDefaultMonth.substr(0, 4) * 12) + (jDefaultMonth.substr(5, 2) - 0);
	var jSelectValue = ($("#idCalendarHeaderY").val() * 12) + ($("#idCalendarHeaderM").val() - 0);
	var jDiffGatsudo = jSelectValue - jDefaultValue;
	asjLoadCalendar(jDiffGatsudo);
	asjLoadCommentGatsudo(jDiffGatsudo);
}

//-------------------------------------------------
// コメント部セレクトのchangeイベント
//-------------------------------------------------
function asjChangeCommentHeader() {
	//月度
	var jDefaultValue = ($("#idHidDefaultMonth").val().substr(0, 4) * 12) + ($("#idHidDefaultMonth").val().substr(5, 2) - 0);
	var jSelectGatsudo = cfGetGetudo($("#idCommentHeaderY").val(), $("#idCommentHeaderM").val(), $("#idCommentHeaderD").val(), $("#idHidShimeDay").val(), $("#idHidGatsudoFlag").val());
	var jTmpValue = (jSelectGatsudo.substr(0, 4) * 12) + (jSelectGatsudo.substr(5, 2) - 0);
	var jDiffGatsudo = jTmpValue - jDefaultValue;
	if ($("#hidCommentHeaderShiftMonth").val() - jDiffGatsudo != 0) {
		asjLoadCalendar(jDiffGatsudo);
	}
	asjLoadCommentGatsudo(jDiffGatsudo);
}

//-------------------------------------------------
// カレンダー部HTMLの読込み
//-------------------------------------------------
function asjLoadCalendar(vShiftMonth) {
	// 再読込みトリガを無効化
	asjLoadTrigerOff();
	// シフト月数を保存
	$("#idHidShiftMonth").val(vShiftMonth);
	// Ajax処理実施
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idCalendarWrapper").load
		(  "../tff000/meisai_Ajax_Calendar.asp"
		 , {  hidLogonKigyoCd   : <%= Trim(CStr(Session("wk_ComCd")))%>
			, hidLogonKigyoType : <%= Trim(CStr(Session("wk_ComType")))%>
			, hidLogonUserId    : '<%= Trim(CStr(Session("LogonID")))%>'
			, hidSelKigyoCd     : csjGetSelKigyoCd()
			, hidTenpoIndexCsv  : jMeisai_TenpoCsv
			, hidFcMode         : '<%= Right(Trim(CStr(Session("PROCID"))), 1)%>'
			, hidKitenDay       : $("#idHidKitenDay").val()
			, hidGatsudo        : $("#idHidDefaultMonth").val()
			, hidShimeDay       : $("#idHidShimeDay").val()
			, hidGatsudoFlag    : $("#idHidGatsudoFlag").val()
			, hidShiftMonth     : vShiftMonth
			, hidFlagSmartPhone : 0
           }
         , function(text, status) {asjLoadCalendar_CallBack(text, status);}
        );
}
// カレンダー部HTMLの読込み(コールバック)
function asjLoadCalendar_CallBack(text, status) {
	if (!csSessionCheck_Ajax(text)) {return;}
	// 再読込みトリガを有効化
	asjLoadTrigerOn();
}

//-------------------------------------------------
// 出納帳部HTMLの読込み
//-------------------------------------------------
function asjLoadSuitocho(vShiftMonth) {
	// Ajax処理実施
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idSuitochoWrapper").load
		(  "../tff000/meisai_Ajax_Suitocho.asp"
		 , {  hidLogonKigyoCd   : <%= Trim(CStr(Session("wk_ComCd")))%>
			, hidLogonKigyoType : <%= Trim(CStr(Session("wk_ComType")))%>
			, hidLogonUserId    : '<%= Trim(CStr(Session("LogonID")))%>'
			, hidSelKigyoCd     : csjGetSelKigyoCd()
			, hidTenpoIndexCsv  : jMeisai_TenpoCsv
			, hidFcMode         : '<%= Right(Trim(CStr(Session("PROCID"))), 1)%>'
			, hidGatsudo        : $("#idHidDefaultMonth").val()
			, hidShimeDay       : $("#idHidShimeDay").val()
			, hidGatsudoFlag    : $("#idHidGatsudoFlag").val()
			, hidShiftMonth     : vShiftMonth
           }
         , function(text, status) {asjLoadSuitocho_CallBack(text, status);}
        );
}
// 出納帳部HTMLの読込み(コールバック)
function asjLoadSuitocho_CallBack(text, status) {
	if (!csSessionCheck_Ajax(text)) {return;}
}

//-------------------------------------------------
// コメント部HTMLの読込み(出納帳部と連動)
//-------------------------------------------------
function asjLoadCommentGatsudo(vShiftGatsudo) {

	if ($("#idCommentHeaderY").size() > 0) {
		var jShimeDay = $("#idHidShimeDay").val() - 0;				    <%'締日%>
		var jDefaultDay = $("#idHidDefaultDay").val().substr(8, 2) - 0;	<%'初期表示日付(日)%>
		var jDayValue = $("#idCommentHeaderD").val() - 0;				<%'コメント部の日付セレクト(日)%>
		var jShiftGatsudo = vShiftGatsudo - 0;
		var jDiffDay;
		if (jDayValue == 99) {
			jDiffDay = 99;
		} else {
			<%'年月特定用の値（0年1月を0として起算）%>
			var jTmpValue = ($("#idHidDefaultDay").val().substr(0, 4) * 12) + ($("#idHidDefaultDay").val().substr(5, 2) - 1);
			if (jShimeDay < jDayValue || jShimeDay == 99) {
				jTmpValue = jTmpValue + jShiftGatsudo;
			} else {
				jTmpValue = jTmpValue + jShiftGatsudo + 1;
			}
			var jDayOfMonth = cfGetDayOfMonth(parseInt(jTmpValue / 12), (jTmpValue % 12) + 1);
			<%'alert("当月：" + parseInt(jTmpValue / 12) + "年" + ((jTmpValue % 12) + 1) + "月は" + jDayOfMonth + "日");%>
			jTmpValue--;
			var jDayOfPrevMonth = cfGetDayOfMonth(parseInt(jTmpValue / 12), (jTmpValue % 12) + 1);
			<%'alert("前月：" + parseInt(jTmpValue / 12) + "年" + ((jTmpValue % 12) + 1) + "月は" + jDayOfPrevMonth + "日");%>
			if (jDayValue > jDayOfMonth) {
				jDayValue = jDayOfMonth;
			}
			if (jDefaultDay < jShimeDay) {
				if (jShimeDay < jDayValue) {
					jDiffDay = jDayValue - (jDefaultDay + jDayOfPrevMonth);
				} else {
					jDiffDay = jDayValue - jDefaultDay;
				}
			} else {
				if (jShimeDay < jDayValue) {
					jDiffDay = jDayValue - jDefaultDay;
				} else {
					jDiffDay = jDayValue - (jDefaultDay - jDayOfPrevMonth);
				}
			}
		}
		asjLoadComment(jShiftGatsudo, jDiffDay)
	} else {
		asjLoadComment(jShiftGatsudo, $("#idHidShiftDay").val())
	}
}
function asjLoadComment(vShiftMonth, vShiftDay) {
	// 再読込みトリガを無効化
	asjLoadTrigerOff();
	// シフト日数を保存
	$("#idHidShiftDay").val(vShiftDay);
	// コメント部と連動する出納帳部の再読込み
	asjLoadSuitocho(vShiftMonth);

	// Ajax処理実施
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idCommentWrapper").load
		(  "../tff000/meisai_Ajax_Comment.asp"
		 , {  hidLogonKigyoCd   : <%= Trim(CStr(Session("wk_ComCd")))%>
			, hidLogonKigyoType : <%= Trim(CStr(Session("wk_ComType")))%>
			, hidLogonUserId    : '<%= Trim(CStr(Session("LogonID")))%>'
			, hidSelKigyoCd     : csjGetSelKigyoCd()
			, hidTenpoIndexCsv  : jMeisai_TenpoCsv
			, hidFcMode         : '<%= Right(Trim(CStr(Session("PROCID"))), 1)%>'
			, hidDefaultDay     : $("#idHidDefaultDay").val()
			, hidShimeDay       : $("#idHidShimeDay").val()
			, hidShiftMonth     : vShiftMonth
			, hidShiftDay       : vShiftDay
           }
         , function(text, status) {asjLoadComment_CallBack(text, status);}
        );
}
// コメント部HTMLの読込み(コールバック)
function asjLoadComment_CallBack(text, status) {
	if (!csSessionCheck_Ajax(text)) {return;}
	// 再読込みトリガを有効化
	asjLoadTrigerOn();
}

//-------------------------------------------------
// コメント入力画面を開く
//-------------------------------------------------
function asjOpenCommentInputArea(xIndex, vTargetDay) {
	// コメント入力部を再読込み
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idCommentInputBody").load
		(  "../tff000/meisai_Ajax_CommentInput.asp"
		 , {  hidLogonKigyoCd   : <%= Trim(CStr(Session("wk_ComCd")))%>
			, hidLogonKigyoType : <%= Trim(CStr(Session("wk_ComType")))%>
			, hidLogonUserId    : '<%= Trim(CStr(Session("LogonID")))%>'
			, hidFcMode         : '<%= Right(Trim(CStr(Session("PROCID"))), 1)%>'
			, hidSelKigyoCd     : csjGetSelKigyoCd()
			, hidTenpoIndex     : jMeisai_TenpoCsv
			, hidTargetDay      : vTargetDay
			, hidIndex			: xIndex
			, hidWeekDay		: $("#hidCalenderLinkWeekDate_" + xIndex).val()
           }
         , function(text, status) {asjOpenCommentInputArea_CallBack(text, status);}
        );
}
// コメント入力部を再読込み(コールバック)
function asjOpenCommentInputArea_CallBack(text, status) {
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
function asjRegistComment(vHonbuFlag, vTargetTenpoIndex, vTargetDate) {
	// コメントチェック
	var jHonbuFlag;
	var jObj;
	var xIndex = $("#hidCommentIndex").val();
	if (vHonbuFlag == true) {
		jObj = $("#idHonbuCommentTextarea")[0];
		jHonbuFlag = 1;
	} else {
		jObj = $("#idTenpoCommentTextarea")[0];
		jHonbuFlag = 0;
	}
	cfValidateSQL_jQueryObj($(jObj));
	if (afValidateZenkakuLength_jQueryObj(jObj, <%cwStr(P_CON_INPUT_COMMENT_LIMIT)%>) == false) {return;}
	var xValue=$(jObj).val();
	while(xValue.charAt(0)==" "||xValue.charAt(0)=="　" || xValue.charAt(0)=="\n"){xValue = xValue.slice(1,99)}
	if ($("#hidCommentUpdDate").val() == "") {
	    if (xValue == ""){
	        alert("コメントを入力してください");
	        csFocus($(jObj));
	        return;
	    }
	}
	if (xValue=="") {
	    if (vHonbuFlag == true) {
	        $("#idHonbuCommentTextarea").val(xValue);
	    } else {
	        $("#idTenpoCommentTextarea").val(xValue);
	    }
	}

	// 登録処理実行	
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idCommentRegistDummy").load
		(  "../tff000/meisai_Ajax_CommentRegist.asp"
		 , {  hidLogonKigyoCd   : <%= Trim(CStr(Session("wk_ComCd")))%>
			, hidLogonKigyoType : <%= Trim(CStr(Session("wk_ComType")))%>
			, hidLogonUserId    : '<%= Trim(CStr(Session("LogonID")))%>'
			, hidFcMode         : '<%= Right(Trim(CStr(Session("PROCID"))), 1)%>'
			, hidSelKigyoCd     : csjGetSelKigyoCd()
			, hidTenpoIndex     : vTargetTenpoIndex
			, hidTargetDay      : vTargetDate
			, hidHonbuFlag      : jHonbuFlag
			, hidComment        : afKoguchiGenkinPortal_EscapeSJIS(jObj.value)
           }
         , function(text, status) {asjRegistComment_CallBack(text, status, xIndex);}
        );
}
// コメント入力部を再読込み(コールバック)
function asjRegistComment_CallBack(text, status, xIndex) {
	if (!csSessionCheck_Ajax(text)) {return;}
	$("#idCommentRegistDummy").hide();
	if ((status == "success") && (text.indexOf("success") != -1)) {
		// 黒板をリロード
		asjLoadComment($("#idHidShiftMonth").val(), $("#idHidShiftDay").val());
		// メッセージ表示
		alert("登録が完了しました");
		//コメントアイコン変更
		if (text.indexOf("check") != -1) {
			$("#idCalendarCommentImage_" + xIndex).attr("src","../tff000/images/comment_exist.gif");
		} else {
			$("#idCalendarCommentImage_" + xIndex).attr("src","../tff000/images/comment_not_exist.gif");
		}
	}
}


// カレンダーツールチップの表示切替
function asjCalendarToolTipShow(vCellIndex) {
	var jLeft = window.event.clientX + (document.documentElement.scrollLeft || document.body.scrollLeft);
	var jTop  = window.event.clientY + (document.documentElement.scrollTop  || document.body.scrollTop);
	$("#idCalendarToolTip").css("left", jLeft);
	$("#idCalendarToolTip").css("top",  jTop);
	$("#idCalendarToolTip").html($("#idCalendarCellInfo_" + vCellIndex).html());
	$("#idCalendarToolTip").show();
}
function asjCalendarToolTipHide() {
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
'*  更新履歴	: Rev 12.10.16 新規作成  by 井上
'*				: Rev 15.8.28 コメント入力改修 by 末永
'*				: Rev 16.10.6 No.16_050 売上カレンダーコメント入力数の拡大対応 by 力久
'************************************************************************
	
	'エラー発生時はJavascriptを読み込まない
	If apintPortal_ErrorCd <> 0 Then Exit Sub
	
	'共通のJavascriptを読み込み
	Call csIncludeKigyoSelectHeader()
	Call csIncludeTenpoPortalSelectHeader()
	Call csIncludeTenpoPortalSearchHeader()
	Call csSetCookieDdown()
	Call csSetCookie()
	Call csGetCookie()
	Call asMeisaiJavascript_Common()
%>
<script type="text/javascript">
<!--

$(function(){
	
	<%If (apintPortal_FcMode = 0) And (Trim(CStr(Session("wk_ComType"))) = "4") Then%>
	
	// 自店舗Indexをセット
	jMeisai_TenpoCsv = <%= cfGetLogonTenpoIndex(apintPortal_FcMode, Trim(CStr(Session("wk_ComCd"))), Trim(CStr(Session("wk_BrcCd"))), Trim(CStr(Session("LogonId"))), True)%>;
	// カレンダー作成Ajax起動
	asjLoadCalendar(0);
	
	<%Else%>
	
	// 選択店舗変更時処理
	$("#idTenpoPortalSelector").change(function(){
		// 出力対象店舗のCSVを取得
		jMeisai_TenpoCsv= $(this).val();
		if ($(this).val() == "0") {
			jMeisai_TenpoCsv = "";
			$("#idTenpoPortalSelector").find("option").each(function(){
				if ($(this).val() != "0") {
					jMeisai_TenpoCsv = jMeisai_TenpoCsv + ',' + $(this).val();
				}
			});
			if (jMeisai_TenpoCsv != "") {
				jMeisai_TenpoCsv = jMeisai_TenpoCsv.replace(",", "");
			}
		}
		// カレンダー作成Ajax起動
		asjLoadCalendar($("#idHidShiftMonth").val());
	})
	
    <%End If%>
    
	// コメント入力の前へボタン押下時処理
	$("#idCommentInputHeader_Prev input").live("click", function(){
		$(this).attr("disabled", true);
		$("#idCommentInputHeader_Next input").attr("disabled", true);
		asjOpenCommentInputArea(parseInt($("#hidCommentIndex").val()) - 1,$("#hidCommentPrevDate").val(),99);
	});
	// コメント入力の次へボタン押下時処理
	$("#idCommentInputHeader_Next input").live("click", function(){
		$(this).attr("disabled", true);
		$("#idCommentInputHeader_Prev input").attr("disabled", true);
		asjOpenCommentInputArea(parseInt($("#hidCommentIndex").val()) + 1,$("#hidCommentNextDate").val(),99);
	});
    
})

// 再読込みトリガを無効化
function asjLoadTrigerOff() {
	$("#idCalendarHeader img").hide();
}

// 再読込みトリガを有効化
function asjLoadTrigerOn() {
	$("#idCalendarHeader img").show();
}

//-------------------------------------------------
// カレンダー部セレクトのchangeイベント
//-------------------------------------------------
function asjChangeCalendarHeader() {
	var jDefaultValue = ($("#idHidDefaultMonth").val().substr(0, 4) * 12) + ($("#idHidDefaultMonth").val().substr(5, 2) - 0);
	var jTmpValue = ($("#idCalendarHeaderY").val() * 12) + ($("#idCalendarHeaderM").val() - 0);
	var jDiffGatsudo = jTmpValue - jDefaultValue;
	asjLoadCalendar(jDiffGatsudo);
}

//-------------------------------------------------
// カレンダー部HTMLの読込み
//-------------------------------------------------
function asjLoadCalendar(vShiftMonth) {
	// 再読込みトリガを無効化
	asjLoadTrigerOff();
	// シフト月数を保存
	$("#idHidShiftMonth").val(vShiftMonth);
	// Ajax処理実施
	$.ajaxSetup({timeout:10000, type:"GET"});
		$("#idCalendarWrapper").load
		(  "../tff000/meisai_Ajax_Calendar.asp"
		 , {  hidLogonKigyoCd   : <%= Trim(CStr(Session("wk_ComCd")))%>
			, hidLogonKigyoType : <%= Trim(CStr(Session("wk_ComType")))%>
			, hidLogonUserId    : '<%= Trim(CStr(Session("LogonID")))%>'
			, hidSelKigyoCd     : csjGetSelKigyoCd()
			, hidTenpoIndexCsv  : jMeisai_TenpoCsv
			, hidFcMode         : '<%= apintPortal_FcMode%>'
			, hidKitenDay       : $("#idHidKitenDay").val()
			, hidGatsudo        : $("#idHidDefaultMonth").val()
			, hidShimeDay       : $("#idHidShimeDay").val()
			, hidGatsudoFlag    : $("#idHidGatsudoFlag").val()
			, hidShiftMonth     : vShiftMonth
			, hidFlagSmartPhone : 1
           }
         , function(text, status) {asjLoadCalendar_CallBack(text, status);}
        );
}
// カレンダー部HTMLの読込み(コールバック)
function asjLoadCalendar_CallBack(text, status) {
	if (!csSessionCheck_Ajax(text)) {return;}
	// 再読込みトリガを有効化
	asjLoadTrigerOn();
}


//-------------------------------------------------
// コメント入力画面を開く
//-------------------------------------------------
function asjOpenCommentInputArea(xIndex, vTargetDay) {
	// コメント入力部を再読込み
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idCommentInputBody").load
		(  "../tff000/meisai_Ajax_CommentInput.asp"
		 , {  hidLogonKigyoCd   : <%= Trim(CStr(Session("wk_ComCd")))%>
			, hidLogonKigyoType : <%= Trim(CStr(Session("wk_ComType")))%>
			, hidLogonUserId    : '<%= Trim(CStr(Session("LogonID")))%>'
			, hidFcMode         : <%= apintPortal_FcMode%>
			, hidSelKigyoCd     : csjGetSelKigyoCd()
			, hidTenpoIndex     : jMeisai_TenpoCsv
			, hidTargetDay      : vTargetDay
			, hidIndex			: xIndex
           }
         , function(text, status) {asjOpenCommentInputArea_CallBack(text, status, xIndex);}
        );
}
// コメント入力部を再読込み(コールバック)
function asjOpenCommentInputArea_CallBack(text, status, xIndex) {
    if (!csSessionCheck_Ajax(text)) {return;}
    //読み込んだコメントの文字数カウント
    $("#idHonbuCommentTextarea").trigger('onkeyup');
    $("#idTenpoCommentTextarea").trigger('onkeyup');
	
	// コメント入力画面をポップアップ
	cfOpenPopup('idCommentInputWrapper');
	
	//-- 表示位置調整
	var jTop;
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
function asjRegistComment(vHonbuFlag, vTargetTenpoIndex, vTargetDate) {
	// コメントチェック
	var jHonbuFlag;
	var jObj;
	var xIndex = $("#hidCommentIndex").val();
	if (vHonbuFlag == true) {
		jObj = $("#idHonbuCommentTextarea")[0];
		jHonbuFlag = 1;
	} else {
		jObj = $("#idTenpoCommentTextarea")[0];
		jHonbuFlag = 0
	}
	cfValidateSQL_jQueryObj($(jObj));
	if (afValidateZenkakuLength_jQueryObj(jObj, <%cwStr(P_CON_INPUT_COMMENT_LIMIT)%>) == false) {return;}
	var xValue=$(jObj).val();
	while(xValue.charAt(0)==" "||xValue.charAt(0)=="　" || xValue.charAt(0)=="\n"){xValue = xValue.slice(1,99)}
	if ($("#hidCommentUpdDate").val() == "") {
	    if (xValue == ""){
	        alert("コメントを入力してください");
	        csFocus($(jObj));
	        return;
	    }
	}
	if (xValue=="") {
	    if (vHonbuFlag == true) {
	        $("#idHonbuCommentTextarea").val(xValue);
	    } else {
	        $("#idTenpoCommentTextarea").val(xValue);
	    }
	}

	// 登録処理実行
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idCommentRegistDummy").load
		(  "../tff000/meisai_Ajax_CommentRegist.asp"
		 , {  hidLogonKigyoCd   : <%= Trim(CStr(Session("wk_ComCd")))%>
			, hidLogonKigyoType : <%= Trim(CStr(Session("wk_ComType")))%>
			, hidLogonUserId    : '<%= Trim(CStr(Session("LogonID")))%>'
			, hidFcMode         : <%= apintPortal_FcMode%>
			, hidSelKigyoCd     : csjGetSelKigyoCd()
			, hidTenpoIndex     : vTargetTenpoIndex
			, hidTargetDay      : vTargetDate
			, hidHonbuFlag      : jHonbuFlag
			, hidComment        : afKoguchiGenkinPortal_EscapeSJIS(jObj.value)
           }
         , function(text, status) {asjRegistComment_CallBack(text, status, xIndex);}
        );
}
// コメント入力部を再読込み(コールバック)
function asjRegistComment_CallBack(text, status, xIndex) {
	if (!csSessionCheck_Ajax(text)) {return;}
	$("#idCommentRegistDummy").hide();
	if ((status == "success") && (text.indexOf("success") != -1)) {
		alert("登録が完了しました");
		//コメントアイコン変更
		if (text.indexOf("check") != -1) {
			$("#idCalendarCommentImage_" + xIndex).attr("src","../tff000/images/comment_exist.gif");
		} else {
			$("#idCalendarCommentImage_" + xIndex).attr("src","../tff000/images/comment_not_exist.gif");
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
'*  更新履歴	: Rev 12.10.16 新規作成  by 井上
'*				: Rev 15.8.28 コメント入力改修 by 末永
'************************************************************************
%>
<script type="text/javascript">
<!--

$(function(){
	
	// コメント入力の更新ボタン押下時処理
	$("#idCommentInputUpdateWrapper img").live("click", function(){
		var jHonbuFlag  = ($("#hidCommentHonbuFlag").val() == "true");
		var jTenpoIndex = $("#hidCommentTenpoIndex").val();
		var jTargetDate = $("#hidCommentTargetDate").val();
		asjRegistComment(jHonbuFlag, jTenpoIndex, jTargetDate);
	});
	
})

// 表示中の店舗IndexのCsv
var jMeisai_TenpoCsv;

// 選択中の企業CDを取得
function csjGetSelKigyoCd() {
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

