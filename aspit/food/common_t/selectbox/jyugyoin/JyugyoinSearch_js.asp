<!-- JyugyoinSearch_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: JyugyoinSearch_js.asp
'*	機能概要		: 従業員検索レイヤーJavascript処理
'*	備考			: 
'*	更新履歴		: Rev 12.1.5 No.303 新勤怠管理 by 吉村
'*	更新履歴		: Rev 12.10.25 Android 2.x系でﾚｲﾔｰ下のｵﾌﾞｼﾞｪｸﾄを非表示にする処理追加 by 神田
'************************************************************************

Sub csIncludeJyugyoinSearchHeader()
'************************************************************************
'*	関数名			: Sub csIncludeJyugyoinSearchHeader()
'*	機能概要		: 従業員検索レイヤー用のJavascript定義文を作成
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 12.1.5 No.303 新勤怠管理 by 吉村
'************************************************************************
%>
<script type="text/javascript" src="../../common_t/selectbox/jyugyoin/JyugyoinSearch.js"></script>
<script type="text/javascript">
<!--

var agJyugyoinSearch_Mode         = "0";          // モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
var agJyugyoinSearch_LogonKigyoCd = "";           // ﾛｸﾞｵﾝ企業CD
var agJyugyoinSearch_LogonUserId  = "";           // ﾛｸﾞｵﾝﾕｰｻﾞID
var agJyugyoinSearch_LayerTop     = ""            // 従業員検索レイヤーのTOP位置
var agJyugyoinSearch_LayerLeft    = ""            // 従業員検索レイヤーのLEFT位置
var agJyugyoinSearch_HideIdName   = "";           // レイヤー表示時に非表示にするｵﾌﾞｼﾞｪｸﾄID名(Android 2.x系のみ非表示になる)

var agJyugyoinSearch_ValueFieldId = "idJyugyoinCd";   // 値設定用フィールドID
var agJyugyoinSearch_NameFieldId  = "idJyugyoinName"; // 名称設定用フィールドID
var agJyugyoinSearch_DefaultYearFieldId  = ""         // 基準日(年)初期値設定用フィールドID
var agJyugyoinSearch_DefaultMonthFieldId = ""         // 基準日(月)初期値設定用フィールドID
var agJyugyoinSearch_DefaultDayFieldId   = ""         // 基準日(日)初期値設定用フィールドID

var agJyugyoinSearch_DispMaxCnt	= 10;
var agJyugyoinSearch_KigyoCd	= 0;
var agJyugyoinSearch_TenpoIdx	= 0;
var agJyugyoinSearch_Busho		= 0;
var agJyugyoinSearch_CodeFrom	= "";
var agJyugyoinSearch_CodeTo		= "";
var agJyugyoinSearch_CodeType	= 1;
var agJyugyoinSearch_Name		= "";
var agJyugyoinSearch_NameType	= 1;
var agJyugyoinSearch_Year		= "1900";
var agJyugyoinSearch_Month		= "01";
var agJyugyoinSearch_Day		= "01";
var agJyugyoinSearch_KijunDay	= "";
var agJyugyoinSearch_DispType	= 1;

$(function(){
	<%'指定値を取得%>
	if ($(".JyugyoinSearchAreaOpener").size() != 0) {
		if ($("#idSelect_Common_Mode").size()         != 0) {agJyugyoinSearch_Mode         = $("#idSelect_Common_Mode").val();}
		if ($("#idSelect_Common_LogonKigyoCd").size() != 0) {agJyugyoinSearch_LogonKigyoCd = $("#idSelect_Common_LogonKigyoCd").val();}
		if ($("#idSelect_Common_LogonUserId").size()  != 0) {agJyugyoinSearch_LogonUserId  = $("#idSelect_Common_LogonUserId").val();}
		if ($("#idSearch_Jyugyoin_LayerTop").size()      != 0) {agJyugyoinSearch_LayerTop     = $("#idSearch_Jyugyoin_LayerTop").val();}
		if ($("#idSearch_Jyugyoin_LayerLeft").size()     != 0) {agJyugyoinSearch_LayerLeft    = $("#idSearch_Jyugyoin_LayerLeft").val();}
		if ($("#idSearch_Jyugyoin_HideIdName").size()    != 0) {agJyugyoinSearch_HideIdName   = $("#idSearch_Jyugyoin_HideIdName").val();}
		<%'間違いID互換%>
		if ($("#idSelect_Common_JyugyoinValueFieldId").size()			!= 0) {agJyugyoinSearch_ValueFieldId 		= $("#idSelect_Common_JyugyoinValueFieldId").val();}
		if ($("#idSelect_Common_JyugyoinNameFieldId").size()			!= 0) {agJyugyoinSearch_NameFieldId	 		= $("#idSelect_Common_JyugyoinNameFieldId").val();}
		<%'従業員検索固有%>
		if ($("#idSearch_JyugyoinValueFieldId").size()			!= 0) {agJyugyoinSearch_ValueFieldId 		= $("#idSearch_JyugyoinValueFieldId").val();}
		if ($("#idSearch_JyugyoinNameFieldId").size()			!= 0) {agJyugyoinSearch_NameFieldId	 		= $("#idSearch_JyugyoinNameFieldId").val();}
		if ($("#idSearch_JyugyoinDefaultYearFieldId").size()	!= 0) {agJyugyoinSearch_DefaultYearFieldId	= $("#idSearch_JyugyoinDefaultYearFieldId").val();}
		if ($("#idSearch_JyugyoinDefaultMonthFieldId").size()	!= 0) {agJyugyoinSearch_DefaultMonthFieldId	= $("#idSearch_JyugyoinDefaultMonthFieldId").val();}
		if ($("#idSearch_JyugyoinDefaultDayFieldId").size()		!= 0) {agJyugyoinSearch_DefaultDayFieldId	= $("#idSearch_JyugyoinDefaultDayFieldId").val();}
	}
	<%'従業員検索ボタン押下時処理%>
	$(".JyugyoinSearchAreaOpener").click(function(){
		if ($("select#idKigyoSelector").size() > 0) {
			if ($("#idKigyoSelector").val() == "0") {
				alert(cfReplaceMessage(MSG_ERR001, "企業"));
				return;
			}
		}
		cfInitializeJyugyoinSearchArea();
		<%'レイヤー表示の初期処理%>
		agOpenPopupHideIdName = agJyugyoinSearch_HideIdName;
		<%'従業員検索レイヤーを表示%>
		if ((agJyugyoinSearch_LayerTop != "") && (agJyugyoinSearch_LayerLeft != "")) {
			cfOpenPopup("idJyugyoinSearchArea", agJyugyoinSearch_LayerTop, agJyugyoinSearch_LayerLeft);
		} else if (agJyugyoinSearch_LayerTop != "") {
			cfOpenPopup("idJyugyoinSearchArea", agJyugyoinSearch_LayerTop);
		} else if (agJyugyoinSearch_LayerLeft != "") {
			cfOpenPopup("idJyugyoinSearchArea", undefined, agJyugyoinSearch_LayerLeft);
		} else {
			cfOpenPopup("idJyugyoinSearchArea");
		}
    })
	
})
<%'機能概要：従業員検索画面の初期化%>
function cfInitializeJyugyoinSearchArea() {
	document.frmJyugyoinListSearch.reset();
	$("#idSearch_Jyugyoin_selTenpo").attr("disabled", "disabled");
	$("#idSearch_Jyugyoin_selBusho").attr("disabled", "disabled");
	<% If CStr(Session("wk_ComType")) = CON_TENPO Then %>
	var opt = "<option value=\"<% = Session("WK_BrcCd") %>\">自店舗</option>";
	$("#idSearch_Jyugyoin_selTenpo").html(opt);
	<% Else %>
	if ($("#idTenpoSelector").size() > 0) {
		$("#idSearch_Jyugyoin_selTenpo").html($("#idTenpoSelector").html());
	}
	if ($("#idSearch_Jyugyoin_selTenpo>option[value=0]").size() == 0) {
		$("#idSearch_Jyugyoin_selTenpo").html("<option value=0>選択無し</option>"  + $("#idSearch_Jyugyoin_selTenpo").html());
	}
	<% End If %>
	if ($("#idBushoSelector").size() > 0) {
		$("#idSearch_Jyugyoin_selBusho").html($("#idBushoSelector").html());
	}
	if ($("#idSearch_Jyugyoin_selBusho>option[value=0]").size() == 0) {
		$("#idSearch_Jyugyoin_selBusho").html("<option value=0>選択無し</option>"  + $("#idSearch_Jyugyoin_selBusho").html());
	}
	cfResetKijunDayJyugyoinSearch();
	cfOnChangeTenpoJyugyoinSearch();
	cfOnChangeCodeTypeJyugyoinSearch();
	cfSetWeekdayNameJyugyoinSearch();
	
	$("#idJyugyoinSearchArea_MeisaiWrapper").html("");
	$("#idJyugyoinSearch_Return").hide();
	$(".conditionJyugyoinSearch").show();
	
	$("#idSearch_Jyugyoin_selTenpo").removeAttr("disabled");
	$("#idSearch_Jyugyoin_selBusho").removeAttr("disabled");
}
<%'機能概要：戻るボタン押下処理%>
function cfOnclick_JyugyoinReturn() {
	$("#idJyugyoinSearchArea_MeisaiWrapper").html("");
	$("#idJyugyoinSearch_Return").hide();
	$(".conditionJyugyoinSearch").show();
}
<%'機能概要：検索ボタン押下処理%>
function cfOnclick_JyugyoinSearch() {
	if (!cfValidateJyugyoinSearch()) {
		return;
	}
	$(".btnJyugyoinSearch").hide();
	cfExecuteJyugyoinSearch(0, 0);
}
<%'機能概要：リセットボタン押下処理%>
function cfOnclick_JyugyoinReset() {
	document.frmJyugyoinListSearch.reset();
	cfResetKijunDayJyugyoinSearch();
	cfOnChangeTenpoJyugyoinSearch();
	cfOnChangeCodeTypeJyugyoinSearch();
	cfSetWeekdayNameJyugyoinSearch();
	if ($("#idJyugyoinSearch_Return").css("display") == "none") {
		$("#idJyugyoinSearchArea_MeisaiWrapper").html("");
	}
}
<%'機能概要：従業員検索処理%>
function cfExecuteJyugyoinSearch(xHoukou, xStartNum) {
var i;
	<%'コマンドボタンを使用不可にする%>
	$("#idJyugyoinSearchArea image").attr("disabled", "disabled");
	<%'検索用値を取得(初回検索時のみ)%>
	if (xHoukou == 0) {
		<%'初回検索時%>
		agJyugyoinSearch_DispMaxCnt	= document.frmJyugyoinListSearch.selDispNum.value;
		agJyugyoinSearch_TenpoIdx	= document.frmJyugyoinListSearch.selTenpo.value;
		agJyugyoinSearch_Busho		= document.frmJyugyoinListSearch.selBusho.value;
		agJyugyoinSearch_CodeFrom	= document.frmJyugyoinListSearch.txtCodeFrom.value;
		if (!document.frmJyugyoinListSearch.txtCodeTo.disabled) {
			agJyugyoinSearch_CodeTo	= document.frmJyugyoinListSearch.txtCodeTo.value;
		}
		for (i = 0; i < document.frmJyugyoinListSearch.rdoCodeType.length; i++) {
			if (document.frmJyugyoinListSearch.rdoCodeType[i].checked) {
				agJyugyoinSearch_CodeType = document.frmJyugyoinListSearch.rdoCodeType[i].value;
				break;
			}
		}
		agJyugyoinSearch_Name		= document.frmJyugyoinListSearch.txtName.value;
		for (i = 0; i < document.frmJyugyoinListSearch.rdoNameType.length; i++) {
			if (document.frmJyugyoinListSearch.rdoNameType[i].checked) {
				agJyugyoinSearch_NameType = document.frmJyugyoinListSearch.rdoNameType[i].value;
				break;
			}
		}
		agJyugyoinSearch_Year		= document.frmJyugyoinListSearch.selYear.value;
		agJyugyoinSearch_Month		= document.frmJyugyoinListSearch.selMonth.value;
		agJyugyoinSearch_Day		= document.frmJyugyoinListSearch.selDay.value;
		agJyugyoinSearch_KijunDay = agJyugyoinSearch_Year + "/" + agJyugyoinSearch_Month + "/" + agJyugyoinSearch_Day;
		if ($("#idSearch_Jyugyoin_selTenpo").val() == 0) {
			agJyugyoinSearch_DispType = 1;
		} else {
			for (i = 0; i < document.frmJyugyoinListSearch.rdoDispType.length; i++) {
				if (document.frmJyugyoinListSearch.rdoDispType[i].checked) {
					agJyugyoinSearch_DispType = document.frmJyugyoinListSearch.rdoDispType[i].value;
					break;
				}
			}
		}
		if (agJyugyoinSearch_Busho == "0") {
			if ($("#idKigyoSelector").size() != 0) {
				agJyugyoinSearch_KigyoCd = $("#idKigyoSelector").val() - 0;
			} else {
				agJyugyoinSearch_KigyoCd = 0;
			}
			agJyugyoinSearch_Busho = 0;
		} else {
			agJyugyoinSearch_KigyoCd = agJyugyoinSearch_Busho.substring(0, 8) - 0;
			agJyugyoinSearch_Busho = agJyugyoinSearch_Busho.substring(8) - 0;
		}
	}
	<%'選択企業CD取得%>
	<%'待ち画像表示%>
    $("#idAjaxWaitGif").show();
	// Ajax処理実行
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idJyugyoinSearchArea_MeisaiWrapper").load
		(  "../../common_t/selectbox/jyugyoin/JyugyoinSearch_ajax.asp"
		 , {  Mode				: agJyugyoinSearch_Mode
		    , LogonKigyoCd		: agJyugyoinSearch_LogonKigyoCd
		    , LogonId			: agJyugyoinSearch_LogonUserId
		    , KigyoCd			: agJyugyoinSearch_KigyoCd
		    , TenpoIdx			: agJyugyoinSearch_TenpoIdx
		    , BushoCd			: agJyugyoinSearch_Busho
		    , CodeFrom			: agJyugyoinSearch_CodeFrom
		    , CodeTo			: agJyugyoinSearch_CodeTo
		    , CodeType			: agJyugyoinSearch_CodeType
		    , Name				: cfJyugyoinSearch_EscapeSJIS(agJyugyoinSearch_Name)
		    , NameType			: agJyugyoinSearch_NameType
		    , KijunDay			: agJyugyoinSearch_KijunDay
		    , DispType			: agJyugyoinSearch_DispType
		    , KensakuHoukou		: xHoukou
		    , DispMaxCnt		: agJyugyoinSearch_DispMaxCnt
		    , StartNum			: xStartNum
		   }
         , function(text, status) {cfExecuteJyugyoinSearch_CallBack(text, status);}
        );
}
<%'機能概要：従業員検索処理(コールバック)%>
function cfExecuteJyugyoinSearch_CallBack(text, status) {
	<%'Ajax用ｾｯｼｮﾝﾁｪｯｸ関数%>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	
	<%'待ち画像非表示%>
    $("#idAjaxWaitGif").hide();
	if (status == "success") {
		$("#idJyugyoinSearchArea image").removeAttr("disabled");
		if ($(text).find(".forLinkText").size() > 0) {
			$(".conditionJyugyoinSearch").hide();
			$("#idJyugyoinSearch_Return").show();
		}
		<%'画面ｻｲｽﾞを設定%>
		csSetPopupSize();
	}
	$(".btnJyugyoinSearch").show();
}
<%'機能概要：従業員選択時処理%>
function cfOnClickSelectedJyugyoinLink(xValue, xName) {
	if (agJyugyoinSearch_ValueFieldId != null && agJyugyoinSearch_ValueFieldId != "") {
		if ($("#" + agJyugyoinSearch_ValueFieldId).size() != 0) {
			$("#" + agJyugyoinSearch_ValueFieldId).val(xValue);
			$("#" + agJyugyoinSearch_ValueFieldId).trigger("change");
		}
	}
	if (agJyugyoinSearch_NameFieldId != null && agJyugyoinSearch_NameFieldId != "") {
		if ($("#" + agJyugyoinSearch_NameFieldId).size() != 0) {
			$("#" + agJyugyoinSearch_NameFieldId).html(xName);
		}
	}
	cfClosePopup();
}
<%'機能概要：基準日の初期化%>
function cfResetKijunDayJyugyoinSearch() {
	if ($("#" + agJyugyoinSearch_DefaultYearFieldId).size() != 0 && $("#" + agJyugyoinSearch_DefaultMonthFieldId).size() != 0 && $("#" + agJyugyoinSearch_DefaultDayFieldId).size() != 0) {
		$("#idJyugyoinSearch_selYear").val($("#" + agJyugyoinSearch_DefaultYearFieldId).val());
		$("#idJyugyoinSearch_selMonth").val($("#" + agJyugyoinSearch_DefaultMonthFieldId).val());
		$("#idJyugyoinSearch_selDay").val($("#" + agJyugyoinSearch_DefaultDayFieldId).val());
	}
}
<%'機能概要：店舗名が選択なしかありか%>
function cfOnChangeTenpoJyugyoinSearch() {
	if ($("#idSearch_Jyugyoin_selTenpo").val() == 0) {
		$("#idDispTypeArea").hide();
	} else {
		$("#idDispTypeArea").show();
	}
}
<%'機能概要：従業員CDが値指定か範囲指定か%>
function cfOnChangeCodeTypeJyugyoinSearch() {
	if (document.frmJyugyoinListSearch.rdoCodeType[0].checked) {
		document.frmJyugyoinListSearch.txtCodeTo.disabled = "disabled";
		$(document.frmJyugyoinListSearch.txtCodeTo).addClass("txtDisabled");
	} else {
		document.frmJyugyoinListSearch.txtCodeTo.disabled = "";
		$(document.frmJyugyoinListSearch.txtCodeTo).removeClass("txtDisabled");
	}
}
<%'機能概要：基準日の曜日設定%>
function cfSetWeekdayNameJyugyoinSearch() {
	cfSetWeekdayName(document.frmJyugyoinListSearch.selYear, document.frmJyugyoinListSearch.selMonth, document.frmJyugyoinListSearch.selDay, $("#idJyugyoinSearch_WeekDay").get()[0]);
}
<%'機能概要：入力チェック%>
function cfValidateJyugyoinSearch() {
	<%'全角から半角へ変更(From)%>
	cfConvertToHankaku(document.frmJyugyoinListSearch.txtCodeFrom);
	<%'数値チェック(From)%>
	if (!cfValidateIsCode(document.frmJyugyoinListSearch.txtCodeFrom)) {
		return false;
	}
	if (!document.frmJyugyoinListSearch.txtCodeTo.disabled) {
		<%'全角から半角へ変更(To)%>
		cfConvertToHankaku(document.frmJyugyoinListSearch.txtCodeTo);
		<%'数値チェック(To)%>
		if (!cfValidateIsCode(document.frmJyugyoinListSearch.txtCodeTo)) {
			return false;
		}
		<%'大小比較チェック%>
		if (!cfValidateNumCompare(document.frmJyugyoinListSearch.txtCodeFrom, document.frmJyugyoinListSearch.txtCodeTo)) {
			return false;
		}
	}
	<%'名称検索SQLチェック%>
	cfValidateSQL(document.frmJyugyoinListSearch.txtName);
	<%'テキストの場合の数値チェック%>
	cfConvertToHankaku(document.frmJyugyoinListSearch.selYear);
	if (!cfValidateIsCode(document.frmJyugyoinListSearch.selYear)) {
		return false;
	}
	<%'年月日妥当性チェック%>
	if (!cfValidateIsDate(document.frmJyugyoinListSearch.selYear, document.frmJyugyoinListSearch.selMonth, document.frmJyugyoinListSearch.selDay)) {
		return false;
	}
	<%'正常終了%>
	return true;
}

//-->
</script>
<%
End Sub
%>
