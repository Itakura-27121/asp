<!-- Jyugyoin2Search_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: Jyugyoin2Search_js.asp
'*	機能概要		: 従業員検索レイヤーJavascript処理
'*	備考			: 
'*	更新履歴		: Rev 12.3.12 企業識別なし版新規作成 by 吉村
'*	更新履歴		: Rev 12.10.25 Android 2.x系でﾚｲﾔｰ下のｵﾌﾞｼﾞｪｸﾄを非表示にする処理追加 by 神田
'************************************************************************

Sub csIncludeJyugyoin2SearchHeader()
'************************************************************************
'*	関数名			: Sub csIncludeJyugyoin2SearchHeader()
'*	機能概要		: 従業員検索レイヤー用のJavascript定義文を作成
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 12.3.12 企業識別なし版新規作成 by 吉村
'*					: Rev 12.8.2  スマホで店舗情報の引き継ぎ箇所を修正 by 佐藤
'*					: Rev 12.8.27 スマホで部署情報の引き継ぎ箇所を修正 by 江崎
'************************************************************************
%>
<script type="text/javascript" src="../../common_t/selectbox/jyugyoin2/Jyugyoin2Search.js"></script>
<script type="text/javascript">
<!--

var agJyugyoin2Search_Mode         = "0";          // モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
var agJyugyoin2Search_LogonKigyoCd = "";           // ﾛｸﾞｵﾝ企業CD
var agJyugyoin2Search_LogonUserId  = "";           // ﾛｸﾞｵﾝﾕｰｻﾞID
var agJyugyoin2Search_LayerTop     = ""            // 従業員検索レイヤーのTOP位置
var agJyugyoin2Search_LayerLeft    = ""            // 従業員検索レイヤーのLEFT位置
var agJyugyoin2Search_HideIdName   = "";           // レイヤー表示時に非表示にするｵﾌﾞｼﾞｪｸﾄID名(Android 2.x系のみ非表示になる)

var agJyugyoin2Search_ValueFieldId = "idJyugyoinCd";   // 値設定用フィールドID
var agJyugyoin2Search_NameFieldId  = "idJyugyoinName"; // 名称設定用フィールドID
var agJyugyoin2Search_DefaultYearFieldId  = ""         // 基準日(年)初期値設定用フィールドID
var agJyugyoin2Search_DefaultMonthFieldId = ""         // 基準日(月)初期値設定用フィールドID
var agJyugyoin2Search_DefaultDayFieldId   = ""         // 基準日(日)初期値設定用フィールドID

var agJyugyoin2Search_DispMaxCnt	= 10;
var agJyugyoin2Search_KigyoCd	= 0;
var agJyugyoin2Search_TenpoIdx	= 0;
var agJyugyoin2Search_Busho		= 0;
var agJyugyoin2Search_CodeFrom	= "";
var agJyugyoin2Search_CodeTo	= "";
var agJyugyoin2Search_CodeType	= 1;
var agJyugyoin2Search_Name		= "";
var agJyugyoin2Search_NameType	= 1;
var agJyugyoin2Search_Year		= "1900";
var agJyugyoin2Search_Month		= "01";
var agJyugyoin2Search_Day		= "01";
var agJyugyoin2Search_KijunDay	= "";
var agJyugyoin2Search_DispType	= 1;

$(function(){
	<%'指定値を取得%>
	if ($(".Jyugyoin2SearchAreaOpener").size() != 0) {
		if ($("#idSelect_Common_Mode").size()         != 0) {agJyugyoin2Search_Mode         = $("#idSelect_Common_Mode").val();}
		if ($("#idSelect_Common_LogonKigyoCd").size() != 0) {agJyugyoin2Search_LogonKigyoCd = $("#idSelect_Common_LogonKigyoCd").val();}
		if ($("#idSelect_Common_LogonUserId").size()  != 0) {agJyugyoin2Search_LogonUserId  = $("#idSelect_Common_LogonUserId").val();}
		if ($("#idSearch_Jyugyoin2_LayerTop").size()      != 0) {agJyugyoin2Search_LayerTop     = $("#idSearch_Jyugyoin2_LayerTop").val();}
		if ($("#idSearch_Jyugyoin2_LayerLeft").size()     != 0) {agJyugyoin2Search_LayerLeft    = $("#idSearch_Jyugyoin2_LayerLeft").val();}
		if ($("#idSearch_Jyugyoin2_HideIdName").size()    != 0) {agJyugyoin2Search_HideIdName   = $("#idSearch_Jyugyoin2_HideIdName").val();}
		<%'従業員検索固有%>
		if ($("#idSearch_Jyugyoin2ValueFieldId").size()			!= 0) {agJyugyoin2Search_ValueFieldId 			= $("#idSearch_Jyugyoin2ValueFieldId").val();}
		if ($("#idSearch_Jyugyoin2NameFieldId").size()			!= 0) {agJyugyoin2Search_NameFieldId	 		= $("#idSearch_Jyugyoin2NameFieldId").val();}
		if ($("#idSearch_Jyugyoin2DefaultYearFieldId").size()	!= 0) {agJyugyoin2Search_DefaultYearFieldId		= $("#idSearch_Jyugyoin2DefaultYearFieldId").val();}
		if ($("#idSearch_Jyugyoin2DefaultMonthFieldId").size()	!= 0) {agJyugyoin2Search_DefaultMonthFieldId	= $("#idSearch_Jyugyoin2DefaultMonthFieldId").val();}
		if ($("#idSearch_Jyugyoin2DefaultDayFieldId").size()	!= 0) {agJyugyoin2Search_DefaultDayFieldId		= $("#idSearch_Jyugyoin2DefaultDayFieldId").val();}
	}
	<%'従業員検索ボタン押下時処理%>
	$(".Jyugyoin2SearchAreaOpener").click(function(){
		if ($("select#idKigyoSelector").size() > 0) {
			if ($("#idKigyoSelector").val() == "0") {
				alert(cfReplaceMessage(MSG_ERR001, "企業"));
				return;
			}
		}
		cfInitializeJyugyoin2SearchArea();
		<%'レイヤー表示の初期処理%>
		agOpenPopupHideIdName = agJyugyoin2Search_HideIdName;
		<%'従業員検索レイヤーを表示%>
		if ((agJyugyoin2Search_LayerTop != "") && (agJyugyoin2Search_LayerLeft != "")) {
			cfOpenPopup("idJyugyoin2SearchArea", agJyugyoin2Search_LayerTop, agJyugyoin2Search_LayerLeft);
		} else if (agJyugyoin2Search_LayerTop != "") {
			cfOpenPopup("idJyugyoin2SearchArea", agJyugyoin2Search_LayerTop);
		} else if (agJyugyoin2Search_LayerLeft != "") {
			cfOpenPopup("idJyugyoin2SearchArea", undefined, agJyugyoin2Search_LayerLeft);
		} else {
			cfOpenPopup("idJyugyoin2SearchArea");
		}
    })
	
})
<%'機能概要：従業員検索画面の初期化%>
function cfInitializeJyugyoin2SearchArea() {
	var xVal;
	document.frmJyugyoinListSearch.reset();
	$("#idSearch_Jyugyoin2_selTenpo").attr("disabled", "disabled");
	$("#idSearch_Jyugyoin2_selBusho").attr("disabled", "disabled");
	<% If CStr(Session("wk_ComType")) = CON_TENPO Then %>
	var opt = "<option value=\"<% = Session("WK_BrcCd") %>\">自店舗</option>";
	$("#idSearch_Jyugyoin2_selTenpo").html(opt);
	<% Else %>
	if ($("#idTenpoSelector").size() > 0) {
	
		$("#idSearch_Jyugyoin2_selTenpo").html($("#idTenpoSelector").html());
		if ($("#idTenpoSelector").val() != null) {
			$("#idSearch_Jyugyoin2_selTenpo").val($("#idTenpoSelector").val()[0]);
		}
	}
	if ($("#idSearch_Jyugyoin2_selTenpo>option[value=0]").size() == 0) {
		$("#idSearch_Jyugyoin2_selTenpo").html("<option value=0>選択無し</option>"  + $("#idSearch_Jyugyoin2_selTenpo").html());
	}
	<% End If %>
	if ($("#idBusho2Selector").size() > 0) {
		$("#idSearch_Jyugyoin2_selBusho").html($("#idBusho2Selector").html());
		if ($("#idBusho2Selector").val() != null) {
			if (agJyugyoin2Search_Mode == "3") {
				$("#idSearch_Jyugyoin2_selBusho").get()[0].selectedIndex = $("#idBusho2Selector").get()[0].selectedIndex;
			} else {
				$("#idSearch_Jyugyoin2_selBusho").val($("#idBusho2Selector").val()[0]);
			}
		}
	}
	if ($("#idSearch_Jyugyoin2_selBusho>option[value=0]").size() == 0) {
		$("#idSearch_Jyugyoin2_selBusho").html("<option value=0>選択無し</option>"  + $("#idSearch_Jyugyoin2_selBusho").html());
	}
	cfResetKijunDayJyugyoin2Search();
	cfOnChangeTenpoJyugyoin2Search();
	cfOnChangeCodeTypeJyugyoin2Search();
	cfSetWeekdayNameJyugyoin2Search();
	
	//スマホで店舗情報の引き継ぎがうまくセットされないのでここでもう一回セットする。
	if ($("#idTenpoSelector").size() > 0) {
	
		$("#idSearch_Jyugyoin2_selTenpo").html($("#idTenpoSelector").html());
		if ($("#idTenpoSelector").val() != null) {
			$("#idSearch_Jyugyoin2_selTenpo").val($("#idTenpoSelector").val()[0]);
		}
	}
	
	//スマホで部署情報の引き継ぎがうまくセットされないのでここでもう一回セットする。
	if ($("#idBusho2Selector").size() > 0) {
		$("#idSearch_Jyugyoin2_selBusho").html($("#idBusho2Selector").html());
		if ($("#idBusho2Selector").val() != null) {
			if (agJyugyoin2Search_Mode == "3") {
				$("#idSearch_Jyugyoin2_selBusho").get()[0].selectedIndex = $("#idBusho2Selector").get()[0].selectedIndex;
			} else {
				$("#idSearch_Jyugyoin2_selBusho").val($("#idBusho2Selector").val());
			}
		}
	}		

	$("#idJyugyoin2SearchArea_MeisaiWrapper").html("");
	$("#idJyugyoin2Search_Return").hide();
	$(".conditionJyugyoin2Search").show();
	
	$("#idSearch_Jyugyoin2_selTenpo").removeAttr("disabled");
	$("#idSearch_Jyugyoin2_selBusho").removeAttr("disabled");
}
<%'機能概要：戻るボタン押下処理%>
function cfOnclick_JyugyoinReturn() {
	$("#idJyugyoin2SearchArea_MeisaiWrapper").html("");
	$("#idJyugyoin2Search_Return").hide();
	$(".conditionJyugyoin2Search").show();
}
<%'機能概要：検索ボタン押下処理%>
function cfOnclick_Jyugyoin2Search() {
	if (!cfValidateJyugyoin2Search()) {
		return;
	}
	$(".btnJyugyoin2Search").hide();
	cfExecuteJyugyoin2Search(0, 0);
}
<%'機能概要：リセットボタン押下処理%>
function cfOnclick_JyugyoinReset() {
	document.frmJyugyoinListSearch.reset();
	cfResetKijunDayJyugyoin2Search();
	cfOnChangeTenpoJyugyoin2Search();
	cfOnChangeCodeTypeJyugyoin2Search();
	cfSetWeekdayNameJyugyoin2Search();
	if ($("#idJyugyoin2Search_Return").css("display") == "none") {
		$("#idJyugyoin2SearchArea_MeisaiWrapper").html("");
	}
}
<%'機能概要：従業員検索処理%>
function cfExecuteJyugyoin2Search(xHoukou, xStartNum) {
var i;
	<%'コマンドボタンを使用不可にする%>
	$("#idJyugyoin2SearchArea image").attr("disabled", "disabled");
	<%'検索用値を取得(初回検索時のみ)%>
	if (xHoukou == 0) {
		<%'初回検索時%>
		agJyugyoin2Search_DispMaxCnt	= document.frmJyugyoinListSearch.selDispNum.value;
		agJyugyoin2Search_TenpoIdx	= document.frmJyugyoinListSearch.selTenpo.value;
		agJyugyoin2Search_Busho		= document.frmJyugyoinListSearch.selBusho.value;
		agJyugyoin2Search_CodeFrom	= document.frmJyugyoinListSearch.txtCodeFrom.value;
		if (!document.frmJyugyoinListSearch.txtCodeTo.disabled) {
			agJyugyoin2Search_CodeTo	= document.frmJyugyoinListSearch.txtCodeTo.value;
		}
		for (i = 0; i < document.frmJyugyoinListSearch.rdoCodeType.length; i++) {
			if (document.frmJyugyoinListSearch.rdoCodeType[i].checked) {
				agJyugyoin2Search_CodeType = document.frmJyugyoinListSearch.rdoCodeType[i].value;
				break;
			}
		}
		agJyugyoin2Search_Name		= document.frmJyugyoinListSearch.txtName.value;
		for (i = 0; i < document.frmJyugyoinListSearch.rdoNameType.length; i++) {
			if (document.frmJyugyoinListSearch.rdoNameType[i].checked) {
				agJyugyoin2Search_NameType = document.frmJyugyoinListSearch.rdoNameType[i].value;
				break;
			}
		}
		agJyugyoin2Search_Year		= document.frmJyugyoinListSearch.selYear.value;
		agJyugyoin2Search_Month		= document.frmJyugyoinListSearch.selMonth.value;
		agJyugyoin2Search_Day		= document.frmJyugyoinListSearch.selDay.value;
		agJyugyoin2Search_KijunDay = agJyugyoin2Search_Year + "/" + agJyugyoin2Search_Month + "/" + agJyugyoin2Search_Day;
		if ($("#idSearch_Jyugyoin2_selTenpo").val() == 0) {
			agJyugyoin2Search_DispType = 1;
		} else {
			for (i = 0; i < document.frmJyugyoinListSearch.rdoDispType.length; i++) {
				if (document.frmJyugyoinListSearch.rdoDispType[i].checked) {
					agJyugyoin2Search_DispType = document.frmJyugyoinListSearch.rdoDispType[i].value;
					break;
				}
			}
		}
		if (agJyugyoin2Search_Busho == "0") {
			agJyugyoin2Search_Busho = 0;
		} else {
			agJyugyoin2Search_Busho = agJyugyoin2Search_Busho - 0;
		}
	}
	<%'選択企業CD取得%>
	if ($("#idKigyoSelector").size() != 0) {
		agJyugyoin2Search_KigyoCd = $("#idKigyoSelector").val() - 0;
	} else {
		agJyugyoin2Search_KigyoCd = 0;
	}
	<%'待ち画像表示%>
    $("#idAjaxWaitGif").show();
	// Ajax処理実行
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idJyugyoin2SearchArea_MeisaiWrapper").load
		(  "../../common_t/selectbox/jyugyoin2/Jyugyoin2Search_ajax.asp"
		 , {  Mode				: agJyugyoin2Search_Mode
		    , LogonKigyoCd		: agJyugyoin2Search_LogonKigyoCd
		    , LogonId			: agJyugyoin2Search_LogonUserId
		    , KigyoCd			: agJyugyoin2Search_KigyoCd
		    , TenpoIdx			: agJyugyoin2Search_TenpoIdx
		    , BushoCd			: agJyugyoin2Search_Busho
		    , CodeFrom			: agJyugyoin2Search_CodeFrom
		    , CodeTo			: agJyugyoin2Search_CodeTo
		    , CodeType			: agJyugyoin2Search_CodeType
		    , Name				: cfJyugyoin2Search_EscapeSJIS(agJyugyoin2Search_Name)
		    , NameType			: agJyugyoin2Search_NameType
		    , KijunDay			: agJyugyoin2Search_KijunDay
		    , DispType			: agJyugyoin2Search_DispType
		    , KensakuHoukou		: xHoukou
		    , DispMaxCnt		: agJyugyoin2Search_DispMaxCnt
		    , StartNum			: xStartNum
		   }
         , function(text, status) {cfExecuteJyugyoin2Search_CallBack(text, status);}
        );
}
<%'機能概要：従業員検索処理(コールバック)%>
function cfExecuteJyugyoin2Search_CallBack(text, status) {
	<%'Ajax用ｾｯｼｮﾝﾁｪｯｸ関数%>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	
	<%'待ち画像非表示%>
    $("#idAjaxWaitGif").hide();
	if (status == "success") {
		$("#idJyugyoin2SearchArea image").removeAttr("disabled");
		if ($(text).find(".forLinkText").size() > 0) {
			$(".conditionJyugyoin2Search").hide();
			$("#idJyugyoin2Search_Return").show();
		}
		<%'画面ｻｲｽﾞを設定%>
		csSetPopupSize();
	}
	$(".btnJyugyoin2Search").show();
}
<%'機能概要：従業員選択時処理%>
function cfOnClickSelectedJyugyoinLink(xValue, xName) {
	if (agJyugyoin2Search_ValueFieldId != null && agJyugyoin2Search_ValueFieldId != "") {
		if ($("#" + agJyugyoin2Search_ValueFieldId).size() != 0) {
			$("#" + agJyugyoin2Search_ValueFieldId).val(xValue);
			$("#" + agJyugyoin2Search_ValueFieldId).trigger("change");
		}
	}
	if (agJyugyoin2Search_NameFieldId != null && agJyugyoin2Search_NameFieldId != "") {
		if ($("#" + agJyugyoin2Search_NameFieldId).size() != 0) {
			$("#" + agJyugyoin2Search_NameFieldId).html(xName);
		}
	}
	cfClosePopup();
}
<%'機能概要：基準日の初期化%>
function cfResetKijunDayJyugyoin2Search() {
	if ($("#" + agJyugyoin2Search_DefaultYearFieldId).size() != 0 && $("#" + agJyugyoin2Search_DefaultMonthFieldId).size() != 0 && $("#" + agJyugyoin2Search_DefaultDayFieldId).size() != 0) {
		$("#idJyugyoin2Search_selYear").val($("#" + agJyugyoin2Search_DefaultYearFieldId).val());
		$("#idJyugyoin2Search_selMonth").val($("#" + agJyugyoin2Search_DefaultMonthFieldId).val());
		$("#idJyugyoin2Search_selDay").val($("#" + agJyugyoin2Search_DefaultDayFieldId).val());
	}
}
<%'機能概要：店舗名が選択なしかありか%>
function cfOnChangeTenpoJyugyoin2Search() {
	if ($("#idSearch_Jyugyoin2_selTenpo").val() == 0) {
		$("#idDispTypeArea").hide();
	} else {
		$("#idDispTypeArea").show();
	}
}
<%'機能概要：従業員CDが値指定か範囲指定か%>
function cfOnChangeCodeTypeJyugyoin2Search() {
	if (document.frmJyugyoinListSearch.rdoCodeType[0].checked) {
		document.frmJyugyoinListSearch.txtCodeTo.disabled = "disabled";
		$(document.frmJyugyoinListSearch.txtCodeTo).addClass("txtDisabled");
	} else {
		document.frmJyugyoinListSearch.txtCodeTo.disabled = "";
		$(document.frmJyugyoinListSearch.txtCodeTo).removeClass("txtDisabled");
	}
}
<%'機能概要：基準日の曜日設定%>
function cfSetWeekdayNameJyugyoin2Search() {
	cfSetWeekdayName(document.frmJyugyoinListSearch.selYear, document.frmJyugyoinListSearch.selMonth, document.frmJyugyoinListSearch.selDay, $("#idJyugyoin2Search_WeekDay").get()[0]);
}
<%'機能概要：入力チェック%>
function cfValidateJyugyoin2Search() {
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
