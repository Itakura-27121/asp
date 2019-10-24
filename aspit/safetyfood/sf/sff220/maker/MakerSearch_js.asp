<!-- MakerSearch_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: MakerSearch_js.asp
'*	機能概要		: メーカー検索レイヤーJavascript処理
'*	備考			: 
'*  更新履歴		: Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************

Sub asIncludeMakerSearchHeader()
'************************************************************************
'*	関数名			: Sub asIncludeMakerSearchHeader()
'*	機能概要		: メーカー検索レイヤー用のJavascript定義文を作成
'*	引数			: 無し
'*	備考			:
'*  更新履歴		: Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
<script type="text/javascript">
<!--
var agMakerSearch_ValueFieldId = "txtMakerCd";  // 値設定用フィールドID
var agMakerSearch_NameFieldId  = "idMakerName"; // 名称設定用フィールドID
var agMakerSearch_ValidFieldId = "hidMakerValid"; // 判定設定用フィールドID

var agMakerSearch_DispMaxCnt	= 10;
var agMakerSearch_CodeFrom		= "";
var agMakerSearch_CodeTo		= "";
var agMakerSearch_Name			= "";

$(function(){
	<%'メーカー検索ボタン押下時処理%>
	$(".MakerSecondSearchAreaOpener").live("click", function() {
		afInitializeMakerSearchArea();
		if ($(this).children(".ValueFieldId").size()			!= 0) {agMakerSearch_ValueFieldId 			= $(this).children(".ValueFieldId").val();}
		if ($(this).children(".NameFieldId").size()				!= 0) {agMakerSearch_NameFieldId 			= $(this).children(".NameFieldId").val();}
		if ($(this).children(".ValidFieldId").size()			!= 0) {agMakerSearch_ValidFieldId 			= $(this).children(".ValidFieldId").val();}
		<%'メーカー検索レイヤーを表示%>
		var xTop  = undefined;
		var xLeft = 100;
		<%	If Not(cfEqDeviceType(G_CON_DEVICE_PC)) Then %>
		xTop  = $(this).position().top - 80;
		if ($(this).parents("div[id='idInputMeisaiLayer']").size() > 0) {
			xTop +=  $(this).parents("div[id='idInputMeisaiLayer']").position().top;
		}
		<%	End If %>
		if ($(this).parents("div[id='idInputMeisaiLayer']").size() > 0) {
			xLeft +=  $(this).parents("div[id='idInputMeisaiLayer']").position().left;
		}
		cfOpenPopupSecond("idMakerSearchArea", xTop, xLeft);
    })
	
})
<%'機能概要：メーカー検索画面の初期化%>
function afInitializeMakerSearchArea() {
	afOnclick_MakerClear();
	$("#idMakerSearchArea_MeisaiWrapper").html("");
}
<%'機能概要：検索ボタン押下処理%>
function afOnclick_MakerSearch() {
	if (!afValidateMakerSearch()) {
		return;
	}
	$(".btnMakerSearch").hide();
	afExecuteMakerSearch(0, 0);
}
<%'機能概要：クリアボタン押下処理%>
function afOnclick_MakerClear() {
	document.frmMakerListSearch.reset();
	$("#idMakerSearchArea_MakerName").html("");
}
<%'機能概要：メーカー検索処理%>
function afExecuteMakerSearch(xHoukou, xStartNum) {
	<%'コマンドボタンを使用不可にする%>
	$("#idMakerSearchArea image").attr("disabled", "disabled");
	<%'検索用値を取得(初回検索時のみ)%>
	if (xHoukou == 0) {
		<%'初回検索時%>
		agMakerSearch_DispMaxCnt	= document.frmMakerListSearch.selDispNum.value;
		agMakerSearch_CodeFrom		= document.frmMakerListSearch.txtCodeFrom.value;
		agMakerSearch_CodeTo		= document.frmMakerListSearch.txtCodeTo.value;
		agMakerSearch_Name			= document.frmMakerListSearch.txtName.value;
	}
	var xUrl = "../../sf/sff220/maker/MakerSearch_ajax.asp";
	var dataMap = {
		  strShiiresakiCd	: $("#hidShiiresakiCd").val()
		, CodeFrom			: agMakerSearch_CodeFrom
		, CodeTo			: agMakerSearch_CodeTo
		, Name				: afAjaxSearch_EscapeSJIS(agMakerSearch_Name)
		, KensakuHoukou		: xHoukou
		, DispMaxCnt		: agMakerSearch_DispMaxCnt
		, StartNum			: xStartNum
	}
	<%'待ち画像表示%>
	asjShowAjaxWait("idMakerSearchArea");
	
	<%'Ajax処理実行%>
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idMakerSearchArea_MeisaiWrapper").load(xUrl, dataMap, afExecuteMakerSearch_CallBack);
}
<%'機能概要：メーカー検索処理(コールバック)%>
function afExecuteMakerSearch_CallBack(text, status) {
	<%'Ajax用ｾｯｼｮﾝﾁｪｯｸ関数%>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	
	<%'待ち画像非表示%>
    asjHideAjaxWait();
    
	if (status == "success") {
		$("#idMakerSearchArea image").removeAttr("disabled");
		<%'画面ｻｲｽﾞを設定%>
		csSetPopupSize();
	} else {
		alert("非同期通信に失敗しました");
	}
	$(".btnMakerSearch").show();
}
<%'機能概要：メーカー選択時処理%>
function afOnClickSelectedMakerLink(xValue, xName) {
	if (agMakerSearch_ValueFieldId != null && agMakerSearch_ValueFieldId != "") {
		if ($("#" + agMakerSearch_ValueFieldId).size() != 0) {
			$("#" + agMakerSearch_ValueFieldId).val(xValue);
		}
	}
	if (agMakerSearch_NameFieldId != null && agMakerSearch_NameFieldId != "") {
		if ($("#" + agMakerSearch_NameFieldId).size() != 0) {
			$("#" + agMakerSearch_NameFieldId).val(xName);
		}
	}
	if (agMakerSearch_ValidFieldId != null && agMakerSearch_ValidFieldId != "") {
		if ($("#" + agMakerSearch_ValidFieldId).size() != 0) {
			$("#" + agMakerSearch_ValidFieldId).val("true");
		}
	}
	$("#hidInputMeisaiModify").val("true");
	cfClosePopupSecond();
}
<%'機能概要：入力チェック%>
function afValidateMakerSearch() {
	<%'禁則文字チェック%>
	cfValidateSQL(document.frmMakerListSearch.txtCodeFrom);
	cfValidateSQL(document.frmMakerListSearch.txtCodeTo);
	cfValidateSQL(document.frmMakerListSearch.txtName);
	<%'正常終了%>
	return true;
}
//-->
</script>
<%
End Sub
%>
