<!-- ShiiresakiSearch_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: ShiiresakiSearch_js.asp
'*	機能概要		: 仕入先検索レイヤーJavascript処理
'*	備考			: 
'*  更新履歴		: Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************

Sub asIncludeShiiresakiSearchHeader()
'************************************************************************
'*	関数名			: Sub asIncludeShiiresakiSearchHeader()
'*	機能概要		: 仕入先検索レイヤー用のJavascript定義文を作成
'*	引数			: 無し
'*	備考			:
'*  更新履歴		: Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
<script type="text/javascript">
<!--
var agShiiresakiSearch_ValueFieldId = "txtShiiresakiCd";  // 値設定用フィールドID
var agShiiresakiSearch_NameFieldId  = "idShiiresakiName"; // 名称設定用フィールドID
var agShiiresakiSearch_ValidFieldId = "hidShiiresakiValid"; // 判定設定用フィールドID

var agShiiresakiSearch_DispMaxCnt	= 10;
var agShiiresakiSearch_CodeFrom		= "";
var agShiiresakiSearch_CodeTo		= "";
var agShiiresakiSearch_Name			= "";

$(function(){
	<%'仕入先検索ボタン押下時処理%>
	$(".ShiiresakiSecondSearchAreaOpener").live("click", function() {
		afInitializeShiiresakiSearchArea();
		if ($(this).children(".ValueFieldId").size()			!= 0) {agShiiresakiSearch_ValueFieldId 			= $(this).children(".ValueFieldId").val();}
		if ($(this).children(".NameFieldId").size()				!= 0) {agShiiresakiSearch_NameFieldId 			= $(this).children(".NameFieldId").val();}
		if ($(this).children(".ValidFieldId").size()			!= 0) {agShiiresakiSearch_ValidFieldId 			= $(this).children(".ValidFieldId").val();}
		<%'仕入先検索レイヤーを表示%>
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
		cfOpenPopupSecond("idShiiresakiSearchArea", xTop, xLeft);
    })
	
})
<%'機能概要：仕入先検索画面の初期化%>
function afInitializeShiiresakiSearchArea() {
	afOnclick_ShiiresakiClear();
	$("#idShiiresakiSearchArea_MeisaiWrapper").html("");
}
<%'機能概要：検索ボタン押下処理%>
function afOnclick_ShiiresakiSearch() {
	if (!afValidateShiiresakiSearch()) {
		return;
	}
	$(".btnShiiresakiSearch").hide();
	afExecuteShiiresakiSearch(0, 0);
}
<%'機能概要：クリアボタン押下処理%>
function afOnclick_ShiiresakiClear() {
	document.frmShiiresakiListSearch.reset();
	$("#idShiiresakiSearchArea_ShiiresakiName").html("");
}
<%'機能概要：仕入先検索処理%>
function afExecuteShiiresakiSearch(xHoukou, xStartNum) {
	<%'コマンドボタンを使用不可にする%>
	$("#idShiiresakiSearchArea image").attr("disabled", "disabled");
	<%'検索用値を取得(初回検索時のみ)%>
	if (xHoukou == 0) {
		<%'初回検索時%>
		agShiiresakiSearch_DispMaxCnt	= document.frmShiiresakiListSearch.selDispNum.value;
		agShiiresakiSearch_CodeFrom		= document.frmShiiresakiListSearch.txtCodeFrom.value;
		agShiiresakiSearch_CodeTo		= document.frmShiiresakiListSearch.txtCodeTo.value;
		agShiiresakiSearch_Name			= document.frmShiiresakiListSearch.txtName.value;
	}
	var xUrl = "../../sf/sff220/shiiresaki/ShiiresakiSearch_ajax.asp";
	var xKijyunDateYYYYMMDD = $("#txtKijyunYear").val() + $("#selKijyunMonth").val() + $("#selKijyunDay").val()
	var dataMap = {
		  strShiiresakiCd	: $("#hidShiiresakiCd").val()
		, strKaikeiTani		: $("#selKaikeiTani").val()
		, strKijunDate		: xKijyunDateYYYYMMDD
		, CodeFrom			: agShiiresakiSearch_CodeFrom
		, CodeTo			: agShiiresakiSearch_CodeTo
		, Name				: afAjaxSearch_EscapeSJIS(agShiiresakiSearch_Name)
		, KensakuHoukou		: xHoukou
		, DispMaxCnt		: agShiiresakiSearch_DispMaxCnt
		, StartNum			: xStartNum
	}
	<%'待ち画像表示%>
	asjShowAjaxWait("idShiiresakiSearchArea");
    
	<%'Ajax処理実行%>
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idShiiresakiSearchArea_MeisaiWrapper").load(xUrl, dataMap, afExecuteShiiresakiSearch_CallBack);
}
<%'機能概要：仕入先検索処理(コールバック)%>
function afExecuteShiiresakiSearch_CallBack(text, status) {
	<%'Ajax用ｾｯｼｮﾝﾁｪｯｸ関数%>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	
	<%'待ち画像非表示%>
    asjHideAjaxWait();
    
	if (status == "success") {
		$("#idShiiresakiSearchArea image").removeAttr("disabled");
		<%'画面ｻｲｽﾞを設定%>
		csSetPopupSize();
	} else {
		alert("非同期通信に失敗しました");
	}
	$(".btnShiiresakiSearch").show();
}
<%'機能概要：仕入先選択時処理%>
function afOnClickSelectedShiiresakiLink(xValue, xName) {
	if (agShiiresakiSearch_ValueFieldId != null && agShiiresakiSearch_ValueFieldId != "") {
		if ($("#" + agShiiresakiSearch_ValueFieldId).size() != 0) {
			$("#" + agShiiresakiSearch_ValueFieldId).val(xValue);
		}
	}
	if (agShiiresakiSearch_NameFieldId != null && agShiiresakiSearch_NameFieldId != "") {
		if ($("#" + agShiiresakiSearch_NameFieldId).size() != 0) {
			$("#" + agShiiresakiSearch_NameFieldId).val(xName);
		}
	}
	if (agShiiresakiSearch_ValidFieldId != null && agShiiresakiSearch_ValidFieldId != "") {
		if ($("#" + agShiiresakiSearch_ValidFieldId).size() != 0) {
			$("#" + agShiiresakiSearch_ValidFieldId).val("true");
		}
	}
	$("#hidInputMeisaiModify").val("true");
	cfClosePopupSecond();
}
<%'機能概要：入力チェック%>
function afValidateShiiresakiSearch() {
	<%'禁則文字チェック%>
	cfValidateSQL_ById("txtKijyunYear");
	cfValidateSQL(document.frmShiiresakiListSearch.txtCodeFrom);
	cfValidateSQL(document.frmShiiresakiListSearch.txtCodeTo);
	cfValidateSQL(document.frmShiiresakiListSearch.txtName);
	<%'正常終了%>
	return true;
}
//-->
</script>
<%
End Sub
%>
