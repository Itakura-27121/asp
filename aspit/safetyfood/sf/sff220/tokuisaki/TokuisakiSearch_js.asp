<!-- TokuisakiSearch_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: TokuisakiSearch_js.asp
'*	機能概要		: 得意先検索レイヤーJavascript処理
'*	備考			: 
'*  更新履歴		: Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************

Sub asIncludeTokuisakiSearchHeader()
'************************************************************************
'*	関数名			: Sub asIncludeTokuisakiSearchHeader()
'*	機能概要		: 得意先検索レイヤー用のJavascript定義文を作成
'*	引数			: 無し
'*	備考			:
'*  更新履歴		: Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
<script type="text/javascript">
<!--
var agTokuisakiSearch_ValueFieldId = "txtMitsumoriSakiCd";  // 値設定用フィールドID
var agTokuisakiSearch_NameFieldId  = "idMitsumoriSakiName"; // 名称設定用フィールドID
var agTokuisakiSearch_ValidFieldId = "hidMitsumoriSakiValid"; // 判定設定用フィールドID

var agTokuisakiSearch_DispMaxCnt	= 10;
var agTokuisakiSearch_RyohantenCd	= "";
var agTokuisakiSearch_NothingOnly	= "";
var agTokuisakiSearch_CodeFrom		= "";
var agTokuisakiSearch_CodeTo		= "";
var agTokuisakiSearch_Name			= "";
var agTokuisakiSearch_Address		= "";;
var agTokuisakiSearch_Tel			= "";;

$(function(){
	<%'得意先検索ボタン押下時処理%>
	$(".TokuisakiSearchAreaOpener").live("click", function() {
		afInitializeTokuisakiSearchArea();
		if ($(this).children(".ValueFieldId").size()			!= 0) {agTokuisakiSearch_ValueFieldId 			= $(this).children(".ValueFieldId").val();}
		if ($(this).children(".NameFieldId").size()				!= 0) {agTokuisakiSearch_NameFieldId 			= $(this).children(".NameFieldId").val();}
		if ($(this).children(".ValidFieldId").size()			!= 0) {agTokuisakiSearch_ValidFieldId 			= $(this).children(".ValidFieldId").val();}
		<%'得意先検索レイヤーを表示%>
		var xTop  = undefined;
		var xLeft = 100;
		<%	If Not(cfEqDeviceType(G_CON_DEVICE_PC)) Then %>
		xTop  = $(this).position().top - 80;
		<%	End If %>
		cfOpenPopup("idTokuisakiSearchArea", xTop, xLeft);
    })
	
})
<%'機能概要：得意先検索画面の初期化%>
function afInitializeTokuisakiSearchArea() {
	afOnclick_TokuisakiClear();
	$("#idTokuisakiSearchArea_MeisaiWrapper").html("");
}
<%'機能概要：検索ボタン押下処理%>
function afOnclick_TokuisakiSearch() {
	if (!afValidateTokuisakiSearch()) {
		return;
	}
	$(".btnTokuisakiSearch").hide();
	afExecuteTokuisakiSearch(0, 0);
}
<%'機能概要：クリアボタン押下処理%>
function afOnclick_TokuisakiClear() {
	document.frmTokuisakiListSearch.reset();
	$("#idTokuisakiSearchArea_RyohantenName").html("");
	afOnClickTokuisakiNothingOnly();
}
<%'機能概要：得意先検索処理%>
function afExecuteTokuisakiSearch(xHoukou, xStartNum) {
	<%'コマンドボタンを使用不可にする%>
	$("#idTokuisakiSearchArea image").attr("disabled", "disabled");
	<%'検索用値を取得(初回検索時のみ)%>
	if (xHoukou == 0) {
		<%'初回検索時%>
		agTokuisakiSearch_DispMaxCnt	= document.frmTokuisakiListSearch.selDispNum.value;
		agTokuisakiSearch_RyohantenCd	= document.frmTokuisakiListSearch.txtRyohantenCd.value;
		agTokuisakiSearch_NothingOnly	= ($("#chkTokuisakiSearchArea_NothingOnly").checked()) ? "1" : "0"
		agTokuisakiSearch_CodeFrom		= document.frmTokuisakiListSearch.txtCodeFrom.value;
		agTokuisakiSearch_CodeTo		= document.frmTokuisakiListSearch.txtCodeTo.value;
		agTokuisakiSearch_Name			= document.frmTokuisakiListSearch.txtName.value;
		agTokuisakiSearch_Address		= document.frmTokuisakiListSearch.txtAddress.value;
		agTokuisakiSearch_Tel			= document.frmTokuisakiListSearch.txtTel.value;
	}
	var xUrl = "../../sf/sff220/tokuisaki/TokuisakiSearch_ajax.asp";
	var xKijyunDateYYYYMMDD = $("#txtKijyunYear").val() + $("#selKijyunMonth").val() + $("#selKijyunDay").val()
	var dataMap = {
		  strShiiresakiCd	: $("#hidShiiresakiCd").val()
		, strKaikeiTani		: $("#selKaikeiTani").val()
		, strKijunDate		: xKijyunDateYYYYMMDD
		, RyohantenCd		: agTokuisakiSearch_RyohantenCd
		, NothingOnly		: agTokuisakiSearch_NothingOnly
		, CodeFrom			: agTokuisakiSearch_CodeFrom
		, CodeTo			: agTokuisakiSearch_CodeTo
		, Name				: afAjaxSearch_EscapeSJIS(agTokuisakiSearch_Name)
		, Address			: afAjaxSearch_EscapeSJIS(agTokuisakiSearch_Address)
		, Tel				: afAjaxSearch_EscapeSJIS(agTokuisakiSearch_Tel)
		, KensakuHoukou		: xHoukou
		, DispMaxCnt		: agTokuisakiSearch_DispMaxCnt
		, StartNum			: xStartNum
	}
	<%'待ち画像表示%>
	asjShowAjaxWait("idTokuisakiSearchArea");
	
	<%'Ajax処理実行%>
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idTokuisakiSearchArea_MeisaiWrapper").load(xUrl, dataMap, afExecuteTokuisakiSearch_CallBack);
}
<%'機能概要：得意先検索処理(コールバック)%>
function afExecuteTokuisakiSearch_CallBack(text, status) {
	<%'Ajax用ｾｯｼｮﾝﾁｪｯｸ関数%>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	
	<%'待ち画像非表示%>
    asjHideAjaxWait();
    
	if (status == "success") {
		$("#idTokuisakiSearchArea image").removeAttr("disabled");
		<%'画面ｻｲｽﾞを設定%>
		csSetPopupSize();
	} else {
		alert("非同期通信に失敗しました");
	}
	$(".btnTokuisakiSearch").show();
}
<%'機能概要：得意先選択時処理%>
function afOnClickSelectedTokuisakiLink(xValue, xName) {
	if (agTokuisakiSearch_ValueFieldId != null && agTokuisakiSearch_ValueFieldId != "") {
		if ($("#" + agTokuisakiSearch_ValueFieldId).size() != 0) {
			$("#" + agTokuisakiSearch_ValueFieldId).val(xValue);
		}
	}
	if (agTokuisakiSearch_NameFieldId != null && agTokuisakiSearch_NameFieldId != "") {
		if ($("#" + agTokuisakiSearch_NameFieldId).size() != 0) {
			$("#" + agTokuisakiSearch_NameFieldId).html(xName);
		}
	}
	if (agTokuisakiSearch_ValidFieldId != null && agTokuisakiSearch_ValidFieldId != "") {
		if ($("#" + agTokuisakiSearch_ValidFieldId).size() != 0) {
			$("#" + agTokuisakiSearch_ValidFieldId).val("true");
		}
	}
	cfClosePopup();
	if (agTokuisakiSearch_ValueFieldId == "txtMitsumoriSakiCd") {
		asjLoadTokuisakiName(agTokuisakiSearch_ValueFieldId, agTokuisakiSearch_NameFieldId);
	}
}
<%'機能概要：入力チェック%>
function afValidateTokuisakiSearch() {
	<%'禁則文字チェック%>
	cfValidateSQL_ById("txtKijyunYear");
	cfValidateSQL(document.frmTokuisakiListSearch.txtRyohantenCd);
	cfValidateSQL(document.frmTokuisakiListSearch.txtCodeFrom);
	cfValidateSQL(document.frmTokuisakiListSearch.txtCodeTo);
	cfValidateSQL(document.frmTokuisakiListSearch.txtName);
	cfValidateSQL(document.frmTokuisakiListSearch.txtAddress);
	cfValidateSQL(document.frmTokuisakiListSearch.txtTel);
	<%'正常終了%>
	return true;
}
<%'機能概要：設定無しのみチェックボックス押下時の処理%>
function afOnClickTokuisakiNothingOnly() {
	if ($("#chkTokuisakiSearchArea_NothingOnly").checked()) {
		$("#tdTokuisakiSearchArea_RyohantenCdNormal").hide();
		$("#tdTokuisakiSearchArea_RyohantenCdNothingOnly").show();
		$("#txtTokuisakiSearchArea_RyohantenCd").attr("disabled", "disabled");
		$("#txtTokuisakiSearchArea_RyohantenCd").addClass("txtDisabled")
	} else {
		$("#tdTokuisakiSearchArea_RyohantenCdNothingOnly").hide();
		$("#tdTokuisakiSearchArea_RyohantenCdNormal").show();
		$("#txtTokuisakiSearchArea_RyohantenCd").removeAttr("disabled");
		$("#txtTokuisakiSearchArea_RyohantenCd").removeClass("txtDisabled")
	}
}
//-->
</script>
<%
End Sub
%>
