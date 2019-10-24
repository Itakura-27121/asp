<!-- RyohantenSearch_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: RyohantenSearch_js.asp
'*	機能概要		: 量販店検索レイヤーJavascript処理
'*	備考			: 
'*  更新履歴		: Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************

Sub asIncludeRyohantenSearchHeader()
'************************************************************************
'*	関数名			: Sub asIncludeRyohantenSearchHeader()
'*	機能概要		: 量販店検索レイヤー用のJavascript定義文を作成
'*	引数			: 無し
'*	備考			:
'*  更新履歴		: Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
%>
<script type="text/javascript">
<!--
var agRyohantenSearch_ValueFieldId = "txtMitsumoriSakiCd";  // 値設定用フィールドID
var agRyohantenSearch_NameFieldId  = "idMitsumoriSakiName"; // 名称設定用フィールドID
var agRyohantenSearch_ValidFieldId = "hidMitsumoriSakiValid"; // 判定設定用フィールドID

var agRyohantenSearch_DispMaxCnt	= 10;
var agRyohantenSearch_CodeFrom		= "";
var agRyohantenSearch_CodeTo		= "";
var agRyohantenSearch_Name			= "";

$(function(){
	<%'量販店検索ボタン押下時処理%>
	$(".RyohantenSecondSearchAreaOpener").live("click", function() {
		afInitializeRyohantenSearchArea();
		if ($(this).children(".ValueFieldId").size()			!= 0) {agRyohantenSearch_ValueFieldId 			= $(this).children(".ValueFieldId").val();}
		if ($(this).children(".NameFieldId").size()				!= 0) {agRyohantenSearch_NameFieldId 			= $(this).children(".NameFieldId").val();}
		if ($(this).children(".ValidFieldId").size()			!= 0) {agRyohantenSearch_ValidFieldId 			= $(this).children(".ValidFieldId").val();}
		<%'量販店検索レイヤーを表示%>
		var xTop  = undefined;
		var xLeft = 100;
		<%	If Not(cfEqDeviceType(G_CON_DEVICE_PC)) Then %>
		xTop  = $(this).position().top - 80;
		if ($(this).parents("div[id='idTokuisakiSearchArea']").size() > 0) {
			xTop +=  $(this).parents("div[id='idTokuisakiSearchArea']").position().top;
		}
		<%	End If %>
		if ($(this).parents("div[id='idTokuisakiSearchArea']").size() > 0) {
			xLeft +=  $(this).parents("div[id='idTokuisakiSearchArea']").position().left;
		}
		cfOpenPopupSecond("idRyohantenSearchArea", xTop, xLeft);
    })
	
})
<%'機能概要：量販店検索画面の初期化%>
function afInitializeRyohantenSearchArea() {
	afOnclick_RyohantenClear();
	$("#idRyohantenSearchArea_MeisaiWrapper").html("");
}
<%'機能概要：検索ボタン押下処理%>
function afOnclick_RyohantenSearch() {
	if (!afValidateRyohantenSearch()) {
		return;
	}
	$(".btnRyohantenSearch").hide();
	afExecuteRyohantenSearch(0, 0);
}
<%'機能概要：クリアボタン押下処理%>
function afOnclick_RyohantenClear() {
	document.frmRyohantenListSearch.reset();
	$("#idRyohantenSearchArea_RyohantenName").html("");
}
<%'機能概要：量販店検索処理%>
function afExecuteRyohantenSearch(xHoukou, xStartNum) {
	<%'コマンドボタンを使用不可にする%>
	$("#idRyohantenSearchArea image").attr("disabled", "disabled");
	<%'検索用値を取得(初回検索時のみ)%>
	if (xHoukou == 0) {
		<%'初回検索時%>
		agRyohantenSearch_DispMaxCnt	= document.frmRyohantenListSearch.selDispNum.value;
		agRyohantenSearch_CodeFrom		= document.frmRyohantenListSearch.txtCodeFrom.value;
		agRyohantenSearch_CodeTo		= document.frmRyohantenListSearch.txtCodeTo.value;
		agRyohantenSearch_Name			= document.frmRyohantenListSearch.txtName.value;
	}
	var xUrl = "../../sf/sff220/ryohanten/RyohantenSearch_ajax.asp";
	var dataMap = {
		  strShiiresakiCd	: $("#hidShiiresakiCd").val()
		, strKaikeiTani		: $("#selKaikeiTani").val()
		, CodeFrom			: agRyohantenSearch_CodeFrom
		, CodeTo			: agRyohantenSearch_CodeTo
		, Name				: afAjaxSearch_EscapeSJIS(agRyohantenSearch_Name)
		, KensakuHoukou		: xHoukou
		, DispMaxCnt		: agRyohantenSearch_DispMaxCnt
		, StartNum			: xStartNum
	}
	<%'待ち画像表示%>
	asjShowAjaxWait("idRyohantenSearchArea");
	
	<%'Ajax処理実行%>
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idRyohantenSearchArea_MeisaiWrapper").load(xUrl, dataMap, afExecuteRyohantenSearch_CallBack);
}
<%'機能概要：量販店検索処理(コールバック)%>
function afExecuteRyohantenSearch_CallBack(text, status) {
	<%'Ajax用ｾｯｼｮﾝﾁｪｯｸ関数%>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	
	<%'待ち画像非表示%>
    asjHideAjaxWait();
    
	if (status == "success") {
		$("#idRyohantenSearchArea image").removeAttr("disabled");
		<%'画面ｻｲｽﾞを設定%>
		csSetPopupSize();
	} else {
		alert("非同期通信に失敗しました");
	}
	$(".btnRyohantenSearch").show();
}
<%'機能概要：量販店選択時処理%>
function afOnClickSelectedRyohantenLink(xValue, xName) {
	if (agRyohantenSearch_ValueFieldId != null && agRyohantenSearch_ValueFieldId != "") {
		if ($("#" + agRyohantenSearch_ValueFieldId).size() != 0) {
			$("#" + agRyohantenSearch_ValueFieldId).val(xValue);
		}
	}
	if (agRyohantenSearch_NameFieldId != null && agRyohantenSearch_NameFieldId != "") {
		if ($("#" + agRyohantenSearch_NameFieldId).size() != 0) {
			$("#" + agRyohantenSearch_NameFieldId).html(xName);
		}
	}
	if (agRyohantenSearch_ValidFieldId != null && agRyohantenSearch_ValidFieldId != "") {
		if ($("#" + agRyohantenSearch_ValidFieldId).size() != 0) {
			$("#" + agRyohantenSearch_ValidFieldId).val("true");
		}
	}
	cfClosePopupSecond();
	if (agRyohantenSearch_ValueFieldId == "txtMitsumoriSakiCd") {
		asjLoadRyohantenName(agRyohantenSearch_ValueFieldId, agRyohantenSearch_NameFieldId);
	}
}
<%'機能概要：入力チェック%>
function afValidateRyohantenSearch() {
	<%'禁則文字チェック%>
	cfValidateSQL(document.frmRyohantenListSearch.txtCodeFrom);
	cfValidateSQL(document.frmRyohantenListSearch.txtCodeTo);
	cfValidateSQL(document.frmRyohantenListSearch.txtName);
	<%'正常終了%>
	return true;
}
//-->
</script>
<%
End Sub
%>
