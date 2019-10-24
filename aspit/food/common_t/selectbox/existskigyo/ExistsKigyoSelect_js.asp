<!-- Rev 13.3.19 ExistsKigyoSelect_js.asp -->
<%
'************************************************************************
'*  モジュール名　: ExistsKigyoSelect_js.asp
'*  機能概要　　　: 企業セレクト共通Javascript処理
'*  備考　　　　　:
'*  更新履歴　　　: Rev 13.3.19 新規作成 by tamura
'************************************************************************
%>

<%
Sub csIncludeExistsKigyoSelectHeader()
'************************************************************************
'*  関数名　　: Sub csIncludeExistsKigyoSelectHeader()
'*  機能概要　: 企業セレクトボックス用のHTMLヘッダ内イクルード文を作成
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 13.3.19 新規作成 by tamura
'************************************************************************
%>
<script type="text/javascript" src="../../common_t/selectbox/existskigyo/ExistsKigyo.js"></script>
<script type="text/javascript">
<!--

var agExistsKigyoSelect_Mode          = "0";		// モード(0:M_企業仕入先から取得)
var agExistsKigyoSelect_LogonShiireCd = "";		// ﾛｸﾞｵﾝ仕入先CD
var agExistsKigyoSelect_LogonEigyoCd  = "";		// ﾛｸﾞｵﾝ営業所CD
var agExistsKigyoSelect_InitValue     = "0";		// 初期選択値(企業CD[8])
var agExistsKigyoSelect_FlagNoSelect  = "1";		// 選択無し表示ﾌﾗｸﾞ(0:表示しない 1:表示する)
var agExistsKigyoSelect_FormId        = "";		// 所属フォーム名
var agExistsKigyoSelect_ExistsTable   = "";	// exists条件テーブル

var agExistsKigyoSelect_CoupledFlag   = false;	// 連動フラグ
var agExistsKigyoSelect_InitFlag      = true;	// 初期表示フラグ
var agExistsKigyoSelect_DisabledFlag  = false;	// 不活性フラグ
var agExistsKigyoSelect_LoadFlag      = false;	// ロード中フラグ

$(function(){

	// 指定値を取得
	if ($("#idExistsKigyoSelector").size() != 0) {
		if ($("#idSelect_Common_Mode").size()         != 0) {agExistsKigyoSelect_Mode          = $("#idSelect_Common_Mode").val();}
		if ($("#idSelect_Common_LogonShiireCd").size()!= 0) {agExistsKigyoSelect_LogonShiireCd = $("#idSelect_Common_LogonShiireCd").val();}
		if ($("#idSelect_Common_LogonEigyoCd").size() != 0) {agExistsKigyoSelect_LogonEigyoCd  = $("#idSelect_Common_LogonEigyoCd").val();}
		if ($("#idSelect_Common_FormId").size()       != 0) {agExistsKigyoSelect_FormId        = $("#idSelect_Common_FormId").val();}
		if ($("#idSelect_ExistsKigyo_InitValue").size()    != 0) {agExistsKigyoSelect_InitValue     = $("#idSelect_ExistsKigyo_InitValue").val();}
		if ($("#idSelect_ExistsKigyo_FlagNoSelect").size() != 0) {agExistsKigyoSelect_FlagNoSelect  = $("#idSelect_ExistsKigyo_FlagNoSelect").val();}
		if ($("#idSelect_Common_ExistsTable").size() != 0) {agExistsKigyoSelect_ExistsTable = $("#idSelect_Common_ExistsTable").val();}
    }

	// 所属フォームリセット時処理
	if (agExistsKigyoSelect_FormId != "") {
		$("#" + agExistsKigyoSelect_FormId).bind("reset", function() {
			cfLoadExistsKigyoSelect();
		})
	}

	//読込処理
	cfLoadExistsKigyoSelect();
    
})

// 企業セレクトの再読込み
function cfLoadExistsKigyoSelect() {
	
	// セレクトボックスではない場合は処理を抜ける
	if (cfIsSelectBox("idExistsKigyoSelector") == false) { return; }
	
	// ロード中の場合処理を抜ける
	if (agExistsKigyoSelect_LoadFlag == true) { return; }
	agExistsKigyoSelect_LoadFlag = true;
	
	// 企業セレクト無効化
	agExistsKigyoSelect_DisabledFlag = $("#idExistsKigyoSelector").attr("disabled");
	$("#idExistsKigyoSelector").attr("disabled", "disabled");
	
	// 初期値取得
	var xInitVal = "";
	if (agExistsKigyoSelect_InitFlag == true) { xInitVal = agExistsKigyoSelect_InitValue; }
	
	// Ajax処理実施
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idExistsKigyoSelector").load
		(  "../../common_t/selectbox/ExistsKigyo/ExistsKigyoSelect_ajax.asp"
		 , {  hidMode          : agExistsKigyoSelect_Mode
		    , hidLogonShiireCd : agExistsKigyoSelect_LogonShiireCd
		    , hidLogonEigyoCd  : agExistsKigyoSelect_LogonEigyoCd
		    , hidInitSelected  : xInitVal
		    , hidFlagNoSelect  : agExistsKigyoSelect_FlagNoSelect
		    , ExistsTable      : cfExistsKigyoSearch_EscapeSJIS(agExistsKigyoSelect_ExistsTable) + ""
           }
         , function(text, status) {cfLoadExistsKigyoSelect_CallBack(text, status);}
        );
}
// 企業セレクトの再読込み(コールバック)
function cfLoadExistsKigyoSelect_CallBack(text, status) {
	if (status == "success") {
		// 企業セレクト無効化解除(ロード前に有効だった場合のみ)
		if (agExistsKigyoSelect_DisabledFlag == false) {
			$("#idExistsKigyoSelector").removeAttr("disabled");
		}
		// 企業セレクト変更イベント
		$("#idExistsKigyoSelector").trigger("change");
		// 初期表示フラグを下ろす
		agExistsKigyoSelect_InitFlag = false;
	}
	agExistsKigyoSelect_LoadFlag = false;
}

//-->
</script>
<%
End Sub
%>
