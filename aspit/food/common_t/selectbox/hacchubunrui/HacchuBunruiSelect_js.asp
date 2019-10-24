<!-- Rev 13.8.1 HacchuBunruiSelect_js.asp -->

<%
'************************************************************************
'*  モジュール名　　: HacchuBunruiSelect_js.asp
'*  機能概要　　　　: 発注分類セレクト共通Javascript処理
'*  備考　　　　　　: 
'*  更新履歴　　　　: Rev 11.9.7 新規作成 By 神田
'*  更新履歴　　　　: Rev 13.2.19 店舗SELECT非表示時は無しとする
'*  　　　　　　　　:             業態SELECTと連動するように修正 By 神田
'*      　　　　　　: Rev 13.8.1  店舗ログイン時に企業全てが表示されてしまうバグ修正 By 土井
'************************************************************************
%>

<%
Sub csIncludeHacchuBunruiSelectHeader()
'************************************************************************
'*  関数名		: Sub csIncludeHacchuBunruiSelectHeader()
'*  機能概要	: 発注分類セレクトボックス用のHTMLヘッダ内イクルード文を作成
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 11.9.7 新規作成 By 神田
'*  　　　　　　: Rev 13.8.1  店舗ログイン時に企業全てが表示されてしまうバグ修正 By 土井
'************************************************************************
%>
<script type="text/javascript">
<!--

var agHacchuBunruiSelect_Mode         = "0";          // モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
var agHacchuBunruiSelect_LogonKigyoCd = "";           // ﾛｸﾞｵﾝ企業CD
var agHacchuBunruiSelect_LogonUserId  = "";           // ﾛｸﾞｵﾝﾕｰｻﾞID
var agHacchuBunruiSelect_KitenDay     = "0000/00/00"; // 基点日 ※閉店店舗も表示する場合は"0000/00/00"をセット
var agHacchuBunruiSelect_TenpoKbn     = "1";          // 表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
var agHacchuBunruiSelect_InitValue    = "0";          // 初期選択店舗ｲﾝﾃﾞｯｸｽ
var agHacchuBunruiSelect_FlagNoSelect = "1";          // 選択無し表示ﾌﾗｸﾞ(0:表示しない 1:表示する)
var agHacchuBunruiSelect_FormId       = "";           // 所属フォーム名

var agHacchuBunruiSelect_CoupledFlag  = false;        // 連動フラグ
var agHacchuBunruiSelect_InitFlag     = true;         // 初期表示フラグ
var agHacchuBunruiSelect_DisabledFlag = false;        // 不活性フラグ
var agHacchuBunruiSelect_LoadFlag     = false;        // ロード中フラグ

$(function(){
	
	// 指定値を取得
	if ($("#idHacchuBunruiSelector").size() != 0) {
		if ($("#idSelect_Common_Mode").size()         != 0) {agHacchuBunruiSelect_Mode         = $("#idSelect_Common_Mode").val();}
		if ($("#idSelect_Common_LogonKigyoCd").size() != 0) {agHacchuBunruiSelect_LogonKigyoCd = $("#idSelect_Common_LogonKigyoCd").val();}
		if ($("#idSelect_Common_LogonUserId").size()  != 0) {agHacchuBunruiSelect_LogonUserId  = $("#idSelect_Common_LogonUserId").val();}
		if ($("#idSelect_Common_KitenDay").size()     != 0) {agHacchuBunruiSelect_KitenDay     = $("#idSelect_Common_KitenDay").val();}
		if ($("#idSelect_Common_TenpoKubun").size()   != 0) {agHacchuBunruiSelect_TenpoKbn     = $("#idSelect_Common_TenpoKubun").val();}
		if ($("#idSelect_Common_FormId").size()       != 0) {agHacchuBunruiSelect_FormId       = $("#idSelect_Common_FormId").val();}
		if ($("#idSelect_HacchuBunrui_InitValue").size()     != 0) {agHacchuBunruiSelect_InitValue    = $("#idSelect_HacchuBunrui_InitValue").val();}
		if ($("#idSelect_HacchuBunrui_FlagNoSelect").size()  != 0) {agHacchuBunruiSelect_FlagNoSelect = $("#idSelect_HacchuBunrui_FlagNoSelect").val();}
    }
    
    // 親セレクトボックスとの連動を設定
    if (cfIsSingleSelectBox("idTenpoSelector") == true) {
		// 店舗選択(シングルセレクト)が存在する場合 ⇒ 店舗選択に連動
		agHacchuBunruiSelect_CoupledFlag = true;
		$("#idTenpoSelector").change(function(){
		    cfLoadHacchuBunruiSelect();
		})
	} else {
		// 親セレクトが存在しない場合 ⇒ 最初のみ再読込み
		cfLoadHacchuBunruiSelect();
	}

    // 親セレクトボックスとの連動を設定
    if (cfIsSingleSelectBox("idGyotaiSelector") == true) {
		// 業態選択(シングルセレクト)が存在する場合 ⇒ 業態選択に連動
		agHacchuBunruiSelect_CoupledFlag = true;
		$("#idGyotaiSelector").change(function(){
		    cfLoadHacchuBunruiSelect();
		})
//	} else {
//		// 親セレクトが存在しない場合 ⇒ 最初のみ再読込み
//		cfLoadHacchuBunruiSelect();
	}

    // 所属フォームリセット時処理
    if (agHacchuBunruiSelect_FormId != "") {
		if (agHacchuBunruiSelect_CoupledFlag == true) {
			$("#" + agHacchuBunruiSelect_FormId).bind("reset", function() {
				agHacchuBunruiSelect_InitFlag = true
			})
		} else {
			$("#" + agHacchuBunruiSelect_FormId).bind("reset", function() {
				agHacchuBunruiSelect_InitFlag = true
				cfLoadHacchuBunruiSelect();
			})
		}
	}
    
})

// 発注分類セレクトの再読込み
function cfLoadHacchuBunruiSelect() {
	
	// セレクトボックスではない場合は処理を抜ける
	if (cfIsSelectBox("idHacchuBunruiSelector") == false) { return; }
	
	// ロード中の場合処理を抜ける
	if (agHacchuBunruiSelect_LoadFlag == true) { return; }
	agHacchuBunruiSelect_LoadFlag = true;
	
	// 発注分類セレクト無効化
	agHacchuBunruiSelect_DisabledFlag = $("#idHacchuBunruiSelector").attr("disabled");
	$("#idHacchuBunruiSelector").attr("disabled", "disabled");
	
	// 選択企業CD取得
	var xSelKigyoCd = "0";
	if (($("#idKigyoSelector").size() != 0) && (cfIsMultchSelectBox("idKigyoSelector") == false)) {
		xSelKigyoCd = $("#idKigyoSelector").val();
	}

	// 選択店舗CD取得
	var xSelTenpoCd = "0";
//	if (($("#idTenpoSelector").size() != 0) && (cfIsMultchSelectBox("idTenpoSelector") == false)) {
	if (($("#idTenpoSelector").size() != 0) && (cfIsMultchSelectBox("idTenpoSelector") == false) && ($("#idTenpoSelector").is(":visible") == true)) {
		xSelTenpoCd = $("#idTenpoSelector").val();
	}
	// Rev 13.8.1 add
	<% If Cstr(Session("wk_ComType")) = CON_TENPO Then %>
		xSelTenpoCd = $("#idTenpoSelector").val();
    <% End If %>	

	// 選択業態CD取得
	var xSelGyotaiCd = "0";
	if (($("#idGyotaiSelector").size() != 0) && (cfIsMultchSelectBox("idGyotaiSelector") == false) && ($("#idGyotaiSelector").is(":visible") == true)) {
		xSelGyotaiCd = $("#idGyotaiSelector").val();
	}

	// 初期値取得
	var xInitVal = "";
	if (agHacchuBunruiSelect_InitFlag == true) { xInitVal = agHacchuBunruiSelect_InitValue; }
	
	// Ajax処理実施
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idHacchuBunruiSelector").load
		(  "../../common_t/selectbox/hacchubunrui/HacchuBunruiSelect_ajax.asp"
		 , {  hidMode         : agHacchuBunruiSelect_Mode
		    , hidLogonKigyoCd : agHacchuBunruiSelect_LogonKigyoCd
		    , hidLogonId      : agHacchuBunruiSelect_LogonUserId
		    , hidKintnDay     : agHacchuBunruiSelect_KitenDay
		    , hidTenpoKbn     : agHacchuBunruiSelect_TenpoKbn
		    , hidInitSelected : xInitVal
		    , hidFlagNoSelect : agHacchuBunruiSelect_FlagNoSelect
		    , hidSelKigyoCd   : xSelKigyoCd
		    , hidSelTenpoCd   : xSelTenpoCd
		    , hidSelGyotaiCd  : xSelGyotaiCd
           }
         , function(text, status) {cfLoadHacchuBunruiSelect_CallBack(text, status);}
        );
}
// 発注分類セレクトの再読込み(コールバック)
function cfLoadHacchuBunruiSelect_CallBack(text, status) {
	if (status == "success") {
		// 発注分類セレクト無効化解除
		if (agHacchuBunruiSelect_DisabledFlag == false) {
			$("#idHacchuBunruiSelector").removeAttr("disabled");
		}
		// 発注分類セレクト変更イベント
		$("#idHacchuBunruiSelector").trigger("change");
		// 初期表示フラグを下ろす
		agHacchuBunruiSelect_InitFlag = false;
	}
	agHacchuBunruiSelect_LoadFlag = false;
}

//-->
</script>
<%
End Sub
%>
