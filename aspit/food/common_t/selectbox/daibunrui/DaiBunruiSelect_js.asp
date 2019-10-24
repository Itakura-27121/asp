<!-- Rev 11.9.7 DaiBunruiSelect_js.asp -->

<%
'************************************************************************
'*  モジュール名	: DaiBunruiSelect_js.asp
'*  機能概要		: 大分類セレクト共通Javascript処理
'*  備考			: 
'*  更新履歴		: Rev 11.9.7 新規作成 By 神田
'************************************************************************
%>

<%
Sub csIncludeDaiBunruiSelectHeader()
'************************************************************************
'*  関数名		: Sub csIncludeDaiBunruiSelectHeader()
'*  機能概要	: 大分類セレクトボックス用のHTMLヘッダ内イクルード文を作成
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 11.9.7 新規作成 By 神田
'************************************************************************
%>
<script type="text/javascript">
<!--

var agDaiBunruiSelect_Mode         = "0";          // モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
var agDaiBunruiSelect_LogonKigyoCd = "";           // ﾛｸﾞｵﾝ企業CD
var agDaiBunruiSelect_LogonUserId  = "";           // ﾛｸﾞｵﾝﾕｰｻﾞID
var agDaiBunruiSelect_KitenDay     = "0000/00/00"; // 基点日 ※閉店店舗も表示する場合は"0000/00/00"をセット
var agDaiBunruiSelect_TenpoKbn     = "1";          // 表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
var agDaiBunruiSelect_InitValue    = "0";          // 初期選択店舗ｲﾝﾃﾞｯｸｽ
var agDaiBunruiSelect_FlagNoSelect = "1";          // 選択無し表示ﾌﾗｸﾞ(0:表示しない 1:表示する)
var agDaiBunruiSelect_FormId       = "";           // 所属フォーム名

var agDaiBunruiSelect_CoupledFlag  = false;        // 連動フラグ
var agDaiBunruiSelect_InitFlag     = true;         // 初期表示フラグ
var agDaiBunruiSelect_DisabledFlag = false;        // 不活性フラグ
var agDaiBunruiSelect_LoadFlag     = false;        // ロード中フラグ

$(function(){
	
	// 指定値を取得
	if ($("#idDaiBunruiSelector").size() != 0) {
		if ($("#idSelect_Common_Mode").size()         != 0) {agDaiBunruiSelect_Mode         = $("#idSelect_Common_Mode").val();}
		if ($("#idSelect_Common_LogonKigyoCd").size() != 0) {agDaiBunruiSelect_LogonKigyoCd = $("#idSelect_Common_LogonKigyoCd").val();}
		if ($("#idSelect_Common_LogonUserId").size()  != 0) {agDaiBunruiSelect_LogonUserId  = $("#idSelect_Common_LogonUserId").val();}
		if ($("#idSelect_Common_KitenDay").size()     != 0) {agDaiBunruiSelect_KitenDay     = $("#idSelect_Common_KitenDay").val();}
		if ($("#idSelect_Common_TenpoKubun").size()   != 0) {agDaiBunruiSelect_TenpoKbn     = $("#idSelect_Common_TenpoKubun").val();}
		if ($("#idSelect_Common_FormId").size()       != 0) {agDaiBunruiSelect_FormId       = $("#idSelect_Common_FormId").val();}
		if ($("#idSelect_DaiBunrui_InitValue").size()     != 0) {agDaiBunruiSelect_InitValue    = $("#idSelect_DaiBunrui_InitValue").val();}
		if ($("#idSelect_DaiBunrui_FlagNoSelect").size()  != 0) {agDaiBunruiSelect_FlagNoSelect = $("#idSelect_DaiBunrui_FlagNoSelect").val();}
    }
    
    // 親セレクトボックスとの連動を設定
    if (cfIsSingleSelectBox("idKigyoSelector") == true) {
		// 企業選択(シングルセレクト)が存在する場合 ⇒ 企業選択に連動
		agDaiBunruiSelect_CoupledFlag = true;
		$("#idKigyoSelector").change(function(){
		    cfLoadDaiBunruiSelect();
		})
	} else {
		// 親セレクトが存在しない場合 ⇒ 最初のみ再読込み
		cfLoadDaiBunruiSelect();
	}
    
    // 所属フォームリセット時処理
    if (agDaiBunruiSelect_FormId != "") {
		if (agDaiBunruiSelect_CoupledFlag == true) {
			$("#" + agDaiBunruiSelect_FormId).bind("reset", function() {
				agDaiBunruiSelect_InitFlag = true
			})
		} else {
			$("#" + agDaiBunruiSelect_FormId).bind("reset", function() {
				agDaiBunruiSelect_InitFlag = true
				cfLoadDaiBunruiSelect();
			})
		}
	}
    
})

// 大分類セレクトの再読込み
function cfLoadDaiBunruiSelect() {
	
	// セレクトボックスではない場合は処理を抜ける
	if (cfIsSelectBox("idDaiBunruiSelector") == false) { return; }
	
	// ロード中の場合処理を抜ける
	if (agDaiBunruiSelect_LoadFlag == true) { return; }
	agDaiBunruiSelect_LoadFlag = true;
	
	// 大分類セレクト無効化
	agDaiBunruiSelect_DisabledFlag = $("#idDaiBunruiSelector").attr("disabled");
	$("#idDaiBunruiSelector").attr("disabled", "disabled");
	
	// 選択企業CD取得
	var xSelKigyoCd = "0";
	if (($("#idKigyoSelector").size() != 0) && (cfIsMultchSelectBox("idKigyoSelector") == false)) {
		xSelKigyoCd = $("#idKigyoSelector").val();
	}
	
	// 初期値取得
	var xInitVal = "";
	if (agDaiBunruiSelect_InitFlag == true) { xInitVal = agDaiBunruiSelect_InitValue; }
	
	// Ajax処理実施
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idDaiBunruiSelector").load
		(  "../../common_t/selectbox/daibunrui/DaiBunruiSelect_ajax.asp"
		 , {  hidMode         : agDaiBunruiSelect_Mode
		    , hidLogonKigyoCd : agDaiBunruiSelect_LogonKigyoCd
		    , hidLogonId      : agDaiBunruiSelect_LogonUserId
		    , hidKintnDay     : agDaiBunruiSelect_KitenDay
		    , hidTenpoKbn     : agDaiBunruiSelect_TenpoKbn
		    , hidInitSelected : xInitVal
		    , hidFlagNoSelect : agDaiBunruiSelect_FlagNoSelect
		    , hidSelKigyoCd   : xSelKigyoCd
           }
         , function(text, status) {cfLoadDaiBunruiSelect_CallBack(text, status);}
        );
}
// 大分類セレクトの再読込み(コールバック)
function cfLoadDaiBunruiSelect_CallBack(text, status) {
	if (status == "success") {
		// 大分類セレクト無効化解除
		if (agDaiBunruiSelect_DisabledFlag == false) {
			$("#idDaiBunruiSelector").removeAttr("disabled");
		}
		// 大分類セレクト変更イベント
		$("#idDaiBunruiSelector").trigger("change");
		// 初期表示フラグを下ろす
		agDaiBunruiSelect_InitFlag = false;
	}
	agDaiBunruiSelect_LoadFlag = false;
}

//-->
</script>
<%
End Sub
%>
