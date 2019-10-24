<!-- CK_ShiiresakiSelect_js.asp -->

<%
'************************************************************************
'*  モジュール名	: CK_ShiiresakiSelect_js.asp
'*  機能概要		: 仕入先セレクト共通Javascript処理
'*  備考			: 
'*  更新履歴		: Rev 11.11.16 新規作成 By 高木
'************************************************************************
%>

<%
Sub csIncludeCK_ShiiresakiSelectHeader()
'************************************************************************
'*  関数名		: Sub csIncludeCK_ShiiresakiSelectHeader()
'*  機能概要	: 仕入先セレクトボックス用のHTMLヘッダ内イクルード文を作成
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 11.11.16 新規作成 By 高木
'************************************************************************
%>
<script type="text/javascript">
<!--

var agCK_ShiiresakiSelect_Mode         = "0";          // モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
var agCK_ShiiresakiSelect_LogonKigyoCd = "";           // ﾛｸﾞｵﾝ企業CD
var agCK_ShiiresakiSelect_LogonTenpoCd = "";           // ﾛｸﾞｵﾝ店舗CD
var agCK_ShiiresakiSelect_LogonUserId  = "";           // ﾛｸﾞｵﾝﾕｰｻﾞID
var agCK_ShiiresakiSelect_KitenDay     = "0000/00/00"; // 基点日 ※閉店店舗も表示する場合は"0000/00/00"をセット
var agCK_ShiiresakiSelect_KigyoKbn     = "";           // 企業区分
var agCK_ShiiresakiSelect_TenpoKbn     = "1";          // 表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
var agCK_ShiiresakiSelect_InitValue    = "0";          // 初期選択店舗ｲﾝﾃﾞｯｸｽ
var agCK_ShiiresakiSelect_FlagNoSelect = "1";          // 選択無し表示ﾌﾗｸﾞ(0:表示しない 1:表示する)
var agCK_ShiiresakiSelect_FormId       = "";           // 所属フォーム名

var agCK_ShiiresakiSelect_CoupledFlag  = false;        // 連動フラグ
var agCK_ShiiresakiSelect_InitFlag     = true;         // 初期表示フラグ
var agCK_ShiiresakiSelect_DisabledFlag = false;        // 不活性フラグ
var agCK_ShiiresakiSelect_LoadFlag     = false;        // ロード中フラグ

$(function(){
	
	// 指定値を取得
	if ($("#idCK_ShiiresakiSelector").size() != 0) {
		if ($("#idSelect_Common_Mode").size()         != 0) {agCK_ShiiresakiSelect_Mode         = $("#idSelect_Common_Mode").val();}
		if ($("#idSelect_Common_LogonKigyoCd").size() != 0) {agCK_ShiiresakiSelect_LogonKigyoCd = $("#idSelect_Common_LogonKigyoCd").val();}
		if ($("#idSelect_Common_LogonTenpoCd").size() != 0) {agCK_ShiiresakiSelect_LogonTenpoCd = $("#idSelect_Common_LogonTenpoCd").val();}
		if ($("#idSelect_Common_LogonUserId").size()  != 0) {agCK_ShiiresakiSelect_LogonUserId  = $("#idSelect_Common_LogonUserId").val();}
		if ($("#idSelect_Common_KitenDay").size()     != 0) {agCK_ShiiresakiSelect_KitenDay     = $("#idSelect_Common_KitenDay").val();}
		if ($("#idSelect_Common_KigyoKubun").size()   != 0) {agCK_ShiiresakiSelect_KigyoKbn     = $("#idSelect_Common_KigyoKubun").val();}
		if ($("#idSelect_Common_TenpoKubun").size()   != 0) {agCK_ShiiresakiSelect_TenpoKbn     = $("#idSelect_Common_TenpoKubun").val();}
		if ($("#idSelect_Common_FormId").size()       != 0) {agCK_ShiiresakiSelect_FormId       = $("#idSelect_Common_FormId").val();}
		if ($("#idSelect_CK_Shiiresaki_InitValue").size()     != 0) {agCK_ShiiresakiSelect_InitValue    = $("#idSelect_CK_Shiiresaki_InitValue").val();}
		if ($("#idSelect_CK_Shiiresaki_FlagNoSelect").size()  != 0) {agCK_ShiiresakiSelect_FlagNoSelect = $("#idSelect_CK_Shiiresaki_FlagNoSelect").val();}
    }
    
    // 親セレクトボックスとの連動を設定
    if (cfIsSingleSelectBox("idKigyoSelector") == true) {
		// 企業選択(シングルセレクト)が存在する場合 ⇒ 企業選択に連動
		agCK_ShiiresakiSelect_CoupledFlag = true;
		$("#idKigyoSelector").change(function(){
		    cfLoadCK_ShiiresakiSelect();
		})
	} else {
		// 親セレクトが存在しない場合 ⇒ 最初のみ再読込み
		cfLoadCK_ShiiresakiSelect();
	}
    
    // 所属フォームリセット時処理
    if (agCK_ShiiresakiSelect_FormId != "") {
		if (agCK_ShiiresakiSelect_CoupledFlag == true) {
			$("#" + agCK_ShiiresakiSelect_FormId).bind("reset", function() {
				agCK_ShiiresakiSelect_InitFlag = true
			})
		} else {
			$("#" + agCK_ShiiresakiSelect_FormId).bind("reset", function() {
				agCK_ShiiresakiSelect_InitFlag = true
				cfLoadCK_ShiiresakiSelect();
			})
		}
	}
    
})

// 仕入先セレクトの再読込み
function cfLoadCK_ShiiresakiSelect() {
	
	// セレクトボックスではない場合は処理を抜ける
	if (cfIsSelectBox("idCK_ShiiresakiSelector") == false) { return; }
	
	// ロード中の場合処理を抜ける
	if (agCK_ShiiresakiSelect_LoadFlag == true) { return; }
	agCK_ShiiresakiSelect_LoadFlag = true;
	
	// 仕入先セレクト無効化
	agCK_ShiiresakiSelect_DisabledFlag = $("#idCK_ShiiresakiSelector").attr("disabled");
	$("#idCK_ShiiresakiSelector").attr("disabled", "disabled");
	
	// 選択企業CD取得
	var xSelKigyoCd = "0";
	if (($("#idKigyoSelector").size() != 0) && (cfIsMultchSelectBox("idKigyoSelector") == false)) {
		xSelKigyoCd = $("#idKigyoSelector").val();
	}
	
	// 初期値取得
	var xInitVal = "";
	if (agCK_ShiiresakiSelect_InitFlag == true) { xInitVal = agCK_ShiiresakiSelect_InitValue; }
	
	// Ajax処理実施
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idCK_ShiiresakiSelector").load
		(  "../../common_t/selectbox/ck_shiiresaki/CK_ShiiresakiSelect_ajax.asp"
		 , {  hidMode         : agCK_ShiiresakiSelect_Mode
		    , hidLogonKigyoCd : agCK_ShiiresakiSelect_LogonKigyoCd
		    , hidLogonTenpoCd : agCK_ShiiresakiSelect_LogonTenpoCd
		    , hidLogonId      : agCK_ShiiresakiSelect_LogonUserId
		    , hidKintnDay     : agCK_ShiiresakiSelect_KitenDay
		    , hidKigyoKbn     : agCK_ShiiresakiSelect_KigyoKbn
		    , hidTenpoKbn     : agCK_ShiiresakiSelect_TenpoKbn
		    , hidInitSelected : xInitVal
		    , hidFlagNoSelect : agCK_ShiiresakiSelect_FlagNoSelect
		    , hidSelKigyoCd   : xSelKigyoCd
           }
         , function(text, status) {cfLoadCK_ShiiresakiSelect_CallBack(text, status);}
        );
}
// 仕入先セレクトの再読込み(コールバック)
function cfLoadCK_ShiiresakiSelect_CallBack(text, status) {
	if (status == "success") {
		// 仕入先セレクト無効化解除
		if (agCK_ShiiresakiSelect_DisabledFlag == false) {
			$("#idCK_ShiiresakiSelector").removeAttr("disabled");
		}
		// 仕入先セレクト変更イベント
		$("#idCK_ShiiresakiSelector").trigger("change");
		// 初期表示フラグを下ろす
		agCK_ShiiresakiSelect_InitFlag = false;
	}
	agCK_ShiiresakiSelect_LoadFlag = false;
}

//-->
</script>
<%
End Sub
%>
