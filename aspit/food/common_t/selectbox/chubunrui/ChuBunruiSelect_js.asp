<!-- Rev 11.9.7 ChuBunruiSelect_js.asp -->

<%
'************************************************************************
'*  モジュール名	: ChuBunruiSelect_js.asp
'*  機能概要		: 中分類セレクト共通Javascript処理
'*  備考			: 
'*  更新履歴		: Rev 11.9.7 新規作成 By 神田
'************************************************************************
%>

<%
Sub csIncludeChuBunruiSelectHeader()
'************************************************************************
'*  関数名		: Sub csIncludeChuBunruiSelectHeader()
'*  機能概要	: 中分類セレクトボックス用のHTMLヘッダ内イクルード文を作成
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 11.9.7 新規作成 By 神田
'************************************************************************
%>
<script type="text/javascript">
<!--

var agChuBunruiSelect_Mode         = "0";          // モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
var agChuBunruiSelect_LogonKigyoCd = "";           // ﾛｸﾞｵﾝ企業CD
var agChuBunruiSelect_LogonUserId  = "";           // ﾛｸﾞｵﾝﾕｰｻﾞID
var agChuBunruiSelect_KitenDay     = "0000/00/00"; // 基点日 ※閉店店舗も表示する場合は"0000/00/00"をセット
var agChuBunruiSelect_TenpoKbn     = "1";          // 表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
var agChuBunruiSelect_InitValue    = "0";          // 初期選択店舗ｲﾝﾃﾞｯｸｽ
var agChuBunruiSelect_FlagNoSelect = "1";          // 選択無し表示ﾌﾗｸﾞ(0:表示しない 1:表示する)
var agChuBunruiSelect_FormId       = "";           // 所属フォーム名

var agChuBunruiSelect_CoupledFlag  = false;        // 連動フラグ
var agChuBunruiSelect_InitFlag     = true;         // 初期表示フラグ
var agChuBunruiSelect_DisabledFlag = false;        // 不活性フラグ
var agChuBunruiSelect_LoadFlag     = false;        // ロード中フラグ

$(function(){
	
	// 指定値を取得
	if ($("#idChuBunruiSelector").size() != 0) {
		if ($("#idSelect_Common_Mode").size()         != 0) {agChuBunruiSelect_Mode         = $("#idSelect_Common_Mode").val();}
		if ($("#idSelect_Common_LogonKigyoCd").size() != 0) {agChuBunruiSelect_LogonKigyoCd = $("#idSelect_Common_LogonKigyoCd").val();}
		if ($("#idSelect_Common_LogonUserId").size()  != 0) {agChuBunruiSelect_LogonUserId  = $("#idSelect_Common_LogonUserId").val();}
		if ($("#idSelect_Common_KitenDay").size()     != 0) {agChuBunruiSelect_KitenDay     = $("#idSelect_Common_KitenDay").val();}
		if ($("#idSelect_Common_TenpoKubun").size()   != 0) {agChuBunruiSelect_TenpoKbn     = $("#idSelect_Common_TenpoKubun").val();}
		if ($("#idSelect_Common_FormId").size()       != 0) {agChuBunruiSelect_FormId       = $("#idSelect_Common_FormId").val();}
		if ($("#idSelect_ChuBunrui_InitValue").size()     != 0) {agChuBunruiSelect_InitValue    = $("#idSelect_ChuBunrui_InitValue").val();}
		if ($("#idSelect_ChuBunrui_FlagNoSelect").size()  != 0) {agChuBunruiSelect_FlagNoSelect = $("#idSelect_ChuBunrui_FlagNoSelect").val();}
    }
    
    // 親セレクトボックスとの連動を設定
    if (cfIsSingleSelectBox("idDaiBunruiSelector") == true) {
		// 大分類選択(シングルセレクト)が存在する場合 ⇒ 大分類選択に連動
		agChuBunruiSelect_CoupledFlag = true;
		$("#idDaiBunruiSelector").change(function(){
		    cfLoadChuBunruiSelect();
		})
	} else {
		// 親セレクトが存在しない場合 ⇒ 最初のみ再読込み
		cfLoadChuBunruiSelect();
	}
    
    // 所属フォームリセット時処理
    if (agChuBunruiSelect_FormId != "") {
		if (agChuBunruiSelect_CoupledFlag == true) {
			$("#" + agChuBunruiSelect_FormId).bind("reset", function() {
				agChuBunruiSelect_InitFlag = true
			})
		} else {
			$("#" + agChuBunruiSelect_FormId).bind("reset", function() {
				agChuBunruiSelect_InitFlag = true
				cfLoadChuBunruiSelect();
			})
		}
	}
    
})

// 中分類セレクトの再読込み
function cfLoadChuBunruiSelect() {
	
	// セレクトボックスではない場合は処理を抜ける
	if (cfIsSelectBox("idChuBunruiSelector") == false) { return; }
	
	// ロード中の場合処理を抜ける
	if (agChuBunruiSelect_LoadFlag == true) { return; }
	agChuBunruiSelect_LoadFlag = true;
	
	// 中分類セレクト無効化
	agChuBunruiSelect_DisabledFlag = $("#idChuBunruiSelector").attr("disabled");
	$("#idChuBunruiSelector").attr("disabled", "disabled");
	
	// 選択企業CD取得
	var xSelKigyoCd = "0";
	if (($("#idKigyoSelector").size() != 0) && (cfIsMultchSelectBox("idKigyoSelector") == false)) {
		xSelKigyoCd = $("#idKigyoSelector").val();
	}

	// 選択大分類CD取得
	var xSelDaiBunruiCd = "0";
	if (($("#idDaiBunruiSelector").size() != 0) && (cfIsMultchSelectBox("idDaiBunruiSelector") == false)) {
		xSelDaiBunruiCd = $("#idDaiBunruiSelector").val();
	}
	
	// 初期値取得
	var xInitVal = "";
	if (agChuBunruiSelect_InitFlag == true) { xInitVal = agChuBunruiSelect_InitValue; }
	
	// Ajax処理実施
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idChuBunruiSelector").load
		(  "../../common_t/selectbox/chubunrui/ChuBunruiSelect_ajax.asp"
		 , {  hidMode           : agChuBunruiSelect_Mode
		    , hidLogonKigyoCd   : agChuBunruiSelect_LogonKigyoCd
		    , hidLogonId        : agChuBunruiSelect_LogonUserId
		    , hidKintnDay       : agChuBunruiSelect_KitenDay
		    , hidTenpoKbn       : agChuBunruiSelect_TenpoKbn
		    , hidInitSelected   : xInitVal
		    , hidFlagNoSelect   : agChuBunruiSelect_FlagNoSelect
		    , hidSelKigyoCd     : xSelKigyoCd
		    , hidSelDaiBunruiCd : xSelDaiBunruiCd
           }
         , function(text, status) {cfLoadChuBunruiSelect_CallBack(text, status);}
        );
}
// 中分類セレクトの再読込み(コールバック)
function cfLoadChuBunruiSelect_CallBack(text, status) {
	if (status == "success") {
		// 中分類セレクト無効化解除
		if (agChuBunruiSelect_DisabledFlag == false) {
			$("#idChuBunruiSelector").removeAttr("disabled");
		}
		// 中分類セレクト変更イベント
		$("#idChuBunruiSelector").trigger("change");
		// 初期表示フラグを下ろす
		agChuBunruiSelect_InitFlag = false;
	}
	agChuBunruiSelect_LoadFlag = false;
}

//-->
</script>
<%
End Sub
%>
