<!-- Rev 11.6.20 BushoSelect_js.asp -->

<%
'************************************************************************
'*  モジュール名	: BushoSelect_js.asp
'*  機能概要		: 部署セレクト共通Javascript処理
'*  備考			: 
'*  更新履歴		: Rev 11.6.20 新規作成 By 鈴木
'************************************************************************
%>

<%
Sub csIncludeBushoSelectHeader()
'************************************************************************
'*  関数名		: Sub csIncludeBushoSelectHeader()
'*  機能概要	: 部署セレクトボックス用のHTMLヘッダ内イクルード文を作成
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 11.6.20 新規作成 By 鈴木
'************************************************************************
%>
<script type="text/javascript">
<!--

var agBushoSelect_Mode         = "0";          // モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
var agBushoSelect_LogonKigyoCd = "";           // ﾛｸﾞｵﾝ企業CD
var agBushoSelect_LogonUserId  = "";           // ﾛｸﾞｵﾝﾕｰｻﾞID
var agBushoSelect_KitenDay     = "0000/00/00"; // 基点日 ※閉店店舗も表示する場合は"0000/00/00"をセット
var agBushoSelect_TenpoKbn     = "1";          // 表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
var agBushoSelect_InitValue    = "0";          // 初期選択店舗ｲﾝﾃﾞｯｸｽ
var agBushoSelect_FlagNoSelect = "1";          // 選択無し表示ﾌﾗｸﾞ(0:表示しない 1:表示する)
var agBushoSelect_FormId       = "";           // 所属フォーム名

var agBushoSelect_CoupledFlag  = false;        // 連動フラグ
var agBushoSelect_InitFlag     = true;         // 初期表示フラグ
var agBushoSelect_DisabledFlag = false;        // 不活性フラグ
var agBushoSelect_LoadFlag     = false;        // ロード中フラグ

$(function(){
	
	// 指定値を取得
	if ($("#idBushoSelector").size() != 0) {
		if ($("#idSelect_Common_Mode").size()         != 0) {agBushoSelect_Mode         = $("#idSelect_Common_Mode").val();}
		if ($("#idSelect_Common_LogonKigyoCd").size() != 0) {agBushoSelect_LogonKigyoCd = $("#idSelect_Common_LogonKigyoCd").val();}
		if ($("#idSelect_Common_LogonUserId").size()  != 0) {agBushoSelect_LogonUserId  = $("#idSelect_Common_LogonUserId").val();}
		if ($("#idSelect_Common_KitenDay").size()     != 0) {agBushoSelect_KitenDay     = $("#idSelect_Common_KitenDay").val();}
		if ($("#idSelect_Common_TenpoKubun").size()   != 0) {agBushoSelect_TenpoKbn     = $("#idSelect_Common_TenpoKubun").val();}
		if ($("#idSelect_Common_FormId").size()       != 0) {agBushoSelect_FormId       = $("#idSelect_Common_FormId").val();}
		if ($("#idSelect_Busho_InitValue").size()     != 0) {agBushoSelect_InitValue    = $("#idSelect_Busho_InitValue").val();}
		if ($("#idSelect_Busho_FlagNoSelect").size()  != 0) {agBushoSelect_FlagNoSelect = $("#idSelect_Busho_FlagNoSelect").val();}
    }
    
    // 親セレクトボックスとの連動を設定
    if (cfIsSingleSelectBox("idKigyoSelector") == true) {
		// 企業選択(シングルセレクト)が存在する場合 ⇒ 企業選択に連動
		agBushoSelect_CoupledFlag = true;
		$("#idKigyoSelector").change(function(){
		    cfLoadBushoSelect();
		})
	} else {
		// 親セレクトが存在しない場合 ⇒ 最初のみ再読込み
		cfLoadBushoSelect();
	}
    
    // 所属フォームリセット時処理
    if (agBushoSelect_FormId != "") {
		if (agBushoSelect_CoupledFlag == true) {
			$("#" + agBushoSelect_FormId).bind("reset", function() {
				agBushoSelect_InitFlag = true
			})
		} else {
			$("#" + agBushoSelect_FormId).bind("reset", function() {
				agBushoSelect_InitFlag = true
				cfLoadBushoSelect();
			})
		}
	}
    
})

// 部署セレクトの再読込み
function cfLoadBushoSelect() {
	
	// セレクトボックスではない場合は処理を抜ける
	if (cfIsSelectBox("idBushoSelector") == false) { return; }
	
	// ロード中の場合処理を抜ける
	if (agBushoSelect_LoadFlag == true) { return; }
	agBushoSelect_LoadFlag = true;
	
	// 部署セレクト無効化
	agBushoSelect_DisabledFlag = $("#idBushoSelector").attr("disabled");
	$("#idBushoSelector").attr("disabled", "disabled");
	
	// 選択企業CD取得
	var xSelKigyoCd = "0";
	if (($("#idKigyoSelector").size() != 0) && (cfIsMultchSelectBox("idKigyoSelector") == false)) {
		xSelKigyoCd = $("#idKigyoSelector").val();
	}
	
	// 初期値取得
	var xInitVal = "";
	if (agBushoSelect_InitFlag == true) { xInitVal = agBushoSelect_InitValue; }
	
	// Ajax処理実施
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idBushoSelector").load
		(  "../../common_t/selectbox/busho/BushoSelect_ajax.asp"
		 , {  hidMode         : agBushoSelect_Mode
		    , hidLogonKigyoCd : agBushoSelect_LogonKigyoCd
		    , hidLogonId      : agBushoSelect_LogonUserId
		    , hidKintnDay     : agBushoSelect_KitenDay
		    , hidTenpoKbn     : agBushoSelect_TenpoKbn
		    , hidInitSelected : xInitVal
		    , hidFlagNoSelect : agBushoSelect_FlagNoSelect
		    , hidSelKigyoCd   : xSelKigyoCd
           }
         , function(text, status) {cfLoadBushoSelect_CallBack(text, status);}
        );
}
// 部署セレクトの再読込み(コールバック)
function cfLoadBushoSelect_CallBack(text, status) {
	if (status == "success") {
		// 部署セレクト無効化解除
		if (agBushoSelect_DisabledFlag == false) {
			$("#idBushoSelector").removeAttr("disabled");
		}
		// 部署セレクト変更イベント
		$("#idBushoSelector").trigger("change");
		// 初期表示フラグを下ろす
		agBushoSelect_InitFlag = false;
	}
	agBushoSelect_LoadFlag = false;
}

//-->
</script>
<%
End Sub
%>
