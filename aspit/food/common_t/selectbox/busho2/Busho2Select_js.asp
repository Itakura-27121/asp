<!-- Rev 11.6.20 Busho2Select_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: Busho2Select_js.asp
'*	機能概要		: 部署セレクト(企業識別なし版)共通Javascript処理
'*	備考			: 
'*	更新履歴		: Rev 12.3.12 企業識別なし版新規作成 by 吉村
'************************************************************************


Sub csIncludeBusho2SelectHeader()
'************************************************************************
'*	関数名			: Sub csIncludeBusho2SelectHeader
'*	機能概要		: 部署セレクトボックス(企業識別なし版)用のHTMLヘッダ内インクルード文を作成
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 12.3.12 新規作成 by 吉村
'************************************************************************
%>
<script type="text/javascript">
<!--

var agBusho2Select_Mode         = "0";          // モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
var agBusho2Select_LogonKigyoCd = "";           // ﾛｸﾞｵﾝ企業CD
var agBusho2Select_LogonUserId  = "";           // ﾛｸﾞｵﾝﾕｰｻﾞID
var agBusho2Select_KitenDay     = "0000/00/00"; // 基点日 ※閉店店舗も表示する場合は"0000/00/00"をセット
var agBusho2Select_TenpoKbn     = "1";          // 表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
var agBusho2Select_InitValue    = "0";          // 初期選択店舗ｲﾝﾃﾞｯｸｽ
var agBusho2Select_FlagNoSelect = "1";          // 選択無し表示ﾌﾗｸﾞ(0:表示しない 1:表示する)
var agBusho2Select_FormId       = "";           // 所属フォーム名

var agBusho2Select_CoupledFlag  = false;        // 連動フラグ
var agBusho2Select_InitFlag     = true;         // 初期表示フラグ
var agBusho2Select_DisabledFlag = false;        // 不活性フラグ
var agBusho2Select_LoadFlag     = false;        // ロード中フラグ

$(function(){
	
	// 指定値を取得
	if ($("#idBusho2Selector").size() != 0) {
		if ($("#idSelect_Common_Mode").size()         != 0) {agBusho2Select_Mode         = $("#idSelect_Common_Mode").val();}
		if ($("#idSelect_Common_LogonKigyoCd").size() != 0) {agBusho2Select_LogonKigyoCd = $("#idSelect_Common_LogonKigyoCd").val();}
		if ($("#idSelect_Common_LogonUserId").size()  != 0) {agBusho2Select_LogonUserId  = $("#idSelect_Common_LogonUserId").val();}
		if ($("#idSelect_Common_KitenDay").size()     != 0) {agBusho2Select_KitenDay     = $("#idSelect_Common_KitenDay").val();}
		if ($("#idSelect_Common_TenpoKubun").size()   != 0) {agBusho2Select_TenpoKbn     = $("#idSelect_Common_TenpoKubun").val();}
		if ($("#idSelect_Common_FormId").size()       != 0) {agBusho2Select_FormId       = $("#idSelect_Common_FormId").val();}
		if ($("#idSelect_Busho2_InitValue").size()    != 0) {agBusho2Select_InitValue    = $("#idSelect_Busho2_InitValue").val();}
		if ($("#idSelect_Busho2_FlagNoSelect").size() != 0) {agBusho2Select_FlagNoSelect = $("#idSelect_Busho2_FlagNoSelect").val();}
    }
    
    // 親セレクトボックスとの連動を設定
    if (cfIsSingleSelectBox("idKigyoSelector") == true) {
		// 企業選択(シングルセレクト)が存在する場合 ⇒ 企業選択に連動
		agBusho2Select_CoupledFlag = true;
		$("#idKigyoSelector").change(function(){
		    cfLoadBusho2Select();
		})
	} else {
		// 親セレクトが存在しない場合 ⇒ 最初のみ再読込み
		cfLoadBusho2Select();
	}
    
    // 所属フォームリセット時処理
    if (agBusho2Select_FormId != "") {
		if (agBusho2Select_CoupledFlag == true) {
			$("#" + agBusho2Select_FormId).bind("reset", function() {
				agBusho2Select_InitFlag = true
			})
		} else {
			$("#" + agBusho2Select_FormId).bind("reset", function() {
				agBusho2Select_InitFlag = true
				cfLoadBusho2Select();
			})
		}
	}
    
})

// 部署セレクトの再読込み
function cfLoadBusho2Select() {
	
	// セレクトボックスではない場合は処理を抜ける
	if (cfIsSelectBox("idBusho2Selector") == false) { return; }
	
	// ロード中の場合処理を抜ける
	if (agBusho2Select_LoadFlag == true) { return; }
	agBusho2Select_LoadFlag = true;
	
	// 部署セレクト無効化
	agBusho2Select_DisabledFlag = $("#idBusho2Selector").attr("disabled");
	$("#idBusho2Selector").attr("disabled", "disabled");
	
	// 選択企業CD取得
	var xSelKigyoCd = "0";
	if (($("#idKigyoSelector").size() != 0) && (cfIsMultchSelectBox("idKigyoSelector") == false)) {
		xSelKigyoCd = $("#idKigyoSelector").val();
	}
	
	// 初期値取得
	var xInitVal = "";
	if (agBusho2Select_InitFlag == true) { xInitVal = agBusho2Select_InitValue; }
	
	// Ajax処理実施
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idBusho2Selector").load
		(  "../../common_t/selectbox/busho2/Busho2Select_ajax.asp"
		 , {  hidMode         : agBusho2Select_Mode
		    , hidLogonKigyoCd : agBusho2Select_LogonKigyoCd
		    , hidLogonId      : agBusho2Select_LogonUserId
		    , hidKintnDay     : agBusho2Select_KitenDay
		    , hidTenpoKbn     : agBusho2Select_TenpoKbn
		    , hidInitSelected : xInitVal
		    , hidFlagNoSelect : agBusho2Select_FlagNoSelect
		    , hidSelKigyoCd   : xSelKigyoCd
           }
         , function(text, status) {cfLoadBusho2Select_CallBack(text, status);}
        );
}
// 部署セレクトの再読込み(コールバック)
function cfLoadBusho2Select_CallBack(text, status) {
	<%'Ajax用ｾｯｼｮﾝﾁｪｯｸ関数%>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	if (status == "success") {
		// 部署セレクト無効化解除
		if (agBusho2Select_DisabledFlag == false) {
			$("#idBusho2Selector").removeAttr("disabled");
		}
		// 部署セレクト変更イベント
		$("#idBusho2Selector").trigger("change");
		// 初期表示フラグを下ろす
		agBusho2Select_InitFlag = false;
	}
	agBusho2Select_LoadFlag = false;
}

//-->
</script>
<%
End Sub
%>
