<!-- CK_EigyosyoSelect_js.asp -->

<%
'************************************************************************
'*  モジュール名	: CK_EigyosyoSelect_js.asp
'*  機能概要		: 営業所セレクト共通Javascript処理
'*  備考			: 
'*  更新履歴		: Rev 11.11.16 新規作成 By 高木
'************************************************************************
%>

<%
Sub csIncludeCK_EigyosyoSelectHeader()
'************************************************************************
'*  関数名		: Sub csIncludeCK_EigyosyoSelectHeader()
'*  機能概要	: 営業所セレクトボックス用のHTMLヘッダ内イクルード文を作成
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 11.11.16 新規作成 By 高木
'************************************************************************
%>
<script type="text/javascript">
<!--

var agCK_EigyosyoSelect_Mode         = "0";          // モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
var agCK_EigyosyoSelect_LogonKigyoCd = "";           // ﾛｸﾞｵﾝ企業CD
var agCK_EigyosyoSelect_LogonTenpoCd = "";           // ﾛｸﾞｵﾝ店舗CD
var agCK_EigyosyoSelect_LogonUserId  = "";           // ﾛｸﾞｵﾝﾕｰｻﾞID
var agCK_EigyosyoSelect_KitenDay     = "0000/00/00"; // 基点日 ※閉店店舗も表示する場合は"0000/00/00"をセット
var agCK_EigyosyoSelect_KigyoKbn     = "";           // 企業区分
var agCK_EigyosyoSelect_TenpoKbn     = "1";          // 表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
var agCK_EigyosyoSelect_InitValue    = "0";          // 初期選択店舗ｲﾝﾃﾞｯｸｽ
var agCK_EigyosyoSelect_FlagNoSelect = "1";          // 選択無し表示ﾌﾗｸﾞ(0:表示しない 1:表示する)
var agCK_EigyosyoSelect_FormId       = "";           // 所属フォーム名

var agCK_EigyosyoSelect_CoupledFlag  = false;        // 連動フラグ
var agCK_EigyosyoSelect_InitFlag     = true;         // 初期表示フラグ
var agCK_EigyosyoSelect_DisabledFlag = false;        // 不活性フラグ
var agCK_EigyosyoSelect_LoadFlag     = false;        // ロード中フラグ

$(function(){
	
	// 指定値を取得
	if ($("#idCK_EigyosyoSelector").size() != 0) {
		if ($("#idSelect_Common_Mode").size()         != 0) {agCK_EigyosyoSelect_Mode         = $("#idSelect_Common_Mode").val();}
		if ($("#idSelect_Common_LogonKigyoCd").size() != 0) {agCK_EigyosyoSelect_LogonKigyoCd = $("#idSelect_Common_LogonKigyoCd").val();}
		if ($("#idSelect_Common_LogonTenpoCd").size() != 0) {agCK_EigyosyoSelect_LogonTenpoCd = $("#idSelect_Common_LogonTenpoCd").val();}
		if ($("#idSelect_Common_LogonUserId").size()  != 0) {agCK_EigyosyoSelect_LogonUserId  = $("#idSelect_Common_LogonUserId").val();}
		if ($("#idSelect_Common_KitenDay").size()     != 0) {agCK_EigyosyoSelect_KitenDay     = $("#idSelect_Common_KitenDay").val();}
		if ($("#idSelect_Common_KigyoKubun").size()   != 0) {agCK_EigyosyoSelect_KigyoKbn     = $("#idSelect_Common_KigyoKubun").val();}
		if ($("#idSelect_Common_TenpoKubun").size()   != 0) {agCK_EigyosyoSelect_TenpoKbn     = $("#idSelect_Common_TenpoKubun").val();}
		if ($("#idSelect_Common_FormId").size()       != 0) {agCK_EigyosyoSelect_FormId       = $("#idSelect_Common_FormId").val();}
		if ($("#idSelect_CK_Eigyosyo_InitValue").size()     != 0) {agCK_EigyosyoSelect_InitValue    = $("#idSelect_CK_Eigyosyo_InitValue").val();}
		if ($("#idSelect_CK_Eigyosyo_FlagNoSelect").size()  != 0) {agCK_EigyosyoSelect_FlagNoSelect = $("#idSelect_CK_Eigyosyo_FlagNoSelect").val();}
    }
    
    // 親セレクトボックスとの連動を設定
    if (cfIsSingleSelectBox("idCK_ShiiresakiSelector") == true) {
		// 仕入先選択(シングルセレクト)が存在する場合 ⇒ 仕入先選択に連動
		agCK_EigyosyoSelect_CoupledFlag = true;
		$("#idCK_ShiiresakiSelector").change(function(){
		    cfLoadCK_EigyosyoSelect();
		})
	} else {
		// 親セレクトが存在しない場合 ⇒ 最初のみ再読込み
		cfLoadCK_EigyosyoSelect();
	}
    
    // 所属フォームリセット時処理
    if (agCK_EigyosyoSelect_FormId != "") {
		if (agCK_EigyosyoSelect_CoupledFlag == true) {
			$("#" + agCK_EigyosyoSelect_FormId).bind("reset", function() {
				agCK_EigyosyoSelect_InitFlag = true
			})
		} else {
			$("#" + agCK_EigyosyoSelect_FormId).bind("reset", function() {
				agCK_EigyosyoSelect_InitFlag = true
				cfLoadCK_EigyosyoSelect();
			})
		}
	}
    
})

// 営業所セレクトの再読込み
function cfLoadCK_EigyosyoSelect() {
	
	// セレクトボックスではない場合は処理を抜ける
	if (cfIsSelectBox("idCK_EigyosyoSelector") == false) { return; }
	
	// ロード中の場合処理を抜ける
	if (agCK_EigyosyoSelect_LoadFlag == true) { return; }
	agCK_EigyosyoSelect_LoadFlag = true;
	
	// 営業所セレクト無効化
	agCK_EigyosyoSelect_DisabledFlag = $("#idCK_EigyosyoSelector").attr("disabled");
	$("#idCK_EigyosyoSelector").attr("disabled", "disabled");
	
	// 選択仕入先CD取得
	var xSelShiiresakiCd = "0";
	if (($("#idCK_ShiiresakiSelector").size() != 0) && (cfIsMultchSelectBox("idCK_ShiiresakiSelector") == false)) {
		xSelShiiresakiCd = $("#idCK_ShiiresakiSelector").val();
	}
	
	// 初期値取得
	var xInitVal = "";
	if (agCK_EigyosyoSelect_InitFlag == true) { xInitVal = agCK_EigyosyoSelect_InitValue; }

	// Ajax処理実施
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idCK_EigyosyoSelector").load
		(  "../../common_t/selectbox/ck_eigyosyo/CK_EigyosyoSelect_ajax.asp"
		 , {  hidMode         : agCK_EigyosyoSelect_Mode
		    , hidLogonKigyoCd : agCK_EigyosyoSelect_LogonKigyoCd
		    , hidLogonTenpoCd : agCK_EigyosyoSelect_LogonTenpoCd
		    , hidLogonId      : agCK_EigyosyoSelect_LogonUserId
		    , hidKintnDay     : agCK_EigyosyoSelect_KitenDay
		    , hidKigyoKbn     : agCK_EigyosyoSelect_KigyoKbn
		    , hidTenpoKbn     : agCK_EigyosyoSelect_TenpoKbn
		    , hidInitSelected : xInitVal
		    , hidFlagNoSelect : agCK_EigyosyoSelect_FlagNoSelect
		    , hidSelShiiresakiCd   : xSelShiiresakiCd
           }
         , function(text, status) {cfLoadCK_EigyosyoSelect_CallBack(text, status);}
        );
}
// 営業所セレクトの再読込み(コールバック)
function cfLoadCK_EigyosyoSelect_CallBack(text, status) {

	if (status == "success") {
		// 営業所セレクト無効化解除
		if (agCK_EigyosyoSelect_DisabledFlag == false) {
			$("#idCK_EigyosyoSelector").removeAttr("disabled");
		}
		// 営業所セレクト変更イベント
		$("#idCK_EigyosyoSelector").trigger("change");
		// 初期表示フラグを下ろす
		agCK_EigyosyoSelect_InitFlag = false;
	}
	agCK_EigyosyoSelect_LoadFlag = false;
}

//-->
</script>
<%
End Sub
%>
