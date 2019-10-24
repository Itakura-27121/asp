<!-- Rev 12.11.7 TenpoCopySakiSecondSelect_js.asp -->

<%
'************************************************************************
'*  モジュール名	: TenpoCopySakiSecondSelect_js.asp
'*  機能概要		: 店舗セレクト共通Javascript処理(複写登録コピー先用)
'*  備考			: 
'*  更新履歴		: Rev 12.11.7 新規作成 By 井上
'************************************************************************
%>

<%
Sub csIncludeTenpoSelectCopySakiHeader()
'************************************************************************
'*  関数名		: Sub csIncludeTenpoSelectCopySakiHeader()
'*  機能概要	: 店舗セレクトボックス用のHTMLヘッダ内イクルード文を作成
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 12.11.7 新規作成 By 井上
'************************************************************************
%>
<script type="text/javascript">
<!--

var agTenpoSelect_Mode         = "0";          // モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
var agTenpoSelect_LogonKigyoCd = "";           // ﾛｸﾞｵﾝ企業CD
var agTenpoSelect_LogonUserId  = "";           // ﾛｸﾞｵﾝﾕｰｻﾞID
var agTenpoSelect_KitenDay     = "0000/00/00"; // 基点日 ※閉店店舗も表示する場合は"0000/00/00"をセット
var agTenpoSelect_TenpoKbn     = "1";          // 表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
var agTenpoSelect_InitValue    = "0";          // 初期選択値(店舗インデックス)
var agTenpoSelect_FlagNoSelect = "1";          // 選択無し表示ﾌﾗｸﾞ(0:表示しない 1:表示する)
var agTenpoSelect_FormId       = "";           // 所属フォーム名

var agFCOwnerSelect_TenpoTankaFlg= "";		   // 店舗単価適用ﾌﾗｸﾞ（0:適用しない、1:適用する、9:全て）

var agTenpoSelect_CoupledFlag  = false;        // 連動フラグ
var agTenpoSelect_InitFlag     = true;         // 初期表示フラグ
var agTenpoSelect_DisabledFlag = false;        // 不活性フラグ
var agTenpoSelect_LoadFlag     = false;        // ロード中フラグ

var agTenpoSelect_CopyMotoSettingMode = "0"
var agTenpoSelect_CopyMotoSelTenpo = "0"

$(function(){
	
	// 指定値を取得
	if ($("#idCopySakiTenpoSelector").size() != 0) {
		if ($("#idSelectCopySaki_Common_Mode").size()         != 0) {agTenpoSelect_Mode         = $("#idSelectCopySaki_Common_Mode").val();}
		if ($("#idSelectCopySaki_Common_LogonKigyoCd").size() != 0) {agTenpoSelect_LogonKigyoCd = $("#idSelectCopySaki_Common_LogonKigyoCd").val();}
		if ($("#idSelectCopySaki_Common_LogonUserId").size()  != 0) {agTenpoSelect_LogonUserId  = $("#idSelectCopySaki_Common_LogonUserId").val();}
		if ($("#idSelectCopySaki_Common_KitenDay").size()     != 0) {agTenpoSelect_KitenDay     = $("#idSelectCopySaki_Common_KitenDay").val();}
		if ($("#idSelectCopySaki_Common_TenpoKubun").size()   != 0) {agTenpoSelect_TenpoKbn     = $("#idSelectCopySaki_Common_TenpoKubun").val();}
		if ($("#idSelectCopySaki_Common_FormId").size()       != 0) {agTenpoSelect_FormId       = $("#idSelectCopySaki_Common_FormId").val();}
		if ($("#idSelectCopySaki_Tenpo_InitValue").size()     != 0) {agTenpoSelect_InitValue    = $("#idSelectCopySaki_Tenpo_InitValue").val();}
		if ($("#idSelectCopySaki_Tenpo_FlagNoSelect").size()  != 0) {agTenpoSelect_FlagNoSelect = $("#idSelectCopySaki_Tenpo_FlagNoSelect").val();}

		if ($("#idSelectCopySaki_Common_TenpoTankaFlg").size()	!= 0) {agFCOwnerSelect_TenpoTankaFlg= $("#idSelectCopySaki_Common_TenpoTankaFlg").val();}
		
		if ($("input[name=rdoCopyMotoSettingMode]:checked").size()	!= 0) {agTenpoSelect_CopyMotoSettingMode= $("input[name=rdoCopyMotoSettingMode]:checked").val();}
		if ($("#idCopyMotoTenpoSelector").size()	!= 0)                 {agTenpoSelect_CopyMotoSelTenpo= $("#idCopyMotoTenpoSelector").val();}

    }
        	
	// 設定単位との連動を設定
	$("input[name=rdoCopyMotoSettingMode]").change(function(){
		cfLoadTenpoCopySakiSelect();
	})

	// 店舗との連動を設定
	$("#idCopyMotoTenpoSelector").change(function(){
		cfLoadTenpoCopySakiSelect();
	})
	
})

// 店舗セレクトの再読込み
function cfLoadTenpoCopySakiSelect() {

	// セレクトボックスではない場合は処理を抜ける
	if (cfIsSelectBox("idCopySakiTenpoSelector") == false) { return; }
	
	// ロード中の場合処理を抜ける
	if (agTenpoSelect_LoadFlag == true) { return; }
	agTenpoSelect_LoadFlag = true;
	
	// 店舗セレクト無効化
	agTenpoSelect_DisabledFlag = $("#idCopySakiTenpoSelector").attr("disabled");
	$("#idCopySakiTenpoSelector").attr("disabled", "disabled");
	
	// 初期値取得
	var xInitVal = "";
	if (agTenpoSelect_InitFlag == true) { xInitVal = agTenpoSelect_InitValue; }

	// 選択設定単位取得
	var agTenpoSelect_CopyMotoSettingMode = $("input[name=rdoCopyMotoSettingMode]:checked").val();
	
	// 選択店舗CD取得
	if ($("#idCopyMotoTenpoSelector").size() != 0) {
		if ($("#idCopyMotoTenpoSelector").val() != null) {
			agTenpoSelect_CopyMotoSelTenpo = $("#idCopyMotoTenpoSelector").val();
		}
	}

	// Ajax処理実施
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idCopySakiTenpoSelector").load
		(  "tenpo_copysaki/TenpoCopySakiSecondSelect_ajax.asp"
		 , {  hidMode         : agTenpoSelect_Mode
		    , hidLogonKigyoCd : agTenpoSelect_LogonKigyoCd
		    , hidLogonId      : agTenpoSelect_LogonUserId
		    , hidKintnDay     : agTenpoSelect_KitenDay
		    , hidTenpoKbn     : agTenpoSelect_TenpoKbn
		    , hidInitSelected : xInitVal
		    , hidFlagNoSelect : agTenpoSelect_FlagNoSelect
		    
			, hidTenpoTankaFlg : agFCOwnerSelect_TenpoTankaFlg	
			, hidCopyMotoSettingMode : agTenpoSelect_CopyMotoSettingMode
			, hidCopyMotoSelTenpo    : agTenpoSelect_CopyMotoSelTenpo    
           }
         , function(text, status) {cfLoadTenpoCopySakiSelect_CallBack(text, status);}
        );
}
// 店舗セレクトの再読込み(コールバック)
function cfLoadTenpoCopySakiSelect_CallBack(text, status) {
	if (status == "success") {
		// 店舗セレクト無効化解除
		if (agTenpoSelect_DisabledFlag == false) {
			$("#idCopySakiTenpoSelector").removeAttr("disabled");
		}
		// 店舗セレクト変更イベント
		$("#idCopySakiTenpoSelector").trigger("change");
		// 初期表示フラグを下ろす
		agTenpoSelect_InitFlag = false;
	}
	agTenpoSelect_LoadFlag = false;
}

//-->
</script>
<%
End Sub
%>
