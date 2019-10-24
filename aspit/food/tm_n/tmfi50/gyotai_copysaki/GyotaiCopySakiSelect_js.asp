<!-- Rev 12.11.7 GyotaiCopySakiSelect_js.asp -->

<%
'************************************************************************
'*  モジュール名	: GyotaiCopySakiSelect_js.asp
'*  機能概要		: 業態セレクト共通Javascript処理(複写登録コピー先用)
'*  備考			: 
'*  更新履歴		: Rev 12.11.7 新規作成 By 井上
'************************************************************************
%>

<%
Sub csIncludeGyotaiSelectCopySakiHeader()
'************************************************************************
'*  関数名		: Sub csIncludeGyotaiSelectCopySakiHeader()
'*  機能概要	: 業態セレクトボックス用のHTMLヘッダ内イクルード文を作成
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 12.11.7 新規作成 By 井上
'************************************************************************
%>
<script type="text/javascript">
<!--

var agGyotaiSelect_Mode         = "0";          // モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
var agGyotaiSelect_LogonKigyoCd = "";           // ﾛｸﾞｵﾝ企業CD
var agGyotaiSelect_LogonUserId  = "";           // ﾛｸﾞｵﾝﾕｰｻﾞID
var agGyotaiSelect_KitenDay     = "0000/00/00"; // 基点日 ※閉店店舗も表示する場合は"0000/00/00"をセット
var agGyotaiSelect_TenpoKbn     = "1";          // 表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
var agGyotaiSelect_InitValue    = "0";          // 初期選択値(企業CD[8] + 業態CD[4])
var agGyotaiSelect_FlagNoSelect = "1";          // 選択無し表示ﾌﾗｸﾞ(0:表示しない 1:表示する)
var agGyotaiSelect_FormId       = "";           // 所属フォーム名

var agGyotaiSelect_CoupledFlag  = false;        // 連動フラグ
var agGyotaiSelect_InitFlag     = true;         // 初期表示フラグ
var agGyotaiSelect_DisabledFlag = false;        // 不活性フラグ
var agGyotaiSelect_LoadFlag     = false;        // ロード中フラグ

var agGyotaiSelect_CopyMotoSettingMode = "0"
var agGyotaiSelect_CopyMotoSelGyotai = "0"

$(function(){
	
	// 指定値を取得
	if ($("#idCopySakiGyotaiSelector").size() != 0) {
		if ($("#idSelectCopySaki_Common_Mode").size()         != 0) {agGyotaiSelect_Mode         = $("#idSelectCopySaki_Common_Mode").val();}
		if ($("#idSelectCopySaki_Common_LogonKigyoCd").size() != 0) {agGyotaiSelect_LogonKigyoCd = $("#idSelectCopySaki_Common_LogonKigyoCd").val();}
		if ($("#idSelectCopySaki_Common_LogonUserId").size()  != 0) {agGyotaiSelect_LogonUserId  = $("#idSelectCopySaki_Common_LogonUserId").val();}
		if ($("#idSelectCopySaki_Common_KitenDay").size()     != 0) {agGyotaiSelect_KitenDay     = $("#idSelectCopySaki_Common_KitenDay").val();}
		if ($("#idSelectCopySaki_Common_TenpoKubun").size()   != 0) {agGyotaiSelect_TenpoKbn     = $("#idSelectCopySaki_Common_TenpoKubun").val();}
		if ($("#idSelectCopySaki_Common_FormId").size()       != 0) {agGyotaiSelect_FormId       = $("#idSelectCopySaki_Common_FormId").val();}
		if ($("#idSelectCopySaki_Gyotai_InitValue").size()    != 0) {agGyotaiSelect_InitValue    = $("#idSelectCopySaki_Gyotai_InitValue").val();}
		if ($("#idSelectCopySaki_Gyotai_FlagNoSelect").size() != 0) {agGyotaiSelect_FlagNoSelect = $("#idSelectCopySaki_Gyotai_FlagNoSelect").val();}
		
		if ($("input[name=rdoCopyMotoSettingMode]:checked").size()	!= 0) {agGyotaiSelect_CopyMotoSettingMode= $("input[name=rdoCopyMotoSettingMode]:checked").val();}
		if ($("#idCopyMotoGyotaiSelector").size()	!= 0)                 {agGyotaiSelect_CopyMotoSelGyotai= $("#idCopyMotoGyotaiSelector").val();}
    }
    	
	// 設定単位との連動を設定
	$("input[name=rdoCopyMotoSettingMode]").change(function(){
		cfLoadGyotaiCopySakiSelect();
	})

	// 業態との連動を設定
	$("#idCopyMotoGyotaiSelector").change(function(){
		cfLoadGyotaiCopySakiSelect();
	})
})

// 業態セレクトの再読込み
function cfLoadGyotaiCopySakiSelect() {
	
	// セレクトボックスではない場合は処理を抜ける
	if (cfIsSelectBox("idCopySakiGyotaiSelector") == false) { return; }
	
	// ロード中の場合処理を抜ける
	if (agGyotaiSelect_LoadFlag == true) { return; }
	agGyotaiSelect_LoadFlag = true;
	
	// 業態セレクト無効化
	agGyotaiSelect_DisabledFlag = $("#idCopySakiGyotaiSelector").attr("disabled");
	$("#idCopySakiGyotaiSelector").attr("disabled", "disabled");
	
	// 初期値取得
	var xInitVal = "";
	if (agGyotaiSelect_InitFlag == true) { xInitVal = agGyotaiSelect_InitValue; }
	
	// 選択設定単位取得
	var agGyotaiSelect_CopyMotoSettingMode = $("input[name=rdoCopyMotoSettingMode]:checked").val();
	
	// 選択業態CD取得
	var xSelGyotaiCd = "0";
	if ($("#idCopyMotoGyotaiSelector").size() != 0) {
		if ($("#idCopyMotoGyotaiSelector").val() != null) {
			agGyotaiSelect_CopyMotoSelGyotai = $("#idCopyMotoGyotaiSelector").val();
		}
	}
	
	// Ajax処理実施
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idCopySakiGyotaiSelector").load
		(  "gyotai_copysaki/GyotaiCopySakiSelect_ajax.asp"
		 , {  hidMode         : agGyotaiSelect_Mode
		    , hidLogonKigyoCd : agGyotaiSelect_LogonKigyoCd
		    , hidLogonId      : agGyotaiSelect_LogonUserId
		    , hidKintnDay     : agGyotaiSelect_KitenDay
		    , hidTenpoKbn     : agGyotaiSelect_TenpoKbn
		    , hidInitSelected : xInitVal
		    , hidFlagNoSelect : agGyotaiSelect_FlagNoSelect
		    
			, hidCopyMotoSettingMode  : agGyotaiSelect_CopyMotoSettingMode
			, hidCopyMotoSelGyotai    : agGyotaiSelect_CopyMotoSelGyotai    
           }
         , function(text, status) {cfLoadGyotaiCopySakiSelect_CallBack(text, status);}
        );
}
// 業態セレクトの再読込み(コールバック)
function cfLoadGyotaiCopySakiSelect_CallBack(text, status) {
	if (status == "success") {
		// 業態セレクト無効化解除(ロード前に有効だった場合のみ)
		if (agGyotaiSelect_DisabledFlag == false) {
			$("#idCopySakiGyotaiSelector").removeAttr("disabled");
		}
		// 業態セレクト変更イベント
		$("#idCopySakiGyotaiSelector").trigger("change");
		// 初期表示フラグを下ろす
		agGyotaiSelect_InitFlag = false;
	}
	agGyotaiSelect_LoadFlag = false;
}

//-->
</script>
<%
End Sub
%>
