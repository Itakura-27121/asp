<!-- Rev 12.11.7 ShiiresakiSelect_js.asp -->

<%
'************************************************************************
'*  モジュール名	: ShiiresakiSelect_js.asp
'*  機能概要		: 仕入先セレクト共通Javascript処理
'*  備考			: 
'*  更新履歴		: Rev 12.11.7 新規作成 By 井上
'************************************************************************
%>

<%
Sub csIncludeShiiresakiSelectHeader()
'************************************************************************
'*  関数名		: Sub csIncludeShiiresakiSelectHeader()
'*  機能概要	: 仕入先セレクトボックス用のHTMLヘッダ内イクルード文を作成
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 12.11.7 新規作成 By 井上
'************************************************************************
%>
<script type="text/javascript">
<!--

var agShiiresakiSelect_Mode         = "0";          // モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
var agShiiresakiSelect_LogonKigyoCd = "";           // ﾛｸﾞｵﾝ企業CD
var agShiiresakiSelect_KitenDay     = "0000/00/00"; // 基点日 ※閉店店舗も表示する場合は"0000/00/00"をセット
var agShiiresakiSelect_InitValue    = "0";          // 初期選択仕入先ｲﾝﾃﾞｯｸｽ
var agShiiresakiSelect_FlagNoSelect = "1";          // 選択無し表示ﾌﾗｸﾞ(0:表示しない 1:表示する)
var agShiiresakiSelect_FormId       = "";           // 所属フォーム名

var agShiiresakiSelect_InitFlag     = true;         // 初期表示フラグ
var agShiiresakiSelect_DisabledFlag = false;        // 不活性フラグ
var agShiiresakiSelect_LoadFlag     = false;        // ロード中フラグ

$(function(){
		
	// 指定値を取得
	if ($("#idShiiresakiSelector").size() != 0) {
		if ($("#idSelect_Common_Mode").size()         != 0) {agShiiresakiSelect_Mode         = $("#idSelect_Common_Mode").val();}
		if ($("#idSelect_Common_LogonKigyoCd").size() != 0) {agShiiresakiSelect_LogonKigyoCd = $("#idSelect_Common_LogonKigyoCd").val();}
		if ($("#idSelect_Common_KitenDay").size()     != 0) {agShiiresakiSelect_KitenDay     = $("#idSelect_Common_KitenDay").val();}
		if ($("#idSelect_Common_FormId").size()       != 0) {agShiiresakiSelect_FormId       = $("#idSelect_Common_FormId").val();}
		if ($("#idSelect_Shiiresaki_InitValue").size()     != 0) {agShiiresakiSelect_InitValue    = $("#idSelect_Shiiresaki_InitValue").val();}
		if ($("#idSelect_Shiiresaki_FlagNoSelect").size()  != 0) {agShiiresakiSelect_FlagNoSelect = $("#idSelect_Shiiresaki_FlagNoSelect").val();}
    }
    
//	// 設定単位との連動を設定  ←Rev 13.2.20 処理が分かれている為kensaku_js.aspに移行
//	$("input[name=rdoSettingMode]").change(function(){
//		cfLoadShiiresakiSelect();
//	})

	// 店舗セレクトボックスとの連動を設定
	$("#idTenpoSelector").change(function(){
		agShiiresakiSelect_InitFlag = true;
		cfLoadShiiresakiSelect();
	})
    	
})

// 仕入先セレクトの再読込み
function cfLoadShiiresakiSelect() {

	// セレクトボックスではない場合は処理を抜ける
	if (cfIsSelectBox("idShiiresakiSelector") == false) { return; }
	
	// ロード中の場合処理を抜ける
	if (agShiiresakiSelect_LoadFlag == true) { return; }
	agShiiresakiSelect_LoadFlag = true;
	
	// 仕入先セレクト無効化
	agShiiresakiSelect_DisabledFlag = $("#idShiiresakiSelector").attr("disabled");
	$("#idShiiresakiSelector").attr("disabled", "disabled");
	
	// 選択設定単位取得
	var xSetteiTani = $("input[name=rdoSettingMode]:checked").val();

	// 選択店舗CD取得
	var xSelTenpoCd = "0";
	if ($("#idTenpoSelector").size() != 0) {
		if ($("#idTenpoSelector").val() != null) {
			xSelTenpoCd = $("#idTenpoSelector").val();
		}
	}
	
	// 初期値取得
	var xInitVal = "";
	if (agShiiresakiSelect_InitFlag == true) { xInitVal = agShiiresakiSelect_InitValue; }
	// Ajax処理実施
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idShiiresakiSelector").load
		(  "shiiresaki/ShiiresakiSelect_ajax.asp"
		 , {  hidMode         : agShiiresakiSelect_Mode
		    , hidLogonKigyoCd : agShiiresakiSelect_LogonKigyoCd
		    , hidKintnDay     : agShiiresakiSelect_KitenDay
		    , hidInitSelected : xInitVal
		    , hidFlagNoSelect : agShiiresakiSelect_FlagNoSelect
		    , hidSetteiTani   : xSetteiTani
		    , hidSelTenpoCd   : xSelTenpoCd
           }
         , function(text, status) {cfLoadShiiresakiSelect_CallBack(text, status);}
        );
}
// 仕入先セレクトの再読込み(コールバック)
function cfLoadShiiresakiSelect_CallBack(text, status) {
	if (status == "success") {
		// 仕入先セレクト無効化解除
		if (agShiiresakiSelect_DisabledFlag == false) {
			$("#idShiiresakiSelector").removeAttr("disabled");
		}
		// 仕入先セレクト変更イベント
		$("#idShiiresakiSelector").trigger("change");
		// 初期表示フラグを下ろす
		agShiiresakiSelect_InitFlag = false;
	}
	agShiiresakiSelect_LoadFlag = false;
}

//-->
</script>
<%
End Sub
%>
