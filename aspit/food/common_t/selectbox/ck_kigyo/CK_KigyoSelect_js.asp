<!-- Rev 11.6.20 CK_KigyoSelect_js.asp -->

<%
'************************************************************************
'*  モジュール名	: CK_KigyoSelect_js.asp
'*  機能概要		: 企業セレクト共通Javascript処理
'*  備考			: 
'*  更新履歴		: Rev 11.11.16 新規作成 By 高木
'************************************************************************
%>

<%
Sub csIncludeCK_KigyoSelectHeader()
'************************************************************************
'*  関数名		: Sub csIncludeCK_KigyoSelectHeader()
'*  機能概要	: 企業セレクトボックス用のHTMLヘッダ内イクルード文を作成
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 11.11.16 新規作成 By 高木
'************************************************************************
%>
<script type="text/javascript">
<!--

var agCK_KigyoSelect_Mode         = "0";          // モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
var agCK_KigyoSelect_LogonKigyoCd = "";           // ﾛｸﾞｵﾝ企業CD
var agCK_KigyoSelect_LogonUserId  = "";           // ﾛｸﾞｵﾝﾕｰｻﾞID
var agCK_KigyoSelect_KitenDay     = "0000/00/00"; // 基点日 ※閉店店舗も表示する場合は"0000/00/00"をセット
var agCK_KigyoSelect_TenpoKbn     = "1";          // 表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
var agCK_KigyoSelect_InitKigyoCd  = "0";          // 初期選択企業CD
var agCK_KigyoSelect_FlagNoSelect = "1";          // 選択無し表示ﾌﾗｸﾞ(0:表示しない 1:表示する)
var agCK_KigyoSelect_FormId       = "";           // 所属フォーム名

var agCK_KigyoSelect_DisabledFlag = false;        // 不活性フラグ
var agCK_KigyoSelect_LoadFlag     = false;        // ロード中フラグ

$(function(){
	
	// 指定値を取得
	if ($("#idCK_KigyoSelector").size() != 0) {
		if ($("#idSelect_Common_Mode").size()         != 0) {agCK_KigyoSelect_Mode         = $("#idSelect_Common_Mode").val();}
		if ($("#idSelect_Common_LogonKigyoCd").size() != 0) {agCK_KigyoSelect_LogonKigyoCd = $("#idSelect_Common_LogonKigyoCd").val();}
		if ($("#idSelect_Common_LogonUserId").size()  != 0) {agCK_KigyoSelect_LogonUserId  = $("#idSelect_Common_LogonUserId").val();}
		if ($("#idSelect_Common_KitenDay").size()     != 0) {agCK_KigyoSelect_KitenDay     = $("#idSelect_Common_KitenDay").val();}
		if ($("#idSelect_Common_TenpoKubun").size()   != 0) {agCK_KigyoSelect_TenpoKbn     = $("#idSelect_Common_TenpoKubun").val();}
		if ($("#idSelect_Common_FormId").size()       != 0) {agCK_KigyoSelect_FormId       = $("#idSelect_Common_FormId").val();}
		if ($("#idSelect_CK_Kigyo_InitValue").size()     != 0) {agCK_KigyoSelect_InitKigyoCd  = $("#idSelect_CK_Kigyo_InitValue").val();}
		if ($("#idSelect_CK_Kigyo_FlagNoSelect").size()  != 0) {agCK_KigyoSelect_FlagNoSelect = $("#idSelect_CK_Kigyo_FlagNoSelect").val();}
	}
	
	// 企業セレクトの読込み処理実行
	cfLoadCK_KigyoSelect();
	
	// 企業セレクトでのキーダウン時処理
	$("#idCK_KigyoSelector").keydown(function(e){
		
		// シングルセレクトボックスでなければ処理を抜ける
		if (cfIsSingleSelectBox("idCK_KigyoSelector") == false) { return; }
		
		// キー押下後の選択企業CDを取得
		var kigyoCd = $("#idCK_KigyoSelector").val();
		var selIndex = $("#idCK_KigyoSelector")[0].selectedIndex;
		switch (e.keyCode) {
			case 38: // 『↑』押下時
				if (selIndex != 0) {
					kigyoCd = $("#idCK_KigyoSelector option")[selIndex - 1].value;
				}
				break;
			case 40: // 『↓』押下時
				var optionSize = $("#idCK_KigyoSelector option").size();
				if ((selIndex+1) < optionSize) {
					kigyoCd = $("#idCK_KigyoSelector option")[selIndex + 1].value;
				}
				break;
		}
		
		// キー押下後の企業CDが今と異なる場合、変更イベントを発生させる
		if (kigyoCd != $("#idCK_KigyoSelector").val()) {
			$("#idCK_KigyoSelector").val(kigyoCd);
			$("#idCK_KigyoSelector").trigger("change");
		}
		
		// 以降の処理はキャンセル
		return false;
	});
	
	// 所属フォームリセット時処理
	if (agCK_KigyoSelect_FormId != "") {
		$("#" + agCK_KigyoSelect_FormId).bind("reset", function() {
			cfLoadCK_KigyoSelect();
		})
	}
	
})

// 企業セレクトの再読込み
function cfLoadCK_KigyoSelect() {
	
	// セレクトボックスではない場合は処理を抜ける
	if (cfIsSelectBox("idCK_KigyoSelector") == false) { return; }
	
	// ロード中の場合処理を抜ける
	if (agCK_KigyoSelect_LoadFlag == true) { return; }
	agCK_KigyoSelect_LoadFlag = true;
	
	// 企業セレクト無効化
	agCK_KigyoSelect_DisabledFlag = $("#idCK_KigyoSelector").attr("disabled");
	$("#idCK_KigyoSelector").attr("disabled", "disabled");
	
	// Ajax処理実施
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idCK_KigyoSelector").load
		(  "../../common_t/selectbox/ck_kigyo/CK_KigyoSelect_ajax.asp"
		 , {  hidMode         : agCK_KigyoSelect_Mode
		    , hidLogonKigyoCd : agCK_KigyoSelect_LogonKigyoCd
		    , hidLogonId      : agCK_KigyoSelect_LogonUserId
		    , hidKintnDay     : agCK_KigyoSelect_KitenDay
		    , hidTenpoKbn     : agCK_KigyoSelect_TenpoKbn
		    , hidInitSelected : agCK_KigyoSelect_InitKigyoCd
		    , hidFlagNoSelect : agCK_KigyoSelect_FlagNoSelect
           }
         , function(text, status) {cfLoadCK_KigyoSelect_CallBack(text, status);}
        );
}
// 企業セレクトの再読込み(コールバック)
function cfLoadCK_KigyoSelect_CallBack(text, status) {
	if (status == "success") {
		// 企業セレクト無効化解除(ロード前に有効だった場合のみ)
		if (agCK_KigyoSelect_DisabledFlag == false) {
			$("#idCK_KigyoSelector").removeAttr("disabled");
		}
		// 企業セレクト変更イベント
		$("#idCK_KigyoSelector").trigger("change");
	}
	agCK_KigyoSelect_LoadFlag = false;
}

//-->
</script>
<%
End Sub
%>
