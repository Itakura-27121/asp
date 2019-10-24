<!-- ShiiresakiSelect_js.asp -->
<%
'************************************************************************
'*  モジュール名	: ShiiresakiSelect_js.asp
'*  機能概要		: 仕入先セレクト共通Javascript処理
'*  備考			: 
'*  更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************

Sub asIncludeShiiresakiSelectHeader()
'************************************************************************
'*  関数名			: Sub asIncludeShiiresakiSelectHeader()
'*  機能概要		: 仕入先セレクトボックス用のHTMLヘッダ内インクルード文を作成
'*  引数			: 無し
'*  備考			: 
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
%>
<script type="text/javascript">
<!--

var apShiiresakiSelect_Mode         = "0";          // モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
var apShiiresakiSelect_LogonKigyoCd = "";           // ﾛｸﾞｵﾝ企業CD
var apShiiresakiSelect_LogonUserId  = "";           // ﾛｸﾞｵﾝﾕｰｻﾞID
var apShiiresakiSelect_KitenDay     = "0000/00/00"; // 基点日 ※閉店店舗も表示する場合は"0000/00/00"をセット
var apShiiresakiSelect_TenpoKbn     = "1";          // 表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
var apShiiresakiSelect_InitValue    = "0";          // 初期選択店舗ｲﾝﾃﾞｯｸｽ
var apShiiresakiSelect_FlagNoSelect = "1";          // 選択無し表示ﾌﾗｸﾞ(0:表示しない 1:表示する)
var apShiiresakiSelect_FormId       = "";           // 所属フォーム名

var apShiiresakiSelect_CoupledFlag  = false;        // 連動フラグ
var apShiiresakiSelect_InitFlag     = true;         // 初期表示フラグ
var apShiiresakiSelect_DisabledFlag = false;        // 不活性フラグ
var apShiiresakiSelect_LoadFlag     = false;        // ロード中フラグ

$(function(){
	
	// 指定値を取得
	if ($("#idShiiresakiSelector").size() != 0) {
		if ($("#idSelect_Common_Mode").size()         != 0) {apShiiresakiSelect_Mode         = $("#idSelect_Common_Mode").val();}
		if ($("#idSelect_Common_LogonKigyoCd").size() != 0) {apShiiresakiSelect_LogonKigyoCd = $("#idSelect_Common_LogonKigyoCd").val();}
		if ($("#idSelect_Common_LogonUserId").size()  != 0) {apShiiresakiSelect_LogonUserId  = $("#idSelect_Common_LogonUserId").val();}
		if ($("#idSelect_Common_KitenDay").size()     != 0) {apShiiresakiSelect_KitenDay     = $("#idSelect_Common_KitenDay").val();}
		if ($("#idSelect_Common_TenpoKubun").size()   != 0) {apShiiresakiSelect_TenpoKbn     = $("#idSelect_Common_TenpoKubun").val();}
		if ($("#idSelect_Common_FormId").size()       != 0) {apShiiresakiSelect_FormId       = $("#idSelect_Common_FormId").val();}
		if ($("#idSelect_Shiiresaki_InitValue").size()     != 0) {apShiiresakiSelect_InitValue    = $("#idSelect_Shiiresaki_InitValue").val();}
		if ($("#idSelect_Shiiresaki_FlagNoSelect").size()  != 0) {apShiiresakiSelect_FlagNoSelect = $("#idSelect_Shiiresaki_FlagNoSelect").val();}
	}
	
	// 親セレクトボックスとの連動を設定
	if (cfIsSingleSelectBox("idKigyoSelector") == true) {
		// 企業選択(シングルセレクト)が存在する場合 ⇒ 企業選択に連動
		apShiiresakiSelect_CoupledFlag = true;
		$("#idKigyoSelector").change(function(){
		    afLoadShiiresakiSelect();
		})
	} else {
		// 親セレクトが存在しない場合 ⇒ 最初のみ再読込み
		afLoadShiiresakiSelect();
	}
	
	// 所属フォームリセット時処理
	if (apShiiresakiSelect_FormId != "") {
		if (apShiiresakiSelect_CoupledFlag == true) {
			$("#" + apShiiresakiSelect_FormId).bind("reset", function() {
				apShiiresakiSelect_InitFlag = true
			})
		} else {
			$("#" + apShiiresakiSelect_FormId).bind("reset", function() {
				apShiiresakiSelect_InitFlag = true
				afLoadShiiresakiSelect();
			})
		}
	}
	
})

// 仕入先セレクトの再読込み
function afLoadShiiresakiSelect() {
	
	// セレクトボックスではない場合は処理を抜ける
	if (cfIsSelectBox("idShiiresakiSelector") == false) { return; }
	
	// ロード中の場合処理を抜ける
	if (apShiiresakiSelect_LoadFlag == true) { return; }
	apShiiresakiSelect_LoadFlag = true;
	
	// 仕入先セレクト無効化
	apShiiresakiSelect_DisabledFlag = $("#idShiiresakiSelector").attr("disabled");
	$("#idShiiresakiSelector").attr("disabled", "disabled");
	
	// 選択企業CD取得
	var xSelKigyoCd = "0";
	if (($("#idKigyoSelector").size() != 0) && (cfIsMultchSelectBox("idKigyoSelector") == false)) {
		xSelKigyoCd = $("#idKigyoSelector").val();
	}
	
	// 初期値取得
	var xInitVal = "";
	if (apShiiresakiSelect_InitFlag == true) { xInitVal = apShiiresakiSelect_InitValue; }
	
	// Ajax処理実施
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idShiiresakiSelector").load
		(  "../tsf260/shiiresaki/ShiiresakiSelect_ajax.asp"
		 , {  hidMode         : apShiiresakiSelect_Mode
		    , hidLogonKigyoCd : apShiiresakiSelect_LogonKigyoCd
		    , hidLogonId      : apShiiresakiSelect_LogonUserId
		    , hidKintnDay     : apShiiresakiSelect_KitenDay
		    , hidTenpoKbn     : apShiiresakiSelect_TenpoKbn
		    , hidInitSelected : xInitVal
		    , hidFlagNoSelect : apShiiresakiSelect_FlagNoSelect
		    , hidSelKigyoCd   : xSelKigyoCd
           }
         , function(text, status) {afLoadShiiresakiSelect_CallBack(text, status);}
        );
}
// 仕入先セレクトの再読込み(コールバック)
function afLoadShiiresakiSelect_CallBack(text, status) {
	if (status == "success") {
		// 仕入先セレクト無効化解除
		if (apShiiresakiSelect_DisabledFlag == false) {
			$("#idShiiresakiSelector").removeAttr("disabled");
		}
		// 仕入先セレクト変更イベント
		$("#idShiiresakiSelector").trigger("change");
		// 初期表示フラグを下ろす
		apShiiresakiSelect_InitFlag = false;
<%
'	} else {
'		alert(text.substring(text.length - 1000));
%>
	}
	apShiiresakiShiiresakiSelect_LoadFlag = false;
}

//-->
</script>
<%
End Sub
%>
