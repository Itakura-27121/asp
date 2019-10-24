<!-- Rev 13.1.18 KigyoFcOwnerSelect_js.asp -->

<%
'************************************************************************
'*  モジュール名　　: KigyoFcOwnerSelect_js.asp
'*  機能概要　　　　: FCｵｰﾅｰ企業セレクト共通Javascript処理
'*  備考　　　　　　: 
'*  更新履歴　　　　: Rev 13.1.18 新規作成 by 神田
'************************************************************************
%>

<%
Sub csIncludeKigyoFcOwnerSelectHeader()
'************************************************************************
'*  関数名　　　: Sub csIncludeKigyoFcOwnerSelectHeader()
'*  機能概要　　: FCｵｰﾅｰ企業セレクトボックス用のHTMLヘッダ内イクルード文を作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 13.1.18 新規作成 by 神田
'************************************************************************
%>
<script type="text/javascript">
<!--

var agKigyoFcOwnerSelect_Mode = "0";          // モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
var agKigyoFcOwnerSelect_LogonKigyoCd = "";           // ﾛｸﾞｵﾝ企業CD
var agKigyoFcOwnerSelect_LogonUserId  = "";           // ﾛｸﾞｵﾝﾕｰｻﾞID
var agKigyoFcOwnerSelect_KitenDay     = "0000/00/00"; // 基点日 ※閉店店舗も表示する場合は"0000/00/00"をセット
var agKigyoFcOwnerSelect_TenpoKbn     = "1";          // 表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
var agKigyoFcOwnerSelect_InitValue    = "0";          // 初期選択値(店舗インデックス)
var agKigyoFcOwnerSelect_FlagNoSelect = "1";          // 選択無し表示ﾌﾗｸﾞ(0:表示しない 1:表示する)
var agKigyoFcOwnerSelect_FormId       = "";           // 所属フォーム名

var agKigyoFcOwnerSelect_InitFlag     = true;         // 初期表示フラグ
var agKigyoFcOwnerSelect_DisabledFlag = false;        // 不活性フラグ
var agKigyoFcOwnerSelect_LoadFlag     = false;        // ロード中フラグ

$(function(){

	// 指定値を取得
	if ($("#idKigyoFcOwnerSelector").size() != 0) {
		if ($("#idSelect_Common_Mode").size()         != 0) {agKigyoFcOwnerSelect_Mode         = $("#idSelect_Common_Mode").val();}
		if ($("#idSelect_Common_LogonKigyoCd").size() != 0) {agKigyoFcOwnerSelect_LogonKigyoCd = $("#idSelect_Common_LogonKigyoCd").val();}
		if ($("#idSelect_Common_LogonUserId").size()  != 0) {agKigyoFcOwnerSelect_LogonUserId  = $("#idSelect_Common_LogonUserId").val();}
		if ($("#idSelect_Common_KitenDay").size()     != 0) {agKigyoFcOwnerSelect_KitenDay     = $("#idSelect_Common_KitenDay").val();}
		if ($("#idSelect_Common_TenpoKubun").size()   != 0) {agKigyoFcOwnerSelect_TenpoKbn     = $("#idSelect_Common_TenpoKubun").val();}
		if ($("#idSelect_Common_FormId").size()       != 0) {agKigyoFcOwnerSelect_FormId       = $("#idSelect_Common_FormId").val();}
		if ($("#idSelect_KigyoFcOwner_InitValue").size()    != 0) {agKigyoFcOwnerSelect_InitValue    = $("#idSelect_KigyoFcOwner_InitValue").val();}
		if ($("#idSelect_KigyoFcOwner_FlagNoSelect").size() != 0) {agKigyoFcOwnerSelect_FlagNoSelect = $("#idSelect_KigyoFcOwner_FlagNoSelect").val();}
    }

	cfLoadKigyoFcOwnerSelect();

    
    // 所属フォームリセット時処理
    if (agKigyoFcOwnerSelect_FormId != "") {
		$("#" + agKigyoFcOwnerSelect_FormId).bind("reset", function() {
			agKigyoFcOwnerSelect_InitFlag = true
			cfLoadKigyoFcOwnerSelect();
		})
	}
    
})

// FCｵｰﾅｰ企業セレクトの再読込み
function cfLoadKigyoFcOwnerSelect() {

	// セレクトボックスではない場合は処理を抜ける
	if (cfIsSelectBox("idKigyoFcOwnerSelector") == false) { return; }

	// ロード中の場合処理を抜ける
	if (agKigyoFcOwnerSelect_LoadFlag == true) { return; }
	agKigyoFcOwnerSelect_LoadFlag = true;
	
	// 店舗セレクト無効化
	agKigyoFcOwnerSelect_DisabledFlag = $("#idKigyoFcOwnerSelector").attr("disabled");
	$("#idKigyoFcOwnerSelector").attr("disabled", "disabled");
	
	// 初期値取得
	var xInitVal = "";
	if (agKigyoFcOwnerSelect_InitFlag == true) { xInitVal = agKigyoFcOwnerSelect_InitValue; }
	
	// Ajax処理実施
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idKigyoFcOwnerSelector").load
		(  "../../ta/common/selectbox/kigyo_fcowner/KigyoFcOwnerSelect_ajax.asp"
		 , {  hidMode         : agKigyoFcOwnerSelect_Mode
		    , hidLogonKigyoCd : agKigyoFcOwnerSelect_LogonKigyoCd
		    , hidLogonId      : agKigyoFcOwnerSelect_LogonUserId
		    , hidKintnDay     : agKigyoFcOwnerSelect_KitenDay
		    , hidTenpoKbn     : agKigyoFcOwnerSelect_TenpoKbn
		    , hidInitSelected : xInitVal
		    , hidFlagNoSelect : agKigyoFcOwnerSelect_FlagNoSelect	    
           }
         , function(text, status) {cfLoadKigyoFcOwnerSelect_CallBack(text, status);}
        );
}
// FCｵｰﾅｰ企業セレクトの再読込み(コールバック)
function cfLoadKigyoFcOwnerSelect_CallBack(text, status) {

	if (status == "success") {
		// FCｵｰﾅｰ企業セレクト無効化解除
		if (agKigyoFcOwnerSelect_DisabledFlag == false) {
			$("#idKigyoFcOwnerSelector").removeAttr("disabled");
		}
		// FCｵｰﾅｰ企業セレクト変更イベント
		$("#idKigyoFcOwnerSelector").trigger("change");
		// 初期表示フラグを下ろす
		agKigyoFcOwnerSelect_InitFlag = false;
	}
	agKigyoFcOwnerSelect_LoadFlag = false;
}

//-->
</script>
<%
End Sub
%>
