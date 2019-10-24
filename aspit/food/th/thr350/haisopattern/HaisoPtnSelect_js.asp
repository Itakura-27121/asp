<!-- HaisoPtnSelect_js.asp -->

<%
'************************************************************************
'*  モジュール名	: HaisoPtnSelect_js.asp
'*  機能概要		: 配送ﾊﾟﾀｰﾝセレクト共通Javascript処理
'*  備考			: 
'*  更新履歴		: Rev 11.10.14 新規作成 By 高木
'************************************************************************
%>

<%
Sub csIncludeHaisoPtnSelectHeader()
'************************************************************************
'*  関数名		: Sub csIncludeHaisoPtnSelectHeader()
'*  機能概要	: 配送ﾊﾟﾀｰﾝセレクトボックス用のHTMLヘッダ内イクルード文を作成
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 11.10.14 新規作成 By 高木
'************************************************************************
%>
<script type="text/javascript">
<!--

var agHaisoPtnSelect_Mode         = "0";          // モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
var agHaisoPtnSelect_LogonKigyoCd = "";           // ﾛｸﾞｵﾝ企業CD
var agHaisoPtnSelect_LogonUserId  = "";           // ﾛｸﾞｵﾝﾕｰｻﾞID
var agHaisoPtnSelect_KitenDay     = "0000/00/00"; // 基点日 ※閉店店舗も表示する場合は"0000/00/00"をセット
var agHaisoPtnSelect_TenpoKbn     = "1";          // 表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
var agHaisoPtnSelect_InitValue    = "0";          // 初期選択店舗ｲﾝﾃﾞｯｸｽ
var agHaisoPtnSelect_FlagNoSelect = "1";          // 選択無し表示ﾌﾗｸﾞ(0:表示しない 1:表示する)
var agHaisoPtnSelect_FormId       = "";           // 所属フォーム名

var agHaisoPtnSelect_CoupledFlag  = false;        // 連動フラグ
var agHaisoPtnSelect_InitFlag     = true;         // 初期表示フラグ
var agHaisoPtnSelect_DisabledFlag = false;        // 不活性フラグ
var agHaisoPtnSelect_LoadFlag     = false;        // ロード中フラグ

$(function(){
	
	// 指定値を取得
	if ($("#idHaisoPtnSelector").size() != 0) {
		if ($("#idSelect_Common_Mode").size()         != 0) {agHaisoPtnSelect_Mode         = $("#idSelect_Common_Mode").val();}
		if ($("#idSelect_Common_LogonKigyoCd").size() != 0) {agHaisoPtnSelect_LogonKigyoCd = $("#idSelect_Common_LogonKigyoCd").val();}
		if ($("#idSelect_Common_LogonUserId").size()  != 0) {agHaisoPtnSelect_LogonUserId  = $("#idSelect_Common_LogonUserId").val();}
		if ($("#idSelect_Common_KitenDay").size()     != 0) {agHaisoPtnSelect_KitenDay     = $("#idSelect_Common_KitenDay").val();}
		if ($("#idSelect_Common_TenpoKubun").size()   != 0) {agHaisoPtnSelect_TenpoKbn     = $("#idSelect_Common_TenpoKubun").val();}
		if ($("#idSelect_Common_FormId").size()       != 0) {agHaisoPtnSelect_FormId       = $("#idSelect_Common_FormId").val();}
		if ($("#idSelect_HaisoPtn_InitValue").size()     != 0) {agHaisoPtnSelect_InitValue    = $("#idSelect_HaisoPtn_InitValue").val();}
		if ($("#idSelect_HaisoPtn_FlagNoSelect").size()  != 0) {agHaisoPtnSelect_FlagNoSelect = $("#idSelect_HaisoPtn_FlagNoSelect").val();}
    }
    
    // 親セレクトボックスとの連動を設定
    if (cfIsSingleSelectBox("idShiiresakiSelector") == true) {
		// 仕入先選択(シングルセレクト)が存在する場合 ⇒ 仕入先選択に連動
		agHaisoPtnSelect_CoupledFlag = true;
		$("#idShiiresakiSelector").change(function(){
		    cfLoadHaisoPtnSelect();
		})
	} else {
		// 親セレクトが存在しない場合 ⇒ 最初のみ再読込み
		cfLoadHaisoPtnSelect();
	}
    
    // 所属フォームリセット時処理
    if (agHaisoPtnSelect_FormId != "") {
		if (agHaisoPtnSelect_CoupledFlag == true) {
			$("#" + agHaisoPtnSelect_FormId).bind("reset", function() {
				agHaisoPtnSelect_InitFlag = true
			})
		} else {
			$("#" + agHaisoPtnSelect_FormId).bind("reset", function() {
				agHaisoPtnSelect_InitFlag = true
				cfLoadHaisoPtnSelect();
			})
		}
	}
    
})

// 配送ﾊﾟﾀｰﾝセレクトの再読込み
function cfLoadHaisoPtnSelect() {
	
	// セレクトボックスではない場合は処理を抜ける
	if (cfIsSelectBox("idHaisoPtnSelector") == false) { return; }
	
	// ロード中の場合処理を抜ける
	if (agHaisoPtnSelect_LoadFlag == true) { return; }
	agHaisoPtnSelect_LoadFlag = true;
	
	// 配送ﾊﾟﾀｰﾝセレクト無効化
	agHaisoPtnSelect_DisabledFlag = $("#idHaisoPtnSelector").attr("disabled");
	$("#idHaisoPtnSelector").attr("disabled", "disabled");
	
	// 選択仕入先CD取得
	var xSelShiiresakiCd = "0";
	if (($("#idShiiresakiSelector").size() != 0) && (cfIsMultchSelectBox("idShiiresakiSelector") == false)) {
		xSelShiiresakiCd = $("#idShiiresakiSelector").val();
	}
	
	// 初期値取得
	var xInitVal = "";
	if (agHaisoPtnSelect_InitFlag == true) { xInitVal = agHaisoPtnSelect_InitValue; }
	
	// Ajax処理実施
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idHaisoPtnSelector").load
		(  "../thr350/haisopattern/HaisoPtnSelect_ajax.asp"
		 , {  hidMode				: agHaisoPtnSelect_Mode
		    , hidLogonKigyoCd		: agHaisoPtnSelect_LogonKigyoCd
		    , hidLogonId			: agHaisoPtnSelect_LogonUserId
		    , hidKintnDay			: agHaisoPtnSelect_KitenDay
		    , hidTenpoKbn			: agHaisoPtnSelect_TenpoKbn
		    , hidInitSelected		: xInitVal
		    , hidFlagNoSelect		: agHaisoPtnSelect_FlagNoSelect
		    , hidSelShiiresakiCd	: xSelShiiresakiCd
           }
         , function(text, status) {cfLoadHaisoPtnSelect_CallBack(text, status);}
        );
}
// 配送ﾊﾟﾀｰﾝセレクトの再読込み(コールバック)
function cfLoadHaisoPtnSelect_CallBack(text, status) {
	if (status == "success") {
		// 配送ﾊﾟﾀｰﾝセレクト無効化解除
		if (agHaisoPtnSelect_DisabledFlag == false) {
			$("#idHaisoPtnSelector").removeAttr("disabled");
		}
		// 配送ﾊﾟﾀｰﾝセレクト変更イベント
		$("#idHaisoPtnSelector").trigger("change");
		// 初期表示フラグを下ろす
		agHaisoPtnSelect_InitFlag = false;
	}
	agHaisoPtnSelect_LoadFlag = false;
}

//-->
</script>
<%
End Sub
%>
