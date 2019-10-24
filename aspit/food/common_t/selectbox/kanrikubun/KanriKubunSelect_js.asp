<!-- Rev 11.6.20 KanriKubunSelect_js.asp -->

<%
'************************************************************************
'*  モジュール名	: KanriKubunSelect_js.asp
'*  機能概要		: 管理区分セレクト共通Javascript処理
'*  備考			: 
'*  更新履歴		: Rev 11.12.5 No.303 新勤怠管理 by 吉村
'************************************************************************
%>

<%
Sub csIncludeKanriKubunSelectHeader()
'************************************************************************
'*	関数名			: Sub csIncludeKanriKubunSelectHeader()
'*	機能概要		: 管理区分セレクトボックス用のHTMLヘッダ内イクルード文を作成
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 11.12.5 No.303 新勤怠管理 by 吉村
'************************************************************************
%>
<script type="text/javascript">
<!--

var agKanriKubunSelect_Mode         = "0";          // モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
var agKanriKubunSelect_LogonKigyoCd = "";           // ﾛｸﾞｵﾝ企業CD
var agKanriKubunSelect_LogonUserId  = "";           // ﾛｸﾞｵﾝﾕｰｻﾞID
var agKanriKubunSelect_KitenDay     = "0000/00/00"; // 基点日 ※閉店店舗も表示する場合は"0000/00/00"をセット
var agKanriKubunSelect_TenpoKbn     = "1";          // 表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
var agKanriKubunSelect_InitValue    = "0";          // 初期選択店舗ｲﾝﾃﾞｯｸｽ
var agKanriKubunSelect_FlagNoSelect = "1";          // 選択無し表示ﾌﾗｸﾞ(0:表示しない 1:表示する)
var agKanriKubunSelect_FormId       = "";           // 所属フォーム名

var agKanriKubunSelect_CoupledFlag  = false;        // 連動フラグ
var agKanriKubunSelect_InitFlag     = true;         // 初期表示フラグ
var agKanriKubunSelect_DisabledFlag = false;        // 不活性フラグ
var agKanriKubunSelect_LoadFlag     = false;        // ロード中フラグ

var agKanriKubunSelect1_InitValue    = "0";         // 初期選択店舗ｲﾝﾃﾞｯｸｽ1
var agKanriKubunSelect1_FlagNoSelect = "1";         // 選択無し表示ﾌﾗｸﾞ1(0:表示しない 1:表示する)
var agKanriKubunSelect1_InitFlag     = true;        // 初期表示フラグ1
var agKanriKubunSelect1_DisabledFlag = false;       // 不活性フラグ1
var agKanriKubunSelect1_LoadFlag     = false;       // ロード中フラグ1

var agKanriKubunSelect2_InitValue    = "0";         // 初期選択店舗ｲﾝﾃﾞｯｸｽ2
var agKanriKubunSelect2_FlagNoSelect = "1";         // 選択無し表示ﾌﾗｸﾞ2(0:表示しない 1:表示する)
var agKanriKubunSelect2_InitFlag     = true;        // 初期表示フラグ2
var agKanriKubunSelect2_DisabledFlag = false;       // 不活性フラグ2
var agKanriKubunSelect2_LoadFlag     = false;       // ロード中フラグ2

var agKanriKubunSelect3_InitValue    = "0";         // 初期選択店舗ｲﾝﾃﾞｯｸｽ3
var agKanriKubunSelect3_FlagNoSelect = "1";         // 選択無し表示ﾌﾗｸﾞ3(0:表示しない 1:表示する)
var agKanriKubunSelect3_InitFlag     = true;        // 初期表示フラグ3
var agKanriKubunSelect3_DisabledFlag = false;       // 不活性フラグ3
var agKanriKubunSelect3_LoadFlag     = false;       // ロード中フラグ3

$(function(){

	// 指定値を取得
	if ($("#idKanriKubunSelector").size() != 0) {
		if ($("#idSelect_Common_Mode").size()         != 0) {agKanriKubunSelect_Mode         = $("#idSelect_Common_Mode").val();}
		if ($("#idSelect_Common_LogonKigyoCd").size() != 0) {agKanriKubunSelect_LogonKigyoCd = $("#idSelect_Common_LogonKigyoCd").val();}
		if ($("#idSelect_Common_LogonUserId").size()  != 0) {agKanriKubunSelect_LogonUserId  = $("#idSelect_Common_LogonUserId").val();}
		if ($("#idSelect_Common_KitenDay").size()     != 0) {agKanriKubunSelect_KitenDay     = $("#idSelect_Common_KitenDay").val();}
		if ($("#idSelect_Common_TenpoKubun").size()   != 0) {agKanriKubunSelect_TenpoKbn     = $("#idSelect_Common_TenpoKubun").val();}
		if ($("#idSelect_Common_FormId").size()       != 0) {agKanriKubunSelect_FormId       = $("#idSelect_Common_FormId").val();}
		if ($("#idSelect_KanriKubun_InitValue").size()     != 0) {agKanriKubunSelect_InitValue    = $("#idSelect_KanriKubun_InitValue").val();}
		if ($("#idSelect_KanriKubun_FlagNoSelect").size()  != 0) {agKanriKubunSelect_FlagNoSelect = $("#idSelect_KanriKubun_FlagNoSelect").val();}
		if ($("#idSelect_KanriKubun_InitValue1").size()     != 0) {agKanriKubunSelect1_InitValue    = $("#idSelect_KanriKubun_InitValue1").val();}
		if ($("#idSelect_KanriKubun_FlagNoSelect1").size()  != 0) {agKanriKubunSelect1_FlagNoSelect = $("#idSelect_KanriKubun_FlagNoSelect1").val();}
		if ($("#idSelect_KanriKubun_InitValue2").size()     != 0) {agKanriKubunSelect2_InitValue    = $("#idSelect_KanriKubun_InitValue2").val();}
		if ($("#idSelect_KanriKubun_FlagNoSelect2").size()  != 0) {agKanriKubunSelect2_FlagNoSelect = $("#idSelect_KanriKubun_FlagNoSelect2").val();}
		if ($("#idSelect_KanriKubun_InitValue3").size()     != 0) {agKanriKubunSelect3_InitValue    = $("#idSelect_KanriKubun_InitValue3").val();}
		if ($("#idSelect_KanriKubun_FlagNoSelect3").size()  != 0) {agKanriKubunSelect3_FlagNoSelect = $("#idSelect_KanriKubun_FlagNoSelect3").val();}
    }
    
    // 親セレクトボックスとの連動を設定
    if (cfIsSingleSelectBox("idKigyoSelector") == true) {
		// 企業選択(シングルセレクト)が存在する場合 ⇒ 企業選択に連動
		agKanriKubunSelect_CoupledFlag = true;
		$("#idKigyoSelector").change(function(){
		    cfLoadKanriKubunSelect();
		})
	} else {
		// 親セレクトが存在しない場合 ⇒ 最初のみ再読込み
		cfLoadKanriKubunSelect();
	}
    
    // 所属フォームリセット時処理
    if (agKanriKubunSelect_FormId != "") {
		if (agKanriKubunSelect_CoupledFlag == true) {
			$("#" + agKanriKubunSelect_FormId).bind("reset", function() {
				agKanriKubunSelect_InitFlag = true
				agKanriKubunSelect1_InitFlag = true
				agKanriKubunSelect2_InitFlag = true
				agKanriKubunSelect3_InitValue = true
			})
		} else {
			$("#" + agKanriKubunSelect_FormId).bind("reset", function() {
				agKanriKubunSelect_InitFlag = true
				agKanriKubunSelect1_InitFlag = true
				agKanriKubunSelect2_InitFlag = true
				agKanriKubunSelect3_InitFlag = true
				cfLoadKanriKubunSelect();
			})
		}
	}
    
})

// 管理区分セレクトの再読込み
function cfLoadKanriKubunSelect() {
	
	// セレクトボックスではない場合は処理を抜ける
	if (cfIsSelectBox("idKanriKubunSelector") == false) { return; }
	
	// ロード中の場合処理を抜ける
	if (agKanriKubunSelect_LoadFlag == true) { return; }
	if (agKanriKubunSelect1_LoadFlag == true) { return; }
	if (agKanriKubunSelect2_LoadFlag == true) { return; }
	if (agKanriKubunSelect3_LoadFlag == true) { return; }
	agKanriKubunSelect_LoadFlag = true;
	
	// 管理区分セレクト無効化
	agKanriKubunSelect_DisabledFlag = $("#idKanriKubunSelector").attr("disabled");
	$("#idKanriKubunSelector").attr("disabled", "disabled");
	
	// 選択企業CD取得
	var xSelKigyoCd = "0";
	if (($("#idKigyoSelector").size() != 0) && (cfIsMultchSelectBox("idKigyoSelector") == false)) {
		xSelKigyoCd = $("#idKigyoSelector").val();
	}
	
	// 初期値取得
	var xInitVal = "";
	if (agKanriKubunSelect_InitFlag == true) { xInitVal = agKanriKubunSelect_InitValue; }
	
	// Ajax処理実施
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idKanriKubunSelector").load
		(  "../../common_t/selectbox/kanrikubun/KanriKubunSelect_ajax.asp"
		 , {  hidMode         : agKanriKubunSelect_Mode
			, hidLogonKigyoCd : agKanriKubunSelect_LogonKigyoCd
			, hidLogonId      : agKanriKubunSelect_LogonUserId
			, hidKintnDay     : agKanriKubunSelect_KitenDay
			, hidTenpoKbn     : agKanriKubunSelect_TenpoKbn
			, hidInitSelected : xInitVal
			, hidFlagNoSelect : agKanriKubunSelect_FlagNoSelect
			, hidSelKigyoCd   : xSelKigyoCd
		   }
		 , function(text, status) {cfLoadKanriKubunSelect_CallBack(text, status);}
		);
	if(0 < $("#idKanriKubunSelector1").size() && cfIsSelectBox("idKanriKubunSelector1")){
		agKanriKubunSelect1_LoadFlag = true;
		// 管理区分セレクト無効化
		agKanriKubunSelect1_DisabledFlag = $("#idKanriKubunSelector1").attr("disabled");
		$("#idKanriKubunSelector1").attr("disabled", "disabled");
		// 初期値取得
		if (agKanriKubunSelect1_InitFlag == true) { xInitVal = agKanriKubunSelect1_InitValue; }
		$("#idKanriKubunSelector1").load
			(  "../../common_t/selectbox/kanrikubun/KanriKubunSelect_ajax.asp"
			 , {  hidMode         : agKanriKubunSelect_Mode
				, hidLogonKigyoCd : agKanriKubunSelect_LogonKigyoCd
				, hidLogonId      : agKanriKubunSelect_LogonUserId
				, hidKintnDay     : agKanriKubunSelect_KitenDay
				, hidTenpoKbn     : agKanriKubunSelect_TenpoKbn
				, hidInitSelected : xInitVal
				, hidFlagNoSelect : agKanriKubunSelect1_FlagNoSelect
				, hidSelKigyoCd   : xSelKigyoCd
			   }
			 , function(text, status) {cfLoadKanriKubunSelect1_CallBack(text, status);}
			);
	}
	if(0 < $("#idKanriKubunSelector2").size() && cfIsSelectBox("idKanriKubunSelector2")){
		agKanriKubunSelect2_LoadFlag = true;
		// 管理区分セレクト無効化
		agKanriKubunSelect2_DisabledFlag = $("#idKanriKubunSelector2").attr("disabled");
		$("#idKanriKubunSelector2").attr("disabled", "disabled");
		// 初期値取得
		if (agKanriKubunSelect2_InitFlag == true) { xInitVal = agKanriKubunSelect2_InitValue; }
		$("#idKanriKubunSelector2").load
			(  "../../common_t/selectbox/kanrikubun/KanriKubunSelect_ajax.asp"
			 , {  hidMode         : agKanriKubunSelect_Mode
				, hidLogonKigyoCd : agKanriKubunSelect_LogonKigyoCd
				, hidLogonId      : agKanriKubunSelect_LogonUserId
				, hidKintnDay     : agKanriKubunSelect_KitenDay
				, hidTenpoKbn     : agKanriKubunSelect_TenpoKbn
				, hidInitSelected : xInitVal
				, hidFlagNoSelect : agKanriKubunSelect2_FlagNoSelect
				, hidSelKigyoCd   : xSelKigyoCd
			   }
			 , function(text, status) {cfLoadKanriKubunSelect2_CallBack(text, status);}
			);
	}
	if(0 < $("#idKanriKubunSelector3").size() && cfIsSelectBox("idKanriKubunSelector3")){
		agKanriKubunSelect3_LoadFlag = true;
		// 管理区分セレクト無効化
		agKanriKubunSelect3_DisabledFlag = $("#idKanriKubunSelector3").attr("disabled");
		$("#idKanriKubunSelector3").attr("disabled", "disabled");
		// 初期値取得
		if (agKanriKubunSelect3_InitFlag == true) { xInitVal = agKanriKubunSelect3_InitValue; }
		$("#idKanriKubunSelector3").load
			(  "../../common_t/selectbox/kanrikubun/KanriKubunSelect_ajax.asp"
			 , {  hidMode         : agKanriKubunSelect_Mode
				, hidLogonKigyoCd : agKanriKubunSelect_LogonKigyoCd
				, hidLogonId      : agKanriKubunSelect_LogonUserId
				, hidKintnDay     : agKanriKubunSelect_KitenDay
				, hidTenpoKbn     : agKanriKubunSelect_TenpoKbn
				, hidInitSelected : xInitVal
				, hidFlagNoSelect : agKanriKubunSelect3_FlagNoSelect
				, hidSelKigyoCd   : xSelKigyoCd
			   }
			 , function(text, status) {cfLoadKanriKubunSelect3_CallBack(text, status);}
			);
	}
}
// 管理区分セレクトの再読込み(コールバック)
function cfLoadKanriKubunSelect_CallBack(text, status) {
	if (status == "success") {
		// 管理区分セレクト無効化解除
		if (agKanriKubunSelect_DisabledFlag == false) {
			$("#idKanriKubunSelector").removeAttr("disabled");
		}
		// 管理区分セレクト変更イベント
		$("#idKanriKubunSelector").trigger("change");
		// 初期表示フラグを下ろす
		agKanriKubunSelect_InitFlag = false;
	}
	agKanriKubunSelect_LoadFlag = false;
}
// 管理区分セレクト1の再読込み(コールバック)
function cfLoadKanriKubunSelect1_CallBack(text, status) {
	if (status == "success") {
		// 管理区分セレクト無効化解除
		if (agKanriKubunSelect1_DisabledFlag == false) {
			$("#idKanriKubunSelector1").removeAttr("disabled");
		}
		// 管理区分セレクト変更イベント
		$("#idKanriKubunSelector1").trigger("change");
		// 初期表示フラグを下ろす
		agKanriKubunSelect1_InitFlag = false;
	}
	agKanriKubunSelect1_LoadFlag = false;
}
// 管理区分セレクト2の再読込み(コールバック)
function cfLoadKanriKubunSelect2_CallBack(text, status) {
	if (status == "success") {
		// 管理区分セレクト無効化解除
		if (agKanriKubunSelect2_DisabledFlag == false) {
			$("#idKanriKubunSelector2").removeAttr("disabled");
		}
		// 管理区分セレクト変更イベント
		$("#idKanriKubunSelector2").trigger("change");
		// 初期表示フラグを下ろす
		agKanriKubunSelect2_InitFlag = false;
	}
	agKanriKubunSelect2_LoadFlag = false;
}
// 管理区分セレクト3の再読込み(コールバック)
function cfLoadKanriKubunSelect3_CallBack(text, status) {
	if (status == "success") {
		// 管理区分セレクト無効化解除
		if (agKanriKubunSelect3_DisabledFlag == false) {
			$("#idKanriKubunSelector3").removeAttr("disabled");
		}
		// 管理区分セレクト変更イベント
		$("#idKanriKubunSelector3").trigger("change");
		// 初期表示フラグを下ろす
		agKanriKubunSelect3_InitFlag = false;
	}
	agKanriKubunSelect3_LoadFlag = false;
}
//-->
</script>
<%
End Sub
%>
