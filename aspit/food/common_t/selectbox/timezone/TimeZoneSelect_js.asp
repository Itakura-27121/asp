<!-- Rev 11.7.13 TimezoneSelect_js.asp -->

<%
'************************************************************************
'*  モジュール名	: TimezoneSelect_js.asp
'*  機能概要		: 時間帯セレクト共通Javascript処理
'*  備考			: 
'*  更新履歴		: Rev 11.7.13 新規作成 By 池松
'************************************************************************
%>

<%
Sub csIncludeTimezoneSelectHeader()
'************************************************************************
'*  関数名		: Sub csIncludeTimezoneSelectHeader()
'*  機能概要	: 時間帯セレクトボックス用のHTMLヘッダ内イクルード文を作成
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 11.7.13 新規作成 By 池松
'************************************************************************
%>
<script type="text/javascript">
<!--

var agTimezoneSelect_Mode         = "0";          // モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
var agTimezoneSelect_LogonKigyoCd = "";           // ﾛｸﾞｵﾝ企業CD
var agTimezoneSelect_LogonUserId  = "";           // ﾛｸﾞｵﾝﾕｰｻﾞID
var agTimezoneelect_KitenDay      = "0000/00/00"; // 基点日 ※閉店店舗も表示する場合は"0000/00/00"をセット
var agTimezoneSelect_TenpoKbn     = "1";          // 表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
var agTimezoneSelect_InitValue    = "0";          // 初期選択店舗ｲﾝﾃﾞｯｸｽ
var agTimezoneSelect_FlagNoSelect = "1";          // 選択無し表示ﾌﾗｸﾞ(0:表示しない 1:表示する)
var agTimezoneSelect_FormId       = "";           // 所属フォーム名

var agTimezoneSelect_CoupledFlag  = false;        // 連動フラグ
var agTimezoneSelect_InitFlag     = true;         // 初期表示フラグ
var agTimezoneSelect_DisabledFlag = false;        // 不活性フラグ
var agTimezoneSelect_LoadFlag     = false;        // ロード中フラグ

$(function(){
	
	// 指定値を取得
	if ($("#idTimezoneSelector").size() != 0) {
		if ($("#idSelect_Common_Mode").size()         != 0) {agTimezoneSelect_Mode         = $("#idSelect_Common_Mode").val();}
		if ($("#idSelect_Common_LogonKigyoCd").size() != 0) {agTimezoneSelect_LogonKigyoCd = $("#idSelect_Common_LogonKigyoCd").val();}
		if ($("#idSelect_Common_LogonUserId").size()  != 0) {agTimezoneSelect_LogonUserId  = $("#idSelect_Common_LogonUserId").val();}
		if ($("#idSelect_Common_KitenDay").size()     != 0) {agTimezoneSelect_KitenDay     = $("#idSelect_Common_KitenDay").val();}
		if ($("#idSelect_Common_TenpoKubun").size()   != 0) {agTimezoneSelect_TenpoKbn     = $("#idSelect_Common_TenpoKubun").val();}
		if ($("#idSelect_Common_FormId").size()       != 0) {agTimezoneSelect_FormId       = $("#idSelect_Common_FormId").val();}
		if ($("#idSelect_Timezone_InitValue").size()     != 0) {agTimezoneSelect_InitValue    = $("#idSelect_Timezone_InitValue").val();}
		if ($("#idSelect_Timezone_FlagNoSelect").size()  != 0) {agTimezoneSelect_FlagNoSelect = $("#idSelect_Timezone_FlagNoSelect").val();}
    }
    
    // 親セレクトボックスとの連動を設定
    if (cfIsSingleSelectBox("idKigyoSelector") == true) {
		// 企業選択(シングルセレクト)が存在する場合 ⇒ 企業選択に連動
		agTimezoneSelect_CoupledFlag = true;
		$("#idKigyoSelector").change(function(){
		    cfLoadTimezoneSelect();
		})
	} else {
		// 親セレクトが存在しない場合 ⇒ 最初のみ再読込み
		cfLoadTimezoneSelect();
	}
	
    // 所属フォームリセット時処理
    if (agTimezoneSelect_FormId != "") {
		if (agTimezoneSelect_CoupledFlag == true) {
			$("#" + agTimezoneSelect_FormId).bind("reset", function() {
				agTimezoneSelect_InitFlag = true
			})
		} else {
			$("#" + agTimezoneSelect_FormId).bind("reset", function() {
				agTimezoneSelect_InitFlag = true
				cfLoadTimezoneSelect();
			})
		}
	}
	
})

// 時間帯セレクトの再読込み
function cfLoadTimezoneSelect() {
	
	// セレクトボックスではない場合は処理を抜ける
	if (cfIsSelectBox("idTimezoneSelector") == false) { return; }
	
	// ロード中の場合処理を抜ける
	if (agTimezoneSelect_LoadFlag == true) { return; }
	agTimezoneSelect_LoadFlag = true;
	
	// 時間帯セレクト無効化
	agTimezoneSelect_DisabledFlag = $("#idTimezoneSelector").attr("disabled");
	$("#idTimezoneSelector").attr("disabled", "disabled");
	
	// 選択企業CD取得
	var xSelKigyoCd = "0";
	if (($("#idKigyoSelector").size() != 0) && (cfIsMultchSelectBox("idKigyoSelector") == false)) {
		xSelKigyoCd = $("#idKigyoSelector").val();
	}
	
	// 初期値取得
	var xInitVal = "";
	if (agTimezoneSelect_InitFlag == true) { xInitVal = agTimezoneSelect_InitValue; }
	
	// Ajax処理実施
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idTimezoneSelector").load
		(  "../../common_t/selectbox/timezone/TimezoneSelect_ajax.asp"
		 , {  hidMode         : agTimezoneSelect_Mode
		    , hidLogonKigyoCd : agTimezoneSelect_LogonKigyoCd
		    , hidLogonId      : agTimezoneSelect_LogonUserId
		    , hidKintnDay     : agTimezoneSelect_KitenDay
		    , hidTenpoKbn     : agTimezoneSelect_TenpoKbn
		    , hidInitSelected : xInitVal
		    , hidFlagNoSelect : agTimezoneSelect_FlagNoSelect
		    , hidSelKigyoCd   : xSelKigyoCd
           }
         , function(text, status) {cfLoadTimezoneSelect_CallBack(text, status);}
        );
}
// 時間帯セレクトの再読込み(コールバック)
function cfLoadTimezoneSelect_CallBack(text, status) {
	if (status == "success") {
		// 時間帯セレクト無効化解除
		if (agTimezoneSelect_DisabledFlag == false) {
			$("#idTimezoneSelector").removeAttr("disabled");
		}
		// 時間帯セレクト変更イベント
		$("#idTimezoneSelector").trigger("change");
		// 初期表示フラグを下ろす
		agTimezoneSelect_InitFlag = false;
	}
	agTimezoneSelect_LoadFlag = false;
}

//-->
</script>
<%
End Sub
%>
