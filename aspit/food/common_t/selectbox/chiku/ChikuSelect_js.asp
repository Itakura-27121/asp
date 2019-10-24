<!-- Rev 11.6.20 ChikuSelect_js.asp -->

<%
'************************************************************************
'*  モジュール名	: ChikuSelect_js.asp
'*  機能概要		: 地区セレクト共通Javascript処理
'*  備考			: 
'*  更新履歴		: Rev 11.6.20 新規作成 By 鈴木
'************************************************************************
%>

<%
Sub csIncludeChikuSelectHeader()
'************************************************************************
'*  関数名		: Sub csIncludeChikuSelectHeader()
'*  機能概要	: 地区セレクトボックス用のHTMLヘッダ内イクルード文を作成
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 11.6.20 新規作成 By 鈴木
'************************************************************************
%>
<script type="text/javascript">
<!--

var agChikuSelect_Mode         = "0";          // モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
var agChikuSelect_LogonKigyoCd = "";           // ﾛｸﾞｵﾝ企業CD
var agChikuSelect_LogonUserId  = "";           // ﾛｸﾞｵﾝﾕｰｻﾞID
var agChikuSelect_KitenDay     = "0000/00/00"; // 基点日 ※閉店店舗も表示する場合は"0000/00/00"をセット
var agChikuSelect_TenpoKbn     = "1";          // 表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
var agChikuSelect_InitValue    = "0";          // 初期選択店舗ｲﾝﾃﾞｯｸｽ
var agChikuSelect_FlagNoSelect = "1";          // 選択無し表示ﾌﾗｸﾞ(0:表示しない 1:表示する)
var agChikuSelect_FormId       = "";           // 所属フォーム名

var agChikuSelect_CoupledFlag  = false;        // 連動フラグ
var agChikuSelect_InitFlag     = true;         // 初期表示フラグ
var agChikuSelect_DisabledFlag = false;        // 不活性フラグ
var agChikuSelect_LoadFlag     = false;        // ロード中フラグ

$(function(){
	
	// 指定値を取得
	if ($("#idChikuSelector").size() != 0) {
		if ($("#idSelect_Common_Mode").size()         != 0) {agChikuSelect_Mode         = $("#idSelect_Common_Mode").val();}
		if ($("#idSelect_Common_LogonKigyoCd").size() != 0) {agChikuSelect_LogonKigyoCd = $("#idSelect_Common_LogonKigyoCd").val();}
		if ($("#idSelect_Common_LogonUserId").size()  != 0) {agChikuSelect_LogonUserId  = $("#idSelect_Common_LogonUserId").val();}
		if ($("#idSelect_Common_KitenDay").size()     != 0) {agChikuSelect_KitenDay     = $("#idSelect_Common_KitenDay").val();}
		if ($("#idSelect_Common_TenpoKubun").size()   != 0) {agChikuSelect_TenpoKbn     = $("#idSelect_Common_TenpoKubun").val();}
		if ($("#idSelect_Common_FormId").size()       != 0) {agChikuSelect_FormId       = $("#idSelect_Common_FormId").val();}
		if ($("#idSelect_Chiku_InitValue").size()     != 0) {agChikuSelect_InitValue    = $("#idSelect_Chiku_InitValue").val();}
		if ($("#idSelect_Chiku_FlagNoSelect").size()  != 0) {agChikuSelect_FlagNoSelect = $("#idSelect_Chiku_FlagNoSelect").val();}
    }
    
    // 親セレクトボックスとの連動を設定
    if (cfIsSingleSelectBox("idKigyoSelector") == true) {
		// 企業選択(シングルセレクト)が存在する場合 ⇒ 企業選択に連動
		agChikuSelect_CoupledFlag = true;
		$("#idKigyoSelector").change(function(){
		    cfLoadChikuSelect();
		})
	} else {
		// 親セレクトが存在しない場合 ⇒ 最初のみ再読込み
		cfLoadChikuSelect();
	}
	
    // 所属フォームリセット時処理
    if (agChikuSelect_FormId != "") {
		if (agChikuSelect_CoupledFlag == true) {
			$("#" + agChikuSelect_FormId).bind("reset", function() {
				agChikuSelect_InitFlag = true
			})
		} else {
			$("#" + agChikuSelect_FormId).bind("reset", function() {
				agChikuSelect_InitFlag = true
				cfLoadChikuSelect();
			})
		}
	}
	
})

// 地区セレクトの再読込み
function cfLoadChikuSelect() {
	
	// セレクトボックスではない場合は処理を抜ける
	if (cfIsSelectBox("idChikuSelector") == false) { return; }
	
	// ロード中の場合処理を抜ける
	if (agChikuSelect_LoadFlag == true) { return; }
	agChikuSelect_LoadFlag = true;
	
	// 地区セレクト無効化
	agChikuSelect_DisabledFlag = $("#idChikuSelector").attr("disabled");
	$("#idChikuSelector").attr("disabled", "disabled");
	
	// 選択企業CD取得
	var xSelKigyoCd = "0";
	if (($("#idKigyoSelector").size() != 0) && (cfIsMultchSelectBox("idKigyoSelector") == false)) {
		xSelKigyoCd = $("#idKigyoSelector").val();
	}
	
	// 初期値取得
	var xInitVal = "";
	if (agChikuSelect_InitFlag == true) { xInitVal = agChikuSelect_InitValue; }
	
	// Ajax処理実施
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idChikuSelector").load
		(  "../../common_t/selectbox/chiku/ChikuSelect_ajax.asp"
		 , {  hidMode         : agChikuSelect_Mode
		    , hidLogonKigyoCd : agChikuSelect_LogonKigyoCd
		    , hidLogonId      : agChikuSelect_LogonUserId
		    , hidKintnDay     : agChikuSelect_KitenDay
		    , hidTenpoKbn     : agChikuSelect_TenpoKbn
		    , hidInitSelected : xInitVal
		    , hidFlagNoSelect : agChikuSelect_FlagNoSelect
		    , hidSelKigyoCd   : xSelKigyoCd
           }
         , function(text, status) {cfLoadChikuSelect_CallBack(text, status);}
        );
}
// 地区セレクトの再読込み(コールバック)
function cfLoadChikuSelect_CallBack(text, status) {
	if (status == "success") {
		// 地区セレクト無効化解除
		if (agChikuSelect_DisabledFlag == false) {
			$("#idChikuSelector").removeAttr("disabled");
		}
		// 地区セレクト変更イベント
		$("#idChikuSelector").trigger("change");
		// 初期表示フラグを下ろす
		agChikuSelect_InitFlag = false;
	}
	agChikuSelect_LoadFlag = false;
}

//-->
</script>
<%
End Sub
%>
