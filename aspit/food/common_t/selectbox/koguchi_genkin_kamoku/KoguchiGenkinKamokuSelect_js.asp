<!-- Rev 12.12.19 KoguchiGenkinKamokuSelect_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: KoguchiGenkinKamokuSelect_js.asp
'*	機能概要		: 小口現金科目セレクト共通Javascript処理
'*	備考			: 
'*	更新履歴		: Rev 12.12.19 No.12_029 [標準対応] 小口現金管理 by 吉村
'************************************************************************


Sub csIncludeKoguchiGenkinKamokuSelectHeader()
'************************************************************************
'*	関数名			: Sub csIncludeKoguchiGenkinKamokuSelectHeader
'*	機能概要		: 小口現金科目セレクトボックス用のHTMLヘッダ内インクルード文を作成
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 12.12.19 No.12_029 [標準対応] 小口現金管理 by 吉村
'************************************************************************
%>
<script type="text/javascript">
<!--

var agKoguchiGenkinKamokuSelect_Mode         = "0";          // モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
var agKoguchiGenkinKamokuSelect_LogonKigyoCd = "";           // ﾛｸﾞｵﾝ企業CD
var agKoguchiGenkinKamokuSelect_LogonUserId  = "";           // ﾛｸﾞｵﾝﾕｰｻﾞID
var agKoguchiGenkinKamokuSelect_KitenDay     = "0000/00/00"; // 基点日 ※閉店店舗も表示する場合は"0000/00/00"をセット
var agKoguchiGenkinKamokuSelect_TenpoKbn     = "1";          // 表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
var agKoguchiGenkinKamokuSelect_InitValue    = "0";          // 初期選択店舗ｲﾝﾃﾞｯｸｽ
var agKoguchiGenkinKamokuSelect_FlagNoSelect = "1";          // 選択無し表示ﾌﾗｸﾞ(0:表示しない 1:表示する)
var agKoguchiGenkinKamokuSelect_FormId       = "";           // 所属フォーム名

var agKoguchiGenkinKamokuSelect_CoupledFlag  = false;        // 連動フラグ
var agKoguchiGenkinKamokuSelect_InitFlag     = true;         // 初期表示フラグ
var agKoguchiGenkinKamokuSelect_DisabledFlag = false;        // 不活性フラグ
var agKoguchiGenkinKamokuSelect_LoadFlag     = false;        // ロード中フラグ

$(function(){

	// 指定値を取得
	if ($("#idKoguchiGenkinKamokuSelector").size() != 0) {
		if ($("#idSelect_Common_Mode").size()         != 0) {agKoguchiGenkinKamokuSelect_Mode         = $("#idSelect_Common_Mode").val();}
		if ($("#idSelect_Common_LogonKigyoCd").size() != 0) {agKoguchiGenkinKamokuSelect_LogonKigyoCd = $("#idSelect_Common_LogonKigyoCd").val();}
		if ($("#idSelect_Common_LogonUserId").size()  != 0) {agKoguchiGenkinKamokuSelect_LogonUserId  = $("#idSelect_Common_LogonUserId").val();}
		if ($("#idSelect_Common_KitenDay").size()     != 0) {agKoguchiGenkinKamokuSelect_KitenDay     = $("#idSelect_Common_KitenDay").val();}
		if ($("#idSelect_Common_TenpoKubun").size()   != 0) {agKoguchiGenkinKamokuSelect_TenpoKbn     = $("#idSelect_Common_TenpoKubun").val();}
		if ($("#idSelect_Common_FormId").size()       != 0) {agKoguchiGenkinKamokuSelect_FormId       = $("#idSelect_Common_FormId").val();}
		if ($("#idSelect_KoguchiGenkinKamoku_InitValue").size()     != 0) {agKoguchiGenkinKamokuSelect_InitValue     = $("#idSelect_KoguchiGenkinKamoku_InitValue").val();}
		if ($("#idSelect_KoguchiGenkinKamoku_FlagNoSelect").size()  != 0) {agKoguchiGenkinKamokuSelect_FlagNoSelect  = $("#idSelect_KoguchiGenkinKamoku_FlagNoSelect").val();}
    }
    
    // 親セレクトボックスとの連動を設定
    if (cfIsSingleSelectBox("idKigyoSelector") == true) {
		// 企業選択(シングルセレクト)が存在する場合 ⇒ 企業選択に連動
		agKoguchiGenkinKamokuSelect_CoupledFlag = true;
		$("#idKigyoSelector").change(function(){
		    cfLoadKoguchiGenkinKamokuSelect();
		})
	} else {
		// 親セレクトが存在しない場合 ⇒ 最初のみ再読込み
		cfLoadKoguchiGenkinKamokuSelect();
	}
    
    // 所属フォームリセット時処理
    if (agKoguchiGenkinKamokuSelect_FormId != "") {
		if (agKoguchiGenkinKamokuSelect_CoupledFlag == true) {
			$("#" + agKoguchiGenkinKamokuSelect_FormId).bind("reset", function() {
				agKoguchiGenkinKamokuSelect_InitFlag = true
			})
		} else {
			$("#" + agKoguchiGenkinKamokuSelect_FormId).bind("reset", function() {
				agKoguchiGenkinKamokuSelect_InitFlag = true
				cfLoadKoguchiGenkinKamokuSelect();
			})
		}
	}
    
})

// 小口現金科目セレクトの再読込み
function cfLoadKoguchiGenkinKamokuSelect() {
	
	// セレクトボックスではない場合は処理を抜ける
	if (cfIsSelectBox("idKoguchiGenkinKamokuSelector") == false) { return; }
	
	// ロード中の場合処理を抜ける
	if (agKoguchiGenkinKamokuSelect_LoadFlag == true) { return; }
	agKoguchiGenkinKamokuSelect_LoadFlag = true;
	
	// 小口現金科目セレクト無効化
	agKoguchiGenkinKamokuSelect_DisabledFlag = $("#idKoguchiGenkinKamokuSelector").attr("disabled");
	$("#idKoguchiGenkinKamokuSelector").attr("disabled", "disabled");
	
	// 選択企業CD取得
	var xSelKigyoCd = "0";
	if (($("#idKigyoSelector").size() != 0) && (cfIsMultchSelectBox("idKigyoSelector") == false)) {
		xSelKigyoCd = $("#idKigyoSelector").val();
	}
	
	// 初期値取得
	var xInitVal = "";
	if (agKoguchiGenkinKamokuSelect_InitFlag == true) { xInitVal = agKoguchiGenkinKamokuSelect_InitValue; }
	
	// Ajax処理実施
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idKoguchiGenkinKamokuSelector").load
		(  "../../common_t/selectbox/koguchi_genkin_kamoku/KoguchiGenkinKamokuSelect_ajax.asp"
		 , {  hidMode         : agKoguchiGenkinKamokuSelect_Mode
			, hidLogonKigyoCd : agKoguchiGenkinKamokuSelect_LogonKigyoCd
			, hidLogonId      : agKoguchiGenkinKamokuSelect_LogonUserId
			, hidKintnDay     : agKoguchiGenkinKamokuSelect_KitenDay
			, hidTenpoKbn     : agKoguchiGenkinKamokuSelect_TenpoKbn
			, hidInitSelected : xInitVal
			, hidFlagNoSelect : agKoguchiGenkinKamokuSelect_FlagNoSelect
			, hidSelKigyoCd   : xSelKigyoCd
		   }
		 , function(text, status) {cfLoadKoguchiGenkinKamokuSelect_CallBack(text, status);}
		);
}
// 小口現金科目セレクトの再読込み(コールバック)
function cfLoadKoguchiGenkinKamokuSelect_CallBack(text, status) {
	<%'Ajax用ｾｯｼｮﾝﾁｪｯｸ関数%>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	if (status == "success") {
		// 小口現金科目セレクト無効化解除
		if (agKoguchiGenkinKamokuSelect_DisabledFlag == false) {
			$("#idKoguchiGenkinKamokuSelector").removeAttr("disabled");
		}
		// 小口現金科目セレクト変更イベント
		$("#idKoguchiGenkinKamokuSelector").trigger("change");
		// 初期表示フラグを下ろす
		agKoguchiGenkinKamokuSelect_InitFlag = false;
	}
	agKoguchiGenkinKamokuSelect_LoadFlag = false;
}
//-->
</script>
<%
End Sub
%>
