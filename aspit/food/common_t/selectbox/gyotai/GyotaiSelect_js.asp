<!-- Rev 11.6.20 GyotaiSelect_js.asp -->

<%
'************************************************************************
'*  モジュール名	: GyotaiSelect_js.asp
'*  機能概要		: 業態セレクト共通Javascript処理
'*  備考			: 
'*  更新履歴		: Rev 11.6.20 新規作成 By 鈴木
'************************************************************************
%>

<%
Sub csIncludeGyotaiSelectHeader()
'************************************************************************
'*  関数名		: Sub csIncludeGyotaiSelectHeader()
'*  機能概要	: 業態セレクトボックス用のHTMLヘッダ内イクルード文を作成
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 11.6.20 新規作成 By 鈴木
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

$(function(){
	
	// 指定値を取得
	if ($("#idGyotaiSelector").size() != 0) {
		if ($("#idSelect_Common_Mode").size()         != 0) {agGyotaiSelect_Mode         = $("#idSelect_Common_Mode").val();}
		if ($("#idSelect_Common_LogonKigyoCd").size() != 0) {agGyotaiSelect_LogonKigyoCd = $("#idSelect_Common_LogonKigyoCd").val();}
		if ($("#idSelect_Common_LogonUserId").size()  != 0) {agGyotaiSelect_LogonUserId  = $("#idSelect_Common_LogonUserId").val();}
		if ($("#idSelect_Common_KitenDay").size()     != 0) {agGyotaiSelect_KitenDay     = $("#idSelect_Common_KitenDay").val();}
		if ($("#idSelect_Common_TenpoKubun").size()   != 0) {agGyotaiSelect_TenpoKbn     = $("#idSelect_Common_TenpoKubun").val();}
		if ($("#idSelect_Common_FormId").size()       != 0) {agGyotaiSelect_FormId       = $("#idSelect_Common_FormId").val();}
		if ($("#idSelect_Gyotai_InitValue").size()    != 0) {agGyotaiSelect_InitValue    = $("#idSelect_Gyotai_InitValue").val();}
		if ($("#idSelect_Gyotai_FlagNoSelect").size() != 0) {agGyotaiSelect_FlagNoSelect = $("#idSelect_Gyotai_FlagNoSelect").val();}
    }
    
    // 親セレクトボックスとの連動を設定
    if (cfIsSingleSelectBox("idKigyoSelector") == true) {
		// 企業選択(シングルセレクト)が存在する場合 ⇒ 企業選択に連動
		agGyotaiSelect_CoupledFlag = true;
		$("#idKigyoSelector").change(function(){
		    cfLoadGyotaiSelect();
		})
	} else {
		// 親セレクトが存在しない場合 ⇒ 最初のみ再読込み
		cfLoadGyotaiSelect();
	}
	
	// 所属フォームリセット時処理
	if (agGyotaiSelect_FormId != "") {
		if (agGyotaiSelect_CoupledFlag == true) {
			$("#" + agGyotaiSelect_FormId).bind("reset", function() {
				agGyotaiSelect_InitFlag = true
			})
		} else {
			$("#" + agGyotaiSelect_FormId).bind("reset", function() {
				agGyotaiSelect_InitFlag = true
				cfLoadGyotaiSelect();
			})
		}
	}
    
})

// 業態セレクトの再読込み
function cfLoadGyotaiSelect() {
	
	// セレクトボックスではない場合は処理を抜ける
	if (cfIsSelectBox("idGyotaiSelector") == false) { return; }
	
	// ロード中の場合処理を抜ける
	if (agGyotaiSelect_LoadFlag == true) { return; }
	agGyotaiSelect_LoadFlag = true;
	
	// 業態セレクト無効化
	agGyotaiSelect_DisabledFlag = $("#idGyotaiSelector").attr("disabled");
	$("#idGyotaiSelector").attr("disabled", "disabled");
	
	// 選択企業CD取得
	var xSelKigyoCd = "0";
	if (($("#idKigyoSelector").size() != 0) && (cfIsMultchSelectBox("idKigyoSelector") == false)) {
		xSelKigyoCd = $("#idKigyoSelector").val();
	}
	
	// 初期値取得
	var xInitVal = "";
	if (agGyotaiSelect_InitFlag == true) { xInitVal = agGyotaiSelect_InitValue; }
	
	// Ajax処理実施
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idGyotaiSelector").load
		(  "../../common_t/selectbox/gyotai/GyotaiSelect_ajax.asp"
		 , {  hidMode         : agGyotaiSelect_Mode
		    , hidLogonKigyoCd : agGyotaiSelect_LogonKigyoCd
		    , hidLogonId      : agGyotaiSelect_LogonUserId
		    , hidKintnDay     : agGyotaiSelect_KitenDay
		    , hidTenpoKbn     : agGyotaiSelect_TenpoKbn
		    , hidInitSelected : xInitVal
		    , hidFlagNoSelect : agGyotaiSelect_FlagNoSelect
		    , hidSelKigyoCd   : xSelKigyoCd
           }
         , function(text, status) {cfLoadGyotaiSelect_CallBack(text, status);}
        );
}
// 業態セレクトの再読込み(コールバック)
function cfLoadGyotaiSelect_CallBack(text, status) {
	if (status == "success") {
		// 業態セレクト無効化解除(ロード前に有効だった場合のみ)
		if (agGyotaiSelect_DisabledFlag == false) {
			$("#idGyotaiSelector").removeAttr("disabled");
		}
		// 業態セレクト変更イベント
		$("#idGyotaiSelector").trigger("change");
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
