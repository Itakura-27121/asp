<!-- Rev 11.6.20 MenuGroupSelect_js.asp -->

<%
'************************************************************************
'*  モジュール名	: MenuGroupSelect_js.asp
'*  機能概要		: メニューグループセレクト共通Javascript処理
'*  備考			: 
'*  更新履歴		: Rev 11.6.20 新規作成 By 鈴木
'************************************************************************
%>

<%
Sub csIncludeMenuGroupSelectHeader()
'************************************************************************
'*  関数名		: Sub csIncludeMenuGroupSelectHeader()
'*  機能概要	: メニューグループセレクトボックス用のHTMLヘッダ内イクルード文を作成
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 11.6.20 新規作成 By 鈴木
'************************************************************************
%>
<script type="text/javascript">
<!--

var agMenuGroupSelect_Mode         = "0";          // モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
var agMenuGroupSelect_LogonKigyoCd = "";           // ﾛｸﾞｵﾝ企業CD
var agMenuGroupSelect_LogonUserId  = "";           // ﾛｸﾞｵﾝﾕｰｻﾞID
var agMenuGroupSelect_KitenDay     = "0000/00/00"; // 基点日 ※閉店店舗も表示する場合は"0000/00/00"をセット
var agMenuGroupSelect_TenpoKbn     = "1";          // 表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
var agMenuGroupSelect_InitValue    = "0";          // 初期選択値(企業CD[8] + 業態CD[4] + ﾒﾆｭｰｸﾞﾙｰﾌﾟCD[4])
var agMenuGroupSelect_FlagNoSelect = "1";          // 選択無し表示ﾌﾗｸﾞ(0:表示しない 1:表示する)
var agMenuGroupSelect_FormId       = "";           // 所属フォーム名

var agMenuGroupSelect_CoupledFlag  = false;        // 連動フラグ
var agMenuGroupSelect_InitFlag     = true;         // 初期表示フラグ
var agMenuGroupSelect_DisabledFlag = false;        // 不活性フラグ
var agMenuGroupSelect_LoadFlag     = false;        // ロード中フラグ

$(function(){

	// 指定値を取得
	if ($("#idMenuGroupSelector").size() != 0) {
		if ($("#idSelect_Common_Mode").size()             != 0) {agMenuGroupSelect_Mode         = $("#idSelect_Common_Mode").val();}
		if ($("#idSelect_Common_LogonKigyoCd").size()     != 0) {agMenuGroupSelect_LogonKigyoCd = $("#idSelect_Common_LogonKigyoCd").val();}
		if ($("#idSelect_Common_LogonUserId").size()      != 0) {agMenuGroupSelect_LogonUserId  = $("#idSelect_Common_LogonUserId").val();}
		if ($("#idSelect_Common_KitenDay").size()         != 0) {agMenuGroupSelect_KitenDay     = $("#idSelect_Common_KitenDay").val();}
		if ($("#idSelect_Common_TenpoKubun").size()       != 0) {agMenuGroupSelect_TenpoKbn     = $("#idSelect_Common_TenpoKubun").val();}
		if ($("#idSelect_Common_FormId").size()           != 0) {agMenuGroupSelect_FormId       = $("#idSelect_Common_FormId").val();}
		if ($("#idSelect_MenuGroup_InitValue").size()     != 0) {agMenuGroupSelect_InitValue    = $("#idSelect_MenuGroup_InitValue").val();}
		if ($("#idSelect_MenuGroup_FlagNoSelect").size()  != 0) {agMenuGroupSelect_FlagNoSelect = $("#idSelect_MenuGroup_FlagNoSelect").val();}
    }
    
    // 親セレクトボックスとの連動を設定
    /*
    if (cfIsSingleSelectBox("idGyotaiSelector") == true) {
		// 業態選択(シングルセレクト)が存在する場合 ⇒ 業態選択に連動
		agMenuGroupSelect_CoupledFlag = true;
		$("#idGyotaiSelector").change(function(){
		    cfLoadMenuGroupSelect();
		})
    } else if (cfIsSingleSelectBox("idKigyoSelector") == true) {
    */
    if (cfIsSingleSelectBox("idKigyoSelector") == true) {
		// 企業選択(シングルセレクト)が存在する場合 ⇒ 企業選択に連動
		agMenuGroupSelect_CoupledFlag = true;
		$("#idKigyoSelector").change(function(){
		    cfLoadMenuGroupSelect();
		})
	} else {
		// 親セレクトが存在しない場合 ⇒ 最初のみ再読込み
		cfLoadMenuGroupSelect();
	}
    
    // 所属フォームリセット時処理
	if (agMenuGroupSelect_CoupledFlag == true) {
		$("#" + agMenuGroupSelect_FormId).bind("reset", function() {
			agMenuGroupSelect_InitFlag = true
		})
	} else {
		$("#" + agMenuGroupSelect_FormId).bind("reset", function() {
			agMenuGroupSelect_InitFlag = true
			cfLoadMenuGroupSelect();
		})
	}
	
})

// メニューグループセレクトの再読込み
function cfLoadMenuGroupSelect() {
	
	// セレクトボックスではない場合は処理を抜ける
	if (cfIsSelectBox("idMenuGroupSelector") == false) { return; }
	
	// ロード中の場合処理を抜ける
	if (agMenuGroupSelect_LoadFlag == true) { return; }
	agMenuGroupSelect_LoadFlag = true;
	
	// メニューグループセレクト無効化
	agMenuGroupSelect_DisabledFlag = $("#idMenuGroupSelector").attr("disabled");
	$("#idMenuGroupSelector").attr("disabled", "disabled");
	
	// 選択企業CD取得
	var xSelKigyoCd = "0";
	if (($("#idKigyoSelector").size() != 0) && (cfIsMultchSelectBox("idKigyoSelector") == false)) {
		xSelKigyoCd = $("#idKigyoSelector").val();
	}
	
	// 選択業態CD取得
	var xSelGyotaiCd = "0";
	//if (($("#idGyotaiSelector").size() != 0) && (cfIsMultchSelectBox("idGyotaiSelector") == false)) {
	//	xSelGyotaiCd = $("#idGyotaiSelector").val().slice(-4);
	//}
	
	// 初期値取得
	var xInitVal = "";
	if (agMenuGroupSelect_InitFlag == true) { xInitVal = agMenuGroupSelect_InitValue; }
	
	// Ajax処理実施
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idMenuGroupSelector").load
		(  "../../common_t/selectbox/menugroup/MenuGroupSelect_ajax.asp"
		 , {  hidMode		  : agMenuGroupSelect_Mode
		    , hidLogonKigyoCd : agMenuGroupSelect_LogonKigyoCd
		    , hidLogonId      : agMenuGroupSelect_LogonUserId
		    , hidKintnDay     : agMenuGroupSelect_KitenDay
		    , hidTenpoKbn     : agMenuGroupSelect_TenpoKbn
		    , hidInitSelected : xInitVal
		    , hidFlagNoSelect : agMenuGroupSelect_FlagNoSelect
 		    , hidSelKigyoCd   : xSelKigyoCd
 		    , hidSelGyotaiCd  : parseInt(xSelGyotaiCd)
 			}
         , function(text, status) {cfLoadMenuGroupSelect_CallBack(text, status);}
        );
}
// メニューグループセレクトの再読込み(コールバック)
function cfLoadMenuGroupSelect_CallBack(text, status) {
	if (status == "success") {
		// メニューグループセレクト無効化解除
		if (agMenuGroupSelect_DisabledFlag == false) {
			$("#idMenuGroupSelector").removeAttr("disabled");
		}
		// メニューグループ変更イベント
		$("#idMenuGroupSelector").trigger("change");
		// 初期表示フラグを下ろす
		agMenuGroupSelect_InitFlag = false;
	}
	agMenuGroupSelect_LoadFlag = false;
}

//-->
</script>
<%
End Sub
%>
