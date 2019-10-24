<!-- Rev 11.11.22 S_TenpoSelect_js.asp -->
<%
'************************************************************************
'*  モジュール名　: S_TenpoSelect_js.asp
'*  機能概要　　　: 店舗セレクト共通Javascript処理
'*  備考　　　　　: 仕入先ﾛｸﾞｲﾝ時使用
'*  更新履歴　　　: Rev 11.11.22 新規作成 by 神田
'************************************************************************
%>

<%
Sub csIncludeSTenpoSelectHeader()
'************************************************************************
'*  関数名　　: Sub csIncludeSTenpoSelectHeader()
'*  機能概要　: 店舗セレクトボックス用のHTMLヘッダ内イクルード文を作成
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 11.11.22 新規作成 by 神田
'************************************************************************
%>
<script type="text/javascript">
<!--

var agSTenpoSelect_Mode          = "0";		// モード(0:M_企業仕入先から取得 1:M_仕入先営業所設定から取得)
var agSTenpoSelect_LogonShiireCd = "";		// ﾛｸﾞｵﾝ仕入先CD
var agSTenpoSelect_LogonEigyoCd  = "";		// ﾛｸﾞｵﾝ営業所CD
var agSTenpoSelect_InitValue     = "0";		// 初期選択値(企業CD[8])
var agSTenpoSelect_FlagNoSelect  = "1";		// 選択無し表示ﾌﾗｸﾞ(0:表示しない 1:表示する)
var agSTenpoSelect_FormId        = "";		// 所属フォーム名

var agSTenpoSelect_CoupledFlag   = false;	// 連動フラグ
var agSTenpoSelect_InitFlag      = true;	// 初期表示フラグ
var agSTenpoSelect_DisabledFlag  = false;	// 不活性フラグ
var agSTenpoSelect_LoadFlag      = false;	// ロード中フラグ

$(function(){

	// 指定値を取得
	if ($("#idSTenpoSelector").size() != 0) {
		if ($("#idSelect_Common_Mode").size()         != 0) {agSTenpoSelect_Mode          = $("#idSelect_Common_Mode").val();}
		if ($("#idSelect_Common_LogonShiireCd").size()!= 0) {agSTenpoSelect_LogonShiireCd = $("#idSelect_Common_LogonShiireCd").val();}
		if ($("#idSelect_Common_LogonEigyoCd").size() != 0) {agSTenpoSelect_LogonEigyoCd  = $("#idSelect_Common_LogonEigyoCd").val();}
		if ($("#idSelect_Common_FormId").size()       != 0) {agSTenpoSelect_FormId        = $("#idSelect_Common_FormId").val();}
		if ($("#idSelect_STenpo_InitValue").size()    != 0) {agSTenpoSelect_InitValue     = $("#idSelect_STenpo_InitValue").val();}
		if ($("#idSelect_STenpo_FlagNoSelect").size() != 0) {agSTenpoSelect_FlagNoSelect  = $("#idSelect_STenpo_FlagNoSelect").val();}
    }

    // 親セレクトボックスとの連動を設定
    if (cfIsSingleSelectBox("idSKigyoSelector") == true) {
		// 企業選択(シングルセレクト)が存在する場合 ⇒ 企業選択に連動
		agSTenpoSelect_CoupledFlag = true;
		$("#idSKigyoSelector").change(function(){
		    cfLoadSTenpoSelect();
		})
	} else {
		// 親セレクトが存在しない場合 ⇒ 最初のみ再読込み
		cfLoadSTenpoSelect();
	}

	// 所属フォームリセット時処理
	if (agSTenpoSelect_FormId != "") {
		if (agSTenpoSelect_CoupledFlag == true) {
			$("#" + agSTenpoSelect_FormId).bind("reset", function() {
				agSTenpoSelect_InitFlag = true
			})
		} else {
			$("#" + agSTenpoSelect_FormId).bind("reset", function() {
				agSTenpoSelect_InitFlag = true
				cfLoadSTenpoSelect();
			})
		}
	}
    
})

// 店舗セレクトの再読込み
function cfLoadSTenpoSelect() {
	
	// セレクトボックスではない場合は処理を抜ける
	if (cfIsSelectBox("idSTenpoSelector") == false) { return; }
	
	// ロード中の場合処理を抜ける
	if (agSTenpoSelect_LoadFlag == true) { return; }
	agSTenpoSelect_LoadFlag = true;
	
	// 店舗セレクト無効化
	agSTenpoSelect_DisabledFlag = $("#idSTenpoSelector").attr("disabled");
	$("#idSTenpoSelector").attr("disabled", "disabled");

	// 選択企業CD取得
	var xSelKigyoCd = "0";
	if (($("#idSKigyoSelector").size() != 0) && (cfIsMultchSelectBox("idSKigyoSelector") == false)) {
		xSelKigyoCd = $("#idSKigyoSelector").val();
	}

	// 初期値取得
	var xInitVal = "";
	if (agSTenpoSelect_InitFlag == true) { xInitVal = agSTenpoSelect_InitValue; }
	
	// Ajax処理実施
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idSTenpoSelector").load
		(  "../../common_t/selectbox/s_tenpo/S_TenpoSelect_ajax.asp"
		 , {  hidMode          : agSTenpoSelect_Mode
		    , hidLogonShiireCd : agSTenpoSelect_LogonShiireCd
		    , hidLogonEigyoCd  : agSTenpoSelect_LogonEigyoCd
		    , hidSelKigyoCd    : xSelKigyoCd
		    , hidInitSelected  : xInitVal
		    , hidFlagNoSelect  : agSTenpoSelect_FlagNoSelect
           }
         , function(text, status) {cfLoadSTenpoSelect_CallBack(text, status);}
        );
}
// 店舗セレクトの再読込み(コールバック)
function cfLoadSTenpoSelect_CallBack(text, status) {
	if (status == "success") {
		// 店舗セレクト無効化解除(ロード前に有効だった場合のみ)
		if (agSTenpoSelect_DisabledFlag == false) {
			$("#idSTenpoSelector").removeAttr("disabled");
		}
		// 店舗セレクト変更イベント
		$("#idSTenpoSelector").trigger("change");
		// 初期表示フラグを下ろす
		agSTenpoSelect_InitFlag = false;
	}
	agSTenpoSelect_LoadFlag = false;
}

//-->
</script>
<%
End Sub
%>
