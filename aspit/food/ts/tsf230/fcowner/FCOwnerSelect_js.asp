<!-- FCOwnerSelect_js.asp -->

<%
'************************************************************************
'*  モジュール名	: FCOwnerSelect_js.asp
'*  機能概要		: FCｵｰﾅｰ セレクト共通Javascript処理
'*  備考			: 
'*  更新履歴		: Rev 11.10.13 新規作成 By 高木
'************************************************************************
%>

<%
Sub csIncludeFCOwnerSelectHeader()
'************************************************************************
'*  関数名		: Sub csIncludeFCOwnerSelectHeader()
'*  機能概要	: FCｵｰﾅｰ セレクトボックス用のHTMLヘッダ内イクルード文を作成
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 11.10.13 新規作成 By 高木
'************************************************************************
%>
<script type="text/javascript">
<!--

var agFCOwnerSelect_Mode         = "0";          // モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
var agFCOwnerSelect_LogonKigyoCd = "";           // ﾛｸﾞｵﾝ企業CD
var agFCOwnerSelect_LogonUserId  = "";           // ﾛｸﾞｵﾝﾕｰｻﾞID
var agFCOwnerSelect_KitenDay     = "0000/00/00"; // 基点日 ※閉店店舗も表示する場合は"0000/00/00"をセット
var agFCOwnerSelect_TenpoKbn     = "1";          // 表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
var agFCOwnerSelect_InitValue    = "0";          // 初期選択店舗ｲﾝﾃﾞｯｸｽ
var agFCOwnerSelect_FlagNoSelect = "1";          // 選択無し表示ﾌﾗｸﾞ(0:表示しない 1:表示する)
var agFCOwnerSelect_FormId       = "";           // 所属フォーム名
var agFCOwnerSelect_TenpoTankaFlg= "1";			 // 店舗単価適用ﾌﾗｸﾞ（0:適用しない、1:適用する、9:全て）

var agFCOwnerSelect_CoupledFlag  = false;        // 連動フラグ
var agFCOwnerSelect_InitFlag     = true;         // 初期表示フラグ
var agFCOwnerSelect_DisabledFlag = false;        // 不活性フラグ
var agFCOwnerSelect_LoadFlag     = false;        // ロード中フラグ

$(function(){
	
	// 指定値を取得
	if ($("#idFCOwnerSelector").size() != 0) {
		if ($("#idSelect_Common_Mode").size()			!= 0) {agFCOwnerSelect_Mode         = $("#idSelect_Common_Mode").val();}
		if ($("#idSelect_Common_LogonKigyoCd").size()	!= 0) {agFCOwnerSelect_LogonKigyoCd = $("#idSelect_Common_LogonKigyoCd").val();}
		if ($("#idSelect_Common_LogonUserId").size()	!= 0) {agFCOwnerSelect_LogonUserId  = $("#idSelect_Common_LogonUserId").val();}
		if ($("#idSelect_Common_KitenDay").size()		!= 0) {agFCOwnerSelect_KitenDay     = $("#idSelect_Common_KitenDay").val();}
		if ($("#idSelect_Common_TenpoKubun").size()		!= 0) {agFCOwnerSelect_TenpoKbn     = $("#idSelect_Common_TenpoKubun").val();}
		if ($("#idSelect_Common_FormId").size()			!= 0) {agFCOwnerSelect_FormId       = $("#idSelect_Common_FormId").val();}
		if ($("#idSelect_Common_TenpoTankaFlg").size()	!= 0) {agFCOwnerSelect_TenpoTankaFlg= $("#idSelect_Common_TenpoTankaFlg").val();}
		if ($("#idSelect_FCOwner_InitValue").size()     != 0) {agFCOwnerSelect_InitValue    = $("#idSelect_FCOwner_InitValue").val();}
		if ($("#idSelect_FCOwner_FlagNoSelect").size()  != 0) {agFCOwnerSelect_FlagNoSelect = $("#idSelect_FCOwner_FlagNoSelect").val();}
		if ($("#idSelect_FCOwner_FlagNoSelect").size()  != 0) {agFCOwnerSelect_FlagNoSelect = $("#idSelect_FCOwner_FlagNoSelect").val();}
    }
    
    // 親セレクトボックスとの連動を設定
    if (cfIsSingleSelectBox("idKigyoSelector") == true) {
		// 企業選択(シングルセレクト)が存在する場合 ⇒ 企業選択に連動
		agFCOwnerSelect_CoupledFlag = true;
		$("#idKigyoSelector").change(function(){
		    cfLoadFCOwnerSelect();
		})
	} else {
		// 親セレクトが存在しない場合 ⇒ 最初のみ再読込み
		cfLoadFCOwnerSelect();
	}
    
    // 所属フォームリセット時処理
    if (agFCOwnerSelect_FormId != "") {
		if (agFCOwnerSelect_CoupledFlag == true) {
			$("#" + agFCOwnerSelect_FormId).bind("reset", function() {
				agFCOwnerSelect_InitFlag = true
			})
		} else {
			$("#" + agFCOwnerSelect_FormId).bind("reset", function() {
				agFCOwnerSelect_InitFlag = true
				cfLoadFCOwnerSelect();
			})
		}
	}
    
})

// FCｵｰﾅｰセレクトの再読込み
function cfLoadFCOwnerSelect() {
	
	// セレクトボックスではない場合は処理を抜ける
	if (cfIsSelectBox("idFCOwnerSelector") == false) { return; }
	
	// ロード中の場合処理を抜ける
	if (agFCOwnerSelect_LoadFlag == true) { return; }
	agFCOwnerSelect_LoadFlag = true;
	
	// FCｵｰﾅｰセレクト無効化
	agFCOwnerSelect_DisabledFlag = $("#idFCOwnerSelector").prop("disabled");
	$("#idFCOwnerSelector").prop("disabled", true);
	
	// 選択企業CD取得
	var xSelKigyoCd = "0";
	if (($("#idKigyoSelector").size() != 0) && (cfIsMultchSelectBox("idKigyoSelector") == false)) {
		xSelKigyoCd = $("#idKigyoSelector").val();
	}
	
	// 初期値取得
	var xInitVal = "";
	if (agFCOwnerSelect_InitFlag == true) { xInitVal = agFCOwnerSelect_InitValue; }
	
	// Ajax処理実施
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idFCOwnerSelector").load
		(  "../../ts/tsf230/fcowner/FCOwnerSelect_ajax.asp"
		 , {  hidMode         : agFCOwnerSelect_Mode
		    , hidLogonKigyoCd : agFCOwnerSelect_LogonKigyoCd
		    , hidLogonId      : agFCOwnerSelect_LogonUserId
		    , hidKintnDay     : agFCOwnerSelect_KitenDay
		    , hidTenpoKbn     : agFCOwnerSelect_TenpoKbn
			, hidTenpoTankaFlg: agFCOwnerSelect_TenpoTankaFlg		    
		    , hidInitSelected : xInitVal
		    , hidFlagNoSelect : agFCOwnerSelect_FlagNoSelect
		    , hidSelKigyoCd   : xSelKigyoCd
           }
         , function(text, status) {cfLoadFCOwnerSelect_CallBack(text, status);}
        );
}
// FCｵｰﾅｰセレクトの再読込み(コールバック)
function cfLoadFCOwnerSelect_CallBack(text, status) {
	if (status == "success") {
		// FCｵｰﾅｰセレクト無効化解除
		if (agFCOwnerSelect_DisabledFlag == false) {
			$("#idFCOwnerSelector").prop("disabled",false);
		}
		// FCｵｰﾅｰセレクト変更イベント
		$("#idFCOwnerSelector").trigger("change");
		// 初期表示フラグを下ろす
		agFCOwnerSelect_InitFlag = false;
	}
	agFCOwnerSelect_LoadFlag = false;
}

//-->
</script>
<%
End Sub
%>
