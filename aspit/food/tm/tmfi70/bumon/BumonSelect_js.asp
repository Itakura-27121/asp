<!-- Rev 11.6.20 BumonSelect_js.asp -->

<%
'************************************************************************
'*  モジュール名	: BumonSelect_js.asp
'*  機能概要		: 部門セレクト共通Javascript処理
'*  備考			: 
'*  更新履歴		: Rev 13.6.12 新規作成 by 江崎
'************************************************************************
%>

<%
Sub asIncludeBumonSelectHeader()
'************************************************************************
'*  関数名		: Sub asIncludeBumonSelectHeader()
'*  機能概要	: 部門セレクトボックス用のHTMLヘッダ内イクルード文を作成
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 13.6.12 新規作成 by 江崎
'************************************************************************
%>
<script type="text/javascript">
<!--

var agBumonSelect_Mode         = "0";          // モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
var agBumonSelect_LogonKigyoCd = "";           // ﾛｸﾞｵﾝ企業CD
var agBumonSelect_LogonUserId  = "";           // ﾛｸﾞｵﾝﾕｰｻﾞID
var agBumonSelect_KitenDay     = "0000/00/00"; // 基点日 ※閉店店舗も表示する場合は"0000/00/00"をセット
var agBumonSelect_TenpoKbn     = "1";          // 表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
var agBumonSelect_InitValue    = "0";          // 初期選択店舗ｲﾝﾃﾞｯｸｽ
var agBumonSelect_FlagNoSelect = "1";          // 選択無し表示ﾌﾗｸﾞ(0:表示しない 1:表示する)
var agBumonSelect_FormId       = "";           // 所属フォーム名

var agBumonSelect_CoupledFlag  = false;        // 連動フラグ
var agBumonSelect_InitFlag     = true;         // 初期表示フラグ
var agBumonSelect_DisabledFlag = false;        // 不活性フラグ
var agBumonSelect_LoadFlag     = false;        // ロード中フラグ

$(function(){

	// 指定値を取得
	if ($("#idBumonSelector").size() != 0) {
		if ($("#idSelect_Common_Mode").size()         != 0) {agBumonSelect_Mode         = $("#idSelect_Common_Mode").val();}
		if ($("#idSelect_Common_LogonKigyoCd").size() != 0) {agBumonSelect_LogonKigyoCd = $("#idSelect_Common_LogonKigyoCd").val();}
		if ($("#idSelect_Common_LogonUserId").size()  != 0) {agBumonSelect_LogonUserId  = $("#idSelect_Common_LogonUserId").val();}
		if ($("#idSelect_Common_KitenDay").size()     != 0) {agBumonSelect_KitenDay     = $("#idSelect_Common_KitenDay").val();}
		if ($("#idSelect_Common_TenpoKubun").size()   != 0) {agBumonSelect_TenpoKbn     = $("#idSelect_Common_TenpoKubun").val();}
		if ($("#idSelect_Common_FormId").size()       != 0) {agBumonSelect_FormId       = $("#idSelect_Common_FormId").val();}
		if ($("#idSelect_Bumon_InitValue").size()     != 0) {agBumonSelect_InitValue    = $("#idSelect_Bumon_InitValue").val();}
		if ($("#idSelect_Bumon_FlagNoSelect").size()  != 0) {agBumonSelect_FlagNoSelect = $("#idSelect_Bumon_FlagNoSelect").val();}
    }

    // 親セレクトボックスとの連動を設定
    if (cfIsSingleSelectBox("idTenpoSelector") == true) {
		// 店舗選択(シングルセレクト)が存在する場合 ⇒ 店舗選択に連動
		agBumonSelect_CoupledFlag = true;
		$("#idTenpoSelector").change(function(){
		    afLoadBumonSelect();
		})
	} else {
		// 親セレクトが存在しない場合 ⇒ 最初のみ再読込み
		afLoadBumonSelect();
	}

    // 所属フォームリセット時処理
    if (agBumonSelect_FormId != "") {
		if (agBumonSelect_CoupledFlag == true) {
			$("#" + agBumonSelect_FormId).bind("reset", function() {
				agBumonSelect_InitFlag = true
			})
		} else {
			$("#" + agBumonSelect_FormId).bind("reset", function() {
				agBumonSelect_InitFlag = true
				afLoadBumonSelect();
			})
		}
	}
    
})

// 部門セレクトの再読込み
function afLoadBumonSelect() {
	
	// セレクトボックスではない場合は処理を抜ける
	if (cfIsSelectBox("idBumonSelector") == false) { return; }
	
	// ロード中の場合処理を抜ける
	if (agBumonSelect_LoadFlag == true) { return; }
	agBumonSelect_LoadFlag = true;
	
	// 部門セレクト無効化
	agBumonSelect_DisabledFlag = $("#idBumonSelector").attr("disabled");
	$("#idBumonSelector").attr("disabled", "disabled");
	
	// 選択企業CD取得
	var xSelKigyoCd = "0";
	if (($("#idKigyoSelector").size() != 0) && (cfIsMultchSelectBox("idKigyoSelector") == false)) {
		xSelKigyoCd = $("#idKigyoSelector").val();
	}

	// 選択店舗CD取得
	var xSelTenpoCd = "0";
	if (($("#idTenpoSelector").size() != 0) && (cfIsMultchSelectBox("idTenpoSelector") == false)) {
		xSelTenpoCd = $("#idTenpoSelector").val();
	}

	// 初期値取得
	var xInitVal = "";
	if (agBumonSelect_InitFlag == true) { xInitVal = agBumonSelect_InitValue; }
	
	// Ajax処理実施
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idBumonSelector").load
		(  "../tmfi70/bumon/BumonSelect_ajax.asp"
		 , {  hidMode         : agBumonSelect_Mode
		    , hidLogonKigyoCd : agBumonSelect_LogonKigyoCd
		    , hidLogonId      : agBumonSelect_LogonUserId
		    , hidKintnDay     : agBumonSelect_KitenDay
		    , hidTenpoKbn     : agBumonSelect_TenpoKbn
		    , hidInitSelected : xInitVal
		    , hidFlagNoSelect : agBumonSelect_FlagNoSelect
		    , hidSelKigyoCd   : xSelKigyoCd
		    , hidSelTenpoCd   : xSelTenpoCd
           }
         , function(text, status) {afLoadBumonSelect_CallBack(text, status);}
        );
}
// 部門セレクトの再読込み(コールバック)
function afLoadBumonSelect_CallBack(text, status) {

	if (status == "success") {
		// 部門セレクト無効化解除
		if (agBumonSelect_DisabledFlag == false) {
			$("#idBumonSelector").removeAttr("disabled");
		}
		// 部門セレクト変更イベント
		$("#idBumonSelector").trigger("change");
		// 初期表示フラグを下ろす
		agBumonSelect_InitFlag = false;
	} else {
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#idInsertLayerMeisai").html("<textarea style='width: 500px; height:500px;'>"+text+"</textarea>");
		<%End If%>
	}
	agBumonSelect_LoadFlag = false;
}

//-->
</script>
<%
End Sub
%>
