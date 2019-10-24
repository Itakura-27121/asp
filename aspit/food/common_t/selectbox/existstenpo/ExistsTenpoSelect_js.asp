<!-- Rev 11.10.14 ExistsTenpoSelect_js.asp -->

<%
'************************************************************************
'*  モジュール名	: ExistsTenpoSelect_js.asp
'*  機能概要		: 店舗セレクト共通Javascript処理
'*  備考			: 
'*  更新履歴		: Rev 13.3.19 新規作成 by tamura
'************************************************************************
%>

<%
Sub csIncludeExistsTenpoSelectHeader()
'************************************************************************
'*  関数名		: Sub csIncludeExistsTenpoSelectHeader()
'*  機能概要	: 店舗セレクトボックス用のHTMLヘッダ内イクルード文を作成
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 13.3.19 新規作成 by tamura
'************************************************************************
%>
<script type="text/javascript" src="../../common_t/selectbox/existstenpo/ExistsTenpo.js"></script>
<script type="text/javascript">
<!--

var agExistsTenpoSelect_Mode         = "0";          // モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
var agExistsTenpoSelect_LogonKigyoCd = "";           // ﾛｸﾞｵﾝ企業CD
var agExistsTenpoSelect_LogonUserId  = "";           // ﾛｸﾞｵﾝﾕｰｻﾞID
var agExistsTenpoSelect_KitenDay     = "0000/00/00"; // 基点日 ※閉店店舗も表示する場合は"0000/00/00"をセット
var agExistsTenpoSelect_TenpoKbn     = "1";          // 表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
var agExistsTenpoSelect_InitValue    = "0";          // 初期選択値(店舗インデックス)
var agExistsTenpoSelect_FlagNoSelect = "1";          // 選択無し表示ﾌﾗｸﾞ(0:表示しない 1:表示する)
var agExistsTenpoSelect_FormId       = "";           // 所属フォーム名

var agFCOwnerSelect_TenpoTankaFlg= "";				// 店舗単価適用ﾌﾗｸﾞ（0:適用しない、1:適用する、9:全て）
var agExistsTenpoSelect_ExistsTable       = "";     // exists条件テーブル
var agExistsTenpoSelect_ExistsJoinSu       = "";     // exists条件join数(1：企業CD、2:企業CD,店舗CD)

var agExistsTenpoSelect_CoupledFlag  = false;        // 連動フラグ
var agExistsTenpoSelect_InitFlag     = true;         // 初期表示フラグ
var agExistsTenpoSelect_DisabledFlag = false;        // 不活性フラグ
var agExistsTenpoSelect_LoadFlag     = false;        // ロード中フラグ

$(function(){
	
	// 指定値を取得
	if ($("#idExistsTenpoSelector").size() != 0) {
		if ($("#idSelect_Common_Mode").size()         != 0) {agExistsTenpoSelect_Mode         = $("#idSelect_Common_Mode").val();}
		if ($("#idSelect_Common_LogonKigyoCd").size() != 0) {agExistsTenpoSelect_LogonKigyoCd = $("#idSelect_Common_LogonKigyoCd").val();}
		if ($("#idSelect_Common_LogonUserId").size()  != 0) {agExistsTenpoSelect_LogonUserId  = $("#idSelect_Common_LogonUserId").val();}
		if ($("#idSelect_Common_KitenDay").size()     != 0) {agExistsTenpoSelect_KitenDay     = $("#idSelect_Common_KitenDay").val();}
		if ($("#idSelect_Common_TenpoKubun").size()   != 0) {agExistsTenpoSelect_TenpoKbn     = $("#idSelect_Common_TenpoKubun").val();}
		if ($("#idSelect_Common_FormId").size()       != 0) {agExistsTenpoSelect_FormId       = $("#idSelect_Common_FormId").val();}
		if ($("#idSelect_ExistsTenpo_InitValue").size()     != 0) {agExistsTenpoSelect_InitValue    = $("#idSelect_ExistsTenpo_InitValue").val();}
		if ($("#idSelect_ExistsTenpo_FlagNoSelect").size()  != 0) {agExistsTenpoSelect_FlagNoSelect = $("#idSelect_ExistsTenpo_FlagNoSelect").val();}
		if ($("#idSelect_Common_TenpoTankaFlg").size()	!= 0) {agFCOwnerSelect_TenpoTankaFlg= $("#idSelect_Common_TenpoTankaFlg").val();}
		if ($("#idSelect_Common_ExistsTable").size() != 0) {agExistsTenpoSelect_ExistsTable = $("#idSelect_Common_ExistsTable").val();}
		if ($("#idSelect_Common_ExistsTenpoJoinSu").size() != 0) {agExistsTenpoSelect_ExistsJoinSu = $("#idSelect_Common_ExistsTenpoJoinSu").val();}
		
    }
    
    // 親セレクトボックスとの連動を設定
    if (cfIsSingleSelectBox("idExistsKigyoSelector") == true) {
		// 企業選択(シングルセレクト)が存在する場合 ⇒ 企業選択に連動
		agExistsTenpoSelect_CoupledFlag = true;
		$("#idExistsKigyoSelector").change(function(){
		    cfLoadExistsTenpoSelect();
		})
	} else {
		// 親セレクトが存在しない場合 ⇒ 最初のみ再読込み
		cfLoadExistsTenpoSelect();
	}
    
    // 所属フォームリセット時処理
    if (agExistsTenpoSelect_FormId != "") {
		if (agExistsTenpoSelect_CoupledFlag == true) {
			$("#" + agExistsTenpoSelect_FormId).bind("reset", function() {
				agExistsTenpoSelect_InitFlag = true
			})
		} else {
			$("#" + agExistsTenpoSelect_FormId).bind("reset", function() {
				agExistsTenpoSelect_InitFlag = true
				cfLoadExistsTenpoSelect();
			})
		}
	}
    
})

// 店舗セレクトの再読込み
function cfLoadExistsTenpoSelect() {
	
	// セレクトボックスではない場合は処理を抜ける
	if (cfIsSelectBox("idExistsTenpoSelector") == false) { return; }
	
	// ロード中の場合処理を抜ける
	if (agExistsTenpoSelect_LoadFlag == true) { return; }
	agExistsTenpoSelect_LoadFlag = true;
	
	// 店舗セレクト無効化
	agExistsTenpoSelect_DisabledFlag = $("#idExistsTenpoSelector").attr("disabled");
	$("#idExistsTenpoSelector").attr("disabled", "disabled");
	
	// 選択企業CD取得
	var xSelKigyoCd = "0";
	if (($("#idExistsKigyoSelector").size() != 0) && (cfIsMultchSelectBox("idExistsKigyoSelector") == false)) {
		xSelKigyoCd = $("#idExistsKigyoSelector").val();
	}
	
	// 初期値取得
	var xInitVal = "";
	if (agExistsTenpoSelect_InitFlag == true) { xInitVal = agExistsTenpoSelect_InitValue; }
	
	// Ajax処理実施
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idExistsTenpoSelector").load
		(  "../../common_t/selectbox/existstenpo/ExistsTenpoSelect_ajax.asp"
		 , {  hidMode         : agExistsTenpoSelect_Mode
		    , hidLogonKigyoCd : agExistsTenpoSelect_LogonKigyoCd
		    , hidLogonId      : agExistsTenpoSelect_LogonUserId
		    , hidKintnDay     : agExistsTenpoSelect_KitenDay
		    , hidTenpoKbn     : agExistsTenpoSelect_TenpoKbn
		    , hidInitSelected : xInitVal
		    , hidFlagNoSelect : agExistsTenpoSelect_FlagNoSelect
		    , hidSelKigyoCd   : xSelKigyoCd
		    
			, hidTenpoTankaFlg : agFCOwnerSelect_TenpoTankaFlg		    
		    , ExistsTable      : cfExistsTenpoSearch_EscapeSJIS(agExistsTenpoSelect_ExistsTable) + ""
		    , ExistsJoinSu   : agExistsTenpoSelect_ExistsJoinSu
           }
         , function(text, status) {cfLoadExistsTenpoSelect_CallBack(text, status);}
        );
}
// 店舗セレクトの再読込み(コールバック)
function cfLoadExistsTenpoSelect_CallBack(text, status) {
	if (status == "success") {
		// 店舗セレクト無効化解除
		if (agExistsTenpoSelect_DisabledFlag == false) {
			$("#idExistsTenpoSelector").removeAttr("disabled");
		}
		// 店舗セレクト変更イベント
		$("#idExistsTenpoSelector").trigger("change");
		// 初期表示フラグを下ろす
		agExistsTenpoSelect_InitFlag = false;
	}
	agExistsTenpoSelect_LoadFlag = false;
}

//-->
</script>
<%
End Sub
%>
