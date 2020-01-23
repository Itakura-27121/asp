<!-- Rev 20.1.20 TenpoSelect_js.asp -->

<%
'************************************************************************
'*  モジュール名	: TenpoSelect_js.asp
'*  機能概要		: 店舗セレクト共通Javascript処理
'*  備考			: 
'*  更新履歴		: Rev 11.6.20 新規作成 By 鈴木
'*                  : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'************************************************************************
%>

<%
Sub csIncludeTenpoSelectHeader()
'************************************************************************
'*  関数名		: Sub csIncludeTenpoSelectHeader()
'*  機能概要	: 店舗セレクトボックス用のHTMLヘッダ内イクルード文を作成
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 11.6.20 新規作成 By 鈴木
'*				: Rev 11.10.14 FC区分(店舗単価適用)の判断を追加 by 高木
'*              : Rev 18.8.21 選択無し項目のラベル区分の判断を追加 by 川村
'*              : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'************************************************************************
%>
<script type="text/javascript">
<!--

var agTenpoSelect_Mode              = "0";          // モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
var agTenpoSelect_LogonKigyoCd      = "";           // ﾛｸﾞｵﾝ企業CD
var agTenpoSelect_LogonUserId       = "";           // ﾛｸﾞｵﾝﾕｰｻﾞID
var agTenpoSelect_KitenDay          = "0000/00/00"; // 基点日 ※閉店店舗も表示する場合は"0000/00/00"をセット
var agTenpoSelect_TenpoKbn          = "1";          // 表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
var agTenpoSelect_InitValue         = "0";          // 初期選択値(店舗インデックス)
var agTenpoSelect_FlagNoSelect      = "1";          // 選択無し表示ﾌﾗｸﾞ(0:表示しない 1:表示する)
var agTenpoSelect_NoSelectLabelType = "0";          // 選択無し項目のラベル区分
var agTenpoSelect_FormId            = "";           // 所属フォーム名

var agFCOwnerSelect_TenpoTankaFlg= "";		   // 店舗単価適用ﾌﾗｸﾞ（0:適用しない、1:適用する、9:全て）

var agTenpoSelect_CoupledFlag  = false;        // 連動フラグ
var agTenpoSelect_InitFlag     = true;         // 初期表示フラグ
var agTenpoSelect_DisabledFlag = false;        // 不活性フラグ
var agTenpoSelect_LoadFlag     = false;        // ロード中フラグ

$(function(){
	
	// 指定値を取得
	if ($("#idTenpoSelector").size() != 0) {
		if ($("#idSelect_Common_Mode").size()              != 0) {agTenpoSelect_Mode               = $("#idSelect_Common_Mode").val();}
		if ($("#idSelect_Common_LogonKigyoCd").size()      != 0) {agTenpoSelect_LogonKigyoCd       = $("#idSelect_Common_LogonKigyoCd").val();}
		if ($("#idSelect_Common_LogonUserId").size()       != 0) {agTenpoSelect_LogonUserId        = $("#idSelect_Common_LogonUserId").val();}
		if ($("#idSelect_Common_KitenDay").size()          != 0) {agTenpoSelect_KitenDay           = $("#idSelect_Common_KitenDay").val();}
		if ($("#idSelect_Common_TenpoKubun").size()        != 0) {agTenpoSelect_TenpoKbn           = $("#idSelect_Common_TenpoKubun").val();}
		if ($("#idSelect_Common_FormId").size()            != 0) {agTenpoSelect_FormId             = $("#idSelect_Common_FormId").val();}
		if ($("#idSelect_Tenpo_InitValue").size()          != 0) {agTenpoSelect_InitValue          = $("#idSelect_Tenpo_InitValue").val();}
		if ($("#idSelect_Tenpo_FlagNoSelect").size()       != 0) {agTenpoSelect_FlagNoSelect       = $("#idSelect_Tenpo_FlagNoSelect").val();}
		if ($("#idSelect_Tenpo_NoSelectLabelType").size()  != 0) {agTenpoSelect_NoSelectLabelType = $("#idSelect_Tenpo_NoSelectLabelType").val(); }

		if ($("#idSelect_Common_TenpoTankaFlg").size()	!= 0) {agFCOwnerSelect_TenpoTankaFlg= $("#idSelect_Common_TenpoTankaFlg").val();}
    }
    
    // 親セレクトボックスとの連動を設定
    if (cfIsSingleSelectBox("idKigyoSelector") == true) {
		// 企業選択(シングルセレクト)が存在する場合 ⇒ 企業選択に連動
		agTenpoSelect_CoupledFlag = true;
		$("#idKigyoSelector").change(function(){
		    cfLoadTenpoSelect();
		})
	} else {
		// 親セレクトが存在しない場合 ⇒ 最初のみ再読込み
		cfLoadTenpoSelect();
	}
    
    // 所属フォームリセット時処理
    if (agTenpoSelect_FormId != "") {
		if (agTenpoSelect_CoupledFlag == true) {
			$("#" + agTenpoSelect_FormId).bind("reset", function() {
				agTenpoSelect_InitFlag = true
			})
		} else {
			$("#" + agTenpoSelect_FormId).bind("reset", function() {
				agTenpoSelect_InitFlag = true
				cfLoadTenpoSelect();
			})
		}
	}
    
})

// 店舗セレクトの再読込み
function cfLoadTenpoSelect() {
	
	// セレクトボックスではない場合は処理を抜ける
	if (cfIsSelectBox("idTenpoSelector") == false) { return; }
	
	// ロード中の場合処理を抜ける
	if (agTenpoSelect_LoadFlag == true) { return; }
	agTenpoSelect_LoadFlag = true;
	
	// 店舗セレクト無効化
	agTenpoSelect_DisabledFlag = $("#idTenpoSelector").prop("disabled");
	$("#idTenpoSelector").prop("disabled", true);
	
	// 選択企業CD取得
	var xSelKigyoCd = "0";
	if (($("#idKigyoSelector").size() != 0) && (cfIsMultchSelectBox("idKigyoSelector") == false)) {
		xSelKigyoCd = $("#idKigyoSelector").val();
	}
	
	// 初期値取得
	var xInitVal = "";
	if (agTenpoSelect_InitFlag == true) { xInitVal = agTenpoSelect_InitValue; }
	
	// Ajax処理実施
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idTenpoSelector").load
		(  "../../common_t/selectbox/tenpo/TenpoSelect_ajax.asp"
		 , {  hidMode              : agTenpoSelect_Mode
		    , hidLogonKigyoCd      : agTenpoSelect_LogonKigyoCd
		    , hidLogonId           : agTenpoSelect_LogonUserId
		    , hidKintnDay          : agTenpoSelect_KitenDay
		    , hidTenpoKbn          : agTenpoSelect_TenpoKbn
		    , hidInitSelected      : xInitVal
		    , hidFlagNoSelect      : agTenpoSelect_FlagNoSelect
            , hidNoSelectLabelType : agTenpoSelect_NoSelectLabelType
		    , hidSelKigyoCd        : xSelKigyoCd
		    
			, hidTenpoTankaFlg : agFCOwnerSelect_TenpoTankaFlg
           }
         , function(text, status) {cfLoadTenpoSelect_CallBack(text, status);}
        );
}
// 店舗セレクトの再読込み(コールバック)
function cfLoadTenpoSelect_CallBack(text, status) {
	if (status == "success") {
		// 店舗セレクト無効化解除
		if (agTenpoSelect_DisabledFlag == false) {
		    $("#idTenpoSelector").prop("disabled", false);
		}
		// 店舗セレクト変更イベント
		$("#idTenpoSelector").trigger("change");
		// 初期表示フラグを下ろす
		agTenpoSelect_InitFlag = false;
	}
	agTenpoSelect_LoadFlag = false;
}

//-->
</script>
<%
End Sub
%>
