<!-- Rev 18.8.21 KigyoSelect_js.asp -->

<%
'************************************************************************
'*  モジュール名	: KigyoSelect_js.asp
'*  機能概要		: 企業セレクト共通Javascript処理
'*  備考			: 
'*  更新履歴		: Rev 11.6.20 新規作成 By 鈴木
'************************************************************************
%>

<%
Sub csIncludeKigyoSelectHeader()
'************************************************************************
'*  関数名		: Sub csIncludeKigyoSelectHeader()
'*  機能概要	: 企業セレクトボックス用のHTMLヘッダ内イクルード文を作成
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 11.6.20 新規作成 By 鈴木
'*              : Rev 18.8.21 選択無し項目のラベル区分の判断を追加 by 川村
'************************************************************************
%>
<script type="text/javascript">
<!--

var agKigyoSelect_Mode              = "0";          // モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
var agKigyoSelect_LogonKigyoCd      = "";           // ﾛｸﾞｵﾝ企業CD
var agKigyoSelect_LogonUserId       = "";           // ﾛｸﾞｵﾝﾕｰｻﾞID
var agKigyoSelect_KitenDay          = "0000/00/00"; // 基点日 ※閉店店舗も表示する場合は"0000/00/00"をセット
var agKigyoSelect_TenpoKbn          = "1";          // 表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
var agKigyoSelect_InitKigyoCd       = "0";          // 初期選択企業CD
var agKigyoSelect_FlagNoSelect      = "1";          // 選択無し表示ﾌﾗｸﾞ(0:表示しない 1:表示する)
var agKigyoSelect_NoSelectLabelType = "0";          // 選択無し項目のラベル区分
var agKigyoSelect_FormId            = "";           // 所属フォーム名

var agKigyoSelect_DisabledFlag = false;        // 不活性フラグ
var agKigyoSelect_LoadFlag     = false;        // ロード中フラグ

$(function(){
	
	// 指定値を取得
	if ($("#idKigyoSelector").size() != 0) {
		if ($("#idSelect_Common_Mode").size()             != 0) {agKigyoSelect_Mode              = $("#idSelect_Common_Mode").val();}
		if ($("#idSelect_Common_LogonKigyoCd").size()     != 0) {agKigyoSelect_LogonKigyoCd      = $("#idSelect_Common_LogonKigyoCd").val();}
		if ($("#idSelect_Common_LogonUserId").size()      != 0) {agKigyoSelect_LogonUserId       = $("#idSelect_Common_LogonUserId").val();}
		if ($("#idSelect_Common_KitenDay").size()         != 0) {agKigyoSelect_KitenDay          = $("#idSelect_Common_KitenDay").val();}
		if ($("#idSelect_Common_TenpoKubun").size()       != 0) {agKigyoSelect_TenpoKbn          = $("#idSelect_Common_TenpoKubun").val();}
		if ($("#idSelect_Common_FormId").size()           != 0) {agKigyoSelect_FormId            = $("#idSelect_Common_FormId").val();}
		if ($("#idSelect_Kigyo_InitValue").size()         != 0) {agKigyoSelect_InitKigyoCd       = $("#idSelect_Kigyo_InitValue").val();}
		if ($("#idSelect_Kigyo_FlagNoSelect").size()      != 0) {agKigyoSelect_FlagNoSelect      = $("#idSelect_Kigyo_FlagNoSelect").val(); }
		if ($("#idSelect_Kigyo_NoSelectLabelType").size() != 0) {agKigyoSelect_NoSelectLabelType = $("#idSelect_Kigyo_NoSelectLabelType").val(); }
	}
	
	// 企業セレクトの読込み処理実行
	cfLoadKigyoSelect();
	
	// 企業セレクトでのキーダウン時処理
	$("#idKigyoSelector").keydown(function(e){
		
		// シングルセレクトボックスでなければ処理を抜ける
		if (cfIsSingleSelectBox("idKigyoSelector") == false) { return; }
		
		// キー押下後の選択企業CDを取得
		var kigyoCd = $("#idKigyoSelector").val();
		var selIndex = $("#idKigyoSelector")[0].selectedIndex;
		switch (e.keyCode) {
			case 38: // 『↑』押下時
				if (selIndex != 0) {
					kigyoCd = $("#idKigyoSelector option")[selIndex - 1].value;
				}
				break;
			case 40: // 『↓』押下時
				var optionSize = $("#idKigyoSelector option").size();
				if ((selIndex+1) < optionSize) {
					kigyoCd = $("#idKigyoSelector option")[selIndex + 1].value;
				}
				break;
		}
		
		// キー押下後の企業CDが今と異なる場合、変更イベントを発生させる
		if (kigyoCd != $("#idKigyoSelector").val()) {
			$("#idKigyoSelector").val(kigyoCd);
			$("#idKigyoSelector").trigger("change");
		}
		
		// 以降の処理はキャンセル
		return false;
	});
	
	// 所属フォームリセット時処理
	if (agKigyoSelect_FormId != "") {
		$("#" + agKigyoSelect_FormId).bind("reset", function() {
			cfLoadKigyoSelect();
		})
	}
	
})

// 企業セレクトの再読込み
function cfLoadKigyoSelect() {
	
	// セレクトボックスではない場合は処理を抜ける
	if (cfIsSelectBox("idKigyoSelector") == false) { return; }
	
	// ロード中の場合処理を抜ける
	if (agKigyoSelect_LoadFlag == true) { return; }
	agKigyoSelect_LoadFlag = true;
	
	// 企業セレクト無効化
	agKigyoSelect_DisabledFlag = $("#idKigyoSelector").attr("disabled");
	$("#idKigyoSelector").attr("disabled", "disabled");
	
	// Ajax処理実施
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idKigyoSelector").load
		(  "../../common_t/selectbox/kigyo/KigyoSelect_ajax.asp"
		 , {  hidMode              : agKigyoSelect_Mode
		    , hidLogonKigyoCd      : agKigyoSelect_LogonKigyoCd
		    , hidLogonId           : agKigyoSelect_LogonUserId
		    , hidKintnDay          : agKigyoSelect_KitenDay
		    , hidTenpoKbn          : agKigyoSelect_TenpoKbn
		    , hidInitSelected      : agKigyoSelect_InitKigyoCd
		    , hidFlagNoSelect      : agKigyoSelect_FlagNoSelect
            , hidNoSelectLabelType : agKigyoSelect_NoSelectLabelType
           }
         , function(text, status) {cfLoadKigyoSelect_CallBack(text, status);}
        );
}
// 企業セレクトの再読込み(コールバック)
function cfLoadKigyoSelect_CallBack(text, status) {
	if (status == "success") {
		// 企業セレクト無効化解除(ロード前に有効だった場合のみ)
		if (agKigyoSelect_DisabledFlag == false) {
			$("#idKigyoSelector").removeAttr("disabled");
		}
		// 企業セレクト変更イベント
		$("#idKigyoSelector").trigger("change");
	}
	agKigyoSelect_LoadFlag = false;
}

//-->
</script>
<%
End Sub
%>
