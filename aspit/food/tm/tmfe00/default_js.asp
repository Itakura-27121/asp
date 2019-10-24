<!-- default_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Default()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Default()
'*  機能概要    : 必要なJavascriptの読込制御
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	
	'--------------------------------------------------
	' 全機能共通JS
	'--------------------------------------------------
	Call csIncludeCommonJavascriptHtmlHeader()
	
	'--------------------------------------------------
	' 戻るボタン抑制と・Ajaxエンコーディング用Javascriptの読み込み
	'--------------------------------------------------
%>
<script type="text/javascript">
<!--

history.forward();

$(function(){
	var script_tag     = document.createElement("script");
	script_tag.type    = "text/javascript";
	script_tag.src     = "../../../food/common_t/js_ajax_escape.js";
	$("body").append(script_tag);
	
	<%' cfClosePopupに割り込み関数追加 %>
	var apFuncClosePopupOriginal = cfClosePopup;
	cfClosePopup = function() {
		if (afConfirmClosePopup()) {
			apFuncClosePopupOriginal();
		}
	};
	<%' cfPostClosePopupを上書き %>
	cfPostClosePopup = function() {afConfirmClosePopup = function() {return true;};};
});
// -->
</script>
<%
	'--------------------------------------------------
	' プログラム共通JS
	'--------------------------------------------------
	Call csSetCookie()
	Call csGetCookie()
	
	'--------------------------------------------------
	' プログラム共通の関数定義
	'--------------------------------------------------
	If apintDefault_ErrCd = 0 Then
%>
<script type="text/javascript">
<!--
<%
'************************************************************************
'*  JS関数名    : afConfirmClosePopup
'*  機能概要    : cfClosePopup用の割り込み関数
'*  引数        : 無し
'*  戻り値      : true返却時、オリジナルのcfClosePopupを呼び出す
'*  備考        : 無し
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function afConfirmClosePopup() {
	return true;
}
<%
'************************************************************************
'*  JS関数名    : afShowLayer
'*  機能概要    : レイヤーを表示する
'*  引数        : xLayerId : レイヤのID
'*  備考        : 無し
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function afShowLayer(xLayerId) {
	cfOpenPopup(xLayerId, (document.documentElement.scrollTop || document.body.scrollTop) + 30, 30);
}

<%
'************************************************************************
'*  JS関数名    : afShowMessage
'*  機能概要    : 指定メッセージを表示する
'*  引数        : xMsg : メッセージ
'*  備考        : 無し
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function afShowMessage(xMsg) {
	$("#spanJyokenMessage").html(xMsg);
	$("#idCommonMessageBlock").show();
	// ajaxWait画像を非表示に
	afAjaxWaitHide();
}

<%
'************************************************************************
'*  JS関数名    : afAjaxWaitShow
'*  機能概要    : ajaxWait画像の表示
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function afAjaxWaitShow() {
	$("#imgAjaxWait").show();
	$("#idAjaxWaitBlock").show();
	//$("#idAjaxWaitBlockIFrame").show(); ←https環境で警告が出るため表示切替方法を修正
	$("#idAjaxWaitBlockIFrame").css("display", "block");
	// メッセージ表示部を非表示に
	$("#idCommonMessageBlock").hide();
}

<%
'************************************************************************
'*  JS関数名    : afAjaxWaitHide
'*  機能概要    : ajaxWait画像の非表示
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function afAjaxWaitHide() {
	$("#imgAjaxWait").hide();
	$("#idAjaxWaitBlock").hide();
	//$("#idAjaxWaitBlockIFrame").hide(); ←https環境で警告が出るため表示切替方法を修正
	$("#idAjaxWaitBlockIFrame").css("display", "none");
}
<%
'************************************************************************
'*  JS関数名    : asDebugShowMap
'*  機能概要    : 連想配列の中身をalert表示する(apblnConst_DebugMode=True時のみ)
'*  引数        : vMap : 連想配列
'*  備考        : 無し
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function asDebugShowMap(vMap) {
<% If apblnConst_DebugMode Then %>
	try{
		var xKey;
		var xMsg = "{\n  ";
		var xFlg = true;
		for (xKey in vMap) {
			if (xFlg) {
				xMsg += xKey + " : " + vMap[xKey]
				xFlg = false;
			} else {
				xMsg += "\n, " + xKey + " : " + vMap[xKey]
			}
		}
		xMsg += "\n}"
		alert(xMsg);
	} catch(e) {
	}
<% End If %>
}
<%
'************************************************************************
'*  JS関数名    : afDecorateMessage
'*  機能概要    : メッセージを赤太字で出力するための加工処理
'*  引数        : vMsg : メッセージ
'*  備考        : 無し
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function afDecorateMessage(vMsg) {
	return "<div style='margin-top:20px; margin-bottom:20px;'><div class='forMessage' style='width:900px; text-align:center;'>" + vMsg + "</div></div>";
}
// -->
</script>
<%
	End If

	'--------------------------------------------------
	' 画面別JS
	'--------------------------------------------------
	If apintDefault_ErrCd = 0 Then
		'画面表示前処理でエラーが発生していない場合のみ読み込み実行
		Select Case apintDefault_ShoriMode
			Case P_CON_SHORI_MODE_SEARCH
				Call asCreateJavascriptHtml_Search()
			Case P_CON_SHORI_MODE_MENU_MEISAI
				Call asCreateJavascriptHtml_MenuMeisai()
			Case P_CON_SHORI_MODE_HACCHU_BUNRUI_MEISAI
				Call asCreateJavascriptHtml_HacchuBunruiMeisai()
			Case P_CON_SHORI_MODE_OB_PATTERN
				Call asCreateJavascriptHtml_ObMeisai()
		End Select
	End If
	
%>
<script type="text/javascript">
<!--
	$("#imgAjaxWait").hide();
	$("#idAjaxWaitBlock").hide();
	$("#idAjaxWaitBlockIFrame").css("display", "none");
// -->
</script>
<%
End Sub

Sub asCreateJavascriptHtml_IncludeCommonSelect()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_IncludeCommonSelect()
'*  機能概要    : セレクトボックス・検索レイヤのJavaScript読込制御
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	'業態セレクトボックスを利用
	Call csIncludeGyotaiSelectHeader_Param("idGyotaiSelector", apblnConst_DebugMode)
	Call csIncludeGyotaiSelectHeader_Param("idGyotaiSelector_Common", apblnConst_DebugMode)
	'店舗セレクトボックスを利用
	Call csIncludeTenpoSelectHeader_Param("idTenpoSelector", apblnConst_DebugMode)
	Call csIncludeTenpoSelectHeader_Param("idTenpoSelector_Common", apblnConst_DebugMode)
	'業態発注分類セレクトボックスを利用
	Call csIncludeHacchuBunruiGyotaiSelectHeader_Param("idHacchuBunruiSelector_Gyotai", apblnConst_DebugMode)
	Call csIncludeHacchuBunruiGyotaiSelectHeader_Param("idHacchuBunruiSelector_GyotaiCommon", apblnConst_DebugMode)
	'店舗発注分類セレクトボックスを利用
	Call csIncludeHacchuBunruiTenpoSelectHeader_Param("idHacchuBunruiSelector_Tenpo", apblnConst_DebugMode)
	Call csIncludeHacchuBunruiTenpoSelectHeader_Param("idHacchuBunruiSelector_TenpoCommon", apblnConst_DebugMode)
	'仕入先セレクトボックスを利用
	Call csIncludeShiiresakiSelectHeader_Param("idShiiresakiSelector_ForNyushukko", apblnConst_DebugMode)
	Call csIncludeShiiresakiSelectHeader_Param("idShiiresakiSelector_ForRecipe", apblnConst_DebugMode)
	'部門セレクトボックスを利用
	Call csIncludeBumonSelectHeader_Param("idBumonSelector", apblnConst_DebugMode)
	'メニューグループセレクトボックスを利用
	Call csIncludeMenuGroupSelectHeader_Param("idMenuGroupSelector", apblnConst_DebugMode)
	'メニュー部門セレクトボックスを利用
	Call csIncludeMenuBumonSelectHeader_Param("idMenuBumonSelector", apblnConst_DebugMode)
	'メニュー分類セレクトボックスを利用
	Call csIncludeMenuBunrui1SelectHeader_Param("idMenuBunrui1Selector", apblnConst_DebugMode)
	Call csIncludeMenuBunrui2SelectHeader_Param("idMenuBunrui2Selector", apblnConst_DebugMode)
	'大分類セレクトボックスを利用
	Call csIncludeShokuzaiDaiBunruiSelectHeader_Param("idDaiBunruiSelector", apblnConst_DebugMode)
	'中分類セレクトボックスを利用
	Call csIncludeShokuzaiChuBunruiSelectHeader_Param("idChuBunruiSelector", apblnConst_DebugMode)
	'店舗検索レイヤーを利用
	Call csIncludeTenpoSearchHeader_Param(False, apblnConst_DebugMode)
	'仕入先検索レイヤーを利用（二番目のレイヤでも使用）
	Call csIncludeShiiresakiSearchHeader_Param(True, apblnConst_DebugMode)
	
End Sub
%>
