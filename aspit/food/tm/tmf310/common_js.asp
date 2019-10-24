<!-- common_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Common()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_SyokuzaiSearchCommon()
'*  機能概要    : 食材検索で必要なJavascriptの読込制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 17.5.25 No.17_007 レシピマスタのダウンロード（s-687）by チュン
'************************************************************************

%>
<script type="text/javascript">
<!--

history.forward();

// Ajaxエンコーディング用Javascriptの読み込み

<%
'************************************************************************
'*  JS関数名    : afShowLayer
'*  機能概要    : レイヤーを表示する
'*  引数        : vLayerId : レイヤーのID
'*  備考        : 
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
// レイヤーを表示する
function afShowLayer(xLayerId) {
	cfOpenPopup(xLayerId, (document.documentElement.scrollTop || document.body.scrollTop) + 30, 30);
}
<%
'************************************************************************
'*  JS関数名    : afShowLayerSecond
'*  機能概要    : Secondレイヤーを表示する
'*  引数        : vLayerId : レイヤーのID
'*  備考        : 
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
// レイヤーを表示する
function afShowLayerSecond(xLayerId) {
	cfOpenPopupSecond(xLayerId, (document.documentElement.scrollTop || document.body.scrollTop) + 30, 30);
}

// 指定メッセージを表示する
function afShowMessage(xMsg) {
	$("#spanJyokenMessage").html(xMsg);
	$("#idCommonMessageBlock").show();
	// ajaxWait画像を非表示に
	afAjaxWaitHide();
}
// サブレイヤーに指定メッセージを表示する
function afSubLayerShowMessage(xMsg) {
	$("#spanSubLayerMessage").html(xMsg);
	$("#idSubLayerMessageBlock").show();
	$("#idSubLayerMessageFrame").show();
}
// 各サブレイヤーに指定メッセージを表示する
function afCommonLayerShowMessage(xLayer,xTitle,xMsg) {
	$("#Sub" + xLayer + "LayerMessageTitle").html(xTitle);
	$("#spanSub" + xLayer + "LayerMessage").html(xMsg);
	$("#idSub" + xLayer + "LayerMessageBlock").show();
}

<%
'************************************************************************
'*  JS関数名    : afSyokuzaiSearchLayerShowMessage
'*  機能概要    : 指定メッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : 
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
// サブレイヤーに指定メッセージを表示する
function afSyokuzaiLayerShowMessage(xMsg) {
	$("#spanSyokuzaiSearchLayerMessage").html(xMsg);
	$("#idSyokuzaiSearchLayerMessageBlock").show();
}
// ajaxWait画像の表示
function afAjaxWaitShow() {
	//画像ファイル、レイヤーの位置調整
	$("#imgAjaxWait").css("top", $(window).scrollTop() + ($(window).height()/2));
	$("#idAjaxWaitBlock").css("top", $(window).scrollTop());
	$("#idAjaxWaitBlockIFrame").css("top", $(window).scrollTop());
	//画像、レイヤー表示
	$("#imgAjaxWait").show();
	$("#idAjaxWaitBlock").show();
	//$("#idAjaxWaitBlockIFrame").show(); ←https環境で警告が出るため表示切替方法を修正
	$("#idAjaxWaitBlockIFrame").css("display", "block");
	// メッセージ表示部を非表示に
	$("#idCommonMessageBlock").hide();
}


// ajaxWait画像の非表示
function afAjaxWaitHide() {
	$("#imgAjaxWait").hide();
	$("#idAjaxWaitBlock").hide();
	//$("#idAjaxWaitBlockIFrame").hide(); ←https環境で警告が出るため表示切替方法を修正
	$("#idAjaxWaitBlockIFrame").css("display", "none");
}
<%
'************************************************************************
'*	JS関数名    : asDebugShowMap
'*	機能概要    : 連想配列の中身をalert表示する(apblnConst_DebugMode=True時のみ)
'*	引数        : vMap : 連想配列
'*	備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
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

//クッキー取得処理
function asGetCookieWithDefault(vKey, vDefault) {
	var xValue = csGetCookie(vKey);
	return ((xValue == "" || xValue == "undefined") ? vDefault : xValue);
}


<%
'************************************************************************
'*	JS関数名    : cfConfirmForPageClosing
'*	機能概要    : ページ移動時確認関数の上書き
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 17.5.25 No.17_007 レシピマスタのダウンロード（s-687）by チュン
'************************************************************************
%>
cfConfirmForPageClosing = function() {
    return true;
};

// -->
</script>
<%
End Sub
%>
