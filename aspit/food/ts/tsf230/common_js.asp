<!-- common_js.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
Sub asCreateJavascriptHtml_Common()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Common() 
'*  機能概要    : 共通ののJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
'************************************************************************
%>

<script type="text/javascript">
<!--

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼'%>



<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲'%>



<%'
'************************************************************************
'*  JS関数名    : asOpenPopupUploadHistoryLayer
'*  機能概要    : 定期出力実行履歴レイヤ表示(ajax)
'*  引数        : vstrShoriId     : 処理ID
'*  備考        : 無し
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
'************************************************************************
%>
function asOpenPopupUploadHistoryLayer(vstrShoriId) {
	if (vstrShoriId == undefined) {
		vstrShoriId = "0"
	}
	<%' レイヤ非表示化 '%>
	$("#idUploadLayer").hide();
	//<%' ajaxWait画像を表示 '%>
	afAjaxWaitShow()
	<%' パラメータ取得 '%>
	var xDataMap = {
		strLogName			: "<%=SESSION("PROCID")%>"
		, strShoriId		: vstrShoriId
}

	<%' 明細Divをクリア '%>
	$("#idUploadHistoryLayerMeisai").html("");
$.ajaxSetup({timeout:<% = P_CON_AJAX_TIMEOUT%>, type:"POST"});
$("#idUploadHistoryLayerMeisai").load
	(  "../tsf230/downloadHistory_layer_ajax.asp"
	  , xDataMap
	  , function(text, status) {asOpenPopupUploadHistoryLayer_CallBack(text, status);}
	);
}

function asOpenPopupUploadHistoryLayer_CallBack(text, status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 '%>
	if (status == "success") {
		<%' レイヤーを表示 '%>
		afShowLayer("idUploadHistoryLayer");
		var xReloadShoriId = $("#hidUploadHistoryLayer_ReloadShoriId").val();
		if (xReloadShoriId != "0") {
			<%' 5秒後にリロード '%>
			setTimeout(function(){asOpenPopupUploadHistoryLayer(xReloadShoriId);}, 5000);
		}
	} else {
	<%' ajaxエラー '%>
	afShowMessage("<%= MSG_ERR001%>");
	<%If apblnDegugMode Then%>
	<%'エラー内容を明細部に表示 '%>
	$("#divMeisai").html(text);
	$("#divMeisai").show();
	<%End If%>
	<%'F12開発者ツールのコンソールにエラー内容を出力 '%>
	if (window.console) {
		window.console.log(text);
	}
}
<%' ajaxWait画面非表示化 '%>
afAjaxWaitHide();
}

<%
'************************************************************************
'*  JS関数名    : afShowLayer
'*  機能概要    : レイヤーを表示する
'*  引数        : vLayerId : レイヤーのID
'*  備考        : 
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
'************************************************************************
%>
function afShowLayer(vLayerId) {
	cfOpenPopup(vLayerId, (document.documentElement.scrollTop || document.body.scrollTop) + 30, 30);
}
<%
'************************************************************************
'*  JS関数名    : afShowMessage
'*  機能概要    : 指定メッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
'************************************************************************
%>
function afShowMessage(vMessage) {
	$("#spanJyokenMessage").html(vMessage);
	$("#idCommonMessageBlock").show();
	afAjaxWaitHide();
}
<%
'************************************************************************
'*  JS関数名    : afAjaxWaitShow
'*  機能概要    : ajaxWait画像の表示
'*  引数        : 無し
'*  備考        : メッセージ表示部を非表示に
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
'************************************************************************
%>
function afAjaxWaitShow() {
	$("#imgAjaxWait").show();
	$("#idAjaxWaitBlock").show();
	$("#idCommonMessageBlock").hide();
}
<%
'************************************************************************
'*  JS関数名    : afAjaxWaitHide
'*  機能概要    : ajaxWait画像の非表示
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
'************************************************************************
%>
function afAjaxWaitHide() {
	$("#imgAjaxWait").hide();
	$("#idAjaxWaitBlock").hide();
}


-->
</script>
<%
End Sub
%>