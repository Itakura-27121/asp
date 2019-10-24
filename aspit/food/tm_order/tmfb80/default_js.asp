<!-- default_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Default()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Default()
'*  機能概要    : 必要なJavascriptの読込制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'************************************************************************
	
	'--------------------------------------------------
	' 全機能共通JS
	'--------------------------------------------------
	Call csIncludeCommonJavaScriptHtml()
%>
<script type="text/javascript">
<!--
history.forward();
_.mixin(_.str.exports());

// Ajaxエンコーディング用Javascriptの読み込み
$(function(){
	var script_tag     = document.createElement("script");
	script_tag.type    = "text/javascript";
	script_tag.src     = "../../../food/common_t/js_ajax_escape.js";
	$("body").append(script_tag);
});
// -->
</script>

<%
	'--------------------------------------------------
	' プログラム共通JS
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
	
	'デバッグモード向け共通処理呼出
	Call csWriteJavaScriptDebugInformation(apblnConst_DebugMode, apDebugInformation)
%>
<script type="text/javascript">
<!--
<%
'************************************************************************
'*  JS関数名    : afShowLayer
'*  機能概要    : レイヤーを表示する
'*  引数        : vLayerId : レイヤーのID
'*  備考        : 
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'************************************************************************
%>
function afShowLayer(vLayerId) {
	cfOpenPopup(vLayerId, (document.documentElement.scrollTop || document.body.scrollTop) + 30, 30);
}

<%
'************************************************************************
'*  JS関数名    : afShowLayerSecond
'*  機能概要    : レイヤーを表示する
'*  引数        : vLayerId : レイヤーのID
'*  備考        : 
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'************************************************************************
%>
function afShowLayerSecond(vLayerId) {
	cfOpenPopupSecond(vLayerId, (document.documentElement.scrollTop || document.body.scrollTop) + 100, 50);
}
<%
'************************************************************************
'*  JS関数名    : afShowMessageLayer
'*  機能概要    : 指定メッセージをレイヤに表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'************************************************************************
%>
function afShowMessageLayer(vMessage) {
	$("#spanJyokenMessageLayer").html(vMessage);
	$("#idLayerMessageBlock").show();
	afAjaxWaitHide();
}

<%
'************************************************************************
'*  JS関数名    : afShowMessageUpdate
'*  機能概要    : 更新終了メッセージををレイヤに表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'************************************************************************
%>
function afShowMessageUpdate(vMessage) {
	$("#spanJyokenMessageUpdate").html(vMessage);
	$("#idUpdateMessageBlock").show();
	afAjaxWaitHide();
}

<%
'************************************************************************
'*  JS関数名    : afShowMessage
'*  機能概要    : 指定メッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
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
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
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
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'************************************************************************
%>
function afAjaxWaitHide() {
	$("#imgAjaxWait").hide();
	$("#idAjaxWaitBlock").hide();
}
<%
'************************************************************************
'*	JS関数名    : asDebugShowMap
'*	機能概要    : 連想配列の中身をalert表示する(apblnConst_DebugMode=True時のみ)
'*	引数        : vMap : 連想配列
'*              : vTitle : タイトル(任意)
'*	備考        : 無し
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'************************************************************************
%>
function asDebugShowMap(vMap, vTitle) {
	var xMsg = "";
	var _makeMessage = function() {
		try{
			var xKey;
			var xMsg = cfNullToDefault(vTitle, "") +  "\n{\n  ";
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
			return xMsg;
		} catch(e) {
		}
		return "";
	};
<% If apblnConst_DebugMode Then %>
	xMsg = _makeMessage();
	if (xMsg) {
		alert(xMsg);
	}
<% End If %>
	<%'F12開発者ツールのコンソールに内容を出力 %>
	if (window.console) {
		if (!xMsg) {
			xMsg = _makeMessage();
		}
		if (xMsg) {
			window.console.log(xMsg);
		}
	}
}

<%
'************************************************************************
'*	JS関数名    : asConsoleLog
'*	機能概要    : F12開発者ツールのコンソールにログを出力する
'*	引数        : vMessage : メッセージ
'*	備考        : 無し
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'************************************************************************
%>
function asConsoleLog(vMessage) {
	if (window.console) {
		var xTmp = "[" + (+new Date()) + "]";
		if (vMessage) {
			xTmp = xTmp + vMessage;
		}
		window.console.log(xTmp);
	}
}

// -->
</script>
<%
	'--------------------------------------------------
	' 画面別JS
	'--------------------------------------------------
	If apintDefault_ErrCd = 0 Then
		'画面表示前処理でエラーが発生していない場合のみ読み込み実行
		Select Case apintDefault_ShoriMode
			Case P_CON_SHORI_MODE_MEISAI
				Call asCreateJavascriptHtml_Meisai()
			
			'※処理モードが増えた場合はCase句を増やしてください
			'※処理モードが減った場合はCase句を減らしてください
			'※処理モードが１つでも、Select判定は残してください
		End Select
	End If
	
End Sub
%>
