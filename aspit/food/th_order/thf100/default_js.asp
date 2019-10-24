<!-- default_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Default()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Default()
'*  機能概要    : 必要なJavascriptの読込制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.4 新規作成 by tamura
'*              : Rev 14.11.7  即受け追加発注対応 by森川
'************************************************************************
	
	'--------------------------------------------------
	' 全機能共通JS
	'--------------------------------------------------
	Call csIncludeCommonJavascriptHtmlHeader()
%>
<script type="text/javascript">
<!--
history.forward();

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
'*  更新履歴    : Rev 13.12.4 新規作成 by tamura
'************************************************************************
%>
function afShowLayer(vLayerId) {
    <%If cfGetDeviceTypeWithoutOS() <> G_CON_DEVICE_SMARTPHONE Then%>
	    cfOpenPopup(vLayerId, (document.documentElement.scrollTop || document.body.scrollTop) + 30, 30);
    <%Else%>
	    cfOpenPopup(vLayerId, (document.documentElement.scrollTop || document.body.scrollTop), 0);
    <%End If%>
}

<%
'************************************************************************
'*  JS関数名    : afShowMessage
'*  機能概要    : 指定メッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : 
'*  更新履歴    : Rev 13.12.4 新規作成 by tamura
'************************************************************************
%>
function afShowMessage(vMessage) {
	$("#spanJyokenMessage").html(vMessage);
	$("#idCommonMessageBlock").show();
	// ajaxWait画像を非表示に
	afAjaxWaitHide();
}
<%
'************************************************************************
'*  JS関数名    : afAjaxWaitShow
'*  機能概要    : ajaxWait画像の表示
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.4 新規作成 by tamura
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
'*  備考        : 
'*  更新履歴    : Rev 13.12.4 新規作成 by tamura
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
'*	JS関数名    : asDebugShowMap
'*	機能概要    : 連想配列の中身をalert表示する(apblnConst_DebugMode=True時のみ)
'*	引数        : vMap : 連想配列
'*              : vTitle : タイトル(任意)
'*	備考        : 無し
'*  更新履歴    : Rev 13.12.4 新規作成 by tamura
'************************************************************************
%>
function asDebugShowMap(vMap, vTitle) {
<% If apblnConst_DebugMode Then %>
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
		alert(xMsg);
	} catch(e) {
	}
<% End If %>
}

<%
'************************************************************************
'*	JS関数名    : asConsoleLog
'*	機能概要    : F12開発者ツールのコンソールにログを出力する
'*	引数        : vMessage : メッセージ
'*	備考        : 無し
'*  更新履歴    : Rev 14.11.7  新規作成 by森川
'*              : Rev 16.11.2  共通関数の引数変更対応 by 吉村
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

//--------------------------------------------------
// 終了前メッセージ
//--------------------------------------------------
function afAskEnd(){
	<% csAskEnd apSpec.strTitleBrowser %>
	return true;
}

// -->
</script>
<%
	'--------------------------------------------------
	' 画面別JS
	'--------------------------------------------------
	If apintDefault_ErrCd = G_CON_RESULT_CODE_SUCCESSFUL Then
		'画面表示前処理でエラーが発生していない場合のみ読み込み実行
        Call asCreateJavascriptHtml_ByShoriMode()
	End If
	
End Sub

%>
