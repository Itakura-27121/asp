<!-- default_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Default()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Default()
'*  機能概要    : 必要なJavascriptの読込制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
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
	'クッキー値の設定・取得用
	Call csSetCookie()
	Call csGetCookie()
	
	'デバッグモード向け共通処理呼出
	Call csWriteJavaScriptDebugInformation(apblnConst_DebugMode, apDebugInformation)
%>
<script type="text/javascript">
<!--

    var apWindowTMF430;
    var apWindowTMFK20;

<%
'************************************************************************
'*  JS関数名    : afShowLayer
'*  機能概要    : レイヤーを表示する
'*  引数        : vLayerId : レイヤーのID
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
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
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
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
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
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
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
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
'*  引数        : vMap   : 連想配列
'*              : vTitle : タイトル
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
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

<%'
'************************************************************************
'*  JS関数名    : asPopupFuntion
'*  機能概要    : 他機能をポップアップ表示する
'*  引数        : vFuncName:プログラムID(xxx000)
'*  備考        : 
'*              : Rev 16.2.22  No.15_015 食材ステータス管理 画面遷移制御追加 by 末永
'************************************************************************
%>
function asPopupFunction(vFuncName){

    if (eval("apWindow" + vFuncName) != null && eval("!apWindow" + vFuncName + ".closed")) {
        eval("apWindow" + vFuncName + ".close();")
    }
    eval("apWindow" + vFuncName + "= window.open('../../../food/common_t/vbs_null.asp', 'Window' + vFuncName, 'toolbar=no,menubar=no,location=no,scrollbars=yes,status=yes,resizable=yes');");
                    
    $("#hidStartMode_" + vFuncName).val(2);
    $("#hidPopupMotoId_" + vFuncName).val("TMF430");
    eval("document.formSubmit" + vFuncName + ".submit();");

}

<%'
'************************************************************************
'*  JS関数名    : asClosePopup
'*  機能概要    : ポップアップのクローズ処理
'*  引数        : vFuncName:プログラムID(xxx000)
'*  備考        : 
'*              : Rev 16.2.22  No.15_015 食材ステータス管理 画面遷移制御追加 by 末永
'************************************************************************
%>
function asClosePopup() {
    
    if (apWindowTMF430 != null && !apWindowTMF430.closed) {
        apWindowTMF430.close();
    }
    if (apWindowTMFK20 != null && !apWindowTMFK20.closed) {
        apWindowTMFK20.close();
    }

}

// -->
</script>
<%
'--------------------------------------------------
' 食材承認・企業食材マスタ・業者食材マスタで共通なJavaScript関数
'--------------------------------------------------
Call asCreateJavascriptHtml_Common()
%>
<%
	'--------------------------------------------------
	' 画面別JS
	'--------------------------------------------------
	If apintDefault_ErrCd = 0 Then
		'画面表示前処理でエラーが発生していない場合のみ読み込み実行
		Select Case apintDefault_ShoriMode
			Case P_CON_SHORI_MODE_SHOKUZAI_SHONIN
				Call asCreateJavascriptHtml_ShokuzaiShonin()
			Case P_CON_SHORI_MODE_KIGYO_SHOKUZAI_SHOKUZAI
				Call asCreateJavascriptHtml_KigyoShokuzaiShokuzai()
			Case P_CON_SHORI_MODE_KIGYO_SHOKUZAI_HANSEIHIN
				Call asCreateJavascriptHtml_KigyoShokuzaiHanseihin()
			Case P_CON_SHORI_MODE_KIGYO_SHOKUZAI_NEW, P_CON_SHORI_MODE_KIGYO_SHOKUZAI_FDB
				Call asCreateJavascriptHtml_KigyoShokuzaiNew()
			Case P_CON_SHORI_MODE_GYOSHA_KIGYO_SHOKUZAI
				Call asCreateJavascriptHtml_GyoshaKigyoShokuzai()
			Case P_CON_SHORI_MODE_CONFIRM
				Call asCreateJavascriptHtml_Confirm()
			Case P_CON_SHORI_MODE_RESULT_MESSAGE
				Call asCreateJavascriptHtml_ResultMessage()
			
			'※処理モードが増えた場合はCase句を増やしてください
			'※処理モードが減った場合はCase句を減らしてください
			'※処理モードが１つでも、Select判定は残してください
		End Select
	End If
	
End Sub
%>
