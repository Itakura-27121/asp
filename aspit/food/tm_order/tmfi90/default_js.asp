<!-- default_js.asp -->
<%
Response.Charset = "Shift_JIS"

Sub asCreateJavascriptHtml_Default()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Default()
'*  機能概要    : 必要なJavascriptの読込制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.8.6 新規作成 by 原田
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
    $(function() {
        var script_tag = document.createElement("script");
        script_tag.type = "text/javascript";
        script_tag.src = "../../../food/common_t/js_ajax_escape.js";
        $("body").append(script_tag);
    });
// -->
</script>

<script type="text/javascript">
<!--
<%
'************************************************************************
'*  JS関数名    : afShowLayer
'*  機能概要    : レイヤーを表示する
'*  引数        : vLayerId : レイヤーのID
'*  備考        : 
'*  更新履歴    : Rev 13.8.6 新規作成 by 原田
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
'*  更新履歴    : Rev 13.8.6 新規作成 by 原田
'************************************************************************
%>
function afShowMessage(vMessage) {
	$("#spanJyokenMessage").html(vMessage);
	$("#idCommonMessageBlock").css("visibility","visible");
	// ajaxWait画像を非表示に
	afAjaxWaitHide();
}
<%
'************************************************************************
'*  JS関数名    : afAjaxWaitShow
'*  機能概要    : ajaxWait画像の表示
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.8.6 新規作成 by 原田
'************************************************************************
%>
function afAjaxWaitShow() {
	$("#imgAjaxWait").show();
	$("#idAjaxWaitBlock").show();
	//$("#idAjaxWaitBlockIFrame").show(); ←https環境で警告が出るため表示切替方法を修正
	$("#idAjaxWaitBlockIFrame").css("display", "block");
	// メッセージ表示部を非表示に
	$("#idCommonMessageBlock").css("visibility","hidden");
}
<%
'************************************************************************
'*  JS関数名    : afAjaxWaitHide
'*  機能概要    : ajaxWait画像の非表示
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.8.6 新規作成 by 原田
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
'*  JS関数名    : afShowMessage
'*  機能概要    : 指定メッセージを表示する
'*  引数        : xMsg : 指定メッセージ
'*  備考        : 
'*  更新履歴    : Rev 13.8.6 新規作成 by 原田
'************************************************************************
%>
function afShowMessage(vMsg) {
	$("#spanJyokenMessage").html(vMsg);
	$("#idCommonMessageBlock").css("visibility","visible");
	// ajaxWait画像を非表示に
	afAjaxWaitHide();
}

// -->
</script>
<%

	'--------------------------------------------------
	' 画面別JS
	'--------------------------------------------------
	If ((apintDefault_ErrCd = 0) OR (apintDefault_ErrCd = P_CON_NO_EXIST_HURIKAE)) Then
		'画面表示前処理でエラーが発生していない場合のみ読み込み実行
		Call asCreateJavascriptHtml_Meisai()
		
	End If
	
	
End Sub
%>