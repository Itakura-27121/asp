<!-- default_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Default()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Default()
'*  機能概要    : 必要なJavascriptの読込制御
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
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

    var apWindowTMFK20;

<%
'************************************************************************
'*  JS関数名    : afShowLayer
'*  機能概要    : レイヤーを表示する
'*  引数        : vLayerId : レイヤーのID
'*  備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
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
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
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
'*  JS関数名    : afShowLastMessage
'*  機能概要    : 指定メッセージを表示する(確定後メッセージ)
'*  引数        : vMessage : 指定メッセージ
'*  備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
%>
function afShowLastMessage(vMessage) {
	$("#spanJyokenLastMessage").html(vMessage);
	$("#idLastMessageBlock").show();
	// ajaxWait画像を非表示に
	afAjaxWaitHide();
}

<%
'************************************************************************
'*  JS関数名    : afShowComment
'*  機能概要    : 指定コメントを表示する
'*  引数        : vComment : 指定メッセージ
'*  備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
%>
function afShowComment(vComment) {
	$("#spanJyokenComment").html(vComment);
	$("#idCommonCommentBlock").show();
	// ajaxWait画像を非表示に
	afAjaxWaitHide();
}

<%
'************************************************************************
'*  JS関数名    : afShowMessage_Layer
'*  機能概要    : 指定メッセージを表示する(食材検索)
'*  引数        : vMessage : 指定メッセージ
'*  備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
%>
function afShowMessage_Layer(vMessage) {
	$("#spanJyokenMessage_Layer").html(vMessage);
	$("#idCommonMessageBlock_Layer").show();
	// ajaxWait画像を非表示に
	afAjaxWaitHide();
}

<%
'************************************************************************
'*  JS関数名    : afAjaxWaitShow
'*  機能概要    : ajaxWait画像の表示
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'************************************************************************
%>
function afAjaxWaitShow() {
	$("#imgAjaxWait").show();
	$("#idAjaxWaitBlock").show();
	//$("#idAjaxWaitBlockIFrame").show(); ←https環境で警告が出るため表示切替方法を修正
	$("#idAjaxWaitBlockIFrame").css("display", "block");
	// メッセージ表示部を非表示に
	$("#idCommonMessageBlock").hide();
	$("#idCommonMessageBlock_Layer").hide();
}
<%
'************************************************************************
'*  JS関数名    : afAjaxWaitHide
'*  機能概要    : ajaxWait画像の非表示
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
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
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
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
    eval("document.formSubmit" + vFuncName + ".submit();");

}

<%'
'************************************************************************
'*  JS関数名    : asClosePopup
'*  機能概要    : ポップアップのクローズ処理
'*  引数        : 無し
'*  備考        : 
'*              : Rev 16.2.22  No.15_015 食材ステータス管理 画面遷移制御追加 by 末永
'************************************************************************
%>
function asClosePopup() {
    
    if (apWindowTMFK20 != null && !apWindowTMFK20.closed) {
        apWindowTMFK20.close();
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
		Select Case agDispPhase
			Case  Else
				Call asCreateJavascriptHtml_Meisai()

			'※処理モードが増えた場合はCase句を増やしてください
			'※処理モードが減った場合はCase句を減らしてください
			'※処理モードが１つでも、Select判定は残してください
		End Select
	End If
	
End Sub
%>
