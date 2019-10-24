<!-- default_framework_tablet.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_framework_tablet.asp
'*  機能概要    : フレームワーク処理ASP(タブレット版)
'*  備考        : 各プログラムの製造者は原則このファイルを編集しないこと！！
'*              : 固有処理は殆どdefault_dispatcher.aspにて振り分けられる
'*              : おおよそ以下の処理を実装
'*              : ・共通的な初期処理
'*              : ・初期処理振り分け関数呼び出し
'*              : ・共通的なHTML作成処理
'*              : ・HTML作成振り分け関数呼び出し
'*              : ・共通的なJavaScript定義処理
'*              : ・JavaScript定義振り分け関数呼び出し
'*  更新履歴    : (default.aspに準じる)
'************************************************************************

Sub asInitialize_Default_tablet()
'************************************************************************
'*  関数名      : Sub asInitialize_Default_tablet()
'*  機能概要    : 初期制御処理(タブレット版)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : ----------
'************************************************************************
    
    '現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
    Call csCheckUseFunction(SESSION("PROCID"))
    
    
    '--------------------------------------------------
    ' デバッグモード向け共通処理呼出
    '--------------------------------------------------
    Call csCollectDebugInformation(apblnConst_DebugMode, apDebugInformation)
    
    
    '--------------------------------------------------
    ' 処理モード設定
    '--------------------------------------------------
    '前画面からの引継値が存在する場合は取得
    If Trim(CStr(Request("hidShoriMode"))) <> "" Then
        apintDefault_ShoriMode = CLng(Trim(CStr(Request("hidShoriMode"))))
    End If
    
    
    '--------------------------------------------------
    ' 画面表示前処理実行
    '--------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    Set apPageMoveUtil = New PageMoveUtil
    'DB接続
    If cfConnectDatabase Then
        'タイトルの初期化処理
        Call asInitTitle_ByShoriMode()
        '処理モードによって行う処理を制御
        Call asInitialize_ByShoriMode()
        
        'DB接続解除
        Call cfCloseDatabase
        
    Else
        'DB接続エラー
        apintErrorCode = G_CON_RESULT_CODE_NG
    End If
    
    '--------------------------------------------------
    ' HTML生成処理実行
    '--------------------------------------------------
    Call asCreateHtml_Default_tablet()
    Set apPageMoveUtil = Nothing
    Set apRequestDataMap = Nothing
    
End Sub


Sub asCreateHtml_Default_tablet()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Default_tablet()
'*  機能概要    : HTML作成制御処理(タブレット版)
'*  引数        : 無し
'*  備考        : 以下の４つはvbs_multidevice.aspのcsHTMLiScrollScript内に
'*              : CSSの設定が定義されている
'*              : ・<div id="header">  ※ヘッダ部
'*              : ・<div id="wrapper"> ※メイン部
'*              : ・<div id="scroller">※メイン部
'*              : ・<div id="footer">  ※フッタ部
'*  更新履歴    : ----------
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta name="viewport" content="width=device-width, maximum-scale=1" />
<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no" />
<meta name="apple-mobile-web-app-capable" content="yes">
<meta name="apple-mobile-web-app-status-bar-style" content="black">
<%
'--------------------------------------------------
' CSS読み込み（全機能共通、機能別、プログラム固有）
'--------------------------------------------------
Call csIncludeCommonCssHtmlHeader()
%>
<link rel="StyleSheet" type="text/css" href="<% cwStr(apstrSystemCss) %>">
<link rel="StyleSheet" type="text/css" href="<% cwStr(apstrProgramCss) %>">
<title><% cwStr(P_CON_TITLE_BROWSER)%></title>
</head>
<body>
<%'▼▼▼ 画面ヘッダ部(固定エリア) ▼▼▼%>
<div id="header">
    <table style="width:100%; height:50px">
    <tr>
        <td class="left">
            <%'左側ヘッダ（ナビゲーション）'%>
            <% Call asCreateHtml_HeaderLeft() %>
        </td>
        <td align="right">
            <%'左側ヘッダ（コマンド）'%>
            <% Call asCreateHtml_HeaderRight() %>
        </td>
    </tr>
    </table>
</div>
<%'▲▲▲ 画面ヘッダ部(固定エリア) ▲▲▲%>

<%
'デバッグモード向け共通処理呼出
Call csWriteHtmlDebugInformation(apblnConst_DebugMode, apDebugInformation)
%>

<%'▼▼▼ 画面メイン部 ▼▼▼%>
<div id="wrapper">
    <div id="scroller">
        <div class="divMain">
    <%
    If apintErrorCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        '画面表示前処理の正常終了時 ⇒ 処理モードに応じて画面表示
        Call asCreateHtml_ByShoriMode()
    Else
        '画面表示前処理の異常終了時 ⇒ エラーメッセージ表示
        %>
<div style="width:95%; margin-top:150px; margin-bottom:150px;">
    <div class="forMessage" style="text-align:center;"><% Response.Write afGetMessage(apintErrorCode) %></div>
</div>
        <%
    End If
    %>
        </div>
    </div>
</div>
<input type="hidden" id="strLogName" value="<% cwStr(apstrLogName) %>" />
<%'▲▲▲ 画面メイン部 ▲▲▲%>

<%'▼▼▼ 画面フッタ部(固定エリア) ▼▼▼%>
<div id="footer" class="nodisp">
    <table style="width:100%; height:50px">
    <tr>
        <td class="cell_left" style="width:100px; padding-left: 5px;">
            <input type="button" id="imgPagePrev_Footer" name="imgPagePrev_Footer"
             class="btnPageChange" style="visibility:hidden;" value="前のデータ">
        </td>
        <td class="cell_center">
            <span id="idPageNumber_Footer"></span>
        </td>
        <td class="cell_right" style="width:100px; padding-right: 5px;">
            <input type="button" id="imgPageNext_Footer" name="imgPageNext_Footer"
             class="btnPageChange" style="visibility:hidden;" value="次のデータ">
        </td>
    </tr>
    </table>
</div>
<%'▲▲▲ 画面フッタ部(固定エリア) ▲▲▲%>


<%'画面リロード用フォーム%>
<form name="frmReload" action="./default.asp" method="POST" target="_self" onsubmit="return false">
    <%'セッションチェック用hidden項目%>
    <%Call csSessionCheck_hiddenHtml()%>
    <input type="hidden" id="hidShoriMode" name="hidShoriMode" value>
</form>


<%
'全機能共通HTML読み込み
Call csCommonDivHtmlSecond()
%>

<%'Ajax処理待ちレイヤー%>
<div id="idAjaxResultBlock" style="display:none">
</div>
<img id="imgAjaxWait" src="<% cwStr(G_CON_IMG_ICON_AJAX_WAIT) %>">
<div id="idAjaxWaitBlock">&nbsp;</div>

<%
'--------------------------------------------------
' Javascript読み込み
'--------------------------------------------------
Call asCreateJavascriptHtml_Default_tablet
%>
</body>
</html>
<%
End Sub


Sub asCreateJavascriptHtml_Default_tablet()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Default_tablet()
'*  機能概要    : JavaScript定義制御処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : ----------
'************************************************************************
    
    '--------------------------------------------------
    ' 全機能共通JavaScript
    '--------------------------------------------------
    Call csIncludeCommonJavaScriptHtml_FixkeyCookie()
    Call csWriteJavaScriptDebugInformation(apblnConst_DebugMode, apDebugInformation)
    
    '--------------------------------------------------
    ' デバイス固有JavaScript
    '--------------------------------------------------
    Call csHTMLiScrollScript(56, 56)
%>
<script type="text/javascript" src="<% cwStr(TABLET_JS_PATH) %>"></script>
<script type="text/javascript">
<!--
var apConfirmForbackToTop;
$(function(){
    $("#canvasArrowBtnTop").attr("width", "100px").attr("height", "48px");
    $("#canvasArrowBtnMenu").attr("width", "100px").attr("height", "48px");
    $("#canvasArrowBtnBack").attr("width", "100px").attr("height", "48px");
    cfArrowBoxFill("canvasArrowBtnTop", 90, 48, 16, 4, "left");
    cfArrowBoxFill("canvasArrowBtnMenu", 110, 48, 16, 4, "left");
    cfArrowBoxFill("canvasArrowBtnBack", 80, 48, 16, 4, "left");
    cfArrowBoxStroke("canvasArrowBtnTop", 90, 48, 16, 4, "left", "dimgray");
    cfArrowBoxStroke("canvasArrowBtnMenu", 110, 48, 16, 4, "left", "dimgray");
    cfArrowBoxStroke("canvasArrowBtnBack", 80, 48, 16, 4, "left", "dimgray");
    
    apConfirmForBackToMenu = function() {
        return confirm("<% Response.Write Replace(MSG_COMF001, "{0}", P_CON_TITLE_BROWSER) %>");
    };
    $("#divArrowBtnTop").click(function() {
        if (apConfirmForBackToMenu()) {
            frmTop.submit();
        }
    });
    $("#divArrowBtnMenu").click(function() {
        if (apConfirmForBackToMenu()) {
            frmMenu.submit();
        }
    });
});
// -->
</script>
<%
    
    '--------------------------------------------------
    ' JavaScriptモジュールグローバル変数の定義
    '--------------------------------------------------
%>
<script type="text/javascript">
<!--
var apblnConst_DebugMode = <% cwStr(cfIIf(apblnConst_DebugMode, "true", "false")) %>;
var apstrLogName = "<% cwStr(apstrLogName) %>";
var apintFcMode = <% cwStr(apintFcMode) %>;
var apintDefault_ShoriMode = <% cwStr(apintDefault_ShoriMode) %>;
var apblnIsAspit = <% cwStr(cfIIf(apblnIsAspit, "true", "false")) %>;
var apblnIsTenpo = <% cwStr(cfIIf(apblnIsTenpo, "true", "false")) %>;
var aplngLogonKigyoCd = <% cwStr(aplngLogonKigyoCd) %>;
var apintLogonTenpoCd = <% cwStr(apintLogonTenpoCd) %>;
var apstrLogonUserId = "<% cwStr(apstrLogonUserId) %>";
var apstrServerName = "<% cwStr(apstrServerName) %>";
var P_CON_IMG_BTN_CLOSE_SEARCH_LAYER = "<% cwStr(P_CON_IMG_BTN_CLOSE_SEARCH_LAYER) %>";
var P_CON_IMG_BTN_OPEN_SEARCH_LAYER = "<% cwStr(P_CON_IMG_BTN_OPEN_SEARCH_LAYER) %>";
// -->
</script>
<%
    '--------------------------------------------------
    ' プログラム固有JavaScript
    '--------------------------------------------------
%>
<script type="text/javascript" src="<% cwStr(apstrProgramJs) %>"></script>
<%
    '--------------------------------------------------
    ' 画面別JavaScript
    '--------------------------------------------------
    If apintErrorCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        '画面表示前処理の正常終了時 ⇒ 処理モードに応じてJavaScript定義処理の呼出
        Call asCreateJavascriptHtml_ByShoriMode()
    End If
    
End Sub
%>
