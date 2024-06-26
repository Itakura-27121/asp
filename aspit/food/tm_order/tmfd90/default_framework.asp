<!-- default_framework.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_framework.asp
'*  機能概要    : フレームワーク処理ASP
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

Sub asInitialize_Default()
'************************************************************************
'*  関数名      : Sub asInitialize_Default()
'*  機能概要    : 初期制御処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'*              : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198） by 村山
'************************************************************************
    
    '--------------------------------------------------
    ' セッション処理
    '--------------------------------------------------
    'セッションチェック
    If Not cfValidateSessionAndRedirectLogon(apSpec) Then
        Exit Sub 'リダイレクトされたので終了
    End If
    apstrComType        = Trim(Session("ComType"))
    apstrWkComType      = Trim(Session("wk_ComType"))
    apblnIsAspit        = (apstrComType = CON_ASPIT)
    aplngLogonShiiresakiCd  = cfTryCLng(Trim(Session("wk_ComCd")), 0)
    aplngLogonEigyoshoCd    = cfTryCLng(Trim(Session("wk_BrcCd")), 0)
    apstrLogonUserId        = Trim(Session("LogonId"))
    
    '現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
    Call csCheckUseFunction(SESSION("PROCID"))
    
    
    '--------------------------------------------------
    ' デバッグモード向け共通処理呼出
    '--------------------------------------------------
    Call csCollectDebugInformation(agblnDebugMode, apDebugInformation)
    
    
    '--------------------------------------------------
    ' 処理モード設定
    '--------------------------------------------------
    '前画面からの引継値が存在する場合は取得
    If Trim(CStr(Request("hidShoriMode"))) <> "" Then
        aplngDefault_ShoriMode = CLng(Trim(CStr(Request("hidShoriMode"))))
    End If
    If Trim(CStr(Request("hidShoriModeCSV"))) <> "" Then
        aplngDefault_ShoriMode = CLng(Trim(CStr(Request("hidShoriModeCSV"))))
    End If
    
    
    '--------------------------------------------------
    ' 画面表示前処理実行
    '--------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    Set apPageMoveUtil = New PageMoveUtil
    'DB接続
    If cfConnectDatabase Then
        If Not cfValidateLoginStatus() Then
            Call cfCloseDatabase
            Exit Sub 'リダイレクトされたので終了
        End If
        
        'タイトルの初期化処理
        Call asInitTitle_ByShoriMode()
        '処理モードによって行う処理を制御
        Call asInitialize_ByShoriMode()
        
        'DB接続解除
        Call cfCloseDatabase
        
    Else
        'DB接続エラー
        aplngResultCode = G_CON_RESULT_CODE_NG
    End If
    
    '--------------------------------------------------
    ' HTML生成処理実行
    '--------------------------------------------------
    Call asCreateHtml_Default()
    Set apPageMoveUtil = Nothing
    Set apRequestDataMap = Nothing
    
End Sub


Sub asCreateHtml_Default()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Default()
'*  機能概要    : HTML作成制御処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : ----------
'************************************************************************
Dim xDivHeaderWidth
Dim xDivCommandClass
    If cfEqDeviceType(G_CON_DEVICE_PC) Then
        xDivHeaderWidth = "99%"
        xDivCommandClass = "divCommand divCommandLock"
    Else
        'ヘッダ部幅を100%にするとiPadで端末回転時に拡大されていく為、PCのみ99%とする
        xDivHeaderWidth = P_CON_MOBILE_HEADER_WIDTH
        'コマンド部を固定にするとAndroidで端末回転時にボタンが消える為、PCのみ固定とする
        xDivCommandClass = "divCommand"
    End If

    '--------------------------------------------------
    ' 初期表示制御処理
    '--------------------------------------------------
    Call asInitialize_IsDisplayCommandButton()
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta http-equiv="Pragma" content="no-cache">
<meta http-equiv="Cache-Control" content="no-cache">
<meta http-equiv="Expires" content="0">
<%
'--------------------------------------------------
' CSS読み込み（全機能共通、機能別、プログラム固有）
'--------------------------------------------------
Call csIncludeCommonCssHtmlHeader()
%>
<link rel="StyleSheet" type="text/css" href="<% cwStr(apSpec.strSystemCss) %>">
<link rel="StyleSheet" type="text/css" href="<% cwStr(apSpec.strProgramCss) %>">
<!--[if lte IE 9]>
<link rel="StyleSheet" type="text/css" href="<% cwStr(COMMON_LTE_IE9_CSS) %>">
<![endif]-->
<title><% cwStr(apSpec.strTitleBrowser)%></title>
</head>
<body>

<%'▼▼▼ 画面ヘッダ部 ▼▼▼%>
<div class="divHeader">
    <table width="<% cwStr(xDivHeaderWidth) %>">
    <tr height="80px">
        <td>
            <%'コマンド画面%>
            <div class="<% cwStr(xDivCommandClass) %>" style="z-index:11;">
                <% Call asCreateHtml_Command() %>
            </div>
        </td>
    </tr>
    <tr>
        <td>
            <%'タイトル画面%>
            <div class="divTitle">
                <% Call asCreateHtml_Title() %>
            </div>
        </td>
    </tr>
    </table>
</div>

<%
'デバッグモード向け共通処理呼出
Call csWriteHtmlDebugInformation(agblnDebugMode, apDebugInformation)
%>

<%'▼▼▼ 画面メイン部 ▼▼▼%>
<div class="divMain">
    <%
    If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        '画面表示前処理の正常終了時 ⇒ 処理モードに応じて画面表示
        Call asCreateHtml_ByShoriMode()
    Else
        '画面表示前処理の異常終了時 ⇒ エラーメッセージ表示
        %>
<div style="width:900px; margin-top:150px; margin-bottom:150px;">
    <div class="forMessage" style="text-align:center;"><% Response.Write afGetMessage(aplngResultCode) %></div>
</div>
        <%
    End If
    %>
</div>
<input type="hidden" id="strLogName" value="<% cwStr(agstrLogName) %>" />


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
Call asCreateJavascriptHtml_Default
%>
</body>
</html>
<%
End Sub


Sub asCreateJavascriptHtml_Default()
'************************************************************************
'*  機能概要    : JavaScript定義制御処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : ----------
'************************************************************************
    
    '--------------------------------------------------
    ' 全機能共通JavaScript
    '--------------------------------------------------
    Call csIncludeCommonJavaScriptHtml()
    Call csWriteJavaScriptDebugInformation(agblnDebugMode, apDebugInformation)
    
    '--------------------------------------------------
    ' JavaScriptモジュールグローバル変数の定義
    '--------------------------------------------------
%>
<script type="text/javascript">
<!--
var agblnDebugMode = <% cwStr(cfIIf(agblnDebugMode, "true", "false")) %>;
var agstrLogName = "<% cwStr(agstrLogName) %>";
var aplngDefault_ShoriMode = <% cwStr(aplngDefault_ShoriMode) %>;
var apblnIsAspit = <% cwStr(cfIIf(apblnIsAspit, "true", "false")) %>;
var aplngMstReferType = <% cwStr(aplngMstReferType) %>;
var apblnFlagMaintenanceOnly = <% cwStr(cfIIf(apblnFlagMaintenanceOnly, "true", "false")) %>;
var aplngLogonShiiresakiCd = <% cwStr(aplngLogonShiiresakiCd) %>;
var aplngLogonEigyoshoCd = <% cwStr(aplngLogonEigyoshoCd) %>;
var apstrLogonUserId = "<% cwStr(apstrLogonUserId) %>";
var apstrServerName = "<% cwStr(apstrServerName) %>";
var P_CON_IMG_BTN_CLOSE_SEARCH_LAYER = "<% cwStr(P_CON_IMG_BTN_CLOSE_SEARCH_LAYER) %>";
var P_CON_IMG_BTN_OPEN_SEARCH_LAYER = "<% cwStr(P_CON_IMG_BTN_OPEN_SEARCH_LAYER) %>";
var PROCID = "<% cwStr(SESSION("PROCID")) %>";
// -->
</script>
<%
    '--------------------------------------------------
    ' プログラム固有JavaScript
    '--------------------------------------------------
%>
<script type="text/javascript" src="<% cwStr(apSpec.strProgramJs) %>"></script>
<%
    '--------------------------------------------------
    ' 画面別JavaScript
    '--------------------------------------------------
    If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        '画面表示前処理の正常終了時 ⇒ 処理モードに応じてJavaScript定義処理の呼出
        Call asCreateJavascriptHtml_ByShoriMode()
    End If
    
End Sub
%>
