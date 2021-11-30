<!-- default_html.asp -->
<%
Response.Charset = "Shift_JIS"

Sub asCreateHtml_Head()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Head()
'*  機能概要    : <head>タグの生成
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'*              : Rev 17.9.27  No.17_055 シフト休憩対応（s-759） 休憩時間入力対応 by 吉村
'*              : Rev 21.11.30 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No16 by 吉村
'************************************************************************
Dim xCssFile
    If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
        xCssFile = "program_tablet.css"
    Else
        xCssFile = "program.css"
    End If
%>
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
<link rel="StyleSheet" type="text/css" href="<%= TB_CSS %>">
<link rel="StyleSheet" type="text/css" href="../tef210/<% = xCssFile %>?20211130a">
<title><%= P_CON_TITLE_BROWSER%></title>
</head>
<%
End Sub

Sub asCreateHtml_Default()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Default()
'*  機能概要    : 表示画面の制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
Dim xDivHeaderWidth
Dim xDivCommandClass
    If cfEqDeviceType(G_CON_DEVICE_PC) Then
        xDivHeaderWidth = "100%"
        xDivCommandClass = "divCommand divCommandLock"
    Else
        'ヘッダ部幅を100%にするとiPadで端末回転時に拡大されていく為、PCのみ100%とする
        xDivHeaderWidth = "800px"
        'コマンド部を固定にするとAndroidで端末回転時にボタンが消える為、PCのみ固定とする
        xDivCommandClass = "divCommand"
    End If
%>
<html>
<% Call asCreateHtml_Head() %>
<body>

<%'▼▼▼ 画面ヘッダ部 ▼▼▼%>
<div class="divHeader">
    <table width="<% = xDivHeaderWidth %>">
    <tr height="80px">
        <td>
            <%'コマンド画面%>
            <div class="<% = xDivCommandClass %>" style="z-index:11;">
            <!--#INCLUDE FILE="../tef210/command.asp"-->
            </div>
        </td>
    </tr>
    <tr>
        <td>
            <%'タイトル画面%>
            <div class="divTitle">
                <!--#INCLUDE FILE="../tef210/title.asp"-->
            </div>
        </td>
    </tr>
    </table>
</div>

<%
'デバッグモード向け共通処理呼出
Call csWriteHtmlDebugInformation(apblnConst_DebugMode, apDebugInformation)
%>

<%'▼▼▼ 画面メイン部 ▼▼▼%>
<div class="divMain">
    <%
    If apintDefault_ErrCd = 0 Then
        '画面表示前処理の正常終了時 ⇒ 処理モードに応じて画面表示
        Select Case apintDefault_ShoriMode
            Case P_CON_SHORI_MODE_MEISAI
                Call asCreateHtml_Meisai()
        End Select
    Else
        '画面表示前処理の異常終了時 ⇒ エラーメッセージ表示
        %>
        <!--#INCLUDE FILE="../tef210/error.asp"-->
        <%
    End If
    %>
</div>
<input type="hidden" id="strLogName" value="<%= apstrLogName %>" />


<%'画面リロード用フォーム%>
<form name="frmReload" action="./default.asp" method="POST" target="_self" onsubmit="return false">
    <%'セッションチェック用hidden項目%>
    <%Call csSessionCheck_hiddenHtml()%>
    <input type="hidden" id="hidShoriMode" name="hidShoriMode" value>
</form>


<%
'全機能共通HTML読み込み
Call csCommonDivHtml()
%>

<%'Ajax処理待ちレイヤー%>
<div id="idAjaxResultBlock" style="display:none">
</div>
<img id="imgAjaxWait" src="<%= G_CON_IMG_ICON_AJAX_WAIT%>">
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
%>




<%
Sub asCreateHtml_Common_Message()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Common_Message() 
'*  機能概要    : メッセージ表示用のHTMLを生成する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
%>
<div id="idCommonMessageBlock" style="display:none; margin-top:20px; margin-bottom:20px;">
    <div class="forMessage" id="spanJyokenMessage" style="width:900px; text-align:center;"></div>
</div>
<%
End Sub
%>
