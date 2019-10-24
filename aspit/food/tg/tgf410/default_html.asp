<!-- default_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Default()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Default()
'*  機能概要    : 表示画面の制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'*			    : Rev 15.2.5  在庫照会からの遷移機能追加 by 末永
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta http-equiv="Pragma" content="no-cache">
<meta http-equiv="Cache-Control" content="no-cache">
<meta http-equiv="Expires" content="0">
<%
'--------------------------------------------------
' CSS読み込み（全機能共通、機能別、プログラム固有）
'--------------------------------------------------
Call csIncludeCommonCssHtmlHeader()
%>
<link rel="StyleSheet" type="text/css" href="<%= TG_CSS%>">
<link rel="StyleSheet" type="text/css" href="../../tm/tmf310/tmf310.css?20130724a">
<link rel="StyleSheet" type="text/css" href="../tgf410/tgf410.css?20150903a">

<title><%= P_CON_TITLE_BROWSER%></title>
</head>
<body>

<%'▼▼▼ 画面ヘッダ部 ▼▼▼%>
<div class="divHeader">
    <%If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
	    <table width="100%">
    <%Else 'ヘッダ部幅を100%にするとiPadで端末回転時に拡大されていく為、PCのみ100%とする 2013/07/09 田坂 %>
	    <table width="800px">
    <%End If %>
	<tr height="80px">
		<td>
			<%'コマンド画面%>
            <%If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
			    <div class="divCommand" style="z-index:11;">
            <%Else 'コマンド部を固定にするとAndroidで端末回転時にボタンが消える為、PCのみ固定とする 2013/07/09 田坂 %>
			    <div style="z-index:11;">
            <%End If %>
			<!--#INCLUDE FILE="../tgf410/command.asp"-->
			</div>
		</td>
	</tr>
	<tr>
		<td>
			<%'タイトル画面%>
			<div class="divTitle">
				<!--#INCLUDE FILE="../tgf410/title.asp"-->
			</div>
		</td>
	</tr>
	</table>
</div>


<%'▼▼▼ 画面メイン部 ▼▼▼%>
<div class="divMain">
	<%
	If apintDefault_ErrCd = 0 Then
		'画面表示前処理の正常終了時 ⇒ 処理モードに応じて画面表示
		Select Case apintDefault_ShoriMode
			Case P_CON_SHORI_MODE_MEISAI, P_CON_SHORI_MODE_TRANSIT
				Call asCreateHtml_Meisai()
				
		End Select
	Else
		'画面表示前処理の異常終了時 ⇒ エラーメッセージ表示
		%>
		<!--#INCLUDE FILE="../tgf410/error.asp"-->
		<%
	End If
	%>
</div>


<%'画面リロード用フォーム%>
<form name="frmReload" action="../tgf410/default.asp" method="POST" target="_self" onsubmit="return false">
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<input type="hidden" id="hidShoriMode" name="hidShoriMode" value>
	<input type="hidden" id="hidTransitFlag"    name="hidTransitFlag"   value="<%=cfRequestToCStr("TransitFlag")%>">	
	<input type="hidden" id="hidSeisanbi"        name="hidSeisanbi"       value="<%=cfRequestToCStr("seisanbi")%>">
	<input type="hidden" id="hidtempo"          name="hidtempo"         value="<%=apintTenpoIndex%>">
	<input type="hidden" id="hidbumon"          name="hidbumon"         value="<%=cfRequestToCLng("bumon", 0)%>">
	<input type="hidden" id="hidShokuzaiCd"		name="hidShokuzaiCd"	value="<%=cfRequestToCStr("ShokuzaiCd")%>">	
</form>


<%
'全機能共通HTML読み込み
' ⇒二番目のレイヤを使う場合は「csCommonDivHtmlSecond」に変更してください
Call csCommonDivHtml()
%>

<%'Ajax処理待ちレイヤー%>
<div id="idAjaxResultBlock" style="display:none">
</div>
<img id="imgAjaxWait" src="<%= G_CON_IMG_ICON_AJAX_WAIT%>">
<div id="idAjaxWaitBlock">&nbsp;</div>


<%'コメンド部のIE6SELECTボックス隠蔽対応%>
<%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
<iframe src="../../common_t/vbs_null.asp" id="idCommandBackgroundIFrame" class="CommandBackgroundIFrame">
</iframe>
<%End If%>

<%
'--------------------------------------------------
' Javascript読み込み
'--------------------------------------------------
Call asCreateJavascriptHtml_Default
Call asCreateJavascriptHtml_AjaxRecipeCommon()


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
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'************************************************************************
%>
<div id="idCommonMessageBlock" style="display:none; margin-top:20px; margin-bottom:20px;">
	<div class="forMessage" id="spanJyokenMessage" style="width:900px; text-align:center;"></div>
</div>
<%
End Sub

Sub asCreateHtml_CreateMessageHtml(ByVal vMessage)
'************************************************************************
'*  関数名      : Sub asCreateHtml_CreateMessageHtml
'*  機能概要    : メッセージ表示HTMLを出力
'*  引数        : ByVal vMessage : メッセージ(IN)
'*  備考        : 
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'************************************************************************
%>
<div style="margin-top:20px; margin-bottom:20px;">
	<div class="forMessage" style="width:900px; text-align:center;"><%= vMessage %></div>
</div>
<%
End Sub
%>
