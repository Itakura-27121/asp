<!-- default_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Default()
'************************************************************************
'*  関数名		: Sub asCreateHtml_Default()
'*  機能概要	: 表示画面の制御
'*  引数		: 無し
'*  備考		: 
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
Dim xDivCommandClass
    If cfEqDeviceType(G_CON_DEVICE_PC) Then
		xDivCommandClass = "divCommand divCommandLock"
	Else
		'コマンド部を固定にするとAndroidで端末回転時にボタンが消える為、PCのみ固定とする
		xDivCommandClass = "divCommand"
	End If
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
<link rel="StyleSheet" type="text/css" href="../tgr470/program.css?20150206a">
<!--[if lte IE 9]>
<link rel="StyleSheet" type="text/css" href="<% cwStr(COMMON_LTE_IE9_CSS) %>">
<![endif]-->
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
			<div class="<%=xDivCommandClass %>" style="z-index:11;">
			<!--#INCLUDE FILE="../tgr470/command.asp"-->
			</div>
		</td>
	</tr>
	<tr>
		<td>
			<%'タイトル画面%>
			<div class="divTitle">
				<!--#INCLUDE FILE="../tgr470/title.asp"-->
			</div>
		</td>
	</tr>
	</table>
</div>


<%'▼▼▼ 画面メイン部 ▼▼▼%>
<div class="divMain">	
	<%
	If apintDefault_ErrCd = 0 Then
		
		'--------------------------------------------------
		' 明細画面表示処理(meisai_html.asp)
		'--------------------------------------------------
		'画面表示前処理の正常終了時 ⇒ 処理モードに応じて画面表示
		Select Case apintDefault_ShoriMode

			Case P_CON_SHORI_MODE_MEISAI
				Call asCreateHtml_Meisai()
			
		End Select		
		
	Else
		'画面表示前処理の異常終了時 ⇒ エラーメッセージ表示
		%>
		<!--#INCLUDE FILE="../tgr470/error.asp"-->
		<%
	End If
	%>
</div>



<%'画面リロード用フォーム%>
<form name="frmReload" action="../tgr470/default.asp" method="POST" target="_self" onsubmit="return false">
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


<%If Not cfEqDeviceType(G_CON_DEVICE_PC) Then%>
	<SCRIPT LANGUAGE="JavaScript">
	<!--
	var jScreenWidth = document.body.clientWidth;//画面サイズ

	var jTableWidth = 1170  // 明細のTABLE幅

	var jScreenZoom = jScreenWidth / jTableWidth * 98.5

	document.body.style.zoom=jScreenZoom+'%'
	//-->
	</SCRIPT>	
	
<%End If%>
	
<%
'--------------------------------------------------
' Javascript読み込み(default_js.asp)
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
'*  関数名		: Sub asCreateHtml_Common_Message() 
'*  機能概要	: メッセージ表示用のHTMLを生成する
'*  引数		: 無し
'*  備考		:
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
%>
<div id="idCommonMessageBlock" style="display:none; margin-top:20px; margin-bottom:20px;">
	<div class="forMessage" id="spanJyokenMessage" style="width:900px; text-align:center;"></div>
</div>
<%	
End Sub
%>