<!-- default_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Default()
'************************************************************************
'*  関数名		: Sub asCreateHtml_Default()
'*  機能概要	: 表示画面の制御
'*  引数		: 無し
'*  備考		: 
'*  更新履歴    : Rev 13.6.12 新規作成 by 江崎
'*  　　　　    : Rev 22.1.14 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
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

'--------------------------------------------------
' Javascript読み込み
'--------------------------------------------------
Call asCreateJavascriptHtml_Default
%>

<link rel="StyleSheet" type="text/css" href="<%= TM_CSS%>">
<link rel="StyleSheet" type="text/css" href="../tmfi70/program.css?20130510a">
<title><%= P_CON_TITLE_BROWSER%></title>
</head>
<body>

<%'▼▼▼ 画面ヘッダ部 ▼▼▼%>
<div class="divHeader">
	<table width="100%">
	<tr height="80px">
		<td>
			<%'コマンド画面%>
			<div class="divCommand" style="z-index:11;">
			<!--#INCLUDE FILE="../tmfi70/command.asp"-->
			</div>
		</td>
	</tr>
	<tr>
		<td>
			<%'タイトル画面%>
			<div class="divTitle">
				<!--#INCLUDE FILE="../tmfi70/title.asp"-->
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

			Case P_CON_SHORI_MODE_MEISAI
				'検索部表示
				Call asCreateHtml_Kensaku()
			
		End Select
	Else
		'画面表示前処理の異常終了時 ⇒ エラーメッセージ表示
		%>
		<!--#INCLUDE FILE="../tmfi70/error.asp"-->
		<%
	End If
	%>
</div>


<%'画面リロード用フォーム%>
<form name="frmReload" action="../tmfi70/default.asp" method="POST" target="_self" onsubmit="return false">
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<input type="hidden" id="hidShoriMode" name="hidShoriMode" value>
</form>


<%
'--------------------------------------------------
' 全機能共通HTML読み込み
'--------------------------------------------------
Call csCommonDivHtmlSecond()
'店舗検索用
Call csCreateTenpoSearchLayerHtml_Param(True)
'Call csCreateTenpoSecondSearchHtml()
%>

<%'Ajax処理待ちレイヤー%>
<div id="idAjaxResultBlock" style="display:none">
</div>
<img id="imgAjaxWait" src="<%= G_CON_IMG_ICON_AJAX_WAIT%>">
<div id="idAjaxWaitBlock">&nbsp;</div>
<iframe src="../../common_t/vbs_null.asp" id="idAjaxWaitBlockIFrame"></iframe>

<%'コメンド部のIE6SELECTボックス隠蔽対応%>
<%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
<iframe src="../../common_t/vbs_null.asp" id="idCommandBackgroundIFrame" class="CommandBackgroundIFrame">
</iframe>
<%End If%>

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
'*  更新履歴	: Rev 13.6.12 新規作成 by 江崎
'************************************************************************
%>
<div id="idCommonMessageBlock" style="display:none; margin-top:20px; margin-bottom:20px;">
	<div class="forMessage" id="spanJyokenMessage" style="width:900px; text-align:center;"></div>
</div>
<%	
End Sub
%>