<!-- default_html.asp -->

<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Default()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Default()
'*  機能概要    : 表示画面の制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.9.11  新規作成 by 原田
'*              : Rev 14.8.25  店舗別食材取扱終了設定の追加 by 吉村
'*              : Rev 16.2.22  No.15_015 食材ステータス管理 画面遷移制御追加 by 末永
'*              : Rev 21.12.20 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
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
<link rel="StyleSheet" type="text/css" href="<%= TA_CSS %>">
<link rel="StyleSheet" type="text/css" href="tmf260.css?20211221a">
<title><%= P_CON_TITLE_BROWSER%></title>
</head>
<body onunload="asClosePopup();">

<%'▼▼▼ 画面ヘッダ部 ▼▼▼%>
<div class="divHeader">
    <table width="<% = xDivHeaderWidth %>">
	<tr height="80px">
		<td>
			<%'コマンド画面%>
		    <div class="<% = xDivCommandClass %>" style="z-index:11;">
			<!--#INCLUDE FILE="command.asp"-->
			</div>
		</td>
	</tr>
	<tr>
		<td>
			<%'タイトル画面%>
			<div class="divTitle">
				<!--#INCLUDE FILE="title.asp"-->
			</div>
		</td>
	</tr>
	</table>
</div>

<%
'デバッグモード向け共通処理呼出
Call csWriteHtmlDebugInformation(apblnConst_DebugMode, apDebugInformation)
%>

<%
'--------------------------------------------------
' Javascript読み込み
'--------------------------------------------------
Call asCreateJavascriptHtml_Default
%>

<%'▼▼▼ 画面メイン部 ▼▼▼%>
<div class="divMain">
	<%
	If apintDefault_ErrCd = 0 Then
		'画面表示前処理の正常終了時 ⇒ 処理モードに応じて画面表示
		Select Case apintDefault_ShoriMode
			Case P_CON_SHORI_MODE_MEISAI
				Call asCreateHtml_Meisai()
			Case P_CON_SHORI_MODE_COPY
				Call asCreateHtml_Copy()
			'※処理モードが増えた場合はCase句を増やしてください
			'※処理モードが減った場合はCase句を減らしてください
			'※処理モードが１つでも、Select判定は残してください
		End Select
	Else
		'画面表示前処理の異常終了時 ⇒ エラーメッセージ表示
		%>
		<!--#INCLUDE FILE="error.asp"-->
		<%
	End If
	%>
</div>


<%'画面リロード用フォーム%>
<form name="frmReload" action="default.asp" method="POST" target="_self" onsubmit="return false">
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<input type="hidden" id="hidShoriMode"          name="hidShoriMode" value>          <!--処理モード-->
	<input type="hidden" id="hidCopyKigyo"          name="hidCopyKigyo" value>          <!--企業CD-->
	<input type="hidden" id="hidCopyUnit"           name="hidCopyUnit" value>           <!--単位-->
	<input type="hidden" id="hidCopyGyotaiTenpo"    name="hidCopyGyotaiTenpo" value>    <!--業態名・店舗名-->
	<input type="hidden" id="hidCopyHacchu"         name="hidCopyHacchu" value>         <!--発注分類-->
	<input type="hidden" id="hidShowFlg"            name="hidShowFlg" value>            <!--業務区分表示ﾌﾗｸﾞ-->	
</form>

<form action="../../tm_order/tmfk00/default.asp" method="post" name="formSubmitTMFK00" target="WindowTMFK00" id="formSubmitTMFK00">
<!-- 更新用引き継ぎ項目 -->
    <input type="hidden" name="hidStartMode"	id="hidStartMode_TMFK00"	value="">
    <input type="hidden" name="hidPopupMotoId"	id="hidPopupMotoId_TMFK00"	value="">
</form>

<%
'全機能共通HTML読み込み
Call csCommonDivHtmlSecond()	'共通使用DIV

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
'*  関数名      : Sub asCreateHtml_Common_Message() 
'*  機能概要    : メッセージ表示用のHTMLを生成する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.09.11 新規作成 by 原田
'************************************************************************
%>
<!--【prototype】▼メッセージ表示部DIV▼--><br>
<div id="idCommonMessageBlock" style="display:none; margin-top:20px; margin-bottom:20px;">
	<div class="forMessage" id="spanJyokenMessage" style="width:880px; text-align:center;"></div>
</div>
<%
End Sub

Sub asCreateHtml_CreateMessageHtml(ByVal vMessage)
'************************************************************************
'*  関数名      : Sub asCreateHtml_CreateMessageHtml
'*  機能概要    : メッセージ表示HTMLを出力
'*  引数        : ByVal vMessage : メッセージ(IN)
'*  備考        : 
'*  更新履歴    : Rev 13.09.11 新規作成 by 原田
'************************************************************************
%>
<div style="margin-top:20px; margin-bottom:20px;">
	<div class="forMessage" style="width:880px; text-align:center;"><%= vMessage %></div>
</div>
<%
End Sub
%>
