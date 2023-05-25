<!-- default_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Default()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Default()
'*  機能概要    : 表示画面の制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.10.23 新規作成 by 内田
'*              : Rev 14.6.4   追加配送設定機能追加 by 内田
'*              : Rev 15.3.26 文言変更・追加対応 by 内田
'*              : Rev 20.10.29 No.134 配送確認カレンダー画面のタブレット対応（s-1057） by 鈴木
'*              : Rev 23.5.11 V2A9-339 配送締時間設定（臨時）へのアラート機能追加(s-1150) by 村山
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
<link rel="StyleSheet" type="text/css" href="<%= TM_CSS %>">
<link rel="StyleSheet" type="text/css" href="../tmfb70/tmfb70.css?20150326">
<title><%= P_CON_TITLE_BROWSER%></title>
</head>
<body>

<%'▼▼▼ 画面ヘッダ部 ▼▼▼%>
<div class="divHeader">
    <table width="<% = xDivHeaderWidth %>">
	<tr height="80px">
		<td>
			<%'コマンド画面%>
		    <div class="<% = xDivCommandClass %>" style="z-index:11;">
			<!--#INCLUDE FILE="../tmfb70/command.asp"-->
			</div>
		</td>
	</tr>
	<tr>
		<td>
			<%'タイトル画面%>
			<div class="divTitle">
				<!--#INCLUDE FILE="../tmfb70/title.asp"-->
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
			Case P_CON_SHORI_MODE_COPY
				Call asCreateHtml_Copy()
			
			'※処理モードが増えた場合はCase句を増やしてください
			'※処理モードが減った場合はCase句を減らしてください
			'※処理モードが１つでも、Select判定は残してください
		End Select
	Else
		'画面表示前処理の異常終了時 ⇒ エラーメッセージ表示
		%>
		<!--#INCLUDE FILE="../tmfb70/error.asp"-->
		<%
	End If
	%>
</div>


<%'画面リロード用フォーム%>
<form name="frmReload" action="./default.asp" method="POST" target="_self" onsubmit="return false">
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<input type="hidden" id="hidShoriMode"      name="hidShoriMode"     value="">
	<input type="hidden" id="hidFukushaKbn"     name="hidFukushaKbn"    value="">
	<input type="hidden" id="hidRTenpoKbn"      name="hidRTenpoKbn"     value="">
	<input type="hidden" id="hidRBumonCD"       name="hidRBumonCD"      value="">
	<input type="hidden" id="hidRJChikuCD"      name="hidRJChikuCD"     value="">
	<input type="hidden" id="hidRTenpoCD"       name="hidRTenpoCD"      value="">
	<input type="hidden" id="hidRHaisoCD"       name="hidRHaisoCD"      value="">
	<input type="hidden" id="hidRSelfName"      name="hidRSelfName"     value="">
	<input type="hidden" id="hidCopyUpdResult"  name="hidCopyUpdResult" value="">
	<input type="hidden" id="hidRTuikaHaisoKbn" name="hidRTuikaHaisoKbn" value="">
</form>

<!--配送・締時間設定(臨時)画面遷移 -->
<form name="frmShimejikan_Sp" action="../tmfb80/default.asp" method="POST" target="_self" onsubmit="return false">
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<input type="hidden" id="hidBackUrl"     name="hidBackUrl" value="tmfb70">
</form>

<!--配送確認ｶﾚﾝﾀﾞ -->
<form name="frmCheckCalendar" action="<%= LOAD_MAPPATH_2 %>/food/master/tmrc00" method="GET" target="_self" onsubmit="return false">
	<input type="hidden" id="hidBackUrl" name="hidBackUrl" value="tmfb70">
</form>

<%
'全機能共通HTML読み込み
' ⇒二番目のレイヤが不要な場合は「csCommonDivHtml」に変更してください
Call csCommonDivHtmlSecond()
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
'*  更新履歴    : Rev 13.10.23 新規作成 by 内田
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
'*  更新履歴    : Rev 13.10.23 新規作成 by 内田
'************************************************************************
%>
<div style="margin-top:50px; margin-bottom:50px;">
	<div class="forMessage" style="width:900px; text-align:center;"><%= vMessage %></div>
</div>
<%
End Sub

Sub asCreateHtml_CreateAlertMessageHtml(ByVal vArrayKihon, ByVal vArrayRinji, ByVal vBtnShoriKbn)
'************************************************************************
'*  関数名      : Sub asCreateHtml_CreateAlertMessageHtml
'*  機能概要    : メッセージ表示HTMLを出力
'*  引数        : ByVal vArrayKihon   　: 基本設定の配列
'*              : ByVal vArrayRinji     : 臨時設定の配列
'*              : ByVal vBtnShoriKbn    : 0:更新処理　1:個別設定削除処理
'*  備考        : 
'*  更新履歴    : Rev 23.5.11 新規作成 V2A9-339 配送締時間設定（臨時）へのアラート機能追加(s-1150) by 村山
'************************************************************************
    Dim xIdx
%>
<div>
    <%For xIdx = 0 to 6 %>
    <input type="hidden" id="hidAlertData_Kihon_<%=xIdx %>" value="<%=vArrayKihon(xIdx) %>">
    <%Next %>
    <%For xIdx = 0 to 6 %>
    <input type="hidden" id="hidAlertData_Rinji_<%=xIdx %>" value="<%=vArrayRinji(xIdx) %>">
    <%Next %>
    <input type="hidden" id="hidBtnShoriKbn" value="<%=vBtnShoriKbn %>">
</div>
<%
End Sub
%>
