<!-- default_html.asp -->
<%
Response.Charset = "Shift_JIS"

Sub asCreateHtml_Default()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Default()
'*  機能概要    : 表示画面の制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.13 新規作成 by安田
'*              : Rev 16.11.2  共通関数の引数変更対応 by 吉村
'************************************************************************
Dim xDivHeaderWidth
Dim xDivCommandClass
	If cfEqDeviceType(G_CON_DEVICE_PC) Then
		xDivHeaderWidth = "100%"
		xDivCommandClass = "divCommand divCommandLock"
	ElseIf cfEqDeviceType(G_CON_DEVICE_IPHONE) Or cfEqDeviceType(G_CON_DEVICE_ANDROID_PHONE) Then
		'ヘッダ部幅を100%にするとiPhoneで端末回転時に拡大されていく為、PCのみ100%とする
		xDivHeaderWidth = "300px"
		'コマンド部を固定にするとAndroidで端末回転時にボタンが消える為、PCのみ固定とする
		xDivCommandClass = "divCommand"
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

<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no" />
<%
'--------------------------------------------------
' CSS読み込み（全機能共通、機能別、プログラム固有）
'--------------------------------------------------
Call csIncludeCommonCssHtmlHeader()
%>
<link rel="StyleSheet" type="text/css" href="<%= apSpec.strSystemCss %>">
<link rel="StyleSheet" type="text/css" href="<%= apSpec.strProgramCss %>">
<title><%= apSpec.strTitleBrowser%></title>

<%If Not cfEqDeviceType(G_CON_DEVICE_PC) Then
	'PC以外の端末%>
	<link rel="StyleSheet" type="text/css" href="<%= ORDER_STYLESHEET%>">
	<script src="../../common/javascript/jquery.js"></script>
	<script src="../../common/javascript/tablet.js"></script>
	<script src="../../common/javascript/ecl.js"></script>
	<%	'common_t用CSS・JavaScript読込
	Call csIncludeCommonJavascriptHtmlHeader()%>

<%End If%>

</head>
<body>

<%'▼▼▼ 画面ヘッダ部 ▼▼▼%>
<div class="divHeader">
    <table width="<% = xDivHeaderWidth %>">
	<%If  cfEqDeviceType(G_CON_DEVICE_IPHONE) Or cfEqDeviceType(G_CON_DEVICE_ANDROID_PHONE) Then%>			
	<%'ｽﾏｰﾄﾌｫﾝ端末%>
	<tr height="50px">
		<td>
			<table width="<% = xDivHeaderWidth %>">
				<colgroup>
					<col width="60px">
					<col width="*">
				</colgroup>
				<tr>
				<td class="cell_left">
					<div id="divCloseBtn" style="; width:55px; height:36px; position:relative; top:0px; left:0px;">
						<canvas id="cvsTopBtn" width="80px" height="36px"></canvas>
						<font class="arrowBtn" onclick="if(afAskEnd()){frmLogin.submit();}">トップ</font>
						<script>
						<!--
						cfArrowBoxFill("cvsTopBtn", 70, 36, 9, 4, "left");
						cfArrowBoxStroke("cvsTopBtn", 70, 36, 9, 4, "left", "black");
						-->
						</script>
					</div>
				</td>
                <% If Session("MenuId") <> "" Then %>
				    <td class="cell_left">
					    <div id="divCloseBtn2" style=";width:75px; height:36px; position:relative; top:0px; left:0px;">
						    <canvas id="cvsMenuBtn" width="75px" height="36px"></canvas>
						    <font class="arrowBtn" onclick="if(afAskEnd()){frmMenu.submit();}">メニュー</font>
						    <script>
						    <!--
						    cfArrowBoxFill("cvsMenuBtn", 75, 36, 9, 4, "left");
						    cfArrowBoxStroke("cvsMenuBtn", 75, 36, 9, 4, "left", "black");
						    -->
						    </script>
					    </div>
				    </td>
                <%End If%>
				</tr>
			</table>

			<!--ﾒﾆｭｰ画面に戻る-->
			<form name="frmMenu" action="../../../food/menu/default.asp?hidMenuType=<% = Session("WK_ComType") %>" method="POST" target="_parent" onsubmit="return false">
			</form>
			<!--ﾛｸﾞｲﾝID入力画面に戻る-->
			<form action="<% = Application("Food_To_Portal") %>" method="POST" name="frmLogin" target="_parent" onsubmit="return false;"></form>

	<%ElseIf cfEqDeviceType(G_CON_DEVICE_IPAD) Or cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET)Then%>
	<%'ﾀﾌﾞﾚｯﾄ端末%>
	<tr height="60px">
		<td>
			<table width="<% = xDivHeaderWidth %>" style="margin:0px 10px;">
				<colgroup>
					<col width="70px">
					<col width="*">
				</colgroup>
				<tr>
				<td align="left">
					<div id="divCloseBtn" style="; width:70px; height:48px; position:relative; top:0px; left:0px;">
						<canvas id="cvsTopBtn" width="90px" height="48px"></canvas>
						<font class="arrowBtn" onclick="if(afAskEnd()){frmLogin.submit();}">トップ</font>
						<script>
						<!--
						cfArrowBoxFill("cvsTopBtn", 90, 48, 16, 4, "left");
						cfArrowBoxStroke("cvsTopBtn", 90, 48, 16, 4, "left", "black");
						-->
						</script>
					</div>
				</td>
                <% If Session("MenuId") <> "" Then %>
				    <td align="left">
					    <div id="divCloseBtn2" style=";width:95px; height:48px; position:relative; top:0px; left:0px;">
						    <canvas id="cvsMenuBtn" width="95px" height="48px"></canvas>
						    <font class="arrowBtn" onclick="if(afAskEnd()){frmMenu.submit();}">メニュー</font>
						    <script>
						    <!--
						    cfArrowBoxFill("cvsMenuBtn", 94, 48, 16, 4, "left");
						    cfArrowBoxStroke("cvsMenuBtn", 94, 48, 16, 4, "left", "black");
						    -->
						    </script>
					    </div>
				    </td>
                <%End If%>
				</tr>
			</table>
			
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<% = Session("WK_ComType") %>" method="POST" name="frmMenu" target="_parent"></form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<% = Application("Food_To_Portal") %>" method="POST" name="frmLogin" target="_parent" onsubmit="return false;"></form>

	<%Else%>
	<%'PC%>
	<tr height="80px">
		<td>
			<%'コマンド画面%>
		    <div class="<% = xDivCommandClass %>" style="z-index:11;">
			<!--#INCLUDE FILE="../thf010/command.asp"-->
			</div>
	<%End If%>
		</td>
	</tr>
	<tr>
		<td>
			<%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
				<%'タイトル画面%>
				<div class="divTitle">
					<!--#INCLUDE FILE="../thf010/title.asp"-->
				</div>
			<%End If%>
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
				If  cfEqDeviceType(G_CON_DEVICE_IPHONE) Or cfEqDeviceType(G_CON_DEVICE_ANDROID_PHONE) Then
					'ｽﾏｰﾄﾌｫﾝ端末
					Call asMakeMeisaiHTML_SmartPhone()
				ElseIf cfEqDeviceType(G_CON_DEVICE_IPAD) Or cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET)Then
					'ﾀﾌﾞﾚｯﾄ端末
					Call asCreateHtml_Tablet()
				Else
					'PC
					Call asCreateHtml_Meisai()
				End If
		End Select
	Else
		'画面表示前処理の異常終了時 ⇒ エラーメッセージ表示
		%>
		<!--#INCLUDE FILE="../thf010/error.asp"-->
		<%
	End If
	%>
</div>

<%'画面リロード用フォーム%>
<form name="frmReload" action="./default.asp" method="POST" target="_self" onsubmit="return false">
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<input type="hidden" id="hidShoriMode" name="hidShoriMode" value>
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
'*  引数        : 
'*  備考        :
'*  更新履歴    : Rev 13.11.13 新規作成 by安田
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
'*  更新履歴    : Rev 13.11.13 新規作成 by安田
'************************************************************************
%>
<div style="margin-top:20px; margin-bottom:20px;">
	<div class="forMessage" style="width:900px; text-align:center;"><%= vMessage %></div>
</div>
<%
End Sub
%>
