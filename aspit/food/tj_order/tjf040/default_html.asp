<!-- default_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Default()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Default()
'*  機能概要    : 表示画面の制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.2.12  新規作成 by 内田
'************************************************************************
Dim xDivHeaderWidth
Dim xDivCommandClass
	If cfEqDeviceType(G_CON_DEVICE_PC) Then
		'ヘッダ部幅を100%にするとiPadで端末回転時に拡大されていく為、PCのみ100%とする
		xDivHeaderWidth = "100%"
		'コマンド部を固定にするとAndroidで端末回転時にボタンが消える為、PCのみ固定とする
		xDivCommandClass = "divCommand divCommandLock"
	ElseIf cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		xDivHeaderWidth = "300px"
		xDivCommandClass = "divCommand"
	Else
		xDivHeaderWidth = "800px"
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
<meta name="apple-mobile-web-app-capable" content="yes">
<meta name="apple-mobile-web-app-status-bar-style" content="black">

<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no" />
<%
'--------------------------------------------------
' CSS読み込み（全機能共通、機能別、プログラム固有）
'--------------------------------------------------
Call csIncludeCommonCssHtmlHeader()
%>
<link rel="StyleSheet" type="text/css" href="<%= TJ_CSS %>">
<link rel="StyleSheet" type="text/css" href="../tjf040/tjf040.css?20140403a">
<title><%= P_CON_TITLE_BROWSER%></title>

<%If Not cfEqDeviceType(G_CON_DEVICE_PC) Then
	'PC以外の端末%>
	<link rel="StyleSheet" type="text/css" href="<%= REFER_STYLESHEET%>">
	<script src="../../common/javascript/jquery.js"></script>
	<script src="../../common/javascript/tablet.js"></script>
	<script src="../../common/javascript/ecl.js"></script>
	<%	'common_t用CSS・JavaScript読込
	Call csIncludeCommonJavascriptHtmlHeader()
    If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_TABLET Then
        Call csHTMLiScrollScript(56, 56)
        apstrPaddin_Top = "56px"
    Else
        Call csHTMLiScrollScript(42, 35)
        apstrPaddin_Top = "42px"
    End If
%>

<%End If%>
</head>
<body>

<%'▼▼▼ 画面ヘッダ部 ▼▼▼%>
<%If cfEqDeviceType(G_CON_DEVICE_TABLET) Then %>
    <%'ﾀﾌﾞﾚｯﾄ端末%>
	<div id="iddivCommand">
	<script type="text/javascript">
		//Ajax処理
		$("#iddivCommand").load("../tjf040/ajax_multidevice.asp"
		, {
			Phase               : <%= P_CON_PHASE_COMMAND1 %>
		}
		, function (text, status, request) {
		});
	</script>
    </div>
<%ElseIf cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then %>
    <%'ｽﾏｰﾄﾌｫﾝ端末%>
	<div id="iddivCommand">
	<script type="text/javascript">
		//Ajax処理
		$("#iddivCommand").load("../tjf040/ajax_multidevice.asp"
		, {
			Phase               : <%= P_CON_PHASE_COMMAND1 %>
		}
		, function (text, status, request) {
		});
	</script>
    </div>
<%Else %>
    <%'PC端末%>
    <div class="divHeader">
        <table width="<% = xDivHeaderWidth %>">
	    <tr height="80px">
		    <td>
			    <%'コマンド画面%>
		        <div class="<% = xDivCommandClass %>" style="z-index:11;">
			    <!--#INCLUDE FILE="../tjf040/command.asp"-->
			    </div>
		    </td>
	    </tr>
	    <tr>
		    <td>
			    <%'タイトル画面%>
			    <div class="divTitle">
				    <!--#INCLUDE FILE="../tjf040/title.asp"-->
			    </div>
		    </td>
	    </tr>
	    </table>
    </div>
<%End If %>

<%
'デバッグモード向け共通処理呼出
Call csWriteHtmlDebugInformation(apblnConst_DebugMode, apDebugInformation)
%>

<%'▼▼▼ 画面メイン部 ▼▼▼%>
<div id="wrapper">
<div id="scroller">
<div class="divMain">
	<%
	If apintDefault_ErrCd = 0 Then
		'画面表示前処理の正常終了時 ⇒ 処理モードに応じて画面表示
		Select Case apintDefault_ShoriMode
			Case P_CON_SHORI_MODE_MEISAI
				If  cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
					'ｽﾏｰﾄﾌｫﾝ端末
					%>
                	<script type="text/javascript">
                	    $("#wrapper").css("padding-top", "0px");
                	</script>
					<%
					Call asCreateHtml_SmartPhone()
				ElseIf cfEqDeviceType(G_CON_DEVICE_TABLET) Then
					'ﾀﾌﾞﾚｯﾄ端末
					%>
                	<script type="text/javascript">
                	    $("#wrapper").css("padding-top", "0px");
                	</script>
					<%
					Call asCreateHtml_Tablet()
				Else
					'PC
    				Call asCreateHtml_Meisai()
				End If
			
			'※処理モードが増えた場合はCase句を増やしてください
			'※処理モードが減った場合はCase句を減らしてください
			'※処理モードが１つでも、Select判定は残してください
		End Select
	Else
		'画面表示前処理の異常終了時 ⇒ エラーメッセージ表示
		%>
		<!--#INCLUDE FILE="../tjf040/error.asp"-->
		<%
	End If
	%>
</div>
</div>
</div>


<%'画面リロード用フォーム%>
<form name="frmReload" action="./default.asp" method="POST" target="_self" onsubmit="return false">
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
</form>

<%'納品明細書%>
<form name="frmNohinMeisai" action="../tjr080/default.asp" method="POST" target="_self" onsubmit="return false">
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<input type="hidden" id="hidBackUrl"     name="hidBackUrl" value="tjf040">
</form>

<!--出荷確定入力 -->
<form name="frmShukkaKakutei" action="../tjf060/default.asp" method="POST" target="_self" onsubmit="return false">
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<input type="hidden" id="hidPhase"              name="hidPhase" value="">
	<input type="hidden" id="hidKigyoCD_S"          name="hidKigyoCd" value="">
	<input type="hidden" id="hidTenpoCD_S"          name="hidTenpoCD" value="">
	<input type="hidden" id="hidKamokuCD_S"         name="hidKamokuCD" value="">
	<input type="hidden" id="hidHaisouPatternCD_S"  name="hidHaisouPatternCD" value="">
	<input type="hidden" id="hidYear"               name="hidYear" value="">
	<input type="hidden" id="hidMonth"              name="hidMonth" value="">
	<input type="hidden" id="hidDay"                name="hidDay" value="">
</form>

<%'伝票表示遷移用フォーム%>
<form name="frmDenpyoNoLink" action="../tjf060/default.asp?hidStartMode=2" method="POST" target="winShukkaKakutei" onsubmit="return false">
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<input type="hidden" id="hidDenpyoNo"       name="hidDenpyoNo"      value="">
	<input type="hidden" id="hidKigyoCdL"       name="hidKigyoCd"       value="">
	<input type="hidden" id="hidPhaseL"         name="hidPhase"         value="">

</form>

<%
'全機能共通HTML読み込み
' ⇒二番目のレイヤが不要な場合は「csCommonDivHtml」に変更してください
Call csCommonDivHtml()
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
'*  更新履歴    : Rev 14.2.12  新規作成 by 内田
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
'*  更新履歴    : Rev 14.2.12  新規作成 by 内田
'************************************************************************
%>
<div style="margin-top:50px; margin-bottom:50px;">
	<div class="forMessage" style="width:900px; text-align:center;"><%= vMessage %></div>
</div>
<%
End Sub
%>
