<!-- default_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Default()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Default()
'*  機能概要    : 表示画面の制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.4 新規作成 by tamura
'*              : Rev 14.11.7  即受け追加発注対応 by森川
'*              : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 コードチェックツール反映 by 吉村
'*              : Rev 16.11.2  共通関数の引数変更対応 by 吉村
'*              : Rev 18.5.21 No.18_027 【ウオクニ】小分け可否設定、発注入力画面のPHP対応(s-845、s-857) by 鈴木
'************************************************************************
Dim xDivHeaderWidth
Dim xDivCommandClass
	If cfEqDeviceType(G_CON_DEVICE_PC) Then
		xDivHeaderWidth = "100%"
		xDivCommandClass = "divCommand"
	End If
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no" />
<meta name="format-detection" content="telephone=no" />
<meta name="apple-mobile-web-app-capable" content="yes">
<meta name="apple-mobile-web-app-status-bar-style" content="black">
<meta http-equiv="Pragma" content="no-cache">
<meta http-equiv="Cache-Control" content="no-cache">
<meta http-equiv="Expires" content="0">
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
'■■■ﾀﾌﾞﾚｯﾄ■■■
'■■■ｽﾏﾎ■■■
	'PC以外の端末%>
	<link rel="StyleSheet" type="text/css" href="<%= ORDER_STYLESHEET%>">
	<script src="../../common/javascript/jquery.js"></script>
	<script src="../../common/javascript/tablet.js"></script>
	<script src="../../common/javascript/ecl.js"></script>
	<%	'common_t用CSS・JavaScript読込
	Call csIncludeCommonJavascriptHtmlHeader()
    If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_TABLET Then
	'■■■ﾀﾌﾞﾚｯﾄ■■■
        Call csHTMLiScrollScript(56, 56)
    Else
	'■■■ｽﾏﾎ■■■
        Call csHTMLiScrollScript(42, 35)
	End If
%>
<style type="text/css" media="all">

.arrowRightBtn{
    position: absolute;
    padding:5px 5px 5px 0px;
    top: 3px;
    right: 10px;
    color: #000080;
    font-size: 10pt;
    font-weight: bold;
    text-shadow: 1px 1px 0 rgba(255, 255, 255, 0.5);
}

TD {
    font-size: 10pt;
}
  /*Title用小さめフォント*/
.FontSmall{font-size:8pt;}
  /*内容大きめフォント*/
.FontLarge{font-size:11pt;}
  /*○×専用フォント*/
.Maru{font-size: 24px;}
</style>
<%End If%>

</head>
<body>

<%Select Case cfGetDeviceTypeWithoutOS()%>
<%Case G_CON_DEVICE_PC%>
<div class="FixedArea">
<%Case Else%>
<div class="divHeader">
<%End Select%>
<%'▼▼▼ 画面ヘッダ部 ▼▼▼%>
	<%Select Case cfGetDeviceTypeWithoutOS()%>
	<%Case G_CON_DEVICE_PC%>
	    <%'■■■PC■■■%>
	    <table width="<% = xDivHeaderWidth %>" height="100px" id='idHeaderTable'>
		<tr height="94px">
			<td>
				<%'コマンド画面%>
			    <div class="<% = xDivCommandClass %>" style="z-index:11;">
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
	<%Case G_CON_DEVICE_TABLET%>
	    <%'■■■ﾀﾌﾞﾚｯﾄ■■■   !!!Attention!!! 修正リスクが高いため、「<font class="arrowBtn"」を保持 !!!Attention!!!%>
		<header class="global-header">
		    <table width="100%" border="0" cellspacing="0" cellpadding="0">
		    <tr>
		        <td width="5px">&nbsp;</td>
		        <td align="left">
		            <table>
		            <tr>
		                <td>
		                    <div id="divCloseBtn" style="width:70px; height:48px; position:relative; top:0px; left:0px;">
		                        <canvas id="canvasCloseBtn" width="90px" height="48px"></canvas>
		                        <font class="arrowBtn" onclick="if(afAskEnd()){frmTop.submit();}">トップ</font>
		                        <script>
		                        <!--
		                        cfArrowBoxFill("canvasCloseBtn", 90, 48, 16, 4, "left");
		                        cfArrowBoxStroke("canvasCloseBtn", 90, 48, 16, 4, "left", "dimgray");
		                        -->
		                        </script>
		                    </div>
		                </td>
		                <% If Session("MenuId") <> "" Then %>
		                <td>
		                    <div id="divCloseBtn2" style="width:90px; height:48px; position:relative; top:0px; left:0px;">
		                        <canvas id="canvasCloseBtn2" width="110px" height="48px"></canvas>
		                        <font class="arrowBtn" onclick="if(afAskEnd()){frmMenu.submit();}">メニュー</font>
		                        <script>
		                        <!--
		                        cfArrowBoxFill("canvasCloseBtn2", 110, 48, 16, 4, "left");
		                        cfArrowBoxStroke("canvasCloseBtn2", 110, 48, 16, 4, "left", "dimgray");
		                        -->
		                        </script>
		                    </div>
		                </td>
		                <% End If %>
		                <td>
		                    <div id="divCloseBtn3" style="width:93px; height:48px; position:relative; top:0px; left:0px;">
		                        <canvas id="canvasCloseBtn3" width="93px" height="48px"></canvas>
		                        <font class="arrowBtn" onclick="if(afAskEnd()){frmHacchuShitei.submit();}">条件設定</font>
		                        <script>
		                        <!--
		                        cfArrowBoxFill("canvasCloseBtn3", 93, 48, 16, 4, "left");
		                        cfArrowBoxStroke("canvasCloseBtn3", 93, 48, 16, 4, "left", "dimgray");
		                        -->
		                        </script>
		                    </div>
		                </td>
					</tr>
		            </table>
		        </td>
		        <td align="right" width="75px">
		        		<div id="divNyuryokuBtn" style="display:none;">
		                    <div id="divCloseBtn4" style="width:90px; height:48px; position:relative; top:0px; left:0px;">
		                        <canvas id="canvasCloseBtn4" width="90px" height="48px"></canvas>
		                        <font class="arrowBtn" onclick="asClickOrderInput();">入　力</font>
		                        <script>
		                        <!--
		                        cfArrowBoxFill("canvasCloseBtn4", 90, 48, 16, 4, "right");
		                        cfArrowBoxStroke("canvasCloseBtn4", 90, 48, 16, 4, "right", "dimgray");
		                        -->
		                        </script>
		                    </div>
		               </div>
		        </td>
				<td width="5px">&nbsp;</td>
		    </tr>
		    </table>
			<!--発注条件指定に戻る-->
            <%If Right(SESSION("PROCID"), 1) = "p" Then%>
            <form action="../thf01p/default.asp" method="POST" name="frmHacchuShitei" target="_parent"></form>
            <%Else %>
			<form action="../thf010/default.asp" method="POST" name="frmHacchuShitei" target="_parent"></form>
            <%End If %>
			<!--ﾒﾆｭｰ画面に戻る-->
			<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent" onsubmit="return false"></form>
			<!--ﾛｸﾞｲﾝID入力画面に戻る-->
			<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false"></form>
		</header>
	<%Case G_CON_DEVICE_SMARTPHONE%>
	    <%'■■■ｽﾏﾎ■■■   !!!Attention!!! 修正リスクが高いため、「<font class="arrowBtn"」を保持 !!!Attention!!!%>
		<header class="global-header">
		    <table width="95%" border="0" cellspacing="0" cellpadding="0">
		    <tr>
		        <td width="5px">&nbsp;</td>
		        <td align="left">
		            <table>
		            <tr>
		                <td>
		                    <div id="divCloseBtn" style="width:58px; height:36px; position:relative; top:0px; left:0px;">
		                        <canvas id="canvasCloseBtn" width="80px" height="36px"></canvas>
		                        <font class="arrowBtn" onclick="if(afAskEnd()){frmTop.submit();}">トップ</font>
		                        <script>
		                        <!--
		                        cfArrowBoxFill("canvasCloseBtn", 70, 36, 9, 4, "left");
		                        cfArrowBoxStroke("canvasCloseBtn", 70, 36, 9, 4, "left", "dimgray");
		                        -->
		                        </script>
		                    </div>
		                </td>
		                <% If Session("MenuId") <> "" Then %>
		                <td>
		                    <div id="divCloseBtn2" style="width:70px; height:36px; position:relative; top:0px; left:0px;">
		                        <canvas id="canvasCloseBtn2" width="85px" height="36px"></canvas>
		                        <font class="arrowBtn" onclick="if(afAskEnd()){frmMenu.submit();}">メニュー</font>
		                        <script>
		                        <!--
		                        cfArrowBoxFill("canvasCloseBtn2", 90, 36, 9, 4, "left");
		                        cfArrowBoxStroke("canvasCloseBtn2", 90, 36, 9, 4, "left", "dimgray");
		                        -->
		                        </script>
		                    </div>
		                </td>
		                <% End If %>
		                <td>
		                    <div id="divCloseBtn3" style="width:70px; height:36px; position:relative; top:0px; left:0px;">
		                        <canvas id="canvasCloseBtn3" width="85px" height="36px"></canvas>
		                        <font class="arrowBtn" onclick="if(afAskEnd()){frmHacchuShitei.submit();}">条件設定</font>
		                        <script>
		                        <!--
		                        cfArrowBoxFill("canvasCloseBtn3", 76, 36, 9, 4, "left");
		                        cfArrowBoxStroke("canvasCloseBtn3", 76, 36, 9, 4, "left", "dimgray");
		                        -->
		                        </script>
		                    </div>
		                </td>
					</tr>
		            </table>
		        </td>
		        <td align="right" width="65px">
		        		<div id="divNyuryokuBtn" style="display:none;">
		                    <div id="divCloseBtn4" style="width:65px; height:36px; position:relative; top:0px; left:0px;">
		                        <canvas id="canvasCloseBtn4" width="65px" height="36px"></canvas>
		                        <font class="arrowRightBtn" onclick="asClickOrderInput();">入　力</font>
		                        <script>
		                        <!--
		                        cfArrowBoxFill("canvasCloseBtn4", 65, 36, 9, 4, "right");
		                        cfArrowBoxStroke("canvasCloseBtn4", 65, 36, 9, 4, "right", "dimgray");
		                        -->
		                        </script>
		                    </div>
		               </div>
		        </td>
				<td width="5px">&nbsp;</td>
		    </tr>
		    </table>

			<!--発注条件指定に戻る-->
            <%If Right(SESSION("PROCID"), 1) = "p" Then%>
            <form action="../thf01p/default.asp" method="POST" name="frmHacchuShitei" target="_parent"></form>
            <%Else %>
			<form action="../thf010/default.asp" method="POST" name="frmHacchuShitei" target="_parent"></form>
            <%End If %>
			<!--ﾒﾆｭｰ画面に戻る-->
			<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent" onsubmit="return false"></form>
			<!--ﾛｸﾞｲﾝID入力画面に戻る-->
			<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false"></form>
		</header>
	<%End Select%>
</div>

<%
'デバッグモード向け共通処理呼出
Call csWriteHtmlDebugInformation(apblnConst_DebugMode, apDebugInformation)
%>

<%'▼▼▼ 画面メイン部 ▼▼▼%>
<div class="divMain">
	<%
	If apintDefault_ErrCd = G_CON_RESULT_CODE_SUCCESSFUL Then
		'画面表示前処理の正常終了時 ⇒ 処理モードに応じて画面表示
        Call asCreateHtml_ByShoriMode()
	Else
		'画面表示前処理の異常終了時 ⇒ エラーメッセージ表示
		%>
<table height="70%" width="95%">
<tr>
	<td align="center">
		<span class="forMessage"><% Response.Write afGetMessage(apintDefault_ErrCd) %></span>
	</td>
</tr>
</table>
		<%
	End If
	%>
</div>

<%
'全機能共通HTML読み込み
' ⇒二番目のレイヤが不要な場合は「csCommonDivHtml」に変更してください
Call csCommonDivHtmlSecond()
%>

<%'Ajax処理待ちレイヤー%>
<div id="idAjaxResultBlock" style="display:none">
</div>
<img id="imgAjaxWait" src="<%= G_CON_IMG_ICON_AJAX_WAIT%>">
<div id="idAjaxWaitBlock" style="height:auto;">&nbsp;</div>
<iframe src="../../common_t/vbs_null.asp" id="idAjaxWaitBlockIFrame"></iframe>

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
'*  更新履歴    : Rev 13.12.4 新規作成 by tamura
'************************************************************************
%>
<div id="idCommonMessageBlock" style="display:none; margin-top:20px; margin-bottom:20px;">
	<table style="width:<%=apMessageTableWidth%>; height:<%=apMessageTableHeight%>">
		<tr>
			<td class="forMessage divMessage cell_center" style="vertical-align:middle;" id="spanJyokenMessage"></td>
		</tr>
	</table>
</div>
<%
End Sub
%>
