<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 13.2.1 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../common/multidevice.asp"-->
<!--#INCLUDE FILE="../common_t/include.asp"-->
<!--#INCLUDE FILE="../common_t/selectbox/include.asp"-->
<%
'************************************************************************
'*	ファイル名		: default.asp
'*	機能概要		: 使用不可画面を表示
'*	備考			: サーバー不可が高いなどで一部機能使用を制限する場合にこのページに誘導する
'*  更新履歴		: Rev 13.2.1 新売上管理 by 鈴木
'************************************************************************
	
	'セッションの値設定
	Call cfSessionSet

	'セッションチェック
	If Not cfSessionCheck_t() Then
		Response.End()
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
Call csIncludeCommonCssHtmlHeader()
Call csIncludeCommonJavascriptHtmlHeader()
%>
<link rel="StyleSheet" type="text/css" href="<% = TA_CSS %>">
<title>現在利用不可</title>
</head>
<body>

<div class="divHeader">

	<%'コマンド画面%>
	<div class="divCommand">
		<div class="divImageBox">
			<%Select Case Trim(Cstr(Request("hidStartMode")))%>
			<%Case "0", ""%>
			<img src="<% = G_CON_IMG_CMD_BACK_TO_MENU %>" id="imgBackToMenu" alt="メニューに戻る" class="img_right img_button" onclick="frmMenu.submit();" />
			<form name="frmMenu" action="../../../food/menu/default.asp?hidMenuType=<% = Session("WK_ComType") %>" method="POST" target="_parent" onsubmit="return false">
			</form>
			<%Case "2"%>
			<img src="<% = G_CON_IMG_CMD_CLOSE_WIN %>" id="imgClose" alt="閉じる" class="img_right img_button" onclick="window.close();" />
			<%End Select%>
		</div>
	</div>

	<%'タイトル画面%>
	<!--
	<div class="divTitle">
		<div class="divTitleBox1">
			<div class="divTitleBox2">
				<div class="divTitleBox3 clearfix">				
				</div>
			</div>
		</div>
	</div>
	-->
	
</div>

<div class="divMain">

	<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 width="100%" height="70%">
	<tr>
	<td align="center">
		<font style="color:#FF0000;"><b>ただ今アクセスが集中しております。<br><br>ご迷惑をお掛けし大変申し訳ございません。<br><br>ご利用の機能は２／１（金）１８:００頃より再開予定となります。</b></font>
	</td>
	</tr>
	</table>
	
</div>
