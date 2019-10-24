<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<!--#INCLUDE FILE="common/html.asp"-->
<!--#INCLUDE FILE="common/vbscript.asp"-->
<%
'************************************************************************
'*  ファイル名	: error.asp
'*  版数		: 003
'*  機能概要	: エラー画面を表示
'*  備考		:
'*  更新履歴	: 2001/01/17 Ver 001 版数を001とする  by 志藤
'*				: 2003/11/14 Ver 002 見やすいように修正  by 山村
'*				: 2011/03/25 Ver 003 iPhone/iPad対応 by 鈴木
'*				: Rev 11.11.9 ﾏﾙﾁ端末対応 by 神田
'************************************************************************
	Dim xMsg
	
	'エラーメッセージ取得
	xMsg = afGetErrorMessage_Common(Request("errorCd"))
	
	'HTML作成
	If Not cfEqDeviceType(G_CON_DEVICE_PC) Then
		'▼▼▼Webkitブラウザの場合▼▼▼
%>
<html>
<head>
<%Call asHTMLHeaderKensaku_Webkit(1)%>
</head>
<body>
<table align="center" height="100%" width="100%">
<tr align="center">
	<td align="center">
		<center>
			<font class="fontErrorMessage"><%= xMsg%><br></font>
			<%Select Case Request("errorCd")%>
			<%Case "9", "10", "13"%>
			<!--発注条件指定に戻る-->
			<input type="button" value="発注条件指定に戻る" onclick="document.frmBackHacchuShitei.submit();">
			<%Case Else%>
			<!--ﾒﾆｭｰ画面に戻る-->
			<input type="button" value="ﾒﾆｭｰに戻る" onclick="document.frmBackMenu.submit();">
			<%End Select%>
		</center>
	</td>
</tr>
</table>
<%
'戻るフォームの作成
Call asHTMLReturnForm_Webkit()
%>
</body>
</html>
<%
	Else
	'▼▼▼通常ブラウザの場合▼▼▼
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
<script Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化
//-->
</script>
</head>
<body>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
<tr align="center">
	<td NOWRAP align="center">
		<center>
			<font color="red" ><strong><%= xMsg%><br></strong></font>
			<%Select Case Request("errorCd")%>
			<%Case "9", "10"%>
			<input type="button" value="発注条件指定に戻る" style="height:25px;width:130px;" onclick="document.frmHacchujokyo.submit();">
			<!--発注条件指定に戻る-->
			<form action="../ghf010/default.asp" method="POST" name="frmHacchujokyo" target="_top">
			</form>
			<%Case "13"%>
			<input type="button" value="発注条件指定に戻る" style="height:25px;width:130px;" onclick="document.frmHacchujokyo.submit();">
			<!--発注条件指定に戻る-->
			<form action="../ghf010/default.asp" method="POST" name="frmHacchujokyo" target="_top">
			</form>
			<script Language="JavaScript">
			<!--
			window.close();	//Windowクローズ
			//-->
			</script>
			<%Case Else%>
			<!--ﾒﾆｭｰ画面に戻る-->
			<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
				<input type="submit" value="ﾒﾆｭｰに戻る" style="height:25px;width:100px;">
			</form>
			<%End Select%>
		</center>
	</td>
</tr>
</table>
</body>
</html>
<%
	End If
%>