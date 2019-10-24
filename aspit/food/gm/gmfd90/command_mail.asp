<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : command_mail.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 発注ｺﾒﾝﾄﾒｰﾙ受信設定コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.8.6 新規作成  by tamura
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();


function ajTojiruOn(){
	imgTojiru.src="../images/tojiru_on.gif";
}
function ajTojiruOff(){
	imgTojiru.src="../images/tojiru.gif";
}
function ajShinkiOn(){
	imgShinkiimg.src="../images/touroku_on.gif";
}
function ajShinkiOff(){
	imgShinkiimg.src="../images/touroku.gif";
}

//-->
</script>
</head>

<body onload="frmIchiran.submit();">
	<table align="center" border="0" cellspacing="0" cellpadding="0" height>
	<!--新規登録ボタン(使用可)-->
	<tr>
		<td nowrap><a href="#" target="_self" onMouseOver="ajShinkiOn()" onMouseOut="ajShinkiOff()">
		<img src="../images/touroku.gif" name="imgShinkiimg" alt="新規登録" onclick="frmShinki.submit();" border="0" width="90" height="18"></a></td></tr>
	<!--閉じるボタン-->
	<tr valign="middle"><td align="center" NOWRAP>
		<a href="command_mail.asp" target="_self" onMouseOver="ajTojiruOn()" onMouseOut="ajTojiruOff()">
		<img SRC="../images/tojiru.gif" name="imgTojiru" alt="閉じる" onclick="top.window.close();" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
	</table>
	<form action="update_mail.asp" method="POST" name="frmShinki" target="fraUpdate" onsubmit="return false">
		<input type="hidden" name="hidKigyoCd" value="<%=Request("hidKigyoCd")%>">
	</form>
	<form action="list_mail.asp" method="POST" name="frmIchiran" target="fraList" onsubmit="return false">
		<input type="hidden" name="hidKigyoCd" value="<%=Request("hidKigyoCd")%>">
		<input type="hidden" name="hidKigyoNm" value="<%=Request("hidKigyoNm")%>">
	</form>

</body>
</html>
