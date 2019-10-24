<%@ Language=VBScript %>
<% Option Explicit 
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　	 : 2002/01/07 Ver 001 版数を001とする  by 宮城
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GI_STYLESHEET %>">
</head>
<script language=javascript>
<!--
//ブラウザの戻るボタンを無効化
	history.forward();

function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "顧客登録" %>
	return true;
}
//コマンドボタン動作処理
function afTojiruimg1()
{
document.imgTojiru.src="../images/tojiru_on.gif";
}
function afTojiruimg2()
{
document.imgTojiru.src="../images/tojiru.gif";
}
function afShinkiimg1()
{
document.imgShinki.src="../images/Shinki_on.gif";
}
function afShinkiimg2()
{
document.imgShinki.src="../images/Shinki.gif";
}

//-->
</script>

<body>
<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%" height="100%">
	<tr><td nowrap>
		<table  align="center" border="0" cellspacing="0" cellpadding="0" width="100%">
		<tr>
		<!--戻るボタン-->
			<td NOWRAP align="center">
				<a href="#" target="_self" onMouseOver="afTojiruimg1()" onMouseOut="afTojiruimg2()">
				<img SRC="../images/tojiru.gif" name="imgTojiru" alt="閉じる"
				 onclick="frmTojiru.submit();"
				 border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		<tr>
		<!--新規登録ボタン-->
			<td NOWRAP align="center">
				<a href="#" target="_self" onMouseOver="afShinkiimg1()" onMouseOut="afShinkiimg2()">
				<img SRC="../images/Shinki.gif" name="imgShinki" alt="新規登録"
				 onclick="frmShinki.submit();"
				 border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
	</td></tr>
</table>
	<!--閉じる-->
	<form action="Javascript:window.close();" method="POST" name="frmTojiru" target="_parent" onsubmit="return false">
	</form>
	<!--新規登録-->
	<form action="meisai.asp?hidPhase=0&hidPhaseIchiran=0" method="POST" name="frmShinki" target="fraMeisai" onsubmit="return false">
	</form>
</body>
</html>
