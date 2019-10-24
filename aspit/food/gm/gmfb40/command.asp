<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 1.0.0
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2005/01/26 Ver 1.0.0 版数を001とする  by:元野
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%=Master_StyleSheet %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//コマンドボタン動作処理

//**********************検索*******************************/
function afKensakuimg1()
{
document.kensakuimg.src="../images/kensaku_on.gif";
}
function afKensakuimg2()
{
document.kensakuimg.src="../images/kensaku.gif";
}
/*********************************************************/

//******************メニューへ戻る*************************/
function afMenuimg1()
{
document.menuimg.src="../images/menu_on.gif";
}
function afMenuimg2()
{
document.menuimg.src="../images/menu.gif";
}
/*********************************************************/

//********************トップに戻る*************************/
function afTopimg1()
{
document.topimg.src="../images/top_on.gif";
}
function afTopimg2()
{
document.topimg.src="../images/top.gif";
}
/*********************************************************/

//*****************プログラム終了確認**********************/
function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "売上区分マスタ" %>
	return true;
}
/*********************************************************/

//-->
</script>
</head>
<body>
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<tr>
			<!--検索画面ボタン(使用可)-->
			<td NOWRAP><a href="command.asp#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
			<img SRC="../images/kensaku.gif" name="kensakuimg" alt="再検索" onclick="frmkensaku.submit();" border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>
		<tr>
			<!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<td NOWRAP><a href="command.asp#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
			<img SRC="../images/menu.gif" name="menuimg" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>
		<tr>
			<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
			<td NOWRAP><a href="command.asp#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
			<img SRC="../images/top.gif" name="topimg" alt="topに戻る" onclick="if(afAskEnd()){frmLogin.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>


	<!--検索画面に戻る-->
	<form action="list.asp" method="POST" name="frmkensaku" target="fraList">
		<input type="hidden" name="selHyoujiKensuList" value="<%=Request("selHyoujiKensuList")%>">
	</form>
	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../menu/default.asp?hidType=<%=CON_HONBU%>" method="POST" name="frmMenu" target="_parent">
	</form>
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
	</form>
	</table>
</body>
</html>
