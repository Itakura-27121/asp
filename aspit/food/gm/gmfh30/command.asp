<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2010/11/18 Ver 001 版数を001とする  by 神田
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
<link rel="StyleSheet" type="text/css" href="<%=MASTER_STYLESHEET%>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//コマンドボタン動作処理
function kensakuimg1()
{
document.kensakuimg.src="../images/kensaku_on.gif";
}
function kensakuimg2()
{
document.kensakuimg.src="../images/kensaku.gif";
}
function shinkiimg1()
{
document.shinkiimg.src="../images/touroku_on.gif";
}
function shinkiimg2()
{
document.shinkiimg.src="../images/touroku.gif";
}
function menuimg1()
{
document.menuimg.src="../images/menu_on.gif";
}
function menuimg2()
{
document.menuimg.src="../images/menu.gif";
}
function topimg1()
{
document.topimg.src="../images/top_on.gif";
}
function topimg2()
{
document.topimg.src="../images/top.gif";
}
function AskEnd()
{
	//プログラム終了確認
	<% csAskEnd "ロケーションマスタ" %>
	return true;
}
-->
</script>
</head>
<body>
	<table align="center" border="0" cellspacing="0" cellpadding="0">
		<tr>
			<!--新規登録ボタン(使用可)-->
			<td nowrap>
				<a href="#" target="_self" onMouseOver="shinkiimg1()" onMouseOut="shinkiimg2()">
				<img SRC="../images/touroku.gif" name="shinkiimg" alt="新規登録" onclick="frmShinki.submit();" border="0" width="90" height="18"></a>
			</td>
			<!--検索画面ボタン(使用可)-->
			<td nowrap>
				<a href="#" target="_self" onMouseOver="kensakuimg1()" onMouseOut="kensakuimg2()">
				<img SRC="../images/kensaku.gif" name="kensakuimg" alt="再検索" onclick="frmKensaku.submit();" border="0" width="90" height="18"></a>
			</td>
		</tr>
		<tr>
			<!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<td nowrap>
				<a href="#" target="_self" onMouseOver="menuimg1()" onMouseOut="menuimg2()">
				<img SRC="../images/menu.gif" name="menuimg" alt="ﾒﾆｭｰに戻る" onclick="if(AskEnd()){menu.submit();}" border="0" width="90" height="18"></a>
			</td>
			<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
			<td nowrap>
				<a href="#" target="_self" onMouseOver="topimg1()" onMouseOut="topimg2()">
				<img SRC="../images/top.gif" name="topimg" alt="topに戻る" onclick="if(AskEnd()){login.submit();}" border="0" width="90" height="18"></a>
			</td>
		</tr>
		<!--新規登録-->
		<form action="meisai.asp" method="POST" name="frmShinki" target="fraMeisai">
			<input type="hidden" name="hidPhase" value="2">
		</form>
		<!--検索画面に戻る-->
		<form action="list.asp" method="POST" name="frmKensaku" target="fraList">
			<input type="hidden" name="selHyoujiKensuList" value="<%=Request("selHyoujiKensuList")%>">
		</form>
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%=Session("WK_ComType")%>" method="POST" name="menu" target="_parent">
		</form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="login" target="_parent" onsubmit="return false">
		</form>
	</table>
</body>
</html>
