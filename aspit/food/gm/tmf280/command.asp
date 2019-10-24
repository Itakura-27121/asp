<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/01/10 Ver 001 版数を001とする  by 山村
'*				 : 2001/02/27 Ver 002 明細表示・複写登録を削除 by 山村
'*  　　　　　　　: 2011/08/23 Rev 11.8.23 新売上管理対応  by 橋本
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
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るﾎﾞﾀﾝの無効化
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

function askEnd()
{
	//プログラム終了確認
	<% csAskEnd "メニューグループマスタ" %>
	return true;
}
-->
</script>
</head>
<body>
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr>
		<!--新規登録ボタン(使用可)-->
		<td NOWRAP>
			<a href="#" target="_self" onMouseOver="shinkiimg1()" onMouseOut="shinkiimg2()">
			<img SRC="../images/touroku.gif" name="shinkiimg" alt="新規登録" onclick="frmShinki.submit();" border="0" WIDTH="90" HEIGHT="18"></td></a>
		<!--検索画面ボタン(使用可)-->
		<td NOWRAP>
			<a href="#" target="_self" onMouseOver="kensakuimg1()" onMouseOut="kensakuimg2()">
			<img SRC="../images/kensaku.gif" name="kensakuimg" alt="再検索" onclick="frmKensaku.submit();" border="0" WIDTH="90" HEIGHT="18"></td></a>
	</tr>
	<% If CStr(Session("ComType"))=CStr(CON_ASPIT) Then %>
	<tr>
		<!--ﾒﾆｭｰに戻るボタン(使用可)-->
		<td NOWRAP>
			<a href="#" target="_self" onMouseOver="menuimg1()" onMouseOut="menuimg2()">
			<img SRC="../images/menu.gif" name="menuimg" alt="ﾒﾆｭｰに戻る" onclick="if(askEnd()){frmMunu.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
		<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
		<td NOWRAP>
			<a href="#" target="_self" onMouseOver="topimg1()" onMouseOut="topimg2()">
			<img SRC="../images/top.gif" name="topimg" alt="topに戻る" onclick="if(askEnd()){frmLogin.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
	</tr>
	<% End If %>

		<!--新規登録-->
		<form action="meisai.asp" method="POST" name="frmShinki" target="fraMeisai" onsubmit="return false">
			<input type="hidden" name="hidPhase" value="2">
		</form>
		<!--検索画面に戻る-->
		<form action="list.asp" method="POST" name="frmKensaku" target="fraList" onsubmit="return false">
			<input type="hidden" name="selHyoujiKensuList" value="<%=Request("selHyoujiKensuList")%>">
		</form>
	<% If CStr(Session("ComType"))=CStr(CON_ASPIT) Then %>
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMunu" target="_parent" onsubmit="return false"></form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false"></form>
	<% End If %>
	</table>
</body>
</html>

