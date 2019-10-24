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
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/08/06 Ver 001 版数を001とする  by 山村
'*    　 　　　	  : Rev 12.3.19 新勤怠管理対応  by 土井
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = WORK_STYLESHEET %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るﾎﾞﾀﾝの無効化
history.forward(); 

//コマンドボタン動作処理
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
	<% csAskEnd "給与ダウンロード" %>
	return true;
}
//-->
</script>
</head>
<body>
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<% If CStr(Session("ComType"))=CStr(CON_ASPIT) Then %>
	<tr>
		<!--ﾒﾆｭｰに戻るボタン(使用可)-->
		<td NOWRAP>
			<a href="command.asp#" target="_self" onMouseOver="menuimg1()" onMouseOut="menuimg2()">
			<img SRC="../images/menu.gif" name="menuimg" alt="ﾒﾆｭｰに戻る" onclick="if(askEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
	</tr>
	<tr>
		<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
		<td NOWRAP>
			<a href="command.asp#" target="_self" onMouseOver="topimg1()" onMouseOut="topimg2()">
			<img SRC="../images/top.gif" name="topimg" alt="topに戻る" onclick="if(askEnd()){frmLogin.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
	</tr>
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent" onsubmit="return false"></form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false"></form>
	<% End If %>
	</table>
</body>
</html>

