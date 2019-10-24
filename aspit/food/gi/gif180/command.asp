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
	<% csAskEnd "顧客一覧" %>
	return true;
}
//コマンドボタン動作処理
function afKensakuimg1()
{
document.kensakuimg.src="../images/kensakukaishi_on.gif";
}
function afKensakuimg2()
{
document.kensakuimg.src="../images/kensakukaishi.gif";
}
function afshinkiimg1()
{
document.shinkiimg.src="../images/shinki_on.gif";
}
function afshinkiimg2()
{
document.shinkiimg.src="../images/shinki.gif";
}
function afshinkiimg3()
{
document.shinkiimg.src="../images/shinki_disable.gif";
}
function afMenuimg1()
{
document.menuimg.src="../images/menu_on.gif";
}
function afMenuimg2()
{
document.menuimg.src="../images/menu.gif";
}
function afTopimg1()
{
document.topimg.src="../images/top_on.gif";
}
function afTopimg2()
{
document.topimg.src="../images/top.gif";
}
function afClose1()
{
document.Closeimg.src="../images/tojiru_on.gif";
}
function afClose2()
{
document.Closeimg.src="../images/tojiru.gif";
}
//ウインドウを閉じる
function CloseWindow(){
	parent.close();
}

//-->
</script>

<body>


<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%" height="100%">
	<tr><td nowrap>
		<table  align="center" border="0" cellspacing="0" cellpadding="0" width="100%">
		<tr>	
			<!--新規ボタン-->
			<td NOWRAP align="center">
				<a href="#" target="_self" onMouseOver="afshinkiimg1()" onMouseOut="afshinkiimg2()">
				<img SRC="../images/shinki.gif" name="shinkiimg" alt="新規" onclick="javascript:parent.fraCommand.frmShinki.submit();"
				 target="_parent" border="0" WIDTH="90" HEIGHT="18" ></a></td></tr>
		<tr>
		<!--検索ボタン-->
			<td NOWRAP align="center">
				<a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
				<img SRC="../images/kensakukaishi.gif" name="kensakuimg" alt="検索"
				 onclick="if (parent.fraKensaku.asToHankaku()){parent.fraKensaku.frmKensaku.submit();}"
				 border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
<%if Request("gif080") = "1" then
'gif080予約入力(顧客)から起動 by Shido%>
		<tr>
			<!--閉じるボタン(使用可)-->
			<td NOWRAP  align="center">
				<a href="#" target="_self" onMouseOver="afClose1()" onMouseOut="afClose2()">
				<img SRC="../images/tojiru.gif" name="Closeimg" alt="閉じる" 
				onclick="CloseWindow();" 
				border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
<%else%>
		<tr>	
			<!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<td NOWRAP  align="center">
				<a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
				<img SRC="../images/menu.gif" name="menuimg" alt="ﾒﾆｭｰに戻る" 
				onclick="javascript:if (parent.fraCommand.afAskEnd()){if (parent.fraTitle.asWindowChk()){parent.fraCommand.frmMenu.submit();}}" 
				border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		<tr>
			<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
			<td NOWRAP align="center">
				<a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
				<img SRC="../images/top.gif" name="topimg" alt="topに戻る" 
				onclick="javascript:if (parent.fraCommand.afAskEnd()){if (parent.fraTitle.asWindowChk()){parent.fraCommand.frmLogin.submit();}}" 
				border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
<%end if%>
		</table>
		
	</td></tr>
</table>
	<!---->
	<form action="javascript:parent.fraTitle.asOpenWin(0,0)" method="POST" name="frmShinki" target="_parent">
	</form>
	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
	</form>
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
	</form>
</body>
</html>
