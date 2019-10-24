<%@ Language=VBScript %>
<% Option Explicit 
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　	 : 2001/10/09 Ver 001 版数を001とする  by 宮城
'*               : 2011/05/06 Rev 11.5.6 経費入力支援対応 by 池松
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
<link rel="StyleSheet" type="text/css" href="<% = GF_STYLESHEET %>">
</head>
<script language=javascript>
<!--
//ブラウザの戻るボタンを無効化
	history.forward();

function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "経費予算入力" %>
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
function afkoushinimg1()
{
document.koushinimg.src="../images/koushin_on.gif";
}
function afkoushinimg2()
{
document.koushinimg.src="../images/koushin.gif";
}
function afkoushinimg3()
{
document.koushinimg.src="../images/koushin_disable.gif";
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
function afEnable(){
	document.koushinimg.onclick="";
}

//-->
</script>

<body>


<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%" height="100%">
	<tr><td nowrap>
		<table  align="center" border="0" cellspacing="0" cellpadding="0" width="100%">
		
		<tr>
		<!--検索ボタン(使用可)-->
			<td NOWRAP align="center">
				<a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
				<!--
				<img SRC="../images/kensakukaishi.gif" name="kensakuimg" alt="検索"
				 onclick="if(parent.fraKensaku.afTaisyobiChk()){parent.fraKensaku.frmKensaku.submit();}" 
				 border="0" WIDTH="90" HEIGHT="18">
				-->
				<img SRC="../images/kensakukaishi.gif" name="kensakuimg" alt="検索"
				 onclick="if(parent.fraKensaku.afInputCheckDevide()){parent.fraKensaku.frmKensaku.submit();}" 
				 border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
		<tr>
		<%	select case request("hidCommandPhase")
			case "0","2"%>  
			<!--更新ボタン(使用可)-->
			<td NOWRAP align="center">
				<a href="#" target="_self" onMouseOver="afkoushinimg1()" onMouseOut="afkoushinimg2()">
				<img SRC="../images/koushin.gif" name="koushinimg" alt="更新" 
				onclick="if (parent.fraList.afChk()){parent.fraList.frmMeisai.submit();}" 
				border="0" WIDTH="90" HEIGHT="18"></a></td>
		<%	case else%>
			<!--更新ボタン(使用不可)-->
			<td NOWRAP align="center">
				<img SRC="../images/koushin_disable.gif" alt="更新不可"  name="koushinimg" border="0" WIDTH="90" HEIGHT="18"></a></td>
		<%	end select%>
		</tr>
		<tr>
			<!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<td NOWRAP  align="center">
				<a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
				<img SRC="../images/menu.gif" name="menuimg" alt="ﾒﾆｭｰに戻る" 
				onclick="javascript:if (parent.fraCommand.afAskEnd()){parent.fraCommand.frmMenu.submit();}" 
				border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
		<tr>
			<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
			<td NOWRAP align="center">
				<a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
				<img SRC="../images/top.gif" name="topimg" alt="topに戻る" 
				onclick="javascript:if (parent.fraCommand.afAskEnd()){parent.fraCommand.frmLogin.submit();}" 
				border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
		</table>
		
	</td></tr>
	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
	</form>
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
	</form>
</table>
	
</body>
</html>
