<%@ Language=VBScript %>
<% Option Explicit 
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　	 : 2002/01/07 Ver 001 版数を001とする  by 宮城
'*  　　　　	  : 2008/07/16 Rev 8.7.16 店舗ログイン時自店舗のみ表示対応(URLのhidTenpoFlgにて判定) by 大庭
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
	<% csAskEnd "デシル分析詳細" %>
	return true;
}
//コマンドボタン動作処理
function afDMimg1()
{
document.DMimg.src="../images/DMhakkou_on.gif";
}
function afDMimg2()
{
document.DMimg.src="../images/DMhakkou.gif";
}
function afDMimg3()
{
document.DMimg.src="../images/DMhakkou_disable.gif";
}
function afmodoruimg1()
{
document.modoruimg.src="../images/modoru_on.gif";
}
function afmodoruimg2()
{
document.modoruimg.src="../images/modoru.gif";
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
function afUpdData(){
	var xTxt = parent.fraMeisai.document.frmMeisai.hidRcdNumber.value;
	parent.fraMeisai.document.frmMeisai.hidPhase.value="3";
	parent.fraMeisai.document.frmMeisai.hidRcdNumber.value=eval(xTxt);
	if (eval(xTxt)==0){
	parent.fraMeisai.document.frmMeisai.hidKensakuHoukou.value="0";}
	else{
	parent.fraMeisai.document.frmMeisai.hidKensakuHoukou.value="1";}
	parent.fraMeisai.frmMeisai.submit();
	return true;
}
//-->
</script>

<body>


<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%" height="100%">
	<tr><td nowrap>
		<table  align="center" border="0" cellspacing="0" cellpadding="0" width="100%">
		<!--<tr>
		DM発行ボタン
			<td NOWRAP align="center">
				<a href="#" target="_self" onMouseOver="afDMimg1()" onMouseOut="afDMimg2()">
				<img SRC="../images/DMhakkou.gif" name="DMimg" alt="DM発行" onclick="if (afUpdData()){}"
				 target="_parent" border="0" WIDTH="90" HEIGHT="18" ></a></td></tr>-->		
		<tr>
			<!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<td NOWRAP  align="center">
				<a href="#" target="_self" onMouseOver="afmodoruimg1()" onMouseOut="afmodoruimg2()">
				<img SRC="../images/modoru.gif" name="modoruimg" alt="戻る" 
				onclick="parent.fraCommand.frmmodoru.submit();" 
				border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		<tr>
			<!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<td NOWRAP  align="center">
				<a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
				<img SRC="../images/menu.gif" name="menuimg" alt="ﾒﾆｭｰに戻る" 
				onclick="javascript:if (parent.fraCommand.afAskEnd()){parent.fraCommand.frmMenu.submit();}" 
				border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		<tr>
			<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
			<td NOWRAP align="center">
				<a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
				<img SRC="../images/top.gif" name="topimg" alt="topに戻る" 
				onclick="javascript:if (parent.fraCommand.afAskEnd()){parent.fraCommand.frmLogin.submit();}" 
				border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		</table>
	</td></tr>
</table>
	<!--戻る-->
	<form action="../gif230/default.asp?hidTenpo=<%=request("hidTenpo")%>&hidSort=<%=request("hidSort")%>&hidTenpoFlg=<%=request("hidTenpoFlg")%>" method="POST" name="frmmodoru" target="_parent">
	</form>
	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
	</form>
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
	</form>
</body>
</html>
