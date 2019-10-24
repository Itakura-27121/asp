<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名      : command.asp
'*  版数            : 001
'*  機能概要        : 商品情報ｱｯﾌﾟﾛｰﾄﾞ
'*  備考            :
'*  更新履歴        : 2009/11/18  新規作成　by 橋本
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
<title>商品情報ｱｯﾌﾟﾛｰﾄﾞ</title>
</head>

<script Language="JavaScript">
<!--
// ブラウザの戻るボタンを無効化
history.forward();

//コマンドボタン動作処理
function asFormatDLimg1()
{
document.imgFormatDL.src="../images/formatdownload_on.gif";
}
function asFormatDLimg2()
{
document.imgFormatDL.src="../images/formatdownload.gif";
}
function asMenuimg1()
{
document.imgMenu.src="../images/menu_on.gif";
}
function asMenuimg2()
{
document.imgMenu.src="../images/menu.gif";
}
function asTopimg1()
{
document.imgTop.src="../images/top_on.gif";
}
function asTopimg2()
{
document.imgTop.src="../images/top.gif";
}
function asAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "商品情報ｱｯﾌﾟﾛｰﾄﾞ" %>
	return true;
}

//-->
</script>
</head>

<body>
<form name="frmCommand" action="command.asp" method="post" target="fraCommand">
	<table class="tblCommand" align="center">
		<!--ﾌｫｰﾏｯﾄDLボタン(使用可)-->
		<tr><td nowrap align="center"><a href="#" target="_self" onMouseOver="asFormatDLimg1()" onMouseOut="asFormatDLimg2()">
			<img SRC="../images/formatdownload.gif" name="imgFormatDL" alt="ﾌｫｰﾏｯﾄDL" onclick="parent.fraMeisai.document.frmDownLoad.DownLoadFlg.value = 1;parent.fraMeisai.document.frmDownLoad.submit();" border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>
		<!--ﾒﾆｭｰ画面に戻るボタン(使用可)-->
		<tr><td nowrap align="center"><a href="#" target="_self" onMouseOver="asMenuimg1()" onMouseOut="asMenuimg2()">
			<img src="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(asAskEnd()){frmMenu.submit();}" border="0" width="90" height="18"></td></a>
		</tr>
		<!--topに戻るボタン(使用可)-->
		<tr><td nowrap align="center"><a href="#" target="_self" onMouseOver="asTopimg1()" onMouseOut="asTopimg2()">
			<img src="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(asAskEnd()){frmLogin.submit();}" border="0" width="90" height="18"></td></a>
		</tr>
	</table>
</form>
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../../food/menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
		</form>
		<!--top画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
		</form>
</body>
</html>

