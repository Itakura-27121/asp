<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名      : command.asp
'*  版数            : 001
'*  機能概要        : コマンド画面を表示
'*  備考            :
'*  更新履歴        : 2007/05/23 Ver 7.5.23 新規作成  by Iiduka
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="./apcommon.asp"-->
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<title>摘要管理マスタ</title>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//コマンドボタン動作処理
function afKensakuimg1()
{
document.imgKensakuimg.src="../images/kensaku_on.gif";
}
function afKensakuimg2()
{
document.imgKensakuimg.src="../images/kensaku.gif";
}
function afMenuimg1()
{
document.imgMenuimg.src="../images/menu_on.gif";
}
function afMenuimg2()
{
document.imgMenuimg.src="../images/menu.gif";
}
function afTopimg1()
{
document.imgTopimg.src="../images/top_on.gif";
}
function afTopimg2()
{
document.imgTopimg.src="../images/top.gif";
}

// 初期化処理
function afInitialize()
{
	var apintKensu = csGetCookie("DefaultKensu");
	if (apintKensu=="") {
		apintKensu=15;
	}
	frmList.selHyoujiKensuList.value=apintKensu;
	frmList.hidKensakuHoukou.value=0;
	frmList.submit();
}
//再検索押下時の処理
function afSaikensaku()
{
	var apintKensu = csGetCookie("DefaultKensu");
	if (apintKensu=="") {
		apintKensu=15;
	}
	frmList.selHyoujiKensuList.value=apintKensu;
	frmList.hidKensakuHoukou.value='';
	frmList.submit();
}
//表示件数のクッキー設定
function asSetCookie(apintKensu)
{
	frmList.selHyoujiKensuList.value=apintKensu;
	csSetCookie("DefaultKensu",apintKensu);
}
function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "摘要管理マスタ" %>
	return true;
}
-->
</script>
<%
	Call csSetCookie
	call csGetCookie
%>
</head>

<body onload="afInitialize()">
	<table ALIGN="center" height="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr>
		<!--再検索ボタン(使用可)-->
		<td nowrap>
			<a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
			<img src="../images/kensaku.gif" name="imgKensakuimg" alt="再検索"
			 onclick="afSaikensaku();" border="0" WIDTH="90" HEIGHT="18"></a></td>

		<!--メニューに戻るボタン(使用可)-->
		<td nowrap>
			<a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
			<img src="../images/menu.gif" name="imgMenuimg" alt="メニューに戻る"
			 onclick="if(afAskEnd()){frmMenu.submit();}" border="0" width="90" height="18"></a></td>

		<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
		<td nowrap>
			<a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
			<img src="../images/top.gif" name="imgTopimg" alt="topに戻る"  
			 onclick="if(afAskEnd()){frmLogin.submit();}" border="0" width="90" height="18"></a></td>
	</tr>
	</table>
	<!--fraList初期ロードの処理-->
	<form action="./list.asp?hidComType=<%=Request("hidComType")%>" method="POST" name="frmList" target="fraList" onsubmit="return false">
		<input type="hidden" name="hidKensakuHoukou" value="">
		<input type="hidden" name="selHyoujiKensuList">
	</form>
	<!--メニュー画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
	</form>
	<!--ログインID入力画面に戻る-->
	<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
	</form>
	
</body>
</html>

