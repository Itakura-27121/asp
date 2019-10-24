<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2009/12/04 Ver 001 版数を001とする  by Seike
'************************************************************************
%>

<html>
<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
</head>

<%call csSetCookie%>

<script Language="JavaScript">
<!--

//コマンドボタン動作処理
function afKensakuimg1(){
	imgKensaku.src="../images/kensakukaishi_on.gif";
}
function afKensakuimg2(){
	imgKensaku.src="../images/kensakukaishi.gif";
}

function afKousinimg1(){
	if (imgKousin.disabled==false){
		document.imgKousin.src="../images/koushin_on.gif";}
}
function afKousinimg2(){
	if (imgKousin.disabled==false){
		document.imgKousin.src="../images/koushin.gif";}
}

function afMenuimg1(){
	imgMenu.src="../images/menu_on.gif";
}
function afMenuimg2(){
	imgMenu.src="../images/menu.gif";
}
function afTopimg1(){
	imgTop.src="../images/top_on.gif";
}
function afTopimg2(){
	imgTop.src="../images/top.gif";
}

//ｴﾗｰﾁｪｯｸ
function afErrChk()
{
	if (parent.fraList.asNyuryokuChk()==true){
		parent.fraList.asSetCookie();
		return true;
	}
}

function asKensakuChk()
{
	if(afErrChk()==true){
		parent.fraList.document.frmSearch.submit();}
}

//終了MSG
function askEnd()
{
	<% csAskEnd "栄養成分単位変換マスタ" %>
	return true;
}

//-->
</script>
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" height="100%">
	<tr><td NOWRAP>
		<!--コマンドボタン-->
		<table width="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<tr><td NOWRAP ALIGN="center"><a href="command.asp#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
			<img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" border="0" WIDTH="90" HEIGHT="18" onclick="asKensakuChk();"></a></td></tr>
		<tr><td NOWRAP ALIGN="center"><a href="command.asp#" target="_self" onMouseOver="afKousinimg1()" onMouseOut="afKousinimg2()">
			<img SRC="../images/koushin_disable.gif" name="imgKousin" alt="更新" border="0" WIDTH="90" HEIGHT="18" onclick="parent.fraMeisai.ajWindowChk();if(parent.fraMeisai.afCheckData()== true){if(confirm('更新しますか？')==true){parent.fraMeisai.document.frmAction.hidPhaseFlg.value=3;parent.fraMeisai.document.frmAction.submit();}}" disabled></a></td></tr>
		<tr><td NOWRAP ALIGN="center"><a href="command.asp#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
			<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" border="0" WIDTH="90" HEIGHT="18" onclick="if(askEnd()){if (parent.fraMeisai.frmAction!=undefined){;parent.fraMeisai.ajWindowChk();}frmMenu.submit();}"></a></td></tr>
		<tr><td NOWRAP ALIGN="center"><a href="command.asp#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
			<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(askEnd()){if (parent.fraMeisai.frmAction!=undefined){;parent.fraMeisai.ajWindowChk();}frmLogin.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		</table>
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../../food/menu/default.asp?hidMenuType=<%=Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
		</form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
		</form>
	</td></tr>
	</table>
</body>
</html>