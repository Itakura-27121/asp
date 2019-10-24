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
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/07/12 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//コマンドボタン動作処理
function imgKoushin1()
{
	if (imgKoushin.disabled==false){
		document.imgKoushin.src="../images/koushin_on.gif";}
}
function imgKoushin2()
{
	if (imgKoushin.disabled==false){
		document.imgKoushin.src="../images/koushin.gif";}
}
function imgMenu1()
{
document.imgMenu.src="../images/menu_on.gif";
}
function imgMenu2()
{
document.imgMenu.src="../images/menu.gif";
}
function imgTop1()
{
document.imgTop.src="../images/top_on.gif";
}
function imgTop2()
{
document.imgTop.src="../images/top.gif";
}
function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "売上基本マスタ" %>
	return true;
}
function afSubmit()
{
	parent.fraMeisai.document.frmMeisai.txtARank.focus();
	if (parent.fraMeisai.afChkJikantai()){
		afSetUpdEna(0);
		parent.fraMeisai.document.frmMeisai.submit();
		}
}	
function afSetUpdEna(jpFlg)
{
	if (jpFlg==0){
		imgKoushin.disabled=true;
		imgKoushin.src="../images/koushin_disable.gif";}
	else{
		imgKoushin.disabled=false;
		imgKoushin.src="../images/koushin.gif";}
}
//-->
</script>
</head>
<!--検索-->
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr><td>
		<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">

		<!--更新ボタン(使用可)-->
		<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgKoushin1()" onMouseOut="imgKoushin2()">
			<img SRC="../images/koushin.gif" name="imgKoushin" alt="更新" onclick="afSubmit();" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		<!--ﾒﾆｭｰに戻るボタン(使用可)-->
		<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
			<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
		<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgTop1()" onMouseOut="imgTop2()">
			<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(afAskEnd()){frmTop.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		</table></td></tr>
	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent"></form>
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false"></form>
	</table>

</body>
</html>
