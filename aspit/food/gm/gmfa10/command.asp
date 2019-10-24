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
'*  版数　　　　　: 003
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2003/12/12 Ver 001 版数を001とする  by 山村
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
function afKensakuimg1(){
	document.imgKensakuimg.src="../images/kensakukaishi_on.gif";}
function afKensakuimg2(){
	document.imgKensakuimg.src="../images/kensakukaishi.gif";}
function afMenuimg1(){
	document.imgMenuimg.src="../images/menu_on.gif";}
function afMenuimg2(){
	document.imgMenuimg.src="../images/menu.gif";}
function afTopimg1(){
	document.imgTopimg.src="../images/top_on.gif";}
function afTopimg2(){
	document.imgTopimg.src="../images/top.gif";}
function imgKoushin1(){
	document.imgKoushin.src="../images/koushin_on.gif";}
function imgKoushin2(){
	document.imgKoushin.src="../images/koushin.gif";}
	
function afAskEnd(){
	//プログラム終了確認
	<% csAskEnd "発注分類選択マスタ" %>
	return true;}
	
function afCheck(){
	if (parent.fraList.frmKensaku.selBumonList.value==""){
		alert("部門を選択して下さい");
		return false;
	}	
	return true;}
	
function afCheckMeisai(){
	if (confirm("更新してもよろしいですか")==false){
		return false;}
	return true;}
//-->
</script>
</head>

<body>
	<table height="100%" width="100%" align="center">
	<tr><td>
	<table align="center" border="0" cellspacing="0" cellpadding="0">
		<tr>
			<!--検索画面ボタン(使用可)-->
			<td nowrap>
				<a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
				<img src="../images/kensakukaishi.gif" name="imgKensakuimg" alt="検索" onclick="if (afCheck()){parent.fraList.frmKensaku.submit();}" border="0" width="90" height="18"></td></a></tr>
		<%select case Request("hidCommandPhase")
		Case "1" '検索結果表示後%>
			<!--更新ボタン(使用可)-->
			<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgKoushin1()" onMouseOut="imgKoushin2()">
			<img SRC="../images/koushin.gif" name="imgKoushin" alt="更新" onclick="if (afCheckMeisai()){parent.fraMeisai.frmMeisai.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
			</tr>
		<%case else '初期表示%>
			<!--更新ボタン(使用不可)-->
			<tr><td align="center" NOWRAP>
			<img SRC="../images/koushin_disable.gif" name="imgKoushin" alt border="0" WIDTH="90" HEIGHT="18"></a></td>
			</tr>
		<%end select%>
		<tr>
			<!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<td nowrap>
				<a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
				<img src="../images/menu.gif" name="imgMenuimg" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" width="90" height="18"></td></a></tr>
		<tr>
			<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
			<td nowrap>
				<a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
				<img src="../images/top.gif" name="imgTopimg" alt="topに戻る" onclick="if(afAskEnd()){frmTop.submit();}" border="0" width="90" height="18"></td></a></tr>

		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent" onsubmit="return false"></form>
		</form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false">
		</form>
	</table>
	</td></tr></table>
	
</body>
</html>
