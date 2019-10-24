<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 1.0.0
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2000/07/12 Ver 1.0.0 版数を001とする  by 志藤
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
//ブラウザの戻るボタンを無効化
history.forward();

//コマンドボタン動作処理
function afLastimg1()
{
document.imgLastimg.src="images/saisyubangokensaku_on.gif";
}
function afLastimg2()
{
document.imgLastimg.src="images/saisyubangokensaku.gif";
}
function afKensakuimg1()
{
document.imgKensakuimg.src="../images/kensaku_on.gif";
}
function afKensakuimg2()
{
document.imgKensakuimg.src="../images/kensaku.gif";
}
function afShinkiimg1()
{
document.imgShinkiimg.src="../images/touroku_on.gif";
}
function afShinkiimg2()
{
document.imgShinkiimg.src="../images/touroku.gif";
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

function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "従業員マスタ" %>
	return true;
}
-->
</script>
</head>
<body>
	<table align="center" border="0" cellspacing="0" cellpadding="0">
		<tr>
			<!--最終番号表示ボタン(使用可)-->
			<td nowrap>
				<a href="#" target="_self" onMouseOver="afLastimg1()" onMouseOut="afLastimg2()">
<%	if Session("wk_ComType")="3" then %>
				<img src="images/saisyubangokensaku.gif" name="imgLastimg" alt="最終番号検索" onclick="parent.fraTitle.asWindowChk();parent.fraTitle.afOpenWindow(parent.fraList.frmSearch.selTenpoList.value);" border="0" width="90" height="18"></td></a>
<%  else	%>
				<img src="images/saisyubangokensaku.gif" name="imgLastimg" alt="最終番号検索" onclick="parent.fraTitle.asWindowChk();parent.fraTitle.afOpenWindow(<%=Session("WK_BrcCD")%>);" border="0" width="90" height="18"></td></a>
<%	end if	%>
			<td nowrap></td></tr>
		<tr>
			<!--新規登録ボタン(使用可)-->
			<td nowrap>
				<a href="#" target="_self" onMouseOver="afShinkiimg1()" onMouseOut="afShinkiimg2()">
				<img src="../images/touroku.gif" name="imgShinkiimg" alt="新規登録" onclick="frmShinki.submit();" border="0" width="90" height="18"></td></a>
			<!--検索画面ボタン(使用可)-->
			<td nowrap>
				<a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
				<img src="../images/kensaku.gif" name="imgKensakuimg" alt="再検索" onclick="frmKensaku.submit();" border="0" width="90" height="18"></td></a></tr>
		<tr>
			<!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<td nowrap>
				<a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
				<img src="../images/menu.gif" name="imgMenuimg" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" width="90" height="18"></td></a>
			<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
			<td nowrap>
				<a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
				<img src="../images/top.gif" name="imgTopimg" alt="topに戻る" onclick="if(afAskEnd()){frmTop.submit();}" border="0" width="90" height="18"></td></a></tr>


	<!--新規登録-->
	<form action="meisai.asp" method="POST" name="frmShinki" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="hidPhase" value="2"></form>
	<!--検索画面に戻る-->
	<form action="list.asp" method="POST" name="frmKensaku" target="fraList" onsubmit="return false">
		<input type="hidden" name="selHyoujiKensuList" value="<%=Request("selHyoujiKensuList")%>"></form>
	<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent" onsubmit="return false"></form>
	</form>
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false">
	</form>
	</table>

</body>
</html>
