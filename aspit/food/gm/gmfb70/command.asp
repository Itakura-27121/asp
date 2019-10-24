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
'*  版数　　　　　: 1.0.0
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　  : 2005/02/25 Ver 001 版数を001とする  by 元野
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

<%'コマンドボタン動作処理%>
<%'//******************検索処理*************************/%>
function afKensakuimg1()
{
document.imgKensaku.src="../images/kensakukaishi_on.gif";
}
function afKensakuimg2()
{
document.imgKensaku.src="../images/kensakukaishi.gif";
}
<%'/*********************************************************/%>
<%'//******************メニューへ戻る*************************/%>
function afMenuimg1()
{
document.imgMenu.src="../images/menu_on.gif";
}
function afMenuimg2()
{
document.imgMenu.src="../images/menu.gif";
}
<%'/*********************************************************/%>
<%'//********************トップに戻る*************************/%>
function afTopimg1()
{
document.imgTop.src="../images/top_on.gif";
}
function afTopimg2()
{
document.imgTop.src="../images/top.gif";
}
<%'/*********************************************************/%>
<%'//*********************日別設定***************************/%>
function afCalendarimg1()
{
document.imgCalendar.src="../images/hibetusettei_on.gif";
}
function afCalendarimg2()
{
document.imgCalendar.src="../images/hibetusettei.gif";
}
<%'/**********************************************************/%>
<%'//*********************配送確認ｶﾚﾝﾀﾞｰ**********************/%>
function afHaisoCalendarimg1()
{
document.imgHaisoCalendar.src="images/haisokakunin_on.gif";
}
function afHaisoCalendarimg2()
{
document.imgHaisoCalendar.src="images/haisoukakunin.gif";
}
<%'/**********************************************************/%>
<%'//*****************プログラム終了確認**********************/%>
function askEnd()
{
	//プログラム終了確認
	<% csAskEnd "配送マスタ" %>
	return true;
}
<%'/**********************************************************/%>
//検索開始
function KensakuKaishi()
{
	var apintCheck;
	var apintIdx;
	
	//配送
	parent.fraList.document.frmSearch.action="meisaiA.asp";

	if(parent.fraList.document.frmSearch.rdoJoken[1].checked==true){ 
		//締時間
		parent.fraList.document.frmSearch.action="meisai_shime.asp";
	}
	parent.fraList.document.frmSearch.submit();
	parent.fraUpdate.location.href="../null.asp";
}

//表示件数セット
function asSetCookie()
{
	csSetCookie("DefaultKensu",parent.fraList.document.frmSearch.selKensu.value);
}
-->
</script>

<%
	call csSetCookie
%>
</head>
<body>
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%" height="100%">
	<tr><td NOWRAP>
	<!--コマンドボタン-->
	<table ALIGN="center" width="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<tr>
			<!--検索ボタン(使用可)-->
<%			if Request("kensaku") = "1" then	%>
				<td NOWRAP ALIGN="center">
				<img SRC="../images/kensakukaishi_disable.gif" name="imgKensaku" alt="検索" border="0" WIDTH="90" HEIGHT="18"></td></a>
<%			else	%>
				<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
				<img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="KensakuKaishi();asSetCookie();" border="0" WIDTH="90" HEIGHT="18"></td></a>
<%			end if	%>
		</tr>
 		<tr>
			<!--日別設定ボタン(使用可)-->
			<td nowrap align="center"><a href="#" target="_self" onMouseOver="afCalendarimg1()" onMouseOut="afCalendarimg2()">
			<img src="../images/hibetusettei.gif" name="imgCalendar" alt="配送ｶﾚﾝﾀﾞｰ" onclick="JavaScript:parent.fraTitle.asOpenWin(0);" border="0" width="90" height="18"></td></a>
		</tr>
			<!--配送確認ｶﾚﾝﾀﾞｰボタン(使用可)-->
 <!--		<tr>
			<td nowrap align="center"><a href="#" target="_self" onMouseOver="afHaisoCalendarimg1()" onMouseOut="afHaisoCalendarimg2()">
			<img src="images/haisoukakunin.gif" name="imgHaisoCalendar" alt="配送確認ｶﾚﾝﾀﾞｰ" onclick="JavaScript:parent.fraTitle.asOpenWin(1);" border="0" width="90" height="18"></td></a>
		</tr>-->
		<tr>
		    <!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
			<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(askEnd()){JavaScript:parent.fraTitle.asWindowChk();frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>
		<tr>
		    <!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
			<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
			<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(askEnd()){JavaScript:parent.fraTitle.asWindowChk();frmLogin.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>
	</table>
	</td></tr>
	</table>



<!--ﾒﾆｭｰ画面に戻る-->
<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
</form>
<!--ﾛｸﾞｲﾝID入力画面に戻る-->
<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
</form>
</body>
</html>
