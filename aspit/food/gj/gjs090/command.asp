<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/03/01 Ver 001 版数を001とする  by 白石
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
	<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--

//コマンドボタン動作処理

//**********************検索*******************************/
function afKensakuimg1()
{
document.imgKensaku.src="../images/kensakukaishi_on.gif";
}
function afKensakuimg2()
{
document.imgKensaku.src="../images/kensakukaishi.gif";
}
/*********************************************************/

//******************メニューへ戻る*************************/
function afMenuimg1()
{
document.imgMenu.src="../images/menu_on.gif";
}
function afMenuimg2()
{
document.imgMenu.src="../images/menu.gif";
}
/*********************************************************/

//********************トップに戻る*************************/
function afTopimg1()
{
document.imgTop.src="../images/top_on.gif";
}
function afTopimg2()
{
document.imgTop.src="../images/top.gif";
}
/*********************************************************/

//*****************プログラム終了確認**********************/
function askEnd()
{
	<% csAskEnd "受注データ受信" %>
	return true;
}
/*********************************************************/

//***********エラーチェック*************/
function afErrChk()
{
	if (parent.fraList.document.frmSearch.selMenyKBNList.value=="0"){
		if (parent.fraList.document.frmSearch.selGyotaiList.value==""){
			alert ("業態名を選択してください")
			parent.fraList.document.frmSearch.selGyotaiList.focus();
			return false;
		}	
		if (parent.fraList.document.frmSearch.selMenuBumonList.value==""){
			alert ("メニュー部門名を選択してください");
			parent.fraList.document.frmSearch.selMenuBumonList.focus();
			return false;
		}	
	}
	return true;
}
/**************************************/

-->
</script>

<body>

	<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 height=80px>
		<TR><TD NOWRAP>
		<!--コマンドボタン-->
		<table  width="110px" BORDER="0" CELLSPACING="0" CELLPADDING="0">
			<tr>
			    <!--ﾒﾆｭｰに戻るボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
				<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る"  
				onclick="if(askEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
			</tr>
			<tr>
			    <!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
				<img SRC="../images/top.gif" name="imgTop" alt="topに戻る"  
				onclick="if(askEnd()){frmLogin.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
			</tr>
		</table>
		</TD></TR>

		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
		</form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
		</form>
	</TABLE>

</body>
</html>
<SCRIPT Language="JavaScript">
<!--
	history.forward();		//ブラウザの戻るボタンを無効化
-->
</SCRIPT>

