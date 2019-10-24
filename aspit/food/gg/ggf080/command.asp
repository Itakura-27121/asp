<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/02/14 Ver 001 版数を001とする  by 中本
'*                : Rev 12.9.9  新ﾚｼﾋﾟに対応 by 酒匂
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
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">
<script language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//コマンドボタン動作処理
function afKensakuimg1()
{
	if (imgKensaku.disabled==false){
		document.imgKensaku.src="../images/kensakukaishi_on.gif";
	}
}
function afKensakuimg2()
{
	if (imgKensaku.disabled==false){
		document.imgKensaku.src="../images/kensakukaishi.gif";
	}
}
function afMenuimg1()
{
document.imgMenu.src="../images/menu_on.gif";
}
function afMenuimg2()
{
document.imgMenu.src="../images/menu.gif";
}
function afTopimg1()
{
document.imgTop.src="../images/top_on.gif";
}
function afTopimg2()
{
document.imgTop.src="../images/top.gif";
}
function imgtojiru1()
{
document.imgtojiru.src="../images/tojiru_on.gif";
}
function imgtojiru2()
{
document.imgtojiru.src="../images/tojiru.gif";
}

function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "メニュー廃棄入力" %>
	return true;
}

//ウィンドウを閉じる
function asWindowClose()
{
    top.window.close();
}

-->
</script>
</head>

<body>
	<table align="center" border="0" cellspacing="0" cellpadding="0" width="100%" height="100%">
	<tr><td nowrap>
	<!--コマンドボタン-->
		<table  align="center" border="0" cellspacing="0" cellpadding="0" width="100%">
<%	if Request("hidSrchFlg") = "0" and Request("hidProcID") = "GGF070" then%>	
			<tr>
				<!--検索ボタン(使用不可)-->
				<td nowrap align="center">
				<img src="../images/kensakukaishi_disable.gif" name="imgKensaku" alt="検索不可" 
					onclick="" border="0" width="90px" height="18px"></td></a></tr>
<%	else%>
			<tr>
				<!--検索ボタン(使用可)-->
				<td nowrap align="center">
				<a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
				<img src="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" 
					onclick="parent.fraList.afSearch();" 
					border="0" width="90px" height="18px"></td></a></tr>
<%	end if%>
<%	if Request("hidProcID") <> "" then%>	
			<tr>
				<!--閉じるボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="command_input.asp#" target="_self" onMouseOver="imgtojiru1();" onMouseOut="imgtojiru2()">
					<img SRC="../images/tojiru.gif" name="imgtojiru" alt="前画面へ戻る"
						onclick="JavaScript:parent.fraTitle.asSyokuzaiWindowChk();asWindowClose();"	border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
<%	else%>
			<tr>
			    <!--ﾒﾆｭｰに戻るボタン(使用可)-->
				<td nowrap align="center">
				<a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
				<img src="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る"  
					onclick="if(afAskEnd()){JavaScript:parent.fraTitle.asSyokuzaiWindowChk();frmMenu.submit();}" border="0" width="90px" height="18px"></td></a></tr>
			<tr>
			    <!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
				<td nowrap align="center">
				<a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
				<img src="../images/top.gif" name="imgTop" alt="topに戻る"  
					onclick="if(afAskEnd()){JavaScript:parent.fraTitle.asSyokuzaiWindowChk();frmLogin.submit();}" border="0" width="90px" height="18px"></td></a></tr>
<%	end if%>
		</table>
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<% = Session("WK_ComType") %>" method="POST" name="frmMenu" target="_parent"></form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<% = Application("Food_To_Portal") %>" method="POST" name="frmLogin" target="_parent" onsubmit="return false"></form>
	</td></tr></table>

</body>
</html>