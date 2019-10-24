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
'*  版数　　　　　: 1.0.0
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　  : 2005/02/24 Ver 001 版数を001とする  by 元野
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">
<script Language="JavaScript">
<!--

	//ブラウザの戻るボタンを無効化
	history.forward();

<%'コマンドボタン動作処理%>
<%'//******************更新処理*************************/%>
function koushinimg1()
{
	if (koushinimg.disabled==false){
	document.koushinimg.src="../images/koushin_on.gif";}
}
function koushinimg2()
{
	if (koushinimg.disabled==false){
	document.koushinimg.src="../images/koushin.gif";}
}
<%'/*********************************************************/%>
<%'//******************メニューへ戻る*************************/%>
function imgMenu1()
{
document.imgMenu.src="../images/menu_on.gif";
}
function imgMenu2()
{
document.imgMenu.src="../images/menu.gif";
}
<%'/*********************************************************/%>
<%'//********************トップに戻る*************************/%>
function imgTop1()
{
document.imgTop.src="../images/top_on.gif";
}
function imgTop2()
{
document.imgTop.src="../images/top.gif";
}
<%'/*********************************************************/%>
<%'//*****************プログラム終了確認**********************/%>
function afAskEnd()
{
	<%'//プログラム終了確認%>
	<% csAskEnd "店舗配送設定" %>
	return true;
}
<%'/*********************************************************/%>

-->
</script>
<% dim startPosi
	
	call csGetCookie	'クッキー取得関数の呼び出し
%>
</head>
<body>
<table height="100%" width="100%">
<tr><td valign="middle" ALIGN="center">


<%	'HTML文作成
	'初期表示	%>
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
<%	select case Request("hidPhase")
	Case "0"%>
		<!--更新ボタン(使用不可)-->
		<tr>
			<td NOWRAP align="center">
				<img SRC="../images/koushin_disable.gif" name="imgKoushin" alt="" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>

<%	Case else%>
		<!--更新ボタン(使用可)-->
		<tr>
			<td nowrap align="center">
				<a href="#" target="_self" onMouseOver="koushinimg1()" onMouseOut="koushinimg2()">
					<img src="../images/koushin.gif" name="koushinimg" alt="更新" onclick="parent.fraMeisai.frmMeisai.submit();" border="0" width="90" height="18"></td></a>	
		</tr>

<%	end select%>

		<!--ﾒﾆｭｰに戻るボタン(使用可)-->
		<tr>
			<td align="center" NOWRAP>
				<a href="command.asp?hidstart=0&amp;hidCommandPhase=<%=Request("hidCommandPhase")%>" target="_self" onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
					<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
		<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
		<tr>
			<td align="center" NOWRAP>
				<a href="command.asp?hidstart=<%=Request("hidstart")%>&amp;hidCommandPhase=<%=Request("hidCommandPhase")%>&amp;nextjyoken=<%=request("nextjyoken")%>" target="_self" onMouseOver="imgTop1()" onMouseOut="imgTop2()">
					<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(afAskEnd()){frmTop.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
	</table>
	<%
%>

	</td>
	</tr>
	


	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
	</form>
	<form action="../gaf100/default.asp?hidstr=1&amp;nextjyoken=<%=request("nextjyoken")%>" method="POST" name="frmUrinyu" target="_parent">
	</form>
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false">
	</form>
	
	</table>	

</body>
</html>
