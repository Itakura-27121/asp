<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名	: command.asp
'*  版数			: 001
'*  機能概要		: コマンドフレームを表示
'*  備考			:
'*  更新履歴　　	: 2001/10/30 Ver 001 版数を001とする  by 高松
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
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
	
//コマンドボタン動作処理
function afKensaku1()
{
document.imgKensaku.src="../images/kensakukaishi_on.gif";
}
function afKensaku2()
{
document.imgKensaku.src="../images/kensakukaishi.gif";
}
function afKoushin1()
{
document.imgKoushin.src="../images/Koushin_on.gif";
}
function afKoushin2()
{
document.imgKoushin.src="../images/Koushin.gif";
}
function afFuriwake1()
{
document.imgFuriwake.src="../images/tsukiyosanfuriwake_on.gif";
}
function afFuriwake2()
{
document.imgFuriwake.src="../images/tsukiyosanfuriwake.gif";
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
	<% csAskEnd "売上日別予算入力" %>
	return true;
}

-->
</script>
<% 
	call csGetCookie	'クッキー取得関数の呼び出し
%>
</head>
<body>
<table height="100%" width="100%">
<tr><td valign="middle" ALIGN="center">


<%	'HTML文作成
	'初期表示
	%>
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%"><tr>
		<!--プレビューボタン(使用可)-->
		<td nowrap align="center">
			<a href="command.asp#" target="_self" onMouseOver="afKensaku1()" onMouseOut="afKensaku2()">
				<img src="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" 
					onclick="parent.fraKensaku.document.frmKensaku.hidPhase.value=1;parent.fraKensaku.document.frmKensaku.submit();" 
					border="0" width="90" height="18"></a></td></tr>
		<%
		if Request("hidKosinPhase") = "1" then
		%>
			<!--更新ボタン(使用可)-->
			<tr><td align="center" nowrap>
			<a href="command.asp#" target="_self" onMouseOver="afKoushin1()" onMouseOut="afKoushin2()">
			<img src="../images/koushin.gif" name="imgKoushin" alt="更新"
				onclick="parent.fraMeisai.afKosinProc();" border="0" width="90" height="18"></td></a></tr>
		<%
		else
		%>
			<!--更新ボタン(使用不可)-->
			<tr><td align="center" nowrap>
			<img src="../images/koushin_disable.gif" name="imgUpdateimg" alt="更新不可" border="0" width="90" height="18"></td></tr>
		<%
		end if
		%>
		<%
		if Request("hidFuriwakePhase") = "1" then
		%>
			<!--月予算振分ボタン(使用可)-->
			<tr><td align="center" nowrap>
			<a href="command.asp#" target="_self" onMouseOver="afFuriwake1()" onMouseOut="afFuriwake2()">
			<img src="../images/tsukiyosanfuriwake.gif" name="imgFuriwake" alt="月予算振分"
				onclick="parent.fraMeisai.afYosanFuriwake();parent.fraMeisai.afCheckProc();" border="0" width="90" height="18"></td></a></tr>
		<%
		else
		%>
			<!--月予算振分ボタン(使用不可)-->
			<tr><td align="center" nowrap>
			<img src="../images/tsukiyosanfuriwake_disable.gif" name="imgFuriwake" alt="月予算振分不可" border="0" width="90" height="18"></td></tr>
		<%
		end if
		%>
		<!--ﾒﾆｭｰに戻るボタン(使用可)-->
		<tr><td align="center" NOWRAP>
				<a href="command.asp#" target="_self" onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
					<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" 
						onclick="if(afAskEnd()){frmMenu.submit();}" 
						border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
		<tr><td align="center" NOWRAP>
				<a href="command.asp#" target="_self" onMouseOver="imgTop1()" onMouseOut="imgTop2()">
					<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" 
						onclick="if(afAskEnd()){frmTop.submit();}" 
						border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
	</table>
	<%
%>

	</td>
	</tr>
	


	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
	</form>
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false">
	</form>
	</table>	

</body>
</html>
