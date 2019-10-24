<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/10/04 Ver 001 版数を001とする  by 高松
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
<link rel="StyleSheet" type="text/css" href="<% = GE_STYLESHEET %>">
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
function afSaiKeisan1()
{
document.imgSaiKeisan.src="../images/saikeisan_on.gif";
}
function afSaiKeisan2()
{
document.imgSaiKeisan.src="../images/saikeisan.gif";
}
function afKoushin1()
{
document.imgKoushin.src="../images/Koushin_on.gif";
}
function afKoushin2()
{
document.imgKoushin.src="../images/Koushin.gif";
}
function afMenu1()
{
document.imgMenu.src="../images/menu_on.gif";
}
function afMenu2()
{
document.imgMenu.src="../images/menu.gif";
}
function afTop1()
{
document.imgTop.src="../images/top_on.gif";
}
function afTop2()
{
document.imgTop.src="../images/top.gif";
}
function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "曜日別売上割合入力" %>
	return true;
}

function afSaiKeisan()
{
	if (confirm("再計算を行うと全データが再作成されますがよろしいですか？")) {
		parent.fraKensaku.document.frmKensaku.hidPhase.value=2;
		parent.fraKensaku.document.frmKensaku.submit();}
}
-->
</script>

</head>
<body>
<table height="100%" width="100%">
<tr><td valign="middle" ALIGN="center">

	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
		<!--検索ボタン(使用可)-->
 		<tr><td align="center" nowrap>
			<a href="command.asp#" target="_self" onMouseOver="afKensaku1()" onMouseOut="afKensaku2()">
			<img src="../images/Kensakukaishi.gif" name="imgKensaku" alt="検索" 
				onclick="parent.fraKensaku.document.frmKensaku.hidPhase.value=1;parent.fraKensaku.document.frmKensaku.submit();" border="0" width="90" height="18"></td></a>
		</tr>
		
		<!--再計算ボタン(使用可)-->
 		<tr><td align="center" nowrap>
			<a href="command.asp#" target="_self" onMouseOver="afSaiKeisan1()" onMouseOut="afSaiKeisan2()">
			<img src="../images/saikeisan.gif" name="imgSaiKeisan" alt="再計算" 
				onclick="afSaiKeisan();" border="0" width="90" height="18"></a></td>
		</tr>
		
		<tr>
		<%
		if Request("hidCommandPhase") = "1" then
		%>
			<!--更新ボタン(使用可)-->
			<td align="center" nowrap>
			<a href="command.asp#" target="_self" onMouseOver="afKoushin1()" onMouseOut="afKoushin2()">
			<img src="../images/koushin.gif" name="imgKoushin" alt="更新"
				onclick="parent.fraMeisai.afCheckProc();" border="0" width="90" height="18"></td></a>
		<%
		else
		%>
			<!--更新ボタン(使用不可)-->
			<td align="center" nowrap>
			<img src="../images/koushin_disable.gif" name="imgUpdateimg" alt="更新不可" border="0" width="90" height="18"></td>
		<%
		end if
		%>
		</tr>
		<!--ﾒﾆｭｰに戻るボタン(使用可)-->
		<tr><td align="center" nowrap>
			<a href="command.asp#" target="_self" onMouseOver="afMenu1()" onMouseOut="afMenu2()">
			<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" 
				onclick="if(afAskEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
		
		<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
		<tr><td align="center" nowrap>
			<a href="command.asp#" target="_self" onMouseOver="afTop1()" onMouseOut="afTop2()">
			<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" 
				onclick="if(afAskEnd()){frmTop.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
	</table>
	</td>
	</tr>
</table>	

<!--ﾒﾆｭｰ画面に戻る-->
<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
</form>
<!--ﾛｸﾞｲﾝID入力画面に戻る-->
<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false">
</form>

</body>
</html>
