<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド画面を表示
'*  備考        :
'*  更新履歴    : 2008/03/12 Ver 001 版数を001とする  by 姫原
'*              : 2011/08/19 Rev 11.8.19 新売上管理対応  by 橋本
'*              : Rev 22.1.4   No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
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

//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}

//コマンドボタン動作処理
function kensakuimg1()
{
    document.kensakuimg.src="../images/kensakukaishi.gif";
}
function kensakuimg2()
{
    document.kensakuimg.src="../images/kensakukaishi_on.gif";
}
function koushinimg1()
{
    if (afIsEnabled(document.koushinimg)) {
        document.koushinimg.src="../images/koushin.gif";
    }
}
function koushinimg2()
{
    if (afIsEnabled(document.koushinimg)) {
        document.koushinimg.src="../images/koushin_on.gif";
    }
}
function koushinimg3()
{
    document.koushinimg.src="../images/koushin_disable.gif";
}
function menuimg1()
{
    document.menuimg.src="../images/menu_on.gif";
}
function menuimg2()
{
    document.menuimg.src="../images/menu.gif";
}
function topimg1()
{
    document.topimg.src="../images/top_on.gif";
}
function topimg2()
{
    document.topimg.src="../images/top.gif";
}
function AskEnd()
{
	//プログラム終了確認
	<% csAskEnd "平均単価入力" %>
	return true;
}
function asOn()
{
    koushinimg.removeAttribute("disabled");
    koushinimg1();
}
function asOff()
{
    koushinimg.setAttribute("disabled", true);
    koushinimg3();
}
function onClickKensaku() {
    if (parent.fraKensaku.afKensakuChk()) {
        parent.fraKensaku.frmSearch.submit();
    }
}
function onClickKoushin() {
    if (afIsEnabled(document.koushinimg) && parent.fraMeisai.afKoushinChk()) {
        asOff();
        parent.fraMeisai.frmMeisai.submit();
    }
}
-->
</script>
</head>
<body onload="asOff();">
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<tr><td height=50px></td></tr>
		<tr>
			<!--検索ボタン-->
			<td NOWRAP ALIGN="center">
				<a href="command.asp#" target="_self" onMouseOver="kensakuimg2()" onMouseOut="kensakuimg1()">
				<img SRC="../images/kensakukaishi.gif" name="kensakuimg" alt="検索" onclick="onClickKensaku()" border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>
		<tr>
			<!--更新ボタン-->
			<td NOWRAP ALIGN="center">
				<a href="command.asp#" target="_self" onMouseOver="koushinimg2()" onMouseOut="koushinimg1()">
				<img SRC="../images/koushin.gif" name="koushinimg" alt="更新" onclick="onClickKoushin()" border="0" WIDTH="90" HEIGHT="18" disabled></td></a>
		</tr>

	<% If CStr(Session("ComType"))=CStr(CON_ASPIT) Then %>
		<tr>
			<!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<td NOWRAP><a href="#" target="_self" onMouseOver="menuimg1()" onMouseOut="menuimg2()">
			<img SRC="../images/menu.gif" name="menuimg" alt="ﾒﾆｭｰに戻る" onclick="if(AskEnd()){menu.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
		</tr>
		<tr>
			<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
			<td NOWRAP><a href="#" target="_self" onMouseOver="topimg1()" onMouseOut="topimg2()">
			<img SRC="../images/top.gif" name="topimg" alt="topに戻る" onclick="if(AskEnd()){login.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
		</td>
		</tr>
	<% End If %>

	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="menu" target="_parent">
	</form>
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<%=Application("Food_To_Portal")%>" method="POST" name="login" target="_parent" onsubmit="return false">
	</form>
	</table>
</body>
</html>
