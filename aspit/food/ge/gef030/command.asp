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
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/12/27 Ver 001 版数を001とする  by 山村
'*                : 2007/02/20 Rev7.2.23 新勤怠対応 by 安倍
'*                : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GE_STYLESHEET %>">
<script Language="JavaScript">
<!--

	//ブラウザの戻るボタンを無効化
	history.forward();

//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}

//コマンドボタン動作処理
function afKensaku1() {
    if(afIsEnabled(document.imgKensaku)) {
		document.imgKensaku.src="../images/kensakukaishi_on.gif";
	}
}
function afKensaku2() {
    if(afIsEnabled(document.imgKensaku)) {
		document.imgKensaku.src="../images/kensakukaishi.gif";
	}
}
function afMenu1() {
    if(afIsEnabled(document.imgMenu)) {
		document.imgMenu.src="../images/menu_on.gif";
	}
}
function afMenu2() {
    if(afIsEnabled(document.imgMenu)) {
		document.imgMenu.src="../images/menu.gif";
	}
}
function afTop1() {
    if(afIsEnabled(document.imgTop)) {
		document.imgTop.src="../images/top_on.gif";
	}
}
function afTop2() {
    if(afIsEnabled(document.imgTop)) {
		document.imgTop.src="../images/top.gif";
	}
}
function asDisable(apMode) {
<%	If Session("wk_ComType") = "3" Then %>
	if(apMode == true) {
		document.imgKensaku.src = "../images/kensakukaishi_disable.gif";
		document.imgKensaku.setAttribute("disabled", true);
	} else {
		document.imgKensaku.src = "../images/kensakukaishi.gif";
		document.imgKensaku.removeAttribute("disabled");
	}
<%	End If %>
}
function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "シフト作成" %>
	return true;
}
function asOnClickKensaku() {
    if (afIsEnabled(document.imgKensaku)) {
        asDisable(true);
        parent.fraKensaku.document.frmKensaku.submit();
    }
}
//-->
</script>

</head>
<%	if Session("wk_ComType")<>"3" then %>
<body onload="frmMeisai.submit();">
<%	else %>
<body>
<%	end if %>
	<table height="100%" width="100%">
		<tr><td valign="middle" ALIGN="center">
			<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
		<!--検索ボタン(使用可)-->
 				<tr><td align="center" nowrap>
					<a href="command.asp#" target="_self" onMouseOver="afKensaku1()" onMouseOut="afKensaku2()">
<%	if Session("wk_ComType")="3" then	%>
						<img src="../images/Kensakukaishi.gif" name="imgKensaku" alt="検索" 
							onclick="asOnClickKensaku();"
							border="0" width="90" height="18"></td></a>
<%	end if	%>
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
		</td></tr>
	</table>

	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
	</form>
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false">
	</form>
	<!--検索-->
	<form action="meisai.asp?selTenpo=<%= Session("WK_BrcCD")%>" method="POST" name="frmMeisai" target="fraMeisai">
	</form>
</body>
</html>

