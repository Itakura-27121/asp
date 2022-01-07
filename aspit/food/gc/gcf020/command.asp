<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/10/18 Ver 001 版数を001とする  by 志藤
'*  　　　　      : Rev 22.1.5 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 川上
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<%
dim apintPhase

	apintPhase = Request("hidCommandPhase")
	if  Request("hidCommandPhase") = "" then
		apintPhase = 0
	else
		apintPhase = Request("hidCommandPhase")
	end if
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GC_STYLESHEET %>">
<script Language="JavaScript">
<!--
//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}
//コマンドボタン動作処理
function imgKensaku1()
{
    if (afIsEnabled(document.imgKensaku)) {
        document.imgKensaku.src="../images/kensakukaishi_on.gif";
    }
}
function imgKensaku2()
{
    if (afIsEnabled(document.imgKensaku)) {
        document.imgKensaku.src="../images/kensakukaishi.gif";
    }
}
function imgKoushin1()
{
    if (afIsEnabled(document.imgKoushin)) {
        document.imgKoushin.src="../images/koushin_on.gif";
    }
}
function imgKoushin2()
{
    if (afIsEnabled(document.imgKoushin)) {
        document.imgKoushin.src="../images/koushin.gif";
    }
}
function imgHakko1()
{
    if (afIsEnabled(document.imgHakko)) {
        document.imgHakko.src="../images/hakko_on.gif";
    }
}
function imgHakko2()
{
    if (afIsEnabled(document.imgHakko)) {
        document.imgHakko.src="../images/hakko.gif";
    }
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
//プログラム終了確認
function afAskEnd()
{
	<% csAskEnd "請求一覧" %>
	return true;
}
//検索開始
function KensakuKaishi()
{
    if (afIsEnabled(document.imgKensaku)) {
        imgKensaku.setAttribute("disabled", true);
        parent.fraList.Kensaku();
    }
}
//データ更新開始
function KoushinKaishi()
{
    if (afIsEnabled(document.imgKoushin)) {
        imgKoushin.setAttribute("disabled", true);
        parent.fraMeisai.Koushin();
    } else {
        imgKoushin.removeAttribute("disabled");
    }
}
//発行開始
function HakkoKaishi()
{
    if (afIsEnabled(document.imgHakko)) {
        imgHakko.setAttribute("disabled", true);
        parent.fraMeisai.Hakko();
    } else { 
        imgHakko.removeAttribute("disabled");
    }
}
history.forward();	//ブラウザの戻るボタンを無効化
-->
</script>
</head>
<body>
<%	'HTML文作成
	select case apintPhase
	Case "1"
	'検索後表示
		%>
		<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
			<!--検索ボタン(使用可)-->
			<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgKensaku1()" onMouseOut="imgKensaku2()">
			<img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="KensakuKaishi();" border="0" WIDTH="90" HEIGHT="18"></a></td>
			</tr>
			<!--更新ボタン(使用可)-->
			<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgKoushin1()" onMouseOut="imgKoushin2()">
			<img SRC="../images/koushin.gif" name="imgKoushin" alt="更新" onclick="KoushinKaishi();" border="0" WIDTH="90" HEIGHT="18"></a></td>
			</tr>
			<!--発行ボタン(使用可)-->
			<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgHakko1()" onMouseOut="imgHakko2()">
			<img SRC="../images/hakko.gif" name="imgHakko" alt="発行" onclick="HakkoKaishi();" border="0" WIDTH="90" HEIGHT="18"></a></td>
			</tr>
			<!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
			<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
			</tr>
			<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
			<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgTop1()" onMouseOut="imgTop2()">
			<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(afAskEnd()){frmTop.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
			</tr>
		</table>
		<%
	Case "0"
	'初期表示
		%>
		<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
			<!--検索ボタン(使用可)-->
			<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgKensaku1()" onMouseOut="imgKensaku2()">
			<img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="KensakuKaishi();" border="0" WIDTH="90" HEIGHT="18"></a></td>
			</tr>
			<!--更新ボタン(使用不可)-->
			<tr><td align="center" NOWRAP>
			<img SRC="../images/koushin_disable.gif" name="imgKoushin" alt="更新不可" WIDTH="90" HEIGHT="18"></td>
			</tr>
			<!--発行ボタン(使用不可)-->
			<tr><td align="center" NOWRAP>
			<img SRC="../images/hakko_disable.gif" name="imgHakko" alt="発行不可" WIDTH="90" HEIGHT="18"></td>
			</tr>
			<!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
			<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
			</tr>
			<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
			<tr><td align="center" NOWRAP>
			<a href="#" target="_self" onMouseOver="imgTop1()" onMouseOut="imgTop2()">
			<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(afAskEnd()){frmTop.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
			</tr>
		</table>
		<%
	end select
%>
<!--ﾒﾆｭｰ画面に戻る-->
<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
</form>
<!--ﾛｸﾞｲﾝID入力画面に戻る-->
<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false">
</form>
</body>
</html>
