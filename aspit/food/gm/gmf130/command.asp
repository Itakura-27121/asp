<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ?t?@?C?????@  : command.asp
'*  ?A???@?@?@?@?@: 001
'*  ?@?\?T?v?@?@?@: ?R?}???h?a?E?d?\?|
'*  ?o?l?@?@?@?@?@:
'*  ?X?V???d?@?@?@: 2001/01/22 Ver 001 ?A???d001?A?・?e  by ?R?o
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
function imgKensaku1()
{
document.imgKensaku.src="../images/kensakukaishi_on.gif";
}
function imgKensaku2()
{
document.imgKensaku.src="../images/kensakukaishi.gif";
}
function imgKoushin1()
{
document.imgKoushin.src="../images/koushin_on.gif";
}
function imgKoushin2()
{
document.imgKoushin.src="../images/koushin.gif";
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
	<% csAskEnd "店舗別仕入先営業所設定" %>
	return true;
}
//仕入先CD選択チェック
function afChkShiireCd()
{
	parent.fraMeisai.location.href="koushin.asp?nullpage=1";
	if (document.frmKensaku.hidShiireCd.value==""){
		alert("仕入先を選択してください")
		return false
	}
	return true
}
//仕入先CDの再取得
function afShiireCdSet()
{
var apintCd
	apintCd=parent.fraKensaku.document.frmChoose.selShiireList.value;
	frmKensaku.hidShiireCd.value=apintCd;
	frmKoushin.hidShiireCd.value=apintCd;
}
-->
</script>
</head>
<!--検索-->

<%	'HTML文作成
	select case Request("hidCommandPhase")
	Case "1"
	'検索後表示
		%>
	<body onload="afShiireCdSet();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr><td>
			<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
				<!--検索ボタン(使用可)-->
				<tr><td align="center" NOWRAP>
				<a href="#" target="_self" onMouseOver="imgKensaku1()" onMouseOut="imgKensaku2()">
				<img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="if(afChkShiireCd()){frmKensaku.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
				</tr>
				<!--更新ボタン(使用可)-->
				<tr><td align="center" NOWRAP>
				<a href="#" target="_self" onMouseOver="imgKoushin1()" onMouseOut="imgKoushin2()">
				<img SRC="../images/koushin.gif" name="imgKoushin" alt="更新" onclick="if(afChkShiireCd()){parent.fraList.document.frmSend.hidPhase.value=1;parent.fraList.document.frmSend.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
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
		</td></tr>
		<%
	Case else
	'初期表示
		%>
	<body onload="afShiireCdSet();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr><td>
			<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
				<!--検索ボタン(使用可)-->
				<tr><td align="center" NOWRAP>
				<a href="#" target="_self" onMouseOver="imgKensaku1()" onMouseOut="imgKensaku2()">
				<img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="if(afChkShiireCd()){frmKensaku.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
				</tr>
				<!--更新ボタン(使用不可)-->
				<tr><td align="center" NOWRAP>
				<img SRC="../images/koushin_disable.gif" name="imgKoushin" alt="更新不可" WIDTH="90" HEIGHT="18"></td>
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
		</td></tr>
		<%
	end select
%>
<!--検索-->
<form action="list.asp" method="POST" name="frmKensaku" target="fraList">
	<input type="hidden" name="hidShiireCd">			<!--検索画面でのサイクル選択からvalueが設定-->
	<input type="hidden" name="hidPhase" value="0">
</form>
<!--更新-->
<form action="list.asp" method="POST" name="frmKoushin" target="fraList">
	<input type="hidden" name="hidShiireCd">			<!--検索画面でのサイクル選択からvalueが設定-->
	<input type="hidden" name="hidPhase" value="1">
</form>
<!--ﾒﾆｭｰ画面に戻る-->
<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
</form>
<!--ﾛｸﾞｲﾝID入力画面に戻る-->
<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false">
</form>
		</table>


</body>
</html>
