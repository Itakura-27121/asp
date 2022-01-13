<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/04/25 Ver 001 版数を001とする  by 林田
'*  　　　　　　　: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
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
	<% csAskEnd "店舗営業所設定マスタ" %>
	return true;
}
//企業CD選択チェック
function afChkShiireCd()
{
	parent.fraMeisai.location.href="koushin.asp?nullpage=1";
	if (document.frmKensaku.hidKigyoCd.value==""){
		alert("企業を選択してください")
		return false
	}
	return true
}
//企業CDの再取得
function afKigyoCdSet()
{
var apintCd
	apintCd=parent.fraKensaku.document.frmChoose.selKigyoList.value;
	frmKensaku.hidKigyoCd.value=apintCd;
	frmKoushin.hidKigyoCd.value=apintCd;
}
//検索ボタン押下時
function asOnClickKensaku()
{
    if (afIsEnabled(document.imgKensaku)) {
        if (afChkShiireCd()) {
            imgKensaku.setAttribute("disabled", true);
            imgKensaku.src="../images/kensakukaishi_disable.gif";
            frmKensaku.submit();
        }
    }
}
//更新ボタン押下時
function asOnClickKoushin()
{
    if (afIsEnabled(document.imgKoushin)) {
        if (afChkShiireCd()) {
            imgKoushin.setAttribute("disabled", true);
            imgKoushin.src="../images/koushin_disable.gif";
            parent.fraList.document.frmSend.hidPhase.value=1;
            parent.fraList.document.frmSend.submit();
        }
    }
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
	<body onload="afKigyoCdSet();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr><td>
			<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
				<!--検索ボタン(使用可)-->
				<tr><td align="center" NOWRAP>
				<a href="#" target="_self" onMouseOver="imgKensaku1()" onMouseOut="imgKensaku2()">
				<img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="asOnClickKensaku();" border="0" WIDTH="90" HEIGHT="18"></a></td>
				</tr>
				<!--更新ボタン(使用可)-->
				<tr><td align="center" NOWRAP>
				<a href="#" target="_self" onMouseOver="imgKoushin1()" onMouseOut="imgKoushin2()">
				<img SRC="../images/koushin.gif" name="imgKoushin" alt="更新" onclick="asOnClickKoushin();" border="0" WIDTH="90" HEIGHT="18"></a></td>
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
	<body onload="afKigyoCdSet();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr><td>
			<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
				<!--検索ボタン(使用可)-->
				<tr><td align="center" NOWRAP>
				<a href="#" target="_self" onMouseOver="imgKensaku1()" onMouseOut="imgKensaku2()">
				<img SRC="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="asOnClickKensaku();" border="0" WIDTH="90" HEIGHT="18"></a></td>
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
	<input type="hidden" name="hidKigyoCd">			<!--検索画面でのサイクル選択からvalueが設定-->
	<input type="hidden" name="hidPhase" value="0">
</form>
<!--更新-->
<form action="list.asp" method="POST" name="frmKoushin" target="fraList">
	<input type="hidden" name="hidKigyoCd">			<!--検索画面でのサイクル選択からvalueが設定-->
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
