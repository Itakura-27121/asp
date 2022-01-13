<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド画面を表示
'*  備考        :
'*  更新履歴    : 2008/03/04 Ver 001 版数を001とする  by 姫原
'*              : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'*              : Rev 22.1.7   No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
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
<link rel="StyleSheet" type="text/css" href="<% = GF_STYLESHEET %>">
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
    if (afIsEnabled(document.kensakuimg)) {
        document.kensakuimg.src="../images/kensakukaishi_on.gif";
    }
}
function kensakuimg2()
{
    if (afIsEnabled(document.kensakuimg)) {
        document.kensakuimg.src="../images/kensakukaishi.gif";
    }
}
function koushinimg1()
{
    if (afIsEnabled(document.koushinimg)) {
        document.koushinimg.src="../images/koushin_on.gif";
    }
}
function koushinimg2()
{
    if (afIsEnabled(document.koushinimg)) {
        document.koushinimg.src="../images/koushin.gif";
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
function asDateSet()
{
	parent.fraMeisai.frmMeisai.selYear.value =parent.fraKensaku.frmSearch.kensakuYear[parent.fraKensaku.frmSearch.kensakuYear.selectedIndex].value
	parent.fraMeisai.frmMeisai.selMonth.value =parent.fraKensaku.frmSearch.kensakuMonth[parent.fraKensaku.frmSearch.kensakuMonth.selectedIndex].value
	parent.fraMeisai.frmMeisai.selDay.value =parent.fraKensaku.frmSearch.kensakuDay[parent.fraKensaku.frmSearch.kensakuDay.selectedIndex].value
}
function AskEnd()
{
	//プログラム終了確認
	<% csAskEnd "小口現金入金入力" %>
	return true;
}
function asOnClickKensaku()
{
    if (afIsEnabled(document.kensakuimg)) {
        if (parent.fraKensaku.afKensakuChk()) {
            kensakuimg.setAttribute("disabled", true);
            kensakuimg.src="../images/kensakukaishi_disable.gif";
            parent.fraKensaku.frmSearch.submit();
        }
    }
}
function asOnClickKoushin()
{
    if (afIsEnabled(document.koushinimg)) {
        if (parent.fraMeisai.afKoushinChk()) {
            koushinimg.setAttribute("disabled", true);
            koushinimg.src="../images/koushin_disable.gif";
            parent.fraMeisai.frmMeisai.submit();
        }
    }
}
-->
</script>
</head>
<body>
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<td height="20">
		</td>
		<tr>
			<!--検索ボタン-->
			<td NOWRAP>
				<a href="#" target="_self" onMouseOver="kensakuimg1()" onMouseOut="kensakuimg2()">
				<img SRC="../images/kensakukaishi.gif" name="kensakuimg" alt="検索"
				 onclick="asOnClickKensaku();" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
		<tr>
			<!--更新ボタン-->
			<td NOWRAP>
				<a href="#" target="_self" onMouseOver="koushinimg1()" onMouseOut="koushinimg2()">
				<img SRC="../images/koushin.gif" name="koushinimg" alt="更新"
				 onclick="asOnClickKoushin();" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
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
	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="menu" target="_parent">
	</form>
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<%=Application("Food_To_Portal")%>" method="POST" name="login" target="_parent" onsubmit="return false">
	</form>
	</table>
</body>
</html>
