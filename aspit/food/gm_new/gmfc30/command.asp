<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド画面を表示
'*  備考        :
'*  更新履歴    : 2005/09/05 Rev5.9.8 版数を001とする  by 安倍
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'*              : Rev 22.1.7 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 横尾
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}

//コマンドボタン動作処理
function imgKensaku1(){
	if (afIsEnabled(document.imgKensaku)) {
		document.imgKensaku.src="../images/kensakukaishi_on.gif";
	}
}
function imgKensaku2(){
	if (afIsEnabled(document.imgKensaku)) {
		document.imgKensaku.src="../images/kensakukaishi.gif";
	}
}
function imgMenu1(){
	document.imgMenu.src="../images/menu_on.gif";
}
function imgMenu2(){
	document.imgMenu.src="../images/menu.gif";
}
function imgTop1(){
	document.imgTop.src="../images/top_on.gif";
}
function imgTop2(){
	document.imgTop.src="../images/top.gif";
}

function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "勤怠入力制御マスタ" %>
	return true;
}


function afFrmInfo()
{
    if (afIsEnabled(document.imgKensaku)) {
        imgKensaku.setAttribute("disabled", true);
        imgKensaku.src="../images/kensakukaishi_disable.gif";
        parent.fraKensaku.document.frmKensaku.submit();	
        parent.fraKensaku.document.frmNull.submit();
    }
    else{
        imgKensaku.removeAttribute("disabled");
        imgKensaku.src="../images/kensakukaishi.gif";
    }
}


//-->
</script>
</head>


<body>
	<table height="100%" width="100%">
	<tr>
		<td valign="middle" ALIGN="center">
		<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
		<!--検索ボタン(使用可)-->
		<tr><td align="center" NOWRAP>
			<a href="command.asp#" target="_self" onMouseOver="imgKensaku1()" onMouseOut="imgKensaku2()">
			<img SRC="../../gm/images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="afFrmInfo();" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		<!--ﾒﾆｭｰに戻るボタン(使用可)-->
		<tr><td align="center" NOWRAP>
			<a href="command.asp#" target="_self" onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
			<img SRC="../../gm/images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
		<tr><td align="center" NOWRAP>
			<a href="command.asp#" target="_self" onMouseOver="imgTop1()" onMouseOut="imgTop2()">
			<img SRC="../../gm/images/top.gif" name="imgTop" alt="topに戻る" onclick="if(afAskEnd()){frmTop.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		</table>
	
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent"></form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false"></form>

	</td></tr></table>	

</body>
</html>

