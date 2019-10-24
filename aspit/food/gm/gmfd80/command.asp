<%@ Language=VBScript %><% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名	: command.asp
'*  版数			: 001
'*  機能概要		: コマンドフレームを表示
'*  備考			:
'*  更新履歴		: 2006/08/24 Rev6.8.29 新規作成 by 安倍
'************************************************************************
%>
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
function imgKakutei1()
{
document.imgUpLoad.src="../images/kakutei_on.gif";
}
function imgKakutei2()
{
document.imgUpLoad.src="../images/kakutei.gif";
}
function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "メニューアップロード" %>
	return true;
}
function afChkAll() {
	var idx;
	var selLength;

	selLength = parent.fraSerch.document.frmUpLoad.selGyotai.options.length;
	selLength = eval(selLength);

	for(idx = 0 ; idx < selLength ; idx++) {
		if(parent.fraSerch.document.frmUpLoad.selGyotai[idx].selected == true) {
			// 1項目でも選ばれていれば処理終了
			return true;
		}
	}

	// 全項目選択されていない状態で確定が押されているので全項目を選択状態に変更
	for(idx = 0 ; idx < selLength ; idx++) {
		parent.fraSerch.document.frmUpLoad.selGyotai[idx].selected = true;
	}

	return true;
}
//-->
</script>
</head>

<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr><td align="center" valign="center">
		<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
			<!--確定 -->
			<tr><td align="center" NOWRAP>
				<a href="#" target="_self" onMouseOver="imgKakutei1()" onMouseOut="imgKakutei2()">
				<img SRC="../images/kakutei.gif" name="imgUpLoad" alt="ｱｯﾌﾟﾛｰﾄﾞ" onclick="afChkAll();parent.fraSerch.frmUpLoad.submit();" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
			<!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<tr><td align="center" NOWRAP>
				<a href="#" target="_self" onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
				<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
			<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
			<tr><td align="center" NOWRAP>
				<a href="#" target="_self" onMouseOver="imgTop1()" onMouseOut="imgTop2()">
				<img SRC="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(afAskEnd()){frmTop.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		</table>
	</td></tr>
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent"></form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false"></form>	
 	</table>

</body>
</html>
