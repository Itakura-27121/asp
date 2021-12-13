<%@ Language=VBScript %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンドフレームを表示
'*  備考        : FCザー機能
'*  更新履歴    : 2010/04/22 Rev 10.4.22 新規作成 by tamura
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************
%>

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% =  GE_STYLESHEET %>">
<SCRIPT Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
	history.forward();

//ボタンが有効か否かの判定
function afIsEnabled(obj) {
    return obj.hasAttribute ? (obj.hasAttribute("disabled") == false) : (obj.disabled == false);
}

//コマンドボタン動作処理
function afKensakuimg1()
{
	if (afIsEnabled(document.imgKensaku)) {
		document.imgKensaku.src="../images/preview_on.gif";
	}
}
function afKensakuimg2()
{
	if (afIsEnabled(document.imgKensaku)) {
		document.imgKensaku.src="../images/preview.gif";
	}
}
function afMenuimg1()
{
    document.imgMenu.src="../images/menu_on.gif";
}
function afMenuimg2()
{
    document.imgMenu.src="../images/menu.gif";
}
function afTopimg1()
{
    document.imgTop.src="../images/top_on.gif";
}
function afTopimg2()
{
    document.imgTop.src="../images/top.gif";
}

function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "シフト予定実績表" %>
	return true;
}
function afChk()
{

return true;
}
function afPreview()
{
	if (parent.list == undefined) {return}
	
	// 入力チェック
	if (parent.list.asCheckInput() == false) {
		return;
	}
	
	// サブウィンドウを閉じる
	parent.list.asWindowChk();
	
	// 2重クリック防止
	document.imgKensaku.setAttribute("disabled", true);
	document.imgKensaku.src="../images/preview_disable.gif";

	parent.list.afSearch()
}
-->
</SCRIPT>
</HEAD>

<%
	call csGetCookie
	call csSetCookie
%>
<BODY>

<TABLE align="center" border="0" cellspacing="0" cellpadding="0" width="100%" height="100%">
<TR>
	<TD nowrap>
		<!--コマンドボタン-->
		<TABLE align="center" width="100%" border="0" cellspacing="0" cellpadding="0">
			<!--検索ボタン(使用可)-->
			<TR>
				<TD nowrap align="center">
					<A href="command.asp#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
					<IMG src="../images/preview.gif" name="imgKensaku" alt="プレビュー" onclick="afPreview();" border="0" width="90" height="18"></A></TD>
			</TR>
			<!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<TR>
				<TD nowrap align="center">
					<A href="command.asp#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
					<IMG src="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" width="90" height="18"></A></TD>
			</TR>
			<!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
			<TR>
				<TD nowrap align="center">
					<A href="command.asp#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
					<IMG src="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(afAskEnd()){frmLogin.submit();}" border="0" width="90" height="18"></A></TD>
			</TR>
		</TABLE>
	</TD>
</TR>
</TABLE>

<!--ﾒﾆｭｰ画面に戻る-->
<FORM action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
</FORM>
<!--ﾛｸﾞｲﾝID入力画面に戻る-->
<FORM action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
</FORM>

</BODY>
</HTML>
