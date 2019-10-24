<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2009/05/20 Ver 9.5.20 新規作成 by 鈴木
'************************************************************************
%>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">

<SCRIPT Language="JavaScript">
<!--

//コマンドボタン動作処理
function imgKensaku1()
{
	if (document.imgKensaku.disabled == false) {
		document.imgKensaku.src="../images/kensakukaishi_on.gif";
	}
}
function imgKensaku2()
{
	if (document.imgKensaku.disabled == false) {
		document.imgKensaku.src="../images/kensakukaishi.gif";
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
function csAskEnd()
{
	<% csAskEnd "店舗別食材取扱終了設定" %>
	return true;
}
//検索ボタンのEnabled設定
function asSetBtnEnabled(vFlg)
{
	if (vFlg == true) {
		document.imgKensaku.disabled=false;
		document.imgKensaku.src="../images/kensakukaishi.gif";
	} else {
		document.imgKensaku.disabled=true;
		document.imgKensaku.src="../images/kensakukaishi_disable.gif";
	}
}
history.forward();	//ブラウザの戻るボタンを無効化
-->
</SCRIPT>

</HEAD>

<BODY>
<TABLE height="100%" width="100%">
<TR>
	<TD valign="middle" align="center">
		<TABLE align="center" border="0" cellspacing="0" cellpadding="0">
		<TR>
			<!--検索ボタン(使用可)-->
			<TD nowrap>
				<A href="#" target="_self" onMouseOver="imgKensaku1()" onMouseOut="imgKensaku2()">
					<IMG src="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="parent.fraKensaku.afFormSubmit();" border="0" width="90" height="18"></A></TD>
		</TR>
		<TR>
			<!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<TD nowrap>
				<A href="#" target="_self" onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
					<IMG SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(csAskEnd()){frmMenu.submit();}" border="0" width="90" height="18"></A></TD>
		</TR>
		<TR>
			<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
			<TD nowrap>
				<A href="#" target="_self" onMouseOver="imgTop1()" onMouseOut="imgTop2()">
					<IMG src="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(csAskEnd()){frmTop.submit();}" border="0" width="90" height="18"></A></TD>
		</TR>
		</TABLE>
	</TD>
</TR>
</TABLE>

<!--ﾒﾆｭｰ画面に戻る-->
<FORM action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
</FORM>
<!--ﾛｸﾞｲﾝID入力画面に戻る-->
<FORM action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false">
</FORM>

</BODY>
</HTML>
