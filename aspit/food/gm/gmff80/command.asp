<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2009/02/12 Ver 001 版数を001とする  by Suzuki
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

//新規登録時、list.aspから選択営業所CDを取得する
function getEigyouCd()
{
	//営業所選択セレクトボックス
	var objSel = parent.fraList.frmSearch.selBusyoList;
	frmShinki.hidEigyouCd.value = objSel.options[objSel.selectedIndex].value;
}

//コマンドボタン動作処理
function shinkiimg1()
{
document.shinkiimg.src="../images/touroku_on.gif";
}
function shinkiimg2()
{
document.shinkiimg.src="../images/touroku.gif";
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
	<% csAskEnd "配送ルートマスタ" %>
	return true;
}
-->
</SCRIPT>
</HEAD>
<BODY>
	<TABLE ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<TR>
			<!--新規登録ボタン(使用可)-->
			<TD NOWRAP><A href="#" target="_self" onMouseOver="shinkiimg1()" onMouseOut="shinkiimg2()">
			<IMG SRC="../images/touroku.gif" name="shinkiimg" alt="新規登録" onclick="getEigyouCd(); frmShinki.submit();" border="0" WIDTH="90" HEIGHT="18"></TD></A>
		</TR>
		<TR>
			<!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<TD NOWRAP><A href="#" target="_self" onMouseOver="menuimg1()" onMouseOut="menuimg2()">
			<IMG SRC="../images/menu.gif" name="menuimg" alt="ﾒﾆｭｰに戻る" onclick="if(AskEnd()){menu.submit();}" border="0" WIDTH="90" HEIGHT="18"></TD></A>
		</TR>
		<TR>
			<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
			<TD NOWRAP><A href="#" target="_self" onMouseOver="topimg1()" onMouseOut="topimg2()">
			<IMG SRC="../images/top.gif" name="topimg" alt="topに戻る" onclick="if(AskEnd()){login.submit();}" border="0" WIDTH="90" HEIGHT="18"></TD></A>
		</TR>
	<!--新規登録-->
	<FORM action="meisai.asp" method="POST" name="frmShinki" target="fraMeisai">
		<INPUT type="hidden" name="hidEditaleRouteCd" value=true>
		<INPUT type="hidden" name="hidFirstDisplay" value=true>
		<INPUT type="hidden" name="hidSearchFlg" value=false>
		<INPUT type="hidden" name="hidPhase" value="1">
		<INPUT type="hidden" name="hidEigyouCd">
		<INPUT type="hidden" name="hidWkTime" value="<% = Request("hidWkTime") %>">
	</FORM>
	<!--ﾒﾆｭｰ画面に戻る-->
	<FORM action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="menu" target="_parent">
	</FORM>
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<FORM action="<%=Application("Food_To_Portal")%>" method="POST" name="login" target="_parent" onsubmit="return false">
	</FORM>
	</TABLE>
</BODY>
</HTML>
