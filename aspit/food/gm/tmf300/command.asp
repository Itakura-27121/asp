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
'*  更新履歴    : 2001/01/10 Ver 001 版数を001とする  by 山村
'*              : 2001/02/27 Ver 002 明細表示・複写登録を削除 by 山村
'*              : 2011/08/23 Rev 11.8.23 新売上管理対応  by 橋本
'*              : Rev 22.1.18  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るﾎﾞﾀﾝの無効化
history.forward(); 

//コマンドボタン動作処理
function kensakuimg1()
{
document.kensakuimg.src="../images/kensaku_on.gif";
}
function kensakuimg2()
{
document.kensakuimg.src="../images/kensaku.gif";
}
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
function TenpoSetteiimg1()
{
document.TenpoSetteiimg.src="images/tenposettei_on.gif";
}
function TenpoSetteiimg2()
{
document.TenpoSetteiimg.src="images/tenposettei.gif";
}
function askEnd()
{
	//プログラム終了確認
	<% csAskEnd "メニューマスタ" %>
	return true;
}
function asTenpoMenu()
{
	parent.fraTitle.asCloseSubwin();
	parent.fraTitle.asOpenWin(parent.fraMeisai.frmKakunin.selGyotaiCd.value,parent.fraMeisai.frmKakunin.txtMenuCd.value);
}
//-->
</script>
</head>

<body>
	<TABLE HEIGHT=100% WIDTH=100%>
	<TR><TD style="vertical-align: top;">
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr>
		<!--新規登録ボタン(使用可)-->
		<td NOWRAP>
			<a href="#" target="_self" onMouseOver="shinkiimg1()" onMouseOut="shinkiimg2()">
			<img SRC="../images/touroku.gif" name="shinkiimg" alt="新規登録" onclick="frmShinki.submit();" border="0" WIDTH="90" HEIGHT="18"></a></td>
		<!--検索画面ボタン(使用可)-->
		<td NOWRAP>
			<a href="#" target="_self" onMouseOver="kensakuimg1()" onMouseOut="kensakuimg2()">
			<img SRC="../images/kensaku.gif" name="kensakuimg" alt="再検索" onclick="frmKensaku.submit();" border="0" WIDTH="90" HEIGHT="18"></a></td>
	</tr>
<% if cint(Request("hidCommandPhase"))=1 then	%>
	<!--<tr>
		店舗ﾒﾆｭｰ設定ボタン(使用可)
		<td NOWRAP>
			<a href="#" target="_self" onMouseOver="TenpoSetteiimg1()" onMouseOut="TenpoSetteiimg2()">
			<img SRC="images/tenposettei.gif" name="TenpoSetteiimg" alt="店舗ﾒﾆｭｰ設定" 
			 onclick="asTenpoMenu();" border="0" WIDTH="90" HEIGHT="18"></a></td>
		<td NOWRAP></td>
	</tr>-->
<% else %>
	<!--<tr>
		店舗ﾒﾆｭｰ設定ボタン(使用不可)
		<td NOWRAP>
			<img SRC="images/tenposettei_disable.gif" name="TenpoSetteiimg" alt="店舗ﾒﾆｭｰ設定" border="0" WIDTH="90" HEIGHT="18"></td>
		<td NOWRAP></td>
	</tr>-->
<% end if %>

	<% If CStr(Session("ComType"))=CStr(CON_ASPIT) Then %>
	<tr>
		<!--ﾒﾆｭｰに戻るボタン(使用可)-->
		<td NOWRAP>
			<a href="#" target="_self" onMouseOver="menuimg1()" onMouseOut="menuimg2()">
			<img SRC="../images/menu.gif" name="menuimg" alt="ﾒﾆｭｰに戻る" onclick="if(askEnd()){frmMunu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
		<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
		<td NOWRAP>
			<a href="#" target="_self" onMouseOver="topimg1()" onMouseOut="topimg2()">
			<img SRC="../images/top.gif" name="topimg" alt="topに戻る" onclick="if(askEnd()){frmLogin.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
	</tr>
	<% End If %>

		<!--新規登録-->
		<form action="meisai.asp" method="POST" name="frmShinki" target="fraMeisai" onsubmit="return false">
			<input type="hidden" name="hidPhase" value="2">
		</form>
		<!--検索画面に戻る-->
		<form action="list.asp" method="POST" name="frmKensaku" target="fraList" onsubmit="return false">
			<input type="hidden" name="selHyoujiKensuList" value="<%=Request("selHyoujiKensuList")%>">
		</form>
	<% If CStr(Session("ComType"))=CStr(CON_ASPIT) Then %>
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMunu" target="_parent" onsubmit="return false"></form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false"></form>
	<% End If %>
	</table>
	</TD></TR>
	</TABLE>
</body>
</html>

