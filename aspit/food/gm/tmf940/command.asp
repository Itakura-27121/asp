<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/08/09 Ver 001 版数を001とする  by 柴田
'*  更新履歴	　: 2011/08/23 Rev 11.8.23 新売上管理対応  by 橋本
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
function mfukusya1()
{
document.mfukusyaimg.src="../images/menufukusya_on.gif";
}
function mfukusya2()
{
document.mfukusyaimg.src="../images/menufukusya.gif";
}

function askEnd()
{
	//プログラム終了確認
	<% csAskEnd "店舗メニューグループ予約マスタメンテ" %>
	return true;
}
-->
</script>
</head>
<%
	
	'変数宣言
	Dim aglngKigyoCd    '企業CD
	Dim aglngTenpoCd	'店舗CD
	Dim agstrTenpoKbn	'店舗区分
	
	aglngKigyoCd = Session("wk_ComCD")
    aglngTenpoCd = Session("wk_BrcCD")

     '店舗区分の取得
	Call cfConnectDatabase
    xStr="select 店舗区分 from M_店舗 where 企業CD= "& aglngKigyoCd &" and 店舗CD= "& aglngTenpoCd
    objRS.Open xStr,objConn
    agstrTenpoKbn=objRS("店舗区分")
       
%>

<body>
  <table BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%" height="100%">
   <tr align="center">
    <td align ="center">
	<table  BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr>
		<!--新規登録ボタン(使用可)-->
		<td NOWRAP>
			<a href="#" target="_self" onMouseOver="shinkiimg1()" onMouseOut="shinkiimg2()">
			<img SRC="../images/touroku.gif" name="shinkiimg" alt="新規登録" onclick="frmShinki.submit();" border="0" WIDTH="90" HEIGHT="18"></td></a>
		<!--検索画面ボタン(使用可)-->
		<td NOWRAP>
			<a href="#" target="_self" onMouseOver="kensakuimg1()" onMouseOut="kensakuimg2()">
			<img SRC="../images/kensaku.gif" name="kensakuimg" alt="再検索" onclick="frmKensaku.submit();" border="0" WIDTH="90" HEIGHT="18"></td></a>
	</tr>
	<% if (agstrTenpoKbn = "1") then %>
	<tr>
	    <!--メニュー情報複写-->
	    <td nowrap>
	        <a href="#" target="_self" onMouseOver="mfukusya1()" onMouseOut="mfukusya2()">
	        <img SRC="../images/menufukusya.gif" name="mfukusyaimg" alt="メニュー情報複写" onclick="JavaScript:parent.fraTitle.asOpenMenuCopySubWin(<% = Session("wk_ComCd") %>);" border="0" WIDTH="90" HEIGHT="18"></td></a>
	</tr>
	<% end if %>

	<% If CStr(Session("ComType"))=CStr(CON_ASPIT) Then %>
	<tr>
		<!--ﾒﾆｭｰに戻るボタン(使用可)-->
		<td NOWRAP>
			<a href="#" target="_self" onMouseOver="menuimg1()" onMouseOut="menuimg2()">
			<img SRC="../images/menu.gif" name="menuimg" alt="ﾒﾆｭｰに戻る" onclick="if(askEnd()){JavaScript:parent.fraTitle.asMenuCopyWindowChk();frmMunu.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
		<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
		<td NOWRAP>
			<a href="#" target="_self" onMouseOver="topimg1()" onMouseOut="topimg2()">
			<img SRC="../images/top.gif" name="topimg" alt="topに戻る" onclick="if(askEnd()){JavaScript:parent.fraTitle.asMenuCopyWindowChk();frmLogin.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
	</tr>
	<% End If %>

	</table>
  </td></tr></table>
		<!--新規登録-->
		<form action="meisai.asp" method="POST" name="frmShinki" target="fraMeisai" onsubmit="return false">
			<input type="hidden" name="hidPhase" value="2">
			<input type="hidden" name="hidTenpoKbn" value="<%=agstrTenpoKbn%>">
		</form>
		<!--検索画面-->
		<form action="list.asp" method="POST" name="frmKensaku" target="fraList" onsubmit="return false">
			<input type="hidden" name="selHyoujiKensuList" value="<%=Request("selHyoujiKensuList")%>">
			<input type="hidden" name="hidTenpoKbn" value="<%=agstrTenpoKbn%>">
		</form>
	<% If CStr(Session("ComType"))=CStr(CON_ASPIT) Then %>
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMunu" target="_parent" onsubmit="return false"></form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false"></form>
	<% End If %>
	
</body>
</html>

