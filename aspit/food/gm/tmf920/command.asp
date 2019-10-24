<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/07/31 Ver 001 版数を001とする  by 柴田
'*  　　　　　　　: 2011/08/23 Rev 11.8.23 新売上管理対応  by 橋本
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
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
<script language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();
		

//コマンドボタン動作処理
function afKensakuimg1()
{
document.imgKensaku.src="../images/kensakukaishi_on.gif";
}
function afKensakuimg2()
{
document.imgKensaku.src="../images/kensakukaishi.gif";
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
function afKoushinimg1()
{
document.imgKoushin.src="../images/koushin_on.gif";
}
function afKoushinimg2()
{
document.imgKoushin.src="../images/koushin.gif";
}

function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "メニュー予約日マスタ" %>
	return true;
}

function afKensaku()
{
parent.fraList.frmKakunin.action = "meisai.asp";
parent.fraList.frmKakunin.target = "fraMeisai";
parent.fraList.frmKakunin.submit();
}

function afKoushin()
{
parent.fraMeisai.frmchange.action = "meisai.asp";
parent.fraMeisai.frmchange.target = "fraMeisai";
if(parent.fraMeisai.afKoushinChkHandan()){
parent.fraMeisai.frmchange.submit();
}
}
//-->
</script>
</head>

<% 

 Call asMain

Sub asMain()

 '変数の宣言
 dim aglngKigyoCd       '企業CD
 dim aglngTenpoCd       '店舗CD
 dim agstrTenpoKbn      '店舗区分

    aglngKigyoCd = Session("wk_ComCD")
    aglngTenpoCd = Session("wk_BrcCD")


     '店舗区分の取得
	Call cfConnectDatabase
    xStr="select 店舗区分 from M_店舗 where 企業CD= "& aglngKigyoCd &" and 店舗CD= "& aglngTenpoCd
    objRS.Open xStr,objConn
    agstrTenpoKbn=objRS("店舗区分")
    
%>

<body>
	<table align="center" border="0" cellspacing="0" cellpadding="0" width="100%" height="100%">
	<tr><td nowrap>
	<!--コマンドボタン-->
		<table  align="center" border="0" cellspacing="0" cellpadding="0" width="100%">
		  <% if (agstrTenpoKbn = "1") then %>
			<tr>
				<!--検索ボタン-->
				<td nowrap align="center">
				   <a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
				   <img src="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" 
						onclick="afKensaku();frmfuka.submit();" border="0" width="90px" height="18px"></td></a>
			</tr>
		  <% end if %>
	      <% if  request("hidCommandPhase")="0" then%>
		   <!--更新ボタン(使用不可)-->
		    <tr>
		        <td align="center" NOWRAP>
			    <img SRC="../images/koushin_disable.gif" name="imgKoushin" alt="更新不可" border="0" WIDTH="90" HEIGHT="18"></td></tr>
          <% else %>
			<tr>
			    <!--更新ボタン使用可-->
			    <td nowrap align="center">
			       <a href="#" target="_self" onMouseOver="afKoushinimg1()" onMouseOut="afKoushinimg2()">
			       <img src="../images/koushin.gif" name="imgKoushin" alt="更新"
			            onclick="afKoushin();" border="0" width="90px" height="18px"></a></td>
			</tr>
		 <% end if %>

		<% If CStr(Session("ComType"))=CStr(CON_ASPIT) Then %>
			<tr>
			    <!--ﾒﾆｭｰに戻るボタン-->
				<td nowrap align="center">
				   <a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
				   <img src="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る"  
					    onclick="if(afAskEnd()){frmMenu.submit();}" border="0" width="90px" height="18px"></td></a>
			</tr>
			<tr>
			    <!--ﾛｸﾞｲﾝ画面に戻るボタン-->
				<td nowrap align="center">
				   <a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
				   <img src="../images/top.gif" name="imgTop" alt="topに戻る"  
					    onclick="if(afAskEnd()){frmLogin.submit();}" border="0" width="90px" height="18px"></td></a>
			</tr>
		<% End If %>

		</table>
	</td></tr></table>
	<!--更新ボタン使用可にする-->
	<form action="command.asp" name="frmfuka" target="fraCommand" method="POST"></form>
	<% If CStr(Session("ComType"))=CStr(CON_ASPIT) Then %>
	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<% = Session("WK_ComType") %>" method="POST" name="frmMenu" target="_parent"></form>
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<% = Application("Food_To_Portal") %>" method="POST" name="frmLogin" target="_parent" onsubmit="return false"></form>
	<% End If %>
</body>
</html>

<% end sub %>