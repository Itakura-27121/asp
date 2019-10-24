<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/03/02 Ver 001 版数を001とする  by 林田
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
function Kensakuimg1()
{
document.Kensakuimg.src="../images/kensaku_on.gif";
}
function Kensakuimg2()
{
document.Kensakuimg.src="../images/kensaku.gif";
}
function TikuSetteiimg1()
{
document.TikuSetteiimg.src="images/chikusettei_on.gif";
}
function TikuSetteiimg2()
{
document.TikuSetteiimg.src="images/chikusettei.gif";
}
function TenpoSetteiimg1()
{
document.TenpoSetteiimg.src="images/tenposettei_on.gif";
}
function TenpoSetteiimg2()
{
document.TenpoSetteiimg.src="images/tenposettei.gif";
}
function Menuimg1()
{
document.Menuimg.src="../images/menu_on.gif";
}
function Menuimg2()
{
document.Menuimg.src="../images/menu.gif";
}
function Topimg1()
{
document.Topimg.src="../images/top_on.gif";
}
function Topimg2()
{
document.Topimg.src="../images/top.gif";
}

function askEnd()
{
	//プログラム終了確認
	<% csAskEnd "企業食材マスタ" %>
	return true;
}
-->
</script>
</head>
<body>
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<tr>
			<!--再検索ボタン(使用可)-->
			<td NOWRAP align="center">
				<a href="#" target="_self" onMouseOver="Kensakuimg1();" onMouseOut="Kensakuimg2();">
				<img SRC="../images/Kensaku.gif" name="Kensakuimg" alt="再検索" 
					onclick="frmKensaku.submit();" border="0" WIDTH="90" HEIGHT="18">
				</a>
			</td>
		</tr>
<%
	if Request("hidCommandPhase")="1" then
%>
			<tr>
				<!--地区単価設定ボタン(使用可)-->
				<td NOWRAP>
					<a href="#" target="_self" onMouseOver="TikuSetteiimg1();" onMouseOut="TikuSetteiimg2();">
					<img SRC="images/chikusettei.gif" name="TikuSetteiimg" alt="地区単価設定" 
						onclick="parent.fraMeisai.asCloseSubwin();parent.fraMeisai.asOpenWin(1,<%=Request("hdnKigyoCD")%>,'<%=Request("hdnSyokuzaiCD")%>');" border="0" WIDTH="90" HEIGHT="18">
					</a>
				</td>
				<!--店舗単価設定ボタン(使用可)-->
				<td NOWRAP>
					<a href="#" target="_self" onMouseOver="TenpoSetteiimg1();" onMouseOut="TenpoSetteiimg2();">
					<img SRC="images/tenposettei.gif" name="TenpoSetteiimg" alt="店舗単価設定" 
						onclick="parent.fraMeisai.asCloseSubwin();parent.fraMeisai.asOpenWin(2,<%=Request("hdnKigyoCD")%>,'<%=Request("hdnSyokuzaiCD")%>');" border="0" WIDTH="90" HEIGHT="18">
					</a>
				</td>
			</tr>
<%
	else
%>
			<tr>
				<!--地区単価設定ボタン(使用不可)-->
				<td NOWRAP>
					<img SRC="images/chikusettei_disable.gif" name="TikuSetteiimg" alt="地区単価設定" 
						border="0" WIDTH="90" HEIGHT="18">
				</td>
				<!--店舗単価設定ボタン(使用可)-->
				<td NOWRAP>
					<img SRC="images/tenposettei_disable.gif" name="TenpoSetteiimg" alt="店舗単価設定" 
						border="0" WIDTH="90" HEIGHT="18">
				</td>
			</tr>
<%
	end if
%>
		<tr>
			<!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<td NOWRAP>
				<a href="#" target="_self" onMouseOver="Menuimg1()" onMouseOut="Menuimg2()">
				<img SRC="../images/menu.gif" name="Menuimg" alt="ﾒﾆｭｰに戻る" 
					onclick="if(askEnd()){frmMunu.submit();}" border="0" WIDTH="90" HEIGHT="18">
				</a>
			</td>
			<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
			<td NOWRAP>
				<a href="#" target="_self" onMouseOver="Topimg1()" onMouseOut="Topimg2()">
				<img SRC="../images/top.gif" name="Topimg" alt="topに戻る" 
					onclick="if(askEnd()){frmLogin.submit();}" border="0" WIDTH="90" HEIGHT="18">
				</a>
			</td>
		</tr>

			<!--検索画面に戻る-->
			<form action="list.asp" method="POST" name="frmKensaku" target="fraList" onsubmit="return false">
				<input type="hidden" name="selHyoujiList" value="<%=Request("selHyoujiList")%>">
			</form>
			<!--ﾒﾆｭｰ画面に戻る-->
			<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMunu" target="_parent" onsubmit="return false"></form>
			<!--ﾛｸﾞｲﾝID入力画面に戻る-->
			<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false"></form>
	</table>
</body>
</html>

