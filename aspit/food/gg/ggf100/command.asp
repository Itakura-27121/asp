<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　　: command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/02/15 Ver 001 版数を001とする  by 田代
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
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">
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
function afKoushinimg1()
{
document.imgKoushin.src="../images/koushin_on.gif";
}
function afKoushinimg2()
{
document.imgKoushin.src="../images/koushin.gif";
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
function imgtojiru1()
{
document.imgtojiru.src="../images/tojiru_on.gif";
}
function imgtojiru2()
{
document.imgtojiru.src="../images/tojiru.gif";
}

function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "出庫入力" %>
	return true;
}

//ウィンドウを閉じる
function asWindowClose()
{
    top.window.close();
}

//-->
</script>
</head>
<% 
	call csGetCookie	'クッキー取得関数の呼び出し
%>

<body>
	<table align="center" border="0" cellspacing="0" cellpadding="0" width="100%" height="100%">
	<tr><td nowrap>
	<!--コマンドボタン-->
		<table  align="center" border="0" cellspacing="0" cellpadding="0" width="100%">
			<tr>
				<!--検索ボタン(使用可)-->
				<td nowrap align="center">
				<a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
				<img src="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" onclick="parent.fraList.afSearch();" border="0" width="90px" height="18px"></td></a></tr>
			<tr>
<% if Request("hidCommandPhase") <> "1" then %>			
				<!--更新ボタン(使用不可)-->
				<td nowrap align="center">
				<img src="../images/koushin_disable.gif" name="imgKoushin" alt="更新不可" WIDTH="90" HEIGHT="18"></td></tr>
<% else %>
				<!--更新ボタン(使用可)-->
				<td nowrap align="center">
				<a href="#" target="_self" onMouseOver="afKoushinimg1()" onMouseOut="afKoushinimg2()">
				<img src="../images/koushin.gif" name="imgKoushin" alt="更新" onclick="parent.fraMeisai.afUpdate();" border="0" width="90px" height="18px"></td></a></tr>
<% end if %>					
<%	if Request("hidProcID") <> "" then%>	
			<tr>
				<!--閉じるボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="command_input.asp#" target="_self" onMouseOver="imgtojiru1();" onMouseOut="imgtojiru2()">
					<img SRC="../images/tojiru.gif" name="imgtojiru" alt="前画面へ戻る"
						onclick="asWindowClose();"
						border="0" WIDTH="90" HEIGHT="18"></a></td>
			</tr>
<%	else%>
			<tr>
			    <!--ﾒﾆｭｰに戻るボタン(使用可)-->
				<td nowrap align="center">
				<a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
				<img src="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る"  
					onclick="if(afAskEnd()){frmMenu.submit();}" border="0" width="90px" height="18px"></td></a></tr>
			<tr>
			    <!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
				<td nowrap align="center">
				<a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
				<img src="../images/top.gif" name="imgTop" alt="topに戻る"  
					onclick="if(afAskEnd()){frmLogin.submit();}" border="0" width="90px" height="18px"></td></a></tr>
<%	end if%>
		</table>
	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<% = Session("WK_ComType") %>" method="POST" name="frmMenu" target="_parent">
	    <input type="hidden" name="hidCommandPhase" value="<%=Request("hidCommandPhase")%>">
	</form>
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<% = Application("Food_To_Portal") %>" method="POST" name="frmLogin" target="_parent" onsubmit="return false"></form>
	</td></tr></table>
</body>
</html>