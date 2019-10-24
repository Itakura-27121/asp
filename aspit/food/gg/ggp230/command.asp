<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/02/19 Ver 001 版数を001とする  by にしむら
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
	dim aglngKigyoCd	'引継企業CD
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = BUYING_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//コマンドボタン動作処理
function afExecimg1()
{
document.imgExec.src="../images/jikko_on.gif";
}
function afExecimg2()
{
document.imgExec.src="../images/jikko.gif";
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
function askEnd()
{
	//プログラム終了確認
	<% csAskEnd "在庫締" %>
	return true;
}
//データ在庫締開始ﾒｯｾｰｼﾞ・VBに渡す値の準備
function OkKaishi()
{
	<%if Request("hidShimeYM") <> empty then%> 
	if (confirm(<%=Year(Request("hidShimeYM") & "/01")%> + "年" + <%=Month(Request("hidShimeYM") & "/01")%> + "月度の在庫締を行いますか？")==true){
		parent.fraCommand.document.frmSend.submit();}
	<%end if %>
}
//-->
</script>

</head>

<%
	aglngKigyoCd = Session("wk_ComCD")				'引継企業CD
	
	select case Request("hidCommandPhase")
	'下画面結果表示後	・在庫締処理実行中・締処理不可	
	Case "1","2","3"
%>
		<body>
		<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 height="100%">
		<TR><TD NOWRAP>
		<!--コマンドボタン-->
		<table  width="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
			<tr>
				<!--実行ボタン(使用不可)-->
				<td NOWRAP ALIGN="center">
				<img SRC="../images/jikko_disable.gif" name="imgExec" alt="実行不可" border="0" WIDTH="90" HEIGHT="18" disabled></td></a>
			</tr>
			<tr>
			    <!--ﾒﾆｭｰに戻るボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
				<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る"  
				onclick="if(askEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
			</tr>
			<tr>
			    <!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
				<img SRC="../images/top.gif" name="imgTop" alt="topに戻る"  
				onclick="if(askEnd()){frmLogin.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
			</tr>
		</table>
		</TD></TR>
<%
	'初期表示
	Case else
%>		<body>
		<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 height="100%">
		<TR><TD NOWRAP>
		<!--コマンドボタン-->
		<table  width="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
			<tr>
				<!--実行ボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afExecimg1()" onMouseOut="afExecimg2()">
				<img SRC="../images/jikko.gif" name="imgExec" alt="実行" onclick="OkKaishi();" border="0" WIDTH="90" HEIGHT="18"></td></a>
			</tr>
			<tr>
			    <!--ﾒﾆｭｰに戻るボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
				<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る"  
				onclick="if(askEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
			</tr>
			<tr>
			    <!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
				<img SRC="../images/top.gif" name="imgTop" alt="topに戻る"  
				onclick="if(askEnd()){frmLogin.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
			</tr>
		</table>
		</TD></TR>
<%
	end select
%>
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
		</form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
		</form>
		<!--在庫締処理実行Exe起動-->
		<form action="meisai.asp" method="POST" name="frmSend" target="fraMeisai">
			<input type="hidden" name="hidCommandPhase" value = "EXECUTE">
			<input type="hidden" name="hidShimeYM" value="<%=Request("hidShimeYM")%>">
			<input type="hidden" name="hidShimeDD" value="<%=Request("hidShimeDD")%>">
			<input type="hidden" name="hidGetudoFlg" value="<%=Request("hidGetudoFlg")%>">
		</form>
	</TABLE>
</body>
</html>
