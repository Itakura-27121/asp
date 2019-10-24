<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/01/23 Ver 001 版数を001とする  by 高松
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
</head>

<script Language="JavaScript">
<!--

//コマンドボタン動作処理

//確定
function afKakuteiimg1()
{
document.imgKakutei.src="../images/Kakutei_on.gif";
}
function afKakuteiimg2()
{
document.imgKakutei.src="../images/Kakutei.gif";
}

//メニューへ戻る
function afMenuimg1()
{
document.imgMenu.src="../images/menu_on.gif";
}
function afMenuimg2()
{
document.imgMenu.src="../images/menu.gif";
}

//トップに戻る
function afTopimg1()
{
document.imgTop.src="../images/top_on.gif";
}
function afTopimg2()
{
document.imgTop.src="../images/top.gif";
}

//プログラム終了確認
function askEnd()
{
	<% csAskEnd "本部振替未確定一覧" %>
	return true;
}
-->
</script>
<body>
	<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 height=80px>
		<TR><TD NOWRAP>
		<!--コマンドボタン-->
		<table  width="110px" BORDER="0" CELLSPACING="0" CELLPADDING="0">
			<tr>
			<%if Request("hidKakuteiPhase") <> "1" then%>
				<!--確定ボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="#" target="_self"
													  onMouseOver="afKakuteiimg1()" 
													  onMouseOut="afKakuteiimg2()">
				<img SRC="../images/Kakutei.gif" name="imgKakutei" alt="確定"
													   onclick="parent.fraMeisai.afSetKakutei();
																if(parent.fraMeisai.afChkKakutei()){
																	parent.fraMeisai.document.frmMeisai.hidPhase.value=2;
																	parent.fraMeisai.document.frmMeisai.submit();
																}" 
													   border="0" WIDTH="90" HEIGHT="18"></td></a>
			<%else%>
				<!--確定ボタン(使用不可)-->
				<td NOWRAP ALIGN="center">
				<img src="../images/Kakutei_disable.gif" name="imgKakutei" alt="確定不可" border="0" width="90" height="18"></td>
			<%end if%>
			</tr>
			<tr>
			    <!--ﾒﾆｭｰに戻るボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
				<img SRC="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る"  
				onclick="if(askEnd()){JavaScript:parent.fraMeisai.asWindowChk();frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
			</tr>
			<tr>
			    <!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
				<img SRC="../images/top.gif" name="imgTop" alt="topに戻る"  
				onclick="if(askEnd()){JavaScript:parent.fraMeisai.asWindowChk();frmLogin.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
			</tr>
		</table>
		</TD></TR>
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
		</form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
		</form>
	</TABLE>

</body>
</html>

