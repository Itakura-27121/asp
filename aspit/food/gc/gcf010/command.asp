<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/10/05 Ver 001 版数を001とする  by 大谷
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
<link rel="StyleSheet" type="text/css" href="<% = GC_STYLESHEET %>">
<script language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//検索ボタン押下時データ処理
function afKensaku_Chk()
{

	//選択年月日妥当性チェック（システム日付以降はエラー）
	<% csChkDate "parent.fraList.frmKensaku.Taisho_Year", "parent.fraList.frmKensaku.Taisho_Month", "parent.fraList.frmKensaku.Taisho_Day" %>

	if (parent.fraList.frmKensaku.Taisho_Year.value + '/' + 
		parent.fraList.frmKensaku.Taisho_Month.value + '/' + 
		parent.fraList.frmKensaku.Taisho_Day.value > parent.fraList.frmKensaku.hidSysDate.value) {
		alert("今日の日付以降は入力できません");
		return false;
	}	


	if (csFuncToHankaku(parent.fraList.frmKensaku.txtDenpyoNo)==false){return false;}
	if (csFuncIsCode(parent.fraList.frmKensaku.txtDenpyoNo,0)==false){return false;}


	parent.fraList.frmKensaku.action="meisai.asp";
	parent.fraList.frmKensaku.target="fraMeisai";
	parent.fraList.frmKensaku.submit();
	
	parent.fraList.frmKensaku.action="update.asp";
	parent.fraList.frmKensaku.target="fraUpdate";
	parent.fraList.frmKensaku.submit();
}
		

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

function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "売掛入力" %>
	return true;
}

<% call csFuncToHankaku %>
<% call csFuncIsCode %>

//-->
</script>
</head>

<body>
	<table align="center" border="0" cellspacing="0" cellpadding="0" width="100%" height="100%">
	<tr><td nowrap>
	<!--コマンドボタン-->
		<table  align="center" border="0" cellspacing="0" cellpadding="0" width="100%">
			<tr>
				<!--検索ボタン-->
				<td nowrap align="center">
					<a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
					<img src="../images/kensakukaishi.gif" name="imgKensaku" alt="検索" 
						onclick="afKensaku_Chk();" border="0" width="90px" height="18px"></td></a>
			</tr>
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
		</table>
	</td></tr></table>
	<!--ﾒﾆｭｰ画面に戻る-->
	<form action="../../menu/default.asp?hidMenuType=<% = Session("WK_ComType") %>" method="POST" name="frmMenu" target="_parent"></form>
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<% = Application("Food_To_Portal") %>" method="POST" name="frmLogin" target="_parent" onsubmit="return false"></form>

</body>
</html>