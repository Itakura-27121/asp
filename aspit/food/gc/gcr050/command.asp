<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名	: command.asp
'*  版数			: 001
'*  機能概要		: コマンドフレームを表示
'*  備考			:
'*  更新履歴　　	: 2001/11/02 Ver 001 版数を001とする  by 高松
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
<link rel="StyleSheet" type="text/css" href="<% = GC_StyleSheet %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
	history.forward();
	
//対象日チェック(検索ボタン押下時)
function afTaisyoChk()
{
	//対象日妥当チェック
	<% csChkDate "parent.fraList.document.frmSearch.Taisyo_Year", _
			     "parent.fraList.document.frmSearch.Taisyo_Month", _
			     "parent.fraList.document.frmSearch.Taisyo_Day" %>
			
	//検索画面の値を取得
	parent.fraCommand.document.frmMeisai.hidKigyoCd.value = parent.fraList.document.frmSearch.hidKigyoCd.value;
	parent.fraCommand.document.frmMeisai.hidTaisyoYear.value = parent.fraList.document.frmSearch.Taisyo_Year.value;
    parent.fraCommand.document.frmMeisai.hidTaisyoMonth.value = parent.fraList.document.frmSearch.Taisyo_Month.value;
    parent.fraCommand.document.frmMeisai.hidTaisyoDay.value = parent.fraList.document.frmSearch.Taisyo_Day.value;
	return true;
}
//コマンドボタン動作処理
function afKensakuimg1()
{
document.imgKensaku.src="../images/preview_on.gif";
}
function afKensakuimg2()
{
document.imgKensaku.src="../images/preview.gif";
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
	<% csAskEnd "売掛金残高一覧" %>
	return true;
}

function afPreview()
{
	if(afTaisyoChk()){
		frmMeisai.action='meisai.asp?hidPage='+ csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime');
		frmMeisai.submit();
	}
}
-->
</script>
<% 
	call csGetCookie	'クッキー取得関数の呼び出し
%>
</head>

<body>
	<table align="center" border="0" cellspacing="0" cellpadding="0" width="100%" height="100%">
	<tr><td nowrap>
	<!--コマンドボタン-->
	<table align="center" width="100%" border="0" cellspacing="0" cellpadding="0">
		<tr>
			<!--検索ボタン(使用可)-->
			<td nowrap align="center"><a href="command.asp#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
			<img src="../images/preview.gif" name="imgKensaku" alt="プレピュー" onclick="afPreview()" border="0" width="90" height="18"></td></a>
		</tr>
		<tr>
		    <!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<td nowrap align="center"><a href="command.asp#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
			<img src="../images/menu.gif" name="imgMenu" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" width="90" height="18"></td></a>
		</tr>
		<tr>
		    <!--ﾛｸﾞｲﾝ画面に戻るボタン(使用可)-->
			<td nowrap align="center"><a href="command.asp#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
			<img src="../images/top.gif" name="imgTop" alt="topに戻る" onclick="if(afAskEnd()){frmLogin.submit();}" border="0" width="90" height="18"></td></a>
		</tr>
	</table>
	</td></tr>


		<!--明細表示-->
		<form action="" method="POST" name="frmMeisai" target="fraMeisai" onsubmit="return false">
			<input type="hidden" name="hidKigyoCd">		<!--検索画面での企業CDからvalueが設定-->
			<input type="hidden" name="hidTaisyoYear">	<!--検索画面での対象日からvalueが設定-->
			<input type="hidden" name="hidTaisyoMonth">	<!--検索画面での対象日からvalueが設定-->
			<input type="hidden" name="hidTaisyoDay">	<!--検索画面での対象日からvalueが設定-->
		</form>
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
		</form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
		</form>
	</table>

</body>
</html>