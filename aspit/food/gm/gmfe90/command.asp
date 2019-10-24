<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　	  : 2007/10/18 Rev 001 新規作成  by 田村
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
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//コマンドボタン動作処理
function afKensakuimg1()
{
document.kensakuimg.src="../images/kensaku_on.gif";
}
function afKensakuimg2()
{
document.kensakuimg.src="../images/kensaku.gif";
}
function afShinkiimg1()
{
document.shinkiimg.src="../images/touroku_on.gif";
}
function afShinkiimg2()
{
document.shinkiimg.src="../images/touroku.gif";
}
function afMenuimg1()
{
document.menuimg.src="../images/menu_on.gif";
}
function afMenuimg2()
{
document.menuimg.src="../images/menu.gif";
}
function afTopimg1()
{
document.topimg.src="../images/top_on.gif";
}
function afTopimg2()
{
document.topimg.src="../images/top.gif";
}
function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "販促チラシ" %>
	return true;
}

// キャンペーン設定画面の開閉
var subWin
function asOpenSubWin(apintSeniPhase
	,aplngTirasiCd
	,apstrKikan
	,apstrTirasiNm
	,apintPushFlg
	,apintTaisyoCd
	,apintTaisyoNm
	,apintSetteiTaisyo
	,apstrWKDateTime
	,apintTirasiTaisyoKbn){
	var url;
	var option;
	
	url = '../gmff00/pop/popdefault.asp?hidSeniPhase=' + apintSeniPhase;
	url = url + '&hidTirasiCd=' + aplngTirasiCd;
	url = url + '&hidKikan=' + apstrKikan;
	url = url + '&hidTirasiNm=' + apstrTirasiNm;
	url = url + '&hidPushFlg=' + apintPushFlg;
	url = url + '&hidTaisyoCd=' + apintTaisyoCd;
	url = url + '&hidTaisyoNm=' + apintTaisyoNm;
	url = url + '&hidSetteiTaisyo= ' + apintSetteiTaisyo;
	url = url + '&hidDateTime= ' + apstrWKDateTime;
	url = url + '&hidTirasiTaisyoKbn= ' + apintTirasiTaisyoKbn;
	option = 'width=990,height=700,scrollbars=yes';
	option = option + ',toolbar=no,menubar=no';
	option = option + ',status=no,location=no,resizable=yes';
	
	subWin = window.open(url,'subWindow',option);
	subWin.moveTo(0,0);

}
function asWinClose()
{
		if (subWin!=null){
			subWin.close();
		}
}

//-->
</script>

<body onunload="asWinClose();">
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr>
	<!--新規登録ボタン(使用可)-->
		<td NOWRAP>
			<a href="#" target="_self" onMouseOver="afShinkiimg1()" onMouseOut="afShinkiimg2()">
			<img SRC="../images/touroku.gif" name="shinkiimg" alt="新規登録" onclick="frmShinki.submit();" border="0" WIDTH="90" HEIGHT="18"></td></a>
		<!--検索画面ボタン(使用可)-->
		<td NOWRAP>
			<a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
			<img SRC="../images/kensaku.gif" name="kensakuimg" alt="再検索" onclick="frmKensaku.submit();" border="0" WIDTH="90" HEIGHT="18"></td></a></tr>
	<tr>
		<!--ﾒﾆｭｰに戻るボタン(使用可)-->
		<td NOWRAP>
			<a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
			<img SRC="../images/menu.gif" name="menuimg" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a>
		<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
		<td NOWRAP>
			<a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
			<img SRC="../images/top.gif" name="topimg" alt="topに戻る" onclick="if(afAskEnd()){frmLogin.submit();}" border="0" WIDTH="90" HEIGHT="18"></td></a></tr>
	
	<!--新規登録-->
	<form action="meisai.asp" method="POST" name="frmShinki" target="fraMeisai">
		<input type="hidden" name="hidPhase" value="2">
	</form>
	<!--検索画面に戻る-->
	<form action="kensaku.asp" method="POST" name="frmKensaku" target="fraList">
		<input type="hidden" name="selHyoujiKensuList" value="<%=Request("selHyoujiKensuList")%>">
	</form>
	<!--ﾒﾆｭｰ画面に戻る-->
	<!--<form action="../../menu/default.asp?hidType=<%=CON_HONBU%>" method="POST" name="frmMenu" target="_parent"> -->
	<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent" onsubmit="return false">
	</form>
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
	</form>
	</table>
</body>
</html>
