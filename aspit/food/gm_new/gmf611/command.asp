<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 1.0.0
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2005/03/31 Ver 1.0.0 gmf610をFC対応用に改造して作成  by 後藤
'*                : 2006/05/17 Ver 6.5.18 従業員承認機能の実装 by T.Yoshimura
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();


//コマンドボタン動作処理
function afLastimg1()
{
document.imgLastimg.src="../gmf610/images/saisyubangokensaku_on.gif";
}
function afLastimg2()
{
document.imgLastimg.src="../gmf610/images/saisyubangokensaku.gif";
}
function afKensakuimg1()
{
document.imgKensakuimg.src="../images/kensaku_on.gif";
}
function afKensakuimg2()
{
document.imgKensakuimg.src="../images/kensaku.gif";
}
function afShinkiimg1()
{
document.imgShinkiimg.src="../images/touroku_on.gif";
}
function afShinkiimg2()
{
document.imgShinkiimg.src="../images/touroku.gif";
}
function afMenuimg1()
{
document.imgMenuimg.src="../images/menu_on.gif";
}
function afMenuimg2()
{
document.imgMenuimg.src="../images/menu.gif";
}
function afTopimg1()
{
document.imgTopimg.src="../images/top_on.gif";
}
function afTopimg2()
{
document.imgTopimg.src="../images/top.gif";
}
//'2006/05/16 Ver 6.5.18 by T.Yoshimura----BEGIN
function afMishoimg1()
{
document.imgMishoimg.src="../images/misyonin_on.gif";
}
function afMishoimg2()
{
document.imgMishoimg.src="../images/misyonin.gif";
}
//'2006/05/16 Ver 6.5.18 by T.Yoshimura----END

function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "従業員マスタ" %>
	return true;
}
-->
</script>
</head>
<body>
	<table align="center" border="0" cellspacing="0" cellpadding="0">
		<tr>
			<!--最終番号表示ボタン(使用可)-->
			<td nowrap>
				<a href="#" target="_self" onMouseOver="afLastimg1()" onMouseOut="afLastimg2()">
<%	if Session("wk_ComType")="3" then %>
				<img src="../gmf610/images/saisyubangokensaku.gif" name="imgLastimg" alt="最終番号検索" onclick="parent.fraTitle.asWindowChk();parent.fraTitle.afOpenWindow(parent.fraList.frmSearch.selKigyoList.value,parent.fraList.frmSearch.selTenpoList.value);" border="0" width="90" height="18"></td></a>
<%  else	%>
				<img src="../gmf610/images/saisyubangokensaku.gif" name="imgLastimg" alt="最終番号検索" onclick="parent.fraTitle.asWindowChk();parent.fraTitle.afOpenWindow(<%=Session("WK_BrcCD")%>);" border="0" width="90" height="18"></td></a>
<%	end if	%>
<% '2006/05/18 Ver 6.5.18 by T.Yoshimura----BEGIN %>
<%
Dim xTemp
Dim xTempData()
	xStr = "SELECT 店舗区分 FROM M_店舗 WHERE 企業CD = " & Session("WK_ComCD") & " AND 店舗CD = " & Session("WK_BrcCD")
	if cfMkArraySearchData(xStr,xTemp,xTempData,true) = SQL_SUCCESS and cint(xTempData(0,0)) = 1 then
		'SQL文作成(本部承認区分取得)
		xStr = "SELECT SUM(本部承認区分) FROM M_勤怠基本"
		xStr = xStr & " INNER JOIN (SELECT 企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & Session("WK_ComCD")
		xStr = xStr & " GROUP BY 企業CD) FC_店舗 ON M_勤怠基本.企業CD=FC_店舗.企業CD"
		if cfMkArraySearchData(xStr,xTemp,xTempData,true) = SQL_SUCCESS then
			if isNull(xTempData(0,0)) = false then
				if cint(xTempData(0,0)) > 0 then
%>
			<!--未承認全検索ボタン(使用可)-->
			<td nowrap>
				<a href="#" target="_self" onMouseOver="afMishoimg1()" onMouseOut="afMishoimg2()">
				<img src="../images/misyonin.gif" name="imgMishoimg" alt="未承認全検索" onclick="frmMishonin.submit();" border="0" width="90" height="18"></td></a></tr>
<%				else
%>			<td nowrap></td></tr><%
				end if
			else
%>			<td nowrap></td></tr><%
			end if
		else	%>
<% '2006/05/18 Ver 6.5.18 by T.Yoshimura----END %>
			<td nowrap></td></tr>
<% '2006/05/18 Ver 6.5.18 by T.Yoshimura----BEGIN %>
<%
		end if
	end if
%>
<% '2006/05/18 Ver 6.5.18 by T.Yoshimura----END %>
		<tr>
			<!--新規登録ボタン(使用可)-->
			<td nowrap>
				<a href="#" target="_self" onMouseOver="afShinkiimg1()" onMouseOut="afShinkiimg2()">
				<img src="../images/touroku.gif" name="imgShinkiimg" alt="新規登録" onclick="frmShinki.submit();" border="0" width="90" height="18"></td></a>
			<!--検索画面ボタン(使用可)-->
			<td nowrap>
				<a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
				<img src="../images/kensaku.gif" name="imgKensakuimg" alt="再検索" onclick="frmKensaku.submit();" border="0" width="90" height="18"></td></a></tr>
		<tr>
			<!--ﾒﾆｭｰに戻るボタン(使用可)-->
			<td nowrap>
				<a href="#" target="_self" onMouseOver="afMenuimg1()" onMouseOut="afMenuimg2()">
				<img src="../images/menu.gif" name="imgMenuimg" alt="ﾒﾆｭｰに戻る" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" width="90" height="18"></td></a>
			<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
			<td nowrap>
				<a href="#" target="_self" onMouseOver="afTopimg1()" onMouseOut="afTopimg2()">
				<img src="../images/top.gif" name="imgTopimg" alt="topに戻る" onclick="if(afAskEnd()){frmTop.submit();}" border="0" width="90" height="18"></td></a></tr>


<% '2006/05/17 Ver 6.5.18 by T.Yoshimura----BEGIN %>
	<!--未承認全検索-->
	<form action="list.asp" method="POST" name="frmMishonin" target="fraList" onsubmit="return false">
		<input type="hidden" name="hidKensakuHoukou" value="0">
		<input type="hidden" name="hidRcdNumber" value="0">
		<input type="hidden" name="selTenpoList" value="">
		<input type="hidden" name="selKigyoList" value="0">
		<input type="hidden" name="selHyoujiKensuList" value="<%=Request("selHyoujiKensuList")%>">
		<input type="hidden" name="txtFrom" value="">
		<input type="hidden" name="txtTo" value="">
		<input type="hidden" name="txtKana" value="">
		<input type="hidden" name="rdoTaisya" value="1">
		<input type="hidden" name="hidFcOwnerKigyoCd" value="<%=Session("WK_ComCD") %>">
		<input type="hidden" name="hidMishonin" value="1"></form>
<% '2006/05/17 Ver 6.5.18 by T.Yoshimura----END %>
	<!--新規登録-->
	<% 'FC対応 2005/04/25 by goto ------------s %>
	<form action="../gmf610/meisai.asp" method="POST" name="frmShinki" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="hidFcOwnerKigyoCd" value="<%=Session("WK_ComCD") %>">
	<% 'FC対応 2005/04/25 by goto ------------e %>
		<input type="hidden" name="hidPhase" value="2"></form>
	<!--検索画面に戻る-->
	<form action="list.asp" method="POST" name="frmKensaku" target="fraList" onsubmit="return false">
		<input type="hidden" name="selHyoujiKensuList" value="<%=Request("selHyoujiKensuList")%>"></form>
	<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent" onsubmit="return false"></form>
	</form>
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false">
	</form>
	</table>

</body>
</html>
