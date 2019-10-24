<%@ Language=VBScript %><% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : change.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 改頁ボタンを表示
'*  備考　　　　　:
'*  更新履歴　　　: 2005/03/21 Ver 001 版数を001とする  by toho大森
'************************************************************************
%>
<%

Dim agintHyojiKensu			'1ﾍﾟｰｼﾞの最大表示件数
Dim agstrHyojiResult		'改ﾍﾟｰｼﾞ判断ﾌﾗｸﾞ
Dim aglngRecNum				'ﾍﾟｰｼﾞのﾚｺｰﾄﾞﾅﾝﾊﾞｰ
Dim aglngRecCnt				'ﾚｺｰﾄﾞ件数
Dim agcurTotalKingaku		'当週発注金額
Dim agstrBaseDay

Dim agintZaikoHyouziKbn		'--- 在庫数表示区分

	'ﾒｲﾝ処理
	call asMain

Sub asMain()

	'ｾｯｼｮﾝﾁｪｯｸ
	if not cfSessionChk then exit sub

	aglngRecNum = Request("hidRecNum")				'ﾚｺｰﾄﾞﾅﾝﾊﾞｰ
	aglngRecCnt = Request("hidRecCnt")				'ﾚｺｰﾄﾞ件数
	agintHyojiKensu = Request("selKensu")			'表示件数
	agstrHyojiResult = Request("hidResult")			'検索結果
	agcurTotalKingaku = Request("hidTotalKingaku")	'当週発注金額
	if agcurTotalKingaku="" then agcurTotalKingaku = 0
	
	agintZaikoHyouziKbn = Request("hidZaikoHyouziKbnt")

	'HTML作成
	call asMakeHTML
	
End sub
%>



<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: 表示配列のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/03/21 Ver 001 版数を001とする  by toho大森
'*			  : 2011/05/09 Ver 11.5.9 「在庫数」を追加  by 高木
'************************************************************************
Dim xIdx			'ｶｳﾝﾀ
Dim agstrBackBtn	'前へﾎﾞﾀﾝ
Dim agstrNextBtn	'次へﾎﾞﾀﾝ

Dim xWidth

	agstrBaseDay = Request("hidBaseDay")
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">

</head>

<script Language="JavaScript">
<!--
//コマンドボタン動作処理
function afChkKoushin(pIdx)
{
	if (parent.fraMeisai.ChkKoushin()==true){
		afDisabled();
		afSubmit(pIdx);}
}

function afSubmit(pIdx)
{
	parent.fraMeisai.frmKoushin.hidPageHoukou.value=pIdx;
	parent.fraMeisai.frmKoushin.submit();
}

function afMovePage()
{
	if (parent.fraMeisai.ChkKoushin()==true){
		parent.fraMeisai.MovePage(frmChangePage.selPage.value);
		afDisabled();
	}
}

function afDisabled()
{
	frmChangePage.btnNext.disabled=true;
	frmChangePage.btnBack.disabled=true;
	frmChangePage.selPage.disabled=true;
}
//-->
</script>
<body>
	<form action="meisai.asp" method="post" name="frmChangePage" target="fraMeisai">
	<table WIDTH="750px" ALIGN="left" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr><td NOWRAP align="center" valign="top">
	<!--データ更新フォーム-->
<%

	'改ページボタン表示判別
	select case cint(agstrHyojiResult)
	case BUTTON_NONE
	'ボタン無し
		agstrBackBtn=""
		agstrNextBtn=""
	case BUTTON_NEXT
	'次へボタン
		agstrBackBtn="<input type='hidden' name='btnBack'>"
		agstrNextBtn="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='afChkKoushin(1);'>"
	case BUTTON_BACK
	'前へボタン
		agstrBackBtn="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='afChkKoushin(2);'>"
		agstrNextBtn="<input type='hidden' name='btnNext'>"
	case else
	'両ボタン
		agstrBackBtn="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='afChkKoushin(2);'>"
		agstrNextBtn="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='afChkKoushin(1);'>"
	end select
	
	'--- 在庫数表示/非表示で「食材名」のwidthを調整
	if agintZaikoHyouziKbn = "1" then
		xWidth = "23%"
	else
		xWidth = "28%"
	end if
	
	%>
	<input type="hidden" name="hidPageHoukou">
	<table align="center" border="0" cellPadding="0" cellSpacing="1" width="100%">
	<tr>
		<td width="100px" align="right"><%=agstrBackBtn%></td>
		<td NOWRAP align="center" width="300px">
			<table align="center" border="1" cellPadding="0" cellSpacing="0" width="100%">
			<tr>
				<td NOWRAP bgcolor="<% = ORDER_TABLE_TITLE %>" height="21px" align="center">
					<font color="white">件数：</font>
					<font color="white"><strong><% = aglngRecCnt %></strong></font>
					<font color="white">件（</font>
					<select name="selPage" style="WIDTH: 45px" onchange="afMovePage();">
					<%for xIdx=1 to (clng(aglngRecCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu)
						if xIdx = clng(aglngRecNum)/clng(agintHyojiKensu)+1 then
							%><option value="<%=xIdx%>" selected><%=xIdx%></option><%
						else
							%><option value="<%=xIdx%>"><%=xIdx%></option><%
						end if
					next%></select>
					<font color="white"> / <% = (clng(aglngRecCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu) %>ページ）
					</font></td></tr></table></td>	
		<td align="left" width="120px"><%=agstrNextBtn%></td>
		<td align="left" width="100px">
			<table align="center" border="1" cellPadding="0" cellSpacing="0" width="100%">
			<tr height="22px">
				<td width="100%" bgcolor="<% = ORDER_TABLE_TITLE %>" align="center">
				<font color="white">当週発注金額</font></td></tr></table></td>
		<td align="left">&nbsp;&nbsp;&nbsp;
			<b><span style="font-size:18"><%=FormatNumber(agcurTotalKingaku,0,-1,0,-1)%></span></b>&nbsp;円</td></tr>	
	</table></td></tr>
	<tr><td NOWRAP align="center" valign="top">

	<table width="950px" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
	<tr height="20px">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="<%=xWidth%>" height="20px" nowrap align="center">	
			<font color="white">食材名&nbsp;【規格】</font></td>
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="5%" height="20px" nowrap align="center">
			<font color="white">入数</font></td>
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="5%" height="20px" nowrap align="center">
			<font color="white">発注<br>単位</font></td>

		<% '■在庫数 %>
	<%	if agintZaikoHyouziKbn = "1" then	%>
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="5%" height="20px" nowrap align="center">
			<font color="white">在庫数</font></td>
	<%	end if	%>

		<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="5%" nowrap align="center">
			<font color="white"><%=right(agstrBaseDay,5)%>
							<br>(<%=WeekDayName(WeekDay(agstrBaseDay),true)%>)</font></td>
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="5%" nowrap align="center">
			<font color="white"><%=right(Format(dateadd("d",1,agstrBaseDay),"yyyy/mm/dd"),5)%>
							<br>(<%=WeekDayName(WeekDay(dateadd("d",1,agstrBaseDay)),true)%>)</font></td>
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="5%" nowrap align="center">
			<font color="white"><%=right(Format(dateadd("d",2,agstrBaseDay),"yyyy/mm/dd"),5)%>
							<br>(<%=WeekDayName(WeekDay(dateadd("d",2,agstrBaseDay)),true)%>)</font></td>
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="5%" nowrap align="center">
			<font color="white"><%=right(Format(dateadd("d",3,agstrBaseDay),"yyyy/mm/dd"),5)%>
							<br>(<%=WeekDayName(WeekDay(dateadd("d",3,agstrBaseDay)),true)%>)</font></td>
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="5%" nowrap align="center">
			<font color="white"><%=right(Format(dateadd("d",4,agstrBaseDay),"yyyy/mm/dd"),5)%>
							<br>(<%=WeekDayName(WeekDay(dateadd("d",4,agstrBaseDay)),true)%>)</font></td>
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="5%" nowrap align="center">
			<font color="white"><%=right(Format(dateadd("d",5,agstrBaseDay),"yyyy/mm/dd"),5)%>
							<br>(<%=WeekDayName(WeekDay(dateadd("d",5,agstrBaseDay)),true)%>)</font></td>
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="5%" nowrap align="center">
			<font color="white"><%=right(Format(dateadd("d",6,agstrBaseDay),"yyyy/mm/dd"),5)%>
							<br>(<%=WeekDayName(WeekDay(dateadd("d",6,agstrBaseDay)),true)%>)</font></td>
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="5%" nowrap align="center">
			<font color="white">当週<br>累計</font></td>
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="5%" nowrap align="center">
			<font color="white">前週<br>累計</font></td>
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="7%" nowrap align="center">
			<font color="white">単価</font></td>
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="10%" nowrap align="center">
			<font color="white">金額</font></td></tr>
		</table>
	</td></tr></table>

</form>
</body>

<%
end sub
%>

