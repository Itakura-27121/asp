<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 引継ぎ情報画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/02/05 Ver 001 版数を001とする  by 志藤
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
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
</head>

<%
Dim agstrTenpoNm			'店舗名称
Dim agstrHacchuDay			'発注日
Dim agstrHacchuDayNm		'発注日曜日名
Dim agstrUriageDay			'売上日
Dim i
Dim agintError				'エラーCD

	agintError = 0										'エラーコード(初期化)
	call asMain

Sub asMain
	'店舗名取得
	xStr = "SELECT 店舗名称 FROM M_店舗 WHERE 店舗CD = " & Request("hidTenpoCd") & " "
	xStr = xStr & "AND 企業CD = " & Session("wk_ComCD")
	select case cfGetSearchData(xStr,agstrTenpoNm,true)
	case SQL_DATA_NONE
		agintError = 96
		'エラー画面へ
		call asErrorHTML
		exit Sub
	case SQL_NG
	'エラー
		agintError = 99
		'エラー画面へ
		call asErrorHTML
		exit Sub
	end select
	
	'発注日
	agstrHacchuDay = Request("hidHacchuDay")
	if agstrHacchuDay="" or Isnull(agstrHacchuDay) then
		agintError = 96
		'エラー画面へ
		call asErrorHTML
		exit Sub
	end if
	agstrHacchuDayNm = weekdayname(weekday(agstrHacchuDay),true)
	
	'売上日
	agstrUriageDay = Request("hidUriageDay")
	if agstrUriageDay="" or Isnull(agstrUriageDay) then
		agintError = 96
		'エラー画面へ
		call asErrorHTML
		exit Sub
	end if

	'HTML作成
	call asMakeHTML
End Sub
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/05 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>
	<!--HTML本文開始-->
	<body onload="csGetDayname()">
	<form action="meisai_s.asp" method="post" name="frmKensaku" target="fraMeisai"><!--データ更新フォーム-->
	<TABLE WIDTH=100% HEIGHT=100% ALIGN=center BORDER=0 CELLSPACING=0 CELLPADDING=0><TR><TD>
	<!--情報-->
	<table WIDTH="280px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="60px" height="25px" nowrap>
			<font color="white">発注日</font>
		</td>
		<td NOWRAP bgcolor="<% = ORDER_TABLE_FIELD %>" nowrap>
			<% = left(agstrHacchuDay,4) & "年" & mid(agstrHacchuDay,6,2) & "月" & right(agstrHacchuDay,2) & "日" %>(<% = agstrHacchuDayNm %>)
		</td>
	</tr>
	<tr>
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="60px" nowrap>
			<font color="white">納品日</font>
		</td>
		<td NOWRAP bgcolor="<% = ORDER_TABLE_FIELD %>" nowrap>
		<select name="selYear" style="WIDTH: 55px" onchange="csGetDayname();">
		<%for i=ccur(left(format(agstrHacchuDay,"yyyy/mm/dd"),4)) to ccur(left(format(agstrHacchuDay,"yyyy/mm/dd"),4)) 
			if cstr(i) = left(agstrHacchuDay,4) then%>
				<option selected value="<% = i %>"><% = i %></option>
			<%else%>
				<option value="<% = i %>"><% = i %></option>
			<%end if
		next%></select>年
		<select name="selMonth" style="WIDTH: 40px" onchange="csGetDayname();">
		<%for i=1 to 12
		if cint(i) = cint(mid(agstrHacchuDay,6,2)) then%>
				<option selected value="<% = right("0" & i,2) %>"><% = i %></option>
			<%else%>
				<option value="<% = right("0" & i,2) %>"><% = i %></option>
			<%end if
		next%></select>月
		<select name="selDay" style="WIDTH: 40px" onchange="csGetDayname();">
		<%for i=1 to 31
		if cint(i) = cint(right(agstrHacchuDay,2)) then%>
				<option selected value="<% = right("0" & i,2) %>"><% = i %></option>
			<%else%>
				<option value="<% = right("0" & i,2) %>"><% = i %></option>
			<%end if
		next%></select>日<font id=WeekName>　　</div>
		</td>
	</tr>
	<tr>
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="60px" height="25px" nowrap>
			<font color="white">店舗名</font>
		</td>
		<td NOWRAP bgcolor="<% = ORDER_TABLE_FIELD %>" nowrap>
			<% = agstrTenpoNm %>
		</td>
	</tr>
	</table>
	</TR></TD></TABLE>
	<input type="hidden" name="hidPhase" value="9">
	<input type="hidden" name="hidKigyoCd" value="<% = Session("wk_ComCD") %>">
	<input type="hidden" name="hidTenpoCd" value="<% = Request("hidTenpoCd") %>">
	<input type="hidden" name="hidHacchuDay" value="<% = agstrHacchuDay %>">
	<input type="hidden" name="hidUriageDay">
	<input type="hidden" name="hidWkTime" value="<% = Request("hidWkTime") %>">
	</form>
	</body>
	<SCRIPT Language="JavaScript">
	<!--
	history.forward();	//ブラウザの戻るボタンを無効化
	//曜日名取得
	function csGetDayname(){
	<% csGetDayname "frmKensaku.selYear","frmKensaku.selMonth","frmKensaku.selDay","WeekName" %>
	}
	
	//納品日日付チェック
	function csChkDate(){
	<% csChkDate "frmKensaku.selYear","frmKensaku.selMonth","frmKensaku.selDay" %>
	//発注日より過去は禁止
	if (eval(frmKensaku.selYear.value + frmKensaku.selMonth.value + frmKensaku.selDay.value) < eval(<% = Request("hidSeigyoDate") %>)){
		alert("検索対象は今日以降です")
		return false;}
	parent.fraTitle.KakuninFlg = false;		//データ修正済みフラグOFF
	document.frmKensaku.hidUriageDay.value = frmKensaku.selYear.value + "/" + frmKensaku.selMonth.value + "/" + frmKensaku.selDay.value
	document.frmKensaku.submit();
	return true;
	}
	
	//納品日日付チェック
	function csChkDate_withDataKoushin(){
	<% csChkDate "frmKensaku.selYear","frmKensaku.selMonth","frmKensaku.selDay" %>
	//発注日より過去は禁止
	if (eval(frmKensaku.selYear.value + frmKensaku.selMonth.value + frmKensaku.selDay.value) < eval(<% = Request("hidSeigyoDate") %>)){
		alert("検索対象は今日以降です")
		return false;}
	parent.fraTitle.KakuninFlg = false;		//データ修正済みフラグOFF
	document.frmKensaku.hidUriageDay.value = frmKensaku.selYear.value + "/" + frmKensaku.selMonth.value + "/" + frmKensaku.selDay.value
	parent.fraMeisai.frmKoushin.hidPhase.value=3;
	parent.fraMeisai.frmKoushin.submit();
	return true;
	}
	-->
	</SCRIPT>
	</html>
<%
End Sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/057 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error_s.asp?errorCd=<% = agintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>