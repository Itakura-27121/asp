<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : update.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 更新画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2005/09/05 Rev5.9.8 版数を001とする  by 安倍
'*                : 2006/04/05 Rev6.4.5 PAの入力制御日を日付指定にした場合の不具合対応 by 安倍
'************************************************************************
%>
<html>
<head><meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft FrontPage 4.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</head>
<%
'変数宣言
Dim agstrDataTbl()		'検索結果保存配列
Dim agintDataCnt		'検索結果件数
Dim agstrUserId			'ﾕｰｻﾞID
Dim aglngKigyoCd		'企業CD
Dim aglngTenpoCd		'店舗CD
Dim agintPhase			'フェイズ（0:検索,1:改ページ,2:選択分 3:未選択分 9:全件 99:更新）

	'セッションチェック
	if cfSessionChk then 	
		'DB接続
		if (cfConnectDatabase()) then
			call asMain()
			'DB切断
			call cfCloseDatabase
		end if
	end if

%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: sub asMain()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2005/09/05 Rev5.9.8 版数を001とする  by 安倍
'************************************************************************
	
	aglngKigyoCd = Session("wk_ComCD")
	agstrUserId  = Session("LogonID")

	aglngTenpoCd  = Request("hidKeyCd")

	if Request("hidPhase")="9" or Request("hidPhase")="8" then
		call afUpdate()
	else
		if Not (afGetData()) then
			exit sub
		end if
		call asCreateJava
		'HTML作成
		call asMakeHTML
	end if
	
End Sub
%>


<%
function afGetData()
'************************************************************************
'*  関数名　　: afGetData() 
'*  版数　　　: 001
'*  機能概要　: データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/09/05 Rev5.9.8 版数を001とする  by 安倍
'************************************************************************
Dim xSql 

	afGetData= false
	
	' 企業が選択された場合
	if aglngTenpoCd="0" then
		xSql = " SELECT M_企業.企業略称 "
		xSql = xSql & ", WM_社員勤怠ｺﾝﾄﾛｰﾙ.区分, WM_社員勤怠ｺﾝﾄﾛｰﾙ.日数, WM_社員勤怠ｺﾝﾄﾛｰﾙ.日付 "
		xSql = xSql & ", WM_PA勤怠ｺﾝﾄﾛｰﾙ.区分, WM_PA勤怠ｺﾝﾄﾛｰﾙ.日数, WM_PA勤怠ｺﾝﾄﾛｰﾙ.日付 "
		xSql = xSql & " FROM M_企業 "
		xSql = xSql & " LEFT JOIN (SELECT * FROM M_勤怠ｺﾝﾄﾛｰﾙ WHERE 店舗CD = 0 AND PA識別ﾌﾗｸﾞ = 0) WM_社員勤怠ｺﾝﾄﾛｰﾙ "
		xSql = xSql & " ON M_企業.企業CD = WM_社員勤怠ｺﾝﾄﾛｰﾙ.企業CD "
		xSql = xSql & " LEFT JOIN (SELECT * FROM M_勤怠ｺﾝﾄﾛｰﾙ WHERE 店舗CD = 0 AND PA識別ﾌﾗｸﾞ = 1) WM_PA勤怠ｺﾝﾄﾛｰﾙ "
		xSql = xSql & " ON M_企業.企業CD = WM_PA勤怠ｺﾝﾄﾛｰﾙ.企業CD "
		xSql = xSql & " WHERE M_企業.企業CD = " & aglngKigyoCd
	' 店舗が選択された場合
	else
		xSql = " SELECT M_店舗.店舗名称, "
		xSql = xSql & " WM_社員勤怠ｺﾝﾄﾛｰﾙ.区分, WM_社員勤怠ｺﾝﾄﾛｰﾙ.日数, WM_社員勤怠ｺﾝﾄﾛｰﾙ.日付, "
		xSql = xSql & " WM_PA勤怠ｺﾝﾄﾛｰﾙ.区分, WM_PA勤怠ｺﾝﾄﾛｰﾙ.日数, WM_PA勤怠ｺﾝﾄﾛｰﾙ.日付 "
		xSql = xSql & " FROM M_店舗 "
		xSql = xSql & " LEFT JOIN ( "
		xSql = xSql & " SELECT M_勤怠ｺﾝﾄﾛｰﾙ.企業CD, M_勤怠ｺﾝﾄﾛｰﾙ.店舗CD, "
		xSql = xSql & " M_勤怠ｺﾝﾄﾛｰﾙ.区分, M_勤怠ｺﾝﾄﾛｰﾙ.日数, M_勤怠ｺﾝﾄﾛｰﾙ.日付 "
		xSql = xSql & " FROM M_勤怠ｺﾝﾄﾛｰﾙ "
		xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
		xSql = xSql & " AND	店舗CD = " & aglngTenpoCd
		xSql = xSql & " AND	PA識別ﾌﾗｸﾞ = 0 "
		xSql = xSql & " ) AS WM_社員勤怠ｺﾝﾄﾛｰﾙ ON "
		xSql = xSql & " M_店舗.店舗CD = WM_社員勤怠ｺﾝﾄﾛｰﾙ.店舗CD "
		xSql = xSql & " LEFT JOIN ( "
		xSql = xSql & " SELECT M_勤怠ｺﾝﾄﾛｰﾙ.企業CD, M_勤怠ｺﾝﾄﾛｰﾙ.店舗CD, "
		xSql = xSql & " M_勤怠ｺﾝﾄﾛｰﾙ.区分, M_勤怠ｺﾝﾄﾛｰﾙ.日数, M_勤怠ｺﾝﾄﾛｰﾙ.日付 "
		xSql = xSql & " FROM M_勤怠ｺﾝﾄﾛｰﾙ "
		xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
		xSql = xSql & " AND	店舗CD = " & aglngTenpoCd
		xSql = xSql & " AND	PA識別ﾌﾗｸﾞ = 1 "
		xSql = xSql & " ) AS WM_PA勤怠ｺﾝﾄﾛｰﾙ ON "
		xSql = xSql & " M_店舗.店舗CD = WM_PA勤怠ｺﾝﾄﾛｰﾙ.店舗CD "
		xSql = xSql & " WHERE M_店舗.企業CD = " & aglngKigyoCd
		xSql = xSql & " AND	M_店舗.店舗CD = " & aglngTenpoCd
	end if
	
	select case cfMkArraySearchData(xSql,agintDataCnt,agstrDataTbl,false)
	case SQL_NG
	'エラー
		call asDisplayMsg(99)
		call csOutputLogTxt(err.number, "afGetData(update.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfc30")
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asDisplayMsg(1)
		exit function
	end select
	
	afGetData= true
	
End function
%>

<%
function afUpdate()
'************************************************************************
'*  関数名　　: afUpdate() 
'*  版数　　　: 001
'*  機能概要　: データ更新
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/09/05 Rev5.9.8 版数を001とする  by 安倍
'************************************************************************
Dim xSql 
Dim xCheck()
Dim xTemp
Dim xDaySpan
Dim xDate

on error resume next

	afUpdate= false
	
	objConn.Begintrans
	
	xSql = " DELETE FROM M_勤怠ｺﾝﾄﾛｰﾙ WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & aglngTenpoCd
	objConn.execute xSql
	
	if err<>0 then
		objConn.Rollbacktrans
		call asDisplayMsg(99)
		call csOutputLogTxt(err.number, "afUpdate(update.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfc30")
		exit function
	end if
	
	' 更新の場合
	if Request("hidPhase")="9" then
		' 社員について情報を登録
		xSql = " SELECT 区分,日数,日付 FROM M_勤怠ｺﾝﾄﾛｰﾙ "
		xSql = xSql & " WHERE 企業CD=" & aglngKigyoCd
		xSql = xSql & " AND 店舗CD=0 AND PA識別ﾌﾗｸﾞ=0" 
		select case cfMkArraySearchData(xSql,xTemp,xCheck,false)
		case SQL_NG
			call asDisplayMsg(99)	
			call csOutputLogTxt(err.number, "afUpdate(update.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfc30")
			exit function	
		case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
			redim preserve xCheck(2,0)
			xCheck(0,0)="0"
			xCheck(1,0)=""
			xCheck(2,0)=""
		case else
			if isNull(xCheck(1,0)) then
				xCheck(1,0)=""
			end if
		end select
	
		if Request("selDay")="" then
			xDate=""
		else
			xDate=Request("selYear") & "/" & cfZeroFmt(Request("selMonth"),2) & "/" & cfZeroFmt(Request("selDay"),2)
		end if
		xDaySpan=Request("selDaySpan")
		if not(cstr(xCheck(0,0))=Request("rdoSettei") and cstr(xCheck(1,0))=xDaySpan and cstr(xCheck(2,0))=xDate) then
			if not(Request("rdoSettei")="0" and clng(aglngTenpoCd)=0) then
				if xDaySpan="" then
					xDaySpan="null"
				end if
				xSql = " INSERT INTO M_勤怠ｺﾝﾄﾛｰﾙ (企業CD,店舗CD,区分,ﾕｰｻﾞID,更新日付,日数,日付,PA識別ﾌﾗｸﾞ) "
				xSql = xSql & " VALUES (" & aglngKigyoCd & "," & aglngTenpoCd & ","  & Request("rdoSettei") 
				xSql = xSql & ",'" & agstrUserId & "','" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "'"
				xSql = xSql & "," & xDaySpan & ",'" & xDate & "',0)"
			
				objConn.execute xSql
				if err<>0 then
					objConn.Rollbacktrans
					call asDisplayMsg(99)
					call csOutputLogTxt(err.number, "afUpdate(update.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfc30")
					exit function
				end if
			end if
		end if

		' 変数に初期値を設定
		xDate = ""
		xDaySpan = ""
		xSql = ""
		xTemp = ""
		' PAについて情報を登録
		xSql = " SELECT 区分,日数,日付 FROM M_勤怠ｺﾝﾄﾛｰﾙ "
		xSql = xSql & " WHERE 企業CD=" & aglngKigyoCd
		xSql = xSql & " AND 店舗CD=0 AND PA識別ﾌﾗｸﾞ=1" 
		select case cfMkArraySearchData(xSql,xTemp,xCheck,false)
			case SQL_NG
				call asDisplayMsg(99)	
				call csOutputLogTxt(err.number, "afUpdate(update.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfc30")
				exit function	
			case SQL_DATA_NONE,SQL_DATA_DEL
			'データ無し処理
				redim preserve xCheck(2,0)
				xCheck(0,0)="0"
				xCheck(1,0)=""
				xCheck(2,0)=""
			case else
				if isNull(xCheck(1,0)) then
					xCheck(1,0)=""
				end if
		end select
	
		if Request("selPADay")="" then
			xDate=""
		else
			xDate=Request("selPAYear") & "/" & cfZeroFmt(Request("selPAMonth"),2) & "/" & cfZeroFmt(Request("selPADay"),2)
		end if
		xDaySpan=Request("selPADaySpan")
		if not(cstr(xCheck(0,0))=Request("rdoPASettei") and cstr(xCheck(1,0))=xDaySpan and cstr(xCheck(2,0))=xDate) then
			if not(Request("rdoPASettei")="0" and clng(aglngTenpoCd)=0) then
				if xDaySpan="" then
					xDaySpan="null"
				end if
				xSql = " INSERT INTO M_勤怠ｺﾝﾄﾛｰﾙ (企業CD,店舗CD,区分,ﾕｰｻﾞID,更新日付,日数,日付,PA識別ﾌﾗｸﾞ) "
				xSql = xSql & " VALUES (" & aglngKigyoCd & "," & aglngTenpoCd & ","  & Request("rdoPASettei") 
				xSql = xSql & ",'" & agstrUserId & "','" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "'"
				xSql = xSql & "," & xDaySpan & ",'" & xDate & "',1)"
			
				objConn.execute xSql
				if err<>0 then
					objConn.Rollbacktrans
					call asDisplayMsg(99)
					call csOutputLogTxt(err.number, "afUpdate(update.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfc30")
					exit function
				end if
			end if
		end if
	end if
	
	objConn.committrans
	call asDisplayMsg(9)
	
	afUpdate= true
	
End function
%>

<%
Sub asCreateJava()
'************************************************************************
'*  関数名　　: Sub asCreateJava() 
'*  版数　　　: 001
'*  機能概要　: Java作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/09/05 Rev5.9.8 版数を001とする  by 安倍
'*  更新履歴　: 2008/05/20 Rev8.5.20 日付指定のｾﾚｸﾄ値に62日を追加 by 大庭
'************************************************************************
Dim xIdx 
%>
<!--HTML本文開始-->
<script Language="JavaScript">
<!--

var xjHtml_0;
var xjHtml_1;
var xjHtml_2;
var xjPAHtml_0;
var xjPAHtml_1;
var xjPAHtml_2;

	xjHtml_0="勤怠締日以前は修正不可";
	xjHtml_1="<select name='selDayspan' size='1'>";
	<% for xIdx=1 to 31 %>
	xjHtml_1=xjHtml_1+"<option value='<%=xIdx%>'><%=xIdx%></option>";
	<% next%>
	xjHtml_1=xjHtml_1+"<option value='62'>62</option>";
	xjHtml_1=xjHtml_1+"</select>日以前は修正不可";
	xjHtml_2="<select name='selYear' size='1'>";
	<% for xIdx=DatePart("yyyy",now)-1 to DatePart("yyyy",now) %>
	xjHtml_2=xjHtml_2+"<option value='<%=xIdx%>'><%=xIdx%></option>"; 
	<% next%>
	xjHtml_2=xjHtml_2+"</select>年"; 
	xjHtml_2=xjHtml_2+"<select name='selMonth' size='1'>";
	<% for xIdx=1 to 12 %>
	xjHtml_2=xjHtml_2+"<option value='<%=xIdx%>'><%=xIdx%></option>"; 
	<% next%>
	xjHtml_2=xjHtml_2+"</select>月"; 
	xjHtml_2=xjHtml_2+"<select name='selDay' size='1'>";
	<% for xIdx=1 to 31 %>
	xjHtml_2=xjHtml_2+"<option value='<%=xIdx%>'><%=xIdx%></option>"; 
	<% next%>
	xjHtml_2=xjHtml_2+"</select>日以前は修正不可"; 
	
	xjPAHtml_0="勤怠締日以前は修正不可";
	xjPAHtml_1="<select name='selPADayspan' size='1'>";
	<% for xIdx=1 to 31 %>
	xjPAHtml_1=xjPAHtml_1+"<option value='<%=xIdx%>'><%=xIdx%></option>"; 
	<% next%>
	xjPAHtml_1=xjPAHtml_1+"<option value='62'>62</option>";
	xjPAHtml_1=xjPAHtml_1+"</select>日以前は修正不可"; 
	xjPAHtml_2="<select name='selPAYear' size='1'>";
	<% for xIdx=DatePart("yyyy",now)-1 to DatePart("yyyy",now) %>
	xjPAHtml_2=xjPAHtml_2+"<option value='<%=xIdx%>'><%=xIdx%></option>"; 
	<% next%>
	xjPAHtml_2=xjPAHtml_2+"</select>年"; 
	xjPAHtml_2=xjPAHtml_2+"<select name='selPAMonth' size='1'>";
	<% for xIdx=1 to 12 %>
	xjPAHtml_2=xjPAHtml_2+"<option value='<%=xIdx%>'><%=xIdx%></option>"; 
	<% next%>
	xjPAHtml_2=xjPAHtml_2+"</select>月"; 
	xjPAHtml_2=xjPAHtml_2+"<select name='selPADay' size='1'>";
	<% for xIdx=1 to 31 %>
	xjPAHtml_2=xjPAHtml_2+"<option value='<%=xIdx%>'><%=xIdx%></option>"; 
	<% next%>
	xjPAHtml_2=xjPAHtml_2+"</select>日以前は修正不可"; 

function ajSetHTML(pjPhase)
{
	switch (pjPhase){
		case 1:
			idSyosai.innerHTML=xjHtml_1;
			frmUpdate.selDayspan.value=frmUpdate.hidDaySpan.value;
			break;
		case 2:
			idSyosai.innerHTML=xjHtml_2;
			frmUpdate.selYear.value=frmUpdate.hidYear.value;
			frmUpdate.selMonth.value=frmUpdate.hidMonth.value;
			frmUpdate.selDay.value=frmUpdate.hidDay.value;
			break;
		default:
			idSyosai.innerHTML=xjHtml_0;
			break;
	}
}

function ajSetPAHTML(pjPhase)
{
	switch (pjPhase){
		case 1:
			idPASyosai.innerHTML=xjPAHtml_1;
			frmUpdate.selPADayspan.value=frmUpdate.hidPADaySpan.value;
			break;
		case 2:
			idPASyosai.innerHTML=xjPAHtml_2;
			frmUpdate.selPAYear.value=frmUpdate.hidPAYear.value;
			frmUpdate.selPAMonth.value=frmUpdate.hidPAMonth.value;
			frmUpdate.selPADay.value=frmUpdate.hidPADay.value;
			break;
		default:
			idPASyosai.innerHTML=xjPAHtml_0;
			break;
	}
}

//-->
</script>
<%
end Sub
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: 企業側起動時HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/09/05 Rev5.9.8 版数を001とする  by 安倍
'************************************************************************
Dim xCheck(2)
Dim xPACheck(2)
Dim xDefYear
Dim xDefMonth
Dim xDefDay
Dim xDefDaySpan
Dim xDefPAYear
Dim xDefPAMonth
Dim xDefPADay
Dim xDefPADaySpan

	' 社員について設定
	erase xCheck
	select case agstrDataTbl(1,0)
	case "1"
		xCheck(1)="checked"
	case "2"
		xCheck(2)="checked"
	case else
		xCheck(0)="checked"
	end select

	if agstrDataTbl(2,0)="" or isNull(agstrDataTbl(2,0)) then
		xDefDaySpan=1
	else
		xDefDaySpan=agstrDataTbl(2,0)
	end if
	if agstrDataTbl(3,0)="" or isNull(agstrDataTbl(3,0)) then
		xDefYear=DatePart("yyyy",DateAdd("d",-1,now))
		xDefMonth=DatePart("m",DateAdd("d",-1,now))
		xDefDay=DatePart("d",DateAdd("d",-1,now))
	else
		xDefYear=DatePart("yyyy",agstrDataTbl(3,0))
		xDefMonth=DatePart("m",agstrDataTbl(3,0))
		xDefDay=DatePart("d",agstrDataTbl(3,0))
	end if

	' PAについて設定
	erase xPACheck
	select case agstrDataTbl(4,0)
		case "1"
			xPACheck(1)="checked"
		case "2"
			xPACheck(2)="checked"
		case else
			xPACheck(0)="checked"
	end select

	if agstrDataTbl(5,0)="" or isNull(agstrDataTbl(5,0)) then
		xDefPADaySpan=1
	else
		xDefPADaySpan=agstrDataTbl(5,0)
	end if
	if agstrDataTbl(6,0)="" or isNull(agstrDataTbl(6,0)) then
		xDefPAYear=DatePart("yyyy",DateAdd("d",-1,now))
		xDefPAMonth=DatePart("m",DateAdd("d",-1,now))
		xDefPADay=DatePart("d",DateAdd("d",-1,now))
	else
		xDefPAYear=DatePart("yyyy",agstrDataTbl(6,0))
		xDefPAMonth=DatePart("m",agstrDataTbl(6,0))
		xDefPADay=DatePart("d",agstrDataTbl(6,0))
	end if
%>
<!--HTML本文開始-->
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function ajSubmit()
{
	if (frmUpdate.rdoSettei[2].checked==true){
<% csChkDate "frmUpdate.selYear","frmUpdate.selMonth","frmUpdate.selDay" %>
	}
	if (frmUpdate.rdoPASettei[2].checked == true) {
<% csChkDate "frmUpdate.selPAYear", "frmUpdate.selPAMonth", "frmUpdate.selPADay" %>
	}
	frmUpdate.submit();
}
//-->
</script>

<body onload="ajSetHTML(<%=agstrDataTbl(1,0)%>);ajSetPAHTML(<%=agstrDataTbl(4,0)%>);">

	<table height="100%" width="100%" align="center">
		<tr><td>
		<form action="update.asp" method="POST" name="frmUpdate" target="_self" onsubmit="return false">
		<!--検索条件-->
		<table BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>" align="center">
		<tr bgcolor="<% = MASTER_TABLE_TITLE %>" height="10px">
			<td width="200px" nowrap>
				<font color="white">名称</font></td>
			<td width="40px" nowrap align="center">
				<font color="white">区分</font></td>
			<td width="230px" nowrap>
				<font color="white">制御方法</font></td>
			<td width="270px" nowrap>
				<font color="white">詳細設定</font></td>
			<td width="50px" nowrap rowspan="3" bgcolor="<% = MASTER_TABLE_FIELD %>" align="center" valign="center">
				<input type="button" name="btnCopy" value="更新" onclick="ajSubmit();"><br>		
				<input type="button" name="btnDel" value="削除" onclick="frmUpdate.hidPhase.value=8;frmUpdate.submit();">		
				<input type="hidden" name="hidKeyCd" value="<%=aglngTenpoCd%>">
				<input type="hidden" name="hidPhase" value="9">
				<input type="hidden" name="hidYear" value="<%=xDefYear%>">
				<input type="hidden" name="hidMonth" value="<%=xDefMonth%>">
				<input type="hidden" name="hidDay" value="<%=xDefDay%>">
				<input type="hidden" name="hidDaySpan" value="<%=xDefDaySpan%>">
				<input type="hidden" name="hidPAYear" value="<%=xDefPAYear%>">
				<input type="hidden" name="hidPAMonth" value="<%=xDefPAMonth%>">
				<input type="hidden" name="hidPADay" value="<%=xDefPADay%>">
				<input type="hidden" name="hidPADaySpan" value="<%=xDefPADaySpan%>">
				</td>
		</tr>
		<tr bgcolor="<% = MASTER_TABLE_FIELD %>" height="10px">
			<td NOWRAP rowspan="2"><%=agstrDataTbl(0,0)%></td>
			<td align="center" NOWRAP>社員</td>
			<td NOWRAP>
				<input type="radio" name="rdoSettei" value="0" <%=xCheck(0)%> onclick="ajSetHTML(0);">勤怠締日
				<input type="radio" name="rdoSettei" value="1" <%=xCheck(1)%> onclick="ajSetHTML(1);">日数指定
				<input type="radio" name="rdoSettei" value="2" <%=xCheck(2)%> onclick="ajSetHTML(2);">日付指定</td>
			<td NOWRAP id="idSyosai"></td>
		</tr>
		<tr bgcolor="<% = MASTER_TABLE_FIELD %>" height="10px">
			<td align="center" NOWRAP>PA</td>
			<td NOWRAP>
				<input type="radio" name="rdoPASettei" value="0" <%=xPACheck(0)%> onclick="ajSetPAHTML(0);">勤怠締日
				<input type="radio" name="rdoPASettei" value="1" <%=xPACheck(1)%> onclick="ajSetPAHTML(1);">日数指定
				<input type="radio" name="rdoPASettei" value="2" <%=xPACheck(2)%> onclick="ajSetPAHTML(2);">日付指定</td>
			<td NOWRAP id="idPASyosai"></td>
		</tr>
		</table>
		</form></td></tr>
	</table>	
		
</body>
</html>
<%

End Sub
%>


<%
Sub asDisplayMsg(pMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/09/05 Rev5.9.8 版数を001とする  by 安倍
'************************************************************************
Dim xMsg
Dim xOnload

	select case pMsgCd
	case "9"
		xMsg = "更新が終了しました"
		xOnload = "parent.fraMeisai.frmMeisai.hidRcdNumber.value=parent.fraMeisai.frmMeisai.hidRcdNumber.value-parent.fraMeisai.frmMeisai.selKensu.value;parent.fraMeisai.frmMeisai.hidKensakuHoukou.value=1;parent.fraMeisai.frmMeisai.submit();"
	case "99"
		xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
		xOnload = ""
	end select	
	
%>
	
<body onload="<%=xOnload%>">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
			<center>
			<font color="red"><strong><%=xMsg%></strong></font>
			</center></td></tr>
	</table>
</body>
</html>
<% 

End sub
%>


