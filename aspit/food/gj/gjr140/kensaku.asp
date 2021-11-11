<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************

%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名  : kensaku.asp
'*  機能概要    : 検索条件画面を表示
'*  備考        :
'*  更新履歴    : 2004/04/16 Ver 001 版数を001とする  by 山村
'*              : 2009/04/22 Rev 9.4.22 単価、単位、金額表示追加 by M.Iiduka
'*              : Rev 21.10.26 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応 by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">
</head>

<script language="javascript">
<!--
history.forward(); 

function afGetYoubi(){
	<% csGetDayname "document.frmSearch.hidNen","document.frmSearch.hidTuki","document.frmSearch.hidHi","Youbi" %>
	return true;
}
function afGetOrderYoubi(){
	<% csGetDayname "document.frmSearch.OrderNen","document.frmSearch.OrderTuki","document.frmSearch.OrderHi","OrderYoubi" %>
	return true;
}	

function afdisableCtrl()
{
	var rdoDispIndex = csGetCookie("DefDisp") - 0;
	var rdoDateIndex = csGetCookie("DefDate") - 0;
	var rdoDispJudgeIndex = csGetCookie("DefDispJudge") - 0;
	
	frmSearch.rdoDisp[rdoDispIndex].checked = true;
	frmSearch.rdoDate[rdoDateIndex].checked = true;
	frmSearch.rdoDispJudge[rdoDispJudgeIndex].checked = true;

    switch (rdoDateIndex) {
    case 1:
        afdisable(2);
        break;
    case 2:
        afdisable(0);
        break;
    case 0:
    default:
        afdisable(1);
        break;
    }
}

function afdisable(apCtrlFlg){
	switch (apCtrlFlg){
	case 0:frmSearch.hidNen.disabled=false;
		   frmSearch.hidTuki.disabled=false;
		   frmSearch.hidHi.disabled=false;	

		   frmSearch.OrderNen.disabled=false;
	  	   frmSearch.OrderTuki.disabled=false;
		   frmSearch.OrderHi.disabled=false;break;
		   
	case 1:frmSearch.hidNen.disabled=false;
		   frmSearch.hidTuki.disabled=false;
		   frmSearch.hidHi.disabled=false;	

		   frmSearch.OrderNen.disabled=true;
	  	   frmSearch.OrderTuki.disabled=true;
		   frmSearch.OrderHi.disabled=true;break;

	case 2:frmSearch.hidNen.disabled=true;
		   frmSearch.hidTuki.disabled=true;
		   frmSearch.hidHi.disabled=true;	

		   frmSearch.OrderNen.disabled=false;
	  	   frmSearch.OrderTuki.disabled=false;
		   frmSearch.OrderHi.disabled=false;break;
	}
}

//-->
</script>

<%
	call Main()
	call csSetCookie
	call csGetCookie
		
Sub Main()
Dim xSql
Dim xTemp
Dim agstrData()

	'対象企業取得
	xSql = "SELECT M_企業選択.企業CD,M_企業.企業略称 from M_企業選択 " & _
		   "INNER JOIN M_企業 ON M_企業選択.企業CD = M_企業.企業CD " & _
		   "WHERE 仕入先CD = " & Session("wk_ComCD") & " " & _
		   "ORDER BY M_企業選択.企業CD "
	   
	select case cfMkArraySearchData(xSql,xTemp,agstrData,True)
	case SQL_SUCCESS	
	%>
	<body onload="afGetYoubi();afGetOrderYoubi();afdisableCtrl();">
	  <table width="100%" height="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<tr ALIGN="center"><td>
		<form action="crw.asp" method="POST" name="frmSearch" target="fraCrw">
		<table width="380px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = REFER_TABLE_BORDERCOLOR %>" 
			bordercolordark="<% = REFER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = REFER_TABLE_BORDERCOLORLIGHT %>">
		<tr height="25px">
			<!--表示単位-->
			<td NOWRAP WIDTH="80px" align="left" bgcolor="<% = REFER_TABLE_TITLE %>">
				<font color="white">表示単位</font></td>
	        <td bgcolor="<% = REFER_TABLE_FIELD %>">
				<input type="radio" name="rdoDisp" value="1" checked>食材
				<input type="radio" name="rdoDisp" value="2">店舗
				<input type="radio" name="rdoDisp" value="3">店舗(改頁有)
	        </td></tr>
		<tr height="25px">
			<!--日付指定-->
			<td NOWRAP WIDTH="80px" align="left" bgcolor="<% = REFER_TABLE_TITLE %>">
				<font color="white">日付指定</font></td>
	        <td bgcolor="<% = REFER_TABLE_FIELD %>">
				<input type="radio" name="rdoDate" value="1" checked onclick="afdisable(1)">納品日
				<input type="radio" name="rdoDate" value="2" onclick="afdisable(2)">発注日
				<input type="radio" name="rdoDate" value="3" onclick="afdisable(0)">複合
	        </td></tr>
		<tr height="25px">
			<!--納品日付-->
			<td NOWRAP align="left" bgcolor="<% = REFER_TABLE_TITLE %>">
				<font color="white">納品日</font></td>
<%
				'日付セット
				call asSet_Date
%>
		</tr>
		<tr height="25px">
			<!--発注日付-->
			<td NOWRAP align="left" bgcolor="<% = REFER_TABLE_TITLE %>">
				<font color="white">発注日</font></td>
<%
				'日付セット
				call asSet_OrderDate
%>
		</tr>
		<tr height="25px">
			<td NOWRAP align="left" bgcolor="<% = REFER_TABLE_TITLE %>"><font color="white">企業名称</font></td>
	        <td bgcolor="<% = REFER_TABLE_FIELD %>">
	        <select name="selKigyo" style="WIDTH: 300px">
<%
			call csMakeList(agstrData,0,1,null,true,xTemp)
%>	
			</select></td></tr>
		<tr height="25px">
			<!--単価・単位・金額表示指定-->
			<td NOWRAP WIDTH="80px" align="left" bgcolor="<% = REFER_TABLE_TITLE %>">
				<font color="white">単価/金額</font></td>
	        <td bgcolor="<% = REFER_TABLE_FIELD %>">
				<input type="radio" name="rdoDispJudge" value="0" checked>非表示
				<input type="radio" name="rdoDispJudge" value="1" >表示
	        </td></tr></table>
	    </td></tr>
	    </table>
	</form>
	
</body>
</html>
<%
	case SQL_NG
		call csOutputLogTxt(err.number, "Main(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gjr140")
		call asErrorHTML(SQL_NG)
	case SQL_DATA_NONE
		call asErrorHTML(SQL_DATA_NONE)
	end select
end sub
%>

<%
Sub asSet_Date()
'************************************************************************
'*  関数名　　: Sub asSet_Date() 
'*  版数　　　: 001
'*  機能概要　: 検索条件部の納品日日付データセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/04/16 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xFYear		'年始め
Dim xTYear		'年終わり
Dim xDispYear       '年
Dim xDispMonth      '月
Dim xDispDay        '日
Dim xIdx
	
	'年月日セット
	xFYear = DatePart("yyyy",dateadd("yyyy",-1,now))
	xTYear = DatePart("yyyy",dateadd("yyyy",1,now))
    xDispYear = DatePart("yyyy",dateadd("d",1,now))
    xDispMonth = DatePart("m",dateadd("d",1,now))
    xDispDay = DatePart("d",dateadd("d",1,now))

%>	
	<td noWrap width="230px" HEIGHT="26px" bgcolor="<% = REFER_TABLE_FIELD %>">
		<select size="1" id="hidNen" name="hidNen" style="HEIGHT: 22px; WIDTH: 55px" onchange="afGetYoubi();">
<%	'年セット
		for xIdx = xFYear to  xTYear
			if cstr(xIdx) = cstr(xDispYear) then
%>			    <option selected value="<%=xIdx%>"><%=xIdx%></option>
<%		    else
%>              <option value="<%=xIdx%>"><%=xIdx%></option>
<%		    end if
		next 
%>		</select>年
<%
	'月セット
%>		<select size="1" id="hidTuki" name="hidTuki" style="HEIGHT: 22px; WIDTH: 40px" onchange="afGetYoubi();">
<%		for xIdx = 1 to  12
			if cstr(xIdx) = cstr(xDispMonth) then
%>			    <option selected value="<%=xIdx%>"><%=xIdx%></option>
<%		    else
%> 		        <option value="<%=xIdx%>"><%=xIdx%></option>
<%		    end if
		next 
%>		</select>月
<%	'日セット
%>		<select size="1" id="hidHi" name="hidHi" style="HEIGHT: 22px; WIDTH: 40px" onchange="afGetYoubi();">
<%		for xIdx = 1 to  31
			if cstr(xIdx) = cstr(xDispDay) then
%>			    <option selected value="<%=xIdx%>"><%=xIdx%></option>
<%		    else
%> 		        <option value="<%=xIdx%>"><%=xIdx%></option>
<%
		    end if
		next 
%>		</select>日<font id="Youbi"></font></td>
<%
end sub
%>

<%
'検索条件部の発注日付データセット
Sub asSet_OrderDate()
Dim xFYear		'年始め
Dim xTYear		'年終わり
Dim xNowYear    '現在の年
Dim xNowMonth   '現在の月
Dim xNowDay     '現在の日
Dim xIdx
	
	'年月日セット
	xFYear = DatePart("yyyy",dateadd("yyyy",-1,now))
	xTYear = DatePart("yyyy",dateadd("yyyy",1,now))
    xNowYear = DatePart("yyyy",now)
    xNowMonth = DatePart("m",now)
    xNowDay = DatePart("d",now)

%>	
	<td noWrap width="230px" HEIGHT="26px" bgcolor="<% = REFER_TABLE_FIELD %>">
		<select size="1" id="OrderNen" name="OrderNen" style="HEIGHT: 22px; WIDTH: 55px" onchange="afGetOrderYoubi();">
<%	'年セット
		for xIdx = xFYear to  xTYear
			if cstr(xIdx) = cstr(xNowYear) then
%>			    <option selected value="<%=xIdx%>"><%=xIdx%></option>
<%		    else
%>              <option value="<%=xIdx%>"><%=xIdx%></option>
<%		    end if
		next 
%>		</select>年
<%
	'月セット
%>		<select size="1" id="OrderTuki" name="OrderTuki" style="HEIGHT: 22px; WIDTH: 40px" onchange="afGetOrderYoubi();">
<%		for xIdx = 1 to  12
			if cstr(xIdx) = cstr(xNowMonth) then
%>			    <option selected value="<%=xIdx%>"><%=xIdx%></option>
<%		    else
%> 		        <option value="<%=xIdx%>"><%=xIdx%></option>
<%		    end if
		next 
%>		</select>月
<%	'日セット
%>		<select size="1" id="OrderHi" name="OrderHi" style="HEIGHT: 22px; WIDTH: 40px" onchange="afGetOrderYoubi();">
<%		for xIdx = 1 to  31
			if cstr(xIdx) = cstr(xNowDay) then
%>			    <option selected value="<%=xIdx%>"><%=xIdx%></option>
<%		    else
%> 		        <option value="<%=xIdx%>"><%=xIdx%></option>
<%
		    end if
		next 
%>		</select>日<font id="OrderYoubi"></font></td>
<%
end sub
%>

<%
Sub asErrorHTML(pErrCd)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/04/16 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
<script Language="JavaScript">
<!--
function GotoError()
{
	top.location.href = "error.asp?errorCd=<% = pErrCd %>";
}


//-->
</script>
<body OnLoad="GotoError();" bgColor=Black></body>
<%
End Sub
%>

