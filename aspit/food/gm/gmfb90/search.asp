<%@ Language=VBScript %><% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : search.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索条件を表示
'*  備考　　　　　:
'*  更新履歴		 : 2005/03/15 Rev 4.9.30 新規作成　By 山村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_StyleSheet %>">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();

var subWin;
//出力用aspをオープンする
function ajOpenWin(){
	ajWindowClose();
	var screenh=(parent.window.screen.height-100)/2;
	var screenw=(parent.window.screen.width-400)/2;
	
	subWin = window.open('','StatusWin','Width=400,Height=100,left=' + screenw + ',top=' + screenh + ',toolbar=no,menubar=no,scrollbar=no,status=no,location=no,resizable=no');
}

//ｻﾌﾞｳｨﾝﾄﾞｳのｸﾛｰｽﾞ
function ajWindowClose()
{
	if (subWin!=null){
		subWin.close();
	}
}

function ajSubmit()
{
	ajOpenWin();
	frmDL.submit();
}

//-->
</script>
</head>

<%
'変数宣言
Dim aplngKigyoCd				'所属企業コード
Dim aplngTenpoCd				'所属店舗コード
Dim aplngGyomuId				'選択業務ID
Dim apstrTbl()					'検索条件
Dim apintTenpoKbn				'店舗区分


	if cfSessionChk then 
		'データベース接続
		if cfConnectDatabase then
			call asMain()
			call cfCloseDatabase
		else
			call asErrorHTML(99)
		end if
	end if
	

Sub asMain()

	aplngKigyoCd=Session("WK_ComCD")
	aplngTenpoCd=Session("WK_BrcCD")
	aplngGyomuId=Request("rdoSentaku")
	apintTenpoKbn=Request("hidTenKbn")
	
	'項目表示
	if Not(afGetData()) then
		exit sub
	end if
	call asMakeHTML
	
end sub

function afGetData()
'************************************************************************
'*  関数名　　: afGetData
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/10/04 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql
Dim xWhere
Dim xTemp

	afGetData=false
	
	xSql = "SELECT 検索条件1,検索区分1"
	xSql = xSql & ",検索条件2,検索区分2"
	xSql = xSql & ",検索条件3,検索区分3"
	xSql = xSql & ",検索条件4,検索区分4"
	xSql = xSql & ",検索条件5,検索区分5"
	xSql = xSql & ",検索条件6,検索区分6"
	xSql = xSql & ",配送区分,DLFile名"
	xSql = xSql & " FROM M_MDBﾀﾞｳﾝﾛｰﾄﾞ業務"
	xSql = xSql & " WHERE 業務ID=" & aplngGyomuId
	
	select case cfMkArraySearchData(xSql,xTemp,apstrTbl,false)
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(1)
		exit function
	end select

	afGetData=true

end function

sub asMakeHTML
'************************************************************************
'*  関数名　　: asMakeHTML
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/10/04 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xCol

%>
<body onunload="ajWindowClose();">

<center>
	<form action="download.asp" method="POST" name="frmDL" onsubmit="return false" target="StatusWin">
	<!--検索条件-->
	<table ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr height="20px">
		<td align="center" bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2" nowrap>
			<font color="white">検索条件</font></td></tr>
<%	for xCol=0 to ubound(apstrTbl) step 2
		if cint(apstrTbl(xCol+1,0))=0 then exit for
%>
	<tr height="22px">
		<td align="left" bgcolor="<% = MASTER_TABLE_TITLE %>" nowrap width="100px">
			<font color="white"><%=apstrTbl(xCol,0)%></font></td>
		<td align="left" bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap width="200px">
<%
		select case cint(apstrTbl(xCol+1,0))
		case 1,2,3
			call asCreateDateHtml(apstrTbl(xCol+1,0))
		case 4
			if Not(afCreateTenpoHtml()) then exit sub			
		case 5
			if Not(afCreateShiireHtml()) then exit sub
		end select
%>
			</td></tr>
<%	next	%>
	<tr height="22px">
		<td align="left" bgcolor="<% = MASTER_TABLE_TITLE %>" nowrap width="100px">
			<font color="white">ファイル名称</font></td>
		<td align="left" bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap width="200px">
			<input type="text" name="txtFileNm" value="<%=apstrTbl(13,0)%>"></td></tr>
	</table>
	<br>
		<input type="button" name="btnDL" value="ダウンロード" style="width:100px" onclick="ajSubmit();">
		<input type="hidden" name="hidId" value="<%=aplngGyomuId%>">
	
	</form>
</center>
	
</body>
</html>
<%
end sub
%>


<%
Sub asCreateDateHtml(xFlg)
'************************************************************************
'*  関数名　　: asCreateDateHtml
'*  版数　　　: 001
'*  機能概要　: 日付のSQL作成
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/03/16 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xRow
Dim xYearNow
Dim xMonthNow
Dim xDayNow
Dim xSelected

	xYearNow=DatePart("yyyy",now)
	xMonthNow=DatePart("m",now)
	xDayNow=DatePart("d",now)

%>
	<select name="selYear" size="1" style="width:60px">
<%	for xRow=xYearNow-1 to xYearNow+1	%>
		<option value="<%=xRow%>"
<%		if clng(xRow)=clng(xYearNow) then Response.Write "selected"	%>
		><%=xRow%></option>
<%	next	%>
	</select>年
	<select name="selMonth" size="1" style="width:40px">
<%	for xRow=1 to 12	
		if cint(xRow)=cint(xMonthNow) then 
			xSelected="selected"
		else
			xSelected=""	
		end if
%>		<option value="<%=cfZerofmt(xRow,2)%>" <%=xSelected%>><%=xRow%></option>
<%	next	%>
	</select>月
	
<%	if cint(xFlg)=1 then	%>
		<select name="selDay" size="1" style="width:40px">
	<%	for xRow=1 to 31	
			if cint(xRow)=cint(xDayNow) then 
				xSelected="selected"
			else
				xSelected=""	
			end if
	%>		<option value="<%=cfZerofmt(xRow,2)%>" <%=xSelected%>><%=xRow%></option>
	<%	next	%>
		</select>日
<%
	end if
end sub
%>

<%
function afCreateTenpoHtml()
'************************************************************************
'*  関数名　　: afCreateTenpoHtml
'*  版数　　　: 001
'*  機能概要　: 店舗選択のHTML作成
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/03/16 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xRow
Dim xSql
Dim xTemp
Dim xTenpo()

	afCreateTenpoHtml=false
	
	xSql = "SELECT 店舗CD,店舗名称 FROM M_店舗"
	xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd
	if cint(apintTenpoKbn)<>1 then
		xSql = xSql & "   AND 店舗CD=" & aplngTenpoCd
	end if
	if cint(apstrTbl(12,0))=1 then
		xSql = xSql & "   AND 店舗区分=2"
	end if

	select case cfMkArraySearchData(xSql,xTemp,xTenpo,false)
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(2)
		exit function
	end select


%>
	<select name="selTenpo" size="4" style="width:200px" multiple>
		<%call csMakeList(xTenpo,0,1,"NOSELECT",true,xTemp)%>
	</select>
<%
	
	afCreateTenpoHtml=true
	
end function
%>

<%
function afCreateShiireHtml()
'************************************************************************
'*  関数名　　: afCreateTenpoHtml
'*  版数　　　: 001
'*  機能概要　: 店舗選択のHTML作成
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/03/16 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xRow
Dim xSql
Dim xTemp
Dim xShiire()

	afCreateShiireHtml=false
	
	if cint(apintTenpoKbn)=1 then
		xSql = "SELECT 仕入先CD,仕入先略称 FROM M_企業仕入先"
		xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd
		xSql = xSql & " ORDER BY 仕入先CD"
	else
		xSql = "SELECT M_企業仕入先.仕入先CD,M_企業仕入先.仕入先略称 FROM M_企業仕入先"
		xSql = xSql & " INNER JOIN M_店舗仕入先選択"
		xSql = xSql & "    ON M_企業仕入先.企業CD=M_店舗仕入先選択.企業CD"
		xSql = xSql & "   AND M_企業仕入先.仕入先CD=M_店舗仕入先選択.仕入先CD"
		xSql = xSql & " WHERE M_店舗仕入先選択.企業CD=" & aplngKigyoCd
		xSql = xSql & "   AND M_店舗仕入先選択.店舗CD=" & aplngTenpoCd
		xSql = xSql & " ORDER BY 仕入先CD"
	end if

	select case cfMkArraySearchData(xSql,xTemp,xShiire,false)
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(3)
		exit function
	end select

%>
	<select name="selShiire" size="4" style="width:200px" multiple>
		<%call csMakeList(xShiire,0,1,"NOSELECT",true,xTemp)%>
	</select>
<%
	
	afCreateShiireHtml=true
	
end function
%>

<%
Sub asErrorHTML(pErr)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/09/29 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = pErr %>";
	}
	//-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>
