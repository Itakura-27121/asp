<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<%
'************************************************************************
'*  ﾌｧｲﾙ名		: kesaku.asp
'*  版数			: 001
'*  機能概要		: 検索画面を表示
'*  備考			:
'*  更新履歴　　	: 2010/03/16 Ver 001 版数を001とする  by 田中
'*  　　　　		: 2011/08/19 Rev 11.8.19 新売上管理対応  by 橋本
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">
<script Language="JavaScript">
<!--
	//ﾌﾞﾗｳｻﾞの戻るﾎﾞﾀﾝを無効化
	history.forward();
//-->
</script>
</head>

<%
Dim aplngKigyoCd			'企業CD(ﾛｸﾞｲﾝ)
Dim aplngTenpoCd			'店舗CD(ﾛｸﾞｲﾝ)
Dim apintKbn				'店舗区分
Dim apstrTenpoTbl()			'店舗データ
Dim apintTenpoCnt			'店舗データ件数
Dim apstrDefDay				'初期表示日付
Dim apstrSvrUserId			'SVRﾕｰｻﾞID(ﾛｸﾞｵﾝﾕｰｻﾞID)
Dim apAllTenpoCd

	call asMain()

%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　　	: 2010/03/16 Ver 001 版数を001とする  by 田中
'************************************************************************
	
	aplngKigyoCd = Session("wk_ComCD")
	aplngTenpoCd = Session("wk_BrcCD")
	apintKbn = Session("wk_ComType")
	apstrSvrUserId = Session("LogonId")

	'DB接続
	if Not(cfConnectDatabase) then
		call asErrorHTML(99)
		exit sub
	end if
	
	'検索条件の日付ﾃﾞｰﾀ取得
	if Not(afGetKigyoM) then exit sub
	
	'if cint(apintKbn)=3 then
		'検索条件の店舗ﾃﾞｰﾀ取得(本部起動時のみ)
		if Not(afGetTenpo) then exit sub
	'end if
	
	call asMakeMonth

	'HTML作成
	call asMakeHTML
	
End Sub
%>

<%
function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　　	: 2010/03/16 Ver 001 版数を001とする  by 田中
'************************************************************************
Dim xSql		'SQL文
Dim xIdx
	afGetTenpo = false

	'店舗配列取得
	Select Case cfGetTenpoSVR(aplngKigyoCd, apstrSvrUserId, apstrDefDay, 0, apintTenpoCnt, apstrTenpoTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetTenpoM(kensaku.asp):" & err.Description, "Error","tar543")
			call asErrorHTML(SQL_NG)
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			call asErrorHTML(2)
			Exit Function
	End Select
	'全抽出企業CD+店舗CD格納
	apAllTenpoCd = ""
	For xIdx = 0 To apintTenpoCnt-1
		If apAllTenpoCd <> "" Then
			apAllTenpoCd = apAllTenpoCd & ","
		End If
		apAllTenpoCd = apAllTenpoCd & CStr(apstrTenpoTbl(0,xIdx))
	Next
	afGetTenpo = true

End function
%>

<%
function afGetKigyoM()
'************************************************************************
'*  関数名　　: function afGetKigyoM() 
'*  版数　　　: 001
'*  機能概要　: 企業マスタ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　　	: 2010/03/16 Ver 001 版数を001とする  by 田中
'************************************************************************
Dim xSql			'SQL文字列
Dim xSysDate		'SYSTEM日付
Dim xAryTemp()		'決算ﾃﾞｰﾀ
Dim xTemp
Dim xCnt
Dim xCol

	afGetKigyoM=false
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	xSysDate=Format(now,"yyyy/mm/dd")
	if cint(apintKbn) = 3 then
		xTemp="店舗"
	end if
		
	'決算月・決算日を抽出
	xSql = "SELECT " & xTemp & "売上初期日付" 
	xSql = xSql & " FROM M_企業修正 " 
	xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd 

	Select Case cfMkArraySearchData(xSql,xCnt,xAryTemp,false)
	case SQL_NG
		call asErrorHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		call asErrorHTML(1)
		exit function
	case SQL_SUCCESS
	end select
		
	'初期表示日付を算出
	if xAryTemp(0,0)="" or isNull(xAryTemp(0,0)) then
		xTemp = 0
	else
		xTemp = xAryTemp(0,0)
	end if
	apstrDefDay = Format(DateAdd("d",-1*cint(xTemp),xSysDate),"yyyy/mm/dd")

	afGetKigyoM = true

End function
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
'*  更新履歴　　	: 2010/03/16 Ver 001 版数を001とする  by 田中
'************************************************************************
Dim xIdx
Dim xDefYear
Dim xDefMonth
Dim xDefDay

	xDefYear=DatePart("yyyy",apstrDefDay)
	xDefMonth=DatePart("m",apstrDefDay)
	xDefDay=DatePart("d",apstrDefDay)
	
%>
<!--HTML本文開始-->
<body onload="afGetYoubiFrom();afGetYoubiTo();">

	
	<!--検索条件ヘッダ-->
	<table ALIGN="center" height="100%">
	<tr><td>
	<form action="crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraMeisai">

		<table ALIGN="center" WIDTH="380px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
		<tr height="45px">
			<td WIDTH="60px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">対象期間</font></td>
			<td WIDTH="240px" noWrap bgcolor="<% = SELL_TABLE_FIELD %>">
			<!--年セット-->
			<select size="1" name="TaisyoFrom_Year" style="HEIGHT: 22px; WIDTH: 55px" onchange="afGetYoubiFrom();">
<%			
			for xIdx = xDefYear-URIAGE_YEARRANGE to xDefYear
				if cint(xIdx) = cint(xDefYear) then %>
				    <option selected value=<%=xIdx%>><%=xIdx%></option>
<%				else %>        
			        <option value=<%=xIdx%>><%=xIdx%></option>
<%				end if
			next 
%>
			</select>年
		<!--月セット-->
			<select size="1" name="TaisyoFrom_Month" style="HEIGHT: 22px; WIDTH: 40px" onchange="afGetYoubiFrom();">>
<%
			for xIdx = 1 to  12
				if cint(xIdx) = cint(xDefMonth) then %>
				    <option selected value=<%=cfZeroFmt(xIdx,2)%>><%=xIdx%></option>
<%				else %>        
			        <option value=<%=cfZeroFmt(xIdx,2)%>><%=xIdx%></option>
<%				end if
			next 
%>
			</select>月			
		<!--日セット-->
			<select size="1" name="TaisyoFrom_Day" style="HEIGHT: 22px; WIDTH: 40px" onchange="afGetYoubiFrom();">>
<%
			for xIdx = 1 to  31
				if cint(xIdx) = cint(xDefDay) then  %>
				    <option selected value=<%=cfZeroFmt(xIdx,2)%>><%=xIdx%></option>
<%				else  %>        
			        <option value=<%=cfZeroFmt(xIdx,2)%>><%=xIdx%></option>
<%				end if
			next 
%>
			</select>日&nbsp;<font id="idYoubiF"></font>&nbsp;～<br>
			<!--年セット-->
			<select size="1" name="TaisyoTo_Year" style="HEIGHT: 22px; WIDTH: 55px" onchange="afGetYoubiTo();">
<%			
			for xIdx = xDefYear-URIAGE_YEARRANGE to xDefYear
				if cint(xIdx) = cint(xDefYear) then %>
				    <option selected value=<%=xIdx%>><%=xIdx%></option>
<%				else %>        
			        <option value=<%=xIdx%>><%=xIdx%></option>
<%				end if
			next 
%>
			</select>年
		<!--月セット-->
			<select size="1" name="TaisyoTo_Month" style="HEIGHT: 22px; WIDTH: 40px" onchange="afGetYoubiTo();">>
<%
			for xIdx = 1 to  12
				if cint(xIdx) = cint(xDefMonth) then %>
				    <option selected value=<%=cfZeroFmt(xIdx,2)%>><%=xIdx%></option>
<%				else %>        
			        <option value=<%=cfZeroFmt(xIdx,2)%>><%=xIdx%></option>
<%				end if
			next 
%>
			</select>月			
		<!--日セット-->
			<select size="1" name="TaisyoTo_Day" style="HEIGHT: 22px; WIDTH: 40px" onchange="afGetYoubiTo();">>
<%
			for xIdx = 1 to  31
				if cint(xIdx) = cint(xDefDay) then  %>
				    <option selected value=<%=cfZeroFmt(xIdx,2)%>><%=xIdx%></option>
<%				else  %>        
			        <option value=<%=cfZeroFmt(xIdx,2)%>><%=xIdx%></option>
<%				end if
			next 
%>
			</select>日&nbsp;<font id="idYoubiT"></font><br></td>
			<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>">
				<input type="button" value="入力リセット" style="WIDTH:100%" name="btnReset" onclick="reset();afGetYoubiFrom();afGetYoubiTo();"></td></tr>
			<tr height="24px">
				<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
					<font color="white">店舗名</font></td>
				<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
					<select name="selTenpo" style="WIDTH: 100%" multiple size="3">
<%
			call csMakeList(apstrTenpoTbl,0,1,"NOSELECT",true,apintTenpoCnt)
%>	
					</select></td></tr>
		<input type="hidden" name="hidAllTenpoCd" value="<% = apAllTenpoCd %>">
		</table>
	</form></td></tr>
	</table>

</body>
</html>
<%
End Sub
%>

<%
Sub asMakeMonth()
'************************************************************************
'*  関数名　　: Sub asMakeMonth() 
'*  版数　　　: 001
'*  機能概要　: 日付HTML作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　　	: 2010/03/16 Ver 001 版数を001とする  by 田中
'************************************************************************
%>
<script Language="JavaScript">
<!--

//曜日名表示
function afGetYoubiFrom()
{
	<% csGetDayname "document.frmKensaku.TaisyoFrom_Year", _
					"document.frmKensaku.TaisyoFrom_Month", _
					"document.frmKensaku.TaisyoFrom_Day","idYoubiF" %>
	return true;
}

function afGetYoubiTo()
{
	<% csGetDayname "document.frmKensaku.TaisyoTo_Year", _
					"document.frmKensaku.TaisyoTo_Month", _
					"document.frmKensaku.TaisyoTo_Day","idYoubiT" %>
	return true;
}

//対象期間チェック
function afTaisyobiChk()
{
	var apstrChkDate;
	var apstrYF;
	var apstrYT;
	var apstrDay;
	
	//対象年月日(From,To)妥当チェック
	<% csChkDate "frmKensaku.TaisyoFrom_Year", "frmKensaku.TaisyoFrom_Month", "frmKensaku.TaisyoFrom_Day" %>
	<% csChkDate "frmKensaku.TaisyoTo_Year", "frmKensaku.TaisyoTo_Month", "frmKensaku.TaisyoTo_Day" %>
				     
	//対象年月日(From,To)大小比較チェック
	<% csDatecompare "frmKensaku.TaisyoFrom_Year", "frmKensaku.TaisyoFrom_Month", "frmKensaku.TaisyoFrom_Day", _
					 "frmKensaku.TaisyoTo_Year","frmKensaku.TaisyoTo_Month","frmKensaku.TaisyoTo_Day" %>
		
	return true;

}


//-->
</script>
<%
end sub
%>

<%
Sub asErrorHTML(pErr)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　　	: 2010/03/16 Ver 001 版数を001とする  by 田中
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		//top.location.href = "error.asp?errorCd=<% = pErr %>";
		parent.location.href = "error.asp?errorCd=<% = pErr %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>
