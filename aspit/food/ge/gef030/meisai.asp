<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　    : 2001/12/27 Ver 001 版数を001とする  by 山村
'*                : 2007/02/20 Rev7.2.23 新勤怠対応 by 安倍
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%=GE_STYLESHEET%>">
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();

function asSetDate(apCtl,apSetCtl)
{
	apSetCtl.value = apCtl[0].value + '/' + apCtl[1].value + '/' + apCtl[2].value 
}
//曜日名表示
function afGetYoubi(apbln)
{
	if (apbln==2){
		afSYoubi();
		afLYoubi();}
	else{
		if (apbln==0){
			afSYoubi();}
		else{
			afLYoubi();}}
}
function afSYoubi()
{
	<% csGetDayname "frmCreate.selStartDay[0]","frmCreate.selStartDay[1]","frmCreate.selStartDay[2]","idselStartDay" %>
}
function afLYoubi()
{
	<% csGetDayname "frmCreate.selLastDay[0]","frmCreate.selLastDay[1]","frmCreate.selLastDay[2]","idselLastDay" %>
}
function afChkDate()
{
	if (csFuncChkDate(frmCreate.selStartDay[0],frmCreate.selStartDay[1],frmCreate.selStartDay[2])==false){
		frmCreate.selStartDay[0].focus();
		return false}
	if (csFuncChkDate(frmCreate.selLastDay[0],frmCreate.selLastDay[1],frmCreate.selLastDay[2])==false){
		frmCreate.selLastDay[0].focus();
		return false}
	if (frmCreate.hidselStartDay.value>frmCreate.hidselLastDay.value){
		alert("日付範囲が誤ってます")
		frmCreate.selStartDay[0].focus();
		return false}
	return true;
}
<%
	call csFuncChkDate
%>
//-->
</script>

</head>

<%
	Dim agstrDataTbl()		'データ保存配列
	Dim agintDataCnt		'検索結果データ件数
	Dim agPhase				'フェイズフラグ
	Dim aglngKigyoCd		'企業CD
	Dim aglngTenpoCd		'店舗CD
	Dim agZenkaiDate		'前回作成日付
	Dim agZenkaiFrom		'前回作成FROM
	Dim agZenkaiTo			'前回作成To
	Dim agintError			'エラーコード
	Dim agZenkaiResult		'前回実行結果
	Dim agZenkaiBusyo		'前回実行最終部署
	Dim agZenkaiLast		'前回実行最終日付
	
	'メイン
	call asMain

sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	aglngKigyoCd = Session("wk_ComCD")	'企業CD
	aglngTenpoCd = Request("selTenpo")	'店舗CD
	
	select case Request("hidPhase")
	case "1"
	'登録
		call asCreateData	
	case else
	'初期表示
		call afGetData
	end select

End sub

%>

<%
Sub afGetData()
'************************************************************************
'*  関数名　　: afGetData() 
'*  版数　　　: 001
'*  機能概要　: データ取得
'*  引数　　　: 無
'*  戻り値　　: 無
'*  備考　　　:
'*  更新履歴　: 2001/12/27 Ver 001 版数を001とする  by 山村
'*            : 2007/02/20 Rev7.2.23 ﾛｸﾞ出力追加 by 安倍
'************************************************************************
	Dim xStr

	xStr = "SELECT 作成対象日付From, 作成対象日付To, 更新日付, 実行年月日, 実行部署CD, 実行結果 "
	xStr = xStr & " FROM E_人員配置監視F WHERE 企業CD = " & aglngKigyoCd
	xStr = xStr & " AND 店舗CD = " & aglngTenpoCd

	Select Case cfMkArraySearchData(xStr,agintDataCnt,agstrDataTbl,True)
		Case SQL_SUCCESS 
			agZenkaiDate = agstrDataTbl(2,0)
			agZenkaiFrom = agstrDataTbl(0,0)
			agZenkaiTo = agstrDataTbl(1,0)
			agZenkaiResult = agstrDataTbl(5,0)
			agZenkaiBusyo = agstrDataTbl(4,0)
			agZenkaiLast = agstrDataTbl(3,0)
		Case SQL_DATA_NONE
			agintError = 2
			agZenkaiDate = "未実行"
			agZenkaiFrom = ""
			agZenkaiTo = ""
			agZenkaiResult = 0
			agZenkaiBusyo = 0
			agZenkaiLast = ""
		Case Else
			Call csOutputLogTxt(Err.number, "afGetData(meisai.asp):" & Err.Description & ":" & xStr, "Error", "gef030")
			Call asDisplayMsg(99)
			Exit Sub
	End Select
	
	If CInt(agZenkaiResult) = 1 Then
		Call asWaitHTML
	Else
		Call asMakeHTML
	End If

	Exit Sub
End Sub
%>

<%
sub asMakeHTML()
'************************************************************************
'*  関数名　　: asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無
'*  戻り値　　: 無
'*  備考　　　:
'*  更新履歴　: 2002/01/07 Ver 001 版数を001とする  by 山村
'************************************************************************
	Dim apstrMaxDate
	Dim apstrMinDate
	Dim apintSpanDate
	Dim apIdx
	Dim apIdx2
	Dim TempDate
	Dim xTempStr

%>
<body onload="afGetYoubi(2);parent.fraCommand.asDisable(false);">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" width="100%" height="100%">
	<tr><td valign="center">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" width="100%">
		<tr>
			<td NOWRAP align="center" width="100%">
				<table BORDER="1" CELLSPACING="1" CELLPADDING="1" width="580px">
				<form action="meisai.asp" method="POST" name="frmCreate" target="fraMeisai">
				<tr align="center" height="23px">
					<td NOWRAP align="center" bgcolor="<% = GE_TABLE_TITLE %>" colspan=2>
						<font color="white">人　員　配　置</font></td></tr>	
				<tr align="center">
					<td NOWRAP align="left" width="100px" bgcolor="<% = GE_TABLE_TITLE %>">
						<font color="white">作成対象日付</font></td>		
					<td NOWRAP align="left" bgcolor="<% = GE_TABLE_FIELD %>">
<%			call asSetDate("selStartDay",0)	%>&nbsp;&nbsp;～&nbsp;&nbsp;　
<%			call asSetDate("selLastDay",1)	%>
					</td></tr>
				<tr align="center">
					<td NOWRAP bgcolor="<% = GE_TABLE_FIELD %>" colspan="2">
						<input type="button" style="WIDTH:100px" value="人員配置" name="btnCreate"
						 onclick="if(afChkDate()){frmCreate.submit();}">
						<input type="hidden" name="hidPhase" value="1">
						<input type="hidden" name="selTenpo" value="<%=aglngTenpoCd%>"></td></tr>
						<input type="hidden" name="hidSysDate" value="<%=Format(now,"yyyy/mm/dd")%>">
				</form>
				</table></p></td></tr>
		<tr>
			<td NOWRAP align="center" width="100%">
				<table BORDER="1" CELLSPACING="1" CELLPADDING="1" width="580px">
				<tr align="center" height="23px">
					<td NOWRAP align="center" bgcolor="<% = GE_TABLE_TITLE %>" colspan=2>
						<font color="white">前回作成データ</font></td></tr>	
				<tr align="center" height="23px">
					<td NOWRAP align="left" width="105px" bgcolor="<% = GE_TABLE_TITLE %>">
						<font color="white">前回作成日時</font></td>
<%	if cint(agintError)<>2 then	%>
					<td NOWRAP align="left" bgcolor="<% = GE_TABLE_FIELD %>">
						&nbsp;<%=Format(agZenkaiDate,"yyyy年mm月dd日")%>&nbsp;(<%=WeekDayName(WeekDay(agZenkaiDate),true)%>)&nbsp;<%=Format(agZenkaiDate,"hh時nn分ss秒")%></td></tr>
				<tr align="center" height="23px">
					<td NOWRAP align="left" bgcolor="<% = GE_TABLE_TITLE %>">
						<font color="white">前回作成対象日付</font></td>
					<td NOWRAP align="left" bgcolor="<% = GE_TABLE_FIELD %>">
						&nbsp;<%=Format(agZenkaiFrom,"yyyy年mm月dd日")%>&nbsp;(<%=WeekDayName(WeekDay(agZenkaiFrom),true)%>)&nbsp;&nbsp;～
						&nbsp;&nbsp;<%=Format(agZenkaiTo,"yyyy年mm月dd日")%>&nbsp;(<%=WeekDayName(WeekDay(agZenkaiTo),true)%>)</td></tr>
<%	else	%>
					<td NOWRAP align="left" bgcolor="<% = GE_TABLE_FIELD %>">
						&nbsp;<%=agZenkaiDate%>&nbsp;</td></tr>
<%	end if	%>
<%	if cint(agZenkaiResult)<>0 then	
		select case cint(agZenkaiResult)
		case 99
			xTempStr = "サーバーが混雑していた為作成できませんでした"
		case 2
			xTempStr = "データ不足のため作成できませんでした"
		end select	%>
				<tr align="center" height="23px">
					<td NOWRAP align="left" bgcolor="<% = GE_TABLE_TITLE %>">
						<font color="white">前回作成結果</font></td>		
					<td NOWRAP align="left" bgcolor="<% = GE_TABLE_FIELD %>">
	<%	if cint(agZenkaiResult)=99 and agZenkaiLast <> "" then	%>
						<font color="red">サーバーが混雑していた為&nbsp;『<%=Format(agZenkaiLast,"yyyy年mm月dd日")%>&nbsp;(<%=WeekDayName(WeekDay(agZenkaiLast),true)%>)』&nbsp;作成中に処理が中断しました</font>	
	<%	else	%>
						<font color="red"><%=xTempStr%></font>
	<%	end if	%>
<%	end if	%>
			</td></tr></table></td></tr>
		</table></td></tr></table>
</body>
</html>

<%
end sub
%>

<%
Sub asSetDate(apstrCtlNm,apMonth)
'************************************************************************
'*  関数名　　: asSetDate() 
'*  版数　　　: 001
'*  機能概要　: 日付セット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/07 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrYear_Now       '現在の年
Dim apstrMonth_Now      '現在の月
Dim apstrDay_Now        '現在の日
Dim apintIndx			'ｶｳﾝﾀ
	
	apstrYear_Now = cint(DatePart("yyyy",DateAdd("d",-apMonth,DateAdd("m",apMonth,now))))
	apstrMonth_Now = cint(DatePart("m",DateAdd("d",-apMonth,DateAdd("m",apMonth,now))))
	apstrDay_Now = cint(DatePart("d",DateAdd("d",-apMonth,DateAdd("m",apMonth,now))))
%>	
	<!--年セット-->
		<select size="1" id="Year" name="<%=apstrCtlNm%>" style="HEIGHT: 22px; WIDTH: 55px" 
			onchange="asSetDate(<%=apstrCtlNm%>,hid<%=apstrCtlNm%>);afGetYoubi(<%=apMonth%>);">
<%		for apintIndx = apstrYear_Now to apstrYear_Now + 1
			if apintIndx = apstrYear_Now then 
%>			    <option selected value=<%=apintIndx%>><%=apintIndx%></option>
<%			else %>        
		        <option value=<%=apintIndx%>><%=apintIndx%></option>
<%			end if
		next %>
		</select>年
	<!--月セット-->
		<select size="1" id="Month" name="<%=apstrCtlNm%>" style="HEIGHT: 22px; WIDTH: 40px" 
			onchange="asSetDate(<%=apstrCtlNm%>,hid<%=apstrCtlNm%>);afGetYoubi(<%=apMonth%>);">
<%		for apintIndx = 1 to 12
			if apintIndx = apstrMonth_Now then 
%>			    <option selected value=<%=cfZeroFmt(apintIndx,2)%>><%=apintIndx%></option>
<%			else %>        
		        <option value=<%=cfZeroFmt(apintIndx,2)%>><%=apintIndx%></option>
<%			end if
		next %>
		</select>月
	<!--日セット-->
		<select size="1" id="Day" name="<%=apstrCtlNm%>" style="HEIGHT: 22px; WIDTH: 40px"
			onchange="asSetDate(<%=apstrCtlNm%>,hid<%=apstrCtlNm%>);afGetYoubi(<%=apMonth%>);">	
<%		for apintIndx = 1 to 31
			if apintIndx = apstrDay_Now then 
%>			    <option selected value=<%=cfZeroFmt(apintIndx,2)%>><%=apintIndx%></option>
<%			else %>        
		        <option value=<%=cfZeroFmt(apintIndx,2)%>><%=apintIndx%></option>
<%			end if
		next %>
		</select>日
		<font id="id<%=apstrCtlNm%>"></font>
		<input type="hidden" name="hid<%=apstrCtlNm%>" value="<%=Format(DateAdd("d",-1*apMonth,DateAdd("m",apMonth,now)),"yyyy/mm/dd")%>">
<%
end sub
%>

<%
sub asCreateData()
'************************************************************************
'*  関数名　　: asCreateData() 
'*  版数　　　: 001
'*  機能概要　: データ作成
'*  引数　　　: 無
'*  戻り値　　: 無
'*  備考　　　:
'*  更新履歴　: 2002/01/07 Ver 001 版数を001とする  by 山村
'*            : 2007/02/21 Rev7.2.23 新勤怠対応(ストアド処理部をEXEに移動) by 安倍
'************************************************************************
	Dim apstrCommand		'引数
	Dim wshShell			'オブジェクト
	Dim xSql
	Dim agstrDateTime

On Error Resume Next
	'DB接続
	Call cfConnectDatabase

	' E_人員配置監視Fに処理開始を設定
	xSql = "delete from E_人員配置監視F "
	xSql = xSql & " where 企業CD = " & aglngKigyoCd
	xSql = xSql & " and 店舗CD = " & aglngTenpoCd
	objConn.Execute xSql
	If Err <> 0 Then
		Call csOutputLogTxt(Err.number, "asCreateData(meisai.asp):" & Err.Description & ":" & xSql, "Error", "gef030")
		Call asDisplayMsg(99)
		Exit Sub
	End If

	agstrDateTime = Format(now, "yyyy/mm/dd") & " " & Format(now, "hh:nn:ss")
	xSql = "insert into E_人員配置監視F ("
	xSql = xSql & " 企業CD, 店舗CD "
	xSql = xSql & ", 作成対象日付From, 作成対象日付To "
	xSql = xSql & ", 実行結果, ﾕｰｻﾞID, 更新日付 "
	xSql = xSql & ") values ("
	xSql = xSql & aglngKigyoCd & ", " & aglngTenpoCd
	xSql = xSql & ", '" & Request("hidselStartDay") & "', '" & Request("hidselLastDay") & "' "
	xSql = xSql & ", 1, '" & Session("LogonID") & "', '" & agstrDateTime & "') "
	objConn.Execute xSql
	If Err <> 0 Then
		Call csOutputLogTxt(Err.number, "asCreateData(meisai.asp):" & Err.Description & ":" & xSql, "Error", "gef030")
		Call asDisplayMsg(99)
		Exit Sub
	End If

	Call afGetData

	' EXE引数文字列を作成
	apstrCommand = CStr(ASPIT_TYPE)
	apstrCommand = apstrCommand & Right("00000000" & CStr(aglngKigyoCd), 8)
	apstrCommand = apstrCommand & Right("0000" & CStr(aglngTenpoCd), 4)
	apstrCommand = apstrCommand & CStr(Request("hidselStartDay"))
	apstrCommand = apstrCommand & CStr(Request("hidselLastDay"))
	apstrCommand = apstrCommand & Right("        " & CStr(Session("LogonID")), 8)

	Set wshShell = Server.CreateObject("WScript.Shell")
	wshShell.Run SERVER_EXEPATH & "gep040.exe " & apstrCommand
	Set wshShell = Nothing

	Exit Sub
end sub
%>

<%
sub asWaitHTML()
'************************************************************************
'*  関数名　　: asWaitHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無
'*  戻り値　　: 無
'*  備考　　　:
'*  更新履歴　: 2002/01/11 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrMaxDate
Dim apstrMinDate
Dim apintSpanDate
Dim apIdx
Dim apIdx2
Dim TempDate

%>
<META HTTP-EQUIV="Refresh" CONTENT="10;URL=meisai.asp?hidPhase=2&selTenpo=<%=aglngTenpoCd%>&hidselStartDay=<%=agZenkaiFrom%>&hidselLastDay=<%=agZenkaiTo%>">
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center" width="100%">
			<font color="red">※10秒おきに更新されます</font><br>
			対象期間：<%=Format(agZenkaiFrom,"yyyy年mm月dd日")%>&nbsp;(<%=WeekDayName(WeekDay(agZenkaiFrom),true)%>)　～　<%=Format(agZenkaiTo,"yyyy年mm月dd日")%>&nbsp;(<%=WeekDayName(WeekDay(agZenkaiTo),true)%>)
			<table BORDER="1" CELLSPACING="1" CELLPADDING="1" width="500px">
			<tr align="center" height="23px">
				<td NOWRAP align="left" width="100%" bgcolor="<% = GE_TABLE_FIELD %>">
<%	if cstr(agZenkaiBusyo)="0" then	%>
				<marquee><font color="blue">人員配置準備中</font></marquee>
<%  else	%>
				<marquee><font color="blue">部署コード:<%=agZenkaiBusyo%> 日付:<%=agZenkaiLast%> 実行中</font></marquee>
<%	end if	%>
			</td></tr></table>
		</td></tr>
	</table>
</body>
	
</html>

<%	
end sub
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/27 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 99
		apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
	
	%>
	<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong><%=apstrMsg%></strong></font>
				</center></td></tr>
		</table>
	</body>
	
	</html>
	<% 

End sub
%>
