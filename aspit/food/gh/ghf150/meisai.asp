<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2003/06/10 Ver 001 版数を001とする  by 山村
'************************************************************************

Dim apstrTblData()		'検索結果
Dim apintDataCnt		'データ件数
Dim aplngKigyoCd		'企業CD
Dim apintPhase			'フェーズ					
Dim apstrTime			'作成日時					
	
	'メイン
	call Main
	
sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	aplngKigyoCd = Request("hidKigyoCd")	'企業CD
	apintPhase = Request("hidPhase")		'ﾌｪｰｽﾞ
	apstrTime = Request("hidTime")			'作成日時
	if apstrTime = "" then
		apstrTime = Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	end if

	select Case apintPhase
	Case 1
	'締処理の実行
		call asShime()
	Case 2
	'処理中表示
		call asGetWork()
	Case else
	'仕入先情報表示
		call asGetData()
	End select
	
End sub
%>

<%
Sub asGetData()
'************************************************************************
'*  関数名　　: asDispShiire() 
'*  版数　　　: 001
'*  機能概要　: M_企業仕入先表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/06/10 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xResult	'検索結果
Dim xSql	'SQL

	'M_企業仕入先
	xSql = "SELECT M_企業仕入先.仕入先CD,M_企業仕入先.仕入先略称,IsNull(TBL_発注.CNT,0) " & _
	       "FROM M_企業仕入先 " & _
	       "LEFT JOIN (SELECT 企業CD,仕入先CD,COUNT(企業CD) AS CNT FROM H_発注F " & _
	       "WHERE 発注数量<>0 AND 発注締ﾌﾗｸﾞ=0 GROUP BY 企業CD,仕入先CD) TBL_発注 " & _
	       "ON  M_企業仕入先.企業CD=TBL_発注.企業CD " & _
	       "AND M_企業仕入先.仕入先CD=TBL_発注.仕入先CD WHERE M_企業仕入先.企業CD = " & aplngKigyoCd & " " & _
	       "ORDER BY M_企業仕入先.仕入先CD "

	xResult = cfMkArraySearchData(xSql,apintDataCnt,apstrTblData,True)
	select case xResult
	case SQL_SUCCESS
		'新規登録
		call asDispHTML
	case else 
		'明細表示
		call asDispError(xResult)
	end select

End sub
%>


<%
Sub asDispHTML()
'************************************************************************
'*  関数名　　: asDispHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/06/10 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xIdx		'ｲﾝﾃﾞｯｸｽ
Dim xDisable	'ｺﾝﾄﾛｰﾙ制御変数

%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">

<body>
		
	<form action="meisai.asp" method="post" name="frmShime" target="_self" onsubmit="return false">
	<table align="center" border="1" cellPadding="0" cellSpacing="1" width="450px">
	<tr height="18px" bgcolor="<% = ORDER_TABLE_TITLE %>">
		<td width = "70px" align="center"><font color="white">仕入先CD</font></td>
		<td width = "270px" align="center"><font color="white">仕入先略称</font></td>
		<td width = "70px" align="center"><font color="white">未発注量</font></td>
		<td width = "40px" align="center"><font color="white">締対象</font></td>
<%
	for xIdx=0 to apintDataCnt - 1
		if apstrTblData(2,xIdx)="0" then
			xDisable = "disabled"
		else
			xDisable = ""
		end if
%>
	<tr height="15px" bgcolor="<% = ORDER_TABLE_FIELD %>">
		<td align="right"><%=apstrTblData(0,xIdx)%></td>
		<td align="left">&nbsp;<%=apstrTblData(1,xIdx)%></td>
		<td align="right"><%=apstrTblData(2,xIdx)%></td>
		<td align="center">
			<input type="checkbox" name="chkShime" value="<%=apstrTblData(0,xIdx)%>" <%=xDisable%>></td></tr>
<%
	next
%>
	</table>
	<p>
	<table align="center" border="0" cellPadding="0" cellSpacing="2" width="370px" HEIGHT="26px">
	<tr>
		<td align="center">
			<input type="submit" value="締処理" name="btnSubmit" style="HEIGHT: 25px; WIDTH: 110px" onclick="submit();"></td>
		<td align="center">
			<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" ></td></tr>
	</table>
		<input type="hidden" name="hidPhase" value="1">
		<input type="hidden" name="hidKigyoCd" value=<%=aplngKigyoCd%>>
	</form>

</body>
</html>

<%
end sub
%>

<%
Sub asShime()
'************************************************************************
'*  関数名　　: asShime
'*  版数　　　: 001
'*  機能概要　: 締処理の実行
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/06/11 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xShiireCd
Dim xIdx
Dim xSql
Dim xCmd
Dim wshShell		'オブジェクト

'On Error Resume Next

	xShiireCd = split(Request("chkShime"),",")

	'DB接続
	if not(cfConnectDatabase) then
		call asDispError(99)
		exit Sub
	end if
	
	for xIdx=0 to ubound(xShiireCd)
		'SQL発行
		xSql = "INSERT INTO WH_DEMO発注締F (SESSIONID,作成日時,企業CD,仕入先CD,処理ﾌﾗｸﾞ) " & _
		       "VALUES ('" & Session.SessionID & "','" & apstrTime & "'," & aplngKigyoCd & "," & xShiireCd(xIdx) & ",0)"
		objConn.execute xSql
		
		if err<>0 then
			call asDispError(99)
			call cfCloseDatabase
			exit sub
		end if
		
	next
	
	call cfCloseDatabase

	xCmd = cstr(ASPIT_TYPE)
	xCmd = xCmd & RIGHT("                    " & cstr(Session.SessionID),20)
	xCmd = xCmd & apstrTime 
	xCmd = xCmd & RIGHT("00000000" & cstr(aplngKigyoCd),8)

	Set wshShell = Server.CreateObject("WScript.Shell")

	wshShell.Run SERVER_EXEPATH & "ghp140.exe " & xCmd

	Set wshShell=Nothing
	
	call asGetWork
	
end sub
%>

<%
Sub asGetWork()
'************************************************************************
'*  関数名　　: asGetWork() 
'*  版数　　　: 001
'*  機能概要　: wkデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/06/10 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xResult	'検索結果
Dim xSql	'SQL

	'M_企業仕入先
	xSql = "SELECT M_企業仕入先.仕入先CD,M_企業仕入先.仕入先略称,IsNull(TBL_発注.処理ﾌﾗｸﾞ,9),IsNull(TBL_処理済.CNT,0) " & _
	       "FROM M_企業仕入先 " & _
	       "LEFT JOIN (SELECT 企業CD,仕入先CD,処理ﾌﾗｸﾞ FROM WH_DEMO発注締F " & _
	       "WHERE SESSIONID = '" & Session.SessionID & "' AND 作成日時 = '" & apstrTime & "') TBL_発注 " & _
	       "ON  M_企業仕入先.企業CD=TBL_発注.企業CD " & _
	       "AND M_企業仕入先.仕入先CD=TBL_発注.仕入先CD " & _
	       "LEFT JOIN (SELECT 企業CD,COUNT(仕入先CD) AS CNT FROM WH_DEMO発注締F " & _
	       "WHERE SESSIONID = '" & Session.SessionID & "' AND 作成日時 = '" & apstrTime & "' AND 処理ﾌﾗｸﾞ<2 " & _
	       "GROUP BY 企業CD) TBL_処理済 " & _
	       "ON  M_企業仕入先.企業CD=TBL_処理済.企業CD " & _
	       "WHERE M_企業仕入先.企業CD = " & aplngKigyoCd & " " & _
	       "ORDER BY M_企業仕入先.仕入先CD "

	xResult = cfMkArraySearchData(xSql,apintDataCnt,apstrTblData,True)
	select case xResult
	case SQL_SUCCESS
		'新規登録
		call asDispSyori
	case else 
		'明細表示
		call asDispError(xResult)
	end select

End sub
%>


<%
Sub asDispSyori()
'************************************************************************
'*  関数名　　: asDispSyori() 
'*  版数　　　: 001
'*  機能概要　: 明細表示時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/06/10 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xIdx		'ｲﾝﾃﾞｯｸｽ
Dim xHTML		'Cell表示変数
Dim xBgColor	'Cellｶﾗｰ
Dim xMeta		'META
Dim xMsg		'Msg

	if cint(apstrTblData(3,xIdx))>0 then
		xMeta = "<META HTTP-EQUIV=refresh CONTENT='10;URL=meisai.asp?hidPhase=2&hidKigyoCd=" & aplngKigyoCd & "&hidtime=" & apstrTime & "'>"
		xMsg = "１０秒おきに画面は更新されます"
	else
		xMeta = "<meta HTTP-EQUIV=Content-Type Content=text/html; charset=x-sjis>"
		xMsg = ""
	end if
%>
<html>
<head>
<%=xMeta%>
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">

<body>
	<form action="meisai.asp" method="post" name="frmShime" target="_self" onsubmit="return false">
	<center><font color=blue><b><%=xMsg%></b></font></center>
	<table align="center" border="1" cellPadding="0" cellSpacing="1" width="450px">
	<tr height="18px" bgcolor="<% = ORDER_TABLE_TITLE %>">
		<td width = "70px" align="center"><font color="white">仕入先CD</font></td>
		<td width = "270px" align="center"><font color="white">仕入先略称</font></td>
		<td width = "110px" align="center"><font color="white">締状況</font></td>
<%	
	for xIdx=0 to apintDataCnt - 1
		select case apstrTblData(2,xIdx)
		case "9" 
			xBgColor = "DarkGray"
			xHTML = "<td align='center'>&nbsp;</td>"
		case "0"
			xBgColor = ORDER_TABLE_FIELD
			xHTML = "<td align='center'>処理待ち</td>"
		case "1"
			xBgColor = "LightBlue"
			xHTML = "<td align='center'><marquee>処理中</marquee></td>"
		case "2"
			xBgColor = ORDER_TABLE_FIELD
			xHTML = "<td align='center'><font color='blue'>処理済</font></td>"
		case "3"
			xBgColor = ORDER_TABLE_FIELD
			xHTML = "<td align='center'><font color='red'>失敗</font></td>"
		end select
%>
	<tr height="20px" bgcolor="<% = xBgColor %>">
		<td align="right"><%=apstrTblData(0,xIdx)%></td>
		<td align="left">&nbsp;<%=apstrTblData(1,xIdx)%></td>
		<%=xHTML%></tr>
<%
	next
%>
	</table>
	</form>

</body>
</html>

<%
end sub
%>

<%
Sub asDispError(pErrCd)
'************************************************************************
'*  関数名　　: asDispError(pErrCd)
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: pErrCd:エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/06/11 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xMsg

	select case pErrCd
	case SQL_DATA_NONE
		xMsg = "対象となる仕入先がありません"
	case else
		xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
	
'HTML作成
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">

<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr>
		<td NOWRAP align="center">
		<font color="red"><b><%= xMsg %></b></font></td></tr>
	</table>

</body>
</html>
<%	
end sub
%>

