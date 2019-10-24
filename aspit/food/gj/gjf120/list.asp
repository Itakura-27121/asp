<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->
<%
'************************************************************************
'*  ファイル名　　: list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 発注締状況表示
'*  備考　　　　　:
'*  更新履歴　　　: 2004/01/08 Ver 001 版数を001とする  by 山村
'*  更新履歴　　　: Rev 13.2.25 曜日区分の追加
'*  　　　　　　　:             URLの引数によりログイン無しで使用できるよう処理追加 by 神田
'*  更新履歴　　　: Rev 17.05.09 メニューを中継しないで遷移した場合の対応 by 石川
'************************************************************************
%>
<html>

<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">
</head>
<title>発注締ステータス</title>

<script Language="JavaScript">
<!--
	history.forward(); 
	
function ajOnload()
{
	parent.fraCommand.document.kensakuimg.disabled=false;
	parent.fraCommand.document.kensakuimg.src="../images/kensakukaishi.gif";	
}
//-->
</script>

<%
'定数宣言
Const P_CON_STATUS = 0
Const P_CON_TIME   = 1
Const P_CON_DENPYO = 2
Const P_CON_HAKKOU = 3
Const P_CON_COLMAX = 3
'変数宣言
Dim apstrErrorCode


	apstrErrorCode = "99"

	If cfConnectDatabase = False Then	'DB接続
		Call asErrorHTML()
	Else
		'メイン処理
		Call Main		
		Call cfCloseDatabase	'DB接続解除
	End If


Sub Main()

	If CStr(Session("WK_ComType")) = CON_ASPIT OR _
     (CStr(Session("ComType")) = CON_ASPIT AND CStr(Session("WK_ComType")) = "") Then
		'セッションチェック
		If Not cfSessionChk() Then Exit Sub
		'画面表示
		Call asAspitPop()
	Else
		If Session("Wk_ComCD") = "" Then
			Call asClose()
			Exit Sub
		End If
		Call asShiirePop()
	End If

End Sub
%>

<%
Function afGetShimeData_Aspit(ByVal vDate, ByRef rTempArray())
'************************************************************************
'*  関数名　　: Function afGetShimeData_Aspit()
'*  機能概要　: 発注締状況データを取得(管理者ログイン)
'*  引数　　　: vDate      : 日付
'*  　　　　　: vTempArray : 取得データ
'*  戻り値　　: True:正常 / False:異常
'*  備考　　　: 
'*  更新履歴　: Rev 13.2.25 既存処理を関数化 by 神田
'************************************************************************
Dim xTempTime
Dim xIdx
Dim xRow
Dim xSql
Dim xTemp()
Dim xCnt

	afGetShimeData_Aspit = False


	xSql = ""
	xSql = xSql & " SELECT 発注締日 "
	xSql = xSql & "      , 発注締時間 "
	xSql = xSql & "      , 開始時間 "
	xSql = xSql & "      , 終了時間 "
	xSql = xSql & "      , 発行行数 "
	xSql = xSql & "      , 伝票枚数 "
	xSql = xSql & "      , 経過時間 "
	xSql = xSql & "   FROM H_発注締監視F "
	xSql = xSql & "  WHERE 発注締日 = '" & vDate & "'"
	xSql = xSql & "  ORDER BY 発注締日 "
	xSql = xSql & "        , 発注締時間 "
	xSql = xSql & "        , 開始時間"
	Select Case cfMkArraySearchData(xSql, xCnt, xTemp, False)
	Case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetShimeData_Aspit(news.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		apstrErrorCode = "99"
		asErrorHTML()
		Exit Function
	End Select

	xTempTime = vDate & " 00:00"
	ReDim rTempArray(P_CON_COLMAX, 47)
	For xIdx = 0 To 47
		rTempArray(P_CON_STATUS, xIdx) = "未"
		rTempArray(P_CON_TIME,   xIdx) = "&nbsp;"
		rTempArray(P_CON_DENPYO, xIdx) = "&nbsp;"
		rTempArray(P_CON_HAKKOU, xIdx) = "&nbsp;"
		If xCnt > 0 Then
			For xRow = 0 To xCnt-1
				If xTemp(1,xRow) = Right(xTempTime,5) Then
					If xTemp(3,xRow) = "" Or IsNull(xTemp(3,xRow)) Then
						rTempArray(P_CON_STATUS, xIdx) = "処理中"
					Else
						rTempArray(P_CON_STATUS, xIdx) = "済"
						rTempArray(P_CON_TIME,   xIdx) = xTemp(6, xRow)
						rTempArray(P_CON_DENPYO, xIdx) = xTemp(5, xRow)
						rTempArray(P_CON_HAKKOU, xIdx) = xTemp(4, xRow)
					End If
					Exit For
				End If
			Next
		End If
		xTempTime = Format(DateAdd("n",30,xTempTime),"yyyy/mm/dd") & " " & Left(Format(DateAdd("n",30,xTempTime),"hh:nn:ss"), 5)
	Next


	afGetShimeData_Aspit = True

End Function
%>

<%
Sub asAspitPop()
'************************************************************************
'*  関数名　　: Sub asAspitPop()
'*  機能概要　: 発注締状況データを表示(管理者ログイン)
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 13.2.25 既存処理を関数化 by 神田
'************************************************************************
Dim xFromDate	'発注締日FROM
Dim xToDate		'発注締日TO
Dim xTempTime
Dim xIdx
Dim xDate
Dim xTimeTbl()
Dim xCheckWeek
Dim xDataCount

	xFromDate = Format(Request("hidNen") & "/" & Request("hidTuki") & "/" & Request("hidHi"),"yyyy/mm/dd")
	xToDate   = Format(Request("hidNenT") & "/" & Request("hidTukiT") & "/" & Request("hidHiT"),"yyyy/mm/dd")
	xCheckWeek = CStr(Trim(Request("chkWeek")))
%>
<body onload="ajOnload();">
	<form name="frmList" method="post" target="_self">
	<font color="red"><%=now%>&nbsp;</font>現在&nbsp;&nbsp;&nbsp;
	<table border="1" cellspacing="1" cellpadding="1">
	<tr height="23px" bgcolor="<%= REFER_TABLE_TITLE %>" align="center">
		<td align="left" nowrap>
			<font color="white">締時間</font>
		</td>
<%	xTempTime = Format(now,"yyyy/mm/dd") & " 00:00:00"
	For xIdx = 0 To 47%>
		<td nowrap>
			<font color="white"><%= CStr(Right(xTempTime,5)) %></font>
		</td>
<%		xTempTime = Format(DateAdd("n",30,xTempTime),"yyyy/mm/dd") & " " & Left(Format(DateAdd("n",30,xTempTime),"hh:nn:ss"), 5)
	Next %>
	</tr>
<%
	xDate = Format(xFromDate,"yyyy/mm/dd")
	xDataCount = 0
	Do Until xToDate < xDate

		If InStr(1, xCheckWeek, WeekDay(xDate)) > 0 Then
			'検索部で指定した曜日ｺｰﾄﾞの場合に、データを取得し表示させる
			xDataCount = xDataCount + 1

			'データ取得
			If Not afGetShimeData_Aspit(xDate, xTimeTbl) Then Exit Sub
%>
	<tr height="23px" bgcolor="<%= REFER_TABLE_FIELD %>" align="center">
		<td align="left" bgcolor="LightSteelBlue" nowrap><%= xDate %></td>
<%			For xIdx = 0 To 47 %>
		<td bgcolor="LightSteelBlue" nowrap><%= xTimeTbl(P_CON_STATUS, xIdx) %></td>
<%			Next%>
	</tr>
	<tr height="23px" align="center">
		<td align="left" bgcolor="<%= REFER_TABLE_TITLE %>" nowrap>
			<font color="white">処理時間(s)</font>
		</td>
<%			For xIdx = 0 To 47 %>
		<td bgcolor="<%= REFER_TABLE_FIELD %>" nowrap><%= xTimeTbl(P_CON_TIME, xIdx) %></td>
<%			Next %>
	</tr>
	<tr height="23px" align="center">
		<td align="left" bgcolor="<% = REFER_TABLE_TITLE %>" nowrap>
			<font color="white">伝票枚数</font>
		</td>
<%			For xIdx = 0 To 47 %>
		<td bgcolor="<% = REFER_TABLE_FIELD %>" nowrap><%= xTimeTbl(P_CON_DENPYO, xIdx) %></td>
<%			Next %>
	</tr>
	<tr height="23px" align="center">
		<td align="left" bgcolor="<% = REFER_TABLE_TITLE %>" nowrap>
			<font color="white">発行行数</font>
		</td>
<%			For xIdx = 0 To 47 %>
		<td bgcolor="<% = REFER_TABLE_FIELD %>" nowrap><%= xTimeTbl(P_CON_HAKKOU, xIdx) %></td>
<%			Next

		End If

		xDate = Format(DateAdd("d",1,xDate),"yyyy/mm/dd")
	Loop
	
	If xDataCount = 0 Then
		'表示するデータが一件も無い場合は、データ無しのメッセージを表示
		apstrErrorCode = "1"
		asErrorHTML()
		Exit Sub
	End If %>
	</tr>
	</table>
	</form>
</body>
<%
End Sub
%>

<%
Sub asShiirePop()
Dim xTemp()		'検索結果
Dim xSql		'SQL
Dim xFromDate	'発注締日FROM
Dim xToDate		'発注締日TO
Dim xCnt
Dim xTempTime
Dim xIdx
Dim xRow
Dim xStatus
Dim xFTPFlg
Dim xNormalFlg
Dim xFTPKigyo()

	'FTP企業との取引チェック
	xSql = " SELECT M_企業選択.企業CD,M_企業.企業略称,WK_ｽﾃｰﾀｽ.発注締時間,M_FTP企業管理.企業CD,WK_ｽﾃｰﾀｽ.終了時間 FROM M_企業選択 " & _
		   " LEFT JOIN M_FTP企業管理 ON M_企業選択.企業CD = M_FTP企業管理.企業CD " & _
		   " LEFT JOIN (SELECT H_FTP発注締監視F.企業CD,H_FTP発注締監視F.発注締時間,終了時間 FROM H_FTP発注締監視F " & _
		   " INNER JOIN (SELECT 企業CD,MAX(開始時間) AS 開始時間 FROM H_FTP発注締監視F WHERE 開始時間 >'" & format(DateAdd("h",-12,now),"yyyy/mm/dd") & " " & format(DateAdd("h",-12,now),"hh:nn:ss") & "' GROUP BY 企業CD) AS WK_最新締時間 " & _
		   " ON H_FTP発注締監視F.企業CD = WK_最新締時間.企業CD AND H_FTP発注締監視F.開始時間 = WK_最新締時間.開始時間) AS WK_ｽﾃｰﾀｽ " & _
		   " ON M_企業選択.企業CD = WK_ｽﾃｰﾀｽ.企業CD " & _
		   " LEFT JOIN M_企業 ON M_企業選択.企業CD = M_企業.企業CD " & _
		   " WHERE M_企業選択.仕入先CD = " & Session("Wk_ComCD")
'		   Response.Write xSql
	select case cfMkArraySearchData(xSql,xCnt,xTemp,false)
	case SQL_SUCCESS
		xRow=0
		xFTPFlg=false
		xNormalFlg=false
		for xIdx = 0 to ubound(xTemp,2)
			if Not(isNull(xTemp(3,xIdx))) then
				redim preserve xFTPKigyo(2,xRow)
				xFTPKigyo(0,xRow)=xTemp(1,xIdx)
				if Not(isNull(xTemp(2,xIdx))) then
					xFTPKigyo(1,xRow)=xTemp(2,xIdx)
					if isNull(xTemp(4,xIdx)) or xTemp(4,xIdx)="" then
						xFTPKigyo(2,xRow)="処理中"
					else
						xFTPKigyo(2,xRow)="済"
					end if
				else
					xFTPKigyo(1,xRow)="&nbsp;"
					xFTPKigyo(2,xRow)="未"
				end if
				xRow=xRow+1
				xFTPFlg=true
			else
				xNormalFlg=true
			end if
		next
	case SQL_DATA_NONE
		call asClose()
		exit sub
	case SQL_NG
	'エラー
		call asErrorHTML()
		exit sub
	end select	
%>
<body>
	<form name="frmList" method="post" target="_self">
<%
	if xFTPFlg=true then 
%>
	<Table BORDER=1 CELLSPACING=1 CELLPADDING=1>
	<tr height="18px" bgcolor="<% = REFER_TABLE_FIELD %>" align="center">
		<td bgcolor="<% = REFER_TABLE_TITLE %>" width="180px"><font color="white">特殊発注企業</font></td>
		<td bgcolor="<% = REFER_TABLE_TITLE %>" width="70px"><font color="white">直近締時間</font></td>
		<td bgcolor="<% = REFER_TABLE_TITLE %>" width="40px"><font color="white">締処理</font></td>
		
<%
		for xRow=0 to ubound(xFTPKigyo,2)
%>	<tr height="18px" bgcolor="<% = REFER_TABLE_FIELD %>" align="center">
<%
			Response.Write "<td align='left'>" & xFTPKigyo(0,xRow) & "</td>"
			Response.Write "<td>" & xFTPKigyo(1,xRow) & "</td>"
			Response.Write "<td>" & xFTPKigyo(2,xRow) & "</td></tr>"
		next 
%>
	</tr></table>
	<font>注)特殊発注企業は12時間以内の締分</font><br>
<%	end if

	if xNormalFlg=true then
		
		xFromDate = format(DateAdd("h",-2,now),"yyyy/mm/dd") & " " & left(format(DateAdd("h",-2,now),"hh:nn:ss"),3) & "00"
		xToDate = format(DateAdd("h",3,xFromDate),"yyyy/mm/dd") & " " & left(format(DateAdd("h",3,xFromDate),"hh:nn:ss"),5)
	
		xSql = " SELECT 発注締日,発注締時間,開始時間,終了時間,発行行数,伝票枚数 FROM H_発注締監視F" & _
			   " WHERE 発注締日+' '+発注締時間 BETWEEN '" & xFromDate & "' AND '" & xToDate & "'" & _
			   " ORDER BY 発注締日,発注締時間,開始時間"
	
		select case cfMkArraySearchData(xSql,xCnt,xTemp,false)	
		case SQL_NG
		'エラー
			call asErrorHTML()
			exit sub
		end select	
	
		xTempTime = xFromDate
%>
	<Table BORDER=1 CELLSPACING=1 CELLPADDING=1>
	<tr height="23px" bgcolor="<% = REFER_TABLE_FIELD %>" align="center">
		<td bgcolor="<% = REFER_TABLE_TITLE %>" align="left"><font color="white">締時間&nbsp;</font></td>
<%	
		for xIdx=0 to 6
%>
		<td><%=right(xTempTime,5)%></td>
<%
			xTempTime= format(DateAdd("n",30,xTempTime),"yyyy/mm/dd") & " " & left(format(DateAdd("n",30,xTempTime),"hh:nn:ss"),5)
		next
%>
	<tr height="23px" bgcolor="<% = REFER_TABLE_FIELD %>" align="center">
		<td bgcolor="<% = REFER_TABLE_TITLE %>" align="left"><font color="white">締処理&nbsp;</font></td>
<%
		xTempTime = xFromDate
		for xIdx=0 to 6
			xStatus = "未"
			if xCnt>0 then
				for xRow=0 to xCnt-1
					if xTemp(1,xRow)=right(xTempTime,5) then
						if xTemp(3,xRow)="" or isnull(xTemp(3,xRow)) then
							xStatus = "処理中"
						else
							xStatus = "済"
						end if
						exit for
					end if
				next
			end if
%>
	<td nowrap><%=xStatus%></td>
<%
			xTempTime= format(DateAdd("n",30,xTempTime),"yyyy/mm/dd") & " " & left(format(DateAdd("n",30,xTempTime),"hh:nn:ss"),5)
		next
%>	</tr></table>
<%	end if

%>
	<font color="red"><%=now%>&nbsp;</font>現在&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
	<input type="button" name="UpdBtn" value="更新" width="50px" onclick="submit();">&nbsp;&nbsp;
	<input type="button" name="UpdClose" value="閉じる" width="50px" onclick="parent.window.close();">
	</form>
<%	
end sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: asErrorHTML()
'*  版数　　　: 001
'*  機能概要　: エラーのHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/01/08 Rev1.0.0 新規作成 by 山村
'*  　　　　　: Rev 13.2.25 HTML作成途中でエラー時にerror.aspに遷移するよう修正 by 神田
'************************************************************************
%>
<script Language="JavaScript">
<!--

	//検索部のボタン使用可
	ajOnload();

	//メッセージを表示
	parent.fraKensaku.frmError.target = "fraList"
	parent.fraKensaku.frmError.hidErrorCd.value     = "<%=apstrErrorCode%>"
	parent.fraKensaku.frmError.hidMenuDisplay.value = ""
	parent.fraKensaku.frmError.submit();

//-->
</script>

<!--
<body>
	<Table width=100% height=100% BORDER=0 CELLSPACING=0 CELLPADDING=0>
	<tr align="center">
		<td NOWRAP align="center">
		<font color="red"><strong>処理がタイムアウトになりました。時間をおいて再度実行してください。</strong></font></td></tr>
	</table>
</body>
</html>
-->
<%
End Sub
%>

<%
function asClose()
'************************************************************************
'*  関数名　　: asClose() 
'*  版数　　　: 001
'*  機能概要　: Windowクローズ
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴	 : 2004/01/08 Rev1.0.0 新規作成 by 山村
'************************************************************************
%>

<body onload="parent.window.close();">
	<Table width=100% height=100% BORDER=0 CELLSPACING=0 CELLPADDING=0>
	<tr align="center">
		<td NOWRAP align="center"></td></tr>
	</table>
</body>
</html>

<%
end function
%>