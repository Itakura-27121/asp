<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 1.1.0
'*  機能概要　　　: タイトル画面を表示
'*  備考　　　　　:
'*  更新履歴　    : 
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<%
	Dim agstrGetData()				'明細データ（配列）
	Dim agintResultData				'データ抽出結果
	Dim agstrUserID					'ユーザID
	Dim agstrDateTime				'システム日付
	Dim aglngKigyoCd				'ﾛｸﾞｲﾝ企業CD
	Dim aglngRcdNum
	Dim aglngTotalData				'データレコード数

	call asMain
	
sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'データベース接続
	if Not(cfConnectDatabase) then exit sub

	select case Request("hidPhase") 
	case "1"
	'更新&新規登録
		call asDataTouroku()
		exit sub
	case else
	'初期表示
		call asMeisaiHTML
	end select

End sub
%>

<%
sub asDataTouroku()
'************************************************************************
'*  関数名　　: asDataTouroku() 
'*  版数　　　: 1.0.0
'*  機能概要　: 小口現金基本マスタ登録
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/03/05  新規作成  by 姫原
'************************************************************************
Dim xMsgCd
Dim xWKSime
Dim xErrMsg
Dim xErrNo

on error resume next

	'締日変換
	if Request("selMonth") = "月末" then
		xWKSime = "99"
	else
		xWKSime = Request("selMonth")
	end if
	
	'SQL文作成
	xStr = "SELECT 締日 "
	xStr = xStr & " FROM M_小口現金基本"
	xStr = xStr & " WHERE 企業CD = " & Session("wk_ComCD")
	objRS.Open xStr,objConn
	
	if objRS.EOF then
	'新規登録
		xStr = "INSERT INTO M_小口現金基本 ("
		xStr = xStr & "企業CD,締日,月度ﾌﾗｸﾞ,ﾕｰｻﾞID,更新日付"
		xStr = xStr & ") VALUES ("
		xStr = xStr & " " & Session("wk_ComCD") 
		xStr = xStr & "," & xWKSime
		xStr = xStr & "," & Request("rdoMonth") 
		xStr = xStr & ",'" & Session("LogonID") & "'"
		xStr = xStr & ",'" & cfSetDateTime() & "')"
		xMsgCd = 1
	else
	'更新
		xStr = "UPDATE M_小口現金基本 SET "
		xStr = xStr & " 締日 = " & xWKSime 
		xStr = xStr & ",月度ﾌﾗｸﾞ = " & Request("rdoMonth") 
		xStr = xStr & ",ﾕｰｻﾞID = '" & Session("LogonID")  & "'"
		xStr = xStr & ",更新日付 = '" & cfSetDatetime()  & "'"
		xStr = xStr & " WHERE 企業CD = " & Session("wk_ComCD")	
		xMsgCd = 2
	end if
	
	objConn.execute xStr

	if err<>0 then
		xErrMsg = ERR.DESCRIPTION
		xErrNo = ERR.NUMBER
		Call csInsLog(0,xStr,0,xErrNo,xErrMsg,FALSE)		
		call csOutputLogTxt(xErrNo, "asDataTouroku(meisai.asp):" & xErrMsg & "【SQL】" & xStr, "Error","gmff20")
		xMsgCd=99
	else
		CALL csInsLog(1,xStr,1,0,"",false)
	end if

	'データベース接続解除
	call cfCloseDatabase
	
	call asDisplayMsg(xMsgCd)
	
end sub
%>

<%
Sub asDisplayMsg(pMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 1.0.0
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/02/16 Rev 6.2.16 新規作成  by 山村
'************************************************************************
Dim apstrMsg

	select case pMsgCd
	case 1
		apstrMsg = "登録が終了しました"
	case 2
		apstrMsg = "更新が終了しました"
	case 3
		apstrMsg = "該当データが存在しません"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select	
	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
<script Language="JavaScript">
<!--
function asOff()
{
	parent.fraCommand.koushinimg.disabled=true;
	parent.fraCommand.koushinimg3();
}
	history.forward();
//-->
</script>
</head>
<body onload=asOff();>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
			<font color="red"><b><%=apstrMsg%></b></font></td></tr>
	</table>
</body>
	
</html>
<% 
End sub
%>


<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/03/03 Ver 001 版数を001とする  by 姫原
'************************************************************************

Dim xIdx
Dim xWKSime
Dim xResultData
Dim xStrGetData
Dim xErrMsg
Dim xErrNo

	'SQL文作成
	xStr = "SELECT 締日,月度ﾌﾗｸﾞ "
	xStr = xStr & " FROM M_小口現金基本 "
	xStr = xStr & " WHERE 企業CD=" & Session("wk_ComCD")

	xResultData = cfMkSearchTbl(xStr,0,100,aglngRcdNum,aglngTotalData,agstrGetData,true)		

	select case xResultData
		case SQL_DATA_NONE
		'データ無し処理
			CALL csInsLog(1,xStr,1,0,"",false)
			redim agstrGetData(1,0)
			agstrGetData(0,0)="1"
			agstrGetData(1,0)="0"
		case SQL_NG
		'エラー時の処理
			xErrMsg = ERR.DESCRIPTION
			xErrNo = ERR.NUMBER
			call csOutputLogTxt(xErrNo,"afGetData(meisai.asp):" & xErrMsg & "【SQL】" & xStr, "Error", "gmff20")
			Call csInsLog(0,xStr,0,xErrNo,xErrMsg,FALSE)
			call asDisplayMsg(99)
			exit sub
	end select		

%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
<script Language="JavaScript">
<!--
function asOn(){
	parent.fraCommand.koushinimg.disabled=false;
	parent.fraCommand.koushinimg1();
}

//ブラウザの戻るボタンを無効化
	history.forward();

//-->
</script>
</head>

<body >
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr><td>
		<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai" onsubmit="return false">
		<table WIDTH="350px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr height="26px">
			<td width="80px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">締日</font></td>
			<td bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selMonth" style="HEIGHT: 22px; WIDTH: 60px">
					<% for xIdx = 1 to 27	%>
						<% if xIdx = cint(agstrGetData(0,0)) then %>
							<option value="<%=xIdx%>" selected><%=xIdx%></option>
						<% else %>
							<option value="<%=xIdx%>"><%=xIdx%></option>
						<% end if %>	
					<% next %>
					<% if agstrGetData(0,0) = "99" then %>
						<option value="<%="月末"%>" selected><%="月末"%></option>
					<% else %>	
						<option value="<%="月末"%>"><%="月末"%></option>
					<% end if %>	
				</select>
				
				<% if agstrGetData(1,0) = "0" then %>
					<input type="radio" name="rdoMonth" value="0" checked>開始月
					<input type="radio" name="rdoMonth" value="1" >終了月
				<% else %> 
					<input type="radio" name="rdoMonth" value="0" >開始月
					<input type="radio" name="rdoMonth" value="1" checked>終了月
				<% end if %>
				
				<input type="hidden" name="hidPhase" value="1"></td></tr>
		</table>
		</form></td></tr>
	</table>
	
</body>
</html>

<%
end sub
%>

