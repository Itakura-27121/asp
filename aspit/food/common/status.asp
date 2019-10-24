<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../common_t/include.asp"-->
<%
'************************************************************************
'*  ファイル名	    : status.asp
'*  機能概要		: 処理状況を表示
'*  備考			:
'*  更新履歴		: 2007/09/14 Rev 7.9.14 新規作成  by M.Iiduka
'*  更新履歴		: 2011/03/22 Rev 11.3.22 iPhone/iPad対応追加  by 神田
'*  更新履歴		: Rev 11.10.21 ﾏﾙﾁ端末対応追加  by 神田
'************************************************************************
%>
<%
Dim xSql
Dim apintTemp
Dim apstrTemp()
Dim intPercent      '処理進行率(%)
Dim int_SessionID   'セッションID
Dim str_creDate     '作成日時
Dim int_count       'リフレッシュ間隔(秒)
Dim str_exe         '実行EXE情報
Dim str_style       'スタイルシート
Dim str_msg         'メッセージ
Dim wshShell		'オブジェクト


	Call csSessionSetLogonDevice()


	If Not cfEqDeviceType(G_CON_DEVICE_PC) Then
		'iPhone/iPad/Androidメイン処理
		Call asMain_Tablet()

	Else
		'メイン
		call asMain
	
	End If



Sub asMain()
	
	'引数セット
	int_SessionID = request("int_SessionID")
	str_creDate = request.QueryString("str_creDate")
	int_count = request("int_count")
	str_exe = request.QueryString("str_exe")
	str_style = request.QueryString("str_style")
	str_msg = request.QueryString("str_msg")
	If CStr(request.QueryString("str_exeflg"))<>"1" Then
		'exeの実行
		Set wshShell = Server.CreateObject("WScript.Shell")
		wshShell.Run SERVER_EXEPATH & str_exe
		Set wshShell=Nothing
	End If

	'SQL文	
	xSql = "SELECT 処理率 FROM W_処理状況 "
	xSql = xSql & " WHERE SESSIONID = '"  & int_SessionID & "'"
	xSql = xSql & " AND 作成日時 = '" & str_creDate & "'"

	select case cfMkArraySearchData(xSql,apintTemp,apstrTemp,true)
	case SQL_NG
		'エラー
		Call csOutputLogTxt(err.number, "asMain(status.asp):" & err.Description & "【SQL】" & xSql, "Error","status")
		Call asDisplayMsg(1001)
		Exit Sub
	case SQL_DATA_NONE,SQL_DATA_DEL
		intPercent=0
	case SQL_SUCCESS
		'処理進行率(%)
		intPercent = apstrTemp(0,0) 
	end select

%>
<HTML>
<HEAD>
<TITLE>処理中 -- 終了まで操作をしないで下さい</TITLE>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = replace(str_style,"../../common/","") %>">
</HEAD>

<BODY onLoad="self.window.focus()">
<% if CInt(intPercent) < 100 then
		if str_msg = "" then
			str_msg = "帳票データ作成中です。帳票出力までしばらくお待ちください。"
		end if
%>
	<META HTTP-EQUIV="Refresh" 
	CONTENT="<%=Request("int_count")%>;URL=status.asp?int_SessionID=<%=int_SessionID%>&str_creDate=<%=str_creDate%>&int_count=<%=int_count%>&str_exe=<%=str_exe%>&str_style=<%=str_style%>&str_msg=<%=str_msg%>&str_exeflg=1">
	<table width="100%" height="100%" border=0 CELLSPACING="0" CELLPADDING="0">
	<tr height="100%" valign="middle"><td width="100%" align="center">
		<marquee>
			<font color="red"><b><%=str_msg%></b></font>
		</marquee>
		<table style="border: 1px solid black;" CELLSPACING="0" CELLPADDING="0"><tr><td>
		<table width="350px" height="30px" CELLSPACING="0" CELLPADDING="0">
			<tr height="100%">
			<% if cint(intPercent)=0 then %>
				<td width="*" align="center" bgcolor="dcdcdc">
					<font color="000000">0%</font>
				</td>
			<% else %>
				<td width="<%=intPercent%>%" bgcolor="ff6699" align="center">
					<font color="ffffff"><%=intPercent%>%</font>
				</td>
				<td width="*" align="center" bgcolor="dcdcdc">&nbsp</td>
			<% end if %>
			</tr>
		</table>
		</td></tr></table>
	</td></tr></table>
<% else %>
<script language="JavaScript">
<!--
//画面を閉じる
window.opener.csExecute(<%=intPercent%>);
self.window.close();
-->
</script>

<% end if%>

</BODY>
</HTML>

<%
End Sub
%>

<%
Sub asMain_Tablet()
'************************************************************************
'*  関数名      : Sub asMain_Tablet()
'*  版数        : 001
'*  機能概要    : iPhone/iPad版メイン処理(StatusBar表示画面にて帳票出力)
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        : 引数はカンマ区切りにする
'*  更新履歴    : 2011/03/22 Ver 11.3.22 新規作成  by 神田
'************************************************************************
Dim str_hikisuu	'引数
Dim xHikisuu	'引数個別
Dim str_Return	'読み込み元aspファイル
Dim xIdx

	'引数セット
	int_SessionID	= request("int_SessionID")
	str_creDate		= request.QueryString("str_creDate")
	str_exe			= request.QueryString("str_exe")
	str_style		= request.QueryString("str_style")
	str_hikisuu		= request.QueryString("str_hikisuu")
	str_Return		= request.QueryString("str_Return")
	
	If CStr(request.QueryString("str_exeflg"))<>"1" Then
		'exeの実行
		Set wshShell = Server.CreateObject("WScript.Shell")
		wshShell.Run SERVER_EXEPATH & str_exe
		Set wshShell=Nothing
	End If

	'SQL文	
	xSql = "SELECT 処理率 FROM W_処理状況 "
	xSql = xSql & " WHERE SESSIONID = '"  & int_SessionID & "'"
	xSql = xSql & " AND 作成日時 = '" & str_creDate & "'"

	Select Case cfMkArraySearchData(xSql,apintTemp,apstrTemp,true)
	Case SQL_NG
		'エラー
		Call csOutputLogTxt(err.number, "asMain_Tablet(status.asp):" & err.Description & "【SQL】" & xSql, "Error","status")
		Call asDisplayMsg(1001)
		Exit Sub
	Case SQL_DATA_NONE,SQL_DATA_DEL
		intPercent=0
	Case SQL_SUCCESS
		'処理進行率(%)
		intPercent = apstrTemp(0,0) 
	End Select
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta name="viewport" content="width=device-width, maximum-scale=1" />
<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no" />
<title>処理中 -- 終了まで操作をしないで下さい</title>
<link rel="StyleSheet" type="text/css" href="<%=str_style%>">
<style type="text/css" media="all">
table.progress{
	-webkit-border-radius: 5px;
	border-radius: 5px;
    background: -webkit-gradient(linear, left top, left bottom,
                   from(gainsboro),to(ghostwhite)
                );
	border: 1px #bbbbbb solid;
}
table.progress > tbody > tr:first-child > td:first-child {-webkit-border-top-left-radius: 5px;}
table.progress > tbody > tr:first-child > td:last-child  {-webkit-border-top-right-radius: 5px;}
table.progress > tbody > tr:last-child  > td:first-child {-webkit-border-bottom-left-radius: 5px;}
table.progress > tbody > tr:last-child  > td:last-child  {-webkit-border-bottom-right-radius: 5px;}

td.progress{
    background: -webkit-gradient(linear, left top, left bottom,
                   from(deepskyblue),
                   color-stop(0.5, cornflowerblue),
                   color-stop(0.5, cornflowerblue),
                   to(deepskyblue)
                );
}

</style>
</head>
<%If CInt(intPercent) < 100 Then%>
	<body>
		<META HTTP-EQUIV="Refresh" 
		CONTENT="5;URL=status.asp?str_exeflg=1&int_SessionID=<%=int_SessionID%>&str_creDate=<%=str_creDate%>&str_exe=<%=Request("str_exe")%>&str_style=<%=Request("str_style")%>&str_hikisuu=<%=Request("str_hikisuu")%>&str_Return=<%=Request("str_Return")%>">
			<center>
			<table width="100%" height="100%">
			<tr><td align="center" valign="middle">データ作成中です。<br>しばらくお待ちください。<br>
				<table class="progress" width="70%" height="50px" align="center">
				<tr>
				<%If CInt(intPercent) = 0 Then%>
					<td width="*">&nbsp</td>
				<%Else%>
					<td width="<%=CInt(intPercent)%>%" align="center" class="progress"><%=CInt(intPercent)%>%<font>
					</td>
					<td width="*">&nbsp</td>
				<%End If%>
				</tr>
				</table>
			</td></tr>
			</table>
			</center>
	</body>
</html>
<%Else
	xHikisuu = Split(str_hikisuu,",")
	str_hikisuu = ""
	For xIdx = 0 To Ubound(xHikisuu)
		str_hikisuu = str_hikisuu & "&" & xHikisuu(xIdx)
	Next%>
<body onload="location.href='<%=str_Return%>?hidPhase=<%=intPercent%>&hidSessionID=<%=int_SessionID%>&hidDateTime=<%=str_creDate%><%=str_hikisuu%>'">
	<center>
	<%If CInt(intPercent) = 100 Then%>
	<table width="100%" height="100%">
	<tr><td align="center" valign="middle">データ作成中です。<br>しばらくお待ちください。<br>
		<table class="progress" width="70%" height="50px" align="center">
		<tr>
			<td width="<%=CInt(intPercent)%>%" align="center" class="progress"><%=CInt(intPercent)%>%<font>
			</td>
		</tr>
		</table>
	</td></tr>
	</table>
	<%End If%>
	</center>
</body>
</html>
<%End If

End Sub
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名      : asDisplayMsg()
'*  版数        : 001
'*  機能概要    : メッセージ表示HTML文作成
'*  引数        : apintMsgCd:メッセージCD
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2007/09/18 Ver 7.9.18 新規作成  by M.Iiduka
'************************************************************************
Dim apstrMsg

	apstrMsg = afGetMessage(apintMsgCd)
	
%>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = replace(str_style,"../../common/","") %>">
<TITLE>エラー</TITLE>
</HEAD>

<BODY>
	<table WIDTH="100%" HEIGHT="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr>
		<td NOWRAP ALIGN="center">
			<font color="red"><strong><%=apstrMsg%></strong></font><!--<%=apintMsgCd%>-->
		</td>
	</tr>
	</table>
</BODY>
</HTML>
<%
End Sub
%>

<%
Function afGetMessage(apintMsgCd)
'************************************************************************
'*  関数名      : afGetMessage()
'*  版数        : 001
'*  機能概要    : asDisplayMsg用のメッセージを返却する
'*  引数        : apintMsgCd:メッセージCD
'*  戻り値      : asDisplayMsg用のメッセージ
'*  備考        :
'*  更新履歴    : 2007/09/18 Ver 7.9.18 新規作成  by M.Iiduka
'************************************************************************
	Select Case apintMsgCd
	Case 100
		afGetMessage = ""
	Case else
		If (apintMsgCd >= 1000 And apintMsgCd < 2000) Then
			afGetMessage = "データベースエラー<br>(管理者に問い合わせてください)"
		ElseIf  (apintMsgCd >= 2000 And apintMsgCd < 3000) Then
			afGetMessage = "検索結果がありませんでした。"
		ElseIf  (apintMsgCd >= 3000 And apintMsgCd < 4000) Then
			afGetMessage = "ユーザによりデータが削除されています。<BR>検索をやり直してください。"
		Else
			afGetMessage = "エラー(" & apintMsgCd & ")<br>(管理者に問い合わせてください)"
		End If
	End Select
End Function
%>