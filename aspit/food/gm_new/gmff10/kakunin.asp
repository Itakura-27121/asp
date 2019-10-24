<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名      : kakunin.asp
'*  版数            : 001
'*  機能概要        : データ更新を確認
'*  備考            :
'*  更新履歴        : 2007/11/29 Ver 7.11.29 新規作成  by Iiduka
'************************************************************************
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</HEAD>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
<%
Dim aglngKigyoCd			'企業CD
Dim aglngPatternCd			'ﾊﾟﾀｰﾝCD
Dim agstrPatternNm			'ﾊﾟﾀｰﾝ名称
Dim agstrZikokuFrom			'ﾊﾟﾀｰﾝ時刻FROM
Dim agstrZikokuTo			'ﾊﾟﾀｰﾝ時刻TO
Dim agstrButtonname

	'メイン
	call asMain
	
	'データベース接続解除
	call cfCloseDatabase
	
Sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	'DB接続
	if Not(cfConnectDatabase) then
		call asDisplayMsg(99)
		exit sub
	end if

	'変数設定
	aglngKigyoCd = Session("wk_ComCD")
	aglngPatternCd = Request("hidPatternCd")
	agstrPatternNm = Request("hidPatternNm")
	agstrZikokuFrom = Request("hidZikokuFrom")
	agstrZikokuTo = Request("hidZikokuTo")

	Select case Request("hidPhase")
	case 7
	'削除
		%>
		<BODY>
			<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%>
			<TR align=center>
				<TD NOWRAP align=center>
				<FORM action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
				<P><CENTER><FONT color=red >以下の内容を削除しますか？</FONT></CENTER>
					<INPUT type="hidden" name="hidPhase" value="1">
		<%
		agstrButtonname = "削除"
		call asEdithtml
	case 8
	'登録
		'データチェック
		if not afTourokuChk then exit sub
		%>
		<BODY>
			<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%>
			<TR align=center>
				<TD NOWRAP align=center>
				<FORM action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
				<P><CENTER><FONT color=red >以下の内容を登録しますか？</FONT></CENTER>
					<INPUT type="hidden" name="hidPhase" value="3">
		<%
		agstrButtonname = "登録"
		call asEdithtml
	case 9
	'更新
		'データチェック
		if not afKoushinChk then exit sub
		%>
		<BODY>
			<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%>
			<TR align=center>
				<TD NOWRAP align=center>
				<FORM action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
				<P><CENTER><FONT color=red >以下の内容で更新しますか？</FONT></CENTER>
					<INPUT type="hidden" name="hidPhase" value="1">
		<%
		agstrButtonname = "更新"
		call asEdithtml
	End select
End sub
%>
<%
Sub asEdithtml()
'************************************************************************
'*  関数名          : asEdithtml
'*  版数            : 001
'*  機能概要        : データ確認時のHTML文作成
'*  引数　　        : 無し
'*  戻り値　　      : 無し
'*  備考            :
'*  更新履歴        : 2007/11/29 Ver 7.11.29 新規作成  by Iiduka
'************************************************************************
	'HTML作成
	%>
	<TABLE WIDTH="405px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
	 bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
		<tr>
			<td width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">パターンコード</font></td>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = aglngPatternCd %>
				<input type="hidden" name="hidPatternCd" value="<% = aglngPatternCd %>"></td></tr>
		<tr>
			<td height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">パターン名称</font></td>
			<td NOWRAP width="255px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = agstrPatternNm %>
				<input type="hidden" name="hidPatternNm" value="<% = agstrPatternNm %>"></td></tr>  
		<tr>
			<td height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">パターン名称</font></td>
			<td NOWRAP width="255px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			&nbsp;<% = agstrZikokuFrom %>&nbsp;～<% = agstrZikokuTo %>
				<input type="hidden" name="hidZikokuFrom" value="<% = agstrZikokuFrom %>">
				<input type="hidden" name="hidZikokuTo" value="<% = agstrZikokuTo %>"></td></tr>  
	</TABLE>
	<P>
	<TABLE align=center border=0 cellPadding=0 cellSpacing=2 width="340px">
	<tr>
		<TD align=center>
			<INPUT type="button" value="<% = agstrButtonname %>" style="HEIGHT: 25px; WIDTH: 110px"
			 onclick= "frmKoushin.hidPhase.value=<% = Request("hidPhase") %>;frmKoushin.submit();" id=button1 name=button1></TD>
		<TD align=center>
			<INPUT type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id=button2 name=button2></TD>
	</TABLE></FORM></TD></TR>
	</TABLE>
	</BODY>
	</HTML>
<%
End sub
%>
<%
function afTourokuChk()
'************************************************************************
'*  関数名          : afTourokuChk
'*  版数            : 001
'*  機能概要        : データ登録時のチェック
'*  引数　　        : 無し
'*  戻り値　　      : True 成功, False 失敗
'*  備考            :
'*  更新履歴        : 2007/11/29 Ver 7.11.29 新規作成  by Iiduka
'************************************************************************
	Dim xTemp()
	Dim xRcdCount
	
	afTourokuChk = false
	
	'データ削除チェック
	xStr = "SELECT * FROM M_ｼﾌﾄﾊﾟﾀｰﾝ"
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd
	xStr = xStr & " AND ﾊﾟﾀｰﾝCD = " & aglngPatternCd
	select case cfMkArraySearchData(xStr,xRcdCount,xTemp,False)
	case SQL_NG
	'エラー時の処理
		Call csOutputLogTxt(err.number, "afTourokuChk(kakunin.asp):" & err.Description & "【SQL】" & xStr, "Error","gmff10")
		Call asDisplayMsg(99)
		exit function
	case SQL_SUCCESS
	'データ無し処理
		Call asDisplayMsg(2)
		exit function
	end select
	
	afTourokuChk = true
	
end function
%>
<%
function afKoushinChk()
'************************************************************************
'*  関数名          : afKoushinChk
'*  版数            : 001
'*  機能概要        : データ更新時のチェック
'*  引数　　        : 無し
'*  戻り値　　      : True 成功, False 失敗
'*  備考            :
'*  更新履歴        : 2007/11/29 Ver 7.11.29 新規作成  by Iiduka
'************************************************************************
	Dim xTemp()
	Dim xRcdCount
	
	afKoushinChk = false
	
	'データ削除チェック
	xStr = "SELECT * FROM M_ｼﾌﾄﾊﾟﾀｰﾝ"
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd
	xStr = xStr & " AND ﾊﾟﾀｰﾝCD = " & aglngPatternCd
	select case cfMkArraySearchData(xStr,xRcdCount,xTemp,False)
	case SQL_NG
	'エラー時の処理
		Call csOutputLogTxt(err.number, "afKoushinChk(kakunin.asp):" & err.Description & "【SQL】" & xStr, "Error","gmff10")
		Call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'データ無し処理
		Call asDisplayMsg(1)
		exit function
	end select
	
	afKoushinChk = true
	
end function
%>
<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名          : asDisplayMsg
'*  版数            : 001
'*  機能概要        : ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　        : apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　      : 無し
'*  備考            :
'*  更新履歴        : 2007/11/29 Ver 7.11.29 新規作成  by Iiduka
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "パターンコード「" & aglngPatternCd & "」は、他のユーザにより<br>データが削除されています"
	case 2
		apstrMsg = "パターンコード「" & aglngPatternCd & "」は、登録済みです"
	case 4
		apstrMsg = "登録が終了しました"
	case 5
		apstrMsg = "削除が終了しました"
	case 6
		apstrMsg = "更新が終了しました"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select	
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
	</head>
	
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
