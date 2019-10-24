<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : kakunin.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 管理区分マスタのデータ更新を確認
'*  備考　　　　　:
'*  更新履歴　	 : 2006/05/10 Ver 001 版数を001とする  by T.Yoshimura
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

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
	Dim agstrButtonname		'フォームボタン名(value)

	'メイン
	call asMain
	
Sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	Select case Request("hidPhase")
	case 7
	'削除
		'従業員マスタ内データ存在チェック
		Dim aglngKanriKubunCd
		dim xTemp
		aglngKanriKubunCd = Request("hidKanriKubunCd")
		
		xStr ="select COUNT(管理区分) from M_社員 where 企業CD = " & Session("WK_ComCD") & " and 管理区分 = " & aglngKanriKubunCd
		if cfGetSearchData(xStr,xTemp,true) <> SQL_SUCCESS then
			Response.Redirect ("../../common/errorselect.asp?errorCd=2")
			exit sub
		end if
		if xTemp > 0 then
			' 使用中の管理区分CD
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
					<center><font color="red"><strong>管理区分CD「<% = aglngKanriKubunCd %>」は、従業員マスタにて<br>
				使用中です</strong></font></center></td></tr>
				</table>
			</body>
			</html>
			<%
			exit sub
		end if
		%>
		<BODY>
			<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%>
			<TR align=center>
				<TD NOWRAP align=center>
				<FORM action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
				<P><CENTER><FONT color=red>以下の内容を削除しますか？</FONT></CENTER>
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
				<P><CENTER><FONT color=red>以下の内容を登録しますか？</FONT></CENTER>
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
				<P><CENTER><FONT color=red>以下の内容で更新しますか？</FONT></CENTER>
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
'*  関数名　　: Sub asEdithtml() 
'*  版数　　　: 001
'*  機能概要　: データ確認時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/05/10 Ver 001 版数を001とする  by T.Yoshimura
'************************************************************************

	'HTML作成
	%>
	<table WIDTH="345px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
	 bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	<TR>
	    <TD width=100px bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>管理区分CD</FONT></TD>
	    <TD noWrap height=27px bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = Request("hidKanriKubunCd") %></LABEL>
			<INPUT type="hidden" name=hidKanriKubunCd value="<% = Request("hidKanriKubunCd") %>"></TD></TR>
	<TR>
	    <TD bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>管理区分名称</FONT></TD>
	    <TD noWrap width=245px height=27px bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = Request("hidKanriKubunNm") %></LABEL>
			<INPUT type="hidden" name=hidKanriKubunNm value="<% = Request("hidKanriKubunNm") %>"></TD></TR>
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
'*  関数名　　: Sub afTourokuChk() 
'*  版数　　　: 001
'*  機能概要　: データ登録時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2006/05/10 Ver 001 版数を001とする  by T.Yoshimura
'************************************************************************

	afTourokuChk = true
	
	'データベース接続
	call cfConnectDatabase
	
	'データ重複チェック
	xStr ="select 管理区分CD from M_管理区分" 
	xStr = xStr & " where 企業CD = " & Session("WK_ComCD") & " and 管理区分CD = " & Request("hidKanriKubunCd")
	objRS.Open xStr,objConn
	if objRS.EOF=false then
		afTourokuChk = false
		%>
		<BODY>
			<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%><TR align=center><TD NOWRAP align=center>
			<CENTER><FONT color=red><STRONG>管理区分CD「<% = Request("hidKanriKubunCd") %>」はすでに登録済みです</STRONG></FONT>
			<P>
			<FORM action="meisai.asp" method="post" target="fraMeisai" id=form1 name=form1>
				<INPUT type="hidden" name="hidPhase" value="3">
				<INPUT type="hidden" name=hidKanriKubunCd value="<% = Request("hidKanriKubunCd") %>">
				<INPUT type="hidden" name=hidKanriKubunNm value="<% = Request("hidKanriKubunNm") %>">
				<INPUT type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id=reset1 name=reset1></FORM></CENTER></TD></TR>
			</TABLE>
		</BODY>
		</HTML>
		<%
	end if
	'データベース接続解除
	call cfCloseDatabase
end function
%>

<%
function afKoushinChk()
'************************************************************************
'*  関数名　　: Sub afKoushinChk() 
'*  版数　　　: 001
'*  機能概要　: データ更新時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2006/05/10 Ver 001 版数を001とする  by T.Yoshimura
'************************************************************************

	afKoushinChk = true

	'データベース接続
	call cfConnectDatabase
	
	'データ削除チェック
	xStr ="select 管理区分CD from M_管理区分" 
	xStr = xStr & " where 企業CD = " & Session("WK_ComCD") & " and 管理区分CD = " & Request("hidKanriKubunCd")
	objRS.Open xStr,objConn
	if objRS.EOF then
		afKoushinChk = false
		%>
		<BODY>
			<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%>
			<TR align=center>
				<TD NOWRAP align=center>
				<CENTER>
					<FONT color=red><STRONG>管理区分CD「<% = Request("hidKanriKubunCd") %>」は、ユーザにより<BR>
				すでにデータが削除されています</STRONG></FONT>	</CENTER></TD></TR>
			</TABLE>
			</BODY>
		</HTML>
		<%
	end if
	
	'データベース接続解除
	call cfCloseDatabase
end function
%>

