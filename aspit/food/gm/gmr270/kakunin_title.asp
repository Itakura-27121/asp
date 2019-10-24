<%@ Language=VBScript %><% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : kakunin.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ｵｰﾀﾞﾌﾞｯｸﾀｲﾄﾙのデータ更新を確認
'*  備考　　　　　:
'*  更新履歴　	 : 2005/06/14 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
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
	Dim agintPhase

	'メイン
	call asMain
	
Sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	Select case Request("hidPhase")
	case 7
	'削除
		agstrButtonname = "削除"
		agintPhase=1
		call asEdithtml
	case 8
	'登録
		'データチェック
		if not afTourokuChk then exit sub
		agstrButtonname = "登録"
		agintPhase=3
		call asEdithtml
	case 9
	'更新
		'データチェック
		if not afKoushinChk then exit sub
		agstrButtonname = "更新"
		agintPhase=1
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
'*  更新履歴　: 2005/06/17 Ver 001 版数を001とする  by 山村
'************************************************************************

	'HTML作成
	%>
<BODY>
	<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<TR align="center">
		<TD NOWRAP align="center">
		<FORM action="meisai_title.asp" method="post" name="frmKoushin" target="fraMeisai">
		<P><CENTER><FONT color="red" >以下の内容を<%=agstrButtonname%>しますか？</FONT></CENTER>
			<INPUT type="hidden" name="hidPhase" value="<%=agintPhase%>">
			
			<table WIDTH="500px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
			 bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
			<tr height="22px">
			    <td width="85px" bgcolor=<% = MASTER_TABLE_TITLE %>>
					<font color=white>ﾀｲﾄﾙｺｰﾄﾞ</font></td>
			    <td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<% = Request("hidTitleCd") %>
					<input type="hidden" name="hidTitleCd" value="<% = Request("hidTitleCd") %>"></td></tr>
			<tr height="22px">
			    <td bgcolor=<% = MASTER_TABLE_TITLE %>>
					<font color=white>ﾀｲﾄﾙ略称</font></td>
			    <td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<% = Request("hidTitle") %>
					<input type="hidden" name="hidTitle" value="<% = Request("hidTitle") %>"></td></tr>
			<tr height="22px">
			    <td bgcolor=<% = MASTER_TABLE_TITLE %>>
					<font color=white>ﾀｲﾄﾙ1</font></td>
			    <td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<% = Request("hidTitle1") %>
					<input type="hidden" name="hidTitle1" value="<% = Request("hidTitle1") %>"></td></tr>
			<tr height="22px">
			    <td bgcolor=<% = MASTER_TABLE_TITLE %>>
					<font color=white>ﾀｲﾄﾙ2</font></td>
			    <td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<% = Request("hidTitle2") %>
					<input type="hidden" name="hidTitle2" value="<% = Request("hidTitle2") %>"></td></tr>
			</TABLE>
			<P>
			<TABLE align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
			<tr><TD align="center">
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
'*  更新履歴　: 2001/02/02 Ver 001 版数を001とする  by 東嶋
'************************************************************************
Dim xSql
Dim xCnt
Dim xTemp()

	afTourokuChk = true
	
	xSql = "SELECT ﾀｲﾄﾙ略称,ﾀｲﾄﾙ1,ﾀｲﾄﾙ2 FROM M_ｵｰﾀﾞﾌﾞｯｸﾀｲﾄﾙ"
	xSql = xSql & " WHERE 企業CD=" & Session("Wk_ComCD")
	xSql = xSql & " AND ﾀｲﾄﾙCD=" & Request("hidTitleCd") 
	
	select case cfMkArraySearchData(xSql,xCnt,xTemp,true)
	case SQL_DATA_NONE
	'エラー
	case else
%>
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
		<center><font color="red"><strong>タイトルコード「<% = Request("hidTitleCd") %>」は登録済みです</strong></font>
		<p>
	<form action="meisai_title.asp" method="post" target="fraMeisai" id=form1 name=form1>
		<input type="hidden" name="hidPhase" value="3">
		<input type="hidden" name="hidTitleCd" value="<% = Request("hidTitleCd")  %>">
		<input type="hidden" name="hidTitle" value="<% = Request("hidTitle")  %>">
		<input type="hidden" name="hidTitle1" value="<% = Request("hidTitle1")  %>">
		<input type="hidden" name="hidTitle2" value="<% = Request("hidTitle2")  %>">
		<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"></form></center></td></tr>
	</table>
</body>
</HTML>
<%
		afTourokuChk = false

	end select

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
'*  更新履歴　: 2005/06/17 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql
Dim xCnt
Dim xTmep()

	afKoushinChk=true
	
	xSql = "SELECT ﾀｲﾄﾙ略称,ﾀｲﾄﾙ1,ﾀｲﾄﾙ2 FROM M_ｵｰﾀﾞﾌﾞｯｸﾀｲﾄﾙ"
	xSql = xSql & " WHERE 企業CD=" & Session("Wk_ComCd")
	xSql = xSql & " AND ﾀｲﾄﾙCD=" & Request("hidTitleCd")
	
	select case cfMkArraySearchData(xSql,xCnt,xTmep,true)
	case SQL_SUCCESS
	case else
		afKoushinChk = false
		%>
		<BODY>
			<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<TR align="center">
				<TD NOWRAP align="center">
				<CENTER>
					<FONT color="red"><STRONG>タイトルコード「<% = Request("hidTitleCd") %>」は、ユーザにより<BR>
				すでにデータが削除されています</STRONG></FONT>	</CENTER></TD></TR>
			</TABLE>
			</BODY>
		</HTML>
		<%
	end select
	
end function
%>

