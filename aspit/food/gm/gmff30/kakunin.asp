<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : kakunin.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 小口現金科目マスタのデータ更新を確認
'*  備考　　　　　:
'*  更新履歴　　　: 2008/03/03 Ver 001 版数を001とする  by 姫原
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
	Dim	aglngKigyoCd		'企業CD

	'メイン
	call asMain
	
Sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	aglngKigyoCd = Session("wk_ComCD")
	
	Select case Request("hidPhase")
	case 7
	'削除
		%>
		<BODY onload="asVisibleNo()">
			<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%>
			<TR align=center>
				<TD NOWRAP align=center>
				<FORM action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
				<P><CENTER><FONT color=red b>以下の内容を削除しますか？</FONT></CENTER>
					<INPUT type="hidden" name="hidPhase" value="1">
		<%
		agstrButtonname = "削除"
		call asEdithtml
	case 8
	'登録
		'データチェック
		if not afTourokuChk then exit sub
		%>
		<BODY onload="asVisibleNo()">
			<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%>
			<TR align=center>
				<TD NOWRAP align=center>
				<FORM action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
				<P><CENTER><FONT color=red b>以下の内容を登録しますか？</FONT></CENTER>
					<INPUT type="hidden" name="hidPhase" value="3">
		<%
		agstrButtonname = "登録"
		call asEdithtml
	case 9
	'更新
		'データチェック
		if not afKoushinChk then exit sub
		%>
		<BODY onload="asVisibleNo()">
			<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%>
			<TR align=center>
				<TD NOWRAP align=center>
				<FORM action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
				<P><CENTER><FONT color=red b>以下の内容で更新しますか？</FONT></CENTER>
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
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/03/03 Ver 001 版数を001とする  by 姫原
'************************************************************************
Dim apstrTemp
					
	'HTML作成
	%>
	<table WIDTH="325px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
	 bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	<TR>
	    <TD width=80px bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>科目コード</FONT></TD>
	    <TD noWrap height=27px bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = Request("hidKamokuCd") %></LABEL>
			<INPUT type="hidden" name="hidKamokuCd" value="<% = Request("hidKamokuCd") %>"></TD></TR>
	<%if Request("hidSyukeiKubun") = "0" then
		apstrTemp = ""
	else
		apstrTemp = "集計科目"
	end if%>
	<TR id="hidden1">
	    <TD bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>集計区分</FONT></TD>
	    <TD noWrap width=245px height=27px bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = apstrTemp %></LABEL>
			<INPUT type="hidden" name="hidSyukeiKubun" value="<% = Request("hidSyukeiKubun") %>"></TD></TR>
	<TR id="hidden2">
	    <TD bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>集計科目</FONT></TD>
	    <TD noWrap width=245px height=27px bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = Request("hidSyukeiKamokuNm") %></LABEL>
			<INPUT type="hidden" name="hidSyukeiKamoku" value="<% = Request("hidSyukeiKamoku") %>"></TD></TR>
	<TR>
	    <TD bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>科目名称</FONT></TD>
	    <TD noWrap width=245px height=27px bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = Request("hidKamokuNm") %></LABEL>
			<INPUT type="hidden" name="hidKamokuNm" value="<% = Request("hidKamokuNm") %>"></TD></TR>
	
	<%select case Request("hidKeihiKubun")
	case "1"
		apstrTemp = "経費科目"
	case "2"
		apstrTemp = "原価科目"
	case else
		apstrTemp = "仕入科目"
	end select%>
	
	<TR>
	    <TD bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>経費区分</FONT></TD>
	    <TD noWrap width=245px height=27px bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = apstrTemp %></LABEL>
			<INPUT type="hidden" name="hidKeihiKubun" value="<% = Request("hidKeihiKubun") %>"></TD></TR>
	<%select case Request("hidYosanKubun")
	case "0" 
		apstrTemp = ""
	case "1"
		apstrTemp = "固定"
	case "2"
		apstrTemp = "比率"
	case "3"
		apstrTemp = "入力"
	end select%>
	<TR id="hidden3">
	    <TD bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>予算区分</FONT></TD>
	    <TD noWrap width=245px height=27px bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = apstrTemp %></LABEL>
			<INPUT type="hidden" name="hidYosanKubun" value="<% = Request("hidYosanKubun") %>"></TD></TR>	
	<TR id="hidden4">
	    <TD bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>比率</FONT></TD>
	    <TD noWrap width=245px height=27px bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = Request("hidRiritsu") %></LABEL>
			<INPUT type="hidden" name="hidRiritsu" value="<% = Request("hidRiritsu") %>"></TD></TR>	
	<tr id="hidden5">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white" height=27px>管理費区分</font></td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" height=27px>
		<%select case Request("hidJinkenhiKbn")
		case "1"
			apstrTemp = "社員"
		case "2"
			apstrTemp = "PA"
		case "3"
			apstrTemp = "全員"
		case else
			apstrTemp = "指定なし"
		end select%>
		
		<%select case Request("hidKanrihiKbn")%>
		<%case "1" %>
			&nbsp;人件費&nbsp;&nbsp;&nbsp;<% = apstrTemp %>
		<%case "0" %>
			&nbsp;販売管理費
		<%case else %>
			　
		<%end select%>
			<INPUT type="hidden" name="hidKanrihiKbn" value="<% = Request("hidKanrihiKbn") %>">
			<INPUT type="hidden" name="hidJinkenhiKbn" value="<% = Request("hidJinkenhiKbn") %>">		
		</td>
	</tr> 
	<tr id="hidden6">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" height=27px><font color="white">行番号</font></td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" height=27px>&nbsp;<% = Request("hidGyoNo") %>
			<INPUT type="hidden" name="hidGyoNo" value="<% = Request("hidGyoNo") %>">
		</td>
	</tr> 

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
<script Language="JavaScript">
<!--
function asVisibleNo()
{
	hidden1.style.display="none"
	hidden1.style.visibility="hidden"
	hidden2.style.display="none"
	hidden2.style.visibility="hidden"
	hidden3.style.display="none"
	hidden3.style.visibility="hidden"
	hidden4.style.display="none"
	hidden4.style.visibility="hidden"
	hidden5.style.display="none"
	hidden5.style.visibility="hidden"
	hidden6.style.display="none"
	hidden6.style.visibility="hidden"

}
-->
</script>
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
'*  更新履歴　: 2008/03/03 Ver 001 版数を001とする  by 姫原
'************************************************************************
Dim apstrKubun

	afTourokuChk = true
	
	'データベース接続
	call cfConnectDatabase
	
	'データ重複チェック
	xStr ="select 科目CD from M_小口現金科目" 
	xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 科目CD = " & Request("hidKamokuCd")
	objRS.Open xStr,objConn
	if objRS.EOF=false then
		afTourokuChk = false
		%>
		<BODY>
			<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%><TR align=center><TD NOWRAP align=center>
			<CENTER><FONT color=red><STRONG>科目コード「<% = Request("hidKamokuCd") %>」はすでに登録済みです</STRONG></FONT>
			<P>
			<FORM action="meisai.asp" method="post" target="fraMeisai" id=form1 name=form1>
				<INPUT type="hidden" name="hidPhase" value="3">
				<INPUT type="hidden" name=hidKamokuCd value="<% = Request("hidKamokuCd") %>">
				<INPUT type="hidden" name=hidKamokuNm value="<% = Request("hidKamokuNm") %>">
				<input type="hidden" name="hidSyukeiKubun" value="<% = Request("hidSyukeiKubun") %>">
				<input type="hidden" name="hidSyukeiKamoku" value="<% = Request("hidSyukeiKamoku") %>">
				<input type="hidden" name="hidKeihiKubun" value="<% = Request("hidKeihiKubun") %>">
				<input type="hidden" name="hidYosanKubun" value="<% = Request("hidYosanKubun") %>">
				<input type="hidden" name="hidRiritsu" value="<% = Request("hidRiritsu") %>">
				<input type="hidden" name="hidKanrihiKbn" value="<% = Request("hidKanrihiKbn") %>">
				<input type="hidden" name="hidJinkenhiKbn" value="<% = Request("hidJinkenhiKbn") %>">
				<input type="hidden" name="hidGyoNo" value="<% = Request("hidGyoNo") %>">
				<INPUT type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id=reset1 name=reset1></FORM></CENTER></TD></TR>
			</TABLE>
		</BODY>
		</HTML>
		<%
		'データベース接続解除
		call cfCloseDatabase
		exit function
	end if
	objRS.Close
	
	'データ重複チェック
	if Request("hidJinkenhiKbn") = 1 or Request("hidJinkenhiKbn") = 2 then
		xStr ="select 科目CD from M_小口現金科目" 
		xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 人件費明細区分 = " & Request("hidJinkenhiKbn")
		objRS.Open xStr,objConn
	
		if objRS.EOF=false then
			afTourokuChk = false
			
			apstrKubun = ""
			if Request("hidJinkenhiKbn") = 1 then
				apstrKubun = "社員"
			end if
			if Request("hidJinkenhiKbn") = 2 then
				apstrKubun = "PA"		
			end if
			
			%>
			<BODY>
				<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%><TR align=center><TD NOWRAP align=center>
				<CENTER><FONT color=red><STRONG>管理費区分:<% = apstrKubun %>人件費はすでに登録済みです</STRONG></FONT>
				<P>
				<FORM action="meisai.asp" method="post" target="fraMeisai" id=form1 name=form1>
					<INPUT type="hidden" name="hidPhase" value="3">
					<INPUT type="hidden" name=hidKamokuCd value="<% = Request("hidKamokuCd") %>">
					<INPUT type="hidden" name=hidKamokuNm value="<% = Request("hidKamokuNm") %>">
					<input type="hidden" name="hidSyukeiKubun" value="<% = Request("hidSyukeiKubun") %>">
					<input type="hidden" name="hidSyukeiKamoku" value="<% = Request("hidSyukeiKamoku") %>">
					<input type="hidden" name="hidKeihiKubun" value="<% = Request("hidKeihiKubun") %>">
					<input type="hidden" name="hidYosanKubun" value="<% = Request("hidYosanKubun") %>">
					<input type="hidden" name="hidRiritsu" value="<% = Request("hidRiritsu") %>">
					<input type="hidden" name="hidKanrihiKbn" value="<% = Request("hidKanrihiKbn") %>">
					<input type="hidden" name="hidJinkenhiKbn" value="<% = Request("hidJinkenhiKbn") %>">
					<input type="hidden" name="hidGyoNo" value="<% = Request("hidGyoNo") %>">
					<INPUT type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id=reset1 name=reset1></FORM></CENTER></TD></TR>
				</TABLE>
			</BODY>
			</HTML>
			<%
			'データベース接続解除
			call cfCloseDatabase
			exit function
		end if
		objRS.Close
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
'*  更新履歴　: 2008/03/03 Ver 001 版数を001とする  by 姫原
'************************************************************************
Dim apstrKubun

	afKoushinChk = true

	'データベース接続
	call cfConnectDatabase
	
	'データ削除チェック
	xStr ="select 科目CD from M_小口現金科目" 
	xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 科目CD = " & Request("hidKamokuCd")
	objRS.Open xStr,objConn
	if objRS.EOF then
		afKoushinChk = false
		%>
		<BODY>
			<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%>
			<TR align=center>
				<TD NOWRAP align=center>
				<CENTER>
					<FONT color=red><STRONG>科目コード「<% = Request("hidKamokuCd") %>」は、ユーザにより<BR>
				すでにデータが削除されています</STRONG></FONT>	</CENTER></TD></TR>
			</TABLE>
			</BODY>
		</HTML>
		<%
		'データベース接続解除
		call cfCloseDatabase
		exit function
	end if
	objRS.Close
	
	'データ重複チェック
	if Request("hidJinkenhiKbn") = 1 or Request("hidJinkenhiKbn") = 2 then
		xStr ="select 科目CD from M_小口現金科目" 
		xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 人件費明細区分 = " & Request("hidJinkenhiKbn")
		xStr = xStr & " and 科目CD <> " & Request("hidKamokuCd")
		objRS.Open xStr,objConn
	
		if objRS.EOF=false then
			afKoushinChk = false
			
			apstrKubun = ""
			if Request("hidJinkenhiKbn") = 1 then
				apstrKubun = "社員"
			end if
			if Request("hidJinkenhiKbn") = 2 then
				apstrKubun = "PA"		
			end if
			
			%>
			<BODY>
				<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%><TR align=center><TD NOWRAP align=center>
				<CENTER><FONT color=red><STRONG>管理費区分:<% = apstrKubun %>人件費はすでに登録済みです</STRONG></FONT>
				<P>
				<FORM action="meisai.asp" method="post" target="fraMeisai" id=form1 name=form1>
					<INPUT type="hidden" name="hidPhase" value="1">
					<INPUT type="hidden" name=hidKamokuCd value="<% = Request("hidKamokuCd") %>">
					<INPUT type="hidden" name=hidKamokuNm value="<% = Request("hidKamokuNm") %>">
					<input type="hidden" name="hidSyukeiKubun" value="<% = Request("hidSyukeiKubun") %>">
					<input type="hidden" name="hidSyukeiKamoku" value="<% = Request("hidSyukeiKamoku") %>">
					<input type="hidden" name="hidKeihiKubun" value="<% = Request("hidKeihiKubun") %>">
					<input type="hidden" name="hidYosanKubun" value="<% = Request("hidYosanKubun") %>">
					<input type="hidden" name="hidRiritsu" value="<% = Request("hidRiritsu") %>">
					<input type="hidden" name="hidKanrihiKbn" value="<% = Request("hidKanrihiKbn") %>">
					<input type="hidden" name="hidJinkenhiKbn" value="<% = Request("hidJinkenhiKbn") %>">
					<input type="hidden" name="hidGyoNo" value="<% = Request("hidGyoNo") %>">
					<INPUT type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id=reset1 name=reset1></FORM></CENTER></TD></TR>
				</TABLE>
			</BODY>
			</HTML>
			<%
			'データベース接続解除
			call cfCloseDatabase
			exit function
		end if
		objRS.Close
	end if
	
	'データベース接続解除
	call cfCloseDatabase
end function
%>

