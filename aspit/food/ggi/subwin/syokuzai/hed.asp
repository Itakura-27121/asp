<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　　: hed.asp
'*  機能概要　　　: 食材検索入力画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/02/13 Rev 1.0.0 版数を001とする
'*                : 2010/06/01 Rev 10.6.1 単価設定機能追加対応 by宮本
'*                : Rev 13.7.23 初版登録(検索条件追加対応) by森川 
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../../common/include.asp"-->

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<TITLE></TITLE>
<LINK rel="StyleSheet" type="text/css" href="../<% = SUBWIN_STYLESHEET %>">

<SCRIPT Language="JavaScript">
<!--

-->
</SCRIPT>
</HEAD>

<%
	
	'メイン
	call asMain

Sub asMain()

	Dim aglngKigyoCd	'企業コード
	Dim agintKeihiFlg	'経費科目食材表示フラグ(0:True 1:False)
	Dim apstrSQL		'SQL格納変数
	
	'データベース接続
	if cfConnectDatabase=false then
		exit sub
	end if
	
	apstrSQL = "SELECT 経費科目在庫計上区分 FROM M_在庫コントロール "
	apstrSQL = apstrSQL & "WHERE   M_在庫コントロール.企業CD = " & Session("wk_ComCD")
	apstrSQL = apstrSQL & " AND M_在庫コントロール. 経費科目在庫計上区分 = 0"
	
	objRS.Open apstrSQL,objConn
	
	'経費科目食材表示判断
	if err<>0 then
		call csOutputLogTxt(Err.Number, "asMain(hed.asp):" & Err.Description & "【SQL】" & apstrSQL, "Error", "subwin\shokuzai")
		exit sub
	else
		if objRS.EOF then
			agintKeihiFlg = 1
		else
			agintKeihiFlg = 0
		end if
	end if
	
	

	'HTML文作成
%>
<BODY bgcolor="papayawhip">

<FORM action="body.asp?cgstrKaishibi=<%=Request.QueryString("cgstrKaishibi")%>
					  &cgstrTenpoCd=<%=Request.QueryString("cgstrTenpoCd")%>
					  &cgstrBumonCd=<%=Request.QueryString("cgstrBumonCd")%>
					  &cgstrHuriKbn=<%=Request.QueryString("cgstrHuriKbn")%>
					  &cgstrProc=<%=Request.QueryString("cgstrProc")%>" method="post" name="frmSearch" target="fraBody">
	<INPUT type="hidden" name="hidKensakuHoukou" value=0>
	<INPUT type="hidden" name="hidRcdNumber" value="0">
	<table WIDTH="320px" height=20px  BORDER="1" CELLSPACING="1" CELLPADDING="2" 
		bordercolor=<% = SUBWIN_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = SUBWIN_TABLE_BORDERCOLORDARK %> 
		bordercolorlight=<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>  align="center">
		<TR bgcolor=<% = SUBWIN_TABLE_TITLE %>>
			<TD ALIGN="center"><FONT color=white>食材選択</FONT></TD>
		</TR>
	</table>
			
	<table WIDTH="320px" height=20px BORDER="1" CELLSPACING="1" CELLPADDING="2" 
		bordercolor=<% = SUBWIN_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = SUBWIN_TABLE_BORDERCOLORDARK %> 
		bordercolorlight=<% = SUBWIN_TABLE_BORDERCOLORLIGHT %> align="center">
	<tr>
		<td NOWRAP WIDTH="85px" bgcolor=<% = SUBWIN_TABLE_TITLE %> >
			<font color="white">表示件数</font>
		</td>
		<td NOWRAP bgcolor="<% = SUBWIN_TABLE_FIELD %>" >
			<select size="1" id="HyoujiKensuList" name="selHyoujiKensuList" style="WIDTH:45px">
				<option value=5>5</option>
				<option value=10 selected>10</option>
				<option value=15>15</option>
				<option value=20>20</option>
				<option value=25>25</option>
			</select>件
		</td>
	</tr>
	<tr>
		<td NOWRAP WIDTH=85px bgcolor=<% = SUBWIN_TABLE_TITLE %>>
			<FONT color=white>コード</FONT>
		</td>
		<td NOWRAP bgcolor=<% = SUBWIN_TABLE_FIELD %> >
			<INPUT type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 100px" maxlength=13>
			～
			<INPUT type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 100px" maxlength=13>
		</td>
	</tr>
	<tr>
		<td NOWRAP WIDTH=85px bgcolor=<% = SUBWIN_TABLE_TITLE %>><FONT color=white>名称</FONT></td>
		<td NOWRAP bgcolor=<% = SUBWIN_TABLE_FIELD %> >
			＊<INPUT type="text" name="txtKana" style="HEIGHT: 22px; WIDTH: 135px">＊
		</td>
	</tr>
	<%If agintKeihiFlg = 0 Then%>
	<tr>
		<td NOWRAP WIDTH=85px bgcolor=<% = SUBWIN_TABLE_TITLE %>><FONT color=white>経費科目食材</FONT></td>
		<td NOWRAP bgcolor=<% = SUBWIN_TABLE_FIELD %> >
			<input type="radio" value="0" name="rdoChkKeihi" onclick="hidChkKeihi.value=0" checked >含まない
			<input type="radio" value="1" name="rdoChkKeihi" onclick="hidChkKeihi.value=1" >含む
			<input type="hidden" name="hidChkKeihi" value="0">
		</td>
	</tr>
	<%Else%>
	<input type="hidden" name="hidChkKeihi" value="1">
	<%End If%>		
	</table>
	
	<%If SESSION("PROCID") = "GGF030" or SESSION("PROCID") = "GGF310" Then%>
	<p>	
	<table WIDTH="300px" height=20px ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = SUBWIN_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = SUBWIN_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>>
	<tr>
		<td width=62px align=center bgcolor=<% = SUBWIN_TABLE_TITLE %>>
			<FONT color=white>単価</FONT>
		</td>
		<td align=center bgcolor=<% = SUBWIN_TABLE_FIELD %>>
			<input type="radio" value="0" name="rdoChkTanka" onclick="hidChkTanka.value=0" checked >振替単価
			<input type="radio" value="1" name="rdoChkTanka" onclick="hidChkTanka.value=1" >マスタ単価
		</td>
	</tr>
	</table>
	<%End If%>
	<input type="hidden" name="hidProcID" value="<%= SESSION("PROCID")%>">
	<input type="hidden" name="hidChkTanka" value="0">
</FORM>
</BODY>
</HTML>
<%
end sub
%>
