<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../common/include.asp"-->

<HTML>
<HEAD>
<%'2001/04/17 METAﾀｸﾞの位置変更　by 林田%>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = SUBWIN_STYLESHEET %>">
</HEAD>

<script language="JavaScript">
<!--
function fncSetValue(iYubinNM,iJyusyo){
	var strJyusyo		//住所
	var strYubinNm		//郵便番号名称

	strYubinNm = iYubinNM;
	strJyusyo = iJyusyo;
	
	parent.opener.document.<%= Request("hidYubin") %>.value=strYubinNm;
	parent.opener.document.<%= Request("hidJyusyo") %>.value=strJyusyo;
	parent.opener.document.<%= Request("hidJyusyo") %>.focus();
	parent.close();
}

//-->
</script>

<%
	Dim agvalTblData()		'検索結果データ
	Dim agintRcdNum			'レコードナンバー
	Dim agintTotalData		'検索データ総数
	Dim agintResultFlg      '検索結果フラグ
	Dim agintIndex			'カウンタ
	Dim agstrSQL
	
	agintRcdNum = request("hidRcdNumber")
	If Request("hidKensakuHoukou") = "" Then
		Call asEditDefault()
	Else
		Call asEditTable()
	End If
%>
<%
Sub asEditDefault()
%>
	<BODY>
	</BODY>
	</HTML>
<%
End Sub
%>
<%
Sub asEditTable()
'************************************************************************
'*  関数名　　: Sub asEditTable() 
'*  版数　　　: 001
'*  機能概要　: データ検索
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/23 Ver 001 版数を001とする  by miyagi
'************************************************************************
	Dim apintJyouken
	Dim apstrJyusyo
	Dim apstrYubin
	Dim apstrShigai
	
	apstrYubin = request("txtYubin")
	apstrJyusyo = request("txtJyusyo")
	
	agstrSQL = "select 新郵便番号,上位住所,町域名 from M_住所 "
	
	if apstrYubin <> "" then 
		agstrSQL = agstrSQL & " where (新郵便番号 like '" & apstrYubin & "%' or 旧郵便番号 like '" & apstrYubin & "%') "
		if apstrJyusyo <> "" then agstrSQL = agstrSQL & " and "
	else
		if apstrJyusyo <> "" then agstrSQL = agstrSQL & " where "
	end if
	if apstrJyusyo <> "" then 
		agstrSQL = agstrSQL & " ((上位住所 like '%" & apstrJyusyo & "%' or 町域名 like '%" & apstrJyusyo & "%' "
		agstrSQL = agstrSQL & " or 上位住所 + 町域名 like '%" & apstrJyusyo & "%')) "
	end if
		
	agstrSQl = agstrSQL & " order by 新郵便番号 asc"
	
	'検索データの取得
	agintResultFlg = cfMkSearchTbl(agstrSQL,Request("hidKensakuHoukou"),CInt(Request("selHyoujiKensuList")),agintRcdNum,agintTotalData,agvalTblData,true)
	select case agintResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		call asNullHTML
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		call asDelHTML
	case SQL_NG
	'DBエラー時の処理
		call asErrorHTML		
	case else
	'HTML文作成
		call asEditHTML
	end select
End Sub
%>
<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/23 Ver 001 版数を001とする  by miyagi
'************************************************************************
	'HTML作成
	%>
	<BODY>
	
	<% 
	'ページ判定処理
	select case agintResultFlg
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
		'検索結果データ表示
		call asKekkaTbl
		%>
		</BODY>
		</HTML>
		<%
	case BUTTON_BACK
	'最後のページのときの処理
		%>
		<TABLE WIDTH=100% ALIGN=center BORDER=0 CELLSPACING=0 CELLPADDING=0>
			<TR>
				<TD NOWRAP align=center height=27px valign=top>
				<INPUT type="button" value="前のデータ" id=button1 name=button1 
				onclick=beforedata.submit();></TD>
				<TD NOWRAP align=center height=27px valign=top>
				<INPUT type="button" value="次のデータ" id=button1 name=button1 disabled>
				</TD>
			</TR>
		</TABLE>
		<%
		'検索結果データ表示
		Call asKekkaTbl

		Call asEditBack
		%>
		</BODY>
		</HTML>
		<%
	case BUTTON_BOTH
	'途中のページのときの処理
		%>
		<TABLE WIDTH=100% ALIGN=center BORDER=0 CELLSPACING=0 CELLPADDING=0>
			<TR>
				<TD NOWRAP align=center height=27px valign=top>
				<INPUT type="button" value="前のデータ" id=button1 name=button1
				onclick=beforedata.submit();></TD>
				<TD NOWRAP align=center height=27px valign=top>
				<INPUT type="button" value="次のデータ" id=button1 name=button1
				onclick=nextdata.submit();></TD>
			</TR>
		</TABLE>
		<%
		'検索結果データ表示
		Call asKekkaTbl
		Call asEditBack
		Call asEditNext
		%>
		</FORM>
		</BODY>
		</HTML>
		<%
	case BUTTON_NEXT
		%>
		<TABLE WIDTH=100% ALIGN=center BORDER=0 CELLSPACING=0 CELLPADDING=0>
			<TR>
				<TD NOWRAP align=center height=27px valign=top>
				<INPUT type="button" value="前のデータ" id=button1 name=button1 disabled>
				</TD>
				<TD NOWRAP align=center height=27px valign=top>
				<INPUT type="button" value="次のデータ" id=button1 name=button1 
				onclick=nextdata.submit();></TD>
			</TR>
		</TABLE>
		<%
		'検索結果データ表示
		Call asKekkaTbl
		Call asEditNext
		%>
		</BODY>
		</HTML>
		<%
	end select %>


<%
end sub
%>

<%
Sub asKekkaTbl()
'************************************************************************
'*  関数名　　: Sub KekkaTbl() 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/23 Ver 001 版数を001とする  by miyagi
'************************************************************************
Dim apintIndex

	%>
	<table WIDTH="370px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = SUBWIN_TABLE_BORDERCOLOR %> 
	bordercolordark=<% = SUBWIN_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>>
	<TR ALIGN="center">
		<TD NOWRAP bgcolor=<% = SUBWIN_TABLE_TITLE %> height=15px>
		<FONT color=white>件数：</FONT>
		<FONT color=white><STRONG><% = agintTotalData %></STRONG></FONT>
		<FONT color=white>
		件（<% = agintRcdNum/CInt(Request("selHyoujiKensuList"))+1%> / <% = (agintTotalData + CInt(Request("selHyoujiKensuList"))-1)\CInt(Request("selHyoujiKensuList")) %>ページ）
		</FONT>
		</TD>
	</TR>
	</TABLE>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table WIDTH="370px" height=20px ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = SUBWIN_TABLE_BORDERCOLOR %> 
	bordercolordark=<% = SUBWIN_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>>
	<TR>
	<TD width=70px height=15px align=center bgcolor=<% = SUBWIN_TABLE_TITLE %>><FONT color=white>郵便番号</FONT></TD>
	<TD width=300px height=15px align=center bgcolor=<% = SUBWIN_TABLE_TITLE %>><FONT color=white>住所</FONT></TD>
	</TR>
	<%
	apintIndex = 0
	Do until apintIndex> ubound(agvalTblData,2) 
		%>
		<TR bgcolor=<% = SUBWIN_TABLE_FIELD %>>
			<!--郵便番号-->
			<TD width=70px align=left><A href="JavaScript:fncSetValue('<%=agvalTblData(0,apintIndex)%>','<% = agvalTblData(1,apintIndex) %><% = agvalTblData(2,apintIndex) %>')"><%=agvalTblData(0,apintIndex)%></a></TD>
			<!--住所-->
			<TD width=300px align=left><A href="JavaScript:fncSetValue('<%=agvalTblData(0,apintIndex)%>','<% = agvalTblData(1,apintIndex) %><% = agvalTblData(2,apintIndex) %>')"><% = agvalTblData(1,apintIndex) %><% = agvalTblData(2,apintIndex) %></a></TD>
		</TR>
		<%
		apintIndex = apintIndex + 1
	Loop
	%>
	</TABLE>
	<%
end sub
%>


<%
Sub asNullHTML()
'************************************************************************
'*  関数名　　: Sub asNullHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/23 Ver 001 版数を001とする  by miyagi
'************************************************************************

	'HTML作成
	%>
	<BODY>
	<CENTER>
	<STRONG><FONT color=red>検索データはありませんでした</FONT></STRONG>
	<P>
	</CENTER>
	</BODY>
	</HTML>
	<%
end sub
%>

<%
Sub asDelHTML()
'************************************************************************
'*  関数名　　: Sub asDelHTML() 
'*  版数　　　: 001
'*  機能概要　: ユーザからのデータ削除時の処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/23 Ver 001 版数を001とする  by miyagi
'************************************************************************

	'HTML作成
	%>
	<BODY>
	<CENTER>
	<STRONG><FONT color=red>ユーザによりデータが削除されています。<BR>
	検索をやり直してください。</FONT></STRONG>
	<P>
	</CENTER>
	</BODY>
	</HTML>
	<%
end sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: asErrorHTML 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/23 Ver 001 版数を001とする  by miyagi
'************************************************************************

	'HTML作成
	%>
	<body>
	<center>
	<strong><font color="red">処理がタイムアウトになりました<br>時間をおいて再度実行してください</font></strong>
	</center>
	</body>
	</html>
	<%
end sub
%>
<%
Sub asEditBack()
'************************************************************************
'*  関数名　　: asEditBack 
'*  版数　　　: 001
'*  機能概要　: 前のデータHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/23 Ver 001 版数を001とする  by miyagi
'***********************************************************************
%>
		<FORM action="body.asp" method="post" name="beforedata" target="fraBody">
		<INPUT type="hidden" name="hidYubin" value=<%=Request("hidYubin")%>>
		<INPUT type="hidden" name="hidJyusyo" value=<%=Request("hidJyusyo")%>>
		<INPUT type="hidden" name="hidKensakuHoukou" value="2">
		<INPUT type="hidden" name="hidRcdNumber" value=<% = agintRcdNum %>>
		<INPUT type="hidden" name="selHyoujiKensuList" value=<% = Request("selHyoujiKensuList") %>>
		<input type="hidden" name="rdoHowto" value="<%=request("rdoHowto")%>">
		<input type="hidden" name="selKenmei" value="<%=request("selKenmei")%>">
		<input type="hidden" name="txtShiku" value="<%=request("txtShiku")%>">
		<input type="hidden" name="txtCyoiki" value="<%=request("txtCyoiki")%>">
		<input type="hidden" name="txtYubin" value="<%=request("txtYubin")%>">
		<input type="hidden" name="txtJyusyo" value="<%=request("txtJyusyo")%>">
		</FORM>
<%
End Sub
%>
<%
Sub asEditNext()
'************************************************************************
'*  関数名　　: asEditNext 
'*  版数　　　: 001
'*  機能概要　: 次のデータHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/23 Ver 001 版数を001とする  by miyagi
'***********************************************************************
%>
		<FORM action="body.asp" method="post" name="nextdata" target="fraBody">
		<INPUT type="hidden" name="hidYubin" value=<%=Request("hidYubin")%>>
		<INPUT type="hidden" name="hidJyusyo" value=<%=Request("hidJyusyo")%>>
		<INPUT type="hidden" name="hidKensakuHoukou" value="1">
		<INPUT type="hidden" name="hidRcdNumber" value=<% = agintRcdNum %>>
		<INPUT type="hidden" name="selHyoujiKensuList" value=<% = Request("selHyoujiKensuList") %>>
		<input type="hidden" name="rdoHowto" value="<%=request("rdoHowto")%>">
		<input type="hidden" name="selKenmei" value="<%=request("selKenmei")%>">
		<input type="hidden" name="txtShiku" value="<%=request("txtShiku")%>">
		<input type="hidden" name="txtCyoiki" value="<%=request("txtCyoiki")%>">
		<input type="hidden" name="txtYubin" value="<%=request("txtYubin")%>">
		<input type="hidden" name="txtJyusyo" value="<%=request("txtJyusyo")%>">
		</FORM>
<%
End Sub
%>