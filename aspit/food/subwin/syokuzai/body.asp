<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../common/include.asp"-->

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<TITLE></TITLE>
<LINK rel="StyleSheet" type="text/css" href="<% = SUBWIN_STYLESHEET %>">
</HEAD>


<%
	Dim agvalTblData()		'検索結果データ
	Dim agintRcdNum			'レコードナンバー
	Dim agintTotalData		'検索データ総数
	Dim agintResultFlg      '検索結果フラグ
	Dim agintIndex			'カウンタ
	dim apstrSQL				'SQL文格納変数
	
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
	dim apintSyokuzai_From		'検索条件(食材CDFROM)
	dim apintSyokuzai_To		'検索条件(食材CDTO)
	dim apstrSyokuzai_Nm		'検索条件(食材名称)
	dim apstrNohinbi			'検索条件・引数(納品日)
	dim apstrSiireCd			'検索条件・引数(仕入先CD)

	dim apstrOldCd				'旧コード名称
	dim apstrNewCd				'新コード名称
	
	apintSyokuzai_From = Request("txtFrom")

	apintSyokuzai_To = Request("txtTo")
	
	if Request("txtKana")="" then
		apstrSyokuzai_Nm = ""
	else
		apstrSyokuzai_Nm = Request("txtKana")
	end if

	if Request.QueryString("cgstrNohinbiY")="" then
		apstrNohinbi = ""
	else
		apstrNohinbi = cfFormatDate(Request.QueryString("cgstrNohinbiY"),Request.QueryString("cgstrNohinbiM"),Request.QueryString("cgstrNohinbiD"))
	end if

	if Request.QueryString("cgintSiireCd")="" then
		apstrSiireCd = ""
	else
		apstrSiireCd = Request.QueryString("cgintSiireCd")
	end if

	if (Request.QueryString("cgintFlg")=0) then
		'★発注入力★
		'---- レイアウト変更対応 2001/05/16 by Shido.
		'apstrOldCd = "VM_企業店舗食材.旧仕入先CD"
		'apstrNewCd = "VM_企業店舗食材.新仕入先CD"
		apstrOldCd = "VM_企業店舗食材.仕入先CD"
		apstrNewCd = "VM_企業店舗食材.仕入先CD"
		'----------------------- 2001/05/16 by Shido.
	else
		'☆振替入力☆
		apstrOldCd = "VM_企業店舗食材.配送部門CD"
		apstrNewCd = "VM_企業店舗食材.配送部門CD"
	end if
	
	
	
	'■--------旧--------■
	apstrSQL = "select VM_企業店舗食材.企業食材CD, VM_企業店舗食材.企業食材名称, VM_企業店舗食材.仕入先CD,VM_企業店舗食材.業者食材CD"
	apstrSQL = apstrSQL & " FROM VM_企業店舗食材"
	apstrSQL = apstrSQL & " WHERE VM_企業店舗食材.企業CD= " & Session("wk_ComCD") & ""	
	
	'企業食材CD・FROM
	if (apintSyokuzai_From <> "") then
		apstrSQL = apstrSQL & " and VM_企業店舗食材.企業食材CD >= '" & apintSyokuzai_From & "'"
	end if

	'企業食材CD・TO
	if (apintSyokuzai_To <> "") then
		apstrSQL = apstrSQL & " and VM_企業店舗食材.企業食材CD <= '" & apintSyokuzai_To & "'"
	end if

	'納品日＆仕入先CD
	if (apstrNohinbi <> "") and (apstrSiireCd <> "") then
		apstrSQL = apstrSQL & " and VM_企業店舗食材.新仕入先開始日 > '" & apstrNohinbi & "'"
		apstrSQL = apstrSQL & " and " & apstrOldCd & " = " & apstrSiireCd
	end if

	'企業食材名称
	if apstrSyokuzai_Nm <> "" then
		apstrSQL = apstrSQL & " and VM_企業店舗食材.企業食材名称 like '%" & apstrSyokuzai_Nm & "%'"
	end if
	apstrSQL = apstrSQL & " group by VM_企業店舗食材.企業食材CD, VM_企業店舗食材.企業食材名称, VM_企業店舗食材.仕入先CD,VM_企業店舗食材.業者食材CD "

	'■--------新--------■
	apstrSQL = apstrSQL & " Union select VM_企業店舗食材.企業食材CD, VM_企業店舗食材.企業食材名称,VM_企業店舗食材.仕入先CD,VM_企業店舗食材.業者食材CD"
	apstrSQL = apstrSQL & " FROM VM_企業店舗食材"
	apstrSQL = apstrSQL & " WHERE VM_企業店舗食材.企業CD= " & Session("wk_ComCD") & ""	
	
	'企業食材CD・FROM
	if (apintSyokuzai_From <> "") then
		apstrSQL = apstrSQL & " and VM_企業店舗食材.企業食材CD >= '" & apintSyokuzai_From & "'"
	end if

	'企業食材CD・TO
	if (apintSyokuzai_To <> "") then
		apstrSQL = apstrSQL & " and VM_企業店舗食材.企業食材CD <= '" & apintSyokuzai_To & "'"
	end if

	'納品日＆仕入先CD
	if (apstrNohinbi <> "") and (apstrSiireCd <> "") then
		apstrSQL = apstrSQL & " and VM_企業店舗食材.新仕入先開始日 <= '" & apstrNohinbi & "'"
		apstrSQL = apstrSQL & " and " & apstrNewCd & " = " & apstrSiireCd
	end if

	'企業食材名称
	if apstrSyokuzai_Nm <> "" then
		apstrSQL = apstrSQL & " and VM_企業店舗食材.企業食材名称 like '%" & apstrSyokuzai_Nm & "%'"
	end if
	apstrSQL = apstrSQL & " group by VM_企業店舗食材.企業食材CD, VM_企業店舗食材.企業食材名称, VM_企業店舗食材.仕入先CD,VM_企業店舗食材.業者食材CD "
	
	apstrSQL = apstrSQL & " order by VM_企業店舗食材.企業食材CD"

	
	
	'検索開始レコード位置設定
	agintRcdNum = Request("hidRcdNumber")

	'検索データの取得
	agintResultFlg = cfMkSearchTbl(apstrSQL,Request("hidKensakuHoukou"),CInt(Request("selHyoujiKensuList")),agintRcdNum,agintTotalData,agvalTblData,true)
	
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
'*  更新履歴　: 2001/01/18 Ver 001 版数を001とする  by Yama。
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
		call asKekkaTbl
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
		call asKekkaTbl
		Call asEditBack
		Call asEditNext

		%>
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
		call asKekkaTbl
		Call asEditNext
		%>
		</BODY>
		</HTML>
		<%
	end select %>


<script language="JavaScript">
<!--

function fncSetValue(apstrSyoCd,apstrSyoNm,apstrShiireCd,apstrGyoshokuCd){
	<%=Request("cgstrProc") %>
	parent.close();
}
//-->
</script>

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
'*  更新履歴　: 2001/01/18 Ver 001 版数を001とする  by Yama。
'************************************************************************
Dim apintIndex

	%>

	<table WIDTH="300px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = SUBWIN_TABLE_BORDERCOLOR %> 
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

	<table WIDTH="300px" height=20px ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = SUBWIN_TABLE_BORDERCOLOR %> 
	bordercolordark=<% = SUBWIN_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>>
	<TR>
	<TD width=100px height=15px align=center bgcolor=<% = SUBWIN_TABLE_TITLE %>>
		<FONT color=white>コード</FONT>
	</TD>
	<TD width=200px height=15px align=center bgcolor=<% = SUBWIN_TABLE_TITLE %>>
		<FONT color=white>食材略称</FONT>
	</TD>
	</TR>
	<%
	apintIndex = 0
	Do until apintIndex> ubound(agvalTblData,2) 
		%>
		<TR bgcolor=<% = SUBWIN_TABLE_FIELD %>>
			<!--食材CD-->
			<TD width=100px align=right>
				<a href="JavaScript:fncSetValue('<%= agvalTblData(0,apintIndex) %>','<%= agvalTblData(1,apintIndex) %>',<%= agvalTblData(2,apintIndex) %>,'<%= agvalTblData(3,apintIndex) %>')">
				<% = agvalTblData(0,apintIndex) %></a></TD>
			<!--食材名称-->
			<TD width=200px>
				<a href="JavaScript:fncSetValue('<%= agvalTblData(0,apintIndex) %>','<%= agvalTblData(1,apintIndex) %>','<%= agvalTblData(2,apintIndex) %>','<%= agvalTblData(3,apintIndex) %>')">
				<% = cfSetSpace(agvalTblData(1,apintIndex)) %></a></TD>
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
'*  更新履歴　: 2001/01/18 Ver 001 版数を001とする  by Yama。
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
'*  更新履歴　: 2001/01/18 Ver 001 版数を001とする  by Yama。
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
'*  更新履歴　: 2001/01/18 Ver 001 版数を001とする  by Yama。
'************************************************************************
	'HTML作成
	%>
	<body>
	<center>
	<strong><font color="red">データベースエラー(管理者に問い合わせてください)</font></strong>
	</center>
	</body>
	</html>
	<%
end sub
%>

<%
Sub asEditBack()
%>

		<FORM action="body.asp?cgintSiireCd=<%=Request.QueryString("cgintSiireCd")%>&cgstrNohinbiY=<%=Request.QueryString("cgstrNohinbiY")%>&cgstrNohinbiM=<%=Request.QueryString("cgstrNohinbiM")%>&cgstrNohinbiD=<%=Request.QueryString("cgstrNohinbiD")%>&cgintFlg=<%=Request.QueryString("cgintFlg")%>" method="post" name="beforedata" target="fraBody">
		<INPUT type="hidden" name="hidKensakuHoukou" value=2>
		<INPUT type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
		<INPUT type="hidden" name="selHyoujiKensuList" value="<% = Request("selHyoujiKensuList") %>">
		<INPUT type="hidden" name="txtFrom" value="<% = Request("txtFrom") %>">
		<INPUT type="hidden" name="txtTo" value="<% = Request("txtTo") %>">
		<INPUT type="hidden" name="txtKana" value="<% = Request("txtKana") %>">
		<INPUT type="hidden" name="cgstrProc" value="<% = Request("cgstrProc") %>">
		</FORM>
<%
End Sub
%>
<%
Sub asEditNext()
%>

		<FORM action="body.asp?cgintSiireCd=<%=Request.QueryString("cgintSiireCd")%>&cgstrNohinbiY=<%=Request.QueryString("cgstrNohinbiY")%>&cgstrNohinbiM=<%=Request.QueryString("cgstrNohinbiM")%>&cgstrNohinbiD=<%=Request.QueryString("cgstrNohinbiD")%>&cgintFlg=<%=Request.QueryString("cgintFlg")%>" method="post" name="nextdata" target="fraBody">
		<INPUT type="hidden" name="hidKensakuHoukou" value=1>
		<INPUT type="hidden" name="hidRcdNumber" value=<% = agintRcdNum %>>
		<INPUT type="hidden" name="selHyoujiKensuList" value=<% = Request("selHyoujiKensuList") %>>
		<INPUT type="hidden" name="txtFrom" value=<% = Request("txtFrom") %>>
		<INPUT type="hidden" name="txtTo" value=<% = Request("txtTo") %>>
		<INPUT type="hidden" name="txtKana" value=<% = Request("txtKana") %>>
		<INPUT type="hidden" name="cgstrProc" value=<% = Request("cgstrProc") %>>
		</FORM>
<%
End Sub
%>
