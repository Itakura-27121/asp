<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../../common/include.asp"-->

<!-- Revision 1.0.0 2002/02/13 -->

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<TITLE></TITLE>
<LINK rel="StyleSheet" type="text/css" href="../<% = SUBWIN_STYLESHEET %>">
</HEAD>

<%
	Dim agvalTblData()		'検索結果データ
	Dim agintRcdNum			'レコードナンバー
	Dim agintTotalData		'検索データ総数
	Dim agintResultFlg      '検索結果フラグ
	Dim agintIndex			'カウンタ
	
	dim agstrMenuKbn		'検索条件・引数(ﾒﾆｭｰ・半製品区分)
	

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
	dim apintSyokuzai_From		'検索条件(ﾒﾆｭｰまたは食材CDFROM)
	dim apintSyokuzai_To		'検索条件(ﾒﾆｭｰまたは食材CDTO)
	dim apstrSyokuzai_Nm		'検索条件(ﾒﾆｭｰまたは食材名称)
	dim apstrTenpoCd			'検索条件・引数(店舗ｺｰﾄﾞ)
	dim apstrGyotaiCd			'検索条件・引数(業態ｺｰﾄﾞ)
	dim apstrMenuBmn			'検索条件・引数(ﾒﾆｭｰ部門ｺｰﾄﾞ)

	dim apstrSQL				'SQL文格納変数
	
	'検索食材CD
	apintSyokuzai_From = Request("txtFrom")
	apintSyokuzai_To = Request("txtTo")
	'検索食材名
	if Request("txtKana")="" then
		apstrSyokuzai_Nm = ""
	else
		apstrSyokuzai_Nm = Request("txtKana")
	end if

	'引継情報
	agstrMenuKbn = Request.QueryString("cgstrMenuKbn")
	apstrTenpoCd = Request.QueryString("cgstrTenpoCd")
	apstrGyotaiCd = Request.QueryString("cgstrGyotaiCd")

	'ﾒﾆｭｰ検索時はﾒﾆｭｰ部門CD
	if cint(agstrMenuKbn) = 0 then
		apstrMenuBmn = Request("SelMenuBmn")
	end if

	'ﾒﾆｭｰ検索時
	if cint(agstrMenuKbn) = 0 then
		apstrSQL = "SELECT M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD, M_店舗ﾒﾆｭｰ.ﾒﾆｭｰ名称, M_店舗ﾒﾆｭｰ.売価, M_店舗ﾒﾆｭｰ.原価"
		apstrSQL = apstrSQL & " FROM M_店舗ﾒﾆｭｰ"
		
		apstrSQL = apstrSQL & " INNER JOIN "
		apstrSQL = apstrSQL & " (SELECT M_レシピ.企業CD,M_レシピ.業態CD,M_レシピ.ﾒﾆｭｰCD"
		apstrSQL = apstrSQL & " FROM M_レシピ "
		apstrSQL = apstrSQL & " GROUP BY M_レシピ.企業CD,M_レシピ.業態CD,M_レシピ.ﾒﾆｭｰCD) as R " 
		apstrSQL = apstrSQL & " ON M_店舗ﾒﾆｭｰ.企業CD = R.企業CD "
		apstrSQL = apstrSQL & " AND M_店舗ﾒﾆｭｰ.業態CD = R.業態CD "
		apstrSQL = apstrSQL & " AND CONVERT(varchar,M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD) = R.ﾒﾆｭｰCD "		
		
		apstrSQL = apstrSQL & " WHERE (M_店舗ﾒﾆｭｰ.企業CD=" & Session("wk_ComCD") & ") "
		apstrSQL = apstrSQL & " AND (M_店舗ﾒﾆｭｰ.店舗CD=" & apstrTenpoCd & ") " 
		apstrSQL = apstrSQL & " AND (M_店舗ﾒﾆｭｰ.業態CD=" & apstrGyotaiCd & ") " 
		'ﾒﾆｭｰ部門CD
		if (apstrMenuBmn <> "NOSELECT") then
			apstrSQL = apstrSQL & " AND (M_店舗ﾒﾆｭｰ.ﾒﾆｭｰ部門CD=" & apstrMenuBmn & ") " 
		end if
		'ﾒﾆｭｰCD FROM・TO
		if (apintSyokuzai_From <> "") then
			apstrSQL = apstrSQL & " and M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD >= '" & apintSyokuzai_From & "'"
		end if
		if (apintSyokuzai_To <> "") then
			apstrSQL = apstrSQL & " and M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD <= '" & apintSyokuzai_To & "'"
		end if
		'企業食材名称
		if apstrSyokuzai_Nm <> "" then
			apstrSQL = apstrSQL & " and M_店舗ﾒﾆｭｰ.ﾒﾆｭｰ名称 like '%" & apstrSyokuzai_Nm & "%'"
		end if
		'Order句
		apstrSQL = apstrSQL & " ORDER BY M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD "
	else
		apstrSQL = "SELECT M_企業食材.企業食材CD, M_企業食材.企業食材名称, 0, M_企業食材.半製品原価"
		apstrSQL = apstrSQL & " FROM M_企業食材" 
		
		apstrSQL = apstrSQL & " INNER JOIN "
		apstrSQL = apstrSQL & " (SELECT M_レシピ.企業CD,M_レシピ.業態CD,M_レシピ.ﾒﾆｭｰCD"
		apstrSQL = apstrSQL & " FROM M_レシピ "
		apstrSQL = apstrSQL & " GROUP BY M_レシピ.企業CD,M_レシピ.業態CD,M_レシピ.ﾒﾆｭｰCD) as R " 
		apstrSQL = apstrSQL & " ON M_企業食材.企業CD = R.企業CD "
		apstrSQL = apstrSQL & " AND M_企業食材.企業食材CD = R.ﾒﾆｭｰCD "		
		apstrSQL = apstrSQL & " AND R.業態CD =" & apstrGyotaiCd
		
		apstrSQL = apstrSQL & " WHERE (M_企業食材.企業CD=" & Session("wk_ComCD") & ") "
		apstrSQL = apstrSQL & " AND (M_企業食材.半製品区分=1) " 
		'ﾒﾆｭｰCD FROM・TO
		if (apintSyokuzai_From <> "") then
			apstrSQL = apstrSQL & " and M_企業食材.企業食材CD >= '" & apintSyokuzai_From & "'"
		end if
		if (apintSyokuzai_To <> "") then
			apstrSQL = apstrSQL & " and M_企業食材.企業食材CD <= '" & apintSyokuzai_To & "'"
		end if
		'企業食材名称
		if apstrSyokuzai_Nm <> "" then
			apstrSQL = apstrSQL & " and M_企業食材.企業食材名称 like '%" & apstrSyokuzai_Nm & "%'"
		end if
		'Order句
		apstrSQL = apstrSQL & " ORDER BY M_企業食材.企業食材CD "
	end if
	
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
'*  更新履歴　: 2002/02/13 Ver 001 版数を001とする  by nakamoto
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

function fncSetValue(apstrSyokuzaiCd,apstrSyokuzaiNm,apstrBaika,apstrGenka){
	parent.close();
	<%=Request("cgstrProc") %>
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
'*  更新履歴　: 2002/02/13 Ver 001 版数を001とする  by nakamoto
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
	<%if agstrMenuKbn = "0" then%>
			<FONT color=white>メニュー名称</FONT>
	<%else%>
			<FONT color=white>食材名称</FONT>
	<%end if%>
	</TD>
	</TR>
	<%
	apintIndex = 0
	Do until apintIndex> ubound(agvalTblData,2) 
		%>
		<TR bgcolor=<% = SUBWIN_TABLE_FIELD %>>
			<!--食材CD-->
			<TD width=100px align=right>
				<a href="JavaScript:fncSetValue('<%= agvalTblData(0,apintIndex) %>','<%= agvalTblData(1,apintIndex) %>','<%= agvalTblData(2,apintIndex) %>','<%= agvalTblData(3,apintIndex) %>')">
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
'*  更新履歴　: 2002/02/13 Ver 001 版数を001とする  by nakamoto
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
'*  更新履歴　: 2002/02/13 Ver 001 版数を001とする  by nakamoto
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
'*  更新履歴　: 2002/02/13 Ver 001 版数を001とする  by nakamoto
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
%>

		<FORM action="body.asp?cgstrMenuKbn=<%=Request.QueryString("cgstrMenuKbn")%>
							  &cgstrTenpoCd=<%=Request.QueryString("cgstrTenpoCd")%>
							  &cgstrGyotaiCd=<%=Request.QueryString("cgstrGyotaiCd")%>
							  &cgstrProc=<%=Request.QueryString("cgstrProc")%>" method="post" name="beforedata" target="fraBody">
		<INPUT type="hidden" name="hidKensakuHoukou" value=2>
		<INPUT type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
		<INPUT type="hidden" name="selHyoujiKensuList" value="<% = Request("selHyoujiKensuList") %>">
		<INPUT type="hidden" name="txtFrom" value="<% = Request("txtFrom") %>">
		<INPUT type="hidden" name="txtTo" value="<% = Request("txtTo") %>">
		<INPUT type="hidden" name="txtKana" value="<% = Request("txtKana") %>">
		<INPUT type="hidden" name="SelMenuBmn" value="<% = Request("SelMenuBmn") %>">
		</FORM>
<%
End Sub
%>
<%
Sub asEditNext()
%>
		<FORM action="body.asp?cgstrMenuKbn=<%=Request.QueryString("cgstrMenuKbn")%>
							  &cgstrTenpoCd=<%=Request.QueryString("cgstrTenpoCd")%>
							  &cgstrGyotaiCd=<%=Request.QueryString("cgstrGyotaiCd")%>
							  &cgstrProc=<%=Request.QueryString("cgstrProc")%>" method="post" name="nextdata" target="fraBody">
		<INPUT type="hidden" name="hidKensakuHoukou" value=1>
		<INPUT type="hidden" name="hidRcdNumber" value=<% = agintRcdNum %>>
		<INPUT type="hidden" name="selHyoujiKensuList" value=<% = Request("selHyoujiKensuList") %>>
		<INPUT type="hidden" name="txtFrom" value=<% = Request("txtFrom") %>>
		<INPUT type="hidden" name="txtTo" value=<% = Request("txtTo") %>>
		<INPUT type="hidden" name="txtKana" value=<% = Request("txtKana") %>>
		<INPUT type="hidden" name="SelMenuBmn" value="<% = Request("SelMenuBmn") %>">
		</FORM>
<%
End Sub
%>
