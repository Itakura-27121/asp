<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../common/include.asp"-->

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = SUBWIN_STYLESHEET %>">
</HEAD>


<%
	Dim agvalTblData()		'検索結果データ
	Dim agintRcdNum			'レコードナンバー
	Dim agintTotalData		'検索データ総数
	Dim agintResultFlg      '検索結果フラグ
	Dim agintIndex			'カウンタ
	Dim aglngKigyoCd
	Dim aglngBumonCd
	Dim agintTenpoCd
	dim agstrDate			'日付
	
	aglngKigyoCd=Request("hidKigyoCd")
	aglngBumonCd=Request("selBumon")
	agintTenpoCd = Request("hidTenpoCd")
	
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
	dim apinttenpomenu_From		'検索条件(社員FROM)
	dim apinttenpomenu_To		'検索条件(社員TO)
	dim apstrtenpomenu_Nm		'検索条件(社員名称)
	dim apstrSQL			'SQL文格納変数
	dim apstrTemp()
	dim apintTemp

	
	apinttenpomenu_From = Request("txtFrom")
	apinttenpomenu_To = Request("txtTo")
	
	if Request("txtKana")="" then
		apstrtenpomenu_Nm = ""
	else
		apstrtenpomenu_Nm = Request("txtKana")
	end if
	
	'SQL文
	apstrSQL = "select ﾒﾆｭｰCD,ﾒﾆｭｰ名称 from M_店舗ﾒﾆｭｰ where 企業CD = " & aglngKigyoCd
	apstrSQL = apstrSQL & " and 店舗CD = " & agintTenpoCd
	if apinttenpomenu_From <> "" then
		apstrSQL = apstrSQL & " and ﾒﾆｭｰCD >= '" & apinttenpomenu_From & "'"
	end if
	if apinttenpomenu_To <> "" then
		apstrSQL = apstrSQL & " and ﾒﾆｭｰCD <= '" & apinttenpomenu_To & "'"
	end if

	if apstrtenpomenu_Nm <> "" then
		apstrSQL = apstrSQL & " and ﾒﾆｭｰ名称 like '%" & apstrtenpomenu_Nm & "%'"
	end if
	
	if not aglngBumonCd = "NOSELECT" then
		apstrSQL = apstrSQL & " AND ﾒﾆｭｰ部門CD = " & aglngBumonCd
	end if	
	
	apstrSQL = apstrSQL & " order by ﾒﾆｭｰCD"
	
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

<script language="JavaScript">
<!--
function fncSetValue(itenpomenuCd,itenpomenuNm){
	var inttenpomenuCd		//社員コード
	var strtenpomenuNm		//社員名称
		
	inttenpomenuCd = itenpomenuCd;
	strtenpomenuNm = itenpomenuNm;
		
	parent.opener.document.<%= Request("hidCtrl") %>.value=inttenpomenuCd;
	parent.opener.document.<%= Request("hidCtrl") %>.focus();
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
	<table WIDTH="310px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = SUBWIN_TABLE_BORDERCOLOR %> 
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
	<table WIDTH="310px" height=20px ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = SUBWIN_TABLE_BORDERCOLOR %> 
	bordercolordark=<% = SUBWIN_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>>
	<TR>
	<TD width=104px height=15px align=center bgcolor=<% = SUBWIN_TABLE_TITLE %>><FONT color=white>コード</FONT></TD>
	<TD width=200px height=15px align=center bgcolor=<% = SUBWIN_TABLE_TITLE %>><FONT color=white>名称</FONT></TD>
	</TR>
	<%
	apintIndex = 0
	Do until apintIndex> ubound(agvalTblData,2) 
		%>
		<TR bgcolor=<% = SUBWIN_TABLE_FIELD %>>
			<!--ﾒﾆｭｰCD-->
			<TD width=104px align=right><A href="JavaScript:fncSetValue('<%= agvalTblData(0,apintIndex) %>','<%= agvalTblData(1,apintIndex) %>')"><% = agvalTblData(0,apintIndex) %></a></TD>
			<!--ﾒﾆｭｰ名称-->
			<TD width=200px><A href="JavaScript:fncSetValue('<%= agvalTblData(0,apintIndex) %>','<%= agvalTblData(1,apintIndex) %>')"><% = cfSetSpace(agvalTblData(1,apintIndex)) %></a></TD>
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
		<FORM action="body.asp" method="post" name="beforedata" target="fraBody">
		<INPUT type="hidden" name="hidTenpoCd" value=<%=Request("hidTenpoCd")%>>
		<INPUT type="hidden" name="hidKigyoCd" value=<%=Request("hidKigyoCd")%>>
		<INPUT type="hidden" name="hidKensakuHoukou" value=2>
		<INPUT type="hidden" name="hidRcdNumber" value=<% = agintRcdNum %>>
		<INPUT type="hidden" name="selHyoujiKensuList" value=<% = Request("selHyoujiKensuList") %>>
		<INPUT type="hidden" name="txtFrom" value=<% = Request("txtFrom") %>>
		<INPUT type="hidden" name="txtTo" value=<% = Request("txtTo") %>>
		<INPUT type="hidden" name="txtKana" value=<% = Request("txtKana") %>>
		<input type="hidden" name="selBumon" value="<%=aglngBumonCd%>">
		<input type="hidden" name="hidCtrl" value="<%=request("hidCtrl")%>">
		</FORM>
<%
End Sub
%>

<%
Sub asEditNext()
%>
		<FORM action="body.asp" method="post" name="nextdata" target="fraBody">
		<INPUT type="hidden" name="hidTenpoCd" value=<%=Request("hidTenpoCd")%>>
		<INPUT type="hidden" name="hidKigyoCd" value=<%=Request("hidKigyoCd")%>>
		<INPUT type="hidden" name="hidKensakuHoukou" value=1>
		<INPUT type="hidden" name="hidRcdNumber" value=<% = agintRcdNum %>>
		<INPUT type="hidden" name="selHyoujiKensuList" value=<% = Request("selHyoujiKensuList") %>>
		<INPUT type="hidden" name="txtFrom" value=<% = Request("txtFrom") %>>
		<INPUT type="hidden" name="txtTo" value=<% = Request("txtTo") %>>
		<INPUT type="hidden" name="txtKana" value=<% = Request("txtKana") %>>
		<input type="hidden" name="selBumon" value="<%=aglngBumonCd%>">
		<input type="hidden" name="hidCtrl" value="<%=request("hidCtrl")%>">
		</FORM>
<%
End Sub
%>
