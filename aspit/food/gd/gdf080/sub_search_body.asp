<%@ Language=VBScript %><% Option Explicit %>
<%

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<%
'************************************************************************
'*  ファイル名  : sub_search_body.asp
'*  機能概要    : 企業検索画面（body）を表示
'*  備考        :
'*  更新履歴    : Rev 22.6.15  V2A9-344 ASPIT管理画面のマルチブラウザ対応（s-1153）by 横尾
'************************************************************************
%>
<HTML>
<HEAD>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = GD_STYLESHEET %>">
</HEAD>


<%
	Dim agvalTblData()		'検索結果データ
	Dim agintRcdNum			'レコードナンバー
	Dim agintTotalData		'検索データ総数
	Dim agintResultFlg      '検索結果フラグ
	Dim agintIndex			'カウンタ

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
	dim apintKigyo_From		'検索条件(企業FROM)
	dim apintKigyo_To		'検索条件(企業TO)
	dim apstrKigyo_Nm		'検索条件(企業名称)
	dim apstrSQL			'SQL文格納変数


	apintKigyo_From = Request("txtFrom")
	apintKigyo_To = Request("txtTo")
	apstrKigyo_Nm = Request("txtKana")

	'SELECT
	apstrSQL = " SELECT * FROM "	

	'********①D_請求より取得****************************
	
	'SELECT
	apstrSQL = apstrSQL &  "( SELECT "		
	apstrSQL = apstrSQL & "D_請求.企業区分"
	apstrSQL = apstrSQL & ",D_請求.企業CD AS 企業CD"		
	apstrSQL = apstrSQL & ",CASE WHEN Isnull(D_請求.社名,'')='' THEN "
	apstrSQL = apstrSQL & " (case when D_請求.企業区分 = '3' then M_企業.企業名称 when D_請求.企業区分 = '2' then M_仕入先.仕入先名称  when D_請求.企業区分 = '6' then M_メーカー.メーカー名称 else '' end) "
	apstrSQL = apstrSQL & "	ELSE D_請求.社名 END AS 社名"
	apstrSQL = apstrSQL & ",0 AS 店舗CD"	
	
	'FROM
	apstrSQL = apstrSQL & " FROM D_請求 "		

	apstrSQL = apstrSQL & " LEFT JOIN M_企業 "
	apstrSQL = apstrSQL & " ON M_企業.企業CD = D_請求.企業CD "	

	apstrSQL = apstrSQL & " LEFT JOIN M_仕入先 "
	apstrSQL = apstrSQL & " ON M_仕入先.仕入先CD = D_請求.企業CD "

	apstrSQL = apstrSQL & " LEFT JOIN M_メーカー "
	apstrSQL = apstrSQL & " ON M_メーカー.ASPITメーカーCD = D_請求.企業CD "

	'WHERE
	if Request("hidKbnFlg") = "0" then
		apstrSQL = apstrSQL & " WHERE D_請求.企業区分>=" & Request("hidKbnFlg")
	else
		apstrSQL = apstrSQL & " WHERE D_請求.企業区分=" & Request("hidKbnFlg")
	end if	
	
	'********②D_請求個別より取得****************************	
	apstrSQL = apstrSQL & " union "		
	'SELECT
	apstrSQL = apstrSQL & " SELECT "		
	apstrSQL = apstrSQL & "D_請求個別.企業区分"
	apstrSQL = apstrSQL & ",D_請求個別.企業CD AS 企業CD"		
	apstrSQL = apstrSQL & ",CASE WHEN Isnull(D_請求個別.社名,'')='' THEN "
	apstrSQL = apstrSQL & " (case when D_請求個別.企業区分 = '3' then (CASE WHEN M_店舗.店舗名称 <> '' then M_企業.企業名称 + '【' + M_店舗.店舗名称 + '】' ELSE M_企業.企業名称 END) "
	apstrSQL = apstrSQL & "       when D_請求個別.企業区分 = '2' then (CASE WHEN M_仕入先営業所.営業所名称 <> '' then M_仕入先.仕入先名称 + '【' + M_仕入先営業所.営業所名称 + '】' ELSE M_仕入先.仕入先名称 END) "
	apstrSQL = apstrSQL & "       else '' end) "
	apstrSQL = apstrSQL & "	ELSE D_請求個別.社名 END AS 社名"
	apstrSQL = apstrSQL & ",(case when D_請求個別.企業区分 = '3' then M_店舗.店舗CD "
	apstrSQL = apstrSQL & "       when D_請求個別.企業区分 = '2' then M_仕入先営業所.営業所CD "	
	apstrSQL = apstrSQL & "       else 0 end)  AS 店舗CD"			
	
	'FROM
	apstrSQL = apstrSQL & " FROM D_請求個別 "		

	apstrSQL = apstrSQL & " LEFT JOIN M_企業 "
	apstrSQL = apstrSQL & " ON M_企業.企業CD = D_請求個別.企業CD "	

	apstrSQL = apstrSQL & " LEFT JOIN M_仕入先 "
	apstrSQL = apstrSQL & " ON M_仕入先.仕入先CD = D_請求個別.企業CD "

	apstrSQL = apstrSQL & " LEFT JOIN M_メーカー "
	apstrSQL = apstrSQL & " ON M_メーカー.ASPITメーカーCD = D_請求個別.企業CD "

	apstrSQL = apstrSQL & " LEFT JOIN M_店舗 "
	apstrSQL = apstrSQL & " ON M_店舗.企業CD = D_請求個別.企業CD   and M_店舗.店舗CD = D_請求個別.店舗CD and D_請求個別.企業区分=3 "

	apstrSQL = apstrSQL & " LEFT JOIN M_仕入先営業所 "
	apstrSQL = apstrSQL & " ON M_仕入先営業所.仕入先CD = D_請求個別.企業CD   and M_仕入先営業所.営業所CD = D_請求個別.店舗CD and D_請求個別.企業区分=2 "


	'WHERE
	if Request("hidKbnFlg") = "0" then
		apstrSQL = apstrSQL & " WHERE D_請求個別.企業区分>=" & Request("hidKbnFlg")
		apstrSQL = apstrSQL & " AND D_請求個別.設定区分=2"
	else
		apstrSQL = apstrSQL & " WHERE D_請求個別.企業区分=" & Request("hidKbnFlg")
		apstrSQL = apstrSQL & " AND D_請求個別.設定区分=2"
	end if	


	apstrSQL = apstrSQL & " ) WK_請求 "	
	
	apstrSQL = apstrSQL & " WHERE WK_請求.企業CD>=0"
	if apintKigyo_From <>"" then
		apstrSQL = apstrSQL & " AND WK_請求.企業CD>=" & apintKigyo_From
	end if
	if apintKigyo_To <>"" then
		apstrSQL = apstrSQL & " AND WK_請求.企業CD<=" & apintKigyo_To
	end if	
	
	if apstrKigyo_Nm <> "" then
		apstrSQL = apstrSQL & " and WK_請求.社名 like '%" & apstrKigyo_Nm & "%'"
	end if

	
	'ORDER
	apstrSQL = apstrSQL & " ORDER BY WK_請求.企業CD"


	if Request.QueryString("selKigyo") = "" or Request.QueryString("selKigyo") = "0"then
	else
		apstrSQL = " SELECT "		
		apstrSQL = apstrSQL & "'3'"
		apstrSQL = apstrSQL & ",M_企業選択.企業CD AS 企業CD"		
		apstrSQL = apstrSQL & ",M_企業.企業名称  AS 社名"
		apstrSQL = apstrSQL & ",0 AS 店舗CD"	
	
		'FROM
		apstrSQL = apstrSQL & " FROM M_企業選択 "		

		apstrSQL = apstrSQL & " LEFT JOIN M_企業 "
		apstrSQL = apstrSQL & " ON M_企業.企業CD = M_企業選択.企業CD "	

		'WHERE
		apstrSQL = apstrSQL & " WHERE M_企業選択.仕入先CD=" & Request.QueryString("selKigyo")
        if apintKigyo_From <>"" then
		    apstrSQL = apstrSQL & " AND M_企業選択.企業CD >=" & apintKigyo_From
	    end if
        if apintKigyo_To <>"" then
		    apstrSQL = apstrSQL & " AND M_企業選択.企業CD <=" & apintKigyo_To
	    end if	
	    if apstrKigyo_Nm <> "" then
		    apstrSQL = apstrSQL & " AND M_企業.企業名称 like '%" & apstrKigyo_Nm & "%'"
	    end if
	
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
		call csOutputLogTxt(err.number, "asGetData(hedder.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","gjf060_subkigyo")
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
'*  更新履歴　: 2009/05/14 Ver 9.5.14 新規作成  by katahira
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
function fncSetValue(iKbn,iKigyoCd,iKigyoNm,iTenpoCd){
	var intKbn			//企業区分
	var intKigyoCd		//企業コード
	var strKigyoNm		//企業名称
	var intTenpoCd		//店舗コード

	intKbn = iKbn;
	intKigyoCd = iKigyoCd;
	strKigyoNm = iKigyoNm;
	intTenpoCd = iTenpoCd;

	parent.opener.afNmSet(intKbn,intKigyoCd,strKigyoNm,intTenpoCd);
	parent.close();
}

function fncSetValue_kanren(iKbn,iKigyoCd,iKigyoNm,iTenpoCd){
	var intKbn			//企業区分
	var intKigyoCd		//企業コード
	var strKigyoNm		//企業名称
	var intTenpoCd		//店舗コード

	intKbn = iKbn;
	intKigyoCd = iKigyoCd;
	strKigyoNm = iKigyoNm;
	intTenpoCd = iTenpoCd;

	parent.opener.afNmSet_kanren(intKbn,intKigyoCd,strKigyoNm,intTenpoCd);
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
'*  更新履歴　: 2009/05/14 Ver 9.5.14 新規作成  by katahira
'************************************************************************
Dim apintIndex

	%>
	<table WIDTH="100%" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = GD_TABLE_BORDERCOLOR %> 
	bordercolordark=<% = GD_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = GD_TABLE_BORDERCOLORLIGHT %>>
	<TR ALIGN="center">
		<TD NOWRAP bgcolor=<% = GD_TABLE_TITLE %> height=15px>
		<FONT color=white>件数：</FONT>
		<FONT color=white><STRONG><% = agintTotalData %></STRONG></FONT>
		<FONT color=white>
		件（<% = agintRcdNum/CInt(Request("selHyoujiKensuList"))+1%> / <% = (agintTotalData + CInt(Request("selHyoujiKensuList"))-1)\CInt(Request("selHyoujiKensuList")) %>ページ）
		</FONT>
		</TD>
	</TR>
	</TABLE>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table WIDTH="100%" height=20px ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = GD_TABLE_BORDERCOLOR %> 
	bordercolordark=<% = GD_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = GD_TABLE_BORDERCOLORLIGHT %>>
	<TR>
	<TD width=55px height=15px align=center bgcolor=<% = GD_TABLE_TITLE %>><FONT color=white>コード</FONT></TD>
	<TD align=center bgcolor=<% = GD_TABLE_TITLE %>><FONT color=white>社名</FONT></TD>
	</TR>
	<%
	apintIndex = 0
	Do until apintIndex> ubound(agvalTblData,2) 
		%>
		
		<%		
		if Request.QueryString("selKigyo") = "" or Request.QueryString("selKigyo") = "0"then
		%>	
		<TR bgcolor=<% = GD_TABLE_FIELD %>>
			<!--企業CD-->
			<TD width=55px align=right><a href="JavaScript:fncSetValue('<%= agvalTblData(0,apintIndex) %>','<%= agvalTblData(1,apintIndex) %>','<%= agvalTblData(2,apintIndex) %>','<%= agvalTblData(3,apintIndex) %>')"><% = agvalTblData(1,apintIndex) %></a></TD>
			<!--企業名称-->
			<TD><a href="JavaScript:fncSetValue('<%= agvalTblData(0,apintIndex) %>','<%= agvalTblData(1,apintIndex) %>','<%= agvalTblData(2,apintIndex) %>','<%= agvalTblData(3,apintIndex) %>')"><%= cfSetSpace(agvalTblData(2,apintIndex)) %></a></TD>
		</TR>
		<%				
		else		
		%>
		<TR bgcolor=<% = GD_TABLE_FIELD %>>
			<!--企業CD-->
			<TD width=55px align=right><a href="JavaScript:fncSetValue_kanren('<%= agvalTblData(0,apintIndex) %>','<%= agvalTblData(1,apintIndex) %>','<%= agvalTblData(2,apintIndex) %>','<%= agvalTblData(3,apintIndex) %>')"><% = agvalTblData(1,apintIndex) %></a></TD>
			<!--企業名称-->
			<TD><a href="JavaScript:fncSetValue_kanren('<%= agvalTblData(0,apintIndex) %>','<%= agvalTblData(1,apintIndex) %>','<%= agvalTblData(2,apintIndex) %>','<%= agvalTblData(3,apintIndex) %>')"><%= cfSetSpace(agvalTblData(2,apintIndex)) %></a></TD>
		</TR>
		<%				
		end if		
		%>			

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
'*  更新履歴　: 2009/05/14 Ver 9.5.14 新規作成  by katahira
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
'*  更新履歴　: 2009/05/14 Ver 9.5.14 新規作成  by katahira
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
'*  更新履歴　: 2009/05/14 Ver 9.5.14 新規作成  by katahira
'************************************************************************

	'HTML作成
	%>
	<body>
	<center>
	<strong><font color="red">処理がタイムアウトになりました<BR>時間をおいて再度実行してください</font></strong>
	</center>
	</body>
	</html>
	<%
end sub
%>
<%
Sub asEditBack()
%>
		<FORM action="sub_search_body.asp?selKigyo=<%=Request.QueryString("selKigyo")%>" method="post" name="beforedata" target="fraBody">
		<INPUT type="hidden" name="hidKensakuHoukou" value=2>
		<INPUT type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
		<INPUT type="hidden" name="selHyoujiKensuList" value="<% = Request("selHyoujiKensuList") %>">
		<INPUT type="hidden" name="txtFrom" value="<% = Request("txtFrom") %>">
		<INPUT type="hidden" name="txtTo" value="<% = Request("txtTo") %>">
		<INPUT type="hidden" name="txtKana" value="<% = Request("txtKana") %>">
		<INPUT type="hidden" name="hidKbnFlg" value="<% = Request("hidKbnFlg") %>">		
		</FORM>
<%
End Sub
%>
<%
Sub asEditNext()
%>
		<FORM action="sub_search_body.asp?selKigyo=<%=Request.QueryString("selKigyo")%>" method="post" name="nextdata" target="fraBody">
		<INPUT type="hidden" name="hidKensakuHoukou" value=1>
		<INPUT type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
		<INPUT type="hidden" name="selHyoujiKensuList" value="<% = Request("selHyoujiKensuList") %>">
		<INPUT type="hidden" name="txtFrom" value="<% = Request("txtFrom") %>">
		<INPUT type="hidden" name="txtTo" value="<% = Request("txtTo") %>">
		<INPUT type="hidden" name="txtKana" value="<% = Request("txtKana") %>">
		<INPUT type="hidden" name="hidKbnFlg" value="<% = Request("hidKbnFlg") %>">			
		</FORM>
<%
End Sub
%>
