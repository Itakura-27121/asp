<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../../common/include.asp"-->

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<TITLE></TITLE>
<LINK rel="StyleSheet" type="text/css" href="../<% = SUBWIN_STYLESHEET %>">
</HEAD>
<%
'************************************************************************
'*  ファイル名　  : body.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索結果表示
'*  備考　　　　　: 優先出力CD（仕入先CD/自社仕入先CD）の切替機能付き
'*  　　　　　　　:
'*  更新履歴　　　: 2008/03/19 rev 8.3.19 新規作成 by 大庭
'*                : 2019/04/08 rev 19.4.8 No.18_015 軽減税率対応(s-57) by 川浪
'************************************************************************
%>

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
	dim apintSiire_From		'検索条件(店舗FROM)
	dim apintSiire_To		'検索条件(店舗TO)
	dim apstrSiire_Nm		'検索条件(店舗名称)
	dim apstrSQL			'SQL文格納変数

	'絞込from
	apintSiire_From = trim(Request("txtFrom"))
		
	'自社仕入先CD優先順	の場合
	if request("hidSort") = "1" then
		if IsNumeric(apintSiire_From) = true then
			'数値型の場合→０埋め
			apintSiire_From = right("0000000" & apintSiire_From,8)
		end if
	end if

	'絞込To
	apintSiire_To = trim(Request("txtTo"))
		
	'自社仕入先CD優先順	の場合
	if request("hidSort") = "1" then
		if IsNumeric(apintSiire_To) = true then
			'数値型の場合→０埋め
			apintSiire_To = right("0000000" & apintSiire_To,8)
		end if
	end if
	 
	'絞込略称
	apstrSiire_Nm = trim(Request("txtKana"))
	
		
	'SQL文
	apstrSQL = "select 仕入先CD, 仕入先略称, "
	apstrSQL = apstrSQL & "case when 自社仕入先CD is null OR 自社仕入先CD = '' "   
	apstrSQL = apstrSQL & "  then convert(varchar,仕入先CD) else 自社仕入先CD end "
	apstrSQL = apstrSQL & " FROM M_企業仕入先 "
	apstrSQL = apstrSQL & " WHERE 企業CD= " & Session("wk_ComCD") 
    apstrSQL = apstrSQL & " AND 残高管理区分=1"
	
	'絞込from
	if apintSiire_From <> "" then 
	
		'仕入先CD順 の場合
		if request("hidSort") = "0" then
			apstrSQL = apstrSQL & " and 仕入先CD >= " & apintSiire_From 
		else
		'自社仕入先CD優先順	の場合
			apstrSQL = apstrSQL & " and case when 自社仕入先CD is null or 自社仕入先CD = '' "
			apstrSQL = apstrSQL & "   then right('0000000' + convert(varchar,仕入先CD),8) "
			apstrSQL = apstrSQL & "   else case when isnumeric(自社仕入先CD)=0"
			apstrSQL = apstrSQL & "          then 自社仕入先CD "
			apstrSQL = apstrSQL & "          else right('0000000' + convert(varchar, 自社仕入先CD),8) end"
			apstrSQL = apstrSQL & " end >= '" & apintSiire_From & "'"  
		end if
	end if
	
	'絞込to
	if apintSiire_To <>"" then
	
		'仕入先CD順 の場合
		if request("hidSort") = "0" then
			apstrSQL = apstrSQL & " and 仕入先CD <= " & apintSiire_To
		else
		'自社仕入先CD優先順	の場合
			apstrSQL = apstrSQL & " and case when 自社仕入先CD is null or 自社仕入先CD = '' "
			apstrSQL = apstrSQL & "   then right('0000000' + convert(varchar,仕入先CD),8) "
			apstrSQL = apstrSQL & "   else case when isnumeric(自社仕入先CD)=0"
			apstrSQL = apstrSQL & "          then 自社仕入先CD "
			apstrSQL = apstrSQL & "          else right('0000000' + convert(varchar, 自社仕入先CD),8) end"
			apstrSQL = apstrSQL & " end <= '" & apintSiire_To & "'"  
		end if	
	end if
	
	'絞込略称
	if apstrSiire_Nm <> "" then
		apstrSQL = apstrSQL & " and 仕入先略称 like '%" & apstrSiire_Nm & "%'"
	end if
	
	'order by
	if request("hidSort") = "0" then
		'仕入先CD順の場合
		apstrSQL = apstrSQL & " order by 仕入先CD"
	else
		'自社仕入先CD優先順の場合
		apstrSQL = apstrSQL & " order by "
		apstrSQL = apstrSQL & " case when 自社仕入先CD is null or 自社仕入先CD = '' "
		apstrSQL = apstrSQL & "   then right('0000000' + convert(varchar,仕入先CD),8) "
		apstrSQL = apstrSQL & "   else case when isnumeric(自社仕入先CD)=0"
		apstrSQL = apstrSQL & "          then 自社仕入先CD "
		apstrSQL = apstrSQL & "          else right('0000000' + convert(varchar, 自社仕入先CD),8) end"
		apstrSQL = apstrSQL & " end"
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
'*  更新履歴　: 2008/03/19 rev 8.3.19 新規作成 by 大庭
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
		<TABLE WIDTH=300px ALIGN=center BORDER=0 CELLSPACING=0 CELLPADDING=0>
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
		<TABLE WIDTH=300px ALIGN=center BORDER=0 CELLSPACING=0 CELLPADDING=0>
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
		<TABLE WIDTH=300px ALIGN=center BORDER=0 CELLSPACING=0 CELLPADDING=0>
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
function fncSetValue(intSiireCd,strSiireNm){
	var blnMutchFlg		//マッチフラグ
	var intIdx			//繰り返し処理用添え字
		
	blnMutchFlg = false;
<%
	'選択仕入先コードと等しい仕入先コードをリストボックスの範囲より検索し
	'一致した行を選択行とする
%>		
	for (intIdx=0; intIdx<parent.opener.document.<%= Request.QueryString("selShiire") %>.length ;intIdx++){
		//選択CDが引数である場合その行を選択状態とする。
		if (intSiireCd == parent.opener.document.<%= Request.QueryString("selShiire") %>[intIdx].value) {
			parent.opener.document.<%= Request.QueryString("selShiire") %>[intIdx].selected = true
			blnMutchFlg = true
			break
		} 	
	}

<%
	'もしリストボックスに無いときは最終行に追加し、
	'一致した行を選択行とする
%>				
/*	if (blnMutchFlg == false){
		parent.opener.document.<%= Request.QueryString("selShiire") %>.length = intIdx + 1;
	    parent.opener.document.<%= Request.QueryString("selShiire") %>[intIdx].value = intSiireCd;
	    parent.opener.document.<%= Request.QueryString("selShiire") %>[intIdx].text = strSiireNm;
		parent.opener.document.<%= Request.QueryString("selShiire") %>[intIdx].selected = true
	}
*/
	parent.opener.document.<%= Request.QueryString("selShiire") %>.focus();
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
'*  更新履歴　: 2008/03/19 rev 8.3.19 新規作成 by 大庭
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
	<TD width=55px height=15px align=center bgcolor=<% = SUBWIN_TABLE_TITLE %>><FONT color=white>コード</FONT></TD>
	<TD width=200px height=15px align=center bgcolor=<% = SUBWIN_TABLE_TITLE %>><FONT color=white>仕入先略称</FONT></TD>
	</TR>
	<%
	apintIndex = 0
	Do until apintIndex> ubound(agvalTblData,2) 
		%>
		<TR bgcolor=<% = SUBWIN_TABLE_FIELD %>>
			<!--仕入先CD or 自社仕入先CD-->
			<TD width=60px align=right><a href="JavaScript:fncSetValue(<%= agvalTblData(0,apintIndex) %>,'<%= agvalTblData(1,apintIndex) %>')">
			<%if request("hidSort") = "0" then%>
				<% = agvalTblData(0,apintIndex) %></a></TD>
			<%else%>
				<% = agvalTblData(2,apintIndex) %></a></TD>
			<%end if%>
			<!--仕入先略称-->
			<TD width=240px><a href="JavaScript:fncSetValue(<%= agvalTblData(0,apintIndex) %>,'<%= agvalTblData(1,apintIndex) %>')"><% = cfSetSpace(agvalTblData(1,apintIndex)) %></a></TD>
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
'*  更新履歴　: 2008/03/19 rev 8.3.19 新規作成 by 大庭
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
'*  更新履歴　: 2008/03/19 rev 8.3.19 新規作成 by 大庭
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
'*  更新履歴　: 2008/03/19 rev 8.3.19 新規作成 by 大庭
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
		<FORM action="body.asp?selShiire=<%=Request.QueryString("selShiire")%>" method="post" name="beforedata" target="fraBody">
		<INPUT type="hidden" name="hidKensakuHoukou" value=2>
		<INPUT type="hidden" name="hidRcdNumber" value=<% = agintRcdNum %>>
		<INPUT type="hidden" name="selHyoujiKensuList" value=<% = Request("selHyoujiKensuList") %>>
		<INPUT type="hidden" name="txtFrom" value=<% = Request("txtFrom") %>>
		<INPUT type="hidden" name="txtTo" value=<% = Request("txtTo") %>>
		<INPUT type="hidden" name="txtKana" value=<% = Request("txtKana") %>>
		</FORM>
<%
End Sub
%>
<%
Sub asEditNext()
%>
		<FORM action="body.asp?selShiire=<%=Request.QueryString("selShiire")%>" method="post" name="nextdata" target="fraBody">
		<INPUT type="hidden" name="hidKensakuHoukou" value=1>
		<INPUT type="hidden" name="hidRcdNumber" value=<% = agintRcdNum %>>
		<INPUT type="hidden" name="selHyoujiKensuList" value=<% = Request("selHyoujiKensuList") %>>
		<INPUT type="hidden" name="txtFrom" value=<% = Request("txtFrom") %>>
		<INPUT type="hidden" name="txtTo" value=<% = Request("txtTo") %>>
		<INPUT type="hidden" name="txtKana" value=<% = Request("txtKana") %>>
		</FORM>
<%
End Sub
%>
