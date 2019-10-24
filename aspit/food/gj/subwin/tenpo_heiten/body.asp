<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../../common/include.asp"-->

<HTML>
<HEAD>
<%'2001/04/17 METAﾀｸﾞの位置変更　by 林田%>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="../../../common/ss_subwin.css">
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
	dim apintTenpo_From		'検索条件(店舗FROM)
	dim apintTenpo_To		'検索条件(店舗TO)
	dim apstrTenpo_Nm		'検索条件(店舗名称)
	dim apstrSQL			'SQL文格納変数

	if Request("txtFrom")="" then
		apintTenpo_From = 0
	else
		apintTenpo_From = cint(Request("txtFrom"))
	end if

	if Request("txtTo")="" then
		apintTenpo_To = 9999
	else
		apintTenpo_To = cint(Request("txtTo"))
	end if
	
	if Request("txtKana")="" then
		apstrTenpo_Nm = ""
	else
		apstrTenpo_Nm = Request("txtKana")
	end if
	
	if not Request.QueryString("apstrKigyo") = "NOSELECT" then
		'SQL文
		apstrSQL = "select M_店舗.店舗CD,店舗名称"
		apstrSQL = apstrSQL & " from M_店舗"
		apstrSQL = apstrSQL & " Inner join (Select * from M_店舗仕入先選択 where 仕入先CD=" & Session("WK_ComCd") & ") M_店舗仕入先選択"
		apstrSQL = apstrSQL & "    On M_店舗.企業CD=M_店舗仕入先選択.企業CD"
		apstrSQL = apstrSQL & "   And M_店舗.店舗CD=M_店舗仕入先選択.店舗CD"
		apstrSQL = apstrSQL & " Left join (Select * from M_仕入先営業所設定 where 仕入先CD=" & Session("WK_ComCd") & ") M_仕入先営業所設定"
		apstrSQL = apstrSQL & "   On M_店舗仕入先選択.企業CD=M_仕入先営業所設定.企業CD"
		apstrSQL = apstrSQL & "  And M_店舗仕入先選択.店舗CD=M_仕入先営業所設定.店舗CD"
		apstrSQL = apstrSQL & "  And M_店舗仕入先選択.仕入先CD=M_仕入先営業所設定.仕入先CD"
		apstrSQL = apstrSQL & " where M_店舗.企業CD = " & Request.QueryString("apstrKigyo")
		apstrSQL = apstrSQL & " and  M_店舗.店舗CD >= " & apintTenpo_From & " and M_店舗.店舗CD <= " & apintTenpo_To
		if apstrTenpo_Nm <> "" then
			apstrSQL = apstrSQL & " and 店舗名称 like '%" & apstrTenpo_Nm & "%'"
		end if
		if Session("Wk_BrcCd")="0" then
			apstrSQL = apstrSQL & " and M_仕入先営業所設定.仕入先CD Is Null"
		else
			apstrSQL = apstrSQL & " and M_仕入先営業所設定.営業所CD = " & Session("Wk_BrcCd")
		end if
		apstrSQL = apstrSQL & " order by M_店舗.店舗CD"

		apstrSQL = ""
		apstrSQL = apstrSQL & "SELECT M_店舗.店舗CD"
		apstrSQL = apstrSQL & "     , M_店舗.店舗名称"
		apstrSQL = apstrSQL & "  FROM M_店舗"
		apstrSQL = apstrSQL & " INNER JOIN"
		apstrSQL = apstrSQL & "       M_店舗仕入先選択"
		apstrSQL = apstrSQL & "    ON M_店舗.企業CD = M_店舗仕入先選択.企業CD" 
		apstrSQL = apstrSQL & "   AND M_店舗.店舗CD = M_店舗仕入先選択.店舗CD" 
		apstrSQL = apstrSQL & "  LEFT JOIN"
		apstrSQL = apstrSQL & "       (SELECT *"
		apstrSQL = apstrSQL & "          FROM M_仕入先営業所設定"
		apstrSQL = apstrSQL & "         WHERE 仕入先CD = " & Session("WK_ComCd")
		apstrSQL = apstrSQL & "       ) M_仕入先営業所設定"
		apstrSQL = apstrSQL & "    ON M_店舗仕入先選択.企業CD   = M_仕入先営業所設定.企業CD"
		apstrSQL = apstrSQL & "   AND M_店舗仕入先選択.店舗CD   = M_仕入先営業所設定.店舗CD"
		apstrSQL = apstrSQL & "   AND M_店舗仕入先選択.仕入先CD = M_仕入先営業所設定.仕入先CD"
		apstrSQL = apstrSQL & "  LEFT JOIN"
		apstrSQL = apstrSQL & "       M_店舗詳細"
		apstrSQL = apstrSQL & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
		apstrSQL = apstrSQL & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
		apstrSQL = apstrSQL & "  LEFT JOIN"
		apstrSQL = apstrSQL & "       M_企業修正"
		apstrSQL = apstrSQL & "    ON M_店舗.企業CD = M_企業修正.企業CD"
		apstrSQL = apstrSQL & " WHERE M_店舗仕入先選択.仕入先CD = " & Session("WK_ComCd")
		apstrSQL = apstrSQL & "   AND M_店舗.企業CD = " & Request.QueryString("apstrKigyo")
		apstrSQL = apstrSQL & "   AND M_店舗.店舗CD >= " & apintTenpo_From
		apstrSQL = apstrSQL & "   AND M_店舗.店舗CD <= " & apintTenpo_To
		If apstrTenpo_Nm <> "" Then
			apstrSQL = apstrSQL & "   AND 店舗名称 LIKE '%" & apstrTenpo_Nm & "%'"
		End If
		apstrSQL = apstrSQL & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
		apstrSQL = apstrSQL & "             THEN CONVERT(VARCHAR, DATEADD(MONTH, M_企業修正.終了店舗表示期間, M_店舗詳細.aspitデータ終了日付), 111) "
		apstrSQL = apstrSQL & "             ELSE '9999/99/99' END"
		apstrSQL = apstrSQL & "       ) >= '" & Request.QueryString("apstrBaseDate") & "'"
		If Session("Wk_BrcCd") = 0 Then
			apstrSQL = apstrSQL & "   AND M_仕入先営業所設定.仕入先CD Is Null"
		Else
			apstrSQL = apstrSQL & "   AND M_仕入先営業所設定.営業所CD = " & Session("Wk_BrcCd")
		End If
		apstrSQL = apstrSQL & " ORDER BY M_店舗.企業CD,M_店舗.店舗CD"

		'検索開始レコード位置設定
		agintRcdNum = Request("hidRcdNumber")

		'検索データの取得
		agintResultFlg = cfMkSearchTbl(apstrSQL,Request("hidKensakuHoukou"),CInt(Request("selHyoujiKensuList")),agintRcdNum,agintTotalData,agvalTblData,true)
	else
		agintResultFlg=SQL_DATA_NONE
	end if	
	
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
function fncSetValue(iTenpoCd,iTenpoNm){
	var intTenpoCd		//店舗コード
	var strTenpoNm		//店舗名称
	var blnMutchFlg		//マッチフラグ
	var intIdx			//繰り返し処理用添え字
		
	blnMutchFlg = false;
	intTenpoCd = iTenpoCd;
	strTenpoNm = iTenpoNm;
		
<%
	'選択店舗コードと等しい店舗コードをリストボックスの範囲より検索し
	'一致した行を選択行とする
%>	
	
	for (intIdx=0; intIdx<parent.opener.document.<%= Request.QueryString("selTenpo") %>.length ;intIdx++){
		//選択CDが引数である場合その行を選択状態とする。
		if (intTenpoCd == parent.opener.document.<%= Request.QueryString("selTenpo") %>[intIdx].value) {
			parent.opener.document.<%= Request.QueryString("selTenpo") %>[intIdx].selected = true
			blnMutchFlg = true
			break
		} 	
	}

<%
	'もしリストボックスに無いときは最終行に追加し、
	'一致した行を選択行とする
%>				
	if (blnMutchFlg == false){
		parent.opener.document.<%= Request.QueryString("selTenpo") %>.length = intIdx + 1;
	    parent.opener.document.<%= Request.QueryString("selTenpo") %>[intIdx].value = intTenpoCd;
	    parent.opener.document.<%= Request.QueryString("selTenpo") %>[intIdx].text = strTenpoNm;
		parent.opener.document.<%= Request.QueryString("selTenpo") %>[intIdx].selected = true
	}
	parent.opener.document.<%= Request.QueryString("selTenpo") %>.focus();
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
	<table WIDTH="240px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = SUBWIN_TABLE_BORDERCOLOR %> 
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
	<table WIDTH="240px" height=20px ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = SUBWIN_TABLE_BORDERCOLOR %> 
	bordercolordark=<% = SUBWIN_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>>
	<TR>
	<TD width=55px height=15px align=center bgcolor=<% = SUBWIN_TABLE_TITLE %>><FONT color=white>コード</FONT></TD>
	<TD width=200px height=15px align=center bgcolor=<% = SUBWIN_TABLE_TITLE %>><FONT color=white>店舗名称</FONT></TD>
	</TR>
	<%
	apintIndex = 0
	Do until apintIndex> ubound(agvalTblData,2) 
		%>
		<TR bgcolor=<% = SUBWIN_TABLE_FIELD %>>
			<!--店舗CD-->
			<TD width=55px align=right><A href="JavaScript:fncSetValue(<%= agvalTblData(0,apintIndex) %>,'<%= agvalTblData(1,apintIndex) %>')"><% = agvalTblData(0,apintIndex) %></a></TD>
			<!--店舗名称-->
			<TD width=200px><A href="JavaScript:fncSetValue(<%= agvalTblData(0,apintIndex) %>,'<%= agvalTblData(1,apintIndex) %>')"><% = cfSetSpace(agvalTblData(1,apintIndex)) %></a></TD>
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
		<FORM action="body.asp?selTenpo=<%=Request.QueryString("selTenpo")%>&apstrKigyo=<%=Request.QueryString("apstrKigyo")%>&apstrBaseDate=<%=Request.QueryString("apstrBaseDate")%>" method="post" name="beforedata" target="fraBody">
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
		<FORM action="body.asp?selTenpo=<%=Request.QueryString("selTenpo")%>&apstrKigyo=<%=Request.QueryString("apstrKigyo")%>&apstrBaseDate=<%=Request.QueryString("apstrBaseDate")%>" method="post" name="nextdata" target="fraBody">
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
