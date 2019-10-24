<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<TITLE></TITLE>
<LINK rel="StyleSheet" type="text/css" href="../ss_subwin.css">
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
	dim apintSiire_From		'検索条件(店舗FROM)
	dim apintSiire_To		'検索条件(店舗TO)
	dim apstrSiire_Nm		'検索条件(店舗名称)
	dim apstrSQL			'SQL文格納変数

	if Request("txtFrom")="" then
		apintSiire_From = 0
	else
		apintSiire_From = ccur(Request("txtFrom"))
	end if

	if Request("txtTo")="" then
		apintSiire_To = 99999999
	else
		apintSiire_To = ccur(Request("txtTo"))
	end if
	
	if Request("txtKana")="" then
		apstrSiire_Nm = ""
	else
		apstrSiire_Nm = Request("txtKana")
	end if
	
		
	'SQL文
	apstrSQL = ""
	apstrSQL = apstrSQL & "SELECT M_企業仕入先.仕入先CD"
	apstrSQL = apstrSQL & "     , M_企業仕入先.仕入先略称"
	apstrSQL = apstrSQL & "  FROM M_企業仕入先"
	If Trim(CStr(Session("wk_ComType"))) = CON_TENPO Then
		apstrSQL = apstrSQL & " INNER JOIN"
		apstrSQL = apstrSQL & "       M_店舗仕入先選択"
		apstrSQL = apstrSQL & "    ON M_企業仕入先.企業CD   = M_店舗仕入先選択.企業CD"
		apstrSQL = apstrSQL & "   AND M_企業仕入先.仕入先CD = M_店舗仕入先選択.仕入先CD"
		apstrSQL = apstrSQL & "   AND M_店舗仕入先選択.店舗CD = " & Session("wk_BrcCD")
	End If
	apstrSQL = apstrSQL & " WHERE M_企業仕入先.企業CD = " & Session("wk_ComCD")
	apstrSQL = apstrSQL & "   AND M_企業仕入先.仕入先CD >= " & apintSiire_From
	apstrSQL = apstrSQL & "   AND M_企業仕入先.仕入先CD <= " & apintSiire_To
	if apstrSiire_Nm <> "" then
		apstrSQL = apstrSQL & "  AND M_企業仕入先.仕入先略称 LIKE '%" & apstrSiire_Nm & "%'"
	end if
	apstrSQL = apstrSQL & " ORDER BY"
	apstrSQL = apstrSQL & "       M_企業仕入先.仕入先CD"
	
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
		<table width="100%" class="tblCommand">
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
		<table width="100%" class="tblCommand">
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
		<table width="100%" class="tblCommand">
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
	for (intIdx=0; intIdx<parent.opener.document.<%= Request.QueryString("selSiire") %>.length ;intIdx++){
		//選択CDが引数である場合その行を選択状態とする。
		if (intSiireCd == parent.opener.document.<%= Request.QueryString("selSiire") %>[intIdx].value) {
			parent.opener.document.<%= Request.QueryString("selSiire") %>[intIdx].selected = true
			blnMutchFlg = true
			break
		} 	
	}

<%
	'もしリストボックスに無いときは最終行に追加し、
	'一致した行を選択行とする
%>				
/*	if (blnMutchFlg == false){
		parent.opener.document.<%= Request.QueryString("selSiire") %>.length = intIdx + 1;
	    parent.opener.document.<%= Request.QueryString("selSiire") %>[intIdx].value = intSiireCd;
	    parent.opener.document.<%= Request.QueryString("selSiire") %>[intIdx].text = strSiireNm;
		parent.opener.document.<%= Request.QueryString("selSiire") %>[intIdx].selected = true
	}
*/
	parent.opener.document.<%= Request.QueryString("selSiire") %>.focus();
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
<table class="tblTitle" width="290px" align="center">
<tr ALIGN="center">
	<td class="tdHead" nowrap height="15px">
		件数：<strong><% = agintTotalData %></strong>件（<% = agintRcdNum/CInt(Request("selHyoujiKensuList"))+1%> / <% = (agintTotalData + CInt(Request("selHyoujiKensuList"))-1)\CInt(Request("selHyoujiKensuList")) %>ページ）
	</td>
</tr>
</table>
<table class="tblTitle" width="290px" align="center">
<tr>
	<td class="tdHead" width="55px" height="15px" align="center">コード</TD>
	<td class="tdHead" width="200px" height="15px" align="center">仕入先略称</TD>
</tr>
<%
apintIndex = 0
Do Until apintIndex> UBound(agvalTblData,2) 
%>
<tr>
	<!--仕入先CD-->
	<td class="tdData" width="55px" align="right"><a href="JavaScript:fncSetValue(<%= agvalTblData(0,apintIndex) %>,'<%= agvalTblData(1,apintIndex) %>')"><% = agvalTblData(0,apintIndex) %></a></TD>
	<!--仕入先略称-->
	<td class="tdData" width="200px"><a href="JavaScript:fncSetValue(<%= agvalTblData(0,apintIndex) %>,'<%= agvalTblData(1,apintIndex) %>')"><% = cfSetSpace(agvalTblData(1,apintIndex)) %></a></TD>
</tr>
<%
	apintIndex = apintIndex + 1
Loop
%>
</table>
<%
End Sub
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
		<FORM action="body.asp?selSiire=<%=Request.QueryString("selSiire")%>&cgintTenpoCd=<%=Request.QueryString("cgintTenpoCd")%>" method="post" name="beforedata" target="fraBody">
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
		<FORM action="body.asp?selSiire=<%=Request.QueryString("selSiire")%>&cgintTenpoCd=<%=Request.QueryString("cgintTenpoCd")%>" method="post" name="nextdata" target="fraBody">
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
