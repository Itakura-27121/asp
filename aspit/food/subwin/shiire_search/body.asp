<%@ Language=VBScript %>
<% Option Explicit %>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title></title>
<link rel="StyleSheet" type="text/css" href="<% = SUBWIN_STYLESHEET %>">
</head>


<%
Dim agvalTblData()		'検索結果データ
Dim agintRcdNum			'レコードナンバー
Dim agintTotalData		'検索データ総数
Dim agintResultFlg      '検索結果フラグ
Dim agintIndex			'カウンタ
	
Const CON_DEBUG="Debug"
'Const CON_DEBUG=""

	call asMain
	
Sub asMain()
Dim xSql		'SQL文
Dim xFromCd		'検索条件(店舗FROM)
Dim xToCd		'検索条件(店舗TO)
Dim xLikeNm		'検索条件(店舗名称)
Dim xblnFirst   '初回条件

	'セッションチェック
	if not cfSessionChk then exit sub

	If Request("hidKensakuHoukou") = "" Then
		Call asDispHTML("")
		exit sub
	End If

	xFromCd = Request("txtFrom")
	xToCd = Request("txtTo")
	xLikeNm = Request("txtKana")
	xblnFirst = false
	
	'SELECT
	xSql = ""
	xSql = xSql & "SELECT 仕入先CD, "
	xSql = xSql & "       仕入先略称 "
	xSql = xSql & "FROM ( "
	'企業が自店舗の時
	if ccur(Session("Wk_ComCD")) = ccur(Request("hidKigyoCd")) then
		'店舗の指定が無い時→企業仕入先より
		if Request("hidTenpoCd") = "null" then
			xSql = xSql & "SELECT M企業仕入先.仕入先CD, "
			xSql = xSql & "       M企業仕入先.仕入先略称, "
			xSql = xSql & "       0 優先順位, "
			xSql = xSql & "       M仕入先.発注区分 発注区分 "
			xSql = xSql & "FROM   M_企業仕入先 M企業仕入先, "
			xSql = xSql & "       M_仕入先 M仕入先 "
			xSql = xSql & "WHERE  M企業仕入先.仕入先CD = M仕入先.仕入先CD "
			xSql = xSql & "AND    M企業仕入先.企業CD   = " & Request("hidKigyoCd") & " " 
        'M_店舗仕入先選択に存在することを条件   
		elseif Request("hidTenpoCd") = "NOSELECT" then
			xSql = xSql & "SELECT M企業仕入先.仕入先CD, "
			xSql = xSql & "       M企業仕入先.仕入先略称, "
			xSql = xSql & "       0 優先順位, "
			xSql = xSql & "       M仕入先.発注区分 発注区分 "
			xSql = xSql & "FROM   M_企業仕入先 M企業仕入先, "
			xSql = xSql & "       M_仕入先 M仕入先 "
			xSql = xSql & "WHERE  M企業仕入先.仕入先CD = M仕入先.仕入先CD "
			xSql = xSql & "AND    M企業仕入先.企業CD   = " & Request("hidKigyoCd") & " "
    	    xSql = xSql & "AND EXISTS( "
	  		xSql = xSql & " SELECT 'X' FROM M_店舗仕入先選択 " 
			xSql = xSql & " WHERE 企業CD=M企業仕入先.企業CD "
			xSql = xSql & " AND 仕入先CD=M企業仕入先.仕入先CD "
    		xSql = xSql & ") "
	  
		'店舗の指定がある時→店舗仕入先より
		else
			xSql = xSql & "SELECT M店舗仕入先選択.仕入先CD, "
			xSql = xSql & "       M企業仕入先.仕入先略称, "
			xSql = xSql & "       M店舗仕入先選択.優先順位, "
			xSql = xSql & "       M仕入先.発注区分 発注区分 "
			xSql = xSql & "FROM   M_店舗仕入先選択 M店舗仕入先選択, "
			xSql = xSql & "       M_企業仕入先 M企業仕入先, "
			xSql = xSql & "       M_仕入先 M仕入先 "
			xSql = xSql & "WHERE  M店舗仕入先選択.企業CD   = M企業仕入先.企業CD "
			xSql = xSql & "AND    M店舗仕入先選択.仕入先CD = M企業仕入先.仕入先CD "
			xSql = xSql & "AND    M店舗仕入先選択.仕入先CD = M仕入先.仕入先CD "
			xSql = xSql & "AND    M店舗仕入先選択.企業CD   = " & Request("hidKigyoCd") & " "
			xSql = xSql & "AND    M店舗仕入先選択.店舗CD   = " & Request("hidTenpoCd") & " "
		end if
	'企業がFCの時
	else	
		'店舗の指定が無い時→企業仕入先より(FCザーを考慮)
		if Request("hidTenpoCd") = "null" then
			xSql = xSql & "SELECT T企業.仕入先CD, "
			xSql = xSql & "       M企業仕入先.仕入先略称, "
			xSql = xSql & "       0 優先順位, "
			xSql = xSql & "       M仕入先.発注区分 発注区分 "
			xSql = xSql & "FROM ( SELECT M店舗仕入先選択.企業CD, "
			xSql = xSql & "              M店舗仕入先選択.仕入先CD "
			xSql = xSql & "       FROM   M_店舗 M店舗, "
			xSql = xSql & "              M_店舗仕入先選択 M店舗仕入先選択 "
			xSql = xSql & "       WHERE  M店舗.企業CD      = M店舗仕入先選択.企業CD "
			xSql = xSql & "       AND    M店舗.店舗CD      = M店舗仕入先選択.店舗CD "
			xSql = xSql & "       AND    M店舗.企業CD      = " & Request("hidKigyoCd") & " "
			xSql = xSql & "       AND    M店舗.FCｻﾞｰ企業CD = " & Session("Wk_ComCD") & " "
			xSql = xSql & "       GROUP  BY M店舗仕入先選択.企業CD, "
			xSql = xSql & "                 M店舗仕入先選択.仕入先CD ) T企業, "
			xSql = xSql & "       M_企業仕入先 M企業仕入先, "
			xSql = xSql & "       M_仕入先 M仕入先 "
			xSql = xSql & "WHERE  T企業.企業CD   = M企業仕入先.企業CD "
			xSql = xSql & "AND    T企業.仕入先CD = M企業仕入先.仕入先CD "
			xSql = xSql & "AND    T企業.仕入先CD = M仕入先.仕入先CD "
		'店舗の指定がある時→店舗仕入先より(FCザーを考慮)
		else
			xSql = xSql & "SELECT M店舗仕入先選択.仕入先CD, "
			xSql = xSql & "       M企業仕入先.仕入先略称, "
			xSql = xSql & "       M店舗仕入先選択.優先順位, "
			xSql = xSql & "       M仕入先.発注区分 発注区分 "
			xSql = xSql & "FROM   M_店舗仕入先選択 M店舗仕入先選択, "
			xSql = xSql & "       M_企業仕入先 M企業仕入先, "
			xSql = xSql & "       M_店舗 M店舗, "
			xSql = xSql & "       M_仕入先 M仕入先 "
			xSql = xSql & "WHERE  M店舗仕入先選択.企業CD   = M企業仕入先.企業CD "
			xSql = xSql & "AND    M店舗仕入先選択.仕入先CD = M企業仕入先.仕入先CD "
			xSql = xSql & "AND    M店舗仕入先選択.企業CD   = M店舗.企業CD "
			xSql = xSql & "AND    M店舗仕入先選択.店舗CD   = M店舗.店舗CD "
			xSql = xSql & "AND    M店舗仕入先選択.仕入先CD = M仕入先.仕入先CD "
			xSql = xSql & "AND    M店舗.企業CD             = " & Request("hidKigyoCd") & " "
			xSql = xSql & "AND    M店舗.FCｻﾞｰ企業CD        = " & Session("Wk_ComCD") & " "
			xSql = xSql & "AND    M店舗仕入先選択.店舗CD   = " & Request("hidTenpoCd") & " "
		end if
	end if
	xSql = xSql & ") A "

	'仕入先CDFrom
	if xFromCd <> "" then
		if xblnFirst = false then
			xblnFirst = true
			xSql = xSql & "WHERE "
		else						
			xSql = xSql & "AND   "
		end if
		xSql = xSql & "仕入先CD   >= " & xFromCd & " "
	end if

	'仕入先CDTo
	if xToCd <> "" then
		if xblnFirst = false then
			xblnFirst = true
			xSql = xSql & "WHERE "
		else						
			xSql = xSql & "AND   "
		end if
		xSql = xSql & "仕入先CD   <= " & xToCd & " "
	end if

	'仕入先名
	if xLikeNm <> "" then
		if xblnFirst = false then
			xblnFirst = true
			xSql = xSql & "WHERE "
		else						
			xSql = xSql & "AND   "
		end if
		xSql = xSql & "仕入先略称 LIKE '%" & xLikeNm & "%' "
	end if

	'発注区分を条件にする(option=1)
	if Request("hidOptionCd") = "1" then
		if xblnFirst = false then
			xblnFirst = true
			xSql = xSql & "WHERE "
		else						
			xSql = xSql & "AND   "
		end if
		xSql = xSql & "発注区分 NOT IN (3,4) "
	end if

	'並び順
	xSql = xSql & "ORDER BY 優先順位, " 
	xSql = xSql & "         仕入先CD" 
	
	'検索開始レコード位置設定
	agintRcdNum = Request("hidRcdNumber")

	'検索データの取得
	agintResultFlg = cfMkSearchTbl(xSql,Request("hidKensakuHoukou"),CInt(Request("selHyoujiKensuList")),agintRcdNum,agintTotalData,agvalTblData,true)
	
	select case agintResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		call asDispHTML(1)
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		call asDispHTML(2)
	case SQL_NG
	'DBエラー時の処理
		'ｴﾗｰﾛｸﾞ出力
		call csOutputLogTxt(err.number, "asMain(body.asp):" & err.Description & "【SQL】" & xSql, "Error","shiire_search")
		call asDispHTML(99)		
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
Dim xBackBtn
Dim xNextBtn
Dim xVisibleFlg
Dim xIdx

	xVisibleFlg=0
	'ページ判定処理
	select case agintResultFlg
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
		xVisibleFlg=1
	case BUTTON_BACK
	'最後のページのときの処理
		xBackBtn=""
		xNextBtn="disabled"
	case BUTTON_BOTH
	'途中のページのときの処理
		xBackBtn=""
		xNextBtn=""
	case BUTTON_NEXT
		xBackBtn="disabled"
		xNextBtn=""
	end select 
%>
<body>

	<form action="body.asp" method="post" name="frmPage" target="_self">
<%
	if xVisibleFlg=0 then	'複数頁の場合のみ表示
%>
	<table WIDTH="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<tr>
			<td NOWRAP align="center" height="27px" valign="top">
			<input type="button" value="前のデータ" id="button1" name="button1" <%=xBackBtn%> onclick="frmPage.hidKensakuHoukou.value=2;frmPage.submit();"></td>
			<td NOWRAP align="center" height="27px" valign="top">
			<input type="button" value="次のデータ" id="button1" name="button1" <%=xNextBtn%> onclick="frmPage.hidKensakuHoukou.value=1;frmPage.submit();"></td>
		</tr>
	</table>
<%
	end if
	'検索結果データ表示
%>
	<table WIDTH="100%" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = SUBWIN_TABLE_BORDERCOLOR %>" 
	 bordercolordark="<% = SUBWIN_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>">
	<tr ALIGN="center" height="20px">
		<td NOWRAP bgcolor="<% = SUBWIN_TABLE_TITLE %>">
			<font color="white">件数：</font>
			<font color="white"><strong><% = agintTotalData %></strong></font>
			<font color="white">件（<% = agintRcdNum/CInt(Request("selHyoujiKensuList"))+1%> / <% = (agintTotalData + CInt(Request("selHyoujiKensuList"))-1)\CInt(Request("selHyoujiKensuList")) %>ページ）</font></td>
	</tr>
	</table>

	<table WIDTH="100%" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = SUBWIN_TABLE_BORDERCOLOR %>" 
	 bordercolordark="<% = SUBWIN_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>">
	<tr bgcolor="<% = SUBWIN_TABLE_TITLE %>" height="20px">
		<td width="70px"align="center" ><font color="white">コード</font></td>
		<td width="*" align="center" ><font color="white">仕入先名称</font></td></tr>
<%
	for xIdx=0 to ubound(agvalTblData,2) 
%>
	<tr bgcolor="<% = SUBWIN_TABLE_FIELD %>" height="20px">
		<td align="right"><a href="javascript:jfncSetValue('<%= agvalTblData(0,xIdx) %>');"><% = agvalTblData(0,xIdx) %></a></td>
		<td align="left"><a href="javascript:jfncSetValue('<%= agvalTblData(0,xIdx) %>');"><% = cfSetSpace(agvalTblData(1,xIdx)) %></a></td>
	</tr>
<%
	next
%>
	</table>
		<input type="hidden" name="hidKensakuHoukou" value="1">
		<input type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = Request("selHyoujiKensuList") %>">
		<input type="hidden" name="txtFrom" value="<% = Request("txtFrom") %>">
		<input type="hidden" name="txtTo" value="<% = Request("txtTo") %>">
		<input type="hidden" name="txtKana" value="<% = Request("txtKana") %>">
		<input type="hidden" name="hidKigyoCd" value="<% = Request("hidKigyoCd") %>">
		<input type="hidden" name="hidTenpoCd" value="<% = Request("hidTenpoCd") %>">
		<input type="hidden" name="ctlShiiresaki" value="<% = Request("ctlShiiresaki") %>">
		<input type="hidden" name="hidOptionCd" value="<% = Request("hidOptionCd") %>">
	</form>
	
</body>
</html>

<script language="JavaScript">
<!--
function jfncSetValue(intSiireCd){
	parent.opener.<%=Request("ctlShiiresaki")%>.value=intSiireCd;
	parent.opener.<%=Request("ctlShiiresaki")%>.focus();
	parent.close();
}
//-->
</script>

<%
end sub
%>

<%
Sub asDispHTML(pErr)
'************************************************************************
'*  関数名　　: Sub asDispHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/01/16 Ver 001 版数を001とする  by Yamamura。
'************************************************************************
Dim xMsg

	select case pErr
	case "1"
		xMsg="検索データはありませんでした"
	case "2"
		xMsg="ユーザによりデータが削除されています。<br>検索をやり直してください。"
	case "99"
		xMsg="処理がタイムアウトになりました<BR>時間をおいて再度実行してください"
	case else
	end select
	
	'HTML作成
%>
<body>

	<center>
	<strong><font color="red"><%=xMsg%></font></strong><p>
	</center>

</body>
</html>

<%
end sub
%>

