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
	
	xSql = ""
	xSql = xSql & "SELECT 店舗CD, "
	xSql = xSql & "       店舗名称 "
	xSql = xSql & "FROM ( "
	'企業が自店舗の時
	if ccur(Session("Wk_ComCD")) = ccur(Request("hidKigyoCd")) then
		'仕入先が入力されない(仕入訂正より)→店舗より
		if Request("hidShiiresakiCd") = "" then
			xSql = xSql & "SELECT M店舗.店舗CD, "
			xSql = xSql & "       M店舗.店舗名称 "
			xSql = xSql & "FROM   M_店舗 M店舗 "
			xSql = xSql & "WHERE  M店舗.企業CD = " & Request("hidKigyoCd") & " "
		'仕入先の指定が無い時→店舗より
		elseif Request("hidShiiresakiCd") = "null" then
			xSql = xSql & "SELECT M店舗.店舗CD, "
			xSql = xSql & "       M店舗.店舗名称 "
			xSql = xSql & "FROM   M_店舗 M店舗 "
			xSql = xSql & "WHERE  M店舗.企業CD = " & Request("hidKigyoCd") & " "
		'仕入先の指定が有る時→店舗仕入先より
		else
			xSql = xSql & "SELECT M店舗.店舗CD, "
			xSql = xSql & "       M店舗.店舗名称 "
			xSql = xSql & "FROM   M_店舗仕入先選択 M店舗仕入先選択, "
			xSql = xSql & "       M_店舗 M店舗 "
			xSql = xSql & "WHERE  M店舗仕入先選択.企業CD = M店舗.企業CD "
			xSql = xSql & "AND    M店舗仕入先選択.店舗CD = M店舗.店舗CD "
			xSql = xSql & "AND    M店舗仕入先選択.企業CD = " & Request("hidKigyoCd") & " "
			xSql = xSql & "AND    M店舗仕入先選択.仕入先CD = " & Request("hidShiiresakiCd") & " "
		end if
	'企業がFCの時
	else
		'仕入先が入力されない(仕入訂正より)→店舗より(FCザーを考慮)
		if Request("hidShiiresakiCd") = "" then
			xSql = xSql & "SELECT M店舗.店舗CD, "
			xSql = xSql & "       M店舗.店舗名称 "
			xSql = xSql & "FROM   M_店舗 M店舗 "
			xSql = xSql & "WHERE  M店舗.企業CD = " & Request("hidKigyoCd") & " "
			xSql = xSql & "AND    M店舗.FCｻﾞｰ企業CD = " & Session("Wk_ComCD") & " "
		'仕入先の指定が無い時→店舗・店舗仕入先より(FCザーを考慮)
		elseif Request("hidShiiresakiCd") = "null" then
			xSql = xSql & "SELECT DISTINCT "
			xSql = xSql & "       M店舗.店舗CD, "
			xSql = xSql & "       M店舗.店舗名称 "
			xSql = xSql & "FROM   M_店舗 M店舗, "
			xSql = xSql & "       M_店舗仕入先選択 M店舗仕入先選択 "
			xSql = xSql & "WHERE  M店舗.企業CD = M店舗仕入先選択.企業CD "
			xSql = xSql & "AND    M店舗.店舗CD = M店舗仕入先選択.店舗CD "
			xSql = xSql & "AND    M店舗.企業CD = " & Request("hidKigyoCd") & " "
			xSql = xSql & "AND    M店舗.FCｻﾞｰ企業CD = " & Session("Wk_ComCD") & " "
		'仕入先の指定が有る時→店舗仕入先より(FCザーを考慮)
		else
			xSql = xSql & "SELECT M店舗.店舗CD, "
			xSql = xSql & "       M店舗.店舗名称 "
			xSql = xSql & "FROM   M_店舗仕入先選択 M店舗仕入先選択, "
			xSql = xSql & "       M_店舗 M店舗 "
			xSql = xSql & "WHERE  M店舗仕入先選択.企業CD = M店舗.企業CD "
			xSql = xSql & "AND    M店舗仕入先選択.店舗CD = M店舗.店舗CD "
			xSql = xSql & "AND    M店舗仕入先選択.企業CD = " & Request("hidKigyoCd") & " "
			xSql = xSql & "AND    M店舗仕入先選択.仕入先CD = " & Request("hidShiiresakiCd") & " "
			xSql = xSql & "AND    M店舗.FCｻﾞｰ企業CD = " & Session("Wk_ComCD") & " "
		end if
	end if
    if cint(Request("hidClosedTempoFlg")) = 1 then
        '閉店店舗は抽出対象外
        xSql = xSql & "AND EXISTS ( "
        xSql = xSql & "SELECT M_店舗詳細.企業CD, M_店舗詳細.店舗CD, M_企業修正.終了店舗表示期間, M_店舗詳細.ASPITﾃﾞｰﾀ終了日付  "
        xSql = xSql & "FROM M_店舗詳細  "
        xSql = xSql & "INNER JOIN M_企業修正 ON M_店舗詳細.企業CD = M_企業修正.企業CD  "
        xSql = xSql & "WHERE M_店舗詳細.企業CD = M店舗.企業CD  "
        xSql = xSql & "AND M_店舗詳細.店舗CD = M店舗.店舗CD  "
        xSql = xSql & "AND ( "
        xSql = xSql & "	CASE WHEN M_店舗詳細.ASPITﾃﾞｰﾀ終了日付 <> '9999/99/99'  "
        xSql = xSql & "		THEN CONVERT(VARCHAR, DATEADD(MONTH, M_企業修正.終了店舗表示期間, M_店舗詳細.ASPITﾃﾞｰﾀ終了日付), 111)  "
        xSql = xSql & "	ELSE '9999/99/99'  "
        xSql = xSql & "	END) >= '" & left(cfSetDatetime(),10)
        xSql = xSql & "	') "
    end if
	xSql = xSql & ") A "

	'店舗CDFrom
	if xFromCd <> "" then
		if xblnFirst = false then
			xblnFirst = true
			xSql = xSql & "WHERE "
		else						
			xSql = xSql & "AND   "
		end if
		xSql = xSql & "店舗CD   >= " & xFromCd & " "
	end if

	'店舗CDTo
	if xToCd <> "" then
		if xblnFirst = false then
			xblnFirst = true
			xSql = xSql & "WHERE "
		else						
			xSql = xSql & "AND   "
		end if
		xSql = xSql & "店舗CD   <= " & xToCd & " "
	end if

	'店舗名
	if xLikeNm <> "" then
		if xblnFirst = false then
			xblnFirst = true
			xSql = xSql & "WHERE "
		else						
			xSql = xSql & "AND   "
		end if
		xSql = xSql & "店舗名称 LIKE '%" & xLikeNm & "%' "
	end if

	'並び順
	xSql = xSql & "ORDER BY 店舗CD "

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
		call csOutputLogTxt(err.number, "asMain(body.asp):" & err.Description & "【SQL】" & xSql, "Error","tenpo_search")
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
		<input type="hidden" name="ctlTenpoCd" value="<% = Request("ctlTenpoCd") %>">
		<input type="hidden" name="hidShiiresakiCd" value="<% = Request("hidShiiresakiCd") %>">
	</form>
	
</body>
</html>

<script language="JavaScript">
<!--
function jfncSetValue(jSel){
	parent.opener.<%=Request("ctlTenpoCd")%>.value=jSel;
	parent.opener.<%=Request("ctlTenpoCd")%>.focus();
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

