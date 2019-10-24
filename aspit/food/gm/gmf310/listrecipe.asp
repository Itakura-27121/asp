<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 002
'*  機能概要　　　: レシピマスタの第二検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2000/02/21 Ver 001 版数を001とする  by 林田
'*				 : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%=MASTER_STYLESHEET%>">

<script Language="JavaScript">
<!--

history.forward(); //ブラウザの戻るボタンを無効化

//-->
</script>
</head>

<%
	
	'メイン
	call Main

Sub Main()
Dim xSql		'SQL
Dim xMenuTbl	'ﾃｰﾌﾞﾙ名
Dim xKeyKbn		'Key区分(0:業態,1:店舗)
Dim xKeyNm		'KeyNm
Dim xKeyCd		'KeyCd
Dim xNewNm		'新旧区分
Dim xRecipe		'ﾚｼﾋﾟ設定単位
Dim xTemp()
Dim xCnt
Const COL_MENUCD=0
Const COL_MENUNM=1
Const COL_BAIKA=4
Const COL_GENKA=2
Const COL_GENKARATE=5
Const COL_KEYNAME=3

'---- add-sta (Rev 9.11.30) by y.ikematsu ----
	Dim xBaseDate
'---- add-end (Rev 9.11.30) by y.ikematsu ----

	'セッションチェック
	if not cfSessionChk then exit sub

'---- add-sta (Rev 9.11.30) by y.ikematsu ----
	'検索条件(対象日付)の設定
	xBaseDate = Request("hidSearchDate")
'---- add-end (Rev 9.11.30) by y.ikematsu ----
	

	if Request("selTenpoList")="" then
		xMenuTbl = "M_ﾒﾆｭｰ"
		xKeyKbn = "0"
		xKeyNm = "業態"
		xKeyCd = Request("selGyotaiList")
		if xKeyCd="" then
			xKeyCd=0
		end if
	else
		xMenuTbl = "M_店舗ﾒﾆｭｰ"
		xKeyKbn = "1"
		xKeyNm = "店舗"
		xKeyCd = Request("selTenpoList")
	end if
	if Request("radOldNewKbn")="2" then
		xNewNm="新"
	end if
	
	if Request("radMenukbn")="0" then
	'ﾒﾆｭｰ

	'---- upd-sta (Rev 9.11.30) by y.ikematsu ----
		'xSql = "SELECT " & xMenuTbl & ".ﾒﾆｭｰCD," & xNewNm & "ﾒﾆｭｰ名称," & xNewNm & "原価," & xKeyNm & "名称"
		'xSql = xSql & "," & xNewNm & "売価," & xNewNm & "原価率"
		'xSql = xSql & "," & xNewNm & "予約日"
		
		if Request("radOldNewKbn")="0" then
			xSql = "SELECT " & xMenuTbl & ".ﾒﾆｭｰCD" 
			xSql = xSql & ",CASE WHEN 新予約日 <> '9999/99/99' THEN case when 新予約日 <= '" & xBaseDate & "' THEN 新ﾒﾆｭｰ名称 " 
			xSql = xSql & "ELSE ﾒﾆｭｰ名称 END ELSE ﾒﾆｭｰ名称 END "
			xSql = xSql & "as ﾒﾆｭｰ名称 "
			xSql = xSql & ",CASE WHEN 新予約日 <> '9999/99/99' THEN case when 新予約日 <= '" & xBaseDate & "' THEN 新原価 " 
			xSql = xSql & "ELSE 原価 END ELSE 原価 END "
			xSql = xSql & "as 原価 "
			xSql = xSql & "," & xKeyNm & "名称"
			xSql = xSql & ",CASE WHEN 新予約日 <> '9999/99/99' THEN case when 新予約日 <= '" & xBaseDate & "' THEN 新売価 " 
			xSql = xSql & "ELSE 売価 END ELSE 売価 END "
			xSql = xSql & "as 売価 "
			xSql = xSql & ",CASE WHEN 新予約日 <> '9999/99/99' THEN case when 新予約日 <= '" & xBaseDate & "' THEN 新原価率 " 
			xSql = xSql & "ELSE 原価率 END ELSE 原価率 END "
			xSql = xSql & "as 原価率 "
			xSql = xSql & ",CASE WHEN 新予約日 <> '9999/99/99' THEN case when 新予約日 <= '" & xBaseDate & "' THEN 新予約日 " 
			xSql = xSql & "ELSE 予約日 END ELSE 予約日 END "
			xSql = xSql & "as 予約日 "
		else
			xSql = "SELECT " & xMenuTbl & ".ﾒﾆｭｰCD," & xNewNm & "ﾒﾆｭｰ名称," & xNewNm & "原価," & xKeyNm & "名称"
			xSql = xSql & "," & xNewNm & "売価," & xNewNm & "原価率"
			xSql = xSql & "," & xNewNm & "予約日"
		end if
	'---- upd-end (Rev 9.11.30) by y.ikematsu ----s
		xSql = xSql & " FROM " & xMenuTbl
		xSql = xSql & " LEFT JOIN M_" & xKeyNm 
		xSql = xSql & "   ON " & xMenuTbl & ".企業CD=M_" & xKeyNm & ".企業CD"
		xSql = xSql & "  AND " & xMenuTbl & "." & xKeyNm & "CD=M_" & xKeyNm & "." & xKeyNm & "CD"
		xSql = xSql & " WHERE " & xMenuTbl & ".企業CD=" & Session("Wk_ComCd")
		xSql = xSql & " AND " & xMenuTbl & "." & xKeyNm & "CD=" & xKeyCd
		xSql = xSql & " AND " & xMenuTbl & ".ﾒﾆｭｰCD='" & Request("hidmenuCd") & "' "
	else
	'半製品
		xSql = " SELECT M_企業食材.企業食材CD, M_企業食材.企業食材名称, M_企業食材.半製品原価," & xKeyNm & "名称"
		xSql = xSql & " FROM M_企業食材"
		xSql = xSql & " LEFT JOIN (SELECT * FROM M_" & xKeyNm & " WHERE 企業CD=" & Session("Wk_ComCd") & " AND " & xKeyNm & "CD=" & xKeyCd & ") WK_KEY"
		xSql = xSql & "   ON M_企業食材.企業CD=WK_KEY.企業CD"
		xSql = xSql & " WHERE M_企業食材.企業CD=" & Session("Wk_ComCd")		
		xSql = xSql & " AND 半製品区分=1"
		xSql = xSql & " AND M_企業食材.企業食材CD='" & Request("hidmenuCd") & "'"
	end if

	'検索結果を配列に格納
	select case cfMkArraySearchData(xSql,xCnt,xTemp,true)
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(3)
		exit sub
	case SQL_NG
	'エラー
		call asErrorHTML(SQL_NG)
		exit sub
	case else
	end select	
	
	select case Request("radOldNewKbn")
	case "0"
		xNewNm="共通"
	case "1"
		xNewNm="旧ﾒﾆｭｰ"
	case "2"
		xNewNm="新ﾒﾆｭｰ"
	end select
	
	select case Request("radRecipeKbn")
	case "0"
		xRecipe="企業設定"
	case "1"
		xRecipe="業態設定"
	case "2"
		xRecipe="業態/店舗共通設定"
	case "3"
		xRecipe="店舗設定"
	end select
		
%>
<body>

	<table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<%=MASTER_TABLE_BORDERCOLOR%>" bordercolordark="<%=MASTER_TABLE_BORDERCOLORDARK%>" bordercolorlight="<%=MASTER_TABLE_BORDERCOLORLIGHT%>">
	<tr height="21px">
		<td bgcolor="<%=MASTER_TABLE_TITLE%>" width="90px" NOWRAP>
			<font color="white"><%=xKeyNm%>名</font></td>
		<td bgcolor="<%=MASTER_TABLE_FIELD%>" width="230px" NOWRAP ALIGN="left">
			<%=cfSetSpace(xTemp(COL_KEYNAME,0))%></td></tr>
<%	if Request("radMenukbn")="0" then	%>
	<tr height="21px">
		<td bgcolor="<%=MASTER_TABLE_TITLE%>" NOWRAP>
			<font color="white">メニューコード</font></td>
		<td bgcolor="<%=MASTER_TABLE_FIELD%>" NOWRAP ALIGN="left">
			<%=xTemp(COL_MENUCD,0)%></td></tr>
	<tr height="21px">
		<td bgcolor="<%=MASTER_TABLE_TITLE%>" nowrap>
			<font color="white">メニュー名称</font></td>
		<td  NOWRAP bgcolor="<%=MASTER_TABLE_FIELD%>">
			<%=xTemp(COL_MENUNM,0)%></td></tr>
	<tr height="21px">
		<td bgcolor="<%=MASTER_TABLE_TITLE%>" nowrap>
			<font color="white">新旧区分</font></td>
		<td  NOWRAP bgcolor="<%=MASTER_TABLE_FIELD%>">
			<%=xNewNm%></td></tr>
<%	else	%>
	<tr height="21px">
		<td bgcolor="<%=MASTER_TABLE_TITLE%>" NOWRAP>
			<font color="white">食材コード</font></td>
		<td bgcolor="<%=MASTER_TABLE_FIELD%>" NOWRAP ALIGN="left">
			<%=xTemp(COL_MENUCD,0)%></td></tr>
	<tr height="21px">
		<td bgcolor="<%=MASTER_TABLE_TITLE%>" nowrap>
			<font color="white">食材名称</font></td>
		<td  NOWRAP bgcolor="<%=MASTER_TABLE_FIELD%>">
			<%=xTemp(COL_MENUNM,0)%></td></tr>
<%	end if	%>
	<tr height="21px">
		<td bgcolor="<%=MASTER_TABLE_TITLE%>" nowrap>
			<font color="white">ﾚｼﾋﾟ設定単位</font></td>
		<td  NOWRAP bgcolor="<%=MASTER_TABLE_FIELD%>">
			<%=xRecipe%></td></tr>
<%	if Request("radMenukbn")="0" then	%>
	<tr height="21px">
		<td bgcolor="<%=MASTER_TABLE_TITLE%>" nowrap>
			<font color="white">売価</font></td>
		<td NOWRAP bgcolor="<%=MASTER_TABLE_FIELD%>" ALIGN="left">
			<%=FormatNumber(xTemp(COL_BAIKA,0),0)%></td></tr>
<%	end if	%>
	<tr height="21px">
		<td bgcolor="<%=MASTER_TABLE_TITLE%>" nowrap>
			<font color="white">原価</font></td>
		<td NOWRAP bgcolor="<%=MASTER_TABLE_FIELD%>" ALIGN="left">
			<%=FormatNumber(xTemp(COL_GENKA,0),0)%></td></tr>
<%	if Request("radMenukbn")="0" then	%>
	<tr height="21px">
		<td bgcolor="<%=MASTER_TABLE_TITLE%>" nowrap>
			<font color="white">原価率</font></td>
		<td NOWRAP bgcolor="<%=MASTER_TABLE_FIELD%>" ALIGN="left">
			<%=FormatNumber(xTemp(COL_GENKARATE,0),2)%></td></tr>
<%	end if	%>
	</table>

</body>
</html>
<%
end sub
%>

<%
Sub asErrorHTML(pErr)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: apintErrorNumber:エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/02/20 Ver 001 版数を001とする  by 林田
'*  更新履歴　: 2006/07/10 Ver 002 全面見直し  by 山村
'************************************************************************
	'HTML作成%>
	
<script language="JavaScript">
<!--
function ajsubmit()
{
	parent.location.href="data_none.asp?pErr=<%=pErr%>" 
}
//-->
</script>
<body onload="ajsubmit();">
</body>
</html>
<%	
end sub
%>

