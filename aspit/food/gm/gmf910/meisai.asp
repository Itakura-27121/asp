<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/07/19 Ver 001 版数を001とする  by 中本
'************************************************************************
%>

<%
Dim agintError				'エラーCD
Dim agstrKigyoCd			'引継ぎ企業CD
Dim agstrSyokuzaiCd			'引継ぎ食材CD
Dim agstrData()

'メイン
call asMain
%>

<%	
Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	agstrKigyoCd = Session("wk_ComCD")					'引継ぎ企業CD
	agstrSyokuzaiCd = Request("hidSyokuzaiCd")			'引継ぎ食材CD
	
	agintError = 0										'エラーコード(初期化)

	'表示データ取得
	call afGetData
	if agintError <> 0 then
		'エラー画面へ
		call asErrorHTML
	else
		'HTML出力
		call asMakeHTML	
	end if
	
End sub
%>

<%
sub afGetData() 
'************************************************************************
'*  関数名　　: Sub afGetData() 
'*  版数　　　: 002
'*  機能概要　: 明細表示のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/06/04 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim xStr
	Dim xTemp
	
	xStr = " SELECT M_企業食材.企業CD, M_企業食材.企業食材CD, M_企業食材.企業食材名称" & _
		   ",M_企業食材.大分類CD, M_大分類.大分類名称, M_企業食材.中分類CD, M_中分類.中分類名称" & _
		   " FROM (M_企業食材 LEFT JOIN M_大分類 ON (M_企業食材.大分類CD = M_大分類.大分類CD) AND (M_企業食材.企業CD = M_大分類.企業CD)) " & _
		   " LEFT JOIN M_中分類 ON (M_企業食材.中分類CD = M_中分類.中分類CD) AND (M_企業食材.大分類CD = M_中分類.大分類CD) AND (M_企業食材.企業CD = M_中分類.企業CD) " & _
		   " WHERE (((M_企業食材.企業CD)=" & agstrKigyoCd & ") AND ((M_企業食材.企業食材CD)='" & agstrSyokuzaiCd & "'))"

	'検索データの取得
	select case cfMkArraySearchData(xStr,xTemp,agstrData,True)
	case SQL_DATA_NONE
		agintError = SQL_DATA_NONE
		exit sub
	case SQL_DATA_DEL
	'データ無し処理 
		agintError = SQL_DATA_DEL
		exit sub
	case SQL_NG
		agintError = SQL_NG
		exit sub
	end select	

End sub
%>


<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: 表示配列のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/08 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</head><body>

<table WIDTH="700px" HEIGHT="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
<tr height="20px" >
	<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="20%" nowrap align="center">
		<font color="white">食材ｺｰﾄﾞ</font></td>
	<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="40%" nowrap align="center">
		<font color="white">食材名</font></td>
	<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="20%" nowrap align="center">
		<font color="white">大分類名</font></td>
	<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="20%" nowrap align="center">
		<font color="white">中分類名</font></td>
</tr>
<tr height="20px" >
	<td bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap align="right">
		<% = cfSetSpace(agstrData(1,0)) %></td>
	<td bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap align="left">
		<% = cfSetSpace(agstrData(2,0)) %></td>
	<td bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap align="left">
		<% = cfSetSpace(agstrData(4,0)) %></td>
	<td bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap align="left">
		<% = cfSetSpace(agstrData(6,0)) %></td>
</tr>
</table>

</body>
<script Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化
-->
</script>
</html>
<%	
End sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/15 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = agintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>

