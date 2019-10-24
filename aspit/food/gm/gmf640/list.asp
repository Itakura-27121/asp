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
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2001/10/04 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim agstrGyosyaCd
Dim agstrHyojiTbl()
Dim agintError

'メイン
call asMain



Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	agstrGyosyaCd = Session("wk_ComCD")					'業者CD
	
	'表示データ取得
	if afGetData = false then 
		'エラー
		call asErrorHTML
		exit sub
	end if
	
	'HTML出力
	call asMakeHTML	
End sub
%>

<%
function afGetData()
'************************************************************************
'*  関数名　　: function afGetData() 
'*  版数　　　: 001
'*  機能概要　: 表示データを取得
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/10/04 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim xTemp

	afGetData = false

	xStr = "SELECT M_企業仕入先.企業CD,M_企業.企業略称 "
	xStr = xStr & "FROM M_企業仕入先 INNER JOIN M_企業 ON M_企業仕入先.企業CD = M_企業.企業CD "
	xStr = xStr & "WHERE M_企業仕入先.仕入先CD = " & agstrGyosyaCd & " "
	xStr = xStr & "ORDER BY M_企業仕入先.企業CD"
	select case cfMkArraySearchData(xStr,xTemp,agstrHyojiTbl,true)	
	case SQL_DATA_NONE
		agintError = 96
		exit function
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	end select
		

	afGetData = true
End function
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
'*  更新履歴　: 2001/10/04 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim i
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<script Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化
function SetData(){
	frmKensaku_date.hidKigyoCd.value = frmKensaku.hidKigyoCd.value;
	frmKensaku_date.hidHyojiKensu.value = frmKensaku.hidHyojiKensu.value;
}
-->
</script>
</head>
<body onLoad="SetData();">
<table WIDTH="100%" HEIGHT="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0"><tr><td>
<form action="meisai.asp" method="post" name="frmKensaku_date" target="fraMeisai">
<input type="hidden" name="hidKigyoCd"><input type="hidden" name="hidHyojiKensu"></form>
<table WIDTH="240px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" 
bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
<form action="meisai_top.asp" method="post" name="frmKensaku" target="fraMeisai_Top">
<tr>
	<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" nowrap>
		<font color="white">表示件数</font></td>
	<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" width="200px" nowrap>
		<select size="1" name="hidHyojiKensu" style="WIDTH:55px" onchange="SetData();">
			<option value="5">5</option>
			<option value="10" selected>10</option>
			<option value="15">15</option>
			<option value="20">20</option>
			<option value="25">25</option>
		</select>件</td></tr>
<tr>
	<td bgcolor="<% = MASTER_TABLE_TITLE %>"  nowrap>
		<font color="white">企業名</font></td>
	<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap>
		<select size="1" name="hidKigyoCd" style="WIDTH:100%" onchange="SetData();">
		<option value="<%=agstrHyojiTbl(0,0)%>" selected><%=agstrHyojiTbl(1,0)%></option>
		<%
		for i=1 to ubound(agstrHyojiTbl,2)%>
			<option value="<%=agstrHyojiTbl(0,i)%>"><%=agstrHyojiTbl(1,i)%></option><%
		next%>
		</select></td></tr></table>
		
		</form></table>
</tr></td></table>
</body></html>
<%
End Sub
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
'*  更新履歴　: 2001/10/04 Ver 001 版数を001とする  by 志藤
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