<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<%
'************************************************************************
'*  ファイル名　  : kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/12/27 Ver 001 版数を001とする  by 山村
'*                : 2007/02/20 Rev7.2.23 新勤怠対応 by 安倍
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GE_STYLESHEET %>">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
</head>

<%
'変数宣言
Dim aglngKigyoCd				'所属企業コード
Dim aglngTenpoCd				'所属店舗コード

Dim agvalTblData()				'検索結果データ
Dim agvalTblCnt					'検索結果データ

Dim agintError					'エラー処理コード
Dim agintIdx					'カウンタ

	call asMain()

%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/27 Ver 001 版数を001とする  by 山村
'************************************************************************

	call csOpenTenpoOnlySubWin
	
	aglngKigyoCd   = Session("wk_ComCD")
	aglngTenpoCd   = Session("wk_BrcCD")
	
	'検索条件の店舗データ取得
	if Not (afGetTenpo()) then
		call asErrorHTML
		exit sub
	end if

	'HTML作成
	call asMakeHTML
	
End Sub
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/27 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
<!--HTML本文開始-->
<body>
	<table align="center" height="100%" width="100%">
		<tr><td>
			<form action="meisai.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraMeisai">
				<!--検索条件-->
				<table ALIGN="center" WIDTH="350px" BORDER="1" CELLSPACING="1" CELLPADDING="2"
						bordercolor="<% = GE_TABLE_BORDERCOLOR %>"
						bordercolordark="<% = GE_TABLE_BORDERCOLORDARK %>"
						bordercolorlight="<% = GE_TABLE_BORDERCOLORLIGHT %>">
					<tr>
						<td bgcolor="<% = GE_TABLE_TITLE %>" nowrap colspan=4 align="center">
							<font color="white">検索条件</font>
						</td></tr>
					<tr>
						<td WIDTH="70" bgcolor="<% = GE_TABLE_TITLE %>" nowrap>
							<font color="white">店舗名称</font>
						</td>
						<td nowrap width="200px" bgcolor="<% = GE_TABLE_FIELD %>" colspan="2">
							<select name="selTenpo" style="WIDTH: 100%" size="1">
<%	For agintIdx = 0 To agvalTblCnt - 1 %>
								<option value="<% = agvalTblData(0,agintIdx)%>"><% = agvalTblData(1,agintIdx) %></option>
<%	Next %>
							</select>
						</td>
						<td bgcolor="<% = GE_TABLE_FIELD %>" nowrap>
							<input type="button" name="btnTenpo" value="店舗検索" onclick="csOpenTenpoOnlySubWin('frmKensaku.selTenpo',<%=aglngKigyoCd%>)">
						</td>
					</tr>
				</table>
				<input type="hidden" name="hidPhase" value="0">
			</form>
		</td></tr>
	</table>
</body>
</html>
<%
End Sub
%>

<%
Function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/27 Ver 001 版数を001とする  by 山村
'*            : 2007/02/20 Rev7.2.23 ﾛｸﾞ出力を追加 by 安倍
'************************************************************************
	Dim apstrSql

	afGetTenpo = False

	'店舗マスタからデータ取得
	apstrSql = "SELECT 店舗CD, 店舗名称 FROM M_店舗 "
	apstrSql = apstrSql & " WHERE 企業CD = " & aglngKigyoCd
	apstrSql = apstrSql & " AND 店舗区分=0 "
	apstrSql = apstrSql & " ORDER BY 店舗CD " 
	
	Select Case cfMkArraySearchData(apstrSql,agvalTblCnt,agvalTblData,True)
		Case SQL_SUCCESS
		Case SQL_DATA_NONE
			agintError = 1
			Exit Function
		Case Else
			Call csOutputLogTxt(Err.Number, "afGetTenpo(kensaku.asp):" & Err.Description & ":" & apstrSql, "Error", "gef030")
			agintError = 99
			Exit Function
	End Select

	afGetTenpo = True
	Exit Function
End function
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
'*  更新履歴　: 2001/12/27 Ver 001 版数を001とする  by 山村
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
