<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/10/04 Ver 001 版数を001とする  by 高松
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GE_STYLESHEET %>">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();

//入力リセット
function afReset()
{
	frmKensaku.selTenpo.selectedIndex=0;
	frmKensaku.selWeek.selectedIndex=0;
	frmKensaku.selTimeKbn.selectedIndex=0;
}
//-->
</script>

</head>

<%
'変数宣言
Dim aglngKigyoCd				'所属企業コード
Dim aglngTenpoCd				'所属店舗コード
Dim agstrSessionID				'セッションID

Dim agvalTblData()				'検索結果データ
Dim agvalTblCnt					'検索結果データ

Dim agvalShiftData()			'検索結果データ
Dim agvalShiftCnt				'検索結果データ


Dim agintError					'エラー処理コード
Dim agstrSysDate				'システム日付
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
'*  更新履歴　: 2001/10/04 Ver 001 版数を001とする  by 高松
'************************************************************************
	
	aglngKigyoCd   = Session("wk_ComCD")
	aglngTenpoCd   = Session("wk_BrcCD")
	agstrSessionID = session.SessionID
	
	'システム日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)
	
	'検索条件の店舗データ取得
	if Not (afGetTenpo()) then
		call asErrorHTML
		exit sub
	end if

	'シフト基本データ取得
	if Not (afGetTimeKbn()) then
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
'*  更新履歴　: 2001/10/04 Ver 001 版数を001とする  by 高松
'************************************************************************

%>

	<!--HTML本文開始-->
	<body>
	<form action="meisai.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraMeisai">

	<!--検索条件ヘッダ-->
	<table align="center" height="100%" width="100%">
	<tr><td>

	<!--検索条件-->
	<table ALIGN="center" WIDTH="350px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = GE_TABLE_BORDERCOLOR %>" bordercolordark="<% = GE_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GE_TABLE_BORDERCOLORLIGHT %>">
<%	if Session("wk_ComType")="4" then	%>
		<input type="hidden" name="selTenpo" value="<% = right("0000" & aglngTenpoCd,4)%>">
<%	else	%>
	<tr>
		<td WIDTH="110" bgcolor="<% = GE_TABLE_TITLE %>" nowrap>
			<font color="white">店舗</font>
		</td>
		<td nowrap HEIGHT="20px" bgcolor="<% = GE_TABLE_FIELD %>" colspan="2">
			<select name="selTenpo" style="WIDTH: 270px" size="1">
			<%
				for agintIdx = 0 to agvalTblCnt - 1
			%>
					<option value="<% = right("0000" & agvalTblData(0,agintIdx),4)%>"><% = agvalTblData(1,agintIdx) %></option>
			<%
				next
			%>
			</select>
		</td>
	</tr>
<%	end if	%>	
	<tr>
		<td WIDTH="110px" bgcolor="<% = GE_TABLE_TITLE %>" nowrap>
			<font color="white">曜日</font>
		</td>
		<td noWrap WIDTH="270px" HEIGHT="20px" bgcolor="<% = GE_TABLE_FIELD %>" colspan="1">
			<select size="1" name="selWeek" style="HEIGHT: 20px; WIDTH: 55px">
				<option value="2" selected>月</option>
				<option value="3">火</option>
				<option value="4">水</option>
				<option value="5">木</option>
				<option value="6">金</option>
				<option value="7">土</option>
				<option value="1">日</option>
			</select>
		</td>
	</tr>
	
<!--
	<tr>
		<td WIDTH="110px" bgcolor="<% = GE_TABLE_TITLE %>" nowrap>
			<font color="white">出力時間区分</font>
		</td>
		<td noWrap HEIGHT="20px" bgcolor="<% = GE_TABLE_FIELD %>" colspan="2">
			<select size="1" name="selTimeKbn" style="HEIGHT: 20px; WIDTH: 100px">
				<option value="0" selected>精算時間</option>
				<option value="1">ｵｰﾀﾞｰ時間</option>
			</select>
		</td>
	</tr>
-->
	</table>

	</td>
	</tr>
	</table>
		<input type="hidden" name="hidPhase" value="0">
		<input type="hidden" name="selTimeKbn" value="<%= agvalShiftData(0,0) %>">		
	</form>
	</body>

	</html>
<%

End Sub
%>

<%
function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'************************************************************************
dim apstrSql	'SQL文

	afGetTenpo = false
	
	'店舗マスタからデータ取得
	apstrSql = "SELECT 店舗CD, 店舗名称 " _
			 & "FROM M_店舗 " _
			 & "WHERE 企業CD=" & aglngKigyoCd & " " _
			 & "AND 店舗区分=0" _
			 & "ORDER BY 店舗CD" 
	
	select case cfMkArraySearchData(apstrSql,agvalTblCnt,agvalTblData,True)
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 1
		exit function
	case SQL_SUCCESS

	end select
	
	afGetTenpo = true
	
End function
%>
<%
function afGetTimeKbn()
'************************************************************************
'*  関数名　　: function afGetTimeKbn() 
'*  版数　　　: 001
'*  機能概要　: シフト基本Ｍより時間区分(ｵｰﾀﾞｰ,精算)取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/02 Ver 001 版数を001とする  by 山口
'************************************************************************
dim apstrSql	'SQL文

	afGetTimeKbn = false
	
	'シフト基本マスタからデータ取得
	apstrSql = "SELECT 出力時間区分 " _
			 & "FROM M_ｼﾌﾄ基本 " _
			 & "WHERE 企業CD=" & aglngKigyoCd
	
	select case cfMkArraySearchData(apstrSql,agvalShiftCnt,agvalShiftData,True)
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 1
		exit function
	case SQL_SUCCESS

	end select
	
	afGetTimeKbn = true
	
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
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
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