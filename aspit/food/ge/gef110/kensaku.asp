<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ?t?@?C?????@  : kensaku.asp
'*  ?A???@?@?@?@?@: 001
'*  ?@?\?T?v?@?@?@: ???o?a?E?d?\?|
'*  ?o?l?@?@?@?@?@:
'*  ?X?V???d?@?@?@: 2001/10/04 Ver 001 ?A???d001?A??E?e  by ????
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

Dim agvalBusyoData()			'検索結果データ
Dim agvalBusyoCnt				'検索結果データ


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

	'検索条件のｼﾌﾄ基本データ取得
	if Not (afGetShift()) then
		call asErrorHTML
		exit sub
	end if

	'検索条件の部署データ取得
	if Not (afGetBusyo()) then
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
		<td nowrap HEIGHT="20px" bgcolor="<% = GE_TABLE_FIELD %>" >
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
<!--

	<tr>
		<td WIDTH="110px" bgcolor="<% = GE_TABLE_TITLE %>" nowrap>
			<font color="white">曜日</font>
		</td>
		<td noWrap WIDTH="160px" HEIGHT="20px" bgcolor="<% = GE_TABLE_FIELD %>" colspan="1">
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
		<td nowrap width="100px" bgcolor="<% = GE_TABLE_FIELD %>" colspan="1">
			<input type="button" name="resBtn" style="WIDTH:100%" value="入力リセット" onclick="frmKensaku.reset();">
		</td>
-->
	</tr>
	
	<tr>
		<td WIDTH="110px" bgcolor="<% = GE_TABLE_TITLE %>" nowrap>
			<font color="white">部署</font>
		</td>
		<td noWrap HEIGHT="20px" bgcolor="<% = GE_TABLE_FIELD %>">
			<select id="sel1" name="selBusyo"> 
			<%	
				call csMakeList(agvalBusyoData,0,1,null,false,agvalBusyoCnt) 
			%>
			</select>		
		</td>
	</tr>

	<tr>
		<td  bgcolor="#DCDCDC" nowrap colspan="2" align="center">
        <font color="#0000FF">
          	<%
			if agvalShiftData(0,0) = "2" then
				Response.Write "確定人数入力"
			else
				'Response.Write "売上金額[<font color=red>\100,000</font>]に要する必要人数入力"
				Response.Write "売上実績金額に対する必要人数入力"
			end if  
			%>
		</font>
		</td>
	</tr>


	</table>

	</td>
	</tr>
	</table>
		<input type="hidden" name="hidPhase" value="0">
		<input type="hidden" name="hidPatern" value=<%=agvalShiftData(0,0)%>>		
	</form>
	</body>

	</html>
<%

End Sub
%>

<%
function afGetShift()
'************************************************************************
'*  関数名　　: function afGetShift() 
'*  版数　　　: 001
'*  機能概要　: 検索条件のシフト基本データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/03/04 Ver 001 版数を001とする  by 山口
'************************************************************************
dim apstrSql	'SQL文

	afGetShift = false
	
	'店舗マスタからデータ取得
	apstrSql = "SELECT 必要人数区分 " _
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
		'標準生産性のとき、フラグを1に設定
		if agvalShiftData(0,0) = "0" then
			agvalShiftData(0,0) = "1"
		end if
	end select
	
	afGetShift = true
	
End function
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
function afGetBusyo()
'************************************************************************
'*  関数名　　: function afGetBusyo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の部署データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'************************************************************************
dim apstrSql	'SQL文
	
	afGetBusyo = false

	'部署マスタからデータ取得
	apstrSql = "SELECT 部署CD, 部署名称 " _
			 & "FROM M_部署 " _
			 & "WHERE 企業CD=" & aglngKigyoCd & " " _
			 & "ORDER BY 部署CD" 
	
	select case cfMkArraySearchData(apstrSql,agvalBusyoCnt,agvalBusyoData,True)
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 2
		exit function
	case SQL_SUCCESS

	end select
		
	afGetBusyo = true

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