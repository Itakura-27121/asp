<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 002
'*  機能概要　　　: 企業食材更新照会の検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2001/04/04 Ver 001 版数を001とする  by 林田
'*				 : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'*				 : 2001/05/01 Ver 003 入力ﾘｾｯﾄの位置変更　by 田中
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************

	Dim aglngTotalData			'地区マスタトータルデータ
	Dim agstrKigyoData()		'地区マスタ格納用配列
	Dim agStrSql				'SQL文文字列
	Dim agblnResultFlg			'結果フラグ
	Dim agstrMsg				'メッセージ

%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<html>
<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--

//検索画面初期時のコマンド画面、明細画面の変更処理
function afCommandRedraw()
{
	parent.fraCommand.location.href="command.asp";
}

//曜日名表示
function afGetYoubiFrom()
{
	<% csGetDayname "document.frmSearch.TaishoFrom_Year","document.frmSearch.TaishoFrom_Month","document.frmSearch.TaishoFrom_Day","YoubiFrom" %>
	return true;
}

function afGetYoubiTo()
{
	<% csGetDayname "document.frmSearch.TaishoTo_Year","document.frmSearch.TaishoTo_Month","document.frmSearch.TaishoTo_Day","YoubiTo" %>
	return true;
}

-->
</script>


<%
	
	'メイン
	call asMain

Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'企業名ゲット
	if not afKigyoM_Get then exit sub

%>
<body onload="document.frmSearch.selHyoujiKensuList.focus();
			  afCommandRedraw();
			  afGetYoubiFrom();
			  afGetYoubiTo();">

<center>
<form action="meisai.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
	<INPUT type="hidden" name="hidPhase">
	
<p>
<table>
	<tr>
	<td>
	<table WIDTH="310px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
<%	'検索結果表示件数%>
		<tr>
			<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>" >
			<font color="white">表示件数</font>
			</td>
			<td NOWRAP WIDTH="165px" bgcolor="<% = MASTER_TABLE_FIELD %>" >
				<select id="selHyoujiKensuList" name="selHyoujiKensuList" style="WIDTH:45px">
					<option value=5>5</option>
					<option value=10 selected>10</option>
					<option value=15>15</option>
					<option value=20>20</option>
					<option value=25>25</option>
				</select>
				<font　color="black">件</font>
			</td>
			
		<%'入力ﾘｾｯﾄの位置変更 Ver 003 by 田中----------------------------------------start%>
			<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" width="80px">
				
				<input type="button" value="入力リセット" style="HEIGHT:20px; WIDTH:80px" id="reset1" 
					name="btnReset" onclick="reset();afGetYoubiFrom();afGetYoubiTo();">
						
			</td>
		<%'-------------------------------------------------------------------------end%>
			
		</tr>
<%	
	'企業名 
		call asSet_Kigyo

	'対象期間From、対象期間To	
		call asSet_Taishokikan 

%>
	</table>
	</td>
	</tr>
</table>	
</form>
</center>
</body>
</html>


<%
end sub
%>

<%
Function afKigyoM_Get()
'************************************************************************
'*  関数名　　: Function afKigyoM_Get() 
'*  版数　　　: 001
'*  機能概要　: 業者企業食材の企業名称ゲット
'*  引数　　　: 無し
'*  戻り値　　: True:成功	False:失敗
'*  備考　　　:
'*  更新履歴　: 2001/04/04 Ver 001 版数を001とする  by 林田
'************************************************************************

	afKigyoM_Get = True

	'HTML作成		
'	agStrSql = " SELECT M_企業仕入先.企業CD,M_企業.企業略称" & _
'			   " FROM M_企業仕入先" & _
'			   " inner join M_企業 on M_企業.企業CD=M_企業仕入先.企業CD" &_
'			   " WHERE M_企業仕入先.仕入先CD=" & Clng(Session("wk_ComCD"))

	agStrSql = "SELECT M_企業選択.企業CD,M_企業.企業略称 " & _
			   "FROM M_企業 INNER JOIN M_企業選択 ON " & _
		       "M_企業.企業CD=M_企業選択.企業CD " & _
		       "WHERE M_企業選択.仕入先CD = " & Session("wk_ComCD") & _
		       " ORDER BY M_企業選択.企業CD"

	'検索データの取得
	agblnResultFlg = cfMkArraySearchData(agStrSql,aglngTotalData,agstrKigyoData,True)

	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		afKigyoM_Get = False
		agstrMsg = "企業仕入先"
		call asErrorHTML_Master()
		exit function
	case SQL_NG
	'Dbエラー時処理
		afKigyoM_Get = False
		call asErrorHTML_Master()
		exit function
	end select
	
end function
%>

<%
Sub asSet_Kigyo()
'************************************************************************
'*  関数名　　: Sub asSet_Kigyo() 
'*  版数　　　: 001
'*  機能概要　: 業者企業食材表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/04/04 Ver 001 版数を001とする  by 林田
'************************************************************************

	Dim aplngIdx		'ループカウンタ
	
%>
	<tr>
		<td NOWRAP WIDTH="60px" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_TITLE %>">
		<font color="white">企業名</font>
		</td>
		<td NOWRAP WIDTH="250px" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<select size="1" id="selKigyoList" name="selKigyoList" style="WIDTH:250px">
			<%
			for aplngIdx=0 to ubound(agstrKigyoData,2)  
			%>
				<option value="<% = agstrKigyoData(0,aplngIdx) %>"><%=agstrKigyoData(1,aplngIdx)%></option>
			<%		
			next
			%>
			</select>
		</td>
	</tr>
<%
end sub
%>

<%
Sub asSet_Taishokikan()
'************************************************************************
'*  関数名　　: Sub asSet_Taishokikan() 
'*  版数　　　: 001
'*  機能概要　: 対象期間From、対象期間To	HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/04/04 Ver 001 版数を001とする  by 林田
'************************************************************************
	Dim apintIdx		'ループカウンタ
	Dim apstrYearFrom
	Dim apstrMonthFrom
	Dim apstrDayFrom

	apstrYearFrom  = Year(Dateadd("m",-1,Date()))
	apstrMonthFrom = Month(Dateadd("m",-1,Date()))
	apstrDayFrom   = Day(Dateadd("m",-1,Date()))

	'HTML作成
	%>
	
	<tr>
		<td NOWRAP WIDTH=60px HEIGHT="20px" bgcolor="<% = MASTER_TABLE_TITLE %>" ROWSPAN="2">
			<font color="white">対象期間</font>
		</td>

		<td noWrap width="250px" HEIGHT="20px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="2">

			<!--年-->
			<select size="1" id="TaishoFrom_Year" name="TaishoFrom_Year" style="HEIGHT: 20px; WIDTH: 55px"
						     onChange=afGetYoubiFrom();>
				<%	For apintIdx = Clng(apstrYearFrom) - 2 to Clng(apstrYearFrom) + 2	%>
						<option value=<%=apintIdx%> 
								<%If Clng(apintIdx) = Clng(apstrYearFrom) Then %> selected <%End If%>>
								<%=apintIdx%></option>
				<%	Next	%>
			</select>年

			<!--月-->
			<select size="1" id="TaishoFrom_Month" name="TaishoFrom_Month" style="HEIGHT: 20px; WIDTH: 40px" 
							 onChange=afGetYoubiFrom();>
				<%	For apintIdx = 1 to 12	%>
						<option value=<%=apintIdx%> 
								<%If Clng(apintIdx) = Clng(apstrMonthFrom) Then %> selected <%End If%>>
								<%=apintIdx%></option>
				<%	Next	%>
			</select>月

			<!--日-->
			<select size="1" id="TaishoFrom_Day" name="TaishoFrom_Day" style="HEIGHT: 20px; WIDTH: 40px"
							 onChange=afGetYoubiFrom();>
				<%	For apintIdx = 1 to 31	%>
						<option value=<%=apintIdx%> 
								<%If Clng(apintIdx) = Clng(apstrDayFrom) Then %> selected <%End If%>>
								<%=apintIdx%></option>
				<%	Next	%>
			</select>日
			<FONT id="YoubiFrom"></FONT>&nbsp;～　
		</td>
		</tr>
		<tr>
		<td noWrap width="250px" HEIGHT="20px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="2">

			<!--年-->
			<select size="1" id="TaishoTo_Year" name="TaishoTo_Year" style="HEIGHT: 20px; WIDTH: 55px"
							 onChange=afGetYoubiTo();>
				<%	For apintIdx = Clng(Year(Date())) - 2 to Clng(Year(Date())) + 2	%>
						<option value=<%=apintIdx%> 
								<%If Clng(apintIdx) = Clng(Year(Date())) Then %> selected <%End If%>>
								<%=apintIdx%></option>
				<%	Next	%>
			</select>年

			<!--月-->
			<select size="1" id="TaishoTo_Month" name="TaishoTo_Month" style="HEIGHT: 20px; WIDTH: 40px"
							 onChange=afGetYoubiTo();>
				<%	For apintIdx = 1 to 12	%>
						<option value=<%=apintIdx%> 
								<%If Clng(apintIdx) = Clng(Month(Date())) Then %> selected <%End If%>>
								<%=apintIdx%></option>
				<%	Next	%>
			</select>月

			<!--日-->
			<select size="1" id="TaishoTo_Day" name="TaishoTo_Day" style="HEIGHT: 20px; WIDTH: 40px"
							 onChange=afGetYoubiTo();>
				<%	For apintIdx = 1 to 31	%>
						<option value=<%=apintIdx%> 
								<%If Clng(apintIdx) = Clng(Day(Date())) Then %> selected <%End If%>>
								<%=apintIdx%></option>
				<%	Next	%>
			</select>日
			<FONT id="YoubiTo"></FONT>　
		</td>

	</tr>
<%
end sub
%>

<%
Sub asErrorHTML_Master()
'************************************************************************
'*  関数名　　: Sub asErrorHTML_Master() 
'*  版数　　　: 001
'*  機能概要　: エラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/23 Ver 001 版数を001とする  by 林田
'************************************************************************

	'HTML作成
	if agblnResultFlg = SQL_NG then
%>
	<script language="JavaScript">
	<!--
	function asMaster_ERROR_HTML()
	{
		parent.location.href="data_none.asp?xMsg=データベースエラー(管理者に問い合わせてください)";
	}
	-->
	</script>
	<body onload="asMaster_ERROR_HTML();">
	</body>
	</html>
<%
	else
%>	
	<script language="JavaScript">
	<!--
	function asMaster_NONE_HTML()
	{
		parent.location.href="data_none.asp?xMsg=" + '<%=agstrMsg%>' + "マスタにデータがありませんでした";
	}
	-->
	</script>
	<body onload="asMaster_NONE_HTML();">
	</body>
	</html>
<%	
	end if
	
end sub
%>


