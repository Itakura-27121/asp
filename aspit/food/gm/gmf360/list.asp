<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 002
'*  機能概要　　　: 仕入先カレンダーマスタの検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2000/01/24 Ver 001 版数を001とする  by 中本
'*				 : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//検索画面初期時のコマンド画面、明細画面の変更処理
function afCommandRedraw()
{
	parent.fraCommand.location.href="command.asp";
}

//対象日チェック(検索ボタン押下時)
function afTaishobiChk()
{
	//妥当チェック
	<% csChkDate "document.frmSearch.TaishoFrom_Year","document.frmSearch.TaishoFrom_Month","document.frmSearch.TaishoFrom_Day" %>
	<% csChkDate "document.frmSearch.TaishoTo_Year","document.frmSearch.TaishoTo_Month","document.frmSearch.TaishoTo_Day" %>
	//大小比較チェック
	<% csDatecompare "document.frmSearch.TaishoFrom_Year","document.frmSearch.TaishoFrom_Month","document.frmSearch.TaishoFrom_Day","document.frmSearch.TaishoTo_Year","document.frmSearch.TaishoTo_Month","document.frmSearch.TaishoTo_Day" %>
	return true;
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
</head>

<%
	Dim agstrShiiresakiMData()	'仕入先Mデータ
	Dim agstrTblData()			'検索結果データ
	Dim aglngRcdNum				'レコードナンバー
	Dim aglngTotalData			'検索データ総数
	Dim agblnResultFlg			'検索結果フラグ
	
	Dim aglngKigyoCd			'引継企業コード
	dim agstrUserId				'引継ﾕｰｻﾞID
	Dim aglngHyojiKensu			'検索結果表示件数
	Dim agstrFrom				'検索FROM
	Dim agstrTo					'検索To
	Dim aglngShiiresakiCd		'仕入先コード	
	
	'メイン
	call Main
	
Sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub

	'引継情報を変数に格納
	aglngKigyoCd = Session("wk_ComCD")
	agstrUserId = Session("LogonID")

%>
	<center>
	<body onload="document.frmSearch.selHyoujiKensuList.focus();afCommandRedraw();afGetYoubiFrom();afGetYoubiTo();">
	<form action="meisai.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
	<input type="hidden" name="hidShiiresakiCd" value="<%=aglngKigyoCd%>">
	<input type="hidden" name="hidUserId" value="<%=agstrUserId%>">
	
	<p>
	<table>
	<tr>
	<td>
	<table WIDTH="335px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
<%	'検索結果表示件数%>
		<tr>
			<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>" >
			<font color="white">表示件数</font>
			</td>
			<td NOWRAP WIDTH="270px" bgcolor="<% = MASTER_TABLE_FIELD %>" >
				<select id="selHyoujiKensuList" name="selHyoujiKensuList" style="WIDTH:45px">
					<option value=5>5</option>
					<option value=10 selected>10</option>
					<option value=15>15</option>
					<option value=20>20</option>
					<option value=25>25</option>
				</select>
				<font　color="black">件</font>
			</td>
		</tr>
<%	
	'対象期間From、対象期間To	
		call asSet_Taishokikan 
%>
	</table>
	</td>
	<td>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" height="100%">
			<tr>
				<input type="button" value="入力リセット" style="WIDTH: 80px" id="reset1" name="resClear" onclick="reset();afGetYoubiFrom();afGetYoubiTo();">
			</tr>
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
Sub asSet_Taishokikan()
'************************************************************************
'*  関数名　　: Sub asSet_Taishokikan() 
'*  版数　　　: 001
'*  機能概要　: 検索条件部の対象期間データセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: デフォルト値：システム日付～システム日付の1ヶ月後
'*  更新履歴　: 2000/01/24 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim aplngYear_First		'年始め
	Dim aplngYear_Last		'年終わり
	Dim aplngIdx			'ループカウンタ

	'年始め、終わりセット
	aplngYear_First = DatePart("yyyy",dateadd("yyyy",-2,now))
	aplngYear_Last = DatePart("yyyy",dateadd("yyyy",2,now))
%>	
	<tr>
		<td NOWRAP WIDTH=65px HEIGHT="40px" bgcolor="<% = MASTER_TABLE_TITLE %>" rowspan="2" >
		<font color="white">対象期間</font>
		</td>
		<td noWrap width="270px" HEIGHT="20px" bgcolor=<% = MASTER_TABLE_FIELD %>>
	<%'年Fromセット%>
			<select id="TaishoFrom_Year" name="TaishoFrom_Year" style="HEIGHT: 20px; WIDTH: 55px" onChange=afGetYoubiFrom();>
			<%
			for aplngIdx = aplngYear_First to  aplngYear_Last
				if aplngIdx = DatePart("yyyy",now) then	'システム年か？%>
					<option value=<%=aplngIdx%> selected><%=aplngIdx%></option>
				<%else%>
					<option value=<%=aplngIdx%>><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			年
			
	<%'月Fromセット%>
			<select id="TaishoFrom_Month" name="TaishoFrom_Month" style="HEIGHT: 20px; WIDTH: 40px" onChange=afGetYoubiFrom();>
			<%
			for aplngIdx = 1 to  12
				if aplngIdx = DatePart("m",now) then	'システム月か？%>
					<option value=<%=aplngIdx%> selected><%=aplngIdx%></option>
				<%else%>
					<option value=<%=aplngIdx%>><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			月
			
	<%'日Fromセット%>
			<select id="TaishoFrom_Day" name="TaishoFrom_Day" style="HEIGHT: 20px; WIDTH: 40px" onChange=afGetYoubiFrom();>
			<%
			for aplngIdx = 1 to  31
				if aplngIdx = DatePart("d",now) then	'システム日か？%>
					<option value=<%=aplngIdx%> selected><%=aplngIdx%></option>
				<%else%>
					<option value=<%=aplngIdx%>><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			日
			<FONT id="YoubiFrom"></FONT>&nbsp;～　
		</td>
	</tr>
	<tr>
		<td noWrap width="270px" HEIGHT="20px" bgcolor=<% = MASTER_TABLE_FIELD %>>
	<%'年Toセット%>
			<select id="TaishoTo_Year" name="TaishoTo_Year" style="HEIGHT: 20px; WIDTH: 55px" onChange=afGetYoubiTo();>
			<%
			for aplngIdx = aplngYear_First to  aplngYear_Last
				if aplngIdx = DatePart("yyyy",dateadd("m",1,now)) then	'システム日付＋1ヶ月か？%>
					<option value=<%=aplngIdx%> selected><%=aplngIdx%></option>
				<%else%>
					<option value=<%=aplngIdx%>><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			年
			
	<%'月Toセット%>
			<select id="TaishoTo_Month" name="TaishoTo_Month" style="HEIGHT: 20px; WIDTH: 40px" onChange=afGetYoubiTo();>
			<%
			for aplngIdx = 1 to  12
				if aplngIdx = DatePart("m",dateadd("m",1,now)) then	'システム日付＋1ヶ月か？%>
					<option value=<%=aplngIdx%> selected><%=aplngIdx%></option>
				<%else%>
					<option value=<%=aplngIdx%>><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			月
			
	<%'日Toセット%>
			<select id="TaishoTo_Day" name="TaishoTo_Day" style="HEIGHT: 20px; WIDTH: 40px" onChange=afGetYoubiTo();>
			<%
			for aplngIdx = 1 to  31
				if aplngIdx = DatePart("d",dateadd("m",1,now)) then	'システム日付＋1ヶ月か？%>
					<option value=<%=aplngIdx%> selected><%=aplngIdx%></option>
				<%else%>
					<option value=<%=aplngIdx%>><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			日
			<FONT id="YoubiTo"></FONT>
		</td>
	</tr>
<%
end sub
%>

