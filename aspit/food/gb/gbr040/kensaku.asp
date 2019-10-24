<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/08/08 Ver 001 版数を001とする  by 大谷
'*  　　　　　    : 2010/2/24 Ver 10.2.24 帳票SVR化対応、閉店対応 by 大庭
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = WORK_StyleSheet %>">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();


//年月チェック(プレビューボタン押下時)
function afNengetuChk()
{
	//var apstrSysDate = new Date();
	//var apstrY = apstrSysDate.getYear();
	//var apstrM = apstrSysDate.getMonth()+1;
	var xDate;

	//if (apstrM <= 9){
	//	apstrM = "0" + apstrM
	//}
	
	//システム月以後はエラー
	xDate = frmKensaku.Taisho_Year.value + '/' + frmKensaku.Taisho_Month.value;
	if (frmKensaku.hidMonth.value<xDate){
		alert("未来データの入力できません");
	//if (apstrY + "/" + apstrM < frmKensaku.Taisho_Year.value + "/" + frmKensaku.Taisho_Month.value){
	//	alert("システム月以降は入力できません")
		return false;
	}
	
	return true;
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

Dim agintError					'エラー処理コード
Dim agstrSysDate				'システム日付
Dim i							'カウンタ
Dim agintTenpoKbn				'店舗区分（0：店舗 1:本部）
Dim agstrSql					'SQL文
Dim	agstrMonth		'今月度
Dim agstrToday					'当日度
Dim apstrBaseDate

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
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'************************************************************************
	
	aglngKigyoCd   = Session("wk_ComCD")
	aglngTenpoCd   = Session("wk_BrcCD")
	agstrSessionID = session.SessionID
	

	'システム日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)

	'検索条件の締め日取得
	if Not (afGetSimebi()) then
		call asErrorHTML
		exit sub
	end if


	'検索条件の店舗データ取得
	if Not (afGetTenpoKbn()) then
		call asErrorHTML
		exit sub
	end if

	'本部
	if (agintTenpoKbn = "1") then
		'検索条件の店舗データ取得
		if Not (afGetTenpo()) then
			call asErrorHTML
			exit sub
		end if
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
'*  更新履歴　: 2001/08/08 Ver 001 版数を001とする  by 大谷
'*  　　　　　: 2010/2/24 Ver 10.2.24 帳票SVR化対応、閉店対応 by 大庭
'************************************************************************
Dim apintYear_First		'年始め
Dim apintYear_Last		'年終わり
Dim aplngIdx			'ループカウンタ
Dim apintYear
Dim apintMonth
Dim apstrSQL 
Dim apstrTemp()
Dim apintTemp
Dim apstrTempDay
	
	'年始め、終わりセット
	apintYear_First = DatePart("yyyy",dateadd("yyyy",-2,agstrSysDate))
	apintYear_Last = DatePart("yyyy",dateadd("yyyy",1,agstrSysDate))
'	apintYear_Last = left(agstrSysDate,4)
	
'	apintYear  = cint(DatePart("yyyy",agstrSysDate))
	'apintMonth = cint(DatePart("m",agstrSysDate))
	
	apstrSQL = "SELECT 締日,日付切替時刻,月度ﾌﾗｸﾞ FROM M_勤怠基本 WHERE 企業CD = " & aglngKigyoCd
	select case cfMkArraySearchData(apstrSQL,apintTemp,apstrTemp,true)
	case SQL_NG
	'エラー
		agintError = 99
		call asErrorHTML
		exit sub
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 2
		call asErrorHTML
		exit sub
	end select

	apstrTempDay=cfSetDatetime
	
	call csGetGetudo(apstrTempDay,apstrTemp(0,0),apstrTemp(2,0),agstrMonth)	'月度取得
	 
	apintYear  = cint(DatePart("yyyy",agstrMonth))
	apintMonth = month(agstrmonth)
	agstrToday = apstrTempDay	'当日度


%>

	<!--HTML本文開始-->
	<body>
	<form action="crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraPreview">

	<!--検索条件ヘッダ-->
	<table align="center" height="100%" width="100%">
	<tr><td>

	<!--検索条件-->
	<table ALIGN="center" WIDTH="490px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = WORK_TABLE_BORDERCOLOR %>" bordercolordark="<% = WORK_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = WORK_TABLE_BORDERCOLORLIGHT %>">

	<tr>
		<td WIDTH="60px" bgcolor="<% = WORK_TABLE_TITLE %>" nowrap>
			<font color="white">年月</font>
		</td>

		<td noWrap HEIGHT="20px" bgcolor="<% = WORK_TABLE_FIELD %>" colspan="2">
			<!--年-->
			<select size="1" name="Taisho_Year" style="HEIGHT: 20px; WIDTH: 55px">
			<%
			for aplngIdx = apintYear_First to  apintYear_Last
				if (aplngIdx = datepart("yyyy",agstrToday)) then	'システム年か？%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			年
			
			<!--月-->
			<select size="1" name="Taisho_Month" style="HEIGHT: 20px; WIDTH: 40px">
			<%
			for aplngIdx = 1 to  12
		
				if (aplngIdx = datepart("m",agstrToday)) then	'システム月か？%>
					<option value="<%=right("00" & aplngIdx,2)%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=right("00" & aplngIdx,2)%>"><%=aplngIdx%></option><%
				end if
			next 
			%>
			</select>
			月度
			
		</td>
	</tr>
<%
	'本部
	if (agintTenpoKbn = "1") then
%>

	<tr>
		<td WIDTH="100px" bgcolor="<% = WORK_TABLE_TITLE %>" nowrap>
			<font color="white">店舗名</font>
		</td>
		<td nowrap bgcolor="<% = WORK_TABLE_FIELD %>" colspan="1">
			<select name="selTenpo" style="WIDTH: 290px" multiple size="3">
				<option selected value="0">選択無し</option>
			<%
				for i=0 to agvalTblCnt-1
			%>
					<!--<option value="<% = right("0000" & agvalTblData(0,i),4)%>"><% = agvalTblData(1,i) %></option>-->
					<option value="<% = agvalTblData(0,i)%>"><% = agvalTblData(1,i) %></option>
			<%
				next
			%>
			</select>
		</td>
		<td WIDTH="80px" bgcolor="<% = WORK_TABLE_FIELD %>" nowrap>
			<input type ="button" value="店舗検索" name="btnTenpoSubWin"
		     onclick="csOpenTenpoSubWinS_multiChk('frmKensaku.selTenpo',<%=aglngKigyoCd%>,'<%=apstrBaseDate%>',null,0,'',undefined,4)">		
	</tr>
<%
	end if
%>
	<tr height="22px">
		<td nowrap bgcolor="<% = WORK_TABLE_TITLE %>">
		<font color="white">従業員区分</font></td>
		<td nowrap bgcolor="<% = WORK_TABLE_FIELD %>" colspan=2>
			<input type="radio" name="cbxJugyoin" value="0" onclick="rdoJugyoin.value=this.value">社員
			<input type="radio" name="cbxJugyoin" value="1" onclick="rdoJugyoin.value=this.value">ＰＡ
			<input type="radio" name="cbxJugyoin" value="2" checked onclick="rdoJugyoin.value=this.value">全員
			<input type="hidden" name="rdoJugyoin" value="2"></td></tr>
	<tr height="22px">
		<td nowrap bgcolor="<% = WORK_TABLE_TITLE %>">
		<font color="white">ソート順</font></td>
		<td nowrap bgcolor="<% = WORK_TABLE_FIELD %>" colspan=2>
			<input type="radio" name="rdoSort" value="0" onclick="selSort.value=this.value" checked>従業員区分
			<input type="radio" name="rdoSort" value="1" onclick="selSort.value=this.value">従業員コード
			<input type="hidden" name="selSort" value="0">
		</td>
	</tr>
	</table>

	</td>
	</tr>
	
	</table>
	
		<input type="hidden" name="hidUserId" value="<% = Session("LogonID") %>">
		<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
		<input type="hidden" name="hidTenpoCd" value="<% = aglngTenpoCd %>">
		<input type="hidden" name="hidSessionId" value="<% = agstrSessionID %>">
		<input type="hidden" name="hidTenpoKbn" value="<% = agintTenpoKbn %>">
		<input type="hidden" name="hidMonth" value="<%=agstrMonth%>"> 

	</form>
	</body>

	</html>
<%
	call csOpenTenpoSubWinS_multiChk()

End Sub
%>

<%
function afGetTenpoKbn()
'************************************************************************
'*  関数名　　: function afGetTenpoKbn() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'************************************************************************

	afGetTenpoKbn = false
	
	'店舗マスタからデータ取得
	agstrSql = "SELECT M_店舗.店舗区分 " _
			 & "FROM M_店舗 " _
			 & "WHERE M_店舗.企業CD = " & aglngKigyoCd & " " _
			 & "AND	  M_店舗.店舗CD = " & aglngTenpoCd & ""
			 
	select case cfGetSearchData(agstrSql,agintTenpoKbn,True)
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
	
	afGetTenpoKbn = true
	
End function
%>

<%
function afGetSimebi()
'************************************************************************
'*  関数名　　: function afGetSimebi() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の締め日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/08/24 Ver 001 版数を001とする  by 林田
'************************************************************************
Dim apstrTemp()
Dim apintTemp
Dim apstrTempDay
Dim apstrMonth
	afGetSimebi = false
	
	agstrSql = "SELECT 締日,月度ﾌﾗｸﾞ,締日PA,月度ﾌﾗｸﾞPA FROM M_勤怠基本 WHERE 企業CD = " & aglngKigyoCd
	select case cfMkArraySearchData(agstrSql,apintTemp,apstrTemp,true)
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 2
		exit function
	end select

	apstrTempDay=cfSetDatetime

	call csGetGetudo(apstrTempDay,apstrTemp(0,0),apstrTemp(1,0),agstrMonth)	'月度取得
	
	call csGetGetudo(apstrTempDay,apstrTemp(2,0),apstrTemp(3,0),apstrMonth)	'PA月度取得
	
	if agstrMonth < apstrMonth then
		agstrMonth = apstrMonth
	end if
	
	afGetSimebi = true
	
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
'*  　　　　　: 2010/2/24 Ver 10.2.24 帳票SVR化対応、閉店対応 by 大庭
'************************************************************************
dim apstrSql	'SQL文


	afGetTenpo = false
	
	'店舗マスタからデータ取得
'	apstrSql = "SELECT 店舗CD, 店舗名称 " _
'			 & "FROM M_店舗 " _
'			 & "WHERE 企業CD=" & aglngKigyoCd & " " _
'			 & "ORDER BY 店舗CD" 
'	
'	select case cfMkArraySearchData(apstrSql,agvalTblCnt,agvalTblData,True)

	'閉店の基点日取得
	select case cfGetKijunbi(aglngKigyoCd, apstrBaseDate, true)
	case SQL_NG
	'エラー
		agintError = 99
		call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 1
		exit function
	end select	
	
	'店舗データ取得
	select case cfGetTenpo(aglngKigyoCd, apstrBaseDate, 9, agvalTblCnt, agvalTblData, true)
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