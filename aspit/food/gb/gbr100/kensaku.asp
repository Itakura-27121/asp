<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/10/02 Ver 001 版数を001とする  by にしむら
'*  　　　　　　　: 2004/02/04 Ver 002 人件費の従業員区分選択機能対応    by toho大森
'*  　　　　	　: 2010/2/24 Ver 10.2.24 帳票SVR化対応、閉店対応 by 大庭
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
Dim agstrDateN_F				'対象期間FROM
Dim agstrDateN_T				'対象期間TO
Dim agstrDateG_F				'対象期間月度FROM
Dim agstrDateG_T				'対象期間月度TO
Dim agstrKessanD				'決算日
Dim agstrKessanM				'決算月
dim agintNendoFlg
dim agstrNendo
dim agintGetudoFlg
dim agstrGetudo
Dim apstrBaseDate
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
	var apFromYear = document.frmKensaku.FromYear.value;
	var apFromMonth = document.frmKensaku.FromMonth.value;
	var apFromDay = document.frmKensaku.FromDay.value;
	var apFromDate = new Date(apFromYear,apFromMonth-1,apFromDay);
	var apToYear = document.frmKensaku.ToYear.value;
	var apToMonth = document.frmKensaku.ToMonth.value;
	var apToDay = document.frmKensaku.ToDay.value;
	var apToDate = new Date(apToYear,apToMonth-1,apToDay);
	
	//対象年月日(From,To)妥当チェック
	<% csChkDate "frmKensaku.FromYear", "frmKensaku.FromMonth", "frmKensaku.FromDay" %>
	<% csChkDate "frmKensaku.ToYear", "frmKensaku.ToMonth", "frmKensaku.ToDay" %>
				     
	//対象年月日(From,To)大小比較チェック
	<% csDatecompare "frmKensaku.FromYear", "frmKensaku.FromMonth", "frmKensaku.FromDay", _
					 "frmKensaku.ToYear","frmKensaku.ToMonth","frmKensaku.ToDay" %>

	//対象年月日(From,To)範囲チェック
	apFromDate.setMonth(apFromDate.getMonth()+1);
	apFromDate.setDate(apFromDate.getDate()-1);

	if ((apFromDate<apToDate)==true){alert("設定可能な日付の範囲を超えています。");return false;}
	
	return true;
}

//店舗検索ウィンドウclose
function afjWinClose(){
	if(window.subWin){
		window.subWin.close();
	}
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
Dim	agstrDate					'締対象期間開始日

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
'*  更新履歴　: 2001/10/02 Ver 001 版数を001とする  by にしむら
'************************************************************************
	
	aglngKigyoCd   = Session("wk_ComCD")
	aglngTenpoCd   = Session("wk_BrcCD")
	agstrSessionID = session.SessionID
	
'---ins-sta 2001/11/09 by にしむら
'	'システム日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)
	'検索条件の締め日取得
	if Not (afGetSimebi()) then
		call asErrorHTML
		exit sub
	end if
	'検索条件の日付ﾃﾞｰﾀ取得
'	if (afGetHiduke=false) then
'		call asErrorHTML
'		exit sub
'	end if
'---ins-end 2001/11/09 
	
	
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

	call asJavaCheck
	'HTML作成
	call asMakeHTML
	
End Sub
%>

<%
function afGetHiduke()
'************************************************************************
'*  関数名　　: function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/11/09 Ver 001 版数を001とする  by にしむら
'************************************************************************
	Dim apstrSql				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
    dim i
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)
	
	'決算月・決算日を抽出
	apstrSql = " SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業" & _
			   " WHERE 企業CD=" & aglngKigyoCd

	Select Case cfMkArraySearchData(apstrSql,apintKensu,apstrData,true)
	case SQL_NG
	'ｴﾗｰ
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 3
		exit function
	case SQL_SUCCESS
	end select
		
	'決算日を求める
	agstrKessanD = right("00" & apstrData(1,0),2) '決算日
	agstrKessanM = right("00" & apstrData(0,0),2) '決算月
	agintNendoFlg = apstrData(2,0)	'年度ﾌﾗｸﾞ
	agintGetudoFlg = apstrData(3,0)	'月度ﾌﾗｸﾞ

	'----------S--------------
	'by はやしだ
	
	call csGetGetudo(agstrSysDate,agstrKessanD,agintGetudoFlg,agstrGetudo)	'月度取得

	'----------E--------------

	'月度を検索
	'agstrGetudo=cfChangeNengetudo(agstrSysDate,agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg)

	'年度を検索
	'agstrNendo= left(agstrGetudo,4)
	
	'call csChangeNendo(left(agstrGetudo,4),right("00" & agstrKessanM,2),right("00" & agstrKessanD,2),agintNendoFlg,agintGetudoFlg,agstrDateN_F,agstrDateN_T)
	'call csChangeGetudo(agstrGetudo,right("00" & agstrKessanM,2),right("00" & agstrKessanD,2),agintNendoFlg,agintGetudoFlg,agstrDateG_F,agstrDateG_T)

	afGetHiduke = true

End function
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
'*  更新履歴　: 2001/10/02 Ver 001 版数を001とする  by にしむら
'*  　　　　　: 2004/02/04 Ver 002 人件費の従業員区分選択機能対応    by toho大森
'*  　　　　　: 2010/2/24 Ver 10.2.24 帳票SVR化対応、閉店対応 by 大庭
'************************************************************************
Dim apintYear_First		'年始め
Dim apintYear_Last		'年終わり
Dim aplngIdx			'ループカウンタ
Dim apintYear
Dim apintMonth
Dim apintDay
Dim apstrDate
Dim apstrSQL 
Dim apstrTemp()
Dim apintTemp
Dim apstrTempDay
	
	apstrDate = dateadd("d",-1,dateadd("m",1,agstrDate))
	'---ins-sta 2001/11/09 by にしむら
	'年始め、終わりセット
	apintYear_First = DatePart("yyyy",dateadd("yyyy",-2,agstrDate))
	apintYear_Last = left(agstrDate,4)
	
	'システム年、月セット
	apintYear  = cint(DatePart("yyyy",agstrDate))
	apintMonth = month(agstrDate)
	apintDay = day(agstrDate)
	'---ins-end 2001/11/09 
%>

	<!--HTML本文開始-->
	<body onload="afGetYoubiFrom();afGetYoubiTo()" onunload="afjWinClose();">
	<form action="crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraPreview">

	<!--検索条件ヘッダ-->
	<table align="center" height="100%" width="100%">
	<tr><td>

	<!--検索条件ヘッダ-->
	<table ALIGN="center" WIDTH="480px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor=<% = WORK_TABLE_BORDERCOLOR %> 
		 bordercolordark=<% = WORK_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = WORK_TABLE_BORDERCOLORLIGHT %>>
	<!--年月/店舗名 -->
	<tr>
		<td WIDTH="100px" bgcolor="<% = WORK_TABLE_TITLE %>" nowrap>
			<font color="white">対象期間</font>
		</td>

		<td noWrap HEIGHT="20px" bgcolor="<% = WORK_TABLE_FIELD %>" colspan="2">
			<!--年-->
			<select size="1" name="FromYear" style="HEIGHT: 20px; WIDTH: 55px" onclick="afAlterDate();afGetYoubiFrom();afGetYoubiTo()">
			<%
			for aplngIdx = apintYear_First to  apintYear_Last + 1
				if (aplngIdx = apintYear) then	%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			年
			
			<!--月-->
			<select size="1" name="FromMonth" style="HEIGHT: 20px; WIDTH: 40px" onclick="afAlterDate();afGetYoubiFrom();afGetYoubiTo()">
			<%
			for aplngIdx = 1 to  12
		
				if (aplngIdx = apintMonth) then	%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if
			next 
			%>
			</select>
			月
			<!--日-->
			<select size="1" name="FromDay" style="HEIGHT: 20px; WIDTH: 40px" onclick="afAlterDate();afGetYoubiFrom();afGetYoubiTo()">
			<%
			for aplngIdx = 1 to  31
		
				if (aplngIdx = apintDay) then%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if
			next 
			%>
			</select>
			日<font id="YoubiFrom"></font>
			～</br>
			<!--年-->
			<select size="1" name="ToYear" style="HEIGHT: 20px; WIDTH: 55px" onclick="afGetYoubiTo()">
			<%
			for aplngIdx = apintYear_First to  apintYear_Last + 1
				if (aplngIdx = datepart("yyyy",apstrDate)) then	%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			年
			
			<!--月-->
			<select size="1" name="ToMonth" style="HEIGHT: 20px; WIDTH: 40px" onclick="afGetYoubiTo()">
			<%
			for aplngIdx = 1 to  12
		
				if (aplngIdx = month(apstrDate)) then%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if
			next 
			%>
			</select>
			月
			<!--日-->
			<select size="1" name="ToDay" style="HEIGHT: 20px; WIDTH: 40px" onclick="afGetYoubiTo()">
			<%
			for aplngIdx = 1 to  31
		
				if (aplngIdx = day(apstrDate)) then	%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if
			next 
			%>
			</select>
			日<font id="YoubiTo"></font>
		</td>
	</tr>
	<!--従業員区分(社員/PA) --><% '追加 %>
	<tr>
		<td WIDTH="100px" bgcolor="<% = WORK_TABLE_TITLE %>" nowrap>
			<font color="white">従業員区分</font></td>

		<td noWrap HEIGHT="20px" bgcolor="<% = WORK_TABLE_FIELD %>" colspan="2">
			<input type="radio" name="rdoJyugyoKbn" value="1" onclick="hidJyugyoKbn.value=0;" checked>全て
			<input type="radio" name="rdoJyugyoKbn" value="1" onclick="hidJyugyoKbn.value=1;">社員
			<input type="radio" name="rdoJyugyoKbn" value="1" onclick="hidJyugyoKbn.value=2;">ＰＡ
			<input type="hidden" name="hidJyugyoKbn" value="0"></td>
<%
	'本部
	if (agintTenpoKbn = "1") then
%>
	<!--店舗改頁区分 --><% '追加 %>
	<tr>
		<td WIDTH="100px" bgcolor="<% = WORK_TABLE_TITLE %>" nowrap>
			<font color="white">店舗改頁区分</font></td>

		<td noWrap HEIGHT="20px" bgcolor="<% = WORK_TABLE_FIELD %>" colspan="2">
			<input type="radio" name="rdoBreakKbn" value="1" onclick="hidBreakKbn.value=0;" checked>改頁なし
			<input type="radio" name="rdoBreakKbn" value="1" onclick="hidBreakKbn.value=1;">改頁あり
			<input type="hidden" name="hidBreakKbn" value="0"></td>
	<tr>
		<td WIDTH="100px" bgcolor="<% = WORK_TABLE_TITLE %>" nowrap>
			<font color="white">店舗名</font>
		</td>
		<td nowrap bgcolor="<% = WORK_TABLE_FIELD %>" colspan="1">
			<select name="selTenpo" style="WIDTH:290px" multiple size="3">
				<option selected value="0">選択無し</option>
			<%
				for i=0 to agvalTblCnt-1
			%>
					<!--<option value="<% = right("0000" & agvalTblData(0,i),4)%>"><% = agvalTblData(1,i) %></option>-->
					<option value="<% =agvalTblData(0,i)%>"><% = agvalTblData(1,i) %></option>
			<%
				next
			%>
			</select>
		</td>
		<td WIDTH="80px" bgcolor="<% = WORK_TABLE_FIELD %>" nowrap>
			<input type ="button" value="店舗検索" name="btnTenpoSubWin"
		     onclick="csOpenTenpoSubWinS_multiChk('frmKensaku.selTenpo',<%=aglngKigyoCd%>,'<%=apstrBaseDate%>',null,0,'',undefined,4)">
		</td>		
	</tr>

<%
	end if
%>

	</table>

	</td>
	</tr>

	</table>
		<input type="hidden" name="hidUserId" value="<% = Session("LogonID") %>">
		<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
		<input type="hidden" name="hidTenpoCd" value="<% = aglngTenpoCd %>">
		<input type="hidden" name="hidSessionId" value="<% = agstrSessionID %>">
		<input type="hidden" name="hidTenpoKbn" value="<% = agintTenpoKbn %>">
		<input type="hidden" name="hidMonth" value="<%= left(agstrGetudo,7) %>"> 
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
'*  更新履歴　: 2001/10/02 Ver 001 版数を001とする  by にしむら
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
		call csOutputLogTxt(err.number, "afGetTenpoKbn(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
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
'*  更新履歴　: 2002/09/10 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apstrTemp()
Dim apintTemp
Dim apstrTempDay
Dim apstrMonth

	afGetSimebi = false
	
	agstrSql = "SELECT 締日,月度ﾌﾗｸﾞ FROM M_勤怠基本 WHERE 企業CD = " & aglngKigyoCd
	select case cfMkArraySearchData(agstrSql,apintTemp,apstrTemp,true)
	case SQL_NG
	'エラー
		agintError = 99
		call csOutputLogTxt(err.number, "afGetSimebi(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 2
		exit function
	end select
	
	'call csGetGetudo(agstrSysDate,apstrTemp(0,0),apstrTemp(1,0),agstrMonth)	'月度取得


	if cint(apstrTemp(0,0)) >= cint(day(now)) then
		'month - 1 & 締め日 + 1
		if apstrTemp(0,0) <> "99" then
			agstrDate = format(dateadd("d",1,dateadd("m",-1,cstr(left(agstrSysDate,8)) & cstr(right("00" & apstrTemp(0,0),2)))),"yyyy/mm/dd")
		else
			agstrDate = format(left(agstrSysDate,8) & "01","yyyy/mm/dd")
		end if
	else
		'month & 締め日 + 1
		agstrDate = format(dateadd("d",1,left(agstrSysDate,8) & right("00" & apstrTemp(0,0),2)),"yyyy/mm/dd")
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
'*  更新履歴　: 2001/10/02 Ver 001 版数を001とする  by にしむら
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

sub asJavaCheck
'************************************************************************
'*  関数名　　: sub asJavaCheck() 
'*  版数　　　: 001
'*  機能概要　: Java制御
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/09/09 Ver 001 版数を001とする  by 宮城
'************************************************************************
%>
<script language="javascript">
<!--
//曜日名表示
function afGetYoubiFrom()
{
	<% csGetDayname "document.frmKensaku.FromYear", _
					"document.frmKensaku.FromMonth", _
					"document.frmKensaku.FromDay","YoubiFrom" %>
	return true;
}
function afGetYoubiTo()
{
	<% csGetDayname "document.frmKensaku.ToYear", _
					"document.frmKensaku.ToMonth", _
					"document.frmKensaku.ToDay","YoubiTo" %>
	return true;
}

function afAlterDate()
{	
	//From日付の変更にともないTo日付を算出
	var apYear = document.frmKensaku.FromYear.value;
	var apMonth = document.frmKensaku.FromMonth.value;
	var apDay = document.frmKensaku.FromDay.value;
	var apDate = new Date(apYear,apMonth,apDay);
	
	//From年月日に１月プラス  getMonth():(1～12) setMonth():(0～11) 
	//９月の設定なら、９月を取得するとgetMonth()=9、９月に設定する場合はsetMonth()=8
	apDate.setMonth(eval(apDate.getMonth()),apDate.getDate());
	//From年月日に１日プラス 上記と同じ考え
	apDate.setDate(apDate.getDate());
	
	document.frmKensaku.ToYear.value = apDate.getUTCFullYear();
	document.frmKensaku.ToMonth.value  = apDate.getUTCMonth() + 1;
	document.frmKensaku.ToDay.value = apDate.getUTCDate();
	
	return true;
}
-->
</script>
<%
end sub

Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/02 Ver 001 版数を001とする  by にしむら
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