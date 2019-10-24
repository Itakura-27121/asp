<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/02/25 Ver 001 版数を001とする  by 宮城
'*  　　　　　　　: Rev 17.6.20   No.17_033  在庫履歴ファイルのデータ削除対応 検索条件部対象月範囲変更  by tamura
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GF_STYLESHEET %>">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();

//年月チェック(プレビューボタン押下時)
function afNengetuChk()
{
	var xDate;
	//システム月以後はエラー
	xDate = document.frmKensaku.Taisho_Year.value + '/' + document.frmKensaku.Taisho_Month.value;
	if (frmKensaku.hidMonth.value<xDate){
		alert("未来日付は指定できません");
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
Dim	agstrMonth					'今月度
Dim agstrTenpoData              '店舗データ
Dim apBaseDate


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

	'基点日取得
	if (afGetHiduke=false) then
		call asErrorHTML
		exit sub
	end if

	'検索条件の店舗データ取得
	If Right(Trim(SESSION("ProcId")),1) = "0" Then
	'本部・店舗ﾛｸﾞｵﾝ時
		If Not (afGetTenpoKbn()) Then
			Call asErrorHTML
			Exit Sub
		End If
	Else
	'SVRﾛｸﾞｵﾝ時
		agintTenpoKbn = "1"
		'関連付けている企業があるかﾁｪｯｸ
		If Not afChkSvrKigyou() Then
			Call asErrorHTML
			Exit Sub
		End If
	End If

	'HTML作成
	Call asMakeHTML
	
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
'*  　　　　　: Rev 17.6.20   No.17_033  在庫履歴ファイルのデータ削除対応 検索条件部対象月範囲変更  by tamura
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
	apintYear_Last = left(agstrSysDate,4)
	
	apstrSQL = "SELECT 決算日,月度ﾌﾗｸﾞ,決算月,年度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD = " & aglngKigyoCd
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
	
	call csGetGetudo(apstrTempDay,apstrTemp(0,0),apstrTemp(1,0),agstrMonth)	'月度取得
	
	apintYear = year(agstrmonth)
	apintMonth = month(agstrmonth)


%>

	<!--HTML本文開始-->
	<body onload="frmKensaku.Taisho_Year.focus();">
	<form action="crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraMeisai">

	<!--検索条件ヘッダ-->
	<table align="center" height="100%" width="100%">
	<tr><td>

	<!--検索条件-->
	<table ALIGN="center" WIDTH="320px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = GF_TABLE_BORDERCOLOR %>" bordercolordark="<% = GF_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GF_TABLE_BORDERCOLORLIGHT %>">

	<tr>
		<td WIDTH="60px" bgcolor="<% = GF_TABLE_TITLE %>" nowrap>
			<font color="white">対象月</font>
		</td>

		<td noWrap HEIGHT="20px" bgcolor="<% = GF_TABLE_FIELD %>" colspan="2">
			<!--年-->
			<select size="1" name="Taisho_Year" style="HEIGHT: 20px; WIDTH: 55px">
			<%
			for aplngIdx = apintYear_First to  apintYear_Last
				if (aplngIdx = apintYear) then	'システム年か？%>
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
		
				if (aplngIdx = apintMonth) then	'システム月度か？%>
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
	<tr>
		<td WIDTH="60px" bgcolor="<% = GF_TABLE_TITLE %>" nowrap>
			<font color="white">検索条件</font>
		</td>
		<td nowrap bgcolor="<% = GF_TABLE_FIELD %>">
			<input type="radio" value="0" name="rdoBetu" checked>業態別
			<input type="radio" value="1" name="rdoBetu">地区別			
		</td>
	</tr>

	</table>

	</td>
	</tr>
	
	</table>
	
		<input type="hidden" name="hidUserId"		value="<% = Session("LogonID") %>">
		<input type="hidden" name="hidKigyoCd"		value="<% = aglngKigyoCd %>">
		<input type="hidden" name="hidTenpoCd"		value="<% = aglngTenpoCd %>">
		<input type="hidden" name="hidSessionId"	value="<% = agstrSessionID %>">
		<input type="hidden" name="hidTenpoKbn"		value="<% = agintTenpoKbn %>">
		<input type="hidden" name="hidMonth"		value="<% = agstrMonth%>"> 
		<input type="hidden" name="hidTenpoDate"	value="<% = agstrTenpoData%>">
		<input type="hidden" name="hidKessanM"      value="<% = apstrTemp(2,0)%>">
		<input type="hidden" name="hidKessanD"      value="<% = apstrTemp(0,0)%>">
		<input type="hidden" name="hidNendoFlg"     value="<% = apstrTemp(3,0)%>">
		<input type="hidden" name="hidGetudoFlg"     value="<% = apstrTemp(1,0)%>">
		<input type="hidden" name="hidBaseDate"		value="<% =apBaseDate%>"> 
	</form>
	</body>

	</html>
<%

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
Function afChkSvrKigyou()
'************************************************************************
'*  関数名　　: Function afChkSvrKigyou() 
'*  版数　　　: 001
'*  機能概要　: SVRﾛｸﾞｵﾝ時、関連付け企業があるかﾁｪｯｸ処理
'*  引数　　　: 無し
'*  戻り値　　: True:関連有り / False:関連無し(ｴﾗｰ)
'*  備考　　　:
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'************************************************************************
Dim xBaseDate
Dim xCnt
Dim xData()
Dim xResult

	afChkSvrKigyou = False

	'基点日取得
	Select Case cfGetKijunbi(aglngKigyoCd,xBaseDate,True)
		Case SQL_NG
		'ｴﾗｰ
			agintError = 99
			Call csOutputLogTxt(err.number, "afChkSvrKigyou(kensaku.asp):" & err.Description, "Error", SESSION("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
			agintError = 1
			Exit Function
		Case SQL_SUCCESS
	End Select

	'店舗ﾃﾞｰﾀ取得(店舗ﾃﾞｰﾀが存在するかﾁｪｯｸ)
	xResult = cfGetTenpoSVR(aglngKigyoCd, SESSION("LogonID"), xBaseDate, 0, xCnt, xData, True)
	Select Case xResult
		Case SQL_NG
		'ｴﾗｰ
			agintError = 99
			Exit Function
		Case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
			agintError = 1
			Exit Function
		Case SQL_SUCCESS
	End Select
	
	afChkSvrKigyou = True
	
End Function
%>

<%
function afGetHiduke()
'************************************************************************
'*  関数名　　: function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 基点日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/04/22 Ver 001 版数を001とする  by 田中
'************************************************************************
	
	Select Case cfGetKijunbi(aglngKigyoCd,apBaseDate,true)
	case SQL_NG
	'ｴﾗｰ
		agintError = 99
		call csOutputLogTxt(err.number, "afGetHiduke(kensaku.asp):" & err.Description, "Error", SESSION("PROCID"))
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 1
		exit function
	case SQL_SUCCESS
	end select

	afGetHiduke = true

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