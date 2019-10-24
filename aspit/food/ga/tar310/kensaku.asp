<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->

<%
'************************************************************************
'*  ﾌｧｲﾙ名		: kesaku.asp
'*  版数			: 001
'*  機能概要		: 検索画面を表示
'*  備考			:
'*  更新履歴　　	: 2002/08/08 Ver 001 版数を001とする  by 中本
'*  更新履歴　　	: 2004/10/29 Ver 002 ソースを見やすく全面修正  by 山村
'*  更新履歴		: 2010/03/10 Rev 10.3.10 企業・店舗取得共通化(閉店店舗含む)・SVF対応・SVR対応 by tamura
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">
<script Language="JavaScript">
<!--
	//ﾌﾞﾗｳｻﾞの戻るﾎﾞﾀﾝを無効化
	history.forward();
	
	//店舗検索ボタン押下時処理
	function asOnClickSearchTenpo(vSvrKigyoCd, vKitenbi)
	{
		csOpenTenpoSubWinS_multiChk('frmKensaku.selTenpo', vSvrKigyoCd, vKitenbi, 0, 3, '', undefined, 12)
	}
	
//-->
</script>
</head>

<%
Dim aglngKigyoCd			'企業CD(ﾛｸﾞｲﾝ)
Dim aglngTenpoCd			'店舗CD(ﾛｸﾞｲﾝ)
Dim agstrSvrUserId			'SVRﾕｰｻﾞID(ﾛｸﾞｵﾝﾕｰｻﾞID)
Dim agintKbn				'店舗区分
Dim agstrTenpoDataTbl()		'店舗データ
Dim agstrTenpoDataCnt		'店舗データ件数
Dim agstrTenpoResult		'検索結果フラグ
Dim apstrDefDay				'初期表示日付
Dim agstrKitenbi
Dim agstrSysDate			'ｼｽﾃﾑ日付
Dim agintGetudoFlg
Dim agstrGetudo


	'店舗選択ウィンドウ
	Call csOpenTenpoSubWinS_multiChk()

	call asMain()

%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/10/25 Ver 001 版数を001とする  by 山村
'************************************************************************
	
	aglngKigyoCd = Session("wk_ComCD")
	aglngTenpoCd = Session("wk_BrcCD")	
	agstrSvrUserId = Session("LogonId")

	'DB接続
	if Not(cfConnectDatabase) then
		call asErrorHTML(99)
		exit sub
	end if
	
	if Session("PROCID") <> "TAR313" then
		'店舗区分を取得
		If (afGetTenpoKbn = False) Then
			call cfCloseDatabase
			Exit Sub
		End If
	else
		agintKbn =1
	end if
	
	'検索条件の日付ﾃﾞｰﾀ取得
	if (afGetHiduke=false) then
		call cfCloseDatabase
		exit sub
	end if
	
	'検索条件の店舗ﾃﾞｰﾀ取得
	if Not(afGetTenpo) then 
		call cfCloseDatabase
		exit sub
	end if
	
	call asMakeMonth

	'HTML作成
	call asMakeHTML
	
End Sub
%>

<%
Function afGetTenpoKbn()
'************************************************************************
'*  関数名　　: Function afGetTenpoKbn() 
'*  版数　　　: 001
'*  機能概要　: 店舗区分を取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/03/10 Ver 001 新規作成 by tamura
'************************************************************************
	Dim xSql		'SQL文

	afGetTenpoKbn = False

	'店舗ｺｰﾄﾞが本部か店舗か判断	
	xSql = "SELECT 店舗区分 FROM M_店舗" & _
			   " WHERE 店舗CD=" & aglngTenpoCd & " and 企業CD = " & aglngKigyoCd 
 
	Select Case cfGetSearchData(xSql,agintKBN,false)
		Case SQL_NG
			'ｴﾗｰ
			Call csOutputLogTxt(err.number,"afGetTenpoKbn(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
			call asErrorHTML(SQL_NG)
			exit function
		Case SQL_DATA_NONE
			'検索ﾃﾞｰﾀ無し
			call asErrorHTML(2)
			exit function
		Case SQL_SUCCESS
	End Select

	afGetTenpoKbn = True

End Function
%>

<%
function afGetHiduke()
'************************************************************************
'*  関数名　　: function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 初期日付取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/03/10 Ver 001 新規作成 by tamura
'************************************************************************
	Dim apstrSql				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
    Dim xTemp
	Dim xCol
	Dim xTo
	Dim xStrKessanD			'決算日
	Dim xStrKessanM			'決算月
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)
	
	'決算月・決算日を抽出
	apstrSql = "Select 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,売上初期日付,店舗売上初期日付" & _
			   " From M_企業 LEFT JOIN M_企業修正 " & _
	           " ON M_企業.企業CD=M_企業修正.企業CD " & _
	           " Where M_企業.企業CD=" & aglngKigyoCd & "" 

	Select Case cfMkArraySearchData(apstrSql,apintKensu,apstrData,false)
	case SQL_NG
	'ｴﾗｰ
		Call csOutputLogTxt(err.number,"afGetHiduke(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
		call asErrorHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		call asErrorHTML(1)
		exit function
	case SQL_SUCCESS
	end select		
	
	'決算日を求める
	xStrKessanD = right("00" & apstrData(1,0),2) '決算日
	xStrKessanM = right("00" & apstrData(0,0),2) '決算月
	agintGetudoFlg = apstrData(3,0)	'月度ﾌﾗｸﾞ
	
	call csGetGetudo(agstrSysDate,xStrKessanD,agintGetudoFlg,agstrGetudo)
	
	'年度を検索
	Call csGetGetudoDate(agstrGetudo,xStrKessanD,agintGetudoFlg,agstrKitenbi,xTo)
	
	'初期表示日付を算出
	if Session("PROCID") <> "tar313" then
		if agintKbn = "1" then
			xCol = 4
		else
			xCol = 5
		end if
	else
		xCol = 4
	end if
	
	if apstrData(xCol,0)="" or isNull(apstrData(xCol,0)) then
		xTemp = 0
	else
		xTemp = apstrData(xCol,0)
	end if
	apstrDefDay = Format(DateAdd("d",-1*cint(xTemp),agstrSysDate),"yyyy/mm/dd")

	afGetHiduke = true

End function
%>
<%
function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/10/25 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql		'SQL文
Dim aplngIndex		'ﾙｰﾌﾟｶｳﾝﾀ
Dim xKigyoCd

	afGetTenpo = false
	
	if Session("PROCID") <> "TAR313" then
		agstrTenpoResult = cfGetTenpo(aglngKigyoCd, agstrKitenbi, 0, agstrTenpoDataCnt, agstrTenpoDataTbl, false)
	else
		agstrTenpoResult = cfGetTenpoSVR(aglngKigyoCd, agstrSvrUserId, agstrKitenbi, 0, agstrTenpoDataCnt, agstrTenpoDataTbl, True)
	end if
	
	select case agstrTenpoResult
	case SQL_NG
		Call csOutputLogTxt(err.number,"afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
		call asErrorHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		call asErrorHTML(2)
		exit function
	case SQL_SUCCESS
	end select

	afGetTenpo = true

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
'*  更新履歴　: 2004/10/25 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xIdx
Dim xDefYear
Dim xDefMonth
Dim xDefDay

	xDefYear=DatePart("yyyy",apstrDefDay)
	xDefMonth=DatePart("m",apstrDefDay)
	xDefDay=DatePart("d",apstrDefDay)
	
%>
<!--HTML本文開始-->
<body onload="afGetYoubiFrom();afGetYoubiTo();">

	
	<!--検索条件ヘッダ-->
	<table ALIGN="center" height="100%">
	<tr><td>
	<form action="crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraMeisai">

		<table ALIGN="center" WIDTH="380px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
		<tr height="45px">
			<td WIDTH="60px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">対象期間</font></td>
			<td WIDTH="240px" noWrap bgcolor="<% = SELL_TABLE_FIELD %>">
			<!--年セット-->
			<select size="1" name="TaisyoFrom_Year" style="HEIGHT: 22px; WIDTH: 55px" onchange="afGetYoubiFrom();">
<%			
			for xIdx = xDefYear-URIAGE_YEARRANGE to xDefYear
			'for xIdx = xDefYear-5 to xDefYear	'デバッグ用(データが2007年3月なので)
				if cint(xIdx) = cint(xDefYear) then %>
				    <option selected value=<%=xIdx%>><%=xIdx%></option>
<%				else %>        
			        <option value=<%=xIdx%>><%=xIdx%></option>
<%				end if
			next 
%>
			</select>年
		<!--月セット-->
			<select size="1" name="TaisyoFrom_Month" style="HEIGHT: 22px; WIDTH: 40px" onchange="afGetYoubiFrom();">>
<%
			for xIdx = 1 to  12
				if cint(xIdx) = cint(xDefMonth) then %>
				    <option selected value=<%=cfZeroFmt(xIdx,2)%>><%=xIdx%></option>
<%				else %>        
			        <option value=<%=cfZeroFmt(xIdx,2)%>><%=xIdx%></option>
<%				end if
			next 
%>
			</select>月			
		<!--日セット-->
			<select size="1" name="TaisyoFrom_Day" style="HEIGHT: 22px; WIDTH: 40px" onchange="afGetYoubiFrom();">>
<%
			for xIdx = 1 to  31
				if cint(xIdx) = cint(xDefDay) then  %>
				    <option selected value=<%=cfZeroFmt(xIdx,2)%>><%=xIdx%></option>
<%				else  %>        
			        <option value=<%=cfZeroFmt(xIdx,2)%>><%=xIdx%></option>
<%				end if
			next 
%>
			</select>日&nbsp;<font id="idYoubiF"></font>&nbsp;～<br>
			<!--年セット-->
			<select size="1" name="TaisyoTo_Year" style="HEIGHT: 22px; WIDTH: 55px" onchange="afGetYoubiTo();">
<%			
			for xIdx = xDefYear-URIAGE_YEARRANGE to xDefYear
			'for xIdx = xDefYear-5 to xDefYear	'デバッグ用(データが2007年3月なので)
				if cint(xIdx) = cint(xDefYear) then %>
				    <option selected value=<%=xIdx%>><%=xIdx%></option>
<%				else %>        
			        <option value=<%=xIdx%>><%=xIdx%></option>
<%				end if
			next 
%>
			</select>年
		<!--月セット-->
			<select size="1" name="TaisyoTo_Month" style="HEIGHT: 22px; WIDTH: 40px" onchange="afGetYoubiTo();">>
<%
			for xIdx = 1 to  12
				if cint(xIdx) = cint(xDefMonth) then %>
				    <option selected value=<%=cfZeroFmt(xIdx,2)%>><%=xIdx%></option>
<%				else %>        
			        <option value=<%=cfZeroFmt(xIdx,2)%>><%=xIdx%></option>
<%				end if
			next 
%>
			</select>月			
		<!--日セット-->
			<select size="1" name="TaisyoTo_Day" style="HEIGHT: 22px; WIDTH: 40px" onchange="afGetYoubiTo();">>
<%
			for xIdx = 1 to  31
				if cint(xIdx) = cint(xDefDay) then  %>
				    <option selected value=<%=cfZeroFmt(xIdx,2)%>><%=xIdx%></option>
<%				else  %>        
			        <option value=<%=cfZeroFmt(xIdx,2)%>><%=xIdx%></option>
<%				end if
			next 
%>
			</select>日&nbsp;<font id="idYoubiT"></font><br></td>
			<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>">
				<input type="button" value="入力リセット" style="WIDTH:100%" name="btnReset" onclick="reset();afGetYoubiFrom();afGetYoubiTo();"></td></tr>
<%
		if cint(agintKbn) = 1 then
%>
			<tr height="24px">
				<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
					<font color="white">店舗名</font></td>
				<td bgcolor="<% = SELL_TABLE_FIELD %>" >
					<select name="selTenpo" style="WIDTH: 100%" multiple size="3">
<%
			call csMakeList(agstrTenpoDataTbl,0,1,"NOSELECT",true,agstrTenpoDataCnt)
%>	
					</select></td>

				<td width="100px" bgcolor="<% = SELL_TABLE_FIELD %>">
<%					if Session("PROCID") <> "TAR313" then	%>
					<input type="button" value="店舗検索" style="width:100%" name="btnSearchTenpo" 
						   onclick="csOpenTenpoSubWinS_multiChk('frmKensaku.selTenpo',<%=aglngKigyoCd%>,'<%=agstrKitenbi%>',0,0)">
<%					else	%>
					<input type="button" value="店舗検索" style="width:100%" name="btnSearchTenpo" 
							onclick="asOnClickSearchTenpo(<%=aglngKigyoCd%>,'<%=agstrKitenbi%>')">
<%					end if	%>
				</td>
					</tr>
<%
		else
%>			<input type="hidden" name="selTenpo" value="<%=aglngTenpoCd%>">		<%		
		end if
%>
		</table>
	</form></td></tr>
	</table>

</body>
</html>
<%
End Sub
%>

<%
Sub asMakeMonth()
'************************************************************************
'*  関数名　　: Sub asMakeMonth() 
'*  版数　　　: 001
'*  機能概要　: 日付HTML作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/10/25 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
<script Language="JavaScript">
<!--

//曜日名表示
function afGetYoubiFrom()
{
	<% csGetDayname "document.frmKensaku.TaisyoFrom_Year", _
					"document.frmKensaku.TaisyoFrom_Month", _
					"document.frmKensaku.TaisyoFrom_Day","idYoubiF" %>
	return true;
}

function afGetYoubiTo()
{
	<% csGetDayname "document.frmKensaku.TaisyoTo_Year", _
					"document.frmKensaku.TaisyoTo_Month", _
					"document.frmKensaku.TaisyoTo_Day","idYoubiT" %>
	return true;
}

//対象期間チェック
function afTaisyobiChk()
{
	var apstrChkDate;
	var apstrYF;
	var apstrYT;
	var apstrDay;
	
	//対象年月日(From,To)妥当チェック
	<% csChkDate "frmKensaku.TaisyoFrom_Year", "frmKensaku.TaisyoFrom_Month", "frmKensaku.TaisyoFrom_Day" %>
	<% csChkDate "frmKensaku.TaisyoTo_Year", "frmKensaku.TaisyoTo_Month", "frmKensaku.TaisyoTo_Day" %>
				     
	//対象年月日(From,To)大小比較チェック
	<% csDatecompare "frmKensaku.TaisyoFrom_Year", "frmKensaku.TaisyoFrom_Month", "frmKensaku.TaisyoFrom_Day", _
					 "frmKensaku.TaisyoTo_Year","frmKensaku.TaisyoTo_Month","frmKensaku.TaisyoTo_Day" %>
		
	return true;

}


//-->
</script>
<%
end sub
%>

<%
Sub asErrorHTML(pErr)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/10/25 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		//top.location.href = "error.asp?errorCd=<% = pErr %>";
		parent.location.href = "error.asp?errorCd=<% = pErr %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>
