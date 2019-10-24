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
'*  更新履歴　　	: 2008/05/08 Ver 001 版数を001とする  by 山内
'*  更新履歴		: 2010/03/12 Rev 10.3.12 企業・店舗取得共通化(閉店店舗含む)・SVF対応 by tamura
'*  更新履歴		: 2011/08/24 Rev 11.8.24 新売上管理対応  by 橋本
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
//-->
</script>
</head>

<%
Dim aplngKigyoCd			'企業CD(ﾛｸﾞｲﾝ)
Dim aplngTenpoCd			'店舗CD(ﾛｸﾞｲﾝ)
Dim apintKbn				'店舗区分
Dim apstrTenpoTbl()			'店舗データ
Dim apintTenpoCnt			'店舗データ件数
Dim apstrDefDay				'初期表示日付
Dim agstrSysDate			'ｼｽﾃﾑ日付

Dim agstrTenpoData()		'店舗検索結果データ
Dim aglngTenpoTotalData		'店舗検索データ総数
Dim agstrResultFlg			'検索結果フラグ

Dim agstrKessanD			'決算日
Dim agstrKessanM			'決算月
Dim apintNendoFlg			'年度ﾌﾗｸﾞ
Dim agstrNendo
Dim apintGetudoFlg			'月度ﾌﾗｸﾞ
Dim agstrGetudo
Dim agstrKitenbi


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
	
	aplngKigyoCd = Session("wk_ComCD")
	aplngTenpoCd = Session("wk_BrcCD")
	apintKbn = Session("wk_ComType")

	'DB接続
	if Not(cfConnectDatabase) then
		Call csOutputLogTxt(Err.Number, "asMain: " & Err.Description, "Error", "tar700")
		call asErrorHTML(99)
		exit sub
	end if
	
	'店舗区分を取得
	If (afGetTenpoKbn = False) Then
		Exit Sub
	End If
	
	'検索条件の日付ﾃﾞｰﾀ取得
	if (afGetHiduke=false) then
		exit sub
	end if
	
	'M_店舗を検索し、データを配列に格納
	if Not(afGet_TenpoM) then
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
'*  更新履歴　: 2010/03/17 Ver 001 新規作成  by tamura
'************************************************************************
	Dim xSql		'SQL文

	afGetTenpoKbn = False

	'店舗ｺｰﾄﾞが本部か店舗か判断
	xSql = ""
	xSql = xSql & "SELECT 店舗区分"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
	xSql = xSql & "   AND 店舗CD = " & aplngTenpoCd
	Select Case cfGetSearchData(xSql,apintKbn,false)
		Case SQL_NG
			'ｴﾗｰ
			Call csOutputLogTxt(err.number,"afGetTenpoKbn(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
			asErrorHTML(SQL_NG)
			Exit Function
		Case SQL_DATA_NONE
			'検索ﾃﾞｰﾀ無し
			asErrorHTML(2)
			Exit Function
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
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/03/17 Ver 001 新規作成  by tamura
'************************************************************************
	Dim apstrSql				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
    Dim xTemp
	Dim xCol
	Dim xTo
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)
	
	'決算月・決算日を抽出
	apstrSql = "Select 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,売上初期日付,店舗売上初期日付" & _
			   " From M_企業 LEFT JOIN M_企業修正 " & _
	           " ON M_企業.企業CD=M_企業修正.企業CD " & _
	           " Where M_企業.企業CD=" & aplngKigyoCd & "" 

	Select Case cfMkArraySearchData(apstrSql,apintKensu,apstrData,false)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetHiduke(kensaku.asp):" & err.Description & "【SQL】" & apstrSql, "Error",Session("PROCID"))
		asErrorHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		asErrorHTML(1)
		exit function
	case SQL_SUCCESS
	end select
		
	'決算日を求める
	agstrKessanD = right("00" & apstrData(1,0),2)	'決算日
	agstrKessanM = right("00" & apstrData(0,0),2)	'決算月
	apintNendoFlg = apstrData(2,0)					'年度ﾌﾗｸﾞ
	apintGetudoFlg = apstrData(3,0)					'月度ﾌﾗｸﾞ
	
	'月度を検索
	call csGetGetudo(agstrSysDate,agstrKessanD,apintGetudoFlg,agstrGetudo)
	'年度を検索
	Call csGetGetudoDate(agstrGetudo,agstrKessanD,apintGetudoFlg,agstrKitenbi,xTo)

	'初期表示日付を算出
	if apintKbn = "1" then
		xCol = 4
	else
		xCol = 5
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
function afGet_TenpoM()
'************************************************************************
'*  関数名　　    : Sub asGet_TenpoM() 
'*  版数　　　    : 001
'*  機能概要　    : 検索条件の店舗データ取得
'*  引数　　　    : 無し
'*  戻り値　　    : True : 成功  False : 失敗
'*  備考　　　    : 
'*  更新履歴　    : 2001/08/02 Ver 001 版数を001とする  by 田中
'*  更新履歴　    : 2005/02/23 Ver 002 FC対応版統合  by toho大森
'************************************************************************
	
	Dim aplngIndex				'ループカウンタ
	
	
	'◆ 戻り値セット ◆
	afGet_TenpoM = false
	
	
	'◆ M_店舗検索 ◆
	agstrResultFlg = cfGetTenpo(aplngKigyoCd, agstrKitenbi, 0, aglngTenpoTotalData, agstrTenpoData, true)

	select case agstrResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(2)
		exit function
	case SQL_NG
	'Dbエラー時処理
		Call csOutputLogTxt(Err.Number, "afGet_TenpoM(kensaku.asp): " & Err.Description & ": " & xStr, "Error", Session("PROCID"))
		call asErrorHTML(SQL_NG)
		exit function
	end select

	'◆ 戻り値セット ◆
	afGet_TenpoM = true
	
end function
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
<body onload="afGetYoubiFrom();">

	
	<!--検索条件ヘッダ-->
	<table ALIGN="center" height="100%">
	<tr><td>
	<form action="crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraMeisai">

		<table ALIGN="center" WIDTH="380px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
		<tr height="30px">
			<td WIDTH="60px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">売上日</font></td>
			<td WIDTH="240px" noWrap bgcolor="<% = SELL_TABLE_FIELD %>">
			<!--年セット-->
			<select size="1" name="TaisyoFrom_Year" style="HEIGHT: 22px; WIDTH: 55px" onchange="afGetYoubiFrom();">
<%			
			for xIdx = xDefYear-URIAGE_YEARRANGE to xDefYear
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
			</select>日&nbsp;<font id="idYoubiF"></font>&nbsp;		

			</td>
			<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>">
				<input type="button" value="入力リセット" style="WIDTH:100%" name="btnReset" onclick="reset();afGetYoubiFrom();"></td></tr>
<%
		if cint(apintKbn)=1 then
%>
			<tr height="24px">
				<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
					<font color="white">店舗名</font></td>
				<td bgcolor="<% = SELL_TABLE_FIELD %>">
					<select name="selTenpo" style="WIDTH: 100%" multiple size="4">
<%
			call csMakeList(agstrTenpoData,0,1,"NOSELECT",true,aglngTenpoTotalData)
%>	
					</select></td>
					<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>">
						<input type="button" value="店舗検索" style="width:100%" name="btnSearchTenpo" 
							   onclick="csOpenTenpoSubWinS_multiChk('frmKensaku.selTenpo',<%=aplngKigyoCd%>,'<%=agstrKitenbi%>',0,0)">
					</td>
					</tr>
<%
		else
%>			<input type="hidden" name="selTenpo" value="<%=aplngTenpoCd%>">		<%		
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



//対象期間チェック
function afTaisyobiChk()
{
	var apstrChkDate;
	var apstrYF;
	var apstrYT;
	var apstrDay;
	
	//対象年月日(From,To)妥当チェック
	<% csChkDate "frmKensaku.TaisyoFrom_Year", "frmKensaku.TaisyoFrom_Month", "frmKensaku.TaisyoFrom_Day" %>

		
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
