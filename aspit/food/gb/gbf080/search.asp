<%@ Language=VBScript %>
<% Option Explicit 
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  機能概要　　　: 検索条件を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/10/04 Ver 001 版数を001とする  by 山村
'*  　　　　　　　: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = WORK_STYLESHEET %>">
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();

function asSetDate()
{
	frmSearch.hidShimeM.value=frmSearch.selYear.value + "/" + frmSearch.selMonth.value
}
//-->
</script>
</head>

<%

	Dim aglngKigyoCd		'企業CD
	Dim agstrToday			'本日度
	Dim	agstrMonth			'今月度
	Dim agstrShimeM			'締年月度
	Dim agstrShimeMPA		'締年月度PA
	
	call Main()
	
sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub

	aglngKigyoCd = Session("wk_ComCD")		'企業CD
	
	if not(asGetData()) then exit sub

%>	
<script language="javascript">
<!--
    parent.fraCommand.imgSearchimg.removeAttribute("disabled");
    parent.fraCommand.imgSearchimg.src="../images/kensakukaishi.gif";
//-->
</script>
<%

	call asEdithtml()
	
end sub
%>

<%
Sub asEdithtml()
'************************************************************************
'*  関数名　　: Sub asEdithtml() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/05 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apintIdx
%>
<body onload="asSetDate();">
	<table width="100%" height="100%">
	<tr>
		<td valign="middle">
		<form name="frmSearch" method="post" action="list.asp" target="fraList">
		<center>
		<table width="250px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor=<% = WORK_TABLE_BORDERCOLOR %> 
			 bordercolordark=<% = WORK_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = WORK_TABLE_BORDERCOLORLIGHT %>>
		<tr height="24">
			<td nowrap bgcolor=<% = WORK_TABLE_TITLE %> width="40%"><font color=white>締年月</font></td> 
			<td nowrap bgcolor=<% = WORK_TABLE_FIELD %> id="idDate">
				<input type="hidden" name="hidShimeM" value="<%=agstrMonth%>">
		<%'年セット%>
				<select size="1" name="selYear" style="HEIGHT: 20px; WIDTH: 55px" onchange="asSetDate();">
				<%
				for apintIdx = cint(left(agstrMonth,4)-1) to  cint(left(agstrMonth,4))
					if apintIdx = DatePart("yyyy",dateadd("m",-1,agstrToday)) then		'最終締年月%>
						<option value="<% = apintIdx %>" selected><% = apintIdx %></option><%
					else
				%>		<option value="<% = apintIdx %>"><% = apintIdx %></option><%
					end if			
				next 
				%>
				</select>年
		<%'月セット%>
				<select size="1" name="selMonth" style="HEIGHT: 20px; WIDTH: 40px" onchange="asSetDate();">
				<%
				for apintIdx = 1 to 12
					if apintIdx = DatePart("m",dateadd("m",-1,agstrToday)) then	'システム月%>
						<option value="<% = cfZeroFmt(apintIdx,2) %>" selected><% = apintIdx %></option><%
					else
						%><option value="<% = cfZeroFmt(apintIdx,2) %>"><% = apintIdx %></option><%
					end if			
				next 
				%>
				</select>月度</td></tr>
		</table></center></form></td></tr>
	</table>

</body>
<%
end sub
%>

<%
function asGetData() 
'************************************************************************
'*  関数名　　: Sub asGetData() as Boolean
'*  版数　　　: 001
'*  機能概要　: マスタデータ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2001/10/04 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrSQL 
Dim apstrTemp()
Dim apintTemp
Dim apstrTempDay
Dim apstrShime
Dim apstrGetudoFlg
	
	asGetData = false	'初期化

	apstrSQL = "SELECT 締日,日付切替時刻,月度ﾌﾗｸﾞ FROM M_勤怠基本 WHERE 企業CD = " & aglngKigyoCd
	select case cfMkArraySearchData(apstrSQL,apintTemp,apstrTemp,true)
	case SQL_NG
	'エラー
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asDisplayMsg(1)
		exit function
	end select
	apstrGetudoFlg=apstrTemp(2,0)
	apstrShime=apstrTemp(0,0)
	apstrTempDay=cfSetDatetime
	
	call csGetTodayDate(apstrTempDay,apstrTemp(1,0),agstrToday)			'当日度取得
	call csGetGetudo(agstrToday,apstrShime,apstrGetudoFlg,agstrMonth)	'月度取得

	agstrMonth=dateadd("m",-1,agstrMonth)

	asGetData = true	'戻値ｾｯﾄ
			
end function
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/04 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "勤怠基本マスタが登録されていません"
	case 99
		apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
	
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorMsg=<% = apstrMsg %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
	
end sub
%>

