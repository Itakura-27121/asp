<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : meisai_top.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/10/04 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>

<%
Dim agintError				'エラーCD
Dim agstrGyosyaCd			'業者CD
Dim agstrKigyoCd			'企業CD
Dim agstrKigyoNm			'企業名称
Dim agstrHyojiTbl()			'表示用配列
Dim agstrHacchujimeTbl()	'発注締時間配列
Dim agstrKiteiHacchujime	'既定発注締時間
Dim agstrDefYoubiTbl(6)		'曜日別初期選択発注締時間配列
Dim xTemp					'Temp変数
Dim i						'カウンタ
Dim j						'カウンタ
Dim k						'カウンタ

'メイン
call asMain
%>

<%	
Sub asMain()

	'null.aspを同時呼出するとエラーが起こる場合があるのでnull.aspを使用しない
	if Request("firstflg") = "1" then%>
		<HTML><HEAD>
		<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
		<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
		<LINK rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
		<SCRIPT Language="JavaScript">
		<!--
		history.forward();
		-->
		</SCRIPT></HEAD><BODY></BODY></HTML><%
		exit sub
	end if
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	agstrGyosyaCd = Session("wk_ComCD")					'業者CD
	agstrKigyoCd = Request("hidKigyoCd")				'企業CD
	agintError = 0										'エラーコード(初期化)
	
	'表示データ取得
	if afGetData = false then 
		'エラー
		call asErrorHTML
		exit sub
	end if
	'HTML出力
	call asMakeHTML	
End sub
%>

<%
function afGetData()
'************************************************************************
'*  関数名　　: function afGetData() 
'*  版数　　　: 001
'*  機能概要　: 表示データを取得
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/10/04 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim xTempTbl()
Dim xCnt

	afGetData = false

	xStr = "SELECT 発注曜日,発注締時間 "
	xStr = xStr & "FROM M_発注締時間 "
	xStr = xStr & "WHERE 仕入先CD = " & agstrGyosyaCd & " "
	xStr = xStr & "AND 企業CD = " & agstrKigyoCd & " AND 発注曜日 <> 0 "
	xStr = xStr & "ORDER BY 発注曜日"
	select case cfMkArraySearchData(xStr,xTemp,agstrHyojiTbl,true)	
	case SQL_SUCCESS
		'初期表示の取得
		for i=0 to ubound(agstrHyojiTbl,2)
			select case cint(agstrHyojiTbl(0,i))
			case 1
				agstrDefYoubiTbl(0) = agstrHyojiTbl(1,i)
			case 2
				agstrDefYoubiTbl(1) = agstrHyojiTbl(1,i)
			case 3
				agstrDefYoubiTbl(2) = agstrHyojiTbl(1,i)
			case 4
				agstrDefYoubiTbl(3) = agstrHyojiTbl(1,i)
			case 5
				agstrDefYoubiTbl(4) = agstrHyojiTbl(1,i)
			case 6
				agstrDefYoubiTbl(5) = agstrHyojiTbl(1,i)
			case 7
				agstrDefYoubiTbl(6) = agstrHyojiTbl(1,i)
			end select
		next
	case SQL_DATA_NONE
		
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	end select
	
	xStr = "SELECT 発注締時間1,発注締時間2,発注締時間3,発注締時間4,M_企業.企業略称 FROM M_企業 "
	xStr = xStr & "WHERE 企業CD = " & agstrKigyoCd 
	select case cfMkArraySearchData(xStr,xTemp,xTempTbl,true)	
	case SQL_DATA_NONE
		agintError = 97
		exit function
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	end select
	
	agstrKigyoNm = xTempTbl(4,0)
	
	'発注締時間設定
'	redim agstrHacchujimeTbl(0)
'	agstrHacchujimeTbl(0) = xTempTbl(0,0)
'	xCnt = 0
'	for i=1 to 3
'		if xTempTbl(i,0) <> "" and Isnull(xTempTbl(i,0))=false then
'			xCnt = xCnt + 1
'			redim preserve agstrHacchujimeTbl(xCnt)
'			agstrHacchujimeTbl(xCnt) = xTempTbl(i,0)
'		end if
'	next
	'発注締時間存在チェック
'	if isnull(agstrHacchujimeTbl(0)) and xCnt = 0 then
'		agintError = 95
'		exit function
'	end if
	
	'既定発注締時間取得
	xStr = "SELECT 発注締時間 "
	xStr = xStr & "FROM M_企業仕入先 "
	xStr = xStr & "WHERE 仕入先CD = " & agstrGyosyaCd & " "
	xStr = xStr & "AND 企業CD = " & agstrKigyoCd 
	select case cfMkArraySearchData(xStr,xTemp,xTempTbl,true)	
	case SQL_SUCCESS
		if xTempTbl(0,0)="" or isnull(xTempTbl(0,0)) then
			agstrKiteiHacchujime = "00:00"
		else
			agstrKiteiHacchujime = xTempTbl(0,0)
		end if
	case SQL_DATA_NONE
		agintError = 94
		exit function
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	end select

	
	afGetData = true
End function
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: 表示配列のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/04 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<script Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化
function PassTime(){
	parent.fraMeisai.document.frmKoushin.hidSunday.value = frmKoushin.selSunday.value;
	parent.fraMeisai.document.frmKoushin.hidMonday.value = frmKoushin.selMonday.value;
	parent.fraMeisai.document.frmKoushin.hidTuesday.value = frmKoushin.selTuesday.value;
	parent.fraMeisai.document.frmKoushin.hidWednesday.value = frmKoushin.selWednesday.value;
	parent.fraMeisai.document.frmKoushin.hidThursday.value = frmKoushin.selThursday.value;
	parent.fraMeisai.document.frmKoushin.hidFriday.value = frmKoushin.selFriday.value;
	parent.fraMeisai.document.frmKoushin.hidSaturday.value = frmKoushin.selSaturday.value;
	parent.fraMeisai.document.frmKoushin.hidKitei.value = frmKoushin.selKitei.value;
}


function afDefaultSet(){
	if (frmKoushin.selKitei.value!=frmKoushin.selKiteiH.value + ':' + frmKoushin.selKiteiM.value){
		if (frmKoushin.selKitei.value==frmKoushin.selSunday.value){
			frmKoushin.selSundayH.selectedIndex=frmKoushin.selKiteiH.selectedIndex;
			frmKoushin.selSundayM.selectedIndex=frmKoushin.selKiteiM.selectedIndex;
			frmKoushin.selSunday.value=frmKoushin.selSundayH.value + ':' + frmKoushin.selSundayM.value
		}
		if (frmKoushin.selKitei.value==frmKoushin.selMonday.value){
			frmKoushin.selMondayH.selectedIndex=frmKoushin.selKiteiH.selectedIndex;
			frmKoushin.selMondayM.selectedIndex=frmKoushin.selKiteiM.selectedIndex;
			frmKoushin.selMonday.value=frmKoushin.selMondayH.value + ':' + frmKoushin.selMondayM.value
		}
		if (frmKoushin.selKitei.value==frmKoushin.selTuesday.value){
			frmKoushin.selTuesdayH.selectedIndex=frmKoushin.selKiteiH.selectedIndex;
			frmKoushin.selTuesdayM.selectedIndex=frmKoushin.selKiteiM.selectedIndex;
			frmKoushin.selTuesday.value=frmKoushin.selTuesdayH.value + ':' + frmKoushin.selTuesdayM.value
		}
		if (frmKoushin.selKitei.value==frmKoushin.selWednesday.value){
			frmKoushin.selWednesdayH.selectedIndex=frmKoushin.selKiteiH.selectedIndex;
			frmKoushin.selWednesdayM.selectedIndex=frmKoushin.selKiteiM.selectedIndex;
			frmKoushin.selWednesday.value=frmKoushin.selWednesdayH.value + ':' + frmKoushin.selWednesdayM.value
		}
		if (frmKoushin.selKitei.value==frmKoushin.selThursday.value){
			frmKoushin.selThursdayH.selectedIndex=frmKoushin.selKiteiH.selectedIndex;
			frmKoushin.selThursdayM.selectedIndex=frmKoushin.selKiteiM.selectedIndex;
			frmKoushin.selThursday.value=frmKoushin.selThursdayH.value + ':' + frmKoushin.selThursdayM.value
		}
		if (frmKoushin.selKitei.value==frmKoushin.selFriday.value){
			frmKoushin.selFridayH.selectedIndex=frmKoushin.selKiteiH.selectedIndex;
			frmKoushin.selFridayM.selectedIndex=frmKoushin.selKiteiM.selectedIndex;
			frmKoushin.selFriday.value=frmKoushin.selFridayH.value + ':' + frmKoushin.selFridayM.value
		}
		if (frmKoushin.selKitei.value==frmKoushin.selSaturday.value){
			frmKoushin.selSaturdayH.selectedIndex=frmKoushin.selKiteiH.selectedIndex;
			frmKoushin.selSaturdayM.selectedIndex=frmKoushin.selKiteiM.selectedIndex;
			frmKoushin.selSaturday.value=frmKoushin.selSaturdayH.value + ':' + frmKoushin.selSaturdayM.value
		}
	}
}
//-->
</script>
</head>
<body>
<table WIDTH="100%" HEIGHT="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
<tr align="center"><td align="center">

<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">

<table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" 
bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
<tr>
	<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="85px" nowrap align="center">
	<font color="white">企業名</font></td>
	<td bgcolor="<% = MASTER_TABLE_FIELD %>" width="340px" nowrap colspan="4">
	<%=agstrKigyoNm%></td>
	<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="170px" nowrap colspan="2" align="center">
	<font color="white">既定発注締時間</font></td>
	<td bgcolor="<% = MASTER_TABLE_FIELD %>" width="85px" nowrap align="center" nowrap><%
	call afMakeTimeHTML(agstrKiteiHacchujime,"selKiteiH","selKiteiM","selKitei")%></td>
</tr>
<tr>
	<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="85px" align="center" nowrap rowspan=2>
	<font color="white">発注曜日</font></td>
	<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="85px" align="center" nowrap>
	<font color="white">日</font></td>
	<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="85px" align="center" nowrap>
	<font color="white">月</font></td>
	<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="85px" align="center" nowrap>
	<font color="white">火</font></td>
	<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="85px" align="center" nowrap>
	<font color="white">水</font></td>
	<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="85px" align="center" nowrap>
	<font color="white">木</font></td>
	<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="85px" align="center" nowrap>
	<font color="white">金</font></td>
	<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="85px" align="center" nowrap>
	<font color="white">土</font></td>
</tr><tr>
	
	<td bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap><%
	call afMakeTimeHTML(agstrDefYoubiTbl(0),"selSundayH","selSundayM","selSunday")%></td>
	<td bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap><%
	call afMakeTimeHTML(agstrDefYoubiTbl(1),"selMondayH","selMondayM","selMonday")%></td>
	<td bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap><%
	call afMakeTimeHTML(agstrDefYoubiTbl(2),"selTuesdayH","selTuesdayM","selTuesday")%></td>
	<td bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap><%
	call afMakeTimeHTML(agstrDefYoubiTbl(3),"selWednesdayH","selWednesdayM","selWednesday")%></td>
	<td bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap><%
	call afMakeTimeHTML(agstrDefYoubiTbl(4),"selThursdayH","selThursdayM","selThursday")%></td>
	<td bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap><%
	call afMakeTimeHTML(agstrDefYoubiTbl(5),"selFridayH","selFridayM","selFriday")%></td>
	<td bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap><%
	call afMakeTimeHTML(agstrDefYoubiTbl(6),"selSaturdayH","selSaturdayM","selSaturday")%></td>
</tr></table>
</tr></td></table>
<input type="hidden" name="hidKigyoCd" value="<% = agstrKigyoCd %>">	
</form>
</body></html>
<%
End Sub
%>

<%
function afMakeTimeHTML(xDefNum,selNmHour,selNmMin,selNm)
'************************************************************************
'*  関数名　　: function afMakeTimeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: xDefNum:初期表示データ,selNm1,selNmMin:ｾﾙ名称
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/04 Ver 001 版数を001とする  by 志藤
'*  更新履歴　: 2001/11/15 Ver 002 任意入力できるように修正  by 山村
'************************************************************************

	if xDefNum = "" then
		xDefNum = agstrKiteiHacchujime
	end if
	
%>
	<select name="<%=selNmHour%>" style="width:38px" onchange="afDefaultSet();frmKoushin.<%=selNm%>.value=frmKoushin.<%=selNmHour%>.value + ':' + frmKoushin.<%=selNmMin%>.value">
<%  
	for i=0 to 23
		if cint(i)=cint(left(xDefNum,2)) then	%>
		<option value="<%=cfZeroFmt(i,2)%>" selected><%=cfZeroFmt(i,2)%></option>	<%
		else	%>
		<option value="<%=cfZeroFmt(i,2)%>"><%=cfZeroFmt(i,2)%></option><%
		end if
	next	%>
	</select>：<select name="<%=selNmMin%>" style="width:38px" onchange="afDefaultSet();frmKoushin.<%=selNm%>.value=frmKoushin.<%=selNmHour%>.value + ':' + frmKoushin.<%=selNmMin%>.value">
<%	if cint(right(xDefNum,2))=30 then
%>
		<option value="00">00
		<option value="30" selected>30
<%
	else
%>
		<option value="00" selected>00
		<option value="30">30
<%
	end if
%>
	</select>
	<input type="hidden" name="<%=selNm%>" value="<%=xDefNum%>">
<%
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
'*  更新履歴　: 2001/10/04 Ver 001 版数を001とする  by 志藤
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