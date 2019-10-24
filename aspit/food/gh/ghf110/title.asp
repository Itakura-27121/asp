<%@ Language=VBScript %><% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : title.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 
'*  備考　　　　　:
'*  更新履歴　　　: 2002/09/18 Ver 001 版数を001とする  by 山村
'*  　　　　　　　: 2005/07/12 Ver 002 発注日表示対応  by toho大森
'*                : 2009/01/18 Rev 9.2.18 イートアンド対応　by M.Iiduka
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xTemp()

On Error Resume Next

	'サーバー時刻取得
	xSql = " SELECT SUBSTRING(CONVERT(varchar, GETDATE(),8),1,2),SUBSTRING(CONVERT(varchar, GETDATE(),8),4,2),SUBSTRING(CONVERT(varchar, GETDATE(),8),7,2)"
	If InStr(DB_CONNECTSTRING_MSSQL, "amazonaws.com") > 0 Then
		'Amazonサーバー(BKUPセンター)の場合DBのタイムゾーンが日本ではないので時間を9時間ずらす必要がある
		xSql = " SELECT SUBSTRING(CONVERT(varchar, DateAdd(hh,9,GETDATE()),8),1,2),SUBSTRING(CONVERT(varchar, DateAdd(hh,9,GETDATE()),8),4,2),SUBSTRING(CONVERT(varchar, DateAdd(hh,9,GETDATE()),8),7,2)"
	End If
	Select Case cfMkArraySearchData(xSql,xCnt,xTemp,True)
		Case SQL_NG
			'ｴﾗｰ
			Call csOutputLogTxt(err.number, "main(title.asp):" & err.Description, "Error","ghf110")
			'call asDisplayMsg(99)
	End Select
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
<script Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化
var varPhase='';
var varBaseDay='';
var varUpdFlg=false;
var varGamenFlg=false;

var subWin;
function asOpenWin(pjWkTime,pjShokuCd,pjBase,pjDisp){
var apstrURL;
	apstrURL="../ghf270/update.asp?hidSakuseiDate=" + pjWkTime + "&hidSyokuzaiCd=" + pjShokuCd + "&hidTable=WH_週間発注入力&hidBaseday=" + pjBase + "&hidDispFlg=" + pjDisp
	asWindowClose();
	subWin = window.open(apstrURL,'winTekiyoMongon','Width=850,Height=400,toolbar=no,menubar=no,scrollbar=no,status=no,location=no,resizable=yes');
	subWin.moveTo(0,0);
}
function asWindowClose()
{
	if (subWin!=null){
		subWin.close();
	}
}
//-->
</script>
</head>

<body onunload="asWindowClose();">

	<form name="frmTitle" action="#">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" HEIGHT="45px">
	<tr>
		<!--タイトル画像-->
		<td NOWRAP valign="top">
			<img SRC="images/ghf110.gif" WIDTH="180" HEIGHT="40"></td></tr>
	</table>

	<!--ログイン情報-->
	<table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
	<tr height="23px">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap width="60px"><font color="white">USER</font></td>
		<td colspan="3" NOWRAP bgcolor="<% = ORDER_TABLE_FIELD %>"><% = Session("LogonID") %></td></tr>
	<tr height="23px">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" NOWRAP><font color="white">企業名</font></td>
		<td bgcolor="<% = ORDER_TABLE_FIELD %>" NOWRAP><% = Session("wk_ComName") %></td></tr>
	<tr height="23px">
		<td bgcolor="<% = ORDER_TABLE_TITLE %>" NOWRAP><font color="white">店舗名</font></td>
		<td bgcolor="<% = ORDER_TABLE_FIELD %>" NOWRAP><% = Session("wk_BrcName") %></td></tr>			
	</table>

	<br>
	<!--発注日-->
	<table BORDER="0" CELLSPACING="1" CELLPADDING="1">
	<td NOWRAP valign="top">発注入力日：</td>
	<td NOWRAP valign="top">
		<font color="red"><b id="idDay">
		<% = left(Request("hidHattyuDay"),4) & "年" & mid(Request("hidHattyuDay"),6,2) & "月" & right(Request("hidHattyuDay"),2) & "日 (" & WeekDayName(WeekDay(Request("hidHattyuDay")),true) & ")" %></b></font>
		</td></tr></table>		
	<!--現在の時刻-->
	<table BORDER="1" BORDERCOLOR="navy" CELLSPACING="1" CELLPADDING="1" BGCOLOR="WHITE">
	<tr>
	<td NOWRAP align="center" valign="center" width="200px" height="32px"><label id="idZikoku" style="font-size:18;color=red;font-weight:bold"></LABEL></FONT></td>
	</tr>
	</table>
	<input type="hidden" name="hidHour" value=<%=xTemp(0,0)%>>
	<input type="hidden" name="hidMinute" value=<%=xTemp(1,0)%>>
	<input type="hidden" name="hidSecond" value=<%=xTemp(2,0)%>>
	
<script type="text/javascript">
<!--
function afTokei() {

	var xHour;
	var xMinute;
	
    document.frmTitle.hidSecond.value = Number(document.frmTitle.hidSecond.value) + 1
    
    if(Number(document.frmTitle.hidSecond.value)>=60){
		document.frmTitle.hidSecond.value = Number(document.frmTitle.hidSecond.value) - 60
		document.frmTitle.hidMinute.value = Number(document.frmTitle.hidMinute.value) + 1
		if(Number(document.frmTitle.hidMinute.value)>=60){
			document.frmTitle.hidMinute.value = Number(document.frmTitle.hidMinute.value) - 60
			document.frmTitle.hidHour.value = Number(document.frmTitle.hidHour.value) + 1
			if(Number(document.frmTitle.hidHour.value)>=24){
				document.frmTitle.hidHour.value = Number(document.frmTitle.hidHour.value) - 24
			}
		}
    }  
    
    xHour = "0" + document.frmTitle.hidHour.value
    if(xHour.length==3){
		xHour = xHour.substring(1,3)
    }else{
    	xHour = xHour.substring(0,2)
    }
    xMinute = "0" + document.frmTitle.hidMinute.value
    if(xMinute.length==3){
		xMinute = xMinute.substring(1,3)
    }else{
    	xMinute = xMinute.substring(0,2)
    }
    
    idZikoku.innerText = "現在の時刻：" + xHour  + "時" + xMinute + "分" ;
}

setInterval("afTokei()", 1000);
// -->
</script>

</body>
</html>
