<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="common.asp"-->
<%
'************************************************************************
'*  ファイル名　  : kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 引継ぎ情報画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/02/13 Ver 001 版数を001とする  by 志藤
'*  更新履歴　　　: 2005/02/22 Ver 002 全面見直し  by 山村
'*  更新履歴　　　: 2010/09/01 Rev 10.9.1 ユーザ単位での保存機能対応 by 山村
'*  更新履歴　　　: 2011/03/25 Rev 11.3.25 iPhone/iPad対応 by 神田
'*  更新履歴　　　: Rev 11.11.10 ﾏﾙﾁ端末対応 by 神田
'*  　　　　　　　: Rev 12.12.18 明細ヘッダ固定化対応 by 吉村
'*  　　　　　　　: Rev 13.3.1   初期表示時のJavaScriptエラー対応 by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
<script src="../../common/javascript/jquery.js"></script>
<script src="../../common/javascript/tablet.js"></script>
<script src="../../common/javascript/calender.js"></script>
<script Language="JavaScript">
<!--
//曜日名表示
function afGetYoubi()
{
	<% csGetDayname "document.frmKensaku.selYear", _
					"document.frmKensaku.selMonth", _
					"document.frmKensaku.selDate","WeekName" %>
	return true;
}

//日付妥当性チェック
function asChkDate()
{
	//日付チェック
	<% csChkDate "document.frmKensaku.selYear","document.frmKensaku.selMonth","document.frmKensaku.selDate" %>
	//hidden値の設定
	document.frmKensaku.hidBaseDay.value = document.frmKensaku.selYear.value + '/' + document.frmKensaku.selMonth.value + '/' + document.frmKensaku.selDate.value;
	return true;
}
//-->
</script>
</head>

<%
'変数宣言

	Call csGetCookie
	Call csSetCookie

	Call asMain()

Sub asMain

	'表示データ取得(引継ぎ情報)
	aplngKigyoCd	= Session("wk_ComCD")		'所属企業CD
	apstrHacchuDay	= Request("hidHacchuDay")	'発注日
	aplngTenpoCd	= Request("hidTenpoCd")		'店舗CD
	aplngBumonCd	= Request("hidBumonCd")		'部門CD
	aplngHBunruiCd	= Request("hidHBunruiCd")	'発注分類CD
	apintZensyu		= Request("hidZensyuRiyou")
	apintDefDisp	= Request("hidSyokiHyoji")
	apintMenuDisp	= Request("hidMenuHyoji")
	apintPhase		= Request("hidPhase")	
	apstrWkTime		= Request("hidWkTime") 
	apstrKamokuCd	= Request("hidKamoku")

	If asKensakuMain() = False Then
		Exit Sub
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
'*  更新履歴　: 2001/02/13 Ver 001 版数を001とする  by 志藤
'*  　　　　　: Rev 12.12.18 明細ヘッダ固定化対応 by 吉村
'*  　　　　　: Rev 13.3.1   JavaScriptエラー対応 by 吉村
'************************************************************************
Dim xIdx
%>
<!--HTML本文開始-->
<body onload="afGetYoubi();parent.fraMeisai.location.href='meisai_dummy.asp';asSetKensu();" style="margin:0px;padding:0px;">

<%'*****カレンダーページ*******************************************%>
<div id="divCalenderBack" align="center" style="z-index:2; position:absolute; top:0px; left:0px; margin:0px; padding:0px; width:100%;height:auto; display:none; filter:alpha(opacity=50); background-color:white;" onclick="csCloseCalender();">&nbsp;
</div>
<div id="divCalender" width="95%" height="100%" align="center" style="z-index:3;position:absolute; top:0px; background-color:white;">
</div>

<div id="divMeisai" style="z-index:1;">

	<table WIDTH="100%" HEIGHT="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr><td>
	<form action="meisai.asp" method="post" target="fraMeisai" name="frmKensaku" onsubmit="return false;">
	<!--情報-->
		<table WIDTH="300px" align="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
		<tr height="23px">
			<td WIDTH="65px" align="left" bgcolor="<% = ORDER_TABLE_TITLE %>"><font color="white">表示件数</font></td>
			<td align="left" height="22px" nowrap bgcolor="<% = ORDER_TABLE_FIELD %>">
				<select size="1" id="selKensu" name="selKensu" style="HEIGHT: 22px; WIDTH: 50x" onchange="asSetDispCnt(this.value);">
				<option value="5">5</option>
				<option value="10" selected>10</option>
				<option value="15">15</option>
				<option value="20">20</option>
				<option value="25">25</option>
				<option value="50">50</option>
				</select><font color="black">件</font>
			</td></tr>
		<tr height="23px">
			<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
				<font color="white">発注想定日</font></td>
			<td NOWRAP bgcolor="<% = ORDER_TABLE_FIELD %>" nowrap>
				<% = left(apstrHacchuDay,4) & "年" & mid(apstrHacchuDay,6,2) & "月" & right(apstrHacchuDay,2) & "日" %>(<% = apstrWeekDay %>)</td></tr>
		<tr height="23px">
			<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
				<font color="white">基点日</font></td>
			<td NOWRAP bgcolor="<% = ORDER_TABLE_FIELD %>" nowrap>
				<table align="left" border="0" cellpadding="0" cellspacing="0">
				<tr valign="middle">
					<td>
						<!--年-->
						<select id="idSelYear" name="selYear" onchange="afGetYoubi();">
							<option value="<%=Clng(Left(apstrHacchuDay,4))%>" selected><%=Clng(Left(apstrHacchuDay,4))%></option>
							<option value="<%=Clng(Left(apstrHacchuDay,4)) + 1%>"><%=Clng(Left(apstrHacchuDay,4)) + 1%></option>
						</select>
						<!--月-->
						<select id="idSelMonth" name="selMonth" onchange="afGetYoubi();">
						<%For xIdx = 1 To 12%>
							<%If Cint(xIdx) = Cint(Mid(apstrHacchuDay,6,2)) Then%>
							<option value="<%=Right(0 & xIdx,2)%>" selected><%=xIdx%></option>
							<%Else%>
							<option value="<%=Right(0 & xIdx,2)%>"><%=xIdx%></option>
							<%End If%>
						<%Next%>
						</select>
						<!--日-->
						<select id="idSelDate" name="selDate" onchange="afGetYoubi();">
						<%For xIdx = 1 To 31%>
							<%If Cint(xIdx) = Cint(Right(apstrHacchuDay,2)) Then%>
							<option value="<%=Right(0 & xIdx,2)%>" selected><%=xIdx%></option>
							<%Else%>
							<option value="<%=Right(0 & xIdx,2)%>"><%=xIdx%></option>
							<%End If%>
						<%Next%>
						</select>
						<font id="WeekName"></font>
					</td>
					<td width="10px">&nbsp;</td>
					<td valign="middle">
						<img src="../images/calender.gif" valign="middle" class="point imgCalender" alt="カレンダーを表示します" onclick="csSetCalender('idSelYear','idSelMonth','idSelDate','基点日',null,afGetYoubi,'<%=Clng(Left(apstrHacchuDay,4))%>','<%=Clng(Left(apstrHacchuDay,4))+1%>');" WIDTH="15" HEIGHT="14">
					</td>
				</tr>
				</table>
			</td>
		</tr>
		<tr height="23px">
			<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
				<font color="white">店舗名</font></td>
			<td NOWRAP bgcolor="<% = ORDER_TABLE_FIELD %>" nowrap>
				<% = apstrTenpoNm %></td></tr>
		<tr height="23px">
			<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
				<font color="white">部門名</font></td>
			<td NOWRAP bgcolor="<% = ORDER_TABLE_FIELD %>" nowrap>
				<% = apstrBumonNm %></td></tr>
		<tr height="23px">
			<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
				<font color="white">科目指定</font></td>
			<td NOWRAP bgcolor="<% = ORDER_TABLE_FIELD %>" nowrap>
				<font color="red"><b><% = agstrKamokuNm %></b></font></td></tr>
		<tr height="23px">
			<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
				<font color="white">ヘッダ固定</font></td>
			<td NOWRAP bgcolor="<% = ORDER_TABLE_FIELD %>" nowrap>
				<label for="rdoFixHeader_0"><input type="radio" name="rdoFixHeader" id="rdoFixHeader_0" value="0" <% If Trim(CStr(Request.Cookies("rdoFixHeader"))) = "" or Trim(CStr(Request.Cookies("rdoFixHeader"))) = "0" Then Response.Write "checked" %>/>なし</label>
				<label for="rdoFixHeader_1"><input type="radio" name="rdoFixHeader" id="rdoFixHeader_1" value="1" <% If Trim(CStr(Request.Cookies("rdoFixHeader"))) = "1" Then Response.Write "checked" %>/>あり</label>
				<input type="hidden" name="hidScrollHeight" value="" />
			</td>
		</tr>
		</table>
		<input type="hidden" name="hidTenpoCd" value="<%= aplngTenpoCd %>">
		<input type="hidden" name="hidTenpoNm" value="<%= apstrTenpoNm %>">
		<input type="hidden" name="hidHacchuDay" value="<%= apstrHacchuDay %>">
		<input type="hidden" name="hidBumonCd" value="<%= aplngBumonCd %>">
		<input type="hidden" name="hidBumonNm" value="<%= apstrBumonNm %>">
		<input type="hidden" name="hidHBunruiCd" value="<%= aplngHBunruiCd %>">
		<input type="hidden" name="hidPhase" value="<%= apintPhase%>">
		<input type="hidden" name="hidWkTime" value="<%= apstrWkTime %>">
		<input type="hidden" name="hidZensyuRiyou" value="<%= apintZensyu %>">
		<input type="hidden" name="hidSyokiHyoji" value="<%= apintDefDisp %>">
		<input type="hidden" name="hidMenuHyoji" value="<%= apintMenuDisp %>">
		<input type="hidden" name="hidBaseDay" value="<%= apstrHacchuDay %>">
		<input type="hidden" name="hidKamoku" value="<%= apstrKamokuCd %>">
		<input type="hidden" name="hidBumonInputKbn" value="<%= apstrBumonInputKbn%>">
	</form>
	</tr></td></table>

</div>

</body>

<%Call asJavaScript()%>
<script Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化
//-->
</script>

</html>
<%
End Sub
%>
