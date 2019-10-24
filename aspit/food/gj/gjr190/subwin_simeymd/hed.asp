<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../../common/include.asp"-->

<html>
<head>
<%'2001/04/17 METAﾀｸﾞの位置変更　by 林田%>
<%
'************************************************************************
'*	ファイル名	: hed.asp
'*	機能概要	: 締日時検索画面の検索条件部
'*	備考		:
'*	更新履歴	: Rev 19.5.17 No.19_007  イートアンド新受発注対応 by 松尾み
'************************************************************************
%>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../../common/ss_subwin.css">
<script Language="JavaScript">
<!--
function afInputChk()
{
	if (afTaishobiChk()==false) {	//対象日チェック 
		return false;
	}
	return true;
}
//対象日チェック
function afTaishobiChk()
{
	//日付の妥当性チェック
	<% csChkDate "document.frmSearch.subTaishoFrom_Year","document.frmSearch.subTaishoFrom_Month","document.frmSearch.subTaishoFrom_Day" %>
	<% csChkDate "document.frmSearch.subTaishoTo_Year","document.frmSearch.subTaishoTo_Month","document.frmSearch.subTaishoTo_Day" %>
	//日付比較
	<% csDatecompare "document.frmSearch.subTaishoFrom_Year","document.frmSearch.subTaishoFrom_Month","document.frmSearch.subTaishoFrom_Day","document.frmSearch.subTaishoTo_Year","document.frmSearch.subTaishoTo_Month","document.frmSearch.subTaishoTo_Day" %>

    //参照期間チェック
    var xDate = new Date();
	xDate.setDate(xDate.getDate() - 14);
	var xFrom = new Date(document.frmSearch.subTaishoFrom_Year.value,document.frmSearch.subTaishoFrom_Month.value - 1,document.frmSearch.subTaishoFrom_Day.value);

	if(xFrom < xDate){
	    alert("対象期間は過去２週間以内を選択してください");
	    return false;
	}
}
//-->
</script>
</head>

<%
	Dim agintGyoshaEigyoCd					'営業所CD
	Dim xYear_First		'年始め
	Dim xYear_Last		'年終わり
	Dim xIdx			'ループカウンタ
	Dim xDay
	Dim xYear
	Dim xMonth
	
	Dim agintKegyoCd					'営業所CD
	Dim agstrBaseDate					'営業所CD

	agintKegyoCd = Request.QueryString("apstrKigyo")
	agstrBaseDate = Request.QueryString("apstrBaseDate")
			'年始め、終わりセット
	agstrBaseDate = dateadd("d",-1,agstrBaseDate)
	xYear_First = DatePart("yyyy",dateadd("yyyy",-1,agstrBaseDate))
	xYear_Last = DatePart("yyyy",dateadd("yyyy",1,agstrBaseDate))
	
	xYear=DatePart("yyyy",agstrBaseDate)			'当年
	xMonth=DatePart("m",agstrBaseDate)			'当月
	xDay=DatePart("d",agstrBaseDate)	'			'当日
	'メイン
	call asMain

Sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	'HTML文作成
	%>
	<body bgcolor="papayawhip">

	<form action="body.asp?amp;apstrKigyo=<%=Request.QueryString("apstrKigyo")%>&amp;apstrBaseDate=<%=Request.QueryString("apstrBaseDate")%>" method="post" name="frmSearch" target="fraBody">
	<input type="hidden" name="hidKensakuHoukou" value="0">
	<input type="hidden" name="hidRcdNumber" value="0">
	<input type="hidden" name="agintKegyoCd" value="<%= agintKegyoCd %>">
	<input type="hidden" name="hidKigyoCd" value="<% = agstrBaseDate %>">
	
	<table WIDTH="300px" height="20px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = SUBWIN_TABLE_BORDERCOLOR %>" bordercolordark="<% = SUBWIN_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>" align="center">
		<tr bgcolor="<% = SUBWIN_TABLE_TITLE %>">
			<td ALIGN="center"><font color="white">締日時検索</font></td>
		</tr>
	</table>
			
	<table WIDTH="300px" height="20px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = SUBWIN_TABLE_BORDERCOLOR %>" bordercolordark="<% = SUBWIN_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>" align="center">
	<tr >
			<td  rowspan=3 WIDTH="80px" align="center" bgcolor="<% = SUBWIN_TABLE_TITLE %>"><font color="white">&nbsp;対象期間</font></td>
			
			<td >
				<!--年From-->
				<select size="1" name="subTaishoFrom_Year" style="HEIGHT: 20px; WIDTH: 55px" >
			<%
				for xIdx = xYear_First to  xYear_Last
					if xIdx = xYear then
			%>
					<option value="<%=xIdx%>" selected><%=xIdx%></option>
			<%
					else
			%>
					<option value="<%=xIdx%>"><%=xIdx%></option>
			<%
					end if			
				next 
			%>
				</select>年				
				<!--月From-->
				<select size="1" name="subTaishoFrom_Month" style="HEIGHT: 20px; WIDTH: 40px" >
			<%
				for xIdx = 1 to  12
					if xIdx = xMonth then
			%>
					<option value="<%=xIdx%>" selected><%=xIdx%></option>
			<%
					else
			%>
					<option value="<%=xIdx%>"><%=xIdx%></option>
			<%
					end if
				next 
			%>
				</select>月		
				<!--日From-->
				<select size="1" name="subTaishoFrom_Day" style="HEIGHT: 20px; WIDTH: 40px">
			<%
				for xIdx = 1 to  31
					if xIdx = xDay then
			%>
					<option value="<%=xIdx%>" selected><%=xIdx%></option>
			<%
					else
			%>
					<option value="<%=xIdx%>"><%=xIdx%></option>
			<%
					end if			
				next 
			%>
				</select>日
			</td>
		</tr>
		<tr>
			
			<td align="center">
				&nbsp;&nbsp;～<br>
			</td>
		</tr>
		<tr>
			
			<td>
				<!--年To-->
				<select size="1" name="subTaishoTo_Year" style="HEIGHT: 20px; WIDTH: 55px" >
			<%
				for xIdx = xYear_First to  xYear_Last
					if xIdx = xYear then
			%>
					<option value="<%=xIdx%>" selected><%=xIdx%></option>
			<%
					else
			%>
					<option value="<%=xIdx%>"><%=xIdx%></option>
			<%
					end if			
				next 
			%>
				</select>年				
				<!--月To-->
				<select size="1" name="subTaishoTo_Month" style="HEIGHT: 20px; WIDTH: 40px" >
			<%
				for xIdx = 1 to  12
					if xIdx = xMonth then
			%>
					<option value="<%=xIdx%>" selected><%=xIdx%></option>
			<%
					else
			%>
					<option value="<%=xIdx%>"><%=xIdx%></option>
			<%
					end if			
				next 
			%>
				</select>月
				<!--日To-->
				<select size="1" name="subTaishoTo_Day" style="HEIGHT: 20px; WIDTH: 40px" >
			<%
				for xIdx = 1 to  31
					if (xIdx = xDay) then
			%>
					<option value="<%=xIdx%>" selected><%=xIdx%></option>
			<%
					else
			%>
					<option value="<%=xIdx%>"><%=xIdx%></option>
			<%
					end if			
				next 
			%>
				</select>日
				</font>
			</td>

		</tr>		
	</table>
	</form>
	</body>
	</html>
<%
end sub
%>

