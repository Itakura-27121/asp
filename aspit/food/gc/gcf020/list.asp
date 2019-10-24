<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2001/10/18 Ver 001 版数を001とする  by 志藤
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
Dim agstrKigyoCd
Dim agstrTenpoCd
Dim agstrHyojiTbl()
Dim agintError
Dim agstrKigyoKessanbi
Dim agstrHonbuFlg

'メイン
call asMain


Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	agstrKigyoCd = Session("wk_ComCD")					
	agstrTenpoCd = Session("wk_BrcCD")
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
Dim xTemp

	afGetData = false
	
	'本部OR店舗チェック
	xStr = "SELECT 店舗区分 FROM M_店舗 "
	xStr = xStr & "WHERE 企業CD = " & agstrKigyoCd & " AND 店舗CD = " & agstrTenpoCd
	select case cfMkArraySearchData(xStr,xTemp,agstrHyojiTbl,true)	
	case SQL_DATA_NONE
		agintError = 95
		exit function
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	end select
	if cstr(agstrHyojiTbl(0,0)) = "1" then
		agstrHonbuFlg = 1		'本部
	else
		agstrHonbuFlg = 0		'店舗
	end if
	
	'企業の決算日を取得
	xStr = "SELECT 決算日 FROM M_企業 "
	xStr = xStr & "WHERE 企業CD = " & agstrKigyoCd
	select case cfMkArraySearchData(xStr,xTemp,agstrHyojiTbl,true)	
	case SQL_DATA_NONE
		agintError = 95
		exit function
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	end select
	agstrKigyoKessanbi = agstrHyojiTbl(0,0)
	
	xStr = "SELECT 得意先CD,得意先名称,締日 FROM M_得意先 "
	xStr = xStr & "WHERE 企業CD = " & agstrKigyoCd & " "
	xStr = xStr & "ORDER BY 得意先CD"
	select case cfMkArraySearchData(xStr,xTemp,agstrHyojiTbl,true)	
	case SQL_DATA_NONE
		agintError = 96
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
Dim i
Dim xTemp
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GC_STYLESHEET %>">
<script Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化
//曜日名取得
function csGetDayname(){
<% csGetDayname "frmKensaku.selYear","frmKensaku.selMonth","frmKensaku.selDay","WeekName" %>
}

function Kensaku(){
	//締日チェック
	if (ChkDate()==false){return false;}
	frmKensaku.submit();
}

var xChkDayTbl = new Array();
<%for i=0 to ubound(agstrHyojiTbl,2)%>
xChkDayTbl[<%=i+1%>]=<%=agstrHyojiTbl(2,i)%>;
<%next%>

function ChkDate(){
	<%xTemp = mid(cfSetDatetime(),9,2)
	if cint(xTemp) > 27 then
		xTemp = 99
	end if%>
	var xNow=<%=left(cfSetDatetime(),4) & mid(cfSetDatetime(),6,2) & xTemp%>;
	var xNowYearMonth=<%=left(cfSetDatetime(),4) & mid(cfSetDatetime(),6,2)%>;
	var xInputDate=frmKensaku.selYear.value + frmKensaku.selMonth.value + frmKensaku.selDay.value;
	//随時の場合はシステム年月と比較
	if (frmKensaku.selDay.value == '00'){
		if (eval(xNowYearMonth) < eval(frmKensaku.selYear.value + frmKensaku.selMonth.value)){
			alert("未来日は入力できません");
			return false;}
		frmKensaku.hidShimebi.value = frmKensaku.selYear.value + "/" + frmKensaku.selMonth.value + "/00";
		return true;}
	//システム日付とチェック
	if (eval(xNow) < eval(xInputDate)){
		alert("未来日は入力できません");
		return false;}
	//得意先締日とチェック
	if (frmKensaku.hidTokuisakiCd.value != 0){
		if (eval(xChkDayTbl[frmKensaku.hidTokuisakiCd.selectedIndex]) != eval(frmKensaku.selDay.value)){
			if (eval(xChkDayTbl[frmKensaku.hidTokuisakiCd.selectedIndex]) == 99){
				xTemp = '月末';
			}else{
				if (eval(xChkDayTbl[frmKensaku.hidTokuisakiCd.selectedIndex]) == 0){
					xTemp = '随時';
				}else{
					xTemp = xChkDayTbl[frmKensaku.hidTokuisakiCd.selectedIndex] + '日';}
			}
			alert("選択中の得意先の締日は" + xTemp + "です。");
			return false;
		}
			
		if (eval(xNow) <= eval(frmKensaku.selYear.value + frmKensaku.selMonth.value + frmKensaku.selDay.value)){
			alert("選択得意先の締日前は入力できません");
			return false;}
	}
	frmKensaku.hidShimebi.value = frmKensaku.selYear.value + "/" + frmKensaku.selMonth.value + "/" + frmKensaku.selDay.value;
	return true;
}

function ChgHikae(){
	if (frmKensaku.chkHikae.checked == true){
		frmKensaku.hidHikae.value = 1;
	}else{
		frmKensaku.hidHikae.value = 0;}
}
-->
</script>
</head>
<body onLoad="csGetDayname();">
<form action="meisai.asp" method="post" name="frmKensaku" target="fraMeisai">
<table WIDTH="100%" HEIGHT="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0"><tr><td>
<table BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = GC_TABLE_BORDERCOLOR %>" 
bordercolordark="<% = GC_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GC_TABLE_BORDERCOLORLIGHT %>">
<tr>
	<td bgcolor="<% = GC_TABLE_TITLE %>" width="80px" nowrap>
		<font color="white">締日</font></td>
	<td bgcolor="<% = GC_TABLE_FIELD %>" width="230px" nowrap>
	<select name="selYear" style="WIDTH: 50px" onchange="csGetDayname();">
	<option value="<% = cint(left(cfSetDatetime(),4))-1 %>"><% = cint(left(cfSetDatetime(),4))-1 %></option>
	<option selected value="<% = cint(left(cfSetDatetime(),4)) %>"><% = cint(left(cfSetDatetime(),4)) %></option>
	</select>年
	<select name="selMonth" style="WIDTH: 40px" onchange="csGetDayname();">
	<%for i=1 to 12
	if cint(i) = cint(mid(cfSetDatetime(),6,2)) then%>
			<option selected value="<% = right("0" & i,2) %>"><% = i %></option>
		<%else%>
			<option value="<% = right("0" & i,2) %>"><% = i %></option>
		<%end if
	next%></select>月
	<select name="selDay" style="WIDTH: 50px" onchange="csGetDayname();">
	<%for i=1 to 27%>
			<option value="<% = right("0" & i,2) %>"><% = i %></option>
	<%next%>
	<option value="99">月末</option>
	<option value="00" selected>随時</option>
	</select>日<font id="WeekName"></font></td>
</tr><tr>	
	<td bgcolor="<% = GC_TABLE_TITLE %>" nowrap>
		<font color="white">得意先名</font></td>
	<td bgcolor="<% = GC_TABLE_FIELD %>" nowrap>
	<select size="1" name="hidTokuisakiCd" style="WIDTH:230px">
	<option value="0" selected>選択なし</option><%
	for i=0 to ubound(agstrHyojiTbl,2)%>
		<option value="<%=agstrHyojiTbl(0,i)%>"><%=agstrHyojiTbl(1,i)%></option><%
	next%>
	</select></td>	
</tr><tr>
	<td bgcolor="<% = GC_TABLE_TITLE %>" nowrap>
		<font color="white">請求書控</font></td>
	<td bgcolor="<% = GC_TABLE_FIELD %>" nowrap>
	<INPUT type="checkbox" name="chkHikae" onClick="ChgHikae();"></td>	
</table></tr></td></table>
<input type="hidden" name="hidPhase" value="0">
<input type="hidden" name="hidHikae" value="0">
<input type="hidden" name="hidShimebi">
<input type="hidden" name="hidKessanbi" value="<%=agstrKigyoKessanbi%>">
<input type="hidden" name="hidHonbuFlg" value="<%=agstrHonbuFlg%>">
</form></body></html>
<%
End Sub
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