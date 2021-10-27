<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : list.asp
'*  機能概要    : 検索画面を作成
'*  備考        :
'*  更新履歴    : 2001/10/18 Ver 001 版数を001とする  by 志藤
'*              : Rev 21.10.26 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応 by 吉村
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
Dim agstrKigyoCd
Dim agstrTenpoCd			'店舗CD
Dim agstrHonbuFlg
Dim agstrHyojiTbl()
Dim agintError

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
	
	xStr = "SELECT 得意先CD,得意先名称 FROM M_得意先 "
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
//ラジオボタン
function ChgRadio(xInt){
	if (xInt == 1){
		frmKensaku.radKeshikomi.checked = true;
		frmKensaku.radTorikeshi.checked = false;
		ChgHTML(xInt);
	}else{
		frmKensaku.radKeshikomi.checked = false;
		frmKensaku.radTorikeshi.checked = true;
		ChgHTML(xInt);
		csGetDayname();}
}
var xHTML_Keshikomi='';
var xHTML_Torikeshi='';
xHTML_Torikeshi = '<table BORDER=1 CELLSPACING=1 CELLPADDING=1 bordercolor=<% = GC_TABLE_BORDERCOLOR %> bordercolordark=<% = GC_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = GC_TABLE_BORDERCOLORLIGHT %>>'
xHTML_Torikeshi = xHTML_Torikeshi + '<tr><td bgcolor=<% = GC_TABLE_TITLE %> width=100px nowrap><font color=white>入金日</font></td>'
xHTML_Torikeshi = xHTML_Torikeshi + '<td bgcolor=<% = GC_TABLE_FIELD %> nowrap width=210px align="left">'
xHTML_Torikeshi = xHTML_Torikeshi + '<select name=selYear style=WIDTH: 50px onchange=csGetDayname();>'
xHTML_Torikeshi = xHTML_Torikeshi + '<option selected></option>'
<%for i= cint(left(cfSetDatetime(),4))-2 to cint(left(cfSetDatetime(),4))%>
	xHTML_Torikeshi = xHTML_Torikeshi + '<option value=<% = i %>><% = i %></option>'
<%next%>
xHTML_Torikeshi = xHTML_Torikeshi + '</select>年'
xHTML_Torikeshi = xHTML_Torikeshi + '<select name=selMonth style=WIDTH: 40px onchange=csGetDayname();>'
xHTML_Torikeshi = xHTML_Torikeshi + '<option selected></option>'
<%for i=1 to 12%>
			xHTML_Torikeshi = xHTML_Torikeshi + '<option value=<% = right("0" & i,2) %>><% = i %></option>'
<%next%>
xHTML_Torikeshi = xHTML_Torikeshi + '</select>月'
xHTML_Torikeshi = xHTML_Torikeshi + '<select name=selDay style=WIDTH: 40px onchange=csGetDayname();>'
xHTML_Torikeshi = xHTML_Torikeshi + '<option selected></option>'
<%for i=1 to 31%>
	xHTML_Torikeshi = xHTML_Torikeshi + '<option value=<% = right("0" & i,2) %>><% = i %></option>'
<%next%>
xHTML_Torikeshi = xHTML_Torikeshi + '</select>日<font id=WeekName></font></td></tr><tr>'
xHTML_Torikeshi = xHTML_Torikeshi + '<td bgcolor=<% = GC_TABLE_TITLE %> nowrap><font color=white>入金方法</font></td>'
xHTML_Torikeshi = xHTML_Torikeshi + '<td bgcolor=<% = GC_TABLE_FIELD %> nowrap><select size=1 name=hidNyukinHouhou style=WIDTH:70px>'	
xHTML_Torikeshi = xHTML_Torikeshi + '<option selected></option><option value=0>振込</option><option value=1>現金</option>'
xHTML_Torikeshi = xHTML_Torikeshi + '<option value=2>小切手</option><option value=3>手形</option><option value=4>相殺</option>'
xHTML_Torikeshi = xHTML_Torikeshi + '</select></tr><tr><td bgcolor=<% = GC_TABLE_TITLE %> nowrap>'	
xHTML_Torikeshi = xHTML_Torikeshi + '<font color=white>伝票番号</font></td><td bgcolor=<% = GC_TABLE_FIELD %> nowrap>'
xHTML_Torikeshi = xHTML_Torikeshi + '<INPUT type=text name=txtDenpyoNo style=WIDTH:65px;text-align:right maxlength=8></td>'
xHTML_Torikeshi = xHTML_Torikeshi + '</tr></table>'	
function ChgHTML(xInt){
	if (xInt == 1){
		divHTML.innerHTML = xHTML_Keshikomi;
	}else{
		divHTML.innerHTML = xHTML_Torikeshi;}
}
function SetTokuisaki(){
	frmKensaku.hidTokuisakiCd.value = frmKensaku.hidTokuisakiCd.value;
	frmKensaku.hidTokuisakiNm.value = frmKensaku.hidTokuisakiCd.options[frmKensaku.hidTokuisakiCd.selectedIndex].text; 
}
var xNowDate=<%=left(cfSetDatetime(),4) & mid(cfSetDatetime(),6,2) & mid(cfSetDatetime(),9,2)%>;
function Kensaku(){
	if (frmKensaku.radKeshikomi.checked == true){
	//消込検索
		frmKensaku.hidPhase.value = 3;
		frmKensaku.hidKensaku.value = 0;
		frmKensaku.submit();
	}else{
	//取消検索
		if (frmKensaku.selYear.value!='' || frmKensaku.selMonth.value!='' || frmKensaku.selDay.value!=''){
			<% csChkDate "frmKensaku.selYear","frmKensaku.selMonth","frmKensaku.selDay" %>
			if (eval(xNowDate) < eval(frmKensaku.selYear.value + frmKensaku.selMonth.value + frmKensaku.selDay.value)){
				alert("本日以降の日付は入力できません");
				frmKensaku.selYear.focus();
				return false;}
			frmKensaku.hidNyukinbi.value = frmKensaku.selYear.value + '/' + frmKensaku.selMonth.value + '/' + frmKensaku.selDay.value;
		}else{
			frmKensaku.hidNyukinbi.value = '';}
		//伝票番号
		<% csIsCode "frmKensaku.txtDenpyoNo"%>
		frmKensaku.hidKensaku.value = 1;
		frmKensaku.submit();
	}
}
-->
</script>
</head>
<body onLoad=ChgHTML(1);SetTokuisaki();>
<form action="meisai_top.asp" method="post" name="frmKensaku" target="fraMeisai_Top">
<table WIDTH="100%" HEIGHT="90%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0"><tr><td>
<table BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = GC_TABLE_BORDERCOLOR %>" 
bordercolordark="<% = GC_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GC_TABLE_BORDERCOLORLIGHT %>"><tr>
	<td bgcolor="<% = GC_TABLE_TITLE %>" width="100px" nowrap>
		<font color="white">検索条件</font></td>
	<td bgcolor="<% = GC_TABLE_FIELD %>" width="210px" nowrap>
		<INPUT type="radio" name=radKeshikomi checked onclick="ChgRadio(1);">消込
		<INPUT type="radio" name=radTorikeshi onclick="ChgRadio(2);">取消</td></tr><tr>
	<td bgcolor="<% = GC_TABLE_TITLE %>" nowrap>
		<font color="white">得意先名</font></td>
	<td bgcolor="<% = GC_TABLE_FIELD %>" nowrap>
	<select size="1" name="hidTokuisakiCd" style="WIDTH:210px" onChange="SetTokuisaki();">
	<option value="<%=agstrHyojiTbl(0,0)%>" selected><%=agstrHyojiTbl(1,0)%></option><%
	for i=1 to ubound(agstrHyojiTbl,2)%>
		<option value="<%=agstrHyojiTbl(0,i)%>"><%=agstrHyojiTbl(1,i)%></option><%
	next%>
	</select></td></table><div id="divHTML"></div></tr></td></table>
<input type="hidden" name="hidNyukinbi">
<input type="hidden" name="hidKensaku">
<input type="hidden" name="hidTokuisakiNm">
<input type="hidden" name="hidHonbuFlg" value="<%=agstrHonbuFlg%>">
<input type="hidden" name="hidPhase">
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