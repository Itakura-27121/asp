<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : list.asp
'*  機能概要    : 発注履歴の検索画面を作成
'*  備考        :
'*  更新履歴    : 2002/09/05 Ver 001 版数を001とする  by 柴田
'*              : Rev 21.12.22 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//曜日名表示
function afGetYoubiFrom()
{
csFuncGetDayname(document.frmSearch.Fyear,document.frmSearch.Fmonth,document.frmSearch.Fday,YoubiFrom);
}

function afGetYoubiTo()
{
csFuncGetDayname(document.frmSearch.Tyear,document.frmSearch.Tmonth,document.frmSearch.Tday,YoubiTo);				
}

function afKensakuChk()
{
	var asintJokenFlg = frmSearch.hidJokenFlg.value;
	//年
	if(asintJokenFlg== "1"){
	  if(csFuncChkDate(document.frmSearch.Fyear,document.frmSearch.Fmonth,document.frmSearch.Fday)==false)
	  {return false};
	  if(csFuncChkDate(document.frmSearch.Tyear,document.frmSearch.Tmonth,document.frmSearch.Tday)==false)
	  {return false};
	  if(csFuncDatecompare(document.frmSearch.Fyear,document.frmSearch.Fmonth,document.frmSearch.Fday,document.frmSearch.Tyear,document.frmSearch.Tmonth,document.frmSearch.Tday)==false)
	  {return false};
	  return true
	}else{
	//月	
	  if(csFuncChkDate(document.frmSearch.Fyear,document.frmSearch.Fmonth,document.frmSearch.Fday)==false)
	  {return false};		
	  return true
}
}

//-->
<% Call csFuncGetDayname 
   Call csFuncChkDate
   Call csFuncDatecompare %>
</script>
</head>

<%
	Dim agstrTenpoMData()		'店舗Mデータ
	Dim agstrTblData()			'検索結果データ
	Dim aglngRcdNum				'レコードナンバー
	Dim aglngTotalData			'検索データ総数
	Dim agblnResultFlg			'検索結果フラグ
	
	Dim aglngKigyoCd			'引継企業コード
	dim agstrUserId				'引継ﾕｰｻﾞID
	Dim aglngHyojiKensu			'検索結果表示件数
	Dim agstrFrom				'検索FROM
	Dim agstrTo					'検索To
	Dim aglngShiiresakiCd		'仕入先コード	
	
	'メイン
	call Main

	call csOpenTenpoSubWin
	

Sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub

	'引継情報を変数に格納
	aglngKigyoCd = Session("wk_ComCD")
	agstrUserId = Session("LogonID")

	'店舗マスタを検索し、データを配列に格納
	if afSelect_TenpoM() = false then exit sub
	
	call asMakeMonth()
%>
	<body onload="afInnerHTML(1);frmSearch.hidJokenFlg.value = 1;document.frmSearch.selHyoujiKensuList.focus();">
	<form action="meisai.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
	<input type="hidden" name="hidKigyoCd" value="<%=aglngKigyoCd%>">
	<input type="hidden" name="hidKensakuhoukou" value="0">
	<input type="hidden" name="hidJokenFlg">	
	<table align="center" width="100%" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
<%	'検索結果表示件数%>
		<tr>
			<td NOWRAP WIDTH="65px" bgcolor="<% = ORDER_TABLE_TITLE %>" >
			   <font color="white">表示件数</font>
			</td>
			<td NOWRAP WIDTH="270px" bgcolor="<% = ORDER_TABLE_FIELD %>" >
				<select id="selHyoujiKensuList" name="selHyoujiKensuList" style="WIDTH:45px">
					<option value=5>5</option>
					<option value=10 selected>10</option>
					<option value=15>15</option>
					<option value=20>20</option>
					<option value=25>25</option>
					<option value=25>31</option>
				</select>
				<font style="HEIGHT:100%; WIDTH: 111px" align="left">件</font>
				<input type="button" value="入力リセット" style="WIDTH: 90px" id="reset1" name="resClear" onclick="reset();afInnerHTML(1);frmSearch.hidJokenFlg.value = 1;">
			</td>
		</tr>
		<tr>
			<td NOWRAP WIDTH="65px" bgcolor="<% = ORDER_TABLE_TITLE %>" >
			    <font color="white">検索条件</font>
			</td>
			<td NOWRAP WIDTH="270px" bgcolor="<% = ORDER_TABLE_FIELD %>">
			    <input type="radio" value="1" name="rdoJyoken" onclick="afInnerHTML(1);frmSearch.hidJokenFlg.value = 1;" checked>日別
			    <input type="radio" value="2" name="rdoJyoken" onclick="afInnerHTML(2);frmSearch.hidJokenFlg.value = 2;">店舗別
			</td>
		</tr></table>

	     <span id="idTaisyo"></span>
		
	</form>
	</body>
	</html>

<%
end sub
%>

<%
function afSelect_TenpoM()
'************************************************************************
'*  関数名　　: Sub afSelect_TenpoM() 
'*  版数　　　: 001
'*  機能概要　: 検索条件部の店舗名データセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/02/28 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apTenpoTotalData	'店舗マスタ取得件数

	afSelect_TenpoM = false

	'HTML作成		
	xStr = "SELECT 店舗CD,店舗名称 FROM M_店舗 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd
	xStr = xStr & " ORDER BY 店舗CD"

	'検索データの取得
	agblnResultFlg = cfMkArraySearchData(xStr,apTenpoTotalData,agstrTenpoMData,True)
		
	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML_TenpoNM(SQL_DATA_NONE)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML_TenpoNM(SQL_NG)
		exit function
	end select

	afSelect_TenpoM = true
	
end function
%>

<%
Sub asErrorHTML_TenpoNM(apintErrorNumber)
'************************************************************************
'*  関数名　　: Sub asErrorHTML_TenpoNM() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: apintErrorNumber:エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/01/22 Ver 001 版数を001とする  by 中本
'************************************************************************

	'HTML作成
%>
	<script language="JavaScript">
	<!--
	function asTenpoM_NONE_HTML(apintError)
	{
		if (apintError == <%= SQL_DATA_NONE%>) { 
			parent.location.href="data_none.asp?xMsg=店舗マスタにデータがありませんでした";
		}else{
			parent.location.href="data_none.asp?xMsg=データベースエラー(管理者に問い合わせてください)";
		}
	}
	-->
	</script>
	<body onload="asTenpoM_NONE_HTML(<%=apintErrorNumber%>);">
	</body>
	</html>
<%	
end sub
%>

<%
Sub asMakeMonth()
'************************************************************************
'*  関数名      : Sub asMakeMonth() 
'*  機能概要    : 日付HTML作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2002/09/05 Ver 001 版数を001とする  by 柴田
'*              : Rev 21.12.22 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
Dim apintIdx
Dim aplngIdx	'ループカウンタ
%>
<script Language="JavaScript">
<!--
function afInnerHTML(apFlg)
{
//apFlg=1･･･日別
//apFlg=2･･･店舗別
var apstrHTML;
var apOnclick;
var strControl;
	//対象日FROM
    if (apFlg ==1){
		apOnclick="onclick='afGetYoubiFrom();afGetYoubiTo();'";
		frmSearch.selHyoujiKensuList.disabled=false;
	}else{
		apOnclick="onclick='afGetYoubiFrom();'";
		frmSearch.selHyoujiKensuList.disabled=true;
	}
		apstrHTML ="<table align='center' width='100%' BORDER='1' CELLSPACING='1' CELLPADDING='2' bordercolor='<% = ORDER_TABLE_BORDERCOLOR %>' bordercolordark='<% = ORDER_TABLE_BORDERCOLORDARK %>' bordercolorlight='<% = ORDER_TABLE_BORDERCOLORLIGHT %>'>"
				   + "<tr>"
				   + "<td NOWRAP WIDTH='65px' bgcolor='<% = ORDER_TABLE_TITLE %>' >"
				   + "<font color='white'>発注日</font>"
				   + "</td>"
				   + "<td NOWRAP WIDTH='270px' bgcolor='<% = ORDER_TABLE_FIELD %>'>"
	               + "<select size='1' name='Fyear' style='HEIGHT: 20px; WIDTH: 55px' " + apOnclick + ">";
		<%	for apintIdx = cint(left(now,4)) -1 to cint(left(now,4))  
		    if apintIdx = cint(left(now,4)) then %>
			apstrHTML = apstrHTML + "<option value='<% = apintIdx %>' selected><%=apintIdx%></option>";
		<% else %>
			apstrHTML = apstrHTML + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
		<% end if %>
		<%	next %>	
		apstrHTML = apstrHTML + "</select>&nbsp;年&nbsp;";
		apstrHTML = apstrHTML + "<select name='Fmonth' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + apOnclick + ">";
		<%	for apintIdx = 1 to 12
		    if apintIdx = cint(mid(now,6,2)) then %>
		apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>' selected><%=apintIdx%></option>";	
		<% else %>
		apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
		<% end if %>
		<%	next
		%>	
		apstrHTML = apstrHTML + "</select>&nbsp;月&nbsp;";
		apstrHTML = apstrHTML + "<select name='Fday' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + apOnclick + ">";
		<%	for apintIdx = 1 to 31%>	
		if (apFlg ==1){
		<% if cint(apintIdx) = 1 then %>
		apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>' selected><%=apintIdx%></option>";
		<% else %>
		apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
		<% end if %>
		}else{
		<% if apintIdx = cint(mid(now,9,2)) then %>
		apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>' selected><%=apintIdx%></option>";
		<% else %>
		apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
		<% end if %>
		}
				<%	next
				%>	apstrHTML = apstrHTML + "</select>&nbsp;日&nbsp;<font id='YoubiFrom'></font>";
    if (apFlg ==1){
	apstrHTML = apstrHTML + "&nbsp;～　<br>";
	
	//対象日TO
	apstrHTML = apstrHTML + "<select size='1' name='Tyear' style='HEIGHT: 20px; WIDTH: 55px' " + apOnclick + ">";
		<%	for apintIdx = cint(left(now,4)) -1 to cint(left(now,4))  
		    if apintIdx = cint(left(now,4)) then %>
			apstrHTML = apstrHTML + "<option value='<% = apintIdx %>' selected><%=apintIdx%></option>";
		<% else %>
			apstrHTML = apstrHTML + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
		<% end if %>
		<%	next %>	
		apstrHTML = apstrHTML + "</select>&nbsp;年&nbsp;";

		apstrHTML = apstrHTML + "<select name='Tmonth' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + apOnclick + ">";
		<%	for apintIdx = 1 to 12
		    if apintIdx = cint(mid(now,6,2)) then %>
		apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>' selected><%=apintIdx%></option>";	
		<% else %>
		apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
		<% end if %>
	<%	next
		%>	
			apstrHTML = apstrHTML + "</select>&nbsp;月&nbsp;";
			apstrHTML = apstrHTML + "<select name='Tday' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + apOnclick + ">";
		<%	for apintIdx = 1 to 31
		    if apintIdx = cint(mid(now,9,2)) then %>
		apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>' selected><%=apintIdx%></option>";
		<% else %>
		apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
		<% end if %>
				<%	next
				%>	apstrHTML = apstrHTML + "</select>&nbsp;日&nbsp;<font id='YoubiTo'></font>";
            }
			apstrHTML =apstrHTML + "</td>";
			apstrHTML =apstrHTML + "</tr>";
			
	if (apFlg==1){
			apstrHTML =apstrHTML + "<tr>";
			apstrHTML =apstrHTML + "<td NOWRAP WIDTH='65px' bgcolor='<% = ORDER_TABLE_TITLE %>' >";
			apstrHTML =apstrHTML + "<font color='white'>店舗名</font>";
			apstrHTML =apstrHTML + "</td>";
			apstrHTML =apstrHTML + "<td NOWRAP WIDTH='270px' bgcolor='<% = ORDER_TABLE_FIELD %>' >";
			apstrHTML =apstrHTML + "<select id='selTenpoList' name='selTenpoList' style='WIDTH:160px'>";
			apstrHTML =apstrHTML + "<option value='NOSELECT'>選択無し</option>";
            <% for aplngIdx = 0 to ubound(agstrTenpoMData,2)  
			%>
			apstrHTML =apstrHTML + "<option value='<% = agstrTenpoMData(0,aplngIdx) %>'><% = agstrTenpoMData(1,aplngIdx) %></option>";
			<%		
			next
			%>
			strControl = 'frmSearch.selTenpoList';
			apstrHTML =apstrHTML + "</select>";
			apstrHTML =apstrHTML + "<INPUT type='button' value='店舗検索' id=btnSearchTenpo name=btnSearchTenpo style='WIDTH: 90px' onclick=csOpenTenpoSubWin('frmSearch.selTenpoList',<%=aglngKigyoCd%>)>";
		    apstrHTML =apstrHTML + "</td>";
			apstrHTML =apstrHTML + "</tr>";
			apstrHTML =apstrHTML + "</table>";
			idTaisyo.innerHTML=apstrHTML;
			afGetYoubiFrom();
			afGetYoubiTo();

		}else{
			apstrHTML =apstrHTML + "</table>";
			idTaisyo.innerHTML=apstrHTML;
			afGetYoubiFrom();

		}
	}

-->
</script>
<%
end sub
%>