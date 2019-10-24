<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ﾌｧｲﾙ名		    : kesaku.asp
'*  版数			: 001
'*  機能概要		: 検索画面を表示
'*  備考			:
'*  更新履歴　　	: 2004/12/06 Ver 001 版数を001とする  by 元野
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
-->
</script>
</head>

<%
'変数宣言
Dim aglngKigyoCd				'所属企業ｺｰﾄﾞ
Dim Kbn
Dim agintError					'ｴﾗｰ処理ｺｰﾄﾞ

Dim agstrSysDate				'ｼｽﾃﾑ日付
Dim agstrDateN_F				'対象期間FROM
Dim agstrDateN_T				'対象期間TO
Dim agstrDateG_F				'対象期間月度FROM
Dim agstrDateG_T				'対象期間月度TO

Dim agstrDateP_F				'対象期間先月度FROM
Dim agstrDateP_T				'対象期間先月度TO


Dim agintIndex					'ｶｳﾝﾀ

Dim agintKBN					'店舗区分
Dim agstrTenpoDataTbl()			'店舗保存配列
Dim agstrTenpoDataCnt			'店舗保存配列・件数
Dim agstrTenpoData				'全店舗ｺｰﾄﾞ格納文字列
DIm strFlg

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
'*  更新履歴　: 2001/07/25 Ver 001 版数を001とする  by 林田
'************************************************************************
	
	aglngKigyoCd   = Session("wk_ComCD")
	
	'検索条件の店舗ﾃﾞｰﾀ取得
	if (afGetTenpo=false) then
		call asErrorHTML
		exit sub
	end if
	
	'検索条件の日付ﾃﾞｰﾀ取得
	if (afGetHiduke=false) then
		call asErrorHTML
		exit sub
	end if
	
	call asMakeMonth

	'HTML作成
	call asMakeHTML
	
End Sub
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
'*  更新履歴　: 2001/07/25 Ver 001 版数を001とする  by 林田
'************************************************************************
	Dim apstrSql				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
	Dim apstrNendo	
	Dim apstrbefore
	
	afGetHiduke = false

	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	agstrSysDate=Format(now,"yyyy/mm/dd")
	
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
'*  更新履歴　: 2001/07/25 Ver 001 版数を001とする  by 林田
'************************************************************************
Dim apstrSql		'SQL文
Dim aplngTenpoCd	'店舗ｺｰﾄﾞ
Dim aplngIndex		'ﾙｰﾌﾟｶｳﾝﾀ

	afGetTenpo = false
	
	aplngTenpoCd = Session("wk_BrcCD")

	'店舗ｺｰﾄﾞが本部か店舗か判断	
	apstrSql = "SELECT 店舗区分 FROM M_店舗" & _
			   " WHERE 店舗CD=" & aplngTenpoCd & " and 企業CD = " & aglngKigyoCd 
 
	Select Case cfGetSearchData(apstrSql,agintKBN,true)
	case SQL_NG
	'ｴﾗｰ
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 2
		exit function
	case SQL_SUCCESS
	end select
	
	'店舗ﾏｽﾀからﾃﾞｰﾀ取得
	'店舗区分が「店舗」のみ
	apstrSql = " SELECT 店舗CD,店舗名称" & _
			   " FROM M_店舗" & _
			   " WHERE 企業CD=" & aglngKigyoCd & _
			   " AND 店舗区分=0"
			   
	'自店舗の店舗区分が「本部」の場合のみ全店舗表示
	if agintKBN = "0" then
		apstrSql = apstrSql & _
				   " AND 店舗CD=" & aplngTenpoCd
	end if

	apstrSql = apstrSql & _
		   " ORDER BY 店舗CD" 
	
	select case cfMkArraySearchData(apstrSql,agstrTenpoDataCnt,agstrTenpoDataTbl,True)
	case SQL_NG
	'ｴﾗｰ
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 2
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
'*  更新履歴　: 2001/09/17 Ver 001 版数を001とする  by 宮城
'************************************************************************
dim apintIdx
dim apintyyyy
dim apintmm
dim apintd
dim apdate

	apintyyyy=DatePart("yyyy",agstrSysDate)
	apintmm=DatePart("m",agstrSysDate)
	apintd=DatePart("d",agstrSysDate)

%>
	<!--HTML本文開始-->
	<body onload="afGetYoubi();"> 
	<form action="meisai.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraMeisai">
	<!--検索条件ヘッダ-->
	<table ALIGN="center" WIDTH="350px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">

    <tr>
		<td WIDTH="60px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
			<font color="white">売上日</font>
		</td>
		
			<td WIDTH="230px" noWrap HEIGHT="20px" noWrap bgcolor="<% = SELL_TABLE_FIELD %>">
			<!--年セット-->
			<select size="1" name="Taisyo_Year" style="HEIGHT: 22px; WIDTH: 55px" onchange="afGetYoubi();">
<%			
			for apintIdx = apintyyyy-URIAGE_YEARRANGE to apintyyyy
				if cint(apintIdx) = cint(apintyyyy) then %>
				    <option selected value=<%=apintIdx%>><%=apintIdx%></option>
<%				else %>        
			        <option value=<%=apintIdx%>><%=apintIdx%></option>
<%				end if
			next 
%>
			</select>年
		<!--月セット-->
			<select size="1" name="Taisyo_Month" style="HEIGHT: 22px; WIDTH: 40px" onchange="afGetYoubi();">>
<%
			for apintIdx = 1 to  12
				if cint(apintIdx) = cint(apintmm) then %>
				    <option selected value=<%=cfZeroFmt(apintIdx,2)%>><%=apintIdx%></option>
<%				else %>        
			        <option value=<%=cfZeroFmt(apintIdx,2)%>><%=apintIdx%></option>
<%				end if
			next 
%>
			</select>月			
		<!--日セット-->
			<select size="1" name="Taisyo_Day" style="HEIGHT: 22px; WIDTH: 40px" onchange="afGetYoubi();">>
<%
			for apintIdx = 1 to  31
				if cint(apintIdx) = cint(apintd) then  %>
				    <option selected value=<%=cfZeroFmt(apintIdx,2)%>><%=apintIdx%></option>
<%				else  %>        
			        <option value=<%=cfZeroFmt(apintIdx,2)%>><%=apintIdx%></option>
<%				end if
			next 
%>
			</select>日&nbsp;<font id="Youbi"></font></td>
	</tr>
		</td>
	
	<% if agintkbn = "1" then %>
		<tr>
			<td width="60px" nowrap bgcolor="<% = SELL_TABLE_TITLE %>">
				<font color="white">店舗名</font>
			</td>
			<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
				<select name="selTenpo" style="WIDTH: 180px">
				<%
				for apintIdx=0 to agstrTenpoDataCnt-1
				%>
				<option value="<% = agstrTenpoDataTbl(0,apintIdx)%>"><% = agstrTenpoDataTbl(1,apintIdx) %></option>
				<%
				next
				%>
				</select>	
			</td>
		</tr>
	
	<% else %>
		<input type="hidden" name="selTenpo" value="<%=Session("wk_BrcCD")%>">
	
	<% end if %>
	</tr>
		<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" ALIGN="center" colspan="3">
		<input type="button" value="入力リセット" style="WIDTH: 100px"  id="reset1" name="btnReset" onclick="reset();afGetYoubi();">
		</td>
	</tr>
	</table>
	
		<input type="hidden" name="hidSysYear" value="<% = DatePart("yyyy",now) %>">
		<input type="hidden" name="hidSysMonth" value="<% = DatePart("m",now) %>">
		<input type="hidden" name="hidSysDay" value="<% = DatePart("d",now) %>">
	</form>
	</body>
	</html>
<%
End Sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/25 Ver 001 版数を001とする  by 林田
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		//top.location.href = "error.asp?errorCd=<% = agintError %>";
		parent.location.href = "error.asp?errorCd=<% = agintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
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
'*  更新履歴　: 2001/09/17 Ver 001 版数を001とする  by 宮城
'************************************************************************

%>
<script Language="JavaScript">
<!--
//対象日チェック
function afTaisyobiChk()
{
	//システム日付以降はエラー
	if (afSysDateCompare(document.frmKensaku.Taisyo_Year,document.frmKensaku.Taisyo_Month,document.frmKensaku.Taisyo_Day)==false){return false};
	<%csChkDate "parent.fraKensaku.frmKensaku.Taisyo_Year","parent.fraKensaku.frmKensaku.Taisyo_Month","parent.fraKensaku.frmKensaku.Taisyo_Day"%>	 
	return true;
}

//曜日名表示
function afGetYoubi(){
	<% csGetDayname "document.frmKensaku.Taisyo_Year", _
					"document.frmKensaku.Taisyo_Month", _
					"document.frmKensaku.Taisyo_Day","Youbi" %>
	return true;
}

//システム日付大小比較チェック
function afSysDateCompare(xYear,xMonth,xDay)
{
	var xSysYear = document.frmKensaku.hidSysYear.value;
	var xSysMonth = document.frmKensaku.hidSysMonth.value;
	var xSysDay = document.frmKensaku.hidSysDay.value;
	var xGetDate
	var xSysDate;
	var xTaisyo;
	
	//システム月のフォーマット
	xSysDate = xSysYear;
	if (xSysMonth.length == 1){
		xSysDate = xSysDate + "0" + xSysMonth;
	}else{
		xSysDate = xSysDate + xSysMonth;
	}
	
	//システム日のフォーマット
	if (xSysDay.length == 1){
		xSysDate = xSysDate + "0" + xSysDay;
	}else{
		xSysDate = xSysDate + xSysDay;
	}
	
	//対象月のフォーマット
	xTaisyo = xYear.value;
	if (xMonth.value.length == 1){
		xTaisyo = xTaisyo + "0" + xMonth.value;
	}else{
		xTaisyo = xTaisyo + xMonth.value;
	}
	
	//対象日のフォーマット
	if (xDay.value.length == 1){
		xTaisyo = xTaisyo + "0" + xDay.value;
	}else{
		xTaisyo = xTaisyo + xDay.value;
	}
	//大小比較
	if (eval(xTaisyo) > eval(xSysDate)){
		alert("今日の日付以降は入力できません");
		return false;
	}
	return true;
}

//-->
</script>

<%
end sub
%>
