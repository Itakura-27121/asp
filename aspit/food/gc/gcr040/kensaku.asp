<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 002
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/10/24 Ver 001 版数を001とする  by にしむら
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GC_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//曜日名表示
function afGetYoubi_Fr()
{
	<% csGetDayname "document.frmKensaku.Taisho_Year_Fr","document.frmKensaku.Taisho_Month_Fr","document.frmKensaku.Taisho_Day_Fr","Youbi_Fr" %>
	return true;
}
function afGetYoubi_To()
{
	<% csGetDayname "document.frmKensaku.Taisho_Year_To","document.frmKensaku.Taisho_Month_To","document.frmKensaku.Taisho_Day_To","Youbi_To" %>
	return true;
}
//年月チェック(プレビューボタン押下時)
function afNengetuChk()
{
	var apstrChkDate;
	var apstrYF;
	var apstrYT;

		//対象年月日(From,To)妥当チェック
		<% csChkDate "frmKensaku.Taisho_Year_Fr", "frmKensaku.Taisho_Month_Fr", "frmKensaku.Taisho_Day_Fr" %>
		<% csChkDate "frmKensaku.Taisho_Year_To", "frmKensaku.Taisho_Month_To", "frmKensaku.Taisho_Day_To" %>
				     
		//対象年月日(From,To)大小比較チェック
		<% csDatecompare "frmKensaku.Taisho_Year_Fr", "frmKensaku.Taisho_Month_Fr", "frmKensaku.Taisho_Day_Fr", _
						 "frmKensaku.Taisho_Year_To","frmKensaku.Taisho_Month_To","frmKensaku.Taisho_Day_To" %>		
		//システム日付以降はエラー
		if (afSysDateCompare(document.frmKensaku.Taisho_Year_To,document.frmKensaku.Taisho_Month_To,document.frmKensaku.Taisho_Day_To)==false){return false};
	return true;
}

//システム日付大小比較チェック
function afSysDateCompare(xYear,xMonth,xDay)
{
	var xSysDate = document.frmKensaku.hidSysDate.value;
	var xTaisyoTo;
	
	//対象月TOのフォーマット
	xTaisyoTo = xYear.value;
	if (xMonth.value.length == 1){
		xTaisyoTo = xTaisyoTo + "0" + xMonth.value;
	}else{
		xTaisyoTo = xTaisyoTo + xMonth.value;
	}
	
	//対象日TOのフォーマット
	if (xDay.value.length == 1){
		xTaisyoTo = xTaisyoTo + "0" + xDay.value;
	}else{
		xTaisyoTo = xTaisyoTo + xDay.value;
	}

	//大小比較
	if (eval(xTaisyoTo) > eval(xSysDate)){
		alert("今日の日付以降は入力できません");
		return false;
	}
	return true;
}

-->

</script>
</head>

<%
'変数宣言
Dim aglngKigyoCd			'所属企業コード
Dim aglngTenpoCd			'所属店舗コード
Dim agstrTenpoNm			'所属店舗名
Dim agintTenpoKbn			'店舗区分【0：店舗 1：本部】
Dim agstrTenpoDataTbl()		'店舗名保存配列
Dim agintTenpoDataCnt		'店舗名保存配列・件数

Dim agstrDateN_F			'対象期間TO
Dim agstrDateN_T			'対象期間TO
Dim agstrDateG_F			'対象期間月度FROM
Dim agstrDateG_T			'対象期間月度TO
Dim agstrKessanD			'決算日
Dim agstrKessanM			'決算月
dim agintNendoFlg
dim agstrNendo
dim agintGetudoFlg
dim agstrGetudo

Dim agintError				'エラー処理コード
Dim i						'カウンタ
Dim agstrSysDate			'システム日付
Dim agstrSql				'SQL文

	call asMain()

%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: sub asMain()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/10/24 Ver 001 版数を001とする  by にしむら
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub

	aglngKigyoCd = Session("wk_ComCD")		'企業CD
	aglngTenpoCd = Session("wk_BrcCD")		'店舗CD
	agstrTenpoNm = Session("wk_BrcName")	'店舗名

	'①検索条件の締め日取得
	if Not (afGetSimebi()) then
		call asErrorHTML
		exit sub
	end if

	'②店舗区分
	if Not (afGetTenpoKbn()) then
		call asErrorHTML
		exit sub
	end if

	'③本部の場合のみ店舗マスタの情報取得
	if (agintTenpoKbn = "1") then

		'店舗マスタ
		if Not (afGetTenpo()) then
			call asErrorHTML
			exit sub
		end if
	
	end if
	
	'HTML作成
	call asMakeHTML
	
End Sub
%>

<%
function afGetSimebi()
'************************************************************************
'*  関数名　　: function afGetSimebi() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の締め日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/24 Ver 001 版数を001とする  by にしむら
'************************************************************************
	Dim apstrSql				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
    dim i
	
	afGetSimebi = false
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)
	
	'決算月・決算日を抽出
	apstrSql = " SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業" & _
			   " WHERE 企業CD=" & aglngKigyoCd

	Select Case cfMkArraySearchData(apstrSql,apintKensu,apstrData,true)
	case SQL_NG
	'ｴﾗｰ
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 1
		exit function
	case SQL_SUCCESS
	end select
		
	'決算日を求める
	agstrKessanD = right("00" & apstrData(1,0),2) '決算日
	agstrKessanM = right("00" & apstrData(0,0),2) '決算月
	agintNendoFlg = apstrData(2,0)	'年度ﾌﾗｸﾞ
	agintGetudoFlg = apstrData(3,0)	'月度ﾌﾗｸﾞ
	
	'月度を検索
	agstrGetudo=cfChangeNengetudo(agstrSysDate,agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg)

	'年度を検索
	agstrNendo= left(agstrGetudo,4)
	
	call csChangeNendo(left(agstrGetudo,4),right("00" & agstrKessanM,2),right("00" & agstrKessanD,2),agintNendoFlg,agintGetudoFlg,agstrDateN_F,agstrDateN_T)
	call csChangeGetudo(agstrGetudo,right("00" & agstrKessanM,2),right("00" & agstrKessanD,2),agintNendoFlg,agintGetudoFlg,agstrDateG_F,agstrDateG_T)

	afGetSimebi = true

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
'*  更新履歴　: 2001/10/24 Ver 001 版数を001とする  by にしむら
'************************************************************************
Dim apintYear_First		'年始め
Dim apintYear_Last		'年終り
Dim apintMonth_First	'月始め
Dim apintMonth_Last		'月終り
Dim apintDay_First		'日始め
Dim apintDay_Last		'日終り

Dim aplngDate			
Dim aplngIdx			'ループカウンタ
Dim apintYear			'開始年
	
	'開始年取得
	apintYear = DatePart("yyyy",dateadd("yyyy",-4,agstrDateG_T))	
	
	'-----年始め
	apintYear_First  = DatePart("yyyy",agstrDateG_F)								
	'-----月始め
	apintMonth_First  = DatePart("m",agstrDateG_F)						
	'-----日始め(決算日+1)
	apintDay_First = DatePart("d",agstrDateG_F)	
	
	'-----年終り(システム年)
	apintYear_Last = DatePart("yyyy",agstrSysDate)	
	'-----月終り(システム月)
	apintMonth_Last =  DatePart("m",agstrSysDate)			
	'-----日終り(システム日)
	apintDay_Last = DatePart("d",agstrSysDate)	
	
%>
	<!--HTML本文開始-->
	<body onload="frmKensaku.Taisho_Year_Fr.focus();afGetYoubi_Fr();afGetYoubi_To();">
	<form action="crw.asp" method="post" name="frmKensaku" target="fraPreview" onsubmit="return false">
	
	<!--検索条件ヘッダ-->
	<table align=center height="100%" width="100%">
	<tr><td>

	<!--検索条件-->
	<table WIDTH="300px" BORDER="1" CELLSPACING="1" CELLPADDING="0" align=center
		bordercolor="<% = GC_TABLE_BORDERCOLOR %>" 
		bordercolordark="<% = GC_TABLE_BORDERCOLORDARK %>" 
		bordercolorlight="<% = GC_TABLE_BORDERCOLORLIGHT %>">
		
	<!--入金日-->
	<tr height="20px">
		
		<TD WIDTH="60px" bgcolor="<% = GC_TABLE_TITLE %>" nowrap rowspan="2" >
			<FONT color="white">入金日</FONT>
		</TD>
		
		<td noWrap HEIGHT="20px" bgcolor=<% = GC_TABLE_FIELD %> >
			<!--年From-->
			<select size="1" name="Taisho_Year_Fr" style="HEIGHT: 20px; WIDTH: 55px" onChange="afGetYoubi_Fr();">
			<%
			for aplngIdx = apintYear to  apintYear + 4
				if aplngIdx = apintYear_First then	'システム年か？%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			年
				
			<!--月From-->
			<select size="1" name="Taisho_Month_Fr" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubi_Fr();">
			<%
			for aplngIdx = 1 to  12
		
				if aplngIdx = apintMonth_First then	'システム月か？%>
					<option value="<%= right("00" & aplngIdx,2)%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=right("00" & aplngIdx,2)%>"><%=aplngIdx%></option><%
				end if
			next 
			%>
			</select>
			月
				
			<!--日From-->
			<select size="1" name="Taisho_Day_Fr" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubi_Fr();">
			<%
			for aplngIdx = 1 to  31
				if aplngIdx = apintDay_First then	%>
					<option value="<%=right("00" & aplngIdx,2)%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=right("00" & aplngIdx,2)%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			日
			<FONT id="Youbi_Fr"></FONT>～
		</td>
	</TR>
	<TR>
		<td noWrap HEIGHT="20px" bgcolor=<% = GC_TABLE_FIELD %> >
			<!--年To-->
			<select size="1" name="Taisho_Year_To" style="HEIGHT: 20px; WIDTH: 55px" onChange="afGetYoubi_To();">
			<%
			for aplngIdx = apintYear to  apintYear + 4
				if aplngIdx = apintYear_Last then %>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			年
				
			<!--月To-->
			<select size="1" name="Taisho_Month_To" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubi_To();">
			<%
			for aplngIdx = 1 to  12
		
				if aplngIdx = apintMonth_Last then %>
					<option value="<%= right("00" & aplngIdx,2)%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=right("00" & aplngIdx,2)%>"><%=aplngIdx%></option><%
				end if
			next 
			%>
			</select>
			月
				
			<!--日To-->
			<select size="1" name="Taisho_Day_To" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubi_To();">
			<%
			for aplngIdx = 1 to  31
				if aplngIdx = apintDay_Last then	%>
					<option value="<%=right("00" & aplngIdx,2)%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=right("00" & aplngIdx,2)%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			日
			<FONT id="Youbi_To"></FONT>
		</TD>
	</tr>
<%
	'本部
	if (agintTenpoKbn = "1") then
%>

	<tr>
		<td WIDTH="80px" bgcolor="<% = GC_TABLE_TITLE %>" nowrap>
			<font color="white">店舗名</font>
		</td>
		<td nowrap bgcolor="<% = GC_TABLE_FIELD %>" colspan="2">
			<select name="selTenpo" style="WIDTH: 270px" multiple size="3">
				<option selected value="0">選択無し</option>
			<%
				for i=0 to agintTenpoDataCnt-1
			%>
					<option value="<% = right("0000" & agstrTenpoDataTbl(0,i),4)%>"><% = agstrTenpoDataTbl(1,i) %></option>
			<%
				next
			%>
			</select>
		</td>
	</tr>

<%
	end if
%>
	
	</table>	
	
	</td>
	</tr>

	</table>	

	<INPUT type="hidden" name="hidKigyoCd"		value="<% = aglngKigyoCd %>">
	<INPUT type="hidden" name="hidTenpoKbn"		value="<% = agintTenpoKbn %>">
	<INPUT type="hidden" name="hidTenpoCd"		value="<% = aglngTenpoCd %>">
	<INPUT type="hidden" name="hidUserId"		value="<% = Session("LogonID") %>">

	<input type="hidden" name="hidSysDate" value="<% = left(agstrSysDate,4) & mid(agstrSysDate,6,2) & right(agstrSysDate,2) %>">				
	</form>
	</body>

	</html>
<%
End Sub
%>

<%
function afGetTenpoKbn()
'************************************************************************
'*  関数名　　: function afGetTenpoKbn() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/24 Ver 001 版数を001とする  by にしむら
'************************************************************************

	afGetTenpoKbn = false
	
	'店舗マスタからデータ取得
	agstrSql = "SELECT M_店舗.店舗区分 " _
			 & "FROM M_店舗 " _
			 & "WHERE M_店舗.企業CD = " & aglngKigyoCd & " " _
			 & "AND	  M_店舗.店舗CD = " & aglngTenpoCd & ""
			 
	select case cfGetSearchData(agstrSql,agintTenpoKbn,True)
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 0
		exit function
	end select
	
	afGetTenpoKbn = true
	
End function
%>

<%
function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/24 Ver 001 版数を001とする  by にしむら
'************************************************************************

	afGetTenpo = false
	
	'店舗マスタから配送以外のデータ取得
	agstrSql = "SELECT M_店舗.店舗CD, M_店舗.店舗名称 " _
			 & "FROM M_店舗 " _
			 & "WHERE M_店舗.企業CD = " & aglngKigyoCd  _
			 & "AND M_店舗.店舗区分 <> 2 "  _
			 & "ORDER BY M_店舗.店舗CD"

	select case cfMkArraySearchData(agstrSql,agintTenpoDataCnt,agstrTenpoDataTbl,True)
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 0
		exit function
	case SQL_SUCCESS

	end select
	
	afGetTenpo = true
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
'*  更新履歴　: 2001/10/24 Ver 001 版数を001とする  by にしむら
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