<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名	: kesaku.asp
'*  版数			: 001
'*  機能概要		: 検索画面を表示
'*  備考			:
'*  更新履歴		: 2003/03/11 Ver 001 版数を001とする  by 幸
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MA_PURCHASE_STYLESHEET %>">

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();


//対象日チェック
function afTaishobiChk()
{
	if (document.frmKensaku.Search_FromYear.value != '')
	{
		//日付の妥当性チェック
		<% csChkDate "document.frmKensaku.Search_FromYear","document.frmKensaku.Search_FromMonth","document.frmKensaku.Search_FromDay" %>
	}
	if (document.frmKensaku.Search_ToYear.value != '')
	{
		<% csChkDate "document.frmKensaku.Search_ToYear","document.frmKensaku.Search_ToMonth","document.frmKensaku.Search_ToDay" %>

	}
	if ((document.frmKensaku.Search_ToYear.value != '') || (document.frmKensaku.Search_FromYear.value != ''))
	{
		//大小比較チェック
		<% csDatecompare "document.frmKensaku.Search_FromYear","document.frmKensaku.Search_FromMonth","document.frmKensaku.Search_FromDay","document.frmKensaku.Search_ToYear","document.frmKensaku.Search_ToMonth","document.frmKensaku.Search_ToDay" %>
	}
	return true;
}

//曜日名表示
function afChangeDateFrom(strParam)
{
	//alert(strParam);
	switch(strParam)
	{
		case 'Year':
			if (document.frmKensaku.Search_FromYear.value == '')
			{
				document.frmKensaku.Search_FromMonth.value = '';
				document.frmKensaku.Search_FromDay.value = '';
			}
			else
			{
				<% csGetDayname "document.frmKensaku.Search_FromYear","document.frmKensaku.Search_FromMonth","document.frmKensaku.Search_FromDay","YoubiFrom" %>
			}
			break;
		case 'Month':
			if (document.frmKensaku.Search_FromMonth.value == '')
			{
				document.frmKensaku.Search_FromYear.value = '';
				document.frmKensaku.Search_FromDay.value = '';
			}
			else
				<% csGetDayname "document.frmKensaku.Search_FromYear","document.frmKensaku.Search_FromMonth","document.frmKensaku.Search_FromDay","YoubiFrom" %>
			break;
		case 'Day':
			if (document.frmKensaku.Search_FromDay.value == '')
			{
				document.frmKensaku.Search_FromYear.value = '';
				document.frmKensaku.Search_FromMonth.value = '';
			}
				<% csGetDayname "document.frmKensaku.Search_FromYear","document.frmKensaku.Search_FromMonth","document.frmKensaku.Search_FromDay","YoubiFrom" %>
			break;
	}
	return true;
}

function afGetYoubiTo(strParam)
{
	//alert(strParam);
	switch(strParam)
	{
		case 'Year':
			if (document.frmKensaku.Search_ToYear.value == '')
			{
				document.frmKensaku.Search_ToMonth.value = '';
				document.frmKensaku.Search_ToDay.value = '';
			}
			else
			{
				<% csGetDayname "document.frmKensaku.Search_ToYear","document.frmKensaku.Search_ToMonth","document.frmKensaku.Search_ToDay","YoubiTo" %>
			}
			break;
		case 'Month':
			if (document.frmKensaku.Search_ToMonth.value == '')
			{
				document.frmKensaku.Search_ToYear.value = '';
				document.frmKensaku.Search_ToDay.value = '';
			}
			else
				<% csGetDayname "document.frmKensaku.Search_ToYear","document.frmKensaku.Search_ToMonth","document.frmKensaku.Search_ToDay","YoubiTo" %>
			break;
		case 'Day':
			if (document.frmKensaku.Search_ToDay.value == '')
			{
				document.frmKensaku.Search_ToYear.value = '';
				document.frmKensaku.Search_ToMonth.value = '';
			}
			else
				<% csGetDayname "document.frmKensaku.Search_ToYear","document.frmKensaku.Search_ToMonth","document.frmKensaku.Search_ToDay","YoubiTo" %>
			break;
	}
	return true;
}


var Win;
//出力用aspをオープンする
function asOpenRpt(){	
	//RptWinは第3ｳｲﾝﾄﾞｳの名前
	Win = window.open("","RptFrame","toolbar=no,menubar=no,scrollbars=no,status=no,location=no,resizable=yes");
	frmKensaku.submit();	
}

-->
</script>


</head>

<%
'変数宣言
Dim agstrKbnDataTbl()					'区分名保存配列
Dim agstrKbnDataCnt						'区分名保存配列・件数
Dim agstrTantoDataTbl()					'担当者名保存配列
Dim agintTantoDataCnt					'担当者名保存配列・件数
Dim agintError							'エラー処理コード
Dim i									'カウンタ
Dim agstrSysDate						'システム日付
Dim agblnResultFlg						'検索結果フラグ


	call asMain()
	'call csOpenObjectSubWin()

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
'*  更新履歴　: 2003/03/11 Ver 001 版数を001とする  by 幸
'************************************************************************

	'検索条件の区分データ取得
	if not (afGetKbn()) then
		call asErrorHTML
		exit sub
	end if
	

	'検索条件の担当者データ取得
	if not (afGetTanto()) then
		call asErrorHTML
		exit sub
	end if

	'システム日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)
	
	'HTML作成
	call asMakeHTML
	
End Sub
%>

<%
function afGetKbn()
'************************************************************************
'*  関数名　　: function afGetKbn() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の企業データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/03/11 Ver 001 版数を001とする  by 幸
'************************************************************************
dim apstrSql	'SQL文


	afGetKbn = false
	
	'オブジェクト区分セット

	agstrKbnDataCnt = 10
	Redim agstrKbnDataTbl(1, agstrKbnDataCnt-1)
	agstrKbnDataTbl(0,0) = "T"
	agstrKbnDataTbl(1,0) = "Table"
	agstrKbnDataTbl(0,1) = "F"
	agstrKbnDataTbl(1,1) = "Function"
	agstrKbnDataTbl(0,2) = "V"
	agstrKbnDataTbl(1,2) = "View"
	agstrKbnDataTbl(0,3) = "TR"
	agstrKbnDataTbl(1,3) = "Trigger"
	agstrKbnDataTbl(0,4) = "P"
	agstrKbnDataTbl(1,4) = "Procedure"
	agstrKbnDataTbl(0,5) = "I"
	agstrKbnDataTbl(1,5) = "Index"
	agstrKbnDataTbl(0,6) = "A"
	agstrKbnDataTbl(1,6) = "ASP"
	agstrKbnDataTbl(0,7) = "VS"
	agstrKbnDataTbl(1,7) = "VB(Sever)"
	agstrKbnDataTbl(0,8) = "VL"
	agstrKbnDataTbl(1,8) = "VB(Local)"
	agstrKbnDataTbl(0,9) = "D"
	agstrKbnDataTbl(1,9) = "DLL"
	
	afGetKbn = true
	
End function
%>


<%
function afGetTanto()
'************************************************************************
'*  関数名　　: function afGetTanto() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の担当者データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/03/11 Ver 001 版数を001とする  by 幸
'************************************************************************
dim apstrSql	'SQL文


	afGetTanto = false
	
	'担当者マスタからデータ取得
	apstrSql =	"SELECT " & _
				"MANAGE_担当者.担当ID, MANAGE_担当者.担当者 " & _ 
				"FROM MANAGE_担当者 " & _
				"ORDER BY 優先順位,MANAGE_担当者.担当ID"

'--------------------------e
	select case cfMkArraySearchData(apstrSql,agintTantoDataCnt,agstrTantoDataTbl,True)
		case SQL_NG
			'エラー
			agintError = 99
			exit function
		case SQL_DATA_NONE
			'検索データ無し
			agintError = 1
			exit function
		case SQL_SUCCESS

	end select
	
	afGetTanto = true
	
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
'*  更新履歴　: 2003/03/11 Ver 001 版数を001とする  by 幸
'************************************************************************
Dim aplngYear_First		'年始め
Dim aplngYear_Last		'年終わり
Dim aplngIdx			'ループカウンタ
Dim apintDate
Dim apintYear
Dim apintMonth


	'年始め、終わりセット
	aplngYear_First = DatePart("yyyy",dateadd("yyyy",-1,now))
	aplngYear_Last = DatePart("yyyy",dateadd("yyyy",1,now))
	
	apintYear=DatePart("yyyy",now)			'当年
	apintMonth=DatePart("m",now)			'当月
	apintDate=cint(right(agstrSysDate,2))	'月末日


%>
	<!--HTML本文開始-->
	<body onload="frmKensaku.Search_FromYear.focus();afChangeDateFrom('Year');afGetYoubiTo('Year');">
	<form action method="POST" name="frmKensaku">
	
	<!--検索条件ヘッダ-->
	<table height="100%" width="100%" align="center">
	<tr><td>

	<!--検索条件-->
	<table WIDTH="350px" BORDER="1" CELLSPACING="1" CELLPADDING="0" align="center" bordercolor="<% = PURCHASE_TABLE_BORDERCOLOR %>" bordercolordark="<% = PURCHASE_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = PURCHASE_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		
		<td WIDTH="90px" bgcolor="<% = PURCHASE_TABLE_TITLE %>" rowspan="2" nowrap>
			<font color="white">処理日</font>
		</td>

		<td noWrap HEIGHT="20px" bgcolor="<% = PURCHASE_TABLE_FIELD %>">
			<!--年From-->
			<select size="1" name="Search_FromYear" style="HEIGHT: 20px; WIDTH: 55px" onChange="afChangeDateFrom('Year');">
			<option value="" selected>&nbsp;&nbsp;&nbsp;&nbsp;</option>
			<%
			for aplngIdx = aplngYear_First to  aplngYear_Last
			%>
				<option value="<%=aplngIdx%>"><%=aplngIdx%></option>
			<%
			next 
			%>
			</select>
			<font color="black">年</font>
			
			<!--月From-->
			<select size="1" name="Search_FromMonth" style="HEIGHT: 20px; WIDTH: 40px" onChange="afChangeDateFrom('Month');">
			<option value="" selected>&nbsp;&nbsp;</option>
			<%
			for aplngIdx = 1 to  12
			%>
				<option value="<%=aplngIdx%>"><%=aplngIdx%></option>
			<%
			next 
			%>
			</select>
			<font color="black">月</font>
			
			<!--日From-->
			<select size="1" name="Search_FromDay" style="HEIGHT: 20px; WIDTH: 40px" onChange="afChangeDateFrom('Day');">
			<option value="" selected>&nbsp;&nbsp;</option>
			<%
			for aplngIdx = 1 to  31
			%>
				<option value="<%=aplngIdx%>"><%=aplngIdx%></option>
			<%
			next 
			%>
			</select>
			<font color="black">日</font>
			<font id="YoubiFrom"></font>&nbsp;～　
		
		</td>
	</tr>
	<tr>
		<td noWrap HEIGHT="20px" bgcolor="<% = PURCHASE_TABLE_FIELD %>">
	
			<!--年To-->
			<select size="1" name="Search_ToYear" style="HEIGHT: 20px; WIDTH: 55px" onChange="afGetYoubiTo('Year');">
			<option value="" selected>&nbsp;&nbsp;&nbsp;&nbsp;</option>
			<%
			for aplngIdx = aplngYear_First to  aplngYear_Last
			%>
				<option value="<%=aplngIdx%>"><%=aplngIdx%></option>
			<%
			next 
			%>
			</select>
			<font color="black">年</font>
			
			<!--月To-->
			<select size="1" name="Search_ToMonth" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiTo('Month');">
			<option value="" selected>&nbsp;&nbsp;</option>
			<%
			for aplngIdx = 1 to  12
			%>
				<option value="<%=aplngIdx%>"><%=aplngIdx%></option>
			<%
			next 
			%>
			</select>
			<font color="black">月</font>
			
			<!--日To-->
			<select size="1" name="Search_ToDay" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiTo('Day');">
			<option value="" selected>&nbsp;&nbsp;</option>
			<%
			for aplngIdx = 1 to  31
			%>
				<option value="<%=aplngIdx%>"><%=aplngIdx%></option>
			<%
			next 
			%>
			</select>
			<font color="black">日</font>
			<font id="YoubiTo"></font>
		</td>		
		
	</tr>
	<tr>
		<td bgcolor="<% = PURCHASE_TABLE_TITLE %>" width="90px" nowrap>
			<font color="white">対象区分</font>
		</td>
		<!--企業データ-->
		<td NOWRAP bgcolor="<% = PURCHASE_TABLE_FIELD %>" nowrap>

			<select name="SelKbn" style="WIDTH: 177px">
				<option selected value="">選択なし</option>
			<%
					for i=0 to agstrKbnDataCnt-1
			%>
						<option value="<% = agstrKbnDataTbl(0,i) %>"><% = agstrKbnDataTbl(1,i) %></option>
			<%
					next
			%>
			</select>

		</td>
	</tr>
	<tr>
		<td bgcolor="<% = PURCHASE_TABLE_TITLE %>" width="90px" nowrap>
			<font color="white">対象名</font>
		</td>
		<!--オブジェクトデータ-->
		<td NOWRAP bgcolor="<% = PURCHASE_TABLE_FIELD %>" nowrap>&nbsp;％
		<input type="text" name="Search_ObjectName" STYLE="width:200px;ime-mode:active" maxlength="50">&nbsp;％
		</td>
	</tr>
	<tr>
		<td bgcolor="<% = PURCHASE_TABLE_TITLE %>" width="90px" nowrap>
			<font color="white">ID検索</font>
		</td>
		<!--オブジェクトデータ-->
		<td NOWRAP bgcolor="<% = PURCHASE_TABLE_FIELD %>" nowrap>&nbsp;％
		<input type="text" name="Search_ObjectId" STYLE="width:80px;" maxlength="10">&nbsp;％&nbsp;※PG以外は対象名
		</td>
	</tr>
	<tr>
		<td bgcolor="<% = PURCHASE_TABLE_TITLE %>" width="90px" nowrap>
			<font color="white">処理内容</font>
		</td>
		<!--オブジェクトデータ-->
		<td NOWRAP bgcolor="<% = PURCHASE_TABLE_FIELD %>" nowrap>&nbsp;％
		<input type="text" name="Search_Syori" STYLE="width:200px;ime-mode:active" maxlength="50">&nbsp;％
		</td>
	</tr>
	<tr>
		<td bgcolor="<% = PURCHASE_TABLE_TITLE %>" width="90px" nowrap>
			<font color="white">対応者</font>
		</td>
		<!--オブジェクトデータ-->
		<td NOWRAP bgcolor="<% = PURCHASE_TABLE_FIELD %>" nowrap>
			<select name="SelTanto" style="WIDTH: 177px">
				<option selected value="0">選択なし</option>
			<%
					for i=0 to agintTantoDataCnt-1
			%>
						<option value="<% = agstrTantoDataTbl(0,i) %>"><% = agstrTantoDataTbl(1,i) %></option>
			<%
					next
			%>
			</select>
		</td>
	</tr>
	<tr>
		<td bgcolor="<% = PURCHASE_TABLE_TITLE %>" width="90px" nowrap>
			<font color="white">絞込条件</font>
		</td>
		<!--オブジェクトデータ-->
		<td NOWRAP bgcolor="<% = PURCHASE_TABLE_FIELD %>" nowrap>
			<table width="100%" cellspacing="0" cellpadding="0"><tr>
			<td width="40%">
				<input type="checkbox" name="CheckNew" value="1">最新Rev<br>
				<input type="checkbox" name="CheckRelese" value="1" checked>本番未ﾘﾘｰｽ</td>
			<td width="60%">
				<input type="checkbox" name="CheckTochu" value="1">開発中<br>
				<input type="checkbox" name="CheckYotei" value="1">本番ﾘﾘｰｽ未定</td></tr>
			</table>
		</td>
	</tr>
	</table>		
	
	</td>
	</tr>
	
	</table>	
	
	<input type="hidden" name="hidHakkoKbn" value="0">

	<input type="hidden" name="hidUserId" value="<% = Session("LogonID") %>">
	<input type="hidden" name="hidSessionId" value="<% = session.SessionID %>">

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
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/03/11 Ver 001 版数を001とする  by 幸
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