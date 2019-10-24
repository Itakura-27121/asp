<%@ Language=VBScript %>
<% Option Explicit 
'************************************************************************
'*  ?t?@?C?????@  : kensaku.asp
'*  ?A???@?@?@?@?@: 001
'*  ?@?\?T?v?@?@?@: ?N?x???X?g?d?\?|
'*  備考　　　　　:
'*  更新履歴　	 : 2001/10/09 Ver 001 版数を001とする  by 宮城
'*               : 2011/05/06 Ver 11.5.6 経費入力支援対応 by 池松
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GF_STYLESHEET %>">

<script Language="JavaScript">
<!--
	//ﾌﾞﾗｳｻﾞの戻るﾎﾞﾀﾝを無効化
	history.forward();
	
// -- add sta Rev 11.5.6 by y.ikematsu
function afInputConditionChanged(radValue){
	// 入力条件="入力"時、複写条件、複写先を入力不可とする
	// 入力条件="複写"時、対象月のラベルを"複写元"とする
	if(radValue == 1){
		document.frmKensaku.radCopyCondition[0].disabled = true;
		document.frmKensaku.radCopyCondition[1].disabled = true;
		document.frmKensaku.Copy_YearF.disabled = true;
		document.frmKensaku.Copy_MonthF.disabled = true;
		document.frmKensaku.Copy_YearT.disabled = true;
		document.frmKensaku.Copy_MonthT.disabled = true;
		
		// 項目ラベルを"対象月"に変更
		document.getElementById('divCopyTitle').style.display = "none";
		document.getElementById('divTaisyoTitle').style.display = "block";
		
		// 対象月を活性化
		document.frmKensaku.Taisyo_Year.disabled = false;
		document.frmKensaku.Taisyo_Month.disabled = false;
		
	} else {
		document.frmKensaku.radCopyCondition[0].disabled = false;
		document.frmKensaku.radCopyCondition[1].disabled = false;
		document.frmKensaku.Copy_YearF.disabled = false;
		document.frmKensaku.Copy_MonthF.disabled = false;
		document.frmKensaku.Copy_YearT.disabled = false;
		document.frmKensaku.Copy_MonthT.disabled = false;
		
		// 項目ラベルを"複写元"に変更
		document.getElementById('divCopyTitle').style.display = "block";
		document.getElementById('divTaisyoTitle').style.display = "none";
		
		// 複写条件が"前年同月"の場合、複写元を入力不可とする
		if(document.frmKensaku.radCopyCondition[1].checked){
			document.frmKensaku.Taisyo_Year.disabled = true;
			document.frmKensaku.Taisyo_Month.disabled = true;
		}
	}
}

function afCopyConditionChanged(radValue){
	// 複写条件="前年同月"選択時、複写元を入力不可とする
	if(radValue == 2){
		document.frmKensaku.Taisyo_Year.disabled = true;
		document.frmKensaku.Taisyo_Month.disabled = true;
	} else {
		document.frmKensaku.Taisyo_Year.disabled = false;
		document.frmKensaku.Taisyo_Month.disabled = false;
	}
}

//店舗検索ウィンドウclose
function afjWinClose(){
	if(window.subWin){
		window.subWin.close();
	}
}
// -- add end Rev 11.5.6 by y.ikematsu

	
-->
</script>

</head>

<%
'変数宣言
Dim aglngKigyoCd				'所属企業ｺｰﾄﾞ
Dim Kbn
Dim agintError					'ｴﾗｰ処理ｺｰﾄﾞ

Dim agstrSysDate				'ｼｽﾃﾑ日付
Dim agstrBefore					'前年度(yyyy/mm)
Dim agstrAfter					'来年度(yyyy/mm)
Dim agstrKessanD				'決算日
Dim agstrKessanM				'決算月
Dim agstrMonth                  '月度
Dim agintIndex					'ｶｳﾝﾀ
DIm agintNendoFlg				'年度フラグ
Dim agintGetudoFlg				'月度フラグ
Dim agstrNendo					'年度
Dim agstrGetudo					'月度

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
	
	'検索条件の日付ﾃﾞｰﾀ取得
	if (afGetHiduke=false) then
		call asErrorHTML
		exit sub
	end if

	'検索条件の店舗ﾃﾞｰﾀ取得
	if (afGetTenpo=false) then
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
	Dim apstrbefore
	Dim apstrafter
	Dim apstrShime
	Dim apstrDateF
	Dim apstrDateT
	Dim apstrTempDay
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)
	
	'決算月・決算日を抽出
	apstrSql = " SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,締日 FROM M_企業" & _
			   " WHERE 企業CD=" & aglngKigyoCd

	Select Case cfMkArraySearchData(apstrSql,apintKensu,apstrData,true)
	case SQL_NG
	'ｴﾗｰ
		Call csOutputLogTxt(Err.Number, "afGetHiduke(): " & Err.Description & " : " & apstrSql, "Error", SESSION("PROCID"))
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 1
		exit function
	case SQL_SUCCESS
	end select
	
	'年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ
	agintNendoFlg = apstrData(2,0)
	agintGetudoFlg = apstrData(3,0)
	
	'月・日の累計期間を算出するときに比較する
	agstrKessanM = right("00" & clng(apstrData(0,0)),2)
	agstrKessanD = right("00" & clng(apstrData(1,0)),2)
	apstrShime = apstrData(4,0)
	
	'前年度を検索
	if Cint(mid(agstrSysDate,6,2)) <= Cint(agstrKessanM) then 
		if Cint(agstrKessanM) <> 12 then 
			agstrBefore = cstr(cint(left(agstrSysDate,4))-2) & "/" & right("00" & cint(agstrKessanM)+1,2)
		else
			agstrBefore = cstr(cint(left(agstrSysDate,4))-2) & "/" & "01"
		end if
	else
		if Cint(agstrKessanM) <> 12 then 
			agstrBefore = cstr(cint(left(agstrSysDate,4))-1) & "/" & cstr(right("00" & cint(agstrKessanM)+1,2))
		else
			agstrBefore = cstr(cint(left(agstrSysDate,4))-1) & "/" & "01"
		end if
	end if
	'今年度
	agstrSysDate = left(agstrSysDate,7)
		
	'来年度
	if Cint(agstrKessanM) <> 12 then 
		agstrAfter = cstr(cint(left(agstrSysDate,4))+2) & "/" & cstr(agstrKessanM)
	else
		agstrAfter = cstr(cint(left(agstrSysDate,4))+1) & "/" & cstr(agstrKessanM)
	end if

	apstrTempDay=cfSetDatetime
	
	call csGetGetudo(apstrTempDay,agstrKessanD,agintGetudoFlg,agstrMonth)	'月度取得
	
	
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
'*            : 2011/05/06 Ver 11.5.6 経費入力支援対応(閉店店舗非表示対応) by 池松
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
		Call csOutputLogTxt(Err.Number, "afGetTenpo(): " & Err.Description & " : " & apstrSql, "Error", SESSION("PROCID"))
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
' -- upd sta Rev 11.5.6 by y.ikematsu
	'apstrSql = " SELECT 店舗CD,店舗名称" & _
	'		   " FROM M_店舗" & _
	'		   " WHERE 企業CD=" & aglngKigyoCd & _
	'		   " AND 店舗区分=0"
	'		   
	'自店舗の店舗区分が「本部」の場合のみ全店舗表示
	'if agintKBN = "0" then
	'	apstrSql = apstrSql & _
	'			   " AND 店舗CD=" & aplngTenpoCd
	'end if

	'apstrSql = apstrSql & _
	'	   " ORDER BY 店舗CD" 
	
	'閉店店舗非表示対応
	apstrSql = " SELECT M_店舗.店舗CD,店舗名称" 
	apstrSql = apstrSql & " FROM M_店舗" 
	apstrSql = apstrSql & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	apstrSql = apstrSql & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
	apstrSql = apstrSql & " WHERE M_店舗.企業CD=" & aglngKigyoCd 
	apstrSql = apstrSql & " AND 店舗区分=0"  '店舗区分が「店舗」のみ
	apstrSql = apstrSql & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	apstrSql = apstrSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	apstrSql = apstrSql & " ELSE '9999/99/99' END)>='" & agstrMonth & "'"			   
	'自店舗の店舗区分が「本部」の場合のみ全店舗表示
	if agintKBN = "0" then
		apstrSql = apstrSql &  " AND M_店舗.店舗CD=" & aplngTenpoCd
	end if

	apstrSql = apstrSql & " ORDER BY M_店舗.店舗CD"
' -- upd end Rev 11.5.6 by y.ikematsu
	
	select case cfMkArraySearchData(apstrSql,agstrTenpoDataCnt,agstrTenpoDataTbl,True)
	case SQL_NG
	'ｴﾗｰ
		Call csOutputLogTxt(Err.Number, "afGetTenpo(): " & Err.Description & " : " & apstrSql, "Error", SESSION("PROCID"))
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 2
		exit function
	case SQL_SUCCESS
	end select
	
	'選択無し対応のため、全店舗分の店舗ｺｰﾄﾞも変数にもっておく
	agstrTenpoData = ""
	for aplngIndex = 0 to ubound(agstrTenpoDataTbl,2)
		if aplngIndex = 0 then
			agstrTenpoData = agstrTenpoDataTbl(0,aplngIndex)
		else
			agstrTenpoData = agstrTenpoData & "," & agstrTenpoDataTbl(0,aplngIndex)
		end if
	next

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
'*            : 2011/05/06 Ver 11.5.6 経費入力支援対応、閉店店舗非表示 by 池松
'************************************************************************
dim apintIdx
dim apintyyyy
dim apintmm
dim apintd
dim apdate
%>
	<!--HTML本文開始-->
<% ' -- upd sta Rev 11.5.6 by y.ikematsu %>
	<!-- <body onload="afInnerHTML();frmKensaku.Taisyo_Year.focus();"> -->
	<body onload="afInnerHTML();frmKensaku.Taisyo_Year.focus();" onunload="afjWinClose()">
<% ' -- upd end Rev 11.5.6 by y.ikematsu %>
	<table align=center height="100%" width="100%">
	<tr><td>
	<form action="meisai.asp?hidPhase=0" method="POST" name="frmKensaku" onsubmit="return false" target="fraList">
	<!--検索条件ヘッダ-->
	<table ALIGN="center" WIDTH="320px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = GF_TABLE_BORDERCOLOR %>" bordercolordark="<% = GF_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GF_TABLE_BORDERCOLORLIGHT %>">

<% ' -- add sta Rev 11.5.6 by y.ikematsu %>
    <tr>
		<td WIDTH="60px" bgcolor="<% = GF_TABLE_TITLE %>" nowrap>
			<font color="white">入力条件</font>
		</td>
		<td nowrap width="340px" bgcolor="<% = GF_TABLE_FIELD %>" colspan="2">
			<input type="radio" name="radInputCondition" value=1 onclick="afInputConditionChanged(this.value);" checked>入力</input>
			&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
			<input type="radio" name="radInputCondition" value=2 onclick="afInputConditionChanged(this.value);">複写</input>
		</td>
	</tr>
	<tr>
		<td WIDTH="60px" bgcolor="<% = GF_TABLE_TITLE %>" nowrap>
			<font color="white">複写条件</font>
		</td>
		<td nowrap width="340px" bgcolor="<% = GF_TABLE_FIELD %>" colspan="2">
			<input type="radio" name="radCopyCondition" value=1 
			       onclick="afCopyConditionChanged(this.value);" checked disabled>単純</input>
			&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
			<input type="radio" name="radCopyCondition" value=2 
			       onclick="afCopyConditionChanged(this.value);" disabled>前年同月</input>
		</td>
	</tr>
<% ' -- add end Rev 11.5.6 by y.ikematsu %>

    <tr>
		<td WIDTH="60px" bgcolor="<% = GF_TABLE_TITLE %>" nowrap>
<% ' -- upd sta Rev 11.5.6 by y.ikematsu %>
			<!-- <font color="white">対象月</font> -->
			<div id="divTaisyoTitle">
				<font color="white">対象月</font>
			</div>
			
			<div id="divCopyTitle" style="display:none;">
				<font color="white">複写元</font>
			</div>
<% ' -- upd end Rev 11.5.6 by y.ikematsu %>
		</td>
		<td nowrap width="340px" bgcolor="<% = GF_TABLE_FIELD %>" id="idTaisyo" colspan="2">
		</td>
	</tr>
	
<% ' -- add sta Rev 11.5.6 by y.ikematsu %>
	<tr>
		<td WIDTH="60px" bgcolor="<% = GF_TABLE_TITLE %>" nowrap>
			<font color="white">複写先</font>
		</td>
		<td nowrap width="340px" bgcolor="<% = GF_TABLE_FIELD %>" id="idCopy" colspan="2">
		</td>
	</tr>
<% ' -- add end Rev 11.5.6 by y.ikematsu %>
	
    <tr>
		<td WIDTH="60px" bgcolor="<% = GF_TABLE_TITLE %>" nowrap>
			<font color="white">対象科目</font>
		</td>
		<td nowrap width="340px" bgcolor="<% = GF_TABLE_FIELD %>" colspan="2">
			<input type="radio" name="radKamokuKbn" value=1 checked>経費科目</input>
			<input type="radio" name="radKamokuKbn" value=2>原価科目</input>
		</td>
	</tr>	
	<%
if agintkbn = "1" then
	%>
	<!--<table ALIGN="center" WIDTH="300px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
-->		<tr>
			<td width="60px" nowrap bgcolor="<% = GF_TABLE_TITLE %>"><font color="white">店舗名</font>
			</td>
			<td width="240px" bgcolor="<% = GF_TABLE_FIELD %>" nowrap>
				<select name="selTenpo" style="WIDTH:100%" >
				<%
				for apintIdx=0 to agstrTenpoDataCnt-1
				%>
				<option value="<% = agstrTenpoDataTbl(0,apintIdx)%>"><% = agstrTenpoDataTbl(1,apintIdx) %></option>
				<%
				next
				%>
				</select>	
			</td>
<% ' -- add sta Rev 11.5.6 by y.ikematsu %>
			<td width="100px" bgcolor="<% = GF_TABLE_FIELD %>" nowrap>
				<input type="button" value="店舗検索" style="width:100%;"
				       onclick="csOpenTenpoOnlySubWinS('frmKensaku.selTenpo','<%=aglngKigyoCd%>','<%=agstrMonth%>','undefined','0');">
			</td>
<% ' -- add end Rev 11.5.6 by y.ikematsu %>
		</tr>
	
<%
else%>
	<input type="hidden" name="selTenpo" value="<%=Session("wk_BrcCD")%>">
<%
end if
%>		
	</table>
	</td>
	</tr>
	
	</table>	
	
		<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
		<input type="hidden" name="hidAfter" value="<% = agstrAfter %>">
		<input type="hidden" name="hidBefore" value="<% = agstrBefore %>">
		<input type="hidden" name="hidSysDate" value="<%=agstrSysDate%>">
		<input type="hidden" name="hidMonth" value="<%=agstrMonth%>">
		<input type="hidden" name="hidkbn" value="<% = agintkbn %>">
		<input type="hidden" name="hidTenpoData" value="<% = agstrTenpoData %>">
	</form>
	</body>
	</html>
<%

 ' -- add sta Rev 11.5.6 by y.ikematsu
call csOpenTenpoSubWin()
' -- add end Rev 11.5.6 by y.ikematsu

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
		top.location.href = "error.asp?errorCd=<% = agintError %>";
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
'*            : 2011/05/06 Ver 11.5.6 経費入力支援対応 by 池松
'************************************************************************
Dim apintIdx

' -- add sta Rev 11.5.6 by y.ikematsu
Dim xNextMonth
Dim xTempDate

'次月度を取得
xTempDate = cdate(agstrSysDate)
xNextMonth = DateSerial(Year(xTempDate), Month(xTempDate) + 1, 1)
xNextMonth = left(xNextMonth,7)
' -- add end Rev 11.5.6 by y.ikematsu

%>
<script Language="JavaScript">
<!--
var agstrSysDate = "" + <%=left(agstrSysDate,4)%> + <%=right(agstrSysDate,2)%>;

function afInnerHTML()
{
var apstrHTML;

// -- add sta Rev 11.5.6 by y.ikematsu
var apstrCopyHTML;
// -- add end Rev 11.5.6 by y.ikematsu

	//対象日
	apstrHTML = "<select size='1' name='Taisyo_Year' style='HEIGHT: 20px; WIDTH: 55px' >";
	<%	for apintIdx = cint(left(agstrBefore,4)) to cint(left(agstrAfter,4))
	%>	apstrHTML = apstrHTML + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
	<%	next
	%>	
	apstrHTML = apstrHTML + "</select>&nbsp;年&nbsp;";
	apstrHTML = apstrHTML + "<select name='Taisyo_Month' size='1' style='HEIGHT: 20px; WIDTH: 40px' >";
	<%	for apintIdx = 1 to 12
	%>	apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
	<%	next
	%>		
	apstrHTML = apstrHTML + "</select>&nbsp;月度&nbsp;";

	idTaisyo.innerHTML=apstrHTML;
	
	frmKensaku.Taisyo_Year.value=<% = left(agstrMonth,4) %>;
	frmKensaku.Taisyo_Month.value="<% = right(agstrMonth,2) %>";
	

// -- add sta Rev 11.5.6 by y.ikematsu
	// 複写先
	var xNextDate = "" + <%=left(agstrSysDate,4)%> + <%=cint(right(agstrSysDate,2))+1%>;

	apstrCopyHTML = "<select size='1' name='Copy_YearF' style='HEIGHT: 20px; WIDTH: 55px' disabled>";
	<%	for apintIdx = cint(left(agstrBefore,4)) to cint(left(agstrAfter,4))
	%>	apstrCopyHTML = apstrCopyHTML + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
	<%	next
	%>	
	apstrCopyHTML = apstrCopyHTML + "</select>&nbsp;年&nbsp;";
	apstrCopyHTML = apstrCopyHTML + "<select name='Copy_MonthF' size='1' style='HEIGHT: 20px; WIDTH: 40px' disabled>";
	<%	for apintIdx = 1 to 12
	%>	apstrCopyHTML = apstrCopyHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
	<%	next
	%>		
	apstrCopyHTML = apstrCopyHTML + "</select>&nbsp;月度&nbsp;";
	apstrCopyHTML = apstrCopyHTML + "&nbsp;&nbsp;～<br>";
	
	apstrCopyHTML = apstrCopyHTML + "<select size='1' name='Copy_YearT' style='HEIGHT: 20px; WIDTH: 55px' disabled>";
	<%	for apintIdx = cint(left(agstrBefore,4)) to cint(left(agstrAfter,4))
	%>	apstrCopyHTML = apstrCopyHTML + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
	<%	next
	%>	
	apstrCopyHTML = apstrCopyHTML + "</select>&nbsp;年&nbsp;";
	apstrCopyHTML = apstrCopyHTML + "<select name='Copy_MonthT' size='1' style='HEIGHT: 20px; WIDTH: 40px' disabled>";
	<%	for apintIdx = 1 to 12
	%>	apstrCopyHTML = apstrCopyHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
	<%	next
	%>		
	apstrCopyHTML = apstrCopyHTML + "</select>&nbsp;月度&nbsp;";
	
	idCopy.innerHTML=apstrCopyHTML;
	
	// 複写元初期値設定(翌月1ヶ月)
	frmKensaku.Copy_YearF.value=<% = left(xNextMonth,4) %>;
	frmKensaku.Copy_MonthF.value="<% = right(xNextMonth,2) %>";
	frmKensaku.Copy_YearT.value=<% = left(xNextMonth,4) %>;
	frmKensaku.Copy_MonthT.value="<% = right(xNextMonth,2) %>";
// -- add end Rev 11.5.6 by y.ikematsu
		
}

//対象日チェック
function afTaisyobiChk()
{
	var xTaisyoY = document.frmKensaku.Taisyo_Year.value;
	var xTaisyoM = document.frmKensaku.Taisyo_Month.value;
	var xFrom = document.frmKensaku.hidBefore.value;
	var xTo = document.frmKensaku.hidAfter.value;
	var xTaisyo;	
	
	if (xTaisyoM.length == 1){
		xTaisyo = xTaisyoY + "/" + "0" + xTaisyoM;
	}else{
		xTaisyo = xTaisyoY + "/" + xTaisyoM;
	}
	//大小比較
	if (xTaisyo > xTo){
		alert("翌々年度以降は入力できません");
		return false;
	}
	if (xTaisyo < xFrom){
		alert("前々年度以前は入力できません");
		return false;
	}
	return true;

}

// -- add sta Rev 11.5.6 by y.ikematsu
// チェック振り分け
// 入力条件="入力"時は対象日チェックを、"複写"時は複写先の妥当性チェックを行う
function afInputCheckDevide(){
	var inputCondition = frmKensaku.radInputCondition[0].checked;
	var result = false;

	if(inputCondition){
		result = afTaisyobiChk();	
	} else {
		result = afHukusyasakiChk();
	}
	
	return result;
}

// 複写先妥当性チェック
function afHukusyasakiChk(){
	var xCopy_YearF = document.frmKensaku.Copy_YearF.value;
	var xCopy_MonthF = document.frmKensaku.Copy_MonthF.value;
	var xCopy_YearT = document.frmKensaku.Copy_YearT.value;
	var xCopy_MonthT = document.frmKensaku.Copy_MonthT.value;
	var xCopyF;
	var xCopyT;
	var xAfter12Month;
	
	// 日付整形(FROM)
	if (xCopy_MonthF.length == 1){
		xCopyF = xCopy_YearF + "0" + xCopy_MonthF;
	}else{
		xCopyF = xCopy_YearF + xCopy_MonthF;
	}
	
	// 日付整形(TO)
	if (xCopy_MonthT.length == 1){
		xCopyT = xCopy_YearT + "0" + xCopy_MonthT;
	}else{
		xCopyT = xCopy_YearT + xCopy_MonthT;
	}

	// 1) FROMとTOの大小関係が妥当でない場合、エラー
	if(xCopyT < xCopyF){
		alert("複写先の指定が正しくありません");
		return false;
	}
	
	// 2) 13ヶ月以上の期間が指定されている場合、エラー
	// FROMの12ヵ月後を取得
	if (xCopy_MonthF.length == 1){
		xAfter12Month = String(parseInt(xCopy_YearF) + 1) + "0" + xCopy_MonthF;
	}else{
		xAfter12Month = String(parseInt(xCopy_YearF) + 1) + xCopy_MonthF;
	}
	
	if(xAfter12Month <= xCopyT){
		alert("複写先には13ヶ月以上の範囲を指定できません");
		return false;
	}
	return true;
}
// -- add end Rev 11.5.6 by y.ikematsu
-->
</script>

<%
end sub
%>