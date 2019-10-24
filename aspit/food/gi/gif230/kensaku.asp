<%@ Language=VBScript %>
<% Option Explicit 
'************************************************************************
'*  ファイル名　　: kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: デシル分析照会の検索画面を作成
'*  備考　　　　　:
'*  更新履歴　	 : 2002/01/11 Ver 001 版数を001とする  by 宮城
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
<link rel="StyleSheet" type="text/css" href="<% = GI_STYLESHEET %>">

<script Language="JavaScript">
<!--
	//ﾌﾞﾗｳｻﾞの戻るﾎﾞﾀﾝを無効化
	history.forward();
-->
</script>
</head>

<%
Dim aglngKigyoCd
Dim agstrTenpoDataTbl()
Dim agstrTenpoDataCnt
Dim agintKBN
Dim agintError
Dim agstrHaniFrom()
Dim agstrHaniTo()
Dim aplngTenpoCd	'店舗ｺｰﾄﾞ
Dim agintHonbuCD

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
'*  更新履歴　: 2002/01/07 Ver 001 版数を001とする  by 宮城
'************************************************************************
	
	aglngKigyoCd = Session("wk_ComCD") 
	
	'検索条件の店舗ﾃﾞｰﾀ取得
	if (afGetTenpo=false) then
		call asErrorHTML
		exit sub
	end if
	'顧客分析設定からデータ取得
	if afGetBunseki=false then
		call asErrorHTML
		exit sub
	end if
	'HTML作成
	call asMakeHTML

End Sub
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
'*  更新履歴　: 2001/10/22 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apstrSql		'SQL文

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
		call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & agstrsql, "Error","gif230")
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
			   " WHERE 企業CD=" & aglngKigyoCd & " AND 店舗区分=0 "
			   			   
	if agintKBN = "0" and cstr(request("hidTenpoFlg")) = "1" then
		apstrSql = apstrSql & _
				   " and 店舗CD = " & aplngTenpoCd
	end if

	apstrSql = apstrSql & _
		   " ORDER BY 店舗CD" 
	
	select case cfMkArraySearchData(apstrSql,agstrTenpoDataCnt,agstrTenpoDataTbl,True)
	case SQL_NG
	'ｴﾗｰ
		agintError = SQL_NG
		call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & agstrsql, "Error","gif230")
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 2
		exit function
	case SQL_SUCCESS
	end select
	
	apstrSql = " SELECT 店舗CD" & _
			   " FROM M_店舗" & _
			   " WHERE 企業CD=" & aglngKigyoCd & " AND 店舗区分=1"
	Select Case cfGetSearchData(apstrSql,agintHonbuCD,true)
	case SQL_NG
	'ｴﾗｰ
		agintError = SQL_NG
		call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & agstrsql, "Error","gif230")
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
function afGetBunseki()
'************************************************************************
'*  関数名　　: function afGetBunseki() 
'*  版数　　　: 001
'*  機能概要　: 顧客分析設定からデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/07 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apstrsql
Dim aptemp()
Dim apCnt
Dim apintidx

	afGetBunseki = false
	
	apstrsql = "select 分析範囲,M_顧客分析設定.店舗CD,店舗区分 from M_顧客分析設定 "
	apstrsql = apstrsql & " left join M_店舗 on M_顧客分析設定.企業CD = M_店舗.企業CD"
	apstrsql = apstrsql & " and M_顧客分析設定.店舗CD = M_店舗.店舗CD"
	apstrsql = apstrsql & " where M_顧客分析設定.企業CD = " & aglngKigyoCd
	'if agintKBN = "0" then
	'	apstrsql = apstrsql & " and M_顧客分析設定.店舗CD = " & aplngTenpoCd
	'else
		apstrsql = apstrsql & " and 店舗区分 < 2 order by 店舗区分 desc"
	'end if
	
	select case cfMkArraySearchData(apstrSql,apCnt,aptemp,True)
	case SQL_NG
	'ｴﾗｰ
		agintError = SQL_NG
		call csOutputLogTxt(err.number, "afGetBunseki(kensaku.asp):" & err.Description & "【SQL】" & apstrsql, "Error","gif230")
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 1
		exit function
	case SQL_SUCCESS
	end select
	
	redim preserve agstrHaniFrom(1,ubound(aptemp,2))
	redim preserve agstrHaniTo(1,ubound(aptemp,2))
	
	for apintidx = 0 to ubound(aptemp,2)
		agstrHaniFrom(0,apintidx) = Format(DateAdd("m", -cint(aptemp(0,apintidx)), DateAdd("d", -1, Now)), "yyyy/mm/dd")
		agstrHaniTo(0,apintidx) = Format(DateAdd("d", -1, Now), "yyyy/mm/dd")
		agstrHaniFrom(1,apintidx) = cint(aptemp(1,apintidx))
		agstrHaniTo(1,apintidx) = cint(aptemp(1,apintidx))
	next
	
	afGetBunseki = true
	
end function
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
'*  更新履歴　: 2002/01/07 Ver 001 版数を001とする  by 宮城
'************************************************************************
dim apintidx
dim apintyyyy
dim apintmm
dim apintd
dim apdate
%>
	<!--HTML本文開始-->
	<%if request("hidTenpo") <> "" and request("hidSort") <> "" then%>
		<body onload="afDateDiff(<%=request("hidTenpo")%>);document.frmKensaku.rdoSort[<%=request("hidSort")%>].checked=true;
					  document.frmKensaku.selTenpo.value='<%=request("hidTenpo")%>';
					  document.frmKensaku.submit();">
	<%else%>
		<body onload="">
	<%end if%>
	<form action="meisai.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraMeisai">
	<table ALIGN="center"><tr height="10px"><td></td></tr></table>
	<!--検索条件ヘッダ-->
	<table ALIGN="center" WIDTH="425px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = GI_TABLE_BORDERCOLOR %>" bordercolordark="<% = GI_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GI_TABLE_BORDERCOLORLIGHT %>">
    <tr>
		<td  WIDTH="65px" bgcolor="<% = GI_TABLE_TITLE %>" nowrap>
			<font color="white">ランク</font>
		</td>
		<td  WIDTH="240px" bgcolor="<% = GI_TABLE_FIELD %>">
			<input type="radio" name="rdoSort" value="0" checked>金額
			<input type="radio" name="rdoSort" value="1">来店客数
			<input type="radio" name="rdoSort" value="2">来店回数
		</td>
		<td bgcolor="<% = GI_TABLE_FIELD %>" align="center">
			<input type="button" value="入力リセット" bgcolor="<% = GI_TABLE_FIELD %>" style="WIDTH: 100px;align: center;" id="reset1" name="btnReset" 
				onclick="reset();">
		</td>
	</tr>
   
	<%'if agintKBN = "1" then%>
		<tr>
			<td WIDTH="85px" bgcolor="<% = GI_TABLE_TITLE %>" nowrap>
				<font color="white">最新来店店舗</font>
			</td>
			<td bgcolor="<% = GI_TABLE_FIELD %>" colspan="2">
				<table BORDER="0" CELLSPACING="0" CELLPADDING="1">
					<tr>
						<td>
						
					<%if agintKBN = "0" and cstr(request("hidTenpoFlg")) = "1" then%>
						<input type="hidden" name="selTenpo" value="<%=agstrTenpoDataTbl(0,apintidx)%>">
						<%= agstrTenpoDataTbl(1,apintidx) %>
					<%else%>
							<select name="selTenpo" style="WIDTH: 200px" onchange="afDateDiff(this.value);">
								<option selected value="<%=agintHonbuCD%>">選択なし</option>
						<%
							for apintidx=0 to ubound(agstrTenpoDataTbl,2)
						%>
								<option value="<% = agstrTenpoDataTbl(0,apintidx)%>"><% = agstrTenpoDataTbl(1,apintidx) %></option>
						<%
							next
						%>
							</select>
					<%end if%>
						</td>
					</tr>
				</table>
			</td>
		</tr>
	<tr>
		<td  bgcolor="<% = GI_TABLE_TITLE %>" nowrap height="23px">
			<font color="white">分析範囲</font>
		</td>
		<td bgcolor="<% = GI_TABLE_FIELD %>" colspan="2">
			<label id="Hani"><%=agstrHaniFrom(0,0)%>(<%=asWeekDayName(agstrHaniFrom(0,0))%>)～<%=agstrHaniTo(0,0)%>(<%=asWeekDayName(agstrHaniTo(0,0))%>)</label>
		</td>
	</tr>
	<%'else%>
		<!--<input type="hidden" name="selTenpo" value="<%=Session("wk_BrcCD")%>">-->
	<%'end if%>
	</table>		
	
	<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
	<input type="hidden" name="hidPhase" value="1">
	<input type="hidden" name="hidDate" value="<%=agstrHaniFrom(0,0)%>(<%=asWeekDayName(agstrHaniFrom(0,0))%>)～<%=agstrHaniTo(0,0)%>(<%=asWeekDayName(agstrHaniTo(0,0))%>)">
	<input type="hidden" name="hidFrom" value="<%=format(agstrHaniFrom(0,0),"yyyy/mm/dd")%>">
	<input type="hidden" name="hidTo" value="<%=format(agstrHaniTo(0,0),"yyyy/mm/dd")%>">
	<input type="hidden" name="hidTenpoFlg" value="<%=request("hidTenpoFlg")%>">
	</form>
	</body>
	<script language="javascript">
	<!--
		function afDateDiff(xTenpo){
			var xFlg=0;
			
			<%for apintidx = 0 to ubound(agstrHaniFrom,2)%>
				if (<%=cint(agstrHaniFrom(1,apintidx))%>==xTenpo){
				Hani.innerHTML = "<%=agstrHaniFrom(0,apintidx)%>(<%=asWeekDayName(agstrHaniFrom(0,apintidx))%>)～<%=agstrHaniTo(0,apintidx)%>(<%=asWeekDayName(agstrHaniTo(0,apintidx))%>)"
				document.frmKensaku.hidDate.value="<%=agstrHaniFrom(0,apintidx)%>(<%=asWeekDayName(agstrHaniFrom(0,apintidx))%>)～<%=agstrHaniTo(0,apintidx)%>(<%=asWeekDayName(agstrHaniTo(0,apintidx))%>)"
				document.frmKensaku.hidFrom.value="<%=agstrHaniFrom(0,apintidx)%>"
				document.frmKensaku.hidTo.value="<%=agstrHaniTo(0,apintidx)%>"
				xFlg=1;
				}
			<%next%>
			if (xFlg==0){
				Hani.innerHTML = "<%=agstrHaniFrom(0,0)%>(<%=asWeekDayName(agstrHaniFrom(0,0))%>)～<%=agstrHaniTo(0,0)%>(<%=asWeekDayName(agstrHaniTo(0,0))%>)"
				document.frmKensaku.hidDate.value="<%=agstrHaniFrom(0,0)%>(<%=asWeekDayName(agstrHaniFrom(0,0))%>)～<%=agstrHaniTo(0,0)%>(<%=asWeekDayName(agstrHaniTo(0,0))%>)"			
				document.frmKensaku.hidFrom.value="<%=agstrHaniFrom(0,0)%>"
				document.frmKensaku.hidTo.value="<%=agstrHaniTo(0,0)%>"
			}
		}
	-->
	</script>
	</html>
<%
End Sub

function asWeekDayName(xDate)
	
	select case weekday(cdate(xDate))
	case 1
		asWeekDayName = "日"
	case 2
		asWeekDayName = "月"
	case 3
		asWeekDayName = "火"
	case 4
		asWeekDayName = "水"
	case 5
		asWeekDayName = "木"
	case 6
		asWeekDayName = "金"
	case 7
		asWeekDayName = "土"
	end select
	
end function
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/22 Ver 001 版数を001とする  by 宮城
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
