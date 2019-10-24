<%@ Language=VBScript %>
<% Option Explicit 
'************************************************************************
'*  ファイル名　　: kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: RFM分析照会の検索画面を作成
'*  備考　　　　　:
'*  更新履歴	  : 2002/01/11 Ver 001 版数を001とする  by 宮城
'*  　　　　	  : 2008/07/16 Rev 8.7.16 店舗ログイン時自店舗のみ表示対応(URLのhidTenpoFlgにて判定) by 大庭
'*              　: 2010/06/17 Rev 10.6.17 FランクFromToとMランクFromのコンボの表示の不具合を修正  by 田坂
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
	'JAVA作成
	'call asJavaChk
	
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
		call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & apstrSql, "Error","gif210")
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
			   			   
	if agintKBN = "0" and cstr(request("hidTenpoFlg")) ="1" then
		apstrSql = apstrSql & _
				   " and 店舗CD = " & aplngTenpoCd
	end if

	apstrSql = apstrSql & _
		   " ORDER BY 店舗CD" 
	
	select case cfMkArraySearchData(apstrSql,agstrTenpoDataCnt,agstrTenpoDataTbl,True)
	case SQL_NG
	'ｴﾗｰ
		agintError = SQL_NG
		call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & apstrSql, "Error","gif210")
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
		call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & apstrSql, "Error","gif210")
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
		call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & apstrSql, "Error","gif210")
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 1
		exit function
	case SQL_SUCCESS
	end select
	
	'agstrHaniFrom = Format(DateAdd("m", -cint(aptemp(0,0)), Now), "yyyy/mm/dd")
	'agstrHaniTo = Format(DateAdd("d", -1, Now), "yyyy/mm/dd")
	
	redim preserve agstrHaniFrom(1,ubound(aptemp,2))
	redim preserve agstrHaniTo(1,ubound(aptemp,2))
	
	for apintidx = 0 to ubound(aptemp,2)
		agstrHaniFrom(0,apintidx) = Format(DateAdd("m", -cint(aptemp(0,apintidx)), Now), "yyyy/mm/dd")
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
'*          　: 2010/06/17 Rev 10.6.17 FランクFromToとMランクFromのコンボの表示の不具合を修正  by 田坂
'************************************************************************
dim apintIdx
dim apintyyyy
dim apintmm
dim apintd
dim apdate
%>
	<!--HTML本文開始-->
	<!--<body onload="afGetYoubiFrom();afGetYoubiTo();">-->
	<body>
	<label></label>
	<form action="meisai.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraMeisai">
	<!--検索条件ヘッダ-->
	<table ALIGN="center" WIDTH="450px" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = GI_TABLE_BORDERCOLOR %>" bordercolordark="<% = GI_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GI_TABLE_BORDERCOLORLIGHT %>">
    <tr>
		<td  bgcolor="<% = GI_TABLE_TITLE %>" width="90px">
			<font color="white">出力順</font>
		</td>
		<td  bgcolor="<% = GI_TABLE_FIELD %>"  colspan="2" width="180px">
			<select name="rdoSort">
				<option value="0" selected>氏名順</option>
				<option value="1" >R順</option>
				<option value="2">F順</option>
				<option value="3">M順</option>
				<option value="4">総合順</option>
			</select>
		</td>
		<td bgcolor="<% = GI_TABLE_FIELD %>" align="center"  colspan="2" width="180px">
			<input type="button" value="入力リセット" bgcolor="<% = GI_TABLE_FIELD %>" style="WIDTH: 100px;align: center;" id="reset1" name="btnReset" 
				onclick="reset();">
		</td>
	</tr>
	<%'if agintKBN = "1" then%>
		<tr>
			<td WIDTH="85px" bgcolor="<% = GI_TABLE_TITLE %>" >
				<font color="white">最新来店店舗</font>
			</td>
			<td bgcolor="<% = GI_TABLE_FIELD %>" colspan="4">
				<table BORDER="0" CELLSPACING="0" CELLPADDING="1">
					<tr>
						<td>
						
					<%if agintKBN = "0" and request("hidTenpoFlg") = "1" then%>
						<input type="hidden" name="selTenpo" value="<% = agstrTenpoDataTbl(0,apintidx)%>">
						<% = agstrTenpoDataTbl(1,apintidx) %>
					<%else%>
							<select name="selTenpo" style="WIDTH: 180px" onchange="afDateDiff(this.value);">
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
	<%'else%>
		<!--<input type="hidden" name="selTenpo" value="<%=Session("wk_BrcCD")%>">-->
	<%'end if%>
	<tr>
		<td  bgcolor="<% = GI_TABLE_TITLE %>" rowspan="2">
			<font color="white">ランク指定</font>
		</td>
		<td  bgcolor="<% = GI_TABLE_TITLE %>" width="60px">
			<font color="white">総ランク</font>
		</td>
		<td  bgcolor="<% = GI_TABLE_FIELD %>">
			<select name="rdoRangeSFrom">
				<option value="5">5</option>
				<option value="4">4</option>
				<option value="3">3</option>
				<option value="2">2</option>
				<option value="1" selected>1</option>
			</select>～
			<select name="rdoRangeSTo">
				<option value="5" selected>5</option>
				<option value="4">4</option>
				<option value="3">3</option>
				<option value="2">2</option>
				<option value="1">1</option>
			</select>
		</td>
		<td  bgcolor="<% = GI_TABLE_TITLE %>" width="60px">
			<font color="white">Rランク</font>
		</td>
		<td  bgcolor="<% = GI_TABLE_FIELD %>">
			<select name="rdoRangeRFrom">
				<option value="5">5</option>
				<option value="4">4</option>
				<option value="3">3</option>
				<option value="2">2</option>
				<option value="1" selected>1</option>
			</select>～
			<select name="rdoRangeRTo">
				<option value="5" selected>5</option>
				<option value="4">4</option>
				<option value="3">3</option>
				<option value="2">2</option>
				<option value="1">1</option>
			</select>
		</td>
	</tr>
	<tr>
		
		<td  bgcolor="<% = GI_TABLE_TITLE %>" width="60px">
			<font color="white">Fランク</font>
		</td>
		<td  bgcolor="<% = GI_TABLE_FIELD %>">
			<select name="rdoRangeFFrom">
				<option value="5">5</option>
				<option value="4">4</option>
				<option value="3">3</option>
				<option value="2">2</option>
				<option value="1"selected>1</option>
			</select>～
			<select name="rdoRangeFTo">
				<option value="5"selected>5</option>
				<option value="4">4</option>
				<option value="3">3</option>
				<option value="2">2</option>
				<option value="1">1</option>
			</select>
		</td>
		<td bgcolor="<% = GI_TABLE_TITLE %>" width="60px">
			<font color="white">Mランク</font>
		</td>
		<td  bgcolor="<% = GI_TABLE_FIELD %>">
			<select name="rdoRangeMFrom">
				<option value="5" >5</option>
				<option value="4">4</option>
				<option value="3">3</option>
				<option value="2">2</option>
				<option value="1"selected>1</option>
			</select>～
			<select name="rdoRangeMTo">
				<option value="5"selected>5</option>
				<option value="4">4</option>
				<option value="3">3</option>
				<option value="2">2</option>
				<option value="1">1</option>
			</select>
		</td>
	</tr>
	</table>		
	<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
	<INPUT type="hidden" name="selKensu" value=10>
	<INPUT type="hidden" name="hidPhase" value=0>
	<INPUT type="hidden" name="hidKensakuHoukou" value=0>
	<INPUT type="hidden" name="hidRcdNumber" value=0>
	<input type="hidden" name="hidFrom" value="<% = format(agstrHaniFrom(0,0),"yyyymmdd") %>">
	<input type="hidden" name="hidTo" value="<% = format(agstrHaniTo(0,0),"yyyymmdd") %>">
	<input type="hidden" name="hidKbn" value="<%=agintKBN%>">
	<input type="hidden" name="hidHaniFrom" value="<% = format(agstrHaniFrom(0,0),"yyyy/mm/dd") %>">
	<input type="hidden" name="hidHaniTo" value="<% = format(agstrHaniTo(0,0),"yyyy/mm/dd") %>">
	<input type="hidden" name="selPrint" value="0">
	<input type="hidden" name="hidHonbuCD" value="<% = agintHonbuCD %>">
	</form>
	</body>
	<script language="javascript">
	<!--
		function afDateDiff(xTenpo){
			var xFlg=0;
			
			<%for apintidx = 0 to ubound(agstrHaniFrom,2)%>
				if (<%=cint(agstrHaniFrom(1,apintidx))%>==xTenpo){
				document.frmKensaku.hidHaniFrom.value="<%=agstrHaniFrom(0,apintidx)%>"
				document.frmKensaku.hidHaniTo.value="<%=agstrHaniTo(0,apintidx)%>"
				xFlg=1;
				}
			<%next%>
			if (xFlg==0){
				document.frmKensaku.hidHaniFrom.value="<%=agstrHaniFrom(0,0)%>"
				document.frmKensaku.hidHaniTo.value="<%=agstrHaniTo(0,0)%>"			}
		}
	-->
	</script>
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

Sub asJavaChk()
'************************************************************************
'*  関数名　　: Sub asJavaChk() 
'*  版数　　　: 001
'*  機能概要　: JAVA文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/11 Ver 001 版数を001とする  by 宮城
'************************************************************************
%>
<script language="javascript">
<!--
function afChkData(){
	<% csDatecompare "frmKensaku.selFromYear", "frmKensaku.selFromMonth", "frmKensaku.selFromDay","frmKensaku.selToYear","frmKensaku.selToMonth","frmKensaku.selToDay" %>
	<% csChkDate "frmKensaku.selFromYear", "frmKensaku.selFromMonth", "frmKensaku.selFromDay" %>
	<% csChkDate "frmKensaku.selToYear", "frmKensaku.selToMonth", "frmKensaku.selToDay" %>
	//システム日付以降はエラー
	if (afSysDateCompare(document.frmKensaku.selFromYear,document.frmKensaku.selFromMonth,document.frmKensaku.selFromDay)==false){return false};
	if (afSysDateCompare(document.frmKensaku.selToYear,document.frmKensaku.selToMonth,document.frmKensaku.selToDay)==false){return false};
	
	<% call csFuncToHankaku %>
	<% call csFuncIsNumeric %>
	
	if (csFuncToHankaku(document.frmKensaku.txtKaisuFrom)==false){return false;}
	if (csFuncIsNumeric(document.frmKensaku.txtKaisuFrom)==false){return false;}
	if (csFuncToHankaku(document.frmKensaku.txtKaisuTo)==false){return false;}
	if (csFuncIsNumeric(document.frmKensaku.txtKaisuTo)==false){return false;}
	
	if (document.frmKensaku.txtKaisuFrom.value!=""&&document.frmKensaku.txtKaisuTo.value!=""){
	if (document.frmKensaku.txtKaisuFrom.value>document.frmKensaku.txtKaisuTo.value){
	alert("来店回数の範囲設定が誤っています")
	return false;
	}}
	if (csFuncToHankaku(document.frmKensaku.txtKingakuFrom)==false){return false;}
	if (csFuncIsNumeric(document.frmKensaku.txtKingakuFrom)==false){return false;}
	if (csFuncToHankaku(document.frmKensaku.txtKingakuTo)==false){return false;}
	if (csFuncIsNumeric(document.frmKensaku.txtKingakuTo)==false){return false;}
	
	if (document.frmKensaku.txtKingakuFrom.value!=""&&document.frmKensaku.txtKingakuTo.value!=""){
	if (document.frmKensaku.txtKingakuFrom.value>document.frmKensaku.txtKingakuTo.value){
	alert("金額合計の範囲設定が誤っています")
	return false;
	}}
	return true;
}
//曜日名表示
function afGetYoubiFrom()
{
	<% csGetDayname "document.frmKensaku.selFromYear", _
					"document.frmKensaku.selFromMonth", _
					"document.frmKensaku.selFromDay","YoubiFrom" %>
	return true;
}
function afGetYoubiTo()
{
	<% csGetDayname "document.frmKensaku.selToYear", _
					"document.frmKensaku.selToMonth", _
					"document.frmKensaku.selToDay","YoubiTo" %>
	return true;
}
//システム日付大小比較チェック
function afSysDateCompare(xYear,xMonth,xDay)
{
	var xFrom = document.frmKensaku.hidFrom.value;
	var xTo = document.frmKensaku.hidTo.value;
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
	if (eval(xTaisyoTo) < eval(xFrom)){
		alert("分析範囲以外の日付は入力できません");
		return false;
	}
	//大小比較
	if (eval(xTaisyoTo) > eval(xTo)){
		alert("分析範囲以外の日付は入力できません");
		return false;
	}
	return true;
}
-->
</script>
<%end sub%>