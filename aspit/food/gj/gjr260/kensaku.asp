<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<%
'************************************************************************
'*  ファイル名	: kensaku.asp
'*  版数		: 001
'*  機能概要	: 検索画面を表示
'*  備考		:
'*  更新履歴	: 2010/06/09 Rev10.6.9 新規作成 by 宮本
'************************************************************************
	'■ 変数宣言
	Dim apintErrCd
	Dim aplngShiireCd
	'企業一覧用配列
	Dim aparrKigyoDataTbl()
	Dim apintKigyoDataCnt
	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">
<script language="javascript">
<!--

history.forward();

//対象日チェック
function afTaishobiChk()
{
	//日付の妥当性チェック
	<% csChkDate "document.frmSearch.TaishoFrom_Year","document.frmSearch.TaishoFrom_Month","document.frmSearch.TaishoFrom_Day" %>
	<% csChkDate "document.frmSearch.TaishoTo_Year","document.frmSearch.TaishoTo_Month","document.frmSearch.TaishoTo_Day" %>

	//大小比較チェック
	<% csDatecompare "document.frmSearch.TaishoFrom_Year","document.frmSearch.TaishoFrom_Month","document.frmSearch.TaishoFrom_Day","document.frmSearch.TaishoTo_Year","document.frmSearch.TaishoTo_Month","document.frmSearch.TaishoTo_Day" %>

	return true;
}

//曜日名表示
function afGetYoubiFrom()
{
	<% csGetDayname "document.frmSearch.TaishoFrom_Year","document.frmSearch.TaishoFrom_Month","document.frmSearch.TaishoFrom_Day","YoubiFrom" %>
	return true;
}

function afGetYoubiTo()
{
	<% csGetDayname "document.frmSearch.TaishoTo_Year","document.frmSearch.TaishoTo_Month","document.frmSearch.TaishoTo_Day","YoubiTo" %>
	return true;
}

//チェックボックス状態変更
function afChgCheckBox(vVal)
{
	if (vVal == 0){
		//店舗別選択時
		frmSearch.chkHyouji.disabled = false;
	}else{
		//食材別選択時
		frmSearch.chkHyouji.disabled = true;
		frmSearch.chkHyouji.checked = false;
		frmSearch.hidChkHyouji.value = 0;
	}
}

//チェックボックスクリック処理
function afClickCheckBox()
{
	if (frmSearch.chkHyouji.checked == true){
		frmSearch.hidChkHyouji.value = 1;
		frmSearch.hidHyouji.value=1;
	}else{
		frmSearch.hidChkHyouji.value = 0;
		frmSearch.hidHyouji.value=0;
	}
}

function ajGetCookie() {
	var jKbn;
	//表示条件
	jKbn = csGetCookie("DefHyouji");
	if(jKbn == "") {
		//初期表示の場合
		frmSearch.rdoHyouji[0].checked = true;
	} else {
		if(jKbn == "1") {
			//店舗改行有の場合
			frmSearch.rdoHyouji[0].checked = true;
			frmSearch.chkHyouji.checked = true;
		} else {
			frmSearch.rdoHyouji[jKbn].checked = true;
		}
	}
/*
	var jKbn;
	//店舗改行有
	jKbn = csGetCookie("DefChkHyouji");
	if((jKbn == "") || (jKbn == 0)) {
		frmSearch.chkHyouji.checked = false;
	} else {
		frmSearch.chkHyouji.checked = true;
	}
*/
	var jKbn;
	//データ対象
	jKbn = csGetCookie("DefTaisyo");
	if(jKbn == "") {
		frmSearch.rdoTaisyo[0].checked = true;
	} else {
		frmSearch.rdoTaisyo[jKbn].checked = true;
	}
	
}

function ajSetCookie(){
	//表示条件
	for (jKbn=0;jKbn<2;jKbn++){
		if (frmSearch.rdoHyouji[jKbn].checked==true){
			csSetCookie("DefHyouji", jKbn);
			break;
		}
	}
	
	//店舗改行有
	if (frmSearch.rdoHyouji.checked==true){
		csSetCookie("DefChkHyouji", 1);
	}else{
		csSetCookie("DefChkHyouji", 0);
	}
	
	//データ対象
	for (jKbn=0;jKbn<3;jKbn++){
		if (frmSearch.rdoTaisyo[jKbn].checked==true){
			csSetCookie("DefTaisyo", jKbn);
			break;
		}
	}
}

-->
</script>
</head>
<%
	call csGetCookie	'クッキー取得関数の呼び出し
	call csSetCookie	'クッキー設定関数の呼び出し
%>

<%
	'主処理
    Call asMain
%>


<%
Sub asMain()
'************************************************************************
'*  関数名		: Sub asMain() 
'*  版数		: 001
'*  機能概要	: ﾒｲﾝ処理
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴	: 2010/06/09 Rev10.6.9 新規作成 by 宮本
'************************************************************************
	
	'ｾｯｼｮﾝ値のｾｯﾄ
	aplngShiireCd = CLng(Trim(CStr(Session("wk_ComCD"))))
	
	'企業一覧データ取得
	If Not afGetKigyo() Then
		Call asErr_HTML()
		Exit Sub
	End If
	
	'HTML作成
	Call asEditHtml
	
End Sub
%>


<%
Function afGetKigyo()
'************************************************************************
'*  関数名		: Function afGetKigyo() 
'*  版数		: 001
'*  機能概要	: ﾒｲﾝ処理
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		: 
'*  更新履歴	: 2010/06/09 Rev10.6.9 新規作成 by 宮本
'************************************************************************
	Dim xSql
	
	afGetKigyo = False
	
	xSql = ""
	xSql = xSql & "SELECT M_企業仕入先.企業CD"
	xSql = xSql & "     , M_企業.企業略称"
	xSql = xSql & "  FROM M_企業仕入先"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_企業"
	xSql = xSql & "    ON M_企業仕入先.企業CD = M_企業.企業CD"
	xSql = xSql & " WHERE 仕入先CD = " & aplngShiireCd
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       M_企業仕入先.企業CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, apintKigyoDataCnt, aparrKigyoDataTbl, True)
		Case SQL_NG
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afGetKigyo(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gjr260")
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = 1
			Exit Function
	End Select
	
	'正常終了
	afGetKigyo = True
End Function
%>



<%
Sub asEditHtml()
'************************************************************************
'*  関数名		: Sub asEditHtml() 
'*  版数		: 001
'*  機能概要	: HTML作成
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴	: 2010/06/09 Rev10.6.9 新規作成 by 宮本
'************************************************************************
Dim aplngYear_First		'年始め
Dim aplngYear_Last		'年終わり
Dim aplngIdx			'ループカウンタ
Dim apintDate
Dim apintYear
Dim apintMonth

	call csOpenTenpoSubWin_select()
	
	'年始め、終わりセット
	aplngYear_First = DatePart("yyyy",dateadd("yyyy",-1,now))
	aplngYear_Last = DatePart("yyyy",dateadd("yyyy",1,now))
	
	apintYear=DatePart("yyyy",now)			'当年
	apintMonth=DatePart("m",now)			'当月
	apintDate=DatePart("d",now)				'当日
    
%>
<script Language="JavaScript">
<!--
function ajReset(){
	frmSearch.reset();
	afGetYoubiFrom();
	afGetYoubiTo();
	ajGetCookie();
}
//-->
</script>
<body onload="ajReset();">
<form action="crw.asp" method="POST" name="frmSearch" target="fraCrw">
	<table width="100%" height="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr align="center">
		<td>
			<table width="340px" BORDER="1" CELLSPACING="1" bordercolor="#808080" bordercolordark="#C0C0C0" bordercolorlight="#8DBC8F">
			<%'表示条件(rdoHyouji) - 0:店舗別 1:店舗改行有 2:食材別%>
			<tr>
				<td width="80px" align="left" bgcolor="<% = REFER_TABLE_TITLE %>">
					<font color="white">表示条件</font>
				</td>
	            <td width="260px" bgcolor="<% = REFER_TABLE_FIELD %>">
					<input type="radio" value="0" name="rdoHyouji" onclick="afChgCheckBox(0);frmSearch.hidHyouji.value=0;">店舗別
					（<input type="checkbox" value="0" name="chkHyouji" onclick="afClickCheckBox();">店舗改行有 ）
					<input type="radio" value="2" name="rdoHyouji" onclick="afChgCheckBox(1);frmSearch.hidHyouji.value=2;">食材別
	            </td>
					<input type="hidden" name="hidChkHyouji" value=0>
					<input type="hidden" name="hidHyouji" value=0>
			</tr>
			<%'データ対象(rdoTaisyo) - 0:受注 1:受注予定 2:全て%>
			<tr>
				<td width="80px" align="left" bgcolor="<% = REFER_TABLE_TITLE %>">
					<font color="white">データ対象</font>
				</td>
			     <td width="260px" bgcolor="<% = REFER_TABLE_FIELD %>" id="idOutKbn">
					<input type="radio" value="0" name="rdoTaisyo" onclick="frmSearch.hidTaisyo.value=0;">受注
					<input type="radio" value="1" name="rdoTaisyo" onclick="frmSearch.hidTaisyo.value=1;">受注予定
					<input type="radio" value="2" name="rdoTaisyo" onclick="frmSearch.hidTaisyo.value=2;">全て
				 </td>
					<input type="hidden" name="hidTaisyo" value=0>
			</tr>
			<%'納品日FROM(TaishoFrom_Year, TaishoFrom_Month, TaishoFrom_Day)%>
			<tr>
				<td WIDTH="80px" bgcolor="<% = REFER_TABLE_TITLE %>" nowrap>
					<font color="white">納品日</font></td>
				<td noWrap HEIGHT="20px" bgcolor="<% = REFER_TABLE_FIELD %>" colspan="2">
					<!--年From-->
					<select size="1" name="TaishoFrom_Year" style="HEIGHT: 20px; WIDTH: 55px" onChange="afGetYoubiFrom();">
					<%
					for aplngIdx = aplngYear_First to aplngYear_Last
						if aplngIdx = apintYear then	'システム年か？%>
							<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
						<%else%>
							<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
						end if			
					next 
					%></select>年
					<!--月From-->
					<select size="1" name="TaishoFrom_Month" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiFrom();">
					<%
					for aplngIdx = 1 to  12
				
						if aplngIdx = apintMonth then	'システム月か？%>
							<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
						<%else%>
							<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
						end if
					next 
					%></select>月
					<!--日From-->
					<select size="1" name="TaishoFrom_Day" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiFrom();">
					<%
					for aplngIdx = 1 to  31
						if aplngIdx = apintDate then	%>
							<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
						<%else%>
							<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
						end if			
					next 
					%></select>日
					<font id="YoubiFrom"></font>&nbsp;～　<br>

			<%'納品日TO(TaishoTo_Year, TaishoTo_Month, TaishoTo_Day)%>
					<!--年To-->
					<select size="1" name="TaishoTo_Year" style="HEIGHT: 20px; WIDTH: 55px" onChange="afGetYoubiTo();">
					<%
					for aplngIdx = aplngYear_First to  aplngYear_Last
						if aplngIdx = apintYear then	'システム年か？%>
							<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
						<%else%>
							<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
						end if			
					next 
					%></select>年
					<!--月To-->
					<select size="1" name="TaishoTo_Month" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiTo();">
					<%
					for aplngIdx = 1 to  12
						if aplngIdx = apintMonth then	'システム月か？%>
							<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
						<%else%>
							<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
						end if			
					next 
					%></select>月
					<!--日To-->
					<select size="1" name="TaishoTo_Day" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiTo();">
					<%
					for aplngIdx = 1 to  31
						if (aplngIdx = apintDate) then	%>
							<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
						<%else%>
							<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
						end if			
					next 
					%></select>日
					<font id="YoubiTo"></font></td></tr>
			<%'企業選択(selKigyo) - NOSELECT:選択なし, その他:選択企業CD%>
			<tr>
				<td align="left" bgcolor="<% = REFER_TABLE_TITLE %>">
					<font color="white">企業名称</font>
				</td>
	            <td bgcolor="<% = REFER_TABLE_FIELD %>">
					<select name="selKigyo" style="width:100%">
						<%Call csMakeList(aparrKigyoDataTbl, 0, 1, Null, True, apintKigyoDataCnt)%>
				</select>
	            </td>
			</tr>
			</table>
	    </td>
	</tr>
	</table>
</form>
</body>
</html>
<%
End Sub
%>

<%
Sub asErr_HTML()
'************************************************************************
'*  関数名		: Sub asErr_HTML() 
'*  版数		: 001
'*  機能概要	: エラーのHTML文作成
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴	: 2010/06/09 Rev10.6.9 新規作成 by 宮本
'************************************************************************
	Dim xMsg
	
	Select Case apintErrCd
		Case 1
			xMsg = "検索データはありませんでした"
		Case 99
			xMsg = "処理がタイムアウトになりました。時間をおいて再度実行してください"
	End Select
	
%>
<body>
<table width="100%" height="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
<tr align="center">
	<td nowrap align="center">
		<font color="red"><strong><%= xMsg%></strong></font>
	</td>
</tr>
</table>
</body>
</html>
<%
End Sub
%>