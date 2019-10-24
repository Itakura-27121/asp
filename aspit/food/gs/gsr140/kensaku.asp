<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<%
'************************************************************************
'*  ファイル名	: kesaku.asp
'*  版数			: 001
'*  機能概要		: 検索画面を表示
'*  備考			:
'*  更新履歴		: 2002/08/27 Ver 001 版数を001とする  by 山村
'*  　　　　　　  　: 2010/03/21 Ver 10.3.21 SVF化 by M.Iiduka
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PURCHASE_STYLESHEET %>">

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function afPreview()
{
	document.frmKensaku.action='crw.asp?hidPage='+ csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime');
	document.frmKensaku.target = "RptFrame";
	frmKensaku.submit();
}
	
//対象日チェック
function afTaishobiChk()
{
	frmKensaku.hidSysTime.value="";
	frmKensaku.hidReset.value="";
	if (frmKensaku.txtDenpNo.value=="") {
	//日付の妥当性チェック
	<% csChkDate "document.frmKensaku.TaishoFrom_Year","document.frmKensaku.TaishoFrom_Month","document.frmKensaku.TaishoFrom_Day" %>
	<% csChkDate "document.frmKensaku.TaishoTo_Year","document.frmKensaku.TaishoTo_Month","document.frmKensaku.TaishoTo_Day" %>

	//大小比較チェック
	<% csDatecompare "document.frmKensaku.TaishoFrom_Year","document.frmKensaku.TaishoFrom_Month","document.frmKensaku.TaishoFrom_Day","document.frmKensaku.TaishoTo_Year","document.frmKensaku.TaishoTo_Month","document.frmKensaku.TaishoTo_Day" %>
	}else{
	<% csToHankaku "frmKensaku.txtDenpNo" %>
		//数値チェック
		if (csFuncIsCode(frmKensaku.txtDenpNo)){
			return true;
		}
		return false;
	}
	return true;
}

//曜日名表示
function afGetYoubiFrom()
{
	<% csGetDayname "document.frmKensaku.TaishoFrom_Year","document.frmKensaku.TaishoFrom_Month","document.frmKensaku.TaishoFrom_Day","YoubiFrom" %>
	return true;
}

function afGetYoubiTo()
{
	<% csGetDayname "document.frmKensaku.TaishoTo_Year","document.frmKensaku.TaishoTo_Month","document.frmKensaku.TaishoTo_Day","YoubiTo" %>
	return true;
}
<%
	call csFuncIsCode 
%>

var subWin;
function asShiireOpen()
{
var aplngTenpoCd
	if(frmKensaku.selTenpo.value=='NOSELECT'){
		aplngTenpoCd=null}
	else{
		aplngTenpoCd=frmKensaku.selTenpo.value}
	csOpenSiireSubWin('frmKensaku.selShiiresaki',aplngTenpoCd);
}

function ajGetCookie() {
	var jKbn;
	//伝票区分
	jKbn = csGetCookie("DefaultSel");
	if(jKbn == "") {
		frmKensaku.radDenpKbn[0].checked = true;
	} else {
		frmKensaku.radDenpKbn[jKbn].checked = true;
	}
}

function ajSetCookie(){
	for (jKbn=0;jKbn<4;jKbn++){
		if (frmKensaku.radDenpKbn[jKbn].checked==true){
			csSetCookie("DefaultSel", jKbn);
			break;
		}
	}
}
//ｻﾌﾞｳｨﾝﾄﾞｳのｸﾛｰｽﾞ
function asWindowClose()
{
	if (subWin!=null){
		subWin.close();
	}
}
//-->
</script>
</head>
<%
	call csGetCookie	'クッキー取得関数の呼び出し
	call csSetCookie	'クッキー設定関数の呼び出し
%>

<%
'変数宣言
Dim aplngKigyoCd						'所属企業コード
Dim aplngTenpoCd						'所属店舗コード
Dim apintTenpoKbn						'店舗区分
Dim apstrShiiresakiTbl()				'仕入先保存配列
Dim apintShiiresakiCnt					'仕入先件数
Dim apstrTenpoTbl()						'店舗保存配列
Dim apintTenpoCnt						'店舗件数
Dim apintError							'エラー処理コード
Dim apintResult							'検索結果フラグ
Dim agstrDateF                          '決算日より求めた月度初日
Dim agstrDateT                          '決算日より求めた月度最終日

	call asMain()
	call csOpenTenpoSubWin()
	call csOpenSiireSubWin()

	'データベース接続解除
	call cfCloseDatabase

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
'*  更新履歴  : 2002/08/27 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xStr
Dim xCount
Dim xTemp()

On Error Resume Next

	'セッションチェック
	if not cfSessionChk then exit sub

	'データベース接続
	call cfConnectDatabase

	aplngKigyoCd = Session("wk_ComCD")
	aplngTenpoCd = Session("wk_BrcCD")
	
	'店舗区分取得
	xStr = "SELECT 店舗区分 FROM M_店舗 WHERE 企業CD = " & aplngKigyoCd & " AND 店舗CD = " & aplngTenpoCd
	select case cfMkArraySearchData(xStr,xCount,xTemp,false)
	case SQL_DATA_NONE
		apintError=2
		call asErrorHTML
		exit sub
	case SQL_NG
		call csOutputLogTxt(err.number, "asMain(kensaku.asp):" & err.Description & "【SQL】" & xStr, "Error","gsr140")
		apintError=99
		call asErrorHTML
		exit sub
	case else
		'店舗区分取得　0:店舗,1:本部,2:配送
		apintTenpoKbn=xTemp(0,0)
	end select

	if cint(apintTenpoKbn) = 1 then
	'本部起動時	
		'閉店店舗基準日取得
		select case cfGetKijunbi(aplngKigyoCd,agstrDateF,false)
		case SQL_NG
			call csOutputLogTxt(err.number, "asMain(kensaku.asp)内、cfGetKijunbiにてエラー", "Error","gsr140")
			apintError=99
			call asErrorHTML
			exit sub
		end select
		
		'店舗取得	       
	    select case cfGetTenpo(aplngKigyoCd,agstrDateF,"",apintTenpoCnt,apstrTenpoTbl,false)
		case SQL_DATA_NONE
			apintError=2
			call asErrorHTML
			exit sub
		case SQL_NG
			call csOutputLogTxt(err.number, "asMain(kensaku.asp)内、cfGetTenpoにてエラー", "Error","gsr140")
			apintError=99
			call asErrorHTML
			exit sub
		case else
			'仕入先取得	
			xStr = " SELECT M_店舗仕入先選択.仕入先CD, M_企業仕入先.仕入先略称,M_店舗仕入先選択.店舗CD" & _ 
			       " FROM M_店舗仕入先選択,M_企業仕入先 " & _
			       " WHERE M_店舗仕入先選択.企業CD =" & aplngKigyoCd & _
			       " AND M_店舗仕入先選択.企業CD = M_企業仕入先.企業CD " & _
			       " AND M_店舗仕入先選択.仕入先CD = M_企業仕入先.仕入先CD " & _
			       " ORDER BY M_店舗仕入先選択.店舗CD,M_店舗仕入先選択.優先順位,M_店舗仕入先選択.仕入先CD "  
			apintResult=cfMkArraySearchData(xStr,apintShiiresakiCnt,apstrShiiresakiTbl,false)
			select case apintResult
			    case SQL_DATA_NONE
					agintError=1
					call asErrorHTML
			    case SQL_NG
					call csOutputLogTxt(err.number, "asMain(kensaku.asp):" & err.Description & "【SQL】" & xStr, "Error","gsr140")
					agintError=99
					call asErrorHTML
			    case else
					cgstrSecondValueNm	= "valShiire"								'仕入先リストボックスVALUE JAVA格納配列名
					cgstrSecondTextNm = "txtShiire"									'仕入先リストボックスTEXT JAVA格納配列名
					cgstrSecondCountNm	= "cntShiire"								'仕入先リスト店舗毎カウント JAVA格納配列名
					call csMoveArray(apstrTenpoTbl,cgintFirst)						'配列セット(店舗)
					call csMoveArray(apstrShiiresakiTbl,cgintSecond)				'配列セット(仕入先)
					call csMakeSecondArray(apintResult,apintTenpoCnt,0,2,0,1)		'Java配列セット
					call csChgSecondListValue
			        call asMakeHTML
			end select 
		end select

	else
	'店舗起動時
		'仕入先取得	
		xStr = " SELECT M_店舗仕入先選択.仕入先CD, M_企業仕入先.仕入先略称" & _ 
		       " FROM M_店舗仕入先選択,M_企業仕入先 " & _
		       " WHERE M_店舗仕入先選択.企業CD =" & aplngKigyoCd & _
		       " AND M_店舗仕入先選択.店舗CD = " & aplngTenpoCd & _
		       " AND M_店舗仕入先選択.企業CD = M_企業仕入先.企業CD " & _
		       " AND M_店舗仕入先選択.仕入先CD = M_企業仕入先.仕入先CD " & _
		       " ORDER BY M_店舗仕入先選択.優先順位,M_店舗仕入先選択.仕入先CD"
		select case cfMkArraySearchData(xStr,apintShiiresakiCnt,apstrShiiresakiTbl,false)
		    case SQL_DATA_NONE
				apintError=1
				call asErrorHTML
		    case SQL_NG
				call csOutputLogTxt(err.number, "asMain(kensaku.asp):" & err.Description & "【SQL】" & xStr, "Error","gsr140")
				apintError=99
				call asErrorHTML
		    case else
		        call asMakeHTML
		end select 

	end if
		
End Sub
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
'*  更新履歴  : 2002/08/27 Ver 001 版数を001とする  by 山村
'*  　　　　　: 2010/03/21 Ver 10.3.21 SVF化 by M.Iiduka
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
	frmKensaku.reset();
	afGetYoubiFrom();
	afGetYoubiTo();
	ajGetCookie();
<% if cint(apintTenpoKbn) = 1 then %>
	csChgSecondListValue(frmKensaku.selShiiresaki,frmKensaku.selTenpo.selectedIndex,null,true,true,valShiire,txtShiire,cntShiire,0,true);
<%	end if	%>
}
//-->
</script>

<!--HTML本文開始-->
<body onload="ajReset();" onunload="asWindowClose();">

	<!--検索条件ヘッダ-->
	<table height="100%" width="100%" align="center">
	<tr><td>
	<form action="javascript:void(0);" method="POST" name="frmKensaku" target="fraMeisai">

	<!--検索条件-->
	<table WIDTH="400px" BORDER="1" CELLSPACING="1" CELLPADDING="0" align="center" bordercolor="<% = PURCHASE_TABLE_BORDERCOLOR %>" bordercolordark="<% = PURCHASE_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = PURCHASE_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td WIDTH="80px" bgcolor="<% = PURCHASE_TABLE_TITLE %>" nowrap>
			<font color="white">精算仕入日</font></td>
		<td noWrap HEIGHT="20px" bgcolor="<% = PURCHASE_TABLE_FIELD %>" colspan="2">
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
	<tr height="23px">
		<td align="left" bgcolor="<% = PURCHASE_TABLE_TITLE %>" ><font color="white">伝票区分</font></td>
		<td align="left" bgcolor="<% = PURCHASE_TABLE_FIELD %>" nowrap colspan="2">
			<input type="radio" name="radDenpKbn" value="1">新規
			<input type="radio" name="radDenpKbn" value="2">返品
			<input type="radio" name="radDenpKbn" value="0">発注分
			<input type="radio" name="radDenpKbn" value="9">全て</td></tr>

<% if cint(apintTenpoKbn) = 1 then %>
	<!--店舗名-->
	<tr>
		<td align="left" bgcolor="<% = PURCHASE_TABLE_TITLE %>" ><font color="white">店舗名</font></td>
		<td align="left" bgcolor="<% = PURCHASE_TABLE_FIELD %>" nowrap>
			<select size="1" id="TenpoList" name="selTenpo" style="HEIGHT: 22px; WIDTH: 225px" 
				onchange="csChgSecondListValue(frmKensaku.selShiiresaki,frmKensaku.selTenpo.selectedIndex,null,true,true,valShiire,txtShiire,cntShiire,0,true);">
	<%
		call csMakeList(apstrTenpoTbl,0,1,null,true,apintTenpoCnt)
	%>
		</select></td>
		<td align="left" bgcolor="<% = PURCHASE_TABLE_FIELD %>" nowrap width="80px">
		<input type="button" name="btnSearch" value="店舗検索" style="width:75px"
			      onclick="csOpenTenpoSubWin_select('frmKensaku.selTenpo',<%=aplngKigyoCd%>,'<%=agstrDateF%>','',0,'','undefined',4);" 
			      onblur="csChgSecondListValue(frmKensaku.selShiiresaki,frmKensaku.selTenpo.selectedIndex,null,true,true,valShiire,txtShiire,cntShiire,0,true);"></td>
	</tr>
	<!--仕入先名-->
	<tr>
		<td align="left" bgcolor="<% = PURCHASE_TABLE_TITLE %>" ><font color="white">仕入先名</font></td>
		<td align="left" bgcolor="<% = PURCHASE_TABLE_FIELD %>" nowrap>
			<select size="1" id="ShiireList" name="selShiiresaki" style="HEIGHT: 22px; WIDTH: 225px" onchange="">
			</select></td>
		<td align="left" bgcolor="<% = PURCHASE_TABLE_FIELD %>" nowrap width="80px">
			<input type="button" name="btnSearch" value="仕入先検索" style="width:75px" onclick="asShiireOpen();"></td>
	</tr>
<% else %>
	<!--仕入先名-->
	<tr>
		<td align="left" bgcolor="<% = PURCHASE_TABLE_TITLE %>" ><font color="white">仕入先名</font></td>
		<td align="left" bgcolor="<% = PURCHASE_TABLE_FIELD %>" >
			<select size="1" id="ShiireList" name="selShiiresaki" style="HEIGHT: 22px; WIDTH: 225px" onchange="">
		<%
			call csMakeList(apstrShiiresakiTbl,0,1,null,true,apintShiiresakiCnt)
		%>
		</select></td>
		<td align="left" bgcolor="<% = PURCHASE_TABLE_FIELD %>" nowrap width="80px">
			<input type="button" name="btnSearch" value="仕入先検索" style="width:75px" onclick="csOpenSiireSubWin('frmKensaku.selShiiresaki',frmKensaku.selTenpo.value);">
			<input type="hidden" name="selTenpo" value="<% = aplngTenpoCd %>"></td>
		</tr>
<% end if %>	
	<!--伝票種類-->
<!--	<tr height="23px">
		<td align="left" bgcolor="<% = PURCHASE_TABLE_TITLE %>" ><font color="white">伝票種類</font></td>
		<td align="left" bgcolor="<% = PURCHASE_TABLE_FIELD %>" >
			<input type="radio" name="rdoDenpyo" value="0" onclick="frmKensaku.hidDenpyo.value=this.value" checked>新規
			<input type="radio" name="rdoDenpyo" value="1" onclick="frmKensaku.hidDenpyo.value=this.value">通常
			<input type="radio" name="rdoDenpyo" value="9" onclick="frmKensaku.hidDenpyo.value=this.value">全て
			<input type="hidden" name="hidDenpyo" value="0"></td></tr>-->
	<tr height="23px">
		<td align="left" bgcolor="<% = PURCHASE_TABLE_TITLE %>" ><font color="white">伝票番号</font></td>
		<td align="left" bgcolor="<% = PURCHASE_TABLE_FIELD %>" nowrap>
			<input type="text" name="txtDenpNo" value="" style="width:80px;text-align:right"></td>
		<td align="left" bgcolor="<% = PURCHASE_TABLE_FIELD %>" nowrap width="80px">
			<input type="button" name="btnReset" value="入力リセット" style="width:75px" onclick="ajReset();"></td>
		</tr>
	</table>	
		<input type="hidden" name="hidTenpoKbn" value="<% = apintTenpoKbn %>">
		<input type="hidden" name="hidHakkoKbn" value="0">
		<input type="hidden" name="hidReset" value="">
		<input type="hidden" name="hidPhase" value="0">
		<input type="hidden" name="hidSessionId" value="">	
		<input type="hidden" name="hidSysTime" value="">	
	</form>
	</td></tr></table>
	
	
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
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = apintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>