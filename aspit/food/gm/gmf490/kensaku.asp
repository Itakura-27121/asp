<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名	: kesaku.asp
'*  版数			: 001
'*  機能概要		: コマンド画面を表示
'*  備考			:
'*  更新履歴		: 2001/05/07 Ver 001 版数を001とする  by 山村
'*  更新履歴		: Rev 11.12.20 検索条件に取扱食材追加 by 田坂
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function asChkClick()
{
var apstrHtml;
var	apstrAble;
	//if(frmSearch.selSearch.value==1){
		apstrAble = "";
	/*	}
	else{
		apstrAble = " disabled";}*/

//	apstrHtml =             "<input type=checkbox name=chkNoCd" + apstrAble + " >ｺｰﾄﾞ未入力分"
	apstrHtml =             "<input type=checkbox name=chkUnMatch" + apstrAble + " >単価ｱﾝﾏｯﾁ分"
	apstrHtml = apstrHtml + "<input type=checkbox name=chkNoChk" + apstrAble + " >未確認分"
	chkPlace.innerHTML = apstrHtml;
	
	apstrHtml =			    "<input type=checkbox name=chkSyonin" + apstrAble + " >企業承認分"
	apstrHtml = apstrHtml + "<input type=checkbox name=chkNosyonin" + apstrAble + " >企業未承認分"
	chkPlace2.innerHTML = apstrHtml;
	
}
//曜日・日付セット
function afSetYoubi()
{
	frmSearch.hidDate.value=frmSearch.selYear.value + '/' + frmSearch.selMonth.value + '/' + frmSearch.selDay.value;
	<% csGetDayname "document.frmSearch.selYear","document.frmSearch.selMonth","document.frmSearch.selDay","idYoubi" %>
}
//-->
</script>

<%

Dim agintKigyoCnt		'企業数
Dim agstrKigyoInfo()	'企業情報
Dim agintError			'ｴﾗｰｺｰﾄﾞ

	call asDataSet
	call Main
	
%>

<%
sub Main()
'************************************************************************
'*  関数名　　: Main() 
'*  版数　　　: 001
'*  機能概要　: メインHTML
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/05/07 Ver 001 版数を001とする  by 山村
'*  更新履歴　: Rev 11.12.20 検索条件に取扱食材追加 by 田坂
'************************************************************************
%>
<body onload="asChkClick();afSetYoubi();">
    <form name="frmSearch" method="post" action="list.asp" target="fraList">
        <table cellPadding="2" cellSpacing="1" width="100%" border="1" borderColor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
            <tr>
                <td align="left" valign="middle" bgColor="<% = MASTER_TABLE_TITLE %>" width="18%" rowspan="2"><font color="white">検索条件</font>
			        <input type="hidden" value="0" name="hidKousinFlg"></td>
                <td align="left" bgColor="<% = MASTER_TABLE_FIELD %>" noWrap id="chkPlace" colspan="3"></td></tr>
	        <tr><!--<td align="left" bgColor="<% = MASTER_TABLE_TITLE %>">
			        <select name="selSearch" onchange="asChkClick();">
			        <option value="0" selected>全件検索</option>		
			        <option value="1">条件検索</option></select></td>-->
                <td align="left" bgColor="<% = MASTER_TABLE_FIELD %>" noWrap id="chkPlace2"></td>
		        <td NOWRAP WIDTH="65px" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			        <font color="white">表示件数</font>
		        </td>
		        <td NOWRAP WIDTH="60px" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="1">
			        <select name="selKensu">
				        <option value="5">5</option>
				        <option value="10" selected>10</option>
				        <option value="15">15</option>
				        <option value="20">20</option>
				        <option value="25">25</option>
			        </select>件
		        </td>
            </tr>
            <tr>
                <td align="left" bgColor="<% = MASTER_TABLE_TITLE %>"><font color="white">企業名</td>
                <td align="left" bgColor="<% = MASTER_TABLE_FIELD %>" noWrap width="82%" colspan="3">
		  	        <select id="KigyoID" name="selKigyo" size="1" style=" WIDTH:100%"> 
		  	        <%
		  	        call csMakeList(agstrKigyoInfo,0,1,"NOSELECT",true,agintKigyoCnt)
		  	        %>
		  	        </select></td></tr>
	            <tr>
                <td align="left" bgColor="<% = MASTER_TABLE_TITLE %>"><font color="white">対象期間</td>
                <td align="left" bgColor="<% = MASTER_TABLE_FIELD %>" colspan="3">
                <%	call asSetDate	%>
                </td>
            </tr>
		    <tr>
                <td align="left" bgColor="<% = MASTER_TABLE_TITLE %>"><font color="white">取扱食材</td>
                <td align="left" bgColor="<% = MASTER_TABLE_FIELD %>" colspan="3">
			        <input type="radio" value="0" name="rdoDispExpire" id="rdoDispExpire0" checked><label for="rdoDispExpire0">全て</label>
			        <input type="radio" value="1" name="rdoDispExpire" id="rdoDispExpire1"><label for="rdoDispExpire1">取扱中</label>
			        <input type="radio" value="2" name="rdoDispExpire" id="rdoDispExpire2"><label for="rdoDispExpire2">取扱終了</label>
			    </td>
		    </tr>
        </table>
    </form>
</body>

</html>
<%
end sub
%>

<%
sub asDataSet()
'************************************************************************
'*  関数名　　: asDataSet() 
'*  版数　　　: 001
'*  機能概要　: 企業情報を取得する
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/05/07 Ver 001 版数を001とする  by 山村
'************************************************************************

	xStr = "SELECT M_企業選択.企業CD,M_企業.企業略称 " & _
		   "FROM M_企業 INNER JOIN M_企業選択 ON M_企業.企業CD=M_企業選択.企業CD " & _
		   "WHERE M_企業選択.仕入先CD = " & Session("wk_ComCD") & " " & _
		   "ORDER BY M_企業選択.企業CD"

	select case cfMkArraySearchData(xStr,agintKigyoCnt,agstrKigyoInfo,true)
	case SQL_NG
	'エラー
		agintError="99"
		call asErrorHTML
		exit sub
	case SQL_DATA_NONE
	'検索データ無し
		agintError="1"
		call asErrorHTML
		exit sub
	end select
	
end sub
	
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
'*  更新履歴　: 2001/05/07 Ver 001 版数を001とする  by 山村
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
Sub asSetDate()
'************************************************************************
'*  関数名　　: asSetShiharai() 
'*  版数　　　: 001
'*  機能概要　: 検索条件部の仕入日データセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/14 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrYear		'年
Dim apstrMonth      '月
Dim apstrDay        '日
Dim apstrZenDay		'先月
Dim apintIndx		'ｶｳﾝﾀ

	'年月日セット
	apstrZenDay = dateadd("m",-1,dateadd("d",1,now))
	apstrYear = DatePart("yyyy",apstrZenDay)
	apstrMonth = DatePart("m",apstrZenDay)
	apstrDay = DatePart("d",apstrZenDay)
%>	
	<!--年セット-->
		<select size="1" id="Year" name="selYear" style="HEIGHT: 22px; WIDTH: 55px" onchange="afSetYoubi();">
				<option value=""></option>
	<%	for apintIndx = apstrYear-1 to  apstrYear+1
			if cstr(apintIndx) = cstr(apstrYear) then 
	%>
			    <option selected value=<%=apintIndx%>><%=apintIndx%></option>
		<%  else %>        
		        <option value=<%=apintIndx%>><%=apintIndx%></option>
		<%  end if
		next %>
		</select>
		<input type="hidden" name="hidDate">
		<label>年</label>
	
	<!--月セット-->
		<select size="1" id="Month" name="selMonth" style="HEIGHT: 22px; WIDTH: 40px" onchange="afSetYoubi();">
				<option value=""></option>
	<%	for apintIndx = 1 to  12
			if cstr(apintIndx) = cstr(apstrMonth) then 
	%>
			    <option selected value=<%=cfZeroFmt(apintIndx,2)%>><%=apintIndx%></option>
		<%	else %>        
		        <option value=<%=cfZeroFmt(apintIndx,2)%>><%=apintIndx%></option>
		<%  end if
		next %>
		</select>
		<label>月</label>
		
	<!--日セット-->
		<select size="1" id="Day" name="selDay" style="HEIGHT: 22px; WIDTH: 40px" onchange="afSetYoubi();">
				<option value=""></option>
	<%	for apintIndx = 1 to  31
			if cstr(apintIndx) = cstr(apstrDay) then
	%>
			    <option selected value=<%=cfZeroFmt(apintIndx,2)%>><%=apintIndx%></option>
		<%  else  %>        
		        <option value=<%=cfZeroFmt(apintIndx,2)%>><%=apintIndx%></option>
		<%  end if
		next %>
		</select>
		<label>日</label>&nbsp;<FONT id="idYoubi"></FONT>&nbsp;&nbsp;以降
<%
end sub
%>