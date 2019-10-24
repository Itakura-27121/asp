<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ﾌｧｲﾙ名		: kesaku.asp
'*  版数			: 001
'*  機能概要		: 検索画面を表示
'*  備考			:
'*  更新履歴　　	: 2001/09/17 Ver 001 版数を001とする  by 宮城
'*  更新履歴　　	: 2009/10/06 Rev 9.10.06 閉店非表示対応  by 大庭
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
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
Dim agstrKessanD				'決算日
Dim agstrKessanM				'決算月

Dim agintIndex					'ｶｳﾝﾀ
DIm agintNendoFlg				'年度フラグ
Dim agintGetudoFlg				'月度フラグ
Dim agstrNendo					'年度
Dim agstrGetudo					'月度

Dim agintKBN					'店舗区分
Dim agstrTenpoDataTbl()			'店舗保存配列
Dim agstrTenpoDataCnt			'店舗保存配列・件数
Dim agstrTenpoData				'全店舗ｺｰﾄﾞ格納文字列

%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">

<script Language="JavaScript">
<!--
	//ﾌﾞﾗｳｻﾞの戻るﾎﾞﾀﾝを無効化
	history.forward();
	
	//店舗検索ウィンドウclose
	function afjWinClose(){
		if(window.subWin){
			window.subWin.close();
		}
	}	
-->
</script>

</head>

<%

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
	Dim apstrNendo	
	Dim apstrbefore
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)
	apstrbefore=dateadd("m",-1,agstrSysDate)
	'決算月・決算日を抽出
	apstrSql = " SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業" & _
			   " WHERE 企業CD=" & aglngKigyoCd

	Select Case cfMkArraySearchData(apstrSql,apintKensu,apstrData,true)
	case SQL_NG
	'ｴﾗｰ
		agintError = SQL_NG
		call csOutputLogTxt(err.number, "afGetHiduke(kensaku.asp):" & err.Description & "【SQL】" & apstrSql, "Error","gaf100")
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
	
	'月度を検索
'	agstrGetudo=cfChangeNengetudo(format(agstrSysDate,"yyyy/mm/dd"),agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg)
	call csGetGetudo(format(agstrSysDate,"yyyy/mm/dd"),agstrKessanD,agintGetudoFlg,agstrGetudo)
'	apstrbefore=cfChangeNengetudo(format(apstrbefore,"yyyy/mm/dd"),agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg)
	call csGetGetudo(format(apstrbefore,"yyyy/mm/dd"),agstrKessanD,agintGetudoFlg,apstrbefore)

	'年度を検索
'	agstrNendo= left(agstrGetudo,4)
	agstrNendo= cfGetNendo(agstrGetudo,agstrKessanM,agintNendoFlg)
	
'	call csChangeNendo(left(agstrGetudo,4),right("00" & agstrKessanM,2),right("00" & agstrKessanD,2),agintNendoFlg,agintGetudoFlg,agstrDateN_F,agstrDateN_T)
	call csChangeNendo(agstrNendo,right("00" & agstrKessanM,2),right("00" & agstrKessanD,2),agintNendoFlg,agintGetudoFlg,agstrDateN_F,agstrDateN_T)

'	call csChangeGetudo(agstrGetudo,right("00" & agstrKessanM,2),right("00" & agstrKessanD,2),agintNendoFlg,agintGetudoFlg,agstrDateG_F,agstrDateG_T)
	call csGetGetudoDate(agstrGetudo,agstrKessanD,agintGetudoFlg,agstrDateG_F,agstrDateG_T)
'	call csChangeGetudo(apstrbefore,right("00" & agstrKessanM,2),right("00" & agstrKessanD,2),agintNendoFlg,agintGetudoFlg,agstrDateP_F,agstrDateP_T)
	call csGetGetudoDate(apstrbefore,agstrKessanD,agintGetudoFlg,agstrDateP_F,agstrDateP_T)
	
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
'*  更新履歴　: 2009/10/06 Rev 9.10.06 閉店非表示対応  by 大庭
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
		call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & apstrSql, "Error","gaf100")
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 2
		exit function
	case SQL_SUCCESS
	end select
	
	'店舗ﾏｽﾀからﾃﾞｰﾀ取得
	apstrSql = " SELECT M_店舗.店舗CD,店舗名称" 
	apstrSql = apstrSql & " FROM M_店舗" 
	apstrSql = apstrSql & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	apstrSql = apstrSql & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
	apstrSql = apstrSql & " WHERE M_店舗.企業CD=" & aglngKigyoCd 
	apstrSql = apstrSql & " AND 店舗区分=0"  '店舗区分が「店舗」のみ
	apstrSql = apstrSql & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	apstrSql = apstrSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	apstrSql = apstrSql & " ELSE '9999/99/99' END)>='" & agstrDateG_F & "'"			   
	'自店舗の店舗区分が「本部」の場合のみ全店舗表示
	if agintKBN = "0" then
		apstrSql = apstrSql &  " AND M_店舗.店舗CD=" & aplngTenpoCd
	end if

	apstrSql = apstrSql & " ORDER BY M_店舗.店舗CD" 
	
	select case cfMkArraySearchData(apstrSql,agstrTenpoDataCnt,agstrTenpoDataTbl,True)
	case SQL_NG
	'ｴﾗｰ
		agintError = SQL_NG
		call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & apstrSql, "Error","gaf100")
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
'*  更新履歴　: 2002/04/22 Ver 001 曜日の表示  by 宮城
'************************************************************************
dim apintIdx
%>
	<!--HTML本文開始-->
		<%
	if agintkbn = "1" then
	%>
	<body onload="afInnerHTML(3);" onunload="afjWinClose()">
	<%
	else
	%>
	<body onload="afInnerHTML(2);" onunload="afjWinClose()">
	<%
	end if
	%>
	<form action="crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraList">
	<table  ALIGN="center" width="370px" border="0">
		<tr>
		<td width="270px"></td>
		<tr>
	</table>
	<!--検索条件ヘッダ-->
	<table ALIGN="center" WIDTH="410px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
 
	<%
if agintkbn = "1" then
	%>
	<tr>
		<td WIDTH="60px" bgcolor="<% = SELL_TABLE_TITLE %>" rowspan="1" nowrap>
			<font color="white">検索条件</font>
		</td>
		<td WIDTH="250px" bgcolor="<% = SELL_TABLE_FIELD %>"  nowrap>
			<input type="radio" value="2" name="rdoJyoken"
				onclick="afInnerHTML(3);afGetYoubi();" checked>売上日
			<input type="radio" value="3" name="rdoJyoken"
				onclick="afInnerHTML(2);">店舗
		</td>
		<td WIDTH="100px" align="center" bgcolor="<% = SELL_TABLE_FIELD %>"  nowrap>
			<input type="button" value="入力リセット" style="WIDTH: 100px" id="reset1" name="btnReset" 
				onclick="reset();afInnerHTML(3);afGetYoubi();afjWinClose()"></td>
    </tr>
<%
else
%>
	<input type="hidden" name="rdoJyoken" value="3">
<%
end if
%>		
    <tr>
		<td WIDTH="60px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
			<font color="white">売上日</font>
		</td>

		<td WIDTH="310px" noWrap HEIGHT="20px" bgcolor="<% = SELL_TABLE_FIELD %>" colspan="3" id="idTaisyo"></td>
	</tr>
	</table>
	
	<%
if agintkbn = "1" then
	%>
	<div id="idTenpo"></div> 
	<!--<tr><td bgcolor="<% = SELL_TABLE_TITLE %>" noWrap id="idTenpo1"></td>
		<td bgcolor="<% = SELL_TABLE_FIELD %>" noWrap colspan="3" id="idTenpo"></td></tr>-->	
<%
else
%>
	<input type="hidden" name="selTenpo" value="<%=Session("wk_BrcCD")%>">
<%
end if
%>		
		<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
		<input type="hidden" name="hidKessanD" value="<% = agstrKessanD %>">
		<input type="hidden" name="hidKessanM" value="<% = agstrKessanM %>">
		<input type="hidden" name="hidNendoFlg" value="<% = agintNendoFlg %>">
		<input type="hidden" name="hidGetudoFlg" value="<% = agintGetudoFlg %>">
		<input type="hidden" name="hidSysYear" value="<% = DatePart("yyyy",now) %>">
		<input type="hidden" name="hidSysMonth" value="<% = DatePart("m",now) %>">
		<input type="hidden" name="hidSysDay" value="<% = DatePart("d",now) %>">
		<input type="hidden" name="hidGatudo" value="<% = right(agstrGetudo,2) %>">
		<input type="hidden" name="hidTenpoCnt" value="<% = agstrTenpoDataCnt %>">
		<input type="hidden" name="hidTenpoData" value="<% = agstrTenpoData %>">
		<input type="hidden" name="hidGatudoy" value="<% = DatePart("yyyy",agstrGetudo)%>">
		<input type="hidden" name="hidGatudom" value="<% = right("00"& DatePart("m",agstrGetudo),2)%>">
		<input type="hidden" name="hidGatudoPm" value="<% = right("00" & DatePart("m",agstrDateP_F),2)%>">
		<input type="hidden" name="hidGatudod" value="<% = right("00" & DatePart("d",agstrDateG_F),2)%>">
		<input type="hidden" name="hidGatudoPd" value="<% = right("00" & DatePart("d",agstrDateP_F),2)%>">
		<input type="hidden" name="hidstrFlg" value="1">
		<input type="hidden" name="hidDateG_F" value="<% =agstrDateG_F%>">
	</form>
	</body>
	
	</html>
<%
call csOpenTenpoSubWin()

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
'************************************************************************
Dim apintIdx
%>
<script Language="JavaScript">
<!--
var agstrSysDate = "" + <%=left(agstrSysDate,4)%> + <%=mid(agstrSysDate,6,2)%> + <%=right(agstrSysDate,2)%>;
var agstrDateG   = "" + <%=left(agstrDateG_T,4)%> + <%=mid(agstrDateG_T,6,2)%> + <%=right(agstrDateG_T,2)%>;

function afInnerHTML(apFlg)
{
//apFlg=3･･･売上日
//apFlg=2･･･店舗
var apstrHTML;
	if (<%=request("hidstr")%>==1){
	if (frmKensaku.hidstrFlg.value==1){if (<%=agintkbn%>==1){
		if (<% = left(request("nextjyoken"),1)%>==2){
		apFlg=3;
		document.frmKensaku.rdoJyoken[0].checked=true;
		}else{
		apFlg=2;
		document.frmKensaku.rdoJyoken[1].checked=true;
		}
	}}}
	//対象日
	if (apFlg==3){
	apstrHTML = "<select size='1' name='Taisyo_Year' style='HEIGHT: 20px; WIDTH: 55px' onchange='afGetYoubi();'>";
	}else{
	apstrHTML = "<select size='1' name='Taisyo_Year' style='HEIGHT: 20px; WIDTH: 55px'>";
	}
	if (apFlg==1){
	}else{
		<%	for apintIdx = cint(left(agstrDateG_F,4)) - URIAGE_YEARRANGE to cint(left(agstrDateG_T,4))
		%>	apstrHTML = apstrHTML + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
		<%	next
		%>
	}
	if (apFlg!=1){
		apstrHTML = apstrHTML + "</select>&nbsp;年&nbsp;";
		if (apFlg==3){
		apstrHTML = apstrHTML + "<select name='Taisyo_Month' size='1' style='HEIGHT: 20px; WIDTH: 40px' onchange='afGetYoubi();'>";
		}else{
		apstrHTML = apstrHTML + "<select name='Taisyo_Month' size='1' style='HEIGHT: 20px; WIDTH: 40px'>";
		}
		<%	for apintIdx = 1 to 12
		%>	apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
		<%	next
		%>	
		if (apFlg==3){
			apstrHTML = apstrHTML + "</select>&nbsp;月&nbsp;";
		}else{
			apstrHTML = apstrHTML + "</select>&nbsp;月度&nbsp;";
		}
	}
	if (apFlg==3){
		apstrHTML = apstrHTML + "<select name='Taisyo_Day' size='1' style='HEIGHT: 20px; WIDTH: 40px' onchange='afGetYoubi();'>";
		<%	for apintIdx = 1 to 31
		%>	apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
		<%	next
		%>	apstrHTML = apstrHTML + "</select>&nbsp;日&nbsp;<font id='Youbi'></font>";
	}
	
	idTaisyo.innerHTML=apstrHTML;
	
	if (apFlg==1){
	}else{
		if (apFlg==2){
			frmKensaku.Taisyo_Year.value=<% = left(agstrGetudo,4) %>;
			frmKensaku.Taisyo_Month.value="<% = right(agstrGetudo,2) %>";
		}else{
			frmKensaku.Taisyo_Year.value=<% = left(agstrSysDate,4) %>;
			frmKensaku.Taisyo_Month.value="<% = mid(agstrSysDate,6,2) %>";
			frmKensaku.Taisyo_Day.value="<% = right(agstrSysDate,2) %>";
			 }
		 }
	if (<%=agintkbn%>==1){
	if (apFlg==2){
		apstrHTML = "<table ALIGN='center' WIDTH='370px' BORDER='1' CELLSPACING='1' CELLPADDING='2' bordercolor='<% = BUYING_TABLE_BORDERCOLOR %>' bordercolordark='<% = SELL_TABLE_BORDERCOLORDARK %>' bordercolorlight='<% = SELL_TABLE_BORDERCOLORLIGHT %>'>"
		apstrHTML = apstrHTML + "<tr>"
		apstrHTML = apstrHTML + "	<td width='60px' nowrap bgcolor='<% = SELL_TABLE_TITLE %>'><font color='white'>店舗名</font></td>"
		apstrHTML = apstrHTML + "		<td width='250px' bgcolor='<% = SELL_TABLE_FIELD %>' nowrap>"
		apstrHTML = apstrHTML + "			<select name='selTenpo' style='WIDTH: 100%' >"
		<%
		for apintIdx=0 to agstrTenpoDataCnt-1
		%>
		apstrHTML = apstrHTML + "<option value='<% = agstrTenpoDataTbl(0,apintIdx)%>'><% = agstrTenpoDataTbl(1,apintIdx) %></option>"
		<%
		next
		%>
		apstrHTML = apstrHTML + "			</select>	"
		apstrHTML = apstrHTML + "		</td>"
		apstrHTML = apstrHTML + "	<td bgcolor='<% = SELL_TABLE_FIELD %>'>"
		apstrHTML = apstrHTML + "		<input type='button' value='店舗検索' style='WIDTH: 100px' id='reset1' name='btnTenpo' "
		apstrHTML = apstrHTML + "		 onclick=csOpenTenpoOnlySubWinS('frmKensaku.selTenpo','<%=aglngKigyoCd%>','<%=agstrDateG_F%>','undefined','0')>"
		apstrHTML = apstrHTML + "	</td>	"
		apstrHTML = apstrHTML + "	</tr>"
		apstrHTML = apstrHTML + "</table>"
		idTenpo.innerHTML=apstrHTML;
		//apstrHTML = "<font color='white'>店舗名</font>"
		//idTenpo1.innerHTML=apstrHTML;
	}else{
		idTenpo.innerHTML="";
		//idTenpo1.innerHTML="";
	}}
	
	if (frmKensaku.hidstrFlg.value==1){
		frmKensaku.hidstrFlg .value=0;
	if (<%=request("hidstr")%>==1){
	
		if (<%=left(request("nextjyoken"),1)%>==2){
			frmKensaku.Taisyo_Year.value="<% = mid(request("nextjyoken"),2,4) %>";
			frmKensaku.Taisyo_Month.value="<% = mid(request("nextjyoken"),7,2) %>";
			frmKensaku.Taisyo_Day.value="<% = mid(request("nextjyoken"),10,2) %>";
		}else{
			frmKensaku.Taisyo_Year.value="<% = mid(request("nextjyoken"),2,4) %>";
			frmKensaku.Taisyo_Month.value="<% = mid(request("nextjyoken"),7,2) %>";
			frmKensaku.selTenpo.value="<% = request("neTenpo")%>";
			 }
		
		frmKensaku.action='crw.asp';
		frmKensaku.submit();
	}}
	if (apFlg==3){afGetYoubi();}
}

//対象日チェック
function afTaisyobiChk()
{
	var apstrChkDate;
	var apstrDay;
	if(<%=agintkbn%>==1){
		if (document.frmKensaku.rdoJyoken[0].checked==true){
				//システム日付以降はエラー
			if (afSysDateCompare(document.frmKensaku.Taisyo_Year,document.frmKensaku.Taisyo_Month,document.frmKensaku.Taisyo_Day)==false){return false};
			<%csChkDate "parent.fraKensaku.frmKensaku.Taisyo_Year","parent.fraKensaku.frmKensaku.Taisyo_Month","parent.fraKensaku.frmKensaku.Taisyo_Day"%>	 
		//月	
		}else{
			apstrChkDate = frmKensaku.hidGatudoy.value + "/" + frmKensaku.hidGatudo.value;

			//システム日付以降はエラー
			if (apstrChkDate < frmKensaku.Taisyo_Year.value + "/" + frmKensaku.Taisyo_Month.value) {
				alert("今月度以降は入力できません");
				return false;
			}
			else
			{
				//apstrChkDate = frmKensaku.hidSysYear.value + "/" + frmKensaku.hidGatudoPm.value;
				//alert(apstrChkDate);
				//alert(frmKensaku.Taisyo_Year.value + "/" + frmKensaku.Taisyo_Month.value);
				//システム日付以降はエラー
				//if (apstrChkDate > frmKensaku.Taisyo_Year.value + "/" + frmKensaku.Taisyo_Month.value) {
				//alert("前々月以前は入力できません");
				//return false;
				//}	
			}
		}
	}
	else{	apstrChkDate = frmKensaku.hidSysYear.value + "/" + frmKensaku.hidGatudo.value;

		//システム日付以降はエラー
		if (apstrChkDate < frmKensaku.Taisyo_Year.value + "/" + frmKensaku.Taisyo_Month.value) {
			alert("今月度以降は入力できません");
			return false;
		}
		else
		{
			//apstrChkDate = frmKensaku.hidSysYear.value + "/" + frmKensaku.hidGatudoPm.value;
			//システム日付以降はエラー
			//if (apstrChkDate > frmKensaku.Taisyo_Year.value + "/" + frmKensaku.Taisyo_Month.value) {
			//alert("前々月以前は入力できません");
			//return false;
			//}
		}
	}
	return true;
}

//システム日付大小比較チェック
function afSysDateCompare(xYear,xMonth,xDay)
{
	var xSysYear = document.frmKensaku.hidSysYear.value;
	var xSysMonth = document.frmKensaku.hidSysMonth.value;
	var xSysDay = document.frmKensaku.hidSysDay.value;
	var xGetuY = document.frmKensaku.hidGatudoy.value;
	var xGetuM = document.frmKensaku.hidGatudoPm.value;
	var xGetuD = document.frmKensaku.hidGatudoPd.value;
	var xGetDate
	var xSysDate;
	var xTaisyoTo;
	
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
	
	//対象月TOのフォーマット
	xTaisyo = xYear.value;
	if (xMonth.value.length == 1){
		xTaisyo = xTaisyo + "0" + xMonth.value;
	}else{
		xTaisyo = xTaisyo + xMonth.value;
	}
	
	//対象日TOのフォーマット
	if (xDay.value.length == 1){
		xTaisyo = xTaisyo + "0" + xDay.value;
	}else{
		xTaisyo = xTaisyo + xDay.value;
	}
	//月のフォーマット
	xGetDate = xSysYear;
	if (xGetuM.length == 1){
		xGetDate = xGetDate + "0" + xGetuM;
	}else{
		xGetDate = xGetDate + xGetuM;
	}
	
	//日のフォーマット
	if (xGetuD.length == 1){
		xGetDate = xGetDate + "0" + xGetuD;
	}else{
		xGetDate = xGetDate + xGetuD;
	}
	//大小比較
	if (eval(xTaisyo) > eval(xSysDate)){
		alert("今日の日付以降は入力できません");
		return false;
	}
	//if (eval(xTaisyo) < eval(xGetDate)){
	//	alert("前々月以前は入力できません");
	//	return false;
	//}
	return true;
}
	//曜日名表示
function afGetYoubi()
{
	<% csGetDayname "document.frmKensaku.Taisyo_Year", _
					"document.frmKensaku.Taisyo_Month", _
					"document.frmKensaku.Taisyo_Day","Youbi" %>
	return true;
}
//-->
</script>
<%
end sub
%>
