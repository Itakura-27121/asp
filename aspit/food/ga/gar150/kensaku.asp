<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ﾌｧｲﾙ名		: kesaku.asp
'*  版数			: 001
'*  機能概要		: 検索画面を表示
'*  備考			:
'*  更新履歴　　	: 2001/09/18 Ver 001 版数を001とする  by 中本
'*                  : 2007/03/12 Ver 7.3.12 エラーログ出力追加  by 飯塚
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
'■ 定数宣言
Const P_CON_MAX_TENPO_NUM = 200

'変数宣言
Dim aglngKigyoCd				'所属企業ｺｰﾄﾞ
Dim aglngTenpoCd				'店舗ｺｰﾄﾞ

Dim agintError					'ｴﾗｰ処理ｺｰﾄﾞ
Dim agstrSysDate				'ｼｽﾃﾑ日付
Dim agstrDateN_F				'対象期間FROM
Dim agstrDateN_T				'対象期間TO
Dim agstrDateG_F				'対象期間月度FROM
Dim agstrDateG_T				'対象期間月度TO

Dim agstrDefYear				'システム日付-xTemp日(年)
Dim agstrDefMonth				'システム日付-xTemp日(月)
Dim agstrDefDay					'システム日付-xTemp日(日)

Dim agstrKessanD				'決算日
Dim agstrKessanM				'決算月

Dim agintIndex					'ｶｳﾝﾀ
Dim agintMeisaiCnt	

Dim agintKBN					'店舗区分
Dim agstrTenpoDataTbl()			'店舗保存配列
Dim agstrTenpoDataCnt			'店舗保存配列・件数
Dim agstrTenpoData				'全店舗ｺｰﾄﾞ格納文字列

dim agintNendoFlg
dim agstrNendo
dim agintGetudoFlg
dim agstrGetudo

Dim agstrKitenbi			'基点日	

%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">

<%
	'店舗選択ウィンドウ
	Call csOpenTenpoSubWinS_multiChk()
%>

<script Language="JavaScript">
<!--
	var apFlg;
	//ﾌﾞﾗｳｻﾞの戻るﾎﾞﾀﾝを無効化
	history.forward();
	var subWin;
	//ｳｲﾝﾄﾞｳを閉じる
	function asWindowChk()
	{
	if (subWin==null){
		return true;
	}
	if (subWin.closed){
		return true;
	}else{
		subWin.close();
	}
}
// 検索条件チェック
function asCheckSearch(){
	var i;
	var tenpoCnt;
	var flgNoSelect;
	
	tenpoCnt = 0;
	flgNoSelect = false;
	if (frmKensaku.selTenpo != undefined) {
		//選択店舗数を数える
		for (i=0; i<frmKensaku.selTenpo.length; i++) {
			if (frmKensaku.selTenpo.options[i].selected == true) {
				//選択されている店舗
				if (frmKensaku.selTenpo.options[i].value == 0) {
					//選択無しが選択されている場合
					flgNoSelect = true;
					i = frmKensaku.selTenpo.length
					tenpoCnt = frmKensaku.selTenpo.length
				} else {
					tenpoCnt = tenpoCnt + 1;
				}
			}
		}
		//選択可能店舗数をオーバーしていないかチェック
		if (tenpoCnt > <% = P_CON_MAX_TENPO_NUM%>) {
			alert('選択可能な店舗数をオーバーしています。');
			return false;
		}
	}
	
	return true;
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
'*  更新履歴　: 2001/09/18 Ver 001 版数を001とする  by 中本
'*          　: 2010/02/15 Ver 002 閉店店舗非表示対応 by 弓山
'************************************************************************
	
	aglngKigyoCd   = Session("wk_ComCD")
	aglngTenpoCd = Session("wk_BrcCD")
	agstrSysDate=left(cfSetDatetime(),10)

	'店舗区分を取得
	If (afGetTenpoKbn = False) Then
		Call asErrorHTML
		Exit Sub
	End If
	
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

	Call csOpenTenpoSubWinS_multiChk()

	'HTML作成
	call asMakeHTML
	
End Sub
%>

<%
Function afGetTenpoKbn()
'************************************************************************
'*  関数名　　: Function afGetTenpoKbn() 
'*  版数　　　: 001
'*  機能概要　: 店舗区分を取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/02/15 Ver 001 版数を001とする by 弓山
'************************************************************************
	Dim xSql		'SQL文

	afGetTenpoKbn = False

	'店舗ｺｰﾄﾞが本部か店舗か判断
	xSql = ""
	xSql = xSql & "SELECT 店舗区分"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
	xSql = xSql & "   AND 店舗CD = " & aglngTenpoCd
	Select Case cfGetSearchData(xSql,agintKBN,True)
		Case SQL_NG
			'ｴﾗｰ
			Call csOutputLogTxt(err.number,"afGetTenpoKbn(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar200")
			agintError = SQL_NG
			Exit Function
		Case SQL_DATA_NONE
			'検索ﾃﾞｰﾀ無し
			agintError = 2
			Exit Function
		Case SQL_SUCCESS
	End Select

	afGetTenpoKbn = True

End Function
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
'*  更新履歴　: 2001/09/18 Ver 001 版数を001とする  by 中本
'*          　: 2010/02/15 Ver 002 閉店店舗非表示対応 by 弓山
'************************************************************************
	Dim apstrSql				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
    dim i
    Dim xTemp
    Dim xCol
    Dim xTo
	
'	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
'	agstrSysDate=left(cfSetDatetime(),10)
	
	'決算月・決算日を抽出
'	apstrSql = " SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業" & _
'			   " WHERE 企業CD=" & aglngKigyoCd
	apstrSql = "Select 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,売上初期日付,店舗売上初期日付" & _
			   " From M_企業 LEFT JOIN M_企業修正 " & _
	           " ON M_企業.企業CD=M_企業修正.企業CD " & _
	           " Where M_企業.企業CD=" & aglngKigyoCd & "" 

	Select Case cfMkArraySearchData(apstrSql,apintKensu,apstrData,true)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "asGetData(kensaku.asp):" & err.Description & "【SQL】" & apstrSql, "Error","gar150")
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
	agintNendoFlg = cint(apstrData(2,0))	'年度ﾌﾗｸﾞ
	agintGetudoFlg = cint(apstrData(3,0))	'月度ﾌﾗｸﾞ
	
	'年度を検索
	'agstrNendo= cfGetNendo(left(agstrSysDate,7),agstrKessanM,agintNendoFlg)

	'月度を検索
	'agstrGetudo=cfChangeNengetudo(agstrSysDate,agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg)
	'月度を検索
'	agstrGetudo=cfChangeNengetudo(agstrSysDate,agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg)

	'年度を検索
'	agstrNendo= cfGetTaisyoNendo(agstrGetudo,agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg)
	
'	call csChangeNendo(left(agstrGetudo,4),right("00" & agstrKessanM,2),right("00" & agstrKessanD,2),agintNendoFlg,agintGetudoFlg,agstrDateN_F,agstrDateN_T)
'	call csChangeGetudo(agstrGetudo,right("00" & agstrKessanM,2),right("00" & agstrKessanD,2),agintNendoFlg,agintGetudoFlg,agstrDateG_F,agstrDateG_T)

	'月度を検索
	call csGetGetudo(agstrSysDate,agstrKessanD,agintGetudoFlg,agstrGetudo)
	'年度を検索
	Call csGetGetudoDate(agstrGetudo,agstrKessanD,agintGetudoFlg,agstrKitenbi,xTo)
	'年度を検索
	agstrNendo = cfGetTaisyoNendo(agstrGetudo,agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg)
	
	'初期表示日付を算出
	if agintKbn = "1" then
		xCol = 4
	else
		xCol = 5
	end if
	
	if apstrData(xCol,0)="" or isNull(apstrData(xCol,0)) then
		xTemp = 0
	else
		xTemp = apstrData(xCol,0)
	end if
	agstrDefDay = Format(DateAdd("d",-1*cint(xTemp),agstrSysDate),"yyyy/mm/dd")
	'初期表示月度を検索
	call csGetGetudo(agstrDefDay,agstrKessanD,agintGetudoFlg,agstrDefMonth)
	'初期表示年度を検索
	agstrDefYear = cfGetTaisyoNendo(agstrDefMonth,agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg)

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
'*  更新履歴　: 2001/09/18 Ver 001 版数を001とする  by 中本
'*          　: 2010/03/02 Ver 002 閉店店舗非表示対応 by 弓山
'************************************************************************
Dim apstrSql		'SQL文
Dim aplngTenpoCd	'店舗ｺｰﾄﾞ
Dim aplngIndex		'ﾙｰﾌﾟｶｳﾝﾀ

	afGetTenpo = false

'-------- Del 2010/03/02 Yumiyama -S-	
'	aplngTenpoCd = Session("wk_BrcCD")

'	'店舗ｺｰﾄﾞが本部か店舗か判断	
'	apstrSql = "SELECT 店舗区分 FROM M_店舗" & _
'			   " WHERE 店舗CD=" & aplngTenpoCd & " and 企業CD = " & aglngKigyoCd 
 
'	Select Case cfGetSearchData(apstrSql,agintKBN,true)
'	case SQL_NG
'	'ｴﾗｰ
'		call csOutputLogTxt(err.number, "asGetData(kensaku.asp):" & err.Description & "【SQL】" & apstrSql, "Error","gar150")
'		agintError = SQL_NG
'		exit function
'	case SQL_DATA_NONE
'	'検索ﾃﾞｰﾀ無し
'		agintError = 2
'		exit function
'	case SQL_SUCCESS
'	end select
	
'	'店舗ﾏｽﾀからﾃﾞｰﾀ取得
'	'店舗区分が「店舗」のみ
'	apstrSql = " SELECT 店舗CD,店舗名称" & _
'			   " FROM M_店舗" & _
'			   " WHERE 企業CD=" & aglngKigyoCd & _
'			   " AND 店舗区分=0"
			   
'	'自店舗の店舗区分が「本部」の場合のみ全店舗表示
'	if agintKBN = "0" then
'		apstrSql = apstrSql & _
'				   " AND 店舗CD=" & aplngTenpoCd
'	end if

'	apstrSql = apstrSql & _
'		   " ORDER BY 店舗CD" 
	
'	select case cfMkArraySearchData(apstrSql,agstrTenpoDataCnt,agstrTenpoDataTbl,True)
'	case SQL_NG
'	'ｴﾗｰ
'		call csOutputLogTxt(err.number, "asGetData(kensaku.asp):" & err.Description & "【SQL】" & apstrSql, "Error","gar150")
'		agintError = SQL_NG
'		exit function
'	case SQL_DATA_NONE
'	'検索ﾃﾞｰﾀ無し
'		agintError = 2
'		exit function
'	case SQL_SUCCESS
'	end select
	
'	'選択無し対応のため、全店舗分の店舗ｺｰﾄﾞも変数にもっておく
'	agstrTenpoData = ""
'	for aplngIndex = 0 to ubound(agstrTenpoDataTbl,2)
'		agstrTenpoData = agstrTenpoData & right("0000" & agstrTenpoDataTbl(0,aplngIndex),4)
'	next
'-------- Del 2010/03/02 Yumiyama -E-

	'店舗配列取得
	Select Case cfGetTenpo(aglngKigyoCd, agstrKitenbi, 0, agstrTenpoDataCnt, agstrTenpoDataTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number,"afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar200")
			agintError = SQL_NG
			Exit Function
			
		Case SQL_DATA_NONE,SQL_DATA_DEL
			agintError = 2
			Exit Function
			
	End Select
	
	'選択無し対応のため、全店舗分の店舗ｺｰﾄﾞも変数にもっておく
	agstrTenpoData = ""
	For aplngIndex = 0 To UBound(agstrTenpoDataTbl,2)
		If agstrTenpoData <> "" Then
			agstrTenpoData = agstrTenpoData + ","
		End If
		agstrTenpoData = agstrTenpoData & agstrTenpoDataTbl(0,aplngIndex)
	Next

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
'*  更新履歴　: 2001/09/18 Ver 001 版数を001とする  by 中本
'*            : 2007/03/13 Ver 7.3.12 検索条件「客数順」追加  by 飯塚
'************************************************************************
	Dim xIdx
%>
	<!--HTML本文開始-->
	<body onload="afInnerHTML(3);" onunload="asWindowChk();">
	<form action="crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraMeisai">
	
	<!--検索条件ヘッダ-->
	<table ALIGN="center" WIDTH="370px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td WIDTH="60px" bgcolor="<% = SELL_TABLE_TITLE %>" rowspan="2" nowrap>
			<font color="white">検索条件</font>
		</td>
		
		<td WIDTH="260px" bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2" nowrap>
			<input type="radio" value="1" name="rdoSort" checked>コード順
			<input type="radio" value="2" name="rdoSort">組数順
			<input type="radio" value="3" name="rdoSort">客数順
			<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>">
				<input type="button" value="入力リセット" style="WIDTH: 100px" id="reset1" name="btnReset" 
					onclick="reset();afInnerHTML(3);">
			</td>
		</td>
	</tr>	
	<tr>
		<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="3" nowrap>
			<input type="radio" value="1" name="rdoJyoken" 
				onclick="afInnerHTML(1);" >年度
			<input type="radio" value="2" name="rdoJyoken"
				onclick="afInnerHTML(2);">月度
			<input type="radio" value="3" name="rdoJyoken"
				onclick="afInnerHTML(3);" checked>日
		</td>
	</tr>
    <tr>
		<td WIDTH="60px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
			<font color="white">対象期間</font>
		</td>
	
		<td noWrap HEIGHT="20px" bgcolor="<% = SELL_TABLE_FIELD %>" colspan="3" id="idTaisyo"></td>
	</tr>
	<%
	if agintKBN = "1" then
	%>
		<tr>
			<td WIDTH="60px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">店舗名</font>
			</td>
			<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
				<table BORDER="0" CELLSPACING="0" CELLPADDING="1">
					<tr>
						<td>
							<select name="selTenpo" style="WIDTH: 260px" multiple size="3">
								<option selected value="NOSELECT">選択無し</option>
						<%
							for agintIndex=0 to agstrTenpoDataCnt-1
						%>
								<option value="<% = agstrTenpoDataTbl(0,agintIndex)%>"><% = agstrTenpoDataTbl(1,agintIndex) %></option>
						<%
							next
						%>
							</select>
						</td>
					</tr>
				</table>
			</td>
			<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>">
				<input type="button" value="店舗検索" style="width:100%" name="btnSearchTenpo" 
					onclick="csOpenTenpoSubWinS_multiChk('frmKensaku.selTenpo',<%=aglngKigyoCd%>,'<%=agstrKitenbi%>',0,0)">
			</td>
		</tr>
	<%Else%>
	<input type="hidden" name="selTenpo" value="<%= aglngTenpoCd%>">
	<%end if%>
	</table>
		<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
		<input type="hidden" name="hidKessanD" value="<% = agstrKessanD %>">
		<input type="hidden" name="hidKessanM" value="<% = agstrKessanM %>">
		<input type="hidden" name="hidTenpoCnt" value="<% = agstrTenpoDataCnt %>">
		<input type="hidden" name="hidTenpoData" value="<% = agstrTenpoData %>">
		<input type="hidden" name="hidNendoFlg" value="<% = agintNendoFlg %>">
		<input type="hidden" name="hidGetudoFlg" value="<% = agintGetudoFlg %>">
		<input type="hidden" name="hidSysYear" value="<% = DatePart("yyyy",now) %>">
		<input type="hidden" name="hidSysMonth" value="<% = DatePart("m",now) %>">
		<input type="hidden" name="hidSysDay" value="<% = DatePart("d",now) %>">
		<input type="hidden" name="hidGatudo" value="<% = right(agstrGetudo,2) %>">
		<input type="hidden" name="hidTenpoKbn" value="<% = agintKBN %>">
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
'*  更新履歴　: 2001/09/18 Ver 001 版数を001とする  by 中本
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
'*  更新履歴　: 2001/08/16 Ver 001 版数を001とする  by 林田
'************************************************************************
Dim apintIdx
%>
<script Language="JavaScript">
<!--
function afInnerHTML(apFlg)
{
//apFlg=1･･･年
//apFlg=2･･･月
//apFlg=3･･･日
var apstrHTML;
var apOnclick;
	//対象日FROM
	if (apFlg==3) {
		apOnclick="onchange='afGetYoubiFrom();afGetYoubiTo();'";
	}
	apstrHTML = "<select size='1' name='TaisyoFrom_Year' style='HEIGHT: 20px; WIDTH: 55px' " + apOnclick + ">";
	if (apFlg==1){
		// 2003/02/24 EDIT_S
		<%' for apintIdx = cint(left(agstrGetudo,4)) - URIAGE_YEARRANGE to cint(left(agstrGetudo,4)) %>
		<% for apintIdx = cint(agstrNendo) - URIAGE_YEARRANGE to cint(agstrNendo) %>
		<% 'for apintIdx = cint(agstrNendo) - URIAGE_YEARRANGE to cint(agstrNendo) %>
		// 2003/02/24 EDIT_E
			apstrHTML = apstrHTML + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
		<%	next %>	
		apstrHTML = apstrHTML + "</select>&nbsp;年度";
	}else{
		if (apFlg==2){
		<%	for apintIdx = cint(left(agstrGetudo,4)) - URIAGE_YEARRANGE to cint(left(agstrGetudo,4)) %>
			apstrHTML = apstrHTML + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
		<%	next %>	
		
		apstrHTML = apstrHTML + "</select>&nbsp;年&nbsp;";
		apstrHTML = apstrHTML + "<select name='TaisyoFrom_Month' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + apOnclick + ">";
		<%	for apintIdx = 1 to 12 %>
			apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
		<%	next %>			
			apstrHTML = apstrHTML + "</select>&nbsp;月度";
		}else{
			<%	for apintIdx = cint(left(agstrSysDate,4)) - URIAGE_YEARRANGE to cint(left(agstrSysDate,4)) %>
				apstrHTML = apstrHTML + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
			<%	next %>	
		
			apstrHTML = apstrHTML + "</select>&nbsp;年&nbsp;";
			apstrHTML = apstrHTML + "<select name='TaisyoFrom_Month' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + apOnclick + ">";
			<%	for apintIdx = 1 to 12 %>
				apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
			<%	next %>
				apstrHTML = apstrHTML + "</select>&nbsp;月&nbsp;";
				apstrHTML = apstrHTML + "<select name='TaisyoFrom_Day' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + apOnclick + ">";
			<%	for apintIdx = 1 to 31 %>
				apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
			<%	next %>
				apstrHTML = apstrHTML + "</select>&nbsp;日&nbsp;<font id='YoubiFrom'></font>";
		}
	}

	apstrHTML = apstrHTML + "&nbsp;～　<br>";
	
	//対象日TO
	apstrHTML = apstrHTML + "<select size='1' name='TaisyoTo_Year' style='HEIGHT: 20px; WIDTH: 55px' " + apOnclick + ">";

	if (apFlg==1){
		// 2003/02/24 EDIT_S
		<%	for apintIdx = cint(agstrNendo) - URIAGE_YEARRANGE to cint(agstrNendo) %>
		<%'	for apintIdx = cint(left(agstrGetudo,4)) - URIAGE_YEARRANGE to cint(left(agstrGetudo,4)) %>
		<%	'for apintIdx = cint(agstrNendo) - URIAGE_YEARRANGE to cint(agstrNendo) %>
		// 2003/02/24 EDIT_E
			apstrHTML = apstrHTML + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
		<%	next %>	
		apstrHTML = apstrHTML + "</select>&nbsp;年度";
	}else{
		if (apFlg==2){
		<%	for apintIdx = cint(left(agstrGetudo,4)) - URIAGE_YEARRANGE to cint(left(agstrGetudo,4)) %>
			apstrHTML = apstrHTML + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
		<%	next %>	
		apstrHTML = apstrHTML + "</select>&nbsp;年&nbsp;";

		apstrHTML = apstrHTML + "<select name='TaisyoTo_Month' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + apOnclick + ">";
		<%	for apintIdx = 1 to 12 %>
			apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
		<%	next %>
			apstrHTML = apstrHTML + "</select>&nbsp;月度";
		}else{
			<%	for apintIdx = cint(left(agstrSysDate,4)) - URIAGE_YEARRANGE to cint(left(agstrSysDate,4)) %>
				apstrHTML = apstrHTML + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
			<%	next %>	
			apstrHTML = apstrHTML + "</select>&nbsp;年&nbsp;";
			apstrHTML = apstrHTML + "<select name='TaisyoTo_Month' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + apOnclick + ">";
			<%	for apintIdx = 1 to 12 %>
				apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
			<%	next %>
				apstrHTML = apstrHTML + "</select>&nbsp;月&nbsp;";
				apstrHTML = apstrHTML + "<select name='TaisyoTo_Day' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + apOnclick + ">";
			<%	for apintIdx = 1 to 31 %>
				apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
			<%	next %>
				apstrHTML = apstrHTML + "</select>&nbsp;日&nbsp;<font id='YoubiTo'></font>";
		}
	}

	idTaisyo.innerHTML=apstrHTML;
	if (apFlg==1){
		frmKensaku.TaisyoFrom_Year.value=<% = left(agstrDefYear,4) %>;
		frmKensaku.TaisyoTo_Year.value=<% = left(agstrDefYear,4) %>;
	}else{
		if (apFlg==2){
			frmKensaku.TaisyoFrom_Year.value="<% = left(agstrDefMonth,4) %>";
			frmKensaku.TaisyoFrom_Month.value="<% = right(agstrDefMonth,2) %>";
			frmKensaku.TaisyoTo_Year.value="<% = left(agstrDefMonth,4) %>";
			frmKensaku.TaisyoTo_Month.value="<% = right(agstrDefMonth,2) %>";
		}else{
			frmKensaku.TaisyoFrom_Year.value=<% = left(agstrDefDay,4) %>;
			frmKensaku.TaisyoFrom_Month.value="<% = mid(agstrDefDay,6,2) %>";
			frmKensaku.TaisyoFrom_Day.value="<% = right(agstrDefDay,2) %>";
			frmKensaku.TaisyoTo_Year.value=<% = left(agstrDefDay,4) %>;
			frmKensaku.TaisyoTo_Month.value="<% = mid(agstrDefDay,6,2) %>";
			frmKensaku.TaisyoTo_Day.value="<% = right(agstrDefDay,2) %>";
			afGetYoubiFrom();
			afGetYoubiTo();
		}
	}
}

//曜日名表示
function afGetYoubiFrom()
{
	<% csGetDayname "document.frmKensaku.TaisyoFrom_Year", _
					"document.frmKensaku.TaisyoFrom_Month", _
					"document.frmKensaku.TaisyoFrom_Day","YoubiFrom" %>
	return true;
}

function afGetYoubiTo()
{
	<% csGetDayname "document.frmKensaku.TaisyoTo_Year", _
					"document.frmKensaku.TaisyoTo_Month", _
					"document.frmKensaku.TaisyoTo_Day","YoubiTo" %>
	return true;
}

//対象期間チェック
function afTaisyobiChk()
{
	var apstrChkDate;
	var apstrYF;
	var apstrYT;
	var apstrDay;
	
	
	if (document.frmKensaku.rdoJyoken[0].checked==true){
	//年
		
		//対象年(From,To)大小比較チェック
		if (frmKensaku.TaisyoFrom_Year.value > frmKensaku.TaisyoTo_Year.value){
			alert("年の範囲指定が誤っています");
			return false;
		}

//2003/02/26 DEL_S		
//		apstrChkDate = <%=agstrNendo%>;
//
//		//システム日付以降はエラー
//		if (eval(apstrChkDate) < eval(frmKensaku.TaisyoTo_Year.value)) {
//			alert("今年度以降は入力できません");
//			return false;
//		}
//2003/02/26 DEL_E
	
	//月	
	}else if (document.frmKensaku.rdoJyoken[1].checked==true){

		if (frmKensaku.TaisyoFrom_Year.value + "/" + frmKensaku.TaisyoFrom_Month.value > frmKensaku.TaisyoTo_Year.value + "/" + frmKensaku.TaisyoTo_Month.value) {
			alert("月の範囲指定が誤っています");
			return false;
		}
		
		apstrChkDate = frmKensaku.hidSysYear.value + "/" + frmKensaku.hidGatudo.value;

		//システム日付以降はエラー
		if (apstrChkDate < frmKensaku.TaisyoTo_Year.value + "/" + frmKensaku.TaisyoTo_Month.value) {
			alert("今月度以降は入力できません");
			return false;
		}

		
	//日	
	}else{

		//対象年月日(From,To)妥当チェック
		<% csChkDate "frmKensaku.TaisyoFrom_Year", "frmKensaku.TaisyoFrom_Month", "frmKensaku.TaisyoFrom_Day" %>
		<% csChkDate "frmKensaku.TaisyoTo_Year", "frmKensaku.TaisyoTo_Month", "frmKensaku.TaisyoTo_Day" %>
				     
		//対象年月日(From,To)大小比較チェック
		<% csDatecompare "frmKensaku.TaisyoFrom_Year", "frmKensaku.TaisyoFrom_Month", "frmKensaku.TaisyoFrom_Day", _
						 "frmKensaku.TaisyoTo_Year","frmKensaku.TaisyoTo_Month","frmKensaku.TaisyoTo_Day" %>
		
		
		//システム日付以降はエラー
		if (afSysDateCompare(document.frmKensaku.TaisyoTo_Year,document.frmKensaku.TaisyoTo_Month,document.frmKensaku.TaisyoTo_Day)==false){return false};

	}
		return true;

}

//システム日付大小比較チェック
function afSysDateCompare(xYear,xMonth,xDay)
{
	var xSysYear = document.frmKensaku.hidSysYear.value;
	var xSysMonth = document.frmKensaku.hidSysMonth.value;
	var xSysDay = document.frmKensaku.hidSysDay.value;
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
//-->
</script>
<%
end sub
%>



