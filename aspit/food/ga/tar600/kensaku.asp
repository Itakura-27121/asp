<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ﾌｧｲﾙ名		: kesaku.asp
'*  版数			: 001
'*  機能概要		: 検索画面を表示
'*  備考			:
'*  更新履歴　　	: 2005/06/15 Ver 001 版数を001とする  by toho大森
'*  更新履歴　　	: 2010/04/14 Rev 10.4.14 閉店店舗、SVF化対応  by 宮本
'*  　　　　		: 2011/08/19 Rev 11.8.19 新売上管理対応  by 橋本
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
'変数宣言
Dim aglngKigyoCd				'所属企業ｺｰﾄﾞ
Dim aglngTenpoCd				'店舗ｺｰﾄﾞ

Dim agintError					'ｴﾗｰ処理ｺｰﾄﾞ
Dim agstrSysDate				'ｼｽﾃﾑ日付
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

Dim apstrKitenbi				'基点日	

call csSetCookie
call csGetCookie
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">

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
'*  更新履歴　: 2010/04/14 Rev 10.4.14 閉店店舗、SVF化対応  by 宮本
'************************************************************************
	
	aglngKigyoCd   = Session("wk_ComCD")
	aglngTenpoCd = Session("wk_BrcCD")
	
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
'*  更新履歴　: 2010/04/14 Rev 10.4.14 閉店店舗、SVF化対応  by 宮本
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
			Call csOutputLogTxt(err.number,"afGetTenpoKbn(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", "tar600")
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
'*  更新履歴　: 2001/10/15 Ver 001 版数を001とする  by 高松
'*  更新履歴　: 2010/04/14 Rev 10.4.14 閉店店舗、SVF化対応  by 宮本
'************************************************************************
	Dim apstrSql				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
    Dim xTemp
	Dim xCol	
	Dim xTo
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)
	
	'決算月・決算日を抽出
	apstrSql = "Select 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,売上初期日付,店舗売上初期日付" & _
			   " From M_企業 LEFT JOIN M_企業修正 " & _
	           " ON M_企業.企業CD=M_企業修正.企業CD " & _
	           " Where M_企業.企業CD=" & aglngKigyoCd & "" 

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
	call csGetGetudo(agstrSysDate,agstrKessanD,agintGetudoFlg,agstrGetudo)
	'年度を検索
	Call csGetGetudoDate(agstrGetudo,agstrKessanD,agintGetudoFlg,apstrKitenbi,xTo)
	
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

	afGetHiduke = true

End function
%>

<%
Function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/04/14 Rev 10.4.14 閉店店舗、SVF化対応  by 宮本
'************************************************************************
	Dim xSql		'SQL文
	Dim xIdx		'ﾙｰﾌﾟｶｳﾝﾀ

	afGetTenpo = False
	
	if agintKBN = "0" then
		'店舗ﾛｸﾞｲﾝ時はﾛｸﾞｲﾝ店舗
		agstrTenpoData = aglngTenpoCd
		afGetTenpo = True
		exit function
	end if
	
	'店舗配列取得
	Select Case cfGetTenpo(aglngKigyoCd, apstrKitenbi, 0, agstrTenpoDataCnt, agstrTenpoDataTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number,"afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", "tar600")
			agintError = SQL_NG
			Exit Function
			
		Case SQL_DATA_NONE,SQL_DATA_DEL
			agintError = 2
			Exit Function
			
	End Select
	
	'選択無し対応のため、全店舗分の店舗ｺｰﾄﾞも変数にもっておく
	agstrTenpoData = ""
	For xIdx = 0 To UBound(agstrTenpoDataTbl,2)
		If agstrTenpoData <> "" Then
			agstrTenpoData = agstrTenpoData + ","
		End If
		agstrTenpoData = agstrTenpoData & agstrTenpoDataTbl(0,xIdx)
	Next

	afGetTenpo = True

End Function
%>

<%
'function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/25 Ver 001 版数を001とする  by 林田
'************************************************************************
'Dim apstrSql		'SQL文
'Dim aplngTenpoCd	'店舗ｺｰﾄﾞ
'Dim aplngIndex		'ﾙｰﾌﾟｶｳﾝﾀ

'	afGetTenpo = false
	
'	aplngTenpoCd = Session("wk_BrcCD")

	'店舗ｺｰﾄﾞが本部か店舗か判断	
'	apstrSql = "SELECT 店舗区分 FROM M_店舗" & _
'			   " WHERE 店舗CD=" & aplngTenpoCd & " and 企業CD = " & aglngKigyoCd 
 
'	Select Case cfGetSearchData(apstrSql,agintKBN,true)
'	case SQL_NG
	'ｴﾗｰ
'		agintError = SQL_NG
'		exit function
'	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
'		agintError = 2
'		exit function
'	case SQL_SUCCESS
'	end select
	
	'店舗ﾏｽﾀからﾃﾞｰﾀ取得
	'店舗区分が「店舗」のみ
'	apstrSql = " SELECT 店舗CD,店舗名称" & _
'			   " FROM M_店舗" & _
'			   " WHERE 企業CD=" & aglngKigyoCd & _
'			   " AND 店舗区分=0"
			   
	'自店舗の店舗区分が「本部」の場合のみ全店舗表示
'	if agintKBN = "0" then
'		apstrSql = apstrSql & _
'				   " AND 店舗CD=" & aplngTenpoCd
'	end if

'	apstrSql = apstrSql & _
'		   " ORDER BY 店舗CD" 
	
'	select case cfMkArraySearchData(apstrSql,agstrTenpoDataCnt,agstrTenpoDataTbl,True)
'	case SQL_NG
	'ｴﾗｰ
'		agintError = SQL_NG
'		exit function
'	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
'		agintError = 2
'		exit function
'	case SQL_SUCCESS
'	end select
	
	'選択無し対応のため、全店舗分の店舗ｺｰﾄﾞも変数にもっておく
'	agstrTenpoData = ""
'	for aplngIndex = 0 to ubound(agstrTenpoDataTbl,2)
'		agstrTenpoData = agstrTenpoData & right("0000" & agstrTenpoDataTbl(0,aplngIndex),4)
'	next

'	afGetTenpo = true

'End function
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
'*  更新履歴　: 2001/10/15 Ver 001 版数を001とする  by 高松
'************************************************************************
%>
	<!--HTML本文開始-->
	<body onload="afInnerHTML(3);" onunload="asWindowChk();">
	<form action="crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraPreview">
	
	<!--検索条件ヘッダ-->
	<table ALIGN="center" WIDTH="370px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">

	<tr>
		<td WIDTH="100px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
			<font color="white">対象年月度</font>
		</td>
	
		<td noWrap HEIGHT="20px" bgcolor="<% = SELL_TABLE_FIELD %>" colspan="1" id="idTaisyo"></td>
	</tr>

	<%
	if agintKBN = "1" then
	%>
		<tr>
			<td WIDTH="100px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">店舗名</font>
			</td>
			<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="1">
			
				<table BORDER="0" CELLSPACING="0" CELLPADDING="1">
					<tr>
						<td>
							<select name="selTenpo" style="WIDTH: 200px" multiple size="3">
								<option selected value="0">選択無し</option>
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
		</tr>

	<%
	end if
	%>

	</table>

		<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
		<input type="hidden" name="hidKessanD" value="<% = agstrKessanD %>">
		<input type="hidden" name="hidKessanM" value="<% = agstrKessanM %>">
		<input type="hidden" name="hidTenpoCnt" value="<% = agstrTenpoDataCnt %>">
		<input type="hidden" name="hidTenpoData" value="<% = agstrTenpoData %>">
		<input type="hidden" name="hidSysYear" value="<% = DatePart("yyyy",now) %>">
		<input type="hidden" name="hidGatudo" value="<% = right(agstrGetudo,2) %>">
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
'*  更新履歴　: 2001/07/25 Ver 001 版数を001とする  by 林田
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		//top.location.href = "error.asp?errorCd=<% = agintError %>";
		parent.location.href = "error.asp?errorCd=<% = agintError %>";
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
'*  更新履歴　: 2001/10/12 Ver 001 版数を001とする  by 高松
'************************************************************************
Dim apintIdx
%>
<script Language="JavaScript">
<!--
var agstrSysDate = "" + <%=left(agstrSysDate,4)%> + <%=mid(agstrSysDate,6,2)%> + <%=right(agstrSysDate,2)%>;

function afInnerHTML()
{
var apstrHTML;
var apOnclick;

	//対象年月度･･･当年開始年月度～当年終了年月
	apstrHTML = "<select size='1' name='TaisyoYear' style='HEIGHT: 20px; WIDTH: 55px' " + apOnclick + ">";
	<%	for apintIdx = cint(left(agstrSysDate,4)) - URIAGE_YEARRANGE to cint(left(agstrSysDate,4))
	%>	apstrHTML = apstrHTML + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
	<%	next
	%>

	apstrHTML = apstrHTML + "</select>&nbsp;年&nbsp;";
	apstrHTML = apstrHTML + "<select name='TaisyoMonth' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + apOnclick + ">";
	<%	for apintIdx = 1 to 12
	%>	apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
	<%	next
	%>
	apstrHTML = apstrHTML + "</select>&nbsp;月度";

	idTaisyo.innerHTML=apstrHTML;
	
	frmKensaku.TaisyoYear.value=<% = left(agstrDefMonth,4) %>;
	frmKensaku.TaisyoMonth.value="<% = right(agstrDefMonth,2) %>";
}

//対象期間チェック
function afTaisyobiChk()
{
	var apstrChkDate;
	var apstrYF;
	var apstrYT;
	var apstrDay;
	
	//月
	apstrChkDate = frmKensaku.hidSysYear.value + "/" + frmKensaku.hidGatudo.value;

	//システム日付以降はエラー
	if (apstrChkDate < frmKensaku.TaisyoYear.value + "/" + frmKensaku.TaisyoMonth.value) {
		alert("今月度以降は入力できません");
		return false;
	}
	
	return true;

}
//-->
</script>
<%
end sub
%>
