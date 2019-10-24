<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ﾌｧｲﾙ名		: kesaku.asp
'*  版数			: 001
'*  機能概要		: 検索画面を表示
'*  備考			:
'*  更新履歴　　	: 2001/10/11 Ver 001 版数を001とする  by 中本
'*  更新履歴		: 2009/7/14 Rev 9.7.14 日付指定対応 店舗検索機能対応　by 大庭
'*	更新履歴		: 2011/02/14 Rev 11.2.14 総売上表示対応 by 神田
'************************************************************************
%>
<%
'変数宣言
Dim aglngKigyoCd				'所属企業ｺｰﾄﾞ
Dim aplngTenpoCd	            '店舗ｺｰﾄﾞ

Dim agintError					'ｴﾗｰ処理ｺｰﾄﾞ
Dim agstrSysDate				'ｼｽﾃﾑ日付
'Dim agstrDateN_F				'対象期間FROM
'Dim agstrDateN_T				'対象期間TO
'Dim agstrDateG_F				'対象期間月度FROM
'Dim agstrDateG_T				'対象期間月度TO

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
Dim agstrDefYear				'システム日付-xTemp日(年)
Dim agstrDefMonth				'システム日付-xTemp日(月)
Dim agstrDefDay					'システム日付-xTemp日(日)

dim agstrSyu_Syonichi			'週初日
dim agintSyu_Yobi				'週初曜日

Dim apBaseDate
Dim agAllTenpoCd
%>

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
'*  更新履歴　: 2001/10/11 Ver 001 版数を001とする  by 中本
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
'*  更新履歴　: 2001/10/11 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apstrSql				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
    Dim xTemp
    Dim xCol
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)
	
	'決算月・決算日を抽出
'	apstrSql = " SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,週初日,週初曜日 FROM M_企業" & _
'			   " WHERE 企業CD=" & aglngKigyoCd
	apstrSql = "Select 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,週初日,週初曜日,売上初期日付,店舗売上初期日付" & _
			   " From M_企業 LEFT JOIN M_企業修正 " & _
	           " ON M_企業.企業CD=M_企業修正.企業CD " & _
	           " Where M_企業.企業CD=" & aglngKigyoCd & "" 

	Select Case cfMkArraySearchData(apstrSql,apintKensu,apstrData,true)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetHiduke(kensaku.asp):" & err.Description & "【SQL】" & apstrSql, "Error",SESSION("PROCID"))
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 1
		exit function
	case SQL_SUCCESS
	end select
		
	'決算日を求める
	agstrKessanD = right("00" & apstrData(1,0),2)	'決算日
	agstrKessanM = right("00" & apstrData(0,0),2)	'決算月
	agintNendoFlg = apstrData(2,0)					'年度ﾌﾗｸﾞ
	agintGetudoFlg = apstrData(3,0)					'月度ﾌﾗｸﾞ
	agstrSyu_Syonichi = apstrData(4,0)				'週初日
	agintSyu_Yobi = apstrData(5,0)					'週初曜日
	
	'月度を検索
'	agstrGetudo=cfChangeNengetudo(agstrSysDate,agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg)
'	'年度を検索
'	agstrNendo= cfGetTaisyoNendo(agstrGetudo,agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg)
'	agstrNendo = left(agstrGetudo,4)
	
'	call csChangeNendo(left(agstrGetudo,4),right("00" & agstrKessanM,2),right("00" & agstrKessanD,2),agintNendoFlg,agintGetudoFlg,agstrDateN_F,agstrDateN_T)
'	call csChangeGetudo(agstrGetudo,right("00" & agstrKessanM,2),right("00" & agstrKessanD,2),agintNendoFlg,agintGetudoFlg,agstrDateG_F,agstrDateG_T)
	call csGetGetudo(agstrSysDate,agstrKessanD,agintGetudoFlg,agstrGetudo)
	'年度を検索
	agstrNendo = cfGetTaisyoNendo(agstrGetudo,agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg)
	
	'初期表示日付を算出
	if agintKbn = "1" then
		xCol = 6
	else
		xCol = 7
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
	
	call csGetGetudoDate(agstrDefMonth,agstrKessanD,agintGetudoFlg,apBaseDate,xTemp)	'対象日取得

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
'*  更新履歴　: 2001/10/11 Ver 001 版数を001とする  by 中本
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
		call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & apstrSql, "Error",SESSION("PROCID"))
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
	apstrSql = " SELECT M_店舗.店舗CD,M_店舗.店舗名称" 
	apstrSql = apstrSql & " FROM M_店舗" 
	apstrSql = apstrSql & "  LEFT JOIN"
	apstrSql = apstrSql & "       M_店舗詳細"
	apstrSql = apstrSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
	apstrSql = apstrSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	apstrSql = apstrSql & "  LEFT JOIN"
	apstrSql = apstrSql & "       M_企業修正"
	apstrSql = apstrSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
	apstrSql = apstrSql & " WHERE M_店舗.企業CD=" & aglngKigyoCd & " AND M_店舗.店舗区分=0 "
	apstrSql = apstrSql & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99' "
	apstrSql = apstrSql & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	apstrSql = apstrSql & "             ELSE '9999/99/99' END) >= '" & apBaseDate & "'"	

	'自店舗の店舗区分が「本部」の場合のみ全店舗表示
	if agintKBN = "0" then
		apstrSql = apstrSql & _
				   " AND M_店舗.店舗CD=" & aplngTenpoCd
	end if

	apstrSql = apstrSql & _
		   " ORDER BY 1" 
	
	select case cfMkArraySearchData(apstrSql,agstrTenpoDataCnt,agstrTenpoDataTbl,True)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & apstrSql, "Error",SESSION("PROCID"))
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
		agstrTenpoData = agstrTenpoData & right("0000" & agstrTenpoDataTbl(0,aplngIndex),4)
		agAllTenpoCd = agAllTenpoCd & "," & agstrTenpoDataTbl(0,aplngIndex)
	next
	agAllTenpoCd= right(agAllTenpoCd,len(agAllTenpoCd)-1)
	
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
'*  更新履歴　: 2001/10/11 Ver 001 版数を001とする  by 中本
'*  更新履歴  : 2009/7/14 Rev 9.7.14 日付指定対応 店舗検索機能対応　by 大庭
'*	更新履歴　: 2011/02/14 Rev 11.2.14 総売上表示対応 by 神田
'************************************************************************
Dim apintIdx
Dim xIdx

%>
	<!--HTML本文開始-->
	<body onload="afInnerHtml();asjGetCookie()" onunload="asWindowChk();">
	<form action="crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraMeisai">
	
	<!--検索条件ヘッダ-->
	<table ALIGN="center" WIDTH="450px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td WIDTH="60px" bgcolor="<% = SELL_TABLE_TITLE %>" rowspan="2" nowrap>
			<font color="white">検索条件</font>
		</td>
		<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="1" WIDTH="300px" nowrap>
			<input type="radio" value="1" name="rdoSort" checked>週順
			<input type="radio" value="2" name="rdoSort">金額順
			<input type="radio" value="3" name="rdoSort">客数順
			<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" width="90px" align="center">
				<input type="button" value="入力リセット" style="WIDTH: 90px" id="reset1" name="btnReset" 
					onclick="reset();afInnerHtml();asWindowChk();asjGetCookie();">
			</td>
		</td>
	</tr>
	<tr>
		<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2" nowrap>
			<input type="radio" value="1" name="rdoUriage" checked>純売上
			<input type="radio" value="2" name="rdoUriage">総売上
		</td>
	</tr>
	<tr>
		<td WIDTH="60px" bgcolor="<% = SELL_TABLE_TITLE %>" rowspan="1" nowrap>
			<font color="white">表示条件</font>
		</td>
		<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2" nowrap>
			<input type="radio" value="1" name="rdoHyoji" checked onclick="afInnerHtml();">年度指定
			<input type="radio" value="2" name="rdoHyoji" onclick="afInnerHtml();">日付指定
		</td>
	</tr>	
    <tr>
		<td WIDTH="60px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
			<font color="white"><span id="idHyojiNm"></span></font>
		</td>
	
		<td noWrap HEIGHT="20px" bgcolor="<% = SELL_TABLE_FIELD %>" colspan="3" id="idTaisyo">
			<span id="idHyojiKikan"></span>
		</td>
	</tr>
	<%
	if agintKBN = "1" then
	%>
		<tr>
			<td WIDTH="60px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">店舗名</font>
			</td>
			<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="1">
					<select name="selTenpo" style="WIDTH: 100%" multiple size="3">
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
				<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" width="90px" align="center">
				<input type="button" value="店舗検索" style="WIDTH: 90px" id="reset1" name="btnTenpoSearch" 
					onclick="csOpenTenpoSubWinS_multiChk('frmKensaku.selTenpo',<%=aglngKigyoCd%>,'<%=apBaseDate%>',0,0)">

			</td>
		</tr>
	<%
	else
	%>
	<input type="hidden" name="selTenpo" value="<%=aplngTenpoCd%>">
	<%
	end if
	%>
		<tr>
			<td nowrap bgcolor="<% = SELL_TABLE_TITLE %>">
				<font color="white">グラフ表示</font>
			</td>
			<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" colspan="3">
				１頁&nbsp;
				<select size="1" name="selWeekPerPage" style="width:50px">
					<%For xIdx = 1 To 53%>
					<option value="<%=xIdx%>" <%If xIdx = 20 Then Response.Write("selected") End If%>><%=xIdx%></option>
					<%Next%>
				</select>
				行
			</td>
		</tr>
	</table>
		<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
		<input type="hidden" name="hidKessanD" value="<% = agstrKessanD %>">
		<input type="hidden" name="hidKessanM" value="<% = agstrKessanM %>">
		<input type="hidden" name="hidTenpoCnt" value="<% = agstrTenpoDataCnt %>">
		<input type="hidden" name="hidTenpoData" value="<% = agstrTenpoData %>">
		<input type="hidden" name="hidNendoFlg" value="<% = agintNendoFlg %>">
		<input type="hidden" name="hidGetudoFlg" value="<% = agintGetudoFlg %>">
		<input type="hidden" name="hidSyu_Syonichi" value="<% = agstrSyu_Syonichi %>">
		<input type="hidden" name="hidSyu_Yobi" value="<% = agintSyu_Yobi %>">
		<input type="hidden" name="hidSysYear" value="<% = DatePart("yyyy",now) %>">
		<input type="hidden" name="hidSysMonth" value="<% = DatePart("m",now) %>">
		<input type="hidden" name="hidSysDay" value="<% = DatePart("d",now) %>">
		<input type="hidden" name="hidGatudo" value="<% = right(agstrGetudo,2) %>">
		<input type="hidden" name="hidTenpoKbn" value="<% = agintKBN %>">
		<input type="hidden" name="hidAllTenpoCd" value="<% = agAllTenpoCd %>">
	</form>
	</body>

	</html>
	
	
<script Language="JavaScript">
<!--

function afInnerHtml(){

	var xjHtml

	if (frmKensaku.rdoHyoji[0].checked== true){
	
		idHyojiNm.innerHTML ="対象年"
	
		xjHtml="<select size='1' name='TaisyoYear' style='HEIGHT: 20px; WIDTH: 55px'>"
		<%for apintIdx = cint(agstrNendo) - URIAGE_YEARRANGE to cint(agstrNendo)
			 if apintIdx = cint(agstrDefYear) then %>
		xjHtml=xjHtml+"<option value='<% = cint(apintIdx) %>' selected><%=cint(apintIdx)%></option>"
		<%	 else	%>
		xjHtml=xjHtml+"<option value='<% = apintIdx %>'><%=apintIdx%></option>"
		<%   end if
		  next%>
		xjHtml=xjHtml+"</select>&nbsp;年度&nbsp;"
		
		idHyojiKikan.innerHTML=xjHtml
	
	}else{
	
		idHyojiNm.innerHTML ="対象日"
		
		xjHtml="<select size='1' name='selTaisyoDateY' style='HEIGHT: 20px; WIDTH: 55px' onchange='afGetYoubi()'>"
		<%for apintIdx = cint(left(agstrDefDay,4)) - URIAGE_YEARRANGE to cint(left(agstrDefDay,4))
			 if apintIdx = cint(left(agstrDefDay,4)) then %>
		xjHtml=xjHtml+"<option value='<% = apintIdx %>' selected><%=apintIdx%></option>"
		<%	 else	%>
		xjHtml=xjHtml+"<option value='<% = apintIdx %>'><%=apintIdx%></option>"
		<%	 end if
		  next%>
		xjHtml=xjHtml+"</select>&nbsp;年&nbsp;"

		xjHtml=xjHtml+"<select size='1' name='selTaisyoDateM' style='HEIGHT: 20px; WIDTH: 40px' onchange='afGetYoubi()'>"
		<%for apintIdx = 1 to 12
			 if apintIdx = cint(mid(agstrDefDay,6,2)) then %>
		xjHtml=xjHtml+"<option value='<% = apintIdx %>' selected><%=apintIdx%></option>"
		<%	 else	%>
		xjHtml=xjHtml+"<option value='<% = apintIdx %>'><%=apintIdx%></option>"
		<%	 end if
		  next%>
		xjHtml=xjHtml+"</select>&nbsp;月&nbsp;"

		xjHtml=xjHtml+"<select size='1' name='selTaisyoDateD' style='HEIGHT: 20px; WIDTH: 40px' onchange='afGetYoubi()'>"
		<%for apintIdx = 1 to 31
			 if apintIdx = cint(mid(agstrDefDay,9,2)) then %>
		xjHtml=xjHtml+"<option value='<% = apintIdx %>' selected><%=apintIdx%></option>"
		<%	 else	%>
		xjHtml=xjHtml+"<option value='<% = apintIdx %>'><%=apintIdx%></option>"
		<%	 end if
		  next%>
		xjHtml=xjHtml+"</select>&nbsp;日&nbsp;<font id='ifYoubi'></font>&nbsp;を含む週から表示"		
		
		
		idHyojiKikan.innerHTML=xjHtml
		
		afGetYoubi();

	}
}

//曜日名表示
function afGetYoubi()
{
	<% csGetDayname "document.frmKensaku.selTaisyoDateY", _
					"document.frmKensaku.selTaisyoDateM", _
					"document.frmKensaku.selTaisyoDateD","ifYoubi" %>
	return true;
}

//クッキー取得、ラジオボタンセット
function asjGetCookie()
{
	var xrdoSort = csGetCookie("gar190rdoSort");
	var xrdoUriage = csGetCookie("gar190rdoUriage");
	var xrdoHyoji = csGetCookie("gar190rdoHyoji");

	// 検索条件条件
	if (xrdoSort==""){xrdoSort=0}
	frmKensaku.rdoSort[xrdoSort].checked = true
	// 表示金額
	if (xrdoUriage==""){xrdoUriage=0}
	frmKensaku.rdoUriage[xrdoUriage].checked = true
	// 表示条件
	if (xrdoHyoji==""){xrdoHyoji=0}
	frmKensaku.rdoHyoji[xrdoHyoji].checked = true
	
	afInnerHtml();
}

//クッキー保存
function asjSetCookie()
{
	var xrdoSort
	var xrdoUriage
	var xrdoHyoji
	
	if (frmKensaku.rdoSort[0].checked==true){xrdoSort=0}
	if (frmKensaku.rdoSort[1].checked==true){xrdoSort=1}
	if (frmKensaku.rdoSort[2].checked==true){xrdoSort=2}
	csSetCookie("gar190rdoSort",xrdoSort);

	if (frmKensaku.rdoUriage[0].checked==true){xrdoUriage=0}
	if (frmKensaku.rdoUriage[1].checked==true){xrdoUriage=1}
	csSetCookie("gar190rdoUriage",xrdoUriage);
	
	if (frmKensaku.rdoHyoji[0].checked==true){xrdoHyoji=0}
	if (frmKensaku.rdoHyoji[1].checked==true){xrdoHyoji=1}
	csSetCookie("gar190rdoHyoji",xrdoHyoji);
}
//-->
</script>
<%

	call csOpenTenpoSubWinS_multiChk()
	call csGetCookie	'クッキー取得関数の呼び出し
	call csSetCookie	'クッキー取得関数の呼び出し
	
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
'*  更新履歴　: 2001/10/11 Ver 001 版数を001とする  by 中本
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

<script Language="JavaScript">
<!--

//対象期間チェック
function afTenpoChk()
{
	var xTenpoKbn = <%=agintKBN%>;
	//店舗起動の場合はチェック不要
	if (xTenpoKbn != "1"){
		return true;
	}

/*-------- Del 2001/11/29 Hayashida -S-
	var apSelCnt = 0;
	//選択無しが選択されていないか？
	if (frmKensaku.selTenpo[0].selected == true) {
		alert("グラフを選択した場合は、1店舗のみ指定してください")
		return false;
	}  
	var apIdx = 1;
	//複数店舗指定されていないか？
	while (apIdx <= <%=agstrTenpoDataCnt-1%>){
		if (frmKensaku.selTenpo[apIdx].selected == true) {
			apSelCnt++;
			if (apSelCnt > "1") {
				alert("グラフを選択した場合は、1店舗のみ指定してください")
				return false;
			}
		}  
		apIdx++;
	}	
-------- Del 2001/11/29 Hayashida -E-*/

	return true;
}

//-->
</script>
