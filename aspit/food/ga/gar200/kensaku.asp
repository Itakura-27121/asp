<%@ Language=VBScript %><% Option Explicit %>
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
'*  ﾌｧｲﾙ名		: kesaku.asp
'*  版数			: 001
'*  機能概要		: 検索画面を表示
'*  備考			:
'*  更新履歴　　	: 2001/10/22 Ver 001 版数を001とする  by 宮城
'*  更新履歴		: 2008/06/20 Rev 8.6.20 休前日対応  by M.Iiduka
'*　更新履歴　　　　: 2011/02/10 Rev 11.2.10 総売上表示対応 by 神田
'************************************************************************
'■ 定数宣言
Const P_CON_MAX_TENPO_NUM = 200
'変数宣言
Dim aglngKigyoCd				'所属企業ｺｰﾄﾞ
Dim aglngTenpoCd				'店舗ｺｰﾄﾞ

Dim agintError					'ｴﾗｰ処理ｺｰﾄﾞ
Dim agstrSysDate				'ｼｽﾃﾑ日付
'Dim agstrDateN_F				'対象期間FROM
'Dim agstrDateN_T				'対象期間TO
'Dim agstrDateG_F				'対象期間月度FROM
'Dim agstrDateG_T				'対象期間月度TO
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
'dim agstrNendo
dim agintGetudoFlg
dim agstrGetudo

Dim agstrDateG  

Dim agstrKitenbi			'基点日	


%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">
<%
	Call csOpenTenpoSubWinS_multiChk()'店舗選択ウィンドウ
	Call csGetCookie	'クッキー取得関数の呼び出し
	Call csSetCookie	'クッキー取得関数の呼び出し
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

//cookie保存値の取得
function asjGetCookie(){
var xValue;

	// 検索条件(表示順)
	xValue = csGetCookie("SortValue");
	if ((xValue == "") || (xValue == "0")) {xValue = "1";}
	frmKensaku.hidSort.value = xValue;
	frmKensaku.rdoSort[(parseInt(xValue)-1)].checked = true;

	// 検索条件(表示金額)
	xValue = csGetCookie("UriageValue");
	if ((xValue == "") || (xValue == "0")) {xValue = "1";}
	frmKensaku.hidUriage.value = xValue;
	frmKensaku.rdoUriage[(parseInt(xValue)-1)].checked = true;
}

//cookie保存
function asjSetCookie(){

	// 検索条件(表示順)
	csSetCookie("SortValue", frmKensaku.hidSort.value);
	// 検索条件(表示金額)
	csSetCookie("UriageValue", frmKensaku.hidUriage.value);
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
'*  更新履歴　: 2001/10/22 Ver 001 版数を001とする  by 宮城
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
'*  更新履歴　: 2001/10/22 Ver 001 版数を001とする  by 宮城
'*          　: 2010/02/15 Ver 002 閉店店舗非表示対応 by 弓山
'************************************************************************
	Dim apstrSql				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
    Dim xTemp
    Dim xCol
	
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
		agintError = SQL_NG
		call csOutputLogTxt(err.number, "afGetHiduke(kensaku.asp):" & err.Description & "【SQL】" & apstrSql, "Error","gar200")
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
'	agstrGetudo=cfChangeNengetudo(agstrSysDate,agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg)
	'年度を検索
'	agstrNendo= cfGetTaisyoNendo(agstrGetudo,agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg)
'	call csChangeNendo(left(agstrGetudo,4),right("00" & agstrKessanM,2),right("00" & agstrKessanD,2),agintNendoFlg,agintGetudoFlg,agstrDateN_F,agstrDateN_T)
'	call csChangeGetudo(agstrGetudo,right("00" & agstrKessanM,2),right("00" & agstrKessanD,2),agintNendoFlg,agintGetudoFlg,agstrDateG_F,agstrDateG_T)

	'月度を検索
	call csGetGetudo(agstrSysDate,agstrKessanD,agintGetudoFlg,agstrGetudo)
	'年度を検索
	Call csGetGetudoDate(agstrGetudo,agstrKessanD,agintGetudoFlg,agstrKitenbi,xTemp)
	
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
function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/22 Ver 001 版数を001とする  by 宮城
'*          　: 2010/02/15 Ver 002 閉店店舗非表示対応 by 弓山
'************************************************************************
Dim apstrSql		'SQL文
'Dim aplngTenpoCd	'店舗ｺｰﾄﾞ
Dim aplngIndex		'ﾙｰﾌﾟｶｳﾝﾀ

	afGetTenpo = false

'-------- Del 2010/02/15 Yumiyama -S-	
'	aplngTenpoCd = Session("wk_BrcCD")

'	'店舗ｺｰﾄﾞが本部か店舗か判断	
'	apstrSql = "SELECT 店舗区分 FROM M_店舗" & _
'			   " WHERE 店舗CD=" & aplngTenpoCd & " and 企業CD = " & aglngKigyoCd 
 
'	Select Case cfGetSearchData(apstrSql,agintKBN,true)
'	case SQL_NG
'	'ｴﾗｰ
'		agintError = SQL_NG
'		call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & apstrSql, "Error","gar200")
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
'		agintError = SQL_NG
'		call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & apstrSql, "Error","gar200")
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
'-------- Del 2010/02/15 Yumiyama -E-

		'店舗配列取得
	Select Case cfGetTenpo(aglngKigyoCd, agstrKitenbi, 0, agstrTenpoDataCnt, agstrTenpoDataTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number,"afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar200")
			agintError = SQL_NG
			Exit Function
			
		Case SQL_DATA_NONE,SQL_DATA_DEL
			agintError = 1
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
'*  更新履歴　: 2001/10/22 Ver 001 版数を001とする  by 宮城
'*  更新履歴  : 2008/06/20 Rev 8.6.20 休前日対応  by M.Iiduka
'*　更新履歴　: 2011/02/10 Rev 11.2.10 総売上表示対応 by 神田
'************************************************************************
	Dim apintIdx
%>
	<!--HTML本文開始-->
	<body onload="asjGetCookie();" onunload="asWindowChk();">
	<form action="crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraMeisai">
	<table align=center height="100%" width="100%">
	<tr><td>
	<!--検索条件ヘッダ-->
	<table ALIGN="center" WIDTH="400px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td WIDTH="60px" bgcolor="<% = SELL_TABLE_TITLE %>" rowspan="2" nowrap>
			<font color="white">検索条件</font>
		</td>
		<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="1" nowrap>
			<input type="radio" value="1" name="rdoSort" onclick="frmKensaku.hidSort.value=1;" checked>曜日順
			<input type="radio" value="2" name="rdoSort" onclick="frmKensaku.hidSort.value=2;">金額順
			<input type="radio" value="3" name="rdoSort" onclick="frmKensaku.hidSort.value=3;">客数順
			<input type="hidden" name="hidSort" value="1">
			<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>">
				<input type="button" value="入力リセット" style="WIDTH: 100px" id="reset1" name="btnReset"
				 onclick="reset();asWindowChk();asjGetCookie();">
			</td>
		</td>
	</tr>
	<tr>
		<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2" nowrap>
			<input type="radio" value="1" name="rdoUriage" onclick="frmKensaku.hidUriage.value=1;" checked>純売上
			<input type="radio" value="2" name="rdoUriage" onclick="frmKensaku.hidUriage.value=2;">総売上
			<input type="hidden" name="hidUriage" value="1">
		</td>
	</tr>	
    <tr>
		<td WIDTH="60px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
			<font color="white">対象年月</font>
		</td>
		<td noWrap HEIGHT="20px" bgcolor="<% = SELL_TABLE_FIELD %>" colspan="1" id="idTaisyo">
			<select size='1' name='TaisyoYear' style='HEIGHT: 20px; WIDTH: 55px'>
			<%	for apintIdx = cint(left(agstrGetudo,4)) - URIAGE_YEARRANGE to cint(left(agstrGetudo,4)) %>
			<%		if apintIdx = cint(left(agstrDefMonth,4)) then%>
						<option value='<% = apintIdx %>' selected><%=apintIdx%></option>
			<%		else%>	
						<option value='<% = apintIdx %>'><%=apintIdx%></option>
			<%		end if%>			
			<%	next%>
			</select>&nbsp;年&nbsp;
			<select name='TaisyoMonth' size='1' style='HEIGHT: 20px; WIDTH: 40px'>
			<%	for apintIdx = 1 to 12 
					if apintIdx = cint(right(agstrDefMonth,2)) then%>
						<option value='<% = right("00" & apintIdx,2) %>' selected><%=apintIdx%></option>
			<%		else%>									
						<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>
			<%		end if%>	 	
			<%	next%>
			</select>&nbsp;月度&nbsp;
		</td>
		<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>">
			<input type="checkbox" name="chkBHoliday">休前日集計</td>
	</tr>
	<%
	if agintKBN = "1" then
	%>
		<tr>
			<td WIDTH="60px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">店舗名</font>
			</td>
			<td bgcolor="<% = SELL_TABLE_FIELD %>">
				<table BORDER="0" CELLSPACING="0" CELLPADDING="1">
					<tr>
						<td>
							<select name="selTenpo" style="WIDTH: 200px" multiple size="3">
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
	</td>
	</tr>
	
	</table>	
		<input type="hidden" name="selKigyo" value="<% = aglngKigyoCd %>">
		<input type="hidden" name="hidTenpoCnt" value="<% = agstrTenpoDataCnt %>">
		<input type="hidden" name="hidTenpoData" value="<% = agstrTenpoData %>">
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
