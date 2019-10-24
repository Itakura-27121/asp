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
'*  ﾌｧｲﾙ名		: kesaku.asp
'*  版数			: 001
'*  機能概要		: 検索画面を表示
'*  備考			:
'*  更新履歴　　	: 2001/10/15 Ver 001 版数を001とする  by 高松
'*                  : 2007/12/25 Rev7.12.25 年度表示の不具合に対応 by 安倍
'*                  : 2010/02/23 Rev10.2.23 企業・店舗取得共通化(閉店店舗含む)・SVF対応・FCジーﾌﾟﾛｸﾞﾗﾑ移動・SVR対応 by tamura
'*　　　　　　　　　: 2011/02/14 Rev 11.2.14 総売上表示対応 by 神田
'************************************************************************
%>
<%
'変数宣言
Dim aglngKigyoCd				'所属企業ｺｰﾄﾞ
Dim aglngTenpoCd				'所属店舗ｺｰﾄﾞ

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
Dim agstrKitenbi

Dim agintIndex					'ｶｳﾝﾀ
Dim agintMeisaiCnt	

Dim agintKBN					'店舗区分
Dim agstrTenpoDataTbl()			'店舗保存配列
Dim agstrTenpoDataCnt			'店舗保存配列・件数
Dim agstrTenpoData				'全店舗ｺｰﾄﾞ格納文字列
Dim apintGetudoFlg				'月度ﾌﾗｸﾞ

'dim agintNendoFlg
'dim agstrNendo
dim agintGetudoFlg
dim agstrGetudo
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">

<script Language="JavaScript">
<!--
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

//クッキー取得、ラジオボタンセット
function asjGetCookie()
{
	var xrdoUriage = csGetCookie("gar220rdoUriage");

	// 検索条件条件
	if (xrdoUriage==""){xrdoUriage=0}
	frmKensaku.rdoUriage[xrdoUriage].checked = true
}

//クッキー保存
function asjSetCookie()
{
	var xrdoUriage

	if (frmKensaku.rdoUriage[0].checked==true){xrdoUriage=0}
	if (frmKensaku.rdoUriage[1].checked==true){xrdoUriage=1}
	csSetCookie("gar220rdoUriage",xrdoUriage);
}

-->
</script>

</head>

<%
	Call csOpenTenpoSubWinS_multiChk()'店舗選択ウィンドウ
	Call csGetCookie	'クッキー取得関数の呼び出し
	Call csSetCookie	'クッキー取得関数の呼び出し


	Call asMain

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
	aglngTenpoCd   = Session("wk_BrcCD")
	
	'DB接続
	if cfConnectDatabase = false then 
		agintError = SQL_NG
		call asErrorHTML()
		Exit Sub
	end if
	
	'店舗区分を取得
	If (afGetTenpoKbn = False) Then
		Call asErrorHTML
		Exit Sub
	End If
	
	'検索条件の日付ﾃﾞｰﾀ取得
	if (afGetHiduke=false) then
		call asErrorHTML
		call cfCloseDatabase
		exit sub
	end if
	
	'M_店舗を検索し、データを配列に格納
	if Not(afGetTenpo) then
		call asErrorHTML
		call cfCloseDatabase
		exit sub
	end if
	
'	'検索条件の店舗ﾃﾞｰﾀ取得
'	if (afGetTenpo=false) then
'		call asErrorHTML
'		exit sub
'	end if
'	
'	'検索条件の日付ﾃﾞｰﾀ取得
'	if (afGetHiduke=false) then
'		call asErrorHTML
'		exit sub
'	end if

	call cfCloseDatabase
	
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
'*  更新履歴　: 2001/10/15 Ver 001 版数を001とする  by 高松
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
'	apstrSql = " SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業" & _
'			   " WHERE 企業CD=" & aglngKigyoCd
	apstrSql = "Select 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,売上初期日付,店舗売上初期日付" & _
			   " From M_企業 LEFT JOIN M_企業修正 " & _
	           " ON M_企業.企業CD=M_企業修正.企業CD " & _
	           " Where M_企業.企業CD=" & aglngKigyoCd & "" 

	Select Case cfMkArraySearchData(apstrSql,apintKensu,apstrData,false)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetHiduke(kensaku.asp):" & err.Description & "【SQL】" & apstrSql, "Error",Session("PROCID"))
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
'	agintNendoFlg = apstrData(2,0)	'年度ﾌﾗｸﾞ
	agintGetudoFlg = apstrData(3,0)	'月度ﾌﾗｸﾞ
	
	'月度を検索
'	agstrGetudo=cfChangeNengetudo(agstrSysDate,agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg)

	'年度を検索
'	agstrNendo= cfGetTaisyoNendo(agstrGetudo,agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg)
	
	
'	call csChangeGetudo(agstrGetudo,right("00" & agstrKessanM,2),right("00" & agstrKessanD,2),agintNendoFlg,agintGetudoFlg,agstrDateG_F,agstrDateG_T)
	call csGetGetudo(agstrSysDate,agstrKessanD,agintGetudoFlg,agstrGetudo)
	
	'年度を検索
	Call csGetGetudoDate(agstrGetudo,agstrKessanD,apintGetudoFlg,agstrKitenbi,xTo)
	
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
Function afGetTenpoKbn()
'************************************************************************
'*  関数名　　: Function afGetTenpoKbn() 
'*  版数　　　: 001
'*  機能概要　: 店舗区分を取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/02/23 Ver 001 新規作成 by tamura
'************************************************************************
	Dim xSql		'SQL文

	afGetTenpoKbn = False

	'店舗ｺｰﾄﾞが本部か店舗か判断	
	xSql = "SELECT 店舗区分 FROM M_店舗" & _
			   " WHERE 店舗CD=" & aglngTenpoCd & " and 企業CD = " & aglngKigyoCd 
 
	Select Case cfGetSearchData(xSql,agintKBN,false)
		Case SQL_NG
			'ｴﾗｰ
			Call csOutputLogTxt(err.number,"afGetTenpoKbn(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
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
function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/25 Ver 001 版数を001とする  by 林田
'************************************************************************
Dim apstrSql		'SQL文
Dim aplngTenpoCd	'店舗ｺｰﾄﾞ
Dim aplngIndex		'ﾙｰﾌﾟｶｳﾝﾀ

	afGetTenpo = false
	
	aplngTenpoCd = Session("wk_BrcCD")

'	'店舗ｺｰﾄﾞが本部か店舗か判断	
'	apstrSql = "SELECT 店舗区分 FROM M_店舗" & _
'			   " WHERE 店舗CD=" & aplngTenpoCd & " and 企業CD = " & aglngKigyoCd 
' 
'	Select Case cfGetSearchData(apstrSql,agintKBN,true)


	'検索データの取得
	select case cfGetTenpo(aglngKigyoCd, agstrKitenbi, 0, agstrTenpoDataCnt, agstrTenpoDataTbl, false)
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		agintError = 2
		exit function
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(err.number, "afGetTenpoM(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		agintError = SQL_NG
		exit function
	end select
	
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
'*  更新履歴　: 2001/10/15 Ver 001 版数を001とする  by 高松
'*　更新履歴　: 2011/02/14 Rev 11.2.14 検索条件/入力ﾘｾｯﾄを追加 by 神田
'************************************************************************
%>
<!--HTML本文開始-->
<body onload="afInnerHTML();asjGetCookie();" onunload="asWindowChk();">
<form action="crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraPreview">
	<!--検索条件ヘッダ-->
	<table align="center" width="400px" border="1" cellspacing="1" cellpadding="2" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td nowrap width="70px" bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">対象年月度</font>
		</td>
		<td height="20px" bgcolor="<% = SELL_TABLE_FIELD %>" id="idTaisyo"></td>
		<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" width="100px" align="center">
			<input type="button" value="入力リセット" style="width: 100%" id="reset1" name="btnReset" 
				onclick="reset();afInnerHTML();asjGetCookie();asWindowChk();">
		</td>
	</tr>
	<tr>
		<td width="70px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
			<font color="white">検索条件</font>
		</td>
		<td nowrap height="20px" bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
			<input type="radio" value="0" name="rdoUriage" checked>純売上
			<input type="radio" value="1" name="rdoUriage">総売上
		</td>
	</tr>
	<%If agintKBN = "1" Then%>
		<tr>
			<td width="70px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">店舗名</font>
			</td>
			<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="1">
				<table border="0" cellspacing="0" cellpadding="1">
					<tr>
						<td>
							<select name="selTenpoList" style="width: 200px" multiple size="3">
								<option selected value="NOSELECT">選択無し</option>
							<%For agintIndex=0 To agstrTenpoDataCnt-1%>
								<option value="<% = agstrTenpoDataTbl(0,agintIndex)%>"><% = agstrTenpoDataTbl(1,agintIndex) %></option>
							<%Next%>
							</select>
						</td>
					</tr>
				</table>
			</td>
			<td width="100px" bgcolor="<% = SELL_TABLE_FIELD %>">
				<input type="button" value="店舗検索" style="width:100%" name="btnSearchTenpo" 
					   onclick="csOpenTenpoSubWinS_multiChk('frmKensaku.selTenpoList',<%=aglngKigyoCd%>,'<%=agstrKitenbi%>',0,0)">
			</td>
		</tr>
	<%End If%>
	<%If Cint(agintKbn)<>1 Then%>
		<input type="hidden" name="selTenpoList" value="<% = Clng(aglngTenpoCd) %>">
	<%End If%>
	</table>
	
	<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
	<input type="hidden" name="hidKessanD" value="<% = agstrKessanD %>">
	<input type="hidden" name="hidKessanM" value="<% = agstrKessanM %>">
	<input type="hidden" name="hidTenpoCnt" value="<% = agstrTenpoDataCnt %>">
	<%If agintKBN = "1" Then%>
		<input type="hidden" name="hidTenpoData" value="<%= agstrTenpoData %>">
	<%Else%>
		<input type="hidden" name="hidTenpoData" value="<%= aglngTenpoCd %>">
	<%End If%>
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
	<%	for apintIdx = cint(left(agstrSysDate,4)) - URIAGE_YEARRANGE to cint(left(agstrSysDate,4)) + 1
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
//	if (apstrChkDate < frmKensaku.TaisyoYear.value + "/" + frmKensaku.TaisyoMonth.value) {
//		alert("今月度以降は入力できません");
//		return false;
//	}
	
	return true;
}

//-->
</script>
<%
End Sub
%>
