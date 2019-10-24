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
'*  更新履歴　　	: 2004/07/01 Ver 001 版数を001とする  by toho大森
'*　更新履歴　　　　: 2011/02/14 Rev 11.2.14 総売上表示対応 by 神田
'************************************************************************
%>
<%
'変数宣言
Dim apFcOwnerKigyoCd		'FCｵｰﾅｰ企業CD(ﾛｸﾞｲﾝ企業)

Dim aglngKigyoCd			'所属企業ｺｰﾄﾞ

Dim agintError				'ｴﾗｰ処理ｺｰﾄﾞ
Dim agstrSysDate			'ｼｽﾃﾑ日付
Dim agstrDefMonth			'システム日付-xTemp日(月)
Dim agstrDefDay				'システム日付-xTemp日(日)

Dim agstrKessanD			'決算日
Dim agstrKessanM			'決算月
Dim agstrKitenbi
Dim apintGetudoFlg			'月度ﾌﾗｸﾞ

Dim agintIndex				'ｶｳﾝﾀ
Dim agintMeisaiCnt	

Dim apstrKigyoData()		'企業検索結果データ
Dim aglngKigyoCnt			'企業検索データ総数
Dim apstrKigyoResult		'検索結果フラグ
Dim apstrTenpoData()		'店舗検索結果データ
Dim aglngTenpoCnt			'店舗検索データ総数
Dim apstrTenpoResult		'検索結果フラグ

Dim agintKBN				'店舗区分
Dim agstrTenpoData			'全店舗ｺｰﾄﾞ格納文字列

Dim agintNendoFlg
Dim agstrNendo
Dim agintGetudoFlg
Dim agstrGetudo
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
function asWindowChk(){
	if (subWin==null){
		return true;
	}
	if (subWin.closed){
		return true;
	}else{
		subWin.close();
	}
}	

//店舗選択ﾁｪｯｸ
function afTaisyoChk(){
	if (frmKensaku.selTenpoList.value==''){
		alert("店舗を選択してください")
		return false;
	}
	return true;
}

//店舗検索ボタン押下時処理
function asOnClickSearchTenpo(vOwnerKigyoCd, vKitenbi)
{
	asWindowChk();
	var jKigyouCd = frmKensaku.selKigyoList.options[frmKensaku.selKigyoList.selectedIndex].value
	if (jKigyouCd == 0) {
		jKigyouCd = ''
	}
	csOpenTenpoSubWinS_multiChk('frmKensaku.selTenpoList', vOwnerKigyoCd, vKitenbi, 0, 1, jKigyouCd, undefined, 12)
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


	Call asMain()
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
'*  更新履歴　: 2004/07/01 Ver 001 版数を001とする  by toho大森
'************************************************************************
	
	'ログイン情報から企業CDを変数に格納
	apFcOwnerKigyoCd = Session("wk_ComCD")
	aglngKigyoCd   = Session("wk_ComCD")

	'DB接続
	if Not(cfConnectDatabase) then
		agintError = SQL_NG
		call asErrorHTML()
		exit sub
	end if

	'検索条件の日付ﾃﾞｰﾀ取得
	if (afGetHiduke=false) then
		call asErrorHTML
		call cfCloseDatabase
		exit sub
	end if
	
	'FC企業ﾏｽﾀの取得
	if Not(afGetKigyoM) then
		call cfCloseDatabase
		exit sub
	end if
	
	'M_店舗を検索し、データを配列に格納
	if Not(afGetTenpoM) then
		call cfCloseDatabase
		exit sub
	end if
		
	call asMakeMonth

	'HTML作成
	call asMakeHTML

	call cfCloseDatabase
	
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
'*  更新履歴　: 2004/07/01 Ver 001 版数を001とする  by toho大森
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
	           " Where M_企業.企業CD=" & apFcOwnerKigyoCd & "" 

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
	agintNendoFlg = apstrData(2,0)	'年度ﾌﾗｸﾞ
	agintGetudoFlg = apstrData(3,0)	'月度ﾌﾗｸﾞ
	
	'月度を検索
	call csGetGetudo(agstrSysDate,agstrKessanD,agintGetudoFlg,agstrGetudo)
	'年度を検索
	Call csGetGetudoDate(agstrGetudo,agstrKessanD,apintGetudoFlg,agstrKitenbi,xTo)
	
	'初期表示日付を算出
	xCol = 4
	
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
function afGetKigyoM()
'************************************************************************
'*  関数名　　	: afGetKigyoM() 
'*  版数　　　	: 001
'*  機能概要　	: 検索条件の企業データ取得
'*  引数　　　	: 無し
'*  戻り値　　	: True : 成功  False : 失敗
'*  備考　　　	: 
'*  更新履歴　	: 2004/07/01 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim xSql
	Dim aplngIndex
	
	afGetKigyoM = false	'戻値初期化
	
	apstrKigyoResult = cfGetKigyoR(apFcOwnerKigyoCd, agstrKitenbi, 0, aglngKigyoCnt, apstrKigyoData, false)	
	select case apstrKigyoResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		agintError = 3
		call asErrorHTML()
		exit function
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(err.number, "afGetKigyoM(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		agintError = SQL_NG
		call asErrorHTML()
		exit function
	case SQL_SUCCESS
		if aglngKigyoCnt<2 then
			agintError = 3
			call asErrorHTML()
			exit function
		end if	
	end select
	
	afGetKigyoM = true	'戻値セット
	
end function
%>

<%
function afGetTenpoM()
'************************************************************************
'*  関数名　　	: afGetTenpoM() 
'*  版数　　　	: 001
'*  機能概要　	: 検索条件の店舗データ取得
'*  引数　　　	: 無し
'*  戻り値　　	: True : 成功  False : 失敗
'*  備考　　　	: 
'*  更新履歴		: 2004/07/01 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim xSql	
	Dim aplngIndex		'ﾙｰﾌﾟｶｳﾝﾀ
	
	afGetTenpoM = false		'戻り値初期化
	
	apstrTenpoResult = cfGetTenpoR(apFcOwnerKigyoCd, agstrKitenbi, 0, aglngTenpoCnt, apstrTenpoData, false)
	select case apstrTenpoResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		agintError = 2
		call asErrorHTML()
		exit function
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(err.number, "afGetTenpoM(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		agintError = SQL_NG
		call asErrorHTML()
		exit function
	end select

	afGetTenpoM = true		'戻り値セット
	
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
'*  更新履歴　: 2004/07/01 Ver 001 版数を001とする  by toho大森
'*　更新履歴　: 2011/02/14 Rev 11.2.14 総売上表示対応 by 神田
'************************************************************************
	cgstrSecondValueNm	= "valTenpo"								'リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtTenpo"									'リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTenpo"								'リスト店舗毎カウント JAVA格納配列名
	call csMoveArray(apstrKigyoData,cgintFirst)						'配列セット(企業)
	call csMoveArray(apstrTenpoData,cgintSecond)					'配列セット(店舗)
	call csMakeSecondArray(apstrTenpoResult,aglngKigyoCnt,0,0,1,2)	'Java配列セット

	call csChgSecondListValue
%>
<!--HTML本文開始-->
<body onload="afInnerHTML();asjGetCookie();
			  csChgSecondListValue(frmKensaku.selTenpoList,0,null,false,true,valTenpo,txtTenpo,cntTenpo);"
	onunload="asWindowChk();">
<form action="crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraPreview">
	<!--検索条件ヘッダ-->
	<table align="center" width="400px" border="1" cellspacing="1" cellpadding="2" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td nowrap width="70px" bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">対象年月度</font>
		</td>
		<td nowrap height="20px" bgcolor="<% = SELL_TABLE_FIELD %>" id="idTaisyo"></td>
		<td nowrap width="100px" align="center" bgcolor="<% = SELL_TABLE_FIELD %>">
			<input type="button" value="入力リセット" style="width: 100%" id="reset1" name="btnReset" 
			onclick="reset();afInnerHTML();asjGetCookie();asWindowChk();csChgSecondListValue(frmKensaku.selTenpoList,0,null,false,true,valTenpo,txtTenpo,cntTenpo);">
		</td>
	</tr>
	<tr>
		<td nowrap width="70px" bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">検索条件</font>
		</td>
		<td nowrap height="20px" bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
			<input type="radio" value="0" name="rdoUriage" checked>純売上
			<input type="radio" value="1" name="rdoUriage">総売上
		</td>
	</tr>

	<!--企業名-->
	<tr height="21px">
		<td nowrap width="70px" bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">企業名(R)</font></td>
		<td nowrap colspan="2" bgcolor="<% = SELL_TABLE_FIELD %>">
			<select size="1" id="KigyoCdList" name="selKigyoList" style="WIDTH:100%" align="left"
			 onchange="csChgSecondListValue(frmKensaku.selTenpoList,this.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo);hidKigyoCd.value=selKigyoList.value;asWindowChk();">
			<%Call csMakeList(apstrKigyoData,0,1,null,false,aglngKigyoCnt)%>	
			</select>
		</td>
	</tr>
	<tr>
		<td nowrap width="70px" bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">店舗名</font>
		</td>
		<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="1">
			<table border="0" cellspacing="0" cellpadding="1">
				<tr>
					<td>
						<select name="selTenpoList" style="width: 200px" multiple size="3">
							<option selected value="0">選択無し</option>
							<%For agintIndex=0 To aglngTenpoCnt-1%>
							<option value="<% = apstrTenpoData(0,agintIndex)%>"><% = apstrTenpoData(1,agintIndex) %></option>
							<%Next%>
						</select>
					</td>
				</tr>
			</table>
		</td>
		<td width="100px" bgcolor="<% = SELL_TABLE_FIELD %>">
			<input type="button" value="店舗検索" style="width:100%" name="btnSearchTenpo" 
			 onclick="asOnClickSearchTenpo(<%=apFcOwnerKigyoCd%>,'<%=agstrKitenbi%>')">
		</td>
	</tr>
	</table>
	<input type="hidden" name="hidKigyoCd"	value="<% = apFcOwnerKigyoCd %>">
	<input type="hidden" name="hidTenpoCnt" value="<% = aglngTenpoCnt %>">
	<input type="hidden" name="hidTenpoData"value="<% = agstrTenpoData %>">
	<input type="hidden" name="hidSysYear"	value="<% = DatePart("yyyy",now) %>">
	<input type="hidden" name="hidGatudo"	value="<% = right(agstrGetudo,2) %>">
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
'*  更新履歴　: 2004/07/01 Ver 001 版数を001とする  by toho大森
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "../gar220/error.asp?errorCd=<% = agintError %>";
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
'*  更新履歴　: 2004/07/01 Ver 001 版数を001とする  by toho大森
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
