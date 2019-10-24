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
'*  ファイル名　	: kensaku.asp
'*  版数　　　　	: 001
'*  機能概要　　	: 検索部表示
'*  備考　　　　	:
'*  更新履歴　　	: 2004/05/20 Ver 001 版数を001とする  by 山村
'*  更新履歴		: 2009/06/04 Rev 9.6.4 PF2次フェーズ by 片平
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">

<script language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//曜日名表示
function afGetYoubiFrom()
{
	<% csGetDayname "document.frmSearch.TaisyoFrom_Year", _
					"document.frmSearch.TaisyoFrom_Month", _
					"document.frmSearch.TaisyoFrom_Day","YoubiFrom" %>					
	return true;
}

function afGetYoubiTo()
{
	<% csGetDayname "document.frmSearch.TaisyoTo_Year", _
					"document.frmSearch.TaisyoTo_Month", _
					"document.frmSearch.TaisyoTo_Day","YoubiTo" %>				
	return true;
}

//対象期間チェック
function afTaisyoChk()
{
	switch (frmSearch.hidJokenFlg.value){
	//年
	case "1":	
		//対象年(From,To)大小比較チェック
		if (frmSearch.TaisyoFrom_Year.value > frmSearch.TaisyoTo_Year.value){
			alert("範囲指定が誤っています");
			return false;
		}
		break;
	//月	
	case "2":
		if (frmSearch.TaisyoFrom_Year.value + "/" + frmSearch.TaisyoFrom_Month.value > frmSearch.TaisyoTo_Year.value + "/" + frmSearch.TaisyoTo_Month.value) {
			alert("範囲指定が誤っています");
			return false;
		}	
		break;
		
	//日	
	case "3":
		//対象年月日(From,To)妥当チェック
		<% csChkDate "frmSearch.TaisyoFrom_Year", "frmSearch.TaisyoFrom_Month", "frmSearch.TaisyoFrom_Day" %>
		<% csChkDate "frmSearch.TaisyoTo_Year", "frmSearch.TaisyoTo_Month", "frmSearch.TaisyoTo_Day" %>
		//対象年月日(From,To)大小比較チェック
		<% csDatecompare "frmSearch.TaisyoFrom_Year", "frmSearch.TaisyoFrom_Month", "frmSearch.TaisyoFrom_Day", _
						 "frmSearch.TaisyoTo_Year","frmSearch.TaisyoTo_Month","frmSearch.TaisyoTo_Day" %>	
		break;	
	}
	
	//店舗選択ﾁｪｯｸ
	if (frmSearch.selTenpoList.value==''){
		alert("店舗を選択してください")
		return false;}
	
	return true;
}

//2009/06/15:ADD-start by katahira
var subWin
//ｻﾌﾞｳｨﾝﾄﾞｳのｸﾛｰｽﾞ
function asWindowClose()
{
	if (subWin!=null){
		subWin.close();
	}
}
//2009/06/15:ADD-end by katahira

//---- add-start 2009/08/07 By 鈴木
//店舗検索ボタン押下時処理
function asOnClickSearchTenpo(vOwnerKigyoCd, vKitenbi)
{
	asWindowClose();
	var jKigyouCd = frmSearch.selKigyoList.options[frmSearch.selKigyoList.selectedIndex].value
	if (jKigyouCd == 0) {
		jKigyouCd = ''
	}
	csOpenTenpoSubWinS_multiChk('frmSearch.selTenpoList', vOwnerKigyoCd, vKitenbi, 0, 1, jKigyouCd, undefined, 12)
}
//---- add-end   2009/08/07 By 鈴木

//-->
</script>
</head>

<%
	
'◆ 変数宣言 ◆
Dim apFcOwnerKigyoCd		'FCｵｰﾅｰ企業CD(ﾛｸﾞｲﾝ企業)
	
Dim apstrSysDate			'システム日付
Dim apstrDefYear			'システム日付-xTemp日(年)
Dim apstrDefMonth			'システム日付-xTemp日(月)
Dim apstrDefDay				'システム日付-xTemp日(日)
	
Dim apstrKessanM			'決算月
Dim apstrKessanD			'決算日
Dim agintNendoFlg			'年度ﾌﾗｸﾞ
Dim agintGetudoFlg			'月度ﾌﾗｸﾞ
	
Dim apstrKigyoData()		'企業検索結果データ
Dim aglngKigyoCnt			'企業検索データ総数
Dim apstrKigyoResult		'検索結果フラグ
Dim apstrTenpoData()		'店舗検索結果データ
Dim aglngTenpoCnt			'店舗検索データ総数
Dim apstrTenpoResult		'検索結果フラグ


Dim apstrNendoS_Month		'初期表示範囲開始日(月)
Dim apstrNendoE_Month		'初期表示範囲終了日(月)
Dim apstrNendoS_Day			'初期表示範囲開始日(日)
Dim apstrNendoE_Day			'初期表示範囲終了日(日)

'2009/06/15:ADD-start by katahira
Dim agstrGetudo
Dim apstrKitenbi
'2009/06/15:ADD-end by katahira


	'メイン
	call asMain

Sub asMain()
'************************************************************************
'*  関数名　　	: Sub asMain() 
'*  版数　　　	: 001
'*  機能概要　	: メイン処理
'*  引数　　　	: 無し
'*  戻り値　　	: 無し
'*  備考　　　	:
'*  更新履歴　	: 2004/05/18 Ver 001 版数を001とする  by 山村
'*  更新履歴    : 2009/06/04 Rev 9.6.4 PF2次フェーズ by 片平
'************************************************************************

	'ｾｯｼｮﾝﾁｪｯｸ
	if not cfSessionChk then exit sub
	
	'ログイン情報から企業CDを変数に格納
	apFcOwnerKigyoCd = Session("wk_ComCD")
	'システム日付を取得(yyyy/mm/dd)
	apstrSysDate = Left(cfSetDatetime(),10)
	
	'DB接続
	if Not(cfConnectDatabase) then
		call asErrorHTML(99)
		exit sub
	end if
	
	'ﾏｽﾀﾃﾞｰﾀの存在ﾁｪｯｸ
	If Not(afIsExistMstData) Then
		Call cfCloseDatabase
		Exit Sub
	End If
	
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
	
'2009/06/15:ADD-start by katahira	
	call csOpenTenpoSubWinS_multiChk()
'2009/06/15:ADD-end by katahira	
	
	'日付HTMLセット
	call asMakeHTML()

end sub
%>
	
<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　	: asMakeHTML() 
'*  版数　　　	: 001
'*  機能概要　	: HTML作成
'*  引数　　　	: 無し
'*  戻り値　　	: 無し
'*  備考　　　	:
'*  更新履歴　	: 2004/05/18 Ver 001 版数を001とする  by 山村
'************************************************************************

	'日付HTMLセット
	call asMakeMonth()

	cgstrSecondValueNm	= "valTenpo"								'仕入先リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtTenpo"									'仕入先リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTenpo"								'仕入先リスト店舗毎カウント JAVA格納配列名
	call csMoveArray(apstrKigyoData,cgintFirst)						'配列セット(企業)
	call csMoveArray(apstrTenpoData,cgintSecond)					'配列セット(店舗)
	call csMakeSecondArray(apstrTenpoResult,aglngKigyoCnt,0,0,1,2)	'Java配列セット

	call csChgSecondListValue

	'HTML文作成
%>
<body onload="afInnerHTML(3);frmSearch.hidJokenFlg.value = 3;
      csChgSecondListValue(frmSearch.selTenpoList,0,null,false,true,valTenpo,txtTenpo,cntTenpo)" onunload="asWindowClose();">

	<table>
	<tr valign="center"><td align="center">
	<form action="crw.asp" method="post" name="frmSearch" target="fraPreview" onsubmit="return false">
		<table width="370px" border="1" cellspacing="1" cellpadding="1" bordercolor="<% = SELL_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
		<!--検索条件-->
		<tr height="23px">
			<td nowrap width="90px" bgcolor="<% = SELL_TABLE_TITLE %>">
				<font color="white">検索条件</font></td>
			<td colspan="2" width="180px" bgcolor="<% = SELL_TABLE_FIELD %>">
				<input type="radio" value="1" name="rdoJyoken" onclick="afInnerHTML(1);frmSearch.hidJokenFlg.value = 1;">年度
				<input type="radio" value="2" name="rdoJyoken" onclick="afInnerHTML(2);frmSearch.hidJokenFlg.value = 2;">月度
				<input type="radio" value="3" name="rdoJyoken" onclick="afInnerHTML(3);frmSearch.hidJokenFlg.value = 3;" checked>日</td>
			<!--リセットボタン-->
			<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>">
				<input type="button" value="入力リセット" style="WIDTH:80px" id="reset1" name="btnReset" onclick="asWindowClose();reset();afInnerHTML(3);csChgSecondListValue(frmSearch.selTenpoList,0,null,false,true,valTenpo,txtTenpo,cntTenpo);frmSearch.hidJokenFlg.value=3"></td></tr>
		<!--対象期間-->
		<tr height="23px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">対象期間</font></td>
			<td noWrap HEIGHT="20px" bgcolor="<% = SELL_TABLE_FIELD %>" colspan="3" id="idTaisyo"></td></tr>
		<!--企業名-->
		<tr height="23px">
			<td nowrap bgcolor="<% = SELL_TABLE_TITLE %>">
				<font color="white">企業名(R)</font></td>
			<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" colspan="3">
				<select size="1" id="KigyoCdList" name="selKigyoList" style="WIDTH:100%" align="left"
					    onchange="csChgSecondListValue(frmSearch.selTenpoList,this.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo);asWindowClose();">
					<%call csMakeList(apstrKigyoData,0,1,null,false,aglngKigyoCnt)%>	
				</select></td></tr>
		<tr>
			<td nowrap bgcolor="<% = SELL_TABLE_TITLE %>">
				<font color="white">店舗名</font></td>
			<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
				<select size="3" id="TenpoCdList" name="selTenpoList" style="WIDTH:100%" align="left" multiple>
				</select>
			</td>
<%
'2009/06/15:ADD-start by katahira
%>
			<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>">
				<INPUT type="button" value="店舗検索" style="WIDTH: 80px" name="btnSearchTenpo" 
					   onclick="asOnClickSearchTenpo(<%=apFcOwnerKigyoCd%>,'<%=apstrKitenbi%>')">
			</td>
<%
'2009/06/15:ADD-end by katahira
%>		
		</tr>
		</table>
			
		<!--★プレビュー画面へ★-->
		<input type="hidden" name="hidSysYear" value="<% = DatePart("yyyy",now) %>">
		<input type="hidden" name="hidSysMonth" value="<% = right("00" & DatePart("m",now),2) %>">
		<input type="hidden" name="hidSysDay" value="<% = DatePart("d",now) %>">
		<input type="hidden" name="hidJokenFlg" value>
				
	</form>
	
    </td></tr>
    </table>
    
</body>
</html>

	<%
end sub
%>

<%
Function afIsExistMstData()
'************************************************************************
'*  関数名　　	: afIsExistMstData() 
'*  版数　　　	: 001
'*  機能概要　	: 必要なﾏｽﾀﾃﾞｰﾀの存在をﾁｪｯｸする
'*  引数　　　	: 無し
'*  戻り値　　	: True : 成功  False : 失敗
'*  備考　　　	: 
'*  更新履歴　	: 2009/08/07 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xSql 
	Dim xstrDataArray()
	Dim xlngDataCnt
	
	afIsExistMstData = False
	
	'☆売上基本ﾏｽﾀ
	xSql = ""
	xSql = xSql & "SELECT DISTINCT M_店舗.企業CD"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_売上基本"
	xSql = xSql & "    ON M_店舗.企業CD = M_売上基本.企業CD"
	xSql = xSql & " WHERE M_店舗.FCｵｰﾅｰ企業CD = " & apFcOwnerKigyoCd
	Select Case cfMkArraySearchData(xSql, xlngDataCnt, xstrDataArray, False)
		Case SQL_DATA_NONE,SQL_DATA_DEL
			'データ無し処理
			Call asErrorHTML(3)
			Exit Function
		Case SQL_NG
			'Dbエラー時処理
			Call csOutputLogTxt(err.number, "afIsExistMstData(kensaku.asp):" & "【SQL】" & xSql, "Error", "gar450")
			Call asErrorHTML(99)
			Exit Function
	End Select
	
	afIsExistMstData = True
	
End Function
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
'*  更新履歴　	: 2004/05/18 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql 

	
	afGetKigyoM = false	'戻値初期化
	
	'SQL文作成
	xSql = ""
	xSql = xSql & "SELECT 0"
	xSql = xSql & "     , '選択なし'"
	xSql = xSql & "     , 決算月"
	xSql = xSql & "     , 決算日"
	xSql = xSql & "     , 年度ﾌﾗｸﾞ"
	xSql = xSql & "     , 月度ﾌﾗｸﾞ"
	xSql = xSql & "     , 0"
	xSql = xSql & "  FROM M_企業"
	xSql = xSql & " WHERE 企業CD = " & apFcOwnerKigyoCd
	xSql = xSql & " UNION "
	xSql = xSql & "SELECT M_企業.企業CD"
	xSql = xSql & "     , M_企業.企業略称"
	xSql = xSql & "     , 決算月"
	xSql = xSql & "     , 決算日"
	xSql = xSql & "     , 年度ﾌﾗｸﾞ"
	xSql = xSql & "     , 月度ﾌﾗｸﾞ"
	xSql = xSql & "     , 売上初期日付"
	xSql = xSql & "  FROM M_企業"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       (SELECT 企業CD"
	xSql = xSql & "          FROM M_店舗"
	xSql = xSql & "         WHERE FCｵｰﾅｰ企業CD = " & apFcOwnerKigyoCd
	xSql = xSql & "       ) FC_店舗"
	xSql = xSql & "    ON M_企業.企業CD = FC_店舗.企業CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "        M_企業修正" 
	xSql = xSql & "    ON M_企業.企業CD = M_企業修正.企業CD" 
	xSql = xSql & " ORDER BY 1" 

	'検索データの取得
	apstrKigyoResult = cfMkArraySearchData(xSql,aglngKigyoCnt,apstrKigyoData,false)		
	select case apstrKigyoResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(10)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(err.number, "afGetKigyoM(kensaku.asp):" & "【SQL】" & xSql, "Error", "gar450")
		call asErrorHTML(99)
		exit function
	case SQL_SUCCESS
		if aglngKigyoCnt<2 then
			call asErrorHTML(10)
			exit function
		end if	
	end select

	'決算日を求める
	apstrKessanM = cfZeroFmt(apstrKigyoData(2,1),2)	'決算月
	apstrKessanD = cfZeroFmt(apstrKigyoData(3,1),2)	'決算日
	agintNendoFlg = cint(apstrKigyoData(4,1))		'年度ﾌﾗｸﾞ
	agintGetudoFlg = cint(apstrKigyoData(5,1))		'月度ﾌﾗｸﾞ

'2009/06/15:ADD-start by katahira
Dim xTo
	'月度を検索
	call csGetGetudo(apstrSysDate,apstrKessanD,agintGetudoFlg,agstrGetudo)
	'年度を検索
	call csGetGetudoDate(agstrGetudo,apstrKessanD,agintGetudoFlg,apstrKitenbi,xTo)
'2009/06/15:ADD-end by katahira



	if apstrKigyoData(6,1)="" or isNull(apstrKigyoData(6,1)) then
		apstrKigyoData(6,1) = 0
	end if
	apstrDefDay = Format(DateAdd("d",-1*cint(apstrKigyoData(6,1)),apstrSysDate),"yyyy/mm/dd")
	'初期表示月度を検索
	call csGetGetudo(apstrDefDay,apstrKessanD,agintGetudoFlg,apstrDefMonth)
	'初期表示年度を検索
	apstrDefYear = cfGetTaisyoNendo(apstrDefMonth,apstrKessanM,apstrKessanD,agintNendoFlg,agintGetudoFlg)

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
'*  更新履歴	: 2004/05/18 Ver 001 版数を001とする  by 山村
'*  更新履歴    : 2009/06/15 Ver 9.6.15 閉店店舗対応 by 片平
'************************************************************************
Dim xSql	
	
	afGetTenpoM = false		'戻り値初期化

	'SQL文作成
'2009/06/15:UPD-start by katahira
'	xSql = " SELECT 0,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)"
'	xSql = xSql & ",店舗名称 FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & " AND 店舗区分=0"
'	xSql = xSql & " UNION SELECT 企業CD,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)"
'	xSql = xSql & ",店舗名称 FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & " AND 店舗区分=0"
'	xSql = xSql & " ORDER BY 1,2"
	
	'基点日の抽出
	Dim xTemp
	Dim xTempData()
	Dim xstrTempDay
	Dim xstrMonth
	Dim xstrDateF
	Dim xstrDateT
	Dim xstrKitenbi
	'本日月度の最終日取得(決算日より求める)
	xSql = ""
	xSql = xSql & "SELECT 決算日"
	xSql = xSql & "     , 月度ﾌﾗｸﾞ"
	xSql = xSql & "  FROM M_企業"
	xSql = xSql & " WHERE 企業CD = " & apFcOwnerKigyoCd
	Select Case cfMkArraySearchData(xSql, xTemp, xTempData, False)
		Case SQL_NG
			'エラー
			Call csOutputLogTxt(Err.number, "asGetData(list.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gar450")
			Call asErrorHTML(99)
			Exit Function
	End Select
	xstrTempDay = cfSetDatetime
	Call csGetGetudo(xstrTempDay,xTempData(0,0),xTempData(1,0),xstrMonth)	'月度取得
	Call csGetGetudoDate(xstrMonth,xTempData(0,0),xTempData(1,0),xstrDateF,xstrDateT) '月度開始日取得
	xstrKitenbi = xstrDateF
	
	xSql = ""
	xSql = xSql & "SELECT 0"
	xSql = xSql & "     , RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8) + RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4)"
	xSql = xSql & "     , M_店舗.店舗名称"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_店舗詳細"
	xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正"
	xSql = xSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE (CASE WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99'" 
	xSql = xSql & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) " 
	xSql = xSql & "             ELSE '9999/99/99' END) >= '" & xstrKitenbi & "'"
	xSql = xSql & "   AND M_店舗.FCｵｰﾅｰ企業CD = " & apFcOwnerKigyoCd
	xSql = xSql & "   AND 店舗区分 = 0"	
	xSql = xSql & " UNION "
	xSql = xSql & "SELECT M_店舗.企業CD"
	xSql = xSql & "     , RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8) + RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4)"
	xSql = xSql & "     , M_店舗.店舗名称"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_店舗詳細"
	xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正"
	xSql = xSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99'" 
	xSql = xSql & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) " 
	xSql = xSql & "             ELSE '9999/99/99' END) >= '" & xstrKitenbi & "'" 
	xSql = xSql & "   AND M_店舗.FCｵｰﾅｰ企業CD = " & apFcOwnerKigyoCd
	xSql = xSql & "   AND 店舗区分 = 0"

	xSql = xSql & " ORDER BY 1,2"	
'2009/06/15:UPD-end by katahira


	'検索データの取得
	apstrTenpoResult = cfMkArraySearchData(xSql,aglngTenpoCnt,apstrTenpoData,false)		
	select case apstrTenpoResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(10)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(err.number, "afGetTenpoM(kensaku.asp):" & "【SQL】" & xSql, "Error", "gar450")
		call asErrorHTML(99)
		exit function
	end select
	
	afGetTenpoM = true		'戻り値セット
	
end function
%>

<%
Sub asErrorHTML(pErrCd)
'************************************************************************
'*  関数名　　	: asErrorHTML() 
'*  版数　　　	: 001
'*  機能概要　	: DBエラー時のHTML文作成
'*  引数　　　	: 無し
'*  戻り値　　	: 無し
'*  備考　　　	:
'*  更新履歴		: 2004/05/18 Ver 001 版数を001とする  by 山村
'************************************************************************

	'HTML作成	
%>
<script language="JavaScript">
<!--
function ajSetHTML()
{
	top.location.href = "error.asp?errorCd=<% = pErrCd %>";
}
//-->
</script>

<body onload="ajSetHTML();"></body>

</html>

<%	
end sub
%>

<%
Sub asMakeMonth()
'************************************************************************
'*  関数名　　	: asMakeMonth() 
'*  版数　　　	: 001
'*  機能概要　	: 日付HTML文作成
'*  引数　　　	: 無し
'*  戻り値　　	: 無し
'*  備考　　　	:
'*  更新履歴		: 2004/05/18 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xIdx
%>
<script Language="JavaScript">
<!--
function afInnerHTML(apFlg)
{
//apFlg=1･･･年
//apFlg=2･･･月
//apFlg=3･･･日
var xjHTML;
var xjOnChange;

	//対象日FROM
	if (apFlg==3){xjOnChange="onchange='afGetYoubiFrom();afGetYoubiTo();'";}
		
	xjHTML = "<select size='1' name='TaisyoFrom_Year' style='HEIGHT: 20px; WIDTH: 55px' " + xjOnChange + ">";
	if (apFlg==1){
<%		for xIdx = cint(apstrDefYear) - URIAGE_YEARRANGE to cint(apstrDefYear) %>
			xjHTML = xjHTML + "<option value='<% = xIdx %>'><%=xIdx%></option>";
<%		next %>	
		xjHTML = xjHTML + "</select>&nbsp;年度";
	}else{
		if (apFlg==2){		
<%		for xIdx = cint(left(apstrDefMonth,4)) - URIAGE_YEARRANGE to cint(left(apstrDefMonth,4)) %>
			xjHTML = xjHTML + "<option value='<% = xIdx %>'><%=xIdx%></option>";
<%		next %>	
		xjHTML = xjHTML + "</select>&nbsp;年&nbsp;";
		xjHTML = xjHTML + "<select name='TaisyoFrom_Month' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + xjOnChange + ">";

<%			for xIdx = 1 to 12 %>
				xjHTML = xjHTML + "<option value='<% = right("00" & xIdx,2) %>'><%=xIdx%></option>";
<%			next %>			
			xjHTML = xjHTML + "</select>&nbsp;月度";
		}else{
<%			for xIdx = cint(left(apstrSysDate,4)) - URIAGE_YEARRANGE to cint(left(apstrSysDate,4)) %>
				xjHTML = xjHTML + "<option value='<% = xIdx %>'><%=xIdx%></option>";
<%			next %>		
			xjHTML = xjHTML + "</select>&nbsp;年&nbsp;";
			xjHTML = xjHTML + "<select name='TaisyoFrom_Month' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + xjOnChange + ">";
<%			for xIdx = 1 to 12 %>
				xjHTML = xjHTML + "<option value='<% = right("00" & xIdx,2) %>'><%=xIdx%></option>";
<%			next %>
				xjHTML = xjHTML + "</select>&nbsp;月&nbsp;";
				xjHTML = xjHTML + "<select name='TaisyoFrom_Day' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + xjOnChange + ">";
<%			for xIdx = 1 to 31 %>
				xjHTML = xjHTML + "<option value='<% = right("00" & xIdx,2) %>'><%=xIdx%></option>";
<%			next %>
				xjHTML = xjHTML + "</select>&nbsp;日&nbsp;<font id='YoubiFrom'></font>";
		}
	}
	xjHTML = xjHTML + "&nbsp;～　<br>";
	
	//対象日TO
	xjHTML = xjHTML + "<select size='1' name='TaisyoTo_Year' style='HEIGHT: 20px; WIDTH: 55px' " + xjOnChange + ">";

	if (apFlg==1){
<%		for xIdx = cint(apstrDefYear) - URIAGE_YEARRANGE to cint(apstrDefYear) %>
			xjHTML = xjHTML + "<option value='<% = xIdx %>'><%=xIdx%></option>";
<%		next %>	
		xjHTML = xjHTML + "</select>&nbsp;年度";
	}else{
		if (apFlg==2){		
<%		for xIdx = cint(left(apstrDefMonth,4)) - URIAGE_YEARRANGE to cint(left(apstrDefMonth,4)) %>
			xjHTML = xjHTML + "<option value='<% = xIdx %>'><%=xIdx%></option>";
<%		next %>	
		xjHTML = xjHTML + "</select>&nbsp;年&nbsp;";
		xjHTML = xjHTML + "<select name='TaisyoTo_Month' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + xjOnChange + ">";

<%			for xIdx = 1 to 12 %>
				xjHTML = xjHTML + "<option value='<% = right("00" & xIdx,2) %>'><%=xIdx%></option>";
<%			next %>			
			xjHTML = xjHTML + "</select>&nbsp;月度";
		}else{
<%			for xIdx = cint(left(apstrSysDate,4)) - URIAGE_YEARRANGE to cint(left(apstrSysDate,4)) %>
				xjHTML = xjHTML + "<option value='<% = xIdx %>'><%=xIdx%></option>";
<%			next %>		
			xjHTML = xjHTML + "</select>&nbsp;年&nbsp;";
			xjHTML = xjHTML + "<select name='TaisyoTo_Month' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + xjOnChange + ">";
<%			for xIdx = 1 to 12 %>
				xjHTML = xjHTML + "<option value='<% = right("00" & xIdx,2) %>'><%=xIdx%></option>";
<%			next %>
				xjHTML = xjHTML + "</select>&nbsp;月&nbsp;";
				xjHTML = xjHTML + "<select name='TaisyoTo_Day' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + xjOnChange + ">";
<%			for xIdx = 1 to 31 %>
				xjHTML = xjHTML + "<option value='<% = right("00" & xIdx,2) %>'><%=xIdx%></option>";
<%			next %>
				xjHTML = xjHTML + "</select>&nbsp;日&nbsp;<font id='YoubiTo'></font>";
		}
	}
	
	idTaisyo.innerHTML=xjHTML;
	
	if (apFlg==1){
		frmSearch.TaisyoFrom_Year.value=<% = left(apstrDefYear,4) %>;
		frmSearch.TaisyoTo_Year.value=<% = left(apstrDefYear,4) %>;
	}else{
		if (apFlg==2){
			frmSearch.TaisyoFrom_Year.value="<% = left(apstrDefMonth,4) %>";
			frmSearch.TaisyoFrom_Month.value="<% = right(apstrDefMonth,2) %>";
			frmSearch.TaisyoTo_Year.value="<% = left(apstrDefMonth,4) %>";
			frmSearch.TaisyoTo_Month.value="<% = right(apstrDefMonth,2) %>";
		}else{
			frmSearch.TaisyoFrom_Year.value=<% = left(apstrDefDay,4) %>;
			frmSearch.TaisyoFrom_Month.value="<% = mid(apstrDefDay,6,2) %>";
			frmSearch.TaisyoFrom_Day.value="<% = right(apstrDefDay,2) %>";
			frmSearch.TaisyoTo_Year.value=<% = left(apstrDefDay,4) %>;
			frmSearch.TaisyoTo_Month.value="<% = mid(apstrDefDay,6,2) %>";
			frmSearch.TaisyoTo_Day.value="<% = right(apstrDefDay,2) %>";
			afGetYoubiFrom();
			afGetYoubiTo();
		}
	}
}

//-->
</script>
<%
end sub
%>
