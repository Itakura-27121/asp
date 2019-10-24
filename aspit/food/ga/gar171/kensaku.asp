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
'*  ファイル名　	: kensaku.asp
'*  版数　　　　	: 001
'*  機能概要　　	: 検索部表示
'*  備考　　　　	:
'*  更新履歴        : 2010/03/11 Ver 10.3.11 FCｼﾞｰ機能対応(gar510より移行)  by 後藤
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

//店舗検索ウィンドウclose
function afjWinClose(){
	if(window.subWin){
		window.subWin.close();
	}
}
//-->
</script>
</head>

<%
	
'◆ 変数宣言 ◆
Dim apFcOwnerKigyoCd		'FCｵｰﾅｰ企業CD(ﾛｸﾞｲﾝ企業)
Dim aplngTenpoCd			'店舗CD(ﾛｸﾞｲﾝ企業)
	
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
Dim agintKBN				'店舗区分
Dim agstrTenpoDataTbl()		'店舗保存配列
Dim agstrTenpoDataCnt		'店舗保存配列・件数


Dim apstrNendoS_Month		'初期表示範囲開始日(月)
Dim apstrNendoE_Month		'初期表示範囲終了日(月)
Dim apstrNendoS_Day			'初期表示範囲開始日(日)
Dim apstrNendoE_Day			'初期表示範囲終了日(日)

Dim apstrKitenbi		    '基点日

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
'************************************************************************

	'ｾｯｼｮﾝﾁｪｯｸ
	if not cfSessionChk then exit sub
	
	'ログイン情報から企業CD、店舗CDを変数に格納
	apFcOwnerKigyoCd = Session("wk_ComCD")
	aplngTenpoCd = Session("wk_BrcCD")
	'システム日付を取得(yyyy/mm/dd)
	apstrSysDate = Left(cfSetDatetime(),10)
	
	'DB接続
	if Not(cfConnectDatabase) then
		call asErrorHTML(99)
		exit sub
	end if

	'店舗区分を取得
	If (afGetTenpoKbn=False) Then
		Call asErrorHTML
		Exit Sub
	End If
	
	'検索条件の日付ﾃﾞｰﾀ取得
	if (afGetHiduke=false) then
		call asErrorHTML
		exit sub
	end if
	
	'M_店舗を検索し、データを配列に格納
	if Not(afGetTenpoM) then
		call cfCloseDatabase
		exit sub
	end if
	
	'FC企業ﾏｽﾀの取得
	if Not(afGetKigyoM) then
		call cfCloseDatabase
		exit sub
	end if
	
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
'*			  　: 2010/03/11 Rev 10.3.11 店舗検索ｳｨﾝﾄﾞｳの追加　by 後藤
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
<%	if agintKBN = "1" then	%>
<body onload="afInnerHTML(3);frmSearch.hidJokenFlg.value = 3;
      csChgSecondListValue(frmSearch.selTenpoList,0,null,false,true,valTenpo,txtTenpo,cntTenpo)"
       onunload="afjWinClose();">
<%	else%>
<body onload="afInnerHTML(3);frmSearch.hidJokenFlg.value = 3;
      csChgSecondListValue(frmSearch.selTenpoList,0,null,false,true,valTenpo,txtTenpo,cntTenpo)">
<%	end if%>	

	<table width="100%" height="100%">
	<tr valign="center"><td align="center">
	<form action="crw.asp" method="post" name="frmSearch" target="fraPreview" onsubmit="return false">
		<table width="370px" border="1" cellspacing="1" cellpadding="1" bordercolor="<% = SELL_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td WIDTH="90px" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
			<font color="white">ランク選択</font>
		</td>
		<td width="180px" nowrap bgcolor="<% = SELL_TABLE_FIELD %>">
			<select size="1" name="selRankList" style="WIDTH:80px">
				<option value="NOSELECT" selected>選択なし</option>
				<option value="A">A</option>
				<option value="B">B</option>
				<option value="C">C</option>
				<option value="D">D</option>
			</select>
			<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>">
				<input type="button" value="入力リセット" style="WIDTH: 100px" id="reset1" name="btnReset" 
					onclick="reset();afInnerHTML(3);csChgSecondListValue(frmSearch.selTenpoList,0,null,false,true,valTenpo,txtTenpo,cntTenpo)">
			</td>
		</td>
	</tr>

	<tr>
		<td WIDTH="90px" bgcolor="<% = SELL_TABLE_TITLE %>" rowspan="2" nowrap>
			<font color="white">検索条件</font>
		</td>
		
		<td bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2" nowrap>
			<input type="radio" value="1" name="rdoSort" checked>昇順
			<input type="radio" value="2" name="rdoSort">降順
		</td>
	</tr>	
			<!--検索条件-->
		<tr height="23px">
			<td width="180px" bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
				<input type="radio" value="1" name="rdoJyoken" onclick="afInnerHTML(1);frmSearch.hidJokenFlg.value = 1;">年度
				<input type="radio" value="2" name="rdoJyoken" onclick="afInnerHTML(2);frmSearch.hidJokenFlg.value = 2;">月度
				<input type="radio" value="3" name="rdoJyoken" onclick="afInnerHTML(3);frmSearch.hidJokenFlg.value = 3;" checked>日</td></tr>
		<!--対象期間-->
		<tr height="23px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">対象期間</font></td>
			<td noWrap HEIGHT="20px" bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2" id="idTaisyo"></td></tr>
		<!--企業名-->
		<tr height="23px">
			<td nowrap bgcolor="<% = SELL_TABLE_TITLE %>">
				<font color="white">企業名(R)</font></td>
			<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
				<select size="1" id="KigyoCdList" name="selKigyoList" style="WIDTH:100%" align="left"
				 onchange="afChgKigyo();afjWinClose();">
<%
			call csMakeList(apstrKigyoData,0,1,null,false,aglngKigyoCnt)
%>	
				</select></td></tr>
		<tr>
			<td WIDTH="90px" nowrap bgcolor="<% = SELL_TABLE_TITLE %>">
				<font color="white">店舗名</font></td>
			<td bgcolor='<% = SELL_TABLE_FIELD %>' rowspan='2' colspan='2'>
				<table BORDER='0' CELLSPACING='0' CELLPADDING='1'>
				<tr><td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
						<select size="3" id="TenpoCdList" name="selTenpoList" style="WIDTH:200px" align="left" multiple>
						</select></td>
					<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>">
						<input type="button" value="店舗検索" style="width:100px" name="btnSearchTenpo" 
							onclick="afjWinClose();asOpenTenpoSubWinS_multiChk()">
					</td>
				</tr></table>
			</td>
		</tr>
		</table>
			
		<!--★プレビュー画面へ★-->
		<input type="hidden" name="hidSysYear" value="<% = DatePart("yyyy",now) %>">
		<input type="hidden" name="hidSysMonth" value="<% = right("00" & DatePart("m",now),2) %>">
		<input type="hidden" name="hidSysDay" value="<% = DatePart("d",now) %>">
		<input type="hidden" name="hidJokenFlg" value>
		<input type="hidden" name="hidPrevFlg">
		<input type="hidden" name="hidSelectKigyoCd" value=0 >
			
	</form>
	
    </td></tr>
    </table>
    
</body>
</html>

	<%
	call csOpenTenpoSubWinS_multiChk
end sub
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
'*  更新履歴　	: 2010/03/11 Ver 10.3.11 FCｼﾞｰ対応(ｻﾞｰ企業取得)(共通関数化)  by 後藤
'************************************************************************
Dim xIdx 
	
	afGetKigyoM = false	'戻値初期化
	
'	'SQL文作成
'	xSql = "SELECT 0,'選択なし',決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,0 FROM M_企業 WHERE 企業CD=" & apFcOwnerKigyoCd
'	xSql = xSql & " UNION SELECT M_企業.企業CD,M_企業.企業略称,決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,売上初期日付 FROM M_企業"
'	xSql = xSql & " INNER JOIN (SELECT 企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & ") FC_店舗"
'	xSql = xSql & " ON M_企業.企業CD=FC_店舗.企業CD"
'	xSql = xSql & " LEFT JOIN M_企業修正" 
'	xSql = xSql & " ON M_企業.企業CD=M_企業修正.企業CD" 
'	xSql = xSql & " ORDER BY 1" 
'	'検索データの取得
'	apstrKigyoResult = cfMkArraySearchData(xSql,aglngKigyoCnt,apstrKigyoData,false)		
'	select case apstrKigyoResult
'	case SQL_DATA_NONE,SQL_DATA_DEL
'	'データ無し処理
'		call asErrorHTML(10)
'		exit function
'	case SQL_NG
'	'Dbエラー時処理
'		call asErrorHTML(99)
'		call csOutputLogTxt(err.number, "afGetKigyoM(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gar171")
'		exit function
'	case SQL_SUCCESS
'		if aglngKigyoCnt<2 then
'			call asErrorHTML(10)
'			exit function
'		end if	
'	end select

	'企業配列取得
	Select Case cfGetKigyoR(apFcOwnerKigyoCd, apstrKitenbi, 0, aglngKigyoCnt, apstrKigyoData, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetKigyoM(kensaku.asp):" & err.Description, "Error","gar171")
			apintError = SQL_NG
			Exit Function
			
		Case SQL_DATA_NONE,SQL_DATA_DEL
			apintError = 1
			Exit Function
			
	End Select
	
	afGetKigyoM = true

end function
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
'*  更新履歴　: 2010/03/11 Rev 10.3.11 店舗区分の取得処理の関数化 by 後藤
'************************************************************************
	Dim xSql		'SQL文

	afGetTenpoKbn = False

	'店舗ｺｰﾄﾞが本部か店舗か判断
	xSql = ""
	xSql = xSql & "SELECT 店舗区分"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & " WHERE 企業CD = " & apFcOwnerKigyoCd
	xSql = xSql & "   AND 店舗CD = " & aplngTenpoCd
	Select Case cfGetSearchData(xSql,agintKBN,True)
		Case SQL_NG
			'ｴﾗｰ
			Call csOutputLogTxt(err.number,"afGetTenpoKbn(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar170")
			apintError = SQL_NG
			Exit Function
		Case SQL_DATA_NONE
			'検索ﾃﾞｰﾀ無し
			apintError = 2
			Exit Function
		Case SQL_SUCCESS
	End Select

	afGetTenpoKbn = True

End Function
%>

<%
function afGetHiduke()
'************************************************************************
'*  関数名　　　: function afGetHiduke() 
'*  版数　　　　: 001
'*  機能概要　　: 決算日取得
'*  引数　　　	: 無し
'*  戻り値　　	: True : 成功  False : 失敗
'*  備考　　　	: 
'*  更新履歴　	: 2010/03/11 Ver 10.3.11 FCｼﾞｰ対応、afGetKigyoM()より分割  by 後藤
'************************************************************************
	Dim apstrSql				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
    Dim xTemp
    Dim xCol
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	apstrSysDate=left(cfSetDatetime(),10)
	
	'SQL文作成
'	xSql = "SELECT 0,'選択なし',決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,0 FROM M_企業 WHERE 企業CD=" & apFcOwnerKigyoCd
'	xSql = xSql & " UNION SELECT M_企業.企業CD,M_企業.企業略称,決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,売上初期日付 FROM M_企業"
'	xSql = xSql & " INNER JOIN (SELECT 企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & ") FC_店舗"
'	xSql = xSql & " ON M_企業.企業CD=FC_店舗.企業CD"
'	xSql = xSql & " LEFT JOIN M_企業修正" 
'	xSql = xSql & " ON M_企業.企業CD=M_企業修正.企業CD" 
'	xSql = xSql & " ORDER BY 1" 
	apstrSql = "Select 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,売上初期日付,店舗売上初期日付" & _
			   " From M_企業 LEFT JOIN M_企業修正 " & _
	           " ON M_企業.企業CD=M_企業修正.企業CD " & _
	           " Where M_企業.企業CD=" & apFcOwnerKigyoCd

	Select Case cfMkArraySearchData(apstrSql,apintKensu,apstrData,true)
	case SQL_NG
	'ｴﾗｰ
		Call csOutputLogTxt(err.number,"afGetHiduke(kensaku.asp):" & err.Description & "【SQL】" & apstrSql, "Error", "gar171")
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 1
		exit function
	case SQL_SUCCESS
	end select

	'決算日を求める
	'apstrKessanM = cfZeroFmt(apstrKigyoData(2,1),2)	'決算月
	'apstrKessanD = cfZeroFmt(apstrKigyoData(3,1),2)	'決算日
	'agintNendoFlg = cint(apstrKigyoData(4,1))		'年度ﾌﾗｸﾞ
	'agintGetudoFlg = cint(apstrKigyoData(5,1))		'月度ﾌﾗｸﾞ
	apstrKessanM = right("00" & apstrData(0,0),2) '決算月
	apstrKessanD = right("00" & apstrData(1,0),2) '決算日
	agintNendoFlg = apstrData(2,0)	'年度ﾌﾗｸﾞ
	agintGetudoFlg = apstrData(3,0)	'月度ﾌﾗｸﾞ

'	if apstrKigyoData(6,1)="" or isNull(apstrKigyoData(6,1)) then
'		apstrKigyoData(6,1) = 0
'	end if
'	apstrDefDay = Format(DateAdd("d",-1*cint(apstrKigyoData(6,1)),apstrSysDate),"yyyy/mm/dd")
'	'初期表示月度を検索
'	call csGetGetudo(apstrDefDay,apstrKessanD,agintGetudoFlg,apstrDefMonth)
'	'初期表示年度を検索
'	apstrDefYear = cfGetTaisyoNendo(apstrDefMonth,apstrKessanM,apstrKessanD,agintNendoFlg,agintGetudoFlg)
'	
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
	apstrDefDay = Format(DateAdd("d",-1*cint(xTemp),apstrSysDate),"yyyy/mm/dd")
	'初期表示月度を検索
	call csGetGetudo(apstrDefDay,apstrKessanD,agintGetudoFlg,apstrDefMonth)
	'初期表示年度を検索
	apstrDefYear = cfGetTaisyoNendo(apstrDefMonth,apstrKessanM,apstrKessanD,agintNendoFlg,agintGetudoFlg)

	afGetHiduke = true
	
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
'*  更新履歴	: 2010/03/11 Rev 10.3.11 FCｼﾞｰ機能、閉店店舗対応(共通関数化) by 後藤
'************************************************************************
Dim xTo
	
	afGetTenpoM = false		'戻り値初期化
	
'Rev 10.3.11 :UPD-Start
'	'SQL文作成
'	xSql = " SELECT 0,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)"
'	xSql = xSql & ",店舗名称 FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & " AND 店舗区分=0"
'	xSql = xSql & " UNION SELECT 企業CD,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)"
'	xSql = xSql & ",店舗名称 FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & " AND 店舗区分=0"
'	xSql = xSql & " ORDER BY 1,2"
'
	'閉店の基点日
	call csGetGetudoDate(apstrDefMonth,apstrKessanD,agintGetudoFlg,apstrKitenbi,xTo)

'	'検索データの取得
'	apstrTenpoResult = cfMkArraySearchData(xSql,aglngTenpoCnt,apstrTenpoData,false)		
	'店舗配列取得
	apstrTenpoResult = cfGetTenpoR(apFcOwnerKigyoCd, apstrKitenbi, 0, aglngTenpoCnt, apstrTenpoData, True)
	select case apstrTenpoResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(10)
		exit function
	case SQL_NG
	'Dbエラー時処理
		Call csOutputLogTxt(err.number,"afGetTenpo(kensaku.asp):" & err.Description, "Error", "gar171")
		call asErrorHTML(99)
		exit function
	end select
	
'Rev 10.3.11 :UPD-End
	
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
'*  更新履歴	: 2010/03/11 Ver 10.3.11 FCｼﾞｰ機能対応(gar510より移行)  by 後藤
'************************************************************************

	'HTML作成	
%>
<script language="JavaScript">
<!--
function ajSetHTML()
{
	top.location.href = "../gar170/error.asp?errorCd=<% = pErrCd %>";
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

//店舗検索ｻﾌﾞｳｲﾝﾝﾄﾞｳOPEN	
function asOpenTenpoSubWinS_multiChk(){

	var jKigyoCd
	if(frmSearch.hidSelectKigyoCd.value==0){
		jKigyoCd=''
	}else{
		jKigyoCd=frmSearch.hidSelectKigyoCd.value;
	}

	csOpenTenpoSubWinS_multiChk('frmSearch.selTenpoList',<%=apFcOwnerKigyoCd%>,'<%=apstrKitenbi%>',0,<%=right(trim(SESSION("PROCID")),1)%>,jKigyoCd,undefined,12)
}

function afChgKigyo()
{
var xIndex
	//店舗別
	csChgSecondListValue(frmSearch.selTenpoList,frmSearch.selKigyoList.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo)
	xIndex = frmSearch.selKigyoList.selectedIndex;
	if (xIndex!=0){
		frmSearch.hidSelectKigyoCd.value=frmSearch.selKigyoList[xIndex].value;
		//document.frmSearch.btnTenpo.disabled=false;
	}else{
		frmSearch.hidSelectKigyoCd.value=0;
		//document.frmSearch.btnTenpo.disabled=true;
	}
}

//-->
</script>
<%
end sub
%>
