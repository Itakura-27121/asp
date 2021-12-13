<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Buffer = TRUE 

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt

'************************************************************************
'*  ファイル名  : crw.asp
'*  機能概要    : 納品明細書のプレビュー画面を表示
'*  備考        :
'*  更新履歴    : 2002/02/12 Ver 001 版数を001とする  by 高松
'*              : 2005/04/25 Ver 002 科目対応  by toho大森
'*              : 2010/04/06 Rev 10.4.6 SVF化対応 by 田坂
'*              : 2011/02/10 Rev 11.2.10 納品明細書レイアウト変更対応 by M.Iiduka
'*              : 2013/11/15 Rev 13.11.15 配送ﾊﾟﾀｰﾝ追加対応 by 酒匂
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************
%>

<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="koshin.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">
<title>納品明細書印刷</title>
<script language="javascript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function ajPrevOn(){
	parent.opener.parent.fraCommand.imgHakko.removeAttribute("disabled");
	parent.opener.parent.fraCommand.imgHakko.src="../images/Hakko.gif";
	parent.opener.parent.fraCommand.imgSaihakko.removeAttribute("disabled");
	parent.opener.parent.fraCommand.imgSaihakko.src="../images/saihakko.gif";}

//Windowを閉じる 
function asCloseWin()
{
    top.window.close();
}
-->
</script>
<%
Dim aglngKigyoCd		'企業CD
Dim aglngTenpoCd		'店舗CD
Dim aglngBumonCd		'部門CD
Dim aglngKamokuCd		'科目CD
Dim aglngHaisouPaternCd	'配送ﾊﾟﾀｰﾝCD

Dim aglngKanriNumber	'管理番号

Dim agstrNohinF			'納品日FROM
Dim agstrNohinT			'納品日TO
Dim aglngShutsuKbn		'出力区分
Dim agintHakkoKbn       '発行区分

Dim agstrWKDate			'WKファイル作成日付・時刻

Dim aglngMeisaiCnt		'ﾃﾞｰﾀ保存件数
Dim agstrMeisaiTbl()	'ﾃﾞｰﾀ格納文字列

Dim agintNendoFlg		'年度ﾌﾗｸﾞ
Dim agintGetudoFlg		'月度ﾌﾗｸﾞ
Dim agstrKessanD		'決算日
Dim agstrKessanM		'決算月
Dim agstrDate_F			'対象期間FROM
Dim agstrDate_T			'対象期間TO

Dim agintIrisuFlg       '入数表示
Dim agintTankaFlg       '単価表示
Dim agintKingakuFlg     '金額表示

Dim agintTankaKbn       '単価計算区分
Dim agstrSimeYM		    '締め年月

Dim agintPage			'改ページ区分 【なし：0  店舗毎：1】
Dim agintSuryo			'数量区分 【数量0件を含む:0  数量0件を含まない:1】

Dim xSQL

call main

Sub Main()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/12 Ver 001 版数を001とする  by 高松
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub

	'帳票作成処理開始ﾒｯｾｰｼﾞ制御関数
	'call csClrRPTSTATUS()
	'帳票作成処理開始ﾒｯｾｰｼﾞ表示
	'call csSetRPTSTATUS()
	
	'変数にセット
	call asDataSet
	
	'レポート表示
	call afOpenRpt
	
end sub
%>

<%
Sub asDataSet()
'************************************************************************
'*  関数名　　: Sub asDataSet() 
'*  版数　　　: 001
'*  機能概要　: 変数に項目の値をセットする
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/12 Ver 001 版数を001とする  by 高松
'*  　　　　　: 2005/04/25 Ver 002 科目対応  by toho大森
'*  　　　　　: 2005/10/18 Rev 5.10.19 客注対応 by 安倍
'*            : 2011/02/10 Rev 11.2.10 納品明細書レイアウト変更対応 by M.Iiduka
'*            : 2013/11/15 Rev 13.11.15 配送ﾊﾟﾀｰﾝ追加対応 by 酒匂
'************************************************************************
	'変数にセット
	
	'企業コード
	aglngKigyoCd = Request("hidKigyoCd")	
				
	'納品日FROM
	agstrNohinF = Request("TaisyoFrom_Year") & "/" & right("00" & Request("TaisyoFrom_Month"),2) & "/" & right("00" & Request("TaisyoFrom_Day"),2)
	'納品日TO
	agstrNohinT = Request("TaisyoTo_Year") & "/" & right("00" & Request("TaisyoTo_Month"),2) & "/" & right("00" & Request("TaisyoTo_Day"),2)
	
	'店舗コード
	aglngTenpoCd = Request("selTenpo")
	
	'部門CD
	aglngBumonCd  = Request("selBumon")
	
	'科目CD
	aglngKamokuCd  = Request("selKamoku")
	
	'管理番号
	aglngKanriNumber = cfSetZero(Request("txtKanriNumber"))
	
	'配送ﾊﾟﾀｰﾝCD
	aglngHaisouPaternCd  = Request("selHaisouPatern")

	'出力区分	
	aglngShutsuKbn = Request("selKbn")				

	'改ページ区分 【なし：0  店舗毎：1 管理番号毎:2】
	agintPage = Request("radPage")

	'数量区分 【数量0件を含む:0  数量0件を含まない:1】
	agintSuryo = Request("radSuryo")

	'入数表示
	agintIrisuFlg = request("chkIrisu")
	if CStr(agintIrisuFlg)="" then
		agintIrisuFlg = 0
	end if
	
	'単価表示
	agintTankaFlg = request("chkTanka")
	if CStr(agintTankaFlg)="" then
		agintTankaFlg = 0
	end if
	
	'単価表示
	agintKingakuFlg = request("chkKingaku")
	if CStr(agintKingakuFlg)="" then
		agintKingakuFlg = 0
	end if

	'WKファイル作成日付・時刻
	agstrWKDate = Request("hidWKDate")
	
	'発行区分
	agintHakkoKbn = Request("hidHakkoKbn")
	
	'決算日
	agstrKessanD = Request("hidKessanD")
	'決算月
	agstrKessanM = Request("hidKessanM")
	'年度ﾌﾗｸﾞ
	agintNendoFlg = Request("hidNendoFlg")
	'月度ﾌﾗｸﾞ
	agintGetudoFlg = Request("hidGetudoFlg")
	
	'締め年月
	agstrSimeYM = Request("hidSimeYM")
	
	'単価計算区分
	agintTankaKbn = Request("hidTankaKbn")
	
	'締め年月対象期間From・To
	if agstrSimeYM = "" then
		agstrDate_F = "0000/00/00"
		agstrDate_T = "0000/00/00"
	else
		call csGetGetudoDate(agstrSimeYM,right("00" & agstrKessanD,2),agintGetudoFlg,agstrDate_F,agstrDate_T)
	end if

End sub
%>

<%
function afOpenRpt()
'************************************************************************
'*  関数名　　: function afOpenRpt() 
'*  版数　　　: 001
'*  機能概要　: レポート表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/12 Ver 001 版数を001とする  by 高松
'*  　　　　　: 2005/04/25 Ver 002 科目対応  by toho大森
'*  　　　　　: 2005/10/18 Rev 5.10.19 客注対応 by 安倍
'*  　　　　　: 2010/04/06 Rev 10.4.6 SVF化対応 by 田坂
'*            : 2011/02/10 Rev 11.2.10 納品明細書レイアウト変更対応 by M.Iiduka
'*            : 2013/11/15 Rev 13.11.15 配送ﾊﾟﾀｰﾝ追加対応 by 酒匂
'************************************************************************
Dim apstrSysDate		'ｼｽﾃﾑ日付
Dim apstrSQL            'ＳＱＬ文
Dim xobjSvf				'帳票エンジン

	'システム日付取得(yyyy/mm/dd)
	apstrSysDate = cfSetDatetime()

'☆☆☆　Satus表示　☆☆☆☆
	apcntStatus=10
	call csSetPGSTATUS_H()
'☆☆☆　Satus表示　☆☆☆☆

	'操作監視履歴(検索開始)
	if PG_KANSHI="ON" then
		call cfSrchWriteLog(true,apstrSysDate)
	end if
	
	if agintHakkoKbn = 0 then '【発行】
		'--*--WKファイル作成日付取得--*--
		agstrWKDate=cfSetDatetime()
	
		'--*--WKファイル作成--*--
		if afWkNohinsyoData(agstrWKDate,aglngKigyoCd,aglngTenpoCd,aglngBumonCd,_
							aglngKamokuCd,aglngKanriNumber,aglngHaisouPaternCd,_
							agstrNohinF,agstrNohinT,_
							aglngShutsuKbn,agintHakkoKbn,0) = false then
			exit function
		end if

'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
		
		'--*--G_振替F・H_発注F　更新--*--
		if afUpdateProc(agstrWKDate,aglngKigyoCd,aglngShutsuKbn) = false then
			exit function
		end if

'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
		
		'--*--SQL文作成--*--
		apstrSql = ""
		apstrSql = apstrSql & "SELECT * "
		apstrSql = apstrSql & ",'" & agintIrisuFlg & "' AS 入数表示フラグ"
		apstrSql = apstrSql & ",'" & agintTankaFlg & "' AS 単価表示フラグ"
		apstrSql = apstrSql & ",'" & agintKingakuFlg & "' AS 金額表示フラグ"
		select case agintPage
		case 1
			'店舗別
			apstrSql = apstrSql & ",RIGHT('0000' + CAST(店舗CD AS varchar), 4) + RIGHT('0000' + CAST(配送部門CD AS varchar), 4) AS 改ページキー " 
		case 2
			'管理番号別
			apstrSql = apstrSql & ",RIGHT('0000' + CAST(店舗CD AS varchar), 4) + RIGHT('0000' + CAST(配送部門CD AS varchar), 4) + RIGHT('0000000000' + CAST(管理番号 AS varchar), 10)AS 改ページキー " 
		case else
			'なし
			apstrSql = apstrSql & ",0 AS 改ページキー " 
		end select
		apstrSql = apstrSql & "FROM SVG_納品明細書 " 
		apstrSql = apstrSql & "WHERE    企業CD = " & aglngKigyoCd & " AND"  
		apstrSql = apstrSql & "         SESSIONID = '" & SESSION.SessionID & "' AND" 
		apstrSql = apstrSql & "         作成日時='" &  agstrWKDate & "' "
		If CLng(agintSuryo) = 1 Then
			apstrSql = apstrSql & " AND 数量 <> 0 "
		End If
		'科目追加
''		apstrSql = apstrSql & "ORDER BY 店舗CD,部門CD,納品日,科目CD"
''		apstrSql = apstrSql & ",管理番号,企業食材CD"
		apstrSql = apstrSql & "ORDER BY 店舗CD,部門CD,納品日,科目CD"
		apstrSql = apstrSql & ",管理番号,発注日,配送ﾊﾟﾀｰﾝCD,企業食材CD"
	else                      '【再発行】
		'--*--WKファイル更新--*--
		if afWkNohinsyoKosin(agstrWKDate,aglngKigyoCd,0,aglngKanriNumber) = false then
			exit function
		end if

'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
		
		'--*--SQL文作成--*--
		apstrSql = ""
		apstrSql = apstrSql & "SELECT * "
		apstrSql = apstrSql & ",'" & agintIrisuFlg & "' AS 入数表示フラグ"
		apstrSql = apstrSql & ",'" & agintTankaFlg & "' AS 単価表示フラグ"
		apstrSql = apstrSql & ",'" & agintKingakuFlg & "' AS 金額表示フラグ"
		select case agintPage
		case 1
			'店舗別
			apstrSql = apstrSql & ",RIGHT('0000' + CAST(店舗CD AS varchar), 4) + RIGHT('0000' + CAST(配送部門CD AS varchar), 4) AS 改ページキー " 
		case 2
			'管理番号別
			apstrSql = apstrSql & ",RIGHT('0000' + CAST(店舗CD AS varchar), 4) + RIGHT('0000' + CAST(配送部門CD AS varchar), 4) + RIGHT('0000000000' + CAST(管理番号 AS varchar), 10)AS 改ページキー " 
		case else
			'なし
			apstrSql = apstrSql & ",0 AS 改ページキー " 
		end select
		apstrSql = apstrSql & "FROM SVG_納品明細書 " 
		apstrSql = apstrSql & "WHERE    企業CD = " & aglngKigyoCd & " AND"  
		apstrSql = apstrSql & "         SESSIONID = '" & SESSION.SessionID & "' AND" 
		apstrSql = apstrSql & "         作成日時 ='" &  agstrWKDate & "' AND" 
		apstrSql = apstrSql & "         選択 = 1 "
		If CLng(agintSuryo) = 1 Then
			apstrSql = apstrSql & " AND 数量 <> 0 "
		End If
		'科目追加
''		apstrSql = apstrSql & "ORDER BY 店舗CD,配送部門CD,部門CD,納品日,科目CD "
''		apstrSql = apstrSql & ",発注日,管理番号,企業食材CD "
		apstrSql = apstrSql & "ORDER BY 店舗CD,部門CD,納品日,科目CD"
		apstrSql = apstrSql & ",管理番号,発注日,配送ﾊﾟﾀｰﾝCD,企業食材CD"
	end if

	select case cfMkArraySearchData(apstrSql,aglngMeisaiCnt,agstrMeisaiTbl,true)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afOpenRpt(crw.asp):" & err.Description & "【SQL】:" & apstrSql, "Error", "ggr040")
		call asErrorHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		call asErrorHTML(1)
		'操作監視履歴(検索終了)
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(true,apstrSysDate)
		end if
		exit function
	case SQL_SUCCESS
	end select

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

'帳票出力
'★★★★ここから★★★★★

	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor

	'レイアウトファイル名
	if CStr(request("radLayout"))="2" then
		xobjSvf.pLayoutFileName = "ggr040_2.xml" '納品明細書 ヘッダー２
	else
		xobjSvf.pLayoutFileName = "ggr040.xml"   '納品明細書 ヘッダー１
	end if

	'データ抽出SQL
	xobjSvf.pSql = apstrSQL
	
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing

	'操作監視履歴(検索終了)
	if PG_KANSHI="ON" then
		call cfSrchWriteEndLog(true,apstrSysDate)
	end if

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

%>
<script language="javascript">
<!--
	ajPrevOn();
//-->
</script>
<%				

	'帳票表示HTMLの生成
	If bRunSuccess Then
		Call SendActiveXHTML_PDF(true, "opener.parent.fraMeisai.asOpenRpt();")
	Else
		Call SendRunReportError()
	End If

	Call CloseAndCleanup()
           
'★★★★ここまで★★★★★
	
end function

%>

<%
Sub asErrorHTML(apintErrorNumber)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: apintErrorNumber:エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/04/24 Ver 001 版数を001とする  by 中本
'************************************************************************

	'HTML作成

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

%>
	<!--<body onload="setTimeout('csClrRPTSTATUS()',3000)">-->
	<body onload="ajPrevOn();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
	<center>
	<%select case apintErrorNumber%>
	<%case SQL_DATA_NONE%>
		<font color="red"><strong>検索データはありませんでした</strong></font>
	<%case 1%>
		<font color="red"><strong>検索データはありませんでした</strong></font>
	<%case else%>	
		<font color="red"><strong>処理がタイムアウトになりました。<br>時間をおいて再度実行してください</strong></font>	
	<%end select%>
	<br>
	<input type="button" value="閉じる" style="HEIGHT: 25px; WIDTH: 80px" 
	id="button1" name="button1" onclick="asCloseWin();">	
	</center></td></tr></table>
		
	</body>
	</html>
<%	
end sub
%>
