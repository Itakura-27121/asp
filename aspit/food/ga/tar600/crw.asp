<%@ Language=VBScript %>
<% option explicit%>
<%
Response.Buffer = TRUE 

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
%>

<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->	
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<%
'************************************************************************
'*  ファイル名　  : crw.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 客層別売上・集客実績の帳票表示
'*  備考　　　　　:
'*  更新履歴　	  : 2005/06/15 Ver 001 版数を001とする  by toho大森
'*  更新履歴　    : 2005/06/22 Ver 002 店舗ログイン対応  by toho大森
'*  更新履歴　　  : 2010/04/14 Rev 10.4.14 閉店店舗、SVF化対応  by 宮本
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">

<script language="javascript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function ajPrevOn(){
	parent.fraCommand.imgKensaku.disabled=false;
	parent.fraCommand.imgKensaku.src="../images/preview.gif";
}

-->
</script>
<%
Dim aglngKigyoCd				'所属企業コード
Dim agstrKigyoKbn				'企業区分
Dim agstrTenpoCd				'店舗CD
Dim agstrTenpoData				'店舗選択ﾃﾞｰﾀ(一次元配列)
Dim apstrAllTenpoData			'全店舗ﾃﾞｰﾀ
Dim agstrDateF					'対象日FROM
Dim agstrDateT					'対象日TO
Dim agstrHeader					'対象日ﾍｯﾀﾞ
Dim agstrMeisaiTenpo			'店舗ｺｰﾄﾞｽﾄｱﾄﾞ用
Dim apstrSessionID				'SESSIONID
Dim apstrSysDate				'作成日時
Dim apstrSysDate_S				'システム日付

call asMain


Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/06/15 Ver 001 版数を001とする  by toho大森
'*  更新履歴　: 2005/06/22 Ver 002 店舗ログイン対応  by toho大森
'************************************************************************
	Dim apintError		'ｴﾗｰｺｰﾄﾞ
	Dim apintIndex		'ﾙｰﾌﾟｶｳﾝﾀ

	'ｾｯｼｮﾝﾁｪｯｸ
	if not cfSessionChk then exit sub
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_H()
	apcntStatus = 10
'☆☆☆　Satus表示　☆☆☆☆

	'DB接続
	if Not(cfConnectDatabase) then
		call asErrorHTML(SQL_NG)
		exit sub
	end if

	'企業CD
	aglngKigyoCd = Request("hidKigyoCd")
	apstrSessionID = Session.SessionID
	'作成日時ｾｯﾄ
	apstrSysDate = cfSetDatetime()
	apstrSysDate_S = Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	
	'企業区分
	agstrKigyoKbn       = Trim(CStr(Session("wk_ComType")))
	'店舗CD
	agstrTenpoCd		= Trim(CStr(Session("wk_BrcCD")))

	'操作監視履歴(検索開始)
	if PG_KANSHI="ON" then
		call cfSrchWriteLog(false,apstrSysDate_S)
	end if

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	for apintIndex = 1 to 2
		Select Case apintIndex
		'日付ﾃﾞｰﾀｹﾞｯﾄ
		Case 1
			apintError = afGetHiduke
		'ｽﾄｱﾄﾞ作成・ﾚﾎﾟｰﾄ表示
		Case 2
			apintError = afOpenRpt
		End Select
		
		if apintError <> SQL_SUCCESS then
			call asErrorHTML(apintError)
			Exit Sub
		end if	
	next

end sub
%>

<%
Function afGetHiduke
'************************************************************************
'*  関数名　　: Function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 対象日付・累積日付ｹﾞｯﾄ
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2005/06/15 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim apstrKessanD			'決算日
	Dim apstrKessanM			'決算月
	Dim apstrHikaku 			'累計対象日
	Dim apintYear 				'年
	Dim apintMonth 				'月
	Dim xSql
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
	Dim apintNendoFlg
	Dim apintGetudoFlg
	Dim apintF	
	Dim apintT	
	
	xSql = "select 月度ﾌﾗｸﾞ,年度ﾌﾗｸﾞ from M_企業 where 企業CD = " & aglngKigyoCd
	
	Select Case cfMkArraySearchData(xSql,apintKensu,apstrData,false)
	case SQL_NG          'ｴﾗｰ
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE   '検索ﾃﾞｰﾀ無し
		agintError = 1
		exit function
	end select
	
	apintNendoFlg  = apstrData(1,0)
	apintGetudoFlg = apstrData(0,0)
		
	apintYear  = Request("TaisyoYear")
	apintMonth = right("00" & Request("TaisyoMonth"),2)

	'決算月・決算日を抽出
	apstrKessanD = Request("hidKessanD")
	apstrKessanM = Request("hidKessanM")

	apstrHikaku = apintyear & "/" & apintMonth

	call csGetGetudoDate(apstrHikaku,apstrKessanD,apintGetudoFlg,agstrDateF,agstrDateT)
	
	'ﾍｯﾀﾞ
	agstrHeader = apintYear & " 年 " & _
				  apintMonth & " 月度" 

	agstrHeader = agstrHeader & _
			  "　　" & _
			  left(agstrDateF,4) & "年" & _
			  mid(agstrDateF,6,2) & "月" & _
			  right("00" & agstrDateF,2) & "日" & _
			  " ～ " & _
			  left(agstrDateT,4) & "年" & _
			  mid(agstrDateT,6,2) & "月" & _
			  right(agstrDateT,2) & "日"

	afGetHiduke = SQL_SUCCESS

end Function
%>

<%
function afOpenRpt()
'************************************************************************
'*  関数名　　: function afOpenRpt() 
'*  版数　　　: 001
'*  機能概要　: ﾚﾎﾟｰﾄ表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/06/15 Ver 001 版数を001とする  by toho大森
'*  更新履歴　: 2005/06/22 Ver 002 店舗ログイン対応  by toho大森
'*  更新履歴　: 2010/04/14 Rev 10.4.14 閉店店舗、SVF化対応  by 宮本
'************************************************************************
'Dim apstrSysDate			'ｼｽﾃﾑ日付
Dim apintGoukeiFLG			'合計ﾌﾗｸﾞ
Dim apintTenpoCnt			'店舗ｶｳﾝﾄ
Dim apintTenpoData          '店舗選択ﾃﾞｰﾀ(ｶﾝﾏ区切り)
Dim apintLen				'レングス
Dim apstrTenpo				'店舗ＣＤ格納領域
Dim apintIdx				'添字
Dim xIdx					'添字
Dim xIdx2					'添字
Dim xSql					'SQL
Dim xCnt
Dim apstrKyakuData()		'ﾃﾞｰﾀ
Dim aglngKyakuCnt
Dim apstrKyakuCD

Dim xobjSvf		'帳票エンジン

	apintTenpoData	= replace(Request("selTenpo")," ","")
	agstrTenpoData  = split(cstr(apintTenpoData),",",-1,1)

	if apintTenpoData="" then
		redim agstrTenpoData(0)
		agstrTenpoData(0)=Request("hidTenpoData")
		apintTenpoData=Request("hidTenpoData")
	end if

	agstrMeisaiTenpo = ""
	for apintIdx = 0 to ubound(agstrTenpoData)
		agstrMeisaiTenpo = agstrMeisaiTenpo & right("0000" & agstrTenpoData(apintIdx),4)
	next

	'「選択無し」が選択されたときのみ合計を表示する
	if agstrTenpoData(0) = "0" then
		apintGoukeiFLG = 1
		apintTenpoCnt = Request("hidTenpoCnt")
		agstrMeisaiTenpo = Request("hidTenpoData")
		
		'店舗選択無しの場合、全店舗分のCSV文字列を取得する
		If Not cfGetTenpoCSV(aglngKigyoCd, Session("LogonId"), 0, Right(Session("PROCID"),1), apstrAllTenpoData, True, True, "", false) Then
			Call csOutputLogTxt(err.number, "afOpenRpt(crw.asp):店舗CSV取得ｴﾗｰ", "Error", Session("PROCID"))
			Call asErrorHTML(SQL_NG)
			Exit function
		End If
	else
		apintGoukeiFLG = 0
		apintTenpoCnt = clng(ubound(agstrTenpoData)) + 1
	end if

	'作成日時ｾｯﾄ
'	apstrSysDate = cfSetDatetime()
	
	'終了年月日
	if agstrDateT >= apstrSysDate then
		agstrDateT = apstrSysDate
	end if

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next

	'客層マスタからデータを抽出
	xSql = "SELECT TOP 9 客層CD FROM M_客層 "
	xSql = xSql & "WHERE 企業CD = " & aglngKigyoCd & " "
	xSql = xSql & "ORDER BY 企業CD,客層CD"
	
	'検索データの取得
	select case cfMkArraySearchData(xSql,aglngKyakuCnt,apstrKyakuData,false)	
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(SQL_NG)
		exit function
	end select
	
	xSql = "INSERT INTO SVA_客層別売上集客実績表 ("
	xSql = xSql & "SESSIONID,作成日時,企業CD,店舗CD,店舗名称,売上月,期間,売上日, "
	for xIdx = 1 to aglngKyakuCnt	'マスタ登録件数分ループ
		xSql = xSql & "客層CD"   & xIdx & ", "
		xSql = xSql & "客層名称" & xIdx & ", "
		xSql = xSql & "組数" & xIdx & ", "
		xSql = xSql & "客数" & xIdx & ", "
		xSql = xSql & "金額" & xIdx & ", "
	next
	xSql = xSql & "客層CD0,客層名称0,組数0,客数0,金額0) "		'その他分は無条件に出力

	xSql = xSql & "SELECT DISTINCT '" & apstrSessionID & "','" & apstrSysDate & "',"
	xSql = xSql & "客層.企業CD,客層.店舗CD,店舗名称, "
	xSql = xSql & "'" & Request("TaisyoYear") & "/" & right("00" & Request("TaisyoMonth"),2) & "', "
	xSql = xSql & "'" & agstrHeader & "', "
	xSql = xSql & "客層.売上日, "
	for xIdx = 1 to aglngKyakuCnt	'マスタ登録件数分ループ
		xSql = xSql & "層" & xIdx & ".客層CD,"
'		xSql = xSql & "ISNULL(層" & xIdx2 & ".客層名称,'客層" & xIdx2 & "'),"
		xSql = xSql & "層" & xIdx & ".客層名称,"
		xSql = xSql & "層" & xIdx & ".組数,"
		xSql = xSql & "層" & xIdx & ".客数,"
		xSql = xSql & "層" & xIdx & ".金額,"
	next
	xSql = xSql & "層0.客層CD,層0.客層名称,層0.組数,層0.客数,層0.金額 "	'その他分は無条件に出力
	xSql = xSql & "FROM A_日別客層F 客層 "

	apstrKyakuCD = ""
	if clng(aglngKyakuCnt) > 0 then
		for xIdx = 0 to ubound(apstrKyakuData,2)	'マスタ登録件数分ループ
			xIdx2 = xIdx + 1
			xSql = xSql & "LEFT JOIN ( "
			xSql = xSql & "  SELECT A.企業CD,A.店舗CD,A.売上日,A.客層CD, "
			xSql = xSql & "         A.組数,A.客数,A.金額,M.客層名称 "
			xSql = xSql & "  FROM A_日別客層F A "
			xSql = xSql & "    LEFT JOIN M_客層 M "
			xSql = xSql & "      ON  A.企業CD = M.企業CD "
			xSql = xSql & "      AND A.客層CD = M.客層CD "
			xSql = xSql & "  WHERE A.客層CD=" & apstrKyakuData(0,xIdx) & ") AS 層" & xIdx2 & " "
			xSql = xSql & "ON  客層.企業CD = 層" & xIdx2 & ".企業CD "
			xSql = xSql & "AND 客層.店舗CD = 層" & xIdx2 & ".店舗CD "
			xSql = xSql & "AND 客層.売上日 = 層" & xIdx2 & ".売上日 "
			apstrKyakuCD = apstrKyakuCD & apstrKyakuData(0,xIdx) & ","
		next
		'カンマのカット
		apstrKyakuCD = left(apstrKyakuCD,len(apstrKyakuCD) - 1)
	end if

	xSql = xSql & "LEFT JOIN ( "
	xSql = xSql & "  SELECT 企業CD,店舗CD,売上日,0 AS 客層CD, "
	xSql = xSql & "         SUM(組数) AS 組数,SUM(客数) AS 客数,SUM(金額) AS 金額, "
	xSql = xSql & "         '客層その他' AS 客層名称 "
	xSql = xSql & "  FROM A_日別客層F "
	if clng(aglngKyakuCnt) > 0 then
		xSql = xSql & "  WHERE 客層CD NOT IN (" & apstrKyakuCD & ") "
	end if
	xSql = xSql & "  GROUP BY 企業CD,店舗CD,売上日) AS 層0 "
	xSql = xSql & "ON  客層.企業CD = 層0.企業CD "
	xSql = xSql & "AND 客層.店舗CD = 層0.店舗CD "
	xSql = xSql & "AND 客層.売上日 = 層0.売上日 "

	xSql = xSql & "LEFT JOIN M_企業 企業 "
	xSql = xSql & "  ON  客層.企業CD = 企業.企業CD "
	xSql = xSql & "LEFT JOIN M_店舗 店舗 "
	xSql = xSql & "  ON  客層.企業CD = 店舗.企業CD "
	xSql = xSql & "  AND 客層.店舗CD = 店舗.店舗CD "

	xSql = xSql & "WHERE 客層.企業CD = " & aglngKigyoCd & " "
	if apintTenpoData <> "" and apintTenpoData <> "0" then
		'店舗選択時
		xSql = xSql & "AND   客層.店舗CD IN (" & apintTenpoData & ") "
	else
		'店舗選択なし時
		xSql = xSql & "AND   客層.店舗CD IN (" & apstrAllTenpoData & ") "
	end if
	xSql = xSql & "AND   客層.売上日 >= '" & agstrDateF & "' "
	xSql = xSql & "AND   客層.売上日 <= '" & agstrDateT & "' " 
	if clng(aglngKyakuCnt) > 0 then
		xSql = xSql & "AND   客層.客層CD=" & apstrKyakuData(0,0) & " "	'メイン参照は一番目のCDとする
	end if
	xSql = xSql & "ORDER BY 客層.企業CD,客層.店舗CD,客層.売上日"
    
	objConn.execute xSql,xCnt
	if err<>0 then
		Call csOutputLogTxt(err.number, "afOpenRpt(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tar600")
		call asErrorHTML(SQL_NG)
		exit Function
	end if
	if xCnt=0 then
		call asErrorHTML(SQL_DATA_NONE)
		exit Function
	end if

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	'---*---*---総合計---*---*---
	if  apintGoukeiFLG = 1 then
		xSql = "INSERT INTO SVA_客層別売上集客実績表 ("
		xSql = xSql & "SESSIONID,作成日時,企業CD,店舗CD,店舗名称,売上月,期間,売上日, "
		for xIdx = 1 to aglngKyakuCnt	'マスタ登録件数分ループ
			xSql = xSql & "客層CD"   & xIdx & ", "
			xSql = xSql & "客層名称" & xIdx & ", "
			xSql = xSql & "組数" & xIdx & ", "
			xSql = xSql & "客数" & xIdx & ", "
			xSql = xSql & "金額" & xIdx & ", "
		next
		xSql = xSql & "客層CD0,客層名称0,組数0,客数0,金額0) "		'その他分は無条件に出力

'		xSql = xSql & "SELECT '" & apstrSessionID & "','" & apstrSysDate & "',"
'		xSql = xSql & "客層.企業CD,99999,'総合計', "
'		xSql = xSql & "'" & Request("TaisyoYear") & "/" & right("00" & Request("TaisyoMonth"),2) & "', "
'		xSql = xSql & "'" & agstrHeader & "', "
'		xSql = xSql & "客層.売上日, "
'		for xIdx = 1 to aglngKyakuCnt	'マスタ登録件数分ループ
'			xSql = xSql & "層" & xIdx & ".客層CD,"
''			xSql = xSql & "ISNULL(層" & xIdx2 & ".客層名称,'客層" & xIdx2 & "'),"
'			xSql = xSql & "層" & xIdx & ".客層名称,"
'			xSql = xSql & "SUM(層" & xIdx & ".組数),"
'			xSql = xSql & "SUM(層" & xIdx & ".客数),"
'			xSql = xSql & "SUM(層" & xIdx & ".金額),"
'		next
'		xSql = xSql & "層0.客層CD,層0.客層名称,SUM(層0.組数),SUM(層0.客数),SUM(層0.金額) "	'その他分は無条件に出力
'		xSql = xSql & "FROM A_日別客層F 客層 "

'		apstrKyakuCD = ""
'		if clng(aglngKyakuCnt) > 0 then
'			for xIdx = 0 to ubound(apstrKyakuData,2)	'マスタ登録件数分ループ
'				xIdx2 = xIdx + 1
'				xSql = xSql & "LEFT JOIN ( "
'				xSql = xSql & "  SELECT A.企業CD,A.店舗CD,A.売上日,A.客層CD, "
'				xSql = xSql & "         A.組数,A.客数,A.金額,M.客層名称 "
'				xSql = xSql & "  FROM A_日別客層F A "
'				xSql = xSql & "    LEFT JOIN M_客層 M "
'				xSql = xSql & "      ON  A.企業CD = M.企業CD "
'				xSql = xSql & "      AND A.客層CD = M.客層CD "
'				xSql = xSql & "  WHERE A.客層CD=" & apstrKyakuData(0,xIdx) & ") AS 層" & xIdx2 & " "
'				xSql = xSql & "ON  客層.企業CD = 層" & xIdx2 & ".企業CD "
'				xSql = xSql & "AND 客層.店舗CD = 層" & xIdx2 & ".店舗CD "
'				xSql = xSql & "AND 客層.売上日 = 層" & xIdx2 & ".売上日 "
'				apstrKyakuCD = apstrKyakuCD & apstrKyakuData(0,xIdx) & ","
'			next
			'カンマのカット
'			apstrKyakuCD = left(apstrKyakuCD,len(apstrKyakuCD) - 1)
'		end if

'		xSql = xSql & "LEFT JOIN ( "
'		xSql = xSql & "  SELECT 企業CD,店舗CD,売上日,0 AS 客層CD, "
'		xSql = xSql & "         SUM(組数) AS 組数,SUM(客数) AS 客数,SUM(金額) AS 金額, "
'		xSql = xSql & "         '客層その他' AS 客層名称 "
'		xSql = xSql & "  FROM A_日別客層F "
'		if clng(aglngKyakuCnt) > 0 then
'			xSql = xSql & "  WHERE 客層CD NOT IN (" & apstrKyakuCD & ") "
'		end if
'		xSql = xSql & "  GROUP BY 企業CD,店舗CD,売上日) AS 層0 "
'		xSql = xSql & "ON  客層.企業CD = 層0.企業CD "
'		xSql = xSql & "AND 客層.店舗CD = 層0.店舗CD "
'		xSql = xSql & "AND 客層.売上日 = 層0.売上日 "

'		xSql = xSql & "LEFT JOIN M_企業 企業 "
'		xSql = xSql & "  ON  客層.企業CD = 企業.企業CD "

'		xSql = xSql & "WHERE 客層.企業CD = " & aglngKigyoCd & " "
'		xSql = xSql & "AND   客層.売上日 >= '" & agstrDateF & "' "
'		xSql = xSql & "AND   客層.売上日 <= '" & agstrDateT & "' " 
'		if clng(aglngKyakuCnt) > 0 then
'			xSql = xSql & "AND   客層.客層CD=" & apstrKyakuData(0,0) & " "	'メイン参照は一番目のCDとする
'		end if
'		xSql = xSql & "GROUP BY 客層.企業CD,客層.売上日,"
'		for xIdx = 1 to aglngKyakuCnt	'マスタ登録件数分ループ
'			xSql = xSql & "層" & xIdx & ".客層CD,"
'			xSql = xSql & "層" & xIdx & ".客層名称,"
'		next
'		xSql = xSql & "層0.客層CD,層0.客層名称 "		'その他分は無条件に出力

		xSql = xSql & "SELECT DISTINCT '" & apstrSessionID & "','" & apstrSysDate & "',"
		xSql = xSql & "客層99.企業CD,99999,'総合計', "
		xSql = xSql & "'" & Request("TaisyoYear") & "/" & right("00" & Request("TaisyoMonth"),2) & "', "
		xSql = xSql & "'" & agstrHeader & "', "
		xSql = xSql & "客層99.売上日, "
		for xIdx = 1 to aglngKyakuCnt	'マスタ登録件数分ループ
			xSql = xSql & "客層" & xIdx & ".客層CD,"
'			xSql = xSql & "ISNULL(層" & xIdx2 & ".客層名称,'客層" & xIdx2 & "'),"
			xSql = xSql & "客層" & xIdx & ".客層名称,"
			xSql = xSql & "客層" & xIdx & ".組数,"
			xSql = xSql & "客層" & xIdx & ".客数,"
			xSql = xSql & "客層" & xIdx & ".金額,"
		next
		xSql = xSql & "客層0.客層CD,客層0.客層名称,客層0.組数,客層0.客数,客層0.金額 "	'その他分は無条件に出力
		xSql = xSql & "FROM A_日別客層F 客層99 "

		apstrKyakuCD = ""
		if clng(aglngKyakuCnt) > 0 then
			for xIdx = 0 to ubound(apstrKyakuData,2)	'マスタ登録件数分ループ
				xIdx2 = xIdx + 1
				xSql = xSql & "LEFT JOIN ( "
				xSql = xSql & "  SELECT 客層.企業CD,客層.売上日, "
				xSql = xSql & "			層" & xIdx2 & ".客層CD, "
				xSql = xSql & "			層" & xIdx2 & ".客層名称, "
				xSql = xSql & "			SUM(層" & xIdx2 & ".組数) AS 組数, "
				xSql = xSql & "			SUM(層" & xIdx2 & ".客数) AS 客数, "
				xSql = xSql & "			SUM(層" & xIdx2 & ".金額) AS 金額 "
				xSql = xSql & "	 FROM A_日別客層F 客層 "
				xSql = xSql & "		LEFT JOIN ( "
				xSql = xSql & "		  SELECT A.企業CD,A.店舗CD,A.売上日,A.客層CD, "
				xSql = xSql & "			        A.組数,A.客数,A.金額,M.客層名称 "
				xSql = xSql & "		  FROM A_日別客層F A "
				xSql = xSql & "		    LEFT JOIN M_客層 M "
				xSql = xSql & "		      ON  A.企業CD = M.企業CD "
				xSql = xSql & "			  AND A.客層CD = M.客層CD "
				xSql = xSql & "		  WHERE A.客層CD=" & apstrKyakuData(0,xIdx) & ") AS 層" & xIdx2 & " "
				xSql = xSql & "		ON  客層.企業CD = 層" & xIdx2 & ".企業CD "
				xSql = xSql & "		AND 客層.店舗CD = 層" & xIdx2 & ".店舗CD "
				xSql = xSql & "		AND 客層.売上日 = 層" & xIdx2 & ".売上日 "
				xSql = xSql & "	WHERE 客層.企業CD = " & aglngKigyoCd & " "
				xSql = xSql & "	AND   客層.売上日 >= '" & agstrDateF & "' "
				xSql = xSql & "	AND   客層.売上日 <= '" & agstrDateT & "' " 
				xSql = xSql & "	AND   客層.客層CD=" & apstrKyakuData(0,0) & " "	'メイン参照は一番目のCDとする
				xSql = xSql & "	AND   層" & xIdx2 & ".客層CD IS NOT NULL "
				xSql = xSql & "	GROUP BY 客層.企業CD,客層.売上日,"
				xSql = xSql & "	層" & xIdx2 & ".客層CD,"
				xSql = xSql & "	層" & xIdx2 & ".客層名称"
				xSql = xSql & "	)客層" & xIdx2
				xSql = xSql & "	ON 客層99.企業CD = 客層" & xIdx2 & ".企業CD "
				xSql = xSql & "	AND 客層99.売上日 = 客層" & xIdx2 & ".売上日 "
				apstrKyakuCD = apstrKyakuCD & apstrKyakuData(0,xIdx) & ","
			next
			'カンマのカット
			apstrKyakuCD = left(apstrKyakuCD,len(apstrKyakuCD) - 1)
		end if

		xSql = xSql & "LEFT JOIN ( "
		xSql = xSql & "  SELECT 客層.企業CD,客層.売上日, "
		xSql = xSql & "			層0.客層CD, "
		xSql = xSql & "			層0.客層名称, "
		xSql = xSql & "			'総合計' AS 総合計, "
		xSql = xSql & "			SUM(層0.組数) AS 組数, "
		xSql = xSql & "			SUM(層0.客数) AS 客数, "
		xSql = xSql & "			SUM(層0.金額) AS 金額 "
		xSql = xSql & "	 FROM A_日別客層F 客層 "
		xSql = xSql & "		LEFT JOIN ( "
		xSql = xSql & "		 SELECT 企業CD,店舗CD,売上日,0 AS 客層CD, "
		xSql = xSql & "			    SUM(組数) AS 組数,SUM(客数) AS 客数,SUM(金額) AS 金額, "
		xSql = xSql & "				'客層その他' AS 客層名称 "
		xSql = xSql & "		  FROM A_日別客層F "
		if clng(aglngKyakuCnt) > 0 then
			xSql = xSql & "		  WHERE 客層CD NOT IN (" & apstrKyakuCD & ") "
		end if
		xSql = xSql & "		  GROUP BY 企業CD,店舗CD,売上日) AS 層0 "
		xSql = xSql & "		ON  客層.企業CD = 層0.企業CD "
		xSql = xSql & "		AND 客層.店舗CD = 層0.店舗CD "
		xSql = xSql & "		AND 客層.売上日 = 層0.売上日 "
		xSql = xSql & "	WHERE 客層.企業CD = " & aglngKigyoCd & " "
		xSql = xSql & "	AND   客層.売上日 >= '" & agstrDateF & "' "
		xSql = xSql & "	AND   客層.売上日 <= '" & agstrDateT & "' " 
		if clng(aglngKyakuCnt) > 0 then
			xSql = xSql & "	AND   客層.客層CD=" & apstrKyakuData(0,0) & " "	'メイン参照は一番目のCDとする
		end if
		xSql = xSql & "	GROUP BY 客層.企業CD,客層.売上日,"
		xSql = xSql & "	層0.客層CD,"
		xSql = xSql & "	層0.客層名称"
		xSql = xSql & "	)客層0 "
		xSql = xSql & "	ON 客層99.企業CD = 客層0.企業CD "
		xSql = xSql & "	AND 客層99.売上日 = 客層0.売上日 "

		xSql = xSql & "LEFT JOIN M_企業 企業 "
		xSql = xSql & "  ON  客層99.企業CD = 企業.企業CD "

		xSql = xSql & "WHERE 客層99.企業CD = " & aglngKigyoCd & " "
		xSql = xSql & "	AND   客層99.売上日 >= '" & agstrDateF & "' "
		xSql = xSql & "	AND   客層99.売上日 <= '" & agstrDateT & "' " 
		if clng(aglngKyakuCnt) > 0 then
			xSql = xSql & "	AND   客層99.客層CD=" & apstrKyakuData(0,0) & " "	'メイン参照は一番目のCDとする
		end if
		xSql = xSql & "ORDER BY 客層99.企業CD,客層99.売上日"

		objConn.execute xSql,xCnt
		if err<>0 then
			Call csOutputLogTxt(err.number, "afOpenRpt(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tar600")
			call asErrorHTML(SQL_NG)
			exit Function
		end if
		if xCnt=0 then
			call asErrorHTML(SQL_DATA_NONE)
			exit Function
		end if

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	end if
	
	if xCnt=0 then
		call asErrorHTML(SQL_DATA_NONE)
		exit Function
	end if

	'企業CDL、企業名称L更新処理
	If Not cfGetRptDispConfKigyo(aglngKigyoCd, agstrTenpoCd, agstrKigyoKbn, False) Then
			'エラー
			Call csOutputLogTxt(err.number, "afOpenRpt(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error","tar600")
			call asErrorHTML(SQL_NG)
			Exit Function
	end if

	'ワークからデータを抽出
	xSql = "SELECT * FROM SVA_客層別売上集客実績表 "
	xSql = xSql & "WHERE SESSIONID = '" & apstrSessionID & "' "
	xSql = xSql & "AND 作成日時 = '" & apstrSysDate & "' "
	xSql = xSql & "ORDER BY 企業CD,店舗CD,売上日"

	'ｱｸﾃｨﾌﾞﾚﾎﾟｰﾄ作成
	'★★★★ここから★★★★★
'	Set rptServer = server.CreateObject(AR2_COMMON & ".RptServer")

	'デバッグ用のログを出力します。
'	rptServer.Debugging = false
'	rptServer.RPXName = ("gar600.rpx")
'	rptServer.SQL=xSql
'	rptServer.CommandTime = RPT_TIMEOUT
'	rptServer.ConnectString = DB_CONNECTSTRING_ARPT
'	rptServer.RptPath = RPT_OUTPUT_PATH
'	rptServer.RpxPath = RPX_PATH
	'ﾊﾟﾗﾒｰﾀ指定(ﾍﾟｰｼﾞ・日付・時間・指定日・日付指定・出力区分)
'	rptServer.PagePtn = Request("hidPage")
'	rptServer.DatePtn = Request("hidDate")
'	rptServer.TimePtn = Request("hidTime")
	'WebサーバーにRDFファイルを保存し、ファイル名を取得します。
'	fname = rptServer.SaveToRDFFile()

	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "gar600.xml"
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing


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

'	If  fname<>""  Then ' 成功
		'操作監視履歴(検索終了)
'		if PG_KANSHI="ON" then
'			call cfSrchWriteEndLog(false,apstrSysDate)
'		end if
'		call cfCloseDatabase

		'ActiveX Controlのコードを作成します。
'		Call SendActiveXHTML(false,"parent.fraCommand.afPreview();")
			
'	Else '<!-- rptServer.RunReport() 失敗 -->
'		Call SendRunReportError()
'	End If
			
'	Set rptServer = Nothing

	'帳票表示HTMLの生成
	If bRunSuccess Then
		'操作監視履歴(検索終了)
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(false,apstrSysDate)
		end if
		
		Call SendActiveXHTML_PDF(False, "parent.fraCommand.afPreview();")
	Else
		Call SendRunReportError()
	End If

	Call CloseAndCleanup()

	'★★★★ここまで★★★★★

	afOpenRpt = SQL_SUCCESS

end function
%>

<%
Function cfGetRptDispConfKigyo(vKigyoCd, vTenpoCd, vUserKbn, vFlgConnectDB)
'*******************************************************************************************************************
'*  関数名　　: Sub cfGetRptDispConfKigyo()
'*  版数　　　: 001
'*  機能概要　: 帳票表示設定を取得し、企業L・Rを更新する
'*  引数　　　: vKigyoCd            : 企業CD
'*			  : vTenpoCd            : 店舗CD
'*			  : vUserKbn            : 利用者区分
'*			  : vFlgConnectDB       : DB接続ﾌﾗｸﾞ(True:接続する、接続しない)
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2010/03/16 Rev 10.3.16 新規作成 by 宮本
'*******************************************************************************************************************
	Dim xSql
	Dim xSql2
	Dim xCnt
	Dim xDataCnt
	Dim xDataTbl()
	Dim xblnZeeTenpo
	Dim xblnZarTenpo
	Dim xNull
	Dim xKigyoL_NM
	Dim xKigyoR_NM
	Dim xTableName1
	Dim xTableName2
	Dim xItemKigyoL_CD	
	Dim xItemKigyoL_NM	
	Dim xItemKigyoR_Disp	

	cfGetRptDispConfKigyo = False
	
On Error Resume Next
	xTableName1 = "WK_TBL"
	xTableName2 = "WK_TBL2"
	xNull = "NULL"
	'ﾃﾞﾌｫﾙﾄ値をｾｯﾄ
	xblnZeeTenpo = False
	xblnZarTenpo = False
	xItemKigyoL_CD  = "WK_企業_L.企業CD"
	xItemKigyoL_NM  = "WK_企業_L.企業略称"
	xKigyoL_NM = "WK_企業_L.企業略称"
	xItemKigyoR_Disp = xNull
	
	'SQL作成
	xSql = ""
	xSql = xSql & "SELECT 表示ﾌﾗｸﾞL"
	xSql = xSql & "     , 表示名称区分L"
	xSql = xSql & "  FROM (SELECT M_帳票表示設定.*"
	xSql = xSql & "          FROM M_帳票表示設定 WITH(NOLOCK)"
	xSql = xSql & "         WHERE EXISTS"
	xSql = xSql & "               (SELECT *"
	xSql = xSql & "                  FROM M_帳票表示設定 WK_TBL WITH(NOLOCK) "
	xSql = xSql & "                 WHERE M_帳票表示設定.企業CD     = WK_TBL.企業CD"
	xSql = xSql & "                   AND (   WK_TBL.店舗CD = " & vTenpoCd
	xSql = xSql & "                        OR WK_TBL.店舗CD = 0"
	xSql = xSql & "                       )"
	xSql = xSql & "                HAVING M_帳票表示設定.店舗CD = MAX(WK_TBL.店舗CD)"
	xSql = xSql & "               )"
	xSql = xSql & "       ) M_帳票表示設定"
	xSql = xSql & " WHERE 企業CD = " & vKigyoCd
	xSql = xSql & "   AND (   店舗CD = 0"
	xSql = xSql & "        OR 店舗CD = " & vTenpoCd
	xSql = xSql & "       )"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xDataCnt, xDataTbl, vFlgConnectDB)
		Case SQL_NG
			Exit Function
		Case SQL_SUCCESS
			If (xItemKigyoL_CD <> xNull) Then
				If (CInt(Trim(xDataTbl(0, 0))) = 0) Then
					xItemKigyoL_CD = xNull
					xItemKigyoL_NM = xNull
				Else
					If Trim(xDataTbl(1, 0)) = "0" Then
						xItemKigyoL_NM = "WK_企業_L.企業名称"
						xKigyoL_NM = "WK_企業_L.企業名称"
					End If
				End If
			End If
	End Select
		
	'結合SQLの作成
	xSql = ""
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_店舗 WK_店舗"
	xSql = xSql & "    ON " & xTableName1 & ".企業CD = WK_店舗.企業CD"
	'              左側表示企業情報の取得JOIN
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業 WK_企業_L"
	If vUserKbn <> "4" Then
		xSql = xSql & "    ON WK_店舗.企業CD = WK_企業_L.企業CD"
	Else
		'店舗ﾕｰｻﾞの場合
		If xblnZeeTenpo Then
			xSql = xSql & "    ON CASE WHEN WK_店舗.真FC区分 = 0"
			xSql = xSql & "            THEN WK_店舗.企業CD"
			xSql = xSql & "            ELSE WK_店舗.FCｵｰﾅｰ企業CD"
			xSql = xSql & "        END = WK_企業_L.企業CD"
		Else
			xSql = xSql & "    ON WK_店舗.企業CD = WK_企業_L.企業CD"
		End If
	End If
	
	xSql = xSql & "   Where " & xTableName1 & ".SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & "   and " & xTableName1 & ".作成日時  = '" & apstrSysDate & "'"
	xSql = xSql & "   group by 	 SESSIONID, 作成日時 "

	xSql2 = ""	
	xSql2 = xSql2 & "UPDATE SVA_客層別売上集客実績表 set "
	xSql2 = xSql2 & " 企業CDL=WK_企業CDL"
	xSql2 = xSql2 & ",企業名称L=WK_企業名称L"
		
	xSql2 = xSql2 & " FROM ("
	xSql2 = xSql2 & " select SESSIONID,作成日時,WK_TBL.企業CD"
	xSql2 = xSql2 & "," & xItemKigyoL_CD & " WK_企業CDL"

	xSql2 = xSql2 & "," & xItemKigyoL_NM & " WK_企業名称L"
	xSql2 = xSql2 & " from SVA_客層別売上集客実績表 " & xTableName1 & " "
	xSql2 = xSql2 & xSql
		
	xSql2 = xSql2 & " 	," & xTableName1 & ".企業CD "
	xSql2 = xSql2 & " 	,WK_企業_L.企業CD " 
	if xItemKigyoL_NM <> xNull then
		xSql2 = xSql2 & " 	," & xKigyoL_NM
	end if
		
	xSql2 = xSql2 & ") " & xTableName2 & " "

	xSql2 = xSql2 & " WHERE " & xTableName2 & ".SESSIONID=SVA_客層別売上集客実績表.SESSIONID"
	xSql2 = xSql2 & "   and " & xTableName2 & ".作成日時= SVA_客層別売上集客実績表.作成日時"
	xSql2 = xSql2 & "   and " & xTableName2 & ".企業CD=SVA_客層別売上集客実績表.企業CD"
	xSql2 = xSql2 & "   and SVA_客層別売上集客実績表.SESSIONID = '" & apstrSessionID & "'"
	xSql2 = xSql2 & "   and SVA_客層別売上集客実績表.作成日時  = '" & apstrSysDate & "'"
		
	objConn.execute xSql2,xCnt
					
	if err<>0 then
		call csOutputLogTxt(err.number, "cfGetRptDispConfKigyo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tar600")
		call asErrorHTML(SQL_NG)
		exit function
	end if
	
	'正常終了
	cfGetRptDispConfKigyo = True
End Function
%>

<%
Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: apintError(IN):SQL_DATA_NONE･･･ﾃﾞｰﾀ無し・SQL_NG･･･ﾃﾞｰﾀﾍﾞｰｽｴﾗｰ
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/06/15 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim apstrMsg  'エラーメッセージ
	
	'エラー分別
	select case apintError
	case SQL_DATA_NONE
		'操作監視履歴(検索終了)
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(false,apstrSysDate)
		end if
		apstrMsg = "検索データはありませんでした"
	case else
		apstrMsg = "処理がタイムアウトになりました。<br>時間をおいて再度実行してください"
	end select
	
	call cfCloseDatabase
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆
	
	'HTML作成
%>
	<body onload="ajPrevOn();">
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red" size="4"><strong><% = apstrMsg%><strong></font>
	</td></tr>
	</table>
	</center>

	</body>
	</html>
	
<%
end sub
%>

