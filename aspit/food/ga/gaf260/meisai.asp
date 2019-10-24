<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%=SELL_STYLESHEET%>">
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();

//-->
</script>

</head>

<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　    : 2001/10/30 Ver 001 版数を001とする  by 高松
'*				  : 2008/03/04 Rev 8.3.4 値引予算対応  by 大庭
'************************************************************************
Dim agvalDataTbl()		        'データ保存配列
Dim agvalMeisaiTbl()  	        'データ保存配列(明細)
Dim agvalHirituTbl()	        'データ保存配列(比率)
Dim agvalSyukusaiTbl()	        'データ保存配列(祝祭日)
Dim agvalDataCnt		        '検索結果データ件数
Dim agvalMeisaiCnt		        '検索結果データ件数(明細)
Dim agvalHirituCnt		        '検索結果データ件数(比率)
Dim agvalSyukusaiCnt	        '検索結果データ件数(祝祭日)
Dim agstrDate_F			    	'対象期間FROM
Dim agstrDate_T			    	'対象期間TO
Dim agcurNengetuYosan           '年月予算
Dim aglngKigyoCd				'企業ｺｰﾄﾞ
Dim aglngTenpoCd				'店舗ｺｰﾄﾞ
Dim agstrNendo                  '年度

Dim apstrKessanM				'決算月
Dim apstrKessanD				'決算日
Dim agintNendoFlg				'年度ﾌﾗｸﾞ
Dim agintGetudoFlg				'月度ﾌﾗｸﾞ
 
	'メイン
	call asMain

sub asMain()
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	call cfChgNumToStr
	call cfChgStrToNum
	call cfFormatNumber
	call cfFmtPoint
	
	'企業CD
	aglngKigyoCd = Request("hidKigyoCd")
	
	select case Request("hidPhase")
	case "1"
	'初期表示処理
		call asGetInitData                      '初期処理
		if not afGetYosan then exit sub         '前年予算・当年予算取得
		if not afGetJisseki then exit sub       '前年実績取得
		call asGetData                          'データ作成
		if not afGetSyukusai then exit sub      '祝祭日取得
		if not afGetNengetuYosan then exit sub  '年月予算取得
		if not afGetHiritu then exit sub        '曜日別売上比率取得
		call asHTML
	case else
	'登録・更新処理
		if afDataTouroku = true then
			call asDisplayMsg("2")
		end if
	end select

End sub

%>
<%
Sub asGetInitData()
'************************************************************************
'*  関数名　　: asGetInitData() 
'*  版数　　　: 001
'*  機能概要　: 初期処理
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/10/30 Ver 1.0.0 版数を001とする  by 高松
'*			　: 2008/03/04 Rev 8.3.4 値引予算対応  by 大庭
'************************************************************************	
	Dim apstrDate      '日
	Dim apintIdx       '添字
	Dim xSql
	Dim xResult
	Dim xTemp()
	Dim xCnt
	'店舗コード
	if Request("hidintKBN") = 0 and Request("hidKessanM")<>"" then
		aglngTenpoCd = Request("hidTenpoCd")
	else
		aglngTenpoCd = Request("selTenpo")
	end if
	
	if Request("hidKessanM")<>"" then
		apstrKessanM=Request("hidKessanM")
		apstrKessanD=Request("hidKessanD")
		agintNendoFlg=Request("hidNendoFlg")
		agintGetudoFlg=Request("hidGetudoFlg")
	else
		'SQL文作成
		xSql = "SELECT 企業CD,企業略称,決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業"
		xSql = xSql & " WHERE 企業CD=" & aglngKigyoCd

		'検索データの取得
		xResult = cfMkArraySearchData(xSql,xCnt,xTemp,true)		
		select case xResult
		case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
			call asErrorHTML(10)
			exit sub
		case SQL_NG
		'Dbエラー時処理
			call asErrorHTML(99)
			call csOutputLogTxt(err.number, "asGetInitData(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","gaf260")
			exit sub
		case SQL_SUCCESS
		end select

		'決算日を求める
		apstrKessanM = cfZeroFmt(xTemp(2,0),2)	'決算月
		apstrKessanD = cfZeroFmt(xTemp(3,0),2)	'決算日
		agintNendoFlg = cint(xTemp(4,0))		'年度ﾌﾗｸﾞ
		agintGetudoFlg = cint(xTemp(5,0))		'月度ﾌﾗｸﾞ
	end if
	
	'---*---*---明細テーブル作成---*---*---
	Erase agvalMeisaiTbl
	
	call csGetGetudoDate(Request("selYear") & "/" & right("00" & Request("selMonth"),2),right("00" & apstrKessanD,2),agintGetudoFlg,agstrDate_F,agstrDate_T)
	
	'年度を検索
	agstrNendo = cfGetNendo(Request("selYear") & "/" & right("00" & Request("selMonth"),2),right("00" & apstrKessanM,2),agintNendoFlg)
	
	apstrDate = agstrDate_F
	agvalMeisaiCnt = 0
	
	do
		if apstrDate > agstrDate_T or  agvalMeisaiCnt = 31 then
			exit do
		end if
		
		Redim Preserve agvalMeisaiTbl(11,agvalMeisaiCnt)
		
		'前年日
		agvalMeisaiTbl(0,agvalMeisaiCnt) = Format(DateAdd("yyyy",-1,apstrDate),"yyyy/mm/dd")
		'当年日
		agvalMeisaiTbl(1,agvalMeisaiCnt) = apstrDate
		'曜日
		agvalMeisaiTbl(2,agvalMeisaiCnt) = Format(apstrDate,"aaa")
		'前年予算
		agvalMeisaiTbl(3,agvalMeisaiCnt) = "0"
		'前年実績
		agvalMeisaiTbl(4,agvalMeisaiCnt) = "0"
		'前年達成率
		agvalMeisaiTbl(5,agvalMeisaiCnt) = "0.00"
		'当年予算
		agvalMeisaiTbl(6,agvalMeisaiCnt) = "0"
		'前年予算比
		agvalMeisaiTbl(7,agvalMeisaiCnt) = "0.00"
		'構成比
		agvalMeisaiTbl(8,agvalMeisaiCnt) = "0.00"
		'当年割引予算
		agvalMeisaiTbl(9,agvalMeisaiCnt) = "0"		
		'前年割引予算
		agvalMeisaiTbl(10,agvalMeisaiCnt) = "0"		
		'前年割引予算比
		agvalMeisaiTbl(11,agvalMeisaiCnt) = "0.00"		
		
		apstrDate = Format(DateAdd("d",1,apstrDate),"yyyy/mm/dd")
		agvalMeisaiCnt = agvalMeisaiCnt + 1
	loop
	
	'---*---*---合計エリアのクリア---*---*---
	Redim Preserve agvalMeisaiTbl(11,agvalMeisaiCnt)
	'月
	agvalMeisaiTbl(0,agvalMeisaiCnt) = "合計"
	agvalMeisaiTbl(1,agvalMeisaiCnt) = "合計"
	'曜日
	agvalMeisaiTbl(2,agvalMeisaiCnt) = "曜日"
	'前年予算
	agvalMeisaiTbl(3,agvalMeisaiCnt) = 0
	'前年実績
	agvalMeisaiTbl(4,agvalMeisaiCnt) = 0
	'前年達成率
	agvalMeisaiTbl(5,agvalMeisaiCnt) = "0.00"
	'当年予算
	agvalMeisaiTbl(6,agvalMeisaiCnt) = 0
	'前年予算比
	agvalMeisaiTbl(7,agvalMeisaiCnt) = "0.00"
	'合計・構成比
	agvalMeisaiTbl(8,agvalMeisaiCnt) = "　"
	'割引予算
	agvalMeisaiTbl(9,agvalMeisaiCnt) = 0	
	'前年割引予算
	agvalMeisaiTbl(10,agvalMeisaiCnt) = 0		
	'前年割引予算比
	agvalMeisaiTbl(11,agvalMeisaiCnt) = "0.00"	
	
end Sub
%>

<%
function afGetYosan()
'************************************************************************
'*  関数名　　: afGetYosan() 
'*  版数　　　: 001
'*  機能概要　: 明細データの取得（A_日別売上予算F）
'*  引数　　　: 無し
'*  戻り値　　: SQL_SUCCESS:データ取得,SQL_DATA_NONE:データ無し,SQL_NG:エラー
'*  備考　　　:
'*  更新履歴　: 2001/10/30 Ver 1.0.0 版数を001とする  by 高松
'*			　: 2008/03/04 Rev 8.3.4 値引予算対応  by 大庭
'************************************************************************
	Dim apintIdx       '添字
	Dim apintIdy       '添字
	Dim apstrSQL       'ＳＱＬ文
	
	afGetYosan = false
	
	on error resume next 
	
	'--*---*---ファイル検索--*---*---
	'SQL文作成
	if Request("rdoJyoken") = "1" then
		apstrSQL = "SELECT 売上日,金額,値引金額 "
	else
		apstrSQL = "SELECT 売上日,客数 "
	end if
	apstrSQL = apstrSQL & "FROM A_日別売上予算F "
	apstrSQL = apstrSQL & "WHERE 企業CD = " & aglngKigyoCd
	apstrSQL = apstrSQL & " AND 店舗CD = " & aglngTenpoCd 
	apstrSQL = apstrSQL & " AND ((売上日 >= '" & Dateadd("yyyy",-1,agstrDate_F) & "'"
	apstrSQL = apstrSQL & " AND 売上日 <= '" & Dateadd("yyyy",-1,agstrDate_T) & "')"
	apstrSQL = apstrSQL & " OR (売上日 >= '" & agstrDate_F & "'"
	apstrSQL = apstrSQL & " AND 売上日 <= '" & agstrDate_T & "'))"
		
	'データ取得
	afGetYosan = cfMkArraySearchData(apstrSQL,agvalDataCnt,agvalDataTbl,true)
	
	'--*---*---ＷＫ領域へデータ格納--*---*---
	select case afGetYosan
	case SQL_SUCCESS
		for apintIdx = 0 to agvalDataCnt - 1 step 1
			for apintIdy = 0 to agvalMeisaiCnt - 1 step 1
				if agvalDataTbl(0,apintIdx) = agvalMeisaiTbl(0,apintIdy) then
					'前年予算
					agvalMeisaiTbl(3,apintIdy) = agvalDataTbl(1,apintIdx)
					'前年予算合計
					agvalMeisaiTbl(3,agvalMeisaiCnt) = cCur(agvalMeisaiTbl(3,agvalMeisaiCnt)) + cCur(agvalDataTbl(1,apintIdx))
					if Request("hidProcId") = "GAF264" and Request("rdoJyoken") = 1 then
						'値引金額
						agvalMeisaiTbl(10,apintIdy) = agvalDataTbl(2,apintIdx)
						'値引金額合計
						agvalMeisaiTbl(10,agvalMeisaiCnt) = ccur(agvalMeisaiTbl(10,agvalMeisaiCnt)) + ccur(agvalDataTbl(2,apintIdx))
					end if				
				
				end if
				if agvalDataTbl(0,apintIdx) = agvalMeisaiTbl(1,apintIdy) then
					'当年予算
					agvalMeisaiTbl(6,apintIdy) = cCur(agvalDataTbl(1,apintIdx))
					'当年予算合計
					agvalMeisaiTbl(6,agvalMeisaiCnt) = cCur(agvalMeisaiTbl(6,agvalMeisaiCnt)) + cCur(agvalDataTbl(1,apintIdx))
				
					if Request("hidProcId") = "GAF264" and Request("rdoJyoken") = 1 then
						'値引金額
						agvalMeisaiTbl(9,apintIdy) = agvalDataTbl(2,apintIdx)
						'値引金額合計
						agvalMeisaiTbl(9,agvalMeisaiCnt) = ccur(agvalMeisaiTbl(9,agvalMeisaiCnt)) + ccur(agvalDataTbl(2,apintIdx))
					end if
				end if
			next
		next
	case SQL_NG
		call csOutputLogTxt(err.number, "afGetYosan(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","gaf260")
		call asDisplayMsg(99)
		exit function
	end select
	
	afGetYosan = true
	
end function
%>

<%
function afGetJisseki()
'************************************************************************
'*  関数名　　: afGetJisseki() 
'*  版数　　　: 001
'*  機能概要　: 明細データの取得（A_日別売上F）
'*  引数　　　: 無し
'*  戻り値　　: SQL_SUCCESS:データ取得,SQL_DATA_NONE:データ無し,SQL_NG:エラー
'*  備考　　　:
'*  更新履歴　: 2001/10/30 Ver 1.0.0 版数を001とする  by 高松
'************************************************************************
	Dim apintIdx       '添字
	Dim apintIdy       '添字
	Dim apstrSQL       'ＳＱＬ文
	
	afGetJisseki = false
	
	'--*---*---ファイル検索--*---*---
	'SQL文作成
	if Request("rdoJyoken") = "1" then
		apstrSQL = "SELECT 売上日,純売上 "
	else
		apstrSQL = "SELECT 売上日,客数 "
	end if
	apstrSQL = apstrSQL & "FROM A_日別売上F "
	apstrSQL = apstrSQL & "WHERE 企業CD = " & aglngKigyoCd
	apstrSQL = apstrSQL & " AND 店舗CD = " & aglngTenpoCd 
	apstrSQL = apstrSQL & " AND 売上日 >= '" & Dateadd("yyyy",-1,agstrDate_F) & "'"
	apstrSQL = apstrSQL & " AND 売上日 <= '" & Dateadd("yyyy",-1,agstrDate_T) & "'"
	
	'データ取得
	afGetJisseki = cfMkArraySearchData(apstrSQL,agvalDataCnt,agvalDataTbl,true)
	
	'--*---*---ＷＫ領域へデータ格納--*---*---
	select case afGetJisseki
	case SQL_SUCCESS
		for apintIdx = 0 to agvalDataCnt - 1 step 1
			for apintIdy = 0 to agvalMeisaiCnt - 1 step 1
				if agvalDataTbl(0,apintIdx) = agvalMeisaiTbl(0,apintIdy) then
					'前年実績
					agvalMeisaiTbl(4,apintIdy) = agvalDataTbl(1,apintIdx)
					'前年達成率
					if cCur(agvalMeisaiTbl(3,apintIdy)) <> 0 then
						'agvalMeisaiTbl(5,apintIdy) = Round(cCur(agvalDataTbl(1,apintIdx)) / cCur(agvalMeisaiTbl(3,apintIdy)) * 100,2)
						agvalMeisaiTbl(5,apintIdy) = formatnumber(cCur(agvalDataTbl(1,apintIdx)) / cCur(agvalMeisaiTbl(3,apintIdy)) * 100,2,0,0,0)
					end if
					'前年実績合計
					agvalMeisaiTbl(4,agvalMeisaiCnt) = cCur(agvalMeisaiTbl(4,agvalMeisaiCnt)) + cCur(agvalDataTbl(1,apintIdx))
					exit for
				end if
			next
		next

	case SQL_NG
		call csOutputLogTxt(err.number, "afGetJisseki(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","gaf260")
		call asDisplayMsg(99)
		exit function		
	end select
	
	afGetJisseki = true
	
end function
%>

<%
Sub asGetData()
'************************************************************************
'*  関数名　　: asGetData() 
'*  版数　　　: 001
'*  機能概要　: 明細データの取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/30 Ver 1.0.0 版数を001とする  by 高松
'*			　: 2008/03/04 Rev 8.3.4 値引予算対応  by 大庭
'************************************************************************
	Dim apintIdx       '添字
	
	for apintIdx = 0 to agvalMeisaiCnt step 1
		
		'前年達成率
		if cCur(agvalMeisaiTbl(3,apintIdx)) <> 0 then
			'agvalMeisaiTbl(5,apintIdx) = Round(cCur(agvalMeisaiTbl(4,apintIdx)) / cCur(agvalMeisaiTbl(3,apintIdx)) * 100,2) 
			agvalMeisaiTbl(5,apintIdx) = formatnumber(cCur(agvalMeisaiTbl(4,apintIdx)) / cCur(agvalMeisaiTbl(3,apintIdx)) * 100,2,-1,0,0) 
		end if
		'前年予算比
		if cCur(agvalMeisaiTbl(3,apintIdx)) <> 0 then
			'agvalMeisaiTbl(7,apintIdx) = Round(cCur(agvalMeisaiTbl(6,apintIdx)) / cCur(agvalMeisaiTbl(3,apintIdx)) * 100,2) 
			agvalMeisaiTbl(7,apintIdx) = formatnumber(cCur(agvalMeisaiTbl(6,apintIdx)) / cCur(agvalMeisaiTbl(3,apintIdx)) * 100,2,-1,0,0)
		end if
		'構成比
		if cCur(agvalMeisaiTbl(6,agvalMeisaiCnt)) <> 0 then
			'agvalMeisaiTbl(8,apintIdx) = Round(cCur(agvalMeisaiTbl(6,apintIdx)) / cCur(agvalMeisaiTbl(6,agvalMeisaiCnt)) * 100, 2) 
			agvalMeisaiTbl(8,apintIdx) = formatnumber(cCur(agvalMeisaiTbl(6,apintIdx)) / cCur(agvalMeisaiTbl(6,agvalMeisaiCnt)) * 100, 2,-1,0,0) 
		end if
		'前年予算
		if Request("rdoJyoken") = "1" then
			if cCur(len(agvalMeisaiTbl(3,apintIdx))) - 3 > 0 then
				agvalMeisaiTbl(3,apintIdx) = left(cCur(agvalMeisaiTbl(3,apintIdx)),cCur(len(agvalMeisaiTbl(3,apintIdx))) - 3)
			else
				agvalMeisaiTbl(3,apintIdx) = 0
			end if
		else
			agvalMeisaiTbl(3,apintIdx) = agvalMeisaiTbl(3,apintIdx)
		end if
		if agvalMeisaiTbl(3,apintIdx) = "-" then
			agvalMeisaiTbl(3,apintIdx) = 0
		end if 
			
		'前年実績
		if Request("rdoJyoken") = "1" then
			if cCur(len(agvalMeisaiTbl(4,apintIdx))) - 3 > 0 then
				agvalMeisaiTbl(4,apintIdx) = left(cCur(agvalMeisaiTbl(4,apintIdx)),cCur(len(agvalMeisaiTbl(4,apintIdx))) - 3)
			else
				agvalMeisaiTbl(4,apintIdx) = 0
			end if
		else
			agvalMeisaiTbl(4,apintIdx) = agvalMeisaiTbl(4,apintIdx)
		end if
		if agvalMeisaiTbl(4,apintIdx) = "-" then
			agvalMeisaiTbl(4,apintIdx) = 0
		end if
		'当年予算
		if Request("rdoJyoken") = "1" then
			if cCur(len(agvalMeisaiTbl(6,apintIdx))) - 3 > 0 then
				agvalMeisaiTbl(6,apintIdx) = left(cCur(agvalMeisaiTbl(6,apintIdx)),cCur(len(agvalMeisaiTbl(6,apintIdx))) - 3)
			else
				agvalMeisaiTbl(6,apintIdx) = 0
			end if
		else
			agvalMeisaiTbl(6,apintIdx) = agvalMeisaiTbl(6,apintIdx)
		end if
		
	
		if Request("hidProcId") = "GAF264" and Request("rdoJyoken") = "1" then
			'前年値引予算比
			if ccur(agvalMeisaiTbl(10,apintIdx)) <> 0 then
				'agvalMeisaiTbl(11,apintIdx) = Round(ccur(agvalMeisaiTbl(9,apintIdx)) / ccur(agvalMeisaiTbl(10,apintIdx))*100,2)
				agvalMeisaiTbl(11,apintIdx) = FormatNumber(ccur(agvalMeisaiTbl(9,apintIdx)) / ccur(agvalMeisaiTbl(10,apintIdx))*100,2,-1,0,0)
			end if
			'当年値引予算
			agvalMeisaiTbl(9,apintIdx) = FormatNumber(ccur(agvalMeisaiTbl(9,apintIdx))/1000,0,,,0)
			'前年値引予算
			agvalMeisaiTbl(10,apintIdx) = FormatNumber(ccur(agvalMeisaiTbl(10,apintIdx))/1000,0,,,0)			
		end if
		
	next
	
	'合計・構成比
	agvalMeisaiTbl(8,agvalMeisaiCnt) = "　"

end Sub
%>

<%
function afGetSyukusai()
'************************************************************************
'*  関数名　　: afGetSyukusai() 
'*  版数　　　: 001
'*  機能概要　: 明細データの取得（M_祝祭日F）
'*  引数　　　: 無し
'*  戻り値　　: SQL_SUCCESS:データ取得,SQL_DATA_NONE:データ無し,SQL_NG:エラー
'*  備考　　　:
'*  更新履歴　: 2001/10/30 Ver 1.0.0 版数を001とする  by 高松
'************************************************************************
	Dim apintIdx       '添字
	Dim apstrSQL       'ＳＱＬ文
	
	afGetSyukusai = false
	
	'--*---*---ファイル検索--*---*---
	'SQL文作成
	apstrSQL = "SELECT 年月日 "
	apstrSQL = apstrSQL & "FROM M_祝祭日 "
	apstrSQL = apstrSQL & "WHERE 年月日 >= '" & agstrDate_F & "'"
	apstrSQL = apstrSQL & " AND 年月日 <= '" & agstrDate_T & "'"
	
	'データ取得
	afGetSyukusai = cfMkArraySearchData(apstrSQL,agvalDataCnt,agvalDataTbl,true)
	
	'--*---*---ＷＫ領域へデータ格納--*---*---
	select case afGetSyukusai
	case SQL_SUCCESS
		'祝祭日データ件数
		agvalSyukusaiCnt = agvalDataCnt
		
		erase agvalSyukusaiTbl
		redim agvalSyukusaiTbl(agvalSyukusaiCnt - 1)
		
		for apintIdx = 0 to agvalDataCnt - 1 step 1
			'祝祭日
			agvalSyukusaiTbl(apintIdx) = agvalDataTbl(0,apintIdx)
		next
	
	case SQL_NG
		call csOutputLogTxt(err.number, "afGetSyukusai(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","gaf260")
		call asDisplayMsg(99)
		exit function			
		
	case else
		agvalSyukusaiCnt = 0
	end select
	
	afGetSyukusai = true
	
end function
%>

<%
function afGetNengetuYosan()
'************************************************************************
'*  関数名　　: function afGetNengetuYosan() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の年月予算ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/30 Ver 001 版数を001とする  by 高松
'************************************************************************
	Dim apstrSQL       'ＳＱＬ文
	
	afGetNengetuYosan =false

	'--*---*---ファイル検索--*---*---
	'SQL文作成
	if Request("rdoJyoken") = "1" then
		apstrSQL = "SELECT 金額 "
	else
		apstrSQL = "SELECT 客数 "
	end if
	apstrSQL = apstrSQL & "FROM A_月別売上予算F "
	apstrSQL = apstrSQL & "WHERE 企業CD = " & aglngKigyoCd
	apstrSQL = apstrSQL & " AND 店舗CD = " & aglngTenpoCd
	apstrSQL = apstrSQL & " AND 売上年月 = '" & Request("selYear") & "/" & right("00" & Request("selMonth"),2) & "'"
	
	'データ取得
	afGetNengetuYosan = cfMkArraySearchData(apstrSQL,agvalDataCnt,agvalDataTbl,true)
	
	'--*---*---ＷＫ領域へデータ格納--*---*---
	select case afGetNengetuYosan
	case SQL_SUCCESS
		if Request("rdoJyoken") = "1" then
			agcurNengetuYosan = cCur(agvalDataTbl(0,0)) / 1000
		else
			agcurNengetuYosan = agvalDataTbl(0,0)
		end if
	
	case SQL_NG
		call csOutputLogTxt(err.number, "afGetNengetuYosan(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","gaf260")
		call asDisplayMsg(99)
		exit function	
	
	case else
		agcurNengetuYosan = 0
	end select
	
	afGetNengetuYosan = true

End function
%>

<%
function afGetHiritu()
'************************************************************************
'*  関数名　　: function afGetHiritu() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の月別売上比率ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/30 Ver 001 版数を001とする  by 高松
'************************************************************************
	Dim apintIdx       '添字
	Dim apintIdy       '添字
	Dim apstrSQL       'ＳＱＬ文

	afGetHiritu = false
	
	'--*---*---ファイル検索---*---*---
	'SQL文作成
	apstrSQL = "SELECT "
	For apintIdx = 1 to 7 step 1
		if Request("rdoJyoken") = "1" then
			apstrSQL = apstrSQL & "曜日金額比率" & apintIdx & ", "
		else
			apstrSQL = apstrSQL & "曜日客数比率" & apintIdx & ", "
		end if
	next
	apstrSQL = apstrSQL & "祝祭当日計算ﾌﾗｸﾞ,祝祭前日計算ﾌﾗｸﾞ "
	apstrSQL = apstrSQL & "FROM M_曜日別売上比率,M_店舗 "
	apstrSQL = apstrSQL & "WHERE M_曜日別売上比率.企業CD = " & aglngKigyoCd
	apstrSQL = apstrSQL & " AND M_曜日別売上比率.業態CD = M_店舗.業態CD"
	apstrSQL = apstrSQL & " AND M_曜日別売上比率.年度 = " & agstrNendo
	apstrSQL = apstrSQL & " AND M_曜日別売上比率.企業CD = M_店舗.企業CD"
	apstrSQL = apstrSQL & " AND M_店舗.店舗CD = " & aglngTenpoCd
	
	'データ取得
	afGetHiritu = cfMkArraySearchData(apstrSQL,agvalDataCnt,agvalDataTbl,true)
	
	'--*---*---ＷＫ領域へデータ格納---*---*---
	erase agvalHirituTbl
	
	redim agvalHirituTbl(agvalMeisaiCnt,1)
	
	agvalHirituTbl(agvalMeisaiCnt,0) = 0.00
	agvalHirituTbl(agvalMeisaiCnt,1) = 0
	
	select case afGetHiritu
	case SQL_SUCCESS
		agvalHirituCnt = agvalDataCnt
		for apintIdx = 0 to agvalMeisaiCnt - 1 step 1
			'比率
			agvalHirituTbl(apintIdx,0) = agvalDataTbl(cInt(Weekday(agvalMeisaiTbl(1,apintIdx))) - 1,0)
			'祝祭日区分(平日)
			agvalHirituTbl(apintIdx,1) = 0
			for apintIdy = 0 to agvalSyukusaiCnt - 1 step 1
				'祝祭日の場合
				if agvalMeisaiTbl(1,apintIdx) = agvalSyukusaiTbl(apintIdy) then
					'祝祭日比率
					agvalHirituTbl(apintIdx,0) =  agvalDataTbl(cInt(agvalDataTbl(7,0)) - 1,0)
					'祝祭日区分(祝祭日)
					agvalHirituTbl(apintIdx,1) =  1
					'祝祭日前日比率
					if apintIdx > 0 then
						if agvalHirituTbl(apintIdx - 1,1) <> 1 then
							agvalHirituTbl(apintIdx - 1,0) =  agvalDataTbl(cInt(agvalDataTbl(8,0)) - 1,0)
						end if
					end if
					exit for
				end if
			next
		next
		for apintIdx = 0 to agvalMeisaiCnt - 1 step 1
			'比率合計
			agvalHirituTbl(agvalMeisaiCnt,0) = cCur(agvalHirituTbl(agvalMeisaiCnt,0)) + cCur(agvalHirituTbl(apintIdx,0))
		next
		
	case SQL_NG
		call csOutputLogTxt(err.number, "afGetNengetuYosan(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","gaf260")
		call asDisplayMsg(99)
		exit function		
		
	case else
		agvalHirituCnt = 0
		for apintIdx = 0 to agvalMeisaiCnt step 1
			'比率
			agvalHirituTbl(apintIdx,0) = 0.00
			'祝祭日区分(平日)
			agvalHirituTbl(apintIdx,1) = 0
		next
	end select
	
	afGetHiritu = true

End function
%>

<%
Sub asHTML()
'************************************************************************
'*  関数名　　: Sub asHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/04 Ver 1.0.0 版数を001とする  by 高松
'*			　: 2008/03/04 Rev 8.3.4 値引予算対応  by 大庭
'************************************************************************
Dim apintIdx       '添字

'HTML作成
%>
<body onload="afInnerHTML();">
	<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
		<%if Request("hidProcId") = "GAF264" and Request("rdoJyoken") = 1 then%>
		<table WIDTH="950px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = SELL_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
   		<%else%>
   		<table WIDTH="730px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = SELL_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
   		<%end if%>
   		<%for apintIdx = 0 to agvalMeisaiCnt - 1 step 1%>
		<tr>
			<td width="80px" height="26px" align="center" bgcolor="<%=SELL_TABLE_FIELD %>" nowrap><%=agvalMeisaiTbl(1,apintIdx)%>
				<input type="hidden" name="hidNengetuhi" value="<%=agvalMeisaiTbl(1,apintIdx)%>"></td>
			<td width="45px" height="26px" align="center" bgcolor="<%=SELL_TABLE_FIELD %>"nowrap><font id="idZenYosan"><%=agvalMeisaiTbl(2,apintIdx)%></font></td>
			<td width="90px" height="26px" align="right" bgcolor="<%=SELL_TABLE_FIELD %>"nowrap><font id="idZenYosan"><%=formatnumber(agvalMeisaiTbl(3,apintIdx),0,-1,0,-1)%></font></td>
			<td width="90px" height="26px" align="right" bgcolor="<%=SELL_TABLE_FIELD %>"nowrap><%=formatnumber(agvalMeisaiTbl(4,apintIdx),0,-1,0,-1)%></td>
			<td width="90px" height="26px" align="right" bgcolor="<%=SELL_TABLE_FIELD %>"nowrap><%=formatnumber(agvalMeisaiTbl(5,apintIdx),2,-1,0,0)%>%</td>
			<td width="90px" height="26px" align="right" bgcolor="<%=SELL_TABLE_FIELD %>"nowrap>
				<input type="text" name="txtTouYosan"  maxlength=11 style="width:70px;height:20px;text-align:right" value="<%=formatnumber(agvalMeisaiTbl(6,apintIdx),0,-1,0,-1)%>"
					onblur="afTouYosanProc(<%=apintIdx%>);" onfocus="this.focus();"></td>
			<td width="90px" height="26px" align="right" bgcolor="<%=SELL_TABLE_FIELD%>"nowrap><font id="idZenYosanhi"><%=formatnumber(agvalMeisaiTbl(7,apintIdx),2,-1,0,0)%>%</font></td>
			<td width="90px" height="26px" align="right" bgcolor="<%=SELL_TABLE_FIELD%>"nowrap><font id="idKoseihi"><%=formatnumber(agvalMeisaiTbl(8,apintIdx),2,-1,0,0)%>%</font></td>
			<%if Request("hidProcId") = "GAF264" and Request("rdoJyoken") = 1 then%>
				<td width="90px" height="26px" align="right" bgcolor="<%=SELL_TABLE_FIELD%>"nowrap><font id="idZenNebikiYosan"><%=formatnumber(agvalMeisaiTbl(10,apintIdx),0,-1,0,-1)%></font></td>
				<td width="90px" height="26px" align="right" bgcolor="<%=SELL_TABLE_FIELD %>"nowrap>
					<input type="text" name="txtNebikiYosan"  maxlength=11 style="width:70px;height:20px;text-align:right" value="<%=formatnumber(agvalMeisaiTbl(9,apintIdx),0,-1,0,-1)%>"
						onBlur="afNebikiYosanProc(<%=apintIdx%>);" onfocus="this.focus();"></td>
				<td width="90px" height="26px" align="right" bgcolor="<%=SELL_TABLE_FIELD%>"nowrap><font id="idZenNebikiYosanhi"><%=formatnumber(agvalMeisaiTbl(11,apintIdx),2,-1,0,0)%>%</font></td>
			
			<%end if%>
		
		<%next%>
		</tr>
		</table>

		<input type="hidden" name="hidrdoJyoken" value="<%=Request("rdoJyoken")%>">
		<input type="hidden" name="hidselTenpo" value="<%=aglngTenpoCd%>">
		<input type="hidden" name="hidKigyoCd" value="<%=aglngKigyoCd%>">
		<input type="hidden" name="hidSumTouYosan" value="<%=agvalMeisaiTbl(6,agvalMeisaiCnt)%>">
		<input type="hidden" name="hidNendo" value="<%=agstrNendo%>">
		<input type="hidden" name="hidMeisaiCnt" value="<%=agvalMeisaiCnt%>">
		<input type="hidden" name="hidProcId" value="<% =Request("hidProcId") %>">
	</form>
	<form action="midashi.asp" method="POST" name="frmMidashi" onsubmit="return false" target="fraMidashi">
		<input type="hidden" name="hidrdoJyoken" value="<%=Request("rdoJyoken")%>">
		<input type="hidden" name="hidProcId" value="<% =Request("hidProcId") %>">
		<input type="hidden" name="hidSumZenYosan" value="<%=agvalMeisaiTbl(3,agvalMeisaiCnt)%>">
		<input type="hidden" name="hidSumZenJisseki" value="<%=agvalMeisaiTbl(4,agvalMeisaiCnt)%>">
		<input type="hidden" name="hidSumZenTasseiritu" value="<%=agvalMeisaiTbl(5,agvalMeisaiCnt)%>">
		<input type="hidden" name="hidSumTouYosan" value="<%=agvalMeisaiTbl(6,agvalMeisaiCnt)%>">
		<input type="hidden" name="hidSumZenYosanhi" value="<%=agvalMeisaiTbl(7,agvalMeisaiCnt)%>">
		<input type="hidden" name="hidSumKoseihi" value="<%=agvalMeisaiTbl(8,agvalMeisaiCnt)%>">
		<input type="hidden" name="hidSumNebikiYosan" value="<%=agvalMeisaiTbl(9,agvalMeisaiCnt)%>">
		<input type="hidden" name="hidSumZenNebikiYosan" value="<%=agvalMeisaiTbl(10,agvalMeisaiCnt)%>">
		<input type="hidden" name="hidSumZenNebikiYosanhi" value="<%=agvalMeisaiTbl(11,agvalMeisaiCnt)%>">
	</form>
	<form name="frmCommand" method="post" action="command.asp" target="fraCommand">
		<input type="hidden" name="hidKosinPhase" value="1">
		<%if agvalHirituCnt = 0 or agvalHirituTbl(agvalMeisaiCnt,0) = 0 then%>
			<input type="hidden" name="hidFuriwakePhase" value="0">
		<%else%>
			<input type="hidden" name="hidFuriwakePhase" value="1">
		<%end if%>
	</form>
	<%call asEditJAVA%>
</body>
</html>

<%
End sub
%>

<%
function afDataTouroku()
'************************************************************************
'*  関数名　　: afDataTouroku() 
'*  版数　　　: 001
'*  機能概要　: 明細データの登録、更新
'*  引数　　　: 無し
'*  戻り値　　: true,false
'*  備考　　　:
'*  更新履歴　: 2001/10/30 Ver 1.0.0 版数を001とする  by 高松
'*			　: 2008/03/04 Rev 8.3.4 値引予算対応  by 大庭
'************************************************************************
	Dim apintRecCont   '
	Dim apcurYosan			 '日別予算格納領域
	Dim apcurNebikiYosan     '日別値引予算格納領域
	Dim apstrNengetuhi '年月日格納領域
	Dim apintMeisaiCnt '明細件数
	Dim apintIdx       '添字
	Dim apstrSQL       'ＳＱＬ文
	
	On error Resume Next

	afDataTouroku = false
	
	'--*---*---データ取得---*---*---
	apcurYosan = split(Request("txtTouYosan")," ")          '予算
	apstrNengetuhi = split(Request("hidNengetuhi"),",")     '年月度
	apintMeisaiCnt = Request("hidMeisaiCnt")                '明細件数
	apcurNebikiYosan = split(Request("txtNebikiYosan")," ")
	
	'データベース接続
	call cfConnectDatabase
	
	'ﾄﾗﾝｻﾞｸｼｮﾝ
	objConn.BeginTrans		
	
	'---------------------------------------------A_日別売上予算Fへの登録更新処理
	for apintIdx = 0 to apintMeisaiCnt - 1 step 1 
	
		'--*---*---データ検索---*---*---
		'SQL文作成
		apstrSQL = "SELECT 企業CD FROM A_日別売上予算F "
		apstrSQL = apstrSQL & "WHERE 企業CD = " & aglngKigyoCd
		apstrSQL = apstrSQL & " AND 店舗CD = " & Request("hidselTenpo")
		apstrSQL = apstrSQL & " AND 売上日 = '" & trim(apstrNengetuhi(apintIdx)) & "'"
		
		objRS.Open apstrSQL,objConn,3
		
		if err<>0 then
			'ﾛｰﾙﾊﾞｯｸ
			objConn.RollbackTrans
			
			call csOutputLogTxt(err.number, "afDataTouroku(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","gaf260")
		
			'ﾒｯｾｰｼﾞ表示
			call asDisplayMsg(99)
			exit function
		end if
	
		if objRS.eof then
			'--*---*---登録処理---*---*---
			apstrSQL = "INSERT INTO A_日別売上予算F ("
			apstrSQL = apstrSQL & "企業CD,店舗CD,売上日,売上年度,金額,値引金額,"
			apstrSQL = apstrSQL & "客数,ﾕｰｻﾞID,更新日付"
			apstrSQL = apstrSQL & ") VALUES ("
			apstrSQL = apstrSQL & aglngKigyoCd & ","
			apstrSQL = apstrSQL & Request("hidselTenpo") & ","
			apstrSQL = apstrSQL & "'" & trim(apstrNengetuhi(apintIdx)) & "',"
			apstrSQL = apstrSQL & Request("hidNendo") & ","
			if Request("hidrdoJyoken") = 1 then
				apstrSQL = apstrSQL & CLng(trim(apcurYosan(apintIdx))) * 1000 & ","
				if Request("hidProcId") <> "GAF264" then
					apstrSQL = apstrSQL & "0, "
				else
					apstrSQL = apstrSQL & CLng(trim(apcurNebikiYosan(apintIdx))) * 1000 & ","
				end if
				apstrSQL = apstrSQL & "0,"
			else
				apstrSQL = apstrSQL & "0,0,"
				apstrSQL = apstrSQL & CLng(trim(apcurYosan(apintIdx))) & ","
			end if
			apstrSQL = apstrSQL & "'" & Session("LogonID") & "',"
			apstrSQL = apstrSQL & "'" & cfSetDateTime() & "')"
			
			objConn.EXECUTE apstrSQL,apintRecCont
			
			if err<>0 then
				'ﾛｰﾙﾊﾞｯｸ
				objConn.RollbackTrans	
				call csOutputLogTxt(err.number, "afDataTouroku(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","gaf260")
		
				CALL csInsLog(1,apstrSQL,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				'ﾒｯｾｰｼﾞ表示
				call asDisplayMsg(99)
				exit function
			else
				CALL csInsLog(1,apstrSQL,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			end if
		else
			'--*---*---更新処理---*---*---
			apstrSQL = "UPDATE A_日別売上予算F SET "
			if Request("hidrdoJyoken") = 1 then
				apstrSQL = apstrSQL & "金額 = " & CLng(trim(apcurYosan(apintIdx))) * 1000 & ","
				if Request("hidProcId") = "GAF264" then
					apstrSQL = apstrSQL & "値引金額 = " & ccur(trim(apcurNebikiYosan(apintIdx))) * 1000 & ","
				end if
			else
				apstrSQL = apstrSQL & "客数 = " & CLng(trim(apcurYosan(apintIdx))) & ","
			end if
			apstrSQL = apstrSQL & "ﾕｰｻﾞID = '" & Session("LogonID") & "',"
			apstrSQL = apstrSQL & "更新日付 = '" & cfSetDateTime() & "' "
			apstrSQL = apstrSQL & "WHERE 企業CD = " & aglngKigyoCd
			apstrSQL = apstrSQL & " AND 店舗CD = " & Request("hidselTenpo")
			apstrSQL = apstrSQL & " AND 売上日 = '" & trim(apstrNengetuhi(apintIdx)) & "'"
			
			objConn.EXECUTE apstrSQL,apintRecCont
			
			if err<>0 then
				'ﾛｰﾙﾊﾞｯｸ
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "afDataTouroku(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","gaf260")
		
				CALL csInsLog(1,apstrSQL,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				'ﾒｯｾｰｼﾞ表示
				call asDisplayMsg(99)
				exit function
			else
				CALL csInsLog(1,apstrSQL,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			end if
		end if
		
		'クローズ
		objRS.close
	next
	
	'ｺﾐｯﾄ
	objConn.CommitTrans		
	
	'データベース接続解除
	call cfCloseDatabase
	
	afDataTouroku = true
	
end Function
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/30 Ver 1.0.0 版数を001とする  by 高松
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "検索データはありませんでした"
	case 2
		apstrMsg = "更新が終了しました"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select
	
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">
	</head>
	<body onload = "frmMidashi.submit();frmCommand.submit();">
		<form name="frmMidashi" method="post" action="../null.asp" target="fraMidashi"></form>
		<form name="frmCommand" method="post" action="command.asp" target="fraCommand">
			<input type="hidden" name="hidKosinPhase" value="0">
			<input type="hidden" name="hidFuriwakePhase" value="0"></form>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong><%=apstrMsg%></strong></font>
				</center></td></tr>
		</table>
	</body>
	
	</html>
	<% 

End sub
%>

<%
Sub asEditJAVA()
'************************************************************************
'*  関数名　　: asEditJAVA() 
'*  版数　　　: 001
'*  機能概要　: JAVA文作成
'*  引数　　　: 無し
'*  戻り値　　: true,false
'*  備考　　　:
'*  更新履歴　: 2001/10/30 Ver 1.0.0 版数を001とする  by 高松
'*			　: 2008/03/04 Rev 8.3.4 値引予算対応  by 大庭
'************************************************************************
dim apIdx               '添字
dim apIdy               '添字
dim apstrData           ' 

%>
<script Language="JavaScript">
<!--

var xIdx;                                      //添字
var xWkData;                                   //ＷＫ領域
var xLen;                                      //Ｌｅｎｇｔｈ
var xStr;                                      //文字格納領域
var xMeisaiCnt = <%=agvalMeisaiCnt%>;          //明細件数
var xaryMeisaiTbl = new Array(xMeisaiCnt);     //明細テーブル
var xaryHirituTbl = new Array(xMeisaiCnt);     //比率テーブル

	
	//明細テーブル確保
	for (xIdx = 0; xIdx<=xMeisaiCnt; xIdx++){
		xaryMeisaiTbl[xIdx] = new Array(11);
	}
	<%
	for apIdx = 0 to 11 step 1
		for apIdy = 0 to agvalMeisaiCnt step 1
			apstrData = agvalMeisaiTbl(apIdx,apIdy)
			%>
				xaryMeisaiTbl[<%=apIdx%>][<%=apIdy%>] = "<%=apstrData%>";
			<%
		next
	next
	%>
	
	//比率テーブル確保
	<%
	for apIdx = 0 to agvalMeisaiCnt step 1
		apstrData = agvalHirituTbl(apIdx,0)
	%>
		xaryHirituTbl[<%=apIdx%>] = "<%=apstrData%>";
	<%
	next
	%>
	
//初期画面処理
function afInnerHTML(){
	var xYosanhi;
	var xNengetuYosan;
	
	//検索画面に前年予算合計・当年予算合計・対象年月予算を反映
	xNengetuYosan = <%=agcurNengetuYosan%>;

	xWkData = cfChgNumToStr(Number(xNengetuYosan),1);
	parent.fraKensaku.idNengetuYosan.innerText = xWkData;

	xWkData = "(";
	xStr = cfChgNumToStr(((Number(xaryMeisaiTbl[6][xMeisaiCnt])*1000 - Number(xNengetuYosan)*1000)/1000),1);
	xLen = 12- Number(xStr.length);
	for (xIdx = 1; xIdx<=xLen; xIdx++){
		xWkData = xWkData + " ";
	}
	xWkData = xWkData + xStr;
	xWkData = xWkData + ")";
	parent.fraKensaku.idNengetuYosansa.innerText = xWkData;
	
	if (Number(xNengetuYosan) == 0){
		xWkData = "(   0.0%)";
	}else{
		xWkData = "(";
		xStr = cfFmtPoint(String(Number(Math.round(Number(xaryMeisaiTbl[6][xMeisaiCnt]) / Number(xNengetuYosan) * 100 * 10)) / 10),1)
		xStr =  String(xStr);
		xLen = 6 - Number(xStr.length);
		for (xIdx = 1; xIdx<=xLen; xIdx++){
			xWkData = xWkData + " ";
		}
		xWkData = xWkData + xStr;
		xWkData = xWkData + "%)";
	}
	parent.fraKensaku.idNengetuYosansaRitu.innerText = xWkData;

	//フォーカス設定
	frmMeisai.txtTouYosan[0].focus();
	frmMeisai.txtTouYosan[0].select();

	frmCommand.submit();
	frmMidashi.submit();

}

//---*---*---当月予算よりポインタを失った時の処理---*---*---
function afTouYosanProc(xRow){
	
	//当年予算のチェック処理
	if (frmMeisai.txtTouYosan[xRow].value == ''){frmMeisai.txtTouYosan[xRow].value = 0;}
	xWkData = frmMeisai.txtTouYosan[xRow].value;
	frmMeisai.txtTouYosan[xRow].value = cfChgStrToNum(frmMeisai.txtTouYosan[xRow].value);
	if (csFuncToHankaku(document.frmMeisai.txtTouYosan[xRow])==false){return false;}
	if (frmMeisai.txtTouYosan[xRow].value == 'null'){frmMeisai.txtTouYosan[xRow].value = xWkData;alert("正しい値を入力して下さい");frmMeisai.txtTouYosan[xRow].focus();return false;}
	if (frmMeisai.txtTouYosan[xRow].value>999999){alert("６桁以上の入力はできません");frmMeisai.txtTouYosan[xRow].focus();return false;}
	if (csFuncIsBlank(document.frmMeisai.txtTouYosan[xRow],"当年予算")==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtTouYosan[xRow],6,0)==false){return false;}
	if (frmMeisai.txtTouYosan[xRow].value<0){alert("０以上を入力して下さい");frmMeisai.txtTouYosan[xRow].focus();return false;}
	
	//編集処理
	afHensyuProc();
	
	//当年予算の編集
	cfFormatNumber(frmMeisai.txtTouYosan[xRow],6,0,1,false);
}

//---*---*---当月値引予算よりポインタを失った時の処理---*---*---
function afNebikiYosanProc(xRow){

	//値引予算のチェック処理
	if (frmMeisai.txtNebikiYosan[xRow].value == ''){frmMeisai.txtNebikiYosan[xRow].value = 0;}
	xWkData = frmMeisai.txtNebikiYosan[xRow].value;
	if (csFuncToHankaku(document.frmMeisai.txtNebikiYosan[xRow])==false){return false;}
	frmMeisai.txtNebikiYosan[xRow].value = cfChgStrToNum(frmMeisai.txtNebikiYosan[xRow].value);
	if (frmMeisai.txtNebikiYosan[xRow].value == 'null'){frmMeisai.txtNebikiYosan[xRow].value = xWkData;alert("正しい値を入力して下さい");frmMeisai.txtNebikiYosan[xRow].focus();return false;}
	if (frmMeisai.txtNebikiYosan[xRow].value>999999){alert("６桁以上の入力はできません");frmMeisai.txtNebikiYosan[xRow].focus();return false;}
	if (csFuncIsBlank(document.frmMeisai.txtNebikiYosan[xRow],"値引予算")==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtNebikiYosan[xRow],6,0)==false){return false;}
	if (frmMeisai.txtNebikiYosan[xRow].value<0){alert("０以上を入力して下さい");frmMeisai.txtNebikiYosan[xRow].focus();return false;}

	//合計値引予算の算出
	xSumNebikiYosan = 0;
	for (xIdx = 0; xIdx<=Number(xMeisaiCnt) - 1; xIdx++){
		xSumNebikiYosan = Number(xSumNebikiYosan) + Number(cfChgStrToNum(frmMeisai.txtNebikiYosan[xIdx].value));
	}
	parent.fraMidashi.idSumNebikiYosan.innerText = cfChgNumToStr(Number(xSumNebikiYosan),1);

	//前年値引予算比の算出
	if (xaryMeisaiTbl[10][xRow] == 0){
		xWkData = "0.00";
	}else{
		xWkData = Math.round(Number(cfChgStrToNum(frmMeisai.txtNebikiYosan[xRow].value)) / Number(xaryMeisaiTbl[10][xRow]) * 100 * 100);
		xWkData =  Number(xWkData) / 100;
	}
	idZenNebikiYosanhi[xRow].innerText = cfFmtPoint(String(xWkData),2) + "%";


	//合計前年値引予算比
	if (Number(xaryMeisaiTbl[10][xMeisaiCnt]) == 0){
		xWkData = "0.00";
	}else{
		xWkData = Math.round(Number(xSumNebikiYosan) / Number(xaryMeisaiTbl[10][xMeisaiCnt]) * 100 * 100);
		xWkData =  Number(xWkData) / 100;
	}
	xWkData = cfFmtPoint(String(xWkData),2) + "%";
	parent.fraMidashi.idSumZenNebikiYosanhi.innerText = xWkData;

	//値引予算の編集
	cfFormatNumber(frmMeisai.txtNebikiYosan[xRow],6,0,1,false);

}

//---*---*---チェック処理---*---*---
function afCheckProc(){
	
	//当年予算のチェック処理
	for (xIdx = 0; xIdx<=Number(xMeisaiCnt) - 1; xIdx++){
		if (frmMeisai.txtTouYosan[xIdx].value == ''){frmMeisai.txtTouYosan[xIdx].value = 0;}
		xWkData = frmMeisai.txtTouYosan[xIdx].value;
		frmMeisai.txtTouYosan[xIdx].value = cfChgStrToNum(frmMeisai.txtTouYosan[xIdx].value);
		if (csFuncToHankaku(document.frmMeisai.txtTouYosan[xIdx])==false){return false;break;}
		if (frmMeisai.txtTouYosan[xIdx].value == 'null'){frmMeisai.txtTouYosan[xIdx].value = xWkData;alert("正しい値を入力して下さい");frmMeisai.txtTouYosan[xIdx].focus();return false;}
		if (frmMeisai.txtTouYosan[xIdx].value>999999){alert("６桁以上の入力はできません");frmMeisai.txtTouYosan[xIdx].focus();return false;break;}
		if (csFuncIsBlank(document.frmMeisai.txtTouYosan[xIdx],"当年予算")==false){return false;break;}
		if (csFuncIsNumeric2(document.frmMeisai.txtTouYosan[xIdx],6,0)==false){return false;break;}
		if (frmMeisai.txtTouYosan[xIdx].value<0){alert("０以上を入力して下さい");frmMeisai.txtTouYosan[xIdx].focus();return false;break;}
	}
	
	//編集処理
	afHensyuProc();
	
	//当年予算の編集
	for (xIdx = 0; xIdx<=Number(xMeisaiCnt) - 1; xIdx++){
		cfFormatNumber(frmMeisai.txtTouYosan[xIdx],6,0,1,false);
	}
}

//---*---*---当年予算の合計と前年予算比と構成比の算出・年間予算に反映---*---*---
function afHensyuProc(){
	var xSumTouYosan;   //合計当月予算比格納領域
	var xYosanhi;       //予算比格納領域
	var xNengetuYosan;  //年間予算
	
	//合計当年予算の算出
	xSumTouYosan = 0;
	for (xIdx = 0; xIdx<=Number(xMeisaiCnt) - 1; xIdx++){
		xSumTouYosan = Number(xSumTouYosan) + Number(cfChgStrToNum(frmMeisai.txtTouYosan[xIdx].value));
	}
	parent.fraMidashi.idSumTouYosan.innerText = cfChgNumToStr(Number(xSumTouYosan),1);
	frmMeisai.hidSumTouYosan.value = Number(xSumTouYosan);
	
	//前年予算比・構成比の算出
	for (xIdx = 0; xIdx<=Number(xMeisaiCnt) - 1; xIdx++){
		if (xaryMeisaiTbl[3][xIdx] == 0){
			xWkData = "0.00";
		}else{
			xWkData = Math.round(Number(cfChgStrToNum(frmMeisai.txtTouYosan[xIdx].value)) / Number(xaryMeisaiTbl[3][xIdx]) * 100 * 100);
			xWkData =  Number(xWkData) / 100;
		}
		idZenYosanhi[xIdx].innerText = cfFmtPoint(String(xWkData),2) + "%";
		if (xSumTouYosan == 0){
			xWkData = "0.00";
		}else{
			xWkData = Math.round(Number(cfChgStrToNum(frmMeisai.txtTouYosan[xIdx].value)) / Number(xSumTouYosan) * 100 * 100);
			xWkData =  Number(xWkData) / 100;
		}
		idKoseihi[xIdx].innerText = cfFmtPoint(String(xWkData),2) + "%";
	}
	
	//合計前年予算比
	if (Number(xaryMeisaiTbl[3][xMeisaiCnt]) == 0){
		xWkData = "0.00";
	}else{
		xWkData = Math.round(Number(xSumTouYosan) / Number(xaryMeisaiTbl[3][xMeisaiCnt]) * 100 * 100);
		xWkData =  Number(xWkData) / 100;
	}
	xWkData = cfFmtPoint(String(xWkData),2) + "%";
	parent.fraMidashi.idSumZenYosanhi.innerText = xWkData;
	
	//検索画面に前年予算合計・当年予算合計・対象年月予算を反映
	xNengetuYosan = <%=agcurNengetuYosan%>;
	xWkData = cfChgNumToStr(Number(xNengetuYosan),1);
	parent.fraKensaku.idNengetuYosan.innerText = xWkData;
	
	xWkData = "(";
	xStr = cfChgNumToStr((Number(xSumTouYosan)*1000 - Number(xNengetuYosan)*1000)/1000,1);
	xLen = 12- Number(xStr.length);
	for (xIdx = 1; xIdx<=xLen; xIdx++){
		xWkData = xWkData + " ";
	}
	xWkData = xWkData + xStr;
	xWkData = xWkData + ")";
	parent.fraKensaku.idNengetuYosansa.innerText = xWkData;
	
	if (Number(xNengetuYosan) == 0){
		xWkData = "(   0.0%)";
	}else{
		xWkData = "(";
		xStr = cfFmtPoint(String(Number(Math.round(Number(xSumTouYosan) / Number(xNengetuYosan) * 100 * 10)) / 10),1)
		xStr =  String(xStr);
		xLen = 6 - Number(xStr.length);
		for (xIdx = 1; xIdx<=xLen; xIdx++){
			xWkData = xWkData + " ";
		}
		xWkData = xWkData + xStr;
		xWkData = xWkData + "%)";
	}
	parent.fraKensaku.idNengetuYosansaRitu.innerText = xWkData;
}

//---*---*---更新処理開始---*---*---
function afKosinProc(){
	//チェック処理
	if (afCheckProc() == false){return false;}
	
	//更新確認メッセージ表示
	<%if Request("hidProcId") = "GAF264" and Request("rdoJyoken") = 1 then%>
	if ((Number(cfChgStrToNum(parent.fraMidashi.idSumTouYosan.innerText)) == 0) && 
	    (Number(cfChgStrToNum(parent.fraMidashi.idSumNebikiYosan.innerText)) == 0))
	<%else%>
	if (Number(cfChgStrToNum(parent.fraMidashi.idSumTouYosan.innerText)) == 0)
	<%end if%>
	{	
		if (confirm("当年度分の予算に有効な数値がありません。登録してもよろしいですか？")){
			parent.fraKensaku.document.frmKensaku.hidPhase.value=2;
			frmMeisai.submit();
		}
	}else{
		if (confirm("更新してもよろしいですか？")){
			parent.fraKensaku.document.frmKensaku.hidPhase.value=2;
			frmMeisai.submit();
		}
	}
}

//---*---*---月予算振分処理---*---*---
function afYosanFuriwake(){
	var xSum1;                                            //合計
	var xMaxHiritu;                                       //最大比率
	var xMaxHirituCnt;                                    //最大比率件数
	var xaryData = new Array(Number(xMeisaiCnt) - 1);	  //配分後のデータ
	var xNengetuYosan;                                    //月間予算 
	var xSa;											  //月間予算と当年予算との差
	var xBaseHiritu;									  //基準比率
	
	//年月予算予算取得
	xNengetuYosan = <%=agcurNengetuYosan%>;
	
	//①月予算振分処理確認メッセージ表示
	if (parent.fraMidashi.idSumTouYosan.innerText != 0){
		if (confirm("当年度には既に入力数値がありますが、月予算振分処理をしてよろしいですか？")){
		}else{
			return;
		}
	}
	
	//②月間予算を売上比率に従って配分する
	xSum1 = 0;
	xMaxHiritu = 0.00;
	for (xIdx = 0; xIdx<=Number(xMeisaiCnt) - 1; xIdx++){
		//配分(四捨五入後)
		if (Number(xaryHirituTbl[xMeisaiCnt])==0){
			xaryData[xIdx] = 0;
		}else{
			xaryData[xIdx] = Math.round(Number(xNengetuYosan) * Number(xaryHirituTbl[xIdx]) / Number(xaryHirituTbl[xMeisaiCnt]) * 100 / 100);
		}
		//合計(四捨五入後)
		xSum1 = Number(xSum1) + Number(xaryData[xIdx]);
		//最大比率
		if (Number(xMaxHiritu) < Number(xaryHirituTbl[xIdx])){
			xMaxHiritu = xaryHirituTbl[xIdx];
		}
	}
	
	//合計と当年予算が一致した場合、当年予算にセットして終了
	if (xSum1 == xNengetuYosan){
		for (xIdx = 0; xIdx<=Number(xMeisaiCnt) - 1; xIdx++){
			xStr = String(xaryData[xIdx]);
			if (xStr.length > 6){
				frmMeisai.txtTouYosan[xIdx].value = 999999;
			}else{
				frmMeisai.txtTouYosan[xIdx].value = xaryData[xIdx];
			}
			cfFormatNumber(frmMeisai.txtTouYosan[xIdx],6,0,1,false);
		}
		return;
	}
	
	//③月間予算との差が０になるまで、当年予算に１ずつ加算or減算
	xBaseHiritu = Number(xMaxHiritu);
	xSa = Number(xNengetuYosan) - Number(xSum1);
	while (Number(xSa) != 0){
		//基準比率の場合、１ずつ加算or減算
		for (xIdx = 0; xIdx<=Number(xMeisaiCnt) - 1; xIdx++){
			if (xBaseHiritu == xaryHirituTbl[xIdx] && (Number(xaryData[xIdx]) + (Number(xSa) / Math.abs(Number(xSa)))) >= 0){
				xaryData[xIdx] = Number(xaryData[xIdx]) + (Number(xSa) / Math.abs(Number(xSa)));
				xSa = Number(xSa) - (Number(xSa) / Math.abs(Number(xSa)));
				if (Number(xSa) == 0){
					break;
				}
			}
		}
		//基準比率を求める
		xBaseHiritu = 0.00;
		for (xIdx = 0; xIdx<=Number(xMeisaiCnt) - 1; xIdx++){
			if (Number(xMaxHiritu) > Number(xaryHirituTbl[xIdx]) && Number(xBaseHiritu) < Number(xaryHirituTbl[xIdx])){
				xBaseHiritu = Number(xaryHirituTbl[xIdx]);
			}
		}
		xMaxHiritu = Number(xBaseHiritu);
	}
	
	//当年予算にセットして終了
	for (xIdx = 0; xIdx<=Number(xMeisaiCnt) - 1; xIdx++){
		xStr = String(xaryData[xIdx]);
		if (xStr.length > 6){
			frmMeisai.txtTouYosan[xIdx].value = 999999;
		}else{
			frmMeisai.txtTouYosan[xIdx].value = xaryData[xIdx];
		}
		cfFormatNumber(frmMeisai.txtTouYosan[xIdx],6,0,1,false);
	}
	return;
}

<% call csFuncIsBlank %>
<% call csFuncToHankaku %>
<% call csFuncIsNumeric2 %>

//-->
</script>
<%
End Sub
%>