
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
'*  更新履歴　	　: 2001/10/04 Ver 001 版数を001とする  by 高松
'*				  : 2008/03/04 Rev 8.3.4 値引予算対応  by 大庭
'************************************************************************
dim agvalDataTbl()		        'データ保存配列
Dim agvalMeisaiTbl()  	        'データ保存配列(明細)
Dim agvalHirituTbl()	        'データ保存配列(比率)
dim agvalDataCnt		        '検索結果データ件数
Dim agvalHirituCnt		        '検索結果データ件数(比率)
Dim agstrDateN_F				'対象期間FROM
Dim agstrDateN_T				'対象期間TO
Dim agcurNenYosan               '年間予算
Dim aglngTenpoCd				'店舗ｺｰﾄﾞ
 
	'メイン
	call asMain

sub asMain()
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	call cfChgNumToStr
	call cfChgStrToNum
	call cfFormatNumber
	call cfFmtPoint
	
	select case Request("hidPhase")
	case "1"
	'初期表示処理
		call asGetInitData                   '初期処理
		if not afGetYosan then exit sub      '前年予算・当年予算取得
		if not afGetJisseki then exit sub    '前年実績取得
		call asGetData				         'データ作成
		if not afGetNenYosan then exit sub   '年間予算取得
		if not afGetHiritu then exit sub     '月別売上比率取得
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
'*  更新履歴　: 2001/10/23 Ver 1.0.0 版数を001とする  by 高松
'*			　: 2008/03/04 Rev 8.3.4 値引予算対応  by 大庭
'************************************************************************	
	Dim apstrMM        '月
	Dim apintIdx       '添字
	
	'店舗コード
	if Request("hidintKBN") = 0 then
		aglngTenpoCd = Request("hidTenpoCd")
	else
		aglngTenpoCd = Request("selTenpo")
	end if
	
	'---*---*---明細テーブル作成---*---*---
	Erase agvalMeisaiTbl
	
	Redim agvalMeisaiTbl(10,12)
	
	
	'20080304　バグ修正　start----------
	'call csChangeNendo(Request("selYear"),right("00" & Request("hidKessanM"),2),right("00" & Request("hidKessanD"),2),Request("hidNendoFlg"),Request("hidGetudoFlg"),agstrDateN_F,agstrDateN_T)
	'apstrMM = left(agstrDateN_F,7)
	
	'当年期間FROM
	if Request("hidKessanM") = 12 or cint(Request("hidNendoFlg")) = 1 then 
		apstrMM = format(cint(request("selYear")) & "/" & Request("hidKessanM"),"yyyy/mm")
	else
		apstrMM = format(cint(request("selYear")) + 1  & "/" & Request("hidKessanM"),"yyyy/mm")
	end if
	apstrMM =  format(dateadd("m",-11,apstrMM),"yyyy/mm")
	'20080304　バグ修正　end ----------
	
	apintIdx = 0
	do
		if apintIdx = 12 then
			exit do
		end if
		'前年月度
		agvalMeisaiTbl(0,apintIdx) = left(DateAdd("yyyy",-1,apstrMM & "/01") ,7)
		'当年月度
		agvalMeisaiTbl(1,apintIdx) = apstrMM
		'前年予算
		agvalMeisaiTbl(2,apintIdx) = "0"
		'前年実績
		agvalMeisaiTbl(3,apintIdx) = "0"
		'前年達成率
		agvalMeisaiTbl(4,apintIdx) = "0.00"
		'当年予算
		agvalMeisaiTbl(5,apintIdx) = "0"
		'前年予算比
		agvalMeisaiTbl(6,apintIdx) = "0.00"
		'構成比
		agvalMeisaiTbl(7,apintIdx) = "0.00"
		'当年値引予算
		agvalMeisaiTbl(8,apintIdx) = 0
		'前年値引予算
		agvalMeisaiTbl(9,apintIdx) = 0
		'前年値引予算比
		agvalMeisaiTbl(10,apintIdx) = "0.00"
		
		apstrMM = left(DateAdd("m",1,apstrMM & "/01") ,7)
		apintIdx = apintIdx + 1
	loop
	
	'---*---*---合計エリアのクリア---*---*---
	'月
	agvalMeisaiTbl(0,12) = "合計"
	agvalMeisaiTbl(1,12) = "合計"
	'前年予算
	agvalMeisaiTbl(2,12) = 0
	'前年実績
	agvalMeisaiTbl(3,12) = 0
	'前年達成率
	agvalMeisaiTbl(4,12) = "0.00"
	'当年予算
	agvalMeisaiTbl(5,12) = 0
	'前年予算比
	agvalMeisaiTbl(6,12) = "0.00"
	'合計・構成比
	agvalMeisaiTbl(7,12) = "　"
	'当年値引予算
	agvalMeisaiTbl(8,12) = 0
	'前年値引予算
	agvalMeisaiTbl(9,12) = 0
	'前年値引予算比
	agvalMeisaiTbl(10,12) = "0.00"
		
end Sub
%>

<%
function afGetYosan()
'************************************************************************
'*  関数名　　: afGetYosan() 
'*  版数　　　: 001
'*  機能概要　: 明細データの取得（A_月別売上予算F）
'*  引数　　　: 無し
'*  戻り値　　: SQL_SUCCESS:データ取得,SQL_DATA_NONE:データ無し,SQL_NG:エラー
'*  備考　　　:
'*  更新履歴　: 2001/10/23 Ver 1.0.0 版数を001とする  by 高松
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
		apstrSQL = "SELECT 売上年月,金額,値引金額 "
	else
		apstrSQL = "SELECT 売上年月,客数 "
	end if
	apstrSQL = apstrSQL & "FROM A_月別売上予算F "
	apstrSQL = apstrSQL & "WHERE 企業CD = " & Session("wk_ComCD")
	apstrSQL = apstrSQL & " AND 店舗CD = " & aglngTenpoCd & " AND ("
	for apintIdx = 0 to 11 step 1
		if apintIdx = 11 then
			apstrSQL = apstrSQL & "売上年月 = '" & agvalMeisaiTbl(0,apintIdx) & "' OR "
			apstrSQL = apstrSQL & "売上年月 = '" & agvalMeisaiTbl(1,apintIdx) & "' ) "
		else
			apstrSQL = apstrSQL & "売上年月 = '" & agvalMeisaiTbl(0,apintIdx) & "' OR "
			apstrSQL = apstrSQL & "売上年月 = '" & agvalMeisaiTbl(1,apintIdx) & "' OR "
		end if
	next
	
	'データ取得
	afGetYosan = cfMkArraySearchData(apstrSQL,agvalDataCnt,agvalDataTbl,true)
	
	'--*---*---ＷＫ領域へデータ格納--*---*---
	select case afGetYosan
	case SQL_SUCCESS
		for apintIdx = 0 to agvalDataCnt - 1 step 1
			for apintIdy = 0 to 11 step 1
				if agvalDataTbl(0,apintIdx) = agvalMeisaiTbl(0,apintIdy) then
					'前年予算
					agvalMeisaiTbl(2,apintIdy) = agvalDataTbl(1,apintIdx)
					'前年予算合計
					agvalMeisaiTbl(2,12) = cCur(agvalMeisaiTbl(2,12)) + cCur(agvalDataTbl(1,apintIdx))
					
					if Request("hidProcId") = "GAF244" and Request("rdoJyoken") = 1 then
						'前年値引金額
						agvalMeisaiTbl(9,apintIdy) = agvalDataTbl(2,apintIdx)
						'前年値引金額合計
						agvalMeisaiTbl(9,12) = ccur(agvalMeisaiTbl(9,12)) + ccur(agvalDataTbl(2,apintIdx))
					end if
					
				end if
				if agvalDataTbl(0,apintIdx) = agvalMeisaiTbl(1,apintIdy) then
					'当年予算
					agvalMeisaiTbl(5,apintIdy) = cCur(agvalDataTbl(1,apintIdx))
					'当年予算合計
					agvalMeisaiTbl(5,12) = cCur(agvalMeisaiTbl(5,12)) + cCur(agvalDataTbl(1,apintIdx))
					
					if Request("hidProcId") = "GAF244" and Request("rdoJyoken") = 1 then
						'当年値引金額
						agvalMeisaiTbl(8,apintIdy) = agvalDataTbl(2,apintIdx)
						'当年値引金額合計
						agvalMeisaiTbl(8,12) = ccur(agvalMeisaiTbl(8,12)) + ccur(agvalDataTbl(2,apintIdx))
					end if
				end if
			next
		next
	case SQL_NG
		call csOutputLogTxt(err.number, "afGetYosan(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","gaf240")	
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
'*  機能概要　: 明細データの取得（A_月別売上F）
'*  引数　　　: 無し
'*  戻り値　　: SQL_SUCCESS:データ取得,SQL_DATA_NONE:データ無し,SQL_NG:エラー
'*  備考　　　:
'*  更新履歴　: 2001/10/23 Ver 1.0.0 版数を001とする  by 高松
'************************************************************************
	Dim apintIdx       '添字
	Dim apintIdy       '添字
	Dim apstrSQL       'ＳＱＬ文
	
	afGetJisseki = false 
	
	on error resume next
	
	'--*---*---ファイル検索--*---*---
	'SQL文作成
	if Request("rdoJyoken") = "1" then
		apstrSQL = "SELECT 売上年月,純売上 "
	else
		apstrSQL = "SELECT 売上年月,客数 "
	end if
	apstrSQL = apstrSQL & "FROM A_月別売上F "
	apstrSQL = apstrSQL & "WHERE 企業CD = " & Session("wk_ComCD")
	apstrSQL = apstrSQL & " AND 店舗CD = " & aglngTenpoCd & " AND ("
	for apintIdx = 0 to 11 step 1
		if apintIdx = 11 then
			apstrSQL = apstrSQL & "売上年月 = '" & agvalMeisaiTbl(0,apintIdx) & "') "
		else
			apstrSQL = apstrSQL & "売上年月 = '" & agvalMeisaiTbl(0,apintIdx) & "' OR "
		end if
	next
	
	'データ取得
	afGetJisseki = cfMkArraySearchData(apstrSQL,agvalDataCnt,agvalDataTbl,true)
	
	'--*---*---ＷＫ領域へデータ格納--*---*---
	select case afGetJisseki
	case SQL_SUCCESS
		for apintIdx = 0 to agvalDataCnt - 1 step 1
			for apintIdy = 0 to 11 step 1
				if agvalDataTbl(0,apintIdx) = agvalMeisaiTbl(0,apintIdy) then
					'前年実績
					agvalMeisaiTbl(3,apintIdy) = agvalDataTbl(1,apintIdx)
					'前年達成率
					if cCur(agvalMeisaiTbl(2,apintIdy)) <> 0 then
						'agvalMeisaiTbl(4,apintIdy) = Round(cCur(agvalDataTbl(1,apintIdx)) / cCur(agvalMeisaiTbl(2,apintIdy)) * 100,2)
						agvalMeisaiTbl(4,apintIdy) = formatnumber(cCur(agvalDataTbl(1,apintIdx)) / cCur(agvalMeisaiTbl(2,apintIdy)) * 100,2,0,0,0)
					end if
					'前年実績合計
					agvalMeisaiTbl(3,12) = cCur(agvalMeisaiTbl(3,12)) + cCur(agvalDataTbl(1,apintIdx))
					exit for
				end if
			next
		next
		
	case SQL_NG
		call csOutputLogTxt(err.number, "afGetJisseki(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","gaf240")	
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
'*  更新履歴　: 2001/10/23 Ver 1.0.0 版数を001とする  by 高松
'*			　: 2008/03/04 Rev 8.3.4 値引予算対応  by 大庭
'************************************************************************
	Dim apintIdx       '添字

	for apintIdx = 0 to 12 step 1
		
		'前年達成率
		if cCur(agvalMeisaiTbl(2,apintIdx)) <> 0 then
			'agvalMeisaiTbl(4,apintIdx) = Round(cCur(agvalMeisaiTbl(3,apintIdx)) / cCur(agvalMeisaiTbl(2,apintIdx)) * 100,2) 
			agvalMeisaiTbl(4,apintIdx) = formatnumber(cCur(agvalMeisaiTbl(3,apintIdx)) / cCur(agvalMeisaiTbl(2,apintIdx)) * 100,2,0,0,0) 
		end if
		'前年予算比
		if cCur(agvalMeisaiTbl(2,apintIdx)) <> 0 then
			'agvalMeisaiTbl(6,apintIdx) = Round(cCur(agvalMeisaiTbl(5,apintIdx)) / cCur(agvalMeisaiTbl(2,apintIdx)) * 100,2) 
			agvalMeisaiTbl(6,apintIdx) = formatnumber(cCur(agvalMeisaiTbl(5,apintIdx)) / cCur(agvalMeisaiTbl(2,apintIdx)) * 100,2,0,0,0) 
		end if
		'構成比
		if cCur(agvalMeisaiTbl(5,12)) <> 0 then
			'agvalMeisaiTbl(7,apintIdx) = Round(cCur(agvalMeisaiTbl(5,apintIdx)) / cCur(agvalMeisaiTbl(5,12)) * 100, 2)
			agvalMeisaiTbl(7,apintIdx) = formatnumber(cCur(agvalMeisaiTbl(5,apintIdx)) / cCur(agvalMeisaiTbl(5,12)) * 100, 2,0,0,0)  
		end if
		'前年予算
		if Request("rdoJyoken") = "1" then
			if cCur(len(agvalMeisaiTbl(2,apintIdx))) - 3 > 0 then
				agvalMeisaiTbl(2,apintIdx) = left(cCur(agvalMeisaiTbl(2,apintIdx)),cCur(len(agvalMeisaiTbl(2,apintIdx))) - 3)
			else
				agvalMeisaiTbl(2,apintIdx) = 0
			end if
		else
			agvalMeisaiTbl(2,apintIdx) = agvalMeisaiTbl(2,apintIdx)
		end if
		'前年実績
		if Request("rdoJyoken") = "1" then
			if cCur(len(agvalMeisaiTbl(3,apintIdx))) - 3 > 0 then
				agvalMeisaiTbl(3,apintIdx) = left(cCur(agvalMeisaiTbl(3,apintIdx)),cCur(len(agvalMeisaiTbl(3,apintIdx))) - 3)
			else
				agvalMeisaiTbl(3,apintIdx) = 0
			end if
		else
			agvalMeisaiTbl(3,apintIdx) = agvalMeisaiTbl(3,apintIdx)
		end if
		'当年予算
		if Request("rdoJyoken") = "1" then
			if cCur(len(agvalMeisaiTbl(5,apintIdx))) - 3 > 0 then
				agvalMeisaiTbl(5,apintIdx) = left(cCur(agvalMeisaiTbl(5,apintIdx)),cCur(len(agvalMeisaiTbl(5,apintIdx))) - 3)
			else
				agvalMeisaiTbl(5,apintIdx) = 0
			end if
		else
			agvalMeisaiTbl(5,apintIdx) = agvalMeisaiTbl(5,apintIdx)
		end if
		
		
		if Request("hidProcId") = "GAF244" and Request("rdoJyoken") = "1" then
			'前年割引予算比
			if ccur(agvalMeisaiTbl(9,apintIdx)) <> 0 then
				agvalMeisaiTbl(10,apintIdx) = FormatNumber(ccur(agvalMeisaiTbl(8,apintIdx)) / ccur(agvalMeisaiTbl(9,apintIdx)) * 100, 2,0,0,0) 
			end if 
		
			'当年値引予算
			agvalMeisaiTbl(8,apintIdx) = FormatNumber(ccur(agvalMeisaiTbl(8,apintIdx))/1000,1,,,0)
		
			'前年値引予算
			agvalMeisaiTbl(9,apintIdx) = FormatNumber(ccur(agvalMeisaiTbl(9,apintIdx))/1000,1,,,0)
		

		end if
		
	next
	
	'合計・構成比
	agvalMeisaiTbl(7,12) = "　"
	
end Sub
%>

<%
function afGetNenYosan()
'************************************************************************
'*  関数名　　: function afGetNenYosan() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の年間予算ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/23 Ver 001 版数を001とする  by 高松
'************************************************************************
	Dim apstrSQL       'ＳＱＬ文

	on error resume next
	
	afGetNenYosan = false

	'--*---*---ファイル検索--*---*---
	'SQL文作成
	if Request("rdoJyoken") = "1" then
		apstrSQL = "SELECT 金額 "
	else
		apstrSQL = "SELECT 客数 "
	end if
	apstrSQL = apstrSQL & "FROM A_年別売上予算F "
	apstrSQL = apstrSQL & "WHERE 企業CD = " & Session("wk_ComCD")
	apstrSQL = apstrSQL & " AND 店舗CD = " & aglngTenpoCd
	apstrSQL = apstrSQL & " AND 売上年度 = " & Request("selYear") 
	
	'データ取得
	afGetNenYosan = cfMkArraySearchData(apstrSQL,agvalDataCnt,agvalDataTbl,true)
	
	'--*---*---ＷＫ領域へデータ格納--*---*---
	select case afGetNenYosan
	case SQL_SUCCESS
		if Request("rdoJyoken") = "1" then
			agcurNenYosan = cCur(agvalDataTbl(0,0)) / 1000
		else
			agcurNenYosan = agvalDataTbl(0,0)
		end if
	case SQL_DATA_NONE
		agcurNenYosan = 0
	case SQL_NG
		agcurNenYosan = 0
		call csOutputLogTxt(err.number, "afGetNenYosan(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","gaf240")	
		call asDisplayMsg(99)
		exit function
	end select

	afGetNenYosan = true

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
'*  更新履歴　: 2001/10/23 Ver 001 版数を001とする  by 高松
'************************************************************************
	Dim apintIdx       '添字
	Dim apstrSQL       'ＳＱＬ文

	afGetHiritu = false

	'--*---*---ファイル検索---*---*---
	'SQL文作成
	apstrSQL = "SELECT "
	For apintIdx = 1 to 12 step 1
		if Request("rdoJyoken") = "1" then
			apstrSQL = apstrSQL & " 月金額比率" & apintIdx 
		else
			apstrSQL = apstrSQL & " 月客数比率" & apintIdx 
		end if
		if apintIdx <> 12 then
			apstrSQL = apstrSQL & ","
		else
			apstrSQL = apstrSQL & " "
		end if
	next
	apstrSQL = apstrSQL & "FROM M_月別売上比率,M_店舗 "
	apstrSQL = apstrSQL & "WHERE M_月別売上比率.企業CD = " & Session("wk_ComCD")
	apstrSQL = apstrSQL & " AND M_月別売上比率.業態CD = M_店舗.業態CD"
	apstrSQL = apstrSQL & " AND M_月別売上比率.年度 = " & Request("selYear")
	apstrSQL = apstrSQL & " AND M_月別売上比率.企業CD = M_店舗.企業CD"
	apstrSQL = apstrSQL & " AND M_店舗.店舗CD = " & aglngTenpoCd
	
	'データ取得
	afGetHiritu = cfMkArraySearchData(apstrSQL,agvalDataCnt,agvalDataTbl,true)
	
	'--*---*---ＷＫ領域へデータ格納---*---*---
	erase agvalHirituTbl
	
	redim agvalHirituTbl(12)
	
	select case afGetHiritu
	case SQL_SUCCESS
		agvalHirituCnt = agvalDataCnt
		agvalHirituTbl(12) = 0.00
		for apintIdx = 0 to 11 step 1
			'比率
			agvalHirituTbl(apintIdx) = agvalDataTbl(apintIdx,0)
			'比率合計
			agvalHirituTbl(12) = cCur(agvalHirituTbl(12)) + cCur(agvalDataTbl(apintIdx,0))
		next 
	case SQL_DATA_NONE
		agvalHirituCnt = 0
		for apintIdx = 0 to 12 step 1
			agvalHirituTbl(apintIdx) = 0.00
		next 
	case SQL_NG
		call csOutputLogTxt(err.number, "afGetHiritu(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","gaf240")	
		call asDisplayMsg(99)
		exit function		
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
Dim xTblWidth
Dim xColWidth

if Request("hidProcId") = "GAF244" and Request("rdoJyoken") = 1 then
	xTblWidth = "970px"
	xColWidth = "90px"
else
	xTblWidth = "700px"
	xColWidth = "100px"
end if

'HTML作成
%>
<body onload="afInnerHTML();">
	<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
		
		<table width="<%=xTblWidth%>"  height="26px" ALIGN="center" VALIGN="top" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = SELL_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
   		
   		<%for apintIdx = 0 to 11 step 1%>
		<tr>
			<td width="50px" height="26px" align="center" bgcolor="<%=SELL_TABLE_FIELD %>"><%=formatnumber(Right(agvalMeisaiTbl(1,apintIdx),2),0,-1,0,-1)%>月
				<input type="hidden" name="hidNengetudo" value="<%=agvalMeisaiTbl(1,apintIdx)%>"></td>
			<td width="<%=xColWidth%>" height="26px" align="right" bgcolor="<%=SELL_TABLE_FIELD %>"><font id="idZenYosan"><%=formatnumber(agvalMeisaiTbl(2,apintIdx),0,-1,0,-1)%></font></td>
			<td width="<%=xColWidth%>" height="26px" align="right" bgcolor="<%=SELL_TABLE_FIELD %>"><%=formatnumber(agvalMeisaiTbl(3,apintIdx),0,-1,0,-1)%></td>
			<td width="<%=xColWidth%>" height="26px" align="right" bgcolor="<%=SELL_TABLE_FIELD %>"><%=formatnumber(agvalMeisaiTbl(4,apintIdx),2,-1,0,0)%>%</td>
			<td width="<%=xColWidth%>" height="26px" align="right" bgcolor="<%=SELL_TABLE_FIELD %>">
				<input type="text" name="txtTouYosan"  maxlength=11 style="width:85px;height:20px;text-align:right" value="<%=formatnumber(agvalMeisaiTbl(5,apintIdx),0,-1,0,-1)%>"
					onBlur="afTouYosanProc(<%=apintIdx%>);" onfocus="this.focus();"></td>
			<td width="<%=xColWidth%>" height="26px" align="right" bgcolor="<%=SELL_TABLE_FIELD%>"><font id="idZenYosanhi"><%=formatnumber(agvalMeisaiTbl(6,apintIdx),2,-1,0,0)%>%</font></td>
			<td width="<%=xColWidth%>" height="26px" align="right" bgcolor="<%=SELL_TABLE_FIELD%>"><font id="idKoseihi"><%=formatnumber(agvalMeisaiTbl(7,apintIdx),2,-1,0,0)%>%</font></td>
			
			<%if Request("hidProcId") = "GAF244" and Request("rdoJyoken") = 1 then
				'値引予算
				%>
				<td width="110px" height="26px" align="right" bgcolor="<%=SELL_TABLE_FIELD%>"><font id="idZenNebikiYosan"><%=formatnumber(agvalMeisaiTbl(9,apintIdx),0,-1,0,-1)%></font></td>
				<td width="110px" height="26px" align="right" bgcolor="<%=SELL_TABLE_FIELD %>">
					<input type="text" name="txtNebikiYosan"  maxlength=11 style="width:100px;height:20px;text-align:right" value="<%=formatnumber(agvalMeisaiTbl(8,apintIdx),0,-1,0,-1)%>"
						onBlur="afNebikiYosanProc(<%=apintIdx%>);" onfocus="this.focus();"></td>
				<td width="100px" height="26px" align="right" bgcolor="<%=SELL_TABLE_FIELD%>"><font id="idZenNebikiYosanhi"><%=formatnumber(agvalMeisaiTbl(10,apintIdx),2,-1,0,0)%>%</font></td>
											
			<%end if%>
			
		<%next%>
		</tr>

		<input type="hidden" name="hidselYear" value="<%=Request("selYear")%>">
		<input type="hidden" name="hidrdoJyoken" value="<%=Request("rdoJyoken")%>">
		<input type="hidden" name="hidselTenpo" value="<%=aglngTenpoCd%>">
		<input type="hidden" name="hidtxtNenYosan" value="<%=Request("txtNenYosan")%>">
		<input type="hidden" name="hidProcId" value="<% =Request("hidProcId") %>">
		
		</table>
	</form>
	<form action="midashi.asp" method="POST" name="frmMidashi" onsubmit="return false" target="fraMidashi">
		<input type="hidden" name="hidrdoJyoken" value="<%=Request("rdoJyoken")%>">
		<input type="hidden" name="hidProcId" value="<% =Request("hidProcId") %>">
		<input type="hidden" name="hidSumZenYosan" value="<%=agvalMeisaiTbl(2,12)%>">
		<input type="hidden" name="hidSumZenJisseki" value="<%=agvalMeisaiTbl(3,12)%>">
		<input type="hidden" name="hidSumZenTasseiritu" value="<%=agvalMeisaiTbl(4,12)%>">
		<input type="hidden" name="hidSumTouYosan" value="<%=agvalMeisaiTbl(5,12)%>">
		<input type="hidden" name="hidSumZenYosanhi" value="<%=agvalMeisaiTbl(6,12)%>">
		<input type="hidden" name="hidSumKoseihi" value="<%=agvalMeisaiTbl(7,12)%>">
		<input type="hidden" name="hidSumNebikiYosan" value="<%=agvalMeisaiTbl(8,12)%>">
		<input type="hidden" name="hidSumZenNebikiYosan" value="<%=agvalMeisaiTbl(9,12)%>">
		<input type="hidden" name="hidSumZenNebikiYosanhi" value="<%=agvalMeisaiTbl(10,12)%>">
	</form>
	<form name="frmCommand" method="post" action="command.asp" target="fraCommand">
		<input type="hidden" name="hidKosinPhase" value="1">
		<%if agvalHirituCnt = 0 or agvalHirituTbl(12) = 0 then%>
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
'*  更新履歴　: 2001/10/04 Ver 1.0.0 版数を001とする  by 高松
'*			　: 2008/03/04 Rev 8.3.4 値引予算対応  by 大庭
'************************************************************************
	Dim apintRecCont     '
	Dim apcurYosan       '当月予算格納領域
	Dim apcurNebikiYosan '値引予算格納領域
	Dim apstrNengetudo   '年月度格納領域
	Dim apintIdx         '添字
	Dim apstrSQL         'ＳＱＬ文
	
	on error resume next

	afDataTouroku = false
	
	'--*---*---データ取得---*---*---
	apcurYosan = split(Request("txtTouYosan")," ")          '予算
	apstrNengetudo = split(Request("hidNengetudo"),",")     '年月度
	apcurNebikiYosan = split(Request("txtNebikiYosan")," ")
	
	'データベース接続
	call cfConnectDatabase
	
	'ﾄﾗﾝｻﾞｸｼｮﾝ
	objConn.BeginTrans		
	
	'---------------------------------------------A_月別売上予算Fへの登録更新処理
	for apintIdx = 0 to 11 step 1 
	
		'--*---*---データ検索---*---*---
		'SQL文作成
		apstrSQL = "SELECT 企業CD FROM A_月別売上予算F "
		apstrSQL = apstrSQL & "WHERE 企業CD = " & Session("wk_ComCD")
		apstrSQL = apstrSQL & " AND 店舗CD = " & Request("hidselTenpo")
		apstrSQL = apstrSQL & " AND 売上年月 = '" & trim(apstrNengetudo(apintIdx)) & "'"
		
		objRS.Open apstrSQL,objConn,3
		
		if err<>0 then
			'ﾛｰﾙﾊﾞｯｸ
			objConn.RollbackTrans	
			call csOutputLogTxt(err.number, "afDataTouroku(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","gaf240")
			'ﾒｯｾｰｼﾞ表示
			call asDisplayMsg(99)
			exit function
		end if
	
		if objRS.eof then
			'--*---*---登録処理---*---*---
			apstrSQL = "INSERT INTO A_月別売上予算F ("
			apstrSQL = apstrSQL & "企業CD,店舗CD,売上年月,売上年度,金額,値引金額,"
			apstrSQL = apstrSQL & "客数,売上件数,ﾕｰｻﾞID,更新日付"
			apstrSQL = apstrSQL & ") VALUES ("
			apstrSQL = apstrSQL & Session("wk_ComCD") & ","
			apstrSQL = apstrSQL & Request("hidselTenpo") & ","
			apstrSQL = apstrSQL & "'" & trim(apstrNengetudo(apintIdx)) & "',"
			apstrSQL = apstrSQL & Request("hidselYear") & ","
			if Request("hidrdoJyoken") = 1 then
				apstrSQL = apstrSQL & ccur(trim(apcurYosan(apintIdx))) * 1000 & ","
				if Request("hidProcId") <> "GAF244" then
					apstrSQL = apstrSQL & "0,"
				else
					apstrSQL = apstrSQL & ccur(trim(apcurNebikiYosan(apintIdx))) * 1000 & ","
				end if
				apstrSQL = apstrSQL & "0,"
			else
				apstrSQL = apstrSQL & "0,0,"
				apstrSQL = apstrSQL & ccur(trim(apcurYosan(apintIdx))) & ","
			end if
			apstrSQL = apstrSQL & "0,"
			apstrSQL = apstrSQL & "'" & Session("LogonID") & "',"
			apstrSQL = apstrSQL & "'" & cfSetDateTime() & "')"
			
			objConn.EXECUTE apstrSQL,apintRecCont
			
			if err<>0 then
				'ﾛｰﾙﾊﾞｯｸ
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "afDataTouroku(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","gaf240")	
				CALL csInsLog(1,apstrSQL,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				'ﾒｯｾｰｼﾞ表示
				call asDisplayMsg(99)
				exit function
			else
				CALL csInsLog(1,apstrSQL,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			end if
		else
			'--*---*---更新処理---*---*---
			apstrSQL = "UPDATE A_月別売上予算F SET "
			if Request("hidrdoJyoken") = 1 then
				apstrSQL = apstrSQL & "金額 = " & ccur(trim(apcurYosan(apintIdx))) * 1000 & ","
				if Request("hidProcId") = "GAF244" then
					apstrSQL = apstrSQL & "値引金額 = " & ccur(trim(apcurNebikiYosan(apintIdx))) * 1000 & ","
				end if
			else
				apstrSQL = apstrSQL & "客数 = " & ccur(trim(apcurYosan(apintIdx))) & ","
			end if
			apstrSQL = apstrSQL & "ﾕｰｻﾞID = '" & Session("LogonID") & "',"
			apstrSQL = apstrSQL & "更新日付 = '" & cfSetDateTime() & "' "
			apstrSQL = apstrSQL & "WHERE 企業CD = " & Session("wk_ComCD")
			apstrSQL = apstrSQL & " AND 店舗CD = " & Request("hidselTenpo")
			apstrSQL = apstrSQL & " AND 売上年月 = '" & trim(apstrNengetudo(apintIdx)) & "'"
			
			objConn.EXECUTE apstrSQL,apintRecCont
			
			if err<>0 then
				'ﾛｰﾙﾊﾞｯｸ
				objConn.RollbackTrans	
				call csOutputLogTxt(err.number, "afDataTouroku(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","gaf240")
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
	
	'---------------------------------------------A_年別売上予算Fへの登録更新処理
	'--*---*---データ検索---*---*---
	'SQL文作成
	apstrSQL = "SELECT 企業CD FROM A_年別売上予算F "
	apstrSQL = apstrSQL & "WHERE 企業CD = " & Session("wk_ComCD")
	apstrSQL = apstrSQL & " AND 店舗CD = " & Request("hidselTenpo")
	apstrSQL = apstrSQL & " AND 売上年度 = " & Request("hidselYear")
		
	objRS.Open apstrSQL,objConn,3
		
	if err<>0 then
		'ﾛｰﾙﾊﾞｯｸ
		objConn.RollbackTrans	
		'ﾒｯｾｰｼﾞ表示
		call asDisplayMsg(99)
		exit function
	end if
	
	if objRS.eof then
		'--*---*---登録処理---*---*---
		apstrSQL = "INSERT INTO A_年別売上予算F ("
		apstrSQL = apstrSQL & "企業CD,店舗CD,売上年度,金額,客数,"
		apstrSQL = apstrSQL & "売上件数,ﾕｰｻﾞID,更新日付"
		apstrSQL = apstrSQL & ") VALUES ("
		apstrSQL = apstrSQL & Session("wk_ComCD") & ","
		apstrSQL = apstrSQL & Request("hidselTenpo") & ","
		apstrSQL = apstrSQL & Request("hidselYear") & ","
		if Request("hidrdoJyoken") = 1 then
			apstrSQL = apstrSQL & cCur(Request("hidtxtNenYosan")) * 1000 & ","
			apstrSQL = apstrSQL & "0,"
		else
			apstrSQL = apstrSQL & "0,"
			apstrSQL = apstrSQL & cCur(Request("hidtxtNenYosan")) & ","
		end if
		apstrSQL = apstrSQL & "0,"
		apstrSQL = apstrSQL & "'" & Session("LogonID") & "',"
		apstrSQL = apstrSQL & "'" & cfSetDateTime() & "')"
			
		objConn.EXECUTE apstrSQL,apintRecCont
			
		if err<>0 then
			'ﾛｰﾙﾊﾞｯｸ
			objConn.RollbackTrans	
			call csOutputLogTxt(err.number, "afDataTouroku(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","gaf240")	
			CALL csInsLog(1,apstrSQL,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			'ﾒｯｾｰｼﾞ表示
			call asDisplayMsg(99)
			exit function
		else
			CALL csInsLog(1,apstrSQL,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if
	else
		'--*---*---更新処理---*---*---
		apstrSQL = "UPDATE A_年別売上予算F SET "
		if Request("hidrdoJyoken") = 1 then
			apstrSQL = apstrSQL & "金額 = " & cCur(Request("hidtxtNenYosan")) * 1000 & ","
		else
			apstrSQL = apstrSQL & "客数 = " & cCur(Request("hidtxtNenYosan")) & ","
		end if
		apstrSQL = apstrSQL & "ﾕｰｻﾞID = '" & Session("LogonID") & "' , "
		apstrSQL = apstrSQL & "更新日付 = '" & cfSetDateTime() & "' "
		apstrSQL = apstrSQL & "WHERE 企業CD = " & Session("wk_ComCD")
		apstrSQL = apstrSQL & " AND 店舗CD = " & Request("hidselTenpo")
		apstrSQL = apstrSQL & " AND 売上年度 = " & Request("hidselYear")
			
		objConn.EXECUTE apstrSQL,apintRecCont
			
		if err<>0 then
			'ﾛｰﾙﾊﾞｯｸ
			objConn.RollbackTrans	
			call csOutputLogTxt(err.number, "afDataTouroku(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","gaf240")	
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
'*  更新履歴　: 2001/10/04 Ver 1.0.0 版数を001とする  by 高松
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
'*  更新履歴　: 2001/10/04 Ver 1.0.0 版数を001とする  by 高松
'*			　: 2008/03/04 Rev 8.3.4 値引予算対応  by 大庭
'************************************************************************
dim apIdx               '添字
dim apIdy               '添字
dim apstrData           ' 

%>
<script Language="JavaScript">
<!--

var xIdx;                            //添字
var xWkData;                         //ＷＫ領域
var xLen;                            //Ｌｅｎｇｔｈ
var xStr;                            //文字格納領域
var xaryMeisaiTbl = new Array(12);   //明細テーブル
var xaryHirituTbl = new Array(12);   //比率テーブル

	
	//明細テーブル確保
	for (xIdx = 0; xIdx<=12; xIdx++){
		xaryMeisaiTbl[xIdx] = new Array(10);
	}
	<%
	for apIdx = 0 to 10 step 1
		for apIdy = 0 to 12 step 1
			apstrData = agvalMeisaiTbl(apIdx,apIdy)
			%>
				xaryMeisaiTbl[<%=apIdx%>][<%=apIdy%>] = "<%=apstrData%>";
			<%
		next
	next
	%>
	
	//比率テーブル確保
	<%
	for apIdx = 0 to 12 step 1
		apstrData = agvalHirituTbl(apIdx)
	%>
		xaryHirituTbl[<%=apIdx%>] = "<%=apstrData%>";
	<%
	next
	%>
	
//初期画面処理
function afInnerHTML(){
	var xYosanhi;
	var xNenYosan;
	
	//検索画面に前年予算合計・当年予算合計・年間予算を反映
	parent.fraKensaku.document.frmKensaku.txtNenYosan.value=cfChgNumToStr(<%=agcurNenYosan%>,1);  //年間予算
	xNenYosan = Number(cfChgStrToNum(parent.fraKensaku.document.frmKensaku.txtNenYosan.value));
	parent.fraKensaku.document.frmKensaku.hidSumZenYosan.value=xaryMeisaiTbl[2][12];            //前年予算合計
	parent.fraKensaku.document.frmKensaku.hidSumTouYosan.value=xaryMeisaiTbl[5][12];            //当年予算合計
	parent.fraKensaku.document.frmKensaku.hidSumNebikiYosan.value=xaryMeisaiTbl[8][12];         //値引予算合計
	xWkData = "(";
	xStr = cfChgNumToStr((Number(xaryMeisaiTbl[5][12]) - Number(xNenYosan)),1);
	xLen = 12- Number(xStr.length);
	for (xIdx = 1; xIdx<=xLen; xIdx++){
		xWkData = xWkData + " ";
	}
	xWkData = xWkData + cfChgNumToStr((Number(xaryMeisaiTbl[5][12]) - Number(xNenYosan)),1);
	xWkData = xWkData + ")";
	parent.fraKensaku.idNenYosanhi.innerText = xWkData;
	if (Number(xNenYosan) == 0){
		xWkData = "(   0.0%)"
	}else{
		xWkData = "("
		xStr = cfFmtPoint(String(Number(Math.round(Number(xaryMeisaiTbl[5][12]) / Number(xNenYosan) * 100 * 10)) / 10),1)
		xStr =  String(xStr);
		xLen = 6 - Number(xStr.length);
		for (xIdx = 1; xIdx<=xLen; xIdx++){
			xWkData = xWkData + " ";
		}
		xWkData = xWkData + xStr + "%)";
	}
	parent.fraKensaku.idNenYosanRitu.innerText = xWkData;
	
	//フォーカス設定
	frmMeisai.txtTouYosan[0].focus();
	frmMeisai.txtTouYosan[0].select();
	
	frmMidashi.submit();
	frmCommand.submit();

}

//---*---*---当月予算よりポインタを失った時の処理---*---*---
function afTouYosanProc(xRow){
	
	//当年予算のチェック処理
	if (frmMeisai.txtTouYosan[xRow].value == ''){frmMeisai.txtTouYosan[xRow].value = 0;}
	xWkData = frmMeisai.txtTouYosan[xRow].value;
	if (csFuncToHankaku(document.frmMeisai.txtTouYosan[xRow])==false){return false;}
	frmMeisai.txtTouYosan[xRow].value = cfChgStrToNum(frmMeisai.txtTouYosan[xRow].value);
	if (frmMeisai.txtTouYosan[xRow].value == 'null'){frmMeisai.txtTouYosan[xRow].value = xWkData;alert("正しい値を入力して下さい");frmMeisai.txtTouYosan[xRow].focus();return false;}
	if (frmMeisai.txtTouYosan[xRow].value>999999999){alert("９桁以上の入力はできません");frmMeisai.txtTouYosan[xRow].focus();return false;}
	if (csFuncIsBlank(document.frmMeisai.txtTouYosan[xRow],"当年予算")==false){return false;}
	if (csFuncIsNumeric2(document.frmMeisai.txtTouYosan[xRow],9,0)==false){return false;}
	if (frmMeisai.txtTouYosan[xRow].value<0){alert("０以上を入力して下さい");frmMeisai.txtTouYosan[xRow].focus();return false;}
	
	//編集処理
	afHensyuProc();
	
	//当年予算の編集
	cfFormatNumber(frmMeisai.txtTouYosan[xRow],9,0,1,false);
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
	for (xIdx = 0; xIdx<=11; xIdx++){
		xSumNebikiYosan = Number(xSumNebikiYosan) + Number(cfChgStrToNum(frmMeisai.txtNebikiYosan[xIdx].value));
	}
	parent.fraMidashi.idSumNebikiYosan.innerText = cfChgNumToStr(Number(xSumNebikiYosan),1);

	//前年値引予算比の算出
	//for (xIdx = 0; xIdx<=11; xIdx++){
		if (xaryMeisaiTbl[9][xRow] == 0){
			xWkData = "0.00";
		}else{
			xWkData = Math.round(Number(cfChgStrToNum(frmMeisai.txtNebikiYosan[xRow].value)) / Number(xaryMeisaiTbl[9][xRow]) * 100 * 100);
			xWkData =  Number(xWkData) / 100;
		}
		idZenNebikiYosanhi[xRow].innerText = cfFmtPoint(String(xWkData),2) + "%";
	//}

	//合計前年値引予算比
	if (Number(xaryMeisaiTbl[9][12]) == 0){
		xWkData = "0.00";
	}else{
		xWkData = Math.round(Number(xSumNebikiYosan) / Number(xaryMeisaiTbl[9][12]) * 100 * 100);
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
	for (xIdx = 0; xIdx<=11; xIdx++){
		if (frmMeisai.txtTouYosan[xIdx].value == ''){frmMeisai.txtTouYosan[xIdx].value = 0;}
		xWkData = frmMeisai.txtTouYosan[xIdx].value;
		if (csFuncToHankaku(document.frmMeisai.txtTouYosan[xIdx])==false){return false;break;}
		frmMeisai.txtTouYosan[xIdx].value = cfChgStrToNum(frmMeisai.txtTouYosan[xIdx].value);
		if (frmMeisai.txtTouYosan[xIdx].value == 'null'){frmMeisai.txtTouYosan[xIdx].value = xWkData;alert("正しい値を入力して下さい");frmMeisai.txtTouYosan[xIdx].focus();return false;}
		if (frmMeisai.txtTouYosan[xIdx].value>999999999){alert("９桁以上の入力はできません");frmMeisai.txtTouYosan[xIdx].focus();return false;break;}
		if (csFuncIsBlank(document.frmMeisai.txtTouYosan[xIdx],"当年予算")==false){return false;break;}
		if (csFuncIsNumeric2(document.frmMeisai.txtTouYosan[xIdx],9,0)==false){return false;break;}
		if (frmMeisai.txtTouYosan[xIdx].value<0){alert("０以上を入力して下さい");frmMeisai.txtTouYosan[xIdx].focus();return false;break;}
	
		<%if Request("hidProcId") = "GAF244" and Request("hidrdoJyoken") = 1 then%>
		if (afNebikiYosanProc(xIdx)== false){return false;break;}
		<%end if%>
	}
	
	//編集処理
	afHensyuProc();
	
	//当年予算の編集
	for (xIdx = 0; xIdx<=11; xIdx++){
		cfFormatNumber(frmMeisai.txtTouYosan[xIdx],9,0,1,false);
	}
}

//---*---*---当年予算の合計と前年予算比と構成比の算出・年間予算に反映---*---*---
function afHensyuProc(){
	var xSumTouYosan;   //合計当月予算比格納領域
	var xYosanhi;       //予算比格納領域
	var xNenYosan;      //年間予算
	
	//合計当年予算の算出
	xSumTouYosan = 0;
	for (xIdx = 0; xIdx<=11; xIdx++){
		xSumTouYosan = Number(xSumTouYosan) + Number(cfChgStrToNum(frmMeisai.txtTouYosan[xIdx].value));
	}
	parent.fraMidashi.idSumTouYosan.innerText = cfChgNumToStr(Number(xSumTouYosan),1);
	
	//前年予算比・構成比の算出
	for (xIdx = 0; xIdx<=11; xIdx++){
		if (xaryMeisaiTbl[2][xIdx] == 0){
			xWkData = "0.00";
		}else{
			xWkData = Math.round(Number(cfChgStrToNum(frmMeisai.txtTouYosan[xIdx].value)) / Number(xaryMeisaiTbl[2][xIdx]) * 100 * 100);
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
	if (Number(xaryMeisaiTbl[2][12]) == 0){
		xWkData = "0.00";
	}else{
		xWkData = Math.round(Number(xSumTouYosan) / Number(xaryMeisaiTbl[2][12]) * 100 * 100);
		xWkData =  Number(xWkData) / 100;
	}
	xWkData = cfFmtPoint(String(xWkData),2) + "%";
	parent.fraMidashi.idSumZenYosanhi.innerText = xWkData;
	
	//検索画面に前年予算合計・当年予算合計・年間予算を反映
	xNenYosan = Number(cfChgStrToNum(parent.fraKensaku.document.frmKensaku.txtNenYosan.value));
	parent.fraKensaku.document.frmKensaku.hidSumZenYosan.value=xaryMeisaiTbl[2][12];      //前年予算合計
	parent.fraKensaku.document.frmKensaku.hidSumTouYosan.value=xSumTouYosan;              //当年予算合計
	xWkData = "(";
	xStr = cfChgNumToStr((Number(xSumTouYosan) - Number(xNenYosan)),1);
	xLen = 12- Number(xStr.length);
	for (xIdx = 1; xIdx<=xLen; xIdx++){
		xWkData = xWkData + " ";
	}
	xWkData = xWkData + cfChgNumToStr((Number(xSumTouYosan) - Number(xNenYosan)),1);
	xWkData = xWkData + ")";
	parent.fraKensaku.idNenYosanhi.innerText = xWkData;
	if (Number(xNenYosan) == 0){
		xWkData = "(   0.0%)"
	}else{
		xWkData = "("
		xStr = cfFmtPoint(String(Number(Math.round(Number(xSumTouYosan) / Number(xNenYosan) * 100 * 10)) / 10),1)
		xStr =  String(xStr);
		xLen = 6 - Number(xStr.length);
		for (xIdx = 1; xIdx<=xLen; xIdx++){
			xWkData = xWkData + " ";
		}
		xWkData = xWkData + xStr + "%)";
	}
	parent.fraKensaku.idNenYosanRitu.innerText = xWkData;
}

//---*---*---更新処理開始---*---*---
function afKosinProc(){
	//チェック処理
	if (afCheckProc() == false){return false;}
	
	//年間予算取得
	frmMeisai.hidtxtNenYosan.value = cfChgStrToNum(parent.fraKensaku.document.frmKensaku.txtNenYosan.value);
	
	//更新確認メッセージ表示
	<%if Request("hidProcId") = "GAF244" and Request("rdoJyoken") = 1 then%>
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

//---*---*---年予算振分処理---*---*---
function afYosanFuriwake(){
	var xSum1;                        //合計
	var xMaxHiritu;                   //最大比率
	var xaryData = new Array(11);	  //配分後のデータ
	var xNenYosan;                    //年間予算
	var xSa;						  //年間予算と当年予算との差
	var xBaseHiritu;				  //基準比率
	
	
	//年予算取得
	xNenYosan = Number(cfChgStrToNum(parent.fraKensaku.document.frmKensaku.txtNenYosan.value))
	
	//①年予算振分処理確認メッセージ表示
	if (parent.fraMidashi.idSumTouYosan.innerText != 0){
		if (confirm("当年度には既に入力数値がありますが、年予算振分処理をしてよろしいですか？")){
		}else{
			return;
		}
	}	
	
	//②年間予算を売上比率に従って配分する
	xSum1 = 0;
	xMaxHiritu = 0.00;
	for (xIdx = 0; xIdx<=11; xIdx++){
		//配分(四捨五入後)
		if (Number(xaryHirituTbl[12])==0){
			xaryData[xIdx] = 0;
		}else{
			xaryData[xIdx] = Math.round(Number(xNenYosan) * Number(xaryHirituTbl[xIdx]) / Number(xaryHirituTbl[12]) * 100 / 100);
		}
		//合計(四捨五入後)
		xSum1 = Number(xSum1) + Number(xaryData[xIdx]);
		//最大比率
		if (Number(xMaxHiritu) < Number(xaryHirituTbl[xIdx])){
			xMaxHiritu = xaryHirituTbl[xIdx];
		}
	}
	
	//合計と当年予算が一致した場合、当年予算にセットして終了
	if (xSum1 == xNenYosan){
		for (xIdx = 0; xIdx<=11; xIdx++){
			frmMeisai.txtTouYosan[xIdx].value = xaryData[xIdx];
			cfFormatNumber(frmMeisai.txtTouYosan[xIdx],9,0,1,false);
		}
		return;
	}
	
	//③年間予算との差が０になるまで、当年予算に１ずつ加算or減算
	xBaseHiritu = Number(xMaxHiritu);
	xSa = Number(xNenYosan) - Number(xSum1);
	while (Number(xSa) != 0){
		//基準比率の場合、１ずつ加算or減算
		for (xIdx = 0; xIdx<=11; xIdx++){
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
		for (xIdx = 0; xIdx<=11; xIdx++){
			if (Number(xMaxHiritu) > Number(xaryHirituTbl[xIdx]) && Number(xBaseHiritu) < Number(xaryHirituTbl[xIdx])){
				xBaseHiritu = Number(xaryHirituTbl[xIdx]);
			}
		}
		xMaxHiritu = Number(xBaseHiritu);
	}
	
	//当年予算にセットして終了
	for (xIdx = 0; xIdx<=11; xIdx++){
		frmMeisai.txtTouYosan[xIdx].value = xaryData[xIdx];
		cfFormatNumber(frmMeisai.txtTouYosan[xIdx],9,0,1,false);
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