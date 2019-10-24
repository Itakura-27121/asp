<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/cTime.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<!--#INCLUDE FILE="javacreate.asp"-->
<!--#INCLUDE FILE="update_new.asp"-->
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/01/16 Ver 001 版数を001とする  by 山村
'*                : 2007/02/14 Rev7.2.14 新勤怠対応 by 安倍
'*  　　　　　　　: Rev 11.10.4 警告条件・休憩などを追加 by 神田
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GE_STYLESHEET %>">
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
</head>

<%
	'◆ 変数宣言 ◆
	Dim aglngKigyoCd			'引継企業CD
	Dim agstrKaisiTime			'開始時間
	Dim agintBunseki			'分析時間単位
	
	'検索部
	Dim apintKensakuJouken		'検索条件(1:年月日別 2:従業員別)
	Dim aglngSelTenpoCd			'選択店舗
	Dim aglngSelBusyoCd			'選択部署
	Dim agstrDateFrom			'検索日付From			
	Dim agstrDateTo				'検索日付To		
	Dim aglngSyainCd			'従業員CD
	Dim agstrSyainNm			'氏名
	Dim apstrKanriKubun			'管理区分(配列)
	Dim apstrTimeFrom			'時間指定From
	Dim apstrTimeTo				'時間指定To
	Dim apstrWorkTimeFrom		'労働時間From
	Dim apstrWorkTimeTo			'労働時間To
	Dim apstrRestTime			'休憩時間
	Dim apstrShiftRest			'休憩加味するか(0:加味しない / 1:加味する)
	
	Dim apstrSessionId			'SESSIONID
	Dim apstrCreateDate			'ﾜｰｸ作成日時
	Dim agstrTblData()			'検索結果データ
	Dim aglngDataCnt			'検索データ総数
	Dim agstrResultFlg			'検索結果フラグ
	Dim agstrShiftData()		'シフトデータ
	Dim agstrHaichiF()			'人員配置F,申請F
	Dim agstrHaichiCnt			'件数
	Dim agstrJinin()			'必要人員数
	Dim agintJininCnt			'件数
	Dim agintNisu				'出勤日数
	Dim agcurRoudoTime			'労働時間
	Dim agintSort				'ソート順
	Dim apintTotalWorkTime		'総労働時間
	Dim apintTotalJinkenhi		'人件費(総合計)
	Dim apintJinkenhiritu		'人件費率
	Dim aplngAlertCount			'警告条件データ総数
	Dim apstrAlertData()		'警告条件データ
	Dim apstrFirstShainCd		'初期検索時の社員CD

	Dim agintPhase				'ﾌｪｰｽﾞ(1:再計算 2:更新 3:従業員追加)
	
	'取得データ列インデックス
	Const COLIDX_SYAINCD = 0	'社員CD
	Const COLIDX_SYAINNM = 1	'氏名
	Const COLIDX_SYAINKBN = 2	'社員区分
	Const COLIDX_KINMUKBN = 3	'勤務区分
	Const COLIDX_ROUDOTIME = 4	'労働時間
	Const COLIDX_STARTTIME = 5	'開始時間(従業員マスタ)
	Const COLIDX_ENDTIME = 6	'終了時間(従業員マスタ)
	Const COLIDX_TENPO = 7		'店舗(従業員マスタ)
	Const COLIDX_BUSYO = 8		'部署(従業員マスタ)
	Const COLIDX_DATE = 9		'日付
	Const COLIDX_LEFTTIME = 10	'ﾀｲﾑﾃｰﾌﾞﾙ最左列
	Const COLIDX_LASTCOL = 105	'最終行

	'シフトカラー
	Const COLOR_SHIFT = "red"
	Const COLOR_SHIFT_TENPO = "blue"
	Const COLOR_SHIFT_OUEN = "orange"
	Const COLOR_YOTEI = "CornflowerBlue"
	Const COLOR_YOTEI_TENPO = "pink"
	Const COLOR_YOTEI_OUEN = "Gold"
	Const COLOR_NULL = "white"
	Const COLOR_B_YOTEI = "LightSteelBlue"
	Const COLOR_B_SHIFT = "PaleGreen"
	
	'警告色
	Const P_CON_BGCOLOR_ALERT   = "red"		'警告条件該当者(背景色)
	Const P_CON_FONTCOLOR_ALERT = "white"	'警告条件該当者(文字色)
	
	'シフトフラグ
	Const CON_JIBUSYO = "1"		'自部署
	Const CON_JITENPO = "2"		'自店舗応援(労働時間に含む)
	Const CON_OUEN = "3"		'応援行(労働時間に含まない)


	'メイン
	Call asMain()
		
	'DB接続解除
	Call cfCloseDatabase()



Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/16 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrTemp()
Dim apintTemp
Dim apstrSQL

	'セッションチェック
	If Not cfSessionChk Then Exit Sub

	'DB接続
	If Not(cfConnectDatabase()) Then
		Call asDispHTML(99)
		Exit Sub
	End If

	'引継企業CD
	aglngKigyoCd = Session("wk_ComCD")
	'検索条件
	apintKensakuJouken = Request("radKensakuJyouken")
	'選択店舗
	aglngSelTenpoCd = Request("selTenpo")
	'選択店舗
	aglngSelBusyoCd = Request("selBusyo")
	'従業員
	aglngSyainCd = Request("txtSyainCd")
	'対象日付の取得
	agstrDateFrom = Request("hidDateFrom")
	agstrDateTo   = Request("hidDateTo")
	'ｿｰﾄ順
	agintSort = Request("hidSort")
	'管理区分
	If Request("selKanriKubun") = "" Then
		apstrKanriKubun = ""
	Else
		If InStr(1,Request("selKanriKubun"),"NOSELECT") <> 0 Then
		'選択無しが含まれている場合
			apstrKanriKubun = ""
		Else
			apstrKanriKubun = Split(Request("selKanriKubun"),",")
		End If
	End If
	'時間指定
	apstrTimeFrom = Request("txtTimeFrom")
	apstrTimeTo   = Request("txtTimeTo")
	'労働時間
	apstrWorkTimeFrom = Request("txtWorkTimeFrom")
	apstrWorkTimeTo   = Request("txtWorkTimeTo")
	'休憩時間
	apstrRestTime = Request("txtRestTime")
	'ｼﾌﾄ可能時間
	apstrShiftRest = Request("hidShiftRestCheck")

	'ﾌｪｰｽﾞ
	agintPhase = Request("hidPhase")

	'SESSIONID
	If Trim(Request("hidSessionId")) = "" Then
		apstrSessionId = Session.SessionID
	Else
		apstrSessionId = Trim(Request("hidSessionId"))
	End If
	'作成日時
	If Trim(Request("hidCreateDate")) = "" Then
		apstrCreateDate = cfSetDatetime()
	Else
		apstrCreateDate = Trim(Request("hidCreateDate"))
	End If

	'初期検索時の社員CD
	apstrFirstShainCd = Request("hidFirstShainCd")


	'開始時間取得
    apstrSQL = "SELECT 開始時間,分析時間単位 FROM M_ｼﾌﾄ基本 "
    apstrSQL = apstrSQL & " WHERE 企業CD=" & aglngKigyoCd 
	Select Case cfMkArraySearchData(apstrSQL,apintTemp,apstrTemp,False)
	    Case SQL_SUCCESS
	        agstrKaisiTime = Left(apstrTemp(0,0),2)
	        agintBunseki   = Cint(apstrTemp(1,0))
	    Case SQL_DATA_NONE
			Call asDispHTML(2)
			Exit Sub
	    Case SQL_NG
			Call csOutputLogTxt(err.number, "asMain(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error",Session("PROCID"))
			Call asDispHTML(99)
	        Exit Sub
    End Select

    If aglngSyainCd <> "" Then
		'社員名を取得
		If Not(afGetDat_SyainName()) Then Exit Sub
	End If

	'◆◆◆ワークデータ更新処理◆◆◆
	If CStr(agintPhase) <> "" Then
		'更新データの作成
		If Not(afGetData()) Then Exit Sub
		If Not(afUpdData()) Then Exit Sub
	End If

	'◆◆◆データ更新処理◆◆◆
	If CStr(agintPhase) = "2" Then
		'ﾜｰｸ登録処理
		Select Case Cint(apintKensakuJouken)
			Case 1
				If Not(afGetData_ShiftSF()) Then Exit Sub
			Case 2
				If Not(afSetData_Jugyoin()) Then Exit Sub
		End Select
		'更新処理
		If Not(afKoushinData()) Then Exit Sub
		Call asDispHTML(11)
		Exit Sub
	End If

	'◆◆◆明細データ取得処理◆◆◆
	Select Case Cint(apintKensakuJouken)
		Case 1
		'日別(表示)
			'検索データ取得
			If Not(afGetData_ShiftSF()) Then Exit Sub
			Call afSetData()
			
			'ﾍｯﾀﾞｰ情報取得
			If Not afGetTotalData() Then Exit Sub

			'警告条件情報取得
			If Not afGetAlertData() Then Exit Sub

			'HTML作成
			Call asEditHTML()
		Case 2
		'従業員別(表示)
			'検索データ取得
			If Not(afSetData_Jugyoin()) Then Exit Sub

			'ﾍｯﾀﾞｰ情報取得
			If Not afGetTotalData() Then Exit Sub

			'警告条件情報取得
			If Not afGetAlertData() Then Exit Sub

			'HTML作成
			Call asEditHTML_Jugyoin()
	End Select
	
	
End Sub

sub afSetData()
'************************************************************************
'*  関数名　　: afSetData() 
'*  版数　　　: 001
'*  機能概要　: データの作成(日別)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/22 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xIdx
Dim xIdx2
Dim xColFrom
Dim xColTo
Dim xValue

	Redim Preserve agstrShiftData(COLIDX_LASTCOL,aglngDataCnt*2)
	
	for xIdx=0 to aglngDataCnt - 1
		agstrShiftData(COLIDX_SYAINCD,xIdx*2)   = agstrTblData(COLIDX_SYAINCD,xIdx)		'従業員CD
		agstrShiftData(COLIDX_SYAINNM,xIdx*2)   = agstrTblData(COLIDX_SYAINNM,xIdx)		'氏名
		agstrShiftData(COLIDX_SYAINKBN,xIdx*2)  = agstrTblData(COLIDX_SYAINKBN,xIdx)	'従業員区分
		agstrShiftData(COLIDX_KINMUKBN,xIdx*2)  = agstrTblData(COLIDX_KINMUKBN,xIdx)	'勤務区分
		agstrShiftData(COLIDX_ROUDOTIME,xIdx*2) = agstrTblData(COLIDX_ROUDOTIME,xIdx)	'労働時間
		agstrShiftData(COLIDX_TENPO,xIdx*2)     = agstrTblData(COLIDX_TENPO,xIdx)		'店舗CD(所属)
		agstrShiftData(COLIDX_BUSYO,xIdx*2)     = agstrTblData(COLIDX_BUSYO,xIdx)		'部署CD(所属)
		
		if agstrTblData(COLIDX_STARTTIME,xIdx) <> "" _
		   and cstr(agstrShiftData(COLIDX_TENPO,xIdx*2)) = cstr(aglngSelTenpoCd) _
		   and (aglngSelBusyoCd = "NOSELECT" _
		        or (aglngSelBusyoCd <> "NOSELECT" _
		            and cstr(agstrShiftData(COLIDX_BUSYO,xIdx*2)) = cstr(aglngSelBusyoCd) _
		            ) _
		        ) then
			'申請Fがない場合は出勤可能時間を設定
			xColFrom = cfGetCol(agstrTblData(COLIDX_STARTTIME,xIdx),afTime(agstrKaisiTime),COLIDX_LEFTTIME)
			xColTo   = cfGetCol(agstrTblData(COLIDX_ENDTIME,xIdx),afTime(agstrKaisiTime),COLIDX_LEFTTIME)
			call cfSetTimeTbl2(xColFrom,xColTo,agstrShiftData,"1",xIdx*2,COLIDX_LEFTTIME)
			'休憩加味するかどうか
			If apstrShiftRest = "1" Then
			'休憩加味する
				If agstrTblData(9,xIdx) <> "" And agstrTblData(10,xIdx) <> "" Then
				'ﾀｲﾑﾃｰﾌﾞﾙに休憩時間の範囲をｸﾘｱする
					xColFrom = cfGetCol(agstrTblData(9,xIdx),afTime(agstrKaisiTime),COLIDX_LEFTTIME)
					xColTo   = cfGetCol(agstrTblData(10,xIdx),afTime(agstrKaisiTime),COLIDX_LEFTTIME)
					Call cfSetTimeTbl2(xColFrom,xColTo,agstrShiftData,"0",xIdx*2,COLIDX_LEFTTIME)
				End If
			End If
		end if
	next
	'シフトフラグ設定
	xIdx = 0
	Do until xIdx > agstrHaichiCnt - 1	
		for xIdx2=0 to aglngDataCnt - 1
			'従業員CD比較
			if clng(agstrShiftData(COLIDX_SYAINCD,xIdx2*2)) = clng(agstrHaichiF(COLIDX_SYAINCD,xIdx)) then
				xColFrom = cfGetCol(agstrHaichiF(3,xIdx),afTime(agstrKaisiTime),COLIDX_LEFTTIME)	'開始列
				xColTo   = cfGetCol(agstrHaichiF(4,xIdx),afTime(agstrKaisiTime),COLIDX_LEFTTIME)	'終了列
				'選択部署チェック
				if aglngSelBusyoCd="NOSELECT" then
					'店舗CD比較
					if cstr(agstrHaichiF(1,xIdx))=cstr(aglngSelTenpoCd) then
						'部署CD比較
						if cstr(agstrHaichiF(2,xIdx))=cstr(agstrShiftData(COLIDX_BUSYO,xIdx2*2)) then
							xValue = CON_JIBUSYO	'自部署
						else
							xValue = CON_JITENPO	'他部署応援(自店舗)
						end if
					else
						xValue = CON_OUEN	'他店舗応援
					end if
				else
					'店舗CD・部署CD比較
					if cstr(agstrHaichiF(1,xIdx))=cstr(aglngSelTenpoCd) and _
					   cstr(agstrHaichiF(2,xIdx))=cstr(aglngSelBusyoCd) then
						xValue = CON_JIBUSYO	'自部署
					else
						if cstr(agstrHaichiF(1,xIdx))=cstr(aglngSelTenpoCd) then
							xValue = CON_JITENPO	'他部署応援(自店舗)
						else
							xValue = CON_OUEN		'他店舗応援
						end if
					end if
				end if
				'ﾀｲﾑﾃｰﾌﾞﾙ設定				 
				call cfSetTimeTbl2(xColFrom,xColTo,agstrShiftData,xValue,xIdx2*2+agstrHaichiF(5,xIdx),COLIDX_LEFTTIME)
				exit for
			end if
		next
		xIdx = xIdx + 1		
	Loop
		
end sub

function afSetData_Jugyoin()
'************************************************************************
'*  関数名　　: afSetData_Jugyoin() 
'*  版数　　　: 001
'*  機能概要　: データの作成(従業員別)
'*  引数　　　: 無し
'*  戻り値　　: true:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2001/01/25 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xIdx
Dim xIdx2
Dim xRow
Dim xColFrom
Dim xColTo
Dim xValue
Dim xTempDay
Dim apstrSQL
Dim apstrTemp

	afSetData_Jugyoin = False	'初期化
	
	agintNisu = 0
	agcurRoudoTime = 0
	xTempDay = agstrDateFrom
	xRow = 0
	Do 
		'◆◆曜日・祝日を取得◆◆
		apstrSQL = "SELECT 年月日 FROM M_祝祭日 "
		apstrSQL = apstrSQL & " WHERE 年月日='" & xTempDay & "'"
		Select Case cfGetSearchData(apstrSQL,apstrTemp,False)
			Case SQL_SUCCESS
				apstrTemp = 7
			Case SQL_DATA_NONE
				apstrTemp = Weekday(xTempDay) - 1
			Case SQL_NG
				Call csOutputLogTxt(err.number, "afSetData_Jugyoin(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error",Session("PROCID"))
				Call asDispHTML(99)
				Exit Function
		End Select

		'◆◆対象社員取得◆◆
		apstrSQL = "SELECT M_社員.社員CD"
		apstrSQL = apstrSQL & ",氏名"
		apstrSQL = apstrSQL & ",CASE WHEN 社員区分=0 THEN '社' ELSE CASE WHEN 社員区分=1 THEN 'Ｐ' ELSE 'Ａ' END END AS 区分"
		apstrSQL = apstrSQL & ",CASE WHEN W_自配置.勤務区分 IS NULL THEN CASE WHEN W_他配置.勤務区分 IS NULL THEN NULL ELSE W_他配置.勤務区分 END ELSE W_自配置.勤務区分 END AS 勤務区分"
		apstrSQL = apstrSQL & ",CASE WHEN 自労働=0 THEN NULL ELSE 自労働 END AS 労時間"
		apstrSQL = apstrSQL & ",CASE WHEN W_自申請.勤務区分 IS NULL AND W_他申請.勤務区分 IS NULL THEN 出勤時間開始" & apstrTemp & " ELSE '' END AS 出勤"
		apstrSQL = apstrSQL & ",CASE WHEN W_自申請.勤務区分 IS NULL AND W_他申請.勤務区分 IS NULL THEN 出勤時間終了" & apstrTemp & " ELSE '' END AS 退勤"
		apstrSQL = apstrSQL & ",CASE WHEN 新店舗開始日 <= '" & xTempDay & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END 店舗"
		apstrSQL = apstrSQL & ",CASE WHEN 新店舗開始日 <= '" & xTempDay & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END 部署"
		apstrSQL = apstrSQL & ",CASE WHEN W_自申請.勤務区分 IS NULL AND W_他申請.勤務区分 IS NULL THEN 休憩開始時間" & apstrTemp & " ELSE '' END AS 休憩開始"
		apstrSQL = apstrSQL & ",CASE WHEN W_自申請.勤務区分 IS NULL AND W_他申請.勤務区分 IS NULL THEN 休憩終了時間" & apstrTemp & " ELSE '' END AS 休憩終了"
		'FROM
		apstrSQL = apstrSQL & " FROM M_社員"
		'JOIN
		apstrSQL = apstrSQL & " LEFT JOIN (SELECT 企業CD,社員CD,SUM(労働時間) AS 自労働,勤務区分"
		apstrSQL = apstrSQL & "              FROM E_人員配置F "
		apstrSQL = apstrSQL & "             WHERE 年月日 = '" & xTempDay & "'"
		apstrSQL = apstrSQL & "               AND 店舗CD = " & aglngSelTenpoCd
		If aglngSelBusyoCd <> "NOSELECT" Then
			apstrSQL = apstrSQL & "           AND 部署CD = " & aglngSelBusyoCd
		End If
		apstrSQL = apstrSQL & "             GROUP BY 企業CD,社員CD,勤務区分"
		apstrSQL = apstrSQL & "           ) W_自配置 "
		apstrSQL = apstrSQL & "   ON M_社員.企業CD = W_自配置.企業CD"
		apstrSQL = apstrSQL & "  AND M_社員.社員CD = W_自配置.社員CD"
		'JOIN
		apstrSQL = apstrSQL & " LEFT JOIN (SELECT 企業CD,社員CD,SUM(労働時間) AS 他労働,勤務区分"
		apstrSQL = apstrSQL & "              FROM E_人員配置F "
		apstrSQL = apstrSQL & "             WHERE 年月日 = '" & xTempDay & "'"
		apstrSQL = apstrSQL & "               AND (店舗CD <> " & aglngSelTenpoCd
		If aglngSelBusyoCd <> "NOSELECT" Then
			apstrSQL = apstrSQL & "             OR 部署CD <> " & aglngSelBusyoCd
		End If
		apstrSQL = apstrSQL & "                   ) GROUP BY 企業CD,社員CD,勤務区分"
		apstrSQL = apstrSQL & "           ) W_他配置 "
		apstrSQL = apstrSQL & "   ON M_社員.企業CD = W_他配置.企業CD"
		apstrSQL = apstrSQL & "  AND M_社員.社員CD = W_他配置.社員CD"
		'JOIN
		apstrSQL = apstrSQL & " LEFT JOIN (SELECT 企業CD,社員CD,勤務区分"
		apstrSQL = apstrSQL & "              FROM E_ｼﾌﾄ申請F "
		apstrSQL = apstrSQL & "             WHERE 年月日 = '" & xTempDay & "'"
		apstrSQL = apstrSQL & "               AND 店舗CD = " & aglngSelTenpoCd
		If aglngSelBusyoCd <> "NOSELECT" Then
			apstrSQL = apstrSQL & "           AND 部署CD = " & aglngSelBusyoCd
		End If
		apstrSQL = apstrSQL & "             GROUP BY 企業CD,社員CD,勤務区分"
		apstrSQL = apstrSQL & "           ) W_自申請 "
		apstrSQL = apstrSQL & "   ON M_社員.企業CD = W_自申請.企業CD"
		apstrSQL = apstrSQL & "  AND M_社員.社員CD = W_自申請.社員CD"
		'JOIN
		apstrSQL = apstrSQL & " LEFT JOIN (SELECT 企業CD,社員CD,勤務区分"
		apstrSQL = apstrSQL & "              FROM E_ｼﾌﾄ申請F "
		apstrSQL = apstrSQL & "             WHERE 年月日 = '" & xTempDay & "'"
		apstrSQL = apstrSQL & "               AND (店舗CD <> " & aglngSelTenpoCd
		If aglngSelBusyoCd <> "NOSELECT" Then
			apstrSQL = apstrSQL & "             OR 部署CD <> " & aglngSelBusyoCd
		End If
		apstrSQL = apstrSQL & "                   )"
		apstrSQL = apstrSQL & "             GROUP BY 企業CD,社員CD,勤務区分"
		apstrSQL = apstrSQL & "           ) W_他申請 "
		apstrSQL = apstrSQL & "   ON M_社員.企業CD = W_他申請.企業CD"
		apstrSQL = apstrSQL & "  AND M_社員.社員CD = W_他申請.社員CD "
		'WHERE
		apstrSQL = apstrSQL & "WHERE M_社員.企業CD=" & aglngKigyoCd
		apstrSQL = apstrSQL & "  AND 入社年月日 <= '" & xTempDay & "'"
		apstrSQL = apstrSQL & "  AND 退社年月日 >= '" & xTempDay & "'"
		apstrSQL = apstrSQL & "  AND ((CASE WHEN 新店舗開始日 <= '" & xTempDay & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END = " & aglngSelTenpoCd & " " 
		If aglngSelBusyoCd <> "NOSELECT" Then
			apstrSQL = apstrSQL & "    AND CASE WHEN 新店舗開始日 <= '" & xTempDay & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END = " & aglngSelBusyoCd & " " 
		End If
		apstrSQL = apstrSQL & "       )"
		apstrSQL = apstrSQL & "     OR M_社員.応援区分 = 1"
		apstrSQL = apstrSQL & "      )"
		apstrSQL = apstrSQL & "  AND M_社員.社員CD = " & aglngSyainCd
		If IsArray(apstrKanriKubun) = True Then
			For xIdx = 0 To Ubound(apstrKanriKubun)
				apstrSQL = apstrSQL & "  AND (管理区分  = " & Trim(apstrKanriKubun(xIdx))
				apstrSQL = apstrSQL & "    OR 管理区分2 = " & Trim(apstrKanriKubun(xIdx))
				apstrSQL = apstrSQL & "    OR 管理区分3 = " & Trim(apstrKanriKubun(xIdx)) & ")"
			Next
		End If
		'検索データの取得
		agstrResultFlg = cfMkArraySearchData(apstrSQL,aglngDataCnt,agstrTblData,False)
		Select Case agstrResultFlg	
		Case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
		Case SQL_NG
		'エラー時
			Call csOutputLogTxt(err.number, "afSetData_Jugyoin(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error",Session("PROCID"))
			Call asDispHTML(99)
			Exit Function
		Case SQL_SUCCESS

			'◆◆ﾜｰｸ登録処理◆◆
			If Not afInsertWorkTable(aglngSyainCd , xTempDay) Then Exit Function

			Redim Preserve agstrShiftData(COLIDX_LASTCOL,xRow*2 + 1)
			'◆◆人員配置・ｼﾌﾄ申請ﾃﾞｰﾀ取得◆◆
			apstrSQL = ""
			apstrSQL = apstrSQL & " SELECT 社員CD,店舗CD,部署CD,出勤時間,退勤時間,1"
			apstrSQL = apstrSQL & "  FROM (SELECT * FROM WE_ｼﾌﾄ入力"
			apstrSQL = apstrSQL & "         WHERE SESSIONID = '" & apstrSessionId & "'"
			apstrSQL = apstrSQL & "           AND 作成日時 = '" & apstrCreateDate & "') WE_ｼﾌﾄ入力"
			apstrSQL = apstrSQL & "  WHERE 企業CD = " & aglngKigyoCd
			apstrSQL = apstrSQL & "    AND 社員CD IN (" & aglngSyainCd & ")"
			apstrSQL = apstrSQL & "    AND 年月日 = '" & xTempDay & "'"
			apstrSQL = apstrSQL & "    AND 勤務区分 <= 1"
			apstrSQL = apstrSQL & "  UNION"
			apstrSQL = apstrSQL & " SELECT 社員CD,店舗CD,部署CD,出勤時間,退勤時間,0"
			apstrSQL = apstrSQL & "   FROM E_ｼﾌﾄ申請F"
			apstrSQL = apstrSQL & "  WHERE 企業CD = " & aglngKigyoCd
			apstrSQL = apstrSQL & "    AND 社員CD IN (" & aglngSyainCd & ")"
			apstrSQL = apstrSQL & "    AND 年月日 = '" & xTempDay & "'"
			apstrSQL = apstrSQL & "    AND 勤務区分 <= 1"
			apstrSQL = apstrSQL & "  ORDER BY 社員CD"
			'検索データの取得
			agstrResultFlg = cfMkArraySearchData(apstrSQL,agstrHaichiCnt,agstrHaichiF,False)
			Select Case agstrResultFlg	
			Case SQL_NG
			'エラー時
				Call csOutputLogTxt(err.number, "afSetData_Jugyoin(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error",Session("PROCID"))
				Call asDispHTML(99)
				Exit Function	
			End Select

			'▼▼取得ﾃﾞｰﾀ配列化処理▼▼
			agstrShiftData(COLIDX_SYAINCD,xRow*2)   = agstrTblData(COLIDX_SYAINCD,0)	'従業員CD
			agstrShiftData(COLIDX_SYAINNM,xRow*2)   = agstrTblData(COLIDX_SYAINNM,0)	'氏名
			agstrShiftData(COLIDX_SYAINKBN,xRow*2)  = agstrTblData(COLIDX_SYAINKBN,0)	'従業員区分
			agstrShiftData(COLIDX_KINMUKBN,xRow*2)  = agstrTblData(COLIDX_KINMUKBN,0)	'勤務区分
			agstrShiftData(COLIDX_ROUDOTIME,xRow*2) = agstrTblData(COLIDX_ROUDOTIME,0)	'労働時間
			agstrShiftData(COLIDX_TENPO,xRow*2)     = agstrTblData(COLIDX_TENPO,0)		'店舗CD(所属)
			agstrShiftData(COLIDX_BUSYO,xRow*2)     = agstrTblData(COLIDX_BUSYO,0)		'部署CD(所属)
			agstrShiftData(COLIDX_DATE,xRow*2)      = xTempDay							'日付
			
			if (agstrShiftData(COLIDX_KINMUKBN,xRow*2) = "0" or agstrShiftData(COLIDX_KINMUKBN,xRow*2) = "1") _
				and agstrShiftData(COLIDX_ROUDOTIME,xRow*2)<>"0" then
				agintNisu = agintNisu + 1
				agcurRoudoTime = ccur(agcurRoudoTime) + ccur(agstrShiftData(COLIDX_ROUDOTIME,xRow*2))
			end if
	
			if agstrTblData(COLIDX_STARTTIME,0)<>"" then
				'申請Fがない場合は出勤可能時間を設定
				xColFrom = cfGetCol(agstrTblData(COLIDX_STARTTIME,0),afTime(agstrKaisiTime),COLIDX_LEFTTIME)
				xColTo   = cfGetCol(agstrTblData(COLIDX_ENDTIME,0),afTime(agstrKaisiTime),COLIDX_LEFTTIME)
				call cfSetTimeTbl2(xColFrom,xColTo,agstrShiftData,"1",xRow*2,COLIDX_LEFTTIME)
				'休憩加味するかどうか
				If apstrShiftRest = "1" Then
					'休憩加味する
					If agstrTblData(9,0) <> "" And agstrTblData(10,0) <> "" Then
						'ﾀｲﾑﾃｰﾌﾞﾙに休憩時間の範囲をｸﾘｱする
						xColFrom = cfGetCol(agstrTblData(9,0),afTime(agstrKaisiTime),COLIDX_LEFTTIME)
						xColTo   = cfGetCol(agstrTblData(10,0),afTime(agstrKaisiTime),COLIDX_LEFTTIME)
						Call cfSetTimeTbl2(xColFrom,xColTo,agstrShiftData,"0",xRow*2,COLIDX_LEFTTIME)
					End If
				End If
			end if

			'シフトフラグ設定
			xIdx = 0
			Do until xIdx > agstrHaichiCnt - 1	
				xColFrom=cfGetCol(agstrHaichiF(3,xIdx),afTime(agstrKaisiTime),COLIDX_LEFTTIME)	'開始列
				xColTo=cfGetCol(agstrHaichiF(4,xIdx),afTime(agstrKaisiTime),COLIDX_LEFTTIME)	'終了列
				'選択部署チェック
				if aglngSelBusyoCd="NOSELECT" then
					'店舗CD比較
					if cstr(agstrHaichiF(1,xIdx))=cstr(aglngSelTenpoCd) then
						'部署CD比較
						if cstr(agstrHaichiF(2,xIdx))=cstr(agstrShiftData(COLIDX_BUSYO,xRow*2)) then
							xValue = CON_JIBUSYO	'自部署
						else
							xValue = CON_JITENPO	'他部署応援(自店舗)
						end if
					else
						xValue = CON_OUEN	'他店舗応援
					end if
				else
					'店舗CD・部署CD比較
					if cstr(agstrHaichiF(1,xIdx))=cstr(aglngSelTenpoCd) and _
					   cstr(agstrHaichiF(2,xIdx))=cstr(aglngSelBusyoCd) then
						xValue = CON_JIBUSYO	'自部署
					else
						if cstr(agstrHaichiF(1,xIdx))=cstr(aglngSelTenpoCd) then
							xValue = CON_JITENPO	'他部署応援(自店舗)
						else
							xValue = CON_OUEN		'他店舗応援
						end if
					end if
				end if
				'ﾀｲﾑﾃｰﾌﾞﾙ設定				 
				call cfSetTimeTbl2(xColFrom,xColTo,agstrShiftData,xValue,xRow*2+agstrHaichiF(5,xIdx),COLIDX_LEFTTIME)
				xIdx = xIdx + 1		
			Loop
			xRow = xRow + 1
			'▲▲▲▲▲▲▲▲	
		end select

		xTempDay = Format(dateadd("d",1,xTempDay),"yyyy/mm/dd")
	Loop while xTempDay <= agstrDateTo
	
	if xRow = 0 then 
		call asDispHTML(1)
		exit function
	end if
	
	afSetData_Jugyoin = True
		
End Function


function afGetData_ShiftSF()
'************************************************************************
'*  関数名　　: afGetData_ShiftSF() 
'*  版数　　　: 001
'*  機能概要　: データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/16 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrSQL	'SQL
Dim apstrTemp	'Temp
Dim xIdx		'ﾙｰﾌﾟｶｳﾝﾀ
Dim xSyain		'検索社員
Dim xCount		'登録件数
Dim xTable		'取得ﾃｰﾌﾞﾙ名(E_人員配置F or WE_ｼﾌﾄ入力)

	afGetData_ShiftSF = False
    
    '◆◆曜日・祝日を取得◆◆
	apstrSQL = "SELECT 年月日 FROM M_祝祭日 "
	apstrSQL = apstrSQL & " WHERE 年月日='" & agstrDateFrom & "'"
    Select Case cfGetSearchData(apstrSQL,apstrTemp,False)
		Case SQL_SUCCESS
			apstrTemp = 7
		Case SQL_DATA_NONE
			apstrTemp = Weekday(agstrDateFrom) - 1
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetData_ShiftSF(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error",Session("PROCID"))
			Call asDispHTML(99)
		    Exit Function
    End Select

	'◆◆対象社員取得◆◆
	If CStr(agintPhase) = "" Then
		'初期検索時はE_人員配置Fから取得
		xTable = "E_人員配置F"
	Else
		'再計算の場合はWE_ｼﾌﾄ入力から取得
		xTable = "(SELECT * FROM WE_ｼﾌﾄ入力"
		xTable = xTable & " WHERE SESSIONID = '" & apstrSessionId & "'"
		xTable = xTable & "   AND 作成日時 = '" & apstrCreateDate & "'"
		xTable = xTable & "   AND 社員追加順 = 0) WE_ｼﾌﾄ入力"
	End If
	
	apstrSQL = "SELECT * FROM ("
	apstrSQL = apstrSQL & "SELECT M_社員.社員CD"
	apstrSQL = apstrSQL & ",氏名"
	apstrSQL = apstrSQL & ",CASE WHEN 社員区分=0 THEN '社' ELSE CASE WHEN 社員区分=1 THEN 'Ｐ' ELSE 'Ａ' END END AS 区分"
	apstrSQL = apstrSQL & ",CASE WHEN W_自配置.勤務区分 IS NULL THEN CASE WHEN W_他配置.勤務区分 IS NULL THEN NULL ELSE W_他配置.勤務区分 END ELSE W_自配置.勤務区分 END AS 勤務区分"
	apstrSQL = apstrSQL & ",CASE WHEN 自労働=0 THEN NULL ELSE 自労働 END AS 労時間"
	apstrSQL = apstrSQL & ",CASE WHEN W_自申請.勤務区分 IS NULL AND W_他申請.勤務区分 IS NULL THEN 出勤時間開始" & apstrTemp & " ELSE '' END AS 出勤"
	apstrSQL = apstrSQL & ",CASE WHEN W_自申請.勤務区分 IS NULL AND W_他申請.勤務区分 IS NULL THEN 出勤時間終了" & apstrTemp & " ELSE '' END AS 退勤"
	apstrSQL = apstrSQL & ",CASE WHEN 新店舗開始日 <= '" & agstrDateFrom & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END 店舗"
	apstrSQL = apstrSQL & ",CASE WHEN 新店舗開始日 <= '" & agstrDateFrom & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END 部署"
	apstrSQL = apstrSQL & ",CASE WHEN W_自申請.勤務区分 IS NULL AND W_他申請.勤務区分 IS NULL THEN 休憩開始時間" & apstrTemp & " ELSE '' END AS 休憩開始"
	apstrSQL = apstrSQL & ",CASE WHEN W_自申請.勤務区分 IS NULL AND W_他申請.勤務区分 IS NULL THEN 休憩終了時間" & apstrTemp & " ELSE '' END AS 休憩終了"
	apstrSQL = apstrSQL & ",W_自配置.勤務区分 AS 自配置勤務区分"
	apstrSQL = apstrSQL & ",W_自申請.勤務区分 AS 自申請勤務区分"
	apstrSQL = apstrSQL & ",M_社員.新店舗開始日 AS 社員M新店舗開始日"
	apstrSQL = apstrSQL & ",M_社員.新店舗CD AS 社員M新店舗CD"
	apstrSQL = apstrSQL & ",M_社員.店舗CD AS 社員M店舗CD"
	apstrSQL = apstrSQL & ",M_社員.社員区分 AS 社員M社員区分"
	apstrSQL = apstrSQL & ",M_社員.新部署CD AS 社員M新部署CD"
	apstrSQL = apstrSQL & ",M_社員.部署CD AS 社員M部署CD"
	apstrSQL = apstrSQL & ",0 AS 社員追加順"
	'FROM
	apstrSQL = apstrSQL & " FROM M_社員"
	'JOIN(W_自配置)
	apstrSQL = apstrSQL & " LEFT JOIN (SELECT 企業CD,社員CD,SUM(労働時間) AS 自労働,勤務区分"
	apstrSQL = apstrSQL & "              FROM " & xTable
	apstrSQL = apstrSQL & "             WHERE 年月日 = '" & agstrDateFrom & "'"
	apstrSQL = apstrSQL & "               AND 店舗CD = " & aglngSelTenpoCd
	If aglngSelBusyoCd <> "NOSELECT" Then
		apstrSQL = apstrSQL & "           AND 部署CD = " & aglngSelBusyoCd & " " 
	End If
	apstrSQL = apstrSQL & "             GROUP BY 企業CD,社員CD,勤務区分"
	apstrSQL = apstrSQL & "           ) W_自配置 "		 
	apstrSQL = apstrSQL & "   ON M_社員.企業CD = W_自配置.企業CD"
	apstrSQL = apstrSQL & "  AND M_社員.社員CD = W_自配置.社員CD"
	'JOIN(W_他配置)
	apstrSQL = apstrSQL & " LEFT JOIN (SELECT 企業CD,社員CD,SUM(労働時間) AS 他労働,勤務区分"
	apstrSQL = apstrSQL & "              FROM " & xTable
	apstrSQL = apstrSQL & "             WHERE 年月日 = '" & agstrDateFrom & "'"
	apstrSQL = apstrSQL & "               AND (店舗CD <> " & aglngSelTenpoCd
	If aglngSelBusyoCd <> "NOSELECT" Then
		apstrSQL = apstrSQL & "             OR 部署CD <> " & aglngSelBusyoCd
	End If
	apstrSQL = apstrSQL & "                   )"
	apstrSQL = apstrSQL & "             GROUP BY 企業CD,社員CD,勤務区分"
	apstrSQL = apstrSQL & "           ) W_他配置 "		 
	apstrSQL = apstrSQL & "   ON M_社員.企業CD = W_他配置.企業CD"
	apstrSQL = apstrSQL & "  AND M_社員.社員CD = W_他配置.社員CD"
	'JOIN(W_自申請)
	apstrSQL = apstrSQL & " LEFT JOIN (SELECT 企業CD,社員CD,勤務区分"
	apstrSQL = apstrSQL & "              FROM E_ｼﾌﾄ申請F "
	apstrSQL = apstrSQL & "             WHERE 年月日 = '" & agstrDateFrom & "'"
	apstrSQL = apstrSQL & "               AND 店舗CD = " & aglngSelTenpoCd
	If aglngSelBusyoCd <> "NOSELECT" Then
		apstrSQL = apstrSQL & "           AND 部署CD = " & aglngSelBusyoCd
	End If
	apstrSQL = apstrSQL & "             GROUP BY 企業CD,社員CD,勤務区分"
	apstrSQL = apstrSQL & "           ) W_自申請 "		 
	apstrSQL = apstrSQL & "   ON M_社員.企業CD = W_自申請.企業CD"
	apstrSQL = apstrSQL & "  AND M_社員.社員CD = W_自申請.社員CD"
	'JOIN(W_他申請)
	apstrSQL = apstrSQL & " LEFT JOIN (SELECT 企業CD,社員CD,勤務区分"
	apstrSQL = apstrSQL & "              FROM E_ｼﾌﾄ申請F "
	apstrSQL = apstrSQL & "             WHERE 年月日 = '" & agstrDateFrom & "'"
	apstrSQL = apstrSQL & "               AND (店舗CD <> " & aglngSelTenpoCd
	If aglngSelBusyoCd <> "NOSELECT" Then
		apstrSQL = apstrSQL & "             OR 部署CD <> " & aglngSelBusyoCd
	End If
	apstrSQL = apstrSQL & "                   )"
	apstrSQL = apstrSQL & "             GROUP BY 企業CD,社員CD,勤務区分"
	apstrSQL = apstrSQL & "           ) W_他申請 "
	apstrSQL = apstrSQL & "   ON M_社員.企業CD = W_他申請.企業CD"
	apstrSQL = apstrSQL & "  AND M_社員.社員CD = W_他申請.社員CD "
	'WHERE
	'  ①企業CD = ﾛｸﾞｲﾝ企業CD
	apstrSQL = apstrSQL & "WHERE M_社員.企業CD = " & aglngKigyoCd
	'  ②(    店舗CD = 検索部の店舗CD
	'     AND 部署CD = 検索部の部署CD
	'      OR 自申請 = Not Null
	'      OR 自配置 = Not Null)
	apstrSQL = apstrSQL & "  AND ((CASE WHEN 新店舗開始日 <= '" & agstrDateFrom & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END = " & aglngSelTenpoCd & " " 
	If aglngSelBusyoCd <> "NOSELECT" Then
		apstrSQL = apstrSQL & "AND CASE WHEN 新店舗開始日 <= '" & agstrDateFrom & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END = " & aglngSelBusyoCd & " " 
	End If
	apstrSQL = apstrSQL & "       )"
	apstrSQL = apstrSQL & "     OR NOT(W_自申請.勤務区分 IS NULL)"
	apstrSQL = apstrSQL & "     OR NOT(W_自配置.勤務区分 IS NULL)"
	apstrSQL = apstrSQL & "      ) "
	'  ③(    出勤区分 = 0
	'      OR 自申請.勤務区分 < 2
	'      OR 自配置.勤務区分 < 2
	'      OR 他配置.勤務区分 < 2)
	apstrSQL = apstrSQL & "  AND (出勤区分" & apstrTemp & "=0 or W_自申請.勤務区分<2 or W_自配置.勤務区分<2 or W_他配置.勤務区分<2) "
	'  ④社員CD = 検索部の社員CD
    If aglngSyainCd <> "" Then
		apstrSQL = apstrSQL & "AND M_社員.社員CD = " & aglngSyainCd & " "
	End If
	'  ⑤検索部の年月日From <= 入社年月日
	'    退社年月日 <= 検索部の年月日To
	apstrSQL = apstrSQL & "  AND 入社年月日 <= '" & agstrDateFrom & "'"
	apstrSQL = apstrSQL & "  AND 退社年月日 >= '" & agstrDateFrom & "' "
	'  ⑥管理区分 = 検索部の管理区分
	If IsArray(apstrKanriKubun) = True Then
		For xIdx = 0 To Ubound(apstrKanriKubun)
			apstrSQL = apstrSQL & "  AND (管理区分  = " & Trim(apstrKanriKubun(xIdx))
			apstrSQL = apstrSQL & "    OR 管理区分2 = " & Trim(apstrKanriKubun(xIdx))
			apstrSQL = apstrSQL & "    OR 管理区分3 = " & Trim(apstrKanriKubun(xIdx)) & ")"
		Next
	End If
	If Cstr(apstrFirstShainCd) <> "" Then
		'初期検索時の社員CDが存在する場合
		apstrSQL = apstrSQL & " OR (M_社員.企業CD = " & aglngKigyoCd & "AND M_社員.社員CD IN (" & apstrFirstShainCd & ")) "
	End If
	'UNION
	If CStr(agintPhase) <> "" Then
		'再計算の場合はWE_ｼﾌﾄ入力から取得(追加従業員分)
		apstrSQL = apstrSQL & " UNION SELECT"
		apstrSQL = apstrSQL & " M_社員.社員CD"
		apstrSQL = apstrSQL & ",M_社員.氏名"
		apstrSQL = apstrSQL & ",CASE WHEN M_社員.社員区分=0 THEN '社' ELSE CASE WHEN M_社員.社員区分=1 THEN 'Ｐ' ELSE 'Ａ' END END AS 区分"
		apstrSQL = apstrSQL & ",NULL AS 勤務区分"
		apstrSQL = apstrSQL & ",NULL AS 労働時間"
		apstrSQL = apstrSQL & ",'' AS 出勤時間"
		apstrSQL = apstrSQL & ",'' AS 退勤時間"
		apstrSQL = apstrSQL & ",CASE WHEN 新店舗開始日 <= '" & agstrDateFrom & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END 店舗"
		apstrSQL = apstrSQL & ",CASE WHEN 新店舗開始日 <= '" & agstrDateFrom & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END 部署"
		apstrSQL = apstrSQL & ",ISNULL(M_社員.休憩開始時間" & apstrTemp & ", '') AS 休憩開始"
		apstrSQL = apstrSQL & ",ISNULL(M_社員.休憩終了時間" & apstrTemp & ", '') AS 休憩終了"
		apstrSQL = apstrSQL & ",NULL AS 自配置勤務区分"
		apstrSQL = apstrSQL & ",NULL AS 自申請勤務区分"
		apstrSQL = apstrSQL & ",M_社員.新店舗開始日 AS 社員M新店舗開始日"
		apstrSQL = apstrSQL & ",M_社員.新店舗CD AS 社員M新店舗CD"
		apstrSQL = apstrSQL & ",M_社員.店舗CD AS 社員M店舗CD"
		apstrSQL = apstrSQL & ",M_社員.社員区分 AS 社員M社員区分"
		apstrSQL = apstrSQL & ",M_社員.新部署CD AS 社員M新部署CD"
		apstrSQL = apstrSQL & ",M_社員.部署CD AS 社員M部署CD"
		apstrSQL = apstrSQL & ",WE_ｼﾌﾄ入力.社員追加順"
		apstrSQL = apstrSQL & "  FROM M_社員"
		apstrSQL = apstrSQL & " INNER JOIN (SELECT 企業CD,社員CD,MAX(社員追加順) AS 社員追加順"
		apstrSQL = apstrSQL & "               FROM WE_ｼﾌﾄ入力"
		apstrSQL = apstrSQL & "              WHERE SESSIONID = '" & apstrSessionId & "'"
		apstrSQL = apstrSQL & "                AND 作成日時 = '" & apstrCreateDate & "'"
		apstrSQL = apstrSQL & "                AND 社員追加順 <> 0"
		apstrSQL = apstrSQL & "              GROUP BY 企業CD,社員CD) WE_ｼﾌﾄ入力"
		apstrSQL = apstrSQL & "    ON M_社員.企業CD = WE_ｼﾌﾄ入力.企業CD"
		apstrSQL = apstrSQL & "   AND M_社員.社員CD = WE_ｼﾌﾄ入力.社員CD"
	End If
	apstrSQL = apstrSQL & ") TBL_ｼﾌﾄ "
	'ORDER BY
	apstrSQL = apstrSQL & "ORDER BY "
	If CStr(agintPhase) = "3" Then
		'従業員追加時
		apstrSQL = apstrSQL & "         社員追加順"
		apstrSQL = apstrSQL & "        ,"
	End If
	If agintSort = "0" Then
		apstrSQL = apstrSQL & "         CASE WHEN 自配置勤務区分<2 THEN 0 ELSE 1 END"
		apstrSQL = apstrSQL & "        ,CASE WHEN 自申請勤務区分 IS NULL THEN 1 ELSE 0 END"
		apstrSQL = apstrSQL & "        ,CASE WHEN CASE WHEN 社員M新店舗開始日 <= '" & agstrDateFrom & "' THEN 社員M新店舗CD ELSE 社員M店舗CD END = " & aglngSelTenpoCd & " THEN 0 ELSE 1 END"
		If aglngSelBusyoCd <> "NOSELECT" Then
			apstrSQL = apstrSQL & "        ,CASE WHEN CASE WHEN 社員M新店舗開始日 <= '" & agstrDateFrom & "' THEN 社員M新部署CD ELSE 社員M部署CD END = " & aglngSelBusyoCd & " THEN 0 ELSE 1 END"
		End If
	Else
		apstrSQL = apstrSQL & "         CASE WHEN 社員M新店舗開始日 <= '" & agstrDateFrom & "' THEN 社員M新部署CD ELSE 社員M部署CD END"
	End If
	apstrSQL = apstrSQL & "        ,社員M社員区分"
	apstrSQL = apstrSQL & "        ,社員CD"
	'検索データの取得
	agstrResultFlg = cfMkArraySearchData(apstrSQL,aglngDataCnt,agstrTblData,False)
	Select Case agstrResultFlg
		Case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
			Call asDispHTML(1)
			Exit Function
		Case SQL_NG
		'エラー時
			Call csOutputLogTxt(err.number, "afGetData_ShiftSF(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error",Session("PROCID"))
			Call asDispHTML(99)
			Exit Function
	End Select
	
	'◆◆検索社員◆◆
	For xIdx = 0 To aglngDataCnt - 1
		If xIdx = 0 Then
			xSyain = agstrTblData(COLIDX_SYAINCD,xIdx)
		Else
			xSyain = xSyain & "," & agstrTblData(COLIDX_SYAINCD,xIdx)
		End If
	Next
	If CStr(agintPhase) = "" Then
		apstrFirstShainCd = xSyain
	End If

	'◆◆ﾜｰｸ登録処理◆◆
	If Not afInsertWorkTable(xSyain , agstrDateFrom) Then Exit Function

	'◆◆人員配置・ｼﾌﾄ申請ﾃﾞｰﾀ取得◆◆
	apstrSQL = "SELECT 社員CD,店舗CD,部署CD,出勤時間,退勤時間,1 "
	apstrSQL = apstrSQL & " FROM (SELECT * FROM WE_ｼﾌﾄ入力"
	apstrSQL = apstrSQL & "        WHERE SESSIONID = '" & apstrSessionId & "'"
	apstrSQL = apstrSQL & "          AND 作成日時 = '" & apstrCreateDate & "') WE_ｼﾌﾄ入力"
	apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
	apstrSQL = apstrSQL & " AND 社員CD IN (" & xSyain & ") "
	apstrSQL = apstrSQL & " AND 年月日 = '" & agstrDateFrom & "' "
	apstrSQL = apstrSQL & " AND 勤務区分 <= 1 "
	apstrSQL = apstrSQL & " UNION "
	apstrSQL = apstrSQL & " SELECT 社員CD,店舗CD,部署CD,出勤時間,退勤時間,0 "
	apstrSQL = apstrSQL & " FROM E_ｼﾌﾄ申請F "
	apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
	apstrSQL = apstrSQL & " AND 社員CD IN (" & xSyain & ") "
	apstrSQL = apstrSQL & " AND 年月日 = '" & agstrDateFrom & "' "
	apstrSQL = apstrSQL & " AND 勤務区分 <= 1 "
	apstrSQL = apstrSQL & " ORDER BY 社員CD "
	'検索データの取得
	agstrResultFlg = cfMkArraySearchData(apstrSQL,agstrHaichiCnt,agstrHaichiF,False)
	Select Case agstrResultFlg
		Case SQL_NG
			'エラー時
			Call csOutputLogTxt(err.number, "afGetData_ShiftSF(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error",Session("PROCID"))
			Call asDispHTML(99)
			Exit Function	
	End Select

	'◆◆時間別の必要人員を取得◆◆
	apstrSQL = "SELECT 時間 AS 時間COL"
''	apstrSQL = apstrSQL & " ,CASE WHEN SUM(人数) = 0 THEN NULL ELSE SUM(人数)/COUNT(人数)*COUNT(部署CD) END "
	apstrSQL = apstrSQL & " ,MAX(人数) AS 人数"
	apstrSQL = apstrSQL & "  FROM E_日別時間別人員F "
	apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
	apstrSQL = apstrSQL & "   AND 店舗CD = " & aglngSelTenpoCd
	apstrSQL = apstrSQL & "   AND 年月日 = '" & agstrDateFrom & "'"
	If aglngSelBusyoCd <> "NOSELECT" Then
		apstrSQL = apstrSQL & "   AND 部署CD = " & aglngSelBusyoCd
	End If
''	apstrSQL = apstrSQL & " GROUP BY 時間,分 "
	apstrSQL = apstrSQL & " GROUP BY 時間"
	'検索データの取得
	agstrResultFlg = cfMkArraySearchData(apstrSQL,agintJininCnt,agstrJinin,False)
	Select Case agstrResultFlg	
		Case SQL_NG
		'エラー時
			Call csOutputLogTxt(err.number, "afGetData_ShiftSF(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error",Session("PROCID"))
			Call asDispHTML(99)
			Exit Function	
	End Select
	
	afGetData_ShiftSF = True
	
End Function

function afGetDat_SyainName()
'************************************************************************
'*  関数名　　: Sub afGetDat_SyainName() 
'*  版数　　　: 001
'*  機能概要　: 社員名の取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/16 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrSQL        'SQL
Dim apstrResult     '結果
    
    afGetDat_SyainName = false

	apstrSQL = "SELECT 氏名 FROM M_社員 "
	apstrSQL = apstrSQL & " WHERE 企業CD=" & aglngKigyoCd
	apstrSQL = apstrSQL & " AND 社員CD = " & aglngSyainCd

    select case cfGetSearchData(apstrSQL,apstrResult,False)
    case SQL_SUCCESS
        agstrSyainNm = apstrResult
    case SQL_DATA_NONE
		call asDispHTML(3)
    case SQL_NG
		Call csOutputLogTxt("afGetDat_SyainName", Err.Description & ":" & apstrSQL, "Error", "err_gef060")
		call asDispHTML(99)
        exit function
    end select
    
    afGetDat_SyainName = true
    
end function
%>

<%
Function afInsertWorkTable(vShainCd , vDate)
'************************************************************************
'*  関数名　　: Function afInsertWorkTable() 
'*  機能概要　: ﾜｰｸ登録処理
'*  引数　　　: vShainCd : 社員CD(ｶﾝﾏ区切り)
'*  　　　　　: vDate    : 年月日
'*  戻り値　　: True : 成功  False : 失敗
'*  備考　　　: 
'*  更新履歴　: Rev 11.10.4 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xCount
Dim xTable
Dim xShiftTime
Dim xRestArray()
Dim xRestShainCd
Dim xRestTime
Dim xIdx
Dim xBackShainCd
Dim xBackTime
Const CON_SHAIN = 0
Const CON_DATE  = 1
Const CON_IN    = 2
Const CON_OUT   = 3
Const CON_FLG   = 4

On Error Resume Next

	afInsertWorkTable = False

	If CStr(agintPhase) = "" Then
		'初期作成時
		'ﾜｰｸ削除処理
		xSql = ""
		xSql = xSql & "DELETE FROM WE_ｼﾌﾄ入力"
		xSql = xSql & "  WHERE SESSIONID = '" & apstrSessionId & "'"
		xSql = xSql & "    AND 作成日時  = '" & apstrCreateDate & "'"
		xSql = xSql & "    AND 年月日 = '" & vDate & "'"
		'SQL実行
		objConn.EXECUTE xSql,xCount
		If err <> 0 Then
			'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afInsertWorkTable(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asDispHTML(99)
			Exit Function
		End If
	End If

	'ﾜｰｸ登録処理
	If CStr(agintPhase) = "" Then
		'初期検索時はE_人員配置Fから取得
		xTable = "E_人員配置F"
	Else
		'再計算の場合はWE_ｼﾌﾄ入力から取得
		xTable = "(SELECT * FROM WE_ｼﾌﾄ入力"
		xTable = xTable & " WHERE SESSIONID = '" & apstrSessionId & "'"
		xTable = xTable & "   AND 作成日時 = '" & apstrCreateDate & "') E_人員配置F"
	End If
	xSql = "INSERT INTO WE_ｼﾌﾄ入力("
	xSql = xSql & " SESSIONID"
	xSql = xSql & ",作成日時"
	xSql = xSql & ",企業CD"
	xSql = xSql & ",社員CD"
	xSql = xSql & ",年月日"
	xSql = xSql & ",店舗CD"
	xSql = xSql & ",部署CD"
	xSql = xSql & ",勤務区分"
	xSql = xSql & ",出勤時間"
	xSql = xSql & ",退勤時間"
	xSql = xSql & ",労働時間"
	xSql = xSql & ",人件費"
	xSql = xSql & ",時間指定ﾌﾗｸﾞ"
	xSql = xSql & ",労働時間ﾌﾗｸﾞ"
	xSql = xSql & ",休憩時間ﾌﾗｸﾞ"
	xSql = xSql & ",社員追加順"
	xSql = xSql & ")"
	xSql = xSql & " SELECT"
	xSql = xSql & "'"  & apstrSessionId & "'"
	xSql = xSql & ",'" & apstrCreateDate & "'"
	xSql = xSql & ","  & aglngKigyoCd
	xSql = xSql & ",M_社員.社員CD"
	xSql = xSql & ",'" & vDate & "'"
	xSql = xSql & ",ISNULL(E_人員配置F.店舗CD," & aglngSelTenpoCd & ") AS 店舗CD"
	If aglngSelBusyoCd <> "NOSELECT" Then
		xSql = xSql & ",ISNULL(E_人員配置F.部署CD," & aglngSelBusyoCd & ") AS 部署CD"
	Else
		xSql = xSql & ",ISNULL(E_人員配置F.部署CD,CASE WHEN 新店舗開始日 <= '" & vDate & "'"
		xSql = xSql & "                                THEN M_社員.新部署CD ELSE M_社員.部署CD END) AS 部署CD"
	End If
	xSql = xSql & ",E_人員配置F.勤務区分 AS 勤務区分"
	xSql = xSql & ",ISNULL(E_人員配置F.出勤時間,'') AS 出勤時間"
	xSql = xSql & ",ISNULL(E_人員配置F.退勤時間,'') AS 退勤時間"
	xSql = xSql & ",E_人員配置F.労働時間 AS 労働時間"
	xSql = xSql & ",E_人員配置F.人件費 AS 人件費"
	xSql = xSql & ",0 AS 時間指定ﾌﾗｸﾞ"
	xSql = xSql & ",0 AS 労働時間ﾌﾗｸﾞ"
	xSql = xSql & ",0 AS 休憩時間ﾌﾗｸﾞ"
	xSql = xSql & ",0 AS 社員追加順"
	xSql = xSql & "  FROM M_社員"
	xSql = xSql & "  LEFT JOIN " & xTable
	xSql = xSql & "    ON M_社員.企業CD = E_人員配置F.企業CD"
	xSql = xSql & "   AND M_社員.社員CD = E_人員配置F.社員CD"
	xSql = xSql & "   AND E_人員配置F.年月日 = '" & vDate & "'"
	xSql = xSql & "   AND E_人員配置F.勤務区分 <= 1"
	xSql = xSql & " WHERE M_社員.企業CD = " & aglngKigyoCd
	xSql = xSql & "   AND M_社員.社員CD IN (" & vShainCd & ")"
	If CStr(agintPhase) <> "" Then
		xSql = xSql & "   AND M_社員.社員CD NOT IN (SELECT 社員CD FROM WE_ｼﾌﾄ入力"
		xSql = xSql & "                              WHERE SESSIONID = '" & apstrSessionId & "'"
		xSql = xSql & "                                AND 作成日時 = '" & apstrCreateDate & "'"
		xSql = xSql & "                                AND 年月日 = '" & vDate & "'"
		xSql = xSql & "                              GROUP BY 社員CD)"
	End If
	'SQL実行
	objConn.EXECUTE xSql,xCount
	If err <> 0 Then
		'ｴﾗｰ
		Call csOutputLogTxt(err.number, "afInsertWorkTable(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		Call asDispHTML(99)
		Exit Function
	End If

	'◆◆◆◆警告条件情報のﾌﾗｸﾞを立てる◆◆◆◆
	'** 時間指定が入力された場合 **
	If apstrTimeFrom <> "" Or apstrTimeTo <> "" Then
		xShiftTime = Cstr(agstrKaisiTime) & ":00"
		xSql = ""
		xSql = xSql & " UPDATE WE_ｼﾌﾄ入力"
		xSql = xSql & "    SET 時間指定ﾌﾗｸﾞ = 1"
		xSql = xSql & "  WHERE SESSIONID = '"  & apstrSessionId & "'"
		xSql = xSql & "    AND 作成日時 = '"  & apstrCreateDate & "'"
		xSql = xSql & "    AND 年月日 = '" & vDate & "'"
		xSql = xSql & "    AND 勤務区分 = 0"
		If apstrTimeFrom <> "" Then
			'Fromが入力されている場合
			xSql = xSql & "    AND (CASE WHEN '" & apstrTimeFrom & "' >= '00:00' AND '" & apstrTimeFrom & "' < '" & xShiftTime & "'"
			xSql = xSql & "              THEN '" & Cstr(Cint(Left(apstrTimeFrom,2)) + 24) & ":" & Right(apstrTimeFrom,2) & "'"
			xSql = xSql & "              ELSE '" & apstrTimeFrom & "'"
			xSql = xSql & "         END <= CASE WHEN 出勤時間 >= '00:00' AND 出勤時間 < '" & xShiftTime & "'"
			xSql = xSql & "                     THEN CONVERT(varchar ,LEFT(出勤時間,2)*1 + 24) + ':' + RIGHT(出勤時間,2)"
			xSql = xSql & "                     ELSE 出勤時間"
			xSql = xSql & "                END"
			xSql = xSql & "      OR CASE WHEN '" & apstrTimeFrom & "' >= '00:00' AND '" & apstrTimeFrom & "' < '" & xShiftTime & "'"
			xSql = xSql & "              THEN '" & Cstr(Cint(Left(apstrTimeFrom,2)) + 24) & ":" & Right(apstrTimeFrom,2) & "'"
			xSql = xSql & "              ELSE '" & apstrTimeFrom & "'"
			xSql = xSql & "         END < CASE WHEN 退勤時間 >= '00:00' AND 退勤時間 <= '" & xShiftTime & "'"
			xSql = xSql & "                    THEN CONVERT(varchar ,LEFT(退勤時間,2)*1 + 24) + ':' + RIGHT(退勤時間,2)"
			xSql = xSql & "                    ELSE 退勤時間"
			xSql = xSql & "               END"
			xSql = xSql & "        )"
		End If
		If apstrTimeTo <> "" Then
			'Toが入力されている場合
			xSql = xSql & "    AND (CASE WHEN 退勤時間 >= '00:00' AND 退勤時間 <= '" & xShiftTime & "'"
			xSql = xSql & "              THEN CONVERT(varchar ,LEFT(退勤時間,2)*1 + 24) + ':' + RIGHT(退勤時間,2)"
			xSql = xSql & "              ELSE 退勤時間"
			xSql = xSql & "         END <= CASE WHEN '" & apstrTimeTo & "' >= '00:00' AND '" & apstrTimeTo & "' <= '" & xShiftTime & "'"
			xSql = xSql & "                    THEN '" & Cstr(Cint(Left(apstrTimeTo,2)) + 24) & ":" & Right(apstrTimeTo,2) & "'"
			xSql = xSql & "                    ELSE '" & apstrTimeTo & "'"
			xSql = xSql & "               END"
			xSql = xSql & "      OR CASE WHEN 出勤時間 >= '00:00' AND 出勤時間 < '" & xShiftTime & "'"
			xSql = xSql & "              THEN CONVERT(varchar ,LEFT(出勤時間,2)*1 + 24) + ':' + RIGHT(出勤時間,2)"
			xSql = xSql & "              ELSE 出勤時間"
			xSql = xSql & "         END < CASE WHEN '" & apstrTimeTo & "' >= '00:00' AND '" & apstrTimeTo & "' <= '" & xShiftTime & "'"
			xSql = xSql & "                     THEN '" & Cstr(Cint(Left(apstrTimeTo,2)) + 24) & ":" & Right(apstrTimeTo,2) & "'"
			xSql = xSql & "                     ELSE '" & apstrTimeTo & "'"
			xSql = xSql & "                END"
			xSql = xSql & "        )"
		End If
		'SQL実行
		objConn.EXECUTE xSql,xCount
		If err <> 0 Then
			'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afInsertWorkTable(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asDispHTML(99)
			Exit Function
		End If
	End If
	
	'** 労働時間が入力された場合 **
	'** ※労働時間は、検索部の店舗・部署を見るようにする※ **
	If apstrWorkTimeFrom <> "" Or apstrWorkTimeTo <> "" Then
		xSql = ""
		xSql = xSql & " UPDATE WE_ｼﾌﾄ入力"
		xSql = xSql & "    SET 労働時間ﾌﾗｸﾞ = 1"
		xSql = xSql & "  WHERE SESSIONID = '"  & apstrSessionId & "'"
		xSql = xSql & "    AND 作成日時 = '"  & apstrCreateDate & "'"
		xSql = xSql & "    AND 年月日 = '" & vDate & "'"
		xSql = xSql & "    AND 社員CD IN (SELECT 社員CD"
		xSql = xSql & "                     FROM WE_ｼﾌﾄ入力"
		xSql = xSql & "                    WHERE SESSIONID = '"  & apstrSessionId & "'"
		xSql = xSql & "                      AND 作成日時 = '"  & apstrCreateDate & "'"
		xSql = xSql & "                      AND 年月日 = '" & vDate & "'"
		xSql = xSql & "                      AND WE_ｼﾌﾄ入力.企業CD = " & aglngKigyoCd
		xSql = xSql & "                    GROUP BY 社員CD"
		xSql = xSql & "                   HAVING"
		If apstrWorkTimeFrom <> "" Then
			xSql = xSql & "                          SUM(労働時間) > " & apstrWorkTimeFrom
			If apstrWorkTimeTo <> "" Then
				xSql = xSql & "                      AND SUM(労働時間) <= " & apstrWorkTimeTo
			End If
		Else
			xSql = xSql & "                          SUM(労働時間) <= " & apstrWorkTimeTo
		End If
		xSql = xSql & "                  )"
		'SQL実行
		objConn.EXECUTE xSql,xCount
		If err <> 0 Then
			'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afInsertWorkTable(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asDispHTML(99)
			Exit Function
		End If
	End If
	
	'** 休憩時間が入力された場合 **
	If apstrRestTime <> "" Then
		'ｼﾌﾄ開始時間のｾｯﾄ
		xShiftTime = Cstr(agstrKaisiTime) & ":00"
		'休憩がある対象ﾃﾞｰﾀを取得
		xSql = ""
		xSql = xSql & " SELECT 社員CD,年月日"
		xSql = xSql & "       ,CASE WHEN 出勤時間 >= '" & xShiftTime & "' THEN 出勤時間"
		xSql = xSql & "             ELSE CONVERT(varchar,CONVERT(int,LEFT(出勤時間,2))+24) + RIGHT(出勤時間,3) END AS 出勤時間"
		xSql = xSql & "       ,CASE WHEN 退勤時間 = '00:00' THEN '24:00'"
		xSql = xSql & "             ELSE"
		xSql = xSql & "                  CASE WHEN 出勤時間 >= '" & xShiftTime & "' THEN 退勤時間"
		xSql = xSql & "                       ELSE CONVERT(varchar,CONVERT(int,LEFT(退勤時間,2))+24) + RIGHT(退勤時間,3) END"
		xSql = xSql & "        END AS 退勤時間"
		xSql = xSql & "       ,CASE WHEN 出勤時間 >= '" & xShiftTime & "' THEN 0 ELSE 1 END AS 当日ﾌﾗｸﾞ"
		xSql = xSql & "   FROM WE_ｼﾌﾄ入力"
		xSql = xSql & "  WHERE SESSIONID = '"  & apstrSessionId & "'"
		xSql = xSql & "    AND 作成日時 = '"  & apstrCreateDate & "'"
		xSql = xSql & "    AND 年月日 = '" & vDate & "'"
		xSql = xSql & "    AND 社員CD IN (SELECT 社員CD FROM WE_ｼﾌﾄ入力"
		xSql = xSql & "                    WHERE SESSIONID = '"  & apstrSessionId & "'"
		xSql = xSql & "                      AND 作成日時 = '"  & apstrCreateDate & "'"
		xSql = xSql & "                      AND 年月日 = '" & vDate & "'"
		xSql = xSql & "                      AND 勤務区分 < 2"
		xSql = xSql & "                    GROUP BY 社員CD)"
		xSql = xSql & "ORDER BY 社員CD,年月日,当日ﾌﾗｸﾞ,出勤時間"
		'検索データの取得
		Select Case cfMkArraySearchData(xSql,xCount,xRestArray,False)
			Case SQL_NG
			'エラー時
				Call csOutputLogTxt(err.number, "afInsertWorkTable(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
				Call asDispHTML(99)
				Exit Function
			Case SQL_DATA_NONE
			'データ無し
			Case SQL_SUCCESS
			'データ有り
				'初期化
				xRestShainCd = ""
				xRestTime    = 0
				xBackShainCd = 0
				'社員CDでﾙｰﾌﾟ
				For xIdx = 0 To Ubound(xRestArray,2)
					If Clng(xRestArray(CON_SHAIN,xIdx)) = Clng(xBackShainCd) Then
					'社員CDが同じ
						'休憩時間を求める
						xRestTime = xRestTime + afSetTimeToRestMinute(xBackTime,xRestArray(CON_IN,xIdx))
					Else
						If xIdx <> 0 And Clng(xRestTime) < Clng(apstrRestTime) Then
						'休憩時間が指定した休憩時間未満の場合
							'社員CDをｾｯﾄ
							If xRestShainCd = "" Then
								xRestShainCd = Cstr(xBackShainCd)
							Else
								xRestShainCd = Cstr(xRestShainCd) & "," & Cstr(xBackShainCd)
							End If
						End If
						xRestTime = 0
					End If
					xBackShainCd = xRestArray(CON_SHAIN,xIdx)
					xBackTime    = xRestArray(CON_OUT,xIdx)
					'最終行
					If xIdx = Ubound(xRestArray,2) And Clng(xRestTime) < Clng(apstrRestTime) Then
					'休憩時間が指定した休憩時間未満の場合
						'ｷｰCDをｾｯﾄ
						If xRestShainCd = "" Then
							xRestShainCd = Cstr(xBackShainCd)
						Else
							xRestShainCd = Cstr(xRestShainCd) & "," & Cstr(xBackShainCd)
						End If
					End If
				Next

				'ﾌﾗｸﾞを立てる処理
				If xRestShainCd <> "" Then
					'指定した休憩時間未満のﾃﾞｰﾀが存在した場合
					xSql = ""
					xSql = xSql & " UPDATE WE_ｼﾌﾄ入力"
					xSql = xSql & "    SET 休憩時間ﾌﾗｸﾞ = 1"
					xSql = xSql & "  WHERE SESSIONID = '"  & apstrSessionId & "'"
					xSql = xSql & "    AND 作成日時 = '"  & apstrCreateDate & "'"
					xSql = xSql & "    AND 年月日 = '" & vDate & "'"
					xSql = xSql & "    AND 社員CD IN (" & xRestShainCd & ")"
					'SQL実行
					objConn.EXECUTE xSql,xCount
					If err <> 0 Then
						'ｴﾗｰ
						Call csOutputLogTxt(err.number, "afInsertWorkTable(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
						Call asDispHTML(99)
						Exit Function
					End If
				End If
		End Select
	End If

	afInsertWorkTable = True

End Function
%>

<%
Function afSetTimeToRestMinute(vFromTime,vToTime)
'************************************************************************
'*  関数名　　: Function afSetTimeToRestMinute() 
'*  機能概要　: 二つの時間から、分(休憩時間)を求める
'*  引数　　　: vFromTime : 開始時間(HH:MM)
'*  　　　　　: vToTime   : 終了時間(HH:MM)
'*  戻り値　　: 休憩時間(分)
'*  備考　　　: 単純に分に直して差をもとめているだけなので、
'*  　　　　　: 日またぎ処理後(24時間足す)の値を渡すように。
'*  更新履歴　: Rev 11.10.4 新規作成 by 神田
'************************************************************************
Dim xFrom
Dim xTo
Dim xReturn

	'分に直す
	xFrom = Cint(Left(vFromTime,2)) * 60 + Cint(Right(vFromTime,2))
	xTo   = Cint(Left(vToTime,2)) * 60 + Cint(Right(vToTime,2))
	
	'差分を求める
	xReturn = xTo - xFrom
	If xReturn < 0 Then
		xReturn = 0
	End If
	
	afSetTimeToRestMinute = xReturn

End Function
%>

<%
Function afGetTotalData()
'************************************************************************
'*  関数名　　: Function afGetTotalData() 
'*  機能概要　: 総労働時間・人件費・人件費率を取得
'*  引数　　　: 無し
'*  戻り値　　: True : 成功  False : 失敗
'*  備考　　　: 
'*  更新履歴　: Rev 11.10.4 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xCount
Dim xData()

On Error Resume Next

	afGetTotalData = False

	xSql = ""
	xSql = xSql & " SELECT ISNULL(TBL_ｼﾌﾄ入力.総労働時間,0) AS 総労働時間"
	xSql = xSql & "       ,ISNULL(TBL_ｼﾌﾄ入力.人件費,0) AS 人件費"
	If Cint(apintKensakuJouken) <> 2 Then
	'年月日の場合
'		xSql = xSql & "       ,ISNULL(CASE WHEN A_日別売上予算F.金額 = 0 OR A_日別売上予算F.金額 IS NULL"
'		xSql = xSql & "                    THEN 0"
'		xSql = xSql & "                    ELSE CASE TBL_ｼﾌﾄ入力.金額計算端数"
'		xSql = xSql & "                              WHEN 0 THEN ROUND( TBL_ｼﾌﾄ入力.人件費 / A_日別売上予算F.金額 * 100 + 0.499,0)"
'		xSql = xSql & "                              WHEN 1 THEN FLOOR( TBL_ｼﾌﾄ入力.人件費 / A_日別売上予算F.金額 * 100 )"
'		xSql = xSql & "                              WHEN 2 THEN ROUND( TBL_ｼﾌﾄ入力.人件費 / A_日別売上予算F.金額 * 100 ,0)"
'		xSql = xSql & "                         END"
'		xSql = xSql & "               END,0) AS 人件費率"

		xSql = xSql & "       ,ISNULL(CASE WHEN A_日別売上予算F.金額 = 0 OR A_日別売上予算F.金額 IS NULL"
		xSql = xSql & "                    THEN 0"
		xSql = xSql & "                    ELSE ROUND( TBL_ｼﾌﾄ入力.人件費 / A_日別売上予算F.金額 * 100 ,2)"
		xSql = xSql & "               END,0) AS 人件費率"
	End If
	xSql = xSql & "   FROM (SELECT WE_ｼﾌﾄ入力.企業CD"
	xSql = xSql & "               ,WE_ｼﾌﾄ入力.店舗CD"
	If Cint(apintKensakuJouken) <> 2 Then
		xSql = xSql & "               ,WE_ｼﾌﾄ入力.年月日"
	End If
	If aglngSelBusyoCd <> "NOSELECT" Then
		xSql = xSql & "               ,WE_ｼﾌﾄ入力.部署CD"
	End If
	xSql = xSql & "               ,M_勤怠基本.金額計算端数"
	xSql = xSql & "               ,SUM(WE_ｼﾌﾄ入力.労働時間) AS 総労働時間"
	xSql = xSql & "               ,CASE M_勤怠基本.金額計算端数"
	xSql = xSql & "                     WHEN 0 THEN ROUND(SUM(WE_ｼﾌﾄ入力.人件費) + 0.499,0)"
	xSql = xSql & "                     WHEN 1 THEN FLOOR(SUM(WE_ｼﾌﾄ入力.人件費))"
	xSql = xSql & "                     WHEN 2 THEN ROUND(SUM(WE_ｼﾌﾄ入力.人件費),0)"
	xSql = xSql & "                END AS 人件費"
	xSql = xSql & "           FROM WE_ｼﾌﾄ入力"
	xSql = xSql & "           LEFT JOIN M_勤怠基本"
	xSql = xSql & "             ON WE_ｼﾌﾄ入力.企業CD = M_勤怠基本.企業CD"
	xSql = xSql & "          WHERE WE_ｼﾌﾄ入力.SESSIONID = '" & apstrSessionId & "'"
	xSql = xSql & "            AND WE_ｼﾌﾄ入力.作成日時 = '" & apstrCreateDate & "'"
	xSql = xSql & "            AND WE_ｼﾌﾄ入力.企業CD = " & aglngKigyoCd
	xSql = xSql & "            AND WE_ｼﾌﾄ入力.店舗CD = " & aglngSelTenpoCd
	If aglngSelBusyoCd <> "NOSELECT" Then
		xSql = xSql & "            AND WE_ｼﾌﾄ入力.部署CD = " & aglngSelBusyoCd
	End If
	xSql = xSql & "          GROUP BY WE_ｼﾌﾄ入力.企業CD"
	xSql = xSql & "                  ,WE_ｼﾌﾄ入力.店舗CD"
	If Cint(apintKensakuJouken) <> 2 Then
		xSql = xSql & "                  ,WE_ｼﾌﾄ入力.年月日"
	End If
	If aglngSelBusyoCd <> "NOSELECT" Then
		xSql = xSql & "                  ,WE_ｼﾌﾄ入力.部署CD"
	End If
	xSql = xSql & "                  ,M_勤怠基本.金額計算端数"
	xSql = xSql & "        )TBL_ｼﾌﾄ入力"
	If Cint(apintKensakuJouken) <> 2 Then
		xSql = xSql & "   LEFT JOIN A_日別売上予算F"
		xSql = xSql & "     ON TBL_ｼﾌﾄ入力.企業CD = A_日別売上予算F.企業CD"
		xSql = xSql & "    AND TBL_ｼﾌﾄ入力.店舗CD = A_日別売上予算F.店舗CD"
		xSql = xSql & "    AND TBL_ｼﾌﾄ入力.年月日 = A_日別売上予算F.売上日"
	End If
	'検索データの取得
	Select Case cfMkArraySearchData(xSql,xCount,xData,False)	
		Case SQL_NG
		'エラー時
			Call csOutputLogTxt(err.number, "afGetTotalData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asDispHTML(99)
			Exit Function
		Case SQL_DATA_NONE
		'データ無し
			apintTotalWorkTime = 0
			apintTotalJinkenhi = 0
			apintJinkenhiritu  = 0
		Case SQL_SUCCESS
		'データ有り
			apintTotalWorkTime = xData(0,0)
			apintTotalJinkenhi = xData(1,0)
			If Cint(apintKensakuJouken) <> 2 Then
				apintJinkenhiritu  = xData(2,0)
			End If
	End Select

	afGetTotalData = True

End Function
%>

<%
Function afGetAlertData()
'************************************************************************
'*  関数名　　: Function afGetAlertData() 
'*  機能概要　: 警告条件データを取得
'*  引数　　　: 無し
'*  戻り値　　: True : 成功  False : 失敗
'*  備考　　　: 
'*  更新履歴　: Rev 11.10.4 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xWhereTime		'時間指定条件文
Dim xWhereWorkTime	'労働時間条件文
Dim xWhereRestTime	'休憩時間条件文
Dim xWhereText
Dim xIdx

	afGetAlertData = False

	'条件文を初期化
	xWhereTime     = ""
	xWhereWorkTime = ""
	xWhereRestTime = ""
	'** 時間指定が入力された場合 **
	If apstrTimeFrom <> "" Or apstrTimeTo <> "" Then
		xWhereTime = "MAX(時間指定ﾌﾗｸﾞ) > 0"
	End If
	'** 労働時間が入力された場合 **
	If apstrWorkTimeFrom <> "" Or apstrWorkTimeTo <> "" Then
		xWhereWorkTime = "MAX(労働時間ﾌﾗｸﾞ) > 0"
	End If
	'** 休憩時間が入力された場合 **
	If apstrRestTime <> "" Then
		xWhereRestTime = "MAX(休憩時間ﾌﾗｸﾞ) > 0"
	End If
	'WHERE部
	xWhereText = " HAVING MAX(時間指定ﾌﾗｸﾞ) + MAX(労働時間ﾌﾗｸﾞ) + MAX(休憩時間ﾌﾗｸﾞ) > 0"
	If xWhereTime <> "" Or xWhereWorkTime <> "" Or xWhereRestTime <> "" Then
		'①条件式が存在
		xWhereText = " HAVING "
		If xWhereTime <> "" Then
			'②時間指定条件が存在
			xWhereText = xWhereText & xWhereTime
			If xWhereWorkTime = "" And xWhereRestTime = "" Then
				'③労働時間・休憩時間条件がどちらも無し

			ElseIf xWhereWorkTime <> "" And xWhereRestTime <> "" Then
				'③労働時間・休憩時間条件が存在
				xWhereText = xWhereText & " OR (" & xWhereWorkTime & " AND " & xWhereRestTime & ")"
			Else
				'③労働時間・休憩時間どちらか存在
				xWhereText = xWhereText & " OR " & xWhereWorkTime & xWhereRestTime
			End If
		Else
			'②時間指定条件が無し
			If xWhereWorkTime <> "" And xWhereRestTime <> "" Then
				'③労働時間・休憩時間条件が存在
				xWhereText = xWhereText & xWhereWorkTime & " AND " & xWhereRestTime
			Else
				'③労働時間・休憩時間どちらか存在
				xWhereText = xWhereText & xWhereWorkTime & xWhereRestTime
			End If
		End If
	End If

	xSql = ""
	xSql = xSql & " SELECT 企業CD,社員CD,年月日"
	xSql = xSql & "       ,MAX(時間指定ﾌﾗｸﾞ) AS 時間指定ﾌﾗｸﾞ"
	xSql = xSql & "       ,MAX(労働時間ﾌﾗｸﾞ) AS 労働時間ﾌﾗｸﾞ"
	xSql = xSql & "       ,MAX(休憩時間ﾌﾗｸﾞ) AS 休憩時間ﾌﾗｸﾞ"
	xSql = xSql & "   FROM WE_ｼﾌﾄ入力"
	xSql = xSql & "  WHERE WE_ｼﾌﾄ入力.SESSIONID = '" & apstrSessionId & "'"
	xSql = xSql & "    AND WE_ｼﾌﾄ入力.作成日時 = '" & apstrCreateDate & "'"
	xSql = xSql & "    AND WE_ｼﾌﾄ入力.企業CD = " & aglngKigyoCd
	xSql = xSql & "  GROUP BY 企業CD,社員CD,年月日"
	xSql = xSql & xWhereText
	'検索データの取得
	Select Case cfMkArraySearchData(xSql,aplngAlertCount,apstrAlertData,False)
		Case SQL_NG
		'エラー時
			Call csOutputLogTxt(err.number, "afGetAlertData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asDispHTML(99)
			Exit Function
	End Select

	afGetAlertData = True

End Function
%>

<%
Sub asEditHTML_Jugyoin()
'************************************************************************
'*  関数名　　: Sub asEditHTML_Jugyoin() 
'*  版数　　　: 001
'*  機能概要　: 明細表示HTML文作成(従業員別)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/16 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xRow
Dim xCol
Dim xIdx
Dim xstrTemp
Dim xintTemp	
Dim xTempColor	'ｶﾗｰ
Dim xOuen
Dim apstrDisable
Dim apstrCheck
Dim apstrMsg
Dim xAlertIdx
Dim xAlertBgColor
Dim xAlertFntColor
Dim xOnLoad

	'HTML文作成
	call asCreateJava
	
	if agcurRoudoTime = 0 then
		agcurRoudoTime = "　"
	else
		agcurRoudoTime = FormatNumber(agcurRoudoTime,2,-1)
	end if

	if aglngSelBusyoCd="NOSELECT" then
		apstrMsg = "店舗"
	else
		apstrMsg = "部署"
	end if

	xOnLoad = ""
	If Cstr(agintPhase) = "1" Then
		'再計算の場合
		xOnLoad = "afKeisanNinzu(1,0);"
	End If
%>
<body onload="afDispSyainNm();parent.fraTitle.asWinClose();parent.fraCommand.location.href='command.asp?hidCommandPhase=1';
              asSetCheckAndWorkTime(<%=cfArrayCount(agstrShiftData,2) / 2 - 1%>);<%=xOnLoad%>"
      onunload="asWindowChk();" onkeydown="ajCheckKey();">

	<div style="height:65px; position:relative;">
	<table width="100%">
	<form action="meisai.asp" method="post" name="frmTime" target="_self">
	<tr height="25px">
		<td width="25%" valign="top" >
			<input type="button" onclick="afScrollCtl('h',-1);" value="←" style="width:27px; height:22px" name="btnLeft">
			<input type="button" onclick="afScrollCtl('v',-1);" value="↑" style="width:27px; height:22px" name="btnUp">
			<input type="button" onclick="afScrollCtl('v',1);" value="↓" style="width:27px; height:22px" name="btnDown">
			<input type="button" onclick="afScrollCtl('h',1);" value="→" style="width:27px; height:22px" name="btnRight">
			<b><font color="blue">スクロール</font></b>
			<input type="hidden" name="hidRow" value="-1">
			<input type="hidden" name="hidCol" value="-1"></td>
		<td width="540px" valign="top" align="right">
			<table border="0" width="100%">
			<tr height="20px">
				<td width="20px" bgcolor="<%=COLOR_YOTEI_TENPO%>"></td>
				<td width="20px" bgcolor="<%=COLOR_SHIFT_TENPO%>"></td>
				<td width="140px">他店舗情報</td>
				<td width="20px" bgcolor="<%=COLOR_YOTEI_OUEN%>"></td>
				<td width="20px" bgcolor="<%=COLOR_SHIFT_OUEN%>"></td>
				<td width="140px">他部署情報</td>
				<td width="20px" bgcolor="<%=COLOR_YOTEI%>"></td>
				<td width="20px" bgcolor="<%=COLOR_SHIFT%>"></td>
				<td width="140px">自<%=apstrMsg%>情報</td></tr></table></td>
		<td width="*" valign="top" align="right">
			<input type="hidden" name="hidPhase" value="2">
			<input type="hidden" name="hidShiftTime" value="<%=cint(agstrKaisiTime)%>">
			<input type="hidden" name="hidMaxRow" value="<%=cfArrayCount(agstrShiftData,2) / 2 - 1%>"></td>
	</tr></table>

	<table style="position:absolute; bottom:0px;" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor=<% = GE_TABLE_BORDERCOLOR %> 
		 bordercolordark=<% = GE_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = GE_TABLE_BORDERCOLORLIGHT %>>
		<tr height="28px" align="center">
			<td width="100px" bgcolor="<% = GE_TABLE_TITLE %>"><font color="white">総労働時間</font></td>
			<td width="80px"  bgcolor="<% = GE_TABLE_FIELD %>" align="right">&nbsp;<%= FormatNumber(apintTotalWorkTime,2,-1) %>時間</td>
			<td width="70px"  bgcolor="<% = GE_TABLE_TITLE %>"><font color="white">人件費</font></td>
			<td width="80px"  bgcolor="<% = GE_TABLE_FIELD %>" align="right">&nbsp;<%= cfChgKingaku(apintTotalJinkenhi) %>円</td>
		</tr>
	</table>
	</div>
	
	<div id="Layer_Main" style="position:absolute; width:100%; height:88%; z-index:1;top: 65px;">
<%		'ヘッダー部		%>
		<div id="Layer_Top" style="position:absolute; width:25%; height:20%; z-index:1;top: 0px;">
			<table BORDER="1" height="100%" width="100%" CELLSPACING="0" CELLPADDING="0" bordercolor=<% = GE_TABLE_BORDERCOLOR %> 
				 bordercolordark=<% = GE_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = GE_TABLE_BORDERCOLORLIGHT %>>
			<tr height="60%" align="center" bgcolor=<% = GE_TABLE_TITLE %>>
				<td width="20%"><input type="button" value="計算" name="btnReKeisan" style="width:100%" onclick="afKeisanNinzu(1);"></td>
				<td width="15%"><font color="white">日数</font></td>
				<td width="25%" bgcolor=<% = GE_TABLE_FIELD %> align="right" id="idNisu"><%=agintNisu%>日</td>
				<td width="20%" bgcolor=<% = GE_TABLE_FIELD %> align="right" id="idRoudouKei">&nbsp;<%'=agcurRoudoTime%></td></tr>
			<tr height="40%" align="center" bgcolor=<% = GE_TABLE_TITLE %>>
				<td width="30%"><font color="white">日付</font></td>
				<td width="15%"><font color="white">曜日</font></td>
				<td width="25%"><font color="white">出勤</font></td>
				<td width="30%"><font color="white">労働</font></td></tr></table></div>
				
<%		'ヘッダー(時間)部		%>
		<div id="LayHed" style="overflow: hidden ;position:absolute; width:75%; height:20%; z-index:1;top: 0px;left:25%;">
			<table BORDER="1" width="1000px" height="100%" CELLSPACING="0" CELLPADDING="0" bordercolor=<% = GE_TABLE_BORDERCOLOR %> 
				 bordercolordark=<% = GE_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = GE_TABLE_BORDERCOLORLIGHT %>>
			<tr height="60%" align="center" bgcolor=<% = GE_TABLE_TITLE %>>
<%	
	for xCol = 0 to 23
		'人員数計算
		xintTemp = 0
		for xIdx = 0 to 3
			for xRow = 0 to cfArrayCount(agstrShiftData,2) / 2 - 1
				if agstrShiftData(xCol*4+xIdx+COLIDX_LEFTTIME,xRow*2+1) = "1" or (agstrShiftData(xCol*4+xIdx+COLIDX_LEFTTIME,xRow*2+1) = "2" and aglngSelBusyoCd = "NOSELECT") then
					xintTemp = xintTemp + 1
				end if
			next
		next
		xintTemp = Round(xintTemp/4 + 0.49)	'切上げ
		if xintTemp = 0 then
			xintTemp = "&nbsp;"
		end if			
%>
				<td width="4%" id="idNinzu<%=xCol%>" bgcolor=<% = GE_TABLE_FIELD %>><%=xintTemp%></td>
<%		
	next
%>			
				<td bgcolor=<% = GE_TABLE_TITLE %> rowspan="2" width="4%"><font color="white">応援</font></td></tr>
			<tr height="40%" align="center">
<%	
	xCol = cint(agstrKaisiTime)
	Do 
%>
				<td bgcolor=<% = GE_TABLE_TITLE %>><font color="white"><%=xCol%></font></td>
<%		
		xCol = xCol + 1
		if xCol >= 24 then
			xCol = 0
		end if
	Loop until cint(xCol)=cint(agstrKaisiTime)	
%>
			</tr></table></div>
<%		'従業員		%>
		<div id="LayName" style="overflow: hidden;position:absolute; width:25%; height:74%; z-index:1;top: 20%;">
			<table BORDER="1" width="100%" CELLSPACING="0" CELLPADDING="0" bordercolor=<% = GE_TABLE_BORDERCOLOR %> 
				 bordercolordark=<% = GE_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = GE_TABLE_BORDERCOLORLIGHT %>>
<% 
	for xRow = 0 to cfArrayCount(agstrShiftData,2) / 2 - 1
		'店舗CD比較
		if cstr(agstrShiftData(COLIDX_TENPO,xRow*2))=cstr(aglngSelTenpoCd) then
			'部署CD比較
			if aglngSelBusyoCd<>"NOSELECT" and cstr(agstrShiftData(COLIDX_BUSYO,xRow*2))<>cstr(aglngSelBusyoCd) then
				xTempColor = "Khaki"
				xOuen = "1"
			else
				xTempColor = GE_TABLE_FIELD
				xOuen = "0"
			end if
		else
			xTempColor = "Khaki"
			xOuen = "1"
		end if
		if agstrShiftData(COLIDX_KINMUKBN,xRow*2) = "0" then
			apstrCheck = "checked"
		else
			apstrCheck = ""
		end if
		if xOuen = "1" and agstrShiftData(COLIDX_KINMUKBN,xRow*2) >= "2" then
			apstrDisable = "disabled"
		else
			apstrDisable = ""
		end if

		'警告条件にあてはまるかどうか
		xAlertBgColor  = xTempColor
		xAlertFntColor = ""
		If aplngAlertCount > 0 Then
			For xAlertIdx = 0 To Ubound(apstrAlertData,2)
				If Cstr(Trim(agstrShiftData(COLIDX_DATE,xRow*2))) = Cstr(Trim(apstrAlertData(2,xAlertIdx))) Then
				'警告条件に当てはまる
					xAlertBgColor  = P_CON_BGCOLOR_ALERT
					xAlertFntColor = P_CON_FONTCOLOR_ALERT
					Exit For
				End If
			Next
		End If
%>
			<tr height="34px" align="center" bgcolor=<% = xTempColor %>>
			<!--日付-->
				<td width="30%" align="right" bgcolor="<%= xAlertBgColor %>">
					<font color="<%= xAlertFntColor %>"><%=Datepart("d",agstrShiftData(COLIDX_DATE,xRow*2))%></font>
					<input type="hidden" name="hidOuen<%=xRow%>" value="<%=xOuen%>">
					<input type="hidden" name="hidSyaiCd<%=xRow%>" value="<%=agstrShiftData(COLIDX_SYAINCD,xRow*2)%>">
					<input type="hidden" name="hidTenpo<%=xRow%>" value="<%=aglngSelTenpoCd%>">
<%
	if aglngSelBusyoCd="NOSELECT" then
%>
					<input type="hidden" name="hidBusyo<%=xRow%>" value="<%=agstrShiftData(COLIDX_BUSYO,xRow*2)%>">
<%
	else
%>
					<input type="hidden" name="hidBusyo<%=xRow%>" value="<%=aglngSelBusyoCd%>">
<%
	end if
%>
					<input type="hidden" name="hidDay<%=xRow%>" value="<%=agstrShiftData(COLIDX_DATE,xRow*2)%>">
				</td>
			<!--曜日-->
				<td width="15%" bgcolor="<%= xAlertBgColor %>">
					<font color="<%= xAlertFntColor %>"><%=Format(agstrShiftData(COLIDX_DATE,xRow*2),"aaa")%></font>
				</td>
			<!--出勤CheckBox-->
				<td width="25%" align="center">
					<input type="checkbox" name="hidKinKbn<%=xRow%>" value="<%=agstrShiftData(COLIDX_KINMUKBN,xRow*2)%>" 
					<%=apstrDisable%> onclick="afKinmuKbn(<%=xRow%>);afAutoKinmSet(<%=xRow%>);" <%=apstrCheck%> ></td>
<%
		if IsNull(agstrShiftData(COLIDX_ROUDOTIME,xRow*2)) or agstrShiftData(COLIDX_ROUDOTIME,xRow*2)="" then
			xstrTemp = "　"
		else
			xstrTemp = FormatNumber(agstrShiftData(COLIDX_ROUDOTIME,xRow*2),2,-1)
		end if
%>
			<!--労働時間-->
				<td width="30%" align="right" id="idTime<%=xRow%>"><%=xstrTemp%></td>
			</tr>
<%
	next
%>
			</table></div>
<%	'時間
	Call asCommonHTML

	'共通hidden項目
	Call asCommonHidden()
%>

	</form>
</body>
</html>
<%
end sub

Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示HTML文作成(日別)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/16 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xRow
Dim xCol
Dim xIdx
Dim xstrTemp
Dim xintTemp	
Dim xTempColor	'ｶﾗｰ
Dim xOuen
Dim apstrDisable
Dim apstrCheck
Dim apstrMsg
Dim apintHituyouJinin(47)
Dim apstrHaichi(47,1)
Dim apfontColor
Dim xAlertIdx
Dim xAlertBgColor
Dim xAlertFntColor
Dim xOnLoad


	if aglngSelBusyoCd="NOSELECT" then
		apstrMsg = "店舗"
	else
		apstrMsg = "部署"
	end if

	'共通JavaScript関数
	Call asCreateJava

	'OnLoad処理
	xOnLoad = ""
	If Cstr(agintPhase) = "3" Then
		xOnLoad = xOnLoad & "afScrollCtl('v'," & aglngDataCnt & ");"
		xOnLoad = xOnLoad & "parent.fraSearch.asSetSyainSubWin_Top();"
	End If

'HTML文作成
%>
<body onload="afDispSyainNm();parent.fraTitle.asWinClose();parent.fraCommand.location.href='command.asp?hidCommandPhase=1';<%=xOnLoad%>
              asSetCheckAndWorkTime(<%=aglngDataCnt -1%>);"
      onunload="asWindowChk();" onkeydown="ajCheckKey();">

	<div style="height:65px; position:relative;">
	<table width="100%">
	<form action="meisai.asp" method="post" name="frmTime" target="_self">
	<tr height="25px">
		<td width="25%" valign="top">
			<input type="button" onclick="afScrollCtl('h',-1);" value="←" style="width:27px; height:22px" name="btnLeft">
			<input type="button" onclick="afScrollCtl('v',-1);" value="↑" style="width:27px; height:22px" name="btnUp">
			<input type="button" onclick="afScrollCtl('v',1);" value="↓" style="width:27px; height:22px" name="btnDown">
			<input type="button" onclick="afScrollCtl('h',1);" value="→" style="width:27px; height:22px" name="btnRight">
			<b><font color="blue">スクロール</font></b>
			<input type="hidden" name="hidRow" value="-1">
			<input type="hidden" name="hidCol" value="-1">
			</td>
		<td width="540px" valign="top" align="right">
			<table border="0" width="100%">
			<tr height="20px">
				<td width="20px" bgcolor="<%=COLOR_YOTEI_TENPO%>"></td>
				<td width="20px" bgcolor="<%=COLOR_SHIFT_TENPO%>"></td>
				<td width="140px" rowspan="2">他店舗情報</td>
				<td width="20px" bgcolor="<%=COLOR_YOTEI_OUEN%>"></td>
				<td width="20px" bgcolor="<%=COLOR_SHIFT_OUEN%>"></td>
				<td width="140px" rowspan="2">他部署情報</td>
				<td width="20px" bgcolor="<%=COLOR_YOTEI%>"></td>
				<td width="20px" bgcolor="<%=COLOR_SHIFT%>"></td>
				<td width="140px" rowspan="2">自<%=apstrMsg%>情報</td></tr></table></td>
		<td width="*" valign="top" align="right">
			<input type="hidden" name="hidPhase" value="2">
			<input type="hidden" name="hidShiftTime" value="<%=cint(agstrKaisiTime)%>">
			<input type="hidden" name="hidMaxRow" value="<%=cfArrayCount(agstrShiftData,2) / 2 - 1%>"></td>
	</tr></table>

	<table style="position:absolute; bottom:0px;" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor=<% = GE_TABLE_BORDERCOLOR %> 
		 bordercolordark=<% = GE_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = GE_TABLE_BORDERCOLORLIGHT %>>
		<tr height="28px" align="center">
			<td width="100px" bgcolor="<% = GE_TABLE_TITLE %>"><font color="white">総労働時間</font></td>
			<td width="80px"  bgcolor="<% = GE_TABLE_FIELD %>" align="right">&nbsp;<%= FormatNumber(apintTotalWorkTime,2,-1) %>時間</td>
			<td width="70px"  bgcolor="<% = GE_TABLE_TITLE %>"><font color="white">人件費</font></td>
			<td width="80px"  bgcolor="<% = GE_TABLE_FIELD %>" align="right">&nbsp;<%= cfChgKingaku(apintTotalJinkenhi) %>円</td>
			<td width="70px"  bgcolor="<% = GE_TABLE_TITLE %>"><font color="white">人件費率</font></td>
			<td width="80px"  bgcolor="<% = GE_TABLE_FIELD %>" align="right">&nbsp;<%= afFormatHiritsu(apintJinkenhiritu) %>％</td>
		</tr>
	</table>
	</div>

	<div id="Layer_Main" style="position:absolute; width:100%; height:75%; z-index:1;top: 65px;">
<%		'ヘッダー部		%>
		<div id="Layer_Top" style="position:absolute; width:25%; height:20%; z-index:1;top: 0px;">
			<table BORDER="1" height="100%" width="100%" CELLSPACING="0" CELLPADDING="0" bordercolor=<% = GE_TABLE_BORDERCOLOR %> 
				 bordercolordark=<% = GE_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = GE_TABLE_BORDERCOLORLIGHT %>>
			<tr height="33%" align="center" bgcolor=<% = GE_TABLE_TITLE %>>
				<td colspan="3"><font color="white">必要合計人数</font></td>
				<td rowspan="2">
					<input type="button" value="計算" name="btnReKeisan" style="width:100%" onclick="afKeisanNinzu(2);"></td></tr>
			<tr height="34%" align="center" bgcolor=<% = GE_TABLE_TITLE %>>
				<td colspan="3"><font color="white">合計シフト人数</font></td></tr>
			<tr height="33%" align="center" bgcolor=<% = GE_TABLE_TITLE %>>
				<td width="55%"><font color="white">従業員</font></td>
				<td width="10%"><font color="white">区</font></td>
				<td width="15%"><font color="white">出勤</font></td>
				<td width="20%"><font color="white">労働</font></td></tr></table>
		</div>
				
<%	'◆◆ヘッダー(時間)部◆◆%>
		<div id="LayHed" style="overflow: hidden ;position:absolute; width:75%; height:20%; z-index:1;top: 0px;left:25%;">
			<table BORDER="1" width="1000px" height="100%" CELLSPACING="0" CELLPADDING="0" bordercolor=<% = GE_TABLE_BORDERCOLOR %> 
				 bordercolordark=<% = GE_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = GE_TABLE_BORDERCOLORLIGHT %>>
			<tr height="33%" align="center">
<%	

	on error resume next
    For xCol = 0 To 23
        '必要人員数計算
        xIdx = 0
        apintHituyouJinin(xCol) = 0
        Do Until xIdx >= agintJininCnt
            If CInt(agstrJinin(0, xIdx)) < CInt(agstrKaisiTime) Then
                xintTemp = CInt(agstrJinin(0, xIdx)) - CInt(agstrKaisiTime) + 24
            Else
                xintTemp = CInt(agstrJinin(0, xIdx)) - CInt(agstrKaisiTime)
            End If
            If CInt(xintTemp) = CInt(xCol) Then
                If agstrJinin(1, xIdx) <> "" Then
                    apintHituyouJinin(xCol) = agstrJinin(1, xIdx)
                End If
            End If
            xIdx = xIdx + 1
        Loop
    Next

    For xCol = 0 To 23
        '人員数計算
        apstrHaichi(xCol, 0) = 0
        For xIdx = 0 To 3
            For xRow = 0 To cfArrayCount(agstrShiftData,2)/ 2 - 1
                If cstr(agstrShiftData(xCol * 4 + xIdx + COLIDX_LEFTTIME, xRow * 2 + 1)) = "1" Or (cstr(agstrShiftData(xCol * 4 + xIdx + COLIDX_LEFTTIME, xRow * 2 + 1)) = "2" And aglngSelBusyoCd = "NOSELECT") Then
                    apstrHaichi(xCol, 0) = apstrHaichi(xCol, 0) + 1
                End If
            Next
        Next
        apstrHaichi(xCol, 0) = Round(apstrHaichi(xCol, 0) / 4 + 0.49) '切上げ
        If CInt(apstrHaichi(xCol, 0)) < CInt(apintHituyouJinin(xCol)) Then
            apstrHaichi(xCol, 1) = "red"
        Else
            apstrHaichi(xCol, 1) = "black"
        End If
    Next	
	for xCol = 0 to 23
		if cint(apintHituyouJinin(xCol)) = 0 then
			xintTemp = "&nbsp;"
		else
			xintTemp = cint(apintHituyouJinin(xCol))			
		end if	
%>
				<td style="font-size:90%;width:4%" bgcolor=<% = GE_TABLE_FIELD %> ><font id="idHNinzu<%=xCol%>" color="<%=apstrHaichi(xCol,1)%>"><%=xintTemp%>
					<input name="hidHituyouNinzu<%=xCol%>" value="<%=apintHituyouJinin(xCol)%>" type="hidden"></td>
<%		
	next
%>
				<td rowspan="3" width="4%" bgcolor=<% = GE_TABLE_TITLE %>><font color="white">応援</font></td>
			</tr>
			<tr height="33%" align="center" align="right">
<%	
	for xCol = 0 to 23
		if cint(apstrHaichi(xCol,0)) = 0 then
			xintTemp = "&nbsp;"
		else
			xintTemp = cint(apstrHaichi(xCol,0))
		end if	
%>
				<td bgcolor=<% = GE_TABLE_FIELD %>><font id="idNinzu<%=xCol%>" color="<%=apstrHaichi(xCol,1)%>"><%=xintTemp%></font></td>
<%		
	next
%>
			</tr>		
			<tr height="34%" align="center">
<%	
	xCol = cint(agstrKaisiTime)
	Do 
%>
				<td bgcolor=<% = GE_TABLE_TITLE %>><font color="white"><%=xCol%></font></td>
<%		
		xCol = xCol + 1
		if xCol >= 24 then
			xCol = 0
		end if
	Loop until cint(xCol)=cint(agstrKaisiTime)	
%>
			</tr>
			</table>
		</div>

<%	'◆◆従業員◆◆%>
		<div id="LayName" style="overflow: hidden;position:absolute; width:25%; height:74%; z-index:1;top: 20%;">
			<table id="idTblShain" BORDER="1" width="100%" CELLSPACING="0" CELLPADDING="0" bordercolor=<% = GE_TABLE_BORDERCOLOR %> 
				 bordercolordark=<% = GE_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = GE_TABLE_BORDERCOLORLIGHT %>>
<% 
	for xRow = 0 to aglngDataCnt -1 
		'店舗CD比較
		if cstr(agstrShiftData(COLIDX_TENPO,xRow*2))=cstr(aglngSelTenpoCd) then
			'部署CD比較
			if aglngSelBusyoCd<>"NOSELECT" and cstr(agstrShiftData(COLIDX_BUSYO,xRow*2))<>cstr(aglngSelBusyoCd) then
				xTempColor = "Khaki"
				xOuen = "1"
			else
				xTempColor = GE_TABLE_FIELD
				xOuen = "0"
			end if
		else
			xTempColor = "Khaki"
			xOuen = "1"
		end if
		if agstrShiftData(COLIDX_KINMUKBN,xRow*2) = "0" then
			apstrCheck = "checked"
		else
			apstrCheck = ""
		end if
		if xOuen = "1" and agstrShiftData(COLIDX_KINMUKBN,xRow*2) >= "2" then
			apstrDisable = "disabled"
		else
			apstrDisable = ""
		end if
		
		'警告条件にあてはまるかどうか
		xAlertBgColor  = xTempColor
		xAlertFntColor = ""
		If aplngAlertCount > 0 Then
			For xAlertIdx = 0 To Ubound(apstrAlertData,2)
				If Cstr(Trim(agstrShiftData(COLIDX_SYAINCD,xRow*2))) = Cstr(Trim(apstrAlertData(1,xAlertIdx))) Then
				'警告条件に当てはまる
					xAlertBgColor  = P_CON_BGCOLOR_ALERT
					xAlertFntColor = P_CON_FONTCOLOR_ALERT
					Exit For
				End If
			Next
		End If
%>
			<tr height="17px" align="center" bgcolor=<% = xTempColor %>>
			<!--社員CD-->
				<td width="55%" align="right" bgcolor="<%= xAlertBgColor %>">
					<font color="<%= xAlertFntColor %>"><%=agstrShiftData(COLIDX_SYAINCD,xRow*2)%></font>
					<input type="hidden" name="hidOuen<%=xRow%>" value="<%=xOuen%>">
					<input type="hidden" name="hidSyaiCd<%=xRow%>" value="<%=agstrShiftData(COLIDX_SYAINCD,xRow*2)%>">
					<input type="hidden" name="hidTenpo<%=xRow%>" value="<%=aglngSelTenpoCd%>">
<%
	if aglngSelBusyoCd="NOSELECT" then
%>
					<input type="hidden" name="hidBusyo<%=xRow%>" value="<%=agstrShiftData(COLIDX_BUSYO,xRow*2)%>">
<%
	else
%>
					<input type="hidden" name="hidBusyo<%=xRow%>" value="<%=aglngSelBusyoCd%>">
<%
	end if
%>					<input type="hidden" name="hidDay<%=xRow%>" value="<%=agstrDateFrom%>">
				</td>
			<!--社員区分-->
				<td width="10%" rowspan="2"><%=agstrShiftData(COLIDX_SYAINKBN,xRow*2)%></td>
			<!--出勤CheckBox-->
				<td width="15%" align="center" rowspan="2">
					<input type="checkbox" name="hidKinKbn<%=xRow%>" value="<%=agstrShiftData(COLIDX_KINMUKBN,xRow*2)%>" 
						<%=apstrDisable%> onclick="afKinmuKbn(<%=xRow%>);afAutoKinmSet(<%=xRow%>);" <%=apstrCheck%> >
				</td>
			<!--労働時間-->
<%
		if IsNull(agstrShiftData(COLIDX_ROUDOTIME,xRow*2)) or agstrShiftData(COLIDX_ROUDOTIME,xRow*2)="" then
			xstrTemp = "　"
		else
			xstrTemp = FormatNumber(agstrShiftData(COLIDX_ROUDOTIME,xRow*2),2,-1)
		end if
%>			
				<td width="20%" rowspan="2" align="right" id="idTime<%=xRow%>"><%=xstrTemp%></td>
			</tr>
			<!--社員名-->
			<tr height="17px" bgcolor="<%= xAlertBgColor %>" color="<%= xAlertFntColor %>">
				<td width="45%" align="left">
					<font color="<%= xAlertFntColor %>"><%=agstrShiftData(COLIDX_SYAINNM,xRow*2)%></font>
				</td>
			</tr>
<%
	next
%>
			</table></div>
<%	'時間
	Call asCommonHTML

	'共通hidden項目
	Call asCommonHidden()
%>

		<%'従業員追加%>
		<div style="position:absolute; bottom:5px;">
			<input type="button" name="btnShainAdd" value="従業員追加" onclick="parent.fraSearch.afOpneSyainSubWin_Add();">
		</div>

	</form>

	<%'従業員追加ﾎﾟｯﾌﾟｱｯﾌﾟｳｨﾝﾄﾞｳ引渡し項目%>
	<form name="frmSubShainAdd" method="post" action="syain_add/syain_serch.asp" target="SubWinAdd">
		<input type="hidden" name="hidKigyoCd"    value="<%=aglngKigyoCd%>">
		<input type="hidden" name="hidTenpoCd"    value="<%=aglngSelTenpoCd%>">
		<input type="hidden" name="hidBushoCd"    value="<%=aglngSelBusyoCd%>">
		<input type="hidden" name="hidDate"       value="<%=agstrDateFrom%>">
		<input type="hidden" name="hidBaseDate"   value="<%=Request("hidKitenbi")%>">
		<input type="hidden" name="hidSessionId"  value="<%=apstrSessionId%>">
		<input type="hidden" name="hidCreateDate" value="<%=apstrCreateDate%>">
		<input type="hidden" name="hidKaisiTime"  value="<%=agstrKaisiTime%>">
	</form>

</body>
</html>
<%
end sub
%>

<%
sub asCommonHTML()
'************************************************************************
'*  関数名　　: Sub asCommonHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示HTML文作成(共通)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/16 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xRow
Dim xCol
Dim xCol2
Dim xTime
Dim xstrTemp
Dim xintTemp	
Dim xTempColor	'ｶﾗｰ
		
		'時間
%>
	<div id="LayMeisai" style="overflow: hidden;position:absolute; width:75%; height:74%; z-index:1;top: 20%;left:25%">
		<table id="idTblTime" BORDER="1" width="1000px" CELLSPACING="0" CELLPADDING="0" bordercolor=<% = GE_TABLE_BORDERCOLOR %> 
				 bordercolordark=<% = GE_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = GE_TABLE_BORDERCOLORLIGHT %> style="position:relative;visibility:visible;">
<%	for xRow = 0 to cfArrayCount(agstrShiftData,2) / 2 - 1 %>
			<tr height="17px" align="center">
<%		for xCol2 = 0 to 23 %>
				<td width="4%" bgcolor="<%=COLOR_B_YOTEI%>" style="cursor:text;">
					<table height="100%" width="100%">
						<tr>
<%			for xCol = 0 to 3
				select case agstrShiftData(xCol+xCol2*4+COLIDX_LEFTTIME,xRow*2)
					case "1" 
						xTempColor = COLOR_YOTEI
					case "2"
						xTempColor = COLOR_YOTEI_OUEN
					case "3"
						xTempColor = COLOR_YOTEI_TENPO
					case else
						xTempColor = COLOR_NULL
				end select 
%>
							<td width="25%" bgcolor="<%=xTempColor%>">
								<input type="hidden" name="hidYoteiCel<%=xRow%>" value="<%=agstrShiftData(xCol+xCol2*4+COLIDX_LEFTTIME,xRow*2)%>">
							</td>
<%			next %>
						</tr>
					</table>
				</td>
<%		next
		'応援判定
		if cstr(agstrShiftData(COLIDX_TENPO,xRow*2))=cstr(aglngSelTenpoCd) then
			'部署CD比較
			if aglngSelBusyoCd<>"NOSELECT" and cstr(agstrShiftData(COLIDX_BUSYO,xRow*2))<>cstr(aglngSelBusyoCd) then
				xstrTemp = "応援"
				xTempColor = "Khaki"
			else
				xstrTemp = "　"
				xTempColor = GE_TABLE_FIELD
			end if
		else
			xstrTemp = "応援"
			xTempColor = "Khaki"
		end if
%>
				<td width="4%" rowspan="2" bgcolor=<% = xTempColor %>><%=xstrTemp%></td>
			</tr>
			<tr height="17px" align="center">
<%		xTime = cint(agstrKaisiTime)
		for xCol2 = 0 to 23 %>
				<td width="4%" bgcolor="<%=COLOR_B_SHIFT%>" style="cursor:default;">
					<table height="100%" width="100%">
						<tr>
<%			for xCol = 0 to 3
				select case agstrShiftData(xCol+xCol2*4+COLIDX_LEFTTIME,xRow*2+1)
					case "1" 
						xTempColor = COLOR_SHIFT
					case "2"
						xTempColor = COLOR_SHIFT_OUEN
					case "3"
						xTempColor = COLOR_SHIFT_TENPO
					case else
						xTempColor = COLOR_NULL 
				end select 
				xTime = xTime + 0.25
				if xTime >= 24 then
					xTime = 0
				end if
%>
							<td  width="25%" id="cel<%=xRow%>" alt="<%=xRow%>" bgcolor="<% = xTempColor %>"
								onMouseDown="hidRow.value=<%=xRow%>;hidCol.value=<%=xCol+xCol2*4%>;" 
								onMouseUp="afCheckMouse(<%=xRow%>,<%=xCol+xCol2*4%>);"
								onMouseOver="window.status='<%=agstrShiftData(1,xRow*2)%>(<%=afTime(xTime)%>)';">
								<input type="hidden" style="width:100%"name="hidcel<%=xRow%>" value="<%=agstrShiftData(xCol+xCol2*4+COLIDX_LEFTTIME,xRow*2+1)%>">
							</td>
<%			next %>
						</tr>
					</table>
				</td>
<%		next %>
			</tr>
<%	next %>
		</table>
	</div>
	</div>
<%
end sub
%>

<%
Sub asCommonHidden()
'************************************************************************
'*  関数名　　: Sub asCommonHidden()
'*  機能概要　: 共通引渡し値セット
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 11.10.4 新規作成 by 神田
'************************************************************************
%>
	<input type="hidden" name="radKensakuJyouken" value="<%=Request("radKensakuJyouken")%>"><%'検索条件%>
	<input type="hidden" name="selTenpo"          value="<%=Request("selTenpo")%>">			<%'店舗CD%>
	<input type="hidden" name="selBusyo"          value="<%=Request("selBusyo")%>">			<%'部署CD%>
	<input type="hidden" name="txtSyainCd"        value="<%=Request("txtSyainCd")%>">		<%'社員CD%>
	<input type="hidden" name="hidDateFrom"       value="<%=Request("hidDateFrom")%>">		<%'年月日From%>
	<input type="hidden" name="hidDateTo"         value="<%=Request("hidDateTo")%>">		<%'年月日To%>
	<input type="hidden" name="hidSort"           value="<%=Request("hidSort")%>">			<%'ｿｰﾄ順%>
	<input type="hidden" name="selKanriKubun"     value="<%=Request("selKanriKubun")%>">	<%'管理区分%>
	<input type="hidden" name="txtTimeFrom"       value="<%=Request("txtTimeFrom")%>">		<%'時間指定From%>
	<input type="hidden" name="txtTimeTo"         value="<%=Request("txtTimeTo")%>">		<%'時間指定To%>
	<input type="hidden" name="txtWorkTimeFrom"   value="<%=Request("txtWorkTimeFrom")%>">	<%'労働時間From%>
	<input type="hidden" name="txtWorkTimeTo"     value="<%=Request("txtWorkTimeTo")%>">	<%'労働時間%>
	<input type="hidden" name="txtRestTime"       value="<%=Request("txtRestTime")%>">		<%'休憩時間%>
	<input type="hidden" name="hidShiftRestCheck" value="<%=Request("hidShiftRestCheck")%>"><%'休憩加味%>
	<input type="hidden" name="hidSessionId"      value="<%=apstrSessionId%>">				<%'SESSIONID%>
	<input type="hidden" name="hidCreateDate"     value="<%=apstrCreateDate%>">				<%'ﾜｰｸ作成日時%>
	<input type="hidden" name="hidKitenbi"        value="<%=Request("hidKitenbi")%>">		<%'基点日(閉店店舗取得用)%>
	<input type="hidden" name="hidFirstShainCd"   value="<%=apstrFirstShainCd%>">			<%'初期検索時の社員CD%>
<%
End Sub
%>

<%
Function afFormatHiritsu(vValue)
'************************************************************************
'*  関数名　　: Function afFormatHiritsu()
'*  機能概要　: 人件費率のﾌｫｰﾏｯﾄ処理
'*  引数　　　: vValue:変換する値
'*  戻り値　　: 変換後値
'*  備考　　　: 
'*  更新履歴　: Rev 11.10.4 新規作成 by 神田
'************************************************************************
Dim xSeisuu
Dim xShousuu
Dim xReturn

	If InStr(1,vValue,".") > 0 Then
	'小数点有り
		xSeisuu  = Left(vValue,InStr(1,vValue,".")-1)
		xShousuu = Right(vValue,Len(vValue)-InStr(1,vValue,"."))
		xReturn  = cfChgKingaku(xSeisuu) & "." & Left(xShousuu & "00",2)
	Else
	'小数点無し
		xReturn = cfChgKingaku(vValue) & ".00"
	End If

	afFormatHiritsu = xReturn

End Function
%>

<%
Sub asDispHTML(apintErrorCd)
'************************************************************************
'*  関数名　　: Sub asDispHTML(apintErrorCd)
'*  版数　　　: 001
'*  機能概要　: エラー表示時のHTML文作成
'*  引数　　　: apintErrorCd :エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/16 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xMessage			'メッセージ
	
	'エラー分別
	Select Case apintErrorCd
		Case 1
			If aglngSyainCd <> "" Then
				xMessage = "従業員『" & agstrSyainNm & "』さんは配置できません"
			Else
				xMessage = "配置できる従業員が存在しません<br>申請入力後、再度配置してください"
			End If
		Case 2
			xMessage = "勤怠基本マスタが登録されていません"
		Case 3
			xMessage = "従業員コード『" & aglngSyainCd & "』の従業員は存在しません"
		Case 11
			xMessage = "更新が正常に終了しました"
		Case 12
			xMessage = "単価関連のマスタに必要なデータが存在しませんでした"
		Case 99
			xMessage = "処理がタイムアウトになりました<BR>時間をおいて再度実行してください"
	End Select

	'HTML作成
%>
<body onload="afDispSyainNm();parent.fraTitle.asWinClose();parent.fraCommand.location.href='command.asp';">
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red"><strong><%= xMessage %><strong></font>
	</td></tr>
	</table>
	</center>
<script language="JavaScript">
<!--
//検索部の社員名を表示
function afDispSyainNm()
{
	parent.fraSearch.idSyainNm.innerText = "<%=agstrSyainNm%>";
}
//-->
</script>
</body>
</html>
<%
End Sub
%>
