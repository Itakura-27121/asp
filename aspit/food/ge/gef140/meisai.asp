<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/cTime.asp"-->
<!--#INCLUDE FILE="javacreate.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/01/16 Ver 001 版数を001とする  by 山村
'*                : 2007/02/09 Ver 7.2.6 ボタンdisabled制御追加  by 飯塚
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
//色をつける
function afCellSet(aplngRow,apstrTimeFrom,apstrTimeTo,apstrSelectFrom)
{
	frmTime.hidRow.value=aplngRow;
	frmTime.hidCol.value=apstrTimeFrom;
	afCheckMouse(aplngRow,apstrTimeTo,apstrSelectFrom);
}
//disabled制御
function ajPrevOn(pJflg){
	parent.fraCommand.imgKensaku.disabled=false;
	parent.fraCommand.imgKensaku.src="../images/kensakukaishi.gif";
	if (pJflg==1){
		parent.fraCommand.imgKoushin.src="../images/koushin.gif";
		parent.fraCommand.imgKoushin.disabled=false;
	}else{
		parent.fraCommand.imgKoushin.src="../images/koushin_disable.gif";
		parent.fraCommand.imgKoushin.disabled=true;
	}
}

-->

</script>
</head>

<%
	'◆ 変数宣言 ◆
	Dim aglngKigyoCd			'引継企業CD
	Dim agstrKaisiTime			'開始時間
	Dim agintBunseki			'分析時間単位
	
	'検索部
	Dim aglngSelTenpoCd			'選択店舗
	Dim aglngSelBusyoCd			'選択部署
	Dim agstrDateFrom			'検索日付From			
	Dim agstrDateTo				'検索日付To		
	Dim aglngSyainCd			'従業員CD
	Dim agstrSyainNm			'氏名
	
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
	
	
	
	Dim agintPhase				'ﾌｪｰｽﾞ
	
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
	
	'シフトフラグ
	Const CON_JIBUSYO = "1"		'自部署
	Const CON_JITENPO = "2"		'自店舗応援(労働時間に含む)
	Const CON_OUEN = "3"		'応援行(労働時間に含まない)
	
	'表示時間
	Dim agintKensaku			'検索方向(0OR12)
	Const TIME_FIRST = 0		'時間最初(ｼﾌﾄ開始時間～)
	Const TIME_NEXT  = 12		'時間次(～ｼﾌﾄ終了時間)

	'メイン
	call asMain

Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/16 Ver 001 版数を001とする  by 山村
'*          　: 2007/02/08 Ver 7.2.6 エラーログ出力追加
'*          　                       Status表示処理追加  by 飯塚
'************************************************************************
Dim apstrTemp()
Dim apintTemp
Dim apstrSQL

	'セッションチェック
	if not cfSessionChk then exit sub
		
'☆☆☆　Satus表示　☆☆☆☆
	apcntStatus=20
	call csSetPGSTATUS_H()
'☆☆☆　Satus表示　☆☆☆☆
		
	'引継企業CD
	aglngKigyoCd = Session("wk_ComCD")
	'選択店舗
	aglngSelTenpoCd = Request("selTenpo")					
	'選択部署
	aglngSelBusyoCd = Request("selBusyo")					
	'従業員
	aglngSyainCd = Request("txtSyainCd")
	'対象日付の取得
	agstrDateFrom = Request("hidDateFrom")
	agstrDateTo = Request("hidDateTo")
	
	agintSort = Request("hidSort")
	
	'ﾌｪｰｽﾞ
	agintPhase = Request("radKensakuJyouken")
	
	
	'検索方向
	if Request("hidKensaku")="" or Request("hidKensaku")="0" then
		agintKensaku = TIME_FIRST
	else
		agintKensaku = TIME_NEXT
	end if

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	'開始時間取得
    apstrSQL = "SELECT 開始時間,分析時間単位 FROM M_ｼﾌﾄ基本 " & _
		       "WHERE 企業CD=" & aglngKigyoCd 
	select case cfMkArraySearchData(apstrSQL,apintTemp,apstrTemp,true)
    case SQL_SUCCESS
        agstrKaisiTime = left(apstrTemp(0,0),2)
        agintBunseki = cint(apstrTemp(1,0))
    case SQL_DATA_NONE
		call asDispHTML(2)
		exit sub
    case SQL_NG
		call csOutputLogTxt(err.number, "asGetData(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","gef140")
		call asDispHTML(99)
        exit sub
    end select

	if Request("hidKensaku")="" and aglngSyainCd <> "" then
		'社員名を取得
		if Not(afGetDat_SyainName()) then exit sub
	end if
	
	select case cint(agintPhase)
	case 1
	'日別(表示)
		'検索データ取得
		if Request("hidKensaku")="" then
			if Not(afGetData_ShiftSF()) then exit sub
			if Not(afSetData()) then exit sub
		else
			call afRequest_ShiftSF()
		end if
		if Not(afGetNinzu()) then exit sub
		'HTML作成
		call asEditHTML()
	case 2
	'従業員別(表示)
		'検索データ取得
		if Request("hidKensaku")="" then
			if Not(afSetData_Jugyoin()) then exit sub
		else
			call afRequest_ShiftSF()
		end if
		'HTML作成
		call asEditHTML_Jugyoin()
	case else
	end select
	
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
'*          　: 2007/02/08 Ver 7.2.6 エラーログ出力追加  by 飯塚
'*          　                       Status表示処理追加  by 飯塚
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
Dim xSatusFlg

xSatusFlg = 0
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	afSetData_Jugyoin = false	'初期化
	
	agintNisu = 0
	agcurRoudoTime = 0
	xTempDay = agstrDateFrom
	xRow = 0
	Do 
		apstrSQL = "SELECT 年月日 FROM M_祝祭日 " & _
			       "WHERE 年月日='" & xTempDay & "'"
		select case cfGetSearchData(apstrSQL,apstrTemp,true)
		case SQL_SUCCESS
			apstrTemp = 7
		case SQL_DATA_NONE
			apstrTemp = Weekday(xTempDay) - 1
		case SQL_NG
			call csOutputLogTxt(err.number, "asGetData(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","gef140")
			call asDispHTML(99)
		    exit function
		end select
		
'☆☆☆　Satus表示　☆☆☆☆
if xSatusFlg = 0 then
	call csSetPGSTATUS_Bar(1)
end if
'☆☆☆　Satus表示　☆☆☆☆

		'対象社員取得
		apstrSQL = "SELECT M_社員.社員CD,氏名," 
		apstrSQL = apstrSQL & "CASE WHEN 社員区分=0 THEN '社' ELSE CASE WHEN 社員区分=1 THEN 'Ｐ' ELSE 'Ａ' END END AS 区分, " 
		apstrSQL = apstrSQL & "CASE WHEN W_自配置.勤務区分 IS NULL THEN CASE WHEN W_他配置.勤務区分 IS NULL THEN NULL ELSE W_他配置.勤務区分 END ELSE W_自配置.勤務区分 END AS 勤務区分, " 
		apstrSQL = apstrSQL & "CASE WHEN 自労働=0 THEN NULL ELSE 自労働 END AS 労時間, " 
		apstrSQL = apstrSQL & "CASE WHEN W_自申請.勤務区分 IS NULL AND W_他申請.勤務区分 IS NULL THEN 出勤時間開始" & apstrTemp & " ELSE '' END AS 出勤, " 
		apstrSQL = apstrSQL & "CASE WHEN W_自申請.勤務区分 IS NULL AND W_他申請.勤務区分 IS NULL THEN 出勤時間終了" & apstrTemp & " ELSE '' END AS 退勤, "
		apstrSQL = apstrSQL & "CASE WHEN 新店舗開始日 <= '" & xTempDay & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END 店舗," 
		apstrSQL = apstrSQL & "CASE WHEN 新店舗開始日 <= '" & xTempDay & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END 部署 " 
		apstrSQL = apstrSQL & "FROM M_社員 LEFT JOIN "
		apstrSQL = apstrSQL & "(SELECT 企業CD,社員CD,SUM(労働時間) AS 自労働,勤務区分 FROM E_人員配置F "
		apstrSQL = apstrSQL & "WHERE 年月日 = '" & xTempDay & "' AND 店舗CD = " & aglngSelTenpoCd & " " 
		if aglngSelBusyoCd <> "NOSELECT" then
			apstrSQL = apstrSQL & "AND 部署CD = " & aglngSelBusyoCd & " " 
		end if
		apstrSQL = apstrSQL & "GROUP BY 企業CD,社員CD,勤務区分) W_自配置 "		 
		apstrSQL = apstrSQL & "ON M_社員.企業CD = W_自配置.企業CD AND M_社員.社員CD = W_自配置.社員CD " 
		apstrSQL = apstrSQL & "LEFT JOIN " 
		apstrSQL = apstrSQL & "(SELECT 企業CD,社員CD,SUM(労働時間) AS 他労働,勤務区分 FROM E_人員配置F "
		apstrSQL = apstrSQL & "WHERE 年月日 = '" & xTempDay & "' AND (店舗CD <> " & aglngSelTenpoCd & " " 
		if aglngSelBusyoCd <> "NOSELECT" then
			apstrSQL = apstrSQL & "OR 部署CD <> " & aglngSelBusyoCd & " " 
		end if
		apstrSQL = apstrSQL & ") GROUP BY 企業CD,社員CD,勤務区分) W_他配置 "		 
		apstrSQL = apstrSQL & "ON M_社員.企業CD = W_他配置.企業CD AND M_社員.社員CD = W_他配置.社員CD " 
		apstrSQL = apstrSQL & "LEFT JOIN " 
		apstrSQL = apstrSQL & "(SELECT 企業CD,社員CD,勤務区分 FROM E_ｼﾌﾄ申請F "
		apstrSQL = apstrSQL & "WHERE 年月日 = '" & xTempDay & "' AND 店舗CD = " & aglngSelTenpoCd & " " 
		if aglngSelBusyoCd <> "NOSELECT" then
			apstrSQL = apstrSQL & "AND 部署CD = " & aglngSelBusyoCd & " " 
		end if
		apstrSQL = apstrSQL & "GROUP BY 企業CD,社員CD,勤務区分) W_自申請 "		 
		apstrSQL = apstrSQL & "ON M_社員.企業CD = W_自申請.企業CD AND M_社員.社員CD = W_自申請.社員CD " 
		apstrSQL = apstrSQL & "LEFT JOIN " 
		apstrSQL = apstrSQL & "(SELECT 企業CD,社員CD,勤務区分 FROM E_ｼﾌﾄ申請F "
		apstrSQL = apstrSQL & "WHERE 年月日 = '" & xTempDay & "' AND (店舗CD <> " & aglngSelTenpoCd & " " 
		if aglngSelBusyoCd <> "NOSELECT" then
			apstrSQL = apstrSQL & "OR 部署CD <> " & aglngSelBusyoCd & " " 
		end if
		apstrSQL = apstrSQL & ") GROUP BY 企業CD,社員CD,勤務区分) W_他申請 "		 
		apstrSQL = apstrSQL & "ON M_社員.企業CD = W_他申請.企業CD AND M_社員.社員CD = W_他申請.社員CD " 
		
		apstrSQL = apstrSQL & "WHERE M_社員.企業CD=" & aglngKigyoCd & " " 
		apstrSQL = apstrSQL & "AND 入社年月日 <= '" & xTempDay & "' AND 退社年月日 >= '" & xTempDay & "' " 
		apstrSQL = apstrSQL & "AND ((CASE WHEN 新店舗開始日 <= '" & xTempDay & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END = " & aglngSelTenpoCd & " " 
		if aglngSelBusyoCd <> "NOSELECT" then
			apstrSQL = apstrSQL & "AND CASE WHEN 新店舗開始日 <= '" & xTempDay & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END = " & aglngSelBusyoCd & " " 
		end if
		apstrSQL = apstrSQL & ") OR M_社員.応援区分 = 1) "
		apstrSQL = apstrSQL & "AND M_社員.社員CD = " & aglngSyainCd & " "

'☆☆☆　Satus表示　☆☆☆☆
if xSatusFlg = 0 then
	call csSetPGSTATUS_Bar(1)
	xSatusFlg = 1
end if
'☆☆☆　Satus表示　☆☆☆☆

		'検索データの取得
		agstrResultFlg = cfMkArraySearchData(apstrSQL,aglngDataCnt,agstrTblData,True)
		select case agstrResultFlg	
		case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
		case SQL_NG
		'エラー時
			call csOutputLogTxt(err.number, "asGetData(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","gef140")
			call asDispHTML(99)
			exit function	
		case SQL_SUCCESS
			Redim Preserve agstrShiftData(COLIDX_LASTCOL,xRow*2 + 1)
			apstrSQL = "SELECT 社員CD,店舗CD,部署CD,出勤時間,退勤時間,1 " & _
					   "FROM E_人員配置F " & _
					   "WHERE 企業CD = " & aglngKigyoCd & " " & _
					   "AND 社員CD IN (" & aglngSyainCd & ") " & _
					   "AND 年月日 = '" & xTempDay & "' " & _
					   "AND 勤務区分 <= 1 " & _
					   "UNION " & _
					   "SELECT 社員CD,店舗CD,部署CD,出勤時間,退勤時間,0 " & _
					   "FROM E_ｼﾌﾄ申請F " & _
					   "WHERE 企業CD = " & aglngKigyoCd & " " & _
					   "AND 社員CD IN (" & aglngSyainCd & ") " & _
					   "AND 年月日 = '" & xTempDay & "' " & _
					   "AND 勤務区分 <= 1 " & _
					   "ORDER BY 社員CD"
			'検索データの取得
			agstrResultFlg = cfMkArraySearchData(apstrSQL,agstrHaichiCnt,agstrHaichiF,True)
			select case agstrResultFlg	
			case SQL_NG
			'エラー時
				call csOutputLogTxt(err.number, "asGetData(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","gef140")
				call asDispHTML(99)
				exit function	
			end select
		
			agstrShiftData(COLIDX_SYAINCD,xRow*2)=agstrTblData(COLIDX_SYAINCD,0)		'従業員CD
			agstrShiftData(COLIDX_SYAINNM,xRow*2)=agstrTblData(COLIDX_SYAINNM,0)		'氏名
			agstrShiftData(COLIDX_SYAINKBN,xRow*2)=agstrTblData(COLIDX_SYAINKBN,0)		'従業員区分
			agstrShiftData(COLIDX_KINMUKBN,xRow*2)=agstrTblData(COLIDX_KINMUKBN,0)		'勤務区分
			agstrShiftData(COLIDX_ROUDOTIME,xRow*2)=agstrTblData(COLIDX_ROUDOTIME,0)	'労働時間
			agstrShiftData(COLIDX_TENPO,xRow*2)=agstrTblData(COLIDX_TENPO,0)			'店舗CD(所属)
			agstrShiftData(COLIDX_BUSYO,xRow*2)=agstrTblData(COLIDX_BUSYO,0)			'部署CD(所属)
			agstrShiftData(COLIDX_DATE,xRow*2)=xTempDay									'日付
			
			if (agstrShiftData(COLIDX_KINMUKBN,xRow*2) = "0" or agstrShiftData(COLIDX_KINMUKBN,xRow*2) = "1") _
				and agstrShiftData(COLIDX_ROUDOTIME,xRow*2)<>"0" then
				agintNisu = agintNisu + 1
				agcurRoudoTime = ccur(agcurRoudoTime) + ccur(agstrShiftData(COLIDX_ROUDOTIME,xRow*2))
			end if
	
			if agstrTblData(COLIDX_STARTTIME,0)<>"" then
				'申請Fがない場合は出勤可能時間を設定
				xColFrom=cfGetCol(agstrTblData(COLIDX_STARTTIME,0),afTime(agstrKaisiTime),COLIDX_LEFTTIME)
				xColTo=cfGetCol(agstrTblData(COLIDX_ENDTIME,0),afTime(agstrKaisiTime),COLIDX_LEFTTIME)
				call cfSetTimeTbl2(xColFrom,xColTo,agstrShiftData,"1",xRow*2,COLIDX_LEFTTIME)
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
		end select

		xTempDay = Format(dateadd("d",1,xTempDay),"yyyy/mm/dd")
	Loop while xTempDay <= agstrDateTo
	
	if xRow = 0 then 
		call asDispHTML(1)
		exit function
	end if
	
	afSetData_Jugyoin = true
		
end function

Sub asEditHTML_Jugyoin()
'************************************************************************
'*  関数名　　: Sub asEditHTML_Jugyoin() 
'*  版数　　　: 001
'*  機能概要　: 明細表示HTML文作成(従業員別)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/16 Ver 001 版数を001とする  by 山村
'*          　: 2007/02/08 Ver 7.2.6 Status表示処理追加  by 飯塚
'*            : 2007/02/09 Ver 7.2.6 ボタンdisabled制御追加  by 飯塚
'************************************************************************
Dim xRow
Dim xCol
Dim xCol2
Dim xIdx
Dim xstrTemp
Dim xintTemp	
Dim xTempColor	'ｶﾗｰ
Dim xOuen
Dim apstrDisable
Dim apstrCheck
Dim apstrMsg
Dim apstrHaichi(47)
Dim apfontColor
Dim apintIndex					'時間ｶｳﾝﾀ用
Dim xstrDataTbl
Dim apintChkValue				'ﾁｪｯｸﾎﾞｯｸｽ値
Dim xNext
Dim xDayCnt
Dim xRoudouTime

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

	xNext = cint(agstrKaisiTime) + (agintKensaku - 12) * (-1)
	if xNext >= 24 then
		xNext = xNext - 24 & ":00～"
	else
		xNext = xNext & ":00～"
	end if
			  
	if aglngSelBusyoCd="NOSELECT" then
		apstrMsg = "店舗"
	else
		apstrMsg = "部署"
	end if

    For xCol = 0 To 47
        '人員数計算
        apstrHaichi(xCol) = 0
        For xRow = 0 To cfArrayCount(agstrShiftData,2)/ 2 - 1
            If cstr(agstrShiftData(xCol + COLIDX_LEFTTIME + agintKensaku * 4, xRow * 2 + 1)) = "1" Or (cstr(agstrShiftData(xCol + COLIDX_LEFTTIME, xRow * 2 + 1)) = "2" And aglngSelBusyoCd = "NOSELECT") Then
                apstrHaichi(xCol) = apstrHaichi(xCol) + 1
            End If
        Next
    Next
    
    xDayCnt=0
    xRoudouTime=0
    For xRow = 0 To cfArrayCount(agstrShiftData,2)/ 2 - 1
		if agstrShiftData(COLIDX_ROUDOTIME,xRow * 2)<>"" then
			if agstrShiftData(COLIDX_ROUDOTIME,xRow * 2)<>0 then
				xDayCnt=xDayCnt+1
				xRoudouTime = xRoudouTime + agstrShiftData(COLIDX_ROUDOTIME,xRow*2)
			end if
		end if
    Next

%>
<body onload="afDispSyainNm();parent.fraTitle.asWinClose();ajPrevOn(1);"
      onunload="asWindowChk();">
	<table width="100%" height="100%" border=0>
	<form action="meisai.asp" method="post" name="frmTime" target="_self">
	<tr height="25px">
		<td width="25%" valign="top">
			<input type="button" style = "width:70px" value="<%=xNext%>" onclick="afNextPage(<%=(agintKensaku - 12) * (-1)%>,2);"  id=button1 name=button1>
		</td>
		<td width="450px" valign="top" align="right">
			<table border="0" width="100%">
			<tr height="20px">
				<td width="20px" bgcolor="<%=COLOR_SHIFT_TENPO%>"></td>
				<td width="110px">他店舗情報</td>
				<td width="20px" bgcolor="<%=COLOR_SHIFT_OUEN%>"></td>
				<td width="110px">他部署情報</td>
				<td width="20px" bgcolor="<%=COLOR_SHIFT%>"></td>
				<td width="110px">自<%=apstrMsg%>情報</td></tr></table></td>
		<td width="*" valign="top" align="right">
			<input type="hidden" name="hidRow" value="-1">
			<input type="hidden" name="hidCol" value="-1">
			<input type="hidden" name="hidKensaku" value="<%=agintKensaku%>">
			<input type="hidden" name="radKensakuJyouken" value="<%=agintPhase%>">
			<input type="hidden" name="hidShiftTime" value="<%=cint(agstrKaisiTime)%>">
			<input type="hidden" name="hidMaxRow" value="<%=cfArrayCount(agstrShiftData,2)/ 2 - 1%>">

			<input type="hidden" name="selTenpo" value="<%=aglngSelTenpoCd%>">
			<input type="hidden" name="selBusyo" value="<%=aglngSelBusyoCd%>">
			<input type="hidden" name="txtSyainCd" value="<%=aglngSyainCd%>">
			<input type="hidden" name="hidDateFrom" value="<%=agstrDateFrom%>">
			<input type="hidden" name="hidDateTo" value="<%=agstrDateTo%>">
			<input type="hidden" name="hidSort" value="<%=agintSort%>"></td>
	</tr>
	<tr height="50px">
		<td width="100%" valign="top" colspan="3">
	
	<%'ヘッダー部%>
	<div id="Layer_Top" style="scrolling:auto; overflow-x:hidden;overflow: scroll; width:100%; height:100%; z-index:1;top: 40px; ">
		<table BORDER="1" height="100%" width="100%" CELLSPACING="0" CELLPADDING="0" bordercolor=<% = GE_TABLE_BORDERCOLOR %> 
			 bordercolordark=<% = GE_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = GE_TABLE_BORDERCOLORLIGHT %>>
		<tr height="21px" align="center" bgcolor=<% = GE_TABLE_TITLE %>>
			<td width="8%" >
				<input type="button" value="計算" name="btnReKeisan" style="width:50px" onclick="afNextPage(<%=agintKensaku%>,1);"></td>
			<td width="5%"><font color="white">日数</font></td>
			<td width="7%" bgcolor=<% = GE_TABLE_FIELD %> align="right"><%=xDayCnt%>日</td>
			<td width="*" bgcolor=<% = GE_TABLE_FIELD %> align="right"><%=FormatNumber(xRoudouTime,2,-1)%></td>
			
		
<%	
	for xCol = 0 to 11
		xintTemp = 0
		for xIdx = 0 to 3
			xintTemp = xintTemp + cint(apstrHaichi(xCol*4+xIdx))
		next
		if xintTemp = 0 then
			xintTemp = "&nbsp;"
		else
			xintTemp = Round(xintTemp/4 + 0.49)
		end if	
		
%>
				<td bgcolor=<% = GE_TABLE_FIELD %> colspan="2" width="6%">
					<font id="idNinzu<%=xCol%>"><%=xintTemp%></font>
				</td>
<%
	next
%>
		</tr>
		<tr align="center" bgcolor=<% = GE_TABLE_TITLE %> height="22px">
			<td width="8%"><font color="white">日付</font></td>
			<td width="5%"><font color="white">曜日</font></td>
			<td width="7%"><font color="white">出勤</font></td>
			<td width="*"><font color="white">労働</font></td>

<%	
	xCol = cint(agstrKaisiTime)+agintKensaku
	if xCol >= 24 then
		xCol = xCol-24
	end if
	xIdx = 0
	for xIdx = 0 to 11 
%>
	<td colspan="2" width="6%" bgcolor='<% = GE_TABLE_TITLE %>'>
	<font id="idJikan<%=xIdx%>" color='white'><%=xCol%></font></td>
<%		
		xCol = xCol + 1
		if xCol >= 24 then
			xCol = 0
		end if
	next
%>
		</tr>
		</table>
	</div></td></tr>
	<tr >
		<td width="100%" valign="top" colspan="3">
	
<%'従業員%>
	<div id="LayName" style="scrolling:auto;position:absolute;overflow-x:hidden;overflow : scroll;width:100%; height:100%; z-index:1;top:84px">
		<table BORDER="1" width="100%" CELLSPACING="0" CELLPADDING="0" bordercolor=<% = GE_TABLE_BORDERCOLOR %> 
			 bordercolordark=<% = GE_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = GE_TABLE_BORDERCOLORLIGHT %>>
<% 
	for xRow = 0 to cfArrayCount(agstrShiftData,2)/ 2 - 1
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

		'ﾁｪｯｸﾎﾞｯｸｽ値ｾｯﾄ
		if cint(agintPhase)=1 or cint(agintPhase)=2 then
			apintChkValue = agstrShiftData(COLIDX_KINMUKBN,xRow*2)
		else
			apintChkValue = Request("hidKinKbn" & xRow)
		end if

		if apintChkValue = "0" then
			apstrCheck = "checked"
		else
			apstrCheck = ""
		end if
		if xOuen = "1" and agstrShiftData(COLIDX_KINMUKBN,xRow*2) >= "2" then
			apstrDisable = "disabled"
		else
			apstrDisable = ""
		end if

%>
			<tr height="17px" bgcolor=<% = xTempColor %>>
				<td width="8%" align="right">
					<a href="JavaScript:afOpenSyosaiWin('<%=xRow%>','<%=agstrShiftData(COLIDX_DATE,xRow*2)%>',
							'<%=agstrShiftData(COLIDX_SYAINCD,xRow*2)%>',
							'<%=agstrShiftData(COLIDX_SYAINNM,xRow*2)%>',
							'<%=agstrKaisiTime%>','<%=agintKensaku%>',
							'parent.opener.afOpenWinSetTime(<%=xRow%>,xTimeFrom,xTimeTo,<%=agintKensaku%>)');"><%=cint(right(agstrShiftData(COLIDX_DATE,xRow*2),2))%></a></td>
				<td width="5%" align="center"><%=WeekDayName(WeekDay(agstrShiftData(COLIDX_DATE,xRow*2)),true)%>
					<input type="hidden" name="hidOuen<%=xRow%>" value="<%=xOuen%>">
					<input type="hidden" name="hidSyaiCd<%=xRow%>" value="<%=agstrShiftData(COLIDX_SYAINCD,xRow*2)%>">
					<input type="hidden" name="hidSyaiKbn<%=xRow%>" value="<%=agstrShiftData(COLIDX_SYAINKBN,xRow*2)%>">
					<input type="hidden" name="hidSyaiNm<%=xRow%>" value="<%=agstrShiftData(COLIDX_SYAINNM,xRow*2)%>">
					<input type="hidden" name="hidMyTenpo<%=xRow%>" value="<%=agstrShiftData(COLIDX_TENPO,xRow*2)%>">
					<input type="hidden" name="hidMyBusyo<%=xRow%>" value="<%=agstrShiftData(COLIDX_BUSYO,xRow*2)%>">
					<input type="hidden" name="hidTenpo<%=xRow%>" value="<%=aglngSelTenpoCd%>"><%
		if aglngSelBusyoCd="NOSELECT" then
%>					<input type="hidden" name="hidBusyo<%=xRow%>" value="<%=agstrShiftData(COLIDX_BUSYO,xRow*2)%>"><%
		else
%>					<input type="hidden" name="hidBusyo<%=xRow%>" value="<%=aglngSelBusyoCd%>"><%
		end if
%>					<input type="hidden" name="hidDay<%=xRow%>" value="<%=agstrShiftData(COLIDX_DATE,xRow*2)%>"></td>
				<td width="7%" align="center" >
					<input type="checkbox" name="hidKinKbn<%=xRow%>" value="<%=apintChkValue%>" 
					<%=apstrDisable%> onclick="afKinmuKbn(<%=xRow%>,<%=agintKensaku%>);" <%=apstrCheck%> ></td>
<%
		if IsNull(agstrShiftData(COLIDX_ROUDOTIME,xRow*2)) or agstrShiftData(COLIDX_ROUDOTIME,xRow*2)="" then
			xstrTemp = "　"
		else
			xstrTemp = FormatNumber(agstrShiftData(COLIDX_ROUDOTIME,xRow*2),2,-1)
		end if
%>			
				<td width="8%"  align="right" >
					<font id="idTime<%=xRow%>"><%=xstrTemp%></font>
					<input type="hidden" name="hidTime<%=xRow%>" value="<%=xstrTemp%>">
<%
		for xCol = 0 to 95
%>					<input type="hidden" name="hidYoteiCel<%=xRow%>" value="<%=agstrShiftData(xCol+COLIDX_LEFTTIME,xRow*2)%>">
					<input type="hidden" name="hidcel<%=xRow%>" value="<%=agstrShiftData(xCol+COLIDX_LEFTTIME,xRow*2+1)%>"><%
		next
%>				
				</td>
<%				
		xstrTemp = ""
		for xCol = 0+agintKensaku to 11+agintKensaku
			call afCommonHTML(xRow,xCol*4)
		next
%>		</tr><%				
	next
%>
		</table>
	</div></td>
	</form></tr></table>
<%
	'HTML文作成
	call asCreateJava

%>
</body>
</html>
<%
end sub

function afGetNinzu()
'************************************************************************
'*  関数名　　: afGetNinzu() 
'*  版数　　　: 001
'*  機能概要　: 必要人数の取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/04/22 Ver 001 版数を001とする  by 山村
'*          　: 2007/02/08 Ver 7.2.6 エラーログ出力追加  by 飯塚
'************************************************************************
Dim apstrSQL		'SQL
Dim apstrTemp		'Temp

	afGetNinzu = false
	
	apstrSQL = "SELECT 時間 AS 時間COL ," & _
		       "CASE WHEN SUM(人数) = 0 THEN NULL ELSE SUM(人数)/COUNT(人数)*COUNT(部署CD) END " & _
		       "FROM E_日別時間別人員F " & _
		       "WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & aglngSelTenpoCd & " " & _
		       "AND 年月日 = '" & agstrDateFrom & "' "
	if aglngSelBusyoCd <> "NOSELECT" then
		apstrSQL = apstrSQL & "AND 部署CD = " & aglngSelBusyoCd & " "
	end if
	apstrSQL = apstrSQL & "GROUP BY 時間"	      
	'検索データの取得
	agstrResultFlg = cfMkArraySearchData(apstrSQL,agintJininCnt,agstrJinin,True)
	select case agstrResultFlg	
	case SQL_NG
	'エラー時
		call csOutputLogTxt(err.number, "asGetData(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","gef140")
		call asDispHTML(99)
		exit function	
	end select
	
	afGetNinzu = true

end function

function afSetData()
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
Dim apstrSQL		'SQL
Dim apstrTemp		'Temp

	afSetData = false

	Redim Preserve agstrShiftData(COLIDX_LASTCOL,aglngDataCnt*2-1)
	
	for xIdx=0 to aglngDataCnt - 1
		agstrShiftData(COLIDX_SYAINCD,xIdx*2)=agstrTblData(COLIDX_SYAINCD,xIdx)		'従業員CD
		agstrShiftData(COLIDX_SYAINNM,xIdx*2)=agstrTblData(COLIDX_SYAINNM,xIdx)		'氏名
		agstrShiftData(COLIDX_SYAINKBN,xIdx*2)=agstrTblData(COLIDX_SYAINKBN,xIdx)	'従業員区分
		agstrShiftData(COLIDX_KINMUKBN,xIdx*2)=agstrTblData(COLIDX_KINMUKBN,xIdx)	'勤務区分
		agstrShiftData(COLIDX_ROUDOTIME,xIdx*2)=agstrTblData(COLIDX_ROUDOTIME,xIdx)	'労働時間
		agstrShiftData(COLIDX_TENPO,xIdx*2)=agstrTblData(COLIDX_TENPO,xIdx)			'店舗CD(所属)
		agstrShiftData(COLIDX_BUSYO,xIdx*2)=agstrTblData(COLIDX_BUSYO,xIdx)			'部署CD(所属)
		
		if agstrTblData(COLIDX_STARTTIME,xIdx)<>"" and cstr(agstrShiftData(COLIDX_TENPO,xIdx*2))=cstr(aglngSelTenpoCd) _
		   and (aglngSelBusyoCd="NOSELECT" or (aglngSelBusyoCd<>"NOSELECT" _
		   and cstr(agstrShiftData(COLIDX_BUSYO,xIdx*2))=cstr(aglngSelBusyoCd))) then
			'申請Fがない場合は出勤可能時間を設定
			xColFrom=cfGetCol(agstrTblData(COLIDX_STARTTIME,xIdx),afTime(agstrKaisiTime),COLIDX_LEFTTIME)
			xColTo=cfGetCol(agstrTblData(COLIDX_ENDTIME,xIdx),afTime(agstrKaisiTime),COLIDX_LEFTTIME)
			call cfSetTimeTbl2(xColFrom,xColTo,agstrShiftData,"1",xIdx*2,COLIDX_LEFTTIME)
		end if
	next
	'シフトフラグ設定
	xIdx = 0
	Do until xIdx > agstrHaichiCnt - 1	
		for xIdx2=0 to aglngDataCnt - 1
			'従業員CD比較
			if clng(agstrShiftData(COLIDX_SYAINCD,xIdx2*2))=clng(agstrHaichiF(COLIDX_SYAINCD,xIdx)) then
				xColFrom=cfGetCol(agstrHaichiF(3,xIdx),afTime(agstrKaisiTime),COLIDX_LEFTTIME)	'開始列
				xColTo=cfGetCol(agstrHaichiF(4,xIdx),afTime(agstrKaisiTime),COLIDX_LEFTTIME)	'終了列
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
	
	afSetData = true

end function


sub afRequest_ShiftSF()
'************************************************************************
'*  関数名　　: afRequest_ShiftSF() 
'*  版数　　　: 001
'*  機能概要　: データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/04/18 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xRow
Dim xCol
Dim xValue
Dim xTempShift
Dim xTempYotei

	Redim Preserve agstrShiftData(COLIDX_LASTCOL,Request("hidMaxRow")*2+1)
	
	for xRow=0 to Request("hidMaxRow")
		agstrShiftData(COLIDX_SYAINCD,xRow*2)=Request("hidSyaiCd" & xRow)		'従業員CD
		agstrShiftData(COLIDX_SYAINNM,xRow*2)=Request("hidSyaiNm" & xRow)		'氏名
		agstrShiftData(COLIDX_SYAINKBN,xRow*2)=Request("hidSyaiKbn" & xRow)		'従業員区分
		agstrShiftData(COLIDX_KINMUKBN,xRow*2)=Request("hidKinKbn" & xRow)		'勤務区分
		agstrShiftData(COLIDX_ROUDOTIME,xRow*2)=Trim(Request("hidTime" & xRow))	'労働時間
		agstrShiftData(COLIDX_TENPO,xRow*2)=Request("hidMyTenpo" & xRow)		'店舗CD(所属)
		agstrShiftData(COLIDX_BUSYO,xRow*2)=Request("hidMyBusyo" & xRow)		'部署CD(所属)
		agstrShiftData(COLIDX_DATE,xRow*2)=Request("hidDay" & xRow)				'日付
		
		xTempYotei = Split(Request("hidYoteiCel" & xRow),",")
		xTempShift = Split(Request("hidcel" & xRow),",")
		
		for xCol=0 to 95
			agstrShiftData(xCol+COLIDX_LEFTTIME,xRow*2) = trim(xTempYotei(xCol))
			agstrShiftData(xCol+COLIDX_LEFTTIME,xRow*2+1) = trim(xTempShift(xCol))
		next
	next

end sub

function afGetData_ShiftSF()
'************************************************************************
'*  関数名　　: afGetData_ShiftSF() 
'*  版数　　　: 001
'*  機能概要　: データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/16 Ver 001 版数を001とする  by 山村
'*          　: 2007/02/08 Ver 7.2.6 エラーログ出力追加
'*          　                       Status表示処理追加  by 飯塚
'************************************************************************
Dim apstrSQL		'SQL
Dim apstrTemp		'Temp
Dim xIdx			'ﾙｰﾌﾟｶｳﾝﾀ
Dim xSyain			'検索社員
	
	afGetData_ShiftSF = false
	
	if Request("hidKensaku")<>"" then
		call afRequest_ShiftSF()
		afGetData_ShiftSF = true
	end if
    
    apstrSQL = "SELECT 年月日 FROM M_祝祭日 " & _
		       "WHERE 年月日='" & agstrDateFrom & "'"
    select case cfGetSearchData(apstrSQL,apstrTemp,true)
    case SQL_SUCCESS
		apstrTemp = 7
    case SQL_DATA_NONE
		apstrTemp = Weekday(agstrDateFrom) - 1
    case SQL_NG
		call csOutputLogTxt(err.number, "asGetData(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","gef140")
		call asDispHTML(99)
        exit function
    end select

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	'対象社員取得
	apstrSQL = "SELECT M_社員.社員CD,氏名," 
	apstrSQL = apstrSQL & "CASE WHEN 社員区分=0 THEN '社' ELSE CASE WHEN 社員区分=1 THEN 'Ｐ' ELSE 'Ａ' END END AS 区分, " 
	apstrSQL = apstrSQL & "CASE WHEN W_自配置.勤務区分 IS NULL THEN CASE WHEN W_他配置.勤務区分 IS NULL THEN NULL ELSE W_他配置.勤務区分 END ELSE W_自配置.勤務区分 END AS 勤務区分, " 
	apstrSQL = apstrSQL & "CASE WHEN 自労働=0 THEN NULL ELSE 自労働 END AS 労時間, " 
	apstrSQL = apstrSQL & "CASE WHEN W_自申請.勤務区分 IS NULL AND W_他申請.勤務区分 IS NULL THEN 出勤時間開始" & apstrTemp & " ELSE '' END AS 出勤, " 
	apstrSQL = apstrSQL & "CASE WHEN W_自申請.勤務区分 IS NULL AND W_他申請.勤務区分 IS NULL THEN 出勤時間終了" & apstrTemp & " ELSE '' END AS 退勤, "
	apstrSQL = apstrSQL & "CASE WHEN 新店舗開始日 <= '" & agstrDateFrom & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END 店舗," 
	apstrSQL = apstrSQL & "CASE WHEN 新店舗開始日 <= '" & agstrDateFrom & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END 部署 " 
	apstrSQL = apstrSQL & "FROM M_社員 LEFT JOIN "
	apstrSQL = apstrSQL & "(SELECT 企業CD,社員CD,SUM(労働時間) AS 自労働,勤務区分 FROM E_人員配置F "
	apstrSQL = apstrSQL & "WHERE 年月日 = '" & agstrDateFrom & "' AND 店舗CD = " & aglngSelTenpoCd & " " 
	if aglngSelBusyoCd <> "NOSELECT" then
		apstrSQL = apstrSQL & "AND 部署CD = " & aglngSelBusyoCd & " " 
	end if
	apstrSQL = apstrSQL & "GROUP BY 企業CD,社員CD,勤務区分) W_自配置 "		 
	apstrSQL = apstrSQL & "ON M_社員.企業CD = W_自配置.企業CD AND M_社員.社員CD = W_自配置.社員CD " 
	apstrSQL = apstrSQL & "LEFT JOIN " 
	apstrSQL = apstrSQL & "(SELECT 企業CD,社員CD,SUM(労働時間) AS 他労働,勤務区分 FROM E_人員配置F "
	apstrSQL = apstrSQL & "WHERE 年月日 = '" & agstrDateFrom & "' AND (店舗CD <> " & aglngSelTenpoCd & " " 
	if aglngSelBusyoCd <> "NOSELECT" then
		apstrSQL = apstrSQL & "OR 部署CD <> " & aglngSelBusyoCd & " " 
	end if
	apstrSQL = apstrSQL & ") GROUP BY 企業CD,社員CD,勤務区分) W_他配置 "		 
	apstrSQL = apstrSQL & "ON M_社員.企業CD = W_他配置.企業CD AND M_社員.社員CD = W_他配置.社員CD " 
	apstrSQL = apstrSQL & "LEFT JOIN " 
	apstrSQL = apstrSQL & "(SELECT 企業CD,社員CD,勤務区分 FROM E_ｼﾌﾄ申請F "
	apstrSQL = apstrSQL & "WHERE 年月日 = '" & agstrDateFrom & "' AND 店舗CD = " & aglngSelTenpoCd & " " 
	if aglngSelBusyoCd <> "NOSELECT" then
		apstrSQL = apstrSQL & "AND 部署CD = " & aglngSelBusyoCd & " " 
	end if
	apstrSQL = apstrSQL & "GROUP BY 企業CD,社員CD,勤務区分) W_自申請 "		 
	apstrSQL = apstrSQL & "ON M_社員.企業CD = W_自申請.企業CD AND M_社員.社員CD = W_自申請.社員CD " 
	apstrSQL = apstrSQL & "LEFT JOIN " 
	apstrSQL = apstrSQL & "(SELECT 企業CD,社員CD,勤務区分 FROM E_ｼﾌﾄ申請F "
	apstrSQL = apstrSQL & "WHERE 年月日 = '" & agstrDateFrom & "' AND (店舗CD <> " & aglngSelTenpoCd & " " 
	if aglngSelBusyoCd <> "NOSELECT" then
		apstrSQL = apstrSQL & "OR 部署CD <> " & aglngSelBusyoCd & " " 
	end if
	apstrSQL = apstrSQL & ") GROUP BY 企業CD,社員CD,勤務区分) W_他申請 "		 
	apstrSQL = apstrSQL & "ON M_社員.企業CD = W_他申請.企業CD AND M_社員.社員CD = W_他申請.社員CD " 
	apstrSQL = apstrSQL & "WHERE M_社員.企業CD=" & aglngKigyoCd & " " 
	apstrSQL = apstrSQL & "AND ((CASE WHEN 新店舗開始日 <= '" & agstrDateFrom & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END = " & aglngSelTenpoCd & " " 
	if aglngSelBusyoCd <> "NOSELECT" then
		apstrSQL = apstrSQL & "AND CASE WHEN 新店舗開始日 <= '" & agstrDateFrom & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END = " & aglngSelBusyoCd & " " 
	end if
	apstrSQL = apstrSQL & ") OR NOT(W_自申請.勤務区分 IS NULL) OR NOT(W_自配置.勤務区分 IS NULL)) "
	apstrSQL = apstrSQL & "AND (出勤区分" & apstrTemp & "=0 or W_自申請.勤務区分<2 or W_自配置.勤務区分<2) "
    if aglngSyainCd <> "" then
		apstrSQL = apstrSQL & "AND M_社員.社員CD = " & aglngSyainCd & " "
	end if
	apstrSQL = apstrSQL & "AND 入社年月日 <= '" & agstrDateFrom & "' AND 退社年月日 >= '" & agstrDateFrom & "' "
	if agintSort = "0" then
		apstrSQL = apstrSQL & "ORDER BY CASE WHEN W_自配置.勤務区分<2 THEN 0 ELSE 1 END," 
		apstrSQL = apstrSQL & "CASE WHEN W_自申請.勤務区分 IS NULL THEN 1 ELSE 0 END,"
		apstrSQL = apstrSQL & "CASE WHEN CASE WHEN 新店舗開始日 <= '" & agstrDateFrom & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END = " & aglngSelTenpoCd & " THEN 0 ELSE 1 END,"
		if aglngSelBusyoCd <> "NOSELECT" then
			apstrSQL = apstrSQL & "CASE WHEN CASE WHEN 新店舗開始日 <= '" & agstrDateFrom & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END = " & aglngSelBusyoCd & " THEN 0 ELSE 1 END,"
		end if
	else
		apstrSQL = apstrSQL & "ORDER BY CASE WHEN 新店舗開始日 <= '" & agstrDateFrom & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END,"
	end if
	apstrSQL = apstrSQL & "社員区分,M_社員.社員CD "

	'検索データの取得
	agstrResultFlg = cfMkArraySearchData(apstrSQL,aglngDataCnt,agstrTblData,True)
	select case agstrResultFlg	
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDispHTML(1)
		exit function
	case SQL_NG
	'エラー時
		call csOutputLogTxt(err.number, "asGetData(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","gef140")
		call asDispHTML(99)
		exit function	
	end select
	
	'検索社員
	for xIdx=0 to aglngDataCnt - 1
		if xIdx=0 then
			xSyain = agstrTblData(COLIDX_SYAINCD,xIdx)
		else
			xSyain = xSyain & "," & agstrTblData(COLIDX_SYAINCD,xIdx)
		end if
	next

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	apstrSQL = "SELECT 社員CD,店舗CD,部署CD,出勤時間,退勤時間,1 " & _
			   "FROM E_人員配置F " & _
			   "WHERE 企業CD = " & aglngKigyoCd & " " & _
			   "AND 社員CD IN (" & xSyain & ") " & _
			   "AND 年月日 = '" & agstrDateFrom & "' " & _
			   "AND 勤務区分 <= 1 " & _
			   "UNION " & _
			   "SELECT 社員CD,店舗CD,部署CD,出勤時間,退勤時間,0 " & _
			   "FROM E_ｼﾌﾄ申請F " & _
			   "WHERE 企業CD = " & aglngKigyoCd & " " & _
			   "AND 社員CD IN (" & xSyain & ") " & _
			   "AND 年月日 = '" & agstrDateFrom & "' " & _
			   "AND 勤務区分 <= 1 " & _
			   "ORDER BY 社員CD"
	'検索データの取得
	agstrResultFlg = cfMkArraySearchData(apstrSQL,agstrHaichiCnt,agstrHaichiF,True)
	select case agstrResultFlg	
	case SQL_NG
	'エラー時
		call csOutputLogTxt(err.number, "asGetData(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","gef140")
		call asDispHTML(99)
		exit function	
	end select
		
	afGetData_ShiftSF = true
	
end function

function afGetDat_SyainName()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 社員名の取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/16 Ver 001 版数を001とする  by 山村
'*          　: 2007/02/08 Ver 7.2.6 エラーログ出力追加  by 飯塚
'************************************************************************
Dim apstrSQL        'SQL
Dim apstrResult     '結果
    
    afGetDat_SyainName = false
       
    apstrSQL = "SELECT 氏名 FROM M_社員 " & _
		       "WHERE 企業CD=" & aglngKigyoCd & _
		       " AND 社員CD = " & aglngSyainCd
    
    select case cfGetSearchData(apstrSQL,apstrResult,true)
    case SQL_SUCCESS
        agstrSyainNm = apstrResult
    case SQL_DATA_NONE
		call asDispHTML(3)
    case SQL_NG
		call csOutputLogTxt(err.number, "asGetData(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","gef140")
		call asDispHTML(99)
        exit function
    end select
    
    afGetDat_SyainName = true
    
end function


Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示HTML文作成(日別)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/16 Ver 001 版数を001とする  by 山村
'*          　: 2007/02/08 Ver 7.2.6 Status表示処理追加  by 飯塚
'*            : 2007/02/09 Ver 7.2.6 ボタンdisabled制御追加  by 飯塚
'************************************************************************
Dim xRow
Dim xCol
Dim xCol2
Dim xIdx
Dim xstrTemp
Dim xintTemp	
Dim xTempColor	'ｶﾗｰ
Dim xOuen
Dim apstrDisable
Dim apstrCheck
Dim apstrMsg
Dim apintHituyouJinin(23)
Dim apstrHaichi(23,1)
Dim apfontColor
Dim apintIndex					'時間ｶｳﾝﾀ用
Dim xstrDataTbl
Dim apintChkValue				'ﾁｪｯｸﾎﾞｯｸｽ値
Dim xNext

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

	xNext = cint(agstrKaisiTime) + (agintKensaku - 12) * (-1)
	if xNext >= 24 then
		xNext = xNext - 24 & ":00～"
	else
		xNext = xNext & ":00～"
	end if
			  
	if aglngSelBusyoCd="NOSELECT" then
		apstrMsg = "店舗"
	else
		apstrMsg = "部署"
	end if
		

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

%>
<body onload="afDispSyainNm();parent.fraTitle.asWinClose();ajPrevOn(1);"
      onunload="asWindowChk();">
	<table width="100%" height="100%" border=0>
	<form action="meisai.asp" method="post" name="frmTime" target="_self">
	<tr height="25px">
		<td width="25%" valign="top">
			<input type="button" style = "width:70px" value="<%=xNext%>" onclick="afNextPage(<%=(agintKensaku - 12) * (-1)%>,2);"  id=button2 name=button2>
		</td>
		<td width="450px" valign="top" align="right">
			<table border="0" width="100%">
			<tr height="20px">
				<td width="20px" bgcolor="<%=COLOR_SHIFT_TENPO%>"></td>
				<td width="110px">他店舗情報</td>
				<td width="20px" bgcolor="<%=COLOR_SHIFT_OUEN%>"></td>
				<td width="110px">他部署情報</td>
				<td width="20px" bgcolor="<%=COLOR_SHIFT%>"></td>
				<td width="110px">自<%=apstrMsg%>情報</td></tr></table></td>
		<td width="*" valign="top" align="right">
			<input type="hidden" name="hidRow" value="-1">
			<input type="hidden" name="hidCol" value="-1">
			<input type="hidden" name="hidKensaku" value="<%=agintKensaku%>">
			<input type="hidden" name="radKensakuJyouken" value="<%=agintPhase%>">
			<input type="hidden" name="hidShiftTime" value="<%=cint(agstrKaisiTime)%>">
			<input type="hidden" name="hidMaxRow" value="<%=cfArrayCount(agstrShiftData,2)/ 2 - 1%>">

			<input type="hidden" name="selTenpo" value="<%=aglngSelTenpoCd%>">
			<input type="hidden" name="selBusyo" value="<%=aglngSelBusyoCd%>">
			<input type="hidden" name="txtSyainCd" value="<%=aglngSyainCd%>">
			<input type="hidden" name="hidDateFrom" value="<%=agstrDateFrom%>">
			<input type="hidden" name="hidDateTo" value="<%=agstrDateTo%>">
			<input type="hidden" name="hidSort" value="<%=agintSort%>"></td>
	</tr>
	<tr height="69px">
		<td width="100%" valign="top" colspan="3">
	
	<%'ヘッダー部%>
	<div id="Layer_Top" style="scrolling:auto; overflow-x:hidden;overflow: scroll; width:100%; height:100%; z-index:1;top: 40px; ">
		<table BORDER="1" height="100%" width="100%" CELLSPACING="0" CELLPADDING="0" bordercolor=<% = GE_TABLE_BORDERCOLOR %> 
			 bordercolordark=<% = GE_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = GE_TABLE_BORDERCOLORLIGHT %>>
		<tr height="21px" align="center" bgcolor=<% = GE_TABLE_TITLE %>>
			<td width="23%" colspan="3"><font color="white">必要合計人数</font></td>
			<td width="5%" rowspan="2">
				<input type="button" value="計算" name="btnReKeisan" style="width:100%" onclick="afNextPage(<%=agintKensaku%>,1);"></td>
			
<%
	for xCol = 0 to 11
		if cint(apintHituyouJinin(xCol+agintKensaku)) = 0 then
			xintTemp = "&nbsp;"
		else
			xintTemp = cint(apintHituyouJinin(xCol+agintKensaku))			
		end if	

%>
			<td width="3%" style="font-size:90%;" bgcolor=<% = GE_TABLE_FIELD %> >
				<font id="idHNinzu<%=xCol%>" color="<%=apstrHaichi(xCol+agintKensaku,1)%>"><%=xintTemp%>
				<input name="hidHituyouNinzu<%=xCol%>" value="<%=apintHituyouJinin(xCol)%>" type="hidden">
				<input name="hidHituyouNinzu<%=xCol+12%>" value="<%=apintHituyouJinin(xCol+12)%>" type="hidden">
			</td>
<%
	next

%>
		</tr>
		<tr height="21px" align="center" bgcolor=<% = GE_TABLE_TITLE %>>
			<td colspan="3" width="23%"><font color="white">合計シフト人数</font></td>
		
<%	
	for xCol = 0 to 11
		if cint(apstrHaichi(xCol+agintKensaku,0)) = 0 then
			xintTemp = "&nbsp;"
		else
			xintTemp = cint(apstrHaichi(xCol+agintKensaku,0))
		end if	
%>
				<td bgcolor=<% = GE_TABLE_FIELD %>>
					<font id="idNinzu<%=xCol%>" color="<%=apstrHaichi(xCol+agintKensaku,1)%>"><%=xintTemp%></font>
				</td>
<%
	next
%>
		</tr>
		<tr align="center" bgcolor=<% = GE_TABLE_TITLE %> height="22px">
			<td width="17%"><font color="white">従業員</font></td>
			<td width="2%"><font color="white">区</font></td>
			<td width="4%"><font color="white">出勤</font></td>
			<td width="5%"><font color="white">労働</font></td>

<%	
	xCol = cint(agstrKaisiTime)+agintKensaku
	if xCol >= 24 then
		xCol = xCol-24
	end if
	xIdx = 0
	for xIdx = 0 to 11 
%>
	<td width="6%" bgcolor='<% = GE_TABLE_TITLE %>'>
	<font id="idJikan<%=xIdx%>" color='white'><%=xCol%></font></td>
<%		
		xCol = xCol + 1
		if xCol >= 24 then
			xCol = 0
		end if
	next
%>
		</tr>
		</table>
	</div></td></tr>
	<tr >
		<td width="100%" valign="top" colspan="3">
	
<%'従業員%>
	<div id="LayName" style="scrolling:auto;position:absolute;overflow-x:hidden;overflow : scroll;width:100%; height:100%; z-index:1;top:103px">
		<table BORDER="1" width="100%" CELLSPACING="0" CELLPADDING="0" bordercolor=<% = GE_TABLE_BORDERCOLOR %> 
			 bordercolordark=<% = GE_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = GE_TABLE_BORDERCOLORLIGHT %>>
<% 
	for xRow = 0 to cfArrayCount(agstrShiftData,2)/ 2 - 1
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

		'ﾁｪｯｸﾎﾞｯｸｽ値ｾｯﾄ
		if cint(agintPhase)=1 then
			apintChkValue = agstrShiftData(COLIDX_KINMUKBN,xRow*2)
		else
			apintChkValue = Request("hidKinKbn" & xRow)
		end if

		if apintChkValue = "0" then
			apstrCheck = "checked"
		else
			apstrCheck = ""
		end if
		if xOuen = "1" and agstrShiftData(COLIDX_KINMUKBN,xRow*2) >= "2" then
			apstrDisable = "disabled"
		else
			apstrDisable = ""
		end if

%>
			<tr height="17px" bgcolor=<% = xTempColor %>>
				<td width="7%" align="right">
					<a href="JavaScript:afOpenSyosaiWin('<%=xRow%>','<%=agstrDateFrom%>',
							'<%=agstrShiftData(COLIDX_SYAINCD,xRow*2)%>',
							'<%=agstrShiftData(COLIDX_SYAINNM,xRow*2)%>',
							'<%=agstrKaisiTime%>','<%=agintKensaku%>',
							'parent.opener.afChangeColor(<%=xRow%>,xTimeFrom,xTimeTo,<%=agintKensaku%>)');"><%=agstrShiftData(COLIDX_SYAINCD,xRow*2)%></a></td>
				<td width="10%" align="left">
					<a href="JavaScript:afOpenSyosaiWin('<%=xRow%>','<%=agstrDateFrom%>',
							'<%=agstrShiftData(COLIDX_SYAINCD,xRow*2)%>',
							'<%=agstrShiftData(COLIDX_SYAINNM,xRow*2)%>',
							'<%=agstrKaisiTime%>','<%=agintKensaku%>',
							'parent.opener.afChangeColor(<%=xRow%>,xTimeFrom,xTimeTo,<%=agintKensaku%>)');"><%=agstrShiftData(COLIDX_SYAINNM,xRow*2)%></a>
					<input type="hidden" name="hidOuen<%=xRow%>" value="<%=xOuen%>">
					<input type="hidden" name="hidSyaiCd<%=xRow%>" value="<%=agstrShiftData(COLIDX_SYAINCD,xRow*2)%>">
					<input type="hidden" name="hidSyaiKbn<%=xRow%>" value="<%=agstrShiftData(COLIDX_SYAINKBN,xRow*2)%>">
					<input type="hidden" name="hidSyaiNm<%=xRow%>" value="<%=agstrShiftData(COLIDX_SYAINNM,xRow*2)%>">
					<input type="hidden" name="hidMyTenpo<%=xRow%>" value="<%=agstrShiftData(COLIDX_TENPO,xRow*2)%>">
					<input type="hidden" name="hidMyBusyo<%=xRow%>" value="<%=agstrShiftData(COLIDX_BUSYO,xRow*2)%>">
					<input type="hidden" name="hidTenpo<%=xRow%>" value="<%=aglngSelTenpoCd%>"><%
		if aglngSelBusyoCd="NOSELECT" then
%>					<input type="hidden" name="hidBusyo<%=xRow%>" value="<%=agstrShiftData(COLIDX_BUSYO,xRow*2)%>"><%
		else
%>					<input type="hidden" name="hidBusyo<%=xRow%>" value="<%=aglngSelBusyoCd%>"><%
		end if
%>					<input type="hidden" name="hidDay<%=xRow%>" value="<%=agstrDateFrom%>"></td>
				<td width="2%" align="center" ><%=agstrShiftData(COLIDX_SYAINKBN,xRow*2)%></td>
				<td width="4%" align="center" >
					<input type="checkbox" name="hidKinKbn<%=xRow%>" value="<%=apintChkValue%>" 
					<%=apstrDisable%> onclick="afKinmuKbn(<%=xRow%>,<%=agintKensaku%>);" <%=apstrCheck%> ></td>
<%
		if IsNull(agstrShiftData(COLIDX_ROUDOTIME,xRow*2)) or agstrShiftData(COLIDX_ROUDOTIME,xRow*2)="" then
			xstrTemp = "　"
		else
			xstrTemp = FormatNumber(agstrShiftData(COLIDX_ROUDOTIME,xRow*2),2,-1)
		end if
%>			
				<td width="5%"  align="right" >
					<font id="idTime<%=xRow%>"><%=xstrTemp%></font>
					<input type="hidden" name="hidTime<%=xRow%>" value="<%=xstrTemp%>">
<%
		for xCol = 0 to 95
%>					<input type="hidden" name="hidYoteiCel<%=xRow%>" value="<%=agstrShiftData(xCol+COLIDX_LEFTTIME,xRow*2)%>">
					<input type="hidden" name="hidcel<%=xRow%>" value="<%=agstrShiftData(xCol+COLIDX_LEFTTIME,xRow*2+1)%>"><%
		next
%>				
				</td>
<%				
		xstrTemp = ""
		for xCol = 0+agintKensaku to 11+agintKensaku
			call afCommonHTML(xRow,xCol*4)
		next
%>		</tr><%				
	next
%>
		</table>
	</div></td>
	</form></tr></table>
<%
	'HTML文作成
	call asCreateJava

%>
</body>
</html>
<%
end sub
%>

<%
function afCommonHTML(xRow,xCol)
'************************************************************************
'*  関数名　　: Sub asCommonHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示HTML文作成(共通)
'*  引数　　　: xCol:15分単位,xCol2:1時間単位,xIndex1:予定、2:ｼﾌﾄ
'*  　　　　　: xData:ｼﾌﾄ時の対象ﾃﾞｰﾀ
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/16 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xIdx
Dim xTempColor	'ｶﾗｰ
			
%>
			<td width="6%">
				<table width="100%" height="100%" border="0">
				<tr bgcolor="white"><%
		for xIdx = 0 to 3
			select case agstrShiftData(xCol+COLIDX_LEFTTIME+xIdx,xRow*2+1)
			case "1" 
				xTempColor = COLOR_SHIFT
			case "2"
				xTempColor = COLOR_SHIFT_OUEN
			case "3"
				xTempColor = COLOR_SHIFT_TENPO
			case else
				xTempColor = "white"
			end select 
		
%>					<td width="25%"id="cel<%=xRow%>" bgcolor="<% = xTempColor %>">&nbsp;</td><%
		next
%>
				</tr></table>
			</td>
<%

end function

Sub asDispHTML(apintErrorCd)
'************************************************************************
'*  関数名　　: Sub asDispHTML(apintErrorCd)
'*  版数　　　: 001
'*  機能概要　: エラー表示時のHTML文作成
'*  引数　　　: apintErrorCd :エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/16 Ver 001 版数を001とする  by 山村
'*          　: 2007/02/08 Ver 7.2.6 Status表示処理追加  by 飯塚
'*            : 2007/02/09 Ver 7.2.6 ボタンdisabled制御追加  by 飯塚
'************************************************************************
	Dim apstrMsg			'メッセージ
	
	'エラー分別
	select case apintErrorCd
	case 1
		if aglngSyainCd <> "" then
			apstrMsg = "従業員『" & agstrSyainNm & "』さんは配置できません"
		else
			apstrMsg = "配置できる従業員が存在しません<br>申請入力後、再度配置してください"
		end if
	case 2
		apstrMsg = "勤怠基本マスタが登録されていません"
	case 3
		apstrMsg = "従業員コード『" & aglngSyainCd & "』の従業員は存在しません"
	case 99
		apstrMsg = "処理がタイムアウトになりました<BR>時間をおいて再度実行してください"
	end select
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆
	
	'HTML作成
%>
<body onload="afDispSyainNm();parent.fraTitle.asWinClose();ajPrevOn(0);">
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red"><strong><% = apstrMsg %><strong></font>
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
end sub
%>