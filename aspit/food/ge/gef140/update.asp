<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/cTime.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : update.asp
'*  版数　　　　　: 001 
'*  機能概要　　　: データのアップデート
'*  備考　　　　　:
'*  更新履歴　　　: 2001/01/23 Ver 001 版数を001とする  by 山村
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

	Dim aglngKigyoCd		'企業CD
	Dim agstrShiftTime		'シフト開始時間
	Dim agintPhase			'ﾌｪｰｽﾞ
	Dim agintMaxRow			'更新件数
	Dim agstrHaichi()		'更新用配列
	'Dim agstrTimeTbl(95,1)	'ﾀｲﾑﾃｰﾌﾞﾙ
	Dim agstrTimeTbl(95,2)	'ﾀｲﾑﾃｰﾌﾞﾙ

	Dim agstrProgramId

	'INDEX
	Const COL_SYAIN = 0		'従業員CD	
	Const COL_DATE = 1		'年月日
	Const COL_TENPO = 2     '店舗CD
	Const COL_BUSYO = 3     '部署CD
	Const COL_KBN = 4       '勤務区分
	Const COL_STIME = 5     '出勤時間
	Const COL_ETIME = 6     '退勤時間
	Const COL_ROUDO = 7     '労働時間
	Const COL_KEIHI = 8     '人件費
	
	
	call asMain()
	
Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/23 Ver 001 版数を001とする  by 山村
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub
			
	'引継企業CD
	aglngKigyoCd = Session("wk_ComCD")
	
	'ﾌｪｰｽﾞ
	agintPhase = Request("hidPhase")
	'更新件数
	agintMaxRow = Request("hidMaxRow")
	'シフト開始時間
	agstrShiftTime = Request("hidShiftTime")

	' プログラムIDの取得
	If Request("hidProgramId") <> "" Then
		agstrProgramId = "gef060"
	Else
		agstrProgramId = "gef140"
	End If

	'更新データの作成
	if Not(afGetData()) then exit sub
	if Not(afUpdData()) then exit sub
	'HTML作成
	call asDispHTML(1)
	
	%>
	<script Language="JavaScript">
	<!--
		parent.fraCommand.imgKensaku.src="../images/kensakukaishi_disable.gif";
		parent.fraCommand.imgKensaku.disabled=true;
		parent.fraCommand.imgKoushin.src="../images/koushin_disable.gif";
		parent.fraCommand.imgKoushin.disabled=true;
	//-->
	</script>
	<%
	
end sub

function afGetData()
'************************************************************************
'*  関数名　　: asGetData_Date()
'*  版数　　　: 001
'*  機能概要　: 更新データの作成
'*  引数　　　: 無
'*  戻り値　　: 無
'*  備考　　　:
'*  更新履歴　: 2001/01/23 Ver 001 版数を001とする  by 山村
'*          　: 2007/02/02 Ver 7.2.6 新勤怠人件費対応
'*          　:                      エラーログ出力追加  by 飯塚
'************************************************************************
Dim aplngSyainCd	'従業員CD
Dim apstrDay		'日付
Dim apintKinmKbn	'勤務区分
Dim aplngTenpoCd	'店舗CD
Dim aplngBusyoCd	'部署CD
Dim aparyTimeTbl	'ﾀｲﾑﾃｰﾌﾞﾙ
Dim xLoopRow		'ﾙｰﾌﾟｶｳﾝﾀ
Dim xIdx			'ﾙｰﾌﾟｶｳﾝﾀ
Dim xIdx2			'ﾙｰﾌﾟｶｳﾝﾀ
Dim xRow			'行番号
Dim xCol			'列番号
Dim aparyTanka()	'単価テーブル
Dim aparyTTime()	'単価時間
Dim apTemp()		'Temp
Dim xJinkenhi		'人件費
Dim xTemp			'Temp
Dim xFlg            'フラグ
Dim xStime
Dim xEtime
Dim apOuenFlg
Dim aparyZTime()	'残業時間◆◆◆
Dim aparyZangyo()	'残業データ◆◆◆
Dim aparyZFlg()     '残業フラグ配列◆◆◆
Dim apTemp2()		'Temp◆◆◆
Dim xTTimeDay		'日給時間◆◆◆
Dim xDayworkCount   '日給カウンター◆◆◆
Dim xHoliday        '祝祭日◆◆◆
Dim xCount          'カウンター◆◆◆
Dim xTekiyo         '単価UP適用フラグ◆◆◆
Dim xTanka()        '基本単価(基本UP単価)◆◆◆
Dim xKihonFlg		'基本単価フラグ◆◆◆
Dim xKinmuFrom		'勤務開始位置◆◆◆
Dim xKinmuTo		'勤務終了位置◆◆◆


	afGetData = false	'戻値初期化
	
	'redim aparyTTime(TANKA_MAX - 1)
	redim aparyTTime(6)
	xDayworkCount = 0
	
	'データ件数分繰り返す
	for xLoopRow = 0 to agintMaxRow
		erase agstrTimeTbl
		aplngSyainCd = Request("hidSyaiCd" & xLoopRow)			'従業員CD
		apstrDay = Request("hidDay" & xLoopRow)					'日付
		apintKinmKbn = Trim(Request("hidKinKbn" & xLoopRow))	'勤務区分
		aplngTenpoCd = Request("hidTenpo" & xLoopRow)			'店舗CD
		aplngBusyoCd = Request("hidBusyo" & xLoopRow)			'部署CD
		apOuenFlg = Request("hidOuen" & xLoopRow)				'応援フラグ
		aparyTimeTbl = Split(Request("hidcel" & xLoopRow),",")	'ﾀｲﾑﾃｰﾌﾞﾙ
	
		'勤務区分チェック
		if apintKinmKbn = "0" or apintKinmKbn = "1" then	
		'出勤
			'単価セット
			xStr = "SELECT " & _
				   "CASE WHEN 新単価開始日 <= '" & apstrDay & "' THEN 新単価1 ELSE 単価1 END " 
			for xIdx = 2 to TANKA_MAX 
				xStr = xStr & ",CASE WHEN 新単価開始日 <= '" & apstrDay & "' THEN 新単価" & xIdx & " ELSE 単価" & xIdx & " END " 
			next
			
				'基本単価の取得も
				xStr = xStr & ",CASE WHEN 新単価開始日 <= '" & apstrDay & "' THEN 新基本単価 ELSE 基本単価 END " 
				'給与区分＝"日給"の場合、日給の取得も
				'(日給＝"9999999999"となった場合、給与区分≠"日給"とする)
				xStr = xStr & ",CASE WHEN 給与区分 = '1' THEN (CASE WHEN 新単価開始日 <= '" & apstrDay & "' THEN 新日給 ELSE 日給 END) ELSE 9999999999 END "
				'単価UP適用区分(単価UPするか否か)の取得も
				xStr = xStr & ",CASE WHEN 新単価開始日 <= '" & apstrDay & "' THEN 新単価UP適用区分 ELSE 単価UP適用区分 END " 
			
			xStr = xStr & "FROM M_社員 WHERE 企業CD = " & aglngKigyoCd & " AND 社員CD = " & aplngSyainCd
			'単価の取得
			select case cfMkArraySearchData(xStr,xTemp,aparyTanka,True)	
			case SQL_NG
			'エラー時
				call csOutputLogTxt("asGetData(update.asp):", err.Description & "【SQL】" & xStr, "Error","err_" & agstrProgramId)
				call asDispHTML(99)
				exit function	
			end select
			
			'単価時間セット(ﾀｲﾑﾃｰﾌﾞﾙ)
			xHoliday = 0
			xStr = ""
			xStr = "SELECT COUNT(*) FROM M_祝祭日 " & _
			       "WHERE 年月日 = '" & apstrDay & "'"
			       
			select case cfGetSearchData(xStr,xHoliday,True)
			case SQL_DATA_NONE,SQL_DATA_DEL
			'データ無し処理
				call asDispHTML(0)
				exit function
			case SQL_NG
			'DBエラー時処理
				call csOutputLogTxt("asGetData(update.asp):", err.Description & "【SQL】" & xStr, "Error","err_" & agstrProgramId)
				call asDispHTML(99)
				exit function
			end select
			
			xStr = ""
			xStr = "SELECT 企業CD,店舗CD," & _
			       "       単価1開始時間,単価1UP設定,単価1UP設定区分," & _
			       "       単価2開始時間,単価2UP設定,単価2UP設定区分," & _
			       "       単価3開始時間,単価3UP設定,単価3UP設定区分," & _
			       "       単価4開始時間,単価4UP設定,単価4UP設定区分," & _
			       "       基本単価UP設定,基本単価UP設定区分,残業UP設定,残業UP設定区分,特定単価UP区分 " & _ 
				   "FROM " & _
			       " (SELECT * FROM M_単価時間設定 " & _
			       "  WHERE 適用区分 = 0 OR 適用区分 = 1  OR 適用区分 = 2 OR " & _ 
			       "      ( " & _
			       "        適用区分 >= 3 AND 適用区分 <=5 AND " & _
			       "        ((特殊日付FROM <= 特殊日付TO AND " & _
			       "         特殊日付FROM  <= RIGHT('" & apstrDay & "',5) AND " & _
			       "         特殊日付TO >= RIGHT('" & apstrDay & "',5)) OR " & _
			       "        (特殊日付FROM > 特殊日付TO AND " & _
			       "        ((特殊日付FROM <=RIGHT('" & apstrDay & "',5) and 特殊日付FROM <= '12/31')	OR " & _
			       "        (特殊日付TO >='01/01' and 特殊日付TO >=RIGHT('" & apstrDay & "',5))))) " & _
			       "      ) " & _ 
				   ") AS M_単価時間設定s, " & _
			       "       (SELECT CASE 業態CD WHEN NULL THEN 0 ELSE 業態CD END AS 業態CD " & _
			       "        FROM M_店舗 WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & aplngTenpoCd & ") AS M_店舗s " & _
			       "WHERE ((企業CD = " & aglngKigyoCd & " AND M_単価時間設定s.業態CD = M_店舗s.業態CD AND 店舗CD = " & aplngTenpoCd & ") OR" & _
			       "       (企業CD = " & aglngKigyoCd & " AND M_単価時間設定s.業態CD = M_店舗s.業態CD AND 店舗CD = 0) OR " & _
			       "       (企業CD = " & aglngKigyoCd & " AND M_単価時間設定s.業態CD = 0 AND 店舗CD = 0)) "
			
			'祝日なら
			if xHoliday = 1 then
				xStr = xStr & "AND 適用区分 <> 1 "
			else
				select case Weekday(apstrDay)
				'土曜日なら
				case 7 
					xStr = xStr & "AND 適用区分 <> 2 "
				'日曜なら
				case 1
					xStr = xStr & "AND 適用区分 <> 1 "
				'平日なら
				case Else
					xStr = xStr & "AND 適用区分 <> 1 AND 適用区分 <> 2 "
				end select
			end if
			
            xStr = xStr & "ORDER BY 企業CD DESC,M_単価時間設定s.業態CD DESC,店舗CD DESC,適用区分 DESC "
			
			select case cfMkArraySearchData(xStr,xTemp,apTemp2,True)
			case SQL_NG
			'エラー時
				call csOutputLogTxt("asGetData(update.asp):", err.Description & "【SQL】" & xStr, "Error","err_" & agstrProgramId)
				call asDispHTML(99)
				exit function
			case SQL_DATA_NONE,SQL_DATA_DEL
			'データがない時
				xStr = ""
				xStr = "SELECT 企業CD,0,単価1開始時間,0,0,単価2開始時間,0,0,単価3開始時間,0,0 ,単価4開始時間,0,0,0,0,0,0,0 " & _
				       "FROM M_勤怠基本 " & _
				       "WHERE 企業CD = " & aglngKigyoCd
				select case cfMkArraySearchData(xStr,xTemp,apTemp2,True)
				case SQL_NG
				'エラー時
					call csOutputLogTxt("asGetData(update.asp):", err.Description & "【SQL】" & xStr, "Error","err_" & agstrProgramId)
					call asDispHTML(99)
					exit function
				end select
			end select
			
			redim apTemp(5,4)
			xCount = 0
			for xIdx = 0 To 3
				if Not(IsNull(apTemp2(xIdx * 3 + 2,0)) or apTemp2(xIdx * 3 + 2,0) = "") then
					apTemp(0,xIdx) = apTemp2(xIdx * 3 + 2,0)
					apTemp(1,xIdx) = xIdx + 1
					apTemp(2,xIdx) = apTemp2(1,0)
					apTemp(3,xIdx) = apTemp2(0,0)
					apTemp(4,xIdx) = apTemp2(xIdx * 3 + 3,0)
					apTemp(5,xIdx) = apTemp2(xIdx * 3 + 4,0)
					xCount = xCount + 1
				end if
			next
	
			for xIdx = 0 To xCount - 1
		        If xIdx = xCount - 1 Then
		            xIdx2 = 0
		        Else
		            xIdx2 = xIdx + 1
		        End If
		        xStime = cint(cfGetCol(apTemp(0,xIdx),afTime(agstrShiftTime),0))
		        xEtime = cint(cfGetCol(apTemp(0,xIdx2),afTime(agstrShiftTime),0))
		        call cfSetTimeTbl2(xStime,xEtime,agstrTimeTbl,cint(apTemp(1,xIdx)),0,0)
		    Next
		    
			'基本単価で計算するか否か(単価1～4がALL"0"ならば基本単価フラグ="1"…基本単価で計算)
			xKihonFlg = 0
			if ccur(aparyTanka(5,0)) = 9999999999 then '日給ではない
				xKihonFlg = 1
				for xCol = 0 to TANKA_MAX - 1
					if Not(ccur(aparyTanka(xCol,0)) = 0 or IsNull(ccur(aparyTanka(xCol,0)))) then 
						xKihonFlg = 0
					End if
				next
			end if
		    
		    '特定単価UPするか否か/UP金額,UP率
				'aparyTanka(6,0) ・・・単価UP適用区分(社員ごと)／0:基本設定に準拠 1:単価UP適用 2:単価UP適用しない
				'apTemp2(18,0)   ・・・特定単価UP区分(店舗or業態or企業ごと)／0:適用しない, 1:適用

			xTekiyo = 0
			select case cint(aparyTanka(6,0))
			case 0
				if cint(apTemp2(18,0)) = 1 then
					xTekiyo = 1
				else
					xTekiyo = 0
				end if
			case 1
				xTekiyo = 1
			case 2
				xTekiyo = 0
			end select
			
			if xKihonFlg = 1 then
				xTekiyo = 1
			end if
		    
			'その時間帯が残業であるか否かの処理
			redim aparyZTime(20)
			redim aparyZangyo(3)
			redim aparyZFlg(95)
			xStr = ""
			xStr = "SELECT " & _
			       " 出勤区分0,出勤時間開始0,出勤時間終了0, " & _
				   " 出勤区分1,出勤時間開始1,出勤時間終了1, " & _
				   " 出勤区分2,出勤時間開始2,出勤時間終了2, " & _
				   " 出勤区分3,出勤時間開始3,出勤時間終了3, " & _
				   " 出勤区分4,出勤時間開始4,出勤時間終了4, " & _
				   " 出勤区分5,出勤時間開始5,出勤時間終了5, " & _
				   " 出勤区分6,出勤時間開始6,出勤時間終了6, " & _
				   " 基本勤務時間0,基本勤務時間1,基本勤務時間2,基本勤務時間3, " & _
				   " 基本勤務時間4,基本勤務時間5,基本勤務時間6,基本勤務時間7 " & _
				   "FROM M_社員 WHERE 企業CD = " & aglngKigyoCd & " AND 社員CD = " & aplngSyainCd
				'出勤時間等のデータ取得
				select case cfMkArraySearchData(xStr,xTemp,aparyZTime,True)	
				case SQL_NG
				'エラー時
					call csOutputLogTxt("asGetData(update.asp):", err.Description & "【SQL】" & xStr, "Error","err_" & agstrProgramId)
					call asDispHTML(99)
					exit function	
				end select

				select case Weekday(apstrDay)
				case 1 '日
					aparyZangyo(0) = aparyZTime(0,0)
					aparyZangyo(1) = aparyZTime(1,0)
					aparyZangyo(2) = aparyZTime(2,0)
					aparyZangyo(3) = aparyZTime(21,0)
				case 2 '月
					aparyZangyo(0) = aparyZTime(3,0)
					aparyZangyo(1) = aparyZTime(4,0)
					aparyZangyo(2) = aparyZTime(5,0)
					aparyZangyo(3) = aparyZTime(22,0)
				case 3 '火
					aparyZangyo(0) = aparyZTime(6,0)
					aparyZangyo(1) = aparyZTime(7,0)
					aparyZangyo(2) = aparyZTime(8,0)
					aparyZangyo(3) = aparyZTime(23,0)
				case 4 '水
					aparyZangyo(0) = aparyZTime(9,0)
					aparyZangyo(1) = aparyZTime(10,0)
					aparyZangyo(2) = aparyZTime(11,0)
					aparyZangyo(3) = aparyZTime(24,0)
				case 5 '木
					aparyZangyo(0) = aparyZTime(12,0)
					aparyZangyo(1) = aparyZTime(13,0)
					aparyZangyo(2) = aparyZTime(14,0)
					aparyZangyo(3) = aparyZTime(25,0)
				case 6 '金
					aparyZangyo(0) = aparyZTime(15,0)
					aparyZangyo(1) = aparyZTime(16,0)
					aparyZangyo(2) = aparyZTime(17,0)
					aparyZangyo(3) = aparyZTime(26,0)
				case 7 '土
					aparyZangyo(0) = aparyZTime(18,0)
					aparyZangyo(1) = aparyZTime(19,0)
					aparyZangyo(2) = aparyZTime(20,0)
					aparyZangyo(3) = aparyZTime(27,0)
				end select
				
				'祝日なら
				if xHoliday = 1 then
					aparyZangyo(3) = aparyZTime(28,0)
				end if
			
			'基本単価の計算(基本単価UPを考慮)
			'apTemp2(14,0)  ・・・基本単価UP設定／額面,割合登録 (画面は百分率入力)
			'apTemp2(15,0)  ・・・基本単価UP設定区分／0:金額, 1:UP率
			redim xTanka(4)
			for xIdx = 0 to 4
				if xTekiyo = 1 Or xIdx = 4 then
					if ccur(aparyTanka(xIdx,0)) <> 0 then
						select case cint(apTemp2(15,0))
						case 0
							xTanka(xIdx) = ccur(aparyTanka(xIdx,0)) + ccur(apTemp2(14,0))
						case 1
							xTanka(xIdx) = ccur(aparyTanka(xIdx,0)) * (ccur(apTemp2(14,0)) + ccur(1))
						case else
							xTanka(xIdx) = ccur(aparyTanka(xIdx,0))
						end select
					end if
				else
					xTanka(xIdx) = ccur(aparyTanka(xIdx,0))
				end if
			next

			for xIdx = 0 to TANKA_MAX - 1
				aparyTTime(xIdx)=0
			next
			
			'基本勤務時間カウント
			xCount = 0
			aparyZangyo(3) = aparyZangyo(3) * 4

			xFlg = 0	'(0:初期値 1:出勤中 2:退勤)
			xTTimeDay = 0	'日給時間のカウント用
			for xIdx = 0 to 95
				agstrTimeTbl(xIdx,1) = Trim(aparyTimeTbl(xIdx))
				
				'残業フラグセット
				if agstrTimeTbl(xIdx,1) = "1" then
					if aparyZangyo(3) > xCount then
						agstrTimeTbl(xIdx,2) = 0
					else
						agstrTimeTbl(xIdx,2) = 1
					end if
					xCount = xCount + 1
				else
					agstrTimeTbl(xIdx,2) = 0
				end if
				
				if agstrTimeTbl(xIdx,1) = "1" then
					'出勤時間チェック
					if xFlg = 0 then
						xStime = cfGetTime(xIdx,agstrShiftTime,0)
						xFlg = 1
					end if
					'単価時間足し込み
					if apTemp(1,0)<>"0" then
						if agstrTimeTbl(xIdx,2) = "1" then
							aparyTTime(6)=aparyTTime(6)+1
						end if

						' デバッグ時にエラーとなるのを防ぐため(CInt時に数値でないと怒られるのを避ける)
						If agstrTimeTbl(xIdx, 0) = "" Or IsNull(agstrTimeTbl(xIdx, 0)) Then
							agstrTimeTbl(xIdx, 0) = 0
						End If

						aparyTTime(cint(agstrTimeTbl(xIdx,0))-1)=aparyTTime(cint(agstrTimeTbl(xIdx,0))-1)+1
					end if
				end if
				'退勤時間チェック
				if xFlg = 1 and (xIdx = 95 or agstrTimeTbl(xIdx,1) <> "1")  then
					if xIdx = 95 then
						xEtime = cfGetTime(0,agstrShiftTime,0)
					else
						xEtime = cfGetTime(xIdx,agstrShiftTime,0)
					end if
					xFlg = 2
				end if
				if xFlg = 2 then
					xRow = cfArrayCount(agstrHaichi,2)
					Redim preserve agstrHaichi(8,xRow)
					agstrHaichi(COL_SYAIN,xRow) = aplngSyainCd	'従業員CD
					agstrHaichi(COL_DATE,xRow) = apstrDay		'日付
					agstrHaichi(COL_TENPO,xRow) = aplngTenpoCd	'店舗CD
					agstrHaichi(COL_BUSYO,xRow) = aplngBusyoCd	'部署CD
					agstrHaichi(COL_KBN,xRow) = apintKinmKbn	'勤務区分
					agstrHaichi(COL_STIME,xRow) = xStime		'出勤時間
					agstrHaichi(COL_ETIME,xRow) = xEtime		'退勤時間
					agstrHaichi(COL_ROUDO,xRow) = 0				'労働時間(初期化)
					agstrHaichi(COL_KEIHI,xRow) = 0				'人件費(初期化)
					
					'xTekiyo         ・・・特定単価UP適用フラグ／0:適用しない, 1:適用する
					'xTanka(0～4)    ・・・基本単価
					'apTemp2(16,0)   ・・・残業UP設定／額面,割合登録 (画面は百分率入力)
					'apTemp2(17,0)   ・・・残業UP設定区分／0:金額, 1:UP率
					'apTemp(4,0)～apTemp(4,3)         ・・・単価1～4UP設定
					'apTemp(5,0)～apTemp(5,3)         ・・・単価1～4UP設定区分
					'aparyTanka(0,0)～aparyTanka(3,0) ・・・単価１～４(UPはなし)
					'aparyTTime(0)～aparyTTime(3)     ・・・単価１～４の時間数
					'aparyTTime(6)                    ・・・残業の時間数

					if xKihonFlg = 1 and ccur(aparyTanka(5,0)) = 9999999999 then '日給以外で単価1～4の設定がない
						for xCol = 0 to TANKA_MAX - 1
							'人件費					
							if cint(xTanka(4)) <> 0 then
								select case cint(apTemp(5,xCol))
								case 0
									agstrHaichi(COL_KEIHI,xRow) = ccur(agstrHaichi(COL_KEIHI,xRow)) + ccur(ccur(aparyTTime(xCol)/4) * ccur(ccur(xTanka(4)) + ccur(apTemp(4,xCol))))
								case 1
									agstrHaichi(COL_KEIHI,xRow) = ccur(agstrHaichi(COL_KEIHI,xRow)) + ccur(ccur(aparyTTime(xCol)/4) * ccur(ccur(xTanka(4)) * (ccur(apTemp(4,xCol)) + ccur(1))))
								end select
							else
								agstrHaichi(COL_KEIHI,xRow) = ccur(agstrHaichi(COL_KEIHI,xRow)) + ccur(ccur(aparyTTime(xCol)/4) * ccur(xTanka(4)))
							end if
							
							aparyTTime(4) = aparyTTime(4) + aparyTTime(xCol)
						next
						
						'人件費(残業分プラス)
						if cint(xTanka(4)) <> 0 then
							select case cint(apTemp2(17,0))
							case 0
								agstrHaichi(COL_KEIHI,xRow) = ccur(agstrHaichi(COL_KEIHI,xRow)) + ccur(ccur(aparyTTime(6)/4) * ccur(apTemp2(16,0)))
							case 1
								agstrHaichi(COL_KEIHI,xRow) = ccur(agstrHaichi(COL_KEIHI,xRow)) + ccur(ccur(aparyTTime(6)/4) * ccur(ccur(xTanka(4)) * (ccur(apTemp2(16,0)))))
							end select
						end if
						
						agstrHaichi(COL_ROUDO,xRow) = ccur(aparyTTime(4)/4)
					else
						'日給の場合、人件費の設定はあと
						if ccur(aparyTanka(5,0)) = 9999999999 then '日給以外
							for xCol = 0 to TANKA_MAX - 1
								'人件費					
								agstrHaichi(COL_KEIHI,xRow) = ccur(agstrHaichi(COL_KEIHI,xRow)) + ccur(ccur(aparyTTime(xCol)/4) * ccur(xTanka(xCol)))

								agstrHaichi(COL_ROUDO,xRow) = ccur(agstrHaichi(COL_ROUDO,xRow)) + ccur(aparyTTime(xCol)/4)
							next

							'人件費(残業分プラス)
							if cint(xTanka(4)) <> 0 then
								select case cint(apTemp2(17,0))
								case 0
									agstrHaichi(COL_KEIHI,xRow) = ccur(agstrHaichi(COL_KEIHI,xRow)) + ccur(ccur(aparyTTime(6)/4) * ccur(apTemp2(16,0)))
								case 1
									agstrHaichi(COL_KEIHI,xRow) = ccur(agstrHaichi(COL_KEIHI,xRow)) + ccur(ccur(aparyTTime(6)/4) * ccur(ccur(xTanka(4)) * (ccur(apTemp2(16,0)))))
								end select
							end if

						else '日給
							for xCol = 0 to TANKA_MAX - 1
							'時間のカウント(15分が何回か)
							xTTimeDay = xTTimeDay + ccur(aparyTTime(xCol)) '全体
							agstrHaichi(COL_ROUDO,xRow) = ccur(agstrHaichi(COL_ROUDO,xRow)) + ccur(aparyTTime(xCol)/4) 
							next
						end if
					end if
					
					'初期化----s
					xFlg = 0	
					for xCol = 0 to 6
						aparyTTime(xCol)=0
					next
					'初期化----e
				end if
			next
			
			'人件費(日給)
			if ccur(aparyTanka(5,0)) <> 9999999999 then
				xRow = cfArrayCount(agstrHaichi,2)
				if xTTimeDay <> 0 then
					for xIdx = xDayworkCount to xRow - 1
						agstrHaichi(COL_KEIHI,xIdx) = (ccur(aparyTanka(5,0)) / ccur(xTTimeDay/4)) * agstrHaichi(COL_ROUDO,xIdx)
					next
				end if
				xDayworkCount = xRow
			Else
				xDayworkCount = xRow + 1
			end if

		else
		'休み
			if apOuenFlg="0" or apintKinmKbn="" then
				xRow = cfArrayCount(agstrHaichi,2)
				Redim preserve agstrHaichi(8,xRow)	
				agstrHaichi(COL_SYAIN,xRow) = aplngSyainCd	'従業員CD
				agstrHaichi(COL_DATE,xRow) = apstrDay		'日付
				agstrHaichi(COL_TENPO,xRow) = aplngTenpoCd	'店舗CD
				agstrHaichi(COL_BUSYO,xRow) = aplngBusyoCd	'部署CD
				agstrHaichi(COL_KBN,xRow) = apintKinmKbn	'勤務区分
				agstrHaichi(COL_STIME,xRow) = "99:99"		'出勤時間
				agstrHaichi(COL_ETIME,xRow) = "99:99"		'退勤時間
				agstrHaichi(COL_ROUDO,xRow) = 0				'労働時間
				agstrHaichi(COL_KEIHI,xRow) = 0				'人件費
			end if
		end if
	next	
	
	afGetData = true	'戻値セット
	
end function

function afUpdData()
'************************************************************************
'*  関数名　　: afUpdData()
'*  版数　　　: 001
'*  機能概要　: 更新
'*  引数　　　: 無
'*  戻り値　　: 無
'*  備考　　　:
'*  更新履歴　: 2001/01/24 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrSyainCd	'従業員CD
Dim apstrDate
Dim xRow			'行番号
Dim xCnt


on error resume next

	afUpdData = false	'戻値初期化
	
	'データベース接続
	if Not(cfConnectDatabase()) then
		call asDispHTML(99)
		exit function
	end if

	objConn.BeginTrans	'トランザクション開始
	
	apstrSyainCd = 0
	apstrDate = ""
	'データ件数分繰り返す
	for xRow = 0 to cfArrayCount(agstrHaichi,2) - 1
		if apstrSyainCd <> agstrHaichi(COL_SYAIN,xRow) or apstrDate <> agstrHaichi(COL_DATE,xRow) Then
			xStr = "DELETE FROM E_人員配置F WHERE 企業CD = " & aglngKigyoCd & " " & _
			       "AND 店舗CD = " & agstrHaichi(COL_TENPO,xRow) & " " & _
			       "AND 部署CD = " & agstrHaichi(COL_BUSYO,xRow) & " " & _
			       "AND 社員CD = " & agstrHaichi(COL_SYAIN,xRow) & " " & _
			       "AND 年月日 = '" & agstrHaichi(COL_DATE,xRow) & "'"

			objConn.EXECUTE xStr,xCnt

			'HTML作成
			if err<>0 then
			'ﾒｯｾｰｼﾞ表示
				call csOutputLogTxt("afUpdData(update.asp):", err.Description & "【SQL】" & xStr, "Error","err_" & agstrProgramId)
				objConn.RollbackTrans
				call cfCloseDatabase
				call asDispHTML(99)
				exit function
			end if
	    end if
	    
	    if agstrHaichi(COL_KBN,xRow)<>"" then
			xStr = "INSERT INTO E_人員配置F (" & _
				   "企業CD,社員CD,年月日,店舗CD,部署CD,勤務区分,出勤時間,退勤時間,労働時間,人件費,ﾕｰｻﾞID,更新日付" & _
				   ") VALUES (" & _
				   aglngKigyoCd & "," & agstrHaichi(COL_SYAIN,xRow) & ",'" & _
				   agstrHaichi(COL_DATE,xRow) & "'," & agstrHaichi(COL_TENPO,xRow) & "," & _
				   agstrHaichi(COL_BUSYO,xRow) & "," & agstrHaichi(COL_KBN,xRow) & ",'" & _
				   agstrHaichi(COL_STIME,xRow) & "','" & agstrHaichi(COL_ETIME,xRow) & "'," & _
				   agstrHaichi(COL_ROUDO,xRow) & "," & agstrHaichi(COL_KEIHI,xRow) & ",'" & _
				   Session("LogonID") & "','" & cfSetDatetime & "')" 
				   
			objConn.EXECUTE xStr

			'HTML作成
			if err<>0 then
			'ﾒｯｾｰｼﾞ表示
				call csOutputLogTxt("afUpdData(update.asp):", err.Description & "【SQL】" & xStr, "Error","err_" & agstrProgramId)
				objConn.RollbackTrans
				call cfCloseDatabase
				call asDispHTML(99)
				exit function
			end if

			xStr = "UPDATE E_人員配置F SET " & _
				   "勤務区分 = " & agstrHaichi(COL_KBN,xRow) & "," & _
				   "ﾕｰｻﾞID = '" & Session("LogonID") & "'," & _
				   "更新日付 = '" & cfSetDatetime & "' " & _
				   "WHERE 企業CD = " & aglngKigyoCd & " " & _
				   "AND 社員CD = " & agstrHaichi(COL_SYAIN,xRow) & " " & _
				   "AND 年月日 = '" & agstrHaichi(COL_DATE,xRow) & "' " 
				   
			objConn.EXECUTE xStr

			'HTML作成
			if err<>0 then
			'ﾒｯｾｰｼﾞ表示
				call csOutputLogTxt("afUpdData(update.asp):", err.Description & "【SQL】" & xStr, "Error","err_" & agstrProgramId)
				objConn.RollbackTrans
				call cfCloseDatabase
				call asDispHTML(99)
				exit function
			end if
		end if
		
		apstrSyainCd = agstrHaichi(COL_SYAIN,xRow)
		apstrDate = agstrHaichi(COL_DATE,xRow)	   
	next
	
	objConn.CommitTrans	'ｺﾐｯﾄ
	
	call cfCloseDatabase
	
	afUpdData = true	'戻値セット
	
end function

Sub asDispHTML(apintCd)
'************************************************************************
'*  関数名　　: asDispHTML(apintCd)
'*  版数　　　: 001
'*  機能概要　: 表示時のHTML文作成
'*  引数　　　: apintCd :MSG種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/23 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrMsg			'メッセージ
	
	select case cint(apintCd)
	case 1
		apstrMsg = "更新が正常に終了しました"
	case 2
		apstrMsg = "単価関連のマスタに必要なデータが存在しませんでした"
	case 99
		apstrMsg = "処理がタイムアウトになりました<BR>時間をおいて再度実行してください"
	end select
	
	'HTML作成
%>
<body onload="parent.fraCommand.location.href='command.asp';parent.fraTitle.asWinClose();">
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red"><strong><% = apstrMsg %><strong></font>
	</td></tr>
	</table>
	</center>
</body>
</html>
<%
end sub

%>

