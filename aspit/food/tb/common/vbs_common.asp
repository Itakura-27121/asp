<!-- vbs_common.asp Rev 17.4.24 -->
<%



Function cfKintaiCommon_CStr(xValue)
'************************************************************************
'*  関数名		: cfKintaiCommon_CStr
'*  機能概要	: 文字型に変換(Null値に対応)
'*  引数		: xValue : 変換対象値
'*  戻り値		: 文字列(Null,Empty値の場合は空文字)
'*  備考		: 
'*  更新履歴	: Rev 2011/12/15 新規作成 by 鈴木
'*              : Rev 15.11.12   №15_053 勤怠強制更新対応 by 佐藤
'*              :                特殊設定(SP1～3)が年跨ぎだった場合の不具合対応 by 土井
'************************************************************************
	cfKintaiCommon_CStr = ""
	If IsNull(xValue) = False Then
		cfKintaiCommon_CStr = Trim(CStr(xValue))
	End If
End Function


Sub csKintaiCommon_GetRestMarumeTime _
	(xRestStartTime _
	, xRestEndTime _
	, xRestMarumeMin _
	, xRestMarumeKbn _
	, ByRef rRestStartMarumeTime _
	, ByRef rRestEndMarumeTime)
'************************************************************************
'*  関数名		: csKintaiCommon_GetRestMarumeTime
'*  機能概要	: 休憩丸め時間を取得
'*  引数		: xRestStartTime       : 休憩開始時間(hh:nn)
'*				: xRestEndTime         : 休憩終了時間(hh:nn)
'*				: xRestMarumeMin       : 休憩時間まるめ分
'*				: xRestMarumeKbn       : 休憩時間まるめ区分(0:前後 1:前 2:後)
'*				: rRestStartMarumeTime : (OUT)休憩開始まるめ時間(hh:nn)
'*				: rRestEndMarumeTime   : (OUT)休憩終了まるめ時間(hh:nn)
'*  備考		: 
'*  更新履歴	: Rev 2011/12/15 新規作成 by 鈴木
'*  更新履歴	: Rev 12.12.11   休憩時間の前・後の区分が逆になっているバグ修正 by 神田
'*  更新履歴	: Rev 14.5.13    Rev 14.5.13  休憩時間の打刻差異発生バグ修正(打刻が無い場合は空白を返す) by 西野
'*              : Rev 15.11.12   №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
	Dim xdateStart
	Dim xdateEnd
	Dim xdateTemp
	Dim xRestTime
	
	
	If (CStr(xRestMarumeKbn) = "1") Or (CStr(xRestMarumeKbn) = "2") Then
		
		'日付型に変換
		xdateStart = CDate(DatePart("yyyy", Now) & "/" & DatePart("m", Now) & "/" & DatePart("d", Now) & " " & xRestStartTime)
		If xRestStartTime <= xRestEndTime Then
			xdateEnd = CDate(DatePart("yyyy", Now) & "/" & DatePart("m", Now) & "/" & DatePart("d", Now) & " " & xRestEndTime)
		Else
			xdateEnd = CDate(DatePart("yyyy", DateAdd("d", 1, Now)) & "/" & DatePart("m", DateAdd("d", 1, Now)) & "/" & DatePart("d", DateAdd("d", 1, Now)) & " " & xRestEndTime)
		End If
		'実休憩時間を取得(丸め分で切上げ)
		xRestTime = DateDiff("n", xdateStart, xdateEnd)
		If xRestTime Mod CInt(xRestMarumeMin) > 0 Then
			xRestTime = ((xRestTime \ xRestMarumeMin) + 1) * xRestMarumeMin
		End If
		
		If (CStr(xRestMarumeKbn) = "2") Then
		'後ろにまるめる(終了時間から開始時間を計算する Rev 12.12.11)
			'終了時間 ⇒ 切上
			rRestEndMarumeTime = cfKintaiCommon_RoundTime(xRestEndTime, CInt(xRestMarumeMin), 0)
			'開始時間 ⇒ 終了時間 - 実休憩時間
			xdateTemp = CDate(DatePart("yyyy", Now) & "/" & DatePart("m", Now) & "/" & DatePart("d", Now) & " " & rRestEndMarumeTime)
			xdateTemp = DateAdd("n", -1*xRestTime, xdateTemp)
			rRestStartMarumeTime = Right("0" & CStr(DatePart("h", xdateTemp)), 2) & ":" & Right("0" & CStr(DatePart("n", xdateTemp)), 2)
		Else
		'前にまるめる(開始時間から終了時間を計算する Rev 12.12.11)
			'開始時間 ⇒ 切捨
			rRestStartMarumeTime = cfKintaiCommon_RoundTime(xRestStartTime, CInt(xRestMarumeMin), 1)
			'終了時間 ⇒ 開始時間 + 実休憩時間
			xdateTemp = CDate(DatePart("yyyy", Now) & "/" & DatePart("m", Now) & "/" & DatePart("d", Now) & " " & rRestStartMarumeTime)
			xdateTemp = DateAdd("n", xRestTime, xdateTemp)
			rRestEndMarumeTime = Right("0" & CStr(DatePart("h", xdateTemp)), 2) & ":" & Right("0" & CStr(DatePart("n", xdateTemp)), 2)
		End If
		
	Else
		
		'開始時間 ⇒ 切捨
		rRestStartMarumeTime = cfKintaiCommon_RoundTime(xRestStartTime, CInt(xRestMarumeMin), 1)

		'終了時間 ⇒ 切上
		rRestEndMarumeTime = cfKintaiCommon_RoundTime(xRestEndTime, CInt(xRestMarumeMin), 0)
		
	End If
	
	'打刻が無い場合は、空白を返す(Rev 14.5.13)
	If xRestStartTime = "" Then
	    rRestStartMarumeTime =""
	End If
	If xRestEndTime = "" Then
	    rRestEndMarumeTime =""
	End If
	
End Sub


Function cfKintaiCommon_CompareTime(xDataChangeTime, xStartTime, xEndTime)
'************************************************************************
'*  関数名		: cfKintaiCommon_CompareTime
'*  機能概要	: 時間の大小比較
'*  引数		: xDataChangeTime : 日付切替時間(hh:mm)
'*				: xStartTime      : 開始時間(hh:mm)
'*				: xEndTime        : 終了時間(hh:mm)
'*  戻り値		: 1:開始時間のほうが早い、0:等しい、-1:終了時間のほうが早い
'*  備考		: 
'*  更新履歴	: Rev 2011/12/15 新規作成 by 鈴木
'*              : Rev 15.11.12   №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
	
	cfKintaiCommon_CompareTime = 0
	
	If xStartTime <> xEndTime Then
		If xEndTime < xDataChangeTime And xDataChangeTime <= xStartTime Then
			'終了時間のみ日跨ぎが発生している場合 ⇒ 開始時間の方が早い
			cfKintaiCommon_CompareTime = 1
		ElseIf xStartTime < xDataChangeTime And xDataChangeTime <= xEndTime Then
			'開始時間のみ日跨ぎが発生している場合 ⇒ 終了時間の方が早い
			cfKintaiCommon_CompareTime = -1
		Else
			'上記以外の場合 ⇒ 時間を比較して判断
			If xStartTime < xEndTime Then
				cfKintaiCommon_CompareTime = 1
			Else
				cfKintaiCommon_CompareTime = -1
			End If
		End If
	End If
	
End Function


Function cfKintaiCommon_GetJikan(xstrStartTime, xstrEndTime)
'************************************************************************
'*  関数名		: cfKintaiCommon_GetJikan
'*  機能概要	: 開始時間と終了時間から時間を取得
'*  引数		: xstrStartTime : 開始時間(hh:mm)
'*				: xstrEndTime   : 終了時間(hh:mm)
'*  戻り値		: 時間(10進数)
'*  備考		: 
'*  更新履歴	: Rev 2011/12/15 新規作成 by 鈴木
'*              : Rev 15.11.12   №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
	Dim xdataStart
	Dim xdataEnd
	
	cfKintaiCommon_GetJikan = 0
	
	'どちらかの時間が未入力の場合"0"を返却
	If xstrStartTime = "" Or xstrEndTime = "" Then Exit Function
	
	'日付型に変換
	xdataStart = CDate(DatePart("yyyy", Now) & "/" & DatePart("m", Now) & "/" & DatePart("d", Now) & " " & xstrStartTime)
	If xstrStartTime <= xstrEndTime Then
		xdataEnd = CDate(DatePart("yyyy", Now) & "/" & DatePart("m", Now) & "/" & DatePart("d", Now) & " " & xstrEndTime)
	Else
		xdataEnd = CDate(DatePart("yyyy", DateAdd("d", 1, Now)) & "/" & DatePart("m", DateAdd("d", 1, Now)) & "/" & DatePart("d", DateAdd("d", 1, Now)) & " " & xstrEndTime)
	End If
	
	'開始時間と終了時間の差を計算
	cfKintaiCommon_GetJikan = ((CCur(xdataEnd - xdataStart) * 1440) \ 60) + (((CCur(xdataEnd - xdataStart) * 1440) Mod 60) / 60)
    cfKintaiCommon_GetJikan = cfKintaiCommon_RoundNumber(2, cfKintaiCommon_GetJikan * 10000) / 10000
    
End Function



Function cfKintaiCommon_GetRestTime(dateFr, dateTo, dateRstS, dateRstE)
'************************************************************************
'*  関数名		: cfKintaiCommon_GetRestTime
'*  機能概要	: 単価毎の休憩時間を取得
'*  引数		: strFr   : 単価開始時間
'*				: strTo   : 単価終了時間
'*				: strRst  : 休憩開始時間
'*				: strRstE : 休憩終了時間
'*  戻り値		: 休憩時間(エラー時は0を返す)
'*  備考		: 
'*  更新履歴	: Rev 2011/12/15 food/common/ckintai.aspから移植 by 鈴木
'*              : Rev 15.11.12   №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************

    cfKintaiCommon_GetRestTime = 0
	
	If dateFr <= dateRstS And dateRstE <= dateTo Then                       
        '休憩時間が単価時間の範囲内 ⇒ 休憩終了時間 - 休憩開始時間
        cfKintaiCommon_GetRestTime = ((CCur(dateRstE - dateRstS) * 1440) \ 60) + (((CCur(dateRstE - dateRstS) * 1440) Mod 60) / 60)
    ElseIf dateRstS < dateFr And dateFr < dateRstE And dateRstE <= dateTo Then 
        '休憩時間が単価開始時間を含む ⇒ 休憩終了時間 - 単価開始時間
        cfKintaiCommon_GetRestTime = ((CCur(dateRstE - dateFr) * 1440) \ 60) + (((CCur(dateRstE - dateFr) * 1440) Mod 60) / 60)
    ElseIf dateRstS < dateTo And dateTo < dateRstE And dateFr <= dateRstS Then 
        '休憩時間が単価終了時間を含む ⇒ 単価終了時間 - 休憩開始時間
        cfKintaiCommon_GetRestTime = ((CCur(dateTo - dateRstS) * 1440) \ 60) + (((CCur(dateTo - dateRstS) * 1440) Mod 60) / 60)
    ElseIf dateRstS < dateFr And dateTo < dateRstE Then
        '休憩時間が単価時間に含まれない ⇒ 単価終了時間 - 単価開始時間
        cfKintaiCommon_GetRestTime = ((CCur(dateTo - dateFr) * 1440) \ 60) + (((CCur(dateTo - dateFr) * 1440) Mod 60) / 60)
    End If
     
    cfKintaiCommon_GetRestTime = cfKintaiCommon_RoundNumber(2,cfKintaiCommon_GetRestTime * 10000) / 10000
   
    Exit Function
    
End Function


Function cfKintaiCommon_GetKinmuH(inIdx(), inarrTanTime(), inFrTime, inToTime, ByRef outEndTime, ByRef outIdx)
'************************************************************************
'*  関数名		: cfKintaiCommon_GetKinmuH
'*  機能概要	: 単価毎の勤務時間を取得する
'*  引数		: inIdx(0～3):単価時間を昇順に並べた場合の順序
'*				: inarrTanTime(0～3):単価開始時間
'*				: inFrTime:退社時間
'*				: inToTime:終了時間
'*				: outEndTime:
'*				: outIdx:
'*  戻り値		: True:成功,False:失敗
'*  備考		:
'*  更新履歴	: Rev 2011/12/15 food/common/ckintai.aspから移植 by 鈴木
'*              : Rev 15.11.12   №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************

    
    cfKintaiCommon_GetKinmuH = False
    
    '----------------------------------------------------------------
    '※単価1～4開始時間を時間の昇順に並び替えて処理します。
    '例)単価時間設定が次の場合、引数:inIdxには以下をｾｯﾄして下さい。
    '   単価時間1:09:00 → inIdx(0) = 2
    '   単価時間2:18:00 → inIdx(1) = 3
    '   単価時間3:05:00 → inIdx(2) = 1
    '   単価時間4:  -   → inIdx(3) = 4
    '----------------------------------------------------------------
    
    '開始時間が単価時間1よりも早い
    If inFrTime < inarrTanTime(inIdx(0)) Then
        If Trim(inarrTanTime(inIdx(2))) = "" Then
            outIdx = inIdx(1)
        ElseIf Trim(inarrTanTime(inIdx(3))) = "" Then
            outIdx = inIdx(2)
        Else
            outIdx = inIdx(3)
        End If
        '終了時間を比較
        If inFrTime <= inToTime And inToTime < inarrTanTime(inIdx(0)) Then
            outEndTime = inToTime
        Else
            outEndTime = inarrTanTime(inIdx(0))
        End If
        cfKintaiCommon_GetKinmuH = True
        Exit Function
    End If
    
    '開始時間が単価時間1と単価時間2の間
    If inarrTanTime(inIdx(0)) <= inFrTime And inFrTime < inarrTanTime(inIdx(1)) Then
        outIdx = inIdx(0)
        '終了時間を比較
        If inarrTanTime(inIdx(0)) <= inFrTime And inFrTime <= inToTime And inToTime < inarrTanTime(inIdx(1)) Then
            outEndTime = inToTime
        Else
            outEndTime = inarrTanTime(inIdx(1))
        End If
        cfKintaiCommon_GetKinmuH = True
        Exit Function
    End If
    
    '開始時間が単価時間2と単価時間3の間
    If Trim(inarrTanTime(inIdx(2))) = "" Or (inarrTanTime(inIdx(1)) <= inFrTime And inFrTime < inarrTanTime(inIdx(2))) Then
        outIdx = inIdx(1)
        '終了時間を比較
        If (inarrTanTime(inIdx(1)) <= inFrTime And inFrTime <= inToTime And inToTime < inarrTanTime(inIdx(2))) Or _
           (Trim(inarrTanTime(inIdx(2))) = "" And (inFrTime <= inToTime Or (inToTime < inFrTime And inToTime < inarrTanTime(inIdx(0))))) Then
            outEndTime = inToTime
        Else
            If Trim(inarrTanTime(inIdx(2))) = "" Then
                outEndTime = inarrTanTime(inIdx(0))
            Else
                outEndTime = inarrTanTime(inIdx(2))
            End If
        End If
        cfKintaiCommon_GetKinmuH = True
        Exit Function
    End If
    
    '開始時間が単価時間3と単価時間4の間
    If Trim(inarrTanTime(inIdx(3))) = "" Or (inarrTanTime(inIdx(2)) <= inFrTime And inFrTime < inarrTanTime(inIdx(3))) Then
        outIdx = inIdx(2)
        '終了時間を比較
        If (inarrTanTime(inIdx(2)) <= inFrTime And inFrTime <= inToTime And inToTime < inarrTanTime(inIdx(3))) Or _
           (Trim(inarrTanTime(inIdx(3))) = "" And (inFrTime <= inToTime Or (inToTime < inFrTime And inToTime < inarrTanTime(inIdx(0))))) Then
            outEndTime = inToTime
        Else
            If Trim(inarrTanTime(inIdx(3))) = "" Then
                outEndTime = inarrTanTime(inIdx(0))
            Else
                outEndTime = inarrTanTime(inIdx(3))
            End If
        End If
        cfKintaiCommon_GetKinmuH = True
        Exit Function
    End If
    
    '開始時間が単価時間4よりも遅い
    If inarrTanTime(inIdx(3)) <= inFrTime Then
        outIdx = inIdx(3)
        If inToTime < inarrTanTime(inIdx(0)) Or inFrTime <= inToTime Then
            outEndTime = inToTime
        Else
            outEndTime = inarrTanTime(inIdx(0))
        End If
        cfKintaiCommon_GetKinmuH = True
        Exit Function
    End If
    
    cfKintaiCommon_GetKinmuH = False
	
End Function


Function cfKintaiCommon_RoundNumber(inKbn, inNumber)
'************************************************************************
'*  関数名		: cfKintaiCommon_RoundNumber 
'*  機能概要	: 端数処理
'*  引数		: inKbn    : 0:切上、1:切捨、2:四捨五入
'*				: inNumber : 対象値
'*  戻り値		: 端数処理結果
'*  備考		:
'*  更新履歴	: Rev 2011/12/15 food/common/ckintai.aspから移植 by 鈴木
'*              : Rev 15.11.12   №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
	Dim xNum
	
	select case inKbn
	case 0		'切上
		if Fix(ccur(inNumber)) = ccur(inNumber) Then
			xNum = inNumber
		Else
			if ccur(inNumber) > 0 then
				xNum = Fix(ccur(inNumber)) + 1
			else
				xNum = Fix(ccur(inNumber)) - 1
			end if
		End If	
	case 1		'切捨
		xNum = Fix(ccur(inNumber))
	case 2		'四捨五入
		xNum = cfRoundFormatNumber(ccur(inNumber),0)
	end select
	
	cfKintaiCommon_RoundNumber = xNum
	
End Function



Function cfKintaiCommon_ChkInTime(strStart, strOStart, strOEnd, outRestTime_Fr, outRestTime_To) 
'************************************************************************
'*  関数名		: cfKintaiCommon_ChkInTime()
'*  機能概要	: 時間の重複チェック
'*  引数		: strStart       : 出勤時間
'*				: strOStar       : 応援開始時間
'*				: strOEnd        : 応援終了時間
'*				: outRestTime_Fr : 休憩開始時間
'*				: outRestTime_To : 休憩終了時間
'*  戻り値		: True:成功,False:失敗
'*  備考		:
'*  更新履歴	: Rev 2011/12/15 food/common/ckintai.aspから移植 by 鈴木
'*              : Rev 15.11.12   №15_053 勤怠強制更新対応 by 佐藤
'*              : Rev 17.4.24  No.17_011 【タイムアウト・内部エラー改善②】パラメータチェックを追加 by 吉村
'************************************************************************
	Dim dateStart
	Dim dateOStart
	Dim dateOEnd
	Dim dateRStart
	Dim dateREnd
	
	cfKintaiCommon_ChkInTime = False
	
	'休憩時間が設定されていない場合
	if outRestTime_Fr = "" or outRestTime_To = "" then
		cfKintaiCommon_ChkInTime = true
		exit function
	end if
    
    '--------------------------------------------------
    ' パラメータチェック
    '--------------------------------------------------
    If Not IsDate("2000/01/01 " & strStart) Then
        Call csTbCommonErrorLog("cfKintaiCommon_ChkInTime(vbs_common.asp)", "strStart is wrong : [" & strStart & "]")
        Exit Function
    End If
    If Not IsDate("2000/01/01 " & strOStart) Then
        Call csTbCommonErrorLog("cfKintaiCommon_ChkInTime(vbs_common.asp)", "strOStart is wrong : [" & strOStart & "]")
        Exit Function
    End If
    If Not IsDate("2000/01/01 " & strOEnd) Then
        Call csTbCommonErrorLog("cfKintaiCommon_ChkInTime(vbs_common.asp)", "strOEnd is wrong : [" & strOEnd & "]")
        Exit Function
    End If
    
    
    '■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
    '引数(時間 ex) 09:00)をDate型に変換
    '■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
    
    '------------------------------------------------------------------------------
    '(出勤時間)
    dateStart = CDate(DatePart("yyyy", Now) & "/" & DatePart("m", Now) & "/" & DatePart("d", Now) & " " & strStart)
    
    '(応援開始時間)
    dateOStart = CDate(DatePart("yyyy", dateStart) & "/" & DatePart("m", dateStart) & "/" & DatePart("d", dateStart) & " " & strOStart)
    If strStart <= strOStart Then
    Else
        '日付を跨ぐ場合+1日
        dateOStart = DateAdd("d", 1, dateOStart)
    End If
    
    '(応援終了時間)
    dateOEnd = CDate(DatePart("yyyy", dateOStart) & "/" & DatePart("m", dateOStart) & "/" & DatePart("d", dateOStart) & " " & strOEnd)
    If strOStart <= strOEnd Then
    Else
        '日付を跨ぐ場合+1日
        dateOEnd = DateAdd("d", 1, dateOEnd)
    End If

    '(休憩開始時間)
    dateRStart = CDate(DatePart("yyyy", dateStart) & "/" & DatePart("m", dateStart) & "/" & DatePart("d", dateStart) & " " & outRestTime_Fr)
    If strStart <= outRestTime_Fr Then
    Else
        '日付を跨ぐ場合+1日
        dateRStart = DateAdd("d", 1, dateRStart)
    End If
        
    '(休憩終了時間)
    dateREnd = CDate(DatePart("yyyy", dateRStart) & "/" & DatePart("m", dateRStart) & "/" & DatePart("d", dateRStart) & " " & outRestTime_To)
    If outRestTime_Fr <= outRestTime_To Then
    Else
        '日付を跨ぐ場合+1日
        dateREnd = DateAdd("d", 1, dateREnd)
    End If
   
    '------------------------------------------------------------------------------
    '休憩終了時間 < 応援開始時間 or 応援終了時間 < 休憩開始時間
    '(休憩時間が時間範囲の対象外の時)
    If (dateREnd < dateOStart) Or (dateOEnd < dateRStart) Then
        '休憩時間をｾｯﾄしない
        outRestTime_Fr = ""
        outRestTime_To = ""
    Else
        '応援開始時間 > 休憩開始時間
        If dateOStart > dateRStart Then
            '休憩開始時間に応援開始時間をｾｯﾄ
            outRestTime_Fr = strOStart
        End If
        '応援終了時間 < 休憩終了時間
        If dateOEnd < dateREnd Then
            '休憩終了時間に応援終了時間をｾｯﾄ
            outRestTime_To = strOEnd
        End If
    End If

	cfKintaiCommon_ChkInTime = true
	
End Function


Function cfKintaiCommon_GetZangyo(strFr, strTo, strRstS1, strRstE1, strRstS2, strRstE2 _
                            , strRstS3, strRstE3, strStart, strEnd, KihonKinmu _
                            , intOenFlg, arrTankaTime)
'************************************************************************
'*  関数名		: cfKintaiCommon_GetZangyo
'*  機能概要	: 指定時間内の残業時間を取得
'*  引数		: strFr        : 開始時間
'*				: strTo        : 終了時間
'*				: strRstS1     : 休憩1開始時間
'*				: strRstE1     : 休憩1終了時間
'*				: strRstS2     : 休憩2開始時間
'*				: strRstE2     : 休憩2終了時間
'*				: strRstS3     : 休憩3開始時間
'*				: strRstE3     : 休憩3終了時間
'*				: strStart     : 出勤時間
'*				: strEnd       : 退勤時間
'*				: KihonKinmu   : 基本勤務時間
'*				: intOenFlg    : 1:応援時間の残業時間取得, 0:単価時間帯の残業時間取得
'*				: arrTankaTime : index0:単価1開始時間, index1:単価2開始時間, index2:単価3開始時間, index3:単価4開始時間
'*  戻り値		: 残業時間(エラー時は0を返す)
'*  備考		:
'*  更新履歴	: Rev 2011/12/15 food/common/ckintai.aspから移植 by 鈴木
'*              : Rev 15.11.12   №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
	Dim dateFr          '単価開始時間
	Dim dateTo          '単価終了時間
	Dim dateRst(5)      '休憩開始、終了時間(1～3)
	Dim dateStart       '労働開始時間
	Dim dateEnd         '労働終了時間
	Dim i               'ループカウンタ
	Dim RestTime        '休憩時間
	Dim WorkTime        '実働時間
	Dim wWorkTime		'単価開始時間より前の異なる単価時間の実働時間
	Dim WorkTime2		'単価開始時間が２つに分かれている時の早いほうの実働時間を格納
	Dim MinIdx			'単価時間１～４の最小時間が設定されたｲﾝﾃﾞｯｸｽを取得
	Dim LoopIdx			'ループカウンタ
	Dim LoopIdx2		'ループカウンタ2
	Dim wTankaTime(3)	'単価時間帯(0～3)
	Dim wDateStart		'日付切替時間(出勤時間の単価時間帯)
	Dim wRstSta(2)		'休憩開始時間(0～2)
	Dim wRstEnd(2)		'休憩終了時間(0～2)
	Dim dateFr2			'単価開始時間
	Dim dateTo2			'単価終了時間

'===Ex==============================================================================
'
'        St(18:00)   |                      |         En(09:00)
'   -----+-----------|----------------------|---------+--------
'           ①       |          ②          |       ①
'       WorkTime2    |      wWorkTime       |    WorkTime(Worktime2を含む)
'
'　上図のように日またぎになっている状態で単価時間が２つに分かれる時
'単価1の早いほうの実働時間をWorkTime2に、単価1以外の実働時間をwWorkTimeに
'単価1の実働時間をWorkTimeに格納する。
'
'===================================================================================


    cfKintaiCommon_GetZangyo = 0

'--対になっているデータの存在チェック--
    If (Trim(strFr) <> "" And Trim(strTo) = "") Or (Trim(strFr) = "" And Trim(strTo) <> "") Or (Trim(strFr) = "" And Trim(strTo) = "") Then Exit Function
    If (Trim(strRstS1) <> "" And Trim(strRstE1) = "") Or (Trim(strRstS1) = "" And Trim(strRstE1) <> "") Then Exit Function
    If (Trim(strRstS2) <> "" And Trim(strRstE2) = "") Or (Trim(strRstS2) = "" And Trim(strRstE2) <> "") Then Exit Function
    If (Trim(strRstS3) <> "" And Trim(strRstE3) = "") Or (Trim(strRstS3) = "" And Trim(strRstE3) <> "") Then Exit Function
    If (Trim(strStart) <> "" And Trim(strEnd) = "") Or (Trim(strStart) = "" And Trim(strEnd) <> "") Or (Trim(strStart) = "" And Trim(strEnd) = "") Then Exit Function

'--Date型へ変換--
    '■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
    '出勤時間の単価時間帯を取得
    '■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
    
    '---単価時間１～４の最小時間が設定されたｲﾝﾃﾞｯｸｽを取得
    MinIdx = 0
    For i = 1 To 3
        '単価時間設定が有り、且つ、前単価時間>単価時間
        If arrTankaTime(i) <> "" And arrTankaTime(i - 1) > arrTankaTime(i) Then
            MinIdx = i
            Exit For
        End If
    Next
    
    '---単価時間１～４を昇順に並び替える
    LoopIdx = MinIdx
    LoopIdx2 = 0
    For i = 0 To 3
		if arrTankaTime(LoopIdx) <> "" then
			wTankaTime(LoopIdx2) = arrTankaTime(LoopIdx)
			LoopIdx2 = LoopIdx2 + 1
		end if
        'ｶｳﾝﾀUp
        If LoopIdx = 3 Then
            LoopIdx = 0
        Else
            LoopIdx = LoopIdx + 1
        End If
    Next
    
    '---出勤時間の単価時間帯を取得
    For i = 0 To 2
        If wTankaTime(i) <= strStart And strStart < wTankaTime(i + 1) Then
            wDateStart = wTankaTime(i)
            Exit For
        End If
    Next
    If wDateStart = "" Then
        wDateStart = wTankaTime(LoopIdx2 - 1)
    End If
    
    '■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
    '引数(時間 ex) 09:00)をDate型に変換
    '■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
    
    '------------------------------------------------------------------------------
    '(出勤時間)
    dateStart = CDate(DatePart("yyyy", Now) & "/" & DatePart("m", Now) & "/" & DatePart("d", Now) & " " & strStart)
    If wDateStart <= strStart And strStart < "24:00" Then
    Else
        '日付を跨ぐ場合+1日
        dateStart = DateAdd("d", 1, dateStart)
    End If
    
    '(退勤時間)
    dateEnd = CDate(DatePart("yyyy", dateStart) & "/" & DatePart("m", dateStart) & "/" & DatePart("d", dateStart) & " " & strEnd)
    If strStart <= strEnd Then
    Else
        '日付を跨ぐ場合+1日
        dateEnd = DateAdd("d", 1, dateEnd)
    End If
    
    '------------------------------------------------------------------------------
    '休憩
    wRstSta(0) = strRstS1
    wRstEnd(0) = strRstE1
    wRstSta(1) = strRstS2
    wRstEnd(1) = strRstE2
    wRstSta(2) = strRstS3
    wRstEnd(2) = strRstE3
    For i = 0 To 2
        If wRstSta(i) <> "" Then
            '(休憩開始時間)
            dateRst(2 * i) = CDate(DatePart("yyyy", dateStart) & "/" & DatePart("m", dateStart) & "/" & DatePart("d", dateStart) & " " & wRstSta(i))
            If strStart <= wRstSta(i) And wRstSta(i) < "24:00" Then
            Else
                '日付を跨ぐ場合+1日
                dateRst(2 * i) = DateAdd("d", 1, dateRst(2 * i))
            End If
            '(休憩終了時間)
            dateRst(2 * i + 1) = CDate(DatePart("yyyy", dateRst(2 * i)) & "/" & DatePart("m", dateRst(2 * i)) & "/" & DatePart("d", dateRst(2 * i)) & " " & wRstEnd(i))
            If wRstSta(i) <= wRstEnd(i) Then
            Else
                '日付を跨ぐ場合+1日
                dateRst(2 * i + 1) = DateAdd("d", 1, dateRst(2 * i + 1))
            End If
        End If
    Next
    
    '------------------------------------------------------------------------------
    If intOenFlg = 0 Then
        '単価時間帯の残業時間を取得する場合
        '(単価開始時間)
        dateFr = CDate(DatePart("yyyy", Now) & "/" & DatePart("m", Now) & "/" & DatePart("d", Now) & " " & strFr)
        If wDateStart <= strFr And strFr < "24:00" Then
        Else
            '日付を跨ぐ場合+1日
            dateFr = DateAdd("d", 1, dateFr)
        End If
        '(単価終了時間)
        dateTo = CDate(DatePart("yyyy", dateFr) & "/" & DatePart("m", dateFr) & "/" & DatePart("d", dateFr) & " " & strTo)
        If strFr <= strTo Then
        Else
            '日付を跨ぐ場合+1日
            dateTo = DateAdd("d", 1, dateTo)
        End If
    Else
        '応援時間の残業時間を取得する場合
        '(応援開始時間)
        dateFr = CDate(DatePart("yyyy", dateStart) & "/" & DatePart("m", dateStart) & "/" & DatePart("d", dateStart) & " " & strFr)
        If strStart <= strFr And strFr < "24:00" Then
        Else
            '日付を跨ぐ場合+1日
            dateFr = DateAdd("d", 1, dateFr)
        End If
        '(応援終了時間)
        dateTo = CDate(DatePart("yyyy", dateFr) & "/" & DatePart("m", dateFr) & "/" & DatePart("d", dateFr) & " " & strTo)
        If strFr <= strTo Then
        Else
            '日付を跨ぐ場合+1日
            dateTo = DateAdd("d", 1, dateTo)
        End If
    End If
    '日跨ぎ用
    dateFr2 = DateAdd("d", 1, dateFr)
    dateTo2 = DateAdd("d", 1, dateTo)
    '------------------------------------------------------------------------------
    
    '■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■


'--残業時間取得--
    '単価時間が勤務時間外
    If ((dateFr < dateStart And dateTo <= dateStart) Or (dateEnd <= dateFr And dateEnd < dateTo)) Or _
       Format(dateStart, "yyyymmdd") < Format(dateEnd, "yyyymmdd") And ((dateFr < dateStart And dateTo <= dateStart) And (dateEnd <= dateFr2 And dateEnd < dateTo2)) Then
        Exit Function
    End If
	
    wWorkTime = 0
    WorkTime = 0
    WorkTime2 = 0
    
'--単価の時間帯が２つに分かれている(上図参照)
    If dateFr <= dateStart And dateStart <= dateTo And _
       dateFr2 <= dateEnd And dateEnd <= dateTo2 Then
       
        '休憩時間取得
        RestTime = 0
        For i = 0 To 2
            RestTime = RestTime + cfKintaiCommon_GetRestTime(dateStart, dateTo, dateRst(i * 2), dateRst((i * 2) + 1))
        Next
        '実働時間取得
        WorkTime = WorkTime + ((CCur(dateTo - dateStart) * 24 * 60) \ 60) + (((CCur(dateTo - dateStart) * 24 * 60) Mod 60) / 60) - RestTime
        WorkTime2 = WorkTime

        '休憩時間取得
        RestTime = 0
        For i = 0 To 2
            RestTime = RestTime + cfKintaiCommon_GetRestTime(dateTo, dateFr2, dateRst(i * 2), dateRst((i * 2) + 1))
        Next
        '実働時間取得
        wWorkTime = wWorkTime + ((CCur(dateFr2 - dateTo) * 24 * 60) \ 60) + (((CCur(dateFr2 - dateTo) * 24 * 60) Mod 60) / 60) - RestTime

        '休憩時間取得
        RestTime = 0
        For i = 0 To 2
            RestTime = RestTime + cfKintaiCommon_GetRestTime(dateFr2, dateEnd, dateRst(i * 2), dateRst((i * 2) + 1))
        Next
        '実働時間取得
        WorkTime = WorkTime + ((CCur(dateEnd - dateFr2) * 24 * 60) \ 60) + (((CCur(dateEnd - dateFr2) * 24 * 60) Mod 60) / 60) - RestTime

    Else
'--単価時間が労働開始時間を含む
        If dateFr <= dateStart And dateStart < dateTo Then
            If dateTo <= dateEnd Then
            
                '休憩時間取得
                RestTime = 0
                For i = 0 To 2
                    RestTime = RestTime + cfKintaiCommon_GetRestTime(dateStart, dateTo, dateRst(i * 2), dateRst((i * 2) + 1))
                Next
                '実働時間取得
                WorkTime = WorkTime + ((CCur(dateTo - dateStart) * 24 * 60) \ 60) + (((CCur(dateTo - dateStart) * 24 * 60) Mod 60) / 60) - RestTime
                
            Else
            
                '休憩時間取得
                RestTime = 0
                For i = 0 To 2
                    RestTime = RestTime + cfKintaiCommon_GetRestTime(dateStart, dateEnd, dateRst(i * 2), dateRst((i * 2) + 1))
                Next
                '実働時間取得
                WorkTime = WorkTime + ((CCur(dateEnd - dateStart) * 24 * 60) \ 60) + (((CCur(dateEnd - dateStart) * 24 * 60) Mod 60) / 60) - RestTime
                
            End If
        Else
        
            '休憩時間取得
            RestTime = 0
            For i = 0 To 2
                RestTime = RestTime + cfKintaiCommon_GetRestTime(dateStart, dateFr, dateRst(i * 2), dateRst((i * 2) + 1))
            Next
            '実働時間取得
            wWorkTime = wWorkTime + ((CCur(dateFr - dateStart) * 24 * 60) \ 60) + (((CCur(dateFr - dateStart) * 24 * 60) Mod 60) / 60) - RestTime
        
'--単価時間が労働終了時間を含む
            If dateEnd < dateTo Then
            
                '休憩時間取得
                RestTime = 0
                For i = 0 To 2
                    RestTime = RestTime + cfKintaiCommon_GetRestTime(dateFr, dateEnd, dateRst(i * 2), dateRst((i * 2) + 1))
                Next
                '実働時間取得
                WorkTime = WorkTime + ((CCur(dateEnd - dateFr) * 24 * 60) \ 60) + (((CCur(dateEnd - dateFr) * 24 * 60) Mod 60) / 60) - RestTime
                
            Else
            
                '休憩時間取得
                RestTime = 0
                For i = 0 To 2
                    RestTime = RestTime + cfKintaiCommon_GetRestTime(dateFr, dateTo, dateRst(i * 2), dateRst((i * 2) + 1))
                Next
                '実働時間取得
                WorkTime = WorkTime + ((CCur(dateTo - dateFr) * 24 * 60) \ 60) + (((CCur(dateTo - dateFr) * 24 * 60) Mod 60) / 60) - RestTime
    
            End If
        End If
    
    End If

    '//////////////////////////////////////////////////////////////////////////////

    '実働時間と基本勤務時間の比較
    If CStr(KihonKinmu) <> "" Then
		Dim xcurKihonKinmu
		xcurKihonKinmu = CCur(KihonKinmu)
		If xcurKihonKinmu < WorkTime + wWorkTime Then
			If dateFr <= dateStart And dateStart <= dateTo And _
					dateFr2 <= dateEnd And dateEnd <= dateTo2 Then     '単価の時間帯が２つに分かれている
		        If xcurKihonKinmu < WorkTime2 Then
		            cfKintaiCommon_GetZangyo = WorkTime - xcurKihonKinmu
		        ElseIf WorkTime2 <= xcurKihonKinmu And xcurKihonKinmu <= WorkTime2 + wWorkTime Then
		            cfKintaiCommon_GetZangyo = WorkTime - WorkTime2
		        ElseIf WorkTime2 + wWorkTime < xcurKihonKinmu And xcurKihonKinmu <= wWorkTime + WorkTime Then
		            cfKintaiCommon_GetZangyo = WorkTime + wWorkTime - xcurKihonKinmu
		        End If
		    Else
		        If wWorkTime >= xcurKihonKinmu Then
		            cfKintaiCommon_GetZangyo = WorkTime
		        ElseIf xcurKihonKinmu <= wWorkTime + WorkTime Then
		            cfKintaiCommon_GetZangyo = WorkTime + wWorkTime - xcurKihonKinmu
		        End If
		    End If
		End If
    End If
	
End Function


Function cfKintaiCommon_GetJinkenhi( _
		inarrTime_ST() _
		, inarrTime() _
		, inarrTanka() _
		, inarrTanTime() _
		, inKihonKinmu _
		, inMarume _
		, inKinHasu _
		, ByRef outJinkenhi _
		, ByRef outZangyo _
		, ByRef outarrWorkTime())
'************************************************************************
'*  関数名		: cfKintaiCommon_GetJinkenhi
'*  機能概要	: 人件費取得
'*  引数		: inarrTime_ST     : index0:出勤時間
'*				:                  : index1:退勤時間    
'*				: inarrTime        : index0:応援開始時間
'*				:                  : index1:応援終了時間               
'*				:                  : index2:休憩開始時間1
'*				:                  : index3:休憩終了時間1
'*				:                  : index4:休憩開始時間2
'*				:                  : index5:休憩終了時間2
'*				:                  : index6:休憩開始時間3
'*				:                  : index7:休憩終了時間3
'*				: inarrTanka       : index0:単価1
'*				:                  : index1:単価2
'*				:                  : index2:単価3
'*				:                  : index3:単価4
'*				:                  : index4:残業単価(Up分)
'*				: inarrTanTime     : index0:単価1開始時間
'*				:                  : index1:単価2開始時間
'*				:                  : index2:単価3開始時間
'*				:                  : index3:単価4開始時間
'*				: inKihonKinmu     : 基本勤務時間
'*				: inMarume         : 人件費まるめ区分
'*				: inKinHasu        : 金額端数処理(0:切上、1:切捨、2:四捨五入)
'*				: -----------------(戻値)------------------
'*				: outJinkenhi      : 人件費
'*				: outZangyo        : 残業
'*				: outarrWorkTime   : index0:単価1勤務時間
'*				:                  : index1:単価2勤務時間
'*				:                  : index2:単価3勤務時間
'*				:                  : index3:単価4勤務時間
'*  戻り値		: True:成功, False:失敗
'*  備考		:
'*  更新履歴	: Rev 2011/12/15 food/common/ckintai.aspから移植 by 鈴木
'*              : Rev 15.11.12   №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
	Dim StartTime
	Dim EndTime
	Dim wIndex					'時間帯を調べる
	Dim i						'Index
	Dim j						'Index
	Dim idx
	Dim TankaIdx(3)				'単価開始時間を昇順に並べた場合の順序
	Dim Jitudo					'実働時間
	Dim dateFr					
	Dim dateTo					
	Dim xRestTime(4)			'単価時間帯毎の休憩時間
	Dim xTime(7)

On Error GoTo 0
       
    cfKintaiCommon_GetJinkenhi = False
	
	'--------------------------------------------------
	' 変数の初期化
	'--------------------------------------------------
    wIndex = 0
    For i = 0 to 4
		xRestTime(i) = 0
		outarrWorkTime(i) = 0
    Next
    For i = 0 to 7
		xTime(i) = inarrTime(i)
    Next
    outJinkenhi = 0
    outZangyo   = 0
    
    '単価開始時間を昇順に並べた場合の順序を取得する
    idx = 0
    For i = 3 To 0 Step -1
        For j = 3 To 0 Step -1
            If i <> j And ((inarrTanTime(i) > inarrTanTime(j) And inarrTanTime(j) <> "") Or (Trim(inarrTanTime(i)) = "" And Trim(inarrTanTime(j)) <> "") Or (Trim(inarrTanTime(i)) = "" And Trim(inarrTanTime(j)) = "" And i > j)) Then
                idx = idx + 1
            End If
        Next
        TankaIdx(idx) = i
        idx = 0
    Next
    
    '応援時間内の休憩時間の設定
    For i = 1 to 3
		if cfKintaiCommon_ChkInTime(inarrTime_ST(0),inarrTime(0),inarrTime(1),xTime(2 * i),xTime(2 * i + 1)) = false then
			exit Function
		end if
    Next

    
    '勤務時間の取得
    If (Trim(inarrTanTime(TankaIdx(0))) = "") Or (Trim(inarrTanTime(TankaIdx(1))) = "") Then
		'単価1,2開始時間のデータがなければ単価は単価1
        If inarrTime(0) <= inarrTime(1) Then
			dateFr = cdate(DatePart("yyyy",now) & "/" & DatePart("m",now) & "/" & DatePart("d",now) & " " & inarrTime(0))
			dateTo = cdate(DatePart("yyyy",now) & "/" & DatePart("m",now) & "/" & DatePart("d",now) & " " & inarrTime(1))
        Else
			'日をまたいだ時
			dateFr = cdate(DatePart("yyyy",now) & "/" & DatePart("m",now) & "/" & DatePart("d",now) & " " & inarrTime(0))
			dateFr = dateadd("d",-1,dateFr)
			dateTo = cdate(DatePart("yyyy",now) & "/" & DatePart("m",now) & "/" & DatePart("d",now) & " " & inarrTime(1))
        End If
        outarrWorkTime(TankaIdx(0)) = outarrWorkTime(TankaIdx(0)) _
                    + ((CCur(dateTo - dateFr) * 1440) \ 60) _
                    + (((CCur(dateTo - dateFr) * 1440) Mod 60) / 60)
        '四捨五入
        If outarrWorkTime(TankaIdx(0)) <> 0 Then
			outarrWorkTime(TankaIdx(0)) = cfKintaiCommon_RoundNumber(2,outarrWorkTime(TankaIdx(0)) * 10000) / 10000
        End If
    Else
        StartTime = inarrTime(0)
        EndTime = ""
        Do Until inarrTime(1) = EndTime
            If cfKintaiCommon_GetKinmuH(TankaIdx, inarrTanTime, StartTime, inarrTime(1), EndTime, wIndex) = True Then
                If StartTime <= EndTime Then
					dateFr = cdate(DatePart("yyyy",now) & "/" & DatePart("m",now) & "/" & DatePart("d",now) & " " & StartTime)
					dateTo = cdate(DatePart("yyyy",now) & "/" & DatePart("m",now) & "/" & DatePart("d",now) & " " & EndTime)
				Else
					'日をまたいだ時
					dateFr = cdate(DatePart("yyyy",now) & "/" & DatePart("m",now) & "/" & DatePart("d",now) & " " & StartTime)
					dateFr = dateadd("d",-1,dateFr)
					dateTo = cdate(DatePart("yyyy",now) & "/" & DatePart("m",now) & "/" & DatePart("d",now) & " " & EndTime)					
                End If
                outarrWorkTime(wIndex) = outarrWorkTime(wIndex) _
                                 + ((CCur(dateTo - dateFr) * 1440) \ 60) _
                                 + (((CCur(dateTo - dateFr) * 1440) Mod 60) / 60)
                StartTime = EndTime
                '四捨五入
                If outarrWorkTime(wIndex) <> 0 Then
   					outarrWorkTime(wIndex) = cfKintaiCommon_RoundNumber(2,outarrWorkTime(wIndex) * 10000) / 10000
                End If
            Else
                Exit Function
            End If
        Loop
    End If
   
    '休憩時間の取得
    wIndex = 0
    i = 2
    j = 3
    For i = 2 To 6 Step 2
		
		If Trim(xTime(i)) <> "" And Trim(xTime(i + 1)) <> "" Then
		
			If (Trim(inarrTanTime(TankaIdx(0))) = "") Or (Trim(inarrTanTime(TankaIdx(1))) = "") Then
				'単価1,2開始時間のデータがなければ単価は単価1
			    If xTime(i) <= xTime(j) Then
					dateFr = cdate(DatePart("yyyy",now) & "/" & DatePart("m",now) & "/" & DatePart("d",now) & " " & xTime(i))
					dateTo = cdate(DatePart("yyyy",now) & "/" & DatePart("m",now) & "/" & DatePart("d",now) & " " & xTime(j))
				Else
					'日をまたいだ時
					dateFr = cdate(DatePart("yyyy",now) & "/" & DatePart("m",now) & "/" & DatePart("d",now) & " " & xTime(i))
					dateFr = dateadd("d",-1,dateFr)
					dateTo = cdate(DatePart("yyyy",now) & "/" & DatePart("m",now) & "/" & DatePart("d",now) & " " & xTime(j))
				End If
			    xRestTime(0) = xRestTime(0) _
			                + ((CCur(dateTo - dateFr) * 1440) \ 60) _
			                + (((CCur(dateTo - dateFr) * 1440) Mod 60) / 60)	
			    '四捨五入
			    If xRestTime(0) <> 0 Then
					xRestTime(0) = cfKintaiCommon_RoundNumber(2,xRestTime(0) * 10000) / 10000
			    End If
			Else
			    StartTime = xTime(i)
			    EndTime = ""
			    Do Until xTime(j) = EndTime
			        If cfKintaiCommon_GetKinmuH(TankaIdx, inarrTanTime, StartTime, xTime(j), EndTime, wIndex) = True Then
			            If StartTime <= EndTime Then
							dateFr = cdate(DatePart("yyyy",now) & "/" & DatePart("m",now) & "/" & DatePart("d",now) & " " & StartTime)
							dateTo = cdate(DatePart("yyyy",now) & "/" & DatePart("m",now) & "/" & DatePart("d",now) & " " & EndTime)
			            Else
			            	'日をまたいだ時
							dateFr = cdate(DatePart("yyyy",now) & "/" & DatePart("m",now) & "/" & DatePart("d",now) & " " & StartTime)
							dateFr = dateadd("d",-1,dateFr)
							dateTo = cdate(DatePart("yyyy",now) & "/" & DatePart("m",now) & "/" & DatePart("d",now) & " " & EndTime)
			            End If
			            xRestTime(wIndex) = xRestTime(wIndex) _
						                 + ((CCur(dateTo - dateFr) * 1440) \ 60) _
						                 + (((CCur(dateTo - dateFr) * 1440) Mod 60) / 60)
			            StartTime = EndTime
			            '四捨五入
			            If xRestTime(wIndex) <> 0 Then
							xRestTime(wIndex) = cfKintaiCommon_RoundNumber(2,xRestTime(wIndex) * 10000) / 10000
			            End If
			        Else
			            Exit Function
			        End If
			    Loop
			End If
			
        End If   
        j = j + 2
    Next
    
    '単価時間帯毎の実労働時間ｾｯﾄ
    For i = 0 To 4
		If outarrWorkTime(i) - xRestTime(i) >= 0 Then
			outarrWorkTime(i) = outarrWorkTime(i) - xRestTime(i)
		End If
	Next
	
	'実働時間ｾｯﾄ
    Jitudo = outarrWorkTime(0) + outarrWorkTime(1) + outarrWorkTime(2) + outarrWorkTime(3) + outarrWorkTime(4) 
        
    '人件費の取得
    For i = 0 To 3
        If Trim(inarrTanTime(TankaIdx(i))) = "" Then
            If i = 0 Then
                outJinkenhi = inarrTanka(i) * (outarrWorkTime(i))
            End If
            Exit For
        Else
            outJinkenhi = outJinkenhi + inarrTanka(i) * (outarrWorkTime(i))
        End If
    Next
    
    '残業時間取得
    outZangyo = cfKintaiCommon_GetZangyo(inarrTime(0),inarrTime(1), _
			inarrTime(2),inarrTime(3),inarrTime(4),inarrTime(5),inarrTime(6),inarrTime(7), _
			inarrTime_ST(0),inarrTime_ST(1),inKihonKinmu,1,inarrTanTime)
    
    If outZangyo <> 0 Then
        outZangyo = cfKintaiCommon_RoundNumber(2,outZangyo * 10000) / 10000
    End If

    outJinkenhi = outJinkenhi + (inarrTanka(4) * outZangyo)

    '人件費まるめ処理
    If CStr(inMarume) = "0" Then
		outJinkenhi = cfKintaiCommon_RoundNumber(CInt(inKinHasu), outJinkenhi)
    End If
	
	'正常終了
    cfKintaiCommon_GetJinkenhi = True

End Function



Sub cfKintaiCommon_ChangeTime(apstrTimeRecTime, apstrInputTime, ByRef apUpdFlg1, ByRef apUpdFlg2)
'************************************************************************
'*  関数名		: cfKintaiCommon_ChangeTime
'*  機能概要　	: 打刻丸め時間と入力時間のデータチェック
'*  引数		: apstrTimeRecTime : 打刻時間
'*				: apstrInputTime   : 入力時間
'*				: apUpdFlg1        : (OUT)打刻(まるめ)と入力時間が異なる場合=1を返す
'*				: apUpdFlg2        : (OUT)入力時間があるが打刻が無い場合=1を返す
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴	: Rev 2011/12/15 food/common/ckintai.aspから移植 by 鈴木
'************************************************************************
	
	if apUpdFlg1 = 0 then
		if apstrTimeRecTime <> "" and apstrTimeRecTime <> apstrInputTime then
			apUpdFlg1 = 1
		end if
	end if
	
	if apUpdFlg2 = 0 then
		if apstrTimeRecTime = "" and apstrInputTime <> "" then
			apUpdFlg2 = 1
		end if
	end if
    
End Sub


Function cfKintaiCommon_RoundTime(apstrTime, apstrRnd, apintFlg)
'************************************************************************
'*  関数名		: cfKintaiCommon_RoundTime
'*  機能概要	: 時間丸め処理
'*  引数		: apstrTime : 丸める時間(hh:mm)
'*				: apstrRnd  : 丸め単位
'*				: apintFlg  : 丸め方向(0:切上, 1:切捨)
'*  戻り値		: 丸めた時間(hh:mm)
'*  備考		: 
'*  更新履歴	: Rev 2011/12/15 food/common/ckintai.aspから移植 by 鈴木
'*              : Rev 15.11.12   №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
	Dim xHour
	Dim xMin
	Dim xIdx
	Dim xCounter
	Dim xTemp
	Dim xStartTemp

    cfKintaiCommon_RoundTime = ""
	
    apstrTime = Trim(apstrTime)
    If Left(apstrTime, 1) = ":" Then
        apstrTime = "0" & apstrTime
    End If
    If Right(apstrTime, 1) = ":" Then
        apstrTime = apstrTime & "0"
    End If
    
    xIdx = InStr(1, apstrTime, ":")
    If xIdx <> 0 Then
        apstrTime = Left(apstrTime, xIdx - 1) & ":" & Right(apstrTime, Len(apstrTime) - xIdx)
    Else
        Select Case Len(apstrTime)
        Case 0
        '入力無の場合は丸めない
            cfKintaiCommon_RoundTime = ""
            Exit Function
        Case 1, 2
            apstrTime = apstrTime & ":00"
        Case 3
            apstrTime = "0" & Left(apstrTime, 1) & ":" & Right(apstrTime, 2)
        Case 4
            apstrTime = Left(apstrTime, 2) & ":" & Right(apstrTime, 2)
        Case else
            cfKintaiCommon_RoundTime = ""
            Exit Function
        End Select
    End If
    
    xTemp = Format(apstrTime, "hh:nn")
    xHour = CInt(Left(xTemp, 2))
    xMin = CInt(Right(xTemp, 2))

    '丸め
    For xIdx = 0 To (60 / apstrRnd) - 1
        If xMin > xIdx * apstrRnd And xMin < xIdx * apstrRnd + apstrRnd Then
            If apintFlg = 0 Then
                xMin = xIdx * apstrRnd + apstrRnd
            Else
                xMin = xIdx * apstrRnd
            End If
            Exit For
        End If
    Next
    If xMin >= 60 Then
        xMin = 0
        xHour = xHour + 1
        If xHour >= 24 Then
            xHour = xHour - 24
        End If
    End If
    
    cfKintaiCommon_RoundTime = Right("00" & xHour, 2) & ":" & Right("00" & xMin, 2)    '戻り値セット
    
End Function

Function cfKintaiCommon_GetTimes(inTime_Fr,inTime_To)
'************************************************************************
'*  関数名		: cfKintaiCommon_GetTimes
'*  機能概要	: 時間数を取得
'*  引数		: inTime_Fr:開始時間,inTime_To:終了時間
'*  戻り値		: 時間数
'*  備考		: inTime_Fr < inTime_Toとする
'*  更新履歴	: Rev 2011/12/15 food/common/ckintai.aspから移植 by 鈴木
'************************************************************************
	Dim xTimes 
	Dim xTime_Fr
	Dim xTime_To

	xTimes = 0
	'分に換算
	xTime_Fr = CLng(mid(inTime_Fr,1,2)) * 60 + CLng(mid(inTime_Fr,4,2))
	xTime_To = CLng(mid(inTime_To,1,2)) * 60 + CLng(mid(inTime_To,4,2))
	
	xTimes = (xTime_To - xTime_Fr) / 60
	'少数第5位を四捨五入
	xTimes = cfKintaiCommon_RoundNumber(2,xTimes * 10000) / 10000
	
	cfKintaiCommon_GetTimes = xTimes
	
End Function

Function cfKintaiCommon_GetHayade(inTimeKaisi, inTimeSyuryo, inTimeSKaisi, inTimeSyukin, xDateChangeTime)
'************************************************************************
'*  関数名		: cfKintaiCommon_GetHayade 
'*  機能概要	: 早出時間取得
'*  引数		: inTimeKaisi     : 基本開始時間
'*				: inTimeSyuryo    : 基本終了時間
'*				: inTimeSKaisi    : シフト開始時間
'*				: inTimeSyukin    : 出勤時間
'*				: xDateChangeTime : 日付切替時刻
'*  戻り値		: 早出時間
'*  備考		:
'*  更新履歴	: Rev 2011/12/15 gbf050/update.aspから移植 by 鈴木
'************************************************************************
	Dim xHayadeTimes 
	Dim xKaisi

	xHayadeTimes = 0
	
	'開始時間ｾｯﾄ
	if IsNull(inTimeSKaisi) = True or inTimeSKaisi = "" then
		'基本勤務時間が24ｈの場合、早出を計算しない
		if inTimeKaisi = inTimeSyuryo then
			cfKintaiCommon_GetHayade = xHayadeTimes
			exit function
		end if
		xKaisi = inTimeKaisi
	else
		'シフト開始時間ｾｯﾄ
		xKaisi = inTimeSKaisi
	end if
	
	if inTimeSyukin = "" or xKaisi = "" then
		cfKintaiCommon_GetHayade = xHayadeTimes
		exit function
	end if
	
	'日付切替時刻 < 開始時間
	if xDateChangeTime < xKaisi then	
		if xDateChangeTime <= inTimeSyukin and inTimeSyukin < xKaisi then
			xHayadeTimes = cfKintaiCommon_GetTimes(inTimeSyukin,xKaisi)
		end if		
	'日付切替時刻 > 開始時間
	elseif xDateChangeTime > xKaisi then
		
		if xDateChangeTime <= inTimeSyukin then
			xHayadeTimes = cfKintaiCommon_GetTimes(inTimeSyukin,"24:00")
			xHayadeTimes = xHayadeTimes + cfKintaiCommon_GetTimes("00:00",xKaisi)
		elseif inTimeSyukin < xKaisi then
			xHayadeTimes = cfKintaiCommon_GetTimes(inTimeSyukin,xKaisi)
		end if
		
	end if
	
	cfKintaiCommon_GetHayade = xHayadeTimes
	
End Function



Function cfKintaiCommon_RegistTankaSettingWork(xSessionId, xCreateDate, xKigyoCd, xTenpoCd, xYMDFrom, xYMDTo, xDBFlag)
'************************************************************************
'*  関数名		: cfKintaiCommon_RegistTankaSettingWork 
'*  機能概要	: WM_単価時間設定にデータ登録を行う
'*  引数		: xSessionId  : セッションID
'*				: xCreateDate : 作成日時
'*				: xKigyoCd    : 企業CD
'*				: xTenpoCd    : 店舗CD(指定無しの場合空文字、複数指定時はカンマ区切り)
'*				: xYMDFrom    : 年月日From
'*				: xYMDTo      : 年月日To
'*				: xDBFlag     : DB接続ﾌﾗｸﾞ
'*  戻り値		: True:成功、False:失敗
'*  備考		: 
'*  更新履歴	: Rev 2011/12/15 新規作成 by 鈴木
'*              : Rev 15.11.12   №15_053 勤怠強制更新対応 by 佐藤
'*              :                特殊設定(SP1～3)が年跨ぎだった場合の不具合対応 by 土井
'************************************************************************
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
	Dim xTankaRirekiFlag	'履歴を加味する必要があるかどうか
	Dim xTankaFCFlag		'FC設定を加味する必要があるかどうか
	Dim xResultCode

	cfKintaiCommon_RegistTankaSettingWork = False
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If xDBFlag = True Then
		If cfConnectDatabase = False Then
			Exit Function
		End If
	End If
	
	
	'--------------------------------------------------
	' 履歴加味の必要性を判断 ⇒ 履歴管理対象が無ければ加味する必要なし
	'--------------------------------------------------
	xTankaRirekiFlag = False
	xSql = ""
	xSql = xSql & "SELECT TOP 1 M_店舗.企業CD"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_企業修正"
	xSql = xSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正 M_企業修正FC"
	xSql = xSql & "    ON M_店舗.FCｵｰﾅｰ企業CD = M_企業修正FC.企業CD"
	xSql = xSql & "   AND M_企業修正FC.FC店舗設定 = 1"
	xSql = xSql & " WHERE M_店舗.企業CD = " & xKigyoCd
	xSql = xSql & "   AND IsNull(M_企業修正FC.単価時間適用日付使用ﾌﾗｸﾞ, M_企業修正.単価時間適用日付使用ﾌﾗｸﾞ) = 1"
	If CStr(xTenpoCd) <> "" Then
		xSql = xSql & "   AND M_店舗.店舗CD IN (" & xTenpoCd & ")"
	End If


    'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xTempCnt, xTempTbl, "cfKintaiCommon_RegistTankaSettingWork(vbs_common.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
        xTankaRirekiFlag = True
    Case SQL_DATA_NONE
    Case Else
        If xDBFlag = True Then
            Call cfCloseDatabase
        End If

        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apblnRetryPossible_tb = True
        Else
            apblnRetryPossible_tb = False
        End If
        Exit Function
    End Select	
	
	'--------------------------------------------------
	' FC設定加味の必要性を判断 ⇒ FC店舗設定がたっている店舗が無ければ加味する必要なし
	'--------------------------------------------------
	xTankaFCFlag = False
	xSql = ""
	xSql = xSql & "SELECT TOP 1 M_店舗.企業CD"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_企業修正"
	xSql = xSql & "    ON M_店舗.FCｵｰﾅｰ企業CD = M_企業修正.企業CD"
	xSql = xSql & "   AND M_企業修正.FC店舗設定 = 1"
	xSql = xSql & " WHERE M_店舗.企業CD = " & xKigyoCd
	If CStr(xTenpoCd) <> "" Then
		xSql = xSql & "   AND M_店舗.店舗CD IN (" & xTenpoCd & ")"
	End If

	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xTempCnt, xTempTbl, "cfKintaiCommon_RegistTankaSettingWork(vbs_common.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
        xTankaFCFlag = True
    Case SQL_DATA_NONE
    Case Else
        If xDBFlag = True Then
            Call cfCloseDatabase
        End If

        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apblnRetryPossible_tb = True
        Else
            apblnRetryPossible_tb = False
        End If
        Exit Function
    End Select		
	
	'--------------------------------------------------
	' ワーク削除
	'--------------------------------------------------
	'WM_単価時間設定
	xSql = ""
	xSql = xSql & "DELETE "
	xSql = xSql & "  FROM WM_単価時間設定"
	xSql = xSql & " WHERE SESSIONID =  '" & xSessionId & "'"
	xSql = xSql & "   AND 作成日時 = '" & xCreateDate & "'"

	'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, Nothing, xTempCnt, "cfKintaiCommon_RegistTankaSettingWork(vbs_common.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
		If xDBFlag = True Then
			Call cfCloseDatabase
		End If

        If cfSystemRetryPossible(xResultCode) Then
            apblnRetryPossible_tb = True
        Else
            apblnRetryPossible_tb = False
        End If
        Exit Function
    End Select	


	'WM_単価時間設定SUB
	xSql = ""
	xSql = xSql & "DELETE "
	xSql = xSql & "  FROM WM_単価時間設定SUB"
	xSql = xSql & " WHERE SESSIONID =  '" & xSessionId & "'"
	xSql = xSql & "   AND 作成日時 = '" & xCreateDate & "'"

	'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, Nothing, xTempCnt, "cfKintaiCommon_RegistTankaSettingWork(vbs_common.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
		If xDBFlag = True Then
			Call cfCloseDatabase
		End If

        If cfSystemRetryPossible(xResultCode) Then
            apblnRetryPossible_tb = True
        Else
            apblnRetryPossible_tb = False
        End If
        Exit Function
    End Select	
	
	'--------------------------------------------------
	' WM_単価時間設定SUBにワークデータ登録
	'   履歴考慮・日付考慮（土日、祝祭日、SP） ※設定のみ取得
	'--------------------------------------------------
	xSql = ""
	xSql = xSql & "INSERT INTO WM_単価時間設定SUB"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 業態CD"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 年月日"
	xSql = xSql & "     , 適用区分"
	xSql = xSql & "     , 単価1開始時間, 単価1UP設定, 単価1UP設定区分, 深夜区分1"
	xSql = xSql & "     , 単価2開始時間, 単価2UP設定, 単価2UP設定区分, 深夜区分2"
	xSql = xSql & "     , 単価3開始時間, 単価3UP設定, 単価3UP設定区分, 深夜区分3"
	xSql = xSql & "     , 単価4開始時間, 単価4UP設定, 単価4UP設定区分, 深夜区分4"
	xSql = xSql & "     , 残業UP設定"
	xSql = xSql & "     , 残業UP設定区分"
	xSql = xSql & "     , 基本単価UP設定"
	xSql = xSql & "     , 基本単価UP設定区分"
	xSql = xSql & "     , 特定単価UP区分"
	xSql = xSql & ") "
	xSql = xSql & "SELECT '" & xSessionId & "'"
	xSql = xSql & "     ,'" & xCreateDate & "'"
	xSql = xSql & "     , WK_単価時間2.企業CD"
	xSql = xSql & "     , WK_単価時間2.業態CD"
	xSql = xSql & "     , WK_単価時間2.店舗CD"
	xSql = xSql & "     , WK_単価時間2.年月日"
	xSql = xSql & "     , WK_単価時間2.適用区分"
	xSql = xSql & "     , 単価1開始時間, 単価1UP設定, 単価1UP設定区分, 深夜区分1"
	xSql = xSql & "     , 単価2開始時間, 単価2UP設定, 単価2UP設定区分, 深夜区分2"
	xSql = xSql & "     , 単価3開始時間, 単価3UP設定, 単価3UP設定区分, 深夜区分3"
	xSql = xSql & "     , 単価4開始時間, 単価4UP設定, 単価4UP設定区分, 深夜区分4"
	xSql = xSql & "     , 残業UP設定"
	xSql = xSql & "     , 残業UP設定区分"
	xSql = xSql & "     , 基本単価UP設定"
	xSql = xSql & "     , 基本単価UP設定区分"
	xSql = xSql & "     , 特定単価UP区分"
	xSql = xSql & "  FROM (SELECT 企業CD"
	xSql = xSql & "             , 業態CD"
	xSql = xSql & "             , 店舗CD"
	xSql = xSql & "             , 年月日"
	xSql = xSql & "             , MIN(優先順) 優先順"
	xSql = xSql & "          FROM (SELECT (CASE WHEN (    (CASE WHEN LEN(LEFT(WK_単価時間設定.年月日,5) + ISNULL(特殊日付FROM,'')) = 5"
	xSql = xSql & "                                             THEN '0000/00/00'"
	xSql = xSql & "                                             ELSE ("
	xSql = xSql & "                                                    CASE WHEN 特殊日付FROM > 特殊日付TO AND RIGHT(WK_単価時間設定.年月日, 5) < 特殊日付FROM"
	xSql = xSql & "                                                         THEN CONVERT(VARCHAR, LEFT(WK_単価時間設定.年月日, 4) - 1) + '/' + 特殊日付FROM"
	xSql = xSql & "                                                         ELSE LEFT(WK_単価時間設定.年月日, 5) + 特殊日付FROM END)"
    xSql = xSql & "                                         END ) <= WK_単価時間設定.年月日"
	xSql = xSql & "                                   AND (CASE WHEN LEN(LEFT(WK_単価時間設定.年月日,5) + ISNULL(特殊日付TO,''))=5"
	xSql = xSql & "                                             THEN '0000/00/00'"
	xSql = xSql & "                                             ELSE (CASE WHEN 特殊日付FROM > 特殊日付TO AND RIGHT(WK_単価時間設定.年月日, 5) >= 特殊日付FROM"
	xSql = xSql & "                                                        THEN CONVERT(VARCHAR,LEFT(WK_単価時間設定.年月日,4) + 1) + '/' + 特殊日付TO"
	xSql = xSql & "                                                        ELSE LEFT(WK_単価時間設定.年月日,5) + 特殊日付TO"
	xSql = xSql & "                                                    END )"
	xSql = xSql & "                                         END ) >= WK_単価時間設定.年月日"
	xSql = xSql & "                                  )"
	xSql = xSql & "                             THEN 1 "
	xSql = xSql & "                             ELSE (CASE WHEN M_祝祭日.年月日 IS NOT NULL AND 適用区分 = 2"
	xSql = xSql & "                                        THEN 2"
	xSql = xSql & "                                        ELSE (CASE WHEN M_祝祭日.年月日 IS NOT NULL AND 適用区分 = 1"
	xSql = xSql & "                                                   THEN 9 "
	xSql = xSql & "                                                   ELSE (CASE WHEN M_祝祭日.年月日 IS NOT NULL AND 適用区分 = 0"
	xSql = xSql & "                                                              THEN 3 "
	xSql = xSql & "                                                              ELSE (CASE WHEN DATEPART(w, WK_単価時間設定.年月日)=1 AND 適用区分 = 2"
	xSql = xSql & "                                                                         THEN 2"
	xSql = xSql & "                                                                         ELSE (CASE WHEN DATEPART(w, WK_単価時間設定.年月日)=1 AND 適用区分<>2 AND 適用区分<>0"
	xSql = xSql & "                                                                                    THEN 9 "
	xSql = xSql & "                                                                                    ELSE (CASE WHEN DATEPART(w, WK_単価時間設定.年月日)=7 AND 適用区分=1"
	xSql = xSql & "                                                                                               THEN 2 "
	xSql = xSql & "                                                                                               ELSE (CASE WHEN DATEPART(w, WK_単価時間設定.年月日)=7 AND 適用区分<>1 AND 適用区分<>0"
	xSql = xSql & "                                                                                                          THEN 9 "
	xSql = xSql & "                                                                                                          ELSE (CASE WHEN 適用区分=0"
	xSql = xSql & "                                                                                                                     THEN 3"
	xSql = xSql & "                                                                                                                     ELSE 9"
	xSql = xSql & "                                                                                                                 END )"
	xSql = xSql & "                                                                                                      END )"
	xSql = xSql & "                                                                                           END )"
	xSql = xSql & "                                                                                END )"
	xSql = xSql & "                                                                     END )"
	xSql = xSql & "                                                          END )"
	xSql = xSql & "                                               END )"
	xSql = xSql & "                                    END )"
	xSql = xSql & "                         END ) AS 優先順"
	xSql = xSql & "                     , 企業CD"
	xSql = xSql & "                     , 業態CD"
	xSql = xSql & "                     , 店舗CD"
	xSql = xSql & "                     , WK_単価時間設定.年月日"
	xSql = xSql & "                     , 適用区分"
	xSql = xSql & "                  FROM (SELECT M_単価時間設定.企業CD"
	xSql = xSql & "                             , M_単価時間設定.業態CD"
	xSql = xSql & "                             , M_単価時間設定.店舗CD"
	xSql = xSql & "                             , M_単価時間設定.適用区分"
	xSql = xSql & "                             , M_単価時間設定.特殊日付FROM"
	xSql = xSql & "                             , M_単価時間設定.特殊日付TO"
	xSql = xSql & "                             , Z_年月日.年月日"
	xSql = xSql & "                          FROM (SELECT 年月日 FROM Z_年月日 WHERE 年月日 >= '" & xYMDFrom & "' AND 年月日 <= '" & xYMDTo & "') Z_年月日"
	xSql = xSql & "                             , M_単価時間設定"
	xSql = xSql & "                         WHERE 企業CD = " & xKigyoCd
	If CStr(xTenpoCd) <> "" Then
		xSql = xSql & "                           AND 店舗CD IN (" & xTenpoCd & ", 0)"
	End If
	If xTankaRirekiFlag = True Then
		xSql = xSql & "                           AND Not Exists (SELECT 'X'"
		xSql = xSql & "                                             FROM M_単価時間設定_履歴"
		xSql = xSql & "                                            WHERE M_単価時間設定_履歴.企業CD = M_単価時間設定.企業CD"
		xSql = xSql & "                                              AND Z_年月日.年月日 >= M_単価時間設定_履歴.適用開始日付"
		xSql = xSql & "                                              AND Z_年月日.年月日 <= M_単価時間設定_履歴.適用終了日付"
		xSql = xSql & "                                          )"
		xSql = xSql & "                         UNION ALL"
		xSql = xSql & "                        SELECT M_単価時間設定_履歴.企業CD"
		xSql = xSql & "                             , M_単価時間設定_履歴.業態CD"
		xSql = xSql & "                             , M_単価時間設定_履歴.店舗CD"
		xSql = xSql & "                             , M_単価時間設定_履歴.適用区分"
		xSql = xSql & "                             , M_単価時間設定_履歴.特殊日付FROM"
		xSql = xSql & "                             , M_単価時間設定_履歴.特殊日付TO"
		xSql = xSql & "                             , Z_年月日.年月日"
		xSql = xSql & "                          FROM (SELECT 年月日 FROM Z_年月日 WHERE 年月日 >= '" & xYMDFrom & "' AND 年月日 <= '" & xYMDTo & "') Z_年月日"
		xSql = xSql & "                             , M_単価時間設定_履歴"
		xSql = xSql & "                         WHERE 企業CD = " & xKigyoCd
		If CStr(xTenpoCd) <> "" Then
			xSql = xSql & "                           AND 店舗CD IN (" & xTenpoCd & ", 0)"
		End If
		xSql = xSql & "                           AND Z_年月日.年月日 >= M_単価時間設定_履歴.適用開始日付"
		xSql = xSql & "                           AND Z_年月日.年月日 <= M_単価時間設定_履歴.適用終了日付"
	End If
	xSql = xSql & "                         GROUP BY"
	xSql = xSql & "                               企業CD"
	xSql = xSql & "                             , 業態CD"
	xSql = xSql & "                             , 店舗CD"
	xSql = xSql & "                             , 適用区分"
	xSql = xSql & "                             , 特殊日付FROM"
	xSql = xSql & "                             , 特殊日付TO"
	xSql = xSql & "                             , 年月日"
	xSql = xSql & "                        ) WK_単価時間設定"
	xSql = xSql & "                   LEFT JOIN"
	xSql = xSql & "                        M_祝祭日"
	xSql = xSql & "                     ON M_祝祭日.年月日 = WK_単価時間設定.年月日"
	xSql = xSql & "                  WHERE (CASE WHEN LEN(LEFT(WK_単価時間設定.年月日, 5) + ISNULL(特殊日付FROM, '')) = 5"
	xSql = xSql & "                              THEN '0000/00/00'"
	xSql = xSql & "                              ELSE ("
	xSql = xSql & "                                     CASE WHEN 特殊日付FROM > 特殊日付TO AND RIGHT(WK_単価時間設定.年月日, 5) < 特殊日付FROM"
	xSql = xSql & "                                          THEN CONVERT(VARCHAR, LEFT(WK_単価時間設定.年月日, 4) - 1) + '/' + 特殊日付FROM"
	xSql = xSql & "                                          ELSE LEFT(WK_単価時間設定.年月日, 5) + 特殊日付FROM END)"
	xSql = xSql & "                          END ) <= WK_単価時間設定.年月日"
	xSql = xSql & "                    AND (CASE WHEN LEN(LEFT(WK_単価時間設定.年月日,5) + ISNULL(特殊日付TO,'')) = 5"
	xSql = xSql & "                              THEN '9999/99/99'"
	xSql = xSql & "                              ELSE (CASE WHEN 特殊日付FROM > 特殊日付TO AND RIGHT(WK_単価時間設定.年月日, 5) >= 特殊日付FROM"
	xSql = xSql & "                                         THEN CONVERT(VARCHAR,LEFT(WK_単価時間設定.年月日,4) + 1) + '/' + 特殊日付TO"
	xSql = xSql & "                                         ELSE LEFT(WK_単価時間設定.年月日, 5) + 特殊日付TO"
	xSql = xSql & "                                     END )"
	xSql = xSql & "                          END ) >= WK_単価時間設定.年月日"
	xSql = xSql & "               ) WK_単価時間 "
	xSql = xSql & "         GROUP BY"
	xSql = xSql & "               企業CD"
	xSql = xSql & "             , 業態CD"
	xSql = xSql & "             , 店舗CD"
	xSql = xSql & "             , 年月日"
	xSql = xSql & "       ) WK_単価時間1"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       (SELECT (CASE WHEN (    (CASE WHEN LEN(LEFT(WK_単価時間設定.年月日,5) + ISNULL(特殊日付FROM,''))=5"
	xSql = xSql & "                                     THEN '0000/00/00'"
	xSql = xSql & "                                     ELSE ("
	xSql = xSql & "                                           CASE WHEN 特殊日付FROM > 特殊日付TO AND RIGHT(WK_単価時間設定.年月日, 5) < 特殊日付FROM"
	xSql = xSql & "                                                THEN CONVERT(VARCHAR, LEFT(WK_単価時間設定.年月日, 4) - 1) + '/' + 特殊日付FROM"
	xSql = xSql & "                                                ELSE LEFT(WK_単価時間設定.年月日, 5) + 特殊日付FROM END)"
	xSql = xSql & "                                 END ) <= WK_単価時間設定.年月日"
	xSql = xSql & "                           AND (CASE WHEN LEN(LEFT(WK_単価時間設定.年月日,5) + ISNULL(特殊日付TO,''))=5"
	xSql = xSql & "                                     THEN '0000/00/00'"
	xSql = xSql & "                                     ELSE (CASE WHEN 特殊日付FROM > 特殊日付TO AND RIGHT(WK_単価時間設定.年月日, 5) >= 特殊日付FROM"
	xSql = xSql & "                                                THEN CONVERT(VARCHAR,LEFT(WK_単価時間設定.年月日,4) + 1) + '/' + 特殊日付TO"
	xSql = xSql & "                                                ELSE LEFT(WK_単価時間設定.年月日,5) + 特殊日付TO"
	xSql = xSql & "                                            END )"
	xSql = xSql & "                                 END ) >= WK_単価時間設定.年月日"
	xSql = xSql & "                          )"
	xSql = xSql & "                     THEN 1"
	xSql = xSql & "                     ELSE (CASE WHEN M_祝祭日.年月日 IS NOT NULL AND 適用区分=2"
	xSql = xSql & "                                THEN 2"
	xSql = xSql & "                                ELSE (CASE WHEN M_祝祭日.年月日 IS NOT NULL AND 適用区分=1"
	xSql = xSql & "                                           THEN 9 "
	xSql = xSql & "                                           ELSE (CASE WHEN M_祝祭日.年月日 IS NOT NULL AND 適用区分=0"
	xSql = xSql & "                                                      THEN 3 "
	xSql = xSql & "                                                      ELSE (CASE WHEN DATEPART(w, WK_単価時間設定.年月日)=1 AND 適用区分=2"
	xSql = xSql & "                                                                 THEN 2 "
	xSql = xSql & "                                                                 ELSE (CASE WHEN DATEPART(w, WK_単価時間設定.年月日)=1 AND 適用区分<>2 AND 適用区分<>0"
	xSql = xSql & "                                                                            THEN 9 "
	xSql = xSql & "                                                                            ELSE (CASE WHEN DATEPART(w, WK_単価時間設定.年月日)=7 AND 適用区分=1"
	xSql = xSql & "                                                                                       THEN 2 "
	xSql = xSql & "                                                                                       ELSE (CASE WHEN DATEPART(w, WK_単価時間設定.年月日)=7 AND 適用区分<>1 AND 適用区分<>0"
	xSql = xSql & "                                                                                                  THEN 9 "
	xSql = xSql & "                                                                                                  ELSE (CASE WHEN 適用区分=0"
	xSql = xSql & "                                                                                                             THEN 3"
	xSql = xSql & "                                                                                                             ELSE 9"
	xSql = xSql & "                                                                                                         END )"
	xSql = xSql & "                                                                                              END )"
	xSql = xSql & "                                                                                   END )"
	xSql = xSql & "                                                                        END )"
	xSql = xSql & "                                                             END )"
	xSql = xSql & "                                                  END )"
	xSql = xSql & "                                       END )"
	xSql = xSql & "                                 END )"
	xSql = xSql & "                 END ) AS 優先順"
	xSql = xSql & "             , 企業CD"
	xSql = xSql & "             , 業態CD"
	xSql = xSql & "             , 店舗CD"
	xSql = xSql & "             , 適用区分"
	xSql = xSql & "             , 単価1開始時間, 単価1UP設定, 単価1UP設定区分, 深夜区分1"
	xSql = xSql & "             , 単価2開始時間, 単価2UP設定, 単価2UP設定区分, 深夜区分2"
	xSql = xSql & "             , 単価3開始時間, 単価3UP設定, 単価3UP設定区分, 深夜区分3"
	xSql = xSql & "             , 単価4開始時間, 単価4UP設定, 単価4UP設定区分, 深夜区分4"
	xSql = xSql & "             , 残業UP設定"
	xSql = xSql & "             , 残業UP設定区分"
	xSql = xSql & "             , 基本単価UP設定"
	xSql = xSql & "             , 基本単価UP設定区分"
	xSql = xSql & "             , 特定単価UP区分"
	xSql = xSql & "             , WK_単価時間設定.年月日"
	xSql = xSql & "          FROM (SELECT 企業CD"
	xSql = xSql & "                     , 業態CD"
	xSql = xSql & "                     , 店舗CD"
	xSql = xSql & "                     , 適用区分"
	xSql = xSql & "                     , 特殊日付FROM"
	xSql = xSql & "                     , 特殊日付TO"
	xSql = xSql & "                     , 単価1開始時間, 単価1UP設定, 単価1UP設定区分, 深夜区分1"
	xSql = xSql & "                     , 単価2開始時間, 単価2UP設定, 単価2UP設定区分, 深夜区分2"
	xSql = xSql & "                     , 単価3開始時間, 単価3UP設定, 単価3UP設定区分, 深夜区分3"
	xSql = xSql & "                     , 単価4開始時間, 単価4UP設定, 単価4UP設定区分, 深夜区分4"
	xSql = xSql & "                     , 残業UP設定"
	xSql = xSql & "                     , 残業UP設定区分"
	xSql = xSql & "                     , 基本単価UP設定"
	xSql = xSql & "                     , 基本単価UP設定区分"
	xSql = xSql & "                     , 特定単価UP区分"
	xSql = xSql & "                     , Z_年月日.年月日"
	xSql = xSql & "                  FROM (SELECT 年月日 FROM Z_年月日 WHERE 年月日 >= '" & xYMDFrom & "' AND 年月日 <= '" & xYMDTo & "') Z_年月日"
	xSql = xSql & "                     , M_単価時間設定"
	xSql = xSql & "                 WHERE 企業CD = " & xKigyoCd
	If CStr(xTenpoCd) <> "" Then
		xSql = xSql & "                   AND 店舗CD IN (" & xTenpoCd & ", 0)"
	End If
	If xTankaRirekiFlag = True Then
		xSql = xSql & "                   AND Not Exists (SELECT 'X'"
		xSql = xSql & "                                     FROM M_単価時間設定_履歴"
		xSql = xSql & "                                    WHERE M_単価時間設定_履歴.企業CD = M_単価時間設定.企業CD"
		xSql = xSql & "                                      AND Z_年月日.年月日 >= M_単価時間設定_履歴.適用開始日付"
		xSql = xSql & "                                      AND Z_年月日.年月日 <= M_単価時間設定_履歴.適用終了日付"
		xSql = xSql & "                                  )"
		xSql = xSql & "                 UNION "
		xSql = xSql & "                SELECT 企業CD"
		xSql = xSql & "                     , 業態CD"
		xSql = xSql & "                     , 店舗CD"
		xSql = xSql & "                     , 適用区分"
		xSql = xSql & "                     , 特殊日付FROM"
		xSql = xSql & "                     , 特殊日付TO"
		xSql = xSql & "                     , 単価1開始時間, 単価1UP設定, 単価1UP設定区分, 深夜区分1"
		xSql = xSql & "                     , 単価2開始時間, 単価2UP設定, 単価2UP設定区分, 深夜区分2"
		xSql = xSql & "                     , 単価3開始時間, 単価3UP設定, 単価3UP設定区分, 深夜区分3"
		xSql = xSql & "                     , 単価4開始時間, 単価4UP設定, 単価4UP設定区分, 深夜区分4"
		xSql = xSql & "                     , 残業UP設定"
		xSql = xSql & "                     , 残業UP設定区分"
		xSql = xSql & "                     , 基本単価UP設定"
		xSql = xSql & "                     , 基本単価UP設定区分"
		xSql = xSql & "                     , 特定単価UP区分"
		xSql = xSql & "                     , Z_年月日.年月日"
		xSql = xSql & "                  FROM (SELECT 年月日 FROM Z_年月日 WHERE 年月日 >= '" & xYMDFrom & "' AND 年月日 <= '" & xYMDTo & "') Z_年月日"
		xSql = xSql & "                     , M_単価時間設定_履歴"
		xSql = xSql & "                 WHERE 企業CD = " & xKigyoCd
		If CStr(xTenpoCd) <> "" Then
			xSql = xSql & "                   AND 店舗CD IN (" & xTenpoCd & ", 0)"
		End If
		xSql = xSql & "                   AND Z_年月日.年月日 >= M_単価時間設定_履歴.適用開始日付"
		xSql = xSql & "                   AND Z_年月日.年月日 <= M_単価時間設定_履歴.適用終了日付"
	End If
	xSql = xSql & "                 GROUP BY"
	xSql = xSql & "                       企業CD"
	xSql = xSql & "                     , 業態CD"
	xSql = xSql & "                     , 店舗CD"
	xSql = xSql & "                     , 適用区分"
	xSql = xSql & "                     , 特殊日付FROM"
	xSql = xSql & "                     , 特殊日付TO"
	xSql = xSql & "                     , 単価1開始時間, 単価1UP設定, 単価1UP設定区分, 深夜区分1"
	xSql = xSql & "                     , 単価2開始時間, 単価2UP設定, 単価2UP設定区分, 深夜区分2"
	xSql = xSql & "                     , 単価3開始時間, 単価3UP設定, 単価3UP設定区分, 深夜区分3"
	xSql = xSql & "                     , 単価4開始時間, 単価4UP設定, 単価4UP設定区分, 深夜区分4"
	xSql = xSql & "                     , 残業UP設定"
	xSql = xSql & "                     , 残業UP設定区分"
	xSql = xSql & "                     , 基本単価UP設定"
	xSql = xSql & "                     , 基本単価UP設定区分"
	xSql = xSql & "                     , 特定単価UP区分"
	xSql = xSql & "                     , 年月日"
	xSql = xSql & "               ) WK_単価時間設定"
	xSql = xSql & "           LEFT JOIN"
	xSql = xSql & "                M_祝祭日"
	xSql = xSql & "             ON M_祝祭日.年月日 = WK_単価時間設定.年月日"
	xSql = xSql & "          WHERE (CASE WHEN LEN(LEFT(WK_単価時間設定.年月日,5) + ISNULL(特殊日付FROM,''))=5"
	xSql = xSql & "                      THEN '0000/00/00'"
	xSql = xSql & "                      ELSE ("
	xSql = xSql & "                              CASE WHEN 特殊日付FROM > 特殊日付TO AND RIGHT(WK_単価時間設定.年月日, 5) < 特殊日付FROM"
	xSql = xSql & "                                   THEN CONVERT(VARCHAR, LEFT(WK_単価時間設定.年月日, 4) - 1) + '/' + 特殊日付FROM"
	xSql = xSql & "                                   ELSE LEFT(WK_単価時間設定.年月日, 5) + 特殊日付FROM END)"
	xSql = xSql & "                  END ) <= WK_単価時間設定.年月日 "
	xSql = xSql & "            AND (CASE WHEN LEN(LEFT(WK_単価時間設定.年月日,5) + ISNULL(特殊日付TO,''))=5"
	xSql = xSql & "                      THEN '9999/99/99'"
	xSql = xSql & "                      ELSE (CASE WHEN 特殊日付FROM > 特殊日付TO AND RIGHT(WK_単価時間設定.年月日, 5) >= 特殊日付FROM"
	xSql = xSql & "                                 THEN CONVERT(VARCHAR,LEFT(WK_単価時間設定.年月日,4) + 1) + '/' + 特殊日付TO"
	xSql = xSql & "                                 ELSE LEFT(WK_単価時間設定.年月日,5) + 特殊日付TO"
	xSql = xSql & "                             END )"
	xSql = xSql & "                  END ) >= WK_単価時間設定.年月日"
	xSql = xSql & "       ) WK_単価時間2 "
	xSql = xSql & "    ON WK_単価時間1.企業CD = WK_単価時間2.企業CD"
	xSql = xSql & "   AND WK_単価時間1.業態CD = WK_単価時間2.業態CD"
	xSql = xSql & "   AND WK_単価時間1.店舗CD = WK_単価時間2.店舗CD"
	xSql = xSql & "   AND WK_単価時間1.年月日 = WK_単価時間2.年月日"
	xSql = xSql & "   AND WK_単価時間1.優先順 = WK_単価時間2.優先順"

	'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, Nothing, xTempCnt, "cfKintaiCommon_RegistTankaSettingWork(vbs_common.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
		If xDBFlag = True Then
			Call cfCloseDatabase
		End If

        If cfSystemRetryPossible(xResultCode) Then
            apblnRetryPossible_tb = True
        Else
            apblnRetryPossible_tb = False
        End If
        Exit Function
    End Select		
	
	'--------------------------------------------------
	' WM_単価時間設定にワークデータ登録
	'   店舗ごとに取得、FC設定考慮【店舗⇒FC⇒業態⇒企業】
	'--------------------------------------------------
	xSql = ""
	xSql = xSql & "INSERT INTO WM_単価時間設定"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 年月日"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 業態CD"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 適用区分"
	xSql = xSql & "     , 単価1開始時間, 単価1UP設定, 単価1UP設定区分, 深夜区分1"
	xSql = xSql & "     , 単価2開始時間, 単価2UP設定, 単価2UP設定区分, 深夜区分2"
	xSql = xSql & "     , 単価3開始時間, 単価3UP設定, 単価3UP設定区分, 深夜区分3"
	xSql = xSql & "     , 単価4開始時間, 単価4UP設定, 単価4UP設定区分, 深夜区分4"
	xSql = xSql & "     , 残業UP設定"
	xSql = xSql & "     , 残業UP設定区分"
	xSql = xSql & "     , 基本単価UP設定"
	xSql = xSql & "     , 基本単価UP設定区分"
	xSql = xSql & "     , 特定単価UP区分"
	xSql = xSql & ") "
	xSql = xSql & "SELECT '" & xSessionId & "'"
	xSql = xSql & "     , '" & xCreateDate & "'"
	xSql = xSql & "     , WM_単価時間設定_判断.年月日"
	xSql = xSql & "     , WM_単価時間設定_判断.企業CD"
	xSql = xSql & "     , WM_単価時間設定_判断.業態CD"
	xSql = xSql & "     , WM_単価時間設定_判断.店舗CD"
	If xTankaFCFlag = True Then
		xSql = xSql & "     , IsNull(WM_単価時間設定1.適用区分          , IsNull(WM_単価時間設定FC.適用区分          , IsNull(WM_単価時間設定2.適用区分          , WM_単価時間設定3.適用区分          ))) AS 適用区分"
		xSql = xSql & "     , IsNull(WM_単価時間設定1.単価1開始時間     , IsNull(WM_単価時間設定FC.単価1開始時間     , IsNull(WM_単価時間設定2.単価1開始時間     , WM_単価時間設定3.単価1開始時間     ))) AS 単価1開始時間"
		xSql = xSql & "     , IsNull(WM_単価時間設定1.単価1UP設定       , IsNull(WM_単価時間設定FC.単価1UP設定       , IsNull(WM_単価時間設定2.単価1UP設定       , WM_単価時間設定3.単価1UP設定       ))) AS 単価1UP設定"
		xSql = xSql & "     , IsNull(WM_単価時間設定1.単価1UP設定区分   , IsNull(WM_単価時間設定FC.単価1UP設定区分   , IsNull(WM_単価時間設定2.単価1UP設定区分   , WM_単価時間設定3.単価1UP設定区分   ))) AS 単価1UP設定区分"
		xSql = xSql & "     , IsNull(WM_単価時間設定1.深夜区分1         , IsNull(WM_単価時間設定FC.深夜区分1         , IsNull(WM_単価時間設定2.深夜区分1         , WM_単価時間設定3.深夜区分1         ))) AS 深夜区分1"
		xSql = xSql & "     , IsNull(WM_単価時間設定1.単価2開始時間     , IsNull(WM_単価時間設定FC.単価2開始時間     , IsNull(WM_単価時間設定2.単価2開始時間     , WM_単価時間設定3.単価2開始時間     ))) AS 単価2開始時間"
		xSql = xSql & "     , IsNull(WM_単価時間設定1.単価2UP設定       , IsNull(WM_単価時間設定FC.単価2UP設定       , IsNull(WM_単価時間設定2.単価2UP設定       , WM_単価時間設定3.単価2UP設定       ))) AS 単価2UP設定"
		xSql = xSql & "     , IsNull(WM_単価時間設定1.単価2UP設定区分   , IsNull(WM_単価時間設定FC.単価2UP設定区分   , IsNull(WM_単価時間設定2.単価2UP設定区分   , WM_単価時間設定3.単価2UP設定区分   ))) AS 単価2UP設定区分"
		xSql = xSql & "     , IsNull(WM_単価時間設定1.深夜区分2         , IsNull(WM_単価時間設定FC.深夜区分2         , IsNull(WM_単価時間設定2.深夜区分2         , WM_単価時間設定3.深夜区分2         ))) AS 深夜区分2"
		xSql = xSql & "     , IsNull(WM_単価時間設定1.単価3開始時間     , IsNull(WM_単価時間設定FC.単価3開始時間     , IsNull(WM_単価時間設定2.単価3開始時間     , WM_単価時間設定3.単価3開始時間     ))) AS 単価3開始時間"
		xSql = xSql & "     , IsNull(WM_単価時間設定1.単価3UP設定       , IsNull(WM_単価時間設定FC.単価3UP設定       , IsNull(WM_単価時間設定2.単価3UP設定       , WM_単価時間設定3.単価3UP設定       ))) AS 単価3UP設定"
		xSql = xSql & "     , IsNull(WM_単価時間設定1.単価3UP設定区分   , IsNull(WM_単価時間設定FC.単価3UP設定区分   , IsNull(WM_単価時間設定2.単価3UP設定区分   , WM_単価時間設定3.単価3UP設定区分   ))) AS 単価3UP設定区分"
		xSql = xSql & "     , IsNull(WM_単価時間設定1.深夜区分3         , IsNull(WM_単価時間設定FC.深夜区分3         , IsNull(WM_単価時間設定2.深夜区分3         , WM_単価時間設定3.深夜区分3         ))) AS 深夜区分3"
		xSql = xSql & "     , IsNull(WM_単価時間設定1.単価4開始時間     , IsNull(WM_単価時間設定FC.単価4開始時間     , IsNull(WM_単価時間設定2.単価4開始時間     , WM_単価時間設定3.単価4開始時間     ))) AS 単価4開始時間"
		xSql = xSql & "     , IsNull(WM_単価時間設定1.単価4UP設定       , IsNull(WM_単価時間設定FC.単価4UP設定       , IsNull(WM_単価時間設定2.単価4UP設定       , WM_単価時間設定3.単価4UP設定       ))) AS 単価4UP設定"
		xSql = xSql & "     , IsNull(WM_単価時間設定1.単価4UP設定区分   , IsNull(WM_単価時間設定FC.単価4UP設定区分   , IsNull(WM_単価時間設定2.単価4UP設定区分   , WM_単価時間設定3.単価4UP設定区分   ))) AS 単価4UP設定区分"
		xSql = xSql & "     , IsNull(WM_単価時間設定1.深夜区分4         , IsNull(WM_単価時間設定FC.深夜区分4         , IsNull(WM_単価時間設定2.深夜区分4         , WM_単価時間設定3.深夜区分4         ))) AS 深夜区分4"
		xSql = xSql & "     , IsNull(WM_単価時間設定1.残業UP設定        , IsNull(WM_単価時間設定FC.残業UP設定        , IsNull(WM_単価時間設定2.残業UP設定        , WM_単価時間設定3.残業UP設定        ))) AS 残業UP設定"
		xSql = xSql & "     , IsNull(WM_単価時間設定1.残業UP設定区分    , IsNull(WM_単価時間設定FC.残業UP設定区分    , IsNull(WM_単価時間設定2.残業UP設定区分    , WM_単価時間設定3.残業UP設定区分    ))) AS 残業UP設定区分"
		xSql = xSql & "     , IsNull(WM_単価時間設定1.基本単価UP設定    , IsNull(WM_単価時間設定FC.基本単価UP設定    , IsNull(WM_単価時間設定2.基本単価UP設定    , WM_単価時間設定3.基本単価UP設定    ))) AS 基本単価UP設定"
		xSql = xSql & "     , IsNull(WM_単価時間設定1.基本単価UP設定区分, IsNull(WM_単価時間設定FC.基本単価UP設定区分, IsNull(WM_単価時間設定2.基本単価UP設定区分, WM_単価時間設定3.基本単価UP設定区分))) AS 基本単価UP設定区分"
		xSql = xSql & "     , IsNull(WM_単価時間設定1.特定単価UP区分    , IsNull(WM_単価時間設定FC.特定単価UP区分    , IsNull(WM_単価時間設定2.特定単価UP区分    , WM_単価時間設定3.特定単価UP区分    ))) AS 特定単価UP区分"
	Else
		xSql = xSql & "     , IsNull(WM_単価時間設定1.適用区分          , IsNull(WM_単価時間設定2.適用区分          , WM_単価時間設定3.適用区分          )) AS 適用区分"
		xSql = xSql & "     , IsNull(WM_単価時間設定1.単価1開始時間     , IsNull(WM_単価時間設定2.単価1開始時間     , WM_単価時間設定3.単価1開始時間     )) AS 単価1開始時間"
		xSql = xSql & "     , IsNull(WM_単価時間設定1.単価1UP設定       , IsNull(WM_単価時間設定2.単価1UP設定       , WM_単価時間設定3.単価1UP設定       )) AS 単価1UP設定"
		xSql = xSql & "     , IsNull(WM_単価時間設定1.単価1UP設定区分   , IsNull(WM_単価時間設定2.単価1UP設定区分   , WM_単価時間設定3.単価1UP設定区分   )) AS 単価1UP設定区分"
		xSql = xSql & "     , IsNull(WM_単価時間設定1.深夜区分1         , IsNull(WM_単価時間設定2.深夜区分1         , WM_単価時間設定3.深夜区分1         )) AS 深夜区分1"
		xSql = xSql & "     , IsNull(WM_単価時間設定1.単価2開始時間     , IsNull(WM_単価時間設定2.単価2開始時間     , WM_単価時間設定3.単価2開始時間     )) AS 単価2開始時間"
		xSql = xSql & "     , IsNull(WM_単価時間設定1.単価2UP設定       , IsNull(WM_単価時間設定2.単価2UP設定       , WM_単価時間設定3.単価2UP設定       )) AS 単価2UP設定"
		xSql = xSql & "     , IsNull(WM_単価時間設定1.単価2UP設定区分   , IsNull(WM_単価時間設定2.単価2UP設定区分   , WM_単価時間設定3.単価2UP設定区分   )) AS 単価2UP設定区分"
		xSql = xSql & "     , IsNull(WM_単価時間設定1.深夜区分2         , IsNull(WM_単価時間設定2.深夜区分2         , WM_単価時間設定3.深夜区分2         )) AS 深夜区分2"
		xSql = xSql & "     , IsNull(WM_単価時間設定1.単価3開始時間     , IsNull(WM_単価時間設定2.単価3開始時間     , WM_単価時間設定3.単価3開始時間     )) AS 単価3開始時間"
		xSql = xSql & "     , IsNull(WM_単価時間設定1.単価3UP設定       , IsNull(WM_単価時間設定2.単価3UP設定       , WM_単価時間設定3.単価3UP設定       )) AS 単価3UP設定"
		xSql = xSql & "     , IsNull(WM_単価時間設定1.単価3UP設定区分   , IsNull(WM_単価時間設定2.単価3UP設定区分   , WM_単価時間設定3.単価3UP設定区分   )) AS 単価3UP設定区分"
		xSql = xSql & "     , IsNull(WM_単価時間設定1.深夜区分3         , IsNull(WM_単価時間設定2.深夜区分3         , WM_単価時間設定3.深夜区分3         )) AS 深夜区分3"
		xSql = xSql & "     , IsNull(WM_単価時間設定1.単価4開始時間     , IsNull(WM_単価時間設定2.単価4開始時間     , WM_単価時間設定3.単価4開始時間     )) AS 単価4開始時間"
		xSql = xSql & "     , IsNull(WM_単価時間設定1.単価4UP設定       , IsNull(WM_単価時間設定2.単価4UP設定       , WM_単価時間設定3.単価4UP設定       )) AS 単価4UP設定"
		xSql = xSql & "     , IsNull(WM_単価時間設定1.単価4UP設定区分   , IsNull(WM_単価時間設定2.単価4UP設定区分   , WM_単価時間設定3.単価4UP設定区分   )) AS 単価4UP設定区分"
		xSql = xSql & "     , IsNull(WM_単価時間設定1.深夜区分4         , IsNull(WM_単価時間設定2.深夜区分4         , WM_単価時間設定3.深夜区分4         )) AS 深夜区分4"
		xSql = xSql & "     , IsNull(WM_単価時間設定1.残業UP設定        , IsNull(WM_単価時間設定2.残業UP設定        , WM_単価時間設定3.残業UP設定        )) AS 残業UP設定"
		xSql = xSql & "     , IsNull(WM_単価時間設定1.残業UP設定区分    , IsNull(WM_単価時間設定2.残業UP設定区分    , WM_単価時間設定3.残業UP設定区分    )) AS 残業UP設定区分"
		xSql = xSql & "     , IsNull(WM_単価時間設定1.基本単価UP設定    , IsNull(WM_単価時間設定2.基本単価UP設定    , WM_単価時間設定3.基本単価UP設定    )) AS 基本単価UP設定"
		xSql = xSql & "     , IsNull(WM_単価時間設定1.基本単価UP設定区分, IsNull(WM_単価時間設定2.基本単価UP設定区分, WM_単価時間設定3.基本単価UP設定区分)) AS 基本単価UP設定区分"
		xSql = xSql & "     , IsNull(WM_単価時間設定1.特定単価UP区分    , IsNull(WM_単価時間設定2.特定単価UP区分    , WM_単価時間設定3.特定単価UP区分    )) AS 特定単価UP区分"
	End If
	xSql = xSql & "  FROM (SELECT WM_FC店舗.企業CD"
	xSql = xSql & "             , WM_FC店舗.業態CD"
	xSql = xSql & "             , WM_FC店舗.店舗CD"
	xSql = xSql & "             , WM_FC店舗.FC企業CD"
	xSql = xSql & "             , WM_FC店舗.年月日"
	xSql = xSql & "             , CASE WHEN WM_単価時間設定_店舗.企業CD IS NOT NULL"
	xSql = xSql & "                    THEN 1"
	xSql = xSql & "                    ELSE CASE WHEN WM_単価時間設定_業態.企業CD IS NOT NULL"
	xSql = xSql & "                              THEN 2"
	xSql = xSql & "                              ELSE 3"
	xSql = xSql & "                          END"
	xSql = xSql & "                END AS 判断ﾌﾗｸﾞ "
	xSql = xSql & "          FROM (SELECT M_店舗.企業CD"
	xSql = xSql & "                     , M_店舗.業態CD"
	xSql = xSql & "                     , M_店舗.店舗CD"
	xSql = xSql & "                     , IsNull(M_企業修正.企業CD, 0) AS FC企業CD"
	xSql = xSql & "                     , Z_年月日.年月日"
	xSql = xSql & "                  FROM (SELECT 年月日 FROM Z_年月日 WHERE 年月日 >= '" & xYMDFrom & "' AND 年月日 <= '" & xYMDTo & "') Z_年月日"
	xSql = xSql & "                     , M_店舗"
	xSql = xSql & "                  LEFT JOIN"
	xSql = xSql & "                       M_企業修正"
	xSql = xSql & "                    ON M_店舗.FCｵｰﾅｰ企業CD = M_企業修正.企業CD"
	xSql = xSql & "                   AND M_企業修正.FC店舗設定 = 1"
	xSql = xSql & "                 WHERE M_店舗.企業CD = " & xKigyoCd
	If CStr(xTenpoCd) <> "" Then
		xSql = xSql & "                   AND M_店舗.店舗CD IN (" & xTenpoCd & ")"
	End If
	xSql = xSql & "               ) WM_FC店舗 "
	xSql = xSql & "          LEFT JOIN"
	xSql = xSql & "               (SELECT 企業CD, 業態CD, 店舗CD, 年月日"
	xSql = xSql & "                  FROM WM_単価時間設定SUB"
	xSql = xSql & "                 WHERE SESSIONID = '" & xSessionId & "'"
	xSql = xSql & "                   AND 作成日時  = '" & xCreateDate & "'"
	xSql = xSql & "                   AND 業態CD    = 0"
	xSql = xSql & "                   AND 店舗CD    = 0"
	xSql = xSql & "                 GROUP BY"
	xSql = xSql & "                       企業CD, 業態CD, 店舗CD, 年月日"
	xSql = xSql & "               ) WM_単価時間設定_企業 "
	xSql = xSql & "            ON WM_FC店舗.企業CD = WM_単価時間設定_企業.企業CD "
	xSql = xSql & "           AND WM_FC店舗.年月日 = WM_単価時間設定_企業.年月日 "
	xSql = xSql & "          LEFT JOIN"
	xSql = xSql & "               (SELECT 企業CD, 業態CD, 店舗CD, 年月日"
	xSql = xSql & "                  FROM WM_単価時間設定SUB"
	xSql = xSql & "                 WHERE SESSIONID = '" & xSessionId & "'"
	xSql = xSql & "                   AND 作成日時  = '" & xCreateDate & "'"
	xSql = xSql & "                   AND 業態CD   <> 0"
	xSql = xSql & "                   AND 店舗CD    = 0"
	xSql = xSql & "                 GROUP BY"
	xSql = xSql & "                       企業CD, 業態CD, 店舗CD, 年月日"
	xSql = xSql & "               ) WM_単価時間設定_業態 "
	xSql = xSql & "            ON WM_FC店舗.企業CD = WM_単価時間設定_業態.企業CD "
	xSql = xSql & "           AND WM_FC店舗.業態CD = WM_単価時間設定_業態.業態CD "
	xSql = xSql & "           AND WM_FC店舗.年月日 = WM_単価時間設定_業態.年月日 "
	xSql = xSql & "          LEFT JOIN"
	xSql = xSql & "               (SELECT 企業CD, 業態CD, 店舗CD, 年月日"
	xSql = xSql & "                  FROM WM_単価時間設定SUB"
	xSql = xSql & "                 WHERE SESSIONID = '" & xSessionId & "'"
	xSql = xSql & "                   AND 作成日時  = '" & xCreateDate & "'"
	xSql = xSql & "                   AND 店舗CD   <> 0"
	xSql = xSql & "                 GROUP BY"
	xSql = xSql & "                       企業CD, 業態CD, 店舗CD, 年月日"
	xSql = xSql & "               ) WM_単価時間設定_店舗 "
	xSql = xSql & "            ON WM_FC店舗.企業CD = WM_単価時間設定_店舗.企業CD "
	xSql = xSql & "           AND WM_FC店舗.店舗CD = WM_単価時間設定_店舗.店舗CD "
	xSql = xSql & "           AND WM_FC店舗.年月日 = WM_単価時間設定_店舗.年月日 "
	xSql = xSql & "       ) WM_単価時間設定_判断 "
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       WM_単価時間設定SUB AS WM_単価時間設定1 "
	xSql = xSql & "    ON WM_単価時間設定_判断.判断ﾌﾗｸﾞ = 1 "
	xSql = xSql & "   AND WM_単価時間設定1.SESSIONID    = '" & xSessionId & "'"
	xSql = xSql & "   AND WM_単価時間設定1.作成日時     = '" & xCreateDate & "'"
	xSql = xSql & "   AND WM_単価時間設定_判断.企業CD   = WM_単価時間設定1.企業CD"
	xSql = xSql & "   AND WM_単価時間設定_判断.店舗CD   = WM_単価時間設定1.店舗CD"
	xSql = xSql & "   AND WM_単価時間設定_判断.年月日   = WM_単価時間設定1.年月日"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       WM_単価時間設定SUB AS WM_単価時間設定2 "
	xSql = xSql & "    ON WM_単価時間設定_判断.判断ﾌﾗｸﾞ = 2 "
	xSql = xSql & "   AND WM_単価時間設定2.SESSIONID    = '" & xSessionId & "'"
	xSql = xSql & "   AND WM_単価時間設定2.作成日時     = '" & xCreateDate & "'"
	xSql = xSql & "   AND WM_単価時間設定_判断.企業CD   = WM_単価時間設定2.企業CD"
	xSql = xSql & "   AND WM_単価時間設定_判断.業態CD   = WM_単価時間設定2.業態CD"
	xSql = xSql & "   AND WM_単価時間設定_判断.年月日   = WM_単価時間設定2.年月日"
	xSql = xSql & "   AND WM_単価時間設定2.業態CD      <> 0 "
	xSql = xSql & "   AND WM_単価時間設定2.店舗CD       = 0 "
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       WM_単価時間設定SUB AS WM_単価時間設定3 "
	xSql = xSql & "    ON WM_単価時間設定_判断.判断ﾌﾗｸﾞ = 3 "
	xSql = xSql & "   AND WM_単価時間設定3.SESSIONID    = '" & xSessionId & "'"
	xSql = xSql & "   AND WM_単価時間設定3.作成日時     = '" & xCreateDate & "'"
	xSql = xSql & "   AND WM_単価時間設定_判断.企業CD   = WM_単価時間設定3.企業CD"
	xSql = xSql & "   AND WM_単価時間設定_判断.年月日   = WM_単価時間設定3.年月日"
	xSql = xSql & "   AND WM_単価時間設定3.業態CD       = 0 "
	xSql = xSql & "   AND WM_単価時間設定3.店舗CD       = 0 "
	If xTankaFCFlag = True Then
		'FC企業の設定を取得（履歴考慮・日付考慮（土日、祝祭日、SP）） 
		xSql = xSql & " LEFT JOIN "
		xSql = xSql & "      (SELECT WK_単価時間2.企業CD"
		xSql = xSql & "            , WK_単価時間2.業態CD"
		xSql = xSql & "            , WK_単価時間2.店舗CD"
		xSql = xSql & "            , WK_単価時間2.年月日"
		xSql = xSql & "            , WK_単価時間2.適用区分"
		xSql = xSql & "            , 単価1開始時間, 単価1UP設定, 単価1UP設定区分, 深夜区分1"
		xSql = xSql & "            , 単価2開始時間, 単価2UP設定, 単価2UP設定区分, 深夜区分2"
		xSql = xSql & "            , 単価3開始時間, 単価3UP設定, 単価3UP設定区分, 深夜区分3"
		xSql = xSql & "            , 単価4開始時間, 単価4UP設定, 単価4UP設定区分, 深夜区分4"
		xSql = xSql & "            , 残業UP設定"
		xSql = xSql & "            , 残業UP設定区分"
		xSql = xSql & "            , 基本単価UP設定"
		xSql = xSql & "            , 基本単価UP設定区分"
		xSql = xSql & "            , 特定単価UP区分"
		xSql = xSql & "         FROM (SELECT 企業CD"
		xSql = xSql & "                    , 業態CD"
		xSql = xSql & "                    , 店舗CD"
		xSql = xSql & "                    , 年月日"
		xSql = xSql & "                    , MIN(優先順) 優先順"
		xSql = xSql & "                 FROM (SELECT CASE WHEN (    (CASE WHEN LEN(LEFT(WK_単価時間設定.年月日,5) + ISNULL(特殊日付FROM,''))=5"
		xSql = xSql & "                                                   THEN '0000/00/00'"
		xSql = xSql & "                                                   ELSE ("
		xSql = xSql & "                                                          CASE WHEN 特殊日付FROM > 特殊日付TO AND RIGHT(WK_単価時間設定.年月日, 5) < 特殊日付FROM"
		xSql = xSql & "                                                               THEN CONVERT(VARCHAR, LEFT(WK_単価時間設定.年月日, 4) - 1) + '/' + 特殊日付FROM"
		xSql = xSql & "                                                               ELSE LEFT(WK_単価時間設定.年月日, 5) + 特殊日付FROM END)"
		xSql = xSql & "                                               END ) <= WK_単価時間設定.年月日"
		xSql = xSql & "                                         AND (CASE WHEN LEN(LEFT(WK_単価時間設定.年月日,5) + ISNULL(特殊日付TO,''))=5"
		xSql = xSql & "                                                   THEN '0000/00/00'"
		xSql = xSql & "                            			              ELSE (CASE WHEN 特殊日付FROM > 特殊日付TO AND RIGHT(WK_単価時間設定.年月日, 5) >= 特殊日付FROM"
		xSql = xSql & "                                                              THEN CONVERT(VARCHAR,LEFT(WK_単価時間設定.年月日,4) + 1) + '/' + 特殊日付TO"
		xSql = xSql & "                                                              ELSE LEFT(WK_単価時間設定.年月日,5) + 特殊日付TO"
		xSql = xSql & "                                                          END )"
		xSql = xSql & "                                               END ) >= WK_単価時間設定.年月日"
		xSql = xSql & "                                        )"
		xSql = xSql & "                                   THEN 1"
		xSql = xSql & "                                   ELSE (CASE WHEN M_祝祭日.年月日 IS NOT NULL AND 適用区分=2"
		xSql = xSql & "                                              THEN 2 "
		xSql = xSql & "                                              ELSE (CASE WHEN M_祝祭日.年月日 IS NOT NULL AND 適用区分=1"
		xSql = xSql & "                                                         THEN 9 "
		xSql = xSql & "                                                         ELSE (CASE WHEN M_祝祭日.年月日 IS NOT NULL AND 適用区分=0"
		xSql = xSql & "                                                                    THEN 3 "
		xSql = xSql & "                                                                    ELSE (CASE WHEN DATEPART(w, WK_単価時間設定.年月日)=1 AND 適用区分=2"
		xSql = xSql & "                                                                               THEN 2 "
		xSql = xSql & "                                                                               ELSE (CASE WHEN DATEPART(w, WK_単価時間設定.年月日)=1 AND 適用区分<>2 AND 適用区分<>0"
		xSql = xSql & "                                                                                          THEN 9 "
		xSql = xSql & "                                                                                          ELSE (CASE WHEN DATEPART(w, WK_単価時間設定.年月日)=7 AND 適用区分=1"
		xSql = xSql & "                                                                                                     THEN 2 "
		xSql = xSql & "                                                                                                     ELSE (CASE WHEN DATEPART(w, WK_単価時間設定.年月日)=7 AND 適用区分<>1 AND 適用区分<>0"
		xSql = xSql & "                                                                                                                THEN 9 "
		xSql = xSql & "                                                                                                                ELSE (CASE WHEN 適用区分=0"
		xSql = xSql & "                                                                                                                           THEN 3"
		xSql = xSql & "                                                                                                                           ELSE 9"
		xSql = xSql & "                                                                                                                       END )"
		xSql = xSql & "                                                                                                            END )"
		xSql = xSql & "                                                                                                 END )"
		xSql = xSql & "                                                                                      END )"
		xSql = xSql & "                                                                           END )"
		xSql = xSql & "                                                                END )"
		xSql = xSql & "                                                     END )"
		xSql = xSql & "                                          END )"
		xSql = xSql & "                               END AS 優先順 "
		xSql = xSql & "                            , 企業CD"
		xSql = xSql & "                            , 業態CD"
		xSql = xSql & "                            , 店舗CD"
		xSql = xSql & "                            , WK_単価時間設定.年月日"
		xSql = xSql & "                         FROM (SELECT 企業CD"
		xSql = xSql & "                                    , 業態CD"
		xSql = xSql & "                                    , 店舗CD"
		xSql = xSql & "                                    , 適用区分"
		xSql = xSql & "                                    , 特殊日付FROM"
		xSql = xSql & "                                    , 特殊日付TO"
		xSql = xSql & "                                    , Z_年月日.年月日"
		xSql = xSql & "                                 FROM (SELECT 年月日 FROM Z_年月日 WHERE 年月日 >= '" & xYMDFrom & "' AND 年月日 <= '" & xYMDTo & "') Z_年月日"
		xSql = xSql & "                                    , M_単価時間設定"
		xSql = xSql & "                                WHERE 店舗CD = 0"
		xSql = xSql & "                                  AND 業態CD = 0 "
		If xTankaRirekiFlag = True Then
			xSql = xSql & "                                  AND Not Exists (SELECT 'X'"
			xSql = xSql & "                                                    FROM M_単価時間設定_履歴"
			xSql = xSql & "                                                   WHERE M_単価時間設定_履歴.企業CD = M_単価時間設定.企業CD"
			xSql = xSql & "                                                     AND Z_年月日.年月日 >= M_単価時間設定_履歴.適用開始日付"
			xSql = xSql & "                                                     AND Z_年月日.年月日 <= M_単価時間設定_履歴.適用終了日付"
			xSql = xSql & "                                                 )"
			xSql = xSql & "                                UNION "
			xSql = xSql & "                               SELECT 企業CD"
			xSql = xSql & "                                    , 業態CD"
			xSql = xSql & "                                    , 店舗CD"
			xSql = xSql & "                                    , 適用区分"
			xSql = xSql & "                                    , 特殊日付FROM"
			xSql = xSql & "                                    , 特殊日付TO"
			xSql = xSql & "                                    , Z_年月日.年月日"
			xSql = xSql & "                                 FROM (SELECT 年月日 FROM Z_年月日 WHERE 年月日 >= '" & xYMDFrom & "' AND 年月日 <= '" & xYMDTo & "') Z_年月日"
			xSql = xSql & "                                    , M_単価時間設定_履歴"
			xSql = xSql & "                                WHERE 店舗CD = 0"
			xSql = xSql & "                                  AND 業態CD = 0"
			xSql = xSql & "                                  AND Z_年月日.年月日 >= M_単価時間設定_履歴.適用開始日付"
			xSql = xSql & "                                  AND Z_年月日.年月日 <= M_単価時間設定_履歴.適用終了日付"
		End If
		xSql = xSql & "                                GROUP BY"
		xSql = xSql & "                                      企業CD"
		xSql = xSql & "                                    , 業態CD"
		xSql = xSql & "                                    , 店舗CD"
		xSql = xSql & "                                    , 適用区分"
		xSql = xSql & "                                    , 特殊日付FROM"
		xSql = xSql & "                                    , 特殊日付TO"
		xSql = xSql & "                                    , 年月日"
		xSql = xSql & "                              ) WK_単価時間設定"
		xSql = xSql & "                         LEFT JOIN"
		xSql = xSql & "                              M_祝祭日"
		xSql = xSql & "                           ON M_祝祭日.年月日 = WK_単価時間設定.年月日"
		xSql = xSql & "                        WHERE (CASE WHEN LEN(LEFT(WK_単価時間設定.年月日,5) + ISNULL(特殊日付FROM,''))=5"
		xSql = xSql & "                                    THEN '0000/00/00'"
		xSql = xSql & "                                    ELSE ("
		xSql = xSql & "                                            CASE WHEN 特殊日付FROM > 特殊日付TO AND RIGHT(WK_単価時間設定.年月日, 5) < 特殊日付FROM"
		xSql = xSql & "                                                 THEN CONVERT(VARCHAR, LEFT(WK_単価時間設定.年月日, 4) - 1) + '/' + 特殊日付FROM"
		xSql = xSql & "                                                 ELSE LEFT(WK_単価時間設定.年月日, 5) + 特殊日付FROM END)"
		xSql = xSql & "                                END ) <= WK_単価時間設定.年月日"
		xSql = xSql & "                          AND (CASE WHEN LEN(LEFT(WK_単価時間設定.年月日,5) + ISNULL(特殊日付TO,''))=5"
		xSql = xSql & "                                    THEN '9999/99/99'"
		xSql = xSql & "                            	       ELSE (CASE WHEN 特殊日付FROM > 特殊日付TO AND RIGHT(WK_単価時間設定.年月日, 5) >= 特殊日付FROM"
		xSql = xSql & "                                               THEN CONVERT(VARCHAR,LEFT(WK_単価時間設定.年月日,4) + 1) + '/' + 特殊日付TO"
		xSql = xSql & "                                               ELSE LEFT(WK_単価時間設定.年月日,5) + 特殊日付TO"
		xSql = xSql & "                                           END )"
		xSql = xSql & "                                END ) >= WK_単価時間設定.年月日"
		xSql = xSql & "                      ) WK_単価時間 "
		xSql = xSql & "                GROUP BY"
		xSql = xSql & "                      企業CD"
		xSql = xSql & "                    , 業態CD"
		xSql = xSql & "                    , 店舗CD"
		xSql = xSql & "                    , 年月日"
		xSql = xSql & "              ) WK_単価時間1 "
		xSql = xSql & "        INNER JOIN"
		xSql = xSql & "              (SELECT CASE WHEN (    (CASE WHEN LEN(LEFT(WK_単価時間設定.年月日,5) + ISNULL(特殊日付FROM,''))=5"
		xSql = xSql & "                                           THEN '0000/00/00'"
		xSql = xSql & "                                           ELSE ("
		xSql = xSql & "                                                  CASE WHEN 特殊日付FROM > 特殊日付TO AND RIGHT(WK_単価時間設定.年月日, 5) < 特殊日付FROM"
		xSql = xSql & "                                                       THEN CONVERT(VARCHAR, LEFT(WK_単価時間設定.年月日, 4) - 1) + '/' + 特殊日付FROM"
		xSql = xSql & "                                                       ELSE LEFT(WK_単価時間設定.年月日, 5) + 特殊日付FROM END)"
		xSql = xSql & "                                       END ) <= WK_単価時間設定.年月日 "
		xSql = xSql & "                                 AND (CASE WHEN LEN(LEFT(WK_単価時間設定.年月日,5) + ISNULL(特殊日付TO,''))=5"
		xSql = xSql & "                                           THEN '0000/00/00'"
		xSql = xSql & "                            		          ELSE (CASE WHEN 特殊日付FROM > 特殊日付TO AND RIGHT(WK_単価時間設定.年月日, 5) >= 特殊日付FROM"
		xSql = xSql & "                                                      THEN CONVERT(VARCHAR,LEFT(WK_単価時間設定.年月日,4) + 1) + '/' + 特殊日付TO"
		xSql = xSql & "                                                      ELSE LEFT(WK_単価時間設定.年月日,5) + 特殊日付TO"
		xSql = xSql & "                                                  END )"
		xSql = xSql & "                                       END ) >= WK_単価時間設定.年月日"
		xSql = xSql & "                                ) "
		xSql = xSql & "                           THEN 1 "
		xSql = xSql & "                           ELSE (CASE WHEN M_祝祭日.年月日 IS NOT NULL AND 適用区分=2"
		xSql = xSql & "                                      THEN 2 "
		xSql = xSql & "                                      ELSE (CASE WHEN M_祝祭日.年月日 IS NOT NULL AND 適用区分=1"
		xSql = xSql & "                                                 THEN 9 "
		xSql = xSql & "                                                 ELSE (CASE WHEN M_祝祭日.年月日 IS NOT NULL AND 適用区分=0"
		xSql = xSql & "                                                            THEN 3 "
		xSql = xSql & "                                                            ELSE (CASE WHEN DATEPART(w, WK_単価時間設定.年月日)=1 AND 適用区分=2"
		xSql = xSql & "                                                                       THEN 2 "
		xSql = xSql & "                                                                       ELSE (CASE WHEN DATEPART(w, WK_単価時間設定.年月日)=1 AND 適用区分<>2 AND 適用区分<>0"
		xSql = xSql & "                                                                                  THEN 9 "
		xSql = xSql & "                                                                                  ELSE (CASE WHEN DATEPART(w, WK_単価時間設定.年月日)=7 AND 適用区分=1"
		xSql = xSql & "                                                                                             THEN 2 "
		xSql = xSql & "                                                                                             ELSE (CASE WHEN DATEPART(w, WK_単価時間設定.年月日)=7 AND 適用区分<>1 AND 適用区分<>0"
		xSql = xSql & "                                                                                                        THEN 9 "
		xSql = xSql & "                                                                                                        ELSE (CASE WHEN 適用区分=0"
		xSql = xSql & "                                                                                                                   THEN 3"
		xSql = xSql & "                                                                                                                   ELSE 9"
		xSql = xSql & "                                                                                                               END )"
		xSql = xSql & "                                                                                                    END )"
		xSql = xSql & "                                                                                         END )"
		xSql = xSql & "                                                                              END )"
		xSql = xSql & "                                                                   END )"
		xSql = xSql & "                                                        END )"
		xSql = xSql & "                                             END )"
		xSql = xSql & "                                  END )"
		xSql = xSql & "                            END 優先順"
		xSql = xSql & "                    , 企業CD"
		xSql = xSql & "                    , 業態CD"
		xSql = xSql & "                    , 店舗CD"
		xSql = xSql & "                    , WK_単価時間設定.年月日"
		xSql = xSql & "                    , 適用区分"
		xSql = xSql & "                    , 単価1開始時間, 単価1UP設定, 単価1UP設定区分, 深夜区分1"
		xSql = xSql & "                    , 単価2開始時間, 単価2UP設定, 単価2UP設定区分, 深夜区分2"
		xSql = xSql & "                    , 単価3開始時間, 単価3UP設定, 単価3UP設定区分, 深夜区分3"
		xSql = xSql & "                    , 単価4開始時間, 単価4UP設定, 単価4UP設定区分, 深夜区分4"
		xSql = xSql & "                    , 残業UP設定"
		xSql = xSql & "                    , 残業UP設定区分"
		xSql = xSql & "                    , 基本単価UP設定"
		xSql = xSql & "                    , 基本単価UP設定区分"
		xSql = xSql & "                    , 特定単価UP区分"
		xSql = xSql & "                 FROM (SELECT 企業CD"
		xSql = xSql & "                            , 業態CD"
		xSql = xSql & "                            , 店舗CD"
		xSql = xSql & "                            , 適用区分"
		xSql = xSql & "                            , 特殊日付FROM"
		xSql = xSql & "                            , 特殊日付TO "
		xSql = xSql & "                            , 単価1開始時間, 単価1UP設定, 単価1UP設定区分, 深夜区分1"
		xSql = xSql & "                            , 単価2開始時間, 単価2UP設定, 単価2UP設定区分, 深夜区分2"
		xSql = xSql & "                            , 単価3開始時間, 単価3UP設定, 単価3UP設定区分, 深夜区分3"
		xSql = xSql & "                            , 単価4開始時間, 単価4UP設定, 単価4UP設定区分, 深夜区分4"
		xSql = xSql & "                            , 残業UP設定"
		xSql = xSql & "                            , 残業UP設定区分"
		xSql = xSql & "                            , 基本単価UP設定"
		xSql = xSql & "                            , 基本単価UP設定区分"
		xSql = xSql & "                            , 特定単価UP区分"
		xSql = xSql & "                            , Z_年月日.年月日"
		xSql = xSql & "                         FROM (SELECT 年月日 FROM Z_年月日 WHERE 年月日 >= '" & xYMDFrom & "' AND 年月日 <= '" & xYMDTo & "') Z_年月日"
		xSql = xSql & "                            , M_単価時間設定"
		xSql = xSql & "                        WHERE 店舗CD = 0"
		xSql = xSql & "                          AND 業態CD = 0"
		If xTankaRirekiFlag = True Then
			xSql = xSql & "                          AND Not Exists (SELECT 'X'"
			xSql = xSql & "                                            FROM M_単価時間設定_履歴"
			xSql = xSql & "                                           WHERE M_単価時間設定_履歴.企業CD = M_単価時間設定.企業CD"
			xSql = xSql & "                                             AND Z_年月日.年月日 >= M_単価時間設定_履歴.適用開始日付"
			xSql = xSql & "                                             AND Z_年月日.年月日 <= M_単価時間設定_履歴.適用終了日付"
			xSql = xSql & "                                         )"
			xSql = xSql & "                        UNION "
			xSql = xSql & "                       SELECT 企業CD"
			xSql = xSql & "                            , 業態CD"
			xSql = xSql & "                            , 店舗CD"
			xSql = xSql & "                            , 適用区分"
			xSql = xSql & "                            , 特殊日付FROM"
			xSql = xSql & "                            , 特殊日付TO "
			xSql = xSql & "                            , 単価1開始時間,単価1UP設定,単価1UP設定区分,深夜区分1 "
			xSql = xSql & "                            , 単価2開始時間,単価2UP設定,単価2UP設定区分,深夜区分2 "
			xSql = xSql & "                            , 単価3開始時間,単価3UP設定,単価3UP設定区分,深夜区分3 "
			xSql = xSql & "                            , 単価4開始時間,単価4UP設定,単価4UP設定区分,深夜区分4 "
			xSql = xSql & "                            , 残業UP設定"
			xSql = xSql & "                            , 残業UP設定区分"
			xSql = xSql & "                            , 基本単価UP設定"
			xSql = xSql & "                            , 基本単価UP設定区分"
			xSql = xSql & "                            , 特定単価UP区分"
			xSql = xSql & "                            , Z_年月日.年月日"
			xSql = xSql & "                         FROM (SELECT 年月日 FROM Z_年月日 WHERE 年月日 >= '" & xYMDFrom & "' AND 年月日 <= '" & xYMDTo & "') Z_年月日"
			xSql = xSql & "                            , M_単価時間設定_履歴"
			xSql = xSql & "                        WHERE 店舗CD = 0"
			xSql = xSql & "                          AND 業態CD = 0"
			xSql = xSql & "                          AND Z_年月日.年月日 >= M_単価時間設定_履歴.適用開始日付"
			xSql = xSql & "                          AND Z_年月日.年月日 <= M_単価時間設定_履歴.適用終了日付"
		End If
		xSql = xSql & "                        GROUP BY"
		xSql = xSql & "                              企業CD"
		xSql = xSql & "                            , 業態CD"
		xSql = xSql & "                            , 店舗CD"
		xSql = xSql & "                            , 適用区分"
		xSql = xSql & "                            , 特殊日付FROM"
		xSql = xSql & "                            , 特殊日付TO"
		xSql = xSql & "                            , 単価1開始時間, 単価1UP設定, 単価1UP設定区分, 深夜区分1"
		xSql = xSql & "                            , 単価2開始時間, 単価2UP設定, 単価2UP設定区分, 深夜区分2"
		xSql = xSql & "                            , 単価3開始時間, 単価3UP設定, 単価3UP設定区分, 深夜区分3"
		xSql = xSql & "                            , 単価4開始時間, 単価4UP設定, 単価4UP設定区分, 深夜区分4"
		xSql = xSql & "                            , 残業UP設定"
		xSql = xSql & "                            , 残業UP設定区分"
		xSql = xSql & "                            , 基本単価UP設定"
		xSql = xSql & "                            , 基本単価UP設定区分"
		xSql = xSql & "                            , 特定単価UP区分"
		xSql = xSql & "                            , 年月日"
		xSql = xSql & "                      ) WK_単価時間設定"
		xSql = xSql & "                 LEFT JOIN"
		xSql = xSql & "                      M_祝祭日"
		xSql = xSql & "                   ON M_祝祭日.年月日 = WK_単価時間設定.年月日"
		xSql = xSql & "                WHERE (CASE WHEN LEN(LEFT(WK_単価時間設定.年月日,5) + ISNULL(特殊日付FROM,''))=5"
		xSql = xSql & "                            THEN '0000/00/00'"
		xSql = xSql & "                            ELSE ("
		xSql = xSql & "                                   CASE WHEN 特殊日付FROM > 特殊日付TO AND RIGHT(WK_単価時間設定.年月日, 5) < 特殊日付FROM"
		xSql = xSql & "                                        THEN CONVERT(VARCHAR, LEFT(WK_単価時間設定.年月日, 4) - 1) + '/' + 特殊日付FROM"
		xSql = xSql & "                                        ELSE LEFT(WK_単価時間設定.年月日, 5) + 特殊日付FROM END)"
		xSql = xSql & "                        END ) <= WK_単価時間設定.年月日"
		xSql = xSql & "                  AND (CASE WHEN LEN(LEFT(WK_単価時間設定.年月日,5) + ISNULL(特殊日付TO,''))=5"
		xSql = xSql & "                            THEN '9999/99/99'"
		xSql = xSql & "                            ELSE (CASE WHEN 特殊日付FROM > 特殊日付TO AND RIGHT(WK_単価時間設定.年月日, 5) >= 特殊日付FROM"
		xSql = xSql & "                                       THEN CONVERT(VARCHAR,LEFT(WK_単価時間設定.年月日,4) + 1) + '/' + 特殊日付TO"
		xSql = xSql & "                                       ELSE LEFT(WK_単価時間設定.年月日,5) + 特殊日付TO"
		xSql = xSql & "                                   END )"
		xSql = xSql & "                        END ) >= WK_単価時間設定.年月日"
		xSql = xSql & "              ) WK_単価時間2"
		xSql = xSql & "           ON WK_単価時間1.企業CD = WK_単価時間2.企業CD "
		xSql = xSql & "          AND WK_単価時間1.業態CD = WK_単価時間2.業態CD "
		xSql = xSql & "          AND WK_単価時間1.店舗CD = WK_単価時間2.店舗CD "
		xSql = xSql & "          AND WK_単価時間1.年月日 = WK_単価時間2.年月日 "
		xSql = xSql & "          AND WK_単価時間1.優先順 = WK_単価時間2.優先順 "
		xSql = xSql & "       ) AS WM_単価時間設定FC "
		xSql = xSql & "    ON WM_単価時間設定_判断.FC企業CD = WM_単価時間設定FC.企業CD"
		xSql = xSql & "   AND WM_単価時間設定_判断.年月日   = WM_単価時間設定FC.年月日"
		xSql = xSql & "   AND WM_単価時間設定FC.業態CD      = 0 "
		xSql = xSql & "   AND WM_単価時間設定FC.店舗CD      = 0 "
	End If

	'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, Nothing, xTempCnt, "cfKintaiCommon_RegistTankaSettingWork(vbs_common.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
		If xDBFlag = True Then
			Call cfCloseDatabase
		End If

        If cfSystemRetryPossible(xResultCode) Then
            apblnRetryPossible_tb = True
        Else
            apblnRetryPossible_tb = False
        End If
        Exit Function
    End Select		
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	If xDBFlag = True Then
		Call cfCloseDatabase
	End If
	
	'正常終了
	cfKintaiCommon_RegistTankaSettingWork = True
	
End Function

'************************************************************************
'*  関数名      : Sub csTbCommonErrorLog()
'*  機能概要    : tb\common内の処理のエラーログを出力する
'*  引数        : ByVal vPlaceName     : ログ出力箇所（"関数名(aspファイル名)"）(IN)
'*              : ByVal vMessage       : メッセージ(IN)
'*              : ByVal vLogName       : ログファイル名(IN)
'*  備考        : 二次エラー防止のため、「On Error Resume Next」を利用
'*  更新履歴    : Rev 17.4.24  No.17_010 【タイムアウト・内部エラー改善①、③】新規作成 by 吉村
'************************************************************************
Sub csTbCommonErrorLog(ByVal vPlaceName, ByVal vMessage)
On Error Resume Next
    Call csOutputLogTxt(err.number, vPlaceName & ":" & vMessage, "Error", "tb_common")
End Sub
%>
