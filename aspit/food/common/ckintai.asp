<% 
'************************************************************************
' INCLUDE 
'************************************************************************
%>

<!-- Revision 10.11.22 cKintai.asp -->
<%
'************************************************************************
'*  モジュール名　: 勤怠システム共通関数
'*  版数　　　　　: 001
'*  機能概要　　　: vbScript
'*  備考　　　　　:
'*  更新履歴　　　: 2005/03/30 Ver 001 版数を001とする by nishimura
'*  更新履歴　　　: 2007/02/13 Ver 7.2.13 cfChkHoriDayでDB接続しないように変更 by Yamamura
'*  更新履歴　　　: 2010/11/22 Ver 10.11.22 時間丸め処理追加 by 土井
'************************************************************************

Function cfGetRestTime(dateFr, dateTo, dateRstS, dateRstE)
'************************************************************************
'*  関数名　　: cfGetRestTime
'*  版数　　　: 001
'*  機能概要　: 単価毎の休憩時間を取得
'*  引数　　　: strFr:単価開始時間,strTo:単価終了時間,strRst:休憩開始時間,strRstE:休憩終了時間
'*  戻り値　　: 休憩時間(エラー時は0を返す)
'*  備考　　　:
'*  更新履歴　: 2005/03/24 Ver 001 版数を001とする  by 土谷
'************************************************************************

on error resume next

    cfGetRestTime = 0
	
	'休憩時間が単価時間の範囲内
    If dateFr <= dateRstS And dateRstE <= dateTo Then                       
        '休憩終了時間 - 休憩開始時間
        cfGetRestTime = ((CCur(dateRstE - dateRstS) * 1440) \ 60) + (((CCur(dateRstE - dateRstS) * 1440) Mod 60) / 60)
    '休憩時間が単価開始時間を含む
    ElseIf dateRstS < dateFr And dateFr < dateRstE And dateRstE <= dateTo Then 
        '休憩終了時間 - 単価開始時間
        cfGetRestTime = ((CCur(dateRstE - dateFr) * 1440) \ 60) + (((CCur(dateRstE - dateFr) * 1440) Mod 60) / 60)
    '休憩時間が単価終了時間を含む
    ElseIf dateRstS < dateTo And dateTo < dateRstE And dateFr <= dateRstS Then 
        '単価終了時間 - 休憩開始時間
        cfGetRestTime = ((CCur(dateTo - dateRstS) * 1440) \ 60) + (((CCur(dateTo - dateRstS) * 1440) Mod 60) / 60)
    ElseIf dateRstS < dateFr And dateTo < dateRstE Then
        '単価終了時間 - 単価開始時間
        cfGetRestTime = ((CCur(dateTo - dateFr) * 1440) \ 60) + (((CCur(dateTo - dateFr) * 1440) Mod 60) / 60)
    End If
     
    cfGetRestTime = cfRoundNumber(2,cfGetRestTime * 10000) / 10000
   
    Exit Function
    
End Function


Function cfGetKinmuH(inIdx(), inTanTime(), inFrTime, inToTime, ByRef outEndTime, ByRef outIdx)
'************************************************************************
'*  関数名　　: cfGetKinmuH
'*  版数　　　: 001
'*  機能概要　: 単価毎の勤務時間を取得する
'*  引数　　　: inIdx(0～3):単価時間を昇順に並べた場合の順序
'*      　　　: inTanTime(0～3):単価開始時間
'*      　　　: inFrTime:退社時間
'*      　　　: inToTime:終了時間
'*      　　　: outEndTime:
'*      　　　: outIdx:
'*  戻り値　　: True:成功,False:失敗
'*  備考　　　:
'*  更新履歴　: 2005/03/30 Ver 001 版数を001とする by nishimura
'************************************************************************

on error resume next
    
    cfGetKinmuH = False
    
    '----------------------------------------------------------------
    '※単価1～4開始時間を時間の昇順に並び替えて処理します。
    '例)単価時間設定が次の場合、引数:inIdxには以下をｾｯﾄして下さい。
    '   単価時間1:09:00 → inIdx(0) = 2
    '   単価時間2:18:00 → inIdx(1) = 3
    '   単価時間3:05:00 → inIdx(2) = 1
    '   単価時間4:  -   → inIdx(3) = 4
    '----------------------------------------------------------------
    
    '開始時間が単価時間1よりも早い
    If inFrTime < inTanTime(inIdx(0)) Then
        If Trim(inTanTime(inIdx(2))) = "" Then
            outIdx = inIdx(1)
        ElseIf Trim(inTanTime(inIdx(3))) = "" Then
            outIdx = inIdx(2)
        Else
            outIdx = inIdx(3)
        End If
        '終了時間を比較
        If inFrTime <= inToTime And inToTime < inTanTime(inIdx(0)) Then
            outEndTime = inToTime
        Else
            outEndTime = inTanTime(inIdx(0))
        End If
        cfGetKinmuH = True
        Exit Function
    End If
    
    '開始時間が単価時間1と単価時間2の間
    If inTanTime(inIdx(0)) <= inFrTime And inFrTime < inTanTime(inIdx(1)) Then
        outIdx = inIdx(0)
        '終了時間を比較
        If inTanTime(inIdx(0)) <= inFrTime And inFrTime <= inToTime And inToTime < inTanTime(inIdx(1)) Then
            outEndTime = inToTime
        Else
            outEndTime = inTanTime(inIdx(1))
        End If
        cfGetKinmuH = True
        Exit Function
    End If
    
    '開始時間が単価時間2と単価時間3の間
    If Trim(inTanTime(inIdx(2))) = "" Or (inTanTime(inIdx(1)) <= inFrTime And inFrTime < inTanTime(inIdx(2))) Then
        outIdx = inIdx(1)
        '終了時間を比較
        If (inTanTime(inIdx(1)) <= inFrTime And inFrTime <= inToTime And inToTime < inTanTime(inIdx(2))) Or _
           (Trim(inTanTime(inIdx(2))) = "" And (inFrTime <= inToTime Or (inToTime < inFrTime And inToTime < inTanTime(inIdx(0))))) Then
            outEndTime = inToTime
        Else
            If Trim(inTanTime(inIdx(2))) = "" Then
                outEndTime = inTanTime(inIdx(0))
            Else
                outEndTime = inTanTime(inIdx(2))
            End If
        End If
        cfGetKinmuH = True
        Exit Function
    End If
    
    '開始時間が単価時間3と単価時間4の間
    If Trim(inTanTime(inIdx(3))) = "" Or (inTanTime(inIdx(2)) <= inFrTime And inFrTime < inTanTime(inIdx(3))) Then
        outIdx = inIdx(2)
        '終了時間を比較
        If (inTanTime(inIdx(2)) <= inFrTime And inFrTime <= inToTime And inToTime < inTanTime(inIdx(3))) Or _
           (Trim(inTanTime(inIdx(3))) = "" And (inFrTime <= inToTime Or (inToTime < inFrTime And inToTime < inTanTime(inIdx(0))))) Then
            outEndTime = inToTime
        Else
            If Trim(inTanTime(inIdx(3))) = "" Then
                outEndTime = inTanTime(inIdx(0))
            Else
                outEndTime = inTanTime(inIdx(3))
            End If
        End If
        cfGetKinmuH = True
        Exit Function
    End If
    
    '開始時間が単価時間4よりも遅い
    If inTanTime(inIdx(3)) <= inFrTime Then
        outIdx = inIdx(3)
        If inToTime < inTanTime(inIdx(0)) Or inFrTime <= inToTime Then
            outEndTime = inToTime
        Else
            outEndTime = inTanTime(inIdx(0))
        End If
        cfGetKinmuH = True
        Exit Function
    End If
    
    cfGetKinmuH = False
	
End Function

Function cfGetTimes(inTime_Fr,inTime_To)
'************************************************************************
'*  関数名　　: cfGetTimes 
'*  版数　　　: 001
'*  機能概要　: 時間数を取得
'*  引数　　　: inTime_Fr:開始時間,inTime_To:終了時間
'*  戻り値　　: 時間数
'*  備考　　　: inTime_Fr < inTime_Toとする
'*  更新履歴　: 2005/03/09 Ver 001 版数を001とする  by nishimura
'************************************************************************
Dim xTimes 
Dim xTime_Fr
Dim xTime_To

	xTimes = 0
	'分に換算
	xTime_Fr = clng(mid(inTime_Fr,1,2)) * 60 + clng(mid(inTime_Fr,4,2))
	xTime_To = clng(mid(inTime_To,1,2)) * 60 + clng(mid(inTime_To,4,2))
	
	xTimes = (xTime_To - xTime_Fr) / 60
	'少数第5位を四捨五入
	xTimes = cfRoundNumber(2,xTimes * 10000) / 10000
	
	cfGetTimes = xTimes
	
End Function

Function cfRoundNumber(inKbn,inNumber)
'************************************************************************
'*  関数名　　: asRoundNumber 
'*  版数　　　: 001
'*  機能概要　: 端数処理
'*  引数　　　: inKbn:0:切上、1:切捨、2:四捨五入
'*  戻り値　　: 端数処理結果
'*  備考　　　:
'*  更新履歴　: 2005/03/09 Ver 001 版数を001とする  by nishimura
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
	
	cfRoundNumber = xNum
	
End Function

Function cfChkHoriDay(inDate) 
'************************************************************************
'*  関数名　　: cfChkHoriDay()
'*  版数　　　: 5.3.9
'*  機能概要　: 祝祭日チェック
'*  引数　　　: inDate:チェック対象日付
'*  戻り値　　: "1":祝祭日の場合
'*  備考　　　:
'*  更新履歴　: 2005/03/09 Ver 001 版数を001とする by nishimura
'*  更新履歴　: 2007/02/13 Ver 002 DB接続しない by Yamamura
'************************************************************************
Dim apintTemp			'Temp変数
Dim apstrTemp()			'Temp配列

    cfChkHoriDay = "0"		'戻値初期化
	
	'M_祝祭日からデータ抽出
	xStr = "SELECT 年月日 FROM M_祝祭日 "
	xStr = xStr & "WHERE 年月日 = '" & inDate & "'"
	
	select case cfMkArraySearchData(xStr,apintTemp,apstrTemp,false)
	case SQL_NG
	'エラー
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データなし
		exit function
		
	end select

	cfChkHoriDay = "1"	 
	
end function

function cfChkInTime(strStart,strOStart,strOEnd,outRestTime_Fr,outRestTime_To) 
'************************************************************************
'*  関数名　　: cfChkInTime()
'*  版数　　　: 5.3.9
'*  機能概要　: 時間の重複チェック
'*  引数　　　: strStart:出勤時間
'*      　　　: strOStar:応援開始時間、strOEnd:応援終了時間
'*      　　　: outRestTime_Fr:休憩開始時間、outRestTime_To:休憩終了時間
'*  戻り値　　: True:成功,False:失敗
'*  備考　　　:
'*  更新履歴　: 2005/03/09 Ver 001 版数を001とする by nishimura
'************************************************************************
Dim dateStart
Dim dateOStart
Dim dateOEnd
Dim dateRStart
Dim dateREnd

	cfChkInTime = false
	
	'休憩時間が設定されていない場合
	if outRestTime_Fr = "" or outRestTime_To = "" then
		cfChkInTime = true
		exit function
	end if
	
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

	cfChkInTime = true
	
end function


Function cfGetZangyo(strFr, strTo, strRstS1, strRstE1, strRstS2, strRstE2 _
                            , strRstS3, strRstE3, strStart, strEnd, KihonKinmu _
                            , intOenFlg, strTankaTime)
'************************************************************************
'*  関数名　　: cfGetZangyo
'*  版数　　　: 001
'*  機能概要　: 指定時間内の残業時間を取得
'*  引数　　　: strFr:開始時間,strTo:終了時間
'*            : strRstS1～3:休憩1～3開始時間,strRstE1～3:休憩1～3終了時間
'*      　　　: strStart:出勤時間,strEnd:退勤時間
'*      　　　: KihonKinmu:基本勤務時間
'*      　　　: intOenFlg
'*      　　　: ･･･1:応援時間の残業時間取得,0:単価時間帯の残業時間取得
'*      　　　: strTankaTime(0～3)
'*            : ･･･0:単価1開始時間,1:単価2開始時間
'*            :    2:単価3開始時間,3:単価4開始時間
'*  戻り値　　: 残業時間(エラー時は0を返す)
'*  備考　　　:
'*  更新履歴　: 2005/03/24 Ver 001 版数を001とする  by 土谷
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

On Error Resume Next

    cfGetZangyo = 0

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
        If strTankaTime(i) <> "" And strTankaTime(i - 1) > strTankaTime(i) Then
            MinIdx = i
            Exit For
        End If
    Next
    
    '---単価時間１～４を昇順に並び替える
    LoopIdx = MinIdx
    LoopIdx2 = 0
    For i = 0 To 3
		if strTankaTime(LoopIdx) <> "" then
			wTankaTime(LoopIdx2) = strTankaTime(LoopIdx)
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
    '単価時間帯の残業時間を取得する場合
    If intOenFlg = 0 Then
        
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
    
    '1:応援時間の残業時間取得
    Else
        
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
            RestTime = RestTime + cfGetRestTime(dateStart, dateTo, dateRst(i * 2), dateRst((i * 2) + 1))
        Next
        '実働時間取得
        WorkTime = WorkTime + ((CCur(dateTo - dateStart) * 24 * 60) \ 60) + (((CCur(dateTo - dateStart) * 24 * 60) Mod 60) / 60) - RestTime
        WorkTime2 = WorkTime

        '休憩時間取得
        RestTime = 0
        For i = 0 To 2
            RestTime = RestTime + cfGetRestTime(dateTo, dateFr2, dateRst(i * 2), dateRst((i * 2) + 1))
        Next
        '実働時間取得
        wWorkTime = wWorkTime + ((CCur(dateFr2 - dateTo) * 24 * 60) \ 60) + (((CCur(dateFr2 - dateTo) * 24 * 60) Mod 60) / 60) - RestTime

        '休憩時間取得
        RestTime = 0
        For i = 0 To 2
            RestTime = RestTime + cfGetRestTime(dateFr2, dateEnd, dateRst(i * 2), dateRst((i * 2) + 1))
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
                    RestTime = RestTime + cfGetRestTime(dateStart, dateTo, dateRst(i * 2), dateRst((i * 2) + 1))
                Next
                '実働時間取得
                WorkTime = WorkTime + ((CCur(dateTo - dateStart) * 24 * 60) \ 60) + (((CCur(dateTo - dateStart) * 24 * 60) Mod 60) / 60) - RestTime
                
            Else
            
                '休憩時間取得
                RestTime = 0
                For i = 0 To 2
                    RestTime = RestTime + cfGetRestTime(dateStart, dateEnd, dateRst(i * 2), dateRst((i * 2) + 1))
                Next
                '実働時間取得
                WorkTime = WorkTime + ((CCur(dateEnd - dateStart) * 24 * 60) \ 60) + (((CCur(dateEnd - dateStart) * 24 * 60) Mod 60) / 60) - RestTime
                
            End If
        Else
        
            '休憩時間取得
            RestTime = 0
            For i = 0 To 2
                RestTime = RestTime + cfGetRestTime(dateStart, dateFr, dateRst(i * 2), dateRst((i * 2) + 1))
            Next
            '実働時間取得
            wWorkTime = wWorkTime + ((CCur(dateFr - dateStart) * 24 * 60) \ 60) + (((CCur(dateFr - dateStart) * 24 * 60) Mod 60) / 60) - RestTime
        
'--単価時間が労働終了時間を含む
            If dateEnd < dateTo Then
            
                '休憩時間取得
                RestTime = 0
                For i = 0 To 2
                    RestTime = RestTime + cfGetRestTime(dateFr, dateEnd, dateRst(i * 2), dateRst((i * 2) + 1))
                Next
                '実働時間取得
                WorkTime = WorkTime + ((CCur(dateEnd - dateFr) * 24 * 60) \ 60) + (((CCur(dateEnd - dateFr) * 24 * 60) Mod 60) / 60) - RestTime
                
            Else
            
                '休憩時間取得
                RestTime = 0
                For i = 0 To 2
                    RestTime = RestTime + cfGetRestTime(dateFr, dateTo, dateRst(i * 2), dateRst((i * 2) + 1))
                Next
                '実働時間取得
                WorkTime = WorkTime + ((CCur(dateTo - dateFr) * 24 * 60) \ 60) + (((CCur(dateTo - dateFr) * 24 * 60) Mod 60) / 60) - RestTime
    
            End If
        End If
    
    End If

    '//////////////////////////////////////////////////////////////////////////////

    '実働時間と基本勤務時間の比較
    If KihonKinmu < WorkTime + wWorkTime Then
		If dateFr <= dateStart And dateStart <= dateTo And _
				dateFr2 <= dateEnd And dateEnd <= dateTo2 Then     '単価の時間帯が２つに分かれている
            If KihonKinmu < WorkTime2 Then
                cfGetZangyo = WorkTime - KihonKinmu
            ElseIf WorkTime2 <= KihonKinmu And KihonKinmu <= WorkTime2 + wWorkTime Then
                cfGetZangyo = WorkTime - WorkTime2
            ElseIf WorkTime2 + wWorkTime < KihonKinmu And KihonKinmu <= wWorkTime + WorkTime Then
                cfGetZangyo = WorkTime + wWorkTime - KihonKinmu
            End If
        Else
            If wWorkTime >= KihonKinmu Then
                cfGetZangyo = WorkTime
            ElseIf KihonKinmu <= wWorkTime + WorkTime Then
                cfGetZangyo = WorkTime + wWorkTime - KihonKinmu
            End If
        End If
    End If
	
End Function

Function cfGetJinkenhi(inTime_ST(),inTime(), inTanka(), inTanTime(), inKihonKinmu, _
		inMarume, inKinHasu _
		, ByRef outJinkenhi, ByRef outZangyo, ByRef outWorkTime())
'************************************************************************
'*  関数名　　: cfGetJinkenhi
'*  版数　　　: 001
'*  機能概要　: 応援者の人件費取得
'*  引数　　　: inTime_ST(0～1)
'*            : ･･･0:出勤時間,1:退勤時間    
'*            : inTime(0～7)
'*            : ･･･0:応援開始時間,1:応援終了時間               
'*            :    2:休憩開始時間1,3:休憩終了時間1
'*            :    4:休憩開始時間2,5:休憩終了時間2
'*            :    6:休憩開始時間3,7:休憩終了時間3
'*            : inTanka(0～4)
'*            : ･･･0:単価1,1:単価2
'*            :    2:単価3,3:単価4
'*            :    4:残業単価(Up分)
'*            : inTanTime(0～3)
'*            : ･･･0:単価1開始時間,1:単価2開始時間
'*            :    2:単価3開始時間,3:単価4開始時間
'*            : inKihonKinmu:基本勤務時間
'*            : inMarume:人件費まるめ区分
'*            : inKinHasu:金額端数処理
'*            : --------------------------------------------------------
'*            : outJinkenhi:人件費
'*            : outZangyo:残業
'*            : outWorkTime(1～4):勤務時間
'*            : --------------------------------------------------------
'*  戻り値　　: True:成功,False:失敗
'*  備考　　　:
'*  更新履歴　: 2005/03/30 Ver 001 版数を001とする by nishimura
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

on error goto 0				'エラー時に処理を抜ける
       
    cfGetJinkenhi = SQL_NG
	
	'変数の初期化
    wIndex = 0
    For i = 0 to 4
		xRestTime(i) = 0
		outWorkTime(i) = 0
    Next
    For i = 0 to 7
		xTime(i) = inTime(i)
    Next 
    
    '単価開始時間を昇順に並べた場合の順序を取得する
    idx = 0
    For i = 3 To 0 Step -1
        For j = 3 To 0 Step -1
            If i <> j And ((inTanTime(i) > inTanTime(j) And inTanTime(j) <> "") Or (Trim(inTanTime(i)) = "" And Trim(inTanTime(j)) <> "") Or (Trim(inTanTime(i)) = "" And Trim(inTanTime(j)) = "" And i > j)) Then
                idx = idx + 1
            End If
        Next
        TankaIdx(idx) = i
        idx = 0
    Next
    
    '応援時間内の休憩時間の設定
    For i = 1 to 3
		if cfChkInTime(inTime_ST(0),inTime(0),inTime(1),xTime(2 * i),xTime(2 * i + 1)) = false then
			exit Function
		end if
    Next
    
    '勤務時間の取得
    If Trim(inTanTime(TankaIdx(0))) = "" Then          '単価1開始時間のデータがなければ単価は基本単価
        If inTime(0) <= inTime(1) Then
        
			dateFr = cdate(DatePart("yyyy",now) & "/" & DatePart("m",now) & "/" & DatePart("d",now) & " " & inTime(0))
			dateTo = cdate(DatePart("yyyy",now) & "/" & DatePart("m",now) & "/" & DatePart("d",now) & " " & inTime(1))
        
        Else    '日をまたいだ時

			dateFr = cdate(DatePart("yyyy",now) & "/" & DatePart("m",now) & "/" & DatePart("d",now) & " " & inTime(0))
			dateFr = dateadd("d",-1,dateFr)
			dateTo = cdate(DatePart("yyyy",now) & "/" & DatePart("m",now) & "/" & DatePart("d",now) & " " & inTime(1))
        
        End If
        outWorkTime(TankaIdx(0)) = outWorkTime(TankaIdx(0)) _
                    + ((CCur(dateTo - dateFr) * 1440) \ 60) _
                    + (((CCur(dateTo - dateFr) * 1440) Mod 60) / 60)
        '四捨五入
        If outWorkTime(TankaIdx(0)) <> 0 Then
			outWorkTime(TankaIdx(0)) = cfRoundNumber(2,outWorkTime(TankaIdx(0)) * 10000) / 10000
        End If
        
    Else
        If Trim(inTanTime(TankaIdx(1))) = "" Then      '単価2開始時間のデータがなければ単価は単価1
            If inTime(0) <= inTime(1) Then
				
				dateFr = cdate(DatePart("yyyy",now) & "/" & DatePart("m",now) & "/" & DatePart("d",now) & " " & inTime(0))
				dateTo = cdate(DatePart("yyyy",now) & "/" & DatePart("m",now) & "/" & DatePart("d",now) & " " & inTime(1))
				
            Else    '日をまたいだ時
				
				dateFr = cdate(DatePart("yyyy",now) & "/" & DatePart("m",now) & "/" & DatePart("d",now) & " " & inTime(0))
				dateFr = dateadd("d",-1,dateFr)
				dateTo = cdate(DatePart("yyyy",now) & "/" & DatePart("m",now) & "/" & DatePart("d",now) & " " & inTime(1))
				
            End If
            outWorkTime(TankaIdx(1)) = outWorkTime(TankaIdx(1)) _
                        + ((CCur(dateTo - dateFr) * 1440) \ 60) _
                        + (((CCur(dateTo - dateFr) * 1440) Mod 60) / 60)                   
            '四捨五入
            If outWorkTime(TankaIdx(1)) <> 0 Then
    			outWorkTime(TankaIdx(1)) = cfRoundNumber(2,outWorkTime(TankaIdx(1)) * 10000) / 10000
            End If
            
        Else
            
            StartTime = inTime(0)
            EndTime = ""
            Do Until inTime(1) = EndTime
                If cfGetKinmuH(TankaIdx, inTanTime, StartTime, inTime(1), EndTime, wIndex) = True Then
                    If StartTime <= EndTime Then
						
						dateFr = cdate(DatePart("yyyy",now) & "/" & DatePart("m",now) & "/" & DatePart("d",now) & " " & StartTime)
						dateTo = cdate(DatePart("yyyy",now) & "/" & DatePart("m",now) & "/" & DatePart("d",now) & " " & EndTime)
						
                    Else    '日をまたいだ時
						
						dateFr = cdate(DatePart("yyyy",now) & "/" & DatePart("m",now) & "/" & DatePart("d",now) & " " & StartTime)
						dateFr = dateadd("d",-1,dateFr)
						dateTo = cdate(DatePart("yyyy",now) & "/" & DatePart("m",now) & "/" & DatePart("d",now) & " " & EndTime)
						
                    End If
                    
                    outWorkTime(wIndex + 1) = outWorkTime(wIndex + 1) _
                                     + ((CCur(dateTo - dateFr) * 1440) \ 60) _
                                     + (((CCur(dateTo - dateFr) * 1440) Mod 60) / 60)
                    
                    StartTime = EndTime
                    '四捨五入
                    If outWorkTime(wIndex + 1) <> 0 Then
   						outWorkTime(wIndex + 1) = cfRoundNumber(2,outWorkTime(wIndex + 1) * 10000) / 10000
                    End If
                Else
                    cfGetJinkenhi = SQL_NG
                    Exit Function
                End If
            Loop
        End If
    End If
    
    '休憩時間の取得
    i = 2
    j = 3
    
    for i = 2 to 6 step 2
		
		if Trim(xTime(i)) <> "" and Trim(xTime(i + 1)) <> "" then
		
        If Trim(inTanTime(TankaIdx(0))) = "" Then          '単価1開始時間のデータがなければ単価は基本単価
            If xTime(i) <= xTime(j) Then
				
				dateFr = cdate(DatePart("yyyy",now) & "/" & DatePart("m",now) & "/" & DatePart("d",now) & " " & xTime(i))
				dateTo = cdate(DatePart("yyyy",now) & "/" & DatePart("m",now) & "/" & DatePart("d",now) & " " & xTime(j))
				
            Else    '日をまたいだ時
				
				dateFr = cdate(DatePart("yyyy",now) & "/" & DatePart("m",now) & "/" & DatePart("d",now) & " " & xTime(i))
				dateFr = dateadd("d",-1,dateFr)
				dateTo = cdate(DatePart("yyyy",now) & "/" & DatePart("m",now) & "/" & DatePart("d",now) & " " & xTime(j))
				
            End If
            xRestTime(0) = xRestTime(0) _
                        + ((CCur(dateTo - dateFr) * 1440) \ 60) _
                        + (((CCur(dateTo - dateFr) * 1440) Mod 60) / 60)	
            '四捨五入
            If xRestTime(0) <> 0 Then
				xRestTime(0) = cfRoundNumber(2,xRestTime(0) * 10000) / 10000
            End If
        Else
            If Trim(inTanTime(TankaIdx(1))) = "" Then      '単価2開始時間のデータがなければ単価は単価1
                If xTime(i) <= xTime(j) Then
					
					dateFr = cdate(DatePart("yyyy",now) & "/" & DatePart("m",now) & "/" & DatePart("d",now) & " " & xTime(i))
					dateTo = cdate(DatePart("yyyy",now) & "/" & DatePart("m",now) & "/" & DatePart("d",now) & " " & xTime(j))
				
                Else    '日をまたいだ時
					
					dateFr = cdate(DatePart("yyyy",now) & "/" & DatePart("m",now) & "/" & DatePart("d",now) & " " & xTime(i))
					dateFr = dateadd("d",-1,dateFr)
					dateTo = cdate(DatePart("yyyy",now) & "/" & DatePart("m",now) & "/" & DatePart("d",now) & " " & xTime(j))
                    
                End If
                
                xRestTime(1) = xRestTime(1) _
                            + ((CCur(dateTo - dateFr) * 1440) \ 60) _
                            + (((CCur(dateTo - dateFr) * 1440) Mod 60) / 60)
                
                '四捨五入
                If xRestTime(1) <> 0 Then
					xRestTime(1) = cfRoundNumber(2,xRestTime(1) * 10000) / 10000
                End If
            Else
                
                StartTime = xTime(i)
                EndTime = ""
                Do Until xTime(j) = EndTime
                    If cfGetKinmuH(TankaIdx, inTanTime, StartTime, xTime(j), EndTime, wIndex) = True Then
                        If StartTime <= EndTime Then
							
							dateFr = cdate(DatePart("yyyy",now) & "/" & DatePart("m",now) & "/" & DatePart("d",now) & " " & StartTime)
							dateTo = cdate(DatePart("yyyy",now) & "/" & DatePart("m",now) & "/" & DatePart("d",now) & " " & EndTime)
                            
                        Else    '日をまたいだ時
							
							dateFr = cdate(DatePart("yyyy",now) & "/" & DatePart("m",now) & "/" & DatePart("d",now) & " " & StartTime)
							dateFr = dateadd("d",-1,dateFr)
							dateTo = cdate(DatePart("yyyy",now) & "/" & DatePart("m",now) & "/" & DatePart("d",now) & " " & EndTime)
                            
                        End If
                        
						xRestTime(wIndex + 1) = xRestTime(wIndex + 1) _
						                 + ((CCur(dateTo - dateFr) * 1440) \ 60) _
						                 + (((CCur(dateTo - dateFr) * 1440) Mod 60) / 60)
                        
                        StartTime = EndTime
                        '四捨五入
                        If xRestTime(wIndex + 1) <> 0 Then
							xRestTime(wIndex + 1) = cfRoundNumber(2,xRestTime(wIndex + 1) * 10000) / 10000
                        End If
                    Else
                        cfGetJinkenhi = SQL_NG
                        Exit Function
                    End If
                Loop
            End If
        End If
        
        end if
        
        j = j + 2
    next
    
    '単価時間帯毎の実労働時間ｾｯﾄ
    for i = 0 To 4
		if outWorkTime(i) - xRestTime(i) >= 0 then
			outWorkTime(i) = outWorkTime(i) - xRestTime(i)
		end if
	next
	'実働時間ｾｯﾄ
    Jitudo = outWorkTime(0) + outWorkTime(1) + outWorkTime(2) + outWorkTime(3) + outWorkTime(4) 
        
    '人件費の取得
    outJinkenhi = 0
    For i = 1 To 4
        If Trim(inTanTime(TankaIdx(i - 1))) = "" Then
            If i = 1 Then
                outJinkenhi = inTanka(0) * (outWorkTime(0))
            End If
            Exit For
        Else
            outJinkenhi = outJinkenhi + inTanka(i - 1) * (outWorkTime(i))
        End If
    Next
    
    '残業時間取得
    '---------------------------------------------------------------
    '引数:応援開始時間,応援終了時間
    '     休憩1開始時間,休憩1終了時間～休憩3開始時間,休憩3終了時間
    '     出勤時間,退勤時間
    '---------------------------------------------------------------
    outZangyo = cfGetZangyo(inTime(0),inTime(1), _
			inTime(2),inTime(3),inTime(4),inTime(5),inTime(6),inTime(7), _
			inTime_ST(0),inTime_ST(1),inKihonKinmu,1,inTanTime)
    
    outJinkenhi = outJinkenhi + (inTanka(4) * outZangyo)

    '人件費まるめ処理
    If inMarume = 0 Then
		outJinkenhi = cfRoundNumber(inKinHasu,outJinkenhi)
    End If

    cfGetJinkenhi = SQL_SUCCESS

End Function


Function cfRoundTime(apstrTime, apstrRnd, apintFlg)
'************************************************************************
'*  関数名　　: cfRoundTime
'*  版数　　　: 001
'*  機能概要　: 時間丸め処理
'*  引数　　　: apstrTime:丸める時間(hh:mm), apstrRnd:丸め単位, apintFlg:丸め方向(0:切上, 1:切捨)
'*  戻り値　　: 丸めた時間(hh:mm)
'*  備考　　　:
'*  更新履歴　: 2010/11/22 Ver 001 版数を001とする  by 土井
'************************************************************************
Dim xHour
Dim xMin
Dim xIdx
Dim xCounter
Dim xTemp
Dim xStartTemp

on error resume next

    cfRoundTime = ""
	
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
            cfRoundTime = ""
            Exit Function
        Case 1, 2
            apstrTime = apstrTime & ":00"
        Case 3
            apstrTime = "0" & Left(apstrTime, 1) & ":" & Right(apstrTime, 2)
        Case 4
            apstrTime = Left(apstrTime, 2) & ":" & Right(apstrTime, 2)
        Case else
            cfRoundTime = ""
            Exit Function
        End Select
    End If
    
    xTemp = Format(apstrTime, "hh:nn")
    xHour = CInt(Left(apstrTime, 2))
    xMin = CInt(Right(apstrTime, 2))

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
    
    cfRoundTime = Right("00" & xHour, 2) & ":" & Right("00" & xMin, 2)    '戻り値セット
    
End Function

Sub cfChangeTime(apstrTimeRecTime, apstrInputTime, apUpdFlg1, apUpdFlg2)
'************************************************************************
'*  関数名　　: cfChangeTime
'*  版数　　　: 001
'*  機能概要　: 打刻丸め時間と入力時間のデータチェック
'*  引数　　　: apstrTimeRecTime:打刻時間, apstrInputTime:入力時間
'*  　　　　　: apUpdFlg1:打刻(まるめ)と入力時間が異なる場合=1を返す
'*  　　　　　: apUpdFlg2:入力時間があるが打刻が無い場合=1を返す
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/11/22 Ver 001 版数を001とする  by 土井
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

%>
