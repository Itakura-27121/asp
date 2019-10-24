<!-- vbs_clsTankaTimeSetting.asp Rev 15.11.12 -->
<%

Class clsTankaTimeSetting
'************************************************************************
'*  クラス名	: clsTankaTimeSetting
'*  機能概要	: 単価時間設定クラス
'*  備考		: 
'*  更新履歴	: Rev 2011/12/12 新規作成 by 鈴木
'*              : Rev 15.11.12   №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************	
	
	'------------------------------------------------------------
	' メンバ
	'------------------------------------------------------------
	Public TankaStartTime(3)	'[単価1～4]単価開始時間
	Public TankaUPSettei(3)		'[単価1～4]単価UP設定(額面orUP率)
	Public TankaUPKubun(3)		'[単価1～4]単価UP設定区分(0:金額, 1:UP率)
	Public ShinyaKubun(3)		'[単価1～4]深夜区分(1:深夜)
	Public ZangyoUPSettei		'残業UP設定(額面orUP率)
	Public ZangyoUPKubun		'残業UP設定区分(0:金額, 1:UP率)
	Public BaseTankaUPSettei	'基本単価UP設定(額面orUP率)
	Public BaseTankaUPKubun		'基本単価UP設定区分(0:金額, 1:UP率)
	Public TokuteiUPKubun		'特定単価UP区分(0:適用しない, 1:適用) ※社員マスタの単価1～4に入力がある場合に基本単価UP設定を適用するかどうか
	
	'------------------------------------------------------------
	' メソッド
	'------------------------------------------------------------
	Function GetTankaTimeSetting(xSessionId, xCreateDate, xKigyoCd, xTenpoCd, xYMD, xDBFlag)
		'************************************************************************
		'*  関数名		: Function GetTankaTimeSetting() 
		'*  機能概要	: 単価時間設定を取得
		'*  引数		: xSessionId      : セッションID
		'*				: xCreateDate     : 作成日時
		'*				: xKigyoCd        : 企業CD
		'*				: xTenpoCd        : 店舗CD
		'*				: xYMD            : 年月日
		'*				: xDBFlag         : DB接続ﾌﾗｸﾞ(False:接続しない、True:接続する)
		'*  戻り値		: SQL_SUCCESS, SQL_NG, SQL_DATA_NONE
		'*  備考		: 
		'*  更新履歴	: Rev 11.12.12 新規作成 by 鈴木
        '*              : Rev 15.11.12 №15_053 勤怠強制更新対応 by 佐藤
		'************************************************************************
		Dim xIdx
		Dim xSql
		Dim xTempCnt
		Dim xTempTbl()
        Dim xResultCode
		
		GetTankaTimeSetting = SQL_NG
		
		'------------------------------------------------------------
		' 単価時間設定を取得
		'------------------------------------------------------------
		xSql = ""
		xSql = xSql & "SELECT 単価1開始時間"
		xSql = xSql & "     , 単価1UP設定"
		xSql = xSql & "     , 単価1UP設定区分"
		xSql = xSql & "     , 深夜区分1"
		xSql = xSql & "     , 単価2開始時間"
		xSql = xSql & "     , 単価2UP設定"
		xSql = xSql & "     , 単価2UP設定区分"
		xSql = xSql & "     , 深夜区分2"
		xSql = xSql & "     , 単価3開始時間"
		xSql = xSql & "     , 単価3UP設定"
		xSql = xSql & "     , 単価3UP設定区分"
		xSql = xSql & "     , 深夜区分3"
		xSql = xSql & "     , 単価4開始時間"
		xSql = xSql & "     , 単価4UP設定"
		xSql = xSql & "     , 単価4UP設定区分"
		xSql = xSql & "     , 深夜区分4"
		xSql = xSql & "     , 残業UP設定"
		xSql = xSql & "     , 残業UP設定区分"
		xSql = xSql & "     , 基本単価UP設定"
		xSql = xSql & "     , 基本単価UP設定区分"
		xSql = xSql & "     , 特定単価UP区分"
		xSql = xSql & "  FROM WM_単価時間設定"
		xSql = xSql & " WHERE SESSIONID = '" & xSessionId & "'"
		xSql = xSql & "   AND 作成日時  = '" & xCreateDate & "'"
		xSql = xSql & "   AND 企業CD    =  " & xKigyoCd
		xSql = xSql & "   AND 店舗CD    =  " & xTenpoCd
		xSql = xSql & "   AND 年月日    = '" & xYMD & "'"

		'SQL実行
	    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xTempCnt, xTempTbl, "GetTankaTimeSetting(vbs_clsTankaTimeSetting.asp)", SESSION("PROCID"), False)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case SQL_DATA_NONE
            GetTankaTimeSetting = SQL_DATA_NONE
            Exit Function
        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
                apblnRetryPossible_tb = True
            Else
                apblnRetryPossible_tb = False
            End If
            Exit Function
        End Select


		'取得値を変数に格納
		For xIdx = 0 To 3
			TankaStartTime(xIdx) = cfKintaiCommon_CStr(xTempTbl( 0 + (xIdx * 4), 0))
			TankaUPSettei(xIdx)  = cfKintaiCommon_CStr(xTempTbl( 1 + (xIdx * 4), 0))
			TankaUPKubun(xIdx)   = cfKintaiCommon_CStr(xTempTbl( 2 + (xIdx * 4), 0))
			ShinyaKubun(xIdx)    = cfKintaiCommon_CStr(xTempTbl( 3 + (xIdx * 4), 0))
		Next
		ZangyoUPSettei    = cfKintaiCommon_CStr(xTempTbl(16, 0))
		ZangyoUPKubun     = cfKintaiCommon_CStr(xTempTbl(17, 0))
		BaseTankaUPSettei = cfKintaiCommon_CStr(xTempTbl(18, 0))
		BaseTankaUPKubun  = cfKintaiCommon_CStr(xTempTbl(19, 0))
		TokuteiUPKubun    = cfKintaiCommon_CStr(xTempTbl(20, 0))
		
		'正常終了
		GetTankaTimeSetting = SQL_SUCCESS
		
	End Function
	
	
	Function GetZangyoUpTanka(xBaseTanka)
		'************************************************************************
		'*  関数名		: Function GetZangyoUpTanka() 
		'*  機能概要	: 残業単価のUP分を取得
		'*  引数		: xBaseTanka   : 基本単価
		'*  戻り値		: 残業単価(UP分のみ)
		'*  備考		: 
		'*  更新履歴	: Rev 11.12.12 新規作成 by 鈴木
		'************************************************************************
		Dim xTempBaseTanka
		Dim xZangyoTanka
		
	On Error Resume Next
		
		GetZangyoUpTanka = 0
		'基本単価が"0" ⇒ 残業代は"0"
		If CCur(xBaseTanka) = 0 Then
			Exit Function
		End If
		xTempBaseTanka = CCur(xBaseTanka)
		'基本単価UP設定を適用
		If CStr(BaseTankaUPKubun) = "0" Then
			xTempBaseTanka = xTempBaseTanka + CCur(BaseTankaUPSettei)
		Else
			xTempBaseTanka = xTempBaseTanka * (CCur(BaseTankaUPSettei) + 1)
		End If
		'残業UP設定を適用
		If CStr(ZangyoUPKubun) = "0" Then
			xZangyoTanka = xTempBaseTanka + CCur(ZangyoUPSettei)
		Else
			xZangyoTanka = xTempBaseTanka * (CCur(ZangyoUPSettei) + 1)
		End If
		'差額を返却
		GetZangyoUpTanka = xZangyoTanka - xTempBaseTanka
		'GetZangyoUpTanka = cfKintaiCommon_RoundNumber(CInt(xKingakuHasu), xZangyoTanka - xTempBaseTanka) ← 端数処理をしない
	End Function
	
	
	Function GetTankaArray(xBaseTanka, xTanka(), xTankaUpKubun, xKingakuHasu)
		'************************************************************************
		'*  関数名		: Function GetTanka()
		'*  機能概要	: 人件費計算共通処理で利用する単価配列を取得
		'*  引数		: xBaseTanka    : 基本単価(社員マスタ)
		'*				: xTanka        : 単価1～4(社員マスタ)
		'*				: xTankaUpKubun : 単価UP区分(0:基本設定に準拠 1:単価UP適用 2:単価UP適用しない)
		'*				: xKingakuHasu  : 金額端数計算(0:切上 1:切捨 2:四捨五入)
		'*  戻り値		: 単価配列(0:単価1, 1:単価2, 2:単価3, 3:単価4, 4:残業単価UP分)
		'*  備考		: 
		'*  更新履歴	: Rev 11.12.12 新規作成 by 鈴木
		'************************************************************************
		Dim xIdx
		Dim xTempTanka
		Dim xOutTanka(4)
		
	On Error Resume Next
		
		'変数初期化
		For xIdx = 0 To 4
			xOutTanka(xIdx) = 0
		Next
		
		'単価1～4を取得
		If (xTanka(0) = "0") And (xTanka(1) = "0") And (xTanka(2) = "0") And (xTanka(3) = "0") Then
			'従業員別特定単価設定が存在しない場合 ⇒ 基本単価を元に各時間帯のUP設定から計算
			If CCur(xBaseTanka) <> 0 Then
				'時間帯別に単価を計算
				For xIdx = 0 To 3
					'基本単価をセット
					xTempTanka = CCur(xBaseTanka)
					'基本単価UP設定を適用
					If CStr(BaseTankaUPKubun) = "0" Then
						xTempTanka = xTempTanka + CCur(BaseTankaUPSettei)
					Else
						xTempTanka = xTempTanka * (CCur(BaseTankaUPSettei) + 1)
					End If
					'単価UP設定を適用
					If TankaUPKubun(xIdx) = "0" Then
						xTempTanka = xTempTanka + CCur(TankaUPSettei(xIdx))
					Else
						xTempTanka = xTempTanka * (CCur(TankaUPSettei(xIdx)) + 1)
					End If
					'端数処理 ※端数処理はしない!
					'xOutTanka(xIdx) = cfKintaiCommon_RoundNumber(CInt(xKingakuHasu), xTempTanka)
					xOutTanka(xIdx) = xTempTanka
				Next
			End If
		Else
			'従業員別特定単価設定が存在する場合 ⇒ 各時間帯のUP設定は無視
			If (xTankaUpKubun = "1") Or (xTankaUpKubun = "0" And TokuteiUPKubun = "1") Then
				'単価UP区分が適用 OR 単価UP区分が基本設定に準拠かつ特定単価UP区分が適用する の場合
				' ⇒ 基本単価UP設定を適用する
				For xIdx = 0 To 3
					xTempTanka = CCur(xTanka(xIdx))
					If xTempTanka <> 0 Then
						If CStr(BaseTankaUPKubun) = "0" Then
							xTempTanka = xTempTanka + CCur(BaseTankaUPSettei)
						Else
							xTempTanka = xTempTanka * (CCur(BaseTankaUPSettei) + 1)
						End If
					End If
					'端数処理 ※端数処理はしない!
					'xOutTanka(xIdx) = cfKintaiCommon_RoundNumber(CInt(xKingakuHasu), xTempTanka)
					xOutTanka(xIdx) = xTempTanka
				Next
			Else
				For xIdx = 0 To 3
					xOutTanka(xIdx) = CCur(xTanka(xIdx))
				Next
			End If
		End If
		
		'残業単価UP分を取得
		xOutTanka(4) = GetZangyoUpTanka(xBaseTanka)
		
		'正常終了
		GetTankaArray = xOutTanka
		
	End Function
	
	
	Function GetShinyaWorkTime(xWorkTime1, xWorkTime2, xWorkTime3, xWorkTime4)
		'************************************************************************
		'*  関数名		: Function GetShinyaWorkTime()
		'*  機能概要	: 深夜勤務時間を取得
		'*  引数		: xWorkTime1 : 単価1時間帯の勤務時間
		'*				: xWorkTime2 : 単価2時間帯の勤務時間
		'*				: xWorkTime3 : 単価3時間帯の勤務時間
		'*				: xWorkTime4 : 単価4時間帯の勤務時間
		'*  戻り値		: 深夜勤務時間
		'*  備考		: 
		'*  更新履歴	: Rev 11.12.12 新規作成 by 鈴木
		'************************************************************************
		Dim xTime
	On Error Resume Next
		xTime = 0
		If CStr(ShinyaKubun(0)) = "1" Then xTime = xTime + xWorkTime1
		If CStr(ShinyaKubun(1)) = "1" Then xTime = xTime + xWorkTime2
		If CStr(ShinyaKubun(2)) = "1" Then xTime = xTime + xWorkTime3
		If CStr(ShinyaKubun(3)) = "1" Then xTime = xTime + xWorkTime4
		GetShinyaWorkTime = xTime
	End Function
	
End Class


%>
