<!-- vbs_kintai_data_update_kin.asp Rev 17.9.12 -->
<%

Dim vbs_kintai_data_update_kin_DeadLockFlag

Function cfKintaiDataUpdate_Kintai()
'************************************************************************
'*  関数名　　: Function cfKintaiDataUpdate_Kintai() 
'*  機能概要　: 勤怠データ更新共通処理(勤怠実テーブル更新)
'*  引数　　　: 無し
'*  戻り値　　: 処理結果コード
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.12 新規作成 by 鈴木
'*            : Rev 12.6.25 デッドロック対策 by 鈴木
'*            : Rev 15.3.24  出勤時間まるめ分<>退勤時間まるめ分の場合、B_勤怠修正F.修正ﾌﾗｸﾞが不正になる不具合を修正 by 田坂
'*            : Rev 15.4.8   エラーログ出力関数呼び出し時の不具合(引数不足)対応 by 福岡
'*            : Rev 15.6.25  応援交通費対応 勤怠ｻﾌﾞ更新処理条件追加 by 田中
'*            : Rev 15.11.12 №15_053 勤怠強制更新対応 by 佐藤
'*            : Rev 16.2.26  デッドロック時のリトライがされなくなっているバグ対応 by 鈴木
'*            : Rev 16.3.9   タイムアウトでもリトライするよう修正 by tamura
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
	Dim xKigyoIdx
	Dim xKigyoTbl()
	Dim xShainIdx
	Dim xShainTbl()
	Dim xYMDIdx
	Dim xYMDTbl()
	Dim objBASP
	
    Dim xResultCode
	
	cfKintaiDataUpdate_Kintai = G_CON_TB_RETURN_VAL_DB_ERROR
	
	
	'------------------------------------------------------------
	' ワークテーブルの削除処理を実行
	'------------------------------------------------------------
	xSql = ""
	xSql = xSql & "DELETE "
	xSql = xSql & "  FROM ___TABLE___"
	xSql = xSql & " WHERE SESSIONID = '" & agstrArgument_SessionId & "'"
	xSql = xSql & "   AND 作成日時 = '" & agstrArgument_CreateDate & "'"

    xResultCode = cfExecuteSql_CPT(Replace(xSql, "___TABLE___", "WB_共通_勤怠F"), Nothing, xTempCnt, "cfKintaiDataUpdate_Kintai(vbs_kintai_data_update_kin.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            cfKintaiDataUpdate_Kintai = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            cfKintaiDataUpdate_Kintai = G_CON_RESULT_CODE_NG
	End If
		Exit Function
    End Select

    xResultCode = cfExecuteSql_CPT(Replace(xSql, "___TABLE___", "WB_共通_応援F"), Nothing, xTempCnt, "cfKintaiDataUpdate_Kintai(vbs_kintai_data_update_kin.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            cfKintaiDataUpdate_Kintai = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            cfKintaiDataUpdate_Kintai = G_CON_RESULT_CODE_NG
	End If
		Exit Function
    End Select

    xResultCode = cfExecuteSql_CPT(Replace(xSql, "___TABLE___", "WB_共通_勤怠ｻﾌﾞF"), Nothing, xTempCnt, "cfKintaiDataUpdate_Kintai(vbs_kintai_data_update_kin.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            cfKintaiDataUpdate_Kintai = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            cfKintaiDataUpdate_Kintai = G_CON_RESULT_CODE_NG
	End If
		Exit Function
    End Select

    xResultCode = cfExecuteSql_CPT(Replace(xSql, "___TABLE___", "WB_共通_勤怠修正F"), Nothing, xTempCnt, "cfKintaiDataUpdate_Kintai(vbs_kintai_data_update_kin.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            cfKintaiDataUpdate_Kintai = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            cfKintaiDataUpdate_Kintai = G_CON_RESULT_CODE_NG
	End If
		Exit Function
    End Select

    xResultCode = cfExecuteSql_CPT(Replace(xSql, "___TABLE___", "WB_共通_勤怠人件費F"), Nothing, xTempCnt, "cfKintaiDataUpdate_Kintai(vbs_kintai_data_update_kin.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            cfKintaiDataUpdate_Kintai = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            cfKintaiDataUpdate_Kintai = G_CON_RESULT_CODE_NG
	End If
        Exit Function
    End Select	
	
	

	'------------------------------------------------------------
	' WB_勤怠ﾃﾞｰﾀ更新Fクラスに抽出条件値をセット
	'------------------------------------------------------------
	Call agclsWBKintaiDataKoushinF.SetTargetInfo(agstrArgument_SessionId _
												, agstrArgument_CreateDate _
												, agstrArgument_KigyoCd _
												, agstrArgument_ShainCd _
												, agstrArgument_YMD)
	
	
	'------------------------------------------------------------
	' 勤怠締済みかどうかチェック
	'------------------------------------------------------------
	If Not agclsWBKintaiDataKoushinF.IsNotShimeZumi() Then
		Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Kintai(vbs_kintai_data_update_kin.asp):締済みのため処理不可", "Error", SESSION("PROCID"))
		cfKintaiDataUpdate_Kintai = G_CON_TB_RETURN_VAL_SHIME_ZUMI
		Exit Function
	End If
	
	
	'------------------------------------------------------------
	' 勤怠確認済みかどうかチェック
	'------------------------------------------------------------
	If Not agclsWBKintaiDataKoushinF.IsNotKakuninZumi() Then
		Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Kintai(vbs_kintai_data_update_kin.asp):確認済みのため処理不可", "Error", SESSION("PROCID"))
		cfKintaiDataUpdate_Kintai = G_CON_TB_RETURN_VAL_KAKUNINZUMI
		Exit Function
	End If
	
	
	'------------------------------------------------------------
	' 勤怠データの存在チェック
	'------------------------------------------------------------
	If Not agclsWBKintaiDataKoushinF.IsExistsKintaiData() Then
		Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Kintai(vbs_kintai_data_update_kin.asp):勤怠データが存在しないため処理不可", "Error", SESSION("PROCID"))
		cfKintaiDataUpdate_Kintai = G_CON_TB_RETURN_VAL_NODATA
		Exit Function
	End If
	
	'------------------------------------------------------------
	' 応援データ重複チェック
	'------------------------------------------------------------
	If Not agclsWBKintaiDataKoushinF.IsNotOverlapOuen() Then
		Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Kintai(vbs_kintai_data_update_kin.asp):応援データ重複のため処理不可", "Error", SESSION("PROCID"))
		cfKintaiDataUpdate_Kintai = G_CON_TB_RETURN_VAL_OUEN_OVERLAP
		Exit Function
	End If
	
	'------------------------------------------------------------
	' 企業・社員・年月日ごとにループしながらワークデータ登録
	'------------------------------------------------------------
	'処理対象企業リスト取得
	If Not agclsWBKintaiDataKoushinF.GetKigyoList(xKigyoTbl) Then
		Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Kintai(vbs_kintai_data_update_kin.asp):処理対象企業リスト取得処理エラー", "Error", SESSION("PROCID"))
	    If (apblnRetryPossible_tb) Then
            cfKintaiDataUpdate_Kintai = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            cfKintaiDataUpdate_Kintai = G_CON_RESULT_CODE_NG
	End If
        Exit Function
    End If

	'▼▼▼▼▼▼▼▼▼▼ 企業ループ開始 ▼▼▼▼▼▼▼▼▼▼
	For xKigyoIdx = 0 To UBound(xKigyoTbl)
		
		'処理対象社員リスト取得
		If Not agclsWBKintaiDataKoushinF.GetShainList(xKigyoTbl(xKigyoIdx), xShainTbl) Then
			Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Kintai(vbs_kintai_data_update_kin.asp):処理対象社員リスト取得処理エラー", "Error", SESSION("PROCID"))
	        If (apblnRetryPossible_tb) Then
                cfKintaiDataUpdate_Kintai = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                cfKintaiDataUpdate_Kintai = G_CON_RESULT_CODE_NG
		End If
	        Exit Function	
        End If
			
		'▽▽▽▽▽▽▽▽▽▽ 社員ループ開始 ▽▽▽▽▽▽▽▽▽▽
		For xShainIdx = 0 To UBound(xShainTbl)
			
			'社員情報取得
			Select Case agclsShainSetting.GetShainSetting(xKigyoTbl(xKigyoIdx), xShainTbl(xShainIdx))
                Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
					Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Kintai(vbs_kintai_data_update_kin.asp):社員情報取得エラー（リトライ可）:" & err.Description, "Error", SESSION("PROCID"))
                    cfKintaiDataUpdate_Kintai = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
					Exit Function
				Case G_CON_RESULT_CODE_NG
					Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Kintai(vbs_kintai_data_update_kin.asp):社員情報取得エラー（リトライ不可）:" & err.Description, "Error", SESSION("PROCID"))
                    cfKintaiDataUpdate_Kintai = G_CON_RESULT_CODE_NG
                    Exit Function
				Case SQL_DATA_NONE
					Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Kintai(vbs_kintai_data_update_kin.asp):社員情報なし", "Error", SESSION("PROCID"))
					Exit Function
			End Select
			
			'処理対象年月日リスト取得
			If Not agclsWBKintaiDataKoushinF.GetYMDList(xKigyoTbl(xKigyoIdx), xShainTbl(xShainIdx), xYMDTbl) Then
				Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Kintai(vbs_kintai_data_update_kin.asp):処理対象年月日リスト取得処理エラー", "Error", SESSION("PROCID"))
	            If (apblnRetryPossible_tb) Then
                    cfKintaiDataUpdate_Kintai = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
                Else
                    cfKintaiDataUpdate_Kintai = G_CON_RESULT_CODE_NG
			End If
			    Exit Function
            End If
				
			'∵∵∵∵∵∵∵∵∵∵ 年月日ループ開始 ∵∵∵∵∵∵∵∵∵∵
			For xYMDIdx = 0 To UBound(xYMDTbl)
				
				'社員情報の基準日設定
				Call agclsShainSetting.SetKijyunYMD(xYMDTbl(xYMDIdx))
				
				'ワークデータ登録処理実行
				If Not cfKintaiDataUpdate_Kintai_RegistWork(xKigyoTbl(xKigyoIdx), xShainTbl(xShainIdx), xYMDTbl(xYMDIdx)) Then
					Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Kintai(vbs_kintai_data_update_kin.asp):ワークデータ登録処理失敗", "Error", SESSION("PROCID"))
	                If (apblnRetryPossible_tb) Then
                        cfKintaiDataUpdate_Kintai = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
                    Else
                        cfKintaiDataUpdate_Kintai = G_CON_RESULT_CODE_NG
                    End If					
					Exit Function
				End If
				
			Next
			'∴∴∴∴∴∴∴∴∴∴ 年月日ループ終了 ∴∴∴∴∴∴∴∴∴∴
				
		Next
		'△△△△△△△△△△  社員ループ終了 △△△△△△△△△△

		
	Next
	'▲▲▲▲▲▲▲▲▲▲ 企業ループ終了 ▲▲▲▲▲▲▲▲▲▲

	'------------------------------------------------------------
	' 勤怠ｻﾌﾞ更新処理を実行
	'------------------------------------------------------------
	If Not cfKintaiDataUpdate_KintaiSub(agstrArgument_SessionId, agstrArgument_CreateDate) Then
		Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Kintai(vbs_kintai_data_update_kin.asp):勤怠サブ更新処理失敗", "Error", SESSION("PROCID"))
	    If (apblnRetryPossible_tb) Then
            cfKintaiDataUpdate_Kintai = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            cfKintaiDataUpdate_Kintai = G_CON_RESULT_CODE_NG
        End If	
		Exit Function
	End If
	
	
	'------------------------------------------------------------
	' 実データ登録
	'------------------------------------------------------------
	vbs_kintai_data_update_kin_DeadLockFlag = False
	For xIdx = 0 To 3
		
		'初回時 or デッドロック発生時 ⇒ 処理実行
		If (xIdx = 0) Or (vbs_kintai_data_update_kin_DeadLockFlag = True) Then
			
			'デッドロックフラグをクリア
			vbs_kintai_data_update_kin_DeadLockFlag = False
			
			'リトライの場合
			If xIdx > 0 Then
				'5秒WAIT
				Set objBASP = Server.CreateObject("BASP21")
				objBASP.Sleep 5
				Set objBASP = Nothing
				Call csOutputLogTxt(0, "cfKintaiDataUpdate_Kintai(vbs_kintai_data_update_kin.asp):リトライ開始[" & xIdx & "]回目", "Error", SESSION("PROCID"))
			End If
			
			'***** トランザクション *****
			objConn.begintrans
			
			'勤怠実データ登録処理実行
			If Not cfKintaiDataUpdate_Kintai_RegistKintai(agstrArgument_SessionId, agstrArgument_CreateDate) Then
				'処理エラー時
				'***** ロールバック *****
				objconn.rollbacktrans
				Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Kintai(vbs_kintai_data_update_kin.asp):実データ登録処理失敗", "Error", SESSION("PROCID"))
	            If (apblnRetryPossible_tb) Then
                    cfKintaiDataUpdate_Kintai = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
                Else
                    cfKintaiDataUpdate_Kintai = G_CON_RESULT_CODE_NG
                End If	
				'デッドロック以外のエラーの場合 ⇒ 処理エラー終了
				If vbs_kintai_data_update_kin_DeadLockFlag = False Then
					Exit Function
				End If
				'リトライ数オーバーの場合 ⇒ 処理エラー終了
				If xIdx >= 3 Then
					Call csOutputLogTxt(0, "cfKintaiDataUpdate_Kintai(vbs_kintai_data_update_kin.asp):リトライ可能数オーバー", "Error", SESSION("PROCID"))
					Exit Function
				End If

			Else
                err.Clear

				'処理成功時
				'***** コミット *****
				objconn.committrans
				If err <> 0 Then
					'コミット時にエラー発生の場合
					Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Kintai(vbs_kintai_data_update_kin.asp):実データ処理コミット時エラー", "Error", SESSION("PROCID"))
					Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Kintai(vbs_kintai_data_update_kin.asp):" & err.Description & "【SQL】", "Error", SESSION("PROCID"))
					Exit Function
				End If
				'リトライループから出る
				xIdx = 9
			End If
			
		End If
		
	Next
	
	'正常終了
	cfKintaiDataUpdate_Kintai = G_CON_TB_RETURN_VAL_SUCCESS
	
End Function


Function cfKintaiDataUpdate_Kintai_RegistWork(xKigyoCd, xShainCd, xYMD)
'************************************************************************
'*  関数名		: Function cfKintaiDataUpdate_Kintai_RegistWork() 
'*  機能概要	: 勤怠データ更新共通処理(勤怠実テーブル更新)のワークデータ登録処理
'*  引数		: xKigyoCd      : 企業CD
'*				: xShainCd      : 社員CD
'*				: xYMD          : 年月日
'*  戻り値		: True:成功、False:失敗
'*  備考		: 
'*  更新履歴	: Rev 11.12.12 新規作成 by 鈴木
'*              : Rev 14.5.13  休憩時間の打刻差異発生バグ修正 by 西野
'*              : Rev 15.3.24  出勤時間まるめ分<>退勤時間まるめ分の場合、B_勤怠修正F.修正ﾌﾗｸﾞが不正になる不具合を修正 by 田坂
'*              : Rev 15.6.25  応援交通費対応 勤怠ｻﾌﾞ更新処理条件追加 by 田中 ＆ 吉村
'*              : Rev 15.8.18  勤怠入力強制更新仕様変更対応で交通費調整処理強制フラグの判定追加 by 吉村
'*              : Rev 15.11.12 №15_053 勤怠強制更新対応 by 佐藤
'*              : Rev 17.9.12  No.16_070 【その他】サーバ負荷とエラー対策(s-9)・勤怠データ取得SQLのパラメータ化 by 吉村
'************************************************************************
	Dim xIdx
	Dim xJdx
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	'勤怠・応援データ格納変数
	Dim xstrKinmuKubun			'勤務区分
	Dim xarrKinmuTime(1)		'0:出勤時間, 1:退勤時間
	Dim xarrWorkTime(7)			'0:開始時間, 1:終了時間, 2:休憩1開始時間, 3:休憩1終了時間, 4:休憩2開始時間, 5:休憩2終了時間, 6:休憩3開始時間, 7:休憩3終了時間
	Dim xarrDakokuTime(7)		'0:打刻出勤時間, 1:打刻退勤時間, 2:打刻休憩1開始時間, 3:打刻休憩1終了時間, 4:打刻休憩2開始時間, 5:打刻休憩2終了時間, 6:打刻休憩3開始時間, 7:打刻休憩3終了時間
	Dim xarrRestMarumeTime(5)   '0:打刻休憩1開始時間, 1:打刻休憩1終了時間, 2:打刻休憩2開始時間, 3:打刻休憩2終了時間, 4:打刻休憩3開始時間, 5:打刻休憩3終了時間 (Rev 14.5.13)
	Dim xarrCount(2)			'0:カウント1, 1:カウント2, 2:カウント3
	Dim xstrJiTenpoCd			'自店舗CD
	Dim xstrJiBushoCd			'自店舗の部署CD
	Dim xstrJiGyotaiCd			'自店舗の業態CD
	Dim xstrJiFcOwnerKigyoCd	'自店舗のFCｵｰﾅｰ企業CD
	Dim xstrKakuninFlag			'確認ﾌﾗｸﾞ
	Dim xstrKubunShubetsu		'区分種別(1:休暇)
	Dim xstrOuenTenpoCd			'応援先店舗CD
	Dim xstrOuenBushoCd			'応援先店舗の部署CD
	Dim xstrOuenGyotaiCd		'応援先店舗の業態CD
	Dim xstrOuenFcOwnerKigyoCd	'応援先店舗のFCｵｰﾅｰ企業CD
	Dim xstrOuenKotsuhi			'応援交通費
	Dim xstrOuenKotsuhiShirai	'交通費支払元
	Dim xstrOuenDakokuStartTime	'打刻応援開始時間
	Dim xstrOuenDakokuEndTime	'打刻応援終了時間
	Dim xstrShiftStartTime		'ｼﾌﾄ開始時間

    Dim xstrKotsuhiHenkoFlg	            '交通費変更フラグ
    Dim xstrOuenKotsuhiHenkoFlg	        '応援交通費変更フラグ
    Dim xstrOuenKotsuhiShiraiHenkoFlg	'交通費支払元変更フラグ

	'人件費データ格納変数
	Dim xJinkenhi				'人件費
	Dim xZangyoTime				'残業時間
	Dim xarrKeisanTime(4)		'0:単価1勤務時間, 1:単価2勤務時間, 2:単価3勤務時間, 3:単価4勤務時間
	Dim xarrZangyoTime(4)		'0:単価1残業時間, 1:単価2残業時間, 2:単価3残業時間, 3:単価4残業時間
	'その他データ保持
	Dim xJiKinmuSum				'自店舗総勤務時間
	Dim xTaKinmuSum				'他店舗総勤務時間
	Dim xReigaiFlag				'例外データフラグ
	Dim xKintaiShuseiFlag		'勤怠修正フラグ
	Dim xNoDakokuFlag			'打刻無しフラグ
	
	Dim xResultCode
	
	cfKintaiDataUpdate_Kintai_RegistWork = False
	
	'------------------------------------------------------------
	' 変数初期化
	'------------------------------------------------------------
	xJinkenhi         = 0
	xZangyoTime       = 0
	For xIdx = 0 To 4
		xarrKeisanTime(xIdx) = 0
		xarrZangyoTime(xIdx) = 0
	Next
	xJiKinmuSum       = 0
	xTaKinmuSum       = 0
	xReigaiFlag       = False
	xKintaiShuseiFlag = 0
	xNoDakokuFlag     = 0
	
	
	
	'------------------------------------------------------------
	' 処理対象データが例外データかどうか判断
	'------------------------------------------------------------
	If Not agclsWBKintaiDataKoushinF.IsNotReigaiData(xKigyoCd, xShainCd, xYMD, agclsShainSetting.DateChangeTime) Then
		'例外データの場合 ⇒ 例外データフラグを立てる
		xReigaiFlag = True
	End If
	
	'------------------------------------------------------------
	' 勤怠データを取得
	'------------------------------------------------------------
    Set xParameterList = New ParameterList
	xSql = ""
	xSql = xSql & "SELECT WB_勤怠ﾃﾞｰﾀ更新F.出勤時間"
	xSql = xSql & "     , WB_勤怠ﾃﾞｰﾀ更新F.退勤時間"
	For xIdx = 1 To 3
		xSql = xSql & "     , IsNull(WB_勤怠ﾃﾞｰﾀ更新F.休憩" & xIdx & "開始時間, '')"
		xSql = xSql & "     , IsNull(WB_勤怠ﾃﾞｰﾀ更新F.休憩" & xIdx & "終了時間, '')"
	Next
	xSql = xSql & "     , IsNull(WB_勤怠ﾃﾞｰﾀ更新F.打刻出勤時間, '')"
	xSql = xSql & "     , IsNull(WB_勤怠ﾃﾞｰﾀ更新F.打刻退勤時間, '')"
	For xIdx = 1 To 3
		xSql = xSql & "     , IsNull(WB_勤怠ﾃﾞｰﾀ更新F.打刻休憩" & xIdx & "開始時間, '')"
		xSql = xSql & "     , IsNull(WB_勤怠ﾃﾞｰﾀ更新F.打刻休憩" & xIdx & "終了時間, '')"
	Next
	For xIdx = 1 To 3
		xSql = xSql & "     , IsNull(WB_勤怠ﾃﾞｰﾀ更新F.カウント" & xIdx & ", 0)"
	Next
	xSql = xSql & "     , WB_勤怠ﾃﾞｰﾀ更新F.店舗CD"
	xSql = xSql & "     , WB_勤怠ﾃﾞｰﾀ更新F.部署CD"
	xSql = xSql & "     , WB_勤怠ﾃﾞｰﾀ更新F.業態CD"
	xSql = xSql & "     , WB_勤怠ﾃﾞｰﾀ更新F.FCｵｰﾅｰ企業CD"
	xSql = xSql & "     , IsNull(VM_勤怠基本勤務区分設定.区分, 0)"
	xSql = xSql & "     , WB_勤怠ﾃﾞｰﾀ更新F.確認ﾌﾗｸﾞ"
	xSql = xSql & "     , IsNull(VM_勤怠基本勤務区分設定.種別, 0)"
	xSql = xSql & "     , IsNull(E_人員配置F.出勤時間, '') AS ｼﾌﾄ開始時間"
	xSql = xSql & "     , IsNull(WB_勤怠ﾃﾞｰﾀ更新F.交通費変更フラグ, 0) AS 交通費変更フラグ"

	xSql = xSql & "  FROM WB_勤怠ﾃﾞｰﾀ更新F"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       VM_勤怠基本勤務区分設定"
	xSql = xSql & "    ON WB_勤怠ﾃﾞｰﾀ更新F.企業CD   = VM_勤怠基本勤務区分設定.企業CD"
	xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.店舗CD   = VM_勤怠基本勤務区分設定.店舗CD"
	xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.勤務区分 = VM_勤怠基本勤務区分設定.区分"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT TOP 1 企業CD, 社員CD, 年月日, 出勤時間"
	xSql = xSql & "          FROM E_人員配置F"
	xSql = xSql & "         WHERE 企業CD = ?"
	xSql = xSql & "           AND 社員CD = ?"
	xSql = xSql & "           AND 年月日 = ?"
	xSql = xSql & "         ORDER BY"
	xSql = xSql & "               CASE WHEN ? > 出勤時間 THEN 'a' + 出勤時間 ELSE 出勤時間 END"
    Call xParameterList.AddNumeric(xKigyoCd, 8, 0)          '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(xShainCd, 8, 0)          '社員CD, numeric(8, 0)
    Call xParameterList.AddVarchar(xYMD, 10)                '年月日, varchar(10)
    Call xParameterList.AddVarchar(agclsShainSetting.DateChangeTime, 5)         '出勤時間, varchar(5)
	xSql = xSql & "       ) E_人員配置F"
	xSql = xSql & "    ON WB_勤怠ﾃﾞｰﾀ更新F.企業CD = E_人員配置F.企業CD"
	xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.社員CD = E_人員配置F.社員CD"
	xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.年月日 = E_人員配置F.年月日"
    xSql = xSql & " WHERE WB_勤怠ﾃﾞｰﾀ更新F.SESSIONID = '" & agclsWBKintaiDataKoushinF.SessionId & "'"   '←あえてパラメータ化しない
    xSql = xSql & " AND WB_勤怠ﾃﾞｰﾀ更新F.作成日時 = '" & agclsWBKintaiDataKoushinF.CreateDate & "'"     '←あえてパラメータ化しない
    If agclsWBKintaiDataKoushinF.KigyoCd <> "" Then
        xSql = xSql & " AND WB_勤怠ﾃﾞｰﾀ更新F.企業CD = ?"
        Call xParameterList.AddNumeric(agclsWBKintaiDataKoushinF.KigyoCd, 8, 0) '企業CD, numeric(8, 0)
    End If
    If agclsWBKintaiDataKoushinF.ShainCd <> "" Then
        xSql = xSql & " AND WB_勤怠ﾃﾞｰﾀ更新F.社員CD = ?"
        Call xParameterList.AddNumeric(agclsWBKintaiDataKoushinF.ShainCd, 8, 0) '社員CD, numeric(8, 0)
    End If
    If agclsWBKintaiDataKoushinF.YMD <> "" Then
        xSql = xSql & " AND WB_勤怠ﾃﾞｰﾀ更新F.年月日 = ?"
        Call xParameterList.AddVarchar(agclsWBKintaiDataKoushinF.YMD, 10)       '年月日, varchar(10)
    End If
    xSql = xSql & " AND WB_勤怠ﾃﾞｰﾀ更新F.対象ﾌﾗｸﾞ = 1 "
    xSql = xSql & " AND WB_勤怠ﾃﾞｰﾀ更新F.企業CD   = ?"
    xSql = xSql & " AND WB_勤怠ﾃﾞｰﾀ更新F.社員CD   = ?"
    xSql = xSql & " AND WB_勤怠ﾃﾞｰﾀ更新F.年月日   = ?"
    xSql = xSql & " AND WB_勤怠ﾃﾞｰﾀ更新F.応援ﾌﾗｸﾞ = 0"
    Call xParameterList.AddNumeric(xKigyoCd, 8, 0)          '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(xShainCd, 8, 0)          '社員CD, numeric(8, 0)
    Call xParameterList.AddVarchar(xYMD, 10)                '年月日, varchar(10)
    xParameterList.RecompileOption = G_CON_RECOMPILE_NONE   '性能改善期待でRECOMPILE無し
    'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "cfKintaiDataUpdate_Kintai_RegistWork(vbs_kintai_data_update_kin.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apblnRetryPossible_tb = True
        Else
            apblnRetryPossible_tb = False
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing



	'取得データを変数に格納
	xarrKinmuTime(0)     = xTempTbl( 0, 0)
	xarrKinmuTime(1)     = xTempTbl( 1, 0)
	For xIdx = 0 To 7
		xarrWorkTime(xIdx) = xTempTbl(xIdx, 0)
	Next
	For xIdx = 0 To 7
		xarrDakokuTime(xIdx) = xTempTbl(xIdx + 8, 0)
	Next
	For xIdx = 0 To 2
		xarrCount(xIdx) = xTempTbl(xIdx + 16, 0)
	Next
	xstrJiTenpoCd        = xTempTbl(19, 0)
	xstrJiBushoCd        = xTempTbl(20, 0)
	xstrJiGyotaiCd       = xTempTbl(21, 0)
	xstrJiFcOwnerKigyoCd = xTempTbl(22, 0)
	xstrKinmuKubun       = xTempTbl(23, 0)
	xstrKakuninFlag      = xTempTbl(24, 0)
	xstrKubunShubetsu    = xTempTbl(25, 0)
	xstrShiftStartTime   = xTempTbl(26, 0)
	xstrKotsuhiHenkoFlg   = xTempTbl(27, 0)


	'自店舗の単価時間設定を取得
	Select Case agclsTankaTimeSetting.GetTankaTimeSetting(agstrArgument_SessionId, agstrArgument_CreateDate, xKigyoCd, xstrJiTenpoCd, xYMD, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Kintai_RegistWork(vbs_kintai_data_update_kin.asp):単価時間設定取得処理エラー:" & err.Description, "Error", SESSION("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
			Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Kintai_RegistWork(vbs_kintai_data_update_kin.asp):単価時間設定ワーク未登録", "Error", SESSION("PROCID"))
			Exit Function
	End Select
	
	
	'------------------------------------------------------------
	' 人件費計算処理実行 ※例外データでは無い場合のみ
	'------------------------------------------------------------
	If xReigaiFlag = False Then
		If Not cfKintaiCommon_GetJinkenhi(xarrKinmuTime _
										, xarrWorkTime _
										, agclsTankaTimeSetting.GetTankaArray(agclsShainSetting.BaseTanka, agclsShainSetting.TankaArray, agclsShainSetting.TankaUpKubun, agclsShainSetting.KingakuHasu) _
										, agclsTankaTimeSetting.TankaStartTime _
										, agclsShainSetting.BaseKinmuTime _
										, agclsShainSetting.JinkenhiMarume _
										, agclsShainSetting.KingakuHasu _
										, xJinkenhi _
										, xZangyoTime _
										, xarrKeisanTime) Then
			Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Kintai_RegistWork(vbs_kintai_data_update_kin.asp):人件費計算処理エラー", "Error", SESSION("PROCID"))
			Exit Function
		End If

		'時間帯別の残業時間を取得
		Call csKintaiDataUpdate_Kintai_GetZangyoTimeArray(agclsTankaTimeSetting.TankaStartTime, xarrWorkTime(2), xarrWorkTime(3), xarrWorkTime(4), xarrWorkTime(5), xarrWorkTime(6), xarrWorkTime(7), xarrKinmuTime(0), xarrKinmuTime(1), agclsShainSetting.BaseKinmuTime, xZangyoTime, xarrZangyoTime)
		'自店舗での総勤務時間を取得
		xJiKinmuSum = (xarrKeisanTime(0) + xarrKeisanTime(1) + xarrKeisanTime(2) + xarrKeisanTime(3))
	End If
	
	
	'------------------------------------------------------------
	' 『WB_共通_勤怠人件費F』にデータ登録(自店舗分)
	'------------------------------------------------------------
	xSql = ""
	xSql = xSql & "INSERT INTO WB_共通_勤怠人件費F"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 社員CD"
	xSql = xSql & "     , 年月日"
	xSql = xSql & "     , 勤怠自店舗人件費"
	For xIdx = 1 To 4
		xSql = xSql & "     , 勤怠自店舗単価" & xIdx & "時間"
		xSql = xSql & "     , 勤怠自店舗単価" & xIdx & "残業時間"
	Next
	xSql = xSql & "     , 勤怠自店舗深夜時間"
	xSql = xSql & "     , 勤怠自店舗深夜残業時間"
	xSql = xSql & ") VALUES ( "
	xSql = xSql & "       '" & agstrArgument_SessionId & "'"
	xSql = xSql & "     , '" & agstrArgument_CreateDate & "'"
	xSql = xSql & "     , " & xKigyoCd
	xSql = xSql & "     , " & xShainCd
	xSql = xSql & "     , '" & xYMD & "'"
	If xReigaiFlag = False Then
		Select Case CStr(agclsShainSetting.KyuyoKubun)
			Case "0" '月給
				xSql = xSql & "     , 0"
			Case "1" '日給
				xSql = xSql & "     , " & agclsShainSetting.Nikkyu
			Case Else '時給
				xSql = xSql & "     , " & xJinkenhi
		End Select
		For xIdx = 0 To 3
			xSql = xSql & "     , " & xarrKeisanTime(xIdx)
			xSql = xSql & "     , " & xarrZangyoTime(xIdx)
		Next
		xSql = xSql & "     , " & agclsTankaTimeSetting.GetShinyaWorkTime(xarrKeisanTime(0), xarrKeisanTime(1), xarrKeisanTime(2), xarrKeisanTime(3))
		xSql = xSql & "     , " & agclsTankaTimeSetting.GetShinyaWorkTime(xarrZangyoTime(0), xarrZangyoTime(1), xarrZangyoTime(2), xarrZangyoTime(3))
	Else
		'例外データの場合 ⇒ 勤怠時間、人件費オールゼロ
		xSql = xSql & "     , 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0"
	End If
	xSql = xSql & ")"


	'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, Nothing, xTempCnt, "cfKintaiDataUpdate_Kintai_RegistWork(vbs_kintai_data_update_kin.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apblnRetryPossible_tb = True
        Else
            apblnRetryPossible_tb = False
	End If
        Exit Function
    End Select	
	
	'------------------------------------------------------------
	' 応援データ取得
	'------------------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT WB_勤怠ﾃﾞｰﾀ更新F.出勤時間"
	xSql = xSql & "     , WB_勤怠ﾃﾞｰﾀ更新F.退勤時間"
	xSql = xSql & "     , WB_勤怠ﾃﾞｰﾀ更新F.応援先店舗CD"
	xSql = xSql & "     , WB_勤怠ﾃﾞｰﾀ更新F.応援先部署CD"
	xSql = xSql & "     , WB_勤怠ﾃﾞｰﾀ更新F.応援先業態CD"
	xSql = xSql & "     , WB_勤怠ﾃﾞｰﾀ更新F.応援先FCｵｰﾅｰ企業CD"
	xSql = xSql & "     , WB_勤怠ﾃﾞｰﾀ更新F.応援交通費"
	xSql = xSql & "     , WB_勤怠ﾃﾞｰﾀ更新F.交通費支払元"
	xSql = xSql & "     , IsNull(WB_勤怠ﾃﾞｰﾀ更新F.打刻出勤時間, '')"
	xSql = xSql & "     , IsNull(WB_勤怠ﾃﾞｰﾀ更新F.打刻退勤時間, '')"
	xSql = xSql & "     , IsNull(WB_勤怠ﾃﾞｰﾀ更新F.応援交通費変更フラグ,0)"
	xSql = xSql & "     , IsNull(WB_勤怠ﾃﾞｰﾀ更新F.交通費支払元変更フラグ,0)"
	xSql = xSql & "  FROM WB_勤怠ﾃﾞｰﾀ更新F"
	xSql = xSql & " WHERE " & agclsWBKintaiDataKoushinF.GetCommonWhereSql()
	xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.企業CD    = " & xKigyoCd
	xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.社員CD    = " & xShainCd
	xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.年月日    = '" & xYMD & "'"
	xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.応援ﾌﾗｸﾞ  = 1"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       WB_勤怠ﾃﾞｰﾀ更新F.応援先店舗CD"
	xSql = xSql & "     , WB_勤怠ﾃﾞｰﾀ更新F.出勤時間"

	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xTempCnt, xTempTbl, "cfKintaiDataUpdate_Kintai_RegistWork(vbs_kintai_data_update_kin.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
		Case SQL_SUCCESS
			'取得データを元に順次ワークデータを登録
			For xIdx = 0 To UBound(xTempTbl, 2)
				
				'取得データを変数に格納
				xarrWorkTime(0)         = xTempTbl(0, xIdx)
				xarrWorkTime(1)         = xTempTbl(1, xIdx)
				xstrOuenTenpoCd         = xTempTbl(2, xIdx)
				xstrOuenBushoCd         = xTempTbl(3, xIdx)
				xstrOuenGyotaiCd        = xTempTbl(4, xIdx)
				xstrOuenFcOwnerKigyoCd  = xTempTbl(5, xIdx)
				xstrOuenKotsuhi         = xTempTbl(6, xIdx)
				xstrOuenKotsuhiShirai   = xTempTbl(7, xIdx)
				xstrOuenDakokuStartTime = xTempTbl(8, xIdx)
				xstrOuenDakokuEndTime   = xTempTbl(9, xIdx)
				
				xstrOuenKotsuhiHenkoFlg         = xTempTbl(10, xIdx)
				xstrOuenKotsuhiShiraiHenkoFlg   = xTempTbl(11, xIdx)


				'------------------------------------------------------------
				' 『WB_共通_勤怠人件費F』の応援データ更新
				'   ※例外データではない場合のみ実行する
				'------------------------------------------------------------
				If xReigaiFlag = False Then
					
					'人件費計算処理実行(自店舗設定で)
					If Not cfKintaiCommon_GetJinkenhi(xarrKinmuTime _
													, xarrWorkTime _
													, agclsTankaTimeSetting.GetTankaArray(agclsShainSetting.BaseTanka, agclsShainSetting.TankaArray, agclsShainSetting.TankaUpKubun, agclsShainSetting.KingakuHasu) _
													, agclsTankaTimeSetting.TankaStartTime _
													, agclsShainSetting.BaseKinmuTime _
													, agclsShainSetting.JinkenhiMarume _
													, agclsShainSetting.KingakuHasu _
													, xJinkenhi _
													, xZangyoTime _
													, xarrKeisanTime) Then
						Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Kintai_RegistWork(vbs_kintai_data_update_kin.asp):人件費計算処理エラー", "Error", SESSION("PROCID"))
						Exit Function
					End If

					'時間帯別の残業時間を取得
					Call csKintaiDataUpdate_Kintai_GetZangyoTimeArray(agclsTankaTimeSetting.TankaStartTime, xarrWorkTime(2), xarrWorkTime(3), xarrWorkTime(4), xarrWorkTime(5), xarrWorkTime(6), xarrWorkTime(7), xarrKinmuTime(0), xarrWorkTime(1), agclsShainSetting.BaseKinmuTime, xZangyoTime, xarrZangyoTime)
					'他店舗での総勤務時間を取得
					xTaKinmuSum = (xarrKeisanTime(0) + xarrKeisanTime(1) + xarrKeisanTime(2) + xarrKeisanTime(3))
					
					
					
					'更新処理実行
					If agclsShainSetting.JinkenhiKubun = "0" Then
						'===========================================
						' 応援先でも自店舗設定を利用する場合
						'   ⇒ 自店舗設定での人件費計算のみでＯＫ
						'===========================================
						xSql = ""
						xSql = xSql & "UPDATE WB_共通_勤怠人件費F"
						Select Case CStr(agclsShainSetting.KyuyoKubun)
							Case "0" '月給
								xSql = xSql & "   SET 応援自店舗人件費 = 応援自店舗人件費 + 0"
								xSql = xSql & "     , 応援他店舗人件費 = 応援他店舗人件費 + 0"
							Case "1" '日給
								xSql = xSql & "   SET 応援自店舗人件費 = 応援自店舗人件費 + " & cfKintaiDataUpdate_Kintai_GetNikkyu(agclsShainSetting.Nikkyu, xJiKinmuSum, xTaKinmuSum, agclsShainSetting.JinkenhiMarume, agclsShainSetting.KingakuHasu)
								xSql = xSql & "     , 応援他店舗人件費 = 応援他店舗人件費 + " & cfKintaiDataUpdate_Kintai_GetNikkyu(agclsShainSetting.Nikkyu, xJiKinmuSum, xTaKinmuSum, agclsShainSetting.JinkenhiMarume, agclsShainSetting.KingakuHasu)
							Case Else '時給
								xSql = xSql & "   SET 応援自店舗人件費 = 応援自店舗人件費 + " & xJinkenhi
								xSql = xSql & "     , 応援他店舗人件費 = 応援他店舗人件費 + " & xJinkenhi
						End Select
						For xJdx = 1 To 4
							xSql = xSql & "     , 応援自店舗単価" & xJdx & "時間 = 応援自店舗単価" & xJdx & "時間 + " & xarrKeisanTime(xJdx-1)
							xSql = xSql & "     , 応援他店舗単価" & xJdx & "時間 = 応援他店舗単価" & xJdx & "時間 + " & xarrKeisanTime(xJdx-1)
							xSql = xSql & "     , 応援自店舗単価" & xJdx & "残業時間 = 応援自店舗単価" & xJdx & "残業時間 + " & xarrZangyoTime(xJdx-1)
							xSql = xSql & "     , 応援他店舗単価" & xJdx & "残業時間 = 応援他店舗単価" & xJdx & "残業時間 + " & xarrZangyoTime(xJdx-1)
						Next
						xSql = xSql & "     , 応援自店舗深夜時間 = 応援自店舗深夜時間 + " & agclsTankaTimeSetting.GetShinyaWorkTime(xarrKeisanTime(0), xarrKeisanTime(1), xarrKeisanTime(2), xarrKeisanTime(3))
						xSql = xSql & "     , 応援他店舗深夜時間 = 応援他店舗深夜時間 + " & agclsTankaTimeSetting.GetShinyaWorkTime(xarrKeisanTime(0), xarrKeisanTime(1), xarrKeisanTime(2), xarrKeisanTime(3))
						xSql = xSql & "     , 応援自店舗深夜残業時間 = 応援自店舗深夜残業時間 + " & agclsTankaTimeSetting.GetShinyaWorkTime(xarrZangyoTime(0), xarrZangyoTime(1), xarrZangyoTime(2), xarrZangyoTime(3))
						xSql = xSql & "     , 応援他店舗深夜残業時間 = 応援他店舗深夜残業時間 + " & agclsTankaTimeSetting.GetShinyaWorkTime(xarrZangyoTime(0), xarrZangyoTime(1), xarrZangyoTime(2), xarrZangyoTime(3))
						xSql = xSql & " WHERE SESSIONID = '" & agstrArgument_SessionId & "'"
						xSql = xSql & "   AND 作成日時 = '" & agstrArgument_CreateDate & "'"
						xSql = xSql & "   AND 企業CD = " & xKigyoCd
						xSql = xSql & "   AND 社員CD = " & xShainCd
						xSql = xSql & "   AND 年月日 = '" & xYMD & "'"
						
						'SQL実行
                        xResultCode = cfExecuteSql_CPT(xSql, Nothing, xTempCnt, "cfKintaiDataUpdate_Kintai_RegistWork(vbs_kintai_data_update_kin.asp)", SESSION("PROCID"), False)
                        Select Case xResultCode
                        Case SQL_SUCCESS
                        Case Else
                            'SQL_NG
                            If cfSystemRetryPossible(xResultCode) Then
                                apblnRetryPossible_tb = True
                            Else
                                apblnRetryPossible_tb = False
						End If
                            Exit Function
                        End Select

					Else
						'===========================================
						' 応援先では他店舗設定を利用する場合
						'   ⇒ 自店舗設定と他店舗設定の両方での人件費計算が必要
						'===========================================
						xSql = ""
						xSql = xSql & "UPDATE WB_共通_勤怠人件費F"
						Select Case CStr(agclsShainSetting.KyuyoKubun)
							Case "0" '月給
								xSql = xSql & "   SET 応援自店舗人件費 = 応援自店舗人件費 + 0"
							Case "1" '日給
								xSql = xSql & "   SET 応援自店舗人件費 = 応援自店舗人件費 + " & cfKintaiDataUpdate_Kintai_GetNikkyu(agclsShainSetting.Nikkyu, xJiKinmuSum, xTaKinmuSum, agclsShainSetting.JinkenhiMarume, agclsShainSetting.KingakuHasu)
							Case Else '時給
								xSql = xSql & "   SET 応援自店舗人件費 = 応援自店舗人件費 + " & xJinkenhi
						End Select
						For xJdx = 1 To 4
							xSql = xSql & "     , 応援自店舗単価" & xJdx & "時間 = 応援自店舗単価" & xJdx & "時間 + " & xarrKeisanTime(xJdx-1)
							xSql = xSql & "     , 応援自店舗単価" & xJdx & "残業時間 = 応援自店舗単価" & xJdx & "残業時間 + " & xarrZangyoTime(xJdx-1)
						Next
						xSql = xSql & "     , 応援自店舗深夜時間 = 応援自店舗深夜時間 + " & agclsTankaTimeSetting.GetShinyaWorkTime(xarrKeisanTime(0), xarrKeisanTime(1), xarrKeisanTime(2), xarrKeisanTime(3))
						xSql = xSql & "     , 応援自店舗深夜残業時間 = 応援自店舗深夜残業時間 + " & agclsTankaTimeSetting.GetShinyaWorkTime(xarrZangyoTime(0), xarrZangyoTime(1), xarrZangyoTime(2), xarrZangyoTime(3))
						xSql = xSql & " WHERE SESSIONID = '" & agstrArgument_SessionId & "'"
						xSql = xSql & "   AND 作成日時 = '" & agstrArgument_CreateDate & "'"
						xSql = xSql & "   AND 企業CD = " & xKigyoCd
						xSql = xSql & "   AND 社員CD = " & xShainCd
						xSql = xSql & "   AND 年月日 = '" & xYMD & "'"
                        
						'SQL実行
                        xResultCode = cfExecuteSql_CPT(xSql, Nothing, xTempCnt, "cfKintaiDataUpdate_Kintai_RegistWork(vbs_kintai_data_update_kin.asp)", SESSION("PROCID"), False)
                        Select Case xResultCode
                        Case SQL_SUCCESS
                        Case Else
                            'SQL_NG
                            If cfSystemRetryPossible(xResultCode) Then
                                apblnRetryPossible_tb = True
                            Else
                                apblnRetryPossible_tb = False
						End If
                            Exit Function
                        End Select
						
						
						'応援先の設定を取得して人件費の計算しなおし
						Dim xclsTatenpoTankaTimeSetting
						Set xclsTatenpoTankaTimeSetting = New clsTankaTimeSetting
						Select Case xclsTatenpoTankaTimeSetting.GetTankaTimeSetting(agstrArgument_SessionId, agstrArgument_CreateDate, xKigyoCd, xstrOuenTenpoCd, xYMD, False)
							Case SQL_NG
								Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Kintai_RegistWork(vbs_kintai_data_update_kin.asp):単価時間設定取得処理エラー:" & err.Description, "Error", SESSION("PROCID"))
								Exit Function
							Case SQL_DATA_NONE
								Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Kintai_RegistWork(vbs_kintai_data_update_kin.asp):単価時間設定ワーク未登録", "Error", SESSION("PROCID"))
								Exit Function
						End Select


						'人件費計算処理実行 ※例外データではない場合のみ
						If xReigaiFlag = False Then
							If Not cfKintaiCommon_GetJinkenhi(xarrKinmuTime _
															, xarrWorkTime _
															, xclsTatenpoTankaTimeSetting.GetTankaArray(agclsShainSetting.BaseTanka, agclsShainSetting.TankaArray, agclsShainSetting.TankaUpKubun, agclsShainSetting.KingakuHasu) _
															, xclsTatenpoTankaTimeSetting.TankaStartTime _
															, agclsShainSetting.BaseKinmuTime _
															, agclsShainSetting.JinkenhiMarume _
															, agclsShainSetting.KingakuHasu _
															, xJinkenhi _
															, xZangyoTime _
															, xarrKeisanTime) Then
								Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Kintai_RegistWork(vbs_kintai_data_update_kin.asp):人件費計算処理エラー", "Error", SESSION("PROCID"))
								Set xclsTatenpoTankaTimeSetting = Nothing
								Exit Function
							End If
							'時間帯別の残業時間を取得
							Call csKintaiDataUpdate_Kintai_GetZangyoTimeArray(xclsTatenpoTankaTimeSetting.TankaStartTime, xarrWorkTime(2), xarrWorkTime(3), xarrWorkTime(4), xarrWorkTime(5), xarrWorkTime(6), xarrWorkTime(7), xarrKinmuTime(0), xarrWorkTime(1), agclsShainSetting.BaseKinmuTime, xZangyoTime, xarrZangyoTime)
							'他店舗での総勤務時間を取得
							xTaKinmuSum = (xarrKeisanTime(0) + xarrKeisanTime(1) + xarrKeisanTime(2) + xarrKeisanTime(3))
						End If
						
						'他店舗設定分のデータ更新処理実行
						xSql = ""
						xSql = xSql & "UPDATE WB_共通_勤怠人件費F"
						Select Case CStr(agclsShainSetting.KyuyoKubun)
							Case "0" '月給
								xSql = xSql & "   SET 応援他店舗人件費 = 応援他店舗人件費 + 0"
							Case "1" '日給
								xSql = xSql & "   SET 応援他店舗人件費 = 応援他店舗人件費 + " & cfKintaiDataUpdate_Kintai_GetNikkyu(agclsShainSetting.Nikkyu, xJiKinmuSum, xTaKinmuSum, agclsShainSetting.JinkenhiMarume, agclsShainSetting.KingakuHasu)
							Case Else '時給
								xSql = xSql & "   SET 応援他店舗人件費 = 応援他店舗人件費 + " & xJinkenhi
						End Select
						For xJdx = 1 To 4
							xSql = xSql & "     , 応援他店舗単価" & xJdx & "時間 = 応援他店舗単価" & xJdx & "時間 + " & xarrKeisanTime(xJdx-1)
							xSql = xSql & "     , 応援他店舗単価" & xJdx & "残業時間 = 応援他店舗単価" & xJdx & "残業時間 + " & xarrZangyoTime(xJdx-1)
						Next
						xSql = xSql & "     , 応援他店舗深夜時間 = 応援他店舗深夜時間 + " & xclsTatenpoTankaTimeSetting.GetShinyaWorkTime(xarrKeisanTime(0), xarrKeisanTime(1), xarrKeisanTime(2), xarrKeisanTime(3))
						xSql = xSql & "     , 応援他店舗深夜残業時間 = 応援他店舗深夜残業時間 + " & xclsTatenpoTankaTimeSetting.GetShinyaWorkTime(xarrZangyoTime(0), xarrZangyoTime(1), xarrZangyoTime(2), xarrZangyoTime(3))
						xSql = xSql & " WHERE SESSIONID = '" & agstrArgument_SessionId & "'"
						xSql = xSql & "   AND 作成日時 = '" & agstrArgument_CreateDate & "'"
						xSql = xSql & "   AND 企業CD = " & xKigyoCd
						xSql = xSql & "   AND 社員CD = " & xShainCd
						xSql = xSql & "   AND 年月日 = '" & xYMD & "'"
						'SQL実行
                        xResultCode = cfExecuteSql_CPT(xSql, Nothing, xTempCnt, "cfKintaiDataUpdate_Kintai_RegistWork(vbs_kintai_data_update_kin.asp)", SESSION("PROCID"), False)
                        Select Case xResultCode
                        Case SQL_SUCCESS
                        Case Else
                            'SQL_NG
                            If cfSystemRetryPossible(xResultCode) Then
                                apblnRetryPossible_tb = True
                            Else
                                apblnRetryPossible_tb = False
						End If
                            Exit Function
                        End Select

						'インスタンスの破棄
						Set xclsTatenpoTankaTimeSetting = Nothing
							
					End If
				
				End If
				
				
				'------------------------------------------------------------
				' 『WB_共通_応援F』へのデータ登録
				'------------------------------------------------------------
				xSql = ""
				xSql = xSql & "INSERT INTO WB_共通_応援F"
				xSql = xSql & "     ( SESSIONID"
				xSql = xSql & "     , 作成日時"
				xSql = xSql & "     , 企業CD"
				xSql = xSql & "     , 社員CD"
				xSql = xSql & "     , 年月日"
				xSql = xSql & "     , 店舗CD"
				xSql = xSql & "     , 部署CD"
				xSql = xSql & "     , 打刻応援開始時間"
				xSql = xSql & "     , 打刻応援終了時間"
				xSql = xSql & "     , 応援開始時間"
				xSql = xSql & "     , 応援終了時間"
				xSql = xSql & "     , 実労働時間"
				xSql = xSql & "     , 単価1時間"
				xSql = xSql & "     , 単価2時間"
				xSql = xSql & "     , 単価3時間"
				xSql = xSql & "     , 単価4時間"
				xSql = xSql & "     , 残業時間"
				xSql = xSql & "     , 人件費"
				xSql = xSql & "     , 応援交通費"
				xSql = xSql & "     , 交通費支払元"
				xSql = xSql & "     , 応援交通費変更フラグ"
				xSql = xSql & "     , 交通費支払元変更フラグ"

				xSql = xSql & ") VALUES ( "
				xSql = xSql & "       '" & agstrArgument_SessionId & "'"
				xSql = xSql & "     , '" & agstrArgument_CreateDate & "'"
				xSql = xSql & "     ,  " & xKigyoCd
				xSql = xSql & "     ,  " & xShainCd
				xSql = xSql & "     , '" & xYMD & "'"
				xSql = xSql & "     ,  " & xstrOuenTenpoCd
				xSql = xSql & "     ,  " & xstrOuenBushoCd
				xSql = xSql & "     , '" & xstrOuenDakokuStartTime & "'"
				xSql = xSql & "     , '" & xstrOuenDakokuEndTime & "'"
				xSql = xSql & "     , '" & xarrWorkTime(0) & "'"
				xSql = xSql & "     , '" & xarrWorkTime(1) & "'"
				If xReigaiFlag = False Then
					xSql = xSql & "     ,  " & xTaKinmuSum
					xSql = xSql & "     ,  " & xarrKeisanTime(0)
					xSql = xSql & "     ,  " & xarrKeisanTime(1)
					xSql = xSql & "     ,  " & xarrKeisanTime(2)
					xSql = xSql & "     ,  " & xarrKeisanTime(3)
					xSql = xSql & "     ,  " & xZangyoTime
					Select Case CStr(agclsShainSetting.KyuyoKubun)
						Case "0" '月給
							xSql = xSql & "     , 0"
						Case "1" '日給
							xSql = xSql & "     , " & cfKintaiDataUpdate_Kintai_GetNikkyu(agclsShainSetting.Nikkyu, xJiKinmuSum, xTaKinmuSum, agclsShainSetting.JinkenhiMarume, agclsShainSetting.KingakuHasu)
						Case Else '時給
							xSql = xSql & "     , " & xJinkenhi
					End Select
				Else
					'例外データの場合 ⇒ 勤怠時間、人件費オールゼロ
					xSql = xSql & "     , 0, 0, 0, 0, 0, 0, 0"
				End If
				xSql = xSql & "     ,  " & xstrOuenKotsuhi
				xSql = xSql & "     ,  " & xstrOuenKotsuhiShirai
				xSql = xSql & "     ,  " & xstrOuenKotsuhiHenkoFlg
				xSql = xSql & "     ,  " & xstrOuenKotsuhiShiraiHenkoFlg
				xSql = xSql & ")"

				'SQL実行
                xResultCode = cfExecuteSql_CPT(xSql, Nothing, xTempCnt, "cfKintaiDataUpdate_Kintai_RegistWork(vbs_kintai_data_update_kin.asp)", SESSION("PROCID"), False)
                Select Case xResultCode
                Case SQL_SUCCESS
                Case Else
                    'SQL_NG
                    If cfSystemRetryPossible(xResultCode) Then
                        apblnRetryPossible_tb = True
                    Else
                        apblnRetryPossible_tb = False
				End If
                    Exit Function
                End Select				
				

				'------------------------------------------------------------
				' 応援データの修正・打刻無しチェック
				'------------------------------------------------------------
				Call cfKintaiCommon_ChangeTime(cfKintaiCommon_RoundTime(xstrOuenDakokuStartTime, CInt(agclsShainSetting.ShukkinMarumeMin), 0), xarrWorkTime(0), xKintaiShuseiFlag, xNoDakokuFlag)
				Call cfKintaiCommon_ChangeTime(cfKintaiCommon_RoundTime(xstrOuenDakokuEndTime  , CInt(agclsShainSetting.ShukkinMarumeMin), 1), xarrWorkTime(1), xKintaiShuseiFlag, xNoDakokuFlag)
	
			Next
			
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apblnRetryPossible_tb = True
        Else
            apblnRetryPossible_tb = False
        End If
        Exit Function
	End Select
	
	
	'------------------------------------------------------------
	' 『WB_共通_勤怠F』にデータ登録
	'------------------------------------------------------------
	xSql = ""
	xSql = xSql & "INSERT INTO WB_共通_勤怠F"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 社員CD"
	xSql = xSql & "     , 年月日"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 部署CD"
	xSql = xSql & "     , 勤務区分"
	xSql = xSql & "     , 打刻出勤時間"
	xSql = xSql & "     , 打刻退勤時間"
	xSql = xSql & "     , 打刻休憩1開始時間"
	xSql = xSql & "     , 打刻休憩1終了時間"
	xSql = xSql & "     , 打刻休憩2開始時間"
	xSql = xSql & "     , 打刻休憩2終了時間"
	xSql = xSql & "     , 打刻休憩3開始時間"
	xSql = xSql & "     , 打刻休憩3終了時間"
	xSql = xSql & "     , 出勤時間"
	xSql = xSql & "     , 退勤時間"
	xSql = xSql & "     , 休憩1開始時間"
	xSql = xSql & "     , 休憩1終了時間"
	xSql = xSql & "     , 休憩2開始時間"
	xSql = xSql & "     , 休憩2終了時間"
	xSql = xSql & "     , 休憩3開始時間"
	xSql = xSql & "     , 休憩3終了時間"
	xSql = xSql & "     , 実労働時間"
	xSql = xSql & "     , 単価1時間"
	xSql = xSql & "     , 単価2時間"
	xSql = xSql & "     , 単価3時間"
	xSql = xSql & "     , 単価4時間"
	xSql = xSql & "     , 休憩1時間"
	xSql = xSql & "     , 休憩2時間"
	xSql = xSql & "     , 休憩3時間"
	xSql = xSql & "     , 入力店舗CD"
	xSql = xSql & "     , 応援ﾌﾗｸﾞ"
	xSql = xSql & "     , 残業時間"
	xSql = xSql & "     , 単価1残業時間"
	xSql = xSql & "     , 単価2残業時間"
	xSql = xSql & "     , 単価3残業時間"
	xSql = xSql & "     , 単価4残業時間"
	xSql = xSql & "     , 普通残業時間"
	xSql = xSql & "     , 深夜時間"
	xSql = xSql & "     , 深夜残業時間"
	xSql = xSql & "     , 早出時間"
	xSql = xSql & "     , 人件費"
	xSql = xSql & "     , ｶｳﾝﾄ1"
	xSql = xSql & "     , ｶｳﾝﾄ2"
	xSql = xSql & "     , ｶｳﾝﾄ3"
	xSql = xSql & "     , 備考"
	xSql = xSql & ") "
	If xReigaiFlag = False Then
		xSql = xSql & "SELECT SESSIONID"
		xSql = xSql & "     , 作成日時"
		xSql = xSql & "     , 企業CD"
		xSql = xSql & "     , 社員CD"
		xSql = xSql & "     , 年月日"
		xSql = xSql & "     , " & xstrJiTenpoCd
		xSql = xSql & "     , " & xstrJiBushoCd
		xSql = xSql & "     , " & xstrKinmuKubun
		xSql = xSql & "     , '" & xarrDakokuTime(0) & "'"
		xSql = xSql & "     , '" & xarrDakokuTime(1) & "'"
		xSql = xSql & "     , '" & xarrDakokuTime(2) & "'"
		xSql = xSql & "     , '" & xarrDakokuTime(3) & "'"
		xSql = xSql & "     , '" & xarrDakokuTime(4) & "'"
		xSql = xSql & "     , '" & xarrDakokuTime(5) & "'"
		xSql = xSql & "     , '" & xarrDakokuTime(6) & "'"
		xSql = xSql & "     , '" & xarrDakokuTime(7) & "'"
		xSql = xSql & "     , '" & xarrKinmuTime(0) & "'"
		xSql = xSql & "     , '" & xarrKinmuTime(1) & "'"
		xSql = xSql & "     , '" & xarrWorkTime(2) & "'"
		xSql = xSql & "     , '" & xarrWorkTime(3) & "'"
		xSql = xSql & "     , '" & xarrWorkTime(4) & "'"
		xSql = xSql & "     , '" & xarrWorkTime(5) & "'"
		xSql = xSql & "     , '" & xarrWorkTime(6) & "'"
		xSql = xSql & "     , '" & xarrWorkTime(7) & "'"
		xSql = xSql & "     , (勤怠自店舗単価1時間 - 応援自店舗単価1時間 + 応援他店舗単価1時間)"
		xSql = xSql & "        + (勤怠自店舗単価2時間 - 応援自店舗単価2時間 + 応援他店舗単価2時間)"
		xSql = xSql & "        + (勤怠自店舗単価3時間 - 応援自店舗単価3時間 + 応援他店舗単価3時間)"
		xSql = xSql & "        + (勤怠自店舗単価4時間 - 応援自店舗単価4時間 + 応援他店舗単価4時間)"
		xSql = xSql & "     , 勤怠自店舗単価1時間 - 応援自店舗単価1時間 + 応援他店舗単価1時間"
		xSql = xSql & "     , 勤怠自店舗単価2時間 - 応援自店舗単価2時間 + 応援他店舗単価2時間"
		xSql = xSql & "     , 勤怠自店舗単価3時間 - 応援自店舗単価3時間 + 応援他店舗単価3時間"
		xSql = xSql & "     , 勤怠自店舗単価4時間 - 応援自店舗単価4時間 + 応援他店舗単価4時間"
		xSql = xSql & "     , " & cfKintaiCommon_GetJikan(xarrWorkTime(2), xarrWorkTime(3))
		xSql = xSql & "     , " & cfKintaiCommon_GetJikan(xarrWorkTime(4), xarrWorkTime(5))
		xSql = xSql & "     , " & cfKintaiCommon_GetJikan(xarrWorkTime(6), xarrWorkTime(7))
		xSql = xSql & "     , " & xstrJiTenpoCd
		xSql = xSql & "     , 0"
		xSql = xSql & "     , (勤怠自店舗単価1残業時間 - 応援自店舗単価1残業時間 + 応援他店舗単価1残業時間)"
		xSql = xSql & "        + (勤怠自店舗単価2残業時間 - 応援自店舗単価2残業時間 + 応援他店舗単価2残業時間)"
		xSql = xSql & "        + (勤怠自店舗単価3残業時間 - 応援自店舗単価3残業時間 + 応援他店舗単価3残業時間)"
		xSql = xSql & "        + (勤怠自店舗単価4残業時間 - 応援自店舗単価4残業時間 + 応援他店舗単価4残業時間)"
		xSql = xSql & "     , 勤怠自店舗単価1残業時間 - 応援自店舗単価1残業時間 + 応援他店舗単価1残業時間"
		xSql = xSql & "     , 勤怠自店舗単価2残業時間 - 応援自店舗単価2残業時間 + 応援他店舗単価2残業時間"
		xSql = xSql & "     , 勤怠自店舗単価3残業時間 - 応援自店舗単価3残業時間 + 応援他店舗単価3残業時間"
		xSql = xSql & "     , 勤怠自店舗単価4残業時間 - 応援自店舗単価4残業時間 + 応援他店舗単価4残業時間"
		xSql = xSql & "     , 0"
		xSql = xSql & "     , 勤怠自店舗深夜時間 - 応援自店舗深夜時間 + 応援他店舗深夜時間"
		xSql = xSql & "     , 勤怠自店舗深夜残業時間 - 応援自店舗深夜残業時間 + 応援他店舗深夜残業時間"
		xSql = xSql & "     , " & cfKintaiCommon_GetHayade(agclsShainSetting.BaseTimeStart, agclsShainSetting.BaseTimeEnd, xstrShiftStartTime, xarrKinmuTime(0), agclsShainSetting.DateChangeTime)
		xSql = xSql & "     , 勤怠自店舗人件費 - 応援自店舗人件費 + 応援他店舗人件費"
		xSql = xSql & "     , " & xarrCount(0)
		xSql = xSql & "     , " & xarrCount(1)
		xSql = xSql & "     , " & xarrCount(2)
		xSql = xSql & "     , ''"
		xSql = xSql & "  FROM WB_共通_勤怠人件費F"
		xSql = xSql & " WHERE SESSIONID = '" & agstrArgument_SessionId & "'"
		xSql = xSql & "   AND 作成日時  = '" & agstrArgument_CreateDate & "'"
		xSql = xSql & "   AND 企業CD    =  " & xKigyoCd
		xSql = xSql & "   AND 社員CD    =  " & xShainCd
		xSql = xSql & "   AND 年月日    = '" & xYMD & "'"
	Else
		'例外データの場合 ⇒ 勤怠時間、人件費オールゼロ
		xSql = xSql & " VALUES ("
		xSql = xSql & "       '" & agstrArgument_SessionId & "'"
		xSql = xSql & "     , '" & agstrArgument_CreateDate & "'"
		xSql = xSql & "     ,  " & xKigyoCd
		xSql = xSql & "     ,  " & xShainCd
		xSql = xSql & "     , '" & xYMD & "'"
		xSql = xSql & "     ,  " & xstrJiTenpoCd
		xSql = xSql & "     ,  " & xstrJiBushoCd
		xSql = xSql & "     ,  " & xstrKinmuKubun
		xSql = xSql & "     , '" & xarrDakokuTime(0) & "'"
		xSql = xSql & "     , '" & xarrDakokuTime(1) & "'"
		xSql = xSql & "     , '" & xarrDakokuTime(2) & "'"
		xSql = xSql & "     , '" & xarrDakokuTime(3) & "'"
		xSql = xSql & "     , '" & xarrDakokuTime(4) & "'"
		xSql = xSql & "     , '" & xarrDakokuTime(5) & "'"
		xSql = xSql & "     , '" & xarrDakokuTime(6) & "'"
		xSql = xSql & "     , '" & xarrDakokuTime(7) & "'"
		xSql = xSql & "     , '" & xarrKinmuTime(0) & "'"
		xSql = xSql & "     , '" & xarrKinmuTime(1) & "'"
		xSql = xSql & "     , '" & xarrWorkTime(2) & "'"
		xSql = xSql & "     , '" & xarrWorkTime(3) & "'"
		xSql = xSql & "     , '" & xarrWorkTime(4) & "'"
		xSql = xSql & "     , '" & xarrWorkTime(5) & "'"
		xSql = xSql & "     , '" & xarrWorkTime(6) & "'"
		xSql = xSql & "     , '" & xarrWorkTime(7) & "'"
		xSql = xSql & "     , 0, 0, 0, 0, 0, 0, 0, 0"
		xSql = xSql & "     , " & xstrJiTenpoCd
		xSql = xSql & "     , 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0"
		xSql = xSql & "     , " & xarrCount(0)
		xSql = xSql & "     , " & xarrCount(1)
		xSql = xSql & "     , " & xarrCount(2)
		xSql = xSql & "     , ''"
		xSql = xSql & ")"
	End If

	'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, Nothing, xTempCnt, "cfKintaiDataUpdate_Kintai_RegistWork(vbs_kintai_data_update_kin.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apblnRetryPossible_tb = True
        Else
            apblnRetryPossible_tb = False
	End If
        Exit Function
    End Select		
	
	'------------------------------------------------------------
	' 『WB_共通_勤怠修正F』にデータ登録
	'------------------------------------------------------------
	'勤怠データの修正・打刻無しチェック
	Call cfKintaiCommon_ChangeTime(cfKintaiCommon_RoundTime(xarrDakokuTime(0), CInt(agclsShainSetting.ShukkinMarumeMin), 0), xarrKinmuTime(0), xKintaiShuseiFlag, xNoDakokuFlag)
	Call cfKintaiCommon_ChangeTime(cfKintaiCommon_RoundTime(xarrDakokuTime(1), CInt(agclsShainSetting.TaikinMarumeMin), 1), xarrKinmuTime(1), xKintaiShuseiFlag, xNoDakokuFlag)
	'休憩の打刻差異判断関数を変更 Rev 14.5.13
	Call csKintaiCommon_GetRestMarumeTime(Right(xarrDakokuTime(2), 5), Right(xarrDakokuTime(3), 5), agclsShainSetting.KyukeiMarumeMin, agclsShainSetting.KyukeiMarumeKbn, xarrRestMarumeTime(0), xarrRestMarumeTime(1))
	Call csKintaiCommon_GetRestMarumeTime(Right(xarrDakokuTime(4), 5), Right(xarrDakokuTime(5), 5), agclsShainSetting.KyukeiMarumeMin, agclsShainSetting.KyukeiMarumeKbn, xarrRestMarumeTime(2), xarrRestMarumeTime(3))	
	Call csKintaiCommon_GetRestMarumeTime(Right(xarrDakokuTime(6), 5), Right(xarrDakokuTime(7), 5), agclsShainSetting.KyukeiMarumeMin, agclsShainSetting.KyukeiMarumeKbn, xarrRestMarumeTime(4), xarrRestMarumeTime(5))		
	Call cfKintaiCommon_ChangeTime(xarrRestMarumeTime(0), xarrWorkTime(2) , xKintaiShuseiFlag, xNoDakokuFlag)
	Call cfKintaiCommon_ChangeTime(xarrRestMarumeTime(1), xarrWorkTime(3) , xKintaiShuseiFlag, xNoDakokuFlag)
	Call cfKintaiCommon_ChangeTime(xarrRestMarumeTime(2), xarrWorkTime(4) , xKintaiShuseiFlag, xNoDakokuFlag)
	Call cfKintaiCommon_ChangeTime(xarrRestMarumeTime(3), xarrWorkTime(5) , xKintaiShuseiFlag, xNoDakokuFlag)
	Call cfKintaiCommon_ChangeTime(xarrRestMarumeTime(4), xarrWorkTime(6) , xKintaiShuseiFlag, xNoDakokuFlag)
	Call cfKintaiCommon_ChangeTime(xarrRestMarumeTime(5), xarrWorkTime(7) , xKintaiShuseiFlag, xNoDakokuFlag)
    '休憩の打刻差異判断関数を変更 Rev 14.5.13
	'データ登録処理実行
	xSql = ""
	xSql = xSql & "INSERT INTO WB_共通_勤怠修正F"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 社員CD"
	xSql = xSql & "     , 年月日"
	xSql = xSql & "     , 修正ﾌﾗｸﾞ"
	xSql = xSql & "     , 打刻なしﾌﾗｸﾞ"
	xSql = xSql & "     , 確認ﾌﾗｸﾞ"
	xSql = xSql & "     , 交通費変更フラグ"
    

	xSql = xSql & ") VALUES"
	xSql = xSql & "     ( '" & agstrArgument_SessionId & "'"
	xSql = xSql & "     , '" & agstrArgument_CreateDate & "'"
	xSql = xSql & "     ,  " & xKigyoCd
	xSql = xSql & "     ,  " & xShainCd
	xSql = xSql & "     , '" & xYMD & "'"
	xSql = xSql & "     ,  " & xKintaiShuseiFlag
	xSql = xSql & "     ,  " & xNoDakokuFlag
	xSql = xSql & "     ,  " & xstrKakuninFlag
	xSql = xSql & "     ,  " & xstrKotsuhiHenkoFlg
	xSql = xSql & ")"

	'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, Nothing, xTempCnt, "cfKintaiDataUpdate_Kintai_RegistWork(vbs_kintai_data_update_kin.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apblnRetryPossible_tb = True
        Else
            apblnRetryPossible_tb = False
	End If
        Exit Function
    End Select	
	
	'------------------------------------------------------------
	' 『WB_共通_勤怠ｻﾌﾞF』にデータ登録(調整は後で行う)
	'------------------------------------------------------------
	
	'交通費（調整前）
	Dim xKotsuhi
	If Not cfKintaiDataUpdate_Kintai_GetKotsuhi(xKigyoCd, xShainCd, xYMD, xstrKubunShubetsu, xKotsuhi) Then
		Exit Function
	End If
	
	'処理対象ﾌﾗｸﾞ
	Dim xShoriTaishoFlag
	xShoriTaishoFlag = 0
	If CInt(agstrArgument_ProcFlag) = G_CON_TB_PROC_FLAG_KINTAI Then
		xShoriTaishoFlag = 1 '呼出下：勤怠・応援から呼ばれた場合…は調整が必要
	End If
	If CStr(agclsShainSetting.KyuyoKubun) = "0" Then
		xShoriTaishoFlag = 1 '給与区分：月給者…は調整が必要
	End If
	Select Case CStr(agclsShainSetting.KotsuhiKubun)
	Case "0"
		xShoriTaishoFlag = 1 '交通費区分：月単位…は調整が必要
	Case "2"
		xShoriTaishoFlag = 1 '交通費区分：日単位(上限あり)…は調整が必要
	End Select
	If CStr(agclsShainSetting.KotuhiKasanKubun) = "0" Then
		xShoriTaishoFlag = 1 '交通費加算区分：自店交通費を加算しない…は調整が必要
	End If
	If agblnArgument_ForceAdjustKotsuhi Then
		xShoriTaishoFlag = 1 '交通費調整処理強制フラグ：True…は調整が必要
	End If
	'SQL生成
	xSql = ""
	xSql = xSql & "INSERT INTO WB_共通_勤怠ｻﾌﾞF"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 社員CD"
	xSql = xSql & "     , 年月日"
	xSql = xSql & "     , 処理対象ﾌﾗｸﾞ"
	xSql = xSql & "     , 交通費"
	xSql = xSql & "     , ｶｳﾝﾄ金額1"
	xSql = xSql & "     , ｶｳﾝﾄ金額2"
	xSql = xSql & "     , ｶｳﾝﾄ金額3"
	xSql = xSql & "     , 月給人件費"
	xSql = xSql & ") VALUES"
	xSql = xSql & "     ( '" & agstrArgument_SessionId & "'"
	xSql = xSql & "     , '" & agstrArgument_CreateDate & "'"
	xSql = xSql & "     ,  " & xKigyoCd
	xSql = xSql & "     ,  " & xShainCd
	xSql = xSql & "     , '" & xYMD & "'"
	xSql = xSql & "     , " & xShoriTaishoFlag
	xSql = xSql & "     , " & xKotsuhi
	xSql = xSql & "     , " & (CCur(xarrCount(0)) * agclsShainSetting.Count1Tanka)
	xSql = xSql & "     , " & (CCur(xarrCount(1)) * agclsShainSetting.Count2Tanka)
	xSql = xSql & "     , " & (CCur(xarrCount(2)) * agclsShainSetting.Count3Tanka)
	xSql = xSql & "     , 0"
	xSql = xSql & ")"

	'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, Nothing, xTempCnt, "cfKintaiDataUpdate_Kintai_RegistWork(vbs_kintai_data_update_kin.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apblnRetryPossible_tb = True
        Else
            apblnRetryPossible_tb = False
        End If
        Exit Function
    End Select
	
	'正常終了
	cfKintaiDataUpdate_Kintai_RegistWork = True
End Function



Function cfKintaiDataUpdate_Kintai_RegistKintai(xSessionId, xCreateDate)
'************************************************************************
'*  関数名      : Function cfKintaiDataUpdate_Kintai_RegistKintai() 
'*  機能概要    : 勤怠実データの更新・登録処理を実行
'*  引数        : xSessionId  : セッションID
'*              : xCreateDate : 作成日時
'*  戻り値      : True:成功、False:失敗
'*  備考        : 以下の順番で行ロックを取得していく
'*              :   ①B_勤怠人件費F
'*              :   ②B_勤怠修正F
'*              :   ③B_勤怠ｻﾌﾞF
'*              :   ④B_勤怠F (& B_日別実働集計対象 ※トリガ)
'*              :   ⑤B_応援F
'*              :   ⑥B_ﾀｲﾑﾚｺｰﾀﾞｰF
'*  更新履歴    : Rev 11.12.12 新規作成 by 鈴木
'*              : Rev 12.4.19 勤怠ｻﾌﾞのカウント金額が"0"で上書きされるバグ修正 by 鈴木
'*              : Rev 12.7.5 デッドロック対策 by 鈴木
'*              : Rev 13.6.3 月給者(一括更新時)の勤怠ｻﾌﾞ更新対応（障害） by 山村
'*              : Rev 13.9.12 勤怠ｻﾌﾞの変更対応漏れによるﾊﾞｸﾞ対応 by 高木
'*              : Rev 15.11.12   №15_053 勤怠強制更新対応 by 佐藤
'*              : Rev 16.3.9     タイムアウトでもリトライするよう修正 by tamura
'*              : Rev 17.4.24  No.17_010 【タイムアウト・内部エラー改善①、③】タイムアウト改善で「WITH (NOWAIT, NOLOCK)」を「WITH (NOLOCK)」に修正 by 吉村
'************************************************************************

	Dim xIdx
	Dim xSql
    Dim xTempCnt
    Dim xResultCode
	
	
	cfKintaiDataUpdate_Kintai_RegistKintai = False
	
	'------------------------------------------------------------
	' 0:事前処理(WB_共通_勤怠F 登録)
	' B_勤怠ｻﾌﾞの人件費が変わったデータを日別実働の更新対象とする為、勤怠Fを更新対象とする
	' データを区別する為、実労働時間を99で登録
	'------------------------------------------------------------
	'DELETE
	xSql = ""
	xSql = xSql & "INSERT INTO WB_共通_勤怠F "
	xSql = xSql & " ( 企業CD"
	xSql = xSql & ", 社員CD"
	xSql = xSql & ", 年月日"
	xSql = xSql & ", 実労働時間"
	xSql = xSql & ", SESSIONID"
	xSql = xSql & ", 作成日時"
	xSql = xSql & ") "
	xSql = xSql & "SELECT 企業CD"
	xSql = xSql & "     , 社員CD"
	xSql = xSql & "     , 年月日"
	xSql = xSql & "     , 99 AS 実労働時間"
	xSql = xSql & "     , '" &  xSessionId & "'"
	xSql = xSql & "     , '" &  xCreateDate & "'"
	xSql = xSql & "  FROM WB_共通_勤怠ｻﾌﾞF  WITH (NOLOCK)"
	xSql = xSql & " WHERE NOT EXISTS (SELECT 'X'"
	xSql = xSql & "                 FROM WB_共通_勤怠F WITH (NOLOCK)"
	xSql = xSql & "                WHERE WB_共通_勤怠F.SESSIONID = '" & xSessionId & "'"
	xSql = xSql & "                  AND WB_共通_勤怠F.作成日時  = '" & xCreateDate & "'"
	xSql = xSql & "                  AND WB_共通_勤怠ｻﾌﾞF.企業CD = WB_共通_勤怠F.企業CD"
	xSql = xSql & "                  AND WB_共通_勤怠ｻﾌﾞF.社員CD = WB_共通_勤怠F.社員CD"
	xSql = xSql & "                  AND WB_共通_勤怠ｻﾌﾞF.年月日 = WB_共通_勤怠F.年月日"
	xSql = xSql & "              )"
	xSql = xSql & "   AND NOT EXISTS (SELECT 'X'"
	xSql = xSql & "                 FROM B_勤怠ｻﾌﾞF WITH (NOLOCK)"
	xSql = xSql & "                WHERE WB_共通_勤怠ｻﾌﾞF.企業CD = B_勤怠ｻﾌﾞF.企業CD"
	xSql = xSql & "                  AND WB_共通_勤怠ｻﾌﾞF.社員CD = B_勤怠ｻﾌﾞF.社員CD"
	xSql = xSql & "                  AND WB_共通_勤怠ｻﾌﾞF.年月日 = B_勤怠ｻﾌﾞF.年月日"
	xSql = xSql & "                  AND WB_共通_勤怠ｻﾌﾞF.月給人件費 = IsNull(B_勤怠ｻﾌﾞF.月給人件費,0)"
	xSql = xSql & "              )"
	xSql = xSql & "   AND WB_共通_勤怠ｻﾌﾞF.SESSIONID = '" & xSessionId & "'"
	xSql = xSql & "   AND WB_共通_勤怠ｻﾌﾞF.作成日時  = '" & xCreateDate & "'"

	'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, Nothing, xTempCnt, "cfKintaiDataUpdate_Kintai_RegistKintai(vbs_kintai_data_update_kin.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
		vbs_kintai_data_update_kin_DeadLockFlag = (xResultCode = SQL_NG_DEADLOCK OR xResultCode = SQL_NG_TIMEOUT)
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apblnRetryPossible_tb = True
        Else
            apblnRetryPossible_tb = False
        End If
		Exit Function
    End Select
	
	'------------------------------------------------------------
	' ①B_勤怠人件費F
	'------------------------------------------------------------
	'DELETE
	xSql = ""
	xSql = xSql & "DELETE "
	xSql = xSql & "  FROM B_勤怠人件費F WITH (ROWLOCK)"
	xSql = xSql & " WHERE EXISTS (SELECT 'X'"
	xSql = xSql & "                 FROM WB_共通_勤怠人件費F WITH (NOLOCK)"
	xSql = xSql & "                WHERE WB_共通_勤怠人件費F.SESSIONID = '" & xSessionId & "'"
	xSql = xSql & "                  AND WB_共通_勤怠人件費F.作成日時  = '" & xCreateDate & "'"
	xSql = xSql & "                  AND B_勤怠人件費F.企業CD = WB_共通_勤怠人件費F.企業CD"
	xSql = xSql & "                  AND B_勤怠人件費F.社員CD = WB_共通_勤怠人件費F.社員CD"
	xSql = xSql & "                  AND B_勤怠人件費F.年月日 = WB_共通_勤怠人件費F.年月日"
	xSql = xSql & "              )"

	'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, Nothing, xTempCnt, "cfKintaiDataUpdate_Kintai_RegistKintai(vbs_kintai_data_update_kin.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
		vbs_kintai_data_update_kin_DeadLockFlag = (xResultCode = SQL_NG_DEADLOCK OR xResultCode = SQL_NG_TIMEOUT)
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apblnRetryPossible_tb = True
        Else
            apblnRetryPossible_tb = False
        End If
		Exit Function
    End Select

	'INSEERT
	xSql = ""
	xSql = xSql & "INSERT INTO B_勤怠人件費F"
	xSql = xSql & "     ( 企業CD"
	xSql = xSql & "     , 社員CD"
	xSql = xSql & "     , 年月日"
	xSql = xSql & "     , 勤怠自店舗人件費"
	xSql = xSql & "     , 応援自店舗人件費"
	xSql = xSql & "     , 応援他店舗人件費"
	For xIdx = 1 To 4
		xSql = xSql & "     , 勤怠自店舗単価" & xIdx & "時間"
		xSql = xSql & "     , 応援自店舗単価" & xIdx & "時間"
		xSql = xSql & "     , 応援他店舗単価" & xIdx & "時間"
		xSql = xSql & "     , 勤怠自店舗単価" & xIdx & "残業時間"
		xSql = xSql & "     , 応援自店舗単価" & xIdx & "残業時間"
		xSql = xSql & "     , 応援他店舗単価" & xIdx & "残業時間"
	Next
	xSql = xSql & "     , 勤怠自店舗深夜時間"
	xSql = xSql & "     , 応援自店舗深夜時間"
	xSql = xSql & "     , 応援他店舗深夜時間"
	xSql = xSql & "     , 勤怠自店舗深夜残業時間"
	xSql = xSql & "     , 応援自店舗深夜残業時間"
	xSql = xSql & "     , 応援他店舗深夜残業時間"
	xSql = xSql & "     , ﾕｰｻﾞID"
	xSql = xSql & "     , 更新日付"
	xSql = xSql & ") "
	xSql = xSql & "SELECT 企業CD"
	xSql = xSql & "     , 社員CD"
	xSql = xSql & "     , 年月日"
	xSql = xSql & "     , 勤怠自店舗人件費"
	xSql = xSql & "     , 応援自店舗人件費"
	xSql = xSql & "     , 応援他店舗人件費"
	For xIdx = 1 To 4
		xSql = xSql & "     , 勤怠自店舗単価" & xIdx & "時間"
		xSql = xSql & "     , 応援自店舗単価" & xIdx & "時間"
		xSql = xSql & "     , 応援他店舗単価" & xIdx & "時間"
		xSql = xSql & "     , 勤怠自店舗単価" & xIdx & "残業時間"
		xSql = xSql & "     , 応援自店舗単価" & xIdx & "残業時間"
		xSql = xSql & "     , 応援他店舗単価" & xIdx & "残業時間"
	Next
	xSql = xSql & "     , 勤怠自店舗深夜時間"
	xSql = xSql & "     , 応援自店舗深夜時間"
	xSql = xSql & "     , 応援他店舗深夜時間"
	xSql = xSql & "     , 勤怠自店舗深夜残業時間"
	xSql = xSql & "     , 応援自店舗深夜残業時間"
	xSql = xSql & "     , 応援他店舗深夜残業時間"
	xSql = xSql & "     , '" & agstrArgument_UserId & "'"
	xSql = xSql & "     , '" & agstrArgument_CreateDate & "'"
	xSql = xSql & "  FROM WB_共通_勤怠人件費F WITH (NOLOCK)"
	xSql = xSql & " WHERE WB_共通_勤怠人件費F.SESSIONID = '" & xSessionId & "'"
	xSql = xSql & "   AND WB_共通_勤怠人件費F.作成日時  = '" & xCreateDate & "'"

	'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, Nothing, xTempCnt, "cfKintaiDataUpdate_Kintai_RegistKintai(vbs_kintai_data_update_kin.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
		vbs_kintai_data_update_kin_DeadLockFlag = (xResultCode = SQL_NG_DEADLOCK OR xResultCode = SQL_NG_TIMEOUT)
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apblnRetryPossible_tb = True
        Else
            apblnRetryPossible_tb = False
        End If
		Exit Function
    End Select	
	
	'------------------------------------------------------------
	' ②B_勤怠修正F
	'------------------------------------------------------------
	If CInt(agstrArgument_ProcFlag) <> G_CON_TB_PROC_FLAG_TIMERECORDER Then
		'UPDATE
		xSql = ""
		xSql = xSql & "UPDATE B_勤怠修正F WITH (ROWLOCK, UPDLOCK)"
		xSql = xSql & "   SET B_勤怠修正F.修正ﾌﾗｸﾞ     = WB_共通_勤怠修正F.修正ﾌﾗｸﾞ"
		xSql = xSql & "     , B_勤怠修正F.打刻なしﾌﾗｸﾞ = WB_共通_勤怠修正F.打刻なしﾌﾗｸﾞ"
		xSql = xSql & "     , B_勤怠修正F.確認ﾌﾗｸﾞ     = WB_共通_勤怠修正F.確認ﾌﾗｸﾞ"

		xSql = xSql & "     , B_勤怠修正F.交通費変更フラグ     = WB_共通_勤怠修正F.交通費変更フラグ"

		xSql = xSql & "     , B_勤怠修正F.ﾕｰｻﾞID       = '" & agstrArgument_UserId & "'"
		xSql = xSql & "     , B_勤怠修正F.更新日付     = '" & agstrArgument_CreateDate & "'"
		xSql = xSql & "  FROM B_勤怠修正F"
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       WB_共通_勤怠修正F WITH (NOLOCK)"
		xSql = xSql & "    ON B_勤怠修正F.企業CD = WB_共通_勤怠修正F.企業CD"
		xSql = xSql & "   AND B_勤怠修正F.社員CD = WB_共通_勤怠修正F.社員CD"
		xSql = xSql & "   AND B_勤怠修正F.年月日 = WB_共通_勤怠修正F.年月日"
		xSql = xSql & " WHERE WB_共通_勤怠修正F.SESSIONID = '" & xSessionId & "'"
		xSql = xSql & "   AND WB_共通_勤怠修正F.作成日時  = '" & xCreateDate & "'"

		'SQL実行
        xResultCode = cfExecuteSql_CPT(xSql, Nothing, xTempCnt, "cfKintaiDataUpdate_Kintai_RegistKintai(vbs_kintai_data_update_kin.asp)", SESSION("PROCID"), False)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case Else
			vbs_kintai_data_update_kin_DeadLockFlag = (xResultCode = SQL_NG_DEADLOCK OR xResultCode = SQL_NG_TIMEOUT)
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
                apblnRetryPossible_tb = True
            Else
                apblnRetryPossible_tb = False
            End If
			Exit Function
        End Select

		'INSEERT
		xSql = ""
		xSql = xSql & "INSERT INTO B_勤怠修正F"
		xSql = xSql & "     ( 企業CD"
		xSql = xSql & "     , 社員CD"
		xSql = xSql & "     , 年月日"
		xSql = xSql & "     , 修正ﾌﾗｸﾞ"
		xSql = xSql & "     , 打刻なしﾌﾗｸﾞ"
		xSql = xSql & "     , 確認ﾌﾗｸﾞ"
		xSql = xSql & "     , 交通費変更フラグ"

		xSql = xSql & "     , ﾕｰｻﾞID"
		xSql = xSql & "     , 更新日付"
		xSql = xSql & ") "
		xSql = xSql & "SELECT 企業CD"
		xSql = xSql & "     , 社員CD"
		xSql = xSql & "     , 年月日"
		xSql = xSql & "     , 修正ﾌﾗｸﾞ"
		xSql = xSql & "     , 打刻なしﾌﾗｸﾞ"
		xSql = xSql & "     , 確認ﾌﾗｸﾞ"
		xSql = xSql & "     , 交通費変更フラグ"

		xSql = xSql & "     , '" & agstrArgument_UserId & "'"
		xSql = xSql & "     , '" & agstrArgument_CreateDate & "'"
		xSql = xSql & "  FROM WB_共通_勤怠修正F WITH (NOLOCK)"
		xSql = xSql & " WHERE WB_共通_勤怠修正F.SESSIONID = '" & xSessionId & "'"
		xSql = xSql & "   AND WB_共通_勤怠修正F.作成日時  = '" & xCreateDate & "'"
		xSql = xSql & "   AND NOT EXISTS (SELECT 'X'"
		xSql = xSql & "                     FROM B_勤怠修正F"
		xSql = xSql & "                    WHERE B_勤怠修正F.企業CD = WB_共通_勤怠修正F.企業CD"
		xSql = xSql & "                      AND B_勤怠修正F.社員CD = WB_共通_勤怠修正F.社員CD"
		xSql = xSql & "                      AND B_勤怠修正F.年月日 = WB_共通_勤怠修正F.年月日"
		xSql = xSql & "                  )"

		'SQL実行
        xResultCode = cfExecuteSql_CPT(xSql, Nothing, xTempCnt, "cfKintaiDataUpdate_Kintai_RegistKintai(vbs_kintai_data_update_kin.asp)", SESSION("PROCID"), False)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case Else
			vbs_kintai_data_update_kin_DeadLockFlag = (xResultCode = SQL_NG_DEADLOCK OR xResultCode = SQL_NG_TIMEOUT)
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
                apblnRetryPossible_tb = True
            Else
                apblnRetryPossible_tb = False
            End If
			Exit Function
        End Select

	Else
		'タイムレコーダー処理の場合 ⇒ 修正ﾌﾗｸﾞ、および打刻なしﾌﾗｸﾞのセットは行わない
		xSql = ""
		xSql = xSql & "INSERT INTO B_勤怠修正F"
		xSql = xSql & "     ( 企業CD"
		xSql = xSql & "     , 社員CD"
		xSql = xSql & "     , 年月日"
		xSql = xSql & "     , 修正ﾌﾗｸﾞ"
		xSql = xSql & "     , 打刻なしﾌﾗｸﾞ"
		xSql = xSql & "     , 確認ﾌﾗｸﾞ"
		xSql = xSql & "     , 交通費変更フラグ"
		xSql = xSql & "     , ﾕｰｻﾞID"
		xSql = xSql & "     , 更新日付"
		xSql = xSql & ") "
		xSql = xSql & "SELECT 企業CD"
		xSql = xSql & "     , 社員CD"
		xSql = xSql & "     , 年月日"
		xSql = xSql & "     , 0"
		xSql = xSql & "     , 0"
		xSql = xSql & "     , 確認ﾌﾗｸﾞ"
		xSql = xSql & "     , 交通費変更フラグ"
		xSql = xSql & "     , '" & agstrArgument_UserId & "'"
		xSql = xSql & "     , '" & agstrArgument_CreateDate & "'"
		xSql = xSql & "  FROM WB_共通_勤怠修正F WITH (NOLOCK)"
		xSql = xSql & " WHERE WB_共通_勤怠修正F.SESSIONID = '" & xSessionId & "'"
		xSql = xSql & "   AND WB_共通_勤怠修正F.作成日時  = '" & xCreateDate & "'"
		xSql = xSql & "   AND NOT EXISTS (SELECT 'X'"
		xSql = xSql & "                     FROM B_勤怠修正F"
		xSql = xSql & "                    WHERE B_勤怠修正F.企業CD = WB_共通_勤怠修正F.企業CD"
		xSql = xSql & "                      AND B_勤怠修正F.社員CD = WB_共通_勤怠修正F.社員CD"
		xSql = xSql & "                      AND B_勤怠修正F.年月日 = WB_共通_勤怠修正F.年月日"
		xSql = xSql & "                  )"

		'SQL実行
        xResultCode = cfExecuteSql_CPT(xSql, Nothing, xTempCnt, "cfKintaiDataUpdate_Kintai_RegistKintai(vbs_kintai_data_update_kin.asp)", SESSION("PROCID"), False)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case Else
			vbs_kintai_data_update_kin_DeadLockFlag = (xResultCode = SQL_NG_DEADLOCK OR xResultCode = SQL_NG_TIMEOUT)
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
                apblnRetryPossible_tb = True
            Else
                apblnRetryPossible_tb = False
            End If
			Exit Function
        End Select

	End If
	
	
	'------------------------------------------------------------
	' ③B_勤怠ｻﾌﾞF
	'------------------------------------------------------------
	'UPDATE
	xSql = ""
	xSql = xSql & "UPDATE B_勤怠ｻﾌﾞF WITH (ROWLOCK, UPDLOCK)"
	xSql = xSql & "   SET B_勤怠ｻﾌﾞF.処理対象ﾌﾗｸﾞ = 0"
	xSql = xSql & "     , B_勤怠ｻﾌﾞF.交通費       = WB_共通_勤怠ｻﾌﾞF.交通費"
	xSql = xSql & "     , B_勤怠ｻﾌﾞF.ｶｳﾝﾄ金額1    = IsNull(WB_共通_勤怠ｻﾌﾞF.ｶｳﾝﾄ金額1, B_勤怠ｻﾌﾞF.ｶｳﾝﾄ金額1)"
	xSql = xSql & "     , B_勤怠ｻﾌﾞF.ｶｳﾝﾄ金額2    = IsNull(WB_共通_勤怠ｻﾌﾞF.ｶｳﾝﾄ金額2, B_勤怠ｻﾌﾞF.ｶｳﾝﾄ金額2)"
	xSql = xSql & "     , B_勤怠ｻﾌﾞF.ｶｳﾝﾄ金額3    = IsNull(WB_共通_勤怠ｻﾌﾞF.ｶｳﾝﾄ金額3, B_勤怠ｻﾌﾞF.ｶｳﾝﾄ金額3)"
	xSql = xSql & "     , B_勤怠ｻﾌﾞF.月給人件費   = WB_共通_勤怠ｻﾌﾞF.月給人件費"
	xSql = xSql & "     , B_勤怠ｻﾌﾞF.ﾕｰｻﾞID       = '" & agstrArgument_UserId & "'"
	xSql = xSql & "     , B_勤怠ｻﾌﾞF.更新日付     = '" & agstrArgument_CreateDate & "'"
	xSql = xSql & "  FROM B_勤怠ｻﾌﾞF"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       WB_共通_勤怠ｻﾌﾞF WITH (NOLOCK)"
	xSql = xSql & "    ON B_勤怠ｻﾌﾞF.企業CD = WB_共通_勤怠ｻﾌﾞF.企業CD"
	xSql = xSql & "   AND B_勤怠ｻﾌﾞF.社員CD = WB_共通_勤怠ｻﾌﾞF.社員CD"
	xSql = xSql & "   AND B_勤怠ｻﾌﾞF.年月日 = WB_共通_勤怠ｻﾌﾞF.年月日"
	xSql = xSql & " WHERE WB_共通_勤怠ｻﾌﾞF.SESSIONID = '" & xSessionId & "'"
	xSql = xSql & "   AND WB_共通_勤怠ｻﾌﾞF.作成日時  = '" & xCreateDate & "'"

	'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, Nothing, xTempCnt, "cfKintaiDataUpdate_Kintai_RegistKintai(vbs_kintai_data_update_kin.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
		vbs_kintai_data_update_kin_DeadLockFlag = (xResultCode = SQL_NG_DEADLOCK OR xResultCode = SQL_NG_TIMEOUT)
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apblnRetryPossible_tb = True
        Else
            apblnRetryPossible_tb = False
        End If
		Exit Function
    End Select

	'INSEERT
	xSql = ""
	xSql = xSql & "INSERT INTO B_勤怠ｻﾌﾞF"
	xSql = xSql & "     ( 企業CD"
	xSql = xSql & "     , 社員CD"
	xSql = xSql & "     , 年月日"
	xSql = xSql & "     , 処理対象ﾌﾗｸﾞ"
	xSql = xSql & "     , 交通費"
	xSql = xSql & "     , ｶｳﾝﾄ金額1"
	xSql = xSql & "     , ｶｳﾝﾄ金額2"
	xSql = xSql & "     , ｶｳﾝﾄ金額3"
	xSql = xSql & "     , 月給人件費"
	xSql = xSql & "     , ﾕｰｻﾞID"
	xSql = xSql & "     , 更新日付"
	xSql = xSql & ") "
	xSql = xSql & "SELECT 企業CD"
	xSql = xSql & "     , 社員CD"
	xSql = xSql & "     , 年月日"
	xSql = xSql & "     , 0"
	xSql = xSql & "     , 交通費"
	xSql = xSql & "     , IsNull(ｶｳﾝﾄ金額1, 0)"
	xSql = xSql & "     , IsNull(ｶｳﾝﾄ金額2, 0)"
	xSql = xSql & "     , IsNull(ｶｳﾝﾄ金額3, 0)"
	xSql = xSql & "     , 月給人件費"
	xSql = xSql & "     , '" & agstrArgument_UserId & "'"
	xSql = xSql & "     , '" & agstrArgument_CreateDate & "'"
	xSql = xSql & "  FROM WB_共通_勤怠ｻﾌﾞF WITH (NOLOCK)"
	xSql = xSql & " WHERE WB_共通_勤怠ｻﾌﾞF.SESSIONID = '" & xSessionId & "'"
	xSql = xSql & "   AND WB_共通_勤怠ｻﾌﾞF.作成日時  = '" & xCreateDate & "'"
	xSql = xSql & "   AND NOT EXISTS (SELECT 'X'"
	xSql = xSql & "                     FROM B_勤怠ｻﾌﾞF"
	xSql = xSql & "                    WHERE B_勤怠ｻﾌﾞF.企業CD = WB_共通_勤怠ｻﾌﾞF.企業CD"
	xSql = xSql & "                      AND B_勤怠ｻﾌﾞF.社員CD = WB_共通_勤怠ｻﾌﾞF.社員CD"
	xSql = xSql & "                      AND B_勤怠ｻﾌﾞF.年月日 = WB_共通_勤怠ｻﾌﾞF.年月日"
	xSql = xSql & "                  )"

	'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, Nothing, xTempCnt, "cfKintaiDataUpdate_Kintai_RegistKintai(vbs_kintai_data_update_kin.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
		vbs_kintai_data_update_kin_DeadLockFlag = (xResultCode = SQL_NG_DEADLOCK OR xResultCode = SQL_NG_TIMEOUT)
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apblnRetryPossible_tb = True
        Else
            apblnRetryPossible_tb = False
        End If
		Exit Function
    End Select
	
	'------------------------------------------------------------
	' ④B_勤怠F
	'------------------------------------------------------------
	'UPDATE
	xSql = ""
	xSql = xSql & "UPDATE B_勤怠F WITH (ROWLOCK, UPDLOCK)"
	xSql = xSql & "   SET B_勤怠F.店舗CD       = WB_共通_勤怠F.店舗CD"
	xSql = xSql & "     , B_勤怠F.部署CD       = WB_共通_勤怠F.部署CD"
	xSql = xSql & "     , B_勤怠F.勤務区分     = WB_共通_勤怠F.勤務区分"
	xSql = xSql & "     , B_勤怠F.打刻出勤時間 = WB_共通_勤怠F.打刻出勤時間"
	xSql = xSql & "     , B_勤怠F.打刻退勤時間 = WB_共通_勤怠F.打刻退勤時間"
	xSql = xSql & "     , B_勤怠F.出勤時間     = WB_共通_勤怠F.出勤時間"
	xSql = xSql & "     , B_勤怠F.退勤時間     = WB_共通_勤怠F.退勤時間"
	For xIdx = 1 To 3
		xSql = xSql & "     , B_勤怠F.打刻休憩" & xIdx & "開始時間 = WB_共通_勤怠F.打刻休憩" & xIdx & "開始時間"
		xSql = xSql & "     , B_勤怠F.打刻休憩" & xIdx & "終了時間 = WB_共通_勤怠F.打刻休憩" & xIdx & "終了時間"
		xSql = xSql & "     , B_勤怠F.休憩" & xIdx & "開始時間     = WB_共通_勤怠F.休憩" & xIdx & "開始時間"
		xSql = xSql & "     , B_勤怠F.休憩" & xIdx & "終了時間     = WB_共通_勤怠F.休憩" & xIdx & "終了時間"
		xSql = xSql & "     , B_勤怠F.休憩" & xIdx & "時間         = WB_共通_勤怠F.休憩" & xIdx & "時間"
	Next
	For xIdx = 1 To 4
		xSql = xSql & "     , B_勤怠F.単価" & xIdx & "時間         = WB_共通_勤怠F.単価" & xIdx & "時間"
		xSql = xSql & "     , B_勤怠F.単価" & xIdx & "残業時間     = WB_共通_勤怠F.単価" & xIdx & "残業時間"
	Next
	xSql = xSql & "     , B_勤怠F.実労働時間   = WB_共通_勤怠F.実労働時間"
	xSql = xSql & "     , B_勤怠F.残業時間     = WB_共通_勤怠F.残業時間"
	xSql = xSql & "     , B_勤怠F.普通残業時間 = WB_共通_勤怠F.普通残業時間"
	xSql = xSql & "     , B_勤怠F.深夜時間     = WB_共通_勤怠F.深夜時間"
	xSql = xSql & "     , B_勤怠F.深夜残業時間 = WB_共通_勤怠F.深夜残業時間"
	xSql = xSql & "     , B_勤怠F.早出時間     = WB_共通_勤怠F.早出時間"
	xSql = xSql & "     , B_勤怠F.応援ﾌﾗｸﾞ     = CASE WHEN B_勤怠F.入力店舗CD <> WB_共通_勤怠F.店舗CD THEN 1 ELSE 0 END"
	xSql = xSql & "     , B_勤怠F.人件費       = WB_共通_勤怠F.人件費"
	xSql = xSql & "     , B_勤怠F.ｶｳﾝﾄ1        = WB_共通_勤怠F.ｶｳﾝﾄ1"
	xSql = xSql & "     , B_勤怠F.ｶｳﾝﾄ2        = WB_共通_勤怠F.ｶｳﾝﾄ2"
	xSql = xSql & "     , B_勤怠F.ｶｳﾝﾄ3        = WB_共通_勤怠F.ｶｳﾝﾄ3"
	xSql = xSql & "     , B_勤怠F.ﾕｰｻﾞID       = '" & agstrArgument_UserId & "'"
	xSql = xSql & "     , B_勤怠F.更新日付     = '" & agstrArgument_CreateDate & "'"
	xSql = xSql & "  FROM B_勤怠F"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       WB_共通_勤怠F WITH (NOLOCK)"
	xSql = xSql & "    ON B_勤怠F.企業CD = WB_共通_勤怠F.企業CD"
	xSql = xSql & "   AND B_勤怠F.社員CD = WB_共通_勤怠F.社員CD"
	xSql = xSql & "   AND B_勤怠F.年月日 = WB_共通_勤怠F.年月日"
	xSql = xSql & " WHERE WB_共通_勤怠F.SESSIONID = '" & xSessionId & "'"
	xSql = xSql & "   AND WB_共通_勤怠F.作成日時  = '" & xCreateDate & "'"
	'2013/06/03 勤怠ｻﾌﾞの変更対応 by yamamura --s
	xSql = xSql & "   AND WB_共通_勤怠F.実労働時間<>99"
	'2013/06/03 勤怠ｻﾌﾞの変更対応 by yamamura --e

	'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, Nothing, xTempCnt, "cfKintaiDataUpdate_Kintai_RegistKintai(vbs_kintai_data_update_kin.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
		vbs_kintai_data_update_kin_DeadLockFlag = (xResultCode = SQL_NG_DEADLOCK OR xResultCode = SQL_NG_TIMEOUT)
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apblnRetryPossible_tb = True
        Else
            apblnRetryPossible_tb = False
        End If
		Exit Function
    End Select

	'2013/06/03 勤怠ｻﾌﾞの変更対応 by yamamura --s
	'日別実働計算の対象にするためだけの更新
	'UPDATE
	xSql = ""
	xSql = xSql & "UPDATE B_勤怠F WITH (ROWLOCK, UPDLOCK)"
	xSql = xSql & "   SET B_勤怠F.社員CD = WB_共通_勤怠F.社員CD"
	xSql = xSql & "  FROM B_勤怠F"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       WB_共通_勤怠F WITH (NOLOCK)"
	xSql = xSql & "    ON B_勤怠F.企業CD = WB_共通_勤怠F.企業CD"
	xSql = xSql & "   AND B_勤怠F.社員CD = WB_共通_勤怠F.社員CD"
	xSql = xSql & "   AND B_勤怠F.年月日 = WB_共通_勤怠F.年月日"
	xSql = xSql & " WHERE WB_共通_勤怠F.SESSIONID = '" & xSessionId & "'"
	xSql = xSql & "   AND WB_共通_勤怠F.作成日時  = '" & xCreateDate & "'"
	xSql = xSql & "   AND WB_共通_勤怠F.実労働時間 = 99"
	'2013/06/03 勤怠ｻﾌﾞの変更対応 by yamamura --e

	'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, Nothing, xTempCnt, "cfKintaiDataUpdate_Kintai_RegistKintai(vbs_kintai_data_update_kin.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
		vbs_kintai_data_update_kin_DeadLockFlag = (xResultCode = SQL_NG_DEADLOCK OR xResultCode = SQL_NG_TIMEOUT)
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apblnRetryPossible_tb = True
        Else
            apblnRetryPossible_tb = False
        End If
		Exit Function
    End Select

	'INSEERT
	xSql = ""
	xSql = xSql & "INSERT INTO B_勤怠F"
	xSql = xSql & "     ( 企業CD"
	xSql = xSql & "     , 社員CD"
	xSql = xSql & "     , 年月日"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 部署CD"
	xSql = xSql & "     , 勤務区分"
	xSql = xSql & "     , 打刻出勤時間"
	xSql = xSql & "     , 打刻退勤時間"
	xSql = xSql & "     , 出勤時間"
	xSql = xSql & "     , 退勤時間"
	For xIdx = 1 To 3
		xSql = xSql & "     , 打刻休憩" & xIdx & "開始時間"
		xSql = xSql & "     , 打刻休憩" & xIdx & "終了時間"
		xSql = xSql & "     , 休憩" & xIdx & "開始時間"
		xSql = xSql & "     , 休憩" & xIdx & "終了時間"
		xSql = xSql & "     , 休憩" & xIdx & "時間"
	Next
	For xIdx = 1 To 4
		xSql = xSql & "     , 単価" & xIdx & "時間"
		xSql = xSql & "     , 単価" & xIdx & "残業時間"
	Next
	xSql = xSql & "     , 実労働時間"
	xSql = xSql & "     , 残業時間"
	xSql = xSql & "     , 普通残業時間"
	xSql = xSql & "     , 深夜時間"
	xSql = xSql & "     , 深夜残業時間"
	xSql = xSql & "     , 休出残業時間"
	xSql = xSql & "     , 早出時間"
	xSql = xSql & "     , 遅刻時間"
	xSql = xSql & "     , 早退時間"
	xSql = xSql & "     , 入力店舗CD"
	xSql = xSql & "     , 応援ﾌﾗｸﾞ"
	xSql = xSql & "     , 人件費"
	xSql = xSql & "     , ｶｳﾝﾄ1"
	xSql = xSql & "     , ｶｳﾝﾄ2"
	xSql = xSql & "     , ｶｳﾝﾄ3"
	xSql = xSql & "     , 備考"
	xSql = xSql & "     , ﾕｰｻﾞID"
	xSql = xSql & "     , 更新日付"
	xSql = xSql & ") "
	xSql = xSql & "SELECT 企業CD"
	xSql = xSql & "     , 社員CD"
	xSql = xSql & "     , 年月日"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 部署CD"
	xSql = xSql & "     , 勤務区分"
	xSql = xSql & "     , 打刻出勤時間"
	xSql = xSql & "     , 打刻退勤時間"
	xSql = xSql & "     , 出勤時間"
	xSql = xSql & "     , 退勤時間"
	For xIdx = 1 To 3
		xSql = xSql & "     , 打刻休憩" & xIdx & "開始時間"
		xSql = xSql & "     , 打刻休憩" & xIdx & "終了時間"
		xSql = xSql & "     , 休憩" & xIdx & "開始時間"
		xSql = xSql & "     , 休憩" & xIdx & "終了時間"
		xSql = xSql & "     , 休憩" & xIdx & "時間"
	Next
	For xIdx = 1 To 4
		xSql = xSql & "     , 単価" & xIdx & "時間"
		xSql = xSql & "     , 単価" & xIdx & "残業時間"
	Next
	xSql = xSql & "     , 実労働時間"
	xSql = xSql & "     , 残業時間"
	xSql = xSql & "     , 普通残業時間"
	xSql = xSql & "     , 深夜時間"
	xSql = xSql & "     , 深夜残業時間"
	xSql = xSql & "     , 0"
	xSql = xSql & "     , 早出時間"
	xSql = xSql & "     , 0"
	xSql = xSql & "     , 0"
	xSql = xSql & "     , 入力店舗CD"
	xSql = xSql & "     , CASE WHEN 店舗CD <> 入力店舗CD THEN 1 ELSE 0 END"
	xSql = xSql & "     , 人件費"
	xSql = xSql & "     , ｶｳﾝﾄ1"
	xSql = xSql & "     , ｶｳﾝﾄ2"
	xSql = xSql & "     , ｶｳﾝﾄ3"
	xSql = xSql & "     , NULL"
	'↓gap070.exeで勤怠データを取り込めるようにするための仮対応
	'xSql = xSql & "     , '" & agstrArgument_UserId & "'"
	xSql = xSql & "     , CASE WHEN WB_共通_勤怠F.ﾕｰｻﾞID = 'TBP220' THEN WB_共通_勤怠F.ﾕｰｻﾞID ELSE '" & agstrArgument_UserId & "' END"
	xSql = xSql & "     , '" & agstrArgument_CreateDate & "'"
	xSql = xSql & "  FROM WB_共通_勤怠F WITH (NOLOCK)"
	xSql = xSql & " WHERE WB_共通_勤怠F.SESSIONID = '" & xSessionId & "'"
	xSql = xSql & "   AND WB_共通_勤怠F.作成日時  = '" & xCreateDate & "'"
	'2013/06/03 勤怠ｻﾌﾞの変更対応 by yamamura --s
	xSql = xSql & "   AND WB_共通_勤怠F.実労働時間 <> 99 "
	'2013/06/03 勤怠ｻﾌﾞの変更対応 by yamamura --e
	xSql = xSql & "   AND NOT EXISTS (SELECT 'X'"
	xSql = xSql & "                     FROM B_勤怠F"
	xSql = xSql & "                    WHERE B_勤怠F.企業CD = WB_共通_勤怠F.企業CD"
	xSql = xSql & "                      AND B_勤怠F.社員CD = WB_共通_勤怠F.社員CD"
	xSql = xSql & "                      AND B_勤怠F.年月日 = WB_共通_勤怠F.年月日"
	xSql = xSql & "                  )"

	'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, Nothing, xTempCnt, "cfKintaiDataUpdate_Kintai_RegistKintai(vbs_kintai_data_update_kin.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
		vbs_kintai_data_update_kin_DeadLockFlag = (xResultCode = SQL_NG_DEADLOCK OR xResultCode = SQL_NG_TIMEOUT)
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apblnRetryPossible_tb = True
        Else
            apblnRetryPossible_tb = False
        End If
		Exit Function
    End Select
	
	'------------------------------------------------------------
	' ⑤B_応援F
	'------------------------------------------------------------
	'DELETE
	xSql = ""
	xSql = xSql & "DELETE "
	xSql = xSql & "  FROM B_応援F WITH (ROWLOCK)"
	xSql = xSql & " WHERE EXISTS (SELECT 'X'"
	xSql = xSql & "                 FROM WB_共通_勤怠F WITH (NOLOCK)"
	xSql = xSql & "                WHERE WB_共通_勤怠F.SESSIONID = '" & xSessionId & "'"
	xSql = xSql & "                  AND WB_共通_勤怠F.作成日時  = '" & xCreateDate & "'"
	'--▼ Rev 13.9.12 勤怠ｻﾌﾞの変更対応漏れによるﾊﾞｸﾞ対応 by 高木
	xSql = xSql & "   				 AND WB_共通_勤怠F.実労働時間 <> 99 "
	'--▲ Rev 13.9.12
	xSql = xSql & "                  AND B_応援F.企業CD = WB_共通_勤怠F.企業CD"
	xSql = xSql & "                  AND B_応援F.社員CD = WB_共通_勤怠F.社員CD"
	xSql = xSql & "                  AND B_応援F.年月日 = WB_共通_勤怠F.年月日"
	xSql = xSql & "              )"

	'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, Nothing, xTempCnt, "cfKintaiDataUpdate_Kintai_RegistKintai(vbs_kintai_data_update_kin.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
		vbs_kintai_data_update_kin_DeadLockFlag = (xResultCode = SQL_NG_DEADLOCK OR xResultCode = SQL_NG_TIMEOUT)
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apblnRetryPossible_tb = True
        Else
            apblnRetryPossible_tb = False
        End If
		Exit Function
    End Select

	'INSEERT
	xSql = ""
	xSql = xSql & "INSERT INTO B_応援F"
	xSql = xSql & "     ( 企業CD"
	xSql = xSql & "     , 社員CD"
	xSql = xSql & "     , 年月日"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 部署CD"
	xSql = xSql & "     , 打刻応援開始時間"
	xSql = xSql & "     , 打刻応援終了時間"
	xSql = xSql & "     , 応援開始時間"
	xSql = xSql & "     , 応援終了時間"
	xSql = xSql & "     , 実労働時間"
	For xIdx = 1 To 4
		xSql = xSql & "     , 単価" & xIdx & "時間"
	Next
	xSql = xSql & "     , 残業時間"
	xSql = xSql & "     , 人件費"
	xSql = xSql & "     , 応援交通費"
	xSql = xSql & "     , 交通費支払元"

	xSql = xSql & "     , 応援交通費変更フラグ"
	xSql = xSql & "     , 交通費支払元変更フラグ"


	xSql = xSql & "     , ﾕｰｻﾞID"
	xSql = xSql & "     , 更新日付"
	xSql = xSql & ") "
	xSql = xSql & "SELECT 企業CD"
	xSql = xSql & "     , 社員CD"
	xSql = xSql & "     , 年月日"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 部署CD"
	xSql = xSql & "     , 打刻応援開始時間"
	xSql = xSql & "     , 打刻応援終了時間"
	xSql = xSql & "     , 応援開始時間"
	xSql = xSql & "     , 応援終了時間"
	xSql = xSql & "     , 実労働時間"
	For xIdx = 1 To 4
		xSql = xSql & "     , 単価" & xIdx & "時間"
	Next
	xSql = xSql & "     , 残業時間"
	xSql = xSql & "     , 人件費"
	xSql = xSql & "     , 応援交通費"
	xSql = xSql & "     , 交通費支払元"

	xSql = xSql & "     , 応援交通費変更フラグ"
	xSql = xSql & "     , 交通費支払元変更フラグ"

	xSql = xSql & "     , '" & agstrArgument_UserId & "'"
	xSql = xSql & "     , '" & agstrArgument_CreateDate & "'"
	xSql = xSql & "  FROM WB_共通_応援F WITH (NOLOCK)"
	xSql = xSql & " WHERE WB_共通_応援F.SESSIONID = '" & xSessionId & "'"
	xSql = xSql & "   AND WB_共通_応援F.作成日時  = '" & xCreateDate & "'"

	'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, Nothing, xTempCnt, "cfKintaiDataUpdate_Kintai_RegistKintai(vbs_kintai_data_update_kin.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
		vbs_kintai_data_update_kin_DeadLockFlag = (xResultCode = SQL_NG_DEADLOCK OR xResultCode = SQL_NG_TIMEOUT)
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apblnRetryPossible_tb = True
        Else
            apblnRetryPossible_tb = False
        End If
		Exit Function
    End Select

	'------------------------------------------------------------
	' 月給者人件費を更新
	'------------------------------------------------------------
	xSql = ""
	xSql = xSql & "UPDATE B_応援F WITH (ROWLOCK, UPDLOCK)"
	xSql = xSql & "   SET B_応援F.人件費 =  CASE WHEN VM_店舗別勤怠設定.月給計上 = 1"
	xSql = xSql & "                             THEN 0"
	xSql = xSql & "                         ELSE"
	xSql = xSql & "                             CASE WHEN VM_店舗別勤怠設定.人件費まるめ区分 = 1"
	xSql = xSql & "                                 THEN (B_応援F.実労働時間 * WK_TBL.月給人件費) / WK_TBL.実労働時間"
	xSql = xSql & "                             ELSE"
	xSql = xSql & "                                 CASE VM_店舗別勤怠設定.金額計算端数"
	xSql = xSql & "                                 WHEN 0"
	xSql = xSql & "                                     THEN CEILING((B_応援F.実労働時間 * WK_TBL.月給人件費) / WK_TBL.実労働時間)"
	xSql = xSql & "                                 WHEN 1"
	xSql = xSql & "                                     THEN FLOOR((B_応援F.実労働時間 * WK_TBL.月給人件費) / WK_TBL.実労働時間)"
	xSql = xSql & "                                 ELSE"
	xSql = xSql & "                                     ROUND((B_応援F.実労働時間 * WK_TBL.月給人件費) / WK_TBL.実労働時間, 0)"
	xSql = xSql & "                                 END"
	xSql = xSql & "                             END"
	xSql = xSql & "                         END"

	xSql = xSql & "  FROM B_応援F"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT WB_共通_勤怠ｻﾌﾞF.企業CD"
	xSql = xSql & "             , WB_共通_勤怠ｻﾌﾞF.社員CD"
	xSql = xSql & "             , WB_共通_勤怠ｻﾌﾞF.年月日"
	xSql = xSql & "             , B_勤怠F.実労働時間"
	xSql = xSql & "             , WB_共通_勤怠ｻﾌﾞF.月給人件費"
	xSql = xSql & "          FROM WB_共通_勤怠ｻﾌﾞF"
	xSql = xSql & "          LEFT JOIN"
	xSql = xSql & "               M_社員"
	xSql = xSql & "            ON WB_共通_勤怠ｻﾌﾞF.企業CD = M_社員.企業CD"
	xSql = xSql & "           AND WB_共通_勤怠ｻﾌﾞF.社員CD = M_社員.社員CD"
	xSql = xSql & "          LEFT JOIN"
	xSql = xSql & "               B_勤怠F"
	xSql = xSql & "            ON WB_共通_勤怠ｻﾌﾞF.企業CD = B_勤怠F.企業CD"
	xSql = xSql & "           AND WB_共通_勤怠ｻﾌﾞF.社員CD = B_勤怠F.社員CD"
	xSql = xSql & "           AND WB_共通_勤怠ｻﾌﾞF.年月日 = B_勤怠F.年月日"
	xSql = xSql & "         WHERE WB_共通_勤怠ｻﾌﾞF.SESSIONID = '" & xSessionId & "'"
	xSql = xSql & "           AND WB_共通_勤怠ｻﾌﾞF.作成日時 = '" & agstrArgument_CreateDate & "'"
	xSql = xSql & "           AND M_社員.給与区分 = 0"
	xSql = xSql & "           AND B_勤怠F.実労働時間 <> 0"
	xSql = xSql & "       ) WK_TBL"
	xSql = xSql & "    ON B_応援F.企業CD = WK_TBL.企業CD"
	xSql = xSql & "   AND B_応援F.社員CD = WK_TBL.社員CD"
	xSql = xSql & "   AND B_応援F.年月日 = WK_TBL.年月日"

    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       B_勤怠F"
    xSql = xSql & "    ON B_応援F.企業CD = B_勤怠F.企業CD"
    xSql = xSql & "   AND B_応援F.社員CD = B_勤怠F.社員CD"
    xSql = xSql & "   AND B_応援F.年月日 = B_勤怠F.年月日"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       VM_店舗別勤怠設定"
    xSql = xSql & "    ON B_勤怠F.企業CD = VM_店舗別勤怠設定.企業CD"
    xSql = xSql & "   AND B_勤怠F.店舗CD = VM_店舗別勤怠設定.店舗CD"
	xSql = xSql & " WHERE WK_TBL.企業CD Is Not Null"


	'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, Nothing, xTempCnt, "cfKintaiDataUpdate_Kintai_RegistKintai(vbs_kintai_data_update_kin.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
		vbs_kintai_data_update_kin_DeadLockFlag = (xResultCode = SQL_NG_DEADLOCK OR xResultCode = SQL_NG_TIMEOUT)
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apblnRetryPossible_tb = True
        Else
            apblnRetryPossible_tb = False
        End If
		Exit Function
    End Select	
	
	'------------------------------------------------------------
	' 『B_ﾀｲﾑﾚｺｰﾀﾞｰF』データ登録 (勤怠データ更新日時よりも古い かつ 未処理の打刻データはエラーとする)
	'------------------------------------------------------------
	xSql = ""
	xSql = xSql & "UPDATE B_ﾀｲﾑﾚｺｰﾀﾞｰF WITH (ROWLOCK, UPDLOCK)"
	xSql = xSql & "   SET 処理ステータス = 1"
	xSql = xSql & "  FROM B_ﾀｲﾑﾚｺｰﾀﾞｰF"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       WB_共通_勤怠F WITH (NOLOCK)"
	xSql = xSql & "    ON B_ﾀｲﾑﾚｺｰﾀﾞｰF.企業CD = WB_共通_勤怠F.企業CD"
	xSql = xSql & "   AND B_ﾀｲﾑﾚｺｰﾀﾞｰF.社員CD = WB_共通_勤怠F.社員CD"
	xSql = xSql & "   AND B_ﾀｲﾑﾚｺｰﾀﾞｰF.年月日 = WB_共通_勤怠F.年月日"
	xSql = xSql & " WHERE WB_共通_勤怠F.SESSIONID = '" & xSessionId & "'"
	xSql = xSql & "   AND WB_共通_勤怠F.作成日時  = '" & xCreateDate & "'"
	xSql = xSql & "   AND B_ﾀｲﾑﾚｺｰﾀﾞｰF.打刻日時  <= '" & agstrArgument_CreateDate & "'"
	xSql = xSql & "   AND B_ﾀｲﾑﾚｺｰﾀﾞｰF.処理ステータス = 0"

	'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, Nothing, xTempCnt, "cfKintaiDataUpdate_Kintai_RegistKintai(vbs_kintai_data_update_kin.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
		vbs_kintai_data_update_kin_DeadLockFlag = (xResultCode = SQL_NG_DEADLOCK OR xResultCode = SQL_NG_TIMEOUT)
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apblnRetryPossible_tb = True
        Else
            apblnRetryPossible_tb = False
        End If
		Exit Function
    End Select
	
	'正常終了
	cfKintaiDataUpdate_Kintai_RegistKintai = True
	
End Function



Sub csKintaiDataUpdate_Kintai_GetZangyoTimeArray(xTankaTime(), xRstS1, xRstE1, xRstS2, xRstE2, xRstS3, xRstE3, xKinS, xKinE, xKihon, xZanTimeSum, rOutZanTime)
'************************************************************************
'*  関数名		: Function csKintaiDataUpdate_Kintai_GetZangyoTimeArray() 
'*  機能概要	: 時間帯別の残業時間を取得
'*  引数		: xTankaTime(3)   : 単価1～4開始時間
'*				: xRstS1          : 休憩1開始時間
'*				: xRstE1          : 休憩1終了時間
'*				: xRstS2          : 休憩2開始時間
'*				: xRstE2          : 休憩2終了時間
'*				: xRstS3          : 休憩3開始時間
'*				: xRstE3          : 休憩3終了時間
'*				: xKinS           : 出勤時間
'*				: xKinE           : 退勤時間(応援の場合は応援終了時間)
'*				: xKihon          : 基本勤務時間
'*				: xZanTimeSum     : 総残業時間
'*				: rOutZanTime(3)  : (OUT)単価1～4残業時間
'*  戻り値		: SQL文字列
'*  備考		:
'*  更新履歴	: Rev 11.12.12 新規作成 by 鈴木
'************************************************************************
	
	'出力変数初期化
	rOutZanTime(0) = 0
	rOutZanTime(1) = 0
	rOutZanTime(2) = 0
	rOutZanTime(3) = 0
	
	'総残業時間が0の場合は処理を行わない
	If xZanTimeSum = 0 Then
		Exit Sub
	End If
	
	'★ 単価1残業時間の算出
	If xTankaTime(1) = "" Then
		'単価2開始時間が未入力 ⇒ 単価1にすべての残業時間を計上
		rOutZanTime(0) = xZanTimeSum
	Else
		'単価2開始時間が入力されている ⇒ 単価1開始時間～単価2開始時間の残業時間を取得
		rOutZanTime(0) = cfKintaiCommon_GetZangyo(xTankaTime(0), xTankaTime(1), xRstS1, xRstE1, xRstS2, xRstE2, xRstS3, xRstE3, xKinS, xKinE, xKihon, 0, xTankaTime)
		'★ 単価2残業時間の算出
		If xTankaTime(2) = "" Then
			'単価3開始時間が未入力 ⇒ 残りの残業時間を単価2に計上
			rOutZanTime(1) = xZanTimeSum - rOutZanTime(0)
		Else
			'単価3開始時間が入力されている ⇒ 単価2開始時間～単価3開始時間の残業時間を取得
			rOutZanTime(1) = cfKintaiCommon_GetZangyo(xTankaTime(1), xTankaTime(2), xRstS1, xRstE1, xRstS2, xRstE2, xRstS3, xRstE3, xKinS, xKinE, xKihon, 0, xTankaTime)
			'★ 単価3残業時間の算出
			If xTankaTime(3) = "" Then
				'単価4開始時間が未入力 ⇒ 残りの残業時間を単価3に計上
				rOutZanTime(2) = xZanTimeSum - (rOutZanTime(0) + rOutZanTime(1))
			Else
				'単価4開始時間が入力されている ⇒ 単価3開始時間～単価4開始時間の残業時間を取得
				rOutZanTime(2) = cfKintaiCommon_GetZangyo(xTankaTime(2), xTankaTime(3), xRstS1, xRstE1, xRstS2, xRstE2, xRstS3, xRstE3, xKinS, xKinE, xKihon, 0, xTankaTime)
				'★ 単価4残業時間の算出 ⇒ 残りの残業時間を単価4に計上
				rOutZanTime(3) = xZanTimeSum - (rOutZanTime(0) + rOutZanTime(1) + rOutZanTime(2))
			End If
		End If
	End If
	
End Sub


Function cfKintaiDataUpdate_Kintai_GetNikkyu(xNikkyu, xKinmuJikan, xOuenJikan, xMarumeKubun, xHasuKubun)
'************************************************************************
'*  関数名		: Function cfKintaiDataUpdate_Kintai_GetNikkyu() 
'*  機能概要	: 応援店舗での日給を取得
'*  引数		: xNikkyu      : 日給
'*				: xKinmuJikan  : 総勤務時間
'*				: xOuenJikan   : 応援勤務時間
'*				: xMarumeKubun : 人件費まるめ区分(0:まるめ 1:まるめなし)
'*				: xHasuKubun   : 人件費まるめ端数区分(0:切上 1:切捨 2:四捨五入)
'*  戻り値		: SQL文字列
'*  備考		:
'*  更新履歴	: Rev 11.12.12 新規作成 by 鈴木
'************************************************************************
	Dim xReturn
	xReturn = 0
	If CCur(xKinmuJikan) <> 0 Then
		xReturn = (CCur(xNikkyu) * CCur(xOuenJikan)) / CCur(xKinmuJikan)
	End If
	If CStr(xMarumeKubun) = "0" Then
		xReturn = cfKintaiCommon_RoundNumber(CInt(xHasuKubun), xReturn)
    End If
	cfKintaiDataUpdate_Kintai_GetNikkyu = xReturn
End Function


Function cfKintaiDataUpdate_Kintai_GetKotsuhi(ByVal vKigyoCd, ByVal vShainCd, ByVal vYMD, ByVal vstrKubunShubetsu, ByRef rKotsuhi)
'************************************************************************
'*  関数名      : Function cfKintaiDataUpdate_Kintai_GetKotsuhi() 
'*  機能概要    : 交通費（調整前）の取得
'*  引数        : ByVal vKigyoCd          : 企業CD
'*              : ByVal vShainCd          : 社員CD
'*              : ByVal vYMD              : 年月日
'*              : ByVal vstrKubunShubetsu : 勤務区分の種別
'*              : ByRef rKotsuhi          : 交通費（調整前）
'*  戻り値      : True:成功、False:失敗
'*  備考        :
'*  更新履歴    : Rev 15.6.25  応援交通費対応 勤怠ｻﾌﾞ更新処理条件追加 by 吉村
'*              : Rev 15.11.12 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
	Dim xNissu
	Dim xSql
	Dim xParameterList
	Dim xResultCode
	
	cfKintaiDataUpdate_Kintai_GetKotsuhi = True
	
	Select Case CStr(agclsShainSetting.KotsuhiKubun)
	Case "0" '交通費区分が月単位
		Select Case CStr(agclsShainSetting.KotsuhiKeijyo)
		Case "0" '交通費計上が日割の場合
			If (CInt(Right(vYMD, 2)) > CInt(agclsShainSetting.ShimeDay)) Or CStr(agclsShainSetting.ShimeDay) = "99" Then
				xNissu = Day(DateAdd("d", -1, DateAdd("m", 1, CDate(Left(vYMD, 8) & "01"))))
			Else
				xNissu = Day(DateAdd("d", -1, CDate(Left(vYMD, 8) & "01")))
			End If
			rKotsuhi = Round(CCur(agclsShainSetting.Kotsuhi) / xNissu, 0)
		Case Else '交通費計上が月末日に一括計上
		    rKotsuhi = 0
		End Select
	Case Else '交通費区分が日単位
		Select Case vstrKubunShubetsu
		Case "0" '勤務区分の種別が出勤の場合
			'既に勤怠入力などから入力済みの場合、B_勤怠ｻﾌﾞF.交通費の値。そうでない場合、社員マスタの値。
			Set xParameterList = New ParameterList
			xSql = ""
			xSql = xSql & "SELECT"
			xSql = xSql & " [B_勤怠ｻﾌﾞF].[交通費]"
			xSql = xSql & " FROM [B_勤怠ｻﾌﾞF]"
			xSql = xSql & " WHERE EXISTS"
			xSql = xSql & "(SELECT * FROM [B_勤怠修正F]"
    		xSql = xSql & " WHERE [B_勤怠修正F].[企業CD] = [B_勤怠ｻﾌﾞF].[企業CD]"
    		xSql = xSql & " AND [B_勤怠修正F].[社員CD] = [B_勤怠ｻﾌﾞF].[社員CD]"
    		xSql = xSql & " AND [B_勤怠修正F].[年月日] = [B_勤怠ｻﾌﾞF].[年月日]"
			xSql = xSql & ")"
    		xSql = xSql & " AND [B_勤怠ｻﾌﾞF].[企業CD] = ?"
    		xSql = xSql & " AND [B_勤怠ｻﾌﾞF].[社員CD] = ?"
    		xSql = xSql & " AND [B_勤怠ｻﾌﾞF].[年月日] = ?"
			Call xParameterList.AddNumeric(vKigyoCd, 8, 0)  '企業CD:Numeric(8, 0)
			Call xParameterList.AddNumeric(vShainCd, 8, 0)  '社員CD:Numeric(8, 0)
			Call xParameterList.AddVarchar(vYMD, 10)        '年月日:Varchar(10)

			'SQL実行
            xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, rKotsuhi, "cfKintaiDataUpdate_Kintai_GetKotsuhi(vbs_kintai_data_update_kin.asp):", SESSION("PROCID"), False)
            Select Case xResultCode
            Case SQL_SUCCESS

			Case SQL_DATA_NONE
				rKotsuhi = agclsShainSetting.Kotsuhi
			Case Else
                'SQL_NG
                cfKintaiDataUpdate_Kintai_GetKotsuhi = False
                If cfSystemRetryPossible(xResultCode) Then
                    apblnRetryPossible_tb = True
                Else
                    apblnRetryPossible_tb = False
                End If
			End Select

			Set xParameterList = Nothing
		Case "1" '勤務区分の種別が休暇の場合
			rKotsuhi = 0
		End Select
	End Select
	
End Function
%>
