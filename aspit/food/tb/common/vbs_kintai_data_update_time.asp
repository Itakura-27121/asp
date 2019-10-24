<!-- vbs_kintai_data_update_time.asp Rev 15.6.25 -->
<%

Function cfKintaiDataUpdate_Time()
'************************************************************************
'*  関数名　　: Function cfKintaiDataUpdate_Time() 
'*  機能概要　: 勤怠データ更新共通処理(タイムレコーダー)
'*  引数　　　: 無し
'*  戻り値　　: 処理結果コード
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.12 新規作成 by 鈴木
'*  更新履歴　: Rev 12.12.26 休憩自動打刻対応を追加 by 神田
'*            : Rev 13.10.4  退勤打刻後のカウント打刻時、人件費計算処理を実行する　by 高木
'*            : Rev 14.5.13  出勤時間>=退勤時間の場合はｴﾗｰで返す by 西野
'*            : Rev 14.7.10  WB_勤怠ﾃﾞｰﾀ更新F.社員区分 にマスタ値をセットする処理追加　by 土井
'*            : Rev 14.10.28 自動休憩時間セット処理の不具合対応　by 土井
'*            : Rev 15.4.8   エラーログ出力関数呼び出し時の不具合(引数不足)対応 by 福岡
'************************************************************************
	Dim xResult
	
On Error Resume Next
	
	cfKintaiDataUpdate_Time = G_CON_TB_RETURN_VAL_DB_ERROR
	
	'------------------------------------------------------------
	' 社員情報取得
	'------------------------------------------------------------
	Select Case agclsShainSetting.GetShainSetting(agstrArgument_KigyoCd, agstrArgument_ShainCd)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Time(vbs_kintai_data_update_time.asp):社員情報取得エラー:" & err.Description, "Error", SESSION("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
			Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Time(vbs_kintai_data_update_time.asp):社員情報なし", "Error", SESSION("PROCID"))
			Exit Function
	End Select
	'基準日セット
	Call agclsShainSetting.SetKijyunYMD(agstrArgument_YMD)
	
	
	'------------------------------------------------------------
	' 打刻データクラスに打刻情報をセット
	'------------------------------------------------------------
	Call agclsDakokuData.SetDakokuData(agstrArgument_KigyoCd _
									, agstrArgument_ShainCd _
									, agstrArgument_YMD _
									, agstrArgument_DakokuKubun _
									, agstrArgument_DakokuTime _
									, agstrArgument_DakokuTimeRounded _
									, agstrArgument_Count _
									, agstrArgument_OuenSakiTenpoCd _
									, agclsShainSetting.TenpoCd _
									, agclsShainSetting.BushoCd _
									, agclsShainSetting.DateChangeTime)
	
	
	'------------------------------------------------------------
	' 勤怠締済みかどうかチェック
	'------------------------------------------------------------
	If Not agclsDakokuData.IsNotShimeZumi() Then
		Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Kintai(vbs_kintai_data_update_kin.asp):勤怠締済みのため処理不可", "Error", SESSION("PROCID"))
		'打刻データのエラーフラグを立てる
		Call agclsDakokuData.UpdateDBStatus(1, agstrArgument_UserId, agstrArgument_CreateDate)
		'処理終了
		cfKintaiDataUpdate_Time = G_CON_TB_RETURN_VAL_SHIME_ZUMI
		Exit Function
	End If
	
	
	'------------------------------------------------------------
	' 勤怠確認済みかどうかチェック
	'------------------------------------------------------------
	If Not agclsDakokuData.IsNotKakuninZumi(agclsShainSetting.KintaiKakuninKubun) Then
		Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Kintai(vbs_kintai_data_update_kin.asp):勤怠確認済みのため処理不可", "Error", SESSION("PROCID"))
		'打刻データのエラーフラグを立てる
		Call agclsDakokuData.UpdateDBStatus(1, agstrArgument_UserId, agstrArgument_CreateDate)
		'処理終了
		cfKintaiDataUpdate_Time = G_CON_TB_RETURN_VAL_KAKUNINZUMI
		Exit Function
	End If
	
	
	'------------------------------------------------------------
	' 処理対象打刻データが最新かどうかチェック
	'------------------------------------------------------------
	If Not agclsDakokuData.IsNewestDakoku() Then
		Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Time(vbs_kintai_data_update_time.asp):最新打刻ではないため処理不可", "Error", SESSION("PROCID"))
		'打刻データのエラーフラグを立てる
		Call agclsDakokuData.UpdateDBStatus(1, agstrArgument_UserId, agstrArgument_CreateDate)
		'処理終了
		cfKintaiDataUpdate_Time = G_CON_TB_RETURN_VAL_DAKOKUERR
		Exit Function
	End If
	
	
	'------------------------------------------------------------
	' 打刻データ登録処理実行
	'------------------------------------------------------------
	xResult = cfKintaiDataUpdate_Time_DakokuRegist()
	If xResult <> G_CON_TB_RETURN_VAL_SUCCESS Then
		Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Time(vbs_kintai_data_update_time.asp):打刻データ登録処理エラー", "Error", SESSION("PROCID"))
		'処理終了 ※打刻データのフラグ更新は既に行われている
		cfKintaiDataUpdate_Time = xResult
		Exit Function
	End If
	
	
    '▼（Rev 13.10.4）退勤打刻後のカウント打刻時、人件費計算処理を実行する　by 高木
	'------------------------------------------------------------
	' 人件費計算
	'------------------------------------------------------------
	Select Case CInt(agclsDakokuData.DakokuKubun)
	Case G_CON_TB_DAKOKU_KUBUN_TAIKIN
	'-- 退勤打刻
		xResult = cfKintaiDataUpdate_Time_Jinkenhi()
		If xResult <> G_CON_TB_RETURN_VAL_SUCCESS Then
			Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Time(vbs_kintai_data_update_time.asp):人件費計算処理エラー", "Error", SESSION("PROCID"))
			cfKintaiDataUpdate_Time = xResult
			Exit Function
		End If
	Case G_CON_TB_DAKOKU_KUBUN_COUNT1, G_CON_TB_DAKOKU_KUBUN_COUNT2, G_CON_TB_DAKOKU_KUBUN_COUNT3
	'-- カウント打刻
	    '------------------------------------------------------------
	    ' 退勤打刻済みかチェック
	    '------------------------------------------------------------
	    If agclsDakokuData.IsTaikinDakokuZumi() Then
	        '-- 退勤打刻後のカウント打刻時、人件費計算処理を実行
		    xResult = cfKintaiDataUpdate_Time_Jinkenhi()
		    If xResult <> G_CON_TB_RETURN_VAL_SUCCESS Then
			    Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Time(vbs_kintai_data_update_time.asp):人件費計算処理エラー", "Error", SESSION("PROCID"))
			    cfKintaiDataUpdate_Time = xResult
			    Exit Function
		    End If
		End If
	End Select
    '▲（Rev 13.10.4）

	
	'正常終了
	cfKintaiDataUpdate_Time = G_CON_TB_RETURN_VAL_SUCCESS
	
End Function


Function cfKintaiDataUpdate_Time_DakokuRegist()
'************************************************************************
'*  関数名		: Function cfKintaiDataUpdate_Time_DakokuRegist() 
'*  機能概要    : 打刻データ登録処理を実行
'*  引数		: 無し
'*  戻り値		: G_CON_TB_RETURN_VAL_SUCCESS   : 正常終了
'*				: G_CON_TB_RETURN_VAL_DAKOKUERR : 打刻マージエラー
'*				: G_CON_TB_RETURN_VAL_DB_ERROR  : DBエラー
'*  備考		: 
'*  更新履歴	: Rev 11.12.12 新規作成 by 鈴木
'*              : Rev 12.6.25 デッドロック対応 by 鈴木
'************************************************************************
	Dim xResult
	Dim xStatus
	Dim xRetry
	Dim objBASP
	
On Error Resume Next
	
	cfKintaiDataUpdate_Time_DakokuRegist = G_CON_TB_RETURN_VAL_DB_ERROR
	
	'----------------------------------------------------
	' 打刻データの勤怠登録処理を実行(トランザクション)
	'----------------------------------------------------
	For xRetry = 0 To 3
		
		'初回時 or デッドロック発生時 ⇒ 処理実行
		If (xRetry = 0) Or (agclsDakokuData.DeadLockFlag = True) Then
			
			agclsDakokuData.DeadLockFlag = False
			
			'リトライの場合はログ出力
			If xRetry > 0 Then
				Set objBASP = Server.CreateObject("BASP21")
				objBASP.Sleep 5
				Set objBASP = Nothing
				Call csOutputLogTxt(0, "cfKintaiDataUpdate_Time_DakokuRegist(vbs_kintai_data_update_time.asp):リトライ開始[" & xRetry & "]回目", "Error", SESSION("PROCID"))
			End If
			
			'***** トランザクション *****
			'objConn.begintrans
			
			'処理実行
			xResult = G_CON_TB_RETURN_VAL_DB_ERROR
			Select Case CInt(agclsDakokuData.DakokuKubun)
				Case G_CON_TB_DAKOKU_KUBUN_SHUKKIN
					xResult = cfKintaiDataUpdate_Time_DakokuRegist_Shukkin()
				Case G_CON_TB_DAKOKU_KUBUN_TAIKIN
					xResult = cfKintaiDataUpdate_Time_DakokuRegist_Taikin()
				Case G_CON_TB_DAKOKU_KUBUN_NYUTEN
					xResult = cfKintaiDataUpdate_Time_DakokuRegist_Nyuten()
				Case G_CON_TB_DAKOKU_KUBUN_SHUTEN	'出店打刻の場合 ⇒ 処理を行わない(入店打刻とペアで処理を行う)
					xResult = G_CON_TB_RETURN_VAL_SUCCESS
				Case G_CON_TB_DAKOKU_KUBUN_REST_START
					xResult = cfKintaiDataUpdate_Time_DakokuRegist_Rest(agclsDakokuData.DakokuTime, agclsDakokuData.MarumeTime, "", "")
				Case G_CON_TB_DAKOKU_KUBUN_REST_END
					xResult = cfKintaiDataUpdate_Time_DakokuRegist_Rest("", "", agclsDakokuData.DakokuTime, agclsDakokuData.MarumeTime)
				Case G_CON_TB_DAKOKU_KUBUN_REST_MINUTE
					xResult = cfKintaiDataUpdate_Time_DakokuRegist_RestMinute(agclsDakokuData.Count)
				Case G_CON_TB_DAKOKU_KUBUN_COUNT1, G_CON_TB_DAKOKU_KUBUN_COUNT2, G_CON_TB_DAKOKU_KUBUN_COUNT3
					xResult = cfKintaiDataUpdate_Time_DakokuRegist_Count()
			End Select
			
			'処理結果確認
			If xResult = G_CON_TB_RETURN_VAL_SUCCESS Then
				'処理成功時
				'***** コミット *****
				'objconn.committrans
				'リトライループから出る
				xRetry = 9
			Else
				'処理エラー時
				'***** ロールバック *****
				'objconn.rollbacktrans
				'デッドロック以外のエラーの場合 ⇒ リトライループから出る
				If (agclsDakokuData.DeadLockFlag = False) Then
					xRetry = 9
				End If
			End If
			
		End If
		
	Next
	
	
	'----------------------------------------------------
	' 打刻データの処理ステータスを更新
	'----------------------------------------------------
	xStatus = 1
	If xResult = G_CON_TB_RETURN_VAL_SUCCESS Then
		xStatus = 9
	End If
	Select Case CInt(agclsDakokuData.DakokuKubun)
		
		'入店打刻の場合 ⇒ ペアとなる出店打刻も一緒に処理フラグ更新を行う
		Case G_CON_TB_DAKOKU_KUBUN_NYUTEN
			Call agclsDakokuData.UpdateDBStatusAll(xStatus, agstrArgument_UserId, agstrArgument_CreateDate)
		
		'出店打刻の場合 ⇒ 処理フラグを未処理のままにする(次回打刻が入店以外の場合強制的にエラー打刻となる)
		Case G_CON_TB_DAKOKU_KUBUN_SHUTEN
		
		'退勤打刻の場合 ⇒ 未処理の打刻データを残さないようにする
		Case G_CON_TB_DAKOKU_KUBUN_TAIKIN
			'自打刻データを処理結果に応じて更新
			Call agclsDakokuData.UpdateDBStatus(xStatus, agstrArgument_UserId, agstrArgument_CreateDate)
			'自打刻データ以外で未処理の打刻はエラー打刻とする
			Call agclsDakokuData.UpdateDBStatusAll(1, agstrArgument_UserId, agstrArgument_CreateDate)
		
		'上記以外の場合 ⇒ 自打刻データは処理結果に応じて更新
		Case Else
			Call agclsDakokuData.UpdateDBStatus(xStatus, agstrArgument_UserId, agstrArgument_CreateDate)
	
	End Select
	
	'正常終了
	cfKintaiDataUpdate_Time_DakokuRegist = xResult
	
End function


Function cfKintaiDataUpdate_Time_DakokuRegist_Shukkin()
'************************************************************************
'*  関数名		: Function cfKintaiDataUpdate_Time_DakokuRegist_Shukkin() 
'*  機能概要	: 打刻データ登録(出勤)
'*  引数		: 無し
'*  戻り値		: G_CON_TB_RETURN_VAL_SUCCESS   : 正常終了
'*				: G_CON_TB_RETURN_VAL_DAKOKUERR : 打刻マージエラー
'*				: G_CON_TB_RETURN_VAL_DB_ERROR  : DBエラー
'*  備考		: 
'*  更新履歴	: Rev 11.12.12 新規作成 by 鈴木
'************************************************************************
	
On Error Resume Next
	
	cfKintaiDataUpdate_Time_DakokuRegist_Shukkin = G_CON_TB_RETURN_VAL_DB_ERROR
	
	'----------------------------------------------------
	' 勤怠データの登録・更新処理
	'----------------------------------------------------
	Select Case agclsBKintaiF.GetKintaiData(agclsDakokuData.KigyoCd, agclsDakokuData.ShainCd, agclsDakokuData.YMD, True)
		Case SQL_NG
			Exit Function
		'勤怠データが存在しない場合 ⇒ 登録処理を実行
		Case SQL_DATA_NONE
			If Not agclsDakokuData.InsertKintaiData(agstrArgument_UserId, agstrArgument_CreateDate) Then
				Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Time_DakokuRegist_Shukkin(vbs_kintai_data_update_time.asp):勤怠データ登録エラー", "Error", SESSION("PROCID"))
				Exit Function
			End If
		'勤怠データが存在する場合 ⇒ 更新処理を実行
		Case SQL_SUCCESS
			'出勤打刻が可能かどうかをチェック
			If agclsBKintaiF.CanShukkinDakoku = False Then
				'打刻マージエラー
				Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Time_DakokuRegist_Shukkin(vbs_kintai_data_update_time.asp):勤怠入力済みのため出勤打刻不可", "Error", SESSION("PROCID"))
				cfKintaiDataUpdate_Time_DakokuRegist_Shukkin = G_CON_TB_RETURN_VAL_DAKOKUERR
				Exit Function
			End If
			'更新処理実行
			If Not agclsDakokuData.UpdateKintaiData(agstrArgument_UserId, agstrArgument_CreateDate, agclsBKintaiF.IsKyuka) Then
				Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Time_DakokuRegist_Shukkin(vbs_kintai_data_update_time.asp):勤怠データ更新エラー", "Error", SESSION("PROCID"))
				Exit Function
			End If
	End Select
	
	'----------------------------------------------------
	' 所属店舗以外での打刻の場合 ⇒ 応援開始データ登録
	'----------------------------------------------------
	If CStr(agclsDakokuData.ShozokuTenpoCd) <> CStr(agclsDakokuData.DakokuTenpoCd) Then
		If Not agclsDakokuData.RegistOuenStart(agclsDakokuData.DakokuTenpoCd, agclsDakokuData.DakokuTime, agclsDakokuData.MarumeTime, agstrArgument_UserId, agstrArgument_CreateDate, True) Then
			Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Time_DakokuRegist_Shukkin(vbs_kintai_data_update_time.asp):応援開始データ登録処理エラー", "Error", SESSION("PROCID"))
			Exit Function
		End If
	End If
	
	'正常終了
	cfKintaiDataUpdate_Time_DakokuRegist_Shukkin = G_CON_TB_RETURN_VAL_SUCCESS
	
End Function


Function cfKintaiDataUpdate_Time_DakokuRegist_Taikin()
'************************************************************************
'*  関数名		: Function cfKintaiDataUpdate_Time_DakokuRegist_Taikin() 
'*  機能概要	: 打刻データ登録(退勤)
'*  引数		: 無し
'*  戻り値		: G_CON_TB_RETURN_VAL_SUCCESS   : 正常終了
'*				: G_CON_TB_RETURN_VAL_DAKOKUERR : 打刻マージエラー
'*				: G_CON_TB_RETURN_VAL_DB_ERROR  : DBエラー
'*  備考		: 
'*  更新履歴	: Rev 11.12.12 新規作成 by 鈴木
'*  更新履歴	: Rev 14.5.13  出勤時間>=退勤時間の場合はｴﾗｰで返す by 西野
'************************************************************************
	
On Error Resume Next
	
	cfKintaiDataUpdate_Time_DakokuRegist_Taikin = G_CON_TB_RETURN_VAL_DB_ERROR
	
	'----------------------------------------------------
	' 勤怠データの登録・更新処理
	'----------------------------------------------------
	Select Case agclsBKintaiF.GetKintaiData(agclsDakokuData.KigyoCd, agclsDakokuData.ShainCd, agclsDakokuData.YMD, True)
		Case SQL_NG
			Exit Function
		'勤怠データが存在しない場合 ⇒ 登録処理を実行
		Case SQL_DATA_NONE
			If Not agclsDakokuData.InsertKintaiData(agstrArgument_UserId, agstrArgument_CreateDate) Then
				Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Time_DakokuRegist_Taikin(vbs_kintai_data_update_time.asp):勤怠データ登録エラー", "Error", SESSION("PROCID"))
				Exit Function
			End If
		'勤怠データが存在する場合 ⇒ 更新処理を実行
		Case SQL_SUCCESS
			'退勤時間が入力済み ⇒ 打刻マージエラー
			If (agclsBKintaiF.DakokuTaikinTime <> "") Or (agclsBKintaiF.TaikinTime <> "") Then
				Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Time_DakokuRegist_Taikin(vbs_kintai_data_update_time.asp):退勤入力済みのため退勤打刻不可", "Error", SESSION("PROCID"))
				cfKintaiDataUpdate_Time_DakokuRegist_Taikin = G_CON_TB_RETURN_VAL_DAKOKUERR
				Exit Function
			End If
			'更新処理実行
			If Not agclsDakokuData.UpdateKintaiData(agstrArgument_UserId, agstrArgument_CreateDate, agclsBKintaiF.IsKyuka) Then
				Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Time_DakokuRegist_Taikin(vbs_kintai_data_update_time.asp):勤怠データ更新エラー", "Error", SESSION("PROCID"))
				Exit Function
			End If
	End Select
	
	'----------------------------------------------------
	' 所属店舗以外での退勤打刻の場合 ⇒ 応援終了データ登録
	'----------------------------------------------------
	If CStr(agclsDakokuData.ShozokuTenpoCd) <> CStr(agclsDakokuData.DakokuTenpoCd) Then
		If Not agclsDakokuData.RegistOuenEnd(agclsDakokuData.DakokuTenpoCd, agclsDakokuData.DakokuTime, agclsDakokuData.MarumeTime, agstrArgument_UserId, agstrArgument_CreateDate, True) Then
			Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Time_DakokuRegist_Taikin(vbs_kintai_data_update_time.asp):応援終了データ登録エラー", "Error", SESSION("PROCID"))
			Exit Function
		End If
	End If

	'----------------------------------------------------
	' 自動休憩時間の登録
	'----------------------------------------------------
	If Not cfKintaiDataUpdate_Time_AutoRestSet( _
	         agclsBKintaiF.ShukkinTime, agclsDakokuData.MarumeTime, _
	         agclsBKintaiF.DakokuRestStartTime(1), agclsBKintaiF.DakokuRestEndTime(1), agclsBKintaiF.RestStartTime(1), agclsBKintaiF.RestEndTime(1), _
	         agclsBKintaiF.DakokuRestStartTime(2), agclsBKintaiF.DakokuRestEndTime(2), agclsBKintaiF.RestStartTime(2), agclsBKintaiF.RestEndTime(2), _
	         agclsBKintaiF.DakokuRestStartTime(3), agclsBKintaiF.DakokuRestEndTime(3), agclsBKintaiF.RestStartTime(3), agclsBKintaiF.RestEndTime(3), _
	         agclsShainSetting.KyukeiTimeStart, agclsShainSetting.KyukeiTimeEnd) Then
		Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Time_DakokuRegist_Taikin(vbs_kintai_data_update_time.asp):自動休憩時間データ登録エラー", "Error", SESSION("PROCID"))
		Exit Function
	End If

	'(Rev 14.5.13)
	'出勤時間 >=退勤時間 ⇒ 打刻マージエラー
	If (Left(agclsBKintaiF.DakokuShukkinTime,10)=Left(agclsDakokuData.MotoDakokuTime,10)) And (agclsBKintaiF.ShukkinTime => agclsDakokuData.MarumeTime) Then
		Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Time_DakokuRegist_Taikin(vbs_kintai_data_update_time.asp):まるめによる出勤、退勤時間不正エラー", "Error", SESSION("PROCID"))
		cfKintaiDataUpdate_Time_DakokuRegist_Taikin = G_CON_TB_RETURN_VAL_DAKOKUERR
		Exit Function
	End If
    '(Rev 14.5.13)
    
	'正常終了
	cfKintaiDataUpdate_Time_DakokuRegist_Taikin = G_CON_TB_RETURN_VAL_SUCCESS
	
End Function


Function cfKintaiDataUpdate_Time_DakokuRegist_Nyuten()
'************************************************************************
'*  関数名      : Function cfKintaiDataUpdate_Time_DakokuRegist_Nyuten() 
'*  機能概要    : 打刻データ登録(入店)
'*  引数        : 無し
'*  戻り値      : G_CON_TB_RETURN_VAL_SUCCESS   : 正常終了
'*              : G_CON_TB_RETURN_VAL_DAKOKUERR : 打刻マージエラー
'*              : G_CON_TB_RETURN_VAL_DB_ERROR  : DBエラー
'*  備考        : 
'*  更新履歴    : Rev 11.12.12 新規作成 by 鈴木
'*              : Rev 12.7.5 デッドロック対策 by 鈴木
'*              : Rev 14.1.6 出店(退店)打刻ﾃﾞｰﾀ取得にｶｳﾝﾄ打刻を除外 by 高木
'*              : Rev 17.4.24  No.17_010 【タイムアウト・内部エラー改善①、③】タイムアウト改善で「WITH (NOWAIT, NOLOCK)」を「WITH (NOLOCK)」に修正 by 吉村
'************************************************************************
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
	'出店打刻情報
	Dim xShuttenDakokuTime
	Dim xShuttenDakokuKubun
	Dim xShuttenDakokuTenpoCd
	Dim xShuttenMarumeTime
	Dim xShuttenProcStatus
	
On Error Resume Next
	
	cfKintaiDataUpdate_Time_DakokuRegist_Nyuten = G_CON_TB_RETURN_VAL_DB_ERROR
	
	'----------------------------------------------------
	' 入店打刻とペアになる出店打刻データを取得
	'----------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT TOP 1"
	xSql = xSql & "       打刻日時"
	xSql = xSql & "     , 打刻区分"
	xSql = xSql & "     , 入力店舗CD"
	xSql = xSql & "     , まるめ時刻"
	xSql = xSql & "     , 処理ステータス"
	xSql = xSql & "  FROM B_ﾀｲﾑﾚｺｰﾀﾞｰF WITH (NOLOCK)"
	xSql = xSql & " WHERE 企業CD   =  " & agclsDakokuData.KigyoCd
	xSql = xSql & "   AND 社員CD   =  " & agclsDakokuData.ShainCd
	xSql = xSql & "   AND 年月日   = '" & agclsDakokuData.YMD & "'"
	xSql = xSql & "   AND 打刻日時 < '" & agclsDakokuData.MotoDakokuTime & "'"
	'-- カウント打刻(区分：8,9,10)を除く Rev 14.1.6 by 高木
	xSql = xSql & "   AND 打刻区分 NOT IN (8, 9, 10) "	
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       打刻日時 DESC"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Time_DakokuRegist_Nyuten(vbs_kintai_data_update_time.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
			'打刻データなし ⇒ 打刻マージエラー
			Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Time_DakokuRegist_Nyuten(vbs_kintai_data_update_time.asp):ペア出店打刻がないため入店打刻不可", "Error", SESSION("PROCID"))
			cfKintaiDataUpdate_Time_DakokuRegist_Nyuten = G_CON_TB_RETURN_VAL_DAKOKUERR
			Exit Function
		Case SQL_SUCCESS
			'打刻データあり ⇒ ペア出店打刻かどうかチェック
			xShuttenDakokuTime    = Left(xTempTbl(0, 0), 16)
			xShuttenDakokuKubun   = CInt(xTempTbl(1, 0))
			xShuttenDakokuTenpoCd = xTempTbl(2, 0)
			xShuttenMarumeTime    = xTempTbl(3, 0)
			xShuttenProcStatus    = CInt(xTempTbl(4, 0))
			'打刻区分が"出店"ではない ⇒ 打刻マージエラー
			If xShuttenDakokuKubun <> G_CON_TB_DAKOKU_KUBUN_SHUTEN Then
				Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Time_DakokuRegist_Nyuten(vbs_kintai_data_update_time.asp):ペア出店打刻がないため入店打刻不可", "Error", SESSION("PROCID"))
				cfKintaiDataUpdate_Time_DakokuRegist_Nyuten = G_CON_TB_RETURN_VAL_DAKOKUERR
				Exit Function
			End If
			'出店打刻を行った店舗と入店打刻を行った店舗が同じ ⇒ 打刻マージエラー
			If CStr(xShuttenDakokuTenpoCd) = CStr(agclsDakokuData.DakokuTenpoCd) Then
				Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Time_DakokuRegist_Nyuten(vbs_kintai_data_update_time.asp):ペア出店打刻と入力店舗が同じため入店打刻不可", "Error", SESSION("PROCID"))
				cfKintaiDataUpdate_Time_DakokuRegist_Nyuten = G_CON_TB_RETURN_VAL_DAKOKUERR
				Exit Function
			End If
			'処理ステータスが"未処理"以外 ⇒ 打刻マージエラー
			If xShuttenProcStatus <> 0 Then
				Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Time_DakokuRegist_Nyuten(vbs_kintai_data_update_time.asp):ペア出店打刻の処理ステータスが未処理以外のため入店打刻不可", "Error", SESSION("PROCID"))
				cfKintaiDataUpdate_Time_DakokuRegist_Nyuten = G_CON_TB_RETURN_VAL_DAKOKUERR
				Exit Function
			End If
	End Select
	
	'----------------------------------------------------
	' 勤怠データの登録・更新処理
	'----------------------------------------------------
	Select Case agclsBKintaiF.GetKintaiData(agclsDakokuData.KigyoCd, agclsDakokuData.ShainCd, agclsDakokuData.YMD, True)
		Case SQL_NG
			Exit Function
		'勤怠データが存在しない場合 ⇒ 登録処理を実行
		Case SQL_DATA_NONE
			If Not agclsDakokuData.InsertKintaiData(agstrArgument_UserId, agstrArgument_CreateDate) Then
				Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Time_DakokuRegist_Nyuten(vbs_kintai_data_update_time.asp):勤怠データ登録エラー", "Error", SESSION("PROCID"))
				Exit Function
			End If
		'勤怠データが存在する場合 ⇒ 更新処理を実行(勤務区分が"休暇"の場合のみ)
		Case SQL_SUCCESS
			If agclsBKintaiF.IsKyuka Then
				If Not agclsDakokuData.UpdateKintaiData(agstrArgument_UserId, agstrArgument_CreateDate, agclsBKintaiF.IsKyuka) Then
					Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Time_DakokuRegist_Nyuten(vbs_kintai_data_update_time.asp):勤怠データ更新エラー", "Error", SESSION("PROCID"))
					Exit Function
				End If
			End If
	End Select
	
	
	'----------------------------------------------------
	' 勤怠応援区分の設定値別に処理
	'----------------------------------------------------
	Dim xResult
	Dim xOuenStartDakokuTime
	Dim xOuenStartTime
	Dim xOuenEndDakokuTime
	Dim xOuenEndTime
	xOuenStartDakokuTime = ""
	xOuenStartTime       = ""
	xOuenEndDakokuTime   = ""
	xOuenEndTime         = ""
	Select Case CStr(agclsShainSetting.KintaiOuenKubun)
		Case "2" '前応援込の場合
			'出店打刻店舗が所属店舗と異なる場合 ⇒ 応援終了の登録を行う(入店打刻時間で登録)
			If CStr(xShuttenDakokuTenpoCd) <> CStr(agclsDakokuData.ShozokuTenpoCd) Then
				xOuenEndDakokuTime = agclsDakokuData.DakokuTime
				xOuenEndTime       = agclsDakokuData.MarumeTime
			End If
			'入店打刻店舗が所属店舗と異なる場合 ⇒ 応援開始の登録を行う(入店打刻時間で登録)
			If CStr(agclsDakokuData.DakokuTenpoCd) <> CStr(agclsDakokuData.ShozokuTenpoCd) Then
				xOuenStartDakokuTime = agclsDakokuData.DakokuTime
				xOuenStartTime       = agclsDakokuData.MarumeTime
			End If
		Case "3" '後応援込の場合
			'出店打刻店舗が所属店舗と異なる場合 ⇒ 応援終了の登録を行う(出店打刻時間で登録)
			If CStr(xShuttenDakokuTenpoCd) <> CStr(agclsDakokuData.ShozokuTenpoCd) Then
				xOuenEndDakokuTime = xShuttenDakokuTime
				xOuenEndTime       = xShuttenMarumeTime
			End If
			'入店打刻店舗が所属店舗と異なる場合 ⇒ 応援開始の登録を行う(出店打刻時間で登録)
			If CStr(agclsDakokuData.DakokuTenpoCd) <> CStr(agclsDakokuData.ShozokuTenpoCd) Then
				xOuenStartDakokuTime = xShuttenDakokuTime
				xOuenStartTime       = xShuttenMarumeTime
			End If
		Case Else 'その他(最新応援ﾃﾞｰﾀ優先、勤怠休憩含)の場合
			'休憩登録
			xResult = cfKintaiDataUpdate_Time_DakokuRegist_Rest(xShuttenDakokuTime, xShuttenMarumeTime, agclsDakokuData.DakokuTime, agclsDakokuData.MarumeTime)
			If xResult <> G_CON_TB_RETURN_VAL_SUCCESS Then
				Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Time_DakokuRegist_Nyuten(vbs_kintai_data_update_time.asp):休憩データ登録エラー", "Error", SESSION("PROCID"))
				cfKintaiDataUpdate_Time_DakokuRegist_Nyuten = xResult
				Exit Function
			End If
			'出店打刻店舗が所属店舗と異なる場合 ⇒ 応援終了の登録を行う(出店打刻時間で登録)
			If CStr(xShuttenDakokuTenpoCd) <> CStr(agclsDakokuData.ShozokuTenpoCd) Then
				xOuenEndDakokuTime = xShuttenDakokuTime
				xOuenEndTime       = xShuttenMarumeTime
			End If
			'入店打刻店舗が所属店舗と異なる場合 ⇒ 応援開始の登録を行う(入店打刻時間で登録)
			If CStr(agclsDakokuData.DakokuTenpoCd) <> CStr(agclsDakokuData.ShozokuTenpoCd) Then
				xOuenStartDakokuTime = agclsDakokuData.DakokuTime
				xOuenStartTime       = agclsDakokuData.MarumeTime
			End If
	End Select
	'応援終了データ登録
	If xOuenEndTime <> "" Then
		If Not agclsDakokuData.RegistOuenEnd(xShuttenDakokuTenpoCd, xOuenEndDakokuTime, xOuenEndTime, agstrArgument_UserId, agstrArgument_CreateDate, True) Then
			Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Time_DakokuRegist_Nyuten(vbs_kintai_data_update_time.asp):応援終了データ登録エラー", "Error", SESSION("PROCID"))
			Exit Function
		End If
	End If
	'応援開始データ登録
	If xOuenStartTime <> "" Then
		If Not agclsDakokuData.RegistOuenStart(agclsDakokuData.DakokuTenpoCd, xOuenStartDakokuTime, xOuenStartTime, agstrArgument_UserId, agstrArgument_CreateDate, True) Then
			Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Time_DakokuRegist_Nyuten(vbs_kintai_data_update_time.asp):応援開始データ登録エラー", "Error", SESSION("PROCID"))
			Exit Function
		End If
	End If
	
	'正常終了
	cfKintaiDataUpdate_Time_DakokuRegist_Nyuten = G_CON_TB_RETURN_VAL_SUCCESS
	
End Function



Function cfKintaiDataUpdate_Time_DakokuRegist_Rest(xDakokuStartTime, xMarumeStartTime, xDakokuEndTime, xMarumeEndTime)
'************************************************************************
'*  関数名		: Function cfKintaiDataUpdate_Time_DakokuRegist_Rest() 
'*  機能概要	: 打刻データ登録(休憩)
'*  引数		: xDakokuStartTime : 打刻開始時間(YYYY/MM/DD HH:MM:SS)
'*				: xMarumeStartTime : まるめ開始時間(HH:MM)
'*				: xDakokuEndTime   : 打刻終了時間(YYYY/MM/DD HH:MM:SS)
'*				: xMarumeEndTime   : まるめ終了時間(HH:MM)
'*  戻り値		: G_CON_TB_RETURN_VAL_SUCCESS   : 正常終了
'*				: G_CON_TB_RETURN_VAL_DAKOKUERR : 打刻マージエラー
'*				: G_CON_TB_RETURN_VAL_DB_ERROR  : DBエラー
'*  備考		: 
'*  更新履歴	: Rev 11.12.12 新規作成 by 鈴木
'************************************************************************
	Dim xSql
	
On Error Resume Next
	
	cfKintaiDataUpdate_Time_DakokuRegist_Rest = G_CON_TB_RETURN_VAL_DB_ERROR
	
	'----------------------------------------------------
	' 勤怠データの登録・更新処理
	'----------------------------------------------------
	Select Case agclsBKintaiF.GetKintaiData(agclsDakokuData.KigyoCd, agclsDakokuData.ShainCd, agclsDakokuData.YMD, True)
		
		Case SQL_NG
			Exit Function
		
		'勤怠データが存在しない場合 ⇒ 登録処理を実行(開始時間、終了時間はそのまま)
		Case SQL_DATA_NONE
			xSql = ""
			xSql = xSql & "INSERT INTO B_勤怠F"
			xSql = xSql & "     ( 企業CD"
			xSql = xSql & "     , 社員CD"
			xSql = xSql & "     , 年月日"
			xSql = xSql & "     , 店舗CD"
			xSql = xSql & "     , 部署CD"
			xSql = xSql & "     , 勤務区分"
			xSql = xSql & "     , 打刻休憩1開始時間"
			xSql = xSql & "     , 休憩1開始時間"
			xSql = xSql & "     , 打刻休憩1終了時間"
			xSql = xSql & "     , 休憩1終了時間"
			xSql = xSql & "     , 入力店舗CD"
			xSql = xSql & "     , ﾕｰｻﾞID"
			xSql = xSql & "     , 更新日付"
			xSql = xSql & ") VALUES"
			xSql = xSql & "     (  " & agclsDakokuData.KigyoCd
			xSql = xSql & "     ,  " & agclsDakokuData.ShainCd
			xSql = xSql & "     , '" & agclsDakokuData.YMD & "'"
			xSql = xSql & "     ,  " & agclsDakokuData.ShozokuTenpoCd
			xSql = xSql & "     ,  " & agclsDakokuData.ShozokuBushoCd
			xSql = xSql & "     , 0"
			xSql = xSql & "     , '" & xDakokuStartTime & "'"
			xSql = xSql & "     , '" & xMarumeStartTime & "'"
			xSql = xSql & "     , '" & xDakokuEndTime & "'"
			xSql = xSql & "     , '" & xMarumeEndTime & "'"
			xSql = xSql & "     ,  " & agclsDakokuData.ShozokuTenpoCd
			xSql = xSql & "     , '" & agstrArgument_UserId & "'"
			xSql = xSql & "     , '" & agstrArgument_CreateDate & "'"
			xSql = xSql & ") "
			'SQL実行
			objConn.execute xSql
			If err <> 0 Then
				Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Time_DakokuRegist_Rest(vbs_kintai_data_update_time.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
				Exit Function
			End If
		
		'勤怠データが存在する場合 ⇒ 更新処理を実行
		Case SQL_SUCCESS
			'休憩時間の重複チェック
			If agclsBKintaiF.IsRestTime(xMarumeStartTime) Or agclsBKintaiF.IsRestTime(xMarumeEndTime) Then
				'休憩時間重複 ⇒ 打刻マージエラー
				Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Time_DakokuRegist_Rest(vbs_kintai_data_update_time.asp):休憩時間重複のため休憩データ登録不可", "Error", SESSION("PROCID"))
				cfKintaiDataUpdate_Time_DakokuRegist_Rest = G_CON_TB_RETURN_VAL_DAKOKUERR
				Exit Function
			End If
			'登録対象の休憩Indexを取得
			Dim xTargetIdx
			xTargetIdx = 0
			If (xDakokuStartTime = "") And (xDakokuEndTime <> "") Then
				'休憩終了時間のみの登録の場合
				xTargetIdx = agclsBKintaiF.GetRestEndRegistableIndex()
			Else
				'休憩開始時間の登録が必要な場合
				xTargetIdx = agclsBKintaiF.GetRestStartRegistableIndex()
			End If
			If xTargetIdx = 0 Then
				'これ以上の休憩登録は不可の場合 ⇒ 打刻マージエラー
				Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Time_DakokuRegist_Rest(vbs_kintai_data_update_time.asp):休憩インデックスが最大値に達したため休憩データ登録不可", "Error", SESSION("PROCID"))
				cfKintaiDataUpdate_Time_DakokuRegist_Rest = G_CON_TB_RETURN_VAL_DAKOKUERR
				Exit Function
			End If
			'休憩終了時間登録かつ休憩時間まるめ区分が1(前)or2(後)の場合 ⇒ 休憩開始まるめ時間を取得
			If (xDakokuStartTime = "") And (xDakokuEndTime <> "") _
					And (CStr(agclsShainSetting.KyukeiMarumeKbn) = "1" Or CStr(agclsShainSetting.KyukeiMarumeKbn) = "2") Then
				'対になる休憩開始時間の打刻がない場合 ⇒ 打刻マージエラー
				If agclsBKintaiF.DakokuRestStartTime(xTargetIdx) = "" Then
					Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Time_DakokuRegist_Rest(vbs_kintai_data_update_time.asp):対になる休憩開始打刻が存在しないため休憩終了データ登録不可", "Error", SESSION("PROCID"))
					cfKintaiDataUpdate_Time_DakokuRegist_Rest = G_CON_TB_RETURN_VAL_DAKOKUERR
					Exit Function
				End If
				'休憩開始、終了のまるめ時間を取得
				xDakokuStartTime = agclsBKintaiF.DakokuRestStartTime(xTargetIdx)
				Call csKintaiCommon_GetRestMarumeTime(Right(xDakokuStartTime, 5), Right(xDakokuEndTime, 5), agclsShainSetting.KyukeiMarumeMin, agclsShainSetting.KyukeiMarumeKbn, xMarumeStartTime, xMarumeEndTime)
			End If
			
			'休憩時間登録処理実行
			xSql = ""
			xSql = xSql & "UPDATE B_勤怠F"
			xSql = xSql & "   SET ﾕｰｻﾞID       = '" & agstrArgument_UserId & "'"
			xSql = xSql & "     , 更新日付     = '" & agstrArgument_CreateDate & "'"
			If agclsBKintaiF.IsKyuka Then
				'勤務区分の種別が"休暇"の場合 ⇒ 通常(0)に変更
				xSql = xSql & "     , 勤務区分     = 0"
			End If
			If xDakokuStartTime <> "" Then
				xSql = xSql & "     , 打刻休憩" & xTargetIdx & "開始時間 = '" & xDakokuStartTime & "'"
				xSql = xSql & "     , 休憩" & xTargetIdx & "開始時間 = '" & xMarumeStartTime & "'"
			End If
			If xDakokuEndTime <> "" Then
				xSql = xSql & "     , 打刻休憩" & xTargetIdx & "終了時間 = '" & xDakokuEndTime & "'"
				xSql = xSql & "     , 休憩" & xTargetIdx & "終了時間 = '" & xMarumeEndTime & "'"
			End If
			xSql = xSql & " WHERE 企業CD =  " & agclsDakokuData.KigyoCd
			xSql = xSql & "   AND 社員CD =  " & agclsDakokuData.ShainCd
			xSql = xSql & "   AND 年月日 = '" & agclsDakokuData.YMD & "'"
			'SQL実行
			objConn.execute xSql
			If err <> 0 Then
				Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Time_DakokuRegist_Rest(vbs_kintai_data_update_time.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
				Exit Function
			End If
	End Select
	
	'正常終了
	cfKintaiDataUpdate_Time_DakokuRegist_Rest = G_CON_TB_RETURN_VAL_SUCCESS
	
End Function


Function cfKintaiDataUpdate_Time_DakokuRegist_RestMinute(xMinute)
'************************************************************************
'*  関数名		: Function cfKintaiDataUpdate_Time_DakokuRegist_RestMinute() 
'*  機能概要	: 打刻データ登録(分数指定の休憩)
'*  引数		: xMinute : 指定分数(15、30、60、90)
'*  戻り値		: G_CON_TB_RETURN_VAL_SUCCESS   : 正常終了
'*				: G_CON_TB_RETURN_VAL_DAKOKUERR : 打刻マージエラー
'*				: G_CON_TB_RETURN_VAL_DB_ERROR  : DBエラー
'*  備考		: 
'*  更新履歴	: Rev 11.12.12 新規作成 by 鈴木
'************************************************************************
	Dim xDakokuStartTime
	Dim xMarumeStartTime
	Dim xDakokuEndTime
	Dim xMarumeEndTime
	Dim xTempDate
	
On Error Resume Next
	
	'打刻休憩開始時間 ⇒ 打刻時間
	xDakokuStartTime = agclsDakokuData.DakokuTime
	'打刻時間から指定分数進めた時間を取得
	xTempDate = DateAdd("n", CInt(xMinute), CDate(agclsDakokuData.DakokuTime))
	'打刻休憩終了時間 ⇒ 打刻時間から指定分数進めた時間の"時:分"の部分
	xDakokuEndTime = Right("00" & CStr(Hour(xTempDate)), 2) & ":" & Right("00" & CStr(Minute(xTempDate)), 2)
	
	If (CStr(agclsShainSetting.KyukeiMarumeKbn) = "1") Or (CStr(agclsShainSetting.KyukeiMarumeKbn) = "2") Then
		'休憩開始、終了のまるめ時間を取得
		Call csKintaiCommon_GetRestMarumeTime(Right(xDakokuStartTime, 5), xDakokuEndTime, agclsShainSetting.KyukeiMarumeMin, agclsShainSetting.KyukeiMarumeKbn, xMarumeStartTime, xMarumeEndTime)
	Else
		'休憩開始時間 ⇒ まるめ時間
		xMarumeStartTime = agclsDakokuData.MarumeTime
		'休憩終了時間 ⇒ まるめ時間から指定分数を進めた時間
		xTempDate = DateAdd("n", CInt(xMinute), CDate(agclsDakokuData.YMD & " " & agclsDakokuData.MarumeTime & ":00"))
		xMarumeEndTime = Right("00" & CStr(Hour(xTempDate)), 2) & ":" & Right("00" & CStr(Minute(xTempDate)), 2)	
	End If
	
	'休憩時間登録処理実行
	cfKintaiDataUpdate_Time_DakokuRegist_RestMinute = cfKintaiDataUpdate_Time_DakokuRegist_Rest(xDakokuStartTime, xMarumeStartTime, xDakokuEndTime, xMarumeEndTime)

End Function


Function cfKintaiDataUpdate_Time_DakokuRegist_Count()
'************************************************************************
'*  関数名		: Function cfKintaiDataUpdate_Time_DakokuRegist_Count() 
'*  機能概要	: 打刻データ登録(カウント)
'*  引数		: 無し
'*  戻り値		: G_CON_TB_RETURN_VAL_SUCCESS   : 正常終了
'*				: G_CON_TB_RETURN_VAL_DB_ERROR  : DBエラー
'*  備考		: 
'*  更新履歴	: Rev 11.12.12 新規作成 by 鈴木
'************************************************************************
	
On Error Resume Next
	
	cfKintaiDataUpdate_Time_DakokuRegist_Count = G_CON_TB_RETURN_VAL_DB_ERROR
	
	'----------------------------------------------------
	' 勤怠データの登録・更新処理
	'----------------------------------------------------
	Select Case agclsBKintaiF.GetKintaiData(agclsDakokuData.KigyoCd, agclsDakokuData.ShainCd, agclsDakokuData.YMD, True)
		Case SQL_NG
			Exit Function
		'勤怠データが存在しない場合 ⇒ 登録処理を実行
		Case SQL_DATA_NONE
			If Not agclsDakokuData.InsertKintaiData(agstrArgument_UserId, agstrArgument_CreateDate) Then
				Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Time_DakokuRegist_Count(vbs_kintai_data_update_time.asp):勤怠データ登録エラー", "Error", SESSION("PROCID"))
				Exit Function
			End If
		'勤怠データが存在する場合 ⇒ 更新処理を実行
		Case SQL_SUCCESS
			If Not agclsDakokuData.UpdateKintaiData(agstrArgument_UserId, agstrArgument_CreateDate, agclsBKintaiF.IsKyuka) Then
				Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Time_DakokuRegist_Count(vbs_kintai_data_update_time.asp):勤怠データ更新エラー", "Error", SESSION("PROCID"))
				Exit Function
			End If
	End Select
	
	'正常終了
	cfKintaiDataUpdate_Time_DakokuRegist_Count = G_CON_TB_RETURN_VAL_SUCCESS
	
End Function



Function cfKintaiDataUpdate_Time_Jinkenhi()
'************************************************************************
'*  関数名      : Function cfKintaiDataUpdate_Time_Jinkenhi() 
'*  機能概要    : 人件費計算処理を実行
'*  引数        : 無し
'*  戻り値      : 処理結果コード
'*  備考        : 
'*  更新履歴    : Rev 11.12.12 新規作成 by 鈴木
'*              : Rev 14.7.10  WB_勤怠ﾃﾞｰﾀ更新F.社員区分にマスタ値をセット  by 土井
'*              : Rev 15.6.25  No.15_019 従業員マスタ(応援交通費) tbf230-障害No.2に対応  by 吉村
'************************************************************************
	Dim xSql
	Dim xResult
	
On Error Resume Next
	
	cfKintaiDataUpdate_Time_Jinkenhi = G_CON_TB_RETURN_VAL_DB_ERROR
	
	'----------------------------------------------------
	' 勤怠・応援データをワークテーブルに移動
	'----------------------------------------------------
	'DELETE処理
	xSql = ""
	xSql = xSql & "DELETE "
	xSql = xSql & "  FROM WB_勤怠ﾃﾞｰﾀ更新F"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & agstrArgument_CreateDate & "'"
	'SQL実行
	objConn.execute xSql
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Time_Jinkenhi(vbs_kintai_data_update_time.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		Exit Function
	End If
	'INSERT処理
	xSql = ""
	xSql = xSql & "INSERT INTO WB_勤怠ﾃﾞｰﾀ更新F"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 対象ﾌﾗｸﾞ"
	xSql = xSql & "     , 応援ﾌﾗｸﾞ"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , FCｵｰﾅｰ企業CD"
	xSql = xSql & "     , 社員CD"
	xSql = xSql & "     , 年月日"
	xSql = xSql & "     , 祝祭日ﾌﾗｸﾞ"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 部署CD"
	xSql = xSql & "     , 業態CD"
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
	xSql = xSql & "     , ｶｳﾝﾄ1"
	xSql = xSql & "     , ｶｳﾝﾄ2"
	xSql = xSql & "     , ｶｳﾝﾄ3"
	xSql = xSql & "     , 応援先店舗CD"
	xSql = xSql & "     , 応援先部署CD"
	xSql = xSql & "     , 応援先業態CD"
	xSql = xSql & "     , 応援先FCｵｰﾅｰ企業CD"
	xSql = xSql & "     , 応援交通費"
	xSql = xSql & "     , 交通費支払元"
	xSql = xSql & "     , ﾕｰｻﾞID"
	xSql = xSql & "     , 社員区分"
	xSql = xSql & ") "
	xSql = xSql & "SELECT '" & Session.SessionID & "'"
	xSql = xSql & "     , '" & agstrArgument_CreateDate & "'"
	xSql = xSql & "     , 1"
	xSql = xSql & "     , 0"
	xSql = xSql & "     , B_勤怠F.企業CD"
	xSql = xSql & "     , M_店舗.FCｵｰﾅｰ企業CD"
	xSql = xSql & "     , B_勤怠F.社員CD"
	xSql = xSql & "     , B_勤怠F.年月日"
	xSql = xSql & "     , CASE WHEN M_祝祭日.年月日 Is Null THEN 0 ELSE 1 END"
	xSql = xSql & "     , B_勤怠F.店舗CD"
	xSql = xSql & "     , B_勤怠F.部署CD"
	xSql = xSql & "     , M_店舗.業態CD"
	xSql = xSql & "     , B_勤怠F.勤務区分"
	xSql = xSql & "     , B_勤怠F.打刻出勤時間"
	xSql = xSql & "     , B_勤怠F.打刻退勤時間"
	xSql = xSql & "     , B_勤怠F.打刻休憩1開始時間"
	xSql = xSql & "     , B_勤怠F.打刻休憩1終了時間"
	xSql = xSql & "     , B_勤怠F.打刻休憩2開始時間"
	xSql = xSql & "     , B_勤怠F.打刻休憩2終了時間"
	xSql = xSql & "     , B_勤怠F.打刻休憩3開始時間"
	xSql = xSql & "     , B_勤怠F.打刻休憩3終了時間"
	xSql = xSql & "     , IsNull(B_勤怠F.出勤時間, '')"
	xSql = xSql & "     , IsNull(B_勤怠F.退勤時間, '')"
	xSql = xSql & "     , B_勤怠F.休憩1開始時間"
	xSql = xSql & "     , B_勤怠F.休憩1終了時間"
	xSql = xSql & "     , B_勤怠F.休憩2開始時間"
	xSql = xSql & "     , B_勤怠F.休憩2終了時間"
	xSql = xSql & "     , B_勤怠F.休憩3開始時間"
	xSql = xSql & "     , B_勤怠F.休憩3終了時間"
	xSql = xSql & "     , B_勤怠F.ｶｳﾝﾄ1"
	xSql = xSql & "     , B_勤怠F.ｶｳﾝﾄ2"
	xSql = xSql & "     , B_勤怠F.ｶｳﾝﾄ3"
	xSql = xSql & "     , 0"
	xSql = xSql & "     , 0"
	xSql = xSql & "     , 0"
	xSql = xSql & "     , 0"
	xSql = xSql & "     , ISNULL(VM_従業員別応援先店舗.応援交通費, 0)"
	xSql = xSql & "     , 0 AS 交通費支払元"
	xSql = xSql & "     , B_勤怠F.ﾕｰｻﾞID"
	xSql = xSql & "     , M_社員.社員区分"
	xSql = xSql & "  FROM B_勤怠F"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_社員"
	xSql = xSql & "    ON B_勤怠F.企業CD = M_社員.企業CD"
	xSql = xSql & "   AND B_勤怠F.社員CD = M_社員.社員CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_店舗"
	xSql = xSql & "    ON B_勤怠F.企業CD = M_店舗.企業CD"
	xSql = xSql & "   AND B_勤怠F.店舗CD = M_店舗.店舗CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_祝祭日"
	xSql = xSql & "    ON B_勤怠F.年月日 = M_祝祭日.年月日"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       VM_従業員別応援先店舗"
	xSql = xSql & "    ON VM_従業員別応援先店舗.企業CD = B_勤怠F.企業CD"
	xSql = xSql & "   AND VM_従業員別応援先店舗.社員CD = B_勤怠F.社員CD"
	xSql = xSql & "   AND VM_従業員別応援先店舗.応援先店舗CD = B_勤怠F.店舗CD"
	xSql = xSql & " WHERE B_勤怠F.企業CD =  " & agclsDakokuData.KigyoCd
	xSql = xSql & "   AND B_勤怠F.社員CD =  " & agclsDakokuData.ShainCd
	xSql = xSql & "   AND B_勤怠F.年月日 = '" & agclsDakokuData.YMD & "'"
	xSql = xSql & " UNION ALL "
	xSql = xSql & "SELECT '" & Session.SessionID & "'"
	xSql = xSql & "     , '" & agstrArgument_CreateDate & "'"
	xSql = xSql & "     , 1"
	xSql = xSql & "     , 1"
	xSql = xSql & "     , B_応援F.企業CD"
	xSql = xSql & "     , 0"
	xSql = xSql & "     , B_応援F.社員CD"
	xSql = xSql & "     , B_応援F.年月日"
	xSql = xSql & "     , 0"
	xSql = xSql & "     , " & agclsDakokuData.ShozokuTenpoCd
	xSql = xSql & "     , " & agclsDakokuData.ShozokuBushoCd
	xSql = xSql & "     , 0"
	xSql = xSql & "     , 0"
	xSql = xSql & "     , B_応援F.打刻応援開始時間"
	xSql = xSql & "     , B_応援F.打刻応援終了時間"
	xSql = xSql & "     , ''"
	xSql = xSql & "     , ''"
	xSql = xSql & "     , ''"
	xSql = xSql & "     , ''"
	xSql = xSql & "     , ''"
	xSql = xSql & "     , ''"
	xSql = xSql & "     , B_応援F.応援開始時間"
	xSql = xSql & "     , B_応援F.応援終了時間"
	xSql = xSql & "     , ''"
	xSql = xSql & "     , ''"
	xSql = xSql & "     , ''"
	xSql = xSql & "     , ''"
	xSql = xSql & "     , ''"
	xSql = xSql & "     , ''"
	xSql = xSql & "     , 0"
	xSql = xSql & "     , 0"
	xSql = xSql & "     , 0"
	xSql = xSql & "     , B_応援F.店舗CD"
	xSql = xSql & "     , B_応援F.部署CD"
	xSql = xSql & "     , M_店舗.業態CD"
	xSql = xSql & "     , M_店舗.FCｵｰﾅｰ企業CD"
	xSql = xSql & "     , CASE WHEN B_勤怠修正F.年月日 IS NOT NULL THEN B_応援F.応援交通費 ELSE ISNULL(VM_従業員別応援先店舗.応援交通費, 0) END"
	xSql = xSql & "     , CASE WHEN B_勤怠修正F.年月日 IS NOT NULL THEN B_応援F.交通費支払元 ELSE VM_従業員別応援先店舗.交通費支払元 END"
	xSql = xSql & "     , B_応援F.ﾕｰｻﾞID"
	xSql = xSql & "     , M_社員.社員区分"
	xSql = xSql & "  FROM B_応援F"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_社員"
	xSql = xSql & "    ON B_応援F.企業CD = M_社員.企業CD"
	xSql = xSql & "   AND B_応援F.社員CD = M_社員.社員CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_店舗"
	xSql = xSql & "    ON B_応援F.企業CD = M_店舗.企業CD"
	xSql = xSql & "   AND B_応援F.店舗CD = M_店舗.店舗CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       B_勤怠修正F"
	xSql = xSql & "    ON B_勤怠修正F.企業CD = B_応援F.企業CD"
	xSql = xSql & "   AND B_勤怠修正F.社員CD = B_応援F.社員CD"
	xSql = xSql & "   AND B_勤怠修正F.年月日 = B_応援F.年月日"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       VM_従業員別応援先店舗"
	xSql = xSql & "    ON VM_従業員別応援先店舗.企業CD = B_応援F.企業CD"
	xSql = xSql & "   AND VM_従業員別応援先店舗.社員CD = B_応援F.社員CD"
	xSql = xSql & "   AND VM_従業員別応援先店舗.応援先店舗CD = B_応援F.店舗CD"
	xSql = xSql & " WHERE B_応援F.企業CD =  " & agclsDakokuData.KigyoCd
	xSql = xSql & "   AND B_応援F.社員CD =  " & agclsDakokuData.ShainCd
	xSql = xSql & "   AND B_応援F.年月日 = '" & agclsDakokuData.YMD & "'"
	'SQL実行
	objConn.execute xSql
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Time_Jinkenhi(vbs_kintai_data_update_time.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		Exit Function
	End If
	
	
	'----------------------------------------------------
	' 単価設定ワークテーブルを登録
	'----------------------------------------------------
	If Not cfKintaiCommon_RegistTankaSettingWork(Session.SessionID _
												, agstrArgument_CreateDate _
												, agclsDakokuData.KigyoCd _
												, "" _
												, agclsDakokuData.YMD _
												, agclsDakokuData.YMD _
												, False) Then
		Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Time_Jinkenhi(vbs_kintai_data_update_time.asp):単価設定ワークデータ登録エラー", "Error", SESSION("PROCID"))
		Exit Function
	End If
	
	
	'----------------------------------------------------
	' 人件費計算共通処理を呼び出し
	'----------------------------------------------------
	xResult = cfKintaiDataUpdate_Kintai()
	If xResult <> G_CON_TB_RETURN_VAL_SUCCESS Then
		Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Time_Jinkenhi(vbs_kintai_data_update_time.asp):人件費計算エラー", "Error", SESSION("PROCID"))
		cfKintaiDataUpdate_Time_Jinkenhi = xResult
		Exit Function
	End If
	
	
	'正常終了
	cfKintaiDataUpdate_Time_Jinkenhi = G_CON_TB_RETURN_VAL_SUCCESS
	
End Function

%>


<%
Function cfKintaiDataUpdate_Time_AutoRestSet(vShukkinTime, vTaikinTime, _
                                             vDakokuRestStartTime_1, vDakokuRestEndTime_1, vRestStartTime_1, vRestEndTime_1, _
                                             vDakokuRestStartTime_2, vDakokuRestEndTime_2, vRestStartTime_2, vRestEndTime_2, _
                                             vDakokuRestStartTime_3, vDakokuRestEndTime_3, vRestStartTime_3, vRestEndTime_3, _
                                             vMasterRestStart, vMasterRestEnd)
'************************************************************************
'*  関数名　　: Function cfKintaiDataUpdate_Time_AutoRestSet()
'*  機能概要　: 休憩時間を自動セット
'*  引数　　　: vShukkinTime           : 出勤時間
'*  　　　　　: vTaikinTime            : 退勤時間
'*  　　　　　: vDakokuRestStartTime_1 : 打刻休憩1開始時間
'*  　　　　　: vDakokuRestEndTime_1   : 打刻休憩1終了時間
'*  　　　　　: vRestStartTime_1       : 休憩1開始時間
'*  　　　　　: vRestEndTime_1         : 休憩1終了時間
'*  　　　　　: vDakokuRestStartTime_2 : 打刻休憩2開始時間
'*  　　　　　: vDakokuRestEndTime_2   : 打刻休憩2終了時間
'*  　　　　　: vRestStartTime_2       : 休憩2開始時間
'*  　　　　　: vRestEndTime_2         : 休憩2終了時間 
'*  　　　　　: vDakokuRestStartTime_3 : 打刻休憩3開始時間
'*  　　　　　: vDakokuRestEndTime_3   : 打刻休憩3終了時間
'*  　　　　　: vRestStartTime_3       : 休憩3開始時間
'*  　　　　　: vRestEndTime_3         : 休憩3終了時間
'*  　　　　　: vMasterRestStart       : 自動休憩開始時間
'*  　　　　　: vMasterRestEnd         : 自動休憩終了時間
'*  戻り値　　: True 成功  False 異常
'*  備考　　　: GAP070のafSetKyukei()を基に作成
'*  更新履歴　: Rev 12.12.26 新規作成 by 神田
'*            : Rev 14.10.28 自動休憩時間セット処理の不具合対応　by 土井
'************************************************************************
Dim xSql
Dim xShukkin		'出勤時間(出退勤-自動設定休憩 比較用)
Dim xTaikin			'退勤時間(出退勤-自動設定休憩 比較用)
Dim xKyukeiSta1		'休憩1開始(既登録休憩-自動設定休憩 比較用)
Dim xKyukeiEnd1		'休憩1終了(既登録休憩-自動設定休憩 比較用)
Dim xKyukeiSta2		'休憩2開始(既登録休憩-自動設定休憩 比較用)
Dim xKyukeiEnd2		'休憩2終了(既登録休憩-自動設定休憩 比較用)
Dim xKyukeiSta3		'休憩3開始(既登録休憩-自動設定休憩 比較用)
Dim xKyukeiEnd3		'休憩3終了(既登録休憩-自動設定休憩 比較用)
Dim xAutoKyukeiSta	'自動設定休憩開始(既登録休憩-自動設定休憩 比較用)
Dim xAutoKyukeiEnd	'自動設定休憩終了(既登録休憩-自動設定休憩 比較用)
Dim xAutoKyukeiStaX	'自動設定休憩開始(出退勤-自動設定休憩 比較用)
Dim xAutoKyukeiEndX	'自動設定休憩終了(出退勤-自動設定休憩 比較用)
Dim xKyukeiFlg		'休憩自動セット位置 1:休憩1 2:休憩2 3:休憩3
Dim xIdx

	cfKintaiDataUpdate_Time_AutoRestSet = False


	If Len(vMasterRestStart) = 5 Then
	'自動設定する休憩時間がある場合

		'↓↓↓チェック↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓
		'①出退勤が入力されていない場合、自動設定できない⇒処理終了
		If vShukkinTime = "" Or vTaikinTime = "" Then
			cfKintaiDataUpdate_Time_AutoRestSet = True
			Exit Function
		End If
		'②休憩が開始または終了のみしか入力されていない場合、自動設定できない⇒処理終了
		If ((vRestStartTime_1 = "" And vRestEndTime_1 <> "") Or (vRestStartTime_1 <> "" And vRestEndTime_1 = "") Or _
			(vRestStartTime_2 = "" And vRestEndTime_2 <> "") Or (vRestStartTime_2 <> "" And vRestEndTime_2 = "") Or _
			(vRestStartTime_3 = "" And vRestEndTime_3 <> "") Or (vRestStartTime_3 <> "" And vRestEndTime_3 = "")) Then
			cfKintaiDataUpdate_Time_AutoRestSet = True
			Exit Function
		End If
		'↑↑↑チェック↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑

		'出退勤の比較用変数作成(20:00～01:00の場合、20:00～25:00とする)
		If vShukkinTime > vTaikinTime Then
			xShukkin = vShukkinTime
			xTaikin  = CStr(CLng(Mid(vTaikinTime, 1, 2)) + 24) & ":" & Mid(vTaikinTime, 4, 2)
		Else
			xShukkin = vShukkinTime
			xTaikin  = vTaikinTime
		End If

		'自動休憩の比較用変数作成(20:00～01:00の場合、20:00～25:00とする)
		If vMasterRestStart > vMasterRestEnd Then
			xAutoKyukeiSta = vMasterRestStart
			xAutoKyukeiEnd = CStr(CLng(Mid(vMasterRestEnd, 1, 2)) + 24) & ":" & Mid(vMasterRestEnd, 4, 2)
			'出退勤との比較用変数作成
			xAutoKyukeiStaX = xAutoKyukeiSta
			xAutoKyukeiEndX = xAutoKyukeiEnd
		Else
			xAutoKyukeiSta = vMasterRestStart
			xAutoKyukeiEnd = vMasterRestEnd
			'出退勤との比較用変数作成
			If vShukkinTime > vTaikinTime And vShukkinTime > vMasterRestStart Then
				'出勤>退勤(退勤が日跨ぎ) かつ 出勤>自動休憩開始 の場合、休憩に24を足す　（例．出勤21:00 休憩01:00～02:00 退勤05:00） 
				xAutoKyukeiStaX = CStr(CLng(Mid(vMasterRestStart, 1, 2)) + 24) & ":" & Mid(vMasterRestStart, 4, 2)
				xAutoKyukeiEndX = CStr(CLng(Mid(vMasterRestEnd, 1, 2)) + 24) & ":" & Mid(vMasterRestEnd, 4, 2)
			Else
				xAutoKyukeiStaX = vMasterRestStart
				xAutoKyukeiEndX = vMasterRestEnd
			End If
		End If

		'↓↓↓チェック↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓
		'③休憩のセットが自動設定の時間とかぶる場合、自動設定できない⇒処理終了
		'【休憩1】
		If vRestStartTime_1 <> "" Then
			'時間がかぶっていないか
			If Not cfKintaiDataUpdate_Time_AutoRestSet_CheckJufuku(vRestStartTime_1, vRestEndTime_1, vMasterRestStart, vMasterRestEnd) Then
				cfKintaiDataUpdate_Time_AutoRestSet = True
				Exit Function
			End If
		End If
		'【休憩2】
		If vRestStartTime_2 <> "" Then
			'時間がかぶっていないか
			If Not cfKintaiDataUpdate_Time_AutoRestSet_CheckJufuku(vRestStartTime_2, vRestEndTime_2, vMasterRestStart, vMasterRestEnd) Then
				cfKintaiDataUpdate_Time_AutoRestSet = True
				Exit Function
			End If
		End If
		'【休憩3】
		If vRestStartTime_3 <> "" Then
			'時間がかぶっていないか
			If Not cfKintaiDataUpdate_Time_AutoRestSet_CheckJufuku(vRestStartTime_3, vRestEndTime_3, vMasterRestStart, vMasterRestEnd) Then
				cfKintaiDataUpdate_Time_AutoRestSet = True
				Exit Function
			End If
		End If

		'休憩が勤務時間範囲外の場合、セットしない
		xKyukeiFlg = 1
		If Not (xShukkin <= xAutoKyukeiStaX And xTaikin >= xAutoKyukeiEndX) Then
			cfKintaiDataUpdate_Time_AutoRestSet = True
			Exit Function
		End If

		'休憩を自動セットすることができるか(休憩1～3のいずれかに余地があるか)
		If vRestStartTime_1 = "" Then
			xKyukeiFlg = 1
		Else
			If vRestStartTime_2 = "" Then
				xKyukeiFlg = 2
			Else
				If vRestStartTime_3 = "" Then
					xKyukeiFlg = 3
				Else
					'休憩セット不可(休憩1～3は既に登録有りのため)
					cfKintaiDataUpdate_Time_AutoRestSet = True
					Exit Function
				End If
			End If
		End If
		'↑↑↑チェック↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑



		'並び替え用の(打刻)休憩時間・(マスタ)休憩時間のセット
		If vRestStartTime_1 < vShukkinTime And vRestStartTime_1 <> "" Then
			'出勤時間よりも小さい場合は、24時間足す
			xKyukeiSta1 = CStr(CLng(Mid(vRestStartTime_1, 1, 2)) + 24) & ":" & Mid(vRestStartTime_1, 4, 2)
		Else
			xKyukeiSta1 = vRestStartTime_1
		End If
		If vRestStartTime_2 < vShukkinTime And vRestStartTime_2 <> "" Then
			'出勤時間よりも小さい場合は、24時間足す
			xKyukeiSta2 = CStr(CLng(Mid(vRestStartTime_2, 1, 2)) + 24) & ":" & Mid(vRestStartTime_2, 4, 2)
		Else
			xKyukeiSta2 = vRestStartTime_2
		End If
		If vRestStartTime_3 < vShukkinTime And vRestStartTime_3 <> "" Then
			'出勤時間よりも小さい場合は、24時間足す
			xKyukeiSta3 = CStr(CLng(Mid(vRestStartTime_3, 1, 2)) + 24) & ":" & Mid(vRestStartTime_3, 4, 2)
		Else
			xKyukeiSta3 = vRestStartTime_3
		End If
		If vMasterRestStart < vShukkinTime And vMasterRestStart <> "" Then
			'出勤時間よりも小さい場合は、24時間足す
			xAutoKyukeiSta = CStr(CLng(Mid(vMasterRestStart, 1, 2)) + 24) & ":" & Mid(vMasterRestStart, 4, 2)
		Else
			xAutoKyukeiSta = vMasterRestStart
		End If
		'登録用休憩時間を並び替え
		Dim xTourokuRestTime(5, 1)
		Select Case xKyukeiFlg
			Case 1	'B_勤怠Fに休憩無し⇒休憩1にセット
				xTourokuRestTime(0, 0) = ""					'打刻休憩1開始時間
				xTourokuRestTime(0, 1) = vMasterRestStart	'休憩1開始時間
				xTourokuRestTime(1, 0) = ""					'打刻休憩1終了時間
				xTourokuRestTime(1, 1) = vMasterRestEnd		'休憩1終了時間

			Case 2	'B_勤怠Fに休憩1有り⇒並び替え
				If xAutoKyukeiSta < xKyukeiSta1 Then
					'自動休憩を休憩1にセット
					xTourokuRestTime(0, 0) = ""						'打刻休憩1開始時間
					xTourokuRestTime(0, 1) = vMasterRestStart		'休憩1開始時間
					xTourokuRestTime(1, 0) = ""						'打刻休憩1終了時間
					xTourokuRestTime(1, 1) = vMasterRestEnd			'休憩1終了時間
					'打刻休憩を休憩2にセット
					xTourokuRestTime(2, 0) = vDakokuRestStartTime_1	'打刻休憩2開始時間
					xTourokuRestTime(2, 1) = vRestStartTime_1		'休憩2開始時間
					xTourokuRestTime(3, 0) = vDakokuRestEndTime_1	'打刻休憩2終了時間
					xTourokuRestTime(3, 1) = vRestEndTime_1			'休憩2終了時間
				Else
					'打刻休憩を休憩1にセット
					xTourokuRestTime(0, 0) = vDakokuRestStartTime_1	'打刻休憩1開始時間
					xTourokuRestTime(0, 1) = vRestStartTime_1		'休憩1開始時間
					xTourokuRestTime(1, 0) = vDakokuRestEndTime_1	'打刻休憩1終了時間
					xTourokuRestTime(1, 1) = vRestEndTime_1			'休憩1終了時間
					'自動休憩を休憩1にセット
					xTourokuRestTime(2, 0) = ""						'打刻休憩2開始時間
					xTourokuRestTime(2, 1) = vMasterRestStart		'休憩2開始時間
					xTourokuRestTime(3, 0) = ""						'打刻休憩2終了時間
					xTourokuRestTime(3, 1) = vMasterRestEnd			'休憩2終了時間
				End If
				
			Case 3	'B_勤怠Fに休憩1・休憩2有り⇒並び替え
				If xAutoKyukeiSta < xKyukeiSta1 Then
					'自動休憩を休憩1にセット
					xTourokuRestTime(0, 0) = ""						'打刻休憩1開始時間
					xTourokuRestTime(0, 1) = vMasterRestStart		'休憩1開始時間
					xTourokuRestTime(1, 0) = ""						'打刻休憩1終了時間
					xTourokuRestTime(1, 1) = vMasterRestEnd			'休憩1終了時間
					'打刻休憩を休憩2・休憩3にセット
					xTourokuRestTime(2, 0) = vDakokuRestStartTime_1	'打刻休憩2開始時間
					xTourokuRestTime(2, 1) = vRestStartTime_1		'休憩2開始時間
					xTourokuRestTime(3, 0) = vDakokuRestEndTime_1	'打刻休憩2終了時間
					xTourokuRestTime(3, 1) = vRestEndTime_1			'休憩2終了時間
					xTourokuRestTime(4, 0) = vDakokuRestStartTime_2	'打刻休憩3開始時間
					xTourokuRestTime(4, 1) = vRestStartTime_2		'休憩3開始時間
					xTourokuRestTime(5, 0) = vDakokuRestEndTime_2	'打刻休憩3終了時間
					xTourokuRestTime(5, 1) = vRestEndTime_2			'休憩3終了時間
				Else
					'打刻休憩を休憩1にセット
					xTourokuRestTime(0, 0) = vDakokuRestStartTime_1	'打刻休憩1開始時間
					xTourokuRestTime(0, 1) = vRestStartTime_1		'休憩1開始時間
					xTourokuRestTime(1, 0) = vDakokuRestEndTime_1	'打刻休憩1終了時間
					xTourokuRestTime(1, 1) = vRestEndTime_1			'休憩1終了時間
					If xAutoKyukeiSta < xKyukeiSta2 Then
						'自動休憩を休憩2にセット
						xTourokuRestTime(2, 0) = ""						'打刻休憩2開始時間
						xTourokuRestTime(2, 1) = vMasterRestStart		'休憩2開始時間
						xTourokuRestTime(3, 0) = ""						'打刻休憩2終了時間
						xTourokuRestTime(3, 1) = vMasterRestEnd			'休憩2終了時間
						'打刻休憩を休憩3にセット
						xTourokuRestTime(4, 0) = vDakokuRestStartTime_2	'打刻休憩3開始時間
						xTourokuRestTime(4, 1) = vRestStartTime_2		'休憩3開始時間
						xTourokuRestTime(5, 0) = vDakokuRestEndTime_2	'打刻休憩3終了時間
						xTourokuRestTime(5, 1) = vRestEndTime_2			'休憩3終了時間
					Else
						'打刻休憩を休憩2にセット
						xTourokuRestTime(2, 0) = vDakokuRestStartTime_2	'打刻休憩3開始時間
						xTourokuRestTime(2, 1) = vRestStartTime_2		'休憩3開始時間
						xTourokuRestTime(3, 0) = vDakokuRestEndTime_2	'打刻休憩3終了時間
						xTourokuRestTime(3, 1) = vRestEndTime_2			'休憩3終了時間
						'自動休憩を休憩3にセット
						xTourokuRestTime(4, 0) = ""						'打刻休憩2開始時間
						xTourokuRestTime(4, 1) = vMasterRestStart		'休憩2開始時間
						xTourokuRestTime(5, 0) = ""						'打刻休憩2終了時間
						xTourokuRestTime(5, 1) = vMasterRestEnd			'休憩2終了時間
					End If
				End If

			Case Else	'自動休憩無し
				cfKintaiDataUpdate_Time_AutoRestSet = True
				Exit Function
		End Select


		'休憩時間登録処理実行
		xSql = ""
		xSql = xSql & "UPDATE B_勤怠F"
		xSql = xSql & "   SET ﾕｰｻﾞID       = '" & agstrArgument_UserId & "'"
		xSql = xSql & "     , 更新日付     = '" & agstrArgument_CreateDate & "'"
		For xIdx = 1 To 3
			xSql = xSql & " , 打刻休憩" & xIdx & "開始時間 = '" & xTourokuRestTime(2*xIdx-2, 0) & "'"
			xSql = xSql & " , 休憩" & xIdx & "開始時間     = '" & xTourokuRestTime(2*xIdx-2, 1) & "'"
			xSql = xSql & " , 打刻休憩" & xIdx & "終了時間 = '" & xTourokuRestTime(2*xIdx-1, 0) & "'"
			xSql = xSql & " , 休憩" & xIdx & "終了時間     = '" & xTourokuRestTime(2*xIdx-1, 1) & "'"
		Next
		xSql = xSql & " WHERE 企業CD =  " & agclsDakokuData.KigyoCd
		xSql = xSql & "   AND 社員CD =  " & agclsDakokuData.ShainCd
		xSql = xSql & "   AND 年月日 = '" & agclsDakokuData.YMD & "'"
		'SQL実行
		objConn.execute xSql
		If err <> 0 Then
			Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Time_AutoRestSet(vbs_kintai_data_update_time.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			Exit Function
		End If

	End If


	cfKintaiDataUpdate_Time_AutoRestSet = True

End Function
%>

<%
Function cfKintaiDataUpdate_Time_AutoRestSet_CheckJufuku(vFromTime_1, vToTime_1, vFromTime_2, vToTime_2)
'************************************************************************
'*  関数名　　: Function cfKintaiDataUpdate_Time_AutoRestSet()
'*  機能概要　: 休憩時間の重複チェック
'*  引数　　　: vFromTime_1 : 比較時間1(From)
'*  　　　　　: vToTime_1   : 比較時間1(To)
'*  　　　　　: vFromTime_2 : 比較時間2(From)
'*  　　　　　: vToTime_2   : 比較時間2(To)
'*  戻り値　　: True 重複無し  False 重複有り
'*  備考　　　: 各時間はhh:mm形式で渡す
'*  更新履歴　: Rev 12.12.26 新規作成 by 神田
'************************************************************************

	cfKintaiDataUpdate_Time_AutoRestSet_CheckJufuku = False


	If vFromTime_1 < vToTime_1 Then
		'1の時間が通常
		If vFromTime_2 < vToTime_2 Then
			'2の時間も、通常の場合
			If (vFromTime_1 <= vFromTime_2 And vFromTime_2  < vToTime_1) Or _
			   (vFromTime_1 <  vToTime_2   And vToTime_2   =< vToTime_1) Or _
			   (vFromTime_2 <= vFromTime_1 And vToTime_1   =< vToTime_2) Then
				'重複している
				Exit Function
			End If
		Else
			'2の時間のみ、日跨ぎの場合
			If (vFromTime_1 <= vFromTime_2 And vFromTime_2  < vToTime_1) Or _
			   (vFromTime_1 <  vToTime_2   And vToTime_2   =< vToTime_1) Or _
			   (vFromTime_2 <= vFromTime_1 Or  vToTime_1   =< vToTime_2) Then
				'重複している
				Exit Function
			End If
		End If
	Else
		'1の時間が日跨ぎ
		If vFromTime_2 < vToTime_2 Then
			'2の時間は、通常の場合
			If (vFromTime_1  < vToTime_2   And vToTime_2   <= "23:59") Or _
			   ("00:00"     =< vFromTime_2 And vFromTime_2 <  vToTime_1) Or _
			   (vToTime_2 = "00:00") Then
				'重複している
				Exit Function
			End If
		Else
			'2の時間も、日跨ぎの場合
			'重複している
			Exit Function
		End If
	End If


	cfKintaiDataUpdate_Time_AutoRestSet_CheckJufuku = True

End Function
%>