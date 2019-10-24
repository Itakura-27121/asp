<!-- vbs_kintai_data_update_shift.asp Rev 15.4.8 -->
<%

Function cfKintaiDataUpdate_Shift()
'************************************************************************
'*  関数名　　: Function cfKintaiDataUpdate_Shift() 
'*  機能概要　: 勤怠データ更新共通処理(シフトWK更新)
'*  引数　　　: 無し
'*  戻り値　　: 処理結果コード
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.12 新規作成 by 鈴木
'*            : Rev 15.4.8   エラーログ出力関数呼び出し時の不具合(引数不足)対応 by 福岡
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
	
On Error Resume Next
	
	cfKintaiDataUpdate_Shift = G_CON_TB_RETURN_VAL_DB_ERROR
	
	'------------------------------------------------------------
	' WB_勤怠ﾃﾞｰﾀ更新Fクラスに抽出条件値をセット
	'------------------------------------------------------------
	Call agclsWEShiftDataKoushinF.SetTargetInfo(agstrArgument_SessionId _
												, agstrArgument_CreateDate _
												, agstrArgument_KigyoCd _
												, agstrArgument_ShainCd _
												, agstrArgument_YMD)
	
	
	'------------------------------------------------------------
	' 処理対象データ存在チェック
	'------------------------------------------------------------
	If Not agclsWEShiftDataKoushinF.IsExistsTargetData() Then
		Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Shift(vbs_kintai_data_update_shift.asp):対象データが存在しないため処理不可", "Error", SESSION("PROCID"))
		cfKintaiDataUpdate_Shift = G_CON_TB_RETURN_VAL_NODATA
		Exit Function
	End If
	
	
	'------------------------------------------------------------
	' シフトデータ重複チェック
	'------------------------------------------------------------
	If Not agclsWEShiftDataKoushinF.IsNotOverlapShift() Then
		Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Shift(vbs_kintai_data_update_shift.asp):シフト重複エラーのため処理不可", "Error", SESSION("PROCID"))
		cfKintaiDataUpdate_Shift = G_CON_TB_RETURN_VAL_SHIFT_OVERLAP
		Exit Function
	End If
	
	
	'------------------------------------------------------------
	' 企業・社員・年月日ごとにループしながらワークデータ登録
	'------------------------------------------------------------
	'処理対象企業リスト取得
	If Not agclsWEShiftDataKoushinF.GetKigyoList(xKigyoTbl) Then
		Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Shift(vbs_kintai_data_update_shift.asp):処理対象企業リスト取得処理エラー", "Error", SESSION("PROCID"))
	End If
	'▼▼▼▼▼▼▼▼▼▼ 企業ループ開始 ▼▼▼▼▼▼▼▼▼▼
	For xKigyoIdx = 0 To UBound(xKigyoTbl)
		
		'処理対象社員リスト取得
		If Not agclsWEShiftDataKoushinF.GetShainList(xKigyoTbl(xKigyoIdx), xShainTbl) Then
			Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Shift(vbs_kintai_data_update_shift.asp):処理対象社員リスト取得処理エラー", "Error", SESSION("PROCID"))
		End If
			
		'▽▽▽▽▽▽▽▽▽▽ 社員ループ開始 ▽▽▽▽▽▽▽▽▽▽
		For xShainIdx = 0 To UBound(xShainTbl)
			
			'社員情報取得
			Select Case agclsShainSetting.GetShainSetting(xKigyoTbl(xKigyoIdx), xShainTbl(xShainIdx))
				Case SQL_NG
					Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Shift(vbs_kintai_data_update_shift.asp):社員情報取得エラー:" & err.Description, "Error", SESSION("PROCID"))
					Exit Function
				Case SQL_DATA_NONE
					Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Shift(vbs_kintai_data_update_shift.asp):社員情報なし", "Error", SESSION("PROCID"))
			End Select
			
			'処理対象年月日リスト取得
			If Not agclsWEShiftDataKoushinF.GetYMDList(xKigyoTbl(xKigyoIdx), xShainTbl(xShainIdx), xYMDTbl) Then
				Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Shift(vbs_kintai_data_update_shift.asp):処理対象年月日リスト取得処理エラー", "Error", SESSION("PROCID"))
			End If
				
			'∵∵∵∵∵∵∵∵∵∵ 年月日ループ開始 ∵∵∵∵∵∵∵∵∵∵
			For xYMDIdx = 0 To UBound(xYMDTbl)
				
				'年月日情報設定
				Call agclsShainSetting.SetKijyunYMD(xYMDTbl(xYMDIdx))
				
				'ワークデータ登録処理実行
				If Not cfKintaiDataUpdate_Shift_RegistWork(xKigyoTbl(xKigyoIdx), xShainTbl(xShainIdx), xYMDTbl(xYMDIdx)) Then
					Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Shift(vbs_kintai_data_update_shift.asp):データ登録処理失敗", "Error", SESSION("PROCID"))
					Exit Function
				End If
				
			Next
			'∴∴∴∴∴∴∴∴∴∴ 年月日ループ終了 ∴∴∴∴∴∴∴∴∴∴
				
		Next
		'△△△△△△△△△△  社員ループ終了 △△△△△△△△△△
	
	Next
	'▲▲▲▲▲▲▲▲▲▲ 企業ループ終了 ▲▲▲▲▲▲▲▲▲▲
	
	
	'正常終了
	cfKintaiDataUpdate_Shift = G_CON_TB_RETURN_VAL_SUCCESS
	
End Function



Function cfKintaiDataUpdate_Shift_RegistWork(xKigyoCd, xShainCd, xYMD)
'************************************************************************
'*  関数名		: Function cfKintaiDataUpdate_Shift_RegistWork() 
'*  機能概要	: シフトデータ更新共通処理(シフトWKテーブル更新)のワークデータ登録処理
'*  引数		: xKigyoCd : 企業CD
'*				: xShainCd : 社員CD
'*				: xYMD     : 年月日
'*  戻り値		: True:成功、False:失敗
'*  備考		: 
'*  更新履歴	: Rev 11.12.12 新規作成 by 鈴木
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
	'シフトデータ格納変数
	Dim xstrShiftOrder			'シフト順
	Dim xstrKinmuKubun			'勤務区分
	Dim xarrKinmuTime(1)		'0:出勤時間, 1:退勤時間
	Dim xarrWorkTime(7)			'0:開始時間, 1:終了時間, 2～7:空文字(共通処理での計算用)
	Dim xstrJiTenpoCd			'自店舗CD
	Dim xstrJiBushoCd			'自店舗の部署CD
	Dim xstrJiGyotaiCd			'自店舗の業態CD
	Dim xstrJiFcOwnerKigyoCd	'自店舗のFCｵｰﾅｰ企業CD
	Dim xstrOuenTenpoCd			'応援先店舗CD
	Dim xstrOuenBushoCd			'応援先店舗の部署CD
	Dim xstrOuenGyotaiCd		'応援先店舗の業態CD
	Dim xstrOuenFcOwnerKigyoCd	'応援先店舗のFCｵｰﾅｰ企業CD
	'人件費データ格納変数
	Dim xJinkenhi				'人件費
	Dim xZangyoTime				'残業時間
	Dim xarrKeisanTime(4)		'1:単価1勤務時間, 2:単価2勤務時間, 3:単価3勤務時間, 4:単価4勤務時間
	'集計値格納変数
	Dim xTimeSummary			'勤怠時間集計
	
On Error Resume Next
	
	cfKintaiDataUpdate_Shift_RegistWork = False
	
	'変数初期化
	For xIdx = 0 To 7
		xarrWorkTime(xIdx) = ""
	Next
	xTimeSummary = 0
	
	'------------------------------------------------------------
	' シフトデータを取得
	'------------------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT WE_ｼﾌﾄﾃﾞｰﾀ更新F.シフト順"
	xSql = xSql & "     , WE_ｼﾌﾄﾃﾞｰﾀ更新F.出勤時間"
	xSql = xSql & "     , WE_ｼﾌﾄﾃﾞｰﾀ更新F.退勤時間"
	xSql = xSql & "     , WE_ｼﾌﾄﾃﾞｰﾀ更新F.所属店舗CD"
	xSql = xSql & "     , WE_ｼﾌﾄﾃﾞｰﾀ更新F.所属部署CD"
	xSql = xSql & "     , M_所属店舗.業態CD AS 所属業態CD"
	xSql = xSql & "     , M_所属店舗.FCｵｰﾅｰ企業CD AS 所属FCｵｰﾅｰ企業CD"
	xSql = xSql & "     , WE_ｼﾌﾄﾃﾞｰﾀ更新F.店舗CD AS 応援店舗CD"
	xSql = xSql & "     , WE_ｼﾌﾄﾃﾞｰﾀ更新F.部署CD AS 応援部署CD"
	xSql = xSql & "     , M_店舗.業態CD AS 応援業態CD"
	xSql = xSql & "     , M_店舗.FCｵｰﾅｰ企業CD AS 応援FCｵｰﾅｰ企業CD"
	xSql = xSql & "     , WE_ｼﾌﾄﾃﾞｰﾀ更新F.勤務区分"
	xSql = xSql & "  FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_店舗"
	xSql = xSql & "    ON WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD = M_店舗.企業CD"
	xSql = xSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.店舗CD = M_店舗.店舗CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_店舗 M_所属店舗"
	xSql = xSql & "    ON WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD = M_所属店舗.企業CD"
	xSql = xSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.所属店舗CD = M_所属店舗.店舗CD"
	xSql = xSql & " WHERE " & agclsWEShiftDataKoushinF.GetCommonWhereSql()
	xSql = xSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD    = " & xKigyoCd
	xSql = xSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員CD    = " & xShainCd
	xSql = xSql & "   AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日    = '" & xYMD & "'"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       WE_ｼﾌﾄﾃﾞｰﾀ更新F.ｼﾌﾄ順"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
		Case SQL_NG, SQL_DATA_NONE
			Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Shift_RegistWork(vbs_kintai_data_update_shift.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			Exit Function
	End Select
	
	'------------------------------------------------------------
	' 取得したシフトデータを元に順次ワーク更新
	'------------------------------------------------------------
	For xIdx = 0 To Ubound(xTempTbl, 2)
		xstrShiftOrder         = xTempTbl( 0, xIdx)
		xarrKinmuTime(0)       = xTempTbl( 1, xIdx)
		xarrKinmuTime(1)       = xTempTbl( 2, xIdx)
		xarrWorkTime(0)        = xTempTbl( 1, xIdx)
		xarrWorkTime(1)        = xTempTbl( 2, xIdx)
		xstrJiTenpoCd          = xTempTbl( 3, xIdx)
		xstrJiBushoCd          = xTempTbl( 4, xIdx)
		xstrJiGyotaiCd         = xTempTbl( 5, xIdx)
		xstrJiFcOwnerKigyoCd   = xTempTbl( 6, xIdx)
		xstrOuenTenpoCd        = xTempTbl( 7, xIdx)
		xstrOuenBushoCd        = xTempTbl( 8, xIdx)
		xstrOuenGyotaiCd       = xTempTbl( 9, xIdx)
		xstrOuenFcOwnerKigyoCd = xTempTbl(10, xIdx)
		xstrKinmuKubun         = xTempTbl(11, xIdx)
		
		'単価時間設定を取得
		If agclsShainSetting.JinkenhiKubun = "0" Then
			'応援先でも自店舗設定を利用する場合 ⇒ 初回のみ自店舗での設定を取得
			If xIdx = 0 Then
				Select Case agclsTankaTimeSetting.GetTankaTimeSetting(agstrArgument_SessionId, agstrArgument_CreateDate, xKigyoCd, xstrJiTenpoCd, xYMD, False)
					Case SQL_NG
						Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Shift_RegistWork(vbs_kintai_data_update_shift.asp):単価時間設定取得処理エラー:" & err.Description, "Error", SESSION("PROCID"))
						Exit Function
					Case SQL_DATA_NONE
						Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Shift_RegistWork(vbs_kintai_data_update_shift.asp):単価時間設定ワーク未登録", "Error", SESSION("PROCID"))
						Exit Function
				End Select
			End If
		Else
			'応援先では他店舗設定を利用する場合 ⇒ データごとに設定を取得
			Select Case agclsTankaTimeSetting.GetTankaTimeSetting(agstrArgument_SessionId, agstrArgument_CreateDate, xKigyoCd, xstrOuenTenpoCd, xYMD, False)
				Case SQL_NG
					Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Shift_RegistWork(vbs_kintai_data_update_shift.asp):単価時間設定取得処理エラー:" & err.Description, "Error", SESSION("PROCID"))
					Exit Function
				Case SQL_DATA_NONE
					Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Shift_RegistWork(vbs_kintai_data_update_shift.asp):単価時間設定ワーク未登録", "Error", SESSION("PROCID"))
					Exit Function
			End Select
		End If
		
		'人件費計算処理実行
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
			Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Shift_RegistWork(vbs_kintai_data_update_shift.asp):人件費計算処理エラー", "Error", SESSION("PROCID"))
			Exit Function
		End If
		
		'------------------------------------------------------------
		' 『WB_共通_勤怠修正F』にデータ登録
		'------------------------------------------------------------
		'データ登録処理実行
		xSql = ""
		xSql = xSql & "UPDATE WE_ｼﾌﾄﾃﾞｰﾀ更新F"
		xSql = xSql & "   SET 労働時間 = " & (xarrKeisanTime(0) + xarrKeisanTime(1) + xarrKeisanTime(2) + xarrKeisanTime(3) + xarrKeisanTime(4))
		If CStr(agclsShainSetting.KyuyoKubun) = "2" Then
			'時給の場合 ⇒ 計算結果の人件費で更新
			xSql = xSql & "     , 人件費 = " & xJinkenhi
		Else
			'時給以外の場合 ⇒ "0"で更新
			xSql = xSql & "     , 人件費 = 0"
		End If
		xSql = xSql & " WHERE " & agclsWEShiftDataKoushinF.GetCommonWhereSql()
		xSql = xSql & "   AND 企業CD =  " & xKigyoCd
		xSql = xSql & "   AND 社員CD =  " & xShainCd
		xSql = xSql & "   AND 年月日 = '" & xYMD & "'"
		xSql = xSql & "   AND ｼﾌﾄ順  =  " & xstrShiftOrder
		'SQL実行
		objConn.execute xSql
		If err <> 0 Then
			Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Shift_RegistWork(vbs_kintai_data_update_shift.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			Exit Function
		End If
		
		'労働時間を集計
		xTimeSummary = xTimeSummary + (xarrKeisanTime(0) + xarrKeisanTime(1) + xarrKeisanTime(2) + xarrKeisanTime(3) + xarrKeisanTime(4))
		
	Next
	
	
	
	'------------------------------------------------------------
	' 『WB_共通_勤怠修正F』にデータ登録 ※総労働時間に応じて
	'------------------------------------------------------------
	xSql = ""
	Select Case xTimeSummary
		Case 0
			'総労働時間が0時間の場合 ⇒ 何もしない
		
		Case 24
			'総労働時間が24時間の場合 ⇒ エラーデータなので労働時間、人件費を"0"で更新
			xSql = xSql & "UPDATE WE_ｼﾌﾄﾃﾞｰﾀ更新F"
			xSql = xSql & "   SET 労働時間 = 0"
			xSql = xSql & "     , 人件費 = 0"
			xSql = xSql & " WHERE " & agclsWEShiftDataKoushinF.GetCommonWhereSql()
			xSql = xSql & "   AND 企業CD =  " & xKigyoCd
			xSql = xSql & "   AND 社員CD =  " & xShainCd
			xSql = xSql & "   AND 年月日 = '" & xYMD & "'"
			
		Case Else
			'上記以外の場合 ⇒ 日給者の場合は労働時間に応じて人件費を割振る
			If CStr(agclsShainSetting.KyuyoKubun) = "1" Then
				xSql = xSql & "UPDATE WE_ｼﾌﾄﾃﾞｰﾀ更新F"
				xSql = xSql & "   SET 人件費 = (労働時間 * " & agclsShainSetting.Nikkyu & ") / " & xTimeSummary
				xSql = xSql & " WHERE " & agclsWEShiftDataKoushinF.GetCommonWhereSql()
				xSql = xSql & "   AND 企業CD =  " & xKigyoCd
				xSql = xSql & "   AND 社員CD =  " & xShainCd
				xSql = xSql & "   AND 年月日 = '" & xYMD & "'"
			End If
			
	End Select
	'SQL実行
	If xSql <> "" Then
		objConn.execute xSql
		If err <> 0 Then
			Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_Shift_RegistWork(vbs_kintai_data_update_shift.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			Exit Function
		End If
	End If
	
	
	'正常終了
	cfKintaiDataUpdate_Shift_RegistWork = True
	
End Function

%>


