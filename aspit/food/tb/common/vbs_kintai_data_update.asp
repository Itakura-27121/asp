<!-- vbs_kintai_data_update.asp Rev 15.11.12 -->
<%
'■定数宣言
'引数 - 起動フラグ
Const G_CON_TB_PROC_FLAG_SHIFT          = 10	'シフト(WK更新)
Const G_CON_TB_PROC_FLAG_KINTAI         = 20	'勤怠(実テーブル更新)
Const G_CON_TB_PROC_FLAG_TIMERECORDER   = 30	'タイムレコーダー(実テーブル更新)
'引数 - 打刻区分
Const G_CON_TB_DAKOKU_KUBUN_SHUKKIN     = 1		'出勤
Const G_CON_TB_DAKOKU_KUBUN_TAIKIN      = 2		'退勤
Const G_CON_TB_DAKOKU_KUBUN_NYUTEN      = 3		'入店
Const G_CON_TB_DAKOKU_KUBUN_SHUTEN      = 4		'出店
Const G_CON_TB_DAKOKU_KUBUN_REST_START  = 5		'休憩開始
Const G_CON_TB_DAKOKU_KUBUN_REST_END    = 6		'休憩終了
Const G_CON_TB_DAKOKU_KUBUN_REST_MINUTE = 7		'休憩(分数指定)
Const G_CON_TB_DAKOKU_KUBUN_COUNT1      = 8		'カウント1
Const G_CON_TB_DAKOKU_KUBUN_COUNT2      = 9		'カウント2
Const G_CON_TB_DAKOKU_KUBUN_COUNT3      = 10	'カウント3

'戻値
Const G_CON_TB_RETURN_VAL_SUCCESS       = 0		'処理正常終了
Const G_CON_TB_RETURN_VAL_SHIFT_OVERLAP = 10	'シフト重複
Const G_CON_TB_RETURN_VAL_SHIME_ZUMI    = 20	'勤怠締済
Const G_CON_TB_RETURN_VAL_NODATA        = 21	'勤怠データ無し
Const G_CON_TB_RETURN_VAL_OUEN_OVERLAP  = 22	'応援データ重複
Const G_CON_TB_RETURN_VAL_KAKUNINZUMI   = 23	'勤怠確認済み
Const G_CON_TB_RETURN_VAL_DAKOKUERR     = 30	'打刻マージエラー
Const G_CON_TB_RETURN_VAL_DB_ERROR      = 9		'DBエラー
Const G_CON_TB_RETURN_VAL_OTHER_ERROR   = 9999	'その他エラー

'■変数宣言
'引数格納変数
Dim agstrArgument_ProcFlag				'起動ﾌﾗｸﾞ
Dim agstrArgument_SessionId				'セッションID
Dim agstrArgument_CreateDate			'作成日時
Dim agstrArgument_UserId				'ユーザID
Dim agstrArgument_KigyoCd				'企業CD
Dim agstrArgument_ShainCd				'社員CD
Dim agstrArgument_YMD					'年月日
Dim agstrArgument_DakokuKubun			'打刻区分
Dim agstrArgument_DakokuTime			'打刻時間
Dim agstrArgument_DakokuTimeRounded		'まるめ時間
Dim agstrArgument_Count					'カウント
Dim agstrArgument_OuenSakiTenpoCd		'応援先店舗
Dim agblnArgument_ForceAdjustKotsuhi	'交通費調整処理強制フラグ（True:強制する、False:強制しない）
    agblnArgument_ForceAdjustKotsuhi = False

Dim apblnRetryPossible_tb               'SQLリトライ可能フラグ
    apblnRetryPossible_tb = False 

'クラスオブジェクト格納変数
Dim agclsShainSetting			'社員設定クラス
Dim agclsTankaTimeSetting		'単価時間設定クラス(自店舗)
Dim agclsBKintaiF				'B_勤怠Fデータクラス
Dim agclsDakokuData				'打刻データクラス
Dim agclsWBKintaiDataKoushinF	'WB_勤怠ﾃﾞｰﾀ更新Fクラス
Dim agclsWEShiftDataKoushinF	'WE_ｼﾌﾄﾃﾞｰﾀ更新Fクラス

Function cfKintaiDataUpdate(xProcFlag _
							, xSessionId _
							, xCreateDate _
							, xUserId _
							, xKigyoCd _
							, xShainCd _
							, xYMD _
							, xDakokuKubun _
							, xDakokuTime _
							, xDakokuTimeRounded _
							, xCount _
							, xOuenSakiTenpoCd _
							, xDBFlag)
'************************************************************************
'*  関数名　　: Function cfKintaiDataUpdate() 
'*  機能概要　: 勤怠データ更新共通処理
'*  引数　　　: xProcFlag          : 起動フラグ
'*  　　　　　: xSessionId         : セッションID
'*  　　　　　: xCreateDate        : 作成日時(YYYY/MM/DD HH:MM:SS)
'*  　　　　　: xUserId            : ユーザID
'*  　　　　　: xKigyoCd           : 企業CD
'*  　　　　　: xShainCd           : 従業員CD
'*  　　　　　: xYMD               : 年月日(YYYY/MM/DD)
'*  　　　　　: xDakokuKubun       : 打刻区分
'*  　　　　　: xDakokuTime        : 打刻時間(HH:MM)
'*  　　　　　: xDakokuTimeRounded : まるめ時間(HH:MM)
'*  　　　　　: xCount             : カウント回数、休憩分数
'*  　　　　　: xOuenSakiTenpoCd   : 応援先店舗CD
'*  　　　　　: xDBFlag            : DB接続フラグ(True:接続する、False:接続しない)
'*  戻り値　　: コード
'*  備考　　　:
'*  更新履歴　: Rev 11.12.12 新規作成 by 鈴木
'*          　: Rev 15.8.18  勤怠入力強制更新仕様変更対応で交通費調整処理強制フラグ追加 by 吉村
'*            : Rev 15.11.12 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
	
	cfKintaiDataUpdate = G_CON_TB_RETURN_VAL_OTHER_ERROR
	
	'------------------------------------------------------------
	' 引数をグローバル変数に格納
	'------------------------------------------------------------
	agstrArgument_ProcFlag          = Trim(CStr(xProcFlag))
	agstrArgument_SessionId         = Trim(CStr(xSessionId))
	agstrArgument_CreateDate        = Trim(CStr(xCreateDate))
	agstrArgument_UserId            = Trim(CStr(xUserId))
	agstrArgument_KigyoCd           = Trim(CStr(xKigyoCd))
	agstrArgument_ShainCd           = Trim(CStr(xShainCd))
	agstrArgument_YMD               = Trim(CStr(xYMD))
	agstrArgument_DakokuKubun       = Trim(CStr(xDakokuKubun))
	agstrArgument_DakokuTime        = Trim(CStr(xDakokuTime))
	agstrArgument_DakokuTimeRounded = Trim(CStr(xDakokuTimeRounded))
	agstrArgument_Count             = Trim(CStr(xCount))
	agstrArgument_OuenSakiTenpoCd   = Trim(CStr(xOuenSakiTenpoCd))
	
	
	'------------------------------------------------------------
	' DB接続
	'------------------------------------------------------------
	If xDBFlag = True Then
		If cfConnectDatabase = False Then
			Exit Function
		End If
	End If
	
	
	'------------------------------------------------------------
	' インスタンス生成
	'------------------------------------------------------------
	Set agclsBKintaiF             = New clsBKintaiF
	Set agclsDakokuData           = New clsDakokuData
	Set agclsShainSetting         = New clsShainSetting
	Set agclsTankaTimeSetting     = New clsTankaTimeSetting
	Set agclsWBKintaiDataKoushinF = New clsWBKintaiDataKoushinF
	Set agclsWEShiftDataKoushinF  = New clsWEShiftDataKoushinF
	
	
	'------------------------------------------------------------
	' 起動フラグ別処理
	'------------------------------------------------------------
	Select Case CInt(agstrArgument_ProcFlag)
		Case G_CON_TB_PROC_FLAG_SHIFT
			cfKintaiDataUpdate = cfKintaiDataUpdate_Shift()
		Case G_CON_TB_PROC_FLAG_KINTAI
			cfKintaiDataUpdate = cfKintaiDataUpdate_Kintai()
		Case G_CON_TB_PROC_FLAG_TIMERECORDER
			cfKintaiDataUpdate = cfKintaiDataUpdate_Time()
	End Select
	
	
	'------------------------------------------------------------
	' インスタンス破棄
	'------------------------------------------------------------
	Set agclsShainSetting         = Nothing
	Set agclsTankaTimeSetting     = Nothing
	Set agclsBKintaiF             = Nothing
	Set agclsDakokuData           = Nothing
	Set agclsWBKintaiDataKoushinF = Nothing
	Set agclsWEShiftDataKoushinF  = Nothing
	
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	If xDBFlag = True Then
		Call cfCloseDatabase
	End If
	
	
End Function


%>


