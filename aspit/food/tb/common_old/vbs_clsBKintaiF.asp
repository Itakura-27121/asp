<!-- vbs_clsBKintaiF.asp Rev 12.7.5 -->
<%

Class clsBKintaiF
'************************************************************************
'*  クラス名	: clsBKintaiF
'*  機能概要	: B_勤怠Fの操作クラス
'*  備考		: 
'*  更新履歴	: Rev 2011/12/12 新規作成 by 鈴木
'************************************************************************	
	
	'------------------------------------------------------------
	' メンバ変数
	'------------------------------------------------------------
	Public KigyoCd					'企業CD
	Public ShainCd					'社員CD
	Public YMD						'年月日
	Public TenpoCd					'店舗CD
	Public BushoCd					'部署CD
	Public KinmuKubun				'勤務区分
	Public KinmuShubetsu			'勤務種別(0:勤務、1:休暇)
	Public DakokuShukkinTime		'打刻出勤時間
	Public DakokuTaikinTime			'打刻退勤時間
	Public DakokuRestStartTime(3)	'打刻休憩開始時間(1～3)
	Public DakokuRestEndTime(3)		'打刻休憩終了時間(1～3)
	Public ShukkinTime				'出勤時間
	Public TaikinTime				'退勤時間
	Public RestStartTime(3)			'休憩開始時間(1～3)
	Public RestEndTime(3)			'休憩終了時間(1～3)
	Public InputTenpoCd				'入力店舗CD
	
	
	'------------------------------------------------------------
	' プロパティ
	'------------------------------------------------------------
	'休暇かどうか
	Public Property Get IsKyuka
		IsKyuka = (CStr(KinmuShubetsu) = "1")
	End Property
	
    
	'------------------------------------------------------------
	' メソッド
	'------------------------------------------------------------
	Function GetKintaiData(xKigyoCd, xShainCd, xYMD, xLockFlag)
	'************************************************************************
	'*  関数名      : Function GetKintaiData() 
	'*  機能概要    : 勤怠データ取得
	'*  引数        : xKigyoCd  : 企業CD
	'*              : xShainCd  : 社員CD
	'*              : xYMD      : 年月日(YYYY/MM/DD)
	'*              : xLockFlag : ﾛｯｸﾌﾗｸﾞ(False:ﾛｯｸしない、True:ﾛｯｸする)
	'*  戻り値      : SQL_SUCCESS, SQL_NG, SQL_DATA_NONE
	'*  備考        : 要DB接続
	'*  更新履歴    : Rev 11.12.12 新規作成 by 鈴木
	'*              : Rev 12.7.5 デッドロック対策 by 鈴木
	'************************************************************************
		Dim xIdx
		Dim xSql
		Dim xTempCnt
		Dim xTempTbl()
		
	On Error Resume Next
		
		GetKintaiData = SQL_NG
		
		'SQL生成
		xSql = ""
		xSql = xSql & "SELECT B_勤怠F.企業CD"
		xSql = xSql & "     , B_勤怠F.社員CD"
		xSql = xSql & "     , B_勤怠F.年月日"
		xSql = xSql & "     , B_勤怠F.店舗CD"
		xSql = xSql & "     , B_勤怠F.部署CD"
		xSql = xSql & "     , B_勤怠F.勤務区分"
		xSql = xSql & "     , IsNull(VM_勤怠基本勤務区分設定.種別, 1) AS 勤務種別"
		xSql = xSql & "     , IsNull(打刻出勤時間, '') AS 打刻出勤時間"
		xSql = xSql & "     , IsNull(打刻退勤時間, '') AS 打刻退勤時間"
		xSql = xSql & "     , IsNull(出勤時間, '') AS 出勤時間"
		xSql = xSql & "     , IsNull(退勤時間, '') AS 退勤時間"
		For xIdx = 1 To 3
			xSql = xSql & "     , IsNull(打刻休憩" & xIdx & "開始時間, '')"
			xSql = xSql & "     , IsNull(打刻休憩" & xIdx & "終了時間, '')"
			xSql = xSql & "     , IsNull(休憩" & xIdx & "開始時間    , '')"
			xSql = xSql & "     , IsNull(休憩" & xIdx & "終了時間    , '')"
		Next
		xSql = xSql & "     , 入力店舗CD"
		If xLockFlag = True Then
			xSql = xSql & "  FROM B_勤怠F WITH (ROWLOCK, UPDLOCK)"
		Else
			xSql = xSql & "  FROM B_勤怠F"
		End If
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       VM_勤怠基本勤務区分設定"
		xSql = xSql & "    ON B_勤怠F.企業CD   = VM_勤怠基本勤務区分設定.企業CD"
		xSql = xSql & "   AND B_勤怠F.店舗CD   = VM_勤怠基本勤務区分設定.店舗CD"
		xSql = xSql & "   AND B_勤怠F.勤務区分 = VM_勤怠基本勤務区分設定.区分"
		xSql = xSql & " WHERE B_勤怠F.企業CD =  " & xKigyoCd
		xSql = xSql & "   AND B_勤怠F.社員CD =  " & xShainCd
		xSql = xSql & "   AND B_勤怠F.年月日 = '" & xYMD & "'"
		'SQL実行
		Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "GetKintaiData(vbs_clsBKintaiF.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
				Exit Function
			Case SQL_DATA_NONE
				GetKintaiData = SQL_DATA_NONE
				Exit Function
		End Select
		
		'取得値をメンバ変数にセット
		KigyoCd           = cfKintaiCommon_CStr(xTempTbl( 0, 0))
		ShainCd           = cfKintaiCommon_CStr(xTempTbl( 1, 0))
		YMD               = cfKintaiCommon_CStr(xTempTbl( 2, 0))
		TenpoCd           = cfKintaiCommon_CStr(xTempTbl( 3, 0))
		BushoCd           = cfKintaiCommon_CStr(xTempTbl( 4, 0))
		KinmuKubun        = cfKintaiCommon_CStr(xTempTbl( 5, 0))
		KinmuShubetsu     = cfKintaiCommon_CStr(xTempTbl( 6, 0))
		DakokuShukkinTime = cfKintaiCommon_CStr(xTempTbl( 7, 0))
		DakokuTaikinTime  = cfKintaiCommon_CStr(xTempTbl( 8, 0))
		ShukkinTime       = cfKintaiCommon_CStr(xTempTbl( 9, 0))
		TaikinTime        = cfKintaiCommon_CStr(xTempTbl(10, 0))
		For xIdx = 0 To 2
			DakokuRestStartTime(xIdx+1) = cfKintaiCommon_CStr(xTempTbl((4 * xIdx) + 11, 0))
			DakokuRestEndTime(xIdx+1)   = cfKintaiCommon_CStr(xTempTbl((4 * xIdx) + 12, 0))
			RestStartTime(xIdx+1)       = cfKintaiCommon_CStr(xTempTbl((4 * xIdx) + 13, 0))
			RestEndTime(xIdx+1)         = cfKintaiCommon_CStr(xTempTbl((4 * xIdx) + 14, 0))
		Next
		InputTenpoCd      = cfKintaiCommon_CStr(xTempTbl(23, 0))
		
		'正常終了
		GetKintaiData = SQL_SUCCESS
		
	End Function
	
	
	Function CanShukkinDakoku()
	'************************************************************************
	'*  関数名		: Function CanShukkinDakoku() 
	'*  機能概要	: 出勤打刻が可能かどうか
	'*  引数		: 無し
	'*  戻り値		: True:打刻可能、False:打刻不可
	'*  備考		: 
	'*  更新履歴	: Rev 11.12.12 新規作成 by 鈴木
	'************************************************************************
		Dim xIdx
	On Error Resume Next
		CanShukkinDakoku = False
		If (DakokuShukkinTime <> "") Or (DakokuTaikinTime <> "") Or (ShukkinTime <> "") Or (TaikinTime <> "") Then
			Exit Function
		End If
		For xIdx = 1 To 3
			If (DakokuRestStartTime(xIdx) <> "") Or (DakokuRestEndTime(xIdx) <> "") Or (RestStartTime(xIdx) <> "") Or (RestEndTime(xIdx) <> "") Then
				Exit Function
			End If
		Next
		CanShukkinDakoku = True
	End Function
	
	
	Function IsRestTime(xTime)
	'************************************************************************
	'*  関数名		: Function IsRestTime() 
	'*  機能概要	: 指定時間が休憩時間内かどうかチェック
	'*  引数		: xTime : チェック対象時間(HH:MM)
	'*  戻り値		: True:休憩時間内、False:休憩時間外
	'*  備考		: 
	'*  更新履歴	: Rev 11.12.12 新規作成 by 鈴木
	'************************************************************************
		Dim xIdx
	On Error Resume Next
		IsRestTime = False
		If xTime = "" Then Exit Function
		For xIdx = 1 To 3
			If IsRestTime = False Then
				If (RestStartTime(xIdx) <> "") And (RestEndTime(xIdx) <> "") Then
					'休憩開始時間、終了時間が共に入力ある場合のみチェック
					If RestStartTime(xIdx) <= RestEndTime(xIdx) Then
						'休憩時間が日跨ぎしない場合
						If (RestStartTime(xIdx) <= xTime) And (xTime <= RestEndTime(xIdx)) Then
							IsRestTime = True
						End If
					Else
						'休憩時間が日跨ぎする場合
						If (RestStartTime(xIdx) <= xTime) Or (xTime <= RestEndTime(xIdx)) Then
							IsRestTime = True
						End If
					End If
				End If
			End If
		Next
	End Function
	
	
	Function GetRestStartRegistableIndex()
	'************************************************************************
	'*  関数名		: Function GetRestStartRegistableIndex() 
	'*  機能概要	: 休憩開始登録対象の休憩Indexを取得
	'*  引数		: なし
	'*  戻り値		: 0:登録不可、1～3:登録可能休憩Index
	'*  備考		: 
	'*  更新履歴	: Rev 11.12.12 新規作成 by 鈴木
	'************************************************************************
		Dim xIdx
	On Error Resume Next
		GetRestStartRegistableIndex = 0
		For xIdx = 1 To 3
			'休憩時間の項目がすべて未入力の場合 ⇒ 登録可能な休憩Indexとみなす
			If (DakokuRestStartTime(xIdx) = "") And (RestStartTime(xIdx) = "") And (RestEndTime(xIdx) = "") And (DakokuRestEndTime(xIdx) = "") Then
				GetRestStartRegistableIndex = xIdx
				Exit Function
			End If
		Next
	End Function
	
	
	Function GetRestEndRegistableIndex()
	'************************************************************************
	'*  関数名		: Function GetRestEndRegistableIndex() 
	'*  機能概要	: 休憩終了登録対象の休憩Indexを取得
	'*  引数		: なし
	'*  戻り値		: 0:登録不可、1～3:登録可能休憩Index
	'*  備考		: 
	'*  更新履歴	: Rev 11.12.12 新規作成 by 鈴木
	'************************************************************************
		Dim xIdx
	On Error Resume Next
		GetRestEndRegistableIndex = 0
		'対になる休憩開始Indexを後方から探す
		For xIdx = 0 To 2
			If GetRestEndRegistableIndex = 0 Then
				'(休憩開始が入力済み AND 休憩終了が未入力)の場合 ⇒ 対になる休憩開始とみなす
				If (RestStartTime(3-xIdx) <> "") And (RestEndTime(3-xIdx) = "") And (DakokuRestEndTime(3-xIdx) = "") Then
					GetRestEndRegistableIndex = 3-xIdx
				End If
			End If
		Next
		If GetRestEndRegistableIndex <> 0 Then
			Exit Function
		End If
		'対になる休憩開始Indexが存在しない場合 ⇒ 休憩終了のみを登録可能な休憩Indexを前方から探す
		For xIdx = 1 To 3
			If GetRestEndRegistableIndex = 0 Then
				'休憩時間の項目がすべて未入力の場合 ⇒ 登録可能な休憩Indexとみなす
				If (DakokuRestStartTime(xIdx) = "") And (RestStartTime(xIdx) = "") And (RestEndTime(xIdx) = "") And (DakokuRestEndTime(xIdx) = "") Then
					GetRestEndRegistableIndex = xIdx
				End If
			End If
		Next
	End Function
	
End Class


%>
