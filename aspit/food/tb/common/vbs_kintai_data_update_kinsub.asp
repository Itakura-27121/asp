<!-- vbs_kintai_data_update_kinsub.asp Rev 17.9.12 -->
<%

'■定数宣言
'計算モード
Const P_CON_KINSUB_MODE_K_MON_WARI    = 1	'交通費:月単位:日割り
Const P_CON_KINSUB_MODE_K_MON_MATU    = 2	'交通費:月単位:月末一括
Const P_CON_KINSUB_MODE_K_DAY         = 3	'交通費:日単位
Const P_CON_KINSUB_MODE_K_DAY_LIMIT   = 4	'交通費:日単位(上限あり)
Const P_CON_KINSUB_MODE_J_GEKKYU_WARI = 5	'人件費:月給:日割り
Const P_CON_KINSUB_MODE_J_GEKKYU_MATU = 6	'人件費:月給:月末一括
Const P_CON_KINSUB_MODE_J_NOGEKKYU    = 7	'人件費:月給以外
'■変数宣言
Dim agHiwariFlag	'日割りフラグ


Function cfKintaiDataUpdate_KintaiSub(xSessionId, xCreateDate)
'************************************************************************
'*	関数名		: Function cfKintaiDataUpdate_KintaiSub() 
'*	機能概要	: 勤怠サブ更新処理
'*	引数		: xSessionId  : セッションID
'*				: xCreateDate : 作成日時
'*	戻り値		: True:成功、False:失敗
'*	備考		: 
'*	更新履歴	: Rev 11.12.12 新規作成 by 鈴木
'*				: Rev 13.3.22  所属店舗異動に対応 by 吉村
'*				: Rev 13.7.5   所属店舗異動判断バグ対応 by 山村
'*				: Rev 14.9.29  日付切替の設定考慮漏れバグ対応 by 吉村
'*              : Rev 15.4.8   エラーログ出力関数呼び出し時の不具合(引数不足)対応 by 福岡
'*              : Rev 15.6.25  応援交通費対応 by 田中
'*              : Rev 15.11.12 №15_053 勤怠強制更新対応 by 佐藤
'*              : Rev 16.3.1   交通費変更フラグをB_勤怠修正Fから取得するように変更 by 土井
'*              : Rev 17.9.12  No.16_070 【その他】サーバ負荷とエラー対策(s-9)・VM_社員設定を[VM_社員勤怠基本]に置換 by 吉村
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	Dim xShoriMode
	'処理対象データ保持変数
	Dim xKigyoCd		'企業CD
	Dim xShainCd		'社員CD
	Dim xKyoyoKubun		'給与区分(0:月給 1:日給 2:時給)
	Dim xGekkyuKeijyo	'月給計上(0:対象月の日数で日割　1:月末日に一括計上)
	Dim xKotsuhiKubun	'交通費区分(0:月単位 1:日単位 2:日単位(上限有り))
	Dim xKotsuhiKeijyo	'交通費計上(0:対象月の日数で日割　1:月末日に一括計上)
	Dim xResultCode

	
	cfKintaiDataUpdate_KintaiSub = False
	
	
	'------------------------------------------------------------
	' 処理対象社員一覧を取得
	'------------------------------------------------------------
	Set xParameterList = New ParameterList
	xSql = ""
	xSql = xSql & "SELECT DISTINCT"
	xSql = xSql & "       WB_共通_勤怠ｻﾌﾞF.企業CD"
	xSql = xSql & "     , WB_共通_勤怠ｻﾌﾞF.社員CD"
	xSql = xSql & "     , [VM_社員勤怠基本].給与区分"
	xSql = xSql & "     , [VM_社員勤怠基本].月給計上"
	xSql = xSql & "     , [VM_社員勤怠基本].交通費区分"
	xSql = xSql & "     , [VM_社員勤怠基本].交通費計上"
	xSql = xSql & "  FROM WB_共通_勤怠ｻﾌﾞF"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       [VM_社員勤怠基本]"
	xSql = xSql & "    ON WB_共通_勤怠ｻﾌﾞF.企業CD = [VM_社員勤怠基本].企業CD"
	xSql = xSql & "   AND WB_共通_勤怠ｻﾌﾞF.社員CD = [VM_社員勤怠基本].社員CD"
	xSql = xSql & " WHERE WB_共通_勤怠ｻﾌﾞF.SESSIONID    = ?"
	xSql = xSql & "   AND WB_共通_勤怠ｻﾌﾞF.作成日時     = ?"
	xSql = xSql & "   AND WB_共通_勤怠ｻﾌﾞF.処理対象ﾌﾗｸﾞ = 1"
    Call xParameterList.AddVarchar(xSessionId, 20)          'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(xCreateDate, 19)         '作成日時, varchar(19)
    xParameterList.RecompileOption = G_CON_RECOMPILE_FORCE  '改修前準拠のためRECOMPILEあり

    'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "cfKintaiDataUpdate_KintaiSub(vbs_kintai_data_update_kinsub.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        '処理対象データなし
        cfKintaiDataUpdate_KintaiSub = True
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

	
	'------------------------------------------------------------
	' 社員ごとに処理実行
	'------------------------------------------------------------
	For xIdx = 0 To UBound(xTempTbl, 2)
		
		'変数にセット
		xKigyoCd       = Trim(CStr(xTempTbl(0, xIdx)))
		xShainCd       = Trim(CStr(xTempTbl(1, xIdx)))
		xKyoyoKubun    = Trim(CStr(xTempTbl(2, xIdx)))
		xGekkyuKeijyo  = Trim(CStr(xTempTbl(3, xIdx)))
		xKotsuhiKubun  = Trim(CStr(xTempTbl(4, xIdx)))
		xKotsuhiKeijyo = Trim(CStr(xTempTbl(5, xIdx)))
		
		'社員情報取得
		Select Case agclsShainSetting.GetShainSetting(xTempTbl(0, xIdx), xTempTbl(1, xIdx))
			Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
				apblnRetryPossible_tb = True
				Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_KintaiSub(vbs_kintai_data_update_kinsub.asp):社員情報取得エラー（リトライ可）:" & err.Description, "Error", SESSION("PROCID"))
                Exit Function
			Case G_CON_RESULT_CODE_NG
                apblnRetryPossible_tb = False
				Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_KintaiSub(vbs_kintai_data_update_kinsub.asp):社員情報取得エラー（リトライ不可）:" & err.Description, "Error", SESSION("PROCID"))
				Exit Function
            Case SQL_DATA_NONE
				Call csOutputLogTxt(err.number, "cfKintaiDataUpdate_KintaiSub(vbs_kintai_data_update_kinsub.asp):社員情報なし", "Error", SESSION("PROCID"))
				Exit Function
		End Select
		
		'----------------------------------------------------
        ' 日割り計算が存在するかどうかチェック
        '----------------------------------------------------
        agHiwariFlag = ((xKotsuhiKubun = "0" And xKotsuhiKeijyo = "0") Or (xKyoyoKubun = "0" And xGekkyuKeijyo = "0"))
		
		'----------------------------------------------------
        ' 交通費を計算
        '----------------------------------------------------
        '計算モードを設定
        xShoriMode = 0
        Select Case xKotsuhiKubun
			Case "0" '月単位
				If xKotsuhiKeijyo = "0" Then
					'日割り
					xShoriMode = P_CON_KINSUB_MODE_K_MON_WARI
				Else
					'月末一括
					xShoriMode = P_CON_KINSUB_MODE_K_MON_MATU
				End If
			Case "1" '日単位
				xShoriMode = P_CON_KINSUB_MODE_K_DAY
			Case "2" '日単位(上限あり)
				xShoriMode = P_CON_KINSUB_MODE_K_DAY_LIMIT
		End Select


		'計算処理実行
		If xShoriMode <> 0 Then
			If Not cfKintaiDataUpdate_KintaiSub_Keisan(xSessionId, xCreateDate, xKigyoCd, xShainCd, xShoriMode) Then
				Exit Function
			End If

		End If
			
        '----------------------------------------------------
        ' 人件費を計算
        '----------------------------------------------------
        '計算モードを設定
        xShoriMode = 0
        If xKyoyoKubun = "0" Then
            '月給
            If xGekkyuKeijyo = "0" Then
                '日割
                xShoriMode = P_CON_KINSUB_MODE_J_GEKKYU_WARI
            Else
                '月末一括
                xShoriMode = P_CON_KINSUB_MODE_J_GEKKYU_MATU
            End If
        Else
            '月給以外
            xShoriMode = P_CON_KINSUB_MODE_J_NOGEKKYU
        End If
		'計算処理実行
		If xShoriMode <> 0 Then
			If Not cfKintaiDataUpdate_KintaiSub_Keisan(xSessionId, xCreateDate, xKigyoCd, xShainCd, xShoriMode) Then
				Exit Function
			End If
		End If
		
	Next
	
	
	'正常終了
	cfKintaiDataUpdate_KintaiSub = True
	
End Function


Function cfKintaiDataUpdate_KintaiSub_Keisan(xSessionId, xCreateDate, xKigyoCd, xShainCd, xMode)
'************************************************************************
'*	関数名		: Function cfKintaiDataUpdate_KintaiSub_Keisan() 
'*	機能概要	: 交通費計算処理
'*	引数		: xSessionId  : セッションID
'*				: xCreateDate : 作成日時
'*				: xKigyoCd    : 企業CD
'*				: xShainCd    : 社員CD
'*				: xMode       : 計算モード
'*	戻り値		: True:成功、False:失敗
'*	備考		: 月単位交通費を日割りの場合
'*	更新履歴	: Rev 11.12.12 新規作成 by 鈴木
'*              : Rev 15.6.25  応援交通費対応 by 田中 ＆ 吉村
'*              : Rev 15.11.12 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
	'年月日情報保持変数
	Dim xYMD			'年月日(YYYY/MM/DD)
	Dim xGatsudo		'月度(YYYY/MM)
	Dim xGatsudoFrom	'月度開始日(YYYY/MM/DD)
	Dim xGatsudoTo		'月度終了日(YYYY/MM/DD)
	Dim xNissu			'月度日数
	'計算用変数
	Dim xGatsudoMatu
	Dim xKeisanFlag
	Dim xKeisan
	Dim xKeisanSum
    '交通費取得用変数
	Dim xJitenKotuhiCnt     '自店交通費データ数
	Dim xJitenKotuhiTbl()   '自店交通費データ
	'交通費計算用
	Dim xExistsKintaiShusei 'B_勤怠修正Fレコード有無
	Dim xKintaiSubKotsuhi   'B_勤怠ｻﾌﾞF.交通費
	Dim xOuenOtherTenpoFlag '他店応援フラグ
	Dim xResultCode
	Dim xKotsuhiChgFlg
	Dim xKintaiSyuseiUpdFlg

	xExistsKintaiShusei = 0
	xKintaiSubKotsuhi = 0
	xOuenOtherTenpoFlag = 0
	
	cfKintaiDataUpdate_KintaiSub_Keisan = False
	
	'----------------------------------------------------
	' 処理対象日付の一覧を取得
	'----------------------------------------------------
	xSql = cfKintaiDataUpdate_KintaiSub_SelectTargetDateSQL(xSessionId, xCreateDate, xKigyoCd, xShainCd)

	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xTempCnt, xTempTbl, "cfKintaiDataUpdate_KintaiSub_Keisan(vbs_kintai_data_update_kinsub.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        cfKintaiDataUpdate_KintaiSub_Keisan = True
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


	
	'----------------------------------------------------
	' 日別処理実行
	'----------------------------------------------------
	For xIdx = 0 To UBound(xTempTbl, 2)
		
		'変数に値をセット
		xYMD          = Trim(CStr(xTempTbl(0, xIdx)))
		xGatsudo      = Trim(CStr(xTempTbl(1, xIdx)))
		xGatsudoFrom  = Trim(CStr(xTempTbl(2, xIdx)))
		xGatsudoTo    = Trim(CStr(xTempTbl(3, xIdx)))
		xNissu        = CCur(Trim(CStr(xTempTbl(4, xIdx))))
		xExistsKintaiShusei = CInt(Trim(CStr(xTempTbl(5, xIdx))))
		xKintaiSubKotsuhi = CCur(Trim(CStr(xTempTbl(6, xIdx))))
		xOuenOtherTenpoFlag = CInt(Trim(CStr(xTempTbl(7, xIdx))))
		xKotsuhiChgFlg = CInt(Trim(CStr(xTempTbl(8, xIdx))))

		
		'社員情報に年月日情報をセット
		Call agclsShainSetting.SetKijyunYMD(xYMD)
		
		'月度開始日の場合 ⇒ 変数を初期化
		If xYMD = xGatsudoFrom Then
			xKeisan    = 0
			xKeisanSum = 0
			xKeisanFlag = False
		End If
		
		'----------------------------------------------------
		' 勤怠Fを補完する(日割りの場合のみ)
		'----------------------------------------------------

		If agHiwariFlag = True Then
			If CCur(agclsShainSetting.Kotsuhi) <> 0 Or CCur(agclsShainSetting.Gekkyu <> 0) Then
			    '交通費と月給のどちらかがある場合のみ実行
			    If Not cfKintaiDataUpdate_KintaiSub_KintaiHokan(xSessionId, xCreateDate, xKigyoCd, xShainCd, agclsShainSetting.TenpoCd, agclsShainSetting.BushoCd, xYMD) Then
					Exit Function
			    End If
			End If
		End If
		
	
		'----------------------------------------------------
		' 計算を行うかどうかチェック(日数が0以外の場合のみ)
		'----------------------------------------------------
		If xNissu > 0 Then
			Select Case xMode
				Case P_CON_KINSUB_MODE_K_MON_WARI, P_CON_KINSUB_MODE_K_MON_MATU, P_CON_KINSUB_MODE_J_GEKKYU_WARI, P_CON_KINSUB_MODE_J_GEKKYU_MATU
					'月度単位での計算の場合 ⇒ 月度範囲内に1回以上公休以外の勤務区分があるかチェック
					If xYMD = xGatsudoFrom Then
						'月初のみのチェックでＯＫ
						xKeisanFlag = cfKintaiDataUpdate_KintaiSub_IsExistsNotKokyu(xSessionId, xCreateDate, xKigyoCd, xShainCd, xGatsudoFrom, xGatsudoTo, xGatsudoMatu)

					End If
				Case Else
					'日単位での計算の場合 ⇒ 処理対象日が休暇かどうかチェック
					xKeisanFlag = cfKintaiDataUpdate_KintaiSub_IsExistsKimu(xSessionId, xCreateDate, xKigyoCd, xShainCd, xYMD, xYMD)
			End Select
		End If

		
		'----------------------------------------------------
		' 計算実行
		'----------------------------------------------------
		xKeisan = 0
        xKintaiSyuseiUpdFlg = False
		If xKeisanFlag = True Then
			If xMode = P_CON_KINSUB_MODE_K_MON_MATU Or xMode = P_CON_KINSUB_MODE_J_GEKKYU_MATU Then
				'月度内最終日の算出
				
			End If
			Select Case xMode
				Case P_CON_KINSUB_MODE_K_MON_WARI
					'★ 交通費/月単位/日割り
					If xYMD = xGatsudoTo Then
						'月度末の場合 ⇒ 端数調整を行う
						xKeisan = CCur(agclsShainSetting.Kotsuhi) - xKeisanSum
					Else
						'月度末以外の場合 ⇒ 日割計算(四捨五入)
						xKeisan = Round(CCur(agclsShainSetting.Kotsuhi) / xNissu)
					End If
				
				Case P_CON_KINSUB_MODE_K_MON_MATU
					'★ 交通費/月単位/月末一括
					If xYMD = xGatsudoMatu Then
						'月度内最終日の場合 ⇒ 交通費を計上
						xKeisan = CCur(agclsShainSetting.Kotsuhi)
					Else
						'月度内最終日以外の場合 ⇒ 交通費は0
						xKeisan = 0
					End If
				
				Case P_CON_KINSUB_MODE_K_DAY
					'★ 交通費/日単位 ⇒ 通常はM_社員.交通費をそのまま計上
					xKeisan = CCur(agclsShainSetting.Kotsuhi)
					
					If CInt(agstrArgument_ProcFlag) = G_CON_TB_PROC_FLAG_TIMERECORDER And _
						xExistsKintaiShusei = 0 And CStr(agclsShainSetting.KotuhiKasanKubun) = "0" And xOuenOtherTenpoFlag = 1 Then
						'タイムレコーダーからの起動 かつ 社員の交通費区分が日単位 かつ B_勤怠修正Fなし かつ 交通費加算区分 = 0 かつ 他店応援ありの場合 ⇒ 交通費0を設定
						xKeisan = 0
                        xKintaiSyuseiUpdFlg = True
					Else
						If xExistsKintaiShusei = 1 And xKotsuhiChgFlg = 1 Then
							'B_勤怠修正Fあり、交通費変更ありの場合、B_勤怠ｻﾌﾞF.交通費
							xKeisan = xKintaiSubKotsuhi
						End If
					End If
					
					If CInt(agstrArgument_ProcFlag) = G_CON_TB_PROC_FLAG_KINTAI Then
						'勤怠入力、応援入力起動 かつ 社員の交通費区分が日割りの場合 ⇒ 自店交通費を設定
						If (cfGetKintaiKotuhi(xSessionId, xCreateDate, xKigyoCd, xShainCd, xYMD, xJitenKotuhiCnt, xJitenKotuhiTbl)) Then
							xKeisan = CCur(xJitenKotuhiTbl(0, 0))
                        End If
					End If
					
				Case P_CON_KINSUB_MODE_K_DAY_LIMIT
					'★ 交通費/日単位(上限あり) ⇒ とりあえず、通常はM_社員.交通費をそのまま計上（後で上限チェック）
					xKeisan = CCur(agclsShainSetting.Kotsuhi)
					
					If CInt(agstrArgument_ProcFlag) = G_CON_TB_PROC_FLAG_TIMERECORDER And _
						xExistsKintaiShusei = 0 And CStr(agclsShainSetting.KotuhiKasanKubun) = "0" And xOuenOtherTenpoFlag = 1 Then
						'タイムレコーダーからの起動 かつ 社員の交通費区分が日単位 かつ B_勤怠修正Fなし かつ 交通費加算区分 = 0 かつ 他店応援ありの場合 ⇒ 交通費0を設定
						xKeisan = 0
                        xKintaiSyuseiUpdFlg = True
					Else
						If xExistsKintaiShusei = 1 And xKotsuhiChgFlg = 1 Then
							'B_勤怠修正Fあり、交通費変更ありの場合、B_勤怠ｻﾌﾞF.交通費
							xKeisan = xKintaiSubKotsuhi
						End If
					End If
					
					If CInt(agstrArgument_ProcFlag) = G_CON_TB_PROC_FLAG_KINTAI Then
						'勤怠入力、応援入力起動 かつ 社員の交通費区分が日割りの場合 ⇒ 自店交通費を設定
						If (cfGetKintaiKotuhi(xSessionId, xCreateDate, xKigyoCd, xShainCd, xYMD, xJitenKotuhiCnt, xJitenKotuhiTbl)) Then
							xKeisan = CCur(xJitenKotuhiTbl(0, 0))
						End If
					End If
					
					If CCur(agclsShainSetting.KotsuhiLimit) <> 0 Then
						'上限チェック
						If (xKeisanSum + xKeisan) > CCur(agclsShainSetting.KotsuhiLimit) Then
							'交通費を計上すると上限に達する場合 ⇒ 上限とここまでの積上げ交通費の差額を計上する
							xKeisan = CCur(agclsShainSetting.KotsuhiLimit) - xKeisanSum
						End If
					End If
					
				Case P_CON_KINSUB_MODE_J_GEKKYU_WARI
					'★ 人件費/月給/日割り
					If xYMD = xGatsudoTo Then
						'月度末の場合 ⇒ 端数調整を行う
						xKeisan = CCur(agclsShainSetting.Gekkyu) - xKeisanSum
					Else
						'月度末以外の場合 ⇒ 日割計算(四捨五入)
						xKeisan = Round(CCur(agclsShainSetting.Gekkyu) / xNissu)
					End If
				
				Case P_CON_KINSUB_MODE_J_GEKKYU_MATU
					'★ 人件費/月給/月末一括
					If xYMD = xGatsudoMatu Then
						'月度内最終日の場合 ⇒ 人件費を計上
						xKeisan = CCur(agclsShainSetting.Gekkyu)
					Else
						'月度内最終日以外の場合 ⇒ 人件費は0
						xKeisan = 0
					End If
					
				Case P_CON_KINSUB_MODE_J_NOGEKKYU
					'★ 人件費/月給以外 ⇒ 人件費は0
					xKeisan = 0
				
			End Select
			'積み上げ
			xKeisanSum = xKeisanSum + xKeisan
        End If
		
		
		'----------------------------------------------------
		' 勤怠サブ登録
		'----------------------------------------------------
		If xMode <= 4 Then
			'交通費計算の場合
			If Not cfKintaiDataUpdate_KintaiSub_Regist(xSessionId, xCreateDate, xKigyoCd, xShainCd, xYMD, xYMD, xKeisan, "") Then
				Exit Function
			End If
		Else
			'人件費計算の場合
			If Not cfKintaiDataUpdate_KintaiSub_Regist(xSessionId, xCreateDate, xKigyoCd, xShainCd, xYMD, xYMD, "", xKeisan) Then
				Exit Function
			End If
		End If

		'----------------------------------------------------
		' 勤怠修正F更新
		'----------------------------------------------------
		If xKintaiSyuseiUpdFlg = True Then
			If Not cfKintaiDataUpdate_KintaiSyusei_KotsuhiHenkoFlg(xSessionId, xCreateDate, xKigyoCd, xShainCd, xYMD) Then
				Exit Function
			End If
		End If
		
	Next
	
	'正常終了
	cfKintaiDataUpdate_KintaiSub_Keisan = True
	
End Function

Function cfKintaiDataUpdate_KintaiSub_SelectTargetDateSQL(xSessionId, xCreateDate, xKigyoCd, xShainCd)
'************************************************************************
'*	関数名		: Function cfKintaiDataUpdate_KintaiSub_SelectTargetDateSQL() 
'*	機能概要	: 処理対象日付取得用SQLを生成する
'*	引数		: xSessionId  : セッションID
'*				: xCreateDate : 作成日時
'*				: xKigyoCd    : 企業CD
'*				: xShainCd    : 社員CD
'*	戻り値		: 抽出SQL
'*	備考		: 
'*	更新履歴	: Rev 11.12.12 新規作成 by 鈴木
'*              : Rev 15.6.25  応援交通費対応 by 吉村
'*              : Rev 15.11.12 №15_053 勤怠強制更新対応 by 佐藤
'*              : Rev 16.3.1   交通費変更フラグをB_勤怠修正Fから取得するように変更 by 土井
'************************************************************************
	Dim xSql


	xSql = ""
	If agHiwariFlag = True Then
		'日割りフラグが立っている場合 ⇒ 対象月度のすべての日を対象にする
		xSql = xSql & "SELECT Z_年月日.年月日"
		xSql = xSql & "     , WK_月度.月度"
		xSql = xSql & "     , WK_月度.月度開始日"
		xSql = xSql & "     , WK_月度.月度終了日"
		xSql = xSql & "     , DateDiff(d, WK_月度.月度開始日, WK_月度.月度終了日) + 1 AS 日数"
		xSql = xSql & "     , CASE WHEN EXISTS"
		xSql = xSql & "       (SELECT * FROM [B_勤怠修正F]"
		xSql = xSql & "        WHERE [B_勤怠修正F].企業CD = " & xKigyoCd
		xSql = xSql & "          AND [B_勤怠修正F].社員CD = " & xShainCd
		xSql = xSql & "          AND [B_勤怠修正F].年月日 = Z_年月日.年月日"
		xSql = xSql & "       )"
		xSql = xSql & "       THEN 1"
		xSql = xSql & "       ELSE 0"
		xSql = xSql & "       END AS 勤怠修正レコード有無"
		xSql = xSql & "     , IsNull(B_勤怠ｻﾌﾞF.交通費,0)"
		xSql = xSql & "     , CASE WHEN EXISTS"
		xSql = xSql & "       (SELECT * FROM [WB_勤怠ﾃﾞｰﾀ更新F]"
		xSql = xSql & "        WHERE [WB_勤怠ﾃﾞｰﾀ更新F].SESSIONID = '" & xSessionId & "'"
		xSql = xSql & "          AND [WB_勤怠ﾃﾞｰﾀ更新F].作成日時 = '" & xCreateDate & "'"
		xSql = xSql & "          AND [WB_勤怠ﾃﾞｰﾀ更新F].企業CD = " & xKigyoCd
		xSql = xSql & "          AND [WB_勤怠ﾃﾞｰﾀ更新F].社員CD = " & xShainCd
		xSql = xSql & "          AND [WB_勤怠ﾃﾞｰﾀ更新F].年月日 = Z_年月日.年月日"
		xSql = xSql & "          AND [WB_勤怠ﾃﾞｰﾀ更新F].応援ﾌﾗｸﾞ = 1"
		xSql = xSql & "       )"
		xSql = xSql & "       THEN 1"
		xSql = xSql & "       ELSE 0"
		xSql = xSql & "       END AS 他店応援ﾌﾗｸﾞ"
		xSql = xSql & "     , ISNULL(WB_勤怠ﾃﾞｰﾀ更新F.交通費変更フラグ, ISNULL(B_勤怠修正F.交通費変更フラグ, 0))"
		xSql = xSql & "  FROM (SELECT WK_月度.月度"
		xSql = xSql & "             , CASE WHEN WK_月度.締日 = 99"
		xSql = xSql & "                    THEN WK_月度.月度 + '/01'"
		xSql = xSql & "                    ELSE CASE WHEN WK_月度.月度ﾌﾗｸﾞ = 0"
		xSql = xSql & "                              THEN Replace(Convert(Varchar(10),DateAdd(d,1,Convert(DateTime,WK_月度.月度 + '/'+ Convert(Varchar,WK_月度.締日))),120),'-','/')"
		xSql = xSql & "                              ELSE Replace(Convert(Varchar(10),DateAdd(m,-1,DateAdd(d,1,Convert(DateTime,WK_月度.月度 + '/'+ Convert(Varchar,WK_月度.締日)))),120),'-','/')"
		xSql = xSql & "                          END "
		xSql = xSql & "                END AS 月度開始日"
		xSql = xSql & "             , CASE WHEN WK_月度.締日 = 99"
		xSql = xSql & "                    THEN Replace(Convert(Varchar(10),DATEADD(d,-1,DATEADD(m,1,Convert(DateTime,WK_月度.月度 + '/01'))),120),'-','/')"
		xSql = xSql & "                    ELSE CASE WHEN WK_月度.月度ﾌﾗｸﾞ = 0"
		xSql = xSql & "                              THEN Replace(Convert(Varchar(10),DateAdd(m,1,Convert(DateTime,WK_月度.月度 + '/' + Convert(Varchar,WK_月度.締日))),120),'-','/')"
		xSql = xSql & "                              ELSE WK_月度.月度 + '/' + RIGHT('0' + Convert(Varchar,WK_月度.締日),2)"
		xSql = xSql & "                          END "
		xSql = xSql & "                END AS 月度終了日"
		xSql = xSql & "          FROM (SELECT DISTINCT"
		xSql = xSql & "                       dbo.fn_GetGetsudo(WB_共通_勤怠ｻﾌﾞF.年月日, VM_社員設定.締日, VM_社員設定.月度ﾌﾗｸﾞ) AS 月度"
		xSql = xSql & "                     , VM_社員設定.締日"
		xSql = xSql & "                     , VM_社員設定.月度ﾌﾗｸﾞ"
		xSql = xSql & "                  FROM WB_共通_勤怠ｻﾌﾞF"
		xSql = xSql & "                  LEFT JOIN"
		xSql = xSql & "                       VM_社員設定"
		xSql = xSql & "                    ON WB_共通_勤怠ｻﾌﾞF.企業CD = VM_社員設定.企業CD"
		xSql = xSql & "                   AND WB_共通_勤怠ｻﾌﾞF.社員CD = VM_社員設定.社員CD"
		xSql = xSql & "                 WHERE WB_共通_勤怠ｻﾌﾞF.SESSIONID    = '" & xSessionId & "'"
		xSql = xSql & "                   AND WB_共通_勤怠ｻﾌﾞF.作成日時     = '" & xCreateDate & "'"
		xSql = xSql & "                   AND WB_共通_勤怠ｻﾌﾞF.企業CD       =  " & xKigyoCd
		xSql = xSql & "                   AND WB_共通_勤怠ｻﾌﾞF.社員CD       =  " & xShainCd
		xSql = xSql & "                   AND WB_共通_勤怠ｻﾌﾞF.処理対象ﾌﾗｸﾞ = 1"
		xSql = xSql & "                ) WK_月度"
		xSql = xSql & "       ) WK_月度"
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       Z_年月日"
		xSql = xSql & "    ON Z_年月日.年月日 >= WK_月度.月度開始日"
		xSql = xSql & "   AND Z_年月日.年月日 <= WK_月度.月度終了日"
		xSql = xSql & " LEFT JOIN"
		xSql = xSql & "       B_勤怠ｻﾌﾞF"
		xSql = xSql & "    ON B_勤怠ｻﾌﾞF.企業CD = " & xKigyoCd
		xSql = xSql & "   AND B_勤怠ｻﾌﾞF.社員CD = " & xShainCd
		xSql = xSql & "   AND B_勤怠ｻﾌﾞF.年月日 = Z_年月日.年月日"
		xSql = xSql & " LEFT JOIN"
		xSql = xSql & "       B_勤怠修正F"
		xSql = xSql & "    ON B_勤怠修正F.企業CD = " & xKigyoCd
		xSql = xSql & "   AND B_勤怠修正F.社員CD = " & xShainCd
		xSql = xSql & "   AND B_勤怠修正F.年月日 = Z_年月日.年月日"
		xSql = xSql & " LEFT JOIN"
		xSql = xSql & "       WB_勤怠ﾃﾞｰﾀ更新F"
		xSql = xSql & "    ON B_勤怠ｻﾌﾞF.企業CD = WB_勤怠ﾃﾞｰﾀ更新F.企業CD"
		xSql = xSql & "   AND B_勤怠ｻﾌﾞF.社員CD = WB_勤怠ﾃﾞｰﾀ更新F.社員CD"
		xSql = xSql & "   AND B_勤怠ｻﾌﾞF.年月日 = WB_勤怠ﾃﾞｰﾀ更新F.年月日"
		xSql = xSql & "   AND [WB_勤怠ﾃﾞｰﾀ更新F].SESSIONID = '" & xSessionId & "'"
		xSql = xSql & "   AND [WB_勤怠ﾃﾞｰﾀ更新F].作成日時 = '" & xCreateDate & "'"
		xSql = xSql & "   AND [WB_勤怠ﾃﾞｰﾀ更新F].企業CD = " & xKigyoCd
		xSql = xSql & "   AND [WB_勤怠ﾃﾞｰﾀ更新F].社員CD = " & xShainCd
		xSql = xSql & "   AND [WB_勤怠ﾃﾞｰﾀ更新F].応援ﾌﾗｸﾞ = 0"
		xSql = xSql & " ORDER BY "
		xSql = xSql & "       Z_年月日.年月日"
	Else
		'日割りフラグが立っていない場合 ⇒ 勤怠Fに登録されている日を対象にする
		xSql = xSql & "SELECT WK_年月日.年月日"
		xSql = xSql & "     , WK_月度.月度"
		xSql = xSql & "     , WK_月度.月度データ開始日"
		xSql = xSql & "     , WK_月度.月度データ終了日"
		xSql = xSql & "     , WK_月度.日数"
		xSql = xSql & "     , CASE WHEN EXISTS"
		xSql = xSql & "       (SELECT * FROM [B_勤怠修正F]"
		xSql = xSql & "        WHERE [B_勤怠修正F].企業CD = " & xKigyoCd
		xSql = xSql & "          AND [B_勤怠修正F].社員CD = " & xShainCd
		xSql = xSql & "          AND [B_勤怠修正F].年月日 = WK_年月日.年月日"
		xSql = xSql & "       )"
		xSql = xSql & "       THEN 1"
		xSql = xSql & "       ELSE 0"
		xSql = xSql & "       END AS 勤怠修正レコード有無"
		xSql = xSql & "     , IsNull(B_勤怠ｻﾌﾞF.交通費,0)"
		xSql = xSql & "     , CASE WHEN EXISTS"
		xSql = xSql & "       (SELECT * FROM [WB_勤怠ﾃﾞｰﾀ更新F]"
		xSql = xSql & "        WHERE [WB_勤怠ﾃﾞｰﾀ更新F].SESSIONID = '" & xSessionId & "'"
		xSql = xSql & "          AND [WB_勤怠ﾃﾞｰﾀ更新F].作成日時 = '" & xCreateDate & "'"
		xSql = xSql & "          AND [WB_勤怠ﾃﾞｰﾀ更新F].企業CD = " & xKigyoCd
		xSql = xSql & "          AND [WB_勤怠ﾃﾞｰﾀ更新F].社員CD = " & xShainCd
		xSql = xSql & "          AND [WB_勤怠ﾃﾞｰﾀ更新F].年月日 = WK_年月日.年月日"
		xSql = xSql & "          AND [WB_勤怠ﾃﾞｰﾀ更新F].応援ﾌﾗｸﾞ = 1"
		xSql = xSql & "       )"
		xSql = xSql & "       THEN 1"
		xSql = xSql & "       ELSE 0"
		xSql = xSql & "       END AS 他店応援ﾌﾗｸﾞ"
		xSql = xSql & "     , ISNULL(WB_勤怠ﾃﾞｰﾀ更新F.交通費変更フラグ, ISNULL(B_勤怠修正F.交通費変更フラグ, 0))"
		xSql = xSql & "  FROM (SELECT WK_月度.月度"
		xSql = xSql & "             , WK_月度.月度開始日"
		xSql = xSql & "             , WK_月度.月度終了日"
		xSql = xSql & "             , MIN(WK_年月日.年月日) AS 月度データ開始日"
		xSql = xSql & "             , MAX(WK_年月日.年月日) AS 月度データ終了日"
		xSql = xSql & "             , COUNT(WK_年月日.年月日) AS 日数"
		xSql = xSql & "          FROM (SELECT WK_月度.月度"
		xSql = xSql & "                     , CASE WHEN WK_月度.締日 = 99"
		xSql = xSql & "                            THEN WK_月度.月度 + '/01'"
		xSql = xSql & "                            ELSE CASE WHEN WK_月度.月度ﾌﾗｸﾞ = 0"
		xSql = xSql & "                                      THEN Replace(Convert(Varchar(10),DateAdd(d,1,Convert(DateTime,WK_月度.月度 + '/'+ Convert(Varchar,WK_月度.締日))),120),'-','/')"
		xSql = xSql & "                                      ELSE Replace(Convert(Varchar(10),DateAdd(m,-1,DateAdd(d,1,Convert(DateTime,WK_月度.月度 + '/'+ Convert(Varchar,WK_月度.締日)))),120),'-','/')"
		xSql = xSql & "                                  END "
		xSql = xSql & "                        END AS 月度開始日"
		xSql = xSql & "                     , CASE WHEN WK_月度.締日 = 99"
		xSql = xSql & "                            THEN Replace(Convert(Varchar(10),DATEADD(d,-1,DATEADD(m,1,Convert(DateTime,WK_月度.月度 + '/01'))),120),'-','/')"
		xSql = xSql & "                            ELSE CASE WHEN WK_月度.月度ﾌﾗｸﾞ = 0"
		xSql = xSql & "                                      THEN Replace(Convert(Varchar(10),DateAdd(m,1,Convert(DateTime,WK_月度.月度 + '/' + Convert(Varchar,WK_月度.締日))),120),'-','/')"
		xSql = xSql & "                                      ELSE WK_月度.月度 + '/' + RIGHT('0' + Convert(Varchar,WK_月度.締日),2)"
		xSql = xSql & "                                  END "
		xSql = xSql & "                        END AS 月度終了日"
		xSql = xSql & "                  FROM (SELECT DISTINCT"
		xSql = xSql & "                               dbo.fn_GetGetsudo(WB_共通_勤怠F.年月日, VM_社員設定.締日, VM_社員設定.月度ﾌﾗｸﾞ) AS 月度"
		xSql = xSql & "                             , VM_社員設定.締日"
		xSql = xSql & "                             , VM_社員設定.月度ﾌﾗｸﾞ"
		xSql = xSql & "                          FROM WB_共通_勤怠F"
		xSql = xSql & "                          LEFT JOIN"
		xSql = xSql & "                               VM_社員設定"
		xSql = xSql & "                            ON WB_共通_勤怠F.企業CD = VM_社員設定.企業CD"
		xSql = xSql & "                           AND WB_共通_勤怠F.社員CD = VM_社員設定.社員CD"
		xSql = xSql & "                         WHERE WB_共通_勤怠F.SESSIONID    = '" & xSessionId & "'"
		xSql = xSql & "                           AND WB_共通_勤怠F.作成日時     = '" & xCreateDate & "'"
		xSql = xSql & "                           AND WB_共通_勤怠F.企業CD       = " & xKigyoCd
		xSql = xSql & "                           AND WB_共通_勤怠F.社員CD       = " & xShainCd
		xSql = xSql & "                       ) WK_月度"
		xSql = xSql & "               ) WK_月度"
		xSql = xSql & "         INNER JOIN"
		xSql = xSql & "               (SELECT 年月日"
		xSql = xSql & "                  FROM B_勤怠F"
		xSql = xSql & "                 WHERE 企業CD = " & xKigyoCd
		xSql = xSql & "                   AND 社員CD = " & xShainCd
		xSql = xSql & "                 UNION "
		xSql = xSql & "                SELECT 年月日"
		xSql = xSql & "                  FROM WB_共通_勤怠F"
		xSql = xSql & "                 WHERE WB_共通_勤怠F.SESSIONID = '" & xSessionId & "'"
		xSql = xSql & "                   AND WB_共通_勤怠F.作成日時  = '" & xCreateDate & "'"
		xSql = xSql & "                   AND WB_共通_勤怠F.企業CD    = " & xKigyoCd
		xSql = xSql & "                   AND WB_共通_勤怠F.社員CD    = " & xShainCd
		xSql = xSql & "               ) WK_年月日"
		xSql = xSql & "            ON WK_年月日.年月日 >= WK_月度.月度開始日"
		xSql = xSql & "           AND WK_年月日.年月日 <= WK_月度.月度終了日"
		xSql = xSql & "         GROUP BY"
		xSql = xSql & "               WK_月度.月度"
		xSql = xSql & "             , WK_月度.月度開始日"
		xSql = xSql & "             , WK_月度.月度終了日"
		xSql = xSql & "       ) WK_月度"
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       (SELECT 年月日"
		xSql = xSql & "          FROM B_勤怠F"
		xSql = xSql & "         WHERE 企業CD = " & xKigyoCd
		xSql = xSql & "           AND 社員CD = " & xShainCd
		xSql = xSql & "         UNION "
		xSql = xSql & "        SELECT 年月日"
		xSql = xSql & "          FROM WB_共通_勤怠F"
		xSql = xSql & "         WHERE WB_共通_勤怠F.SESSIONID = '" & xSessionId & "'"
		xSql = xSql & "           AND WB_共通_勤怠F.作成日時  = '" & xCreateDate & "'"
		xSql = xSql & "           AND WB_共通_勤怠F.企業CD    = " & xKigyoCd
		xSql = xSql & "           AND WB_共通_勤怠F.社員CD    = " & xShainCd
		xSql = xSql & "       ) WK_年月日"
		xSql = xSql & "    ON WK_年月日.年月日 >= WK_月度.月度データ開始日"
		xSql = xSql & "   AND WK_年月日.年月日 <= WK_月度.月度データ終了日"
		xSql = xSql & " LEFT JOIN"
		xSql = xSql & "       B_勤怠ｻﾌﾞF"
		xSql = xSql & "    ON B_勤怠ｻﾌﾞF.企業CD = " & xKigyoCd
		xSql = xSql & "   AND B_勤怠ｻﾌﾞF.社員CD = " & xShainCd
		xSql = xSql & "   AND B_勤怠ｻﾌﾞF.年月日 = WK_年月日.年月日"
		xSql = xSql & " LEFT JOIN"
		xSql = xSql & "       B_勤怠修正F"
		xSql = xSql & "    ON B_勤怠修正F.企業CD = " & xKigyoCd
		xSql = xSql & "   AND B_勤怠修正F.社員CD = " & xShainCd
		xSql = xSql & "   AND B_勤怠修正F.年月日 = WK_年月日.年月日"
		xSql = xSql & " LEFT JOIN"
		xSql = xSql & "       WB_勤怠ﾃﾞｰﾀ更新F"
		xSql = xSql & "    ON B_勤怠ｻﾌﾞF.企業CD = WB_勤怠ﾃﾞｰﾀ更新F.企業CD"
		xSql = xSql & "   AND B_勤怠ｻﾌﾞF.社員CD = WB_勤怠ﾃﾞｰﾀ更新F.社員CD"
		xSql = xSql & "   AND B_勤怠ｻﾌﾞF.年月日 = WB_勤怠ﾃﾞｰﾀ更新F.年月日"
		xSql = xSql & "   AND [WB_勤怠ﾃﾞｰﾀ更新F].SESSIONID = '" & xSessionId & "'"
		xSql = xSql & "   AND [WB_勤怠ﾃﾞｰﾀ更新F].作成日時 = '" & xCreateDate & "'"
		xSql = xSql & "   AND [WB_勤怠ﾃﾞｰﾀ更新F].企業CD = " & xKigyoCd
		xSql = xSql & "   AND [WB_勤怠ﾃﾞｰﾀ更新F].社員CD = " & xShainCd
		xSql = xSql & "   AND [WB_勤怠ﾃﾞｰﾀ更新F].応援ﾌﾗｸﾞ = 0"
		xSql = xSql & " ORDER BY"
		xSql = xSql & "       WK_年月日.年月日"
	End If
	
	'SQL返却
	cfKintaiDataUpdate_KintaiSub_SelectTargetDateSQL = xSql
End Function


Function cfKintaiDataUpdate_KintaiSub_IsExistsKimu(xSessionId, xCreateDate, xKigyoCd, xShainCd, xYMDFrom, xYMDTo)
'************************************************************************
'*	関数名		: Function cfKintaiDataUpdate_KintaiSub_IsExistsKimu() 
'*	機能概要	: 指定日範囲内に勤務日が存在するかどうか
'*	引数		: xSessionId  : セッションID
'*				: xCreateDate : 作成日時
'*				: xKigyoCd    : 企業CD
'*				: xShainCd    : 社員CD
'*				: xYMDFrom    : 開始日
'*				: xYMDTo   　 : 終了日
'*	戻り値		: True:勤務日が存在する、False:勤務日が存在しない
'*	備考		: 
'*	更新履歴	: Rev 11.12.12 新規作成 by 鈴木
'*              : Rev 15.11.12 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
	Dim xResultCode
	
	cfKintaiDataUpdate_KintaiSub_IsExistsKimu = False

	xSql = ""
	xSql = xSql & "SELECT TOP 1 WK_TBL.企業CD"
	xSql = xSql & "  FROM (SELECT 企業CD,店舗CD,勤務区分,年月日"
	xSql = xSql & "          FROM WB_共通_勤怠F"
	xSql = xSql & "         WHERE SESSIONID = '" & xSessionId & "'"
	xSql = xSql & "           AND 作成日時 = '" & xCreateDate & "'"
	xSql = xSql & "           AND 企業CD = " & xKigyoCd
	xSql = xSql & "           AND 社員CD = " & xShainCd
	If xYMDFrom = xYMDTo Then
		'単日指定
		xSql = xSql & "           AND 年月日 = '" & xYMDFrom & "'"
	Else
		'範囲指定
		xSql = xSql & "           AND 年月日 >= '" & xYMDFrom & "'"
		xSql = xSql & "           AND 年月日 <= '" & xYMDTo & "'"
	End If
	xSql = xSql & "       ) WK_TBL"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       VM_勤怠基本勤務区分設定"
	xSql = xSql & "    ON WK_TBL.企業CD = VM_勤怠基本勤務区分設定.企業CD"
	xSql = xSql & "   AND WK_TBL.店舗CD = VM_勤怠基本勤務区分設定.店舗CD"
	xSql = xSql & "   AND WK_TBL.勤務区分 = VM_勤怠基本勤務区分設定.区分"
	xSql = xSql & " WHERE VM_勤怠基本勤務区分設定.種別 <> 1"

	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xTempCnt, xTempTbl, "cfKintaiDataUpdate_KintaiSub_IsExistsKimu(vbs_kintai_data_update_kinsub.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
        cfKintaiDataUpdate_KintaiSub_IsExistsKimu = True
        Exit Function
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

	xSql = ""
	xSql = xSql & "SELECT TOP 1 WK_TBL.企業CD"
	xSql = xSql & "  FROM (SELECT B_勤怠F.企業CD AS 企業CD"
	xSql = xSql & "             , B_勤怠F.店舗CD AS 店舗CD"
	xSql = xSql & "             , B_勤怠F.勤務区分 AS 勤務区分"
	xSql = xSql & "             , B_勤怠F.年月日 AS 年月日"
	xSql = xSql & "          FROM B_勤怠F"
	xSql = xSql & "          LEFT JOIN"
	xSql = xSql & "               WB_共通_勤怠F"
	xSql = xSql & "            ON B_勤怠F.企業CD = WB_共通_勤怠F.企業CD"
	xSql = xSql & "           AND B_勤怠F.社員CD = WB_共通_勤怠F.社員CD"
	xSql = xSql & "           AND B_勤怠F.年月日 = WB_共通_勤怠F.年月日"
	xSql = xSql & "           AND WB_共通_勤怠F.SESSIONID = '" & xSessionId & "'"
	xSql = xSql & "           AND WB_共通_勤怠F.作成日時 = '" & xCreateDate & "'"
	xSql = xSql & "         WHERE WB_共通_勤怠F.企業CD IS NULL "
	xSql = xSql & "           AND B_勤怠F.企業CD = " & xKigyoCd
	xSql = xSql & "           AND B_勤怠F.社員CD = " & xShainCd
	If xYMDFrom = xYMDTo Then
		'単日指定
		xSql = xSql & "           AND B_勤怠F.年月日 = '" & xYMDFrom & "'"
	Else
		'範囲指定
		xSql = xSql & "           AND B_勤怠F.年月日 >= '" & xYMDFrom & "'"
		xSql = xSql & "           AND B_勤怠F.年月日 <= '" & xYMDTo & "'"
	End If
	xSql = xSql & "       ) WK_TBL"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       VM_勤怠基本勤務区分設定"
	xSql = xSql & "    ON WK_TBL.企業CD = VM_勤怠基本勤務区分設定.企業CD"
	xSql = xSql & "   AND WK_TBL.店舗CD = VM_勤怠基本勤務区分設定.店舗CD"
	xSql = xSql & "   AND WK_TBL.勤務区分 = VM_勤怠基本勤務区分設定.区分"
	xSql = xSql & " WHERE VM_勤怠基本勤務区分設定.種別 <> 1"

	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xTempCnt, xTempTbl, "cfKintaiDataUpdate_KintaiSub_IsExistsKimu(vbs_kintai_data_update_kinsub.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
        cfKintaiDataUpdate_KintaiSub_IsExistsKimu = True
        Exit Function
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

	
End Function


Function cfKintaiDataUpdate_KintaiSub_IsExistsNotKokyu(ByVal xSessionId, ByVal xCreateDate, ByVal xKigyoCd, ByVal xShainCd, ByVal xYMDFrom, ByVal xYMDTo, ByRef xYMDLast)
'************************************************************************
'*	関数名		: Function cfKintaiDataUpdate_KintaiSub_IsExistsNotKokyu() 
'*	機能概要	: 指定日範囲内に公休以外の勤務区分が存在するかどうか
'*	引数		: ByVal xSessionId  : セッションID
'*				: ByVal xCreateDate : 作成日時
'*				: ByVal xKigyoCd    : 企業CD
'*				: ByVal xShainCd    : 社員CD
'*				: ByVal xYMDFrom    : 開始日
'*				: ByVal xYMDTo      : 終了日
'*				: ByRef xYMDLast    : 実績末日
'*	戻り値		: True:公休以外の勤務区分が存在する、False:公休以外の勤務区分が存在しない
'*	備考		: 
'*	更新履歴	: Rev 12.10.12 新規作成 by 吉村
'*              : Rev 15.11.12 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
	Dim xResultCode

	
	cfKintaiDataUpdate_KintaiSub_IsExistsNotKokyu = False
	
	xSql = xSql & ""
	xSql = xSql & "SELECT TOP 1 年月日"
	xSql = xSql & " FROM"
	xSql = xSql & "("
	xSql = xSql & "  SELECT"
	xSql = xSql & "   WB_共通_勤怠F.企業CD"
	xSql = xSql & "  ,WB_共通_勤怠F.店舗CD"
	xSql = xSql & "  ,WB_共通_勤怠F.勤務区分"
	xSql = xSql & "  ,WB_共通_勤怠F.年月日"
	xSql = xSql & "   FROM WB_共通_勤怠F"
	xSql = xSql & "   WHERE SESSIONID = '" & xSessionId & "'"
	xSql = xSql & "     AND 作成日時 = '" & xCreateDate & "'"
	xSql = xSql & "     AND 企業CD = " & xKigyoCd
	xSql = xSql & "     AND 社員CD = " & xShainCd
	If xYMDFrom = xYMDTo Then
		'単日指定
		xSql = xSql & "     AND 年月日 = '" & xYMDFrom & "'"
	Else
		'範囲指定
		xSql = xSql & "     AND 年月日 BETWEEN '" & xYMDFrom & "' AND '" & xYMDTo & "'"
	End If
	xSql = xSql & "   UNION ALL "
	xSql = xSql & "  SELECT"
	xSql = xSql & "   B_勤怠F.企業CD AS 企業CD"
	xSql = xSql & "  ,B_勤怠F.店舗CD AS 店舗CD"
	xSql = xSql & "  ,B_勤怠F.勤務区分 AS 勤務区分"
	xSql = xSql & "  ,B_勤怠F.年月日 AS 年月日"
	xSql = xSql & "   FROM B_勤怠F"
	xSql = xSql & "   WHERE 企業CD = " & xKigyoCd
	xSql = xSql & "     AND 社員CD = " & xShainCd
	If xYMDFrom = xYMDTo Then
		'単日指定
		xSql = xSql & "     AND 年月日 = '" & xYMDFrom & "'"
	Else
		'範囲指定
		xSql = xSql & "     AND 年月日 BETWEEN '" & xYMDFrom & "' AND '" & xYMDTo & "'"
	End If
	xSql = xSql & "     AND NOT EXISTS"
	xSql = xSql & "  (SELECT * FROM WB_共通_勤怠F"
	xSql = xSql & "   WHERE WB_共通_勤怠F.企業CD = B_勤怠F.企業CD"
	xSql = xSql & "     AND WB_共通_勤怠F.社員CD = B_勤怠F.社員CD"
	xSql = xSql & "     AND WB_共通_勤怠F.年月日 = B_勤怠F.年月日"
	xSql = xSql & "     AND WB_共通_勤怠F.SESSIONID = '" & xSessionId & "'"
	xSql = xSql & "     AND WB_共通_勤怠F.作成日時 = '" & xCreateDate & "'"
	xSql = xSql & "  )"
	xSql = xSql & ") AS TMP"
	xSql = xSql & " WHERE 勤務区分 <> 2"
	xSql = xSql & " ORDER BY 年月日 DESC"
	
    'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xTempCnt, xTempTbl, "cfKintaiDataUpdate_KintaiSub_IsExistsNotKokyu(vbs_kintai_data_update_kinsub.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
			cfKintaiDataUpdate_KintaiSub_IsExistsNotKokyu = True
			xYMDLast = xTempTbl(0, 0)
			Exit Function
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

End Function



Function cfKintaiDataUpdate_KintaiSub_Regist(xSessionId, xCreateDate, xKigyoCd, xShainCd, xYMD, xYMDTo, xKotsuhi, xJinkenhi)
'************************************************************************
'*	関数名      : Function cfKintaiDataUpdate_KintaiSub_Regist() 
'*	機能概要    : 勤怠サブへの登録処理を実行する
'*	引数        : xSessionId  : セッションID
'*              : xCreateDate : 作成日時
'*              : xKigyoCd    : 企業CD
'*              : xShainCd    : 社員CD
'*              : xYMD        : 年月日
'*              : xYMDTo      : 年月日To
'*              : xKotsuhi 　 : 交通費
'*              : xJinkenhi　 : 人件費
'*	戻り値      : True:成功、False:失敗
'*	備考        : 
'*	更新履歴    : Rev 11.12.12 新規作成 by 鈴木
'*              : Rev 12.4.19 すでに登録されているカウント金額が"0"で上書きされるバグを修正 by 鈴木
'*              : Rev 15.11.12 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
	Dim xResultCode

	cfKintaiDataUpdate_KintaiSub_Regist = False
	
	xSql = ""
	xSql = xSql & "SELECT 企業CD"
	xSql = xSql & "  FROM WB_共通_勤怠ｻﾌﾞF"
	xSql = xSql & " WHERE WB_共通_勤怠ｻﾌﾞF.SESSIONID = '" & xSessionId & "'"
	xSql = xSql & "   AND WB_共通_勤怠ｻﾌﾞF.作成日時  = '" & xCreateDate & "'"
	xSql = xSql & "   AND WB_共通_勤怠ｻﾌﾞF.企業CD    =  " & xKigyoCd
	xSql = xSql & "   AND WB_共通_勤怠ｻﾌﾞF.社員CD    =  " & xShainCd
	xSql = xSql & "   AND WB_共通_勤怠ｻﾌﾞF.年月日    = '" & xYMD & "'"

    'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xTempCnt, xTempTbl, "cfKintaiDataUpdate_KintaiSub_Regist(vbs_kintai_data_update_kinsub.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
		'データあり ⇒ 更新処理実行
		xSql = ""
		xSql = xSql & "UPDATE WB_共通_勤怠ｻﾌﾞF"
		xSql = xSql & "   SET 処理対象ﾌﾗｸﾞ = 処理対象ﾌﾗｸﾞ"
		If CStr(xKotsuhi) <> "" Then
			xSql = xSql & "     , 交通費 = " & xKotsuhi
		End If
		If CStr(xJinkenhi) <> "" Then
			xSql = xSql & "     , 月給人件費 = " & xJinkenhi
		End If
		xSql = xSql & " WHERE WB_共通_勤怠ｻﾌﾞF.SESSIONID = '" & xSessionId & "'"
		xSql = xSql & "   AND WB_共通_勤怠ｻﾌﾞF.作成日時  = '" & xCreateDate & "'"
		xSql = xSql & "   AND WB_共通_勤怠ｻﾌﾞF.企業CD    =  " & xKigyoCd
		xSql = xSql & "   AND WB_共通_勤怠ｻﾌﾞF.社員CD    =  " & xShainCd
		xSql = xSql & "   AND WB_共通_勤怠ｻﾌﾞF.年月日    = '" & xYMD & "'"
            
		'SQL実行
        xResultCode = cfExecuteSql_CPT(xSql, Nothing, xTempCnt, "cfKintaiDataUpdate_KintaiSub_Regist(vbs_kintai_data_update_kinsub.asp)", SESSION("PROCID"), False)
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

    Case SQL_DATA_NONE
		'データ無し ⇒ 登録処理実行
		xSql = ""
		xSql = xSql & "INSERT INTO WB_共通_勤怠ｻﾌﾞF"
		xSql = xSql & "     ( SESSIONID"
		xSql = xSql & "     , 作成日時"
		xSql = xSql & "     , 企業CD"
		xSql = xSql & "     , 社員CD"
		xSql = xSql & "     , 処理対象ﾌﾗｸﾞ"
		xSql = xSql & "     , 年月日"
		xSql = xSql & "     , 交通費"
		xSql = xSql & "     , 月給人件費"
		xSql = xSql & "     , ｶｳﾝﾄ金額1"
		xSql = xSql & "     , ｶｳﾝﾄ金額2"
		xSql = xSql & "     , ｶｳﾝﾄ金額3"
		xSql = xSql & ") VALUES "
		xSql = xSql & "     ( '" & xSessionId & "'"
		xSql = xSql & "     , '" & xCreateDate & "'"
		xSql = xSql & "     ,  " & xKigyoCd
		xSql = xSql & "     ,  " & xShainCd
		xSql = xSql & "     , 0"
		xSql = xSql & "     , '" & xYMD & "'"
		If CStr(xKotsuhi) = "" Then
			xSql = xSql & "     , 0"
		Else
			xSql = xSql & "     , " & xKotsuhi
		End If
		If CStr(xJinkenhi) = "" Then
			xSql = xSql & "     , 0"
		Else
			xSql = xSql & "     , " & xJinkenhi
		End If
		xSql = xSql & "     , Null"
		xSql = xSql & "     , Null"
		xSql = xSql & "     , Null"
		xSql = xSql & ")"

		'SQL実行
        xResultCode = cfExecuteSql_CPT(xSql, Nothing, xTempCnt, "cfKintaiDataUpdate_KintaiSub_Regist(vbs_kintai_data_update_kinsub.asp)", SESSION("PROCID"), False)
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
	cfKintaiDataUpdate_KintaiSub_Regist = True
	
End Function


Function cfKintaiDataUpdate_KintaiSub_KintaiHokan(xSessionId, xCreateDate, xKigyoCd, xShainCd, xTenpoCd, xBushoCd, xYMD)
'************************************************************************
'*	関数名		: Function cfKintaiDataUpdate_KintaiSub_KintaiHokan() 
'*	機能概要	: 勤怠Fの補完処理
'*	引数		: xSessionId  : セッションID
'*				: xCreateDate : 作成日時
'*				: xKigyoCd    : 企業CD
'*				: xShainCd    : 社員CD
'*				: xTenpoCd    : 店舗CD
'*				: xBushoCd    : 部署CD
'*				: xYMD        : 年月日
'*	戻り値		: True:成功、False:失敗
'*	備考		: 
'*	更新履歴	: Rev 11.12.12 新規作成 by 鈴木
'*				: Rev 13.3.22  所属店舗異動に対応 by 吉村
'*				: Rev 13.7.5   所属店舗異動判断バグ対応 by 山村
'*				: Rev 14.9.29  日付切替の設定考慮漏れバグ対応 by 吉村
'*              : Rev 15.11.12 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
    Dim xResultCode
	
	cfKintaiDataUpdate_KintaiSub_KintaiHokan = False
	
	'『B_勤怠F』、『WB_共通_勤怠F』のどちらかに存在するかチェック
	xSql = ""
		xSql = xSql & "SELECT 企業CD"
		xSql = xSql & "  FROM B_勤怠F"
		xSql = xSql & " WHERE 企業CD =  " & xKigyoCd
		xSql = xSql & "   AND 社員CD =  " & xShainCd
		xSql = xSql & "   AND 年月日 = '" & xYMD & "'"
'		xSql = xSql & "   AND 勤務区分 <> 2" 
		xSql = xSql & " UNION ALL "
	xSql = xSql & "SELECT 企業CD"
	xSql = xSql & "  FROM WB_共通_勤怠F"
	xSql = xSql & " WHERE SESSIONID = '" & xSessionId & "'"
	xSql = xSql & "   AND 作成日時  = '" & xCreateDate & "'"
	xSql = xSql & "   AND 企業CD    =  " & xKigyoCd
	xSql = xSql & "   AND 社員CD    =  " & xShainCd
	xSql = xSql & "   AND 年月日    = '" & xYMD & "'"

    'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xTempCnt, xTempTbl, "cfKintaiDataUpdate_KintaiSub_KintaiHokan(vbs_kintai_data_update_kinsub.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
			'データあり ⇒ 補完を行わない
			cfKintaiDataUpdate_KintaiSub_KintaiHokan = True
			Exit Function
    Case SQL_DATA_NONE
		'データなし ⇒ 『WB_共通_勤怠F』に公休データを登録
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
		xSql = xSql & "     , 入力店舗CD"
		xSql = xSql & "     , ユーザID" '← gap070.exeで勤怠データを取り込めるようにするための仮対応
		xSql = xSql & ") "
		xSql = xSql & "VALUES"
		xSql = xSql & "     ( '" & xSessionId & "'"
		xSql = xSql & "     , '" & xCreateDate & "'"
		xSql = xSql & "     ,  " & xKigyoCd
		xSql = xSql & "     ,  " & xShainCd
		xSql = xSql & "     , '" & xYMD & "'"
		xSql = xSql & "     ,  " & xTenpoCd
		xSql = xSql & "     ,  " & xBushoCd
		xSql = xSql & "     , 2"
		xSql = xSql & "     ,  " & xTenpoCd
		xSql = xSql & "     , 'TBP220'" '← gap070.exeで勤怠データを取り込めるようにするための仮対応
		xSql = xSql & ")"

		'SQL実行
        xResultCode = cfExecuteSql_CPT(xSql, Nothing, xTempCnt, "cfKintaiDataUpdate_KintaiSub_KintaiHokan(vbs_kintai_data_update_kinsub.asp)", SESSION("PROCID"), False)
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
	cfKintaiDataUpdate_KintaiSub_KintaiHokan = True
	
End Function

Function cfKintaiDataUpdate_KintaiSyusei_KotsuhiHenkoFlg(xSessionId, xCreateDate, xKigyoCd, xShainCd, xYMD)
'************************************************************************
'*	関数名      : Function cfKintaiDataUpdate_KintaiSyusei_KotsuhiHenkoFlg() 
'*	機能概要    : 勤怠修正の更新処理を実行する(交通費変更フラグを立てる)
'*	引数        : xSessionId  : セッションID
'*              : xCreateDate : 作成日時
'*              : xKigyoCd    : 企業CD
'*              : xShainCd    : 社員CD
'*              : xYMD        : 年月日
'*	戻り値      : True:成功、False:失敗
'*	備考        : 
'*	更新履歴    : Rev 15.11.12 №15_053 勤怠強制更新対応 by 福岡
'************************************************************************
	Dim xSql
	Dim xTempCnt
	Dim xResultCode

	cfKintaiDataUpdate_KintaiSyusei_KotsuhiHenkoFlg = False
	
	xSql = ""
	xSql = xSql & "UPDATE WB_共通_勤怠修正F"
	xSql = xSql & "   SET 交通費変更フラグ = 1"
	xSql = xSql & " WHERE WB_共通_勤怠修正F.SESSIONID = '" & xSessionId & "'"
	xSql = xSql & "   AND WB_共通_勤怠修正F.作成日時  = '" & xCreateDate & "'"
	xSql = xSql & "   AND WB_共通_勤怠修正F.企業CD    =  " & xKigyoCd
	xSql = xSql & "   AND WB_共通_勤怠修正F.社員CD    =  " & xShainCd
	xSql = xSql & "   AND WB_共通_勤怠修正F.年月日    = '" & xYMD & "'"
            
	'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, Nothing, xTempCnt, "cfKintaiDataUpdate_KintaiSyusei_KotsuhiHenkoFlg(vbs_kintai_data_update_kinsub.asp)", SESSION("PROCID"), False)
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
	cfKintaiDataUpdate_KintaiSyusei_KotsuhiHenkoFlg = True
	
End Function

Function cfGetKintaiKotuhi(ByVal xSessionId, ByVal xCreateDate, ByVal xKigyoCd, ByVal xShainCd, ByVal xYMD, ByRef rListCnt, ByRef rListTbl())
'************************************************************************
'*	関数名		: Function cfGetKintaiKotuhi() 
'*	機能概要	: 自店交通費を取得
'*	引数		: ByVal xSessionId  : セッションID
'*				: ByVal xCreateDate : 作成日時
'*				: ByVal xKigyoCd    : 企業CD
'*				: ByVal xShainCd    : 社員CD
'*				: ByVal xYMD        : 年月日
'*				: ByVal rListCnt    : 自店交通費データ数
'*				: ByVal rListTbl()  : 自店交通費データ
'*	戻り値		: True:存在する、False:存在しない
'*	備考		: 
'*	更新履歴	: Rev 15.6.25 新規作成 自店交通費対応 by 田中
'*              : Rev 15.11.12 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
	Dim xSql
	Dim xResultCode

	cfGetKintaiKotuhi = False
	
	xSql = xSql & ""
	xSql = xSql & " SELECT "
	xSql = xSql & "     自店交通費 "
	xSql = xSql & " FROM "
	xSql = xSql & "     WB_勤怠ﾃﾞｰﾀ更新F "
	xSql = xSql & " WHERE SESSIONID = '" & xSessionId & "'"
	xSql = xSql & " AND   作成日時 = '" & xCreateDate & "'"
	xSql = xSql & " AND   企業CD = " & xKigyoCd
	xSql = xSql & " AND   社員CD = " & xShainCd
	xSql = xSql & " AND   年月日 = '" & xYMD & "'"
	xSql = xSql & " AND   応援ﾌﾗｸﾞ = 0 "

	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, rListCnt, rListTbl, "cfGetKintaiKotuhi(vbs_kintai_data_update_kinsub.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		rListCnt = 0
		Erase rListTbl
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

    cfGetKintaiKotuhi = True
	
End Function

%>


