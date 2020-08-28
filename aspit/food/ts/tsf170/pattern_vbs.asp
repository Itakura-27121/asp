<!-- pattern_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	Dim apPatternCd
	Dim apPatternListTbl()			'パターンリスト
	Dim apPatternListCnt			'パターン数
	Dim apPatternInfoTbl()			'パターン情報
	Dim apPatternInfoCnt			'検索結果件数
	Dim apColumnMotoListTbl()		'選択元項目リスト
	Dim apColumnMotoListCnt			'選択元項目数
	Dim apPatternDetailListTbl()	'パターン詳細リスト
	Dim apPatternDetailListCnt		'パターン詳細数
	Dim apOutputConfigListTbl()		'定期出力設定リスト
	Dim apOutputConfigListFlg		'定期出力設定存在フラグ

	Dim apConvertKbnListTbl()		'M_仕入実績変換区分表データ
	Dim apConvertKbnListCnt			'M_仕入実績変換区分表データ件数
	Dim apFormatTextList2Tbl()		'フォーマット形式(日付)リスト
	Dim apFormatTextList2Cnt		'フォーマット形式(日付)数
	Dim apFormatTextList4Tbl()		'フォーマット形式(コード)リスト
	Dim apFormatTextList4Cnt		'フォーマット形式(コード)数
	Dim apFormatTextList5Tbl()		'フォーマット形式(日付)リスト
	Dim apFormatTextList5Cnt		'フォーマット形式(日付)数
	Dim apViewName					'対象Viewﾃｰﾌﾞﾙ名
	Dim apMikenpinDisplayConfig		'未検品一覧選択肢表示設定
	Dim apSaishinKaikakeSumiFlg		'最新買掛済分フラグ
	Dim apGaibuServerRenkeiFlg		'外部ｻｰﾊﾞ連携フラグ
	Dim apShokuzaiFormatShiyouFlg	'食材特殊フォーマット使用フラグ
	Dim apNouhinsakiShiyouFlg		'納品先使用フラグ
	
Sub asInitialize_Pattern()
'************************************************************************
'*  関数名      : Sub asInitialize_Pattern()
'*  機能概要    : パターン設定画面の初期処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
'*	            : Rev 17.8.22  セッションチェックの追加 by 松尾
'*              : Rev 19.7.24  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 鈴木
'************************************************************************
	'セッションチェック
	If Not cfSessionCheck_t() Then
		Response.End
	End If
    
    '決算日＆月度ﾌﾗｸﾞを取得
	If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg)) Then
		apintDefault_ErrCd = 1
		Exit Sub
	End If
	
	'月度開始日を取得
	Call csGetGetudo(cfSetDatetime, apintKessanDay, apintGatsudoFlg, apstrGatsudo)
	Call csGetGetudoDate(apstrGatsudo, apintKessanDay, apintGatsudoFlg, apstrKitenDay, apstrEndDay)
	
	Select Case Request("hidStep")
	Case 2
		'ステップ２：項目選択画面
		Call asMainLogic_ChoiceColumn()
		
		'パターンモードを指定
		apintPatternMode = 2
	Case 3
		'ステップ３：詳細設定画面
		Call asMainLogic_ConfigDetail()
		
		'パターンモードを指定
		apintPatternMode = 3
	Case 4
	    'ステップ４：定期出力設定
	    Call asMainLogic_ConfigOutput()
	    
		'パターンモードを指定
		apintPatternMode = 4
	Case 5
		'ステップ５：抽出条件設定
		Call asMainLogic_ConfigCondition()
		
		'パターンモードを指定
		apintPatternMode = 5
	Case Else
		'ステップ１：パターン選択画面（更新処理）
		Call asMainLogic_ChoicePattern()
		
		'パターンモードを指定
		apintPatternMode = 1
	End Select
	
End Sub

Sub asMainLogic_ChoicePattern()
'************************************************************************
'*	関数名			: Sub asMainLogic_ChoicePattern
'*	機能概要		: パターン選択画面用の処理(ステップ1)
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 14.12.3  新規作成 by 末永
'*					: Rev 15.8.7  出力項目選択レイヤ追加 by 末永
'************************************************************************
	
	Select Case CStr(Request("hidPatternShoriMode"))
	Case "1"
		'編集(Step5の更新ボタン押下)
		'各種データ登録
		If Not afInsertData Then	
			apstrMessage = MSG_ERR001
			Exit Sub
		End If
		'更新が終了しました。
		apstrMessage = MSG_INF003
	Case "2","4"
		'複写・新規登録(Step5の更新ボタン押下)
		'各種データ登録
		If Not afInsertData Then	
			apstrMessage = MSG_ERR001
			Exit Sub
		End If
		'登録が終了しました。
		apstrMessage = MSG_INF001
	Case "3"
		'削除
		objConn.BeginTrans
		'全てのマスタからパターン設定を削除
		If Not (afDeletePatternInfoData(Request("hidPatternCd"))) Then
			objConn.RollbackTrans
			apstrMessage = MSG_ERR001
			Exit Sub
		End If
		
		'L_在庫DL定期出力結果を削除
		If Not (afDeleteTeikiShutsuryokuHistory()) Then
			objConn.RollbackTrans
			apstrMessage = MSG_ERR001
			Exit Sub
		End If
		
		objConn.CommitTrans
		
		'削除が終了しました。
		apstrMessage = MSG_INF002
	Case "5"
		'DL使用一括更新処理
		Call asUpdateUseDLConfigALL()
	End Select


	'パターンリスト取得
	Call asGetPatternList(apPatternListTbl, apPatternListCnt)
	
End Sub

Sub asMainLogic_ChoiceColumn()
'************************************************************************
'*	関数名			: Sub asMainLogic_ChoiceColumn
'*	機能概要		: 項目選択画面用の処理(ステップ2)
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 14.12.3  新規作成 by 末永
'************************************************************************

	apPatternCd = Request("hidPatternCd")
	apstrSessionId = Request("hidSessionId")
	apstrCreateDate = Request("hidCreateDate")	
	
	'発注分類マスタから表示項目制御用の情報を取得
	If Not(afGetHacchuKihonMasterInfo()) Then
		Exit Sub
	End If
	
	If Request("hidBackFlg") = "1" Then
		'詳細設定画面にて戻る押下時

		'パターンワークリストの更新
		If Not(afUpdatePatternList()) Then
			Exit Sub
		End If				
		'パターン詳細ワークリストの更新
		If Not(afUpdateWorkPatternDetailList()) Then
			Exit Sub
		End If
	Else
		
	    'ワークテーブル事前削除
	    If Not(afDeletePatternInfoWorkData) Then
	        Exit Sub
	    End If
			    
	    'ワークテーブル登録
	    If Not(afInsertPatternInfoWorkData) Then
	        Exit Sub
	    End If
    	
	End If

    'パターン情報の取得
    If Not(afGetPatternInfoData(apPatternInfoTbl, apPatternInfoCnt,apViewName)) Then
	    Exit Sub
    End If
	
    '選択元項目リストの取得
    If Not(afGetColumnMotoList(apColumnMotoListTbl, apColumnMotoListCnt, apViewName)) Then
	    Exit Sub
    End If
	
	'パターン詳細ワークリストの取得
	If Not(afGetWorkPatternDetailList(apPatternDetailListTbl, apPatternDetailListCnt)) Then
		Exit Sub
	End If
	
End Sub

Sub asMainLogic_ConfigDetail()
'************************************************************************
'*	関数名			: Sub asMainLogic_ConfigDetail
'*	機能概要		: 詳細設定画面の処理(ステップ3)
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 14.12.3  新規作成 by 末永
'*					: Rev 15.8.7  出力項目選択レイヤ追加 by 末永
'************************************************************************
Dim apRequestDataMap

	apstrSessionId = Request("hidSessionId")
	apstrCreateDate = Request("hidCreateDate")
    Set apRequestDataMap = New RequestDataMap
    apstrDLFileName         = apRequestDataMap.GetStrNullToDefault("txtDLFileName", apRequestDataMap.GetStrNullToDefault("txtDefaultDLFileName", "tsf170"))
    apstrShokuzaiName       = apRequestDataMap.GetStrNullToDefault("txtShokuzaiName", "")
    apstrJishaKanriKoumoku  = apRequestDataMap.GetStrNullToDefault("strJishaKanriKoumoku", "")
    Set apRequestDataMap = Nothing
	
	
	'定期出力設定にて戻る押下時
	If Request("hidBackFlg") = 1 Then
	    If Trim(Session("wk_ComType")) = CON_TENPO Then
			'検索条件のワーク登録
			If Not afInsertWorkPatternSearchData Then
				Exit Sub
			End If		    
		Else
			'定期出力設定ワークリストの取得
			If Not(afGetWorkOutputConfigList(apOutputConfigListTbl,apOutputConfigListFlg)) Then
				Exit Sub
			End If
			'定期出力設定のワーク更新処理	    
			If Not(afUpdateWorkOutputConfigList()) Then
				Exit Sub
			End If
	    End If
	Else	
		'パターン詳細ワークリストの更新
		If Not(afUpdateWorkPatternDetailList()) Then
			Exit Sub
		End If	
	End If

	'ダウンロード画面から新規作成する場合、マスタからワークを作成
	If Request("hidDownloadMode") = "1" Then
	    If Not(afInsertPatternWork(Request("hidPatternCd"))) Then
		    Exit Sub
		End If	
		If Not(afInsertPatternInfoWorkData) Then
			Exit Sub
		End If
	End If
    'パターン情報の取得
    If Not(afGetPatternInfoData(apPatternInfoTbl, apPatternInfoCnt,apViewName)) Then
	    Exit Sub
    End If	
	'パターン詳細ワークリストの取得
	If Not(afGetWorkPatternDetailList(apPatternDetailListTbl, apPatternDetailListCnt)) Then
		Exit Sub
	End If
	'仕入実績変換区分リストの取得
	If Not(afGetConvertData(apConvertKbnListTbl, apConvertKbnListCnt)) Then
		Exit Sub
	End If

	'フォーマット形式リストの取得
	If Not(afGetFormatTextList(apFormatTextList2Tbl, apFormatTextList2Cnt, 2)) Then
		Exit Sub
	End If
	If Not(afGetFormatTextList(apFormatTextList4Tbl, apFormatTextList4Cnt, 4)) Then
		Exit Sub
	End If
	If Not(afGetFormatTextList(apFormatTextList5Tbl, apFormatTextList5Cnt, 5)) Then
		Exit Sub
	End If

    	
End Sub

Sub asMainLogic_ConfigOutput()
'************************************************************************
'*	関数名			: Sub asMainLogic_ConfigOutput
'*	機能概要		: 定期出力設定の処理(ステップ4)
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 14.12.3  新規作成 by 末永
'************************************************************************
Dim apRequestDataMap

	apstrSessionId = Request("hidSessionId")
	apstrCreateDate = Request("hidCreateDate")
    Set apRequestDataMap = New RequestDataMap
    apstrDLFileName         = apRequestDataMap.GetStrNullToDefault("txtDLFileName", apRequestDataMap.GetStrNullToDefault("txtDefaultDLFileName", "tsf170"))
    apstrShokuzaiName       = apRequestDataMap.GetStrNullToDefault("txtShokuzaiName", "")
    apstrJishaKanriKoumoku  = apRequestDataMap.GetStrNullToDefault("strJishaKanriKoumoku", "")
    Set apRequestDataMap = Nothing
	'抽出条件設定にて戻る押下時
	If Request("hidBackFlg") = 1 Then
		'検索条件のワーク登録
		If Not afInsertWorkPatternSearchData Then
			Exit Sub
		End If	
	Else
		'パターン詳細ワークリストの更新
		If Not(afUpdateWorkPatternDetailList()) Then
			Exit Sub
		End If
		'パターンワークリストの更新
		If Not(afUpdatePatternList()) Then
			Exit Sub
		End If		

	End If
	

	'定期出力設定ワークリストの取得
	If Not(afGetWorkOutputConfigList(apOutputConfigListTbl,apOutputConfigListFlg)) Then
	    Exit Sub
	End If
	
	'未検品一覧存在フラグの取得
    If Not(afExistMikenpinDisplayConfig(apMikenpinDisplayConfig)) Then
	    Exit Sub
    End If

	'M_外部ｻｰﾊﾞｰ連携マスタ登録フラグ取得
	If Not(afExistOutsideServer(apGaibuServerRenkeiFlg)) Then
		Exit Sub
	End If    
End Sub


Sub asMainLogic_ConfigCondition()
'************************************************************************
'*  関数名      : Sub asMainLogic_ConfigCondition
'*  機能概要    : 検索条件設定の処理(ステップ5)
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
'*              : Rev 16.6.15   No.16_007 ホンダ開発(#208) 検索条件追加対応 by 吉村
'************************************************************************
	apstrSessionId = Request("hidSessionId")
	apstrCreateDate = Request("hidCreateDate")
	
	If Request("hidResetFlg") <> "1" Then
		If Trim(Session("wk_ComType")) = CON_TENPO Then
			'パターン詳細ワークリストの更新
			If Not(afUpdateWorkPatternDetailList()) Then
				Exit Sub
			End If		
			'パターンワークリストの更新
			If Not(afUpdatePatternList()) Then
				Exit Sub
			End If		
			
		Else
			'定期出力設定ワークリストの取得
			If Not(afGetWorkOutputConfigList(apOutputConfigListTbl,apOutputConfigListFlg)) Then
				Exit Sub
			End If
			'定期出力設定のワーク更新処理	    
			If Not(afUpdateWorkOutputConfigList()) Then
				Exit Sub
			End If
		End If
	    
    End If
    
	'検索条件ワークリストの取得
	If Not(afGetWorkSearchConfigList(apSearchConfigListTbl,apSearchConfigListFlg)) Then
		Exit Sub
	End If

    '[ｿﾌﾒﾘ使用ﾌﾗｸﾞ]の取得
    If Not afGetUseSoftMerit(apblnUseSoftMerit) Then
        apintDefault_ErrCd = 99
        Exit Sub
    End If
    If apblnUseSoftMerit Then
        '提供時間リストの取得
        If Not afGetTeikyoTimeList(apTeikyoTimeDBResult) Then
            apintDefault_ErrCd = 99
            Exit Sub
        End If
    End If

    apblnShowUpdateBtn = True
End Sub

Function afInsertData()
'************************************************************************
'*	関数名			: Function asMainLogic_ConfigCondition
'*	機能概要		: 編集、複写、新規登録時のデータ登録処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 14.12.3  新規作成 by 末永
'************************************************************************
Dim apRequestDataMap
	
	afInsertData = False

	apstrSessionId = Session.SessionID
	apstrCreateDate = Request("hidCreateDate")
    Set apRequestDataMap = New RequestDataMap
    apstrDLFileName         = apRequestDataMap.GetStrNullToDefault("txtDLFileName", apRequestDataMap.GetStrNullToDefault("txtDefaultDLFileName", "tsf170"))
    apstrShokuzaiName       = apRequestDataMap.GetStrNullToDefault("txtShokuzaiName", "")
    apstrJishaKanriKoumoku  = apRequestDataMap.GetStrNullToDefault("strJishaKanriKoumoku", "")
    Set apRequestDataMap = Nothing
	
			
	Call csMonitorLog("pattern_vbs.asp", "afInsertData_START")
	
	'検索条件のワーク登録
	If Not afInsertWorkPatternSearchData Then
		Exit Function
	End If

	objConn.BeginTrans
	
	If Request("hidPatternShoriMode") = 1 Then
		'パターンCDの取得
		apPatternCd = Request("hidPatternCd")	
		'全てのマスタからパターン設定を削除
		If Not(afDeletePatternInfoData(apPatternCd)) Then
			objConn.RollbackTrans
			Exit Function
		End If	
	Else
		'パターンCDの取得
		If Not(afGetPatternCd(apPatternCd)) Then
			objConn.RollbackTrans
			Exit Function
		End If	
	End If	
	'仕入実績DLﾊﾟﾀｰﾝデータの登録
	If Not(afInsertPatternData(apPatternCd)) Then
		objConn.RollbackTrans
		Exit Function
	End If
	
	'仕入実績DL_未使用ﾊﾟﾀｰﾝの登録・削除
	If Not(afUpdateUseDownloadConfig(apPatternCd)) Then
		objConn.RollbackTrans
		Exit Function
	End If
	
	'仕入実績DLﾊﾟﾀｰﾝ詳細データの登録
	If Not(afInsertPatternDetailList(apPatternCd)) Then
		objConn.RollbackTrans
		Exit Function
	End If
	
	If Request("hidDLOutput") = "1" Then
		'パターン定期出力設定の登録
		If Not(afInsertPatternOutputConfig(apPatternCd)) Then
			objConn.RollbackTrans
			Exit Function			
		End If
	End If
	'検索条件のマスタ登録
	If Not afInsertPatternSearchData(apPatternCd) Then
		objConn.RollbackTrans
		Exit Function
	End If

	objConn.CommitTrans
	
	Call csMonitorLog("pattern_vbs.asp", "afInsertData_END")
	
	afInsertData = True
	
End Function

Function afGetPatternCd(ByRef rValue)
'************************************************************************
'*	関数名			: Function afGetPatternCd
'*	機能概要		: 新規パターンCDの取得処理
'*	引数			: ByRef rValue：：ﾊﾟﾀｰﾝCD(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.12.3  新規作成 by 末永
'************************************************************************
Dim xListTbl()
Dim xListCnt
Dim xIdx
Dim xStr
Dim xParameterList

	afGetPatternCd = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [ﾊﾟﾀｰﾝCD]"
	xStr = xStr & " FROM"
	xStr = xStr & " M_仕入実績DLﾊﾟﾀｰﾝ WITH(ROWLOCK)"
	xStr = xStr & " ORDER BY [ﾊﾟﾀｰﾝCD]"

	
	Select Case cfMkArraySearchData_Param(xStr, xParameterList, xListCnt, xListTbl, "afGetPatternCd(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		rValue = 1
	Case Else
		'SQL_SUCCESS
		rValue = 1
		For xIdx = 0 To UBound(xListTbl, 2)
			If CLng(rValue) < CLng(xListTbl(0, xIdx)) Then
				Exit For
			Else
				rValue = CLng(xListTbl(0, xIdx)) + 1
			End If
		Next
	End Select
	Set xParameterList = Nothing
	
	afGetPatternCd = True
	
End Function

Function afInsertPatternData(ByVal vPatternCd)
'************************************************************************
'*	関数名			: Function afInsertPatternData
'*	機能概要		: 仕入実績DLﾊﾟﾀｰﾝデータのマスタ登録処理
'*	引数			: ByVal vPatternCd：ﾊﾟﾀｰﾝCD(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			: ワークを元に追加
'*	更新履歴		: Rev 14.12.3  新規作成 by 末永
'*                  : Rev 20.8.19  No.130 仕入実績ダウンロード検索条件への「使用日」項目追加（s-1058） by 吉村み
'************************************************************************
Dim xParameterList
Dim xRcdCount
Dim xIdx
	
	afInsertPatternData = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xStr = "INSERT INTO [M_仕入実績DLﾊﾟﾀｰﾝ]"
	xStr = xStr & "([ﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[ﾊﾟﾀｰﾝ名称]"
	xStr = xStr & ",[機能区分]"
	xStr = xStr & ",[企業CD]"
	xStr = xStr & ",[店舗CD]"
	xStr = xStr & ",[特定ﾕｰｻﾞID]"
	xStr = xStr & ",[出力形式]"
	xStr = xStr & ",[圧縮形式]"
	xStr = xStr & ",[ﾍｯﾀﾞ出力有無]"
	xStr = xStr & ",[表示順]"
	xStr = xStr & ",[DL対象]"
	xStr = xStr & ",[DLﾌｧｲﾙ名]"
	xStr = xStr & ",[対象Viewﾃｰﾌﾞﾙ名]"
	xStr = xStr & ",[対象期間項目名]"
	xStr = xStr & ",[説明]"
	xStr = xStr & ",[画面表示ﾌﾗｸﾞ]"
	xStr = xStr & ",[ﾍｯﾀﾞﾃﾞｰﾀ有無区分]"
    xStr = xStr & ",[使用日表示ﾌﾗｸﾞ]"
    xStr = xStr & ",[ソフメリ項目有無]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付])"
	xStr = xStr & " SELECT "
	xStr = xStr & " ?"
	xStr = xStr & ",[ﾊﾟﾀｰﾝ名称]"
	xStr = xStr & ",[機能区分]"
	xStr = xStr & ",[企業CD]"
	xStr = xStr & ",[店舗CD]"
	xStr = xStr & ",[特定ﾕｰｻﾞID]"
	xStr = xStr & ",[出力形式]"
	xStr = xStr & ",[圧縮形式]"
	xStr = xStr & ",[ﾍｯﾀﾞ出力有無]"
	xStr = xStr & ",[表示順]"
	xStr = xStr & ",[DL対象]"
	xStr = xStr & ",[DLﾌｧｲﾙ名]"
	xStr = xStr & ",[対象Viewﾃｰﾌﾞﾙ名]"
	xStr = xStr & ",[対象期間項目名]"
	xStr = xStr & ",[説明]"
	xStr = xStr & ",[画面表示ﾌﾗｸﾞ]"
	xStr = xStr & ",[ﾍｯﾀﾞﾃﾞｰﾀ有無区分]"
    xStr = xStr & ",[使用日表示ﾌﾗｸﾞ]"
    xStr = xStr & ",[ソフメリ項目有無]"
	xStr = xStr & ",?"
	xStr = xStr & ",?"
	xStr = xStr & " FROM WS_仕入実績DLﾊﾟﾀｰﾝ "
	xStr = xStr & " WHERE [SESSIONID] = ?"
	xStr = xStr & " AND	[作成日時] = ?"
	xStr = xStr & " AND	[サーバー名] = ?"
	Call xParameterList.AddNumeric(vPatternCd,5,0)				'パターンCD
	Call xParameterList.AddVarchar(apstrLogonUserId,8)			'ﾕｰｻﾞID
	Call xParameterList.AddVarchar(cfSetDatetime(),19)			'更新日付
	Call xParameterList.AddVarchar(Session.SessionID,20)		'SESSIONID
	Call xParameterList.AddVarchar(Request("hidCreateDate"),19)	'作成日時
	Call xParameterList.AddVarchar(cfGetServerName(),20)		'サーバー名		
	
	'INSERT実行
    If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertPatternData(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apstrMessage = MSG_ERR001	    
	    Set xParameterList = Nothing
	    Exit Function
    End If
    Set xParameterList = Nothing  
	
	afInsertPatternData = True
	
End Function



Function afInsertPatternOutputConfig(ByVal vPatternCd)
'************************************************************************
'*	関数名			: Function afInsertPatternDetailList
'*	機能概要		: 仕入実績DLﾊﾟﾀｰﾝ定期出力設定データのマスタ登録処理
'*	引数			: ByVal vPatternCd：ﾊﾟﾀｰﾝCD(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			: ワークを元に追加
'*	更新履歴		: Rev 14.12.3  新規作成 by 末永
'************************************************************************
Dim xParameterList
Dim xRcdCount
Dim xIdx
	
	afInsertPatternOutputConfig = False

	Set xParameterList = New ParameterList
	'SQL文
	xStr = "INSERT INTO [M_仕入実績DLﾊﾟﾀｰﾝ定期出力設定]"
	xStr = xStr & "([ﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[出力間隔区分]"
	xStr = xStr & ",[毎月出力日]"
	xStr = xStr & ",[毎週出力曜日]"
	xStr = xStr & ",[出力時間]"
	xStr = xStr & ",[出力対象開始日]"
	xStr = xStr & ",[ファイル出力先フォルダパス]"
	xStr = xStr & ",[抽出区分]"
	xStr = xStr & ",[空ファイル作成ﾌﾗｸﾞ]"
	xStr = xStr & ",[ファイル作成区分]"
	xStr = xStr & ",[ファイル作成店舗ﾌﾗｸﾞ]"
	xStr = xStr & ",[未検品一覧表示ﾌﾗｸﾞ]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付])"
	xStr = xStr & " SELECT "
	xStr = xStr & " ?"
	xStr = xStr & ",[出力間隔区分]"
	xStr = xStr & ",[毎月出力日]"
	xStr = xStr & ",[毎週出力曜日]"
	xStr = xStr & ",[出力時間]"
	xStr = xStr & ",[出力対象開始日]"
	xStr = xStr & ",[ファイル出力先フォルダパス]"
	xStr = xStr & ",[抽出区分]"
	xStr = xStr & ",[空ファイル作成ﾌﾗｸﾞ]"
	xStr = xStr & ",[ファイル作成区分]"
	xStr = xStr & ",[ファイル作成店舗ﾌﾗｸﾞ]"
	xStr = xStr & ",[未検品一覧表示ﾌﾗｸﾞ]"
	xStr = xStr & ",?"
	xStr = xStr & ",?"
	xStr = xStr & " FROM"
	xStr = xStr & " [WS_仕入実績DLﾊﾟﾀｰﾝ定期出力設定]"
	xStr = xStr & " WHERE [SESSIONID] = ?"
	xStr = xStr & " AND [作成日時] = ?"
	xStr = xStr & " AND	[サーバー名] = ?"
	Call xParameterList.AddNumeric(vPatternCd,5,0)				'パターンCD
	Call xParameterList.AddVarchar(apstrLogonUserId,8)			'ﾕｰｻﾞID
	Call xParameterList.AddVarchar(cfSetDatetime(),19)			'更新日付	
	Call xParameterList.AddVarchar(Session.SessionID,20)		'SESSIONID
	Call xParameterList.AddVarchar(Request("hidCreateDate"),19)	'作成日時
	Call xParameterList.AddVarchar(cfGetServerName(),20)		'サーバー名		
	'INSERT実行
    If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertPatternOutputConfig(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apstrMessage = MSG_ERR001
		Set xParameterList = Nothing
		Exit Function
    End If
    Set xParameterList = Nothing  
    
    afInsertPatternOutputConfig = True
    
End Function

Sub asGetPatternList(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Sub asGetPatternList
'*	機能概要		: パターンリストの取得処理
'*	引数			: ByRef rListTbl：リストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.12.3  新規作成 by 末永
'*                  : Rev 15.12.10  ﾊﾟﾀｰﾝ設定・出力項目レイアウト修正 by 末永
'************************************************************************

	Dim xParameterList

	Set xParameterList = New ParameterList	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " TBL_MAIN.ﾕｰｻﾞID"
	xStr = xStr & ",TBL_MAIN.ﾊﾟﾀｰﾝCD"
	xStr = xStr & ",TBL_MAIN.ﾊﾟﾀｰﾝ名称"
    xStr = xStr & ",TBL_MAIN.説明"
    xStr = xStr & ",TBL_MAIN.企業CD"
    xStr = xStr & ",TBL_MAIN.店舗CD"
    xStr = xStr & ",CASE  TBL_MAIN.ﾍｯﾀﾞﾃﾞｰﾀ有無区分"
	xStr = xStr & " WHEN 0 THEN '明細のみ'"
	xStr = xStr & " WHEN 1 THEN '伝票ヘッダ＋明細<br>※項目名は出力されません'"
	xStr = xStr & " WHEN 3 THEN 'ファイルヘッダ＋伝票ヘッダ＋明細＋ファイルフッタ<br>※項目名は出力されません'"
	xStr = xStr & " END AS 出力形式"
	xStr = xStr & ",ISNULL(TBL_SUB.ﾊﾟﾀｰﾝCD,0)"
	xStr = xStr & ",CASE WHEN (TBL_MAIN.企業CD = 0 AND TBL_MAIN.ﾍｯﾀﾞﾃﾞｰﾀ有無区分 <> 0) "
	xStr = xStr & " THEN 1"
	xStr = xStr & " ELSE 0 END AS 参照用ﾊﾟﾀｰﾝ"
    xStr = xStr & ",TBL_MAIN.ﾍｯﾀﾞﾃﾞｰﾀ有無区分"
	xStr = xStr & " FROM"
	xStr = xStr & " M_仕入実績DLﾊﾟﾀｰﾝ TBL_MAIN WITH(NOLOCK)"    
	xStr = xStr & " LEFT JOIN M_仕入実績DL_未使用ﾊﾟﾀｰﾝ TBL_SUB WITH(NOLOCK)"
	xStr = xStr & " ON TBL_MAIN.ﾊﾟﾀｰﾝCD = TBL_SUB.ﾊﾟﾀｰﾝCD"
	xStr = xStr & " AND TBL_SUB.企業CD = ?"
	xStr = xStr & " AND TBL_SUB.店舗CD = ?"
	xStr = xStr & " AND TBL_SUB.利用ﾕｰｻﾞID = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)   '企業CD
    Call xParameterList.AddNumeric(aplngLogonTenpoCd,4,0)   '店舗CD
    Call xParameterList.AddVarChar(apstrLogonUserId,8)      '特定ﾕｰｻﾞID
	xStr = xStr & " WHERE  TBL_MAIN.企業CD IN(0,?)"
	xStr = xStr & " AND  TBL_MAIN.店舗CD IN(0,?)"
	xStr = xStr & " AND  TBL_MAIN.特定ﾕｰｻﾞID IN('',?)"
	xStr = xStr & " AND  TBL_MAIN.機能区分 IN (9,?)"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)   '企業CD
    Call xParameterList.AddNumeric(aplngLogonTenpoCd,4,0)   '店舗CD
    Call xParameterList.AddVarChar(apstrLogonUserId,8)      '特定ﾕｰｻﾞID
    Call xParameterList.AddNumeric(Right(Session("PROCID"),1),1,0)  '機能区分
	xStr = xStr & " AND  TBL_MAIN.画面表示ﾌﾗｸﾞ = 1"
	If Trim(Session("wk_ComType")) = CON_TENPO Or apintFcMode = G_CON_FC_MODE_SEE Then
		'ジー機能、店舗ユーザの場合は本部単価項目を含むパターンを除外
		xStr = xStr & " AND ( TBL_MAIN.企業CD = 0"
		xStr = xStr & "		  OR NOT EXISTS("
		xStr = xStr & "			SELECT TBL_MAIN.ﾊﾟﾀｰﾝCD FROM M_仕入実績DLﾊﾟﾀｰﾝ詳細"
		xStr = xStr & "			WHERE TBL_MAIN.ﾊﾟﾀｰﾝCD = M_仕入実績DLﾊﾟﾀｰﾝ詳細.ﾊﾟﾀｰﾝCD"
		xStr = xStr & "			AND 本部単価項目ﾌﾗｸﾞ = 1"
		xStr = xStr & "		  )"
		xStr = xStr & "     )"
	End If
	xStr = xStr & " ORDER BY"
	xStr = xStr & " TBL_MAIN.企業CD DESC"
	xStr = xStr & ",CASE WHEN TBL_MAIN.企業CD = 0 THEN TBL_MAIN.表示順 ELSE 0 END ASC"
	xStr = xStr & ",TBL_MAIN.ﾊﾟﾀｰﾝ名称"
	xStr = xStr & ",TBL_MAIN.ﾊﾟﾀｰﾝCD"
	
	Select Case cfMkArraySearchData_Param(xStr, xParameterList, rListCnt, rListTbl, "asGetPatternList(pattern_vbs.asp)", Session("PROCID"), apblnConst_DebugMode)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		Set xParameterList = Nothing
		Exit Sub
	Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
	Case Else
		'SQL_SUCCESS
	End Select
	Set xParameterList = Nothing
	
End Sub



Function afInsertPatternInfoWorkData()
'************************************************************************
'*  関数名      : Function afInsertPatternInfoWorkData
'*  機能概要    : パターン情報のワークテーブル登録処理(マスタから)
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
'*              : Rev 15.4.15  本部単価,納品先,自社管理項目ﾌﾗｸﾞ追加 by 末永
'*              : Rev 16.6.15   No.16_007 ホンダ開発(#208) 検索条件追加対応 by 吉村
'************************************************************************
    Dim xParameterList
    Dim xRcdCount

    afInsertPatternInfoWorkData = False
    
    Set xParameterList = New ParameterList
    
    If Request("hidPatternShoriMode") = 4 Then
        xStr = " SELECT [ﾊﾟﾀｰﾝCD]"
        xStr = xStr & " FROM [M_仕入実績DLﾊﾟﾀｰﾝ] WITH(NOLOCK)"
        xStr = xStr & "   WHERE 企業CD = 0"
        
	    Select Case cfGetSearchData_Param(xStr, xParameterList, apPatternCd, "asGetPatternList(pattern_vbs.asp)", Session("PROCID"), apblnConst_DebugMode)
	    Case SQL_NG
		    apstrMessage = MSG_ERR001
		    Set xParameterList = Nothing
		    Exit Function
	    Case SQL_DATA_NONE
	        apPatternCd = 0
	    Case Else
		    'SQL_SUCCESS
	    End Select
    	
	    xParameterList.Clear()
    Else
        apPatternCd = Request("hidPatternCd")
    End If    
	If Request("hidDownloadMode") <> "1" Then
		'WS_仕入実績DLﾊﾟﾀｰﾝ登録
		If Not afInsertPatternWork(apPatternCd) Then
			apstrMessage = MSG_ERR001
			Exit Function
		End If
    
		'WS_仕入実績DLﾊﾟﾀｰﾝ詳細登録
		xStr = "INSERT INTO [WS_仕入実績DLﾊﾟﾀｰﾝ詳細]"
		xStr = xStr & "([SESSIONID]"
		xStr = xStr & ",[作成日時]"
		xStr = xStr & ",[サーバー名]"
		xStr = xStr & ",[項目CD]"
		xStr = xStr & ",[wk項目順]"
		xStr = xStr & ",[ﾍｯﾀﾞ項目名]"
		xStr = xStr & ",[対象View項目名]"
		xStr = xStr & ",[項目型]"
		xStr = xStr & ",[ｼｽﾃﾑ項目型]" 	
		xStr = xStr & ",[固定出力区分]"
		xStr = xStr & ",[固定出力内容]"
		xStr = xStr & ",[出力桁数]"
		xStr = xStr & ",[出力小数点桁数]"
		xStr = xStr & ",[出力ﾌｫｰﾏｯﾄ]"
		xStr = xStr & ",[集計対象]"
		xStr = xStr & ",[変換区分]"
		xStr = xStr & ",[端数処理表示ﾌﾗｸﾞ]"
		xStr = xStr & ",[端数処理桁数]"
		xStr = xStr & ",[端数処理区分]"
		xStr = xStr & ",[本部単価項目ﾌﾗｸﾞ]"
		xStr = xStr & ",[自社管理項目ﾌﾗｸﾞ]"
		xStr = xStr & ",[納品先項目ﾌﾗｸﾞ]"
		xStr = xStr & ",[ﾍｯﾀﾞﾃﾞｰﾀ区分]"
		xStr = xStr & ")"

		xStr = xStr & "SELECT"
 		xStr = xStr & " ?"
		xStr = xStr & ",?"
		xStr = xStr & ",?"
		xStr = xStr & ",[項目CD]"
		xStr = xStr & ",RANK() OVER (PARTITION BY [ﾍｯﾀﾞﾃﾞｰﾀ区分] ORDER BY [ﾍｯﾀﾞﾃﾞｰﾀ区分] DESC,[項目CD]) 項目順"
		xStr = xStr & ",[ﾍｯﾀﾞ項目名]"
		xStr = xStr & ",[対象View項目名]"
		xStr = xStr & ",[M_仕入実績DLﾊﾟﾀｰﾝ詳細].[項目型]"
		xStr = xStr & ",(CASE sys.columns.system_type_id WHEN 56 THEN 0 WHEN 60 THEN 0 WHEN 106 THEN 0 WHEN 108 THEN 0 ELSE 1 END) AS ｼｽﾃﾑ項目型"	
		xStr = xStr & ",[固定出力区分]"
		xStr = xStr & ",[固定出力内容]"
		xStr = xStr & ",[出力桁数]"
		xStr = xStr & ",[出力小数点桁数]"
		xStr = xStr & ",[出力ﾌｫｰﾏｯﾄ]"
		xStr = xStr & ",[集計対象ﾌﾗｸﾞ]"
		xStr = xStr & ",[変換区分]"
		xStr = xStr & ",[端数処理表示ﾌﾗｸﾞ]"
		xStr = xStr & ",[端数処理桁数]"
		xStr = xStr & ",[端数処理区分]"
		xStr = xStr & ",[本部単価項目ﾌﾗｸﾞ]"
		xStr = xStr & ",[自社管理項目ﾌﾗｸﾞ]"
		xStr = xStr & ",[納品先項目ﾌﾗｸﾞ]"	
		xStr = xStr & ",[ﾍｯﾀﾞﾃﾞｰﾀ区分]"
		xStr = xStr & " FROM [M_仕入実績DLﾊﾟﾀｰﾝ詳細] WITH(NOLOCK)"
		xStr = xStr & " LEFT JOIN [M_仕入実績DLﾊﾟﾀｰﾝ]"
		xStr = xStr & " ON [M_仕入実績DLﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝCD] = [M_仕入実績DLﾊﾟﾀｰﾝ詳細].[ﾊﾟﾀｰﾝCD]"
		xStr = xStr & " LEFT JOIN sys.objects"
		xStr = xStr & " ON sys.objects.name = [M_仕入実績DLﾊﾟﾀｰﾝ].[対象Viewﾃｰﾌﾞﾙ名]"
		xStr = xStr & " LEFT JOIN sys.columns"
		xStr = xStr & " ON sys.columns.object_id = sys.objects.object_id"
		xStr = xStr & " AND sys.columns.name = [M_仕入実績DLﾊﾟﾀｰﾝ詳細].[対象View項目名]"	
		xStr = xStr & " LEFT JOIN [M_DL項目設定]"
		xStr = xStr & " ON [M_DL項目設定].[ﾃｰﾌﾞﾙ名] = [M_仕入実績DLﾊﾟﾀｰﾝ].[対象Viewﾃｰﾌﾞﾙ名]"
		xStr = xStr & " AND [M_DL項目設定].[項目名] = [M_仕入実績DLﾊﾟﾀｰﾝ詳細].[対象View項目名]"
		xStr = xStr & " WHERE [M_仕入実績DLﾊﾟﾀｰﾝ詳細].[ﾊﾟﾀｰﾝCD] = ?"    
		Call xParameterList.AddVarchar(Session.SessionID,20)			'SESSIONID	
		Call xParameterList.AddVarchar(Request("hidCreateDate"),19)		'作成日時
		Call xParameterList.AddVarchar(cfGetServerName(),20)			'サーバー名	
		Call xParameterList.AddNumeric(apPatternCd,5,0)					'ﾊﾟﾀｰﾝCD
		If Trim(Session("wk_ComType")) = CON_TENPO Or apintFcMode = G_CON_FC_MODE_SEE Then
			xStr = xStr & " AND [M_仕入実績DLﾊﾟﾀｰﾝ詳細].[本部単価項目ﾌﾗｸﾞ] = 0"   
		End If
		If apShokuzaiFormatShiyouFlg = 0 Then
			xStr = xStr & " AND ([M_仕入実績DLﾊﾟﾀｰﾝ].[企業CD] <> 0"
			xStr = xStr & "      OR [M_仕入実績DLﾊﾟﾀｰﾝ詳細].[自社管理項目ﾌﾗｸﾞ] = 0)"
		End If
		If apNouhinsakiShiyouFlg = 0 Then
			xStr = xStr & " AND ([M_仕入実績DLﾊﾟﾀｰﾝ].[企業CD] <> 0"
			xStr = xStr & "      OR [M_仕入実績DLﾊﾟﾀｰﾝ詳細].[納品先項目ﾌﾗｸﾞ] = 0)"
		End If
		'INSERT実行
		If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertPatternInfoWorkData(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			apstrMessage = MSG_ERR001
			Set xParameterList = Nothing
			Exit Function
		End If
    
		xParameterList.Clear()
	End If
    
    If Request("hidPatternShoriMode") = "1" Or Request("hidPatternShoriMode") = "2" Then
		'編集、複写押下時
		'WS_仕入実績DLﾊﾟﾀｰﾝ定期出力設定登録
		xStr = " INSERT INTO [WS_仕入実績DLﾊﾟﾀｰﾝ定期出力設定]"
		xStr = xStr & "([SESSIONID]"
		xStr = xStr & ",[作成日時]"
		xStr = xStr & ",[サーバー名]"
		xStr = xStr & ",[出力間隔区分]"
		xStr = xStr & ",[毎月出力日]"
		xStr = xStr & ",[毎週出力曜日]"
		xStr = xStr & ",[出力時間]"
		xStr = xStr & ",[出力対象開始日]"
		xStr = xStr & ",[ファイル出力先フォルダパス]"
		xStr = xStr & ",[抽出区分]"
		xStr = xStr & ",[空ファイル作成ﾌﾗｸﾞ]"		
		xStr = xStr & ",[ファイル作成区分]"
		xStr = xStr & ",[ファイル作成店舗ﾌﾗｸﾞ]"
		xStr = xStr & ",[未検品一覧表示ﾌﾗｸﾞ]"
		xStr = xStr & ")"
		xStr = xStr & " SELECT "
 		xStr = xStr & " ?"
		xStr = xStr & ",?"
		xStr = xStr & ",?"
		xStr = xStr & ",[出力間隔区分]"	
		xStr = xStr & ",[毎月出力日]"
		xStr = xStr & ",[毎週出力曜日]"
		xStr = xStr & ",[出力時間]"
		xStr = xStr & ",[出力対象開始日]"
		xStr = xStr & ",[ファイル出力先フォルダパス]"
		xStr = xStr & ",[抽出区分]"
		xStr = xStr & ",[空ファイル作成ﾌﾗｸﾞ]"
		xStr = xStr & ",[ファイル作成区分]"
		xStr = xStr & ",[ファイル作成店舗ﾌﾗｸﾞ]"
		xStr = xStr & ",[未検品一覧表示ﾌﾗｸﾞ]"
		xStr = xStr & " FROM [M_仕入実績DLﾊﾟﾀｰﾝ定期出力設定] WITH(NOLOCK)"
		xStr = xStr & " WHERE "
		xStr = xStr & " ﾊﾟﾀｰﾝCD = ?"
		Call xParameterList.AddVarchar(Session.SessionID,20)			'SESSIONID	
		Call xParameterList.AddVarchar(Request("hidCreateDate"),19)		'作成日時
		Call xParameterList.AddVarchar(cfGetServerName(),20)			'サーバー名			
		Call xParameterList.AddNumeric(apPatternCd,5,0)					'ﾊﾟﾀｰﾝCD
		'INSERT実行
		If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertPatternInfoWorkData(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			apstrMessage = MSG_ERR001
			Set xParameterList = Nothing
			Exit Function
		End If

		xParameterList.Clear()
		If Request("hidDownloadMode") <> "1" Then	
			'パターン検索条件設定
			'WS_仕入実績DL_検索条件登録
			xStr = " INSERT INTO [WS_仕入実績DL_検索条件]"
			xStr = xStr & "([SESSIONID]"
			xStr = xStr & ",[作成日時]"
			xStr = xStr & ",[サーバー名]"
			xStr = xStr & ",[ﾊﾟﾀｰﾝCD]"		
			xStr = xStr & ",[検索実行ﾕｰｻﾞ企業CD]"
			xStr = xStr & ",[機能区分]"
			xStr = xStr & ",[DLﾌｧｲﾙ名]"
			xStr = xStr & ",[圧縮形式]"
			xStr = xStr & ",[対象企業CD]"
			xStr = xStr & ",[対象店舗CD]"
			xStr = xStr & ",[対象日付区分]"
			xStr = xStr & ",[対象期間区分]"
			xStr = xStr & ",[対象期間From]"
			xStr = xStr & ",[対象期間To]"
			xStr = xStr & ",[店舗条件反転フラグ]"
			xStr = xStr & ",[伝票区分]"
			xStr = xStr & ",[食材コード区分]"
			xStr = xStr & ",[食材コードFrom]"
			xStr = xStr & ",[食材コードTo]"
			xStr = xStr & ",[食材名称]"
			xStr = xStr & ",[自社管理項目]"
			xStr = xStr & ",[提供時間CD]"
			xStr = xStr & ",[検索実行ﾕｰｻﾞID])"
			xStr = xStr & " SELECT "
 			xStr = xStr & " ?"
			xStr = xStr & ",?"
			xStr = xStr & ",?"
			xStr = xStr & ",[ﾊﾟﾀｰﾝCD]"			
			xStr = xStr & ",0"
			xStr = xStr & ",0"
			xStr = xStr & ",''"
			xStr = xStr & ",3"
			xStr = xStr & ",[対象企業CD]"
			xStr = xStr & ",[対象店舗CD]"
			xStr = xStr & ",1"
			xStr = xStr & ",1"
			xStr = xStr & ",''"
			xStr = xStr & ",''"
			xStr = xStr & ",[店舗条件反転フラグ]"
			xStr = xStr & ",[伝票区分]"
			xStr = xStr & ",[食材コード区分]"
			xStr = xStr & ",[食材コードFrom]"
			xStr = xStr & ",[食材コードTo]"
			xStr = xStr & ",[食材名称]"
			xStr = xStr & ",[自社管理項目]"
			xStr = xStr & ",[提供時間CD]"
			xStr = xStr & ",[ﾕｰｻﾞID]"		
			xStr = xStr & " FROM [M_仕入実績DL_検索条件] WITH(NOLOCK)"
			xStr = xStr & " WHERE "
			xStr = xStr & " ﾊﾟﾀｰﾝCD = ?"
			Call xParameterList.AddVarchar(Session.SessionID,20)			'SESSIONID	
			Call xParameterList.AddVarchar(Request("hidCreateDate"),19)		'作成日時
			Call xParameterList.AddVarchar(cfGetServerName(),20)			'サーバー名
			Call xParameterList.AddNumeric(apPatternCd,5,0)					'ﾊﾟﾀｰﾝCD
			'INSERT実行
			If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertPatternInfoWorkData(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
				apstrMessage = MSG_ERR001
				Set xParameterList = Nothing
				Exit Function
			End If

			xParameterList.Clear()		


			'WS_仕入実績DL_検索条件_選択科目登録
			xStr = " INSERT INTO [WS_仕入実績DL_検索条件_選択科目]"
			xStr = xStr & "([SESSIONID]"
			xStr = xStr & ",[作成日時]"
			xStr = xStr & ",[サーバー名]"
			xStr = xStr & ",[選択企業CD]"
			xStr = xStr & ",[選択科目CD])"
			xStr = xStr & " SELECT "
 			xStr = xStr & " ?"
			xStr = xStr & ",?"
			xStr = xStr & ",?"
			xStr = xStr & ",[選択企業CD]"
			xStr = xStr & ",[選択科目CD]"
			xStr = xStr & " FROM [M_仕入実績DL_検索条件_選択科目]"
			xStr = xStr & " WHERE "
			xStr = xStr & " ﾊﾟﾀｰﾝCD = ?"
			Call xParameterList.AddVarchar(Session.SessionID,20)			'SESSIONID	
			Call xParameterList.AddVarchar(Request("hidCreateDate"),19)		'作成日時
			Call xParameterList.AddVarchar(cfGetServerName(),20)			'サーバー名			
			Call xParameterList.AddNumeric(apPatternCd,5,0)					'ﾊﾟﾀｰﾝCD
			'INSERT実行
			If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertPatternInfoWorkData(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
				apstrMessage = MSG_ERR001		
				Set xParameterList = Nothing
				Exit Function
			End If		

			xParameterList.Clear()
		
			'WS_仕入実績DL_検索条件_選択業態登録
			xStr = " INSERT INTO [WS_仕入実績DL_検索条件_選択業態]"
			xStr = xStr & "([SESSIONID]"
			xStr = xStr & ",[作成日時]"
			xStr = xStr & ",[サーバー名]"
			xStr = xStr & ",[選択企業CD]"
			xStr = xStr & ",[選択業態CD])"
			xStr = xStr & " SELECT "
 			xStr = xStr & " ?"
			xStr = xStr & ",?"
			xStr = xStr & ",?"
			xStr = xStr & ",[選択企業CD]"
			xStr = xStr & ",[選択業態CD]"
			xStr = xStr & " FROM [M_仕入実績DL_検索条件_選択業態]"
			xStr = xStr & " WHERE "
			xStr = xStr & " ﾊﾟﾀｰﾝCD = ?"
			Call xParameterList.AddVarchar(Session.SessionID,20)			'SESSIONID	
			Call xParameterList.AddVarchar(Request("hidCreateDate"),19)		'作成日時
			Call xParameterList.AddVarchar(cfGetServerName(),20)			'サーバー名	
			Call xParameterList.AddNumeric(apPatternCd,5,0)					'ﾊﾟﾀｰﾝCD
			'INSERT実行
			If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertPatternInfoWorkData(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
				apstrMessage = MSG_ERR001		
				Set xParameterList = Nothing
				Exit Function
			End If		

			xParameterList.Clear()

			'WS_仕入実績DL_検索条件_選択大分類登録
			xStr = " INSERT INTO [WS_仕入実績DL_検索条件_選択大分類]"
			xStr = xStr & "([SESSIONID]"
			xStr = xStr & ",[作成日時]"
			xStr = xStr & ",[サーバー名]"
			xStr = xStr & ",[選択企業CD]"
			xStr = xStr & ",[選択大分類CD])"
			xStr = xStr & " SELECT "
 			xStr = xStr & " ?"
			xStr = xStr & ",?"
			xStr = xStr & ",?"
			xStr = xStr & ",[選択企業CD]"
			xStr = xStr & ",[選択大分類CD]"
			xStr = xStr & " FROM [M_仕入実績DL_検索条件_選択大分類]"
			xStr = xStr & " WHERE "
			xStr = xStr & " ﾊﾟﾀｰﾝCD = ?"
			Call xParameterList.AddVarchar(Session.SessionID,20)			'SESSIONID	
			Call xParameterList.AddVarchar(Request("hidCreateDate"),19)		'作成日時
			Call xParameterList.AddVarchar(cfGetServerName(),20)			'サーバー名	
			Call xParameterList.AddNumeric(apPatternCd,5,0)					'ﾊﾟﾀｰﾝCD
			'INSERT実行
			If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertPatternInfoWorkData(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
				apstrMessage = MSG_ERR001		
				Set xParameterList = Nothing
				Exit Function
			End If		

			xParameterList.Clear()

			'WS_仕入実績DL_検索条件_選択地区登録
			xStr = " INSERT INTO [WS_仕入実績DL_検索条件_選択地区]"
			xStr = xStr & "([SESSIONID]"
			xStr = xStr & ",[作成日時]"
			xStr = xStr & ",[サーバー名]"
			xStr = xStr & ",[選択企業CD]"
			xStr = xStr & ",[選択地区CD])"
			xStr = xStr & " SELECT "
 			xStr = xStr & " ?"
			xStr = xStr & ",?"
			xStr = xStr & ",?"
			xStr = xStr & ",[選択企業CD]"
			xStr = xStr & ",[選択地区CD]"
			xStr = xStr & " FROM [M_仕入実績DL_検索条件_選択地区]"
			xStr = xStr & " WHERE "
			xStr = xStr & " ﾊﾟﾀｰﾝCD = ?"
			Call xParameterList.AddVarchar(Session.SessionID,20)			'SESSIONID	
			Call xParameterList.AddVarchar(Request("hidCreateDate"),19)		'作成日時
			Call xParameterList.AddVarchar(cfGetServerName(),20)			'サーバー名	
			Call xParameterList.AddNumeric(apPatternCd,5,0)					'ﾊﾟﾀｰﾝCD
			'INSERT実行
			If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertPatternInfoWorkData(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
				apstrMessage = MSG_ERR001		
				Set xParameterList = Nothing
				Exit Function
			End If		

			xParameterList.Clear()
		
			'WS_仕入実績DL_検索条件_選択中分類登録
			xStr = " INSERT INTO [WS_仕入実績DL_検索条件_選択中分類]"
			xStr = xStr & "([SESSIONID]"
			xStr = xStr & ",[作成日時]"
			xStr = xStr & ",[サーバー名]"
			xStr = xStr & ",[選択企業CD]"
			xStr = xStr & ",[選択大分類CD]"
			xStr = xStr & ",[選択中分類CD])"
			xStr = xStr & " SELECT "
 			xStr = xStr & " ?"
			xStr = xStr & ",?"
			xStr = xStr & ",?"		
			xStr = xStr & ",[選択企業CD]"
			xStr = xStr & ",[選択大分類CD]"
			xStr = xStr & ",[選択中分類CD]"
			xStr = xStr & " FROM [M_仕入実績DL_検索条件_選択中分類]"
			xStr = xStr & " WHERE "
			xStr = xStr & " ﾊﾟﾀｰﾝCD = ?"
			Call xParameterList.AddVarchar(Session.SessionID,20)			'SESSIONID	
			Call xParameterList.AddVarchar(Request("hidCreateDate"),19)		'作成日時
			Call xParameterList.AddVarchar(cfGetServerName(),20)			'サーバー名	
			Call xParameterList.AddNumeric(apPatternCd,5,0)					'ﾊﾟﾀｰﾝCD
			'INSERT実行
			If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertPatternInfoWorkData(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
				apstrMessage = MSG_ERR001		
				Set xParameterList = Nothing
				Exit Function
			End If		

			xParameterList.Clear()

			'WS_仕入実績DL_検索条件_選択店舗登録
			xStr = " INSERT INTO [WS_仕入実績DL_検索条件_選択店舗]"
			xStr = xStr & "([SESSIONID]"
			xStr = xStr & ",[作成日時]"
			xStr = xStr & ",[サーバー名]"	
			xStr = xStr & ",[選択企業CD]"
			xStr = xStr & ",[選択店舗CD])"
			xStr = xStr & " SELECT "
 			xStr = xStr & " ?"
			xStr = xStr & ",?"
			xStr = xStr & ",?"		
			xStr = xStr & ",[選択企業CD]"
			xStr = xStr & ",[選択店舗CD]"
			xStr = xStr & " FROM [M_仕入実績DL_検索条件_選択店舗]"
			xStr = xStr & " WHERE "
			xStr = xStr & " ﾊﾟﾀｰﾝCD = ?"
			Call xParameterList.AddVarchar(Session.SessionID,20)			'SESSIONID	
			Call xParameterList.AddVarchar(Request("hidCreateDate"),19)		'作成日時
			Call xParameterList.AddVarchar(cfGetServerName(),20)			'サーバー名	
			Call xParameterList.AddNumeric(apPatternCd,5,0)					'ﾊﾟﾀｰﾝCD
			'INSERT実行
			If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertPatternInfoWorkData(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
				apstrMessage = MSG_ERR001		
				Set xParameterList = Nothing
				Exit Function
			End If		

			xParameterList.Clear()
		
			'WS_仕入実績DL_検索条件_選択部門登録
			xStr = " INSERT INTO [WS_仕入実績DL_検索条件_選択部門]"
			xStr = xStr & "([SESSIONID]"
			xStr = xStr & ",[作成日時]"
			xStr = xStr & ",[サーバー名]"	
			xStr = xStr & ",[選択企業CD]"
			xStr = xStr & ",[選択店舗CD]"
			xStr = xStr & ",[選択部門CD])"
			xStr = xStr & " SELECT "
 			xStr = xStr & " ?"
			xStr = xStr & ",?"
			xStr = xStr & ",?"
			xStr = xStr & ",[選択企業CD]"
			xStr = xStr & ",[選択店舗CD]"
			xStr = xStr & ",[選択部門CD]"
			xStr = xStr & " FROM [M_仕入実績DL_検索条件_選択部門]"
			xStr = xStr & " WHERE "
			xStr = xStr & " ﾊﾟﾀｰﾝCD = ?"
			Call xParameterList.AddVarchar(Session.SessionID,20)			'SESSIONID	
			Call xParameterList.AddVarchar(Request("hidCreateDate"),19)		'作成日時
			Call xParameterList.AddVarchar(cfGetServerName(),20)			'サーバー名	
			Call xParameterList.AddNumeric(apPatternCd,5,0)					'ﾊﾟﾀｰﾝCD
			'INSERT実行
			If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertPatternInfoWorkData(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
				apstrMessage = MSG_ERR001		
				Set xParameterList = Nothing
				Exit Function
			End If		
		
			xParameterList.Clear()

			'WS_仕入実績DL_検索条件_選択仕入先登録
			xStr = " INSERT INTO [WS_仕入実績DL_検索条件_選択仕入先]"
			xStr = xStr & "([SESSIONID]"
			xStr = xStr & ",[作成日時]"
			xStr = xStr & ",[サーバー名]"
			xStr = xStr & ",[選択仕入先CD])"
			xStr = xStr & " SELECT "
 			xStr = xStr & " ?"
			xStr = xStr & ",?"
			xStr = xStr & ",?"
			xStr = xStr & ",[選択仕入先CD]"
			xStr = xStr & " FROM [M_仕入実績DL_検索条件_選択仕入先]"
			xStr = xStr & " WHERE "
			xStr = xStr & " ﾊﾟﾀｰﾝCD = ?"
			Call xParameterList.AddVarchar(Session.SessionID,20)			'SESSIONID	
			Call xParameterList.AddVarchar(Request("hidCreateDate"),19)		'作成日時
			Call xParameterList.AddVarchar(cfGetServerName(),20)			'サーバー名	
			Call xParameterList.AddNumeric(apPatternCd,5,0)					'ﾊﾟﾀｰﾝCD
			'INSERT実行
			If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertPatternInfoWorkData(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
				apstrMessage = MSG_ERR001		
				Set xParameterList = Nothing
				Exit Function
			End If		

			xParameterList.Clear()
		
			'WS_仕入実績DL_検索条件_入力コード
			xStr = " INSERT INTO [WS_仕入実績DL_検索条件_入力コード]"
			xStr = xStr & "([SESSIONID]"
			xStr = xStr & ",[作成日時]"
			xStr = xStr & ",[サーバー名]"		
			xStr = xStr & ",[入力コード])"
			xStr = xStr & " SELECT "
 			xStr = xStr & " ?"
			xStr = xStr & ",?"
			xStr = xStr & ",?"	
			xStr = xStr & ",[入力コード]"
			xStr = xStr & " FROM [M_仕入実績DL_検索条件_入力コード]"
			xStr = xStr & " WHERE "
			xStr = xStr & " ﾊﾟﾀｰﾝCD = ?"
			Call xParameterList.AddVarchar(Session.SessionID,20)			'SESSIONID	
			Call xParameterList.AddVarchar(Request("hidCreateDate"),19)		'作成日時
			Call xParameterList.AddVarchar(cfGetServerName(),20)			'サーバー名	
			Call xParameterList.AddNumeric(apPatternCd,5,0)					'ﾊﾟﾀｰﾝCD
			'INSERT実行
			If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertPatternInfoWorkData(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
				apstrMessage = MSG_ERR001		
				Set xParameterList = Nothing
				Exit Function
			End If				

			Set xParameterList = Nothing
		End If
	End If
	afInsertPatternInfoWorkData = True
End Function

Function afGetPatternInfoData(ByRef rListTbl(), ByRef rListCnt, ByRef rViewName)
'************************************************************************
'*	関数名			: Function afGetPatternInfoData
'*	機能概要		: パターン情報の取得処理
'*	引数			: ByRef rListTbl：パターン情報データ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*					: ByRef rViewName：対象Viewﾃｰﾌﾞﾙ名(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.12.3  新規作成 by 末永
'************************************************************************
	Dim xParameterList
	
	afGetPatternInfoData = False
	
    Set xParameterList = New ParameterList
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [ﾊﾟﾀｰﾝ名称]"
	xStr = xStr & ",[出力形式]"
	xStr = xStr & ",[圧縮形式]"	
	xStr = xStr & ",[ﾍｯﾀﾞ出力有無]"
	xStr = xStr & ",[DL対象]"
	xStr = xStr & ",[DLﾌｧｲﾙ名]"
	xStr = xStr & ",[対象Viewﾃｰﾌﾞﾙ名]"
	xStr = xStr & ",[説明]"
	xStr = xStr & ",[ﾍｯﾀﾞﾃﾞｰﾀ有無区分]"
	xStr = xStr & ",[DL使用設定ﾌﾗｸﾞ]"
	xStr = xStr & " FROM"
	xStr = xStr & " WS_仕入実績DLﾊﾟﾀｰﾝ"
	xStr = xStr & " WHERE [SESSIONID] = ?"
	xStr = xStr & " AND [作成日時] = ?"
	xStr = xStr & " AND	[サーバー名] = ?"
	Call xParameterList.AddVarchar(Session.SessionID,20)		'SESSIONID
	Call xParameterList.AddVarchar(Request("hidCreateDate"),19)	'作成日時
	Call xParameterList.AddVarchar(cfGetServerName(),20)		'サーバー名		

	Select Case cfMkArraySearchData_Param(xStr, xParameterList, rListCnt, rListTbl, "afGetPatternInfoData(pattern_vbs.asp)", Session("PROCID"), apblnConst_DebugMode)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
	Case Else
		'SQL_SUCCESS
		rViewName = rListTbl(6, 0)
	End Select	
	
	Set xParameterList = Nothing
	afGetPatternInfoData = True
	
End Function

Function afGetColumnMotoList(ByRef rListTbl(), ByRef rListCnt, ByVal vViewName)
'************************************************************************
'*  関数名      : Function afGetColumnMotoList
'*  機能概要    : 選択元項目リストの取得処理
'*  引数        : ByRef rListTbl：リストデータ(OUT)
'*              : ByRef rListCnt：検索結果レコード数(OUT)
'*              : ByVal vViewName：ビュー名(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.12.3 新規作成 by 末永
'*              : Rev 15.4.15  本部単価,納品先,自社管理項目ﾌﾗｸﾞ追加 by 末永
'*              : Rev 16.6.15   No.16_007 ホンダ開発(#208) ダウンロード実行履歴追加 by 吉村
'************************************************************************
	Dim xParameterList
	afGetColumnMotoList = False
	
	Set xParameterList = New ParameterList
	'SQL文
    xStr = ""
	xStr = xStr & "SELECT"
	xStr = xStr & " TMP.固定値区分"
	xStr = xStr & ",TMP.項目名"
	xStr = xStr & ",TMP.項目型"
	xStr = xStr & ",TMP.column_id"
	xStr = xStr & ",TMP.ﾌｫｰﾏｯﾄ対象"
	xStr = xStr & ",TMP.出力桁数"
	xStr = xStr & ",TMP.出力小数点桁数"
	xStr = xStr & ",TMP.端数処理表示ﾌﾗｸﾞ"
	xStr = xStr & ",TMP.項目区分"
	xStr = xStr & ",TMP.ソート用区分"
	xStr = xStr & ",TMP.本部単価項目ﾌﾗｸﾞ"
	xStr = xStr & ",TMP.自社管理項目ﾌﾗｸﾞ"
	xStr = xStr & ",TMP.納品先項目ﾌﾗｸﾞ"
	xStr = xStr & " FROM"
	xStr = xStr & " (SELECT"
	xStr = xStr & " 1 AS 固定値区分"
	xStr = xStr & ",'ファイルヘッダ' AS 項目名"
	xStr = xStr & ",1 AS 項目型"
	xStr = xStr & ",0 AS column_id"
	xStr = xStr & ",1 AS ﾌｫｰﾏｯﾄ対象"
	xStr = xStr & ",0 AS 出力桁数"
	xStr = xStr & ",0 AS 出力小数点桁数"
	xStr = xStr & ",0 AS 端数処理表示ﾌﾗｸﾞ"
	xStr = xStr & ",4 AS 項目区分"
	xStr = xStr & ",1 AS ソート用区分"
	xStr = xStr & ",0 AS 本部単価項目ﾌﾗｸﾞ"
	xStr = xStr & ",0 AS 自社管理項目ﾌﾗｸﾞ"
	xStr = xStr & ",0 AS 納品先項目ﾌﾗｸﾞ"
	xStr = xStr & " ) AS TMP"
	
	xStr = xStr & " UNION"
	xStr = xStr & " SELECT"
	xStr = xStr & " 1 AS 固定値区分"
	xStr = xStr & ",'ダミー項目' AS 項目名"
	xStr = xStr & ",1 AS 項目型"
	xStr = xStr & ",0 AS column_id"
	xStr = xStr & ",1 AS ﾌｫｰﾏｯﾄ対象"
	xStr = xStr & ",0 AS 出力桁数"
	xStr = xStr & ",0 AS 出力小数点桁数"
	xStr = xStr & ",0 AS 端数処理表示ﾌﾗｸﾞ"
	xStr = xStr & ",1 AS 項目区分"
	xStr = xStr & ",2 AS ソート用区分"	
	xStr = xStr & ",0 AS 本部単価項目ﾌﾗｸﾞ"
	xStr = xStr & ",0 AS 自社管理項目ﾌﾗｸﾞ"
	xStr = xStr & ",0 AS 納品先項目ﾌﾗｸﾞ"
	
	xStr = xStr & " UNION "
	xStr = xStr & "SELECT 0 AS 固定値区分"
	xStr = xStr & "     , sys.columns.name AS 項目名"
	xStr = xStr & "     , (CASE sys.columns.system_type_id WHEN 60 THEN 0 WHEN 108 THEN 0 ELSE 1 END) AS 項目型" '型情報詳細はsys.types参照
	xStr = xStr & "     , sys.columns.column_id"
	xStr = xStr & "     , CASE WHEN M_DL項目設定.項目型 = 2 THEN 1"
    xStr = xStr & "            WHEN M_DL項目設定.項目型 = 5 THEN 5"
    xStr = xStr & "            ELSE 0 END AS ﾌｫｰﾏｯﾄ対象"
	xStr = xStr & "     , IsNull(M_仕入実績DLﾊﾟﾀｰﾝ詳細.出力桁数        , MNT_仕入実績DLﾊﾟﾀｰﾝ詳細.出力桁数        ) AS 出力桁数"
	xStr = xStr & "     , IsNull(M_仕入実績DLﾊﾟﾀｰﾝ詳細.出力小数点桁数  , MNT_仕入実績DLﾊﾟﾀｰﾝ詳細.出力小数点桁数  ) AS 出力小数点桁数"
	xStr = xStr & "     , IsNull(M_仕入実績DLﾊﾟﾀｰﾝ詳細.端数処理表示ﾌﾗｸﾞ, MNT_仕入実績DLﾊﾟﾀｰﾝ詳細.端数処理表示ﾌﾗｸﾞ) AS 端数処理表示ﾌﾗｸﾞ"
	xStr = xStr & "     , 1 AS 項目区分"
	xStr = xStr & "     , 3 AS ソート用区分"
	xStr = xStr & "     , IsNull(M_仕入実績DLﾊﾟﾀｰﾝ詳細.本部単価項目ﾌﾗｸﾞ, MNT_仕入実績DLﾊﾟﾀｰﾝ詳細.本部単価項目ﾌﾗｸﾞ) AS 本部単価項目ﾌﾗｸﾞ"
	xStr = xStr & "     , IsNull(M_仕入実績DLﾊﾟﾀｰﾝ詳細.自社管理項目ﾌﾗｸﾞ, MNT_仕入実績DLﾊﾟﾀｰﾝ詳細.自社管理項目ﾌﾗｸﾞ) AS 自社管理項目ﾌﾗｸﾞ"
	xStr = xStr & "     , IsNull(M_仕入実績DLﾊﾟﾀｰﾝ詳細.納品先項目ﾌﾗｸﾞ  , MNT_仕入実績DLﾊﾟﾀｰﾝ詳細.納品先項目ﾌﾗｸﾞ  ) AS 納品先項目ﾌﾗｸﾞ"
	xStr = xStr & "  FROM sys.columns"
	xStr = xStr & "  LEFT JOIN"
    xStr = xStr & "       sys.objects"
	xStr = xStr & "    ON sys.objects.object_id = sys.columns.object_id"
	xStr = xStr & "  LEFT JOIN"
    xStr = xStr & "       MNT_仕入実績DLﾊﾟﾀｰﾝ詳細"
	xStr = xStr & "    ON MNT_仕入実績DLﾊﾟﾀｰﾝ詳細.ﾃｰﾌﾞﾙ名 = sys.objects.name"
	xStr = xStr & "   AND MNT_仕入実績DLﾊﾟﾀｰﾝ詳細.項目名 = sys.columns.name"
    xStr = xStr & "  LEFT JOIN"
    xStr = xStr & "       M_DL項目設定"
	xStr = xStr & "    ON M_DL項目設定.ﾃｰﾌﾞﾙ名 = sys.objects.name"
	xStr = xStr & "   AND M_DL項目設定.項目名 = sys.columns.name"
	xStr = xStr & "  LEFT JOIN"
    xStr = xStr & "       M_仕入実績DLﾊﾟﾀｰﾝ詳細"
	xStr = xStr & "    ON M_仕入実績DLﾊﾟﾀｰﾝ詳細.対象View項目名 = sys.columns.name"	
	xStr = xStr & "   AND M_仕入実績DLﾊﾟﾀｰﾝ詳細.ﾊﾟﾀｰﾝCD IN "
	xStr = xStr & "        (SELECT ﾊﾟﾀｰﾝCD"
    xStr = xStr & "           FROM M_仕入実績DLﾊﾟﾀｰﾝ WITH(NOLOCK)"
	xStr = xStr & "		     WHERE M_仕入実績DLﾊﾟﾀｰﾝ.対象Viewﾃｰﾌﾞﾙ名 = '" & vViewName & "'" 
	xStr = xStr & "		       AND M_仕入実績DLﾊﾟﾀｰﾝ.機能区分 = 9"
    If vViewName = "VS_仕入実績DL_全伝票" Then
	    '出力形式の異なる項目が複数表示されることを防ぐ
        If Trim(CStr(apPatternInfoTbl(1, 0))) = "3" Then
            'DAT形式のみ
            xStr = xStr & "		       AND M_仕入実績DLﾊﾟﾀｰﾝ.出力形式 = 3"
        Else
            'CSV形式のみ
            xStr = xStr & "		       AND M_仕入実績DLﾊﾟﾀｰﾝ.出力形式 = 1"
        End If
    End If
    xStr = xStr & "	       ) "
	xStr = xStr & " WHERE sys.objects.name = '" & vViewName & "ﾍｯﾀﾞ'"
	xStr = xStr & "   AND sys.columns.name <> 'SESSIONID'"
	xStr = xStr & "   AND sys.columns.name <> '作成日時'"
	xStr = xStr & "   AND sys.columns.name <> 'サーバー名'"
	xStr = xStr & "   AND sys.columns.name <> 'パターンCD'"
	xStr = xStr & "   AND sys.columns.name <> 'ﾕｰｻﾞID'"
    If Trim(Session("wk_ComType")) = CON_TENPO Or apintFcMode = G_CON_FC_MODE_SEE Then
		xStr = xStr & " AND IsNull([M_仕入実績DLﾊﾟﾀｰﾝ詳細].[本部単価項目ﾌﾗｸﾞ], MNT_仕入実績DLﾊﾟﾀｰﾝ詳細.本部単価項目ﾌﾗｸﾞ) = 0"
    End If
    If apShokuzaiFormatShiyouFlg = 0 Then
		xStr = xStr & " AND IsNull([M_仕入実績DLﾊﾟﾀｰﾝ詳細].[自社管理項目ﾌﾗｸﾞ], MNT_仕入実績DLﾊﾟﾀｰﾝ詳細.自社管理項目ﾌﾗｸﾞ) = 0"
    End If
    If apNouhinsakiShiyouFlg = 0 Then
		xStr = xStr & " AND IsNull([M_仕入実績DLﾊﾟﾀｰﾝ詳細].[納品先項目ﾌﾗｸﾞ], MNT_仕入実績DLﾊﾟﾀｰﾝ詳細.納品先項目ﾌﾗｸﾞ) = 0"
    End If	
	xStr = xStr & " UNION "
	xStr = xStr & "SELECT 1 AS 固定値区分"
	xStr = xStr & "     , 'ダミー項目' AS 項目名"
	xStr = xStr & "     , 1 AS 項目型"
	xStr = xStr & "     , 0 AS column_id"
	xStr = xStr & "     , 0 AS ﾌｫｰﾏｯﾄ対象"
	xStr = xStr & "     , 0 AS 出力桁数"
	xStr = xStr & "     , 0 AS 出力小数点桁数"
	xStr = xStr & "     , 0 AS 端数処理表示ﾌﾗｸﾞ"
	xStr = xStr & "     , 0 AS 項目区分"
	xStr = xStr & "     , 4 AS ソート用区分"
	xStr = xStr & "     , 0 AS 本部単価項目ﾌﾗｸﾞ"
	xStr = xStr & "     , 0 AS 自社管理項目ﾌﾗｸﾞ"
	xStr = xStr & "     , 0 AS 納品先項目ﾌﾗｸﾞ"
	xStr = xStr & " UNION "
	xStr = xStr & "SELECT 0 AS 固定値区分"
	xStr = xStr & "     , sys.columns.name AS 項目名"
	xStr = xStr & "     , (CASE sys.columns.system_type_id WHEN 60 THEN 0 WHEN 108 THEN 0 ELSE 1 END) AS 項目型" '型情報詳細はsys.types参照
	xStr = xStr & "     , sys.columns.column_id"
	xStr = xStr & "     , CASE WHEN M_DL項目設定.項目型 = 2 THEN 1"
    xStr = xStr & "            WHEN M_DL項目設定.項目型 = 5 THEN 5"
    xStr = xStr & "            ELSE 0 END AS ﾌｫｰﾏｯﾄ対象"
	xStr = xStr & "     , IsNull(M_仕入実績DLﾊﾟﾀｰﾝ詳細.出力桁数        , MNT_仕入実績DLﾊﾟﾀｰﾝ詳細.出力桁数        ) AS 出力桁数"
	xStr = xStr & "     , IsNull(M_仕入実績DLﾊﾟﾀｰﾝ詳細.出力小数点桁数  , MNT_仕入実績DLﾊﾟﾀｰﾝ詳細.出力小数点桁数  ) AS 出力小数点桁数"
	xStr = xStr & "     , IsNull(M_仕入実績DLﾊﾟﾀｰﾝ詳細.端数処理表示ﾌﾗｸﾞ, MNT_仕入実績DLﾊﾟﾀｰﾝ詳細.端数処理表示ﾌﾗｸﾞ) AS 端数処理表示ﾌﾗｸﾞ"
	xStr = xStr & "     , 0 AS 項目区分"
	xStr = xStr & "     , 5 AS ソート用区分"
    xStr = xStr & "     , IsNull(M_仕入実績DLﾊﾟﾀｰﾝ詳細.本部単価項目ﾌﾗｸﾞ, MNT_仕入実績DLﾊﾟﾀｰﾝ詳細.本部単価項目ﾌﾗｸﾞ) AS 本部単価項目ﾌﾗｸﾞ"
	xStr = xStr & "     , IsNull(M_仕入実績DLﾊﾟﾀｰﾝ詳細.自社管理項目ﾌﾗｸﾞ, MNT_仕入実績DLﾊﾟﾀｰﾝ詳細.自社管理項目ﾌﾗｸﾞ) AS 自社管理項目ﾌﾗｸﾞ"
	xStr = xStr & "     , IsNull(M_仕入実績DLﾊﾟﾀｰﾝ詳細.納品先項目ﾌﾗｸﾞ  , MNT_仕入実績DLﾊﾟﾀｰﾝ詳細.納品先項目ﾌﾗｸﾞ  ) AS 納品先項目ﾌﾗｸﾞ"
	xStr = xStr & "  FROM sys.columns"
	xStr = xStr & "  LEFT JOIN"
    xStr = xStr & "       sys.objects"
	xStr = xStr & "    ON sys.objects.object_id = sys.columns.object_id"
	xStr = xStr & "  LEFT JOIN"
    xStr = xStr & "       M_DL項目設定"
	xStr = xStr & "    ON M_DL項目設定.ﾃｰﾌﾞﾙ名 = sys.objects.name"
	xStr = xStr & "   AND M_DL項目設定.項目名 = sys.columns.name"
    xStr = xStr & "  LEFT JOIN"
    xStr = xStr & "       MNT_仕入実績DLﾊﾟﾀｰﾝ詳細"
	xStr = xStr & "    ON MNT_仕入実績DLﾊﾟﾀｰﾝ詳細.ﾃｰﾌﾞﾙ名 = sys.objects.name"
	xStr = xStr & "   AND MNT_仕入実績DLﾊﾟﾀｰﾝ詳細.項目名 = sys.columns.name"
	xStr = xStr & "  LEFT JOIN"
    xStr = xStr & "       M_仕入実績DLﾊﾟﾀｰﾝ詳細"
	xStr = xStr & "    ON M_仕入実績DLﾊﾟﾀｰﾝ詳細.対象View項目名 = sys.columns.name"	
	xStr = xStr & "   AND M_仕入実績DLﾊﾟﾀｰﾝ詳細.ﾊﾟﾀｰﾝCD IN "
	xStr = xStr & "        (SELECT ﾊﾟﾀｰﾝCD"
    xStr = xStr & "           FROM M_仕入実績DLﾊﾟﾀｰﾝ "
	xStr = xStr & "		     WHERE M_仕入実績DLﾊﾟﾀｰﾝ.対象Viewﾃｰﾌﾞﾙ名 = '" & vViewName & "'" 
	xStr = xStr & "		       AND M_仕入実績DLﾊﾟﾀｰﾝ.機能区分 = 9"
    If vViewName = "VS_仕入実績DL_全伝票" Then
	    '出力形式の異なる項目が複数表示されることを防ぐ
        If Trim(CStr(apPatternInfoTbl(1, 0))) = "3" Then
            'DAT形式のみ
            xStr = xStr & "		       AND M_仕入実績DLﾊﾟﾀｰﾝ.出力形式 = 3"
        Else
            'CSV形式のみ
            xStr = xStr & "		       AND M_仕入実績DLﾊﾟﾀｰﾝ.出力形式 = 1"
        End If
    End If
    xStr = xStr & "        )"
	xStr = xStr & " WHERE sys.objects.name = '" & vViewName & "'"
	xStr = xStr & "   AND sys.columns.name <> 'SESSIONID'"
	xStr = xStr & "   AND sys.columns.name <> '作成日時'"
	xStr = xStr & "   AND sys.columns.name <> 'サーバー名'"
	xStr = xStr & "   AND sys.columns.name <> 'パターンCD'"
	xStr = xStr & "   AND sys.columns.name <> 'ﾕｰｻﾞID'"
    If Trim(Session("wk_ComType")) = CON_TENPO Or apintFcMode = G_CON_FC_MODE_SEE Then
		xStr = xStr & " AND IsNull([M_仕入実績DLﾊﾟﾀｰﾝ詳細].[本部単価項目ﾌﾗｸﾞ], MNT_仕入実績DLﾊﾟﾀｰﾝ詳細.本部単価項目ﾌﾗｸﾞ) = 0"
    End If
    If apShokuzaiFormatShiyouFlg = 0 Then
		xStr = xStr & " AND IsNull([M_仕入実績DLﾊﾟﾀｰﾝ詳細].[自社管理項目ﾌﾗｸﾞ], MNT_仕入実績DLﾊﾟﾀｰﾝ詳細.自社管理項目ﾌﾗｸﾞ) = 0"
    End If
    If apNouhinsakiShiyouFlg = 0 Then
		xStr = xStr & " AND IsNull([M_仕入実績DLﾊﾟﾀｰﾝ詳細].[納品先項目ﾌﾗｸﾞ], MNT_仕入実績DLﾊﾟﾀｰﾝ詳細.納品先項目ﾌﾗｸﾞ) = 0"
    End If
    	
	xStr = xStr & " UNION"
	xStr = xStr & " SELECT"
	xStr = xStr & " 1 AS 固定値区分"
	xStr = xStr & ",'ファイルフッタ' AS 項目名"
	xStr = xStr & ",1 AS 項目型"
	xStr = xStr & ",0 AS column_id"
	xStr = xStr & ",0 AS ﾌｫｰﾏｯﾄ対象"
	xStr = xStr & ",0 AS 出力桁数"
	xStr = xStr & ",0 AS 出力小数点桁数"
	xStr = xStr & ",0 AS 端数処理表示ﾌﾗｸﾞ"
	xStr = xStr & ",-4 AS 項目区分"
	xStr = xStr & ",6 AS ソート用区分"	
	xStr = xStr & ",0 AS 本部単価項目ﾌﾗｸﾞ"
	xStr = xStr & ",0 AS 自社管理項目ﾌﾗｸﾞ"
	xStr = xStr & ",0 AS 納品先項目ﾌﾗｸﾞ"	
		
	xStr = xStr & " ORDER BY ソート用区分, column_id"
	
	Select Case cfMkArraySearchData_Param(xStr, xParameterList, rListCnt, rListTbl, "afGetColumnMotoList(pattern_vbs.asp)", Session("PROCID"), true)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		Set xParameterList = Nothing	
		Exit Function
	Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
	Case Else
		'SQL_SUCCESS
	End Select	    
	Set xParameterList = Nothing	
	
	afGetColumnMotoList = True
	
End Function


Function afGetWorkPatternDetailList(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetWorkPatternDetailList
'*	機能概要		: パターン詳細ワークリストの取得処理
'*	引数			: ByRef rListTbl：リストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.12.3  新規作成 by 末永
'************************************************************************
	Dim xParameterList
	
	afGetWorkPatternDetailList = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [項目CD]"
	xStr = xStr & ",[wk項目順]"
	xStr = xStr & ",[ﾍｯﾀﾞ項目名]"
	xStr = xStr & ",[対象View項目名]"
	xStr = xStr & ",[項目型]"
	xStr = xStr & ",[ｼｽﾃﾑ項目型]"
	xStr = xStr & ",[固定出力区分]"
	xStr = xStr & ",[固定出力内容]"
	xStr = xStr & ",[出力桁数]"
	xStr = xStr & ",[出力小数点桁数]"
	xStr = xStr & ",[出力ﾌｫｰﾏｯﾄ]"
	xStr = xStr & ",[集計対象]"
	xStr = xStr & ",[ﾌｫｰﾏｯﾄ形式区分]"
	xStr = xStr & ",[変換区分]"	
	xStr = xStr & ",[端数処理表示ﾌﾗｸﾞ]"	
	xStr = xStr & ",[端数処理桁数]"	
	xStr = xStr & ",[端数処理区分]"	
	xStr = xStr & ",[ﾍｯﾀﾞﾃﾞｰﾀ区分]"	
	xStr = xStr & ",[本部単価項目ﾌﾗｸﾞ]"
	xStr = xStr & ",[自社管理項目ﾌﾗｸﾞ]"
	xStr = xStr & ",[納品先項目ﾌﾗｸﾞ]"	
	xStr = xStr & " FROM"
	xStr = xStr & " [WS_仕入実績DLﾊﾟﾀｰﾝ詳細]"
	xStr = xStr & " WHERE [SESSIONID] = ?"
	xStr = xStr & "   AND [作成日時] = ?"
	xStr = xStr & "   AND [サーバー名] = ?"
	Call xParameterList.AddVarchar(Session.SessionID,20)		'SESSIONID
	Call xParameterList.AddVarchar(Request("hidCreateDate"),19)	'作成日時	
	Call xParameterList.AddVarchar(cfGetServerName(),20)		'サーバー名	
	Select Case cfMkArraySearchData_Param(xStr, xParameterList, rListCnt, rListTbl, "afGetWorkPatternDetailList(pattern_vbs.asp)", Session("PROCID"), apblnConst_DebugMode)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
	Case Else
		'SQL_SUCCESS
	End Select	
	
	Set xParameterList = Nothing
	
	afGetWorkPatternDetailList = True
	
End Function

Function afUpdatePatternList()
'************************************************************************
'*	関数名			: Function afUpdatePatternList
'*	機能概要		: パターンワークリストの更新処理(ステップ3)
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.12.3 新規作成 by 末永
'************************************************************************
	Dim xRcdCount
	Dim xParameterList
	afUpdatePatternList = False
	
	Set xParameterList = New ParameterList
	xStr = " UPDATE [WS_仕入実績DLﾊﾟﾀｰﾝ] SET "
	xStr = xStr & " [ﾊﾟﾀｰﾝ名称] = ?"
	Call xParameterList.AddVarchar(Request("txtDLPatternName"),50)		'ﾊﾟﾀｰﾝ名称
	If Request("rdoDLTarget") = 0 Or Request("rdoDLTarget") = 1 Then
		If Request("rdoDLTarget") = 0 Then
			xStr = xStr & ",[店舗CD] = 0"
		Else
			xStr = xStr & ",[店舗CD] = ?"
			Call xParameterList.AddNumeric(aplngLogonTenpoCd,4,0)		'店舗CD
		End If
		xStr = xStr & ",[特定ﾕｰｻﾞID] = ''"
	Else
		xStr = xStr & ",[店舗CD] = ?"
		xStr = xStr & ",[特定ﾕｰｻﾞID] = ?"
		Call xParameterList.AddNumeric(aplngLogonTenpoCd,4,0)			'店舗CD
		Call xParameterList.AddVarchar(apstrLogonUserId,8)				'特定ﾕｰｻﾞID
	End If
	xStr = xStr & ",[出力形式] = ?"
	xStr = xStr & ",[圧縮形式] = ?"
	xStr = xStr & ",[ﾍｯﾀﾞ出力有無] = ?"
	xStr = xStr & ",[DL対象] = ?"
	xStr = xStr & ",[DLﾌｧｲﾙ名] = ?" 
	xStr = xStr & ",[説明] = ?"
	xStr = xStr & ",[DL使用設定ﾌﾗｸﾞ] = ?"
	xStr = xStr & " WHERE [SESSIONID] = ?"
	xStr = xStr & "   AND [作成日時] = ?"
	xStr = xStr & "   AND [サーバー名] = ?"
	Call xParameterList.AddNumeric(Request("rdoOutputType"),1,0)	'出力形式
	Call xParameterList.AddNumeric(Request("rdoPressType"),1,0)		'圧縮形式
	Call xParameterList.AddNumeric(cfNullToZero(Request("chkOutputHeader")),1,0)'ﾍｯﾀﾞ出力有無
	Call xParameterList.AddNumeric(Request("rdoDLTarget"),1,0)		'DL対象
	Call xParameterList.AddVarchar(Request("txtDLFileName"),50)		'DLﾌｧｲﾙ名
	Call xParameterList.AddVarchar(Request("txtManual"),100)		'説明
	Call xParameterList.AddNumeric(Request("rdoUseDownload"),1,0)	'DL使用設定ﾌﾗｸﾞ
	Call xParameterList.AddVarchar(Session.SessionID,20)			'SESSIONID
	Call xParameterList.AddVarchar(Request("hidCreateDate"),19)		'作成日時	
	Call xParameterList.AddVarchar(cfGetServerName(),20)			'サーバー名	
	
    'UPDATE実行
    If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afUpdatePatternList(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apstrMessage = MSG_ERR001
	    Set xParameterList = Nothing
	    Exit Function
    End If
    Set xParameterList = Nothing  

	afUpdatePatternList = True
End Function

Function afUpdateWorkPatternDetailList()
'************************************************************************
'*	関数名			: Function afUpdateWorkPatternDetailList
'*	機能概要		: パターン詳細ワークリストの更新処理(ステップ3)
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.12.3 新規作成 by 末永
'*					: Rev 15.4.15  本部単価,納品先,自社管理項目ﾌﾗｸﾞ追加 by 末永
'************************************************************************
Dim xParameterList
Dim xSortOrder
Dim xHeadColName
Dim xViewColName
Dim xColType
Dim xColSysType
Dim xColFixType
Dim xColFixValue
Dim xIsHeaderData
Dim xColFormatTarget
Dim xColFormatKbn
Dim xColLength
Dim xColScale
Dim xColHenkanKbn
Dim xColHasuFlg
Dim xHonbuTankaFlg
Dim xJishaKanriFlg
Dim xNohinsakiFlg 
Dim xRecCnt
Dim xIdx
	
	afUpdateWorkPatternDetailList = False
	
	apSaishinKaikakeSumiFlg = 0
	Set xParameterList = New ParameterList
	If CLng(Request("hidPatternDetailListCnt")) > 0 Then
		For xIdx = 0 To CLng(Request("hidPatternDetailListCnt")) - 1
			If Request("hidMeisaiDeleted_" & xIdx) = "1" Then
				'削除する			
				'SQL文
				xStr = "DELETE FROM [WS_仕入実績DLﾊﾟﾀｰﾝ詳細]"
				xStr = xStr & " WHERE [SESSIONID] = ?"
				xStr = xStr & "   AND [作成日時] = ?"
				xStr = xStr & "   AND [サーバー名] = ?"
				xStr = xStr & "   AND [項目CD] = ?"
				Call xParameterList.AddVarchar(apstrSessionId,20)				'SESSIONID
				Call xParameterList.AddVarchar(apstrCreateDate,19)				'作成日時	
				Call xParameterList.AddVarchar(cfGetServerName(),20)			'サーバー名	
				Call xParameterList.AddNumeric(Request("hidColCd_" & xIdx),4,0)	'作成日時	
				
				'DELETE実行
				If Not cfExecSql_Param(xStr, xParameterList, xRecCnt, "afUpdateWorkPatternDetailList(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
					apstrMessage = MSG_ERR001
					Set xParameterList = Nothing
					Exit Function
				End If
				xParameterList.Clear()
			Else
				'更新する
				If IsNumeric(Request("txtOrder_" & xIdx)) Then
					xSortOrder = Request("txtOrder_" & xIdx)
				Else
					xSortOrder = 9999.99
				End If
				If Not(afGetFormatKbn(Request("hidViewName"), Request("hidViewColName_" & xIdx), xColFormatKbn)) Then
					Exit Function
				End If 
				'SQL文
				xStr = "UPDATE [WS_仕入実績DLﾊﾟﾀｰﾝ詳細] SET"
				xStr = xStr & " [wk項目順] = ?"
				xStr = xStr & ",[ﾌｫｰﾏｯﾄ形式区分] = ?"
				Call xParameterList.AddNumeric(xSortOrder ,6,2)					'wk項目順
				Call xParameterList.AddNumeric(xColFormatKbn,2,0)				'ﾌｫｰﾏｯﾄ形式区分
				If Request("hidStep") <> "3" Then
					xHeadColName = cfCheckNullToDefault(Request("txtHeadColName_" & xIdx), Request("txtHeadColName_" & xIdx), "")
					xColType = cfNullToZero(Request("selColType_" & xIdx))
					xColFixType = cfNullToZero(Request("hidColFixType_" & xIdx))
					xColFixValue = cfIIf(xColFixType = 0, "", cfNullToDefault(Request("txtColFixValue_" & xIdx),""))
					xColLength = cfNullToZero(Request("txtColLength_" & xIdx))
					xColScale = cfNullToZero(Request("txtColScale_" & xIdx))
					xColHasuFlg = cfNullToZero(Request("hidFractionFlg_" & xIdx))
					xIsHeaderData = cfNullToDefault(Request("hidIsHeaderData_" & xIdx), 0)
					xColHenkanKbn = cfNullToDefault(Request("selConvertKbn_" & xIdx),"")
					If (xColFixType = "4" Or xColFixType = "5" ) And apSaishinKaikakeSumiFlg = 0 Then
						apSaishinKaikakeSumiFlg = 1
					End If
	
					xStr = xStr & ",[ﾍｯﾀﾞ項目名] = ?"
					xStr = xStr & ",[項目型] = ?"
					xStr = xStr & ",[固定出力区分] = ?"
					xStr = xStr & ",[固定出力内容] = ?"
					xStr = xStr & ",[出力桁数] = ?"
					xStr = xStr & ",[出力小数点桁数] = ?"
					xStr = xStr & ",[出力ﾌｫｰﾏｯﾄ] = ?" 
					xStr = xStr & ",[集計対象] = ?"
					xStr = xStr & ",[変換区分] = ?"
					xStr = xStr & ",[端数処理表示ﾌﾗｸﾞ] = ?"
					xStr = xStr & ",[端数処理桁数] = ?"
					xStr = xStr & ",[端数処理区分] = ?"
					xStr = xStr & ",[ﾍｯﾀﾞﾃﾞｰﾀ区分] = ?"
					Call xParameterList.AddVarchar(xHeadColName,30)					'ﾍｯﾀﾞ項目名
					Call xParameterList.AddNumeric(xColType,1,0)					'項目型				
					Call xParameterList.AddNumeric(xColFixType,2,0)					'固定出力区分
					Call xParameterList.AddVarchar(xColFixValue,30)					'固定出力内容					
					Call xParameterList.AddNumeric(xColLength,4,0)					'出力桁数
					Call xParameterList.AddNumeric(xColScale,1,0)					'出力小数点桁数				
					Call xParameterList.AddNumeric(cfNullToZero(Request("selColFormat_" & xIdx)),2,0)		'出力ﾌｫｰﾏｯﾄ
					Call xParameterList.AddNumeric(cfNullToDefault(Request("chkIsSummary_" & xIdx), 0),1,0)	'集計対象		
					Call xParameterList.AddVarchar(xColHenkanKbn,4)					'変換区分
					Call xParameterList.AddNumeric(xColHasuFlg,1,0)					'端数処理表示ﾌﾗｸﾞ
					Call xParameterList.AddNumeric(cfNullToZero(Request("hidFractionKeta_" & xIdx)),1,0)	'端数処理桁数				
					Call xParameterList.AddNumeric(cfNullToZero(Request("hidFractionKbn_" & xIdx)),1,0)		'端数処理区分
					Call xParameterList.AddNumeric(xIsHeaderData,1,0)				'ﾍｯﾀﾞﾃﾞｰﾀ区分					
				End If
				xStr = xStr & " WHERE [SESSIONID] = ?"
				xStr = xStr & "   AND [作成日時] = ?"
				xStr = xStr & "   AND [サーバー名] = ?"			
				xStr = xStr & "   AND [項目CD] = ?"
				
				Call xParameterList.AddVarchar(apstrSessionId,20)			'SESSIONID
				Call xParameterList.AddVarchar(apstrCreateDate,19)			'作成日時
				Call xParameterList.AddVarchar(cfGetServerName(),20)		'サーバー名						
				Call xParameterList.AddNumeric(Request("hidColCd_" & xIdx),4,0)		'項目CD
				If Request("hidStep") <> "3" Then
					xStr = xStr & "   AND [ﾍｯﾀﾞﾃﾞｰﾀ区分] = ?"
					Call xParameterList.AddNumeric(xIsHeaderData,1,0)		'ﾍｯﾀﾞﾃﾞｰﾀ区分					
				End If
				'UPDATE実行
				If Not cfExecSql_Param(xStr, xParameterList, xRecCnt, "afUpdateWorkPatternDetailList(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
					apstrMessage = MSG_ERR001
					Set xParameterList = Nothing
					Exit Function
				End If
				xParameterList.Clear()
			End If
		Next
	End If
		
	If CLng(Request("hidAddCount")) > 0 Then
		For xIdx = 0 To CLng(Request("hidAddCount")) - 1
			xViewColName = Request("hidAddViewColName_" & xIdx)
			If Not(IsEmpty(xViewColName)) And Not(IsNull(xViewColName)) Then
				xColType = cfNullToZero(Request("hidAddColType_" & xIdx))
				xColSysType = cfNullToZero(Request("hidAddColType_" & xIdx))
				xColFixType = cfNullToZero(Request("hidAddColFixType_" & xIdx))
				xColFixValue = cfIIf(xColFixType = 0, NULL, "")
				xColFormatTarget = cfNullToZero(Request("hidAddFormatTarget_" & xIdx))
				xColLength = cfNullToZero(Request("hidAddColLength_" & xIdx))
				xColScale = cfNullToZero(Request("hidAddColScale_" & xIdx))
				xColHasuFlg	= cfNullToZero(Request("hidAddHasuFlg_" & xIdx))
				xIsHeaderData = cfNullToDefault(Request("hidAddIsHeaderData_" & xIdx), 0)
				xHonbuTankaFlg = cfNullToZero(Request("hidAddHonbuTankaFlg_" & xIdx))
				xJishaKanriFlg = cfNullToZero(Request("hidAddJishaKanriFlg_" & xIdx))
				xNohinsakiFlg = cfNullToZero(Request("hidAddNouhinsakiFlg_" & xIdx))
				If Not(afGetFormatKbn(Request("hidViewName"), xViewColName, xColFormatKbn)) Then
					Exit Function
				End If
				If IsNumeric(Request("txtAddOrder_" & xIdx)) Then
					xSortOrder = Request("txtAddOrder_" & xIdx)
				Else
					xSortOrder = 999
				End If
				
				'SQL文
				xStr = "INSERT INTO [WS_仕入実績DLﾊﾟﾀｰﾝ詳細]"
				xStr = xStr & "([SESSIONID]"
				xStr = xStr & ",[作成日時]"
				xStr = xStr & ",[サーバー名]"
				xStr = xStr & ",[項目CD]"
				xStr = xStr & ",[wk項目順]"
				xStr = xStr & ",[ﾍｯﾀﾞ項目名]"
				xStr = xStr & ",[対象View項目名]"
				xStr = xStr & ",[項目型]"
				xStr = xStr & ",[ｼｽﾃﾑ項目型]"
				xStr = xStr & ",[固定出力区分]"
				xStr = xStr & ",[固定出力内容]"
				xStr = xStr & ",[出力桁数]"
				xStr = xStr & ",[出力小数点桁数]"
				xStr = xStr & ",[出力ﾌｫｰﾏｯﾄ]"
				xStr = xStr & ",[集計対象]"
				xStr = xStr & ",[ﾌｫｰﾏｯﾄ形式区分]"
				xStr = xStr & ",[変換区分]"
				xStr = xStr & ",[端数処理表示ﾌﾗｸﾞ]"
				xStr = xStr & ",[端数処理桁数]"
				xStr = xStr & ",[端数処理区分]"
				xStr = xStr & ",[本部単価項目ﾌﾗｸﾞ]"
				xStr = xStr & ",[自社管理項目ﾌﾗｸﾞ]"
				xStr = xStr & ",[納品先項目ﾌﾗｸﾞ]"
				xStr = xStr & ",[ﾍｯﾀﾞﾃﾞｰﾀ区分]"
				xStr = xStr & ")"
				xStr = xStr & "VALUES"
				xStr = xStr & "(?"		'<SESSIONID, varchar(20),>
				xStr = xStr & ",?"		'<作成日時, varchar(19),>
				xStr = xStr & ",?"		'<サーバー名, varchar(20),>
				xStr = xStr & ",?"		'<項目CD, numeric(3,0),>
				xStr = xStr & ",?"		'<wk項目順, numeric(6,2),>
				xStr = xStr & ",NULL"	'<ﾍｯﾀﾞ項目名, varchar(30),>
				xStr = xStr & ",?"		'<対象View項目名, varchar(50),>
				xStr = xStr & ",?" 		'<項目型, numeric(1,0),>
				xStr = xStr & ",?"		'<ｼｽﾃﾑ項目型, numeric(1,0),>
				xStr = xStr & ",?"		'<固定出力区分, numeric(2,0),>
				xStr = xStr & ",?"		'<固定出力内容, varchar(30),>
				xStr = xStr & ",?"		'<出力桁数, numeric(4,0),>
				xStr = xStr & ",?"		'<出力小数点桁数, numeric(1,0),>
				xStr = xStr & ",0"		'<出力ﾌｫｰﾏｯﾄ, numeric(2,0),>
				xStr = xStr & ",0"		'<集計対象, numeric(1,0),>
				xStr = xStr & ",?"		'<ﾌｫｰﾏｯﾄ形式区分, numeric(2,0),>
				xStr = xStr & ",NULL"	'<変換区分, varchar(4),>
				xStr = xStr & ",?"		'<端数処理表示ﾌﾗｸﾞ, numeric(1,0),>
				xStr = xStr & ",0"		'<端数処理桁数, numeric(1,0),>
				xStr = xStr & ",0"		'<端数処理区分, numeric(1,0),>
				xStr = xStr & ",?"		'<本部単価項目ﾌﾗｸﾞ, numeric(1,0),>
				xStr = xStr & ",?"		'<自社管理項目ﾌﾗｸﾞ, numeric(1,0),>
				xStr = xStr & ",?"		'<納品先項目ﾌﾗｸﾞ, numeric(1,0),>
				xStr = xStr & ",?"		'<ﾍｯﾀﾞﾃﾞｰﾀ区分, numeric(1,0),>
				xStr = xStr & ")"
				Call xParameterList.AddVarchar(apstrSessionId,20)			'SESSIONID, varchar(20)
				Call xParameterList.AddVarchar(apstrCreateDate,19)			'作成日時
				Call xParameterList.AddVarchar(cfGetServerName(),20)		'サーバー名	
				Call xParameterList.AddNumeric((-1 - xIdx),3,0)				'項目CD	
				Call xParameterList.AddNumeric(xSortOrder,6,2)				'項目順
				Call xParameterList.AddVarchar(xViewColName,50)				'対象View項目名	
				Call xParameterList.AddNumeric(xColType,1,0)				'項目型
				Call xParameterList.AddNumeric(xColSysType,1,0)				'ｼｽﾃﾑ項目型
				Call xParameterList.AddNumeric(xColFixType,2,0)				'固定出力区分
				Call xParameterList.AddVarchar(xColFixValue,30)				'固定出力内容	
				Call xParameterList.AddNumeric(xColLength,4,0)				'出力桁数
				Call xParameterList.AddNumeric(xColScale,1,0)				'出力小数点桁数
				Call xParameterList.AddNumeric(xColFormatKbn,2,0)			'ﾌｫｰﾏｯﾄ形式区分
				Call xParameterList.AddNumeric(xColHasuFlg,1,0)				'端数処理表示ﾌﾗｸﾞ
				Call xParameterList.AddNumeric(xHonbuTankaFlg,1,0)			'本部単価項目ﾌﾗｸﾞ
				Call xParameterList.AddNumeric(xJishaKanriFlg,1,0)			'本部単価項目ﾌﾗｸﾞ
				Call xParameterList.AddNumeric(xNohinsakiFlg,1,0)			'本部単価項目ﾌﾗｸﾞ
				Call xParameterList.AddNumeric(xIsHeaderData,1,0)			'ﾍｯﾀﾞﾃﾞｰﾀ区分
				
				'INSERT実行
				If Not cfExecSql_Param(xStr, xParameterList, xRecCnt, "afUpdateWorkPatternDetailList(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
					apstrMessage = MSG_ERR001
					Set xParameterList = Nothing
					Exit Function
				End If
				xParameterList.Clear()
			End If
		Next
	End If
			
	'ソートする
	'SQL文
	xStr = "UPDATE [WS_仕入実績DLﾊﾟﾀｰﾝ詳細] SET"
	xStr = xStr & " [項目CD] = TMP.項目順"
	xStr = xStr & ",[wk項目順] = TMP.ﾍｯﾀﾞ項目順"
	xStr = xStr & " FROM"
	xStr = xStr & " ("
	xStr = xStr & "SELECT"
	xStr = xStr & " RANK() OVER (PARTITION BY [ﾍｯﾀﾞﾃﾞｰﾀ区分] ORDER BY [ﾍｯﾀﾞﾃﾞｰﾀ区分] DESC,[wk項目順],[対象View項目名],[項目CD]) ﾍｯﾀﾞ項目順"
	xStr = xStr & ",RANK() OVER (ORDER BY [ﾍｯﾀﾞﾃﾞｰﾀ区分] DESC,[wk項目順],[対象View項目名],[項目CD]) 項目順"
	xStr = xStr & ",[SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[項目CD]"
	xStr = xStr & ",[wk項目順]"
	xStr = xStr & ",[サーバー名]"
	xStr = xStr & ",[ﾍｯﾀﾞﾃﾞｰﾀ区分]"
	xStr = xStr & " FROM [WS_仕入実績DLﾊﾟﾀｰﾝ詳細]"
	xStr = xStr & " WHERE [SESSIONID] = ?"
	xStr = xStr & " AND [作成日時] = ?"
	xStr = xStr & " AND [サーバー名] = ?"
	xStr = xStr & ") AS TMP"
	xStr = xStr & " WHERE [WS_仕入実績DLﾊﾟﾀｰﾝ詳細].[SESSIONID] = TMP.[SESSIONID]"
	xStr = xStr & " AND [WS_仕入実績DLﾊﾟﾀｰﾝ詳細].[作成日時] = TMP.[作成日時]"
	xStr = xStr & " AND [WS_仕入実績DLﾊﾟﾀｰﾝ詳細].[項目CD] = TMP.[項目CD]"
	xStr = xStr & " AND [WS_仕入実績DLﾊﾟﾀｰﾝ詳細].[wk項目順] = TMP.[wk項目順]"
	xStr = xStr & " AND [WS_仕入実績DLﾊﾟﾀｰﾝ詳細].[サーバー名] = TMP.[サーバー名]"
	xStr = xStr & " AND [WS_仕入実績DLﾊﾟﾀｰﾝ詳細].[ﾍｯﾀﾞﾃﾞｰﾀ区分] = TMP.[ﾍｯﾀﾞﾃﾞｰﾀ区分] "
	
	Call xParameterList.AddVarchar(apstrSessionId,20)				'SESSIONID
	Call xParameterList.AddVarchar(apstrCreateDate,19)				'作成日時	
	Call xParameterList.AddVarchar(cfGetServerName(),20)			'サーバー名		

	'UPDATE実行
	If Not cfExecSql_Param(xStr, xParameterList, xRecCnt, "afUpdateWorkPatternDetailList(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apstrMessage = MSG_ERR001
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
		
	afUpdateWorkPatternDetailList = True
	
End Function

Function afExistMikenpinDisplayConfig(ByRef vDisplayConfig)
'************************************************************************
'*	関数名			: Function afExistMikenpinDisplayConfig
'*	機能概要		: 未検品一覧表示区分の表示制御
'*	引数			: vDisplayConfig :	0 非表示
'*					:					1 表示(選択肢は非活性)
'*					:					2 表示(選択肢は活性)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.12.3  新規作成 by 末永
'************************************************************************
	Dim xParameterList
	Dim xListCnt
	Dim xListTbl()
	Dim xExistFlg
	
	afExistMikenpinDisplayConfig = False
	'表示制御
	'①通常ログイン時のみ表示
	If apintFcMode <> G_CON_FC_MODE_NORMAL Then
		vDisplayConfig = 0
		Exit Function
	End If
		
	'②M_仕入実績DL_未検品一覧ﾃﾞｰﾀ出力表示企業マスタからデータを取得
	Set xParameterList = New ParameterList
	
	xStr = ""
	xStr = xStr & " SELECT 企業CD"
	xStr = xStr & " FROM M_仕入実績DL_未検品一覧ﾃﾞｰﾀ出力表示企業 "
	xStr = xStr & " WHERE 企業CD = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)			'企業CD
	

	Select Case cfMkArraySearchData_Param(xStr, xParameterList, xListCnt, xListTbl, "afExistMikenpinDisplayConfig(pattern_vbs.asp)", Session("PROCID"), apblnConst_DebugMode)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		vDisplayConfig = 0
		afExistMikenpinDisplayConfig = True
		Exit Function		
	Case Else
		'SQL_SUCCESS
	End Select	    
	
	'活性制御
	'①対象ユーザ：全店舗でない場合は非活性
	If CLng(Request("rdoDLTarget")) <> P_CON_TARGET_ALL_TENPO Then
		vDisplayConfig = 1
		Exit Function
	End If
			
	'②M_仕入実績DLﾊﾟﾀｰﾝからデータを取得
	xParameterList.Clear()
	xStr = ""
	xStr = xStr & " SELECT M_仕入実績DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD"
	xStr = xStr & " FROM M_仕入実績DLﾊﾟﾀｰﾝ "
	xStr = xStr & " LEFT JOIN M_仕入実績DLﾊﾟﾀｰﾝ定期出力設定 "
	xStr = xStr & " ON M_仕入実績DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD = M_仕入実績DLﾊﾟﾀｰﾝ定期出力設定.ﾊﾟﾀｰﾝCD"
	xStr = xStr & " WHERE M_仕入実績DLﾊﾟﾀｰﾝ.企業CD = ?"
	xStr = xStr & " AND   M_仕入実績DLﾊﾟﾀｰﾝ.機能区分 = ?"
	xStr = xStr & " AND   M_仕入実績DLﾊﾟﾀｰﾝ.DL対象 = 0"
	xStr = xStr & " AND   M_仕入実績DLﾊﾟﾀｰﾝ定期出力設定.未検品一覧表示ﾌﾗｸﾞ = 1"
	
	Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)			'企業CD
	Call xParameterList.AddNumeric(apintFcMode,1,0)					'機能区分
	
	Select Case cfMkArraySearchData_Param(xStr, xParameterList, xListCnt, xListTbl, "afExistMikenpinData(pattern_vbs.asp)", Session("PROCID"), apblnConst_DebugMode)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		vDisplayConfig = 2
	Case Else
		'SQL_SUCCESS
		If CStr(Request("hidPatternShoriMode")) = "1" And Cstr(xListTbl(0,0)) = Request("hidPatternCd") Then
			vDisplayConfig = 2
		Else
			vDisplayConfig = 1
		End If
	End Select	    		
	Set xParameterList = Nothing	
		
	afExistMikenpinDisplayConfig = True

End Function

Function afDeletePatternInfoData(ByVal vPatternCd)
'************************************************************************
'*	関数名			: Function afDeletePatternInfoData
'*	機能概要		: M_仕入実績DLﾊﾟﾀｰﾝ_検索条件_*の削除処理
'*	引数			: ByVal vPatternCd ﾊﾟﾀｰﾝCD
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.12.3  新規作成 by 末永
'************************************************************************
    Dim xParameterList
    Dim xRcdCount
    Dim xIdx
	afDeletePatternInfoData = False

	Set xParameterList = New ParameterList    
    xStr = " DELETE FROM M_仕入実績DLﾊﾟﾀｰﾝ                WHERE ﾊﾟﾀｰﾝCD = ?"
	Call xParameterList.AddNumeric(vPatternCd,5,0)       'パターンCD  
    'DELETE実行
    If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afDeletePatternInfoData(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apstrMessage = MSG_ERR001
	    Set xParameterList = Nothing
	    Exit Function
    End If
    	
    xStr = " DELETE FROM M_仕入実績DLﾊﾟﾀｰﾝ詳細            WHERE ﾊﾟﾀｰﾝCD = ?"
    'DELETE実行
    If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afDeletePatternInfoData(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apstrMessage = MSG_ERR001
	    Set xParameterList = Nothing
	    Exit Function
    End If

    xStr = " DELETE FROM M_仕入実績DLﾊﾟﾀｰﾝ定期出力設定    WHERE ﾊﾟﾀｰﾝCD = ?"
    'DELETE実行
    If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afDeletePatternInfoData(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apstrMessage = MSG_ERR001
	    Set xParameterList = Nothing
	    Exit Function
    End If

    xStr = " DELETE FROM M_仕入実績DL_検索条件            WHERE ﾊﾟﾀｰﾝCD = ?"
    'DELETE実行
    If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afDeletePatternInfoData(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apstrMessage = MSG_ERR001
	    Set xParameterList = Nothing
	    Exit Function
    End If
    
    xStr = " DELETE FROM M_仕入実績DL_検索条件_選択科目   WHERE ﾊﾟﾀｰﾝCD = ?" 
    'DELETE実行
    If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afDeletePatternInfoData(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apstrMessage = MSG_ERR001
	    Set xParameterList = Nothing
	    Exit Function
    End If

    xStr = " DELETE FROM M_仕入実績DL_検索条件_選択業態   WHERE ﾊﾟﾀｰﾝCD = ?"
    'DELETE実行
    If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afDeletePatternInfoData(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apstrMessage = MSG_ERR001
	    Set xParameterList = Nothing
	    Exit Function
    End If

    xStr = " DELETE FROM M_仕入実績DL_検索条件_選択大分類 WHERE ﾊﾟﾀｰﾝCD = ?"
    'DELETE実行
    If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afDeletePatternInfoData(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apstrMessage = MSG_ERR001
	    Set xParameterList = Nothing
	    Exit Function
    End If

    xStr = " DELETE FROM M_仕入実績DL_検索条件_選択地区   WHERE ﾊﾟﾀｰﾝCD = ?"
    'DELETE実行
    If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afDeletePatternInfoData(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apstrMessage = MSG_ERR001
	    Set xParameterList = Nothing
	    Exit Function
    End If

    xStr = " DELETE FROM M_仕入実績DL_検索条件_選択中分類 WHERE ﾊﾟﾀｰﾝCD = ?"
    'DELETE実行
    If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afDeletePatternInfoData(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apstrMessage = MSG_ERR001
	    Set xParameterList = Nothing
	    Exit Function
    End If

    xStr = " DELETE FROM M_仕入実績DL_検索条件_選択店舗   WHERE ﾊﾟﾀｰﾝCD = ?"
    'DELETE実行
    If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afDeletePatternInfoData(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apstrMessage = MSG_ERR001
	    Set xParameterList = Nothing
	    Exit Function
    End If

    xStr = " DELETE FROM M_仕入実績DL_検索条件_選択部門   WHERE ﾊﾟﾀｰﾝCD = ?"
    'DELETE実行
    If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afDeletePatternInfoData(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apstrMessage = MSG_ERR001
	    Set xParameterList = Nothing
	    Exit Function
    End If

    xStr = " DELETE FROM M_仕入実績DL_検索条件_選択仕入先 WHERE ﾊﾟﾀｰﾝCD = ?"
    'DELETE実行
    If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afDeletePatternInfoData(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apstrMessage = MSG_ERR001
	    Set xParameterList = Nothing
	    Exit Function
    End If

    xStr = " DELETE FROM M_仕入実績DL_検索条件_入力コード WHERE ﾊﾟﾀｰﾝCD = ?"	            
    'DELETE実行
    If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afDeletePatternInfoData(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apstrMessage = MSG_ERR001
	    Set xParameterList = Nothing
	    Exit Function
    End If

	xParameterList.Clear()

	'M_仕入実績DL_未使用ﾊﾟﾀｰﾝ削除
	xStr = "DELETE FROM M_仕入実績DL_未使用ﾊﾟﾀｰﾝ"
	xStr = xStr & " WHERE 企業CD = ?"
	xStr = xStr & " AND 店舗CD = ?"
	xStr = xStr & " AND 利用ﾕｰｻﾞID = ?"
	xStr = xStr & " AND ﾊﾟﾀｰﾝCD = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)			'ﾛｸﾞｲﾝ企業CD
	Call xParameterList.AddNumeric(aplngLogonTenpoCd,4,0)			'ﾛｸﾞｲﾝ店舗CD
	Call xParameterList.AddVarchar(apstrLogonUserId,8)				'ﾛｸﾞｲﾝﾕｰｻﾞID
	Call xParameterList.AddNumeric(vPatternCd,5,0)					'ﾊﾟﾀｰﾝCD

    'DELETE実行
    If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afDeletePatternInfoData(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apstrMessage = MSG_ERR001
		Set xParameterList = Nothing
	    Exit Function
    End If
    Set xParameterList = Nothing  
	
	afDeletePatternInfoData = True
	
End Function

Function afDeleteTeikiShutsuryokuHistory()
'************************************************************************
'*	関数名			: Function afDeleteTeikiShutsuryokuHistory
'*	機能概要		: L_在庫DL定期出力結果の削除処理
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'************************************************************************
    Dim xParameterList
    Dim xRcdCount
    
	afDeleteTeikiShutsuryokuHistory = False
	
	Set xParameterList = New ParameterList
	xStr = " DELETE FROM L_仕入実績DL定期出力結果 WHERE ﾊﾟﾀｰﾝCD = ?"
	Call xParameterList.AddNumeric(Request("hidPatternCd"),5,0)       'パターンCD              
	
    'DELETE実行
    If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afDeleteTeikiShutsuryokuHistory(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apstrMessage = MSG_ERR001
	    Set xParameterList = Nothing
	    Exit Function
    End If
    Set xParameterList = Nothing  	
    
    afDeleteTeikiShutsuryokuHistory = True
    
End Function


Function afExistOutsideServer(ByRef vDisplayConfig)
'************************************************************************
'*	関数名			: Function afExistOutsideServer
'*	機能概要		: M_外部ｻｰﾊﾞｰ連携マスタからデータを取得
'*	引数			: vDisplayConfig :	0 データなし
'*					:					1 データあり
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.12.3  新規作成 by 末永
'************************************************************************
	Dim xParameterList
	Dim xListCnt
	Dim xListTbl()
	
	afExistOutsideServer = False
	
	Set xParameterList = New ParameterList
	xStr = " SELECT 企業CD"
	xStr = xStr & " FROM M_外部ｻｰﾊﾞｰ連携"
	xStr = xStr & " WHERE 企業CD = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)			'企業CD
	
	Select Case cfMkArraySearchData_Param(xStr, xParameterList, xListCnt, xListTbl, "afExistOutsideServer(pattern_vbs.asp)", Session("PROCID"), apblnConst_DebugMode)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		vDisplayConfig = 0
		afExistOutsideServer = True
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
		vDisplayConfig = 1
	End Select	
	Set xParameterList = Nothing
	
	afExistOutsideServer = True
	
End Function

Function afGetFormatTextList(ByRef rListTbl(), ByRef rListCnt, ByVal vFormatTarget)
'************************************************************************
'*	関数名			: Function afGetFormatTextList
'*	機能概要		: フォーマット形式リストの取得処理
'*	引数			: ByRef rListTbl：リストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*					: ByVal vFormatTarget：フォーマット対象(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.12.3  新規作成 by 末永
'************************************************************************
	Dim xParameterList
	afGetFormatTextList = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [形式CD]"
	xStr = xStr & ",[形式名]"
	xStr = xStr & ",[表示順]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付]"
	xStr = xStr & " FROM"
	xStr = xStr & " [MT_ﾌｫｰﾏｯﾄ形式] WITH(NOLOCK)"
	xStr = xStr & " WHERE [形式区分] = ?"
	xStr = xStr & " ORDER BY"
	xStr = xStr & " [表示順]"
	xStr = xStr & ",[形式CD]"
	Call xParameterList.AddNumeric(vFormatTarget,1,0)       '形式区分
	Select Case cfMkArraySearchData_Param(xStr, xParameterList, rListCnt, rListTbl, "afGetFormatTextList(pattern_vbs.asp)", Session("PROCID"), apblnConst_DebugMode)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
	Case Else
		'SQL_SUCCESS
	End Select	    
	Set xParameterList = Nothing
	afGetFormatTextList = True
	
End Function



Function afGetWorkOutputConfigList(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetWorkOutputConfigList
'*	機能概要		: 定期出力設定の取得処理
'*	引数			: ByRef rListTbl：リストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.12.3  新規作成 by 末永
'************************************************************************    

    Dim xParameterList
    
    afGetWorkOutputConfigList = False
    
    Set xParameterlist = New ParameterList
    
	xStr = " SELECT "
	xStr = xStr & " [出力間隔区分]"
	xStr = xStr & ",[毎月出力日]"
	xStr = xStr & ",[毎週出力曜日]"
	xStr = xStr & ",[出力時間]"
	xStr = xStr & ",[出力対象開始日]"
	xStr = xStr & ",[抽出区分]"
	xStr = xStr & ",[空ファイル作成ﾌﾗｸﾞ]"
	xStr = xStr & ",[ファイル作成区分]"
	xStr = xStr & ",[ファイル作成店舗ﾌﾗｸﾞ]"
	xStr = xStr & ",[未検品一覧表示ﾌﾗｸﾞ]"
	xStr = xStr & " FROM WS_仕入実績DLﾊﾟﾀｰﾝ定期出力設定"
	xStr = xStr & " WHERE [SESSIONID] = ?"
	xStr = xStr & "   AND [作成日時] = ?"
	xStr = xStr & "   AND [サーバー名] = ?"
	Call xParameterList.AddVarchar(Session.SessionID,20)		'SESSIONID
	Call xParameterList.AddVarchar(Request("hidCreateDate"),19)	'作成日時	
	Call xParameterList.AddVarchar(cfGetServerName(),20)		'サーバー名	
	Select Case cfMkArraySearchData_Param(xStr, xParameterList, rListCnt, rListTbl, "afGetWorkOutputConfigList(pattern_vbs.asp)", Session("PROCID"), apblnConst_DebugMode)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
	Case Else
		'SQL_SUCCESS
	End Select	    
	Set xParameterList = Nothing
    afGetWorkOutputConfigList = True
End Function

Function afUpdateWorkOutputConfigList()
'************************************************************************
'*	関数名			: Function afUpdateWorkOutputConfigList
'*	機能概要		: 定期出力設定の更新処理
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.12.3  新規作成 by 末永
'************************************************************************  
	Dim xRcdCount
	Dim xParameterList
	Dim xFilePath
	Dim xOutputTime
    afUpdateWorkOutputConfigList = False
    Set xParameterList = New ParameterList
	If Request("rdoDLOutput") = 1 Then
		If Request("rdoOutputSpan") = "4" Then
			xOutputTime = ""
		Else
			xOutputTime = Request("selOutputTime_H") & ":" & Request("selOutputTime_M")
		End If
		If apOutputConfigListFlg = 0 Then				
			'定期出力設定ワークデータが存在しない場合
			xStr = " INSERT INTO [WS_仕入実績DLﾊﾟﾀｰﾝ定期出力設定]"
			xStr = xStr & "([SESSIONID]"
			xStr = xStr & ",[作成日時]"
			xStr = xStr & ",[サーバー名]"
			xStr = xStr & ",[出力間隔区分]"
			xStr = xStr & ",[毎月出力日]"
			xStr = xStr & ",[毎週出力曜日]"
			xStr = xStr & ",[出力時間]"
			xStr = xStr & ",[出力対象開始日]"
			xStr = xStr & ",[ファイル出力先フォルダパス]"
			xStr = xStr & ",[抽出区分]"
			xStr = xStr & ",[空ファイル作成ﾌﾗｸﾞ]"
			xStr = xStr & ",[ファイル作成区分]"
			xStr = xStr & ",[ファイル作成店舗ﾌﾗｸﾞ]"
			xStr = xStr & ",[未検品一覧表示ﾌﾗｸﾞ]"
			xStr = xStr & ")VALUES "
			xStr = xStr & "(?"
			xStr = xStr & ",?"
			xStr = xStr & ",?"
			xStr = xStr & ",?"
			Call xParameterList.AddVarchar(apstrSessionId,20)			'SESSIONID
			Call xParameterList.AddVarchar(apstrCreateDate,19)			'作成日時	
			Call xParameterList.AddVarchar(cfGetServerName(),20)		'サーバー名
			Call xParameterList.AddNumeric(Request("rdoOutputSpan"),1,0)'出力間隔区分
			If cfNullToDefault(Request("selOutputSpan_Date"),"") = "" Then
				xStr = xStr & ",NULL"
			Else
				xStr = xStr & ",?"
				Call xParameterList.AddNumeric(Request("selOutputSpan_Date"),2,0)'毎月出力日			
			End If
			If cfNullToDefault(Request("selOutputSpan_WeekDate"),"") = "" Then
				xStr = xStr & ",NULL"
			Else
				xStr = xStr & ",?"
				Call xParameterList.AddNumeric(Request("selOutputSpan_WeekDate"),1,0)'毎週出力曜日			
			End If			
			xStr = xStr & ",?"
			xStr = xStr & ",?"
			xStr = xStr & ",?"
			xStr = xStr & ",?" 
			xStr = xStr & ",?"
			xStr = xStr & ",?"
			xStr = xStr & ",?"
			xStr = xStr & ",?"
			xStr = xStr & ")"
			Call xParameterList.AddVarchar(xOutputTime,5)	'出力時間
			Call xParameterList.AddVarchar(Request("selYear_From") & "/" & Request("selMonth_From") & "/" & Request("selDay_From"),10)			'出力対象開始日
			Call xParameterList.AddVarchar(Server.MapPath(G_CON_ALIAS_FILE_BACKUP) & "\tsf170\" & Right("00000000" & aplngLogonKigyoCd,8),100)			'ファイル出力先フォルダパス
			Call xParameterList.AddNumeric(Request("rdoChushutsuKbn"),1,0)'抽出区分
			Call xParameterList.AddNumeric(Request("rdoEmptyFileKbn"),1,0)'空ファイル作成ﾌﾗｸﾞ
			Call xParameterList.AddNumeric(Request("rdoFileKbn"),1,0)'ファイル作成区分
			Call xParameterList.AddNumeric(cfNullToZero(Request("rdoTenpoKbn")),1,0)'ファイル作成店舗ﾌﾗｸﾞ
			Call xParameterList.AddNumeric(cfNullToZero(Request("chkMikenpinIchiran_Value")),1,0)'未検品一覧表示ﾌﾗｸﾞ
			
		Else
			'定期出力設定ワークデータが存在する場合
			xStr = " UPDATE [WS_仕入実績DLﾊﾟﾀｰﾝ定期出力設定] SET"
			xStr = xStr & " [出力間隔区分] = ?"
			Call xParameterList.AddNumeric(Request("rdoOutputSpan"),1,0)'出力間隔区分
			If cfNullToDefault(Request("selOutputSpan_Date"),"") <> "" Then
				xStr = xStr & ",[毎月出力日] = ?"
				Call xParameterList.AddNumeric(Request("selOutputSpan_Date"),2,0)'毎月出力日	
			End If
			If cfNullToDefault(Request("selOutputSpan_WeekDate"),"") <> "" Then
				xStr = xStr & ",[毎週出力曜日] = ?"
				Call xParameterList.AddNumeric(Request("selOutputSpan_WeekDate"),1,0)'毎週出力曜日	
			End If
			xStr = xStr & ",[出力時間] = ?"
			xStr = xStr & ",[出力対象開始日] = ?"
			xStr = xStr & ",[抽出区分] = ?"
			xStr = xStr & ",[空ファイル作成ﾌﾗｸﾞ] = ?"
			xStr = xStr & ",[ファイル作成区分] = ?"
			xStr = xStr & ",[ファイル作成店舗ﾌﾗｸﾞ] = ?"
			xStr = xStr & ",[未検品一覧表示ﾌﾗｸﾞ] = ?"
			xStr = xStr & " WHERE "
			xStr = xStr & " [SESSIONID] = ?"
			xStr = xStr & " AND [作成日時] = ?"
			xStr = xStr & " AND [サーバー名] = ?"
			
			Call xParameterList.AddVarchar(xOutputTime,5)	'出力時間
			Call xParameterList.AddVarchar(Request("selYear_From") & "/" & Request("selMonth_From") & "/" & Request("selDay_From"),10)			'出力対象開始日
			Call xParameterList.AddNumeric(Request("rdoChushutsuKbn"),1,0)'抽出区分
			Call xParameterList.AddNumeric(Request("rdoEmptyFileKbn"),1,0)'空ファイル作成ﾌﾗｸﾞ
			Call xParameterList.AddNumeric(Request("rdoFileKbn"),1,0)'ファイル作成区分
			Call xParameterList.AddNumeric(cfNullToZero(Request("rdoTenpoKbn")),1,0)'ファイル作成店舗ﾌﾗｸﾞ
			Call xParameterList.AddNumeric(cfNullToZero(Request("chkMikenpinIchiran_Value")),1,0)'未検品一覧表示ﾌﾗｸﾞ			
			Call xParameterList.AddVarchar(Session.SessionID,20)       'SESSIONID
			Call xParameterList.AddVarchar(Request("hidCreateDate"),19)'作成日時
			Call xParameterList.AddVarchar(cfGetServerName(),20)'サーバー名
		End If
		
		If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afUpdateWorkOutputConfigList(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			apstrMessage = MSG_ERR001		
			Set xParameterList = Nothing
			Exit Function
		End If			
	End If    

	
	afUpdateWorkOutputConfigList = True
End Function

Function afInsertPatternWork(ByVal vPatternCd)
'************************************************************************
'*	関数名			: Function afInsertPatternWork
'*	機能概要		: WS_仕入実績DLﾊﾟﾀｰﾝの更新処理
'*	引数			: ByVal vPatternCd ﾊﾟﾀｰﾝCD
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 15.8.7  出力項目選択レイヤ追加 by 末永
'*                  : Rev 20.8.19  No.130 仕入実績ダウンロード検索条件への「使用日」項目追加（s-1058） by 吉村み
'************************************************************************  

	Dim xParameterList
	Dim xRcdCount

	afInsertPatternWork = False
	Set xParameterList = New ParameterList
	xStr = "DELETE FROM [WS_仕入実績DLﾊﾟﾀｰﾝ]"
	xStr = xStr & " WHERE [SESSIONID] = ?"
    xStr = xStr & " AND [作成日時] = ?"
    xStr = xStr & " AND [サーバー名] = ?"
	Call xParameterList.AddVarchar(Session.SessionID,20)			'SESSIONID	
	Call xParameterList.AddVarchar(Request("hidCreateDate"),19)		'作成日時
	Call xParameterList.AddVarchar(cfGetServerName(),20)			'サーバー名	
    'DELETE実行
    If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertPatternWork(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apstrMessage = MSG_ERR001
		Set xParameterList = Nothing
	    Exit Function
    End If
	xParameterList.Clear()

	'WS_仕入実績DLﾊﾟﾀｰﾝ登録
    xStr = "INSERT INTO [WS_仕入実績DLﾊﾟﾀｰﾝ]"
    xStr = xStr & "([SESSIONID]"
    xStr = xStr & ",[作成日時]"
    xStr = xStr & ",[サーバー名]"
    xStr = xStr & ",[ﾊﾟﾀｰﾝCD]"
    xStr = xStr & ",[機能区分]"
    xStr = xStr & ",[企業CD]"
    xStr = xStr & ",[店舗CD]"
    xStr = xStr & ",[特定ﾕｰｻﾞID]"
    xStr = xStr & ",[出力形式]"
    xStr = xStr & ",[圧縮形式]"
    xStr = xStr & ",[ﾍｯﾀﾞ出力有無]"
    xStr = xStr & ",[表示順]"
    xStr = xStr & ",[DL対象]"
    xStr = xStr & ",[対象Viewﾃｰﾌﾞﾙ名]"
    xStr = xStr & ",[対象期間項目名]"
	xStr = xStr & ",[ﾊﾟﾀｰﾝ名称]"
	xStr = xStr & ",[DLﾌｧｲﾙ名]"
	xStr = xStr & ",[説明]"
	xStr = xStr & ",[ﾍｯﾀﾞﾃﾞｰﾀ有無区分]"
	xStr = xStr & ",[DL使用設定ﾌﾗｸﾞ]"
    xStr = xStr & ",[使用日表示ﾌﾗｸﾞ]"
    xStr = xStr & ",[ソフメリ項目有無]"
	xStr = xStr & ")"
    xStr = xStr & " SELECT "
 	xStr = xStr & " ?"
	Call xParameterList.AddVarchar(Session.SessionID,20)			'SESSIONID	
	xStr = xStr & ",?"
	Call xParameterList.AddVarchar(Request("hidCreateDate"),19)		'作成日時
	xStr = xStr & ",?"
	Call xParameterList.AddVarchar(cfGetServerName(),20)			'サーバー名	
	xStr = xStr & ",[M_仕入実績DLﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝCD]"
    xStr = xStr & ",?"
	Call xParameterList.AddNumeric(Right(Session("PROCID"),1),1,0)	'機能区分
    xStr = xStr & ",?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)			'ﾛｸﾞｲﾝ企業CD
	xStr = xStr & ",[M_仕入実績DLﾊﾟﾀｰﾝ].[店舗CD]"
    xStr = xStr & ",[M_仕入実績DLﾊﾟﾀｰﾝ].[特定ﾕｰｻﾞID]"
    xStr = xStr & ",[M_仕入実績DLﾊﾟﾀｰﾝ].[出力形式]"
    xStr = xStr & ",[M_仕入実績DLﾊﾟﾀｰﾝ].[圧縮形式]"
    xStr = xStr & ",[M_仕入実績DLﾊﾟﾀｰﾝ].[ﾍｯﾀﾞ出力有無]"
    xStr = xStr & ",[M_仕入実績DLﾊﾟﾀｰﾝ].[表示順]"
    xStr = xStr & ",[M_仕入実績DLﾊﾟﾀｰﾝ].[DL対象]"
	xStr = xStr & ",[M_仕入実績DLﾊﾟﾀｰﾝ].[対象Viewﾃｰﾌﾞﾙ名]"
	xStr = xStr & ",[M_仕入実績DLﾊﾟﾀｰﾝ].[対象期間項目名]"
	xStr = xStr & ",[M_仕入実績DLﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝ名称]"
	xStr = xStr & ",[M_仕入実績DLﾊﾟﾀｰﾝ].[DLﾌｧｲﾙ名]"
	xStr = xStr & ",[M_仕入実績DLﾊﾟﾀｰﾝ].[説明]"
	xStr = xStr & ",[M_仕入実績DLﾊﾟﾀｰﾝ].[ﾍｯﾀﾞﾃﾞｰﾀ有無区分]"
	xStr = xStr & ",CASE WHEN ISNULL([M_仕入実績DL_未使用ﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝCD],0) = 0 THEN 1 ELSE 0 END"
    xStr = xStr & ",[M_仕入実績DLﾊﾟﾀｰﾝ].[使用日表示ﾌﾗｸﾞ]"
    xStr = xStr & ",[M_仕入実績DLﾊﾟﾀｰﾝ].[ソフメリ項目有無]"
	xStr = xStr & " FROM [M_仕入実績DLﾊﾟﾀｰﾝ] WITH(NOLOCK)"
	xStr = xStr & " LEFT JOIN [M_仕入実績DL_未使用ﾊﾟﾀｰﾝ] WITH(NOLOCK)"
	xStr = xStr & " ON [M_仕入実績DL_未使用ﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝCD] = [M_仕入実績DLﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝCD]"
	xStr = xStr & " AND [M_仕入実績DL_未使用ﾊﾟﾀｰﾝ].[企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)			'ﾛｸﾞｲﾝ企業CD
	xStr = xStr & " AND [M_仕入実績DL_未使用ﾊﾟﾀｰﾝ].[店舗CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonTenpoCd,8,0)			'ﾛｸﾞｲﾝ店舗CD
	xStr = xStr & " AND [M_仕入実績DL_未使用ﾊﾟﾀｰﾝ].[利用ﾕｰｻﾞID] = ?"
	Call xParameterList.AddVarchar(apstrLogonUserId,8)				'ﾛｸﾞｲﾝﾕｰｻﾞID
	xStr = xStr & " WHERE"
	xStr = xStr & " [M_仕入実績DLﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝCD] = ?"
	Call xParameterList.AddNumeric(vPatternCd,5,0)					'ﾊﾟﾀｰﾝCD

    'INSERT実行
    If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertPatternWork(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apstrMessage = MSG_ERR001
		Set xParameterList = Nothing
	    Exit Function
    End If
    Set xParameterList = Nothing

	afInsertPatternWork = True
End Function

Function afGetFormatKbn(ByVal vViewTbl, ByVal vViewColName, ByRef rFormatType)
'************************************************************************
'*  関数名      : Function afGetFormatKbn
'*  機能概要    : フォーマット形式区分取得
'*  引数        : ByVal 対象Viewﾃｰﾌﾞﾙ名
'*              : ByVal 対象View項目名
'*              : ByRef フォーマット形式区分
'*  備考        :
'*  更新履歴    : Rev 14.12.3   新規作成 by 末永
'*              : Rev 16.6.15   No.16_007 ホンダ開発(#208) バグ修正 by 吉村
'************************************************************************
	Dim xParameterList
	Dim xSql
	
	afGetFormatKbn = False
	
	Set xParameterList = New ParameterList
	xSql = " SELECT [項目型] "
	xSql = xSql & " FROM [M_DL項目設定] WITH(NOLOCK)"
	xSql = xSql & " WHERE [ﾃｰﾌﾞﾙ名] = ?"
	xSql = xSql & " AND [項目名] = ?"	
	
	Call xParameterList.AddVarchar(vViewTbl,50)			'<ﾃｰﾌﾞﾙ名, varchar(50),>
	Call xParameterList.AddVarchar(vViewColName,30)		'<項目名, varchar(30),>
	
	Select Case cfGetSearchData_Param(xSql, xParameterList, rFormatType, "afGetFormatKbn(pattern_vbs.asp)", Session("PROCID"), apblnConst_DebugMode)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		rFormatType = 99
	Case Else
		'SQL_SUCCESS
	End Select
	Set xParameterList = Nothing
		    
    afGetFormatKbn = True	
End Function

Function afGetHacchuKihonMasterInfo()
'************************************************************************
'*	関数名			: Function afGetHacchuKihonMasterInfo
'*	機能概要		: 発注基本マスタの情報を取得
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 15.4.15  新規作成 by 末永
'************************************************************************  
	Dim xSql
	Dim xParameterList
	Dim xResultTbl()
	Dim xRcdCnt
	
	afGetHacchuKihonMasterInfo = False
	
	Set xParameterList = New ParameterList	
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [食材特殊フォーマット使用フラグ]"
	xSql = xSql & ",[納品先使用フラグ]"
	xSql = xSql & " FROM M_発注基本"
	xSql = xSql & " WHERE 企業CD = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)			'ﾛｸﾞｲﾝ企業CD
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xRcdCnt, xResultTbl, "afGetHacchuKihonMasterInfo(pattern_vbs.asp)", Session("PROCID"), apblnConst_DebugMode)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		apShokuzaiFormatShiyouFlg = 0
		apNouhinsakiShiyouFlg = 0
	Case Else
		'SQL_SUCCESS
		apShokuzaiFormatShiyouFlg = CLng(xResultTbl(0,0))
		apNouhinsakiShiyouFlg = CLng(xResultTbl(1,0))
	End Select
	Set xParameterList = Nothing

	afGetHacchuKihonMasterInfo = True
		
End Function

Sub asUpdateUseDLConfigALL()
'************************************************************************
'*	関数名			: Sub asUpdateUseDLConfigALL
'*	機能概要		: DL使用一括更新処理
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 15.8.7  出力項目選択レイヤ追加 by 末永
'************************************************************************
	Dim xParameterList
	Dim xRcdCount
	Dim xIdx
	
	Set xParameterList = New ParameterList
	
	objConn.BeginTrans
		
	xStr = "DELETE FROM M_仕入実績DL_未使用ﾊﾟﾀｰﾝ"
	xStr = xStr & " WHERE 企業CD = ?"
	xStr = xStr & " AND 店舗CD = ?"
	xStr = xStr & " AND 利用ﾕｰｻﾞID = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)			'ﾛｸﾞｲﾝ企業CD
	Call xParameterList.AddNumeric(aplngLogonTenpoCd,4,0)			'ﾛｸﾞｲﾝ店舗CD
	Call xParameterList.AddVarchar(apstrLogonUserId,8)				'ﾛｸﾞｲﾝﾕｰｻﾞID

    'DELETE実行
    If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afUpdateUseDLConfig(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apstrMessage = "ダウンロード使用設定の一括更新ができませんでした。"
		objConn.RollbackTrans
		Set xParameterList = Nothing
	    Exit Sub
    End If
	xParameterList.Clear()

	For xIdx = 0 To Request("hidPatternListCnt") - 1
		If Request("chkUseDownload_" & xIdx) <> "1" Then
			xStr = "INSERT INTO M_仕入実績DL_未使用ﾊﾟﾀｰﾝ ("
			xStr = xStr & " ﾊﾟﾀｰﾝCD"
			xStr = xStr & ",企業CD"
			xStr = xStr & ",店舗CD"
			xStr = xStr & ",利用ﾕｰｻﾞID"
			xStr = xStr & ",ﾕｰｻﾞID"
			xStr = xStr & ",更新日付"
			xStr = xStr & ")"
			xStr = xStr & "VALUES ("
			xStr = xStr & " ?"
			Call xParameterList.AddNumeric(Request("hidPatternCd_" & xIdx),5,0)
			xStr = xStr & ",?"
			Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)			'ﾛｸﾞｲﾝ企業CD	
			xStr = xStr & ",?"
			Call xParameterList.AddNumeric(aplngLogonTenpoCd,4,0)			'ﾛｸﾞｲﾝ店舗CD
			xStr = xStr & ",?"
			Call xParameterList.AddVarchar(apstrLogonUserId,8)				'利用ﾕｰｻﾞID
			xStr = xStr & ",?"
			Call xParameterList.AddVarchar(apstrLogonUserId,8)				'ﾕｰｻﾞID
			xStr = xStr & ",?"
			Call xParameterList.AddVarchar(cfSetDateTime(),19)				'更新日付
			xStr = xStr & ")"
			'INSERT実行
			If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afUpdateUseDLConfig(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
				apstrMessage = "ダウンロード使用設定の一括更新ができませんでした。"
				objConn.RollbackTrans
				Set xParameterList = Nothing
				Exit Sub
			End If
			xParameterList.Clear()
		End If

	Next

	objConn.CommitTrans
	
	Set xParameterList = Nothing
	
	apstrMessage = "ダウンロード使用設定の一括更新が完了しました。"

End Sub

Function afUpdateUseDownloadConfig(ByVal vPatternCd)
'************************************************************************
'*	関数名			: Sub afUpdateUseDownloadConfig
'*	機能概要		: M_仕入実績DL_未使用ﾊﾟﾀｰﾝ更新処理
'*	引数			: ByVal vPatternCd：ﾊﾟﾀｰﾝCD(IN)
'*	備考			:
'*  更新履歴		: Rev 15.8.7  出力項目選択レイヤ追加 by 末永
'************************************************************************
	Dim xParameterList
	Dim xRcdCount

	afUpdateUseDownloadConfig = False

	Set xParameterList = New ParameterList

	If Request("rdoUseDownload") = "0" Then

		'M_仕入実績DL_未使用ﾊﾟﾀｰﾝ登録
		xStr = "INSERT INTO M_仕入実績DL_未使用ﾊﾟﾀｰﾝ ("
		xStr = xStr & " ﾊﾟﾀｰﾝCD"
		xStr = xStr & ",企業CD"
		xStr = xStr & ",店舗CD"
		xStr = xStr & ",利用ﾕｰｻﾞID"
		xStr = xStr & ",ﾕｰｻﾞID"
		xStr = xStr & ",更新日付"
		xStr = xStr & ")"
		xStr = xStr & "VALUES ("
		xStr = xStr & " ?"
		Call xParameterList.AddNumeric(vPatternCd,5,0)
		xStr = xStr & ",?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)			'ﾛｸﾞｲﾝ企業CD	
		xStr = xStr & ",?"
		Call xParameterList.AddNumeric(aplngLogonTenpoCd,4,0)			'ﾛｸﾞｲﾝ店舗CD
		xStr = xStr & ",?"
		Call xParameterList.AddVarchar(apstrLogonUserId,8)				'利用ﾕｰｻﾞID
		xStr = xStr & ",?"
		Call xParameterList.AddVarchar(apstrLogonUserId,8)				'ﾕｰｻﾞID
		xStr = xStr & ",?"
		Call xParameterList.AddVarchar(cfSetDateTime(),19)				'更新日付
		xStr = xStr & ")"
		'INSERT実行
		If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afUpdateUseDLConfig(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			apstrMessage = MSG_ERR001
			Set xParameterList = Nothing
			Exit Function
		End If

	End If
		
	Set xParameterList = Nothing


	afUpdateUseDownloadConfig = True

End Function

Sub asErrorLogTxt(ByVal vMessage)
'************************************************************************
'*	関数名			: Sub asErrorLogTxt
'*	機能概要		: エラーログ
'*	引数			: vMessage：メッセージ
'*	備考			:
'*	更新履歴		: Rev 14.12.3  新規作成 by 末永
'************************************************************************
	Call csOutputLogTxt(err.number, vMessage, "Error", Session("PROCID"))
End Sub

Sub asOutputDebugModeLogMessage(ByVal vMessage)
'************************************************************************
'*	関数名			: Sub asOutputDebugModeSqlLogTxt
'*	機能概要		: デバッグログ
'*	引数			: vMessage：メッセージ
'*	備考			:
'*	更新履歴		: Rev 14.12.3  新規作成 by 末永
'************************************************************************
	If apblnConst_DebugMode Then
		Call csOutputLogTxt(err.number, vMessage, "Debug", Session("PROCID"))
	End If
End Sub

Function afCompareToDisabled(vValue1, vValue2)
'************************************************************************
'*  関数名      : Function cfCompareToChecked
'*  機能概要    : 二つの値を比較して"disabled"または""を返却する
'*              : ラジオボタン、チェックボックス用です
'*  引数        : vValue1:値1
'*              : vValue2:値2
'*  戻り値      : "checked"または""
'*  備考        :
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
'************************************************************************
	afCompareToDisabled = cfIIf(CStr(vValue1) = CStr(vValue2), "disabled", "")
End Function

Function TimeDiff(ByVal a, ByVal b)
    Dim x
    If b >= a Then
        x = b - a
    Else
        x = (86400 - a) + b ' 真夜中の0時を跨いだときの対処
    End If
    TimeDiff = x
End Function
%>
