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
    Dim apblnSakiireSakidashiFlg    '先入先出法確認用フラグ
	Dim apOutputConfigListTbl()		'定期出力設定リスト
	Dim apOutputConfigListFlg		'定期出力設定存在フラグ

	Dim apConvertKbnListTbl()		'M_在庫変換区分表データ
	Dim apConvertKbnListCnt			'M_在庫変換区分表データ件数
	Dim apFormatTextList2Tbl()		'フォーマット形式(日付)リスト
	Dim apFormatTextList2Cnt		'フォーマット形式(日付)数
	Dim apFormatTextList4Tbl()		'フォーマット形式(コード)リスト
	Dim apFormatTextList4Cnt		'フォーマット形式(コード)数
	Dim apFormatTextList5Tbl()		'フォーマット形式(日付)リスト
	Dim apFormatTextList5Cnt		'フォーマット形式(日付)数
	Dim apViewName					'対象Viewﾃｰﾌﾞﾙ名

	
	
Sub asInitialize_Pattern()
'************************************************************************
'*  関数名      : Sub asInitialize_Pattern()
'*  機能概要    : パターン設定画面の初期処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.10.22  新規作成 by 末永
'************************************************************************
	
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
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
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
		If Not (afDeletePatternInfoData()) Then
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

	End Select
	
	'パターンリスト取得
	Call afGetPatternList(apPatternListTbl, apPatternListCnt)
	
End Sub

Sub asMainLogic_ChoiceColumn()
'************************************************************************
'*	関数名			: Sub asMainLogic_ChoiceColumn
'*	機能概要		: 項目選択画面用の処理(ステップ2)
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'*                  : Rev 23.8.17   No.281  在庫単価計算方法に年別総平均法を追加（s-1110）by 鷺山
'************************************************************************

	apPatternCd = Request("hidPatternCd")
	apstrSessionId = Session.SessionId
	apstrCreateDate = Request("hidCreateDate")	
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

    '先入先出法の存在確認
    If Not(afChkSakiireSakidashiExist()) Then
	    Exit Sub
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
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'*                  : Rev 23.8.17   No.281  在庫単価計算方法に年別総平均法を追加（s-1110）by 鷺山
'************************************************************************

	apstrSessionId = Session.SessionId
	apstrCreateDate = Request("hidCreateDate")
	
	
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
    
    '先入先出法の存在確認
    If Not(afChkSakiireSakidashiExist()) Then
	    Exit Sub
    End If

    'パターン情報の取得
    If Not(afGetPatternInfoData(apPatternInfoTbl, apPatternInfoCnt,apViewName)) Then
	    Exit Sub
    End If	
	'パターン詳細ワークリストの取得
	If Not(afGetWorkPatternDetailList(apPatternDetailListTbl, apPatternDetailListCnt)) Then
		Exit Sub
	End If
	'在庫変換区分リストの取得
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
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'************************************************************************
	apstrSessionId = Session.SessionId
	apstrCreateDate = Request("hidCreateDate")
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
End Sub


Sub asMainLogic_ConfigCondition()
'************************************************************************
'*	関数名			: Sub asMainLogic_ConfigCondition
'*	機能概要		: 検索条件設定の処理(ステップ5)
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'************************************************************************
	apstrSessionId = Session.SessionId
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

	'棚卸実施区分取得
	If Not afIsExistZaikoList(aplngLogonKigyoCd) Then
	    Exit Sub
	End If	
	    
	'検索条件ワークリストの取得
	If Not(afGetWorkSearchConfigList(apSearchConfigListTbl,apSearchConfigListFlg)) Then
		Exit Sub
	End If

    apblnShowUpdateBtn = True
End Sub

Function afInsertData()
'************************************************************************
'*	関数名			: Function asMainLogic_ConfigCondition
'*	機能概要		: 編集、複写、新規登録時のデータ登録処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'************************************************************************
	
	afInsertData = False

	apstrSessionId = Session.SessionId
	apstrCreateDate = Request("hidCreateDate")
			
	'検索条件のワーク登録
	If Not afInsertWorkPatternSearchData Then
		Exit Function
	End If

	objConn.BeginTrans
	
	If Request("hidPatternShoriMode") = 1 Then
		'全てのマスタからパターン設定を削除
		If Not(afDeletePatternInfoData()) Then
			objConn.RollbackTrans
			Exit Function
		End If	
		'パターンCDの取得
		apPatternCd = Request("hidPatternCd")	
	Else
		'パターンCDの取得
		If Not(afGetPatternCd(apPatternCd)) Then
			objConn.RollbackTrans
			Exit Function
		End If	
	End If	
	'在庫DLﾊﾟﾀｰﾝデータの登録
	If Not(afInsertPatternData(apPatternCd)) Then
		objConn.RollbackTrans
		Exit Function
	End If
	
	
	'在庫DLﾊﾟﾀｰﾝ詳細データの登録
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
	
	afInsertData = True
	
End Function

Function afGetPatternCd(ByRef rValue)
'************************************************************************
'*	関数名			: Function afGetPatternCd
'*	機能概要		: 新規パターンCDの取得処理
'*	引数			: ByRef rValue：：ﾊﾟﾀｰﾝCD(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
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
	xStr = xStr & " M_在庫DLﾊﾟﾀｰﾝ WITH(ROWLOCK)"
	xStr = xStr & " ORDER BY [ﾊﾟﾀｰﾝCD]"

	
	Select Case cfMkArraySearchData_Param(xStr, xParameterList, xListCnt, xListTbl, "afGetPatternCd(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		Exit Function
	Case SQL_DATA_NONE
		rValue = 1
	Case Else
		'SQL_SUCCESS
		rValue = 1
		For xIdx = 0 To UBound(xListTbl, 2)
			If CInt(rValue) < CInt(xListTbl(0, xIdx)) Then
				Exit For
			Else
				rValue = CInt(xListTbl(0, xIdx)) + 1
			End If
		Next
	End Select
	
	afGetPatternCd = True
	
End Function

Function afInsertPatternData(ByVal vPatternCd)
'************************************************************************
'*	関数名			: Function afInsertPatternData
'*	機能概要		: 在庫DLﾊﾟﾀｰﾝデータのマスタ登録処理
'*	引数			: ByVal vPatternCd：ﾊﾟﾀｰﾝCD(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			: ワークを元に追加
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'************************************************************************
Dim xParameterList
Dim xRcdCount
Dim xIdx
	
	afInsertPatternData = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xStr = "INSERT INTO [M_在庫DLﾊﾟﾀｰﾝ]"
	xStr = xStr & "([ﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[ﾊﾟﾀｰﾝ名称]"
	xStr = xStr & ",[ﾃﾞｰﾀ種別]"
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
	xStr = xStr & ",[ﾚｼﾋﾟ展開区分]"
	xStr = xStr & ",[対象Viewﾃｰﾌﾞﾙ名]"
	xStr = xStr & ",[対象期間項目名]"
	xStr = xStr & ",[説明]"
	xStr = xStr & ",[画面表示ﾌﾗｸﾞ]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付])"
	xStr = xStr & " SELECT "
	xStr = xStr & vPatternCd
	xStr = xStr & ",[ﾊﾟﾀｰﾝ名称]"
	xStr = xStr & ",[ﾃﾞｰﾀ種別]"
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
	xStr = xStr & ",[ﾚｼﾋﾟ展開区分]"
	xStr = xStr & ",[対象Viewﾃｰﾌﾞﾙ名]"
	xStr = xStr & ",[対象期間項目名]"
	xStr = xStr & ",[説明]"
	xStr = xStr & ",[画面表示ﾌﾗｸﾞ]"
	xStr = xStr & ",'" & apstrLogonUserId & "'"
	xStr = xStr & ",'" & cfSetDatetime() & "'"
	xStr = xStr & " FROM WM_在庫DLﾊﾟﾀｰﾝ "
	xStr = xStr & " WHERE [SESSIONID] = ?"
	xStr = xStr & " AND	[作成日時] = ?"
	xStr = xStr & " AND	[サーバー名] = ?"
	Call xParameterList.AddVarchar(Session.SessionID,20)       'SESSIONID
	Call xParameterList.AddVarchar(Request("hidCreateDate"),19)'作成日時
	Call xParameterList.AddVarchar(cfGetServerName(),20)'サーバー名		
	
	'INSERT実行
    If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertPatternData(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apstrMessage = MSG_ERR001	    
	    Set xParameterList = Nothing
	    Exit Function
    End If
    Set xParameterList = Nothing  
	
	afInsertPatternData = True
	
End Function

Function afInsertPatternDetailList(ByVal vPatternCd)
'************************************************************************
'*	関数名			: Function afInsertPatternDetailList
'*	機能概要		: 在庫DLﾊﾟﾀｰﾝ詳細データのマスタ登録処理
'*	引数			: ByVal vPatternCd：ﾊﾟﾀｰﾝCD(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			: ワークを元に追加
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'************************************************************************
Dim xParameterList
Dim xRcdCount
Dim xIdx
	
	afInsertPatternDetailList = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xStr = "INSERT INTO [M_在庫DLﾊﾟﾀｰﾝ詳細]"
	xStr = xStr & "([ﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[項目CD]"
	xStr = xStr & ",[ﾍｯﾀﾞ項目名]"
	xStr = xStr & ",[対象View項目名]"
	xStr = xStr & ",[項目型]"
	xStr = xStr & ",[固定出力区分]"
	xStr = xStr & ",[固定出力内容]"
	xStr = xStr & ",[出力桁数]"
	xStr = xStr & ",[出力小数点桁数]"
	xStr = xStr & ",[出力ﾌｫｰﾏｯﾄ]"
	xStr = xStr & ",[変換区分]"
	xStr = xStr & ",[集計対象ﾌﾗｸﾞ]"
	xStr = xStr & ",[端数処理表示ﾌﾗｸﾞ]"
	xStr = xStr & ",[端数処理桁数]"
	xStr = xStr & ",[端数処理区分]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付])"
	xStr = xStr & " SELECT "
	xStr = xStr & vPatternCd
	xStr = xStr & ",[項目CD]"
	xStr = xStr & ",[ﾍｯﾀﾞ項目名]"
	xStr = xStr & ",[対象View項目名]"
	xStr = xStr & ",[項目型]"
	xStr = xStr & ",[固定出力区分]"
	xStr = xStr & ",[固定出力内容]"
	xStr = xStr & ",[出力桁数]"
	xStr = xStr & ",[出力小数点桁数]"
	xStr = xStr & ",[出力ﾌｫｰﾏｯﾄ]"
	xStr = xStr & ",[変換区分]"
	xStr = xStr & ",[集計対象]"
	xStr = xStr & ",[端数処理表示ﾌﾗｸﾞ]"
	xStr = xStr & ",[端数処理桁数]"
	xStr = xStr & ",[端数処理区分]"
	xStr = xStr & ",'" & apstrLogonUserId & "'"
	xStr = xStr & ",'" & cfSetDateTime() & "'"
	xStr = xStr & " FROM"
	xStr = xStr & " [WM_在庫DLﾊﾟﾀｰﾝ詳細]"
	xStr = xStr & " WHERE [SESSIONID] = ?"
	xStr = xStr & " AND [作成日時] = ?"
	xStr = xStr & " AND	[サーバー名] = ?"
	Call xParameterList.AddVarchar(Session.SessionID,20)		'SESSIONID
	Call xParameterList.AddVarchar(Request("hidCreateDate"),19)	'作成日時	
	Call xParameterList.AddVarchar(cfGetServerName(),20)		'サーバー名	
	'INSERT実行
    If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertPatternDetailList(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apstrMessage = MSG_ERR001	    
		Set xParameterList = Nothing
		Exit Function
    End If
    Set xParameterList = Nothing  
	
	afInsertPatternDetailList = True
	
End Function

Function afInsertPatternOutputConfig(ByVal vPatternCd)
'************************************************************************
'*	関数名			: Function afInsertPatternDetailList
'*	機能概要		: 在庫DLﾊﾟﾀｰﾝ定期出力設定データのマスタ登録処理
'*	引数			: ByVal vPatternCd：ﾊﾟﾀｰﾝCD(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			: ワークを元に追加
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'************************************************************************
Dim xParameterList
Dim xRcdCount
Dim xIdx
	
	afInsertPatternOutputConfig = False

	Set xParameterList = New ParameterList
	'SQL文
	xStr = "INSERT INTO [M_在庫DLﾊﾟﾀｰﾝ定期出力設定]"
	xStr = xStr & "([ﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[出力間隔区分]"
	xStr = xStr & ",[毎月出力日]"
	xStr = xStr & ",[毎週出力曜日]"
	xStr = xStr & ",[出力時間]"
	xStr = xStr & ",[出力対象区分]"
	xStr = xStr & ",[出力対象開始日]"
	xStr = xStr & ",[空ファイル作成フラグ]"
	xStr = xStr & ",[ファイル出力先フォルダパス]"
	xStr = xStr & ",[ファイル名日付付加フラグ]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付])"
	xStr = xStr & " SELECT "
	xStr = xStr & vPatternCd
	xStr = xStr & ",[出力間隔区分]"
	xStr = xStr & ",[毎月出力日]"
	xStr = xStr & ",[毎週出力曜日]"
	xStr = xStr & ",[出力時間]"
	xStr = xStr & ",[出力対象区分]"
	xStr = xStr & ",[出力対象開始日]"
	xStr = xStr & ",[空ファイル作成フラグ]"
	xStr = xStr & ",[ファイル出力先フォルダパス]"
	xStr = xStr & ",[ファイル名日付付加フラグ]"
	xStr = xStr & ",'" & apstrLogonUserId & "'"
	xStr = xStr & ",'" & cfSetDateTime() & "'"
	xStr = xStr & " FROM"
	xStr = xStr & " [WM_在庫DLﾊﾟﾀｰﾝ定期出力設定]"
	xStr = xStr & " WHERE [SESSIONID] = ?"
	xStr = xStr & " AND [作成日時] = ?"
	xStr = xStr & " AND	[サーバー名] = ?"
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

Sub afGetPatternList(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Sub afGetPatternList
'*	機能概要		: パターンリストの取得処理
'*	引数			: ByRef rListTbl：リストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'************************************************************************

	Dim xParameterList

	Set xParameterList = New ParameterList	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " M_在庫DLﾊﾟﾀｰﾝ.ﾕｰｻﾞID"
	xStr = xStr & ",M_在庫DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD"
	xStr = xStr & ",M_在庫DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ名称"
    xStr = xStr & ",M_在庫DLﾊﾟﾀｰﾝ.説明"
	xStr = xStr & " FROM"
	xStr = xStr & " M_在庫DLﾊﾟﾀｰﾝ"    
	xStr = xStr & " WHERE ﾃﾞｰﾀ種別 = ?"
	xStr = xStr & " AND 企業CD = ?"
	xStr = xStr & " AND 店舗CD IN(0,?)"
	xStr = xStr & " AND 特定ﾕｰｻﾞID IN('',?)"
	xStr = xStr & " AND 画面表示ﾌﾗｸﾞ = 1"
	xStr = xStr & " ORDER BY"
	xStr = xStr & " M_在庫DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ名称"
	xStr = xStr & ",M_在庫DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD"
	Call xParameterList.AddNumeric(Request("hidDataType"),8,0)   'データ種別
	Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)   '企業CD
    Call xParameterList.AddNumeric(aplngLogonTenpoCd,4,0)   '店舗CD
    Call xParameterList.AddVarChar(apstrLogonUserId,8)      '特定ﾕｰｻﾞID	
	
	Select Case cfMkArraySearchData_Param(xStr, xParameterList, rListCnt, rListTbl, "afGetPatternList(pattern_vbs.asp)", Session("PROCID"), apblnConst_DebugMode)
	Case SQL_NG
		apstrMessage = MSG_ERR001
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
'*	関数名			: Function afInsertPatternInfoWorkData
'*	機能概要		: パターン情報のワークテーブル登録処理(マスタから)
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'************************************************************************
    Dim xParameterList
    Dim xRcdCount

    afInsertPatternInfoWorkData = False
    
    Set xParameterList = New ParameterList
    
    If Request("hidPatternShoriMode") = 4 Then
        xStr = " SELECT [ﾊﾟﾀｰﾝCD]"
        xStr = xStr & " FROM [M_在庫DLﾊﾟﾀｰﾝ]"
        xStr = xStr & " WHERE ﾃﾞｰﾀ種別 = ?"
        xStr = xStr & "   AND 企業CD = 0"
        Call xParameterList.AddNumeric(Request("rdoDataType"),1,0)      'ﾃﾞｰﾀ種別
        
	    Select Case cfGetSearchData_Param(xStr, xParameterList, apPatternCd, "afGetPatternList(pattern_vbs.asp)", Session("PROCID"), apblnConst_DebugMode)
	    Case SQL_NG
		    apstrMessage = MSG_ERR001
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
    'WM_在庫DLﾊﾟﾀｰﾝ登録
    xStr = "INSERT INTO [WM_在庫DLﾊﾟﾀｰﾝ]"
    xStr = xStr & "([SESSIONID]"
    xStr = xStr & ",[作成日時]"
    xStr = xStr & ",[サーバー名]"
    xStr = xStr & ",[ﾊﾟﾀｰﾝCD]"
    xStr = xStr & ",[ﾃﾞｰﾀ種別]"
    xStr = xStr & ",[機能区分]"
    xStr = xStr & ",[企業CD]"
    xStr = xStr & ",[店舗CD]"
    xStr = xStr & ",[特定ﾕｰｻﾞID]"
    xStr = xStr & ",[出力形式]"
    xStr = xStr & ",[圧縮形式]"
    xStr = xStr & ",[ﾍｯﾀﾞ出力有無]"
    xStr = xStr & ",[表示順]"
    xStr = xStr & ",[DL対象]"
    xStr = xStr & ",[ﾚｼﾋﾟ展開区分]"
    xStr = xStr & ",[対象Viewﾃｰﾌﾞﾙ名]"
    xStr = xStr & ",[対象期間項目名]"
	xStr = xStr & ",[ﾊﾟﾀｰﾝ名称]"
	xStr = xStr & ",[DLﾌｧｲﾙ名]"
	xStr = xStr & ",[説明])"
    xStr = xStr & " SELECT "
 	xStr = xStr & " '" & Session.SessionID & "'"
	xStr = xStr & ",'" & Request("hidCreateDate") & "'"
	xStr = xStr & ",'" & cfGetServerName() & "'"	
	xStr = xStr & ",[ﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[ﾃﾞｰﾀ種別]"
    xStr = xStr & "," & Right(Session("PROCID"),1)
    xStr = xStr & "," & aplngLogonKigyoCd
    xStr = xStr & ",[店舗CD]"
    xStr = xStr & ",[特定ﾕｰｻﾞID]"
    xStr = xStr & ",[出力形式]"
    xStr = xStr & ",[圧縮形式]"
    xStr = xStr & ",[ﾍｯﾀﾞ出力有無]"
    xStr = xStr & ",[表示順]"
    xStr = xStr & ",[DL対象]"
    xStr = xStr & ",[ﾚｼﾋﾟ展開区分]"
	xStr = xStr & ",[対象Viewﾃｰﾌﾞﾙ名]"
	xStr = xStr & ",[対象期間項目名]"
	If Request("hidPatternShoriMode") = 4 Then
		xStr = xStr & ",''"
		xStr = xStr & ",''"
		xStr = xStr & ",''"
	Else	
		xStr = xStr & ",[ﾊﾟﾀｰﾝ名称]"
		xStr = xStr & ",[DLﾌｧｲﾙ名]"
		xStr = xStr & ",[説明]"
	End If	
	xStr = xStr & " FROM [M_在庫DLﾊﾟﾀｰﾝ]"
	xStr = xStr & " WHERE"
	xStr = xStr & " ﾊﾟﾀｰﾝCD = ?"
    Call xParameterList.AddNumeric(apPatternCd,5,0)     'ﾊﾟﾀｰﾝCD
    'INSERT実行
    If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertPatternInfoWorkData(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apstrMessage = MSG_ERR001
		Set xParameterList = Nothing
	    Exit Function
    End If
    xParameterList.Clear()
    
    'WM_在庫DLﾊﾟﾀｰﾝ詳細登録
	xStr = "INSERT INTO [WM_在庫DLﾊﾟﾀｰﾝ詳細]"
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
	xStr = xStr & ",[端数処理区分])"

	xStr = xStr & "SELECT"
	xStr = xStr & " '" & Session.SessionID & "'"
	xStr = xStr & ",'" & Request("hidCreateDate") & "'"
	xStr = xStr & ",'" & cfGetServerName() & "'"
	xStr = xStr & ",[項目CD]"
	xStr = xStr & ",[項目CD]"
	xStr = xStr & ",[ﾍｯﾀﾞ項目名]"
	xStr = xStr & ",[対象View項目名]"
	xStr = xStr & ",[M_在庫DLﾊﾟﾀｰﾝ詳細].[項目型]"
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
	xStr = xStr & " FROM [M_在庫DLﾊﾟﾀｰﾝ詳細]"
	xStr = xStr & " LEFT JOIN [M_在庫DLﾊﾟﾀｰﾝ]"
	xStr = xStr & " ON [M_在庫DLﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝCD] = [M_在庫DLﾊﾟﾀｰﾝ詳細].[ﾊﾟﾀｰﾝCD]"
	xStr = xStr & " LEFT JOIN sys.objects"
	xStr = xStr & " ON sys.objects.name = [M_在庫DLﾊﾟﾀｰﾝ].[対象Viewﾃｰﾌﾞﾙ名]"
	xStr = xStr & " LEFT JOIN sys.columns"
	xStr = xStr & " ON sys.columns.object_id = sys.objects.object_id"
	xStr = xStr & " AND sys.columns.name = [M_在庫DLﾊﾟﾀｰﾝ詳細].[対象View項目名]"	
	xStr = xStr & " LEFT JOIN [M_DL項目設定]"
	xStr = xStr & " ON [M_DL項目設定].[ﾃｰﾌﾞﾙ名] = [M_在庫DLﾊﾟﾀｰﾝ].[対象Viewﾃｰﾌﾞﾙ名]"
	xStr = xStr & " AND [M_DL項目設定].[項目名] = [M_在庫DLﾊﾟﾀｰﾝ詳細].[対象View項目名]"
	xStr = xStr & " WHERE [M_在庫DLﾊﾟﾀｰﾝ詳細].[ﾊﾟﾀｰﾝCD] = ?"    
    Call xParameterList.AddNumeric(apPatternCd,5,0)       'ﾊﾟﾀｰﾝCD
    
    'INSERT実行
    If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertPatternInfoWorkData(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apstrMessage = MSG_ERR001
		Set xParameterList = Nothing
		Exit Function
    End If
    
    xParameterList.Clear()
    
    If Request("hidPatternShoriMode") = "1" Or Request("hidPatternShoriMode") = "2" Then
		'編集、複写押下時
		'WM_在庫DLﾊﾟﾀｰﾝ定期出力設定登録
		xStr = " INSERT INTO [WM_在庫DLﾊﾟﾀｰﾝ定期出力設定]"
		xStr = xStr & "([SESSIONID]"
		xStr = xStr & ",[作成日時]"
		xStr = xStr & ",[サーバー名]"
		xStr = xStr & ",[出力間隔区分]"
		xStr = xStr & ",[毎月出力日]"
		xStr = xStr & ",[毎週出力曜日]"
		xStr = xStr & ",[出力時間]"
		xStr = xStr & ",[出力対象区分]"
		xStr = xStr & ",[出力対象開始日]"
		xStr = xStr & ",[ファイル出力先フォルダパス]"
		xStr = xStr & ",[空ファイル作成フラグ]"
		xStr = xStr & ",[ファイル名日付付加フラグ])"
		xStr = xStr & " SELECT "
		xStr = xStr & " '" & Session.SessionID & "'"
		xStr = xStr & ",'" & Request("hidCreateDate") & "'"
		xStr = xStr & ",'" & cfGetServerName() & "'"	
		xStr = xStr & ",[出力間隔区分]"	
		xStr = xStr & ",[毎月出力日]"
		xStr = xStr & ",[毎週出力曜日]"
		xStr = xStr & ",[出力時間]"
		xStr = xStr & ",[出力対象区分]"
		xStr = xStr & ",[出力対象開始日]"
		xStr = xStr & ",[ファイル出力先フォルダパス]"
		xStr = xStr & ",[空ファイル作成フラグ]"
		xStr = xStr & ",[ファイル名日付付加フラグ]"
		xStr = xStr & " FROM [M_在庫DLﾊﾟﾀｰﾝ定期出力設定]"
		xStr = xStr & " WHERE "
		xStr = xStr & " ﾊﾟﾀｰﾝCD = ?"
		Call xParameterList.AddNumeric(apPatternCd,5,0)       'ﾊﾟﾀｰﾝCD
		'INSERT実行
		If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertPatternInfoWorkData(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			apstrMessage = MSG_ERR001
			Set xParameterList = Nothing
			Exit Function
		End If

		xParameterList.Clear()
		
		'パターン検索条件設定
		'WG_在庫DL_検索条件登録
		xStr = " INSERT INTO [WG_在庫DL_検索条件]"
		xStr = xStr & "([SESSIONID]"
		xStr = xStr & ",[作成日時]"
		xStr = xStr & ",[サーバー名]"
		xStr = xStr & ",[ﾊﾟﾀｰﾝCD]"
		xStr = xStr & ",[検索実行ﾕｰｻﾞ企業CD]"
		xStr = xStr & ",[機能区分]"
		xStr = xStr & ",[DLﾌｧｲﾙ名]"
		xStr = xStr & ",[圧縮形式]"
		xStr = xStr & ",[ﾚｼﾋﾟ展開区分]"
		xStr = xStr & ",[対象企業CD]"
		xStr = xStr & ",[対象店舗CD]"
		xStr = xStr & ",[対象期間区分]"
		xStr = xStr & ",[対象期間From]"
		xStr = xStr & ",[対象期間To]"
		xStr = xStr & ",[店舗条件反転フラグ_通常]"
		xStr = xStr & ",[店舗条件反転フラグ_振替元]"
		xStr = xStr & ",[店舗条件反転フラグ_振替先]"
		xStr = xStr & ",[振替区分]"
		xStr = xStr & ",[廃棄区分]"
		xStr = xStr & ",[メニューコード区分]"
		xStr = xStr & ",[メニューコードFrom]"
		xStr = xStr & ",[メニューコードTo]"
		xStr = xStr & ",[メニュー名称]"
		xStr = xStr & ",[食材抽出対象区分]"
		xStr = xStr & ",[食材コード区分]"
		xStr = xStr & ",[食材コードFrom]"
		xStr = xStr & ",[食材コードTo]"
		xStr = xStr & ",[食材名称]"
		xStr = xStr & ",[半製品区分]"
		xStr = xStr & ",[検索実行ﾕｰｻﾞID]"
		xStr = xStr & ",[実績ゼロデータ除外フラグ])"
		xStr = xStr & " SELECT "
		xStr = xStr & " '" & Session.SessionID & "'"
		xStr = xStr & ",'" & Request("hidCreateDate") & "'"
		xStr = xStr & ",'" & cfGetServerName() & "'"	
		xStr = xStr & ",[ﾊﾟﾀｰﾝCD]"
		xStr = xStr & ",0"
		xStr = xStr & ",0"
		xStr = xStr & ",''"
		xStr = xStr & ",3"
		xStr = xStr & ",0"
		xStr = xStr & ",[対象企業CD]"
		xStr = xStr & ",[対象店舗CD]"
		xStr = xStr & ",1"
		xStr = xStr & ",''"
		xStr = xStr & ",''"
		xStr = xStr & ",[店舗条件反転フラグ_通常]"
		xStr = xStr & ",[店舗条件反転フラグ_振替元]"
		xStr = xStr & ",[店舗条件反転フラグ_振替先]"
		xStr = xStr & ",[振替区分]"
		xStr = xStr & ",[廃棄区分]"
		xStr = xStr & ",[メニューコード区分]"
		xStr = xStr & ",[メニューコードFrom]"
		xStr = xStr & ",[メニューコードTo]"
		xStr = xStr & ",[メニュー名称]"
		xStr = xStr & ",[食材抽出対象区分]"
		xStr = xStr & ",[食材コード区分]"
		xStr = xStr & ",[食材コードFrom]"
		xStr = xStr & ",[食材コードTo]"
		xStr = xStr & ",[食材名称]"
		xStr = xStr & ",[半製品区分]"
		xStr = xStr & ",[ﾕｰｻﾞID]"		
		xStr = xStr & ",[実績ゼロデータ除外フラグ]"		
		xStr = xStr & " FROM [M_在庫DL_検索条件]"
		xStr = xStr & " WHERE "
		xStr = xStr & " ﾊﾟﾀｰﾝCD = ?"
		Call xParameterList.AddNumeric(apPatternCd,5,0)       'ﾊﾟﾀｰﾝCD
		'INSERT実行
		If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertPatternInfoWorkData(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			apstrMessage = MSG_ERR001
			Set xParameterList = Nothing
			Exit Function
		End If

		xParameterList.Clear()		
		
		'WG_在庫DL_検索条件_選択メニューグループ登録
		xStr = " INSERT INTO [WG_在庫DL_検索条件_選択メニューグループ]"
		xStr = xStr & "([SESSIONID]"
		xStr = xStr & ",[作成日時]"
		xStr = xStr & ",[サーバー名]"
		xStr = xStr & ",[選択企業CD]"
		xStr = xStr & ",[選択業態CD]"
		xStr = xStr & ",[選択メニューグループCD])"
		xStr = xStr & " SELECT "
		xStr = xStr & " '" & Session.SessionID & "'"
		xStr = xStr & ",'" & Request("hidCreateDate") & "'"
		xStr = xStr & ",'" & cfGetServerName() & "'"	
		xStr = xStr & ",[選択企業CD]"
		xStr = xStr & ",[選択業態CD]"
		xStr = xStr & ",[選択メニューグループCD]"
		xStr = xStr & " FROM [M_在庫DL_検索条件_選択メニューグループ]"
		xStr = xStr & " WHERE "
		xStr = xStr & " ﾊﾟﾀｰﾝCD = ?"
		Call xParameterList.AddNumeric(apPatternCd,5,0)       'ﾊﾟﾀｰﾝCD
		'INSERT実行
		If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertPatternInfoWorkData(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			Set xParameterList = Nothing
			Exit Function
		End If

		xParameterList.Clear()				
		
		'WG_在庫DL_検索条件_選択メニュー部門登録
		xStr = " INSERT INTO [WG_在庫DL_検索条件_選択メニュー部門]"
		xStr = xStr & "([SESSIONID]"
		xStr = xStr & ",[作成日時]"
		xStr = xStr & ",[サーバー名]"
		xStr = xStr & ",[選択企業CD]"
		xStr = xStr & ",[選択業態CD]"
		xStr = xStr & ",[選択店舗CD]"
		xStr = xStr & ",[選択メニュー部門CD])"
		xStr = xStr & " SELECT "
		xStr = xStr & " '" & Session.SessionID & "'"
		xStr = xStr & ",'" & Request("hidCreateDate") & "'"
		xStr = xStr & ",'" & cfGetServerName() & "'"	
		xStr = xStr & ",[選択企業CD]"
		xStr = xStr & ",[選択業態CD]"
		xStr = xStr & ",[選択店舗CD]"		
		xStr = xStr & ",[選択メニュー部門CD]"
		xStr = xStr & " FROM [M_在庫DL_検索条件_選択メニュー部門]"
		xStr = xStr & " WHERE "
		xStr = xStr & " ﾊﾟﾀｰﾝCD = ?"
		Call xParameterList.AddNumeric(apPatternCd,5,0)       'ﾊﾟﾀｰﾝCD
		'INSERT実行
		If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertPatternInfoWorkData(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			apstrMessage = MSG_ERR001		
			Set xParameterList = Nothing
			Exit Function
		End If		

		xParameterList.Clear()
		
		'WG_在庫DL_検索条件_選択メニュー分類登録
		xStr = " INSERT INTO [WG_在庫DL_検索条件_選択メニュー分類]"
		xStr = xStr & "([SESSIONID]"
		xStr = xStr & ",[作成日時]"
		xStr = xStr & ",[サーバー名]"
		xStr = xStr & ",[選択企業CD]"
		xStr = xStr & ",[メニュー分類区分]"
		xStr = xStr & ",[選択メニュー分類CD])"
		xStr = xStr & " SELECT "
		xStr = xStr & " '" & Session.SessionID & "'"
		xStr = xStr & ",'" & Request("hidCreateDate") & "'"
		xStr = xStr & ",'" & cfGetServerName() & "'"	
		xStr = xStr & ",[選択企業CD]"
		xStr = xStr & ",[メニュー分類区分]"
		xStr = xStr & ",[選択メニュー分類CD]"
		xStr = xStr & " FROM [M_在庫DL_検索条件_選択メニュー分類]"
		xStr = xStr & " WHERE "
		xStr = xStr & " ﾊﾟﾀｰﾝCD = ?"
		Call xParameterList.AddNumeric(apPatternCd,5,0)       'ﾊﾟﾀｰﾝCD
		'INSERT実行
		If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertPatternInfoWorkData(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			apstrMessage = MSG_ERR001		
			Set xParameterList = Nothing
			Exit Function
		End If		

		xParameterList.Clear()

		'WG_在庫DL_検索条件_選択科目登録
		xStr = " INSERT INTO [WG_在庫DL_検索条件_選択科目]"
		xStr = xStr & "([SESSIONID]"
		xStr = xStr & ",[作成日時]"
		xStr = xStr & ",[サーバー名]"
		xStr = xStr & ",[振替方向区分]"
		xStr = xStr & ",[選択企業CD]"
		xStr = xStr & ",[選択科目CD])"
		xStr = xStr & " SELECT "
		xStr = xStr & " '" & Session.SessionID & "'"
		xStr = xStr & ",'" & Request("hidCreateDate") & "'"
		xStr = xStr & ",'" & cfGetServerName() & "'"	
		xStr = xStr & ",[振替方向区分]"
		xStr = xStr & ",[選択企業CD]"
		xStr = xStr & ",[選択科目CD]"
		xStr = xStr & " FROM [M_在庫DL_検索条件_選択科目]"
		xStr = xStr & " WHERE "
		xStr = xStr & " ﾊﾟﾀｰﾝCD = ?"
		Call xParameterList.AddNumeric(apPatternCd,5,0)       'ﾊﾟﾀｰﾝCD
		'INSERT実行
		If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertPatternInfoWorkData(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			apstrMessage = MSG_ERR001		
			Set xParameterList = Nothing
			Exit Function
		End If		

		xParameterList.Clear()
		
		'WG_在庫DL_検索条件_選択業態登録
		xStr = " INSERT INTO [WG_在庫DL_検索条件_選択業態]"
		xStr = xStr & "([SESSIONID]"
		xStr = xStr & ",[作成日時]"
		xStr = xStr & ",[サーバー名]"
		xStr = xStr & ",[振替方向区分]"
		xStr = xStr & ",[選択企業CD]"
		xStr = xStr & ",[選択業態CD])"
		xStr = xStr & " SELECT "
		xStr = xStr & " '" & Session.SessionID & "'"
		xStr = xStr & ",'" & Request("hidCreateDate") & "'"
		xStr = xStr & ",'" & cfGetServerName() & "'"	
		xStr = xStr & ",[振替方向区分]"
		xStr = xStr & ",[選択企業CD]"
		xStr = xStr & ",[選択業態CD]"
		xStr = xStr & " FROM [M_在庫DL_検索条件_選択業態]"
		xStr = xStr & " WHERE "
		xStr = xStr & " ﾊﾟﾀｰﾝCD = ?"
		Call xParameterList.AddNumeric(apPatternCd,5,0)       'ﾊﾟﾀｰﾝCD
		'INSERT実行
		If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertPatternInfoWorkData(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			apstrMessage = MSG_ERR001		
			Set xParameterList = Nothing
			Exit Function
		End If		

		xParameterList.Clear()

		'WG_在庫DL_検索条件_選択大分類登録
		xStr = " INSERT INTO [WG_在庫DL_検索条件_選択大分類]"
		xStr = xStr & "([SESSIONID]"
		xStr = xStr & ",[作成日時]"
		xStr = xStr & ",[サーバー名]"
		xStr = xStr & ",[選択企業CD]"
		xStr = xStr & ",[選択大分類CD])"
		xStr = xStr & " SELECT "
		xStr = xStr & " '" & Session.SessionID & "'"
		xStr = xStr & ",'" & Request("hidCreateDate") & "'"
		xStr = xStr & ",'" & cfGetServerName() & "'"	
		xStr = xStr & ",[選択企業CD]"
		xStr = xStr & ",[選択大分類CD]"
		xStr = xStr & " FROM [M_在庫DL_検索条件_選択大分類]"
		xStr = xStr & " WHERE "
		xStr = xStr & " ﾊﾟﾀｰﾝCD = ?"
		Call xParameterList.AddNumeric(apPatternCd,5,0)       'ﾊﾟﾀｰﾝCD
		'INSERT実行
		If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertPatternInfoWorkData(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			apstrMessage = MSG_ERR001		
			Set xParameterList = Nothing
			Exit Function
		End If		

		xParameterList.Clear()

		'WG_在庫DL_検索条件_選択地区登録
		xStr = " INSERT INTO [WG_在庫DL_検索条件_選択地区]"
		xStr = xStr & "([SESSIONID]"
		xStr = xStr & ",[作成日時]"
		xStr = xStr & ",[サーバー名]"
		xStr = xStr & ",[振替方向区分]"		
		xStr = xStr & ",[選択企業CD]"
		xStr = xStr & ",[選択地区CD])"
		xStr = xStr & " SELECT "
		xStr = xStr & " '" & Session.SessionID & "'"
		xStr = xStr & ",'" & Request("hidCreateDate") & "'"
		xStr = xStr & ",'" & cfGetServerName() & "'"	
		xStr = xStr & ",[振替方向区分]"		
		xStr = xStr & ",[選択企業CD]"
		xStr = xStr & ",[選択地区CD]"
		xStr = xStr & " FROM [M_在庫DL_検索条件_選択地区]"
		xStr = xStr & " WHERE "
		xStr = xStr & " ﾊﾟﾀｰﾝCD = ?"
		Call xParameterList.AddNumeric(apPatternCd,5,0)       'ﾊﾟﾀｰﾝCD
		'INSERT実行
		If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertPatternInfoWorkData(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			apstrMessage = MSG_ERR001		
			Set xParameterList = Nothing
			Exit Function
		End If		

		xParameterList.Clear()
		
		'WG_在庫DL_検索条件_選択中分類登録
		xStr = " INSERT INTO [WG_在庫DL_検索条件_選択中分類]"
		xStr = xStr & "([SESSIONID]"
		xStr = xStr & ",[作成日時]"
		xStr = xStr & ",[サーバー名]"
		xStr = xStr & ",[選択企業CD]"
		xStr = xStr & ",[選択大分類CD]"
		xStr = xStr & ",[選択中分類CD])"
		xStr = xStr & " SELECT "
		xStr = xStr & " '" & Session.SessionID & "'"
		xStr = xStr & ",'" & Request("hidCreateDate") & "'"
		xStr = xStr & ",'" & cfGetServerName() & "'"			
		xStr = xStr & ",[選択企業CD]"
		xStr = xStr & ",[選択大分類CD]"
		xStr = xStr & ",[選択中分類CD]"
		xStr = xStr & " FROM [M_在庫DL_検索条件_選択中分類]"
		xStr = xStr & " WHERE "
		xStr = xStr & " ﾊﾟﾀｰﾝCD = ?"
		Call xParameterList.AddNumeric(apPatternCd,5,0)       'ﾊﾟﾀｰﾝCD
		'INSERT実行
		If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertPatternInfoWorkData(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			apstrMessage = MSG_ERR001		
			Set xParameterList = Nothing
			Exit Function
		End If		

		xParameterList.Clear()

		'WG_在庫DL_検索条件_選択店舗登録
		xStr = " INSERT INTO [WG_在庫DL_検索条件_選択店舗]"
		xStr = xStr & "([SESSIONID]"
		xStr = xStr & ",[作成日時]"
		xStr = xStr & ",[サーバー名]"
		xStr = xStr & ",[振替方向区分]"		
		xStr = xStr & ",[選択企業CD]"
		xStr = xStr & ",[選択店舗CD])"
		xStr = xStr & " SELECT "
		xStr = xStr & " '" & Session.SessionID & "'"
		xStr = xStr & ",'" & Request("hidCreateDate") & "'"
		xStr = xStr & ",'" & cfGetServerName() & "'"	
		xStr = xStr & ",[振替方向区分]"		
		xStr = xStr & ",[選択企業CD]"
		xStr = xStr & ",[選択店舗CD]"
		xStr = xStr & " FROM [M_在庫DL_検索条件_選択店舗]"
		xStr = xStr & " WHERE "
		xStr = xStr & " ﾊﾟﾀｰﾝCD = ?"
		Call xParameterList.AddNumeric(apPatternCd,5,0)       'ﾊﾟﾀｰﾝCD
		'INSERT実行
		If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertPatternInfoWorkData(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			apstrMessage = MSG_ERR001		
			Set xParameterList = Nothing
			Exit Function
		End If		

		xParameterList.Clear()
		
		'WG_在庫DL_検索条件_選択部門登録
		xStr = " INSERT INTO [WG_在庫DL_検索条件_選択部門]"
		xStr = xStr & "([SESSIONID]"
		xStr = xStr & ",[作成日時]"
		xStr = xStr & ",[サーバー名]"
		xStr = xStr & ",[振替方向区分]"		
		xStr = xStr & ",[選択企業CD]"
		xStr = xStr & ",[選択店舗CD]"
		xStr = xStr & ",[選択部門CD])"
		xStr = xStr & " SELECT "
		xStr = xStr & " '" & Session.SessionID & "'"
		xStr = xStr & ",'" & Request("hidCreateDate") & "'"
		xStr = xStr & ",'" & cfGetServerName() & "'"	
		xStr = xStr & ",[振替方向区分]"		
		xStr = xStr & ",[選択企業CD]"
		xStr = xStr & ",[選択店舗CD]"
		xStr = xStr & ",[選択部門CD]"
		xStr = xStr & " FROM [M_在庫DL_検索条件_選択部門]"
		xStr = xStr & " WHERE "
		xStr = xStr & " ﾊﾟﾀｰﾝCD = ?"
		Call xParameterList.AddNumeric(apPatternCd,5,0)       'ﾊﾟﾀｰﾝCD
		'INSERT実行
		If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertPatternInfoWorkData(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			apstrMessage = MSG_ERR001		
			Set xParameterList = Nothing
			Exit Function
		End If		
		
		xParameterList.Clear()
		
		'WG_在庫DL_検索条件_入力コード
		xStr = " INSERT INTO [WG_在庫DL_検索条件_入力コード]"
		xStr = xStr & "([SESSIONID]"
		xStr = xStr & ",[作成日時]"
		xStr = xStr & ",[サーバー名]"		
		xStr = xStr & ",[コード区分]"
		xStr = xStr & ",[入力コード])"
		xStr = xStr & " SELECT "
		xStr = xStr & " '" & Session.SessionID & "'"
		xStr = xStr & ",'" & Request("hidCreateDate") & "'"
		xStr = xStr & ",'" & cfGetServerName() & "'"			
		xStr = xStr & ",[コード区分]"
		xStr = xStr & ",[入力コード]"
		xStr = xStr & " FROM [M_在庫DL_検索条件_入力コード]"
		xStr = xStr & " WHERE "
		xStr = xStr & " ﾊﾟﾀｰﾝCD = ?"
		Call xParameterList.AddNumeric(apPatternCd,5,0)       'ﾊﾟﾀｰﾝCD
		'INSERT実行
		If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertPatternInfoWorkData(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			apstrMessage = MSG_ERR001		
			Set xParameterList = Nothing
			Exit Function
		End If				

		Set xParameterList = Nothing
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
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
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
	xStr = xStr & ",[ﾚｼﾋﾟ展開区分]"
	xStr = xStr & ",[対象Viewﾃｰﾌﾞﾙ名]"
	xStr = xStr & ",[説明]"
	xStr = xStr & " FROM"
	xStr = xStr & " WM_在庫DLﾊﾟﾀｰﾝ"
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
		rViewName = rListTbl(7, 0)
	End Select	
	
	Set xParameterList = Nothing
	afGetPatternInfoData = True
	
End Function

Function afChkSakiireSakidashiExist()
'************************************************************************
'*	関数名			: Function afGetTankaKubun
'*	機能概要		: M_在庫ｺﾝﾄﾛｰﾙ.単価計算区分=3のデータの存在確認処理
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 23.8.21  新規作成 by 鷺山
'************************************************************************
Dim xStr
Dim xParameterList

	afChkSakiireSakidashiExist = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " 1"
	xStr = xStr & " FROM"
	xStr = xStr & " M_在庫ｺﾝﾄﾛｰﾙ WITH(ROWLOCK)"
	xStr = xStr & " WHERE 企業CD = ?"
    xStr = xStr & " AND 単価計算区分 = 3"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)   '企業CD

	Select Case cfIsExistData_CPT(xStr, xParameterList, "afChkSakiireSakidashiExist(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	    Case SQL_NG
		    apstrMessage = MSG_ERR001
		    Exit Function
	    Case SQL_DATA_NONE
	        apblnSakiireSakidashiFlg = false
	    Case Else
		    'SQL_SUCCESS
            apblnSakiireSakidashiFlg = True
	End Select
	
	afChkSakiireSakidashiExist = True
	
End Function

Function afGetColumnMotoList(ByRef rListTbl(), ByRef rListCnt, ByVal vViewName)
'************************************************************************
'*	関数名			: Function afGetColumnMotoList
'*	機能概要		: 選択元項目リストの取得処理
'*	引数			: ByRef rListTbl：リストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*					: ByVal vViewName：ビュー名(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.10.22 新規作成 by 末永
'*	        		: Rev 19.11.7  No.19_029 棚卸ダウンロードの項目追加(s-929) by 川村
'*                  : Rev 23.8.17   No.281  在庫単価計算方法に年別総平均法を追加（s-1110）by 鷺山
'************************************************************************
	Dim xParameterList
	afGetColumnMotoList = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " TMP.固定値区分"
	xStr = xStr & ",TMP.項目名"
	xStr = xStr & ",TMP.項目型"
	xStr = xStr & ",TMP.column_id"
	xStr = xStr & ",TMP.ﾌｫｰﾏｯﾄ対象"
	xStr = xStr & ",TMP.出力桁数"
	xStr = xStr & ",TMP.出力小数点桁数"
	xStr = xStr & ",TMP.端数処理表示ﾌﾗｸﾞ"
	xStr = xStr & " FROM"
	xStr = xStr & " (SELECT"
	xStr = xStr & " 4 AS 固定値区分"
	xStr = xStr & ",'ダミー項目' AS 項目名"
	xStr = xStr & ",1 AS 項目型"
	xStr = xStr & ",0 AS column_id"
	xStr = xStr & ",1 AS ﾌｫｰﾏｯﾄ対象"
	xStr = xStr & ",0 AS 出力桁数"
	xStr = xStr & ",0 AS 出力小数点桁数"
	xStr = xStr & ",0 AS 端数処理表示ﾌﾗｸﾞ"
	xStr = xStr & " ) AS TMP"
	xStr = xStr & " UNION"
	xStr = xStr & " SELECT"
	xStr = xStr & " 0 AS 固定値区分"
    If apblnSakiireSakidashiFlg = True Then
	    xStr = xStr & ",REPLACE(sys.columns.name, '月別総平均', '先入先出法') AS 項目名"
    ELSE
        xStr = xStr & ",sys.columns.name AS 項目名"
    End If
	xStr = xStr & ",(CASE sys.columns.system_type_id WHEN 60 THEN 0 WHEN 108 THEN 0 ELSE 1 END) AS 項目型" '型情報詳細はsys.types参照
	xStr = xStr & ",sys.columns.column_id"
	xStr = xStr & ",M_DL項目設定.項目型 AS ﾌｫｰﾏｯﾄ対象"
	xStr = xStr & ",M_在庫DLﾊﾟﾀｰﾝ詳細.出力桁数 AS 出力桁数"
	xStr = xStr & ",M_在庫DLﾊﾟﾀｰﾝ詳細.出力小数点桁数 AS 出力小数点桁数"
	xStr = xStr & ",M_在庫DLﾊﾟﾀｰﾝ詳細.端数処理表示ﾌﾗｸﾞ AS 端数処理表示ﾌﾗｸﾞ"
	xStr = xStr & " FROM sys.columns"
	xStr = xStr & " LEFT JOIN sys.objects"
	xStr = xStr & " ON sys.objects.object_id = sys.columns.object_id"
	xStr = xStr & " LEFT JOIN M_DL項目設定"
	xStr = xStr & " ON M_DL項目設定.ﾃｰﾌﾞﾙ名 = sys.objects.name"
	xStr = xStr & " AND M_DL項目設定.項目名 = sys.columns.name"
	xStr = xStr & " LEFT JOIN M_在庫DLﾊﾟﾀｰﾝ詳細"
	xStr = xStr & " ON M_在庫DLﾊﾟﾀｰﾝ詳細.対象View項目名 = sys.columns.name"	
	xStr = xStr & " WHERE sys.objects.name = ?"
    Call xParameterList.AddVarchar(vViewName,50)
	xStr = xStr & " AND sys.columns.name <> 'SESSIONID'"
	xStr = xStr & " AND sys.columns.name <> '作成日時'"
	xStr = xStr & " AND sys.columns.name <> 'ﾕｰｻﾞID'"
    ' 対象Viewﾃｰﾌﾞﾙ名の大元となるパターンCDを参照する。（最初に登録されたパターンCDの想定）
    ' パターン編集などで項目追加する際に、大元に紐づく「出力桁数」「出力小数点桁数」「端数処理表示ﾌﾗｸﾞ」を取得するための考慮。
	xStr = xStr & " AND M_在庫DLﾊﾟﾀｰﾝ詳細.ﾊﾟﾀｰﾝCD = ("
    xStr = xStr & "                       SELECT TOP 1 ﾊﾟﾀｰﾝCD "
    xStr = xStr & "                       FROM M_在庫DLﾊﾟﾀｰﾝ WITH(NOLOCK)"
    xStr = xStr & "                       WHERE 対象Viewﾃｰﾌﾞﾙ名 = ?"
    xStr = xStr & "                       ORDER BY ﾊﾟﾀｰﾝCD"
    xStr = xStr & " )"
    Call xParameterList.AddVarchar(vViewName,50)
	xStr = xStr & " ORDER BY 固定値区分 DESC, column_id"
	
	Select Case cfMkArraySearchData_Param(xStr, xParameterList, rListCnt, rListTbl, "afGetColumnMotoList(pattern_vbs.asp)", Session("PROCID"), apblnConst_DebugMode)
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
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'*                  : Rev 23.8.17   No.281  在庫単価計算方法に年別総平均法を追加（s-1110）by 鷺山
'************************************************************************
	Dim xParameterList
	
	afGetWorkPatternDetailList = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [項目CD]"
	xStr = xStr & ",[wk項目順]"
	xStr = xStr & ",[ﾍｯﾀﾞ項目名]"
    If apblnSakiireSakidashiFlg = True Then
	    xStr = xStr & ",REPLACE([対象View項目名], '月別総平均', '先入先出法') AS [対象View項目名]"
    ELSE
        xStr = xStr & ",[対象View項目名]"
    End If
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
	xStr = xStr & " FROM"
	xStr = xStr & " [WM_在庫DLﾊﾟﾀｰﾝ詳細]"
	xStr = xStr & " WHERE [SESSIONID] = ?"
	xStr = xStr & "   AND [作成日時] = ?"
	xStr = xStr & "   AND [サーバー名] = ?"
	Call xParameterList.AddVarchar(Session.SessionID,20)		'SESSIONID
	Call xParameterList.AddVarchar(Request("hidCreateDate"),19)	'作成日時	
	Call xParameterList.AddVarchar(cfGetServerName(),20)		'サーバー名	
	Select Case cfMkArraySearchData_Param(xStr, xParameterList, rListCnt, rListTbl, "afGetWorkPatternDetailList(pattern_vbs.asp)", Session("PROCID"), apblnConst_DebugMode)
	Case SQL_NG
		apstrMessage = MSG_ERR001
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
'*	更新履歴		: Rev 14.10.22 新規作成 by 末永
'************************************************************************
	Dim xRcdCount
	Dim xParameterList
	afUpdatePatternList = False
	
	Set xParameterList = New ParameterList
	xStr = " UPDATE [WM_在庫DLﾊﾟﾀｰﾝ] SET "
	xStr = xStr & " [ﾊﾟﾀｰﾝ名称] = '" & Request("txtDLPatternName") & "'"
	If Request("rdoDLTarget") = 0 Or Request("rdoDLTarget") = 1 Then
		If Request("rdoDLTarget") = 0 Then
			xStr = xStr & ",[店舗CD] = 0"
		Else
			xStr = xStr & ",[店舗CD] = " & aplngLogonTenpoCd
		End If
		xStr = xStr & ",[特定ﾕｰｻﾞID] = ''"
	Else
		xStr = xStr & ",[店舗CD] = " & aplngLogonTenpoCd
		xStr = xStr & ",[特定ﾕｰｻﾞID] = '" & apstrLogonUserId & "'"
	End If
	xStr = xStr & ",[出力形式] = " & Request("rdoOutputType")
	xStr = xStr & ",[圧縮形式] = " & Request("rdoPressType")
	xStr = xStr & ",[ﾍｯﾀﾞ出力有無] = " & cfNullToZero(Request("chkOutputHeader"))
	xStr = xStr & ",[DL対象] = " & Request("rdoDLTarget")
	xStr = xStr & ",[DLﾌｧｲﾙ名] = '" & Request("txtDLFileName") & "'" 
	xStr = xStr & ",[ﾚｼﾋﾟ展開区分] = " & cfNullToZero(Request("rdoRecipe"))
	xStr = xStr & ",[説明] = '" & Request("txtManual") & "'"
	xStr = xStr & " WHERE [SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & "   AND [作成日時] = '" & apstrCreateDate & "'"
	xStr = xStr & "   AND [サーバー名] = '" & cfGetServerName() & "'"
	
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
'*	更新履歴		: Rev 14.10.22 新規作成 by 末永
'************************************************************************
Dim xParameterList
Dim xSortOrder
Dim xHeadColName
Dim xViewColName
Dim xColType
Dim xColSysType
Dim xColFixType
Dim xColFixValue
Dim xColFormatTarget
Dim xColFormatKbn
Dim xColLength
Dim xColScale
Dim xColHasuFlg
Dim xRecCnt
Dim xIdx
	
	afUpdateWorkPatternDetailList = False
	
	Set xParameterList = New ParameterList
	If CLng(Request("hidPatternDetailListCnt")) > 0 Then
		For xIdx = 0 To CLng(Request("hidPatternDetailListCnt")) - 1
			If Request("hidMeisaiDeleted_" & xIdx) = "1" Then
				'削除する			
				'SQL文
				xStr = "DELETE FROM [WM_在庫DLﾊﾟﾀｰﾝ詳細]"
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
				xHeadColName = cfCheckNullToDefault(Request("txtHeadColName_" & xIdx), "'" & Request("txtHeadColName_" & xIdx) & "'", "NULL")
				xColType = cfNullToZero(Request("selColType_" & xIdx))
				xColFixType = cfNullToZero(Request("hidColFixType_" & xIdx))
				xColFixValue = cfIIf(xColFixType = 0, "NULL", "'" & Request("txtColFixValue_" & xIdx) & "'")
				If Not(afGetFormatKbn(Request("hidViewName"), Request("hidViewColName_" & xIdx), xColFormatKbn)) Then
					Exit Function
				End If 
				'SQL文
				xStr = "UPDATE [WM_在庫DLﾊﾟﾀｰﾝ詳細] SET"
				xStr = xStr & " [wk項目順] = " & xSortOrder
				xStr = xStr & ",[ﾌｫｰﾏｯﾄ形式区分] = " & xColFormatKbn
				If Request("hidStep") <> "3" Then
					xStr = xStr & ",[ﾍｯﾀﾞ項目名] = " & xHeadColName
					xStr = xStr & ",[項目型] = " & xColType
					xStr = xStr & ",[固定出力区分] = " & xColFixType
					xStr = xStr & ",[固定出力内容] = " & xColFixValue
					xStr = xStr & ",[出力桁数] = " & cfNullToZero(Request("txtColLength_" & xIdx))
					xStr = xStr & ",[出力小数点桁数] = " & cfNullToZero(Request("txtColScale_" & xIdx))
					xStr = xStr & ",[出力ﾌｫｰﾏｯﾄ] = " & cfNullToZero(Request("selColFormat_" & xIdx))
					xStr = xStr & ",[集計対象] = " & cfNullToDefault(Request("chkIsSummary_" & xIdx), 0)		
					xStr = xStr & ",[変換区分] = '" & Request("selConvertKbn_" & xIdx) & "'"
					xStr = xStr & ",[端数処理表示ﾌﾗｸﾞ] = " & cfNullToZero(Request("hidFractionFlg_" & xIdx))
					xStr = xStr & ",[端数処理桁数] = " & cfNullToZero(Request("hidFractionKeta_" & xIdx))
					xStr = xStr & ",[端数処理区分] = " & cfNullToZero(Request("hidFractionKbn_" & xIdx))
				End If
				xStr = xStr & " WHERE [SESSIONID] = '" & apstrSessionId & "'"
				xStr = xStr & "   AND [作成日時] = '" & apstrCreateDate & "'"
				xStr = xStr & "   AND [サーバー名] = '" & cfGetServerName() & "'"
				xStr = xStr & "   AND [項目CD] = " & Request("hidColCd_" & xIdx)
				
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
				xColFixValue = cfIIf(xColFixType = 0, "NULL", "''")
				xColFormatTarget = cfNullToZero(Request("hidAddFormatTarget_" & xIdx))
				xColLength = cfNullToZero(Request("hidAddColLength_" & xIdx))
				xColScale = cfNullToZero(Request("hidAddColScale_" & xIdx))
				xColHasuFlg	= cfNullToZero(Request("hidAddHasuFlg_" & xIdx))
				If Not(afGetFormatKbn(Request("hidViewName"), xViewColName, xColFormatKbn)) Then
					Exit Function
				End If
				If IsNumeric(Request("txtAddOrder_" & xIdx)) Then
					xSortOrder = Request("txtAddOrder_" & xIdx)
				Else
					xSortOrder = 999
				End If
				
				'SQL文
				xStr = "INSERT INTO [WM_在庫DLﾊﾟﾀｰﾝ詳細]"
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
				xStr = xStr & ",[端数処理区分])"
				xStr = xStr & "VALUES"
				xStr = xStr & "('" & apstrSessionId & "'"	'<SESSIONID, varchar(20),>
				xStr = xStr & ",'" & apstrCreateDate & "'"	'<作成日時, varchar(19),>
				xStr = xStr & ",'" & cfGetServerName() & "'"'<サーバー名, varchar(20),>
				xStr = xStr & "," & (-1 - xIdx)				'<項目CD, numeric(3,0),>
				xStr = xStr & "," & xSortOrder				'<wk項目順, numeric(6,2),>
				xStr = xStr & ",NULL"						'<ﾍｯﾀﾞ項目名, varchar(30),>
				xStr = xStr & ",'" & xViewColName & "'"		'<対象View項目名, varchar(30),>
				xStr = xStr & "," & xColType				'<項目型, numeric(1,0),>
				xStr = xStr & "," & xColSysType				'<ｼｽﾃﾑ項目型, numeric(1,0),>
				xStr = xStr & "," & xColFixType				'<固定出力区分, numeric(2,0),>
				xStr = xStr & "," & xColFixValue			'<固定出力内容, varchar(30),>
				xStr = xStr & "," & xColLength				'<出力桁数, numeric(4,0),>
				xStr = xStr & "," & xColScale				'<出力小数点桁数, numeric(1,0),>
				xStr = xStr & ",0"							'<出力ﾌｫｰﾏｯﾄ, numeric(2,0),>
				xStr = xStr & ",0"							'<集計対象, numeric(1,0),>
				xStr = xStr & "," & xColFormatKbn			'<ﾌｫｰﾏｯﾄ形式区分, numeric(2,0),>
				xStr = xStr & ",NULL"						'<変換区分, varchar(4),>
				xStr = xStr & "," & xColHasuFlg				'<端数処理表示ﾌﾗｸﾞ, numeric(1,0),>
				xStr = xStr & ",0"							'<端数処理桁数, numeric(1,0),>
				xStr = xStr & ",0)"							'<端数処理区分, numeric(1,0),>
				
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
	xStr = "UPDATE [WM_在庫DLﾊﾟﾀｰﾝ詳細] SET"
	xStr = xStr & " [項目CD] = TMP.項目順"
	xStr = xStr & ",[wk項目順] = TMP.項目順"
	xStr = xStr & " FROM"
	xStr = xStr & " ("
	xStr = xStr & "SELECT"
	xStr = xStr & " RANK() OVER (ORDER BY [wk項目順],[対象View項目名],[項目CD]) 項目順"
	xStr = xStr & ",[SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[項目CD]"
	xStr = xStr & ",[wk項目順]"
	xStr = xStr & ",[サーバー名]"
	xStr = xStr & " FROM [WM_在庫DLﾊﾟﾀｰﾝ詳細]"
	xStr = xStr & " WHERE [SESSIONID] = ?"
	xStr = xStr & " AND [作成日時] = ?"
	xStr = xStr & " AND [サーバー名] = ?"
	xStr = xStr & ") AS TMP"
	xStr = xStr & " WHERE [WM_在庫DLﾊﾟﾀｰﾝ詳細].[SESSIONID] = TMP.[SESSIONID]"
	xStr = xStr & " AND [WM_在庫DLﾊﾟﾀｰﾝ詳細].[作成日時] = TMP.[作成日時]"
	xStr = xStr & " AND [WM_在庫DLﾊﾟﾀｰﾝ詳細].[項目CD] = TMP.[項目CD]"
	xStr = xStr & " AND [WM_在庫DLﾊﾟﾀｰﾝ詳細].[wk項目順] = TMP.[wk項目順]"
	xStr = xStr & " AND [WM_在庫DLﾊﾟﾀｰﾝ詳細].[サーバー名] = TMP.[サーバー名]"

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





Function afDeletePatternInfoData()
'************************************************************************
'*	関数名			: Function afDeletePatternInfoData
'*	機能概要		: M_在庫DLﾊﾟﾀｰﾝ_検索条件_*の削除処理
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'************************************************************************
    Dim xParameterList
    Dim xRcdCount
    Dim xIdx
	Dim xStrTbl(14)
	afDeletePatternInfoData = False
    
    xStrTbl(0)	= " DELETE FROM M_在庫DLﾊﾟﾀｰﾝ                WHERE ﾊﾟﾀｰﾝCD = ?"
    xStrTbl(1)	= " DELETE FROM M_在庫DLﾊﾟﾀｰﾝ詳細            WHERE ﾊﾟﾀｰﾝCD = ?"
    xStrTbl(2)	= " DELETE FROM M_在庫DLﾊﾟﾀｰﾝ定期出力設定    WHERE ﾊﾟﾀｰﾝCD = ?"
    xStrTbl(3)	= " DELETE FROM M_在庫DL_検索条件            WHERE ﾊﾟﾀｰﾝCD = ?"
    xStrTbl(4)	= " DELETE FROM M_在庫DL_検索条件_選択メニューグループ  WHERE ﾊﾟﾀｰﾝCD = ?"
    xStrTbl(5)	= " DELETE FROM M_在庫DL_検索条件_選択メニュー部門      WHERE ﾊﾟﾀｰﾝCD = ?"
    xStrTbl(6)	= " DELETE FROM M_在庫DL_検索条件_選択メニュー分類      WHERE ﾊﾟﾀｰﾝCD = ?"
    xStrTbl(7)	= " DELETE FROM M_在庫DL_検索条件_選択科目   WHERE ﾊﾟﾀｰﾝCD = ?" 
    xStrTbl(8)	= " DELETE FROM M_在庫DL_検索条件_選択業態   WHERE ﾊﾟﾀｰﾝCD = ?"
    xStrTbl(9)	= " DELETE FROM M_在庫DL_検索条件_選択大分類 WHERE ﾊﾟﾀｰﾝCD = ?"
    xStrTbl(10) = " DELETE FROM M_在庫DL_検索条件_選択地区   WHERE ﾊﾟﾀｰﾝCD = ?"
    xStrTbl(11) = " DELETE FROM M_在庫DL_検索条件_選択中分類 WHERE ﾊﾟﾀｰﾝCD = ?"
    xStrTbl(12) = " DELETE FROM M_在庫DL_検索条件_選択店舗   WHERE ﾊﾟﾀｰﾝCD = ?"
    xStrTbl(13) = " DELETE FROM M_在庫DL_検索条件_選択部門   WHERE ﾊﾟﾀｰﾝCD = ?"
    xStrTbl(14) = " DELETE FROM M_在庫DL_検索条件_入力コード WHERE ﾊﾟﾀｰﾝCD = ?"
    For xIdx = 0 To UBound(xStrTbl,1)   
	Set xParameterList = New ParameterList
	Call xParameterList.AddNumeric(Request("hidPatternCd"),5,0)       'パターンCD              
    'DELETE実行
    If Not cfExecSql_Param(xStrTbl(xIdx), xParameterList, xRcdCount, "afDeletePatternInfoData(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apstrMessage = MSG_ERR001
	    Set xParameterList = Nothing
	    Exit Function
    End If
    Set xParameterList = Nothing  
	
	Next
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
	xStr = " DELETE FROM L_在庫DL定期出力結果 WHERE ﾊﾟﾀｰﾝCD = ?"
	Call xParameterList.AddNumeric(Request("hidPatternCd"),5,0)       'パターンCD              
	
    'DELETE実行
    If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afDeletePatternInfoData(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apstrMessage = MSG_ERR001
	    Set xParameterList = Nothing
	    Exit Function
    End If
    Set xParameterList = Nothing  	
    
    afDeleteTeikiShutsuryokuHistory = True
    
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
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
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
	xStr = xStr & " [MT_ﾌｫｰﾏｯﾄ形式]"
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
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'************************************************************************    

    Dim xParameterList
    
    afGetWorkOutputConfigList = False
    
    Set xParameterlist = New ParameterList
    
	xStr = " SELECT "
	xStr = xStr & " [出力間隔区分]"
	xStr = xStr & ",[毎月出力日]"
	xStr = xStr & ",[毎週出力曜日]"
	xStr = xStr & ",[出力時間]"
	xStr = xStr & ",[出力対象区分]"
	xStr = xStr & ",[出力対象開始日]"
	xStr = xStr & ",[ファイル名日付付加フラグ]"
	xStr = xStr & ",[空ファイル作成フラグ]"
	xStr = xStr & " FROM WM_在庫DLﾊﾟﾀｰﾝ定期出力設定"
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
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'************************************************************************  
	Dim xRcdCount
	Dim xParameterList
	Dim xFilePath
    afUpdateWorkOutputConfigList = False
    Set xParameterList = New ParameterList
	If Request("rdoDLOutput") = 1 Then

		If apOutputConfigListFlg = 0 Then	
			
			'定期出力設定ワークデータが存在しない場合
			xStr = " INSERT INTO [WM_在庫DLﾊﾟﾀｰﾝ定期出力設定]"
			xStr = xStr & "([SESSIONID]"
			xStr = xStr & ",[作成日時]"
			xStr = xStr & ",[サーバー名]"
			xStr = xStr & ",[出力間隔区分]"
			xStr = xStr & ",[毎月出力日]"
			xStr = xStr & ",[毎週出力曜日]"
			xStr = xStr & ",[出力時間]"
			xStr = xStr & ",[出力対象区分]"
			xStr = xStr & ",[出力対象開始日]"
			xStr = xStr & ",[ファイル出力先フォルダパス]"
			xStr = xStr & ",[ファイル名日付付加フラグ]"
			xStr = xStr & ",[空ファイル作成フラグ]"
			xStr = xStr & ")VALUES "
			xStr = xStr & "('"	& apstrSessionId & "'"
			xStr = xStr & ",'"	& apstrCreateDate & "'"
			xStr = xStr & ",'"	& cfGetServerName() & "'"
			xStr = xStr & ","	& Request("rdoOutputSpan")
			xStr = xStr & ","	& cfNullToDefault(Request("selOutputSpan_Date"),"NULL")
			xStr = xStr & ","	& cfNullToDefault(Request("selOutputSpan_WeekDate"),"NULL")
			xStr = xStr & ",'"	& Request("selOutputTime_H") & ":" & Request("selOutputTime_M") & "'"
			xStr = xStr & ","	& Request("rdoOutputTarget")
			If Cint(Request("hidDataType")) = P_CON_DATA_MODE_ZAIKO Then
				xStr = xStr & ",'"	& Request("selYear_From") & "/" & Request("selMonth_From") & "'"
			Else
				xStr = xStr & ",'"	& Request("selYear_From") & "/" & Request("selMonth_From") & "/" & Request("selDay_From") & "'"
			End If
			xStr = xStr & ",'"	& Server.MapPath(G_CON_ALIAS_FILE_BACKUP) & "\TGF460\" & Right("00000000" & aplngLogonKigyoCd,8) & "'"
			xStr = xStr & ","	& Request("rdoFileConfig")
			xStr = xStr & ","	& Request("rdoEmptyFileKbn")
			xStr = xStr & ")"
		Else
			'定期出力設定ワークデータが存在する場合
			xStr = " UPDATE [WM_在庫DLﾊﾟﾀｰﾝ定期出力設定] SET"
			xStr = xStr & " [出力間隔区分] = " & Request("rdoOutputSpan")
			xStr = xStr & ",[毎月出力日] = " & cfNullToDefault(Request("selOutputSpan_Date"),"NULL")
			xStr = xStr & ",[毎週出力曜日] = " & cfNullToDefault(Request("selOutputSpan_WeekDate"),"NULL")
			xStr = xStr & ",[出力時間] = '" & Request("selOutputTime_H") & ":" & Request("selOutputTime_M") & "'"
			xStr = xStr & ",[出力対象区分] = " & Request("rdoOutputTarget")
			If Cint(Request("hidDataType")) = P_CON_DATA_MODE_ZAIKO Then
				xStr = xStr & ",[出力対象開始日] = '" & Request("selYear_From") & "/" & Request("selMonth_From") & "'"
			Else
				xStr = xStr & ",[出力対象開始日] = '" & Request("selYear_From") & "/" & Request("selMonth_From") & "/" & Request("selDay_From") & "'"
			End If
			xStr = xStr & ",[ファイル名日付付加フラグ] = " & Request("rdoFileConfig")
			xStr = xStr & ",[空ファイル作成フラグ] = " & Request("rdoEmptyFileKbn")
			xStr = xStr & " WHERE "
			xStr = xStr & " [SESSIONID] = ?"
			xStr = xStr & " AND [作成日時] = ?"
			xStr = xStr & " AND [サーバー名] = ?"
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

Function afGetFormatKbn(ByVal vViewTbl, ByVal vViewColName, ByRef rFormatType)
'************************************************************************
'*	関数名			: Function afGetFormatKbn
'*	機能概要		: フォーマット形式区分取得
'*	引数			: ByVal 対象Viewﾃｰﾌﾞﾙ名
'*					: ByVal 対象View項目名
'*					: ByRef フォーマット形式区分
'*	備考			:
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'************************************************************************
	Dim xParameterList
	
	afGetFormatKbn = False
	
	Set xParameterList = New ParameterList
	xStr = " SELECT [項目型] "
	xStr = xStr & " FROM [M_DL項目設定]"
	xStr = xStr & " WHERE [ﾃｰﾌﾞﾙ名] = ?"
	xStr = xStr & " AND [項目名] = ?"	
	
	Call xParameterList.AddVarchar(vViewTbl,30)			'項目ﾃｰﾌﾞﾙ名
	Call xParameterList.AddVarchar(vViewColName,30)		'項目名	
	
	Select Case cfGetSearchData_Param(xStr, xParameterList, rFormatType, "afGetFormatKbn(pattern_vbs.asp)", Session("PROCID"), apblnConst_DebugMode)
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

Sub asErrorLogTxt(ByVal vMessage)
'************************************************************************
'*	関数名			: Sub asErrorLogTxt
'*	機能概要		: エラーログ
'*	引数			: vMessage：メッセージ
'*	備考			:
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'************************************************************************
	Call csOutputLogTxt(err.number, vMessage, "Error", Session("PROCID"))
End Sub

Sub asOutputDebugModeLogMessage(ByVal vMessage)
'************************************************************************
'*	関数名			: Sub asOutputDebugModeSqlLogTxt
'*	機能概要		: デバッグログ
'*	引数			: vMessage：メッセージ
'*	備考			:
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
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
'*  更新履歴    : Rev 14.10.22  新規作成 by 末永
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
