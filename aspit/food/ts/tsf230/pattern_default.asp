<!-- pattern_default.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../tsf230/pattern_Control.asp"-->
<!--#INCLUDE FILE="../tsf230/pattern_View.asp"-->
<!--#INCLUDE FILE="../tsf230/pattern_View1.asp"-->
<!--#INCLUDE FILE="../tsf230/pattern_View2.asp"-->
<!--#INCLUDE FILE="../tsf230/pattern_View3.asp"-->
<!--#INCLUDE FILE="../tsf230/pattern_View4.asp"-->
<!--#INCLUDE FILE="../tsf230/pattern_View5.asp"-->
<!--#INCLUDE FILE="../tsf230/pattern_js.asp"-->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: pattern_default.asp
'*	機能概要		: 会計連携ダウンロード：会計連携パターン設定
'*	備考			: 
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'*					: Rev 12.4.27  [ﾍｯﾀﾞﾃﾞｰﾀ有無区分]、[ﾍｯﾀﾞﾃﾞｰﾀ区分]、[固定出力区分]追加 by 吉村
'*					: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'*                  : Rev 24.4.19  V2A9-981 会計連携ダウンロード 承認済み請求データの抽出（s-1287） by 鶴丸
'************************************************************************
Const P_CON_LABEL_SPACE = "(半角ｽﾍﾟｰｽ)"
Const P_CON_LABEL_INPUT = "(入力値)"
Const P_CON_LABEL_TANKA_KINGAKU = "単価1金額,単価2金額,単価3金額,単価4金額"

'ファイル作成区分
Const P_CON_KBN_FILE_ADD		= 1
Const P_CON_KBN_FILE_UPDATE		= 2
Const P_CON_KBN_FILE_CREATE		= 3

'ファイル作成店舗フラグ
Const P_CON_FLG_CREATE_FILE_TENPOBETSU	= 0
Const P_CON_FLG_CREATE_FILE_TENPOALL	= 1

Dim apPatternListTbl()			'パターンリスト
Dim apPatternListCnt			'パターン数
Dim apPatternInfoTbl()			'パターン情報
Dim apPatternInfoCnt			'検索結果件数
Dim apColumnMotoListTbl()		'選択元項目リスト
Dim apColumnMotoListCnt			'選択元項目数
Dim apPatternDetailListTbl()	'パターン詳細リスト
Dim apPatternDetailListCnt		'パターン詳細数
Dim apConvertKbnListTbl()		'M_会計連携変換区分表データ
Dim apConvertKbnListCnt			'M_会計連携変換区分表データ件数
Dim apCaluculateItemNameTbl()	'計算View項目リスト
Dim apCaluculateItemNameCnt		'計算View項目数
Dim	apStringItemNameTbl()		'文字列View項目リスト
Dim	apStringItemNameCnt			'文字列View項目数
Dim apSetItemName               'セット項目
Dim apintPatternCd				'パターンCD
Dim apGaibuServerRenkeiFlg		'外部ｻｰﾊﾞｰ連携ﾌﾗｸﾞ
Dim apOutputConfigListTbl()		'定期出力設定リスト
Dim apOutputConfigListFlg		'定期出力設定存在フラグ
Dim apSearchConfigListTbl()		'検索条件設定リスト
Dim apSearchConfigListFlg		'検索条件設定存在フラグ		
Dim apintKeihiKbnFlg 
Dim apintShiiresakiFlg
Dim apintFcOwnerFlg 
Dim apintTenpoFlg
Dim apintSeikyusyoSystemSyoninzumiDataTyusyutsuHyoziFlg

	apintDefault_ShoriMode  = 0
	apintDefault_FcMode     = CInt(Right(Session("PROCID") ,1))
	apstrDefault_KitenDay   = ""
	apstrDefault_ShimeDay   = ""
	apintDefault_GatsudoFlg = 0

	'DB接続
	If Not(cfConnectDatabase) Then
		apstrMessage = MSG_ERR001
		'エラーログ
		apstrDetail = "asMainLogic_ChoiceColumn(pattern_default.asp):" & err.Description
		Call asErrorLogTxt(apstrDetail)
	End If

	apstrSubTitle = cfGetSubTitle(P_CON_SUB_TITLE_ID, P_CON_SUB_TITLE_NO, P_CON_LOG_NAME, apblnDegugMode)	

	Call cfCloseDatabase
		
	Select Case Request("hidStep")
	Case 2
		'ステップ２：項目選択画面
		Call asMainLogic_ChoiceColumn()
		
		'HTMLを作成
		Call asCreatePatternHtml(2)
	Case 3
		'ステップ３：詳細設定画面
		Call asMainLogic_ConfigDetail()
		
		'HTMLを作成
		Call asCreatePatternHtml(3)
	Case 4
		'ステップ４：定期出力設定画面
		Call asMainLogic_ConfigOutput()
		'HTMLを作成
		Call asCreatePatternHtml(4)		
	Case 5
		'ステップ５：抽出条件設定画面
		Call asMainLogic_ConfigJoken()
		'HTMLを作成
		Call asCreatePatternHtml(5)
	Case Else
		'ステップ１：パターン選択画面（更新処理）
		Call asMainLogic_ChoicePattern()
		
		'HTMLを作成
		Call asCreatePatternHtml(1)
	End Select


Sub asMainLogic_ChoicePattern()
'************************************************************************
'*	関数名			: Sub asMainLogic_ChoicePattern
'*	機能概要		: パターン選択画面用の処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'*					: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'************************************************************************
Dim xPatternCd
	
	'DB接続
	If Not(cfConnectDatabase) Then
		apstrMessage = MSG_ERR001
		'エラーログ
		apstrDetail = "asMainLogic_ChoicePattern(pattern_default.asp):" & err.Description
		Call asErrorLogTxt(apstrDetail)
		Exit Sub
	End If

	Call csMonitorLog("pattern_default.asp", "afInsertData_START")	

	Select Case CStr(Request("hidShoriMode"))
	Case "1"
		'編集(Step5の更新ボタン押下)
		objConn.BeginTrans

		'検索条件のワーク登録
		If Not(afInsertWorkPatternSearchData()) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Sub
		End If	


		apstrSessionId = Request("hidSessionId")
		apstrCreateDate = Request("hidCreateDate")
			
		'M_会計連携の削除
		If Not(afDeletePatternData()) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Sub
		End If

		'M_会計連携の登録
		If Not(afInsertPatternData(Request("hidPatternCd"))) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Sub
		End If		
		
		objConn.CommitTrans
		
		'更新が終了しました。
		apstrMessage = MSG_INF003
	Case "2"
		'複写(Step5の更新ボタン押下)
		objConn.BeginTrans

		'検索条件のワーク登録
		If Not(afInsertWorkPatternSearchData()) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Sub
		End If	
		
		'パターンCDの取得
		If Not(afGetPatternCd(xPatternCd)) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Sub
		End If
		
		apstrSessionId = Request("hidSessionId")
		apstrCreateDate = Request("hidCreateDate")

		'M_会計連携の登録
		If Not(afInsertPatternData(xPatternCd)) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Sub
		End If		
		
		objConn.CommitTrans
		
		'登録が終了しました。
		apstrMessage = MSG_INF001
	Case "3"
		'削除
		objConn.BeginTrans

		'M_会計連携の削除
		If Not(afDeletePatternData()) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Sub
		End If
				
		objConn.CommitTrans
		
		'削除が終了しました。
		apstrMessage = MSG_INF002
	End Select

	Call csMonitorLog("pattern_default.asp", "afInsertData_End")	
		
	'パターンリスト取得
	Call afGetPatternList(apPatternListTbl, apPatternListCnt)
	
	Call cfCloseDatabase
	
End Sub

Sub asMainLogic_ChoiceColumn()
'************************************************************************
'*	関数名			: Sub asMainLogic_ChoiceColumn
'*	機能概要		: 項目選択画面用の処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'*					: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'************************************************************************

	'DB接続
	If Not(cfConnectDatabase) Then
		apstrMessage = MSG_ERR001
		'エラーログ
		apstrDetail = "asMainLogic_ChoiceColumn(pattern_default.asp):" & err.Description
		Call asErrorLogTxt(apstrDetail)
		Exit Sub
	End If
	
	'パターン情報の取得
	If Not(afGetPatternInfoData(apPatternInfoTbl, apPatternInfoCnt)) Then
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'選択元項目リストの取得　
	If Not(afGetColumnMotoList(apColumnMotoListTbl, apColumnMotoListCnt, apPatternInfoTbl(6, 0), apPatternInfoTbl(10, 0))) Then
		Call cfCloseDatabase
		Exit Sub
	End If
	
	objConn.BeginTrans
	
	If Request("hidBackFlg") = "1" Then
		'詳細設定画面にて戻る押下時
		apstrSessionId = Request("hidSessionId")
		apstrCreateDate = Request("hidCreateDate")
		'パターンワークリストの更新
		If Not(afUpdatePatternList()) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Sub
		End If				
		'パターン詳細ワークリストの更新
		If Not(afUpdateWorkPatternDetailList()) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Sub
		End If
	Else
	    'ワークテーブル事前削除
	    If Not(afDeletePatternInfoWorkData) Then
	        Exit Sub
	    End If

	    'ワークテーブル作成
	    If Not(afInsertPatternInfoWorkData) Then
	        Exit Sub
	    End If
		'パターン詳細ワーク作成
		If Not(afMakeWorkPatternDetailList()) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Sub
		End If
	End If
	
	objConn.CommitTrans
	
	'パターン詳細ワークリストの取得
	If Not(afGetWorkPatternDetailList(apPatternDetailListTbl, apPatternDetailListCnt)) Then
		Call cfCloseDatabase
		Exit Sub
	End If
	
	Call cfCloseDatabase
	
End Sub

Sub asMainLogic_ConfigDetail()
'************************************************************************
'*	関数名			: Sub asMainLogic_ConfigDetail
'*	機能概要		: 詳細設定画面の処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'*					: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'************************************************************************
	
	apstrSessionId = Request("hidSessionId")
	apstrCreateDate = Request("hidCreateDate")

	'DB接続
	If Not(cfConnectDatabase) Then
		apstrMessage = MSG_ERR001
		'エラーログ
		apstrDetail = "asMainLogic_ChoiceColumn(pattern_default.asp):" & err.Description
		Call asErrorLogTxt(apstrDetail)
		Exit Sub
	End If
	
	
	objConn.BeginTrans
	If Request("hidBackFlg") <> "1" Then
		'パターン詳細ワークリストの更新
		If Not(afUpdateWorkPatternDetailList()) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Sub
		End If
	Else
		'定期出力設定ワークリストの取得
		If Not(afGetWorkOutputConfigList(apOutputConfigListTbl,apOutputConfigListFlg)) Then
			Call cfCloseDatabase
			Exit Sub
		End If

		'定期出力設定のワーク更新処理	    
		If Not(afUpdateWorkOutputConfigList()) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Sub
		End If
	End If	
	objConn.CommitTrans
	
	'パターン詳細ワークリストの取得
	If Not(afGetWorkPatternDetailList(apPatternDetailListTbl, apPatternDetailListCnt)) Then
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'計算View項目リストの取得
	If Not(afGetCaluculateItemNameList(apCaluculateItemNameTbl, apCaluculateItemNameCnt, CStr(Request("hidViewName")))) Then
		Call cfCloseDatabase
		Exit Sub
	End If

	'文字列View項目リストの取得
	If Not(afGetStringItemNameList(apStringItemNameTbl, apStringItemNameCnt, CStr(Request("hidViewName")))) Then
		Call cfCloseDatabase
		Exit Sub
	End If
		
	'会計連携変換区分リストの取得
	If Not(afGetConvertData(apConvertKbnListTbl, apConvertKbnListCnt)) Then
		Call cfCloseDatabase
		Exit Sub
	End If
	
	Call cfCloseDatabase
	
	Call asOutputDebugModeLogMessage(err.Description)
	
End Sub


Sub asMainLogic_ConfigOutput()
'************************************************************************
'*	関数名			: Sub asMainLogic_ConfigOutput
'*	機能概要		: 定期出力設定の処理(ステップ4)
'*	引数			: 無し
'*	備考			:
'*					: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'************************************************************************
	apstrSessionId = Request("hidSessionId")
	apstrCreateDate = Request("hidCreateDate")

	'DB接続
	If Not(cfConnectDatabase) Then
		apstrMessage = MSG_ERR001
		'エラーログ
		apstrDetail = "asMainLogic_ConfigOutput(pattern_default.asp):" & err.Description
		Call asErrorLogTxt(apstrDetail)
		Exit Sub
	End If

	objConn.BeginTrans

	'抽出条件設定にて戻る押下時
	If Request("hidBackFlg") = 1 Then
		'検索条件のワーク登録
		If Not(afInsertWorkPatternSearchData()) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Sub
		End If	
	Else
		'パターン詳細ワークリストの更新
		If Not(afUpdateWorkPatternDetailList()) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Sub
		End If
		'パターンワークリストの更新
		If Not(afUpdatePatternList()) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Sub
		End If		
	End If

	objConn.CommitTrans	

	'定期出力設定ワークリストの取得
	If Not(afGetWorkOutputConfigList(apOutputConfigListTbl,apOutputConfigListFlg)) Then
		Call cfCloseDatabase
	    Exit Sub
	End If

	'M_外部ｻｰﾊﾞｰ連携マスタ登録フラグ取得
	If Not(afExistOutsideServer(apGaibuServerRenkeiFlg)) Then
		Call cfCloseDatabase
		Exit Sub
	End If


	Call cfCloseDatabase

End Sub

Sub asMainLogic_ConfigJoken()
'************************************************************************
'*	関数名			: Sub asMainLogic_ConfigJoken
'*	機能概要		: 検索条件設定の処理(ステップ5)
'*	引数			: 無し
'*	備考			:
'*					: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'*                  : Rev 24.4.19  V2A9-981 会計連携ダウンロード 承認済み請求データの抽出（s-1287） by 鶴丸
'************************************************************************
	Dim xTo
	apstrSessionId = Request("hidSessionId")
	apstrCreateDate = Request("hidCreateDate")

	'DB接続
	If Not(cfConnectDatabase) Then
		apstrMessage = MSG_ERR001
		'エラーログ
		apstrDetail = "asMainLogic_ConfigJoken(pattern_default.asp):" & err.Description
		Call asErrorLogTxt(apstrDetail)
		Exit Sub
	End If

    
    ' 画面制御用のフラグを取得
	If Not afGetControlFlg() Then
		Call cfCloseDatabase
		Exit Sub
	End If

    ' M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ、M_ﾒﾆｭｰ管理、M_ユーザより必要情報を取得
    If Not afGetModuleUserKigyo() Then	
		Call cfCloseDatabase
		Exit Sub
	End If

    'M_承認ﾙｰﾄ データ存在チェック
    If Not afGetShoninRoute() Then
        Call cfCloseDatabase
        Exit Sub
    End If

	If Right(Session("PROCID"), 1) = "1" Then
	Else
	'--- 通常本部ﾛｸﾞｵﾝ時、FCｼﾞｰ企業ﾘｽﾄ
		If Not cfIsExsistFCOwnerList(apintDefault_FcMode, Session("wk_ComCd"), Session("LogonId"), 1, apstrDefault_KitenDay, False) Then
			'FCｼﾞｰ企業リストが存在しない（表示なし）
			apintFcOwnerFlg = 0
		End If
	End If	

	'企業情報を取得
	If Not afGetHiduke() Then
		Call cfCloseDatabase
		Exit Sub
	End If
	'閉店の基点日を取得
	Call csGetGetudoDate(apstrCreateDate,apstrDefault_ShimeDay,apintDefault_GatsudoFlg,apstrDefault_KitenDay,xTo)

	objConn.BeginTrans
	
	If Request("hidResetFlg") <> "1" Then
		'定期出力設定ワークリストの取得
		If Not(afGetWorkOutputConfigList(apOutputConfigListTbl,apOutputConfigListFlg)) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Sub
		End If
		'定期出力設定のワーク更新処理	    
		If Not(afUpdateWorkOutputConfigList()) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Sub
		End If
	    
    End If

    objConn.CommitTrans

	'検索条件ワークリストの取得
	If Not(afGetWorkSearchConfigList(apSearchConfigListTbl,apSearchConfigListFlg)) Then
		Call cfCloseDatabase
		Exit Sub
	End If

	

	Call cfCloseDatabase

	'更新ボタン使用可
	apblnShowUpdateBtn = True

End Sub

Function afExistOutsideServer(ByRef vDisplayConfig)
'************************************************************************
'*	関数名			: Function afExistOutsideServer
'*	機能概要		: M_外部ｻｰﾊﾞｰ連携マスタからデータを取得
'*	引数			: vDisplayConfig :	0 データなし
'*					:					1 データあり
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'************************************************************************
	Dim xParameterList
	Dim xListCnt
	Dim xListTbl()
	
	afExistOutsideServer = False
	
	Set xParameterList = New ParameterList
	xStr = " SELECT 企業CD"
	xStr = xStr & " FROM M_外部ｻｰﾊﾞｰ連携"
	xStr = xStr & " WHERE 企業CD = ?"
	Call xParameterList.AddNumeric(Session("wk_ComCd"),8,0)			'企業CD
	
	Select Case cfMkArraySearchData_Param(xStr, xParameterList, xListCnt, xListTbl, "afExistOutsideServer(pattern_Control.asp)", P_CON_LOG_NAME, apblnDegugMode)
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

Function afGetHiduke()
'************************************************************************
'*  関数名　　: Function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 企業マスタの設定値を取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 11.11.4 新規作成 by 高木
'************************************************************************
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
	Dim xstrCreateDate
	Dim xstrKessanM		'決算月
	Dim xstrKessanD		'決算日
	Dim xintNendoFlg	'年度ﾌﾗｸﾞ
	Dim xintGetudoFlg	'月度ﾌﾗｸﾞ
	Dim xintDefDay		'初期日付
	Dim xintGetsudo
	Dim xintDispDefYear		'初期表示年度
	Dim xintDispDefMonth	'初期表示年月度
	Dim xintDispDefDay		'初期表示年月日
    Dim xTemp
	
	afGetHiduke = False
	
	xstrCreateDate = cfSetDatetime()
	
	'決算月・決算日を抽出
	xSql = ""
	xSql = xSql & "SELECT M_企業.決算月"
	xSql = xSql & "     , M_企業.決算日"
	xSql = xSql & "     , M_企業.年度ﾌﾗｸﾞ"
	xSql = xSql & "     , M_企業.月度ﾌﾗｸﾞ"
	xSql = xSql & "     , ISNULL(M_企業修正.売上初期日付, 0)"
	xSql = xSql & "  FROM M_企業"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正"
	xSql = xSql & "    ON M_企業.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE M_企業.企業CD = " & Session("wk_ComCd")
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
		Case SQL_DATA_NONE
			apstrMessage = Replace(MSG_INF005, "{0}", "企業")
			Exit Function
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetHiduke(default_Control.asp):" & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			apstrMessage = MSG_ERR001
			Exit Function
	End Select
	
	'取得企業情報をセット
	xstrKessanD   = Right("00" & xTempTbl(1,0),2)	'決算日
	xstrKessanM   = Right("00" & xTempTbl(0,0),2)	'決算月
	xintNendoFlg  = CInt(xTempTbl(2,0))				'年度ﾌﾗｸﾞ
	xintGetudoFlg = CInt(xTempTbl(3,0))				'月度ﾌﾗｸﾞ
	xintDefDay    = CInt(xTempTbl(4,0))				'初期日付
	
	'基点日の算出
	Call csGetGetudo(xstrCreateDate, xstrKessanD ,xintGetudoFlg, xintGetsudo)
	Call csGetGetudoDate(xintGetsudo, xstrKessanD, xintGetudoFlg, apstrDefault_KitenDay, xTemp)
	
	'初期表示年月日を算出
	xintDispDefDay = Format(DateAdd("d", (-1 * xintDefDay), xstrCreateDate), "yyyy/mm/dd")
	'初期表示月度を算出
	Call csGetGetudo(xintDispDefDay, xstrKessanD, xintGetudoFlg, xintDispDefMonth)
	'初期表示年度を算出
	xintDispDefYear = cfGetTaisyoNendo(xintDispDefMonth, xstrKessanM, xstrKessanD, xintNendoFlg, xintGetudoFlg)
	
	'締日、月度フラグを保持
	apstrDefault_ShimeDay   = xstrKessanD
	apintDefault_GatsudoFlg = xintGetudoFlg
	apstrDefMonth			= xintDispDefMonth
	
	'正常終了
	afGetHiduke = True
	
End Function
%>
