<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	Dim apintDisplayCount			'表示件数
	Dim apintPatternNameMethod		'パターン名称ラジオボタンValue
	Dim apintSysDate				'ｼｽﾃﾑ日付(従業員検索でも使用するため)
	'■変数宣言(ajax処理用)
	Dim apintResultCode				'結果コード
	Dim apstrWorkCreateDate			'ワーク作成日時
	Dim apstrUpdateDate				'更新日付
	Dim aplngDataCount				'データ件数
	Dim aplngRecordCnt				'表示レコード件数
	Dim aparrRecordTbl()			'表示レコード配列
	Dim aplngRcdNumber				'検索開始レコード位置
	Dim apintPageHoukou				' 初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)(IN)
	Dim apintCurrentPage			'現在ページ
	Dim apstrSourceId				'イベント起動元ID
	Dim apRequestDataMap
	
	
	'====================
	'■変数宣言(検索条件部)
	Dim apblnAllTenpoCommon
	Dim apblnGyoutaiCommon
	Dim apblnTenpoOnly
	Dim apidGyotaiSelector
	Dim apidTenpoSelector
	Dim apstrPatternName
	Dim apintHyojiSeigyoMethod
	Dim apstrTenpoName
	Dim apintTenpoNum
	Dim apstrGyotaiName
	
	'====================
	'■変数宣言(複写・更新時必要)
	Dim apintPatternCD
	Dim apintKbn
	'====================
	'■レイヤー変数宣言
	Dim apintSetteiTaniMethod
	Dim apintGyotaiSelector_Layer
	Dim apintTenpoSelector_Layer
	Dim apstrPatternRyakuName
	Dim apstrPatternName_Layer
	Dim apstrShihutoTime_F
	Dim apstrShihutoTime_T
	Dim apstrShihutoRestTime1_F
	Dim apstrShihutoRestTime1_T
	Dim apstrShihutoRestTime2_F
	Dim apstrShihutoRestTime2_T
	Dim apstrShihutoRestTime3_F
	Dim apstrShihutoRestTime3_T
	Dim aplngHyojijun
	Dim apintHyojiSeigyo
	

Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 14.9.19 業態・店舗ごとの設定機能、設定項目追加（勤怠シフト改善三次） by 安田
'************************************************************************
	
	'--------------------------------------------------
	'【tmff10】変数初期化処理
	'--------------------------------------------------
	apintDisplayCount			= P_CON_MAX_COUNT_DEFAULT
	apintPatternNameMethod			= 0
	apintSysDate				= cfSetDatetime()
	
	'--------------------------------------------------
	'【tmff10】セレクトボックス・検索レイヤー用
	'--------------------------------------------------
	'決算日＆月度ﾌﾗｸﾞを取得
	If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg)) Then
		apintDefault_ErrCd = 1
		Exit Sub
	End If
	
	'月度開始日を取得
	Call csGetGetudo(apintSysDate, apintKessanDay, apintGatsudoFlg, apstrGatsudo)
	Call csGetGetudoDate(apstrGatsudo, apintKessanDay, apintGatsudoFlg, apstrKitenDay, apstrEndDay)
	
	'表示店舗一覧のマスタテーブルをチェック
	If Not cfCheckSelectBoxMaster_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 2
		Exit Sub
	End If

	'店舗リストの存在チェック
	If Not cfIsExistTenpoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 2
		Exit Sub
	End If
	
	'業態リストの存在チェック
	If Not cfIsExistGyotaiList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 3
		Exit Sub
	End If
	
	If apintWkComType = CON_TENPO Then
		'ﾛｸﾞｲﾝ店舗の業態CD取得
		If Not afGetGyotaiCD() Then
			Exit Sub
		End If
	End If
End Sub



Function afGetGyotaiCD()
'************************************************************************
'*  関数名      : Function afGetGyotaiCD
'*  機能概要    : ﾛｸﾞｲﾝ店舗の業態CD取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.9.19 業態・店舗ごとの設定機能、設定項目追加（勤怠シフト改善三次） by 安田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTemp
	Dim xTempTbl()
	
	afGetGyotaiCD = False
	
	Set xParameterList = New ParameterList
	
	xSql = xSql & ""
	xSql = xSql & " SELECT "
	xSql = xSql & "     業態CD "
	xSql = xSql & " FROM  M_店舗 "
	xSql = xSql & " WHERE "
	xSql = xSql & "       企業CD = ? "
	Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)	'企業CD,Numeric(8, 0)
	xSql = xSql & "   AND 店舗CD = ? "
	Call xParameterList.AddNumeric(aplngLogonTempoCd, 8, 0)	'ﾛｸﾞｲﾝ店舗CD,Numeric(4, 0)

	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTemp, xTempTbl, "afGetGyotaiCD(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = 99
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		apintDefault_ErrCd = 2
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
		apidGyotaiSelector = xTempTbl(0,0)
	End Select
	Set xParameterList = Nothing
	
	afGetGyotaiCD = True
	
End Function
%>
