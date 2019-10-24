<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	'セレクトボックス要素用配列
	Dim aparrMeisai_KigyoList()		'企業リスト配列
	Dim apintMeisai_KigyoListCnt	'企業リスト配列件数
	Dim apintMeisai_Button          '[企業情報上書更新]ボタン表示制御

Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'*  			: Rev 16.5.23  No.16_007 ホンダ開発(コードチェック対応) by 佐藤
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()

	'--------------------------------------------------
	'【TMF490】前画面からの引継値を取得
	'--------------------------------------------------
    aplngRequest_StartMode  = cfTryCLng(Trim(CStr(Request("hidStartKubun"))), P_CON_START_MODE_NORMAL)
	
    '◆検索条件・クッキー値取得
	'--表示件数
	apintMaxCount     = cfTryCLng(Trim(CStr(Request("sel_MaxCount"))), cfNullToDefault(Trim(CStr(Request.Cookies("DefaultMaxCount"))), P_CON_MEISAI_MAX_COUNT_DEFAULT))
	'--企業食材コード・指定区分
	apintDefaultSearchKbn   = cfTryCLng(Trim(CStr(Request("rdoSyokuzaiCode"))), cfNullToDefault(Trim(CStr(Request.Cookies("DefaultSearchKbn"))), P_CON_SEARCH_KUBUN_CODE_SINGLE))
	'--取扱食材・指定区分
	apintDefaultUseKbn      = cfTryCLng(Trim(CStr(Request("rdoToriatsukaiShokuzai"))), cfNullToDefault(Trim(CStr(Request.Cookies("DefaultToriatukaiKbn"))), P_CON_RAD_TORIATUKAI_DEFAULT))
	
	'企業リストの存在チェック
	If Not cfIsExistKigyoList_Shiiresaki(0, False, aplngLogonShiiresakiCd, G_CON_TENPO_KBN_ALL, Left(apstrDateTime,10), apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_ERROR_CODE_KIGYO_NONE
		Exit sub
	End If
	
	'大分類リストの存在チェック
	'If Not cfIsExistShokuzaiDaiBunruiList_Shiiresaki(G_CON_MASTER_REFER_TYPE_MASTER, False, aplngLogonShiiresakiCd, G_CON_TENPO_KBN_ALL, Left(apstrDateTime,10), apblnConst_DebugMode) Then
	'	apintDefault_ErrCd = P_CON_ERROR_CODE_DAIBUNRUI_NONE
	'	Exit Sub
	'End If
	
	'--------------------------------------------------
	'【TMF490】ﾎﾞﾀﾝ制御のデータを取得
	'--------------------------------------------------
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " 0"
	xSql = xSql & " FROM [MNT_ﾎﾞﾀﾝ制御]"
	xSql = xSql & " WHERE [企業区分] = 2"
	xSql = xSql & "  AND  [企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd,8,0)	'企業CD…Numeric(8,0)
	xSql = xSql & "  AND  [業者食材一覧] = 1"
	
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "asInitialize_Meisai(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		Set xParameterList = Nothing
		Exit Sub
	Case SQL_DATA_NONE
		apintMeisai_Button = P_CON_BUTTON_HIDE '上書ﾎﾞﾀﾝ非表示
	Case Else
		'SQL_SUCCESS
		apintMeisai_Button = P_CON_BUTTON_SHOW '上書ﾎﾞﾀﾝ表示
	End Select
	Set xParameterList = Nothing
End Sub
%>
