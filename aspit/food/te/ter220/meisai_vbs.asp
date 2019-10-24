<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	Dim apintKikanShiteiMethod	     '対象期間(指定条件)
	Dim apintJugyoinKbnMethod	     '従業員区分
	Dim apintShiftHyojiKbnMethod     'シフト表示区分
	Dim apintSyukeiHyoji_Busho       '集計表示内容(部署計)
	Dim apintSyukeiHyoji_Tenpo       '集計表示内容(店舗計)
	Dim apstrKikanDateFrom			 '期間指定(From)
	Dim apstrKikanDateTo			 '期間指定(To)
	Dim apstrKikanDateNissu			 '期間指定(日数)
	Dim apstrGatudoDate				 '月度
	Dim apintKigyoCD				 '企業CD
	Dim apstrTenpoCD				 '店舗CD
	Dim apstrBushoCD				 '部署CD
	Dim aplngJyugyoinCD				 '従業員CD
	Dim apintTimeDispMethod			 '時間表示方法
    Dim apblnOnlyKigyoBusho          '全ての店舗で部署管理単位が企業単位で管理の場合にTrue

	'■変数宣言(ajax処理用)
	Dim apintResultKintaiKihon()	'結果コード(勤怠基本)
	Dim apstrWorkCreateDate			'ワーク作成日時
	Dim apRequestDataMap
	Dim aparrKigyoDataTbl()			'企業CDﾙｰﾌﾟの配列
	Dim apintKigyoCdCnt				'企業CDﾙｰﾌﾟの件数

Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 14.10.3 新規作成 by 安田
'*              : Rev 15.10.6 部署管理単位が１つ以上店舗単位管理の場合、従業員検索の部署セレクトが店舗連動するように修正 by 西野
'************************************************************************
	
	'--------------------------------------------------
	'【ter220】変数初期化処理
	'--------------------------------------------------
	apintKikanShiteiMethod      = P_CON_KIKAN_SHITEI
	apintJugyoinKbnMethod       = P_CON_ALL_SHITEI
	apintShiftHyojiKbnMethod    = P_CON_SHIFTPATTERN_SHITEI
	apintSyukeiHyoji_Tenpo      = 0
	apintSyukeiHyoji_Busho      = 0
	apstrKikanDateFrom		    = cfSetDatetime()
	apstrKikanDateNissu         = Cstr(cfGetDaysInMonth(apstrKikanDateFrom))

	'--------------------------------------------------
	'【ter220】セレクトボックス・検索レイヤー用
	'--------------------------------------------------
	'決算日＆月度ﾌﾗｸﾞを取得
	If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg)) Then
		apintDefault_ErrCd = 1
		Exit Sub
	End If
	
	'月度開始日を取得
	Call csGetGetudo(cfSetDatetime, apintKessanDay, apintGatsudoFlg, apstrGatsudo)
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
	
	'部署リストの存在チェック
	If Not cfIsExistBushoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 3
		Exit Sub
	End If

    '全ての店舗で部署管理単位が企業単位で管理か否かを求める
    If Not cfIsOnlyKigyoBusho(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode, apblnOnlyKigyoBusho) Then
        apintDefault_ErrCd = G_CON_RESULT_CODE_NG
        Exit Sub
    End If
	
	'勤怠基本マスタ取得
	If Not afGetKintaiKihon() Then
		Exit Sub
	End If
End Sub
%>

<%
Function afGetKintaiKihon()
'************************************************************************
'*  関数名      : Function afGetKintaiKihon
'*  機能概要    : 勤怠基本情報取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.10.3 新規作成 by 安田
'*  　　　　    : Rev 15.8.11  No.15_035 店舗ごと部署作成・60進法表示対応 by 江崎
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xRcdTbl()
	
	afGetKintaiKihon = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & "   締日 "
	xSql = xSql & " , 月度ﾌﾗｸﾞ "
	xSql = xSql & " , 時間表示方法 "
	xSql = xSql & " FROM M_勤怠基本  "
	xSql = xSql & " WHERE M_勤怠基本.企業CD = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)							'企業CD, Numeric(8)
	
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xRcdCount, xRcdTbl, "afGetKintaiKihon(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
		Case SQL_NG
			apintDefault_ErrCd = 99
			Set xParameterList = Nothing
			Exit Function
		Case SQL_DATA_NONE
			apintDefault_ErrCd = 4
			Set xParameterList = Nothing
			Exit Function
		Case Else
			'SQL_SUCCESS
			
			'月度取得
			Call csGetGetudo(cfSetDatetime(), xRcdTbl(0,0), xRcdTbl(1,0), apstrGatudoDate)
            '時間表示方法
            apintTimeDispMethod = cfNullToDefault(xRcdTbl(2,0), 0)
	End Select
	
	Set xParameterList = Nothing
	afGetKintaiKihon = True
	
End Function
%>
