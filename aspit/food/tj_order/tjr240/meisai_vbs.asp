<!-- meisai_vbs.asp -->
<!--#INCLUDE FILE="../../../food/common_t/maintenance_vbs.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_sql_shokuzai.asp"-->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言(セレクト・レイヤ向け)
	' ⇒共通セレクトボックスで使用する変数
	' ⇒不要な場合は削除してください
	Dim apstrKitenDay				'基点日
	

	'■変数宣言
	Dim apintOutputTanni            '出力単位
	Dim apintSelectEigyoshoCd		'選択営業所CD
	Dim apstrKigyoCd				'企業CD(複数可)
	Dim apstrHaisouPatternCd		'配送ﾊﾟﾀｰﾝCD(複数可)
	Dim apintKaiPageHaisouPattern   '配送ﾊﾟﾀｰﾝごとの改ページフラグ
	Dim apdateNouhinbiFrom		    '納品日(From)
	Dim apdateNouhinbiTo			'納品日(To)
	Dim apstrShiwakeGroupCd         '仕分グループCD
	Dim apstrShokuzaiCodeFrom		'食材コード(From)
	Dim apstrShokuzaiCodeTo		    '食材コード(To)
	Dim apstrShokuzaiCode			'食材コード(複数)
	Dim apintShokuzaiCodeMethod	    '食材コード(指定条件)
	Dim apstrShokuzaiName			'食材名
	Dim apintJuchuKakuteiKubun      '受注確定状況
	Dim apintShukeiTanni            '集計単位
	Dim apintOutputMethod           '出力方法
	Dim apintOutputOrder            '出力順
	Dim apintDisplayTanni           '食材表示単位
	
	Dim aparrShiwakeGroupTbl()      '仕分グループリスト配列
	Dim apintShiwakeGroupCnt        '仕分グループリスト配列件数
	Dim apstrNouhinbiLbl            '納品日ラベル
	
	Dim apintSpecialFormatFlg       '食材特殊フォーマット使用ﾌﾗｸﾞ(0:使用しない 1:使用する)
	Dim apintNouhinsakiFlg          '納品先使用ﾌﾗｸﾞ(0:使用しない 1:使用する)

	'■変数宣言(ajax処理用)
	Dim apintResultCode				'結果コード
	Dim apstrWorkCreateDate			'ワーク作成日時
	
	Dim aplngDataCount				'データ件数
	Dim aplngRecordCnt				'表示レコード件数
	Dim aparrRecordTbl()			'表示レコード配列
	Dim apstrSourceId				'イベント起動元ID
	Dim apblnDownloadFlg			'ダウンロード時にTrueとなるﾌﾗｸﾞ
	Dim apRequestDataMap


Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
'*              : Rev 14.10.22 MonitorLog出力 by 西野
'*              : Rev 18.8.29  【保守対応】数量表示不具合対応(help-2978 s-886) by tamura
'*              : Rev 18.10.31 全営業所の受注予定照会DL機能(s-895) by 石川
'*              : Rev 23.4.28 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'*              : Rev 24.1.15  V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 白水
'************************************************************************
	
	'--------------------------------------------------
	'【prototype】変数初期化処理
	'--------------------------------------------------
	
	apintOutputTanni            = P_CON_OUTPUT_TANNI_KIGYO
	apintSelectEigyoshoCd		= 0
	apstrKigyoCd				= ""
	apstrHaisouPatternCd        = ""
	apintKaiPageHaisouPattern   = 0
	apdateNouhinbiFrom		    = cfSetDatetime()
	apdateNouhinbiTo			= cfSetDatetime()
	apstrShiwakeGroupCd         = "0"
	apstrShokuzaiCodeFrom		= ""
	apstrShokuzaiCodeTo		    = ""
	apstrShokuzaiCode			= ""
	apintShokuzaiCodeMethod	    = G_CON_SHITEI_METHOD_VALUE
	apstrShokuzaiName			= ""
	apintJuchuKakuteiKubun      = P_CON_JUCHU_KAKUTEI_KUBUN_ONLY_MIKAKUTEI
	apintShukeiTanni            = P_CON_SHUKEI_TANNI_KIKAN
	apintOutputMethod           = P_CON_OUTPUT_METHOD_SHOKUZAI_EACH_TENPO
	apintOutputOrder            = P_CON_OUTPUT_ORDER_NOUHINBI_SHOKUZAI_TENPO
	apintDisplayTanni           = P_CON_DISPLAY_TANNI_HACCHU
	
	apstrNouhinbiLbl            = "納品日"
	apintNouhinsakiFlg          = 0
	apintSpecialFormatFlg       = 0
    apExistTohoOrderingGroupUseFlg = false

	Call csMonitorLog("meisai_vbs.asp", "START")
	
	'--------------------------------------------------
	'セレクトボックス・検索レイヤー用
	'--------------------------------------------------
	'起点日を取得
	If Not(cfGetKitenDay_Shiiresaki(aplngLogonShiiresakiCd, cfSetDatetime, apstrKitenDay, apblnConst_DebugMode)) Then
		apintDefault_ErrCd = 1
		Exit Sub
	End If
    
    '営業所抽出対象区分の取得
	If Not afGetEigyoshoSelectFlg() Then
	    apintDefault_ErrCd = 99
	    Exit Sub
	End If

    '営業所無しユーザ全営業所操作フラグの取得
	If Not selectExistAllEigyoshoControlFlg() Then
	    apintDefault_ErrCd = 99
	    Exit Sub
	End If
 
    'M_企業仕入先.ﾄｰﾎｰ発注グループ利用フラグ = 1の企業仕入先が存在するかチェック
	If Not selectExistTohoOrderingGroupUseFlg() Then
	    apintDefault_ErrCd = 99
	    Exit Sub
	End If

	'企業リストの存在チェック
	If Not cfIsExistKigyoList_ShiiresakiE2(apintMstReferType, apblnFlagMaintenanceOnly, aplngLogonShiiresakiCd, apintLogonEigyoshoCd,apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode,1) Then
		apintDefault_ErrCd = 2
		Exit sub
	End If
	
	'納品日の置換データを取得
	If Not afGetSpecialLbl(apstrNouhinbiLbl) Then
	    apintDefault_ErrCd = 99
	    Exit Sub
	End If
	
	Call csMonitorLog("meisai_vbs.asp", "END" & vbCrLf)
	
End Sub

Function afGetEigyoshoSelectFlg()
'************************************************************************
'*  関数名      : Function afGetEigyoshoSelectFlg()
'*  機能概要    : 営業所抽出対象区分の取得
'*  引数        : 
'*  備考        :
'*  更新履歴    : Rev 18.10.31 全営業所の受注予定照会DL機能(s-895) by 石川
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim rListTbl()
    Dim rListCnt
    afGetEigyoshoSelectFlg = False
	Call csMonitorLog("meisai_vbs.asp", "afGetEigyoshoSelectFlg")
	Set xParameterList = New ParameterList
	
	xSql = "SELECT"
	xSql = xSql & " [M_仕入先].[営業所抽出対象区分], COUNT([M_仕入先営業所].[営業所CD]) "
	xSql = xSql & " FROM [M_仕入先] WITH(NOLOCK) " 
    xSql = xSql & " LEFT JOIN [M_仕入先営業所] WITH(NOLOCK) "
    xSql = xSql & " ON [M_仕入先].[仕入先CD] = [M_仕入先営業所].[仕入先CD] "
	xSql = xSql & " WHERE [M_仕入先].[仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)			'仕入先CD:Numeric(8, 0)
    xSql = xSql & " GROUP BY [M_仕入先].[仕入先CD], [M_仕入先].[営業所抽出対象区分]"
	
	Call csSQLMonitorLog("meisai_vbs.asp", "afGetEigyoshoSelectFlg", xSql, xParameterList)   
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, rListCnt, rListTbl, "afGetEigyoshoSelectFlg(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	Case SQL_DATA_NONE
        apintEigyoshoSelectCd = 0
		afGetEigyoshoSelectFlg = True
	Case Else
		'SQL_SUCCESS
        apintEigyoshoSelectCd = CINT(rListTbl(0, 0))
        '営業所ログイン=0
        If apintLogonEigyoshoCd = 0 And apintEigyoshoSelectCd = P_CON_OUTPUTTARGET_ALLEIGYOSHO Then
            '営業所を持つ場合
            If CINT(rListTbl(1, 0)) > 0 Then
                apintMstReferType = G_CON_MASTER_REFER_TYPE_SHIIRE_EIGYOSHO 
            Else
                apintMstReferType = G_CON_MASTER_REFER_TYPE_TENPO_SHIIRE_SELECTION 
            End If 
        End If

		afGetEigyoshoSelectFlg = True
	End Select
	Set xParameterList = Nothing

End Function


Function selectExistAllEigyoshoControlFlg()
    '************************************************************************
    '*  関数名      : Function afselectExistAll()
    '*  機能概要    : ログイン営業所CD = 0 かつ M_仕入先.営業所無しユーザ全営業所操作フラグ = True であるかどうか判定
    '*  引数        : なし
	'*  戻り値      : True/False
    '*  備考        :
	'*  更新履歴    : Rev 23.4.28 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
    '************************************************************************
	Dim xSql
	Dim xParameterList
    Dim rListTbl()
    Dim rListCnt
    selectExistAllEigyoshoControlFlg = False
	Set xParameterList = New ParameterList
	
	xSql = "SELECT"
	xSql = xSql & " [M_仕入先].[営業所無しユーザ全営業所操作フラグ]"
	xSql = xSql & " FROM [M_仕入先] WITH(NOLOCK)" 
	xSql = xSql & " WHERE [M_仕入先].[仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)			'仕入先CD:Numeric(8, 0)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, rListCnt, rListTbl, "selectExistAllEigyoshoControlFlg(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_SUCCESS
		'SQL_SUCCESS
        If apintLogonEigyoshoCd = 0 Then
	        apEigyoshoResultFlg = rListTbl(0, 0)
        End If
		selectExistAllEigyoshoControlFlg = True
	Case Else
	End Select
	Set xParameterList = Nothing

End Function

Function selectExistTohoOrderingGroupUseFlg()
    '************************************************************************
    '*  関数名      : Function selectExistTohoOrderingGroupUseFlg()
    '*  機能概要    : M_企業仕入先.ﾄｰﾎｰ発注グループ利用フラグ = 1 の企業仕入先が存在するかどうか判定
    '*  引数        : なし
	'*  戻り値      : True/False
    '*  備考        :
	'*  更新履歴    : Rev 24.1.15  V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263）新規作成 by 白水
   '************************************************************************
	Dim xSql
	Dim xParameterList
    selectExistTohoOrderingGroupUseFlg = False
    Set xParameterList = New ParameterList
	
	xSql = "SELECT"
	xSql = xSql & " [M_企業仕入先].[企業CD]"
	xSql = xSql & " FROM [M_企業仕入先] WITH(NOLOCK)" 
	xSql = xSql & " WHERE [M_企業仕入先].[仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)			'仕入先CD:Numeric(8, 0)
    xSql = xSql & " AND [M_企業仕入先].[ﾄｰﾎｰ発注グループ利用フラグ] = 1"
	
	Select Case cfIsExistData_Param(xSql, xParameterList, "selectExistTohoOrderingGroupUseFlg(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) 
	Case SQL_NG
	    selectExistTohoOrderingGroupUseFlg = False
    Case SQL_DATA_NONE
        selectExistTohoOrderingGroupUseFlg = True
    Case Else
		'SQL_SUCCESS
		apExistTohoOrderingGroupUseFlg = True
        selectExistTohoOrderingGroupUseFlg = True
	End Select
	Set xParameterList = Nothing

End Function

Function afGetSpecialLbl(ByRef rstrSpecialLbl)
'************************************************************************
'*  関数名      : Function afGetSpecialLbl()
'*  機能概要    : ラベルの特別置換データを取得する
'*  引数        : ByRef rstrSpecialLbl : 置換ラベル(OUT)
'*  備考        :
'*  更新履歴    : Rev 14.9.4 新規作成 by 森川
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	afGetSpecialLbl = False
	Call csMonitorLog("meisai_vbs.asp", "afGetSpecialLbl")
	Set xParameterList = New ParameterList
	
	xSql = "SELECT"
	xSql = xSql & " [置換ﾗﾍﾞﾙ]"
	xSql = xSql & " FROM [MNT_特別ﾗﾍﾞﾙ置換] WITH(NOLOCK)"
	xSql = xSql & " WHERE [企業区分] = 2"
	xSql = xSql & " AND [企業CD] = ?"
	xSql = xSql & " AND [元ﾗﾍﾞﾙ] = '納品日'"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)			'仕入先CD:Numeric(8, 0)
	
	Call csSQLMonitorLog("meisai_vbs.asp", "afGetSpecialLbl", xSql, xParameterList)
	Select Case cfGetSearchData_Param(xSql, xParameterList, rstrSpecialLbl, "afGetSpecialLbl(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	Case SQL_DATA_NONE
		rstrSpecialLbl  = "納品日"
		afGetSpecialLbl = True
	Case Else
		'SQL_SUCCESS
		afGetSpecialLbl = True
	End Select
	Set xParameterList = Nothing

End Function

Function afGetHacchuKihonData(ByRef rintSpecialFormatFlg, Byref rintNouhinsakiFlg)
'************************************************************************
'*  関数名      : Function afGetSpecialLbl()
'*  機能概要    : [M_発注基本]のデータを取得する
'*  引数        : ByRef rintSpecialFormatFlg : 食材特殊フォーマット使用ﾌﾗｸﾞ(OUT)
'*              : ByRef rintNouhinsakiFlg    : 納品先使用ﾌﾗｸﾞ(OUT)
'*  備考        :
'*  更新履歴    : Rev 14.9.4 新規作成 by 森川
'*              : Rev 23.4.28 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'************************************************************************
    Dim xSql
	Dim xParameterList
	Dim xTempTbl()
	Dim xTempCnt
	Dim xArray
	Dim xIdx
	
	afGetHacchuKihonData = False
	Call csMonitorLog("meisai_vbs.asp", "afGetHacchuKihonData1")
	Set xParameterList = New ParameterList
	
	xSql = "SELECT"
	xSql = xSql & " IsNull(Max([食材特殊フォーマット使用ﾌﾗｸﾞ]),0) AS 食材特殊フォーマット使用ﾌﾗｸﾞ"
	xSql = xSql & ",IsNull(Max([納品先使用ﾌﾗｸﾞ]),0) AS 食材特殊フォーマット使用ﾌﾗｸﾞ"
	xSql = xSql & " FROM [M_発注基本] WITH(NOLOCK)"
	xSql = xSql & " WHERE [企業CD] IN ("
	xSql = xSql & "     SELECT DISTINCT [M_企業仕入先].[企業CD]"
	xSql = xSql & "     FROM [M_企業仕入先] WITH(NOLOCK)"
	xSql = xSql & "     INNER JOIN [M_店舗仕入先選択] WITH(NOLOCK)"
	xSql = xSql & "     ON [M_店舗仕入先選択].[企業CD] = [M_企業仕入先].[企業CD]"
	xSql = xSql & "     AND [M_店舗仕入先選択].[仕入先CD] = [M_企業仕入先].[仕入先CD]"
	xSql = xSql & "     LEFT JOIN [M_仕入先営業所設定] WITH(NOLOCK)"
	xSql = xSql & "     ON [M_仕入先営業所設定].[企業CD] = [M_店舗仕入先選択].[企業CD]"
	xSql = xSql & "     AND [M_仕入先営業所設定].[店舗CD] = [M_店舗仕入先選択].[店舗CD]"
	xSql = xSql & "     AND [M_仕入先営業所設定].[仕入先CD] = [M_店舗仕入先選択].[仕入先CD]"
    xSql = xSql & "     LEFT JOIN [M_仕入先] WITH(NOLOCK)"
	xSql = xSql & "     ON [M_仕入先].[仕入先CD] = [M_店舗仕入先選択].[仕入先CD]"
	xSql = xSql & "     WHERE [M_企業仕入先].[仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)			'仕入先CD:Numeric(8, 0)
	If apstrKigyoCd <> 0 Then
		xArray = Split(apstrKigyoCd, ",")
		xSql = xSql & " AND [M_企業仕入先].[企業CD] IN ("
		For xIdx = 0 To UBound(xArray)
			If xIdx > 0 Then
				xSql = xSql & ", ?"
			Else
				xSql = xSql & "?"
			End If
			Call xParameterList.AddNumeric(cfTryCLng(xArray(xIdx),0), 8, 0)		'企業CD, numeric(8, 0)
			Call csMonitorLog("meisai_vbs.asp", "afGetHacchuKihonData2")
		Next
		xSql = xSql & ")"
	End If
	If apEigyoshoResultFlg or apExistTohoOrderingGroupUseFlg  Then
		'営業所セレクトボックスが表示の場合
		Select Case CInt(apintSelectEigyoshoCd)
			Case 9999
				'営業所セレクトで"全ての営業所"を選択の場合
				'　トーホー発注グループ利用企業仕入先→全営業所×全店で取引が発生しうるため、対象企業仕入先は全て抽出
				xSql = xSql & " AND ([M_企業仕入先].[ﾄｰﾎｰ発注グループ利用フラグ] = 1"
				If CInt(apintLogonEigyoshoCd) > 0 Then
					'営業所ありユーザの場合
					'　自営業所と取引のある店舗は全て表示
					xSql = xSql & " OR [M_仕入先営業所設定].[営業所CD] = ?"
					Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)		'ログオン営業所CD, numeric(3, 0)
				Else
					'営業所なしユーザの場合
					'　営業所無しユーザ全営業所操作フラグが立っている仕入先の場合はすべての営業所のデータを表示
					'　そうでなければ営業所無しと取引のある店舗は全て表示
					xSql = xSql & " OR [M_仕入先].[営業所無しユーザ全営業所操作フラグ] = 1"
					xSql = xSql & " OR [M_仕入先営業所設定].[営業所CD] IS NULL"
				End If
				xSql = xSql & ")" 
			Case 0
				'営業所セレクトで"営業所無し"を選択の場合
				xSql = xSql & " AND [M_仕入先営業所設定].[営業所CD] IS NULL"
				If CInt(apintSelectEigyoshoCd) <> CInt(apintLogonEigyoshoCd) Then
					'ログオン営業所と営業所セレクト選択が異なる場合
					'　発注グループ利用企業仕入先のみを表示可とする
					xSql = xSql & " AND [M_企業仕入先].[ﾄｰﾎｰ発注グループ利用フラグ] = 1"
				End If
				Call csMonitorLog("meisai_vbs.asp", "afGetHacchuKihonData3")
			Case Else
				'営業所セレクトで営業所選択が有る場合
				xSql = xSql & " AND [M_仕入先営業所設定].[営業所CD] = ?"
				Call xParameterList.AddNumeric(apintSelectEigyoshoCd, 3, 0)		'選択営業所CD, numeric(3, 0)
				If CInt(apintSelectEigyoshoCd) <> CInt(apintLogonEigyoshoCd) Then
					'ログオン営業所と営業所セレクト選択が異なる場合
					'　発注グループ利用企業仕入先のみを表示可とする
					xSql = xSql & " AND ([M_企業仕入先].[ﾄｰﾎｰ発注グループ利用フラグ] = 1"
					If CInt(apintLogonEigyoshoCd) = 0 Then
						'営業所無しユーザの場合
						'　営業所無しユーザ全営業所操作フラグが立っている仕入先の場合はすべての営業所のデータを表示
						xSql = xSql & " OR [M_仕入先].[営業所無しユーザ全営業所操作フラグ] = 1"
					End If
					xSql = xSql & ")"
				End If
				Call csMonitorLog("meisai_vbs.asp", "afGetHacchuKihonData3")
		End Select
	Else
		' 営業所セレクトボックスが非表示の場合
		If CInt(apintLogonEigyoshoCd) <> 0 Then
			'ログイン営業所CDが0ではない場合
			xSql = xSql & " AND [M_仕入先営業所設定].[営業所CD] = ?"
			Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)			'ﾛｸﾞｵﾝ営業所CD, numeric(3, 0)
			Call csMonitorLog("meisai_vbs.asp", "afGetHacchuKihonData3")
		ElseIf CInt(apintEigyoshoSelectCd) <> CInt(P_CON_OUTPUTTARGET_ALLEIGYOSHO) Then
			'ログイン営業所CDが0 かつ 営業所抽出対象区分が全営業所対象ではない場合
			xSql = xSql & " AND [M_仕入先営業所設定].[営業所CD] IS NULL"
			Call csMonitorLog("meisai_vbs.asp", "afGetHacchuKihonData3")
		End If
	End If
	xSql = xSql & ")"
	
	Call csSQLMonitorLog("meisai_vbs.asp", "afGetHacchuKihonData", xSql, xParameterList)
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetHacchuKihonData(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	Case SQL_DATA_NONE
		rintSpecialFormatFlg = 0
		rintNouhinsakiFlg = 0
		afGetHacchuKihonData = True
	Case Else
		'SQL_SUCCESS
		rintSpecialFormatFlg = cfTryCInt(xTempTbl(0,0),0)
		rintNouhinsakiFlg = cfTryCInt(xTempTbl(1,0),0)
		afGetHacchuKihonData = True
	End Select
	
	Set xParameterList = Nothing
	
    
    
End Function

'******
'*----- ワーク作成の関数群
'******

Function afDeleteWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afDeleteWork_MeisaiSearch
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afDeleteWork_MeisaiSearch = False
	Call csMonitorLog("meisai_vbs.asp", "afDeleteWork_MeisaiSearch")
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "DELETE FROM [SVJ_受注予定照会2014] "
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	
	Call csSQLMonitorLog("meisai_vbs.asp", "afDeleteWork_MeisaiSearch", xSql, xParameterList)
	'DELETE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteWork_MeisaiSearch(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afDeleteWork_MeisaiSearch = True
	
End Function


Function afInsertWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch
'*  機能概要    : 検索結果をワークテーブルに登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
'*              : Rev 17.9.5 【保守対応】(20170810 返品伝票加算調査)返品伝票が加算されてしまうバグを修正 by 藤本
'*              : Rev 17.10.10 No.17_030  ソフトメリット連携時の固有データのcsvダウンロード機能追加（s-707）by 藤本
'*              : Rev 17.12.11 【保守対応】検索実行時の内部エラー対応 by 末永
'*              : Rev 18.8.29  【保守対応】数量表示不具合対応(help-2978 s-886) by tamura
'*              : Rev 18.10.31 全営業所の受注予定照会DL機能(s-895) by 石川
'*              : Rev 20.1.30  No.34 店舗価格、本部価格の表示の改修（s-1014） by 松尾
'*              : Rev 21.10.20 【保守対応】 No.296 受注予定照会で検索条件によって数量が異なる不具合(help-7137) by 松尾
'*              : Rev 23.3.14  【保守対応】V2A9-533 受注予定照会 タイムアウトエラー対応(help-9155) by 末永
'*              : Rev 23.4.24  【保守対応】V2A9-673 タイムアウトエラー（受注予定照会）対応(help-9386) by 末永
'*              : Rev 23.4.28 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'*              : Rev 24.1.15  V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 白水
'*              : Rev 24.11.18 【保守対応】V2A9-1164 受注予定照会のタイムアウトエラー対応(help-12824) by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xArray
	Dim xIdx
    Dim xObjArgument

    '店舗使用食材サブクエリ生成用
    Set xObjArgument = New Argument_TenpoShiyoShokuzai
    xObjArgument.Select_ShiiresakiItem = True
	
	afInsertWork_MeisaiSearch = False
	Call csMonitorLog("meisai_vbs.asp", "afInsertWork_MeisaiSearch1")
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO [SVJ_受注予定照会2014] "
	xSql = xSql & "([SESSIONID]"
	xSql = xSql & ",[作成日時]"
	xSql = xSql & ",[企業CD]"
	xSql = xSql & ",[企業名称]"
	xSql = xSql & ",[店舗CD]"
	xSql = xSql & ",[店舗名称]"
	xSql = xSql & ",[仕入先CD]"
	xSql = xSql & ",[営業所CD]"
	xSql = xSql & ",[納品日]"
	xSql = xSql & ",[曜日]"
	xSql = xSql & ",[企業食材CD]"
	xSql = xSql & ",[業者食材CD]"
	xSql = xSql & ",[業者食材名称]"
	xSql = xSql & ",[規格]"
	xSql = xSql & ",[入数]"
	xSql = xSql & ",[受注予定数量]"
	xSql = xSql & ",[発注単位]"
	xSql = xSql & ",[受注予定金額]"
	If apintSpecialFormatFlg = 1 Then
	'--*[M_発注基本].[食材特殊フォーマットフラグ]=1の場合のみ
	    xSql = xSql & ",[自社管理項目]"
	    Call csMonitorLog("meisai_vbs.asp", "afInsertWork_MeisaiSearch2")
	End If
	xSql = xSql & ",[部門CD]"
	If apintNouhinsakiFlg = 1 Then
	'--*[M_発注基本].[納品先使用フラグ]=1の場合のみ
	    xSql = xSql & ",[納品先CD]"
	    xSql = xSql & ",[納品先名称]"
	    xSql = xSql & ",[納品先住所]"
	    Call csMonitorLog("meisai_vbs.asp", "afInsertWork_MeisaiSearch3")
	End If
	xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
	xSql = xSql & ",[配送ﾊﾟﾀｰﾝ名称]"
	xSql = xSql & ",[食材表示単位]"
    If apblnDownloadFlg Then
	    xSql = xSql & ",[発注書兼納品書番号] "
	    xSql = xSql & ",[実施日] "
	    xSql = xSql & ",[食種名] "
	    xSql = xSql & ",[提供時間CD] "
	    xSql = xSql & ",[提供時間名称] "
	    xSql = xSql & ",[料理名] "
	    xSql = xSql & ",[発注者] "
	    xSql = xSql & ",[責任者] "
    End If
	xSql = xSql & ") "
	xSql = xSql & "SELECT"
	xSql = xSql & " ? AS [SESSIONID]"
	xSql = xSql & ",? AS [作成日時]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	xSql = xSql & ",Wk_企業店舗情報.[企業CD]"
	xSql = xSql & ",Wk_企業店舗情報.[企業略称]"
	xSql = xSql & ",Wk_企業店舗情報.[店舗CD]"
	xSql = xSql & ",Wk_企業店舗情報.[店舗名称]"
	xSql = xSql & ",Wk_企業店舗情報.[仕入先CD]"
	xSql = xSql & ",Wk_企業店舗情報.[営業所CD]"
	xSql = xSql & ",IsNull(Wk_受注予定情報.[納品日],'') AS 納品日"
	xSql = xSql & ", CASE WHEN [M_祝祭日].[年月日] IS NOT NULL THEN 'red'"
	xSql = xSql & "  ELSE (CASE DATEPART(dw, Wk_受注予定情報.[納品日])"
	xSql = xSql & "         WHEN 1 THEN 'red'"
	xSql = xSql & "         WHEN 7 THEN 'blue'"
	xSql = xSql & "         ELSE '' END)"
	xSql = xSql & "  END AS 曜日"
	xSql = xSql & ",IsNull(Wk_受注予定情報.[企業食材CD],'') AS 企業食材CD"
	xSql = xSql & ",IsNull( CASE WHEN Wk_企業店舗食材.[新仕入先開始日] > Wk_受注予定情報.[納品日] THEN Wk_企業店舗食材.[業者食材CD] ELSE Wk_企業店舗食材.[新業者食材CD] END , '')"
	xSql = xSql & ",IsNull( CASE WHEN Wk_企業店舗食材.[新仕入先開始日] > Wk_受注予定情報.[納品日] THEN Wk_企業店舗食材.[業者食材名称] ELSE Wk_企業店舗食材.[新業者食材名称] END , '')"
	xSql = xSql & ",IsNull( CASE WHEN Wk_企業店舗食材.[新仕入先開始日] > Wk_受注予定情報.[納品日] THEN Wk_企業店舗食材.[規格] ELSE Wk_企業店舗食材.[新規格] END , '')"
	xSql = xSql & ",COALESCE( Wk_受注予定情報.ﾄｰﾎｰ発注単位数, CASE WHEN Wk_企業店舗食材.[新仕入先開始日] > Wk_受注予定情報.[納品日] THEN Wk_企業店舗食材.[発注入数] ELSE Wk_企業店舗食材.[新発注入数] END , 1)"
	xSql = xSql & ",SUM(CASE WHEN 発注単位フラグ = 1 THEN COALESCE( Wk_受注予定情報.ﾄｰﾎｰ発注単位数, CASE WHEN Wk_企業店舗食材.[新仕入先開始日] > Wk_受注予定情報.[納品日] THEN Wk_企業店舗食材.[発注入数] ELSE Wk_企業店舗食材.[新発注入数] END , 1) * Wk_受注予定情報.[受注予定数量] ELSE Wk_受注予定情報.[受注予定数量] END) "
    If apintDisplayTanni = P_CON_DISPLAY_TANNI_TANKA Then
	'単価単位選択時
		xSql = xSql & ",[M_単位].[単位名称] AS 発注単位"	
	Else
	'発注単位選択時は
		xSql = xSql & ",IsNull( Wk_受注予定情報.ﾄｰﾎｰ発注単位, [M_単位].[単位名称]) AS 発注単位"
	End If
	xSql = xSql & ",SUM(Wk_受注予定情報.[受注予定金額])"
	If apintSpecialFormatFlg = 1 Then
	'--*[M_発注基本].[食材特殊フォーマットフラグ]=1の場合のみ
	    xSql = xSql & ",Wk_企業店舗食材.[自社管理項目]"
	    Call csMonitorLog("meisai_vbs.asp", "afInsertWork_MeisaiSearch4")
	End If
	
	xSql = xSql & ",IsNull(Wk_受注予定情報.[部門CD],0)"
	If apintNouhinsakiFlg = 1 Then
	'--*[M_発注基本].[納品先使用フラグ]=1の場合のみ
	    xSql = xSql & ",[M_納品先].[納品先CD]"
	    xSql = xSql & ",[M_納品先].[納品先名称]"
	    xSql = xSql & ",[M_納品先].[納品先住所]"
	    Call csMonitorLog("meisai_vbs.asp", "afInsertWork_MeisaiSearch5")
	End If
	xSql = xSql & ",IsNull(Wk_受注予定情報.[配送ﾊﾟﾀｰﾝCD], -999) AS 配送ﾊﾟﾀｰﾝCD"       '※0は基本配送なのでデータが無い場合は-999で判断する
	xSql = xSql & ",IsNull(Wk_仕入先配送ﾊﾟﾀｰﾝ.[配送ﾊﾟﾀｰﾝ名称], '') AS 配送ﾊﾟﾀｰﾝ名称"
	xSql = xSql & ",? AS [食材表示単位]"
   Call xParameterList.AddVarchar(cfIIf(apintDisplayTanni = P_CON_DISPLAY_TANNI_TANKA, "単価単位", "発注単位"), 8)			'食材表示単位, Varchar(8)
    If apblnDownloadFlg Then
	    xSql = xSql & ",ISNULL(Wk_受注予定情報.[発注書兼納品書番号], 0) AS 発注書兼納品書番号 "
	    xSql = xSql & ",ISNULL(Wk_受注予定情報.[実施日], '') AS 実施日 "
	    xSql = xSql & ",ISNULL(Wk_受注予定情報.[食種名], '') AS 食種名 "
	    xSql = xSql & ",ISNULL(Wk_受注予定情報.[提供時間CD], 0) AS 提供時間CD "
	    xSql = xSql & ",ISNULL(MNT_提供時間.[提供時間名称],'') AS 提供時間名称 "
	    xSql = xSql & ",ISNULL(Wk_受注予定情報.[料理名], '') AS 料理名 "
	    xSql = xSql & ",ISNULL(Wk_受注予定情報.[発注者], '') AS 発注者 "
	    xSql = xSql & ",ISNULL(Wk_受注予定情報.[責任者], '') AS 責任者 "
    End If
	
	'===FROM句【Wk_企業店舗情報】================================================================
	xSql = xSql & " FROM ("
	xSql = xSql & " SELECT"
	xSql = xSql & "  [M_企業].[企業CD]"
	xSql = xSql & " ,[M_企業].[企業略称]"
	xSql = xSql & " ,[M_店舗].[店舗CD]"
	xSql = xSql & " ,[M_店舗].[店舗名称]"
	xSql = xSql & " ,[M_店舗仕入先選択].[仕入先CD]"
	xSql = xSql & " ,IsNull([M_仕入先営業所設定].[営業所CD],0) AS 営業所CD"
	xSql = xSql & " FROM [M_店舗仕入先選択] WITH(NOLOCK)"
	
	If InStr(P_CON_USE_LOOPJOIN_SHIIRESAKICD, "," & aplngLogonShiiresakiCd & ",") > 0 Then
		xSql = xSql & " LEFT LOOP JOIN [M_仕入先営業所設定] WITH(NOLOCK)"
	Else
		xSql = xSql & " LEFT JOIN [M_仕入先営業所設定] WITH(NOLOCK)"
	End If
	
	xSql = xSql & " ON [M_仕入先営業所設定].[企業CD] = [M_店舗仕入先選択].[企業CD]"
	xSql = xSql & " AND [M_仕入先営業所設定].[店舗CD] = [M_店舗仕入先選択].[店舗CD]"
	xSql = xSql & " AND [M_仕入先営業所設定].[仕入先CD] = [M_店舗仕入先選択].[仕入先CD]"
	
	xSql = xSql & " INNER JOIN [M_企業仕入先] WITH(NOLOCK)"
	xSql = xSql & " ON [M_企業仕入先].[企業CD] = [M_店舗仕入先選択].[企業CD]"
	xSql = xSql & " AND [M_企業仕入先].[仕入先CD] = [M_店舗仕入先選択].[仕入先CD]"
	
	xSql = xSql & " INNER JOIN [M_企業] WITH(NOLOCK)"
	xSql = xSql & " ON [M_企業].[企業CD] = [M_店舗仕入先選択].[企業CD]"
	
	xSql = xSql & " INNER JOIN [M_店舗] WITH(NOLOCK)"
	xSql = xSql & " ON [M_店舗].[企業CD] = [M_店舗仕入先選択].[企業CD]"
	xSql = xSql & " AND [M_店舗].[店舗CD] = [M_店舗仕入先選択].[店舗CD]"
	
    xSql = xSql & " LEFT JOIN [M_仕入先] WITH(NOLOCK)"
	xSql = xSql & " ON [M_仕入先].[仕入先CD] = [M_店舗仕入先選択].[仕入先CD]"
	xSql = xSql & " WHERE [M_店舗仕入先選択].[仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)			'ﾛｸﾞｵﾝ仕入先CD, numeric(8, 0)

	'営業所セレクトボックスが表示の場合
	If apEigyoshoResultFlg or apExistTohoOrderingGroupUseFlg Then
		'営業所セレクトボックスが表示の場合
		Select Case CInt(apintSelectEigyoshoCd)
			Case 9999
				'営業所セレクトで"全ての営業所"を選択の場合
				'　トーホー発注グループ利用企業仕入先→全営業所×全店で取引が発生しうるため、対象企業仕入先は全て抽出
				xSql = xSql & " AND ([M_企業仕入先].[ﾄｰﾎｰ発注グループ利用フラグ] = 1"
				If CInt(apintLogonEigyoshoCd) > 0 Then
					'営業所ありユーザの場合
					'　自営業所と取引のある店舗は全て表示
					xSql = xSql & " OR [M_仕入先営業所設定].[営業所CD] = ?"
					Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)		'ログオン営業所CD, numeric(3, 0)
				Else
					'営業所なしユーザの場合
					'　営業所無しユーザ全営業所操作フラグが立っている仕入先の場合はすべての営業所のデータを表示
					'　そうでなければ営業所無しと取引のある店舗は全て表示
					xSql = xSql & " OR [M_仕入先].[営業所無しユーザ全営業所操作フラグ] = 1"
					xSql = xSql & " OR [M_仕入先営業所設定].[営業所CD] IS NULL"
				End If
				xSql = xSql & ")" 
			Case 0
				'営業所セレクトで"営業所無し"を選択の場合
				xSql = xSql & " AND [M_仕入先営業所設定].[営業所CD] IS NULL"
				If CInt(apintSelectEigyoshoCd) <> CInt(apintLogonEigyoshoCd) Then
					'ログオン営業所と営業所セレクト選択が異なる場合
					'　発注グループ利用企業仕入先のみを表示可とする
					xSql = xSql & " AND [M_企業仕入先].[ﾄｰﾎｰ発注グループ利用フラグ] = 1"
				End If
				Call csMonitorLog("meisai_vbs.asp", "afGetHacchuKihonData3")
			Case Else
				'営業所セレクトで営業所選択が有る場合
				xSql = xSql & " AND [M_仕入先営業所設定].[営業所CD] = ?"
				Call xParameterList.AddNumeric(apintSelectEigyoshoCd, 3, 0)		'選択営業所CD, numeric(3, 0)
				If CInt(apintSelectEigyoshoCd) <> CInt(apintLogonEigyoshoCd) Then
					'ログオン営業所と営業所セレクト選択が異なる場合
					'　発注グループ利用企業仕入先のみを表示可とする
					xSql = xSql & " AND ([M_企業仕入先].[ﾄｰﾎｰ発注グループ利用フラグ] = 1"
					If CInt(apintLogonEigyoshoCd) = 0 Then
						'営業所無しユーザの場合
						'　営業所無しユーザ全営業所操作フラグが立っている仕入先の場合はすべての営業所のデータを表示
						xSql = xSql & " OR [M_仕入先].[営業所無しユーザ全営業所操作フラグ] = 1"
					End If
					xSql = xSql & ")"
				End If
				Call csMonitorLog("meisai_vbs.asp", "afGetHacchuKihonData3")
		End Select
	Else
		'営業所セレクトボックスが非表示の場合
		If CInt(apintLogonEigyoshoCd) <> 0 Then
			xSql = xSql & " AND [M_仕入先営業所設定].[営業所CD] = ?"
			Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)			    'ﾛｸﾞｵﾝ営業所CD, numeric(3, 0)
			Call csMonitorLog("meisai_vbs.asp", "afInsertWork_MeisaiSearch6")
		Else
			'営業所抽出対象区分が全営業所の場合、全営業所を抽出対象にする([営業所CD] IS NULLは条件にしない)
			If CInt(apintEigyoshoSelectCd) <> CInt(P_CON_OUTPUTTARGET_ALLEIGYOSHO) Then
				xSql = xSql & " AND [M_仕入先営業所設定].[営業所CD] IS NULL"
			End If
			Call csMonitorLog("meisai_vbs.asp", "afInsertWork_MeisaiSearch7")
		End If
	End If

	If apstrKigyoCd <> 0 Then
		xArray = Split(apstrKigyoCd, ",")
		xSql = xSql & " AND [M_店舗仕入先選択].[企業CD] IN ("
		For xIdx = 0 To UBound(xArray)
			If xIdx > 0 Then
				xSql = xSql & ", ?"
			Else
				xSql = xSql & "?"
			End If
			Call xParameterList.AddNumeric(cfTryCLng(xArray(xIdx),0), 8, 0)		'企業CD, numeric(8, 0)
			Call csMonitorLog("meisai_vbs.asp", "afInsertWork_MeisaiSearch7")
		Next
		xSql = xSql & ")"
	End If
	xSql = xSql & " ) AS Wk_企業店舗情報"
	
	'===[M_企業修正]のJOIN（閉店判断用）================================================================
	xSql = xSql & " LEFT JOIN [M_企業修正] WITH(NOLOCK)"
	xSql = xSql & " ON [M_企業修正].[企業CD] = Wk_企業店舗情報.[企業CD]"
	
	'===[M_店舗詳細]のJOIN（閉店判断用）================================================================
	xSql = xSql & " LEFT JOIN [M_店舗詳細] WITH(NOLOCK)"
	xSql = xSql & " ON [M_店舗詳細].[企業CD] = Wk_企業店舗情報.[企業CD]"
	xSql = xSql & " AND [M_店舗詳細].[店舗CD] = Wk_企業店舗情報.[店舗CD]"
	
	'===受注予定情報のJOIN【WK_受注予定情報】================================================================
	If apintShukeiTanni = P_CON_SHUKEI_TANNI_KIKAN Then
	    xSql = xSql & " LEFT JOIN ("
	    Call csMonitorLog("meisai_vbs.asp", "afInsertWork_MeisaiSearch8")
	Else
	    xSql = xSql & " INNER JOIN ("
	    Call csMonitorLog("meisai_vbs.asp", "afInsertWork_MeisaiSearch9")
	End If
	xSql = xSql & " SELECT"
	xSql = xSql & "  TMP_受注予定情報.[企業CD]"
	xSql = xSql & " ,TMP_受注予定情報.[店舗CD]"
	xSql = xSql & " ,TMP_受注予定情報.[部門CD]"
	xSql = xSql & " ,TMP_受注予定情報.[仕入先CD]"
	xSql = xSql & " ,TMP_受注予定情報.[営業所CD]"
	xSql = xSql & " ,TMP_受注予定情報.[納品日]"
	xSql = xSql & " ,TMP_受注予定情報.[企業食材CD]"
	xSql = xSql & " ,TMP_受注予定情報.[配送ﾊﾟﾀｰﾝCD]"
	xSql = xSql & " ,SUM(TMP_受注予定情報.[受注予定数量]) AS 受注予定数量"
	xSql = xSql & " ,SUM(TMP_受注予定情報.[受注予定金額]) AS 受注予定金額"
    If apblnDownloadFlg Then
	    xSql = xSql & " ,TMP_受注予定情報.[発注書兼納品書番号] "
	    xSql = xSql & " ,TMP_受注予定情報.[実施日] "
	    xSql = xSql & " ,TMP_受注予定情報.[食種名] "
	    xSql = xSql & " ,TMP_受注予定情報.[提供時間CD] "
	    xSql = xSql & " ,TMP_受注予定情報.[料理名] "
	    xSql = xSql & " ,TMP_受注予定情報.[発注者] "
	    xSql = xSql & " ,TMP_受注予定情報.[責任者] "
    End If
	xSql = xSql & " ,TMP_受注予定情報.発注単位フラグ "
	xSql = xSql & " ,TMP_受注予定情報.ﾄｰﾎｰ発注単位 "
	xSql = xSql & " ,TMP_受注予定情報.ﾄｰﾎｰ発注単位数 "
	
	'---◆FROM句【TMP_受注予定情報】◆---
	xSql = xSql & " FROM ("
	
	'--●[H_発注F]の情報取得●--
	xSql = xSql & " SELECT"
	xSql = xSql & "  [H_発注F].[企業CD]"
	xSql = xSql & " ,[H_発注F].[店舗CD]"
	xSql = xSql & " ,[H_発注F].[部門CD]"
	xSql = xSql & " ,[H_発注F].[仕入先CD]"
	xSql = xSql & " ,[H_発注F].[営業所CD]"
	xSql = xSql & " ,[H_発注F].[納品日]"
	xSql = xSql & " ,[H_発注F].[企業食材CD]"
	xSql = xSql & " ,[H_発注F].[配送ﾊﾟﾀｰﾝCD]"
	xSql = xSql & " ,SUM([H_発注F].[発注数量]) AS 受注予定数量"
	xSql = xSql & " ,SUM([H_発注F].[発注金額]) AS 受注予定金額"
    If apblnDownloadFlg Then
	    xSql = xSql & " ,[H_発注F].[発注書兼納品書番号] "
	    xSql = xSql & " ,[H_発注F].[実施日] "
	    xSql = xSql & " ,[H_発注F].[食種名] "
	    xSql = xSql & " ,[H_発注F].[提供時間CD] "
	    xSql = xSql & " ,[H_発注F].[料理名] "
	    xSql = xSql & " ,[H_発注F].[発注者] "
	    xSql = xSql & " ,[H_発注F].[責任者] "
    End If
	xSql = xSql & " ,1 AS 発注単位フラグ "
    xSql = xSql & " ,NULL AS ﾄｰﾎｰ発注単位"
	xSql = xSql & " ,NULL AS ﾄｰﾎｰ発注単位数"
	xSql = xSql & " FROM [H_発注F] WITH(NOLOCK)"
	
	If apstrShiwakeGroupCd <> "0" Or apstrShokuzaiCodeFrom <> "" Or apstrShokuzaiCodeTo <> "" _
	 Or apstrShokuzaiCode <> "" Or apstrShokuzaiName <> "" Then
	    '--INNER JOIN(食材条件の絞込用)--
	    xSql = xSql & " INNER JOIN (" & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument) & ") AS 店舗使用食材 "
		xSql = xSql & " ON 店舗使用食材.[企業CD] = [H_発注F].[企業CD]"
		xSql = xSql & " AND 店舗使用食材.[店舗CD] = [H_発注F].[店舗CD]"
	    xSql = xSql & " AND 店舗使用食材.[仕入先CD] = [H_発注F].[仕入先CD]"
	    xSql = xSql & " AND 店舗使用食材.[企業食材CD] = [H_発注F].[企業食材CD]"
        xSql = xSql & " AND 店舗使用食材.開始日 <= [H_発注F].[納品日]"
        xSql = xSql & " AND 店舗使用食材.終了日 >  [H_発注F].[納品日]"
	    Call csMonitorLog("meisai_vbs.asp", "afInsertWork_MeisaiSearch10")
	End If
	
	'--WHERE句--
	xSql = xSql & " WHERE [H_発注F].[納品日] BETWEEN ? AND ?"
	Call xParameterList.AddVarchar(apdateNouhinbiFrom, 10)			'納品日, varchar(10)
	Call xParameterList.AddVarchar(apdateNouhinbiTo, 10)			'納品日, varchar(10)
	xSql = xSql & " AND [H_発注F].[仕入先CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)			'ﾛｸﾞｵﾝ仕入先CD, numeric(8, 0)    
	If apEigyoshoResultFlg or apExistTohoOrderingGroupUseFlg  Then
		'営業所セレクトボックスが表示の場合
		Select Case apintSelectEigyoshoCd
			Case 9999
				'営業所セレクトで"全ての営業所"を選択の場合、営業所CDで絞り込みを行わない。
			Case Else
				'営業所セレクトで営業所選択が有る場合
				xSql = xSql & " AND [H_発注F].[営業所CD] = ?"
				Call xParameterList.AddNumeric(apintSelectEigyoshoCd, 3, 0) '選択営業所CD, numeric(3, 0)
				Call csMonitorLog("meisai_vbs.asp", "afInsertWork_MeisaiSearch6")
		End Select
	Else
		'営業所セレクトボックスが非表示の場合
		'営業所ログイン = 0 かつ営業所抽出対象区分が全営業所対象の場合、営業所は条件にしない
		If apintLogonEigyoshoCd = 0 And apintEigyoshoSelectCd = P_CON_OUTPUTTARGET_ALLEIGYOSHO Then
		Else
			xSql = xSql & " AND [H_発注F].[営業所CD] = ?"
			Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)			'ﾛｸﾞｵﾝ営業所CD, numeric(3, 0)
		End If
	End If
	xSql = xSql & " AND [H_発注F].[発注締フラグ] = 0"
	xSql = xSql & " AND [H_発注F].[発注数量] <> 0"
	If apstrKigyoCd <> 0 Then
		xArray = Split(apstrKigyoCd, ",")
		xSql = xSql & " AND [H_発注F].[企業CD] IN ("
		For xIdx = 0 To UBound(xArray)
			If xIdx > 0 Then
				xSql = xSql & ", ?"
			Else
				xSql = xSql & "?"
			End If
			Call xParameterList.AddNumeric(cfTryCLng(xArray(xIdx),0), 8, 0)		'企業CD, numeric(8, 0)
			Call csMonitorLog("meisai_vbs.asp", "afInsertWork_MeisaiSearch11")
		Next
		xSql = xSql & ")"
	End If
	If apstrHaisouPatternCd <> "-999" Then
		xArray = Split(apstrHaisouPatternCd, ",")
		xSql = xSql & " AND [H_発注F].[配送ﾊﾟﾀｰﾝCD] IN ("
		For xIdx = 0 To UBound(xArray)
			If xIdx > 0 Then
				xSql = xSql & ", ?"
			Else
				xSql = xSql & "?"
			End If
			Call xParameterList.AddNumeric(cfTryCInt(xArray(xIdx), 0), 4, 0)		'配送ﾊﾟﾀｰﾝCD, numeric(4, 0)
			Call csMonitorLog("meisai_vbs.asp", "afInsertWork_MeisaiSearch12")
		Next
		xSql = xSql & ")"
	End If
	
	If apstrShiwakeGroupCd <> "0" Then
	    xSql = xSql & " AND EXISTS ("
	    xSql = xSql & " SELECT *"
	    xSql = xSql & " FROM [M_仕分ｸﾞﾙｰﾌﾟ設定] WITH(NOLOCK)"
	    xSql = xSql & " WHERE [M_仕分ｸﾞﾙｰﾌﾟ設定].[仕入先CD] = [H_発注F].[仕入先CD]"
	    If cfTryCInt(Left(apstrShiwakeGroupCd,4),0) <> 9999 Then
	    '--「全営業所」設定の仕分グループでない場合
	        xSql = xSql & " AND [M_仕分ｸﾞﾙｰﾌﾟ設定].[営業所CD] = [H_発注F].[営業所CD]"
	        Call csMonitorLog("meisai_vbs.asp", "afInsertWork_MeisaiSearch13")
	    Else
	        xSql = xSql & " AND [M_仕分ｸﾞﾙｰﾌﾟ設定].[営業所CD] = 9999"
	        Call csMonitorLog("meisai_vbs.asp", "afInsertWork_MeisaiSearch14")
	    End If
	    xSql = xSql & " AND [M_仕分ｸﾞﾙｰﾌﾟ設定].[仕分ｸﾞﾙｰﾌﾟCD] = ?"
	    Call xParameterList.AddNumeric(cfTryCInt(Right(apstrShiwakeGroupCd,4), 0), 4, 0)		'仕分ｸﾞﾙｰﾌﾟCD, numeric(4, 0)
	    xSql = xSql & " AND [M_仕分ｸﾞﾙｰﾌﾟ設定].[食材CD] = 店舗使用食材.[業者食材CD]"
	    xSql = xSql & " )"
	End If
	
	Select Case apintShokuzaiCodeMethod
	Case G_CON_SHITEI_METHOD_VALUE
		If apstrShokuzaiCodeFrom <> "" Then
			xSql = xSql & " AND 店舗使用食材.[業者食材CD] = ?"
			Call xParameterList.AddVarchar(apstrShokuzaiCodeFrom, 13)	'業者食材CD, Varchar(13)
			Call csMonitorLog("meisai_vbs.asp", "afInsertWork_MeisaiSearch15")
		End If
	Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
		If apstrShokuzaiCodeFrom <> "" Then
			xSql = xSql & " AND 店舗使用食材.[業者食材CD] LIKE ?"
			Call xParameterList.AddVarchar(apstrShokuzaiCodeFrom & "%", 14)	'業者食材CD, Varchar(13)
			Call csMonitorLog("meisai_vbs.asp", "afInsertWork_MeisaiSearch16")
		End If
	Case G_CON_SHITEI_METHOD_RANGE
		If apstrShokuzaiCodeFrom <> "" Then
			xSql = xSql & " AND 店舗使用食材.[業者食材CD] >= ?"
			Call xParameterList.AddVarchar(apstrShokuzaiCodeFrom, 13)	'業者食材CD, Varchar(13)
			Call csMonitorLog("meisai_vbs.asp", "afInsertWork_MeisaiSearch17")
		End If
		If apstrShokuzaiCodeTo <> "" Then
			xSql = xSql & " AND 店舗使用食材.[業者食材CD] <= ?"
			Call xParameterList.AddVarchar(apstrShokuzaiCodeTo, 13)		'業者食材CD, Varchar(13)
			Call csMonitorLog("meisai_vbs.asp", "afInsertWork_MeisaiSearch18")
		End If
	Case G_CON_SHITEI_METHOD_MULTIPLE
		If apstrShokuzaiCode <> "" Then
			xArray = Split(apstrShokuzaiCode, vbLf)
			xSql = xSql & " AND 店舗使用食材.[業者食材CD] IN ("
			For xIdx = 0 To UBound(xArray)
				If xIdx > 0 Then
					xSql = xSql & ", ?"
				Else
					xSql = xSql & "?"
				End If
				Call xParameterList.AddVarchar(Trim(xArray(xIdx)), 13)		'業者食材CD, Varchar(13)
				Call csMonitorLog("meisai_vbs.asp", "afInsertWork_MeisaiSearch19")
			Next
			xSql = xSql & ")"
		End If
	End Select
	If apstrShokuzaiName <> "" Then
		xSql = xSql & " AND (店舗使用食材.[業者食材名称] LIKE ? OR 店舗使用食材.[業者食材ｶﾅ名称] LIKE ?)"
		Call xParameterList.AddVarchar("%" & apstrShokuzaiName & "%", 52)	'業者食材名称, varchar(50)
		Call xParameterList.AddVarchar("%" & apstrShokuzaiName & "%", 52)	'業者食材名称, varchar(50)
		Call csMonitorLog("meisai_vbs.asp", "afInsertWork_MeisaiSearch20")
	End If
	
	'--GROUP BY--
	xSql = xSql & " GROUP BY"
	xSql = xSql & "  [H_発注F].[企業CD]"
	xSql = xSql & " ,[H_発注F].[店舗CD]"
	xSql = xSql & " ,[H_発注F].[部門CD]"
	xSql = xSql & " ,[H_発注F].[仕入先CD]"
	xSql = xSql & " ,[H_発注F].[営業所CD]"
	xSql = xSql & " ,[H_発注F].[納品日]"
	xSql = xSql & " ,[H_発注F].[企業食材CD]"
	xSql = xSql & " ,[H_発注F].[配送ﾊﾟﾀｰﾝCD]"
    If apblnDownloadFlg Then
	    xSql = xSql & " ,[H_発注F].[発注書兼納品書番号] "
	    xSql = xSql & " ,[H_発注F].[実施日] "
	    xSql = xSql & " ,[H_発注F].[食種名] "
	    xSql = xSql & " ,[H_発注F].[提供時間CD] "
	    xSql = xSql & " ,[H_発注F].[料理名] "
	    xSql = xSql & " ,[H_発注F].[発注者] "
	    xSql = xSql & " ,[H_発注F].[責任者] "
	End If
	
	If apintJuchuKakuteiKubun = P_CON_JUCHU_KAKUTEI_KUBUN_BOTH_KAKUTEI_AND_MIKAKUTEI Then
	    xSql = xSql & " UNION ALL"
	    
	    '--●[S_入出荷予定伝票HF/MF]の情報取得●--
	    xSql = xSql & " SELECT"
	    xSql = xSql & "  [S_入出荷予定伝票HF].[企業CD]"
	    xSql = xSql & " ,[S_入出荷予定伝票HF].[店舗CD]"
	    xSql = xSql & " ,[S_入出荷予定伝票HF].[部門CD]"
	    xSql = xSql & " ,[S_入出荷予定伝票HF].[仕入先CD]"
	    xSql = xSql & " ,[S_入出荷予定伝票HF].[仕入先営業所CD] AS 営業所CD"
	    xSql = xSql & " ,[S_入出荷予定伝票HF].[仕入日] AS 納品日"
	    xSql = xSql & " ,[S_入出荷予定伝票MF].[企業食材CD]"
	    xSql = xSql & " ,[S_入出荷予定伝票ｻﾌﾞHF].[配送ﾊﾟﾀｰﾝCD]"
	    xSql = xSql & " ,SUM(CASE [S_入出荷予定伝票HF].[伝票区分] WHEN 1 THEN -1 ELSE 1 END "
	    xSql = xSql & "      * CASE WHEN [S_入出荷予定伝票MF].[発注数量] <> 0 "
	    xSql = xSql & "             THEN [S_入出荷予定伝票MF].[発注数量] "
	    xSql = xSql & "             ELSE [S_入出荷予定伝票MF].[出荷数量] END ) AS 受注予定数量"
	    xSql = xSql & " ,SUM(CASE [S_入出荷予定伝票HF].[伝票区分] WHEN 1 THEN -1 ELSE 1 END * [S_入出荷予定伝票MF].[店舗仕入金額]) AS 受注予定金額"
        If apblnDownloadFlg Then
		    xSql = xSql & " ,[S_入出荷予定伝票ｻﾌﾞMF].[発注書兼納品書番号] "
		    xSql = xSql & " ,[S_入出荷予定伝票ｻﾌﾞMF].[実施日] "
		    xSql = xSql & " ,[S_入出荷予定伝票ｻﾌﾞMF].[食種名] "
		    xSql = xSql & " ,ISNULL([S_入出荷予定伝票ｻﾌﾞMF].[提供時間CD], 0) "
		    xSql = xSql & " ,[S_入出荷予定伝票ｻﾌﾞMF].[料理名] "
		    xSql = xSql & " ,[S_入出荷予定伝票ｻﾌﾞMF].[発注者] "
		    xSql = xSql & " ,[S_入出荷予定伝票ｻﾌﾞMF].[責任者] "
        End If
		xSql = xSql & " ,CASE WHEN [S_入出荷予定伝票MF].[発注数量] <> 0 THEN 1 ELSE 0 END AS 発注単位フラグ "
		xSql = xSql & " ,RTRIM(LTRIM([S_ﾄｰﾎｰ発注伝票付加情報MF].[発注単位])) AS ﾄｰﾎｰ発注単位"
		xSql = xSql & " ,[S_ﾄｰﾎｰ発注伝票付加情報MF].[発注単位数] AS ﾄｰﾎｰ発注単位数"
	
	    xSql = xSql & " FROM [S_入出荷予定伝票HF] WITH(NOLOCK)"
	    
	    xSql = xSql & " INNER JOIN [S_入出荷予定伝票MF] WITH(NOLOCK)"
	    xSql = xSql & " ON [S_入出荷予定伝票MF].[企業CD] = [S_入出荷予定伝票HF].[企業CD] "
	    xSql = xSql & " AND [S_入出荷予定伝票MF].[企業伝票番号] = [S_入出荷予定伝票HF].[企業伝票番号]"
	    
	    xSql = xSql & " LEFT JOIN [S_入出荷予定伝票ｻﾌﾞHF] WITH(NOLOCK)"
	    xSql = xSql & " ON [S_入出荷予定伝票ｻﾌﾞHF].[企業CD] = [S_入出荷予定伝票HF].[企業CD] "
	    xSql = xSql & " AND [S_入出荷予定伝票ｻﾌﾞHF].[企業伝票番号] = [S_入出荷予定伝票HF].[企業伝票番号]"
	    
        If apblnDownloadFlg Then
	        xSql = xSql & " LEFT JOIN [S_入出荷予定伝票ｻﾌﾞMF] WITH(NOLOCK)"
	        xSql = xSql & "  ON [S_入出荷予定伝票ｻﾌﾞMF].[企業CD] = [S_入出荷予定伝票MF].[企業CD] "
	        xSql = xSql & " AND [S_入出荷予定伝票ｻﾌﾞMF].[企業伝票番号] = [S_入出荷予定伝票MF].[企業伝票番号]"
	        xSql = xSql & " AND [S_入出荷予定伝票ｻﾌﾞMF].[行番号] = [S_入出荷予定伝票MF].[行番号]"
        End If
        
	    xSql = xSql & " LEFT JOIN [S_ﾄｰﾎｰ発注伝票付加情報MF] WITH(NOLOCK)"
	    xSql = xSql & "  ON [S_ﾄｰﾎｰ発注伝票付加情報MF].[企業CD] = [S_入出荷予定伝票MF].[企業CD] "
	    xSql = xSql & " AND [S_ﾄｰﾎｰ発注伝票付加情報MF].[企業伝票番号] = [S_入出荷予定伝票MF].[企業伝票番号]"
	    xSql = xSql & " AND [S_ﾄｰﾎｰ発注伝票付加情報MF].[行番号] = [S_入出荷予定伝票MF].[行番号]"
	    xSql = xSql & " AND RTRIM(LTRIM([S_ﾄｰﾎｰ発注伝票付加情報MF].[発注単位])) <> '' "
	    
	    If apstrShokuzaiName <> "" Then
	        '--INNER JOIN(食材条件の絞込用)--
	        xSql = xSql & " INNER JOIN [M_業者企業食材] WITH(NOLOCK)"
	        xSql = xSql & " ON [M_業者企業食材].[企業CD] = [S_入出荷予定伝票HF].[企業CD]"
	        xSql = xSql & " AND [M_業者企業食材].[業者CD] = [S_入出荷予定伝票HF].[仕入先CD]"
	        xSql = xSql & " AND [M_業者企業食材].[企業食材CD] = [S_入出荷予定伝票MF].[企業食材CD]"
	        xSql = xSql & " AND [M_業者企業食材].[業者食材CD] = [S_入出荷予定伝票MF].[業者食材CD]"
	        Call csMonitorLog("meisai_vbs.asp", "afInsertWork_MeisaiSearch36")
	    End If
    	
	    '--WHERE句--
	    xSql = xSql & " WHERE [S_入出荷予定伝票HF].[仕入日] BETWEEN ? AND ?"
	    Call xParameterList.AddVarchar(apdateNouhinbiFrom, 10)			'納品日, varchar(10)
	    Call xParameterList.AddVarchar(apdateNouhinbiTo, 10)			'納品日, varchar(10)
	    xSql = xSql & " AND [S_入出荷予定伝票HF].[仕入先CD] = ?"
	    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)			'ﾛｸﾞｵﾝ仕入先CD, numeric(8, 0)
		If apEigyoshoResultFlg or apExistTohoOrderingGroupUseFlg  Then
			'営業所セレクトボックスが表示の場合
			Select Case apintSelectEigyoshoCd
				Case 9999
					'営業所セレクトで"全ての営業所"を選択の場合、営業所CDで絞り込みを行わない。
				Case Else
					'営業所セレクトで営業所選択が有る場合
					xSql = xSql & " AND [S_入出荷予定伝票HF].[仕入先営業所CD] = ?"
					Call xParameterList.AddNumeric(apintSelectEigyoshoCd, 3, 0) '選択営業所CD, numeric(3, 0)
					Call csMonitorLog("meisai_vbs.asp", "afInsertWork_MeisaiSearch6")
			End Select
		Else
			'営業所セレクトボックスが非表示の場合
			'営業所ログイン = 0 かつ営業所抽出対象区分が全営業所対象の場合、営業所は条件にしない
			If apintLogonEigyoshoCd = 0 And apintEigyoshoSelectCd = P_CON_OUTPUTTARGET_ALLEIGYOSHO Then
			Else
				xSql = xSql & " AND [S_入出荷予定伝票HF].[仕入先営業所CD] = ?"
				Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)			    'ﾛｸﾞｵﾝ営業所CD, numeric(3, 0)
			End If
		End If
	    xSql = xSql & " AND [S_入出荷予定伝票MF].[出荷数量] <> 0"
	    If apstrKigyoCd <> 0 Then
		    xArray = Split(apstrKigyoCd, ",")
		    xSql = xSql & " AND [S_入出荷予定伝票HF].[企業CD] IN ("
		    For xIdx = 0 To UBound(xArray)
			    If xIdx > 0 Then
				    xSql = xSql & ", ?"
			    Else
				    xSql = xSql & "?"
			    End If
			    Call xParameterList.AddNumeric(cfTryCLng(xArray(xIdx),0), 8, 0)		'企業CD, numeric(8, 0)
			    Call csMonitorLog("meisai_vbs.asp", "afInsertWork_MeisaiSearch37")
		    Next
		    xSql = xSql & ")"
	    End If
	    If apstrHaisouPatternCd <> "-999" Then
		    xArray = Split(apstrHaisouPatternCd, ",")
		    xSql = xSql & " AND [S_入出荷予定伝票ｻﾌﾞHF].[配送ﾊﾟﾀｰﾝCD] IN ("
		    For xIdx = 0 To UBound(xArray)
			    If xIdx > 0 Then
				    xSql = xSql & ", ?"
			    Else
				    xSql = xSql & "?"
			    End If
			    Call xParameterList.AddNumeric(cfTryCInt(xArray(xIdx), 0), 4, 0)		'配送ﾊﾟﾀｰﾝCD, numeric(4, 0)
			    Call csMonitorLog("meisai_vbs.asp", "afInsertWork_MeisaiSearch38")
		    Next
		    xSql = xSql & ")"
	    End If
	    
	    If apstrShiwakeGroupCd <> "0" Then
	        xSql = xSql & " AND EXISTS ("
	        xSql = xSql & " SELECT *"
	        xSql = xSql & " FROM [M_仕分ｸﾞﾙｰﾌﾟ設定] WITH(NOLOCK)"
	        xSql = xSql & " WHERE [M_仕分ｸﾞﾙｰﾌﾟ設定].[仕入先CD] = [S_入出荷予定伝票HF].[仕入先CD]"
	        If cfTryCInt(Left(apstrShiwakeGroupCd,4),0) <> 9999 Then
	        '--「全営業所」設定の仕分グループでない場合
	            xSql = xSql & " AND [M_仕分ｸﾞﾙｰﾌﾟ設定].[営業所CD] = [S_入出荷予定伝票HF].[仕入先営業所CD]"
	            Call csMonitorLog("meisai_vbs.asp", "afInsertWork_MeisaiSearch39")
	        Else
	            xSql = xSql & " AND [M_仕分ｸﾞﾙｰﾌﾟ設定].[営業所CD] = 9999"
	            Call csMonitorLog("meisai_vbs.asp", "afInsertWork_MeisaiSearch40")
	        End If
	        xSql = xSql & " AND [M_仕分ｸﾞﾙｰﾌﾟ設定].[仕分ｸﾞﾙｰﾌﾟCD] = ?"
	        Call xParameterList.AddNumeric(cfTryCInt(Right(apstrShiwakeGroupCd,4), 0), 4, 0)		'仕分ｸﾞﾙｰﾌﾟCD, numeric(4, 0)
	        xSql = xSql & " AND [M_仕分ｸﾞﾙｰﾌﾟ設定].[食材CD] = [S_入出荷予定伝票MF].[業者食材CD]"
	        xSql = xSql & " )"
	    End If
    	
	    Select Case apintShokuzaiCodeMethod
	    Case G_CON_SHITEI_METHOD_VALUE
		    If apstrShokuzaiCodeFrom <> "" Then
			    xSql = xSql & " AND [S_入出荷予定伝票MF].[業者食材CD] = ?"
			    Call xParameterList.AddVarchar(apstrShokuzaiCodeFrom, 13)	'業者食材CD, Varchar(13)
			    Call csMonitorLog("meisai_vbs.asp", "afInsertWork_MeisaiSearch41")
		    End If
		    Call csMonitorLog("meisai_vbs.asp", "afInsertWork_MeisaiSearch42")
	    Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
		    If apstrShokuzaiCodeFrom <> "" Then
			    xSql = xSql & " AND [S_入出荷予定伝票MF].[業者食材CD] LIKE ?"
			    Call xParameterList.AddVarchar(apstrShokuzaiCodeFrom & "%", 14)	'業者食材CD, Varchar(13)
			    Call csMonitorLog("meisai_vbs.asp", "afInsertWork_MeisaiSearch43")
		    End If
		    Call csMonitorLog("meisai_vbs.asp", "afInsertWork_MeisaiSearch44")
	    Case G_CON_SHITEI_METHOD_RANGE
		    If apstrShokuzaiCodeFrom <> "" Then
			    xSql = xSql & " AND [S_入出荷予定伝票MF].[業者食材CD] >= ?"
			    Call xParameterList.AddVarchar(apstrShokuzaiCodeFrom, 13)	'業者食材CD, Varchar(13)
			    Call csMonitorLog("meisai_vbs.asp", "afInsertWork_MeisaiSearch45")
		    End If
		    If apstrShokuzaiCodeTo <> "" Then
			    xSql = xSql & " AND [S_入出荷予定伝票MF].[業者食材CD] <= ?"
			    Call xParameterList.AddVarchar(apstrShokuzaiCodeTo, 13)		'業者食材CD, Varchar(13)
			    Call csMonitorLog("meisai_vbs.asp", "afInsertWork_MeisaiSearch46")
		    End If
		    Call csMonitorLog("meisai_vbs.asp", "afInsertWork_MeisaiSearch47")
	    Case G_CON_SHITEI_METHOD_MULTIPLE
		    If apstrShokuzaiCode <> "" Then
			    xArray = Split(apstrShokuzaiCode, vbLf)
			    xSql = xSql & " AND [S_入出荷予定伝票MF].[業者食材CD] IN ("
			    For xIdx = 0 To UBound(xArray)
				    If xIdx > 0 Then
					    xSql = xSql & ", ?"
				    Else
					    xSql = xSql & "?"
				    End If
				    Call xParameterList.AddVarchar(Trim(xArray(xIdx)), 13)		'業者食材CD, Varchar(13)
				    Call csMonitorLog("meisai_vbs.asp", "afInsertWork_MeisaiSearch48")
			    Next
			    xSql = xSql & ")"
		    End If
	    End Select
	    If apstrShokuzaiName <> "" Then
		    xSql = xSql & " AND ([M_業者企業食材].[業者食材名称] LIKE ? OR [M_業者企業食材].[業者食材ｶﾅ名称] LIKE ?)"
		    Call xParameterList.AddVarchar("%" & apstrShokuzaiName & "%", 52)	'業者食材名称, varchar(50)
		    Call xParameterList.AddVarchar("%" & apstrShokuzaiName & "%", 52)	'業者食材名称, varchar(50)
		    Call csMonitorLog("meisai_vbs.asp", "afInsertWork_MeisaiSearch49")
	    End If

    	
	    '--GROUP BY--
	    xSql = xSql & " GROUP BY"
	    xSql = xSql & "  [S_入出荷予定伝票HF].[企業CD]"
	    xSql = xSql & " ,[S_入出荷予定伝票HF].[店舗CD]"
	    xSql = xSql & " ,[S_入出荷予定伝票HF].[部門CD]"
	    xSql = xSql & " ,[S_入出荷予定伝票HF].[仕入先CD]"
	    xSql = xSql & " ,[S_入出荷予定伝票HF].[仕入先営業所CD]"
	    xSql = xSql & " ,[S_入出荷予定伝票HF].[仕入日]"
	    xSql = xSql & " ,[S_入出荷予定伝票MF].[企業食材CD]"
	    xSql = xSql & " ,[S_入出荷予定伝票ｻﾌﾞHF].[配送ﾊﾟﾀｰﾝCD]"
        If apblnDownloadFlg Then
		    xSql = xSql & " ,[S_入出荷予定伝票ｻﾌﾞMF].[発注書兼納品書番号] "
		    xSql = xSql & " ,[S_入出荷予定伝票ｻﾌﾞMF].[実施日] "
		    xSql = xSql & " ,[S_入出荷予定伝票ｻﾌﾞMF].[食種名] "
		    xSql = xSql & " ,[S_入出荷予定伝票ｻﾌﾞMF].[提供時間CD] "
		    xSql = xSql & " ,[S_入出荷予定伝票ｻﾌﾞMF].[料理名] "
		    xSql = xSql & " ,[S_入出荷予定伝票ｻﾌﾞMF].[発注者] "
		    xSql = xSql & " ,[S_入出荷予定伝票ｻﾌﾞMF].[責任者] "
        End If
	    xSql = xSql & " ,CASE WHEN [S_入出荷予定伝票MF].[発注数量] <> 0 THEN 1 ELSE 0 END"
	    xSql = xSql & " ,[S_ﾄｰﾎｰ発注伝票付加情報MF].[発注単位]"
	    xSql = xSql & " ,[S_ﾄｰﾎｰ発注伝票付加情報MF].[発注単位数]"
	    Call csMonitorLog("meisai_vbs.asp", "afInsertWork_MeisaiSearch50")
	End If
	xSql = xSql & " )AS TMP_受注予定情報"
	xSql = xSql & " GROUP BY"
	xSql = xSql & "  TMP_受注予定情報.[企業CD]"
	xSql = xSql & " ,TMP_受注予定情報.[店舗CD]"
	xSql = xSql & " ,TMP_受注予定情報.[部門CD]"
	xSql = xSql & " ,TMP_受注予定情報.[仕入先CD]"
	xSql = xSql & " ,TMP_受注予定情報.[営業所CD]"
	xSql = xSql & " ,TMP_受注予定情報.[納品日]"
	xSql = xSql & " ,TMP_受注予定情報.[企業食材CD]"
	xSql = xSql & " ,TMP_受注予定情報.[配送ﾊﾟﾀｰﾝCD]"
    If apblnDownloadFlg Then
	    xSql = xSql & " ,TMP_受注予定情報.[発注書兼納品書番号] "
	    xSql = xSql & " ,TMP_受注予定情報.[実施日] "
	    xSql = xSql & " ,TMP_受注予定情報.[食種名] "
	    xSql = xSql & " ,TMP_受注予定情報.[提供時間CD] "
	    xSql = xSql & " ,TMP_受注予定情報.[料理名] "
	    xSql = xSql & " ,TMP_受注予定情報.[発注者] "
	    xSql = xSql & " ,TMP_受注予定情報.[責任者] "
    End If
	xSql = xSql & " ,TMP_受注予定情報.発注単位フラグ "
	xSql = xSql & " ,TMP_受注予定情報.ﾄｰﾎｰ発注単位 "
	xSql = xSql & " ,TMP_受注予定情報.ﾄｰﾎｰ発注単位数 "

	xSql = xSql & " ) AS WK_受注予定情報"
	xSql = xSql & " ON WK_受注予定情報.[企業CD] = Wk_企業店舗情報.[企業CD]"
	xSql = xSql & " AND WK_受注予定情報.[店舗CD] = Wk_企業店舗情報.[店舗CD]"
	xSql = xSql & " AND WK_受注予定情報.[仕入先CD] = Wk_企業店舗情報.[仕入先CD]"
	xSql = xSql & " AND WK_受注予定情報.[営業所CD] = Wk_企業店舗情報.[営業所CD]"
    
    If apblnDownloadFlg Then
        xSql = xSql & " LEFT JOIN MNT_提供時間 WITH(NOLOCK) "
	    xSql = xSql & "     ON MNT_提供時間.企業CD     = WK_受注予定情報.[企業CD] "
	    xSql = xSql & "    AND MNT_提供時間.提供時間CD = WK_受注予定情報.[提供時間CD] "
    End If

	'===[M_祝祭日]のJOIN================================================================
	xSql = xSql & " LEFT JOIN [M_祝祭日]"
	xSql = xSql & " ON WK_受注予定情報.[納品日] = [M_祝祭日].[年月日]"
	
	'===配送ﾊﾟﾀｰﾝ情報【Wk_仕入先配送ﾊﾟﾀｰﾝ】のJOIN================================================================
	xSql = xSql & " LEFT JOIN ("
	xSql = xSql & " SELECT"
	xSql = xSql & "  [M_仕入先配送ﾊﾟﾀｰﾝ].[企業CD]"
	xSql = xSql & " ,[M_仕入先配送ﾊﾟﾀｰﾝ].[仕入先CD]"
	xSql = xSql & " ,[M_仕入先配送ﾊﾟﾀｰﾝ].[配送ﾊﾟﾀｰﾝCD]"
	xSql = xSql & " ,[M_仕入先配送ﾊﾟﾀｰﾝ].[配送ﾊﾟﾀｰﾝ名称]"
	xSql = xSql & "  FROM [M_仕入先配送ﾊﾟﾀｰﾝ] WITH(NOLOCK)"
	xSql = xSql & " UNION"
	xSql = xSql & " SELECT"
	xSql = xSql & "  TMP.[企業CD]"
	xSql = xSql & " ,TMP.[仕入先CD]"
	xSql = xSql & " ,0 AS 配送ﾊﾟﾀｰﾝCD"
	xSql = xSql & " ,'基本配送' AS 配送ﾊﾟﾀｰﾝ名称"
	xSql = xSql & "  FROM [M_企業仕入先] AS TMP WITH(NOLOCK)"
	xSql = xSql & " ) AS Wk_仕入先配送ﾊﾟﾀｰﾝ"
	xSql = xSql & " ON Wk_仕入先配送ﾊﾟﾀｰﾝ.[企業CD] = Wk_企業店舗情報.[企業CD]"
	xSql = xSql & " AND Wk_仕入先配送ﾊﾟﾀｰﾝ.[仕入先CD] = Wk_企業店舗情報.[仕入先CD]"
	xSql = xSql & " AND Wk_仕入先配送ﾊﾟﾀｰﾝ.[配送ﾊﾟﾀｰﾝCD] = WK_受注予定情報.[配送ﾊﾟﾀｰﾝCD]"
	
	'===食材情報のJOIN【Wk_企業店舗食材】================================================================
	xSql = xSql & " LEFT JOIN VM_店舗使用食材 AS  Wk_企業店舗食材"
	xSql = xSql & " ON WK_受注予定情報.[仕入先CD] = (CASE WHEN Wk_企業店舗食材.[新仕入先開始日] > WK_受注予定情報.[納品日]"
	xSql = xSql & "                                     THEN Wk_企業店舗食材.[仕入先CD]"
	xSql = xSql & "                                     ELSE Wk_企業店舗食材.[新仕入先CD] END )"
	xSql = xSql & " AND WK_受注予定情報.[企業CD] = Wk_企業店舗食材.[企業CD]"
	xSql = xSql & " AND WK_受注予定情報.[店舗CD] = Wk_企業店舗食材.[店舗CD]"
	xSql = xSql & " AND WK_受注予定情報.[企業食材CD] = Wk_企業店舗食材.[企業食材CD]"
	
	'===[M_単位]のJOIN================================================================
	xSql = xSql & " LEFT JOIN [M_単位] WITH(NOLOCK)"
	If apintDisplayTanni = P_CON_DISPLAY_TANNI_TANKA Then
	    xSql = xSql & " ON [M_単位].[単位CD] = (CASE WHEN Wk_企業店舗食材.[新仕入先開始日] > WK_受注予定情報.[納品日]"
	    xSql = xSql & "                             THEN Wk_企業店舗食材.[単価単位]"
	    xSql = xSql & "                             ELSE Wk_企業店舗食材.[新単価単位] END )"
	    Call csMonitorLog("meisai_vbs.asp", "afInsertWork_MeisaiSearch52")
	Else
	    xSql = xSql & " ON [M_単位].[単位CD] = (CASE WHEN Wk_企業店舗食材.[新仕入先開始日] > WK_受注予定情報.[納品日]"
	    xSql = xSql & "                             THEN Wk_企業店舗食材.[発注単位]"
	    xSql = xSql & "                             ELSE Wk_企業店舗食材.[新発注単位] END )"
	    Call csMonitorLog("meisai_vbs.asp", "afInsertWork_MeisaiSearch53")
	End If
	
	If apintNouhinsakiFlg = 1 Then
	'--*[M_発注基本].[納品先使用フラグ]=1の場合のみ
	    '===[M_納品先部門関連付け]のJOIN================================================================
	    xSql = xSql & " LEFT JOIN [M_納品先部門関連付け] WITH(NOLOCK)"
	    xSql = xSql & " ON [M_納品先部門関連付け].[企業CD] = WK_受注予定情報.[企業CD]"
	    xSql = xSql & " AND [M_納品先部門関連付け].[店舗CD] = WK_受注予定情報.[店舗CD]"
	    xSql = xSql & " AND [M_納品先部門関連付け].[部門CD] = WK_受注予定情報.[部門CD]"
	    
	    '===[M_納品先]のJOIN================================================================
	    xSql = xSql & " LEFT JOIN [M_納品先] WITH(NOLOCK)"
	    xSql = xSql & " ON [M_納品先].[企業CD] = [M_納品先部門関連付け].[企業CD]"
	    xSql = xSql & " AND [M_納品先].[納品先CD] = [M_納品先部門関連付け].[納品先CD]"
	    Call csMonitorLog("meisai_vbs.asp", "afInsertWork_MeisaiSearch54")
	End If
	
	'===WHERE句（発注実績があるデータ OR 閉店していない店舗のデータのみ表示する）===
	xSql = xSql & " WHERE ("
	xSql = xSql & " CASE WHEN WK_受注予定情報.[受注予定数量] IS NULL THEN 0 ELSE 1 END = 1"
	xSql = xSql & " OR"
	xSql = xSql & " (CASE WHEN [M_店舗詳細].[ASPITﾃﾞｰﾀ終了日付] <> '9999/99/99'"
	xSql = xSql & "  THEN CONVERT(VARCHAR, DATEADD(MONTH, [M_企業修正].[終了店舗表示期間], [M_店舗詳細].[ASPITﾃﾞｰﾀ終了日付]), 111)"
	xSql = xSql & "  ELSE '9999/99/99' END) >= ?"
	Call xParameterList.AddVarchar(apstrKitenDay, 10)
	xSql = xSql & " )"

	' 参照可能店舗が存在しない企業を省く
	xSql = xSql & " AND NOT EXISTS ("
	xSql = xSql & "   SELECT * FROM [M_仕入先ユーザ参照不可店舗] WITH(NOLOCK)"
	xSql = xSql & "   WHERE [M_仕入先ユーザ参照不可店舗].[参照不可企業CD] = Wk_企業店舗情報.[企業CD]"
	xSql = xSql & "   AND [M_仕入先ユーザ参照不可店舗].[参照不可店舗CD] IN (0, Wk_企業店舗情報.[店舗CD])"
	xSql = xSql & "   AND [M_仕入先ユーザ参照不可店舗].[企業CD] = ?"
    xSql = xSql & "   AND [M_仕入先ユーザ参照不可店舗].[ﾕｰｻﾞID] = ?"
	xSql = xSql & " )"
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)		        'ユーザID 

	xSql = xSql & " GROUP BY "
	xSql = xSql & " Wk_企業店舗情報.[企業CD]"
	xSql = xSql & ",Wk_企業店舗情報.[企業略称]"
	xSql = xSql & ",Wk_企業店舗情報.[店舗CD]"
	xSql = xSql & ",Wk_企業店舗情報.[店舗名称]"
	xSql = xSql & ",Wk_企業店舗情報.[仕入先CD]"
	xSql = xSql & ",Wk_企業店舗情報.[営業所CD]"
	xSql = xSql & ",IsNull(Wk_受注予定情報.[納品日],'')"
	xSql = xSql & ", CASE WHEN [M_祝祭日].[年月日] IS NOT NULL THEN 'red'"
	xSql = xSql & "  ELSE (CASE DATEPART(dw, Wk_受注予定情報.[納品日])"
	xSql = xSql & "         WHEN 1 THEN 'red'"
	xSql = xSql & "         WHEN 7 THEN 'blue'"
	xSql = xSql & "         ELSE '' END)"
	xSql = xSql & "  END "
	xSql = xSql & ",IsNull(Wk_受注予定情報.[企業食材CD],'')"
	xSql = xSql & ",IsNull( CASE WHEN Wk_企業店舗食材.[新仕入先開始日] > Wk_受注予定情報.[納品日] THEN Wk_企業店舗食材.[業者食材CD] ELSE Wk_企業店舗食材.[新業者食材CD] END , '')"
	xSql = xSql & ",IsNull( CASE WHEN Wk_企業店舗食材.[新仕入先開始日] > Wk_受注予定情報.[納品日] THEN Wk_企業店舗食材.[業者食材名称] ELSE Wk_企業店舗食材.[新業者食材名称] END , '')"
	xSql = xSql & ",IsNull( CASE WHEN Wk_企業店舗食材.[新仕入先開始日] > Wk_受注予定情報.[納品日] THEN Wk_企業店舗食材.[規格] ELSE Wk_企業店舗食材.[新規格] END , '')"
	xSql = xSql & ",COALESCE( Wk_受注予定情報.ﾄｰﾎｰ発注単位数, CASE WHEN Wk_企業店舗食材.[新仕入先開始日] > Wk_受注予定情報.[納品日] THEN Wk_企業店舗食材.[発注入数] ELSE Wk_企業店舗食材.[新発注入数] END , 1)"
    If apintDisplayTanni = P_CON_DISPLAY_TANNI_TANKA Then
	'単価単位選択時
		xSql = xSql & ",[M_単位].[単位名称] "	
	Else
	'発注単位選択時は
		xSql = xSql & ",IsNull( Wk_受注予定情報.ﾄｰﾎｰ発注単位, [M_単位].[単位名称]) "
	End If
	If apintSpecialFormatFlg = 1 Then
	'--*[M_発注基本].[食材特殊フォーマットフラグ]=1の場合のみ
	    xSql = xSql & ",Wk_企業店舗食材.[自社管理項目]"
	End If
	
	xSql = xSql & ",IsNull(Wk_受注予定情報.[部門CD],0)"
	If apintNouhinsakiFlg = 1 Then
	'--*[M_発注基本].[納品先使用フラグ]=1の場合のみ
	    xSql = xSql & ",[M_納品先].[納品先CD]"
	    xSql = xSql & ",[M_納品先].[納品先名称]"
	    xSql = xSql & ",[M_納品先].[納品先住所]"
	End If
	xSql = xSql & ",IsNull(Wk_受注予定情報.[配送ﾊﾟﾀｰﾝCD], -999) "       '※0は基本配送なのでデータが無い場合は-999で判断する
	xSql = xSql & ",IsNull(Wk_仕入先配送ﾊﾟﾀｰﾝ.[配送ﾊﾟﾀｰﾝ名称], '') "
    If apblnDownloadFlg Then
	    xSql = xSql & ",ISNULL(Wk_受注予定情報.[発注書兼納品書番号], 0) "
	    xSql = xSql & ",ISNULL(Wk_受注予定情報.[実施日], '')  "
	    xSql = xSql & ",ISNULL(Wk_受注予定情報.[食種名], '')  "
	    xSql = xSql & ",ISNULL(Wk_受注予定情報.[提供時間CD], 0)  "
	    xSql = xSql & ",ISNULL(MNT_提供時間.[提供時間名称],'')  "
	    xSql = xSql & ",ISNULL(Wk_受注予定情報.[料理名], '')  "
	    xSql = xSql & ",ISNULL(Wk_受注予定情報.[発注者], '')  "
	    xSql = xSql & ",ISNULL(Wk_受注予定情報.[責任者], '')  "
    End If
	
	xSql = xSql & " OPTION(RECOMPILE) "
	
	Call csSQLMonitorLog("meisai_vbs.asp", "afInsertWork_MeisaiSearch", xSql, xParameterList)
	'INSERT実行
xParameterList.CommandTimeout = 90
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertWork_MeisaiSearch(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afInsertWork_MeisaiSearch = True
	
End Function

Function afUpdateWork_Input()
'************************************************************************
'*  関数名      : Function afUpdateWork_Input
'*  機能概要    : 画面の内容をワークテーブルに反映
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
'************************************************************************
	Dim xlngRecordCnt
	Dim xIdx
	
	afUpdateWork_Input = False
	Call csMonitorLog("meisai_vbs.asp", "afUpdateWork_Input")
	
	xlngRecordCnt = apRequestDataMap.GetLng("lngRecordCnt", 0)
	Call csOutputLogDebug("afUpdateWork_Input(meisai_vbs.asp)", err.Description & ":xlngRecordCnt=" & xlngRecordCnt, apblnConst_DebugMode)
	If xlngRecordCnt > 0 Then
		For xIdx = 0 To xlngRecordCnt - 1
			If Not afUpdateWork_Input_Sub(xIdx) Then
				Exit Function
			End If
		Next
	End If
	
	afUpdateWork_Input = True
	
End Function


Function afUpdateWork_Input_Sub(ByVal vIdx)
'************************************************************************
'*  関数名      : Function afUpdateWork_Input_Sub
'*  機能概要    : 画面の内容をワークテーブルに反映(レコード単位の処理)
'*  引数        : ByVal vIdx : 行INDEX
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
'************************************************************************
	Dim xblnCheckFlg
	Dim xlngKigyoCd
	Dim xintTenpoCd
	Dim xintHaisouPatternCd
	Dim xstrNouhinbi
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateWork_Input_Sub = False
	Call csMonitorLog("meisai_vbs.asp", "afUpdateWork_Input_Sub1")
	
	xblnCheckFlg        = apRequestDataMap.GetBool("blnCheckFlg_" & vIdx)
	xlngKigyoCd         = apRequestDataMap.GetLng("hidKigyoCd_" & vIdx, 0)
	xintTenpoCd         = apRequestDataMap.GetInt("hidTenpoCd_" & vIdx, 0)
	xintHaisouPatternCd = apRequestDataMap.GetInt("hidHaisouPatternCd_" & vIdx, 0)
	xstrNouhinbi        = apRequestDataMap.GetStr("hidNouhinbi_" & vIdx)
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [SVJ_受注予定照会2014] SET"
	xSql = xSql & " [選択ﾌﾗｸﾞ] = ?"
	Call xParameterList.AddNumeric(cfIIf(xblnCheckFlg, 1, 0), 1, 0)		    '選択ﾌﾗｸﾞ, numeric(1, 0)
	xSql = xSql & " WHERE [SESSIONID] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		            'SESSIONID, varchar(20)
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		            '作成日時, varchar(19)
	xSql = xSql & " AND [企業CD] = ?"
	Call xParameterList.AddNumeric(xlngKigyoCd, 8, 0)		                '企業CD, numeric(8, 0)
	If apintKaiPageHaisouPattern = 1 Then
	    xSql = xSql & " AND [配送ﾊﾟﾀｰﾝCD] = ?"
	    Call xParameterList.AddNumeric(xintHaisouPatternCd, 4, 0)		        '配送ﾊﾟﾀｰﾝCD, numeric(4, 0)
	End If
	If xintTenpoCd <> 0 Then
	    xSql = xSql & " AND [店舗CD] = ?"
	    Call xParameterList.AddNumeric(xintTenpoCd, 4, 0)		            '店舗CD, numeric(4, 0)
	    Call csMonitorLog("meisai_vbs.asp", "afUpdateWork_Input_Sub2")
	End If
	If xstrNouhinbi <> "" Then
	    xSql = xSql & " AND [納品日] = ?"
	    Call xParameterList.AddVarchar(xstrNouhinbi, 10)		            '納品日, varchar(10)
	    Call csMonitorLog("meisai_vbs.asp", "afUpdateWork_Input_Sub3")
	End If
	
	Call csSQLMonitorLog("meisai_vbs.asp", "afUpdateWork_Input_Sub", xSql, xParameterList)
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_Input_Sub(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
	    apintResultCode = G_CON_RESULT_CODE_NG
	    Set xParameterList = Nothing
	    Exit Function
	End If
    
	Set xParameterList = Nothing
	
	
	afUpdateWork_Input_Sub = True
	
End Function

Function afUpdateNouhinbi_FromTo()
'************************************************************************
'*  関数名      : Function afUpdateNouhinbi_FromTo
'*  機能概要    : 納品日FROM,TO・企業店舗キーの取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	
	afUpdateNouhinbi_FromTo = False
	Call csMonitorLog("meisai_vbs.asp", "afUpdateNouhinbi_FromTo1")
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [SVJ_受注予定照会2014] SET"
	xSql = xSql & "  [納品日FROM] = TMP.[納品日FROM]"
	xSql = xSql & " ,[納品日TO] = TMP.[納品日TO]"
	If apintOutputMethod = P_CON_OUTPUT_METHOD_SHOKUZAI_EACH_TENPO _
	 And apintShukeiTanni = P_CON_SHUKEI_TANNI_NOUHINBI _
	 And apintOutputOrder = P_CON_OUTPUT_ORDER_SHOKUZAI_TENPO_NOUHINBI Then
	'出力単位が【食材別・店舗毎】And【納品日単位】And 出力順が【食材・店舗・納品日】の場合
	    xSql = xSql & " ,[企業店舗ｷｰ] = IsNull(企業店舗抽出.[店舗CD],0)"
	    Call csMonitorLog("meisai_vbs.asp", "afUpdateNouhinbi_FromTo2")
	End If
	xSql = xSql & " FROM [SVJ_受注予定照会2014] WITH(NOLOCK)"
	
	xSql = xSql & " LEFT JOIN ("
	xSql = xSql & " SELECT"
	xSql = xSql & "  [SESSIONID]"
	xSql = xSql & " ,[作成日時]"
	xSql = xSql & " ,IsNull(MIN([納品日]), '') AS 納品日FROM"
	xSql = xSql & " ,IsNull(MAX([納品日]), '') AS 納品日TO"
	xSql = xSql & " FROM [SVJ_受注予定照会2014] WITH(NOLOCK)"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	xSql = xSql & " AND [納品日] <> ''"
	xSql = xSql & " AND [選択ﾌﾗｸﾞ] = 1"
	xSql = xSql & " GROUP BY"
	xSql = xSql & "  [SESSIONID]"
	xSql = xSql & " ,[作成日時]"
	xSql = xSql & " ) AS TMP"
	xSql = xSql & " ON TMP.[SESSIONID] = [SVJ_受注予定照会2014].[SESSIONID]"
	xSql = xSql & " AND TMP.[作成日時] = [SVJ_受注予定照会2014].[作成日時]"
	
	If apintOutputMethod = P_CON_OUTPUT_METHOD_SHOKUZAI_EACH_TENPO _
	 And apintShukeiTanni = P_CON_SHUKEI_TANNI_NOUHINBI _
	 And apintOutputOrder = P_CON_OUTPUT_ORDER_SHOKUZAI_TENPO_NOUHINBI Then
	'出力単位が【食材別・店舗毎】And【納品日単位】And 出力順が【食材・店舗・納品日】の場合
	    xSql = xSql & " LEFT JOIN ("
	    xSql = xSql & " SELECT"
	    xSql = xSql & "  [SESSIONID]"
	    xSql = xSql & " ,[作成日時]"
	    xSql = xSql & " ,[業者食材CD]"
	    xSql = xSql & " ,[業者食材名称]"
	    xSql = xSql & " ,[企業CD]"
	    xSql = xSql & " ,MIN([店舗CD]) AS 店舗CD"
	    If apintKaiPageHaisouPattern = 1 Then
	        xSql = xSql & " ,[配送ﾊﾟﾀｰﾝCD]"
	        Call csMonitorLog("meisai_vbs.asp", "afUpdateNouhinbi_FromTo3")
	    End If
	    xSql = xSql & " FROM [SVJ_受注予定照会2014] WITH(NOLOCK)"
	    xSql = xSql & " WHERE [SESSIONID] = ?"
	    xSql = xSql & " AND [作成日時] = ?"
	    Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	    xSql = xSql & " AND [納品日] <> ''"
	    xSql = xSql & " AND [選択ﾌﾗｸﾞ] = 1"
	    xSql = xSql & " GROUP BY"
	    xSql = xSql & "  [SESSIONID]"
	    xSql = xSql & " ,[作成日時]"
	    xSql = xSql & " ,[業者食材CD]"
	    xSql = xSql & " ,[業者食材名称]"
	    xSql = xSql & " ,[企業CD]"
	    If apintKaiPageHaisouPattern = 1 Then
	        xSql = xSql & " ,[配送ﾊﾟﾀｰﾝCD]"
	        Call csMonitorLog("meisai_vbs.asp", "afUpdateNouhinbi_FromTo4")
	    End If
	    xSql = xSql & " ) AS 企業店舗抽出"
	    xSql = xSql & " ON 企業店舗抽出.[SESSIONID] = [SVJ_受注予定照会2014].[SESSIONID]"
	    xSql = xSql & " AND 企業店舗抽出.[作成日時] = [SVJ_受注予定照会2014].[作成日時]"
	    xSql = xSql & " AND 企業店舗抽出.[業者食材CD] = [SVJ_受注予定照会2014].[業者食材CD]"
	    xSql = xSql & " AND 企業店舗抽出.[業者食材名称] = [SVJ_受注予定照会2014].[業者食材名称]"
	    xSql = xSql & " AND 企業店舗抽出.[企業CD] = [SVJ_受注予定照会2014].[企業CD]"
	    If apintKaiPageHaisouPattern = 1 Then
	        xSql = xSql & " AND 企業店舗抽出.[配送ﾊﾟﾀｰﾝCD] = [SVJ_受注予定照会2014].[配送ﾊﾟﾀｰﾝCD]"
	        Call csMonitorLog("meisai_vbs.asp", "afUpdateNouhinbi_FromTo5")
	    End If
	End If
	
	xSql = xSql & " WHERE [SVJ_受注予定照会2014].[SESSIONID] = ?"
	xSql = xSql & " AND [SVJ_受注予定照会2014].[作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	
	Call csSQLMonitorLog("meisai_vbs.asp", "afUpdateNouhinbi_FromTo", xSql, xParameterList)
	'DELETE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateNouhinbi_FromTo(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afUpdateNouhinbi_FromTo = True
	
End Function

Function afCreate_VMKigyoTenpoShokuzaiSubQuery()
'************************************************************************
'*  関数名      : Function afCreate_VMKigyoTenpoShokuzaiSubQuery() 
'*  機能概要    : VM_企業店舗食材となるサブクエリを作成する
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴　  : Rev 14.9.4 新規作成 by 森川
'************************************************************************
    Dim xSql
    
    Call csMonitorLog("meisai_vbs.asp", "afCreate_VMKigyoTenpoShokuzaiSubQuery")
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & " VM_企業店舗食材WK.[企業CD]"
    xSql = xSql & ",VM_企業店舗食材WK.[企業名称]"
    xSql = xSql & ",VM_企業店舗食材WK.[店舗CD]"
    xSql = xSql & ",VM_企業店舗食材WK.[店舗名称]"
    xSql = xSql & ",convert(varchar, VM_企業店舗食材WK.[企業食材CD]) AS 企業食材CD"
    xSql = xSql & ",VM_企業店舗食材WK.[企業食材名称]"
    xSql = xSql & ",VM_企業店舗食材WK.[企業食材ｶﾅ名称]"
    xSql = xSql & ",VM_企業店舗食材WK.[半製品区分]"
    xSql = xSql & ",VM_企業店舗食材WK.[新仕入先開始日]"
    xSql = xSql & ",WK_旧食材情報.[業者CD] AS 仕入先CD"
    xSql = xSql & ",convert(varchar, WK_旧食材情報.[業者食材CD]) AS 業者食材CD"
    xSql = xSql & ",WK_旧食材情報.[業者食材名称]"
    xSql = xSql & ",WK_旧食材情報.[業者食材ｶﾅ名称]"
    xSql = xSql & ",WK_旧食材情報.[規格]"
    xSql = xSql & ",WK_旧食材情報.[規格ｶﾅ名称]"
    xSql = xSql & ",WK_新食材情報.[業者CD] AS 新仕入先CD"
    xSql = xSql & ",WK_旧食材情報.[単価単位]"
    xSql = xSql & ",WK_旧食材情報.[発注入数]"
    xSql = xSql & ",WK_旧食材情報.[発注単位]"
    xSql = xSql & ",convert(varchar, WK_新食材情報.[業者食材CD]) AS 新業者食材CD"
    xSql = xSql & ",WK_新食材情報.[業者食材名称] AS 新業者食材名称"
    xSql = xSql & ",WK_新食材情報.[業者食材ｶﾅ名称] AS 新業者食材ｶﾅ名称"
    xSql = xSql & ",WK_新食材情報.[規格] AS 新規格"
    xSql = xSql & ",WK_新食材情報.[規格ｶﾅ名称] AS 新規格ｶﾅ名称"
    xSql = xSql & ",WK_新食材情報.[単価単位] AS 新単価単位"
    xSql = xSql & ",WK_新食材情報.[発注入数] AS 新発注入数"
    xSql = xSql & ",WK_新食材情報.[発注単位] AS 新発注単位"
    xSql = xSql & ",VM_企業店舗食材WK.[自社管理項目]"
    xSql = xSql & " FROM ( "
    xSql = xSql & "	SELECT"
    xSql = xSql & "      VM_企業店舗食材TMP.*"
    xSql = xSql & "    FROM ( "
    xSql = xSql & "        SELECT"
    xSql = xSql & "          [M_店舗].[企業CD]"
    xSql = xSql & "          ,[M_企業].[企業名称]"
    xSql = xSql & "          ,[M_店舗].[店舗CD]"
    xSql = xSql & "          ,[M_企業食材].[企業食材CD]"
    xSql = xSql & "          ,[M_店舗].[業態CD]"
    xSql = xSql & "          ,[M_企業食材].[企業食材名称]"
    xSql = xSql & "          ,[M_企業食材].[企業食材ｶﾅ名称]"
    xSql = xSql & "          ,[M_企業食材].[半製品区分]"
    xSql = xSql & "          ,[M_店舗].[店舗名称]"
    xSql = xSql & "          ,CASE WHEN [M_食材店舗単価].[新仕入先開始日] IS NOT NULL "
    xSql = xSql & "            THEN [M_食材店舗単価].[新仕入先開始日] "
    xSql = xSql & "            WHEN [M_食材店舗単価].[新仕入先開始日] IS NULL AND [M_食材地区単価].[新仕入先開始日] IS NOT NULL"
    xSql = xSql & "            THEN [M_食材地区単価].[新仕入先開始日] "
    xSql = xSql & "            ELSE [M_企業食材].[新仕入先開始日]"
    xSql = xSql & "            END AS 新仕入先開始日"
    xSql = xSql & "          ,CASE WHEN [M_食材店舗単価].[新仕入先開始日] IS NOT NULL "
    xSql = xSql & "            THEN [M_食材店舗単価].[旧食材ID] "
    xSql = xSql & "            WHEN [M_食材店舗単価].[新仕入先開始日] IS NULL AND [M_食材地区単価].[旧食材ID] IS NOT NULL"
    xSql = xSql & "            THEN [M_食材地区単価].[旧食材ID] "
    xSql = xSql & "            ELSE [M_企業食材].[旧食材ID]"
    xSql = xSql & "            END AS 旧食材ID"
    xSql = xSql & "          ,CASE WHEN [M_食材店舗単価].[新仕入先開始日] IS NOT NULL "
    xSql = xSql & "            THEN [M_食材店舗単価].[新食材ID] "
    xSql = xSql & "            WHEN [M_食材店舗単価].[新仕入先開始日] IS NULL AND [M_食材地区単価].[新食材ID] IS NOT NULL"
    xSql = xSql & "            THEN [M_食材地区単価].[新食材ID] "
    xSql = xSql & "            ELSE [M_企業食材].[新食材ID]"
    xSql = xSql & "            END AS 新食材ID"
    xSql = xSql & "          ,[M_企業食材].[配送区分]"
    xSql = xSql & "          ,CASE WHEN [M_企業食材].[配送区分] = 1 "
    xSql = xSql & "            THEN IsNull([M_配送店舗設定].[配送部門CD], 0) "
    xSql = xSql & "            ELSE [M_企業食材].[配送部門CD]"
    xSql = xSql & "            END AS 配送部門CD"
    xSql = xSql & "          ,[M_企業食材].[自社管理項目]"
    xSql = xSql & "        FROM [M_店舗] WITH(NOLOCK)"
    xSql = xSql & "          INNER JOIN [M_企業食材] WITH(NOLOCK)"
    xSql = xSql & "          ON [M_店舗].[企業CD] = [M_企業食材].[企業CD]"
    xSql = xSql & "          LEFT JOIN [M_食材地区単価] WITH(NOLOCK)"
    xSql = xSql & "          ON [M_店舗].[企業CD] = [M_食材地区単価].[企業CD]"
    xSql = xSql & "          AND [M_店舗].[地区CD] = [M_食材地区単価].[地区CD]"
    xSql = xSql & "          AND [M_企業食材].[企業食材CD] = [M_食材地区単価].[企業食材CD]"
    xSql = xSql & "          LEFT JOIN [M_食材店舗単価] WITH(NOLOCK)"
    xSql = xSql & "          ON [M_店舗].[企業CD] = [M_食材店舗単価].[企業CD]"
    xSql = xSql & "          AND [M_店舗].[店舗CD] = [M_食材店舗単価].[店舗CD]"
    xSql = xSql & "          AND [M_企業食材].[企業食材CD] = [M_食材店舗単価].[企業食材CD]"
    xSql = xSql & "          LEFT JOIN [M_配送店舗設定] WITH (NOLOCK)"
    xSql = xSql & "          ON [M_店舗].[企業CD] = [M_配送店舗設定].[企業CD]"
    xSql = xSql & "          AND [M_店舗].[店舗CD] = [M_配送店舗設定].[店舗CD]"
    xSql = xSql & "          INNER JOIN M_企業 WITH (NOLOCK)"
    xSql = xSql & "          ON [M_店舗].[企業CD] = [M_企業].[企業CD]"
    xSql = xSql & "          LEFT JOIN [M_店舗別食材終了日設定] WITH (NOLOCK)"
    xSql = xSql & "          ON [M_店舗].[企業CD] = [M_店舗別食材終了日設定].[企業CD]"
    xSql = xSql & "          AND [M_店舗].[店舗CD] = [M_店舗別食材終了日設定].[店舗CD]"
    xSql = xSql & "          AND [M_企業食材].[企業食材CD] = [M_店舗別食材終了日設定].[企業食材CD]"
    xSql = xSql & "    ) AS VM_企業店舗食材TMP"
    xSql = xSql & "    LEFT JOIN (SELECT * FROM [M_使用食材選択] WHERE [区分] = 0) AS WK_業態食材 "
    xSql = xSql & "      ON VM_企業店舗食材TMP.[企業CD] = WK_業態食材.[企業CD]"
    xSql = xSql & "      AND VM_企業店舗食材TMP.[業態CD] = WK_業態食材.[KeyCD]"
    xSql = xSql & "      AND VM_企業店舗食材TMP.[企業食材CD] = WK_業態食材.[企業食材CD]"
    xSql = xSql & "    LEFT JOIN (SELECT * FROM [M_使用食材選択] WHERE [区分] = 1) AS WK_店舗食材 "
    xSql = xSql & "      ON VM_企業店舗食材TMP.[企業CD] = WK_店舗食材.[企業CD]"
    xSql = xSql & "      AND VM_企業店舗食材TMP.[店舗CD] = WK_店舗食材.[KeyCD]"
    xSql = xSql & "      AND VM_企業店舗食材TMP.[企業食材CD] = WK_店舗食材.[企業食材CD]"
    xSql = xSql & "    WHERE"
    xSql = xSql & "      WK_業態食材.[企業食材CD] IS NULL "
    xSql = xSql & "      AND WK_店舗食材.[企業食材CD] IS NULL"
    xSql = xSql & ") AS VM_企業店舗食材WK"
    xSql = xSql & " LEFT JOIN ( "
    xSql = xSql & "  SELECT"
    xSql = xSql & "    [M_業者企業食材].*"
    xSql = xSql & "    , [M_店舗仕入先選択].[店舗CD]"
    xSql = xSql & "  FROM [M_業者企業食材] WITH (NOLOCK)"
    xSql = xSql & "  INNER JOIN [M_店舗仕入先選択] WITH (NOLOCK)"
    xSql = xSql & "  ON [M_業者企業食材].[企業CD] = [M_店舗仕入先選択].[企業CD]"
    xSql = xSql & "  AND [M_業者企業食材].[業者CD] = [M_店舗仕入先選択].[仕入先CD]"
    xSql = xSql & ") AS WK_旧食材情報"
    xSql = xSql & "  ON WK_旧食材情報.食材ID = VM_企業店舗食材WK.旧食材ID "
    xSql = xSql & "  AND WK_旧食材情報.企業CD = VM_企業店舗食材WK.企業CD "
    xSql = xSql & "  AND WK_旧食材情報.店舗CD = CASE WHEN VM_企業店舗食材WK.[配送部門CD] <> 0 "
    xSql = xSql & "								  THEN VM_企業店舗食材WK.[配送部門CD]"
    xSql = xSql & "								  ELSE VM_企業店舗食材WK.[店舗CD]"
    xSql = xSql & "								  END"
    xSql = xSql & " LEFT JOIN ( "
    xSql = xSql & "  SELECT"
    xSql = xSql & "    [M_業者企業食材].*"
    xSql = xSql & "    ,[M_店舗仕入先選択].[店舗CD]"
    xSql = xSql & "  FROM [M_業者企業食材] WITH (NOLOCK)"
    xSql = xSql & "  INNER JOIN [M_店舗仕入先選択] WITH (NOLOCK)"
    xSql = xSql & "  ON [M_業者企業食材].[企業CD] = [M_店舗仕入先選択].[企業CD]"
    xSql = xSql & "  AND [M_業者企業食材].[業者CD] = [M_店舗仕入先選択].[仕入先CD]"
    xSql = xSql & ") WK_新食材情報"
    xSql = xSql & "  ON WK_新食材情報.[食材ID] = VM_企業店舗食材WK.[新食材ID]"
    xSql = xSql & "  AND WK_新食材情報.[企業CD] = VM_企業店舗食材WK.[企業CD]"
    xSql = xSql & "  AND WK_新食材情報.[店舗CD] = CASE WHEN VM_企業店舗食材WK.[配送部門CD] <> 0 "
    xSql = xSql & "									THEN VM_企業店舗食材WK.[配送部門CD]"
    xSql = xSql & "									ELSE VM_企業店舗食材WK.[店舗CD]"
    xSql = xSql & "									END"
    xSql = xSql & "  AND IsNull(VM_企業店舗食材WK.[新食材ID], 0) <> 0 "
    xSql = xSql & " LEFT JOIN ( "
    xSql = xSql & "  SELECT"
    xSql = xSql & "    [企業CD]"
    xSql = xSql & "    ,[店舗CD]"
    xSql = xSql & "    ,[FC区分] AS 配送FC "
    xSql = xSql & "  FROM [M_店舗] WITH(NOLOCK)"
    xSql = xSql & "  WHERE [店舗区分] = 2"
    xSql = xSql & ") AS WK_配送 "
    xSql = xSql & " ON VM_企業店舗食材WK.[企業CD] = WK_配送.[企業CD]"
    xSql = xSql & " AND VM_企業店舗食材WK.[配送部門CD] = WK_配送.[店舗CD]"
    xSql = xSql & " WHERE( "
    xSql = xSql & "  ( VM_企業店舗食材WK.[半製品区分] = 0"
    xSql = xSql & "    AND NOT ( WK_旧食材情報.[業者CD] IS NULL AND WK_新食材情報.[業者CD] IS NULL)) "
    xSql = xSql & "  OR VM_企業店舗食材WK.[半製品区分] = 1"
    xSql = xSql & ") "
    
    Call csSQLMonitorLog("meisai_vbs.asp", "afCreate_VMKigyoTenpoShokuzaiSubQuery", xSql, "")
    afCreate_VMKigyoTenpoShokuzaiSubQuery = xSql

End Function

%>
