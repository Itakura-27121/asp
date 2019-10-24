<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"

	'■変数宣言
	'---検索条件
	Dim aplngHacchumotoShiiresakiCd     '発注元仕入先CD(中帳合)
	Dim aplngKigyoCd				    '企業CD
	Dim aplngTenpoCd                    '店舗CD
	Dim apintShiteiDateKubun            '指定日区分
	Dim apintDateRangeKubun             '指定日範囲区分
	Dim apdateShiteiDateFrom    	    '発注日／納品日(From)
	Dim apdateShiteiDateTo    	        '発注日／納品日(To)
	Dim apstrShiiresakiCodeFrom		    '仕入先コード(From)
	Dim apstrShiiresakiCodeTo		    '仕入先コード(To)
	Dim apstrShiiresakiCode			    '仕入先コード(複数)
	Dim apintShiiresakiCodeMethod	    '仕入先コード(指定条件)
	Dim apstrShiiresakiName			    '仕入先名
	Dim apintDenpyoNumberKubun		    '伝票番号区分
	Dim apstrDenpyoNumberFrom		    '伝票番号(From)
	Dim apstrDenpyoNumberTo		        '伝票番号(To)
	Dim apstrDenpyoNumber			    '伝票番号(複数)
	Dim apintDenpyoNumberMethod	        '伝票番号(指定条件)
    Dim apintJuchuSoushinKubun          '受注確定書送信
    Dim apintHacchuSoushinKubun         '発注書送信
    Dim apintShokuzaiCodeKubun          '食材コード区分
	Dim apstrShokuzaiCodeFrom		    '食材コード(From)
	Dim apstrShokuzaiCodeTo				'食材コード(To)
	Dim apstrShokuzaiCode				'食材コード(複数)
	Dim apintShokuzaiCodeMethod	        '食材コード(指定条件)
	Dim apintDisplayCount			    '表示件数
	Dim apintDisplayOrder               '表示順
	Dim apblnIsError                    'エラー区分
	Dim apintMeisaiType                 '明細表示タイプ
	'---明細表示時に使用
	Dim apstrWorkCreateDate			    'ワーク作成日時
	Dim apstrShiteiDenpyoNo             '伝票番号(単一指定)
	Dim apstrDenpyoCreateNouhinbi       '伝票作成時納品日
	Dim aplngDataCount				    'データ件数
	Dim aplngRecordCnt				    '表示レコード件数
	Dim aparrRecordTbl()			    '表示レコード配列
	Dim apintCurrentPage			    '現在ページ
	
	

Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Sub asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'*              : Rev14.7.22　受注確定書一括送信機能追加 by 森川
'*              : Rev15.3.18　検索条件に発注元伝票番号、企業食材コードを追加 by 藤本
'************************************************************************
	
	'--------------------------------------------------
	'   変数初期化処理
	'--------------------------------------------------
	aplngHacchumotoShiiresakiCd  = 0
	aplngKigyoCd				 = 0
	aplngTenpoCd                 = 0
	apstrShiiresakiCodeFrom		 = ""
	apstrShiiresakiCodeTo		 = ""
	apstrShiiresakiCode			 = ""
	apintShiiresakiCodeMethod    = G_CON_SHITEI_METHOD_VALUE
	apstrShiiresakiName          = ""
	apstrDenpyoNumberFrom		 = ""
	apstrDenpyoNumberTo		     = ""
	apstrDenpyoNumber			 = ""
	apintDenpyoNumberKubun       = P_CON_DENPYO_NUMBER_KUBUN_JISHA
	apintDenpyoNumberMethod	     = G_CON_SHITEI_METHOD_VALUE
	apdateShiteiDateFrom    	 = cfIIf(Hour(Now) < 4, cfFormatDateYMD(DateAdd("d", -1, Now)), cfFormatDateYMD(Now))    '4時より前は前日とする
	apdateShiteiDateTo    	     = cfIIf(Hour(Now) < 4, cfFormatDateYMD(DateAdd("d", -1, Now)), cfFormatDateYMD(Now))    '4時より前は前日とする
	apintShiteiDateKubun         = P_CON_SHITEI_DATE_HACCHU
	apintDateRangeKubun          = P_CON_DATE_RANGE_KUBUN_RANGE
	apintHacchuSoushinKubun      = P_CON_SOUSHIN_KUBUN_ALL
	apintJuchuSoushinKubun       = P_CON_SOUSHIN_KUBUN_ALL
	apintShokuzaiCodeKubun       = P_CON_SHOKUZAI_CODE_JISHA
	apstrShokuzaiCodeFrom		 = ""
	apstrShokuzaiCodeTo		     = ""
	apstrShokuzaiCode			 = ""
	apintShokuzaiCodeMethod      = G_CON_SHITEI_METHOD_VALUE
	apintDenpyoNumberMethod	     = G_CON_SHITEI_METHOD_VALUE
	apintDisplayCount			 = P_CON_MAX_COUNT_DEFAULT
	apintDisplayOrder            = P_CON_DISPLAY_ORDER_DENPYONUMBER
	apintMeisaiType              = P_CON_MEISAI_TYPE_SEARCH	
	
	'--------------------------------------------------
	'   セレクトボックス・検索レイヤー用
	'--------------------------------------------------
	'起点日を取得
	If Not(cfGetKitenDay_Shiiresaki(aplngLogonShiiresakiCd, cfSetDatetime, apstrKitenDay, apblnConst_DebugMode)) Then
		apintDefault_ErrCd = P_CON_ERROR_CODE_JUCHUKIHON_NONE
		Exit Sub
	End If
	
	'企業リストの存在チェック
	If Not cfIsExistShiiresakiHacchuKigyoList_TN(aplngLogonShiiresakiCd, apintLogonEigyoshoCd, apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_ERROR_CODE_KIGYO_NONE
		Exit sub
	End If
	
	'仕入先関連付けの存在チェック
	If Not afIsExistShiiresakiKanren() Then
	    Exit Sub
	End If
	
	'営業所間取引設定の存在チェック
	If Not afIsExist_EigyoshoKanren() Then
		Exit sub
	End If
	
	'発注先仕入先の存在チェック
	If Not afIsExistHacchusaki() Then
		Exit sub
	End If
	
	
	
End Sub

Sub asReCreate_Meisai()
'************************************************************************
'*  関数名      : Sub asReCreate_Meisai()
'*  機能概要    : 明細再表示用のデータ取得
'*  引数        : 無し
'*  備考        : 伝票入力画面（TNF070）から遷移時に使用
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
    
    '遷移前情報の取得
    apstrWorkCreateDate         = Trim(CStr(Request("hidWkCreateDate")))
    apstrShiteiDenpyoNo         = Trim(CStr(Request("hidDenpyoNo")))
    apstrDenpyoCreateNouhinbi   = Trim(CStr(Request("hidCreateNouhinbi")))
    apintDisplayCount           = cfTryCInt(Trim(CStr(Request("hidDispCount"))),P_CON_MAX_COUNT_DEFAULT)
    apintCurrentPage            = cfTryCInt(Trim(CStr(Request("hidCurrentPage"))),1)
    apintDisplayOrder           = cfTryCInt(Trim(CStr(Request("hidDispOrder"))),P_CON_DISPLAY_ORDER_DENPYONUMBER)
    
    'ワークテーブルの更新
    If Not afUpdateWk_DenpyoData() Then
        Exit Sub
    End If
    
    '再送信ボタン押下状態の解除
    If Not afUpdateWork_SoushinStatus_ReTransmitClear() Then
        Exit Sub
    End If
    
    'ワークデータ取得
    If Not afGetWorkDataList() Then
        Exit Sub
    End If
    
    

End Sub

'******
'*----- 存在チェック用関数
'******

Function afIsExistShiiresakiKanren()
'************************************************************************
'*  関数名      : Function afIsExistShiiresakiKanren
'*  機能概要    : M_仕入先発注_仕入先関連の存在チェック
'*  引数        : 
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
	Dim xSql
	Dim xParameterList
		
	
	afIsExistShiiresakiKanren = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " *"
	xSql = xSql & " FROM [M_仕入先発注_仕入先関連] WITH(NOLOCK)"
	xSql = xSql & " WHERE [発注元仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
	
	Select Case cfIsExistData_Param(xSql, xParameterList, "afIsExistShiiresakiKanren(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
	Case SQL_DATA_NONE
		apintDefault_ErrCd = P_CON_ERROR_CODE_SHIIRESAKI_KANREN_NONE
	Case Else
		'SQL_SUCCESS
		afIsExistShiiresakiKanren = True
	End Select
	Set xParameterList = Nothing
	
End Function

Function afIsExist_EigyoshoKanren()
'************************************************************************
'*  関数名      : Function afIsExist_EigyoshoKanren
'*  機能概要    : M_仕入先発注_営業所間取引設定の存在チェック
'*  引数        : 
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
	Dim xSql
	Dim xParameterList
		
	
	afIsExist_EigyoshoKanren = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " *"
	xSql = xSql & " FROM [M_仕入先発注_営業所関連] WITH(NOLOCK)"
	xSql = xSql & " WHERE [発注元仕入先CD] = ?"
	xSql = xSql & " AND [発注元営業所CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)		'営業所CD:Numeric(3,0)
	
	Select Case cfIsExistData_Param(xSql, xParameterList, "afIsExist_EigyoshoKanren(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
	Case SQL_DATA_NONE
		apintDefault_ErrCd = P_CON_ERROR_CODE_EIGYOSHO_KANREN_NONE
	Case Else
		'SQL_SUCCESS
		afIsExist_EigyoshoKanren = True
	End Select
	Set xParameterList = Nothing
	
End Function

Function afIsExistHacchusaki()
'************************************************************************
'*  関数名      : Function afIsExistHacchusaki
'*  機能概要    : M_仕入先発注_発注先選択の存在チェック
'*  引数        : 
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
	Dim xSql
	Dim xParameterList
		
	
	afIsExistHacchusaki = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " *"
	xSql = xSql & " FROM [M_仕入先発注_発注先選択] WITH(NOLOCK)"
	xSql = xSql & " WHERE [発注元仕入先CD] = ?"
	xSql = xSql & " AND [発注元営業所CD] = ?"
	xSql = xSql & " AND [発注不可フラグ] = 0"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)		'営業所CD:AddNumeric(3,0)
	
	Select Case cfIsExistData_Param(xSql, xParameterList, "afIsExistHacchusaki(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
	Case SQL_DATA_NONE
		apintDefault_ErrCd = P_CON_ERROR_CODE_HACCHUSAKI_NONE
	Case Else
		'SQL_SUCCESS
		afIsExistHacchusaki = True
	End Select
	Set xParameterList = Nothing
	
End Function

'******
'*----- ワーク操作用関数
'******


Function afUpdateWk_DenpyoData()
'************************************************************************
'*  関数名      : Function afUpdateWk_DenpyoData
'*  機能概要    : 伝票入力情報をワークテーブルに反映
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : TNF070から遷移後に使用
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateWk_DenpyoData = False
	
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [WTN_発注伝票一覧] SET"
	xSql = xSql & " [発注元受信伝票番号] = IsNull(TMP_入出荷予定伝票MF.[発注元受信伝票番号],'')"
	xSql = xSql & ",[伝票最終更新日時] = [N_入出荷予定伝票HF].[更新日付]"
	xSql = xSql & ",[発注日] = [N_入出荷予定伝票HF].[発注日]"
	xSql = xSql & ",[納品日] = [N_入出荷予定伝票HF].[納品日]"
	xSql = xSql & ",[伝票区分] = [N_入出荷予定伝票HF].[伝票区分]"
	xSql = xSql & ",[明細行数] = TMP_入出荷予定伝票MF.[明細行数]"
	'--*発注先情報*--
	xSql = xSql & ",[発注先最終送信日時] = 発注先発注書送信履歴.[更新日付] "
	xSql = xSql & ",[発注先送信ステータス] = (CASE WHEN 発注先発注書送信方法.[送信方法区分] IS NULL" 
	xSql = xSql & "                                 THEN " & P_CON_SOUSHIN_STATUS_NOT_REQUIRE_TRANSMIT
	xSql = xSql & "                                WHEN 発注先発注書送信方法.[送信方法区分] = " & P_CON_SOUSHIN_METHOD_KUBUN_CSVDL
	xSql = xSql & "                                 THEN " & P_CON_SOUSHIN_STATUS_MANUAL_TRANSMIT
	xSql = xSql & "                                WHEN [N_入出荷予定伝票HF].[更新日付] <= 発注先発注書送信履歴.[更新日付] "
	xSql = xSql & "                                 THEN " & P_CON_SOUSHIN_STATUS_ALREADY_TRANSMITTED
	xSql = xSql & "                                ELSE " & P_CON_SOUSHIN_STATUS_CAN_TRANSMIT & " END)"
	'--*納品先情報*--
	xSql = xSql & ",[納品先最終送信日時] = 納品先受注確定書送信履歴.[更新日付] "
	xSql = xSql & ",[納品先送信ステータス] = (CASE WHEN IsNull(納品先受注確定書送信方法.[送信方法区分]," & P_CON_SOUSHIN_METHOD_KUBUN_NOT_REQUIRED & ") = " & P_CON_SOUSHIN_METHOD_KUBUN_NOT_REQUIRED
	xSql = xSql & "                                 THEN " & P_CON_SOUSHIN_STATUS_NOT_REQUIRE_TRANSMIT
	xSql = xSql & "                                WHEN [N_入出荷予定伝票HF].[更新日付] <= 納品先受注確定書送信履歴.[更新日付] "
	xSql = xSql & "                                 THEN " & P_CON_SOUSHIN_STATUS_ALREADY_TRANSMITTED
	xSql = xSql & "                                ELSE " & P_CON_SOUSHIN_STATUS_CAN_TRANSMIT & " END)"
	'--*中帳合情報*--
	xSql = xSql & ",[中帳合最終送信日時] = 中帳合受注確定書送信履歴.[更新日付] "
	xSql = xSql & ",[中帳合送信ステータス] = (CASE WHEN IsNull(中帳合受注確定書送信方法.[送信方法区分]," & P_CON_SOUSHIN_METHOD_KUBUN_NOT_REQUIRED & ") = " & P_CON_SOUSHIN_METHOD_KUBUN_NOT_REQUIRED
	xSql = xSql & "                                 THEN " & P_CON_SOUSHIN_STATUS_NOT_REQUIRE_TRANSMIT
	xSql = xSql & "                                WHEN [N_入出荷予定伝票HF].[更新日付] <= 中帳合受注確定書送信履歴.[更新日付] "
	xSql = xSql & "                                 THEN " & P_CON_SOUSHIN_STATUS_ALREADY_TRANSMITTED
	xSql = xSql & "                                ELSE " & P_CON_SOUSHIN_STATUS_CAN_TRANSMIT & " END)"
		
	xSql = xSql & " FROM [WTN_発注伝票一覧] WITH(NOLOCK)"
	
	'====Join====
	'---N_入出荷予定伝票HF
	xSql = xSql & " LEFT JOIN [N_入出荷予定伝票HF] WITH(NOLOCK)"
	xSql = xSql & " ON  [N_入出荷予定伝票HF].[発注元仕入先CD]           = [WTN_発注伝票一覧].[発注元仕入先CD]"
	xSql = xSql & " AND [N_入出荷予定伝票HF].[発注元仕入先買掛伝票番号] = [WTN_発注伝票一覧].[発注元仕入先買掛伝票番号]"
	xSql = xSql & " AND [N_入出荷予定伝票HF].[伝票作成時納品日]         = [WTN_発注伝票一覧].[伝票作成時納品日]"
	'---N_入出荷予定伝票MF
	xSql = xSql & " LEFT JOIN ("
	xSql = xSql & " SELECT "
	xSql = xSql & " [N_入出荷予定伝票MF].[発注元仕入先CD]"
	xSql = xSql & ",[N_入出荷予定伝票MF].[発注元仕入先買掛伝票番号]"
	xSql = xSql & ",[N_入出荷予定伝票MF].[伝票作成時納品日]"
	xSql = xSql & ",[N_入出荷予定伝票MF].[発注元受信伝票番号]"
	xSql = xSql & ", COUNT(*) AS 明細行数"
	xSql = xSql & ",[N_入出荷予定伝票MF].[納品先企業CD]"
	xSql = xSql & ",[N_入出荷予定伝票MF].[納品先店舗CD]"
	xSql = xSql & ",[N_入出荷予定伝票MF].[帳合先仕入先CD]"
	xSql = xSql & ",[N_入出荷予定伝票MF].[帳合先営業所CD]"
	xSql = xSql & " FROM [N_入出荷予定伝票MF] WITH(NOLOCK)"
	xSql = xSql & " GROUP BY"
	xSql = xSql & " [N_入出荷予定伝票MF].[発注元仕入先CD]"
	xSql = xSql & ",[N_入出荷予定伝票MF].[発注元仕入先買掛伝票番号]"
	xSql = xSql & ",[N_入出荷予定伝票MF].[伝票作成時納品日]"
	xSql = xSql & ",[N_入出荷予定伝票MF].[発注元受信伝票番号]"
	xSql = xSql & ",[N_入出荷予定伝票MF].[納品先企業CD]"
	xSql = xSql & ",[N_入出荷予定伝票MF].[納品先店舗CD]"
	xSql = xSql & ",[N_入出荷予定伝票MF].[帳合先仕入先CD]"
	xSql = xSql & ",[N_入出荷予定伝票MF].[帳合先営業所CD]"
	xSql = xSql & " ) AS TMP_入出荷予定伝票MF"
	xSql = xSql & " ON  TMP_入出荷予定伝票MF.[発注元仕入先CD]           = [WTN_発注伝票一覧].[発注元仕入先CD]"
	xSql = xSql & " AND TMP_入出荷予定伝票MF.[発注元仕入先買掛伝票番号] = [WTN_発注伝票一覧].[発注元仕入先買掛伝票番号]"
	xSql = xSql & " AND TMP_入出荷予定伝票MF.[伝票作成時納品日]         = [WTN_発注伝票一覧].[伝票作成時納品日]"
	'--*発注先情報*--
    '---M_仕入先発注_発注書送信方法【発注先発注書送信方法】
	xSql = xSql & " LEFT JOIN [M_仕入先発注_発注書送信方法] AS 発注先発注書送信方法 WITH(NOLOCK)"
	xSql = xSql & " ON  発注先発注書送信方法.[発注元仕入先CD]    = [N_入出荷予定伝票HF].[発注元仕入先CD]"
	xSql = xSql & " AND 発注先発注書送信方法.[発注元営業所CD]    = [N_入出荷予定伝票HF].[発注元営業所CD]"
	xSql = xSql & " AND 発注先発注書送信方法.[発注先仕入先CD]    = [N_入出荷予定伝票HF].[発注先仕入先CD]"
	xSql = xSql & " AND 発注先発注書送信方法.[発注先営業所CD]    = [N_入出荷予定伝票HF].[発注先営業所CD]"
	'---N_入出荷予定伝票HF_受発注情報送信履歴【発注先発注書送信履歴】
    xSql = xSql & " LEFT JOIN [N_入出荷予定伝票HF_受発注情報送信履歴] AS 発注先発注書送信履歴 WITH(NOLOCK)"
	xSql = xSql & " ON  発注先発注書送信履歴.[発注元仕入先CD]           = [WTN_発注伝票一覧].[発注元仕入先CD]"
	xSql = xSql & " AND 発注先発注書送信履歴.[発注元仕入先買掛伝票番号] = [WTN_発注伝票一覧].[発注元仕入先買掛伝票番号]"
	xSql = xSql & " AND 発注先発注書送信履歴.[伝票作成時納品日]         = [WTN_発注伝票一覧].[伝票作成時納品日]"
	xSql = xSql & " AND 発注先発注書送信履歴.[送信先企業区分]           = " & P_CON_KIGYO_KUBUN_SHIIRESAKI
	xSql = xSql & " AND 発注先発注書送信履歴.[送信先企業CD]             = [WTN_発注伝票一覧].[発注先仕入先CD]"
	xSql = xSql & " AND 発注先発注書送信履歴.[送信先店舗CD]             = [WTN_発注伝票一覧].[発注先営業所CD]"
	xSql = xSql & " AND 発注先発注書送信履歴.[送信内容区分]             = " & P_CON_SOUSHIN_INFO_KUBUN_HACCHU
	xSql = xSql & " AND 発注先発注書送信履歴.[送信先区分]               = " & P_CON_SOUSHINSAKI_KUBUN_HACCHUSAKI_SHIIRESAKI
	xSql = xSql & " AND 発注先発注書送信履歴.[直近履歴フラグ]           = 1 "
	'--*納品先情報*--
	'---M_仕入先発注_受注確定書送信方法【納品先受注確定書送信方法】
	xSql = xSql & " LEFT JOIN [M_仕入先発注_受注確定書送信方法] AS 納品先受注確定書送信方法 WITH(NOLOCK)"
	xSql = xSql & " ON  納品先受注確定書送信方法.[発注先仕入先CD]    = [N_入出荷予定伝票HF].[発注元仕入先CD]"
	xSql = xSql & " AND 納品先受注確定書送信方法.[発注先営業所CD]    = [N_入出荷予定伝票HF].[発注元営業所CD]"
	xSql = xSql & " AND 納品先受注確定書送信方法.[発注元企業区分]    = " & P_CON_KIGYO_KUBUN_KIGYO
	xSql = xSql & " AND 納品先受注確定書送信方法.[発注元企業CD]    = TMP_入出荷予定伝票MF.[納品先企業CD]"
	xSql = xSql & " AND 納品先受注確定書送信方法.[発注元店舗CD]    = TMP_入出荷予定伝票MF.[納品先店舗CD]"
	'---N_入出荷予定伝票HF_受発注情報送信履歴【納品先受注確定書送信履歴】
    xSql = xSql & " LEFT JOIN [N_入出荷予定伝票HF_受発注情報送信履歴] AS 納品先受注確定書送信履歴 WITH(NOLOCK)"
	xSql = xSql & " ON  納品先受注確定書送信履歴.[発注元仕入先CD]           = [WTN_発注伝票一覧].[発注元仕入先CD]"
	xSql = xSql & " AND 納品先受注確定書送信履歴.[発注元仕入先買掛伝票番号] = [WTN_発注伝票一覧].[発注元仕入先買掛伝票番号]"
	xSql = xSql & " AND 納品先受注確定書送信履歴.[伝票作成時納品日]         = [WTN_発注伝票一覧].[伝票作成時納品日]"
	xSql = xSql & " AND 納品先受注確定書送信履歴.[送信先企業区分]           = " & P_CON_KIGYO_KUBUN_KIGYO
	xSql = xSql & " AND 納品先受注確定書送信履歴.[送信先企業CD]             = [WTN_発注伝票一覧].[納品先企業CD]"
	xSql = xSql & " AND 納品先受注確定書送信履歴.[送信先店舗CD]             = [WTN_発注伝票一覧].[納品先店舗CD]"
	xSql = xSql & " AND 納品先受注確定書送信履歴.[送信内容区分]             = " & P_CON_SOUSHIN_INFO_KUBUN_JUCHUKAKUTEI
	xSql = xSql & " AND 納品先受注確定書送信履歴.[送信先区分]               = " & P_CON_SOUSHINSAKI_KUBUN_NOUHINSAKI
	xSql = xSql & " AND 納品先受注確定書送信履歴.[直近履歴フラグ]           = 1 "
    '--*中帳合情報*--
    '---M_仕入先発注_受注確定書送信方法【中帳合受注確定書送信方法】
	xSql = xSql & " LEFT JOIN [M_仕入先発注_受注確定書送信方法] AS 中帳合受注確定書送信方法 WITH(NOLOCK)"
	xSql = xSql & " ON  中帳合受注確定書送信方法.[発注先仕入先CD]    = [N_入出荷予定伝票HF].[発注元仕入先CD]"
	xSql = xSql & " AND 中帳合受注確定書送信方法.[発注先営業所CD]    = [N_入出荷予定伝票HF].[発注元営業所CD]"
	xSql = xSql & " AND 中帳合受注確定書送信方法.[発注元企業区分]    = " & P_CON_KIGYO_KUBUN_SHIIRESAKI
	xSql = xSql & " AND 中帳合受注確定書送信方法.[発注元企業CD]    = TMP_入出荷予定伝票MF.[帳合先仕入先CD]"
	xSql = xSql & " AND 中帳合受注確定書送信方法.[発注元店舗CD]    = TMP_入出荷予定伝票MF.[帳合先営業所CD]"
	'---N_入出荷予定伝票HF_受発注情報送信履歴【中帳合受注確定書送信履歴】
	xSql = xSql & " LEFT JOIN [N_入出荷予定伝票HF_受発注情報送信履歴] AS 中帳合受注確定書送信履歴 WITH(NOLOCK)"
	xSql = xSql & " ON  中帳合受注確定書送信履歴.[発注元仕入先CD]           = [WTN_発注伝票一覧].[発注元仕入先CD]"
	xSql = xSql & " AND 中帳合受注確定書送信履歴.[発注元仕入先買掛伝票番号] = [WTN_発注伝票一覧].[発注元仕入先買掛伝票番号]"
	xSql = xSql & " AND 中帳合受注確定書送信履歴.[伝票作成時納品日]         = [WTN_発注伝票一覧].[伝票作成時納品日]"
	xSql = xSql & " AND 中帳合受注確定書送信履歴.[送信先企業区分]           = " & P_CON_KIGYO_KUBUN_SHIIRESAKI
	xSql = xSql & " AND 中帳合受注確定書送信履歴.[送信先企業CD]             = [WTN_発注伝票一覧].[中帳合仕入先CD]"
	xSql = xSql & " AND 中帳合受注確定書送信履歴.[送信先店舗CD]             = [WTN_発注伝票一覧].[中帳合営業所CD]"
	xSql = xSql & " AND 中帳合受注確定書送信履歴.[送信内容区分]             = " & P_CON_SOUSHIN_INFO_KUBUN_JUCHUKAKUTEI
	xSql = xSql & " AND 中帳合受注確定書送信履歴.[送信先区分]               = " & P_CON_SOUSHINSAKI_KUBUN_NAKACHOAI
	xSql = xSql & " AND 中帳合受注確定書送信履歴.[直近履歴フラグ]           = 1 "
	
	xSql = xSql & " WHERE [WTN_発注伝票一覧].[SESSIONID] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	xSql = xSql & " AND [WTN_発注伝票一覧].[作成日時] = ?"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	xSql = xSql & " AND [WTN_発注伝票一覧].[発注元仕入先買掛伝票番号] = ?"
	Call xParameterList.AddVarchar(apstrShiteiDenpyoNo, 18)		'伝票番号, varchar(18)
	xSql = xSql & " AND [WTN_発注伝票一覧].[伝票作成時納品日] = ?"
	Call xParameterList.AddVarchar(apstrDenpyoCreateNouhinbi, 10)		'伝票作成時納品日, varchar(10)
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWk_DenpyoData(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afUpdateWk_DenpyoData = True
	
End Function



Function afUpdateWork_SoushinStatus_ReTransmitClear()
'************************************************************************
'*  関数名      : Function afUpdateWork_SoushinStatus_ReTransmitClear
'*  機能概要    : 再送信ボタン押下状態の解除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 発注伝票入力(tnf070)から戻るときに使用
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
    Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateWork_SoushinStatus_ReTransmitClear = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	'--発注先送信ステータスの更新
	xSql = xSql & "UPDATE [WTN_発注伝票一覧] SET"
	xSql = xSql & " [発注先送信ステータス] = CASE WHEN [WTN_発注伝票一覧].[伝票最終更新日時] <= 発注先発注書送信履歴.[更新日付] "
	xSql = xSql & "                               THEN " & P_CON_SOUSHIN_STATUS_ALREADY_TRANSMITTED
	xSql = xSql & "                               ELSE " & P_CON_SOUSHIN_STATUS_CAN_TRANSMIT & " END"
	xSql = xSql & " FROM [WTN_発注伝票一覧] WITH(NOLOCK)"
	'---N_入出荷予定伝票HF_受発注情報送信履歴【発注先発注書送信履歴】
    xSql = xSql & " LEFT JOIN [N_入出荷予定伝票HF_受発注情報送信履歴] AS 発注先発注書送信履歴 WITH(NOLOCK)"
	xSql = xSql & " ON  発注先発注書送信履歴.[発注元仕入先CD]           = [WTN_発注伝票一覧].[発注元仕入先CD]"
	xSql = xSql & " AND 発注先発注書送信履歴.[発注元仕入先買掛伝票番号] = [WTN_発注伝票一覧].[発注元仕入先買掛伝票番号]"
	xSql = xSql & " AND 発注先発注書送信履歴.[伝票作成時納品日]         = [WTN_発注伝票一覧].[伝票作成時納品日]"
	xSql = xSql & " AND 発注先発注書送信履歴.[送信先企業区分]           = " & P_CON_KIGYO_KUBUN_SHIIRESAKI
	xSql = xSql & " AND 発注先発注書送信履歴.[送信先企業CD]             = [WTN_発注伝票一覧].[発注先仕入先CD]"
	xSql = xSql & " AND 発注先発注書送信履歴.[送信先店舗CD]             = [WTN_発注伝票一覧].[発注先営業所CD]"
	xSql = xSql & " AND 発注先発注書送信履歴.[送信内容区分]             = " & P_CON_SOUSHIN_INFO_KUBUN_HACCHU
	xSql = xSql & " AND 発注先発注書送信履歴.[送信先区分]               = " & P_CON_SOUSHINSAKI_KUBUN_HACCHUSAKI_SHIIRESAKI
	xSql = xSql & " AND 発注先発注書送信履歴.[直近履歴フラグ]           = 1 "
	
	xSql = xSql & " WHERE [WTN_発注伝票一覧].[SESSIONID] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	xSql = xSql & " AND [WTN_発注伝票一覧].[作成日時] = ?"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	xSql = xSql & " AND [WTN_発注伝票一覧].[発注先送信ステータス] = " & P_CON_SOUSHIN_STATUS_RE_TRANSMIT
	
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_SoushinStatus_ReTransmitClear【発注先】(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		Set xParameterList = Nothing
		Exit Function
	End If
	
	xParameterList.Clear()
	xSql = ""
	
	'--納品先送信ステータスの更新
	xSql = xSql & "UPDATE [WTN_発注伝票一覧] SET"
	xSql = xSql & " [納品先送信ステータス] = CASE WHEN [WTN_発注伝票一覧].[伝票最終更新日時] <= 納品先受注確定書送信履歴.[更新日付] "
	xSql = xSql & "                               THEN " & P_CON_SOUSHIN_STATUS_ALREADY_TRANSMITTED
	xSql = xSql & "                               ELSE " & P_CON_SOUSHIN_STATUS_CAN_TRANSMIT & " END"
	xSql = xSql & " FROM [WTN_発注伝票一覧] WITH(NOLOCK)"
	'---N_入出荷予定伝票HF_受発注情報送信履歴【納品先受注確定書送信履歴】
    xSql = xSql & " LEFT JOIN [N_入出荷予定伝票HF_受発注情報送信履歴] AS 納品先受注確定書送信履歴 WITH(NOLOCK)"
	xSql = xSql & " ON  納品先受注確定書送信履歴.[発注元仕入先CD]           = [WTN_発注伝票一覧].[発注元仕入先CD]"
	xSql = xSql & " AND 納品先受注確定書送信履歴.[発注元仕入先買掛伝票番号] = [WTN_発注伝票一覧].[発注元仕入先買掛伝票番号]"
	xSql = xSql & " AND 納品先受注確定書送信履歴.[伝票作成時納品日]         = [WTN_発注伝票一覧].[伝票作成時納品日]"
	xSql = xSql & " AND 納品先受注確定書送信履歴.[送信先企業区分]           = " & P_CON_KIGYO_KUBUN_KIGYO
	xSql = xSql & " AND 納品先受注確定書送信履歴.[送信先企業CD]             = [WTN_発注伝票一覧].[納品先企業CD]"
	xSql = xSql & " AND 納品先受注確定書送信履歴.[送信先店舗CD]             = [WTN_発注伝票一覧].[納品先店舗CD]"
	xSql = xSql & " AND 納品先受注確定書送信履歴.[送信内容区分]             = " & P_CON_SOUSHIN_INFO_KUBUN_JUCHUKAKUTEI
	xSql = xSql & " AND 納品先受注確定書送信履歴.[送信先区分]               = " & P_CON_SOUSHINSAKI_KUBUN_NOUHINSAKI
	xSql = xSql & " AND 納品先受注確定書送信履歴.[直近履歴フラグ]           = 1 "
	xSql = xSql & " WHERE [WTN_発注伝票一覧].[SESSIONID] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	xSql = xSql & " AND [WTN_発注伝票一覧].[作成日時] = ?"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	xSql = xSql & " AND [WTN_発注伝票一覧].[納品先送信ステータス] = " & P_CON_SOUSHIN_STATUS_RE_TRANSMIT
	
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_SoushinStatus_ReTransmitClear【納品先】(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		Set xParameterList = Nothing
		Exit Function
	End If
	
	xParameterList.Clear()
	xSql = ""
	
	'--中帳合送信ステータスの更新
	xSql = xSql & "UPDATE [WTN_発注伝票一覧] SET"
	xSql = xSql & " [中帳合送信ステータス] = CASE WHEN [WTN_発注伝票一覧].[伝票最終更新日時] <= 中帳合受注確定書送信履歴.[更新日付] "
	xSql = xSql & "                               THEN " & P_CON_SOUSHIN_STATUS_ALREADY_TRANSMITTED
	xSql = xSql & "                               ELSE " & P_CON_SOUSHIN_STATUS_CAN_TRANSMIT & " END"
	xSql = xSql & " FROM [WTN_発注伝票一覧] WITH(NOLOCK)"
	'---N_入出荷予定伝票HF_受発注情報送信履歴【中帳合受注確定書送信履歴】
	xSql = xSql & " LEFT JOIN [N_入出荷予定伝票HF_受発注情報送信履歴] AS 中帳合受注確定書送信履歴 WITH(NOLOCK)"
	xSql = xSql & " ON  中帳合受注確定書送信履歴.[発注元仕入先CD]           = [WTN_発注伝票一覧].[発注元仕入先CD]"
	xSql = xSql & " AND 中帳合受注確定書送信履歴.[発注元仕入先買掛伝票番号] = [WTN_発注伝票一覧].[発注元仕入先買掛伝票番号]"
	xSql = xSql & " AND 中帳合受注確定書送信履歴.[伝票作成時納品日]         = [WTN_発注伝票一覧].[伝票作成時納品日]"
	xSql = xSql & " AND 中帳合受注確定書送信履歴.[送信先企業区分]           = " & P_CON_KIGYO_KUBUN_SHIIRESAKI
	xSql = xSql & " AND 中帳合受注確定書送信履歴.[送信先企業CD]             = [WTN_発注伝票一覧].[中帳合仕入先CD]"
	xSql = xSql & " AND 中帳合受注確定書送信履歴.[送信先店舗CD]             = [WTN_発注伝票一覧].[中帳合営業所CD]"
	xSql = xSql & " AND 中帳合受注確定書送信履歴.[送信内容区分]             = " & P_CON_SOUSHIN_INFO_KUBUN_JUCHUKAKUTEI
	xSql = xSql & " AND 中帳合受注確定書送信履歴.[送信先区分]               = " & P_CON_SOUSHINSAKI_KUBUN_NAKACHOAI
	xSql = xSql & " AND 中帳合受注確定書送信履歴.[直近履歴フラグ]           = 1 "
	xSql = xSql & " WHERE [WTN_発注伝票一覧].[SESSIONID] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	xSql = xSql & " AND [WTN_発注伝票一覧].[作成日時] = ?"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	xSql = xSql & " AND [WTN_発注伝票一覧].[中帳合送信ステータス] = " & P_CON_SOUSHIN_STATUS_RE_TRANSMIT
	
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_SoushinStatus_ReTransmitClear【中帳合】(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afUpdateWork_SoushinStatus_ReTransmitClear = True

End Function

'******
'*----- 明細表示用関数
'******

Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 検索ボタン押下時の明細表示に使用
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
	Dim xlngRecordFrom				'検索行番号開始
	Dim xlngRecordTo				'検索行番号開始
	Dim xSql
	Dim xParameterList
	Dim xTemp
	Dim xTempCnt
	Dim xTempTbl()
	Dim xIdx
	
	afGetWorkDataList = False
	
	xlngRecordFrom = apintDisplayCount * (apintCurrentPage - 1) + 1
	xlngRecordTo   = apintDisplayCount * apintCurrentPage
	
	Set xParameterList = New ParameterList
	'SQL文(件数取得)
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " COUNT(*) AS 件数"
	xSql = xSql & " FROM [WTN_発注伝票一覧] WITH(NOLOCK)"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [行番号] > 0"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	
	Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp, "afGetWorkDataList(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG, SQL_DATA_NONE
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
		aplngDataCount = CLng(xTemp)
	End Select
	xParameterList.Clear()
	
	'SQL文(表示用リスト取得)
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [行番号]"					                '0
	xSql = xSql & ",[発注元仕入先買掛伝票番号]"	                '1
	xSql = xSql & ",[伝票作成時納品日]"	                        '2
	xSql = xSql & ",[発注元受信伝票番号]"	                    '3
	'--*納品先情報
	xSql = xSql & ",[納品先表示名称]"			                '4
	xSql = xSql & ",[納品先送信方法区分]"			            '5
	xSql = xSql & ",(CASE WHEN [納品先送信方法区分] = 1"
	xSql = xSql & " THEN [納品先FAX番号]"
	xSql = xSql & " WHEN [納品先送信方法区分] = 2"
	xSql = xSql & " THEN [納品先メールアドレス]"
	xSql = xSql & " ELSE ''"
	xSql = xSql & " END) AS 納品先受注確定書送信先 "            '6
	xSql = xSql & ",[納品先送信ステータス]"			            '7
	xSql = xSql & ",[納品先最終送信日時]"                       '8
	'--*中帳合情報
	xSql = xSql & ",(CASE WHEN IsNull([中帳合仕入先CD],0) = 0"
	xSql = xSql & " THEN 0"
	xSql = xSql & " ELSE 1"
	xSql = xSql & " END) AS 中帳合存在フラグ"                   '9
	xSql = xSql & ",[中帳合表示名称]"			                '10
	xSql = xSql & ",[中帳合送信方法区分]"                       '11
	xSql = xSql & ",(CASE WHEN [中帳合送信方法区分] = 1"
	xSql = xSql & " THEN [中帳合FAX番号]"
	xSql = xSql & " WHEN [中帳合送信方法区分] = 2"
	xSql = xSql & " THEN [中帳合メールアドレス]"
	xSql = xSql & " ELSE ''"
	xSql = xSql & " END) AS 中帳合受注確定書送信先"             '12
	xSql = xSql & ",(CASE WHEN [納品先送信方法区分] <> " & P_CON_SOUSHIN_METHOD_KUBUN_NOT_REQUIRED
	xSql = xSql & " THEN " & P_CON_SOUSHIN_STATUS_NOT_REQUIRE_TRANSMIT
	xSql = xSql & " ELSE [中帳合送信ステータス]"
	xSql = xSql & " END) AS 中帳合送信ステータス"               '13
	xSql = xSql & " ,[中帳合最終送信日時]"                      '14
	'--*発注先情報
	xSql = xSql & ",[発注先表示名称]"			                '15
	xSql = xSql & ",[発注先送信方法区分]"			            '16
	xSql = xSql & ",(CASE WHEN [発注先送信方法区分] = 1"
	xSql = xSql & " THEN [発注先FAX番号]"
	xSql = xSql & " WHEN [発注先送信方法区分] = 2"
	xSql = xSql & " THEN [発注先メールアドレス]"
	xSql = xSql & " ELSE ''"
	xSql = xSql & " END) AS 発注先発注書送信先"                 '17
	xSql = xSql & ",[発注先送信ステータス]"				        '18
	xSql = xSql & ",[発注先最終送信日時]"			            '19
	'--*伝票情報
	xSql = xSql & ",[伝票最終更新日時]"			                '20
	xSql = xSql & ",[発注日]"			                        '21
	xSql = xSql & ",[納品日]"			                        '22
	xSql = xSql & ",[伝票区分]"			                        '23
	xSql = xSql & ",[明細行数]"			                        '24
	Select Case apintDisplayOrder
	Case P_CON_DISPLAY_ORDER_HACCHUSAKI
	    xSql = xSql & " ,RIGHT('00000000' + CONVERT(VARCHAR,[発注先仕入先CD]), 8)"
        xSql = xSql & "+ RIGHT('000' + CONVERT(VARCHAR,[発注先営業所CD]), 3) AS ヘッダー項目CD" '25
	Case P_CON_DISPLAY_ORDER_NOUHINSAKI
	    xSql = xSql & " ,RIGHT('00000000' + CONVERT(VARCHAR,[納品先企業CD]), 8)"
        xSql = xSql & "+ RIGHT('0000' + CONVERT(VARCHAR,[納品先店舗CD]), 4) AS ヘッダー項目CD"  '25
	Case Else
	    xSql = xSql & ",0 AS ヘッダー項目CD"                    '25
	End Select
	xSql = xSql & " FROM [WTN_発注伝票一覧] WITH(NOLOCK)"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [行番号] BETWEEN ? AND ?"
	xSql = xSql & " ORDER BY [行番号]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	Call xParameterList.AddNumeric(xlngRecordFrom, 6, 0)	'行番号, numeric(6, 0)
	Call xParameterList.AddNumeric(xlngRecordTo, 6, 0)		'行番号, numeric(6, 0)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "afGetWorkDataList(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		Erase aparrRecordTbl
		apintDefault_ErrCd = P_CON_ERROR_CODE_MEISAI_DATA_NONE
	Case Else
		'SQL_SUCCESS
	End Select
	Set xParameterList = Nothing
	
	afGetWorkDataList = True
	
End Function

Function afGetWorkDataList_JuchuAllTransmit()
'************************************************************************
'*  関数名      : Function afGetWorkDataList_JuchuAllTransmit
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 受注確定書一括送信ボタン押下時の明細表示に使用
'*  更新履歴    : Rev14.7.22　受注確定書一括送信機能追加 by 森川
'************************************************************************
	Dim xlngRecordFrom				'検索行番号開始
	Dim xlngRecordTo				'検索行番号開始
	Dim xSql
	Dim xParameterList
	Dim xTemp
	Dim xTempCnt
	Dim xTempTbl()
	Dim xIdx
	
	afGetWorkDataList_JuchuAllTransmit = False
	
	xlngRecordFrom = apintDisplayCount * (apintCurrentPage - 1) + 1
	xlngRecordTo   = apintDisplayCount * apintCurrentPage
	
	Set xParameterList = New ParameterList
	'SQL文(件数取得)
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " COUNT(*) AS 件数"
	xSql = xSql & " FROM [WTN_発注伝票一覧_受注一括送信] WITH(NOLOCK)"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [行番号] > 0"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	
	Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp, "afGetWorkDataList_JuchuAllTransmit(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG, SQL_DATA_NONE
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
		aplngDataCount = CLng(xTemp)
	End Select
	xParameterList.Clear()
	
	'SQL文(表示用リスト取得)
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [WTN_発注伝票一覧_受注一括送信].[行番号]"	                    '0
	'--*納品先情報
	xSql = xSql & ",[WTN_発注伝票一覧].[納品先表示名称]"			                '1
	xSql = xSql & ",[WTN_発注伝票一覧].[納品先送信方法区分]"			            '2
	xSql = xSql & ",(CASE WHEN [WTN_発注伝票一覧].[納品先送信方法区分] = 1"
	xSql = xSql & " THEN [WTN_発注伝票一覧].[納品先FAX番号]"
	xSql = xSql & " WHEN [WTN_発注伝票一覧].[納品先送信方法区分] = 2"
	xSql = xSql & " THEN [WTN_発注伝票一覧].[納品先メールアドレス]"
	xSql = xSql & " ELSE ''"
	xSql = xSql & " END) AS 納品先受注確定書送信先 "                                '3
	xSql = xSql & ",[WTN_発注伝票一覧].[納品先送信ステータス]"			            '4
	xSql = xSql & ",[WTN_発注伝票一覧].[納品先最終送信日時]"                        '5
	'--*中帳合情報
	xSql = xSql & ",(CASE WHEN IsNull([WTN_発注伝票一覧].[中帳合仕入先CD],0) = 0"
	xSql = xSql & " THEN 0"
	xSql = xSql & " ELSE 1"
	xSql = xSql & " END) AS 中帳合存在フラグ"                                       '6
	xSql = xSql & ",[WTN_発注伝票一覧].[中帳合表示名称]"			                '7
	xSql = xSql & ",[WTN_発注伝票一覧].[中帳合送信方法区分]"                        '8
	xSql = xSql & ",(CASE WHEN [WTN_発注伝票一覧].[中帳合送信方法区分] = 1"
	xSql = xSql & " THEN [WTN_発注伝票一覧].[中帳合FAX番号]"
	xSql = xSql & " WHEN [WTN_発注伝票一覧].[中帳合送信方法区分] = 2"
	xSql = xSql & " THEN [WTN_発注伝票一覧].[中帳合メールアドレス]"
	xSql = xSql & " ELSE ''"
	xSql = xSql & " END) AS 中帳合受注確定書送信先"                                 '9
	xSql = xSql & ",(CASE WHEN [WTN_発注伝票一覧].[納品先送信方法区分] <> " & P_CON_SOUSHIN_METHOD_KUBUN_NOT_REQUIRED
	xSql = xSql & " THEN " & P_CON_SOUSHIN_STATUS_NOT_REQUIRE_TRANSMIT
	xSql = xSql & " ELSE [WTN_発注伝票一覧].[中帳合送信ステータス]"
	xSql = xSql & " END) AS 中帳合送信ステータス"                                   '10
	xSql = xSql & " ,[WTN_発注伝票一覧].[中帳合最終送信日時]"                       '11
	'--*発注先情報
	xSql = xSql & ",[WTN_発注伝票一覧].[発注先表示名称]"			                '12
	
	xSql = xSql & ",[WTN_発注伝票一覧].[発注日]"			                        '13
	xSql = xSql & ",[WTN_発注伝票一覧].[納品日]"			                        '14
	xSql = xSql & ",[WTN_発注伝票一覧].[発注元受信伝票番号]"	                    '15
	
	xSql = xSql & ",[WTN_発注伝票一覧].[発注元仕入先買掛伝票番号]"	                '16
	xSql = xSql & ",[WTN_発注伝票一覧].[伝票作成時納品日]"	                        '17
	xSql = xSql & ",[WTN_発注伝票一覧_受注一括送信].[送信ステータス]"               '18
	xSql = xSql & ",[WTN_発注伝票一覧].[伝票最終更新日時]"			                '19
	xSql = xSql & ",(SELECT COUNT(*) FROM [WTN_発注伝票一覧] WITH(NOLOCK)"			            
	xSql = xSql & "  WHERE [WTN_発注伝票一覧].[SESSIONID] = ?"
	xSql = xSql & "  AND [WTN_発注伝票一覧].[作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	xSql = xSql & "  AND [WTN_発注伝票一覧_受注一括送信].[行番号] = [WTN_発注伝票一覧].[行番号]"
	xSql = xSql & " ) AS 明細行数"                                                  '20
	
	xSql = xSql & " FROM [WTN_発注伝票一覧_受注一括送信] WITH(NOLOCK)"
	xSql = xSql & " LEFT JOIN [WTN_発注伝票一覧] WITH (NOLOCK)  "
    xSql = xSql & " ON [WTN_発注伝票一覧].[SESSIONID] = [WTN_発注伝票一覧_受注一括送信].[SESSIONID]"
    xSql = xSql & " AND [WTN_発注伝票一覧].[作成日時] = [WTN_発注伝票一覧_受注一括送信].[作成日時]"
    xSql = xSql & " AND [WTN_発注伝票一覧].[行番号] = [WTN_発注伝票一覧_受注一括送信].[行番号]"
	xSql = xSql & " WHERE [WTN_発注伝票一覧_受注一括送信].[SESSIONID] = ?"
	xSql = xSql & " AND [WTN_発注伝票一覧_受注一括送信].[作成日時] = ?"
	xSql = xSql & " AND [WTN_発注伝票一覧_受注一括送信].[行番号] BETWEEN ? AND ?"
	xSql = xSql & " ORDER BY [WTN_発注伝票一覧].[行番号]"
	xSql = xSql & " ,[WTN_発注伝票一覧].[発注元受信伝票番号]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	Call xParameterList.AddNumeric(xlngRecordFrom, 6, 0)	'行番号, numeric(6, 0)
	Call xParameterList.AddNumeric(xlngRecordTo, 6, 0)		'行番号, numeric(6, 0)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "afGetWorkDataList_JuchuAllTransmit(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		Erase aparrRecordTbl
		apintDefault_ErrCd = P_CON_ERROR_CODE_MEISAI_DATA_NONE
	Case Else
		'SQL_SUCCESS
	End Select
	Set xParameterList = Nothing
	
	afGetWorkDataList_JuchuAllTransmit = True
	
End Function

%>
