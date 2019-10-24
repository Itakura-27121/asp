<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	


	'■変数宣言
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
	Dim apintChokuKuraKubun             '直倉区分
	Dim apintDownLoadFlg                'ダウンロード
	Dim apstrDenpyoNumberFrom		    '伝票番号(From)
	Dim apstrDenpyoNumberTo		        '伝票番号(To)
	Dim apstrDenpyoNumber			    '伝票番号(複数)
	Dim apintDenpyoNumberMethod	        '伝票番号(指定条件)
	Dim apintDisplayCount			    '表示件数
	Dim apintDisplayOrder               '表示順
	
	Dim apintDenpyoDivideKubun          '伝票分割区分
	
	'---明細表示時に使用
	Dim apstrWorkCreateDate			    'ワーク作成日時
	Dim apintCurrentPage			    '現在ページ
	
	

Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Sub asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev14.5.14　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
	
	'--------------------------------------------------
	'   変数初期化処理
	'--------------------------------------------------
	aplngHacchumotoShiiresakiCd = 0
	aplngKigyoCd				= 0
	aplngTenpoCd                = 0
	apintShiteiDateKubun        = P_CON_SHITEI_DATE_HACCHU
	apintDateRangeKubun         = P_CON_DATE_RANGE_KUBUN_RANGE
	apdateShiteiDateFrom    	= cfIIf(Hour(Now) < 4, cfFormatDateYMD(DateAdd("d", -1, Now)), cfFormatDateYMD(Now))    '4時より前は前日とする
	apdateShiteiDateTo    	    = cfIIf(Hour(Now) < 4, cfFormatDateYMD(DateAdd("d", -1, Now)), cfFormatDateYMD(Now))    '4時より前は前日とする
	apstrShiiresakiCodeFrom		= ""
	apstrShiiresakiCodeTo		= ""
	apstrShiiresakiCode			= ""
	apintShiiresakiCodeMethod   = G_CON_SHITEI_METHOD_VALUE
	apstrShiiresakiName         = ""
	apintChokuKuraKubun         = P_CON_CHOKU_KURA_KUBUN_ALL
	apintDownLoadFlg            = P_CON_DOWNLOAD_OFF
	apstrDenpyoNumberFrom		= ""
	apstrDenpyoNumberTo		    = ""
	apstrDenpyoNumber			= ""
	apintDenpyoNumberMethod	    = G_CON_SHITEI_METHOD_VALUE
	apintDisplayCount			= P_CON_MAX_COUNT_DEFAULT
	apintDisplayOrder           = P_CON_DISPLAY_ORDER_DENPYONUMBER
	
	
	'--------------------------------------------------
	'   セレクトボックス・検索レイヤー用
	'--------------------------------------------------
	'企業リストの存在チェック
	If Not cfIsExistShiiresakiHacchuKigyoList_TN(aplngLogonShiiresakiCd, apintLogonEigyoshoCd, apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_ERROR_CODE_KIGYO_NONE
		Exit sub
	End If
	
	'仕入先関連付けの存在チェック
	If Not afIsExist_ShiiresakiKanren() Then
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

	'--------------------------------------------------------
	' 伝票分割区分の取得
	'--------------------------------------------------------
	If Not afGetDenpyoDivideKubun() Then
	    Exit Sub
	End If
	
	
End Sub

Function afIsExist_ShiiresakiKanren()
'************************************************************************
'*  関数名      : Function afIsExist_ShiiresakiKanren
'*  機能概要    : M_仕入先発注_仕入先関連の存在チェック
'*  引数        : 
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev14.5.14　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
	Dim xSql
	Dim xParameterList
		
	
	afIsExist_ShiiresakiKanren = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " *"
	xSql = xSql & " FROM [M_仕入先発注_仕入先関連] WITH(NOLOCK)"
	xSql = xSql & " WHERE [発注元仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
	
	Select Case cfIsExistData_Param(xSql, xParameterList, "afIsExist_ShiiresakiKanren(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
	Case SQL_DATA_NONE
		apintDefault_ErrCd = P_CON_ERROR_CODE_SHIIRESAKI_KANREN_NONE
	Case Else
		'SQL_SUCCESS
		afIsExist_ShiiresakiKanren = True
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
'*  更新履歴    : Rev14.5.14　No.12_012 国分(受発注) 新規作成 by 森川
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
	Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)		'営業所CD:AddNumeric(3,0)
	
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
'*  更新履歴    : Rev14.5.14　No.12_012 国分(受発注) 新規作成 by 森川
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

Function afGetDenpyoDivideKubun()
'************************************************************************
'*  関数名      : Function afGetDenpyoDivideKubun
'*  機能概要    : 伝票分割区分を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev14.5.14　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
    Dim xSql
	Dim xParameterList
	Dim xTemp
	
	
	afGetDenpyoDivideKubun = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [伝票分割区分]"
	xSql = xSql & " FROM [M_仕入先発注_買掛伝票番号管理]"
	xSql = xSql & " WHERE [仕入先CD] = ?"

	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		        'ﾛｸﾞｵﾝ仕入先CD, numeric(8, 0)
	
	Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp, "afGetDenpyoDivideKubun(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = P_CON_ERROR_CODE_ERROR_ELSE
	Case SQL_DATA_NONE
	    apintDefault_ErrCd = P_CON_ERROR_CODE_DENPYOKANRI_NONE
	Case Else
	    If IsNull(xTemp) Then
	        apintDefault_ErrCd = P_CON_ERROR_CODE_DENPYOKANRI_NONE
	    Else    
		    apintDenpyoDivideKubun = CInt(xTemp)
		End If
		afGetDenpyoDivideKubun = True    
	End Select
	
	Set xParameterList = Nothing

End Function

%>
