<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	'セレクトボックス要素用配列
	Dim aparrMeisai_HaisoPattern()		'配送パターン配列
	Dim apintMeisai_HaisoPatternCnt	'配送パターン配列件数

Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.8.27 新規作成 by森川
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	
	
	'--------------------------------------------------
	'前画面からの引継値を取得
	'--------------------------------------------------
	'検索条件・クッキー値取得
	apintDefaultOutput   = cfTryCInt(Trim(CStr(Request("rdoOutput"))), cfNullToDefault(Trim(CStr(Request.Cookies("DefaultOutput"))), 0))
	apintDefaultTanni   = cfTryCInt(Trim(CStr(Request("rdoTanni"))), cfNullToDefault(Trim(CStr(Request.Cookies("DefaultTanni"))), 0))
	apintDefaultDay		 = cfTryCInt(Trim(CStr(Request("rdoDay"))), cfNullToDefault(Trim(CStr(Request.Cookies("DefaultDay"))), 0))
	apintDefaultSort     = cfTryCInt(Trim(CStr(Request("rdoSort"))), cfNullToDefault(Trim(CStr(Request.Cookies("DefaultSort"))), 0))
	
	'--------------------------------------------------
	'本部ないし配送センターかのチェック
	'--------------------------------------------------
	If Not afChkCenter then
	    apintDefault_ErrCd = P_CON_ERR_CODE_NOT_HAISOU
	    Exit Sub
	End If
	
	'--------------------------------------------------
	'セレクトボックス・検索レイヤー用
	'--------------------------------------------------
	'決算日＆月度ﾌﾗｸﾞを取得
	If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg)) Then
		Exit Sub
	End If
	
	'月度開始日（基点日）を取得
	Call csGetGetudo(cfSetDatetime, apintKessanDay, apintGatsudoFlg, apstrGatsudo)
	Call csGetGetudoDate(apstrGatsudo, apintKessanDay, apintGatsudoFlg, apstrKitenDay, apstrEndDay)
	
	'表示店舗一覧のマスタテーブルをチェック
	If Not cfCheckSelectBoxMaster_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_ERR_CODE_TENPO_NONE
		Exit Sub
	End If
	
	'地区リストの存在チェック
	If Not cfIsExistChikuList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_ERR_CODE_CHIKU_NONE
		Exit Sub
	End If
	
	'店舗リストの存在チェック
	If Not cfIsExistTenpoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_ERR_CODE_TENPO_NONE
		Exit Sub
	End If
	
	'配送部門リストの存在チェック
	If Not cfIsExistTenpoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_HAISOU, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_ERR_CODE_HAISOUBUMON_NONE
		Exit Sub
	End If
	
	'科目リストの存在チェック	
	If Not cfIsExistKamokuList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, _
									 G_CON_KAMOKU_SELECT_SUMMARY_KUBUN_NOT_SUM, G_CON_KAMOKU_SELECT_COST_KUBUN_ALL, G_CON_KAMOKU_SELECT_DISPLAY_GYOMU_KUBUN_ALL_GYOMU, apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_ERR_CODE_KAMOKU_NONE
		Exit Sub
	End If
	
	'配送パターンリストのデータ取得
	If Not afSelectHaisouPatternD_Param(apintMeisai_HaisoPatternCnt,aparrMeisai_HaisoPattern) Then
		apintDefault_ErrCd = P_CON_ERR_CODE_ERROR_ELSE
		Exit Sub
	End If
	

	
End Sub

function afChkCenter()
'************************************************************************
'*  関数名　　: function afChkCenter() 
'*  機能概要　: 本部ないし配送センターかのチェック
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : Rev 13.8.27 新規作成 by森川
'************************************************************************
Dim xSql
Dim xParameterList
Dim xintTblCnt
Dim xarrTbl()
    
    afChkCenter = False
    
    Set xParameterList = New ParameterList
    'M_店舗からデータ取得：本部か配送部門
	xSql = " SELECT 店舗CD,店舗名称"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & " WHERE 企業CD= ? "
	    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)     
	xSql = xSql & "   AND 店舗CD= ? " 
	    Call xParameterList.AddNumeric(apintLogonTenpoCd, 4, 0)			'店舗CD:Numeric(4, 0)
	xSql = xSql & "   AND 店舗区分 IN(1,2)"
	xSql = xSql & " ORDER BY 店舗CD"
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xintTblCnt, xarrTbl, "afChkCenter(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	Case SQL_DATA_NONE	
	Case Else
		'SQL_SUCCESS
		afChkCenter = True
	End Select
	
	Set xParameterList = Nothing

    
End Function    


Function afSelectHaisouPatternD_Param(rintTblCnt,rarrTbl)
'************************************************************************
'*  関数名      : Function afSelectHaisouPatternD_Param
'*  機能概要    : 配送パターンリストのデータ取得
'*  引数        : rintTblCnt　  : 配列件数(OUT)
'*              : rarrTbl       : 取得データ格納配列(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.8.27 新規作成 by森川
'************************************************************************
	Dim xSql
	Dim xParameterList

	
	afSelectHaisouPatternD_Param = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [M_配送ﾊﾟﾀｰﾝ].[配送ﾊﾟﾀｰﾝCD] "
	xSql = xSql & " ,[M_配送ﾊﾟﾀｰﾝ].[配送ﾊﾟﾀｰﾝ名称] "
	xSql = xSql & " FROM [M_配送ﾊﾟﾀｰﾝ]"
	xSql = xSql & " WHERE [M_配送ﾊﾟﾀｰﾝ].[企業CD] = ?"
	    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	xSql = xSql & " UNION "
	xSql = xSql & " SELECT "
	xSql = xSql & " 0 AS 配送ﾊﾟﾀｰﾝCD "
	xSql = xSql & ",'基本配送' AS 配送ﾊﾟﾀｰﾝ名称 "
	
	xSql = xSql & " ORDER BY 配送ﾊﾟﾀｰﾝCD"
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, rintTblCnt, rarrTbl, "afSelectHaisouPatternD_Param(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	Case SQL_DATA_NONE
		afSelectHaisouPatternD_Param = True	
	Case Else
		'SQL_SUCCESS
		afSelectHaisouPatternD_Param = True
	End Select
	Set xParameterList = Nothing
	
End Function

%>