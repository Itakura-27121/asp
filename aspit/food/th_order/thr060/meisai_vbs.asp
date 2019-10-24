<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	'セレクトボックス要素用配列
	Dim aparrMeisai_HaisoPattern()		'配送ﾊﾟﾀｰﾝ配列
	Dim apintMeisai_HaisoPatternCnt	    '配送ﾊﾟﾀｰﾝ配列件数
	

Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Sub asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴　  : Rev 13.9.18 新規作成 by 森川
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
	apintDefaultDay		 = cfTryCInt(Trim(CStr(Request("rdoDay"))), cfNullToDefault(Trim(CStr(Request.Cookies("DefaultDay"))), 0))
	apintDefaultKaiPage  = cfTryCInt(Trim(CStr(Request("rdoKaiPage"))), cfNullToDefault(Trim(CStr(Request.Cookies("DefaultKaiPage"))), 0))
	
	'--------------------------------------------------
	'セレクトボックス・検索レイヤー用
	'--------------------------------------------------
	'決算日＆月度ﾌﾗｸﾞを取得
	If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg)) Then
		Exit Sub
	End If
	
	'月度開始日を取得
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
		Call csOutputLogDebug("asInitialize_Meisai(meisai_vbs.asp)", "科目リストなし", apblnConst_DebugMode)
		apintDefault_ErrCd = P_CON_ERR_CODE_KAMOKU_NONE
		Exit Sub
	End If
	
	'配送パターンリストのデータ取得
	If Not afSelectHaisouPatternD_Param(apintMeisai_HaisoPatternCnt,aparrMeisai_HaisoPattern) Then
		apintDefault_ErrCd = P_CON_ERR_CODE_ERROR_ELSE
		Exit Sub
	End If
	
End Sub

Function afSelectHaisouPatternD_Param(ByRef rintTblCnt,Byref rarrTbl)
'************************************************************************
'*  関数名      : Function afSelectHaisouPatternD_Param
'*  機能概要    : 配送パターンリストのデータ取得
'*  引数        : rintTblCnt　  : 配列件数(OUT)
'*              : rarrTbl       : 取得データ格納配列(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.9.18 新規作成 by森川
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
