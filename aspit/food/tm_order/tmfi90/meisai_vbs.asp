<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"

	'■変数宣言
	'振替リスト用配列
	Dim aparrMeisai_HurikaeList()		'振替リスト配列
	Dim apintMeisai_HurikaeListCnt	'振替リスト配列件数
	
Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.8.6 新規作成 by 原田
'*              : Rev 13.10.1  科目リストの存在チェック関数を新しいものに変更  by 原田
'*              : Rev 15.4.2   部門セレクトボックスに在庫ｺﾝﾄﾛｰﾙの棚卸実施区分値を考慮 by 佐藤
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	Dim xDate		'システム日付
	Dim xShime		'決算日
	Dim xFlg		'月度ﾌﾗｸﾞ
	Dim xMonth		'当年当月度
	Dim xEndDay		'月度終了日
	
    
    'システム日付取得
	xDate = cfSetDatetime
	
	'--------------------------------------------------
	'セレクトボックス・検索レイヤー用
	'--------------------------------------------------
	'決算日＆月度ﾌﾗｸﾞを取得
	If Not(afGetKessanDayGatsudoFlg(xShime, xFlg)) Then
		apintDefault_ErrCd = P_CON_NO_EXIST_KIGYO
		Exit Sub
	End If
	
	'月度開始日を取得
	Call csGetGetudo(cfSetDatetime, xShime, xFlg, xMonth)
	Call csGetGetudoDate(xMonth, xShime, xFlg, apstrStartDay, xEndDay)
	
	'在庫コントロールマスタから棚卸実施区分を取得
	If Not(afGetTanaoroshiKbn()) Then
		apintDefault_ErrCd = G_CON_RESULT_CODE_NG
		Exit Sub
	End If	
	
	
	'表示店舗一覧をワークに登録
	If Not cfCheckSelectBoxMaster_Param(P_CON_FCKBN, aplngLogonKigyoCd, apstrLogonUserId, apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_NO_EXIST_TENPO
		Exit Sub
	End If
	
	'店舗リストの存在チェック
	If Not cfIsExistTenpoList_Param(P_CON_FCKBN, aplngLogonKigyoCd, apstrLogonUserId, P_CON_TENPOKBN, apstrStartDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = P_CON_NO_EXIST_TENPO
		Exit Sub
	End If
	
	
	'科目リストの存在チェック
	If Not cfIsExistKamokuList_Param(P_CON_FCKBN, aplngLogonKigyoCd, apstrLogonUserId, P_CON_TENPOKBN, apstrStartDay, _
									 G_CON_KAMOKU_SELECT_SUMMARY_KUBUN_ALL, _
									 G_CON_KAMOKU_SELECT_COST_KUBUN_ALL, _
									 "", _
									 apblnConst_DebugMode) Then
		Call csOutputLogDebug("asInitialize_Sample(meisai_vbs.asp)", "科目リストなし", apblnConst_DebugMode)
	End If

	'--------------------------------------------------
	' 明細表示用データを取得
	'--------------------------------------------------
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [M_振替目的].[振替目的CD],"
	xSql = xSql & " [M_振替目的].[振替目的],"
	xSql = xSql & " [M_振替目的].[振替先科目制御],"
	xSql = xSql & " [M_科目].[科目名称],"
	xSql = xSql & " [M_振替目的].[振替先店舗部門制御],"
	xSql = xSql & " [M_店舗].[店舗名称],"

	
    xSql = xSql & " CASE WHEN [M_振替目的].[振替先部門CD] = 0 THEN "
 	If (Cint(apintTanaoroshiKbn) = P_CON_TANAOROSHI_BUMON) Then
	'部門単位
        xSql = xSql & "           '' "
	Else
	'店舗単位
        xSql = xSql & "           '未設定' "
	End If   
    
    xSql = xSql & "      ELSE [M_部門].[部門名称] "
    xSql = xSql & "      END, "
	
	xSql = xSql & " [M_振替目的].[振替目的使用制御]"
	xSql = xSql & " FROM [M_振替目的]"
	xSql = xSql & " LEFT JOIN	[M_店舗]"
	xSql = xSql & " ON 			[M_振替目的].[企業CD] = [M_店舗].[企業CD]"
	xSql = xSql & " AND 		[M_振替目的].[振替先店舗CD] = [M_店舗].[店舗CD]"
	xSql = xSql & " LEFT JOIN	[M_部門]"
	xSql = xSql & " ON			[M_振替目的].[企業CD] = [M_部門].[企業CD]"
	xSql = xSql & " AND 		[M_振替目的].[振替先店舗CD] = [M_部門].[店舗CD]"
	xSql = xSql & " AND 		[M_振替目的].[振替先部門CD] = [M_部門].[部門CD]"
	xSql = xSql & " LEFT JOIN	[M_科目]"
	xSql = xSql & " ON 			[M_振替目的].[企業CD] = [M_科目].[企業CD]"
	xSql = xSql & " AND 		[M_振替目的].[振替先科目CD] = [M_科目].[科目CD]"
	xSql = xSql & " WHERE [M_振替目的].[企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	xSql = xSql & " ORDER BY [M_振替目的].[振替目的CD]"
	
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apintMeisai_HurikaeListCnt, aparrMeisai_HurikaeList, "asInitialize_Meisai(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = P_CON_NG_ERROR
		Set xParameterList = Nothing
		Exit Sub
	Case SQL_DATA_NONE
		Call csOutputSqlLogError_Param("asInitialize_Meisai(meisai_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
		apintDefault_ErrCd = P_CON_NO_EXIST_HURIKAE
		Set xParameterList = Nothing
		Exit Sub
	Case Else
		'SQL_SUCCESS
	End Select
	
	Set xParameterList = Nothing
	
End Sub

%>