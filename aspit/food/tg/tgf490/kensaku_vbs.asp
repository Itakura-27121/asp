<!-- kensaku_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_vbs.asp
'*  機能概要    : 検索画面のVBScript
'*  備考        : 
'*  更新履歴    : Rev 15.2.25 新規作成 by 藤本
'************************************************************************

Sub asInitialize_Kensaku()
'************************************************************************
'*  関数名      : Function asInitialize_Kensaku()
'*  機能概要    : 検索画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.2.25 新規作成 by 藤本
'************************************************************************
    
    '--------------------------------------------------
    '変数初期化処理
    '--------------------------------------------------
	aplngZaikoShimeErrorCnt = 0
	apblnShimebiIsToday = False
	apintShoriMode = apRequestDataMap.GetInt("hidShoriMode",0)
	apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    '--------------------------------------------------
    'セレクトボックス・検索レイヤー用
    '--------------------------------------------------
    '決算日＆月度ﾌﾗｸﾞを取得
    If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg)) Then
        apintErrorCode = 101
        Exit Sub
    End If
    
    '月度開始日を取得
    Call csGetGetudo(cfSetDatetime, apintKessanDay, apintGatsudoFlg, apstrGatsudo)
    Call csGetGetudoDate(apstrGatsudo, apintKessanDay, apintGatsudoFlg, apstrKitenDay, apstrEndDay)
    
    '表示店舗一覧のマスタテーブルをチェック
    If Not cfCheckSelectBoxMaster_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apblnConst_DebugMode) Then
        apintErrorCode = 102
        Exit Sub
    End If
    
    '企業リストの存在チェック
    If Not cfIsExistKigyoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
        apintErrorCode = 101
        Exit sub
    End If
    '店舗リストの存在チェック
    If Not cfIsExistTenpoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
        apintErrorCode = 102
        Exit Sub
    End If
    
    'G_在庫締管理F(前回実行結果の詳細)のデータ取得
    apintKyouseiSyuryoFlg = 0
    If Not afGetZaikoShimeKanriF() Then
		apintErrorCode = 99
		Exit Sub
	End If

	If( aplngZaikoShimeKanriCnt > 0 )Then
		If( CDbl(aparrZaikoShimeKanriTbl(P_CON_COL_ZAIKO_CONTROL_SHORI_STATUS,0)) <> P_CON_SHIME_STATUS_PROCESSING )Then
			'M_在庫ｺﾝﾄﾛｰﾙ(在庫締年月)のデータ取得
			If Not afGetZaikoControlM() Then
				apintErrorCode = 103
				Exit Sub
			End If
		Else
			apstrZaikoShimeDate = apstrZaikoShimeDate_Zenkai
		End If
	Else
		'M_在庫ｺﾝﾄﾛｰﾙ(在庫締年月)のデータ取得
		If Not afGetZaikoControlM() Then
			apintErrorCode = 103
			Exit Sub
		End If
		apstrZaikoShimeDate_Zenkai = apstrZaikoShimeDate
	End If

	'1件以上ある前回実行結果で、ステータスがエラーだった場合、エラー詳細のデータを取得
	If( aplngZaikoShimeKanriCnt > 0 )Then
		If( CDbl(aparrZaikoShimeKanriTbl(P_CON_COL_ZAIKO_CONTROL_SHORI_STATUS,0)) = P_CON_SHIME_STATUS_FAILUED )Then
			If Not afGetZaikoShimeErrorDetail() Then
				apintErrorCode = 99
				Exit Sub
			End If
		End If
	End If
	
	'WG_単価洗替店舗のデータ取得(単価再計算のときのみ)
	If apintShoriMode = P_CON_SHORI_MODE_TANKA_ARAIGAE Then
	    If Not afGetTankaAraigaeTenpo() Then
			apintResultCode = G_CON_RESULT_CODE_NG
			Exit Sub
		End If
	End If
    
    '在庫締の月度終了日を取得
    Call csGetGetudoDate(apstrZaikoShimeDate, apintKessanDay, apintGatsudoFlg, apstrZaikoShimeKitenDay, apstrZaikoShimeEndDay)
    
    '(在庫締処理のみ)未来日チェック(在庫締の月度終了日≧システム日付の場合、"在庫締不可")
    '（ここで、本日が締め日当日かどうかのﾌﾗｸﾞ判断も行う）
    If apintShoriMode = P_CON_SHORI_MODE_ZAIKOSHIME Then
	    If( apstrZaikoShimeEndDay > Format(Now(),"yyyy/mm/dd") )Then
	    	apintResultCode = P_CON_SHIME_NOT_EXECUTE
	    	Exit Sub
	    ElseIf( apstrZaikoShimeEndDay = Format(Now(),"yyyy/mm/dd") )Then
	    	apblnShimebiIsToday = True
	    End If
	End If
    
	'在庫締め処理と単価再計算処理の相互処理中チェック
	' (       在庫締処理中：単価再計算え不可
	'   単価再計算処理中：在庫締め不可      )
    If Not afChkProcess_ZaikoShime_TankaAraigae() Then
    	apintResultCode = G_CON_RESULT_CODE_UPDATED_OTHER
    	Exit Sub
	End If
    
End Sub

Function afGetKessanDayGatsudoFlg(ByRef rintKessanDay, ByRef rintGatsudoFlg)
'************************************************************************
'*  関数名      : Function afGetKessanDayGatsudoFlg
'*  機能概要    : 決算日と月度ﾌﾗｸﾞを取得
'*  引数        : ByRef rintKessanDay  : 決算日(OUT)
'*              : ByRef rintGatsudoFlg : 月度ﾌﾗｸﾞ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.25 新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTbl()
    
    afGetKessanDayGatsudoFlg = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [M_企業].[決算日]"
    xSql = xSql & ",[M_企業].[月度ﾌﾗｸﾞ]"
    xSql = xSql & " FROM [M_企業] WITH(NOLOCK)"
    xSql = xSql & " WHERE [M_企業].[企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD:Numeric(8, 0)
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetKessanDayGatsudoFlg(kensaku_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
    Case SQL_DATA_NONE
        Call csOutputSqlLogError_Param("afGetKessanDayGatsudoFlg(kensaku_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
    Case Else
        'SQL_SUCCESS
        rintKessanDay     = CInt(xTempTbl(0,0))
        rintGatsudoFlg    = CInt(xTempTbl(1,0))
        afGetKessanDayGatsudoFlg = True
    End Select
    Set xParameterList = Nothing
    
End Function
%>
