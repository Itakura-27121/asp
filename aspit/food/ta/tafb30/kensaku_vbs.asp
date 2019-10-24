<!-- kensaku_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_vbs.asp
'*  機能概要    : 検索画面のVBScript
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************

Sub asInitialize_Kensaku()
'************************************************************************
'*  関数名      : Function asInitialize_Kensaku()
'*  機能概要    : 検索画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
Dim xKensakuArray
Dim xBackFlg
Dim xintHeitenTenpoFlg
    
    Call csMonitorLog("Kensaku_vbs.asp", "asInitialize_Kensaku:BEGIN")
    
    '--------------------------------------------------
    '変数初期化処理
    '--------------------------------------------------
    apdateUriageDate            = cfFormatDateYMD(Now)
    apblnTenpoSelectDispFlg     = True
    apintCategoryHaneiPressedFlg = 0
    apblnMoveTo_UriageNipo       = True
    apblnMoveTo_UriageTime       = True
    apblnMoveTo_UriageMenu       = True
    apblnHeitenTenpoFlg          = False
    
    '遷移元情報（売上入力）
    apstrMoveFrom = Request("hidMoveFrom")
    apstrMoveFrom_UriageDate   = Request("hidUriageDate")
    apintMoveFrom_TenpoIdx     = Request("hidTenpoIdx")
    apintMoveFrom_TenpoCD      = Request("hidTenpoCD")
    apstrMoveFrom_TenpoName    = Request("hidSelTenpoName")
    apintMoveFrom_DispPosition = Request("hidDispPosition")
    apstrMoveFrom_TaishoKikanFrom = Request("hidTaishoKikanFrom")
    apstrMoveFrom_TaishoKikanTo   = Request("hidTaishoKikanTo")
    apstrMoveFrom_SelTenpoCD   = Request("hidSelTenpoCd")
    apstrMoveFrom_SelChikuCD   = Request("hidSelChikuCd")
    apstrMoveFrom_SelGyotaiCD  = Request("hidSelGyotaiCd")
    xintHeitenTenpoFlg         = Request("hidHeitenFlg")

    '--------------------------------------------------
    'セレクトボックス・検索レイヤー用
    '--------------------------------------------------
    '決算日＆月度ﾌﾗｸﾞを取得
    If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg)) Then
        apintErrorCode = 101
        Exit Sub
    End If

    '--------------------------------------------------------
    ' レイヤ画面の表示内容(レイアウト)の取得
    '--------------------------------------------------------
    If Not afGetKaitoshaShitei_MeisaiKomoku() Then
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

    '店舗リストの存在チェック
    Select Case cfIsExistTenpo_tafb30_List_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) 
        Case SQL_NG
            apintErrorCode = G_CON_RESULT_CODE_NG
            Exit Sub
        Case SQL_DATA_NONE
            If apblnIsTenpo Then
	            apblnTenpoSelectDispFlg = False
	        Else
	            apintErrorCode = 102
                Exit Sub
	        End If
    End Select
    

    'ﾛｸﾞｲﾝ店舗が閉店店舗かどうかﾁｪｯｸ
    If apblnIsTenpo Then
        'ログイン店舗のIndex取得
        apintTenpoIndex   = cfGetLogonTenpoIndex(apintFcMode, aplngLogonKigyoCd, apintLogonTenpoCd, apstrLogonUserId, False)	'選択店舗Index
        '閉店店舗チェック
        Select Case cfJudgeHeitenTenpo_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, aplngLogonKigyoCd, apintTenpoIndex, apblnConst_DebugMode) 
            Case SQL_NG
                apintErrorCode = G_CON_RESULT_CODE_NG
                Exit Sub
            Case SQL_DATA_NONE
                apintErrorCode = 103
        End Select
    End If
    
    If Left(Trim(apstrMoveFrom),5) = "tafb4" Then
        '閉店店舗チェック
        If xintHeitenTenpoFlg = 1 Then
            apblnHeitenTenpoFlg = True
            apblnTenpoSelectDispFlg = False
        End If
    End If
    

   ' 遷移先マスタの存在チェック
    If Not cfCheckUseFunction_t("TAF110", False) OR apintFcMode = G_CON_FC_MODE_SVR Then	'売上日報入力
			apblnMoveTo_UriageNipo = False
	End if
	If Not cfCheckUseFunction_t("TAF120", False) OR apintFcMode = G_CON_FC_MODE_SVR Then	'売上時間別入力
			apblnMoveTo_UriageTime = False
	End if
	If Not cfCheckUseFunction_t("TAF130", False) OR apintFcMode = G_CON_FC_MODE_SVR Then	'売上ﾒﾆｭｰ別入力
			apblnMoveTo_UriageMenu = False
	End if

    '--------------------------------------------------------
    ' 画面遷移情報の取得
    '--------------------------------------------------------
    'ｶｳﾝﾄ取得関数実行（画面遷移処理）
	Call cfMoveCount(apstrCookieCount,apintMoveCount)
	'戻りﾌﾗｸﾞ取得
	If Cstr(Request("hidBackflg")) <> "" Then
	    xBackFlg = request("hidBackflg")

	Else
	    xBackFlg = 0
	    apstrKensakuOn = 0
	End If
	'検索実行ﾌﾗｸﾞ(自画面用)取得
	If Request("hidKensakuOn") <> "" Then
        apstrKensakuOn = Request("hidKensakuOn")
	Else
	    apstrKensakuOn = 0
	End If

	'初期値
	apstrNextSearchExecuteFlg = 0
	'遷移回数が1回以上(遷移している)場合、検索用Cookieから設定値を取得
	If Cstr(Request("hidDispCount")) <> "" Then

		'Cookieより検索条件・各設定値を取得
		Call cfGetCookieDdown(xBackFlg,apstrCookieCount,apintMoveCount,xKensakuArray)

		apstrCookieURL = xKensakuArray("hidSeniMot")	'遷移元URL

		'初期表示時、検索実行確認ﾌﾗｸﾞ・検索条件を取得
		If CStr(Request("hidShoriMode")) = "" Then

			If Cstr(xKensakuArray("nextSearchExecuteFlg")) <> "" then 
				apstrNextSearchExecuteFlg = xKensakuArray("nextSearchExecuteFlg")	'検索実行確認ﾌﾗｸﾞ(画面遷移用)
			End If

			If Cstr(xKensakuArray("MeisaiselTenpo")) <> "" Then
				apintMoveFrom_TenpoIdx   = xKensakuArray("MeisaiselTenpo")'選択店舗CD
				apintMoveFrom_TenpoIdx   = cfGetLogonTenpoIndex(apintFcMode, aplngLogonKigyoCd, apintMoveFrom_TenpoIdx, apstrLogonUserId, false)	'選択店舗Index
			End If
			If Cstr(xKensakuArray("selFromYear")) <> "" And Cstr(xKensakuArray("selFromMonth")) <> "" And Cstr(xKensakuArray("selFromDay")) <> "" Then
				apstrMoveFrom_UriageDate = xKensakuArray("selFromYear") & "/" & cfZeroFmt(xKensakuArray("selFromMonth"),2) & "/" & cfZeroFmt(xKensakuArray("selFromDay"),2)
			End If
		End If
	End If
	'遷移元URLの取得
	Call csSetBackURL(apstrKensakuOn , xBackFlg , apstrCookieURL , P_CON_MOVEFROM_URL , apstrSeniMotoURL)
	
	Call csMonitorLog("Kensaku_vbs.asp", "asInitialize_Kensaku:END" & vbCrLf)

End Sub


Function afGetKessanDayGatsudoFlg(ByRef rintKessanDay, ByRef rintGatsudoFlg)
'************************************************************************
'*  関数名      : Function afGetKessanDayGatsudoFlg
'*  機能概要    : 決算日と月度ﾌﾗｸﾞを取得
'*  引数        : ByRef rintKessanDay  : 決算日(OUT)
'*              : ByRef rintGatsudoFlg : 月度ﾌﾗｸﾞ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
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


'▼【レイヤ共通SQL】■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■

Function afGetKaitoshaShitei_MeisaiKomoku()
'************************************************************************
'*  関数名      : Function afGetKaitoshaShitei_MeisaiKomoku
'*  機能概要    : レイヤ画面の表示内容(レイアウト)の取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt

    afGetKaitoshaShitei_MeisaiKomoku = False
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & "   MNT_設定.権限項目設定名称"
    xSql = xSql & "   , MNT_明細設定.権限項目設定明細区分"
    xSql = xSql & "   , MNT_明細設定.権限項目設定明細名称 "
    xSql = xSql & " FROM MNT_ﾌﾟﾛｸﾞﾗﾑ権限項目設定 MNT_設定 WITH(NOLOCK) "
    xSql = xSql & "   LEFT JOIN MNT_ﾌﾟﾛｸﾞﾗﾑ権限項目設定明細 MNT_明細設定 WITH(NOLOCK) "
    xSql = xSql & "     ON MNT_設定.ﾌﾟﾛｸﾞﾗﾑID = MNT_明細設定.ﾌﾟﾛｸﾞﾗﾑID "
    xSql = xSql & "     AND MNT_設定.権限項目設定区分 = MNT_明細設定.権限項目設定区分 "
    xSql = xSql & " WHERE"
    xSql = xSql & "   MNT_設定.ﾌﾟﾛｸﾞﾗﾑID = 'tafb30' "
    xSql = xSql & "   AND MNT_設定.権限項目設定区分 = ? "
    Call xParameterList.AddNumeric(P_CON_KENGENSET_KAITO_KAKUNIN, 1, 0)	'権限項目設定区分…Numeric(1, 0)
    xSql = xSql & " ORDER BY"
    xSql = xSql & "   MNT_明細設定.表示順"

    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, aparrKengenKomoku, "afGetKaitoshaShitei_MeisaiKomoku(kensaku_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG, SQL_DATA_NONE
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing

    afGetKaitoshaShitei_MeisaiKomoku = True

End Function

Function afValidate_Exist_CommentJokyoTable(ByVal vKaitoshaKigyoCD, ByVal vKaitoshaUserId, ByVal vWorkCreateDate)
'************************************************************************
'*  関数名      : Function afValidate_Exist_CommentJokyoTable
'*  機能概要    : 回答ｺﾒﾝﾄ状況の他ユーザチェック
'*  引数        : vKaitoshaKigyoCD   ：回答者企業CD
'*              : vKaitoshaUserId     :回答者ﾕｰｻﾞID
'*              : vWorkCreateDate     :検索実行押下時日時
'*  戻り値      : SQL_NG        異常終了
'*              : SQL_DATA_NONE データ無し
'*              : SQL_SUCCESS   データあり
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xSql
    Dim xParameterList

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT * "
    xSql = xSql & "   FROM A_営業日報_回答ｺﾒﾝﾄ状況F WITH(NOLOCK) "
    xSql = xSql & " WHERE 企業CD = ? "
    xSql = xSql & "   AND 店舗CD = ? "
    xSql = xSql & "   AND 売上日 = ? "
    xSql = xSql & "   AND 回答者企業CD = ? "
    xSql = xSql & "   AND 回答者ﾕｰｻﾞID = ? "
    xSql = xSql & "   AND 更新日付 > ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)          '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)          '店舗CD, numeric(4, 0)
    Call xParameterList.AddVarchar(apdateUriageDate, 10)        '売上日, varchar(10)
    Call xParameterList.AddNumeric(vKaitoshaKigyoCD, 8, 0)      '回答者企業CD, numeric(8, 0)
    Call xParameterList.AddVarchar(vKaitoshaUserId, 8)          '回答者ﾕｰｻﾞID, varchar(8)
    Call xParameterList.AddVarchar(vWorkCreateDate, 19)         '検索実行押下時日付, varchar(19)

    afValidate_Exist_CommentJokyoTable = cfIsExistData_Param(xSql, xParameterList, "afValidate_Exist_CommentJokyoTable(kensaku_vbs.asp)", apstrLogName, apblnConst_DebugMode)

    Set xParameterList = Nothing

End Function

Function afUpdateCommentJokyoTable_KakuninJotai(ByVal vKaitoshaKigyoCD, ByVal vKaitoshaUserId)
'************************************************************************
'*  関数名      : Function afUpdateCommentJokyoTable_KakuninJotai
'*  機能概要    : 回答ｺﾒﾝﾄ状況の更新
'*  引数        : vKaitoshaKigyoCD   ：回答者企業CD
'*              : vKaitoshaUserId     :回答者ﾕｰｻﾞID
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    Dim xUpdateTime

    afUpdateCommentJokyoTable_KakuninJotai = False

    '更新日付
    xUpdateTime = cfSetDatetime()

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " UPDATE A_営業日報_回答ｺﾒﾝﾄ状況F"
    xSql = xSql & "    SET 確認状態 = CASE WHEN 確認状態 = 0 THEN 1 ELSE 確認状態 END "
    xSql = xSql & "      , 確認日時 = CASE WHEN 確認状態 = 0 THEN ? ELSE 確認日時 END "
    xSql = xSql & "      , 回答状態 = CASE WHEN 回答状態 = 0 THEN 1 ELSE 回答状態 END "
    xSql = xSql & "      , 回答日時 = CASE WHEN 回答状態 = 0 THEN ? ELSE 回答日時 END "
    xSql = xSql & "      , 更新ﾕｰｻﾞ企業CD = ? "
    xSql = xSql & "      , ﾕｰｻﾞID = ? "
    xSql = xSql & "      , 更新日付 = ? "
    Call xParameterList.AddVarchar(xUpdateTime, 19)                  '確認日時, varchar(19)
    Call xParameterList.AddVarchar(xUpdateTime, 19)                  '回答日時, varchar(19)
    Call xParameterList.AddNumeric(aplngAllLogonKigyoCd, 8, 0)       '更新ﾕｰｻﾞ企業CD, Numeric(8, 0)
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)              'ﾕｰｻﾞID, varchar(8)
    Call xParameterList.AddVarchar(xUpdateTime, 19)                  '更新日付, varchar(19)
    xSql = xSql & " WHERE 企業CD = ?"
    xSql = xSql & "   AND 店舗CD = ?"
    xSql = xSql & "   AND 売上日 = ?"
    xSql = xSql & "   AND 回答者企業CD = ?"
    xSql = xSql & "   AND 回答者ﾕｰｻﾞID = ?"
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)               '企業CD, numeric(8,0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)               '店舗CD, numeric(4,0)
    Call xParameterList.AddVarchar(apdateUriageDate, 10)             '売上日, varchar(10))
    Call xParameterList.AddNumeric(vKaitoshaKigyoCD, 8, 0)           '回答者企業CD, numeric(8, 0)
    Call xParameterList.AddVarchar(vKaitoshaUserId, 8)               '回答者ﾕｰｻﾞID, varchar(8)
    xSql = xSql & "   AND (確認状態 = 0 OR 回答状態 = 0) "
    xSql = xSql & "   AND 登録日時 = ( "
    xSql = xSql & "       SELECT"
    xSql = xSql & "         MAX(登録日時) 登録日時 "
    xSql = xSql & "       FROM A_営業日報_回答ｺﾒﾝﾄ状況F ｺﾒﾝﾄ状況F "
    xSql = xSql & "      WHERE 企業CD = ?"
    xSql = xSql & "        AND 店舗CD = ?"
    xSql = xSql & "        AND 売上日 = ?"
    xSql = xSql & "        AND 回答者企業CD = ?"
    xSql = xSql & "        AND 回答者ﾕｰｻﾞID = ?"
    xSql = xSql & "        )"
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)               '企業CD, numeric(8,0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)               '店舗CD, numeric(4,0)
    Call xParameterList.AddVarchar(apdateUriageDate, 10)             '売上日, varchar(10))
    Call xParameterList.AddNumeric(vKaitoshaKigyoCD, 8, 0)           '回答者企業CD, numeric(8, 0)
    Call xParameterList.AddVarchar(vKaitoshaUserId, 8)               '回答者ﾕｰｻﾞID, varchar(8)

    'UPDATE実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateCommentJokyoTable_KakuninJotai(kensaku_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
        Set xParameterList = Nothing
        Exit Function
    End If

    Set xParameterList = Nothing

    afUpdateCommentJokyoTable_KakuninJotai = True

End Function


Function aGetfUpdateCommentJokyo(ByVal vKaitoshaKigyoCD, ByVal vKaitoshaUserId, ByRef rKinyushaKigyoCD, ByRef rKinyushaUserID, ByRef rKakuninDate, ByRef rKaitoDate)
'************************************************************************
'*  関数名      : Function aGetfUpdateCommentJokyo
'*  機能概要    : 回答ｺﾒﾝﾄ状況更新内容取得
'*  引数        : vKaitoshaKigyoCD   : 回答者企業CD
'*              : vKaitoshaUserId    : 回答者ﾕｰｻﾞID
'*              : rKinyushaKigyoCD   : 記入者企業CD
'*              : rKinyushaUserID    : 記入者ﾕｰｻﾞID
'*              : rKakuninDate       : 確認日時
'*              : rKaitoDate         : 回答日時
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempTbl()
    Dim xTempCnt
    Dim xUpdateTime

    aGetfUpdateCommentJokyo = False

    '更新日付
    xUpdateTime = cfSetDatetime()

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT 日報入力者企業CD"
    xSql = xSql & "      , 日報入力者ﾕｰｻﾞID"
    xSql = xSql & "      , CASE WHEN 確認状態 = 1 THEN 確認日時 ELSE '' END 確認日時"
    xSql = xSql & "      , CASE WHEN 回答状態 = 1 THEN 回答日時 ELSE '' END 回答日時"
    xSql = xSql & "   FROM A_営業日報_回答ｺﾒﾝﾄ状況F"
    xSql = xSql & "  WHERE 企業CD = ?"
    xSql = xSql & "    AND 店舗CD = ?"
    xSql = xSql & "    AND 売上日 = ?"
    xSql = xSql & "    AND 回答者企業CD = ?"
    xSql = xSql & "    AND 回答者ﾕｰｻﾞID = ?"
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)               '企業CD, numeric(8,0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)               '店舗CD, numeric(4,0)
    Call xParameterList.AddVarchar(apdateUriageDate, 10)             '売上日, varchar(10))
    Call xParameterList.AddNumeric(vKaitoshaKigyoCD, 8, 0)           '回答者企業CD, numeric(8, 0)
    Call xParameterList.AddVarchar(vKaitoshaUserId, 8)               '回答者ﾕｰｻﾞID, varchar(8)
    xSql = xSql & "    AND 登録日時 = ( "
    xSql = xSql & "        SELECT"
    xSql = xSql & "          MAX(登録日時) 登録日時 "
    xSql = xSql & "        FROM A_営業日報_回答ｺﾒﾝﾄ状況F ｺﾒﾝﾄ状況F "
    xSql = xSql & "       WHERE 企業CD = ?"
    xSql = xSql & "         AND 店舗CD = ?"
    xSql = xSql & "         AND 売上日 = ?"
    xSql = xSql & "         AND 回答者企業CD = ?"
    xSql = xSql & "         AND 回答者ﾕｰｻﾞID = ?"
    xSql = xSql & "         )"
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)               '企業CD, numeric(8,0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)               '店舗CD, numeric(4,0)
    Call xParameterList.AddVarchar(apdateUriageDate, 10)             '売上日, varchar(10))
    Call xParameterList.AddNumeric(vKaitoshaKigyoCD, 8, 0)           '回答者企業CD, numeric(8, 0)
    Call xParameterList.AddVarchar(vKaitoshaUserId, 8)               '回答者ﾕｰｻﾞID, varchar(8)
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "aGetfUpdateCommentJokyo(kensaku_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        rKinyushaKigyoCD = CLng(aplngAllLogonKigyoCd)
        rKinyushaUserID  = apstrLogonUserId
        rKakuninDate     = ""
        rKaitoDate       = ""
    Case Else
        'SQL_SUCCESS
        rKinyushaKigyoCD = CLng(xTempTbl(0, 0))
        rKinyushaUserID  = xTempTbl(1, 0)
        rKakuninDate     = xTempTbl(2, 0)
        rKaitoDate       = xTempTbl(3, 0)
    End Select

    Set xParameterList = Nothing
    aGetfUpdateCommentJokyo = True

End Function


Function afInsertCommentJokyoTable(ByVal vKaitoshaKigyoCD, _
                                   ByVal vKaitoshaUserId, _
                                   ByVal vNipoKigyoCD, _
                                   ByVal vNipoUserId, _
                                   ByVal vintKaitoKakuninKbn, _
                                   ByVal vblnKinyushaIsChangedFlg, _
                                   ByVal vKakuninDate, _
                                   ByVal vKaitoDate)
'************************************************************************
'*  関数名      : Function afInsertCommentJokyoTable
'*  機能概要    : 回答ｺﾒﾝﾄ状況の登録
'*  引数        : vKaitoshaKigyoCD    : 回答者企業CD
'*              : vKaitoshaUserId     : 回答者ﾕｰｻﾞID
'*              : vNipoKigyoCD        : 日報入力者企業CD
'*              : vNipoUserId         : 日報入力者ﾕｰｻﾞID
'*              : vintKaitoKakuninKbn : 回答/確認設定
'*              : vblnKinyushaIsChangedFlg : 記入者変更ﾌﾗｸﾞ(True:変更、False:変更なし)
'*              : vKakuninDate        : 確認日時(前回ﾃﾞｰﾀ)
'*              : vKaitoDate          : 回答日時(前回ﾃﾞｰﾀ)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    Dim xUpdateTime
    Dim xKakuninJotai        '確認状態
    Dim xKaitoJotai          '回答状態
    Dim xKakuninDate         '確認日時
    Dim xKaitoDate           '回答日時
    Dim xintKaitoHoko        '回答方向

    afInsertCommentJokyoTable = False

    '更新日付
    xUpdateTime = cfSetDatetime()

    '回答方向
    If vKaitoshaKigyoCD = aplngAllLogonKigyoCd And vKaitoshaUserId = apstrLogonUserId Then
        xintKaitoHoko = 1
    Else
        xintKaitoHoko = 0
    End If

    '確認状態・回答状態
    Select Case vintKaitoKakuninKbn
        Case apintKaitoshaYouKaitoNum
        '要回答
            If vNipoKigyoCD = vKaitoshaKigyoCD And vNipoUserId = vKaitoshaUserId Then
                xKakuninDate = xUpdateTime
                xKaitoDate = xUpdateTime
                xKakuninJotai   = 1
                xKaitoJotai     = 1
            Else
                xKakuninDate = ""
                xKaitoDate = ""
                xKakuninJotai   = 0
                xKaitoJotai     = 0
            End If
        Case apintKaitoshaYouKakuninNum
        '要確認
            xKaitoDate = ""
            If vNipoKigyoCD = vKaitoshaKigyoCD And vNipoUserId = vKaitoshaUserId Then
                xKakuninDate = xUpdateTime
                xKakuninJotai   = 1
                xKaitoJotai     = 9
            Else
                xKakuninDate = ""
                xKakuninJotai   = 0
                xKaitoJotai     = 9
            End If
        Case apintKaitoshaKakuninHuyoNum
        '確認不要
            If vblnKinyushaIsChangedFlg Then
                xKakuninDate = ""
                xKaitoDate = ""
            Else
                xKakuninDate = vKakuninDate
                xKaitoDate = vKaitoDate
            End If
            xKakuninJotai   = 9
            xKaitoJotai     = 9
    End Select

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " INSERT INTO A_営業日報_回答ｺﾒﾝﾄ状況F"
    xSql = xSql & " ("
    xSql = xSql & "      企業CD"
    xSql = xSql & "     ,店舗CD"
    xSql = xSql & "     ,売上日"
    xSql = xSql & "     ,回答方向"
    xSql = xSql & "     ,日報入力者企業CD"
    xSql = xSql & "     ,日報入力者ﾕｰｻﾞID"
    xSql = xSql & "     ,回答者企業CD"
    xSql = xSql & "     ,回答者ﾕｰｻﾞID"
    xSql = xSql & "     ,確認状態"
    xSql = xSql & "     ,確認日時"
    xSql = xSql & "     ,回答状態"
    xSql = xSql & "     ,回答日時"
    xSql = xSql & "     ,要求日時"
    xSql = xSql & "     ,ｺﾒﾝﾄ"
    xSql = xSql & "     ,登録日時"
    xSql = xSql & "     ,更新ﾕｰｻﾞ企業CD"
    xSql = xSql & "     ,ﾕｰｻﾞID"
    xSql = xSql & "     ,更新日付"
    xSql = xSql & " )"
    xSql = xSql & " VALUES"
    xSql = xSql & " ("
    xSql = xSql & "      ?"
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)               '企業CD, numeric(8,0)
    xSql = xSql & "     ,?"
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)               '店舗CD, numeric(4,0)
    xSql = xSql & "     ,?"
    Call xParameterList.AddVarchar(apdateUriageDate, 10)             '売上日, varchar(10)
    xSql = xSql & "     ,?"
    Call xParameterList.AddNumeric(xintKaitoHoko, 1, 0)              '回答方向CD, Numeric(1, 0)
    xSql = xSql & "     ,?"
    Call xParameterList.AddNumeric(vNipoKigyoCD, 8, 0)               '日報入力者企業CD, Numeric(8,0)
    xSql = xSql & "     ,?"
    Call xParameterList.AddVarchar(vNipoUserId, 8)                   '日報入力者ﾕｰｻﾞID, varchar(8)
    xSql = xSql & "     ,?" 
    Call xParameterList.AddNumeric(vKaitoshaKigyoCD, 8, 0)           '回答者企業CD, numeric(8, 0)
    xSql = xSql & "     ,?"
    Call xParameterList.AddVarchar(vKaitoshaUserId, 8)               '回答者ﾕｰｻﾞID, varchar(8)
    xSql = xSql & "     ,?" 
    Call xParameterList.AddNumeric(xKakuninJotai, 1, 0)              '確認状態, numeric(1)
    xSql = xSql & "     ,?"
    Call xParameterList.AddVarchar(xKakuninDate, 19)                 '確認日時, varchar(19)
    xSql = xSql & "     ,?"
    Call xParameterList.AddNumeric(xKaitoJotai, 1, 0)                '回答状態, numeric(1)
    xSql = xSql & "     ,?"
    Call xParameterList.AddVarchar(xKaitoDate, 19)                   '回答日時, varchar(19)
    xSql = xSql & "     ,?"
    Call xParameterList.AddVarchar(xUpdateTime, 19)                  '要求日時, varchar(19)
    xSql = xSql & "     ,?"
    Call xParameterList.AddVarchar(apstrCommentInfo_Comment, 200)    'ｺﾒﾝﾄ, varchar(200)
    xSql = xSql & "     ,?"
    Call xParameterList.AddVarchar(xUpdateTime, 19)                  '登録日時, varchar(19)
    xSql = xSql & "     ,?"
    Call xParameterList.AddNumeric(aplngAllLogonKigyoCd, 8, 0)       '更新ﾕｰｻﾞ企業CD, Numeric(8, 0)
    xSql = xSql & "     ,?"
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)              'ﾕｰｻﾞID, varchar(8)
    xSql = xSql & "     ,?"
    Call xParameterList.AddVarchar(xUpdateTime, 19)                  '更新日付, varchar(19)
    xSql = xSql & " )"

    'INSERT実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertCommentJokyoTable(kensaku_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
        Set xParameterList = Nothing
        Exit Function
    End If

    Set xParameterList = Nothing

    afInsertCommentJokyoTable = True

End Function


Function afUpdateCommentJokyoTable(ByVal vKaitoshaKigyoCD, _
                                   ByVal vKaitoshaUserId, _
                                   ByVal vNipoKigyoCD, _
                                   ByVal vNipoUserId, _ 
                                   ByVal vintKaitoKakuninKbn)
'************************************************************************
'*  関数名      : Function afUpdateCommentJokyoTable
'*  機能概要    : 回答ｺﾒﾝﾄ状況の更新
'*  引数        : vKaitoshaKigyoCD    : 回答者企業CD
'*              : vKaitoshaUserId     : 回答者ﾕｰｻﾞID
'*              : vNipoKigyoCD        : 日報入力者企業CD
'*              : vNipoUserId         : 日報入力者ﾕｰｻﾞID
'*              : vintKaitoKakuninKbn :回答/確認設定
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    Dim xUpdateTime
    Dim xKakuninJotai        '確認状態
    Dim xKaitoJotai          '回答状態
    Dim xintKaitoHoko        '回答方向

    afUpdateCommentJokyoTable = False

    '更新日付
    xUpdateTime = cfSetDatetime()

    '回答方向
    If vKaitoshaKigyoCD = aplngAllLogonKigyoCd And vKaitoshaUserId = apstrLogonUserId Then
        xintKaitoHoko = 1
    Else
        xintKaitoHoko = 0
    End If

    '確認状態・回答状態
    Select Case vintKaitoKakuninKbn
        Case apintKaitoshaYouKaitoNum
        '要回答
            xKakuninJotai   = 0
            xKaitoJotai     = 0
        Case apintKaitoshaYouKakuninNum
        '要確認
            xKakuninJotai   = 0
            xKaitoJotai     = 9
        Case apintKaitoshaKakuninHuyoNum
        '確認不要
            xKakuninJotai   = 9
            xKaitoJotai     = 9
    End Select

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " UPDATE A_営業日報_回答ｺﾒﾝﾄ状況F"
    xSql = xSql & " SET "
    xSql = xSql & "      確認状態          = ? "
    xSql = xSql & "     ,確認日時          = '' "
    xSql = xSql & "     ,回答状態          = ? "
    xSql = xSql & "     ,回答日時          = '' "
    xSql = xSql & "     ,要求日時          = ? "
    xSql = xSql & "     ,ｺﾒﾝﾄ              = ? "
    xSql = xSql & "     ,更新ﾕｰｻﾞ企業CD    = ? "
    xSql = xSql & "     ,ﾕｰｻﾞID            = ? "
    xSql = xSql & "     ,更新日付          = ? "
    Call xParameterList.AddNumeric(xKakuninJotai, 1, 0)              '確認状態, numeric(1)
    Call xParameterList.AddNumeric(xKaitoJotai, 1, 0)                '回答状態, numeric(1)
    Call xParameterList.AddVarchar(xUpdateTime, 19)                  '要求日時, varchar(19)
    Call xParameterList.AddVarchar(apstrCommentInfo_Comment, 200)    'ｺﾒﾝﾄ, varchar(200)
    Call xParameterList.AddNumeric(aplngAllLogonKigyoCd, 8, 0)       '更新ﾕｰｻﾞ企業CD, Numeric(8, 0)
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)              'ﾕｰｻﾞID, varchar(8)
    Call xParameterList.AddVarchar(xUpdateTime, 19)                  '更新日付, varchar(19)
    xSql = xSql & " WHERE 企業CD           = ? "
    xSql = xSql & "   AND 店舗CD           = ? "
    xSql = xSql & "   AND 売上日           = ? "
    xSql = xSql & "   AND 回答方向         = ? "
    xSql = xSql & "   AND 日報入力者企業CD = ? "
    xSql = xSql & "   AND 日報入力者ﾕｰｻﾞID = ? "
    xSql = xSql & "   AND 回答者企業CD     = ? "
    xSql = xSql & "   AND 回答者ﾕｰｻﾞID     = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)               '企業CD, numeric(8,0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)               '店舗CD, numeric(4,0)
    Call xParameterList.AddVarchar(apdateUriageDate, 10)             '売上日, varchar(10)
    Call xParameterList.AddNumeric(xintKaitoHoko, 1, 0)              '回答方向CD, Numeric(1, 0)
    Call xParameterList.AddNumeric(vNipoKigyoCD, 8, 0)               '日報入力者企業CD, Numeric(8,0)
    Call xParameterList.AddVarchar(vNipoUserId, 8)                   '日報入力者ﾕｰｻﾞID, varchar(8)
    Call xParameterList.AddNumeric(vKaitoshaKigyoCD, 8, 0)           '回答者企業CD, numeric(8, 0)
    Call xParameterList.AddVarchar(vKaitoshaUserId, 8)               '回答者ﾕｰｻﾞID, varchar(8)
    xSql = xSql & "   AND NOT EXISTS ( "
    xSql = xSql & "       SELECT * "
    xSql = xSql & "       FROM A_営業日報_回答ｺﾒﾝﾄ状況F ｺﾒﾝﾄ状況F "
    xSql = xSql & "       WHERE ｺﾒﾝﾄ状況F.企業CD = A_営業日報_回答ｺﾒﾝﾄ状況F.企業CD "
    xSql = xSql & "         AND ｺﾒﾝﾄ状況F.店舗CD = A_営業日報_回答ｺﾒﾝﾄ状況F.店舗CD "
    xSql = xSql & "         AND ｺﾒﾝﾄ状況F.売上日 = A_営業日報_回答ｺﾒﾝﾄ状況F.売上日 "
    xSql = xSql & "         AND ｺﾒﾝﾄ状況F.回答者企業CD = A_営業日報_回答ｺﾒﾝﾄ状況F.回答者企業CD "
    xSql = xSql & "         AND ｺﾒﾝﾄ状況F.回答者ﾕｰｻﾞID = A_営業日報_回答ｺﾒﾝﾄ状況F.回答者ﾕｰｻﾞID "
    xSql = xSql & "         AND ｺﾒﾝﾄ状況F.登録日時     > A_営業日報_回答ｺﾒﾝﾄ状況F.登録日時 "
    xSql = xSql & "     ) "

    'UPDATE実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateCommentJokyoTable(kensaku_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
        Set xParameterList = Nothing
        Exit Function
    End If

    Set xParameterList = Nothing

    afUpdateCommentJokyoTable = True

End Function

'▼【明細共通SQL】■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■

Function afGetKigyoTenpoCD()
'************************************************************************
'*  関数名      : Function afGetKigyoTenpoCD
'*  機能概要    : 企業CD、店舗CD、店舗名称、業態CD取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTbl()
    Dim xIdx

    afGetKigyoTenpoCD = False
    Set xParameterList = New ParameterList

    If apintFcMode = G_CON_FC_MODE_SVR Then
    'SVRﾛｸﾞｲﾝ
    	aplngKigyoCd = 0
    Else
    '本部・店舗ﾛｸﾞｲﾝ
    	aplngKigyoCd = aplngLogonKigyoCd
    End If

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & "     M_店舗.企業CD "
    xSql = xSql & "    ,M_店舗.店舗CD "
    If apblnTenpoSelectDispFlg Then
        xSql = xSql & "    ,WK_選択店舗.店舗名称 "
    Else
        xSql = xSql & "    ,M_店舗.店舗名称 "
    End If
    xSql = xSql & "    ,M_店舗.業態CD "
    xSql = xSql & " FROM M_店舗 WITH(NOLOCK) "
    If apblnTenpoSelectDispFlg Then
        xSql = xSql & " INNER JOIN ( "
        xSql = xSql &  cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, aplngKigyoCD, apintTenpoIndex, xParameterList)
        xSql = xSql & " ) WK_選択店舗 "
        xSql = xSql & " ON M_店舗.企業CD = WK_選択店舗.企業CD "
        xSql = xSql & " AND M_店舗.店舗CD = WK_選択店舗.店舗CD "
    Else
        xSql = xSql & " WHERE 企業CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD, Numeric(8,0)
        xSql = xSql & "   AND 店舗CD = ? "
        If apblnHeitenTenpoFlg Then
        	Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD, Numeric(4,0)
        Else
        	Call xParameterList.AddNumeric(apintLogonTenpoCd, 4, 0) '店舗CD, Numeric(4,0)
        End If
        
        
    End If

    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetKigyoTenpoCD(kensaku_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG, SQL_DATA_NONE
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_SUCCESS
        aplngKigyoCd = CLng(xTempTbl(0,0)) '企業CD
        apintTenpoCd = CInt(xTempTbl(1,0)) '店舗CD
        apstrTenpoName = xTempTbl(2,0) '店舗名称
        apintGyotaiCd = CInt(xTempTbl(3,0)) '業態CD
    End Select

    Set xParameterList = Nothing
    afGetKigyoTenpoCD = True

End Function


Function afGetDisplayCategory()
'************************************************************************
'*  関数名      : Function afGetDisplayCategory
'*  機能概要    : カテゴリ表示判断
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xIdx

    afGetDisplayCategory = False
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT ｶﾃｺﾞﾘ区分 "
    xSql = xSql & "      ,ｶﾃｺﾞﾘ名称 "
    xSql = xSql & "  FROM M_営業日報_ｶﾃｺﾞﾘ WITH(NOLOCK) "
    xSql = xSql & " WHERE 企業CD = CASE WHEN EXISTS ( "
    xSql = xSql & "                          SELECT 企業CD "
    xSql = xSql & "                            FROM M_営業日報_ｶﾃｺﾞﾘ WITH(NOLOCK) "
    xSql = xSql & "                           WHERE 企業CD = ? ) "
    xSql = xSql & "                     THEN ? ELSE 0 END "
    xSql = xSql & "   AND 表示制御ﾌﾗｸﾞ = 1 "
    xSql = xSql & "   AND (EXISTS ( SELECT * "
    xSql = xSql & "                  FROM M_営業日報_実績項目設定 WITH(NOLOCK) "
    xSql = xSql & "                 WHERE M_営業日報_ｶﾃｺﾞﾘ.ｶﾃｺﾞﾘ区分 = M_営業日報_実績項目設定.ｶﾃｺﾞﾘ区分 "
    xSql = xSql & "                   AND M_営業日報_実績項目設定.企業CD = CASE WHEN EXISTS ( "
    xSql = xSql & "                        SELECT 企業CD "
    xSql = xSql & "                          FROM M_営業日報_実績項目設定 WITH(NOLOCK) "
    xSql = xSql & "                         WHERE 企業CD = ? ) "
    xSql = xSql & "                       THEN ? ELSE 0 END ) "
    xSql = xSql & "        OR M_営業日報_ｶﾃｺﾞﾘ.ｶﾃｺﾞﾘ区分 = 0) "
    xSql = xSql & " ORDER BY 表示順 "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			            '企業CD, Numeric(8, 0)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			            '企業CD, Numeric(8, 0)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			            '企業CD, Numeric(8, 0)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			            '企業CD, Numeric(8, 0)

    Select Case cfMkArraySearchData_Param(xSql, xParameterList, aparrDispCategoryCnt, aparrDispCategory, "afGetDisplayCategory(kensaku_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        Erase aparrDispCategory
        aparrDispCategoryCnt = 0
    Case Else
        'SQL_SUCCESS
    End Select

    Set xParameterList = Nothing
    afGetDisplayCategory = True

End Function


Function afGetWeekStart()
'************************************************************************
'*  関数名      : Function afGetWeekStart
'*  機能概要    : 週(開始日・終了日)、月(開始日・終了日)取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTbl()
    Dim xstrGatsudo '月度
    Dim xstrUriageKitenDate '基準日

    afGetWeekStart = False
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & " SELECT M_企業.週初曜日 "
    xSql = xSql & "   FROM M_企業 WITH(NOLOCK) "
    xSql = xSql & "   INNER JOIN M_企業修正 WITH(NOLOCK) "
    xSql = xSql & "           ON M_企業修正.企業CD = M_企業.企業CD "
    xSql = xSql & "  WHERE M_企業.企業CD = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			            '企業CD, Numeric(8,0)

    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetWeekStart(kensaku_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG, SQL_DATA_NONE
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing

    '-------------------------------------
    '　週次取得
    '-------------------------------------
    '①売上日から6日前の売上日基準算出
    xstrUriageKitenDate = DateAdd("d", -6, apdateUriageDate)

    '②基準日6日前から直近の週初曜日になる日付を算出⇒開始日
    apstrStartDay_Week = DateAdd("d", (7 - (Weekday(xstrUriageKitenDate) -Cint(xTempTbl(0,0)))) Mod 7, xstrUriageKitenDate)

    '③算出された日付+6日を算出⇒終了日
    apstrEndDay_Week = DateAdd("d", 6, apstrStartDay_Week)

    '-------------------------------------
    '　月次取得
    '-------------------------------------
    '月度開始日を取得
    Call csGetGetudo(apdateUriageDate, apintKessanDay, apintGatsudoFlg, xstrGatsudo)
    Call csGetGetudoDate(xstrGatsudo, apintKessanDay, apintGatsudoFlg, apstrStartDay_Month, apstrEndDay_Month)

    afGetWeekStart = True

End Function

Function afGetCategory_MeisaiSetteiF(ByRef rGyotaiCd, ByRef rTenpoCd)
'************************************************************************
'*  関数名      : Function afGetCategory_MeisaiSetteiF
'*  機能概要    : カテゴリ項目設定取得(企業設定、業態設定、店舗設定)
'*  引数        : rGyotaiCd  : 明細設定業態CD
'*              : rTenpoCd   : 明細設定店舗CD
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTbl()

    afGetCategory_MeisaiSetteiF = False
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    'xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & "     業態CD "
    xSql = xSql & "   , 店舗CD"
    xSql = xSql & "  FROM M_営業日報_明細設定 WITH(NOLOCK) "
    xSql = xSql & " WHERE 企業CD = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, Numeric(8,0)
    xSql = xSql & "   AND 店舗CD = CASE WHEN EXISTS( "
    xSql = xSql & "                 SELECT * "
    xSql = xSql & "                   FROM M_営業日報_明細設定 WITH(NOLOCK) "
    xSql = xSql & "                  WHERE 企業CD = ? "
    xSql = xSql & "                    AND 店舗CD = ? "
    xSql = xSql & "     ) "
    xSql = xSql & "     THEN ? ELSE 0 END "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, Numeric(8,0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD, Numeric(4,0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD, Numeric(4,0)
    xSql = xSql & "   AND 業態CD = CASE WHEN NOT EXISTS( "
    xSql = xSql & "                 SELECT * "
    xSql = xSql & "                   FROM M_営業日報_明細設定 WITH(NOLOCK) "
    xSql = xSql & "                  WHERE 企業CD = ? "
    xSql = xSql & "                   AND 店舗CD = ?"
    xSql = xSql & "          ) "
    xSql = xSql & "          AND EXISTS( "
    xSql = xSql & "                 SELECT * "
    xSql = xSql & "                   FROM M_営業日報_明細設定 WITH(NOLOCK) "
    xSql = xSql & "                  WHERE 企業CD = ? "
    xSql = xSql & "                    AND 業態CD = ?"
    xSql = xSql & "     ) "
    xSql = xSql & "     THEN ? ELSE 0 END"
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, Numeric(8,0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD, Numeric(4,0)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, Numeric(8,0)
    Call xParameterList.AddNumeric(apintGyotaiCd, 4, 0)     '業態CD, Numeric(4,0)
    Call xParameterList.AddNumeric(apintGyotaiCd, 4, 0)     '業態CD, Numeric(4,0)

    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetCategory_MeisaiSetteiF(kensaku_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        rGyotaiCd = 0
        rTenpoCd = 0
    Case Else
        'SQL_SUCCESS
        rGyotaiCd = CInt(xTempTbl(0,0))
        rTenpoCd  = CInt(xTempTbl(1,0))
    End Select

    Set xParameterList = Nothing
    afGetCategory_MeisaiSetteiF = True

End Function


Function afGeUriageMeisaiInfo_MeisaiSetF(ByVal vGyotaiCd, ByVal vTenpoCd)
'************************************************************************
'*  関数名      : Function afGeUriageMeisaiInfo_MeisaiSetF
'*  機能概要    : カテゴリ項目を取得(明細設定F)
'*  引数        : vGyotaiCd:明細設定業態CD
'*              : vTenpoCd:明細設定店舗CD
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt

    afGeUriageMeisaiInfo_MeisaiSetF = False
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    '店舗・業態・企業設定を見る
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & "    明細項目ID "
    xSql = xSql & "   , 自由設定項目ﾌﾗｸﾞ "
    xSql = xSql & "   , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD "
    xSql = xSql & "   , ﾒﾆｭｰ部門CD "
    xSql = xSql & "   , ﾒﾆｭｰCD "
    xSql = xSql & "   , MAX(項目名称)"
    xSql = xSql & "   , 単位名称"
    xSql = xSql & "   , SUM(数量)"
    xSql = xSql & "   , 表示順"
    xSql = xSql & "   , 表示ﾌﾗｸﾞ"

    xSql = xSql & " FROM( "
    '【自由設定】以外
    xSql = xSql & "     SELECT"
    xSql = xSql & "         明細設定F.明細項目ID "
    xSql = xSql & "       , 明細設定F.自由設定項目ﾌﾗｸﾞ "
    xSql = xSql & "       , 明細設定F.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD "
    xSql = xSql & "       , 明細設定F.ﾒﾆｭｰ部門CD "
    xSql = xSql & "       , 明細設定F.ﾒﾆｭｰCD "
    xSql = xSql & "       , CASE WHEN 明細設定F.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD <> 0  "
    xSql = xSql & "         THEN IsNull(ﾒﾆｭｰF.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,'') "
    xSql = xSql & "         WHEN 明細設定F.ﾒﾆｭｰ部門CD <> 0 "
    xSql = xSql & "         THEN IsNull(ﾒﾆｭｰF.ﾒﾆｭｰ部門名称,'') "
    xSql = xSql & "         WHEN 明細設定F.ﾒﾆｭｰCD <> '' "
    xSql = xSql & "         THEN IsNull(ﾒﾆｭｰF.ﾒﾆｭｰ名称,'') "
    xSql = xSql & "         END 項目名称 "
    xSql = xSql & "       , 明細設定F.単位名称"
    xSql = xSql & "       , ﾒﾆｭｰF.数量 数量"
    xSql = xSql & "       , 明細設定F.表示順"
    xSql = xSql & "       , CASE WHEN ﾒﾆｭｰF.企業CD IS NULL THEN 0 ELSE 1 END 表示ﾌﾗｸﾞ"

    xSql = xSql & "     FROM M_営業日報_明細設定 明細設定F WITH(NOLOCK) "
    xSql = xSql & "     LEFT JOIN A_日別ﾒﾆｭｰF ﾒﾆｭｰF WITH(NOLOCK) "
    xSql = xSql & "          ON 明細設定F.企業CD = ﾒﾆｭｰF.企業CD "
    xSql = xSql & "         AND 明細設定F.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = CASE WHEN 明細設定F.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = 0 THEN 0 ELSE ﾒﾆｭｰF.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD END "
    xSql = xSql & "         AND 明細設定F.ﾒﾆｭｰ部門CD = CASE WHEN 明細設定F.ﾒﾆｭｰ部門CD = 0 THEN 0 ELSE ﾒﾆｭｰF.ﾒﾆｭｰ部門CD END "
    xSql = xSql & "         AND 明細設定F.ﾒﾆｭｰCD = CASE WHEN 明細設定F.ﾒﾆｭｰCD = '' THEN '' ELSE ﾒﾆｭｰF.ﾒﾆｭｰCD END "
    xSql = xSql & "         AND ﾒﾆｭｰF.売上日 = ? "
    xSql = xSql & "         AND ﾒﾆｭｰF.店舗CD = ? "
 	Call xParameterList.AddVarchar(apdateUriageDate, 10)    '売上日, varchar(10)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD, Numeric(4,0)

    xSql = xSql & "     WHERE 明細設定F.企業CD = ? "
    xSql = xSql & "       AND 明細設定F.自由設定項目ﾌﾗｸﾞ = 0 "
    xSql = xSql & "       AND 明細設定F.ﾊﾟﾀｰﾝ使用開始日 <= ? "
    xSql = xSql & "       AND ? <= 明細設定F.ﾊﾟﾀｰﾝ使用終了日 "
    xSql = xSql & "       AND 明細設定F.表示期間開始日 <= ? "
    xSql = xSql & "       AND ? <= 明細設定F.表示期間終了日 "

    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, Numeric(8,0)
	Call xParameterList.AddVarchar(apdateUriageDate, 10)    '売上日, varchar(10)
	Call xParameterList.AddVarchar(apdateUriageDate, 10)    '売上日, varchar(10)
	Call xParameterList.AddVarchar(apdateUriageDate, 10)    '売上日, varchar(10)
	Call xParameterList.AddVarchar(apdateUriageDate, 10)    '売上日, varchar(10)


    If vGyotaiCd = 0 And vTenpoCd = 0 Then
    '企業設定
        xSql = xSql & "   AND 明細設定F.店舗CD = 0 "
        xSql = xSql & "   AND 明細設定F.業態CD = 0 "
    ElseIf vGyotaiCd = 0 Then
    '店舗設定
        xSql = xSql & "   AND 明細設定F.店舗CD = ? "
        Call xParameterList.AddNumeric(vTenpoCd, 4, 0)      '店舗CD, Numeric(4,0)
    ElseIf vTenpoCd = 0 Then
    '業態設定
        xSql = xSql & "   AND 明細設定F.業態CD = ? "
        Call xParameterList.AddNumeric(vGyotaiCd, 4, 0)      '業態CD, Numeric(4,0)
    End If

    xSql = xSql & " UNION ALL "
    '【自由設定】
    xSql = xSql & "     SELECT "
    xSql = xSql & "         明細設定F.明細項目ID "
    xSql = xSql & "       , 明細設定F.自由設定項目ﾌﾗｸﾞ "
    xSql = xSql & "       , 明細設定F.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD "
    xSql = xSql & "       , 明細設定F.ﾒﾆｭｰ部門CD "
    xSql = xSql & "       , 明細設定F.ﾒﾆｭｰCD "
    xSql = xSql & "       , 明細項目名称 項目名称 "
    xSql = xSql & "       , 明細設定F.単位名称"
    xSql = xSql & "       , null AS 数量"
    xSql = xSql & "       , 明細設定F.表示順"
    xSql = xSql & "       , 1 表示ﾌﾗｸﾞ"
    xSql = xSql & "     FROM M_営業日報_明細設定 明細設定F WITH(NOLOCK) "

    xSql = xSql & "     WHERE 明細設定F.企業CD = ? "
    xSql = xSql & "       AND 明細設定F.自由設定項目ﾌﾗｸﾞ = 1 "
    xSql = xSql & "       AND 明細設定F.ﾊﾟﾀｰﾝ使用開始日 <= ? "
    xSql = xSql & "       AND ? <= 明細設定F.ﾊﾟﾀｰﾝ使用終了日 "
    xSql = xSql & "       AND 明細設定F.表示期間開始日 <= ? "
    xSql = xSql & "       AND ? <= 明細設定F.表示期間終了日 "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, Numeric(8,0)
	Call xParameterList.AddVarchar(apdateUriageDate, 10)    '売上日, varchar(10)
	Call xParameterList.AddVarchar(apdateUriageDate, 10)    '売上日, varchar(10)
	Call xParameterList.AddVarchar(apdateUriageDate, 10)    '売上日, varchar(10)
	Call xParameterList.AddVarchar(apdateUriageDate, 10)    '売上日, varchar(10)

	If vGyotaiCd = 0 And vTenpoCd = 0 Then
    '企業設定
        xSql = xSql & "   AND 明細設定F.店舗CD = 0 "
        xSql = xSql & "   AND 明細設定F.業態CD = 0 "
    ElseIf vGyotaiCd = 0 Then
    '店舗設定
        xSql = xSql & "   AND 明細設定F.店舗CD = ? "
        Call xParameterList.AddNumeric(vTenpoCd, 4, 0)      '店舗CD, Numeric(4,0)
    ElseIf vTenpoCd = 0 Then
    '業態設定
        xSql = xSql & "   AND 明細設定F.業態CD = ? "
        Call xParameterList.AddNumeric(vGyotaiCd, 4, 0)      '業態CD, Numeric(4,0)
    End If
    xSql = xSql & " ) SubTable "
    xSql = xSql & " GROUP BY 明細項目ID "
    xSql = xSql & "        , 自由設定項目ﾌﾗｸﾞ "
    xSql = xSql & "        , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD "
    xSql = xSql & "        , ﾒﾆｭｰ部門CD "
    xSql = xSql & "        , ﾒﾆｭｰCD "
    xSql = xSql & "        , 単位名称"
    xSql = xSql & "        , 表示順"
    xSql = xSql & "        , 表示ﾌﾗｸﾞ"
    xSql = xSql & " ORDER BY 表示順"
    xSql = xSql & "        , CASE WHEN ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = 0 THEN 99999 ELSE ﾒﾆｭｰｸﾞﾙｰﾌﾟCD END "
    xSql = xSql & "        , CASE WHEN ﾒﾆｭｰ部門CD = 0 THEN 99999 ELSE ﾒﾆｭｰ部門CD END "
    xSql = xSql & "        , CASE WHEN ﾒﾆｭｰCD = '' THEN 'ZZZZZZZZZZZZZZ' ELSE ﾒﾆｭｰCD END "
    xSql = xSql & "        , MAX(項目名称) "
    xSql = xSql & "        , 単位名称 "

    Select Case cfMkArraySearchData_Param(xSql, xParameterList, apintUriageMeisaiInfoCnt, aparrUriageMeisaiInfo, "afGeUriageMeisaiInfo_MeisaiSetF(kensaku_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        Erase aparrUriageMeisaiInfo
    End Select

    Set xParameterList = Nothing
    afGeUriageMeisaiInfo_MeisaiSetF = True

End Function

Function afCompareCategoryData(ByVal vGyotaiCd, ByVal vTenpoCd)
'************************************************************************
'*  関数名      : Function afCompareCategoryData
'*  機能概要    : 明細Fと明細設定Fの差分チェック
'*  引数        : vrGyotaiCd:明細設定業態CD
'*              : vTenpoCd:明細設定店舗CD
'*  戻り値      : SQL_NG        異常終了
'*              : SQL_DATA_NONE データ無し
'*              : SQL_SUCCESS   データあり
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xSql
    Dim xParameterList

    Set xParameterList = New ParameterList


    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & " SELECT 企業CD "
    xSql = xSql & " FROM M_営業日報_明細設定 明細設定 WITH(NOLOCK) "
    xSql = xSql & " WHERE Not EXISTS( "
    xSql = xSql & "     SELECT * "
    xSql = xSql & "       FROM A_営業日報_明細F 明細F WITH(NOLOCK) "
    xSql = xSql & "      WHERE IsNull(明細F.項目名称, '') = IsNull(明細設定.明細項目名称, '')"
    xSql = xSql & "        AND IsNull(明細F.単位名称, '') =  IsNull(明細設定.単位名称, '') "
    xSql = xSql & "        AND 明細F.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = 明細設定.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xSql = xSql & "        AND 明細F.ﾒﾆｭｰ部門CD = 明細設定.ﾒﾆｭｰ部門CD"
	xSql = xSql & "        AND 明細F.ﾒﾆｭｰCD = 明細設定.ﾒﾆｭｰCD"
    xSql = xSql & "        AND 明細F.表示順 = 明細設定.表示順 "
    xSql = xSql & "        AND 明細F.自由設定項目ﾌﾗｸﾞ = 明細設定.自由設定項目ﾌﾗｸﾞ "
    xSql = xSql & "        AND 企業CD = ? "
    xSql = xSql & "        AND 店舗CD = ? "
    xSql = xSql & "        AND 売上日 = ? "
    xSql = xSql & "   ) "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, Numeric(8,0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD, Numeric(4,0)
	Call xParameterList.AddVarchar(apdateUriageDate, 10)    '売上日, varchar(10)

    xSql = xSql & "   AND 企業CD = ? "
    xSql = xSql & "   AND ﾊﾟﾀｰﾝ使用開始日 <= ? "
    xSql = xSql & "   AND ﾊﾟﾀｰﾝ使用終了日 >= ? "
    xSql = xSql & "   AND 表示期間開始日 <= ? "
    xSql = xSql & "   AND 表示期間終了日 >= ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, Numeric(8,0)
	Call xParameterList.AddVarchar(apdateUriageDate, 10)    '売上日, varchar(10)
	Call xParameterList.AddVarchar(apdateUriageDate, 10)    '売上日, varchar(10)
	Call xParameterList.AddVarchar(apdateUriageDate, 10)    '売上日, varchar(10)
	Call xParameterList.AddVarchar(apdateUriageDate, 10)    '売上日, varchar(10)
    If vGyotaiCd = 0 And vTenpoCd = 0 Then
    '企業設定
        xSql = xSql & "   AND 店舗CD = 0 "
        xSql = xSql & "   AND 業態CD = 0 "
    ElseIf vGyotaiCd = 0 Then
    '店舗設定
        xSql = xSql & "   AND 店舗CD = ? "
        Call xParameterList.AddNumeric(vTenpoCd, 4, 0)      '店舗CD, Numeric(4,0)
    ElseIf vTenpoCd = 0 Then
    '業態設定
        xSql = xSql & "   AND 業態CD = ? "
        Call xParameterList.AddNumeric(vGyotaiCd, 4, 0)      '業態CD, Numeric(4,0)
    End If

    xSql = xSql & " UNION "
    xSql = xSql & " SELECT 企業CD "
    xSql = xSql & "   FROM A_営業日報_明細F 明細F WITH(NOLOCK) "
    xSql = xSql & "  WHERE NOT EXISTS( "
    xSql = xSql & "     SELECT * "
    xSql = xSql & "       FROM M_営業日報_明細設定 明細設定 WITH(NOLOCK) "
    xSql = xSql & "      WHERE IsNull(明細F.項目名称, '') = IsNull(明細設定.明細項目名称, '')"
    xSql = xSql & "       AND IsNull(明細F.単位名称, '') =  IsNull(明細設定.単位名称, '') "
    xSql = xSql & "       AND 明細F.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = 明細設定.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xSql = xSql & "       AND 明細F.ﾒﾆｭｰ部門CD = 明細設定.ﾒﾆｭｰ部門CD"
	xSql = xSql & "       AND 明細F.ﾒﾆｭｰCD = 明細設定.ﾒﾆｭｰCD"
    xSql = xSql & "       AND 明細F.表示順 = 明細設定.表示順 "
    xSql = xSql & "       AND 明細F.自由設定項目ﾌﾗｸﾞ = 明細設定.自由設定項目ﾌﾗｸﾞ "
    xSql = xSql & "       AND 企業CD = ? "
    xSql = xSql & "       AND ﾊﾟﾀｰﾝ使用開始日 <= ? "
    xSql = xSql & "       AND ﾊﾟﾀｰﾝ使用終了日 >= ? "
    xSql = xSql & "       AND 表示期間開始日 <= ? "
    xSql = xSql & "       AND 表示期間終了日 >= ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, Numeric(8,0)
	Call xParameterList.AddVarchar(apdateUriageDate, 10)    '売上日, varchar(10)
	Call xParameterList.AddVarchar(apdateUriageDate, 10)    '売上日, varchar(10)
	Call xParameterList.AddVarchar(apdateUriageDate, 10)    '売上日, varchar(10)
	Call xParameterList.AddVarchar(apdateUriageDate, 10)    '売上日, varchar(10)

    If vGyotaiCd = 0 And vTenpoCd = 0 Then
    '企業設定
        xSql = xSql & "   AND 店舗CD = 0 "
        xSql = xSql & "   AND 業態CD = 0 "
    ElseIf vGyotaiCd = 0 Then
    '店舗設定
        xSql = xSql & "   AND 店舗CD = ? "
        Call xParameterList.AddNumeric(vTenpoCd, 4, 0)      '店舗CD, Numeric(4,0)
    ElseIf vTenpoCd = 0 Then
    '業態設定
        xSql = xSql & "   AND 業態CD = ? "
        Call xParameterList.AddNumeric(vGyotaiCd, 4, 0)      '業態CD, Numeric(4,0)
    End If

    xSql = xSql & "   ) "
    xSql = xSql & "   AND 企業CD = ? "
    xSql = xSql & "   AND 店舗CD = ? "
    xSql = xSql & "   AND 売上日 = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, Numeric(8,0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD, Numeric(4,0)
	Call xParameterList.AddVarchar(apdateUriageDate, 10)    '売上日, varchar(10)

    afCompareCategoryData = cfIsExistData_Param(xSql, xParameterList, "afCompareCategoryData(kensaku_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    
    Set xParameterList = Nothing
    
End Function


Function afGetCategoryInfo_JissekiKomoku_ColNum()
'************************************************************************
'*  関数名      : Function afGetCategoryInfo_JissekiKomoku_ColNum
'*  機能概要    : 売上情報部　実績項目列数取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTbl()

    afGetCategoryInfo_JissekiKomoku_ColNum = False
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & " SELECT 表示列項目数 "
    xSql = xSql & "   FROM M_営業日報_実績項目設定_列項目数 WITH(NOLOCK) "
    xSql = xSql & "  WHERE 企業CD = CASE WHEN EXISTS( "
    xSql = xSql & "                      SELECT * "
    xSql = xSql & "                        FROM M_営業日報_実績項目設定_列項目数 WITH(NOLOCK) "
    xSql = xSql & "                       WHERE 企業CD = ? "
    xSql = xSql & "                 ) THEN ? ELSE 0 END"
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)            '企業CD, Numeric(8,0)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)            '企業CD, Numeric(8,0)

    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetCategoryInfo_JissekiKomoku_ColNum(kensaku_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG, SQL_DATA_NONE
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_SUCCESS
        apintJissekiKomoku_ColNum = CInt(xTempTbl(0,0))
    End Select

    Set xParameterList = Nothing
    afGetCategoryInfo_JissekiKomoku_ColNum = True

End Function

Function afGetCategoryInfo_JissekiKomoku(ByVal vGategoryKbn)
'************************************************************************
'*  関数名      : Function afGetCategoryInfo_JissekiKomoku
'*  機能概要    : 売上情報部　カテゴリ情報(実績項目)取得
'*  引数        : vGategoryKbn   : ｶﾃｺﾞﾘ区分
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Const X_CON_JISEKI_KOMOKU_ID       = 0
    Const X_CON_JISEKI_KOMOKU_DISPNAME = 1
    Const X_CON_JISEKI_HYOJI_POSITION  = 2
    Const X_CON_JISEKI_SYUKEI_TANNI    = 3
    Const X_CON_JISEKI_HYOJI_TANNI     = 4
    Const X_CON_JISEKI_SHOSU           = 5
    Const X_CON_JISEKI_TABLE_NAME      = 6
    Const X_CON_JISEKI_KOMOKU_NAME     = 7
    Const X_CON_JISEKI_SETUMEI         = 8
    Const X_CON_JISEKI_KEISANSHIKI     = 9
    Const X_CON_JISEKI_DATACHANGEFLG   = 10
    Const X_CON_JISSEKI_YEARBEFORE_KBN = 11

    Dim xarrJissekiTbl()    '実績テーブル項目
    Dim xintJissekiTblCnt   '実績テーブル件数
    Dim xIdx
    Dim xblnInsert          '登録処理判断(True:登録処理、False:更新処理)
    Dim xMaxHyojiPosition   '最大表示位置
    'ﾃｰﾌﾞﾙ作成文字列
    Dim xKeepTableName      '保持用テーブル名(ブレイク判断時使用)
    Dim xKeepSyukeiKbn      '保持用集計単位(ブレイク時使用)
    Dim xKeepYearBeforeKbn  '保持用前年区分(ブレイク時使用)
    Dim xintTableCnt        'カンマ入力判断用カウント
    Dim xarrTable_Item()    '登録用ワークテーブル項目(0:ﾜｰｸﾃｰﾌﾞﾙ名称、1:項目名)
    Dim xstrKomokuName      '設定項目名(計算式)
    Dim xintKomokuID        '項目ID
    Dim xUriageFrom         '対象期間From
    Dim xUriageTo           '対象期間To
    Dim xUriageMonthCnt     '対象月の日数
    Dim xUriageMonthFrom    '対象月の開始日
    Dim xUriageMonthTo      '対象月の終了日
    Dim xintSyukeiYearBeforeIndex ' 集計単位・前年区分インデックス

    afGetCategoryInfo_JissekiKomoku = False
    xblnInsert = False
    xMaxHyojiPosition = 0

    '--------------------------------------------------------
    ' 対象となる実績表示項目取得
    '--------------------------------------------------------
    If Not afGetJissekiKomoku_Meisai(xarrJissekiTbl, xintJissekiTblCnt, vGategoryKbn) Then
        Exit Function
    End If

    If xintJissekiTblCnt = 0 Then
        afGetCategoryInfo_JissekiKomoku = True
        Exit Function
    End If

   ' ﾃｰﾌﾞﾙごとのｶｳﾝﾄを初期化
    xintTableCnt = 0

    'テーブル名・集計単位・前年区分を保持
    xKeepTableName     = xarrJissekiTbl(X_CON_JISEKI_TABLE_NAME, 0)
    xKeepSyukeiKbn     = CInt(xarrJissekiTbl(X_CON_JISEKI_SYUKEI_TANNI, 0))
    xKeepYearBeforeKbn = CInt(xarrJissekiTbl(X_CON_JISSEKI_YEARBEFORE_KBN, 0))
    ' 集計単位・前年区分判断
    Call asHandanSyukeiTani_YearBeforeKbn(xKeepSyukeiKbn, xKeepYearBeforeKbn, xUriageFrom, xUriageTo, xUriageMonthCnt, xUriageMonthFrom, xUriageMonthTo, xintSyukeiYearBeforeIndex)

    For xIdx = 0 To UBound(xarrJissekiTbl, 2)

      '【最大表示位置判断】
        If xMaxHyojiPosition < CInt(xarrJissekiTbl(X_CON_JISEKI_HYOJI_POSITION,xIdx)) Then
            xMaxHyojiPosition = CInt(xarrJissekiTbl(X_CON_JISEKI_HYOJI_POSITION,xIdx))
        End If
       '項目ID
       xintKomokuID = CInt(xarrJissekiTbl(X_CON_JISEKI_KOMOKU_ID, xIdx))

       If xKeepTableName <> xarrJissekiTbl(X_CON_JISEKI_TABLE_NAME,xIdx) _
           Or xKeepSyukeiKbn <> CInt(xarrJissekiTbl(X_CON_JISEKI_SYUKEI_TANNI,xIdx)) _
           Or xKeepYearBeforeKbn <> CInt(xarrJissekiTbl(X_CON_JISSEKI_YEARBEFORE_KBN,xIdx)) Then

           '--------------------------------------------------------
           ' ワークテーブル登録・更新処理
           '--------------------------------------------------------
           If Not afInsert_UpdateWk(vGategoryKbn, xblnInsert, xarrTable_Item, xKeepTableName, xKeepSyukeiKbn, xUriageFrom, xUriageTo) Then
               Exit Function
           End If

          ' ﾃｰﾌﾞﾙごとのｶｳﾝﾄを初期化
            xintTableCnt = 0

          ' 保持しているテーブル名・集計単位・前年区分変更
            xKeepTableName     = xarrJissekiTbl(X_CON_JISEKI_TABLE_NAME, xIdx)
            xKeepSyukeiKbn     = CInt(xarrJissekiTbl(X_CON_JISEKI_SYUKEI_TANNI, xIdx))
            xKeepYearBeforeKbn = CInt(xarrJissekiTbl(X_CON_JISSEKI_YEARBEFORE_KBN, xIdx))
          ' 集計単位・前年区分判断
            Call asHandanSyukeiTani_YearBeforeKbn(xKeepSyukeiKbn, xKeepYearBeforeKbn, xUriageFrom, xUriageTo, xUriageMonthCnt, xUriageMonthFrom, xUriageMonthTo, xintSyukeiYearBeforeIndex)

        End If

      '【ﾃﾞｰﾀ置換判断】
        If xarrJissekiTbl(X_CON_JISEKI_DATACHANGEFLG, xIdx) Then

            xstrKomokuName = xarrJissekiTbl(X_CON_JISEKI_KEISANSHIKI, xIdx)
            '--------------------------------------------------------
            '  損益基本マスタよりデータ取得(丸め区分)
            '--------------------------------------------------------
            If apintRoundKbn = "" Then
                If Not afGetRoundKbn() Then
                    Exit Function
                End If
            End If

            '--------------------------------------------------------
            ' 仕入(伝票合計金額)の取得・置換
            '--------------------------------------------------------
            If InStr(1,xstrKomokuName,"変換_伝票合計金額_店舗") > 0 Then
                If aparrJissekiJizenItem(xintSyukeiYearBeforeIndex,P_CON_DENPYOKINGAKU) = "" Then
                    If Not afGetShiireGokeiKingaku(xUriageFrom, xUriageTo, aparrJissekiJizenItem(xintSyukeiYearBeforeIndex,P_CON_DENPYOKINGAKU)) Then
                        Exit Function
                    End If
                    Call csOutputLogDebug("afGetCategoryInfo_JissekiKomoku(kensaku_vbs.asp)", "【変換】変換_伝票合計金額_店舗 (集計単位:" & xKeepSyukeiKbn & " 前年区分:" & xKeepYearBeforeKbn & ") ⇒ " & aparrJissekiJizenItem(xintSyukeiYearBeforeIndex,P_CON_DENPYOKINGAKU), apblnConst_DebugMode)
                End If
                xstrKomokuName = Replace(xstrKomokuName,"変換_伝票合計金額_店舗","(" & aparrJissekiJizenItem(xintSyukeiYearBeforeIndex,P_CON_DENPYOKINGAKU) & ")")
            End If

            '--------------------------------------------------------
            ' 人件費_勤怠の取得・置換
            '--------------------------------------------------------
            If InStr(1,xstrKomokuName,"変換_人件費_勤怠") > 0 Then
                If aparrJissekiJizenItem(xintSyukeiYearBeforeIndex,P_CON_JINKENHI_KINTAI) = "" Then
                    If Not afGetJinkenhi_Kintai(xUriageFrom, xUriageTo, aparrJissekiJizenItem(xintSyukeiYearBeforeIndex,P_CON_JINKENHI_KINTAI)) Then
                        Exit Function
                    End If
                    Call csOutputLogDebug("afGetCategoryInfo_JissekiKomoku(kensaku_vbs.asp)", "【変換】変換_人件費_勤怠 (集計単位:" & xKeepSyukeiKbn & " 前年区分:" & xKeepYearBeforeKbn & ") ⇒ " & aparrJissekiJizenItem(xintSyukeiYearBeforeIndex,P_CON_JINKENHI_KINTAI), apblnConst_DebugMode)
                End If
                xstrKomokuName = Replace(xstrKomokuName,"変換_人件費_勤怠","(" & aparrJissekiJizenItem(xintSyukeiYearBeforeIndex,P_CON_JINKENHI_KINTAI) & ")")

            End If

            '--------------------------------------------------------
            ' 人件費_経費実績の取得
            '--------------------------------------------------------
            If InStr(1,xstrKomokuName,"変換_人件費_経費実績") > 0 Then
                If aparrJissekiJizenItem(xintSyukeiYearBeforeIndex,P_CON_JINKENHI_JISSEKI) = "" Then
                    If Not afGetJinkenhi_KeihiJisseki(xUriageFrom, xUriageTo, aparrJissekiJizenItem(xintSyukeiYearBeforeIndex,P_CON_JINKENHI_JISSEKI)) Then
                        Exit Function
                    End If
                    Call csOutputLogDebug("afGetCategoryInfo_JissekiKomoku(kensaku_vbs.asp)", "【変換】変換_人件費_経費実績 (集計単位:" & xKeepSyukeiKbn & " 前年区分:" & xKeepYearBeforeKbn & ") ⇒ " & aparrJissekiJizenItem(xintSyukeiYearBeforeIndex,P_CON_JINKENHI_JISSEKI), apblnConst_DebugMode)
                End If
                xstrKomokuName = Replace(xstrKomokuName,"変換_人件費_経費実績","(" & aparrJissekiJizenItem(xintSyukeiYearBeforeIndex,P_CON_JINKENHI_JISSEKI) & ")")
            End If

            '--------------------------------------------------------
            ' 人件費_経費予算の取得
            '--------------------------------------------------------
            If InStr(1,xstrKomokuName,"変換_人件費_経費予算") > 0 Then
                If aparrJissekiJizenItem(xintSyukeiYearBeforeIndex,P_CON_JINKENHI_YOSAN) = ""  Then
                    If Not afGetJinkenhi_KeihiYosan(xUriageFrom, xUriageTo, xUriageMonthCnt, xUriageMonthFrom, xUriageMonthTo, xKeepSyukeiKbn, aparrJissekiJizenItem(xintSyukeiYearBeforeIndex,P_CON_JINKENHI_YOSAN)) Then
                        Exit Function
                    End If
                    Call csOutputLogDebug("afGetCategoryInfo_JissekiKomoku(kensaku_vbs.asp)", "【変換】変換_人件費_経費予算 (集計単位:" & xKeepSyukeiKbn & " 前年区分:" & xKeepYearBeforeKbn & ") ⇒ " & aparrJissekiJizenItem(xintSyukeiYearBeforeIndex,P_CON_JINKENHI_YOSAN), apblnConst_DebugMode)
                End If
                xstrKomokuName = Replace(xstrKomokuName,"変換_人件費_経費予算","(" & aparrJissekiJizenItem(xintSyukeiYearBeforeIndex,P_CON_JINKENHI_YOSAN) & ")")
            End If

            '--------------------------------------------------------
            ' 経費日単位_経費実績の取得
            '--------------------------------------------------------
            If InStr(1,xstrKomokuName,"変換_経費日単位_経費実績") > 0 Then
                If aparrJissekiJizenItem(xintSyukeiYearBeforeIndex,P_CON_KEIHIDAY_JISSEKI) = "" Then
                    If Not afGetKeihi_Day_KeihiJisseki(xUriageFrom, xUriageTo, aparrJissekiJizenItem(xintSyukeiYearBeforeIndex,P_CON_KEIHIDAY_JISSEKI)) Then
                        Exit Function
                    End If
                    Call csOutputLogDebug("afGetCategoryInfo_JissekiKomoku(kensaku_vbs.asp)", "【変換】変換_経費日単位_経費実績 (集計単位:" & xKeepSyukeiKbn & " 前年区分:" & xKeepYearBeforeKbn & ") ⇒ " & aparrJissekiJizenItem(xintSyukeiYearBeforeIndex,P_CON_KEIHIDAY_JISSEKI), apblnConst_DebugMode)
                End If
                xstrKomokuName = Replace(xstrKomokuName,"変換_経費日単位_経費実績","(" & aparrJissekiJizenItem(xintSyukeiYearBeforeIndex,P_CON_KEIHIDAY_JISSEKI) & ")")
            End If
            
            '--------------------------------------------------------
            ' 経費日割_経費実績の取得
            '--------------------------------------------------------
            If InStr(1,xstrKomokuName,"変換_経費日割_経費実績") > 0 Then
                If aparrJissekiJizenItem(xintSyukeiYearBeforeIndex,P_CON_KEIHIDAILYRATE_JISSEKI) = "" Then
                    If Not afGetKeihi_DailyRate_KeihiJisseki(xUriageFrom, xUriageTo, xUriageMonthCnt, xUriageMonthFrom, xUriageMonthTo, xKeepSyukeiKbn, aparrJissekiJizenItem(xintSyukeiYearBeforeIndex,P_CON_KEIHIDAILYRATE_JISSEKI)) Then
                        Exit Function
                    End If
                    Call csOutputLogDebug("afGetCategoryInfo_JissekiKomoku(kensaku_vbs.asp)", "【変換】変換_経費日割_経費実績 (集計単位:" & xKeepSyukeiKbn & " 前年区分:" & xKeepYearBeforeKbn & ") ⇒ " & aparrJissekiJizenItem(xintSyukeiYearBeforeIndex,P_CON_KEIHIDAILYRATE_JISSEKI), apblnConst_DebugMode)
                End If
                xstrKomokuName = Replace(xstrKomokuName,"変換_経費日割_経費実績","(" & aparrJissekiJizenItem(xintSyukeiYearBeforeIndex,P_CON_KEIHIDAILYRATE_JISSEKI) & ")")
            End If
            
            '--------------------------------------------------------
            ' 経費日単位_経費予算の取得
            '--------------------------------------------------------
            If InStr(1,xstrKomokuName,"変換_経費日単位_経費予算") > 0 Then
                If aparrJissekiJizenItem(xintSyukeiYearBeforeIndex,P_CON_KEIHIDAY_YOSAN) = "" Then
                    If Not afGetKeihi_Day_KeihiYosan(xUriageFrom, xUriageTo, xUriageMonthCnt, xUriageMonthFrom, xUriageMonthTo, xKeepSyukeiKbn, aparrJissekiJizenItem(xintSyukeiYearBeforeIndex,P_CON_KEIHIDAY_YOSAN)) Then
                        Exit Function
                    End If
                    Call csOutputLogDebug("afGetCategoryInfo_JissekiKomoku(kensaku_vbs.asp)", "【変換】変換_経費日単位_経費予算 (集計単位:" & xKeepSyukeiKbn & " 前年区分:" & xKeepYearBeforeKbn & ") ⇒ " & aparrJissekiJizenItem(xintSyukeiYearBeforeIndex,P_CON_KEIHIDAY_YOSAN), apblnConst_DebugMode)
                End If
                xstrKomokuName = Replace(xstrKomokuName,"変換_経費日単位_経費予算","(" & aparrJissekiJizenItem(xintSyukeiYearBeforeIndex,P_CON_KEIHIDAY_YOSAN) & ")")
            End If
            
            '--------------------------------------------------------
            ' 売上実績の取得
            '--------------------------------------------------------
            If InStr(1,xstrKomokuName,"変換_売上実績") > 0 Then
                If aparrJissekiJizenItem(xintSyukeiYearBeforeIndex,P_CON_URIAGE_JISSEKI) = "" Then
                    If Not afGetUriageJisseki(xKeepSyukeiKbn, aparrJissekiJizenItem(xintSyukeiYearBeforeIndex,P_CON_URIAGE_JISSEKI)) Then
                        Exit Function
                    End If
                    
                    Select Case xKeepSyukeiKbn
                        Case P_CON_SYUKEI_DAY
                      '【日別】
                        aparrJissekiJizenItem(P_CON_SYUKEI_DAY_THISYEAR,P_CON_URIAGE_JISSEKI) = aparrJissekiJizenItem(xintSyukeiYearBeforeIndex,P_CON_URIAGE_JISSEKI)
                        aparrJissekiJizenItem(P_CON_SYUKEI_DAY_SAMEDAY,P_CON_URIAGE_JISSEKI) = aparrJissekiJizenItem(xintSyukeiYearBeforeIndex,P_CON_URIAGE_JISSEKI)
                        aparrJissekiJizenItem(P_CON_SYUKEI_DAY_SAMEWEEK,P_CON_URIAGE_JISSEKI) = aparrJissekiJizenItem(xintSyukeiYearBeforeIndex,P_CON_URIAGE_JISSEKI)
                        Case P_CON_SYUKEI_WEEK
                      '【週別】
                        aparrJissekiJizenItem(P_CON_SYUKEI_WEEK_THISYEAR,P_CON_URIAGE_JISSEKI) = aparrJissekiJizenItem(xintSyukeiYearBeforeIndex,P_CON_URIAGE_JISSEKI)
                        aparrJissekiJizenItem(P_CON_SYUKEI_WEEK_SAMEDAY,P_CON_URIAGE_JISSEKI) = aparrJissekiJizenItem(xintSyukeiYearBeforeIndex,P_CON_URIAGE_JISSEKI)
                        aparrJissekiJizenItem(P_CON_SYUKEI_WEEK_SAMEWEEK,P_CON_URIAGE_JISSEKI) = aparrJissekiJizenItem(xintSyukeiYearBeforeIndex,P_CON_URIAGE_JISSEKI)
                        Case P_CON_SYUKEI_MONTH
                      '【月別】
                        aparrJissekiJizenItem(P_CON_SYUKEI_MONTH_THISYEAR,P_CON_URIAGE_JISSEKI) = aparrJissekiJizenItem(xintSyukeiYearBeforeIndex,P_CON_URIAGE_JISSEKI)
                        aparrJissekiJizenItem(P_CON_SYUKEI_MONTH_SAMEDAY,P_CON_URIAGE_JISSEKI) = aparrJissekiJizenItem(xintSyukeiYearBeforeIndex,P_CON_URIAGE_JISSEKI)
                        aparrJissekiJizenItem(P_CON_SYUKEI_MONTH_SAMEWEEK,P_CON_URIAGE_JISSEKI) = aparrJissekiJizenItem(xintSyukeiYearBeforeIndex,P_CON_URIAGE_JISSEKI)
                    End Select
                    Call csOutputLogDebug("afGetCategoryInfo_JissekiKomoku(kensaku_vbs.asp)", "【変換】変換_売上実績 (集計単位:" & xKeepSyukeiKbn & " 前年区分:" & xKeepYearBeforeKbn & ") ⇒ " & aparrJissekiJizenItem(xintSyukeiYearBeforeIndex,P_CON_URIAGE_JISSEKI), apblnConst_DebugMode)
                End If
                xstrKomokuName = Replace(xstrKomokuName,"変換_売上実績","(" & aparrJissekiJizenItem(xintSyukeiYearBeforeIndex,P_CON_URIAGE_JISSEKI) & ")")
            End If
            xstrKomokuName = Replace(xstrKomokuName,"変換_選択売上日_月初日","'" & apstrStartDay_Month & "'")
            xstrKomokuName = Replace(xstrKomokuName,"変換_選択売上日_月末日","'" & apstrEndDay_Month & "'")
            xstrKomokuName = Replace(xstrKomokuName,"変換_選択売上日","'" & apdateUriageDate & "'")

        Else
            If xarrJissekiTbl(X_CON_JISEKI_KEISANSHIKI, xIdx) <> "" Then
                '計算式あり
                xstrKomokuName = xarrJissekiTbl(X_CON_JISEKI_KEISANSHIKI, xIdx)
            Else
                '出力可能項目：項目名
                xstrKomokuName = xarrJissekiTbl(X_CON_JISEKI_KOMOKU_NAME, xIdx)
            End If
        End If

        '配列初期設定
        Redim Preserve xarrTable_Item(2,xintTableCnt)

        '--------------------------------------------------------
        ' 文字列作成
        '--------------------------------------------------------
        'ﾜｰｸﾃｰﾌﾞﾙ項目
        xarrTable_Item(0,xintTableCnt) = "WTA_営業日報_実績項目.実績項目表示内容_" & xarrJissekiTbl(X_CON_JISEKI_HYOJI_POSITION, xIdx)

        'ﾋﾞｭｰﾃｰﾌﾞﾙ項目
        If xarrJissekiTbl(X_CON_JISEKI_TABLE_NAME, xIdx) <> "" Then
        '参照テーブルあり
            xarrTable_Item(1,xintTableCnt)   = xstrKomokuName  & " AS 項目ID" & xintKomokuID
            '更新SQL用項目
            xarrTable_Item(2,xintTableCnt)   = "項目ID" & xintKomokuID
        Else
        '参照テーブルなし
            xarrTable_Item(1,xintTableCnt)   = xstrKomokuName
            '更新SQL用項目
            xarrTable_Item(2,xintTableCnt)   = xstrKomokuName
        End If

        xintTableCnt = xintTableCnt + 1

    Next

    '--------------------------------------------------------
    ' ワークテーブル登録・更新処理
    '--------------------------------------------------------
    If Not afInsert_UpdateWk(vGategoryKbn, xblnInsert, xarrTable_Item, xKeepTableName, xKeepSyukeiKbn, xUriageFrom, xUriageTo) Then
         Exit Function
    End If

    '--------------------------------------------------------
    ' 実績項目取得
    '--------------------------------------------------------
    If Not afGetJissekiKomokuDisp(vGategoryKbn, xMaxHyojiPosition) Then
        Exit Function
    End If

    afGetCategoryInfo_JissekiKomoku = True

End Function


Function afInsert_UpdateWk(ByVal vGategoryKbn, ByRef rblnInsert, ByVal varrTable_Item, ByVal vKeepTableName, ByVal vintSyukeTani, ByVal vUriageFrom, ByVal vUriageTo)
'************************************************************************
'*  関数名      : Function afInsert_UpdateWk
'*  機能概要    : ワークテーブルの登録・更新
'*  引数        : vGategoryKbn        : ｶﾃｺﾞﾘ区分
'*              : rblnInsert          : True：更新、False：登録
'*              : varrTable_Item      : 項目名配列
'*              : vKeepTableName      : 参照テーブル名
'*              : vintSyukeTani       : 集計区分
'*              : vUriageFrom         : 対象期間From
'*              : vUriageTo           : 対象期間To
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    afInsert_UpdateWk = False
    If Not rblnInsert Then
        '--------------------------------------------------------
        ' ワークテーブル登録
        '--------------------------------------------------------
        If Not afInsertWk(vGategoryKbn, varrTable_Item, vKeepTableName, vUriageFrom, vUriageTo, rblnInsert) Then
            Exit Function
        End If
    Else
        '--------------------------------------------------------
        ' ワークテーブル更新
        '--------------------------------------------------------
        If Not afUpdateWk(vGategoryKbn, varrTable_Item, vKeepTableName, vUriageFrom, vUriageTo) Then
           Exit Function
        End If

    End If

    afInsert_UpdateWk = True

End Function

Function afDeleteWk()
'************************************************************************
'*  関数名      : Function afDeleteWk
'*  機能概要    : ワークテーブルの削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt

    afDeleteWk = False
    Set xParameterList = New ParameterList

    'SQL文
    xSql = ""
    xSql = xSql & " DELETE FROM WTA_営業日報_実績項目 "
    xSql = xSql & "  WHERE SESSIONID = ? "
    xSql = xSql & "    AND 作成日時 = ? "
    xSql = xSql & "    AND ｻｰﾊﾞｰ名 = ? "
    xSql = xSql & "    AND 企業CD = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
	Call xParameterList.AddVarchar(cfGetServerName(), 20)           'サーバ名, varchar(19)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)              '企業CD, Numeric(8,0)

    'DELETE実行
    If Not cfExecSql_Param(xSql, xParameterList, xTempCnt, "afDeleteWk(kensaku_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
        Set xParameterList = Nothing
        Exit Function
    End If

    Set xParameterList = Nothing

    afDeleteWk = True

End Function


Function afInsertWk(ByVal vGategoryKbn, ByVal varrTable_Item, ByVal vKeepTableName, ByVal xUriageFrom, ByVal xUriageTo, ByRef rblnInsert)
'************************************************************************
'*  関数名      : Function afInsertWk
'*  機能概要    : ワークテーブルの登録
'*  引数        : vGategoryKbn        : ｶﾃｺﾞﾘ区分
'*              : varrTable_Item      : 項目名配列
'*              : vKeepTableName      : 参照テーブル名
'*              : xUriageFrom         : 対象期間From
'*              : xUriageTo           : 対象期間To
'*              : rblnInsert          : 登録判断(True：更新、False：登録)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xIdx

    afInsertWk = False
    Set xParameterList = New ParameterList

    'SQL文
    xSql = ""
    xSql = xSql & " INSERT INTO WTA_営業日報_実績項目 "
    xSql = xSql & "   ( "
    xSql = xSql & "     SESSIONID"
    xSql = xSql & "   , 作成日時"
    xSql = xSql & "   , ｻｰﾊﾞｰ名"
    xSql = xSql & "   , 企業CD"
    xSql = xSql & "   , ｶﾃｺﾞﾘ区分"
    For xIdx = 0 To Ubound(varrTable_Item,2)
        xSql = xSql & ", " & varrTable_Item(0,xIdx)
    Next
    xSql = xSql & "   )  "
    xSql = xSql & " SELECT "
    xSql = xSql & "       ? "
    xSql = xSql & "     , ? "
    xSql = xSql & "     , ? "
    xSql = xSql & "     , ? "
    xSql = xSql & "     , ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
	Call xParameterList.AddVarchar(cfGetServerName(), 20)           'サーバ名, varchar(19)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)              '企業CD, Numeric(8,0)
    Call xParameterList.AddNumeric(vGategoryKbn, 1, 0)              'ｶﾃｺﾞﾘ区分, Numeric(1,0)
    For xIdx = 0 To Ubound(varrTable_Item,2)
        xSql = xSql & ", " & varrTable_Item(1,xIdx)
    Next
    If vKeepTableName <> "" Then
        xSql = xSql & " FROM " & vKeepTableName & " AS VA参照ﾃｰﾌﾞﾙ "
        xSql = xSql & " WHERE VA参照ﾃｰﾌﾞﾙ.企業CD = ?"
        xSql = xSql & "   AND VA参照ﾃｰﾌﾞﾙ.店舗CD = ?"
        xSql = xSql & "   AND VA参照ﾃｰﾌﾞﾙ.売上日 BETWEEN ? AND ? "
        Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)                     '企業CD, Numeric(8,0)
        Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)                     '店舗CD, Numeric(4,0)
        Call xParameterList.AddVarchar(xUriageFrom, 10)                        '対象期間From, varchar(10)
        Call xParameterList.AddVarchar(xUriageTo, 10)                          '対象期間To, varchar(10)
    End If

    'INSERT実行
    If Not cfExecSql_Param(xSql, xParameterList, xTempCnt, "afInsertWk(kensaku_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
        Set xParameterList = Nothing
        Exit Function
    End If
    
    If xTempCnt > 0 Then
        rblnInsert = True
    End If
    
    Set xParameterList = Nothing

    afInsertWk = True

End Function

Function afUpdateWk(ByVal vGategoryKbn, ByVal varrTable_Item, ByVal vKeepTableName, ByVal xUriageFrom, ByVal xUriageTo)
'************************************************************************
'*  関数名      : Function afUpdateWk
'*  機能概要    : ワークテーブルの更新
'*  引数        : vGategoryKbn        : ｶﾃｺﾞﾘ区分
'*              : varrTable_Item      : 項目名配列
'*              : vKeepTableName      : 参照テーブル名
'*              : xUriageFrom         : 対象期間From
'*              : xUriageTo           : 対象期間To
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xIdx

    afUpdateWk = False
    Set xParameterList = New ParameterList

    'SQL文
    xSql = ""
    xSql = xSql & " UPDATE WTA_営業日報_実績項目 "
    xSql = xSql & " SET "
    For xIdx = 0 To Ubound(varrTable_Item,2)
        If xIdx <> 0 Then
            xSql = xSql & ", "
        End If
        xSql = xSql & varrTable_Item(0,xIdx) & " = " & varrTable_Item(2,xIdx)
    Next

    If vKeepTableName <> "" Then
        xSql = xSql & " FROM ( "
        xSql = xSql & "       SELECT "
        For xIdx = 0 To Ubound(varrTable_Item,2)
            If xIdx <> 0 Then
                xSql = xSql & ", "
            End If
            xSql = xSql & varrTable_Item(1,xIdx)
        Next

        xSql = xSql & "  FROM " & vKeepTableName & " AS VA参照ﾃｰﾌﾞﾙ "
        xSql = xSql & " WHERE VA参照ﾃｰﾌﾞﾙ.企業CD = ?"
        xSql = xSql & "   AND VA参照ﾃｰﾌﾞﾙ.店舗CD = ?"
        xSql = xSql & "   AND VA参照ﾃｰﾌﾞﾙ.売上日 BETWEEN ? AND ? "
        Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)              '企業CD, Numeric(8,0)
        Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)              '店舗CD, Numeric(4,0)
        Call xParameterList.AddVarchar(xUriageFrom, 10)                 '対象期間From, varchar(10)
        Call xParameterList.AddVarchar(xUriageTo, 10)                   '対象期間To, varchar(10)
        xSql = xSql & " ) SUBTABLE "
    End If
    xSql = xSql & " WHERE WTA_営業日報_実績項目.SESSIONID = ? "
    xSql = xSql & "   AND WTA_営業日報_実績項目.作成日時  = ? "
    xSql = xSql & "   AND WTA_営業日報_実績項目.ｻｰﾊﾞｰ名   = ? "
    xSql = xSql & "   AND WTA_営業日報_実績項目.企業CD    = ? "
    xSql = xSql & "   AND WTA_営業日報_実績項目.ｶﾃｺﾞﾘ区分 = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)           'サーバ名, varchar(19)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)              '企業CD, Numeric(8,0)
    Call xParameterList.AddNumeric(vGategoryKbn, 1, 0)              'ｶﾃｺﾞﾘ区分, Numeric(1,0)

    'UPDATE実行
    If Not cfExecSql_Param(xSql, xParameterList, xTempCnt, "afUpdateWk(kensaku_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
        Set xParameterList = Nothing
        Exit Function
    End If

    Set xParameterList = Nothing

    afUpdateWk = True

End Function


Function afGetJissekiKomoku_Meisai(ByRef rarrJissekiTbl, ByRef rintJissekiTblCnt,  ByVal vGategoryKbn)
'************************************************************************
'*  関数名      : Function afGetJissekiKomoku_Meisai
'*  機能概要    : 対象となる実績表示項目取得
'*  引数        : rarrJissekiTbl    : 実績項目格納配列
'*              : rintJissekiTblCnt : 実績項目件数
'*              : vGategoryKbn      : ｶﾃｺﾞﾘ区分
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xSql
    Dim xParameterList

    afGetJissekiKomoku_Meisai = False
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = xSql & ""
    xSql = xSql & " SELECT"
    xSql = xSql & "   M実績項目設定.項目ID"
    xSql = xSql & "   , M実績項目設定.実績項目表示名称"
    xSql = xSql & "   , M実績項目設定.表示位置"
    xSql = xSql & "   , MNT出力可能項目.集計単位"
    xSql = xSql & "   , MNT出力可能項目.表示単位"
    xSql = xSql & "   , MNT出力可能項目.小数点表示"
    xSql = xSql & "   , MNT出力可能項目.ﾃｰﾌﾞﾙ名"
    xSql = xSql & "   , MNT出力可能項目.項目名"
    xSql = xSql & "   , MNT出力可能項目.説明 "
    xSql = xSql & "   , MNT出力可能項目.計算式 "
    xSql = xSql & "   , MNT出力可能項目.ﾃﾞｰﾀ置換ﾌﾗｸﾞ "
    xSql = xSql & "   , MNT出力可能項目.前年区分 "
    xSql = xSql & " FROM M_営業日報_実績項目設定 M実績項目設定 WITH(NOLOCK) "
    xSql = xSql & "   INNER JOIN MNT_営業日報_実績項目_出力可能項目 MNT出力可能項目 "
    xSql = xSql & "     ON M実績項目設定.項目ID = MNT出力可能項目.項目ID "
    xSql = xSql & " WHERE M実績項目設定.企業CD = CASE WHEN EXISTS( "
    xSql = xSql & "                                   SELECT * "
    xSql = xSql & "                                     FROM M_営業日報_実績項目設定 WITH(NOLOCK) "
    xSql = xSql & "                                    WHERE M_営業日報_実績項目設定.企業CD = ? "
    xSql = xSql & "                                      AND M_営業日報_実績項目設定.ｶﾃｺﾞﾘ区分 = ?"
    xSql = xSql & "       ) THEN ? ELSE 0 END "
    xSql = xSql & "   AND M実績項目設定.ｶﾃｺﾞﾘ区分 = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)              '企業CD, Numeric(8,0)
    Call xParameterList.AddNumeric(vGategoryKbn, 1, 0)              'ｶﾃｺﾞﾘ区分, Numeric(1,0)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)              '企業CD, Numeric(8,0)
    Call xParameterList.AddNumeric(vGategoryKbn, 1, 0)              'ｶﾃｺﾞﾘ区分, Numeric(8,0)
    xSql = xSql & " ORDER BY"
    xSql = xSql & "     MNT出力可能項目.テーブル名"
    xSql = xSql & "   , MNT出力可能項目.集計単位"
    xSql = xSql & "   , MNT出力可能項目.前年区分"
    xSql = xSql & "   , M実績項目設定.項目ID"

    Select Case cfMkArraySearchData_Param(xSql, xParameterList, rintJissekiTblCnt, rarrJissekiTbl, "afGetJissekiKomoku_Meisai(kensaku_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        Erase rarrJissekiTbl
    End Select

    Set xParameterList = Nothing
    afGetJissekiKomoku_Meisai = True

End Function

Sub asHandanSyukeiTani_YearBeforeKbn(ByVal vKeepSyukeiKbn, ByVal vKeepYearBeforeKbn, ByRef rUriageFrom, ByRef rUriageTo, ByRef rUriageMonthCnt, ByRef rUriageMonthFrom, ByRef rUriageMonthTo, ByRef rintSyukeiYearBeforeIndex)
'************************************************************************
'*  関数名      : Sub asHandanSyukeiTani_YearBeforeKbn
'*  機能概要    : 集計単位・前年区分判断
'*  引数        : vKeepSyukeiKbn            : 集計単位
'*              : vKeepYearBeforeKbn        : 前年区分
'*              : rUriageFrom               : 対象期間From
'*              : rUriageTo                 : 対象期間To
'*              : rUriageMonthCnt           : 対象月の日数算出
'*              : rUriageMonthFrom          : 対象月の開始日
'*              : rUriageMonthTo            : 対象月の終了日
'*              : rintSyukeiYearBeforeIndex : 事前取得項目用Index
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xDayRange   '日付の間隔
    Dim xIdx
    Dim xstrGatsudo
    
    '--------------------------------------------------------
    ' 対象期間開始日・終了日算出
    '--------------------------------------------------------
    Select Case vKeepSyukeiKbn
    Case P_CON_SYUKEI_DAY
   '【日別】
        Select Case vKeepYearBeforeKbn
            Case 0
            '当年
                rUriageFrom = apdateUriageDate
                rUriageTo   = rUriageFrom
                rintSyukeiYearBeforeIndex = P_CON_SYUKEI_DAY_THISYEAR
            Case 1
            '去年同日
                rUriageFrom = DateAdd("yyyy", -1, apdateUriageDate)
                rUriageTo   = rUriageFrom
                rintSyukeiYearBeforeIndex = P_CON_SYUKEI_DAY_SAMEDAY
            Case 2
            '去年同曜日
                rUriageFrom = Dateadd("yyyy",-1 , apdateUriageDate)
                xDayRange=WeekDay(rUriageFrom)-WeekDay(apdateUriageDate)
                if Abs(xDayRange) < 4 then
                    rUriageFrom=DateAdd("d",-xDayRange,rUriageFrom)
                else
                    rUriageFrom=DateAdd("d",7-xDayRange,rUriageFrom)
                end if
                rUriageTo = rUriageFrom
                rintSyukeiYearBeforeIndex = P_CON_SYUKEI_DAY_SAMEWEEK
        End Select
    Case P_CON_SYUKEI_WEEK
  '【週別】
        Select Case vKeepYearBeforeKbn
            Case 0
            '当年
                rUriageFrom = apstrStartDay_Week
                rUriageTo   = apstrEndDay_Week
                rintSyukeiYearBeforeIndex = P_CON_SYUKEI_WEEK_THISYEAR
            Case 1
            '去年同日
                rUriageFrom = DateAdd("yyyy", -1, apstrStartDay_Week)
                rUriageTo   = DateAdd("d", 6, rUriageFrom)
                rintSyukeiYearBeforeIndex = P_CON_SYUKEI_WEEK_SAMEDAY
            Case 2
            '去年同曜日
                rUriageFrom = Dateadd("yyyy",-1 , apstrStartDay_Week)

                For xIdx = 0 To 6
                    If WeekDay(DateAdd("d",xIdx,rUriageFrom)) = WeekDay(apstrStartDay_Week) Then
                        '前年対象期間From 
                        rUriageFrom = DateAdd("d",xIdx,rUriageFrom)
                        Exit For
                    End If
                Next 

                rUriageTo = CStr(DateAdd("d", 6, rUriageFrom))
                rintSyukeiYearBeforeIndex = P_CON_SYUKEI_WEEK_SAMEWEEK
        End Select
    Case P_CON_SYUKEI_MONTH
  '【月別】
       '前年区分
        Select Case vKeepYearBeforeKbn
            Case 0
            '当年
                rUriageFrom = apstrStartDay_Month
                rUriageTo   = apstrEndDay_Month
                rintSyukeiYearBeforeIndex = P_CON_SYUKEI_MONTH_THISYEAR
            Case 1, 2
            '去年同日
                rUriageFrom = DateAdd("yyyy", -1, apstrStartDay_Month)
                rUriageTo   = DateAdd("d", -1, DateAdd("m", 1, rUriageFrom))
                rintSyukeiYearBeforeIndex = P_CON_SYUKEI_MONTH_SAMEDAY
        End Select
    End Select
    
    '--------------------------------------------------------
    ' 対象期間開始日の月開始終了日・日数算出
    '--------------------------------------------------------
    Call csGetGetudo(rUriageFrom, apintKessanDay, apintGatsudoFlg, xstrGatsudo)
    Call csGetGetudoDate(xstrGatsudo, apintKessanDay, apintGatsudoFlg, rUriageMonthFrom, rUriageMonthTo)
    rUriageMonthCnt = DateDiff("d",rUriageMonthFrom,rUriageMonthTo) + 1

End Sub


Function afGetRoundKbn()
'************************************************************************
'*  関数名      : Function afGetRoundKbn
'*  機能概要    : 損益基本マスタよりデータ取得(丸め区分)
'*  引数        :
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xSql
    Dim xParameterList

    afGetRoundKbn = False
    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & "      丸め区分 "
    xSql = xSql & "  FROM M_損益基本 WITH(NOLOCK) "
    xSql = xSql & " WHERE 企業CD = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, Numeric(8,0)

	'SQL実行
	Select Case cfGetSearchData_Param(xSql, xParameterList, apintRoundKbn, "afGetRoundKbn(kensak_vbs.asp)", apstrLogName, apblnConst_DebugMode)
		Case SQL_NG
		    Set xParameterList = Nothing
			Exit Function
		Case SQL_DATA_NONE
			'データが存在しない場合は「0:四捨五入」
			apintRoundKbn = 0
	End Select
    Set xParameterList = Nothing
	afGetRoundKbn = True

End Function

Function afGetShiireGokeiKingaku(ByVal vstrUriageFrom, ByVal vstrUriageTo, ByRef rJissekiJizenItem)
'************************************************************************
'*  関数名      : Function afGetShiireGokeiKingaku()
'*  機能概要    : 仕入(伝票合計金額)の取得
'*  引数        : vstrUriageFrom    : 算出対象開始日
'*              : vstrUriageTo      : 算出対象終了日
'*              : rJissekiJizenItem : 取得結果格納場所
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'*              : Rev 17.9.5 【保守対応】(20170810 返品伝票加算調査)返品伝票が加算されてしまうバグを修正 by 藤本
'************************************************************************

    Dim xSql
    Dim xParameterList

    afGetShiireGokeiKingaku = False
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & "   CASE WHEN (M_売上基本.分析金額 = 0 OR M_売上基本.分析金額 = 2) THEN "
    xSql = xSql & "           IsNull(SUM(CASE WHEN 伝票区分 = 1 "
    xSql = xSql & "                    THEN - (店舗伝票合計金額 + 店舗伝票外税消費税金額) "
    xSql = xSql & "                    ELSE    店舗伝票合計金額 + 店舗伝票外税消費税金額 END), 0) "
    xSql = xSql & "       ELSE  "
    xSql = xSql & "           IsNull(SUM(CASE WHEN 伝票区分 = 1 "
    xSql = xSql & "                    THEN - 店舗伝票合計金額"
    xSql = xSql & "                    ELSE   店舗伝票合計金額 END), 0)  "
    xSql = xSql & "       END AS 店舗伝票合計金額 "
    xSql = xSql & " FROM S_仕入伝票HF WITH(NOLOCK) "
    xSql = xSql & " LEFT JOIN M_売上基本 WITH(NOLOCK) "
    xSql = xSql & "        ON S_仕入伝票HF.企業CD = M_売上基本.企業CD  "
    xSql = xSql & " WHERE S_仕入伝票HF.企業CD = ? "
    xSql = xSql & "   AND S_仕入伝票HF.店舗CD = ? "
    xSql = xSql & "   AND S_仕入伝票HF.精算仕入日 BETWEEN ? AND ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, Numeric(8,0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
	Call xParameterList.AddVarchar(vstrUriageFrom, 10)      '売上日(算出対象開始日), varchar(10)
	Call xParameterList.AddVarchar(vstrUriageTo, 10)        '売上日(算出対象終了日), varchar(10)
    xSql = xSql & "   AND EXISTS( "
    xSql = xSql & "              SELECT * "
    xSql = xSql & "                FROM M_科目 WITH(NOLOCK) "
    xSql = xSql & "               WHERE M_科目.企業CD = S_仕入伝票HF.企業CD "
    xSql = xSql & "                 AND M_科目.科目CD = S_仕入伝票HF.科目CD "
    xSql = xSql & "                 AND M_科目.経費区分      = 0 "
    xSql = xSql & "            ) "
    xSql = xSql & " GROUP BY M_売上基本.分析金額 "
    Select Case cfGetSearchData_Param(xSql, xParameterList, rJissekiJizenItem, "afGetShiireGokeiKingaku(kensak_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        '店舗伝票合計金額
        rJissekiJizenItem = 0
    End Select

    Set xParameterList = Nothing
    afGetShiireGokeiKingaku = True

End Function



Function afGetJinkenhi_Kintai(ByVal vstrUriageFrom, ByVal vstrUriageTo, ByRef rJissekiJizenItem)
'************************************************************************
'*  関数名      : Function afGetJinkenhi_Kintai()
'*  機能概要    : 人件費_勤怠の取得
'*  引数        : vstrUriageFrom    : 算出対象開始日
'*              : vstrUriageTo      : 算出対象終了日
'*              : rJissekiJizenItem : 取得結果格納場所
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xSql
    Dim xParameterList

    afGetJinkenhi_Kintai = False
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & "   IsNull(SUM(人件費),0) "
    xSql = xSql & " FROM VB_日別実働時間_月給加算 WITH(NOLOCK) "
    xSql = xSql & " WHERE 企業CD = ? "
    xSql = xSql & "   AND 店舗CD = ? "
    xSql = xSql & "   AND 年月日 BETWEEN ? AND ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, Numeric(8,0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
	Call xParameterList.AddVarchar(vstrUriageFrom, 10)      '売上日(算出対象開始日), varchar(10)
	Call xParameterList.AddVarchar(vstrUriageTo, 10)        '売上日(算出対象終了日), varchar(10)

	Select Case cfGetSearchData_Param(xSql, xParameterList, rJissekiJizenItem, "afGetJinkenhi_Kintai(kensak_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        '人件費_勤怠
        rJissekiJizenItem = 0
    End Select

    Set xParameterList = Nothing
    afGetJinkenhi_Kintai = True

End Function



Function afGetJinkenhi_KeihiJisseki(ByVal vstrUriageFrom, ByVal vstrUriageTo, ByRef rJissekiJizenItem)
'************************************************************************
'*  関数名      : Function afGetJinkenhi_KeihiJisseki()
'*  機能概要    : 人件費_経費実績の取得
'*  引数        : vstrUriageFrom   : 算出対象開始日
'*              : vstrUriageTo     : 算出対象終了日
'*              : rJissekiJizenItem: 取得結果格納場所
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xSql
    Dim xParameterList

    afGetJinkenhi_KeihiJisseki = False
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "   SELECT "
    xSql = xSql & "          IsNull(SUM(F_経費実績F.実績金額),0) AS 人件費 "
    xSql = xSql & "     FROM F_経費実績F WITH(NOLOCK) "
    xSql = xSql & "    WHERE F_経費実績F.企業CD = ? "
    xSql = xSql & "      AND F_経費実績F.店舗CD = ? "
    xSql = xSql & " 	 AND F_経費実績F.年月日 BETWEEN ? AND ? "
    xSql = xSql & "      AND EXISTS( "
    xSql = xSql & "                 SELECT * "
    xSql = xSql & "                   FROM M_科目 WITH(NOLOCK) "
    xSql = xSql & "                  WHERE M_科目.企業CD = F_経費実績F.企業CD "
    xSql = xSql & "                    AND M_科目.科目CD = F_経費実績F.科目CD "
    xSql = xSql & "                    AND M_科目.経費区分      = 1 "
    xSql = xSql & "                    AND M_科目.人件費区分    = 1 "
    xSql = xSql & "               ) "

    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, Numeric(8,0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
	Call xParameterList.AddVarchar(vstrUriageFrom, 10)      '売上日(算出対象開始日), varchar(10)
	Call xParameterList.AddVarchar(vstrUriageTo, 10)        '売上日(算出対象終了日), varchar(10)

    Select Case cfGetSearchData_Param(xSql, xParameterList, rJissekiJizenItem, "afGetJinkenhi_KeihiJisseki(kensak_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        '人件費_経費実績
        rJissekiJizenItem = 0
    End Select

    Set xParameterList = Nothing
    afGetJinkenhi_KeihiJisseki = True

End Function

Function afGetJinkenhi_KeihiYosan(ByVal vstrUriageFrom, ByVal vstrUriageTo, ByVal vUriageMonthCnt, ByVal vUriageMonthFrom, ByVal vUriageMonthTo, ByVal vintSyukeTani, ByRef rJissekiJizenItem)
'************************************************************************
'*  関数名      : Function afGetJinkenhi_KeihiYosan()
'*  機能概要    : 人件費_経費予算の取得
'*  引数        : vstrUriageFrom    : 算出対象開始日
'*              : vstrUriageTo      : 算出対象終了日
'*              : vUriageMonthCnt   : 算出対象月の日数
'*              : vUriageMonthFrom  : 算出対象月の開始日
'*              : vUriageMonthTo    : 算出対象月の終了日
'*              ; vintSyukeTani     : 集計単位(1:日、2:週、3:月)
'*              : rJissekiJizenItem : 取得結果格納場所
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xSql
    Dim xParameterList
    '▼週別月跨ぎ用
    Dim xstrUriageFrom_NextMonth  '次月開始日
    Dim xstrUriageTo_NextMonth    '次月終了日
    Dim xTaishoNisuCnt_NextMonth  '次月日数
    Dim xWeek_ThisMonth           '今月対象日数
    Dim xWeek_EndMonth            '月末日数
    Dim xWeek_NextMonth           '次月対象日数

    afGetJinkenhi_KeihiYosan = False
    Set xParameterList = New ParameterList

    If vintSyukeTani = P_CON_SYUKEI_WEEK Then
   '週別の場合
        xstrUriageFrom_NextMonth = DateAdd("m", 1, vUriageMonthFrom)
        xstrUriageTo_NextMonth   = DateAdd("d", -1, DateAdd("m", 1, xstrUriageFrom_NextMonth))

        '対象期間を算出
        xTaishoNisuCnt_NextMonth = DateDiff("d",xstrUriageFrom_NextMonth,xstrUriageTo_NextMonth) + 1

        If Cstr(vstrUriageTo) < Cstr(vUriageMonthTo) Then
        '対象期間が月を跨がない
            xWeek_NextMonth = 0
            xWeek_EndMonth  = 0
            xWeek_ThisMonth = 7
        ElseIf Cstr(vstrUriageTo) = Cstr(vUriageMonthTo) Then
        '対象期間終了日=月末
            xWeek_NextMonth = 0
            xWeek_EndMonth  = 1
            xWeek_ThisMonth = 6
        Else
        '対象期間が月を跨ぐ
            xWeek_NextMonth = DateDiff("d",vUriageMonthTo,vstrUriageTo)
            xWeek_EndMonth  = 1
            xWeek_ThisMonth = DateDiff("d",vstrUriageFrom,vUriageMonthTo)
        End If
    End If

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "   SELECT "
    Select Case vintSyukeTani
    Case P_CON_SYUKEI_DAY
   '日別
	    If vstrUriageFrom = apstrEndDay_Month Then
    		'対象年月日＝【対象期間To】の場合
    		xSql = xSql & "           CASE WHEN SUM(F_経費予算F.予算金額) IS NULL THEN 0 "
    		xSql = xSql & "                ELSE SUM(F_経費予算F.予算金額) - ( "
    		Select Case CLng(apintRoundKbn)
    		Case 0
    			'四捨五入
    			xSql = xSql & "          ROUND(SUM(F_経費予算F.予算金額) / " & vUriageMonthCnt & ", 0, 0) "
    		Case 1
    			'切り上げ
    			xSql = xSql & "          CEILING(SUM(F_経費予算F.予算金額) / " & vUriageMonthCnt & ") "
    		Case 2
    			'切り捨て
    			xSql = xSql & "          ROUND(SUM(F_経費予算F.予算金額) / " & vUriageMonthCnt & ", 0, 1) "
    		End Select
    		xSql = xSql & "                  * " & vUriageMonthCnt - 1 & " ) END AS 人件費 "
    	Else
    	'対象年月日≠【対象期間To】の場合
    		xSql = xSql & "           CASE WHEN SUM(F_経費予算F.予算金額) IS NULL THEN 0 "
    		xSql = xSql & "                ELSE ( "
    		Select Case CLng(apintRoundKbn)
    		Case 0
    			'四捨五入
    			xSql = xSql & "          ROUND(SUM(F_経費予算F.予算金額) / " & vUriageMonthCnt & ", 0, 0) "
    		Case 1
    			'切り上げ
    			xSql = xSql & "          CEILING(SUM(F_経費予算F.予算金額) / " & vUriageMonthCnt & ") "
    		Case 2
    			'切り捨て
    			xSql = xSql & "          ROUND(SUM(F_経費予算F.予算金額) / " & vUriageMonthCnt & ", 0, 1) "
    		End Select
    		xSql = xSql & "           ) END AS 人件費 "
    	End If
    Case P_CON_SYUKEI_WEEK
   '週別
      '【今月】
    	xSql = xSql & "           CASE WHEN SUM(F_経費予算F.予算金額) IS NULL THEN 0 "
    	xSql = xSql & "                ELSE ( "
    	Select Case CLng(apintRoundKbn)
    	Case 0
    		'四捨五入
    		xSql = xSql & "          ROUND(SUM(F_経費予算F.予算金額) / " & vUriageMonthCnt & ", 0, 0) "
    	Case 1
    		'切り上げ
    		xSql = xSql & "          CEILING(SUM(F_経費予算F.予算金額) / " & vUriageMonthCnt & ") "
    	Case 2
    		'切り捨て
    		xSql = xSql & "          ROUND(SUM(F_経費予算F.予算金額) / " & vUriageMonthCnt & ", 0, 1) "
    	End Select
    	xSql = xSql & "           ) END * ? "
    	Call xParameterList.AddNumeric(xWeek_ThisMonth, 8, 0)             '今月日数-月末日数, Numeric(8,0)

      '【月末】
    	xSql = xSql & "         + CASE WHEN SUM(F_経費予算F.予算金額) IS NULL THEN 0 "
    	xSql = xSql & "                ELSE SUM(F_経費予算F.予算金額) - ( "
    	Select Case CLng(apintRoundKbn)
    	Case 0
    		'四捨五入
    		xSql = xSql & "          ROUND(SUM(F_経費予算F.予算金額) / " & vUriageMonthCnt & ", 0, 0) "
    	Case 1
    		'切り上げ
    		xSql = xSql & "          CEILING(SUM(F_経費予算F.予算金額) / " & vUriageMonthCnt & ") "
    	Case 2
    		'切り捨て
    		xSql = xSql & "          ROUND(SUM(F_経費予算F.予算金額) / " & vUriageMonthCnt & ", 0, 1) "
    	End Select
    	xSql = xSql & "                  * " & vUriageMonthCnt - 1 & " ) END * ? "
    	Call xParameterList.AddNumeric(xWeek_EndMonth, 8, 0)              '月末日数, Numeric(8,0)

      '【次月】
    	xSql = xSql & "        +  ("
    	xSql = xSql & "            SELECT CASE WHEN SUM(F_経費予算F.予算金額) IS NULL THEN 0 "
    	xSql = xSql & "                ELSE ( "
    	Select Case CLng(apintRoundKbn)
    	Case 0
    		'四捨五入
    		xSql = xSql & "          ROUND(SUM(F_経費予算F.予算金額) / " & xTaishoNisuCnt_NextMonth & ", 0, 0) "
    	Case 1
    		'切り上げ
    		xSql = xSql & "          CEILING(SUM(F_経費予算F.予算金額) / " & xTaishoNisuCnt_NextMonth & ") "
    	Case 2
    		'切り捨て
    		xSql = xSql & "          ROUND(SUM(F_経費予算F.予算金額) / " & xTaishoNisuCnt_NextMonth & ", 0, 1) "
    	End Select
    	xSql = xSql & "           ) END * ? AS 人件費 "
    	xSql = xSql & "           FROM F_経費予算F WITH(NOLOCK) "
    	xSql = xSql & "          WHERE F_経費予算F.企業CD = ? "
	    xSql = xSql & "            AND F_経費予算F.店舗CD = ? "
	    xSql = xSql & "            AND F_経費予算F.年月   = ? "
	    xSql = xSql & "            AND EXISTS ( "
	    xSql = xSql & "                 SELECT * "
	    xSql = xSql & "                   FROM M_科目 WITH(NOLOCK) "
	    xSql = xSql & "                  WHERE M_科目.企業CD = F_経費予算F.企業CD "
	    xSql = xSql & "                    AND M_科目.科目CD = F_経費予算F.科目CD "
	    xSql = xSql & "                    AND M_科目.経費区分      = 1 "
	    xSql = xSql & "                    AND M_科目.人件費区分    = 1 "
	    xSql = xSql & "               ) "
	    xSql = xSql & "           ) AS 次月  "
	    Call xParameterList.AddNumeric(xWeek_NextMonth, 8, 0)          '来月日数, Numeric(8,0)
	    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)             '企業CD, Numeric(8,0)
	    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)             '店舗CD, numeric(4, 0)
	    Call xParameterList.AddVarchar(Left(xstrUriageFrom_NextMonth,7), 7)   '売上日(算出対象開始日), varchar(7)
    Case P_CON_SYUKEI_MONTH
   '月別
        xSql = xSql & "    IsNull(SUM(F_経費予算F.予算金額),0) "
    End Select
	xSql = xSql & "     FROM F_経費予算F WITH(NOLOCK) "
	xSql = xSql & "    WHERE F_経費予算F.企業CD = ? "
	xSql = xSql & "      AND F_経費予算F.店舗CD = ? "
	xSql = xSql & " 	 AND F_経費予算F.年月   = ? "
	xSql = xSql & "      AND EXISTS ( "
	xSql = xSql & "                 SELECT * "
	xSql = xSql & "                   FROM M_科目 WITH(NOLOCK) "
	xSql = xSql & "                  WHERE M_科目.企業CD = F_経費予算F.企業CD "
	xSql = xSql & "                    AND M_科目.科目CD = F_経費予算F.科目CD "
	xSql = xSql & "                    AND M_科目.経費区分      = 1 "
	xSql = xSql & "                    AND M_科目.人件費区分    = 1 "
	xSql = xSql & "               ) "
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)             '企業CD, Numeric(8,0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)             '店舗CD, numeric(4, 0)
	Call xParameterList.AddVarchar(Left(vstrUriageFrom,7), 7)      '売上日(算出対象開始日), varchar(7)

    Select Case cfGetSearchData_Param(xSql, xParameterList, rJissekiJizenItem, "afGetJinkenhi_KeihiYosan(kensak_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
       rJissekiJizenItem = 0
    End Select

    Set xParameterList = Nothing
    afGetJinkenhi_KeihiYosan = True

End Function



Function afGetKeihi_Day_KeihiJisseki(ByVal vstrUriageFrom, ByVal vstrUriageTo, ByRef rJissekiJizenItem)
'************************************************************************
'*  関数名      : Function afGetKeihi_Day_KeihiJisseki()
'*  機能概要    : 経費日単位_経費実績の取得
'*  引数        : vstrUriageFrom   : 算出対象開始日
'*              : vstrUriageTo     : 算出対象終了日
'*              : rJissekiJizenItem: 取得結果格納場所
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xSql
    Dim xParameterList

    afGetKeihi_Day_KeihiJisseki = False
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & "   IsNull(SUM(SUBTABLE.実績金額), 0) AS 実績金額 "
    xSql = xSql & "   FROM ( "
    xSql = xSql & "          SELECT "
    xSql = xSql & "                SUM(CASE WHEN (M_売上基本.分析金額 = 0 OR M_売上基本.分析金額 = 2) THEN "
    xSql = xSql & "                                CASE WHEN S_仕入伝票HF.伝票区分 = 1 THEN -1 ELSE 1 END * "
    xSql = xSql & "                                      (S_仕入伝票HF.店舗伝票合計金額 + S_仕入伝票HF.店舗伝票外税消費税金額) "
    xSql = xSql & "                     ELSE  "
    xSql = xSql & "                                CASE WHEN S_仕入伝票HF.伝票区分 = 1 THEN -1 ELSE 1 END * "
    xSql = xSql & "                                      S_仕入伝票HF.店舗伝票合計金額 "
    xSql = xSql & "                     END) AS 実績金額 "
    xSql = xSql & "          FROM S_仕入伝票HF WITH(NOLOCK) "
    xSql = xSql & "           LEFT JOIN M_売上基本 WITH(NOLOCK)  "
    xSql = xSql & "             ON S_仕入伝票HF.企業CD = M_売上基本.企業CD  "
    xSql = xSql & "         WHERE S_仕入伝票HF.企業CD = ? "
    xSql = xSql & "           AND S_仕入伝票HF.店舗CD = ? "
    xSql = xSql & "        AND S_仕入伝票HF.精算仕入日 BETWEEN ? AND ? "
    xSql = xSql & "           AND EXISTS ( "
    xSql = xSql & "                      SELECT * "
    xSql = xSql & "                        FROM M_科目 WITH(NOLOCK) "
    xSql = xSql & "                       WHERE M_科目.企業CD = S_仕入伝票HF.企業CD "
    xSql = xSql & "                         AND M_科目.科目CD = S_仕入伝票HF.科目CD "
    xSql = xSql & "                         AND M_科目.経費区分      = 1 "
    xSql = xSql & "                         AND M_科目.人件費区分    = 0 "
    xSql = xSql & "                         AND M_科目.予算区分     <> 1 "
    xSql = xSql & "                    ) "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, Numeric(8,0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    Call xParameterList.AddVarchar(vstrUriageFrom, 10)      '売上日(算出対象開始日), varchar(10)
    Call xParameterList.AddVarchar(vstrUriageTo, 10)        '売上日(算出対象終了日), varchar(10)

    xSql = xSql & "        UNION ALL "
    xSql = xSql & "            SELECT "
    xSql = xSql & "                  SUM(F_経費実績F.実績金額) AS 実績金額 "
    xSql = xSql & "              FROM F_経費実績F WITH(NOLOCK) "
    xSql = xSql & "              WHERE F_経費実績F.企業CD = ? "
    xSql = xSql & "                AND F_経費実績F.店舗CD = ? "
    xSql = xSql & " 	           AND F_経費実績F.年月日 BETWEEN ? AND ?"
    xSql = xSql & "                AND EXISTS ( "
    xSql = xSql & "                          SELECT * "
    xSql = xSql & "                            FROM M_科目 WITH(NOLOCK) "
    xSql = xSql & "                           WHERE M_科目.企業CD = F_経費実績F.企業CD "
    xSql = xSql & "                             AND M_科目.科目CD = F_経費実績F.科目CD "
    xSql = xSql & "                             AND M_科目.経費区分      = 1 "
    xSql = xSql & "                             AND M_科目.人件費区分    = 0 "
    xSql = xSql & "                             AND M_科目.予算区分     <> 1 "
    xSql = xSql & "                        ) "
    xSql = xSql & "  ) SUBTABLE "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, Numeric(8,0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    Call xParameterList.AddVarchar(vstrUriageFrom, 10)      '売上日(算出対象開始日), varchar(10)
    Call xParameterList.AddVarchar(vstrUriageTo, 10)        '売上日(算出対象終了日), varchar(10)

    Select Case cfGetSearchData_Param(xSql, xParameterList, rJissekiJizenItem, "afGetKeihi_Day_KeihiJisseki(kensak_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        '経費日単位_経費実績
        rJissekiJizenItem = 0
    End Select

    Set xParameterList = Nothing
    afGetKeihi_Day_KeihiJisseki = True

End Function



Function afGetKeihi_DailyRate_KeihiJisseki(ByVal vstrUriageFrom, ByVal vstrUriageTo, ByVal vUriageMonthCnt, ByVal vUriageMonthFrom, ByVal vUriageMonthTo, ByVal vintSyukeTani, ByRef rJissekiJizenItem)
'************************************************************************
'*  関数名      : Function afGetKeihi_DailyRate_KeihiJisseki()
'*  機能概要    : 経費日割_経費実績の取得
'*  引数        : vstrUriageFrom   : 算出対象開始日
'*              : vstrUriageTo     : 算出対象終了日
'*              : vUriageMonthCnt  : 算出対象月の日数
'*              : vUriageMonthFrom : 算出対象月の開始日
'*              : vUriageMonthTo   : 算出対象月の終了日
'*              ; vintSyukeTani    : 集計単位(1:日、2:週、3:月)
'*              : rJissekiJizenItem: 取得結果格納場所
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xSql
    Dim xParameterList
    '▼週別月跨ぎ用
    Dim xstrUriageFrom_NextMonth  '次月開始日
    Dim xstrUriageTo_NextMonth    '次月終了日
    Dim xTaishoNisuCnt_NextMonth  '次月日数
    Dim xWeek_ThisMonth           '今月対象日数
    Dim xWeek_EndMonth            '月末日数
    Dim xWeek_NextMonth           '次月対象日数

    afGetKeihi_DailyRate_KeihiJisseki = False
    Set xParameterList = New ParameterList

    If vintSyukeTani = P_CON_SYUKEI_WEEK Then
   '週別の場合
        xstrUriageFrom_NextMonth = DateAdd("m", 1, vUriageMonthFrom)
        xstrUriageTo_NextMonth   = DateAdd("d", -1, DateAdd("m", 1, xstrUriageFrom_NextMonth))

        '対象期間を算出
        xTaishoNisuCnt_NextMonth = DateDiff("d",xstrUriageFrom_NextMonth,xstrUriageTo_NextMonth) + 1

        If Cstr(vstrUriageTo) < Cstr(vUriageMonthTo) Then
        '対象期間が月を跨がない
            xWeek_NextMonth = 0
            xWeek_EndMonth  = 0
            xWeek_ThisMonth = 7
        ElseIf Cstr(vstrUriageTo) = Cstr(vUriageMonthTo) Then
        '対象期間終了日=月末
            xWeek_NextMonth = 0
            xWeek_EndMonth  = 1
            xWeek_ThisMonth = 6
        Else
        '対象期間が月を跨ぐ
            xWeek_NextMonth = DateDiff("d",vUriageMonthTo,vstrUriageTo)
            xWeek_EndMonth  = 1
            xWeek_ThisMonth = DateDiff("d",vstrUriageFrom,vUriageMonthTo)
        End If
    End If

    'SQL文(表示用リスト取得)
    xSql = xSql & ""
    xSql = xSql & " SELECT "
    xSql = xSql & "   IsNull(SUM(MAIN.実績金額), 0) AS 実績金額 "
    xSql = xSql & "   FROM ( "
    xSql = xSql & "      SELECT "
    Select Case vintSyukeTani
    Case P_CON_SYUKEI_DAY
    '日
        If vstrUriageFrom = apstrEndDay_Month Then
        '対象年月日＝【対象期間To】の場合
            xSql = xSql & "           CASE WHEN SUM(SUBTABLE.実績金額) IS NULL THEN 0 "
            xSql = xSql & "                ELSE SUM(SUBTABLE.実績金額) - ( "
            Select Case CInt(apintRoundKbn)
            Case 0
                '四捨五入
                xSql = xSql & "            ROUND(SUM(SUBTABLE.実績金額) / " & vUriageMonthCnt & ", 0, 0) "
            Case 1
                '切り上げ
                xSql = xSql & "            CEILING(SUM(SUBTABLE.実績金額) / " & vUriageMonthCnt & ") "
            Case 2
                '切り捨て
                xSql = xSql & "            ROUND(SUM(SUBTABLE.実績金額) / " & vUriageMonthCnt & ", 0, 1) "
            End Select
            xSql = xSql & "                  * " & vUriageMonthCnt - 1 & " ) END AS 実績金額 "
        Else
        '対象年月日≠【対象期間To】の場合
            xSql = xSql & "           CASE WHEN SUM(SUBTABLE.実績金額) IS NULL THEN 0 "
            xSql = xSql & "                ELSE ( "
            Select Case CInt(apintRoundKbn)
            Case 0
                '四捨五入
                xSql = xSql & "            ROUND(SUM(SUBTABLE.実績金額) / " & vUriageMonthCnt & ", 0, 0) "
            Case 1
                '切り上げ
                xSql = xSql & "            CEILING(SUM(SUBTABLE.実績金額) / " & vUriageMonthCnt & ") "
            Case 2
                '切り捨て
                xSql = xSql & "            ROUND(SUM(SUBTABLE.実績金額) / " & vUriageMonthCnt & ", 0, 1) "
            End Select
            xSql = xSql & "              ) END AS 実績金額 "
        End If
    Case P_CON_SYUKEI_WEEK
    '週
      '【今月】
    	xSql = xSql & "           CASE WHEN SUM(SUBTABLE.実績金額) IS NULL THEN 0 "
        xSql = xSql & "                ELSE ( "
        Select Case CInt(apintRoundKbn)
            Case 0
                '四捨五入
                xSql = xSql & "            ROUND(SUM(SUBTABLE.実績金額) / " & vUriageMonthCnt & ", 0, 0) "
            Case 1
                '切り上げ
                xSql = xSql & "            CEILING(SUM(SUBTABLE.実績金額) / " & vUriageMonthCnt & ") "
            Case 2
                '切り捨て
                xSql = xSql & "            ROUND(SUM(SUBTABLE.実績金額) / " & vUriageMonthCnt & ", 0, 1) "
        End Select
        xSql = xSql & "              ) END * ? "
    	Call xParameterList.AddNumeric(xWeek_ThisMonth, 8, 0)             '今月日数-月末日数, Numeric(8,0)

      '【月末】
    	xSql = xSql & "         + CASE WHEN SUM(SUBTABLE.実績金額) IS NULL THEN 0 "
        xSql = xSql & "                ELSE SUM(SUBTABLE.実績金額) - ( "
        Select Case CInt(apintRoundKbn)
            Case 0
                '四捨五入
                xSql = xSql & "            ROUND(SUM(SUBTABLE.実績金額) / " & vUriageMonthCnt & ", 0, 0) "
            Case 1
                '切り上げ
                xSql = xSql & "            CEILING(SUM(SUBTABLE.実績金額) / " & vUriageMonthCnt & ") "
            Case 2
                '切り捨て
                xSql = xSql & "            ROUND(SUM(SUBTABLE.実績金額) / " & vUriageMonthCnt & ", 0, 1) "
        End Select
        xSql = xSql & "                  * " & vUriageMonthCnt - 1 & " ) END * ? AS 実績金額 "
    	Call xParameterList.AddNumeric(xWeek_EndMonth, 8, 0)              '月末日数, Numeric(8,0)
    Case P_CON_SYUKEI_MONTH
    '月
        xSql = xSql & "  IsNull(SUM(SUBTABLE.実績金額),0) 実績金額 "
    End Select

    xSql = xSql & "     FROM ( "
    xSql = xSql & "            SELECT "
    xSql = xSql & "                  SUM(CASE WHEN (M_売上基本.分析金額 = 0 OR M_売上基本.分析金額 = 2) THEN "
    xSql = xSql & "                                  CASE WHEN S_仕入伝票HF.伝票区分 = 1 THEN -1 ELSE 1 END * "
    xSql = xSql & "                                        (S_仕入伝票HF.店舗伝票合計金額 + S_仕入伝票HF.店舗伝票外税消費税金額) "
    xSql = xSql & "                       ELSE  "
    xSql = xSql & "                                  CASE WHEN S_仕入伝票HF.伝票区分 = 1 THEN -1 ELSE 1 END * "
    xSql = xSql & "                                        S_仕入伝票HF.店舗伝票合計金額 "
    xSql = xSql & "                       END) AS 実績金額 "
    xSql = xSql & "            FROM S_仕入伝票HF WITH(NOLOCK) "
    xSql = xSql & "             LEFT JOIN M_売上基本 WITH(NOLOCK) "
    xSql = xSql & "               ON S_仕入伝票HF.企業CD = M_売上基本.企業CD  "
    xSql = xSql & "           WHERE S_仕入伝票HF.企業CD     = ? "
    xSql = xSql & "             AND S_仕入伝票HF.店舗CD     = ? "
    xSql = xSql & " 	        AND S_仕入伝票HF.精算仕入日 BETWEEN ? AND ? "
    xSql = xSql & "             AND EXISTS ( "
    xSql = xSql & "                        SELECT * "
    xSql = xSql & "                          FROM M_科目 WITH(NOLOCK) "
    xSql = xSql & "                         WHERE M_科目.企業CD = S_仕入伝票HF.企業CD "
    xSql = xSql & "                           AND M_科目.科目CD = S_仕入伝票HF.科目CD "
    xSql = xSql & "                           AND M_科目.経費区分      = 1 "
    xSql = xSql & "                           AND M_科目.人件費区分    = 0 "
    xSql = xSql & "                           AND M_科目.予算区分      = 1 "
    xSql = xSql & "                      ) "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, Numeric(8,0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    Call xParameterList.AddVarchar(vUriageMonthFrom, 10) '算出対象月開始日, varchar(10)
    Call xParameterList.AddVarchar(vUriageMonthTo, 10)   '算出対象月終了日, varchar(10)

    xSql = xSql & "        UNION ALL "
    xSql = xSql & "            SELECT "
    xSql = xSql & "                  SUM(F_経費実績F.実績金額) AS 実績金額 "
    xSql = xSql & "              FROM F_経費実績F WITH(NOLOCK) "
    xSql = xSql & "              WHERE F_経費実績F.企業CD = ? "
    xSql = xSql & "                AND F_経費実績F.店舗CD = ? "
    xSql = xSql & " 	           AND F_経費実績F.年月日 BETWEEN ? AND ?"
    xSql = xSql & "                AND EXISTS ( "
    xSql = xSql & "                          SELECT * "
    xSql = xSql & "                            FROM M_科目 WITH(NOLOCK) "
    xSql = xSql & "                           WHERE M_科目.企業CD = F_経費実績F.企業CD "
    xSql = xSql & "                             AND M_科目.科目CD = F_経費実績F.科目CD "
    xSql = xSql & "                             AND M_科目.経費区分      = 1 "
    xSql = xSql & "                             AND M_科目.人件費区分    = 0 "
    xSql = xSql & "                             AND M_科目.予算区分      = 1 "
    xSql = xSql & "                        ) "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, Numeric(8,0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    Call xParameterList.AddVarchar(vUriageMonthFrom, 10) '算出対象月開始日, varchar(10)
    Call xParameterList.AddVarchar(vUriageMonthTo, 10)   '算出対象月終了日, varchar(10)
    xSql = xSql & "          ) AS SUBTABLE "

    If vintSyukeTani = P_CON_SYUKEI_WEEK And xWeek_NextMonth > 0 Then
    '週【次月】
        xSql = xSql & " UNION ALL "
        xSql = xSql & "   SELECT "

        xSql = xSql & "           CASE WHEN SUM(SUBTABLE_WEEK.実績金額) IS NULL THEN 0 "
        xSql = xSql & "                ELSE ( "
        Select Case CInt(apintRoundKbn)
            Case 0
                '四捨五入
                xSql = xSql & "            ROUND(SUM(SUBTABLE_WEEK.実績金額) / " & xTaishoNisuCnt_NextMonth & ", 0, 0) "
            Case 1
                '切り上げ
                xSql = xSql & "            CEILING(SUM(SUBTABLE_WEEK.実績金額) / " & xTaishoNisuCnt_NextMonth & ") "
            Case 2
                '切り捨て
                xSql = xSql & "            ROUND(SUM(SUBTABLE_WEEK.実績金額) / " & xTaishoNisuCnt_NextMonth & ", 0, 1) "
        End Select
        xSql = xSql & "              ) END * ? AS 実績金額 "
        Call xParameterList.AddNumeric(xWeek_NextMonth, 8, 0)          '来月日数, Numeric(8,0)
        xSql = xSql & "     FROM ( "
        xSql = xSql & "           "
        xSql = xSql & "            SELECT "
        xSql = xSql & "                  SUM(CASE WHEN (M_売上基本.分析金額 = 0 OR M_売上基本.分析金額 = 2) THEN "
        xSql = xSql & "                                  CASE WHEN S_仕入伝票HF.伝票区分 = 1 THEN -1 ELSE 1 END * "
        xSql = xSql & "                                        (S_仕入伝票HF.店舗伝票合計金額 + S_仕入伝票HF.店舗伝票外税消費税金額) "
        xSql = xSql & "                       ELSE  "
        xSql = xSql & "                                  CASE WHEN S_仕入伝票HF.伝票区分 = 1 THEN -1 ELSE 1 END * "
        xSql = xSql & "                                        S_仕入伝票HF.店舗伝票合計金額 "
        xSql = xSql & "                       END) AS 実績金額 "
        xSql = xSql & "            FROM S_仕入伝票HF WITH(NOLOCK) "
        xSql = xSql & "             LEFT JOIN M_売上基本 WITH(NOLOCK) "
        xSql = xSql & "               ON S_仕入伝票HF.企業CD = M_売上基本.企業CD  "
        xSql = xSql & "           WHERE S_仕入伝票HF.企業CD     = ? "
        xSql = xSql & "             AND S_仕入伝票HF.店舗CD     = ? "
        xSql = xSql & " 	        AND S_仕入伝票HF.精算仕入日 BETWEEN ? AND ? "
        xSql = xSql & "             AND EXISTS ( "
        xSql = xSql & "                        SELECT * "
        xSql = xSql & "                          FROM M_科目 WITH(NOLOCK) "
        xSql = xSql & "                         WHERE M_科目.企業CD = S_仕入伝票HF.企業CD "
        xSql = xSql & "                           AND M_科目.科目CD = S_仕入伝票HF.科目CD "
        xSql = xSql & "                           AND M_科目.経費区分      = 1 "
        xSql = xSql & "                           AND M_科目.人件費区分    = 0 "
        xSql = xSql & "                           AND M_科目.予算区分      = 1 "
        xSql = xSql & "                      ) "
        Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, Numeric(8,0)
        Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
        Call xParameterList.AddVarchar(xstrUriageFrom_NextMonth, 10) '算出対象月開始日, varchar(10)
        Call xParameterList.AddVarchar(xstrUriageTo_NextMonth, 10)   '算出対象月終了日, varchar(10)

        xSql = xSql & "        UNION ALL "
        xSql = xSql & "            SELECT "
        xSql = xSql & "                  SUM(F_経費実績F.実績金額) AS 実績金額 "
        xSql = xSql & "              FROM F_経費実績F WITH(NOLOCK) "
        xSql = xSql & "              WHERE F_経費実績F.企業CD = ? "
        xSql = xSql & "                AND F_経費実績F.店舗CD = ? "
        xSql = xSql & " 	           AND F_経費実績F.年月日 BETWEEN ? AND ?"
        xSql = xSql & "                AND EXISTS ( "
        xSql = xSql & "                          SELECT * "
        xSql = xSql & "                            FROM M_科目 WITH(NOLOCK) "
        xSql = xSql & "                           WHERE M_科目.企業CD = F_経費実績F.企業CD "
        xSql = xSql & "                             AND M_科目.科目CD = F_経費実績F.科目CD "
        xSql = xSql & "                             AND M_科目.経費区分      = 1 "
        xSql = xSql & "                             AND M_科目.人件費区分    = 0 "
        xSql = xSql & "                             AND M_科目.予算区分      = 1 "
        xSql = xSql & "                        ) "
        Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, Numeric(8,0)
        Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
        Call xParameterList.AddVarchar(xstrUriageFrom_NextMonth, 10) '算出対象月開始日, varchar(10)
        Call xParameterList.AddVarchar(xstrUriageTo_NextMonth, 10)   '算出対象月終了日, varchar(10)
        xSql = xSql & "          ) AS SUBTABLE_WEEK "
    End If
    xSql = xSql & " ) AS MAIN "

    Select Case cfGetSearchData_Param(xSql, xParameterList, rJissekiJizenItem, "afGetKeihi_DailyRate_KeihiJisseki(kensak_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        '経費日単位_経費実績
        rJissekiJizenItem = 0
    End Select

    Set xParameterList = Nothing
    afGetKeihi_DailyRate_KeihiJisseki = True

End Function




Function afGetKeihi_Day_KeihiYosan(ByVal vstrUriageFrom, ByVal vstrUriageTo, ByVal vUriageMonthCnt, ByVal vUriageMonthFrom, ByVal vUriageMonthTo, ByVal vintSyukeTani, ByRef rJissekiJizenItem)
'************************************************************************
'*  関数名      : Function afGetKeihi_Day_KeihiYosan()
'*  機能概要    : 経費日単位_経費予算の取得
'*  引数        : vstrUriageFrom   : 算出対象開始日
'*              : vstrUriageTo     : 算出対象終了日
'*              : vUriageMonthCnt  : 算出対象月の日数
'*              : vUriageMonthFrom : 算出対象月の開始日
'*              : vUriageMonthTo   : 算出対象月の終了日
'*              : vintSyukeTani    : 集計単位(1:日、2:週、3:月)
'*              : rJissekiJizenItem: 取得結果格納場所
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xSql
    Dim xParameterList

    '▼週別月跨ぎ用
    Dim xstrUriageFrom_NextMonth  '次月開始日
    Dim xstrUriageTo_NextMonth    '次月終了日
    Dim xTaishoNisuCnt_NextMonth  '次月日数
    Dim xWeek_ThisMonth           '今月対象日数
    Dim xWeek_EndMonth            '月末日数
    Dim xWeek_NextMonth           '次月対象日数
    
    afGetKeihi_Day_KeihiYosan = False
    Set xParameterList = New ParameterList

     If vintSyukeTani = P_CON_SYUKEI_WEEK Then
     '週別の場合
        xstrUriageFrom_NextMonth = DateAdd("m", 1, vUriageMonthFrom)
        xstrUriageTo_NextMonth   = DateAdd("d", -1, DateAdd("m", 1, xstrUriageFrom_NextMonth))

        '対象期間を算出
        xTaishoNisuCnt_NextMonth = DateDiff("d",xstrUriageFrom_NextMonth,xstrUriageTo_NextMonth) + 1

        If Cstr(vstrUriageTo) < Cstr(vUriageMonthTo) Then
        '対象期間が月を跨がない
            xWeek_NextMonth = 0
            xWeek_EndMonth  = 0
            xWeek_ThisMonth = 7
        ElseIf Cstr(vstrUriageTo) = Cstr(vUriageMonthTo) Then
        '対象期間終了日=月末
            xWeek_NextMonth = 0
            xWeek_EndMonth  = 1
            xWeek_ThisMonth = 6
        Else
        '対象期間が月を跨ぐ
            xWeek_NextMonth = DateDiff("d",vUriageMonthTo,vstrUriageTo)
            xWeek_EndMonth  = 1
            xWeek_ThisMonth = DateDiff("d",vstrUriageFrom,vUriageMonthTo)
        End If
    End If
    
    'SQL文(表示用リスト取得)
    xSql = xSql & "   SELECT "
	Select Case vintSyukeTani
	Case 1
	    If vstrUriageFrom = apstrEndDay_Month Then
    		'対象年月日＝【対象期間To】の場合
    		xSql = xSql & "          CASE WHEN SUM(F_経費予算F.予算金額) IS NULL THEN 0 "
    		xSql = xSql & "                ELSE SUM(F_経費予算F.予算金額) - ( "
    		Select Case CInt(apintRoundKbn)
    		Case 0
    			'四捨五入
    			xSql = xSql & "          ROUND(SUM(F_経費予算F.予算金額) / " & vUriageMonthCnt & ", 0, 0) "
    		Case 1
    			'切り上げ
    			xSql = xSql & "          CEILING(SUM(F_経費予算F.予算金額) / " & vUriageMonthCnt & ") "
    		Case 2
    			'切り捨て
    			xSql = xSql & "          ROUND(SUM(F_経費予算F.予算金額) / " & vUriageMonthCnt & ", 0, 1) "
    		End Select
    		xSql = xSql & "                  * " & vUriageMonthCnt - 1 & " ) END AS 予算金額 "
    	Else
    	'	'対象年月日≠【対象期間To】の場合
    		xSql = xSql & "          CASE WHEN SUM(F_経費予算F.予算金額) IS NULL THEN 0 "
    		xSql = xSql & "                ELSE ( "
    		Select Case CInt(apintRoundKbn)
    		Case 0
    			'四捨五入
    			xSql = xSql & "          ROUND(SUM(F_経費予算F.予算金額) / " & vUriageMonthCnt & ", 0, 0) "
    		Case 1
    			'切り上げ
    			xSql = xSql & "          CEILING(SUM(F_経費予算F.予算金額) / " & vUriageMonthCnt & ") "
    		Case 2
    			'切り捨て
    			xSql = xSql & "          ROUND(SUM(F_経費予算F.予算金額) / " & vUriageMonthCnt & ", 0, 1) "
    		End Select
    		xSql = xSql & "           ) END AS 予算金額 "
    	End If
    Case P_CON_SYUKEI_WEEK
   '週別
      '【今月】
    	xSql = xSql & "          CASE WHEN SUM(F_経費予算F.予算金額) IS NULL THEN 0 "
    	xSql = xSql & "                ELSE ( "
    	Select Case CInt(apintRoundKbn)
    	Case 0
    		'四捨五入
    		xSql = xSql & "          ROUND(SUM(F_経費予算F.予算金額) / " & vUriageMonthCnt & ", 0, 0) "
    	Case 1
    		'切り上げ
    		xSql = xSql & "          CEILING(SUM(F_経費予算F.予算金額) / " & vUriageMonthCnt & ") "
    	Case 2
    		'切り捨て
    		xSql = xSql & "          ROUND(SUM(F_経費予算F.予算金額) / " & vUriageMonthCnt & ", 0, 1) "
    	End Select
    	xSql = xSql & "           )  END * ? "
    	Call xParameterList.AddNumeric(xWeek_ThisMonth, 8, 0)             '今月日数-月末日数, Numeric(8,0)

      '【月末】
    	xSql = xSql & "         + CASE WHEN SUM(F_経費予算F.予算金額) IS NULL THEN 0 "
    	xSql = xSql & "                ELSE SUM(F_経費予算F.予算金額) - ( "
    	Select Case CInt(apintRoundKbn)
    	Case 0
    		'四捨五入
    		xSql = xSql & "          ROUND(SUM(F_経費予算F.予算金額) / " & vUriageMonthCnt & ", 0, 0) "
    	Case 1
    		'切り上げ
    		xSql = xSql & "          CEILING(SUM(F_経費予算F.予算金額) / " & vUriageMonthCnt & ") "
    	Case 2
    		'切り捨て
    		xSql = xSql & "          ROUND(SUM(F_経費予算F.予算金額) / " & vUriageMonthCnt & ", 0, 1) "
    	End Select
    	xSql = xSql & "                  * " & vUriageMonthCnt - 1 & " ) END * ? "
    	Call xParameterList.AddNumeric(xWeek_EndMonth, 8, 0)              '月末日数, Numeric(8,0)

      '【次月】
    	xSql = xSql & "        +  ("
    	xSql = xSql & "            SELECT CASE WHEN SUM(F_経費予算F.予算金額) IS NULL THEN 0 "
    	xSql = xSql & "                ELSE ( "
    	Select Case CLng(apintRoundKbn)
    	Case 0
    		'四捨五入
    		xSql = xSql & "          ROUND(SUM(F_経費予算F.予算金額) / " & xTaishoNisuCnt_NextMonth & ", 0, 0) "
    	Case 1
    		'切り上げ
    		xSql = xSql & "          CEILING(SUM(F_経費予算F.予算金額) / " & xTaishoNisuCnt_NextMonth & ") "
    	Case 2
    		'切り捨て
    		xSql = xSql & "          ROUND(SUM(F_経費予算F.予算金額) / " & xTaishoNisuCnt_NextMonth & ", 0, 1) "
    	End Select
    	xSql = xSql & "             ) END * ? AS 予算金額 "
    	xSql = xSql & "     FROM F_経費予算F WITH(NOLOCK) "
		xSql = xSql & "    WHERE F_経費予算F.企業CD = ? "
		xSql = xSql & "      AND F_経費予算F.店舗CD = ? "
		xSql = xSql & " 	 AND F_経費予算F.年月   = ? "
		xSql = xSql & "      AND EXISTS ( "
		xSql = xSql & "                 SELECT * "
		xSql = xSql & "                   FROM M_科目 WITH(NOLOCK) "
		xSql = xSql & "                  WHERE M_科目.企業CD = F_経費予算F.企業CD "
		xSql = xSql & "                    AND M_科目.科目CD = F_経費予算F.科目CD "
		xSql = xSql & "                    AND M_科目.経費区分      = 1 "
		xSql = xSql & "                    AND M_科目.人件費区分    = 0 "
	    xSql = xSql & "               ) "
	    xSql = xSql & "           ) AS 次月  "
	    Call xParameterList.AddNumeric(xWeek_NextMonth, 8, 0)          '来月日数, Numeric(8,0)
	    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)             '企業CD, Numeric(8,0)
	    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)             '店舗CD, numeric(4, 0)
	    Call xParameterList.AddVarchar(Left(xstrUriageFrom_NextMonth,7), 7)   '売上日(算出対象開始日), varchar(7)
    Case 3
        xSql = xSql & "    IsNull(SUM(F_経費予算F.予算金額),0) "
    End Select
	xSql = xSql & "     FROM F_経費予算F WITH(NOLOCK) "
	xSql = xSql & "    WHERE F_経費予算F.企業CD = ? "
	xSql = xSql & "      AND F_経費予算F.店舗CD = ? "
	xSql = xSql & " 	 AND F_経費予算F.年月   = ? "
	xSql = xSql & "      AND EXISTS ( "
	xSql = xSql & "                 SELECT * "
	xSql = xSql & "                   FROM M_科目 WITH(NOLOCK) "
	xSql = xSql & "                  WHERE M_科目.企業CD = F_経費予算F.企業CD "
	xSql = xSql & "                    AND M_科目.科目CD = F_経費予算F.科目CD "
	xSql = xSql & "                    AND M_科目.経費区分      = 1 "
	xSql = xSql & "                    AND M_科目.人件費区分    = 0 "
	xSql = xSql & "               ) "
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)             '企業CD, Numeric(8,0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)             '店舗CD, numeric(4, 0)
	Call xParameterList.AddVarchar(Left(vstrUriageFrom,7), 7)      '売上日(算出対象開始日), varchar(7)

    Select Case cfGetSearchData_Param(xSql, xParameterList, rJissekiJizenItem, "afGetKeihi_Day_KeihiYosan(kensak_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        '経費日単位_経費予算
        rJissekiJizenItem = 0
    End Select

    Set xParameterList = Nothing
    afGetKeihi_Day_KeihiYosan = True

End Function


Function afGetCategoryInfo_UriageMeisai()
'************************************************************************
'*  関数名      : Function afGetCategoryInfo_UriageMeisai
'*  機能概要    : 売上情報部　カテゴリ情報(売上明細)取得
'*  引数        : 
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xTenpoCd
    Dim xGyotaiCd

    afGetCategoryInfo_UriageMeisai = False 

    '--------------------------------------------------------
    ' カテゴリ項目存在チェック(明細設定F：企業設定、業態設定、店舗設定)
    '--------------------------------------------------------
    If Not afGetCategory_MeisaiSetteiF(xGyotaiCd, xTenpoCd) Then
        Exit Function
    End If
    
    '--------------------------------------------------------
    ' ヘッダーテーブル新規登録・更新チェック
    '--------------------------------------------------------
    Select Case afValidate_Exist_HeaderF()
    Case SQL_NG
        Exit Function
    Case SQL_DATA_NONE
        
        '--------------------------------------------------------
        ' カテゴリ項目を取得(明細設定F)
        ' ※取得件数：apintUriageMeisaiInfoCnt、格納配列：aparrUriageMeisaiInfo
        '--------------------------------------------------------
        If Not afGeUriageMeisaiInfo_MeisaiSetF(xGyotaiCd, xTenpoCd) Then
            Exit Function
        End If
    
    Case Else
        '--------------------------------------------------------
        ' カテゴリ項目を取得(明細F)
        ' ※取得件数：apintUriageMeisaiInfoCnt、格納配列：aparrUriageMeisaiInfo
        '--------------------------------------------------------
        If Not afGeUriageMeisaiInfo_MeisaiF() Then
            Exit Function
        End If

       '--------------------------------------------------------
       ' 明細Fと明細設定Fの差分チェック
       '--------------------------------------------------------
        Select Case afCompareCategoryData(xGyotaiCd, xTenpoCd)
        Case SQL_NG
            Exit Function
        Case SQL_DATA_NONE
            apblnCategoryDataFlg = False
        Case Else
            apblnCategoryDataFlg = True
        End Select
        
    End Select
    
    afGetCategoryInfo_UriageMeisai = True
    
End Function

Function afValidate_Exist_HeaderF()
'************************************************************************
'*  関数名      : Function afValidate_Exist_HeaderF
'*  機能概要    : ヘッダーテーブルの新規登録・更新チェック
'*  引数        : 無し
'*  戻り値      : SQL_NG        異常終了
'*              : SQL_DATA_NONE データ無し
'*              : SQL_SUCCESS   データあり
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xSql
    Dim xParameterList

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT * "
    xSql = xSql & "   FROM A_営業日報_ﾍｯﾀﾞｰF "
    xSql = xSql & " WHERE 企業CD = ? "
    xSql = xSql & "   AND 店舗CD = ? "
    xSql = xSql & "   AND 売上日 = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)          '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)          '店舗CD, numeric(4, 0)
    Call xParameterList.AddVarchar(apdateUriageDate, 10)        '売上日, varchar(10)

    afValidate_Exist_HeaderF = cfIsExistData_Param(xSql, xParameterList, "afValidate_Exist_HeaderF(kensaku_vbs.asp)", apstrLogName, apblnConst_DebugMode)

    Set xParameterList = Nothing

End Function

Function afGeUriageMeisaiInfo_MeisaiF()
'************************************************************************
'*  関数名      : Function afGeUriageMeisaiInfo_MeisaiF
'*  機能概要    : カテゴリ項目を取得(明細F)
'*  引数        : 
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    afGeUriageMeisaiInfo_MeisaiF = False 
    Set xParameterList = New ParameterList
    
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & "     明細項目ID "
    xSql = xSql & "   , 自由設定項目ﾌﾗｸﾞ "
    xSql = xSql & "   , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD "
    xSql = xSql & "   , ﾒﾆｭｰ部門CD "
    xSql = xSql & "   , ﾒﾆｭｰCD "
    xSql = xSql & "   , MAX(項目名称)"
    xSql = xSql & "   , 単位名称"
    xSql = xSql & "   , SUM(数量)"
    xSql = xSql & "   , 表示順"
    xSql = xSql & "   , 表示ﾌﾗｸﾞ"

    xSql = xSql & " FROM( "
    '【自由設定】以外
    xSql = xSql & "     SELECT"
    xSql = xSql & "         明細F.明細項目ID "
    xSql = xSql & "       , 明細F.自由設定項目ﾌﾗｸﾞ "
    xSql = xSql & "       , 明細F.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD "
    xSql = xSql & "       , 明細F.ﾒﾆｭｰ部門CD "
    xSql = xSql & "       , 明細F.ﾒﾆｭｰCD "
    xSql = xSql & "       , CASE WHEN 明細F.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD <> 0  "
    xSql = xSql & "         THEN IsNull(ﾒﾆｭｰF.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,'') "
    xSql = xSql & "         WHEN 明細F.ﾒﾆｭｰ部門CD <> 0 "
    xSql = xSql & "         THEN IsNull(ﾒﾆｭｰF.ﾒﾆｭｰ部門名称,'') "
    xSql = xSql & "         WHEN 明細F.ﾒﾆｭｰCD <> '' "
    xSql = xSql & "         THEN IsNull(ﾒﾆｭｰF.ﾒﾆｭｰ名称,'') "
    xSql = xSql & "         END 項目名称 "
    xSql = xSql & "       , 明細F.単位名称"
    xSql = xSql & "       , ﾒﾆｭｰF.数量 数量"
    xSql = xSql & "       , 明細F.表示順"
    xSql = xSql & "       , CASE WHEN ﾒﾆｭｰF.企業CD IS NULL THEN 0 ELSE 1 END 表示ﾌﾗｸﾞ"
    xSql = xSql & "     FROM A_営業日報_明細F 明細F WITH(NOLOCK) "
    xSql = xSql & "     LEFT JOIN A_日別ﾒﾆｭｰF ﾒﾆｭｰF WITH(NOLOCK) "
    xSql = xSql & "         ON 明細F.企業CD = ﾒﾆｭｰF.企業CD "
    xSql = xSql & "         AND 明細F.店舗CD = ﾒﾆｭｰF.店舗CD "
    xSql = xSql & "         AND 明細F.売上日 = ﾒﾆｭｰF.売上日 "
    xSql = xSql & "         AND 明細F.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = CASE WHEN 明細F.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = 0 THEN 0 ELSE ﾒﾆｭｰF.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD END "
    xSql = xSql & "         AND 明細F.ﾒﾆｭｰ部門CD = CASE WHEN 明細F.ﾒﾆｭｰ部門CD = 0 THEN 0 ELSE ﾒﾆｭｰF.ﾒﾆｭｰ部門CD END "
    xSql = xSql & "         AND 明細F.ﾒﾆｭｰCD = CASE WHEN 明細F.ﾒﾆｭｰCD = '' THEN '' ELSE ﾒﾆｭｰF.ﾒﾆｭｰCD END "
    xSql = xSql & "     WHERE 明細F.企業CD = ? "
    xSql = xSql & "       AND 明細F.店舗CD = ? "
    xSql = xSql & "       AND 明細F.売上日 = ?"
    xSql = xSql & "       AND 明細F.自由設定項目ﾌﾗｸﾞ = 0 "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, Numeric(8,0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD, Numeric(4,0)
	Call xParameterList.AddVarchar(apdateUriageDate, 10)    '売上日, varchar(10)
    
    xSql = xSql & " UNION ALL "
    '【自由設定】
    xSql = xSql & "     SELECT "
    xSql = xSql & "         明細F.明細項目ID "
    xSql = xSql & "       , 明細F.自由設定項目ﾌﾗｸﾞ "
    xSql = xSql & "       , 明細F.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD "
    xSql = xSql & "       , 明細F.ﾒﾆｭｰ部門CD "
    xSql = xSql & "       , 明細F.ﾒﾆｭｰCD "
    xSql = xSql & "       , 項目名称"
    xSql = xSql & "       , 明細F.単位名称"
    xSql = xSql & "       , 明細F.数量"
    xSql = xSql & "       , 明細F.表示順"
    xSql = xSql & "       , 1 表示ﾌﾗｸﾞ"
    xSql = xSql & "     FROM A_営業日報_明細F 明細F WITH(NOLOCK) "
    xSql = xSql & "     WHERE 明細F.企業CD = ? "
    xSql = xSql & "       AND 明細F.店舗CD = ? "
    xSql = xSql & "       AND 明細F.売上日 = ?"
    xSql = xSql & "       AND 明細F.自由設定項目ﾌﾗｸﾞ = 1 "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, Numeric(8,0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD, Numeric(4,0)
	Call xParameterList.AddVarchar(apdateUriageDate, 10)    '売上日, varchar(10)
    xSql = xSql & " ) SubTable "
    xSql = xSql & " GROUP BY 明細項目ID "
    xSql = xSql & "        , 自由設定項目ﾌﾗｸﾞ "
    xSql = xSql & "        , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD "
    xSql = xSql & "        , ﾒﾆｭｰ部門CD "
    xSql = xSql & "        , ﾒﾆｭｰCD "
    xSql = xSql & "        , 単位名称"
    xSql = xSql & "        , 表示順"
    xSql = xSql & "        , 表示ﾌﾗｸﾞ"
    xSql = xSql & " ORDER BY 表示順"
    xSql = xSql & "        , CASE WHEN ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = 0 THEN 99999 ELSE ﾒﾆｭｰｸﾞﾙｰﾌﾟCD END "
    xSql = xSql & "        , CASE WHEN ﾒﾆｭｰ部門CD = 0 THEN 99999 ELSE ﾒﾆｭｰ部門CD END "
    xSql = xSql & "        , CASE WHEN ﾒﾆｭｰCD = '' THEN 'ZZZZZZZZZZZZZZ' ELSE ﾒﾆｭｰCD END "
    xSql = xSql & "        , MAX(項目名称) "
    xSql = xSql & "        , 単位名称 "

    Select Case cfMkArraySearchData_Param(xSql, xParameterList, apintUriageMeisaiInfoCnt, aparrUriageMeisaiInfo, "afGeUriageMeisaiInfo_MeisaiF(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        Erase aparrUriageMeisaiInfo
    Case Else
        'SQL_SUCCESS
    End Select
    
    Set xParameterList = Nothing
    afGeUriageMeisaiInfo_MeisaiF = True
    
End Function

Function afGetUriageJisseki(ByVal vintSyukeiKbn, ByRef rJissekiJizenItem)
'************************************************************************
'*  関数名      : Function afGetUriageJisseki()
'*  機能概要    : 売上実績の取得
'*  引数        : vintSyukeiKbn   : 集計区分
'*              : rJissekiJizenItem: 取得結果格納場所
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xstrUriageFrom
    Dim xstrUriageTo
    
     Select Case vintSyukeiKbn
    Case P_CON_SYUKEI_DAY
   '【日別】
        xstrUriageFrom = apdateUriageDate
        xstrUriageTo   = xstrUriageFrom
    Case P_CON_SYUKEI_WEEK
  '【週別】
        xstrUriageFrom = apstrStartDay_Week
        xstrUriageTo   = apstrEndDay_Week
    Case P_CON_SYUKEI_MONTH
  '【月別】
        xstrUriageFrom = apstrStartDay_Month
        xstrUriageTo   = apstrEndDay_Month
    End Select

    afGetUriageJisseki = False
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & "   IsNull(SUM( "
    xSql = xSql & "     ( CASE 分析金額 "
    xSql = xSql & "         WHEN 0 THEN ISNULL(総売上, 0) + ISNULL(消費税, 0) "
    xSql = xSql & "         WHEN 1 THEN ISNULL(総売上, 0) "
    xSql = xSql & "         WHEN 2 THEN ISNULL(純売上, 0) + ISNULL(消費税, 0) "
    xSql = xSql & "         WHEN 3 THEN ISNULL(純売上, 0) "
    xSql = xSql & "         ELSE 0 "
    xSql = xSql & "         END"
    xSql = xSql & "     )), 0) AS 売上実績 "
    xSql = xSql & " FROM"
    xSql = xSql & "   A_日別売上F "
    xSql = xSql & "   LEFT JOIN M_売上基本 "
    xSql = xSql & "     ON A_日別売上F.企業CD = M_売上基本.企業CD "
    xSql = xSql & "   LEFT JOIN M_損益基本 "
    xSql = xSql & "     ON A_日別売上F.企業CD = M_損益基本.企業CD "
    xSql = xSql & " WHERE"
    xSql = xSql & "   A_日別売上F.企業CD = ? "
    xSql = xSql & "   AND A_日別売上F.店舗CD = ? "
    xSql = xSql & "   AND A_日別売上F.売上日 >= ? "
    xSql = xSql & "   AND A_日別売上F.売上日 <= ? "

    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, Numeric(8,0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
	Call xParameterList.AddVarchar(xstrUriageFrom, 10)      '売上日(算出対象開始日), varchar(10)
	Call xParameterList.AddVarchar(xstrUriageTo, 10)        '売上日(算出対象終了日), varchar(10)

    Select Case cfGetSearchData_Param(xSql, xParameterList, rJissekiJizenItem, "afGetUriageJisseki(kensak_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        '売上実績
        rJissekiJizenItem = 0
    End Select

    Set xParameterList = Nothing
    afGetUriageJisseki = True

End Function




Function afGetJissekiKomokuDisp(ByVal vGategoryKbn, ByVal vMaxHyojiPosition)
'************************************************************************
'*  関数名      : Function afGetJissekiKomokuDisp
'*  機能概要    : 実績項目：表示項目取得
'*  引数        : vGategoryKbn     : ｶﾃｺﾞﾘ区分
'*              : vMaxHyojiPosition: 最大表示位置
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xSql
    Dim xCnt
    Dim xParameterList
    Dim xarrJissekiTbl()
    Dim xIdx

    afGetJissekiKomokuDisp = False

    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = xSql & ""
    xSql = xSql & " SELECT"
    xSql = xSql & "     M_営業日報_実績項目設定.実績項目表示名称"
    xSql = xSql & "   , M_営業日報_実績項目設定.表示位置"
    xSql = xSql & "   , MNT出力可能項目.表示単位"
    xSql = xSql & "   , MNT出力可能項目.小数点表示"
    xSql = xSql & "   , MNT出力可能項目.説明 "
    xSql = xSql & "   , IsNull(Mﾒﾆｭｰ定義.遷移先LinkURL, '')"
    xSql = xSql & "   , IsNull(MNT_営業日報_実績項目_遷移.遷移先名称, '')"
    For xIdx = 1 To vMaxHyojiPosition
        xSql = xSql & "   , WTA_営業日報_実績項目.実績項目表示内容_" & xIdx
    Next
    xSql = xSql & " FROM M_営業日報_実績項目設定 "
    xSql = xSql & " INNER JOIN MNT_営業日報_実績項目_出力可能項目 MNT出力可能項目 "
    xSql = xSql & "         ON M_営業日報_実績項目設定.項目ID = MNT出力可能項目.項目ID "
    xSql = xSql & " LEFT JOIN WTA_営業日報_実績項目 "
    xSql = xSql & "   ON  WTA_営業日報_実績項目.SESSIONID = ? "
    xSql = xSql & "   AND WTA_営業日報_実績項目.作成日時 = ? "
    xSql = xSql & "   AND WTA_営業日報_実績項目.ｻｰﾊﾞｰ名 = ? "
    xSql = xSql & "   AND WTA_営業日報_実績項目.企業CD = ? "
    xSql = xSql & "   AND WTA_営業日報_実績項目.ｶﾃｺﾞﾘ区分 = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(cfGetServerName(), 20)           'サーバ名, varchar(19)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)              '企業CD, Numeric(8,0)
    Call xParameterList.AddNumeric(vGategoryKbn, 1, 0)              'ｶﾃｺﾞﾘ区分, Numeric(1,0)
    xSql = xSql & " LEFT JOIN MNT_営業日報_実績項目_遷移 "
    xSql = xSql & "        ON M_営業日報_実績項目設定.機能ID = MNT_営業日報_実績項目_遷移.機能ID "
    xSql = xSql & "       AND MNT_営業日報_実績項目_遷移.企業CD = CASE WHEN EXISTS( "
    xSql = xSql & "                  SELECT MNT_営業日報_実績項目_遷移.企業CD "
    xSql = xSql & "                    FROM MNT_営業日報_実績項目_遷移 "
    xSql = xSql & "                   WHERE MNT_営業日報_実績項目_遷移.企業CD = ?"
    xSql = xSql & "         ) THEN ? ELSE 0 END  "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)              '企業CD, Numeric(8,0)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)              '企業CD, Numeric(8,0)
    xSql = xSql & " LEFT JOIN ( "
    xSql = xSql & "           SELECT DISTINCT '../' + LinkURL AS 遷移先LinkURL "
	xSql = xSql & "             FROM M_ﾒﾆｭｰ定義 "
	xSql = xSql & "            WHERE ﾒﾆｭｰID in ( "
	xSql = xSql & "                  SELECT ﾒﾆｭｰ番号 "
	xSql = xSql & "                    FROM M_ﾒﾆｭｰ管理 "
	xSql = xSql & "                   WHERE 企業CD = ? "
	xSql = xSql & "                     AND ユーザID = ? ) "
	xSql = xSql & "                     AND GPID = ? "
	Call xParameterList.AddNumeric(Session("ComCD"), 8, 0)			            '企業CD, Numeric(8)
	Call xParameterList.AddVarchar(Session("LogonID") , 8)              	    'ユーザID, varchar(8)
	Call xParameterList.AddNumeric(Session("ComType"), 1, 0)			        'GPID, Numeric(1)

	xSql = xSql & "             AND NOT EXISTS ( "
	xSql = xSql & "                SELECT M_未使用PGﾒﾆｭｰ.ﾒﾆｭｰID "
	xSql = xSql & "                  FROM M_未使用PGﾒﾆｭｰ "
	xSql = xSql & "                 WHERE M_未使用PGﾒﾆｭｰ.企業CD = ? "
	xSql = xSql & "                   AND M_未使用PGﾒﾆｭｰ.ユーザID = ? "
	xSql = xSql & "                   AND M_未使用PGﾒﾆｭｰ.GPID = ? "
	xSql = xSql & "                   AND M_未使用PGﾒﾆｭｰ.表示ﾌﾗｸﾞ = 0 "
	xSql = xSql & "                   AND M_未使用PGﾒﾆｭｰ.LinkURL = M_ﾒﾆｭｰ定義.LinkURL "
	xSql = xSql & "                   AND M_未使用PGﾒﾆｭｰ.ﾒﾆｭｰID = M_ﾒﾆｭｰ定義.ﾒﾆｭｰID "
	xSql = xSql & "                  ) "
	Call xParameterList.AddNumeric(Session("ComCD"), 8, 0)			            '企業CD, Numeric(8)
	Call xParameterList.AddVarchar(Session("LogonID") , 8)              	    'ユーザID, varchar(8)
	Call xParameterList.AddNumeric(Session("ComType"), 1, 0)			        'GPID, Numeric(1)
    xSql = xSql & "        ) Mﾒﾆｭｰ定義 "
    xSql = xSql & "        ON Mﾒﾆｭｰ定義.遷移先LinkURL =  "
    If apintFcMode = G_CON_FC_MODE_SVR Then
        xSql = xSql & "  MNT_営業日報_実績項目_遷移.遷移先URL_svr "
    Else
        xSql = xSql & "  MNT_営業日報_実績項目_遷移.遷移先URL "
    End If
    
    xSql = xSql & " WHERE M_営業日報_実績項目設定.企業CD = CASE WHEN EXISTS( "
    xSql = xSql & "                                   SELECT * "
    xSql = xSql & "                                     FROM M_営業日報_実績項目設定 "
    xSql = xSql & "                                    WHERE M_営業日報_実績項目設定.企業CD = ? "
    xSql = xSql & "                                      AND M_営業日報_実績項目設定.ｶﾃｺﾞﾘ区分 = ?"
    xSql = xSql & "       ) THEN ? ELSE 0 END "
    xSql = xSql & "   AND M_営業日報_実績項目設定.ｶﾃｺﾞﾘ区分 = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)              '企業CD, Numeric(8,0)
    Call xParameterList.AddNumeric(vGategoryKbn, 1, 0)              'ｶﾃｺﾞﾘ区分, Numeric(1,0)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)              '企業CD, Numeric(8,0)
    Call xParameterList.AddNumeric(vGategoryKbn, 1, 0)              'ｶﾃｺﾞﾘ区分, Numeric(8,0)
    xSql = xSql & " ORDER BY M_営業日報_実績項目設定.表示位置"

    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xCnt, xarrJissekiTbl, "afGetJissekiKomokuDisp(kensaku_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        Erase xarrJissekiTbl
    Case Else
        Select Case vGategoryKbn
            Case 1
                aparrJissekiItem1Info   = xarrJissekiTbl
                apintJissekiItem1MaxCnt = vMaxHyojiPosition
                aparrJissekiItem1Cnt    = xCnt
            Case 2
                aparrJissekiItem2Info   = xarrJissekiTbl
                apintJissekiItem2MaxCnt = vMaxHyojiPosition
                aparrJissekiItem2Cnt    = xCnt
            Case 3
                aparrJissekiItem3Info   = xarrJissekiTbl
                apintJissekiItem3MaxCnt = vMaxHyojiPosition
                aparrJissekiItem3Cnt    = xCnt
        End Select
    End Select

    Set xParameterList = Nothing
    afGetJissekiKomokuDisp = True

End Function

Function afGetCommentInfo_Meisai(ByVal vSyokiFlg)
'************************************************************************
'*  関数名      : Function afGetCommentInfo_Meisai
'*  機能概要    : コメント情報部　明細取得取得
'*  引数        : vSyokiFlg: True;初期(検索実行押下時)、False:その他
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xSql
    Dim xParameterList

    afGetCommentInfo_Meisai = False
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = xSql & ""
    xSql = xSql & " SELECT"
    '▼明細
    xSql = xSql & "    ｺﾒﾝﾄ状況F.回答者企業CD"
    xSql = xSql & "   ,ｺﾒﾝﾄ状況F.回答者ﾕｰｻﾞID"
    xSql = xSql & "    , CASE WHEN ISNULL(M_ﾕｰｻﾞ_回答者.ﾕｰｻﾞ名, '') <> '' "
    xSql = xSql & "      THEN M_ﾕｰｻﾞ_回答者.ﾕｰｻﾞ名 "
    xSql = xSql & "      WHEN IsNull(M_ﾕｰｻﾞ_回答者.企業名称, '') <> '' "
    xSql = xSql & "      THEN M_ﾕｰｻﾞ_回答者.企業名称 + '　' + M_ﾕｰｻﾞ_回答者.店舗名称 "
    xSql = xSql & "      WHEN ISNULL(M_利用停止ﾕｰｻﾞ_回答者.ﾕｰｻﾞ名, '') <> '' "
    xSql = xSql & "      THEN M_利用停止ﾕｰｻﾞ_回答者.ﾕｰｻﾞ名 "
    xSql = xSql & "      ElSE M_利用停止ﾕｰｻﾞ_回答者.企業名称 + '　' + M_利用停止ﾕｰｻﾞ_回答者.店舗名称 "
    xSql = xSql & "      END 回答者名 "    
    xSql = xSql & "   , ｺﾒﾝﾄ状況F.日報入力者企業CD"
    xSql = xSql & "   , ｺﾒﾝﾄ状況F.日報入力者ﾕｰｻﾞID"
    xSql = xSql & "  , CASE WHEN ISNULL(M_ﾕｰｻﾞ_入力者.ﾕｰｻﾞ名, '') <> '' "
    xSql = xSql & "    THEN M_ﾕｰｻﾞ_入力者.ﾕｰｻﾞ名 "
    xSql = xSql & "    WHEN ISNULL(M_ﾕｰｻﾞ_入力者.企業名称, '') <> '' "
    xSql = xSql & "    THEN M_ﾕｰｻﾞ_入力者.企業名称 + '　' + M_ﾕｰｻﾞ_入力者.店舗名称 "
    xSql = xSql & "    WHEN ISNULL(M_利用停止ﾕｰｻﾞ_入力者.ﾕｰｻﾞ名, '') <> '' "
    xSql = xSql & "    THEN M_利用停止ﾕｰｻﾞ_入力者.ﾕｰｻﾞ名 "
    xSql = xSql & "    ELSE M_利用停止ﾕｰｻﾞ_入力者.企業名称 + '　' + M_利用停止ﾕｰｻﾞ_入力者.店舗名称 "
    xSql = xSql & "    END 日報入力者名"
    xSql = xSql & "   , ｺﾒﾝﾄ状況F.回答方向"
    xSql = xSql & "   , ｺﾒﾝﾄ状況F.確認状態"
    xSql = xSql & "   , ｺﾒﾝﾄ状況F.確認日時"
    xSql = xSql & "   , ｺﾒﾝﾄ状況F.回答状態"
    xSql = xSql & "   , ｺﾒﾝﾄ状況F.回答日時"
    xSql = xSql & "   , ｺﾒﾝﾄ状況F.要求日時"
    xSql = xSql & "   , ｺﾒﾝﾄ状況F.ｺﾒﾝﾄ"
    xSql = xSql & "   , ｺﾒﾝﾄ状況F.登録日時"
    '▼ヘッダー
    xSql = xSql & "   , MAXｺﾒﾝﾄ状況F.回答方向"
    xSql = xSql & "   , MAXｺﾒﾝﾄ状況F.日報入力者企業CD"
    xSql = xSql & "   , MAXｺﾒﾝﾄ状況F.日報入力者ﾕｰｻﾞID"
    xSql = xSql & "   , CASE WHEN ISNULL(M_ﾕｰｻﾞ_MAX入力者.ﾕｰｻﾞ名, '') <> '' "
    xSql = xSql & "     THEN M_ﾕｰｻﾞ_MAX入力者.ﾕｰｻﾞ名 "
    xSql = xSql & "     WHEN ISNULL(M_ﾕｰｻﾞ_MAX入力者.企業名称, '') <> '' "
    xSql = xSql & "     THEN M_ﾕｰｻﾞ_MAX入力者.企業名称 + '　' + M_ﾕｰｻﾞ_MAX入力者.店舗名称 "
    xSql = xSql & "     WHEN ISNULL(M_利用停止ﾕｰｻﾞ_MAX入力者.ﾕｰｻﾞ名, '') <> '' "
    xSql = xSql & "     THEN M_利用停止ﾕｰｻﾞ_MAX入力者.ﾕｰｻﾞ名 "
    xSql = xSql & "     ELSE M_利用停止ﾕｰｻﾞ_MAX入力者.企業名称 + '　' + M_利用停止ﾕｰｻﾞ_MAX入力者.店舗名称 "
    xSql = xSql & "     END"
    xSql = xSql & "   , MAXｺﾒﾝﾄ状況F.確認状態"
    xSql = xSql & "   , MAXｺﾒﾝﾄ状況F.確認日時"
    xSql = xSql & "   , MAXｺﾒﾝﾄ状況F.回答状態"
    xSql = xSql & "   , MAXｺﾒﾝﾄ状況F.回答日時"
    xSql = xSql & "   , MAXｺﾒﾝﾄ状況F.要求日時 "
    xSql = xSql & "   , MAXｺﾒﾝﾄ状況F.登録日時"

    xSql = xSql & " FROM A_営業日報_回答ｺﾒﾝﾄ状況F ｺﾒﾝﾄ状況F WITH(NOLOCK) "
    xSql = xSql & "   LEFT JOIN M_ﾕｰｻﾞ M_ﾕｰｻﾞ_回答者 WITH(NOLOCK) "
    xSql = xSql & "     ON M_ﾕｰｻﾞ_回答者.企業CD = ｺﾒﾝﾄ状況F.回答者企業CD "
    xSql = xSql & "     AND M_ﾕｰｻﾞ_回答者.ﾕｰｻﾞID = ｺﾒﾝﾄ状況F.回答者ﾕｰｻﾞID "
    xSql = xSql & "   LEFT JOIN M_利用停止ﾕｰｻﾞ M_利用停止ﾕｰｻﾞ_回答者 WITH(NOLOCK) "
    xSql = xSql & "     ON M_利用停止ﾕｰｻﾞ_回答者.企業CD = ｺﾒﾝﾄ状況F.回答者企業CD "
    xSql = xSql & "     AND M_利用停止ﾕｰｻﾞ_回答者.ﾕｰｻﾞID = ｺﾒﾝﾄ状況F.回答者ﾕｰｻﾞID "
    xSql = xSql & "   LEFT JOIN M_ﾕｰｻﾞ M_ﾕｰｻﾞ_入力者 WITH(NOLOCK) "
    xSql = xSql & "     ON M_ﾕｰｻﾞ_入力者.企業CD = ｺﾒﾝﾄ状況F.日報入力者企業CD "
    xSql = xSql & "     AND M_ﾕｰｻﾞ_入力者.ﾕｰｻﾞID = ｺﾒﾝﾄ状況F.日報入力者ﾕｰｻﾞID "
    xSql = xSql & "   LEFT JOIN M_利用停止ﾕｰｻﾞ M_利用停止ﾕｰｻﾞ_入力者 WITH(NOLOCK) "
    xSql = xSql & "     ON M_利用停止ﾕｰｻﾞ_入力者.企業CD = ｺﾒﾝﾄ状況F.日報入力者企業CD "
    xSql = xSql & "     AND M_利用停止ﾕｰｻﾞ_入力者.ﾕｰｻﾞID = ｺﾒﾝﾄ状況F.日報入力者ﾕｰｻﾞID "
    xSql = xSql & "   LEFT JOIN ( "
    xSql = xSql & "     SELECT ｺﾒﾝﾄ状況.* "
    xSql = xSql & "     FROM A_営業日報_回答ｺﾒﾝﾄ状況F ｺﾒﾝﾄ状況 WITH(NOLOCK) "
    xSql = xSql & "       INNER JOIN ( "
    xSql = xSql & "         SELECT"
    xSql = xSql & "             企業CD"
    xSql = xSql & "           , 店舗CD"
    xSql = xSql & "           , 売上日"
    xSql = xSql & "           , 回答者ﾕｰｻﾞID"
    xSql = xSql & "           , 回答者企業CD"
    xSql = xSql & "           , MAX(登録日時) 登録日時 "
    xSql = xSql & "         FROM A_営業日報_回答ｺﾒﾝﾄ状況F ｺﾒﾝﾄ状況F WITH(NOLOCK) "
    xSql = xSql & "         WHERE ｺﾒﾝﾄ状況F.企業CD = ? "
    xSql = xSql & "           AND ｺﾒﾝﾄ状況F.店舗CD = ? "
    xSql = xSql & "           AND ｺﾒﾝﾄ状況F.売上日 = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)                     '企業CD, Numeric(8,0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)                     '店舗CD, Numeric(4,0)
    Call xParameterList.AddVarchar(apdateUriageDate, 10)                   '売上日, varchar(10)
    xSql = xSql & "         GROUP BY"
    xSql = xSql & "           企業CD"
    xSql = xSql & "           , 店舗CD"
    xSql = xSql & "           , 売上日"
    xSql = xSql & "           , 回答者ﾕｰｻﾞID"
    xSql = xSql & "           , 回答者企業CD"
    xSql = xSql & "       ) MAX登録日時 "
    xSql = xSql & "         ON MAX登録日時.企業CD = ｺﾒﾝﾄ状況.企業CD "
    xSql = xSql & "         AND MAX登録日時.店舗CD = ｺﾒﾝﾄ状況.店舗CD "
    xSql = xSql & "         AND MAX登録日時.売上日 = ｺﾒﾝﾄ状況.売上日 "
    xSql = xSql & "         AND MAX登録日時.回答者ﾕｰｻﾞID = ｺﾒﾝﾄ状況.回答者ﾕｰｻﾞID "
    xSql = xSql & "         AND MAX登録日時.回答者企業CD = ｺﾒﾝﾄ状況.回答者企業CD "
    xSql = xSql & "         AND MAX登録日時.登録日時 = ｺﾒﾝﾄ状況.登録日時"
    xSql = xSql & "   ) MAXｺﾒﾝﾄ状況F "
    xSql = xSql & "     ON ｺﾒﾝﾄ状況F.企業CD = MAXｺﾒﾝﾄ状況F.企業CD "
    xSql = xSql & "     AND ｺﾒﾝﾄ状況F.店舗CD = MAXｺﾒﾝﾄ状況F.店舗CD "
    xSql = xSql & "     AND ｺﾒﾝﾄ状況F.売上日 = MAXｺﾒﾝﾄ状況F.売上日 "
    xSql = xSql & "     AND ｺﾒﾝﾄ状況F.回答者企業CD = MAXｺﾒﾝﾄ状況F.回答者企業CD "
    xSql = xSql & "     AND ｺﾒﾝﾄ状況F.回答者ﾕｰｻﾞID = MAXｺﾒﾝﾄ状況F.回答者ﾕｰｻﾞID "
    xSql = xSql & "    LEFT JOIN M_ﾕｰｻﾞ M_ﾕｰｻﾞ_MAX入力者 WITH(NOLOCK) "
    xSql = xSql & "     ON M_ﾕｰｻﾞ_MAX入力者.企業CD = MAXｺﾒﾝﾄ状況F.日報入力者企業CD "
    xSql = xSql & "     AND M_ﾕｰｻﾞ_MAX入力者.ﾕｰｻﾞID = MAXｺﾒﾝﾄ状況F.日報入力者ﾕｰｻﾞID "
    xSql = xSql & "    LEFT JOIN M_利用停止ﾕｰｻﾞ M_利用停止ﾕｰｻﾞ_MAX入力者 WITH(NOLOCK) "
    xSql = xSql & "     ON M_利用停止ﾕｰｻﾞ_MAX入力者.企業CD = MAXｺﾒﾝﾄ状況F.日報入力者企業CD "
    xSql = xSql & "     AND M_利用停止ﾕｰｻﾞ_MAX入力者.ﾕｰｻﾞID = MAXｺﾒﾝﾄ状況F.日報入力者ﾕｰｻﾞID "
    xSql = xSql & " WHERE ｺﾒﾝﾄ状況F.企業CD = ? "
    xSql = xSql & "   AND ｺﾒﾝﾄ状況F.店舗CD = ? "
    xSql = xSql & "   AND ｺﾒﾝﾄ状況F.売上日 = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)                     '企業CD, Numeric(8,0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)                     '店舗CD, Numeric(4,0)
    Call xParameterList.AddVarchar(apdateUriageDate, 10)                   '売上日, varchar(10)
    Select Case apintJotaiShiborikomi
        Case P_CON_JOTAI_SHIBORIKOMI_MIKAITO_ONLY
            xSql = xSql & "   AND MAXｺﾒﾝﾄ状況F.回答状態 = 0 "
            xSql = xSql & "   AND MAXｺﾒﾝﾄ状況F.確認状態 = 1 "
        Case P_CON_JOTAI_SHIBORIKOMI_KAITOZUMI_ONLY
            xSql = xSql & "   AND MAXｺﾒﾝﾄ状況F.回答日時 <> ''"
        Case P_CON_JOTAI_SHIBORIKOMI_MIKAKUNIN_ONLY
            xSql = xSql & "   AND MAXｺﾒﾝﾄ状況F.確認状態 = 0 "
    End Select

    xSql = xSql & " GROUP BY"
    '▼明細
    xSql = xSql & "     ｺﾒﾝﾄ状況F.回答者企業CD"
    xSql = xSql & "   , ｺﾒﾝﾄ状況F.回答者ﾕｰｻﾞID"
    xSql = xSql & "   , M_ﾕｰｻﾞ_回答者.ﾕｰｻﾞ名"
    xSql = xSql & "   , M_ﾕｰｻﾞ_回答者.企業名称"
    xSql = xSql & "   , M_ﾕｰｻﾞ_回答者.店舗名称"
    xSql = xSql & "   , M_利用停止ﾕｰｻﾞ_回答者.ﾕｰｻﾞ名"
    xSql = xSql & "   , M_利用停止ﾕｰｻﾞ_回答者.企業名称"
    xSql = xSql & "   , M_利用停止ﾕｰｻﾞ_回答者.店舗名称"
    xSql = xSql & "   , ｺﾒﾝﾄ状況F.日報入力者企業CD"
    xSql = xSql & "   , ｺﾒﾝﾄ状況F.日報入力者ﾕｰｻﾞID"
    xSql = xSql & "   , M_ﾕｰｻﾞ_入力者.ﾕｰｻﾞ名"
    xSql = xSql & "   , M_ﾕｰｻﾞ_入力者.企業名称"
    xSql = xSql & "   , M_ﾕｰｻﾞ_入力者.店舗名称"
    xSql = xSql & "   , M_利用停止ﾕｰｻﾞ_入力者.ﾕｰｻﾞ名"
    xSql = xSql & "   , M_利用停止ﾕｰｻﾞ_入力者.企業名称"
    xSql = xSql & "   , M_利用停止ﾕｰｻﾞ_入力者.店舗名称"
    xSql = xSql & "   , ｺﾒﾝﾄ状況F.回答方向"
    xSql = xSql & "   , ｺﾒﾝﾄ状況F.確認状態"
    xSql = xSql & "   , ｺﾒﾝﾄ状況F.確認日時"
    xSql = xSql & "   , ｺﾒﾝﾄ状況F.回答状態"
    xSql = xSql & "   , ｺﾒﾝﾄ状況F.回答日時"
    xSql = xSql & "   , ｺﾒﾝﾄ状況F.要求日時"
    xSql = xSql & "   , ｺﾒﾝﾄ状況F.ｺﾒﾝﾄ"
    xSql = xSql & "   , ｺﾒﾝﾄ状況F.登録日時"
    '▼ヘッダー
    xSql = xSql & "   , MAXｺﾒﾝﾄ状況F.回答方向"
    xSql = xSql & "   , MAXｺﾒﾝﾄ状況F.日報入力者企業CD"
    xSql = xSql & "   , MAXｺﾒﾝﾄ状況F.日報入力者ﾕｰｻﾞID"
    xSql = xSql & "   , M_ﾕｰｻﾞ_MAX入力者.ﾕｰｻﾞ名"
    xSql = xSql & "   , M_ﾕｰｻﾞ_MAX入力者.企業名称"
    xSql = xSql & "   , M_ﾕｰｻﾞ_MAX入力者.店舗名称"
    xSql = xSql & "   , M_利用停止ﾕｰｻﾞ_MAX入力者.ﾕｰｻﾞ名"
    xSql = xSql & "   , M_利用停止ﾕｰｻﾞ_MAX入力者.企業名称"
    xSql = xSql & "   , M_利用停止ﾕｰｻﾞ_MAX入力者.店舗名称"
    xSql = xSql & "   , MAXｺﾒﾝﾄ状況F.確認状態"
    xSql = xSql & "   , MAXｺﾒﾝﾄ状況F.確認日時"
    xSql = xSql & "   , MAXｺﾒﾝﾄ状況F.回答状態"
    xSql = xSql & "   , MAXｺﾒﾝﾄ状況F.回答日時"
    xSql = xSql & "   , MAXｺﾒﾝﾄ状況F.要求日時 "
    xSql = xSql & "   , MAXｺﾒﾝﾄ状況F.登録日時"
    xSql = xSql & " ORDER BY"
    xSql = xSql & "     ｺﾒﾝﾄ状況F.回答者ﾕｰｻﾞID"
    xSql = xSql & "   , ｺﾒﾝﾄ状況F.登録日時"

    Select Case cfMkArraySearchData_Param(xSql, xParameterList, apintCommentInfoInsertCnt, apintCommentInfoInsert, "afGetCommentInfo_Meisai(kensaku_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        Erase apintCommentInfoInsert
        apintCommentInfoInsertCnt = 0
        If vSyokiFlg Then
            apblnKaitoSyokiFlg = False
        Else
            '再読みの際は、絞りこみセレクトボックスは表示するため。
            apblnKaitoSyokiFlg = True
        End If
    Case Else
        apblnKaitoSyokiFlg = True
    End Select

    Set xParameterList = Nothing
    afGetCommentInfo_Meisai = True

End Function

Function afGetCommentInfo_Kengen(ByVal vKigyoCD, ByVal vUserID)
'************************************************************************
'*  関数名      : Function afGetCommentInfo_Kengen
'*  機能概要    : コメント情報部　回答者権限取得
'*  引数        : vKigyoCD      : 企業CD
'*              : vUserID       : ﾕｰｻﾞID
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************
    Dim xSql
    Dim xParameterList

    afGetCommentInfo_Kengen = False
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & " SELECT DISTINCT "
    xSql = xSql & "       SUBTABLE.企業CD "  '回答者企業CD
    xSql = xSql & "     , SUBTABLE.ﾕｰｻﾞID "  '回答者ﾕｰｻﾞID
    xSql = xSql & "     , CASE WHEN ISNULL(M_ﾕｰｻﾞ.ﾕｰｻﾞ名, '') = '' "    '回答者名
    xSql = xSql & "       THEN M_ﾕｰｻﾞ.企業名称 + '　' + M_ﾕｰｻﾞ.店舗名称 "
    xSql = xSql & "       ELSE M_ﾕｰｻﾞ.ﾕｰｻﾞ名 "
    xSql = xSql & "       END 回答者名 "
    xSql = xSql & "     , SUBTABLE.権限項目設定明細区分 "
    xSql = xSql & "     , CASE WHEN ISNULL(A_営業日報_回答ｺﾒﾝﾄ状況F.企業CD,0) <> 0 THEN 1 ELSE 0 END "

    xSql = xSql & " FROM( "
    '▼ﾕｰｻﾞID設定・店舗指定
    xSql = xSql & "    SELECT Mﾌﾟﾛｸﾞﾗﾑ権限_初期.企業CD"
    xSql = xSql & "         , Mﾌﾟﾛｸﾞﾗﾑ権限_初期.ﾕｰｻﾞID "
    xSql = xSql & "         , Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限項目設定明細区分 "
    xSql = xSql & "      FROM M_ﾌﾟﾛｸﾞﾗﾑ権限 Mﾌﾟﾛｸﾞﾗﾑ権限_初期 WITH(NOLOCK) "
    xSql = xSql & "     WHERE Mﾌﾟﾛｸﾞﾗﾑ権限_初期.ﾌﾟﾛｸﾞﾗﾑID = 'tafb30' "
    xSql = xSql & "       AND Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限項目設定区分 = ? "
    Call xParameterList.AddNumeric(P_CON_KENGENSET_KAITO_KAKUNIN, 1, 0)	'権限項目設定区分…Numeric(1, 0)
    xSql = xSql & "       AND ISNULL(Mﾌﾟﾛｸﾞﾗﾑ権限_初期.ﾕｰｻﾞID, '') <> '' "
    xSql = xSql & "       AND Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限対象企業CD = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)               '企業CD, numeric(8,0)
    xSql = xSql & "       AND Mﾌﾟﾛｸﾞﾗﾑ権限_初期.参照店舗区分 = 9 "
    xSql = xSql & "       AND Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限対象店舗CD = ? "
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)               '店舗CD, numeric(4,0)
    xSql = xSql & "       AND EXISTS( "
    xSql = xSql & "         SELECT 企業CD "
    xSql = xSql & "           FROM M_ﾌﾟﾛｸﾞﾗﾑ権限 Mﾌﾟﾛｸﾞﾗﾑ権限_回答者 "
    xSql = xSql & "          WHERE Mﾌﾟﾛｸﾞﾗﾑ権限_回答者.ﾌﾟﾛｸﾞﾗﾑID = Mﾌﾟﾛｸﾞﾗﾑ権限_初期.ﾌﾟﾛｸﾞﾗﾑID "
    xSql = xSql & "            AND Mﾌﾟﾛｸﾞﾗﾑ権限_回答者.権限項目設定明細区分 = Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限項目設定区分 "
    xSql = xSql & "            AND Mﾌﾟﾛｸﾞﾗﾑ権限_回答者.企業CD = Mﾌﾟﾛｸﾞﾗﾑ権限_初期.企業CD "
    xSql = xSql & "            AND Mﾌﾟﾛｸﾞﾗﾑ権限_回答者.ﾕｰｻﾞID = Mﾌﾟﾛｸﾞﾗﾑ権限_初期.ﾕｰｻﾞID "
    xSql = xSql & "            AND Mﾌﾟﾛｸﾞﾗﾑ権限_回答者.権限対象企業CD = Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限対象企業CD "
    xSql = xSql & "            AND Mﾌﾟﾛｸﾞﾗﾑ権限_回答者.権限ｸﾞﾙｰﾌﾟCD = Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限ｸﾞﾙｰﾌﾟCD"
    xSql = xSql & "       ) "

    If vKigyoCD <> "" And vUserID <> "" Then
        xSql = xSql & "        AND Mﾌﾟﾛｸﾞﾗﾑ権限_初期.企業CD = ? "
        xSql = xSql & "        AND Mﾌﾟﾛｸﾞﾗﾑ権限_初期.ﾕｰｻﾞID = ? "
        Call xParameterList.AddNumeric(vKigyoCD, 8, 0)               '企業CD, numeric(8,0)
        Call xParameterList.AddVarchar(vUserID, 8)                   'ﾕｰｻﾞID, varchar(8)
    End If
    
   '▼ﾕｰｻﾞID設定・全店
    xSql = xSql & "   UNION ALL "
    xSql = xSql & "    SELECT Mﾌﾟﾛｸﾞﾗﾑ権限_初期.企業CD"
    xSql = xSql & "         , Mﾌﾟﾛｸﾞﾗﾑ権限_初期.ﾕｰｻﾞID "
    xSql = xSql & "         , Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限項目設定明細区分 "
    xSql = xSql & "      FROM M_ﾌﾟﾛｸﾞﾗﾑ権限 Mﾌﾟﾛｸﾞﾗﾑ権限_初期 WITH(NOLOCK) "
    xSql = xSql & "     WHERE Mﾌﾟﾛｸﾞﾗﾑ権限_初期.ﾌﾟﾛｸﾞﾗﾑID = 'tafb30' "
    xSql = xSql & "       AND Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限項目設定区分 = ? "
    Call xParameterList.AddNumeric(P_CON_KENGENSET_KAITO_KAKUNIN, 1, 0)	'権限項目設定区分…Numeric(1, 0)
    xSql = xSql & "       AND ISNULL(Mﾌﾟﾛｸﾞﾗﾑ権限_初期.ﾕｰｻﾞID, '') <> '' "
    xSql = xSql & "       AND Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限対象企業CD = ? "
    xSql = xSql & "       AND Mﾌﾟﾛｸﾞﾗﾑ権限_初期.参照店舗区分 = 2 "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)               '企業CD, numeric(8,0)
    xSql = xSql & "       AND EXISTS( "
    xSql = xSql & "          SELECT 企業CD "
    xSql = xSql & "            FROM M_ﾌﾟﾛｸﾞﾗﾑ権限 Mﾌﾟﾛｸﾞﾗﾑ権限_回答者 "
    xSql = xSql & "           WHERE Mﾌﾟﾛｸﾞﾗﾑ権限_回答者.ﾌﾟﾛｸﾞﾗﾑID = Mﾌﾟﾛｸﾞﾗﾑ権限_初期.ﾌﾟﾛｸﾞﾗﾑID "
    xSql = xSql & "             AND Mﾌﾟﾛｸﾞﾗﾑ権限_回答者.権限項目設定明細区分 = Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限項目設定区分 "
    xSql = xSql & "             AND Mﾌﾟﾛｸﾞﾗﾑ権限_回答者.企業CD = Mﾌﾟﾛｸﾞﾗﾑ権限_初期.企業CD "
    xSql = xSql & "             AND Mﾌﾟﾛｸﾞﾗﾑ権限_回答者.ﾕｰｻﾞID = Mﾌﾟﾛｸﾞﾗﾑ権限_初期.ﾕｰｻﾞID "
    xSql = xSql & "             AND Mﾌﾟﾛｸﾞﾗﾑ権限_回答者.権限対象企業CD = Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限対象企業CD "
    xSql = xSql & "             AND Mﾌﾟﾛｸﾞﾗﾑ権限_回答者.権限ｸﾞﾙｰﾌﾟCD = Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限ｸﾞﾙｰﾌﾟCD"
    xSql = xSql & "       ) "

    If vKigyoCD <> "" And vUserID <> "" Then
        xSql = xSql & "         AND Mﾌﾟﾛｸﾞﾗﾑ権限_初期.企業CD = ? "
        xSql = xSql & "         AND Mﾌﾟﾛｸﾞﾗﾑ権限_初期.ﾕｰｻﾞID = ? "
        Call xParameterList.AddNumeric(vKigyoCD, 8, 0)               '企業CD, numeric(8,0)
        Call xParameterList.AddVarchar(vUserID, 8)                   'ﾕｰｻﾞID, varchar(8)
    End If
    
   '▼ﾕｰｻﾞID設定・他店舗
    xSql = xSql & "  UNION ALL "
    xSql = xSql & "    SELECT M_閲覧可能店舗.企業CD"
    xSql = xSql & "         , M_閲覧可能店舗.ﾕｰｻﾞID "
    xSql = xSql & "         , Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限項目設定明細区分 "
    xSql = xSql & "      FROM M_ﾌﾟﾛｸﾞﾗﾑ権限 Mﾌﾟﾛｸﾞﾗﾑ権限_初期 WITH(NOLOCK) "
    xSql = xSql & "     INNER JOIN M_閲覧可能店舗 WITH(NOLOCK) "
    xSql = xSql & "             ON Mﾌﾟﾛｸﾞﾗﾑ権限_初期.企業CD = M_閲覧可能店舗.企業CD "
    xSql = xSql & "            AND Mﾌﾟﾛｸﾞﾗﾑ権限_初期.ﾕｰｻﾞID = M_閲覧可能店舗.ﾕｰｻﾞID "
    xSql = xSql & "     WHERE Mﾌﾟﾛｸﾞﾗﾑ権限_初期.ﾌﾟﾛｸﾞﾗﾑID = 'tafb30' "
    xSql = xSql & "       AND Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限項目設定区分 = ? "
    Call xParameterList.AddNumeric(P_CON_KENGENSET_KAITO_KAKUNIN, 1, 0)	'権限項目設定区分…Numeric(1, 0)
    xSql = xSql & "       AND ISNULL(Mﾌﾟﾛｸﾞﾗﾑ権限_初期.ﾕｰｻﾞID, '') <> '' "
    xSql = xSql & "       AND Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限対象企業CD = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)               '企業CD, numeric(8,0)
    xSql = xSql & "       AND Mﾌﾟﾛｸﾞﾗﾑ権限_初期.参照店舗区分 = 1 "
    xSql = xSql & "       AND M_閲覧可能店舗.権限対象店舗CD = ? "
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)               '店舗CD, numeric(4,0)
    xSql = xSql & "       AND EXISTS( "
    xSql = xSql & "          SELECT 企業CD "
    xSql = xSql & "            FROM M_ﾌﾟﾛｸﾞﾗﾑ権限 Mﾌﾟﾛｸﾞﾗﾑ権限_回答者 "
    xSql = xSql & "           WHERE Mﾌﾟﾛｸﾞﾗﾑ権限_回答者.ﾌﾟﾛｸﾞﾗﾑID = Mﾌﾟﾛｸﾞﾗﾑ権限_初期.ﾌﾟﾛｸﾞﾗﾑID "
    xSql = xSql & "             AND Mﾌﾟﾛｸﾞﾗﾑ権限_回答者.権限項目設定明細区分 = Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限項目設定区分 "
    xSql = xSql & "             AND Mﾌﾟﾛｸﾞﾗﾑ権限_回答者.企業CD = Mﾌﾟﾛｸﾞﾗﾑ権限_初期.企業CD "
    xSql = xSql & "             AND Mﾌﾟﾛｸﾞﾗﾑ権限_回答者.ﾕｰｻﾞID = Mﾌﾟﾛｸﾞﾗﾑ権限_初期.ﾕｰｻﾞID "
    xSql = xSql & "             AND Mﾌﾟﾛｸﾞﾗﾑ権限_回答者.権限対象企業CD = Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限対象企業CD "
    xSql = xSql & "             AND Mﾌﾟﾛｸﾞﾗﾑ権限_回答者.権限ｸﾞﾙｰﾌﾟCD = Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限ｸﾞﾙｰﾌﾟCD"
    xSql = xSql & "     ) "

    If vKigyoCD <> "" And vUserID <> "" Then
        xSql = xSql & "         AND Mﾌﾟﾛｸﾞﾗﾑ権限_初期.企業CD = ? "
        xSql = xSql & "         AND Mﾌﾟﾛｸﾞﾗﾑ権限_初期.ﾕｰｻﾞID = ? "
        Call xParameterList.AddNumeric(vKigyoCD, 8, 0)               '企業CD, numeric(8,0)
        Call xParameterList.AddVarchar(vUserID, 8)                   'ﾕｰｻﾞID, varchar(8)
    End If
    
    '▼ﾕｰｻﾞID設定・自店舗
    xSql = xSql & "  UNION ALL "
    xSql = xSql & "    SELECT Mﾌﾟﾛｸﾞﾗﾑ権限_初期.企業CD"
    xSql = xSql & "         , M_ﾕｰｻﾞ.ﾕｰｻﾞID "
    xSql = xSql & "         , Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限項目設定明細区分 "
    xSql = xSql & "      FROM M_ﾌﾟﾛｸﾞﾗﾑ権限 Mﾌﾟﾛｸﾞﾗﾑ権限_初期 WITH(NOLOCK) "
    xSql = xSql & "     INNER JOIN M_ﾕｰｻﾞ WITH(NOLOCK) "
    xSql = xSql & "            ON Mﾌﾟﾛｸﾞﾗﾑ権限_初期.企業CD = M_ﾕｰｻﾞ.企業CD "
    xSql = xSql & "           AND Mﾌﾟﾛｸﾞﾗﾑ権限_初期.ﾕｰｻﾞID = M_ﾕｰｻﾞ.ﾕｰｻﾞID "
    xSql = xSql & "     WHERE Mﾌﾟﾛｸﾞﾗﾑ権限_初期.ﾌﾟﾛｸﾞﾗﾑID = 'tafb30' "
    xSql = xSql & "       AND Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限項目設定区分 = ? "
    Call xParameterList.AddNumeric(P_CON_KENGENSET_KAITO_KAKUNIN, 1, 0)	'権限項目設定区分…Numeric(1, 0)
    xSql = xSql & "       AND ISNULL(Mﾌﾟﾛｸﾞﾗﾑ権限_初期.ﾕｰｻﾞID, '') <> '' "
    xSql = xSql & "       AND Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限対象企業CD = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)               '企業CD, numeric(8,0)
    xSql = xSql & "       AND Mﾌﾟﾛｸﾞﾗﾑ権限_初期.参照店舗区分 = 0 "
    xSql = xSql & "       AND M_ﾕｰｻﾞ.店舗CD = ?"
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)               '店舗CD, numeric(4,0)
    xSql = xSql & "       AND EXISTS( "
    xSql = xSql & "          SELECT 企業CD "
    xSql = xSql & "            FROM M_ﾌﾟﾛｸﾞﾗﾑ権限 Mﾌﾟﾛｸﾞﾗﾑ権限_回答者 "
    xSql = xSql & "           WHERE Mﾌﾟﾛｸﾞﾗﾑ権限_回答者.ﾌﾟﾛｸﾞﾗﾑID = Mﾌﾟﾛｸﾞﾗﾑ権限_初期.ﾌﾟﾛｸﾞﾗﾑID "
    xSql = xSql & "             AND Mﾌﾟﾛｸﾞﾗﾑ権限_回答者.権限項目設定明細区分 = Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限項目設定区分 "
    xSql = xSql & "             AND Mﾌﾟﾛｸﾞﾗﾑ権限_回答者.企業CD = Mﾌﾟﾛｸﾞﾗﾑ権限_初期.企業CD "
    xSql = xSql & "             AND Mﾌﾟﾛｸﾞﾗﾑ権限_回答者.ﾕｰｻﾞID = Mﾌﾟﾛｸﾞﾗﾑ権限_初期.ﾕｰｻﾞID "
    xSql = xSql & "             AND Mﾌﾟﾛｸﾞﾗﾑ権限_回答者.権限対象企業CD = Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限対象企業CD "
    xSql = xSql & "             AND Mﾌﾟﾛｸﾞﾗﾑ権限_回答者.権限ｸﾞﾙｰﾌﾟCD = Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限ｸﾞﾙｰﾌﾟCD"
    xSql = xSql & "         ) "

    If vKigyoCD <> "" And vUserID <> "" Then
        xSql = xSql & "         AND Mﾌﾟﾛｸﾞﾗﾑ権限_初期.企業CD = ? "
        xSql = xSql & "         AND Mﾌﾟﾛｸﾞﾗﾑ権限_初期.ﾕｰｻﾞID = ? "
        Call xParameterList.AddNumeric(vKigyoCD, 8, 0)               '企業CD, numeric(8,0)
        Call xParameterList.AddVarchar(vUserID, 8)                   'ﾕｰｻﾞID, varchar(8)
    End If
    
    '▼権限ｸﾞﾙｰﾌﾟCD設定・店舗指定
    xSql = xSql & "  UNION ALL"
    xSql = xSql & "    SELECT M_権限ｸﾞﾙｰﾌﾟ関連付け.設定ﾕｰｻﾞ企業CD "
    xSql = xSql & "         , M_権限ｸﾞﾙｰﾌﾟ関連付け.設定ﾕｰｻﾞID "
    xSql = xSql & "         , Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限項目設定明細区分 "
    xSql = xSql & "      FROM M_ﾌﾟﾛｸﾞﾗﾑ権限 Mﾌﾟﾛｸﾞﾗﾑ権限_初期 WITH(NOLOCK) "
    xSql = xSql & "      LEFT JOIN M_権限ｸﾞﾙｰﾌﾟ関連付け WITH(NOLOCK) "
    xSql = xSql & "        ON Mﾌﾟﾛｸﾞﾗﾑ権限_初期.企業CD = M_権限ｸﾞﾙｰﾌﾟ関連付け.企業CD "
    xSql = xSql & "       AND Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限ｸﾞﾙｰﾌﾟCD = M_権限ｸﾞﾙｰﾌﾟ関連付け.権限ｸﾞﾙｰﾌﾟCD_ﾌﾟﾛｸﾞﾗﾑ制御 "
    xSql = xSql & "     WHERE Mﾌﾟﾛｸﾞﾗﾑ権限_初期.ﾌﾟﾛｸﾞﾗﾑID = 'tafb30' "
    xSql = xSql & "       AND Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限項目設定区分 = ? "
    Call xParameterList.AddNumeric(P_CON_KENGENSET_KAITO_KAKUNIN, 1, 0)	'権限項目設定区分…Numeric(1, 0)
    xSql = xSql & "       AND ISNULL(Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限ｸﾞﾙｰﾌﾟCD, 0) <> 0 "
    xSql = xSql & "       AND Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限対象企業CD = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)               '企業CD, numeric(8,0)
    xSql = xSql & "       AND Mﾌﾟﾛｸﾞﾗﾑ権限_初期.参照店舗区分 = 9 "
    xSql = xSql & "       AND Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限対象店舗CD = ? "
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)               '店舗CD, numeric(4,0)
    xSql = xSql & "       AND EXISTS( "
    xSql = xSql & "          SELECT 企業CD "
    xSql = xSql & "            FROM M_ﾌﾟﾛｸﾞﾗﾑ権限 Mﾌﾟﾛｸﾞﾗﾑ権限_回答者 "
    xSql = xSql & "           WHERE Mﾌﾟﾛｸﾞﾗﾑ権限_回答者.ﾌﾟﾛｸﾞﾗﾑID = Mﾌﾟﾛｸﾞﾗﾑ権限_初期.ﾌﾟﾛｸﾞﾗﾑID "
    xSql = xSql & "             AND Mﾌﾟﾛｸﾞﾗﾑ権限_回答者.権限項目設定明細区分 = Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限項目設定区分 "
    xSql = xSql & "             AND Mﾌﾟﾛｸﾞﾗﾑ権限_回答者.企業CD = Mﾌﾟﾛｸﾞﾗﾑ権限_初期.企業CD "
    xSql = xSql & "             AND Mﾌﾟﾛｸﾞﾗﾑ権限_回答者.ﾕｰｻﾞID = Mﾌﾟﾛｸﾞﾗﾑ権限_初期.ﾕｰｻﾞID "
    xSql = xSql & "             AND Mﾌﾟﾛｸﾞﾗﾑ権限_回答者.権限対象企業CD = Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限対象企業CD "
    xSql = xSql & "             AND Mﾌﾟﾛｸﾞﾗﾑ権限_回答者.権限ｸﾞﾙｰﾌﾟCD = Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限ｸﾞﾙｰﾌﾟCD"
    xSql = xSql & "         ) "
    xSql = xSql & "        AND NOT EXISTS( "
	xSql = xSql & "            SELECT M_ﾌﾟﾛｸﾞﾗﾑ権限.企業CD"
	xSql = xSql & "              FROM M_ﾌﾟﾛｸﾞﾗﾑ権限 WITH (NOLOCK) "
	xSql = xSql & "              LEFT JOIN M_閲覧可能店舗 WITH (NOLOCK) "
	xSql = xSql & "                ON M_ﾌﾟﾛｸﾞﾗﾑ権限.企業CD = M_閲覧可能店舗.企業CD "
	xSql = xSql & "                AND M_ﾌﾟﾛｸﾞﾗﾑ権限.ﾕｰｻﾞID = M_閲覧可能店舗.ﾕｰｻﾞID "
	xSql = xSql & "            WHERE M_ﾌﾟﾛｸﾞﾗﾑ権限.ﾌﾟﾛｸﾞﾗﾑID = 'tafb30' "
	xSql = xSql & "              AND M_ﾌﾟﾛｸﾞﾗﾑ権限.企業CD = M_権限ｸﾞﾙｰﾌﾟ関連付け.設定ﾕｰｻﾞ企業CD "
	xSql = xSql & "              AND M_ﾌﾟﾛｸﾞﾗﾑ権限.ﾕｰｻﾞID = M_権限ｸﾞﾙｰﾌﾟ関連付け.設定ﾕｰｻﾞID "
	xSql = xSql & "              AND EXISTS ("
	xSql = xSql & "                  SELECT * "
	xSql = xSql & "                    FROM M_ﾕｰｻﾞ WITH(NOLOCK) "
	xSql = xSql & "                   WHERE M_ﾕｰｻﾞ.企業CD = M_ﾌﾟﾛｸﾞﾗﾑ権限.企業CD "
	xSql = xSql & "                     AND M_ﾕｰｻﾞ.ﾕｰｻﾞID = M_ﾌﾟﾛｸﾞﾗﾑ権限.ﾕｰｻﾞID ) "
	xSql = xSql & "              AND EXISTS ("
	xSql = xSql & "                  SELECT * "
	xSql = xSql & "                    FROM M_店舗 WITH(NOLOCK) "
	xSql = xSql & "                   WHERE M_店舗.企業CD = M_ﾌﾟﾛｸﾞﾗﾑ権限.企業CD  ) "
	xSql = xSql & "         ) "

    If vKigyoCD <> "" And vUserID <> "" Then
        xSql = xSql & "           AND M_権限ｸﾞﾙｰﾌﾟ関連付け.企業CD = ? "
        xSql = xSql & "           AND M_権限ｸﾞﾙｰﾌﾟ関連付け.設定ﾕｰｻﾞID = ? "
        Call xParameterList.AddNumeric(vKigyoCD, 8, 0)               '企業CD, numeric(8,0)
        Call xParameterList.AddVarchar(vUserID, 8)                   'ﾕｰｻﾞID, varchar(8)
    End If
    
    '▼権限ｸﾞﾙｰﾌﾟCD設定・全店
    xSql = xSql & "  UNION ALL "
    xSql = xSql & "    SELECT M_権限ｸﾞﾙｰﾌﾟ関連付け.設定ﾕｰｻﾞ企業CD "
    xSql = xSql & "         , M_権限ｸﾞﾙｰﾌﾟ関連付け.設定ﾕｰｻﾞID "
    xSql = xSql & "         , Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限項目設定明細区分 "
    xSql = xSql & "      FROM M_ﾌﾟﾛｸﾞﾗﾑ権限 Mﾌﾟﾛｸﾞﾗﾑ権限_初期 WITH(NOLOCK) "
    xSql = xSql & "      LEFT JOIN M_権限ｸﾞﾙｰﾌﾟ関連付け WITH(NOLOCK) "
    xSql = xSql & "             ON Mﾌﾟﾛｸﾞﾗﾑ権限_初期.企業CD = M_権限ｸﾞﾙｰﾌﾟ関連付け.企業CD "
    xSql = xSql & "            AND Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限ｸﾞﾙｰﾌﾟCD = M_権限ｸﾞﾙｰﾌﾟ関連付け.権限ｸﾞﾙｰﾌﾟCD_ﾌﾟﾛｸﾞﾗﾑ制御 "
    xSql = xSql & "     WHERE Mﾌﾟﾛｸﾞﾗﾑ権限_初期.ﾌﾟﾛｸﾞﾗﾑID = 'tafb30' "
    xSql = xSql & "       AND Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限項目設定区分 = ? "
    Call xParameterList.AddNumeric(P_CON_KENGENSET_KAITO_KAKUNIN, 1, 0)	'権限項目設定区分…Numeric(1, 0)
    xSql = xSql & "       AND ISNULL(Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限ｸﾞﾙｰﾌﾟCD, 0) <> 0 "
    xSql = xSql & "       AND Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限対象企業CD = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)               '企業CD, numeric(8,0)
    xSql = xSql & "       AND Mﾌﾟﾛｸﾞﾗﾑ権限_初期.参照店舗区分 = 2 "
    xSql = xSql & "       AND EXISTS( "
    xSql = xSql & "         SELECT 企業CD "
    xSql = xSql & "           FROM M_ﾌﾟﾛｸﾞﾗﾑ権限 Mﾌﾟﾛｸﾞﾗﾑ権限_回答者 "
    xSql = xSql & "          WHERE Mﾌﾟﾛｸﾞﾗﾑ権限_回答者.ﾌﾟﾛｸﾞﾗﾑID = Mﾌﾟﾛｸﾞﾗﾑ権限_初期.ﾌﾟﾛｸﾞﾗﾑID "
    xSql = xSql & "            AND Mﾌﾟﾛｸﾞﾗﾑ権限_回答者.権限項目設定明細区分 = Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限項目設定区分 "
    xSql = xSql & "            AND Mﾌﾟﾛｸﾞﾗﾑ権限_回答者.企業CD = Mﾌﾟﾛｸﾞﾗﾑ権限_初期.企業CD "
    xSql = xSql & "            AND Mﾌﾟﾛｸﾞﾗﾑ権限_回答者.ﾕｰｻﾞID = Mﾌﾟﾛｸﾞﾗﾑ権限_初期.ﾕｰｻﾞID "
    xSql = xSql & "            AND Mﾌﾟﾛｸﾞﾗﾑ権限_回答者.権限対象企業CD = Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限対象企業CD "
    xSql = xSql & "            AND Mﾌﾟﾛｸﾞﾗﾑ権限_回答者.権限ｸﾞﾙｰﾌﾟCD = Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限ｸﾞﾙｰﾌﾟCD"
    xSql = xSql & "       ) "
    xSql = xSql & "       AND NOT EXISTS( "
	xSql = xSql & "           SELECT M_ﾌﾟﾛｸﾞﾗﾑ権限.企業CD"
	xSql = xSql & "             FROM M_ﾌﾟﾛｸﾞﾗﾑ権限 WITH (NOLOCK) "
	xSql = xSql & "             LEFT JOIN M_閲覧可能店舗 WITH (NOLOCK) "
	xSql = xSql & "               ON M_ﾌﾟﾛｸﾞﾗﾑ権限.企業CD = M_閲覧可能店舗.企業CD "
	xSql = xSql & "               AND M_ﾌﾟﾛｸﾞﾗﾑ権限.ﾕｰｻﾞID = M_閲覧可能店舗.ﾕｰｻﾞID "
	xSql = xSql & "           WHERE M_ﾌﾟﾛｸﾞﾗﾑ権限.ﾌﾟﾛｸﾞﾗﾑID = 'tafb30' "
	xSql = xSql & "             AND M_ﾌﾟﾛｸﾞﾗﾑ権限.企業CD = M_権限ｸﾞﾙｰﾌﾟ関連付け.設定ﾕｰｻﾞ企業CD "
	xSql = xSql & "             AND M_ﾌﾟﾛｸﾞﾗﾑ権限.ﾕｰｻﾞID = M_権限ｸﾞﾙｰﾌﾟ関連付け.設定ﾕｰｻﾞID "
	xSql = xSql & "             AND EXISTS ("
	xSql = xSql & "                 SELECT * "
	xSql = xSql & "                   FROM M_ﾕｰｻﾞ WITH(NOLOCK) "
	xSql = xSql & "                  WHERE M_ﾕｰｻﾞ.企業CD = M_ﾌﾟﾛｸﾞﾗﾑ権限.企業CD "
	xSql = xSql & "                    AND M_ﾕｰｻﾞ.ﾕｰｻﾞID = M_ﾌﾟﾛｸﾞﾗﾑ権限.ﾕｰｻﾞID ) "
	xSql = xSql & "             AND EXISTS ("
	xSql = xSql & "                 SELECT * "
	xSql = xSql & "                   FROM M_店舗 WITH(NOLOCK) "
	xSql = xSql & "                  WHERE M_店舗.企業CD = M_ﾌﾟﾛｸﾞﾗﾑ権限.企業CD  ) "
	xSql = xSql & "         ) "
    If vKigyoCD <> "" And vUserID <> "" Then
        xSql = xSql & "           AND M_権限ｸﾞﾙｰﾌﾟ関連付け.企業CD = ? "
        xSql = xSql & "           AND M_権限ｸﾞﾙｰﾌﾟ関連付け.設定ﾕｰｻﾞID = ? "
        Call xParameterList.AddNumeric(vKigyoCD, 8, 0)               '企業CD, numeric(8,0)
        Call xParameterList.AddVarchar(vUserID, 8)                   'ﾕｰｻﾞID, varchar(8)
    End If
    
    '▼権限ｸﾞﾙｰﾌﾟCD設定・他店舗
    xSql = xSql & "  UNION ALL "
    xSql = xSql & "      SELECT M_権限ｸﾞﾙｰﾌﾟ関連付け.設定ﾕｰｻﾞ企業CD "
    xSql = xSql & "           , M_権限ｸﾞﾙｰﾌﾟ関連付け.設定ﾕｰｻﾞID "
    xSql = xSql & "           , Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限項目設定明細区分 "
    xSql = xSql & "        FROM M_ﾌﾟﾛｸﾞﾗﾑ権限 Mﾌﾟﾛｸﾞﾗﾑ権限_初期 WITH(NOLOCK) "
    xSql = xSql & "       INNER JOIN M_閲覧可能店舗 WITH(NOLOCK) "
    xSql = xSql & "               ON Mﾌﾟﾛｸﾞﾗﾑ権限_初期.企業CD = M_閲覧可能店舗.企業CD "
    xSql = xSql & "              AND Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限ｸﾞﾙｰﾌﾟCD = M_閲覧可能店舗.権限ｸﾞﾙｰﾌﾟCD "
    xSql = xSql & "        LEFT JOIN M_権限ｸﾞﾙｰﾌﾟ関連付け WITH(NOLOCK) "
    xSql = xSql & "               ON Mﾌﾟﾛｸﾞﾗﾑ権限_初期.企業CD = M_権限ｸﾞﾙｰﾌﾟ関連付け.企業CD "
    xSql = xSql & "              AND Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限ｸﾞﾙｰﾌﾟCD = M_権限ｸﾞﾙｰﾌﾟ関連付け.権限ｸﾞﾙｰﾌﾟCD_ﾌﾟﾛｸﾞﾗﾑ制御 "
    xSql = xSql & "      WHERE Mﾌﾟﾛｸﾞﾗﾑ権限_初期.ﾌﾟﾛｸﾞﾗﾑID = 'tafb30' "
    xSql = xSql & "        AND Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限項目設定区分 = ? "
    Call xParameterList.AddNumeric(P_CON_KENGENSET_KAITO_KAKUNIN, 1, 0)	'権限項目設定区分…Numeric(1, 0)
    xSql = xSql & "        AND ISNULL(Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限ｸﾞﾙｰﾌﾟCD, 0) <> 0 "
    xSql = xSql & "        AND Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限対象企業CD = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)               '企業CD, numeric(8,0)
    xSql = xSql & "        AND Mﾌﾟﾛｸﾞﾗﾑ権限_初期.参照店舗区分 = 1 "
    xSql = xSql & "        AND M_閲覧可能店舗.権限対象店舗CD = ? "
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)               '店舗CD, numeric(4,0)
    xSql = xSql & "        AND EXISTS( "
    xSql = xSql & "          SELECT 企業CD "
    xSql = xSql & "            FROM M_ﾌﾟﾛｸﾞﾗﾑ権限 Mﾌﾟﾛｸﾞﾗﾑ権限_回答者 "
    xSql = xSql & "           WHERE Mﾌﾟﾛｸﾞﾗﾑ権限_回答者.ﾌﾟﾛｸﾞﾗﾑID = Mﾌﾟﾛｸﾞﾗﾑ権限_初期.ﾌﾟﾛｸﾞﾗﾑID "
    xSql = xSql & "             AND Mﾌﾟﾛｸﾞﾗﾑ権限_回答者.権限項目設定明細区分 = Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限項目設定区分 "
    xSql = xSql & "             AND Mﾌﾟﾛｸﾞﾗﾑ権限_回答者.企業CD = Mﾌﾟﾛｸﾞﾗﾑ権限_初期.企業CD "
    xSql = xSql & "             AND Mﾌﾟﾛｸﾞﾗﾑ権限_回答者.ﾕｰｻﾞID = Mﾌﾟﾛｸﾞﾗﾑ権限_初期.ﾕｰｻﾞID "
    xSql = xSql & "             AND Mﾌﾟﾛｸﾞﾗﾑ権限_回答者.権限対象企業CD = Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限対象企業CD "
    xSql = xSql & "             AND Mﾌﾟﾛｸﾞﾗﾑ権限_回答者.権限ｸﾞﾙｰﾌﾟCD = Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限ｸﾞﾙｰﾌﾟCD"
    xSql = xSql & "        ) "
    xSql = xSql & "        AND NOT EXISTS( "
	xSql = xSql & "           SELECT M_ﾌﾟﾛｸﾞﾗﾑ権限.企業CD"
	xSql = xSql & "             FROM M_ﾌﾟﾛｸﾞﾗﾑ権限 WITH (NOLOCK) "
	xSql = xSql & "             LEFT JOIN M_閲覧可能店舗 WITH (NOLOCK) "
	xSql = xSql & "               ON M_ﾌﾟﾛｸﾞﾗﾑ権限.企業CD = M_閲覧可能店舗.企業CD "
	xSql = xSql & "               AND M_ﾌﾟﾛｸﾞﾗﾑ権限.ﾕｰｻﾞID = M_閲覧可能店舗.ﾕｰｻﾞID "
	xSql = xSql & "           WHERE M_ﾌﾟﾛｸﾞﾗﾑ権限.ﾌﾟﾛｸﾞﾗﾑID = 'tafb30' "
	xSql = xSql & "             AND M_ﾌﾟﾛｸﾞﾗﾑ権限.企業CD = M_権限ｸﾞﾙｰﾌﾟ関連付け.設定ﾕｰｻﾞ企業CD "
	xSql = xSql & "             AND M_ﾌﾟﾛｸﾞﾗﾑ権限.ﾕｰｻﾞID = M_権限ｸﾞﾙｰﾌﾟ関連付け.設定ﾕｰｻﾞID "
	xSql = xSql & "             AND EXISTS ("
	xSql = xSql & "                 SELECT * "
	xSql = xSql & "                   FROM M_ﾕｰｻﾞ WITH(NOLOCK) "
	xSql = xSql & "                  WHERE M_ﾕｰｻﾞ.企業CD = M_ﾌﾟﾛｸﾞﾗﾑ権限.企業CD "
	xSql = xSql & "                    AND M_ﾕｰｻﾞ.ﾕｰｻﾞID = M_ﾌﾟﾛｸﾞﾗﾑ権限.ﾕｰｻﾞID ) "
	xSql = xSql & "             AND EXISTS ("
	xSql = xSql & "                 SELECT * "
	xSql = xSql & "                   FROM M_店舗 WITH(NOLOCK) "
	xSql = xSql & "                  WHERE M_店舗.企業CD = M_ﾌﾟﾛｸﾞﾗﾑ権限.企業CD  ) "
	xSql = xSql & "     ) "

    If vKigyoCD <> "" And vUserID <> "" Then
        xSql = xSql & "         AND M_権限ｸﾞﾙｰﾌﾟ関連付け.企業CD = ? "
        xSql = xSql & "         AND M_権限ｸﾞﾙｰﾌﾟ関連付け.設定ﾕｰｻﾞID = ? "
        Call xParameterList.AddNumeric(vKigyoCD, 8, 0)               '企業CD, numeric(8,0)
        Call xParameterList.AddVarchar(vUserID, 8)                   'ﾕｰｻﾞID, varchar(8)
    End If

    '▼権限ｸﾞﾙｰﾌﾟCD設定・自店舗
    xSql = xSql & "  UNION ALL"
    xSql = xSql & "    SELECT"
    xSql = xSql & "         M_権限ｸﾞﾙｰﾌﾟ関連付け.設定ﾕｰｻﾞ企業CD "
    xSql = xSql & "       , M_権限ｸﾞﾙｰﾌﾟ関連付け.設定ﾕｰｻﾞID "
    xSql = xSql & "       , Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限項目設定明細区分 "
    xSql = xSql & "    FROM M_ﾌﾟﾛｸﾞﾗﾑ権限 Mﾌﾟﾛｸﾞﾗﾑ権限_初期 WITH(NOLOCK) "
    xSql = xSql & "    LEFT JOIN M_権限ｸﾞﾙｰﾌﾟ関連付け WITH(NOLOCK) "
    xSql = xSql & "         ON Mﾌﾟﾛｸﾞﾗﾑ権限_初期.企業CD = M_権限ｸﾞﾙｰﾌﾟ関連付け.企業CD "
    xSql = xSql & "        AND Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限ｸﾞﾙｰﾌﾟCD = M_権限ｸﾞﾙｰﾌﾟ関連付け.権限ｸﾞﾙｰﾌﾟCD_ﾌﾟﾛｸﾞﾗﾑ制御 "
    xSql = xSql & "    INNER JOIN M_ﾕｰｻﾞ WITH(NOLOCK) "
    xSql = xSql & "         ON M_権限ｸﾞﾙｰﾌﾟ関連付け.企業CD = M_ﾕｰｻﾞ.企業CD "
    xSql = xSql & "        AND M_権限ｸﾞﾙｰﾌﾟ関連付け.設定ﾕｰｻﾞID = M_ﾕｰｻﾞ.ﾕｰｻﾞID "
    xSql = xSql & "    WHERE Mﾌﾟﾛｸﾞﾗﾑ権限_初期.ﾌﾟﾛｸﾞﾗﾑID = 'tafb30' "
    xSql = xSql & "      AND Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限項目設定区分 = ? "
    Call xParameterList.AddNumeric(P_CON_KENGENSET_KAITO_KAKUNIN, 1, 0)	'権限項目設定区分…Numeric(1, 0)
    xSql = xSql & "      AND ISNULL(Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限ｸﾞﾙｰﾌﾟCD, 0) <> 0 "
    xSql = xSql & "      AND Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限対象企業CD = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)               '企業CD, numeric(8,0)
    xSql = xSql & "      AND Mﾌﾟﾛｸﾞﾗﾑ権限_初期.参照店舗区分 = 0 "
    xSql = xSql & "      AND M_ﾕｰｻﾞ.店舗CD = ? "
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)               '店舗CD, numeric(4,0)
    xSql = xSql & "      AND EXISTS( "
    xSql = xSql & "        SELECT 企業CD "
    xSql = xSql & "          FROM M_ﾌﾟﾛｸﾞﾗﾑ権限 Mﾌﾟﾛｸﾞﾗﾑ権限_回答者 "
    xSql = xSql & "         WHERE Mﾌﾟﾛｸﾞﾗﾑ権限_回答者.ﾌﾟﾛｸﾞﾗﾑID = Mﾌﾟﾛｸﾞﾗﾑ権限_初期.ﾌﾟﾛｸﾞﾗﾑID "
    xSql = xSql & "           AND Mﾌﾟﾛｸﾞﾗﾑ権限_回答者.権限項目設定明細区分 = Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限項目設定区分 "
    xSql = xSql & "           AND Mﾌﾟﾛｸﾞﾗﾑ権限_回答者.企業CD = Mﾌﾟﾛｸﾞﾗﾑ権限_初期.企業CD "
    xSql = xSql & "           AND Mﾌﾟﾛｸﾞﾗﾑ権限_回答者.ﾕｰｻﾞID = Mﾌﾟﾛｸﾞﾗﾑ権限_初期.ﾕｰｻﾞID "
    xSql = xSql & "           AND Mﾌﾟﾛｸﾞﾗﾑ権限_回答者.権限対象企業CD = Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限対象企業CD "
    xSql = xSql & "           AND Mﾌﾟﾛｸﾞﾗﾑ権限_回答者.権限ｸﾞﾙｰﾌﾟCD = Mﾌﾟﾛｸﾞﾗﾑ権限_初期.権限ｸﾞﾙｰﾌﾟCD"
    xSql = xSql & "      ) "
    xSql = xSql & "      AND NOT EXISTS( "
	xSql = xSql & "         SELECT M_ﾌﾟﾛｸﾞﾗﾑ権限.企業CD"
	xSql = xSql & "           FROM M_ﾌﾟﾛｸﾞﾗﾑ権限 WITH (NOLOCK) "
	xSql = xSql & "           LEFT JOIN M_閲覧可能店舗 WITH (NOLOCK) "
	xSql = xSql & "             ON M_ﾌﾟﾛｸﾞﾗﾑ権限.企業CD = M_閲覧可能店舗.企業CD "
	xSql = xSql & "             AND M_ﾌﾟﾛｸﾞﾗﾑ権限.ﾕｰｻﾞID = M_閲覧可能店舗.ﾕｰｻﾞID "
	xSql = xSql & "         WHERE M_ﾌﾟﾛｸﾞﾗﾑ権限.ﾌﾟﾛｸﾞﾗﾑID = 'tafb30' "
	xSql = xSql & "           AND M_ﾌﾟﾛｸﾞﾗﾑ権限.企業CD = M_権限ｸﾞﾙｰﾌﾟ関連付け.設定ﾕｰｻﾞ企業CD "
	xSql = xSql & "           AND M_ﾌﾟﾛｸﾞﾗﾑ権限.ﾕｰｻﾞID = M_権限ｸﾞﾙｰﾌﾟ関連付け.設定ﾕｰｻﾞID "
	xSql = xSql & "           AND EXISTS ("
	xSql = xSql & "               SELECT * "
	xSql = xSql & "                 FROM M_ﾕｰｻﾞ WITH(NOLOCK) "
	xSql = xSql & "                WHERE M_ﾕｰｻﾞ.企業CD = M_ﾌﾟﾛｸﾞﾗﾑ権限.企業CD "
	xSql = xSql & "                  AND M_ﾕｰｻﾞ.ﾕｰｻﾞID = M_ﾌﾟﾛｸﾞﾗﾑ権限.ﾕｰｻﾞID ) "
	xSql = xSql & "           AND EXISTS ("
	xSql = xSql & "               SELECT * "
	xSql = xSql & "                 FROM M_店舗 WITH(NOLOCK) "
	xSql = xSql & "                WHERE M_店舗.企業CD = M_ﾌﾟﾛｸﾞﾗﾑ権限.企業CD  ) "
	xSql = xSql & "         ) "

    If vKigyoCD <> "" And vUserID <> "" Then
        xSql = xSql & "       AND M_権限ｸﾞﾙｰﾌﾟ関連付け.企業CD = ? "
        xSql = xSql & "       AND M_権限ｸﾞﾙｰﾌﾟ関連付け.設定ﾕｰｻﾞID = ? "
        Call xParameterList.AddNumeric(vKigyoCD, 8, 0)               '企業CD, numeric(8,0)
        Call xParameterList.AddVarchar(vUserID, 8)                   'ﾕｰｻﾞID, varchar(8)
    End If
    
    xSql = xSql & " ) SUBTABLE "
    xSql = xSql & " INNER JOIN M_ﾕｰｻﾞ WITH(NOLOCK) "
    xSql = xSql & "       ON SUBTABLE.企業CD = M_ﾕｰｻﾞ.企業CD "
    xSql = xSql & "      AND SUBTABLE.ﾕｰｻﾞID = M_ﾕｰｻﾞ.ﾕｰｻﾞID "
    xSql = xSql & " LEFT JOIN A_営業日報_回答ｺﾒﾝﾄ状況F WITH(NOLOCK) "
	xSql = xSql & "       ON A_営業日報_回答ｺﾒﾝﾄ状況F.回答者企業CD = SUBTABLE.企業CD "
	xSql = xSql & "      AND A_営業日報_回答ｺﾒﾝﾄ状況F.回答者ﾕｰｻﾞID = SUBTABLE.ﾕｰｻﾞID "
	xSql = xSql & "      AND A_営業日報_回答ｺﾒﾝﾄ状況F.売上日 = ? "
	xSql = xSql & "      AND A_営業日報_回答ｺﾒﾝﾄ状況F.企業CD = ? "
	xSql = xSql & "      AND A_営業日報_回答ｺﾒﾝﾄ状況F.店舗CD = ? "
	Call xParameterList.AddVarchar(apdateUriageDate, 10)    '売上日, varchar(10)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, Numeric(8,0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD, Numeric(4,0)
    xSql = xSql & " ORDER BY SUBTABLE.ﾕｰｻﾞID "

    Select Case cfMkArraySearchData_Param(xSql, xParameterList, aparrCommentInfoCnt, aparrCommentInfo, "afGetCommentInfo_Kengen(kensaku_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        Erase aparrCommentInfo
        aparrCommentInfoCnt = 0
    End Select

    Set xParameterList = Nothing
    afGetCommentInfo_Kengen = True

End Function
%>
