<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : maisai_vbs.asp
'*  機能概要    : 
'*  備考        : 更新履歴コメント部追記（Rev 23.8.18）
'*  更新履歴    : Rev 14.8.6 新規作成 by森川
'*              : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************

    '■変数宣言(セレクト・レイヤ向け)
    ' ⇒企業ログイン時の共通セレクトボックスで使用する変数
    ' ⇒不要な場合は削除してください
    Dim apstrKitenDay               '基点日
    Dim apintKessanDay              '決算日
    Dim apintGatsudoFlg             '月度ﾌﾗｸﾞ
    Dim apstrGatsudo                '月度
    Dim apstrEndDay                 '月度終了日
    
    '■変数宣言
    Dim apintHeaderKey_1            '第一キー
    Dim apintHeaderKey_2            '第二キー
    Dim apintHeaderKey_3            '第三キー
    Dim apblnIsKaiPage              '改ページﾌﾗｸﾞ
    Dim apintKikanShiteiKubun       '対象期間指定区分（月度／範囲）
    Dim apdatePrevTanaoroshiDate    '前回棚卸日（対象期間From）
    Dim apdateThisTanaoroshiDate    '今回棚卸日（対象期間To）
    Dim apstrTaishoMonth            '対象月度
    Dim apintNotInputDisplay        '実棚未入力食材(未入力食材を理論値で表示するかどうか)
    Dim apintOutputFormat           '出力フォーマット
    
    Dim aplngSelKigyo               '選択企業CD(0:選択無し その他:選択企業CD)
    Dim aplngMeisaiSelKigyo         '選択企業CD(※明細部ページ遷移処理で使用)
    Dim apstrSelKeyCD               '選択キーCD(※明細部ページ遷移処理で使用)
    Dim apintTenpoIndex             '店舗CDの表示順

    Dim apstrZaikoShimeYM_third     '在庫締年月の三か月後
    Dim apstrZaikoShimeYM_third_F   '在庫締年月の三か月後の月度開始日
    Dim apstrZaikoShimeYM_Next      '在庫締年月の翌月(入力チェックのメッセージに使用)
    Dim apstrZaikoShimeYM_CheckMsg  '在庫締年月の翌々月(入力チェックのメッセージに使用)
    
    Dim apblnBumonExist             '部門存在フラグ
    Dim apblnTheoreticalValueFlg    '棚卸理論値使用企業フラグ
    
    '■変数宣言(ajax処理用)
    Dim apintResultCode             '結果コード
    Dim apstrWorkCreateDate         'ワーク作成日時
    Dim apstrExeKickDateTime        'バッチ実行日時
    Dim apstrServerName             'ｻｰﾊﾞｰ名
    Dim apstrUpdateDate             '更新日付
    Dim aplngDataCount              'データ件数
    Dim aplngRecordCnt              '表示レコード件数
    Dim aparrRecordTbl()            '表示レコード配列
    Dim apintCurrentPage            '現在ページ
    Dim apstrSourceId               'イベント起動元ID
    Dim apRequestDataMap
    
    'ｻｰﾊﾞｰ名の取得
    apstrServerName = cfGetServerName()
    
    

Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 14.8.6 新規作成 by森川
'*              : Rev 15.3.6 新在庫棚卸管理システム対応 by 森川
'************************************************************************
    Dim xlngKigyoCd    '企業CD（在庫ｺﾝﾄﾛｰﾙ取得時に使用）
    
    '--------------------------------------------------
    '変数初期化処理
    '--------------------------------------------------
    
    aplngSelKigyo               = 0
    If apintLogonKubun = P_CON_LOGON_KUBUN_TENPO Then
        '店舗CDの表示順を取得
        apintTenpoIndex         = cfGetLogonTenpoIndex(apintFcMode, aplngLogonKigyoCd, apintLogonTenpoCd, apstrLogonUserId, False)
    Else
        apintTenpoIndex         = 0
    End If
    apblnTheoreticalValueFlg    = False
    apblnBumonExist             = True
    
    apintHeaderKey_1            = P_CON_HEADER_KEY_TENPO
    apintHeaderKey_2            = P_CON_HEADER_KEY_NONE
    apintHeaderKey_3            = P_CON_HEADER_KEY_NONE
    apblnIsKaiPage              = False
    
    apdatePrevTanaoroshiDate    = ""
    apdateThisTanaoroshiDate    = ""
    apstrTaishoMonth            = ""
    apintKikanShiteiKubun       = P_CON_KIKANSHITEI_KUBUN_GATSUDO
    
    apintOutputFormat           = P_CON_OUTPUT_FORMAT_YOKO
    
    '--------------------------------------------------
    '【prototype】セレクトボックス・検索レイヤー用
    '--------------------------------------------------
    '決算日＆月度ﾌﾗｸﾞを取得
    If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg)) Then
        apintDefault_ErrCd = P_CON_ERROR_CODE_KESSAN_FAILED
        Exit Sub
    End If
    
    '月度開始日を取得
    Call csGetGetudo(cfSetDatetime, apintKessanDay, apintGatsudoFlg, apstrGatsudo)
    Call csGetGetudoDate(apstrGatsudo, apintKessanDay, apintGatsudoFlg, apstrKitenDay, apstrEndDay)
    
    '前回棚卸日・今回棚卸日の初期値を取得
    Call asGetInitialTanaoroshiDate(apstrKitenDay, apdatePrevTanaoroshiDate, apdateThisTanaoroshiDate, apstrTaishoMonth)
    
    '表示店舗一覧のマスタテーブルをチェック
    If Not cfCheckSelectBoxMaster_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apblnConst_DebugMode) Then
        apintDefault_ErrCd = P_CON_ERROR_CODE_TENPO_NONE
        Exit Sub
    End If
    
    '--------------------------------------------------
    'ﾘｽﾄﾃﾞｰﾀの存在ﾁｪｯｸ
    '--------------------------------------------------
    '企業
    If Not cfIsExistKigyoList_Param_2(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, G_CON_KIGYO_DATA_FILTER_REQUIRE_ZAIKO_MIGRATION, apblnConst_DebugMode) Then
        '在庫基本マスタが登録されていないか、在庫データ移行処理が完了していません…
        apintDefault_ErrCd = P_CON_ERROR_CODE_ZAIKOKIHON_NONE
        Exit Sub
    End If
    
    '店舗
    If Not cfIsExistTenpoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
        '店舗マスタが登録されていません。
        apintDefault_ErrCd = P_CON_ERROR_CODE_TENPO_NONE
        Exit Sub
    End If
    
    '部門存在チェック
    If Not afCheckBumonExist(apblnBumonExist) Then
        apintDefault_ErrCd = P_CON_ERROR_CODE_ELSE
        Exit Sub
    End If
    
    '--------------------------------------------------
    '[M_在庫ｺﾝﾄﾛｰﾙ]の情報取得
    '--------------------------------------------------
    
    If apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER Then
        xlngKigyoCd = 0
    Else
        xlngKigyoCd = aplngLogonKigyoCd
    End If
    If Not afGetZaikoCtrl_Info(xlngKigyoCd, apblnTheoreticalValueFlg) Then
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
'*  更新履歴    : Rev 14.8.6 新規作成 by森川
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTbl()
    
    afGetKessanDayGatsudoFlg = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = "SELECT"
    xSql = xSql & " [M_企業].[決算日]"
    xSql = xSql & ",[M_企業].[月度ﾌﾗｸﾞ]"
    xSql = xSql & " FROM [M_企業]"
    xSql = xSql & " WHERE [M_企業].[企業CD] = ?"
    Call xParameterList.AddNumeric(cfIIf(aplngSelKigyo = 0, aplngLogonKigyoCd, aplngSelKigyo), 8, 0)            '企業CD:Numeric(8, 0)
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetKessanDayGatsudoFlg(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
    Case SQL_DATA_NONE
        Call csOutputSqlLogError_Param("afGetKessanDayGatsudoFlg(search_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
    Case Else
        'SQL_SUCCESS
        rintKessanDay     = CInt(xTempTbl(0,0))
        rintGatsudoFlg    = CInt(xTempTbl(1,0))
        afGetKessanDayGatsudoFlg = True
    End Select
    Set xParameterList = Nothing
    
End Function

Function afCheckBumonExist(ByRef rblnBumonExist)
'************************************************************************
'*  関数名      : Function afCheckBumonExist()
'*  機能概要    : 部門が存在するかチェックする
'*  引数        : ByRef rblnBumonExist：部門存在フラグ(OUT)
'*  備考        : 
'*  更新履歴    : Rev 14.8.6 新規作成 by森川
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    afCheckBumonExist = False
    
    Set xParameterList = New ParameterList
    
    xSql = "SELECT *"
    xSql = xSql & " FROM [M_部門]"
    If CInt(apintFcMode) = G_CON_FC_MODE_NORMAL And apintLogonKubun = P_CON_LOGON_KUBUN_TENPO Then
        xSql = xSql & " WHERE [企業CD] = ?"
        xSql = xSql & " AND [店舗CD] = ?"
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)    '企業CD…Numeric(8, 0)
        Call xParameterList.AddNumeric(apintLogonTenpoCd, 4, 0)    '店舗CD…Numeric(4, 0)
    Else
        xSql = xSql & " WHERE EXISTS "
        xSql = xSql & "(SELECT * FROM ("
        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, "0", "0", xParameterList)
        xSql = xSql & ") AS WK_店舗"
        xSql = xSql & " WHERE WK_店舗.企業CD = [M_部門].[企業CD]"
        xSql = xSql & " AND WK_店舗.店舗CD = [M_部門].[店舗CD]"
        xSql = xSql & ")"
    End If
    xSql = xSql & " AND [終了日付] >= ?"
    Call xParameterList.AddVarchar(apstrKitenDay, 10)    '終了日付…Varchar(10)
    
    'SQL実行
    Select Case cfIsExistData_Param(xSql, xParameterList, "afCheckBumonExist(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        rblnBumonExist = False
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        rblnBumonExist = False
    Case Else
        'SQL_SUCCESS
        rblnBumonExist = True
    End Select
    
    Set xParameterList = Nothing
    

    afCheckBumonExist = True

End Function

Function afGetZaikoCtrl_Info(ByVal vlngKigyoCd ,Byref rblnTheoreticalValueFlg)
'************************************************************************
'*  関数名      : Function afGetZaikoCtrl_Info
'*  機能概要    : [M_在庫ｺﾝﾄﾛｰﾙ]の情報を取得
'*  引数        : ByVal vlngKigyoCd                     : 企業CD(IN)
'*              : ByRef rblnTheoreticalValueFlg         : 棚卸理論値使用企業フラグ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : [M_在庫ｺﾝﾄﾛｰﾙ]を取得できなければエラーとする
'*              : ｼﾞｰ、ｻﾞｰログイン時は企業セレクト変更時に選択した企業の情報を取得する
'*              : Rev 15.3.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xIdx
    Dim xTemp()
    Dim xCnt
    Dim xTempDate
    Dim xShimeYM
    
    afGetZaikoCtrl_Info = False
    
    '戻り値の初期値セット
    rblnTheoreticalValueFlg         = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = "SELECT"
    xSql = xSql & "  MIN([締年月]) AS 締年月"
    xSql = xSql & " ,MAX([棚卸理論値使用区分]) AS 棚卸理論値使用区分"
    xSql = xSql & " FROM [M_在庫ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
    If vlngKigyoCd = 0 Then
        'ｼﾞｰ、ｻﾞｰログインの初期表示時、選択無し時は選択可能な企業分確認する
        xSql = xSql & " WHERE EXISTS ("
        xSql = xSql & "SELECT * FROM ("
        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, apstrKitenDay, "0", "0", xParameterList)
        xSql = xSql & ") AS WK_店舗"
        xSql = xSql & " WHERE WK_店舗.企業CD = [M_在庫ｺﾝﾄﾛｰﾙ].[企業CD]"
        xSql = xSql & ")"
    Else
        xSql = xSql & " WHERE [企業CD] = ?"
        Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)            '企業CD:Numeric(8, 0)
    End If
    xSql = xSql & " AND [ﾃﾞｰﾀ移行済ﾌﾗｸﾞ] = 1"
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xCnt,xTemp, "afGetZaikoCtrl_Info(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG, SQL_DATA_NONE
        apintDefault_ErrCd = P_CON_ERROR_CODE_ELSE
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_SUCCESS
        '◆[M_在庫ｺﾝﾄﾛｰﾙ]の存在チェック
        '(集計関数を使用しているため、[M_在庫ｺﾝﾄﾛｰﾙ]が存在しない場合もSQL_DATA_NONEとはならない)
        If cfTryCStr(xTemp(0, 0)) = "" Then
            '在庫基本マスタが登録されていないか、在庫データ移行処理が完了していません…
            apintDefault_ErrCd = P_CON_ERROR_CODE_ZAIKOKIHON_NONE
            Set xParameterList = Nothing
            Exit Function
        End If
    End Select
    
    '取得した値をセット
    '--締年月
    xShimeYM = cfTryCStr(xTemp(0, 0))
    apstrZaikoShimeYM_third = Left(cfFormatDateYMD(DateAdd("m", 3, xShimeYM & "/01")), 7)
    apstrZaikoShimeYM_CheckMsg = cfFormatDateYMD(DateAdd("m", 2, xShimeYM & "/01"))
    apstrZaikoShimeYM_CheckMsg = cfYear(apstrZaikoShimeYM_CheckMsg) & "年" & cfMonth(apstrZaikoShimeYM_CheckMsg) & "月"
    apstrZaikoShimeYM_Next = cfFormatDateYMD(DateAdd("m", 1, xShimeYM & "/01"))
    apstrZaikoShimeYM_Next = cfYear(apstrZaikoShimeYM_Next) & "年" & cfMonth(apstrZaikoShimeYM_Next) & "月"
    call csGetGetudoDate(apstrZaikoShimeYM_third, apintKessanDay, apintGatsudoFlg, apstrZaikoShimeYM_third_F, xTempDate) '月度開始日・月度終了日取得
    '--棚卸理論値使用区分
    rblnTheoreticalValueFlg = (cfTryCInt(xTemp(1, 0), 0) <> 0)
    
    
    
    afGetZaikoCtrl_Info = True
    



End Function


Sub asGetInitialTanaoroshiDate(ByVal vstrKitenday, ByRef rstrPrevDate, ByRef rstrThisDate, ByRef rstrPrevMonth)
'************************************************************************
'*  関数名      : Function asGetInitialTanaoroshiDate()
'*  機能概要    : 棚卸日の初期値を取得する
'*  引数        : ByVal vstrKitenday: 基点日
'*              : ByRef rstrPrevDate: 前回棚卸日
'*              : ByRef rstrThisDate: 今回棚卸日
'*              : ByRef rstrPrevMonth: 前月度
'*  備考        : 今回棚卸日は前月度末、前回棚卸日は前々月度末を初期値とする
'*  更新履歴    : Rev 14.8.6 新規作成 by森川
'************************************************************************
    Dim xTempKitenDay     '前月度開始日
    Dim xTempEndDay       '前月度終了日
    
    '今回棚卸日の取得（前月度末）
    rstrThisDate = Format(DateAdd("d",-1,vstrKitenday),"yyyy/mm/dd")
    
    '前月度開始日の取得
    Call csGetGetudo(rstrThisDate, apintKessanDay, apintGatsudoFlg, rstrPrevMonth)
    Call csGetGetudoDate(rstrPrevMonth, apintKessanDay, apintGatsudoFlg, xTempKitenDay, xTempEndDay)
    
    '前回棚卸日の取得（前々月度末）
    rstrPrevDate = Format(DateAdd("d",-1,xTempKitenDay),"yyyy/mm/dd")

End Sub
%>
