
<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tgf200/include_ajax.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql_tenposhokuzai.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : ajax_kick_zaikoTankaBatch.asp
'*  機能概要    : 在庫単価計算共通バッチを実行する。待ち合わせも担う。
'*  備考        : 以下の流れで処理する。
'*              : 【バッチ実行時】
'*              :   ①W_在庫単価計算対象 に登録
'*              :   ②W_バッチ実行経過 に登録
'*              :   ③在庫単価計算共通バッチ を実行
'*              : 【バッチ待ち合わせ時】
'*              :   ①W_バッチ実行経過 の処理ステータスを取得
'*              :   ②処理ステータスを返却
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************


    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Response.End
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    agstrLogName                    = apRequestDataMap.GetStr("strLogName")
    apstrLogName                    = apRequestDataMap.GetStr("strLogName")
    apintDisplayCount               = apRequestDataMap.GetInt("intDisplayCount", P_CON_MAX_COUNT_DEFAULT)
    apblnShowSupportButton          = apRequestDataMap.GetBool("blnShowSupportButton")
    apblnShowTanaSummaryInfo        = apRequestDataMap.GetBool("blnShowTanaSummaryInfo")
    apintSortOrder                  = apRequestDataMap.GetInt("intSortOrder", P_CON_SORT_ORDER_SHOKUZAI_CODE)
    apintShowShokuzaiCode           = apRequestDataMap.GetInt("intShowShokuzaiCode", P_CON_SHOW_SHOKUZAI_CODE_SHOW)
    apdateTanaoroshiDate            = apRequestDataMap.GetStr("dateTanaoroshiDate")
    apstrTanaoroshiGatsudo          = apRequestDataMap.GetStr("strTanaoroshiGatsudo")
    aplngKigyo                      = apRequestDataMap.GetLng("lngKigyo", 0)
    apintTenpo                      = apRequestDataMap.GetInt("intTenpo", 0)
    apintBumon                      = apRequestDataMap.GetInt("intBumon", 0)
    aplngHacchuBunrui               = apRequestDataMap.GetLng("lngHacchuBunrui", 0)
    apintSyokuzaiDaiBunrui          = apRequestDataMap.GetInt("intDaiBunrui", 0)
    apintSyokuzaiChuBunrui          = apRequestDataMap.GetInt("intChuBunrui", 0)
    apstrKigyoShokuzaiCodeFrom      = apRequestDataMap.GetStr("strKigyoShokuzaiCodeFrom")
    apstrKigyoShokuzaiCodeTo        = apRequestDataMap.GetStr("strKigyoShokuzaiCodeTo")
    apstrKigyoShokuzaiCode          = apRequestDataMap.GetStr("strKigyoShokuzaiCode")
    apintKigyoShokuzaiCodeMethod    = apRequestDataMap.GetInt("intKigyoShokuzaiCodeShiteiMethod", G_CON_SHITEI_METHOD_VALUE)
    apstrKigyoShokuzaiName          = apRequestDataMap.GetStr("strKigyoShokuzaiName")
    apintHanseihinKubun             = apRequestDataMap.GetInt("intHanseihinKubun", P_CON_HANSEIHIN_KUBUN_ALL)
    apintIncludeKeihiKamokuShokuzai = apRequestDataMap.GetInt("intIncludeKeihiKamokuShokuzai", P_CON_INCLUDE_KEIHI_KAMOKU_SHOKUZAI_INCLUDE)
    apintTanaoroshiInputStatus      = apRequestDataMap.GetInt("intTanaoroshiInputStatus", P_CON_TANAOROSHI_INPUT_STATUS_ALL)
    apblnShowOnlyZaikoPositive      = apRequestDataMap.GetBool("blnShowOnlyZaikoPositive")
    apblnFilterNoUseShokuzai        = apRequestDataMap.GetBool("blnFilterNoUseShokuzai")
    apintMonthOfNoUseForFilter      = apRequestDataMap.GetInt("intMonthOfNoUseForFilter", 1)
    apblnExistBumon             = apRequestDataMap.GetBool("blnExistBumon")
    apintFcMode                 = apRequestDataMap.GetInt("idSelect_Common_Mode", G_CON_FC_MODE_NORMAL)
    apintKessanDay              = apRequestDataMap.GetInt("intKessanDay", 99)
    apintGatsudoFlg             = apRequestDataMap.GetInt("intGatsudoFlg", 0)
    apstrKitenDay               = apRequestDataMap.GetStr("idSelect_Common_KitenDay")
    apstrWorkCreateDate         = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    apstrExeKickDateTime        = apRequestDataMap.GetStrNullToDefault("strExeKickDateTime", cfSetDatetimeMilliSec())
    apintCurrentPage            = apRequestDataMap.GetInt("intCurrentPage", 1)
    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")
    apdateZenTanaoroshiDate     = apRequestDataMap.GetStr("dateZenTanaoroshiDate")
    apblnExistsDiscontinued     = apRequestDataMap.GetBool("blnExistsDiscontinued")
    If apstrSourceId = "" And aplngHacchuBunrui = 0 Then
        apblnShowOnlyZaikoPositive = False
        apblnFilterNoUseShokuzai = False
    End If
    apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL   


    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then

        'メイン処理呼び出し
        Call asAjaxMain()
        
        'DB接続解除
        Call cfCloseDatabase
    Else
        'DB接続エラー
        apintResultCode = G_CON_RESULT_CODE_NG
    End If

    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Call asCreateJSON()
    Set apRequestDataMap = Nothing

Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
    Dim xCount          'W_在庫単価計算対象 登録件数
    
    '・引継パラメータ
    Dim xblnIsKick     'true：バッチ実行、false：待ち合わせ
    
    '--------------------------------------------------------
    ' 初期値
    '--------------------------------------------------------
    xCount = 0

    '--------------------------------------------------------
    ' 引継値取得
    '--------------------------------------------------------
    xblnIsKick            = apRequestDataMap.GetBool("blnIsKick")


    If xblnIsKick Then
        'バッチ実行

        '操作監視履歴作成処理（開始）
        Call cfSrchWriteLog_Param(Left(apstrExeKickDateTime, 19))

        '--------------------------------------------------------
        ' W_在庫単価計算対象 登録
        '--------------------------------------------------------
        If Not afInsertWork_ZaikoTankaWorkData(xCount) Then
            Exit Sub
        End If
        
        If xCount > 0  Then
            '--------------------------------------------------------
            ' W_バッチ実行経過 登録
            '--------------------------------------------------------
            If Not afInsertWBatchExecutionProgress() Then
                Exit Sub
            End If
        
            '--------------------------------------------------------
            ' バッチ起動
            '--------------------------------------------------------
            If Not afKickZaikoTankaBatch() Then
                Exit Sub
            End If
        
            apintResultCode = P_CON_RESULT_CODE_BATCH_PROCESSING_WAIT
    
        End If
    Else
        '待ち合わせ
    
        '--------------------------------------------------------
        ' W_バッチ実行経過 取得
        '--------------------------------------------------------
        If Not afGetShoriStatus() Then
            Exit Sub
        End If

    End If

End Sub


Function afInsertWork_ZaikoTankaWorkData(ByRef rWorkCount)
'************************************************************************
'*  関数名      : Function afInsertWork_ZaikoTankaWorkData
'*  機能概要    : 検索結果を[W_在庫単価計算対象]に登録
'*  引数        : ByRef rWorkCount [W_在庫単価計算対象]登録件数(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : ★ コピー元：asMain_MeisaiSearch
'*              : ★ 以下の点以外、コピー元とロジックが変わらないこと！！
'*              :    ・ワーク登録先   ：[W_在庫単価計算対象]
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
    Dim xblnValid
    Dim xTemp

    afInsertWork_ZaikoTankaWorkData = False
    
    
    '[M_在庫ｺﾝﾄﾛｰﾙ]情報を取得
    If Not afGetZaikoCtl(aplngKigyo, apobjZaikoCtl) Then
        Exit Function
    End If
    If aplngKigyo = 0 Then
        aplngKigyo = apobjZaikoCtl.lngKigyo
    End If
    If apblnIsTenpo Then
        apintTenpoCd = apintLogonTenpoCd
    Else
        '店舗INDEX→店舗CD
        apintTenpoCd = cfGetTenpoCd_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, aplngKigyo, apintTenpo, apblnConst_DebugMode)
    End If
    '部門特定しているか判定
    If apintBumon = 0 Then
        If apstrSourceId = "" Then
            '選択店舗に部門が存在するのに部門CDが0で渡ってきた場合は部門セレクトのエラーと判断する（検索ボタン押下時のみ）
            If Not afConfirmBumonIsSelected(aplngKigyo, apintTenpoCd) Then
                Exit Function
            End If
        End If
        apblnBumonIsSelected = True
    ElseIf apintBumon = -1 Then
        apintBumon = 0
    Else
        apblnBumonIsSelected = True
    End If
    
    ' ★コピー元差分★ 単価計算区分＝月別総平均単価 or 先入先出法 の企業が対象
    If apobjZaikoCtl.intTankaCalcKubun = P_CON_TANKA_CALC_KUBUN_AVERAGE_TANKA Or apobjZaikoCtl.intTankaCalcKubun = P_CON_TANKA_CALC_KUBUN_FIRST_IO Then
    
        '--------------------------------------------------------
        ' 在庫締処理中か否かをチェック
        '--------------------------------------------------------
        If Not afGetZaikoShimeShoriChuGatsudo(aplngKigyo, apstrShimeShoriYM) Then
            Exit Function
        End If
        If apstrShimeShoriYM <> "" Then
            '★コピー元差分★　判定だけ行い、検索処理時のajax処理側で再判定してメッセージ表示を行う
            Exit Function
        End If
    
        '--------------------------------------------------------
        ' データ不整合入力チェック
        '--------------------------------------------------------
        Select Case apobjZaikoCtl.intBunruiBetsuTanaKubun
        Case P_CON_BUNRUI_BETSU_TANA_KUBUN_SHOKUZAI
            '食材単位
            If Not afValidateExistHacchuBunruiTanaoroshi(xblnValid) Then
                Exit Function
            End If
            If Not (xblnValid) Then
                '★コピー元差分★　判定だけ行い、検索処理時のajax処理側で再判定してメッセージ表示を行う
                Exit Function
            End If
        Case P_CON_BUNRUI_BETSU_TANA_KUBUN_HACCHU_BUNRUI
            '発注分類単位
            If Not afValidateExistShokuzaiTanaoroshi(xblnValid) Then
                Exit Function
            End If
            If Not (xblnValid) Then
                '★コピー元差分★　判定だけ行い、検索処理時のajax処理側で再判定してメッセージ表示を行う
                Exit Function
            End If
        End Select
        
        '--------------------------------------------------------
        ' いろいろと算出
        '--------------------------------------------------------
        '[M_発注ｺﾝﾄﾛｰﾙ]情報を取得
        If Not afGetHacchuControl(aplngKigyo, apobjHacchuControl) Then
            Exit Function
        End If
        '・締年月の月度終了日・発注分類使用期間を取得
        Call csGetGetudoDate(apobjZaikoCtl.strShimeYM, apintKessanDay, apintGatsudoFlg, apdateHacchuBunruiUseDateFrom, apstrShimeEndDate)
        Call csGetGetudoDate(apobjZaikoCtl.strShimeYMNext2, apintKessanDay, apintGatsudoFlg, xTemp, apdateHacchuBunruiUseDateTo)
        '★コピー元差分★　使わないため不要 ・棚卸実施日の月末判定
        'apblnIsEndDate = afIsEndDate()
        '・棚卸実施月度の取得
        Call csGetGetudo(apdateTanaoroshiDate, apintKessanDay, apintGatsudoFlg, apstrTanaoroshiGatsudo)
        '★コピー元差分★　使わないため不要 ・前回棚卸日の算出
        'If Not afGetZenTanaoroshiDate(apdateZenTanaoroshiDate) Then
        '    Exit Sub
        'End If
        If apstrTanaoroshiGatsudo <= apobjZaikoCtl.strShimeYM Then
            '棚卸入力状況別表示区分を入力済み食材を表示に固定
            apintTanaoroshiInputStatus = P_CON_TANAOROSHI_INPUT_STATUS_INPUT
        End If
        
        '--------------------------------------------------------
        ' ワークテーブル内のデータ事前削除
        '--------------------------------------------------------
        If Not afDeleteWZaikoTankaCalculateTarget() Then
            Exit Function
        End If
        
        '--------------------------------------------------------
        ' 対象食材をワークテーブルに登録
        '--------------------------------------------------------
        If Not afInsertWZaikoTankaCalculateTarget(rWorkCount) Then
            Exit Function
        End If
    
    End If
    

    afInsertWork_ZaikoTankaWorkData = True
    
End Function


Function afDeleteWZaikoTankaCalculateTarget()
'************************************************************************
'*  関数名      : Function afDeleteWZaikoTankaCalculateTarget()
'*  機能概要    : [W_在庫単価計算対象]事前削除処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteWZaikoTankaCalculateTarget = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [W_在庫単価計算対象]"
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & " AND [AspitID] = ?"
    Call xParameterList.AddVarchar(apstrExeKickDateTime, 26)    '作成日時, varchar(26)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)      'AspitID, varchar(60)
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteWZaikoTankaCalculateTarget(ajax_kick_zaikoTankaBatch.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
    
    afDeleteWZaikoTankaCalculateTarget = True

End Function


Function afInsertWZaikoTankaCalculateTarget(ByRef rWorkCount)
'************************************************************************
'*  関数名      : Function afInsertWork_ZaikoTankaWorkData_Jisseki()
'*  機能概要    : [W_在庫単価計算対象]登録処理
'*  引数        : rWorkCount       : [W_在庫単価計算対象]登録件数(OUT)
'*  備考        : ★ コピー元：afInsertWork_InsertShokuzai_MeisaiSearch
'*              : ★ 以下の点以外、コピー元とロジックが変わらないこと！！
'*              :    ・ワーク登録先   ：[W_在庫単価計算対象]
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xObjArgument
    Dim xstrBeginYM
    Dim xArray
    Dim xIdx

    afInsertWZaikoTankaCalculateTarget = False
    
   
    Set xParameterList = New ParameterList
    'SQL文([W_在庫単価計算対象]へINSERT)
    xSql = xSql & "INSERT INTO [W_在庫単価計算対象] "
    xSql = xSql & "([作成日時]"
    xSql = xSql & ",[AspitID]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[部門CD]"
    xSql = xSql & ",[企業食材CD]"
    xSql = xSql & ",[当月翌月フラグ]"
    xSql = xSql & ",[計算対象区分]"
    xSql = xSql & ") "
    ' ★コピー元差分★ W_在庫単価計算対象 に必要な項目のみ
    xSql = xSql & "SELECT "
    xSql = xSql & " ? AS [作成日時]"
    xSql = xSql & ",? AS [AspitID]"
    Call xParameterList.AddVarchar(apstrExeKickDateTime, 26)    '作成日時:Varchar(26)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)      'AspitID:Nvarchar(60)
    xSql = xSql & ",[G_在庫F].[企業CD]"
    xSql = xSql & ",[G_在庫F].[店舗CD]"
    xSql = xSql & ",[G_在庫F].[部門CD]"
    xSql = xSql & ",[G_在庫F].[企業食材CD]"
    xSql = xSql & ",CASE WHEN [G_在庫F].[年月] = ? THEN 0 ELSE 1 END AS [当月翌月フラグ]"
    Call xParameterList.AddVarchar(apstrTanaoroshiGatsudo, 7)   '年月:Varchar(7)
    If apobjZaikoCtl.intTankaCalcKubun = P_CON_TANKA_CALC_KUBUN_AVERAGE_TANKA Then
        xSql = xSql & ",1 AS [計算対象区分]"
    Else
        xSql = xSql & ",2 AS [計算対象区分]"
    End If
    ' ★コピー元差分★ afInsertWork_UpdateTanka_MeisaiSearch() のG_在庫Fの抽出条件を参考
    xSql = xSql & " FROM [G_在庫F] WITH(NOLOCK)"

    xSql = xSql & " INNER JOIN "
    '食材情報サブクエリ
    xSql = xSql & "(SELECT"
    xSql = xSql & " 店舗使用食材.[企業CD]"
    xSql = xSql & ",店舗使用食材.[店舗CD]"
    xSql = xSql & ",? AS [部門CD]"
    Call xParameterList.AddNumeric(apintBumon, 4, 0)    '部門CD:Numeric(4, 0)
    xSql = xSql & ",店舗使用食材.[企業食材CD]"
    xSql = xSql & ",ISNULL(店舗使用食材.[大分類CD], 0) AS [大分類CD]"
    xSql = xSql & ",ISNULL(店舗使用食材.[中分類CD], 0) AS [中分類CD]"
    xSql = xSql & ",店舗使用食材.[取扱終了日_在庫] AS [在庫取扱終了日]"
    xSql = xSql & ",CASE WHEN (EXISTS "
    xSql = xSql & "(SELECT * FROM [M_ｵｰﾀﾞﾌﾞｯｸ] WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN [M_発注分類] WITH(NOLOCK)"
    xSql = xSql & " ON [M_発注分類].[企業CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[企業CD]"
    xSql = xSql & " AND [M_発注分類].[店舗CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[店舗CD]"
    xSql = xSql & " AND [M_発注分類].[発注分類CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD]"
    xSql = xSql & " AND [M_発注分類].[使用開始日] <= ?"
    xSql = xSql & " AND [M_発注分類].[使用終了日] >= ?"
    xSql = xSql & " AND [M_発注分類].[使用区分] IN (0, 2)"
    Call xParameterList.AddVarchar(apdateHacchuBunruiUseDateTo, 10)     '使用開始日…Varchar(10)
    Call xParameterList.AddVarchar(apdateHacchuBunruiUseDateFrom, 10)   '使用終了日…Varchar(10)
    If apobjHacchuControl.lngHacchuBunruiDispCtrl_Bumon = 1 And apintBumon > 0 Then
        xSql = xSql & " INNER JOIN [M_部門発注分類選択] WITH(NOLOCK)"
        xSql = xSql & " ON [M_部門発注分類選択].[企業CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[企業CD]"
        xSql = xSql & " AND [M_部門発注分類選択].[店舗CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[店舗CD]"
        xSql = xSql & " AND [M_部門発注分類選択].[発注分類CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD]"
        xSql = xSql & " AND [M_部門発注分類選択].[部門CD] = ?"
        xSql = xSql & " AND [M_部門発注分類選択].[業店判断ﾌﾗｸﾞ] = 1"    '1：店舗発注分類
        Call xParameterList.AddNumeric(apintBumon, 4, 0)    '部門CD:Numeric(4, 0)
    End If
    xSql = xSql & " WHERE [M_ｵｰﾀﾞﾌﾞｯｸ].[企業CD] = 店舗使用食材.[企業CD]"
    xSql = xSql & " AND [M_ｵｰﾀﾞﾌﾞｯｸ].[店舗CD] = 店舗使用食材.[店舗CD]"
    xSql = xSql & " AND [M_ｵｰﾀﾞﾌﾞｯｸ].[食材CD] = 店舗使用食材.[企業食材CD]"
    xSql = xSql & " AND [M_ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD] > 0"
    xSql = xSql & ")"
    xSql = xSql & " OR EXISTS "
    xSql = xSql & "(SELECT * FROM [M_業態ｵｰﾀﾞﾌﾞｯｸ] WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN [M_店舗] WITH(NOLOCK)"
    xSql = xSql & " ON [M_店舗].[企業CD] = [M_業態ｵｰﾀﾞﾌﾞｯｸ].[企業CD]"
    xSql = xSql & " AND [M_店舗].[業態CD] = [M_業態ｵｰﾀﾞﾌﾞｯｸ].[業態CD]"
    xSql = xSql & " INNER JOIN [M_業態発注分類] WITH(NOLOCK)"
    xSql = xSql & " ON [M_業態発注分類].[企業CD] = [M_業態ｵｰﾀﾞﾌﾞｯｸ].[企業CD]"
    xSql = xSql & " AND [M_業態発注分類].[業態CD] = [M_業態ｵｰﾀﾞﾌﾞｯｸ].[業態CD]"
    xSql = xSql & " AND [M_業態発注分類].[発注分類CD] = [M_業態ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD]"
    xSql = xSql & " AND [M_業態発注分類].[使用開始日] <= ?"
    xSql = xSql & " AND [M_業態発注分類].[使用終了日] >= ?"
    xSql = xSql & " AND [M_業態発注分類].[使用区分] IN (0, 2)"
    Call xParameterList.AddVarchar(apdateHacchuBunruiUseDateTo, 10)     '使用開始日…Varchar(10)
    Call xParameterList.AddVarchar(apdateHacchuBunruiUseDateFrom, 10)   '使用終了日…Varchar(10)
    If apobjHacchuControl.lngHacchuBunruiDispCtrl_Bumon = 1 And apintBumon > 0 Then
        xSql = xSql & " INNER JOIN [M_部門発注分類選択] WITH(NOLOCK)"
        xSql = xSql & " ON [M_部門発注分類選択].[企業CD] = [M_店舗].[企業CD]"
        xSql = xSql & " AND [M_部門発注分類選択].[店舗CD] = [M_店舗].[店舗CD]"
        xSql = xSql & " AND [M_部門発注分類選択].[発注分類CD] = [M_業態ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD]"
        xSql = xSql & " AND [M_部門発注分類選択].[部門CD] = ?"
        xSql = xSql & " AND [M_部門発注分類選択].[業店判断ﾌﾗｸﾞ] = 0"    '0：業態発注分類
        Call xParameterList.AddNumeric(apintBumon, 4, 0)    '部門CD:Numeric(4, 0)
    End If
    xSql = xSql & " WHERE [M_店舗].[企業CD] = 店舗使用食材.[企業CD]"
    xSql = xSql & " AND [M_店舗].[店舗CD] = 店舗使用食材.[店舗CD]"
    xSql = xSql & " AND [M_業態ｵｰﾀﾞﾌﾞｯｸ].[食材CD] = 店舗使用食材.[企業食材CD]"
    xSql = xSql & " AND [M_業態ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD] > 0"
    xSql = xSql & ")"
    xSql = xSql & ")"
    xSql = xSql & " THEN 1"
    xSql = xSql & " ELSE 0"
    xSql = xSql & " END AS 発注分類有無"
    xSql = xSql & " FROM "
    ' ★コピー元差分★ ▼一時テーブルには登録しないで直接取得する▼
    xSql = xSql & "(SELECT 企業CD"
    xSql = xSql & ", 店舗CD"
    xSql = xSql & ", 企業食材CD"
    xSql = xSql & ", 大分類CD"
    xSql = xSql & ", 中分類CD"
    xSql = xSql & ", 取扱終了日_在庫"
    Set xObjArgument = New Argument_TenpoShiyoShokuzai 
    xObjArgument.Select_KigyoItem = True
    xObjArgument.Select_ShiiresakiItem = True
    '売価情報は後で更新
    xObjArgument.Select_BaikaItem = False
    xSql = xSql & " FROM (" & cfGetSubQuery_TenpoShiyoShokuzai(aplngKigyo,apintTenpoCd,xObjArgument) & ") AS 店舗使用食材"
    Set xObjArgument = Nothing
    xSql = xSql & " WHERE 店舗使用食材.[開始日] <= ?"
    xSql = xSql & " AND 店舗使用食材.[終了日] > ?"
    Call xParameterList.AddVarchar(apdateTanaoroshiDate, 10)    '開始日:Varchar(10) ※棚卸実施日
    Call xParameterList.AddVarchar(apdateTanaoroshiDate, 10)    '終了日:Varchar(10) ※棚卸実施日
    '削除予定食材は除外
    xSql = xSql & " AND 店舗使用食材.[削除予定日付] = '9999/99/99'"
    '検索条件：企業
    xSql = xSql & " AND 店舗使用食材.[企業CD] = ?"
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)            '企業CD:Numeric(8, 0)
    '検索条件：店舗
    xSql = xSql & " AND 店舗使用食材.[店舗CD] = ?"
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)          '店舗CD:Numeric(4, 0)
    '検索条件：食材大分類
    If apintSyokuzaiDaiBunrui > 0 Then
        xSql = xSql & " AND 店舗使用食材.[大分類CD] = ?"
        Call xParameterList.AddNumeric(apintSyokuzaiDaiBunrui, 4, 0)    '大分類CD:Numeric(4, 0)
    End If
    '検索条件：食材中分類
    If apintSyokuzaiChuBunrui > 0 Then
        xSql = xSql & " AND 店舗使用食材.[中分類CD] = ?"
        Call xParameterList.AddNumeric(apintSyokuzaiChuBunrui, 4, 0)    '中分類CD:Numeric(4, 0)
    End If
    '検索条件：企業食材コード
    Select Case apintKigyoShokuzaiCodeMethod
    Case G_CON_SHITEI_METHOD_VALUE
        If apstrKigyoShokuzaiCodeFrom <> "" Then
            xSql = xSql & " AND 店舗使用食材.[企業食材CD] = ?"
            Call xParameterList.AddVarchar(apstrKigyoShokuzaiCodeFrom, 13)      '企業食材CD:Varchar(13)
        End If
    Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
        If apstrKigyoShokuzaiCodeFrom <> "" Then
            xSql = xSql & " AND CONVERT(Varchar, 店舗使用食材.[企業食材CD]) LIKE ?"
            Call xParameterList.AddVarchar(apstrKigyoShokuzaiCodeFrom & "%", 14)'企業食材CD:Varchar(13)
        End If
    Case G_CON_SHITEI_METHOD_RANGE
        If apstrKigyoShokuzaiCodeFrom <> "" Then
            xSql = xSql & " AND 店舗使用食材.[企業食材CD] >= ?"
            Call xParameterList.AddVarchar(apstrKigyoShokuzaiCodeFrom, 13)      '企業食材CD:Varchar(13)
        End If
        If apstrKigyoShokuzaiCodeTo <> "" Then
            xSql = xSql & " AND 店舗使用食材.[企業食材CD] <= ?"
            Call xParameterList.AddVarchar(apstrKigyoShokuzaiCodeTo, 13)        '企業食材CD:Varchar(13)
        End If
    Case G_CON_SHITEI_METHOD_MULTIPLE
        If apstrKigyoShokuzaiCode <> "" Then
            Call csOutputLogDebug("afInsertWork_InsertShokuzai_MeisaiSearch(kensakuLoad_meisai.asp)", "apstrKigyoShokuzaiCode=" & apstrKigyoShokuzaiCode, apblnConst_DebugMode)
            xArray = Split(apstrKigyoShokuzaiCode, vbLf)
            xSql = xSql & " AND 店舗使用食材.[企業食材CD] IN ("
            For xIdx = 0 To UBound(xArray)
                If xIdx > 0 Then
                    xSql = xSql & ", ?"
                Else
                    xSql = xSql & "?"
                End If
                Call xParameterList.AddVarchar(Trim(xArray(xIdx)), 13)          '企業食材CD:Varchar(13)
            Next
            xSql = xSql & ")"
        End If
    End Select
    '検索条件：企業食材名称
    If apstrKigyoShokuzaiName <> "" Then
        xSql = xSql & " AND (店舗使用食材.[企業食材名称] LIKE ? OR 店舗使用食材.[企業食材ｶﾅ名称] LIKE ?)"
        Call xParameterList.AddVarchar("%" & apstrKigyoShokuzaiName & "%", 52)  '企業食材名称:Varchar(50)
        Call xParameterList.AddVarchar("%" & apstrKigyoShokuzaiName & "%", 52)  '企業食材ｶﾅ名称:Varchar(50)
    End If
    '検索条件：半製品区分
    Select Case apintHanseihinKubun
    Case P_CON_HANSEIHIN_KUBUN_SHOKUZAI_ONLY
        xSql = xSql & " AND (    店舗使用食材.[半製品区分] = 0"
        xSql = xSql & "      OR (    店舗使用食材.[半製品区分] = 1"
        xSql = xSql & "          AND 店舗使用食材.[ロス管理対象区分] <> 0"
        xSql = xSql & "          AND (店舗使用食材.[配送区分] <> 0 OR 店舗使用食材.[配送部門CD] <> 0)"
        xSql = xSql & "         ) "
        xSql = xSql & "     ) "
    Case P_CON_HANSEIHIN_KUBUN_HANSEIHIN_ONLY
        xSql = xSql & " AND 店舗使用食材.[半製品区分] = 1"
        xSql = xSql & " AND 店舗使用食材.[ロス管理対象区分] <> 0"
        xSql = xSql & " AND 店舗使用食材.[配送区分] = 0"
        xSql = xSql & " AND 店舗使用食材.[配送部門CD] = 0"
    Case P_CON_HANSEIHIN_KUBUN_ALL
        xSql = xSql & " AND (店舗使用食材.[半製品区分] = 0 OR 店舗使用食材.[ロス管理対象区分] <> 0)"
    End Select
    ' ★コピー元差分★ ▲一時テーブルには登録しないで直接取得する▲
    xSql = xSql & "  ) AS 店舗使用食材"
    xSql = xSql & ") AS 食材情報"

    ' ★コピー元差分★ afInsertWork_UpdateTanka_MeisaiSearch() のG_在庫Fの抽出条件を参考
    xSql = xSql & " ON  食材情報.[企業CD] = [G_在庫F].[企業CD]"
    xSql = xSql & " AND 食材情報.[店舗CD] = [G_在庫F].[店舗CD]"
    If apobjZaikoCtl.intTankaCalcKubunBT = P_CON_TANKA_CALC_KUBUN_BT_BUMON Then
        xSql = xSql & " AND 食材情報.[部門CD] = [G_在庫F].[部門CD]"
    End If
    xSql = xSql & " AND 食材情報.[企業食材CD] = [G_在庫F].[企業食材CD]"

    If aplngHacchuBunrui > 0 And aplngHacchuBunrui < 20000 Then
        '発注分類指定時
        'VM_店舗ｵｰﾀﾞﾌﾞｯｸ
        xSql = xSql & " LEFT JOIN [VM_店舗ｵｰﾀﾞﾌﾞｯｸ]"
        xSql = xSql & " ON [VM_店舗ｵｰﾀﾞﾌﾞｯｸ].[企業CD] = 食材情報.[企業CD]"
        xSql = xSql & " AND [VM_店舗ｵｰﾀﾞﾌﾞｯｸ].[店舗CD] = 食材情報.[店舗CD]"
        xSql = xSql & " AND [VM_店舗ｵｰﾀﾞﾌﾞｯｸ].[食材CD] = 食材情報.[企業食材CD]"
        If apobjHacchuControl.lngHacchuBunruiDispCtrl_Bumon = 1 And apintBumon > 0 Then
            xSql = xSql & " AND EXISTS "
            xSql = xSql & "(SELECT * FROM [M_部門発注分類選択] WITH(NOLOCK)"
            xSql = xSql & " WHERE [M_部門発注分類選択].[企業CD] = [VM_店舗ｵｰﾀﾞﾌﾞｯｸ].[企業CD]"
            xSql = xSql & " AND [M_部門発注分類選択].[店舗CD] = [VM_店舗ｵｰﾀﾞﾌﾞｯｸ].[店舗CD]"
            xSql = xSql & " AND [M_部門発注分類選択].[部門CD] = ?"
            xSql = xSql & " AND [M_部門発注分類選択].[発注分類CD] = [VM_店舗ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD]"
            xSql = xSql & " AND [M_部門発注分類選択].[業店判断ﾌﾗｸﾞ] = CASE [VM_店舗ｵｰﾀﾞﾌﾞｯｸ].[登録区分] WHEN 0 THEN 1 WHEN 1 THEN 0 END"
            xSql = xSql & ")"
            Call xParameterList.AddNumeric(apintBumon, 4, 0)    '部門CD:Numeric(4, 0)
        End If
    End If
    'WHERE句
    xSql = xSql & " WHERE 食材情報.[企業CD] = ?"
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)            '企業CD:Numeric(8, 0)
    If apobjZaikoCtl.intTanaRironUseKubun = P_CON_TANA_RIRON_USE_KUBUN_ZERO Then
        'M_在庫ｺﾝﾄﾛｰﾙ.棚卸理論値使用区分＝0（棚卸数=0とする）
        If apintTanaoroshiInputStatus <> P_CON_TANAOROSHI_INPUT_STATUS_INPUT Then
            xSql = xSql & " AND 食材情報.在庫取扱終了日 >= ?"
            Call xParameterList.AddVarchar(apdateTanaoroshiDate, 10)    '在庫取扱終了日:Varchar(10) ※棚卸実施日
        End If
    End If
    '検索条件：発注分類
    If aplngHacchuBunrui > 0 And aplngHacchuBunrui < 20000 Then
        '発注分類指定
        If apblnShowOnlyZaikoPositive Or apblnFilterNoUseShokuzai Then
            xSql = xSql & " AND (([VM_店舗ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD] = ? AND [VM_店舗ｵｰﾀﾞﾌﾞｯｸ].[登録区分] = ?)"
            xSql = xSql & " OR ([VM_店舗ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD] IS NULL AND EXISTS "
            xSql = xSql & "(SELECT * FROM [G_在庫F] WITH(NOLOCK)"
            xSql = xSql & " WHERE [G_在庫F].[企業CD] = 食材情報.[企業CD]"
            xSql = xSql & " AND [G_在庫F].[店舗CD] = 食材情報.[店舗CD]"
            xSql = xSql & " AND [G_在庫F].[部門CD] = 食材情報.[部門CD]"
            xSql = xSql & " AND [G_在庫F].[企業食材CD] = 食材情報.[企業食材CD]"
            xSql = xSql & ")"
            xSql = xSql & ")"
            xSql = xSql & ")"
        Else
            xSql = xSql & " AND ([VM_店舗ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD] = ? AND [VM_店舗ｵｰﾀﾞﾌﾞｯｸ].[登録区分] = ?)"
        End If
        If aplngHacchuBunrui > 0 And aplngHacchuBunrui < 10000 Then
            '店舗発注分類
            Call xParameterList.AddNumeric(aplngHacchuBunrui, 4, 0)         '発注分類CD:Numeric(4, 0)
            Call xParameterList.AddInteger(0)                               '登録区分:Integer
        Else
            '業態発注分類
            Call xParameterList.AddNumeric(aplngHacchuBunrui - 10000, 4, 0) '発注分類CD:Numeric(4, 0)
            Call xParameterList.AddInteger(1)                               '登録区分:Integer
        End If
    ElseIf aplngHacchuBunrui = G_CON_HACCHU_BUNRUI_TG_VALUE_NOT_INCLUDED Then
        '888888888:"いずれの発注分類にも含まれない食材"
        xSql = xSql & " AND 食材情報.発注分類有無 = 0"
    ElseIf aplngHacchuBunrui = G_CON_HACCHU_BUNRUI_TG_VALUE_INCLUDED_ANY Then
        '999999999:"いずれかの発注分類に含まれる食材"
        If apblnShowOnlyZaikoPositive Or apblnFilterNoUseShokuzai Then
            'いずれかの発注分類に含まれる食材＋指定発注分類以外⇒全部
        Else
            xSql = xSql & " AND 食材情報.発注分類有無 = 1"
        End If
    End If

    ' ★コピー元差分★ DELETEではなく登録時に除外
    If apintIncludeKeihiKamokuShokuzai = P_CON_INCLUDE_KEIHI_KAMOKU_SHOKUZAI_EXCLUDE Then
        '経費科目食材を含まない場合 → ★コピー元差分★ 左記以外を抽出
        xSql = xSql & " AND NOT EXISTS "
        xSql = xSql & "(SELECT * FROM [M_科目] WITH(NOLOCK, INDEX(IDX_M_科目1))"
        xSql = xSql & " LEFT JOIN [M_科目変換設定] AS 変換1 WITH(NOLOCK)"
        xSql = xSql & " ON 変換1.[企業CD] = 食材情報.[企業CD]"
        xSql = xSql & " AND 変換1.[店舗CD] = ?"
        xSql = xSql & " AND 変換1.[部門CD] = ?"
        xSql = xSql & " AND 変換1.[大分類CD] = 食材情報.[大分類CD]"
        xSql = xSql & " AND 変換1.[中分類CD] = 食材情報.[中分類CD]"
        Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(apintBumon, 4, 0)        '部門CD:Numeric(4, 0)
        xSql = xSql & " LEFT JOIN [M_科目変換設定] AS 変換2 WITH(NOLOCK)"
        xSql = xSql & " ON 変換2.[企業CD] = 食材情報.[企業CD]"
        xSql = xSql & " AND 変換2.[店舗CD] = ?"
        xSql = xSql & " AND 変換2.[部門CD] = ?"
        xSql = xSql & " AND 変換2.[大分類CD] = 食材情報.[大分類CD]"
        xSql = xSql & " AND 変換2.[中分類CD] = 0"
        Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(apintBumon, 4, 0)        '部門CD:Numeric(4, 0)
        xSql = xSql & " LEFT JOIN [M_科目変換設定] AS 変換3 WITH(NOLOCK)"
        xSql = xSql & " ON 変換3.[企業CD] = 食材情報.[企業CD]"
        xSql = xSql & " AND 変換3.[店舗CD] = 0"
        xSql = xSql & " AND 変換3.[部門CD] = ?"
        xSql = xSql & " AND 変換3.[大分類CD] = 食材情報.[大分類CD]"
        xSql = xSql & " AND 変換3.[中分類CD] = 食材情報.[中分類CD]"
        Call xParameterList.AddNumeric(apintBumon, 4, 0)        '部門CD:Numeric(4, 0)
        xSql = xSql & " LEFT JOIN [M_科目変換設定] AS 変換4 WITH(NOLOCK)"
        xSql = xSql & " ON 変換4.[企業CD] = 食材情報.[企業CD]"
        xSql = xSql & " AND 変換4.[店舗CD] = 0"
        xSql = xSql & " AND 変換4.[部門CD] = ?"
        xSql = xSql & " AND 変換4.[大分類CD] = 食材情報.[大分類CD]"
        xSql = xSql & " AND 変換4.[中分類CD] = 0"
        Call xParameterList.AddNumeric(apintBumon, 4, 0)        '部門CD:Numeric(4, 0)
        xSql = xSql & " LEFT JOIN [M_大分類] WITH(NOLOCK)"
        xSql = xSql & " ON [M_大分類].[企業CD] = 食材情報.[企業CD]"
        xSql = xSql & " AND [M_大分類].[大分類CD] = 食材情報.[大分類CD]"
        xSql = xSql & " WHERE [M_科目].[企業CD] = 食材情報.[企業CD]"
        xSql = xSql & " AND [M_科目].[科目CD] = ISNULL(変換1.[変換後科目CD],ISNULL(変換2.[変換後科目CD],ISNULL(変換3.[変換後科目CD],ISNULL(変換4.[変換後科目CD],[M_大分類].[科目CD]))))"
        xSql = xSql & " AND [M_科目].[経費区分] = 1"
        xSql = xSql & ")"
    End If

    ' ★コピー元差分★ DELETEではなく登録時に除外
    '検索条件：棚卸入力状況
    Select Case apintTanaoroshiInputStatus
    Case P_CON_TANAOROSHI_INPUT_STATUS_NOT_INPUT
        '棚卸入力ありの食材を削除 → ★コピー元差分★ 左記以外を抽出
        xSql = xSql & " AND NOT EXISTS "
        xSql = xSql & "(SELECT * FROM [G_棚卸F] WITH(NOLOCK)"
        xSql = xSql & " WHERE [G_棚卸F].[企業CD] = 食材情報.[企業CD]"
        xSql = xSql & " AND [G_棚卸F].[店舗CD] = 食材情報.[店舗CD]"
        xSql = xSql & " AND [G_棚卸F].[部門CD] = 食材情報.[部門CD]"
        xSql = xSql & " AND [G_棚卸F].[年月日] = ? "
        Call xParameterList.AddVarchar(apdateTanaoroshiDate, 10)    '年月日:Varchar(10) ※棚卸実施日
        xSql = xSql & " AND [G_棚卸F].[企業食材CD] = 食材情報.[企業食材CD]"
        xSql = xSql & ")"
    Case P_CON_TANAOROSHI_INPUT_STATUS_INPUT
        '棚卸入力のない食材を削除 → ★コピー元差分★ 左記以外を抽出
        xSql = xSql & " AND EXISTS "
        xSql = xSql & "(SELECT * FROM [G_棚卸F] WITH(NOLOCK)"
        xSql = xSql & " WHERE [G_棚卸F].[企業CD] = 食材情報.[企業CD]"
        xSql = xSql & " AND [G_棚卸F].[店舗CD] = 食材情報.[店舗CD]"
        xSql = xSql & " AND [G_棚卸F].[部門CD] = 食材情報.[部門CD]"
        xSql = xSql & " AND [G_棚卸F].[年月日] = ? "
        Call xParameterList.AddVarchar(apdateTanaoroshiDate, 10)    '年月日:Varchar(10) ※棚卸実施日
        xSql = xSql & " AND [G_棚卸F].[企業食材CD] = 食材情報.[企業食材CD]"
        xSql = xSql & ")"
    Case P_CON_TANAOROSHI_INPUT_STATUS_ALL
    End Select

    ' ★コピー元差分★ DELETEではなく登録時に除外
    '検索条件：未使用食材絞込
    If apblnFilterNoUseShokuzai Then
        xstrBeginYM = Left(cfFormatDateYMD(DateAdd("m", (1 - apintMonthOfNoUseForFilter), apstrTanaoroshiGatsudo & "/01")), 7)
        'SQL文(発注分類未設定食材について、指定期間で動きが無い食材を削除) → ★コピー元差分★ 左記以外を抽出
        xSql = xSql & " AND ( "
        If aplngHacchuBunrui > 0 And aplngHacchuBunrui < 20000 Then
            '発注分類指定時（発注分類1つ固定）
            xSql = xSql & " [VM_店舗ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD] IS NOT NULL "
        Else
            xSql = xSql & " CASE 食材情報.発注分類有無 WHEN 0 THEN NULL WHEN 1 THEN 9999 END IS NOT NULL "
        End If
        xSql = xSql & " OR "
        If True Then
            '指定月度が在庫年月の翌月の場合、翌月項目の動きをチェック
            xSql = xSql & "(EXISTS "
            xSql = xSql & "(SELECT * FROM [G_在庫F] WITH(NOLOCK)"
            xSql = xSql & " WHERE [G_在庫F].[企業CD] = 食材情報.[企業CD]"
            xSql = xSql & " AND [G_在庫F].[店舗CD] = 食材情報.[店舗CD]"
            xSql = xSql & " AND [G_在庫F].[部門CD] = 食材情報.[部門CD]"
            xSql = xSql & " AND [G_在庫F].[企業食材CD] = 食材情報.[企業食材CD]"
            xSql = xSql & " AND [G_在庫F].[年月] < ?"
            Call xParameterList.AddVarchar(apstrTanaoroshiGatsudo, 7)   '年月:Varchar(7)
            xSql = xSql & " AND"
            xSql = xSql & " (  [G_在庫F].[当月末棚卸数] <> 0"
            xSql = xSql & " OR [G_在庫F].[翌月仕入入庫数] <> 0"
            xSql = xSql & " OR [G_在庫F].[翌月本部移動入庫数] <> 0"
            xSql = xSql & " OR [G_在庫F].[翌月移動入庫数] <> 0"
            xSql = xSql & " OR [G_在庫F].[翌月移動出庫数] <> 0"
            xSql = xSql & " OR [G_在庫F].[翌月売上出庫数] <> 0"
            xSql = xSql & " OR [G_在庫F].[翌月入力出庫数] <> 0"
            xSql = xSql & " OR [G_在庫F].[翌月ﾒﾆｭｰ廃棄数] <> 0"
            xSql = xSql & " OR [G_在庫F].[翌月食材廃棄数] <> 0"
            xSql = xSql & " OR [G_在庫F].[翌月棚卸出庫数] <> 0"
            xSql = xSql & " OR [G_在庫F].[翌月生産出庫数] <> 0"
            xSql = xSql & " OR [G_在庫F].[翌月生産入庫数] <> 0"
            xSql = xSql & " )"
            xSql = xSql & ")"
        End If
        If True Then
            '在庫年月が検査開始月度～指定月度の場合、当月項目の動きをチェック
            xSql = xSql & " OR EXISTS "
            xSql = xSql & "(SELECT * FROM [G_在庫F] WITH(NOLOCK)"
            xSql = xSql & " WHERE [G_在庫F].[企業CD] = 食材情報.[企業CD]"
            xSql = xSql & " AND [G_在庫F].[店舗CD] = 食材情報.[店舗CD]"
            xSql = xSql & " AND [G_在庫F].[部門CD] = 食材情報.[部門CD]"
            xSql = xSql & " AND [G_在庫F].[企業食材CD] = 食材情報.[企業食材CD]"
            xSql = xSql & " AND [G_在庫F].[年月] BETWEEN ? AND ?"
            Call xParameterList.AddVarchar(xstrBeginYM, 7)              '年月:Varchar(7)
            Call xParameterList.AddVarchar(apstrTanaoroshiGatsudo, 7)   '年月:Varchar(7)
            xSql = xSql & " AND"
            xSql = xSql & " (  [G_在庫F].[前月末棚卸数] <> 0"
            xSql = xSql & " OR [G_在庫F].[当月仕入入庫数] <> 0"
            xSql = xSql & " OR [G_在庫F].[当月本部移動入庫数] <> 0"
            xSql = xSql & " OR [G_在庫F].[当月移動入庫数] <> 0"
            xSql = xSql & " OR [G_在庫F].[当月移動出庫数] <> 0"
            xSql = xSql & " OR [G_在庫F].[当月売上出庫数] <> 0"
            xSql = xSql & " OR [G_在庫F].[当月入力出庫数] <> 0"
            xSql = xSql & " OR [G_在庫F].[当月ﾒﾆｭｰ廃棄数] <> 0"
            xSql = xSql & " OR [G_在庫F].[当月食材廃棄数] <> 0"
            xSql = xSql & " OR [G_在庫F].[当月棚卸出庫数] <> 0"
            xSql = xSql & " OR [G_在庫F].[当月生産出庫数] <> 0"
            xSql = xSql & " OR [G_在庫F].[当月生産入庫数] <> 0"
            xSql = xSql & " )"
            xSql = xSql & ")"
        End If
        If xstrBeginYM <= apobjZaikoCtl.strShimeYM Then
            '検査開始月度が締年月以前の場合、在庫履歴の動きをチェック
            xSql = xSql & " OR EXISTS "
            xSql = xSql & " (SELECT * FROM [G_在庫履歴F] WITH(NOLOCK)"
            xSql = xSql & " WHERE [G_在庫履歴F].[企業CD] = 食材情報.[企業CD]"
            xSql = xSql & " AND [G_在庫履歴F].[店舗CD] = 食材情報.[店舗CD]"
            xSql = xSql & " AND [G_在庫履歴F].[部門CD] = 食材情報.[部門CD]"
            xSql = xSql & " AND [G_在庫履歴F].[企業食材CD] = 食材情報.[企業食材CD]"
            xSql = xSql & " AND [G_在庫履歴F].[年月] BETWEEN ? AND ?"
            Call xParameterList.AddVarchar(xstrBeginYM, 7)              '年月:Varchar(7)
            Call xParameterList.AddVarchar(apstrTanaoroshiGatsudo, 7)   '年月:Varchar(7)
            xSql = xSql & " AND"
            xSql = xSql & " (  [G_在庫履歴F].[前月末棚卸数] <> 0"
            xSql = xSql & " OR [G_在庫履歴F].[当月仕入入庫数] <> 0"
            xSql = xSql & " OR [G_在庫履歴F].[当月本部移動入庫数] <> 0"
            xSql = xSql & " OR [G_在庫履歴F].[当月移動入庫数] <> 0"
            xSql = xSql & " OR [G_在庫履歴F].[当月移動出庫数] <> 0"
            xSql = xSql & " OR [G_在庫履歴F].[当月売上出庫数] <> 0"
            xSql = xSql & " OR [G_在庫履歴F].[当月入力出庫数] <> 0"
            xSql = xSql & " OR [G_在庫履歴F].[当月ﾒﾆｭｰ廃棄数] <> 0"
            xSql = xSql & " OR [G_在庫履歴F].[当月食材廃棄数] <> 0"
            xSql = xSql & " OR [G_在庫履歴F].[当月棚卸出庫数] <> 0"
            xSql = xSql & " OR [G_在庫履歴F].[当月生産出庫数] <> 0"
            xSql = xSql & " OR [G_在庫履歴F].[当月生産入庫数] <> 0"
            xSql = xSql & " )"
            xSql = xSql & ")"
        End If
        xSql = xSql & "  )"
        xSql = xSql & ")"
    End If

    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    'INSERT実行
    Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afInsertWZaikoTankaCalculateTarget")
    Call csSQLMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afInsertWZaikoTankaCalculateTarget", xSql, xParameterList)
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWZaikoTankaCalculateTarget(ajax_kick_zaikoTankaBatch.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rWorkCount = xDBResult.RecordCnt
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

    afInsertWZaikoTankaCalculateTarget = True

End Function


Function afDeleteWBatchExecutionProgress()
'************************************************************************
'*  関数名      : Function afDeleteWBatchExecutionProgress()
'*  機能概要    : [W_バッチ実行経過]事前削除処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteWBatchExecutionProgress = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [W_バッチ実行経過]"
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & " AND [AspitID] = ?"
    Call xParameterList.AddVarchar(apstrExeKickDateTime, 26)    '作成日時, varchar(26)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)      'AspitID, varchar(60)
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteWBatchExecutionProgress(ajax_kick_zaikoTankaBatch.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
    
    afDeleteWBatchExecutionProgress = True

End Function


Function afInsertWBatchExecutionProgress()
'************************************************************************
'*  関数名      : Function afInsertWBatchExecutionProgress()
'*  機能概要    : [W_バッチ実行経過]登録処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertWBatchExecutionProgress = False

    ' ワーク事前削除
    If Not afDeleteWBatchExecutionProgress() Then
        Exit Function
    End If

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [W_バッチ実行経過] ("
    xSql = xSql & "  [作成日時]"
    xSql = xSql & " ,[AspitId]"
    xSql = xSql & " ,[実行ユーザID]"
    xSql = xSql & " ,[ログオン利用者区分]"
    xSql = xSql & " ,[作業ユーザ企業CD]"
    xSql = xSql & " ,[作業ユーザ店舗CD]"
    xSql = xSql & ") VALUES ( "
    xSql = xSql & "   ? "
    Call xParameterList.AddVarchar(apstrExeKickDateTime, 26)    '作成日時, varchar(26)
    xSql = xSql & " , ? "
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)      'AspitID, varchar(60)
    xSql = xSql & " , ? "
    Call xParameterList.AddVarchar(SESSION("LogonId"), 8)       '実行ユーザID, varchar(8)
    xSql = xSql & " , ? "
    Call xParameterList.AddNumeric(SESSION("ComType"), 1, 0)    'ログオン利用者区分, numeric(1,0)
    xSql = xSql & " , ? "
    Call xParameterList.AddNumeric(SESSION("WK_ComCD"), 8, 0)   '作業ユーザ企業CD, numeric(8,0)
    xSql = xSql & " , ? "
    Call xParameterList.AddNumeric(SESSION("WK_BrcCD"), 4, 0)   '作業ユーザ店舗CD, numeric(4,0)
    xSql = xSql & " )"
        
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWBatchExecutionProgress(ajax_kick_zaikoTankaBatch.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

    afInsertWBatchExecutionProgress = True

End Function


Function afGetShoriStatus()
'************************************************************************
'*  関数名      : Function afGetShoriStatus()
'*  機能概要    : W_バッチ実行経過の[処理ステータス]を取得
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xlngShoriStatus
    
    afGetShoriStatus = False

    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & "SELECT 処理ステータス "
    xSql = xSql & " FROM [W_バッチ実行経過] WITH(NOLOCK)"
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & "   AND [AspitId] = ?"
    Call xParameterList.AddVarchar(apstrExeKickDateTime, 26)    '作成日時, varchar(26)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)      'AspitID , varchar(60)
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetShoriStatus(ajax_kick_zaikoTankaBatch.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        '[バッチ処理進捗率]よりメッセージの判断を行う
        xlngShoriStatus = CLng(xDBResult.FirstData)
        If xlngShoriStatus < 100 Then
            apintResultCode = P_CON_RESULT_CODE_BATCH_PROCESSING_WAIT
        ElseIf xlngShoriStatus = 100 Then
            apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

    afGetShoriStatus = True
    
End Function


Function afKickZaikoTankaBatch()
'************************************************************************
'*  関数名      : Sub afKickZaikoTankaBatch()
'*  機能概要    : 在庫単価計算共通バッチ起動処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
    Dim xExe        '実行するバッチコマンドのフルパス＋引数
    Dim xWshShell   'WScript.Shellオブジェクト
    
    afKickZaikoTankaBatch = False

    'ZaikoTanka_Batch.exe (作成日時) (AspitId)
    xExe = ""
    xExe = xExe & SERVER_EXEPATH & "\BATCH\ZaikoTanka_Batch\ZaikoTanka_Batch.exe"
    xExe = xExe & " """ & apstrExeKickDateTime & """"
    xExe = xExe & " """ & SESSION("AspitID") & """"
    If agblnDebugMode Then
        Call csWriteDebugLog("afKickZaikoTankaBatch(ajax_kick_zaikoTankaBatch.asp)", "xExe=" & xExe)
    End If
    
On Error Resume Next 'Require For ExecuteBatch : バッチ起動の為に必要
    
    'EXE実行
    Set xWshShell = Server.CreateObject("WScript.Shell")
    xWshShell.Run xExe
    Set xWshShell = Nothing
    If err <> 0 Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Call csWriteErrorLog("afKickZaikoTankaBatch(ajax_kick_zaikoTankaBatch.asp)", "バッチ起動エラー:" & err.Description)
        Exit Function
    End If

On Error GoTo 0

    afKickZaikoTankaBatch = True

End Function 


Sub asCreateJSON()
'************************************************************************
'*  関数名      : Sub asCreateJSON()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
    Dim xMessage
    Select Case apintResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL , P_CON_RESULT_CODE_BATCH_PROCESSING_WAIT
        xMessage = ""
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        '"現在アクセスが集中しているか、処理に時間がかかっている可能性があります。<br>大変申し訳ありませんが、 しばらく時間をあけてから再度実行してください。<br>※検索条件がある場合は項目を絞り込んでから再度実行してください。"
        xMessage = MSG_ERR001
    Case Else
        '"データの取得に失敗しました。<br>再度実行してください。<br>問題が解決しない場合は、お手数ですがアスピットまでお問い合わせください。"
        xMessage = MSG_ERR057
    End Select
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "intResultCode"      : <% cwStr(apintResultCode) %>
,"strResultMessage"   : "<% Response.Write xMessage %>"
,"strExeKickDateTime" : "<% cwStr(apstrExeKickDateTime) %>"
}
<%
End Sub
%>