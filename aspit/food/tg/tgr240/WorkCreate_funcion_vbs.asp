<!-- WorkCreate_funcion_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
'************************************************************************
'*  ファイル名  : WorkCreate_funcion_vbs.asp
'*  機能概要    : ワーク作成時に使用する関数
'*  備考        : 明細表示と共通で使用する為preview_ajax.aspから
'*              : ワーク作成用の関数を分離
'*  更新履歴    : Rev 15.3.6 新在庫棚卸管理システム対応 新規作成 by 森川
'*              : Rev 15.4.3 レスポンス対応(ワーク作成処理を分割) by 福岡
'*              : Rev 15.9.2 実棚未入力の食材を集計値に含まない条件の場合も理論値で集計表示される不具合対応 by 高木
'*              : Rev 18.2.28 No.18_007 棚卸集計表のタイムアウトエラー改善(s-825) by 西野
'*              : Rev 22.2.18  No.240 棚卸入力における半製品の評価単価自動更新（s-1100） by 鈴木
'*              : Rev 23.3.2 V2A9-398 棚卸関連機能の改修（先行着手分） by 村山
'*              : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'*              : Rev 25.6.23 V2A9-1042 棚卸金額参照テーブルの標準化（s-1323） by 中間
'************************************************************************
'■変数宣言（ワーク作成時に使用）
'キー項目判断用
Dim apblnIsKey_Tenpo        
Dim apblnIsKey_Bumon
Dim apblnIsKey_Kamoku
Dim apblnIsKey_Daibunrui

'帳票表示設定取得関数用
Dim xstrJoinSql
Dim xstrItemKigyoCD_L
Dim xstrItemKigyoNM_L
Dim xstrItemKigyoDisp_R
Dim xstrItemTenpoNM

'--企業毎にセットする値--
'企業関連情報
Dim apTempKigyoCd         '企業CD
Dim apTempKessanDay       '決算日
Dim apTempGatsudoFlg      '月度フラグ
Dim apTempKitenDay        '基点日
Dim apTempEndDay          '月度終了日
'在庫関連情報
Dim apTempTankaCalcKubun        '単価計算区分
Dim apTempTankaCalcKubun_2      '単価計算区分2
Dim apTempShimeYM               '締年月
Dim apTempKeihiCheckKubun       '経費科目在庫計上区分
Dim apTempTheoreticalValueKubun '棚卸理論値使用区分
Dim apTempTankaCalcKubun_Han    '単価計算区分_半製品
Dim apTempZeikomiTankaDispKbn   '税込食材単価金額表示区分

Dim OwnKigyoThisTanaoroshidate  '自企業今回棚卸日（SVRログイン時に使用）

Dim apdatePrev_PrevTanaoroshidate   '前々回棚卸日
apdatePrev_PrevTanaoroshidate = ""




Function afDeleteWork_TanaoroshiShukeihyo()
'************************************************************************
'*  関数名      : Function afDeleteWork_TanaoroshiShukeihyo
'*  機能概要    : ワークテーブル[SVG_棚卸集計表2014]内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.8.6 新規作成 by森川
'*              : Rev 21.10.27 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    
    Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afDeleteWork_TanaoroshiShukeihyo")
    
    afDeleteWork_TanaoroshiShukeihyo = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [SVG_棚卸集計表2014] "
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & " AND [AspitID] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID , nvarchar(60)
    
    
    'DELETE実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteWork_TanaoroshiShukeihyo(WorkCreate_funcion_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
        Set xParameterList = Nothing
        Exit Function
    End If
    Set xParameterList = Nothing
    
    afDeleteWork_TanaoroshiShukeihyo = True
    
End Function

Function afMake_WorkData()
'************************************************************************
'*  関数名      : Function afMake_WorkData
'*  機能概要    : ワークテーブル[SVG_棚卸集計表2014]の作成
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : ★ コピー先：afMake_ZaikoTankaWorkData
'*              : ★ 以下の点以外、コピー元とロジックが変わらないこと！！
'*              :    ・ワーク登録先   ：[SVG_棚卸集計表2014]
'*  更新履歴    : Rev 14.8.6 新規作成 by森川
'************************************************************************
    Dim xKigyoData()    '企業データ格納用
    
    Dim xKigyoDataIdx
    
    Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afMake_WorkData")
    
    afMake_WorkData = False
    
    '----------------------------------------------
    '検索条件から、キー項目を判断する
    '----------------------------------------------
    apblnIsKey_Tenpo = ( apintHeaderKey_1 = P_CON_HEADER_KEY_TENPO _
                     Or apintHeaderKey_1 = P_CON_HEADER_KEY_TENPOBUMON _
                     Or apintHeaderKey_2 = P_CON_HEADER_KEY_TENPO _
                     Or apintHeaderKey_2 = P_CON_HEADER_KEY_TENPOBUMON _
                     Or apintHeaderKey_3 = P_CON_HEADER_KEY_TENPO _
                     Or apintHeaderKey_3 = P_CON_HEADER_KEY_TENPOBUMON)
    apblnIsKey_Bumon = ( apintHeaderKey_1 = P_CON_HEADER_KEY_TENPOBUMON _
                     Or apintHeaderKey_2 = P_CON_HEADER_KEY_BUMON _
                     Or apintHeaderKey_2 = P_CON_HEADER_KEY_TENPOBUMON _
                     Or apintHeaderKey_3 = P_CON_HEADER_KEY_TENPOBUMON )

    apblnIsKey_Kamoku = ( apintHeaderKey_1 = P_CON_HEADER_KEY_KAMOKU _
                      Or apintHeaderKey_2 = P_CON_HEADER_KEY_KAMOKU )
                      
    apblnIsKey_Daibunrui = ( apintHeaderKey_1 = P_CON_HEADER_KEY_DAIBUNRUI _
                         Or apintHeaderKey_2 = P_CON_HEADER_KEY_DAIBUNRUI _
                         Or apintHeaderKey_3 = P_CON_HEADER_KEY_DAIBUNRUI)
    
    '----------------------------------------------
    '企業情報・在庫情報の取得
    '----------------------------------------------
    If Not afGet_KigyoZaikoData(xKigyoData) Then
        Exit Function
    End If
    For xKigyoDataIdx = 0 To UBound(xKigyoData,2)
        apTempKigyoCd               = cfTryCLng(xKigyoData(0,xKigyoDataIdx),0)
        apTempKessanDay             = cfTryCInt(xKigyoData(1,xKigyoDataIdx),99)
        apTempGatsudoFlg            = cfTryCInt(xKigyoData(2,xKigyoDataIdx),0)
        apTempTankaCalcKubun        = cfTryCInt(xKigyoData(3,xKigyoDataIdx),P_CON_TANKA_CALC_LAST_SHIIRE)
        apTempTankaCalcKubun_2      = cfTryCInt(xKigyoData(4,xKigyoDataIdx),P_CON_TANKA_CALC_2_BUMON)
        apTempShimeYM               = cfTryCStr(xKigyoData(5,xKigyoDataIdx))
        apTempKeihiCheckKubun       = cfTryCInt(xKigyoData(6,xKigyoDataIdx),0)
        apTempTheoreticalValueKubun = cfTryCInt(xKigyoData(7,xKigyoDataIdx),0)
        apTempTankaCalcKubun_Han    = cfTryCInt(xKigyoData(8,xKigyoDataIdx),P_CON_TANKA_CALC_KUBUN_HAN_NORMAL)
        apTempZeikomiTankaDispKbn   = cfTryCInt(xKigyoData(9,xKigyoDataIdx),0)
        
        If apTempShimeYM = "" Then
        '締年月が空の場合はエラーとする
            apintResultCode = P_CON_ERROR_CODE_ZAIKOKIHON_NONE
            apstrMessage = MSG_INF030
            Exit Function
        End If
                
       
        '----------------------------------------------
        '前回棚卸日・今回棚卸日の取得（月度指定の場合）
        '----------------------------------------------
        If apintKikanShiteiKubun = P_CON_KIKANSHITEI_KUBUN_GATSUDO Then
            Call csGetGetudoDate(apstrTaishoMonth, apTempKessanDay, apTempGatsudoFlg, apTempKitenDay, apTempEndDay)
            apdateThisTanaoroshiDate = apTempEndDay
            apdatePrevTanaoroshiDate = Format(DateAdd("d",-1,apTempKitenDay),"yyyy/mm/dd")
            
        End If
        
        If apintFcMode = G_CON_FC_MODE_SVR And apTempKigyoCd = aplngLogonKigyoCd Then
        '*SVRログイン時は自企業のデータから並ぶように自企業の棚卸日を保持する
            OwnKigyoThisTanaoroshidate = apdateThisTanaoroshiDate
        End If
        
        '----------------------------------------------
        ' 帳票表示設定を取得
        '----------------------------------------------
        If Not cfGetRptDispConf( Session("wk_ComCD"), Session("wk_BrcCD"), Session("wk_ComType"), "WK_TBL", "企業CD", "店舗CD" _
                            , xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
                            , xstrItemTenpoNM, False) Then
            Exit Function
        End If
        
        
        '----------------------------------------------
        'ワーク登録
        '----------------------------------------------
        If Not afCreateSVGWorkTanaoroshiShukeihyo(apTempKigyoCd, apTempKessanDay, apTempGatsudoFlg, apTempShimeYM, apTempTankaCalcKubun, apTempKeihiCheckKubun, apTempTankaCalcKubun_Han) Then
            Exit Function
        End If
        
        '----------------------------------------------
        '明細罫線フラグの更新
        '----------------------------------------------
        If Not afUpdate_MeisaiLineFlg() Then
            Exit Function
        End If
        
        '----------------------------------------------
        'キーごとの棚卸計の更新
        '----------------------------------------------
        If Not afUpdate_TanaoroshiSum() Then
            Exit Function
        End If
        

    Next

    afMake_WorkData = True

End Function

Function afGet_KigyoZaikoData(ByRef rKigyoData())
'************************************************************************
'*  関数名      : Function afGet_KigyoZaikoData
'*  機能概要    : [M_企業]、[M_在庫ｺﾝﾄﾛｰﾙ]のデータ取得
'*  引数        : ByRef rTenpoData : 結果格納配列
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.8.6 新規作成 by森川
'*              : Rev 15.3.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    
    Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afGet_KigyoZaikoData1")
    
    afGet_KigyoZaikoData = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & " [M_企業].[企業CD]"
    xSql = xSql & ",[M_企業].[決算日]"
    xSql = xSql & ",[M_企業].[月度ﾌﾗｸﾞ]"
    xSql = xSql & ",[M_在庫ｺﾝﾄﾛｰﾙ].[単価計算区分]"
    xSql = xSql & ",[M_在庫ｺﾝﾄﾛｰﾙ].[単価計算区分2]"
    xSql = xSql & ",[M_在庫ｺﾝﾄﾛｰﾙ].[締年月]"
    xSql = xSql & ",[M_在庫ｺﾝﾄﾛｰﾙ].[経費科目在庫計上区分]"
    xSql = xSql & ",[M_在庫ｺﾝﾄﾛｰﾙ].[棚卸理論値使用区分]"
    xSql = xSql & ",[M_在庫ｺﾝﾄﾛｰﾙ].[単価計算区分_半製品]"
    xSql = xSql & ",[M_在庫ｺﾝﾄﾛｰﾙ].[税込食材単価金額表示区分]"
    xSql = xSql & " FROM [M_企業] WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN [M_在庫ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
    xSql = xSql & " ON [M_在庫ｺﾝﾄﾛｰﾙ].[企業CD] = [M_企業].[企業CD]"
    xSql = xSql & " AND [M_在庫ｺﾝﾄﾛｰﾙ].[ﾃﾞｰﾀ移行済ﾌﾗｸﾞ] = 1"
    
    If aplngSelKigyo <> 0 Then
    '企業セレクトが選択されている場合
        xSql = xSql & " WHERE [M_企業].[企業CD] =?"
        Call xParameterList.AddNumeric(aplngSelKigyo, 8, 0)
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afGet_KigyoZaikoData2")
    Else
        Select Case apintFcMode
        Case G_CON_FC_MODE_NORMAL
            xSql = xSql & " WHERE [M_企業].[企業CD] =?"
            Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afGet_KigyoZaikoData3")
        Case Else
            xSql = xSql & " WHERE [M_企業].[企業CD] in ("
            xSql = xSql & "    SELECT TEMP_店舗.[企業CD]"
            xSql = xSql & "    FROM ("
            xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, "", "0", apintTenpoIndex, xParameterList)
            xSql = xSql & "    ) AS TEMP_店舗"
            xSql = xSql & " )"
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afGet_KigyoZaikoData4")
        End Select
    End If
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, rKigyoData, "afGet_KigyoZaikoData(WorkCreate_funcion_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
    Case SQL_DATA_NONE
        apstrMessage = MSG_INF030
        apintResultCode = P_CON_ERROR_CODE_ZAIKOKIHON_NONE
        Call csOutputSqlLogError_Param("afGet_KigyoZaikoData(WorkCreate_funcion_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
    Case Else
        afGet_KigyoZaikoData = True       
    End Select
        
    Set xParameterList = Nothing
    

End Function

Function afGet_TenpoData(ByVal vlngSelKigyo, ByRef rTenpoData())
'************************************************************************
'*  関数名      : Function afGet_TenpoData
'*  機能概要    : 店舗CDの取得
'*  引数        : ByVal vlngSelKigyo : 選択企業CD
'*              : ByRef rTenpoData : 結果格納配列
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.8.6 新規作成 by森川
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    
    Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afGet_TenpoData")
    
    afGet_TenpoData = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT TEMP_店舗.店舗CD"
    xSql = xSql & " FROM ("
    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, vlngSelKigyo, apintTenpoIndex, xParameterList)
    xSql = xSql & " ) AS TEMP_店舗"
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, rTenpoData, "afGet_TenpoData(WorkCreate_funcion_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
    Case SQL_DATA_NONE
        Call csOutputSqlLogError_Param("afGet_TenpoData(WorkCreate_funcion_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
    Case Else
        afGet_TenpoData = True       
    End Select
    
    Set xParameterList = Nothing
    
    

End Function

Function afCreateSVGWorkTanaoroshiShukeihyo(ByVal vlngKigyoCd, ByVal vintKessanDay, ByVal vintGatsudoFlg, _
                                             ByVal vstrShimeYM, ByVal vintTankaCalcKubun, ByVal vintKeihiCheckKubun, vintTankaCalcKubun_Han)
'************************************************************************
'*  関数名      : Function afCreateSVGWorkTanaoroshiShukeihyo
'*  機能概要    : [SVG_棚卸集計表2014]作成
'*  引数        : ByVal vlngKigyoCd            : 企業CD(IN)
'*              : ByVal vintKessanDay          : 決算日(IN)
'*              : ByVal vintGatsudoFlg         : 月度フラグ(IN)
'*              : ByVal vstrShimeYM            : 締年月(IN)
'*              : ByVal vintTankaCalcKubun     : 単価計算区分(IN)
'*              : ByVal vintKeihiCheckKubun    : 経費科目在庫計上区分(IN)
'*              : ByVal vintTankaCalcKubun_Han : 単価計算区分_半製品(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : ★ コピー元：afCreateWZaikoTankaCalculateTarget
'*              : ★ ワークへの登録対象がコピー先と差異がないこと！！
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    Dim xTemp
    Dim xTempKeyCD              '改ページキー（SVRﾛｸﾞｲﾝ時の改ページ制御用）
    
    Dim xstrYMD                 '年月日フォーマット用
    Dim xstrYMD_FromDate        '年月日のFromの日付（前回棚卸日の翌日）
    Dim xPrev_PrevTanaGatsudo   '前々回棚卸日の月度
    Dim xPrevTanaGatsudo        '前回棚卸日の月度
    Dim xThisTanaGatsudo        '今回棚卸日の月度
    Dim xLastShimeDate          '最終在庫締日
    
    Dim xblnTheoreticalValueFlg '理論値で計算するか判断用

    Dim xstrUpdColumn           '更新カラム
    Dim xstrRefColumn           '参照カラム
    Dim xstrJoinOn              '結合句(LEFT JOIN ～ ON)

    Dim xObjArgument 
    
    Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo1")
    
    afCreateSVGWorkTanaoroshiShukeihyo = False
    
    '----------------------------------------------
    '年月日のフォーマット
    '（対象期間は[前回棚卸日の翌日]～[今回棚卸日]）
    '----------------------------------------------
    xstrYMD_FromDate = cfFormatDateYMD(DateAdd("d", 1, apdatePrevTanaoroshiDate))
    If apintKikanShiteiKubun = P_CON_KIKANSHITEI_KUBUN_GATSUDO Then
        xstrYMD = Left(apstrTaishoMonth,4) & "年" & Right(apstrTaishoMonth,2) & "月度("
        xstrYMD = xstrYMD & afFormatDate_YYYYMMDD(xstrYMD_FromDate) & "～" & afFormatDate_YYYYMMDD(apdateThisTanaoroshiDate) & ")"
    Else
        xstrYMD = afFormatDate_YYYYMMDD(xstrYMD_FromDate) & "～" & afFormatDate_YYYYMMDD(apdateThisTanaoroshiDate)
    End If
    
    '----------------------------------------------
    '前回棚卸日の月度等の取得
    '([G_在庫履歴F].[年月]との比較に使用)
    '----------------------------------------------
    '前回棚卸日の月度を取得
    Call csGetGetudo(apdatePrevTanaoroshiDate,vintKessanDay,vintGatsudoFlg,xPrevTanaGatsudo)
    '今回棚卸日（最終棚卸日）の月度を取得
    Call csGetGetudo(apdateThisTanaoroshiDate,vintKessanDay,vintGatsudoFlg,xThisTanaGatsudo)
    '最終在庫締日を取得
    Call csGetGetudoDate(vstrShimeYM,vintKessanDay,vintGatsudoFlg,xTemp,xLastShimeDate)
    
    '----------------------------------------------
    '前々回棚卸日の取得
    '----------------------------------------------    
    If apintOutputFormat = P_CON_OUTPUT_FORMAT_TATE Then
        If apintKikanShiteiKubun = P_CON_KIKANSHITEI_KUBUN_GATSUDO Then
            '期間指定の場合
            Call csGetGetudoDate(xPrevTanaGatsudo,vintKessanDay,vintGatsudoFlg,apdatePrev_PrevTanaoroshidate,xTemp)
            apdatePrev_PrevTanaoroshidate = Format(DateAdd("d",-1,apdatePrev_PrevTanaoroshidate),"yyyy/mm/dd")
        Else
            '日付範囲指定の場合
            If Not afGetPrev_PrevTanaDate(vlngKigyoCd, apdatePrevTanaoroshiDate, apdatePrev_PrevTanaoroshidate) Then
                Exit Function
            End If
        End If
        '前回棚卸日の月度を取得
        If apdatePrev_PrevTanaoroshidate <> "" Then
            Call csGetGetudo(apdatePrev_PrevTanaoroshidate,vintKessanDay,vintGatsudoFlg,xPrev_PrevTanaGatsudo)
        End If
    End If
    
    '----------------------------------------------
    '改ページキーに使用する数値をセット
    '(SVRﾛｸﾞｲﾝ時に今回棚卸日、前々回棚卸日が違うデータは改ページされるようにする)
    '----------------------------------------------
    If apintFcMode = G_CON_FC_MODE_SVR Then
        '※SVRﾛｸﾞｲﾝ時は今回棚卸日と前々回棚卸日をキーに追加する
        xTempKeyCD = replace(apdateThisTanaoroshiDate,"/","") & replace(apdatePrev_PrevTanaoroshidate,"/","")
    Else
        'SVRﾛｸﾞｲﾝ時以外は企業CDと第一キーでの改ページのみなので、ここではセットしない
        xTempKeyCD = "0000000000000000"
    End If
    
    '----------------------------------------------
    '理論値で計算するか判断
    '---------------------------------------------- 
    If apintNotInputDisplay = P_CON_NOTINPUT_IGNORE Then
    '集計値に含まない→False
        xblnTheoreticalValueFlg = False
    Else
    '集計値に含む(理論値で表示)→棚卸理論値使用区分=1の企業ならTrue
        xblnTheoreticalValueFlg = (apTempTheoreticalValueKubun = 1) 
    End If
    
    
    Set xParameterList = New ParameterList
    
    'タイムアウト時間を変更
    xParameterList.CommandTimeout = P_CON_SQL_TIMEOUT

    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [SVG_棚卸集計表2014] ("
    xSql = xSql & " [作成日時]"
    xSql = xSql & ",[AspitID]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[企業CDL]"
    xSql = xSql & ",[企業名称L]"
    xSql = xSql & ",[年月日]"       
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[店舗名称]"
    xSql = xSql & ",[企業名称R]"
    xSql = xSql & ",[部門CD]"
    xSql = xSql & ",[部門名称]"
    If apdatePrev_PrevTanaoroshidate <> "" Then
        xSql = xSql & ",[前々回棚卸日]"
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo2")
    End If
    xSql = xSql & ",[前回棚卸日]"
    xSql = xSql & ",[今回棚卸日]"
    xSql = xSql & ",[大分類CD]"
    xSql = xSql & ",[大分類名称]"
    '※金額の集計は更新処理で行う(Rev 15.4.3)
'   xSql = xSql & ",[前々回棚卸金額]"
'   xSql = xSql & ",[前回棚卸金額]"
'   xSql = xSql & ",[今回棚卸金額]"
'   xSql = xSql & ",[仕入入庫金額]"
'   xSql = xSql & ",[振替入庫金額]"
'   xSql = xSql & ",[売上出庫金額]"
    '※入力出庫は現在使われていない機能なので登録を行わない(Rev 15.3.6)
'   xSql = xSql & ",[入力出庫金額]"
'   xSql = xSql & ",[振替出庫金額]"
'   xSql = xSql & ",[廃棄出庫金額]"
'   xSql = xSql & ",[生産入庫金額]"
'   xSql = xSql & ",[生産出庫金額]"
    xSql = xSql & ",[科目CD]"
    xSql = xSql & ",[科目名称]"
    '※罫線フラグ,棚卸計はUpdateで入れる
'   xSql = xSql & ",[明細罫線フラグ]"
    xSql = xSql & ",[在庫締表示]"
    xSql = xSql & ",[改ページキー]"
    xSql = xSql & ",[グループヘッダー1]"
    xSql = xSql & ",[グループヘッダー2]"
    xSql = xSql & ",[明細項目]"
    xSql = xSql & ",[グループタイトル1]"
    xSql = xSql & ",[グループタイトル2]"
    xSql = xSql & ",[明細項目タイトル]"
'   xSql = xSql & ",[棚卸計_企業]"
'   xSql = xSql & ",[棚卸計_グループ1]"
'   xSql = xSql & ",[棚卸計_グループ2]"
    If apintFcMode = G_CON_FC_MODE_SVR Then
        '※SVRログイン時の並べ替え用の項目
        xSql = xSql & ",[ORDERBY用企業CD]"
        xSql = xSql & ",[自企業棚卸日フラグ]"
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo3")
    End If
    '※理論在庫使用ﾌﾗｸﾞは更新処理で行う(Rev 15.4.3)
'   xSql = xSql & ",[理論在庫使用ﾌﾗｸﾞ]"
    xSql = xSql & ")"
    xSql = xSql & " SELECT"
    xSql = xSql & " ? AS 作成日時"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)
    xSql = xSql & ",? AS AspitID"
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)      
    xSql = xSql & ",WK_TBL.[企業CD]"
    xSql = xSql & "," & xstrItemKigyoCD_L   & " AS 企業CDL"
    xSql = xSql & "," & xstrItemKigyoNM_L   & " AS 企業名称L"
    xSql = xSql & ",? AS 年月日"
    Call xParameterList.AddVarchar(xstrYMD, 55)
    If (apblnIsKey_Tenpo) Then
        xSql = xSql & ",WK_TBL.[店舗CD]"
        xSql = xSql & "," & xstrItemTenpoNM     & " AS 店舗名称"
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo4")
    Else
        xSql = xSql & ",0 AS 店舗CD"
        xSql = xSql & ",'' AS 店舗名称"
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo5")
    End If
    xSql = xSql & "," & xstrItemKigyoDisp_R & " AS 企業名称R"
    
    If (apblnIsKey_Bumon) Then
        xSql = xSql & ",WK_TBL.[部門CD]"
        xSql = xSql & ",IsNull(WK_TBL.[部門名称],'') AS 部門名称"
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo6")
    Else
        xSql = xSql & ",9999 AS 部門CD"
        xSql = xSql & ",'' AS 部門名称"
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo7")
    End If
    If apdatePrev_PrevTanaoroshidate <> "" Then
        xSql = xSql & ",? AS 前々回棚卸日"
        Call xParameterList.AddVarchar(apdatePrev_PrevTanaoroshidate, 10)
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo8")
    End If
    xSql = xSql & ",? AS 前回棚卸日"
    Call xParameterList.AddVarchar(apdatePrevTanaoroshiDate, 10)
    xSql = xSql & ",? AS 今回棚卸日"
    Call xParameterList.AddVarchar(apdateThisTanaoroshiDate, 10)
    If (apblnIsKey_Daibunrui) Then
        xSql = xSql & ",WK_TBL.[大分類CD]"
        xSql = xSql & ",IsNull(WK_TBL.[大分類名称],'') AS 大分類名称"
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo9")
    Else
        xSql = xSql & ",0 AS 大分類CD"
        xSql = xSql & ",'' AS 大分類名称"
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo10")
    End If
    
    If (apblnIsKey_Kamoku) Then
        xSql = xSql & ",IsNull(WK_TBL.[科目CD],0) AS 科目CD"    
        xSql = xSql & ",IsNull(WK_TBL.[科目名称],'') AS 科目名称"
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo13")
    Else
        xSql = xSql & ",0 AS 科目CD"
        xSql = xSql & ",'' AS 科目名称"
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo14")
    End If
    If apintFcMode = G_CON_FC_MODE_SVR Then
        'SVRの時は企業によって締済かどうかが異なる場合があるため表示しない
        xSql = xSql & ",'' AS 在庫締表示"
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo15")
    Else
    
        If apdateThisTanaoroshiDate <= xLastShimeDate Then
            xSql = xSql & ",'在庫締済' AS 在庫締表示"
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo16")
        Else
            xSql = xSql & ",'在庫締前' AS 在庫締表示"
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo17")
        End If
    End If
    
    Select Case apintHeaderKey_1
    Case P_CON_HEADER_KEY_TENPO
    '*第一キー【店舗】
        '--改ページキー
        xSql = xSql & ", ? + RIGHT('00000000'+ CONVERT(VARCHAR, " & cfIIf(apintFcMode = G_CON_FC_MODE_SVR And Not apblnIsKaiPage, xstrItemKigyoCD_L,"WK_TBL.[企業CD]") & "),8) "
        Call xParameterList.AddVarchar(xTempKeyCD, 16)
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo18")
        If (apblnIsKaiPage) Then
            xSql = xSql & "+ RIGHT('0000' + CONVERT(Varchar,WK_TBL.[店舗CD]), 4)"
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo19")
        End If
        xSql = xSql & " AS 改ページキー"
        '--ヘッダー名等
        Select Case apintHeaderKey_2
        Case P_CON_HEADER_KEY_NONE
            xSql = xSql & ", '' AS グループヘッダー1"
            xSql = xSql & ", '' AS グループヘッダー2"
            xSql = xSql & ", CONVERT(VARCHAR, WK_TBL.[店舗CD]) + ' ' + " & xstrItemTenpoNM & " AS 明細項目"
            xSql = xSql & ", '' AS グループタイトル1"
            xSql = xSql & ", '' AS グループタイトル2"
            xSql = xSql & ", '店舗' AS 明細項目タイトル"
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo20")
        Case P_CON_HEADER_KEY_BUMON
            If apintLogonKubun = P_CON_LOGON_KUBUN_HONBU Then
                '**本部ログイン時
                xSql = xSql & ", '店舗：' + CONVERT(VARCHAR, WK_TBL.[店舗CD]) + ' ' + " & xstrItemTenpoNM & " AS グループヘッダー1"
                xSql = xSql & ", '' AS グループヘッダー2"
                xSql = xSql & ", '  ' + CONVERT(VARCHAR, WK_TBL.[部門CD]) + ' ' + IsNull(WK_TBL.[部門名称],'') AS 明細項目"
                xSql = xSql & ", '店舗' AS グループタイトル1"
                xSql = xSql & ", '' AS グループタイトル2"
                xSql = xSql & ", '部門' AS 明細項目タイトル"
                Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo21")
            Else
                '**店舗ログイン時
                xSql = xSql & ", '' AS グループヘッダー1"
                xSql = xSql & ", '' AS グループヘッダー2"
                xSql = xSql & ", CONVERT(VARCHAR, WK_TBL.[部門CD]) + ' ' + IsNull(WK_TBL.[部門名称],'') AS 明細項目"
                xSql = xSql & ", '' AS グループタイトル1"
                xSql = xSql & ", '' AS グループタイトル2"
                xSql = xSql & ", '部門' AS 明細項目タイトル"
                Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo22")
            End If
        Case P_CON_HEADER_KEY_KAMOKU
            If apintLogonKubun = P_CON_LOGON_KUBUN_HONBU Then
                '**本部ログイン時
                If apintHeaderKey_3 = P_CON_HEADER_KEY_DAIBUNRUI Then
                    xSql = xSql & ",'店舗：' + CONVERT(VARCHAR, WK_TBL.[店舗CD]) + ' ' + " & xstrItemTenpoNM & " AS グループヘッダー1"
                    xSql = xSql & ",'科目：' + CONVERT(VARCHAR, WK_TBL.[科目CD]) + ' ' + IsNull(WK_TBL.[科目名称],'') AS グループヘッダー2"
                    xSql = xSql & ",'    ' + CONVERT(VARCHAR, WK_TBL.[大分類CD]) + ' ' + IsNull(WK_TBL.[大分類名称],'') AS 明細項目"
                    xSql = xSql & ", '店舗' AS グループタイトル1"
                    xSql = xSql & ", '科目' AS グループタイトル2"
                    xSql = xSql & ", '大分類' AS 明細項目タイトル"
                    Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo23")
                Else
                    xSql = xSql & ",'店舗：' +  CONVERT(VARCHAR, WK_TBL.[店舗CD]) + ' ' + " & xstrItemTenpoNM & " AS グループヘッダー1"
                    xSql = xSql & ", '' AS グループヘッダー2"
                    xSql = xSql & ",'  ' +  CONVERT(VARCHAR, WK_TBL.[科目CD]) + ' ' + IsNull(WK_TBL.[科目名称],'') AS 明細項目"
                    xSql = xSql & ", '店舗' AS グループタイトル1"
                    xSql = xSql & ", '' AS グループタイトル2"
                    xSql = xSql & ", '科目' AS 明細項目タイトル"
                    Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo24")
                End If
            Else
                '**店舗ログイン時
                If apintHeaderKey_3 = P_CON_HEADER_KEY_DAIBUNRUI Then
                    xSql = xSql & ", '科目：' + CONVERT(VARCHAR, WK_TBL.[科目CD]) + ' ' + IsNull(WK_TBL.[科目名称],'') AS グループヘッダーキー1"
                    xSql = xSql & ", '' AS グループヘッダー2"
                    xSql = xSql & ", '  ' + CONVERT(VARCHAR, WK_TBL.[大分類CD]) + ' ' + IsNull(WK_TBL.[大分類名称],'') AS 明細項目"
                    xSql = xSql & ", '科目' AS グループタイトル1"
                    xSql = xSql & ", '' AS グループタイトル2"
                    xSql = xSql & ", '大分類' AS 明細項目タイトル"
                    Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo25")
                Else
                    xSql = xSql & ", '' AS グループヘッダー1"
                    xSql = xSql & ", '' AS グループヘッダー2"
                    xSql = xSql & ", CONVERT(VARCHAR, WK_TBL.[科目CD]) + ' ' + IsNull(WK_TBL.[科目名称],'') AS 明細項目"
                    xSql = xSql & ", '' AS グループタイトル1"
                    xSql = xSql & ", '' AS グループタイトル2"
                    xSql = xSql & ", '科目' AS 明細項目タイトル"
                    Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo26")
                End If
            End If
        Case P_CON_HEADER_KEY_DAIBUNRUI
            If apintLogonKubun = P_CON_LOGON_KUBUN_HONBU Then
                '**本部ログイン時
                xSql = xSql & ",'店舗：' +  CONVERT(VARCHAR, WK_TBL.[店舗CD]) + ' ' + " & xstrItemTenpoNM & " AS グループヘッダー1"
                xSql = xSql & ", '' AS グループヘッダー2"
                xSql = xSql & ", '  ' + CONVERT(VARCHAR, WK_TBL.[大分類CD]) + ' ' + IsNull(WK_TBL.[大分類名称],'') AS 明細項目"
                xSql = xSql & ", '店舗' AS グループタイトル1"
                xSql = xSql & ", '' AS グループタイトル2"
                xSql = xSql & ", '大分類' AS 明細項目タイトル"
                Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo27")
            Else
                '**店舗ログイン時
                xSql = xSql & ", '' AS グループヘッダー1"
                xSql = xSql & ", '' AS グループヘッダー2"
                xSql = xSql & ", CONVERT(VARCHAR, WK_TBL.[大分類CD]) + ' ' + IsNull(WK_TBL.[大分類名称],'') AS 明細項目"
                xSql = xSql & ", '' AS グループタイトル1"
                xSql = xSql & ", '' AS グループタイトル2"
                xSql = xSql & ", '大分類' AS 明細項目タイトル"
                Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo28")
            End If
        End Select
    Case P_CON_HEADER_KEY_TENPOBUMON
    '*第一キー【店舗部門】
        '--改ページキー
        xSql = xSql & ", ? + RIGHT('00000000'+ CONVERT(VARCHAR, " & cfIIf(apintFcMode = G_CON_FC_MODE_SVR And Not apblnIsKaiPage, xstrItemKigyoCD_L,"WK_TBL.[企業CD]") & "),8) "
        Call xParameterList.AddVarchar(xTempKeyCD, 16)
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo29")
        If (apblnIsKaiPage) Then
            xSql = xSql & "+ RIGHT('0000' + CONVERT(Varchar,WK_TBL.[店舗CD]), 4) + RIGHT('0000' + CONVERT(Varchar,WK_TBL.[部門CD]), 4)"
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo30")
        End If
        xSql = xSql & " AS 改ページキー"
       
        '--ヘッダー名等
        Select Case apintHeaderKey_2
        Case P_CON_HEADER_KEY_NONE
            If apintLogonKubun = P_CON_LOGON_KUBUN_TENPO Then
                xSql = xSql & ", '' AS グループヘッダー1"
                xSql = xSql & ", '' AS グループヘッダー2"
                xSql = xSql & ", CONVERT(VARCHAR, WK_TBL.[部門CD]) + ' ' + IsNull(WK_TBL.[部門名称],'') AS 明細項目"
                xSql = xSql & ", '' AS グループタイトル1"
                xSql = xSql & ", '' AS グループタイトル2"
                Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo31")
            Else
                xSql = xSql & ", '店舗：' + CONVERT(VARCHAR, WK_TBL.[店舗CD]) + ' ' + " & xstrItemTenpoNM & " AS グループヘッダー1"
                xSql = xSql & ", '' AS グループヘッダー2"
                xSql = xSql & ", '  ' + CONVERT(VARCHAR, WK_TBL.[部門CD]) + ' ' + IsNull(WK_TBL.[部門名称],'') AS 明細項目"
                xSql = xSql & ", '店舗' AS グループタイトル1"
                xSql = xSql & ", '' AS グループタイトル2"
                Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo32")
            End If           
            xSql = xSql & ", '部門' AS 明細項目タイトル"
        Case P_CON_HEADER_KEY_KAMOKU
            If apintHeaderKey_3 = P_CON_HEADER_KEY_DAIBUNRUI Then
                If apintLogonKubun = P_CON_LOGON_KUBUN_HONBU Then
                    '**本部ログイン時
                    xSql = xSql & ", '店舗／部門：' + CONVERT(VARCHAR, WK_TBL.[店舗CD]) + ' ' + " & xstrItemTenpoNM & " + ' ' + CONVERT(VARCHAR, WK_TBL.[部門CD]) + ' ' + IsNull(WK_TBL.[部門名称],'') AS グループヘッダー1"
                    Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo33")
                Else
                    '**店舗ログイン時
                    xSql = xSql & ", '部門：' + CONVERT(VARCHAR, WK_TBL.[部門CD]) + ' ' + IsNull(WK_TBL.[部門名称],'') AS グループヘッダー1"
                    Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo34")
                End If
                xSql = xSql & ", '科目：' + CONVERT(VARCHAR, WK_TBL.[科目CD]) + ' ' + IsNull(WK_TBL.[科目名称],'') AS グループヘッダー2"
                xSql = xSql & ", '    ' + CONVERT(VARCHAR, WK_TBL.[大分類CD]) + ' ' + IsNull(WK_TBL.[大分類名称],'') AS 明細項目"
                xSql = xSql & ", '部門' AS グループタイトル1"
                xSql = xSql & ", '科目' AS グループタイトル2"
                xSql = xSql & ", '大分類' AS 明細項目タイトル"
            Else
                If apintLogonKubun = P_CON_LOGON_KUBUN_HONBU Then
                    '**本部ログイン時
                    xSql = xSql & ", '店舗／部門：' + CONVERT(VARCHAR, WK_TBL.[店舗CD]) + ' ' + " & xstrItemTenpoNM & " + ' ' + CONVERT(VARCHAR, WK_TBL.[部門CD]) + ' ' + IsNull(WK_TBL.[部門名称],'') AS グループヘッダー1"
                    Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo35")
                Else
                    '**店舗ログイン時
                    xSql = xSql & ", '部門：' + CONVERT(VARCHAR, WK_TBL.[部門CD]) + ' ' + IsNull(WK_TBL.[部門名称],'') AS グループヘッダー1"
                    Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo36")
                End If
                xSql = xSql & ", '' AS グループヘッダー2"
                xSql = xSql & ", '  ' + CONVERT(VARCHAR, WK_TBL.[科目CD]) + ' ' + IsNull(WK_TBL.[科目名称],'') AS 明細項目"
                xSql = xSql & ", '部門' AS グループタイトル1"
                xSql = xSql & ", '' AS グループタイトル2"
                xSql = xSql & ", '科目' AS 明細項目タイトル"
            End If
        Case P_CON_HEADER_KEY_DAIBUNRUI
            If apintLogonKubun = P_CON_LOGON_KUBUN_HONBU Then
                '**本部ログイン時
                xSql = xSql & ", '店舗／部門：' + CONVERT(VARCHAR, WK_TBL.[店舗CD]) + ' ' + " & xstrItemTenpoNM & " + ' ' + CONVERT(VARCHAR, WK_TBL.[部門CD]) + ' ' + IsNull(WK_TBL.[部門名称],'') AS グループヘッダー1"
                Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo37")
            Else
                '**店舗ログイン時
                xSql = xSql & ", '部門：' + CONVERT(VARCHAR, WK_TBL.[部門CD]) + ' ' + IsNull(WK_TBL.[部門名称],'') AS グループヘッダー1"
                Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo38")
            End If
            xSql = xSql & ", '' AS グループヘッダー2"
            xSql = xSql & ", '  ' + CONVERT(VARCHAR, WK_TBL.[大分類CD]) + ' ' + IsNull(WK_TBL.[大分類名称],'') AS 明細項目"
            xSql = xSql & ", '部門' AS グループタイトル1"
            xSql = xSql & ", '' AS グループタイトル2"
            xSql = xSql & ", '大分類' AS 明細項目タイトル"
        End Select
    Case P_CON_HEADER_KEY_KAMOKU
    '*第一キー【科目】
        '--改ページキー
        xSql = xSql & ", ? + RIGHT('00000000'+ CONVERT(VARCHAR, " & cfIIf(apintFcMode = G_CON_FC_MODE_SVR And Not apblnIsKaiPage, xstrItemKigyoCD_L,"WK_TBL.[企業CD]") & "),8) "
        Call xParameterList.AddVarchar(xTempKeyCD, 16)
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo39")
        If (apblnIsKaiPage) Then
            xSql = xSql & "+ RIGHT('0000' + CONVERT(Varchar,WK_TBL.[科目CD]), 4)"
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo40")
        End If
        xSql = xSql & " AS 改ページキー"
        
        '--ヘッダー名等
        Select Case apintHeaderKey_2
        Case P_CON_HEADER_KEY_NONE
            xSql = xSql & ", '' AS グループヘッダー1"
            xSql = xSql & ", '' AS グループヘッダー2"
            xSql = xSql & ", CONVERT(VARCHAR, WK_TBL.[科目CD]) + ' ' + IsNull(WK_TBL.[科目名称],'')"
            If apintFcMode = G_CON_FC_MODE_SVR Then
                'SVRﾛｸﾞｲﾝ時は企業略称を表示する(自企業の場合は空白)
                xSql = xSql & " + WK_TBL.[企業略称]"
            End If
            xSql = xSql & " AS 明細項目"
            xSql = xSql & ", '' AS グループタイトル1"
            xSql = xSql & ", '' AS グループタイトル2"
            xSql = xSql & ", '科目' AS 明細項目タイトル"
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo41")
        Case P_CON_HEADER_KEY_TENPO
            xSql = xSql & ", '科目：' + CONVERT(VARCHAR, WK_TBL.[科目CD]) + ' ' + IsNull(WK_TBL.[科目名称],'')"
            If apintFcMode = G_CON_FC_MODE_SVR Then
                'SVRﾛｸﾞｲﾝ時は企業略称を表示する(自企業の場合は空白)
                xSql = xSql & " + WK_TBL.[企業略称]"
            End If
            xSql = xSql & " AS グループヘッダー1"
            xSql = xSql & ", '' AS グループヘッダー2"
            xSql = xSql & ", '  ' + CONVERT(VARCHAR, WK_TBL.[店舗CD]) + ' ' + " & xstrItemTenpoNM & " AS 明細項目"
            xSql = xSql & ", '科目' AS グループタイトル1"
            xSql = xSql & ", '' AS グループタイトル2"
            xSql = xSql & ", '店舗' AS 明細項目タイトル"
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo42")
        Case P_CON_HEADER_KEY_TENPOBUMON
            xSql = xSql & ", '科目：' + CONVERT(VARCHAR, WK_TBL.[科目CD]) + ' ' + IsNull(WK_TBL.[科目名称],'')"
            If apintFcMode = G_CON_FC_MODE_SVR Then
                'SVRﾛｸﾞｲﾝ時は企業略称を表示する(自企業の場合は空白)
                xSql = xSql & " + WK_TBL.[企業略称]"
            End If
            xSql = xSql & " AS グループヘッダー1"
            xSql = xSql & ", '' AS グループヘッダー2"
            If apintLogonKubun = P_CON_LOGON_KUBUN_HONBU Then
                '**本部ログイン時
                xSql = xSql & ", '  ' + CONVERT(VARCHAR, WK_TBL.[店舗CD]) + ' ' + " & xstrItemTenpoNM & " + ' ' + CONVERT(VARCHAR, WK_TBL.[部門CD]) + ' ' + IsNull(WK_TBL.[部門名称],'') AS 明細項目"
                Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo43")
            Else
                '**店舗ログイン時
                xSql = xSql & ", '  ' + CONVERT(VARCHAR, WK_TBL.[部門CD]) + ' ' + IsNull(WK_TBL.[部門名称],'') AS 明細項目"
                Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo44")
            End If
            xSql = xSql & ", '科目' AS グループタイトル1"
            xSql = xSql & ", '' AS グループタイトル2"
            If apintLogonKubun = P_CON_LOGON_KUBUN_HONBU Then
                '**本部ログイン時
                xSql = xSql & ", '店舗／部門' AS 明細項目タイトル"
                Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo45")
            Else
                '**店舗ログイン時
                xSql = xSql & ", '部門' AS 明細項目タイトル"
                Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo46")
            End If
        Case P_CON_HEADER_KEY_DAIBUNRUI            
            Select Case apintHeaderKey_3
            Case P_CON_HEADER_KEY_TENPO
                xSql = xSql & ", '科目：' + CONVERT(VARCHAR, WK_TBL.[科目CD]) + ' ' + IsNull(WK_TBL.[科目名称],'')"
                If apintFcMode = G_CON_FC_MODE_SVR Then
                    'SVRﾛｸﾞｲﾝ時は企業略称を表示する(自企業の場合は空白)
                    xSql = xSql & " + WK_TBL.[企業略称]"
                End If
                xSql = xSql & " AS グループヘッダー1"
                xSql = xSql & ", '大分類：' + CONVERT(VARCHAR, WK_TBL.[大分類CD]) + ' ' + IsNull(WK_TBL.[大分類名称],'') AS グループヘッダー2"
                xSql = xSql & ", '    ' + CONVERT(VARCHAR, WK_TBL.[店舗CD]) + ' ' + " & xstrItemTenpoNM & " AS 明細項目"
                xSql = xSql & ", '科目' AS グループタイトル1"
                xSql = xSql & ", '大分類' AS グループタイトル2"
                xSql = xSql & ", '店舗' AS 明細項目タイトル"
                Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo47")
            Case P_CON_HEADER_KEY_TENPOBUMON
                xSql = xSql & ", '科目：' + CONVERT(VARCHAR, WK_TBL.[科目CD]) + ' ' + IsNull(WK_TBL.[科目名称],'')"
                If apintFcMode = G_CON_FC_MODE_SVR Then
                    'SVRﾛｸﾞｲﾝ時は企業略称を表示する(自企業の場合は空白)
                    xSql = xSql & " + WK_TBL.[企業略称]"
                End If
                xSql = xSql & " AS グループヘッダー1"
                xSql = xSql & ", '大分類：' + CONVERT(VARCHAR, WK_TBL.[大分類CD]) + ' ' + IsNull(WK_TBL.[大分類名称],'') AS グループヘッダー2"
                If apintLogonKubun = P_CON_LOGON_KUBUN_HONBU Then
                    '**本部ログイン時
                    xSql = xSql & ", '  ' + CONVERT(VARCHAR, WK_TBL.[店舗CD]) + ' ' + " & xstrItemTenpoNM & " + ' ' + CONVERT(VARCHAR, WK_TBL.[部門CD]) + ' ' + IsNull(WK_TBL.[部門名称],'') AS 明細項目"
                    Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo48")
                Else
                    '**店舗ログイン時
                    xSql = xSql & ", '  ' + CONVERT(VARCHAR, WK_TBL.[部門CD]) + ' ' + IsNull(WK_TBL.[部門名称],'') AS 明細項目"
                    Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo49")
                End If
                xSql = xSql & ", '科目' AS グループタイトル1"
                xSql = xSql & ", '大分類' AS グループタイトル2"
                If apintLogonKubun = P_CON_LOGON_KUBUN_HONBU Then
                    '**本部ログイン時
                    xSql = xSql & ", '店舗／部門' AS 明細項目タイトル"
                    Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo50")
                Else
                    '**店舗ログイン時
                    xSql = xSql & ", '部門' AS 明細項目タイトル"
                    Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo51")
                End If
            Case Else
                xSql = xSql & ", '科目：' + CONVERT(VARCHAR, WK_TBL.[科目CD]) + ' ' + IsNull(WK_TBL.[科目名称],'')"
                If apintFcMode = G_CON_FC_MODE_SVR Then
                    'SVRﾛｸﾞｲﾝ時は企業略称を表示する(自企業の場合は空白)
                    xSql = xSql & " + WK_TBL.[企業略称]"
                End If
                xSql = xSql & " AS グループヘッダー1"
                xSql = xSql & ", '' AS グループヘッダー2"
                xSql = xSql & ", '  ' + CONVERT(VARCHAR, WK_TBL.[大分類CD]) + ' ' + IsNull(WK_TBL.[大分類名称],'') AS 明細項目"
                xSql = xSql & ", '科目' AS グループタイトル1"
                xSql = xSql & ", '' AS グループタイトル2"
                xSql = xSql & ", '大分類' AS 明細項目タイトル"
                Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo52")
            End Select
        End Select
    Case P_CON_HEADER_KEY_DAIBUNRUI
    '*第一キー【大分類】
        '--改ページキー
        xSql = xSql & ", ? + RIGHT('00000000'+ CONVERT(VARCHAR, " & cfIIf(apintFcMode = G_CON_FC_MODE_SVR And Not apblnIsKaiPage, xstrItemKigyoCD_L,"WK_TBL.[企業CD]") & "),8) "
        Call xParameterList.AddVarchar(xTempKeyCD, 16)
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo53")
        If (apblnIsKaiPage) Then
            xSql = xSql & "+ RIGHT('0000' + CONVERT(Varchar,WK_TBL.[大分類CD]), 4)"
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo54")
        End If
        xSql = xSql & " AS 改ページキー"
        
        '--ヘッダー名等
        Select Case apintHeaderKey_2
        Case P_CON_HEADER_KEY_NONE
            xSql = xSql & ", '' AS グループヘッダー1"
            xSql = xSql & ", '' AS グループヘッダー2"
            xSql = xSql & ", CONVERT(VARCHAR, WK_TBL.[大分類CD]) + ' ' + IsNull(WK_TBL.[大分類名称],'')"
            If apintFcMode = G_CON_FC_MODE_SVR Then
                'SVRﾛｸﾞｲﾝ時は企業略称を表示する(自企業の場合は空白)
                xSql = xSql & " + WK_TBL.[企業略称]"
            End If
            xSql = xSql & "  AS 明細項目"
            xSql = xSql & ", '' AS グループタイトル1"
            xSql = xSql & ", '' AS グループタイトル2"
            xSql = xSql & ", '大分類' AS 明細項目タイトル"
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo55")
        Case P_CON_HEADER_KEY_TENPO
            xSql = xSql & ", '大分類：' + CONVERT(VARCHAR, WK_TBL.[大分類CD]) + ' ' + IsNull(WK_TBL.[大分類名称],'')"
            If apintFcMode = G_CON_FC_MODE_SVR Then
                'SVRﾛｸﾞｲﾝ時は企業略称を表示する(自企業の場合は空白)
                xSql = xSql & " + WK_TBL.[企業略称]"
            End If
            xSql = xSql & " AS グループヘッダー1"
            xSql = xSql & ", '' AS グループヘッダー2"
            xSql = xSql & ", '  ' + CONVERT(VARCHAR, WK_TBL.[店舗CD]) + ' ' + " & xstrItemTenpoNM & " AS 明細項目"
            xSql = xSql & ", '大分類' AS グループタイトル1"
            xSql = xSql & ", '' AS グループタイトル2"
            xSql = xSql & ", '店舗' AS 明細項目タイトル"
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo56")
        Case P_CON_HEADER_KEY_TENPOBUMON
            
            xSql = xSql & ", '大分類：' + CONVERT(VARCHAR, WK_TBL.[大分類CD]) + ' ' + IsNull(WK_TBL.[大分類名称],'')"
            If apintFcMode = G_CON_FC_MODE_SVR Then
                'SVRﾛｸﾞｲﾝ時は企業略称を表示する(自企業の場合は空白)
                xSql = xSql & " + WK_TBL.[企業略称]"
            End If
            xSql = xSql & " AS グループヘッダー1"
            xSql = xSql & ", '' AS グループヘッダー2"
            If apintLogonKubun = P_CON_LOGON_KUBUN_HONBU Then
                '**本部ログイン時
                xSql = xSql & ", '  ' + CONVERT(VARCHAR, WK_TBL.[店舗CD]) + ' ' + " & xstrItemTenpoNM & " + ' ' + CONVERT(VARCHAR, WK_TBL.[部門CD]) + ' ' + IsNull(WK_TBL.[部門名称],'') AS 明細項目"
                Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo57")
            Else
                '**店舗ログイン時
                xSql = xSql & ", '  ' + CONVERT(VARCHAR, WK_TBL.[部門CD]) + ' ' + IsNull(WK_TBL.[部門名称],'') AS 明細項目"
                Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo58")
            End If
            xSql = xSql & ", '大分類' AS グループタイトル1"
            xSql = xSql & ", '' AS グループタイトル2"
            If apintLogonKubun = P_CON_LOGON_KUBUN_HONBU Then
                '**本部ログイン時
                xSql = xSql & ", '店舗／部門' AS 明細項目タイトル"
                Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo59")
            Else
                '**店舗ログイン時
                xSql = xSql & ", '部門' AS 明細項目タイトル"
                Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo60")
            End If
        End Select
    End Select
    
    
    If apintFcMode = G_CON_FC_MODE_SVR Then
        xSql = xSql & ", ? AS [ORDERBY用企業CD]"
        Call xParameterList.AddNumeric(cfIIf(vlngKigyoCd = aplngLogonKigyoCd, 0, vlngKigyoCd), 8, 0)
        xSql = xSql & ", ? AS [自企業棚卸日フラグ]"
        Call xParameterList.AddNumeric(cfIIf(apdateThisTanaoroshiDate = OwnKigyoThisTanaoroshidate, 0, 1), 1, 0)
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo61")
    End If
    
    
    xSql = xSql & " FROM ("
    '===元となるテーブル(WK_TBL)=========================================================
    xSql = xSql & " SELECT"
    xSql = xSql & " [M_企業食材].[企業CD]"
    xSql = xSql & ",TEMP_部門.[店舗CD]"
    xSql = xSql & ",[M_企業食材].[大分類CD]"
    xSql = xSql & ",[M_大分類].[大分類名称]"
    xSql = xSql & ",TEMP_部門.[部門CD]"
    xSql = xSql & ",TEMP_部門.[部門名称]"
    xSql = xSql & ",[M_大分類].[科目CD]"
    xSql = xSql & ",[M_科目].[科目名称]"
    If apintFcMode = G_CON_FC_MODE_SVR Then
        If vlngKigyoCd = aplngLogonKigyoCd Then
            xSql = xSql & ", '' AS 企業略称"
        Else
            xSql = xSql & ", '(' + [M_企業].[企業略称] + ')' AS 企業略称"
        End If
    End If
    
    xSql = xSql & " FROM (SELECT DISTINCT 企業CD, 大分類CD FROM [M_企業食材] WITH(NOLOCK)) [M_企業食材]"
    
    '--*[M_企業]のJoin(SVRﾛｸﾞｲﾝ時のみ)
    If apintFcMode = G_CON_FC_MODE_SVR Then
        xSql = xSql & " INNER JOIN [M_企業] WITH(NOLOCK)"
        xSql = xSql & " ON [M_企業].[企業CD] = [M_企業食材].[企業CD]"
    End If
    
    '--*[M_大分類]のJoin
    xSql = xSql & " LEFT JOIN [M_大分類] WITH(NOLOCK)"
    xSql = xSql & " ON [M_大分類].[企業CD] = [M_企業食材].[企業CD]"
    xSql = xSql & " AND [M_大分類].[大分類CD] = [M_企業食材].[大分類CD]"
    
    '--*[M_科目]のJoin
    xSql = xSql & " LEFT JOIN [M_科目] WITH(NOLOCK)"
    xSql = xSql & " ON [M_科目].[企業CD] = [M_大分類].[企業CD]"
    xSql = xSql & " AND [M_科目].[科目CD] = [M_大分類].[科目CD]"
    
    '--*部門のJoin（店舗情報も取得）
    xSql = xSql & " LEFT JOIN ("
    xSql = xSql & " SELECT"
    xSql = xSql & " [M_部門].[企業CD]"
    xSql = xSql & ",[M_部門].[店舗CD]"
    xSql = xSql & ",[M_部門].[部門CD]"
    xSql = xSql & ",[M_部門].[部門名称]"
    xSql = xSql & " FROM [M_部門] WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN ("
    xSql = xSql &   cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, vlngKigyoCd, apintTenpoIndex, xParameterList)
    xSql = xSql & " ) AS WK_選択店舗"
    xSql = xSql & " ON WK_選択店舗.企業CD = [M_部門].[企業CD]"
    xSql = xSql & " AND WK_選択店舗.店舗CD = [M_部門].[店舗CD]"
    xSql = xSql & " WHERE [M_部門].[企業CD] = ?"
    Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)
    xSql = xSql & " UNION SELECT"
    xSql = xSql & " WK_選択店舗2.[企業CD]"
    xSql = xSql & ",WK_選択店舗2.[店舗CD]"
    xSql = xSql & ",0 AS 部門CD"
    xSql = xSql & ",'未設定' AS 部門名称"
    xSql = xSql & " FROM ("
    xSql = xSql &   cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, vlngKigyoCd, apintTenpoIndex, xParameterList)
    xSql = xSql & "     ) AS WK_選択店舗2"
    xSql = xSql & " ) AS TEMP_部門"
    xSql = xSql & " ON [TEMP_部門].[企業CD] = [M_企業食材].[企業CD]"
    
    
    '**Where句**
    xSql = xSql & " WHERE [M_企業食材].[企業CD] = ?"
    Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)
    '**GroupBy**
    xSql = xSql & " GROUP BY"
    xSql = xSql & " [M_企業食材].[企業CD]"
    xSql = xSql & ",TEMP_部門.[店舗CD]"
    xSql = xSql & ",[M_企業食材].[大分類CD]"
    xSql = xSql & ",[M_大分類].[大分類名称]"
    xSql = xSql & ",TEMP_部門.[部門CD]"
    xSql = xSql & ",TEMP_部門.[部門名称]"
    xSql = xSql & ",[M_大分類].[科目CD]"
    xSql = xSql & ",[M_科目].[科目名称]"
    If apintFcMode = G_CON_FC_MODE_SVR Then
        xSql = xSql & ",[M_企業].[企業略称]"
    End If
    
    '=============================================================================
    xSql = xSql & " ) AS WK_TBL"
    
    '==*帳票表示設定情報のJoin==
    xSql = xSql & xstrJoinSql
    
    
    
    '***GROUP BY******************************************************************
    
    xSql = xSql & " GROUP BY"
    xSql = xSql & " WK_TBL.[企業CD]"
    If apintFcMode = G_CON_FC_MODE_SVR Then
        xSql = xSql & ",WK_TBL.[企業略称]"
    End If
    If (apblnIsKey_Tenpo) Then
        xSql = xSql & ",WK_TBL.[店舗CD]"
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo95")
        if CStr(xstrItemTenpoNM) <> "NULL" then
            xSql = xSql & "," & xstrItemTenpoNM
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo96")
        end if
    End If
    if CStr(xstrItemKigyoCD_L) <> "NULL" then
        xSql = xSql & "," & xstrItemKigyoCD_L
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo97")
    end if
    if CStr(xstrItemKigyoNM_L) <> "NULL" then
        xSql = xSql & "," & xstrItemKigyoNM_L
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo98")
    end if
    
    if CStr(xstrItemKigyoDisp_R) <> "NULL" then
        xSql = xSql & "," & xstrItemKigyoDisp_R
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo99")
    end if
    If (apblnIsKey_Daibunrui) Then
        xSql = xSql & ",WK_TBL.[大分類CD]"
        xSql = xSql & ",WK_TBL.[大分類名称]"
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo100")
    End If
    If (apblnIsKey_Bumon) Then
        xSql = xSql & ",WK_TBL.[部門CD]"
        xSql = xSql & ",WK_TBL.[部門名称]"
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo101")
    End If
    
    If (apblnIsKey_Kamoku) Then
        xSql = xSql & ",WK_TBL.[科目CD]"
        xSql = xSql & ",WK_TBL.[科目名称]"
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo102")
    End If
    
    Call csSQLMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo", xSql, xParameterList)
    'INSERT実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afCreateSVGWorkTanaoroshiShukeihyo(WorkCreate_funcion_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
        Set xParameterList = Nothing
        Exit Function
    End If

    '==*今回棚卸情報の更新【TBL_今回棚卸】==
    xParameterList.Clear()
    xstrUpdColumn = ""
    xstrUpdColumn = xstrUpdColumn & " UPD_TBL.[今回棚卸金額] = TMP.今回棚卸"
    xstrUpdColumn = xstrUpdColumn & ",UPD_TBL.[理論在庫使用ﾌﾗｸﾞ] = CASE WHEN ISNULL(UPD_TBL.[理論在庫使用ﾌﾗｸﾞ], 0) = 0 THEN ISNULL(TMP.理論値ﾌﾗｸﾞ, 0) ELSE UPD_TBL.[理論在庫使用ﾌﾗｸﾞ] END"
    
    xstrRefColumn = ""
    xstrRefColumn = xstrRefColumn & " SUM(TBL_今回棚卸.[棚卸金額]) AS 今回棚卸"
    xstrRefColumn = xstrRefColumn & ",MAX(TBL_今回棚卸.[理論値ﾌﾗｸﾞ]) AS 理論値ﾌﾗｸﾞ"
    xstrJoinOn = ""
    If apTempZeikomiTankaDispKbn = "2" Then
        xstrJoinOn = xstrJoinOn & " LEFT HASH JOIN ("
    Else
        xstrJoinOn = xstrJoinOn & " LEFT JOIN ("
    End If
    If (vintTankaCalcKubun <> P_CON_TANKA_CALC_MASTER) And (vintTankaCalcKubun_Han = P_CON_TANKA_CALC_KUBUN_HAN_MASTER) Then
        '通常食材と半製品の単価計算区分は一致しない ⇒ 別々に取得してUNION
        '①通常食材分
        xstrJoinOn = xstrJoinOn & afCreate_TanaoroshiInfoSubQuery(vlngKigyoCd, apdateThisTanaoroshiDate, xThisTanaGatsudo, xLastShimeDate, vintTankaCalcKubun, xblnTheoreticalValueFlg, "0", xParameterList)
        xstrJoinOn = xstrJoinOn & " UNION ALL "
        '②半製品分
        xstrJoinOn = xstrJoinOn & afCreate_TanaoroshiInfoSubQuery(vlngKigyoCd, apdateThisTanaoroshiDate, xThisTanaGatsudo, xLastShimeDate, P_CON_TANKA_CALC_MASTER, xblnTheoreticalValueFlg, "1", xParameterList)
    Else
        '食材と半製品の単価計算区分は一致する ⇒ 一括で取得
        xstrJoinOn = xstrJoinOn & afCreate_TanaoroshiInfoSubQuery(vlngKigyoCd, apdateThisTanaoroshiDate, xThisTanaGatsudo, xLastShimeDate, vintTankaCalcKubun, xblnTheoreticalValueFlg, "", xParameterList)
    End If
    xstrJoinOn = xstrJoinOn & " ) AS TBL_今回棚卸"
    xstrJoinOn = xstrJoinOn & " ON  [SVG_棚卸集計表2014].[企業CD] = TBL_今回棚卸.[企業CD]"
    If (apblnIsKey_Tenpo) Then
        xstrJoinOn = xstrJoinOn & " AND [SVG_棚卸集計表2014].[店舗CD] = TBL_今回棚卸.[店舗CD]"
    End If
    If (apblnIsKey_Bumon) Then
        xstrJoinOn = xstrJoinOn & " AND [SVG_棚卸集計表2014].[部門CD] = TBL_今回棚卸.[部門CD]"
    End If
    If (apblnIsKey_Kamoku) Then
        xstrJoinOn = xstrJoinOn & " AND [SVG_棚卸集計表2014].[科目CD] = TBL_今回棚卸.[科目CD]"
    End If
    If (apblnIsKey_Daibunrui) Then
        xstrJoinOn = xstrJoinOn & " AND [SVG_棚卸集計表2014].[大分類CD] = TBL_今回棚卸.[大分類CD]"
    End If
    
    Call csMonitorLog("WorkCreate_funcion_vbs.asp", "TBL_今回棚卸")
    If Not afUpdateSVGWorkTanaoroshiShukeihyo(vlngKigyoCd, xstrUpdColumn, xstrRefColumn, xstrJoinOn, xParameterList) Then
        Set xParameterList = Nothing
        Exit Function
    End If

    '==*前回棚卸情報の更新【TBL_前回棚卸】==
    xParameterList.Clear()
    xstrUpdColumn = ""
    xstrUpdColumn = xstrUpdColumn & " UPD_TBL.[前回棚卸金額] = TMP.前回棚卸"
    xstrUpdColumn = xstrUpdColumn & ",UPD_TBL.[理論在庫使用ﾌﾗｸﾞ] = CASE WHEN ISNULL(UPD_TBL.[理論在庫使用ﾌﾗｸﾞ], 0) = 0 THEN ISNULL(TMP.理論値ﾌﾗｸﾞ, 0) ELSE UPD_TBL.[理論在庫使用ﾌﾗｸﾞ] END"
    xstrRefColumn = ""
    xstrRefColumn = xstrRefColumn & " SUM(TBL_前回棚卸.[棚卸金額]) AS 前回棚卸"
    xstrRefColumn = xstrRefColumn & ",MAX(TBL_前回棚卸.[理論値ﾌﾗｸﾞ]) AS 理論値ﾌﾗｸﾞ"
    xstrJoinOn = ""
    If apTempZeikomiTankaDispKbn = "2" Then
        xstrJoinOn = xstrJoinOn & " LEFT HASH JOIN ("
    Else
        xstrJoinOn = xstrJoinOn & " LEFT JOIN ("
    End If
    If (vintTankaCalcKubun <> P_CON_TANKA_CALC_MASTER) And (vintTankaCalcKubun_Han = P_CON_TANKA_CALC_KUBUN_HAN_MASTER) Then
        '通常食材と半製品の単価計算区分は一致しない ⇒ 別々に取得してUNION
        '①通常食材分
        xstrJoinOn = xstrJoinOn & afCreate_TanaoroshiInfoSubQuery(vlngKigyoCd, apdatePrevTanaoroshiDate, xPrevTanaGatsudo, xLastShimeDate, vintTankaCalcKubun, xblnTheoreticalValueFlg, "0", xParameterList)
        xstrJoinOn = xstrJoinOn & " UNION ALL "
        '②半製品分
        xstrJoinOn = xstrJoinOn & afCreate_TanaoroshiInfoSubQuery(vlngKigyoCd, apdatePrevTanaoroshiDate, xPrevTanaGatsudo, xLastShimeDate, P_CON_TANKA_CALC_MASTER, xblnTheoreticalValueFlg, "1", xParameterList)
    Else
        '食材と半製品の単価計算区分は一致する ⇒ 一括で取得
        xstrJoinOn = xstrJoinOn & afCreate_TanaoroshiInfoSubQuery(vlngKigyoCd, apdatePrevTanaoroshiDate, xPrevTanaGatsudo, xLastShimeDate, vintTankaCalcKubun, xblnTheoreticalValueFlg, "", xParameterList)
    End If
    xstrJoinOn = xstrJoinOn & " ) AS TBL_前回棚卸"
    xstrJoinOn = xstrJoinOn & " ON  [SVG_棚卸集計表2014].[企業CD] = TBL_前回棚卸.[企業CD]"
    If (apblnIsKey_Tenpo) Then
        xstrJoinOn = xstrJoinOn & " AND [SVG_棚卸集計表2014].[店舗CD] = TBL_前回棚卸.[店舗CD]"
    End If
    If (apblnIsKey_Bumon) Then
        xstrJoinOn = xstrJoinOn & " AND [SVG_棚卸集計表2014].[部門CD] = TBL_前回棚卸.[部門CD]"
    End If
    If (apblnIsKey_Kamoku) Then
        xstrJoinOn = xstrJoinOn & " AND [SVG_棚卸集計表2014].[科目CD] = TBL_前回棚卸.[科目CD]"
    End If
    If (apblnIsKey_Daibunrui) Then
        xstrJoinOn = xstrJoinOn & " AND [SVG_棚卸集計表2014].[大分類CD] = TBL_前回棚卸.[大分類CD]"
    End If
    
    Call csMonitorLog("WorkCreate_funcion_vbs.asp", "TBL_前回棚卸")
    If Not afUpdateSVGWorkTanaoroshiShukeihyo(vlngKigyoCd, xstrUpdColumn, xstrRefColumn, xstrJoinOn, xParameterList) Then
        Set xParameterList = Nothing
        Exit Function
    End If

    '==*前々回棚卸情報の更新【TBL_前々回棚卸】==
    If apdatePrev_PrevTanaoroshidate <> "" Then
        xParameterList.Clear()
        xstrUpdColumn = ""
        xstrUpdColumn = xstrUpdColumn & " UPD_TBL.[前々回棚卸金額] = TMP.前々回棚卸"
        xstrUpdColumn = xstrUpdColumn & ",UPD_TBL.[理論在庫使用ﾌﾗｸﾞ] = CASE WHEN ISNULL(UPD_TBL.[理論在庫使用ﾌﾗｸﾞ], 0) = 0 THEN ISNULL(TMP.理論値ﾌﾗｸﾞ, 0) ELSE UPD_TBL.[理論在庫使用ﾌﾗｸﾞ] END"
        xstrRefColumn = ""
        xstrRefColumn = xstrRefColumn & " SUM(TBL_前々回棚卸.[棚卸金額]) AS 前々回棚卸"
        xstrRefColumn = xstrRefColumn & ",MAX(TBL_前々回棚卸.[理論値ﾌﾗｸﾞ]) AS 理論値ﾌﾗｸﾞ"
        xstrJoinOn = ""
            If apTempZeikomiTankaDispKbn = "2" Then
            xstrJoinOn = xstrJoinOn & " LEFT HASH JOIN ("
        Else
            xstrJoinOn = xstrJoinOn & " LEFT JOIN ("
        End If
        If (vintTankaCalcKubun <> P_CON_TANKA_CALC_MASTER) And (vintTankaCalcKubun_Han = P_CON_TANKA_CALC_KUBUN_HAN_MASTER) Then
            '通常食材と半製品の単価計算区分は一致しない ⇒ 別々に取得してUNION
            '①通常食材分
            xstrJoinOn = xstrJoinOn & afCreate_TanaoroshiInfoSubQuery(vlngKigyoCd, apdatePrev_PrevTanaoroshidate, xPrev_PrevTanaGatsudo, xLastShimeDate, vintTankaCalcKubun, xblnTheoreticalValueFlg, "0", xParameterList)
            xstrJoinOn = xstrJoinOn & " UNION ALL "
            '②半製品分
            xstrJoinOn = xstrJoinOn & afCreate_TanaoroshiInfoSubQuery(vlngKigyoCd, apdatePrev_PrevTanaoroshidate, xPrev_PrevTanaGatsudo, xLastShimeDate, P_CON_TANKA_CALC_MASTER, xblnTheoreticalValueFlg, "1", xParameterList)
        Else
            '食材と半製品の単価計算区分は一致する ⇒ 一括で取得
            xstrJoinOn = xstrJoinOn & afCreate_TanaoroshiInfoSubQuery(vlngKigyoCd, apdatePrev_PrevTanaoroshidate, xPrev_PrevTanaGatsudo, xLastShimeDate, vintTankaCalcKubun, xblnTheoreticalValueFlg, "", xParameterList)
        End If
        xstrJoinOn = xstrJoinOn & " ) AS TBL_前々回棚卸"
        xstrJoinOn = xstrJoinOn & " ON  [SVG_棚卸集計表2014].[企業CD] = TBL_前々回棚卸.[企業CD]"
        If (apblnIsKey_Tenpo) Then
            xstrJoinOn = xstrJoinOn & " AND [SVG_棚卸集計表2014].[店舗CD] = TBL_前々回棚卸.[店舗CD]"
        End If
        If (apblnIsKey_Bumon) Then
            xstrJoinOn = xstrJoinOn & " AND [SVG_棚卸集計表2014].[部門CD] = TBL_前々回棚卸.[部門CD]"
        End If
        If (apblnIsKey_Kamoku) Then
            xstrJoinOn = xstrJoinOn & " AND [SVG_棚卸集計表2014].[科目CD] = TBL_前々回棚卸.[科目CD]"
        End If
        If (apblnIsKey_Daibunrui) Then
            xstrJoinOn = xstrJoinOn & " AND [SVG_棚卸集計表2014].[大分類CD] = TBL_前々回棚卸.[大分類CD]"
        End If
        
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "TBL_前々回棚卸")
        If Not afUpdateSVGWorkTanaoroshiShukeihyo(vlngKigyoCd, xstrUpdColumn, xstrRefColumn, xstrJoinOn, xParameterList) Then
            Set xParameterList = Nothing
            Exit Function
        End If
    End If

    '==*仕入入庫情報の更新【TBL_仕入入庫】==
    xParameterList.Clear()
    xstrUpdColumn = ""
    xstrUpdColumn = xstrUpdColumn & " UPD_TBL.[仕入入庫金額] = TMP.仕入入庫金額"
    xstrUpdColumn = xstrUpdColumn & ",UPD_TBL.[仕入入庫金額_出力用] = TMP.仕入金額_出力用"
    xstrRefColumn = ""
    xstrRefColumn = xstrRefColumn & " SUM(IsNull(TBL_仕入入庫.[仕入金額],0)) AS 仕入入庫金額"
    If apTempZeikomiTankaDispKbn = "2" Then
        xstrRefColumn = xstrRefColumn & ",SUM(IsNull(TBL_仕入入庫.[出力用仕入金額],0)) AS 仕入金額_出力用"
    Else
        xstrRefColumn = xstrRefColumn & ",SUM(IsNull(TBL_仕入入庫.[仕入金額],0)) AS 仕入金額_出力用"
    End If
    xstrJoinOn = ""
    xstrJoinOn = xstrJoinOn & " LEFT JOIN ("
    xstrJoinOn = xstrJoinOn & " SELECT"
    xstrJoinOn = xstrJoinOn & " TEMP_仕入伝票HF.[企業CD]"
    xstrJoinOn = xstrJoinOn & ",TEMP_仕入伝票HF.[店舗CD]"
    xstrJoinOn = xstrJoinOn & ",[M_企業食材].[大分類CD]"
    xstrJoinOn = xstrJoinOn & ",TEMP_仕入伝票HF.[部門CD]"
    xstrJoinOn = xstrJoinOn & ",[M_大分類].[科目CD]"
    xstrJoinOn = xstrJoinOn & ",[S_仕入伝票MF].[企業食材CD]"
    xstrJoinOn = xstrJoinOn & ",SUM(CASE WHEN TEMP_仕入伝票HF.[伝票区分] = 1 THEN -[S_仕入伝票MF].[店舗仕入金額]"
    xstrJoinOn = xstrJoinOn & "          ELSE [S_仕入伝票MF].[店舗仕入金額] END) AS 仕入金額"
    
    If apTempZeikomiTankaDispKbn = "2" Then
        xstrJoinOn = xstrJoinOn & ",SUM( ( CASE WHEN TEMP_仕入伝票HF.[伝票区分] = 1 THEN - 1 ELSE 1 END ) "
        xstrJoinOn = xstrJoinOn & "       * "
        xstrJoinOn = xstrJoinOn & "      ( CASE WHEN [S_仕入伝票MF].[消費税区分] = 1 "
        xstrJoinOn = xstrJoinOn & "        THEN dbo.fn_金額計算_整数端数処理([S_仕入伝票MF].[店舗税抜単価] * [S_仕入伝票MF].[仕入数量],[M_企業仕入先].[合計端数桁数],[M_企業仕入先].[合計端数処理区分]) "
        xstrJoinOn = xstrJoinOn & "        ELSE [S_仕入伝票MF].[店舗仕入金額] "
        xstrJoinOn = xstrJoinOn & "        END )"
        xstrJoinOn = xstrJoinOn & " ) AS 出力用仕入金額 "
    End If
    
    xstrJoinOn = xstrJoinOn & " FROM ("
    xstrJoinOn = xstrJoinOn & "     SELECT"
    xstrJoinOn = xstrJoinOn & "      [S_仕入伝票HF].[企業CD]"
    xstrJoinOn = xstrJoinOn & "     ,[S_仕入伝票HF].[企業伝票番号]"
    xstrJoinOn = xstrJoinOn & "     ,[S_仕入伝票HF].[店舗CD]"
    xstrJoinOn = xstrJoinOn & "     ,[S_仕入伝票HF].[部門CD]"
    xstrJoinOn = xstrJoinOn & "     ,[S_仕入伝票HF].[仕入先CD]"
    xstrJoinOn = xstrJoinOn & "     ,[S_仕入伝票HF].[科目CD]"
    xstrJoinOn = xstrJoinOn & "     ,[S_仕入伝票HF].[精算仕入日]"
    xstrJoinOn = xstrJoinOn & "     ,[S_仕入伝票HF].[伝票区分]"
    xstrJoinOn = xstrJoinOn & "     FROM [S_仕入伝票HF] WITH(NOLOCK)"
    xstrJoinOn = xstrJoinOn & "     INNER JOIN ("
    xstrJoinOn = xstrJoinOn &           cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, vlngKigyoCd, apintTenpoIndex, xParameterList)
    xstrJoinOn = xstrJoinOn & "     ) AS WK_選択店舗"
    xstrJoinOn = xstrJoinOn & " ON WK_選択店舗.企業CD = [S_仕入伝票HF].[企業CD]"
    xstrJoinOn = xstrJoinOn & " AND WK_選択店舗.店舗CD = [S_仕入伝票HF].[店舗CD]"
    xstrJoinOn = xstrJoinOn & "     WHERE [S_仕入伝票HF].[企業CD] = ?"
    Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)
    xstrJoinOn = xstrJoinOn & "       AND [S_仕入伝票HF].[精算仕入日] > ? AND [S_仕入伝票HF].[精算仕入日] <= ?"
    Call xParameterList.AddVarchar(apdatePrevTanaoroshiDate, 10)
    Call xParameterList.AddVarchar(apdateThisTanaoroshiDate, 10)
    xstrJoinOn = xstrJoinOn & ") AS TEMP_仕入伝票HF"
    xstrJoinOn = xstrJoinOn & " INNER JOIN [S_仕入伝票MF] WITH(NOLOCK)"
    xstrJoinOn = xstrJoinOn & " ON TEMP_仕入伝票HF.[企業CD] = [S_仕入伝票MF].[企業CD]"
    xstrJoinOn = xstrJoinOn & " AND TEMP_仕入伝票HF.[企業伝票番号] = [S_仕入伝票MF].[企業伝票番号]"
    If vintKeihiCheckKubun = 0 Then
        xstrJoinOn = xstrJoinOn & " LEFT JOIN [M_科目] WITH(NOLOCK)"
        xstrJoinOn = xstrJoinOn & " ON [M_科目].[企業CD] = TEMP_仕入伝票HF.[企業CD]"
        xstrJoinOn = xstrJoinOn & " AND [M_科目].[科目CD] = TEMP_仕入伝票HF.[科目CD]"
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo70")
    End If
    xstrJoinOn = xstrJoinOn & " INNER JOIN [M_企業食材] WITH(NOLOCK)"
    xstrJoinOn = xstrJoinOn & " ON [S_仕入伝票MF].[企業CD] = [M_企業食材].[企業CD]"
    xstrJoinOn = xstrJoinOn & " AND [S_仕入伝票MF].[企業食材CD] = [M_企業食材].[企業食材CD]"
    xstrJoinOn = xstrJoinOn & " LEFT JOIN [M_大分類] WITH(NOLOCK)"
    xstrJoinOn = xstrJoinOn & " ON [M_企業食材].[企業CD] = [M_大分類].[企業CD]"
    xstrJoinOn = xstrJoinOn & " AND [M_企業食材].[大分類CD] = [M_大分類].[大分類CD]"
    
    If apTempZeikomiTankaDispKbn = "2" Then
        xstrJoinOn = xstrJoinOn & " LEFT JOIN [M_企業仕入先] WITH (NOLOCK) "
        xstrJoinOn = xstrJoinOn & " ON [M_企業仕入先].[企業CD] = [TEMP_仕入伝票HF].[企業CD] "
        xstrJoinOn = xstrJoinOn & " AND [M_企業仕入先].[仕入先CD] = [TEMP_仕入伝票HF].[仕入先CD] "
    End If
    
    If vintKeihiCheckKubun = 0 Then
        xstrJoinOn = xstrJoinOn & " WHERE [M_科目].[経費区分] <>" & P_CON_KAMOKU_KEIHIKUBUN_KEIHI
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo71")
    End If
    xstrJoinOn = xstrJoinOn & " GROUP BY"
    xstrJoinOn = xstrJoinOn & " TEMP_仕入伝票HF.[企業CD]"
    xstrJoinOn = xstrJoinOn & ",TEMP_仕入伝票HF.[店舗CD]"
    xstrJoinOn = xstrJoinOn & ",[M_企業食材].[大分類CD]"
    xstrJoinOn = xstrJoinOn & ",TEMP_仕入伝票HF.[部門CD]"
    xstrJoinOn = xstrJoinOn & ",[M_大分類].[科目CD]"
    xstrJoinOn = xstrJoinOn & ",[S_仕入伝票MF].[企業食材CD]"
    xstrJoinOn = xstrJoinOn & ") TBL_仕入入庫"
    xstrJoinOn = xstrJoinOn & " ON  [SVG_棚卸集計表2014].[企業CD] = TBL_仕入入庫.[企業CD]"
    If (apblnIsKey_Tenpo) Then
        xstrJoinOn = xstrJoinOn & " AND [SVG_棚卸集計表2014].[店舗CD] = TBL_仕入入庫.[店舗CD]"
    End If
    If (apblnIsKey_Bumon) Then
        xstrJoinOn = xstrJoinOn & " AND [SVG_棚卸集計表2014].[部門CD] = TBL_仕入入庫.[部門CD]"
    End If
    If (apblnIsKey_Kamoku) Then
        xstrJoinOn = xstrJoinOn & " AND [SVG_棚卸集計表2014].[科目CD] = TBL_仕入入庫.[科目CD]"
    End If
    If (apblnIsKey_Daibunrui) Then
        xstrJoinOn = xstrJoinOn & " AND [SVG_棚卸集計表2014].[大分類CD] = TBL_仕入入庫.[大分類CD]"
    End If
    
    Call csMonitorLog("WorkCreate_funcion_vbs.asp", "TBL_仕入入庫")
    If Not afUpdateSVGWorkTanaoroshiShukeihyo(vlngKigyoCd, xstrUpdColumn, xstrRefColumn, xstrJoinOn, xParameterList) Then
        Set xParameterList = Nothing
        Exit Function
    End If

    '==*振替入庫情報の更新【TBL_振替入庫】==
    xParameterList.Clear()
    xstrUpdColumn = ""
    xstrUpdColumn = xstrUpdColumn & " UPD_TBL.[振替入庫金額] = TMP.振替入庫金額"
    xstrUpdColumn = xstrUpdColumn & ",UPD_TBL.[振替出庫金額] = TMP.振替出庫金額"
    xstrUpdColumn = xstrUpdColumn & ",UPD_TBL.[振替入庫金額_出力用] = TMP.振替入庫金額_出力用"
    xstrUpdColumn = xstrUpdColumn & ",UPD_TBL.[振替出庫金額_出力用] = TMP.振替出庫金額_出力用"
    xstrRefColumn = ""
    xstrRefColumn = xstrRefColumn & " SUM(IsNull(TBL_振替入庫.[振替入庫金額],0)) AS 振替入庫金額"
    xstrRefColumn = xstrRefColumn & ",SUM(IsNull(TBL_振替入庫.[振替出庫金額],0)) AS 振替出庫金額"
    If apTempZeikomiTankaDispKbn = "2" Then
        xstrRefColumn = xstrRefColumn & ",SUM(IsNull(TBL_振替入庫.[出力用振替入庫金額],0)) AS 振替入庫金額_出力用"
        xstrRefColumn = xstrRefColumn & ",SUM(IsNull(TBL_振替入庫.[出力用振替出庫金額],0)) AS 振替出庫金額_出力用"
    Else
        xstrRefColumn = xstrRefColumn & ",SUM(IsNull(TBL_振替入庫.[振替入庫金額],0)) AS 振替入庫金額_出力用"
        xstrRefColumn = xstrRefColumn & ",SUM(IsNull(TBL_振替入庫.[振替出庫金額],0)) AS 振替出庫金額_出力用"
    End If
    xstrJoinOn = ""
    xstrJoinOn = xstrJoinOn & " LEFT JOIN ("
    xstrJoinOn = xstrJoinOn & " SELECT"
    xstrJoinOn = xstrJoinOn & " [G_振替F].[企業CD]"
    xstrJoinOn = xstrJoinOn & ",[G_振替F].[振替先店舗CD]"
    xstrJoinOn = xstrJoinOn & ",[G_振替F].[企業食材CD]"
    xstrJoinOn = xstrJoinOn & ",[G_振替F].[振替先部門CD]"
    xstrJoinOn = xstrJoinOn & ",[M_大分類].[科目CD]"
    xstrJoinOn = xstrJoinOn & ",[M_大分類].[大分類CD]"
    xstrJoinOn = xstrJoinOn & ",     SUM(CASE WHEN [M_振替元店舗].[店舗区分] <> 0 OR  [M_振替先店舗].[店舗区分] =  0 THEN [G_振替F].[振替金額] ELSE 0 END) AS 振替入庫金額"
    xstrJoinOn = xstrJoinOn & ",-1 * SUM(CASE WHEN [M_振替元店舗].[店舗区分] =  0 AND [M_振替先店舗].[店舗区分] <> 0 THEN [G_振替F].[振替金額] ELSE 0 END) AS 振替出庫金額"
    
    If apTempZeikomiTankaDispKbn = "2" Then
        xstrJoinOn = xstrJoinOn & ",     SUM( "
        xstrJoinOn = xstrJoinOn & "        CASE WHEN [M_振替元店舗].[店舗区分] <> 0 OR [M_振替先店舗].[店舗区分] = 0 "
        xstrJoinOn = xstrJoinOn & "            THEN CASE WHEN [M_在庫ｺﾝﾄﾛｰﾙ].[税込食材単価金額表示区分] = 2 "
        xstrJoinOn = xstrJoinOn & "                AND (CASE WHEN [G_振替F].[振替日] >= 店舗使用食材.[新消費税区分開始日] "
        xstrJoinOn = xstrJoinOn & "                    THEN ISNULL(店舗使用食材.[新消費税区分], 0) "
        xstrJoinOn = xstrJoinOn & "                    ELSE ISNULL(店舗使用食材.[消費税区分], 0) "
        xstrJoinOn = xstrJoinOn & "                    END) = 1 "
        xstrJoinOn = xstrJoinOn & "                THEN ROUND( "
        xstrJoinOn = xstrJoinOn & "                    CASE WHEN 店舗使用食材.[消費税率区分] = 1 "
        xstrJoinOn = xstrJoinOn & "                    THEN dbo.fn_金額計算_小数端数処理(([G_振替F].[振替単価] * 100) / (100 + (CASE WHEN [G_振替F].[振替日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新消費税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧消費税率] END)), 3, [M_企業仕入先].[消費税端数処理区分]) "
        xstrJoinOn = xstrJoinOn & "                    ELSE dbo.fn_金額計算_小数端数処理(([G_振替F].[振替単価] * 100) / (100 + (CASE WHEN [G_振替F].[振替日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新軽減税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧軽減税率] END)), 3, [M_企業仕入先].[消費税端数処理区分]) "
        xstrJoinOn = xstrJoinOn & "                    END * [G_振替F].[振替数量] "
        xstrJoinOn = xstrJoinOn & "                    , 0) "
        xstrJoinOn = xstrJoinOn & "                ELSE [G_振替F].[振替金額] "
        xstrJoinOn = xstrJoinOn & "                END "
        xstrJoinOn = xstrJoinOn & "            ELSE 0 "
        xstrJoinOn = xstrJoinOn & "            END "
        xstrJoinOn = xstrJoinOn & "        ) AS 出力用振替入庫金額 "
        xstrJoinOn = xstrJoinOn & ",-1 * SUM( "
        xstrJoinOn = xstrJoinOn & "        CASE WHEN [M_振替元店舗].[店舗区分] = 0 AND [M_振替先店舗].[店舗区分] <> 0 "
        xstrJoinOn = xstrJoinOn & "            THEN CASE WHEN [M_在庫ｺﾝﾄﾛｰﾙ].[税込食材単価金額表示区分] = 2 "
        xstrJoinOn = xstrJoinOn & "                AND (CASE WHEN [G_振替F].[振替日] >= 店舗使用食材.[新消費税区分開始日] "
        xstrJoinOn = xstrJoinOn & "                    THEN ISNULL(店舗使用食材.[新消費税区分], 0) "
        xstrJoinOn = xstrJoinOn & "                    ELSE ISNULL(店舗使用食材.[消費税区分], 0) "
        xstrJoinOn = xstrJoinOn & "                    END) = 1 "
        xstrJoinOn = xstrJoinOn & "                THEN ROUND( "
        xstrJoinOn = xstrJoinOn & "                    CASE WHEN 店舗使用食材.[消費税率区分] = 1 "
        xstrJoinOn = xstrJoinOn & "                    THEN dbo.fn_金額計算_小数端数処理(([G_振替F].[振替単価] * 100) / (100 + (CASE WHEN [G_振替F].[振替日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新消費税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧消費税率] END)), 3, [M_企業仕入先].[消費税端数処理区分]) "
        xstrJoinOn = xstrJoinOn & "                    ELSE dbo.fn_金額計算_小数端数処理(([G_振替F].[振替単価] * 100) / (100 + (CASE WHEN [G_振替F].[振替日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新軽減税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧軽減税率] END)), 3, [M_企業仕入先].[消費税端数処理区分]) "
        xstrJoinOn = xstrJoinOn & "                    END * [G_振替F].[振替数量] "
        xstrJoinOn = xstrJoinOn & "                    , 0) "
        xstrJoinOn = xstrJoinOn & "                ELSE [G_振替F].[振替金額] "
        xstrJoinOn = xstrJoinOn & "                END "
        xstrJoinOn = xstrJoinOn & "            ELSE 0 "
        xstrJoinOn = xstrJoinOn & "            END "
        xstrJoinOn = xstrJoinOn & " ) AS 出力用振替出庫金額 "
    End If
    
    xstrJoinOn = xstrJoinOn & " FROM [G_振替F] WITH(NOLOCK)"
    xstrJoinOn = xstrJoinOn & " INNER JOIN ("
    xstrJoinOn = xstrJoinOn &   cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, vlngKigyoCd, apintTenpoIndex, xParameterList)
    xstrJoinOn = xstrJoinOn & " ) AS WK_選択店舗"
    xstrJoinOn = xstrJoinOn & " ON WK_選択店舗.企業CD = [G_振替F].[企業CD]"
    xstrJoinOn = xstrJoinOn & " AND WK_選択店舗.店舗CD = [G_振替F].[振替先店舗CD]"
    If apintOutputFormat = P_CON_OUTPUT_FORMAT_TATE Then
        '出力フォーマット：使用金額一覧の場合→配送部門の入庫金額に振替入庫が加味されないようにする
        xstrJoinOn = xstrJoinOn & " AND WK_選択店舗.店舗区分 <> 2"
    End If
    If vintKeihiCheckKubun = 0 Then
        xstrJoinOn = xstrJoinOn & " LEFT JOIN [M_科目] WITH(NOLOCK)"
        xstrJoinOn = xstrJoinOn & " ON [M_科目].[企業CD] = [G_振替F].[企業CD]"
        xstrJoinOn = xstrJoinOn & " AND [M_科目].[科目CD] = [G_振替F].[科目CD]"
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo75")
    End If
    xstrJoinOn = xstrJoinOn & " INNER JOIN [M_企業食材] WITH(NOLOCK)"
    xstrJoinOn = xstrJoinOn & "   ON [G_振替F].企業CD = [M_企業食材].企業CD"
    xstrJoinOn = xstrJoinOn & "  AND [G_振替F].企業食材CD = [M_企業食材].企業食材CD"
    xstrJoinOn = xstrJoinOn & " LEFT JOIN [M_大分類] WITH(NOLOCK)"
    xstrJoinOn = xstrJoinOn & "   ON [M_企業食材].企業CD = [M_大分類].企業CD"
    xstrJoinOn = xstrJoinOn & "  AND [M_企業食材].大分類CD = [M_大分類].大分類CD"
    xstrJoinOn = xstrJoinOn & " LEFT JOIN [M_店舗] [M_振替元店舗] WITH(NOLOCK)"
    xstrJoinOn = xstrJoinOn & "   ON [G_振替F].[企業CD] = [M_振替元店舗].[企業CD]"
    xstrJoinOn = xstrJoinOn & "  AND [G_振替F].[振替元店舗CD] = [M_振替元店舗].[店舗CD]"
    xstrJoinOn = xstrJoinOn & " LEFT JOIN [M_店舗] [M_振替先店舗] WITH(NOLOCK)"
    xstrJoinOn = xstrJoinOn & "   ON [G_振替F].[企業CD] = [M_振替先店舗].[企業CD]"
    xstrJoinOn = xstrJoinOn & "  AND [G_振替F].[振替先店舗CD] = [M_振替先店舗].[店舗CD]"
    
    If apTempZeikomiTankaDispKbn = "2" Then
        Set xObjArgument = New Argument_TenpoShiyoShokuzai 
        xObjArgument.Select_ShiiresakiItem = True
        xstrJoinOn = xstrJoinOn & " LEFT JOIN (" & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument) & ") AS 店舗使用食材"
        Set xObjArgument = Nothing
        xstrJoinOn = xstrJoinOn & "     ON 店舗使用食材.[企業CD] = [G_振替F].[企業CD]"
        xstrJoinOn = xstrJoinOn & "     AND 店舗使用食材.[店舗CD] = [G_振替F].[振替先店舗CD]"
        xstrJoinOn = xstrJoinOn & "     AND 店舗使用食材.[企業食材CD] = [G_振替F].[企業食材CD]"
        xstrJoinOn = xstrJoinOn & "     AND 店舗使用食材.[開始日] <= [G_振替F].[振替日] "
        xstrJoinOn = xstrJoinOn & "     AND 店舗使用食材.[終了日] > [G_振替F].[振替日] "
        xstrJoinOn = xstrJoinOn & " LEFT JOIN [M_在庫ｺﾝﾄﾛｰﾙ] WITH (NOLOCK) "
        xstrJoinOn = xstrJoinOn & "     ON [M_在庫ｺﾝﾄﾛｰﾙ].[企業CD] = [G_振替F].[企業CD] "
        xstrJoinOn = xstrJoinOn & " LEFT JOIN [M_企業仕入先] WITH (NOLOCK) "
        xstrJoinOn = xstrJoinOn & "     ON  [M_企業仕入先].[企業CD] = [G_振替F].[企業CD] "
        xstrJoinOn = xstrJoinOn & "     AND [M_企業仕入先].[仕入先CD] = 店舗使用食材.[仕入先CD] "
        xstrJoinOn = xstrJoinOn & " LEFT JOIN [M_ｺﾝﾄﾛｰﾙ] WITH (NOLOCK) "
        xstrJoinOn = xstrJoinOn & "     ON [M_ｺﾝﾄﾛｰﾙ].[ID] = 1 "
    End If
    
    xstrJoinOn = xstrJoinOn & " WHERE [G_振替F].[企業CD]= ?"
    Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)
    xstrJoinOn = xstrJoinOn & " AND [G_振替F].[振替日] > ? AND [G_振替F].[振替日] <= ? "
    Call xParameterList.AddVarchar(apdatePrevTanaoroshiDate, 10)
    Call xParameterList.AddVarchar(apdateThisTanaoroshiDate, 10)
    If vintKeihiCheckKubun = 0 Then
        xstrJoinOn = xstrJoinOn & " AND [M_科目].[経費区分] <>" & P_CON_KAMOKU_KEIHIKUBUN_KEIHI
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo76")
    End If
    xstrJoinOn = xstrJoinOn & " GROUP BY"
    xstrJoinOn = xstrJoinOn & " [G_振替F].[企業CD]"
    xstrJoinOn = xstrJoinOn & ",[G_振替F].[振替先店舗CD]"
    xstrJoinOn = xstrJoinOn & ",[G_振替F].[企業食材CD]"
    xstrJoinOn = xstrJoinOn & ",[G_振替F].[振替先部門CD]"
    xstrJoinOn = xstrJoinOn & ",[M_大分類].[科目CD]"
    xstrJoinOn = xstrJoinOn & ",[M_大分類].[大分類CD]"
    xstrJoinOn = xstrJoinOn & " ) AS TBL_振替入庫"
    xstrJoinOn = xstrJoinOn & " ON  [SVG_棚卸集計表2014].[企業CD] = TBL_振替入庫.[企業CD]"
    If (apblnIsKey_Tenpo) Then
        xstrJoinOn = xstrJoinOn & " AND [SVG_棚卸集計表2014].[店舗CD] = TBL_振替入庫.[振替先店舗CD]"
    End If
    If (apblnIsKey_Bumon) Then
        xstrJoinOn = xstrJoinOn & " AND [SVG_棚卸集計表2014].[部門CD] = TBL_振替入庫.[振替先部門CD]"
    End If
    If (apblnIsKey_Kamoku) Then
        xstrJoinOn = xstrJoinOn & " AND [SVG_棚卸集計表2014].[科目CD] = TBL_振替入庫.[科目CD]"
    End If
    If (apblnIsKey_Daibunrui) Then
        xstrJoinOn = xstrJoinOn & " AND [SVG_棚卸集計表2014].[大分類CD] = TBL_振替入庫.[大分類CD]"
    End If
    
    Call csMonitorLog("WorkCreate_funcion_vbs.asp", "TBL_振替入庫")
    If Not afUpdateSVGWorkTanaoroshiShukeihyo(vlngKigyoCd, xstrUpdColumn, xstrRefColumn, xstrJoinOn, xParameterList) Then
        Set xParameterList = Nothing
        Exit Function
    End If

    '==*生産入庫情報の更新【TBL_生産入庫】==
    xParameterList.Clear()
    xstrUpdColumn = ""
    xstrUpdColumn = xstrUpdColumn & " UPD_TBL.[生産入庫金額] = TMP.生産入庫金額"
    xstrUpdColumn = xstrUpdColumn & ",UPD_TBL.[生産入庫金額_出力用] = TMP.生産入庫金額_出力用"
    xstrRefColumn = ""
    xstrRefColumn = xstrRefColumn & " SUM(IsNull(TBL_生産入庫.[生産入庫金額],0)) AS 生産入庫金額"
    If apTempZeikomiTankaDispKbn = "2" Then
        xstrRefColumn = xstrRefColumn & ",SUM(IsNull(TBL_生産入庫.[出力用生産入庫金額],0)) AS 生産入庫金額_出力用"
    Else
        xstrRefColumn = xstrRefColumn & ",SUM(IsNull(TBL_生産入庫.[生産入庫金額],0)) AS 生産入庫金額_出力用"
    End If
    xstrJoinOn = ""
    xstrJoinOn = xstrJoinOn & " LEFT JOIN ("
    xstrJoinOn = xstrJoinOn & " SELECT"
    xstrJoinOn = xstrJoinOn & " [G_生産入庫F].[企業CD]"
    xstrJoinOn = xstrJoinOn & ",[G_生産入庫F].[店舗CD]"
    xstrJoinOn = xstrJoinOn & ",[G_生産入庫F].[企業食材CD]"
    xstrJoinOn = xstrJoinOn & ",[G_生産入庫F].[部門CD]"
    xstrJoinOn = xstrJoinOn & ",[M_大分類].[科目CD]"
    xstrJoinOn = xstrJoinOn & ",[M_大分類].[大分類CD]"
    xstrJoinOn = xstrJoinOn & " ,SUM([G_生産入庫F].[入庫金額]) AS 生産入庫金額"
    
    If apTempZeikomiTankaDispKbn = "2" Then
        xstrJoinOn = xstrJoinOn & " ,SUM( "
        xstrJoinOn = xstrJoinOn & "     CASE WHEN [M_在庫ｺﾝﾄﾛｰﾙ].[税込食材単価金額表示区分] = 2 "
        xstrJoinOn = xstrJoinOn & "         AND ( CASE WHEN [G_生産入庫F].[生産日] >= 店舗使用食材.[新消費税区分開始日] THEN ISNULL(店舗使用食材.[新消費税区分], 0) ELSE ISNULL(店舗使用食材.[消費税区分], 0) END ) = 1 "
        xstrJoinOn = xstrJoinOn & "         THEN ROUND( "
        xstrJoinOn = xstrJoinOn & "             CASE WHEN 店舗使用食材.[消費税率区分] = 1 "
        xstrJoinOn = xstrJoinOn & "             THEN dbo.fn_金額計算_小数端数処理(([G_生産入庫F].[入庫単価] * 100) / (100 + (CASE WHEN [G_生産入庫F].[生産日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新消費税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧消費税率] END)), 3, [M_企業仕入先].[消費税端数処理区分]) "
        xstrJoinOn = xstrJoinOn & "             ELSE dbo.fn_金額計算_小数端数処理(([G_生産入庫F].[入庫単価] * 100) / (100 + (CASE WHEN [G_生産入庫F].[生産日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新軽減税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧軽減税率] END)), 3, [M_企業仕入先].[消費税端数処理区分]) "
        xstrJoinOn = xstrJoinOn & "             END * [G_生産入庫F].[入庫数量], 0) "
        xstrJoinOn = xstrJoinOn & "     ELSE [G_生産入庫F].[入庫金額] "
        xstrJoinOn = xstrJoinOn & "     END "
        xstrJoinOn = xstrJoinOn & " ) AS 出力用生産入庫金額 "
    End If
    
    xstrJoinOn = xstrJoinOn & " FROM [G_生産入庫F] WITH(NOLOCK)"
    xstrJoinOn = xstrJoinOn & " INNER JOIN ("
    xstrJoinOn = xstrJoinOn &   cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, vlngKigyoCd, apintTenpoIndex, xParameterList)
    xstrJoinOn = xstrJoinOn & " ) AS WK_選択店舗"
    xstrJoinOn = xstrJoinOn & " ON WK_選択店舗.企業CD = [G_生産入庫F].[企業CD]"
    xstrJoinOn = xstrJoinOn & " AND WK_選択店舗.店舗CD = [G_生産入庫F].[店舗CD]"
    xstrJoinOn = xstrJoinOn & " INNER JOIN [M_企業食材] WITH(NOLOCK)"
    xstrJoinOn = xstrJoinOn & "   ON [G_生産入庫F].企業CD = [M_企業食材].企業CD"
    xstrJoinOn = xstrJoinOn & "  AND [G_生産入庫F].企業食材CD = [M_企業食材].企業食材CD"
    xstrJoinOn = xstrJoinOn & " LEFT JOIN [M_大分類] WITH(NOLOCK)"
    xstrJoinOn = xstrJoinOn & "   ON [M_企業食材].企業CD = [M_大分類].企業CD"
    xstrJoinOn = xstrJoinOn & "  AND [M_企業食材].大分類CD = [M_大分類].大分類CD"
    
    If apTempZeikomiTankaDispKbn = "2" Then
        Set xObjArgument = New Argument_TenpoShiyoShokuzai 
        xObjArgument.Select_ShiiresakiItem = True
        xstrJoinOn = xstrJoinOn & " LEFT JOIN (" & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument) & ") AS 店舗使用食材"
        Set xObjArgument = Nothing
        xstrJoinOn = xstrJoinOn & "     ON 店舗使用食材.[企業CD] = [G_生産入庫F].[企業CD]"
        xstrJoinOn = xstrJoinOn & "     AND 店舗使用食材.[店舗CD] = [G_生産入庫F].[店舗CD]"
        xstrJoinOn = xstrJoinOn & "     AND 店舗使用食材.[企業食材CD] = [G_生産入庫F].[企業食材CD]"
        xstrJoinOn = xstrJoinOn & "     AND 店舗使用食材.[開始日] <= [G_生産入庫F].[生産日] "
        xstrJoinOn = xstrJoinOn & "     AND 店舗使用食材.[終了日] > [G_生産入庫F].[生産日] "
        xstrJoinOn = xstrJoinOn & " LEFT JOIN [M_在庫ｺﾝﾄﾛｰﾙ] WITH (NOLOCK) "
        xstrJoinOn = xstrJoinOn & "     ON [M_在庫ｺﾝﾄﾛｰﾙ].[企業CD] = [G_生産入庫F].[企業CD] "
        xstrJoinOn = xstrJoinOn & " LEFT JOIN [M_企業仕入先] WITH (NOLOCK) "
        xstrJoinOn = xstrJoinOn & "     ON  [M_企業仕入先].[企業CD] = [G_生産入庫F].[企業CD] "
        xstrJoinOn = xstrJoinOn & "     AND [M_企業仕入先].[仕入先CD] = 店舗使用食材.[仕入先CD] "
        xstrJoinOn = xstrJoinOn & " LEFT JOIN [M_ｺﾝﾄﾛｰﾙ] WITH (NOLOCK) "
        xstrJoinOn = xstrJoinOn & "     ON [M_ｺﾝﾄﾛｰﾙ].[ID] = 1 "
    End If
    
    xstrJoinOn = xstrJoinOn & " WHERE [G_生産入庫F].[企業CD]= ?"
    Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)
    xstrJoinOn = xstrJoinOn & " AND [G_生産入庫F].[生産日] > ? AND [G_生産入庫F].[生産日] <= ? "
    Call xParameterList.AddVarchar(apdatePrevTanaoroshiDate, 10)
    Call xParameterList.AddVarchar(apdateThisTanaoroshiDate, 10)

    xstrJoinOn = xstrJoinOn & " GROUP BY"
    xstrJoinOn = xstrJoinOn & " [G_生産入庫F].[企業CD]"
    xstrJoinOn = xstrJoinOn & ",[G_生産入庫F].[店舗CD]"
    xstrJoinOn = xstrJoinOn & ",[G_生産入庫F].[企業食材CD]"
    xstrJoinOn = xstrJoinOn & ",[G_生産入庫F].[部門CD]"
    xstrJoinOn = xstrJoinOn & ",[M_大分類].[科目CD]"
    xstrJoinOn = xstrJoinOn & ",[M_大分類].[大分類CD]"
    xstrJoinOn = xstrJoinOn & " ) AS TBL_生産入庫"
    xstrJoinOn = xstrJoinOn & " ON  [SVG_棚卸集計表2014].[企業CD] = TBL_生産入庫.[企業CD]"
    If (apblnIsKey_Tenpo) Then
        xstrJoinOn = xstrJoinOn & " AND [SVG_棚卸集計表2014].[店舗CD] = TBL_生産入庫.[店舗CD]"
    End If
    If (apblnIsKey_Bumon) Then
        xstrJoinOn = xstrJoinOn & " AND [SVG_棚卸集計表2014].[部門CD] = TBL_生産入庫.[部門CD]"
    End If
    If (apblnIsKey_Kamoku) Then
        xstrJoinOn = xstrJoinOn & " AND [SVG_棚卸集計表2014].[科目CD] = TBL_生産入庫.[科目CD]"
    End If
    If (apblnIsKey_Daibunrui) Then
        xstrJoinOn = xstrJoinOn & " AND [SVG_棚卸集計表2014].[大分類CD] = TBL_生産入庫.[大分類CD]"
    End If
    
    Call csMonitorLog("WorkCreate_funcion_vbs.asp", "TBL_生産入庫")
    If Not afUpdateSVGWorkTanaoroshiShukeihyo(vlngKigyoCd, xstrUpdColumn, xstrRefColumn, xstrJoinOn, xParameterList) Then
        Set xParameterList = Nothing
        Exit Function
    End If

    '==*売上出庫・生産出庫情報の更新【TBL_出庫】==
    xParameterList.Clear()
    xstrUpdColumn = ""
    xstrUpdColumn = xstrUpdColumn & " UPD_TBL.[売上出庫金額] = TMP.売上出庫金額"
    xstrUpdColumn = xstrUpdColumn & ",UPD_TBL.[生産出庫金額] = TMP.生産出庫金額"
    xstrUpdColumn = xstrUpdColumn & ",UPD_TBL.[売上出庫金額_出力用] = TMP.売上出庫金額_出力用"
    xstrUpdColumn = xstrUpdColumn & ",UPD_TBL.[生産出庫金額_出力用] = TMP.生産出庫金額_出力用"
    xstrRefColumn = ""
    xstrRefColumn = xstrRefColumn & " SUM(IsNull(TBL_出庫.[売上出庫金額],0)) AS 売上出庫金額"
    xstrRefColumn = xstrRefColumn & ",SUM(IsNull(TBL_出庫.[生産出庫金額],0)) AS 生産出庫金額"
    If apTempZeikomiTankaDispKbn = "2" Then
        xstrRefColumn = xstrRefColumn & ",SUM(IsNull(TBL_出庫.[出力用売上出庫金額],0)) AS 売上出庫金額_出力用"
        xstrRefColumn = xstrRefColumn & ",SUM(IsNull(TBL_出庫.[出力用生産出庫金額],0)) AS 生産出庫金額_出力用"
    Else
        xstrRefColumn = xstrRefColumn & ",SUM(IsNull(TBL_出庫.[売上出庫金額],0)) AS 売上出庫金額_出力用"
        xstrRefColumn = xstrRefColumn & ",SUM(IsNull(TBL_出庫.[生産出庫金額],0)) AS 生産出庫金額_出力用"
    End If
    xstrJoinOn = ""
    xstrJoinOn = xstrJoinOn & " LEFT JOIN ("
    xstrJoinOn = xstrJoinOn & " SELECT"
    xstrJoinOn = xstrJoinOn & " [G_出庫F].[企業CD]"
    xstrJoinOn = xstrJoinOn & ",[G_出庫F].[店舗CD]"
    xstrJoinOn = xstrJoinOn & ",[G_出庫F].[企業食材CD]"
    xstrJoinOn = xstrJoinOn & ",[G_出庫F].[部門CD]"
    xstrJoinOn = xstrJoinOn & ",[M_大分類].[科目CD]"
    xstrJoinOn = xstrJoinOn & ",[M_大分類].[大分類CD]"
    xstrJoinOn = xstrJoinOn & " ,SUM(CASE WHEN [G_出庫F].[出庫区分]= " & P_CON_SHUKKO_KUBUN_URIAGE   & " THEN [G_出庫F].[出庫金額] ELSE 0 END) AS 売上出庫金額"
    xstrJoinOn = xstrJoinOn & " ,SUM(CASE WHEN [G_出庫F].[出庫区分]= " & P_CON_SHUKKO_KUBUN_PURODUCE & " THEN [G_出庫F].[出庫金額] ELSE 0 END) AS 生産出庫金額"
    
    If apTempZeikomiTankaDispKbn = "2" Then
        xstrJoinOn = xstrJoinOn & " ,SUM( "
        xstrJoinOn = xstrJoinOn & "     CASE WHEN [G_出庫F].[出庫区分] = " & P_CON_SHUKKO_KUBUN_URIAGE
        xstrJoinOn = xstrJoinOn & "     THEN CASE WHEN [M_在庫ｺﾝﾄﾛｰﾙ].[税込食材単価金額表示区分] = 2 "
        xstrJoinOn = xstrJoinOn & "         AND ( CASE WHEN [G_出庫F].[出庫日] >= 店舗使用食材.[新消費税区分開始日] THEN ISNULL(店舗使用食材.[新消費税区分], 0) ELSE ISNULL(店舗使用食材.[消費税区分], 0) END ) = 1 "
        xstrJoinOn = xstrJoinOn & "         THEN ROUND( "
        xstrJoinOn = xstrJoinOn & "             CASE WHEN 店舗使用食材.[消費税率区分] = 1 "
        xstrJoinOn = xstrJoinOn & "             THEN dbo.fn_金額計算_小数端数処理(([G_出庫F].[出庫単価] * 100) / (100 + (CASE WHEN [G_出庫F].[出庫日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新消費税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧消費税率] END)), 3, [M_企業仕入先].[消費税端数処理区分]) "
        xstrJoinOn = xstrJoinOn & "             ELSE dbo.fn_金額計算_小数端数処理(([G_出庫F].[出庫単価] * 100) / (100 + (CASE WHEN [G_出庫F].[出庫日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新軽減税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧軽減税率] END)), 3, [M_企業仕入先].[消費税端数処理区分]) "
        xstrJoinOn = xstrJoinOn & "             END * [G_出庫F].[出庫数量], 0) "
        xstrJoinOn = xstrJoinOn & "         ELSE [G_出庫F].[出庫金額] "
        xstrJoinOn = xstrJoinOn & "         END "
        xstrJoinOn = xstrJoinOn & "     ELSE 0 "
        xstrJoinOn = xstrJoinOn & "     END "
        xstrJoinOn = xstrJoinOn & " ) AS 出力用売上出庫金額 "
        xstrJoinOn = xstrJoinOn & " , SUM( "
        xstrJoinOn = xstrJoinOn & "     CASE WHEN [G_出庫F].[出庫区分] = " & P_CON_SHUKKO_KUBUN_PURODUCE
        xstrJoinOn = xstrJoinOn & "     THEN CASE WHEN [M_在庫ｺﾝﾄﾛｰﾙ].[税込食材単価金額表示区分] = 2 "
        xstrJoinOn = xstrJoinOn & "          AND ( CASE WHEN [G_出庫F].[出庫日] >= 店舗使用食材.[新消費税区分開始日] THEN ISNULL(店舗使用食材.[新消費税区分], 0) ELSE ISNULL(店舗使用食材.[消費税区分], 0) END) = 1 "
        xstrJoinOn = xstrJoinOn & "          THEN ROUND( "
        xstrJoinOn = xstrJoinOn & "                CASE WHEN 店舗使用食材.[消費税率区分] = 1 "
        xstrJoinOn = xstrJoinOn & "                THEN dbo.fn_金額計算_小数端数処理(([G_出庫F].[出庫単価] * 100) / (100 + (CASE WHEN [G_出庫F].[出庫日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新消費税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧消費税率] END)), 3, [M_企業仕入先].[消費税端数処理区分]) "
        xstrJoinOn = xstrJoinOn & "                ELSE dbo.fn_金額計算_小数端数処理(([G_出庫F].[出庫単価] * 100) / (100 + (CASE WHEN [G_出庫F].[出庫日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新軽減税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧軽減税率] END)), 3, [M_企業仕入先].[消費税端数処理区分]) "
        xstrJoinOn = xstrJoinOn & "                END * [G_出庫F].[出庫数量], 0) "
        xstrJoinOn = xstrJoinOn & "          ELSE [G_出庫F].[出庫金額] "
        xstrJoinOn = xstrJoinOn & "          END "
        xstrJoinOn = xstrJoinOn & "     ELSE 0 "
        xstrJoinOn = xstrJoinOn & "     END "
        xstrJoinOn = xstrJoinOn & " ) AS 出力用生産出庫金額 "
    End If
    
    xstrJoinOn = xstrJoinOn & " FROM [G_出庫F] WITH(NOLOCK)"
    xstrJoinOn = xstrJoinOn & " INNER JOIN ("
    xstrJoinOn = xstrJoinOn &   cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, vlngKigyoCd, apintTenpoIndex, xParameterList)
    xstrJoinOn = xstrJoinOn & " ) AS WK_選択店舗"
    xstrJoinOn = xstrJoinOn & " ON WK_選択店舗.企業CD = [G_出庫F].[企業CD]"
    xstrJoinOn = xstrJoinOn & " AND WK_選択店舗.店舗CD = [G_出庫F].[店舗CD]"
    xstrJoinOn = xstrJoinOn & " INNER JOIN [M_企業食材] WITH(NOLOCK)"
    xstrJoinOn = xstrJoinOn & "   ON [G_出庫F].企業CD = [M_企業食材].企業CD"
    xstrJoinOn = xstrJoinOn & "  AND [G_出庫F].企業食材CD = [M_企業食材].企業食材CD"
    xstrJoinOn = xstrJoinOn & " LEFT JOIN [M_大分類] WITH(NOLOCK)"
    xstrJoinOn = xstrJoinOn & "   ON [M_企業食材].企業CD = [M_大分類].企業CD"
    xstrJoinOn = xstrJoinOn & "  AND [M_企業食材].大分類CD = [M_大分類].大分類CD"
    
    If apTempZeikomiTankaDispKbn = "2" Then
        Set xObjArgument = New Argument_TenpoShiyoShokuzai 
        xObjArgument.Select_ShiiresakiItem = True
        xstrJoinOn = xstrJoinOn & " LEFT JOIN (" & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument) & ") AS 店舗使用食材"
        Set xObjArgument = Nothing
        xstrJoinOn = xstrJoinOn & "     ON 店舗使用食材.[企業CD] = [G_出庫F].[企業CD]"
        xstrJoinOn = xstrJoinOn & "     AND 店舗使用食材.[店舗CD] = [G_出庫F].[店舗CD]"
        xstrJoinOn = xstrJoinOn & "     AND 店舗使用食材.[企業食材CD] = [G_出庫F].[企業食材CD]"
        xstrJoinOn = xstrJoinOn & "     AND 店舗使用食材.[開始日] <= [G_出庫F].[出庫日] "
        xstrJoinOn = xstrJoinOn & "     AND 店舗使用食材.[終了日] > [G_出庫F].[出庫日] "
        xstrJoinOn = xstrJoinOn & " LEFT JOIN M_在庫ｺﾝﾄﾛｰﾙ WITH (NOLOCK) "
        xstrJoinOn = xstrJoinOn & "     ON [M_在庫ｺﾝﾄﾛｰﾙ].[企業CD] = [G_出庫F].[企業CD] "
        xstrJoinOn = xstrJoinOn & " LEFT JOIN M_企業仕入先 WITH (NOLOCK) "
        xstrJoinOn = xstrJoinOn & "     ON  [M_企業仕入先].[企業CD] = [G_出庫F].[企業CD] "
        xstrJoinOn = xstrJoinOn & "     AND [M_企業仕入先].[仕入先CD] = 店舗使用食材.[仕入先CD] "
        xstrJoinOn = xstrJoinOn & " LEFT JOIN M_ｺﾝﾄﾛｰﾙ WITH (NOLOCK) "
        xstrJoinOn = xstrJoinOn & "     ON M_ｺﾝﾄﾛｰﾙ.[ID] = 1 "
    End If
    
    xstrJoinOn = xstrJoinOn & " WHERE [G_出庫F].[企業CD]= ?"
    Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)
    xstrJoinOn = xstrJoinOn & " AND [G_出庫F].[出庫日] > ? AND [G_出庫F].[出庫日] <= ? "
    Call xParameterList.AddVarchar(apdatePrevTanaoroshiDate, 10)
    Call xParameterList.AddVarchar(apdateThisTanaoroshiDate, 10)

    xstrJoinOn = xstrJoinOn & " GROUP BY"
    xstrJoinOn = xstrJoinOn & " [G_出庫F].[企業CD]"
    xstrJoinOn = xstrJoinOn & ",[G_出庫F].[店舗CD]"
    xstrJoinOn = xstrJoinOn & ",[G_出庫F].[企業食材CD]"
    xstrJoinOn = xstrJoinOn & ",[G_出庫F].[部門CD]"
    xstrJoinOn = xstrJoinOn & ",[M_大分類].[科目CD]"
    xstrJoinOn = xstrJoinOn & ",[M_大分類].[大分類CD]"
    xstrJoinOn = xstrJoinOn & " ) AS TBL_出庫"
    xstrJoinOn = xstrJoinOn & " ON  [SVG_棚卸集計表2014].[企業CD] = TBL_出庫.[企業CD]"
    If (apblnIsKey_Tenpo) Then
        xstrJoinOn = xstrJoinOn & " AND [SVG_棚卸集計表2014].[店舗CD] = TBL_出庫.[店舗CD]"
    End If
    If (apblnIsKey_Bumon) Then
        xstrJoinOn = xstrJoinOn & " AND [SVG_棚卸集計表2014].[部門CD] = TBL_出庫.[部門CD]"
    End If
    If (apblnIsKey_Kamoku) Then
        xstrJoinOn = xstrJoinOn & " AND [SVG_棚卸集計表2014].[科目CD] = TBL_出庫.[科目CD]"
    End If
    If (apblnIsKey_Daibunrui) Then
        xstrJoinOn = xstrJoinOn & " AND [SVG_棚卸集計表2014].[大分類CD] = TBL_出庫.[大分類CD]"
    End If
    
    Call csMonitorLog("WorkCreate_funcion_vbs.asp", "TBL_出庫")
    If Not afUpdateSVGWorkTanaoroshiShukeihyo(vlngKigyoCd, xstrUpdColumn, xstrRefColumn, xstrJoinOn, xParameterList) Then
        Set xParameterList = Nothing
        Exit Function
    End If

    '==*振替出庫情報の更新【TBL_振替出庫】==
    xParameterList.Clear()
    xstrUpdColumn = ""
    xstrUpdColumn = xstrUpdColumn & " UPD_TBL.[振替入庫金額] = UPD_TBL.[振替入庫金額] + TMP.振替入庫金額"
    xstrUpdColumn = xstrUpdColumn & ",UPD_TBL.[振替出庫金額] = UPD_TBL.[振替出庫金額] + TMP.振替出庫金額"
    xstrUpdColumn = xstrUpdColumn & ",UPD_TBL.[振替入庫金額_出力用] = ISNULL(UPD_TBL.[振替入庫金額_出力用], 0) + TMP.[振替入庫金額_出力用]"
    xstrUpdColumn = xstrUpdColumn & ",UPD_TBL.[振替出庫金額_出力用] = ISNULL(UPD_TBL.[振替出庫金額_出力用], 0) + TMP.[振替出庫金額_出力用]"
    xstrRefColumn = ""
    xstrRefColumn = xstrRefColumn & " SUM(IsNull(TBL_振替出庫.[振替入庫金額],0)) AS 振替入庫金額"
    xstrRefColumn = xstrRefColumn & ",SUM(IsNull(TBL_振替出庫.[振替出庫金額],0)) AS 振替出庫金額"
    If apTempZeikomiTankaDispKbn = "2" Then
        xstrRefColumn = xstrRefColumn & ",SUM(IsNull(TBL_振替出庫.[出力用振替入庫金額],0)) AS 振替入庫金額_出力用"
        xstrRefColumn = xstrRefColumn & ",SUM(IsNull(TBL_振替出庫.[出力用振替出庫金額],0)) AS 振替出庫金額_出力用"
    Else
        xstrRefColumn = xstrRefColumn & ",SUM(IsNull(TBL_振替出庫.[振替入庫金額],0)) AS 振替入庫金額_出力用"
        xstrRefColumn = xstrRefColumn & ",SUM(IsNull(TBL_振替出庫.[振替出庫金額],0)) AS 振替出庫金額_出力用"
    End If
    xstrJoinOn = ""
    xstrJoinOn = xstrJoinOn & " LEFT JOIN ("
    xstrJoinOn = xstrJoinOn & " SELECT"
    xstrJoinOn = xstrJoinOn & " [G_振替F].[企業CD]"
    xstrJoinOn = xstrJoinOn & ",[G_振替F].[振替元店舗CD]"
    xstrJoinOn = xstrJoinOn & ",[G_振替F].[企業食材CD]"
    xstrJoinOn = xstrJoinOn & ",[G_振替F].[振替元部門CD]"
    xstrJoinOn = xstrJoinOn & ",[M_大分類].[科目CD]"
    xstrJoinOn = xstrJoinOn & ",[M_大分類].[大分類CD]"
    xstrJoinOn = xstrJoinOn & ",-1 * SUM(CASE WHEN [M_振替元店舗].[店舗区分] =  0 AND [M_振替先店舗].[店舗区分] <> 0 THEN [G_振替F].[振替金額] ELSE 0 END) AS 振替入庫金額"
    xstrJoinOn = xstrJoinOn & ",     SUM(CASE WHEN [M_振替元店舗].[店舗区分] <> 0 OR  [M_振替先店舗].[店舗区分] =  0 THEN [G_振替F].[振替金額] ELSE 0 END) AS 振替出庫金額"

    If apTempZeikomiTankaDispKbn = "2" Then
        xstrJoinOn = xstrJoinOn & ",-1 * SUM(CASE WHEN [M_振替元店舗].[店舗区分] = 0 AND [M_振替先店舗].[店舗区分] <> 0 "
        xstrJoinOn = xstrJoinOn & "     THEN CASE WHEN M_在庫ｺﾝﾄﾛｰﾙ.[税込食材単価金額表示区分] = 2 "
        xstrJoinOn = xstrJoinOn & "         AND (CASE WHEN G_振替F.[振替日] >= 店舗使用食材.[新消費税区分開始日]"
        xstrJoinOn = xstrJoinOn & "         THEN ISNULL(店舗使用食材.[新消費税区分], 0) "
        xstrJoinOn = xstrJoinOn & "         ELSE ISNULL(店舗使用食材.[消費税区分], 0) "
        xstrJoinOn = xstrJoinOn & "     END ) = 1 "
        xstrJoinOn = xstrJoinOn & "         THEN ROUND( "
        xstrJoinOn = xstrJoinOn & "             CASE WHEN 店舗使用食材.[消費税率区分] = 1 "
        xstrJoinOn = xstrJoinOn & "             THEN dbo.fn_金額計算_小数端数処理( (G_振替F.[振替単価] * 100 ) / ( 100 + ( CASE WHEN G_振替F.[振替日] >= M_ｺﾝﾄﾛｰﾙ.[新消費税開始日] THEN M_ｺﾝﾄﾛｰﾙ.[新消費税率] ELSE M_ｺﾝﾄﾛｰﾙ.[旧消費税率] END ) ), 3, M_企業仕入先.[消費税端数処理区分] ) "
        xstrJoinOn = xstrJoinOn & "             ELSE dbo.fn_金額計算_小数端数処理( (G_振替F.[振替単価] * 100 ) / ( 100 + ( CASE WHEN G_振替F.[振替日] >= M_ｺﾝﾄﾛｰﾙ.[新消費税開始日] THEN M_ｺﾝﾄﾛｰﾙ.[新軽減税率] ELSE M_ｺﾝﾄﾛｰﾙ.[旧軽減税率] END ) ), 3, M_企業仕入先.[消費税端数処理区分] ) "
        xstrJoinOn = xstrJoinOn & "             END * ISNULL(G_振替F.[振替数量], 0), 0 ) "
        xstrJoinOn = xstrJoinOn & "     ELSE ISNULL(G_振替F.[振替金額], 0) "
        xstrJoinOn = xstrJoinOn & "     END "
        xstrJoinOn = xstrJoinOn & " ELSE 0 END) AS 出力用振替入庫金額"
        xstrJoinOn = xstrJoinOn & ",SUM(CASE WHEN [M_振替元店舗].[店舗区分] <> 0 OR [M_振替先店舗].[店舗区分] =  0 "
        xstrJoinOn = xstrJoinOn & "     THEN CASE WHEN M_在庫ｺﾝﾄﾛｰﾙ.[税込食材単価金額表示区分] = 2 "
        xstrJoinOn = xstrJoinOn & "         AND ( CASE WHEN G_振替F.[振替日] >= 店舗使用食材.[新消費税区分開始日]"
        xstrJoinOn = xstrJoinOn & "         THEN ISNULL(店舗使用食材.[新消費税区分], 0) "
        xstrJoinOn = xstrJoinOn & "         ELSE ISNULL(店舗使用食材.[消費税区分], 0) "
        xstrJoinOn = xstrJoinOn & "     END ) = 1 "
        xstrJoinOn = xstrJoinOn & "         THEN ROUND( "
        xstrJoinOn = xstrJoinOn & "             CASE WHEN 店舗使用食材.[消費税率区分] = 1 "
        xstrJoinOn = xstrJoinOn & "             THEN dbo.fn_金額計算_小数端数処理( (G_振替F.[振替単価] * 100 ) / ( 100 + ( CASE WHEN G_振替F.[振替日] >= M_ｺﾝﾄﾛｰﾙ.[新消費税開始日] THEN M_ｺﾝﾄﾛｰﾙ.[新消費税率] ELSE M_ｺﾝﾄﾛｰﾙ.[旧消費税率] END ) ), 3, M_企業仕入先.[消費税端数処理区分] ) "
        xstrJoinOn = xstrJoinOn & "             ELSE dbo.fn_金額計算_小数端数処理( (G_振替F.[振替単価] * 100 ) / ( 100 + ( CASE WHEN G_振替F.[振替日] >= M_ｺﾝﾄﾛｰﾙ.[新消費税開始日] THEN M_ｺﾝﾄﾛｰﾙ.[新軽減税率] ELSE M_ｺﾝﾄﾛｰﾙ.[旧軽減税率] END ) ), 3, M_企業仕入先.[消費税端数処理区分] ) "
        xstrJoinOn = xstrJoinOn & "             END * ISNULL(G_振替F.[振替数量], 0), 0 ) "
        xstrJoinOn = xstrJoinOn & "         ELSE ISNULL(G_振替F.[振替金額], 0) "
        xstrJoinOn = xstrJoinOn & "     END "
        xstrJoinOn = xstrJoinOn & " ELSE 0 END) AS 出力用振替出庫金額"
    End If

    xstrJoinOn = xstrJoinOn & " FROM [G_振替F] WITH(NOLOCK)"
    xstrJoinOn = xstrJoinOn & " INNER JOIN ("
    xstrJoinOn = xstrJoinOn &   cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, vlngKigyoCd, apintTenpoIndex, xParameterList)
    xstrJoinOn = xstrJoinOn & " ) AS WK_選択店舗"
    xstrJoinOn = xstrJoinOn & " ON WK_選択店舗.企業CD = [G_振替F].[企業CD]"
    xstrJoinOn = xstrJoinOn & " AND WK_選択店舗.店舗CD = [G_振替F].[振替元店舗CD]"
    xstrJoinOn = xstrJoinOn & " INNER JOIN [M_企業食材] WITH(NOLOCK)"
    xstrJoinOn = xstrJoinOn & "   ON [G_振替F].企業CD = [M_企業食材].企業CD"
    xstrJoinOn = xstrJoinOn & "  AND [G_振替F].企業食材CD = [M_企業食材].企業食材CD"
    xstrJoinOn = xstrJoinOn & " LEFT JOIN [M_大分類] WITH(NOLOCK)"
    xstrJoinOn = xstrJoinOn & "   ON [M_企業食材].企業CD = [M_大分類].企業CD"
    xstrJoinOn = xstrJoinOn & "  AND [M_企業食材].大分類CD = [M_大分類].大分類CD"
    xstrJoinOn = xstrJoinOn & " LEFT JOIN [M_店舗] [M_振替元店舗] WITH(NOLOCK)"
    xstrJoinOn = xstrJoinOn & "   ON [G_振替F].[企業CD] = [M_振替元店舗].[企業CD]"
    xstrJoinOn = xstrJoinOn & "  AND [G_振替F].[振替元店舗CD] = [M_振替元店舗].[店舗CD]"
    xstrJoinOn = xstrJoinOn & " LEFT JOIN [M_店舗] [M_振替先店舗] WITH(NOLOCK)"
    xstrJoinOn = xstrJoinOn & "   ON [G_振替F].[企業CD] = [M_振替先店舗].[企業CD]"
    xstrJoinOn = xstrJoinOn & "  AND [G_振替F].[振替先店舗CD] = [M_振替先店舗].[店舗CD]"
    
    If apTempZeikomiTankaDispKbn = "2" Then
        Set xObjArgument = New Argument_TenpoShiyoShokuzai 
        xObjArgument.Select_ShiiresakiItem = True
        xstrJoinOn = xstrJoinOn & "  LEFT JOIN (" & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument) & ") AS 店舗使用食材"
        Set xObjArgument = Nothing
        xstrJoinOn = xstrJoinOn & "     ON 店舗使用食材.[企業CD] = G_振替F.[企業CD]"
        xstrJoinOn = xstrJoinOn & "     AND 店舗使用食材.[店舗CD] = G_振替F.[振替元店舗CD]"
        xstrJoinOn = xstrJoinOn & "     AND 店舗使用食材.[企業食材CD] = G_振替F.[企業食材CD]"
        xstrJoinOn = xstrJoinOn & "     AND 店舗使用食材.[開始日] <= G_振替F.[振替日] "
        xstrJoinOn = xstrJoinOn & "     AND 店舗使用食材.[終了日] > G_振替F.[振替日] "
        xstrJoinOn = xstrJoinOn & "  LEFT JOIN M_在庫ｺﾝﾄﾛｰﾙ WITH (NOLOCK) "
        xstrJoinOn = xstrJoinOn & "     ON G_振替F.[企業CD] = M_在庫ｺﾝﾄﾛｰﾙ.[企業CD] "
        xstrJoinOn = xstrJoinOn & "  LEFT JOIN M_企業仕入先 WITH (NOLOCK) "
        xstrJoinOn = xstrJoinOn & "     ON G_振替F.[企業CD] = M_企業仕入先.[企業CD] "
        xstrJoinOn = xstrJoinOn & "     AND 店舗使用食材.[仕入先CD] = M_企業仕入先.[仕入先CD] "
        xstrJoinOn = xstrJoinOn & "  LEFT JOIN M_ｺﾝﾄﾛｰﾙ WITH (NOLOCK) "
        xstrJoinOn = xstrJoinOn & "     ON M_ｺﾝﾄﾛｰﾙ.[ID] = 1 "
    End If
    
    If vintKeihiCheckKubun = 0 Then
        xstrJoinOn = xstrJoinOn & " LEFT JOIN [S_振替伝票HF] WITH (NOLOCK) "
        xstrJoinOn = xstrJoinOn & " ON   [G_振替F].[企業CD] = [S_振替伝票HF].[企業CD] "
        xstrJoinOn = xstrJoinOn & " AND  [G_振替F].[振替伝票番号] = [S_振替伝票HF].[振替伝票番号] "
        xstrJoinOn = xstrJoinOn & " LEFT JOIN [VM_食材分類別科目] "
        xstrJoinOn = xstrJoinOn & " ON   [VM_食材分類別科目].[企業CD] = [S_振替伝票HF].[企業CD] "
        xstrJoinOn = xstrJoinOn & " AND  [VM_食材分類別科目].[店舗CD] = [S_振替伝票HF].[振替元店舗CD] "
        xstrJoinOn = xstrJoinOn & " AND  [VM_食材分類別科目].[部門CD] = [S_振替伝票HF].[振替元部門CD] "
        xstrJoinOn = xstrJoinOn & " AND  [VM_食材分類別科目].[大分類CD] = [M_企業食材].[大分類CD] "
        xstrJoinOn = xstrJoinOn & " AND  [VM_食材分類別科目].[中分類CD] = [M_企業食材].[中分類CD] "
        xstrJoinOn = xstrJoinOn & " LEFT JOIN [M_科目] WITH(NOLOCK)"
        xstrJoinOn = xstrJoinOn & " ON [M_科目].[企業CD] = [G_振替F].[企業CD]"
        xstrJoinOn = xstrJoinOn & " AND CASE WHEN IsNull([S_振替伝票HF].[振替元科目CD], [G_振替F].[科目CD]) <> 0"
        xstrJoinOn = xstrJoinOn & "      THEN IsNull([S_振替伝票HF].[振替元科目CD], [G_振替F].[科目CD])"
        xstrJoinOn = xstrJoinOn & "      ELSE IsNull([VM_食材分類別科目].[科目CD], [M_大分類].[科目CD])"
        xstrJoinOn = xstrJoinOn & " END = [M_科目].[科目CD]"
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo88")
    End If
    xstrJoinOn = xstrJoinOn & " WHERE [G_振替F].[企業CD] =?"
    Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)
    xstrJoinOn = xstrJoinOn & " AND [G_振替F].[振替日] > ? AND [G_振替F].[振替日] <= ? "
    Call xParameterList.AddVarchar(apdatePrevTanaoroshiDate, 10)
    Call xParameterList.AddVarchar(apdateThisTanaoroshiDate, 10)
    If vintKeihiCheckKubun = 0 Then
        xstrJoinOn = xstrJoinOn & " AND [M_科目].[経費区分] <>" & P_CON_KAMOKU_KEIHIKUBUN_KEIHI
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateSVGWorkTanaoroshiShukeihyo89")
    End If
    xstrJoinOn = xstrJoinOn & " GROUP BY"
    xstrJoinOn = xstrJoinOn & " [G_振替F].[企業CD]"
    xstrJoinOn = xstrJoinOn & ",[G_振替F].[振替元店舗CD]"
    xstrJoinOn = xstrJoinOn & ",[G_振替F].[企業食材CD]"
    xstrJoinOn = xstrJoinOn & ",[G_振替F].[振替元部門CD]"
    xstrJoinOn = xstrJoinOn & ",[M_大分類].[科目CD]"
    xstrJoinOn = xstrJoinOn & ",[M_大分類].[大分類CD]"
    xstrJoinOn = xstrJoinOn & " ) TBL_振替出庫"
    xstrJoinOn = xstrJoinOn & " ON  [SVG_棚卸集計表2014].[企業CD] = TBL_振替出庫.[企業CD]"
    If (apblnIsKey_Tenpo) Then
        xstrJoinOn = xstrJoinOn & " AND [SVG_棚卸集計表2014].[店舗CD] = TBL_振替出庫.[振替元店舗CD]"
    End If
    If (apblnIsKey_Bumon) Then
        xstrJoinOn = xstrJoinOn & " AND [SVG_棚卸集計表2014].[部門CD] = TBL_振替出庫.[振替元部門CD]"
    End If
    If (apblnIsKey_Kamoku) Then
        xstrJoinOn = xstrJoinOn & " AND [SVG_棚卸集計表2014].[科目CD] = TBL_振替出庫.[科目CD]"
    End If
    If (apblnIsKey_Daibunrui) Then
        xstrJoinOn = xstrJoinOn & " AND [SVG_棚卸集計表2014].[大分類CD] = TBL_振替出庫.[大分類CD]"
    End If
    
    Call csMonitorLog("WorkCreate_funcion_vbs.asp", "TBL_振替出庫")
    If Not afUpdateSVGWorkTanaoroshiShukeihyo(vlngKigyoCd, xstrUpdColumn, xstrRefColumn, xstrJoinOn, xParameterList) Then
        Set xParameterList = Nothing
        Exit Function
    End If

    '==*廃棄出庫情報の更新【TBL_廃棄出庫】==
    xParameterList.Clear()
    xstrUpdColumn = ""
    xstrUpdColumn = xstrUpdColumn & " UPD_TBL.[廃棄出庫金額] = TMP.廃棄出庫金額"
    xstrUpdColumn = xstrUpdColumn & ",UPD_TBL.[廃棄出庫金額_出力用] = TMP.廃棄出庫金額_出力用"
    xstrRefColumn = ""
    xstrRefColumn = xstrRefColumn & " SUM(IsNull(TBL_廃棄出庫.[廃棄金額],0)) AS 廃棄出庫金額"
    If apTempZeikomiTankaDispKbn = "2" Then
        xstrRefColumn = xstrRefColumn & ",SUM(IsNull(TBL_廃棄出庫.[出力用廃棄金額],0)) AS 廃棄出庫金額_出力用"
    Else
        xstrRefColumn = xstrRefColumn & ",SUM(IsNull(TBL_廃棄出庫.[廃棄金額],0)) AS 廃棄出庫金額_出力用"
    End If
    xstrJoinOn = ""
    xstrJoinOn = xstrJoinOn & " LEFT JOIN ("
    xstrJoinOn = xstrJoinOn & " SELECT"
    xstrJoinOn = xstrJoinOn & " [G_食材廃棄F].[企業CD]"
    xstrJoinOn = xstrJoinOn & ",[G_食材廃棄F].[店舗CD]"
    xstrJoinOn = xstrJoinOn & ",[G_食材廃棄F].[企業食材CD]"
    xstrJoinOn = xstrJoinOn & ",[G_食材廃棄F].[部門CD]"
    xstrJoinOn = xstrJoinOn & ",[G_食材廃棄F].[廃棄日]"
    xstrJoinOn = xstrJoinOn & ",[M_大分類].[科目CD]"
    xstrJoinOn = xstrJoinOn & ",[M_大分類].[大分類CD]"
    xstrJoinOn = xstrJoinOn & ",SUM([G_食材廃棄F].[廃棄金額]) AS 廃棄金額"
    
    If apTempZeikomiTankaDispKbn = "2" Then
        xstrJoinOn = xstrJoinOn & ",SUM("
        xstrJoinOn = xstrJoinOn & "     CASE "
        xstrJoinOn = xstrJoinOn & "       WHEN M_在庫ｺﾝﾄﾛｰﾙ.[税込食材単価金額表示区分] = 2 AND "
        xstrJoinOn = xstrJoinOn & "       ( CASE WHEN G_食材廃棄F.[廃棄日] >= 店舗使用食材.[新消費税区分開始日]"
        xstrJoinOn = xstrJoinOn & "         THEN ISNULL(店舗使用食材.[新消費税区分], 0) "
        xstrJoinOn = xstrJoinOn & "         ELSE ISNULL(店舗使用食材.[消費税区分], 0) "
        xstrJoinOn = xstrJoinOn & "         END ) = 1 "
        xstrJoinOn = xstrJoinOn & "       THEN ROUND( "
        xstrJoinOn = xstrJoinOn & "           CASE WHEN 店舗使用食材.[消費税率区分] = 1 "
        xstrJoinOn = xstrJoinOn & "           THEN dbo.fn_金額計算_小数端数処理( (G_食材廃棄F.[廃棄単価] * 100 ) / "
        xstrJoinOn = xstrJoinOn & "               ( 100 + ( CASE WHEN G_食材廃棄F.[廃棄日] >= M_ｺﾝﾄﾛｰﾙ.[新消費税開始日] THEN M_ｺﾝﾄﾛｰﾙ.[新消費税率] ELSE M_ｺﾝﾄﾛｰﾙ.[旧消費税率] END ) ), 3, M_企業仕入先.[消費税端数処理区分] ) "
        xstrJoinOn = xstrJoinOn & "           ELSE dbo.fn_金額計算_小数端数処理( (G_食材廃棄F.[廃棄単価] * 100 ) / "
        xstrJoinOn = xstrJoinOn & "               ( 100 + ( CASE WHEN G_食材廃棄F.[廃棄日] >= M_ｺﾝﾄﾛｰﾙ.[新消費税開始日] THEN M_ｺﾝﾄﾛｰﾙ.[新軽減税率] ELSE M_ｺﾝﾄﾛｰﾙ.[旧軽減税率] END ) ), 3, M_企業仕入先.[消費税端数処理区分] ) "
        xstrJoinOn = xstrJoinOn & "           END * ISNULL(G_食材廃棄F.[廃棄数量], 0), 0 ) "
        xstrJoinOn = xstrJoinOn & "       ELSE ISNULL(G_食材廃棄F.[廃棄金額], 0) "
        xstrJoinOn = xstrJoinOn & "       END "
        xstrJoinOn = xstrJoinOn & "     ) AS 出力用廃棄金額"
    End If
    
    xstrJoinOn = xstrJoinOn & " FROM [G_食材廃棄F] WITH(NOLOCK)"
    xstrJoinOn = xstrJoinOn & " INNER JOIN ("
    xstrJoinOn = xstrJoinOn &   cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, vlngKigyoCd, apintTenpoIndex, xParameterList)
    xstrJoinOn = xstrJoinOn & " ) AS WK_選択店舗"
    xstrJoinOn = xstrJoinOn & " ON WK_選択店舗.企業CD = [G_食材廃棄F].[企業CD]"
    xstrJoinOn = xstrJoinOn & " AND WK_選択店舗.店舗CD = [G_食材廃棄F].[店舗CD]"
    xstrJoinOn = xstrJoinOn & " INNER JOIN [M_企業食材] WITH(NOLOCK)"
    xstrJoinOn = xstrJoinOn & "   ON [G_食材廃棄F].企業CD = [M_企業食材].企業CD"
    xstrJoinOn = xstrJoinOn & "  AND [G_食材廃棄F].企業食材CD = [M_企業食材].企業食材CD"
    xstrJoinOn = xstrJoinOn & " LEFT JOIN [M_大分類] WITH(NOLOCK)"
    xstrJoinOn = xstrJoinOn & "   ON [M_企業食材].企業CD = [M_大分類].企業CD"
    xstrJoinOn = xstrJoinOn & "  AND [M_企業食材].大分類CD = [M_大分類].大分類CD"
    
    If apTempZeikomiTankaDispKbn = "2" Then
        Set xObjArgument = New Argument_TenpoShiyoShokuzai 
        xObjArgument.Select_ShiiresakiItem = True
        xstrJoinOn = xstrJoinOn & "  LEFT JOIN (" & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument) & ") AS 店舗使用食材"
        Set xObjArgument = Nothing
        xstrJoinOn = xstrJoinOn & "      ON 店舗使用食材.[企業CD] = G_食材廃棄F.[企業CD]"
        xstrJoinOn = xstrJoinOn & "      AND 店舗使用食材.[店舗CD] =G_食材廃棄F.[店舗CD]"
        xstrJoinOn = xstrJoinOn & "      AND 店舗使用食材.[企業食材CD] = G_食材廃棄F.[企業食材CD]"
        xstrJoinOn = xstrJoinOn & "      AND 店舗使用食材.[開始日] <= G_食材廃棄F.[廃棄日] "
        xstrJoinOn = xstrJoinOn & "      AND 店舗使用食材.[終了日] > G_食材廃棄F.[廃棄日] "
        xstrJoinOn = xstrJoinOn & "  LEFT JOIN M_在庫ｺﾝﾄﾛｰﾙ WITH (NOLOCK) "
        xstrJoinOn = xstrJoinOn & "      ON G_食材廃棄F.[企業CD] = M_在庫ｺﾝﾄﾛｰﾙ.[企業CD] "
        xstrJoinOn = xstrJoinOn & "  LEFT JOIN M_企業仕入先 WITH (NOLOCK) "
        xstrJoinOn = xstrJoinOn & "      ON G_食材廃棄F.[企業CD] = M_企業仕入先.[企業CD] "
        xstrJoinOn = xstrJoinOn & "      AND 店舗使用食材.[仕入先CD] = M_企業仕入先.[仕入先CD] "
        xstrJoinOn = xstrJoinOn & "  LEFT JOIN M_ｺﾝﾄﾛｰﾙ WITH (NOLOCK) "
        xstrJoinOn = xstrJoinOn & "      ON M_ｺﾝﾄﾛｰﾙ.[ID] = 1 "
    End If

    xstrJoinOn = xstrJoinOn & " WHERE [G_食材廃棄F].[企業CD]= ?"
    Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)
    xstrJoinOn = xstrJoinOn & " AND [G_食材廃棄F].[廃棄日] > ? AND [G_食材廃棄F].[廃棄日] <= ? "
    Call xParameterList.AddVarchar(apdatePrevTanaoroshiDate, 10)
    Call xParameterList.AddVarchar(apdateThisTanaoroshiDate, 10)

    xstrJoinOn = xstrJoinOn & " GROUP BY"
    xstrJoinOn = xstrJoinOn & " [G_食材廃棄F].[企業CD]"
    xstrJoinOn = xstrJoinOn & ",[G_食材廃棄F].[店舗CD]"
    xstrJoinOn = xstrJoinOn & ",[G_食材廃棄F].[企業食材CD]"
    xstrJoinOn = xstrJoinOn & ",[G_食材廃棄F].[部門CD]"
    xstrJoinOn = xstrJoinOn & ",[G_食材廃棄F].[廃棄日]"
    xstrJoinOn = xstrJoinOn & ",[M_大分類].[科目CD]"
    xstrJoinOn = xstrJoinOn & ",[M_大分類].[大分類CD]"
    xstrJoinOn = xstrJoinOn & " ) AS TBL_廃棄出庫"
    xstrJoinOn = xstrJoinOn & " ON  [SVG_棚卸集計表2014].[企業CD] = TBL_廃棄出庫.[企業CD]"
    If (apblnIsKey_Tenpo) Then
        xstrJoinOn = xstrJoinOn & " AND [SVG_棚卸集計表2014].[店舗CD] = TBL_廃棄出庫.[店舗CD]"
    End If
    If (apblnIsKey_Bumon) Then
        xstrJoinOn = xstrJoinOn & " AND [SVG_棚卸集計表2014].[部門CD] = TBL_廃棄出庫.[部門CD]"
    End If
    If (apblnIsKey_Kamoku) Then
        xstrJoinOn = xstrJoinOn & " AND [SVG_棚卸集計表2014].[科目CD] = TBL_廃棄出庫.[科目CD]"
    End If
    If (apblnIsKey_Daibunrui) Then
        xstrJoinOn = xstrJoinOn & " AND [SVG_棚卸集計表2014].[大分類CD] = TBL_廃棄出庫.[大分類CD]"
    End If
    
    Call csMonitorLog("WorkCreate_funcion_vbs.asp", "TBL_廃棄出庫")
    If Not afUpdateSVGWorkTanaoroshiShukeihyo(vlngKigyoCd, xstrUpdColumn, xstrRefColumn, xstrJoinOn, xParameterList) Then
        Set xParameterList = Nothing
        Exit Function
    End If

    Set xParameterList = Nothing
    
    afCreateSVGWorkTanaoroshiShukeihyo = True
    
End Function

Function afUpdateSVGWorkTanaoroshiShukeihyo(ByVal vlngKigyoCd, ByVal vstrUpdColumn, ByVal vstrRefColumn, ByVal vstrJoinOn, ByVal vParameterList)
'************************************************************************
'*  関数名      : Function afUpdateSVGWorkTanaoroshiShukeihyo
'*  機能概要    : [SVG_棚卸集計表2014]更新(集計金額)
'*  引数        : vlngKigyoCd    : 企業CD
'*              : vstrUpdColumn  : 更新対象項目
'*              : vstrRefColumn  : 更新参照項目
'*              : vstrJoinOn     : 結合句(LEFT JOIN ～ ON)
'*              : vParameterList : パラーメータリスト
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.4.3 新規作成 by福岡
'*              : Rev 21.10.27 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾
'************************************************************************
    Dim xSql
    Dim xRcdCount
    Dim xTemp
    
    afUpdateSVGWorkTanaoroshiShukeihyo = False

    'タイムアウト時間を変更
    vParameterList.CommandTimeout = P_CON_SQL_TIMEOUT
    
    xSql = ""
    xSql = xSql & "UPDATE UPD_TBL SET"
    xSql = xSql & vstrUpdColumn
    xSql = xSql & " FROM"
    xSql = xSql & " [SVG_棚卸集計表2014] UPD_TBL"
    xSql = xSql & " INNER JOIN"
    xSql = xSql & "(SELECT"
    xSql = xSql & " [SVG_棚卸集計表2014].[作成日時]"
    xSql = xSql & ",[SVG_棚卸集計表2014].[AspitID]"
    xSql = xSql & ",[SVG_棚卸集計表2014].[企業CD]"
    xSql = xSql & ",[SVG_棚卸集計表2014].[店舗CD]"
    xSql = xSql & ",[SVG_棚卸集計表2014].[部門CD]"
    xSql = xSql & ",[SVG_棚卸集計表2014].[大分類CD]"
    xSql = xSql & ",[SVG_棚卸集計表2014].[科目CD]"
    xSql = xSql & "," & vstrRefColumn
    xSql = xSql & " FROM [SVG_棚卸集計表2014]"
    xSql = xSql & vstrJoinOn
    xSql = xSql & " WHERE [SVG_棚卸集計表2014].[作成日時] = ?"
    xSql = xSql & "   AND [SVG_棚卸集計表2014].[AspitID]  = ?"
    xSql = xSql & "   AND [SVG_棚卸集計表2014].[企業CD]    = ?"
    Call vParameterList.AddVarchar(apstrWorkCreateDate, 19)
    Call vParameterList.AddVarchar(SESSION("AspitID"), 60)
    Call vParameterList.AddNumeric(vlngKigyoCd, 8, 0)
    xSql = xSql & " GROUP BY"
    xSql = xSql & " [SVG_棚卸集計表2014].[作成日時]"
    xSql = xSql & ",[SVG_棚卸集計表2014].[AspitID]"
    xSql = xSql & ",[SVG_棚卸集計表2014].[企業CD]"
    xSql = xSql & ",[SVG_棚卸集計表2014].[店舗CD]"
    xSql = xSql & ",[SVG_棚卸集計表2014].[部門CD]"
    xSql = xSql & ",[SVG_棚卸集計表2014].[大分類CD]"
    xSql = xSql & ",[SVG_棚卸集計表2014].[科目CD]"
    xSql = xSql & ") AS TMP"
    xSql = xSql & " ON UPD_TBL.[作成日時] = TMP.[作成日時]"
    xSql = xSql & " AND UPD_TBL.[AspitID] = TMP.[AspitID]"
    xSql = xSql & " AND UPD_TBL.[企業CD]   = TMP.[企業CD]"
    xSql = xSql & " AND UPD_TBL.[店舗CD]   = TMP.[店舗CD]"
    xSql = xSql & " AND UPD_TBL.[部門CD]   = TMP.[部門CD]"
    xSql = xSql & " AND UPD_TBL.[大分類CD] = TMP.[大分類CD]"
    xSql = xSql & " AND UPD_TBL.[科目CD]   = TMP.[科目CD]"
    xSql = xSql & " WHERE UPD_TBL.[作成日時] = ?"
    xSql = xSql & " AND UPD_TBL.[AspitID]    = ?"
    xSql = xSql & " AND UPD_TBL.[企業CD]      = ?"
    Call vParameterList.AddVarchar(apstrWorkCreateDate, 19)
    Call vParameterList.AddVarchar(SESSION("AspitID"), 60)       
    Call vParameterList.AddNumeric(vlngKigyoCd, 8, 0)
    
    Call csSQLMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdateSVGWorkTanaoroshiShukeihyo", xSql, vParameterList)
    
    'UPDATE実行
    If Not(cfExecSql_Param(xSql, vParameterList, xRcdCount, "afUpdateSVGWorkTanaoroshiShukeihyo(WorkCreate_funcion_vbs.asp)", apstrLogName, apblnConst_DebugMode)) Then
        'DBアクセスエラー
        Exit Function
    End If
    
    afUpdateSVGWorkTanaoroshiShukeihyo = True

End Function

Function afUpdate_MeisaiLineFlg()
'************************************************************************
'*  関数名      : Function afUpdate_MeisaiLineFlg
'*  機能概要    : 明細罫線フラグの更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.8.6 新規作成 by森川
'*              : Rev 21.10.27 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    Dim xTemp
    
    Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_MeisaiLineFlg1")
    
    afUpdate_MeisaiLineFlg = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [SVG_棚卸集計表2014] SET"
    xSql = xSql & " [明細罫線フラグ] = CASE TMP.明細カウント % 3 WHEN 0 THEN 1 ELSE 0 END"
    xSql = xSql & " FROM"
    xSql = xSql & "(SELECT"
    xSql = xSql & " [作成日時]"
    xSql = xSql & ",[AspitID]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[部門CD]"
    xSql = xSql & ",[大分類CD]"
    xSql = xSql & ",[科目CD]"
    
    
    xSql = xSql & ",RANK() OVER "
    xSql = xSql & "(PARTITION BY"
    xSql = xSql & " [作成日時]"
    xSql = xSql & ",[AspitID]"
    If apintFcMode <> G_CON_FC_MODE_SVR Then
        xSql = xSql & ",[企業CD]"
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_MeisaiLineFlg2")
    Else
        xSql = xSql & ",[改ページキー]"
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_MeisaiLineFlg3")
    End If

    '*第一キー
    Select Case apintHeaderKey_1
    Case P_CON_HEADER_KEY_TENPOBUMON
        xSql = xSql & ",[店舗CD]"
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_MeisaiLineFlg4")
        If apintHeaderKey_2 <> P_CON_HEADER_KEY_NONE Then
            xSql = xSql & ",[部門CD]"
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_MeisaiLineFlg5")
        End If
    Case Else
        If apintHeaderKey_2 <> P_CON_HEADER_KEY_NONE Then
            Select Case apintHeaderKey_1
            Case P_CON_HEADER_KEY_TENPO
                xSql = xSql & ",[店舗CD]"
                Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_MeisaiLineFlg6")
            Case P_CON_HEADER_KEY_KAMOKU
                xSql = xSql & ",[科目CD]"
                Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_MeisaiLineFlg7")
            Case P_CON_HEADER_KEY_DAIBUNRUI
                xSql = xSql & ",[大分類CD]"
                Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_MeisaiLineFlg8")
            End Select
        End If
    End Select


    '*第二キー
    If apintHeaderKey_3 <> P_CON_HEADER_KEY_NONE Then
        Select Case apintHeaderKey_2
            Case P_CON_HEADER_KEY_KAMOKU
                xSql = xSql & ",[科目CD]"
                Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_MeisaiLineFlg9")
            Case P_CON_HEADER_KEY_DAIBUNRUI
                xSql = xSql & ",[大分類CD]"
                Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_MeisaiLineFlg10")
        End Select
    End If

    
    
    '===ORDER BY===
    xSql = xSql & " ORDER BY"
    xSql = xSql & afCreate_OrderBySQL(apintHeaderKey_1, apintHeaderKey_2, apintHeaderKey_3)
    

    xSql = xSql & ") AS 明細カウント"
    xSql = xSql & " FROM [SVG_棚卸集計表2014]"
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & " AND [AspitID] = ?"
    xSql = xSql & " AND ([前回棚卸金額]<> 0 OR [今回棚卸金額]<>0 OR [仕入入庫金額]<>0 OR [振替入庫金額]<>0 OR [売上出庫金額]<>0 OR [入力出庫金額]<>0 OR [振替出庫金額]<>0 OR [廃棄出庫金額]<>0)"
    xSql = xSql & ") AS TMP"
    xSql = xSql & " WHERE TMP.[作成日時] = [SVG_棚卸集計表2014].[作成日時]"
    xSql = xSql & " AND TMP.[AspitID] = [SVG_棚卸集計表2014].[AspitID]"
    xSql = xSql & " AND TMP.[企業CD] = [SVG_棚卸集計表2014].[企業CD]"
    xSql = xSql & " AND TMP.[店舗CD] = [SVG_棚卸集計表2014].[店舗CD]"
    xSql = xSql & " AND TMP.[部門CD] = [SVG_棚卸集計表2014].[部門CD]"
    xSql = xSql & " AND TMP.[大分類CD] = [SVG_棚卸集計表2014].[大分類CD]"
    xSql = xSql & " AND TMP.[科目CD] = [SVG_棚卸集計表2014].[科目CD]"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)
    Call csSQLMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_MeisaiLineFlg", xSql, xParameterList)
    
    'UPDATE実行
    If Not(cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdate_MeisaiLineFlg(WorkCreate_funcion_vbs.asp)", apstrLogName, apblnConst_DebugMode)) Then
        'DBアクセスエラー
        Set xParameterList = Nothing
        Exit Function
    End If
    Set xParameterList = Nothing
    
    
    
    afUpdate_MeisaiLineFlg = True

End Function

Function afUpdate_TanaoroshiSum()
'************************************************************************
'*  関数名      : Function afUpdate_TanaoroshiSum
'*  機能概要    : キーごとの棚卸計の更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.8.6 新規作成 by森川
'*              : Rev 18.2.28 No.18_007 棚卸集計表のタイムアウトエラー改善(s-825) by 西野
'*              : Rev 21.10.27 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    Dim xTemp
    
    Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_TanaoroshiSum1")
    
    afUpdate_TanaoroshiSum = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [SVG_棚卸集計表2014] SET"
    xSql = xSql & " [棚卸計_企業] = TBL_今回計_企業.棚卸計"
    If apintHeaderKey_1 = P_CON_HEADER_KEY_TENPOBUMON Or apintHeaderKey_2 <> P_CON_HEADER_KEY_NONE Then
        xSql = xSql & " ,[棚卸計_グループ1] = TBL_今回計_グループ1.棚卸計"
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_TanaoroshiSum2")
    End If
    If apintHeaderKey_3 <> P_CON_HEADER_KEY_NONE Then
        xSql = xSql & ",[棚卸計_グループ2] = TBL_今回計_グループ2.棚卸計"
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_TanaoroshiSum3")
    End If
    
    xSql = xSql & " FROM [SVG_棚卸集計表2014] WITH(NOLOCK)"
    '構成比計算用の棚卸計を取得
    '*今回棚卸の計
    xSql = xSql & " LEFT HASH JOIN ("
    xSql = xSql & "     SELECT"
    xSql = xSql & "      [作成日時]"
    xSql = xSql & "     ,[AspitID]"
    If apintFcMode <> G_CON_FC_MODE_SVR Then
        xSql = xSql & "     ,[企業CD]"
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_TanaoroshiSum4")
    Else
        xSql = xSql & "     ,[今回棚卸日]"
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_TanaoroshiSum5")
    End If
    xSql = xSql & "     ,SUM([今回棚卸金額]) AS 棚卸計"
    xSql = xSql & "     FROM [SVG_棚卸集計表2014] WITH(NOLOCK)"
    xSql = xSql & "     WHERE [作成日時]= ?"
    xSql = xSql & "     AND [AspitID]= ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)
    xSql = xSql & "     GROUP BY"
    xSql = xSql & "      [作成日時]"
    xSql = xSql & "     ,[AspitID]"
    If apintFcMode <> G_CON_FC_MODE_SVR Then
        xSql = xSql & "     ,[企業CD]"
    Else
        xSql = xSql & "     ,[今回棚卸日]"
    End If
    xSql = xSql & " ) AS TBL_今回計_企業"
    xSql = xSql & "  ON [SVG_棚卸集計表2014].[作成日時]=TBL_今回計_企業.[作成日時]"
    xSql = xSql & "  AND [SVG_棚卸集計表2014].[作成日時]=TBL_今回計_企業.[作成日時]"
    If apintFcMode <> G_CON_FC_MODE_SVR Then
        xSql = xSql & "  AND [SVG_棚卸集計表2014].[企業CD]=TBL_今回計_企業.[企業CD]"
    Else
        xSql = xSql & "  AND [SVG_棚卸集計表2014].[今回棚卸日]=TBL_今回計_企業.[今回棚卸日]"
    End If

    '*第一キーの計
    Select Case apintHeaderKey_1
    Case P_CON_HEADER_KEY_TENPOBUMON
        xSql = xSql & " LEFT HASH JOIN ("
       xSql = xSql & "     SELECT"
       xSql = xSql & "      [作成日時]"
       xSql = xSql & "     ,[AspitID]"
       xSql = xSql & "     ,[企業CD]"
       xSql = xSql & "     ,[店舗CD]"
       If apintHeaderKey_2 <> P_CON_HEADER_KEY_NONE Then
           xSql = xSql & ",[部門CD]"
           Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_TanaoroshiSum6")
       End If
       xSql = xSql & "     ,SUM([今回棚卸金額]) AS 棚卸計"
       xSql = xSql & "     FROM [SVG_棚卸集計表2014] WITH(NOLOCK)"
       xSql = xSql & "     WHERE [作成日時]= ?"
       xSql = xSql & "     AND [AspitID]= ?"
       Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)
       Call xParameterList.AddVarchar(SESSION("AspitID"), 60)
       xSql = xSql & "     GROUP BY"
       xSql = xSql & "      [作成日時]"
       xSql = xSql & "     ,[AspitID]"
       xSql = xSql & "     ,[企業CD]"
       xSql = xSql & "     ,[店舗CD]"
       If apintHeaderKey_2 <> P_CON_HEADER_KEY_NONE Then
           xSql = xSql & ",[部門CD]"
       End If
       xSql = xSql & " ) AS TBL_今回計_グループ1"
       xSql = xSql & "  ON [SVG_棚卸集計表2014].[作成日時]=TBL_今回計_グループ1.[作成日時]"
       xSql = xSql & "  AND [SVG_棚卸集計表2014].[AspitID]=TBL_今回計_グループ1.[AspitID]"
       xSql = xSql & "  AND [SVG_棚卸集計表2014].[企業CD]=TBL_今回計_グループ1.[企業CD]"
       xSql = xSql & "  AND [SVG_棚卸集計表2014].[店舗CD]=TBL_今回計_グループ1.[店舗CD]"
        If apintHeaderKey_2 <> P_CON_HEADER_KEY_NONE Then
            xSql = xSql & "  AND [SVG_棚卸集計表2014].[部門CD]=TBL_今回計_グループ1.[部門CD]"
        End If
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_TanaoroshiSum7")
    Case Else
        If apintHeaderKey_2 <> P_CON_HEADER_KEY_NONE Then
            xSql = xSql & " LEFT HASH JOIN ("
            xSql = xSql & "     SELECT"
            xSql = xSql & "      [作成日時]"
            xSql = xSql & "     ,[AspitID]"
            xSql = xSql & "     ,[企業CD]"
            Select Case apintHeaderKey_1
            Case P_CON_HEADER_KEY_TENPO
                xSql = xSql & ",[店舗CD]"
                If apintLogonKubun = P_CON_LOGON_KUBUN_TENPO Then
                    If apintHeaderKey_3 <> P_CON_HEADER_KEY_NONE Then
                        '※店舗ログイン時で第一キーが店舗・第三キーが無し以外の場合は第二キーの計を第一キーの計として考える
                        '(第一キーが"店舗"で第三キーが"無し"以外になるのは[店舗・科目・大分類]の場合のみ)
                        xSql = xSql & ",[科目CD]"
                        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_TanaoroshiSum8")
                    End If
                End If
                Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_TanaoroshiSum9")
            Case P_CON_HEADER_KEY_KAMOKU
                xSql = xSql & ",[科目CD]"
                Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_TanaoroshiSum12")
            Case P_CON_HEADER_KEY_DAIBUNRUI
                xSql = xSql & ",[大分類CD]"
                Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_TanaoroshiSum15")
            End Select
            xSql = xSql & "     ,SUM([今回棚卸金額]) AS 棚卸計"
            xSql = xSql & "     FROM [SVG_棚卸集計表2014] WITH(NOLOCK)"
            xSql = xSql & "     WHERE [作成日時]= ?"
            xSql = xSql & "     AND [AspitID]= ?"
            Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)
            Call xParameterList.AddVarchar(SESSION("AspitID"), 60)
            xSql = xSql & "     GROUP BY"
            xSql = xSql & "      [作成日時]"
            xSql = xSql & "     ,[AspitID]"
            xSql = xSql & "     ,[企業CD]"
            Select Case apintHeaderKey_1
            Case P_CON_HEADER_KEY_TENPO
                xSql = xSql & ",[店舗CD]"
                If apintLogonKubun = P_CON_LOGON_KUBUN_TENPO Then
                    If apintHeaderKey_3 <> P_CON_HEADER_KEY_NONE Then
                        '※店舗ログイン時・第一キーが"店舗"で第三キーが"無し"以外になるのは[店舗・科目・大分類]の場合のみ
                        xSql = xSql & ",[科目CD]"
                        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_TanaoroshiSum18")
                    End If
                End If
                Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_TanaoroshiSum19")
            Case P_CON_HEADER_KEY_KAMOKU
                xSql = xSql & ",[科目CD]"
                Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_TanaoroshiSum20")
            Case P_CON_HEADER_KEY_DAIBUNRUI
                xSql = xSql & ",[大分類CD]"
                Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_TanaoroshiSum21")
            End Select
            xSql = xSql & " ) AS TBL_今回計_グループ1"
            xSql = xSql & "  ON [SVG_棚卸集計表2014].[作成日時]=TBL_今回計_グループ1.[作成日時]"
            xSql = xSql & "  AND [SVG_棚卸集計表2014].[AspitID]=TBL_今回計_グループ1.[AspitID]"
            xSql = xSql & "  AND [SVG_棚卸集計表2014].[企業CD]=TBL_今回計_グループ1.[企業CD]"
            Select Case apintHeaderKey_1
            Case P_CON_HEADER_KEY_TENPO
                xSql = xSql & "  AND [SVG_棚卸集計表2014].[店舗CD]=TBL_今回計_グループ1.[店舗CD]"
                If apintLogonKubun = P_CON_LOGON_KUBUN_TENPO Then
                    If apintHeaderKey_3 <> P_CON_HEADER_KEY_NONE Then
                        '※店舗ログイン時・第一キーが"店舗"で第三キーが"無し"以外になるのは[店舗・科目・大分類]の場合のみ
                        xSql = xSql & "  AND [SVG_棚卸集計表2014].[科目CD]=TBL_今回計_グループ1.[科目CD]"
                        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_TanaoroshiSum24")
                    End If
                End If
                Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_TanaoroshiSum25")
            Case P_CON_HEADER_KEY_KAMOKU
                xSql = xSql & "  AND [SVG_棚卸集計表2014].[科目CD]=TBL_今回計_グループ1.[科目CD]"
                Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_TanaoroshiSum26")
            Case P_CON_HEADER_KEY_DAIBUNRUI
                xSql = xSql & "  AND [SVG_棚卸集計表2014].[大分類CD]=TBL_今回計_グループ1.[大分類CD]"
                Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_TanaoroshiSum27")
            End Select
        End If
    End Select
    
    '*第二キーの計
    If apintHeaderKey_3 <> P_CON_HEADER_KEY_NONE Then
        xSql = xSql & " LEFT HASH JOIN ("
        xSql = xSql & "     SELECT"
        xSql = xSql & "      [作成日時]"
        xSql = xSql & "     ,[AspitID]"
        xSql = xSql & "     ,[企業CD]"
        Select Case apintHeaderKey_1
        Case P_CON_HEADER_KEY_TENPO
            xSql = xSql & ",[店舗CD]"
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_TanaoroshiSum30")
        Case P_CON_HEADER_KEY_TENPOBUMON
            xSql = xSql & ",[店舗CD]"
            xSql = xSql & ",[部門CD]"
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_TanaoroshiSum31")
        Case P_CON_HEADER_KEY_KAMOKU
            xSql = xSql & ",[科目CD]"
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_TanaoroshiSum32")
        Case P_CON_HEADER_KEY_DAIBUNRUI
            xSql = xSql & ",[大分類CD]"
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_TanaoroshiSum33")
        End Select
        Select Case apintHeaderKey_2
        Case P_CON_HEADER_KEY_TENPO
            xSql = xSql & ",[店舗CD]"
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_TanaoroshiSum34")
        Case P_CON_HEADER_KEY_BUMON
            xSql = xSql & ",[部門CD]"
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_TanaoroshiSum35")
        Case P_CON_HEADER_KEY_TENPOBUMON
            xSql = xSql & ",[店舗CD]"
            xSql = xSql & ",[部門CD]"
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_TanaoroshiSum36")
        Case P_CON_HEADER_KEY_KAMOKU
            xSql = xSql & ",[科目CD]"
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_TanaoroshiSum37")
        Case P_CON_HEADER_KEY_DAIBUNRUI
            xSql = xSql & ",[大分類CD]"
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_TanaoroshiSum38")
        End Select
        xSql = xSql & "     ,SUM([今回棚卸金額]) AS 棚卸計"
        xSql = xSql & "     FROM [SVG_棚卸集計表2014] WITH(NOLOCK)"
        xSql = xSql & "     WHERE [作成日時]= ?"
        xSql = xSql & "     AND [AspitID]= ?"
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)
        Call xParameterList.AddVarchar(SESSION("AspitID"), 60)
        xSql = xSql & "     GROUP BY"
        xSql = xSql & "      [作成日時]"
        xSql = xSql & "     ,[AspitID]"
        xSql = xSql & "     ,[企業CD]"
        Select Case apintHeaderKey_1
        Case P_CON_HEADER_KEY_TENPO
            xSql = xSql & ",[店舗CD]"
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_TanaoroshiSum41")
        Case P_CON_HEADER_KEY_TENPOBUMON
            xSql = xSql & ",[店舗CD]"
            xSql = xSql & ",[部門CD]"
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_TanaoroshiSum42")
        Case P_CON_HEADER_KEY_KAMOKU
            xSql = xSql & ",[科目CD]"
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_TanaoroshiSum43")
        Case P_CON_HEADER_KEY_DAIBUNRUI
            xSql = xSql & ",[大分類CD]"
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_TanaoroshiSum44")
        End Select
        Select Case apintHeaderKey_2
        Case P_CON_HEADER_KEY_TENPO
            xSql = xSql & ",[店舗CD]"
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_TanaoroshiSum45")
        Case P_CON_HEADER_KEY_BUMON
            xSql = xSql & ",[部門CD]"    
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_TanaoroshiSum46")
        Case P_CON_HEADER_KEY_TENPOBUMON
            xSql = xSql & ",[店舗CD]"
            xSql = xSql & ",[部門CD]"
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_TanaoroshiSum47")
        Case P_CON_HEADER_KEY_KAMOKU
            xSql = xSql & ",[科目CD]"
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_TanaoroshiSum48")
        Case P_CON_HEADER_KEY_DAIBUNRUI
            xSql = xSql & ",[大分類CD]"
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_TanaoroshiSum49")
        End Select
        xSql = xSql & " ) AS TBL_今回計_グループ2"
        xSql = xSql & "  ON [SVG_棚卸集計表2014].[作成日時]=TBL_今回計_グループ2.[作成日時]"
        xSql = xSql & "  AND [SVG_棚卸集計表2014].[AspitID]=TBL_今回計_グループ2.[AspitID]"
        xSql = xSql & "  AND [SVG_棚卸集計表2014].[企業CD]=TBL_今回計_グループ2.[企業CD]"
        Select Case apintHeaderKey_1
        Case P_CON_HEADER_KEY_TENPO
            xSql = xSql & "  AND [SVG_棚卸集計表2014].[店舗CD]=TBL_今回計_グループ2.[店舗CD]"
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_TanaoroshiSum52")
        Case P_CON_HEADER_KEY_TENPOBUMON
            xSql = xSql & "  AND [SVG_棚卸集計表2014].[店舗CD]=TBL_今回計_グループ2.[店舗CD]"
            xSql = xSql & "  AND [SVG_棚卸集計表2014].[部門CD]=TBL_今回計_グループ2.[部門CD]"
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_TanaoroshiSum53")
        Case P_CON_HEADER_KEY_KAMOKU
            xSql = xSql & "  AND [SVG_棚卸集計表2014].[科目CD]=TBL_今回計_グループ2.[科目CD]"
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_TanaoroshiSum54")
        Case P_CON_HEADER_KEY_DAIBUNRUI
            xSql = xSql & "  AND [SVG_棚卸集計表2014].[大分類CD]=TBL_今回計_グループ2.[大分類CD]"
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_TanaoroshiSum55")
        End Select
        Select Case apintHeaderKey_2
        Case P_CON_HEADER_KEY_TENPO
            xSql = xSql & "  AND [SVG_棚卸集計表2014].[店舗CD]=TBL_今回計_グループ2.[店舗CD]"
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_TanaoroshiSum56")
        Case P_CON_HEADER_KEY_BUMON
            xSql = xSql & "  AND [SVG_棚卸集計表2014].[部門CD]=TBL_今回計_グループ2.[部門CD]"
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_TanaoroshiSum57")
        Case P_CON_HEADER_KEY_TENPOBUMON
            xSql = xSql & "  AND [SVG_棚卸集計表2014].[店舗CD]=TBL_今回計_グループ2.[店舗CD]"
            xSql = xSql & "  AND [SVG_棚卸集計表2014].[部門CD]=TBL_今回計_グループ2.[部門CD]"
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_TanaoroshiSum58")
        Case P_CON_HEADER_KEY_KAMOKU
            xSql = xSql & "  AND [SVG_棚卸集計表2014].[科目CD]=TBL_今回計_グループ2.[科目CD]"
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_TanaoroshiSum59")
        Case P_CON_HEADER_KEY_DAIBUNRUI
            xSql = xSql & "  AND [SVG_棚卸集計表2014].[大分類CD]=TBL_今回計_グループ2.[大分類CD]"
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_TanaoroshiSum60")
        End Select
    End If


    '===WHERE===
    xSql = xSql & " WHERE [SVG_棚卸集計表2014].[作成日時] = ?"
    xSql = xSql & " AND [SVG_棚卸集計表2014].[AspitID] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)
    
    Call csSQLMonitorLog("WorkCreate_funcion_vbs.asp", "afUpdate_TanaoroshiSum", xSql, xParameterList)
    
    'UPDATE実行
    If Not(cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdate_TanaoroshiSum(WorkCreate_funcion_vbs.asp)", apstrLogName, apblnConst_DebugMode)) Then
        'DBアクセスエラー
        Set xParameterList = Nothing
        Exit Function
    End If
    Set xParameterList = Nothing
    
    afUpdate_TanaoroshiSum = True
    
End Function

Function afCreate_TanaoroshiInfoSubQuery(ByVal vlngKigyoCd, ByVal vstrTanaoroshiDate, ByVal vstrTanaoroshiGatsudo, ByVal vstrLastShimeDate, ByVal vintTankaCalcKubun, ByVal vblnTheoreticalValueFlg, ByVal vstrHanseihinKubun, ByRef rParameterList)
'************************************************************************
'*  関数名      : Function afCreate_TanaoroshiInfoSubQuery() 
'*  機能概要    : 棚卸情報のｻﾌﾞｸｴﾘを作成する
'*  引数        : ByVal vlngKigyoCd             : 企業CD(IN)
'*              : ByVal vstrTanaoroshiDate      : 棚卸日(IN)
'*              : ByVal vstrTanaoroshiGatsudo   : 棚卸日の月度(IN)
'*              : ByVal vstrLastShimeDate       : 最終在庫締日(IN)
'*              : ByVal vintTankaCalcKubun      : 単価計算区分(IN)
'*              : ByVal vblnTheoreticalValueFlg : 理論在庫使用ﾌﾗｸﾞ(棚卸データが無ければ理論在庫数を使用する)(IN)
'*              : ByVal vstrHanseihinKubun      : 半製品区分(IN)
'*              : ByRef rParameterList          : パラメータリスト(OUT)
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : Rev 15.3.6 新在庫棚卸管理システム対応 新規作成 by 森川
'*              : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'*              : Rev 25.6.23 V2A9-1042 棚卸金額参照テーブルの標準化（s-1323） by 中間
'************************************************************************
    Dim xSql
    Dim xTemp
    Dim xstrZaikoShimeNextYM        '在庫締年月の翌月（在庫Fの年月）
    Dim xstrZaikoShimeYM_next_end   '在庫締め年月の翌月の月度終了日
    Dim xSql_Tanaoroshi_ThisMonth   '当月棚卸数のSQL
    Dim xSql_Tanaoroshi_NextMonth   '翌月棚卸数のSQL

    Dim xSql_Tanaoroshi_kingaku     '棚卸金額のSQL
    Dim xMonitorLogMessage          'モニターログメッセージ
    
    Dim ShokuzaiQueryJoinFlg        '税抜表示判断処理に必要な食材サブクエリのJOINを行うかのフラグ
    ShokuzaiQueryJoinFlg = False
    Dim xTankaSql                   '税抜処理時に複数回使用するSQL
    
    '共通SQL関数用
    Dim xObjArgument
    
    Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreate_TanaoroshiInfoSubQuery1")
    
    
    '在庫締年月の翌月（在庫Fの年月）
    xstrZaikoShimeNextYM = Left(cfFormatDateYMD(DateAdd("m", 1, apTempShimeYM & "/01")), 7)
    '在庫締め年月の翌月の月度終了日
    Call csGetGetudoDate(Left(cfFormatDateYMD(DateAdd("m", 1, vstrLastShimeDate)), 7), apTempKessanDay, apTempGatsudoFlg, xTemp, xstrZaikoShimeYM_next_end)

    If Not (vstrTanaoroshiDate <= vstrLastShimeDate) Then
    ' 未締の場合の棚卸金額計算クエリ構築(パラメータ追加を含むため、締済のケースでは構築しない)
        '棚卸数のSQLの作成
        xSql_Tanaoroshi_ThisMonth = ""
        If vblnTheoreticalValueFlg Then
            xSql_Tanaoroshi_ThisMonth = "ROUND(ISNULL([G_棚卸F].[棚卸数],TEMP_在庫.[当月末理論在庫数]), 3)"
            xSql_Tanaoroshi_NextMonth = "ROUND(ISNULL([G_棚卸F].[棚卸数],TEMP_在庫.[翌月末理論在庫数]), 3)"
        Else
            xSql_Tanaoroshi_ThisMonth = "ROUND([G_棚卸F].[棚卸数], 3)"
            xSql_Tanaoroshi_NextMonth = "ROUND([G_棚卸F].[棚卸数], 3)"
        End If

        '棚卸金額のSQLの作成(単価×数量)
        xSql_Tanaoroshi_kingaku = ""
        Select Case vintTankaCalcKubun
        Case P_CON_TANKA_CALC_LAST_SHIIRE
        '--*単価計算区分が【最終仕入単価】の場合
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "ROUND("
            '●【棚卸指定月度】=【在庫F.年月】⇒【在庫F.当月末最終仕入単価】×【棚卸F.棚卸数】
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & " (CASE WHEN ? = TEMP_在庫.年月 THEN TEMP_在庫.[当月末最終仕入単価] * " & xSql_Tanaoroshi_ThisMonth
            Call rParameterList.AddVarchar(vstrTanaoroshiGatsudo, 7)
            '●【棚卸指定月度】>【在庫F.年月】⇒【在庫F.翌月末最終仕入単価】×【棚卸F.棚卸数】
            '※この場合の指定月度は必ず【在庫F.年月】+ 1ヶ月になる(それ以降が指定された場合は棚卸データが取れないため)
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "      ELSE TEMP_在庫.[翌月末最終仕入単価] * " & xSql_Tanaoroshi_NextMonth & " END)"
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & " ,0)"
            xMonitorLogMessage = "afCreate_TanaoroshiInfoSubQuery4"
        Case P_CON_TANKA_CALC_ALL_AVERAGE
        '--*単価計算区分が【月別総平均単価】の場合
            '==*在庫単価計算ワーク を利用する
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "ROUND("
            '●【棚卸指定月度】=【在庫F.年月】
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & " (CASE WHEN ? = TEMP_在庫.年月 THEN"
            Call rParameterList.AddVarchar(vstrTanaoroshiGatsudo, 7)
            '              ** W_在庫単価計算対象.[月別総平均単価] ×【棚卸F.棚卸数】
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "        ISNULL(在庫単価計算対象_当月.[月別総平均単価],0) * " & xSql_Tanaoroshi_ThisMonth
            '●【棚卸指定月度】>【在庫F.年月】  
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "   ELSE ISNULL(在庫単価計算対象_翌月.[月別総平均単価],0) * " & xSql_Tanaoroshi_NextMonth & " END)"
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & " ,0)"
            xMonitorLogMessage = "afCreate_TanaoroshiInfoSubQuery5"
        Case P_CON_TANKA_CALC_MASTER
        '--*単価計算区分が【マスタ単価】の場合
            
            '●【締前】
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "ROUND("
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "         ISNULL("
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "             CASE WHEN WK_食材マスタ単価.[半製品区分] = 1"
            '◆半製品の場合◆
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "                  THEN CASE WHEN WK_食材マスタ単価.[配送部門CD] = 0"
            '===配送部門設定なしのﾊﾟﾀｰﾝ===
            '　→半製品原価 or 新半製品原価
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "                            THEN CASE WHEN WK_食材マスタ単価.[新半製品開始日] > ? THEN WK_食材マスタ単価.[半製品原価] ELSE WK_食材マスタ単価.[新半製品原価] END"
            Call rParameterList.AddVarchar(vstrTanaoroshiDate, 10)    '棚卸日
            '===配送部門設定ありのﾊﾟﾀｰﾝ===
            '　→(半製品原価 or 新半製品原価)＋【振替単価の考慮】
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "                            ELSE CASE WHEN WK_食材マスタ単価.[新半製品開始日] > ?"
            Call rParameterList.AddVarchar(vstrTanaoroshiDate, 10)    '棚卸日
            '--*半製品原価使用時*--
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "                                      THEN"
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "                                           CASE WHEN WK_食材マスタ単価.[新振替単価開始日] > ?"
            Call rParameterList.AddVarchar(vstrTanaoroshiDate, 10)    '棚卸日
            '----振替単価使用時：振替単価適用区分 = 0(UP率)     ：半製品原価 * (1 + 振替単価 * 0.01)
            '                  ：振替単価適用区分 = 1(UP金額)   ：半製品原価 + 振替単価
            '                  ：振替単価適用区分 = 2(固定金額) ：振替単価
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "                                                THEN CASE WK_食材マスタ単価.[振替単価適用区分]"
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "                                                         WHEN 0 THEN WK_食材マスタ単価.[半製品原価] * (1 + WK_食材マスタ単価.[振替単価] * 0.01)"
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "                                                         WHEN 1 THEN WK_食材マスタ単価.[半製品原価] + WK_食材マスタ単価.[振替単価]"
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "                                                         WHEN 2 THEN WK_食材マスタ単価.[振替単価]"
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "                                                     END"
            '----新振替単価使用時：新振替単価適用区分 = 0(UP率)     ：半製品原価 * (1 + 新振替単価 * 0.01)
            '                    ：新振替単価適用区分 = 1(UP金額)   ：半製品原価 + 新振替単価
            '                    ：新振替単価適用区分 = 2(固定金額) ：振替単価
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "                                                ELSE CASE WK_食材マスタ単価.[新振替単価適用区分]"
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "                                                         WHEN 0 THEN WK_食材マスタ単価.[半製品原価] * (1 + WK_食材マスタ単価.[新振替単価] * 0.01)"
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "                                                         WHEN 1 THEN WK_食材マスタ単価.[半製品原価] + WK_食材マスタ単価.[新振替単価]"
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "                                                         WHEN 2 THEN WK_食材マスタ単価.[新振替単価]"
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "                                                     END"
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "                                                END"
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "                                      ELSE"
            '--*新半製品原価使用時*--
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "                                           CASE WHEN WK_食材マスタ単価.[新振替単価開始日] > ?"
            Call rParameterList.AddVarchar(vstrTanaoroshiDate, 10)    '棚卸日
            '----振替単価使用時：振替単価適用区分 = 0(UP率)     ：新半製品原価 * (1 + 振替単価 * 0.01)
            '                  ：振替単価適用区分 = 1(UP金額)   ：新半製品原価 + 振替単価
            '                  ：振替単価適用区分 = 2(固定金額) ：振替単価
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "                                                THEN CASE WK_食材マスタ単価.[振替単価適用区分]"
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "                                                         WHEN 0 THEN WK_食材マスタ単価.[新半製品原価] * (1 + WK_食材マスタ単価.[振替単価] * 0.01)"
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "                                                         WHEN 1 THEN WK_食材マスタ単価.[新半製品原価] + WK_食材マスタ単価.[振替単価]"
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "                                                         WHEN 2 THEN WK_食材マスタ単価.[振替単価]"
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "                                                     END"
            '----新振替単価使用時：新振替単価適用区分 = 0(UP率)     ：新半製品原価 * (1 + 新振替単価 * 0.01)
            '                    ：新振替単価適用区分 = 1(UP金額)   ：新半製品原価 + 新振替単価
            '                    ：新振替単価適用区分 = 2(固定金額) ：新振替単価
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "                                                ELSE CASE WK_食材マスタ単価.[新振替単価適用区分]"
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "                                                         WHEN 0 THEN WK_食材マスタ単価.[新半製品原価] * (1 + WK_食材マスタ単価.[新振替単価] * 0.01)"
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "                                                         WHEN 1 THEN WK_食材マスタ単価.[新半製品原価] + WK_食材マスタ単価.[新振替単価]"
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "                                                         WHEN 2 THEN WK_食材マスタ単価.[新振替単価]"
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "                                                     END"
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "                                                END"
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "                                      END"
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "                       END"
            
            '◆食材の場合◆
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "                  ELSE"

            '==税抜処理で複数回使用するため別変数に入れる==
            xTankaSql = ""
            xTankaSql = xTankaSql & "   CASE WHEN WK_食材マスタ単価.[配送部門CD] = 0"
            '===配送部門設定なしのﾊﾟﾀｰﾝ===
            '　→店舗売価（店舗単価適用区分、新単価開始日は考慮済）
            xTankaSql = xTankaSql & "       THEN WK_食材マスタ単価.[店舗売価]"
            xTankaSql = xTankaSql & "       ELSE "
            '===配送部門設定ありのﾊﾟﾀｰﾝ===
            '　→店舗売価 ＋【振替単価の考慮】
            xTankaSql = xTankaSql & "           CASE WHEN WK_食材マスタ単価.[新振替単価開始日] > ?"
            '----振替単価使用時：振替単価適用区分 = 0(UP率)     ：店舗売価 * (1 + 振替単価 * 0.01)
            '                  ：振替単価適用区分 = 1(UP金額)   ：店舗売価 + 振替単価
            '                  ：振替単価適用区分 = 2(固定金額) ：振替単価
            xTankaSql = xTankaSql & "               THEN CASE WK_食材マスタ単価.[振替単価適用区分]"
            xTankaSql = xTankaSql & "                   WHEN 0 THEN WK_食材マスタ単価.[店舗売価] * (1 + WK_食材マスタ単価.[振替単価] * 0.01)"
            xTankaSql = xTankaSql & "                   WHEN 1 THEN WK_食材マスタ単価.[店舗売価] + WK_食材マスタ単価.[振替単価]"
            xTankaSql = xTankaSql & "                   WHEN 2 THEN WK_食材マスタ単価.[振替単価]"
            xTankaSql = xTankaSql & "               END"
            '----新振替単価使用時：新振替単価適用区分 = 0(UP率)     ：店舗売価 * (1 + 新振替単価 * 0.01)
            '                    ：新振替単価適用区分 = 1(UP金額)   ：店舗売価 + 新振替単価
            '                    ：新振替単価適用区分 = 2(固定金額) ：新振替単価
            xTankaSql = xTankaSql & "               ELSE CASE WK_食材マスタ単価.[新振替単価適用区分]"
            xTankaSql = xTankaSql & "                    WHEN 0 THEN WK_食材マスタ単価.[店舗売価] * (1 + WK_食材マスタ単価.[新振替単価] * 0.01)"
            xTankaSql = xTankaSql & "                    WHEN 1 THEN WK_食材マスタ単価.[店舗売価] + WK_食材マスタ単価.[新振替単価]"
            xTankaSql = xTankaSql & "                    WHEN 2 THEN WK_食材マスタ単価.[新振替単価]"
            xTankaSql = xTankaSql & "               END"
            xTankaSql = xTankaSql & "           END"
            xTankaSql = xTankaSql & "   END "

            'xTankaSqlで使用するパラメータ
            Call rParameterList.AddVarchar(vstrTanaoroshiDate, 10)    '棚卸日
            Call rParameterList.AddVarchar(vstrTanaoroshiDate, 10)    '棚卸日
            Call rParameterList.AddVarchar(vstrTanaoroshiDate, 10)    '棚卸日

            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "                       CASE WHEN M_在庫ｺﾝﾄﾛｰﾙ_ﾏｽﾀ単価.[税込食材単価金額表示区分] = 2 "
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "                       AND ( CASE WHEN ? >= ISNULL(WK_食材マスタ単価.[新消費税区分開始日], '9999/99/99') "
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "                             THEN ISNULL(WK_食材マスタ単価.[新消費税区分], 0) "
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "                             ELSE ISNULL(WK_食材マスタ単価.[消費税区分], 0) END "
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "                       ) = 1 "
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "                           THEN CASE WHEN WK_食材マスタ単価.[消費税率区分] = 1 "
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "                               THEN dbo.fn_金額計算_小数端数処理( (" & xTankaSql & " * 100) / "
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "                               ( 100 + ( CASE WHEN ? >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] "
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "                                         THEN M_ｺﾝﾄﾛｰﾙ.[新消費税率] "
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "                                         ELSE M_ｺﾝﾄﾛｰﾙ.[旧消費税率] "
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "                                         END ) "
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "                               ), 3, M_企業仕入先_ﾏｽﾀ単価.[消費税端数処理区分] ) "
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "                           ELSE dbo.fn_金額計算_小数端数処理( (" & xTankaSql & " * 100) / "
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "                               ( 100 + ( CASE WHEN ? >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] "
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "                                         THEN M_ｺﾝﾄﾛｰﾙ.[新軽減税率] "
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "                                         ELSE M_ｺﾝﾄﾛｰﾙ.[旧軽減税率] "
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "                                         END ) "
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "                               ), 3, M_企業仕入先_ﾏｽﾀ単価.[消費税端数処理区分] ) "
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "                           END "
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "                       ELSE " & xTankaSql
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "                       END "
            Call rParameterList.AddVarchar(vstrTanaoroshiDate, 10)    '棚卸日
            Call rParameterList.AddVarchar(vstrTanaoroshiDate, 10)    '棚卸日
            Call rParameterList.AddVarchar(vstrTanaoroshiDate, 10)    '棚卸日
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "                  END"
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "         ,0) * " & cfIIf(vstrTanaoroshiGatsudo > xstrZaikoShimeNextYM, xSql_Tanaoroshi_NextMonth, xSql_Tanaoroshi_ThisMonth)
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & ",0)"
            xMonitorLogMessage = "afCreate_TanaoroshiInfoSubQuery9"
        Case P_CON_TANKA_CALC_FIRST_IO
        '--*単価計算区分が【先入先出法】の場合
            '==*在庫単価計算ワーク を利用する
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "ROUND("
            '●【棚卸指定月度】=【在庫F.年月】
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & " (CASE WHEN ? = TEMP_在庫.年月 "
            Call rParameterList.AddVarchar(vstrTanaoroshiGatsudo, 7)
            '              ** TMP_在庫先入先出法単価.[先入先出法単価] ×【棚卸F.棚卸数】
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "       THEN ISNULL(在庫先入先出法単価_当月.[先入先出法単価],0) * " & xSql_Tanaoroshi_ThisMonth
            '●【棚卸指定月度】>【在庫F.年月】    
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & "       ELSE ISNULL(在庫先入先出法単価_翌月.[先入先出法単価],0) * " & xSql_Tanaoroshi_NextMonth & " END)"
            xSql_Tanaoroshi_kingaku = xSql_Tanaoroshi_kingaku & ",0)"
            xMonitorLogMessage = "afCreate_TanaoroshiInfoSubQuery9"
        End Select
    End If

    
    xSql = " SELECT"
    xSql = xSql & " TEMP_在庫.[企業CD]"
    xSql = xSql & ",TEMP_在庫.[店舗CD]"
    xSql = xSql & ",TEMP_在庫.[部門CD]"
    xSql = xSql & ",TEMP_在庫.[企業食材CD]"
    xSql = xSql & ",TEMP_大分類.[科目CD]"
    xSql = xSql & ",TEMP_大分類.[大分類CD]"
    If vstrTanaoroshiDate <= vstrLastShimeDate Then
    '●【棚卸指定日】<=【最終在庫締日】⇒【棚卸F.棚卸金額】
        If vblnTheoreticalValueFlg Then
            '-- 実棚未入力食材を理論値で集計
            xSql = xSql & ",IsNull(TEMP_在庫履歴.[当月末棚卸金額], 0) AS 棚卸金額"
        Else
            '--- 実棚未入力食材は0で集計
            xSql = xSql & ",ISNULL("
            xSql = xSql & " CASE WHEN [M_在庫ｺﾝﾄﾛｰﾙ].[税込食材単価金額表示区分] = 2 "
            xSql = xSql & "     AND ( CASE WHEN [G_棚卸F].[年月日] >= 店舗使用食材.[新消費税区分開始日] THEN ISNULL(店舗使用食材.[新消費税区分], 0) ELSE ISNULL(店舗使用食材.[消費税区分], 0) END ) = 1 "
            xSql = xSql & "     THEN ROUND( "
            xSql = xSql & "         CASE WHEN 店舗使用食材.[消費税率区分] = 1 "
            xSql = xSql & "         THEN dbo.fn_金額計算_小数端数処理(([G_棚卸F].[棚卸単価] * 100) / (100 + (CASE WHEN [G_棚卸F].[年月日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新消費税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧消費税率] END)), 3, [M_企業仕入先].[消費税端数処理区分]) "
            xSql = xSql & "         ELSE dbo.fn_金額計算_小数端数処理(([G_棚卸F].[棚卸単価] * 100) / (100 + (CASE WHEN [G_棚卸F].[年月日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新軽減税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧軽減税率] END)), 3, [M_企業仕入先].[消費税端数処理区分]) "
            xSql = xSql & "         END * [G_棚卸F].[棚卸数], 0) "
            xSql = xSql & " ELSE [G_棚卸F].[棚卸金額] "
            xSql = xSql & " END, 0 ) AS 棚卸金額 "
            ShokuzaiQueryJoinFlg = True
        End If
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreate_TanaoroshiInfoSubQuery3")
    Else
        '--- 実棚入力食材はG_棚卸F参照、未入力食材は単価×数量で集計
        xSql = xSql & ",ISNULL("
        xSql = xSql & " CASE WHEN [M_在庫ｺﾝﾄﾛｰﾙ].[税込食材単価金額表示区分] = 2 "
        xSql = xSql & "     AND ( CASE WHEN [G_棚卸F].[年月日] >= 店舗使用食材.[新消費税区分開始日] THEN ISNULL(店舗使用食材.[新消費税区分], 0) ELSE ISNULL(店舗使用食材.[消費税区分], 0) END ) = 1 "
        xSql = xSql & "     THEN ROUND( "
        xSql = xSql & "         CASE WHEN 店舗使用食材.[消費税率区分] = 1 "
        xSql = xSql & "         THEN dbo.fn_金額計算_小数端数処理(([G_棚卸F].[棚卸単価] * 100) / (100 + (CASE WHEN [G_棚卸F].[年月日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新消費税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧消費税率] END)), 3, [M_企業仕入先].[消費税端数処理区分]) "
        xSql = xSql & "         ELSE dbo.fn_金額計算_小数端数処理(([G_棚卸F].[棚卸単価] * 100) / (100 + (CASE WHEN [G_棚卸F].[年月日] >= [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] THEN [M_ｺﾝﾄﾛｰﾙ].[新軽減税率] ELSE [M_ｺﾝﾄﾛｰﾙ].[旧軽減税率] END)), 3, [M_企業仕入先].[消費税端数処理区分]) "
        xSql = xSql & "         END * [G_棚卸F].[棚卸数], 0) "
        xSql = xSql & " ELSE [G_棚卸F].[棚卸金額] "
        xSql = xSql & " END, "
        xSql = xSql & xSql_Tanaoroshi_kingaku   '事前に構築した単価×数量クエリ
        xSql = xSql & ") AS 棚卸金額"
        ShokuzaiQueryJoinFlg = True
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", xMonitorLogMessage)
    End If
    If vblnTheoreticalValueFlg Then
        xSql = xSql & " ,CASE WHEN [G_棚卸F].[企業CD] IS NULL THEN 1 ELSE 0 END AS 理論値ﾌﾗｸﾞ "
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreate_TanaoroshiInfoSubQuery10")
    Else
        xSql = xSql & " ,0 AS 理論値ﾌﾗｸﾞ "
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreate_TanaoroshiInfoSubQuery11")
    End If
    
    '==*在庫情報【TEMP_在庫】==
    xSql = xSql & "  FROM (" & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, vlngKigyoCd, apintTenpoIndex, rParameterList)
    xSql = xSql & "       ) AS WK_選択店舗"
    xSql = xSql & " INNER JOIN"
    If apTempZeikomiTankaDispKbn = "2" Then
        '税込単価を税抜表示する場合
        xSql = xSql & "       [VG_在庫_棚卸集計表用] AS TEMP_在庫 WITH(NOLOCK)"
    Else
        xSql = xSql & "       [VG_在庫] AS TEMP_在庫 WITH(NOLOCK)"
    End If
    xSql = xSql & "    ON WK_選択店舗.企業CD = [TEMP_在庫].[企業CD]"
    xSql = xSql & "   AND WK_選択店舗.店舗CD = [TEMP_在庫].[店舗CD]"

    '==*企業食材情報【TEMP_企業食材】==
    If vintTankaCalcKubun <> P_CON_TANKA_CALC_MASTER Then
        xSql = xSql & " INNER JOIN"
    Else
        xSql = xSql & " LEFT JOIN"
    End If
    xSql = xSql & " [M_企業食材] AS TEMP_企業食材 WITH(NOLOCK)"
    xSql = xSql & "   ON TEMP_在庫.企業CD = TEMP_企業食材.企業CD"
    xSql = xSql & "  AND TEMP_在庫.企業食材CD = TEMP_企業食材.企業食材CD"
    '==*大分類情報【TEMP_大分類】==
    xSql = xSql & " LEFT JOIN [M_大分類] TEMP_大分類 WITH(NOLOCK)"
    xSql = xSql & "   ON TEMP_企業食材.企業CD = TEMP_大分類.企業CD"
    xSql = xSql & "  AND TEMP_企業食材.大分類CD = TEMP_大分類.大分類CD"
    
    If vintTankaCalcKubun = P_CON_TANKA_CALC_ALL_AVERAGE Then
        '==*在庫単価計算ワーク を利用する
        xSql = xSql & " LEFT JOIN [W_在庫単価計算対象] AS 在庫単価計算対象_当月 WITH(NOLOCK)" 
        xSql = xSql & " ON 在庫単価計算対象_当月.作成日時 = ?"
        xSql = xSql & " AND 在庫単価計算対象_当月.AspitID = ?"
        Call rParameterList.AddVarchar(apstrExeKickDateTime, 26)    '作成日時, varchar(26)
        Call rParameterList.AddVarchar(SESSION("AspitID"), 60)      'AspitID, varchar(60)
        xSql = xSql & " AND 在庫単価計算対象_当月.企業CD = TEMP_在庫.企業CD"
        xSql = xSql & " AND 在庫単価計算対象_当月.企業食材CD = TEMP_在庫.企業食材CD"
        xSql = xSql & " AND 在庫単価計算対象_当月.店舗CD = TEMP_在庫.店舗CD"
        xSql = xSql & " AND 在庫単価計算対象_当月.部門CD = TEMP_在庫.部門CD"
        xSql = xSql & " AND 在庫単価計算対象_当月.当月翌月フラグ = 0"

        xSql = xSql & " LEFT JOIN [W_在庫単価計算対象] AS 在庫単価計算対象_翌月 WITH(NOLOCK)" 
        xSql = xSql & " ON 在庫単価計算対象_翌月.作成日時 = ?"
        xSql = xSql & " AND 在庫単価計算対象_翌月.AspitID = ?"
        Call rParameterList.AddVarchar(apstrExeKickDateTime, 26)    '作成日時, varchar(26)
        Call rParameterList.AddVarchar(SESSION("AspitID"), 60)      'AspitID, varchar(60)
        xSql = xSql & " AND 在庫単価計算対象_翌月.企業CD = TEMP_在庫.企業CD"
        xSql = xSql & " AND 在庫単価計算対象_翌月.企業食材CD = TEMP_在庫.企業食材CD"
        xSql = xSql & " AND 在庫単価計算対象_翌月.店舗CD = TEMP_在庫.店舗CD"
        xSql = xSql & " AND 在庫単価計算対象_翌月.部門CD = TEMP_在庫.部門CD"
        xSql = xSql & " AND 在庫単価計算対象_翌月.当月翌月フラグ = 1"
    End If
    
    If vintTankaCalcKubun = P_CON_TANKA_CALC_FIRST_IO Then
        '==*在庫単価計算ワーク を利用する
        xSql = xSql & " LEFT JOIN [TMP_在庫先入先出法単価] AS 在庫先入先出法単価_当月 WITH(NOLOCK)" 
        xSql = xSql & " ON 在庫先入先出法単価_当月.企業CD = TEMP_在庫.企業CD"
        xSql = xSql & " AND 在庫先入先出法単価_当月.企業食材CD = TEMP_在庫.企業食材CD"
        xSql = xSql & " AND 在庫先入先出法単価_当月.店舗CD = TEMP_在庫.店舗CD"
        xSql = xSql & " AND 在庫先入先出法単価_当月.部門CD = TEMP_在庫.部門CD"
        xSql = xSql & " AND 在庫先入先出法単価_当月.当月翌月フラグ = 0"

        xSql = xSql & " LEFT JOIN [TMP_在庫先入先出法単価] AS 在庫先入先出法単価_翌月 WITH(NOLOCK)" 
        xSql = xSql & " ON 在庫先入先出法単価_翌月.企業CD = TEMP_在庫.企業CD"
        xSql = xSql & " AND 在庫先入先出法単価_翌月.企業食材CD = TEMP_在庫.企業食材CD"
        xSql = xSql & " AND 在庫先入先出法単価_翌月.店舗CD = TEMP_在庫.店舗CD"
        xSql = xSql & " AND 在庫先入先出法単価_翌月.部門CD = TEMP_在庫.部門CD"
        xSql = xSql & " AND 在庫先入先出法単価_翌月.当月翌月フラグ = 1"
    End If
    
    
    '==*棚卸情報のJoin【TEMP_棚卸】==
    xSql = xSql & " LEFT JOIN [G_棚卸F] WITH(NOLOCK)"
    xSql = xSql & " ON  [G_棚卸F].[企業CD] = TEMP_在庫.[企業CD]"
    xSql = xSql & " AND [G_棚卸F].[店舗CD] = TEMP_在庫.[店舗CD]"
    xSql = xSql & " AND [G_棚卸F].[部門CD] = TEMP_在庫.[部門CD]"
    xSql = xSql & " AND [G_棚卸F].[企業食材CD] = TEMP_在庫.[企業食材CD]"
    xSql = xSql & " AND [G_棚卸F].[年月日] = ?"
    Call rParameterList.AddVarchar(vstrTanaoroshiDate, 10)

    '==*[G_棚卸F].[棚卸金額]の税抜表示判断を行う時のみJOIN==
    If ShokuzaiQueryJoinFlg Then
        Set xObjArgument = New Argument_TenpoShiyoShokuzai 
        xObjArgument.Select_ShiiresakiItem = True
        xSql = xSql & " LEFT JOIN (" & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument) & ") AS 店舗使用食材"
        Set xObjArgument = Nothing
        xSql = xSql & " ON 店舗使用食材.[企業CD] = [G_棚卸F].[企業CD]"
        xSql = xSql & " AND 店舗使用食材.[店舗CD] = [G_棚卸F].[店舗CD]"
        xSql = xSql & " AND 店舗使用食材.[企業食材CD] = [G_棚卸F].[企業食材CD]"
        xSql = xSql & " AND 店舗使用食材.[開始日] <= [G_棚卸F].[年月日] "
        xSql = xSql & " AND 店舗使用食材.[終了日] > [G_棚卸F].[年月日] "
        xSql = xSql & " LEFT JOIN [M_在庫ｺﾝﾄﾛｰﾙ] WITH (NOLOCK) "
        xSql = xSql & " ON [G_棚卸F].[企業CD] = [M_在庫ｺﾝﾄﾛｰﾙ].[企業CD] "
        xSql = xSql & " LEFT JOIN [M_企業仕入先] WITH (NOLOCK) "
        xSql = xSql & " ON [G_棚卸F].[企業CD] = [M_企業仕入先].[企業CD] "
        xSql = xSql & " AND 店舗使用食材.[仕入先CD] = [M_企業仕入先].[仕入先CD] "
    End If
    
    '==*在庫履歴情報のJoin【TEMP_在庫履歴】[VG_在庫DL_G_在庫履歴F]を参考に実装 ==
    xSql = xSql & " LEFT JOIN ("
    xSql = xSql & "     SELECT "
    xSql = xSql & "         [G_在庫履歴F].[企業CD] "
    xSql = xSql & "         , [G_在庫履歴F].[店舗CD] "
    xSql = xSql & "         , [G_在庫履歴F].[部門CD] "
    xSql = xSql & "         , [G_在庫履歴F].[企業食材CD] "
    xSql = xSql & "         , CASE WHEN [M_在庫ｺﾝﾄﾛｰﾙ].[税込食材単価金額表示区分] = 2 "
    xSql = xSql & "           THEN dbo.fn_在庫ダウンロード_食材在庫税抜金額 "
    xSql = xSql & "            ( [G_在庫履歴F].[当月末棚卸金額] "
    xSql = xSql & "             ,dbo.fn_Get月度終了日([G_在庫履歴F].[年月],[M_企業].[決算日],[M_企業].[月度ﾌﾗｸﾞ]) "
    xSql = xSql & "             ,[VM_店舗使用食材].[新仕入先開始日] "
    xSql = xSql & "             ,[VM_店舗使用食材].[消費税新区分開始日] "
    xSql = xSql & "             ,[VM_店舗使用食材].[新消費税新区分開始日] "
    xSql = xSql & "             ,[VM_店舗使用食材].[消費税区分] "
    xSql = xSql & "             ,[VM_店舗使用食材].[新消費税区分] "
    xSql = xSql & "             ,[VM_店舗使用食材].[消費税新区分] "
    xSql = xSql & "             ,[VM_店舗使用食材].[新消費税新区分] "
    xSql = xSql & "             ,[VM_店舗使用食材].[消費税率区分] "
    xSql = xSql & "             ,[VM_店舗使用食材].[新消費税率区分] "
    xSql = xSql & "             ,[M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] "
    xSql = xSql & "             ,[M_ｺﾝﾄﾛｰﾙ].[旧消費税率] "
    xSql = xSql & "             ,[M_ｺﾝﾄﾛｰﾙ].[新消費税率] "
    xSql = xSql & "             ,[M_ｺﾝﾄﾛｰﾙ].[旧軽減税率] "
    xSql = xSql & "             ,[M_ｺﾝﾄﾛｰﾙ].[新軽減税率] "
    xSql = xSql & "             ) "
    xSql = xSql & "           ELSE [G_在庫履歴F].[当月末棚卸金額] "
    xSql = xSql & "           END AS [当月末棚卸金額] "
    xSql = xSql & " FROM [G_在庫履歴F] WITH(NOLOCK)"
    xSql = xSql & "     LEFT JOIN M_企業 WITH (NOLOCK) "
    xSql = xSql & "         ON M_企業.企業CD = [G_在庫履歴F].[企業CD] "
    xSql = xSql & "     LEFT JOIN [VM_店舗使用食材_単価無し] [VM_店舗使用食材] "
    xSql = xSql & "         ON [VM_店舗使用食材].[企業CD] = [G_在庫履歴F].[企業CD] "
    xSql = xSql & "         AND [VM_店舗使用食材].[企業食材CD] = [G_在庫履歴F].[企業食材CD] "
    xSql = xSql & "         AND [VM_店舗使用食材].[店舗CD] = [G_在庫履歴F].[店舗CD] "
    xSql = xSql & "     LEFT JOIN [M_在庫ｺﾝﾄﾛｰﾙ] WITH (NOLOCK) "
    xSql = xSql & "         ON [M_在庫ｺﾝﾄﾛｰﾙ].[企業CD] = [G_在庫履歴F].[企業CD] "
    xSql = xSql & "     LEFT JOIN [M_企業仕入先] WITH (NOLOCK) "
    xSql = xSql & "         ON [M_企業仕入先].[企業CD] = [G_在庫履歴F].[企業CD] "
    xSql = xSql & "         AND [M_企業仕入先].[仕入先CD] = [VM_店舗使用食材].[仕入先CD] "
    xSql = xSql & "     LEFT JOIN [M_ｺﾝﾄﾛｰﾙ] WITH (NOLOCK) "
    xSql = xSql & "         ON [M_ｺﾝﾄﾛｰﾙ].[ID] = 1 "
    
    xSql = xSql & " WHERE [G_在庫履歴F].[企業CD] =?"
    Call rParameterList.AddNumeric(vlngKigyoCd, 8, 0)
    xSql = xSql & " AND [G_在庫履歴F].[年月] = ?"
    Call rParameterList.AddVarchar(vstrTanaoroshiGatsudo, 7)
    xSql = xSql & " ) AS TEMP_在庫履歴"
    xSql = xSql & " ON  TEMP_在庫.[企業CD] = TEMP_在庫履歴.[企業CD]"
    xSql = xSql & " AND TEMP_在庫.[店舗CD] = TEMP_在庫履歴.[店舗CD]"
    xSql = xSql & " AND TEMP_在庫.[部門CD] = TEMP_在庫履歴.[部門CD]"
    xSql = xSql & " AND TEMP_在庫.[企業食材CD] = TEMP_在庫履歴.[企業食材CD]"


    If vintTankaCalcKubun = P_CON_TANKA_CALC_MASTER Then
    '*単価計算区分が【マスタ単価】の場合

        '共通SQL関数用オブジェクト生成
        Set xObjArgument = New Argument_TenpoShiyoShokuzai

        xObjArgument.Select_BaikaItem = True
        xObjArgument.Select_KigyoItem = True
        xObjArgument.Select_ShiiresakiItem = True
    
        xSql = xSql & " INNER JOIN ( " & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument) & ") AS WK_食材マスタ単価"
        xSql = xSql & " ON  WK_食材マスタ単価.[企業CD] = TEMP_在庫.[企業CD] "
        xSql = xSql & " AND WK_食材マスタ単価.[店舗CD] = TEMP_在庫.[店舗CD]  "
        xSql = xSql & " AND WK_食材マスタ単価.[企業食材CD] = TEMP_在庫.[企業食材CD] "   
        xSql = xSql & " AND WK_食材マスタ単価.[開始日] <= ? "   
        xSql = xSql & " AND WK_食材マスタ単価.[終了日] > ? "   
        
        Call rParameterList.AddVarchar(vstrTanaoroshiDate, 10)
        Call rParameterList.AddVarchar(vstrTanaoroshiDate, 10)      
            
        Set xObjArgument = Nothing

        xSql = xSql & " LEFT JOIN [M_在庫ｺﾝﾄﾛｰﾙ] AS [M_在庫ｺﾝﾄﾛｰﾙ_ﾏｽﾀ単価] WITH (NOLOCK) "
        xSql = xSql & "     ON [TEMP_在庫].[企業CD] = [M_在庫ｺﾝﾄﾛｰﾙ_ﾏｽﾀ単価].[企業CD] "
        xSql = xSql & " LEFT JOIN [M_企業仕入先] AS [M_企業仕入先_ﾏｽﾀ単価] WITH (NOLOCK) "
        xSql = xSql & "     ON [TEMP_在庫].[企業CD] = [M_企業仕入先_ﾏｽﾀ単価].[企業CD] "
        xSql = xSql & "     AND [WK_食材マスタ単価].[仕入先CD] = [M_企業仕入先_ﾏｽﾀ単価].[仕入先CD] "

        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreate_TanaoroshiInfoSubQuery12")
    End If

    xSql = xSql & " LEFT JOIN [M_ｺﾝﾄﾛｰﾙ] WITH (NOLOCK) "
    xSql = xSql & "     ON [M_ｺﾝﾄﾛｰﾙ].[ID] = 1 "
    
    '==*WHERE句==
    xSql = xSql & " WHERE TEMP_在庫.[企業CD] = ?"
    Call rParameterList.AddNumeric(vlngKigyoCd, 8, 0)
    
    Select Case vstrHanseihinKubun
        Case "0"
            xSql = xSql & " AND TEMP_企業食材.半製品区分 = 0"
        Case "1"
            xSql = xSql & " AND WK_食材マスタ単価.半製品区分 = 1"
    End Select
    
    afCreate_TanaoroshiInfoSubQuery = xSql
    
End Function

Function afCreate_OrderBySQL(ByVal vintKey1, ByVal vintKey2, ByVal vintKey3)
'************************************************************************
'*  関数名      : Function afCreate_OrderBySQL() 
'*  機能概要    : SQLのORDER BY句を作成する
'*  引数        : ByVal vintKey1   : 第一キー(IN)
'*              : ByVal vintKey2   : 第二キー(IN)
'*              : ByVal vintKey3   : 第三キー(IN)
'*  戻り値　　  : SQL文
'*  備考        :
'*  更新履歴　  : Rev 15.3.6 新規作成 by 森川
'************************************************************************
    Dim xSql
    
    Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreate_OrderBySQL1")
    
    xSql = ""
    
    If apintFcMode <> G_CON_FC_MODE_SVR Then
        xSql = xSql & " [企業CD]"
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreate_OrderBySQL2")
    Else
        xSql = xSql & " [自企業棚卸日フラグ]"
        xSql = xSql & ",[改ページキー]"
        xSql = xSql & ",[ORDERBY用企業CD]"
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreate_OrderBySQL3")
    End If
    
    Select Case vintKey1
    Case P_CON_HEADER_KEY_TENPO
    '*第一キー【店舗】
        Select Case vintKey2
        Case P_CON_HEADER_KEY_NONE
            xSql = xSql & ",[店舗CD]"
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreate_OrderBySQL5")
        Case P_CON_HEADER_KEY_BUMON
            xSql = xSql & ",[店舗CD]"
            xSql = xSql & ",[部門CD]"
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreate_OrderBySQL7")
        Case P_CON_HEADER_KEY_KAMOKU
            xSql = xSql & ",[店舗CD]"
            xSql = xSql & ",[科目CD]"
            If vintKey3 = P_CON_HEADER_KEY_DAIBUNRUI Then
                xSql = xSql & ",[大分類CD]"
                Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreate_OrderBySQL9")
            End If
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreate_OrderBySQL10")                  
        Case P_CON_HEADER_KEY_DAIBUNRUI
            xSql = xSql & ",[店舗CD]"
            xSql = xSql & ",[大分類CD]"
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreate_OrderBySQL12")
        End Select
    Case P_CON_HEADER_KEY_TENPOBUMON
    '*第一キー【店舗部門】
        Select Case vintKey2
        Case P_CON_HEADER_KEY_NONE
            xSql = xSql & ",[店舗CD]"
            xSql = xSql & ",[部門CD]"
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreate_OrderBySQL14")
        Case P_CON_HEADER_KEY_KAMOKU
            xSql = xSql & ",[店舗CD]"
            xSql = xSql & ",[部門CD]"
            xSql = xSql & ",[科目CD]"
            If vintKey3 = P_CON_HEADER_KEY_DAIBUNRUI Then
                xSql = xSql & ",[大分類CD]"
                Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreate_OrderBySQL16")                   
            End If
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreate_OrderBySQL17")
        Case P_CON_HEADER_KEY_DAIBUNRUI
            xSql = xSql & ",[店舗CD]"
            xSql = xSql & ",[部門CD]"
            xSql = xSql & ",[大分類CD]"
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreate_OrderBySQL19")
        End Select
    Case P_CON_HEADER_KEY_KAMOKU
    '*第一キー【科目】
        Select Case vintKey2
        Case P_CON_HEADER_KEY_NONE
            xSql = xSql & ",[科目CD]"
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreate_OrderBySQL21")
        Case P_CON_HEADER_KEY_TENPO
            xSql = xSql & ",[科目CD]"
            xSql = xSql & ",[店舗CD]"
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreate_OrderBySQL23")
        Case P_CON_HEADER_KEY_TENPOBUMON
            xSql = xSql & ",[科目CD]"
            xSql = xSql & ",[店舗CD]"
            xSql = xSql & ",[部門CD]"
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreate_OrderBySQL25")
        Case P_CON_HEADER_KEY_DAIBUNRUI
            xSql = xSql & ",[科目CD]"
            xSql = xSql & ",[大分類CD]"
            If vintKey3 = P_CON_HEADER_KEY_TENPO Then
                xSql = xSql & ",[店舗CD]"
                Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreate_OrderBySQL27")
            End If
            If vintKey3 = P_CON_HEADER_KEY_TENPOBUMON Then
                xSql = xSql & ",[店舗CD]"
                xSql = xSql & ",[部門CD]"
                Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreate_OrderBySQL29")
            End If
        End Select
    Case P_CON_HEADER_KEY_DAIBUNRUI
    '*第一キー【大分類】
        Select Case vintKey2
        Case P_CON_HEADER_KEY_NONE
            xSql = xSql & ",[大分類CD]"
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreate_OrderBySQL30")
        Case P_CON_HEADER_KEY_TENPO
            xSql = xSql & ",[大分類CD]"
            xSql = xSql & ",[店舗CD]"
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreate_OrderBySQL31")
        Case P_CON_HEADER_KEY_TENPOBUMON
            xSql = xSql & ",[大分類CD]"
            xSql = xSql & ",[店舗CD]"
            xSql = xSql & ",[部門CD]"
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreate_OrderBySQL34")
        End Select
    End Select


    
    afCreate_OrderBySQL = xSql

End Function

Function afGetPrev_PrevTanaDate(ByVal vlngKigyoCd, ByVal vstrPrevTanaoroshiDate, ByRef rstrPrev_PrevTanaoroshidate)
'************************************************************************
'*  関数名      : Function afGetPrev_PrevTanaDate() 
'*  機能概要    : 前々回棚卸日の取得
'*  引数        : ByVal vlngKigyoCd                     : 企業CD(IN)
'*              : ByVal vstrPrevTanaoroshiDate          : 棚卸日(IN)
'*              : ByRef rstrPrev_PrevTanaoroshidate     : 最終在庫締日(IN)
'*  戻り値　　  : 無し
'*  備考        :
'*  更新履歴　  : Rev 14.8.6 新規作成 by 森川
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTbl()
    
    Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afGetPrev_PrevTanaDate")
    
    afGetPrev_PrevTanaDate = False
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT [G_棚卸F].[年月日]"
    xSql = xSql & " FROM [G_棚卸F] WITH(NOLOCK)"
    If Not (apintTenpoIndex = 0 And apintFcMode = G_CON_FC_MODE_NORMAL) Then
        '本部ログインかつ店舗選択無し以外の場合 →店舗を絞り込んで直近の棚卸日を取得する
        xSql = xSql & " INNER JOIN ("
        xSql = xSql &   cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, vlngKigyoCd, apintTenpoIndex, xParameterList)
        xSql = xSql & " ) AS WK_選択店舗"
        xSql = xSql & " ON WK_選択店舗.企業CD = [G_棚卸F].[企業CD]"
        xSql = xSql & " AND WK_選択店舗.店舗CD = [G_棚卸F].[店舗CD]"
    
    End If
    xSql = xSql & " WHERE [G_棚卸F].[企業CD] = ?"
    xSql = xSql & " AND [G_棚卸F].[年月日] < ?"
    Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)
    Call xParameterList.AddVarchar(vstrPrevTanaoroshiDate, 10)
    xSql = xSql & " ORDER BY [G_棚卸F].[年月日] DESC"
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetPrev_PrevTanaDate(WorkCreate_funcion_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
    Case SQL_DATA_NONE
        rstrPrev_PrevTanaoroshidate = ""
        afGetPrev_PrevTanaDate = True
    Case Else
        'SQL_SUCCESS
        rstrPrev_PrevTanaoroshidate = cfTryCstr(xTempTbl(0,0))
        afGetPrev_PrevTanaDate = True
    End Select
    Set xParameterList = Nothing
       
    
    

End Function

Function afFormatDate_YYYYMMDD(ByVal vstrDate)
'************************************************************************
'*  関数名      : Function afFormatDate_YYYYMMDD()
'*  機能概要    : 日付のフォーマットを行う
'*  引数        : ByVal vstrDate : 対象日付(IN)
'*  戻り値      : "YYYY年MM月DD日"の形式での日付
'*  備考        : もしも日付が空白だったら空白を返す
'*  更新履歴    : Rev 14.8.6　新規作成 by森川
'************************************************************************
    Dim xDate
    Dim xTemp
    xDate = cfNullToDefault(vstrDate,"9999/99/99")
    If xDate = "9999/99/99" Then
        afFormatDate_YYYYMMDD = ""
    Else
        xTemp = left(xDate,4) & "年" & mid(xDate,6,2) & "月" & right(xDate,2) & "日("
        xTemp = xTemp & WeekDayName(Weekday(xDate), True) & ")"
        afFormatDate_YYYYMMDD = xTemp
    End If
End Function




%>
