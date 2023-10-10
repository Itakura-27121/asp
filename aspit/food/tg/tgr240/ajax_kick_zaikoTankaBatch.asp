<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/maintenance_vbs.asp"-->

<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tgr240/const.asp"-->
<!--#INCLUDE FILE="../tgr240/meisai_vbs.asp"-->
<!--#INCLUDE FILE="../tgr240/WorkCreate_funcion_vbs.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_sql_shokuzai.asp"-->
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

    Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "START")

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
    agstrLogName                = apRequestDataMap.GetStr("strLogName")
    apstrLogName                = apRequestDataMap.GetStr("strLogName")
    apintFcMode                 = apRequestDataMap.GetInt("idSelect_Common_Mode",G_CON_FC_MODE_NORMAL)
    apstrKitenDay               = apRequestDataMap.GetStr("idSelect_Common_KitenDay")
    aplngSelKigyo               = apRequestDataMap.GetLng("idKigyoSelector", 0)
    apintTenpoIndex             = apRequestDataMap.GetInt("idTenpoSelector", 0)
    apintHeaderKey_1            = apRequestDataMap.GetInt("intHeaderKey1", P_CON_HEADER_KEY_TENPO)
    apintHeaderKey_2            = apRequestDataMap.GetInt("intHeaderKey2", P_CON_HEADER_KEY_NONE)
    apintHeaderKey_3            = apRequestDataMap.GetInt("intHeaderKey3", P_CON_HEADER_KEY_NONE)
    apintKikanShiteiKubun       = apRequestDataMap.GetInt("intKikanShiteiKubun", P_CON_KIKANSHITEI_KUBUN_GATSUDO)
    apstrTaishoMonth            = Left(apRequestDataMap.GetStr("idTaishoGatsudo"),7)
    apdatePrevTanaoroshiDate    = apRequestDataMap.GetStr("datePrevTanaoroshiDate")
    apdateThisTanaoroshiDate    = apRequestDataMap.GetStr("dateThisTanaoroshiDate")
    apintNotInputDisplay        = apRequestDataMap.GetInt("intNotInputDisplay", P_CON_NOTINPUT_IGNORE)
    apintOutputFormat           = apRequestDataMap.GetInt("intOutputFormat", P_CON_OUTPUT_FORMAT_YOKO)
    apblnIsKaiPage              = apRequestDataMap.GetBool("blnIsKaiPage")
    apstrWorkCreateDate         = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    apstrExeKickDateTime        = apRequestDataMap.GetStrNullToDefault("strExeKickDateTime", cfSetDatetimeMilliSec())
    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")
    aplngMeisaiSelKigyo         = apRequestDataMap.GetLng("hidMeisaiSelKigyo", P_CON_MEISAI_NO_SELECT)
    apstrSelKeyCD               = apRequestDataMap.GetStrNullToDefault("hidMeisaiSelHeaderKey", CStr(P_CON_MEISAI_NO_SELECT))
    
    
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
    
    Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "END" & vbCrLf)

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
    xblnIsKick         = apRequestDataMap.GetBool("blnIsKick")


    If xblnIsKick Then
        'バッチ実行

         '操作監視履歴(開始)
        If PG_KANSHI = "ON" Then
            Call cfSrchWriteLog_Param(Left(apstrExeKickDateTime, 19))
        End If

        '--------------------------------------------------------
        ' W_在庫単価計算対象 登録
        '--------------------------------------------------------
        If Not afMake_ZaikoTankaWorkData(xCount) Then
            Exit Sub
        End If
        
        Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "W_在庫単価計算対象 登録件数 -> " & xCount)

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


Function afMake_ZaikoTankaWorkData(ByRef rWorkCount)
'************************************************************************
'*  関数名      : Function afMake_ZaikoTankaWorkData
'*  機能概要    : 検索結果を[W_在庫単価計算対象]に登録
'*  引数        : ByRef rWorkCount [W_在庫単価計算対象]登録件数(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : ★ コピー元：afMake_WorkData
'*              : ★ 以下の点以外、コピー元とロジックが変わらないこと！！
'*              :    ・ワーク登録先   ：[W_在庫単価計算対象]
'*              :    ・ワーク登録対象 ：M_在庫ｺﾝﾄﾛｰﾙ.単価計算区分 が 月別総平均単価 or 先入先出法 の企業
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
    
    Dim xKigyoData()    '企業データ格納用
    
    Dim xKigyoDataIdx
    
    Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afMake_ZaikoTankaWorkData")

    afMake_ZaikoTankaWorkData = False


    '[W_在庫単価計算対象] 事前削除
    If Not afDeleteWZaikoTankaCalculateTarget() Then
        Exit Function
    End If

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
        
        ' ★コピー元差分★ 単価計算区分＝月別総平均単価 or 先入先出法 の企業が対象
        If apTempTankaCalcKubun = P_CON_TANKA_CALC_ALL_AVERAGE OR apTempTankaCalcKubun = P_CON_TANKA_CALC_FIRST_IO Then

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
            If Not afCreateWZaikoTankaCalculateTarget(apTempKigyoCd, apTempKessanDay, apTempGatsudoFlg, apTempShimeYM, apTempTankaCalcKubun, apTempKeihiCheckKubun, apTempTankaCalcKubun_Han, rWorkCount) Then
                Exit Function
            End If

        End If

    Next

    
    afMake_ZaikoTankaWorkData = True
    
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


Function afCreateWZaikoTankaCalculateTarget(ByVal vlngKigyoCd, ByVal vintKessanDay, ByVal vintGatsudoFlg, _
                                            ByVal vstrShimeYM, ByVal vintTankaCalcKubun, ByVal vintKeihiCheckKubun, vintTankaCalcKubun_Han, _
                                            ByRef rWorkCount)
'************************************************************************
'*  関数名      : Function afCreateWZaikoTankaCalculateTarget
'*  機能概要    : [W_在庫単価計算対象]作成
'*  引数        : ByVal vlngKigyoCd            : 企業CD(IN)
'*              : ByVal vintKessanDay          : 決算日(IN)
'*              : ByVal vintGatsudoFlg         : 月度フラグ(IN)
'*              : ByVal vstrShimeYM            : 締年月(IN)
'*              : ByVal vintTankaCalcKubun     : 単価計算区分(IN)
'*              : ByVal vintKeihiCheckKubun    : 経費科目在庫計上区分(IN)
'*              : ByVal vintTankaCalcKubun_Han : 単価計算区分_半製品(IN)
'*              : ByRef rWorkCount             : [W_在庫単価計算対象] 登録件数(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : ★ コピー元：afCreateSVGWorkTanaoroshiShukeihyo
'*              : ★ ワークへの登録対象がコピー元と差異がないこと！！
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xTemp
    Dim xTempKeyCD              '改ページキー（SVRﾛｸﾞｲﾝ時の改ページ制御用）
    Dim xFromSql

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
    
    ' ★コピー元差分★ afCreate_TanaoroshiInfoSubQuery() 参照
    Dim xstrZaikoShimeNextYM    '在庫締年月の翌月（在庫Fの年月）

    
    afCreateWZaikoTankaCalculateTarget = False
    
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
    
    ' ★コピー元差分★ afCreate_TanaoroshiInfoSubQuery() 参照
    '在庫締年月の翌月（在庫Fの年月）
    xstrZaikoShimeNextYM = Left(cfFormatDateYMD(DateAdd("m", 1, vstrShimeYM & "/01")), 7)
    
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

    ' ★コピー元差分★ 当月翌月フラグ用のテーブルを作成
    xFromSql = ""
    If xPrevTanaGatsudo = xstrZaikoShimeNextYM Or xThisTanaGatsudo = xstrZaikoShimeNextYM Then
        '当月を参照する場合
        xFromSql = xFromSql & " SELECT 0 AS [フラグ] "
    End If
    If xPrevTanaGatsudo > xstrZaikoShimeNextYM Or xThisTanaGatsudo > xstrZaikoShimeNextYM Then
        '翌月を参照する場合
        If xFromSql <> "" Then
            xFromSql = xFromSql & " UNION "
        End If
        xFromSql = xFromSql & " SELECT 1 AS [フラグ] "
    End If
    If xFromSql = "" Then
        '前回棚卸日・今回棚卸日どちらも締済を参照する場合、ワーク登録不要
        Set xParameterList = Nothing
        Set xObjArgument = Nothing
        afCreateWZaikoTankaCalculateTarget = True
        Exit Function
    End If
    
    
    Set xParameterList = New ParameterList
    
    'タイムアウト時間を変更
    xParameterList.CommandTimeout = P_CON_SQL_TIMEOUT

    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [W_在庫単価計算対象] ("
    xSql = xSql & " [作成日時]"
    xSql = xSql & ",[AspitID]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[部門CD]"
    xSql = xSql & ",[企業食材CD]"
    xSql = xSql & ",[当月翌月フラグ]"
    xSql = xSql & ",[計算対象区分]"
    xSql = xSql & ")"
    ' ★コピー元差分★ W_在庫単価計算対象 に必要な項目のみ
    xSql = xSql & " SELECT"
    xSql = xSql & " ? AS 作成日時"
    Call xParameterList.AddVarchar(apstrExeKickDateTime, 26)    '作成日時, varchar(26)
    xSql = xSql & ",? AS AspitID"
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)      'AspitID, varchar(60)
    xSql = xSql & ",G_在庫F.[企業CD]"
    xSql = xSql & ",G_在庫F.[店舗CD]"
    xSql = xSql & ",G_在庫F.[部門CD]"
    xSql = xSql & ",G_在庫F.[企業食材CD]"
    xSql = xSql & ",当月翌月.[フラグ] AS 当月翌月フラグ"
    If ( vintTankaCalcKubun = P_CON_TANKA_CALC_ALL_AVERAGE ) Then
        xSql = xSql & ",1 AS [計算対象区分]"
    Else
        xSql = xSql & ",2 AS [計算対象区分]"
    End If
    
    ' ★コピー元差分★ 当月翌月フラグ用のテーブルを作成
    xSql = xSql & " FROM ("
    xSql = xSql & xFromSql
    xSql = xSql & " ) AS 当月翌月 "
    
    ' ★コピー元差分★ 在庫計算する企業食材をG_在庫Fより取得
    xSql = xSql & " CROSS JOIN [G_在庫F] WITH(NOLOCK)"

    ' ★コピー元差分★ WK_TBLはG_在庫Fに結合
    xSql = xSql & " INNER JOIN ("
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
    ' ★コピー元差分★ WK_TBLはG_在庫Fに結合
    xSql = xSql & " ON G_在庫F.企業CD = WK_TBL.企業CD"
    xSql = xSql & " AND G_在庫F.店舗CD = WK_TBL.店舗CD"
    xSql = xSql & " AND G_在庫F.部門CD = WK_TBL.部門CD"
    
    ' ★コピー元差分★ 帳票表示設定情報は不要
    '==*帳票表示設定情報のJoin==
    'xSql = xSql & xstrJoinSql

    
    '***GROUP BY******************************************************************
    ' ★コピー元差分★ W_在庫単価計算対象 に必要な項目のみ
    xSql = xSql & " GROUP BY"
    xSql = xSql & " G_在庫F.[企業CD]"
    xSql = xSql & ",G_在庫F.[店舗CD]"
    xSql = xSql & ",G_在庫F.[部門CD]"
    xSql = xSql & ",G_在庫F.[企業食材CD]"
    xSql = xSql & ",当月翌月.[フラグ]"
    
    Call csSQLMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afCreateWZaikoTankaCalculateTarget", xSql, xParameterList)

    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afCreateWZaikoTankaCalculateTarget(ajax_kick_zaikoTankaBatch.asp)")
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
        Set xObjArgument = Nothing
        Exit Function
    End Select

    ' ★コピー元差分★ 今回棚卸金額～廃棄出庫金額 の更新処理は不要
    

    Set xParameterList = Nothing
    Set xObjArgument = Nothing
    
    afCreateWZaikoTankaCalculateTarget = True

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