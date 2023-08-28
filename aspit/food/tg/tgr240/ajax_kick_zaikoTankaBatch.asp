<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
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
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
    
    Dim xKigyoData()    '企業データ格納用
    
    Dim xKigyoDataIdx
    
    Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afMake_ZaikoTankaWorkData")

    afMake_ZaikoTankaWorkData = False


    '事前削除処理
    If Not afDeleteWZaikoTankaCalculateTarget() Then
        Exit Function
    End If

    'TODO : 一旦コピー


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
        'If Not afCreateWZaikoTankaCalculateTarget(apTempKigyoCd, apTempKessanDay, apTempGatsudoFlg, apTempShimeYM, apTempTankaCalcKubun, apTempKeihiCheckKubun, apTempTankaCalcKubun_Han) Then
        '    Exit Function
        'End If
        
    Next


    ' TODO : 仮
    rWorkCount = 1

    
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
                                             ByVal vstrShimeYM, ByVal vintTankaCalcKubun, ByVal vintKeihiCheckKubun, vintTankaCalcKubun_Han)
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
'*  戻り値      : True:正常時、False:異常時
'*  備考        : ★ コピー元：afCreateSVGWorkTanaoroshiShukeihyo
'*              : ★ ワークへの登録対象がコピー元と差異がないこと！！
'************************************************************************

'TODO : 一旦コピー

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
    
    Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget1")
    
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
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget2")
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
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget3")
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
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget4")
    Else
        xSql = xSql & ",0 AS 店舗CD"
        xSql = xSql & ",'' AS 店舗名称"
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget5")
    End If
    xSql = xSql & "," & xstrItemKigyoDisp_R & " AS 企業名称R"
    
    If (apblnIsKey_Bumon) Then
        xSql = xSql & ",WK_TBL.[部門CD]"
        xSql = xSql & ",IsNull(WK_TBL.[部門名称],'') AS 部門名称"
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget6")
    Else
        xSql = xSql & ",9999 AS 部門CD"
        xSql = xSql & ",'' AS 部門名称"
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget7")
    End If
    If apdatePrev_PrevTanaoroshidate <> "" Then
        xSql = xSql & ",? AS 前々回棚卸日"
        Call xParameterList.AddVarchar(apdatePrev_PrevTanaoroshidate, 10)
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget8")
    End If
    xSql = xSql & ",? AS 前回棚卸日"
    Call xParameterList.AddVarchar(apdatePrevTanaoroshiDate, 10)
    xSql = xSql & ",? AS 今回棚卸日"
    Call xParameterList.AddVarchar(apdateThisTanaoroshiDate, 10)
    If (apblnIsKey_Daibunrui) Then
        xSql = xSql & ",WK_TBL.[大分類CD]"
        xSql = xSql & ",IsNull(WK_TBL.[大分類名称],'') AS 大分類名称"
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget9")
    Else
        xSql = xSql & ",0 AS 大分類CD"
        xSql = xSql & ",'' AS 大分類名称"
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget10")
    End If
    
    If (apblnIsKey_Kamoku) Then
        xSql = xSql & ",IsNull(WK_TBL.[科目CD],0) AS 科目CD"    
        xSql = xSql & ",IsNull(WK_TBL.[科目名称],'') AS 科目名称"
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget13")
    Else
        xSql = xSql & ",0 AS 科目CD"
        xSql = xSql & ",'' AS 科目名称"
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget14")
    End If
    If apintFcMode = G_CON_FC_MODE_SVR Then
        'SVRの時は企業によって締済かどうかが異なる場合があるため表示しない
        xSql = xSql & ",'' AS 在庫締表示"
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget15")
    Else
    
        If apdateThisTanaoroshiDate <= xLastShimeDate Then
            xSql = xSql & ",'在庫締済' AS 在庫締表示"
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget16")
        Else
            xSql = xSql & ",'在庫締前' AS 在庫締表示"
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget17")
        End If
    End If
    
    Select Case apintHeaderKey_1
    Case P_CON_HEADER_KEY_TENPO
    '*第一キー【店舗】
        '--改ページキー
        xSql = xSql & ", ? + RIGHT('00000000'+ CONVERT(VARCHAR, " & cfIIf(apintFcMode = G_CON_FC_MODE_SVR And Not apblnIsKaiPage, xstrItemKigyoCD_L,"WK_TBL.[企業CD]") & "),8) "
        Call xParameterList.AddVarchar(xTempKeyCD, 16)
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget18")
        If (apblnIsKaiPage) Then
            xSql = xSql & "+ RIGHT('0000' + CONVERT(Varchar,WK_TBL.[店舗CD]), 4)"
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget19")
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
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget20")
        Case P_CON_HEADER_KEY_BUMON
            If apintLogonKubun = P_CON_LOGON_KUBUN_HONBU Then
                '**本部ログイン時
                xSql = xSql & ", '店舗：' + CONVERT(VARCHAR, WK_TBL.[店舗CD]) + ' ' + " & xstrItemTenpoNM & " AS グループヘッダー1"
                xSql = xSql & ", '' AS グループヘッダー2"
                xSql = xSql & ", '  ' + CONVERT(VARCHAR, WK_TBL.[部門CD]) + ' ' + IsNull(WK_TBL.[部門名称],'') AS 明細項目"
                xSql = xSql & ", '店舗' AS グループタイトル1"
                xSql = xSql & ", '' AS グループタイトル2"
                xSql = xSql & ", '部門' AS 明細項目タイトル"
                Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget21")
            Else
                '**店舗ログイン時
                xSql = xSql & ", '' AS グループヘッダー1"
                xSql = xSql & ", '' AS グループヘッダー2"
                xSql = xSql & ", CONVERT(VARCHAR, WK_TBL.[部門CD]) + ' ' + IsNull(WK_TBL.[部門名称],'') AS 明細項目"
                xSql = xSql & ", '' AS グループタイトル1"
                xSql = xSql & ", '' AS グループタイトル2"
                xSql = xSql & ", '部門' AS 明細項目タイトル"
                Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget22")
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
                    Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget23")
                Else
                    xSql = xSql & ",'店舗：' +  CONVERT(VARCHAR, WK_TBL.[店舗CD]) + ' ' + " & xstrItemTenpoNM & " AS グループヘッダー1"
                    xSql = xSql & ", '' AS グループヘッダー2"
                    xSql = xSql & ",'  ' +  CONVERT(VARCHAR, WK_TBL.[科目CD]) + ' ' + IsNull(WK_TBL.[科目名称],'') AS 明細項目"
                    xSql = xSql & ", '店舗' AS グループタイトル1"
                    xSql = xSql & ", '' AS グループタイトル2"
                    xSql = xSql & ", '科目' AS 明細項目タイトル"
                    Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget24")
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
                    Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget25")
                Else
                    xSql = xSql & ", '' AS グループヘッダー1"
                    xSql = xSql & ", '' AS グループヘッダー2"
                    xSql = xSql & ", CONVERT(VARCHAR, WK_TBL.[科目CD]) + ' ' + IsNull(WK_TBL.[科目名称],'') AS 明細項目"
                    xSql = xSql & ", '' AS グループタイトル1"
                    xSql = xSql & ", '' AS グループタイトル2"
                    xSql = xSql & ", '科目' AS 明細項目タイトル"
                    Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget26")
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
                Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget27")
            Else
                '**店舗ログイン時
                xSql = xSql & ", '' AS グループヘッダー1"
                xSql = xSql & ", '' AS グループヘッダー2"
                xSql = xSql & ", CONVERT(VARCHAR, WK_TBL.[大分類CD]) + ' ' + IsNull(WK_TBL.[大分類名称],'') AS 明細項目"
                xSql = xSql & ", '' AS グループタイトル1"
                xSql = xSql & ", '' AS グループタイトル2"
                xSql = xSql & ", '大分類' AS 明細項目タイトル"
                Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget28")
            End If
        End Select
    Case P_CON_HEADER_KEY_TENPOBUMON
    '*第一キー【店舗部門】
        '--改ページキー
        xSql = xSql & ", ? + RIGHT('00000000'+ CONVERT(VARCHAR, " & cfIIf(apintFcMode = G_CON_FC_MODE_SVR And Not apblnIsKaiPage, xstrItemKigyoCD_L,"WK_TBL.[企業CD]") & "),8) "
        Call xParameterList.AddVarchar(xTempKeyCD, 16)
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget29")
        If (apblnIsKaiPage) Then
            xSql = xSql & "+ RIGHT('0000' + CONVERT(Varchar,WK_TBL.[店舗CD]), 4) + RIGHT('0000' + CONVERT(Varchar,WK_TBL.[部門CD]), 4)"
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget30")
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
                Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget31")
            Else
                xSql = xSql & ", '店舗：' + CONVERT(VARCHAR, WK_TBL.[店舗CD]) + ' ' + " & xstrItemTenpoNM & " AS グループヘッダー1"
                xSql = xSql & ", '' AS グループヘッダー2"
                xSql = xSql & ", '  ' + CONVERT(VARCHAR, WK_TBL.[部門CD]) + ' ' + IsNull(WK_TBL.[部門名称],'') AS 明細項目"
                xSql = xSql & ", '店舗' AS グループタイトル1"
                xSql = xSql & ", '' AS グループタイトル2"
                Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget32")
            End If           
            xSql = xSql & ", '部門' AS 明細項目タイトル"
        Case P_CON_HEADER_KEY_KAMOKU
            If apintHeaderKey_3 = P_CON_HEADER_KEY_DAIBUNRUI Then
                If apintLogonKubun = P_CON_LOGON_KUBUN_HONBU Then
                    '**本部ログイン時
                    xSql = xSql & ", '店舗／部門：' + CONVERT(VARCHAR, WK_TBL.[店舗CD]) + ' ' + " & xstrItemTenpoNM & " + ' ' + CONVERT(VARCHAR, WK_TBL.[部門CD]) + ' ' + IsNull(WK_TBL.[部門名称],'') AS グループヘッダー1"
                    Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget33")
                Else
                    '**店舗ログイン時
                    xSql = xSql & ", '部門：' + CONVERT(VARCHAR, WK_TBL.[部門CD]) + ' ' + IsNull(WK_TBL.[部門名称],'') AS グループヘッダー1"
                    Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget34")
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
                    Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget35")
                Else
                    '**店舗ログイン時
                    xSql = xSql & ", '部門：' + CONVERT(VARCHAR, WK_TBL.[部門CD]) + ' ' + IsNull(WK_TBL.[部門名称],'') AS グループヘッダー1"
                    Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget36")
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
                Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget37")
            Else
                '**店舗ログイン時
                xSql = xSql & ", '部門：' + CONVERT(VARCHAR, WK_TBL.[部門CD]) + ' ' + IsNull(WK_TBL.[部門名称],'') AS グループヘッダー1"
                Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget38")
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
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget39")
        If (apblnIsKaiPage) Then
            xSql = xSql & "+ RIGHT('0000' + CONVERT(Varchar,WK_TBL.[科目CD]), 4)"
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget40")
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
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget41")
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
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget42")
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
                Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget43")
            Else
                '**店舗ログイン時
                xSql = xSql & ", '  ' + CONVERT(VARCHAR, WK_TBL.[部門CD]) + ' ' + IsNull(WK_TBL.[部門名称],'') AS 明細項目"
                Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget44")
            End If
            xSql = xSql & ", '科目' AS グループタイトル1"
            xSql = xSql & ", '' AS グループタイトル2"
            If apintLogonKubun = P_CON_LOGON_KUBUN_HONBU Then
                '**本部ログイン時
                xSql = xSql & ", '店舗／部門' AS 明細項目タイトル"
                Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget45")
            Else
                '**店舗ログイン時
                xSql = xSql & ", '部門' AS 明細項目タイトル"
                Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget46")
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
                Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget47")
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
                    Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget48")
                Else
                    '**店舗ログイン時
                    xSql = xSql & ", '  ' + CONVERT(VARCHAR, WK_TBL.[部門CD]) + ' ' + IsNull(WK_TBL.[部門名称],'') AS 明細項目"
                    Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget49")
                End If
                xSql = xSql & ", '科目' AS グループタイトル1"
                xSql = xSql & ", '大分類' AS グループタイトル2"
                If apintLogonKubun = P_CON_LOGON_KUBUN_HONBU Then
                    '**本部ログイン時
                    xSql = xSql & ", '店舗／部門' AS 明細項目タイトル"
                    Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget50")
                Else
                    '**店舗ログイン時
                    xSql = xSql & ", '部門' AS 明細項目タイトル"
                    Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget51")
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
                Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget52")
            End Select
        End Select
    Case P_CON_HEADER_KEY_DAIBUNRUI
    '*第一キー【大分類】
        '--改ページキー
        xSql = xSql & ", ? + RIGHT('00000000'+ CONVERT(VARCHAR, " & cfIIf(apintFcMode = G_CON_FC_MODE_SVR And Not apblnIsKaiPage, xstrItemKigyoCD_L,"WK_TBL.[企業CD]") & "),8) "
        Call xParameterList.AddVarchar(xTempKeyCD, 16)
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget53")
        If (apblnIsKaiPage) Then
            xSql = xSql & "+ RIGHT('0000' + CONVERT(Varchar,WK_TBL.[大分類CD]), 4)"
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget54")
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
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget55")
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
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget56")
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
                Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget57")
            Else
                '**店舗ログイン時
                xSql = xSql & ", '  ' + CONVERT(VARCHAR, WK_TBL.[部門CD]) + ' ' + IsNull(WK_TBL.[部門名称],'') AS 明細項目"
                Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget58")
            End If
            xSql = xSql & ", '大分類' AS グループタイトル1"
            xSql = xSql & ", '' AS グループタイトル2"
            If apintLogonKubun = P_CON_LOGON_KUBUN_HONBU Then
                '**本部ログイン時
                xSql = xSql & ", '店舗／部門' AS 明細項目タイトル"
                Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget59")
            Else
                '**店舗ログイン時
                xSql = xSql & ", '部門' AS 明細項目タイトル"
                Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget60")
            End If
        End Select
    End Select
    
    
    If apintFcMode = G_CON_FC_MODE_SVR Then
        xSql = xSql & ", ? AS [ORDERBY用企業CD]"
        Call xParameterList.AddNumeric(cfIIf(vlngKigyoCd = aplngLogonKigyoCd, 0, vlngKigyoCd), 8, 0)
        xSql = xSql & ", ? AS [自企業棚卸日フラグ]"
        Call xParameterList.AddNumeric(cfIIf(apdateThisTanaoroshiDate = OwnKigyoThisTanaoroshidate, 0, 1), 1, 0)
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget61")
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
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget95")
        if CStr(xstrItemTenpoNM) <> "NULL" then
            xSql = xSql & "," & xstrItemTenpoNM
            Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget96")
        end if
    End If
    if CStr(xstrItemKigyoCD_L) <> "NULL" then
        xSql = xSql & "," & xstrItemKigyoCD_L
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget97")
    end if
    if CStr(xstrItemKigyoNM_L) <> "NULL" then
        xSql = xSql & "," & xstrItemKigyoNM_L
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget98")
    end if
    
    if CStr(xstrItemKigyoDisp_R) <> "NULL" then
        xSql = xSql & "," & xstrItemKigyoDisp_R
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget99")
    end if
    If (apblnIsKey_Daibunrui) Then
        xSql = xSql & ",WK_TBL.[大分類CD]"
        xSql = xSql & ",WK_TBL.[大分類名称]"
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget100")
    End If
    If (apblnIsKey_Bumon) Then
        xSql = xSql & ",WK_TBL.[部門CD]"
        xSql = xSql & ",WK_TBL.[部門名称]"
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget101")
    End If
    
    If (apblnIsKey_Kamoku) Then
        xSql = xSql & ",WK_TBL.[科目CD]"
        xSql = xSql & ",WK_TBL.[科目名称]"
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget102")
    End If
    
    Call csSQLMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget", xSql, xParameterList)
    'INSERT実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afCreateWZaikoTankaCalculateTarget(WorkCreate_funcion_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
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
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget70")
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
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget71")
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
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget75")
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
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget76")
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
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget88")
    End If
    xstrJoinOn = xstrJoinOn & " WHERE [G_振替F].[企業CD] =?"
    Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)
    xstrJoinOn = xstrJoinOn & " AND [G_振替F].[振替日] > ? AND [G_振替F].[振替日] <= ? "
    Call xParameterList.AddVarchar(apdatePrevTanaoroshiDate, 10)
    Call xParameterList.AddVarchar(apdateThisTanaoroshiDate, 10)
    If vintKeihiCheckKubun = 0 Then
        xstrJoinOn = xstrJoinOn & " AND [M_科目].[経費区分] <>" & P_CON_KAMOKU_KEIHIKUBUN_KEIHI
        Call csMonitorLog("WorkCreate_funcion_vbs.asp", "afCreateWZaikoTankaCalculateTarget89")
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