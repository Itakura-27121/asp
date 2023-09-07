<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->          <% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"--> <% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql_shokuzai.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->   <% 'マルチデバイス対応 %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tgf480/const.asp"-->
<!--#INCLUDE FILE="../tgf480/default_dim.asp"-->
<!--#INCLUDE FILE="../tgf480/default_vbs.asp"-->
<!--#INCLUDE FILE="../tgf480/default_vbsfunction.asp"-->
<!--#INCLUDE FILE="../tgf480/kensaku_zaiko_kaiten_vbs.asp"-->
<!--#INCLUDE FILE="../tgf480/kensaku_loss_rate_vbs.asp"-->
<!--#INCLUDE FILE="../tgf480/vbs_vbscript_zaikoshokai.asp"-->
<%
'************************************************************************
'*  ファイル名  : Kensaku_loss_rateLoad_preview.asp
'*  機能概要    : 「ロス率」帳票出力処理のajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.2.19 新規作成 by 安田
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 16.12.26 ロス率マイナス表示対応 by 鈴木
'*              : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
    '検索画面での指定条件
    Dim apintShukeiFlg          '集計ﾌﾗｸﾞ
    Dim apintHyojijun           '表示順 
    Dim apintSortMode           'ソート順 昇順or降順

    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Response.End
    End If

    Call csCollectOperationLog("プレビュー(ロス率)")

    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    apstrLogName                = apRequestDataMap.GetStr("strLogName")
    apintFcMode                 = apRequestDataMap.GetInt("intFcMode", 0)
    apstrSelKigyoName           = apRequestDataMap.GetStr("selKigyoName")
    apintMeisaiGyoKbn           = apRequestDataMap.GetInt("intMeisaiGyoKbn", P_CON_KBN_MEISAI_GYO_TENPOBUMON)
    apintMeisaiValueKbn         = apRequestDataMap.GetInt("intMeisaiValueKbn", 1) + apRequestDataMap.GetInt("chkKetaFlg", 0)
    apstrShokuzaiCodeFrom       = apRequestDataMap.GetStr("strShokuzaiCodeFrom")
    apstrShokuzaiCodeTo         = apRequestDataMap.GetStr("strShokuzaiCodeTo")
    apstrShokuzaiCode           = apRequestDataMap.GetStr("strShokuzaiCode")
    apintShokuzaiCodeMethod     = apRequestDataMap.GetInt("intShokuzaiCodeShiteiMethod", G_CON_SHITEI_METHOD_VALUE)
    apstrShokuzaiName           = apRequestDataMap.GetStr("strShokuzaiName")
    apintTargetDateKbn          = apRequestDataMap.GetInt("rdoDateMode", 1)
    apdateTargetDateFrom        = cfFormatDateYMD(apRequestDataMap.GetStr("hidTargetDateFrom"))
    apdateTargetDateTo          = cfFormatDateYMD(apRequestDataMap.GetStr("hidTargetDateTo"))
    apstrSelShokuzaiBunrui      = apRequestDataMap.GetStrNullToDefault("idDaiChuBunruiSelector","0")
    aplngSelKigyoCd             = apRequestDataMap.GetLng("idKigyoSelector", aplngLogonKigyoCd)
    apstrSelChiku               = apRequestDataMap.GetStrNullToDefault("idChikuSelector","0")
    apstrSelGyotai              = apRequestDataMap.GetStrNullToDefault("idGyotaiSelector","0")
    apstrSelTenpo               = apRequestDataMap.GetStrNullToDefault("idTenpoSelector", "0")
    apstrSelBumon               = apRequestDataMap.GetStrNullToDefault("idBumonSelector", "0")    
    apintLossKbn                = apRequestDataMap.GetInt("rdoLossKubun", 0)
    apintHanseihinKbn           = apRequestDataMap.GetInt("rdoHanSeihinKubun", P_CON_HANSEIHIN_KBN_ALL)
    apintDisplayCount           = apRequestDataMap.GetInt("intDisplayCount", P_CON_MAX_COUNT_DEFAULT)
    apblnIsError                = apRequestDataMap.GetBool("blnIsError")
    apstrWorkCreateDate         = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    apstrExeKickDateTime        = apRequestDataMap.GetStr("strExeKickDateTime")
    apintCurrentPage            = apRequestDataMap.GetInt("intCurrentPage", 1)
    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")
    apintShukeiFlg              = apRequestDataMap.GetInt("intShukeiFlg", 0)
    apintHyojijun               = apRequestDataMap.GetInt("intHyojijun", 0)
    apintSortMode               = apRequestDataMap.GetInt("intSortMode", 0)
    apstrKigyoShokuzaiCd        = apRequestDataMap.GetStr("strKigyoShokuzaiCd")
    apintTenpoCd                = apRequestDataMap.GetInt("intTenpoCd", 0)
    apintBumonCd                = apRequestDataMap.GetInt("intBumonCd", 0)
    apstrShimeNengetsu          = apRequestDataMap.GetStr("hidZaikoShimeNengetsu")
    apintBackFlg                = apRequestDataMap.GetInt("intBackFlg", 0)
    apintLossRateKbn            = apRequestDataMap.GetInt("selLossRateKbn",0)
    If apstrSourceId = "" Or apintBackFlg = 0 Then
        aplngLossRate           = apRequestDataMap.GetLng("lngLossRate",null)
    Else
        aplngLossRate           = null
    End If
    apintLossRateBorderKbn      = apRequestDataMap.GetInt("selLossRateBorderKbn",0)
    apintMinusLossRateFlg       = apRequestDataMap.GetInt("chkMinusLossRateFlg", 1)

    '--------------------------------------------------------
    ' 初期値設定
    '--------------------------------------------------------
    apstrPdfName                = ""
    apstrKitenDay               = apRequestDataMap.GetStr("idSelect_Common_KitenDay")
    apintShoriMode              = P_CON_SHORI_MODE_LOSSRATE
    apintResultCode             = G_CON_RESULT_CODE_SUCCESSFUL
    apstrShimeMatsubi           = FormatDateTime(DateAdd("m", 1, apstrShimeNengetsu) - 1)
    apstrShimeNextNengetsu      = Left(FormatDateTime(DateAdd("m", 1, apstrShimeNengetsu)),7)
    apblnValueMoney             = (apintMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_MONEY Or apintMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_MONEY_ROUND)
    apblnValueAmount            = (apintMeisaiValueKbn =P_CON_KBN_MEISAI_VALUE_AMOUNT Or apintMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_AMOUNT_ROUND)
    'システム日付の取得
    apstrSystemdate = cfSetDatetime()
    
    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Response.End
    End If

    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    Call asMain_Preview()

    '--------------------------------------------------
    ' DB接続解除
    '--------------------------------------------------
    Call cfCloseDatabase


    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Call asCreateJSON_Preview()
    Set apRequestDataMap = Nothing

Sub asMain_Preview()
'************************************************************************
'*  関数名      : Sub asMain_Preview()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.2.19 新規作成 by 安田
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
    Dim xSql
    Dim xTempTbl()
    Dim xTempCnt
    Dim xDispMeisaiKbn_Unit
    Dim xWhichRpt
    Dim xobjSvfAccessor
    Dim xTargetShokuzai   '対象食材
    Dim xTargetTenpoBumon '対象店舗部門
    Dim xTargetDate       '指定期間(ヘッダー)
    Dim xResultCode
    
    '操作監視履歴に開始を記録
    If PG_KANSHI = "ON" Then
        Call cfSrchWriteLog_Param(apstrSystemdate)
    End If
    
    If apstrSourceId = "MEISAI_PREVIEW" Then
    
        '--------------------------------------------------------
        ' ワークテーブル内のデータ事前削除
        '--------------------------------------------------------
        If Not afDeleteWork_MeisaiSearch() Then
            Exit Sub
        End If
        
        '--------------------------------------------------------
        ' 検索結果を全てワークテーブルに登録
        '--------------------------------------------------------
        If Not afInsertWork_MeisaiSearch() Then
            Exit Sub
        End If
                
        If apintShokuzaiCnt = 0 Or apintTenpoBumonCnt = 0 Then
            apintResultCode = G_CON_RESULT_CODE_NO_DATA
            Exit Sub
        End If

        If apstrKigyoShokuzaiCd = "" And apintTenpoCd = 0 Then    
            '--------------------------------------------------------
            ' ワーク件数から集計データかどうかを判断
            '--------------------------------------------------------
            If apintMeisaiGyoKbn = P_CON_KBN_MEISAI_GYO_SHOKUZAI Then
                If apintTenpoBumonCnt = 1 Then
                    apintShukeiFlg = 0
                Else
                    apintShukeiFlg = 1
                End If
            Else
                If apintShokuzaiCnt = 1 Then
                    apintShukeiFlg = 0
                Else
                    apintShukeiFlg = 1
                End If
            End If
        End If
    End If

    
    '--------------------------------------------------------
    ' 明細表示用データを取得
    '--------------------------------------------------------
    Select Case apintMeisaiGyoKbn
    Case P_CON_KBN_MEISAI_GYO_SHOKUZAI
        '対象店舗情報取得処理
        If Not afGetWorkData_TenpoInfo() Then
            Exit Sub
        End If
    Case P_CON_KBN_MEISAI_GYO_TENPOBUMON
        '対象食材情報取得処理
        If Not afGetWorkData_ShokuzaiInfo() Then
            Exit Sub
        End If
    End Select

    '--------------------------------------------------------
    ' 出力帳票判定
    '--------------------------------------------------------
    If apintMeisaiGyoKbn = P_CON_KBN_MEISAI_GYO_SHOKUZAI Then
  '【食材明細】
        If apintShukeiFlg = 1 And apblnValueMoney  Then
        '集計あり・金額表示
            apstrPdfType = P_CON_PDF_LOSS_SHOKUZAI_1
        Else
            apstrPdfType = P_CON_PDF_LOSS_SHOKUZAI_2
        End If
    Else
  '【店舗部門明細】
        If apintShukeiFlg = 0 And apblnValueMoney Then
        '集計なし・金額表示
            apstrPdfType = P_CON_PDF_LOSS_TENPOBUMON_2
        Else
            apstrPdfType = P_CON_PDF_LOSS_TENPOBUMON_1
        End If
    End If

    '--------------------------------------------------------
    ' 帳票用ワーク作成（ロス率）
    '--------------------------------------------------------
    If Not(afInsertPreviewDataList_Shokuzai()) Then
        Exit Sub
    End If
    
    '--------------------------------------------------------
    ' 直接編集項目取得
    '--------------------------------------------------------
    '【指定期間取得】
    xTargetDate =  afFormatShiteiKikan(apintTargetDateKbn, apdateTargetDateFrom, apdateTargetDateTo)
    
    If apintMeisaiGyoKbn = P_CON_KBN_MEISAI_GYO_SHOKUZAI Then
  '【明細行区分:食材明細】
        If apintShukeiFlg = 1 Then
            xTargetTenpoBumon = apstrTargetTenpoName & "（" & apstrTargetBumonName & "）他" & apintTargetTenpoCnt - 1  & "店舗部門"
        Else
            xTargetTenpoBumon = apstrTargetTenpoName & "（" & apstrTargetBumonName & "）"
        End If
    Else
  '【明細行区分:店舗部門明細】
        If apintShukeiFlg = 1 Then
            xTargetShokuzai = apstrTargetShokuzaiName & "他" & apintTargetShokuzaiCnt - 1  & "食材"
        Else
            xTargetShokuzai = apstrTargetShokuzaiName
        End If
    End If

    '--------------------------------------------------------
    ' ワーク抽出ＳＱＬ構築
    ' 【注意】
    '   ワーク抽出SQLはSVFに渡すため、パラメータクエリを使わない。
    '   また、SQLが長すぎるとエラーとなるため"*"を活用すること。
    '--------------------------------------------------------

    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [SVG_在庫照会_ﾛｽ率].単位 単位名称"
    xSql = xSql & " , [SVG_在庫照会_ﾛｽ率].*"
    xSql = xSql & "  FROM [SVG_在庫照会_ﾛｽ率] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = '" & Session.SessionID & "'"
    xSql = xSql & "   AND [作成日時] = '" & apstrSystemdate & "'"
    xSql = xSql & "   AND [サーバー名] = '" & cfGetServerName() & "'"
    Select Case apintHyojijun
    Case P_CON_KBN_SORT_SHOKUZAICD
        If apintMeisaiGyoKbn = P_CON_KBN_MEISAI_GYO_SHOKUZAI Then
            xSql = xSql & " ORDER BY 企業CD, 企業食材CD "
        Else
            xSql = xSql & " ORDER BY 企業CD, 店舗CD "
        End If
    Case P_CON_KBN_SORT_LOSS_COUNT
        If apblnValueMoney Then
            xSql = xSql & " ORDER BY 企業CD, ロス金額 "
        Else
            xSql = xSql & " ORDER BY 企業CD, ロス数 "
        End If
    Case P_CON_KBN_SORT_LOSS_RATE
        If apblnValueMoney Then
            xSql = xSql & " ORDER BY 企業CD, ロス率_金額 "
        Else
            xSql = xSql & " ORDER BY 企業CD, ロス率_数 "
        End If
    Case P_CON_KBN_SORT_SHUKKO_COUNT
        If apblnValueMoney Then
            xSql = xSql & " ORDER BY 企業CD, 出庫金額計 "
        Else
            xSql = xSql & " ORDER BY 企業CD, 出庫数計 "
        End If
    Case P_CON_KBN_SORT_HAIKI_SHUKKO
        If apblnValueMoney Then
            xSql = xSql & " ORDER BY 企業CD, 廃棄出庫金額 "
        Else
            xSql = xSql & " ORDER BY 企業CD, 廃棄出庫数 "
        End If
    Case P_CON_KBN_SORT_TANAOROSHI_SHUKKO
        If apblnValueMoney Then
            xSql = xSql & " ORDER BY 企業CD, 棚卸出庫金額 "
        Else
            xSql = xSql & " ORDER BY 企業CD, 棚卸出庫数 "
        End If
    End Select

    If apintSortMode = 1 Then
        xSql = xSql & " DESC "
    End If

    '--------------------------------------------------------
    ' データ存在チェック
    '--------------------------------------------------------
    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xTempCnt, xTempTbl, "asMain_Preview(Kensaku_loss_rateLoad_preview.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        apintResultCode = G_CON_RESULT_CODE_NO_DATA
        Exit Sub
    Case Else
        'SQL_NG
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Exit Sub
    End Select

    '--------------------------------------------------------
    ' 帳票出力処理実行
    '--------------------------------------------------------
    Set xobjSvfAccessor = New SvfAccessor
    xobjSvfAccessor.pLayoutFileName = apstrPdfType & ".xml"
    xobjSvfAccessor.pSql = xSql
    xobjSvfAccessor.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
    '直接編集項目
    If apintMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_MONEY Then
        xDispMeisaiKbn_Unit ="表示：金額"
    ElseIf apintMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_MONEY_ROUND Then
        xDispMeisaiKbn_Unit = "表示：金額(千円以下を四捨五入)[単位：千円]"
    ElseIf apintMeisaiValueKbn = P_CON_KBN_MEISAI_VALUE_AMOUNT Then
        xDispMeisaiKbn_Unit =  "表示：数量"
    Else
        xDispMeisaiKbn_Unit = "表示：数量(小数点以下四捨五入)"
    End If
    If apintMeisaiGyoKbn = P_CON_KBN_MEISAI_GYO_TENPOBUMON And apblnValueAmount Then
        xDispMeisaiKbn_Unit = xDispMeisaiKbn_Unit & " [単位：" & xTempTbl(0,0) & "]"
    End If
    
    xobjSvfAccessor.AddItemAssign "明細値区分名" , xDispMeisaiKbn_Unit
    
    If apintMeisaiGyoKbn = P_CON_KBN_MEISAI_GYO_SHOKUZAI Then
  '【明細行区分:食材明細】
        xobjSvfAccessor.AddItemAssign "対象店舗部門" , xTargetTenpoBumon
    Else
  '【明細行区分:店舗部門明細】
        xobjSvfAccessor.AddItemAssign "対象食材" , xTargetShokuzai
    End If
    xobjSvfAccessor.AddItemAssign "明細値区分" , apintMeisaiValueKbn
    xobjSvfAccessor.AddItemAssign "指定期間" , xTargetDate

    apstrPdfName = xobjSvfAccessor.Execute()
    xWhichRpt = CInt(Request.QueryString("cboReport"))
    Call csOutputLogDebug("asMain_Preview(Kensaku_loss_rateLoad_preview.asp)", err.Description & ":apstrPdfName=" & apstrPdfName & ",xWhichRpt=" & xWhichRpt, apblnConst_DebugMode)
    Set xobjSvfAccessor = Nothing

    '操作監視履歴(検索終了)
    If PG_KANSHI="ON" Then
        Call cfSrchWriteEndLog_Param(apstrSystemdate)
    End If

    If apstrPdfName = "" Then
        '出力エラー
        apintResultCode = G_CON_RESULT_CODE_REPORT_SERVER_ERROR
        Call csInsErrRepLog(err.Description,err.number)
        Call csInsErrLog(1,err.Description)
    End If

End Sub

Function afInsertPreviewDataList_Shokuzai()
'************************************************************************
'*  関数名      : Function afInsertPreviewDataList_Shokuzai
'*  機能概要    : 帳票表示用ワーク登録(食材明細)
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.19 新規作成 by 安田
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xResultCode
    '帳票設定取得用
    Dim xJoinSql
    Dim xItemKigyoL_CD
    Dim xItemKigyoL_NM
    Dim xItemKigyoR_LB
    Dim xItemKigyoR_CD
    Dim xItemKigyoR_NM
    Dim xItemTenpoNM

    afInsertPreviewDataList_Shokuzai = False

    '----------------------------------------------
    '　帳票表示設定を取得
    '----------------------------------------------
    If Not cfGetBatchParamRptDispConf(Trim(CStr(Session("wk_ComCD"))), Trim(CStr(Session("wk_BrcCD"))), Trim(CStr(Session("wk_ComType"))), "M_店舗", "企業CD", "店舗CD" _
                                      ,xJoinSql, xItemKigyoL_CD, xItemKigyoL_NM, xItemKigyoR_LB, xItemKigyoR_CD, xItemKigyoR_NM, xItemTenpoNM, False) Then
        Exit Function
    End If

    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & " INSERT INTO SVG_在庫照会_ﾛｽ率 "
    xSql = xSql & "    ( "
    xSql = xSql & "      SESSIONID"
    xSql = xSql & "     , 作成日時"
    xSql = xSql & "     , サーバー名"
    xSql = xSql & "     , 企業CD"
    xSql = xSql & "     , 企業CDL"
    xSql = xSql & "     , 企業名称L"
    xSql = xSql & "     , 企業名称R"
    xSql = xSql & "     , 店舗CD"
    xSql = xSql & "     , 店舗名称"
    xSql = xSql & "     , 部門CD"
    xSql = xSql & "     , 部門名称"
    xSql = xSql & "     , 企業食材CD"
    xSql = xSql & "     , 企業食材名称"
    If apblnValueMoney Then
        xSql = xSql & "     , 単価"
    Else
        xSql = xSql & "     , 単位"
    End If
    xSql = xSql & "     , ﾛｽ管理対象区分"

   If apblnValueMoney Then
 '【明細値区分:金額】
        xSql = xSql & " , 売上出庫金額"
        xSql = xSql & " , 生産出庫金額"
        xSql = xSql & " , 廃棄出庫金額"
        xSql = xSql & " , 棚卸出庫金額"
        xSql = xSql & " , 出庫金額計"
        xSql = xSql & " , ﾛｽ金額"
        xSql = xSql & " , ﾛｽ率_金額"
    Else
  '【明細値区分:数量】
        xSql = xSql & " , 売上出庫数"
        xSql = xSql & " , 生産出庫数"
        xSql = xSql & " , 廃棄出庫数"
        xSql = xSql & " , 棚卸出庫数"
        xSql = xSql & " , 出庫数計"
        xSql = xSql & " , ﾛｽ数"
        xSql = xSql & " , ﾛｽ率_数"
    End If
    xSql = xSql & "    , 明細罫線出力ﾌﾗｸﾞ"
    xSql = xSql & "          ) "
    xSql = xSql & " SELECT "
    xSql = xSql & "       ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    xSql = xSql & "     , ? "
    Call xParameterList.AddVarchar(apstrSystemdate, 19)         '作成日時, varchar(19)
    xSql = xSql & "     , ? "
    Call xParameterList.AddVarchar(cfGetServerName(), 20)           'サーバ名, varchar(20)
    xSql = xSql & "     , SUBTABLE.企業CD"
    xSql = xSql & " , " & xItemKigyoL_CD & " 企業CDL"
    xSql = xSql & " , " & xItemKigyoL_NM & " 企業名称L"
    xSql = xSql & " , " & xItemKigyoR_NM & " 企業名称R"
    If apintMeisaiGyoKbn = P_CON_KBN_MEISAI_GYO_SHOKUZAI Then
  '【明細行区分:食材明細】
        xSql = xSql & " , 0 店舗CD"
        xSql = xSql & " , '' 店舗名称"
        xSql = xSql & " , 0 部門CD "
        xSql = xSql & " , '' 部門名称 "
        xSql = xSql & " , 企業食材CD"
        xSql = xSql & " , 企業食材名称"
    Else
  '【食材行区分:店舗部門明細】
        xSql = xSql & " , SUBTABLE.店舗CD"
        xSql = xSql & " , SUBTABLE.店舗名称"
        xSql = xSql & " , 部門CD "
        xSql = xSql & " , 部門名称 "
        xSql = xSql & " , 0 企業食材CD"
        xSql = xSql & " , '' 企業食材名称"
    End If
    If apblnValueMoney Then
    '金額
        xSql = xSql & "     , 単価"
    Else
    '数量
        xSql = xSql & "     , 単位"
    End If
    xSql = xSql & "     , ロス管理対象区分"
    xSql = xSql & "     , 売上出庫計"
    xSql = xSql & "     , 生産出庫計"
    xSql = xSql & "     , 廃棄出庫計"
    xSql = xSql & "     , 棚卸出庫計"
    xSql = xSql & "     , 出庫計"
    xSql = xSql & "     , ロス計"
    xSql = xSql & "     , ROUND(ロス率,1)"
    xSql = xSql & "     , CASE WHEN "
    xSql = xSql & "             ROW_NUMBER() OVER( "
    If apintMeisaiGyoKbn = P_CON_KBN_MEISAI_GYO_SHOKUZAI Then
  '【明細行区分:食材明細】
        Select Case apintHyojijun
        Case P_CON_KBN_SORT_SHOKUZAICD
            xSql = xSql & " ORDER BY SUBTABLE.企業CD, SUBTABLE.企業食材CD "
        Case P_CON_KBN_SORT_LOSS_COUNT
            xSql = xSql & " ORDER BY SUBTABLE.企業CD, SUBTABLE.ロス計 "
        Case P_CON_KBN_SORT_LOSS_RATE
            xSql = xSql & " ORDER BY SUBTABLE.企業CD, ROUND(SUBTABLE.ロス率,1) "
        Case P_CON_KBN_SORT_SHUKKO_COUNT
            xSql = xSql & " ORDER BY SUBTABLE.企業CD, SUBTABLE.出庫計 "
        Case P_CON_KBN_SORT_HAIKI_SHUKKO
            xSql = xSql & " ORDER BY SUBTABLE.企業CD, SUBTABLE.廃棄出庫計 "
        Case P_CON_KBN_SORT_TANAOROSHI_SHUKKO
            xSql = xSql & " ORDER BY SUBTABLE.企業CD, SUBTABLE.棚卸出庫計 "
        End Select

    Else
  '【食材行区分:店舗部門明細】
    Select Case apintHyojijun
        Case P_CON_KBN_SORT_SHOKUZAICD
            xSql = xSql & " ORDER BY SUBTABLE.企業CD, SUBTABLE.店舗CD "
        Case P_CON_KBN_SORT_LOSS_COUNT
            xSql = xSql & " ORDER BY SUBTABLE.企業CD, SUBTABLE.ロス計 "
        Case P_CON_KBN_SORT_LOSS_RATE
            xSql = xSql & " ORDER BY SUBTABLE.企業CD, ROUND(SUBTABLE.ロス率,1) "
        Case P_CON_KBN_SORT_SHUKKO_COUNT
            xSql = xSql & " ORDER BY SUBTABLE.企業CD, SUBTABLE.出庫計 "
        Case P_CON_KBN_SORT_HAIKI_SHUKKO
            xSql = xSql & " ORDER BY SUBTABLE.企業CD, SUBTABLE.廃棄出庫計 "
        Case P_CON_KBN_SORT_TANAOROSHI_SHUKKO
            xSql = xSql & " ORDER BY SUBTABLE.企業CD, SUBTABLE.棚卸出庫計 "
        End Select
    End If
    If apintSortMode = 1 Then
        xSql = xSql & " DESC "
    End If
    xSql = xSql & "  ) % 3 = 0 THEN 1 ELSE 0 END "    '明細罫線出力ﾌﾗｸﾞ
    xSql = xSql & " FROM ( "
    xSql = xSql & afGetSqlLossRate(apintMeisaiGyoKbn, apintMeisaiValueKbn, apintShukeiFlg, cfIIf(apintTenpoCd=0,"",apintTenpoCd), cfIIf(apintTenpoCd=0,"",apintBumonCd), apstrKigyoShokuzaiCd, "", apintSortMode, 0, Session.SessionId, apstrWorkCreateDate, cfGetServerName(), xParameterList)
    xSql = xSql & " )  AS SUBTABLE "
    
    If apintMeisaiGyoKbn = P_CON_KBN_MEISAI_GYO_SHOKUZAI Then
  '【明細行区分:食材明細】
        xSql = xSql & " INNER JOIN M_店舗 "
        xSql = xSql & "        ON M_店舗.企業CD = SUBTABLE.企業CD "
        xSql = xSql & "       AND M_店舗.店舗CD = ? "
        Call xParameterList.AddNumeric(apstrTargetTenpoCD, 4, 0)         '店舗CD, numeric(4,0)
        xSql = xSql & xJoinSql
    Else
    '明細行区分:店舗部門明細の場合
        xSql = xSql & " INNER JOIN M_店舗 "
        xSql = xSql & "        ON M_店舗.企業CD = SUBTABLE.企業CD "
        xSql = xSql & "       AND M_店舗.店舗CD = SUBTABLE.店舗CD "'店舗CD
        xSql = xSql & xJoinSql
    End If

    'INSERT実行

    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afInsertPreviewDataList_Shokuzai(Kensaku_loss_rateLoad_preview.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function    
    End If

    Set xParameterList = Nothing
    afInsertPreviewDataList_Shokuzai = True

End Function


Sub asCreateJSON_Preview()
'************************************************************************
'*  関数名      : Sub asCreateJSON_Preview()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.2.19  新規作成 by 安田
'************************************************************************
    Dim xMessage
    Select Case apintResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        'メッセージなし
        xMessage = ""
    Case G_CON_RESULT_CODE_NO_DATA
        '"検索データはありませんでした。"
        xMessage = MSG_INF007
    Case G_CON_RESULT_CODE_REPORT_SERVER_ERROR
        '"エラー: ReportServer() の実行に失敗しました。 レポートを作成できません。<br>詳細は、サーバーのアプリケーションイベントログを確認してください。"
        xMessage = MSG_ERR055
    Case P_CON_RESULT_CODE_NOT_OUTPUT
        '"単位の異なる食材の数量合計となるため表示できません。"
        xMessage = P_CON_RESULT_MSG_NOT_OUTPUT
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        '"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
        xMessage = MSG_ERR001
    Case Else
        '"サーバーエラー"
        xMessage = MSG_ERR057
    End Select

    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "intResultCode"    : <% cwStr(apintResultCode) %>
,"strMessage"       : "<% Response.Write xMessage %>"
,"strPdfType"       : "<% cwStr(apstrPdfType) %>"
,"strPdfName"       : "<% cwStr(apstrPdfName) %>"
}
<%
End Sub
%>
