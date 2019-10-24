<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************************
%>
<!--#INCLUDE FILE="../tarc10/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************************
'*  ファイル名  : kensakuLoad_meisai.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    
    '明細表示用データのインデックス(時間帯別・時間別・客層別)
    Const IDX_MEISAI_MEISHOU    = 0
    Const IDX_KUMISUU           = 1
    Const IDX_KUMISUU_KOUSEIHI  = 2
    Const IDX_KYAKUSUU          = 3
    Const IDX_KYAKUSUU_KOUSEIHI = 4
    Const IDX_KYAKU_TANKA       = 5
    Const IDX_KINGAKU           = 6
    Const IDX_KINGAKU_KOUSEIHI  = 7
    Const IDX_TENPO_CD          = 8
    Const IDX_TENPO_MEISHOU     = 9
	Const IDX_TITLE             = 10
    Const IDX_KEY_KOUMOKU       = 11
    Const IDX_KIGYO_MEISHOU     = 12
    Const IDX_TAISHOUBI         = 13
    Const IDX_TENKOU            = 14

    '明細表示用データのインデックス(カテゴリ別)
    Const IDX_JIKAN_0_KOUMOKU       = 1
    Const IDX_JIKAN_0_KOUSEIHI      = 2
    Const IDX_JIKAN_1_KOUMOKU       = 3
    Const IDX_JIKAN_1_KOUSEIHI      = 4
    Const IDX_JIKAN_2_KOUMOKU       = 5
    Const IDX_JIKAN_2_KOUSEIHI      = 6
    Const IDX_JIKAN_3_KOUMOKU       = 7
    Const IDX_JIKAN_3_KOUSEIHI      = 8
    Const IDX_JIKAN_4_KOUMOKU       = 9
    Const IDX_JIKAN_4_KOUSEIHI      = 10
    Const IDX_JIKAN_5_KOUMOKU       = 11
    Const IDX_JIKAN_5_KOUSEIHI      = 12
    Const IDX_JIKAN_6_KOUMOKU       = 13
    Const IDX_JIKAN_6_KOUSEIHI      = 14
    Const IDX_JIKAN_7_KOUMOKU       = 15
    Const IDX_JIKAN_7_KOUSEIHI      = 16
    Const IDX_JIKAN_8_KOUMOKU       = 17
    Const IDX_JIKAN_8_KOUSEIHI      = 18
    Const IDX_JIKAN_9_KOUMOKU       = 19
    Const IDX_JIKAN_9_KOUSEIHI      = 20
    Const IDX_JIKAN_10_KOUMOKU      = 21
    Const IDX_JIKAN_10_KOUSEIHI     = 22
    Const IDX_JIKAN_11_KOUMOKU      = 23
    Const IDX_JIKAN_11_KOUSEIHI     = 24
    Const IDX_JIKAN_12_KOUMOKU      = 25
    Const IDX_JIKAN_12_KOUSEIHI     = 26
    Const IDX_JIKAN_13_KOUMOKU      = 27
    Const IDX_JIKAN_13_KOUSEIHI     = 28
    Const IDX_JIKAN_14_KOUMOKU      = 29
    Const IDX_JIKAN_14_KOUSEIHI     = 30
    Const IDX_JIKAN_15_KOUMOKU      = 31
    Const IDX_JIKAN_15_KOUSEIHI     = 32
    Const IDX_JIKAN_16_KOUMOKU      = 33
    Const IDX_JIKAN_16_KOUSEIHI     = 34
    Const IDX_JIKAN_17_KOUMOKU      = 35
    Const IDX_JIKAN_17_KOUSEIHI     = 36
    Const IDX_JIKAN_18_KOUMOKU      = 37
    Const IDX_JIKAN_18_KOUSEIHI     = 38
    Const IDX_JIKAN_19_KOUMOKU      = 39
    Const IDX_JIKAN_19_KOUSEIHI     = 40
    Const IDX_JIKAN_20_KOUMOKU      = 41
    Const IDX_JIKAN_20_KOUSEIHI     = 42
    Const IDX_JIKAN_21_KOUMOKU      = 43
    Const IDX_JIKAN_21_KOUSEIHI     = 44
    Const IDX_JIKAN_22_KOUMOKU      = 45
    Const IDX_JIKAN_22_KOUSEIHI     = 46
    Const IDX_JIKAN_23_KOUMOKU      = 47
    Const IDX_JIKAN_23_KOUSEIHI     = 48
    Const IDX_TENPO_CD_KOUMOKU      = 49
    Const IDX_KOUMOKU_CD            = 50
    Const IDX_TITLE_KOUMOKU         = 51
    Const IDX_TAISHOUBI_KOUMOKU     = 52
    Const IDX_TENKOU_KOUMOKU        = 53
    Const IDX_KIGYO_MEISHOU_KOUMOKU = 54
    Const IDX_KAISHI_JIKAN          = 55
    Const IDX_JIKAN_24_KOUMOKU      = 56
    Const IDX_JIKAN_24_KOUSEIHI     = 57
        
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Err.Raise 9999, , "Session Timeout"
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    agstrLogName                = apRequestDataMap.GetStr("strLogName")
    aplngDisplayCount           = apRequestDataMap.GetLng("lngDisplayCount", P_CON_MAX_COUNT_DEFAULT)
    apstrWorkCreateDate         = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    aplngCurrentPage            = apRequestDataMap.GetLng("lngCurrentPage", 1)
    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")
    aplngResultCode             = G_CON_RESULT_CODE_SUCCESSFUL
    aplngFcMode                 = apRequestDataMap.GetLng("idSelect_Common_Mode", G_CON_FC_MODE_NORMAL)
    aplngShiteiTani             = apRequestDataMap.GetLng("rdoDateJyoken", P_CON_DAY)
    aplngShiteiHani             = apRequestDataMap.GetLng("rdoDateKikan", P_CON_HANI)    
    apstrYearF                  = apRequestDataMap.GetStr("idFromYear")
    apstrMonthF                 = apRequestDataMap.GetStr("idFromMonth")
    apstrDayF                   = apRequestDataMap.GetStr("idFromDay")
    apstrYearT                  = apRequestDataMap.GetStr("idToYear")
    apstrMonthT                 = apRequestDataMap.GetStr("idToMonth")
    apstrDayT                   = apRequestDataMap.GetStr("idToDay")  
    aplngShuturyokuPattern      = apRequestDataMap.GetLng("rdoShuturyokuPattern", P_CON_JIKANTAI_BETU)
    aplngShuturyokuJun          = apRequestDataMap.GetLng("rdoShuturyokuJun", P_CON_CODE_JUN)
    aplngShuturyokuKbn          = apRequestDataMap.GetLng("rdoShuturyokuKbn", P_CON_CHIKU)
    aplngShuturyokuNaiyou       = apRequestDataMap.GetLng("rdoShuturyokuNaiyou", P_CON_MEISAI)
    aplngShuturyokuTaniKyakusuu = apRequestDataMap.GetLng("rdoKyakusuuShuturyokuTani", P_CON_KYAKUSUU_TANI_1)
    aplngShuturyokuTaniKingaku  = apRequestDataMap.GetLng("rdoKingakuShuturyokuTani", P_CON_KINGAKU_TANI_1000)
    apstrSelFromHour            = apRequestDataMap.GetStr("selFromH")
    apstrSelFromMin             = apRequestDataMap.GetStr("selFromM")
    apstrSelToHour              = apRequestDataMap.GetStr("selToH")
    apstrSelToMin               = apRequestDataMap.GetStr("selToM")    
    aplngSelKyakusou            = apRequestDataMap.GetStr("idKyakusouSelector")
    aplngSelKoumoku             = apRequestDataMap.GetLng("idKoumokuSelector", P_CON_KOUMOKU_EVERY)
    aplngKigyoSelector          = apRequestDataMap.GetLng("idKigyoSelector",P_CON_KIGYO_EVERY)
    apstrChikuSelectorCsv       = apRequestDataMap.GetStr("idChikuSelector")
    apstrGyotaiSelectorCsv      = apRequestDataMap.GetStr("idGyotaiSelector")
    apstrTenpoSelectorCsv       = apRequestDataMap.GetStr("idTenpoSelector")
    aplngSelMeisaiCnt           = apRequestDataMap.GetLng("idMeisaiSelector", 0)
    aplngCheckMst               = apRequestDataMap.GetLng("lngMstSouiAri", P_CON_SOUI_NASHI)
    aplngKessanMonth            = apRequestDataMap.GetStr("lngKessanMonth")
    aplngKessanDay              = apRequestDataMap.GetStr("lngKessanDay")
    aplngNendoFlg               = apRequestDataMap.GetLng("lngNendoFlg",0)
    aplngGatsudoFlg             = apRequestDataMap.GetLng("lngGatsudoFlg",0)
    apblnSanshoChkFlg           = apRequestDataMap.GetStr("idSanshoChkFlg")

    '--------------------------------------------------
    ' メイン処理をする前の準備
    '--------------------------------------------------
    Call asPrepareAjaxMain()

    If apstrSourceId = "" Then
        Call csCollectOperationLog("検索実行")
    End If    
    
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
        aplngResultCode = G_CON_RESULT_CODE_NG
    End If
        
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        Call asCreateHtml_MeisaiSearch()
    ElseIf aplngSelTenpoCD = P_CON_DUMMY_SOUGOUKEI And aplngCheckMst = P_CON_URIAGE_MST Then
        Call asCreateHtml_ResultMessage(P_CON_RESULT_CODE_URIAGEKIHON_MST_SOUI_ARI)
    ElseIf aplngSelTenpoCD = P_CON_DUMMY_SOUGOUKEI And aplngCheckMst = P_CON_JIKANTAI_MST Then
        Call asCreateHtml_ResultMessage(P_CON_RESULT_CODE_JIKANTAI_MST_SOUI_ARI)
    ElseIf aplngResultCode = P_CON_RESULT_CODE_URIAGEKIHON_MASTER_NONE Then
        Call asCreateHtml_ResultMessage(P_CON_RESULT_CODE_URIAGEKIHON_MASTER_NONE)
    Else
        Call asCreateHtml_MeisaiSearch_Error()
    End If
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
      
    If Not afCommonAjaxMain() Then
        Exit Sub
    End If

	'----------------------------------------------
	' 明細のセレクトボックス作成
	'----------------------------------------------
    If apstrSourceId = "" Then
        If (aplngShuturyokuKbn = P_CON_CHIKU Or aplngShuturyokuKbn = P_CON_GYOTAI) And aplngShuturyokuNaiyou = P_CON_GOUKEI Then
            '明細の地区・業態セレクトボックス
            If Not afGetJouiData() Then
                Exit Sub
            End If
        Else
            '明細の店舗セレクトボックス
            If Not afGetTenpoData() Then
                Exit Sub
            End If
        End If
    End If
    
	'----------------------------------------------
	' 企業情報をUPDATE(明細用)
	'----------------------------------------------
    If Not afUpdateWork_Kigyo_Meisai() Then
        Exit Sub
    End If
        
    '--------------------------------------------------------
    ' 明細表示用データを取得
    '--------------------------------------------------------
    If Not afGetWorkDataListCount() Then
        Exit Sub
    End If
    If aplngShuturyokuPattern = P_CON_KOUMOKU_BETU Then
        'カテゴリ別
        If Not afGetWorkDataList_Koumokubetu() Then
            Exit Sub
        End If
        '16時間レイアウトか24時間レイアウトを判断
        If Not afGetUriageMstKaishiShuuryou() Then
            Exit Sub
        End If
    Else
        '時間帯別・時間別・客層別
        If Not afGetWorkDataList() Then
            Exit Sub
        End If
    End If
    If apstrSourceId = "" And aplngDataCount = 0 Then
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
    End If
    
End Sub

Function afGetWorkDataListCount()
'************************************************************************************
'*  関数名      : Function afGetWorkDataListCount
'*  機能概要    : 明細表示用データの件数を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xlngRecordFrom              '検索行番号開始
    Dim xlngRecordTo                '検索行番号開始
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetWorkDataListCount = False
    
    xlngRecordFrom = aplngDisplayCount * (aplngCurrentPage - 1) + 1
    xlngRecordTo   = aplngDisplayCount * aplngCurrentPage
    
    Set xParameterList = New ParameterList
    'SQL文(件数取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " COUNT(*) AS 件数"
    If aplngShuturyokuPattern = P_CON_KOUMOKU_BETU Then
        xSql = xSql & " FROM [SVA_時間別客層売上_項目別] WITH(NOLOCK)"
    Else
        xSql = xSql & " FROM [SVA_時間別客層売上] WITH(NOLOCK)"
    End If
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetWorkDataListCount(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        aplngDataCount = CLng(xDBResult.FirstData)
        afGetWorkDataListCount = True
    Case Else
        'SQL_NG & SQL_DATA_NONE
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing

End Function

Function afGetWorkDataList()
'************************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得(時間帯別・時間別・客層別)
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetWorkDataList = False
    
    Set xParameterList = New ParameterList
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & " 出力パターン_明細名称"'0
    xSql = xSql & ",組数"'1
    xSql = xSql & ",組数構成比"'2
    xSql = xSql & ",客数"'3
    xSql = xSql & ",客数構成比"'4
    xSql = xSql & ",客単価"'5
    xSql = xSql & ",金額"'6
    xSql = xSql & ",金額構成比"'7
    xSql = xSql & ",店舗CD"'8
    xSql = xSql & ",店舗名称"'9
    xSql = xSql & ",タイトル"'10
    xSql = xSql & ",出力パターン_キー項目"'11
    xSql = xSql & ",企業名称L"'12
    xSql = xSql & ",対象日"'13
    xSql = xSql & ",天候"'14
    xSql = xSql & " FROM SVA_時間別客層売上 WITH(NOLOCK)"
    xSql = xSql & " WHERE SESSIONID = ?"
    xSql = xSql & " AND 作成日時 = ?"
    xSql = xSql & " AND サーバー名 = ?"    
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
    If Len(aplngSelTenpoCD) <> 5 Then
        xSql = xSql & " AND 企業CD = ?"
        Call xParameterList.AddNumeric(aplngSelKigyoCD, 8, 0)       '企業CD, numeric(8, 0)
    End If
    If (aplngShuturyokuKbn = P_CON_CHIKU Or aplngShuturyokuKbn = P_CON_GYOTAI) And aplngShuturyokuNaiyou = P_CON_GOUKEI Then
        xSql = xSql & " AND 上位CD = ?"
        Call xParameterList.AddNumeric(aplngSelJouiCD, 4, 0)        '上位CD, numeric(4, 0)
    Else
        xSql = xSql & " AND 店舗CD = ?"
        Call xParameterList.AddNumeric(aplngSelTenpoCD, 5, 0)       '店舗CD, numeric(5, 0)
    End If
    xSql = xSql & " ORDER BY"
    Select Case aplngShuturyokuPattern
    Case P_CON_JIKANTAI_BETU
        xSql = xSql & " LEFT(出力パターン_キー項目, 2)"'時間帯出力順
        xSql = xSql & ",CASE WHEN LEN(出力パターン_キー項目) = 11 THEN 0 ELSE 1 END"'合計行は一番上
        Select Case aplngShuturyokuJun
        Case P_CON_KUMISUU_JUN
            xSql = xSql & ",組数 DESC"
        Case P_CON_KYAKUSUU_JUN
            xSql = xSql & ",客数 DESC"
        Case P_CON_KINGAKU_JUN
            xSql = xSql & ",金額 DESC"
        End Select
        xSql = xSql & ",RIGHT(出力パターン_キー項目, 8)"'客層CD順
    Case P_CON_JIKAN_BETU
        xSql = xSql & " CASE WHEN LEN(出力パターン_キー項目) = 9 THEN 0 ELSE 1 END"'合計行は一番上
        Select Case aplngShuturyokuJun
        Case P_CON_KUMISUU_JUN
            xSql = xSql & ",組数 DESC"
        Case P_CON_KYAKUSUU_JUN
            xSql = xSql & ",客数 DESC"
        Case P_CON_KINGAKU_JUN
            xSql = xSql & ",金額 DESC"
        End Select
        xSql = xSql & ",出力パターン_キー項目"'客層CD順
    Case P_CON_KYAKUSOU_BETU
        xSql = xSql & " LEFT(出力パターン_キー項目, 8)"'客層CD順
        xSql = xSql & ",CASE WHEN LEN(出力パターン_キー項目) = 11 THEN 0 ELSE 1 END"'合計行は一番上
        Select Case aplngShuturyokuJun
        Case P_CON_KUMISUU_JUN
            xSql = xSql & ",組数 DESC"
        Case P_CON_KYAKUSUU_JUN
            xSql = xSql & ",客数 DESC"
        Case P_CON_KINGAKU_JUN
            xSql = xSql & ",金額 DESC"
        End Select
        xSql = xSql & ",RIGHT(出力パターン_キー項目, 4)"'時間順
    End Select

    Set apMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_meisai.asp)")
    Select Case apMeisaiDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If apMeisaiDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetWorkDataList = True
    
End Function

Function afGetWorkDataList_Koumokubetu()
'************************************************************************************
'*  関数名      : Function afGetWorkDataList_Koumokubetu
'*  機能概要    : 明細表示用データを取得(カテゴリ別)
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx
    
    afGetWorkDataList_Koumokubetu = False
        
    Set xParameterList = New ParameterList
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & " CONVERT(VARCHAR,SVA_時間別客層売上_項目別.客層CD)+'：'+SVA_時間別客層売上_項目別.客層名称 AS 明細名称"'0
    For xIdx = 0 To 23
        xSql = xSql & ",時間_" & xIdx & "_項目"
        xSql = xSql & ",時間_" & xIdx & "_構成比"
    Next
    xSql = xSql & ",店舗CD"'49
    xSql = xSql & ",項目CD"'50
    xSql = xSql & ",タイトル"'51
    xSql = xSql & ",対象日"'52
    xSql = xSql & ",天候"'53
    xSql = xSql & ",企業名称L"'54
    xSql = xSql & ",開始時間"'55
    xSql = xSql & ",時間_24_項目"'56
    xSql = xSql & ",時間_24_構成比"'57
    xSql = xSql & " FROM SVA_時間別客層売上_項目別 WITH(NOLOCK)"
    xSql = xSql & " WHERE SESSIONID = ?"
    xSql = xSql & " AND 作成日時 = ?"
    xSql = xSql & " AND サーバー名 = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバー名, varchar(20)
    If Len(aplngSelTenpoCD) <> 5 Then
        xSql = xSql & " AND 企業CD = ?"
        Call xParameterList.AddNumeric(aplngSelKigyoCD, 8, 0)           '企業CD, numeric(8, 0)
    End If
    If (aplngShuturyokuKbn = P_CON_CHIKU Or aplngShuturyokuKbn = P_CON_GYOTAI) And aplngShuturyokuNaiyou = P_CON_GOUKEI Then
        xSql = xSql & " AND 上位CD = ?"
        Call xParameterList.AddNumeric(aplngSelJouiCD, 4, 0)        '上位CD, numeric(4, 0)
    Else
        xSql = xSql & " AND 店舗CD = ?"
        Call xParameterList.AddNumeric(aplngSelTenpoCD, 5, 0)       '店舗CD, numeric(5, 0)
    End If 
    xSql = xSql & " ORDER BY"
    xSql = xSql & " LEFT(CONVERT(VARCHAR, 項目CD), 1)"'項目CD順
    xSql = xSql & ",CASE WHEN RIGHT(CONVERT(VARCHAR, 項目CD), 1) = '9' THEN 0 ELSE 1 END"'合計行は一番上
    xSql = xSql & ",客層CD"'客層CD順
    
    Set apMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "afGetWorkDataList_Koumokubetu(kensakuLoad_meisai.asp)")
    Select Case apMeisaiDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If apMeisaiDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetWorkDataList_Koumokubetu = True
    
End Function

Sub asCreateHtml_MeisaiSearch()
'************************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    If apstrSourceId = "" Then
        '検索ボタン押下時

    Dim xColTitle
	xColTitle = "企業名(R)"
	If aplngFcMode = G_CON_FC_MODE_SER Then
		xColTitle = "企業名(E)"
	End If

    Dim xColTitle2
    If aplngShuturyokuKbn = P_CON_CHIKU And aplngShuturyokuNaiyou = P_CON_GOUKEI Then
        xColTitle2 = "地区名"
    ElseIf aplngShuturyokuKbn = P_CON_GYOTAI And aplngShuturyokuNaiyou = P_CON_GOUKEI Then
        xColTitle2 = "業態名"
    Else
        xColTitle2 = "店舗名"
    End If

    Dim xShuturyokuPattern  '出力パターン
    Select Case aplngShuturyokuPattern
    Case P_CON_JIKANTAI_BETU
        xShuturyokuPattern = "時間帯別"
    Case P_CON_JIKAN_BETU
        xShuturyokuPattern = "時間別"
    Case P_CON_KYAKUSOU_BETU
        xShuturyokuPattern = "客層別"
    Case P_CON_KOUMOKU_BETU
        Select Case aplngSelKoumoku
        Case P_CON_KOUMOKU_EVERY
            xShuturyokuPattern = "カテゴリ別"
        Case P_CON_KOUMOKU_KUMISUU
            xShuturyokuPattern = "カテゴリ別(組数)"
        Case P_CON_KOUMOKU_KYAKUSUU
            xShuturyokuPattern = "カテゴリ別(客数)"
        Case P_CON_KOUMOKU_KINGAKU
            xShuturyokuPattern = "カテゴリ別(金額)"
        End Select
    End Select

    Dim xShuturyokujun  '出力順
    Select Case aplngShuturyokuJun
    Case P_CON_CODE_JUN
        xShuturyokujun = "コード順"
        If aplngShuturyokuPattern = P_CON_KYAKUSOU_BETU Then
            xShuturyokujun = "時間順"
        End If
    Case P_CON_KUMISUU_JUN
        xShuturyokujun = "組数順"
    Case P_CON_KYAKUSUU_JUN
        xShuturyokujun = "客数順"
    Case P_CON_KINGAKU_JUN
        xShuturyokujun = "金額順"
    End Select

    Dim xlblTaishoubi
    Select Case aplngShiteiTani
    Case P_CON_YEAR
        xlblTaishoubi = "対象年"
    Case P_CON_MONTH
        xlblTaishoubi = "対象月"
    Case P_CON_DAY
        xlblTaishoubi = "対象日"
    End Select

    Dim xTaishoubi  '対象日
    If aplngShuturyokuPattern = P_CON_KOUMOKU_BETU Then
        xTaishoubi = apMeisaiDBResult.RecordTbl(IDX_TAISHOUBI_KOUMOKU, 0)
    Else
        xTaishoubi = apMeisaiDBResult.RecordTbl(IDX_TAISHOUBI, 0)
    End If
%>
<div class="clearfix">
<!-- 前へ / 次へボタン-->
	<table style="margin-top:10px;">
        <tr>
            <td style="width:90px;">
	            <img src="<%cwStr(G_CON_IMG_BTN_SUB_PREV_DATA)%>" class="img_button img_left nodisp" id="btnPrevData" alt="前のデータ" title="前のデータ"
	             onclick="asOnclick_PageMoveBtn(this.id);" />
            </td>
            <td style="width:90px;">
	            <img src="<%cwStr(G_CON_IMG_BTN_SUB_NEXT_DATA)%>" class="img_button img_right nodisp" id="btnNextData" alt="次のデータ" title="次のデータ"
	             onclick="asOnclick_PageMoveBtn(this.id);" />
            </td>
        </tr>
	</table>
    <div class="divKensakuJyoken left" style="width:900px;margin-top:10px;">
        <table>
        <tr>
            <td style="width:70px;"><%cwStr(xlblTaishoubi)%></td>
            <td>：</td>
            <td style="width:480px;"><span id="lblMeisaiTaishoubi"><%cwStr(xTaishoubi)%></span>
                <%If aplngShiteiTani = P_CON_DAY And aplngShiteiHani = P_CON_TANJITU Then%>
                    <span id="lblMeisaiTenkou"></span>
                <%End If%>
            </td>
            <td style="width:100px;">出力パターン</td>
            <td>：</td>
            <td style="width:320px;"><%cwStr(xShuturyokuPattern)%></td>
        </tr>
        <tr>
        <%If aplngFcMode = G_CON_FC_MODE_SEE Or aplngFcMode = G_CON_FC_MODE_SER Then%>
            <td><%cwStr(xColTitle)%></td>
            <td>：</td>
            <td><span id="lblMeisaiKigyoName"></span></td>
        <%Else%>
            <td>
                <%If Not apblnIsTenpo Then%>
                    <%cwStr(xColTitle2)%>
                <%End If%>
            </td>
            <td>
                <%If Not apblnIsTenpo Then%>
                ：
                <%End If%>
            </td>
            <td>
                <%If Not apblnIsTenpo Then%>
                <select style="width:300px;" id="SelMeisai">
<%
                Select Case xColTitle2
                Case "地区名","業態名"
                    Call csMakeTblList3(apSelJouiDataDBResult.RecordTbl, apSelJouiDataDBResult.RecordCnt, 0, 1, 0, NULL, NULL)
                        aplngSelMeisaiCnt = apSelJouiDataDBResult.RecordCnt
                Case "店舗名"
                    Call csMakeTblList3(apSelTenpoDataDBResult.RecordTbl, apSelTenpoDataDBResult.RecordCnt, 0, 1, 0, NULL, NULL)
                        aplngSelMeisaiCnt = apSelTenpoDataDBResult.RecordCnt
                End Select
%>               
                </select>
                <%End If%>
            </td>
        <%End If%>
            <td>出力順</td>
            <td>：</td>
            <td><%cwStr(xShuturyokujun)%></td>
        </tr>        
        <%If aplngFcMode = G_CON_FC_MODE_SEE Or aplngFcMode = G_CON_FC_MODE_SER Then%>
        <tr>
            <td><%cwStr(xColTitle2)%></td>
            <td>：</td>
            <td>
                <select style="width:300px;" id="SelMeisai">
<%
                Select Case xColTitle2
                Case "地区名","業態名"
                    Call csMakeTblList3(apSelJouiDataDBResult.RecordTbl, apSelJouiDataDBResult.RecordCnt, 0, 1, 0, NULL, NULL)
                        aplngSelMeisaiCnt = apSelJouiDataDBResult.RecordCnt
                Case "店舗名"
                    Call csMakeTblList3(apSelTenpoDataDBResult.RecordTbl, apSelTenpoDataDBResult.RecordCnt, 0, 1, 0, NULL, NULL)
                        aplngSelMeisaiCnt = apSelTenpoDataDBResult.RecordCnt
                End Select
%>               
                </select>
            </td>
            <td colspan="3"></td>
        </tr>
        <%End If%>
        </table>
    </div>
</div>
<div id="divResult_MeisaiSearch">
<% Call asCreateHtml_MeisaiSearch_Result() %>
</div>
<%
    Else
        'ページ遷移時
        Call asCreateHtml_MeisaiSearch_Result()
    End If
End Sub

Sub asCreateHtml_MeisaiSearch_Result()
'************************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Result()
'*  機能概要    : 検索処理結果HTMLを出力する(検索条件部以外)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xMaxPage            '総ページ数
    Dim xVisibleBtnPrev     '前ページボタン表示スタイル
    Dim xVisibleBtnNext     '次ページボタン表示スタイル
    Dim xIdx
    
    ' 総ページ数
    xMaxPage = (aplngDataCount + aplngDisplayCount - 1) \ aplngDisplayCount
    xVisibleBtnPrev = "hidden"
    xVisibleBtnNext = "hidden"
    If aplngCurrentPage > 1 Then
        xVisibleBtnPrev = "visible"
    End If
    If apMeisaiDBResult.RecordCnt > 0 And aplngCurrentPage < xMaxPage Then
        xVisibleBtnNext = "visible"
    End If

    Dim xKeyKoumoku     '出力パターン_キー項目
    Dim xCount
    Dim xVisibilityPdfButtonSelect  'PDF出力ボタンのvisibility値
    'PDF出力ボタン表示制御
    xVisibilityPdfButtonSelect = "hidden"
    If aplngSelMeisaiCnt >= 1 Then
        xVisibilityPdfButtonSelect = "visible"    
    End If

    Dim xTableName          'テーブル名
    Dim xWidth
    Select Case aplngShuturyokuPattern
    Case P_CON_JIKANTAI_BETU,P_CON_JIKAN_BETU
        xTableName = "時間別売上"
        xWidth     = "940px"
    Case P_CON_KYAKUSOU_BETU
        xTableName = "客層別売上"
        xWidth     = "940px"
    Case P_CON_KOUMOKU_BETU
        xTableName = "売上日報"
        xWidth     = "1500px"
    End Select
%>
<!-- PDF出力ﾎﾞﾀﾝ表示 -->
<table style="margin-top:10px;">
    <%If apblnIsTenpo Then%>
    <tr>
		<!-- データ出力 -->
		<td style="width:100px;">
			<img src="<%cwStr(G_CON_IMG_BTN_DATA_PDF)%>" class="img_button" id="btnOutPDFAll" alt="データPDF出力" title="データPDF出力"
			onclick="asReDisplay_MeisaiSearch(this);" />
		</td>
    </tr>
    <%Else%>
	<tr>
        <%If aplngSelMeisaiCnt <> 1 Then%>
		<!-- 全データ出力 -->
		<td style="width:100px;">
			<img src="<%cwStr(G_CON_IMG_BTN_ALLDATA_PDF)%>" class="img_button" id="btnOutPDFAll" alt="全データPDF出力" title="全データPDF出力"
			onclick="asReDisplay_MeisaiSearch(this);"/>
		</td>
        <%End If%>
		<!-- 選択データ出力 -->
		<td style="width:100px;">
			<img src="<%cwStr(G_CON_IMG_BTN_SELECTDATA_PDF)%>" class="img_button" id="btnOutPDFSelect" alt="選択データPDF出力" title="選択データPDF出力"
			onclick="asReDisplay_MeisaiSearch(this);" style="visibility:<%cwStr(xVisibilityPdfButtonSelect)%>;"/>
		</td>
	</tr>
    <%End If%>
</table>
<table style="width:<%cwStr(xWidth)%>;margin-top:10px;">
    <tr>
        <td class="cell_left">※構成比は「<%cwStr(xTableName)%>」に対する実績の比率です。「<%cwStr(xTableName)%>」のデータがないときは0となります。</td>
    </tr>
</table>
<%
If apMeisaiDBResult.RecordCnt > 0 Then
    Select Case aplngShuturyokuPattern
    '時間帯別
    Case P_CON_JIKANTAI_BETU            
        If apstrSelJikantai = P_CON_JIKANTAI_EVERY Then
%>
        <table style="margin-top:10px;">
	        <tr>
<%
            xKeyKoumoku = "-1"
            xCount = 0
            For xIdx = 0 To apMeisaiDBResult.RecordCnt - 1
                If xKeyKoumoku <> Left(apMeisaiDBResult.RecordTbl(IDX_KEY_KOUMOKU, xIdx),2) Then
                    xCount = xCount + 1
	                Call asCreateHtml_MeisaiSearch_Link(xIdx,xCount)
                End If
                xKeyKoumoku = Left(apMeisaiDBResult.RecordTbl(IDX_KEY_KOUMOKU, xIdx),2)
            Next
%>
	        </tr>
        </table>
<%
        End If
        xKeyKoumoku = "-1"
        For xIdx = 0 To apMeisaiDBResult.RecordCnt - 1
            If xKeyKoumoku = Left(apMeisaiDBResult.RecordTbl(IDX_KEY_KOUMOKU, xIdx),2) Then
                Call asCreateHtml_MeisaiSearch_TableField(xIdx)
            Else
                Call asCreateHtml_MeisaiSearch_TableHeader(xIdx)
                Call asCreateHtml_MeisaiSearch_TableField(xIdx)
            End If
            xKeyKoumoku = Left(apMeisaiDBResult.RecordTbl(IDX_KEY_KOUMOKU, xIdx),2)
        Next
    '時間別
    Case P_CON_JIKAN_BETU
        Call asCreateHtml_MeisaiSearch_TableHeader(0)
            For xIdx = 0 To apMeisaiDBResult.RecordCnt - 1
                Call asCreateHtml_MeisaiSearch_TableField(xIdx)
            Next
    '客層別
    Case P_CON_KYAKUSOU_BETU            
        If aplngSelKyakusou = P_CON_KYAKUSOU_EVERY Then
%>
        <table style="margin-top:10px;">
	        <tr>
<%
            xKeyKoumoku = "-1"
            xCount = 0
            For xIdx = 0 To apMeisaiDBResult.RecordCnt - 1
                If xKeyKoumoku <> Left(apMeisaiDBResult.RecordTbl(IDX_KEY_KOUMOKU, xIdx),8) Then
                    xCount = xCount + 1
	                Call asCreateHtml_MeisaiSearch_Link(xIdx,xCount)    
                End If
                xKeyKoumoku = Left(apMeisaiDBResult.RecordTbl(IDX_KEY_KOUMOKU, xIdx),8)
            Next
%>
	        </tr>
        </table>
<%
        End If
        xKeyKoumoku = "-1"
        For xIdx = 0 To apMeisaiDBResult.RecordCnt - 1
            If xKeyKoumoku = Left(apMeisaiDBResult.RecordTbl(IDX_KEY_KOUMOKU, xIdx),8) Then
                Call asCreateHtml_MeisaiSearch_TableField(xIdx)
            Else
                Call asCreateHtml_MeisaiSearch_TableHeader(xIdx)
                Call asCreateHtml_MeisaiSearch_TableField(xIdx)
            End If
            xKeyKoumoku = Left(apMeisaiDBResult.RecordTbl(IDX_KEY_KOUMOKU, xIdx),8)
        Next
    'カテゴリ別
    Case P_CON_KOUMOKU_BETU           
        If aplngSelKoumoku = P_CON_KOUMOKU_EVERY Then
%>
        <table style="margin-top:10px;">
	        <tr>
<%
            xKeyKoumoku = "-1"
            xCount = 0
            For xIdx = 0 To apMeisaiDBResult.RecordCnt - 1
                If xKeyKoumoku <> Left(apMeisaiDBResult.RecordTbl(IDX_KOUMOKU_CD, xIdx),1) Then
                    xCount = xCount + 1
	                Call asCreateHtml_MeisaiSearch_Link(xIdx,xCount)    
                End If
                xKeyKoumoku = Left(apMeisaiDBResult.RecordTbl(IDX_KOUMOKU_CD, xIdx),1)
            Next
%>
	        </tr>
        </table>
<%
        End If
        xKeyKoumoku = "-1"
        For xIdx = 0 To apMeisaiDBResult.RecordCnt - 1
            If xKeyKoumoku = Left(apMeisaiDBResult.RecordTbl(IDX_KOUMOKU_CD, xIdx),1) Then
                Call asCreateHtml_MeisaiSearch_TableField_Koumokubetu(xIdx)
            Else
                Call asCreateHtml_MeisaiSearch_TableHeader_Koumokubetu(xIdx)
                Call asCreateHtml_MeisaiSearch_TableField_Koumokubetu(xIdx)
            End If
            xKeyKoumoku = Left(apMeisaiDBResult.RecordTbl(IDX_KOUMOKU_CD, xIdx),1)
        Next
    End Select
End If
%>
<input type="hidden" id="hidMeisaiSearchResult"       value="0" />
<input type="hidden" id="strWorkCreateDate"           value="<% cwStr(apstrWorkCreateDate) %>" />
<input type="hidden" id="hidCurrentPage"              value="<% cwStr(aplngCurrentPage) %>" />
<input type="hidden" id="hidMaxPage"                  value="<% cwStr(xMaxPage) %>" />
<input type="hidden" id="strSourceId"                 value="<% cwStr(apstrSourceId) %>" />
<input type="hidden" id="hidShuturyokuPattern"        value="<% cwStr(aplngShuturyokuPattern) %>" />
<input type="hidden" id="hidShururyokuJun"            value="<% cwStr(aplngShuturyokuJun) %>" />
<input type="hidden" id="hidShuturyokuKbn"            value="<% cwStr(aplngShuturyokuKbn) %>" />
<input type="hidden" id="hidShuturyokuNaiyou"         value="<% cwStr(aplngShuturyokuNaiyou) %>" />
<input type="hidden" id="hidShuturyokuTaniKyakusuu"   value="<% cwStr(aplngShuturyokuTaniKyakusuu) %>" />
<input type="hidden" id="hidlngShuturyokuTaniKingaku" value="<% cwStr(aplngShuturyokuTaniKingaku) %>" />
<input type="hidden" id="hidstrSelJikantai"           value="<% cwStr(apstrSelJikantai) %>" />
<input type="hidden" id="hidlngSelKyakusou"           value="<% cwStr(aplngSelKyakusou) %>" />
<input type="hidden" id="hidlngSelKoumoku"            value="<% cwStr(aplngSelKoumoku) %>" />
<input type="hidden" id="hidMeisaiListCnt"            value="<% cwStr(aplngSelMeisaiCnt) %>" />
<input type="hidden" id="hidlngMstSouiAri"            value="<% cwStr(aplngCheckMst) %>" />
<input type="hidden" id="hidlngKessanMonth"           value="<% cwStr(aplngKessanMonth) %>" />
<input type="hidden" id="hidlngKessanDay"             value="<% cwStr(aplngKessanDay) %>" />
<input type="hidden" id="hidlngNendoFlg"              value="<% cwStr(aplngNendoFlg) %>" />
<input type="hidden" id="hidlngGatsudoFlg"            value="<% cwStr(aplngGatsudoFlg) %>" />
<input type="hidden" id="hidlngShiteiTani"            value="<% cwStr(aplngShiteiTani) %>" />
<input type="hidden" id="hidlngFcMode"                value="<% cwStr(aplngFcMode) %>" />
<input type="hidden" id="hidblnSanshoChkFlg"          value="<% cwStr(apblnSanshoChkFlg) %>" />
<%If aplngShuturyokuPattern = P_CON_KOUMOKU_BETU Then%>
    <input type="hidden" id="hidMeisaiKigyoName"      value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_KIGYO_MEISHOU_KOUMOKU, 0)) %>" />
    <input type="hidden" id="hidMeisaiTenkou"         value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_TENKOU_KOUMOKU, 0)) %>" />
    <input type="hidden" id="hidMeisaiTenpoCD"        value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_TENPO_CD_KOUMOKU, 0)) %>" />
    <input type="hidden" id="hidMeisaiTaishoubi"      value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_TAISHOUBI_KOUMOKU, 0)) %>" />
<%Else%>
    <input type="hidden" id="hidMeisaiKigyoName"      value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_KIGYO_MEISHOU, 0)) %>" />
    <input type="hidden" id="hidMeisaiTenkou"         value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_TENKOU, 0)) %>" />
    <input type="hidden" id="hidMeisaiTenpoCD"        value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_TENPO_CD, 0)) %>" />
    <input type="hidden" id="hidMeisaiTaishoubi"      value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_TAISHOUBI, 0)) %>" />
<%End If%>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_TableHeader(ByVal vIdx)
'************************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する(時間帯別・時間別・客層別)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xLabel  '項目のラベル    
    xLabel = "客　　　　層"    
    If aplngShuturyokuPattern = P_CON_KYAKUSOU_BETU Then
        xLabel = "時　　　　間"
    End If

	Dim xDispPageLink   'リンクの表示設定
	xDispPageLink = "display:none;"

    Dim xShuturyokuPattern  '出力パターン
    Select Case aplngShuturyokuPattern
    Case P_CON_JIKANTAI_BETU
        xShuturyokuPattern = "時間帯"
        '「全ての時間帯」→リンク表示
        If apstrSelJikantai = P_CON_JIKANTAI_EVERY Then
            xDispPageLink = "display:block;"
        End If
    Case P_CON_JIKAN_BETU
        xShuturyokuPattern = "時間帯"
    Case P_CON_KYAKUSOU_BETU
        xShuturyokuPattern = "客層"
        '「全ての客層」→リンク表示
        If aplngSelKyakusou = P_CON_KYAKUSOU_EVERY Then
            xDispPageLink = "display:block;"
        End If
    Case P_CON_KOUMOKU_BETU
        xShuturyokuPattern = "項目"
        '「全ての項目」→リンク表示
        If aplngSelKoumoku = P_CON_KOUMOKU_EVERY Then
            xDispPageLink = "display:block;"
        End If
    End Select

    '※タブレットのとき「▲ページ先頭へ戻る」は非表示
    If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
        xDispPageLink = "display:none;"
    End If
%>
<table style="width:940px;margin-top:10px;">
	<tr>
        <td class="cell_noborder">
			<span id="idLinkForBlockTop<%cwStr(vIdx)%>"></span>
            <%'※タブレットのときリンクのスクロールがうまくいかないため、ラベルで対応%>
            <%If cfEqDeviceType(G_CON_DEVICE_TABLET) Then %>
                <a name="lblLink_<%cwStr(vIdx)%>">&nbsp;</a>
            <%End If %>
        </td>
	</tr>
    <tr>
	    <td style="width:150px;">■<%cwStr(xShuturyokuPattern)%></td>
	    <td style="width:650px;" colspan="9">：&nbsp;&nbsp;<%cwStr(apMeisaiDBResult.RecordTbl(IDX_TITLE, vIdx))%></td>
        <td class="cell_right"><a href="#" style="<%cwStr(xDispPageLink)%>">▲ページ先頭へ戻る</a></td>
    </tr>
</table>
<table style="width:940px;table-layout: fixed;" class="tbl_radius tbl_shadow tbl_border">
<tr>
	<td class="cell_header cell_center" style="width:255px;"><%cwStr(xLabel)%></td>
	<td class="cell_header cell_center" style="width:80px;">組　　数</td>
	<td class="cell_header cell_center" style="width:80px;">組数構成比</td>
	<td class="cell_header cell_center" style="width:80px;">客　　数</td>
	<td class="cell_header cell_center" style="width:80px;">客数構成比</td>
	<td class="cell_header cell_center" style="width:80px;">客単価</td>
	<td class="cell_header cell_center" style="width:80px;">金　　額</td>
	<td class="cell_header cell_center" style="width:80px;">金額構成比</td>
</tr>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx)
'************************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する(時間帯別・時間別・客層別)
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xBGColor    '明細背景色
	'背景色設定
	xBGColor = "cell_field_even"
	If vIdx mod 2 = 0 Then
		'偶数行は背景色を変更
		xBGColor = "cell_field_odd"
	End If

    Dim xLabel  '合計のラベル
    xLabel = "時 間 帯 合 計"
    If aplngShuturyokuPattern = P_CON_KYAKUSOU_BETU Then
        xLabel = "客　層　合　計"
    End If

If Len(apMeisaiDBResult.RecordTbl(IDX_KEY_KOUMOKU, vIdx)) = 11 Or Len(apMeisaiDBResult.RecordTbl(IDX_KEY_KOUMOKU, vIdx)) = 9 Then
%>
<!-- 合計表示部 -->
<tr>
    <td class="cell_header cell_center"><%cwStr(xLabel)%></td>
    <td class="cell_field  cell_right" ><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_KUMISUU, vIdx),0,-1,0,-1))%></td>
    <td class="cell_field  cell_right" ><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_KUMISUU_KOUSEIHI, vIdx),1,-1,0,0))%>%</td>
    <td class="cell_field  cell_right" ><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_KYAKUSUU, vIdx),0,-1,0,-1))%></td>
    <td class="cell_field  cell_right" ><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_KYAKUSUU_KOUSEIHI, vIdx),1,-1,0,0))%>%</td>    
    <td class="cell_field  cell_right" ><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_KYAKU_TANKA, vIdx),0,-1,0,-1))%></td>
    <td class="cell_field  cell_right" ><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_KINGAKU, vIdx),0,-1,0,-1))%></td>
    <td class="cell_field  cell_right" ><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_KINGAKU_KOUSEIHI, vIdx),1,-1,0,0))%>%</td>	    
</tr>
<%Else%>
<tr>
	<td class="cell_field cell_left  <%cwStr(xBGColor)%>"><%cwStr(apMeisaiDBResult.RecordTbl(IDX_MEISAI_MEISHOU, vIdx))%></td>
	<td class="cell_field cell_right <%cwStr(xBGColor)%>"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_KUMISUU, vIdx),0,-1,0,-1))%></td>
	<td class="cell_field cell_right <%cwStr(xBGColor)%>"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_KUMISUU_KOUSEIHI, vIdx),1,-1,0,0))%>%</td>
	<td class="cell_field cell_right <%cwStr(xBGColor)%>"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_KYAKUSUU, vIdx),0,-1,0,-1))%></td>
	<td class="cell_field cell_right <%cwStr(xBGColor)%>"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_KYAKUSUU_KOUSEIHI, vIdx),1,-1,0,0))%>%</td>
	<td class="cell_field cell_right <%cwStr(xBGColor)%>"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_KYAKU_TANKA, vIdx),0,-1,0,-1))%></td>
	<td class="cell_field cell_right <%cwStr(xBGColor)%>"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_KINGAKU, vIdx),0,-1,0,-1))%></td>
	<td class="cell_field cell_right <%cwStr(xBGColor)%>"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_KINGAKU_KOUSEIHI, vIdx),1,-1,0,0))%>%</td>  
</tr>
    <%If vIdx = apMeisaiDBResult.RecordCnt-1 Then%>
    </table>
    <%End If%>
<%End If%>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(aplngResultCode) %>" />
<input type="hidden" id="hidSanshoNendo"        value="<% cwStr(apstrSanshoNendo) %>" />
<input type="hidden" id="hidSanshoGatudo"       value="<% cwStr(apstrSanshoGatudo) %>" />
<input type="hidden" id="hidSanshoDay"          value="<% cwStr(apstrSanshoDay) %>" />
<%  
End Sub

Sub asCreateHtml_ResultMessage(ByVal vMessage)
'************************************************************************************
'*  関数名      : Sub asCreateHtml_ResultMessageHtml
'*  機能概要    : 結果メッセージ表示HTMLを出力
'*  引数        : ByVal vMessage : メッセージ(IN)
'*  備考        : 
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
%>
<div style="width:900px; margin-top:20px; margin-bottom:150px;">
    <%If vMessage <> P_CON_RESULT_CODE_URIAGEKIHON_MASTER_NONE Then%>
    <table style="margin-bottom:30px;">
        <tr>
		    <td style="width:100px;">
			    <img src="<% = G_CON_IMG_BTN_ALLDATA_PDF%>" class="img_button" id="btnOutPDFAll" alt="全データPDF出力" title="全データPDF出力"
			    onclick="asReDisplay_MeisaiSearch(this);" />
		    </td>
        </tr>
    </table>
    <%End If%>
	<div class="forMessage" style="text-align:center;"><% Response.Write afGetMessage(vMessage) %></div>
    <input type="hidden" id="hidMeisaiSearchResult"       value="0" />
    <input type="hidden" id="strWorkCreateDate"           value="<% cwStr(apstrWorkCreateDate) %>" />
    <input type="hidden" id="hidCurrentPage"              value="<% cwStr(aplngCurrentPage) %>" />
    <input type="hidden" id="strSourceId"                 value="<% cwStr(apstrSourceId) %>" />
    <input type="hidden" id="hidShuturyokuPattern"        value="<% cwStr(aplngShuturyokuPattern) %>" />
    <input type="hidden" id="hidShururyokuJun"            value="<% cwStr(aplngShuturyokuJun) %>" />
    <input type="hidden" id="hidShuturyokuKbn"            value="<% cwStr(aplngShuturyokuKbn) %>" />
    <input type="hidden" id="hidShuturyokuNaiyou"         value="<% cwStr(aplngShuturyokuNaiyou) %>" />
    <input type="hidden" id="hidShuturyokuTaniKyakusuu"   value="<% cwStr(aplngShuturyokuTaniKyakusuu) %>" />
    <input type="hidden" id="hidlngShuturyokuTaniKingaku" value="<% cwStr(aplngShuturyokuTaniKingaku) %>" />
    <input type="hidden" id="hidstrSelJikantai"           value="<% cwStr(apstrSelJikantai) %>" />
    <input type="hidden" id="hidlngSelKyakusou"           value="<% cwStr(aplngSelKyakusou) %>" />
    <input type="hidden" id="hidlngSelKoumoku"            value="<% cwStr(aplngSelKoumoku) %>" />
    <input type="hidden" id="hidMeisaiListCnt"            value="<% cwStr(aplngSelMeisaiCnt) %>" />
    <input type="hidden" id="hidlngMstSouiAri"            value="<% cwStr(aplngCheckMst) %>" />
    <input type="hidden" id="hidMeisaiTenpoCD"            value="<% cwStr(P_CON_DUMMY_SOUGOUKEI) %>" />
    <input type="hidden" id="hidlngKessanMonth"           value="<% cwStr(aplngKessanMonth) %>" />
    <input type="hidden" id="hidlngKessanDay"             value="<% cwStr(aplngKessanDay) %>" />
    <input type="hidden" id="hidlngNendoFlg"              value="<% cwStr(aplngNendoFlg) %>" />
    <input type="hidden" id="hidlngGatsudoFlg"            value="<% cwStr(aplngGatsudoFlg) %>" />
    <input type="hidden" id="hidlngShiteiTani"            value="<% cwStr(aplngShiteiTani) %>" />
    <input type="hidden" id="hidlngFcMode"                value="<% cwStr(aplngFcMode) %>" />
    <input type="hidden" id="hidblnSanshoChkFlg"          value="<% cwStr(apblnSanshoChkFlg) %>" />
</div>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_TableHeader_Koumokubetu(ByVal vIdx)
'************************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader_Koumokubetu()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する(カテゴリ別)
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xIdx
    Dim xShuuryouJikan  '明細表示の終了時間
    If apblnCategoryLayoutFlg Then
        xShuuryouJikan = 23
    Else
        xShuuryouJikan = 15
    End If

	Dim xDispPageLink   'リンクの表示設定
	xDispPageLink = "display:block;"

    '※タブレットのとき「▲ページ先頭へ戻る」は非表示
    If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
        xDispPageLink = "display:none;"
    End If
%>
<table style="width:1500px;margin-top:10px;">
	<tr>
        <td class="cell_noborder">
			<span id="idLinkForBlockTop<%cwStr(vIdx)%>"></span>
            <%'※タブレットのときリンクのスクロールがうまくいかないため、ラベルで対応%>
            <%If cfEqDeviceType(G_CON_DEVICE_TABLET) Then %>
                <a name="lblLink_<%cwStr(vIdx)%>">&nbsp;</a>
            <%End If %>
        </td>
	</tr>
    <tr>
	    <td style="width:150px;">■カテゴリ</td>
	    <td style="width:650px;" colspan="9">：&nbsp;&nbsp;<%cwStr(apMeisaiDBResult.RecordTbl(IDX_TITLE_KOUMOKU, vIdx))%></td>
        <td class="cell_right"><a href="#" style="<%cwStr(xDispPageLink)%>">▲ページ先頭へ戻る</a></td>
    </tr>
</table>
<table style="width:1500px;" class="tbl_radius tbl_shadow tbl_border">
<tr>
	<td class="cell_header cell_center" style="width:400px;">客　　　　層</td>
    <% For xIdx = cfTryCLng(apMeisaiDBResult.RecordTbl(IDX_KAISHI_JIKAN, vIdx),0) To cfTryCLng(apMeisaiDBResult.RecordTbl(IDX_KAISHI_JIKAN, vIdx),0) + xShuuryouJikan%>
        <%If xIdx < 24 Then%>
            <td class="cell_header cell_center" style="width:50px;"><%cwStr(xIdx)%></td>
        <%Else%>
            <td class="cell_header cell_center" style="width:50px;"><%cwStr(xIdx-24)%></td>
        <%End If%>
    <%Next%>
    <td class="cell_header cell_center" style="width:50px;">合計</td>
</tr>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_TableField_Koumokubetu(ByVal vIdx)
'************************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField_Koumokubetu()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する(カテゴリ別)
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xBGColor      '明細背景色
	'背景色設定
	xBGColor = "cell_field_even"
	If vIdx mod 2 = 0 Then
		'偶数行は背景色を変更
		xBGColor = "cell_field_odd"
	End If

    Dim xLabel      '合計のラベル
    Select Case CLng(Left(apMeisaiDBResult.RecordTbl(IDX_KOUMOKU_CD, vIdx),1))
    Case P_CON_KOUMOKU_KUMISUU
        xLabel = "組　数　合　計"
    Case P_CON_KOUMOKU_KYAKUSUU
        xLabel = "客　数　合　計"
    Case P_CON_KOUMOKU_KINGAKU
        xLabel = "金　額　合　計"
    End Select
%>
<%If Right(apMeisaiDBResult.RecordTbl(IDX_KOUMOKU_CD, vIdx),1) = "9" Then%>
<!-- 合計表示部 -->
<tr>
    <td class="cell_header cell_center" rowspan="2"><%cwStr(xLabel)%></td>
    <td class="cell_field  cell_right" ><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_0_KOUMOKU,  vIdx),0,-1,0,-1))%></td>
    <td class="cell_field  cell_right" ><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_1_KOUMOKU,  vIdx),0,-1,0,-1))%></td>
    <td class="cell_field  cell_right" ><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_2_KOUMOKU,  vIdx),0,-1,0,-1))%></td>
    <td class="cell_field  cell_right" ><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_3_KOUMOKU,  vIdx),0,-1,0,-1))%></td>
    <td class="cell_field  cell_right" ><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_4_KOUMOKU,  vIdx),0,-1,0,-1))%></td>
    <td class="cell_field  cell_right" ><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_5_KOUMOKU,  vIdx),0,-1,0,-1))%></td>
    <td class="cell_field  cell_right" ><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_6_KOUMOKU,  vIdx),0,-1,0,-1))%></td>
    <td class="cell_field  cell_right" ><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_7_KOUMOKU,  vIdx),0,-1,0,-1))%></td>
    <td class="cell_field  cell_right" ><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_8_KOUMOKU,  vIdx),0,-1,0,-1))%></td>
    <td class="cell_field  cell_right" ><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_9_KOUMOKU,  vIdx),0,-1,0,-1))%></td>
    <td class="cell_field  cell_right" ><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_10_KOUMOKU, vIdx),0,-1,0,-1))%></td>
    <td class="cell_field  cell_right" ><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_11_KOUMOKU, vIdx),0,-1,0,-1))%></td>
    <td class="cell_field  cell_right" ><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_12_KOUMOKU, vIdx),0,-1,0,-1))%></td>
    <td class="cell_field  cell_right" ><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_13_KOUMOKU, vIdx),0,-1,0,-1))%></td>
    <td class="cell_field  cell_right" ><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_14_KOUMOKU, vIdx),0,-1,0,-1))%></td>
    <td class="cell_field  cell_right" ><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_15_KOUMOKU, vIdx),0,-1,0,-1))%></td>
    <%If apblnCategoryLayoutFlg Then%>
    <td class="cell_field  cell_right" ><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_16_KOUMOKU, vIdx),0,-1,0,-1))%></td>
    <td class="cell_field  cell_right" ><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_17_KOUMOKU, vIdx),0,-1,0,-1))%></td>
    <td class="cell_field  cell_right" ><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_18_KOUMOKU, vIdx),0,-1,0,-1))%></td>
    <td class="cell_field  cell_right" ><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_19_KOUMOKU, vIdx),0,-1,0,-1))%></td>
    <td class="cell_field  cell_right" ><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_20_KOUMOKU, vIdx),0,-1,0,-1))%></td>
    <td class="cell_field  cell_right" ><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_21_KOUMOKU, vIdx),0,-1,0,-1))%></td>
    <td class="cell_field  cell_right" ><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_22_KOUMOKU, vIdx),0,-1,0,-1))%></td>
    <td class="cell_field  cell_right" ><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_23_KOUMOKU, vIdx),0,-1,0,-1))%></td>
    <%End If%>
    <td class="cell_field  cell_right" ><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_24_KOUMOKU, vIdx),0,-1,0,-1))%></td>     
</tr>
<tr>
	<td class="cell_field cell_right" ><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_0_KOUSEIHI,  vIdx),1,-1,0,0))%>%</td>
	<td class="cell_field cell_right" ><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_1_KOUSEIHI,  vIdx),1,-1,0,0))%>%</td>
	<td class="cell_field cell_right" ><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_2_KOUSEIHI,  vIdx),1,-1,0,0))%>%</td>
	<td class="cell_field cell_right" ><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_3_KOUSEIHI,  vIdx),1,-1,0,0))%>%</td>
	<td class="cell_field cell_right" ><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_4_KOUSEIHI,  vIdx),1,-1,0,0))%>%</td>
	<td class="cell_field cell_right" ><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_5_KOUSEIHI,  vIdx),1,-1,0,0))%>%</td>
	<td class="cell_field cell_right" ><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_6_KOUSEIHI,  vIdx),1,-1,0,0))%>%</td>
	<td class="cell_field cell_right" ><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_7_KOUSEIHI,  vIdx),1,-1,0,0))%>%</td>
	<td class="cell_field cell_right" ><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_8_KOUSEIHI,  vIdx),1,-1,0,0))%>%</td>
	<td class="cell_field cell_right" ><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_9_KOUSEIHI,  vIdx),1,-1,0,0))%>%</td>
	<td class="cell_field cell_right" ><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_10_KOUSEIHI, vIdx),1,-1,0,0))%>%</td>
	<td class="cell_field cell_right" ><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_11_KOUSEIHI, vIdx),1,-1,0,0))%>%</td>
	<td class="cell_field cell_right" ><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_12_KOUSEIHI, vIdx),1,-1,0,0))%>%</td>
	<td class="cell_field cell_right" ><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_13_KOUSEIHI, vIdx),1,-1,0,0))%>%</td>
	<td class="cell_field cell_right" ><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_14_KOUSEIHI, vIdx),1,-1,0,0))%>%</td>
	<td class="cell_field cell_right" ><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_15_KOUSEIHI, vIdx),1,-1,0,0))%>%</td>
    <%If apblnCategoryLayoutFlg Then%>
	<td class="cell_field cell_right "><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_16_KOUSEIHI, vIdx),1,-1,0,0))%>%</td>
	<td class="cell_field cell_right "><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_17_KOUSEIHI, vIdx),1,-1,0,0))%>%</td>
	<td class="cell_field cell_right "><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_18_KOUSEIHI, vIdx),1,-1,0,0))%>%</td>
	<td class="cell_field cell_right "><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_19_KOUSEIHI, vIdx),1,-1,0,0))%>%</td>
	<td class="cell_field cell_right "><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_20_KOUSEIHI, vIdx),1,-1,0,0))%>%</td>
	<td class="cell_field cell_right "><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_21_KOUSEIHI, vIdx),1,-1,0,0))%>%</td>
	<td class="cell_field cell_right "><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_22_KOUSEIHI, vIdx),1,-1,0,0))%>%</td>
	<td class="cell_field cell_right "><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_23_KOUSEIHI, vIdx),1,-1,0,0))%>%</td>
    <%End If%>
    <td class="cell_field cell_right "><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_24_KOUSEIHI, vIdx),1,-1,0,0))%>%</td>
</tr>
<%Else%>
<tr>
	<td class="cell_field cell_left  <%cwStr(xBGColor)%>" rowspan="2"><%cwStr(apMeisaiDBResult.RecordTbl(IDX_MEISAI_MEISHOU, vIdx))%></td>
	<td class="cell_field cell_right <%cwStr(xBGColor)%>"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_0_KOUMOKU,  vIdx),0,-1,0,-1))%></td>
	<td class="cell_field cell_right <%cwStr(xBGColor)%>"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_1_KOUMOKU,  vIdx),0,-1,0,-1))%></td>
	<td class="cell_field cell_right <%cwStr(xBGColor)%>"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_2_KOUMOKU,  vIdx),0,-1,0,-1))%></td>
	<td class="cell_field cell_right <%cwStr(xBGColor)%>"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_3_KOUMOKU,  vIdx),0,-1,0,-1))%></td>
	<td class="cell_field cell_right <%cwStr(xBGColor)%>"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_4_KOUMOKU,  vIdx),0,-1,0,-1))%></td>
	<td class="cell_field cell_right <%cwStr(xBGColor)%>"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_5_KOUMOKU,  vIdx),0,-1,0,-1))%></td>
	<td class="cell_field cell_right <%cwStr(xBGColor)%>"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_6_KOUMOKU,  vIdx),0,-1,0,-1))%></td>
	<td class="cell_field cell_right <%cwStr(xBGColor)%>"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_7_KOUMOKU,  vIdx),0,-1,0,-1))%></td>
	<td class="cell_field cell_right <%cwStr(xBGColor)%>"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_8_KOUMOKU,  vIdx),0,-1,0,-1))%></td>
	<td class="cell_field cell_right <%cwStr(xBGColor)%>"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_9_KOUMOKU,  vIdx),0,-1,0,-1))%></td>
	<td class="cell_field cell_right <%cwStr(xBGColor)%>"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_10_KOUMOKU, vIdx),0,-1,0,-1))%></td>
	<td class="cell_field cell_right <%cwStr(xBGColor)%>"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_11_KOUMOKU, vIdx),0,-1,0,-1))%></td>
	<td class="cell_field cell_right <%cwStr(xBGColor)%>"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_12_KOUMOKU, vIdx),0,-1,0,-1))%></td>
	<td class="cell_field cell_right <%cwStr(xBGColor)%>"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_13_KOUMOKU, vIdx),0,-1,0,-1))%></td>
	<td class="cell_field cell_right <%cwStr(xBGColor)%>"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_14_KOUMOKU, vIdx),0,-1,0,-1))%></td>
	<td class="cell_field cell_right <%cwStr(xBGColor)%>"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_15_KOUMOKU, vIdx),0,-1,0,-1))%></td>
    <%If apblnCategoryLayoutFlg Then%>
	<td class="cell_field cell_right <%cwStr(xBGColor)%>"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_16_KOUMOKU, vIdx),0,-1,0,-1))%></td>
	<td class="cell_field cell_right <%cwStr(xBGColor)%>"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_17_KOUMOKU, vIdx),0,-1,0,-1))%></td>
	<td class="cell_field cell_right <%cwStr(xBGColor)%>"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_18_KOUMOKU, vIdx),0,-1,0,-1))%></td>
	<td class="cell_field cell_right <%cwStr(xBGColor)%>"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_19_KOUMOKU, vIdx),0,-1,0,-1))%></td>
	<td class="cell_field cell_right <%cwStr(xBGColor)%>"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_20_KOUMOKU, vIdx),0,-1,0,-1))%></td>
	<td class="cell_field cell_right <%cwStr(xBGColor)%>"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_21_KOUMOKU, vIdx),0,-1,0,-1))%></td>
	<td class="cell_field cell_right <%cwStr(xBGColor)%>"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_22_KOUMOKU, vIdx),0,-1,0,-1))%></td>
    <td class="cell_field cell_right <%cwStr(xBGColor)%>"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_23_KOUMOKU, vIdx),0,-1,0,-1))%></td>
    <%End If%>
    <td class="cell_field cell_right <%cwStr(xBGColor)%>"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_24_KOUMOKU, vIdx),0,-1,0,-1))%></td>
</tr>
<tr>
	<td class="cell_field cell_right <%cwStr(xBGColor)%>"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_0_KOUSEIHI,  vIdx),1,-1,0,0))%>%</td>
	<td class="cell_field cell_right <%cwStr(xBGColor)%>"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_1_KOUSEIHI,  vIdx),1,-1,0,0))%>%</td>
	<td class="cell_field cell_right <%cwStr(xBGColor)%>"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_2_KOUSEIHI,  vIdx),1,-1,0,0))%>%</td>
	<td class="cell_field cell_right <%cwStr(xBGColor)%>"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_3_KOUSEIHI,  vIdx),1,-1,0,0))%>%</td>
	<td class="cell_field cell_right <%cwStr(xBGColor)%>"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_4_KOUSEIHI,  vIdx),1,-1,0,0))%>%</td>
	<td class="cell_field cell_right <%cwStr(xBGColor)%>"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_5_KOUSEIHI,  vIdx),1,-1,0,0))%>%</td>
	<td class="cell_field cell_right <%cwStr(xBGColor)%>"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_6_KOUSEIHI,  vIdx),1,-1,0,0))%>%</td>
	<td class="cell_field cell_right <%cwStr(xBGColor)%>"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_7_KOUSEIHI,  vIdx),1,-1,0,0))%>%</td>
	<td class="cell_field cell_right <%cwStr(xBGColor)%>"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_8_KOUSEIHI,  vIdx),1,-1,0,0))%>%</td>
	<td class="cell_field cell_right <%cwStr(xBGColor)%>"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_9_KOUSEIHI,  vIdx),1,-1,0,0))%>%</td>
	<td class="cell_field cell_right <%cwStr(xBGColor)%>"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_10_KOUSEIHI, vIdx),1,-1,0,0))%>%</td>
	<td class="cell_field cell_right <%cwStr(xBGColor)%>"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_11_KOUSEIHI, vIdx),1,-1,0,0))%>%</td>
	<td class="cell_field cell_right <%cwStr(xBGColor)%>"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_12_KOUSEIHI, vIdx),1,-1,0,0))%>%</td>
	<td class="cell_field cell_right <%cwStr(xBGColor)%>"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_13_KOUSEIHI, vIdx),1,-1,0,0))%>%</td>
	<td class="cell_field cell_right <%cwStr(xBGColor)%>"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_14_KOUSEIHI, vIdx),1,-1,0,0))%>%</td>
	<td class="cell_field cell_right <%cwStr(xBGColor)%>"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_15_KOUSEIHI, vIdx),1,-1,0,0))%>%</td>
    <%If apblnCategoryLayoutFlg Then%>
	<td class="cell_field cell_right <%cwStr(xBGColor)%>"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_16_KOUSEIHI, vIdx),1,-1,0,0))%>%</td>
	<td class="cell_field cell_right <%cwStr(xBGColor)%>"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_17_KOUSEIHI, vIdx),1,-1,0,0))%>%</td>
	<td class="cell_field cell_right <%cwStr(xBGColor)%>"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_18_KOUSEIHI, vIdx),1,-1,0,0))%>%</td>
	<td class="cell_field cell_right <%cwStr(xBGColor)%>"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_19_KOUSEIHI, vIdx),1,-1,0,0))%>%</td>
	<td class="cell_field cell_right <%cwStr(xBGColor)%>"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_20_KOUSEIHI, vIdx),1,-1,0,0))%>%</td>
	<td class="cell_field cell_right <%cwStr(xBGColor)%>"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_21_KOUSEIHI, vIdx),1,-1,0,0))%>%</td>
	<td class="cell_field cell_right <%cwStr(xBGColor)%>"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_22_KOUSEIHI, vIdx),1,-1,0,0))%>%</td>
	<td class="cell_field cell_right <%cwStr(xBGColor)%>"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_23_KOUSEIHI, vIdx),1,-1,0,0))%>%</td>
    <%End If%>
    <td class="cell_field cell_right <%cwStr(xBGColor)%>"><%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_JIKAN_24_KOUSEIHI, vIdx),1,-1,0,0))%>%</td>
</tr>
    <%If vIdx = apMeisaiDBResult.RecordCnt-1 Then%>
    </table>
    <%End If%>
<%End If%>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_Link(ByVal vIdx,ByVal vCount)
'************************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Link()
'*  機能概要    : 検索処理結果のリンクHTMLを出力する
'*  引数        : ByVal vIdx   : インデックス
'*              : ByVal vCount : カウント
'*  備考        : 
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    Dim xName
    If aplngShuturyokuPattern = P_CON_KOUMOKU_BETU Then
	    xName = apMeisaiDBResult.RecordTbl(IDX_TITLE_KOUMOKU, vIdx)
    Else
        xName = apMeisaiDBResult.RecordTbl(IDX_TITLE, vIdx)
    End If
	xName = leftb(xName,29)
 %>
    <td class="cell_left" style="width:200px;">
        <%'※タブレットのときリンクのスクロールがうまくいかないため、ラベルで対応%>
        <%If cfEqDeviceType(G_CON_DEVICE_TABLET) Then %>
            <span id="idblockLink<%cwStr(vIdx)%>" class="forLinkText";><a href="#lblLink_<%cwStr(vIdx) %>"><%cwStr(xName)%></a></span>
        <%Else %>
            <span id="idblockLink<%cwStr(vIdx)%>" class="forLinkText" onclick="asblockLink(<%cwStr(vIdx)%>)";><%cwStr(xName)%></span>
        <%End If %>
    </td>
    <%If aplngShuturyokuPattern = P_CON_KOUMOKU_BETU Then%>
        <%If vCount = 3 Then%>
            <td class="cell_right" style="width:300px;">
                [(上段)実績・(下段)構成比]
            </td>
        <%End If%>
    <%End If%>
    <%If vCount mod 5 = 0 Then%>
        </tr><tr>
    <%End If%>
<%
End Sub
%>