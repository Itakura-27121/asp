<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspとsvfAccessor.aspとformat.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"--> <%'VBScript標準関数ファイル（HTML用機能）'%>
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->   <%'マルチデバイス対応'%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"--> <% 'SVF帳票操作クラスファイル %>
<!--#INCLUDE FILE="../../../food/common/format.asp"-->      <% 'svfAccessor.asp内で必須 %>
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="default_dim.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql_shokuzai.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : pdfAjax.asp
'*  機能概要    : 帳票出力処理時のajax処理
'*  備考        : tcr120_1.xml and/of tcr120_2.xmlの帳票出力を行う
'*  更新履歴    : Rev 17.1.12  No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'*              : Rev 19.1.25 No.18_058 食の安心の改善要件(s-902) ｱﾚﾙｹﾞﾝ情報に[*:後日登録]追加 by 酒匂
'*              : Rev 23.4.12  V2A9-98 食の安心情報サービス　リニューアル（s-1162） by 白水
'*              : Rev 24.8.30  V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 白水
'*              : Rev 25.1.22  V2A9-1156 食の安心情報サービス機能拡張の件（s-1371） by 吉村
'************************************************************************
    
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
    apstrProcId             = apRequestDataMap.GetStr("procid")
    apstrRefWorkCreateDate  = apRequestDataMap.GetStr("strWorkCreateDate")
    aplngKouteihyoIdCount   = apRequestDataMap.GetLng("lngKouteihyoIdCount", 0)
    apstrKouteihyoId        = apRequestDataMap.GetStr("strKouteihyoId")
    aplngKouteiHistIdCount  = apRequestDataMap.GetLng("lngKouteiHistIdCount", 0)
    apstrKouteiHistId       = apRequestDataMap.GetStr("strKouteiHistId")
    apblnLatestSnapshot     = apRequestDataMap.GetBool("blnLatestSnapshot")
    aplngRetryCount         = apRequestDataMap.GetLng("lngRetryCount", 0)
    apstrPdfType            = apRequestDataMap.GetStr("strPdfType")
    aplngZeiHyojiKbn        = apRequestDataMap.GetLng("lngZeiHyojiKbn", 0)

    If apstrProcId = "tmfk80" Then
        apblnIsTenpo        = apRequestDataMap.GetBool("blnIsTenpo")
    Else
        apblnIsTenpo        = (Trim(Session("wk_ComType")) = CON_TENPO)
    End If
    agstrLogName            = apstrProcId
    apstrWorkCreateDate     = cfSetDatetime()
    apstrServerName         = cfGetServerName()
    apstrPageBreakKey       = "0"
    If aplngRetryCount > 0 Or (apstrProcId = "tcf080" And (aplngKouteihyoIdCount > 1 Or aplngKouteiHistIdCount > 1) And apstrRefWorkCreateDate > "") Then
        apstrWorkCreateDate = apstrRefWorkCreateDate '参照用ワーク作成日時を引き継ぐ
    End If
    If apstrProcId = "tcf080" Then
        If apstrKouteihyoId > "" Then
            apstrPageBreakKey = apstrKouteihyoId
        End If
        If apstrKouteiHistId > "" Then
            apstrPageBreakKey = apstrKouteiHistId
        End If
    End If
    If apRequestDataMap.GetBool("blnDebugMode") Then
        agblnDebugMode = True
    End If
    apstrPdfName = ""
    apstrPdfName2 = ""
    apcurCreateAmount = 0
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    Call csCollectOperationLog("帳票出力")
    
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then
        If apstrProcId <> "tcf080" Or (apstrProcId = "tcf080" And apstrRefWorkCreateDate = "") Then
            '操作監視履歴作成処理（開始）
            Call cfSrchWriteLog_Param(apstrWorkCreateDate)
        End If
        
        'メイン処理呼び出し
        'agblnDebugMode = True
        Call asAjaxMain()
        'agblnDebugMode = False
        
        If aplngResultCode <> P_CON_RESULT_CODE_RETRY And _
          (apstrProcId <> "tcf080" Or (apstrProcId = "tcf080" And (aplngKouteihyoIdCount = 1 Or aplngKouteiHistIdCount = 1 Or (apstrKouteihyoId = "" And apstrKouteiHistId = "")))) Then
            '操作監視履歴作成処理（終了）
            Call cfSrchWriteEndLog_Param(apstrWorkCreateDate)
        End If
        
        'DB接続解除
        Call cfCloseDatabase
    Else
        'DB接続エラー
        aplngResultCode = G_CON_RESULT_CODE_NG
    End If
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Call asCreateJSON_Preview()
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.1.12  No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim xstrPdfName1
    Dim xstrPdfName2
    
    If apblnLatestSnapshot And aplngKouteihyoIdCount > 0 Then
        If apstrKouteihyoId > "" Then
            '--------------------------------------------------------
            ' 調理工程表ID → 最新の調理工程表履歴IDにパラメータ置き換え
            '--------------------------------------------------------
            If Not(afGetLatestKouteiHistId(apstrKouteiHistId)) Then
                Exit Sub
            End If
            aplngKouteiHistIdCount = aplngKouteihyoIdCount
            aplngKouteihyoIdCount = 0
            apstrKouteihyoId = ""
            apstrPageBreakKey = apstrKouteiHistId
        End If
    End If
    
    '--------------------------------------------------------
    ' ワーク作成
    '--------------------------------------------------------
    If aplngRetryCount = 0 And Not(apstrProcId = "tcf080" And apstrKouteihyoId = "" And apstrKouteiHistId = "") Then
        If Not(afCreateWork_ForPDF()) Then
            Exit Sub
        End If
    End If
    
    
    '--------------------------------------------------------
    ' 帳票出力処理実行
    '--------------------------------------------------------
    If Not(aplngKouteihyoIdCount > 1 Or aplngKouteiHistIdCount > 1) Then
        If Not(afCreatePDF(apstrPdfType, apstrPdfName)) Then
            Exit Sub
        End If
    ElseIf (apstrProcId = "tcf080" And apstrKouteihyoId = "" And apstrKouteiHistId = "") Then
        '複数出力なので、両方のフォーマットで出力
        If Not(afCreatePDF("tcr120_1", xstrPdfName1)) Then
            If aplngResultCode = G_CON_RESULT_CODE_NO_DATA Then
                aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
            Else
                Exit Sub
            End If
        End If
        If Not(afCreatePDF("tcr120_2", xstrPdfName2)) Then
            If aplngResultCode = G_CON_RESULT_CODE_NO_DATA Then
                aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
            Else
                Exit Sub
            End If
        End If
        If xstrPdfName1 > "" Then
            If xstrPdfName2 > "" Then
                apstrPdfName = xstrPdfName1
                apstrPdfName2 = xstrPdfName2
            Else
                apstrPdfName = xstrPdfName1
                apstrPdfName2 = ""
            End If
        Else
            If xstrPdfName2 > "" Then
                apstrPdfName = xstrPdfName2
                apstrPdfName2 = ""
            Else
                aplngResultCode = G_CON_RESULT_CODE_NO_DATA
                Call csWriteErrorLog("asAjaxMain(pdfAjax.asp)", "NO_DATA")
            End If
        End If
    End If
    
End Sub


Function afGetLatestKouteiHistId(ByRef rstrKouteiHistId)
'************************************************************************
'*  関数名      : Function afGetLatestKouteiHistId
'*  機能概要    : 調理工程表IDを元に、最新の調理工程表履歴IDを取得
'*  引数        : ByRef rstrKouteiHistId : 調理工程表履歴ID(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 本部ログインを想定のため、「[個別店舗用店舗CD] = 0」
'*  更新履歴    : Rev 17.1.12  No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetLatestKouteiHistId = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT TOP 1"
    xSql = xSql & " [調理工程表履歴ID]"
    xSql = xSql & " FROM [C_履歴_調理工程表] WITH(NOLOCK)"
    xSql = xSql & " WHERE [調理工程表ID] = ?"
    xSql = xSql & " AND [個別店舗用店舗CD] = 0"
    xSql = xSql & " ORDER BY"
    xSql = xSql & " [公開日時] DESC"
    Call xParameterList.AddNumeric(apstrKouteihyoId, 32, 0) '調理工程表ID, numeric(32, 0)
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetLatestKouteiHistId(pdfAjax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rstrKouteiHistId = CStr(xDBResult.FirstData)
        afGetLatestKouteiHistId = True
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NG
        Call csWriteDebugLog("afGetLatestKouteiHistId(pdfAjax.asp)", "SQL_DATA_NONE")
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function afCreateWork_ForPDF()
'************************************************************************
'*  関数名      : Function afCreateWork_ForPDF()
'*  機能概要    : 帳票出力用のワーク作成
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 17.1.12  No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    
    afCreateWork_ForPDF = False
    
    '--------------------------------------------------------
    ' 標準レイアウトCD・レイアウト詳細情報・入力値の取得
    '--------------------------------------------------------
    If Not(afGetLayoutInfo()) Then
        Exit Function
    End If
    
    ' 出力日時の設定
    apLayoutInfoDict("R00_01").InputValue = apstrWorkCreateDate
    
    '--------------------------------------------------------
    ' 中間テーブル作成
    '--------------------------------------------------------
    '中間テーブル[WC_調理工程帳票出力]作成
    If Not(afCreateWork_Temporary()) Then
        Exit Function
    End If
    If apLayoutInfoDict("R06_01").IsDisplay Or _
       apLayoutInfoDict("R06_02").IsDisplay Or _
       apLayoutInfoDict("R06_03").IsDisplay Or _
       apLayoutInfoDict("R06_04").IsDisplay Or _
       apLayoutInfoDict("R06_05").IsDisplay Or _
       apLayoutInfoDict("R06_06").IsDisplay Or _
       apLayoutInfoDict("R06_07").IsDisplay Or _
       apLayoutInfoDict("R06_08").IsDisplay Then
        '中間テーブル[WC_調理工程帳票出力_使用食材]作成
        If Not(afCreateWork_TemporaryShokuzai()) Then
            Exit Function
        End If
    End If
    If apLayoutInfoDict("R09_01").IsDisplay Or _
       apLayoutInfoDict("R09_02").IsDisplay Then
        '中間テーブル[WC_調理工程帳票出力_調理工程]作成
        If Not(afCreateWork_TemporaryKoutei()) Then
            Exit Function
        End If
    End If
    
    '--------------------------------------------------------
    ' SVF用ワークテーブル作成
    '--------------------------------------------------------
    '[SVC_調理工程表_?]のレコード作成
    If Not(afCreateWork_ForSVFWork()) Then
        Exit Function
    End If
    
    afCreateWork_ForPDF = True
    
End Function


Function afGetLayoutInfo()
'************************************************************************
'*  関数名      : Function afGetLayoutInfo()
'*  機能概要    : 標準レイアウトCD・レイアウト詳細情報の取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : グローバル変数apstrPdfTypeとapLayoutInfoDictに保存する
'*  更新履歴    : Rev 17.1.12  No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'*              : Rev 23.4.12  V2A9-98 食の安心情報サービス　リニューアル（s-1162） by 白水
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xstrColumnId
    Dim xExistsKubun7
    Dim xLayoutKeys
    Dim xIsFirst
    Dim xColIdx
    Dim xIdx
    
    afGetLayoutInfo = False
    
    Set xParameterList = New ParameterList
    'SQL文(標準レイアウトCDの取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [標準レイアウトCD]"
    Select Case apstrProcId
    Case "tmfk80"
        xSql = xSql & " FROM [WM_調理工程帳票レイアウト] WITH(NOLOCK)"
        xSql = xSql & " WHERE [SESSIONID] = ?"
        xSql = xSql & " AND [作成日時] = ?"
        xSql = xSql & " AND [サーバー名] = ?"
        Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
        Call xParameterList.AddVarchar(apstrRefWorkCreateDate, 19)  '作成日時, varchar(19)
        Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    Case "tcf080"
        xSql = xSql & " FROM [M_調理工程帳票レイアウト] WITH(NOLOCK)"
        If apstrKouteihyoId > "" Then
            xSql = xSql & " WHERE EXISTS "
            xSql = xSql & "(SELECT * FROM [C_調理工程表] WITH(NOLOCK)"
            xSql = xSql & " WHERE [調理工程表ID] = ?"
            xSql = xSql & " AND [M_調理工程帳票レイアウト].[レイアウトCD] = [C_調理工程表].[選択レイアウトCD]"
            xSql = xSql & ")"
            Call xParameterList.AddNumeric(apstrKouteihyoId, 32, 0)     '調理工程表ID:Numeric(32, 0)
        End If
        If apstrKouteiHistId > "" Then
            xSql = xSql & " WHERE EXISTS "
            xSql = xSql & "(SELECT * FROM [C_履歴_調理工程表] WITH(NOLOCK)"
            xSql = xSql & " WHERE [調理工程表履歴ID] = ?"
            xSql = xSql & " AND [M_調理工程帳票レイアウト].[レイアウトCD] = [C_履歴_調理工程表].[選択レイアウトCD]"
            xSql = xSql & ")"
            Call xParameterList.AddNumeric(apstrKouteiHistId, 32, 0)    '調理工程表履歴ID:Numeric(32, 0)
        End If
    Case "tcf090"
        xSql = xSql & " FROM [M_調理工程帳票レイアウト] WITH(NOLOCK)"
        xSql = xSql & " WHERE EXISTS "
        xSql = xSql & "(SELECT * FROM [WC_調理工程表] WITH(NOLOCK)"
        xSql = xSql & " WHERE [SESSIONID] = ?"
        xSql = xSql & " AND [作成日時] = ?"
        xSql = xSql & " AND [サーバー名] = ?"
        xSql = xSql & " AND [M_調理工程帳票レイアウト].[レイアウトCD] = [WC_調理工程表].[選択レイアウトCD]"
        xSql = xSql & ")"
        Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
        Call xParameterList.AddVarchar(apstrRefWorkCreateDate, 19)  '作成日時, varchar(19)
        Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    End Select
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetLayoutInfo(pdfAjax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        apstrPdfType = "tcr120_" & xDBResult.FirstData
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NG
        Call csOutputSqlLogError_Param("afGetLayoutInfo(pdfAjax.asp):SQL_DATA_NONE", xSql, xParameterList)
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()
    
    xExistsKubun7 = False
    
    'SQL文(レイアウト詳細情報・入力値(枝番=0)の取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " 帳票項目.[帳票項目ID]"                          '0
    xSql = xSql & ",ISNULL(レイアウト詳細.[表示内容ID],'')"         '1
    xSql = xSql & ",ISNULL(レイアウト詳細.[帳票項目名],'')"         '2
    xSql = xSql & ",ISNULL(レイアウト詳細.[表示位置],0)"            '3
    xSql = xSql & ",ISNULL(レイアウト詳細.[端数処理区分],9)"        '4
    xSql = xSql & ",ISNULL(レイアウト詳細.[端数処理有効桁数],0)"    '5
    xSql = xSql & ",ISNULL(レイアウト詳細.[出力書式],0)"            '6
    xSql = xSql & ",ISNULL(レイアウト詳細.[項目非表示化],1)"        '7
    xSql = xSql & ",ISNULL(レイアウト詳細.[店舗非表示化],1)"        '8
    xSql = xSql & ",ISNULL(レイアウト詳細.[未入力時非表示化],1)"    '9
    xSql = xSql & ",ISNULL(CASE"
    xSql = xSql & " WHEN 帳票項目.[帳票項目ID] = 'R02_01'"
    xSql = xSql & " THEN アップロード.[ファイルパス]"
    xSql = xSql & " WHEN 帳票項目.[帳票項目ID] BETWEEN 'R11_A01' AND 'R11_A" & P_CON_ALLERGEN_COUNT_MAX & "'"
    xSql = xSql & " THEN アレルゲン.[入力値]"
    xSql = xSql & " WHEN 帳票項目.[帳票項目ID] BETWEEN 'R11_N01' AND 'R11_N06'"
    xSql = xSql & " THEN 栄養成分.[入力値]"
    xSql = xSql & " ELSE 調理工程詳細.[入力値]"
    xSql = xSql & " END,'') AS 入力値"                              '10
    If apstrProcId = "tcf080" And apstrKouteihyoId > "" Then
        xSql = xSql & ",ISNULL([MNT_調理工程表_表示内容ID].[区分],0)"
        xSql = xSql & " AS 表示内容区分"                            '11
        xSql = xSql & ",CASE [MNT_調理工程表_表示内容ID].[区分]"
        xSql = xSql & " WHEN 7 THEN [MNT_調理工程表_表示内容ID].[入力元]"
        xSql = xSql & " WHEN 8 THEN [MNT_調理工程表_表示内容ID].[入力元]"
        xSql = xSql & " ELSE ''"
        xSql = xSql & " END AS 入力元"                              '12
    Else
        xSql = xSql & ",0 AS 表示内容区分"                          '11
        xSql = xSql & ",'' AS 入力元"                               '12
    End If
    xSql = xSql & ",帳票項目.[列バイト数]"                          '13
    xSql = xSql & " FROM [MNT_調理工程表_帳票項目ID] AS 帳票項目 WITH(NOLOCK)"
    Select Case apstrProcId
    Case "tmfk80"
        xSql = xSql & " LEFT JOIN [WM_調理工程帳票レイアウト詳細] AS レイアウト詳細 WITH(NOLOCK)"
        xSql = xSql & " ON レイアウト詳細.[SESSIONID] = ?"
        xSql = xSql & " AND レイアウト詳細.[作成日時] = ?"
        xSql = xSql & " AND レイアウト詳細.[サーバー名] = ?"
        xSql = xSql & " AND レイアウト詳細.[帳票項目ID] = 帳票項目.[帳票項目ID]"
        Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
        Call xParameterList.AddVarchar(apstrRefWorkCreateDate, 19)  '作成日時, varchar(19)
        Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
        xSql = xSql & " LEFT JOIN [MNT_調理工程サンプル詳細] AS 調理工程詳細 WITH(NOLOCK)"
        xSql = xSql & " ON 調理工程詳細.[表示内容ID] = レイアウト詳細.[表示内容ID]"
        xSql = xSql & " AND 調理工程詳細.[枝番] = 0"
        xSql = xSql & " LEFT JOIN [MNT_調理工程サンプル詳細] AS アレルゲン WITH(NOLOCK)"
        xSql = xSql & " ON アレルゲン.[表示内容ID] = 帳票項目.[帳票項目ID]"
        xSql = xSql & " AND アレルゲン.[表示内容ID] BETWEEN 'R11_A01' AND 'R11_A" & P_CON_ALLERGEN_COUNT_MAX & "'"
        xSql = xSql & " AND アレルゲン.[枝番] = 0"
        xSql = xSql & " LEFT JOIN [MNT_調理工程サンプル詳細] AS 栄養成分 WITH(NOLOCK)"
        xSql = xSql & " ON 栄養成分.[表示内容ID] = 帳票項目.[帳票項目ID]"
        xSql = xSql & " AND 栄養成分.[表示内容ID] BETWEEN 'R11_N01' AND 'R11_N06'"
        xSql = xSql & " AND 栄養成分.[枝番] = 0"
    Case "tcf080"
        If apstrKouteihyoId > "" Then
            xSql = xSql & " LEFT JOIN [C_調理工程表] AS 調理工程 WITH(NOLOCK)"
            xSql = xSql & " ON 調理工程.[調理工程表ID] = ?"
            Call xParameterList.AddNumeric(apstrKouteihyoId, 32, 0)     '調理工程表ID:Numeric(32, 0)
            xSql = xSql & " LEFT JOIN [M_調理工程帳票レイアウト詳細] AS レイアウト詳細 WITH(NOLOCK)"
            xSql = xSql & " ON レイアウト詳細.[帳票項目ID] = 帳票項目.[帳票項目ID]"
            xSql = xSql & " AND レイアウト詳細.[レイアウトCD] = 調理工程.[選択レイアウトCD]"
            xSql = xSql & " LEFT JOIN [MNT_調理工程表_表示内容ID] WITH(NOLOCK)"
            xSql = xSql & " ON [MNT_調理工程表_表示内容ID].[表示内容ID] = レイアウト詳細.[表示内容ID]"
            xSql = xSql & " LEFT JOIN [C_調理工程表詳細] AS 調理工程詳細 WITH(NOLOCK)"
            xSql = xSql & " ON 調理工程詳細.[調理工程表ID] = 調理工程.[調理工程表ID]"
            xSql = xSql & " AND 調理工程詳細.[表示内容ID] = レイアウト詳細.[表示内容ID]"
            xSql = xSql & " AND 調理工程詳細.[枝番] = 0"
            xSql = xSql & " LEFT JOIN [C_調理工程表詳細] AS アレルゲン WITH(NOLOCK)"
            xSql = xSql & " ON アレルゲン.[調理工程表ID] = 調理工程.[調理工程表ID]"
            xSql = xSql & " AND アレルゲン.[表示内容ID] = 帳票項目.[帳票項目ID]"
            xSql = xSql & " AND アレルゲン.[表示内容ID] BETWEEN 'R11_A01' AND 'R11_A" & P_CON_ALLERGEN_COUNT_MAX & "'"
            xSql = xSql & " AND アレルゲン.[枝番] = 0"
            xSql = xSql & " LEFT JOIN [C_調理工程表詳細] AS 栄養成分 WITH(NOLOCK)"
            xSql = xSql & " ON 栄養成分.[調理工程表ID] = 調理工程.[調理工程表ID]"
            xSql = xSql & " AND 栄養成分.[表示内容ID] = 帳票項目.[帳票項目ID]"
            xSql = xSql & " AND 栄養成分.[表示内容ID] BETWEEN 'R11_N01' AND 'R11_N06'"
            xSql = xSql & " AND 栄養成分.[枝番] = 0"
        End If
        If apstrKouteiHistId > "" Then
            xSql = xSql & " LEFT JOIN [C_履歴_調理工程表] AS 調理工程 WITH(NOLOCK)"
            xSql = xSql & " ON 調理工程.[調理工程表履歴ID] = ?"
            Call xParameterList.AddNumeric(apstrKouteiHistId, 32, 0)    '調理工程表履歴ID:Numeric(32, 0)
            xSql = xSql & " LEFT JOIN [M_調理工程帳票レイアウト詳細] AS レイアウト詳細 WITH(NOLOCK)"
            xSql = xSql & " ON レイアウト詳細.[帳票項目ID] = 帳票項目.[帳票項目ID]"
            xSql = xSql & " AND レイアウト詳細.[レイアウトCD] = 調理工程.[選択レイアウトCD]"
            xSql = xSql & " LEFT JOIN [C_履歴_調理工程表詳細] AS 調理工程詳細 WITH(NOLOCK)"
            xSql = xSql & " ON 調理工程詳細.[調理工程表履歴ID] = 調理工程.[調理工程表履歴ID]"
            xSql = xSql & " AND 調理工程詳細.[表示内容ID] = レイアウト詳細.[表示内容ID]"
            xSql = xSql & " AND 調理工程詳細.[枝番] = 0"
            xSql = xSql & " LEFT JOIN [C_履歴_調理工程表詳細] AS アレルゲン WITH(NOLOCK)"
            xSql = xSql & " ON アレルゲン.[調理工程表履歴ID] = 調理工程.[調理工程表履歴ID]"
            xSql = xSql & " AND アレルゲン.[表示内容ID] = 帳票項目.[帳票項目ID]"
            xSql = xSql & " AND アレルゲン.[表示内容ID] BETWEEN 'R11_A01' AND 'R11_A" & P_CON_ALLERGEN_COUNT_MAX & "'"
            xSql = xSql & " AND アレルゲン.[枝番] = 0"
            xSql = xSql & " LEFT JOIN [C_履歴_調理工程表詳細] AS 栄養成分 WITH(NOLOCK)"
            xSql = xSql & " ON 栄養成分.[調理工程表履歴ID] = 調理工程.[調理工程表履歴ID]"
            xSql = xSql & " AND 栄養成分.[表示内容ID] = 帳票項目.[帳票項目ID]"
            xSql = xSql & " AND 栄養成分.[表示内容ID] BETWEEN 'R11_N01' AND 'R11_N06'"
            xSql = xSql & " AND 栄養成分.[枝番] = 0"
        End If
    Case "tcf090"
        xSql = xSql & " LEFT JOIN [WC_調理工程表] AS 調理工程 WITH(NOLOCK)"
        xSql = xSql & " ON 調理工程.[SESSIONID] = ?"
        xSql = xSql & " AND 調理工程.[作成日時] = ?"
        xSql = xSql & " AND 調理工程.[サーバー名] = ?"
        Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
        Call xParameterList.AddVarchar(apstrRefWorkCreateDate, 19)  '作成日時, varchar(19)
        Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
        xSql = xSql & " LEFT JOIN [M_調理工程帳票レイアウト詳細] AS レイアウト詳細 WITH(NOLOCK)"
        xSql = xSql & " ON レイアウト詳細.[帳票項目ID] = 帳票項目.[帳票項目ID]"
        xSql = xSql & " AND レイアウト詳細.[レイアウトCD] = 調理工程.[選択レイアウトCD]"
        xSql = xSql & " LEFT JOIN [WC_調理工程表詳細] AS 調理工程詳細 WITH(NOLOCK)"
        xSql = xSql & " ON 調理工程詳細.[SESSIONID] = 調理工程.[SESSIONID]"
        xSql = xSql & " AND 調理工程詳細.[作成日時] = 調理工程.[作成日時]"
        xSql = xSql & " AND 調理工程詳細.[サーバー名] = 調理工程.[サーバー名]"
        xSql = xSql & " AND 調理工程詳細.[表示内容ID] = レイアウト詳細.[表示内容ID]"
        xSql = xSql & " AND 調理工程詳細.[枝番] = 0"
        xSql = xSql & " LEFT JOIN [WC_調理工程表詳細] AS アレルゲン WITH(NOLOCK)"
        xSql = xSql & " ON アレルゲン.[SESSIONID] = 調理工程.[SESSIONID]"
        xSql = xSql & " AND アレルゲン.[作成日時] = 調理工程.[作成日時]"
        xSql = xSql & " AND アレルゲン.[サーバー名] = 調理工程.[サーバー名]"
        xSql = xSql & " AND アレルゲン.[表示内容ID] = 帳票項目.[帳票項目ID]"
        xSql = xSql & " AND アレルゲン.[表示内容ID] BETWEEN 'R11_A01' AND 'R11_A" & P_CON_ALLERGEN_COUNT_MAX & "'"
        xSql = xSql & " AND アレルゲン.[枝番] = 0"
        xSql = xSql & " LEFT JOIN [WC_調理工程表詳細] AS 栄養成分 WITH(NOLOCK)"
        xSql = xSql & " ON 栄養成分.[SESSIONID] = 調理工程.[SESSIONID]"
        xSql = xSql & " AND 栄養成分.[作成日時] = 調理工程.[作成日時]"
        xSql = xSql & " AND 栄養成分.[サーバー名] = 調理工程.[サーバー名]"
        xSql = xSql & " AND 栄養成分.[表示内容ID] = 帳票項目.[帳票項目ID]"
        xSql = xSql & " AND 栄養成分.[表示内容ID] BETWEEN 'R11_N01' AND 'R11_N06'"
        xSql = xSql & " AND 栄養成分.[枝番] = 0"
    End Select
    xSql = xSql & " LEFT JOIN [M_アップロードファイル管理] AS アップロード WITH(NOLOCK)"
    xSql = xSql & " ON 帳票項目.[帳票項目ID] = 'R02_01'"
    xSql = xSql & " AND CONVERT(varchar, アップロード.[ファイルID]) = 調理工程詳細.[入力値]"
    xSql = xSql & " ORDER BY"
    xSql = xSql & " 帳票項目.[帳票項目ID]"
    
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetLayoutInfo(pdfAjax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        Set apLayoutInfoDict = CreateObject("Scripting.Dictionary")
        For xIdx = 0 To xDBResult.RecordCnt - 1
            xstrColumnId = xDBResult.RecordTbl(0, xIdx)
            'LayoutInfoとして設定
            Set apLayoutInfoDict(xstrColumnId) = New LayoutInfo
            apLayoutInfoDict(xstrColumnId).ColumnId       = CStr(xDBResult.RecordTbl(0, xIdx))
            apLayoutInfoDict(xstrColumnId).ContentsId     = CStr(xDBResult.RecordTbl(1, xIdx))
            apLayoutInfoDict(xstrColumnId).ColumnLabel    = CStr(xDBResult.RecordTbl(2, xIdx))
            apLayoutInfoDict(xstrColumnId).EditStyle      = CLng(xDBResult.RecordTbl(3, xIdx))
            apLayoutInfoDict(xstrColumnId).RoundingMethod = CLng(xDBResult.RecordTbl(4, xIdx))
            apLayoutInfoDict(xstrColumnId).RoundingDigit  = CLng(xDBResult.RecordTbl(5, xIdx))
            apLayoutInfoDict(xstrColumnId).OutputFormat   = CLng(xDBResult.RecordTbl(6, xIdx))
            apLayoutInfoDict(xstrColumnId).HideFlag       = CBool(xDBResult.RecordTbl(7, xIdx))
            apLayoutInfoDict(xstrColumnId).HideFromTenpo  = CBool(xDBResult.RecordTbl(8, xIdx))
            apLayoutInfoDict(xstrColumnId).HideIfNoInput  = CBool(xDBResult.RecordTbl(9, xIdx))
            apLayoutInfoDict(xstrColumnId).InputValue     = CStr(xDBResult.RecordTbl(10, xIdx))
            apLayoutInfoDict(xstrColumnId).ContentsKubun  = CLng(xDBResult.RecordTbl(11, xIdx))
            apLayoutInfoDict(xstrColumnId).Source         = CStr(xDBResult.RecordTbl(12, xIdx))
            apLayoutInfoDict(xstrColumnId).MaxByteLength  = CLng(xDBResult.RecordTbl(13, xIdx))
            
            If apLayoutInfoDict(xstrColumnId).ContentsKubun = 7 Then
                xExistsKubun7 = True
            End If
            
            If apLayoutInfoDict(xstrColumnId).ContentsId = "R02_02c" Then
                '出来上がり数量の取得
                apcurCreateAmount = cfTryCCur(apLayoutInfoDict(xstrColumnId).InputValue, apcurCreateAmount)
            End If
            
            'Call csWriteDebugLog("afGetLayoutInfo(pdfAjax.asp)", "帳票項目ID＝[" & xstrColumnId & "]は、RoundingMethod＝" & apLayoutInfoDict(xstrColumnId).RoundingMethod)
            'Call csWriteDebugLog("afGetLayoutInfo(pdfAjax.asp)", "帳票項目ID＝[" & xstrColumnId & "]は、RoundingDigit＝" & apLayoutInfoDict(xstrColumnId).RoundingDigit)
            'Call csWriteDebugLog("afGetLayoutInfo(pdfAjax.asp)", "帳票項目ID＝[" & xstrColumnId & "]は、InputValue＝" & apLayoutInfoDict(xstrColumnId).InputValue)
            'Call csWriteDebugLog("afGetLayoutInfo(pdfAjax.asp)", "帳票項目ID＝[" & xstrColumnId & "]は、IsDisplay＝" & apLayoutInfoDict(xstrColumnId).IsDisplay)
        Next
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NG
        Call csOutputSqlLogError_Param("afGetLayoutInfo(pdfAjax.asp):SQL_DATA_NONE", xSql, xParameterList)
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()
    
    If xExistsKubun7 Then
        '表示内容区分=7に対して入力元を元に入力値を置き換え
        
        'SQL文([C_調理工程表]の情報取得)
        xSql = ""
        xSql = xSql & "SELECT"
        xSql = xSql & " [調理工程区分]"
        xSql = xSql & ",[企業CD]"
        xSql = xSql & ",[業態CD]"
        xSql = xSql & ",[店舗CD]"
        xSql = xSql & ",[ﾒﾆｭｰCD]"
        xSql = xSql & ",[新旧区分]"
        xSql = xSql & " FROM [C_調理工程表] WITH(NOLOCK)"
        xSql = xSql & " WHERE [調理工程表ID] = ?"
        Call xParameterList.AddNumeric(apstrKouteihyoId, 32, 0)     '調理工程表ID:Numeric(32, 0)
        
        Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetLayoutInfo(pdfAjax.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS
            aplngChouriKouteiKubun = CLng(xDBResult.RecordTbl(0, 0))
            aplngKigyoCode         = CLng(xDBResult.RecordTbl(1, 0))
            aplngGyotaiode         = CLng(xDBResult.RecordTbl(2, 0))
            aplngTenpoCode         = CLng(xDBResult.RecordTbl(3, 0))
            apstrMenuCode          = CStr(xDBResult.RecordTbl(4, 0))
            aplngNewOrOldKubun     = CLng(xDBResult.RecordTbl(5, 0))
            If aplngTenpoCode > 0 Then
                aplngChouriKouteiKubun = P_CON_CHOURI_KBN_TENPO
            Else
                If aplngGyotaiode > 0 Then
                    aplngChouriKouteiKubun = P_CON_CHOURI_KBN_GYOTAI
                Else
                    aplngChouriKouteiKubun = P_CON_CHOURI_KBN_HANSEIHIN
                End If
            End If
        Case Else
            'SQL_NG, SQL_DATA_NONE
            If xDBResult.IsSystemRetryPossible() Then
                aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                aplngResultCode = G_CON_RESULT_CODE_NG
            End If
            Set xParameterList = Nothing
            Exit Function
        End Select
        xParameterList.Clear()
        
        'SQL文(現在のメニュー情報取得)
        xLayoutKeys = apLayoutInfoDict.Keys
        xIsFirst = True
        xSql = ""
        xSql = xSql & "SELECT"
        For xIdx = 0 To apLayoutInfoDict.Count - 1
            xstrColumnId = xLayoutKeys(xIdx)
            If apLayoutInfoDict(xstrColumnId).ContentsKubun = 7 Then
                If xIsFirst Then
                    xSql = xSql & " "
                    xIsFirst = False
                Else
                    xSql = xSql & ","
                End If
                xSql = xSql & apLayoutInfoDict(xstrColumnId).Source
            End If
        Next
        Select Case aplngChouriKouteiKubun
        Case P_CON_CHOURI_KBN_HANSEIHIN '半製品食材
            xSql = xSql & " FROM [VC_調理工程_メニュー_半製品] AS VC_調理工程_メニュー"
            xSql = xSql & " WHERE [新旧区分] = ?"
            xSql = xSql & " AND [企業CD] = ?"
            xSql = xSql & " AND [企業食材CD] = ?"
            Call xParameterList.AddNumeric(aplngNewOrOldKubun, 1, 0)    '新旧区分, numeric(1, 0)
            Call xParameterList.AddNumeric(aplngKigyoCode, 8, 0)        '企業CD, numeric(8, 0)
            Call xParameterList.AddVarchar(apstrMenuCode, 13)           '企業食材CD, varchar(13)
        Case P_CON_CHOURI_KBN_GYOTAI '業態メニュー
            xSql = xSql & " FROM [VC_調理工程_メニュー_業態メニュー] AS VC_調理工程_メニュー"
            xSql = xSql & " WHERE [新旧区分] = ?"
            xSql = xSql & " AND [企業CD] = ?"
            xSql = xSql & " AND [業態CD] = ?"
            xSql = xSql & " AND [メニューCD] = ?"
            Call xParameterList.AddNumeric(aplngNewOrOldKubun, 1, 0)    '新旧区分, numeric(1, 0)
            Call xParameterList.AddNumeric(aplngKigyoCode, 8, 0)        '企業CD, numeric(8, 0)
            Call xParameterList.AddNumeric(aplngGyotaiode, 4, 0)        '業態CD, numeric(4, 0)
            Call xParameterList.AddVarchar(apstrMenuCode, 20)           'メニューCD, varchar(20)
        Case P_CON_CHOURI_KBN_TENPO '店舗メニュー
            xSql = xSql & " FROM [VC_調理工程_メニュー_店舗メニュー] AS VC_調理工程_メニュー"
            xSql = xSql & " WHERE [新旧区分] = ?"
            xSql = xSql & " AND [企業CD] = ?"
            xSql = xSql & " AND [店舗CD] = ?"
            xSql = xSql & " AND [メニューCD] = ?"
            Call xParameterList.AddNumeric(aplngNewOrOldKubun, 1, 0)    '新旧区分, numeric(1, 0)
            Call xParameterList.AddNumeric(aplngKigyoCode, 8, 0)        '企業CD, numeric(8, 0)
            Call xParameterList.AddNumeric(aplngTenpoCode, 4, 0)        '店舗CD, numeric(4, 0)
            Call xParameterList.AddVarchar(apstrMenuCode, 20)           'メニューCD, varchar(20)
        End Select
        
        Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetLayoutInfo(pdfAjax.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS
            xColIdx = 0
            For xIdx = 0 To apLayoutInfoDict.Count - 1
                xstrColumnId = xLayoutKeys(xIdx)
                If apLayoutInfoDict(xstrColumnId).ContentsKubun = 7 Then
                    apLayoutInfoDict(xstrColumnId).InputValue = cfTryCStr(xDBResult.RecordTbl(xColIdx, 0))
                    xColIdx = xColIdx + 1
                End If
            Next
        Case Else
            'SQL_NG, SQL_DATA_NONE
            If xDBResult.IsSystemRetryPossible() Then
                aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                aplngResultCode = G_CON_RESULT_CODE_NG
            End If
            Set xParameterList = Nothing
            Exit Function
        End Select
    End If

    xParameterList.Clear()
        
    If apstrProcId = "tcf080" Then
        '原価を税抜・税込計算する
        xSql = ""
        xSql = xSql & "SELECT"
        xSql = xSql & "     (CASE"
        xSql = xSql & "         WHEN 調理工程.[業態CD] > 0 AND 調理工程.[店舗CD] = 0"
        xSql = xSql & "         THEN " & afGetGenkaCalculationSQL(xParameterList,"メニューマスタ.[消費税区分]","メニューマスタ.[新消費税区分]","メニューマスタ.[消費税率]","メニューマスタ.[新消費税率]")
        xSql = xSql & "         WHEN 調理工程.[業態CD] = 0 AND 調理工程.[店舗CD] > 0"
        xSql = xSql & "         THEN " & afGetGenkaCalculationSQL(xParameterList,"店舗メニューマスタ.[消費税区分]","店舗メニューマスタ.[新消費税区分]","店舗メニューマスタ.[消費税率]","店舗メニューマスタ.[新消費税率]")
        xSql = xSql & "         ELSE ? "
        Call xParameterList.AddNumeric(apLayoutInfoDict("R03_02").InputValue, 16,2)
        xSql = xSql & "      END)"
        If apstrKouteihyoId > "" Then
            xSql = xSql & " FROM [C_調理工程表] AS 調理工程 WITH(NOLOCK)"
        Else
            xSql = xSql & " FROM [C_履歴_調理工程表] AS 調理工程 WITH(NOLOCK)"
        End If
        xSql = xSql & " LEFT JOIN ( "
        xSql = xSql & "     SELECT  "
        xSql = xSql & "        [企業CD]"
        xSql = xSql & "      , [業態CD]"
        xSql = xSql & "      , [ﾒﾆｭｰCD]"
        xSql = xSql & "      , [消費税区分]"
        xSql = xSql & "      , (" & afGetZeiritsuSQL("[消費税率区分]") & ") AS 消費税率 "
        xSql = xSql & "      , [新消費税区分]"
        xSql = xSql & "      , (" & afGetZeiritsuSQL("[新消費税率区分]") & ") AS 新消費税率 "
        xSql = xSql & "     FROM [M_ﾒﾆｭｰ] WITH(NOLOCK) "
        xSql = xSql & "     INNER JOIN [M_ｺﾝﾄﾛｰﾙ] WITH(NOLOCK) "
        xSql = xSql & "     ON [M_ｺﾝﾄﾛｰﾙ].[ID] = 1 "
        xSql = xSql & " ) AS メニューマスタ"
        xSql = xSql & " ON  調理工程.[企業CD] = メニューマスタ.[企業CD] "
        xSql = xSql & " AND 調理工程.[業態CD] = メニューマスタ.[業態CD] "
        xSql = xSql & " AND 調理工程.[ﾒﾆｭｰCD] = メニューマスタ.[ﾒﾆｭｰCD] "
        xSql = xSql & " LEFT JOIN ( "
        xSql = xSql & "     SELECT  "
        xSql = xSql & "        [企業CD]"
        xSql = xSql & "      , [店舗CD]"
        xSql = xSql & "      , [ﾒﾆｭｰCD]"
        xSql = xSql & "      , [消費税区分]"
        xSql = xSql & "      , (" & afGetZeiritsuSQL("[消費税率区分]") & ") AS 消費税率 "
        xSql = xSql & "      , [新消費税区分]"
        xSql = xSql & "      , (" & afGetZeiritsuSQL("[新消費税率区分]") & ") AS 新消費税率 "
        xSql = xSql & "     FROM [M_店舗ﾒﾆｭｰ] WITH(NOLOCK) "
        xSql = xSql & "     INNER JOIN [M_ｺﾝﾄﾛｰﾙ] WITH(NOLOCK) "
        xSql = xSql & "     ON [M_ｺﾝﾄﾛｰﾙ].[ID] = 1 "
        xSql = xSql & " ) AS 店舗メニューマスタ"
        xSql = xSql & " ON  調理工程.[企業CD] = 店舗メニューマスタ.[企業CD] "
        xSql = xSql & " AND 調理工程.[店舗CD] = 店舗メニューマスタ.[店舗CD] "
        xSql = xSql & " AND 調理工程.[ﾒﾆｭｰCD] = 店舗メニューマスタ.[ﾒﾆｭｰCD] "
        If apstrKouteihyoId > "" Then
            xSql = xSql & " WHERE 調理工程.[調理工程表ID] = ?"
            Call xParameterList.AddNumeric(apstrKouteihyoId, 32, 0)     '調理工程表ID:Numeric(32, 0)
        Else
            xSql = xSql & " WHERE 調理工程.[調理工程表履歴ID] = ?"
            Call xParameterList.AddNumeric(apstrKouteiHistId, 32, 0)    '調理工程表履歴ID:Numeric(32, 0)
        End If
        
        Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetLayoutInfo(pdfAjax.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS
            apLayoutInfoDict("R03_02").InputValue = cfTryCStr(xDBResult.RecordTbl(0, 0))
        Case Else
            'SQL_NG, SQL_DATA_NONE
            If xDBResult.IsSystemRetryPossible() Then
                aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                aplngResultCode = G_CON_RESULT_CODE_NG
            End If
            Set xParameterList = Nothing
            Exit Function
        End Select
        xParameterList.Clear()
    End If


    Set xParameterList = Nothing
    
    afGetLayoutInfo = True
    
End Function


Function afCreateWork_Temporary()
'************************************************************************
'*  関数名      : Function afCreateWork_Temporary()
'*  機能概要    : 中間テーブル[WC_調理工程帳票出力]作成
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 17.1.12  No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'*              : Rev 19.1.25 No.18_058 食の安心の改善要件(s-902) ｱﾚﾙｹﾞﾝ情報に[*:後日登録]追加 by 酒匂
'*              : Rev 23.4.12  V2A9-98 食の安心情報サービス　リニューアル（s-1162） by 白水
'*              : Rev 25.1.22  V2A9-1156 食の安心情報サービス機能拡張の件（s-1371） by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afCreateWork_Temporary = False
    
    Set xParameterList = New ParameterList
    'SQL文(中間テーブル[WC_調理工程帳票出力]作成)
    xSql = ""
    xSql = xSql & "INSERT INTO [WC_調理工程帳票出力] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[改ページkey]"
    xSql = xSql & ",[業態CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[ﾒﾆｭｰCD]"
    xSql = xSql & ",[R00_00_label]"
    xSql = xSql & ",[R00_01_label]"
    xSql = xSql & ",[R00_01]"
    xSql = xSql & ",[R00_02]"
    xSql = xSql & ",[R01_01_display]"
    xSql = xSql & ",[R01_02_display]"
    xSql = xSql & ",[R01_03_display]"
    xSql = xSql & ",[R01_04_display]"
    xSql = xSql & ",[R01_05_display]"
    xSql = xSql & ",[R01_06_display]"
    xSql = xSql & ",[R01_01_label]"
    xSql = xSql & ",[R01_02_label]"
    xSql = xSql & ",[R01_03_label]"
    xSql = xSql & ",[R01_04_label]"
    xSql = xSql & ",[R01_05_label]"
    xSql = xSql & ",[R01_06_label]"
    xSql = xSql & ",[R01_06]"
    xSql = xSql & ",[R01_06_editStyle]"
    xSql = xSql & ",[R02_01_label]"
    xSql = xSql & ",[R02_02_label]"
    xSql = xSql & ",[R02_03_label]"
    xSql = xSql & ",[R02_04_label]"
    xSql = xSql & ",[R02_05_label]"
    xSql = xSql & ",[R02_06_label]"
    xSql = xSql & ",[R02_07_label]"
    xSql = xSql & ",[R02_08_label]"
    xSql = xSql & ",[R02_09_label]"
    xSql = xSql & ",[R02_01]"
    xSql = xSql & ",[R02_02]"
    xSql = xSql & ",[R02_03]"
    xSql = xSql & ",[R02_04]"
    xSql = xSql & ",[R02_05]"
    xSql = xSql & ",[R02_06]"
    xSql = xSql & ",[R02_07]"
    xSql = xSql & ",[R02_08]"
    xSql = xSql & ",[R02_09]"
    xSql = xSql & ",[R02_02_editStyle]"
    xSql = xSql & ",[R02_03_editStyle]"
    xSql = xSql & ",[R02_04_editStyle]"
    xSql = xSql & ",[R02_05_editStyle]"
    xSql = xSql & ",[R02_06_editStyle]"
    xSql = xSql & ",[R02_07_editStyle]"
    xSql = xSql & ",[R03_01_label]"
    xSql = xSql & ",[R03_02_label]"
    xSql = xSql & ",[R03_03_label]"
    xSql = xSql & ",[R03_01]"
    xSql = xSql & ",[R03_02]"
    xSql = xSql & ",[R03_03]"
    xSql = xSql & ",[R03_01_editStyle]"
    xSql = xSql & ",[R03_02_editStyle]"
    xSql = xSql & ",[R03_03_editStyle]"
    xSql = xSql & ",[R04_01_label]"
    xSql = xSql & ",[R04_02_label]"
    xSql = xSql & ",[R04_03_label]"
    xSql = xSql & ",[R04_01]"
    xSql = xSql & ",[R04_02]"
    xSql = xSql & ",[R04_03]"
    xSql = xSql & ",[R04_01_editStyle]"
    xSql = xSql & ",[R04_02_editStyle]"
    xSql = xSql & ",[R04_03_editStyle]"
    xSql = xSql & ",[R05_00_label]"
    xSql = xSql & ",[R05_01_label]"
    xSql = xSql & ",[R05_02_label]"
    xSql = xSql & ",[R05_03_label]"
    xSql = xSql & ",[R05_04_label]"
    xSql = xSql & ",[R05_05_label]"
    xSql = xSql & ",[R05_06_label]"
    xSql = xSql & ",[R05_07_label]"
    xSql = xSql & ",[R05_08_label]"
    xSql = xSql & ",[R07_00_label]"
    xSql = xSql & ",[R08_01_label]"
    xSql = xSql & ",[R08_01]"
    xSql = xSql & ",[R10_01_label]"
    xSql = xSql & ",[R10_01]"
    xSql = xSql & ",[R11_A00_label]"
    xSql = xSql & ",[R11_A01_label]"
    xSql = xSql & ",[R11_A02_label]"
    xSql = xSql & ",[R11_A15_label]"
    xSql = xSql & ",[R11_A03_label]"
    xSql = xSql & ",[R11_A04_label]"
    xSql = xSql & ",[R11_A05_label]"
    xSql = xSql & ",[R11_A06_label]"
    xSql = xSql & ",[R11_A07_label]"
    xSql = xSql & ",[R11_A08_label]"
    xSql = xSql & ",[R11_A09_label]"
    xSql = xSql & ",[R11_A10_label]"
    xSql = xSql & ",[R11_A11_label]"
    xSql = xSql & ",[R11_A12_label]"
    xSql = xSql & ",[R11_A13_label]"
    xSql = xSql & ",[R11_A14_label]"
    xSql = xSql & ",[R11_A16_label]"
    xSql = xSql & ",[R11_A17_label]"
    xSql = xSql & ",[R11_A18_label]"
    xSql = xSql & ",[R11_A19_label]"
    xSql = xSql & ",[R11_A20_label]"
    xSql = xSql & ",[R11_A21_label]"
    xSql = xSql & ",[R11_A22_label]"
    xSql = xSql & ",[R11_A23_label]"
    xSql = xSql & ",[R11_A24_label]"
    xSql = xSql & ",[R11_A25_label]"
    xSql = xSql & ",[R11_A26_label]"
    xSql = xSql & ",[R11_A27_label]"
    xSql = xSql & ",[R11_A28_label]"
    xSql = xSql & ",[R11_A29_label]"
    xSql = xSql & ",[R11_A30_label]"
    xSql = xSql & ",[R11_A99_label]"
    xSql = xSql & ",[R11_N00_label]"
    xSql = xSql & ",[R11_N01_label]"
    xSql = xSql & ",[R11_N02_label]"
    xSql = xSql & ",[R11_N03_label]"
    xSql = xSql & ",[R11_N04_label]"
    xSql = xSql & ",[R11_N05_label]"
    xSql = xSql & ",[R11_N06_label]"
    xSql = xSql & ",[R11_N11_label]"
    xSql = xSql & ",[R11_N12_label]"
    xSql = xSql & ",[R11_N13_label]"
    xSql = xSql & ",[R11_N14_label]"
    xSql = xSql & ",[R11_N15_label]"
    xSql = xSql & ",[R11_N16_label]"
    xSql = xSql & ",[R11_A01]"
    xSql = xSql & ",[R11_A02]"
    xSql = xSql & ",[R11_A15]"
    xSql = xSql & ",[R11_A03]"
    xSql = xSql & ",[R11_A04]"
    xSql = xSql & ",[R11_A05]"
    xSql = xSql & ",[R11_A06]"
    xSql = xSql & ",[R11_A07]"
    xSql = xSql & ",[R11_A08]"
    xSql = xSql & ",[R11_A09]"
    xSql = xSql & ",[R11_A10]"
    xSql = xSql & ",[R11_A11]"
    xSql = xSql & ",[R11_A12]"
    xSql = xSql & ",[R11_A13]"
    xSql = xSql & ",[R11_A14]"
    xSql = xSql & ",[R11_A16]"
    xSql = xSql & ",[R11_A17]"
    xSql = xSql & ",[R11_A18]"
    xSql = xSql & ",[R11_A19]"
    xSql = xSql & ",[R11_A20]"
    xSql = xSql & ",[R11_A21]"
    xSql = xSql & ",[R11_A22]"
    xSql = xSql & ",[R11_A23]"
    xSql = xSql & ",[R11_A24]"
    xSql = xSql & ",[R11_A25]"
    xSql = xSql & ",[R11_A26]"
    xSql = xSql & ",[R11_A27]"
    xSql = xSql & ",[R11_A28]"
    xSql = xSql & ",[R11_A29]"
    xSql = xSql & ",[R11_A30]"
    xSql = xSql & ",[R11_N01]"
    xSql = xSql & ",[R11_N02]"
    xSql = xSql & ",[R11_N03]"
    xSql = xSql & ",[R11_N04]"
    xSql = xSql & ",[R11_N05]"
    xSql = xSql & ",[R11_N06]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " ? AS SESSIONID"
    xSql = xSql & ",? AS 作成日時"
    xSql = xSql & ",? AS サーバー名"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    Select Case apstrProcId
    Case "tmfk80"
        xSql = xSql & ",0 AS 改ページkey"
        xSql = xSql & ",0 AS 業態CD"
        xSql = xSql & ",0 AS 店舗CD"
        xSql = xSql & ",'' AS ﾒﾆｭｰCD"
    Case "tcf080"
        If apstrKouteihyoId > "" Then
            xSql = xSql & ",調理工程.[調理工程表ID] AS 改ページkey"
        End If
        If apstrKouteiHistId > "" Then
            xSql = xSql & ",調理工程.[調理工程表履歴ID] AS 改ページkey"
        End If
        xSql = xSql & ",調理工程.[業態CD]"
        xSql = xSql & ",調理工程.[店舗CD]"
        xSql = xSql & ",調理工程.[ﾒﾆｭｰCD]"
    Case "tcf090"
        xSql = xSql & ",0 AS 改ページkey"
        xSql = xSql & ",0 AS 業態CD"
        xSql = xSql & ",0 AS 店舗CD"
        xSql = xSql & ",'' AS ﾒﾆｭｰCD"
    End Select
    
    '○R00系
    '<R00_00_label, varchar(40),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R00_00").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R00_00").IsDisplay Then Call xParameterList.AddVarchar(apLayoutInfoDict("R00_00").ColumnLabel, 40)
    '<R00_01_label, varchar(40),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R00_01").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R00_01").IsDisplay Then Call xParameterList.AddVarchar(apLayoutInfoDict("R00_01").ColumnLabel, 40)
    '<R00_01, varchar(20),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R00_01").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R00_01").IsDisplay Then Call xParameterList.AddVarchar(apLayoutInfoDict("R00_01").OutputValue, 40)
    '<R00_02, varchar(70),> →メニューCD+メニュー名称固定
    Select Case apstrProcId
    Case "tmfk80"
        xSql = xSql & ",'' AS R00_02"
    Case "tcf080", "tcf090"
        xSql = xSql & ",調理工程.[ﾒﾆｭｰCD]"
        xSql = xSql & "+ISNULL(CASE"
        xSql = xSql & " WHEN 調理工程.[業態CD] > 0 AND 調理工程.[店舗CD] = 0"
        xSql = xSql & " THEN 業態メニュー.[メニュー名称]"
        xSql = xSql & " WHEN 調理工程.[業態CD] = 0 AND 調理工程.[店舗CD] > 0"
        xSql = xSql & " THEN 店舗メニュー.[メニュー名称]"
        xSql = xSql & " ELSE 半製品.[メニュー名称]"
        xSql = xSql & " END,'')"
    End Select
    
    '○R01系
    '<R01_01_display, bit,>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R01_01").IsDisplay, "1", "NULL")
    '<R01_02_display, bit,>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R01_02").IsDisplay, "1", "NULL")
    '<R01_03_display, bit,>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R01_03").IsDisplay, "1", "NULL")
    '<R01_04_display, bit,>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R01_04").IsDisplay, "1", "NULL")
    '<R01_05_display, bit,>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R01_05").IsDisplay, "1", "NULL")
    '<R01_06_display, bit,>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R01_06").IsDisplay, "1", "NULL")
    '<R01_01_label, varchar(10),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R01_01").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R01_01").IsDisplay Then Call xParameterList.AddVarchar(apLayoutInfoDict("R01_01").ColumnLabel, 10)
    '<R01_02_label, varchar(10),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R01_02").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R01_02").IsDisplay Then Call xParameterList.AddVarchar(apLayoutInfoDict("R01_02").ColumnLabel, 10)
    '<R01_03_label, varchar(10),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R01_03").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R01_03").IsDisplay Then Call xParameterList.AddVarchar(apLayoutInfoDict("R01_03").ColumnLabel, 10)
    '<R01_04_label, varchar(10),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R01_04").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R01_04").IsDisplay Then Call xParameterList.AddVarchar(apLayoutInfoDict("R01_04").ColumnLabel, 10)
    '<R01_05_label, varchar(10),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R01_05").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R01_05").IsDisplay Then Call xParameterList.AddVarchar(apLayoutInfoDict("R01_05").ColumnLabel, 10)
    '<R01_06_label, varchar(10),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R01_06").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R01_06").IsDisplay Then Call xParameterList.AddVarchar(apLayoutInfoDict("R01_06").ColumnLabel, 10)
    '<R01_06, varchar(30),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R01_06").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R01_06").IsDisplay Then Call xParameterList.AddVarchar(apLayoutInfoDict("R01_06").OutputValue, 30)
    '<R01_06_editStyle, numeric(1,0),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R01_06").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R01_06").IsDisplay Then Call xParameterList.AddNumeric(apLayoutInfoDict("R01_06").EditStyle, 1, 0)
    
    '○R02系
    '<R02_01_label, varchar(20),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R02_01").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R02_01").IsDisplay Then Call xParameterList.AddVarchar(apLayoutInfoDict("R02_01").ColumnLabel, 20)
    '<R02_02_label, varchar(15),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R02_02").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R02_02").IsDisplay Then Call xParameterList.AddVarchar(apLayoutInfoDict("R02_02").ColumnLabel, 15)
    '<R02_03_label, varchar(15),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R02_03").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R02_03").IsDisplay Then Call xParameterList.AddVarchar(apLayoutInfoDict("R02_03").ColumnLabel, 15)
    '<R02_04_label, varchar(15),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R02_04").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R02_04").IsDisplay Then Call xParameterList.AddVarchar(apLayoutInfoDict("R02_04").ColumnLabel, 15)
    '<R02_05_label, varchar(15),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R02_05").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R02_05").IsDisplay Then Call xParameterList.AddVarchar(apLayoutInfoDict("R02_05").ColumnLabel, 15)
    '<R02_06_label, varchar(15),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R02_06").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R02_06").IsDisplay Then Call xParameterList.AddVarchar(apLayoutInfoDict("R02_06").ColumnLabel, 15)
    '<R02_07_label, varchar(15),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R02_07").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R02_07").IsDisplay Then Call xParameterList.AddVarchar(apLayoutInfoDict("R02_07").ColumnLabel, 15)
    '<R02_08_label, varchar(15),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R02_08").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R02_08").IsDisplay Then Call xParameterList.AddVarchar(apLayoutInfoDict("R02_08").ColumnLabel, 15)
    '<R02_09_label, varchar(15),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R02_09").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R02_09").IsDisplay Then Call xParameterList.AddVarchar(apLayoutInfoDict("R02_09").ColumnLabel, 15)
    '<R02_01, varchar(200),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R02_01").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R02_01").IsDisplay Then Call xParameterList.AddVarchar(apLayoutInfoDict("R02_01").OutputValue, 200)
    '<R02_02, varchar(20),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R02_02").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R02_02").IsDisplay Then Call xParameterList.AddVarchar(apLayoutInfoDict("R02_02").OutputValue, 20)
    '<R02_03, varchar(20),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R02_03").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R02_03").IsDisplay Then Call xParameterList.AddVarchar(apLayoutInfoDict("R02_03").OutputValue, 20)
    '<R02_04, varchar(20),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R02_04").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R02_04").IsDisplay Then Call xParameterList.AddVarchar(apLayoutInfoDict("R02_04").OutputValue, 20)
    '<R02_05, varchar(20),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R02_05").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R02_05").IsDisplay Then Call xParameterList.AddVarchar(apLayoutInfoDict("R02_05").OutputValue, 20)
    '<R02_06, varchar(20),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R02_06").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R02_06").IsDisplay Then Call xParameterList.AddVarchar(apLayoutInfoDict("R02_06").OutputValue, 20)
    '<R02_07, varchar(20),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R02_07").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R02_07").IsDisplay Then Call xParameterList.AddVarchar(apLayoutInfoDict("R02_07").OutputValue, 20)
    '<R02_08, varchar(100),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R02_08").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R02_08").IsDisplay Then Call xParameterList.AddVarchar(apLayoutInfoDict("R02_08").OutputValue, 100)
    '<R02_09, varchar(470),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R02_09").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R02_09").IsDisplay Then Call xParameterList.AddVarchar(apLayoutInfoDict("R02_09").OutputValue, 470)
    '<R02_02_editStyle, numeric(1,0),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R02_02").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R02_02").IsDisplay Then Call xParameterList.AddNumeric(apLayoutInfoDict("R02_02").EditStyle, 1, 0)
    '<R02_03_editStyle, numeric(1,0),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R02_03").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R02_03").IsDisplay Then Call xParameterList.AddNumeric(apLayoutInfoDict("R02_03").EditStyle, 1, 0)
    '<R02_04_editStyle, numeric(1,0),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R02_04").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R02_04").IsDisplay Then Call xParameterList.AddNumeric(apLayoutInfoDict("R02_04").EditStyle, 1, 0)
    '<R02_05_editStyle, numeric(1,0),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R02_05").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R02_05").IsDisplay Then Call xParameterList.AddNumeric(apLayoutInfoDict("R02_05").EditStyle, 1, 0)
    '<R02_06_editStyle, numeric(1,0),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R02_06").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R02_06").IsDisplay Then Call xParameterList.AddNumeric(apLayoutInfoDict("R02_06").EditStyle, 1, 0)
    '<R02_07_editStyle, numeric(1,0),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R02_07").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R02_07").IsDisplay Then Call xParameterList.AddNumeric(apLayoutInfoDict("R02_07").EditStyle, 1, 0)
    
    '○R03系
    '<R03_01_label, varchar(22),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R03_01").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R03_01").IsDisplay Then Call xParameterList.AddVarchar(apLayoutInfoDict("R03_01").ColumnLabel, 22)
    '<R03_02_label, varchar(22),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R03_02").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R03_02").IsDisplay Then Call xParameterList.AddVarchar(apLayoutInfoDict("R03_02").ColumnLabel, 22)
    '<R03_03_label, varchar(22),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R03_03").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R03_03").IsDisplay Then Call xParameterList.AddVarchar(apLayoutInfoDict("R03_03").ColumnLabel, 22)
    '<R03_01, varchar(16),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R03_01").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R03_01").IsDisplay Then Call xParameterList.AddVarchar(apLayoutInfoDict("R03_01").OutputValue, 16)
    '<R03_02, varchar(16),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R03_02").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R03_02").IsDisplay Then Call xParameterList.AddVarchar(apLayoutInfoDict("R03_02").OutputValue, 16)
    '<R03_03, varchar(16),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R03_03").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R03_03").IsDisplay Then Call xParameterList.AddVarchar(apLayoutInfoDict("R03_03").OutputValue, 16)
    '<R03_01_editStyle, numeric(1,0),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R03_01").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R03_01").IsDisplay Then Call xParameterList.AddNumeric(apLayoutInfoDict("R03_01").EditStyle, 1, 0)
    '<R03_02_editStyle, numeric(1,0),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R03_02").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R03_02").IsDisplay Then Call xParameterList.AddNumeric(apLayoutInfoDict("R03_02").EditStyle, 1, 0)
    '<R03_03_editStyle, numeric(1,0),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R03_03").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R03_03").IsDisplay Then Call xParameterList.AddNumeric(apLayoutInfoDict("R03_03").EditStyle, 1, 0)
    
    '○R04系
    '<R04_01_label, varchar(22),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R04_01").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R04_01").IsDisplay Then Call xParameterList.AddVarchar(apLayoutInfoDict("R04_01").ColumnLabel, 22)
    '<R04_02_label, varchar(22),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R04_02").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R04_02").IsDisplay Then Call xParameterList.AddVarchar(apLayoutInfoDict("R04_02").ColumnLabel, 22)
    '<R04_03_label, varchar(22),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R04_03").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R04_03").IsDisplay Then Call xParameterList.AddVarchar(apLayoutInfoDict("R04_03").ColumnLabel, 22)
    '<R04_01, varchar(16),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R04_01").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R04_01").IsDisplay Then Call xParameterList.AddVarchar(apLayoutInfoDict("R04_01").OutputValue, 16)
    '<R04_02, varchar(16),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R04_02").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R04_02").IsDisplay Then Call xParameterList.AddVarchar(apLayoutInfoDict("R04_02").OutputValue, 16)
    '<R04_03, varchar(16),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R04_03").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R04_03").IsDisplay Then Call xParameterList.AddVarchar(apLayoutInfoDict("R04_03").OutputValue, 16)
    '<R04_01_editStyle, numeric(1,0),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R04_01").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R04_01").IsDisplay Then Call xParameterList.AddNumeric(apLayoutInfoDict("R04_01").EditStyle, 1, 0)
    '<R04_02_editStyle, numeric(1,0),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R04_02").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R04_02").IsDisplay Then Call xParameterList.AddNumeric(apLayoutInfoDict("R04_02").EditStyle, 1, 0)
    '<R04_03_editStyle, numeric(1,0),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R04_03").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R04_03").IsDisplay Then Call xParameterList.AddNumeric(apLayoutInfoDict("R04_03").EditStyle, 1, 0)
    
    '○R05系（※R05_01_label～R05_08_labelはラベル情報がR06系に入ってる）
    '<R05_00_label, varchar(30),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R05_00").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R05_00").IsDisplay Then Call xParameterList.AddVarchar(apLayoutInfoDict("R05_00").ColumnLabel, 30)
    '<R05_01_label, varchar(16),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R06_01").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R06_01").IsDisplay Then Call xParameterList.AddVarchar(apLayoutInfoDict("R06_01").ColumnLabel, 16)
    '<R05_02_label, varchar(26),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R06_02").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R06_02").IsDisplay Then Call xParameterList.AddVarchar(apLayoutInfoDict("R06_02").ColumnLabel, 26)
    '<R05_03_label, varchar(18),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R06_03").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R06_03").IsDisplay Then Call xParameterList.AddVarchar(apLayoutInfoDict("R06_03").ColumnLabel, 18)
    '<R05_04_label, varchar(10),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R06_04").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R06_04").IsDisplay Then Call xParameterList.AddVarchar(apLayoutInfoDict("R06_04").ColumnLabel, 10)
    '<R05_05_label, varchar(6),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R06_05").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R06_05").IsDisplay Then Call xParameterList.AddVarchar(apLayoutInfoDict("R06_05").ColumnLabel, 6)
    '<R05_06_label, varchar(10),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R06_06").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R06_06").IsDisplay Then Call xParameterList.AddVarchar(apLayoutInfoDict("R06_06").ColumnLabel, 10)
    '<R05_07_label, varchar(12),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R06_07").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R06_07").IsDisplay Then Call xParameterList.AddVarchar(apLayoutInfoDict("R06_07").ColumnLabel, 12)
    '<R05_08_label, varchar(22),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R06_08").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R06_08").IsDisplay Then Call xParameterList.AddVarchar(apLayoutInfoDict("R06_08").ColumnLabel, 22)
    
    '○R07～R08
    '<R07_00_label, varchar(30),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R07_00").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R07_00").IsDisplay Then Call xParameterList.AddVarchar(apLayoutInfoDict("R07_00").ColumnLabel, 30)
    '<R08_01_label, varchar(23),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R08_01").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R08_01").IsDisplay Then Call xParameterList.AddVarchar(apLayoutInfoDict("R08_01").ColumnLabel, 23)
    '<R08_01, varchar(270),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R08_01").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R08_01").IsDisplay Then Call xParameterList.AddVarchar(apLayoutInfoDict("R08_01").OutputValue, 270)
    
    '○R10系
    '<R10_01_label, varchar(23),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R10_01").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R10_01").IsDisplay Then Call xParameterList.AddVarchar(apLayoutInfoDict("R10_01").ColumnLabel, 23)
    '<R10_01, varchar(270),>
    xSql = xSql & "," & cfIIf(apLayoutInfoDict("R10_01").IsDisplay, "?", "NULL")
    If apLayoutInfoDict("R10_01").IsDisplay Then Call xParameterList.AddVarchar(apLayoutInfoDict("R10_01").OutputValue, 270)
    
    '○R11系
    If apLayoutInfoDict("R11_A00").IsDisplay Then
        '<R11_A00_label, varchar(23),>
        xSql = xSql & ",?"
        Call xParameterList.AddVarchar(apLayoutInfoDict("R11_A00").ColumnLabel, 23)
        
        'R11_A01_label～R11_A07_label,R11_A15_label, varchar(8)・・・（８大アレルゲン）
        xSql = xSql & ",'えび'"     'A01
        xSql = xSql & ",'かに'"     'A02
        xSql = xSql & ",'くるみ'"   'A15
        xSql = xSql & ",'小麦'"     'A03
        xSql = xSql & ",'そば'"     'A04
        xSql = xSql & ",'卵'"       'A05
        xSql = xSql & ",'乳'"       'A06
        xSql = xSql & ",'落花生'"   'A07
        
        Select Case apLayoutInfoDict("R11_A00").ContentsId
        Case "R11_A001"
            'R11_A08_label～R11_A30_label, varchar(8)・・・（アレルゲン29品目＋α）
            xSql = xSql & ",NULL"   'A08
            xSql = xSql & ",NULL"   'A09
            xSql = xSql & ",NULL"   'A10
            xSql = xSql & ",NULL"   'A11
            xSql = xSql & ",NULL"   'A12
            xSql = xSql & ",NULL"   'A13
            xSql = xSql & ",NULL"   'A14
            'xSql = xSql & ",NULL"   'A15の'くるみ'は８大アレルゲンへ移動
            xSql = xSql & ",NULL"   'A16
            xSql = xSql & ",NULL"   'A17
            xSql = xSql & ",NULL"   'A18
            xSql = xSql & ",NULL"   'A19
            xSql = xSql & ",NULL"   'A20
            xSql = xSql & ",NULL"   'A21
            xSql = xSql & ",NULL"   'A22
            xSql = xSql & ",NULL"   'A23
            xSql = xSql & ",NULL"   'A24
            xSql = xSql & ",NULL"   'A25
            xSql = xSql & ",NULL"   'A26
            xSql = xSql & ",NULL"   'A27
            xSql = xSql & ",NULL"   'A28
            xSql = xSql & ",NULL"   'A29
            xSql = xSql & ",NULL"   'A30
            
            '<R11_A99_label, varchar(50),>
            xSql = xSql & ",'※8品目　(○：含む、×：含まない、－：未入力、＊：後日登録)'"
        Case "R11_A002"
            'R11_A08_label～R11_A30_label, varchar(8)・・・（アレルゲン29品目＋α）
            xSql = xSql & ",'あわび'"   'A08
            xSql = xSql & ",'いか'"     'A09
            xSql = xSql & ",'いくら'"   'A10
            xSql = xSql & ",'オレンジ'" 'A11
            xSql = xSql & ",'ｶｼｭｰﾅｯﾂ'"  'A12
            xSql = xSql & ",'ｷｳｲﾌﾙｰﾂ'"  'A13
            xSql = xSql & ",'牛肉'"     'A14
            'xSql = xSql & ",'くるみ'"   'A15の'くるみ'は８大アレルゲンへ移動
            xSql = xSql & ",'ごま'"     'A16
            xSql = xSql & ",'さけ'"     'A17
            xSql = xSql & ",'さば'"     'A18
            xSql = xSql & ",'大豆'"     'A19
            xSql = xSql & ",'鶏肉'"     'A20
            xSql = xSql & ",'バナナ'"   'A21
            xSql = xSql & ",'豚肉'"     'A22
            xSql = xSql & ",'まつたけ'" 'A23
            xSql = xSql & ",'もも'"     'A24
            xSql = xSql & ",'やまいも'" 'A25
            xSql = xSql & ",'りんご'"   'A26
            xSql = xSql & ",'ゼラチン'" 'A27
            xSql = xSql & ",'魚介類'"   'A28
            xSql = xSql & ",'ｱｰﾓﾝﾄﾞ'"   'A29
            xSql = xSql & ",'ﾏｶﾀﾞﾐｱﾅｯﾂ'"'A30
            
            '<R11_A99_label, varchar(50),>
            xSql = xSql & ",'※29品目　(○：含む、×：含まない、－：未入力、＊：後日登録)'"
        End Select
    Else
        'R11_A00_label～R11_A99_label
        xSql = xSql & ",NULL"   'A00
        xSql = xSql & ",NULL"   'A01
        xSql = xSql & ",NULL"   'A02
        xSql = xSql & ",NULL"   'A15
        xSql = xSql & ",NULL"   'A03
        xSql = xSql & ",NULL"   'A04
        xSql = xSql & ",NULL"   'A05
        xSql = xSql & ",NULL"   'A06
        xSql = xSql & ",NULL"   'A07
        xSql = xSql & ",NULL"   'A08
        xSql = xSql & ",NULL"   'A09
        xSql = xSql & ",NULL"   'A10
        xSql = xSql & ",NULL"   'A11
        xSql = xSql & ",NULL"   'A12
        xSql = xSql & ",NULL"   'A13
        xSql = xSql & ",NULL"   'A14
        xSql = xSql & ",NULL"   'A16
        xSql = xSql & ",NULL"   'A17
        xSql = xSql & ",NULL"   'A18
        xSql = xSql & ",NULL"   'A19
        xSql = xSql & ",NULL"   'A20
        xSql = xSql & ",NULL"   'A21
        xSql = xSql & ",NULL"   'A22
        xSql = xSql & ",NULL"   'A23
        xSql = xSql & ",NULL"   'A24
        xSql = xSql & ",NULL"   'A25
        xSql = xSql & ",NULL"   'A26
        xSql = xSql & ",NULL"   'A27
        xSql = xSql & ",NULL"   'A28
        xSql = xSql & ",NULL"   'A29
        xSql = xSql & ",NULL"   'A30
        xSql = xSql & ",NULL"   'A99
    End If
    If apLayoutInfoDict("R11_N00").IsDisplay Then
        '<R11_N00_label, varchar(27),>
        xSql = xSql & ",?"
        Call xParameterList.AddVarchar(apLayoutInfoDict("R11_N00").ColumnLabel, 27)
        
        'R11_N01_label～R11_N06_label, varchar(10)・・・（栄養成分）
        xSql = xSql & ",'熱量'"         'N01
        xSql = xSql & ",'たんぱく質'"   'N02
        xSql = xSql & ",'脂質'"         'N03
        xSql = xSql & ",'炭水化物'"     'N04
        xSql = xSql & ",'ナトリウム'"   'N05
        xSql = xSql & ",'（食塩相当量'" 'N06
        
        'R11_N11_label～R11_N16_label, varchar(8)・・・（栄養成分の単位）
        xSql = xSql & ",'kcal'"         'N11
        xSql = xSql & ",'g'"            'N12
        xSql = xSql & ",'g'"            'N13
        xSql = xSql & ",'g'"            'N14
        xSql = xSql & ",'mg'"           'N15
        xSql = xSql & ",'g）'"          'N16
    Else
        'R11_N00_label～R11_N16_label
        xSql = xSql & ",NULL"   'N00
        xSql = xSql & ",NULL"   'N01
        xSql = xSql & ",NULL"   'N02
        xSql = xSql & ",NULL"   'N03
        xSql = xSql & ",NULL"   'N04
        xSql = xSql & ",NULL"   'N05
        xSql = xSql & ",NULL"   'N06
        xSql = xSql & ",NULL"   'N11
        xSql = xSql & ",NULL"   'N12
        xSql = xSql & ",NULL"   'N13
        xSql = xSql & ",NULL"   'N14
        xSql = xSql & ",NULL"   'N15
        xSql = xSql & ",NULL"   'N16
    End If
    If apLayoutInfoDict("R11_A00").IsDisplay Then
        'R11_A01～R11_A07,R11_A15, varchar(2)・・・（８大アレルゲン）
        xSql = xSql & ",?"
        Call xParameterList.AddVarchar(apLayoutInfoDict("R11_A01").OutputValue, 2)
        xSql = xSql & ",?"
        Call xParameterList.AddVarchar(apLayoutInfoDict("R11_A02").OutputValue, 2)
        xSql = xSql & ",?"
        Call xParameterList.AddVarchar(apLayoutInfoDict("R11_A15").OutputValue, 2)
        xSql = xSql & ",?"
        Call xParameterList.AddVarchar(apLayoutInfoDict("R11_A03").OutputValue, 2)
        xSql = xSql & ",?"
        Call xParameterList.AddVarchar(apLayoutInfoDict("R11_A04").OutputValue, 2)
        xSql = xSql & ",?"
        Call xParameterList.AddVarchar(apLayoutInfoDict("R11_A05").OutputValue, 2)
        xSql = xSql & ",?"
        Call xParameterList.AddVarchar(apLayoutInfoDict("R11_A06").OutputValue, 2)
        xSql = xSql & ",?"
        Call xParameterList.AddVarchar(apLayoutInfoDict("R11_A07").OutputValue, 2)
        
        Select Case apLayoutInfoDict("R11_A00").ContentsId
        Case "R11_A001"
            'R11_A08～R11_A30, varchar(2)・・・（アレルゲン29品目＋α）
            xSql = xSql & ",NULL"   'A08
            xSql = xSql & ",NULL"   'A09
            xSql = xSql & ",NULL"   'A10
            xSql = xSql & ",NULL"   'A11
            xSql = xSql & ",NULL"   'A12
            xSql = xSql & ",NULL"   'A13
            xSql = xSql & ",NULL"   'A14
            'xSql = xSql & ",NULL"   'A15の'くるみ'は８大アレルゲンへ移動
            xSql = xSql & ",NULL"   'A16
            xSql = xSql & ",NULL"   'A17
            xSql = xSql & ",NULL"   'A18
            xSql = xSql & ",NULL"   'A19
            xSql = xSql & ",NULL"   'A20
            xSql = xSql & ",NULL"   'A21
            xSql = xSql & ",NULL"   'A22
            xSql = xSql & ",NULL"   'A23
            xSql = xSql & ",NULL"   'A24
            xSql = xSql & ",NULL"   'A25
            xSql = xSql & ",NULL"   'A26
            xSql = xSql & ",NULL"   'A27
            xSql = xSql & ",NULL"   'A28
            xSql = xSql & ",NULL"   'A29
            xSql = xSql & ",NULL"   'A30
        Case "R11_A002"
            'R11_A08～R11_A30, varchar(2)・・・（アレルゲン29品目＋α）
            xSql = xSql & ",?"
            Call xParameterList.AddVarchar(apLayoutInfoDict("R11_A08").OutputValue, 2)
            xSql = xSql & ",?"
            Call xParameterList.AddVarchar(apLayoutInfoDict("R11_A09").OutputValue, 2)
            xSql = xSql & ",?"
            Call xParameterList.AddVarchar(apLayoutInfoDict("R11_A10").OutputValue, 2)
            xSql = xSql & ",?"
            Call xParameterList.AddVarchar(apLayoutInfoDict("R11_A11").OutputValue, 2)
            xSql = xSql & ",?"
            Call xParameterList.AddVarchar(apLayoutInfoDict("R11_A12").OutputValue, 2)
            xSql = xSql & ",?"
            Call xParameterList.AddVarchar(apLayoutInfoDict("R11_A13").OutputValue, 2)
            xSql = xSql & ",?"
            Call xParameterList.AddVarchar(apLayoutInfoDict("R11_A14").OutputValue, 2)
            'xSql = xSql & ",?"'A15の'くるみ'は８大アレルゲンへ移動
            'Call xParameterList.AddVarchar(apLayoutInfoDict("R11_A15").OutputValue, 2)
            xSql = xSql & ",?"
            Call xParameterList.AddVarchar(apLayoutInfoDict("R11_A16").OutputValue, 2)
            xSql = xSql & ",?"
            Call xParameterList.AddVarchar(apLayoutInfoDict("R11_A17").OutputValue, 2)
            xSql = xSql & ",?"
            Call xParameterList.AddVarchar(apLayoutInfoDict("R11_A18").OutputValue, 2)
            xSql = xSql & ",?"
            Call xParameterList.AddVarchar(apLayoutInfoDict("R11_A19").OutputValue, 2)
            xSql = xSql & ",?"
            Call xParameterList.AddVarchar(apLayoutInfoDict("R11_A20").OutputValue, 2)
            xSql = xSql & ",?"
            Call xParameterList.AddVarchar(apLayoutInfoDict("R11_A21").OutputValue, 2)
            xSql = xSql & ",?"
            Call xParameterList.AddVarchar(apLayoutInfoDict("R11_A22").OutputValue, 2)
            xSql = xSql & ",?"
            Call xParameterList.AddVarchar(apLayoutInfoDict("R11_A23").OutputValue, 2)
            xSql = xSql & ",?"
            Call xParameterList.AddVarchar(apLayoutInfoDict("R11_A24").OutputValue, 2)
            xSql = xSql & ",?"
            Call xParameterList.AddVarchar(apLayoutInfoDict("R11_A25").OutputValue, 2)
            xSql = xSql & ",?"
            Call xParameterList.AddVarchar(apLayoutInfoDict("R11_A26").OutputValue, 2)
            xSql = xSql & ",?"
            Call xParameterList.AddVarchar(apLayoutInfoDict("R11_A27").OutputValue, 2)
            xSql = xSql & ",?"
            Call xParameterList.AddVarchar(apLayoutInfoDict("R11_A28").OutputValue, 2)
            xSql = xSql & ",?"
            Call xParameterList.AddVarchar(apLayoutInfoDict("R11_A29").OutputValue, 2)
            xSql = xSql & ",?"
            Call xParameterList.AddVarchar(apLayoutInfoDict("R11_A30").OutputValue, 2)
        End Select
    Else
        'R11_A01～R11_A30
        xSql = xSql & ",NULL"   'A01
        xSql = xSql & ",NULL"   'A02
        xSql = xSql & ",NULL"   'A15
        xSql = xSql & ",NULL"   'A03
        xSql = xSql & ",NULL"   'A04
        xSql = xSql & ",NULL"   'A05
        xSql = xSql & ",NULL"   'A06
        xSql = xSql & ",NULL"   'A07
        xSql = xSql & ",NULL"   'A08
        xSql = xSql & ",NULL"   'A09
        xSql = xSql & ",NULL"   'A10
        xSql = xSql & ",NULL"   'A11
        xSql = xSql & ",NULL"   'A12
        xSql = xSql & ",NULL"   'A13
        xSql = xSql & ",NULL"   'A14
        xSql = xSql & ",NULL"   'A16
        xSql = xSql & ",NULL"   'A17
        xSql = xSql & ",NULL"   'A18
        xSql = xSql & ",NULL"   'A19
        xSql = xSql & ",NULL"   'A20
        xSql = xSql & ",NULL"   'A21
        xSql = xSql & ",NULL"   'A22
        xSql = xSql & ",NULL"   'A23
        xSql = xSql & ",NULL"   'A24
        xSql = xSql & ",NULL"   'A25
        xSql = xSql & ",NULL"   'A26
        xSql = xSql & ",NULL"   'A27
        xSql = xSql & ",NULL"   'A28
        xSql = xSql & ",NULL"   'A29
        xSql = xSql & ",NULL"   'A30
    End If
    If apLayoutInfoDict("R11_N00").IsDisplay Then
        'R11_N01～R11_N06, varchar(7)・・・（栄養成分）
        xSql = xSql & ",?"
        Call xParameterList.AddVarchar(apLayoutInfoDict("R11_N01").OutputValue, 7)
        xSql = xSql & ",?"
        Call xParameterList.AddVarchar(apLayoutInfoDict("R11_N02").OutputValue, 7)
        xSql = xSql & ",?"
        Call xParameterList.AddVarchar(apLayoutInfoDict("R11_N03").OutputValue, 7)
        xSql = xSql & ",?"
        Call xParameterList.AddVarchar(apLayoutInfoDict("R11_N04").OutputValue, 7)
        xSql = xSql & ",?"
        Call xParameterList.AddVarchar(apLayoutInfoDict("R11_N05").OutputValue, 7)
        xSql = xSql & ",?"
        Call xParameterList.AddVarchar(apLayoutInfoDict("R11_N06").OutputValue, 7)
    Else
        'R11_N01～R11_N06
        xSql = xSql & ",NULL"   'N01
        xSql = xSql & ",NULL"   'N02
        xSql = xSql & ",NULL"   'N03
        xSql = xSql & ",NULL"   'N04
        xSql = xSql & ",NULL"   'N05
        xSql = xSql & ",NULL"   'N06
    End If
    Select Case apstrProcId
    Case "tmfk80"
        'FROM句なし
    Case "tcf080"
        If apstrKouteihyoId > "" Then
            xSql = xSql & " FROM [C_調理工程表] AS 調理工程 WITH(NOLOCK)"
        End If
        If apstrKouteiHistId > "" Then
            xSql = xSql & " FROM [C_履歴_調理工程表] AS 調理工程 WITH(NOLOCK)"
        End If
        xSql = xSql & " LEFT JOIN [VC_調理工程_メニュー_業態メニュー] AS 業態メニュー WITH(NOLOCK)"
        xSql = xSql & " ON 業態メニュー.[新旧区分] = 調理工程.[新旧区分]"
        xSql = xSql & " AND 業態メニュー.[企業CD] = 調理工程.[企業CD]"
        xSql = xSql & " AND 業態メニュー.[業態CD] = 調理工程.[業態CD]"
        xSql = xSql & " AND 業態メニュー.[ﾒﾆｭｰCD] = 調理工程.[ﾒﾆｭｰCD]"
        xSql = xSql & " LEFT JOIN [VC_調理工程_メニュー_店舗メニュー] AS 店舗メニュー WITH(NOLOCK)"
        xSql = xSql & " ON 店舗メニュー.[新旧区分] = 調理工程.[新旧区分]"
        xSql = xSql & " AND 店舗メニュー.[企業CD] = 調理工程.[企業CD]"
        xSql = xSql & " AND 店舗メニュー.[店舗CD] = 調理工程.[店舗CD]"
        xSql = xSql & " AND 店舗メニュー.[ﾒﾆｭｰCD] = 調理工程.[ﾒﾆｭｰCD]"
        xSql = xSql & " LEFT JOIN [VC_調理工程_メニュー_半製品] AS 半製品 WITH(NOLOCK)"
        xSql = xSql & " ON 半製品.[新旧区分] = 調理工程.[新旧区分]"
        xSql = xSql & " AND 半製品.[企業CD] = 調理工程.[企業CD]"
        xSql = xSql & " AND 半製品.[企業食材CD] = 調理工程.[ﾒﾆｭｰCD]"
        If apstrKouteihyoId > "" Then
            xSql = xSql & " WHERE 調理工程.[調理工程表ID] = ?"
            Call xParameterList.AddNumeric(apstrKouteihyoId, 32, 0)     '調理工程表ID:Numeric(32, 0)
        End If
        If apstrKouteiHistId > "" Then
            xSql = xSql & " WHERE 調理工程.[調理工程表履歴ID] = ?"
            Call xParameterList.AddNumeric(apstrKouteiHistId, 32, 0)    '調理工程表履歴ID:Numeric(32, 0)
        End If
    Case "tcf090"
        xSql = xSql & " FROM [WC_調理工程表] AS 調理工程 WITH(NOLOCK)"
        xSql = xSql & " LEFT JOIN [VC_調理工程_メニュー_業態メニュー] AS 業態メニュー WITH(NOLOCK)"
        xSql = xSql & " ON 業態メニュー.[新旧区分] = 調理工程.[新旧区分]"
        xSql = xSql & " AND 業態メニュー.[企業CD] = 調理工程.[企業CD]"
        xSql = xSql & " AND 業態メニュー.[業態CD] = 調理工程.[業態CD]"
        xSql = xSql & " AND 業態メニュー.[ﾒﾆｭｰCD] = 調理工程.[ﾒﾆｭｰCD]"
        xSql = xSql & " LEFT JOIN [VC_調理工程_メニュー_店舗メニュー] AS 店舗メニュー WITH(NOLOCK)"
        xSql = xSql & " ON 店舗メニュー.[新旧区分] = 調理工程.[新旧区分]"
        xSql = xSql & " AND 店舗メニュー.[企業CD] = 調理工程.[企業CD]"
        xSql = xSql & " AND 店舗メニュー.[店舗CD] = 調理工程.[店舗CD]"
        xSql = xSql & " AND 店舗メニュー.[ﾒﾆｭｰCD] = 調理工程.[ﾒﾆｭｰCD]"
        xSql = xSql & " LEFT JOIN [VC_調理工程_メニュー_半製品] AS 半製品 WITH(NOLOCK)"
        xSql = xSql & " ON 半製品.[新旧区分] = 調理工程.[新旧区分]"
        xSql = xSql & " AND 半製品.[企業CD] = 調理工程.[企業CD]"
        xSql = xSql & " AND 半製品.[企業食材CD] = 調理工程.[ﾒﾆｭｰCD]"
        xSql = xSql & " WHERE 調理工程.[SESSIONID] = ?"
        xSql = xSql & " AND 調理工程.[作成日時] = ?"
        xSql = xSql & " AND 調理工程.[サーバー名] = ?"
        Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
        Call xParameterList.AddVarchar(apstrRefWorkCreateDate, 19)  '作成日時, varchar(19)
        Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    End Select
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afCreateWork_Temporary(pdfAjax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afCreateWork_Temporary = True
    
End Function


Function afCreateWork_TemporaryShokuzai()
'************************************************************************
'*  関数名      : Function afCreateWork_TemporaryShokuzai()
'*  機能概要    : 中間テーブル[WC_調理工程帳票出力_使用食材]作成
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 17.1.12  No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'*              : Rev 24.8.30  V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 白水
'************************************************************************
    Dim xSelectDict     '使用食材データの格納ディクショナリ（キー：枝番、値：ディクショナリ(キー:表示内容ID,値:入力値)）
    Dim xSelectKeys     'xSelectDictのキー配列
    Dim xBranchNumber   '枝番
    Dim xContentsId     '表示内容ID
    Dim xInputValue     '入力値
    Dim xblnNecessity   'レシピ展開要否
    Dim xstrBaseDate    '基準日
    Dim xblnIsGyotaiRecipe  '業態レシピの場合True
    Dim xlngRecipeKubun     'レシピ区分
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xFirst
    Dim xIdx
    Dim xColIdx
    Dim xObjArgument
    
    afCreateWork_TemporaryShokuzai = False
    
    Set xParameterList = New ParameterList
    If apstrProcId = "tcf080" And apstrKouteihyoId > "" Then
        '★最新のマスタから取得の必要あり
        'レシピ展開要否チェック
        If Not afGetNecessityOfExpandRecipe(xblnNecessity) Then
            Exit Function
        End If
        If xblnNecessity Then
            'レシピ展開実行
            Call afExpandRecipe()
        End If
        '基準日の取得
        If Not afGetBaseDate(xstrBaseDate) Then
            Exit Function
        End If
        
        Select Case aplngChouriKouteiKubun
        Case P_CON_CHOURI_KBN_HANSEIHIN '半製品食材
            xblnIsGyotaiRecipe = True
            xlngRecipeKubun = 3 '3:企業専用
            If apcurCreateAmount <= 0 Then
                'SQL文(出来上がり数量の規定値としてﾚｼﾋﾟ登録数を取得)
                xSql = ""
                xSql = xSql & "SELECT TOP 1 [ﾚｼﾋﾟ登録数] FROM [M_ﾚｼﾋﾟ] WITH(NOLOCK)"
                xSql = xSql & " WHERE [企業CD] = ?"
                xSql = xSql & " AND [業態CD] = 0"
                xSql = xSql & " AND [ﾒﾆｭｰ区分] = 1"
                xSql = xSql & " AND [ﾒﾆｭｰCD] = ?"
                xSql = xSql & " AND [新旧区分] = ?"
                xSql = xSql & " AND [ﾚｼﾋﾟ区分] = 3"
                Call xParameterList.AddNumeric(aplngKigyoCode, 8, 0)        '企業CD, numeric(8, 0)
                Call xParameterList.AddVarchar(apstrMenuCode, 20)           'ﾒﾆｭｰCD, varchar(20)
                Call xParameterList.AddNumeric(aplngNewOrOldKubun, 1, 0)    '新旧区分, numeric(1, 0)
                
                Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afCreateWork_TemporaryShokuzai(pdfAjax.asp)")
                Select Case xDBResult.Code
                Case SQL_SUCCESS
                    apcurCreateAmount = cfTryCCur(xDBResult.FirstData, 1)
                Case SQL_DATA_NONE
                Case Else
                    'SQL_NG
                    If xDBResult.IsSystemRetryPossible() Then
                        aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
                    Else
                        aplngResultCode = G_CON_RESULT_CODE_NG
                    End If
                    Set xParameterList = Nothing
                    Exit Function
                End Select
            End If
            If apcurCreateAmount <= 0 Then
                'SQL文([M_ﾚｼﾋﾟ]から取れなかった場合、[M_ﾚｼﾋﾟ食材_直接入力用]から取得)
                xSql = ""
                xSql = xSql & "SELECT TOP 1 [ﾚｼﾋﾟ登録数] FROM [M_ﾚｼﾋﾟ食材_直接入力用] WITH(NOLOCK)"
                xSql = xSql & " WHERE [企業CD] = ?"
                xSql = xSql & " AND [業態CD] = 0"
                xSql = xSql & " AND [店舗CD] = 0"
                xSql = xSql & " AND [ﾒﾆｭｰ区分] = 1"
                xSql = xSql & " AND [ﾒﾆｭｰCD] = ?"
                xSql = xSql & " AND [新旧区分] = ?"
                xSql = xSql & " AND [ﾚｼﾋﾟ区分] = 3"
                Call xParameterList.AddNumeric(aplngKigyoCode, 8, 0)        '企業CD, numeric(8, 0)
                Call xParameterList.AddVarchar(apstrMenuCode, 20)           'ﾒﾆｭｰCD, varchar(20)
                Call xParameterList.AddNumeric(aplngNewOrOldKubun, 1, 0)    '新旧区分, numeric(1, 0)
                Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afCreateWork_TemporaryShokuzai(pdfAjax.asp)")
                Select Case xDBResult.Code
                Case SQL_SUCCESS
                    apcurCreateAmount = cfTryCCur(xDBResult.FirstData, 1)
                Case SQL_DATA_NONE
                Case Else
                    'SQL_NG
                    If xDBResult.IsSystemRetryPossible() Then
                        aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
                    Else
                        aplngResultCode = G_CON_RESULT_CODE_NG
                    End If
                    Set xParameterList = Nothing
                    Exit Function
                End Select
            End If
            If apcurCreateAmount <= 0 Then
                '最後まで取れなかった場合は1
                apcurCreateAmount = 1
            End If
        Case P_CON_CHOURI_KBN_GYOTAI '業態メニュー
            xblnIsGyotaiRecipe = True
            apcurCreateAmount = 1
            'SQL文(レシピ区分を取得・業態･店舗共通が優先)
            xSql = ""
            xSql = xSql & "SELECT TOP 1 * FROM [M_ﾚｼﾋﾟ] WITH(NOLOCK)"
            xSql = xSql & " WHERE [企業CD] = ?"
            xSql = xSql & " AND [業態CD] = ?"
            xSql = xSql & " AND [メニューCD] = ?"
            xSql = xSql & " AND [ﾚｼﾋﾟ区分] = 1"
            Call xParameterList.AddNumeric(aplngKigyoCode, 8, 0)    '企業CD, numeric(8, 0)
            Call xParameterList.AddNumeric(aplngGyotaiode, 4, 0)    '業態CD, numeric(4, 0)
            Call xParameterList.AddVarchar(apstrMenuCode, 20)       'メニューCD, varchar(20)
            
            Set xDBResult = cfIsExistData(xSql, xParameterList, "afCreateWork_TemporaryShokuzai(pdfAjax.asp)")
            Select Case xDBResult.Code
            Case SQL_SUCCESS
                xlngRecipeKubun = 1 '1:業態･店舗共通
            Case SQL_DATA_NONE
                xlngRecipeKubun = 0 '0:業態専用
            Case Else
                'SQL_NG
                If xDBResult.IsSystemRetryPossible() Then
                    aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
                Else
                    aplngResultCode = G_CON_RESULT_CODE_NG
                End If
                Set xParameterList = Nothing
                Exit Function
            End Select
        Case P_CON_CHOURI_KBN_TENPO '店舗メニュー
            apcurCreateAmount = 1
            'SQL文(店舗レシピの有無チェック)
            xSql = ""
            xSql = xSql & "SELECT TOP 1 * FROM [M_店舗ﾚｼﾋﾟ] WITH(NOLOCK)"
            xSql = xSql & " WHERE [企業CD] = ?"
            xSql = xSql & " AND [店舗CD] = ?"
            xSql = xSql & " AND [メニューCD] = ?"
            Call xParameterList.AddNumeric(aplngKigyoCode, 8, 0)    '企業CD, numeric(8, 0)
            Call xParameterList.AddNumeric(aplngTenpoCode, 4, 0)    '店舗CD, numeric(4, 0)
            Call xParameterList.AddVarchar(apstrMenuCode, 20)       'メニューCD, varchar(20)
            
            Set xDBResult = cfIsExistData(xSql, xParameterList, "afCreateWork_TemporaryShokuzai(pdfAjax.asp)")
            Select Case xDBResult.Code
            Case SQL_SUCCESS
                xblnIsGyotaiRecipe = False
                xlngRecipeKubun = 2 ' 2:店舗レシピ
            Case SQL_DATA_NONE
                xblnIsGyotaiRecipe = True
                xlngRecipeKubun = 1 ' 1:業態･店舗共通
            Case Else
                'SQL_NG
                If xDBResult.IsSystemRetryPossible() Then
                    aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
                Else
                    aplngResultCode = G_CON_RESULT_CODE_NG
                End If
                Set xParameterList = Nothing
                Exit Function
            End Select
        End Select
        xParameterList.Clear()
        
        'SQL文(レイアウト定義に合わせて使用食材データ取得)
        xSql = ""
        xSql = xSql & "SELECT"
        xSql = xSql & " 企業食材CD"
        xSql = xSql & ",企業食材名称"
        xSql = xSql & ",仕入先名称"
        xSql = xSql & ",SUM(食材使用量) AS 食材使用量"
        xSql = xSql & ",食材調理単位"
        xSql = xSql & ",食材単価"
        xSql = xSql & ",SUM(食材金額) AS 食材金額"
        xSql = xSql & ",食材廃棄率"
        xSql = xSql & ",食材歩留率"
        xSql = xSql & ",規格"
        xSql = xSql & ",自社管理項目"
        xSql = xSql & ",食材備考"
        xSql = xSql & ",0 AS ソート用"
        xSql = xSql & " FROM "
        xSql = xSql & "(SELECT"
        xSql = xSql & " 企業食材CD"
        xSql = xSql & ",企業食材名称"
        xSql = xSql & ",仕入先名称"
        xSql = xSql & ",食材使用量 * ? AS 食材使用量"
        Call xParameterList.AddNumeric(apcurCreateAmount, 9, 3)    '出来上がり数量, numeric(9, 3)
        xSql = xSql & ",食材調理単位"
        xSql = xSql & ",食材単価"
        xSql = xSql & ",ISNULL(食材単価 * 食材使用量 * ? * 100000000 / NULLIF(食材歩留率 * ISNULL(上位半製品1歩留率,100) * ISNULL(上位半製品2歩留率,100) * ISNULL(上位半製品3歩留率,100), 0), 0) AS 食材金額"
        Call xParameterList.AddNumeric(apcurCreateAmount, 9, 3)    '出来上がり数量, numeric(9, 3)
        xSql = xSql & ",食材廃棄率"
        xSql = xSql & ",食材歩留率"
        xSql = xSql & ",規格"
        xSql = xSql & ",自社管理項目"
        xSql = xSql & ",食材備考"
        xSql = xSql & " FROM "

        xSql = xSql & "(SELECT"
        xSql = xSql & " [企業食材CD]"
        xSql = xSql & ",[企業食材名称]"
        xSql = xSql & ",仕入先名称"
        xSql = xSql & ",[食材使用量]"
        xSql = xSql & ",[食材調理単位]"
        xSql = xSql & ",CASE WHEN [半製品区分] = 0"
       '税表示区分の値により、税込・税抜計算を考慮する
        xSql = xSql & "      THEN CASE WHEN (? = " & G_CON_TAX_HYOJI_KUBUN_INCLUDE & "  AND [消費税区分] = 0) OR (? = " & G_CON_TAX_HYOJI_KUBUN_EXCLUDE & " AND [消費税区分] = 1) "
        Call xParameterList.AddNumeric(aplngZeiHyojiKbn, 1, 0)           '税表示区分
        Call xParameterList.AddNumeric(aplngZeiHyojiKbn, 1, 0)           '税表示区分
        xSql = xSql & "                THEN 食材単価"
        If aplngZeiHyojiKbn = G_CON_TAX_HYOJI_KUBUN_EXCLUDE Then
            xSql = xSql & "         - "
        Else
            xSql = xSql & "         + "
        End If
        xSql = xSql & "                     dbo.fn_金額計算_単価消費税取得(食材単価,[消費税率],[消費税区分],1)"
        xSql = xSql & "                ELSE 食材単価 "
        xSql = xSql & "           END "
        xSql = xSql & " ELSE 食材単価"
        xSql = xSql & " END AS 食材単価"
        xSql = xSql & ",[調理倍率]"
        xSql = xSql & ",[食材廃棄率]"
        xSql = xSql & ",[食材歩留率]"
        xSql = xSql & ",規格"
        xSql = xSql & ",[自社管理項目]"
        xSql = xSql & ",食材備考"
        xSql = xSql & ",上位半製品1歩留率"
        xSql = xSql & ",上位半製品2歩留率"
        xSql = xSql & ",上位半製品3歩留率"
        xSql = xSql & " FROM "

        xSql = xSql & "(SELECT"
        xSql = xSql & " レシピ.[企業食材CD]"
        xSql = xSql & ",レシピ.[企業食材名称]"
        xSql = xSql & ",CASE WHEN レシピ.[新仕入先開始日] <= ? THEN レシピ.[新仕入先名称] ELSE レシピ.[旧仕入先名称] END AS 仕入先名称"
        Call xParameterList.AddVarchar(xstrBaseDate, 10)  '新仕入先開始日, varchar(10)
        xSql = xSql & ",レシピ.[食材使用量]"
        xSql = xSql & ",レシピ.[食材調理単位]"
        xSql = xSql & ",レシピ.[半製品区分]"
        xSql = xSql & ",ISNULL((CASE レシピ.[半製品区分]"
        xSql = xSql & " WHEN 0 THEN"
        xSql = xSql & " CASE WHEN レシピ.[新仕入先開始日] <= ?"
        xSql = xSql & " THEN CASE WHEN レシピ.[新仕入先新単価開始日] <= ? THEN レシピ.[新仕入先新売価] ELSE レシピ.[新仕入先旧売価] END"
        xSql = xSql & " ELSE CASE WHEN レシピ.[旧仕入先新単価開始日] <= ? THEN レシピ.[旧仕入先新売価] ELSE レシピ.[旧仕入先旧売価] END"
        xSql = xSql & " END"
        xSql = xSql & " WHEN 1 THEN"
        xSql = xSql & " CASE WHEN レシピ.[新半製品開始日] <= ? THEN レシピ.[新半製品原価] ELSE レシピ.[旧半製品原価] END"
        xSql = xSql & " END"
        xSql = xSql & " *"
        xSql = xSql & " (CASE WHEN レシピ.[新振替単価開始日] <= ? THEN レシピ.[新振替単価乗算係数] ELSE レシピ.[旧振替単価乗算係数] END)"
        xSql = xSql & " +"
        xSql = xSql & " (CASE WHEN レシピ.[新振替単価開始日] <= ? THEN レシピ.[新振替単価加算係数] ELSE レシピ.[旧振替単価加算係数] END)"
        xSql = xSql & ") / NULLIF(レシピ.[調理倍率], 0) , 0) AS 食材単価"
        Call xParameterList.AddVarchar(xstrBaseDate, 10)  '新仕入先開始日, varchar(10)
        Call xParameterList.AddVarchar(xstrBaseDate, 10)  '新仕入先新単価開始日, varchar(10)
        Call xParameterList.AddVarchar(xstrBaseDate, 10)  '旧仕入先新単価開始日, varchar(10)
        Call xParameterList.AddVarchar(xstrBaseDate, 10)  '新半製品開始日, varchar(10)
        Call xParameterList.AddVarchar(xstrBaseDate, 10)  '新振替単価開始日, varchar(10)
        Call xParameterList.AddVarchar(xstrBaseDate, 10)  '新振替単価開始日, varchar(10)
        xSql = xSql & ",レシピ.[調理倍率]"
        xSql = xSql & ",レシピ.[食材廃棄率]"
        xSql = xSql & ",レシピ.[食材歩留率]"
        xSql = xSql & ",CASE WHEN レシピ.[新仕入先開始日] <= ? THEN レシピ.[新仕入先規格] ELSE レシピ.[旧仕入先規格] END AS 規格"
        Call xParameterList.AddVarchar(xstrBaseDate, 10)  '新仕入先開始日, varchar(10)
        xSql = xSql & ",レシピ.[自社管理項目]"
        xSql = xSql & ",CASE WHEN レシピ.[新仕入先開始日] <= ? THEN レシピ.[新仕入先備考] ELSE レシピ.[旧仕入先備考] END AS 食材備考"
        Call xParameterList.AddVarchar(xstrBaseDate, 10)  '新仕入先開始日, varchar(10)
        xSql = xSql & ",100 - 上位半製品1.[廃棄率] AS 上位半製品1歩留率"
        xSql = xSql & ",100 - 上位半製品2.[廃棄率] AS 上位半製品2歩留率"
        xSql = xSql & ",100 - 上位半製品3.[廃棄率] AS 上位半製品3歩留率"
        xSql = xSql & ",CASE WHEN 使用食材.[新消費税区分開始日] <> '9999/99/99' "
        xSql = xSql & "      THEN CASE WHEN 使用食材.[新消費税区分開始日] <= ? "
        Call xParameterList.AddVarchar(xstrBaseDate, 10)  '対象日
        xSql = xSql & "                THEN 使用食材.[新消費税区分] "
        xSql = xSql & "                ELSE 使用食材.[消費税区分] "
        xSql = xSql & "           END "
        xSql = xSql & "      ELSE 使用食材.[消費税区分] "
        xSql = xSql & " END AS 消費税区分 "
        xSql = xSql & ", (CASE WHEN 使用食材.[消費税率区分] = 1"
        xSql = xSql & "       THEN "
        xSql = xSql & "       (CASE WHEN [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] <= ? "
        Call xParameterList.AddVarchar(xstrBaseDate, 10)  '対象日
        xSql = xSql & "             THEN [M_ｺﾝﾄﾛｰﾙ].[新消費税率] "
        xSql = xSql & "             WHEN [M_ｺﾝﾄﾛｰﾙ].[旧消費税開始日] <= ? "
        Call xParameterList.AddVarchar(xstrBaseDate, 10)  '対象日
        xSql = xSql & "             THEN [M_ｺﾝﾄﾛｰﾙ].[旧消費税率] "
        xSql = xSql & "             ELSE 0 "
        xSql = xSql & "        END "
        xSql = xSql & "       ) "
        xSql = xSql & "       ELSE "
        xSql = xSql & "       (CASE WHEN [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] <= ? "
        Call xParameterList.AddVarchar(xstrBaseDate, 10)  '対象日
        xSql = xSql & "             THEN [M_ｺﾝﾄﾛｰﾙ].[新軽減税率] "
        xSql = xSql & "             ELSE [M_ｺﾝﾄﾛｰﾙ].[旧軽減税率] "
        xSql = xSql & "        END "
        xSql = xSql & "       ) "
        xSql = xSql & "   END "
        xSql = xSql & " ) AS 消費税率 "
        If aplngChouriKouteiKubun = P_CON_CHOURI_KBN_HANSEIHIN Then
            xSql = xSql & " FROM [VC_調理工程_レシピ展開_半製品_企業用] AS レシピ"
        Else
            If aplngTenpoCode > 0 Then
                xSql = xSql & " FROM [VC_調理工程_レシピ展開_メニュー_店舗用] AS レシピ"
            Else
                xSql = xSql & " FROM [VC_調理工程_レシピ展開_メニュー_業態用] AS レシピ"
            End If
        End If
        xSql = xSql & " LEFT JOIN [M_企業食材] AS 上位半製品1 WITH(NOLOCK)"
        xSql = xSql & " ON 上位半製品1.[企業CD] = レシピ.[企業CD]"
        xSql = xSql & " AND 上位半製品1.[企業食材CD] = レシピ.[上位半製品CD1]"
        xSql = xSql & " LEFT JOIN [M_企業食材] AS 上位半製品2 WITH(NOLOCK)"
        xSql = xSql & " ON 上位半製品2.[企業CD] = レシピ.[企業CD]"
        xSql = xSql & " AND 上位半製品2.[企業食材CD] = レシピ.[上位半製品CD2]"
        xSql = xSql & " LEFT JOIN [M_企業食材] AS 上位半製品3 WITH(NOLOCK)"
        xSql = xSql & " ON 上位半製品3.[企業CD] = レシピ.[企業CD]"
        xSql = xSql & " AND 上位半製品3.[企業食材CD] = レシピ.[上位半製品CD3]"
        If aplngTenpoCode > 0 Then
            Set xObjArgument = New Argument_TenpoShiyoShokuzai
            xObjArgument.Select_KigyoItem = True
            xObjArgument.Select_ShiiresakiItem = True
            xSql = xSql & " LEFT JOIN (" & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument) & ") AS 使用食材"
            xSql = xSql & " ON 使用食材.[企業CD] = レシピ.[企業CD]"
            xSql = xSql & " AND 使用食材.[企業食材CD] = レシピ.[企業食材CD]"
            xSql = xSql & " AND 使用食材.[店舗CD] = レシピ.[店舗CD]"
            xSql = xSql & " AND 使用食材.[開始日] <= ? "
            xSql = xSql & " AND 使用食材.[終了日] > ? "
            Call xParameterList.AddVarchar(xstrBaseDate, 10)  '対象日
            Call xParameterList.AddVarchar(xstrBaseDate, 10)	'対象日
            Set xObjArgument = Nothing
        Else
            xSql = xSql & " LEFT JOIN [M_企業食材] WITH(NOLOCK)"
            xSql = xSql & " ON [M_企業食材].[企業CD] = レシピ.[企業CD] "
            xSql = xSql & " AND [M_企業食材].[企業食材CD] = レシピ.[企業食材CD] "
            xSql = xSql & " LEFT JOIN [M_業者企業食材]  AS 使用食材 WITH(NOLOCK)"
            xSql = xSql & " ON 使用食材.[食材ID] = (CASE WHEN CONVERT(VARCHAR, GETDATE(), 111) >= [M_企業食材].[新仕入先開始日] THEN [M_企業食材].[新食材ID]  ELSE [M_企業食材].[旧食材ID] END)"
        End If
        xSql = xSql & " INNER JOIN [M_ｺﾝﾄﾛｰﾙ] WITH(NOLOCK) "
        xSql = xSql & " ON [M_ｺﾝﾄﾛｰﾙ].[ID] = 1 "
        If aplngChouriKouteiKubun = P_CON_CHOURI_KBN_HANSEIHIN Then
            xSql = xSql & " WHERE レシピ.[企業CD] = ?"
            xSql = xSql & " AND レシピ.[業態CD] = 0"
            xSql = xSql & " AND レシピ.[店舗CD] = 0"
            xSql = xSql & " AND レシピ.[半製品企業食材CD] = ?"
            Call xParameterList.AddNumeric(aplngKigyoCode, 8, 0)    '企業CD, numeric(8, 0)
            Call xParameterList.AddVarchar(apstrMenuCode, 13)       '企業食材CD, varchar(13)
        Else
            If aplngTenpoCode > 0 Then
                xSql = xSql & " WHERE レシピ.[企業CD] = ?"
                xSql = xSql & " AND レシピ.[店舗CD] = ?"
                xSql = xSql & " AND レシピ.[メニューCD] = ?"
                Call xParameterList.AddNumeric(aplngKigyoCode, 8, 0)    '企業CD, numeric(8, 0)
                Call xParameterList.AddNumeric(aplngTenpoCode, 4, 0)    '店舗CD, numeric(4, 0)
                Call xParameterList.AddVarchar(apstrMenuCode, 20)       'メニューCD, varchar(20)
            Else
                xSql = xSql & " WHERE レシピ.[企業CD] = ?"
                xSql = xSql & " AND レシピ.[業態CD] = ?"
                xSql = xSql & " AND レシピ.[店舗CD] = 0"
                xSql = xSql & " AND レシピ.[メニューCD] = ?"
                Call xParameterList.AddNumeric(aplngKigyoCode, 8, 0)    '企業CD, numeric(8, 0)
                Call xParameterList.AddNumeric(aplngGyotaiode, 4, 0)    '業態CD, numeric(4, 0)
                Call xParameterList.AddVarchar(apstrMenuCode, 20)       'メニューCD, varchar(20)
            End If
        End If
        xSql = xSql & " AND レシピ.[開始日] <= ?"
        xSql = xSql & " AND レシピ.[終了日] > ?"
        Call xParameterList.AddVarchar(xstrBaseDate, 10)  '開始日, varchar(10)
        Call xParameterList.AddVarchar(xstrBaseDate, 10)  '終了日, varchar(10)
        xSql = xSql & " AND レシピ.[上位ロス管理区分] = 0"
        xSql = xSql & " AND レシピ.[上位配送部門設定区分] = 0"
        xSql = xSql & " AND (レシピ.[半製品区分] = 0 OR レシピ.[階層番号] = 4 OR (レシピ.[配送部門設定区分] = 1 OR レシピ.[ロス管理区分] <> 0))"
        xSql = xSql & ") AS 単価計算前 "
        xSql = xSql & ") AS 金額計算前 "
        xSql = xSql & ") AS 集計前"
        xSql = xSql & " GROUP BY"
        xSql = xSql & " 企業食材CD"
        xSql = xSql & ",企業食材名称"
        xSql = xSql & ",仕入先名称"
        xSql = xSql & ",食材調理単位"
        xSql = xSql & ",食材単価"
        xSql = xSql & ",食材廃棄率"
        xSql = xSql & ",食材歩留率"
        xSql = xSql & ",規格"
        xSql = xSql & ",自社管理項目"
        xSql = xSql & ",食材備考"
        xSql = xSql & " "
        xSql = xSql & "UNION ALL"
        xSql = xSql & " "
        xSql = xSql & "SELECT"
        xSql = xSql & " 企業食材CD"
        xSql = xSql & ",企業食材名称"
        xSql = xSql & ",仕入先名称"
        xSql = xSql & ",食材使用量 * ? AS 食材使用量"
        Call xParameterList.AddNumeric(apcurCreateAmount, 9, 3)    '出来上がり数量, numeric(9, 3)
        xSql = xSql & ",食材調理単位"
        xSql = xSql & ",食材単価"
        xSql = xSql & ",食材金額 * ? AS 食材金額"
        Call xParameterList.AddNumeric(apcurCreateAmount, 9, 3)    '出来上がり数量, numeric(9, 3)
        xSql = xSql & ",食材廃棄率"
        xSql = xSql & ",食材歩留率"
        xSql = xSql & ",規格"
        xSql = xSql & ",自社管理項目"
        xSql = xSql & ",食材備考"
        xSql = xSql & ",1 AS ソート用"
        xSql = xSql & " FROM [VC_調理工程_レシピ食材_直接入力分]"
        xSql = xSql & " WHERE EXISTS "
        xSql = xSql & "(SELECT * FROM [C_調理工程表] WITH(NOLOCK)"
        xSql = xSql & " LEFT JOIN [M_店舗] WITH(NOLOCK)"
        xSql = xSql & " ON [M_店舗].[企業CD] = [C_調理工程表].[企業CD]"
        xSql = xSql & " AND [M_店舗].[店舗CD] = [C_調理工程表].[店舗CD]"
        xSql = xSql & " WHERE [C_調理工程表].[調理工程表ID] = ?"
        Call xParameterList.AddNumeric(apstrKouteihyoId, 32, 0)     '調理工程表ID:Numeric(32, 0)
        xSql = xSql & " AND [VC_調理工程_レシピ食材_直接入力分].[企業CD] = [C_調理工程表].[企業CD]"
        If xblnIsGyotaiRecipe Then
            xSql = xSql & " AND [VC_調理工程_レシピ食材_直接入力分].[業態CD] = ISNULL([M_店舗].[業態CD], [C_調理工程表].[業態CD])"
            xSql = xSql & " AND [VC_調理工程_レシピ食材_直接入力分].[店舗CD] = 0"
        Else
            xSql = xSql & " AND [VC_調理工程_レシピ食材_直接入力分].[店舗CD] = [C_調理工程表].[店舗CD]"
        End If
        xSql = xSql & " AND [VC_調理工程_レシピ食材_直接入力分].[ﾒﾆｭｰ区分] = [C_調理工程表].[ﾒﾆｭｰ区分]"
        xSql = xSql & " AND [VC_調理工程_レシピ食材_直接入力分].[ﾒﾆｭｰCD] = [C_調理工程表].[ﾒﾆｭｰCD]"
        xSql = xSql & " AND [VC_調理工程_レシピ食材_直接入力分].[新旧区分] = [C_調理工程表].[新旧区分]"
        If xblnIsGyotaiRecipe Then
            xSql = xSql & " AND [VC_調理工程_レシピ食材_直接入力分].[ﾚｼﾋﾟ区分] = ?"
            Call xParameterList.AddNumeric(xlngRecipeKubun, 1, 0)   'ﾚｼﾋﾟ区分:Numeric(1, 0)
        End If
        xSql = xSql & ")"
        xSql = xSql & " ORDER BY"
        xSql = xSql & " ソート用"
        xSql = xSql & ",企業食材CD"
        xSql = xSql & ",企業食材名称"
        
        Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afCreateWork_TemporaryShokuzai(pdfAjax.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS
            Set xSelectDict = CreateObject("Scripting.Dictionary")
            For xIdx = 0 To xDBResult.RecordCnt - 1
                xBranchNumber = CStr(xIdx + 1)
                Set xSelectDict(xBranchNumber) = CreateObject("Scripting.Dictionary")
                'R06_01
                xContentsId = cfNullToDefault(apLayoutInfoDict("R06_01").ContentsId, "")
                xColIdx = afGetColIdxBySource(apLayoutInfoDict("R06_01").Source)
                If xColIdx >= 0 Then
                    xSelectDict(xBranchNumber).Add xContentsId, cfTryCStr(xDBResult.RecordTbl(xColIdx, xIdx))
                    Call csWriteDebugLog("afCreateWork_TemporaryShokuzai(pdfAjax.asp)", "R06_01 : xSelectDict("&xBranchNumber&").Add "&xContentsId&", "&cfTryCStr(xDBResult.RecordTbl(xColIdx, xIdx)))
                End If
                'R06_02
                xContentsId = cfNullToDefault(apLayoutInfoDict("R06_02").ContentsId, "")
                xColIdx = afGetColIdxBySource(apLayoutInfoDict("R06_02").Source)
                If xColIdx >= 0 Then
                    xSelectDict(xBranchNumber).Add xContentsId, cfTryCStr(xDBResult.RecordTbl(xColIdx, xIdx))
                    Call csWriteDebugLog("afCreateWork_TemporaryShokuzai(pdfAjax.asp)", "R06_02 : xSelectDict("&xBranchNumber&").Add "&xContentsId&", "&cfTryCStr(xDBResult.RecordTbl(xColIdx, xIdx)))
                End If
                'R06_03
                xContentsId = cfNullToDefault(apLayoutInfoDict("R06_03").ContentsId, "")
                xColIdx = afGetColIdxBySource(apLayoutInfoDict("R06_03").Source)
                If xColIdx >= 0 Then
                    xSelectDict(xBranchNumber).Add xContentsId, cfTryCStr(xDBResult.RecordTbl(xColIdx, xIdx))
                    Call csWriteDebugLog("afCreateWork_TemporaryShokuzai(pdfAjax.asp)", "R06_03 : xSelectDict("&xBranchNumber&").Add "&xContentsId&", "&cfTryCStr(xDBResult.RecordTbl(xColIdx, xIdx)))
                End If
                'R06_04
                xContentsId = cfNullToDefault(apLayoutInfoDict("R06_04").ContentsId, "")
                xColIdx = afGetColIdxBySource(apLayoutInfoDict("R06_04").Source)
                If xColIdx >= 0 Then
                    xSelectDict(xBranchNumber).Add xContentsId, cfTryCStr(xDBResult.RecordTbl(xColIdx, xIdx))
                    Call csWriteDebugLog("afCreateWork_TemporaryShokuzai(pdfAjax.asp)", "R06_04 : xSelectDict("&xBranchNumber&").Add "&xContentsId&", "&cfTryCStr(xDBResult.RecordTbl(xColIdx, xIdx)))
                End If
                'R06_05
                xContentsId = cfNullToDefault(apLayoutInfoDict("R06_05").ContentsId, "")
                xColIdx = afGetColIdxBySource(apLayoutInfoDict("R06_05").Source)
                If xColIdx >= 0 Then
                    xSelectDict(xBranchNumber).Add xContentsId, cfTryCStr(xDBResult.RecordTbl(xColIdx, xIdx))
                    Call csWriteDebugLog("afCreateWork_TemporaryShokuzai(pdfAjax.asp)", "R06_05 : xSelectDict("&xBranchNumber&").Add "&xContentsId&", "&cfTryCStr(xDBResult.RecordTbl(xColIdx, xIdx)))
                End If
                'R06_06
                xContentsId = cfNullToDefault(apLayoutInfoDict("R06_06").ContentsId, "")
                xColIdx = afGetColIdxBySource(apLayoutInfoDict("R06_06").Source)
                If xColIdx >= 0 Then
                    xSelectDict(xBranchNumber).Add xContentsId, cfTryCStr(xDBResult.RecordTbl(xColIdx, xIdx))
                    Call csWriteDebugLog("afCreateWork_TemporaryShokuzai(pdfAjax.asp)", "R06_06 : xSelectDict("&xBranchNumber&").Add "&xContentsId&", "&cfTryCStr(xDBResult.RecordTbl(xColIdx, xIdx)))
                End If
                'R06_07
                xContentsId = cfNullToDefault(apLayoutInfoDict("R06_07").ContentsId, "")
                xColIdx = afGetColIdxBySource(apLayoutInfoDict("R06_07").Source)
                If xColIdx >= 0 Then
                    xSelectDict(xBranchNumber).Add xContentsId, cfTryCStr(xDBResult.RecordTbl(xColIdx, xIdx))
                    Call csWriteDebugLog("afCreateWork_TemporaryShokuzai(pdfAjax.asp)", "R06_07 : xSelectDict("&xBranchNumber&").Add "&xContentsId&", "&cfTryCStr(xDBResult.RecordTbl(xColIdx, xIdx)))
                End If
                'R06_08
                xContentsId = cfNullToDefault(apLayoutInfoDict("R06_08").ContentsId, "")
                xColIdx = afGetColIdxBySource(apLayoutInfoDict("R06_08").Source)
                If xColIdx >= 0 Then
                    xSelectDict(xBranchNumber).Add xContentsId, cfTryCStr(xDBResult.RecordTbl(xColIdx, xIdx))
                    Call csWriteDebugLog("afCreateWork_TemporaryShokuzai(pdfAjax.asp)", "R06_08 : xSelectDict("&xBranchNumber&").Add "&xContentsId&", "&cfTryCStr(xDBResult.RecordTbl(xColIdx, xIdx)))
                End If
            Next
        Case SQL_DATA_NONE
            afCreateWork_TemporaryShokuzai = True
            Call csWriteDebugLog("afCreateWork_TemporaryShokuzai(pdfAjax.asp)", "SQL_DATA_NONE")
            Set xParameterList = Nothing
            Exit Function
        Case Else
            'SQL_NG
            If xDBResult.IsSystemRetryPossible() Then
                aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                aplngResultCode = G_CON_RESULT_CODE_NG
            End If
            Set xParameterList = Nothing
            Exit Function
        End Select
    Else
        'SQL文(使用食材データ取得)
        xSql = ""
        xSql = xSql & "SELECT"
        xSql = xSql & " [枝番]"
        xSql = xSql & ",[表示内容ID]"
        xSql = xSql & ",[入力値]"
        Select Case apstrProcId
        Case "tmfk80"
            xSql = xSql & " FROM [MNT_調理工程サンプル詳細] WITH(NOLOCK)"
        Case "tcf080"
            If apstrKouteihyoId > "" Then
                xSql = xSql & " FROM [C_調理工程表詳細] WITH(NOLOCK)"
            End If
            If apstrKouteiHistId > "" Then
                xSql = xSql & " FROM [C_履歴_調理工程表詳細] WITH(NOLOCK)"
            End If
        Case "tcf090"
            xSql = xSql & " FROM [WC_調理工程表詳細] WITH(NOLOCK)"
        End Select
        xSql = xSql & " WHERE [表示内容ID] IN (?, ?, ?, ?, ?, ?, ?, ?)"
        Call xParameterList.AddVarchar(cfNullToDefault(apLayoutInfoDict("R06_01").ContentsId, ""), 8)
        Call xParameterList.AddVarchar(cfNullToDefault(apLayoutInfoDict("R06_02").ContentsId, ""), 8)
        Call xParameterList.AddVarchar(cfNullToDefault(apLayoutInfoDict("R06_03").ContentsId, ""), 8)
        Call xParameterList.AddVarchar(cfNullToDefault(apLayoutInfoDict("R06_04").ContentsId, ""), 8)
        Call xParameterList.AddVarchar(cfNullToDefault(apLayoutInfoDict("R06_05").ContentsId, ""), 8)
        Call xParameterList.AddVarchar(cfNullToDefault(apLayoutInfoDict("R06_06").ContentsId, ""), 8)
        Call xParameterList.AddVarchar(cfNullToDefault(apLayoutInfoDict("R06_07").ContentsId, ""), 8)
        Call xParameterList.AddVarchar(cfNullToDefault(apLayoutInfoDict("R06_08").ContentsId, ""), 8)
        Select Case apstrProcId
        Case "tmfk80"
        Case "tcf080"
            If apstrKouteihyoId > "" Then
                xSql = xSql & " AND [調理工程表ID] = ?"
                Call xParameterList.AddNumeric(apstrKouteihyoId, 32, 0)     '調理工程表ID:Numeric(32, 0)
            End If
            If apstrKouteiHistId > "" Then
                xSql = xSql & " AND [調理工程表履歴ID] = ?"
                Call xParameterList.AddNumeric(apstrKouteiHistId, 32, 0)    '調理工程表履歴ID:Numeric(32, 0)
            End If
        Case "tcf090"
            xSql = xSql & " AND [SESSIONID] = ?"
            xSql = xSql & " AND [作成日時] = ?"
            xSql = xSql & " AND [サーバー名] = ?"
            Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
            Call xParameterList.AddVarchar(apstrRefWorkCreateDate, 19)  '作成日時, varchar(19)
            Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
        End Select
        xSql = xSql & " ORDER BY"
        xSql = xSql & " [枝番]"
        xSql = xSql & ",[表示内容ID]"
        
        Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afCreateWork_TemporaryShokuzai(pdfAjax.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS
            Set xSelectDict = CreateObject("Scripting.Dictionary")
            For xIdx = 0 To xDBResult.RecordCnt - 1
                xBranchNumber = CStr(xDBResult.RecordTbl(0, xIdx))
                xContentsId   = CStr(xDBResult.RecordTbl(1, xIdx))
                xInputValue   = CStr(xDBResult.RecordTbl(2, xIdx))
                If Not xSelectDict.Exists(xBranchNumber) Then
                    Set xSelectDict(xBranchNumber) = CreateObject("Scripting.Dictionary")
                End If
                xSelectDict(xBranchNumber).Add xContentsId, xInputValue
            Next
        Case SQL_DATA_NONE
            afCreateWork_TemporaryShokuzai = True
            Call csWriteDebugLog("afCreateWork_TemporaryShokuzai(pdfAjax.asp)", "SQL_DATA_NONE")
            Set xParameterList = Nothing
            Exit Function
        Case Else
            'SQL_NG
            If xDBResult.IsSystemRetryPossible() Then
                aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                aplngResultCode = G_CON_RESULT_CODE_NG
            End If
            Set xParameterList = Nothing
            Exit Function
        End Select
    End If
    xParameterList.Clear()
    
    xFirst = True
    'SQL文(中間テーブル[WC_調理工程帳票出力_使用食材]作成)
    xSql = ""
    xSql = xSql & "INSERT INTO [WC_調理工程帳票出力_使用食材] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[改ページkey]"
    xSql = xSql & ",[枝番]"
    xSql = xSql & ",[R06_01]"
    xSql = xSql & ",[R06_02]"
    xSql = xSql & ",[R06_03]"
    xSql = xSql & ",[R06_04]"
    xSql = xSql & ",[R06_05]"
    xSql = xSql & ",[R06_06]"
    xSql = xSql & ",[R06_07]"
    xSql = xSql & ",[R06_08]"
    xSql = xSql & ",[R06_01_editStyle]"
    xSql = xSql & ",[R06_02_editStyle]"
    xSql = xSql & ",[R06_03_editStyle]"
    xSql = xSql & ",[R06_04_editStyle]"
    xSql = xSql & ",[R06_05_editStyle]"
    xSql = xSql & ",[R06_06_editStyle]"
    xSql = xSql & ",[R06_07_editStyle]"
    xSql = xSql & ",[R06_08_editStyle]"
    xSql = xSql & ") VALUES "
    xSelectKeys = xSelectDict.Keys
    For xIdx = 0 To xSelectDict.Count -1
        xBranchNumber = xSelectKeys(xIdx)
        If Not xFirst Then
            xSql = xSql & ", "
        End If
        xSql = xSql & "(?"
        xSql = xSql & ",?"
        xSql = xSql & ",?"
        xSql = xSql & ",?"
        xSql = xSql & ",?"
        Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
        Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
        Call xParameterList.AddNumeric(apstrPageBreakKey, 32, 0)    '改ページkey:Numeric(32, 0)
        Call xParameterList.AddNumeric((xIdx+1), 4, 0)              '枝番, numeric(4, 0) ※帳票出力用に再度採番
        '○R06_01～R06_08はxSelectDictより入力値を取得し、apLayoutInfoDictを経由することで書式変換する。
        '<R06_01, varchar(13),>
        xSql = xSql & "," & cfIIf(apLayoutInfoDict("R06_01").IsDisplay, "?", "NULL")
        If apLayoutInfoDict("R06_01").IsDisplay Then
            xContentsId = cfNullToDefault(apLayoutInfoDict("R06_01").ContentsId, "")
            If xSelectDict(xBranchNumber).Exists(xContentsId) Then
                apLayoutInfoDict("R06_01").InputValue = xSelectDict(xBranchNumber).Item(xContentsId)
            Else
                apLayoutInfoDict("R06_01").InputValue = ""
            End If
            Call xParameterList.AddVarchar(apLayoutInfoDict("R06_01").OutputValue, 13)
        End If
        '<R06_02, varchar(50),>
        xSql = xSql & "," & cfIIf(apLayoutInfoDict("R06_02").IsDisplay, "?", "NULL")
        If apLayoutInfoDict("R06_02").IsDisplay Then
            xContentsId = cfNullToDefault(apLayoutInfoDict("R06_02").ContentsId, "")
            If xSelectDict(xBranchNumber).Exists(xContentsId) Then
                apLayoutInfoDict("R06_02").InputValue = xSelectDict(xBranchNumber).Item(xContentsId)
            Else
                apLayoutInfoDict("R06_02").InputValue = ""
            End If
            Call xParameterList.AddVarchar(apLayoutInfoDict("R06_02").OutputValue, 50)
        End If
        '<R06_03, varchar(30),>
        xSql = xSql & "," & cfIIf(apLayoutInfoDict("R06_03").IsDisplay, "?", "NULL")
        If apLayoutInfoDict("R06_03").IsDisplay Then
            xContentsId = cfNullToDefault(apLayoutInfoDict("R06_03").ContentsId, "")
            If xSelectDict(xBranchNumber).Exists(xContentsId) Then
                apLayoutInfoDict("R06_03").InputValue = xSelectDict(xBranchNumber).Item(xContentsId)
            Else
                apLayoutInfoDict("R06_03").InputValue = ""
            End If
            Call xParameterList.AddVarchar(apLayoutInfoDict("R06_03").OutputValue, 30)
        End If
        '<R06_04, varchar(8),>
        xSql = xSql & "," & cfIIf(apLayoutInfoDict("R06_04").IsDisplay, "?", "NULL")
        If apLayoutInfoDict("R06_04").IsDisplay Then
            xContentsId = cfNullToDefault(apLayoutInfoDict("R06_04").ContentsId, "")
            If xSelectDict(xBranchNumber).Exists(xContentsId) Then
                apLayoutInfoDict("R06_04").InputValue = xSelectDict(xBranchNumber).Item(xContentsId)
            Else
                apLayoutInfoDict("R06_04").InputValue = ""
            End If
            Call xParameterList.AddVarchar(apLayoutInfoDict("R06_04").OutputValue, 8)
        End If
        '<R06_05, varchar(8),>
        xSql = xSql & "," & cfIIf(apLayoutInfoDict("R06_05").IsDisplay, "?", "NULL")
        If apLayoutInfoDict("R06_05").IsDisplay Then
            xContentsId = cfNullToDefault(apLayoutInfoDict("R06_05").ContentsId, "")
            If xSelectDict(xBranchNumber).Exists(xContentsId) Then
                apLayoutInfoDict("R06_05").InputValue = xSelectDict(xBranchNumber).Item(xContentsId)
            Else
                apLayoutInfoDict("R06_05").InputValue = ""
            End If
            Call xParameterList.AddVarchar(apLayoutInfoDict("R06_05").OutputValue, 8)
        End If
        '<R06_06, varchar(8),>
        xSql = xSql & "," & cfIIf(apLayoutInfoDict("R06_06").IsDisplay, "?", "NULL")
        If apLayoutInfoDict("R06_06").IsDisplay Then
            xContentsId = cfNullToDefault(apLayoutInfoDict("R06_06").ContentsId, "")
            If xSelectDict(xBranchNumber).Exists(xContentsId) Then
                apLayoutInfoDict("R06_06").InputValue = xSelectDict(xBranchNumber).Item(xContentsId)
            Else
                apLayoutInfoDict("R06_06").InputValue = ""
            End If
            Call xParameterList.AddVarchar(apLayoutInfoDict("R06_06").OutputValue, 8)
        End If
        '<R06_07, varchar(8),>
        xSql = xSql & "," & cfIIf(apLayoutInfoDict("R06_07").IsDisplay, "?", "NULL")
        If apLayoutInfoDict("R06_07").IsDisplay Then
            xContentsId = cfNullToDefault(apLayoutInfoDict("R06_07").ContentsId, "")
            If xSelectDict(xBranchNumber).Exists(xContentsId) Then
                apLayoutInfoDict("R06_07").InputValue = xSelectDict(xBranchNumber).Item(xContentsId)
            Else
                apLayoutInfoDict("R06_07").InputValue = ""
            End If
            Call xParameterList.AddVarchar(apLayoutInfoDict("R06_07").OutputValue, 8)
        End If
        '<R06_08, varchar(100),>
        xSql = xSql & "," & cfIIf(apLayoutInfoDict("R06_08").IsDisplay, "?", "NULL")
        If apLayoutInfoDict("R06_08").IsDisplay Then
            xContentsId = cfNullToDefault(apLayoutInfoDict("R06_08").ContentsId, "")
            If xSelectDict(xBranchNumber).Exists(xContentsId) Then
                apLayoutInfoDict("R06_08").InputValue = xSelectDict(xBranchNumber).Item(xContentsId)
            Else
                apLayoutInfoDict("R06_08").InputValue = ""
            End If
            Call xParameterList.AddVarchar(apLayoutInfoDict("R06_08").OutputValue, 100)
        End If
        '<R06_01_editStyle, numeric(1,0),>
        xSql = xSql & "," & cfIIf(apLayoutInfoDict("R06_01").IsDisplay, "?", "NULL")
        If apLayoutInfoDict("R06_01").IsDisplay Then Call xParameterList.AddNumeric(apLayoutInfoDict("R06_01").EditStyle, 1, 0)
        '<R06_02_editStyle, numeric(1,0),>
        xSql = xSql & "," & cfIIf(apLayoutInfoDict("R06_02").IsDisplay, "?", "NULL")
        If apLayoutInfoDict("R06_02").IsDisplay Then Call xParameterList.AddNumeric(apLayoutInfoDict("R06_02").EditStyle, 1, 0)
        '<R06_03_editStyle, numeric(1,0),>
        xSql = xSql & "," & cfIIf(apLayoutInfoDict("R06_03").IsDisplay, "?", "NULL")
        If apLayoutInfoDict("R06_03").IsDisplay Then Call xParameterList.AddNumeric(apLayoutInfoDict("R06_03").EditStyle, 1, 0)
        '<R06_04_editStyle, numeric(1,0),>
        xSql = xSql & "," & cfIIf(apLayoutInfoDict("R06_04").IsDisplay, "?", "NULL")
        If apLayoutInfoDict("R06_04").IsDisplay Then Call xParameterList.AddNumeric(apLayoutInfoDict("R06_04").EditStyle, 1, 0)
        '<R06_05_editStyle, numeric(1,0),>
        xSql = xSql & "," & cfIIf(apLayoutInfoDict("R06_05").IsDisplay, "?", "NULL")
        If apLayoutInfoDict("R06_05").IsDisplay Then Call xParameterList.AddNumeric(apLayoutInfoDict("R06_05").EditStyle, 1, 0)
        '<R06_06_editStyle, numeric(1,0),>
        xSql = xSql & "," & cfIIf(apLayoutInfoDict("R06_06").IsDisplay, "?", "NULL")
        If apLayoutInfoDict("R06_06").IsDisplay Then Call xParameterList.AddNumeric(apLayoutInfoDict("R06_06").EditStyle, 1, 0)
        '<R06_07_editStyle, numeric(1,0),>
        xSql = xSql & "," & cfIIf(apLayoutInfoDict("R06_07").IsDisplay, "?", "NULL")
        If apLayoutInfoDict("R06_07").IsDisplay Then Call xParameterList.AddNumeric(apLayoutInfoDict("R06_07").EditStyle, 1, 0)
        '<R06_08_editStyle, numeric(1,0),>
        xSql = xSql & "," & cfIIf(apLayoutInfoDict("R06_08").IsDisplay, "?", "NULL")
        If apLayoutInfoDict("R06_08").IsDisplay Then Call xParameterList.AddNumeric(apLayoutInfoDict("R06_08").EditStyle, 1, 0)
        xSql = xSql & ")"
        
        xFirst = False
    Next
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afCreateWork_TemporaryShokuzai(pdfAjax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afCreateWork_TemporaryShokuzai = True
    
End Function


Function afGetNecessityOfExpandRecipe(ByRef rblnNecessity)
'************************************************************************
'*  関数名      : Function afGetNecessityOfExpandRecipe
'*  機能概要    : レシピ展開要否チェック
'*  引数        : ByRef rblnNecessity : レシピ展開要否(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.1.12  No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetNecessityOfExpandRecipe = False
    rblnNecessity = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    Select Case aplngChouriKouteiKubun
    Case P_CON_CHOURI_KBN_HANSEIHIN '半製品食材
        xSql = xSql & "SELECT * FROM [M_企業食材] WITH(NOLOCK)"
        xSql = xSql & " WHERE [企業CD] = ?"
        xSql = xSql & " AND [企業食材CD] = ?"
        Call xParameterList.AddNumeric(aplngKigyoCode, 8, 0)    '企業CD, numeric(8, 0)
        Call xParameterList.AddVarchar(apstrMenuCode, 13)       '企業食材CD, varchar(13)
        xSql = xSql & " AND (EXISTS "
        xSql = xSql & "(SELECT * FROM [M_ﾚｼﾋﾟ] AS レシピ WITH(NOLOCK)"
        xSql = xSql & " WHERE レシピ.[企業CD] = [M_企業食材].[企業CD]"
        xSql = xSql & " AND レシピ.[ﾒﾆｭｰCD] = [M_企業食材].[企業食材CD]"
        xSql = xSql & " AND レシピ.[業態CD] = 0"
        xSql = xSql & " AND レシピ.[ﾒﾆｭｰ区分] = 1"
        xSql = xSql & " AND レシピ.[新旧区分] IN (0, 2)"
        xSql = xSql & " AND NOT EXISTS "
        xSql = xSql & "(SELECT * FROM [TMP_レシピ展開_半製品] WITH(NOLOCK)"
        xSql = xSql & " WHERE [TMP_レシピ展開_半製品].[企業CD] = [M_企業食材].[企業CD]"
        xSql = xSql & " AND [TMP_レシピ展開_半製品].[店舗CD] = 0"
        xSql = xSql & " AND [TMP_レシピ展開_半製品].[半製品企業食材CD] = [M_企業食材].[企業食材CD]"
        xSql = xSql & ")"
        xSql = xSql & ")"
        If aplngTenpoCode > 0 Then
            xSql = xSql & " OR EXISTS "
            xSql = xSql & "(SELECT * FROM [M_店舗ﾚｼﾋﾟ] AS レシピ WITH(NOLOCK)"
            xSql = xSql & " WHERE レシピ.[企業CD] = [M_企業食材].[企業CD]"
            xSql = xSql & " AND レシピ.[ﾒﾆｭｰCD] = [M_企業食材].[企業食材CD]"
            xSql = xSql & " AND レシピ.[店舗CD] = ?"
            xSql = xSql & " AND レシピ.[ﾒﾆｭｰ区分] = 1"
            xSql = xSql & " AND レシピ.[新旧区分] IN (0, 2)"
            xSql = xSql & " AND NOT EXISTS "
            xSql = xSql & "(SELECT * FROM [TMP_レシピ展開_半製品] WITH(NOLOCK)"
            xSql = xSql & " WHERE [TMP_レシピ展開_半製品].[企業CD] = [M_企業食材].[企業CD]"
            xSql = xSql & " AND [TMP_レシピ展開_半製品].[店舗CD] = ?"
            xSql = xSql & " AND [TMP_レシピ展開_半製品].[半製品企業食材CD] = [M_企業食材].[企業食材CD]"
            xSql = xSql & ")"
            xSql = xSql & ")"
            Call xParameterList.AddNumeric(aplngTenpoCode, 4, 0)    '店舗CD, numeric(4, 0)
            Call xParameterList.AddNumeric(aplngTenpoCode, 4, 0)    '店舗CD, numeric(4, 0)
        End If
        xSql = xSql & ")"
    Case P_CON_CHOURI_KBN_GYOTAI '業態メニュー
        xSql = xSql & "SELECT * FROM [M_ﾒﾆｭｰ] WITH(NOLOCK)"
        xSql = xSql & " WHERE [企業CD] = ?"
        xSql = xSql & " AND [業態CD] = ?"
        xSql = xSql & " AND [ﾒﾆｭｰCD] = ?"
        Call xParameterList.AddNumeric(aplngKigyoCode, 8, 0)        '企業CD, numeric(8, 0)
        Call xParameterList.AddNumeric(aplngGyotaiode, 4, 0)        '業態CD, numeric(4, 0)
        Call xParameterList.AddVarchar(apstrMenuCode, 20)           'ﾒﾆｭｰCD, varchar(20)
        xSql = xSql & " AND (EXISTS "
        xSql = xSql & "(SELECT * FROM [M_ﾚｼﾋﾟ] AS レシピ WITH(NOLOCK)"
        xSql = xSql & " WHERE レシピ.[企業CD] = [M_ﾒﾆｭｰ].[企業CD]"
        xSql = xSql & " AND レシピ.[ﾒﾆｭｰCD] = [M_ﾒﾆｭｰ].[ﾒﾆｭｰCD]"
        xSql = xSql & " AND レシピ.[業態CD] = [M_ﾒﾆｭｰ].[業態CD]"
        xSql = xSql & " AND レシピ.[ﾒﾆｭｰ区分] = 0"
        xSql = xSql & " AND NOT EXISTS "
        xSql = xSql & "(SELECT * FROM [TMP_レシピ展開_メニュー] WITH(NOLOCK)"
        xSql = xSql & " WHERE [TMP_レシピ展開_メニュー].[企業CD] = [M_ﾒﾆｭｰ].[企業CD]"
        xSql = xSql & " AND [TMP_レシピ展開_メニュー].[メニューCD] = [M_ﾒﾆｭｰ].[ﾒﾆｭｰCD]"
        xSql = xSql & " AND [TMP_レシピ展開_メニュー].[業態CD] = [M_ﾒﾆｭｰ].[業態CD]"
        xSql = xSql & " AND [TMP_レシピ展開_メニュー].[店舗CD] = 0"
        xSql = xSql & ")"
        xSql = xSql & ")"
        If aplngTenpoCode > 0 Then
            xSql = xSql & " OR EXISTS "
            xSql = xSql & "(SELECT * FROM [M_店舗ﾚｼﾋﾟ] AS レシピ WITH(NOLOCK)"
            xSql = xSql & " WHERE レシピ.[企業CD] = [M_ﾒﾆｭｰ].[企業CD]"
            xSql = xSql & " AND レシピ.[ﾒﾆｭｰCD] = [M_ﾒﾆｭｰ].[ﾒﾆｭｰCD]"
            xSql = xSql & " AND レシピ.[店舗CD] = ?"
            xSql = xSql & " AND レシピ.[ﾒﾆｭｰ区分] = 0"
            xSql = xSql & " AND NOT EXISTS "
            xSql = xSql & "(SELECT * FROM [TMP_レシピ展開_メニュー] WITH(NOLOCK)"
            xSql = xSql & " WHERE [TMP_レシピ展開_メニュー].[企業CD] = [M_ﾒﾆｭｰ].[企業CD]"
            xSql = xSql & " AND [TMP_レシピ展開_メニュー].[メニューCD] = [M_ﾒﾆｭｰ].[ﾒﾆｭｰCD]"
            xSql = xSql & " AND [TMP_レシピ展開_メニュー].[店舗CD] = ?"
            xSql = xSql & ")"
            xSql = xSql & ")"
            Call xParameterList.AddNumeric(aplngTenpoCode, 4, 0)    '店舗CD, numeric(4, 0)
            Call xParameterList.AddNumeric(aplngTenpoCode, 4, 0)    '店舗CD, numeric(4, 0)
        End If
        xSql = xSql & ")"
    Case P_CON_CHOURI_KBN_TENPO '店舗メニュー
        xSql = xSql & "SELECT * FROM [M_店舗ﾒﾆｭｰ] WITH(NOLOCK)"
        xSql = xSql & " INNER JOIN [M_店舗] WITH(NOLOCK)"
        xSql = xSql & " ON [M_店舗ﾒﾆｭｰ].[企業CD] = [M_店舗].[企業CD]"
        xSql = xSql & " AND [M_店舗ﾒﾆｭｰ].[店舗CD] = [M_店舗].[店舗CD]"
        xSql = xSql & " WHERE [M_店舗ﾒﾆｭｰ].[企業CD] = ?"
        xSql = xSql & " AND [M_店舗ﾒﾆｭｰ].[店舗CD] = ?"
        xSql = xSql & " AND [M_店舗ﾒﾆｭｰ].[ﾒﾆｭｰCD] = ?"
        Call xParameterList.AddNumeric(aplngKigyoCode, 8, 0)        '企業CD, numeric(8, 0)
        Call xParameterList.AddNumeric(aplngTenpoCode, 4, 0)        '店舗CD, numeric(4, 0)
        Call xParameterList.AddVarchar(apstrMenuCode, 20)           'ﾒﾆｭｰCD, varchar(20)
        xSql = xSql & " AND (EXISTS "
        xSql = xSql & "(SELECT * FROM [M_ﾚｼﾋﾟ] AS レシピ WITH(NOLOCK)"
        xSql = xSql & " WHERE レシピ.[企業CD] = [M_店舗ﾒﾆｭｰ].[企業CD]"
        xSql = xSql & " AND レシピ.[ﾒﾆｭｰCD] = [M_店舗ﾒﾆｭｰ].[ﾒﾆｭｰCD]"
        xSql = xSql & " AND レシピ.[業態CD] = [M_店舗].[業態CD]"
        xSql = xSql & " AND レシピ.[ﾒﾆｭｰ区分] = 0"
        xSql = xSql & " AND レシピ.[ﾚｼﾋﾟ区分] = 1" '1:業態･店舗共通
        xSql = xSql & ")"
        xSql = xSql & " OR EXISTS "
        xSql = xSql & "(SELECT * FROM [M_店舗ﾚｼﾋﾟ] AS レシピ WITH(NOLOCK)"
        xSql = xSql & " WHERE レシピ.[企業CD] = [M_店舗ﾒﾆｭｰ].[企業CD]"
        xSql = xSql & " AND レシピ.[ﾒﾆｭｰCD] = [M_店舗ﾒﾆｭｰ].[ﾒﾆｭｰCD]"
        xSql = xSql & " AND レシピ.[店舗CD] = [M_店舗ﾒﾆｭｰ].[店舗CD]"
        xSql = xSql & " AND レシピ.[ﾒﾆｭｰ区分] = 0"
        xSql = xSql & ")"
        xSql = xSql & ")"
        xSql = xSql & " AND NOT EXISTS "
        xSql = xSql & "(SELECT * FROM [TMP_レシピ展開_メニュー] WITH(NOLOCK)"
        xSql = xSql & " WHERE [TMP_レシピ展開_メニュー].[企業CD] = [M_店舗ﾒﾆｭｰ].[企業CD]"
        xSql = xSql & " AND [TMP_レシピ展開_メニュー].[メニューCD] = [M_店舗ﾒﾆｭｰ].[ﾒﾆｭｰCD]"
        xSql = xSql & " AND [TMP_レシピ展開_メニュー].[店舗CD] = [M_店舗ﾒﾆｭｰ].[店舗CD]"
        xSql = xSql & ")"
    End Select
    
    Set xDBResult = cfIsExistData(xSql, xParameterList, "afGetNecessityOfExpandRecipe(pdfAjax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rblnNecessity = True
    Case SQL_DATA_NONE
        rblnNecessity = False
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetNecessityOfExpandRecipe = True
    
End Function


Function afExpandRecipe()
'************************************************************************
'*  関数名      : Function afExpandRecipe
'*  機能概要    : レシピ展開実行
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.1.12  No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim xObjRecipe
    Dim xMessage
    Dim xResult
    Dim xstrGyotaiCode
    Dim xstrTenpoCode
    
    afExpandRecipe = False
    
    On Error Resume Next 'Require 'On Error Resume Next' for ExpandRecipe_Hanseihin Or ExpandRecipe_Menu
    
    Set xObjRecipe = Server.CreateObject(P_CON_COM_NAME_RECIPE)
    If err <> 0 Then
        xMessage = "【CreateObjectエラー】Server.CreateObject(""{P_CON_COM_NAME_RECIPE}"")"
        xMessage = Replace(xMessage, "{P_CON_COM_NAME_RECIPE}", P_CON_COM_NAME_RECIPE)
        Call csWriteErrorLog("afExpandRecipe(pdfAjax.asp)", xMessage)
        Exit Function
    End If
    
    Call xObjRecipe.Initialize(DB_CONNECTSTRING_MSSQL)
    If err <> 0 Then
        xMessage = "【Initializeエラー】xObjRecipe.Initialize(""{DB_CONNECTSTRING_MSSQL}"")"
        xMessage = Replace(xMessage, "{DB_CONNECTSTRING_MSSQL}", DB_CONNECTSTRING_MSSQL)
        Call csWriteErrorLog("afExpandRecipe(pdfAjax.asp)", xMessage)
        Exit Function
    End If
    
    Call xObjRecipe.InitializeLogSetting(Server.MapPath("/errlog/"), agblnDebugMode)
    If err <> 0 Then
        xMessage = "【InitializeLogSettingエラー】xObjRecipe.InitializeLogSetting(""{vLogFolder}"", {vDebugMode})"
        xMessage = Replace(xMessage, "{vLogFolder}", Server.MapPath("/errlog/"))
        xMessage = Replace(xMessage, "{vDebugMode}", agblnDebugMode)
        Call csWriteErrorLog("afExpandRecipe(pdfAjax.asp)", xMessage)
        Exit Function
    End If
    
    If aplngChouriKouteiKubun = P_CON_CHOURI_KBN_HANSEIHIN Then
        '半製品レシピ展開実行
        xMessage = "xObjRecipe.ExpandRecipe_Hanseihin(""{vSessionId}"", ""{vCreateDate}"", {vKigyoCode}, {vTenpoCode}, ""{vKigyoShokuzaiCode}"")"
        xMessage = Replace(xMessage, "{vSessionId}", Session.SessionID)
        xMessage = Replace(xMessage, "{vCreateDate}", apstrWorkCreateDate)
        xMessage = Replace(xMessage, "{vKigyoCode}", aplngKigyoCode)
        xMessage = Replace(xMessage, "{vTenpoCode}", aplngTenpoCode)
        xMessage = Replace(xMessage, "{vKigyoShokuzaiCode}", apstrMenuCode)
        Call csWriteDebugLog("afExpandRecipe(pdfAjax.asp)", xMessage)
        xResult = xObjRecipe.ExpandRecipe_Hanseihin(Session.SessionID, apstrWorkCreateDate, aplngKigyoCode, aplngTenpoCode, apstrMenuCode)
    Else
        'メニューレシピ展開実行
        xstrGyotaiCode = cfIIf(aplngGyotaiode > 0, CStr(aplngGyotaiode), "")
        xstrTenpoCode = cfIIf(aplngTenpoCode > 0, CStr(aplngTenpoCode), "")
        xMessage = "xObjRecipe.ExpandRecipe_Menu(""{vSessionId}"", ""{vCreateDate}"", {vKigyoCode}, {vGyotaiCode}, {vTenpoCode}, ""{vMenuCode}"")"
        xMessage = Replace(xMessage, "{vSessionId}", Session.SessionID)
        xMessage = Replace(xMessage, "{vCreateDate}", apstrWorkCreateDate)
        xMessage = Replace(xMessage, "{vKigyoCode}", aplngKigyoCode)
        xMessage = Replace(xMessage, "{vGyotaiCode}", xstrGyotaiCode)
        xMessage = Replace(xMessage, "{vTenpoCode}", xstrTenpoCode)
        xMessage = Replace(xMessage, "{vMenuCode}", apstrMenuCode)
        Call csWriteDebugLog("afExpandRecipe(pdfAjax.asp)", xMessage)
        xResult = xObjRecipe.ExpandRecipe_Menu(Session.SessionID, apstrWorkCreateDate, aplngKigyoCode, xstrGyotaiCode, xstrTenpoCode, apstrMenuCode)
    End If
    If err <> 0 Or xResult <> 0 Then
        xMessage = "【レシピ展開エラー:" & xResult & "】" & xMessage
        Call csWriteErrorLog("afExpandRecipe(pdfAjax.asp)", xMessage)
        Exit Function
    End If
    Set xObjRecipe = Nothing
    On Error GoTo 0
    
    afExpandRecipe = True
    
End Function


Function afGetBaseDate(ByRef rstrBaseDate)
'************************************************************************
'*  関数名      : Function afGetBaseDate
'*  機能概要    : 基準日の取得
'*  引数        : ByRef rstrBaseDate : 基準日(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.1.12  No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetBaseDate = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    Select Case aplngChouriKouteiKubun
    Case P_CON_CHOURI_KBN_HANSEIHIN '半製品食材
        xSql = xSql & "SELECT"
        Select Case aplngNewOrOldKubun
        Case P_CON_NEWOLD_KUBUN_COMMON '共通
            xSql = xSql & " CASE"
            xSql = xSql & " WHEN 半製品取扱開始日 > CONVERT(varchar, GETDATE(), 111)"
            xSql = xSql & " THEN 半製品取扱開始日"
            xSql = xSql & " WHEN 新半製品開始日 <= CONVERT(varchar, GETDATE(), 111)"
            xSql = xSql & " THEN CONVERT(varchar, DATEADD(DAY,-1,新半製品開始日), 111)"
            xSql = xSql & " WHEN 半製品取扱終了日 < CONVERT(varchar, GETDATE(), 111)"
            xSql = xSql & " THEN 半製品取扱終了日"
            xSql = xSql & " ELSE CONVERT(varchar, GETDATE(), 111)"
            xSql = xSql & " END AS 基準日"
        Case P_CON_NEWOLD_KUBUN_NEW '新
            xSql = xSql & " CASE"
            xSql = xSql & " WHEN 新半製品開始日 > CONVERT(varchar, GETDATE(), 111)"
            xSql = xSql & " THEN 新半製品開始日"
            xSql = xSql & " WHEN 半製品取扱終了日 < CONVERT(varchar, GETDATE(), 111)"
            xSql = xSql & " THEN 半製品取扱終了日"
            xSql = xSql & " ELSE CONVERT(varchar, GETDATE(), 111)"
            xSql = xSql & " END AS 基準日"
        End Select
        xSql = xSql & " FROM [M_企業食材] WITH(NOLOCK)"
        xSql = xSql & " WHERE EXISTS "
        xSql = xSql & "(SELECT * FROM [C_調理工程表] WITH(NOLOCK)"
        xSql = xSql & " WHERE [C_調理工程表].[調理工程表ID] = ?"
        xSql = xSql & " AND [C_調理工程表].[企業CD] = [M_企業食材].[企業CD]"
        xSql = xSql & " AND [C_調理工程表].[ﾒﾆｭｰCD] = [M_企業食材].[企業食材CD]"
        xSql = xSql & ")"
        Call xParameterList.AddNumeric(apstrKouteihyoId, 32, 0) '調理工程表ID, numeric(32, 0)
    Case P_CON_CHOURI_KBN_GYOTAI '業態メニュー
        xSql = xSql & "SELECT"
        Select Case aplngNewOrOldKubun
        Case P_CON_NEWOLD_KUBUN_COMMON '共通
            xSql = xSql & " CASE"
            xSql = xSql & " WHEN [予約日] > CONVERT(varchar, GETDATE(), 111)"
            xSql = xSql & " THEN [予約日]"
            xSql = xSql & " WHEN [新予約日] <= CONVERT(varchar, GETDATE(), 111)"
            xSql = xSql & " THEN CONVERT(varchar, DATEADD(DAY,-1,[新予約日]), 111)"
            xSql = xSql & " WHEN [終了日] < CONVERT(varchar, GETDATE(), 111)"
            xSql = xSql & " THEN [終了日]"
            xSql = xSql & " ELSE CONVERT(varchar, GETDATE(), 111)"
            xSql = xSql & " END AS 基準日"
        Case P_CON_NEWOLD_KUBUN_NEW '新
            xSql = xSql & " CASE"
            xSql = xSql & " WHEN [新予約日] > CONVERT(varchar, GETDATE(), 111)"
            xSql = xSql & " THEN [新予約日]"
            xSql = xSql & " WHEN [終了日] < CONVERT(varchar, GETDATE(), 111)"
            xSql = xSql & " THEN [終了日]"
            xSql = xSql & " ELSE CONVERT(varchar, GETDATE(), 111)"
            xSql = xSql & " END AS 基準日"
        End Select
        xSql = xSql & " FROM [M_ﾒﾆｭｰ] WITH(NOLOCK)"
        xSql = xSql & " WHERE EXISTS "
        xSql = xSql & "(SELECT * FROM [C_調理工程表] WITH(NOLOCK)"
        xSql = xSql & " WHERE [C_調理工程表].[調理工程表ID] = ?"
        xSql = xSql & " AND [C_調理工程表].[企業CD] = [M_ﾒﾆｭｰ].[企業CD]"
        xSql = xSql & " AND [C_調理工程表].[業態CD] = [M_ﾒﾆｭｰ].[業態CD]"
        xSql = xSql & " AND [C_調理工程表].[ﾒﾆｭｰCD] = [M_ﾒﾆｭｰ].[ﾒﾆｭｰCD]"
        xSql = xSql & ")"
        Call xParameterList.AddNumeric(apstrKouteihyoId, 32, 0) '調理工程表ID, numeric(32, 0)
    Case P_CON_CHOURI_KBN_TENPO '店舗メニュー
        xSql = xSql & "SELECT"
        Select Case aplngNewOrOldKubun
        Case P_CON_NEWOLD_KUBUN_COMMON '共通
            xSql = xSql & " CASE"
            xSql = xSql & " WHEN [予約日] > CONVERT(varchar, GETDATE(), 111)"
            xSql = xSql & " THEN [予約日]"
            xSql = xSql & " WHEN [新予約日] <= CONVERT(varchar, GETDATE(), 111)"
            xSql = xSql & " THEN CONVERT(varchar, DATEADD(DAY,-1,[新予約日]), 111)"
            xSql = xSql & " WHEN [終了日] < CONVERT(varchar, GETDATE(), 111)"
            xSql = xSql & " THEN [終了日]"
            xSql = xSql & " ELSE CONVERT(varchar, GETDATE(), 111)"
            xSql = xSql & " END AS 基準日"
        Case P_CON_NEWOLD_KUBUN_NEW '新
            xSql = xSql & " CASE"
            xSql = xSql & " WHEN [新予約日] > CONVERT(varchar, GETDATE(), 111)"
            xSql = xSql & " THEN [新予約日]"
            xSql = xSql & " WHEN [終了日] < CONVERT(varchar, GETDATE(), 111)"
            xSql = xSql & " THEN [終了日]"
            xSql = xSql & " ELSE CONVERT(varchar, GETDATE(), 111)"
            xSql = xSql & " END AS 基準日"
        End Select
        xSql = xSql & " FROM [M_店舗ﾒﾆｭｰ] WITH(NOLOCK)"
        xSql = xSql & " WHERE EXISTS "
        xSql = xSql & "(SELECT * FROM [C_調理工程表] WITH(NOLOCK)"
        xSql = xSql & " WHERE [C_調理工程表].[調理工程表ID] = ?"
        xSql = xSql & " AND [C_調理工程表].[企業CD] = [M_店舗ﾒﾆｭｰ].[企業CD]"
        xSql = xSql & " AND [C_調理工程表].[店舗CD] = [M_店舗ﾒﾆｭｰ].[店舗CD]"
        xSql = xSql & " AND [C_調理工程表].[ﾒﾆｭｰCD] = [M_店舗ﾒﾆｭｰ].[ﾒﾆｭｰCD]"
        xSql = xSql & ")"
        Call xParameterList.AddNumeric(apstrKouteihyoId, 32, 0) '調理工程表ID, numeric(32, 0)
    End Select
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetBaseDate(pdfAjax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rstrBaseDate = CStr(xDBResult.FirstData)
    Case SQL_DATA_NONE
        rstrBaseDate = cfFormatDateYMD(Now)
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetBaseDate = True
    
End Function


Function afGetColIdxBySource(ByVal vContentsId)
'************************************************************************
'*  関数名      : Function afGetColIdxBySource
'*  機能概要    : レイアウト定義に合わせて使用食材データ取得するafCreateWork_TemporaryShokuzaiのSQL用の列INDEX取得処理
'*  引数        : ByVal vContentsId : 表示内容ID(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.1.12  No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Select Case vContentsId
    Case "企業食材CD"
       afGetColIdxBySource = 0
    Case "企業食材名称"
       afGetColIdxBySource = 1
    Case "仕入先名称"
       afGetColIdxBySource = 2
    Case "食材使用量"
       afGetColIdxBySource = 3
    Case "食材調理単位"
       afGetColIdxBySource = 4
    Case "食材単価"
       afGetColIdxBySource = 5
    Case "食材金額"
       afGetColIdxBySource = 6
    Case "食材廃棄率"
       afGetColIdxBySource = 7
    Case "食材歩留率"
       afGetColIdxBySource = 8
    Case "規格"
       afGetColIdxBySource = 9
    Case "自社管理項目"
       afGetColIdxBySource = 10
    Case "食材備考"
       afGetColIdxBySource = 11
    Case Else
        afGetColIdxBySource = -1
    End Select
End Function



Function afCreateWork_TemporaryKoutei()
'************************************************************************
'*  関数名      : Function afCreateWork_TemporaryKoutei()
'*  機能概要    : 中間テーブル[WC_調理工程帳票出力_調理工程]作成
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 17.1.12  No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim xSelectDict     '調理工程データの格納ディクショナリ（キー：枝番、値：ディクショナリ(キー:表示内容ID,値:入力値)）
    Dim xSelectKeys     'xSelectDictのキー配列
    Dim xBranchNumber   '枝番
    Dim xContentsId     '表示内容ID
    Dim xInputValue     '入力値
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xFirst
    Dim xIdx
    
    afCreateWork_TemporaryKoutei = False
    
    Set xParameterList = New ParameterList
    'SQL文(調理工程データ取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [枝番]"
    xSql = xSql & ",[表示内容ID]"
    xSql = xSql & ",[入力値]"
    Select Case apstrProcId
    Case "tmfk80"
        xSql = xSql & " FROM [MNT_調理工程サンプル詳細] WITH(NOLOCK)"
    Case "tcf080"
        If apstrKouteihyoId > "" Then
            xSql = xSql & " FROM [C_調理工程表詳細] WITH(NOLOCK)"
        End If
        If apstrKouteiHistId > "" Then
            xSql = xSql & " FROM [C_履歴_調理工程表詳細] WITH(NOLOCK)"
        End If
    Case "tcf090"
        xSql = xSql & " FROM [WC_調理工程表詳細] WITH(NOLOCK)"
    End Select
    xSql = xSql & " WHERE [表示内容ID] IN (?, ?)"
    Call xParameterList.AddVarchar(cfNullToDefault(apLayoutInfoDict("R09_01").ContentsId, ""), 8)
    Call xParameterList.AddVarchar(cfNullToDefault(apLayoutInfoDict("R09_02").ContentsId, ""), 8)
    Select Case apstrProcId
    Case "tmfk80"
    Case "tcf080"
        If apstrKouteihyoId > "" Then
            xSql = xSql & " AND [調理工程表ID] = ?"
            Call xParameterList.AddNumeric(apstrKouteihyoId, 32, 0)     '調理工程表ID:Numeric(32, 0)
        End If
        If apstrKouteiHistId > "" Then
            xSql = xSql & " AND [調理工程表履歴ID] = ?"
            Call xParameterList.AddNumeric(apstrKouteiHistId, 32, 0)    '調理工程表履歴ID:Numeric(32, 0)
        End If
    Case "tcf090"
        xSql = xSql & " AND [SESSIONID] = ?"
        xSql = xSql & " AND [作成日時] = ?"
        xSql = xSql & " AND [サーバー名] = ?"
        Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
        Call xParameterList.AddVarchar(apstrRefWorkCreateDate, 19)  '作成日時, varchar(19)
        Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    End Select
    xSql = xSql & " ORDER BY"
    xSql = xSql & " [枝番]"
    xSql = xSql & ",[表示内容ID]"
    
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afCreateWork_TemporaryKoutei(pdfAjax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        Set xSelectDict = CreateObject("Scripting.Dictionary")
        For xIdx = 0 To xDBResult.RecordCnt - 1
            xBranchNumber = CStr(xDBResult.RecordTbl(0, xIdx))
            xContentsId   = CStr(xDBResult.RecordTbl(1, xIdx))
            xInputValue   = CStr(xDBResult.RecordTbl(2, xIdx))
            If Not xSelectDict.Exists(xBranchNumber) Then
                Set xSelectDict(xBranchNumber) = CreateObject("Scripting.Dictionary")
            End If
            xSelectDict(xBranchNumber).Add xContentsId, xInputValue
        Next
    Case SQL_DATA_NONE
        afCreateWork_TemporaryKoutei = True
        Call csWriteDebugLog("afCreateWork_TemporaryKoutei(pdfAjax.asp)", "SQL_DATA_NONE")
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()
    
    xFirst = True
    'SQL文(中間テーブル[WC_調理工程帳票出力_調理工程]作成)
    xSql = ""
    xSql = xSql & "INSERT INTO [WC_調理工程帳票出力_調理工程]"
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[改ページkey]"
    xSql = xSql & ",[枝番]"
    xSql = xSql & ",[R09_01]"
    xSql = xSql & ",[R09_02]"
    xSql = xSql & ") VALUES "
    xSelectKeys = xSelectDict.Keys
    For xIdx = 0 To xSelectDict.Count -1
        xBranchNumber = xSelectKeys(xIdx)
        If Not xFirst Then
            xSql = xSql & ", "
        End If
        xSql = xSql & "(?"
        xSql = xSql & ",?"
        xSql = xSql & ",?"
        xSql = xSql & ",?"
        xSql = xSql & ",?"
        Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
        Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
        Call xParameterList.AddNumeric(apstrPageBreakKey, 32, 0)    '改ページkey:Numeric(32, 0)
        Call xParameterList.AddNumeric((xIdx+1), 4, 0)              '枝番, numeric(4, 0) ※帳票出力用に再度採番
        '○R09_01～R09_02はxSelectDictより入力値を取得し、apLayoutInfoDictを経由することで書式変換する。
        '<R09_01, varchar(200),>
        xSql = xSql & "," & cfIIf(apLayoutInfoDict("R09_01").IsDisplay, "(SELECT [ファイルパス] FROM [M_アップロードファイル管理] WHERE CONVERT(varchar, [ファイルID]) = ?)", "NULL")
        If apLayoutInfoDict("R09_01").IsDisplay Then
            xContentsId = cfNullToDefault(apLayoutInfoDict("R09_01").ContentsId, "")
            If xSelectDict(xBranchNumber).Exists(xContentsId) Then
                apLayoutInfoDict("R09_01").InputValue = xSelectDict(xBranchNumber).Item(xContentsId)
            Else
                apLayoutInfoDict("R09_01").InputValue = ""
            End If
            Call xParameterList.AddVarchar(apLayoutInfoDict("R09_01").OutputValue, 32)  'ファイルID, numeric(32, 0)
        End If
        '<R09_02, varchar(720),>
        xSql = xSql & "," & cfIIf(apLayoutInfoDict("R09_02").IsDisplay, "?", "NULL")
        If apLayoutInfoDict("R09_02").IsDisplay Then
            xContentsId = cfNullToDefault(apLayoutInfoDict("R09_02").ContentsId, "")
            If xSelectDict(xBranchNumber).Exists(xContentsId) Then
                apLayoutInfoDict("R09_02").InputValue = xSelectDict(xBranchNumber).Item(xContentsId)
            Else
                apLayoutInfoDict("R09_02").InputValue = ""
            End If
            Call xParameterList.AddVarchar(apLayoutInfoDict("R09_02").OutputValue, 720)
        End If
        xSql = xSql & ")"
        
        xFirst = False
    Next
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afCreateWork_TemporaryKoutei(pdfAjax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afCreateWork_TemporaryKoutei = True
    
End Function


Function afCreateWork_ForSVFWork()
'************************************************************************
'*  関数名      : Function afCreateWork_ForSVFWork()
'*  機能概要    : SVF用ワークテーブル作成
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 17.1.12  No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'*              : Rev 23.4.12  V2A9-98 食の安心情報サービス　リニューアル（s-1162） by 白水
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xPagePerIndex
    
    afCreateWork_ForSVFWork = False
    
    xPagePerIndex = 1
    
    Set xParameterList = New ParameterList
    'SQL文(中間テーブル[WC_調理工程帳票出力]より、行タイプ＝1（R01_*～R05_*）のレコードを登録する)
    xSql = ""
    Select Case apstrPdfType
    Case "tcr120_1"
        '[SVC_調理工程表_1]のレコード作成
        xSql = xSql & "INSERT INTO [SVC_調理工程表_1] "
    Case "tcr120_2"
        '[SVC_調理工程表_2]のレコード作成
        xSql = xSql & "INSERT INTO [SVC_調理工程表_2] "
    End Select
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[改ページkey]"
    xSql = xSql & ",[業態CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[ﾒﾆｭｰCD]"
    xSql = xSql & ",[ページ毎INDEX]"
    xSql = xSql & ",[行タイプ]"
    xSql = xSql & ",[R00_00_label]"
    xSql = xSql & ",[R00_01_label]"
    xSql = xSql & ",[R00_01]"
    xSql = xSql & ",[R00_02]"
    xSql = xSql & ",[R00_03]"
    xSql = xSql & ",[R01_01_display]"
    xSql = xSql & ",[R01_02_display]"
    xSql = xSql & ",[R01_03_display]"
    xSql = xSql & ",[R01_04_display]"
    xSql = xSql & ",[R01_05_display]"
    xSql = xSql & ",[R01_06_display]"
    xSql = xSql & ",[R01_01_label]"
    xSql = xSql & ",[R01_02_label]"
    xSql = xSql & ",[R01_03_label]"
    xSql = xSql & ",[R01_04_label]"
    xSql = xSql & ",[R01_05_label]"
    xSql = xSql & ",[R01_06_label]"
    xSql = xSql & ",[R01_06]"
    xSql = xSql & ",[R01_06_editStyle]"
    xSql = xSql & ",[R02_01_label]"
    xSql = xSql & ",[R02_02_label]"
    xSql = xSql & ",[R02_03_label]"
    xSql = xSql & ",[R02_04_label]"
    xSql = xSql & ",[R02_05_label]"
    xSql = xSql & ",[R02_06_label]"
    xSql = xSql & ",[R02_07_label]"
    xSql = xSql & ",[R02_08_label]"
    xSql = xSql & ",[R02_09_label]"
    xSql = xSql & ",[R02_01]"
    xSql = xSql & ",[R02_02]"
    xSql = xSql & ",[R02_03]"
    xSql = xSql & ",[R02_04]"
    xSql = xSql & ",[R02_05]"
    xSql = xSql & ",[R02_06]"
    xSql = xSql & ",[R02_07]"
    xSql = xSql & ",[R02_08]"
    xSql = xSql & ",[R02_09]"
    xSql = xSql & ",[R02_02_editStyle]"
    xSql = xSql & ",[R02_03_editStyle]"
    xSql = xSql & ",[R02_04_editStyle]"
    xSql = xSql & ",[R02_05_editStyle]"
    xSql = xSql & ",[R02_06_editStyle]"
    xSql = xSql & ",[R02_07_editStyle]"
    xSql = xSql & ",[R03_01_label]"
    xSql = xSql & ",[R03_02_label]"
    xSql = xSql & ",[R03_03_label]"
    xSql = xSql & ",[R03_01]"
    xSql = xSql & ",[R03_02]"
    xSql = xSql & ",[R03_03]"
    xSql = xSql & ",[R03_01_editStyle]"
    xSql = xSql & ",[R03_02_editStyle]"
    xSql = xSql & ",[R03_03_editStyle]"
    xSql = xSql & ",[R04_01_label]"
    xSql = xSql & ",[R04_02_label]"
    xSql = xSql & ",[R04_03_label]"
    xSql = xSql & ",[R04_01]"
    xSql = xSql & ",[R04_02]"
    xSql = xSql & ",[R04_03]"
    xSql = xSql & ",[R04_01_editStyle]"
    xSql = xSql & ",[R04_02_editStyle]"
    xSql = xSql & ",[R04_03_editStyle]"
    xSql = xSql & ",[R05_00_label]"
    Select Case apstrPdfType
    Case "tcr120_1"
        '[SVC_調理工程表_1]
        xSql = xSql & ",[R05_02_label]"
        xSql = xSql & ",[R05_04_label]"
        xSql = xSql & ",[R05_05_label]"
        xSql = xSql & ",[R05_06_label]"
        xSql = xSql & ",[R05_07_label]"
    Case "tcr120_2"
        '[SVC_調理工程表_2]
        xSql = xSql & ",[R05_01_label]"
        xSql = xSql & ",[R05_02_label]"
        xSql = xSql & ",[R05_03_label]"
        xSql = xSql & ",[R05_04_label]"
        xSql = xSql & ",[R05_05_label]"
        xSql = xSql & ",[R05_06_label]"
        xSql = xSql & ",[R05_07_label]"
        xSql = xSql & ",[R05_08_label]"
    End Select
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " ワークメイン.[SESSIONID]"
    xSql = xSql & ",ワークメイン.[作成日時]"
    xSql = xSql & ",ワークメイン.[サーバー名]"
    xSql = xSql & ",ワークメイン.[改ページkey]"
    xSql = xSql & ",ワークメイン.[業態CD]"
    xSql = xSql & ",ワークメイン.[店舗CD]"
    xSql = xSql & ",ワークメイン.[ﾒﾆｭｰCD]"
    xSql = xSql & ",? AS ページ毎INDEX"
    Call xParameterList.AddNumeric(xPagePerIndex, 8, 0)     'ページ毎INDEX, numeric(8,0)
    xSql = xSql & ",1"  	'<行タイプ, int,>
    xSql = xSql & ",ワークメイン.[R00_00_label]"
    xSql = xSql & ",ワークメイン.[R00_01_label]"
    xSql = xSql & ",ワークメイン.[R00_01]"
    xSql = xSql & ",ワークメイン.[R00_02]"
    Select Case apstrProcId
    Case "tmfk80"
        xSql = xSql & ",0 "
    Case "tcf080","tcf090"
        xSql = xSql & ",? "
        Call xParameterList.AddNumeric(aplngZeiHyojiKbn, 1, 0)           '税表示区分
    End Select
    xSql = xSql & ",ワークメイン.[R01_01_display]"
    xSql = xSql & ",ワークメイン.[R01_02_display]"
    xSql = xSql & ",ワークメイン.[R01_03_display]"
    xSql = xSql & ",ワークメイン.[R01_04_display]"
    xSql = xSql & ",ワークメイン.[R01_05_display]"
    xSql = xSql & ",ワークメイン.[R01_06_display]"
    xSql = xSql & ",ワークメイン.[R01_01_label]"
    xSql = xSql & ",ワークメイン.[R01_02_label]"
    xSql = xSql & ",ワークメイン.[R01_03_label]"
    xSql = xSql & ",ワークメイン.[R01_04_label]"
    xSql = xSql & ",ワークメイン.[R01_05_label]"
    xSql = xSql & ",ワークメイン.[R01_06_label]"
    xSql = xSql & ",ワークメイン.[R01_06]"
    xSql = xSql & ",ワークメイン.[R01_06_editStyle]"
    xSql = xSql & ",ワークメイン.[R02_01_label]"
    xSql = xSql & ",ワークメイン.[R02_02_label]"
    xSql = xSql & ",ワークメイン.[R02_03_label]"
    xSql = xSql & ",ワークメイン.[R02_04_label]"
    xSql = xSql & ",ワークメイン.[R02_05_label]"
    xSql = xSql & ",ワークメイン.[R02_06_label]"
    xSql = xSql & ",ワークメイン.[R02_07_label]"
    xSql = xSql & ",ワークメイン.[R02_08_label]"
    xSql = xSql & ",ワークメイン.[R02_09_label]"
    xSql = xSql & ",ワークメイン.[R02_01]"
    xSql = xSql & ",ワークメイン.[R02_02]"
    xSql = xSql & ",ワークメイン.[R02_03]"
    xSql = xSql & ",ワークメイン.[R02_04]"
    xSql = xSql & ",ワークメイン.[R02_05]"
    xSql = xSql & ",ワークメイン.[R02_06]"
    xSql = xSql & ",ワークメイン.[R02_07]"
    xSql = xSql & ",ワークメイン.[R02_08]"
    xSql = xSql & ",ワークメイン.[R02_09]"
    xSql = xSql & ",ワークメイン.[R02_02_editStyle]"
    xSql = xSql & ",ワークメイン.[R02_03_editStyle]"
    xSql = xSql & ",ワークメイン.[R02_04_editStyle]"
    xSql = xSql & ",ワークメイン.[R02_05_editStyle]"
    xSql = xSql & ",ワークメイン.[R02_06_editStyle]"
    xSql = xSql & ",ワークメイン.[R02_07_editStyle]"
    xSql = xSql & ",ワークメイン.[R03_01_label]"
    xSql = xSql & ",ワークメイン.[R03_02_label]"
    xSql = xSql & ",ワークメイン.[R03_03_label]"
    xSql = xSql & ",ワークメイン.[R03_01]"
    xSql = xSql & ",ワークメイン.[R03_02]"
    xSql = xSql & ",ワークメイン.[R03_03]"
    xSql = xSql & ",ワークメイン.[R03_01_editStyle]"
    xSql = xSql & ",ワークメイン.[R03_02_editStyle]"
    xSql = xSql & ",ワークメイン.[R03_03_editStyle]"
    xSql = xSql & ",ワークメイン.[R04_01_label]"
    xSql = xSql & ",ワークメイン.[R04_02_label]"
    xSql = xSql & ",ワークメイン.[R04_03_label]"
    xSql = xSql & ",ワークメイン.[R04_01]"
    xSql = xSql & ",ワークメイン.[R04_02]"
    xSql = xSql & ",ワークメイン.[R04_03]"
    xSql = xSql & ",ワークメイン.[R04_01_editStyle]"
    xSql = xSql & ",ワークメイン.[R04_02_editStyle]"
    xSql = xSql & ",ワークメイン.[R04_03_editStyle]"
    xSql = xSql & ",ワークメイン.[R05_00_label]"
    Select Case apstrPdfType
    Case "tcr120_1"
        '[SVC_調理工程表_1]
        xSql = xSql & ",ワークメイン.[R05_02_label]"
        xSql = xSql & ",ワークメイン.[R05_04_label]"
        xSql = xSql & ",ワークメイン.[R05_05_label]"
        xSql = xSql & ",ワークメイン.[R05_06_label]"
        xSql = xSql & ",ワークメイン.[R05_07_label]"
    Case "tcr120_2"
        '[SVC_調理工程表_2]
        xSql = xSql & ",ワークメイン.[R05_01_label]"
        xSql = xSql & ",ワークメイン.[R05_02_label]"
        xSql = xSql & ",ワークメイン.[R05_03_label]"
        xSql = xSql & ",ワークメイン.[R05_04_label]"
        xSql = xSql & ",ワークメイン.[R05_05_label]"
        xSql = xSql & ",ワークメイン.[R05_06_label]"
        xSql = xSql & ",ワークメイン.[R05_07_label]"
        xSql = xSql & ",ワークメイン.[R05_08_label]"
    End Select
    xSql = xSql & " FROM [WC_調理工程帳票出力] AS ワークメイン WITH(NOLOCK)"
    xSql = xSql & " WHERE ワークメイン.[SESSIONID] = ?"
    xSql = xSql & " AND ワークメイン.[作成日時] = ?"
    xSql = xSql & " AND ワークメイン.[サーバー名] = ?"
    xSql = xSql & " AND ワークメイン.[改ページkey] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(apstrPageBreakKey, 32, 0)    '改ページkey:Numeric(32, 0)
    
    'INSERT実行-1
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afCreateWork_ForSVFWork(pdfAjax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear
    xPagePerIndex = xPagePerIndex + xDBResult.RecordCnt
    
    
    'SQL文(中間テーブル[WC_調理工程帳票出力_使用食材]より、行タイプ＝2（R06_*）のレコードを登録する)
    xSql = ""
    Select Case apstrPdfType
    Case "tcr120_1"
        '[SVC_調理工程表_1]のレコード作成
        xSql = xSql & "INSERT INTO [SVC_調理工程表_1] "
    Case "tcr120_2"
        '[SVC_調理工程表_2]のレコード作成
        xSql = xSql & "INSERT INTO [SVC_調理工程表_2] "
    End Select
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[改ページkey]"
    xSql = xSql & ",[業態CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[ﾒﾆｭｰCD]"
    xSql = xSql & ",[ページ毎INDEX]"
    xSql = xSql & ",[行タイプ]"
    xSql = xSql & ",[R00_00_label]"
    xSql = xSql & ",[R00_01_label]"
    xSql = xSql & ",[R00_01]"
    xSql = xSql & ",[R00_02]"
    xSql = xSql & ",[R00_03]"
    Select Case apstrPdfType
    Case "tcr120_1"
        '[SVC_調理工程表_1]
        xSql = xSql & ",[R06_02]"
        xSql = xSql & ",[R06_04]"
        xSql = xSql & ",[R06_05]"
        xSql = xSql & ",[R06_06]"
        xSql = xSql & ",[R06_07]"
        xSql = xSql & ",[R06_22]"
        xSql = xSql & ",[R06_24]"
        xSql = xSql & ",[R06_25]"
        xSql = xSql & ",[R06_26]"
        xSql = xSql & ",[R06_27]"
        xSql = xSql & ",[R06_02_editStyle]"
        xSql = xSql & ",[R06_04_editStyle]"
        xSql = xSql & ",[R06_05_editStyle]"
        xSql = xSql & ",[R06_06_editStyle]"
        xSql = xSql & ",[R06_07_editStyle]"
    Case "tcr120_2"
        '[SVC_調理工程表_2]
        xSql = xSql & ",[R06_01]"
        xSql = xSql & ",[R06_02]"
        xSql = xSql & ",[R06_03]"
        xSql = xSql & ",[R06_04]"
        xSql = xSql & ",[R06_05]"
        xSql = xSql & ",[R06_06]"
        xSql = xSql & ",[R06_07]"
        xSql = xSql & ",[R06_08]"
        xSql = xSql & ",[R06_01_editStyle]"
        xSql = xSql & ",[R06_02_editStyle]"
        xSql = xSql & ",[R06_03_editStyle]"
        xSql = xSql & ",[R06_04_editStyle]"
        xSql = xSql & ",[R06_05_editStyle]"
        xSql = xSql & ",[R06_06_editStyle]"
        xSql = xSql & ",[R06_07_editStyle]"
        xSql = xSql & ",[R06_08_editStyle]"
    End Select
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " ワークメイン.[SESSIONID]"
    xSql = xSql & ",ワークメイン.[作成日時]"
    xSql = xSql & ",ワークメイン.[サーバー名]"
    xSql = xSql & ",ワークメイン.[改ページkey]"
    xSql = xSql & ",ワークメイン.[業態CD]"
    xSql = xSql & ",ワークメイン.[店舗CD]"
    xSql = xSql & ",ワークメイン.[ﾒﾆｭｰCD]"
    Select Case apstrPdfType
    Case "tcr120_1"
        xSql = xSql & ",FLOOR((使用食材ODD.[枝番] - 1) / 2) + ? AS ページ毎INDEX"
        Call xParameterList.AddNumeric(xPagePerIndex, 8, 0)     'ページ毎INDEX, numeric(8,0)
    Case "tcr120_2"
        xSql = xSql & ",使用食材.[枝番] + ? - 1 AS ページ毎INDEX"
        Call xParameterList.AddNumeric(xPagePerIndex, 8, 0)     'ページ毎INDEX, numeric(8,0)
    End Select
    xSql = xSql & ",2"  	'<行タイプ, int,>
    xSql = xSql & ",ワークメイン.[R00_00_label]"
    xSql = xSql & ",ワークメイン.[R00_01_label]"
    xSql = xSql & ",ワークメイン.[R00_01]"
    xSql = xSql & ",ワークメイン.[R00_02]"
    Select Case apstrProcId
    Case "tmfk80"
        xSql = xSql & ",0 "
    Case "tcf080","tcf090"
        xSql = xSql & ",? "
        Call xParameterList.AddNumeric(aplngZeiHyojiKbn, 1, 0)           '税表示区分
    End Select

    Select Case apstrPdfType
    Case "tcr120_1"
        '[SVC_調理工程表_1]
        xSql = xSql & ",使用食材ODD.[R06_02] AS R06_02"
        xSql = xSql & ",使用食材ODD.[R06_04] AS R06_04"
        xSql = xSql & ",使用食材ODD.[R06_05] AS R06_05"
        xSql = xSql & ",使用食材ODD.[R06_06] AS R06_06"
        xSql = xSql & ",使用食材ODD.[R06_07] AS R06_07"
        xSql = xSql & ",使用食材EVEN.[R06_02] AS R06_22"
        xSql = xSql & ",使用食材EVEN.[R06_04] AS R06_24"
        xSql = xSql & ",使用食材EVEN.[R06_05] AS R06_25"
        xSql = xSql & ",使用食材EVEN.[R06_06] AS R06_26"
        xSql = xSql & ",使用食材EVEN.[R06_07] AS R06_27"
        xSql = xSql & ",使用食材ODD.[R06_02_editStyle]"
        xSql = xSql & ",使用食材ODD.[R06_04_editStyle]"
        xSql = xSql & ",使用食材ODD.[R06_05_editStyle]"
        xSql = xSql & ",使用食材ODD.[R06_06_editStyle]"
        xSql = xSql & ",使用食材ODD.[R06_07_editStyle]"
    Case "tcr120_2"
        '[SVC_調理工程表_2]
        xSql = xSql & ",使用食材.[R06_01]"
        xSql = xSql & ",使用食材.[R06_02]"
        xSql = xSql & ",使用食材.[R06_03]"
        xSql = xSql & ",使用食材.[R06_04]"
        xSql = xSql & ",使用食材.[R06_05]"
        xSql = xSql & ",使用食材.[R06_06]"
        xSql = xSql & ",使用食材.[R06_07]"
        xSql = xSql & ",使用食材.[R06_08]"
        xSql = xSql & ",使用食材.[R06_01_editStyle]"
        xSql = xSql & ",使用食材.[R06_02_editStyle]"
        xSql = xSql & ",使用食材.[R06_03_editStyle]"
        xSql = xSql & ",使用食材.[R06_04_editStyle]"
        xSql = xSql & ",使用食材.[R06_05_editStyle]"
        xSql = xSql & ",使用食材.[R06_06_editStyle]"
        xSql = xSql & ",使用食材.[R06_07_editStyle]"
        xSql = xSql & ",使用食材.[R06_08_editStyle]"
    End Select
    xSql = xSql & " FROM [WC_調理工程帳票出力] AS ワークメイン WITH(NOLOCK)"
    Select Case apstrPdfType
    Case "tcr120_1"
        xSql = xSql & " INNER JOIN [WC_調理工程帳票出力_使用食材] AS 使用食材ODD WITH(NOLOCK)"
        xSql = xSql & " ON 使用食材ODD.[SESSIONID] = ワークメイン.[SESSIONID]"
        xSql = xSql & " AND 使用食材ODD.[作成日時] = ワークメイン.[作成日時]"
        xSql = xSql & " AND 使用食材ODD.[サーバー名] = ワークメイン.[サーバー名]"
        xSql = xSql & " AND 使用食材ODD.[改ページkey] = ワークメイン.[改ページkey]"
        xSql = xSql & " AND (使用食材ODD.[枝番] % 2) = 1"
        xSql = xSql & " LEFT JOIN [WC_調理工程帳票出力_使用食材] AS 使用食材EVEN WITH(NOLOCK)"
        xSql = xSql & " ON 使用食材EVEN.[SESSIONID] = ワークメイン.[SESSIONID]"
        xSql = xSql & " AND 使用食材EVEN.[作成日時] = ワークメイン.[作成日時]"
        xSql = xSql & " AND 使用食材EVEN.[サーバー名] = ワークメイン.[サーバー名]"
        xSql = xSql & " AND 使用食材EVEN.[改ページkey] = ワークメイン.[改ページkey]"
        xSql = xSql & " AND 使用食材EVEN.[枝番] = 使用食材ODD.[枝番] + 1"
    Case "tcr120_2"
        xSql = xSql & " INNER JOIN [WC_調理工程帳票出力_使用食材] AS 使用食材 WITH(NOLOCK)"
        xSql = xSql & " ON 使用食材.[SESSIONID] = ワークメイン.[SESSIONID]"
        xSql = xSql & " AND 使用食材.[作成日時] = ワークメイン.[作成日時]"
        xSql = xSql & " AND 使用食材.[サーバー名] = ワークメイン.[サーバー名]"
        xSql = xSql & " AND 使用食材.[改ページkey] = ワークメイン.[改ページkey]"
    End Select
    xSql = xSql & " WHERE ワークメイン.[SESSIONID] = ?"
    xSql = xSql & " AND ワークメイン.[作成日時] = ?"
    xSql = xSql & " AND ワークメイン.[サーバー名] = ?"
    xSql = xSql & " AND ワークメイン.[改ページkey] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(apstrPageBreakKey, 32, 0)    '改ページkey:Numeric(32, 0)
    
    'INSERT実行-2
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afCreateWork_ForSVFWork(pdfAjax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear
    xPagePerIndex = xPagePerIndex + xDBResult.RecordCnt
    
    
    'SQL文(中間テーブル[WC_調理工程帳票出力]より、行タイプ＝3（R07_*～R08_*）のレコードを登録する)
    xSql = ""
    Select Case apstrPdfType
    Case "tcr120_1"
        '[SVC_調理工程表_1]のレコード作成
        xSql = xSql & "INSERT INTO [SVC_調理工程表_1] "
    Case "tcr120_2"
        '[SVC_調理工程表_2]のレコード作成
        xSql = xSql & "INSERT INTO [SVC_調理工程表_2] "
    End Select
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[改ページkey]"
    xSql = xSql & ",[業態CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[ﾒﾆｭｰCD]"
    xSql = xSql & ",[ページ毎INDEX]"
    xSql = xSql & ",[行タイプ]"
    xSql = xSql & ",[R00_00_label]"
    xSql = xSql & ",[R00_01_label]"
    xSql = xSql & ",[R00_01]"
    xSql = xSql & ",[R00_02]"
    xSql = xSql & ",[R00_03]"
    Select Case apstrPdfType
    Case "tcr120_1"
        '[SVC_調理工程表_1]
        xSql = xSql & ",[R07_00_label]"
        xSql = xSql & ",[R08_01_label]"
        xSql = xSql & ",[R08_01]"
    Case "tcr120_2"
        '[SVC_調理工程表_2]
        xSql = xSql & ",[R10_01_label]"
        xSql = xSql & ",[R10_01]"
        xSql = xSql & ",[R11_A00_label]"
        xSql = xSql & ",[R11_A01_label]"
        xSql = xSql & ",[R11_A02_label]"
        xSql = xSql & ",[R11_A03_label]"
        xSql = xSql & ",[R11_A04_label]"
        xSql = xSql & ",[R11_A05_label]"
        xSql = xSql & ",[R11_A06_label]"
        xSql = xSql & ",[R11_A07_label]"
        xSql = xSql & ",[R11_A08_label]"
        xSql = xSql & ",[R11_A09_label]"
        xSql = xSql & ",[R11_A10_label]"
        xSql = xSql & ",[R11_A11_label]"
        xSql = xSql & ",[R11_A12_label]"
        xSql = xSql & ",[R11_A13_label]"
        xSql = xSql & ",[R11_A14_label]"
        xSql = xSql & ",[R11_A15_label]"
        xSql = xSql & ",[R11_A16_label]"
        xSql = xSql & ",[R11_A17_label]"
        xSql = xSql & ",[R11_A18_label]"
        xSql = xSql & ",[R11_A19_label]"
        xSql = xSql & ",[R11_A20_label]"
        xSql = xSql & ",[R11_A21_label]"
        xSql = xSql & ",[R11_A22_label]"
        xSql = xSql & ",[R11_A23_label]"
        xSql = xSql & ",[R11_A24_label]"
        xSql = xSql & ",[R11_A25_label]"
        xSql = xSql & ",[R11_A26_label]"
        xSql = xSql & ",[R11_A27_label]"
        xSql = xSql & ",[R11_A28_label]"
        xSql = xSql & ",[R11_A29_label]"
        xSql = xSql & ",[R11_A30_label]"
        xSql = xSql & ",[R11_A99_label]"
        xSql = xSql & ",[R11_N00_label]"
        xSql = xSql & ",[R11_N01_label]"
        xSql = xSql & ",[R11_N02_label]"
        xSql = xSql & ",[R11_N03_label]"
        xSql = xSql & ",[R11_N04_label]"
        xSql = xSql & ",[R11_N05_label]"
        xSql = xSql & ",[R11_N06_label]"
        xSql = xSql & ",[R11_N11_label]"
        xSql = xSql & ",[R11_N12_label]"
        xSql = xSql & ",[R11_N13_label]"
        xSql = xSql & ",[R11_N14_label]"
        xSql = xSql & ",[R11_N15_label]"
        xSql = xSql & ",[R11_N16_label]"
        xSql = xSql & ",[R11_A01]"
        xSql = xSql & ",[R11_A02]"
        xSql = xSql & ",[R11_A03]"
        xSql = xSql & ",[R11_A04]"
        xSql = xSql & ",[R11_A05]"
        xSql = xSql & ",[R11_A06]"
        xSql = xSql & ",[R11_A07]"
        xSql = xSql & ",[R11_A08]"
        xSql = xSql & ",[R11_A09]"
        xSql = xSql & ",[R11_A10]"
        xSql = xSql & ",[R11_A11]"
        xSql = xSql & ",[R11_A12]"
        xSql = xSql & ",[R11_A13]"
        xSql = xSql & ",[R11_A14]"
        xSql = xSql & ",[R11_A15]"
        xSql = xSql & ",[R11_A16]"
        xSql = xSql & ",[R11_A17]"
        xSql = xSql & ",[R11_A18]"
        xSql = xSql & ",[R11_A19]"
        xSql = xSql & ",[R11_A20]"
        xSql = xSql & ",[R11_A21]"
        xSql = xSql & ",[R11_A22]"
        xSql = xSql & ",[R11_A23]"
        xSql = xSql & ",[R11_A24]"
        xSql = xSql & ",[R11_A25]"
        xSql = xSql & ",[R11_A26]"
        xSql = xSql & ",[R11_A27]"
        xSql = xSql & ",[R11_A28]"
        xSql = xSql & ",[R11_A29]"
        xSql = xSql & ",[R11_A30]"
        xSql = xSql & ",[R11_N01]"
        xSql = xSql & ",[R11_N02]"
        xSql = xSql & ",[R11_N03]"
        xSql = xSql & ",[R11_N04]"
        xSql = xSql & ",[R11_N05]"
        xSql = xSql & ",[R11_N06]"
        xSql = xSql & ",[R07_00_label]"
        xSql = xSql & ",[R08_01_label]"
        xSql = xSql & ",[R08_01]"
    End Select
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " ワークメイン.[SESSIONID]"
    xSql = xSql & ",ワークメイン.[作成日時]"
    xSql = xSql & ",ワークメイン.[サーバー名]"
    xSql = xSql & ",ワークメイン.[改ページkey]"
    xSql = xSql & ",ワークメイン.[業態CD]"
    xSql = xSql & ",ワークメイン.[店舗CD]"
    xSql = xSql & ",ワークメイン.[ﾒﾆｭｰCD]"
    xSql = xSql & ",? AS ページ毎INDEX"
    Call xParameterList.AddNumeric(xPagePerIndex, 8, 0)     'ページ毎INDEX, numeric(8,0)
    xSql = xSql & ",3"  	'<行タイプ, int,>
    xSql = xSql & ",ワークメイン.[R00_00_label]"
    xSql = xSql & ",ワークメイン.[R00_01_label]"
    xSql = xSql & ",ワークメイン.[R00_01]"
    xSql = xSql & ",ワークメイン.[R00_02]"
    Select Case apstrProcId
    Case "tmfk80"
        xSql = xSql & ",0 "
    Case "tcf080","tcf090"
        xSql = xSql & ",? "
        Call xParameterList.AddNumeric(aplngZeiHyojiKbn, 1, 0)           '税表示区分
    End Select

    Select Case apstrPdfType
    Case "tcr120_1"
        '[SVC_調理工程表_1]
        xSql = xSql & ",ワークメイン.[R07_00_label]"
        xSql = xSql & ",ワークメイン.[R08_01_label]"
        xSql = xSql & ",ワークメイン.[R08_01]"
    Case "tcr120_2"
        '[SVC_調理工程表_2]
        xSql = xSql & ",ワークメイン.[R10_01_label]"
        xSql = xSql & ",ワークメイン.[R10_01]"
        xSql = xSql & ",ワークメイン.[R11_A00_label]"
        xSql = xSql & ",ワークメイン.[R11_A01_label]"
        xSql = xSql & ",ワークメイン.[R11_A02_label]"
        xSql = xSql & ",ワークメイン.[R11_A03_label]"
        xSql = xSql & ",ワークメイン.[R11_A04_label]"
        xSql = xSql & ",ワークメイン.[R11_A05_label]"
        xSql = xSql & ",ワークメイン.[R11_A06_label]"
        xSql = xSql & ",ワークメイン.[R11_A07_label]"
        xSql = xSql & ",ワークメイン.[R11_A08_label]"
        xSql = xSql & ",ワークメイン.[R11_A09_label]"
        xSql = xSql & ",ワークメイン.[R11_A10_label]"
        xSql = xSql & ",ワークメイン.[R11_A11_label]"
        xSql = xSql & ",ワークメイン.[R11_A12_label]"
        xSql = xSql & ",ワークメイン.[R11_A13_label]"
        xSql = xSql & ",ワークメイン.[R11_A14_label]"
        xSql = xSql & ",ワークメイン.[R11_A15_label]"
        xSql = xSql & ",ワークメイン.[R11_A16_label]"
        xSql = xSql & ",ワークメイン.[R11_A17_label]"
        xSql = xSql & ",ワークメイン.[R11_A18_label]"
        xSql = xSql & ",ワークメイン.[R11_A19_label]"
        xSql = xSql & ",ワークメイン.[R11_A20_label]"
        xSql = xSql & ",ワークメイン.[R11_A21_label]"
        xSql = xSql & ",ワークメイン.[R11_A22_label]"
        xSql = xSql & ",ワークメイン.[R11_A23_label]"
        xSql = xSql & ",ワークメイン.[R11_A24_label]"
        xSql = xSql & ",ワークメイン.[R11_A25_label]"
        xSql = xSql & ",ワークメイン.[R11_A26_label]"
        xSql = xSql & ",ワークメイン.[R11_A27_label]"
        xSql = xSql & ",ワークメイン.[R11_A28_label]"
        xSql = xSql & ",ワークメイン.[R11_A29_label]"
        xSql = xSql & ",ワークメイン.[R11_A30_label]"
        xSql = xSql & ",ワークメイン.[R11_A99_label]"
        xSql = xSql & ",ワークメイン.[R11_N00_label]"
        xSql = xSql & ",ワークメイン.[R11_N01_label]"
        xSql = xSql & ",ワークメイン.[R11_N02_label]"
        xSql = xSql & ",ワークメイン.[R11_N03_label]"
        xSql = xSql & ",ワークメイン.[R11_N04_label]"
        xSql = xSql & ",ワークメイン.[R11_N05_label]"
        xSql = xSql & ",ワークメイン.[R11_N06_label]"
        xSql = xSql & ",ワークメイン.[R11_N11_label]"
        xSql = xSql & ",ワークメイン.[R11_N12_label]"
        xSql = xSql & ",ワークメイン.[R11_N13_label]"
        xSql = xSql & ",ワークメイン.[R11_N14_label]"
        xSql = xSql & ",ワークメイン.[R11_N15_label]"
        xSql = xSql & ",ワークメイン.[R11_N16_label]"
        xSql = xSql & ",ワークメイン.[R11_A01]"
        xSql = xSql & ",ワークメイン.[R11_A02]"
        xSql = xSql & ",ワークメイン.[R11_A03]"
        xSql = xSql & ",ワークメイン.[R11_A04]"
        xSql = xSql & ",ワークメイン.[R11_A05]"
        xSql = xSql & ",ワークメイン.[R11_A06]"
        xSql = xSql & ",ワークメイン.[R11_A07]"
        xSql = xSql & ",ワークメイン.[R11_A08]"
        xSql = xSql & ",ワークメイン.[R11_A09]"
        xSql = xSql & ",ワークメイン.[R11_A10]"
        xSql = xSql & ",ワークメイン.[R11_A11]"
        xSql = xSql & ",ワークメイン.[R11_A12]"
        xSql = xSql & ",ワークメイン.[R11_A13]"
        xSql = xSql & ",ワークメイン.[R11_A14]"
        xSql = xSql & ",ワークメイン.[R11_A15]"
        xSql = xSql & ",ワークメイン.[R11_A16]"
        xSql = xSql & ",ワークメイン.[R11_A17]"
        xSql = xSql & ",ワークメイン.[R11_A18]"
        xSql = xSql & ",ワークメイン.[R11_A19]"
        xSql = xSql & ",ワークメイン.[R11_A20]"
        xSql = xSql & ",ワークメイン.[R11_A21]"
        xSql = xSql & ",ワークメイン.[R11_A22]"
        xSql = xSql & ",ワークメイン.[R11_A23]"
        xSql = xSql & ",ワークメイン.[R11_A24]"
        xSql = xSql & ",ワークメイン.[R11_A25]"
        xSql = xSql & ",ワークメイン.[R11_A26]"
        xSql = xSql & ",ワークメイン.[R11_A27]"
        xSql = xSql & ",ワークメイン.[R11_A28]"
        xSql = xSql & ",ワークメイン.[R11_A29]"
        xSql = xSql & ",ワークメイン.[R11_A30]"
        xSql = xSql & ",ワークメイン.[R11_N01]"
        xSql = xSql & ",ワークメイン.[R11_N02]"
        xSql = xSql & ",ワークメイン.[R11_N03]"
        xSql = xSql & ",ワークメイン.[R11_N04]"
        xSql = xSql & ",ワークメイン.[R11_N05]"
        xSql = xSql & ",ワークメイン.[R11_N06]"
        xSql = xSql & ",ワークメイン.[R07_00_label]"
        xSql = xSql & ",ワークメイン.[R08_01_label]"
        xSql = xSql & ",ワークメイン.[R08_01]"
    End Select
    xSql = xSql & " FROM [WC_調理工程帳票出力] AS ワークメイン WITH(NOLOCK)"
    xSql = xSql & " WHERE ワークメイン.[SESSIONID] = ?"
    xSql = xSql & " AND ワークメイン.[作成日時] = ?"
    xSql = xSql & " AND ワークメイン.[サーバー名] = ?"
    xSql = xSql & " AND ワークメイン.[改ページkey] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(apstrPageBreakKey, 32, 0)    '改ページkey:Numeric(32, 0)
    
    'INSERT実行-3
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afCreateWork_ForSVFWork(pdfAjax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear
    xPagePerIndex = xPagePerIndex + xDBResult.RecordCnt
    
    
    'SQL文(中間テーブル[WC_調理工程帳票出力_調理工程]より、行タイプ＝4（R09_*）のレコードを登録する)
    xSql = ""
    Select Case apstrPdfType
    Case "tcr120_1"
        '[SVC_調理工程表_1]のレコード作成
        xSql = xSql & "INSERT INTO [SVC_調理工程表_1] "
    Case "tcr120_2"
        '[SVC_調理工程表_2]のレコード作成
        xSql = xSql & "INSERT INTO [SVC_調理工程表_2] "
    End Select
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[改ページkey]"
    xSql = xSql & ",[業態CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[ﾒﾆｭｰCD]"
    xSql = xSql & ",[ページ毎INDEX]"
    xSql = xSql & ",[行タイプ]"
    xSql = xSql & ",[R00_00_label]"
    xSql = xSql & ",[R00_01_label]"
    xSql = xSql & ",[R00_01]"
    xSql = xSql & ",[R00_02]"
    xSql = xSql & ",[R00_03]"
    xSql = xSql & ",[R09_01]"
    xSql = xSql & ",[R09_02]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " ワークメイン.[SESSIONID]"
    xSql = xSql & ",ワークメイン.[作成日時]"
    xSql = xSql & ",ワークメイン.[サーバー名]"
    xSql = xSql & ",ワークメイン.[改ページkey]"
    xSql = xSql & ",ワークメイン.[業態CD]"
    xSql = xSql & ",ワークメイン.[店舗CD]"
    xSql = xSql & ",ワークメイン.[ﾒﾆｭｰCD]"
    xSql = xSql & ",調理工程.[枝番] + ? - 1 AS ページ毎INDEX"
    Call xParameterList.AddNumeric(xPagePerIndex, 8, 0)     'ページ毎INDEX, numeric(8,0)
    xSql = xSql & ",4"  	'<行タイプ, int,>
    xSql = xSql & ",ワークメイン.[R00_00_label]"
    xSql = xSql & ",ワークメイン.[R00_01_label]"
    xSql = xSql & ",ワークメイン.[R00_01]"
    xSql = xSql & ",ワークメイン.[R00_02]"
    Select Case apstrProcId
    Case "tmfk80"
        xSql = xSql & ",0 "
    Case "tcf080","tcf090"
        xSql = xSql & ",? "
        Call xParameterList.AddNumeric(aplngZeiHyojiKbn, 1, 0)           '税表示区分
    End Select
    xSql = xSql & ",調理工程.[R09_01]"
    xSql = xSql & ",調理工程.[R09_02]"
    xSql = xSql & " FROM [WC_調理工程帳票出力] AS ワークメイン WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN [WC_調理工程帳票出力_調理工程] AS 調理工程 WITH(NOLOCK)"
    xSql = xSql & " ON 調理工程.[SESSIONID] = ワークメイン.[SESSIONID]"
    xSql = xSql & " AND 調理工程.[作成日時] = ワークメイン.[作成日時]"
    xSql = xSql & " AND 調理工程.[サーバー名] = ワークメイン.[サーバー名]"
    xSql = xSql & " AND 調理工程.[改ページkey] = ワークメイン.[改ページkey]"
    xSql = xSql & " WHERE ワークメイン.[SESSIONID] = ?"
    xSql = xSql & " AND ワークメイン.[作成日時] = ?"
    xSql = xSql & " AND ワークメイン.[サーバー名] = ?"
    xSql = xSql & " AND ワークメイン.[改ページkey] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(apstrPageBreakKey, 32, 0)    '改ページkey:Numeric(32, 0)
    
    'INSERT実行-4
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afCreateWork_ForSVFWork(pdfAjax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear
    xPagePerIndex = xPagePerIndex + xDBResult.RecordCnt
    
    
    If apstrPdfType = "tcr120_1" Then
        'SQL文(中間テーブル[WC_調理工程帳票出力]より、行タイプ＝5（R10_*～R11_*）のレコードを登録する)
        xSql = ""
        '[SVC_調理工程表_1]のレコード作成
        xSql = xSql & "INSERT INTO [SVC_調理工程表_1] "
        xSql = xSql & "([SESSIONID]"
        xSql = xSql & ",[作成日時]"
        xSql = xSql & ",[サーバー名]"
        xSql = xSql & ",[改ページkey]"
        xSql = xSql & ",[業態CD]"
        xSql = xSql & ",[店舗CD]"
        xSql = xSql & ",[ﾒﾆｭｰCD]"
        xSql = xSql & ",[ページ毎INDEX]"
        xSql = xSql & ",[行タイプ]"
        xSql = xSql & ",[R00_00_label]"
        xSql = xSql & ",[R00_01_label]"
        xSql = xSql & ",[R00_01]"
        xSql = xSql & ",[R00_02]"
        xSql = xSql & ",[R00_03]"
        xSql = xSql & ",[R10_01_label]"
        xSql = xSql & ",[R10_01]"
        xSql = xSql & ",[R11_A00_label]"
        xSql = xSql & ",[R11_A01_label]"
        xSql = xSql & ",[R11_A02_label]"
        xSql = xSql & ",[R11_A03_label]"
        xSql = xSql & ",[R11_A04_label]"
        xSql = xSql & ",[R11_A05_label]"
        xSql = xSql & ",[R11_A06_label]"
        xSql = xSql & ",[R11_A07_label]"
        xSql = xSql & ",[R11_A08_label]"
        xSql = xSql & ",[R11_A09_label]"
        xSql = xSql & ",[R11_A10_label]"
        xSql = xSql & ",[R11_A11_label]"
        xSql = xSql & ",[R11_A12_label]"
        xSql = xSql & ",[R11_A13_label]"
        xSql = xSql & ",[R11_A14_label]"
        xSql = xSql & ",[R11_A15_label]"
        xSql = xSql & ",[R11_A16_label]"
        xSql = xSql & ",[R11_A17_label]"
        xSql = xSql & ",[R11_A18_label]"
        xSql = xSql & ",[R11_A19_label]"
        xSql = xSql & ",[R11_A20_label]"
        xSql = xSql & ",[R11_A21_label]"
        xSql = xSql & ",[R11_A22_label]"
        xSql = xSql & ",[R11_A23_label]"
        xSql = xSql & ",[R11_A24_label]"
        xSql = xSql & ",[R11_A25_label]"
        xSql = xSql & ",[R11_A26_label]"
        xSql = xSql & ",[R11_A27_label]"
        xSql = xSql & ",[R11_A28_label]"
        xSql = xSql & ",[R11_A29_label]"
        xSql = xSql & ",[R11_A30_label]"
        xSql = xSql & ",[R11_A99_label]"
        xSql = xSql & ",[R11_N00_label]"
        xSql = xSql & ",[R11_N01_label]"
        xSql = xSql & ",[R11_N02_label]"
        xSql = xSql & ",[R11_N03_label]"
        xSql = xSql & ",[R11_N04_label]"
        xSql = xSql & ",[R11_N05_label]"
        xSql = xSql & ",[R11_N06_label]"
        xSql = xSql & ",[R11_N11_label]"
        xSql = xSql & ",[R11_N12_label]"
        xSql = xSql & ",[R11_N13_label]"
        xSql = xSql & ",[R11_N14_label]"
        xSql = xSql & ",[R11_N15_label]"
        xSql = xSql & ",[R11_N16_label]"
        xSql = xSql & ",[R11_A01]"
        xSql = xSql & ",[R11_A02]"
        xSql = xSql & ",[R11_A03]"
        xSql = xSql & ",[R11_A04]"
        xSql = xSql & ",[R11_A05]"
        xSql = xSql & ",[R11_A06]"
        xSql = xSql & ",[R11_A07]"
        xSql = xSql & ",[R11_A08]"
        xSql = xSql & ",[R11_A09]"
        xSql = xSql & ",[R11_A10]"
        xSql = xSql & ",[R11_A11]"
        xSql = xSql & ",[R11_A12]"
        xSql = xSql & ",[R11_A13]"
        xSql = xSql & ",[R11_A14]"
        xSql = xSql & ",[R11_A15]"
        xSql = xSql & ",[R11_A16]"
        xSql = xSql & ",[R11_A17]"
        xSql = xSql & ",[R11_A18]"
        xSql = xSql & ",[R11_A19]"
        xSql = xSql & ",[R11_A20]"
        xSql = xSql & ",[R11_A21]"
        xSql = xSql & ",[R11_A22]"
        xSql = xSql & ",[R11_A23]"
        xSql = xSql & ",[R11_A24]"
        xSql = xSql & ",[R11_A25]"
        xSql = xSql & ",[R11_A26]"
        xSql = xSql & ",[R11_A27]"
        xSql = xSql & ",[R11_A28]"
        xSql = xSql & ",[R11_A29]"
        xSql = xSql & ",[R11_A30]"
        xSql = xSql & ",[R11_N01]"
        xSql = xSql & ",[R11_N02]"
        xSql = xSql & ",[R11_N03]"
        xSql = xSql & ",[R11_N04]"
        xSql = xSql & ",[R11_N05]"
        xSql = xSql & ",[R11_N06]"
        xSql = xSql & ") "
        xSql = xSql & "SELECT"
        xSql = xSql & " ワークメイン.[SESSIONID]"
        xSql = xSql & ",ワークメイン.[作成日時]"
        xSql = xSql & ",ワークメイン.[サーバー名]"
        xSql = xSql & ",ワークメイン.[改ページkey]"
        xSql = xSql & ",ワークメイン.[業態CD]"
        xSql = xSql & ",ワークメイン.[店舗CD]"
        xSql = xSql & ",ワークメイン.[ﾒﾆｭｰCD]"
        xSql = xSql & ",? AS ページ毎INDEX"
        Call xParameterList.AddNumeric(xPagePerIndex, 8, 0)     'ページ毎INDEX, numeric(8,0)
        xSql = xSql & ",5"  	'<行タイプ, int,>
        xSql = xSql & ",[R00_00_label]"
        xSql = xSql & ",[R00_01_label]"
        xSql = xSql & ",[R00_01]"
        xSql = xSql & ",[R00_02]"
        Select Case apstrProcId
        Case "tmfk80"
            xSql = xSql & ",0 "
        Case "tcf080","tcf090"
            xSql = xSql & ",? "
            Call xParameterList.AddNumeric(aplngZeiHyojiKbn, 1, 0)           '税表示区分
        End Select
        xSql = xSql & ",ワークメイン.[R10_01_label]"
        xSql = xSql & ",ワークメイン.[R10_01]"
        xSql = xSql & ",ワークメイン.[R11_A00_label]"
        xSql = xSql & ",ワークメイン.[R11_A01_label]"
        xSql = xSql & ",ワークメイン.[R11_A02_label]"
        xSql = xSql & ",ワークメイン.[R11_A03_label]"
        xSql = xSql & ",ワークメイン.[R11_A04_label]"
        xSql = xSql & ",ワークメイン.[R11_A05_label]"
        xSql = xSql & ",ワークメイン.[R11_A06_label]"
        xSql = xSql & ",ワークメイン.[R11_A07_label]"
        xSql = xSql & ",ワークメイン.[R11_A08_label]"
        xSql = xSql & ",ワークメイン.[R11_A09_label]"
        xSql = xSql & ",ワークメイン.[R11_A10_label]"
        xSql = xSql & ",ワークメイン.[R11_A11_label]"
        xSql = xSql & ",ワークメイン.[R11_A12_label]"
        xSql = xSql & ",ワークメイン.[R11_A13_label]"
        xSql = xSql & ",ワークメイン.[R11_A14_label]"
        xSql = xSql & ",ワークメイン.[R11_A15_label]"
        xSql = xSql & ",ワークメイン.[R11_A16_label]"
        xSql = xSql & ",ワークメイン.[R11_A17_label]"
        xSql = xSql & ",ワークメイン.[R11_A18_label]"
        xSql = xSql & ",ワークメイン.[R11_A19_label]"
        xSql = xSql & ",ワークメイン.[R11_A20_label]"
        xSql = xSql & ",ワークメイン.[R11_A21_label]"
        xSql = xSql & ",ワークメイン.[R11_A22_label]"
        xSql = xSql & ",ワークメイン.[R11_A23_label]"
        xSql = xSql & ",ワークメイン.[R11_A24_label]"
        xSql = xSql & ",ワークメイン.[R11_A25_label]"
        xSql = xSql & ",ワークメイン.[R11_A26_label]"
        xSql = xSql & ",ワークメイン.[R11_A27_label]"
        xSql = xSql & ",ワークメイン.[R11_A28_label]"
        xSql = xSql & ",ワークメイン.[R11_A29_label]"
        xSql = xSql & ",ワークメイン.[R11_A30_label]"
        xSql = xSql & ",ワークメイン.[R11_A99_label]"
        xSql = xSql & ",ワークメイン.[R11_N00_label]"
        xSql = xSql & ",ワークメイン.[R11_N01_label]"
        xSql = xSql & ",ワークメイン.[R11_N02_label]"
        xSql = xSql & ",ワークメイン.[R11_N03_label]"
        xSql = xSql & ",ワークメイン.[R11_N04_label]"
        xSql = xSql & ",ワークメイン.[R11_N05_label]"
        xSql = xSql & ",ワークメイン.[R11_N06_label]"
        xSql = xSql & ",ワークメイン.[R11_N11_label]"
        xSql = xSql & ",ワークメイン.[R11_N12_label]"
        xSql = xSql & ",ワークメイン.[R11_N13_label]"
        xSql = xSql & ",ワークメイン.[R11_N14_label]"
        xSql = xSql & ",ワークメイン.[R11_N15_label]"
        xSql = xSql & ",ワークメイン.[R11_N16_label]"
        xSql = xSql & ",ワークメイン.[R11_A01]"
        xSql = xSql & ",ワークメイン.[R11_A02]"
        xSql = xSql & ",ワークメイン.[R11_A03]"
        xSql = xSql & ",ワークメイン.[R11_A04]"
        xSql = xSql & ",ワークメイン.[R11_A05]"
        xSql = xSql & ",ワークメイン.[R11_A06]"
        xSql = xSql & ",ワークメイン.[R11_A07]"
        xSql = xSql & ",ワークメイン.[R11_A08]"
        xSql = xSql & ",ワークメイン.[R11_A09]"
        xSql = xSql & ",ワークメイン.[R11_A10]"
        xSql = xSql & ",ワークメイン.[R11_A11]"
        xSql = xSql & ",ワークメイン.[R11_A12]"
        xSql = xSql & ",ワークメイン.[R11_A13]"
        xSql = xSql & ",ワークメイン.[R11_A14]"
        xSql = xSql & ",ワークメイン.[R11_A15]"
        xSql = xSql & ",ワークメイン.[R11_A16]"
        xSql = xSql & ",ワークメイン.[R11_A17]"
        xSql = xSql & ",ワークメイン.[R11_A18]"
        xSql = xSql & ",ワークメイン.[R11_A19]"
        xSql = xSql & ",ワークメイン.[R11_A20]"
        xSql = xSql & ",ワークメイン.[R11_A21]"
        xSql = xSql & ",ワークメイン.[R11_A22]"
        xSql = xSql & ",ワークメイン.[R11_A23]"
        xSql = xSql & ",ワークメイン.[R11_A24]"
        xSql = xSql & ",ワークメイン.[R11_A25]"
        xSql = xSql & ",ワークメイン.[R11_A26]"
        xSql = xSql & ",ワークメイン.[R11_A27]"
        xSql = xSql & ",ワークメイン.[R11_A28]"
        xSql = xSql & ",ワークメイン.[R11_A29]"
        xSql = xSql & ",ワークメイン.[R11_A30]"
        xSql = xSql & ",ワークメイン.[R11_N01]"
        xSql = xSql & ",ワークメイン.[R11_N02]"
        xSql = xSql & ",ワークメイン.[R11_N03]"
        xSql = xSql & ",ワークメイン.[R11_N04]"
        xSql = xSql & ",ワークメイン.[R11_N05]"
        xSql = xSql & ",ワークメイン.[R11_N06]"
        xSql = xSql & " FROM [WC_調理工程帳票出力] AS ワークメイン WITH(NOLOCK)"
        xSql = xSql & " WHERE ワークメイン.[SESSIONID] = ?"
        xSql = xSql & " AND ワークメイン.[作成日時] = ?"
        xSql = xSql & " AND ワークメイン.[サーバー名] = ?"
        xSql = xSql & " AND ワークメイン.[改ページkey] = ?"
        Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
        Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
        Call xParameterList.AddNumeric(apstrPageBreakKey, 32, 0)    '改ページkey:Numeric(32, 0)
        
        'INSERT実行-5
        Set xDBResult = cfExecuteSql(xSql, xParameterList, "afCreateWork_ForSVFWork(pdfAjax.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS
        Case Else
            'SQL_NG
            If xDBResult.IsSystemRetryPossible() Then
                aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                aplngResultCode = G_CON_RESULT_CODE_NG
            End If
            Set xParameterList = Nothing
            Exit Function
        End Select
    End If
    Set xParameterList = Nothing
    
    afCreateWork_ForSVFWork = True
    
End Function


Function afCreatePDF(ByVal vstrPdfType, ByRef rstrPdfName)
'************************************************************************
'*  関数名      : Function afCreatePDF()
'*  機能概要    : 帳票出力処理実行
'*  引数        : ByVal vstrPdfType : 帳票種別（"tcr120_1":標準レイアウト１、"tcr120_2":標準レイアウト２）(IN)
'*              : ByRef rstrPdfName : PDFファイル名(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 17.1.12  No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xDBResult
    Dim xWhichRpt
    Dim xobjSvfAccessor
    
    afCreatePDF = False
    
    '--------------------------------------------------------
    ' ワーク抽出ＳＱＬ構築
    ' 【注意】
    '   ワーク抽出SQLはSVFに渡すため、パラメータ化クエリを使わない。
    '   また、SQLが長すぎるとエラーとなるため"*"を活用すること。
    '--------------------------------------------------------
    xSql = ""
    Select Case vstrPdfType
    Case "tcr120_1"
        xSql = xSql & "SELECT * FROM [SVC_調理工程表_1] WITH(NOLOCK)"
    Case "tcr120_2"
        xSql = xSql & "SELECT * FROM [SVC_調理工程表_2] WITH(NOLOCK)"
    End Select
    xSql = xSql & " WHERE [SESSIONID] = '" & Session.SessionID & "'"
    xSql = xSql & " AND [作成日時] = '" & apstrWorkCreateDate & "'"
    xSql = xSql & " AND [サーバー名] = '" & apstrServerName & "'"
    xSql = xSql & " ORDER BY"
    xSql = xSql & " [業態CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[ﾒﾆｭｰCD]"
    xSql = xSql & ",[改ページkey]"
    xSql = xSql & ",[ページ毎INDEX]"
    
    '--------------------------------------------------------
    ' データ存在チェック
    '--------------------------------------------------------
    Set xDBResult = cfIsExistData(xSql, Nothing, "afCreatePDF(pdfAjax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
        If Not(apstrProcId = "tcf080" And apstrKouteiHistId = "") Then
            Call csOutputSqlLogError_Param("afCreatePDF(pdfAjax.asp):SQL_DATA_NONE", xSql, Nothing)
        End If
        Exit Function
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select
    
    '--------------------------------------------------------
    ' 帳票出力処理実行
    '--------------------------------------------------------
    Set xobjSvfAccessor = New SvfAccessor
    xobjSvfAccessor.pLayoutFileName = vstrPdfType & ".xml"
    xobjSvfAccessor.pSql = xSql
    rstrPdfName = xobjSvfAccessor.Execute()
    xWhichRpt = CLng(Request.QueryString("cboReport"))
    Call csWriteDebugLog("asAjaxMain(kensakuAjax_preview.asp)", "apstrPdfName=" & rstrPdfName & ",xWhichRpt=" & xWhichRpt)
    Set xobjSvfAccessor = Nothing
    
    If rstrPdfName = "" Then
        '出力エラー
        If aplngRetryCount < P_CON_MAX_RETRY_COUNT Then
            'リトライ
            aplngRetryCount = aplngRetryCount + 1
            aplngResultCode = P_CON_RESULT_CODE_RETRY
        Else
            aplngResultCode = G_CON_RESULT_CODE_REPORT_SERVER_ERROR
        End If
        Call csInsErrRepLog(err.Description,err.number)
        Call csInsErrLog(1,err.Description)
        Exit Function
    Else
        '正常終了
    End If
    
    afCreatePDF = True
    
End Function


Sub asCreateJSON_Preview()
'************************************************************************
'*  関数名      : Sub asCreateJSON_Preview()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.1.12  No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim xMessage
    Select Case aplngResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL, P_CON_RESULT_CODE_RETRY
        'メッセージなし
        xMessage = ""
    Case G_CON_RESULT_CODE_NO_DATA
        '"帳票出力に失敗しました。"
        xMessage = MSG_ERR027
    Case G_CON_RESULT_CODE_REPORT_SERVER_ERROR
        '"エラー: ReportServer() の実行に失敗しました。 レポートを作成できません。<br>詳細は、サーバーのアプリケーションイベントログを確認してください。"
        xMessage = MSG_ERR055
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        '"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
        xMessage = MSG_ERR001
    Case Else
        '"サーバーエラーです。"
        xMessage = MSG_ERR057
    End Select
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "lngResultCode"     : <% cwStr(aplngResultCode) %>
,"strResultMessage"  : "<% Response.Write xMessage %>"
,"strWorkCreateDate" : "<% Response.Write apstrWorkCreateDate %>"
,"strPdfName"        : "<% cwStr(apstrPdfName) %>"
,"strPdfName2"       : "<% cwStr(apstrPdfName2) %>"
,"lngRetryCount"     : <% cwStr(aplngRetryCount) %>
,"strPdfType"        : "<% cwStr(apstrPdfType) %>"
}
<%
End Sub

Function afGetGenkaCalculationSQL(ByVal xParameterList, ByVal vZeiKbn, ByVal vNewZeiKbn, ByVal vZeiritsu,ByVal vNewZeiritsu)
'************************************************************************
'*	ファイル名	: Sub afGetGenkaCalculationSQL
'*	版数		: 001
'*	機能概要	: 原価を税抜・税込計算するSQLを作成
'*  引数        : xParameterList ：パラメータ
'*              : vZeiKbn        ：消費税区分
'*              : vNewZeiKbn     ：新消費税区分
'*              : vZeiritsu      ：消費税率
'*              : vNewZeiritsu   ：新消費税率
'*  戻り値      : SQL
'*	備考		: 
'*  更新履歴    : Rev 24.8.9 V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 白水
'************************************************************************
    Dim xSql
    
    xSql = ""
    '<R03_02, varchar(16),>
    xSql = xSql & " CASE WHEN 調理工程.[新旧区分] = 0 "
    xSql = xSql & "         THEN CASE WHEN (? = " & G_CON_TAX_HYOJI_KUBUN_INCLUDE & "  AND " & vZeiKbn & " = 0 ) OR ( ? = " & G_CON_TAX_HYOJI_KUBUN_EXCLUDE & " AND " & vZeiKbn & " = 1 ) "
    Call xParameterList.AddNumeric(aplngZeiHyojiKbn, 1, 0)           '税表示区分
    Call xParameterList.AddNumeric(aplngZeiHyojiKbn, 1, 0)           '税表示区分
    xSql = xSql & "              THEN ? " 
    Call xParameterList.AddNumeric(apLayoutInfoDict("R03_02").InputValue, 16,2)
    If aplngZeiHyojiKbn = G_CON_TAX_HYOJI_KUBUN_EXCLUDE Then
        xSql = xSql & "               - "
    Else
        xSql = xSql & "               + "
    End If
    xSql = xSql & "                   dbo.fn_金額計算_単価消費税取得(?," & vZeiritsu & "," & vZeiKbn & ",1)"
    Call xParameterList.AddNumeric(apLayoutInfoDict("R03_02").InputValue, 16,2)
    xSql = xSql & "              ELSE ? "
    Call xParameterList.AddNumeric(apLayoutInfoDict("R03_02").InputValue, 16,2)
    xSql = xSql & "         END "
    xSql = xSql & "     ELSE CASE WHEN (? = " & G_CON_TAX_HYOJI_KUBUN_INCLUDE & "  AND " & vNewZeiKbn & " = 0) OR (? = " & G_CON_TAX_HYOJI_KUBUN_EXCLUDE & " AND " & vNewZeiKbn & " = 1) "
    Call xParameterList.AddNumeric(aplngZeiHyojiKbn, 1, 0)           '税表示区分
    Call xParameterList.AddNumeric(aplngZeiHyojiKbn, 1, 0)           '税表示区分
    xSql = xSql & "              THEN ? " 
    Call xParameterList.AddNumeric(apLayoutInfoDict("R03_02").InputValue, 16,2)
    If aplngZeiHyojiKbn = G_CON_TAX_HYOJI_KUBUN_EXCLUDE Then
        xSql = xSql & "               - "
    Else
        xSql = xSql & "               + "
    End If
    xSql = xSql & "                   dbo.fn_金額計算_単価消費税取得(?," & vNewZeiritsu & "," & vNewZeiKbn & ",1)"
    Call xParameterList.AddNumeric(apLayoutInfoDict("R03_02").InputValue, 16,2)
    xSql = xSql & "              ELSE ? "
    Call xParameterList.AddNumeric(apLayoutInfoDict("R03_02").InputValue, 16,2)
    xSql = xSql & "          END "
    xSql = xSql & "     END "
    
    afGetGenkaCalculationSQL = xSql
    
End Function

function afGetZeiritsuSQL(ByVal vZeiritsuKbn)
'************************************************************************
'*	ファイル名	: Sub afGetZeiritsuSQL
'*	版数		: 001
'*	機能概要	: 税率（消費税率・軽減税率）を取得するSQLを作成
'*  引数        : vZeiritsuKbn ：消費税率区分
'*  戻り値      : SQL
'*	備考		: 
'*  更新履歴    : Rev 24.8.9 V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 白水
'************************************************************************
    Dim xSql
    
    'SQL文
    xSql = "  "
    xSql = xSql & " (CASE WHEN " & vZeiritsuKbn & " = 1"
    xSql = xSql & "       THEN "
    xSql = xSql & "       (CASE WHEN [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] <= CONVERT(VARCHAR, GETDATE(), 111) "
    xSql = xSql & "             THEN [M_ｺﾝﾄﾛｰﾙ].[新消費税率] "
    xSql = xSql & "             WHEN [M_ｺﾝﾄﾛｰﾙ].[旧消費税開始日] <= CONVERT(VARCHAR, GETDATE(), 111) "
    xSql = xSql & "             THEN [M_ｺﾝﾄﾛｰﾙ].[旧消費税率] "
    xSql = xSql & "             ELSE 0 "
    xSql = xSql & "        END "
    xSql = xSql & "       ) "
    xSql = xSql & "       ELSE "
    xSql = xSql & "       (CASE WHEN [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] <= CONVERT(VARCHAR, GETDATE(), 111)"
    xSql = xSql & "             THEN [M_ｺﾝﾄﾛｰﾙ].[新軽減税率] "
    xSql = xSql & "             ELSE [M_ｺﾝﾄﾛｰﾙ].[旧軽減税率] "
    xSql = xSql & "        END "
    xSql = xSql & "       ) "
    xSql = xSql & " END "
    xSql = xSql & ") "

    afGetZeiritsuSQL = xSql

End Function

%>
