<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tcr050/include_ajax.asp"-->
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"-->             <% 'SVF帳票操作クラスファイル %>
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql_shokuzai.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_preview.asp
'*  機能概要    : 帳票出力処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.1.27  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'*              : Rev 16.6.30  No.15_021 メニュー開始日情報が納品日ベースとなっていたバグ修正 by 土井
'*              : Rev 18.3.26  【保守対応】タイムアウト時間延長対応 by 末永
'*              : Rev 21.12.24  no268_生産計画発注リスト出力条件の追加 by 川上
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
    agstrLogName        = apRequestDataMap.GetStr("strLogName")
    aplngTenpo          = apRequestDataMap.GetLng("lngTenpo", 0)
    apdateRangeDateFrom = apRequestDataMap.GetStr("dateRangeDateFrom")
    aplngRangeDateDays  = apRequestDataMap.GetStr("lngRangeDateDays")
    apstrPdfType        = apRequestDataMap.GetStr("strPdfType")
    apstrKitenDay       = apRequestDataMap.GetStr("idSelect_Common_KitenDay")
    apstrWorkCreateDate = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    apdateRangeDateTo   = cfFormatDateYMD(DateAdd("d", aplngRangeDateDays - 1, apdateRangeDateFrom))
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    Call csCollectOperationLog("帳票出力")
    Call csWriteDebugLog("(kensakuAjax_preview.asp)", "aplngTenpo＝【" & aplngTenpo & "】")
    Call csWriteDebugLog("(kensakuAjax_preview.asp)", "apdateRangeDateFrom＝【" & apdateRangeDateFrom & "】")
    Call csWriteDebugLog("(kensakuAjax_preview.asp)", "apdateRangeDateTo＝【" & apdateRangeDateTo & "】")
    Call csWriteDebugLog("(kensakuAjax_preview.asp)", "apstrPdfType＝【" & apstrPdfType & "】")
    
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then
        '操作監視履歴作成処理（開始）
        Call cfSrchWriteLog_Param(apstrWorkCreateDate)
        
        'メイン処理呼び出し
        Call asAjaxMain()
        
        '操作監視履歴作成処理（終了）
        Call cfSrchWriteEndLog_Param(apstrWorkCreateDate)
        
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
'*  更新履歴    : Rev 16.1.27  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xDBResult
    Dim xWhichRpt
    Dim xobjSvfAccessor
    
    '--------------------------------------------------------
    ' 計画入力存在チェック
    '--------------------------------------------------------
    If Not afValidateExistsKeikakuData() Then
        Exit Sub
    End If
    
    '--------------------------------------------------------
    ' ワーク作成
    '--------------------------------------------------------
    Select Case apstrPdfType
    Case P_CON_PDF_TYPE_KIJI_LIST, P_CON_PDF_TYPE_SHOKUZAI_LIST
        If Not afCreateWork_KijiList(apstrPdfType) Then
            Exit Sub
        End If
    Case P_CON_PDF_TYPE_MOCHIKOMI_LIST
        If Not afCreateWork_MochikomiList() Then
            Exit Sub
        End If
    End Select
    
    '--------------------------------------------------------
    ' ワーク抽出ＳＱＬ構築
    ' 【注意】
    '   ワーク抽出SQLはSVFに渡すため、パラメータ化クエリを使わない。
    '   また、SQLが長すぎるとエラーとなるため"*"を活用すること。
    '   ※今回のクエリは割と長いが、動作確認してOKだった。
    '     ＮＧになるようならビューの活用を検討。
    '   ※apstrPdfTypeによらず、ＳＱＬは共通。
    '--------------------------------------------------------
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " *"
    xSql = xSql & ",(CASE WHEN RANK() OVER "
    xSql = xSql & "(PARTITION BY"
    xSql = xSql & " [配送部門CD]"
    xSql = xSql & ",[仕入先CD]"
    xSql = xSql & " ORDER BY"
    xSql = xSql & " [企業食材CD]"
    xSql = xSql & ",発注数1 DESC"
    xSql = xSql & ",発注数2 DESC"
    xSql = xSql & ",発注数3 DESC"
    xSql = xSql & ",発注数4 DESC"
    xSql = xSql & ",発注数5 DESC"
    xSql = xSql & ",発注数6 DESC"
    xSql = xSql & ",発注数7 DESC"
    xSql = xSql & ") % 3 = 0 THEN 1 ELSE 0 END) AS 明細罫線出力"
    xSql = xSql & " FROM "
    xSql = xSql & "(SELECT"
    xSql = xSql & " [企業CDL]"
    xSql = xSql & ",[企業名称L]"
    xSql = xSql & ",[企業名称R]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[店舗名称]"
    xSql = xSql & ",[対象期間]"
    xSql = xSql & ",[仕入先CD]"
    xSql = xSql & ",[配送部門CD]"
    xSql = xSql & ",CASE WHEN [配送部門CD] = 0 THEN [仕入先CD] ELSE [配送部門CD] END AS 仕入先配送部門CD"
    xSql = xSql & ",[仕入先名称] AS 仕入先配送部門名称"
    xSql = xSql & ",[企業食材CD]"
    xSql = xSql & ",[企業食材名称]"
    xSql = xSql & ",[入数]"
    xSql = xSql & ",[納品日1]"
    xSql = xSql & ",[納品日2]"
    xSql = xSql & ",[納品日3]"
    xSql = xSql & ",[納品日4]"
    xSql = xSql & ",[納品日5]"
    xSql = xSql & ",[納品日6]"
    xSql = xSql & ",[納品日7]"
    xSql = xSql & ",[納品曜日1]"
    xSql = xSql & ",[納品曜日2]"
    xSql = xSql & ",[納品曜日3]"
    xSql = xSql & ",[納品曜日4]"
    xSql = xSql & ",[納品曜日5]"
    xSql = xSql & ",[納品曜日6]"
    xSql = xSql & ",[納品曜日7]"
    xSql = xSql & ",SUM([発注数1]) AS 発注数1"
    xSql = xSql & ",SUM([発注数2]) AS 発注数2"
    xSql = xSql & ",SUM([発注数3]) AS 発注数3"
    xSql = xSql & ",SUM([発注数4]) AS 発注数4"
    xSql = xSql & ",SUM([発注数5]) AS 発注数5"
    xSql = xSql & ",SUM([発注数6]) AS 発注数6"
    xSql = xSql & ",SUM([発注数7]) AS 発注数7"
    xSql = xSql & " FROM [SVC_生産計画発注ﾘｽﾄ] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = '" & Session.SessionID & "'"
    xSql = xSql & " AND [作成日時] = '" & apstrWorkCreateDate & "'"
    xSql = xSql & " AND [サーバー名] = '" & apstrServerName & "'"
    xSql = xSql & " GROUP BY"
    xSql = xSql & " [企業CDL]"
    xSql = xSql & ",[企業名称L]"
    xSql = xSql & ",[企業名称R]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[店舗名称]"
    xSql = xSql & ",[対象期間]"
    xSql = xSql & ",[仕入先CD]"
    xSql = xSql & ",[配送部門CD]"
    xSql = xSql & ",[仕入先名称]"
    xSql = xSql & ",[企業食材CD]"
    xSql = xSql & ",[企業食材名称]"
    xSql = xSql & ",[入数]"
    xSql = xSql & ",[納品日1]"
    xSql = xSql & ",[納品日2]"
    xSql = xSql & ",[納品日3]"
    xSql = xSql & ",[納品日4]"
    xSql = xSql & ",[納品日5]"
    xSql = xSql & ",[納品日6]"
    xSql = xSql & ",[納品日7]"
    xSql = xSql & ",[納品曜日1]"
    xSql = xSql & ",[納品曜日2]"
    xSql = xSql & ",[納品曜日3]"
    xSql = xSql & ",[納品曜日4]"
    xSql = xSql & ",[納品曜日5]"
    xSql = xSql & ",[納品曜日6]"
    xSql = xSql & ",[納品曜日7]"
    xSql = xSql & ") AS TMP "
    xSql = xSql & " ORDER BY"
    xSql = xSql & " [配送部門CD]"
    xSql = xSql & ",[仕入先CD]"
    xSql = xSql & ",[企業食材CD]"
    xSql = xSql & ",発注数1 DESC"
    xSql = xSql & ",発注数2 DESC"
    xSql = xSql & ",発注数3 DESC"
    xSql = xSql & ",発注数4 DESC"
    xSql = xSql & ",発注数5 DESC"
    xSql = xSql & ",発注数6 DESC"
    xSql = xSql & ",発注数7 DESC"
    
    '--------------------------------------------------------
    ' データ存在チェック
    '--------------------------------------------------------
    Set xDBResult = cfIsExistData(xSql, Nothing, "asAjaxMain(kensakuAjax_preview.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
        Exit Sub
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Exit Sub
    End Select
    
    '--------------------------------------------------------
    ' 帳票出力処理実行
    '--------------------------------------------------------
    Set xobjSvfAccessor = New SvfAccessor
    xobjSvfAccessor.pLayoutFileName = apstrPdfType & ".xml"
    xobjSvfAccessor.pSql = xSql
    xobjSvfAccessor.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
    apstrPdfName = xobjSvfAccessor.Execute()
    xWhichRpt = CLng(Request.QueryString("cboReport"))
    Call csWriteDebugLog("asAjaxMain(kensakuAjax_preview.asp)", "apstrPdfName=" & apstrPdfName & ",xWhichRpt=" & xWhichRpt)
    Set xobjSvfAccessor = Nothing
    
    If apstrPdfName = "" Then
        '出力エラー
        aplngResultCode = G_CON_RESULT_CODE_REPORT_SERVER_ERROR
        Call csInsErrRepLog(err.Description,err.number)
        Call csInsErrLog(1,err.Description)
    Else
        '正常終了
    End If
    
End Sub

Function afValidateExistsKeikakuData()
'************************************************************************
'*  関数名      : Function afValidateExistsKeikakuData()
'*  機能概要    : 計画入力存在チェック兼、店舗情報の取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.1.27  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afValidateExistsKeikakuData = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [M_店舗].[店舗CD]"
    xSql = xSql & ",[M_店舗].[業態CD]"
    xSql = xSql & " FROM [M_店舗] WITH(NOLOCK)"
    If apblnIsTenpo Then
        xSql = xSql & " WHERE [M_店舗].[企業CD] = ?"
        xSql = xSql & " AND [M_店舗].[店舗CD] = ?"
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD, numeric(8, 0)
        Call xParameterList.AddNumeric(aplngLogonTenpoCd, 4, 0)         '店舗CD, numeric(4, 0)
    Else
        xSql = xSql & " INNER JOIN "
        xSql = xSql & "("
        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, aplngLogonKigyoCd, aplngTenpo, xParameterList)
        xSql = xSql & ") AS WK_店舗"
        xSql = xSql & " ON WK_店舗.企業CD = [M_店舗].[企業CD]"
        xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
    End If
    xSql = xSql & " AND EXISTS "
    xSql = xSql & "(SELECT * FROM [C_日別生産計画F] WITH(NOLOCK)"
    xSql = xSql & " WHERE [C_日別生産計画F].[企業CD] = [M_店舗].[企業CD]"
    xSql = xSql & " AND [C_日別生産計画F].[店舗CD] = [M_店舗].[店舗CD]"
    xSql = xSql & " AND [C_日別生産計画F].[年月日] BETWEEN ? AND ?"
    Call xParameterList.AddVarchar(apdateRangeDateFrom, 10)         '年月日, varchar(10)
    Call xParameterList.AddVarchar(apdateRangeDateTo, 10)           '年月日, varchar(10)
    Select Case apstrPdfType
    Case P_CON_PDF_TYPE_KIJI_LIST, P_CON_PDF_TYPE_SHOKUZAI_LIST
        xSql = xSql & " AND [C_日別生産計画F].[店内生産数] > 0"
    Case P_CON_PDF_TYPE_MOCHIKOMI_LIST
        xSql = xSql & " AND [C_日別生産計画F].[持込み数] > 0"
    End Select
    xSql = xSql & ")"
    
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afValidateExistsKeikakuData(kensakuAjax_preview.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        aplngTenpoCd    = cfTryCLng(xDBResult.RecordTbl(0, 0), 0)
        aplngGyotaiCd   = cfTryCLng(xDBResult.RecordTbl(1, 0), 0)
        afValidateExistsKeikakuData = True
    Case SQL_DATA_NONE
        '計画入力なし
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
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
    Set xParameterList = Nothing
    
End Function


Function afCreateWork_KijiList(ByVal xPdfType)
'************************************************************************
'*  関数名      : Function afCreateWork_KijiList()
'*  機能概要    : ワーク作成（生地発注リスト）
'*  引数        : ByVal xPdfType :　出力対象 
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.1.27  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    Dim xstrJoinSql
    Dim xstrItemKigyoL_CD
    Dim xstrItemKigyoL_NM
    Dim xstrItemKigyoR_Disp
    Dim xstrItemTenpoNM
    Dim xRequireExpandRecipe
    
    afCreateWork_KijiList = False
    
    If Not cfGetRptDispConf(aplngLogonKigyoCd, aplngTenpoCd, apstrWkComType, "TMP", "企業CD", "店舗CD", _
                            xstrJoinSql, xstrItemKigyoL_CD, xstrItemKigyoL_NM, xstrItemKigyoR_Disp, xstrItemTenpoNM, False) Then
        aplngResultCode = G_CON_RESULT_CODE_NG
        Exit Function
    End If
    
    '--------------------------------------------------------
    ' レシピ展開
    '--------------------------------------------------------
    'レシピ展開要否チェック
    If Not afGetRequireExpandRecipe(xRequireExpandRecipe) Then
        Exit Function
    End If
    
    If xRequireExpandRecipe Then
        'レシピ展開対象登録
        If Not afInsertTargetOfExpandRecipe() Then
            Exit Function
        End If
        
        'レシピ展開実行
        If Not afExpandRecipe_Menu() Then
            Exit Function
        End If
    End If
    
    '--------------------------------------------------------
    ' 表示対象となるメニューおよび生産対象食材情報をワークに登録
    '--------------------------------------------------------
    '生産計画入力の店内生産数>0となっているメニューおよび生産対象食材をワークに登録
    If Not afInsertWork_KijiList_WithHibetsuSeisanKeikaku(xstrJoinSql, xstrItemKigyoL_CD, xstrItemKigyoL_NM, xstrItemKigyoR_Disp, xstrItemTenpoNM, xPdfType) Then
        Exit Function
    End If
    
   '管理対象=店内生産 のメニュー かつ未登録のメニューおよび生地食材をワークに登録
    If Not afInsertWork_KijiList_WithoutHibetsuSeisanKeikaku(xstrJoinSql, xstrItemKigyoL_CD, xstrItemKigyoL_NM, xstrItemKigyoR_Disp, xstrItemTenpoNM, xPdfType) Then
        Exit Function
    End If
    
    
    '--------------------------------------------------------
    ' 発注数等の情報をワークに更新
    '--------------------------------------------------------
    If Not afUpdateWork_DailyValue() Then
        Exit Function
    End If
    
    afCreateWork_KijiList = True
    
End Function

Function afCreateWork_MochikomiList()
'************************************************************************
'*  関数名      : Function afCreateWork_MochikomiList()
'*  機能概要    : ワーク作成（持込みリスト）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.1.27  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    Dim xstrJoinSql
    Dim xstrItemKigyoL_CD
    Dim xstrItemKigyoL_NM
    Dim xstrItemKigyoR_Disp
    Dim xstrItemTenpoNM
    Dim xRequireExpandRecipe
    
    afCreateWork_MochikomiList = False
    
    If Not cfGetRptDispConf(aplngLogonKigyoCd, aplngTenpoCd, apstrWkComType, "TMP", "企業CD", "店舗CD", _
                            xstrJoinSql, xstrItemKigyoL_CD, xstrItemKigyoL_NM, xstrItemKigyoR_Disp, xstrItemTenpoNM, False) Then
        aplngResultCode = G_CON_RESULT_CODE_NG
        Exit Function
    End If
    
    '--------------------------------------------------------
    ' 表示対象となるメニューおよび生産対象食材情報をワークに登録
    '--------------------------------------------------------
    '生産計画入力の持込み数>0となっているメニューおよび持込み食材をワークに登録
    If Not afInsertWork_MochikomiList_WithHibetsuSeisanKeikaku(xstrJoinSql, xstrItemKigyoL_CD, xstrItemKigyoL_NM, xstrItemKigyoR_Disp, xstrItemTenpoNM) Then
        Exit Function
    End If
    
   '管理対象=持込み のメニュー かつ未登録のメニューおよび持込み食材をワークに登録
    If Not afInsertWork_MochikomiList_WithoutHibetsuSeisanKeikaku(xstrJoinSql, xstrItemKigyoL_CD, xstrItemKigyoL_NM, xstrItemKigyoR_Disp, xstrItemTenpoNM) Then
        Exit Function
    End If
    
    
    '--------------------------------------------------------
    ' 発注数等の情報をワークに更新
    '--------------------------------------------------------
    If Not afUpdateWork_DailyValue() Then
        Exit Function
    End If
    
    afCreateWork_MochikomiList = True
    
End Function

Function afGetRequireExpandRecipe(ByRef rRequireExpandRecipe)
'************************************************************************
'*  関数名      : Function afGetRequireExpandRecipe
'*  機能概要    : レシピ展開要否チェック
'*  引数        : ByRef rRequireExpandRecipe  : レシピ展開要否(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.27  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetRequireExpandRecipe = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT * FROM [C_日別生産計画F] WITH(NOLOCK)"
    xSql = xSql & " WHERE [C_日別生産計画F].[企業CD] = ?"
    xSql = xSql & " AND [C_日別生産計画F].[店舗CD] = ?"
    xSql = xSql & " AND [C_日別生産計画F].[年月日] BETWEEN ? AND ?"
    xSql = xSql & " AND [C_日別生産計画F].[店内生産数] > 0"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)          '店舗CD, numeric(4, 0)
    Call xParameterList.AddVarchar(apdateRangeDateFrom, 10)     '年月日, varchar(10)
    Call xParameterList.AddVarchar(apdateRangeDateTo, 10)       '年月日, varchar(10)
    xSql = xSql & " AND (EXISTS "
    xSql = xSql & "(SELECT * FROM [M_店舗ﾚｼﾋﾟ] AS レシピ WITH(NOLOCK)"
    xSql = xSql & " WHERE レシピ.[企業CD] = [C_日別生産計画F].[企業CD]"
    xSql = xSql & " AND レシピ.[店舗CD] = [C_日別生産計画F].[店舗CD]"
    xSql = xSql & " AND レシピ.[ﾒﾆｭｰCD] = [C_日別生産計画F].[ﾒﾆｭｰCD]"
    xSql = xSql & " AND レシピ.[ﾒﾆｭｰ区分] = 0"
    xSql = xSql & " AND レシピ.[新旧区分] IN (0, 2)"
    xSql = xSql & ")"
    xSql = xSql & " OR EXISTS "
    xSql = xSql & "(SELECT * FROM [M_ﾚｼﾋﾟ] AS レシピ WITH(NOLOCK)"
    xSql = xSql & " WHERE レシピ.[企業CD] = [C_日別生産計画F].[企業CD]"
    xSql = xSql & " AND レシピ.[業態CD] IN (0, ?)"
    xSql = xSql & " AND レシピ.[ﾒﾆｭｰCD] = [C_日別生産計画F].[ﾒﾆｭｰCD]"
    xSql = xSql & " AND レシピ.[ﾒﾆｭｰ区分] = 0"
    xSql = xSql & " AND レシピ.[新旧区分] IN (0, 2)"
    Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)         '業態CD, numeric(4, 0)
    xSql = xSql & ")"
    xSql = xSql & ")"
    xSql = xSql & " AND NOT EXISTS "
    xSql = xSql & "(SELECT * FROM [TMP_レシピ展開_メニュー] WITH(NOLOCK)"
    xSql = xSql & " WHERE [TMP_レシピ展開_メニュー].[企業CD] = [C_日別生産計画F].[企業CD]"
    xSql = xSql & " AND [TMP_レシピ展開_メニュー].[店舗CD] = [C_日別生産計画F].[店舗CD]"
    xSql = xSql & " AND [TMP_レシピ展開_メニュー].[ﾒﾆｭｰCD] = [C_日別生産計画F].[ﾒﾆｭｰCD]"
    xSql = xSql & ")"
    
    Set xDBResult = cfIsExistData(xSql, xParameterList, "afGetRequireExpandRecipe(kensakuAjax_preview.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rRequireExpandRecipe = True
        afGetRequireExpandRecipe = True
    Case SQL_DATA_NONE
        rRequireExpandRecipe = False
        afGetRequireExpandRecipe = True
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

Function afInsertTargetOfExpandRecipe()
'************************************************************************
'*  関数名      : Function afInsertTargetOfExpandRecipe
'*  機能概要    : レシピ展開対象登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.27  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertTargetOfExpandRecipe = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [WM_ﾚｼﾋﾟ展開対象] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[業態CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[メニューCD]"
    xSql = xSql & ",[メニュー区分]"
    xSql = xSql & ",[事前登録フラグ]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT DISTINCT"
    xSql = xSql & " ? AS [SESSIONID]"
    xSql = xSql & ",? AS [作成日時]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    xSql = xSql & ",[C_日別生産計画F].[企業CD]"
    xSql = xSql & ",0 AS [業態CD]"
    xSql = xSql & ",[C_日別生産計画F].[店舗CD]"
    xSql = xSql & ",[C_日別生産計画F].[ﾒﾆｭｰCD]"
    xSql = xSql & ",0 AS [メニュー区分]"
    xSql = xSql & ",1 AS [事前登録フラグ]"
    xSql = xSql & " FROM [C_日別生産計画F] WITH(NOLOCK)"
    xSql = xSql & " WHERE [C_日別生産計画F].[企業CD] = ?"
    xSql = xSql & " AND [C_日別生産計画F].[店舗CD] = ?"
    xSql = xSql & " AND [C_日別生産計画F].[年月日] BETWEEN ? AND ?"
    xSql = xSql & " AND [C_日別生産計画F].[店内生産数] > 0"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)          '店舗CD, numeric(4, 0)
    Call xParameterList.AddVarchar(apdateRangeDateFrom, 10)     '年月日, varchar(10)
    Call xParameterList.AddVarchar(apdateRangeDateTo, 10)       '年月日, varchar(10)
    xSql = xSql & " AND (EXISTS "
    xSql = xSql & "(SELECT * FROM [M_店舗ﾚｼﾋﾟ] AS レシピ WITH(NOLOCK)"
    xSql = xSql & " WHERE レシピ.[企業CD] = [C_日別生産計画F].[企業CD]"
    xSql = xSql & " AND レシピ.[店舗CD] = [C_日別生産計画F].[店舗CD]"
    xSql = xSql & " AND レシピ.[ﾒﾆｭｰCD] = [C_日別生産計画F].[ﾒﾆｭｰCD]"
    xSql = xSql & " AND レシピ.[ﾒﾆｭｰ区分] = 0"
    xSql = xSql & " AND レシピ.[新旧区分] IN (0, 2)"
    xSql = xSql & ")"
    xSql = xSql & " OR EXISTS "
    xSql = xSql & "(SELECT * FROM [M_ﾚｼﾋﾟ] AS レシピ WITH(NOLOCK)"
    xSql = xSql & " WHERE レシピ.[企業CD] = [C_日別生産計画F].[企業CD]"
    xSql = xSql & " AND レシピ.[業態CD] IN (0, ?)"
    xSql = xSql & " AND レシピ.[ﾒﾆｭｰCD] = [C_日別生産計画F].[ﾒﾆｭｰCD]"
    xSql = xSql & " AND レシピ.[ﾒﾆｭｰ区分] = 0"
    xSql = xSql & " AND レシピ.[新旧区分] IN (0, 2)"
    Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)         '業態CD, numeric(4, 0)
    xSql = xSql & ")"
    xSql = xSql & ")"
    xSql = xSql & " AND NOT EXISTS "
    xSql = xSql & "(SELECT * FROM [TMP_レシピ展開_メニュー] WITH(NOLOCK)"
    xSql = xSql & " WHERE [TMP_レシピ展開_メニュー].[企業CD] = [C_日別生産計画F].[企業CD]"
    xSql = xSql & " AND [TMP_レシピ展開_メニュー].[店舗CD] = [C_日別生産計画F].[店舗CD]"
    xSql = xSql & " AND [TMP_レシピ展開_メニュー].[ﾒﾆｭｰCD] = [C_日別生産計画F].[ﾒﾆｭｰCD]"
    xSql = xSql & ")"
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertTargetOfExpandRecipe(kensakuAjax_preview.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertTargetOfExpandRecipe = True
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

Function afExpandRecipe_Menu()
'************************************************************************
'*  関数名      : Function afExpandRecipe_Menu
'*  機能概要    : レシピ展開実行
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.27  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    Dim xObjRecipe
    Dim xResult
    
    afExpandRecipe_Menu = False
    
    On Error Resume Next 'Require 'On Error Resume Next' for ExpandRecipe_Menu
    Set xObjRecipe = Server.CreateObject(P_CON_COM_NAME_RECIPE)
    If err <> 0 Then
        Call csWriteErrorLog("afExpandRecipe_Menu(kensakuAjax_preview.asp)", "【CreateObjectエラー】")
        aplngResultCode = G_CON_RESULT_CODE_NG
        Exit Function
    End If
    Call xObjRecipe.Initialize(DB_CONNECTSTRING_MSSQL)
    
    Call csWriteDebugLog("afExpandRecipe_Menu(kensakuAjax_preview.asp)", "xObjRecipe.ExpandRecipe_Menu(Session.SessionID, apstrWorkCreateDate, aplngLogonKigyoCd, "", aplngTenpoCd, "")")
    Call csWriteDebugLog("afExpandRecipe_Menu(kensakuAjax_preview.asp)", "Session.SessionID＝" & Session.SessionID)
    Call csWriteDebugLog("afExpandRecipe_Menu(kensakuAjax_preview.asp)", "apstrWorkCreateDate＝" & apstrWorkCreateDate)
    Call csWriteDebugLog("afExpandRecipe_Menu(kensakuAjax_preview.asp)", "aplngLogonKigyoCd＝" & aplngLogonKigyoCd)
    Call csWriteDebugLog("afExpandRecipe_Menu(kensakuAjax_preview.asp)", "aplngTenpoCd＝" & aplngTenpoCd)
    xResult = xObjRecipe.ExpandRecipe_Menu(Session.SessionID, apstrWorkCreateDate, aplngLogonKigyoCd, "", aplngTenpoCd, "")
    If err <> 0 Or xResult <> 0 Then
        Call csWriteErrorLog("afExpandRecipe_Menu(kensakuAjax_preview.asp)", "【レシピ展開エラー】")
        aplngResultCode = G_CON_RESULT_CODE_NG
        Exit Function
    End If
    Set xObjRecipe = Nothing
    On Error GoTo 0
    
    afExpandRecipe_Menu = True
    
End Function


Function afInsertWork_KijiList_WithHibetsuSeisanKeikaku(ByVal vstrJoinSql, ByVal vstrItemKigyoL_CD, ByVal vstrItemKigyoL_NM, ByVal vstrItemKigyoR_Disp, ByVal vstrItemTenpoNM, ByVal vPdfType)
'************************************************************************
'*  関数名      : Function afInsertWork_KijiList_WithHibetsuSeisanKeikaku()
'*  機能概要    : 生産計画入力の店内生産数>0となっているメニューおよび生産対象食材をワークに登録
'*  引数        : ByVal vstrJoinSql         : 帳票表示設定情報取得用の結合SQL
'*              : ByVal vstrItemKigyoL_CD   : 表示項目名_企業LCD
'*              : ByVal vstrItemKigyoL_NM   : 表示項目名_企業L名称
'*              : ByVal vstrItemKigyoR_Disp : 表示項目名_企業R
'*              : ByVal vstrItemTenpoNM     : 表示項目名_店舗名称
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.1.27  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'*              : Rev 18.3.26  【保守対応】タイムアウト時間延長対応 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xRangeDate
    Dim xObjArgument
    
    afInsertWork_KijiList_WithHibetsuSeisanKeikaku = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [SVC_生産計画発注ﾘｽﾄ] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[企業CDL]"
    xSql = xSql & ",[企業名称L]"
    xSql = xSql & ",[企業名称R]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[店舗名称]"
    xSql = xSql & ",[対象期間]"
    xSql = xSql & ",[仕入先CD]"
    xSql = xSql & ",[配送部門CD]"
    xSql = xSql & ",[仕入先名称]"
    xSql = xSql & ",[ﾒﾆｭｰCD]"
    xSql = xSql & ",[企業食材CD]"
    xSql = xSql & ",[企業食材名称]"
    xSql = xSql & ",[業者食材CD]"
    xSql = xSql & ",[入数]"
    xSql = xSql & ",[食材調理利用量]"
    xSql = xSql & ",[開始日]"
    xSql = xSql & ",[終了日]"
    xSql = xSql & ",[ﾕｰｻﾞID]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " ? AS [SESSIONID]"
    xSql = xSql & ",? AS [作成日時]"
    xSql = xSql & ",? AS [サーバー名]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & ",TMP.[企業CD]"
    xSql = xSql & "," & vstrItemKigyoL_CD & " AS [企業CDL]"
    xSql = xSql & "," & vstrItemKigyoL_NM & " AS [企業名称L]"
    xSql = xSql & "," & vstrItemKigyoR_Disp & " AS [企業名称R]"
    xSql = xSql & ",TMP.[店舗CD]"
    xSql = xSql & "," & vstrItemTenpoNM & " AS [店舗名称]"
    xSql = xSql & ",? AS [対象期間]"
    xRangeDate = ""
    xRangeDate = xRangeDate & apdateRangeDateFrom & "(" & WeekDayName(Weekday(apdateRangeDateFrom), True) & ") ～ "
    xRangeDate = xRangeDate & apdateRangeDateTo & "(" & WeekDayName(Weekday(apdateRangeDateTo), True) & ")"
    Call xParameterList.AddVarchar(xRangeDate, 50)     '対象期間, varchar(50)
    xSql = xSql & ",TMP.仕入先CD"
    xSql = xSql & ",TMP.配送部門CD"
    xSql = xSql & ",TMP.仕入先名称"
    xSql = xSql & ",TMP.ﾒﾆｭｰCD"
    xSql = xSql & ",TMP.企業食材CD"
    xSql = xSql & ",LEFT(TMP.企業食材名称, 40)"
    xSql = xSql & ",TMP.業者食材CD"
    xSql = xSql & ",TMP.入数"
    xSql = xSql & ",TMP.食材調理利用量"
    xSql = xSql & ",TMP.開始日"
    xSql = xSql & ",TMP.終了日"
    xSql = xSql & ",? AS [ﾕｰｻﾞID]"
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)     'ﾕｰｻﾞID, varchar(8)
    xSql = xSql & " FROM "
    xSql = xSql & "(SELECT"
    xSql = xSql & " 生産計画メニュー.[企業CD]"
    xSql = xSql & ",生産計画メニュー.[店舗CD]"
    xSql = xSql & ",生産計画メニュー.[ﾒﾆｭｰCD]"
    xSql = xSql & ",CASE WHEN 店舗使用食材.開始日 < メニューレシピ.[開始日] AND 店舗使用食材.取扱開始日 < メニューレシピ.[開始日]"
    xSql = xSql & " THEN メニューレシピ.[開始日]"
    xSql = xSql & " WHEN 店舗使用食材.開始日 < 店舗使用食材.取扱開始日 AND メニューレシピ.[開始日] < 店舗使用食材.取扱開始日"
    xSql = xSql & " THEN 店舗使用食材.取扱開始日"
    xSql = xSql & " ELSE 店舗使用食材.開始日"
    xSql = xSql & " END AS 開始日"
    xSql = xSql & ",CASE WHEN 店舗使用食材.終了日 > メニューレシピ.[終了日] AND 店舗使用食材.取扱終了日 > メニューレシピ.[終了日]"
    xSql = xSql & " THEN メニューレシピ.[終了日]"
    xSql = xSql & " WHEN 店舗使用食材.終了日 > 店舗使用食材.取扱開始日 AND メニューレシピ.[開始日] > 店舗使用食材.取扱終了日"
    xSql = xSql & " THEN 店舗使用食材.取扱終了日"
    xSql = xSql & " ELSE 店舗使用食材.終了日"
    xSql = xSql & " END AS 終了日"
    xSql = xSql & ",メニューレシピ.[企業食材CD]"
    xSql = xSql & ",メニューレシピ.[食材調理利用量]"
    xSql = xSql & ",店舗使用食材.企業食材名称"
    xSql = xSql & ",店舗使用食材.業者食材CD"
    xSql = xSql & ",店舗使用食材.仕入先CD"
    xSql = xSql & ",CASE WHEN 店舗使用食材.配送部門CD = 生産計画メニュー.[店舗CD]"
    xSql = xSql & " THEN 0"
    xSql = xSql & " ELSE 店舗使用食材.配送部門CD"
    xSql = xSql & " END AS 配送部門CD"
    xSql = xSql & ",CASE WHEN 店舗使用食材.配送部門CD = 生産計画メニュー.[店舗CD] OR 店舗使用食材.配送部門CD = 0"
    xSql = xSql & " THEN [M_企業仕入先].[仕入先略称]"
    xSql = xSql & " ELSE 店舗使用食材.配送部門名称"
    xSql = xSql & " END AS 仕入先名称"
    xSql = xSql & ",CASE WHEN 店舗使用食材.配送部門CD = 生産計画メニュー.[店舗CD] OR 店舗使用食材.配送部門CD = 0"
    xSql = xSql & " THEN 店舗使用食材.発注入数"
    xSql = xSql & " ELSE 店舗使用食材.本部入数"
    xSql = xSql & " END AS 入数"
    xSql = xSql & " FROM "
    xSql = xSql & "(SELECT DISTINCT"
    xSql = xSql & " [C_日別生産計画F].[企業CD]"
    xSql = xSql & ",[C_日別生産計画F].[店舗CD]"
    xSql = xSql & ",[C_日別生産計画F].[ﾒﾆｭｰCD]"
    xSql = xSql & " FROM [C_日別生産計画F] WITH(NOLOCK)"
    xSql = xSql & " WHERE [C_日別生産計画F].[企業CD] = ?"
    xSql = xSql & " AND [C_日別生産計画F].[店舗CD] = ?"
    xSql = xSql & " AND [C_日別生産計画F].[年月日] BETWEEN ? AND ?"
    xSql = xSql & " AND [C_日別生産計画F].[店内生産数] > 0"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)          '店舗CD, numeric(4, 0)
    Call xParameterList.AddVarchar(apdateRangeDateFrom, 10)     '開始日, varchar(10)
    Call xParameterList.AddVarchar(apdateRangeDateTo, 10)       '終了日, varchar(10)
    xSql = xSql & ") AS 生産計画メニュー"
    xSql = xSql & " INNER JOIN "
    xSql = xSql & "(SELECT"
    xSql = xSql & " [企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[ﾒﾆｭｰCD]"
    xSql = xSql & ",[開始日]"
    xSql = xSql & ",[終了日]"
    xSql = xSql & ",[企業食材CD]"
    xSql = xSql & ",SUM([食材調理利用量]) AS 食材調理利用量"
    xSql = xSql & " FROM [TMP_レシピ展開_メニュー] WITH(NOLOCK)"
    xSql = xSql & " WHERE [半製品区分] = 0"
    xSql = xSql & " GROUP BY"
    xSql = xSql & " [企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[ﾒﾆｭｰCD]"
    xSql = xSql & ",[開始日]"
    xSql = xSql & ",[終了日]"
    xSql = xSql & ",[企業食材CD]"
    xSql = xSql & ") AS メニューレシピ"
    xSql = xSql & " ON メニューレシピ.[企業CD] = 生産計画メニュー.[企業CD]"
    xSql = xSql & " AND メニューレシピ.[店舗CD] = 生産計画メニュー.[店舗CD]"
    xSql = xSql & " AND メニューレシピ.[ﾒﾆｭｰCD] = 生産計画メニュー.[ﾒﾆｭｰCD]"
    xSql = xSql & " AND メニューレシピ.[開始日] <= ?"
    xSql = xSql & " AND メニューレシピ.[終了日] > ?"
    Call xParameterList.AddVarchar(apdateRangeDateTo, 10)       '開始日, varchar(10)
    Call xParameterList.AddVarchar(apdateRangeDateFrom, 10)     '終了日, varchar(10)
    Set xObjArgument = New Argument_TenpoShiyoShokuzai
    xObjArgument.Select_KigyoItem = True
    xObjArgument.Select_ShiiresakiItem = True
    xSql = xSql & " INNER JOIN "
    xSql = xSql & "("
    xSql = xSql & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument)
    xSql = xSql & ") AS 店舗使用食材"
    xSql = xSql & " ON 店舗使用食材.企業CD = メニューレシピ.[企業CD]"
    xSql = xSql & " AND 店舗使用食材.店舗CD = メニューレシピ.[店舗CD]"
    xSql = xSql & " AND 店舗使用食材.企業食材CD = メニューレシピ.[企業食材CD]"
    xSql = xSql & " AND 店舗使用食材.開始日 <= ?"
    xSql = xSql & " AND 店舗使用食材.終了日 > ?"
    Call xParameterList.AddVarchar(apdateRangeDateTo, 10)       '開始日, varchar(10)
    Call xParameterList.AddVarchar(apdateRangeDateFrom, 10)     '終了日, varchar(10)
    Set xObjArgument = Nothing
    xSql = xSql & " LEFT JOIN [M_企業仕入先] WITH(NOLOCK)"
    xSql = xSql & " ON [M_企業仕入先].[企業CD] = 店舗使用食材.企業CD"
    xSql = xSql & " AND [M_企業仕入先].[仕入先CD] = 店舗使用食材.仕入先CD"
    xSql = xSql & " WHERE EXISTS "
    xSql = xSql & "(SELECT * FROM [MNT_生産管理ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
    xSql = xSql & " WHERE [MNT_生産管理ｺﾝﾄﾛｰﾙ].[企業CD] = 店舗使用食材.企業CD"
    Select Case vPdfType
    Case P_CON_PDF_TYPE_KIJI_LIST
        xSql = xSql & " AND ',' + MNT_生産管理ｺﾝﾄﾛｰﾙ.生地用大分類CD + ',' like '%,' + Convert(Varchar, 店舗使用食材.大分類CD) + ',%'"
    Case P_CON_PDF_TYPE_SHOKUZAI_LIST
        xSql = xSql & " AND ',' + MNT_生産管理ｺﾝﾄﾛｰﾙ.食材発注用大分類CD + ',' like '%,' + Convert(Varchar, 店舗使用食材.大分類CD) + ',%'"
    End Select
    xSql = xSql & ")"
    xSql = xSql & ") AS TMP"
    xSql = xSql & vstrJoinSql
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_KijiList_WithHibetsuSeisanKeikaku(preview_ajax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWork_KijiList_WithHibetsuSeisanKeikaku = True
    Case Else
        'SQL_NG
        afInsertWork_KijiList_WithHibetsuSeisanKeikaku = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afInsertWork_KijiList_WithoutHibetsuSeisanKeikaku(ByVal vstrJoinSql, ByVal vstrItemKigyoL_CD, ByVal vstrItemKigyoL_NM, ByVal vstrItemKigyoR_Disp, ByVal vstrItemTenpoNM, ByVal vPdfType)
'************************************************************************
'*  関数名      : Function afInsertWork_KijiList_WithoutHibetsuSeisanKeikaku()
'*  機能概要    : 管理対象=店内生産 のメニュー かつ未登録のメニューおよび生地食材をワークに登録
'*  引数        : ByVal vstrJoinSql         : 帳票表示設定情報取得用の結合SQL
'*              : ByVal vstrItemKigyoL_CD   : 表示項目名_企業LCD
'*              : ByVal vstrItemKigyoL_NM   : 表示項目名_企業L名称
'*              : ByVal vstrItemKigyoR_Disp : 表示項目名_企業R
'*              : ByVal vstrItemTenpoNM     : 表示項目名_店舗名称
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.1.27  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'*              : Rev 18.3.26  【保守対応】タイムアウト時間延長対応 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xRangeDate
    Dim xObjArgument
    
    afInsertWork_KijiList_WithoutHibetsuSeisanKeikaku = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [SVC_生産計画発注ﾘｽﾄ] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[企業CDL]"
    xSql = xSql & ",[企業名称L]"
    xSql = xSql & ",[企業名称R]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[店舗名称]"
    xSql = xSql & ",[対象期間]"
    xSql = xSql & ",[仕入先CD]"
    xSql = xSql & ",[配送部門CD]"
    xSql = xSql & ",[仕入先名称]"
    xSql = xSql & ",[ﾒﾆｭｰCD]"
    xSql = xSql & ",[企業食材CD]"
    xSql = xSql & ",[企業食材名称]"
    xSql = xSql & ",[業者食材CD]"
    xSql = xSql & ",[入数]"
    xSql = xSql & ",[食材調理利用量]"
    xSql = xSql & ",[開始日]"
    xSql = xSql & ",[終了日]"
    xSql = xSql & ",[ﾕｰｻﾞID]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " ? AS [SESSIONID]"
    xSql = xSql & ",? AS [作成日時]"
    xSql = xSql & ",? AS [サーバー名]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & ",TMP.[企業CD]"
    xSql = xSql & "," & vstrItemKigyoL_CD & " AS [企業CDL]"
    xSql = xSql & "," & vstrItemKigyoL_NM & " AS [企業名称L]"
    xSql = xSql & "," & vstrItemKigyoR_Disp & " AS [企業名称R]"
    xSql = xSql & ",TMP.[店舗CD]"
    xSql = xSql & "," & vstrItemTenpoNM & " AS [店舗名称]"
    xSql = xSql & ",? AS [対象期間]"
    xRangeDate = ""
    xRangeDate = xRangeDate & apdateRangeDateFrom & "(" & WeekDayName(Weekday(apdateRangeDateFrom), True) & ") ～ "
    xRangeDate = xRangeDate & apdateRangeDateTo & "(" & WeekDayName(Weekday(apdateRangeDateTo), True) & ")"
    Call xParameterList.AddVarchar(xRangeDate, 50)     '対象期間, varchar(50)
    xSql = xSql & ",TMP.仕入先CD"
    xSql = xSql & ",TMP.配送部門CD"
    xSql = xSql & ",TMP.仕入先名称"
    xSql = xSql & ",TMP.ﾒﾆｭｰCD"
    xSql = xSql & ",TMP.企業食材CD"
    xSql = xSql & ",LEFT(TMP.企業食材名称, 40)"
    xSql = xSql & ",TMP.業者食材CD"
    xSql = xSql & ",TMP.入数"
    xSql = xSql & ",TMP.食材調理利用量"
    xSql = xSql & ",TMP.開始日"
    xSql = xSql & ",TMP.終了日"
    xSql = xSql & ",? AS [ﾕｰｻﾞID]"
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)     'ﾕｰｻﾞID, varchar(8)
    xSql = xSql & " FROM "
    xSql = xSql & "(SELECT"
    xSql = xSql & " [M_生産管理対象ﾒﾆｭｰ].[企業CD]"
    xSql = xSql & ",[M_生産管理対象ﾒﾆｭｰ].[店舗CD]"
    xSql = xSql & ",[M_生産管理対象ﾒﾆｭｰ].[ﾒﾆｭｰCD]"
    xSql = xSql & ",CASE WHEN 店舗使用食材.開始日 < メニューレシピ.[開始日] AND 店舗使用食材.取扱開始日 < メニューレシピ.[開始日]"
    xSql = xSql & " THEN メニューレシピ.[開始日]"
    xSql = xSql & " WHEN 店舗使用食材.開始日 < 店舗使用食材.取扱開始日 AND メニューレシピ.[開始日] < 店舗使用食材.取扱開始日"
    xSql = xSql & " THEN 店舗使用食材.取扱開始日"
    xSql = xSql & " ELSE 店舗使用食材.開始日"
    xSql = xSql & " END AS 開始日"
    xSql = xSql & ",CASE WHEN 店舗使用食材.終了日 > メニューレシピ.[終了日] AND 店舗使用食材.取扱終了日 > メニューレシピ.[終了日]"
    xSql = xSql & " THEN メニューレシピ.[終了日]"
    xSql = xSql & " WHEN 店舗使用食材.終了日 > 店舗使用食材.取扱開始日 AND メニューレシピ.[開始日] > 店舗使用食材.取扱終了日"
    xSql = xSql & " THEN 店舗使用食材.取扱終了日"
    xSql = xSql & " ELSE 店舗使用食材.終了日"
    xSql = xSql & " END AS 終了日"
    xSql = xSql & ",メニューレシピ.[企業食材CD]"
    xSql = xSql & ",メニューレシピ.食材調理利用量"
    xSql = xSql & ",店舗使用食材.企業食材名称"
    xSql = xSql & ",店舗使用食材.業者食材CD"
    xSql = xSql & ",店舗使用食材.仕入先CD"
    xSql = xSql & ",CASE WHEN 店舗使用食材.配送部門CD = [M_生産管理対象ﾒﾆｭｰ].[店舗CD]"
    xSql = xSql & " THEN 0"
    xSql = xSql & " ELSE 店舗使用食材.配送部門CD"
    xSql = xSql & " END AS 配送部門CD"
    xSql = xSql & ",CASE WHEN 店舗使用食材.配送部門CD = [M_生産管理対象ﾒﾆｭｰ].[店舗CD] OR 店舗使用食材.配送部門CD = 0"
    xSql = xSql & " THEN [M_企業仕入先].[仕入先略称]"
    xSql = xSql & " ELSE 店舗使用食材.配送部門名称"
    xSql = xSql & " END AS 仕入先名称"
    xSql = xSql & ",CASE WHEN 店舗使用食材.配送部門CD = [M_生産管理対象ﾒﾆｭｰ].[店舗CD] OR 店舗使用食材.配送部門CD = 0"
    xSql = xSql & " THEN 店舗使用食材.発注入数"
    xSql = xSql & " ELSE 店舗使用食材.本部入数"
    xSql = xSql & " END AS 入数"
    xSql = xSql & " FROM [M_生産管理対象ﾒﾆｭｰ] WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN "
    xSql = xSql & "(SELECT"
    xSql = xSql & " [企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[ﾒﾆｭｰCD]"
    xSql = xSql & ",[開始日]"
    xSql = xSql & ",[終了日]"
    xSql = xSql & ",[企業食材CD]"
    xSql = xSql & ",SUM([食材調理利用量]) AS 食材調理利用量"
    xSql = xSql & " FROM [TMP_レシピ展開_メニュー] WITH(NOLOCK)"
    xSql = xSql & " WHERE [半製品区分] = 0"
    xSql = xSql & " GROUP BY"
    xSql = xSql & " [企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[ﾒﾆｭｰCD]"
    xSql = xSql & ",[開始日]"
    xSql = xSql & ",[終了日]"
    xSql = xSql & ",[企業食材CD]"
    xSql = xSql & ") AS メニューレシピ"
    xSql = xSql & " ON メニューレシピ.[企業CD] = [M_生産管理対象ﾒﾆｭｰ].[企業CD]"
    xSql = xSql & " AND メニューレシピ.[店舗CD] = [M_生産管理対象ﾒﾆｭｰ].[店舗CD]"
    xSql = xSql & " AND メニューレシピ.[ﾒﾆｭｰCD] = [M_生産管理対象ﾒﾆｭｰ].[ﾒﾆｭｰCD]"
    xSql = xSql & " AND メニューレシピ.[開始日] <= ?"
    xSql = xSql & " AND メニューレシピ.[終了日] > ?"
    Call xParameterList.AddVarchar(apdateRangeDateTo, 10)       '開始日, varchar(10)
    Call xParameterList.AddVarchar(apdateRangeDateFrom, 10)     '終了日, varchar(10)
    Set xObjArgument = New Argument_TenpoShiyoShokuzai
    xObjArgument.Select_KigyoItem = True
    xObjArgument.Select_ShiiresakiItem = True
    xSql = xSql & " INNER JOIN "
    xSql = xSql & "("
    xSql = xSql & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument)
    xSql = xSql & ") AS 店舗使用食材"
    xSql = xSql & " ON 店舗使用食材.企業CD = メニューレシピ.[企業CD]"
    xSql = xSql & " AND 店舗使用食材.店舗CD = メニューレシピ.[店舗CD]"
    xSql = xSql & " AND 店舗使用食材.企業食材CD = メニューレシピ.[企業食材CD]"
    xSql = xSql & " AND 店舗使用食材.開始日 <= ?"
    xSql = xSql & " AND 店舗使用食材.終了日 > ?"
    Call xParameterList.AddVarchar(apdateRangeDateTo, 10)       '開始日, varchar(10)
    Call xParameterList.AddVarchar(apdateRangeDateFrom, 10)     '終了日, varchar(10)
    Set xObjArgument = Nothing
    xSql = xSql & " LEFT JOIN [M_企業仕入先] WITH(NOLOCK)"
    xSql = xSql & " ON [M_企業仕入先].[企業CD] = 店舗使用食材.企業CD"
    xSql = xSql & " AND [M_企業仕入先].[仕入先CD] = 店舗使用食材.仕入先CD"
    xSql = xSql & " WHERE [M_生産管理対象ﾒﾆｭｰ].[企業CD] = ?"
    xSql = xSql & " AND [M_生産管理対象ﾒﾆｭｰ].[店舗CD] = ?"
    xSql = xSql & " AND [M_生産管理対象ﾒﾆｭｰ].[管理区分] IN (2,3,4)"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)          '店舗CD, numeric(4, 0)
    xSql = xSql & " AND EXISTS "
    xSql = xSql & "(SELECT * FROM [MNT_生産管理ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
    xSql = xSql & " WHERE [MNT_生産管理ｺﾝﾄﾛｰﾙ].[企業CD] = 店舗使用食材.企業CD"
    Select Case vPdfType
    Case P_CON_PDF_TYPE_KIJI_LIST
        xSql = xSql & " AND ',' + MNT_生産管理ｺﾝﾄﾛｰﾙ.生地用大分類CD + ',' like '%,' + Convert(Varchar, 店舗使用食材.大分類CD) + ',%'"
    Case P_CON_PDF_TYPE_SHOKUZAI_LIST
        xSql = xSql & " AND ',' + MNT_生産管理ｺﾝﾄﾛｰﾙ.食材発注用大分類CD + ',' like '%,' + Convert(Varchar, 店舗使用食材.大分類CD) + ',%'"
    End Select
    xSql = xSql & ")"
    xSql = xSql & " AND NOT EXISTS "
    xSql = xSql & "(SELECT * FROM [SVC_生産計画発注ﾘｽﾄ] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SVC_生産計画発注ﾘｽﾄ].[SESSIONID] = ?"
    xSql = xSql & " AND [SVC_生産計画発注ﾘｽﾄ].[作成日時] = ?"
    xSql = xSql & " AND [SVC_生産計画発注ﾘｽﾄ].[サーバー名] = ?"
    xSql = xSql & " AND [SVC_生産計画発注ﾘｽﾄ].[ﾒﾆｭｰCD] = [M_生産管理対象ﾒﾆｭｰ].[ﾒﾆｭｰCD]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & ")"
    xSql = xSql & ") AS TMP"
    xSql = xSql & vstrJoinSql
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_KijiList_WithoutHibetsuSeisanKeikaku(preview_ajax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWork_KijiList_WithoutHibetsuSeisanKeikaku = True
    Case Else
        'SQL_NG
        afInsertWork_KijiList_WithoutHibetsuSeisanKeikaku = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function afInsertWork_MochikomiList_WithHibetsuSeisanKeikaku(ByVal vstrJoinSql, ByVal vstrItemKigyoL_CD, ByVal vstrItemKigyoL_NM, ByVal vstrItemKigyoR_Disp, ByVal vstrItemTenpoNM)
'************************************************************************
'*  関数名      : Function afInsertWork_MochikomiList_WithHibetsuSeisanKeikaku()
'*  機能概要    : 生産計画入力の持込み数>0となっているメニューおよび持込み食材をワークに登録
'*  引数        : ByVal vstrJoinSql         : 帳票表示設定情報取得用の結合SQL
'*              : ByVal vstrItemKigyoL_CD   : 表示項目名_企業LCD
'*              : ByVal vstrItemKigyoL_NM   : 表示項目名_企業L名称
'*              : ByVal vstrItemKigyoR_Disp : 表示項目名_企業R
'*              : ByVal vstrItemTenpoNM     : 表示項目名_店舗名称
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.1.27  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'*              : Rev 18.3.26  【保守対応】タイムアウト時間延長対応 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xRangeDate
    Dim xObjArgument
    
    afInsertWork_MochikomiList_WithHibetsuSeisanKeikaku = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [SVC_生産計画発注ﾘｽﾄ] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[企業CDL]"
    xSql = xSql & ",[企業名称L]"
    xSql = xSql & ",[企業名称R]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[店舗名称]"
    xSql = xSql & ",[対象期間]"
    xSql = xSql & ",[仕入先CD]"
    xSql = xSql & ",[配送部門CD]"
    xSql = xSql & ",[仕入先名称]"
    xSql = xSql & ",[ﾒﾆｭｰCD]"
    xSql = xSql & ",[企業食材CD]"
    xSql = xSql & ",[企業食材名称]"
    xSql = xSql & ",[業者食材CD]"
    xSql = xSql & ",[入数]"
    xSql = xSql & ",[食材調理利用量]"
    xSql = xSql & ",[開始日]"
    xSql = xSql & ",[終了日]"
    xSql = xSql & ",[ﾕｰｻﾞID]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " ? AS [SESSIONID]"
    xSql = xSql & ",? AS [作成日時]"
    xSql = xSql & ",? AS [サーバー名]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & ",TMP.[企業CD]"
    xSql = xSql & "," & vstrItemKigyoL_CD & " AS [企業CDL]"
    xSql = xSql & "," & vstrItemKigyoL_NM & " AS [企業名称L]"
    xSql = xSql & "," & vstrItemKigyoR_Disp & " AS [企業名称R]"
    xSql = xSql & ",TMP.[店舗CD]"
    xSql = xSql & "," & vstrItemTenpoNM & " AS [店舗名称]"
    xSql = xSql & ",? AS [対象期間]"
    xRangeDate = ""
    xRangeDate = xRangeDate & apdateRangeDateFrom & "(" & WeekDayName(Weekday(apdateRangeDateFrom), True) & ") ～ "
    xRangeDate = xRangeDate & apdateRangeDateTo & "(" & WeekDayName(Weekday(apdateRangeDateTo), True) & ")"
    Call xParameterList.AddVarchar(xRangeDate, 50)     '対象期間, varchar(50)
    xSql = xSql & ",TMP.仕入先CD"
    xSql = xSql & ",TMP.配送部門CD"
    xSql = xSql & ",TMP.仕入先名称"
    xSql = xSql & ",TMP.ﾒﾆｭｰCD"
    xSql = xSql & ",TMP.企業食材CD"
    xSql = xSql & ",LEFT(TMP.企業食材名称, 40)"
    xSql = xSql & ",TMP.業者食材CD"
    xSql = xSql & ",TMP.入数"
    xSql = xSql & ",TMP.食材調理利用量"
    xSql = xSql & ",TMP.開始日"
    xSql = xSql & ",TMP.終了日"
    xSql = xSql & ",? AS [ﾕｰｻﾞID]"
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)     'ﾕｰｻﾞID, varchar(8)
    xSql = xSql & " FROM "
    xSql = xSql & "(SELECT"
    xSql = xSql & " 生産計画食材.[企業CD]"
    xSql = xSql & ",生産計画食材.[店舗CD]"
    xSql = xSql & ",生産計画食材.[ﾒﾆｭｰCD]"
    xSql = xSql & ",生産計画食材.[持込み食材CD] AS 企業食材CD"
    xSql = xSql & ",店舗使用食材.企業食材名称"
    xSql = xSql & ",店舗使用食材.業者食材CD"
    xSql = xSql & ",店舗使用食材.仕入先CD"
    xSql = xSql & ",CASE WHEN 店舗使用食材.配送部門CD = 生産計画食材.[店舗CD]"
    xSql = xSql & " THEN 0"
    xSql = xSql & " ELSE 店舗使用食材.配送部門CD"
    xSql = xSql & " END AS 配送部門CD"
    xSql = xSql & ",CASE WHEN 店舗使用食材.配送部門CD = 生産計画食材.[店舗CD] OR 店舗使用食材.配送部門CD = 0"
    xSql = xSql & " THEN [M_企業仕入先].[仕入先略称]"
    xSql = xSql & " ELSE 店舗使用食材.配送部門名称"
    xSql = xSql & " END AS 仕入先名称"
    xSql = xSql & ",CASE WHEN 店舗使用食材.配送部門CD = 生産計画食材.[店舗CD] OR 店舗使用食材.配送部門CD = 0"
    xSql = xSql & " THEN 店舗使用食材.発注入数"
    xSql = xSql & " ELSE 店舗使用食材.本部入数"
    xSql = xSql & " END AS 入数"
    xSql = xSql & ",CASE WHEN 店舗使用食材.開始日 < 店舗使用食材.取扱開始日"
    xSql = xSql & " THEN 店舗使用食材.取扱開始日"
    xSql = xSql & " ELSE 店舗使用食材.開始日"
    xSql = xSql & " END AS 開始日"
    xSql = xSql & ",CASE WHEN 店舗使用食材.終了日 > 店舗使用食材.取扱終了日"
    xSql = xSql & " THEN 店舗使用食材.取扱終了日"
    xSql = xSql & " ELSE 店舗使用食材.終了日"
    xSql = xSql & " END AS 終了日"
    xSql = xSql & ",1 AS 食材調理利用量"
    xSql = xSql & " FROM "
    xSql = xSql & "(SELECT DISTINCT"
    xSql = xSql & " [C_日別生産計画F].[企業CD]"
    xSql = xSql & ",[C_日別生産計画F].[店舗CD]"
    xSql = xSql & ",[C_日別生産計画F].[ﾒﾆｭｰCD]"
    xSql = xSql & ",[C_日別生産計画F].[持込み食材CD]"
    xSql = xSql & " FROM [C_日別生産計画F] WITH(NOLOCK)"
    xSql = xSql & " WHERE [C_日別生産計画F].[企業CD] = ?"
    xSql = xSql & " AND [C_日別生産計画F].[店舗CD] = ?"
    xSql = xSql & " AND [C_日別生産計画F].[年月日] BETWEEN ? AND ?"
    xSql = xSql & " AND [C_日別生産計画F].[持込み数] > 0"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)          '店舗CD, numeric(4, 0)
    Call xParameterList.AddVarchar(apdateRangeDateFrom, 10)     '開始日, varchar(10)
    Call xParameterList.AddVarchar(apdateRangeDateTo, 10)       '終了日, varchar(10)
    xSql = xSql & ") AS 生産計画食材"
    Set xObjArgument = New Argument_TenpoShiyoShokuzai
    xObjArgument.Select_KigyoItem = True
    xObjArgument.Select_ShiiresakiItem = True
    xSql = xSql & " INNER JOIN "
    xSql = xSql & "("
    xSql = xSql & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument)
    xSql = xSql & ") AS 店舗使用食材"
    xSql = xSql & " ON 店舗使用食材.企業CD = 生産計画食材.[企業CD]"
    xSql = xSql & " AND 店舗使用食材.店舗CD = 生産計画食材.[店舗CD]"
    xSql = xSql & " AND 店舗使用食材.企業食材CD = 生産計画食材.[持込み食材CD]"
    xSql = xSql & " AND 店舗使用食材.開始日 <= ?"
    xSql = xSql & " AND 店舗使用食材.終了日 > ?"
    Call xParameterList.AddVarchar(apdateRangeDateTo, 10)       '開始日, varchar(10)
    Call xParameterList.AddVarchar(apdateRangeDateFrom, 10)     '終了日, varchar(10)
    Set xObjArgument = Nothing
    xSql = xSql & " LEFT JOIN [M_企業仕入先] WITH(NOLOCK)"
    xSql = xSql & " ON [M_企業仕入先].[企業CD] = 店舗使用食材.企業CD"
    xSql = xSql & " AND [M_企業仕入先].[仕入先CD] = 店舗使用食材.仕入先CD"
    xSql = xSql & ") AS TMP"
    xSql = xSql & vstrJoinSql
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_MochikomiList_WithHibetsuSeisanKeikaku(preview_ajax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWork_MochikomiList_WithHibetsuSeisanKeikaku = True
    Case Else
        'SQL_NG
        afInsertWork_MochikomiList_WithHibetsuSeisanKeikaku = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afInsertWork_MochikomiList_WithoutHibetsuSeisanKeikaku(ByVal vstrJoinSql, ByVal vstrItemKigyoL_CD, ByVal vstrItemKigyoL_NM, ByVal vstrItemKigyoR_Disp, ByVal vstrItemTenpoNM)
'************************************************************************
'*  関数名      : Function afInsertWork_MochikomiList_WithoutHibetsuSeisanKeikaku()
'*  機能概要    : 管理対象=持込み のメニュー かつ未登録のメニューおよび持込み食材をワークに登録
'*  引数        : ByVal vstrJoinSql         : 帳票表示設定情報取得用の結合SQL
'*              : ByVal vstrItemKigyoL_CD   : 表示項目名_企業LCD
'*              : ByVal vstrItemKigyoL_NM   : 表示項目名_企業L名称
'*              : ByVal vstrItemKigyoR_Disp : 表示項目名_企業R
'*              : ByVal vstrItemTenpoNM     : 表示項目名_店舗名称
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.1.27  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'*              : Rev 18.3.26  【保守対応】タイムアウト時間延長対応 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xRangeDate
    Dim xObjArgument
    
    afInsertWork_MochikomiList_WithoutHibetsuSeisanKeikaku = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [SVC_生産計画発注ﾘｽﾄ] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[企業CDL]"
    xSql = xSql & ",[企業名称L]"
    xSql = xSql & ",[企業名称R]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[店舗名称]"
    xSql = xSql & ",[対象期間]"
    xSql = xSql & ",[仕入先CD]"
    xSql = xSql & ",[配送部門CD]"
    xSql = xSql & ",[仕入先名称]"
    xSql = xSql & ",[ﾒﾆｭｰCD]"
    xSql = xSql & ",[企業食材CD]"
    xSql = xSql & ",[企業食材名称]"
    xSql = xSql & ",[業者食材CD]"
    xSql = xSql & ",[入数]"
    xSql = xSql & ",[食材調理利用量]"
    xSql = xSql & ",[開始日]"
    xSql = xSql & ",[終了日]"
    xSql = xSql & ",[ﾕｰｻﾞID]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " ? AS [SESSIONID]"
    xSql = xSql & ",? AS [作成日時]"
    xSql = xSql & ",? AS [サーバー名]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & ",TMP.[企業CD]"
    xSql = xSql & "," & vstrItemKigyoL_CD & " AS [企業CDL]"
    xSql = xSql & "," & vstrItemKigyoL_NM & " AS [企業名称L]"
    xSql = xSql & "," & vstrItemKigyoR_Disp & " AS [企業名称R]"
    xSql = xSql & ",TMP.[店舗CD]"
    xSql = xSql & "," & vstrItemTenpoNM & " AS [店舗名称]"
    xSql = xSql & ",? AS [対象期間]"
    xRangeDate = ""
    xRangeDate = xRangeDate & apdateRangeDateFrom & "(" & WeekDayName(Weekday(apdateRangeDateFrom), True) & ") ～ "
    xRangeDate = xRangeDate & apdateRangeDateTo & "(" & WeekDayName(Weekday(apdateRangeDateTo), True) & ")"
    Call xParameterList.AddVarchar(xRangeDate, 50)     '対象期間, varchar(50)
    xSql = xSql & ",TMP.仕入先CD"
    xSql = xSql & ",TMP.配送部門CD"
    xSql = xSql & ",TMP.仕入先名称"
    xSql = xSql & ",TMP.ﾒﾆｭｰCD"
    xSql = xSql & ",TMP.企業食材CD"
    xSql = xSql & ",LEFT(TMP.企業食材名称, 40)"
    xSql = xSql & ",TMP.業者食材CD"
    xSql = xSql & ",TMP.入数"
    xSql = xSql & ",TMP.食材調理利用量"
    xSql = xSql & ",TMP.開始日"
    xSql = xSql & ",TMP.終了日"
    xSql = xSql & ",? AS [ﾕｰｻﾞID]"
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)     'ﾕｰｻﾞID, varchar(8)
    xSql = xSql & " FROM "
    xSql = xSql & "(SELECT"
    xSql = xSql & " [M_生産管理対象ﾒﾆｭｰ].[企業CD]"
    xSql = xSql & ",[M_生産管理対象ﾒﾆｭｰ].[店舗CD]"
    xSql = xSql & ",[M_生産管理対象ﾒﾆｭｰ].[ﾒﾆｭｰCD]"
    xSql = xSql & ",[M_生産管理対象ﾒﾆｭｰ].[持込み食材CD] AS 企業食材CD"
    xSql = xSql & ",店舗使用食材.企業食材名称"
    xSql = xSql & ",店舗使用食材.業者食材CD"
    xSql = xSql & ",店舗使用食材.仕入先CD"
    xSql = xSql & ",CASE WHEN 店舗使用食材.配送部門CD = [M_生産管理対象ﾒﾆｭｰ].[店舗CD]"
    xSql = xSql & " THEN 0"
    xSql = xSql & " ELSE 店舗使用食材.配送部門CD"
    xSql = xSql & " END AS 配送部門CD"
    xSql = xSql & ",CASE WHEN 店舗使用食材.配送部門CD = [M_生産管理対象ﾒﾆｭｰ].[店舗CD] OR 店舗使用食材.配送部門CD = 0"
    xSql = xSql & " THEN [M_企業仕入先].[仕入先略称]"
    xSql = xSql & " ELSE 店舗使用食材.配送部門名称"
    xSql = xSql & " END AS 仕入先名称"
    xSql = xSql & ",CASE WHEN 店舗使用食材.配送部門CD = [M_生産管理対象ﾒﾆｭｰ].[店舗CD] OR 店舗使用食材.配送部門CD = 0"
    xSql = xSql & " THEN 店舗使用食材.発注入数"
    xSql = xSql & " ELSE 店舗使用食材.本部入数"
    xSql = xSql & " END AS 入数"
    xSql = xSql & ",CASE WHEN 店舗使用食材.開始日 < 店舗使用食材.取扱開始日"
    xSql = xSql & " THEN 店舗使用食材.取扱開始日"
    xSql = xSql & " ELSE 店舗使用食材.開始日"
    xSql = xSql & " END AS 開始日"
    xSql = xSql & ",CASE WHEN 店舗使用食材.終了日 > 店舗使用食材.取扱終了日"
    xSql = xSql & " THEN 店舗使用食材.取扱終了日"
    xSql = xSql & " ELSE 店舗使用食材.終了日"
    xSql = xSql & " END AS 終了日"
    xSql = xSql & ",1 AS 食材調理利用量"
    xSql = xSql & " FROM [M_生産管理対象ﾒﾆｭｰ] WITH(NOLOCK)"
    Set xObjArgument = New Argument_TenpoShiyoShokuzai
    xObjArgument.Select_KigyoItem = True
    xObjArgument.Select_ShiiresakiItem = True
    xSql = xSql & " INNER JOIN "
    xSql = xSql & "("
    xSql = xSql & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument)
    xSql = xSql & ") AS 店舗使用食材"
    xSql = xSql & " ON 店舗使用食材.企業CD = [M_生産管理対象ﾒﾆｭｰ].[企業CD]"
    xSql = xSql & " AND 店舗使用食材.店舗CD = [M_生産管理対象ﾒﾆｭｰ].[店舗CD]"
    xSql = xSql & " AND 店舗使用食材.企業食材CD = [M_生産管理対象ﾒﾆｭｰ].[持込み食材CD]"
    xSql = xSql & " AND 店舗使用食材.開始日 <= ?"
    xSql = xSql & " AND 店舗使用食材.終了日 > ?"
    Call xParameterList.AddVarchar(apdateRangeDateTo, 10)       '開始日, varchar(10)
    Call xParameterList.AddVarchar(apdateRangeDateFrom, 10)     '終了日, varchar(10)
    Set xObjArgument = Nothing
    xSql = xSql & " LEFT JOIN [M_企業仕入先] WITH(NOLOCK)"
    xSql = xSql & " ON [M_企業仕入先].[企業CD] = 店舗使用食材.企業CD"
    xSql = xSql & " AND [M_企業仕入先].[仕入先CD] = 店舗使用食材.仕入先CD"
    xSql = xSql & " WHERE [M_生産管理対象ﾒﾆｭｰ].[企業CD] = ?"
    xSql = xSql & " AND [M_生産管理対象ﾒﾆｭｰ].[店舗CD] = ?"
    xSql = xSql & " AND [M_生産管理対象ﾒﾆｭｰ].[管理区分] IN (1,3)"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)          '店舗CD, numeric(4, 0)
    xSql = xSql & " AND NOT EXISTS "
    xSql = xSql & "(SELECT * FROM [SVC_生産計画発注ﾘｽﾄ] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SVC_生産計画発注ﾘｽﾄ].[SESSIONID] = ?"
    xSql = xSql & " AND [SVC_生産計画発注ﾘｽﾄ].[作成日時] = ?"
    xSql = xSql & " AND [SVC_生産計画発注ﾘｽﾄ].[サーバー名] = ?"
    xSql = xSql & " AND [SVC_生産計画発注ﾘｽﾄ].[ﾒﾆｭｰCD] = [M_生産管理対象ﾒﾆｭｰ].[ﾒﾆｭｰCD]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & ")"
    xSql = xSql & ") AS TMP"
    xSql = xSql & vstrJoinSql
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_MochikomiList_WithoutHibetsuSeisanKeikaku(preview_ajax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWork_MochikomiList_WithoutHibetsuSeisanKeikaku = True
    Case Else
        'SQL_NG
        afInsertWork_MochikomiList_WithoutHibetsuSeisanKeikaku = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function afUpdateWork_DailyValue()
'************************************************************************
'*  関数名      : Function afUpdateWork_DailyValue()
'*  機能概要    : 発注数等の情報をワークに更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.1.27  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'*              : Rev 16.6.30  No.15_021 メニュー開始日情報が納品日ベースとなっていたバグ修正 by 土井
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xNouhinbiList(7)
    Dim xWeekNameList(7)
    Dim xDateList(7)
    Dim xNouhinbi
    Dim xTemp
    Dim xIdx
    
    afUpdateWork_DailyValue = False
    
    xTemp = apdateRangeDateFrom
    For xIdx = 1 To 7
        xDateList(xIdx)     = cfIIf(xTemp <= apdateRangeDateTo, xTemp, "")
        Select Case apstrPdfType
        Case P_CON_PDF_TYPE_KIJI_LIST, P_CON_PDF_TYPE_SHOKUZAI_LIST
            xNouhinbi = cfFormatDateYMD(DateAdd("d", -1, xTemp))
        Case P_CON_PDF_TYPE_MOCHIKOMI_LIST
            xNouhinbi = xTemp
        End Select
        xNouhinbiList(xIdx) = cfIIf(xTemp <= apdateRangeDateTo, Right(xNouhinbi, 5), "")
        xWeekNameList(xIdx) = cfIIf(xTemp <= apdateRangeDateTo, "（" & WeekdayName(Weekday(xNouhinbi), True) & "）", "")
        xTemp = cfFormatDateYMD(DateAdd("d", 1, xTemp))
    Next
    
    Set xParameterList = New ParameterList
    'SQL文(日付関連項目の更新)
    xSql = ""
    xSql = xSql & "UPDATE [SVC_生産計画発注ﾘｽﾄ] SET"
    xSql = xSql & " [納品日1] = ?"
    xSql = xSql & ",[納品日2] = ?"
    xSql = xSql & ",[納品日3] = ?"
    xSql = xSql & ",[納品日4] = ?"
    xSql = xSql & ",[納品日5] = ?"
    xSql = xSql & ",[納品日6] = ?"
    xSql = xSql & ",[納品日7] = ?"
    For xIdx = 1 To 7
        Call xParameterList.AddVarchar(xNouhinbiList(xIdx), 5)  '納品日n, varchar(5)
    Next
    xSql = xSql & ",[納品曜日1] = ?"
    xSql = xSql & ",[納品曜日2] = ?"
    xSql = xSql & ",[納品曜日3] = ?"
    xSql = xSql & ",[納品曜日4] = ?"
    xSql = xSql & ",[納品曜日5] = ?"
    xSql = xSql & ",[納品曜日6] = ?"
    xSql = xSql & ",[納品曜日7] = ?"
    For xIdx = 1 To 7
        Call xParameterList.AddVarchar(xWeekNameList(xIdx), 6)  '納品曜日n, varchar(6)
    Next
    xSql = xSql & ",[生産計画日1] = ?"
    xSql = xSql & ",[生産計画日2] = ?"
    xSql = xSql & ",[生産計画日3] = ?"
    xSql = xSql & ",[生産計画日4] = ?"
    xSql = xSql & ",[生産計画日5] = ?"
    xSql = xSql & ",[生産計画日6] = ?"
    xSql = xSql & ",[生産計画日7] = ?"
    For xIdx = 1 To 7
        Call xParameterList.AddVarchar(xDateList(xIdx), 10)     '生産計画日n, varchar(10)
    Next
    xSql = xSql & " WHERE [SVC_生産計画発注ﾘｽﾄ].[SESSIONID] = ?"
    xSql = xSql & " AND [SVC_生産計画発注ﾘｽﾄ].[作成日時] = ?"
    xSql = xSql & " AND [SVC_生産計画発注ﾘｽﾄ].[サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_DailyValue(preview_ajax.asp)")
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
    
    For xIdx = 1 To 7
        If xDateList(xIdx) = "" Then
            Exit For
        End If
        Select Case apstrPdfType
        Case P_CON_PDF_TYPE_KIJI_LIST, P_CON_PDF_TYPE_SHOKUZAI_LIST
            xNouhinbi = cfFormatDateYMD(DateAdd("d", -1, xDateList(xIdx)))
        Case P_CON_PDF_TYPE_MOCHIKOMI_LIST
            xNouhinbi = xDateList(xIdx)
        End Select
        xParameterList.Clear()
        'SQL文(店内生産数・発注数の更新)
        xSql = ""
        xSql = xSql & "UPDATE [SVC_生産計画発注ﾘｽﾄ] SET"
        Select Case apstrPdfType
        Case P_CON_PDF_TYPE_KIJI_LIST, P_CON_PDF_TYPE_SHOKUZAI_LIST
            xSql = xSql & " [店内生産数" & xIdx & "] = NULLIF([C_日別生産計画F].[店内生産数], 0)"
            xSql = xSql & ",[発注数" & xIdx & "] = NULLIF([dbo].[fn_CalculateHasuuDecimal]([C_日別生産計画F].[店内生産数] * [SVC_生産計画発注ﾘｽﾄ].[食材調理利用量] / NULLIF([SVC_生産計画発注ﾘｽﾄ].[入数], 0), 2, 2), 0)"
        Case P_CON_PDF_TYPE_MOCHIKOMI_LIST
            xSql = xSql & " [店内生産数" & xIdx & "] = NULLIF([C_日別生産計画F].[持込み数], 0)"
            xSql = xSql & ",[発注数" & xIdx & "] = NULLIF([dbo].[fn_CalculateHasuuDecimal]([C_日別生産計画F].[持込み数] / NULLIF([SVC_生産計画発注ﾘｽﾄ].[入数], 0), 1, 2), 0)"
        End Select
        xSql = xSql & " FROM [C_日別生産計画F]"
        xSql = xSql & " WHERE [C_日別生産計画F].[企業CD] = [SVC_生産計画発注ﾘｽﾄ].[企業CD]"
        xSql = xSql & " AND [C_日別生産計画F].[店舗CD] = [SVC_生産計画発注ﾘｽﾄ].[店舗CD]"
        xSql = xSql & " AND [C_日別生産計画F].[年月日] = ?"
        xSql = xSql & " AND [C_日別生産計画F].[ﾒﾆｭｰCD] = [SVC_生産計画発注ﾘｽﾄ].[ﾒﾆｭｰCD]"
        If apstrPdfType = P_CON_PDF_TYPE_MOCHIKOMI_LIST Then
            xSql = xSql & " AND [C_日別生産計画F].[持込み食材CD] = [SVC_生産計画発注ﾘｽﾄ].[企業食材CD]"
        End If
        Call xParameterList.AddVarchar(xDateList(xIdx), 10)         '年月日, varchar(10)
        xSql = xSql & " AND [SVC_生産計画発注ﾘｽﾄ].[SESSIONID] = ?"
        xSql = xSql & " AND [SVC_生産計画発注ﾘｽﾄ].[作成日時] = ?"
        xSql = xSql & " AND [SVC_生産計画発注ﾘｽﾄ].[サーバー名] = ?"
        xSql = xSql & " AND [SVC_生産計画発注ﾘｽﾄ].[企業CD] = ?"
        xSql = xSql & " AND [SVC_生産計画発注ﾘｽﾄ].[店舗CD] = ?"
        xSql = xSql & " AND [SVC_生産計画発注ﾘｽﾄ].[開始日] <= ?"
        xSql = xSql & " AND [SVC_生産計画発注ﾘｽﾄ].[終了日] > ?"
        Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
        Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD, numeric(8, 0)
        Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)          '店舗CD, numeric(4, 0)
        Call xParameterList.AddVarchar(xDateList(xIdx), 10)               '開始日, varchar(10)
        Call xParameterList.AddVarchar(xDateList(xIdx), 10)               '終了日, varchar(10)
        
        'UPDATE実行
        Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_DailyValue(preview_ajax.asp)")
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
    Next
    Set xParameterList = Nothing
    
    afUpdateWork_DailyValue = True
    
End Function


Sub asCreateJSON_Preview()
'************************************************************************
'*  関数名      : Sub asCreateJSON_Preview()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.27  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
    Dim xMessage
    Select Case aplngResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        'メッセージなし
        xMessage = ""
    Case G_CON_RESULT_CODE_NO_DATA
        xMessage = "対象期間内で生産計画入力データはありませんでした。"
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
 "lngResultCode"    : <% cwStr(aplngResultCode) %>
,"strResultMessage" : "<% Response.Write xMessage %>"
,"strPdfType"       : "<% cwStr(apstrPdfType) %>"
,"strPdfName"       : "<% cwStr(apstrPdfName) %>"
}
<%
End Sub
%>
