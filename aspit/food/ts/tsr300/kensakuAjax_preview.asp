<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspとsvfAccessor.aspとformat.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tsr300/include_ajax.asp"-->
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"--> <% 'SVF帳票操作クラスファイル %>
<!--#INCLUDE FILE="../../../food/common/format.asp"-->      <% 'svfAccessor.asp内で必須 %>
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_preview.asp
'*  機能概要    : 帳票出力処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 17.1.30 新規作成 by力久
'************************************************************************
    Dim apSelectTenpoDisiplayNumber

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
    agstrLogName                    = apRequestDataMap.GetStr("strLogName")
    apstrPdfType                    = apRequestDataMap.GetStr("strPdfType")
    apblnDisplayBeforeHacchuJime    = apRequestDataMap.GetBool("blnDisplayBeforeHacchuJime")
    If Not apstrWkComType = CON_SIIRE Then
        apSelectKigyoCode               = aplngLogonKigyoCd
        apSelectTenpoDisiplayNumber     = apRequestDataMap.GetLng("lngTenpo", 0)
        apSelectBumonCode               = apRequestDataMap.GetLng("idBumonSelector", 0)
        apSelectBumonName               = apRequestDataMap.GetStr("idBumonSelectorName")
        apSelectShiiresakiCode          = apRequestDataMap.GetLng("idShiiresakiSelector", 0)
    Else
        apSelectKigyoCode               = apRequestDataMap.GetStr("idKigyoSelector")
        apSelectTenpoCode               = apRequestDataMap.GetStr("strTenpoCd")
        apSelectBumonCode               = 0
        apSelectBumonName               = ""
        apSelectShiiresakiCode          = aplngLogonShiiresakiCd
    End If
    apSelectNouhinDay               = apRequestDataMap.GetStr("NouhinDay")
    apstrPdfName        = ""
    apstrWorkCreateDate = cfSetDatetime()
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    Call csCollectOperationLog("帳票出力")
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
'*  更新履歴    : Rev 17.1.30 新規作成 by力久
'************************************************************************
    Dim xSql
    Dim xDBResult
    Dim xWhichRpt
    Dim xobjSvfAccessor
    
    '企業CD、店舗CD取得
    If apstrWkComType = CON_SIIRE Then
        If apSelectTenpoCode <> 0 Then
            apSelectKigyoCode = CLng(Left(apSelectTenpoCode, 8))
            apSelectTenpoCode = CLng(Right(apSelectTenpoCode, 4))
        End If
    Else
        If Not apblnIsTenpo Then
            If apSelectTenpoDisiplayNumber <> 0 Then
                If Not(afGetTenpoCd(apSelectKigyoCode, apSelectTenpoDisiplayNumber, apSelectTenpoCode)) Then
                    Exit Sub
                End If
            Else
                apSelectTenpoCode = 0
            End If
        Else
            apSelectTenpoCode = aplngLogonTenpoCd
        End If
    End If

    '--------------------------------------------------------
    ' ワーク作成
    '--------------------------------------------------------
    If Not(afCreateWork_ForPDF()) Then
        Exit Sub
    End If

    '行番号更新
    If Not(afUpdateWork_RowNumber()) Then
        Exit Sub
    End If

    xSql = afGetSQL_ForPDF()
    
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
    xobjSvfAccessor.AddItemAssign "発注締前データフラグ" , apblnDisplayBeforeHacchuJime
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


Function afCreateWork_ForPDF()
'************************************************************************
'*  関数名      : Function afCreateWork_ForPDF()
'*  機能概要    : 帳票出力用のワーク作成
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 17.1.30 新規作成 by力久
'************************************************************************
    Dim xstrJoinSql         '帳票表示設定情報取得用の結合SQL
    Dim xstrItemKigyoL_CD   '表示項目名_企業LCD
    Dim xstrItemKigyoL_NM   '表示項目名_企業L名称
    Dim xstrItemKigyoR_Disp '表示項目名_企業R
    Dim xstrItemTenpoNM     '表示項目名_店舗名称
    
    afCreateWork_ForPDF = False
    
    ' 帳票表示設定の取得
    If Not cfGetRptDispConf(aplngLogonKigyoCd, aplngLogonTenpoCd, apstrWkComType, "TMP", "企業CD", "店舗CD", _
                            xstrJoinSql, xstrItemKigyoL_CD, xstrItemKigyoL_NM, xstrItemKigyoR_Disp, xstrItemTenpoNM, False) Then
        aplngResultCode = G_CON_RESULT_CODE_NG
        Exit Function
    End If

    If Not(afCreateWork_SVS_KenshuKiroku(xstrJoinSql)) Then
        Exit Function
    End If
    
    afCreateWork_ForPDF = True
    
End Function


Function afCreateWork_SVS_KenshuKiroku(ByVal vstrJoinSql)
'************************************************************************
'*  関数名      : Function afCreateWork_SVS_KenshuKiroku()
'*  機能概要    : [SVS_検収記録表]作成
'*  引数        : vstrJoinSql : 帳票表示設定情報取得用の結合SQL
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 17.1.30 新規作成 by力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx
    Dim xObjSelectItem
    
    afCreateWork_SVS_KenshuKiroku = False
    
    Set xParameterList = New ParameterList
    
    xSql = xSql & "DELETE FROM SVS_検収記録表 "
    xSql = xSql & "WHERE "
    xSql = xSql & "SESSIONID = ? "
    xSql = xSql & "AND 作成日時 = ? "
    xSql = xSql & "AND サーバー名 = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)

    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afCreateWork_SVS_KenshuKiroku(kensakuAjax_preview.asp)")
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

    Set xObjSelectItem = New Argument_TenpoShiyoShokuzai
    xObjSelectItem.Select_KigyoItem = True	
    xObjSelectItem.Select_ShiiresakiItem = True	
    xObjSelectItem.Condition_KigyoCd = aplngLogonKigyoCd
       
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO SVS_検収記録表 "
    xSql = xSql & "(SESSIONID "
    xSql = xSql & ",作成日時 "
    xSql = xSql & ",サーバー名 "
    xSql = xSql & ",企業CD "
    xSql = xSql & ",企業名 "
    xSql = xSql & ",店舗CD "
    xSql = xSql & ",店舗名 "
    xSql = xSql & ",部門CD "
    xSql = xSql & ",部門名 "
    xSql = xSql & ",仕入先CD "
    xSql = xSql & ",仕入先名 "
    xSql = xSql & ",営業所CD "
    xSql = xSql & ",営業所名 "
    xSql = xSql & ",納品日 "
    xSql = xSql & ",企業食材CD "
    xSql = xSql & ",企業食材名 "
    xSql = xSql & ",規格 "
    xSql = xSql & ",数量 "
    xSql = xSql & ",単位 "
    xSql = xSql & ",摘要 "
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " ? AS [SESSIONID]"
    xSql = xSql & ",? AS [作成日時]"
    xSql = xSql & ",? AS [サーバー名]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & "  , TMP_発注仕入伝票.企業CD "
    xSql = xSql & "  , M_企業.企業略称 "
    xSql = xSql & "  , TMP_発注仕入伝票.店舗CD "
    xSql = xSql & "  , M_店舗.店舗名称 "
    xSql = xSql & "  , TMP_発注仕入伝票.部門CD "
    xSql = xSql & "  , M_部門.部門名称 "
    xSql = xSql & "  , TMP_発注仕入伝票.仕入先CD "
    xSql = xSql & "  , M_企業仕入先.仕入先略称 "
    xSql = xSql & "  , TMP_発注仕入伝票.営業所CD "
    xSql = xSql & "  , M_仕入先営業所.営業所名称 "
    xSql = xSql & "  , TMP_発注仕入伝票.納品日 "
    xSql = xSql & "  , TMP_発注仕入伝票.企業食材CD "
    xSql = xSql & "  , FNC_企業店舗食材.企業食材名称 "
    xSql = xSql & "  , FNC_企業店舗食材.規格 "
    xSql = xSql & "  , TMP_発注仕入伝票.数量 "
    xSql = xSql & "  , M_単位.単位名称 "
    xSql = xSql & ", Convert( varchar(" & P_CON_CONTROL_SENTENCE_TEKIYOU & "), Substring( Convert(text, CASE WHEN TMP_発注仕入伝票.摘要文言 = '' THEN '' ELSE LEFT(TMP_発注仕入伝票.摘要文言, LEN(TMP_発注仕入伝票.摘要文言) - 1) END ), 1, " & P_CON_CONTROL_SENTENCE_TEKIYOU & " )) " '[SVS_検収記録表].[摘要]の桁数にカット

    xSql = xSql & " FROM ( "
    
    xSql = xSql & " SELECT "
    xSql = xSql & "  TMP_集約.企業CD "
    xSql = xSql & "  , TMP_集約.店舗CD "
    xSql = xSql & "  , TMP_集約.部門CD "
    xSql = xSql & "  , TMP_集約.仕入先CD "
    xSql = xSql & "  , TMP_集約.営業所CD "
    xSql = xSql & "  , TMP_集約.納品日 "
    xSql = xSql & "  , TMP_集約.企業食材CD "
    xSql = xSql & "  , SUM(TMP_集約.数量) AS 数量 "

    '■■■■■■■■■■■摘要文言のカンマ結合■■■■■■■■■■■
    xSql = xSql & "  , ( "
    xSql = xSql & "SELECT "
    xSql = xSql & "  CASE "
    xSql = xSql & "  WHEN TMP_摘要文言.摘要文言 = '' "
    xSql = xSql & "  THEN '' "
    xSql = xSql & "  ELSE TMP_摘要文言.摘要文言 + ',' "
    xSql = xSql & "  END "
    xSql = xSql & "FROM "
    xSql = xSql & " ( "
    xSql = xSql & " SELECT "
    xSql = xSql & "   S_入出荷予定伝票HF.企業CD "
    xSql = xSql & "   , S_入出荷予定伝票HF.店舗CD "
    xSql = xSql & "   , S_入出荷予定伝票HF.部門CD "
    xSql = xSql & "   , S_入出荷予定伝票HF.仕入先CD "
    xSql = xSql & "   , S_入出荷予定伝票HF.仕入先営業所CD AS 営業所CD "
    xSql = xSql & "   , S_入出荷予定伝票HF.仕入日 AS 納品日 "
    xSql = xSql & "   , S_入出荷予定伝票MF.企業食材CD "
    xSql = xSql & "   , S_入出荷予定伝票MF.仕入数量 "
    xSql = xSql & "   , S_入出荷予定伝票MF.摘要文言 "
    xSql = xSql & " FROM S_入出荷予定伝票HF WITH (NOLOCK) "
    xSql = xSql & "   LEFT JOIN S_入出荷予定伝票MF WITH (NOLOCK) "
    xSql = xSql & "     ON S_入出荷予定伝票HF.企業CD = S_入出荷予定伝票MF.企業CD "
    xSql = xSql & "    AND S_入出荷予定伝票HF.企業伝票番号 = S_入出荷予定伝票MF.企業伝票番号 "
    xSql = xSql & "   LEFT JOIN M_部門 WITH(NOLOCK) "
    xSql = xSql & "     ON M_部門.企業CD =  S_入出荷予定伝票HF.企業CD "
    xSql = xSql & "    AND M_部門.店舗CD =  S_入出荷予定伝票HF.店舗CD "
    xSql = xSql & "    AND M_部門.部門CD =  S_入出荷予定伝票HF.部門CD "
    xSql = xSql & " WHERE "
    xSql = xSql & "  S_入出荷予定伝票HF.仕入日 = ? "
    Call xParameterList.AddVarchar(apSelectNouhinDay, 10)                        '仕入日…Varchar(10)
    If apSelectKigyoCode <> 0 Then
        xSql = xSql & "  AND S_入出荷予定伝票HF.企業CD = ? "
        Call xParameterList.AddNumeric(apSelectKigyoCode, 8, 0)                  '企業CD:Numeric(8, 0)
    End If
    If apSelectTenpoCode <> 0 Then
        xSql = xSql & "  AND S_入出荷予定伝票HF.店舗CD = ? "
        Call xParameterList.AddNumeric(apSelectTenpoCode, 4, 0)                  '店舗CD:Numeric(4, 0)
    ElseIf apSelectBumonCode <> 0 Then '店舗が選択なし かつ 部門が選択なし以外の場合 部門名称でも絞り込む
        xSql = xSql & "  AND M_部門.部門名称 = ? "
        Call xParameterList.AddVarchar(apSelectBumonName, 30)                    '部門名称:Varchar(30)
    End If
    If apSelectBumonCode <> 0 Then
        xSql = xSql & "  AND S_入出荷予定伝票HF.部門CD = ? "
        Call xParameterList.AddNumeric(apSelectBumonCode, 4, 0)                  '部門CD:Numeric(4, 0)
    End If
    If apSelectShiiresakiCode <> 0 Then
        xSql = xSql & "  AND S_入出荷予定伝票HF.仕入先CD = ? "
        Call xParameterList.AddNumeric(apSelectShiiresakiCode, 8, 0)             '仕入先CD:Numeric(8, 0)
    End If
    xSql = xSql & "  AND S_入出荷予定伝票HF.伝票区分 = 0 " '伝票区分が0(仕入)のもののみ取得
    xSql = xSql & "  AND S_入出荷予定伝票HF.検品ﾌﾗｸﾞ = 0 " '未検品のもののみ取得
    
    xSql = xSql & " UNION ALL "

    xSql = xSql & " SELECT "
    xSql = xSql & "   S_仕入伝票HF.企業CD "
    xSql = xSql & "   , S_仕入伝票HF.店舗CD "
    xSql = xSql & "   , S_仕入伝票HF.部門CD "
    xSql = xSql & "   , S_仕入伝票HF.仕入先CD "
    xSql = xSql & "   , S_仕入伝票HF.仕入先営業所CD AS 営業所CD "
    xSql = xSql & "   , S_仕入伝票HF.仕入日 AS 納品日 "
    xSql = xSql & "   , S_仕入伝票MF.企業食材CD "
    xSql = xSql & "   , S_仕入伝票MF.仕入数量 "
    xSql = xSql & "   , S_仕入伝票MF.摘要文言 "
    xSql = xSql & " FROM S_仕入伝票HF WITH (NOLOCK) "
    xSql = xSql & "   LEFT JOIN S_仕入伝票MF WITH (NOLOCK) "
    xSql = xSql & "     ON S_仕入伝票HF.企業CD = S_仕入伝票MF.企業CD "
    xSql = xSql & "    AND S_仕入伝票HF.企業伝票番号 = S_仕入伝票MF.企業伝票番号 "
    xSql = xSql & "   LEFT JOIN M_部門 WITH(NOLOCK) "
    xSql = xSql & "     ON M_部門.企業CD =  S_仕入伝票HF.企業CD "
    xSql = xSql & "    AND M_部門.店舗CD =  S_仕入伝票HF.店舗CD "
    xSql = xSql & "    AND M_部門.部門CD =  S_仕入伝票HF.部門CD "
    xSql = xSql & " WHERE "
    xSql = xSql & "  S_仕入伝票HF.仕入日 = ? "
    Call xParameterList.AddVarchar(apSelectNouhinDay, 10)                        '仕入日…Varchar(10)
    If apSelectKigyoCode <> 0 Then
        xSql = xSql & "  AND S_仕入伝票HF.企業CD = ? "
        Call xParameterList.AddNumeric(apSelectKigyoCode, 8, 0)                  '企業CD:Numeric(8, 0)
    End If
    If apSelectTenpoCode <> 0 Then
        xSql = xSql & "  AND S_仕入伝票HF.店舗CD = ? "
        Call xParameterList.AddNumeric(apSelectTenpoCode, 4, 0)                  '店舗CD:Numeric(4, 0)
    ElseIf apSelectBumonCode <> 0 Then '店舗が選択なし かつ 部門が選択なし以外の場合 部門名称でも絞り込む
        xSql = xSql & "  AND M_部門.部門名称 = ? "
        Call xParameterList.AddVarchar(apSelectBumonName, 30)                    '部門名称:Varchar(30)
    End If
    If apSelectBumonCode <> 0 Then
        xSql = xSql & "  AND S_仕入伝票HF.部門CD = ? "
        Call xParameterList.AddNumeric(apSelectBumonCode, 4, 0)                  '部門CD:Numeric(4, 0)
    End If
    If apSelectShiiresakiCode <> 0 Then
        xSql = xSql & "  AND S_仕入伝票HF.仕入先CD = ? "
        Call xParameterList.AddNumeric(apSelectShiiresakiCode, 8, 0)             '仕入先CD:Numeric(8, 0)
    End If
    xSql = xSql & "  AND S_仕入伝票HF.伝票区分 = 0 " '伝票区分が0(仕入)のもののみ取得
    
    If apblnDisplayBeforeHacchuJime Then '発注締前のデータも表示する・摘要文言
        xSql = xSql & " UNION ALL "

        xSql = xSql & "SELECT "
        xSql = xSql & " H_発注F.企業CD "
        xSql = xSql & " , H_発注F.店舗CD "
        xSql = xSql & " , H_発注F.部門CD "
        xSql = xSql & " , H_発注F.仕入先CD "
        xSql = xSql & " , H_発注F.営業所CD "
        xSql = xSql & " , H_発注F.納品日 "
        xSql = xSql & " , H_発注F.企業食材CD "
        xSql = xSql & " , H_発注F.発注数量 "
        xSql = xSql & " , H_発注F.摘要文言 "
        xSql = xSql & "FROM H_発注F WITH (NOLOCK) "
        xSql = xSql & "  LEFT JOIN M_部門 WITH(NOLOCK) "
        xSql = xSql & "    ON M_部門.企業CD =  H_発注F.企業CD "
        xSql = xSql & "   AND M_部門.店舗CD =  H_発注F.店舗CD "
        xSql = xSql & "   AND M_部門.部門CD =  H_発注F.部門CD "
        xSql = xSql & "WHERE "
        xSql = xSql & "  H_発注F.発注締フラグ       = 0 "
        xSql = xSql & "  AND H_発注F.発注数量      <> 0 "
        xSql = xSql & "  AND H_発注F.納品日 = ? "
        Call xParameterList.AddVarchar(apSelectNouhinDay, 10)                        '仕入日…Varchar(10)
        If apSelectKigyoCode <> 0 Then
            xSql = xSql & "  AND H_発注F.企業CD = ? "
            Call xParameterList.AddNumeric(apSelectKigyoCode, 8, 0)                  '企業CD:Numeric(8, 0)
        End If
        If apSelectTenpoCode <> 0 Then
            xSql = xSql & "  AND H_発注F.店舗CD = ? "
            Call xParameterList.AddNumeric(apSelectTenpoCode, 4, 0)                  '店舗CD:Numeric(4, 0)
        ElseIf apSelectBumonCode <> 0 Then '店舗が選択なし かつ 部門が選択なし以外の場合 部門名称でも絞り込む
            xSql = xSql & "  AND M_部門.部門名称 = ? "
            Call xParameterList.AddVarchar(apSelectBumonName, 30)                    '部門名称:Varchar(30)
        End If
        If apSelectBumonCode <> 0 Then
            xSql = xSql & "  AND H_発注F.部門CD = ? "
            Call xParameterList.AddNumeric(apSelectBumonCode, 4, 0)                  '部門CD:Numeric(4, 0)
        End If
        If apSelectShiiresakiCode <> 0 Then
            xSql = xSql & "  AND H_発注F.仕入先CD = ? "
            Call xParameterList.AddNumeric(apSelectShiiresakiCode, 8, 0)             '仕入先CD:Numeric(8, 0)
        End If
    End If
    xSql = xSql & " ) AS TMP_摘要文言 "
    xSql = xSql & " WHERE "
    xSql = xSql & " TMP_摘要文言.企業CD = TMP_集約.企業CD "
    xSql = xSql & " AND TMP_摘要文言.店舗CD = TMP_集約.店舗CD "
    xSql = xSql & " AND TMP_摘要文言.部門CD = TMP_集約.部門CD "
    xSql = xSql & " AND TMP_摘要文言.仕入先CD = TMP_集約.仕入先CD "
    xSql = xSql & " AND TMP_摘要文言.営業所CD = TMP_集約.営業所CD "
    xSql = xSql & " AND TMP_摘要文言.企業食材CD = TMP_集約.企業食材CD "
    xSql = xSql & " AND TMP_摘要文言.納品日 = TMP_集約.納品日 FOR XML PATH ('') "
    xSql = xSql & " , TYPE "
    xSql = xSql & " ) .value ('.', 'VARCHAR(MAX)') AS 摘要文言 "
    '■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■

    xSql = xSql & " FROM ( "
    xSql = xSql & " SELECT "
    xSql = xSql & "  TMP_入出荷予定伝票_摘要文言カンマ.企業CD "
    xSql = xSql & "  , TMP_入出荷予定伝票_摘要文言カンマ.店舗CD "
    xSql = xSql & "  , TMP_入出荷予定伝票_摘要文言カンマ.部門CD "
    xSql = xSql & "  , TMP_入出荷予定伝票_摘要文言カンマ.仕入先CD "
    xSql = xSql & "  , TMP_入出荷予定伝票_摘要文言カンマ.営業所CD "
    xSql = xSql & "  , TMP_入出荷予定伝票_摘要文言カンマ.納品日 "
    xSql = xSql & "  , TMP_入出荷予定伝票_摘要文言カンマ.企業食材CD "
    xSql = xSql & "  , TMP_入出荷予定伝票_摘要文言カンマ.仕入数量 AS 数量 "
    xSql = xSql & "  , TMP_入出荷予定伝票_摘要文言カンマ.摘要文言 "
    
    xSql = xSql & "    FROM ( "
    xSql = xSql & "    SELECT "
    xSql = xSql & "   S_入出荷予定伝票HF.企業CD "
    xSql = xSql & "   , S_入出荷予定伝票HF.店舗CD "
    xSql = xSql & "   , S_入出荷予定伝票HF.部門CD "
    xSql = xSql & "   , S_入出荷予定伝票HF.仕入先CD "
    xSql = xSql & "   , S_入出荷予定伝票HF.仕入先営業所CD AS 営業所CD "
    xSql = xSql & "   , S_入出荷予定伝票HF.仕入日 AS 納品日 "
    xSql = xSql & "   , S_入出荷予定伝票MF.企業食材CD "
    xSql = xSql & "   , S_入出荷予定伝票MF.仕入数量 "
    xSql = xSql & "   , S_入出荷予定伝票MF.摘要文言 "

    xSql = xSql & "    FROM S_入出荷予定伝票HF WITH (NOLOCK) "
    xSql = xSql & "      LEFT JOIN S_入出荷予定伝票MF WITH (NOLOCK) "
    xSql = xSql & "        ON S_入出荷予定伝票HF.企業CD = S_入出荷予定伝票MF.企業CD "
    xSql = xSql & "       AND S_入出荷予定伝票HF.企業伝票番号 = S_入出荷予定伝票MF.企業伝票番号 "
    xSql = xSql & "      LEFT JOIN M_部門 WITH(NOLOCK) "
    xSql = xSql & "        ON M_部門.企業CD =  S_入出荷予定伝票HF.企業CD "
    xSql = xSql & "       AND M_部門.店舗CD =  S_入出荷予定伝票HF.店舗CD "
    xSql = xSql & "       AND M_部門.部門CD =  S_入出荷予定伝票HF.部門CD "

    xSql = xSql & "WHERE "
    xSql = xSql & "  S_入出荷予定伝票HF.仕入日 = ? "
    Call xParameterList.AddVarchar(apSelectNouhinDay, 10)                        '仕入日…Varchar(10)
    If apSelectKigyoCode <> 0 Then
        xSql = xSql & "  AND S_入出荷予定伝票HF.企業CD = ? "
        Call xParameterList.AddNumeric(apSelectKigyoCode, 8, 0)                  '企業CD:Numeric(8, 0)
    End If
    If apSelectTenpoCode <> 0 Then
        xSql = xSql & "  AND S_入出荷予定伝票HF.店舗CD = ? "
        Call xParameterList.AddNumeric(apSelectTenpoCode, 4, 0)                  '店舗CD:Numeric(4, 0)
    ElseIf apSelectBumonCode <> 0 Then '店舗が選択なし かつ 部門が選択なし以外の場合 部門名称でも絞り込む
        xSql = xSql & "  AND M_部門.部門名称 = ? "
        Call xParameterList.AddVarchar(apSelectBumonName, 30)                    '部門名称:Varchar(30)
    End If
    If apSelectBumonCode <> 0 Then
        xSql = xSql & "  AND S_入出荷予定伝票HF.部門CD = ? "
        Call xParameterList.AddNumeric(apSelectBumonCode, 4, 0)                  '部門CD:Numeric(4, 0)
    End If
    If apSelectShiiresakiCode <> 0 Then
        xSql = xSql & "  AND S_入出荷予定伝票HF.仕入先CD = ? "
        Call xParameterList.AddNumeric(apSelectShiiresakiCode, 8, 0)             '仕入先CD:Numeric(8, 0)
    End If
    xSql = xSql & "  AND S_入出荷予定伝票HF.伝票区分 = 0 " '伝票区分が0(仕入)のもののみ取得
    xSql = xSql & "  AND S_入出荷予定伝票HF.検品ﾌﾗｸﾞ = 0 " '未検品のもののみ取得    
    
    xSql = xSql & " UNION ALL "

    xSql = xSql & " SELECT "
    xSql = xSql & "   S_仕入伝票HF.企業CD "
    xSql = xSql & "   , S_仕入伝票HF.店舗CD "
    xSql = xSql & "   , S_仕入伝票HF.部門CD "
    xSql = xSql & "   , S_仕入伝票HF.仕入先CD "
    xSql = xSql & "   , S_仕入伝票HF.仕入先営業所CD AS 営業所CD "
    xSql = xSql & "   , S_仕入伝票HF.仕入日 AS 納品日 "
    xSql = xSql & "   , S_仕入伝票MF.企業食材CD "
    xSql = xSql & "   , S_仕入伝票MF.仕入数量 "
    xSql = xSql & "   , S_仕入伝票MF.摘要文言 "
    xSql = xSql & " FROM S_仕入伝票HF WITH (NOLOCK) "
    xSql = xSql & "   LEFT JOIN S_仕入伝票MF WITH (NOLOCK) "
    xSql = xSql & "     ON S_仕入伝票HF.企業CD = S_仕入伝票MF.企業CD "
    xSql = xSql & "    AND S_仕入伝票HF.企業伝票番号 = S_仕入伝票MF.企業伝票番号 "
    xSql = xSql & "   LEFT JOIN M_部門 WITH(NOLOCK) "
    xSql = xSql & "     ON M_部門.企業CD =  S_仕入伝票HF.企業CD "
    xSql = xSql & "    AND M_部門.店舗CD =  S_仕入伝票HF.店舗CD "
    xSql = xSql & "    AND M_部門.部門CD =  S_仕入伝票HF.部門CD "
    xSql = xSql & " WHERE "
    xSql = xSql & "  S_仕入伝票HF.仕入日 = ? "
    Call xParameterList.AddVarchar(apSelectNouhinDay, 10)                        '仕入日…Varchar(10)
    If apSelectKigyoCode <> 0 Then
        xSql = xSql & "  AND S_仕入伝票HF.企業CD = ? "
        Call xParameterList.AddNumeric(apSelectKigyoCode, 8, 0)                  '企業CD:Numeric(8, 0)
    End If
    If apSelectTenpoCode <> 0 Then
        xSql = xSql & "  AND S_仕入伝票HF.店舗CD = ? "
        Call xParameterList.AddNumeric(apSelectTenpoCode, 4, 0)                  '店舗CD:Numeric(4, 0)
    ElseIf apSelectBumonCode <> 0 Then '店舗が選択なし かつ 部門が選択なし以外の場合 部門名称でも絞り込む
        xSql = xSql & "  AND M_部門.部門名称 = ? "
        Call xParameterList.AddVarchar(apSelectBumonName, 30)                    '部門名称:Varchar(30)
    End If
    If apSelectBumonCode <> 0 Then
        xSql = xSql & "  AND S_仕入伝票HF.部門CD = ? "
        Call xParameterList.AddNumeric(apSelectBumonCode, 4, 0)                  '部門CD:Numeric(4, 0)
    End If
    If apSelectShiiresakiCode <> 0 Then
        xSql = xSql & "  AND S_仕入伝票HF.仕入先CD = ? "
        Call xParameterList.AddNumeric(apSelectShiiresakiCode, 8, 0)             '仕入先CD:Numeric(8, 0)
    End If
    xSql = xSql & "  AND S_仕入伝票HF.伝票区分 = 0 " '伝票区分が0(仕入)のもののみ取得

    xSql = xSql & ") AS TMP_入出荷予定伝票_摘要文言カンマ "
    If apblnDisplayBeforeHacchuJime Then '発注締前のデータも表示する
        xSql = xSql & "UNION ALL "
        xSql = xSql & "SELECT "
        xSql = xSql & "  TMP_発注_摘要文言カンマ.企業CD "
        xSql = xSql & "  , TMP_発注_摘要文言カンマ.店舗CD "
        xSql = xSql & "  , TMP_発注_摘要文言カンマ.部門CD "
        xSql = xSql & "  , TMP_発注_摘要文言カンマ.仕入先CD "
        xSql = xSql & "  , TMP_発注_摘要文言カンマ.営業所CD "
        xSql = xSql & "  , TMP_発注_摘要文言カンマ.納品日 "
        xSql = xSql & "  , TMP_発注_摘要文言カンマ.企業食材CD "
        xSql = xSql & "  , TMP_発注_摘要文言カンマ.発注数量 * TMP_発注_摘要文言カンマ.発注入数 AS 数量 "
        xSql = xSql & "  , TMP_発注_摘要文言カンマ.摘要文言 "

        xSql = xSql & "    FROM (SELECT "
        xSql = xSql & "  H_発注F.企業CD "
        xSql = xSql & "  , H_発注F.店舗CD "
        xSql = xSql & "  , H_発注F.部門CD "
        xSql = xSql & "  , H_発注F.仕入先CD "
        xSql = xSql & "  , H_発注F.営業所CD "
        xSql = xSql & "  , H_発注F.納品日 "
        xSql = xSql & "  , H_発注F.企業食材CD "
        xSql = xSql & "  , H_発注F.発注数量 "
        xSql = xSql & "  , FNC_企業店舗食材.発注入数 "
        xSql = xSql & "  , H_発注F.摘要文言 "

        xSql = xSql & "FROM H_発注F WITH(NOLOCK) "
        xSql = xSql & "  LEFT JOIN M_部門 WITH(NOLOCK) "
        xSql = xSql & "         ON M_部門.企業CD =  H_発注F.企業CD "
        xSql = xSql & "        AND M_部門.店舗CD =  H_発注F.店舗CD "
        xSql = xSql & "        AND M_部門.部門CD =  H_発注F.部門CD "

        xSql = xSql & "  LEFT JOIN ( "
        xSql = xSql & cfGetSubQuery_TenpoShiyoShokuzai(xObjSelectItem)
        xSql = xSql & ") AS FNC_企業店舗食材"
        xSql = xSql & "         ON FNC_企業店舗食材.企業CD      =  H_発注F.企業CD "
        xSql = xSql & "        AND FNC_企業店舗食材.店舗CD     =  H_発注F.店舗CD "
        xSql = xSql & "        AND FNC_企業店舗食材.仕入先CD   =  H_発注F.仕入先CD "
        xSql = xSql & "        AND FNC_企業店舗食材.企業食材CD =  H_発注F.企業食材CD "
        xSql = xSql & "        AND FNC_企業店舗食材.開始日    <=  H_発注F.納品日 "
        xSql = xSql & "        AND FNC_企業店舗食材.終了日     >  H_発注F.納品日 "

        xSql = xSql & "WHERE "
        xSql = xSql & "  H_発注F.発注締フラグ       = 0 "
        xSql = xSql & "  AND H_発注F.発注数量      <> 0 "
        xSql = xSql & "  AND H_発注F.納品日 = ? "
        Call xParameterList.AddVarchar(apSelectNouhinDay, 10)                        '仕入日…Varchar(10)
        If apSelectKigyoCode <> 0 Then
            xSql = xSql & "  AND H_発注F.企業CD = ? "
            Call xParameterList.AddNumeric(apSelectKigyoCode, 8, 0)                  '企業CD:Numeric(8, 0)
        End If
        If apSelectTenpoCode <> 0 Then
            xSql = xSql & "  AND H_発注F.店舗CD = ? "
            Call xParameterList.AddNumeric(apSelectTenpoCode, 4, 0)                  '店舗CD:Numeric(4, 0)
        ElseIf apSelectBumonCode <> 0 Then '店舗が選択なし かつ 部門が選択なし以外の場合 部門名称でも絞り込む
            xSql = xSql & "  AND M_部門.部門名称 = ? "
            Call xParameterList.AddVarchar(apSelectBumonName, 30)                    '部門名称:Varchar(30)
        End If
        If apSelectBumonCode <> 0 Then
            xSql = xSql & "  AND H_発注F.部門CD = ? "
            Call xParameterList.AddNumeric(apSelectBumonCode, 4, 0)                  '部門CD:Numeric(4, 0)
        End If
        If apSelectShiiresakiCode <> 0 Then
            xSql = xSql & "  AND H_発注F.仕入先CD = ? "
            Call xParameterList.AddNumeric(apSelectShiiresakiCode, 8, 0)             '仕入先CD:Numeric(8, 0)
        End If
        xSql = xSql & ") AS TMP_発注_摘要文言カンマ "
    End If
    xSql = xSql & "  ) AS TMP_集約 "

    xSql = xSql & "GROUP BY "
    xSql = xSql & "  TMP_集約.企業CD "
    xSql = xSql & "  , TMP_集約.店舗CD "
    xSql = xSql & "  , TMP_集約.部門CD "
    xSql = xSql & "  , TMP_集約.仕入先CD "
    xSql = xSql & "  , TMP_集約.営業所CD "
    xSql = xSql & "  , TMP_集約.納品日 "
    xSql = xSql & "  , TMP_集約.企業食材CD "


    xSql = xSql & "  ) AS TMP_発注仕入伝票 "
    xSql = xSql & "  LEFT JOIN ( "
    xSql = xSql & cfGetSubQuery_TenpoShiyoShokuzai(xObjSelectItem)
    xSql = xSql & ") AS FNC_企業店舗食材"
    xSql = xSql & "         ON FNC_企業店舗食材.企業CD      =  TMP_発注仕入伝票.企業CD "
    xSql = xSql & "        AND FNC_企業店舗食材.店舗CD     =  TMP_発注仕入伝票.店舗CD "
    xSql = xSql & "        AND FNC_企業店舗食材.仕入先CD   =  TMP_発注仕入伝票.仕入先CD "
    xSql = xSql & "        AND FNC_企業店舗食材.企業食材CD =  TMP_発注仕入伝票.企業食材CD "
    xSql = xSql & "        AND FNC_企業店舗食材.開始日    <=  TMP_発注仕入伝票.納品日 "
    xSql = xSql & "        AND FNC_企業店舗食材.終了日     >  TMP_発注仕入伝票.納品日 "
    xSql = xSql & "  LEFT JOIN M_企業 WITH(NOLOCK) "
    xSql = xSql & "         ON M_企業.企業CD =  TMP_発注仕入伝票.企業CD"
    xSql = xSql & "  LEFT JOIN M_店舗 WITH(NOLOCK) "
    xSql = xSql & "         ON M_店舗.企業CD =  TMP_発注仕入伝票.企業CD"
    xSql = xSql & "        AND M_店舗.店舗CD =  TMP_発注仕入伝票.店舗CD"
    xSql = xSql & "  LEFT JOIN M_部門 WITH(NOLOCK) "
    xSql = xSql & "         ON M_部門.企業CD =  TMP_発注仕入伝票.企業CD"
    xSql = xSql & "        AND M_部門.店舗CD =  TMP_発注仕入伝票.店舗CD"
    xSql = xSql & "        AND M_部門.部門CD =  TMP_発注仕入伝票.部門CD"
    xSql = xSql & "  LEFT JOIN M_企業仕入先 WITH(NOLOCK) "
    xSql = xSql & "         ON M_企業仕入先.企業CD     =  TMP_発注仕入伝票.企業CD"
    xSql = xSql & "        AND M_企業仕入先.仕入先CD   =  TMP_発注仕入伝票.仕入先CD"
    xSql = xSql & "  LEFT JOIN M_仕入先営業所 WITH(NOLOCK) "
    xSql = xSql & "         ON M_仕入先営業所.仕入先CD     =  TMP_発注仕入伝票.仕入先CD"
    xSql = xSql & "        AND M_仕入先営業所.営業所CD     =  TMP_発注仕入伝票.営業所CD"
    xSql = xSql & "  LEFT JOIN M_単位 WITH(NOLOCK) "
    xSql = xSql & "         ON M_単位.単位CD     =  FNC_企業店舗食材.単価単位"

        
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afCreateWork_SVS_KenshuKiroku(kensakuAjax_preview.asp)")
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
    xParameterList.Clear()

    Set xParameterList = Nothing
    
    afCreateWork_SVS_KenshuKiroku = True
    
End Function


Function afUpdateWork_RowNumber()
'************************************************************************
'*  関数名      : Function afUpdateWork_RowNumber()
'*  機能概要    : 行番号更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xMeisaiResult
    Dim xIdx1

    afUpdateWork_RowNumber = False
    Set xParameterList = New ParameterList

    Const X_CON_SESSIONID					= 0
    Const X_CON_CREATE_DATE					= 1
    Const X_CON_SERVER_NAME					= 2
    Const X_CON_KIGYO_CODE					= 3
    Const X_CON_TENPO_CODE				    = 4
    Const X_CON_BUMON_CODE					= 5
    Const X_CON_SHIIRESAKI_CODE				= 6
    Const X_CON_EIGYOSHO_CODE				= 7
    Const X_CON_NOUHIN_DAY   				= 8

    afUpdateWork_RowNumber = False
    
    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & "   SESSIONID "                       '0
    xSql = xSql & "   ,作成日時 "                       '1
    xSql = xSql & "   ,サーバー名 "                     '2
    xSql = xSql & "   ,企業CD "                         '3
    xSql = xSql & "   ,店舗CD "                         '4
    xSql = xSql & "   ,部門CD "                         '5
    xSql = xSql & "   ,仕入先CD "                       '6
    xSql = xSql & "   ,営業所CD "                       '7
    xSql = xSql & "   ,納品日 "                         '8
    xSql = xSql & " FROM SVS_検収記録表 WITH(NOLOCK) "
    xSql = xSql & " WHERE "
    xSql = xSql & "   SESSIONID = ? "
    xSql = xSql & "   And 作成日時 = ? "
    xSql = xSql & "   And サーバー名 = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & " GROUP BY "
    xSql = xSql & "   SESSIONID "
    xSql = xSql & "   ,作成日時 "
    xSql = xSql & "   ,サーバー名 "
    xSql = xSql & "   ,企業CD "
    xSql = xSql & "   ,店舗CD "
    xSql = xSql & "   ,部門CD "
    xSql = xSql & "   ,仕入先CD "
    xSql = xSql & "   ,営業所CD "
    xSql = xSql & "   ,納品日 "

    Set xMeisaiResult = cfSelectArrayData(xSql, xParameterList, "afUpdateWork_Page(kensakuLoad_meisai.asp)")
    Select Case xMeisaiResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
    Case Else
        'SQL_NG & SQL_DATA_NONE
        If xMeisaiResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    
    xParameterList.Clear()

    If xMeisaiResult.RecordCnt > 0 Then
        For xIdx1 = 0 To xMeisaiResult.RecordCnt - 1
            xSql = ""
            xSql = xSql & " UPDATE SVS_検収記録表 "
            xSql = xSql & " SET "
            xSql = xSql & "   行番号 = TMP_検収記録表.TMP_行番号 "
            xSql = xSql & " FROM ( "
            xSql = xSql & "     SELECT "
            xSql = xSql & "       検収記録表_行番号.SESSIONID "
            xSql = xSql & "     ,検収記録表_行番号.作成日時 "
            xSql = xSql & "     ,検収記録表_行番号.サーバー名 "
            xSql = xSql & "     ,検収記録表_行番号.企業CD "
            xSql = xSql & "     ,検収記録表_行番号.店舗CD "
            xSql = xSql & "     ,検収記録表_行番号.部門CD "
            xSql = xSql & "     ,検収記録表_行番号.仕入先CD "
            xSql = xSql & "     ,検収記録表_行番号.営業所CD "
            xSql = xSql & "     ,検収記録表_行番号.納品日 "
            xSql = xSql & "     ,検収記録表_行番号.企業食材CD "
            xSql = xSql & "     ,TMP_行番号 "
            xSql = xSql & "     FROM ( "
            xSql = xSql & "         SELECT "
            xSql = xSql & "          SVS_検収記録表.SESSIONID "
            xSql = xSql & "          , SVS_検収記録表.作成日時 "
            xSql = xSql & "          , SVS_検収記録表.サーバー名 "
            xSql = xSql & "          , SVS_検収記録表.企業CD "
            xSql = xSql & "          , SVS_検収記録表.店舗CD "
            xSql = xSql & "          , SVS_検収記録表.部門CD "
            xSql = xSql & "          , SVS_検収記録表.仕入先CD "
            xSql = xSql & "          , SVS_検収記録表.営業所CD "
            xSql = xSql & "          , SVS_検収記録表.納品日 "
            xSql = xSql & "          , SVS_検収記録表.企業食材CD "
            xSql = xSql & "          , ROW_NUMBER() OVER ( "
            xSql = xSql & "             ORDER BY "
            xSql = xSql & "              SVS_検収記録表.SESSIONID "
            xSql = xSql & "             ,SVS_検収記録表.作成日時 "
            xSql = xSql & "             ,SVS_検収記録表.サーバー名 "
            xSql = xSql & "             ,SVS_検収記録表.企業CD "
            xSql = xSql & "             ,SVS_検収記録表.店舗CD "
            xSql = xSql & "             ,SVS_検収記録表.部門CD "
            xSql = xSql & "             ,SVS_検収記録表.仕入先CD "
            xSql = xSql & "             ,SVS_検収記録表.営業所CD "
            xSql = xSql & "             ,SVS_検収記録表.納品日 "
            xSql = xSql & "             ,CASE WHEN M_業者企業食材.温度帯 IS NULL OR M_業者企業食材.温度帯 = 0 THEN 99 ELSE M_業者企業食材.温度帯 END "
            xSql = xSql & "             ,M_企業食材.大分類CD "
            xSql = xSql & "             ,M_企業食材.中分類CD "
            xSql = xSql & "             ,SVS_検収記録表.企業食材CD "
            xSql = xSql & "           ) AS TMP_行番号 "
            xSql = xSql & "         FROM SVS_検収記録表 WITH(NOLOCK) "
            xSql = xSql & "         LEFT JOIN M_企業食材 WITH(NOLOCK) "
            xSql = xSql & "           ON M_企業食材.企業CD = SVS_検収記録表.企業CD "
            xSql = xSql & "          AND M_企業食材.企業食材CD = SVS_検収記録表.企業食材CD "

            xSql = xSql & "         LEFT JOIN M_業者企業食材 WITH(NOLOCK) "
            xSql = xSql & "           ON M_業者企業食材.食材ID = "
            xSql = xSql & "              CASE WHEN M_企業食材.新仕入先開始日 <= SVS_検収記録表.納品日 THEN M_企業食材.新食材ID ELSE M_企業食材.旧食材ID END "
            xSql = xSql & "         WHERE "
            xSql = xSql & "             SVS_検収記録表.SESSIONID = ? "
            xSql = xSql & "             And SVS_検収記録表.作成日時 = ? "
            xSql = xSql & "             And SVS_検収記録表.サーバー名 = ? "
            xSql = xSql & "             And SVS_検収記録表.企業CD = ? "
            xSql = xSql & "             And SVS_検収記録表.店舗CD = ? "
            xSql = xSql & "             And SVS_検収記録表.部門CD = ? "
            xSql = xSql & "             And SVS_検収記録表.仕入先CD = ? "
            xSql = xSql & "             And SVS_検収記録表.営業所CD = ? "
            xSql = xSql & "             And SVS_検収記録表.納品日 = ? "
            Call xParameterList.AddVarchar(xMeisaiResult.RecordTbl(X_CON_SESSIONID, xIdx1), 20)   				'SESSIONID, varchar(20)
            Call xParameterList.AddVarchar(xMeisaiResult.RecordTbl(X_CON_CREATE_DATE, xIdx1), 19) 				'作成日時, varchar(19)
            Call xParameterList.AddVarchar(xMeisaiResult.RecordTbl(X_CON_SERVER_NAME, xIdx1), 20) 				'サーバー名, varchar(20)
            Call xParameterList.AddNumeric(xMeisaiResult.RecordTbl(X_CON_KIGYO_CODE, xIdx1), 8, 0) 				'企業CD, numeric(8, 0)
            Call xParameterList.AddNumeric(xMeisaiResult.RecordTbl(X_CON_TENPO_CODE, xIdx1), 4, 0) 				'店舗CD, numeric(4, 0)
            Call xParameterList.AddNumeric(xMeisaiResult.RecordTbl(X_CON_BUMON_CODE, xIdx1), 4, 0) 				'部門CD, numeric(4, 0)
            Call xParameterList.AddNumeric(xMeisaiResult.RecordTbl(X_CON_SHIIRESAKI_CODE, xIdx1), 8, 0) 		'仕入先CD, numeric(8, 0)
            Call xParameterList.AddNumeric(xMeisaiResult.RecordTbl(X_CON_EIGYOSHO_CODE, xIdx1), 4, 0) 			'営業所CD, numeric(4, 0)
            Call xParameterList.AddVarchar(xMeisaiResult.RecordTbl(X_CON_NOUHIN_DAY, xIdx1), 10) 				'納品日, varchar(10)
            xSql = xSql & "       ) 検収記録表_行番号 "
            xSql = xSql & "   ) TMP_検収記録表 "
            xSql = xSql & " WHERE "
            xSql = xSql & "   SVS_検収記録表.SESSIONID = TMP_検収記録表.SESSIONID "
            xSql = xSql & "   And SVS_検収記録表.[作成日時] = TMP_検収記録表.作成日時 "
            xSql = xSql & "   And SVS_検収記録表.[サーバー名] = TMP_検収記録表.サーバー名 "
            xSql = xSql & "   And SVS_検収記録表.[企業CD] = TMP_検収記録表.企業CD "
            xSql = xSql & "   And SVS_検収記録表.[店舗CD] = TMP_検収記録表.店舗CD "
            xSql = xSql & "   And SVS_検収記録表.[部門CD] = TMP_検収記録表.部門CD "
            xSql = xSql & "   And SVS_検収記録表.[仕入先CD] = TMP_検収記録表.仕入先CD "
            xSql = xSql & "   And SVS_検収記録表.[営業所CD] = TMP_検収記録表.営業所CD "
            xSql = xSql & "   And SVS_検収記録表.[納品日] = TMP_検収記録表.納品日 "
            xSql = xSql & "   And SVS_検収記録表.[企業食材CD] = TMP_検収記録表.企業食材CD "

            'UPDATE実行
            Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_RowNumber(kensakuAjax_preview.asp)")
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
            xParameterList.Clear()

        Next
    End If
    
    Set xParameterList = Nothing

    afUpdateWork_RowNumber = True
End Function

Function afGetSQL_ForPDF()
'************************************************************************
'*  関数名      : Function afGetSQL_ForPDF()
'*  機能概要    : ワーク抽出ＳＱＬ構築
'*  引数        : 無し
'*  戻り値      : ワーク抽出ＳＱＬ
'*  備考        : ワーク抽出SQLはSVFに渡すため、パラメータ化クエリを使わない。
'*              : また、SQLが長すぎるとエラーとなるため"*"を活用すること。
'*              : ※"sample_1"は長いが、動作確認した結果セーフ
'*  更新履歴    : Rev 17.1.30 新規作成 by力久
'************************************************************************
    Dim xSql

    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " * "
    xSql = xSql & " FROM SVS_検収記録表 "
    xSql = xSql & "WHERE "
    xSql = xSql & "SESSIONID = '" & Session.SessionID & "'"
    xSql = xSql & "AND 作成日時 = '" & apstrWorkCreateDate & "'"
    xSql = xSql & "AND サーバー名 = '" & apstrServerName & "'"
    xSql = xSql & "ORDER BY  "
    xSql = xSql & "   企業CD "
    xSql = xSql & "   ,店舗CD "
    xSql = xSql & "   ,部門CD "
    xSql = xSql & "   ,仕入先CD "
    xSql = xSql & "   ,営業所CD "
    xSql = xSql & "   ,行番号 "
    
    afGetSQL_ForPDF = xSql
    
End Function


Sub asCreateJSON_Preview()
'************************************************************************
'*  関数名      : Sub asCreateJSON_Preview()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.1.30 新規作成 by力久
'************************************************************************
    Dim xMessage
    Select Case aplngResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        'メッセージなし
        xMessage = ""
    Case G_CON_RESULT_CODE_NO_DATA
        '"検索データはありませんでした。"
        xMessage = MSG_INF007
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
