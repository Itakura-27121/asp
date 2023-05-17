<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspとsvfAccessor.aspとformat.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tjr340/include_ajax.asp"-->
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"--> <% 'SVF帳票操作クラスファイル %>
<!--#INCLUDE FILE="../../../food/common/format.asp"-->      <% 'svfAccessor.asp内で必須 %>
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_preview.asp
'*  機能概要    : 帳票出力処理時のajax処理
'*  備考        : このサンプルでは２つの帳票を１つのASPにまとめているが、
'*              : 帳票ごとにASPを分割してもよい。
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
'*              : Rev 17.3.1  No.16_090 発注書兼納品書　項目追加 by 藤本
'*              : Rev 17.5.25 備考登録内容によりキー違反になる不具合対応 by 力久
'*              : Rev 17.10.20 【保守対応】複数の発注者が存在する場合の伝票不具合修正（help-1711） by 力久
'*			    : Rev 19.7.9    軽減税率対応(s-57)のため処理を追加 by 小川
'*			    : Rev 23.5.11 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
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
    apstrPdfName        = ""
    apstrWorkCreateDate         = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")

    
    If apstrSourceId = "btnPDFSELECT" Then 
        aplngHikaeOutput            = apRequestDataMap.GetLng("hidlngHikaeOutput", P_CON_HIKAE_OUTPUT_ON)
    Else
        aplngHikaeOutput            = apRequestDataMap.GetLng("lngHikaeOutput", P_CON_HIKAE_OUTPUT_ON)
    End If

    aplngHachuNouhinNoMethod    = apRequestDataMap.GetLng("lngHachuNouhinNoShiteiMethod", G_CON_SHITEI_METHOD_VALUE)
    aplngBikouMethod            = apRequestDataMap.GetLng("lngBikouShiteiMethod", G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH)
            
    apstrHachuNouhinNoFrom      = apRequestDataMap.GetStr("strHachuNouhinNoFrom")
    apstrHachuNouhinNo          = apRequestDataMap.GetStr("strHachuNouhinNo")
    apstrBikouFrom              = apRequestDataMap.GetStr("strBikouFrom")
    
    If apstrWkComType = CON_SIIRE Then
        aplngNouhinDayShitei        = apRequestDataMap.GetLng("lngNouhinDayShitei", P_CON_DATE_SHITEI_SINGLE)
        apdateNouhinDayDateFrom     = apRequestDataMap.GetStr("dateNouhinDayDateFrom")
        apdateNouhinDayDateTo       = apRequestDataMap.GetStr("dateNouhinDayDateTo")
        apstrSelectEigyoshoCode     = apRequestDataMap.GetStr("idEigyoshoSelector")
        apstrKigyoCode              = apRequestDataMap.GetStr("idKigyoSelector")
        apstrTenpoCode              = apRequestDataMap.GetStr("idTenpoSelector")
    Else
        aplngShiireDayShitei        = apRequestDataMap.GetLng("lngShiireDayShitei", P_CON_DATE_SHITEI_SINGLE)
        apdateShiireDayDateFrom     = apRequestDataMap.GetStr("dateShiireDayDateFrom")
        apdateShiireDayDateTo       = apRequestDataMap.GetStr("dateShiireDayDateTo")
        apstrTenpoCode              = apRequestDataMap.GetLng("lngTenpo", 0)
        apstrShiireCode             = apRequestDataMap.GetLng("lngShiiresaki", 0)
    End If

    apstrWorkCreateDate_PDF         = cfSetDatetime()

    '使用PDFファイル選択
    If aplngHikaeOutput = P_CON_HIKAE_OUTPUT_OFF Then
        apstrPdfType = P_CON_PDF_TYPE_PREVIEW1
    Else
        apstrPdfType = P_CON_PDF_TYPE_PREVIEW2
    End If

    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    Call csCollectOperationLog("帳票出力")
    Call csWriteDebugLog("(kensakuAjax_preview.asp)", "apstrPdfType＝【" & apstrPdfType & "】")
    
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then
        '操作監視履歴作成処理（開始）
        Call cfSrchWriteLog_Param(apstrWorkCreateDate_PDF)
        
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
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
'************************************************************************
    Dim xSql
    Dim xDBResult
    Dim xWhichRpt
    Dim xobjSvfAccessor
    
    '--------------------------------------------------------
    ' ワーク作成
    '--------------------------------------------------------
    If Not(afCreateWork_ForPDF()) Then
        Exit Sub
    End If
        
    '--------------------------------------------------------
    ' ワーク更新
    '--------------------------------------------------------
    If Not(afUpdateWork_ForPDF()) Then
        Exit Sub
    End If

    '--------------------------------------------------------
    ' ワーク抽出ＳＱＬ構築
    ' 【注意】
    '   ワーク抽出SQLはSVFに渡すため、パラメータ化クエリを使わない。
    '   また、SQLが長すぎるとエラーとなるため"*"を活用すること。
    '--------------------------------------------------------
    xSql = afGetSQL_ForPDF()
    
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
    
        '--------------------------------------------------------
        ' 画面の内容をワークテーブルに反映
        '--------------------------------------------------------
        If Not afUpdateUpdateDate() Then
            Exit Sub
        End If
    End If
    
End Sub


Function afCreateWork_ForPDF()
'************************************************************************
'*  関数名      : Function afCreateWork_ForPDF()
'*  機能概要    : 帳票出力用のワーク作成
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
'************************************************************************
    Dim xstrJoinSql         '帳票表示設定情報取得用の結合SQL
    Dim xstrItemKigyoL_CD   '表示項目名_企業LCD
    Dim xstrItemKigyoL_NM   '表示項目名_企業L名称
    Dim xstrItemKigyoR_Disp '表示項目名_企業R
    Dim xstrItemTenpoNM     '表示項目名_店舗名称
    
    afCreateWork_ForPDF = False

    If apstrSourceId = "btnPDFSELECT" Then 
        '--------------------------------------------------------
        ' 画面の内容をワークテーブルに反映
        '--------------------------------------------------------
        If Not afUpdateWork_Input() Then
            Exit Function
        End If
    End If
    
    Select Case apstrPdfType
    Case P_CON_PDF_TYPE_PREVIEW1, P_CON_PDF_TYPE_PREVIEW2
        If Not(afCreateWork_tjr340()) Then
            Exit Function
        End If
    End Select
    
    afCreateWork_ForPDF = True
    
End Function

Function afUpdateWork_Input()
'************************************************************************
'*  関数名      : Function afUpdateWork_Input
'*  機能概要    : 画面の内容をワークテーブルに反映
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
'************************************************************************
    Dim xlngRecordCnt
    Dim xIdx
    
    afUpdateWork_Input = False
    
    xlngRecordCnt = apRequestDataMap.GetLng("lngRecordCnt", 0)
    Call csOutputLogDebug("afUpdateWork_Input(kensakuAjax_preview.asp)", err.Description & ":xlngRecordCnt=" & xlngRecordCnt, agblnDebugMode)
    If xlngRecordCnt > 0 Then
        For xIdx = 0 To xlngRecordCnt - 1
            If Not afUpdateWork_Input_Sub(xIdx) Then
                Exit Function
            End If
        Next
    End If
    
    afUpdateWork_Input = True
    
End Function


Function afUpdateWork_Input_Sub(ByVal vIdx)
'************************************************************************
'*  関数名      : Function afUpdateWork_Input_Sub
'*  機能概要    : 画面の内容をワークテーブルに反映(レコード単位の処理)
'*  引数        : ByVal vIdx : 行INDEX
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
'************************************************************************
    Dim xlngTargetFlg
    Dim xlngKigyoCd
    Dim xlngShiiresakiCd
    Dim xlngTenpoCd
    Dim xstrHacchuDay
    Dim xstrNouhinDay
    Dim xlngHacchuNouhinNo
    Dim xstrBikou
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateWork_Input_Sub = False
    xlngTargetFlg           = apRequestDataMap.GetLng("blnTargetFlg_" & vIdx, 0)
    xlngKigyoCd             = apRequestDataMap.GetLng("hidKigyoCd_" & vIdx, 0)
    xlngShiiresakiCd        = apRequestDataMap.GetLng("hidShiiresakiCd_" & vIdx, 0)
    xlngTenpoCd             = apRequestDataMap.GetLng("hidTenpoCd_" & vIdx, 0)
    xstrHacchuDay           = apRequestDataMap.GetStr("hidHacchuDay_" & vIdx)
    xstrNouhinDay           = apRequestDataMap.GetStr("hidNouhinDay_" & vIdx)
    xlngHacchuNouhinNo      = apRequestDataMap.GetCur("hidHacchuNouhinNo_" & vIdx, 0)
    xstrBikou               = apRequestDataMap.GetStr("hidBikou_" & vIdx)
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE WJ_発注書兼納品書一覧 SET "
    xSql = xSql & "出力指定ﾌﾗｸﾞ = ?"
    xSql = xSql & " WHERE SESSIONID = ?"
    xSql = xSql & " AND 作成日時 = ?"
    xSql = xSql & " AND サーバー名 = ?"
    xSql = xSql & " AND 企業CD = ?"
    xSql = xSql & " AND 仕入先CD = ?"
    xSql = xSql & " AND 店舗CD = ?"
    xSql = xSql & " AND 納品日 = ?"
    xSql = xSql & " AND 発注書兼納品書番号 = ?"
    xSql = xSql & " AND 備考 = ?"						

    Call xParameterList.AddNumeric(xlngTargetFlg, 1, 0)         '出力指定, numeric(1, 0)
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)

    Call xParameterList.AddNumeric(xlngKigyoCd, 8, 0)           '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(xlngShiiresakiCd, 8, 0)      '仕入先CD, numeric(8, 0)
    Call xParameterList.AddNumeric(xlngTenpoCd, 4, 0)           '店舗CD, numeric(4, 0)
    Call xParameterList.AddVarchar(xstrNouhinDay, 10)           '納品日, varchar(10)
    Call xParameterList.AddNumeric(xlngHacchuNouhinNo, 12, 0)   '発注兼納品No., numeric(12, 0)
    Call xParameterList.AddVarchar(xstrBikou, 100)              '備考, varchar(100)

    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_Input_Sub(kensakuAjax_preview.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWork_Input_Sub = True
    Case Else
        'SQL_NG
        afUpdateWork_Input_Sub = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afCreateWork_tjr340()
'************************************************************************
'*  関数名      : Function afCreateWork_tjr340()
'*  機能概要    : [SVJ_発注書兼納品書]作成(全出力)
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
'*              : Rev 17.3.1  No.16_090 発注書兼納品書　項目追加 by 藤本
'*              : Rev 17.5.25 備考登録内容によりキー違反になる不具合対応 by 力久
'*			    : Rev 19.7.9    軽減税率対応(s-57)のため処理を追加 by 小川
'************************************************************************
    Dim xSqlInsert
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx
   
    afCreateWork_tjr340 = False
  
    Set xParameterList = New ParameterList
        'SQL文
    xSql = ""
    xSql = xSql & " INSERT INTO SVJ_発注書兼納品書 "
    xSql = xSql & " (SESSIONID "
    xSql = xSql & "   , 作成日時 "
    xSql = xSql & "   , サーバー名 "
    xSql = xSql & "   , 企業CD "
    xSql = xSql & "   , 企業名称 "
    xSql = xSql & "   , 仕入先CD "
    xSql = xSql & "   , 仕入先名称 "
    xSql = xSql & "   , 店舗CD "
    xSql = xSql & "   , 店舗名称 "
    xSql = xSql & "   , 発注日 "
    xSql = xSql & "   , 納品日 "
    xSql = xSql & "   , 連番No "
    xSql = xSql & "   , 発注書兼納品書番号 "
    xSql = xSql & "   , 備考 "
    xSql = xSql & "   , 発注者 "
    xSql = xSql & "   , 責任者 "
    xSql = xSql & "   , ページ番号 "
    xSql = xSql & "   , ページ行番号 "
    xSql = xSql & "   , 企業食材CD "
    xSql = xSql & "   , 企業食材名称 "
    xSql = xSql & "   , 規格 "
    xSql = xSql & "   , メーカー "
    xSql = xSql & "   , 実施日 "
    xSql = xSql & "   , 発注数量 "
    xSql = xSql & "   , 単価単位CD "
    xSql = xSql & "   , 単価単位名称 "
    xSql = xSql & "   , 店舗売価 "
    xSql = xSql & "   , 発注金額 "
    xSql = xSql & "   , 提供時間CD "
    xSql = xSql & "   , 提供時間名称 "
    xSql = xSql & "   , 食種名 "
    xSql = xSql & "   , 料理名 "
    xSql = xSql & "   , 業者指示 "
    xSql = xSql & "   , 企業伝票番号 "
    xSql = xSql & "   , 行番号 "
    xSql = xSql & "   , 合計金額 "
    xSql = xSql & "   , 合計金額表示ﾌﾗｸﾞ "
    xSql = xSql & "   , 納品日時ｺﾒﾝﾄ "
    xSql = xSql & "   , 支払期日ｺﾒﾝﾄ "
    xSql = xSql & "   , 支払方法ｺﾒﾝﾄ "
    xSql = xSql & "   , 注記ｺﾒﾝﾄ1 "
    xSql = xSql & "   , 注記ｺﾒﾝﾄ2 "
    xSql = xSql & "   , 受領検品企業名ｺﾒﾝﾄ "
    xSql = xSql & "   , 回覧順ｺﾒﾝﾄ "
    xSql = xSql & "   , 回覧順控ｺﾒﾝﾄ "
    xSql = xSql & "   , 帳表保管ｺﾒﾝﾄ  "
    xSql = xSql & "   , 出荷数量 "
    xSql = xSql & "   , 税率注釈ｺﾒﾝﾄ "
    xSql = xSql & "   , 税率ﾌﾗｸﾞ ) "

    xSql = xSql & " SELECT "
    xSql = xSql & "   帳表明細.SESSIONID "
    xSql = xSql & "   , ? AS 作成日時 "
    Call xParameterList.AddVarchar(apstrWorkCreateDate_PDF, 19) '作成日時, varchar(19)
    xSql = xSql & "   , 帳表明細.サーバー名 "
    xSql = xSql & "   , 帳表明細.企業CD "
    xSql = xSql & "   , M_企業.企業名称 "
    xSql = xSql & "   , 帳表明細.仕入先CD "
    xSql = xSql & "   , M_仕入先.仕入先名称 "
    xSql = xSql & "   , 帳表明細.店舗CD "
    xSql = xSql & "   , IsNull(M_店舗.店舗名称, '') AS 店舗名称 "
    xSql = xSql & "   , 帳表明細.発注日 "
    xSql = xSql & "   , 帳表明細.納品日 "
    xSql = xSql & "   , 帳表明細.連番No "
    xSql = xSql & "   , 帳表明細.発注書兼納品書番号 "
    xSql = xSql & "   , 帳表明細.備考 "
    xSql = xSql & "   , 帳表明細.発注者 "
    xSql = xSql & "   , IsNull(M_店舗.店長名, '') AS 責任者 "
    xSql = xSql & "   , 0 AS ページ番号 "
    xSql = xSql & "   , 0 AS ページ行番号 "
    xSql = xSql & "   , 帳表明細.企業食材CD "
    xSql = xSql & "   , M_企業食材.企業食材名称 "
    xSql = xSql & "   , M_業者企業食材.規格 "
    xSql = xSql & "   , ISNULL(M_企業食材.自社管理項目, '') AS メーカー "
    xSql = xSql & "   , 帳表明細.実施日 "
    xSql = xSql & "   , 帳表明細.発注数量 * M_業者企業食材.発注入数 AS 発注数量 "   '発注数量に関しては、単価単位表示にするべく入数を掛けて表現
    xSql = xSql & "   , M_業者企業食材.単価単位 AS 単価単位CD "
    xSql = xSql & "   , M_単位.単位名称 AS 単価単位名称 "
    xSql = xSql & "   , 帳表明細.店舗売価 "
    xSql = xSql & "   , 帳表明細.発注金額 "
    xSql = xSql & "   , 帳表明細.提供時間CD "
    xSql = xSql & "   , ISNULL(MNT_提供時間.提供時間名称, '') AS 提供時間名称 "
    xSql = xSql & "   , 帳表明細.食種名 "
    xSql = xSql & "   , 帳表明細.料理名 "
    xSql = xSql & "   , 帳表明細.業者指示 "
    xSql = xSql & "   , 帳表明細.企業伝票番号 "
    xSql = xSql & "   , 帳表明細.行番号 "
    xSql = xSql & "   , 0 AS 合計金額 "
    xSql = xSql & "   , 0 AS 合計金額表示ﾌﾗｸﾞ "
    xSql = xSql & "   , ISNULL(MNT_発注書兼納品書ｺﾒﾝﾄ.納品日時ｺﾒﾝﾄ, '') AS 納品日時ｺﾒﾝﾄ "
    xSql = xSql & "   , ISNULL(MNT_発注書兼納品書ｺﾒﾝﾄ.支払期日ｺﾒﾝﾄ, '') AS 支払期日ｺﾒﾝﾄ "
    xSql = xSql & "   , ISNULL(MNT_発注書兼納品書ｺﾒﾝﾄ.支払方法ｺﾒﾝﾄ, '') AS 支払方法ｺﾒﾝﾄ "
    xSql = xSql & "   , ISNULL(MNT_発注書兼納品書ｺﾒﾝﾄ.注記ｺﾒﾝﾄ1, '') AS 注記ｺﾒﾝﾄ1 "
    xSql = xSql & "   , ISNULL(MNT_発注書兼納品書ｺﾒﾝﾄ.注記ｺﾒﾝﾄ2, '') AS 注記ｺﾒﾝﾄ2 "
    xSql = xSql & "   , ISNULL(MNT_発注書兼納品書ｺﾒﾝﾄ.受領検品企業名ｺﾒﾝﾄ, '') AS 受領検品企業名ｺﾒﾝﾄ "
    xSql = xSql & "   , ISNULL(MNT_発注書兼納品書ｺﾒﾝﾄ.回覧順ｺﾒﾝﾄ, '') AS 回覧順ｺﾒﾝﾄ "
    xSql = xSql & "   , ISNULL(MNT_発注書兼納品書ｺﾒﾝﾄ.回覧順控ｺﾒﾝﾄ, '') AS 回覧順控ｺﾒﾝﾄ "
    xSql = xSql & "   , ISNULL(MNT_発注書兼納品書ｺﾒﾝﾄ.帳表保管ｺﾒﾝﾄ, '') AS 帳表保管ｺﾒﾝﾄ "
    xSql = xSql & "   , 帳表明細.出荷数量 "

    xSql = xSql & "   , CASE "
    xSql = xSql & "     WHEN 帳表明細.納品日 >= M_ｺﾝﾄﾛｰﾙ.軽減税率開始日 "
    xSql = xSql & "         THEN ISNULL(MNT_発注書兼納品書ｺﾒﾝﾄ.税率注釈ｺﾒﾝﾄ, '') "
    xSql = xSql & "     ELSE '' "
    xSql = xSql & "     END 税率注釈ｺﾒﾝﾄ "

    xSql = xSql & "   , CASE "
    xSql = xSql & "     WHEN 帳表明細.納品日 >= M_ｺﾝﾄﾛｰﾙ.軽減税率開始日 "
    xSql = xSql & "         THEN "
    xSql = xSql & "             CASE "
    xSql = xSql & "                 WHEN 帳表明細.作成元区分 = 1 AND M_業者企業食材.消費税率区分 = 0 AND M_業者企業食材.消費税区分 <> 2 "
    xSql = xSql & "                     THEN '*' " 
    xSql = xSql & "                 WHEN 帳表明細.作成元区分 = 2 AND 帳表明細.消費税率区分 = 0 AND 帳表明細.消費税区分 <> 2　 "
    xSql = xSql & "                     THEN '*' "
    xSql = xSql & "                 WHEN 帳表明細.作成元区分 = 3 AND 帳表明細.消費税率区分 = 0 AND 帳表明細.消費税区分 <> 2 "
    xSql = xSql & "                     THEN '*' "
    xSql = xSql & "                 WHEN 帳表明細.作成元区分 = 4 AND 帳表明細.消費税率区分 = 0 AND 帳表明細.消費税区分 <> 2 "
    xSql = xSql & "                     THEN '*' " 
    xSql = xSql & "                 ELSE '' "
    xSql = xSql & "         END "
    xSql = xSql & "     ELSE '' "
    xSql = xSql & "     END 税率ﾌﾗｸﾞ "
    xSql = xSql & " FROM "
    xSql = xSql & "   ( "

    If Not apstrSourceId = "btnPDFSELECT" Then
        Call asCreateHacchuNouhinSql(P_CON_GET_PREVIEW_SQL, xSql, xParameterList)
    Else
        Call asCreateHacchuNouhinSqlByWorkTable(xSql, xParameterList)
    End If

    xSql = xSql & "   ) 帳表明細 "
    xSql = xSql & "   LEFT JOIN M_企業 "
    xSql = xSql & "     ON 帳表明細.企業CD = M_企業.企業CD "
    xSql = xSql & "   LEFT JOIN M_仕入先 "
    xSql = xSql & "     ON 帳表明細.仕入先CD = M_仕入先.仕入先CD "
    xSql = xSql & "   LEFT JOIN M_店舗 "
    xSql = xSql & "     ON 帳表明細.企業CD = M_店舗.企業CD "
    xSql = xSql & "     AND 帳表明細.店舗CD = M_店舗.店舗CD "
    xSql = xSql & "   LEFT JOIN M_企業食材 "
    xSql = xSql & "     ON 帳表明細.企業CD = M_企業食材.企業CD "
    xSql = xSql & "     AND 帳表明細.企業食材CD = M_企業食材.企業食材CD "
    xSql = xSql & "   LEFT JOIN M_業者企業食材 "
    xSql = xSql & "     ON M_企業食材.企業CD = M_業者企業食材.企業CD "
    xSql = xSql & "     AND CASE "
    xSql = xSql & "       WHEN 帳表明細.納品日 < M_企業食材.新仕入先開始日 "
    xSql = xSql & "       THEN M_企業食材.旧食材ID "
    xSql = xSql & "       ELSE M_企業食材.新食材ID "
    xSql = xSql & "       END = M_業者企業食材.食材ID "
    xSql = xSql & "   LEFT JOIN M_単位 "
    xSql = xSql & "     ON M_業者企業食材.単価単位 = M_単位.単位CD "
    xSql = xSql & "   LEFT JOIN MNT_提供時間 "
    xSql = xSql & "     ON 帳表明細.企業CD = MNT_提供時間.企業CD "
    xSql = xSql & "    AND 帳表明細.提供時間CD = MNT_提供時間.提供時間CD "
    xSql = xSql & "   LEFT JOIN MNT_発注書兼納品書ｺﾒﾝﾄ "
    xSql = xSql & "     ON 帳表明細.企業CD = MNT_発注書兼納品書ｺﾒﾝﾄ.企業CD "
    xSql = xSql & "   LEFT JOIN M_ｺﾝﾄﾛｰﾙ "
    xSql = xSql & "     ON ID = 1 "

    'INSERT実行
    Set xDBResult = cfExecuteSql(xSqlInsert & xSql, xParameterList, "afCreateWork_tjr340(kensakuAjax_preview.asp)")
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

    'SQL文
    xSql = ""
    xSql = xSql & " SELECT * "
    xSql = xSql & " FROM SVJ_発注書兼納品書 WITH (NOLOCK) "
    xSql = xSql & " WHERE "
    xSql = xSql & "     SESSIONID = ? "
    xSql = xSql & "     And 作成日時 = ? "
    xSql = xSql & "     And サーバー名 = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate_PDF, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)

    '存在確認
    Set xDBResult = cfIsExistData(xSql, xParameterList, "afCreateWork_tjr340(kensakuAjax_preview.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
        Else
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

    afCreateWork_tjr340 = True
    
End Function


Function afUpdateWork_ForPDF()
'************************************************************************
'*  関数名      : Function afUpdateWork_ForPDF()
'*  機能概要    : 帳票出力用のワーク更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
'*              : Rev 18.2.8 【保守対応】複数の発注者が存在する場合の伝票不具合修正（help-1711） by 末永
'************************************************************************

    afUpdateWork_ForPDF = False

    '表示発注者を設定（最新伝票番号の行番号:1の発注者を表示）
    If Not(afUpdateWork_HacchuSha()) Then
        Exit Function
    End If
    '連番No毎に発注日,合計金額 統一更新
    If Not(afUpdateWork_HcchuDate()) Then
        Exit Function
    End If
    '空行登録
    If Not(afInsertWork_Blank_Line()) Then
        Exit Function
    End If
    'ページ番号、ページ行番号の設定
    If Not(afUpdateWork_Page()) Then
        Exit Function
    End If
    '合計金額表示ﾌﾗｸﾞの設定
    If Not(afUpdateWork_Sum_Money_Flg()) Then
        Exit Function
    End If

    afUpdateWork_ForPDF = True
End Function

Function afUpdateWork_HcchuDate()
'************************************************************************
'*  関数名      : Function afUpdateWork_HcchuDate()
'*  機能概要    : 発注書兼納品書番号_備考毎に発注日を統一,合計金額を更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
'*              : Rev 17.10.20 【保守対応】複数の発注者が存在する場合の伝票不具合修正（help-1711） by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afUpdateWork_HcchuDate = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE SVJ_発注書兼納品書 "
    xSql = xSql & "SET "
    xSql = xSql & "  発注日 = TMP.発注書兼納品書番号単位_最小発注日 "
    xSql = xSql & "  ,合計金額 = TMP.合計金額 "
    xSql = xSql & "FROM "
    xSql = xSql & "  ( "
    xSql = xSql & "    SELECT "
    xSql = xSql & "      企業CD "
    xSql = xSql & "      , 仕入先CD "
    xSql = xSql & "      , 店舗CD "
    xSql = xSql & "      , 納品日 "
    xSql = xSql & "      , 発注書兼納品書番号 "
    xSql = xSql & "      , 発注者 "
    xSql = xSql & "      , 責任者 "
    xSql = xSql & "      , 備考 "
    xSql = xSql & "      , MIN(発注日) AS 発注書兼納品書番号単位_最小発注日 "
    xSql = xSql & "      , SUM(発注金額) AS 合計金額 "
    xSql = xSql & "    FROM "
    xSql = xSql & "      SVJ_発注書兼納品書 WITH (NOLOCK) "
    xSql = xSql & "    WHERE SESSIONID  = ? "
    xSql = xSql & "      AND 作成日時   = ? "
    xSql = xSql & "      AND サーバー名 = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate_PDF, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & "    GROUP BY "
    xSql = xSql & "      企業CD "
    xSql = xSql & "      , 仕入先CD "
    xSql = xSql & "      , 店舗CD "
    xSql = xSql & "      , 納品日 "
    xSql = xSql & "      , 発注書兼納品書番号 "
    xSql = xSql & "      , 発注者 "
    xSql = xSql & "      , 責任者 "
    xSql = xSql & "      , 備考 "
    xSql = xSql & "  ) TMP "
    xSql = xSql & "WHERE SVJ_発注書兼納品書.SESSIONID  = ? "
    xSql = xSql & "  AND SVJ_発注書兼納品書.作成日時   = ? "
    xSql = xSql & "  AND SVJ_発注書兼納品書.サーバー名 = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate_PDF, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & "  and SVJ_発注書兼納品書.企業CD = TMP.企業CD "
    xSql = xSql & "  and SVJ_発注書兼納品書.仕入先CD = TMP.仕入先CD "
    xSql = xSql & "  and SVJ_発注書兼納品書.店舗CD = TMP.店舗CD "
    xSql = xSql & "  and SVJ_発注書兼納品書.納品日 = TMP.納品日 "
    xSql = xSql & "  and SVJ_発注書兼納品書.発注書兼納品書番号 = TMP.発注書兼納品書番号 "
    xSql = xSql & "  and SVJ_発注書兼納品書.備考 = TMP.備考 "

    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_HcchuDate(kensakuAjax_preview.asp)")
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

    afUpdateWork_HcchuDate = True
End Function


Function afUpdateWork_HacchuSha()
'************************************************************************
'*  関数名      : Function afUpdateWork_HacchuSha()
'*  機能概要    : 表示発注者を設定
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 最新伝票番号の行番号:1の発注者を表示
'*  更新履歴    : Rev 18.2.8 【保守対応】複数の発注者が存在する場合の伝票不具合修正（help-1711） by 末永
'************************************************************************

    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afUpdateWork_HacchuSha = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE SVJ_発注書兼納品書 "
    xSql = xSql & "SET "
    xSql = xSql & "  発注者 = TMP.発注者 "
    xSql = xSql & "FROM "
    xSql = xSql & "  ( "
    xSql = xSql & "    SELECT "
    xSql = xSql & "      SVJ_発注書兼納品書.企業CD "
    xSql = xSql & "      , SVJ_発注書兼納品書.仕入先CD "
    xSql = xSql & "      , SVJ_発注書兼納品書.店舗CD "
    xSql = xSql & "      , SVJ_発注書兼納品書.納品日 "
    xSql = xSql & "      , SVJ_発注書兼納品書.発注書兼納品書番号 "
    xSql = xSql & "      , SVJ_発注書兼納品書.発注者 "
    xSql = xSql & "      , SVJ_発注書兼納品書.備考 "
    xSql = xSql & "    FROM "
    xSql = xSql & "      SVJ_発注書兼納品書 WITH (NOLOCK) "
    xSql = xSql & "    LEFT JOIN ("
    xSql = xSql & "         SELECT 企業CD,仕入先CD,店舗CD,納品日,発注書兼納品書番号,備考, MAX(企業伝票番号) AS 企業伝票番号 "
    xSql = xSql & "         FROM SVJ_発注書兼納品書 WITH (NOLOCK) "
    xSql = xSql & "         WHERE SESSIONID  = ? "
    xSql = xSql & "           AND 作成日時   = ? "
    xSql = xSql & "           AND サーバー名 = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate_PDF, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & "         GROUP BY 企業CD,仕入先CD,店舗CD,納品日,発注書兼納品書番号,備考 "
    xSql = xSql & "    ) TMP_SUB"
    xSql = xSql & "     ON SVJ_発注書兼納品書.企業CD = TMP_SUB.企業CD "
    xSql = xSql & "    AND SVJ_発注書兼納品書.仕入先CD = TMP_SUB.仕入先CD "
    xSql = xSql & "    AND SVJ_発注書兼納品書.店舗CD = TMP_SUB.店舗CD "
    xSql = xSql & "    AND SVJ_発注書兼納品書.納品日 = TMP_SUB.納品日 "
    xSql = xSql & "    AND SVJ_発注書兼納品書.発注書兼納品書番号 = TMP_SUB.発注書兼納品書番号 "
    xSql = xSql & "    AND SVJ_発注書兼納品書.備考 = TMP_SUB.備考 "
    xSql = xSql & "    WHERE SVJ_発注書兼納品書.SESSIONID  = ? "
    xSql = xSql & "      AND SVJ_発注書兼納品書.作成日時   = ? "
    xSql = xSql & "      AND SVJ_発注書兼納品書.サーバー名 = ? "
    xSql = xSql & "      AND SVJ_発注書兼納品書.企業伝票番号 = TMP_SUB.企業伝票番号 "
    xSql = xSql & "      AND SVJ_発注書兼納品書.行番号 = 1 "
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate_PDF, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & "  ) TMP "
    xSql = xSql & "WHERE SVJ_発注書兼納品書.SESSIONID  = ? "
    xSql = xSql & "  AND SVJ_発注書兼納品書.作成日時   = ? "
    xSql = xSql & "  AND SVJ_発注書兼納品書.サーバー名 = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate_PDF, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & "  and SVJ_発注書兼納品書.企業CD = TMP.企業CD "
    xSql = xSql & "  and SVJ_発注書兼納品書.仕入先CD = TMP.仕入先CD "
    xSql = xSql & "  and SVJ_発注書兼納品書.店舗CD = TMP.店舗CD "
    xSql = xSql & "  and SVJ_発注書兼納品書.納品日 = TMP.納品日 "
    xSql = xSql & "  and SVJ_発注書兼納品書.発注書兼納品書番号 = TMP.発注書兼納品書番号 "
    xSql = xSql & "  and SVJ_発注書兼納品書.備考 = TMP.備考 "
    xSql = xSql & "  and SVJ_発注書兼納品書.発注者 <> TMP.発注者 "
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_HacchuSha(kensakuAjax_preview.asp)")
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

    afUpdateWork_HacchuSha = True

End Function

Function afInsertWork_Blank_Line()
'************************************************************************
'*  関数名      : Function afInsertWork_Blank_Line()
'*  機能概要    : 空行追加
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
'*              : Rev 17.10.20 【保守対応】複数の発注者が存在する場合の伝票不具合修正（help-1711） by 力久
'*			    : Rev 19.7.9    軽減税率対応(s-57)のため処理を追加 by 小川
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xMeisaiResult
    Dim xIdx1
    Dim xIdx2

    Const X_CON_SESSIONID					= 0
    Const X_CON_CREATE_DATE					= 1
    Const X_CON_SERVER_NAME					= 2
    Const X_CON_KIGYO_CODE					= 3
    Const X_CON_KIGYO_NAME					= 4
    Const X_CON_SHIIRESAKI_CODE				= 5
    Const X_CON_SHIIRESAKI_NAME				= 6
    Const X_CON_TENPO_CODE					= 7
    Const X_CON_TENPO_NAME					= 8
    Const X_CON_HACCHU_DAY					= 9
    Const X_CON_NOUHIN_DAY					= 10
    Const X_CON_RENBAN_NO					= 11
    Const X_CON_HACCHUSHO_NOUHINSYO_NO      = 12
    Const X_CON_BIKOU   					= 13
    Const X_CON_HACCHUSHA					= 14
    Const X_CON_SEKININSHA					= 15
    Const X_CON_SUM_MONEY					= 16
    Const X_CON_NOUHIN_DATE_COMMENT     	= 17
    Const X_CON_SHIHARAI_KIJITSU_COMMENT	= 18
    Const X_CON_SHIHARAI_HOUHOU_COMMENT		= 19
    Const X_CON_CHUUKI_COMMENT_1			= 20
    Const X_CON_CHUUKI_COMMENT_2			= 21
    Const X_CON_KIGYO_NAME_COMMENT			= 22
    Const X_CON_KAIRANJUN_COMMENT			= 23
    Const X_CON_KAIRANJUN_COMMENT_HIKAE		= 24
    Const X_CON_PDF_HOKAN_COMMENT			= 25
    Const X_CON_MEISAI_COUNT				= 26
    Const X_CON_ZEIRITSU_COMMENT            = 27

    afInsertWork_Blank_Line = False
    
    Set xParameterList = New ParameterList
    xSql = xSql & " SELECT "
    xSql = xSql & "   SESSIONID "                       '0
    xSql = xSql & "   , 作成日時 "                      '1
    xSql = xSql & "   , サーバー名 "                    '2
    xSql = xSql & "   , 企業CD "                        '3
    xSql = xSql & "   , 企業名称 "                      '4
    xSql = xSql & "   , 仕入先CD "                      '5
    xSql = xSql & "   , 仕入先名称 "                    '6
    xSql = xSql & "   , 店舗CD "                        '7
    xSql = xSql & "   , 店舗名称 "                      '8
    xSql = xSql & "   , 発注日 "                        '9
    xSql = xSql & "   , 納品日 "                        '10
    xSql = xSql & "   , 連番No "                        '11
    xSql = xSql & "   , 発注書兼納品書番号 "            '12
    xSql = xSql & "   , 備考 "                          '13
    xSql = xSql & "   , 発注者 "                        '14
    xSql = xSql & "   , 責任者 "                        '15
    xSql = xSql & "   , 合計金額 "                      '16
    xSql = xSql & "   , 納品日時ｺﾒﾝﾄ "                  '17
    xSql = xSql & "   , 支払期日ｺﾒﾝﾄ "                  '18
    xSql = xSql & "   , 支払方法ｺﾒﾝﾄ "                  '19
    xSql = xSql & "   , 注記ｺﾒﾝﾄ1 "                     '20
    xSql = xSql & "   , 注記ｺﾒﾝﾄ2 "                     '21
    xSql = xSql & "   , 受領検品企業名ｺﾒﾝﾄ "            '22
    xSql = xSql & "   , 回覧順ｺﾒﾝﾄ "                    '23
    xSql = xSql & "   , 回覧順控ｺﾒﾝﾄ "                  '24
    xSql = xSql & "   , 帳表保管ｺﾒﾝﾄ "                  '25
    xSql = xSql & "   , COUNT(明細行番号) AS 明細数 "   '26
    xSql = xSql & "   , 税率注釈ｺﾒﾝﾄ "                  '27

    xSql = xSql & " FROM SVJ_発注書兼納品書 WITH(NOLOCK) "
    xSql = xSql & " WHERE "
    xSql = xSql & "   SESSIONID = ? "
    xSql = xSql & "   And 作成日時 = ? "
    xSql = xSql & "   And サーバー名 = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate_PDF, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    xSql = xSql & " GROUP BY "
    xSql = xSql & "   SESSIONID "
    xSql = xSql & "   , 作成日時 "
    xSql = xSql & "   , サーバー名 "
    xSql = xSql & "   , 企業CD "
    xSql = xSql & "   , 企業名称 "
    xSql = xSql & "   , 仕入先CD "
    xSql = xSql & "   , 仕入先名称 "
    xSql = xSql & "   , 店舗CD "
    xSql = xSql & "   , 店舗名称 "
    xSql = xSql & "   , 発注日 "
    xSql = xSql & "   , 納品日 "
    xSql = xSql & "   , 連番No "
    xSql = xSql & "   , 発注書兼納品書番号 "
    xSql = xSql & "   , 発注者 "
    xSql = xSql & "   , 責任者 "
    xSql = xSql & "   , 備考 "
    xSql = xSql & "   , 合計金額 "
    xSql = xSql & "   , 納品日時ｺﾒﾝﾄ "
    xSql = xSql & "   , 支払期日ｺﾒﾝﾄ "
    xSql = xSql & "   , 支払方法ｺﾒﾝﾄ "
    xSql = xSql & "   , 注記ｺﾒﾝﾄ1 "
    xSql = xSql & "   , 注記ｺﾒﾝﾄ2 "
    xSql = xSql & "   , 受領検品企業名ｺﾒﾝﾄ "
    xSql = xSql & "   , 回覧順ｺﾒﾝﾄ "
    xSql = xSql & "   , 回覧順控ｺﾒﾝﾄ "
    xSql = xSql & "   , 帳表保管ｺﾒﾝﾄ "
    xSql = xSql & "   , 税率注釈ｺﾒﾝﾄ "

    Set xMeisaiResult = cfSelectArrayData(xSql, xParameterList, "afInsertWork_Blank_Line(kensakuLoad_meisai.asp)")
    Select Case xMeisaiResult.Code
    Case SQL_SUCCESS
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
            If xMeisaiResult.RecordTbl(X_CON_MEISAI_COUNT, xIdx1) mod P_CON_MAX_PDF_LINE_NUMBER <> 0 Then
                
                For xIdx2 = 0 To (P_CON_MAX_PDF_LINE_NUMBER - (xMeisaiResult.RecordTbl(X_CON_MEISAI_COUNT, xIdx1) mod P_CON_MAX_PDF_LINE_NUMBER)) - 1
                    'SQL文
                    xSql = ""
                    xSql = xSql & " INSERT INTO SVJ_発注書兼納品書 ( "
                    xSql = xSql & "    SESSIONID "
                    xSql = xSql & "    , 作成日時 "
                    xSql = xSql & "    , サーバー名 "
                    xSql = xSql & "    , 企業CD "
                    xSql = xSql & "    , 企業名称 "
                    xSql = xSql & "    , 仕入先CD "
                    xSql = xSql & "    , 仕入先名称 "
                    xSql = xSql & "    , 店舗CD "
                    xSql = xSql & "    , 店舗名称 "
                    xSql = xSql & "    , 発注日 "
                    xSql = xSql & "    , 納品日 "
                    xSql = xSql & "    , 連番No "
                    xSql = xSql & "    , 発注書兼納品書番号 "
                    xSql = xSql & "    , 備考 "
                    xSql = xSql & "    , 発注者 "
                    xSql = xSql & "    , 責任者 "
                    xSql = xSql & "    , 合計金額 "
                    xSql = xSql & "    , 合計金額表示ﾌﾗｸﾞ "
                    xSql = xSql & "    , 納品日時ｺﾒﾝﾄ "
                    xSql = xSql & "    , 支払期日ｺﾒﾝﾄ "
                    xSql = xSql & "    , 支払方法ｺﾒﾝﾄ "
                    xSql = xSql & "    , 注記ｺﾒﾝﾄ1 "
                    xSql = xSql & "    , 注記ｺﾒﾝﾄ2 "
                    xSql = xSql & "    , 受領検品企業名ｺﾒﾝﾄ "
                    xSql = xSql & "    , 回覧順ｺﾒﾝﾄ "
                    xSql = xSql & "    , 回覧順控ｺﾒﾝﾄ "
                    xSql = xSql & "    , 帳表保管ｺﾒﾝﾄ "
                    xSql = xSql & "    , 税率注釈ｺﾒﾝﾄ "
                    xSql = xSql & " ) VALUES ( "
                    xSql = xSql & "    ? "
                    xSql = xSql & "    , ? "
                    xSql = xSql & "    , ? "
                    xSql = xSql & "    , ? "
                    xSql = xSql & "    , ? "
                    xSql = xSql & "    , ? "
                    xSql = xSql & "    , ? "
                    xSql = xSql & "    , ? "
                    xSql = xSql & "    , ? "
                    xSql = xSql & "    , ? "
                    xSql = xSql & "    , ? "
                    xSql = xSql & "    , ? "
                    xSql = xSql & "    , ? "
                    xSql = xSql & "    , ? "
                    xSql = xSql & "    , ? "
                    xSql = xSql & "    , ? "
                    xSql = xSql & "    , ? "
                    xSql = xSql & "    , 0 "
                    xSql = xSql & "    , ? "
                    xSql = xSql & "    , ? "
                    xSql = xSql & "    , ? "
                    xSql = xSql & "    , ? "
                    xSql = xSql & "    , ? "
                    xSql = xSql & "    , ? "
                    xSql = xSql & "    , ? "
                    xSql = xSql & "    , ? "
                    xSql = xSql & "    , ? "
                    xSql = xSql & "    , ? "
                    xSql = xSql & " ) "
                    Call xParameterList.AddVarchar(xMeisaiResult.RecordTbl(X_CON_SESSIONID, xIdx1), 20)   				'SESSIONID, varchar(20)
                    Call xParameterList.AddVarchar(xMeisaiResult.RecordTbl(X_CON_CREATE_DATE, xIdx1), 19) 				'作成日時, varchar(19)
                    Call xParameterList.AddVarchar(xMeisaiResult.RecordTbl(X_CON_SERVER_NAME, xIdx1), 20) 				'サーバー名, varchar(20)
                    Call xParameterList.AddNumeric(xMeisaiResult.RecordTbl(X_CON_KIGYO_CODE, xIdx1), 8, 0) 				'企業CD, numeric(8, 0)
                    Call xParameterList.AddVarchar(xMeisaiResult.RecordTbl(X_CON_KIGYO_NAME, xIdx1), 50) 				'企業名称, varchar(50)
                    Call xParameterList.AddNumeric(xMeisaiResult.RecordTbl(X_CON_SHIIRESAKI_CODE, xIdx1), 8, 0) 		'仕入先CD, numeric(8, 0)
                    Call xParameterList.AddVarchar(xMeisaiResult.RecordTbl(X_CON_SHIIRESAKI_NAME, xIdx1), 50) 			'仕入先名称, varchar(50)
                    Call xParameterList.AddNumeric(xMeisaiResult.RecordTbl(X_CON_TENPO_CODE, xIdx1), 4, 0) 				'店舗CD, numeric(4, 0)
                    Call xParameterList.AddVarchar(xMeisaiResult.RecordTbl(X_CON_TENPO_NAME, xIdx1), 50) 				'店舗名称, varchar(50)
                    Call xParameterList.AddVarchar(xMeisaiResult.RecordTbl(X_CON_HACCHU_DAY, xIdx1), 10) 				'発注日, varchar(10)
                    Call xParameterList.AddVarchar(xMeisaiResult.RecordTbl(X_CON_NOUHIN_DAY, xIdx1), 10) 				'納品日, varchar(10)
                    Call xParameterList.AddNumeric(xMeisaiResult.RecordTbl(X_CON_RENBAN_NO, xIdx1), 12, 0) 				'連番No, numeric(12, 0)
                    Call xParameterList.AddNumeric(xMeisaiResult.RecordTbl(X_CON_HACCHUSHO_NOUHINSYO_NO, xIdx1), 12, 0) '発注書兼納品書番号, numeric(12, 0)
                    Call xParameterList.AddVarchar(xMeisaiResult.RecordTbl(X_CON_BIKOU, xIdx1), 100) 				    '備考, numeric(100)
                    Call xParameterList.AddVarchar(xMeisaiResult.RecordTbl(X_CON_HACCHUSHA, xIdx1), 40) 				'発注者, varchar(40)
                    Call xParameterList.AddVarchar(xMeisaiResult.RecordTbl(X_CON_SEKININSHA, xIdx1), 40)				'責任者, varchar(40)
                    Call xParameterList.AddNumeric(xMeisaiResult.RecordTbl(X_CON_SUM_MONEY, xIdx1), 12, 0) 				'合計金額, numeric(12, 0)
                    Call xParameterList.AddVarchar(xMeisaiResult.RecordTbl(X_CON_NOUHIN_DATE_COMMENT, xIdx1), 50)       '納品日時ｺﾒﾝﾄ, varchar(50)
                    Call xParameterList.AddVarchar(xMeisaiResult.RecordTbl(X_CON_SHIHARAI_KIJITSU_COMMENT, xIdx1), 100) '支払期日ｺﾒﾝﾄ, varchar(100)
                    Call xParameterList.AddVarchar(xMeisaiResult.RecordTbl(X_CON_SHIHARAI_HOUHOU_COMMENT, xIdx1), 100) 	'支払方法ｺﾒﾝﾄ, varchar(100)
                    Call xParameterList.AddVarchar(xMeisaiResult.RecordTbl(X_CON_CHUUKI_COMMENT_1, xIdx1), 100) 		'注記ｺﾒﾝﾄ1, varchar(100)
                    Call xParameterList.AddVarchar(xMeisaiResult.RecordTbl(X_CON_CHUUKI_COMMENT_2, xIdx1), 100) 		'注記ｺﾒﾝﾄ2, varchar(100)
                    Call xParameterList.AddVarchar(xMeisaiResult.RecordTbl(X_CON_KIGYO_NAME_COMMENT, xIdx1), 20)		'受領検品企業名ｺﾒﾝﾄ, varchar(20)
                    Call xParameterList.AddVarchar(xMeisaiResult.RecordTbl(X_CON_KAIRANJUN_COMMENT, xIdx1), 50) 		'回覧順ｺﾒﾝﾄ, varchar(50)
                    Call xParameterList.AddVarchar(xMeisaiResult.RecordTbl(X_CON_KAIRANJUN_COMMENT_HIKAE, xIdx1), 50) 	'回覧順控ｺﾒﾝﾄ, varchar(50)
                    Call xParameterList.AddVarchar(xMeisaiResult.RecordTbl(X_CON_PDF_HOKAN_COMMENT, xIdx1), 100) 		'帳表保管ｺﾒﾝﾄ, varchar(100)
                    Call xParameterList.AddVarchar(xMeisaiResult.RecordTbl(X_CON_ZEIRITSU_COMMENT, xIdx1), 100) 		'税率注釈ｺﾒﾝﾄ, varchar(100)

                    'INSERT実行
                    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_Blank_Line(kensakuAjax_preview.asp)")
                    Select Case xDBResult.Code
                    Case SQL_SUCCESS
                    Case Else
                        'SQL_NG
                        afInsertWork_Blank_Line = False
                        If xDBResult.IsSystemRetryPossible() Then
                            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
                        Else
                            aplngResultCode = G_CON_RESULT_CODE_NG
                        End If
                        Exit Function 
                    End Select
    
                    xParameterList.Clear()
                Next
            End If
        Next
    End If

    Set xParameterList = Nothing

    afInsertWork_Blank_Line = True
End Function

Function afUpdateWork_Page()
'************************************************************************
'*  関数名      : Function afUpdateWork_Page()
'*  機能概要    : ページ更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
'*              : Rev 17.10.20 【保守対応】複数の発注者が存在する場合の伝票不具合修正（help-1711） by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afUpdateWork_Page = False
    Set xParameterList = New ParameterList

    xSql = xSql & " UPDATE SVJ_発注書兼納品書 "
    xSql = xSql & " SET "
    xSql = xSql & "   ページ番号 = TMP_発注書兼納品書.ページ番号 "
    xSql = xSql & "   , ページ行番号 = TMP_発注書兼納品書.ページ行番号 "
    xSql = xSql & " FROM ( "
    xSql = xSql & "     SELECT "
    xSql = xSql & "       SESSIONID "
    xSql = xSql & "       , [作成日時] "
    xSql = xSql & "       , [サーバー名] "
    xSql = xSql & "       , [企業CD] "
    xSql = xSql & "       , [仕入先CD] "
    xSql = xSql & "       , [店舗CD] "
    xSql = xSql & "       , [納品日] "
    xSql = xSql & "       , [連番No] "
    xSql = xSql & "       , [発注書兼納品書番号] "
    xSql = xSql & "       , [発注者] "
    xSql = xSql & "       , [責任者] "
    xSql = xSql & "       , [備考] "
    xSql = xSql & "       , [明細行番号] "
    xSql = xSql & "       , 総行番号 "
    xSql = xSql & "       , ((総行番号 - 1) % " & P_CON_MAX_PDF_LINE_NUMBER & ") + 1 AS ページ行番号 "
    xSql = xSql & "       , ((総行番号 - 1) / " & P_CON_MAX_PDF_LINE_NUMBER & ") + 1 AS ページ番号 "
    xSql = xSql & "     FROM ( "
    xSql = xSql & "         SELECT "
    xSql = xSql & "           * "
    xSql = xSql & "           , ROW_NUMBER() OVER ( "
    xSql = xSql & "             ORDER BY "
    xSql = xSql & "               企業CD "
    xSql = xSql & "               , 店舗CD "
    xSql = xSql & "               , 仕入先CD "
    xSql = xSql & "               , 納品日 "
    xSql = xSql & "               , CASE "
    xSql = xSql & "                 WHEN CONVERT(decimal, 発注書兼納品書番号) = 0 "
    xSql = xSql & "                 THEN " & P_CON_CONTROL_NUMBER
    xSql = xSql & "                 ELSE 発注書兼納品書番号 "
    xSql = xSql & "                 END "
    xSql = xSql & "               , 発注者 "
    xSql = xSql & "               , 責任者 "
    xSql = xSql & "               , CASE WHEN IsNumeric(備考) = 1 AND LEN(備考) <= 12 AND 備考 >= '0' THEN CASE "
    xSql = xSql & "                 WHEN CONVERT(decimal, 備考) = 0 "
    xSql = xSql & "                 THEN " & P_CON_CONTROL_NUMBER
    xSql = xSql & "                 ELSE CONVERT(decimal, 備考) "
    xSql = xSql & "                 END "
    xSql = xSql & "                 ELSE " & P_CON_CONTROL_NUMBER
    xSql = xSql & "                 END "
    
    xSql = xSql & "               , CASE WHEN 企業食材CD = '' THEN '" & P_CON_CONTROL_SENTENCE & "' ELSE 企業食材CD END " '空行を検索行より後にもっていきたいため
    xSql = xSql & "               , 企業伝票番号 "
    xSql = xSql & "               , 実施日 "
    xSql = xSql & "               , 提供時間CD "
    xSql = xSql & "               , 食種名 "
    xSql = xSql & "               , 料理名 "
    xSql = xSql & "           ) AS 総行番号 "
    xSql = xSql & "         FROM SVJ_発注書兼納品書 WITH(NOLOCK) "
    xSql = xSql & "         WHERE "
    xSql = xSql & "             SESSIONID = ? "
    xSql = xSql & "             And 作成日時 = ? "
    xSql = xSql & "             And サーバー名 = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate_PDF, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    xSql = xSql & "       ) 発注書兼納品書_総行番号 "
    xSql = xSql & "   ) TMP_発注書兼納品書 "
    xSql = xSql & " WHERE "
    xSql = xSql & "   SVJ_発注書兼納品書.SESSIONID = TMP_発注書兼納品書.SESSIONID "
    xSql = xSql & "   And SVJ_発注書兼納品書.[作成日時] = TMP_発注書兼納品書.作成日時 "
    xSql = xSql & "   And SVJ_発注書兼納品書.[サーバー名] = TMP_発注書兼納品書.サーバー名 "
    xSql = xSql & "   And SVJ_発注書兼納品書.[企業CD] = TMP_発注書兼納品書.企業CD "
    xSql = xSql & "   And SVJ_発注書兼納品書.[仕入先CD] = TMP_発注書兼納品書.仕入先CD "
    xSql = xSql & "   And SVJ_発注書兼納品書.[店舗CD] = TMP_発注書兼納品書.店舗CD "
    xSql = xSql & "   And SVJ_発注書兼納品書.[納品日] = TMP_発注書兼納品書.納品日 "
    xSql = xSql & "   And SVJ_発注書兼納品書.[連番No] = TMP_発注書兼納品書.連番No "
    xSql = xSql & "   And SVJ_発注書兼納品書.[発注書兼納品書番号] = TMP_発注書兼納品書.発注書兼納品書番号 "
    xSql = xSql & "   And SVJ_発注書兼納品書.[発注者] = TMP_発注書兼納品書.発注者 "
    xSql = xSql & "   And SVJ_発注書兼納品書.[責任者] = TMP_発注書兼納品書.責任者 "
    xSql = xSql & "   And SVJ_発注書兼納品書.[備考] = TMP_発注書兼納品書.備考 "
    xSql = xSql & "   And SVJ_発注書兼納品書.[明細行番号] = TMP_発注書兼納品書.明細行番号 "

    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_Page(kensakuAjax_preview.asp)")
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

    afUpdateWork_Page = True
End Function

Function afUpdateWork_Sum_Money_Flg()
'************************************************************************
'*  関数名      : Function afUpdateWork_Sum_Money_Flg()
'*  機能概要    : 合計金額表示フラグ更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
'*              : Rev 17.10.20 【保守対応】複数の発注者が存在する場合の伝票不具合修正（help-1711） by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afUpdateWork_Sum_Money_Flg = False
    Set xParameterList = New ParameterList

    xSql = xSql & " UPDATE SVJ_発注書兼納品書 "
    xSql = xSql & " SET "
    xSql = xSql & "   合計金額表示ﾌﾗｸﾞ = 1 "
    xSql = xSql & " FROM ( "
    xSql = xSql & "     SELECT "
    xSql = xSql & "         SESSIONID "
    xSql = xSql & "       , 作成日時 "
    xSql = xSql & "       , サーバー名 "
    xSql = xSql & "       , 企業CD "
    xSql = xSql & "       , 仕入先CD "
    xSql = xSql & "       , 店舗CD "
    xSql = xSql & "       , 納品日 "
    xSql = xSql & "       , 発注書兼納品書番号 "
    xSql = xSql & "       , 発注者 "
    xSql = xSql & "       , 責任者 "
    xSql = xSql & "       , 備考 "
    xSql = xSql & "       , MAX(ページ番号) AS ページ番号 "
    xSql = xSql & "     FROM SVJ_発注書兼納品書 WITH(NOLOCK) "
    xSql = xSql & "     WHERE "
    xSql = xSql & "         SESSIONID = ? "
    xSql = xSql & "         And 作成日時 = ? "
    xSql = xSql & "         And サーバー名 = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate_PDF, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    xSql = xSql & "     GROUP BY "
    xSql = xSql & "         SESSIONID "
    xSql = xSql & "       , 作成日時 "
    xSql = xSql & "       , サーバー名 "
    xSql = xSql & "       , 企業CD "
    xSql = xSql & "       , 仕入先CD "
    xSql = xSql & "       , 店舗CD "
    xSql = xSql & "       , 納品日 "
    xSql = xSql & "       , 発注書兼納品書番号 "
    xSql = xSql & "       , 発注者 "
    xSql = xSql & "       , 責任者 "
    xSql = xSql & "       , 備考 "
    xSql = xSql & "   ) TMP_発注書兼納品書 "
    xSql = xSql & " WHERE "
    xSql = xSql & "   SVJ_発注書兼納品書.SESSIONID = TMP_発注書兼納品書.SESSIONID "
    xSql = xSql & "   And SVJ_発注書兼納品書.[作成日時] = TMP_発注書兼納品書.作成日時 "
    xSql = xSql & "   And SVJ_発注書兼納品書.[サーバー名] = TMP_発注書兼納品書.サーバー名 "
    xSql = xSql & "   And SVJ_発注書兼納品書.[企業CD] = TMP_発注書兼納品書.企業CD "
    xSql = xSql & "   And SVJ_発注書兼納品書.[仕入先CD] = TMP_発注書兼納品書.仕入先CD "
    xSql = xSql & "   And SVJ_発注書兼納品書.[店舗CD] = TMP_発注書兼納品書.店舗CD "
    xSql = xSql & "   And SVJ_発注書兼納品書.[納品日] = TMP_発注書兼納品書.納品日 "
    xSql = xSql & "   And SVJ_発注書兼納品書.[発注書兼納品書番号] = TMP_発注書兼納品書.発注書兼納品書番号 "
    xSql = xSql & "   And SVJ_発注書兼納品書.[備考] = TMP_発注書兼納品書.備考 "
    xSql = xSql & "   And SVJ_発注書兼納品書.[ページ番号] = TMP_発注書兼納品書.ページ番号 "

    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_Sum_Money_Flg(kensakuAjax_preview.asp)")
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

    afUpdateWork_Sum_Money_Flg = True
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
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
'************************************************************************
    Dim xSql
    xSql = ""
    Select Case apstrPdfType
    Case P_CON_PDF_TYPE_PREVIEW1, P_CON_PDF_TYPE_PREVIEW2
        xSql = xSql & "SELECT"
        xSql = xSql & " *"
        xSql = xSql & " FROM [SVJ_発注書兼納品書] WITH(NOLOCK)"
        xSql = xSql & " WHERE [SESSIONID] = '" & Session.SessionID & "'"
        xSql = xSql & " AND [作成日時] = '" & apstrWorkCreateDate_PDF & "'"
        xSql = xSql & " AND [サーバー名] = '" & apstrServerName & "'"
        xSql = xSql & " ORDER BY"
        xSql = xSql & "   ページ番号 "
        xSql = xSql & "   , ページ行番号 "
    End Select
    
    afGetSQL_ForPDF = xSql
    
End Function



Function afUpdateUpdateDate()
'************************************************************************
'*  関数名      : Function afUpdateUpdateDate()
'*  機能概要    : 更新日付更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afUpdateUpdateDate = False
    Set xParameterList = New ParameterList
    
    xSql = ""
    xSql = xSql & " UPDATE S_入出荷予定伝票HF "
    xSql = xSql & " SET "
    xSql = xSql & "   S_入出荷予定伝票HF.伝票発行区分 = 1 "
    xSql = xSql & "   , S_入出荷予定伝票HF.ﾕｰｻﾞID = ? "
    xSql = xSql & "   , S_入出荷予定伝票HF.更新日付 = ? "
    xSql = xSql & " WHERE "
    xSql = xSql & "   S_入出荷予定伝票HF.伝票発行区分 = 0 "
    xSql = xSql & "   AND EXISTS ( "
    xSql = xSql & "     SELECT "
    xSql = xSql & "       'X ' "
    xSql = xSql & "     FROM SVJ_発注書兼納品書 WITH(NOLOCK) "
    xSql = xSql & "     WHERE "
    xSql = xSql & "       SVJ_発注書兼納品書.企業CD = S_入出荷予定伝票HF.企業CD "
    xSql = xSql & "       AND SVJ_発注書兼納品書.企業伝票番号 = S_入出荷予定伝票HF.企業伝票番号 "
    xSql = xSql & "       AND SVJ_発注書兼納品書.SESSIONID = ? "
    xSql = xSql & "       AND SVJ_発注書兼納品書.作成日時 = ? "
    xSql = xSql & "       AND SVJ_発注書兼納品書.サーバー名 = ? "
    xSql = xSql & "   ) "
    Call xParameterList.AddVarchar(apstrLogonUserId, 19)    'ﾕｰｻﾞID, varchar(8)
    Call xParameterList.AddVarchar(cfSetDatetime(), 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate_PDF, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateUpdateDate(kensakuAjax_preview.asp)")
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
    xSql = ""
    xSql = xSql & " UPDATE S_売上伝票HF "
    xSql = xSql & " SET "
    xSql = xSql & "   S_売上伝票HF.伝票発行区分 = 1 "
    xSql = xSql & "   , S_売上伝票HF.ﾕｰｻﾞID = ? "
    xSql = xSql & "   , S_売上伝票HF.更新日付 = ? "
    xSql = xSql & " WHERE "
    xSql = xSql & "   S_売上伝票HF.伝票発行区分 = 0 "
    xSql = xSql & "   AND EXISTS ( "
    xSql = xSql & "     SELECT "
    xSql = xSql & "       'X ' "
    xSql = xSql & "     FROM SVJ_発注書兼納品書 WITH(NOLOCK) "
    xSql = xSql & "     WHERE "
    xSql = xSql & "       SVJ_発注書兼納品書.企業CD = S_売上伝票HF.企業CD "
    xSql = xSql & "       AND SVJ_発注書兼納品書.企業伝票番号 = S_売上伝票HF.企業伝票番号 "
    xSql = xSql & "       AND SVJ_発注書兼納品書.SESSIONID = ? "
    xSql = xSql & "       AND SVJ_発注書兼納品書.作成日時 = ? "
    xSql = xSql & "       AND SVJ_発注書兼納品書.サーバー名 = ? "
    xSql = xSql & "   ) "
    
    Call xParameterList.AddVarchar(apstrLogonUserId, 19)    'ﾕｰｻﾞID, varchar(8)
    Call xParameterList.AddVarchar(cfSetDatetime(), 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate_PDF, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateUpdateDate(kensakuAjax_preview.asp)")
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
    xSql = ""
    xSql = xSql & " UPDATE S_仕入伝票HF "
    xSql = xSql & " SET "
    xSql = xSql & "   S_仕入伝票HF.伝票発行区分 = 1 "
    xSql = xSql & "   , S_仕入伝票HF.ﾕｰｻﾞID = ? "
    xSql = xSql & "   , S_仕入伝票HF.更新日付 = ? "
    xSql = xSql & " WHERE "
    xSql = xSql & "   S_仕入伝票HF.伝票発行区分 = 0 "
    xSql = xSql & "   AND EXISTS ( "
    xSql = xSql & "     SELECT "
    xSql = xSql & "       'X' "
    xSql = xSql & "     FROM SVJ_発注書兼納品書 WITH(NOLOCK) "
    xSql = xSql & "     WHERE "
    xSql = xSql & "       SVJ_発注書兼納品書.企業CD = S_仕入伝票HF.企業CD "
    xSql = xSql & "       AND SVJ_発注書兼納品書.企業伝票番号 = S_仕入伝票HF.企業伝票番号 "
    xSql = xSql & "       AND SVJ_発注書兼納品書.SESSIONID = ? "
    xSql = xSql & "       AND SVJ_発注書兼納品書.作成日時 = ? "
    xSql = xSql & "       AND SVJ_発注書兼納品書.サーバー名 = ? "
    xSql = xSql & "   ) "
    
    
    Call xParameterList.AddVarchar(apstrLogonUserId, 19)    'ﾕｰｻﾞID, varchar(8)
    Call xParameterList.AddVarchar(cfSetDatetime(), 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate_PDF, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateUpdateDate(kensakuAjax_preview.asp)")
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


    afUpdateUpdateDate = True
End Function

Sub asCreateJSON_Preview()
'************************************************************************
'*  関数名      : Sub asCreateJSON_Preview()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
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
