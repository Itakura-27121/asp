<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspとsvfAccessor.aspとformat.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tsr140/include_ajax.asp"-->
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"--> <% 'SVF帳票操作クラスファイル %>
<!--#INCLUDE FILE="../../../food/common/format.asp"-->      <% 'svfAccessor.asp内で必須 %>
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_preview.asp
'*  機能概要    : 帳票出力処理時のajax処理
'*  備考        : このサンプルでは２つの帳票を１つのASPにまとめているが、
'*              : 帳票ごとにASPを分割してもよい。
'*  更新履歴    : Rev 16.8.25 新規作成 by 吉村み
'*              : Rev 19.7.18  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 20.4.16  No.90 【外食企業側】納品明細書の4伝票出力（s-1036） by 廣瀬
'*              : Rev 23.4.12  V2A9-453 納品明細書の保持期間の延長対応（s-1207） by 吉田
'*              : Rev 24.10.31 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257） by 山下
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
    agstrLogName                     = apRequestDataMap.GetStr("strLogName")
    apstrPdfType                     = apRequestDataMap.GetStr("strPdfType")
    apstrDenpyoBangouFrom            = apRequestDataMap.GetStr("strDenpyoBangouFrom")
    apstrDenpyoBangouTo              = apRequestDataMap.GetStr("strDenpyoBangouTo")
    apstrDenpyoBangou                = apRequestDataMap.GetStr("strDenpyoBangou")
    aplngDenpyoBangou                = apRequestDataMap.GetLng("lngDenpyoBangou", G_CON_SHITEI_METHOD_VALUE)
    apdateSeisanShiireFrom           = apRequestDataMap.GetStr("dateSeisanShiireFrom")
    apdateSeisanShiireTo             = apRequestDataMap.GetStr("dateSeisanShiireTo")
    aplngDisplayCount                = apRequestDataMap.GetLng("lngDisplayCount", P_CON_MAX_COUNT_DEFAULT)
    apDenpyoKubun                    = apRequestDataMap.GetStr("DenpyoKubun")
    aplngTenpo                       = apRequestDataMap.GetStr("lngTenpo")
    apstrTenpoName                   = apRequestDataMap.GetStr("selTenpoName")
    aplngShiiresaki                  = apRequestDataMap.GetStr("lngShiiresaki")
    apstrShiiresakiName              = apRequestDataMap.GetStr("selShiiresakiName")
    apMeishoShubetu                  = apRequestDataMap.GetLng("MeishoShubetu",P_CON_SEISIKI_MEISHO)
    apDenpyoHakkou                   = apRequestDataMap.GetStr("DenpyoHakkou")
    apstrShiireKingakuFrom           = apRequestDataMap.GetStr("strShiireKingakuFrom")
    apstrShiireKingakuTo             = apRequestDataMap.GetStr("strShiireKingakuTo")
    apstrPdfName(0)                  = ""
    apstrPdfName(1)                  = ""
    apstrPdfName(2)                  = ""
    apstrWorkCreateDate              = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    aplngResultCode                  = G_CON_RESULT_CODE_SUCCESSFUL
    apstrSourceId                    = apRequestDataMap.GetStrNullToDefault("strSourceId","")
    apstrSelectFlgList               = apRequestDataMap.GetStr("strSelectFlgList")
    apstrNotSelectFlgList            = apRequestDataMap.GetStr("strNotSelectFlgList")
    aphid1DenpyoHyoji                = apRequestDataMap.GetStr("hid1DenpyoHyoji")
    apstrSelectTableKubunList        = apRequestDataMap.GetStr("strSelectTableKubunList")
    apstrNotSelectTableKubunList     = apRequestDataMap.GetStr("strNotSelectTableKubunList")
    apstrReducedTaxStartDate         = apRequestDataMap.GetStr("strReducedTaxStartDate")
    apstrIsDensiChoboNouhin          = apRequestDataMap.GetStr("strIsDensiChoboNouhin")
    aplngOutputMethod                = apRequestDataMap.GetLng("OutputMethod", P_CON_OUTPUT_METHOD_TANPYO)
    aplngOutputCondition_Subjects    = apRequestDataMap.GetLng("OutputCondition_" & P_CON_OUTPUT_CONDITION_SUBJECTS, False)
    aplngOutputCondition_Total       = apRequestDataMap.GetLng("OutputCondition_" & P_CON_OUTPUT_CONDITION_TOTAL, False)
    aplngAhead                       = apRequestDataMap.GetLng("Ahead", P_CON_AHEAD_EVERY)
    aplngOutputTarget_Report         = apRequestDataMap.GetLng("OutputTarget_" & P_CON_OUTPUT_TARGET_REPORT, True)
    aplngOutputTarget_Ahead          = apRequestDataMap.GetLng("OutputTarget_" & P_CON_OUTPUT_TARGET_AHEAD, True)
    apstrProgramKey                  = apRequestDataMap.GetStr("strProgramKey")
    Call csCollectOperationLog("帳票出力")
    Call csWriteDebugLog("(kensakuAjax_preview.asp)", "apstrPdfType＝【" & apstrPdfType & "】")
    
    '仕入日設定
    If apstrSourceId = "" Then
	    If apRequestDataMap.GetStr("hid1DenpyoHyoji") <> "" Or apRequestDataMap.GetStr("hidDenpyoNum") <> "" Then
            '１伝票出力の場合、どちらか判断つかないので、新旧フォーマット対象
            aplngShiirebiSearchMode = P_CON_SHIIREBI_SEARCH_MODE_BOTH
	    ElseIf apdateSeisanShiireTo <= cfFormatDateYMD(DateAdd("m", -1, apstrReducedTaxStartDate)) Then
            '検索条件：日付Toが「軽減税率開始日の一月前」より前の場合、新フォーマットを使用する可能性はないので。旧フォーマットのみ対象
            aplngShiirebiSearchMode = P_CON_SHIIREBI_SEARCH_MODE_BEFORE_REDUCE
        ElseIf apdateSeisanShiireFrom >= cfFormatDateYMD(DateAdd("m", +1, apstrReducedTaxStartDate)) Then
            '検索条件：日付Fromが「軽減税率開始日の一月後」より後の場合、旧フォーマットを使用する可能性はないので。新フォーマットのみ対象
            aplngShiirebiSearchMode = P_CON_SHIIREBI_SEARCH_MODE_AFTER_REDUCE
        Else
            'それ以外の場合、[M_企業仕入先]の設定によっては、軽減税率開始日月度開始日を跨いでいる可能性があるので。新旧フォーマット対象
            aplngShiirebiSearchMode = P_CON_SHIIREBI_SEARCH_MODE_BOTH
        End If
    Else
        aplngShiirebiSearchMode          = apRequestDataMap.GetStr("lngShiirebiSearchMode")
    End If
    
    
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
'*  更新履歴    : Rev 16.8.25 新規作成 by 吉村み
'*              : Rev 19.7.18  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 20.4.16  No.90 【外食企業側】納品明細書の4伝票出力（s-1036） by 廣瀬
'*              : Rev 23.4.12  V2A9-453 納品明細書の保持期間の延長対応（s-1207） by 吉田
'*              : Rev 24.10.31 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257） by 山下
'************************************************************************

    Dim xSql(2)
    Dim xDBResult
    Dim xWhichRpt
    Dim xobjSvfAccessor
    Dim xParameterList
    
    Set xParameterList = New ParameterList

    If Trim(Session("ComType")) <> CON_ASPIT Then
        '管理者以外ログインの場合
        If apstrSourceId = "" Then
            'イベント起動元IDが空の場合
            If Not afGetLimitDate() Then
                '参照日取得
                Exit Sub
            End If
    
            If apRequestDataMap.GetStr("hid1DenpyoHyoji") = "" Then
                '「１伝票を表示する」押下以外の場合
                If apstrLimitDate <> "" Then
                    '参照日付が空の場合、処理を行わない
                    If DateDiff("d", apstrLimitDate, apdateSeisanShiireFrom) < 0 Then
                        '参照期間外の判定
                        aplngResultCode = P_CON_RESULT_CODE_SANSHOUKIKAN_GAI
                        Exit Sub
                    End If
                End If
            End If
        End If
    End If

    '情報のセット(ループ数など)
    Call asSetShiireSearchInfo()

    If apstrSourceId = "" Then
        '--------------------------------------------------------
        ' ワークテーブル内のデータ事前削除
        '--------------------------------------------------------
        If Not afDeleteWork_MeisaiSearch() Then
            Exit Sub
        End If
        
        '--------------------------------------------------------
        ' 検索結果を全てワークテーブルに登録
        '--------------------------------------------------------
        If aplngOutputMethod = P_CON_OUTPUT_METHOD_TANPYO Then
            ' S_電子帳簿データ_納品明細書_企業から伝票データ取得
            If Not afInsertWork_MeisaiSearch_DeshiChobo() Then
                Exit Sub
            End If
            ' S_仕入伝票から伝票データ取得
            If Not afInsertWork_MeisaiSearch() Then
                Exit Sub
            End If
        Else
            ' S_電子帳簿データ_納品明細書_企業から伝票データ取得
            If Not afInsertWork4Denpyo_MeisaiSearch_DeshiChobo() Then
                Exit Sub
            End If
            ' S_仕入伝票から伝票データ取得
            If Not afInsertWork4Denpyo_MeisaiSearch() Then
                Exit Sub
            End If
        End If
        
        '情報のセット(ループ数など)
        Call asSetShiireSearchInfo()

        If aplngShiirebiSearchMode <> P_CON_SHIIREBI_SEARCH_MODE_BEFORE_REDUCE Then
            '伝票別税種別合計情報の取得
            Dim xSumInfo
            If Not afSelectDenpyoSumInfo(xSumInfo) Then
                Exit Sub
            End If
    
            '伝票別税種別合計情報ごとにワークを更新
            If  Not IsEmpty(xSumInfo) Then
                If Not afUpdateDenpyoSumData(xSumInfo) Then
                    Exit Sub
                End If
            End If
        End If
    Else
        If Not afUpdateWork_Input(0,apstrNotSelectFlgList, apstrNotSelectTableKubunList) Then
            Exit Sub
        End If
        If Not afUpdateWork_Input(1,apstrSelectFlgList, apstrSelectTableKubunList) Then
            Exit Sub
        End If
    End If    
    
    '一覧出力時、ワークテーブルに各種合計データを登録
    If aplngOutputMethod = P_CON_OUTPUT_METHOD_ICHIRAN Then
        If Not afInsertWork4Denpyo_Preview() Then
            Exit Sub
        End If
    End If

    Dim xTargetTable
    Dim xTable
    For xTargetTable = apPdfOutputLoopFrom To apPdfOutputLoopTo
    
        xTable = afGetShoriTargetTableName(xTargetTable)
        '--------------------------------------------------------
        ' ワーク抽出ＳＱＬ構築
        ' 【注意】
        '   ワーク抽出SQLはSVFに渡すため、パラメータ化クエリを使わない。
        '   また、SQLが長すぎるとエラーとなるため"*"を活用すること。
        '--------------------------------------------------------
        If xTargetTable = P_CON_SHORI_TARGET_TABLE_4DENPYO Then
            xSql(xTargetTable - 1) = afGetSQL_ForPDF_4Denpyo()
        Else
            xSql(xTargetTable - 1) = afGetSQL_ForPDF(xTable)
        End If

        '--------------------------------------------------------
        ' データ存在チェック
        '--------------------------------------------------------
        Set xDBResult = cfIsExistData(xSql(xTargetTable - 1), Nothing, "asAjaxMain(kensakuAjax_preview.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS
        Case SQL_DATA_NONE
            Call asSetShiirebiSearchMode(xTargetTable) '再セット
            If aplngShiirebiSearchMode = P_CON_SHIIREBI_SEARCH_MODE_NONE Then
                '存在しなければ、データ無しエラー
                aplngResultCode = G_CON_RESULT_CODE_NO_DATA
                Exit Sub
            End If
    
            '情報のセット(ループ数など)
            Call asSetShiireSearchInfo()
        Case Else
            'SQL_NG
            If xDBResult.IsSystemRetryPossible() Then
                aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                aplngResultCode = G_CON_RESULT_CODE_NG
            End If
            Exit Sub
        End Select
    Next

    For xTargetTable = apPdfOutputLoopFrom To apPdfOutputLoopTo
        Dim xSvfAddName
        Select Case xTargetTable
        Case P_CON_SHORI_TARGET_TABLE_BEFORE_REDUCE
            xSvfAddName = ""
        Case P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE
            xSvfAddName = "k"
        Case P_CON_SHORI_TARGET_TABLE_4DENPYO
            xSvfAddName = "k_1"
        End Select

        '--------------------------------------------------------
        ' 帳票出力処理実行
        '--------------------------------------------------------
        Set xobjSvfAccessor = New SvfAccessor
        xobjSvfAccessor.pLayoutFileName = apstrPdfType & xSvfAddName & ".xml"
        xobjSvfAccessor.pSql = xSql(xTargetTable - 1)
        xobjSvfAccessor.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")

        apstrPdfName(xTargetTable - 1) = xobjSvfAccessor.Execute()
        xWhichRpt = CLng(Request.QueryString("cboReport"))
        Call csWriteDebugLog("asAjaxMain(kensakuAjax_preview.asp)", "apstrPdfName=" & apstrPdfName(xTargetTable - 1) & ",xWhichRpt=" & xWhichRpt)
        Set xobjSvfAccessor = Nothing
    
        '電子帳簿保存
        If apstrIsDensiChoboNouhin Then
            ' 納品明細書の電子帳簿保存を利用する企業の場合
            Dim xSubQuery
            xTable = afGetShoriTargetTableName(xTargetTable)
            '--------------------------------------------------------
            ' PS_電子帳簿データ_納品明細書_企業 呼び出し
            ' ・伝票実績データを電子帳簿データに保存
            '--------------------------------------------------------
            If xTargetTable = P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE Or xTargetTable = P_CON_SHORI_TARGET_TABLE_4DENPYO Then
                ' サブクエリを作成
                xSubQuery = afGetSubQuery_ForPrc(xTable)
                ' ストアドプロシージャ実行
                If Not afExecProcedure(xSubQuery) Then
                    Exit Sub
                End If
            End If
        End If

    Next
    
    If apstrPdfName(0) = "" And apstrPdfName(1) = "" And apstrPdfName(2) = "" Then
        '出力エラー
        aplngResultCode = G_CON_RESULT_CODE_REPORT_SERVER_ERROR
        Call csInsErrRepLog(err.Description,err.number)
        Call csInsErrLog(1,err.Description)
        Exit Sub
    Else
        '正常終了
        '仕入伝票更新
        If Not afUpdateDenpyoHakkoKubun_Preview() Then
            Exit Sub
        End If
    End If
    
End Sub

Function afGetSQL_ForPDF(ByVal vTableName)
'************************************************************************
'*  関数名      : Function afGetSQL_ForPDF()
'*  機能概要    : ワーク抽出ＳＱＬ構築
'*  引数        : vTableName : 取得対象テーブル名
'*  戻り値      : ワーク抽出ＳＱＬ
'*  備考        : ワーク抽出SQLはSVFに渡すため、パラメータ化クエリを使わない。
'*              : また、SQLが長すぎるとエラーとなるため"*"を活用すること。
'*              : ※"sample_1"は長いが、動作確認した結果セーフ
'*  更新履歴    : Rev 16.8.25 新規作成 by 吉村み
'*              : Rev 19.7.18  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'************************************************************************
    Dim xSql
    xSql = ""

    xSql = xSql & "SELECT"
    xSql = xSql & " [SVS_納品明細書].*"
    xSql = xSql & " FROM [" & vTableName & "] AS SVS_納品明細書 WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = '" & Session.SessionID & "'"
    xSql = xSql & " AND [作成日時] = '" & apstrWorkCreateDate & "'"
    xSql = xSql & " AND [サーバー名] = '" & apstrServerName & "'"
    If apstrSourceId <> "" Then
        xSql = xSql & " AND [選択ﾌﾗｸﾞ] = 1"
    End If
    xSql = xSql & " ORDER BY"
    xSql = xSql & " [精算仕入日]"
    xSql = xSql & ",[伝票番号],行番号"

    afGetSQL_ForPDF = xSql
    
End Function

Function afGetSQL_ForPDF_4Denpyo()
'************************************************************************
'*  関数名      : Function afGetSQL_ForPDF_4Denpyo()
'*  機能概要    : ワーク抽出ＳＱＬ構築（4伝票用）
'*  引数        : vTableName : 取得対象テーブル名
'*  戻り値      : ワーク抽出ＳＱＬ
'*  備考        : ワーク抽出SQLはSVFに渡すため、パラメータ化クエリを使わない。
'*              : また、SQLが長すぎるとエラーとなるため"*"を活用すること。
'*  更新履歴    : Rev 20.4.16  No.90 【外食企業側】納品明細書の4伝票出力（s-1036） by 廣瀬
'************************************************************************
    Dim xSql
    xSql = ""

    xSql = xSql & "SELECT"
    xSql = xSql & " [SVS_納品明細書4伝票k].*"
    xSql = xSql & " ,CASE WHEN [表示ﾌﾗｸﾞ] IN (7, 0) THEN"
    xSql = xSql & "   CASE WHEN [税出力区分] = 1 THEN '【税抜合計金額:' + REPLACE(CONVERT(VARCHAR, CAST(合計欄_税抜合計 AS MONEY), 1),'.00','') + ' 消費税:' + REPLACE(CONVERT(VARCHAR, CAST(合計欄_消費税 AS MONEY), 1),'.00','') + ' 税込合計金額:' + REPLACE(CONVERT(VARCHAR, CAST(合計欄_税込合計 AS MONEY), 1),'.00','') + '】'"
    xSql = xSql & "    ELSE CASE WHEN [表示ﾌﾗｸﾞ] = 0 THEN '【' + [総計欄_総計] + '】'"
    xSql = xSql & "     ELSE '【' + [総計欄_旧税率] + [総計欄_軽減税率] + [総計欄_標準税率] + [総計欄_非課税] + [総計欄_総計] + '】'"
    xSql = xSql & "    END"
    xSql = xSql & "   END"
    xSql = xSql & "   ELSE ''"
    xSql = xSql & "  END AS [総計]"
    xSql = xSql & " FROM [SVS_納品明細書4伝票k] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = '" & Session.SessionID & "'"
    xSql = xSql & " AND [作成日時] = '" & apstrWorkCreateDate & "'"
    xSql = xSql & " AND [サーバー名] = '" & apstrServerName & "'"
    If apstrSourceId <> "" Then
        xSql = xSql & " AND [選択ﾌﾗｸﾞ] = 1"
    End If
    xSql = xSql & " ORDER BY"
    If aplngAhead = P_CON_AHEAD_EVERY Then
        xSql = xSql & " [企業CD]"
        xSql = xSql & ",[店舗CD]"
        xSql = xSql & ",[部門CD]"
        xSql = xSql & ",[仕入先CD]"
        xSql = xSql & ",[営業所CD]"
        xSql = xSql & ",[仕入日]"
        xSql = xSql & ",[精算仕入日]"
        xSql = xSql & ",[発注日]"
        xSql = xSql & ",[ﾍﾟｰｼﾞ数]"
        xSql = xSql & ",[控ﾌﾗｸﾞ]"
        xSql = xSql & ",[伝票番号]"
        xSql = xSql & ",[表示ﾌﾗｸﾞ]"
        xSql = xSql & ",[科目CD]"
    Else
        xSql = xSql & " [控ﾌﾗｸﾞ]"
        xSql = xSql & ",[企業CD]"
        xSql = xSql & ",[店舗CD]"
        xSql = xSql & ",[部門CD]"
        xSql = xSql & ",[仕入先CD]"
        xSql = xSql & ",[営業所CD]"
        xSql = xSql & ",[仕入日]"
        xSql = xSql & ",[精算仕入日]"
        xSql = xSql & ",[発注日]"
        xSql = xSql & ",[ﾍﾟｰｼﾞ数]"
        xSql = xSql & ",[伝票番号]"
        xSql = xSql & ",[表示ﾌﾗｸﾞ]"
        xSql = xSql & ",[科目CD]"
    End If

    afGetSQL_ForPDF_4Denpyo = xSql

End Function

Function afGetSubQuery_ForPrc(ByVal vTableName)
'************************************************************************
'*  関数名      : Function afGetSubQuery_ForPrc()
'*  機能概要    : サブクエリ構築
'*  引数        : vTableName : 取得対象テーブル名
'*  戻り値      : サブクエリ
'*  備考        : 
'*  更新履歴    : Rev 24.10.31 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257） by 山下
'************************************************************************
    Dim xSql

    xSql = ""
    xSql = xSql & " SELECT DISTINCT"
    xSql = xSql & "  企業CD"
    xSql = xSql & " ,伝票番号 AS 企業伝票番号"
    xSql = xSql & " ,作成日時"
    xSql = xSql & " FROM " & vTableName & " WITH(NOLOCK)"
    xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
    xSql = xSql & " AND 作成日時 = '" & apstrWorkCreateDate & "'"
    xSql = xSql & " AND サーバー名 = '" & apstrServerName & "'"
    If apstrSourceId <> "" Then
        xSql = xSql & " AND 選択ﾌﾗｸﾞ = 1"
    End If

    afGetSubQuery_ForPrc = xSql
    
End Function

Function afExecProcedure(ByVal vSubQuery)
'************************************************************************
'*  関数名      : Function afExecProcedure()
'*  機能概要    : PS_電子帳簿データ_納品明細書_企業を呼び出し
'*  引数        : vSubQuery : 取得伝票サブクエリ
'*  戻り値      : True:成功、False:失敗
'*  備考        : 
'*  更新履歴    : Rev 24.10.31 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257） by 山下
'************************************************************************
Dim apobjCommand
Dim xErrorCd
Dim apstrMessage
Dim xSysDate
Dim xStrMessage

    afExecProcedure = False

    xSysDate = cfSetdatetime()

    'ｵﾌﾞｼﾞｪｸﾄ生成
    Set apobjCommand = Server.CreateObject ("ADODB.Command")
    
    'S_電子帳簿データHF_納品明細書_企業・S_電子帳簿データMF_納品明細書_企業登録処理
    With apobjCommand
        'ｺﾈｸﾄ
        Set .ActiveConnection = objConn
        'TimeOut時間の設定
        .CommandTimeout = SQL_TIMEOUT
        'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
        .CommandType = 4
        'ｽﾄｱﾄﾞ名設定    
        .CommandText = "PS_電子帳簿データ_納品明細書_企業"
        'ﾊﾟﾗﾒｰﾀ設定
        .Parameters.Append .CreateParameter("R_value",3,4)                                '戻り値
        .Parameters.Append .CreateParameter("createDateTime",200,1,19,xSysDate)           '作成日時
        .Parameters.Append .CreateParameter("userID",200,1,8,apstrLogonUserId)            'ﾕｰｻﾞID
        .Parameters.Append .CreateParameter("subQuery",200,1,400,vSubQuery)               'サブクエリ
    
    xStrMessage = " '" &xSysDate & "'  '" & apstrLogonUserId & "'  '" & vSubQuery & "'"
    call csOutputLogTxt("PS_電子帳簿データ_納品明細書_企業",xStrMessage, "Debug","TSR140")
        '実行
        .Execute
        
        'ｴﾗｰｺｰﾄﾞｾｯﾄ
        If .Parameters("R_Value").Value = "" Then
            xErrorCd = 99
        Else
            xErrorCd = .Parameters("R_Value").Value
        End If
        If xErrorCd <> 0 Then
            If xErrorCd = 2 Then
                '更新チェックエラー
                aplngResultCode = P_CON_RESULT_CODE_PROCEDURE_UPDATE_ERROR
                call csOutputLogTxt("更新チェックエラー",xStrMessage, "ERROR","TSR140")
            Else 
                aplngResultCode = P_CON_RESULT_CODE_PROCEDURE_ERROR
                call csOutputLogTxt("プロシージャ実行エラー",xStrMessage, "ERROR","TSR140")
            End If
            Set apobjCommand = Nothing
            afExecProcedure = False
            Exit Function
        End If
        
    End With
    
    Set apobjCommand = Nothing
    
    afExecProcedure = True
    
End Function


Function afUpdateDenpyoHakkoKubun_Preview()
'************************************************************************
'*  関数名      : Function afUpdateDenpyoHakkoKubun_Preview()
'*  機能概要    : 実績ファイルの伝票発行区分を発行済みとして更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.8.25 新規作成 by 吉村み
'*              : Rev 19.7.18  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 24.10.31 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257） by 山下
'************************************************************************
    Dim xSql
    Dim xDBResult
    Dim xWhichRpt
    Dim xobjSvfAccessor
    Dim xParameterList
    Dim xTargetTable
    For xTargetTable = apPdfOutputLoopFrom To apPdfOutputLoopTo
    
        Dim xTable
        xTable = afGetShoriTargetTableName(xTargetTable)
    
        Set xParameterList = New ParameterList

        xSql = ""
        xSql = xSql & " UPDATE [S_仕入伝票HF] "
        xSql = xSql & " SET [伝票発行区分] = 1 "
        xSql = xSql & " FROM [" & xTable & "] AS SVS_納品明細書 WITH(NOLOCK) "
        xSql = xSql & " WHERE [SVS_納品明細書].[SESSIONID] = ? "
        xSql = xSql & " AND [SVS_納品明細書].[作成日時] = ? "
        xSql = xSql & " AND [SVS_納品明細書].[サーバー名] = ? "
        xSql = xSql & " AND [S_仕入伝票HF].[企業CD] = [SVS_納品明細書].[企業CD] "
        xSql = xSql & " AND [S_仕入伝票HF].[企業伝票番号] = [SVS_納品明細書].[伝票番号] "
        If apstrSourceId <> "" Then
            xSql = xSql & " AND [選択ﾌﾗｸﾞ] = 1 "
        End If
        Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
        Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)

        'UPDATE実行
        Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateDenpyoHakkoKubun_Preview(kensakuAjax_preview.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS
            afUpdateDenpyoHakkoKubun_Preview = True
        Case Else
            'SQL_NG
            afUpdateDenpyoHakkoKubun_Preview = False
            If xDBResult.IsSystemRetryPossible() Then
                aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                aplngResultCode = G_CON_RESULT_CODE_NG
            End If
            Set xParameterList = Nothing
            Exit Function
        End Select
        Set xParameterList = Nothing


        If apstrIsDensiChoboNouhin Then
            '電子帳簿データ更新
            Set xParameterList = New ParameterList
    
            xSql = ""
            xSql = xSql & " UPDATE [S_電子帳簿データHF_納品明細書_企業] "
            xSql = xSql & " SET [伝票発行区分] = 1 "
            xSql = xSql & " FROM [" & xTable & "] AS SVS_納品明細書 WITH(NOLOCK) "
            xSql = xSql & " WHERE [SVS_納品明細書].[SESSIONID] = ? "
            xSql = xSql & " AND [SVS_納品明細書].[作成日時] = ? "
            xSql = xSql & " AND [SVS_納品明細書].[サーバー名] = ? "
            xSql = xSql & " AND [S_電子帳簿データHF_納品明細書_企業].[企業CD] = [SVS_納品明細書].[企業CD] "
            xSql = xSql & " AND [S_電子帳簿データHF_納品明細書_企業].[企業伝票番号] = [SVS_納品明細書].[伝票番号] "
            If apstrSourceId <> "" Then
                xSql = xSql & " AND [選択ﾌﾗｸﾞ] = 1 "
            End If
            Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
            Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
            Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)If

            'UPDATE実行
            Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateDenpyoHakkoKubun_Preview(kensakuAjax_preview.asp)")
            Select Case xDBResult.Code
            Case SQL_SUCCESS
                afUpdateDenpyoHakkoKubun_Preview = True
            Case Else
                'SQL_NG
                afUpdateDenpyoHakkoKubun_Preview = False
                If xDBResult.IsSystemRetryPossible() Then
                    aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
                Else
                    aplngResultCode = G_CON_RESULT_CODE_NG
                End If
                Set xParameterList = Nothing
                Exit Function
            End Select
            Set xParameterList = Nothing
        End If
    Next
End Function

Sub asCreateJSON_Preview()
'************************************************************************
'*  関数名      : Sub asCreateJSON_Preview()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.8.25 新規作成 by 吉村み
'*              : Rev 19.7.18  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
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
    Case P_CON_RESULT_CODE_PROCEDURE_ERROR
        '"エラー: 現在アクセスが集中しているか、処理に時間がかかっている可能性があります。<br>大変申し訳ありませんが、 しばらく時間をあけてから再度実行してください。<br>※検索条件がある場合は項目を絞り込んでから再度実行してください。"
        xMessage = MSG_ERR001
    Case P_CON_RESULT_CODE_PROCEDURE_UPDATE_ERROR
        '"エラー: 他ユーザからの更新があったため出力できませんでした。<br>再度検索実行をお試しください。"
        xMessage = "他ユーザからの更新があったため出力できませんでした。<br>再度検索実行をお試しください。"
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        '"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
        xMessage = MSG_ERR001
    Case P_CON_RESULT_CODE_SANSHOUKIKAN_GAI
        '"参照期間外です。yyyy/mm/dd 以降のデータが参照可能です。"
        xMessage = "参照期間外です。<br>" & apstrLimitDate & "以降のデータが参照可能です。"
    Case Else
        '"サーバーエラーです。"
        xMessage = MSG_ERR057
    End Select
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    'TODO:増やす
%>
{
 "lngResultCode"    : <% cwStr(aplngResultCode) %>
,"strResultMessage" : "<% Response.Write xMessage %>"
,"strPdfType"       : "<% cwStr(apstrPdfType) %>"
,"strPdfName1"      : "<% cwStr(apstrPdfName(0)) %>"
,"strPdfName2"      : "<% cwStr(apstrPdfName(1)) %>"
,"strPdfName3"      : "<% cwStr(apstrPdfName(2)) %>"
}
<%
End Sub
%>
