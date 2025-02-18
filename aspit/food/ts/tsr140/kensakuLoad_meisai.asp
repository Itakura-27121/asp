<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tsr140/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_meisai.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.8.25 新規作成 by 吉村み
'*              : Rev 19.7.18  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 20.4.16  No.90 【外食企業側】納品明細書の4伝票出力（s-1036） by 廣瀬
'*              : Rev 23.4.12  V2A9-453 納品明細書の保持期間の延長対応（s-1207） by 吉田
'*              : Rev 24.10.31 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257） by 山下
'************************************************************************
    Const IDX_HAKKOU_KUBUN           = 0
    Const IDX_DENPYO_BANGOU          = 1
    Const IDX_DENPYO_KUBUN           = 2
    Const IDX_SEISAN_SHIIREBI        = 3
    Const IDX_TENPO_MEI              = 4
    Const IDX_BUMON_MEI              = 5
    Const IDX_SHIIRESAKI_MEI         = 6
    Const IDX_DENPYO_GOUKEI_KINGAKU  = 7
    Const IDX_SELECT_FLG             = 8
    Const IDX_TABLE_KUBUN            = 9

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
    apblnIsError                     = apRequestDataMap.GetBool("blnIsError")
    apstrWorkCreateDate              = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    aplngCurrentPage                 = apRequestDataMap.GetLng("lngCurrentPage", 1)
    aplngPageHoukou                  = apRequestDataMap.GetLng("lngPageHoukou", 0)
    aplngRcdNumber                   = apRequestDataMap.GetLng("lngRcdNumber", 0)
    apstrSourceId                    = apRequestDataMap.GetStrNullToDefault("strSourceId","")
    xstrDispDenpyoNo                 = apRequestDataMap.GetStr("strDispDenpyoNo")
    apstrSelectFlgList               = apRequestDataMap.GetStr("strSelectFlgList")
    apstrNotSelectFlgList            = apRequestDataMap.GetStr("strNotSelectFlgList")
    apstrSelectTableKubunList        = apRequestDataMap.GetStr("strSelectTableKubunList")
    apstrNotSelectTableKubunList     = apRequestDataMap.GetStr("strNotSelectTableKubunList")
    apstrReducedTaxStartDate         = apRequestDataMap.GetStr("strReducedTaxStartDate")
    apstrIsDensiChoboNouhin          = apRequestDataMap.GetStr("strIsDensiChoboNouhin")
    apstrPdfType                     = ""
    aplngResultCode                  = G_CON_RESULT_CODE_SUCCESSFUL
    aplngOutputMethod                = apRequestDataMap.GetLng("OutputMethod", P_CON_OUTPUT_METHOD_TANPYO)
    aplngOutputCondition_Subjects    = apRequestDataMap.GetLng("OutputCondition_" & P_CON_OUTPUT_CONDITION_SUBJECTS, False)
    aplngOutputCondition_Total       = apRequestDataMap.GetLng("OutputCondition_" & P_CON_OUTPUT_CONDITION_TOTAL, False)
    aplngAhead                       = apRequestDataMap.GetLng("Ahead", P_CON_AHEAD_EVERY)
    aplngOutputTarget_Report         = apRequestDataMap.GetLng("OutputTarget_" & P_CON_OUTPUT_TARGET_REPORT, True)
    aplngOutputTarget_Ahead          = apRequestDataMap.GetLng("OutputTarget_" & P_CON_OUTPUT_TARGET_AHEAD, True)
    aplngPushSelectAll               = apRequestDataMap.GetLng("lngPushSelectAll", 0)
    aplngIsSelectAll                 = apRequestDataMap.GetLng("lngIsSelectAll", 0)
    apstrProgramKey                  = apRequestDataMap.GetStr("strProgramKey")
    
    '仕入日設定
    If apstrSourceId = "" Then
	    If apdateSeisanShiireTo <= cfFormatDateYMD(DateAdd("m", -1, apstrReducedTaxStartDate)) Then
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
    Else
        Call asCreateHtml_MeisaiSearch_Error()
    End If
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
    
    If apblnIsError Then
        'エラー動作の確認
        aplngResultCode = G_CON_RESULT_CODE_NG
        Exit Sub
    End If

    If Trim(Session("ComType")) <> CON_ASPIT Then
        '管理者以外ログインの場合
        If apstrSourceId = "" Then
            'イベント起動元IDが空の場合
            If Not afGetLimitDate() Then
                '参照日取得
                Exit Sub
            End If

            If apstrLimitDate<>"" Then
                '参照日付が空の場合は処理を行わない
                If DateDiff("d", apstrLimitDate, apdateSeisanShiireFrom) < 0 Then
                    '参照期間外の判定
                    aplngResultCode = P_CON_RESULT_CODE_SANSHOUKIKAN_GAI
                    Exit Sub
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
        '--------------------------------------------------------
        ' 画面再表示時の処理
        '--------------------------------------------------------
        If aplngPushSelectAll Then
            '全選択・全選択解除押下時の処理
            If Not afUpdateWork_SelectAll(aplngIsSelectAll) Then
                Exit Sub
            End If
        Else
            'ページ遷移、表示件数変更時の処理
            If Not afUpdateWork_Input(0,apstrNotSelectFlgList, apstrNotSelectTableKubunList) Then
                Exit Sub
            End If
            If Not afUpdateWork_Input(1,apstrSelectFlgList, apstrSelectTableKubunList) Then
                Exit Sub
            End If
        End If
    End If
    
    '--------------------------------------------------------
    ' 明細表示用データを取得
    '--------------------------------------------------------
    If Not afGetWorkDataList() Then
        Exit Sub
    End If
    If apstrSourceId = "" And aplngDataCount = 0 Then
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
    End If
    
End Sub


Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.8.25 新規作成 by 吉村み
'*          　  : Rev 19.7.10  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 20.4.16  No.90 【外食企業側】納品明細書の4伝票出力（s-1036） by 廣瀬
'************************************************************************
    Dim xlngRecordFrom              '検索行番号開始
    Dim xlngRecordTo                '検索行番号開始
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetWorkDataList = False
    
    xlngRecordFrom = aplngDisplayCount * (aplngCurrentPage - 1) + 1
    xlngRecordTo   = aplngDisplayCount * aplngCurrentPage
    
    Set xParameterList = New ParameterList
    xSql = ""
    
    Dim xLoopFrom
    Dim xLoopTo
    If aplngOutputMethod = P_CON_OUTPUT_METHOD_TANPYO Then
        xLoopFrom = P_CON_SHORI_TARGET_TABLE_BEFORE_REDUCE
        xLoopTo = P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE
    Else
        xLoopFrom = P_CON_SHORI_TARGET_TABLE_4DENPYO
        xLoopTo = P_CON_SHORI_TARGET_TABLE_4DENPYO
    End If

    Dim xTargetTable
    Dim xTable
    Dim xTempCount
    xTempCount = 0
    For xTargetTable = xLoopFrom To xLoopTo
    
        xTable = afGetShoriTargetTableName(xTargetTable)
        xSql = ""
        xSql = xSql & "SELECT"
        xSql = xSql & " COUNT(*) AS 件数"
        xSql = xSql & " FROM [" & xTable & "] WITH(NOLOCK)"
        xSql = xSql & " WHERE [SESSIONID] = ?"
        xSql = xSql & " AND [作成日時] = ?"
        xSql = xSql & " AND [サーバー名] = ?"
        xSql = xSql & " AND [選択ﾌﾗｸﾞ] = 1"
        Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
        Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)    

        Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_meisai.asp)")

        Select Case xDBResult.Code
        Case SQL_SUCCESS
            xTempCount = xTempCount + CLng(xDBResult.FirstData)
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
        xParameterList.Clear

    Next 
    aplngSelectFlgCount = xTempCount

    'SQL文(表示用リスト取得)
    xSql = ""    
    
    xSql = xSql & "SELECT * FROM ( "
    For xTargetTable = apPdfOutputLoopFrom To apPdfOutputLoopTo
    
        xTable = afGetShoriTargetTableName(xTargetTable)
        xSql = xSql & "SELECT"
        xSql = xSql & " [伝票発行区分]"
        xSql = xSql & ",[伝票番号]"
        xSql = xSql & ",[伝票区分]"
        xSql = xSql & ",[精算仕入日]"
        xSql = xSql & ",[M_店舗].[店舗名称] AS [店舗名]"
        xSql = xSql & ",[M_部門].[部門名称] AS [部門名]"
        If apMeishoShubetu = P_CON_SEISIKI_MEISHO Then
            xSql = xSql & ",[M_仕入先].[仕入先名称] AS [仕入先名]"
        Else
            xSql = xSql & ",[M_企業仕入先].[仕入先略称] AS [仕入先名]"
        End If
        If aplngOutputMethod = P_CON_OUTPUT_METHOD_TANPYO Then
            xSql = xSql & ",[店舗伝票合計金額]"
        Else
            xSql = xSql & ",[合計金額]"
        End If
        xSql = xSql & ",[選択ﾌﾗｸﾞ]"
	    xSql = xSql & ",? AS テーブル区分"
	    Call xParameterList.AddNumeric(xTargetTable, 1, 0)		'テーブル区分… numeric(1,0)
        xSql = xSql & " FROM [" & xTable & "] AS [納品明細書] WITH(NOLOCK)"
        xSql = xSql & " INNER JOIN [M_店舗] WITH(NOLOCK)"
        xSql = xSql & " ON [M_店舗].[企業CD] = [納品明細書].[企業CD]"
        xSql = xSql & " AND [M_店舗].[店舗CD] = [納品明細書].[店舗CD]"
        xSql = xSql & " LEFT JOIN [M_部門] WITH(NOLOCK)"
        xSql = xSql & " ON [M_部門].[企業CD] = [納品明細書].[企業CD]"
        xSql = xSql & " AND [M_部門].[店舗CD] = [納品明細書].[店舗CD]"
        xSql = xSql & " AND [M_部門].[部門CD] = [納品明細書].[部門CD]"
        xSql = xSql & " INNER JOIN [M_企業仕入先] WITH(NOLOCK)"
        xSql = xSql & " ON [M_企業仕入先].[企業CD] = [納品明細書].[企業CD]"
        xSql = xSql & " AND [M_企業仕入先].[仕入先CD] = [納品明細書].[仕入先CD]"
        xSql = xSql & " INNER JOIN [M_仕入先] WITH(NOLOCK)"
        xSql = xSql & " ON [M_仕入先].[仕入先CD] = [納品明細書].[仕入先CD]"
        xSql = xSql & " WHERE [SESSIONID] = ?"
        xSql = xSql & " AND [作成日時] = ?"
        xSql = xSql & " AND [サーバー名] = ?"
        xSql = xSql & " AND [行番号] = 1"
        Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
        Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
        If aplngOutputMethod = P_CON_OUTPUT_METHOD_TANPYO Then
            If apPdfOutputLoopTo - xTargetTable = 1 Then
                xSql = xSql & " UNION "
            End If
        Else
            xSql = xSql & " AND [初回登録ﾌﾗｸﾞ] = 1"
        End If
    Next 
    xSql = xSql & " ) AS TMP_納品明細書 "
    xSql = xSql & " ORDER BY [精算仕入日],[伝票番号]"
    
    Set apMeisaiDBResult = cfSelectPageData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_meisai.asp)",aplngPageHoukou,aplngDisplayCount,aplngRcdNumber)
    Select Case apMeisaiDBResult.Code
    Case SQL_SUCCESS
    aplngDataCount = apMeisaiDBResult.RecordCnt
    If aplngDisplayCount *  aplngCurrentPage <= apMeisaiDBResult.RecordCnt Then 
        aplngTmpCount = aplngDisplayCount
    Else
        aplngTmpCount = apMeisaiDBResult.RecordCnt mod aplngDisplayCount
    End If

    Case SQL_DATA_NONE
        aplngDataCount = 0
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


Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.8.25 新規作成 by 吉村み
'*              : Rev 19.7.18  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 20.4.16  No.90 【外食企業側】納品明細書の4伝票出力（s-1036） by 廣瀬
'************************************************************************
    If apstrSourceId = "" Then
        '検索ボタン押下時
%>
<div class="clearfix">
    <div class="divKensakuFrame" style=" width:700px;">
        <table>
        <tr>
            <td>出力形式</td>
            <td>：</td>
            <td colspan="4">
                <% If aplngOutputMethod = P_CON_OUTPUT_METHOD_TANPYO Then %>
                    単票(6行明細)
                <% Else %>
                    一覧(6行明細×4伝票)
                <% End If %>
            </td>
        </tr>
        <tr>
            <td>精算仕入日</td>
            <td>：</td>
            <td colspan="4"><%cwStr(afFormatShiteiKikan(apdateSeisanShiireFrom,apdateSeisanShiireTo)) %></td>
        </tr>
        <tr>
            <td width="70px">伝票区分</td>
            <td>：</td>
            <td width="300px">
                <% If apDenpyoKubun = 1 Then %>
                    新規
                <% ElseIf apDenpyoKubun = 2 Then %>
                    返品
                <% ElseIf apDenpyoKubun = 3 Then %>
                    発注分
                <% Else %>
                    全て
                <% End If %>
            </td>
            
            <td width="100px">仕入先名称種別</td>
            <td>：</td>
            <td>
                <% If apMeishoShubetu = 1 Then %>
                    正式名称
                <% Else %>
                    略称
                <% End If %>
            </td>
        </tr>
        <tr>
        <% If Not apblnIsTenpo Then %>
            <td>店舗名</td>
            <td>：</td>
            <td nowrap><% cwStr(apstrTenpoName) %></td>  
            <td>仕入先名</td>
            <td>：</td>
            <td nowrap><% cwStr(apstrShiiresakiName) %></td>
        <% Else %>
            <td>仕入先名</td>
            <td>：</td>
            <td colspan="4" nowrap><% cwStr(apstrShiiresakiName) %></td>
        <% End If %>
        </tr>
        <% If aplngOutputMethod = P_CON_OUTPUT_METHOD_ICHIRAN Then %>
            <tr>
                <td>表示条件</td>
                <td>：</td>
                <td>
                    <% If aplngOutputCondition_Subjects Then %>
                        科目計出力
                        <% If aplngOutputCondition_Total Then %>
                            、総計出力
                        <% End If %>
                    <% ElseIf aplngOutputCondition_Total Then %>
                        総計出力
                    <% Else %>
                        無し
                    <% End If %>
                </td>
                <td>控え出力方法</td>
                <td>：</td>
                <td>
                    <% If aplngAhead = P_CON_AHEAD_EVERY Then %>
                        伝票毎
                    <% Else %>
                        最後にまとめる
                    <% End If %>
                </td>
            </tr>
            <tr>
                <td>出力対象</td>
                <td>：</td>
                <td colspan="4">
                    <% If aplngOutputTarget_Report Then %>
                        納品明細書
                        <% If aplngOutputTarget_Ahead Then %>
                            、納品明細書(控)
                        <% End If %>
                    <% ElseIf aplngOutputTarget_Ahead Then %>
                        納品明細書(控)
                    <% End If %>
                </td>
            </tr>
        <% End If %>
        </table>
    </div>
</div>
<%If aplngShiirebiSearchMode = P_CON_SHIIREBI_SEARCH_MODE_BOTH And aplngOutputMethod = P_CON_OUTPUT_METHOD_TANPYO Then%>
    <br />
    <span class="forMessage">※軽減税率開始日を含む月度以降と、それよりも前の月度は別の帳票として出力します。</span>
    <div><br /></div>
<%End If%>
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
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Result()
'*  機能概要    : 検索処理結果HTMLを出力する(検索条件部以外)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.8.25 新規作成 by 吉村み
'*              : Rev 19.7.18  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 20.4.16  No.90 【外食企業側】納品明細書の4伝票出力（s-1036） by 廣瀬
'************************************************************************
    Dim xMaxPage            '総ページ数
    Dim xVisibleBtnPrev     '前ページボタン表示スタイル
    Dim xVisibleBtnNext     '次ページボタン表示スタイル
    Dim xIdx
    
    aplngCurrentCount = 0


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
%>
<table id="tblPageButtons" style="min-width:1120px">
<tr>
    <td width="90px">
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_SELECT_ALL) %>" id="imgSelectAll_MeisaiSearch" class="img_button" alt="全選択" title="全選択"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="90px">
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL) %>" id="imgSelectAllCancel_MeisaiSearch" class="img_button" alt="全選択解除" title="全選択解除"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="132px">
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_SELECT_ALL_INPAGE) %>" id="imgSelectAllInPage_MeisaiSearch" class="img_button" alt="ページ内全選択" title="ページ内全選択"
         onclick="$('#divResult_MeisaiSearch input.blnSelectFlg').prop('checked', true);" />
    </td>
    <td width="132px">
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL_INPAGE) %>" id="imgSelectAllCancelInPage_MeisaiSearch" class="img_button" alt="ページ内全選択解除" title="ページ内全選択解除"
         onclick="$('#divResult_MeisaiSearch input.blnSelectFlg').prop('checked', false);" />
    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_SELECTDATA_PDF) %>" id="imgSelectData_PDF_MeisaiSearch" name="imgSelectData_PDF_MeisaiSearch" style="padding:5px;" class="img_button" alt="選択データ出力" title="選択データ出力"
         onclick="asPreview('imgSelectData_PDF_MeisaiSearch');" />
    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV2) %>" id="imgPagePrev2_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="先頭ページに戻る" title="先頭ページに戻る"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV) %>" id="imgPagePrev_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="前ページに戻る" title="前ページに戻る"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="150px" class="cell_right">
        <select id="lngCurrentPage" class="selNum4" onfocus="this.prevValue=this.value;" onchange="asReDisplay_MeisaiSearch(this);">
        <% If apMeisaiDBResult.RecordCnt > 0 Then %>
        <%  For xIdx = 1 To xMaxPage %>
            <option value="<% cwStr(xIdx) %>" <% cwStr(cfCompareToSelected(xIdx, aplngCurrentPage)) %>><% cwStr(xIdx) %></option>
        <%  Next %>
        <% Else %>
            <option value="0" selected>0</option>
        <% End If %>
        </select>
        /<% cwStr(xMaxPage) %>ページ
    </td>
    <td width="80px" class="cell_left">
        （<% cwStr(aplngDataCount) %>件）
    </td>
    <td width="45px"class="cell_left">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT) %>" id="imgPageNext_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="次ページに進む" title="次ページに進む"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="70px"class="cell_left">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT2) %>" id="imgPageNext2_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="最終ページに進む" title="最終ページに進む"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="200px"  style="padding-right: 10px">
        表示件数
        <select id="lngMeisaiDisplayCount" onfocus="this.prevValue=this.value;" onchange="asReDisplay_MeisaiSearch(this);">
        <% For xIdx = 0 To UBound(aparrMaxCount) %>
            <option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(aplngDisplayCount, aparrMaxCount(xIdx))) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
        <% Next %>
        </select>
        件
    </td>
</tr>
</table>
<table class="tbl_radius tbl_shadow tbl_border">
<%
Call asCreateHtml_MeisaiSearch_TableHeader()
If aplngTmpCount > 0 Then
    For xIdx = 0 To aplngTmpCount - 1
        Call asCreateHtml_MeisaiSearch_TableField(xIdx)
        If CLng(apMeisaiDBResult.RecordTbl(IDX_SELECT_FLG, xIdx)) = 1 Then
            aplngCurrentCount = aplngCurrentCount + 1
        End If
    Next
End If
%>
</table>
<input type="hidden" id="hidMeisaiSearchResult"          value="0" />
<input type="hidden" id="strWorkCreateDate"              value="<% cwStr(apstrWorkCreateDate) %>" />
<input type="hidden" id="lngRecordCnt"                   value="<% cwStr(aplngTmpCount) %>" />
<input type="hidden" id="hidCurrentPage"                 value="<% cwStr(aplngCurrentPage) %>" />
<input type="hidden" id="lngPageHoukou"                  value="<% cwStr(aplngPageHoukou) %>" />
<input type="hidden" id="lngSelectFlgCount"              value="<% cwStr(aplngSelectFlgCount) %>" />
<input type="hidden" id="lngCurrentCount"                value="<% cwStr(aplngCurrentCount) %>" />
<input type="hidden" id="hidMaxPage"                     value="<% cwStr(xMaxPage) %>" />
<input type="hidden" id="lngRcdNumber"                   value="<% cwStr(apMeisaiDBResult.RecordNumber) %>" />
<input type="hidden" id="lngShiirebiSearchMode"          value="<% cwStr(aplngShiirebiSearchMode) %>" />
<input type="hidden" id="strSourceId" />
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.8.25 新規作成 by 吉村み
'************************************************************************
%>
<tr>
    <td class="cell_header cell_center" width="40px" nowrap>出力</td>
    <td class="cell_header cell_center" width="70px" nowrap>伝票発行</td>
    <td class="cell_header cell_center" width="70px" nowrap>伝票番号</td>
    <td class="cell_header cell_center" width="70px" nowrap>区分</td>
    <td class="cell_header cell_center" width="120" nowrap>精算仕入日</td>
    <td class="cell_header cell_center" width="100" nowrap>店舗名</td>
    <td class="cell_header cell_center" width="100px" nowrap>部門名</td>
    <td class="cell_header cell_center" width="130px" nowrap>仕入先名</td>
    <td class="cell_header cell_center" width="100px" nowrap>仕入金額</td>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 16.8.25 新規作成 by 吉村み
'*          　  : Rev 19.7.10  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'************************************************************************

%>
<tr>
    <%'出力%>
    <td class="cell_field cell_center" nowrap>
        <input type="checkbox" id="blnSelectFlg_<% cwStr(vIdx) %>" name="blnSelectFlg_<% cwStr(vIdx) %>" value="1" class="blnSelectFlg"
         <% cwStr(cfCompareToChecked(CLng(apMeisaiDBResult.RecordTbl(IDX_SELECT_FLG, vIdx)), 1)) %> />
            <input type ="hidden"  id ="hidTargetTableKubun_<%cwStr(vIdx) %>" class ="MeisaiTargetTableKubun"
             value= "<%cwStr(apMeisaiDBResult.RecordTbl(IDX_TABLE_KUBUN, vIdx)) %>" />
    </td>
    <%'伝票発行%>
    <td class="cell_field cell_center" nowrap id="lngDenpyoHakkoCode_<% cwStr(vIdx) %>">
        <% If CLng(apMeisaiDBResult.RecordTbl(IDX_HAKKOU_KUBUN, vIdx)) = 1 Then %>
            済
        <% End If %>
    </td>
    <%'伝票番号%>
    <td class="cell_field cell_right" nowrap >
       <%cwStr(apMeisaiDBResult.RecordTbl(IDX_DENPYO_BANGOU, vIdx)) %>
       <input type="hidden" id="strDenpyoBangou_<% cwStr(vIdx) %>" value="<%cwStr(apMeisaiDBResult.RecordTbl(IDX_DENPYO_BANGOU, vIdx)) %>" />
    </td>
    <%'区分%>
    <td class="cell_field cell_center" nowrap name="lngKubun_<% cwStr(vIdx) %>" id="lngKubun_<% cwStr(vIdx) %>_0">
        <% If  CLng(apMeisaiDBResult.RecordTbl(IDX_DENPYO_KUBUN, vIdx)) = 1 Then %>
            返品
        <% End If %>
    </td>
    <%'精算仕入日%>
    <td class="cell_field cell_center" nowrap id="lngSeisanShiirebi_<% cwStr(vIdx) %>">
        <%cwStr(apMeisaiDBResult.RecordTbl(IDX_SEISAN_SHIIREBI, vIdx)) %>
    </td>
    <%'店舗名%>
    <td class="cell_field cell_left" nowrap id="strTenpoMei_<% cwStr(vIdx) %>">
        <%cwStr(apMeisaiDBResult.RecordTbl(IDX_TENPO_MEI, vIdx)) %>
    </td>
    <%'部門名%>
    <td class="cell_field cell_left" nowrap id="strBumonMei_<% cwStr(vIdx) %>">
        <%cwStr(apMeisaiDBResult.RecordTbl(IDX_BUMON_MEI, vIdx)) %>
    </td>
    <%'仕入先名%>
    <td class="cell_field cell_left" nowrap>
        <%cwStr(apMeisaiDBResult.RecordTbl(IDX_SHIIRESAKI_MEI, vIdx)) %>
    </td>
    <%'仕入金額%>
    <td class="cell_field cell_right" nowrap>
        <%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(IDX_DENPYO_GOUKEI_KINGAKU, vIdx),0)) %>
    </td>

</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.8.25 新規作成 by 吉村み
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub
%>
