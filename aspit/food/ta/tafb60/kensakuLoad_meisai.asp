<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tafb60/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_meisai.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'*              : Rev 17.5.10 No.16_099 売上速報対応（ASPIT標準）(s-597) by 吉村み
'               : Rev 19.8.29 No.18_015 軽減税率対応⑥売上管理 by 廣瀬
'************************************************************************
    Const IDX_TENPO_CD               = 0
    Const IDX_TENPO_MEISHOU          = 1
    Const IDX_SAKUSEI_NITIJI         = 2
    Const IDX_YOSAN_KINGAKU          = 3
    Const IDX_MIKAIKEI_KENSUU        = 4
    Const IDX_MIKAIKEI_KINGAKU       = 5
    Const IDX_URIAGE_KINGAKU         = 6
    Const IDX_GOUKEI                 = 7
    Const IDX_TASSEIRITU             = 8
    Const IDX_KYAKUSUU               = 9
    Const IDX_KUMISUU                = 10
    Const IDX_KYAKU_TANKA            = 11
    Const IDX_KUMI_TANKA             = 12
    Const IDX_HANDHI_KENSUU          = 13
    Const IDX_HANDHI_KINGAKU         = 14
    Const IDX_POS_KENSUU             = 15
    Const IDX_POS_KINGAKU            = 16
    Const IDX_KAIKEIMAE_KENSUU       = 17
    Const IDX_KAIKEIMAE_KINGAKU      = 18
    Const IDX_KAIKEIGO_KENSUU        = 19
    Const IDX_KAIKEIGO_KINGAKU       = 20
    Const IDX_SAISHU_NITIJI          = 21
    Const IDX_TORIKOMI_SHORI_STATUS  = 22
    Const IDX_SOKUHOU_HIBETU_FLG     = 23
    Const IDX_KIGYO_CD               = 24
    Const IDX_SOKUHOU_JIKANBETU_FLG  = 25
    Const IDX_SOKUHOU_MENUBETU_FLG   = 26
    Const IDX_ROW_NUMBER             = 27
    Const IDX_KIGYO_MEISHOU          = 28

    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Err.Raise 9999, , "Session Timeout"
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap        = New RequestDataMap
    agstrLogName                = apRequestDataMap.GetStr("strLogName")
    aplngFcMode                 = apRequestDataMap.GetLng("idSelect_Common_Mode", G_CON_FC_MODE_NORMAL)
    apstrKitenDay               = apRequestDataMap.GetStr("idSelect_Common_KitenDay")
    apdateUriagebi              = apRequestDataMap.GetStr("dateUriagebi")
    aplngDisplayCount           = apRequestDataMap.GetLng("lngDisplayCount", P_CON_MAX_COUNT_DEFAULT)
    aplngTenpo                  = apRequestDataMap.GetStr("lngTenpo")
    apblnIsError                = apRequestDataMap.GetBool("blnIsError")
    apstrWorkCreateDate         = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    aplngCurrentPage            = apRequestDataMap.GetLng("lngCurrentPage", 1)
    aplngPageHoukou             = apRequestDataMap.GetLng("lngPageHoukou", 0)
    apstrSourceId               = apRequestDataMap.GetStrNullToDefault("strSourceId","")
    apstrPdfType                = ""
    aplngResultCode             = G_CON_RESULT_CODE_SUCCESSFUL    
    aplngHyojijun               = apRequestDataMap.GetLng("rdoHyojijun",P_CON_URIAGE_KINGAKU)
    aplngShuturyoku             = apRequestDataMap.GetLng("rdoShuturyokuNaiyou",P_CON_TENPO_MEISAI)
    aplngTorikeshiKoumokuHhyoji = apRequestDataMap.GetLng("rdoTorikeshiKoumokuHhyoji",P_CON_HYOUJI_SINAI)
    aplngKigyoSelector          = apRequestDataMap.GetLng("idKigyoSelector",0)
    apstrGyotaiSelectorCsv      = apRequestDataMap.GetStr("idGyotaiSelector")
    apstrTenpoSelectorCsv       = apRequestDataMap.GetStr("idTenpoSelector")
    aplngSokuhouHibetuFlg       = apRequestDataMap.GetLng("SokuhouHibetuFlg",0)
    aplngHyojijouken            = apRequestDataMap.GetLng("rdoHyojijouken",P_CON_JUN_URIAGE_ZEIKOMI)
    aplngTaishoujouken          = apRequestDataMap.GetLng("rdoTaishoJouken",P_CON_SEISAN_JIKAN)
    aplngShuturyokujun          = apRequestDataMap.GetLng("rdoJikanbetuShuturyoku",P_CON_JIKAN)
    aplngShuturyokujun_ABC      = apRequestDataMap.GetLng("rdoABCbensekiShuturyoku",P_CON_KINGAKU_JUN)

    Call csOutputLogDebug("asInitialize_Confirm(confirm_vbs.asp)", "aplngFcMode= " & aplngFcMode , agblnDebugMode)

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
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'               : Rev 19.8.29 No.18_015 軽減税率対応⑥売上管理 by 廣瀬
'************************************************************************
    
    If apblnIsError Then
        'エラー動作の確認
        aplngResultCode = G_CON_RESULT_CODE_NG
        Exit Sub
    End If
    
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
        '明細を登録
        If Not afInsertWork_MeisaiSearch() Then
            Exit Sub
        End If        
        If aplngShuturyoku = P_CON_SOU_GOUKEI Or aplngShuturyoku = P_CON_MEISAI_GOUKEI Then
            '売上基本マスタ相違判断(時間別)
            If Not afCheckUriageKihonMaster_jikanbetu() Then
                Exit Sub
            End If
            '売上基本マスタ相違判断(ﾒﾆｭｰ別)
            If Not afCheckUriageKihonMaster_menubetu() Then
                Exit Sub
            End If
            '合計を登録
            If Not afInsertWork_MeisaiSearch_Goukei() Then
                Exit Sub
            End If
        End If
        '行番号を更新
        If Not afUpdateWork_RowNumber() Then
            Exit Sub
        End If
    End If
    
    '--------------------------------------------------------
    ' 軽減税率開始日を取得
    '--------------------------------------------------------
    If Not afGetReducedTaxRateStartDate() Then
        Exit Sub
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

Function afUpdateWork_RowNumber()
'************************************************************************
'*  関数名      : Function afUpdateWork_RowNumber
'*  機能概要    : 画面指定に応じて行番号を更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateWork_RowNumber = False
    
    Set xParameterList = New ParameterList
    
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WTA_売上速報] SET"
    xSql = xSql & " [行番号] = 0"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_RowNumber(kensakuLoad_meisai.asp)")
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
    xSql = xSql & "UPDATE [WTA_売上速報] SET"
    xSql = xSql & " [行番号] = TMP.行番号"
    xSql = xSql & " FROM"
    xSql = xSql & "(SELECT"
    xSql = xSql & " [WTA_売上速報].[SESSIONID]"
    xSql = xSql & ",[WTA_売上速報].[作成日時]"
    xSql = xSql & ",[WTA_売上速報].[サーバー名]"
    xSql = xSql & ",[WTA_売上速報].[企業CD]"
    xSql = xSql & ",[WTA_売上速報].[店舗CD]"
    xSql = xSql & ",ROW_NUMBER() OVER "
    If aplngHyojijun = P_CON_URIAGE_KINGAKU Then
        xSql = xSql & "(ORDER BY"
        xSql = xSql & " [WTA_売上速報].[速報日別存在ﾌﾗｸﾞ] DESC"
        xSql = xSql & " ,CASE WHEN [WTA_売上速報].[店舗CD] = 99999 THEN 1 ELSE 0 END"
        xSql = xSql & " ,[WTA_売上速報].[売上金額] DESC"
        xSql = xSql & " ,[WTA_売上速報].[企業CD]"
        xSql = xSql & " ,[WTA_売上速報].[店舗CD]"
        xSql = xSql & ") AS 行番号"
    ElseIf aplngHyojijun = P_CON_KYAKUSUU Then
        xSql = xSql & "(ORDER BY"
        xSql = xSql & " [WTA_売上速報].[速報日別存在ﾌﾗｸﾞ] DESC"
        xSql = xSql & " ,CASE WHEN [WTA_売上速報].[店舗CD] = 99999 THEN 1 ELSE 0 END"
        xSql = xSql & " ,[WTA_売上速報].[客数] DESC"
        xSql = xSql & " ,[WTA_売上速報].[企業CD]"
        xSql = xSql & " ,[WTA_売上速報].[店舗CD]"
        xSql = xSql & ") AS 行番号"
    ElseIf aplngHyojijun = P_CON_TENPO_CD Then
        xSql = xSql & "(ORDER BY"
        xSql = xSql & " [WTA_売上速報].[企業CD]"
        xSql = xSql & " ,[WTA_売上速報].[店舗CD]"
        xSql = xSql & ") AS 行番号"
    End If
    xSql = xSql & " FROM [WTA_売上速報]"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & ") AS TMP"
    xSql = xSql & " WHERE TMP.[SESSIONID] = [WTA_売上速報].[SESSIONID]"
    xSql = xSql & " AND TMP.[作成日時] = [WTA_売上速報].[作成日時]"
    xSql = xSql & " AND TMP.[サーバー名] = [WTA_売上速報].[サーバー名]"
    xSql = xSql & " AND TMP.[企業CD] = [WTA_売上速報].[企業CD]"
    xSql = xSql & " AND TMP.[店舗CD] = [WTA_売上速報].[店舗CD]"
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_RowNumber(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWork_RowNumber = True
    Case Else
        afUpdateWork_RowNumber = False
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
     
End Function

Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'*              : Rev 17.5.10 No.16_099 売上速報対応（ASPIT標準）(s-597) by 吉村み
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
    xSql = xSql & "SELECT"
    xSql = xSql & " COUNT(*) AS 件数"
    xSql = xSql & " FROM [WTA_売上速報] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND [行番号] > 0"
    xSql = xSql & " AND ([店舗CD] <> 99999 OR [速報日別存在ﾌﾗｸﾞ] = 1)"'※[速報日別存在ﾌﾗｸﾞ] = 0 の総合計行はカウントしない
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_meisai.asp)")

    Select Case xDBResult.Code
    Case SQL_SUCCESS
        aplngDataCount = CLng(xDBResult.FirstData)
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

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [店舗CD]"'0:index
    xSql = xSql & ",[店舗名称]"'1
    xSql = xSql & ",[速報ﾃﾞｰﾀ作成日時]"'2
    xSql = xSql & ",[予算金額]"'3
    xSql = xSql & ",[未会計件数]"'4
    xSql = xSql & ",[未会計金額]"'5
    xSql = xSql & ",[売上金額]"'6
    xSql = xSql & ",[計算列_合計]"'7
    xSql = xSql & ",CASE WHEN [計算列_達成率] = 0 THEN NULL ELSE [計算列_達成率]*100 END"'8
    xSql = xSql & ",[客数]"'9
    xSql = xSql & ",[組数]"'10
    xSql = xSql & ",[計算列_客単価]"'11
    xSql = xSql & ",[計算列_組単価]"'12
    xSql = xSql & ",[ﾊﾝﾃﾞｨﾒﾆｭｰ取消件数]"'13
    xSql = xSql & ",[ﾊﾝﾃﾞｨﾒﾆｭｰ取消金額]"'14
    xSql = xSql & ",[POSﾒﾆｭｰ取消件数]"'15
    xSql = xSql & ",[POSﾒﾆｭｰ取消金額]"'16
    xSql = xSql & ",[会計前一括取消件数]"'17
    xSql = xSql & ",[会計前一括取消金額]"'18
    xSql = xSql & ",[会計後一括取消件数]"'19
    xSql = xSql & ",[会計後一括取消金額]"'20
    xSql = xSql & ",[最終取込日時]"'21
    xSql = xSql & ",[取込処理ｽﾃｰﾀｽ]"'22
    xSql = xSql & ",[速報日別存在ﾌﾗｸﾞ]"'23
    xSql = xSql & ",[企業CD]"'24
    xSql = xSql & ",[速報時間別存在ﾌﾗｸﾞ]"'25
    xSql = xSql & ",[速報ﾒﾆｭｰ別存在ﾌﾗｸﾞ]"'26
    xSql = xSql & ",[行番号]"'27
    xSql = xSql & ",[企業名称]"'28
    xSql = xSql & " FROM [WTA_売上速報] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & " AND ([店舗CD] <> 99999 Or [速報日別存在ﾌﾗｸﾞ] = 1)"
    If aplngShuturyoku = P_CON_SOU_GOUKEI Then
        xSql = xSql & " AND [店舗CD] = 99999"
    End If
    xSql = xSql & " AND [行番号] BETWEEN ? AND ?"
    xSql = xSql & " ORDER BY [行番号]"
    Call xParameterList.AddNumeric(xlngRecordFrom, 4, 0)        '行番号, numeric(4, 0)
    Call xParameterList.AddNumeric(xlngRecordTo, 4, 0)          '行番号, numeric(4, 0)

    Set apMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_meisai.asp)")
    Select Case apMeisaiDBResult.Code
    Case SQL_SUCCESS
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
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************
    If apstrSourceId = "" Then
    '検索ボタン押下時

    Dim xHyojijunName
    xHyojijunName = ""
    Select Case aplngHyojijun
        Case P_CON_URIAGE_KINGAKU
            xHyojijunName = "売上金額順"
        Case P_CON_KYAKUSUU
            xHyojijunName = "客数順"
        Case P_CON_TENPO_CD
            xHyojijunName = "店舗コード順"
    End Select

%>

<%If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then %>
<div class="divKensakuFrame" style="height:auto;">
    <table>
        <tr><td>売上日：<%cwStr(afFormatShiteiKikan(apdateUriagebi)) %></td></tr>
        <% If Not apblnIsTenpo Then %>
        <tr><td>表示順：<%cwStr(xHyojijunName) %></td></tr>
        <% End If %>
    </table>
</div>
<%Else %>
<div class="clearfix">
    <div class="divKensakuFrame" style="width:800px;">
        <table>
            <tr>
                <td>売上日</td>
                <td>：</td>
                <td style="width:350px;"><%cwStr(afFormatShiteiKikan(apdateUriagebi)) %></td>
                <% If Not apblnIsTenpo Then %>
                    <td >表示順</td>
                    <td>：</td>
                    <td><%cwStr(xHyojijunName) %></td>
                <% End If %>
            </tr>
        </table>
    </div>
</div>
<%End If %>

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
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'*              : Rev 17.5.10 No.16_099 売上速報対応（ASPIT標準）(s-597) by 吉村み
'               : Rev 19.8.29 No.18_015 軽減税率対応⑥売上管理 by 廣瀬
'************************************************************************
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

    '横幅
    Dim xWidth1
    Dim xWidth2
    Dim xWidth3
    Dim xWidth4
    Dim xWidth5
    Dim xWidth6
    Dim xWidth7
    If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
        xWidth1 = "auto"
        xWidth2 = "auto"
        xWidth3 = "auto"
        xWidth4 = "auto"
        xWidth5 = "auto"
        xWidth6 = "auto"
        xWidth7 = "auto"
    Else
        xWidth1 = "5px"
        xWidth2 = "5px"
        xWidth3 = "120px"
        xWidth4 = "55px"
        xWidth5 = "45px"
        xWidth6 = "45px"
        xWidth7 = "130px"
    End If
%>
<br>
<div class="PageButtons">
<table id="tblPageButtons">
<tr>
    <td style="width:<% cwStr(xWidth1) %>;white-space:nowrap;">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV2) %>" id="imgPagePrev2_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="先頭ページに戻る" title="先頭ページに戻る"
         onclick="asReDisplay_MeisaiSearch(this.id);" />
    </td>
    <td style="width:<% cwStr(xWidth2) %>;white-space:nowrap;">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV) %>" id="imgPagePrev_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="前ページに戻る" title="前ページに戻る"
         onclick="asReDisplay_MeisaiSearch(this.id);" />
    </td>
    <td style="width:<% cwStr(xWidth3) %>;white-space:nowrap;" class="cell_right">
        <select id="lngCurrentPage" class="selNum4" onfocus="this.prevValue=this.value;" onchange="asReDisplay_MeisaiSearch(this.id);">
        <% If apMeisaiDBResult.RecordCnt > 0 Then %>
        <%  For xIdx = 1 To xMaxPage %>
            <option value="<% cwStr(xIdx) %>" <% cwStr(cfCompareToSelected(xIdx, aplngCurrentPage)) %>><% cwStr(xIdx) %></option>
        <%  Next %>
        <% Else %>
            <option value="0" selected>0</option>
        <% End If %>
        </select> / <% cwStr(xMaxPage) %>ページ
    </td>
    <td class="cell_left" style="width:<% cwStr(xWidth4) %>;white-space:nowrap;">
        （<% cwStr(aplngDataCount) %>件）
    </td>
    <td class="cell_left" style="width:<% cwStr(xWidth5) %>;white-space:nowrap;">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT) %>" id="imgPageNext_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="次ページに進む" title="次ページに進む"
         onclick="asReDisplay_MeisaiSearch(this.id);" />
    </td>
    <td class="cell_left" style="width:<% cwStr(xWidth6) %>;white-space:nowrap;">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT2) %>" id="imgPageNext2_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="最終ページに進む" title="最終ページに進む"
         onclick="asReDisplay_MeisaiSearch(this.id);" />
    </td>
    <td style="padding-right:10px; width:<% cwStr(xWidth7) %>;white-space:nowrap;">
        表示件数
        <select id="lngMeisaiDisplayCount" onfocus="this.prevValue=this.value;" onchange="asReDisplay_MeisaiSearch(this.id);">
        <% For xIdx = 0 To UBound(aparrMaxCount) %>
            <option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(aplngDisplayCount, aparrMaxCount(xIdx))) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
        <% Next %>
        </select>
        件
    </td>
    <%'凡例 %>
    <%If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then %>
    <tr><td colspan ="7">
        <table>
	    <tr>
		    <td style="width:45px;">
			    <table class="tbl_radius tbl_shadow tbl_border" style="width:100%;"><tr><td class="cell_sokuhou_data_nashi" style="height:20px" nowrap>&nbsp;</td></tr></table>
		    </td>
		    <td class="cell_left">…</td>
            <td class="cell_left">速報データ無し</td>
		    
        </tr>
        </table>
    </td></tr>
    <%Else %>
    <td>
	    <table>
	    <tr>
		    <td style="width:45px;">
			    <table class="tbl_radius tbl_shadow tbl_border" style="width:100px;"><tr><td class="cell_sokuhou_data_nashi" style="height:20px" nowrap>&nbsp;</td></tr></table>
		    </td>
		    <td style="width:110px;">
			    …速報データ無し
		    </td>
        </tr>
	    <tr>
		    <td style="width:45px;">
			    <table class="tbl_radius tbl_shadow tbl_border" style="width:100px;"><tr><td class="cell_uriage_masuta_sai_ari" style="height:20px" nowrap>&nbsp;</td></tr></table>
		    </td>
		    <td style="width:350px;">
			    …売上基本マスタの設定に差異ありのため総合計表示不可
		    </td>
        </tr>
        </table>
    </td>
    <%End If %>
</tr>
</table>
</div>

<% If apblnIsTenpo And (cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) = False) Then %>
<table>
	<tr>
        <td style="width:700px;"></td>
		<td style="width:45px;">
			<table class="tbl_radius tbl_shadow tbl_border" style="width:100px;"><tr><td class="cell_sokuhou_data_nashi" style="height:20px" nowrap>&nbsp;</td></tr></table>
		</td>
		<td style="width:110px;">
			…速報データ無し
		</td>
    </tr>
</table>
<% End If %>
<br>
<table class="tbl_radius tbl_shadow">
<%
Call asCreateHtml_MeisaiSearch_TableHeader()
If apMeisaiDBResult.RecordCnt > 0 Then
    For xIdx = 0 To apMeisaiDBResult.RecordCnt - 1
        Call asCreateHtml_MeisaiSearch_TableField(xIdx)
    Next
End If

%>
</table>
<input type="hidden" id="hidMeisaiSearchResult"     value="0" />
<input type="hidden" id="strWorkCreateDate"         value="<% cwStr(apstrWorkCreateDate) %>" />
<input type="hidden" id="lngRecordCnt"              value="<% cwStr(aplngTmpCount) %>" />
<input type="hidden" id="hidCurrentPage"            value="<% cwStr(aplngCurrentPage) %>" />
<input type="hidden" id="lngPageHoukou"             value="<% cwStr(aplngPageHoukou) %>" />
<input type="hidden" id="hidMaxPage"                value="<% cwStr(xMaxPage) %>" />
<input type="hidden" id="lngRcdNumber"              value="<% cwStr(apMeisaiDBResult.RecordNumber) %>" />         
<input type="hidden" id="strUriagebi_kensaku"       value="<%cwStr(apdateUriagebi) %>" />
<input type="hidden" id="lngHyojijouken"            value="<%cwStr(aplngHyojijouken) %>" />
<input type="hidden" id="lngFcMode"                 value="<%cwStr(aplngFcMode) %>" />
<input type="hidden" id="lngTaishoujouken"          value="<%cwStr(aplngTaishoujouken) %>" />
<input type="hidden" id="lngShuturyokujun"          value="<%cwStr(aplngShuturyokujun) %>" />
<input type="hidden" id="lngShuturyokujun_ABC"      value="<%cwStr(aplngShuturyokujun_ABC) %>" />
<input type="hidden" id="lngTorikeshiKoumokuHhyoji" value="<%cwStr(aplngTorikeshiKoumokuHhyoji) %>" />
<input type="hidden" id="dateUriagebi"              value="<%cwStr(apdateUriagebi) %>" />
<input type="hidden" id="lngShuturyoku"             value="<%cwStr(aplngShuturyoku) %>" />
<input type="hidden" id="strSourceId"               value="<%cwStr(apstrSourceId) %>" />
<input type="hidden" id="strReducedTaxRateStartDate" value="<%cwStr(apstrReducedTaxRateStartDate) %>" />
<%
End Sub

Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************
%>
<% If aplngTorikeshiKoumokuHhyoji = 1 Then %>
    <tr>
        <% If aplngFcMode = G_CON_FC_MODE_SEE Or aplngFcMode = G_CON_FC_MODE_SER Then %>
            <td colspan="10"></td>
        <% Else %>
            <td colspan="9"></td>
        <% End If %>
        <td class="common_search_cell_header cell_center" style=";word-break:keep-all;" colspan="4">取消</td>
        <td colspan="4"></td>
    </tr>
<% End If %>
<tr>
<% If aplngFcMode = G_CON_FC_MODE_SEE Then %>
    <td class="common_search_cell_header cell_center" style="word-break:keep-all;"                rowspan="2">企業CD<br>企業名(R)</td>
<% ElseIf aplngFcMode = G_CON_FC_MODE_SER Then %>
    <td class="common_search_cell_header cell_center" style="word-break:keep-all;"                rowspan="2">企業CD<br>企業名(E)</td>
<% End If %>
    <td class="common_search_cell_header cell_center" style="word-break:keep-all;"                rowspan="2">店舗CD<br>店舗名</td>
    <td class="common_search_cell_header cell_center" style="word-break:keep-all;"                rowspan="2">速報ﾃﾞｰﾀ<br>作成日時</td>
    <td class="common_search_cell_header cell_center" style="word-break:keep-all;min-width:70px;" rowspan="2">売上予算<br>①</td>
    <td class="common_search_cell_header cell_center" style="word-break:keep-all;min-width:70px;" rowspan="2">未会計金額<br>②</td>
    <td class="cell_uriage cell_center"               style="word-break:keep-all;min-width:70px;" rowspan="2">売上<br>③</td>
    <td class="common_search_cell_header cell_center" style="word-break:keep-all;min-width:70px;" rowspan="2">合計<br>②+③</td>
    <td class="common_search_cell_header cell_center" style="word-break:keep-all;min-width:70px;" rowspan="2" nowrap>達成率<br>(②+③)/①</td>
    <td class="common_search_cell_header cell_center" style="word-break:keep-all;min-width:70px;"            >組数</td>
    <td class="common_search_cell_header cell_center" style="word-break:keep-all;min-width:70px;"            >組単価</td>
<% If aplngTorikeshiKoumokuHhyoji = 1 Then %>
    <td class="cell_torikeshi cell_center"            style="word-break:keep-all;min-width:70px;" rowspan="2">ﾊﾝﾃﾞｨ<br>ﾒﾆｭｰ取消</td>
    <td class="cell_torikeshi cell_center"            style="word-break:keep-all;min-width:70px;" rowspan="2">POS<br>ﾒﾆｭｰ取消</td>
    <td class="cell_torikeshi cell_center"            style="word-break:keep-all;min-width:70px;" rowspan="2">会計前<br>一括取消</td>
    <td class="cell_torikeshi cell_center"            style="word-break:keep-all;min-width:70px;" rowspan="2">会計後<br>一括取消</td>
<% End If %>
<%If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then %>
    <td class="cell_gamenbetu_uriage cell_center"     style="word-break:keep-all;min-width:95px;" rowspan="2">売上日報</td>
    <td class="cell_gamenbetu_uriage cell_center"     style="word-break:keep-all;min-width:95px;" rowspan="2">時間別売上</td>
    <td class="cell_gamenbetu_uriage cell_center"     style="word-break:keep-all;min-width:95px;" rowspan="2">ABC分析</td>
<%End If %>
    <td class="common_search_cell_header cell_center" style="word-break:keep-all;"                rowspan="2">速報ﾃﾞｰﾀ取込<br>(最終取込日時)</td>
</tr>
<tr>
    <td class="common_search_cell_header cell_center" style="word-break:keep-all;">客数</td>
    <td class="common_search_cell_header cell_center" style="word-break:keep-all;">客単価</td>
</tr>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************
    Dim xClass
    xClass = "cell_field"
    If apMeisaiDBResult.RecordTbl(IDX_SOKUHOU_HIBETU_FLG, vIdx) = "0" Then
        xClass = "cell_sokuhou_data_nashi"
    End If
    If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
        xClass = xClass + " cell_smartphone"
    End If

    Dim xKigyoCD
    xKigyoCD = apMeisaiDBResult.RecordTbl(IDX_KIGYO_CD, vIdx)
    Dim xTenpoCD
    xTenpoCD = apMeisaiDBResult.RecordTbl(IDX_TENPO_CD, vIdx)
    Dim xTenpoMeishou
    If aplngFcMode = G_CON_FC_MODE_SVR And CStr(aplngLogonKigyoCD) <> CStr(xKigyoCD) And apMeisaiDBResult.RecordTbl(IDX_TENPO_CD, vIdx) <> "99999" Then
        xTenpoMeishou = apMeisaiDBResult.RecordTbl(IDX_TENPO_MEISHOU, vIdx) & "(" & apMeisaiDBResult.RecordTbl(IDX_KIGYO_MEISHOU,vIdx) & ")"
    Else
        xTenpoMeishou = apMeisaiDBResult.RecordTbl(IDX_TENPO_MEISHOU, vIdx)
    End If
%>
<tr>
<% If aplngFcMode = G_CON_FC_MODE_SEE Or aplngFcMode = G_CON_FC_MODE_SER Then %>
    <%'企業CD,企業名%>
        <% If apMeisaiDBResult.RecordTbl(IDX_TENPO_CD, vIdx) = "99999" Then %>
            <td class="<%cwStr(xClass)%> cell_left" style="white-space:nowrap;" rowspan="2" colspan="2">
        <% Else %>
            <td class="<%cwStr(xClass)%> cell_left" style="white-space:nowrap;" rowspan="2">        
        <% End If %>
            <% If apMeisaiDBResult.RecordTbl(IDX_TENPO_CD, vIdx) <> "99999" Then %>   
                <%cwStr(apMeisaiDBResult.RecordTbl(IDX_KIGYO_CD, vIdx)) %>
            <% End If %>
            <br><%cwStr(apMeisaiDBResult.RecordTbl(IDX_KIGYO_MEISHOU, vIdx)) %>
        </td>
<% End If %>        
<% If aplngFcMode = G_CON_FC_MODE_NORMAL Or aplngFcMode = G_CON_FC_MODE_SVR Or apMeisaiDBResult.RecordTbl(IDX_TENPO_CD, vIdx) <> "99999" Then %>    
    <%'店舗CD,店舗名%>
        <td class="<%cwStr(xClass)%> cell_left" style="white-space:nowrap;" rowspan="2">
            <% If apMeisaiDBResult.RecordTbl(IDX_TENPO_CD, vIdx) <> "99999" Then %>   
                <%cwStr(apMeisaiDBResult.RecordTbl(IDX_TENPO_CD, vIdx)) %>
            <% End If %>
            <br><%cwStr(xTenpoMeishou)%>
        </td>
<% End If %>
    <%'速報ﾃﾞｰﾀ作成日時%>
        <td class="<%cwStr(xClass)%> cell_left" style="white-space:nowrap;" rowspan="2">
            <%Call asCreateHtml_MeisaiCell(IDX_SAKUSEI_NITIJI,vIdx) %>
        </td>
    <%'売上予算%>    
        <td class="<%cwStr(xClass)%> cell_right" style="white-space:nowrap;" rowspan="2">                                   
            <%Call asCreateHtml_MeisaiCell(IDX_YOSAN_KINGAKU,vIdx) %>                   
        </td>
    <%'未会計件数%>    
        <td class="<%cwStr(xClass)%> cell_right" style="white-space:nowrap;">
            <%Call asCreateHtml_MeisaiCell(IDX_MIKAIKEI_KENSUU,vIdx) %>
        </td>    
    <%'売上%>
        <td class="<%cwStr(xClass)%> cell_right" style="white-space:nowrap;" rowspan="2">
            <%Call asCreateHtml_MeisaiCell(IDX_URIAGE_KINGAKU,vIdx) %>
        </td>   
    <%'合計%>
        <td class="<%cwStr(xClass)%> cell_right" style="white-space:nowrap;" rowspan="2">
            <%Call asCreateHtml_MeisaiCell(IDX_GOUKEI,vIdx) %>
        </td>
    <%'達成率%>
        <td class="<%cwStr(xClass)%> cell_right" style="white-space:nowrap;" rowspan="2">
            <%Call asCreateHtml_MeisaiCell(IDX_TASSEIRITU,vIdx) %>
        </td>
    <%'組数%>    
        <td class="<%cwStr(xClass)%> cell_right" style="white-space:nowrap;">
            <%Call asCreateHtml_MeisaiCell(IDX_KUMISUU,vIdx) %>
        </td>    
    <%'組単価%>    
        <td class="<%cwStr(xClass)%> cell_right" style="white-space:nowrap;">
            <%Call asCreateHtml_MeisaiCell(IDX_KUMI_TANKA,vIdx) %>
        </td>
    <% If aplngTorikeshiKoumokuHhyoji = 1 Then %>    
        <%'ﾊﾝﾃﾞｨﾒﾆｭｰ取消%>            
            <td class="<%cwStr(xClass)%> cell_right" style="white-space:nowrap;">
                <%Call asCreateHtml_MeisaiCell(IDX_HANDHI_KENSUU,vIdx) %>
            </td>               
        <%'POSﾒﾆｭｰ取消%>   
            <td class="<%cwStr(xClass)%> cell_right" style="white-space:nowrap;">
                <%Call asCreateHtml_MeisaiCell(IDX_POS_KENSUU,vIdx) %>
            </td>   
        <%'会計前一括取消%>   
            <td class="<%cwStr(xClass)%> cell_right" style="white-space:nowrap;">
                <%Call asCreateHtml_MeisaiCell(IDX_KAIKEIMAE_KENSUU,vIdx) %>
            </td>
        <%'会計後一括取消%> 
            <td class="<%cwStr(xClass)%> cell_right" style="white-space:nowrap;">
                <%Call asCreateHtml_MeisaiCell(IDX_KAIKEIGO_KENSUU,vIdx) %>
            </td>
    <% End If %>  
    <%If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then %>
    <%'売上日報%>    
        <td class="<%cwStr(xClass)%> cell_center" style="white-space:nowrap;" rowspan="2">
            <% If apMeisaiDBResult.RecordTbl(IDX_SOKUHOU_HIBETU_FLG, vIdx) = "1" Then %>
                <input type="button" value="画面" style="border-radius:7px;background-color:brown;color:white;"
                    onclick="asOpenUriageNippou(<%cwStr(xKigyoCD)%>,<%cwStr(xTenpoCD)%>);" />
                <input type="button" value="帳票" style="border-radius:7px;background-color:green;color:white;"
                    onclick="asPreview_tar010(<%cwStr(xKigyoCD)%>,<%cwStr(xTenpoCD)%>);">
            <% Else %>
                &nbsp;
            <% End If %>
        </td>    
    <%'時間別売上%>
        <% If apMeisaiDBResult.RecordTbl(IDX_SOKUHOU_JIKANBETU_FLG, vIdx) = "1" Then %>   
            <td class="<%cwStr(xClass)%> cell_center" style="white-space:nowrap;" rowspan="2">
                <%If apMeisaiDBResult.RecordTbl(IDX_SOKUHOU_HIBETU_FLG, vIdx) = "1" Then %>
                    <input type="button" value="画面" style="border-radius:7px;background-color:brown;color:white;"
                        onclick="asOpenJikanbetuUriage(<%cwStr(xKigyoCD)%>,<%cwStr(xTenpoCD)%>);" />
                    <input type="button" value="帳票" style="border-radius:7px;background-color:green;color:white;"
                        onclick="asPreview_tar030(<%cwStr(xKigyoCD)%>,<%cwStr(xTenpoCD)%>);">
                <% Else %>
                    &nbsp;
                <% End If %>
            </td>
        <% ElseIf apMeisaiDBResult.RecordTbl(IDX_SOKUHOU_JIKANBETU_FLG, vIdx) = "0" Then %>            
            <td style="white-space:nowrap;" rowspan="2" class="cell_sokuhou_data_nashi">&nbsp;</td>
        <% ElseIf apMeisaiDBResult.RecordTbl(IDX_SOKUHOU_JIKANBETU_FLG, vIdx) = "2" Then %>   
            <td style="white-space:nowrap;" rowspan="2" class="cell_uriage_masuta_sai_ari">&nbsp;</td>            
        <% End If %>
    <%'ABC分析%>
        <% If apMeisaiDBResult.RecordTbl(IDX_SOKUHOU_MENUBETU_FLG, vIdx) = "1" Then %>
            <td class="<%cwStr(xClass)%> cell_center" style="white-space:nowrap;" rowspan="2">
                <% If apMeisaiDBResult.RecordTbl(IDX_SOKUHOU_HIBETU_FLG, vIdx) = "1" Then %>
                    <input type="button" value="画面" style="border-radius:7px;background-color:brown;color:white;"
                        onclick="asOpenABCbunseki(<%cwStr(xKigyoCD)%>,<%cwStr(xTenpoCD)%>);" />
                    <input type="button" value="帳票" style="border-radius:7px;background-color:green;color:white;"
                        onclick="asPreview_tar160(<%cwStr(xKigyoCD)%>,<%cwStr(xTenpoCD)%>);">
                <% Else %>
                    &nbsp;
                <% End If %>
            </td>
        <% ElseIf apMeisaiDBResult.RecordTbl(IDX_SOKUHOU_MENUBETU_FLG, vIdx) = "0" Then %>            
            <td style="white-space:nowrap;" rowspan="2" class="cell_sokuhou_data_nashi">&nbsp;</td>
        <% ElseIf apMeisaiDBResult.RecordTbl(IDX_SOKUHOU_MENUBETU_FLG, vIdx) = "2" Then %>    
            <td style="white-space:nowrap;" rowspan="2" class="cell_uriage_masuta_sai_ari">&nbsp;</td>            
        <% End If %>
    <%End If %>             
    <%'速報ﾃﾞｰﾀ取込%>    
        <td class="<%cwStr(xClass)%> cell_center" style="white-space:nowrap;" rowspan="2">
            <marquee class="marquee">
                <span class="status_success status_message" id="status_message_<%cwStr(apMeisaiDBResult.RecordTbl(IDX_ROW_NUMBER, vIdx))%>"></span>
            </marquee><br>
            <% If apMeisaiDBResult.RecordTbl(IDX_TORIKOMI_SHORI_STATUS, vIdx) = "0" Then %>
                <input type="button" class="torikomi_button" id="torikomi_button_<%cwStr(apMeisaiDBResult.RecordTbl(IDX_ROW_NUMBER, vIdx))%>" value="取　込" style="border-radius:5px;font-weight:700;background-color:lightsalmon;"
                    onclick="asExecuteTAPA9S(<%cwStr(xKigyoCD)%>,<%cwStr(xTenpoCD)%>,<%cwStr(P_CON_EXE_KICK)%>);">
            <% ElseIf apMeisaiDBResult.RecordTbl(IDX_TORIKOMI_SHORI_STATUS, vIdx) = "1" Then %>
                &nbsp;
            <% ElseIf apMeisaiDBResult.RecordTbl(IDX_TORIKOMI_SHORI_STATUS, vIdx) = "2" Then %>
                <marquee class="marquee"><span class="status_success">処理中</span></marquee>
            <% ElseIf apMeisaiDBResult.RecordTbl(IDX_TORIKOMI_SHORI_STATUS, vIdx) = "7" Then %>
                <span class="status_success">取込データ無し</span>
            <% ElseIf apMeisaiDBResult.RecordTbl(IDX_TORIKOMI_SHORI_STATUS, vIdx) = "8" Then %>
                <span class="status_error">異常終了</span>
            <% ElseIf apMeisaiDBResult.RecordTbl(IDX_TORIKOMI_SHORI_STATUS, vIdx) = "9" Then %>
                <span class="status_success">正常終了</span>
            <% End If %>
            <% If apMeisaiDBResult.RecordTbl(IDX_SOKUHOU_HIBETU_FLG, vIdx) = "1" And apMeisaiDBResult.RecordTbl(IDX_TORIKOMI_SHORI_STATUS, vIdx) <> "1" And apMeisaiDBResult.RecordTbl(IDX_TORIKOMI_SHORI_STATUS, vIdx) <> "2" Then %>
                <span class="torikomi_date" id="torikomi_date_<%cwStr(xKigyoCD)%>_<%cwStr(xTenpoCD)%>"><br>(<%cwStr(apMeisaiDBResult.RecordTbl(IDX_SAISHU_NITIJI, vIdx)) %>)</span>
            <% End If %>
        </td>
</tr>
<tr>
    <%'未会計金額%>    
        <td class="<%cwStr(xClass)%> cell_right" style="white-space:nowrap;">
            <%Call asCreateHtml_MeisaiCell(IDX_MIKAIKEI_KINGAKU,vIdx) %>
        </td>    
    <%'客数%>
        <td class="<%cwStr(xClass)%> cell_right" style="white-space:nowrap;">
            <%Call asCreateHtml_MeisaiCell(IDX_KYAKUSUU,vIdx) %>
        </td>    
    <%'客単価%>    
        <td class="<%cwStr(xClass)%> cell_right" style="white-space:nowrap;">
            <%Call asCreateHtml_MeisaiCell(IDX_KYAKU_TANKA,vIdx) %>
        </td>
    <% If aplngTorikeshiKoumokuHhyoji = 1 Then %>    
        <%'ﾊﾝﾃﾞｨﾒﾆｭｰ金額%>            
            <td class="<%cwStr(xClass)%> cell_right" style="white-space:nowrap;">
                <%Call asCreateHtml_MeisaiCell(IDX_HANDHI_KINGAKU,vIdx) %>
            </td>          
        <%'POSﾒﾆｭｰ金額%>   
            <td class="<%cwStr(xClass)%> cell_right" style="white-space:nowrap;">
                <%Call asCreateHtml_MeisaiCell(IDX_POS_KINGAKU,vIdx) %>
            </td>   
        <%'会計前一括金額%>    
            <td class="<%cwStr(xClass)%> cell_right" style="white-space:nowrap;">
                <%Call asCreateHtml_MeisaiCell(IDX_KAIKEIMAE_KINGAKU,vIdx) %>
            </td>   
        <%'会計後一括金額%>   
            <td class="<%cwStr(xClass)%> cell_right" style="white-space:nowrap;">
                <%Call asCreateHtml_MeisaiCell(IDX_KAIKEIGO_KINGAKU,vIdx) %>
            </td>
    <% End If %>    
</tr>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub

Sub asCreateHtml_MeisaiCell(ByVal vDataIndex,ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiCell()
'*  機能概要    : 明細セルの検索処理結果HTMLを出力する
'*  引数        : vDataIndex：取得したデータのインデックス
'*              : vIdx      ：インデックス
'*  備考        : 
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************
%>      
    <% If apMeisaiDBResult.RecordTbl(IDX_SOKUHOU_HIBETU_FLG, vIdx) = "1" And cfNullToDefault(apMeisaiDBResult.RecordTbl(vDataIndex, vIdx),"") <> "" Then %>       
        <% If vDataIndex = IDX_SAKUSEI_NITIJI Then %>
            <%cwStr(apMeisaiDBResult.RecordTbl(vDataIndex, vIdx)) %>
        <% ElseIf vDataIndex = IDX_TASSEIRITU Then %>
            <%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(vDataIndex, vIdx),2)) %>%
        <% Else %>
            <%cwStr(FormatNumber(apMeisaiDBResult.RecordTbl(vDataIndex, vIdx),0)) %>    
        <% End If %>
    <% Else %>
        &nbsp;
    <% End If %>
<%
End Sub

Function afGetReducedTaxRateStartDate()
'************************************************************************
'*  関数名      : Function afGetReducedTaxRateStartDate
'*  機能概要    : 軽減税率開始日を取得する
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 19.8.29 No.18_015 軽減税率対応⑥売上管理 by 廣瀬
'************************************************************************
    Dim xSql
    Dim xResultCode

	afGetReducedTaxRateStartDate = False

	xSql = " SELECT 軽減税率開始日 FROM M_ｺﾝﾄﾛｰﾙ WITH(NOLOCK) WHERE ID = 1"

    xResultCode = cfSelectFirstData_CPT(xSql, Nothing, apstrReducedTaxRateStartDate, "afGetReducedTaxRateStartDate(kensakuLoad_meisai.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
        afGetReducedTaxRateStartDate = True
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
		Exit Function
    End Select

End Function
%>
