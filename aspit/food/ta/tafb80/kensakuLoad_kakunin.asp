<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tafb80/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_kakunin.asp
'*  機能概要    : 確認画面表示時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
'************************************************************************
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not(cfSessionCheck_t) Then
        Err.Raise 9999, , "Session Timeout"
	End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    agstrLogName                = apRequestDataMap.GetStr("strLogName")
    aplngOutputOrder            = apRequestDataMap.GetLng("lngOutputOrder", P_CON_OUTPUT_ORDER_ERROR_DATE)
    apblnIsError                = apRequestDataMap.GetBool("blnIsError")
    apstrWorkCreateDate         = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    aplngCurrentPage            = apRequestDataMap.GetLng("lngCurrentPage", 1)
    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    If apstrSourceId = "" Then
        Call csCollectOperationLog("確認表示")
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
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
'************************************************************************
    
    If apblnIsError Then
        'エラー動作の確認
        aplngResultCode = G_CON_RESULT_CODE_NG
        Exit Sub
    End If
    
    '--------------------------------------------------------
    ' 画面の内容をワークテーブルに反映
    '--------------------------------------------------------
    If Not afUpdateWork_Input() Then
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


Function afUpdateWork_Input()
'************************************************************************
'*  関数名      : Function afUpdateWork_Input
'*  機能概要    : 画面の内容をワークテーブルに反映
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
'************************************************************************
    Dim xlngRecordCnt
    Dim xIdx
    
    afUpdateWork_Input = False
    
    xlngRecordCnt = apRequestDataMap.GetLng("lngRecordCnt", 0)
    Call csOutputLogDebug("afUpdateWork_Input(kensakuLoad_kakunin.asp)", err.Description & ":xlngRecordCnt=" & xlngRecordCnt, agblnDebugMode)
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
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
'************************************************************************
    Dim xlngCode
    Dim xlngReFetchFlg
    Dim xlngDeleteFlg
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateWork_Input_Sub = False
    
    xlngCode                = apRequestDataMap.GetLng("lngCode_" & vIdx, 0)
    xlngReFetchFlg          = apRequestDataMap.GetLng("blnReFetchFlg_" & vIdx, 0)
    xlngDeleteFlg           = apRequestDataMap.GetLng("blnDeleteFlg_" & vIdx, 0)
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WA_POSデータ再取込] SET"
    xSql = xSql & " [再取込指示ﾌﾗｸﾞ] = ?"
    Call xParameterList.AddNumeric(xlngReFetchFlg, 1, 0)        '再取込指示フラグ, numeric(1, 0)
    xSql = xSql & ",[削除フラグ] = ?"
    Call xParameterList.AddNumeric(xlngDeleteFlg, 1, 0)         '削除フラグ, numeric(1, 0)
    xSql = xSql & " WHERE [SESSIONID] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    xSql = xSql & " AND [作成日時] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    xSql = xSql & " AND [ｻｰﾊﾞｰ名] = ?"
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & " AND [処理ID] = ?"
    Call xParameterList.AddVarchar(xlngCode, 32)                '処理ID, varchar(32)
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_Input_Sub(kensakuLoad_kakunin.asp)")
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


Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetWorkDataList = False
    
    Set xParameterList = New ParameterList
    'SQL文(件数取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " COUNT(*) AS 件数"
    xSql = xSql & " FROM [WA_POSデータ再取込] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [ｻｰﾊﾞｰ名] = ?"
    xSql = xSql & " AND ([再取込指示ﾌﾗｸﾞ] = 1 OR [削除ﾌﾗｸﾞ] = 1) "
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_kakunin.asp)")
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
    xParameterList.Clear()
    
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "  * "
    xSql = xSql & "FROM  ( "
    
    xSql = xSql & "SELECT "
    xSql = xSql & "   ROW_NUMBER() OVER "
    xSql = xSql & "   ( ORDER BY"
    Select Case aplngOutputOrder
    Case P_CON_OUTPUT_ORDER_POS
    xSql = xSql & " [POS種別] "
    Case P_CON_OUTPUT_ORDER_KIGYO_TENPO
    xSql = xSql & " [取込企業CD] "
    xSql = xSql & ",[取込店舗CD] "
    Case P_CON_OUTPUT_ORDER_ERROR_DATE
    xSql = xSql & " [取込処理日時] DESC "
    End Select
    xSql = xSql & " ) AS 行番号"

    xSql = xSql & ",[処理ID] "                '1
    xSql = xSql & ",[POS種別] "               '2
    xSql = xSql & ",[POS種別名称] "           '3
    xSql = xSql & ",[取込処理日時] "          '4
    xSql = xSql & ",[処理ｽﾃｰﾀｽ] "             '5
    xSql = xSql & ",[処理ｽﾃｰﾀｽ名称] "         '6
    xSql = xSql & ",[売上日] "                '7
    xSql = xSql & ",[ﾌｧｲﾙ名] "                '8
    xSql = xSql & ",[ﾌｧｲﾙﾊﾟｽ] "               '9
    xSql = xSql & ",[ｴﾗｰ内容] "               '10
    xSql = xSql & ",[取込企業CD] "            '11
    xSql = xSql & ",[取込企業名称] "          '12
    xSql = xSql & ",[取込店舗CD] "            '13
    xSql = xSql & ",[取込店舗名称] "          '14
    xSql = xSql & ",[画面指定企業CD] "        '15
    xSql = xSql & ",[画面指定企業名称] "      '16
    xSql = xSql & ",[画面指定店舗CD] "        '17
    xSql = xSql & ",[画面指定店舗名称] "      '18
    xSql = xSql & ",[再取込方法区分] "        '19
    xSql = xSql & ",[再取込指示ﾌﾗｸﾞ] "        '20
    xSql = xSql & ",[削除ﾌﾗｸﾞ] "              '21
    xSql = xSql & ",[再取込情報指定ﾌﾗｸﾞ] "    '22
    xSql = xSql & ",[再取込処理日時] "        '23
    xSql = xSql & ",[再取込処理ﾕｰｻﾞID] "      '24

    xSql = xSql & " FROM [WA_POSデータ再取込] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ? "
    xSql = xSql & " AND [作成日時] = ? "
    xSql = xSql & " AND [ｻｰﾊﾞｰ名] = ? "
    
    xSql = xSql & "  ) TMP_POSデータ再取込 "
    xSql = xSql & " WHERE [再取込指示ﾌﾗｸﾞ] = 1 OR [削除ﾌﾗｸﾞ] = 1 "
    xSql = xSql & " ORDER BY [行番号]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    
    Set apKakuninDBResult = cfSelectArrayData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_kakunin.asp)")
    Select Case apKakuninDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apKakuninDBResult.IsSystemRetryPossible() Then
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
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
'************************************************************************
    If apstrSourceId = "" Then
        '検索ボタン押下時
%>

<% Call asCreateHtml_MeisaiSearch_Result() %>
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
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
'************************************************************************
    Dim xMaxPage            '総ページ数
    Dim xVisibleBtnPrev     '前ページボタン表示スタイル
    Dim xVisibleBtnNext     '次ページボタン表示スタイル
    Dim xIdx
%>

<table class="tbl_radius tbl_shadow tbl_border">
<%
Call asCreateHtml_MeisaiSearch_TableHeader()
If apKakuninDBResult.RecordCnt > 0 Then
    For xIdx = 0 To apKakuninDBResult.RecordCnt - 1
        Call asCreateHtml_MeisaiSearch_TableField(xIdx)
    Next
End If
%>
</table>
<input type="hidden" id="hidMeisaiSearchResult" value="0" />
<input type="hidden" id="strWorkCreateDate"     value="<% cwStr(apstrWorkCreateDate) %>" />
<input type="hidden" id="hidCurrentPage"        value="<% cwStr(aplngCurrentPage) %>" />
<input type="hidden" id="hidMaxPage"            value="<% cwStr(xMaxPage) %>" />
<input type="hidden" id="strSourceId" />
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
'************************************************************************
%>
<tr>
    <td class="cell_header2 cell_center" width="40px" nowrap>ID</td>
    <td class="cell_header2 cell_center" width="120px" nowrap>取込エラー日時</td>
    <td class="cell_header2 cell_center" width="120px" nowrap>ファイル名</td>
    <td class="cell_header2 cell_center" width="70px" nowrap>POS種別</td>
    <td class="cell_header2 cell_center" width="70px" nowrap>売上日</td>
    <td class="cell_header2 cell_center" width="220px" nowrap>企業名(店舗名)</td>
    <td class="cell_header2 cell_center" width="60px" nowrap>処理内容</td>
    <td class="cell_header2 cell_center" width="220px" nowrap>エラー内容</td>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
'************************************************************************
    Const IDX_ID                        = 1  '処理ID
    Const IDX_POS_TYPE                  = 2  'POS種別
    Const IDX_POS_TYPE_NAME             = 3  'POS種別名称
    Const IDX_FETCH_PROCESS_DATE        = 4  '取込処理日時
    Const IDX_PROCESS_STATUS            = 5  '処理ｽﾃｰﾀｽ
    Const IDX_PROCESS_STATUS_NAME       = 6  '処理ｽﾃｰﾀｽ名称
    Const IDX_URIAGEBI                  = 7  '売上日
    Const IDX_FILE_NAME                 = 8  'ﾌｧｲﾙ名
    Const IDX_FILE_PATH                 = 9  'ﾌｧｲﾙﾊﾟｽ
    Const IDX_ERROR_CONTENT             = 10 'ｴﾗｰ内容
    Const IDX_FETCH_KIGYO_CD            = 11 '取込企業CD
    Const IDX_FETCH_KIGYO_NAME          = 12 '取込企業名称
    Const IDX_FETCH_TENPO_CD            = 13 '取込店舗CD
    Const IDX_FETCH_TENPO_NAME          = 14 '取込店舗名称
    Const IDX_DISPLAY_KIGYO_CD          = 15 '画面指定企業CD
    Const IDX_DISPLAY_KIGYO_NAME        = 16 '画面指定企業名称
    Const IDX_DISPLAY_TENPO_CD          = 17 '画面指定店舗CD
    Const IDX_DISPLAY_TENPO_NAME        = 18 '画面指定店舗名称
    Const IDX_RE_FETCH_METHOD_KUBUN     = 19 '再取込方法区分
    Const IDX_RE_FETCH_SHITEI_FLG       = 20 '再取込指示ﾌﾗｸﾞ
    Const IDX_DELETE_FLG                = 21 '削除ﾌﾗｸﾞ
    Const IDX_RE_FETCH_INFO_SHITEI_FLG  = 22 '再取込情報指定ﾌﾗｸﾞ
    Const IDX_RE_FETCH_PROCESS_DATE     = 23 '再取込処理日時
    Const IDX_RE_FETCH_PROCESS_USER_ID  = 24 '再取込処理ﾕｰｻﾞID
%>
<tr>
    
    <td class="cell_field cell_right" nowrap>
        <%cwStr(apKakuninDBResult.RecordTbl(IDX_ID, vIdx)) %>
    </td>
    <td class="cell_field cell_center" nowrap>
        <%cwStr(apKakuninDBResult.RecordTbl(IDX_FETCH_PROCESS_DATE, vIdx)) %>
    </td>
    <td class="cell_field cell_left" nowrap>
        <%cwStr(apKakuninDBResult.RecordTbl(IDX_FILE_NAME, vIdx)) %>
    </td>
    <td class="cell_field cell_left" nowrap>
        <%cwStr(apKakuninDBResult.RecordTbl(IDX_POS_TYPE_NAME, vIdx)) %>
    </td>
    <td class="cell_field cell_center" nowrap>
        <%cwStr(apKakuninDBResult.RecordTbl(IDX_URIAGEBI, vIdx)) %>
    </td>
    <td class="cell_field cell_left" nowrap>
        <%If CLng(apKakuninDBResult.RecordTbl(IDX_DISPLAY_KIGYO_CD, vIdx)) <> 0 Then %> 
            <span style="color:red;font-weight:bold;"><%cwStr(apKakuninDBResult.RecordTbl(IDX_DISPLAY_KIGYO_NAME, vIdx)) %>(<%cwStr(apKakuninDBResult.RecordTbl(IDX_DISPLAY_TENPO_NAME, vIdx)) %>)</span>
        <%ElseIf CLng(apKakuninDBResult.RecordTbl(IDX_FETCH_KIGYO_CD, vIdx)) <> 0 Then %> 
            <%cwStr(apKakuninDBResult.RecordTbl(IDX_FETCH_KIGYO_NAME, vIdx)) %>(<%cwStr(apKakuninDBResult.RecordTbl(IDX_FETCH_TENPO_NAME, vIdx)) %>)
        <%End If %> 
    </td>
    <td class="cell_field cell_center" nowrap>
        <%If CLng(apKakuninDBResult.RecordTbl(IDX_RE_FETCH_SHITEI_FLG, vIdx)) = 1 Then %> 
            再取込
        <%ElseIf CLng(apKakuninDBResult.RecordTbl(IDX_DELETE_FLG, vIdx)) = 1 Then %> 
            削除
        <%End If %> 
    </td>
    <td class="cell_field cell_left" nowrap>
        <%cwStr(apKakuninDBResult.RecordTbl(IDX_ERROR_CONTENT, vIdx)) %>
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
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub
%>
