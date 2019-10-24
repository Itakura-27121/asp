<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfk60/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_meisai.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
'************************************************************************
    
    Dim aplngSelectTenpoCode
    Dim aplngSelectTenpoDisplayCode
    Dim aplngSelectTenpoDisplayName
    Dim aplngDelSelectTenpoCode
    Dim aplngDelShiiresakiGroupCode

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
    aplngFcMode                 = apRequestDataMap.GetStr("idSelect_Common_Mode")                                       'fc設定
    apstrGroupCodeFrom          = apRequestDataMap.GetStr("strGroupCodeFrom")                                           '検索ｸﾞﾙｰﾌﾟCDFrom
    apstrGroupCodeTo            = apRequestDataMap.GetStr("strGroupCodeTo")                                             '検索ｸﾞﾙｰﾌﾟCDTo
    apstrGroupCode              = apRequestDataMap.GetStr("strGroupCode")                                               '検索ｸﾞﾙｰﾌﾟCDエリア
    aplngGroupCodeMethod        = apRequestDataMap.GetLng("lngGroupCodeShiteiMethod", G_CON_SHITEI_METHOD_VALUE)        'ｸﾞﾙｰﾌﾟCD検索方式
    apstrGroupName              = apRequestDataMap.GetStr("strGroupName")                                               '検索ｸﾞﾙｰﾌﾟ名称
    aplngSelectTenpoDisplayCode = apRequestDataMap.GetLng("lngTenpo", 1)                                                '検索店舗表示順    
    aplngDelSelectTenpoCode     = apRequestDataMap.GetLng("hidSearchTenpoCD", 0)                                        '削除店舗CD
    aplngDelShiiresakiGroupCode = apRequestDataMap.GetLng("hidDelShiiresakiGroupCD", 0)                                 '削除仕入先ｸﾞﾙｰﾌﾟCD
    aplngCurrentPage            = apRequestDataMap.GetLng("lngCurrentPage", 1)                                          '指定ページ
    agstrLogName                = apRequestDataMap.GetStr("strLogName")                                                 'ログ名
    apblnIsError                = apRequestDataMap.GetBool("blnIsError")                                                'エラー判定
    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")                                                '呼び元名称
    apstrKitenDay               = apRequestDataMap.GetStr("hidKitenDay")                                                '基点日
    If apstrSourceId = "idMeisaiDelete" Then
        aplngResultCode = P_CON_RESULT_CODE_DELETE
    Else
        aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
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
    If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Or aplngResultCode = P_CON_RESULT_CODE_DELETE Then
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
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
'************************************************************************
    
    If apblnIsError Then
        'エラー動作の確認
        aplngResultCode = G_CON_RESULT_CODE_NG
        Exit Sub
    End If
    
    If apstrSourceId = "" Then
        '店舗CD取得
        If Not apblnIsTenpo Then    
            aplngSelectTenpoCode = afGetTenpoCd(aplngLogonKigyoCd, aplngSelectTenpoDisplayCode)
            aplngSelectTenpoDisplayName = afGetTenpoName(aplngLogonKigyoCd, aplngSelectTenpoCode)
        Else
            aplngSelectTenpoCode = aplngLogonTenpoCd
        End If
    ElseIf apstrSourceId = "idMeisaiDelete" Then
        '店舗CD取得
        aplngSelectTenpoCode = aplngDelSelectTenpoCode
    End If

    '--------------------------------------------------------
    ' 明細表示用データを取得
    '--------------------------------------------------------

    If apstrSourceId = "idMeisaiDelete" Then
        If Not afDeleteShiiresakiGroupMaster() Then
            Exit Sub
        End If
    End If

    If Not afGetShiiresakiGroupMasterDataList() Then
        Exit Sub
    End If
    If apstrSourceId = "" And aplngDataCount = 0 Then
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
    End If
    
End Sub

Function afDeleteShiiresakiGroupMaster()
'************************************************************************
'*  関数名      : Function afDeleteShiiresakiGroupMaster
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteShiiresakiGroupMaster = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM M_発注用仕入先ｸﾞﾙｰﾌﾟ "
    xSql = xSql & " WHERE M_発注用仕入先ｸﾞﾙｰﾌﾟ.企業CD = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)                 '企業CD, numeric(8, 0)
    xSql = xSql & " AND M_発注用仕入先ｸﾞﾙｰﾌﾟ.店舗CD = ?"    
    Call xParameterList.AddNumeric(aplngSelectTenpoCode, 4, 0)              '店舗CD, numeric(4, 0)
    xSql = xSql & " AND M_発注用仕入先ｸﾞﾙｰﾌﾟ.仕入先ｸﾞﾙｰﾌﾟCD = ?"    
    Call xParameterList.AddNumeric(aplngDelShiiresakiGroupCode, 4, 0)       '仕入先ｸﾞﾙｰﾌﾟCD, numeric(4, 0)
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteShiiresakiGroupMaster(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afDeleteShiiresakiGroupMaster = True
    Case Else
        'SQL_NG
        afDeleteShiiresakiGroupMaster = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afDeleteShiiresakiGroupMaster = True
    
End Function

Function afGetShiiresakiGroupMasterDataList()
'************************************************************************
'*  関数名      : Function afGetShiiresakiGroupMasterDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx

    afGetShiiresakiGroupMasterDataList = False
        
    Set xParameterList = New ParameterList
    
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & " M_発注用仕入先ｸﾞﾙｰﾌﾟ.仕入先ｸﾞﾙｰﾌﾟCD "            '0
    xSql = xSql & "   , M_発注用仕入先ｸﾞﾙｰﾌﾟ.仕入先ｸﾞﾙｰﾌﾟ名称 "      '1
    xSql = xSql & "   , COUNT(仕入先_TMP.表示用仕入先CD) AS 件数 "   '2
    xSql = xSql & " FROM M_発注用仕入先ｸﾞﾙｰﾌﾟ WITH (NOLOCK) "
    xSql = xSql & "   LEFT JOIN ( "

    Call afCreateSqlShiiresaki(xSql _
                                    ,xParameterList _
                                    ,aplngSelectTenpoCode _
                                    ,apstrKitenDay _   
                                    , False)   
    
    xSql = xSql & "           ) AS 仕入先_TMP "
    xSql = xSql & " 		ON M_発注用仕入先ｸﾞﾙｰﾌﾟ.仕入先CD = 仕入先_TMP.表示用仕入先CD "

    xSql = xSql & " WHERE M_発注用仕入先ｸﾞﾙｰﾌﾟ.企業CD = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)               '企業CD, numeric(8, 0)
    xSql = xSql & " AND M_発注用仕入先ｸﾞﾙｰﾌﾟ.店舗CD = ?"    
    Call xParameterList.AddNumeric(aplngSelectTenpoCode, 4, 0)        '店舗CD, numeric(4, 0)

    Select Case aplngGroupCodeMethod
    Case G_CON_SHITEI_METHOD_VALUE
        If apstrGroupCodeFrom <> "" Then
            xSql = xSql & " AND M_発注用仕入先ｸﾞﾙｰﾌﾟ.仕入先ｸﾞﾙｰﾌﾟCD = ?"
            Call xParameterList.AddNumeric(apstrGroupCodeFrom, 4, 0)    '仕入先ｸﾞﾙｰﾌﾟCD, numeric(4, 0)
        End If
    Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
        If apstrGroupCodeFrom <> "" Then
            xSql = xSql & " AND CONVERT(Varchar, M_発注用仕入先ｸﾞﾙｰﾌﾟ.仕入先ｸﾞﾙｰﾌﾟCD) LIKE ?"
            Call xParameterList.AddVarchar(apstrGroupCodeFrom & "%", 5) '仕入先ｸﾞﾙｰﾌﾟCD, numeric(4, 0)
        End If
    Case G_CON_SHITEI_METHOD_RANGE
        If apstrGroupCodeFrom <> "" Then
            xSql = xSql & " AND M_発注用仕入先ｸﾞﾙｰﾌﾟ.仕入先ｸﾞﾙｰﾌﾟCD >= ?"
            Call xParameterList.AddNumeric(apstrGroupCodeFrom, 4, 0)    '仕入先ｸﾞﾙｰﾌﾟCD, numeric(4, 0)
        End If
        If apstrGroupCodeTo <> "" Then
            xSql = xSql & " AND M_発注用仕入先ｸﾞﾙｰﾌﾟ.仕入先ｸﾞﾙｰﾌﾟCD <= ?"
            Call xParameterList.AddNumeric(apstrGroupCodeTo, 4, 0)      '仕入先ｸﾞﾙｰﾌﾟCD, numeric(4, 0)
        End If
    Case G_CON_SHITEI_METHOD_MULTIPLE
        If apstrGroupCode <> "" Then
            xArray = Split(apstrGroupCode, vbLf)
            xSql = xSql & " AND M_発注用仕入先ｸﾞﾙｰﾌﾟ.仕入先ｸﾞﾙｰﾌﾟCD IN ("
            For xIdx = 0 To UBound(xArray)
                If xIdx > 0 Then
                    xSql = xSql & ", ?"
                Else
                    xSql = xSql & "?"
                End If
                Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 4, 0)        '仕入先ｸﾞﾙｰﾌﾟCD, numeric(4, 0)
            Next
            xSql = xSql & ")"
        End If
    End Select

    If apstrGroupName <> "" Then
        xSql = xSql & " AND M_発注用仕入先ｸﾞﾙｰﾌﾟ.仕入先ｸﾞﾙｰﾌﾟ名称 LIKE ? "
        Call xParameterList.AddVarchar("%" & apstrGroupName & "%", 52)  '仕入先ｸﾞﾙｰﾌﾟ名称, varchar(50)
    End If

    xSql = xSql & " GROUP BY "
    xSql = xSql & "   M_発注用仕入先ｸﾞﾙｰﾌﾟ.仕入先ｸﾞﾙｰﾌﾟCD "
    xSql = xSql & "   , M_発注用仕入先ｸﾞﾙｰﾌﾟ.仕入先ｸﾞﾙｰﾌﾟ名称 "
    xSql = xSql & " ORDER BY 仕入先ｸﾞﾙｰﾌﾟCD "

    Set apMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "afGetShiiresakiGroupMasterDataList(kensakuLoad_meisai.asp)")
    Select Case apMeisaiDBResult.Code
    Case SQL_SUCCESS
        aplngDataCount = CLng(apMeisaiDBResult.RecordCnt)
    Case SQL_DATA_NONE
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
    
    afGetShiiresakiGroupMasterDataList = True
    
End Function


Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
'************************************************************************
    If apstrSourceId = "" Then
        '検索ボタン押下時
%>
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
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
'************************************************************************
    Dim xVisibleBtnPrev     '前ページボタン表示スタイル
    Dim xVisibleBtnNext     '次ページボタン表示スタイル
    Dim xIdx

%>
<br />
<table class="tbl_radius tbl_shadow tbl_border">
<%
Call asCreateHtml_MeisaiSearch_TableHeader()
If apMeisaiDBResult.RecordCnt > 0 Then
    For xIdx = 0 To apMeisaiDBResult.RecordCnt - 1
        Call asCreateHtml_MeisaiSearch_TableField(xIdx)
    Next
End If
%>
</table>
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(aplngResultCode) %>" />
<input type="hidden" id="lngRecordCnt"          value="<% cwStr(apMeisaiDBResult.RecordCnt) %>" />
<input type="hidden" id="hidCurrentPage"        value="<% cwStr(aplngCurrentPage) %>" />
<input type="hidden" id="hidKitenDay"           value="<% cwStr(apstrKitenDay) %>" />
<input type="hidden" id="strSourceId" />

<input type="hidden" id="hidSearchTenpoCD"            value="<% cwStr(aplngSelectTenpoCode) %>" />
<input type="hidden" id="hidSelectTenpoDisplayCode"   value="<% cwStr(aplngSelectTenpoDisplayCode) %>" />
<input type="hidden" id="hidSelectTenpoDisplayName"   value="<% cwStr(aplngSelectTenpoDisplayName) %>" />
<input type="hidden" id="hidDelShiiresakiGroupCD" />

<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
'************************************************************************
%>
<tr>
    <td class="cell_header cell_center" width="40px" nowrap>コード</td>
    <td class="cell_header cell_center" width="220px" nowrap>仕入先グループ名称</td>
    <td class="cell_header cell_center" width="120px" nowrap>選択</td>
    <td class="cell_header cell_center" width="80px" nowrap>削除</td>
<%
End Sub
    

Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
'************************************************************************
    Const IDX_GROUP_CODE                = 0
    Const IDX_GROUP_NAME                = 1
    Const IDX_GROUP_SHIIRESAKI_COUNT    = 2
%>
<tr>

    <td class="cell_field cell_right" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_GROUP_CODE, vIdx)) %>
    </td>
    <td class="cell_field cell_left" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_GROUP_NAME, vIdx)) %>
    </td>
    <td class="cell_field cell_center" nowrap>
        <span class="forLinkText" onclick="asOpenPopupInsertLayer(2,'<% cwStr(apMeisaiDBResult.RecordTbl(IDX_GROUP_CODE, vIdx)) %>', '<% cwStr(apMeisaiDBResult.RecordTbl(IDX_GROUP_NAME, vIdx)) %>', '<% cwStr(aplngSelectTenpoCode) %>' )">
            仕入先選択(<% cwStr(apMeisaiDBResult.RecordTbl(IDX_GROUP_SHIIRESAKI_COUNT, vIdx)) %>件)
        </span>
    </td>
    <td class="cell_field cell_center" nowrap>
        <div style="width: 100%">
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_DELETE2) %>" name="imgMeisaiDelete" class="img_button" id="idMeisaiDelete_<% cwStr(vIdx) %>")"
            alt="削除" title="削除" onclick="asDelete_MeisaiSearch(<% cwStr(apMeisaiDBResult.RecordTbl(IDX_GROUP_CODE, vIdx)) %>)"/>
        </div>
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
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub
%>
