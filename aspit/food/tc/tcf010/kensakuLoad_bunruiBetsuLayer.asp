<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tcf010/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_bunruiBetsuLayer.asp
'*  機能概要    : 商品分類別表示レイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'*              : Rev 16.5.24  追加対応（SKUの計算式変更） by 吉村
'************************************************************************
    Dim aplngSKU
    Dim apDBResult
    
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
    agstrLogName            = apRequestDataMap.GetStr("strLogName")
    apstrMenuWorkCreateDate = apRequestDataMap.GetStr("strMenuWorkCreateDate")
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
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
        Call asCreateHtml_BunruiBetsuLayer()
    Else
        Call asCreateHtml_BunruiBetsuLayer_Error()
    End If
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'*              : Rev 16.5.24  追加対応（SKUの計算式変更） by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    '--------------------------------------------------------
    ' データ取得処理
    '--------------------------------------------------------
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " COUNT(*) AS SKU"
    xSql = xSql & " FROM [WC_日別生産計画] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND ([店内生産数] > 0 OR [持込み数] > 0)"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrMenuWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "asAjaxMain(kensakuLoad_bunruiBetsuLayer.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        aplngSKU = cfTryCLng(xDBResult.RecordTbl(0,0), 0)
    Case SQL_DATA_NONE
        Call csOutputSqlLogError_Param("asAjaxMain(kensakuLoad_bunruiBetsuLayer.asp):SQL_DATA_NONE", xSql, xParameterList)
        aplngResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Sub
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Sub
    End Select
    xParameterList.Clear()
    
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [ﾒﾆｭｰ部門CD]"
    xSql = xSql & ",[ﾒﾆｭｰ部門名称]"
    xSql = xSql & ",SUM(ISNULL([店内生産数],0) + ISNULL([持込み数], 0)) AS 数量"
    xSql = xSql & " FROM [WC_日別生産計画] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " GROUP BY"
    xSql = xSql & " [ﾒﾆｭｰ部門CD]"
    xSql = xSql & ",[ﾒﾆｭｰ部門名称]"
    xSql = xSql & " ORDER BY"
    xSql = xSql & " [ﾒﾆｭｰ部門CD]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrMenuWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    
    Set apDBResult = cfSelectArrayData(xSql, xParameterList, "asAjaxMain(kensakuAjax_ruikeiLayer.asp)")
    Select Case apDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Sub


Sub asCreateHtml_BunruiBetsuLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_BunruiBetsuLayer()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
Dim xAmountTotal
Dim xRate
Dim xIdx
    xAmountTotal = 0
%>
<div id="divResult_BunruiBetsuLayer" style="margin-top: 10px;width:<% cwStr(apDBResult.RecordCnt * 100 + 270) %>px">
    <table style="padding: 0px">
    <tr>
        <td class="cell_nopadding">
            <table class="tbl_radius tbl_shadow tbl_border">
            <tr>
                <td class="cell_header cell_center" width="60px">
                    ＳＫＵ
                </td>
                <td class="cell_field cell_right" width="100px" nowrap>
                    <% cwStr(aplngSKU) %>
                </td>
            </tr>
            </table>
        </td>
    </tr>
    <tr>
        <td class="cell_nopadding">
            <table class="tbl_radius tbl_shadow tbl_border">
            <tr>
                <td class="cell_header cell_center" width="60px">
                    商品分類
                </td>
                <%
                If apDBResult.RecordCnt > 0 Then
                    For xIdx = 0 To apDBResult.RecordCnt - 1
                %>
                <td class="cell_header2 cell_center" width="100px">
                    <% cwStr(apDBResult.RecordTbl(1, xIdx)) %>
                </td>
                <%
                    Next
                End If
                %>
                <td class="cell_header2 cell_center" width="<% cwStr(cfIIf(apDBResult.RecordCnt > 1, "80px", "100px")) %>" nowrap>
                    合計
                </td>
            </tr>
            <tr>
                <td class="cell_header cell_center" width="60px">
                    数量
                </td>
                <%
                If apDBResult.RecordCnt > 0 Then
                    For xIdx = 0 To apDBResult.RecordCnt - 1
                %>
                <td class="cell_field cell_right" width="100px">
                    <% cwStr(apDBResult.RecordTbl(2, xIdx)) %>
                </td>
                <%
                        xAmountTotal = xAmountTotal + cfTryCLng(apDBResult.RecordTbl(2, xIdx), 0)
                    Next
                End If
                %>
                <td class="cell_field cell_right" width="80px">
                    <% cwStr(xAmountTotal) %>
                </td>
            </tr>
            <tr>
                <td class="cell_header cell_center" width="60px">
                    比率
                </td>
                <%
                If apDBResult.RecordCnt > 0 Then
                    xAmountTotal = CCur(xAmountTotal)
                    For xIdx = 0 To apDBResult.RecordCnt - 1
                        xRate = 0
                        If xAmountTotal <> 0 Then
                            xRate = cfTryCCur(apDBResult.RecordTbl(2, xIdx), 0) * 100 / xAmountTotal
                        End If
                %>
                <td class="cell_field cell_right" width="100px">
                    <% cwStr(afFormatCommaRate(xRate, 0)) %>
                </td>
                <%
                    Next
                End If
                %>
                <td class="cell_field cell_right" width="80px">
                    <% cwStr(afFormatCommaRate(cfIIf(xAmountTotal > 0, 100, 0), 0)) %>
                </td>
            </tr>
            </table>
        </td>
    </tr>
    </table>
</div>
<%
End Sub

Sub asCreateHtml_BunruiBetsuLayer_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_BunruiBetsuLayer_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
Dim xMessage
    Select Case aplngResultCode
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        xMessage = MSG_ERR001
    Case Else
        xMessage = MSG_ERR057
    End Select
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<div id="idMessageBlock_RuikeiLayer" class="messageBlock" style="width:100%; padding: 20px 20px 0px 20px;">
    <div id="spanMessage_RuikeiLayer" class="forMessage"><% Response.Write xMessage %></div>
</div>
<%  
End Sub
%>
