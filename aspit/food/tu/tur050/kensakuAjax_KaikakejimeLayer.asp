<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tur050/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_KaikakejimeLayer.asp
'*  機能概要    :買掛締状況一覧レイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'*              : Rev 19.10.8  取引していない企業を買掛締状況一覧から除外する対応(help-4424)  by 白水
'*              : Rev 24.1.4   V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 吉村
'************************************************************************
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
    Set apRequestDataMap    = New RequestDataMap
    agstrLogName            = apRequestDataMap.GetStr("strLogName")
    aplngSelKigyoCd         = apRequestDataMap.GetStr("lngKigyo")

    aplngResultCode         = G_CON_RESULT_CODE_SUCCESSFUL
    
    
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
        Call asCreateHtml_KaikakejimeLayer()
    Else
        Call asCreateHtml_KaikakejimeLayer_Error()
    End If
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'*              : Rev 19.10.8  取引していない企業を買掛締状況一覧から除外する対応(help-4424)  by 白水
'*              : Rev 24.1.4   V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    Dim xMinDate

    Dim xIdx
    Dim xArray

    xMinDate = left(cfFormatDateYMD(dateadd("yyyy",-2,cfSetDatetime())),4) + "/01/01"

    '--------------------------------------------------------
    ' データ取得処理
    '--------------------------------------------------------

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    If apblnIsChoai Then
        '帳合仕入先の場合
        xSql = xSql & "SELECT"
        xSql = xSql & " [M_企業].[企業CD]"
        xSql = xSql & ",[M_企業].[企業略称]"
        xSql = xSql & ",CASE WHEN ? <= MAX([S_買掛締F].[買掛締年月日]) THEN MAX([S_買掛締F].[買掛締年月日]) ELSE NULL END AS 買掛締年月日_最大"
        Call xParameterList.AddVarchar(xMinDate, 10)
        xSql = xSql & ",[M_企業仕入先].[仕入先CD]"
        xSql = xSql & ",[M_企業仕入先].[仕入先略称]"
        xSql = xSql & " FROM [M_企業仕入先] WITH(NOLOCK)"
        xSql = xSql & " INNER JOIN [M_企業] WITH(NOLOCK)"
        xSql = xSql & " ON [M_企業].[企業CD] = [M_企業仕入先].[企業CD]"
        xSql = xSql & " LEFT JOIN [S_買掛締F] WITH(NOLOCK)"
        xSql = xSql & " ON [S_買掛締F].[企業CD] = [M_企業仕入先].[企業CD]"
        xSql = xSql & " AND [S_買掛締F].[仕入先CD] = [M_企業仕入先].[仕入先CD]"
        xSql = xSql & " WHERE EXISTS ("
        xSql = xSql & "SELECT * FROM (" & cfGetSelectedTenpoSubQuery_Choai(aplngLogonShiiresakiCd, aplngTenpoKbn, "", xParameterList, 0) & ") AS WK_店舗"
        xSql = xSql & " WHERE WK_店舗.企業CD = [M_企業仕入先].[企業CD]"
        xSql = xSql & ")"
    Else
        'メーカー仕入先の場合
        xSql = xSql & "SELECT "
        xSql = xSql & "  [M_企業].[企業CD],"
        xSql = xSql & "  [M_企業].[企業略称],"
        xSql = xSql & "  CASE WHEN '" & xMinDate & "' <= [S_買掛締F].[買掛締年月日_最大] THEN [S_買掛締F].[買掛締年月日_最大] ELSE NULL END "
        
        xSql = xSql & " FROM [M_企業] WITH(NOLOCK)"
        
        xSql = xSql & " LEFT JOIN ("
        xSql = xSql & "    SELECT "
        xSql = xSql & "        [企業CD],"
        xSql = xSql & "        MAX([買掛締年月日]) AS 買掛締年月日_最大"
        xSql = xSql & "    FROM [S_買掛締F] WITH(NOLOCK)"
        xSql = xSql & "    WHERE [仕入先CD] = ? "
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)    '仕入先CD
        
        xSql = xSql & "    GROUP BY [企業CD]"
        xSql = xSql & " ) [S_買掛締F] "
        
        xSql = xSql & " ON  [M_企業].[企業CD] = [S_買掛締F].[企業CD]"
        
        xSql = xSql & " WHERE EXISTS "
        xSql = xSql & "(SELECT * FROM ("
        xSql = xSql & cfGetSelectedTenpoSubQuery_ShiiresakiE(aplngMstReferType, apblnFlagMaintenanceOnly, aplngLogonShiiresakiCd, "", aplngTenpoKbn, "", "0", "0", xParameterList)
        xSql = xSql & ") AS WK_店舗"
        xSql = xSql & " WHERE WK_店舗.企業CD = M_企業.企業CD"
        xSql = xSql & ") "
    End If
    
    '画面の選択企業CDの条件
    If (aplngSelKigyoCd <> "0" AND Left(aplngSelKigyoCd,2) <> "0,") Then
        xArray = Split(aplngSelKigyoCd, ",")
        xSql = xSql & " AND M_企業.企業CD IN ("
        For xIdx = 0 To UBound(xArray)
            If xIdx > 0 Then
                xSql = xSql & ", ?"
            Else
                xSql = xSql & "?"
            End If
            Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 8, 0)    '企業CD
        Next
        xSql = xSql & ")"
    End If
    
    If apblnIsChoai Then
        '帳合仕入先の場合
        xSql = xSql & " GROUP BY"
        xSql = xSql & " [M_企業].[企業CD]"
        xSql = xSql & ",[M_企業].[企業略称]"
        xSql = xSql & ",[M_企業仕入先].[仕入先CD]"
        xSql = xSql & ",[M_企業仕入先].[仕入先略称]"
        xSql = xSql & " ORDER BY"
        xSql = xSql & " [M_企業].[企業CD]"
        xSql = xSql & ",[M_企業仕入先].[仕入先CD]"
    Else
        'メーカー仕入先の場合
        xSql = xSql & " ORDER BY [M_企業].[企業CD]"
    End If
    
    Set apDBResult = cfSelectArrayData(xSql, xParameterList, "asAjaxMain(kensakuAjax_KaikakejimeLayer.asp)")

    Select Case apDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Sub
    Case Else
        'SQL_NG
        If apDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Sub
    End Select

    Set xParameterList = Nothing

End Sub


Sub asCreateHtml_KaikakejimeLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_KaikakejimeLayer()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'*              : Rev 24.1.4   V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 吉村
'************************************************************************

Dim xIdx

Const IDX_KIGYO_NM  = 1
Const IDX_GETSUDO   = 2
Const IDX_SHIIRESAKI_NM  = 4

Dim xKaikakejime

%>
<div id="divMain_Kaikakejime" style="margin-top: 10px;width:auto">
    <table style="padding: 0px">
    <tr>
        <td class="cell_header cell_center"  width="200px">
            企業名
        </td>
        <% If apblnIsChoai Then %>
            <td class="cell_header cell_center" width="200px">受注仕入先名</td>
        <% End If %>
        <td class="cell_header cell_center"  width="150px" nowrap>
            買掛締最終月度
        </td>
    </tr>

    <% For xIdx = 0 To apDBResult.RecordCnt - 1 
        If (right(apDBResult.RecordTbl(IDX_GETSUDO, xIdx),2) = "99") Then
            xKaikakejime = cfFormatDateYMD(DateAdd("d", -1, DateAdd("m", 1, Left(apDBResult.RecordTbl(IDX_GETSUDO, xIdx), 7) & "/01")))
        Else
            xKaikakejime = apDBResult.RecordTbl(IDX_GETSUDO, xIdx)
        End if

        If Not IsNull(xKaikakejime) Then
            xKaikakejime = Left(xKaikakejime,7) & "月度(" & Right(xKaikakejime,5)  & ")"
        End If
        %>
        <tr>
            <td class="cell_field cell_left">
                <% cwStr(apDBResult.RecordTbl(IDX_KIGYO_NM, xIdx)) %>
            </td>
            <% If apblnIsChoai Then %>
                <td class="cell_field cell_left">
                    <% cwStr(apDBResult.RecordTbl(IDX_SHIIRESAKI_NM, xIdx)) %>
                </td>
            <% End If %>
            <td class="cell_field cell_left" nowrap>
                <% cwStr(xKaikakejime) %>
            </td>
        </tr>

    <% Next %>    

    </table>
</div>
<%
End Sub

Sub asCreateHtml_KaikakejimeLayer_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_KaikakejimeLayer_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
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
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(aplngResultCode) %>" />

<div id="idMessageBlock_Kaikakejime" class="messageBlock" style="width:100%; text-align: center;padding: 20px 20px 0px 20px;">
    <div id="spanMessage_Kaikakejime" class="forMessage"><% Response.Write xMessage %></div>
</div>
<%  
End Sub
%>
