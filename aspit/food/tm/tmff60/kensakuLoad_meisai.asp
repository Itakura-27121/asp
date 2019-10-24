<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmff60/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_meisai.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.11.1 新規作成 by 力久
'************************************************************************
    Dim apSelectTenpoDisplayCode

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
    agstrLogName                = apRequestDataMap.GetStr("strLogName")
    apdateDisplayDateFrom       = apRequestDataMap.GetStr("dateDisplayDateFrom")
    apdateDisplayDateTo         = apRequestDataMap.GetStr("dateDisplayDateTo")
    apSelectTenpoDisplayCode    = apRequestDataMap.GetStr("lngTenpo")
    apblnIsError                = apRequestDataMap.GetBool("blnIsError")
    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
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
'*  更新履歴    : Rev 16.11.1 新規作成 by 力久
'************************************************************************
    
    If apblnIsError Then
        'エラー動作の確認
        aplngResultCode = G_CON_RESULT_CODE_NG
        Exit Sub
    End If
    
    If apblnIsTenpo Then
        apSelectTenpoCode = aplngLogonTenpoCd
    Else
        apSelectTenpoCode = afGetTenpoCd(aplngLogonKigyoCd, apSelectTenpoDisplayCode)
    End If
    apSelectTenpoName = afSelectTenpoShortName(aplngLogonKigyoCd, apSelectTenpoCode)

    '--------------------------------------------------------
    ' 明細表示用データを取得
    '--------------------------------------------------------
    If Not afGetDataList() Then
        Exit Sub
    End If
    
End Sub


Function afGetDataList()
'************************************************************************
'*  関数名      : Function afGetDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.11.1 新規作成 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetDataList = False
    
    Set xParameterList = New ParameterList    
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "  LEFT (Z_年月日.年月日, 7) "
    xSql = xSql & "  , COUNT(LEFT (M_店休日.年月日, 7)) "
    xSql = xSql & "FROM Z_年月日 WITH(NOLOCK) "
    xSql = xSql & "LEFT JOIN M_店休日 WITH(NOLOCK) "
    xSql = xSql & "  ON  M_店休日.年月日 = Z_年月日.年月日 "
    xSql = xSql & "  AND M_店休日.企業CD = ? "
    xSql = xSql & "  AND M_店休日.店舗CD = ? "
    xSql = xSql & "WHERE "
    xSql = xSql & "  Left(Z_年月日.年月日, 7) >= Left(?, 7) "
    xSql = xSql & "  AND Left(Z_年月日.年月日, 7) <= Left(?, 7) "
    xSql = xSql & "  GROUP BY LEFT (Z_年月日.年月日, 7) "
    xSql = xSql & "  ORDER BY LEFT (Z_年月日.年月日, 7) "
    
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(apSelectTenpoCode, 4, 0)      '店舗CD, numeric(4, 0)
    Call xParameterList.AddVarchar(apdateDisplayDateFrom, 10)    '年月From, Varchar(10)
    Call xParameterList.AddVarchar(apdateDisplayDateTo, 10)      '年月To, Varchar(10)
    
    Set apMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "afGetDataList(kensakuLoad_meisai.asp)")
    Select Case apMeisaiDBResult.Code
    Case SQL_SUCCESS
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
    
    afGetDataList = True
    
End Function


Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.11.1 新規作成 by 力久
'************************************************************************
    If apstrSourceId = "" Then
        '検索ボタン押下時
    If Not apblnIsTenpo Then
%>
<div class="clearfix">
    <div class="divKensakuJyoken left" style="margin : 7px;">
        <table>
        <tr>
            <td width="100px">
                <span>店舗名</span>
            </td>
            <td>：</td>
            <td width="212px">
                <span><% cwStr(apSelectTenpoName) %></span>
            </td>
        </tr>
        </table>
    </div>
</div>
<%
    End If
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
'*  更新履歴    : Rev 16.11.1 新規作成 by 力久
'************************************************************************
    Dim xMaxPage            '総ページ数
    Dim xVisibleBtnPrev     '前ページボタン表示スタイル
    Dim xVisibleBtnNext     '次ページボタン表示スタイル
    Dim xIdx

%>
<table class="tbl_radius tbl_shadow tbl_border" style="padding-left:7px;">
<%
Call asCreateHtml_MeisaiSearch_TableHeader()
If apMeisaiDBResult.RecordCnt > 0 Then
    For xIdx = 0 To apMeisaiDBResult.RecordCnt - 1
        Call asCreateHtml_MeisaiSearch_TableField(xIdx)
    Next
End If
%>
</table>
<input type="hidden" id="hidMeisaiSearchResult" value="0" />
<input type="hidden" id="hidTenpoCode" value="<%cwStr(apSelectTenpoCode) %>" />
<input type="hidden" id="strSourceId" />
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.11.1 新規作成 by 力久
'************************************************************************
    Dim xWidth

    If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
        xWidth = "120px;"
    Else
        xWidth = "120px;"
    End If

%>
<tr>
    <td class="cell_header cell_center" style="width:<%cwSTr(xWidth) %>" nowrap><span>年月</span></td>
    <td class="cell_header cell_center" style="width:<%cwSTr(xWidth) %>" nowrap><span>設定日数</span></td>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 16.11.1 新規作成 by 力久
'************************************************************************
    Const X_IDX_NENGETSU = 0
    Const X_IDX_TENKYUBI_NUMBER = 1
    Dim xHeight

    If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
        xHeight = "20px;"
    Else
        xHeight = "40px;"
    End If

%>
<tr>
    <td class="cell_field cell_center" nowrap>
        <span class=" forLinkText" style="height:<%cwSTr(xHeight) %>" onclick="asMeisaiCalendarSearch('<% cwStr(Left(apMeisaiDBResult.RecordTbl(X_IDX_NENGETSU, vIdx), 8)) %>', <%cwStr(P_CON_KENSAKU_MODE_KENSAKU) %>)">
        <% cwStr(Left(cfFormatDateNengappi(apMeisaiDBResult.RecordTbl(X_IDX_NENGETSU, vIdx)), 8)) %>
        </span>
    </td>
    <td class="cell_field cell_right" style="height:<%cwSTr(xHeight) %>" nowrap>
        <span><% cwStr(apMeisaiDBResult.RecordTbl(X_IDX_TENKYUBI_NUMBER, vIdx)) %></span>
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
'*  更新履歴    : Rev 16.11.1 新規作成 by 力久
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub
%>
