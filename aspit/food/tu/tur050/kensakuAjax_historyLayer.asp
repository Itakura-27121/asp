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
'*  ファイル名  : kensakuAjax_historyLayer.asp
'*  機能概要    : 出力履歴押下時処理のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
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
    agstrLogName            = apRequestDataMap.GetStr("strLogName")
    apstrWorkCreateDate     = cfSetDatetime()
    apstrShoriId            = apRequestDataMap.GetStr("strShoriId")
    aplngMenuPhase          = apRequestDataMap.GetLng("hidMenuPhase", P_CON_MENU_URIKAKE)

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
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'************************************************************************
    
    '--------------------------------------------------
    ' 履歴と履歴検索条件の取得
    '--------------------------------------------------
    If Not afSelectHistory(apHistoryDBResult, apHistoryJyokenDBResult) Then
        Exit Sub
    End If
    
End Sub

Function afSelectHistory(ByRef rDBResult, ByRef rJyokenDBResult)
'************************************************************************
'*  関数名      : Function afSelectHistory
'*  機能概要    : プレビュー実行履歴の取得
'*  引数        : ByRef rDBResult       : プレビュー実行履歴のDBResult(OUT)
'*              : ByRef rJyokenDBResult : プレビュー実行履歴の検索条件のDBResult(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    afSelectHistory = False
    
    Set xParameterList = New ParameterList


    'SQL文 
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [処理ID]"					'0
    xSql = xSql & ",[作成日時]"					'1
    xSql = xSql & ",[実行ﾕｰｻﾞID]"				'2
    xSql = xSql & ",[処理ｽﾃｰﾀｽ]"				'3
    xSql = xSql & " FROM [L_プレビューログF] WITH(NOLOCK)"
    xSql = xSql & " WHERE [ProgramId] = ?"
    Call xParameterList.AddVarchar("tur050_" & aplngMenuPhase, 8)   '<ProgramId, varchar(8),>
    xSql = xSql & "   AND [ComType] = ? "
    Call xParameterList.AddNumeric(apstrComType, 1, 0)              '利用者区分, numeric(1, 0)
    xSql = xSql & "   AND [ComCD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)    'ログオン企業CD, numeric(8, 0)
    xSql = xSql & "   AND [BrcCD] = ? "
    Call xParameterList.AddNumeric(aplngLogonEigyoshoCd, 4, 0)      'ログオン営業所CD, numeric(4, 0)
    xSql = xSql & " AND [作成日時] >= CONVERT(varchar, DATEADD(DAY, -1 * ?, GETDATE()), 111)"
    Call xParameterList.AddInteger(7)           '7日前
    xSql = xSql & " ORDER BY [作成日時] DESC "
    
    Set rDBResult = cfSelectArrayData(xSql, xParameterList, "afSelectHistory(kensakuAjax_historyLayer.asp)")
    Select Case rDBResult.Code
    Case SQL_SUCCESS
        'OK
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        If rDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear

    
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [処理ID]"		'0
    xSql = xSql & ",[表示順]"		'1
    xSql = xSql & ",[検索条件名]"	'2
    xSql = xSql & ",[検索条件値]"	'3
    xSql = xSql & " FROM [L_プレビュー検索条件F] WITH(NOLOCK)"
    xSql = xSql & " WHERE EXISTS "
    xSql = xSql & "(SELECT * FROM [L_プレビューログF] AS ログ WITH(NOLOCK)"
    xSql = xSql & " WHERE ログ.[処理ID] = [L_プレビュー検索条件F].[処理ID]"
    xSql = xSql & " AND ログ.[ProgramId] = ?"
    Call xParameterList.AddVarchar("tur050_" & aplngMenuPhase, 8)   '<ProgramId, varchar(8),>

    xSql = xSql & "   AND [ComType] = ? "
    Call xParameterList.AddNumeric(apstrComType, 1, 0)              '利用者区分, numeric(1, 0)
    xSql = xSql & "   AND [ComCD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)    'ログオン企業CD, numeric(8, 0)
    xSql = xSql & "   AND [BrcCD] = ? "
    Call xParameterList.AddNumeric(aplngLogonEigyoshoCd, 4, 0)      'ログオン営業所CD, numeric(4, 0)

    xSql = xSql & " AND ログ.[作成日時] >= CONVERT(varchar, DATEADD(DAY, -1 * ?, GETDATE()), 111)"
    Call xParameterList.AddInteger(7)           '7日前
    xSql = xSql & ")"
    xSql = xSql & " ORDER BY"
    xSql = xSql & " [処理ID] DESC"
    xSql = xSql & ",[表示順]"
    
    Set rJyokenDBResult = cfSelectArrayData(xSql, xParameterList, "afSelectHistory(kensakuAjax_historyLayer.asp)")
    Select Case rJyokenDBResult.Code
    Case SQL_SUCCESS
        'OK
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        If rJyokenDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afSelectHistory = True
    
End Function



Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'************************************************************************
%>
<div id="divResult_MeisaiSearch" class="divMeisaiMain">

<% Call asCreateHtml_MeisaiSearch_Result() %>
</div>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_Result()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Result()
'*  機能概要    : 検索処理結果HTMLを出力する(検索条件部以外)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'************************************************************************
    Const IDX_SHORI_ID          = 0
    Const IDX_SHORI_STATUS      = 3
    Dim xIdx
    Dim xReloadFlg
    
    xReloadFlg = False
    If apstrShoriId <> "0" Then
        For xIdx = 0 To apHistoryDBResult.RecordCnt - 1
            If CStr(apHistoryDBResult.RecordTbl(IDX_SHORI_ID, xIdx)) = apstrShoriId Then
                If CLng(apHistoryDBResult.RecordTbl(IDX_SHORI_STATUS, xIdx)) < P_CON_SHORI_STATUS_SUCCESS Then
                    '指定された[処理ID]の[処理ｽﾃｰﾀｽ]が処理中ならば要リロード
                    xReloadFlg = True
                End If
            End If
        Next
    End If
%>
<% If xReloadFlg Then %>
    <div style="text-align:left; margin-top:10px;">※出力データが大きい場合は処理に時間がかかる場合がございます。</div>
    <div style="text-align:left; margin-top:3px; margin-bottom:5px;">　 時間を置いていただき、後程画面左上の「出力履歴」からダウンロードしていただくことも可能です。</div>
<% End If %>
<table class="tbl_radius tbl_shadow tbl_border">
<%
Call asCreateHtml_MeisaiSearch_TableHeader()
If apHistoryDBResult.RecordCnt > 0 Then
    For xIdx = 0 To apHistoryDBResult.RecordCnt - 1
        Call asCreateHtml_MeisaiSearch_TableField(xIdx)
    Next
End If
%>
</table>
<input type="hidden" id="hidMeisaiSearchResult_history" value="<% cwStr(aplngResultCode) %>" />
<% If xReloadFlg Then %>
<input type="hidden" id="hidPreviewHistoryLayer_ReloadShoriId" value="<% cwStr(apstrShoriId) %>" />
<% Else %>
<input type="hidden" id="hidPreviewHistoryLayer_ReloadShoriId" value="0" />
<% End If %>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'************************************************************************
%>
<tr>
    <td class="cell_header cell_center" width="110px" nowrap>プレビュー</td>
    <td class="cell_header cell_center" width="130px" nowrap>実行日時</td>
    <td class="cell_header cell_center" width="100px" nowrap>実行ﾕｰｻﾞID</td>
    <td class="cell_header cell_center" width="130px" nowrap>
        <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TUR050_Status')">
            処理ｽﾃｰﾀｽ
        </span>
    </td>
    <td class="cell_header cell_center" width="110px" nowrap>
        <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TUR050_Shosai')">
            詳細情報
        </span>
    </td>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'************************************************************************
    Const IDX_SHORI_ID          = 0
    Const IDX_EXECUTE_DATETIME  = 1
    Const IDX_EXECUTE_USERID    = 2
    Const IDX_SHORI_STATUS      = 3

    Const IDX_JYOKEN_NAME       = 2
    Const IDX_JYOKEN_VALUE      = 3
    Const IDX_SHORI_MAX_CNT     = 6
    
    Dim xstrStatus
    Dim xblnIsSuccess
    Dim xJyokenIdx

    xblnIsSuccess = False

    '処理ステータスの値によって表示文言をセット
	If CLng(apHistoryDBResult.RecordTbl(IDX_SHORI_STATUS, vIdx)) < P_CON_SHORI_STATUS_SUCCESS Then
		xstrStatus = "処理中(" & CLng(apHistoryDBResult.RecordTbl(IDX_SHORI_STATUS, vIdx)) & "/" & IDX_SHORI_MAX_CNT & ")"
	Else
		Select Case CLng(apHistoryDBResult.RecordTbl(IDX_SHORI_STATUS, vIdx))
		Case P_CON_SHORI_STATUS_SUCCESS
			xstrStatus = "正常終了"
            xblnIsSuccess = True
		Case P_CON_SHORI_STATUS_DATA_NONE
			xstrStatus = "対象データ無し"
		Case Else
			xstrStatus = "異常終了"
		End Select
	End If	
%>
<tr>
    <td class="cell_field cell_center" nowrap>
        <% If xblnIsSuccess Then %>
        <img class="tblPreviewBtn img_button" id="tblPreviewBtn" src="<% cwStr(G_CON_IMG_BTN_PREVIEW_PDF) %>" onclick="asPreview('<% cwStr(CStr(apHistoryDBResult.RecordTbl(IDX_SHORI_ID, vIdx))) %>');">
        <% End If %>
    </td>
    <td class="cell_field cell_center" nowrap>
        <% cwStr(apHistoryDBResult.RecordTbl(IDX_EXECUTE_DATETIME, vIdx)) %>
    </td>
    <td class="cell_field cell_center" nowrap>
        <% cwStr(apHistoryDBResult.RecordTbl(IDX_EXECUTE_USERID, vIdx)) %>
    </td>
    <td class="cell_field cell_center" nowrap>
        <% '処理中の場合は青文字' %>
        <% If CLng(apHistoryDBResult.RecordTbl(IDX_SHORI_STATUS, vIdx)) < P_CON_SHORI_STATUS_SUCCESS Then %>
            <span style='color:blue'>
        <% '処理ｴﾗｰの場合は赤文字' %>
        <% ElseIf CLng(apHistoryDBResult.RecordTbl(IDX_SHORI_STATUS, vIdx)) > P_CON_SHORI_STATUS_SUCCESS Then %>
            <span style='color:red'>
        <% Else %>
            <span>
        <% End If %>
                  <% cwStr(xstrStatus) %></span>
    </td>
    <%'詳細情報'%>
    <td class="cell_field cell_center" nowrap>
        <span class="forLinkText" onclick="$('#divDownloadConditionDetail_<% cwStr(vIdx) %>').toggle();csSetPopupSize();">検索設定参照</span>
    </td>
</tr>
<tr id="divDownloadConditionDetail_<% cwStr(vIdx) %>" class="nodisp">
    <td class="cell_field cell_left" colspan="5">
        <table border="1">
        <%
        If apHistoryJyokenDBResult.RecordCnt > 0 Then
            For xJyokenIdx = 0 To UBound(apHistoryJyokenDBResult.RecordTbl, 2)
                If CStr(apHistoryDBResult.RecordTbl(IDX_SHORI_ID, vIdx)) = CStr(apHistoryJyokenDBResult.RecordTbl(IDX_SHORI_ID, xJyokenIdx)) Then
                    %>
            <tr>
                <td class="cell_left" style="width:120px;"><% cwStr(apHistoryJyokenDBResult.RecordTbl(IDX_JYOKEN_NAME, xJyokenIdx)) %></td>
                <td class="cell_left"><% cwStr(apHistoryJyokenDBResult.RecordTbl(IDX_JYOKEN_VALUE, xJyokenIdx)) %></td>
            </tr>
                    <%
                End If
            Next
        End If
        %>
        </table>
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
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'************************************************************************
Dim xMessage
    Select Case aplngResultCode
    Case G_CON_RESULT_CODE_NO_DATA
        xMessage = MSG_INF007

    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        xMessage = MSG_ERR001
    Case Else
        xMessage = MSG_ERR057
    End Select
        
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"


%>
<input type="hidden" id="hidMeisaiSearchResult_history" value="<% cwStr(aplngResultCode) %>" />

<div id="idMessageBlock_PreviewHistrory" class="messageBlock" style="width:100%; text-align: center;padding: 20px 20px 0px 20px;">
    <div id="spanMessage_PreviewHistrory" class="forMessage"><% Response.Write xMessage %></div>
</div>
<%  
End Sub
%>
