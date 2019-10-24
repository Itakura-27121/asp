<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfk80/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_update.asp
'*  機能概要    : 更新ボタン押下時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim apblnIsCopy     'True:複写、False:編集
    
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
    agstrLogName         = apRequestDataMap.GetStr("strLogName")
    aplngLayoutCode      = apRequestDataMap.GetLng("lngLayoutCode", 0)
    apstrLayoutName      = apRequestDataMap.GetStr("strLayoutName")
    aplngBaseLayoutCode  = apRequestDataMap.GetLng("lngBaseLayoutCode", 0)
    apstrWorkCreateDate  = apRequestDataMap.GetStr("strWorkCreateDate")
    apblnIsCopy          = (aplngLayoutCode = 0)
    aplngResultCode      = G_CON_RESULT_CODE_SUCCESSFUL
    Call csWriteDebugLog("(kensakuAjax_update.asp)", "aplngLayoutCode＝" & aplngLayoutCode)
    Call csWriteDebugLog("(kensakuAjax_update.asp)", "apstrLayoutName＝" & apstrLayoutName)
    Call csWriteDebugLog("(kensakuAjax_update.asp)", "apstrWorkCreateDate＝" & apstrWorkCreateDate)
    
    Call csCollectOperationLog("更新処理")
    
    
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
    Call asCreateJSON_Result()
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    
    '画面入力内容をワークテーブルに反映する。
    If Not afUpdateWork() Then
        Exit Sub
    End If
    
    '画面入力内容をワークテーブルからマスタテーブルに反映する。
    objConn.BeginTrans
    If afInsertMaster() Then
        objConn.CommitTrans
    Else
        objConn.RollbackTrans
        Exit Sub
    End If
    
End Sub

Function afInsertMaster()
'************************************************************************
'*  関数名      : Function afInsertMaster
'*  機能概要    : マスタテーブル[M_調理工程帳票レイアウト]・[M_調理工程帳票レイアウト詳細]の登録・更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertMaster = False
    
    Set xParameterList = New ParameterList
    'SQL文(マスタテーブル[M_調理工程帳票レイアウト]の登録・更新)
    xSql = ""
    xSql = xSql & "MERGE [M_調理工程帳票レイアウト] USING"
    xSql = xSql & "(SELECT"
    xSql = xSql & " [レイアウトCD]"
    xSql = xSql & ",[レイアウト名称]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[標準レイアウトCD]"
    xSql = xSql & ",? AS [ﾕｰｻﾞID]"
    xSql = xSql & ",? AS [更新日付]"
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)     'ﾕｰｻﾞID, varchar(8)
    Call xParameterList.AddVarchar(cfSetDatetime(), 19)     '更新日付, varchar(19)
    xSql = xSql & " FROM [WM_調理工程帳票レイアウト]"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    xSql = xSql & ") AS WORK"
    xSql = xSql & " ON [M_調理工程帳票レイアウト].[レイアウトCD] = WORK.[レイアウトCD]"
    xSql = xSql & " WHEN MATCHED"
    xSql = xSql & " THEN"
    xSql = xSql & " UPDATE SET"
    xSql = xSql & " [レイアウト名称] = WORK.[レイアウト名称]"
    xSql = xSql & ",[ﾕｰｻﾞID] = WORK.[ﾕｰｻﾞID]"
    xSql = xSql & ",[更新日付] = WORK.[更新日付]"
    xSql = xSql & " WHEN NOT MATCHED"
    xSql = xSql & " THEN"
    xSql = xSql & " INSERT"
    xSql = xSql & "([レイアウトCD]"
    xSql = xSql & ",[レイアウト名称]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[標準レイアウトCD]"
    xSql = xSql & ",[ﾕｰｻﾞID]"
    xSql = xSql & ",[更新日付]"
    xSql = xSql & ") VALUES "
    xSql = xSql & "((SELECT CASE WHEN MAX([レイアウトCD]) < 100 THEN 100 ELSE MAX([レイアウトCD]) + 1 END FROM [M_調理工程帳票レイアウト])"
    xSql = xSql & ",WORK.[レイアウト名称]"
    xSql = xSql & ",WORK.[企業CD]"
    xSql = xSql & ",WORK.[標準レイアウトCD]"
    xSql = xSql & ",WORK.[ﾕｰｻﾞID]"
    xSql = xSql & ",WORK.[更新日付]"
    xSql = xSql & ");"
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertMaster(kensakuAjax_update.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select
    xParameterList.Clear()
    
    If apblnIsCopy Then
        'SQL文(レイアウトCD取得)
        xSql = ""
        xSql = xSql & "SELECT"
        xSql = xSql & " [レイアウトCD]"
        xSql = xSql & " FROM [M_調理工程帳票レイアウト]"
        xSql = xSql & " WHERE EXISTS "
        xSql = xSql & "(SELECT * FROM [WM_調理工程帳票レイアウト] WITH(NOLOCK)"
        xSql = xSql & " WHERE [WM_調理工程帳票レイアウト].[SESSIONID] = ?"
        xSql = xSql & " AND [WM_調理工程帳票レイアウト].[作成日時] = ?"
        xSql = xSql & " AND [WM_調理工程帳票レイアウト].[サーバー名] = ?"
        xSql = xSql & " AND [WM_調理工程帳票レイアウト].[レイアウト名称] = [M_調理工程帳票レイアウト].[レイアウト名称]"
        xSql = xSql & " AND [WM_調理工程帳票レイアウト].[企業CD] = [M_調理工程帳票レイアウト].[企業CD]"
        xSql = xSql & ")"
        Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
        Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
        
        'SELECT実行
        Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afInsertMaster(kensakuAjax_update.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS
            aplngLayoutCode     = CLng(xDBResult.FirstData)
        Case SQL_DATA_NONE
            Set xParameterList = Nothing
            aplngResultCode = G_CON_RESULT_CODE_NG
            Call csOutputSqlLogError_Param("afInsertMaster(kensakuAjax_update.asp):SQL_DATA_NONE", xSql, xParameterList)
            Exit Function
        Case Else
            'SQL_NG
            Set xParameterList = Nothing
            If xDBResult.IsSystemRetryPossible() Then
                aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                aplngResultCode = G_CON_RESULT_CODE_NG
            End If
            Exit Function
        End Select
        xParameterList.Clear()
    End If
    
    'SQL文(マスタテーブル[M_調理工程帳票レイアウト詳細]の事前削除)
    xSql = ""
    xSql = xSql & "DELETE FROM [M_調理工程帳票レイアウト詳細]"
    xSql = xSql & " WHERE [レイアウトCD] = ? "
    Call xParameterList.AddNumeric(aplngLayoutCode, 8, 0) 'レイアウトCD, numeric(8,0)
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertMaster(kensakuAjax_update.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select
    xParameterList.Clear()
    
    'SQL文(マスタテーブル[M_調理工程帳票レイアウト詳細]の登録)
    xSql = ""
    xSql = xSql & "INSERT INTO [M_調理工程帳票レイアウト詳細]"
    xSql = xSql & "([レイアウトCD]"
    xSql = xSql & ",[帳票項目ID]"
    xSql = xSql & ",[項目No]"
    xSql = xSql & ",[項目非表示化]"
    xSql = xSql & ",[表示内容ID]"
    xSql = xSql & ",[帳票項目名]"
    xSql = xSql & ",[表示位置]"
    xSql = xSql & ",[端数処理区分]"
    xSql = xSql & ",[端数処理有効桁数]"
    xSql = xSql & ",[出力書式]"
    xSql = xSql & ",[店舗非表示化]"
    xSql = xSql & ",[未入力時非表示化]"
    xSql = xSql & ",[ﾕｰｻﾞID]"
    xSql = xSql & ",[更新日付]"
    xSql = xSql & ")"
    xSql = xSql & "SELECT"
    xSql = xSql & " ? AS [レイアウトCD]"
    Call xParameterList.AddNumeric(aplngLayoutCode, 8, 0) 'レイアウトCD, numeric(8,0)
    xSql = xSql & ",[帳票項目ID]"
    xSql = xSql & ",[項目No]"
    xSql = xSql & ",[項目非表示化]"
    xSql = xSql & ",[表示内容ID]"
    xSql = xSql & ",[帳票項目名]"
    xSql = xSql & ",[表示位置]"
    xSql = xSql & ",[端数処理区分]"
    xSql = xSql & ",[端数処理有効桁数]"
    xSql = xSql & ",[出力書式]"
    xSql = xSql & ",[店舗非表示化]"
    xSql = xSql & ",[未入力時非表示化]"
    xSql = xSql & ",? AS [ﾕｰｻﾞID]"
    xSql = xSql & ",? AS [更新日付]"
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)     'ﾕｰｻﾞID, varchar(8)
    Call xParameterList.AddVarchar(cfSetDatetime(), 19)     '更新日付, varchar(19)
    xSql = xSql & " FROM [WM_調理工程帳票レイアウト詳細]"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertMaster(kensakuAjax_update.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afInsertMaster = True
    
End Function



Sub asCreateJSON_Result()
'************************************************************************
'*  関数名      : Sub asCreateJSON_Result()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim xMessage
    Select Case aplngResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        If apblnIsCopy Then
            '"レイアウト「（レイアウト名）」の登録が終了しました。"
            xMessage = "レイアウト「" & apstrLayoutName & "」の" & MSG_INF001
        Else
            '"レイアウト「（レイアウト名）」の更新が終了しました。"
            xMessage = "レイアウト「" & apstrLayoutName & "」の" & MSG_INF003
        End If
        xMessage = xMessage & " <img name='btnGotoTCF080' src='" & G_CON_IMG_BTN_GOTO_TCF080 & "' class='img_button' alt='調理工程表画面へ' title='調理工程表画面へ' />"
    Case Else
        xMessage = afGetMessage(aplngResultCode)
    End Select
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "lngResultCode"     : <% cwStr(aplngResultCode) %>
,"strResultMessage"  : "<% Response.Write xMessage %>"
}
<%
End Sub
%>
