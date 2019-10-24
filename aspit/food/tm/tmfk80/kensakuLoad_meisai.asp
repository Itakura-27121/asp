<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfk80/include_ajax.asp"-->
<!--#INCLUDE FILE="../tmfk80/kensaku_html.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_meisai.asp
'*  機能概要    : 一覧表示時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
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
    agstrLogName         = apRequestDataMap.GetStr("strLogName")
    aplngLayoutCode      = apRequestDataMap.GetLng("lngLayoutCode", 0)
    apstrLayoutName      = apRequestDataMap.GetStr("strLayoutName")
    aplngResultCode      = G_CON_RESULT_CODE_SUCCESSFUL
    Call csWriteDebugLog("(kensakuLoad_meisai.asp)", "aplngLayoutCode＝" & aplngLayoutCode)
    Call csWriteDebugLog("(kensakuLoad_meisai.asp)", "apstrLayoutName＝" & apstrLayoutName)
    
    Call csCollectOperationLog("一覧表示")
    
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
    If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Or _
       aplngResultCode = G_CON_RESULT_CODE_UPDATED_OTHER Or _
       aplngResultCode = P_CON_RESULT_CODE_LAYOUT_USED Then
        Call asCreateHtml_List()
    Else
        Call asCreateHtml_List_Error()
    End If
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim xlngStandardLayoutCode
    
    '--------------------------------------------------
    'レイアウトの削除
    '--------------------------------------------------
    If aplngLayoutCode > 0 Then
        If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
            '標準レイアウトCDの取得
            Call afGetStandardLayoutCode(xlngStandardLayoutCode)
            
            '削除実施
            objConn.BeginTrans
            If afDeleteMaster() Then
                objConn.CommitTrans
                '履歴に残された削除済みレイアウトCDを標準レイアウトCDに差し替え
                Call afUpdateSnapshotLayoutCode(xlngStandardLayoutCode)
            Else
                objConn.RollbackTrans
                Select Case aplngResultCode
                Case G_CON_RESULT_CODE_UPDATED_OTHER
                    '他ユーザ削除済
                Case P_CON_RESULT_CODE_LAYOUT_USED
                    '使用中
                Case Else
                    'NG
                    Exit Sub
                End Select
            End If
        End If
    End If
    
    '--------------------------------------------------
    'レイアウトリストを取得
    '--------------------------------------------------
    If Not afGetLayoutList() Then
        aplngResultCode = aplngErrorCode
        Exit Sub
    End If
    
End Sub

Function afDeleteMaster()
'************************************************************************
'*  関数名      : Function afDeleteMaster
'*  機能概要    : マスタテーブル[M_調理工程帳票レイアウト]・[M_調理工程帳票レイアウト詳細]の削除処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteMaster = False
    
    Set xParameterList = New ParameterList
    'SQL文(マスタテーブル[M_調理工程帳票レイアウト詳細]の削除)
    xSql = ""
    xSql = xSql & "DELETE FROM [M_調理工程帳票レイアウト詳細]"
    xSql = xSql & " WHERE [レイアウトCD] = ?"
    xSql = xSql & " AND NOT EXISTS (SELECT * FROM [C_調理工程表] WHERE [選択レイアウトCD] = [レイアウトCD])"
    xSql = xSql & " AND NOT EXISTS (SELECT * FROM [C_一時保存_調理工程表] WHERE [選択レイアウトCD] = [レイアウトCD])"
    Call xParameterList.AddNumeric(aplngLayoutCode, 8, 0) 'レイアウトCD, numeric(8,0)
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteMaster(kensakuLoad_meisai.asp)")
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
    
    'SQL文(マスタテーブル[M_調理工程帳票レイアウト]の削除)
    xSql = ""
    xSql = xSql & "DELETE FROM [M_調理工程帳票レイアウト]"
    xSql = xSql & " WHERE [レイアウトCD] = ?"
    xSql = xSql & " AND NOT EXISTS (SELECT * FROM [C_調理工程表] WHERE [選択レイアウトCD] = [レイアウトCD])"
    xSql = xSql & " AND NOT EXISTS (SELECT * FROM [C_一時保存_調理工程表] WHERE [選択レイアウトCD] = [レイアウトCD])"
    Call xParameterList.AddNumeric(aplngLayoutCode, 8, 0) 'レイアウトCD, numeric(8,0)
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteMaster(kensakuLoad_meisai.asp)")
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
    
    If xDBResult.RecordCnt > 0 Then
        afDeleteMaster = True
    Else
        xParameterList.Clear()
        'SQL文(削除件数０・・・原因は？)
        xSql = ""
        xSql = xSql & "SELECT * FROM [M_調理工程帳票レイアウト]"
        xSql = xSql & " WHERE [レイアウトCD] = ?"
        Call xParameterList.AddNumeric(aplngLayoutCode, 8, 0) 'レイアウトCD, numeric(8,0)
        
        Set xDBResult = cfIsExistData(xSql, xParameterList, "afDeleteMaster(kensakuLoad_meisai.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS
            '使用中
            aplngResultCode = P_CON_RESULT_CODE_LAYOUT_USED
        Case SQL_DATA_NONE
            '他ユーザ削除済
            aplngResultCode = G_CON_RESULT_CODE_UPDATED_OTHER
        Case Else
            'SQL_NG
            If xDBResult.IsSystemRetryPossible() Then
                aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                aplngResultCode = G_CON_RESULT_CODE_NG
            End If
        End Select
    End If
    Set xParameterList = Nothing
    
End Function

Function afGetStandardLayoutCode(ByRef rlngStandardLayoutCode)
'************************************************************************
'*  関数名      : Function afGetStandardLayoutCode
'*  機能概要    : 標準レイアウトCDの取得
'*  引数        : ByRef rlngStandardLayoutCode : 標準レイアウトCD(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetStandardLayoutCode = False
    
    Set xParameterList = New ParameterList
    'SQL文(標準レイアウトCDの取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [標準レイアウトCD]"
    xSql = xSql & " FROM [M_調理工程帳票レイアウト]"
    xSql = xSql & " WHERE [レイアウトCD] = ?"
    Call xParameterList.AddNumeric(aplngLayoutCode, 8, 0) 'レイアウトCD, numeric(8,0)
    
    'SELECT実行
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetStandardLayoutCode(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rlngStandardLayoutCode = CLng(xDBResult.FirstData)
        afGetStandardLayoutCode = True
    Case Else
        'SQL_NG & SQL_DATA_NONEだが無視
        rlngStandardLayoutCode = 1
    End Select
    Set xParameterList = Nothing
    
End Function

Function afUpdateSnapshotLayoutCode(ByVal vlngStandardLayoutCode)
'************************************************************************
'*  関数名      : Function afUpdateSnapshotLayoutCode
'*  機能概要    : 履歴に残された削除済みレイアウトCDを標準レイアウトCDに差し替え
'*  引数        : ByVal vlngStandardLayoutCode : 標準レイアウトCD(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateSnapshotLayoutCode = False
    
    Set xParameterList = New ParameterList
    'SQL文(選択レイアウトCDの更新)
    xSql = ""
    xSql = xSql & "UPDATE [C_履歴_調理工程表] SET"
    xSql = xSql & " [選択レイアウトCD] = ?"
    xSql = xSql & " WHERE [選択レイアウトCD] = ?"
    Call xParameterList.AddNumeric(vlngStandardLayoutCode, 8, 0)    '選択レイアウトCD, numeric(8,0)
    Call xParameterList.AddNumeric(aplngLayoutCode, 8, 0)           '選択レイアウトCD, numeric(8,0)
    
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateSnapshotLayoutCode(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateSnapshotLayoutCode = True
    Case Else
        'SQL_NGだが無視
    End Select
    Set xParameterList = Nothing
    
End Function

Sub asCreateHtml_List_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_List_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim xMessage
    xMessage = afGetMessage(aplngResultCode)
%>
<input type="hidden" id="hidListResultCode" value="<% cwStr(aplngResultCode) %>" />
<input type="hidden" id="hidResultMessage" value="<% cwStr(xMessage) %>" />
<%  
End Sub
%>
