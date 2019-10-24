<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tcf090/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : makeKouteihyoAjax_koukai.asp
'*  機能概要    : 公開処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************

    Dim apstrTenpoName      'WC_調理工程表公開先設定の店舗名に使用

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
    
    apstrBaseKouteihyoId    = apRequestDataMap.GetStrNullToDefault("kouteihyoid", "0")
    aplngBaseLayoutCode     = apRequestDataMap.GetLng("layoutcode", 0)

    aplngBaseKigyoCode      = apRequestDataMap.GetLng("kigyocode", 0)
    aplngBaseGyotaiCode     = apRequestDataMap.GetLng("gyotaicode", 0)
    aplngBaseTenpoCode      = apRequestDataMap.GetLng("tenpocode", 0)
    aplngBaseMenuKubun      = apRequestDataMap.GetLng("menukubun", 0)
    apstrBaseMenuCode       = apRequestDataMap.GetStrNullToDefault("menucode", "0")
    aplngBaseNewOldKubun    = apRequestDataMap.GetLng("newoldkubun", 0)
    aplngBaseRecipeKubun    = apRequestDataMap.GetLng("recipekubun", 0)
    aplngBaseSubMenuCode    = apRequestDataMap.GetLng("submenukubun", 0)

    '店舗名を取得
    apstrTenpoName          = apRequestDataMap.GetStrNullToDefault("tenponame", "")

    'コマンド実行ボタン名を取得
    apstrSourceCommandName  = apRequestDataMap.GetStrNullToDefault("commandname", "")

    '公開設定時間を取得する
    apstrWorkCreateDate     = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    apstrUpdateDate         = cfSetDatetime()

    '工程区分の取得
    If aplngBaseTenpoCode <> 0 Then
        aplngBaseKouteiKubun = P_CON_KOUTEI_KUBUN_TENPO
    Else
        If aplngBaseMenuKubun = P_CON_MENU_KUBUN_HANSEIHIN Then    
            aplngBaseKouteiKubun = P_CON_KOUTEI_KUBUN_HANSEIHIN
        Else
            aplngBaseKouteiKubun = P_CON_KOUTEI_KUBUN_GYOTAI
        End If
    End If

    aplngResultCode      = G_CON_RESULT_CODE_NG
    
    Call csCollectOperationLog("調理工程表：公開")
    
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
    Call asCreateJSON_MeisaiUpdate()
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************

    '--------------------------------------------------------
    'トランザクション主処理
    '--------------------------------------------------------
    objConn.BeginTrans
    If afMainTransLogic() Then
        objConn.CommitTrans
    Else
        objConn.RollbackTrans
        Exit Sub
    End If

    '--------------------------------------------------------
    ' L_調理工程表公開処理ログの更新EXE起動
    '--------------------------------------------------------
    If Not afExecuteBatch() Then
        aplngResultCode = G_CON_RESULT_CODE_NG
        Exit Sub
    End If    

    aplngResultCode = P_CON_RESULT_CODE_KOUKAI_OK

End Sub

Function afMainTransLogic()
'************************************************************************
'*  関数名      : Function afMainTransLogic()
'*  機能概要    : トランザクション主処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    
    afMainTransLogic = False

    '--------------------------------------------------------
    ' データ存在確認（作業の割り込み等で対象データが消されている可能性あり）
    '--------------------------------------------------------
    If Not(afGetStandard_ChouriKouteihyoById(apstrBaseKouteihyoId)) Then
        If apDBResult_Standard_ChouriKouteihyo.Code = SQL_DATA_NONE Then
            aplngResultCode = P_CON_RESULT_CODE_KOUKAI_DELETED
        End If
        Exit Function
    End If

    '--------------------------------------------------------
    ' 工程表公開ログの作成（L_調理工程表公開処理ログの作成）
    '--------------------------------------------------------
    'MEMO：C_調理工程表の「公開ステータス」を更新するために実行する事
    If Not afInsert_KouteihyoKoukaiLog(apstrKoukaiLogShoriId) Then
        Exit Function
    End If

    If apstrSourceCommandName = "imgKoukaiGyotai" Then
        If (Not afInsert_WCKouteihyoKoukaisaki()) Then
            Exit Function
        End If
    End If

    afMainTransLogic = True
    
End Function


Function afInsert_KouteihyoKoukaiLog(ByRef rstrKoukaiLogShoriId)
'************************************************************************
'*  関数名      : Function afInsert_KouteihyoKoukaiLog
'*  機能概要    : L_調理工程表公開処理ログの登録（採番こみ）
'*  引数        : rstrKoukaiLogShoriId:採番後の処理ID（OUT）
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsert_KouteihyoKoukaiLog = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [L_調理工程表公開処理ログ] ( "
    xSql = xSql & "     SESSIONID "
    xSql = xSql & "   , 作成日時 "
    xSql = xSql & "   , サーバー名 "
    xSql = xSql & "   , 画面ID "
    xSql = xSql & "   , 押下ボタン区分 "
    xSql = xSql & "   , 企業CD "
    xSql = xSql & "   , 実行日時 "
    xSql = xSql & "   , 実行ﾕｰｻﾞID "
    xSql = xSql & "   , 調理工程表ID "
    xSql = xSql & "   , 調理工程区分 "
    xSql = xSql & "   , 業態CD "
    xSql = xSql & "   , 店舗CD "
    xSql = xSql & "   , 新旧区分 "
    xSql = xSql & "   , メニューCD "
    xSql = xSql & "   , 処理前公開ステータス "
    xSql = xSql & "   , 処理ステータス "
    xSql = xSql & "   , 履歴作成対象件数 "
    xSql = xSql & "   , 履歴作成成功件数 "
    xSql = xSql & "   , 終了日時 "
    xSql = xSql & "   , エラー店舗情報 "
    xSql = xSql & " ) "
    xSql = xSql & " SELECT "
    xSql = xSql & "     ? AS SESSIONID "
    Call xParameterList.AddVarchar(Session.SessionID, 20)                   'セッションID, varchar(20)
    xSql = xSql & "   , ? AS 作成日時 "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)                 '作成日時, varchar(19)
    xSql = xSql & "   , ? AS サーバー名 "
    Call xParameterList.AddVarchar(apstrServerName, 20)                     'サーバー名, varchar(20)
    xSql = xSql & "   , ? AS 画面ID "
    Call xParameterList.AddVarchar(apSpec.strId, 6)                         '画面ID, varchar(6)
    If apstrSourceCommandName = "imgKoukaiGyotai" Then
        '削除後の公開の場合は「5：店舗指定公開ボタン」
        xSql = xSql & "   , 5 AS 押下ボタン区分 "
    Else
        xSql = xSql & "   , 1 AS 押下ボタン区分 "
    End If
    xSql = xSql & "   , 企業CD "
    xSql = xSql & "   , ? AS 実行日時 "
    Call xParameterList.AddVarchar(apstrUpdateDate, 19)                     '実行日時, varchar(19)
    xSql = xSql & "   , ? AS 実行ﾕｰｻﾞID "
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)                     'ﾕｰｻﾞID, varchar(8)
    xSql = xSql & "   , 調理工程表ID "
    xSql = xSql & "   , 調理工程区分 "
    xSql = xSql & "   , 業態CD "
    xSql = xSql & "   , 店舗CD "
    xSql = xSql & "   , 新旧区分 "
    xSql = xSql & "   , メニューCD "
    xSql = xSql & "   , 公開ステータス AS 処理前公開ステータス "
    xSql = xSql & "   , 0 AS 処理ステータス "
    xSql = xSql & "   , 0 AS 履歴作成対象件数 "
    xSql = xSql & "   , 0 AS 履歴作成成功件数 "
    xSql = xSql & "   , '' 終了日時 "
    xSql = xSql & "   , '' エラー店舗情報 "
    xSql = xSql & " FROM [C_調理工程表] "

    xSql = xSql & " WHERE "
    xSql = xSql & "   調理工程表ID = ? "
    Call xParameterList.AddNumeric(apstrBaseKouteihyoId, 32, 0)                '調理工程表ID, numeric(32, 0)
    
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsert_KouteihyoKoukaiLog(makeKouteihyoAjax_koukai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsert_KouteihyoKoukaiLog = True
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        '採番エラーで終了
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()
    
    '採番
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & " @@IDENTITY"
    xSql = xSql & " FROM [L_調理工程表公開処理ログ]"
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afInsert_KouteihyoKoukaiLog(makeKouteihyoAjax_koukai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rstrKoukaiLogShoriId = CStr(xDBResult.FirstData)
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

    Set xParameterList = Nothing

End Function


Function afInsert_WCKouteihyoKoukaisaki()
'************************************************************************
'*  関数名      : Function afInsert_WCKouteihyoKoukaisaki()
'*  機能概要    : 店舗指定公開時のWC_調理工程表公開先設定のINSERT
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************

    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsert_WCKouteihyoKoukaisaki = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " INSERT INTO [WC_調理工程表公開先設定] "
    xSql = xSql & "   ( "
    xSql = xSql & "    [SESSIONID] "
    xSql = xSql & "   ,[作成日時] "
    xSql = xSql & "   ,[サーバー名] "
    xSql = xSql & "   ,[調理工程表ID] "
    xSql = xSql & "   ,[企業CD] "
    xSql = xSql & "   ,[店舗CD] "
    xSql = xSql & "   ,[店舗名称] "
    xSql = xSql & "   ,[非公開区分] "
    xSql = xSql & "   ,[店舗独自の調理工程表存在区分] "
    xSql = xSql & "   ,[店舗ﾒﾆｭｰﾚｼﾋﾟ存在区分] "
    xSql = xSql & "   ,[店舗派生履歴ﾃﾞｰﾀ存在区分] "
    xSql = xSql & "   ) "
    xSql = xSql & " VALUES "
    xSql = xSql & "   ( "
    xSql = xSql & "    ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)                   'セッションID, varchar(20)
    xSql = xSql & "   ,? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)                 '作成日時, varchar(19)
    xSql = xSql & "   ,? "
    Call xParameterList.AddVarchar(apstrServerName, 20)                     'サーバー名, varchar(20)
    xSql = xSql & "   ,? "
    Call xParameterList.AddNumeric(apstrBaseKouteihyoId, 32, 0)             '調理工程表ID, numeric(32, 0)
    xSql = xSql & "   ,? "
    Call xParameterList.AddNumeric(aplngBaseKigyoCode, 8, 0)                '企業CD, numeric(8, 0)
    xSql = xSql & "   ,? "
    Call xParameterList.AddNumeric(aplngBaseTenpoCode, 4, 0)                '店舗CD, numeric(4, 0)
    xSql = xSql & "   ,? "
    Call xParameterList.AddVarchar(apstrTenpoName, 50)                      '店舗名称, varchar(50)
    '各フラグ値は、この機能からは固定値
    xSql = xSql & "   ,0 "      '非公開設定区分
    xSql = xSql & "   ,0 "      '店舗独自の調理工程表存在区分
    xSql = xSql & "   ,1 "      '店舗ﾒﾆｭｰﾚｼﾋﾟ存在区分
    xSql = xSql & "   ,0 "      '店舗派生履歴ﾃﾞｰﾀ存在区分
    xSql = xSql & "   ) "

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsert_WCKouteihyoKoukaisaki(makeKouteihyoAjax_koukai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsert_WCKouteihyoKoukaisaki = True
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select

    Set xParameterList = Nothing


End Function


Function afExecuteBatch()
'************************************************************************
'*  関数名      : Function afExecuteBatch()
'*  機能概要    : バッチ起動処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xExe        '実行するバッチコマンドのフルパス＋引数
    Dim xWshShell   'WScript.Shellオブジェクト
    
    afExecuteBatch = False
    
    xExe = ""
    xExe = xExe & SERVER_EXEPATH & "BATCH\TCP130\TCP130.exe " & apstrKoukaiLogShoriId
    
On Error Resume Next 'Require For ExecuteBatch : バッチ起動の為に必要
    
    'EXE実行
    Set xWshShell = Server.CreateObject("WScript.Shell")
    xWshShell.Run xExe
    Set xWshShell = Nothing
    If err <> 0 Then
        aplngResultCode = G_CON_RESULT_CODE_NG
        Call csWriteErrorLog("afExecuteBatch(kensakuAjax_sample.asp)", "バッチ起動エラー:" & err.Description)
        Exit Function
    End If
    
    afExecuteBatch = True
End Function

Sub asCreateJSON_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asCreateJSON_MeisaiUpdate()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xMessage
    Select Case aplngResultCode
    Case P_CON_RESULT_CODE_KOUKAI_OK
        '"登録が終了しました。"
        xMessage = afGetMessage(aplngResultCode)
    Case P_CON_RESULT_CODE_KOUKAI_DELETED
        '"他ユーザにより対象の調理工程表が削除されています。<br/>調理工程表一覧画面から検索しなおしてください。"
        xMessage = afGetMessage(aplngResultCode)
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        '"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
        xMessage = MSG_ERR001
    Case Else
        '"サーバーエラーです。"
        xMessage = MSG_ERR057
    End Select
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "lngResultCode"    : <% cwStr(aplngResultCode) %>
,"strResultMessage" : "<% Response.Write xMessage %>"
,"strShoriId"       : "<% cwStr(apstrKoukaiLogShoriId) %>"
}
<%
End Sub
%>
