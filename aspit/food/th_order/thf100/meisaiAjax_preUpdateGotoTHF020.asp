<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../thf100/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : meisaiAjax_preUpdateGotoTHF020.asp
'*  機能概要    : 発注入力遷移前更新処理のajax処理
'*  備考        : 旧：meisai_ajax_search.aspから分離
'*  更新履歴    : Rev 16.9.8   No.16_028 スマホ一発発注　他 新規作成 by 吉村
'*              : Rev 17.10.12 No.17_063 エラー改善_出荷確定一覧、勤怠データダウンロード、発注状況一覧(s-789) by 吉村み
'*              : Rev 21.8.11  No.253 接続APサーバー切替り対応_ASP発注入力 SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾  
'************************************************************************
    
    Call csMonitorLog("meisaiAjax_preUpdateGotoTHF020.asp", "START")
    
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
    apstrLogName                    = apRequestDataMap.GetStr("strLogName")
    apstrHachubiChangeTime          = apRequestDataMap.GetStr("strHachubiChangeTime")           '発注日切替時刻
    apintReqTenpoCd                 = apRequestDataMap.GetLng("lngTenpoCd", 0)                  '店舗コード
    apintReqBumonCd                 = apRequestDataMap.GetLng("lngBumonCd", 0)                  '部門コード(※Rev 16.9.8からは画面指定値)
    apintReqZenBumonFlag            = apRequestDataMap.GetLng("lngZenBumonFlag", 0)             '全部門フラグ
    apstrReqHatchuSoteibi           = apRequestDataMap.GetStr("strHacchuSouteiDate")            '発注想定日
    apstrBaseDay                    = apRequestDataMap.GetStr("strBaseDate")                    '基点日
    apstrSourceId                   = apRequestDataMap.GetStr("strSourceId")                    'イベント起動元情報
    apstrHachubi                    = apRequestDataMap.GetStr("strHachubi")                     '発注日
    apstrReqWorkCreateDateTime_THF100   = apRequestDataMap.GetStr("strWorkCreateDate")          '発注状況一覧ワーク作成日時
    apintDefault_ErrCd  = G_CON_RESULT_CODE_SUCCESSFUL
    agblnDebugMode      = apblnConst_DebugMode
    agstrLogName        = apstrLogName
    
    Call csWriteDebugLog("(kensakuLoad_meisai.asp)", "apstrSourceId=" & apstrSourceId)
    
    Call csCollectOperationLog("発注入力遷移前更新")
    
    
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
        apintDefault_ErrCd = G_CON_RESULT_CODE_NG
    End If
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Call asCreateJSON_UpdateResult()
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.9.8   No.16_028 スマホ一発発注　他 新規作成 by 吉村
'************************************************************************
    
    '--------------------------------------------------------
    ' 画面の内容をワークテーブルに反映（※配送パターンリスト未登録ならばそれも登録）
    '--------------------------------------------------------
    If Not afUpdateWork_Input() Then
        Exit Sub
    End If
    
    If apstrSourceId = "imgCmdOrderInput" Then
        '発注入力ボタンからの押下時は、１つ以上選択チェックが必要
        If Not afValidateExistsChoice() Then
            Exit Sub
        End If
    End If
    
End Sub


Function afValidateExistsChoice()
'************************************************************************
'*  関数名      : Function afValidateExistsChoice
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE or G_CON_RESULT_CODE_NG or P_CON_MEISAI_KENSAKU_SENTAKU_NONE)
'*  備考        : 旧：afChkSentakuData
'*  更新履歴    : Rev 13.12.4  新規作成 by tamura
'*              : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 吉村
'*              : Rev 16.9.8   No.16_028 スマホ一発発注　他 処理の整理 by 吉村
'*              : Rev 17.10.12 No.17_063 エラー改善_出荷確定一覧、勤怠データダウンロード、発注状況一覧(s-789) by 吉村み
'*              : Rev 21.8.11   No.253 接続APサーバー切替り対応_ASP発注入力 SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾  
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    
    afValidateExistsChoice = False
    
    Call csMonitorLog("kensakuLoad_meisai.asp", "afValidateExistsChoice")
    
    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & "SELECT TOP 1 * FROM [WH_発注状況一覧2014] WITH(NOLOCK)"
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & " AND [AspitID] = ?"
    xSql = xSql & " AND [選択] = 1"
    Call xParameterList.AddVarchar(apstrReqWorkCreateDateTime_THF100, 19)   '作成日時
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)                  'AspitID
    
    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afValidateExistsChoice(meisaiAjax_preUpdateGotoTHF020.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        'OK
        afValidateExistsChoice = True
    Case SQL_DATA_NONE
        apintDefault_ErrCd  = P_CON_MEISAI_KENSAKU_SENTAKU_NONE
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function



Sub asCreateJSON_UpdateResult()
'************************************************************************
'*  関数名      : Sub asCreateJSON_UpdateResult()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.9.8   No.16_028 スマホ一発発注　他 新規作成 by 吉村
'************************************************************************
    Dim xMessage
    Select Case apintDefault_ErrCd
    Case G_CON_RESULT_CODE_SUCCESSFUL
        xMessage = ""
    Case P_CON_MEISAI_KENSAKU_SENTAKU_NONE
        xMessage = "仕入先を選択して下さい"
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
 "lngResultCode"    : <% cwStr(apintDefault_ErrCd) %>
,"strResultMessage" : "<% Response.Write xMessage %>"
}
<%
End Sub
%>
