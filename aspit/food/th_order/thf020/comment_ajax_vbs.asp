<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql_shokuzai.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_order_cpt.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/maintenance_vbs.asp"-->

<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../thf020/const.asp"-->
<!--#INCLUDE FILE="../thf020/UserActionLog.asp"-->
<!--#INCLUDE FILE="../thf020/function_TuikaHatchu_vbs.asp"-->
<!--#INCLUDE FILE="../thf020/comment_ajax_html.asp"-->


<%
'************************************************************************
'*  ファイル名  : comment_ajax_vbs.asp
'*  機能概要    : ｺﾒﾝﾄ入力レイヤー画面のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.11.19 新規作成 by 森川
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 17.4.24  「Request("strLogName")」→「apstrLogName」 by 吉村
'************************************************************************
    '■変数宣言
    Dim apintResultCode	            '処理結果
    Dim apintCommentShoriMode       '処理モード
    Dim apstrCreateDateTime         '作成日時
    Dim apstrServerName             'ｻｰﾊﾞｰ名
    Dim apRequestDataMap
    
    Dim apintTenpoCD                '店舗CD
    Dim apstrTenpoName              '店舗名称
    Dim apintBumonCD                '部門CD
    Dim apstrBumonName              '部門名称
    Dim aplngShiiresakiCD           '仕入先CD
    Dim apstrShiiresakiName         '仕入先名称
    Dim apintHaisoPatternCD         '配送ﾊﾟﾀｰﾝCD
    Dim apstrHaisoPatternName       '配送ﾊﾟﾀｰﾝ名称
    Dim apstrNohinDate              '納品日
    
    Dim apHatchuCommentData()       '発注ｺﾒﾝﾄ配列
    
    
    Call csMonitorLog("comment_ajax_vbs.asp", "START")    

    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Response.End
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    apstrLogName            = apRequestDataMap.GetStr("strLogName")
    apintCommentShoriMode   = apRequestDataMap.GetInt("intShoriMode", P_CON_SHORI_MODE_COMMENT_DISPLAY)
    apintTenpoCD            = apRequestDataMap.GetInt("intTenpoCD", 0)
    apstrTenpoName          = apRequestDataMap.GetStr("strTenpoName")
    apintBumonCD            = apRequestDataMap.GetInt("intBumonCD", 0)
    apstrBumonName          = apRequestDataMap.GetStr("strBumonName")
    aplngShiiresakiCD       = apRequestDataMap.GetLng("lngShiiresakiCD", 0)
    apstrShiiresakiName     = apRequestDataMap.GetStr("strShiiresakiName")
    apintHaisoPatternCD     = apRequestDataMap.GetInt("intHaisoPatternCD", 0)
    apstrHaisoPatternName   = apRequestDataMap.GetStr("strHaisoPatternName")
    apstrNohinDate          = apRequestDataMap.GetStr("strNohinDate")
    apstrCreateDateTime     = apRequestDataMap.GetStr("strCreateDateTime_Comment")
    
	
    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Response.End
    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    Call asMain()
    
    '--------------------------------------------------
    ' DB接続解除
    '--------------------------------------------------
    Call cfCloseDatabase
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    If apintCommentShoriMode = P_CON_SHORI_MODE_COMMENT_DISPLAY _
     And apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
     'コメントレイヤ表示モード and 処理成功時
        Call asCreateHtml_Comment()
    Else
        Call asCreateHtml_Comment_ResultMessage(apintResultCode)
    End If
    
    Set apRequestDataMap = Nothing
    
    Call csMonitorLog("comment_ajax_vbs.asp", "END")
    
'************************************************************************
'*  関数名      : asMain()
'*  機能概要    : メイン
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.11.19 新規作成 by 森川
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
Sub asMain()
    
    Call csMonitorLog("comment_ajax_vbs.asp", "asMain")
    
    apintResultCode = G_CON_RESULT_CODE_NG
    
    'ｻｰﾊﾞｰ名の取得
    apstrServerName = cfGetServerName()
    
    Select Case apintCommentShoriMode
    Case P_CON_SHORI_MODE_COMMENT_DISPLAY
        '【コメントレイヤ表示時】
        If apstrCreateDateTime ="" Then
            '初回起動時
            apstrCreateDateTime = cfSetDatetime()
            
            If Not afDeleteWkCommentData() Then
                Exit Sub
            End If
            
            If Not afInsertWkCommentData() Then
                Exit Sub
            End If
        End If
        
        '発注コメント表示用データ取得
        If Not afGetHatchuComment() Then
            Exit Sub
        End If
            
        
    Case P_CON_SHORI_MODE_COMMENT_INSERT
        '【コメント登録時】
        
        '更新処理実行
        If Not afUpdateWkCommentData() Then
            Exit Sub
        End If
        
    End Select
    
    apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
End Sub

Function afDeleteWkCommentData()
'************************************************************************
'*  関数名　　: afDeleteWkCommentData() 
'*  機能概要　: [WH_発注ｺﾒﾝﾄF]のデータを削除する
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　: 無し
'*  更新履歴  : Rev 14.11.19 新規作成 by 森川
'*            : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xResultCode
    
    afDeleteWkCommentData = False
    
    Set xParameterList = New ParameterList
    
    xSql = ""
    xSql = xSql & " DELETE FROM [WH_発注ｺﾒﾝﾄF] "
    xSql = xSql & " WHERE  [SESSIONID] = ? "
    xSql = xSql & "     AND [作成日時] = ? "
    xSql = xSql & "     AND [ｻｰﾊﾞｰ名] = ?"
    
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID
    Call xParameterList.AddVarchar(apstrCreateDateTime, 19)     '作成日時
    Call xParameterList.AddVarchar(apstrServerName, 20)         'ｻｰﾊﾞｰ名
    
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afDeleteWkCommentData(comment_ajax_vbs.asp)", apstrLogName,apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If
    
    afDeleteWkCommentData = True

End Function

Function afInsertWkCommentData()
'************************************************************************
'*  関数名　　: afInsertWkCommentData() 
'*  機能概要　: [H_発注ｺﾒﾝﾄF]の登録済みﾃﾞｰﾀを[WH_発注ｺﾒﾝﾄF]に登録する
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　: 追加設定のｺﾒﾝﾄ（追加配送区分=1）のみ取得する
'*  更新履歴  : Rev 14.11.19 新規作成 by 森川
'*            : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xResultCode 
    Dim xstrWH_HatchuNyuryoku_CreateDate    '[WH_発注入力更新]作成日時
    
    afInsertWkCommentData = False
    
    Call csMonitorLog("comment_ajax_vbs.asp", "afInsertWkCommentData")
    
    xstrWH_HatchuNyuryoku_CreateDate = apRequestDataMap.GetStr("strCreateDateTime")
    
    Set xParameterList = New ParameterList
    
    xSql = ""
    xSql = xSql & " INSERT INTO [WH_発注ｺﾒﾝﾄF] ("
    xSql = xSql & "  [SESSIONID]"
    xSql = xSql & " ,[作成日時]"
    xSql = xSql & " ,[ｻｰﾊﾞｰ名]"
    xSql = xSql & " ,[企業CD]"
    xSql = xSql & " ,[店舗CD]"
    xSql = xSql & " ,[部門CD]"
    xSql = xSql & " ,[仕入先CD]"
    xSql = xSql & " ,[営業所CD]"
    xSql = xSql & " ,[配送ﾊﾟﾀｰﾝCD]"
    'xSql = xSql & " ,[当日ﾌﾗｸﾞ]"
    xSql = xSql & " ,[納品日]"
    xSql = xSql & " ,[発注ｺﾒﾝﾄ]"
    xSql = xSql & " ,[発注日]"
    xSql = xSql & " ,[締ﾌﾗｸﾞ]"
    xSql = xSql & " ,[締日時]"
    xSql = xSql & " ,[追加配送区分]"
    xSql = xSql & " ,[ﾕｰｻﾞID]"
    xSql = xSql & " ,[更新日付]"
    xSql = xSql & " ) SELECT "
    xSql = xSql & "  ? AS [SESSIONID] "
    xSql = xSql & " ,? AS [作成日時] "
    xSql = xSql & " ,? AS [ｻｰﾊﾞｰ名] "
    xSql = xSql & " ,TMP.[企業CD] "
    xSql = xSql & " ,TMP.[店舗CD] "
    xSql = xSql & " ,TMP.[部門CD] "
    xSql = xSql & " ,TMP.[仕入先CD] "
    xSql = xSql & " ,TMP.[営業所CD] "
    xSql = xSql & " ,TMP.[配送ﾊﾟﾀｰﾝCD] "
    'xSql = xSql & " ,[当日ﾌﾗｸﾞ] "
    xSql = xSql & " ,TMP.[納品日] "
    xSql = xSql & " ,TMP.[発注ｺﾒﾝﾄ] "
    xSql = xSql & " ,TMP.[発注日] "
    xSql = xSql & " ,TMP.[締ﾌﾗｸﾞ] "
    xSql = xSql & " ,TMP.[締日時] "
    xSql = xSql & " ,TMP.[追加配送区分] "
    xSql = xSql & " ,TMP.[ﾕｰｻﾞID] "
    xSql = xSql & " ,TMP.[更新日付] "
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID
    Call xParameterList.AddVarchar(apstrCreateDateTime, 19)     '作成日時
    Call xParameterList.AddVarchar(apstrServerName, 20)         'ｻｰﾊﾞｰ名
    
    xSql = xSql & " FROM ( "
    '--締済コメントの取得
    xSql = xSql & "     SELECT"
    xSql = xSql & "      [H_発注ｺﾒﾝﾄF].[企業CD] "
    xSql = xSql & "     ,[H_発注ｺﾒﾝﾄF].[店舗CD] "
    xSql = xSql & "     ,[H_発注ｺﾒﾝﾄF].[部門CD] "
    xSql = xSql & "     ,[H_発注ｺﾒﾝﾄF].[仕入先CD] "
    xSql = xSql & "     ,[H_発注ｺﾒﾝﾄF].[営業所CD] "
    xSql = xSql & "     ,[H_発注ｺﾒﾝﾄF].[配送ﾊﾟﾀｰﾝCD] "
    xSql = xSql & "     ,[H_発注ｺﾒﾝﾄF].[納品日] "
    xSql = xSql & "     ,[H_発注ｺﾒﾝﾄF].[発注ｺﾒﾝﾄ] "
    xSql = xSql & "     ,[H_発注ｺﾒﾝﾄF].[発注日] "
    xSql = xSql & "     ,[H_発注ｺﾒﾝﾄF].[締ﾌﾗｸﾞ] "
    xSql = xSql & "     ,[H_発注ｺﾒﾝﾄF].[締日時] "
    xSql = xSql & "     ,[H_発注ｺﾒﾝﾄF].[追加配送区分] "
    xSql = xSql & "     ,[H_発注ｺﾒﾝﾄF].[ﾕｰｻﾞID] "
    xSql = xSql & "     ,[H_発注ｺﾒﾝﾄF].[更新日付] "
    xSql = xSql & "     FROM [H_発注ｺﾒﾝﾄF] WITH(NOLOCK) "
    xSql = xSql & "     WHERE [H_発注ｺﾒﾝﾄF].[企業CD] = ? "
    xSql = xSql & "         AND [H_発注ｺﾒﾝﾄF].[店舗CD] = ? "
    xSql = xSql & "         AND [H_発注ｺﾒﾝﾄF].[部門CD] = ? "
    xSql = xSql & "         AND [H_発注ｺﾒﾝﾄF].[仕入先CD] = ? "
    xSql = xSql & "         AND [H_発注ｺﾒﾝﾄF].[配送ﾊﾟﾀｰﾝCD] = ? "
    xSql = xSql & "         AND [H_発注ｺﾒﾝﾄF].[追加配送区分] = 1 "
    xSql = xSql & "         AND [H_発注ｺﾒﾝﾄF].[納品日] = ? "
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
    Call xParameterList.AddNumeric(apintTenpoCD, 4, 0)          '店舗CD
    Call xParameterList.AddNumeric(apintBumonCD, 4, 0)          '部門CD
    Call xParameterList.AddNumeric(aplngShiiresakiCD, 8, 0)     '仕入先CD
    Call xParameterList.AddNumeric(apintHaisoPatternCD, 4, 0)   '配送ﾊﾟﾀｰﾝCD
    Call xParameterList.AddVarchar(apstrNohinDate, 10)          '納品日
    
    '--未締ｺﾒﾝﾄ分の登録
    xSql = xSql & "     UNION"
    xSql = xSql & "     SELECT TOP 1"
    xSql = xSql & "      Wk_発注入力.[企業CD] "
    xSql = xSql & "     ,Wk_発注入力.[店舗CD] "
    xSql = xSql & "     ,Wk_発注入力.[部門CD] "
    xSql = xSql & "     ,Wk_発注入力.[仕入先CD] "
    xSql = xSql & "     ,Wk_発注入力.[営業所CD] "
    xSql = xSql & "     ,Wk_発注入力.[配送ﾊﾟﾀｰﾝCD] "
    xSql = xSql & "     ,Wk_発注入力.[納品日] "
    xSql = xSql & "     ,'' AS [発注ｺﾒﾝﾄ] "
    xSql = xSql & "     ,Wk_発注入力.[発注日] "
    xSql = xSql & "     ,0 AS [締ﾌﾗｸﾞ] "
    xSql = xSql & "     ,'' AS [締日時] "
    xSql = xSql & "     ,1 AS [追加配送区分] "
    xSql = xSql & "     ,'' AS [ﾕｰｻﾞID] "
    xSql = xSql & "     ,'' AS [更新日付] "
    xSql = xSql & "     FROM [WH_発注入力更新2014] AS Wk_発注入力 WITH(NOLOCK) "
    xSql = xSql & "     WHERE Wk_発注入力.[SESSIONID] = ? "
    xSql = xSql & "         AND Wk_発注入力.[作成日時] = ? "
    xSql = xSql & "         AND Wk_発注入力.[企業CD] = ? "
    xSql = xSql & "         AND Wk_発注入力.[店舗CD] = ? "
    xSql = xSql & "         AND Wk_発注入力.[部門CD] = ? "
    xSql = xSql & "         AND Wk_発注入力.[仕入先CD] = ? "
    xSql = xSql & "         AND Wk_発注入力.[配送ﾊﾟﾀｰﾝCD] = ? "
    xSql = xSql & "         AND Wk_発注入力.[納品日] = ? "
    xSql = xSql & " ) AS TMP"
    
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID
    Call xParameterList.AddVarchar(xstrWH_HatchuNyuryoku_CreateDate, 19)     '作成日時
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
    Call xParameterList.AddNumeric(apintTenpoCD, 4, 0)          '店舗CD
    Call xParameterList.AddNumeric(apintBumonCD, 4, 0)          '部門CD
    Call xParameterList.AddNumeric(aplngShiiresakiCD, 8, 0)     '仕入先CD
    Call xParameterList.AddNumeric(apintHaisoPatternCD, 4, 0)   '配送ﾊﾟﾀｰﾝCD
    Call xParameterList.AddVarchar(apstrNohinDate, 10)          '納品日
    
    Call csSQLMonitorLog("comment_ajax_vbs.asp", "afInsertWkCommentData", xSql, xParameterList)
    
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afInsertWkCommentData(comment_ajax_vbs.asp)", apstrLogName,apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If

    Set xParameterList = Nothing
    
    afInsertWkCommentData = True
    

End Function

Function afGetHatchuComment()
'************************************************************************
'*  関数名　　: afGetHatchuComment() 
'*  機能概要　: 発注コメント情報取得
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　: タブレット・スマホは入力件数も取得
'*            : ワークの情報を取得
'*  更新履歴  : Rev 14.11.19 新規作成 by 森川
'*            : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xIdx		'ｲﾝﾃﾞｯｸｽ
    Dim xDate
    Dim xResultCode
    
    afGetHatchuComment = False
    
    Call csMonitorLog("comment_ajax_vbs.asp", "afGetHatchuComment")
    
    Set xParameterList = New ParameterList
    
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & " [WH_発注ｺﾒﾝﾄF].[納品日] "
    xSql = xSql & ",[WH_発注ｺﾒﾝﾄF].[発注ｺﾒﾝﾄ] "
    xSql = xSql & ",[WH_発注ｺﾒﾝﾄF].[更新日付] "
    xSql = xSql & ",[WH_発注ｺﾒﾝﾄF].[ﾕｰｻﾞID] "
    xSql = xSql & ",[WH_発注ｺﾒﾝﾄF].[締日時] "
    xSql = xSql & ",[WH_発注ｺﾒﾝﾄF].[締ﾌﾗｸﾞ] "
    If Not cfEqDeviceType(G_CON_DEVICE_PC) Then
        'タブレット・スマホの場合
        xSql = xSql & ",COUNT(TMP_入力件数用.[企業CD]) AS 入力件数 "
    End If
    xSql = xSql & " FROM [WH_発注ｺﾒﾝﾄF] WITH(NOLOCK) "
    If Not cfEqDeviceType(G_CON_DEVICE_PC) Then
        'タブレット・スマホの場合
        xSql = xSql & " LEFT JOIN ( "
        xSql = xSql & "     SELECT "
        xSql = xSql & "      [WH_発注ｺﾒﾝﾄF].[企業CD] "
        xSql = xSql & "     ,[WH_発注ｺﾒﾝﾄF].[店舗CD] "
        xSql = xSql & "     ,[WH_発注ｺﾒﾝﾄF].[部門CD] "
        xSql = xSql & "     ,[WH_発注ｺﾒﾝﾄF].[仕入先CD] "
        xSql = xSql & "     ,[WH_発注ｺﾒﾝﾄF].[配送ﾊﾟﾀｰﾝCD] "
        xSql = xSql & "     ,[WH_発注ｺﾒﾝﾄF].[納品日] "
        xSql = xSql & "     ,[WH_発注ｺﾒﾝﾄF].[追加配送区分] "
        xSql = xSql & "     FROM [WH_発注ｺﾒﾝﾄF] WITH (NOLOCK) "
        xSql = xSql & "     WHERE [WH_発注ｺﾒﾝﾄF].[SESSIONID] = ? "
        xSql = xSql & "         AND [WH_発注ｺﾒﾝﾄF].[作成日時] = ? "
        xSql = xSql & "         AND [WH_発注ｺﾒﾝﾄF].[ｻｰﾊﾞｰ名] = ? "
        xSql = xSql & "         AND [WH_発注ｺﾒﾝﾄF].[追加配送区分] = 1 "
        xSql = xSql & "         AND [WH_発注ｺﾒﾝﾄF].[締ﾌﾗｸﾞ] = 1 "
        Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID
        Call xParameterList.AddVarchar(apstrCreateDateTime, 19)     '作成日時
        Call xParameterList.AddVarchar(apstrServerName, 20)         'ｻｰﾊﾞｰ名
        xSql = xSql & " ) AS TMP_入力件数用 "
        xSql = xSql & " ON [WH_発注ｺﾒﾝﾄF].[企業CD] = TMP_入力件数用.[企業CD] "
        xSql = xSql & " AND [WH_発注ｺﾒﾝﾄF].[店舗CD] = TMP_入力件数用.[店舗CD] "
        xSql = xSql & " AND [WH_発注ｺﾒﾝﾄF].[部門CD] = TMP_入力件数用.[部門CD] "
        xSql = xSql & " AND [WH_発注ｺﾒﾝﾄF].[仕入先CD] = TMP_入力件数用.[仕入先CD] "
        xSql = xSql & " AND [WH_発注ｺﾒﾝﾄF].[配送ﾊﾟﾀｰﾝCD] = TMP_入力件数用.[配送ﾊﾟﾀｰﾝCD] "
        xSql = xSql & " AND [WH_発注ｺﾒﾝﾄF].[納品日] = TMP_入力件数用.[納品日] "
    End If
    xSql = xSql & " WHERE [WH_発注ｺﾒﾝﾄF].[SESSIONID] = ? "
    xSql = xSql & "     AND [WH_発注ｺﾒﾝﾄF].[作成日時] = ? "
    xSql = xSql & "     AND [WH_発注ｺﾒﾝﾄF].[ｻｰﾊﾞｰ名] = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID
    Call xParameterList.AddVarchar(apstrCreateDateTime, 19)     '作成日時
    Call xParameterList.AddVarchar(apstrServerName, 20)         'ｻｰﾊﾞｰ名
    
    xSql = xSql & " GROUP BY "
    xSql = xSql & " [WH_発注ｺﾒﾝﾄF].[納品日] "
    xSql = xSql & ",[WH_発注ｺﾒﾝﾄF].[発注ｺﾒﾝﾄ] "
    xSql = xSql & ",[WH_発注ｺﾒﾝﾄF].[更新日付] "
    xSql = xSql & ",[WH_発注ｺﾒﾝﾄF].[ﾕｰｻﾞID] "
    xSql = xSql & ",[WH_発注ｺﾒﾝﾄF].[締日時] "
    xSql = xSql & ",[WH_発注ｺﾒﾝﾄF].[締ﾌﾗｸﾞ] "
    
    xSql = xSql & " ORDER BY "
    xSql = xSql & "  [WH_発注ｺﾒﾝﾄF].[締ﾌﾗｸﾞ] DESC "
    xSql = xSql & " ,[WH_発注ｺﾒﾝﾄF].[更新日付] "
    
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, apHatchuCommentData, "afGetHatchuComment(comment_ajax_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        afGetHatchuComment = True
    Case SQL_DATA_NONE
        'SQLﾛｸﾞを出力
        Call csOutputSqlLogError_Param("afGetHatchuComment(comment_ajax_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
    Case Else
        'SQL_NG
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing	
    
End Function

Function afUpdateWkCommentData()
'************************************************************************
'*  関数名　　: afUpdateWkCommentData() 
'*  機能概要　: [WH_発注ｺﾒﾝﾄF]の更新処理
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　: 無し
'*  更新履歴  : Rev 14.11.19 新規作成 by 森川
'*            : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    '更新項目
    Dim xstrComment
    Dim xstrUserId
    Dim xstrUpdateTime
    Dim xResultCode

    afUpdateWkCommentData = False
    
    Call csMonitorLog("comment_ajax_vbs.asp", "afUpdateWkCommentData")
    
    xstrComment = apRequestDataMap.GetStr("strComment")
    
    If xstrComment = "" Then
        xstrUserId = ""
        xstrUpdateTime = ""
    Else
        xstrUserId = apstrLogonUserId
        xstrUpdateTime = cfSetDatetime()
    End If
    
    Set xParameterList = New ParameterList
    
    xSql = ""
    xSql = xSql & " UPDATE [WH_発注ｺﾒﾝﾄF] SET"
    xSql = xSql & "  [発注ｺﾒﾝﾄ] = ?"
    xSql = xSql & " ,[ﾕｰｻﾞID] = ?"
    xSql = xSql & " ,[更新日付] = ?"
    Call xParameterList.AddVarchar(xstrComment, 200)                                '発注ｺﾒﾝﾄ
    Call xParameterList.AddVarchar(xstrUserId, 8)                                   'ﾕｰｻﾞID
    Call xParameterList.AddVarchar(xstrUpdateTime, 19)                              '更新日付
    xSql = xSql & " WHERE [WH_発注ｺﾒﾝﾄF].[SESSIONID] = ? "
    xSql = xSql & "     AND [WH_発注ｺﾒﾝﾄF].[作成日時] = ? "
    xSql = xSql & "     AND [WH_発注ｺﾒﾝﾄF].[ｻｰﾊﾞｰ名] = ? "
    xSql = xSql & "     AND [WH_発注ｺﾒﾝﾄF].[締ﾌﾗｸﾞ] = 0 "
    Call xParameterList.AddVarchar(Session.SessionID, 20)                           'SESSIONID
    Call xParameterList.AddVarchar(apstrCreateDateTime, 19)                         '作成日時
    Call xParameterList.AddVarchar(apstrServerName, 20)                             'ｻｰﾊﾞｰ名

    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afUpdateWkCommentData(comment_ajax_vbs.asp)", apstrLogName,apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If
    
    Set xParameterList = Nothing
    
    
    afUpdateWkCommentData = True
    
End Function

%>