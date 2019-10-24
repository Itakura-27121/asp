<!-- default_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
    
    '■変数宣言
    'エラーコード
    Dim apintDefault_ErrCd
    apintDefault_ErrCd = 0
    '　⇒マスタ不備やDB接続不可等、処理を継続できないようなエラーの場合に利用
    '　　（登録処理エラー等の場合は各画面にて）
    
    '処理モード
    Dim apintDefault_ShoriMode
    '　⇒実行処理、画面表示の制御に利用
    
    
    
Sub asInitialize_Default()
'************************************************************************
'*  関数名      : Sub asInitialize_Default()
'*  機能概要    : 画面表示制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.1.15  No.14_003 勤怠シフト改修５次 時間入力・画面遷移追加対応 by 吉村
'*              : Rev 15.8.31 自動チェックツールの判定箇所を修正 by 力久
'************************************************************************
    
    
    '--------------------------------------------------
    ' セッション処理
    '--------------------------------------------------
    'セッションの値設定
    Call cfSessionSet
    'セッションチェック
    If Not cfSessionCheck_t() Then
        Response.End()
    End If
    '現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
    Call csCheckUseFunction(SESSION("PROCID"))
    
    '--------------------------------------------------
    ' デバッグモード向け共通処理呼出
    '--------------------------------------------------
    Call csCollectDebugInformation(apblnConst_DebugMode, apDebugInformation)
    
    
    '--------------------------------------------------
    ' 処理モード設定
    '--------------------------------------------------
    apintDefault_ShoriMode    = P_CON_SHORI_MODE_MEISAI
    '前画面からの引継値が存在する場合は取得
    If Trim(CStr(Request("hidShoriMode"))) <> "" Then
        apintDefault_ShoriMode = CLng(Trim(CStr(Request("hidShoriMode"))))
    End If
    
    
    '--------------------------------------------------
    ' 画面表示前処理実行
    '--------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    Set apPageMoveUtil = New PageMoveUtil
    'DB接続
    If cfConnectDatabase Then
        '表示タイトル設定
        Select Case apintDefault_ShoriMode
            Case P_CON_SHORI_MODE_MEISAI
                apstrTitle = P_CON_TITLE_BROWSER
        End Select
        'サブタイトルなし：apstrSubTitle = cfGetSubTitle(P_CON_SUB_TITLE_ID, P_CON_SUB_TITLE_NO, apstrLogName, apblnConst_DebugMode)
        
        '処理モードによって行う処理を制御
        Select Case apintDefault_ShoriMode
            Case P_CON_SHORI_MODE_MEISAI
                '明細検索・表示画面の表示前処理を実行
                asInitialize_Meisai()
        End Select
        
        'DB接続解除
        Call cfCloseDatabase
        
    Else
        'DB接続エラー
        apintDefault_ErrCd = 99
    End If
    
    
    '--------------------------------------------------
    ' HTML生成処理実行
    '--------------------------------------------------
    Call asCreateHtml_Default()
    Set apPageMoveUtil = Nothing
    Set apRequestDataMap = Nothing
    
End Sub
%>
