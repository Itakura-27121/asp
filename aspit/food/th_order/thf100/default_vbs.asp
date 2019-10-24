<!-- default_vbs.asp -->
<%
Response.Charset = "Shift_JIS"

Sub asInitialize_Default()
'************************************************************************
'*  関数名      : Sub asInitialize_Default()
'*  機能概要    : 画面表示制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.4  新規作成 by tamura
'*              : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 コードチェックツール反映 by 吉村
'*              : Rev 16.9.8   No.16_028 スマホ一発発注　他 簡単ログオン対応、処理を整理 by 吉村
'*              : Rev 16.11.2  共通関数の引数変更対応 by 吉村
'*              : Rev 18.5.21 No.18_027 【ウオクニ】小分け可否設定、発注入力画面のPHP対応(s-845、s-857) by 鈴木
'************************************************************************
    'グローバル変数も利用
    agblnDebugMode  = apblnConst_DebugMode
    agstrLogName    = apstrLogName
    
    
    '--------------------------------------------------
    ' セッション処理
    '--------------------------------------------------
    'セッションチェック
    If Not cfValidateSessionAndRedirectLogon(apSpec) Then
        Exit Sub 'リダイレクトされたので終了
    End If
    apstrComType        = Trim(Session("ComType"))
    aplngLogonKigyoCd   = cfTryCLng(Trim(Session("wk_ComCd")), 0)
    apstrLogonUserId    = Trim(Session("LogonId"))
    
    '現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
    If Right(SESSION("PROCID"), 1) = "p" Then
        Call csCheckUseFunction(cfIIf(Session("Wk_ComType")="3", "THF01P", SESSION("PROCID")))
    Else
        Call csCheckUseFunction(cfIIf(Session("Wk_ComType")="3", "THF010", SESSION("PROCID")))
    End If
    
    
    
    '--------------------------------------------------
    ' デバッグモード向け共通処理呼出
    '--------------------------------------------------
    Call csCollectDebugInformation(apblnConst_DebugMode, apDebugInformation)
    
    
    '--------------------------------------------------
    ' 処理モード設定
    '--------------------------------------------------
    '前画面からの引継値が存在する場合は取得
    If Trim(CStr(Request("hidShoriMode"))) <> "" Then
        apintDefault_ShoriMode = CLng(Trim(CStr(Request("hidShoriMode"))))
    End If
    
    
    '--------------------------------------------------
    ' 画面表示前処理実行
    '--------------------------------------------------
    'DB接続
    Set apRequestDataMap = New RequestDataMap
    Set apPageMoveUtil = New PageMoveUtil
    If cfConnectDatabase Then
        If Not cfValidateLoginStatus() Then
            Call cfCloseDatabase
            Exit Sub 'リダイレクトされたので終了
        End If
        
        'タイトルの初期化処理
        Call asInitTitle_ByShoriMode()
        '処理モードによって行う処理を制御
        Call asInitialize_ByShoriMode()
        
        'DB接続解除
        Call cfCloseDatabase
        
    Else
        'DB接続エラー
        apintDefault_ErrCd = G_CON_RESULT_CODE_NG
    End If
    
    
    '--------------------------------------------------
    ' HTML生成処理実行
    '--------------------------------------------------
    Call asCreateHtml_Default()
    Set apPageMoveUtil = Nothing
    Set apRequestDataMap = Nothing
    
End Sub
%>
