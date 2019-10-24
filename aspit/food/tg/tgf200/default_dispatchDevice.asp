<!-- default_dispatchDevice.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_dispatchDevice.asp
'*  機能概要    : デバイス振り分け処理ASP
'*  備考        : 
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 16.8.9   No.16_017 棚卸入力ユーザレスポンス対応 by 末永
'************************************************************************

Sub asInitialize_Default()
'************************************************************************
'*  関数名      : Sub asInitialize_Default()
'*  機能概要    : 初期制御処理
'*  引数        : 無し
'*  備考        : 通常のdefault_framework.aspに実装する代わりにこのASPで振り分けを行う。
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 16.8.9   No.16_017 棚卸入力ユーザレスポンス対応 by 末永
'************************************************************************
    '--------------------------------------------------
    ' セッション処理
    '--------------------------------------------------
    'セッションの値設定
    Call cfSessionSet
    'セッションチェック
    If Not cfValidateSessionConnection() Then
        Response.End()
    End If

    If cfEqDeviceType(G_CON_DEVICE_PC) Then
        'PCの場合
        Call asInitialize_Default_pc()
    End If
    If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
        'スマートフォンの場合
        Call asInitialize_Default_smartp()
    End If
    If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
        'タブレットの場合
        Call asInitialize_Default_tablet()
    End If
    
End Sub
%>
