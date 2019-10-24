<%Option Explicit%>
<%Response.Buffer = True%>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="login_main.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : logincheck.asp
'*  機能概要    : ログイン情報のチェック処理asp
'*  備考        : 主要処理はlogin_main.aspへ移動
'*  更新履歴    : 2009/04/02   Rev 9.4.2 BizAction廃止、メーカー対応 by 鈴木
'*              : 2009/08/28   Rev 9.8.28 ｾｯｼｮﾝ変数にﾕｰｻﾞ名(UserName)追加、ﾛｸﾞｵﾌ処理にAdmim用の変数ｸﾘｱを追加 by 大庭
'*              : 2010/10/13   Rev 10.10.13 クライアント証明書のチェックを追加 by 山村
'*              : Rev 15.6.22  デバイス判定対応 by 樋野
'*              : Rev 16.9.6   No.16_028 スマホ一発発注　他 簡単ログオン対応とパラメータ化クエリ対応と処理の整理 by 吉村
'*              : Rev 17.11.27 No.17_034 PHPログオン対応 ログオン処理をPHPへのリダイレクトに修正 by 吉村
'************************************************************************
    
    '主処理
    Call asMain()

Sub asMain()
'************************************************************************
'*  関数名      : asMain
'*  機能概要    : 主処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.9.6   No.16_028 スマホ一発発注 処理の整理 by 吉村
'*              : Rev 17.11.27 No.17_034 PHPログオン対応 ログオン処理をPHPへのリダイレクトに修正 by 吉村
'************************************************************************
    
    If CHK_URL <> "" Then
        '証明書チェックＵＲＬへ転送
        Response.Redirect "client_check.asp"
        Exit Sub
    End If
    
    '・変数初期化
    Session("MenuId") = ""
    
    
    '--------------------------------------------------------
    ' 処理フラグで処理分岐
    '--------------------------------------------------------
    Select Case Request("job")
    Case 1
        '・ログオン要求をPHPへリダイレクト
        Call asCreateHtml_LogonRedirect()
        'Select Case afLoginLogic()
        'Case 0
        '    'ログインＯＫ＆画面遷移済
        '    Exit Sub
        'Case 9      'メンテナンス中
        '    Session("ErrMsg") = "" 'login.aspでメンテナンスメッセージ取得
        'Case 10      'ログインＮＧ
        '    Session("ErrMsg") = "企業コード・会員様コード・パスワードのいずれかが間違っている為、ログオンに失敗しました。<br>ログオンし直してください。"
        'Case 20      '専用ＵＲＬへ
        '    Session("ErrMsg") = "このURLよりログインすることはできません。専用のURLよりログインしてください。"
        'Case 30      'IPアドレスＮＧ
        '    Session("ErrMsg") = "ご使用の端末からのログインは認められておりません。管理者にご確認ください。"
        'Case 40      '証明証ＮＧ
        '    Session("ErrMsg") = "正しい証明証がインストールされていません。証明書をご確認ください。"
        'Case 50      '転送先情報なし（※"include/db.inc"の設定が不正・通常あり得ない）
        '    Session("ErrMsg") = "システムエラー(管理者に問い合わせてください)"
        'Case Else   'エラー発生
        '    Session("ErrMsg") = "データベースエラー(管理者に問い合わせてください)"
        'End Select
        '
        ''ログイン画面へ転送
        'Response.Redirect "login.asp"
    Case 2
        '・Aspitホームへ移動（※Rev 16.9.6以降使用されない）
        Call asRedirectAspitHome()
    Case 3
        '・ログオフ要求をPHPへリダイレクト
        Call asCreateHtml_LogoffRedirect()
        'Call asLogoffLogic()
    Case 4
        '？？？？？（※現在使用されていない模様）
        Response.Redirect "default.asp"
    End Select
    
End Sub
%>
