<!-- login_main.asp Rev 18.6.5 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE virtual="/urlcheck/urlcheck.asp"-->                <% 'ログインユーザチェック用(IISサイトごとに設定が必要) %>
<!--#INCLUDE FILE="../food/common_t/include_core.asp"-->        <% '共通的な一括INCLUDE %>
<!--#INCLUDE FILE="../food/common/putlog.asp"-->                <% 'ログ出力ファイル %>
<!--#INCLUDE FILE="../food/common_t/vbs_vbscript_view.asp"-->   <% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../food/common_t/vbs_vbscript_sub.asp"-->    <% 'VBScript標準関数ファイル（cfGetBrowserNameなど） %>
<!--#INCLUDE FILE="include/db.inc" -->
<!--#INCLUDE FILE="login_devicecheck.asp"-->
<!--#INCLUDE FILE="login_deviceTypeSetter.asp"-->
<%
'************************************************************************
'*  ファイル名  : login_main.asp
'*  機能概要    : ポータルログオン画面で必要な関数を実装したasp
'*  備考        : login.aspとlogincheck.aspの機能を統合
'*              : ログオンにかかわるクラス以外では使用しないこと
'*  更新履歴    : Rev 16.9.6   No.16_028 スマホ一発発注　他 新規作成 by 吉村
'*              : Rev 16.11.29 No.16_058 ログオン履歴情報の改修  by 力久
'*              : Rev 17.8.17  No.17_034 PHP共通処理 asWriteRefererInfo()の追加 by 吉村
'*              : Rev 17.11.15 No.17_034 PHPログオン対応 by 松尾
'*              : Rev 17.11.27 No.17_034 PHPログオン対応 「LOAD_MAPPATH_2」を使用するように修正 by 吉村
'*              : Rev 18.6.5   ログオン画面タイトル変更（help-2235） by 末永
'************************************************************************
'変数宣言
Dim apstrKuValue            'KU値（簡単ログオン用）
Dim apstrKigyoCd            '企業CD（簡単ログオン用）
Dim apstrUserId             'ユーザID（簡単ログオン用）
Dim apstrPath               '転送先PATH（簡単ログオン用）
Dim apstrMaintenanceMsg     'メンテナンスメッセージ
Dim apstrDeviceMsg          'OSバージョンチェックメッセージ
Dim apActiveDeviceTbl()     '使用可能デバイス一覧（使用不可端末エラー用）
Dim apActiveDeviceCnt       '使用可能デバイス数
Dim apUserMasterTenpoCode   'M_ﾕｰｻﾞから取得した店舗CD

'定数宣言
'ResultCode用
Const P_CON_RESULT_CODE_SUCCESS        = 0 '成功時
Const P_CON_RESULT_CODE_MENTENANCE     = 9 'メンテナス中

agblnDebugMode = False
agstrLogName = "portal"
agstrMultiDeviceFlag = "1"  '念のためconst.aspのマルチデバイス対応フラグを立てる（※処理上は不要）

'******
'*----- login.aspのロジック
'******

Sub asLoginMain()
'************************************************************************
'*  関数名      : asLoginMain
'*  機能概要    : 主処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.9.6   No.16_028 スマホ一発発注 新規作成 by 吉村
'************************************************************************
Dim objBookmarkEncoder
Dim xSystemStatus
Dim xKuValue
    
    '・変数初期化
    Session("hidType") = ""
    Session("ComCD") = ""
    Session("LogonID") = ""
    Session("DeviceNumber") = ""
    Session("LogonDevice") = ""
    apstrKuValue = ""
    apstrKigyoCd = ""
    apstrUserId = ""
    apstrPath = ""
    apActiveDeviceCnt = 0
    
    '・クッキー使用可否チェック
    If Request("cookieEnabled") = "false" Then
        'クッキー無効の場合
        Call csWriteDebugLog("asLoginMain(login.asp)", "クッキー無効エラー")
        Call asCreateHtml_Error(200)
        Exit Sub
    End If
    
    '・簡単ログオン判定
    apstrKuValue = Trim(Request.Form("kuValue")) '※POSTのみ有効とするためRequest.Form
    If apstrKuValue <> "" Then
        Set objBookmarkEncoder = New BookmarkEncoder
        If objBookmarkEncoder.Decode(apstrKuValue) Then
            apstrKigyoCd = CStr(objBookmarkEncoder.KigyoCd)
            apstrUserId = objBookmarkEncoder.UserId
            apstrPath = Trim(Request.Form("strPath"))
        End If
        Set objBookmarkEncoder = Nothing
    End If
    
    '--------------------------------------------------------
    ' システム状態取得
    '--------------------------------------------------------
    'DB接続
    Session("DB_CONNECTSTRING_MSSQL") = DB_CONNECTSTRING_MSSQL
    If cfConnectDatabase Then
        'システム状態取得処理
        xSystemStatus = afGetSystemStatus()
        
        'DB接続解除
        Call cfCloseDatabase
    Else
        'DB接続エラー
        Call csWriteDebugLog("asLoginMain(login.asp)", "DB接続エラー")
        xSystemStatus = 999
    End If
    
    Select Case xSystemStatus
    Case 0      '正常終了
        Call asCreateHtml_Login()
    Case 9      'メンテナンス中
        Call asCreateHtml_Maintenance()
    Case Else   'エラー発生
        Call asCreateHtml_Error(xSystemStatus)
    End Select
    
    '・エラーメッセージのセッション情報初期化
    Session("ErrMsg") = ""
    
End Sub

Function afGetSystemStatus()
'************************************************************************
'*  関数名      : afGetSystemStatus
'*  機能概要    : ログイン画面用のシステム状態取得処理
'*  引数        : 無し
'*  戻り値      : システム状態
'*              :   0   : 正常終了
'*              :   9   : メンテナンス中
'*              :   300 : 使用不可端末
'*              :   999 : データベースエラー
'*  備考        : 
'*  更新履歴    : Rev 16.9.6   No.16_028 スマホ一発発注 処理の整理 by 吉村
'************************************************************************
    Dim xDBResult
    Dim xIdx
    
    afGetSystemStatus = 999
    
    '--------------------------------------------------------
    ' デバイス種別の取得＆Session("DeviceNumber")への設定
    '--------------------------------------------------------
    Call afSetSessionDeviceType()
    
    
    '--------------------------------------------------------
    ' OSバージョンのチェック
    ' （マスタテーブル[M_Aspit使用可能端末OS]でチェック）
    '--------------------------------------------------------
    Select Case afCheckLogonDevice(apstrDeviceMsg, False)
    Case SQL_SUCCESS
        '使用可
    Case SQL_SUCCESS
        '使用不可
        afGetSystemStatus = 300
        Call csWriteDebugLog("asMain(login.asp)", "使用不可端末")
        '対応OSデータを取得
        If Not afGetActiveDeviceData(afGetLogonDeviceType(), apActiveDeviceCnt, apActiveDeviceTbl, False) Then
            afGetSystemStatus = 999
        End If
        Exit Function
    Case SQL_NG
        'エラー
        Exit Function
    End Select
    
    
    '--------------------------------------------------------
    ' メンテナンスメッセージの取得
    '--------------------------------------------------------
    '・ログイン不可メッセージの取得（使用ﾌﾗｸﾞ＝９）
    Set xDBResult = afGetMaintenanceMessage(9)
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        'メンテナンス中
        Call csWriteDebugLog("asMain(login.asp)", "メンテナンス中")
        apstrMaintenanceMsg = ""
        For xIdx = 0 To xDBResult.RecordCnt - 1
            apstrMaintenanceMsg = apstrMaintenanceMsg & xDBResult.RecordTbl(0, xIdx)
            apstrMaintenanceMsg = apstrMaintenanceMsg & "<BR><BR>"
        Next
        afGetSystemStatus = 9
        Exit Function
    Case SQL_DATA_NONE
        '通常時
    Case Else
        'SQL_NG
        Exit Function
    End Select
    
    '・通常時用の表示メッセージの取得（使用ﾌﾗｸﾞ＝２）
    Set xDBResult = afGetMaintenanceMessage(2)
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        '表示メッセージ
        apstrMaintenanceMsg = "<BR>"
        For xIdx = 0 To xDBResult.RecordCnt - 1
            apstrMaintenanceMsg = apstrMaintenanceMsg & xDBResult.RecordTbl(0, xIdx)
            apstrMaintenanceMsg = apstrMaintenanceMsg & "<BR><BR>"
        Next
    Case SQL_DATA_NONE
        Call csWriteDebugLog("asMain(login.asp)", "メッセージなし")
    Case Else
        'SQL_NG
        Exit Function
    End Select
    
    afGetSystemStatus = 0 '正常終了
    
End Function





'******
'*----- logincheck.aspのロジック
'******


Function afLoginLogic()
'************************************************************************
'*  関数名      : Function afLoginLogic()
'*  機能概要    : ログイン処理
'*  引数        : 無し
'*  戻り値      : 結果コード
'*              :   0   : 正常終了
'*              :   9   : メンテナンス中
'*              :   10  : ログインＮＧ
'*              :   20  : 専用ＵＲＬへ
'*              :   30  : IPアドレスＮＧ
'*              :   40  : 証明証ＮＧ
'*              :   50  : 転送先情報なし(※"include/db.inc"の設定が不正)
'*              :   999 : データベースエラー
'*  備考        : 
'*  更新履歴    : Rev 16.9.6   No.16_028 スマホ一発発注 簡単ログオン対応と処理の整理 by 吉村
'*              : Rev 16.11.29 No.16_058 ログオン履歴情報の改修  by 力久
'*              : Rev 17.8.17  No.17_034 PHP共通処理 asWriteRefererInfo()の呼び出し追加 by 吉村
'************************************************************************
Dim objBookmarkEncoder
Dim xResultCode
Dim xRedirectURL
    
    If Trim(Session("Admin_ComCD")) <> "" Then
        '退避用管理者情報のセッション情報をクリア
        Call asClearSession_Admin()
    End If
    
    '--------------------------------------------------------
    ' ログインチェック処理
    '--------------------------------------------------------
    'DB接続
    Session("DB_CONNECTSTRING_MSSQL") = DB_CONNECTSTRING_MSSQL
    If cfConnectDatabase Then
        'ログインチェック処理呼び出し
        xResultCode = afValidateLogin()
        
        ' ログオンに失敗した場合、[L_ログオン失敗履歴]に登録  ※メンテナンスチェックは除外
        If xResultCode <> P_CON_RESULT_CODE_SUCCESS And xResultCode <> P_CON_RESULT_CODE_MENTENANCE Then
            Call asInsertL_LogonFailureRireki()
        End If

        'DB接続解除
        Call cfCloseDatabase
    Else
        'DB接続エラー
        Call csWriteErrorLog("afLoginLogic(login_main.asp)", "DB接続エラー:" & Err.Description)
        xResultCode = 999
    End If
    
    'ログオン成功分について、調査用ログ出力
    Call asWriteRefererInfo()
    
    '--------------------------------------------------------
    ' 画面遷移
    '--------------------------------------------------------
    Call csWriteDebugLog("afLoginLogic(login_main.asp)", "xResultCode=" & xResultCode)
    If xResultCode = 0 Then
        Call csWriteDebugLog("afLoginLogic(login_main.asp)", "Session.SessionID=" & Session.SessionID)
        Call csWriteDebugLog("afLoginLogic(login_main.asp)", "Session(""ComType"")=" & Session("ComType"))
        Call csWriteDebugLog("afLoginLogic(login_main.asp)", "Session(""ComCD"")=" & Session("ComCD"))
        Call csWriteDebugLog("afLoginLogic(login_main.asp)", "Session(""BrcCD"")=" & Session("BrcCD"))
        Call csWriteDebugLog("afLoginLogic(login_main.asp)", "Session(""LogonID"")=" & Session("LogonID"))
        xRedirectURL = ""
        apstrKuValue = Trim(Request("kuValue"))
        apstrPath = Trim(Request("strPath"))
        If apstrKuValue <> "" And apstrPath <> "" Then
            Set objBookmarkEncoder = New BookmarkEncoder
            If objBookmarkEncoder.Decode(apstrKuValue) Then
                If objBookmarkEncoder.KigyoCd = Session("ComCD") And objBookmarkEncoder.UserId = Session("LogonID") Then
                    '簡単ログオン
                    If InStr(apstrPath, "../") > 0 Then
                        'ディレクトリトラバーサルの疑いがあるため無効
                    Else
                        '簡単ログオン有効
                        Session("WK_ComType") = Session("ComType")
                        Session("WK_ComCD")   = Session("ComCD")
                        Session("WK_ComName") = Session("ComName")
                        Session("WK_BrcCD")   = Session("BrcCD")
                        Session("WK_BrcName") = Session("BrcName")
                        xRedirectURL = LOAD_MAPPATH & apstrPath
                    End If
                End If
            End If
            Set objBookmarkEncoder = Nothing
        End If
        If xRedirectURL = "" Then
            If CStr(Session("ReturnURL")) <> "" Then
                xRedirectURL = Session("ReturnURL")
            ElseIf Application("portal") <> "" Then
                xRedirectURL = Application("portal") 'default.aspを想定
            End If
        End If
        
        If xRedirectURL <> "" Then
            afLoginLogic = 0
            Call csWriteDebugLog("afLoginLogic(login_main.asp)", "xRedirectURL=" & xRedirectURL)
            Response.Redirect xRedirectURL
        Else
            afLoginLogic = 50
            Call csWriteDebugLog("afLoginLogic(login_main.asp)", "転送先情報なし")
        End If
    Else
        afLoginLogic = xResultCode
    End If
    
End Function 'afLoginLogicココマデ


Sub asWriteRefererInfo()
'************************************************************************
'*  関数名      : Sub asWriteRefererInfo()
'*  機能概要    : 調査用ログ出力
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.8.17  No.17_034 PHP共通処理 新規追加 by 吉村
'************************************************************************
    Const SKIP_IP_LIST = "[0.0.0.0][255.255.255.255]"
    Dim xReqMethod
    Dim xCurrentUrl
    Dim xRefererUrl
    Dim xGlobalIp
    Dim xUserID
    Dim xKigyoCD
    
On Error Resume Next    '調査用処理のためあらゆるエラーは無視
    
    xReqMethod  = Request.ServerVariables("REQUEST_METHOD")
    xCurrentUrl = Request.ServerVariables("URL")
    xRefererUrl = Request.ServerVariables("HTTP_REFERER")
    xGlobalIp   = Request.ServerVariables("REMOTE_ADDR")
    xUserID     = Request("UserID")
    xKigyoCD    = Request("KigyoCD")
    
    If InStr(xCurrentUrl, "login.asp") > 0 And InStr(xRefererUrl, "login.asp") > 0 Then
        '通常のログオンリクエストは出力対象外
        Exit Sub
    End If
    
    If InStr(xCurrentUrl, "login.asp") > 0 Or InStr(xCurrentUrl, "logincheck.asp") > 0 Then
        If xKigyoCD = "99999999" Then
            '管理者による直接ログオンは出力対象外
            Exit Sub
        End If
        If InStr(SKIP_IP_LIST, "[" & xGlobalIp & "]") > 0 Then
            'SKIP_IP_LISTに含まれるIPアドレスは出力対象外
            Exit Sub
        End If
    End If

    Dim xstrFolderPath
    Dim xstrFileName
    Dim xstrText
    xstrFolderPath = Server.MapPath("/errlog/")
    xstrFileName = "logincheck.log"
    xstrText = ""
    xstrText = xstrText & Now()
    xstrText = xstrText & "【KigyoCD】" & xKigyoCD
    xstrText = xstrText & "【UserID】" & xUserID
    xstrText = xstrText & "【GlobalIp】" & xGlobalIp
    xstrText = xstrText & "【RequestMethod】" & xReqMethod
    xstrText = xstrText & "【URL】" & Mid(xCurrentUrl, InStrRev(xCurrentUrl, "/"))
    xstrText = xstrText & "【HTTP_REFERER】" & xRefererUrl
    'ファイル出力
    Call csWriteTextToFile(xstrFolderPath, xstrFileName, xstrText, LOGTYPE_ERRORLOG)

End Sub 'asWriteRefererInfoココマデ


Sub asRedirectAspitHome()
'************************************************************************
'*  関数名      : Sub asRedirectAspitHome()
'*  機能概要    : Aspitホームへ移動
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.9.6   No.16_028 スマホ一発発注 処理の整理 by 吉村
'************************************************************************
    'ログイン関連のセッション情報をクリア
    Call asClearSession_Login()
    
    '画面遷移
    Response.Redirect Application("TopPage")
End Sub 'asRedirectAspitHomeココマデ


Sub asLogoffLogic()
'************************************************************************
'*  関数名      : Sub asLogoffLogic()
'*  機能概要    : ログオフ処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.9.6   No.16_028 スマホ一発発注 処理の整理 by 吉村
'************************************************************************
    'ログイン関連のセッション情報をクリア
    Call asClearSession_Login()
    
    '退避用管理者情報のセッション情報をクリア
    Call asClearSession_Admin()
    
    If Trim(Request("ReturnUrl")) = "" Then
        Response.Redirect "login.asp"
    Else
        Response.Redirect Trim(Request("ReturnUrl"))
    End If
End Sub 'asLogoffLogicココマデ



Sub asClearSession_Login()
'************************************************************************
'*  関数名      : Sub asClearSession_Login()
'*  機能概要    : ログイン関連のセッション情報をクリアする
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.9.6   No.16_028 スマホ一発発注 処理の整理 by 吉村
'************************************************************************
    Session("ComCD") = ""
    Session("LogonID") = ""
    Session("ErrMsg") = ""
    Session("SSOLogonID") = ""
    Session("wk_ComType") = ""
    Session("wk_ComCD") = ""
    Session("wk_BrcCD") = ""
End Sub 'asClearSession_Loginココマデ

Sub asClearSession_Admin()
'************************************************************************
'*  関数名      : Sub asClearSession_Admin()
'*  機能概要    : 退避用管理者情報のセッション情報をクリアする
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.9.6   No.16_028 スマホ一発発注 処理の整理 by 吉村
'************************************************************************
    Session("Admin_ComCD")=""
    Session("Admin_LogonID") =""
    Session("Admin_BrcCD") =""
    Session("Admin_ComName") =""
    Session("Admin_BrcName") =""
    Session("Admin_ComType") =""
    Session("Admin_DB_TYPE") =""
    Session("Admin_MenuType") =""
    Session("Admin_UserName") =""
End Sub 'asClearSession_Adminココマデ



Function afValidateLogin()
'************************************************************************
'*  関数名      : Function afValidateLogin()
'*  機能概要    : ログインチェック処理
'*  引数        : 無し
'*  戻り値      : 結果コード
'*              :   0   : 正常終了
'*              :   9   : メンテナンス中
'*              :   10  : ログインＮＧ
'*              :   20  : 専用ＵＲＬへ
'*              :   30  : IPアドレスＮＧ
'*              :   40  : 証明証ＮＧ
'*              :   999 : データベースエラー
'*  備考        : 
'*  更新履歴    : Rev 16.9.6   No.16_028 スマホ一発発注 処理の整理 by 吉村
'*              : Rev 16.11.29 No.16_058 ログオン履歴情報の改修  by 力久
'************************************************************************
    Dim xUserInfoDBResult
    Dim xDBResult
    Dim xstrIPAddress
    
    afValidateLogin = 999
    apUserMasterTenpoCode = -1

    '--------------------------------------------------------
    ' メンテナンスチェック
    '--------------------------------------------------------
    Set xDBResult = afGetMaintenanceMessage(1)
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        'メンテナンス中
        afValidateLogin = 9
        Exit Function
    Case SQL_DATA_NONE
        '通常時
    Case Else
        'SQL_NG
        Exit Function
    End Select
    
    
    '--------------------------------------------------------
    ' ユーザ情報取得
    '--------------------------------------------------------
    Set xUserInfoDBResult = afGetUserInfo()
    Select Case xUserInfoDBResult.Code
    Case SQL_SUCCESS
        '有効なユーザ
        apUserMasterTenpoCode = xUserInfoDBResult.RecordTbl(1, 0)
    Case SQL_DATA_NONE
        'ログインＮＧ
        afValidateLogin = 10
        Exit Function
    Case Else
        'SQL_NG
        Exit Function
    End Select
    
    
    '--------------------------------------------------------
    ' 専用URLログインチェック
    '--------------------------------------------------------
    If CHK_URL <> Trim(xUserInfoDBResult.RecordTbl(8, 0)) Then
        '専用ＵＲＬへ
        afValidateLogin = 20
        Exit Function
    End If
    
    
    '--------------------------------------------------------
    ' パスワードチェック
    '--------------------------------------------------------
    If Trim(Request("Password")) <> Trim(xUserInfoDBResult.RecordTbl(4, 0)) Then
        'ログインＮＧ
        afValidateLogin = 10
        Exit Function
    End If
    
    
    '--------------------------------------------------------
    ' IPアドレスチェック
    '--------------------------------------------------------
    xstrIPAddress = Trim(xUserInfoDBResult.RecordTbl(5, 0))
    If xstrIPAddress <> "" Then
        'IPアドレスが設定されている場合のみチェックする
        If (xstrIPAddress <> Request.ServerVariables("HTTP_X_FORWARDED_FOR")) And (xstrIPAddress <> Request.ServerVariables("REMOTE_ADDR")) Then
            'IPアドレスＮＧ
            afValidateLogin = 30
            Exit Function
        End If
    End If
    
    
    '--------------------------------------------------------
    ' セッション変数セット
    '--------------------------------------------------------
    Session("ComCD")        = CLng(Request("KigyoCD"))
    Session("LogonID")      = Request("UserID")
    Session("ComName")      = Trim(xUserInfoDBResult.RecordTbl(0, 0))
    Session("BrcCD")        = Trim(xUserInfoDBResult.RecordTbl(1, 0))
    Session("BrcName")      = Trim(xUserInfoDBResult.RecordTbl(2, 0))
    Session("ComType")      = CInt(Trim(xUserInfoDBResult.RecordTbl(3, 0)))
    Session("DB_TYPE")      = "SQLserver"
    Session("MenuType")     = "0"
    Session("UserName")     = Trim(xUserInfoDBResult.RecordTbl(6, 0))
    Session("OutPdfKbn")    = Trim(xUserInfoDBResult.RecordTbl(7, 0))
    Session("SSOLogonID")   = ""
    
    
    '--------------------------------------------------------
    ' デバイス種別の取得＆Session("DeviceNumber")への設定
    '--------------------------------------------------------
    Call afSetSessionDeviceType()
    
    
    '--------------------------------------------------------
    ' 証明証のチェック
    '--------------------------------------------------------
    If CHK_URL <> "" Then
        'Call csOutputLogTxt(0, "ClientCertificate" & Request.ClientCertificate("SUBJECTCN"), "Error","ClientCertificate")
        'For Each strClientCertificate in Request.ClientCertificate
        '   Call csOutputLogTxt(0, strClientCertificate & "：" & Request.ClientCertificate(strClientCertificate), "Error","ClientCertificate")
        'Next
        If InStr(Request.ClientCertificate("SUBJECTCN"), "ASPIT") = 0 Then
            Call csOutputLogTxt(0, "SUBJECTCN：" & Request.ClientCertificate("SUBJECTCN"), "Error","SUBJECTCN_ERR")
            '証明証ＮＧ
            afValidateLogin = 40
            Exit Function
        Else
            'Call csOutputLogTxt(InStr(Request.ClientCertificate("SUBJECTCN"),"ASPIT"), "SUBJECTCN：" & Request.ClientCertificate("SUBJECTCN"), "Error","SUBJECTCN")
        End If
    End If
    
    
    '--------------------------------------------------------
    ' 操作監視履歴登録
    '--------------------------------------------------------
    If Not afInsertWZ_SousaKanshiRireki() Then
        'SQL_NG
        Exit Function
    End If
    
    afValidateLogin = 0 '正常終了
    
End Function 'afValidateLoginココマデ


Function afGetMaintenanceMessage(ByVal vlngUseFlag)
'************************************************************************
'*  関数名      : Function afGetMaintenanceMessage
'*  機能概要    : [M_ﾒﾝﾃﾅﾝｽﾒｯｾｰｼﾞ].[ﾒｯｾｰｼﾞ]を取得
'*  引数        : ByVal vlngUseFlag : 使用ﾌﾗｸﾞ(IN)
'*  戻り値      : DBResultオブジェクト
'*  備考        :
'*  更新履歴    : Rev 16.9.6   No.16_028 スマホ一発発注 処理の整理 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [ﾒｯｾｰｼﾞ]"
    xSql = xSql & " FROM [M_ﾒﾝﾃﾅﾝｽﾒｯｾｰｼﾞ] WITH(NOLOCK)"
    xSql = xSql & " WHERE [使用ﾌﾗｸﾞ] = ?"
    xSql = xSql & " ORDER BY [行番号]"
    Call xParameterList.AddNumeric(vlngUseFlag, 1, 0)   '使用ﾌﾗｸﾞ:Numeric(1, 0)
    
    Set afGetMaintenanceMessage = cfSelectArrayData(xSql, xParameterList, "afGetMaintenanceMessage(login_main.asp)")
    Set xParameterList = Nothing
    
End Function


Function afGetUserInfo()
'************************************************************************
'*  関数名      : Function afGetUserInfo
'*  機能概要    : ユーザ情報取得
'*  引数        : 無し
'*  戻り値      : DBResultオブジェクト
'*  備考        :
'*  更新履歴    : Rev 16.9.6   No.16_028 スマホ一発発注 処理の整理 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " ISNULL(企業名称, ' ') AS 企業名称"
    xSql = xSql & ",店舗CD"
    xSql = xSql & ",ISNULL(店舗名称, ' ') AS 店舗名称"
    xSql = xSql & ",利用者区分"
    xSql = xSql & ",ISNULL(ﾊﾟｽﾜｰﾄﾞ, ' ') AS ﾊﾟｽﾜｰﾄﾞ"
    xSql = xSql & ",ISNULL(IPｱﾄﾞﾚｽ, ' ') AS IPｱﾄﾞﾚｽ"
    xSql = xSql & ",ISNULL(ﾕｰｻﾞ名, ' ') AS ﾕｰｻﾞ名"
    xSql = xSql & ",ISNULL(M_帳票出力特殊企業.企業CD,0) AS 帳票出力特殊企業CD"
    xSql = xSql & ",ISNULL(urlcheck, '') AS urlcheck"
    xSql = xSql & " FROM M_ユーザ"
    xSql = xSql & " LEFT JOIN M_帳票出力特殊企業"
    xSql = xSql & " ON M_帳票出力特殊企業.企業区分 = M_ユーザ.利用者区分"
    xSql = xSql & " AND M_帳票出力特殊企業.企業CD = M_ユーザ.企業CD"
    xSql = xSql & " WHERE M_ユーザ.ﾕｰｻﾞID = ?"
    xSql = xSql & " AND M_ユーザ.企業CD = ?"
    Call xParameterList.AddVarchar(Request("UserID"), 8)        'ﾕｰｻﾞID:Varchar(8)
    Call xParameterList.AddNumeric(Request("KigyoCD"), 18, 0)   '企業CD:Numeric(18, 0)
    
    Set afGetUserInfo = cfSelectArrayData(xSql, xParameterList, "afGetUserInfo(login_main.asp)")
    Set xParameterList = Nothing
    
End Function


Function afInsertWZ_SousaKanshiRireki()
'************************************************************************
'*  関数名      : Function afInsertWZ_SousaKanshiRireki
'*  機能概要    : [WZ_操作監視履歴]登録処理
'*  引数        : 無し
'*  戻り値      : DBResultオブジェクト
'*  備考        :
'*  更新履歴    : Rev 16.9.6   No.16_028 スマホ一発発注 処理の整理 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim objWshNetwork
    
    afInsertWZ_SousaKanshiRireki = False
    
    Set xParameterList = New ParameterList
    'SQL文(事前削除)
    xSql = ""
    xSql = xSql & "DELETE FROM [WZ_操作監視履歴]"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = REPLACE(CONVERT(varchar,GETDATE(),120),'-','/')"
    Call xParameterList.AddVarchar(SESSION.SessionID, 20)   'SESSIONID:Varchar(20)
    
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWZ_SousaKanshiRireki(login_main.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()
    
    'SQL文(INSERT)
    xSql = ""
    xSql = xSql & "INSERT INTO [WZ_操作監視履歴] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[検索完了]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[ProgramID]"
    xSql = xSql & ",[ﾕｰｻﾞID]"
    xSql = xSql & ",[GrobalIP]"
    xSql = xSql & ") VALUES "
    xSql = xSql & "(?"
    xSql = xSql & ",REPLACE(CONVERT(varchar,GETDATE(),120),'-','/')"
    xSql = xSql & ",REPLACE(CONVERT(varchar,GETDATE(),120),'-','/')"
    xSql = xSql & ",?"
    xSql = xSql & ",?"
    xSql = xSql & ",?"
    xSql = xSql & ",?"
    xSql = xSql & ",?"
    xSql = xSql & ")"
    Set objWshNetwork = CreateObject("WScript.Network")
    Call xParameterList.AddVarchar(SESSION.SessionID, 20)           'SESSIONID:Varchar(20)
    Call xParameterList.AddNumeric(Session("ComCD"), 8, 0)          '企業CD:numeric(8,0)
    If CStr(Session("ComType")) = "1" Then
        '管理者の場合、店舗CDは0とする
        Call xParameterList.AddNumeric(0, 4, 0)                     '店舗CD:numeric(4,0)
    Else
        Call xParameterList.AddNumeric(Session("BrcCD"), 4, 0)      '店舗CD:numeric(4,0)
    End If
    Call xParameterList.AddVarchar(objWshNetwork.ComputerName, 15)  'ProgramID:varchar(15)
    Call xParameterList.AddVarchar(Session("LogonID"), 20)          'ﾕｰｻﾞID:varchar(50)
    Call xParameterList.AddVarchar(Request.ServerVariables("REMOTE_ADDR"), 20)  'GrobalIP:varchar(20)
    Set objWshNetwork = Nothing
    
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWZ_SousaKanshiRireki(login_main.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afInsertWZ_SousaKanshiRireki = True
    
End Function


Sub asInsertL_LogonFailureRireki()
'************************************************************************
'*  関数名      : Sub asInsertL_LogonFailureRireki
'*  機能概要    : [L_ログオン失敗履歴]登録処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : Rev 16.11.29 No.16_058 ログオン履歴情報の改修  by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim objWshNetwork
    
    Set xParameterList = New ParameterList    
    'SQL文(INSERT)
    xSql = ""
    xSql = xSql & "INSERT INTO [L_ログオン失敗履歴] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[ProgramID]"
    xSql = xSql & ",[ﾕｰｻﾞID]"
    xSql = xSql & ",[GrobalIP]"
    xSql = xSql & ") VALUES "
    xSql = xSql & "(?"
    xSql = xSql & ",REPLACE(CONVERT(varchar,GETDATE(),120),'-','/')"
    xSql = xSql & ",?"
    xSql = xSql & ",?"
    xSql = xSql & ",?"
    xSql = xSql & ",?"
    xSql = xSql & ",?"
    xSql = xSql & ")"
    Set objWshNetwork = CreateObject("WScript.Network")
    Call xParameterList.AddVarchar(SESSION.SessionID, 20)           'SESSIONID:Varchar(20)
    Call xParameterList.AddNumeric(CLng(Request("KigyoCD")), 8, 0)  '企業CD:numeric(8,0)
    Call xParameterList.AddNumeric(apUserMasterTenpoCode, 4, 0)     '店舗CD:numeric(4,0)
    Call xParameterList.AddVarchar(objWshNetwork.ComputerName, 15)  'ProgramID:varchar(15)
    Call xParameterList.AddVarchar(Request("UserID"), 50)           'ﾕｰｻﾞID:varchar(50)
    Call xParameterList.AddVarchar(Request.ServerVariables("REMOTE_ADDR"), 20)  'GrobalIP:varchar(20)
    Set objWshNetwork = Nothing
    
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "asInsertL_LogonFailureRireki(login_main.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Sub
    End Select
    Set xParameterList = Nothing
    
End Sub



'******
'*----- HTML出力関連
'******


Sub asCreateHtml_Login()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Login()
'*  機能概要    : 正常終了時用の結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.9.6   No.16_028 スマホ一発発注 処理の整理 by 吉村
'*              : Rev 17.11.15 No.17_034 PHPログオン対応 by 松尾
'*              : Rev 17.11.27 No.17_034 PHPログオン対応 「LOAD_MAPPATH_2」を使用するように修正 by 吉村
'************************************************************************
Dim xstrBrowserName     'ブラウザ名
Dim xstrBrowserVersion  'ブラウザバージョン
Dim xstrIEbit           'IEのBit
Dim xstrBrowserInfo     'ブラウザ情報
Dim xIsOperationGuaranteedBrowser   '動作保証ブラウザかどうか
Dim xImageSuffix
    
    'ブラウザ名称取得
    xstrBrowserName = cfGetBrowserName()
    
    'ブラウザバージョン取得
    xstrBrowserVersion = cfGetBrowserVersion(xstrBrowserName)
    
    'Internet ExplorerのBit数を取得する
    If xstrBrowserName = "Internet Explorer" Then
        xstrIEbit = cfGetInternetExplorerBit() & "bit版"
    End If
    xstrBrowserInfo = xstrBrowserName & " " & xstrBrowserVersion & " " & xstrIEbit
    
    If cfEqDeviceType(G_CON_DEVICE_PC) Then
        xIsOperationGuaranteedBrowser = cfIsOperationGuaranteedBrowser()
    Else
        xIsOperationGuaranteedBrowser = True
    End If
    
    If cfEqDeviceType(G_CON_DEVICE_TABLET) Or cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
        'ﾀﾌﾞﾚｯﾄ・ｽﾏｰﾄﾌｫﾝ端末
        xImageSuffix = "_tablet"
    Else
        'それ以外
        xImageSuffix = ""
    End If
%>
<html>
<% Call asCreateHtml_HeadBlock() %>
<body <% = cfIIf(cfEqDeviceType(G_CON_DEVICE_SMARTPHONE), "onOrientationChange=""asDelayScroll();""", "") %>>
<center>
    <form method="post" action="<%= LOAD_MAPPATH_2 %>/api/auth/logon" name="frmLogin" onsubmit="return fnSubmit();">
        <table class="maintable">
        <%'****** ロゴ画像 ******%>
        <tr>
            <td align="center">
                <img src="img/logon-title.gif" class="logo" width="387" height="197">
            </td>
        </tr>
        <%'****** メッセージ ******%>
        <tr>
            <td align="center">
                <font class="maintenance"><b><%= apstrMaintenanceMsg %></b></font>
                <%If CStr(Session("ErrMsg")) <> "" Then %>
                <font class="error"><b><%= Session("ErrMsg") %></b></font>
                <%Else %>
                <font>企業コード・会員様コード・パスワードを入力してログオンしてください。</font>
                <%End If %>
            </td>
        </tr>
        <%'****** 余白 ******%>
        <tr height="10px">
            <td>
            </td>
        </tr>
        <%'****** ユーザ情報入力 ******%>
        <tr>
            <td>
                <table width="100%" height="100%">
                <tr>
                    <td width="50%" align="right">
                        <img src="img/kigyo<%= xImageSuffix%>.gif" class="title">
                    </td>
                    <td width="50%" align="left">
                        <%'数字入力にするためにtype="tel"にしていると考えられる。おそらくtype="number"だと挙動の都合が悪かった'%>
                        <input type="tel" name="KigyoCD" maxlength="8" pattern="[0-9]*" onKeyUp="asOnEnter(this);" value="<% = apstrKigyoCd %>">
                    </td>
                </tr>
                <tr>
                    <td width="50%" align="right">
                        <img src="img/Member<%= xImageSuffix%>.gif" class="title">
                    </td>
                    <td width="50%" align="left">
                        <input type="<% = cfIIf(cfEqDeviceType(G_CON_DEVICE_PC), "tel", "text") %>" name="UserID" maxlength="8" onKeyUp="asOnEnter(this);" value="<% = apstrUserId %>">
                    </td>
                </tr>
                <tr>
                    <td width="50%" align="right">
                        <img src="img/password<%= xImageSuffix%>.gif" class="title">
                    </td>
                    <td width="50%" align="left">
                        <input type="password" name="Password" maxlength="8" onKeyUp="asOnEnter(this);">
                    </td>
                </tr>
                </table>
            </td>
        </tr>
        <%'****** ボタン ******%>
        <tr height="10px">
            <td align="center">
                <table width="250px">
                <tr>
                    <td width="50%" align="center" valign="top">
                        <span style="cursor:hand">
                        <br>
                        <img id="img01" class="button" src="img/logon-a.gif" alt="クリックするとログオンします。"
                         onclick="if(fnSubmit()){window.document.frmLogin.submit();}"
                         onmouseover="img01.src='img/logon-b.gif';"
                         onmouseout="img01.src='img/logon-a.gif';"
                         width="61" height="60">
                        </span>
                    </td>
                    <td width="50%" align="center" valign="top">
                        <span style="cursor:hand">
                        <br>
                        <img id="img02" class="button" src="img/back-a.gif" alt="クリックするとASPITホームページに移動します。"
                         onclick="fnBack();"
                         onmouseover="img02.src='img/back-b.gif';"
                         onmouseout="img02.src='img/back-a.gif';"
                         width="61" height="60">
                        </span>
                    </td>
                </tr>
                </table>
            </td>
        </tr>
        </table>
        
        
        <%'****** 利用ブラウザの情報表示 ******%>
        <div style="position: relative;width:312;height:93;">
            <%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
            <img alt="ご利用のブラウザ及びVersion" src="img/UseBrowserPC.jpg?20130723" WIDTH="312" HEIGHT="93">
            <div style="position:absolute; top:58; left:131;width:312">
                <a href="pdf/ASPITご利用環境について.pdf" target="_blank">
                    <img alt="ASPITご利用環境について" src="img/pdfDownload.gif" border="0" style="cursor: pointer" WIDTH="33" HEIGHT="33">
                </a>
            </div>
            <%Else%>
            <img alt="ご利用のブラウザ及びVersion" src="img/UseBrowserTabletSmartPhone.jpg" WIDTH="312" HEIGHT="93">
            <%End If%>
            <div style="position:absolute; top:38; left:0;width:312">
                <% = xstrBrowserInfo %>
            </div>
        </div>
        
        <input type="hidden" name="job"     value="1">
        <input type="hidden" name="kuValue" value="<% = apstrKuValue %>">
        <input type="hidden" name="strPath" value="<% = apstrPath %>">
    </form>
    <form method="post" action="<%= LOAD_MAPPATH_2 %>/logon/back-to-aspit-home" name="backForm"></form>
</center>
</body>
<script type="text/javascript">
<!--
<%'旧利用のクッキー削除用'%>
document.cookie="SimpleLoginFlg=;expires=Fri, 31 Dec 1999 23:59:59 UTC";

<% If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then 'ｽﾏｰﾄﾌｫﾝ端末の場合%>
asDelayScroll();
<% Else %>
<%  If apstrKigyoCd <> "" And apstrUserId <> "" Then %>
frmLogin.Password.focus();
<%  Else %>
frmLogin.KigyoCD.focus();
<%  End If %>
<% End If %>

if(navigator.cookieEnabled == false) {
    location.replace ("login.asp?cookieEnabled=false");<%'クッキー無効の場合、エラー画面に転送'%>
}

var waitFlag = false;

<%
'************************************************************************
'*  JS関数名    : fnSubmit
'*  機能概要    : 入力値を検証する
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 
'*  更新履歴    : Rev ??.??.?? 新規作成 by ？？
'*              : Rev 16.9.6   No.16_028 スマホ一発発注 処理の整理 by 吉村
'*              : Rev 18.2.28  No.17_034 PHP共通処理 連打対応 by 吉村
'************************************************************************
%>
function fnSubmit() {
    if (waitFlag) {
        return false;
    }
    waitFlag = true;
    <%'空白などを取り除く'%>
    window.document.frmLogin.KigyoCD.value = window.document.frmLogin.KigyoCD.value.replace(/[\s　]+/g, "").replace(/^0+/g, "");
    window.document.frmLogin.UserID.value = window.document.frmLogin.UserID.value.replace(/[\s　]+/g, "");
    
    <%'企業コード：必須チェック・数値チェック'%>
    if (window.document.frmLogin.KigyoCD.value == "") {
        alert("企業コードを入力してください。");
        window.document.frmLogin.KigyoCD.focus();
        waitFlag = false;
        return false;
    }
    if (/\D/.test(window.document.frmLogin.KigyoCD.value)) {
        alert("正しい数値を入力してください");
        window.document.frmLogin.KigyoCD.focus();
        waitFlag = false;
        return false;
    }
    
    <%'会員様コード：必須チェック'%>
    if (window.document.frmLogin.UserID.value == "") {
        alert("会員様コードを入力してください。");
        window.document.frmLogin.UserID.focus();
        waitFlag = false;
        return false;
    }
    
    <%'パスワード：必須チェック'%>
    if (window.document.frmLogin.Password.value == "") {
        alert("パスワードを入力してください。");
        window.document.frmLogin.Password.focus();
        waitFlag = false;
        return false;
    }
    
    <%'非推奨ブラウザ使用時に警告表示'%>
    <% If Not xIsOperationGuaranteedBrowser Then %>
    if (!confirm("お使いのブラウザ及びバージョンは動作保証のブラウザではありません。\n誤ったデータが作成され、正しく反映されない恐れがありますがよろしいですか？")) {
        waitFlag = false;
        return false;
    }
    <% End If %>
    window.setTimeout(function() {
        waitFlag = false;
    }, 5000);
    window.document.frmLogin.job.value = "1";
    return true;
}
<%
'************************************************************************
'*  JS関数名    : fnBack
'*  機能概要    : 『戻る』押下時処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev ??.??.?? 新規作成 by ？？
'*              : Rev 17.11.27 No.17_034 PHPログオン対応 「backForm」を使用するように修正 by 吉村
'************************************************************************
%>
function fnBack() {
    window.document.backForm.submit();
}
<%
'************************************************************************
'*  JS関数名    : asDelayScroll
'*  機能概要    : 10ミリ秒後に画面位置再設定
'*  引数        : 無し
'*  備考        : スマートフォン専用
'*  更新履歴    : Rev 16.9.6   No.16_028 スマホ一発発注 処理の整理 by 吉村
'************************************************************************
If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
%>
function asDelayScroll() {
    setTimeout(function(){scrollTo(0,1);}, 10);
}
<%
End If

'************************************************************************
'*  JS関数名    : asOnEnter
'*  機能概要    : Enterキー押下時用の処理
'*  引数        : vObj : 企業コード or 会員様コード or パスワード
'*  備考        : 
'*  更新履歴    : Rev 16.9.6   No.16_028 スマホ一発発注 処理の整理 by 吉村
'************************************************************************
%>
function asOnEnter(vObj) {
    if (window.event.keyCode == 13) {
        if (vObj == window.document.frmLogin.KigyoCD) {
            window.document.frmLogin.UserID.focus();
        } else if (vObj == window.document.frmLogin.UserID) {
            window.document.frmLogin.Password.focus();
        } else if (vObj == window.document.frmLogin.Password) {
            if (window.document.frmLogin.KigyoCD.value != "" && window.document.frmLogin.UserID.value != "" && window.document.frmLogin.Password.value != "") {
                if (fnSubmit()) {
                    window.document.frmLogin.submit();
                }
            } else {
                window.document.frmLogin.KigyoCD.focus();
            }
        }
    }
}

-->
</script>
</html>
<%
End Sub 'asCreateHtml_Loginココマデ


Sub asCreateHtml_Maintenance()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Maintenance()
'*  機能概要    : メンテナンス中用の結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 旧：asMainteHTML
'*  更新履歴    : Rev 9.4.2    新規作成 by 鈴木
'*              : Rev 16.9.6   No.16_028 スマホ一発発注 処理の整理 by 吉村
'************************************************************************
%>
<html>
<% Call asCreateHtml_HeadBlock() %>
<body>
<center>
    <form method="post" action="login.asp" name="frmLogin">
        <table class="maintable">
        <%'****** ロゴ画像 ******%>
        <tr>
            <td align="center">
                <img src="img/logon-title.gif" class="logo" width="387" height="197">
            </td>
        </tr>
        <%'****** メッセージ ******%>
        <tr>
            <td align="center">
                <font color="#FF0000" style="font-size:9pt"><b><% = apstrMaintenanceMsg %></b></font>
            </td>
        </tr>
        <%'****** 余白 ******%>
        <tr height="10px">
            <td>
            </td>
        </tr>
        <%'****** ユーザ情報入力無し ******%>
        <%'****** ボタン ******%>
        <tr height="10px">
            <td align="center">
                <table width="250px">
                <tr>
                    <td align="center" valign="top">
                        <span style="cursor:hand">
                        <br>
                        <img id="img02" class="button" src="img/back-a.gif" alt="クリックするとASPITホームページに移動します。"
                         onclick="fnBack();"
                         onmouseover="img02.src='img/back-b.gif';"
                         onmouseout="img02.src='img/back-a.gif';"
                         width="61" height="60">
                        </span>
                    </td>
                </tr>
                </table>
            </td>
        </tr>
        </table>
        
        
        <%'****** 利用ブラウザの情報表示無し ******%>
        
        <input type="hidden" name="job" value="2">
    </form>
</center>
</body>
<script type="text/javascript">
<!--
if(navigator.cookieEnabled == false) {
    location.replace ("login.asp?cookieEnabled=false");<%'クッキー無効の場合、エラー画面に転送'%>
}
<%
'************************************************************************
'*  JS関数名    : fnBack
'*  機能概要    : 『戻る』押下時処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev ??.??.?? 新規作成 by ？？
'************************************************************************
%>
function fnBack() {
    window.document.frmLogin.job.value = "2";
    window.document.frmLogin.submit();
}
-->
</script>
</html>
<%
End Sub 'asCreateHtml_Maintenanceココマデ


Sub asCreateHtml_Error(ByVal vErrorCode)
'************************************************************************
'*  関数名      : Sub asCreateHtml_Error()
'*  機能概要    : エラー時用の結果HTMLを出力する
'*  引数        : ByVal vErrorCode        : エラーコード
'*              :   200 : クッキー無効エラー
'*              :   300 : 使用不可端末
'*              :   999 : データベースエラー
'*  備考        : 旧：asErrorHTML
'*  更新履歴    : Rev 9.4.2    新規作成 by 鈴木
'*              : Rev 16.9.6   No.16_028 スマホ一発発注 処理の整理 by 吉村
'************************************************************************
Dim xDeviceTypeWithoutOS
Dim xErrorMessage
Dim xIdx
    If Session("DeviceNumber") = "" Then
        xDeviceTypeWithoutOS = afGetDeviceTypeWithoutOSForError()
    Else
        xDeviceTypeWithoutOS = cfGetDeviceTypeWithoutOS()
    End If
    
    Select Case CStr(vErrorCode)
    Case "100" '廃止
        xErrorMessage = "当ページは、5.0より前のMicrosoft Internet Explorerには対応していません。<BR><BR>Microsoft Internet Explorer5.0以上でご覧下さい。"
    Case "101" '廃止
        xErrorMessage = "当ページは、NetScapeには対応していません。<BR><BR>Microsoft Internet Explorer5.0以上でご覧下さい。"
    Case "200"
        xErrorMessage = "当ページは、Cookieを有効に設定しないと正常に動作しません。<BR><BR>Cookieを有効に設定して、ログインし直して下さい。"
    Case "300"
        xErrorMessage = apstrDeviceMsg
    Case "999"
        xErrorMessage = "データベースエラー(管理者に問い合わせてください)"
    End Select
    
%>
<html>
<% Call asCreateHtml_HeadBlock() %>
<body>
<%If xDeviceTypeWithoutOS = G_CON_DEVICE_PC Then%>
<br><br><br>
<%End If%>
<br>

<center>
    <h4><% = xErrorMessage %></h4>
    <br>
    <% If apActiveDeviceCnt > 0 Then %>
    <table align="center">
    <%  For xIdx = 0 To UBound(apActiveDeviceTbl, 2) %>
    <tr>
        <td align="left"><% = apActiveDeviceTbl(0,xIdx) %></td>
    </tr>
    <%  Next%>
    </table>
    <% End If %>
    <br>
    <a href="<% = Application("TopPage") %>">Aspitホームへ移動する</a>
</center>
</body>
</html>
<%
End Sub 'asCreateHtml_Errorココマデ



Sub asCreateHtml_HeadBlock()
'************************************************************************
'*  関数名      : Sub asCreateHtml_HeadBlock()
'*  機能概要    : <head>部のHTMLを出力する
'*  引数        : 無し
'*  備考        : 旧：asCreateHtmlHeader
'*  更新履歴    : Rev 15.6.22 新規作成 by 樋野
'*              : Rev 16.9.6   No.16_028 スマホ一発発注 処理の整理 by 吉村
'*              : Rev 18.6.5   ログオン画面タイトル変更（help-2235） by 末永
'************************************************************************
    Dim xDeviceTypeWithoutOS
    If Session("DeviceNumber") = "" Then
        xDeviceTypeWithoutOS = afGetDeviceTypeWithoutOSForError()
    Else
        xDeviceTypeWithoutOS = cfGetDeviceTypeWithoutOS()
    End If
    
%>
<head>
<meta http-equiv="Content-Type" content="text/html; charset=x-sjis">
<%
    Select Case xDeviceTypeWithoutOS
    Case G_CON_DEVICE_TABLET
        'タブレットの場合
%>
<link rel="StyleSheet" type="text/css" href="ss_login_iPad.css">
<meta name="viewport" content="width=device-width, maximum-scale=1">
<%
    Case G_CON_DEVICE_SMARTPHONE
        'スマートフォンの場合
%>
<link rel="StyleSheet" type="text/css" href="ss_login_iPhone.css">
<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no">
<%
    Case G_CON_DEVICE_PC
        'ＰＣの場合
%>
<link rel="StyleSheet" type="text/css" href="ss_login.css">
<%
    End Select
%>
<link rel="apple-touch-icon" href="img/apple-touch-icon.png" type="image/png" />
<link rel="shortcut icon" href="img/Aspit.ico" type="image/vnd.microsoft.icon" />
<link rel="icon" href="img/Aspit.ico" type="image/x-icon" />
<title>ASPIT ログオン画面</title>
</head>
<%
End Sub 'asCreateHtml_HeadBlockココマデ




Sub asCreateHtml_LogonRedirect()
'************************************************************************
'*  関数名      : Sub asCreateHtml_LogonRedirect()
'*  機能概要    : ログオン要求をPHPへリダイレクト
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.11.27 No.17_034 PHPログオン対応 新規作成 by 吉村
'************************************************************************
    '処理の一切をPHPに任せるため、単に転送する。
%>
<html>
<head>
    <meta charset="Shift_JIS"/>
    <META Http-equiv="Content-Type" Content="text/html;charset=Shift_JIS">
    <meta http-equiv="Pragma" content="no-cache"/>
    <meta http-equiv="Cache-Control" content="no-cache"/>
    <meta http-equiv="Expires" content="0"/>
    <title>転送します</title>
</head>
<body>
    <form action="<%= LOAD_MAPPATH_2 %>/api/auth/logon" method="post" name="frmLogon" target="_self">
        <input type="hidden" name="KigyoCD"  value="<% = Trim(CStr(Request("KigyoCD"))) %>">
        <input type="hidden" name="UserID"   value="<% = Trim(CStr(Request("UserID"))) %>">
        <input type="hidden" name="Password" value="<% = Trim(CStr(Request("Password"))) %>">
        <input type="hidden" name="kuValue"  value="<% = Trim(CStr(Request("kuValue"))) %>">
        <input type="hidden" name="strPath"  value="<% = Trim(CStr(Request("strPath"))) %>">
    </form>
    <script Language="JavaScript">
        frmLogon.submit();
    </script>
</body>
</html>
<%
End Sub 'asCreateHtml_LogonRedirectココマデ

Sub asCreateHtml_LogoffRedirect()
'************************************************************************
'*  関数名      : Sub asCreateHtml_LogoffRedirect()
'*  機能概要    : ログオン要求をPHPへリダイレクト
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.11.27 No.17_034 PHPログオン対応 新規作成 by 吉村
'************************************************************************
    '処理の一切をPHPに任せるため、単に転送する。
%>
<html>
<head>
    <meta charset="Shift_JIS"/>
    <META Http-equiv="Content-Type" Content="text/html;charset=Shift_JIS">
    <meta http-equiv="Pragma" content="no-cache"/>
    <meta http-equiv="Cache-Control" content="no-cache"/>
    <meta http-equiv="Expires" content="0"/>
    <title>転送します</title>
</head>
<body>
    <form action="<%= LOAD_MAPPATH_2 %>/api/auth/logoff" method="post" name="frmLogoff" target="_self">
        <input type="hidden" name="strPath"  value="<% = Trim(CStr(Request("strPath"))) %>">
    </form>
    <script Language="JavaScript">
        frmLogoff.submit();
    </script>
</body>
</html>
<%
End Sub 'asCreateHtml_LogoffRedirectココマデ
%>
