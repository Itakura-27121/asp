<!-- common.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : common.asp
'*  機能概要    : 画面内共通関数
'*  備考        : 
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'*              : Rev 17.4.24  No.17_010 【タイムアウト・内部エラー改善①、③】エラー改善を実施 by 吉村
'************************************************************************


'************************************************************************
'*  関数名      : asErrorLogForParameterShortness()
'*  機能概要    : パラメータ不足時用の詳細エラーログを出力する
'*  引数        : ByVal vPlaceName     : ログ出力箇所（"関数名(aspファイル名)"）(IN)
'*              : ByVal vMessage       : メッセージ(IN)
'*              : ByVal vLogName       : ログファイル名(IN)
'*  備考        :
'*  更新履歴    : Rev 17.4.24  No.17_010 【タイムアウト・内部エラー改善①、③】新規作成 by 吉村
'************************************************************************
Function asErrorLogForParameterShortness(ByVal vPlaceName, ByVal vMessage, ByVal vLogName)
    Call csOutputLogTxt(err.number, vPlaceName & ":" & vMessage, "Error", vLogName)
    'リクエスト情報
    Call csOutputLogTxt(err.number, vPlaceName & ":REQUEST_METHOD        ＝ " & Request.ServerVariables("REQUEST_METHOD"), "Error", vLogName)
    Call csOutputLogTxt(err.number, vPlaceName & ":Request.Form          ＝ " & Request.Form, "Error", vLogName)
    'セッション情報
    Call csOutputLogTxt(err.number, vPlaceName & ":Session.SessionID     ＝ " & Session.SessionID, "Error", vLogName)
    Call csOutputLogTxt(err.number, vPlaceName & ":Session(""ComType"")    ＝ " & Session("ComType"), "Error", vLogName)
    Call csOutputLogTxt(err.number, vPlaceName & ":Session(""ComCD"")      ＝ " & Session("ComCD"), "Error", vLogName)
    Call csOutputLogTxt(err.number, vPlaceName & ":Session(""BrcCD"")      ＝ " & Session("BrcCD"), "Error", vLogName)
    Call csOutputLogTxt(err.number, vPlaceName & ":Session(""LogonID"")    ＝ " & Session("LogonID"), "Error", vLogName)
    Call csOutputLogTxt(err.number, vPlaceName & ":Session(""WK_ComType"") ＝ " & Session("WK_ComType"), "Error", vLogName)
    Call csOutputLogTxt(err.number, vPlaceName & ":Session(""Wk_ComCd"")   ＝ " & Session("Wk_ComCd"), "Error", vLogName)
    Call csOutputLogTxt(err.number, vPlaceName & ":Session(""WK_BrcCD"")   ＝ " & Session("WK_BrcCD"), "Error", vLogName)
    'クライアント情報
    Call csOutputLogTxt(err.number, vPlaceName & ":REMOTE_ADDR           ＝ " & Request.ServerVariables("REMOTE_ADDR"), "Error", vLogName)
    Call csOutputLogTxt(err.number, vPlaceName & ":HTTP_USER_AGENT       ＝ " & Request.ServerVariables("HTTP_USER_AGENT"), "Error", vLogName)
End Function


'************************************************************************
'*  関数名      : afIsTransitionFromMenu
'*  機能概要    : メニューからの遷移かどうかを返す
'*  引数        : 無し
'*  戻り値      : True：メニューからの遷移、False：メニューからの遷移ではない
'*  備考        :
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'************************************************************************
Function afIsTransitionFromMenu()
    If CLng(Session("Wk_ComType")) = CLng(CON_TENPO) And Request("hidSenimoto") = "" Then
        afIsTransitionFromMenu = True
    Else
        afIsTransitionFromMenu = False
    End If
End Function

'************************************************************************
'*  関数名      : afIsTransitionFromTHF010
'*  機能概要    : 発注条件設定からの遷移かどうかを返す
'*  引数        : 無し
'*  戻り値      : True：発注条件設定からの遷移、False：発注条件設定からの遷移ではない
'*  備考        :
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'************************************************************************
Function afIsTransitionFromTHF010()
    If Request("hidSenimoto") = "THF010" Then
        afIsTransitionFromTHF010 = True
    Else
        afIsTransitionFromTHF010 = False
    End If
End Function

'************************************************************************
'*  関数名      : afIsTransitionFromTHF100
'*  機能概要    : 発注状況一覧からの遷移かどうかを返す
'*  引数        : 無し
'*  戻り値      : True：発注状況一覧からの遷移、False：発注状況一覧からの遷移ではない
'*  備考        :
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'************************************************************************
Function afIsTransitionFromTHF100()
    If afIsTransitionFromTHF100_Input() Or afIsTransitionFromTHF100_Circle() Then
        afIsTransitionFromTHF100 = True
    Else
        afIsTransitionFromTHF100 = False
    End If
End Function

'************************************************************************
'*  関数名      : afIsTransitionFromTHF100_Input
'*  機能概要    : 発注状況一覧(入力)からの遷移かどうかを返す
'*  引数        : 無し
'*  戻り値      : True：発注状況一覧(入力)からの遷移、False：発注状況一覧(入力)からの遷移ではない
'*  備考        :
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'************************************************************************
Function afIsTransitionFromTHF100_Input()
    If Request("hidSenimoto") = "THF100_Input" Then
        afIsTransitionFromTHF100_Input = True
    Else
        afIsTransitionFromTHF100_Input = False
    End If
End Function

'************************************************************************
'*  関数名      : afIsTransitionFromTHF100_Circle
'*  機能概要    : 発注状況一覧(○)からの遷移かどうかを返す
'*  引数        : 無し
'*  戻り値      : True：発注状況一覧(○)からの遷移、False：発注状況一覧(○)からの遷移ではない
'*  備考        : 発注状況一覧(☆)からの遷移時もTrueを返す
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'************************************************************************
Function afIsTransitionFromTHF100_Circle()
    If Request("hidSenimoto") = "THF100_Circle" Then
        afIsTransitionFromTHF100_Circle = True
    Else
        afIsTransitionFromTHF100_Circle = False
    End If
End Function
%>
