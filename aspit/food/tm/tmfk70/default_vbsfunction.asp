<!-- default_vbsfunction.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_vbsfunction.asp
'*  機能概要    : プログラム固有の画面共通関数VBScript
'*  備考        : 
'*  更新履歴    : Rev 16.9.14 新規作成 by 力久
'************************************************************************

Function afGetMessage(ByVal vErrorCode)
'************************************************************************
'*  関数名      : Function afGetMessage
'*  機能概要    : エラーメッセージを取得
'*  引数        : ByVal vErrorCode : エラーコード(IN)
'*  戻り値      : エラーメッセージ
'*  備考        :
'*  更新履歴    : Rev 16.9.14 新規作成 by 力久
'************************************************************************
    Dim xMessage
    
    Select Case vErrorCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        xMessage = ""
    Case P_CON_RESULT_CODE_KIGYO_MASTER_NONE
        '"企業マスタが登録されていません。"
        xMessage = Replace(MSG_INF005, "{0}", "企業")
    Case P_CON_RESULT_CODE_TENPO_MASTER_NONE
        '"店舗マスタが登録されていません。"
        xMessage = Replace(MSG_INF005, "{0}", "店舗")
    Case P_CON_EASY_LOGON_POSSIBLE_PAGE_NONE
        '"簡単ログオンマスタが登録されていません。"
        xMessage = Replace(MSG_INF005, "{0}", "簡単ログオン")
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        '"現在アクセスが集中しているか、処理に時間がかかっている可能性があります。<br>大変申し訳ありませんが、 しばらく時間をあけてから再度実行してください。<br>※検索条件がある場合は項目を絞り込んでから再度実行してください。"
        xMessage = MSG_ERR001
    Case Else
        '"内部的なエラーが発生しているため<br>データベースサーバーに接続できません。<br>大変申し訳ありませんが、しばらく時間をあけて頂くか<br>ヘルプデスク（0120-453-016）までご連絡ください。"
        xMessage = MSG_ERR057
    End Select
    
    afGetMessage = xMessage
    
End Function
        
Function afGetEasyLogonMeisai()
'************************************************************************
'*	関数名		: afGetEasyLogonMeisai 
'*	機能概要	: 簡単ログオン可能ページ取得
'*	引数		: なし
'*	戻り値		: True:成功、False:失敗
'*	備考		:
'*  更新履歴    : Rev 16.9.14 新規作成 by 力久
'************************************************************************
Dim xSql
Dim xParameterList
	
	afGetEasyLogonMeisai = False

    Set xParameterList = New ParameterList
	
    xSql = ""
    xSql = xSql & " SELECT "    'ポータル取得用
    xSql = xSql & "   MNT_簡単ﾛｸﾞｵﾝ対象PGﾒﾆｭｰ.ﾒﾆｭｰNo "          '0
    xSql = xSql & "   , MNT_簡単ﾛｸﾞｵﾝ対象PGﾒﾆｭｰ.対応ﾒﾆｭｰURL "   '1
    xSql = xSql & "   , MNT_簡単ﾛｸﾞｵﾝ対象PGﾒﾆｭｰ.ﾀｲﾄﾙ "          '2
    xSql = xSql & " FROM "
    xSql = xSql & "   MNT_簡単ﾛｸﾞｵﾝ対象PGﾒﾆｭｰ WITH (NOLOCK) "
    xSql = xSql & " WHERE "
    xSql = xSql & "   MNT_簡単ﾛｸﾞｵﾝ対象PGﾒﾆｭｰ.ﾒﾆｭｰNo = 1 "

    If Not apblnIsAspit Then    '管理者ログインの場合、ポータルのみ設定可能

        xSql = xSql & " UNION "

        xSql = xSql & " SELECT "
        xSql = xSql & "   MNT_簡単ﾛｸﾞｵﾝ対象PGﾒﾆｭｰ.ﾒﾆｭｰNo "          '0
        xSql = xSql & "   , MNT_簡単ﾛｸﾞｵﾝ対象PGﾒﾆｭｰ.対応ﾒﾆｭｰURL "   '1
        xSql = xSql & "   , MNT_簡単ﾛｸﾞｵﾝ対象PGﾒﾆｭｰ.ﾀｲﾄﾙ "          '2
        xSql = xSql & " FROM "
        xSql = xSql & "   M_ﾒﾆｭｰ定義 WITH (NOLOCK) "
        xSql = xSql & "   INNER JOIN MNT_簡単ﾛｸﾞｵﾝ対象PGﾒﾆｭｰ WITH (NOLOCK) "
        xSql = xSql & "     ON M_ﾒﾆｭｰ定義.LinkURL = MNT_簡単ﾛｸﾞｵﾝ対象PGﾒﾆｭｰ.LinkURL " 
        xSql = xSql & " WHERE "
        xSql = xSql & "   ﾒﾆｭｰID IN ( "
        xSql = xSql & "     SELECT "
        xSql = xSql & "       ﾒﾆｭｰ番号 "
        xSql = xSql & "     FROM "
        xSql = xSql & "       M_ﾒﾆｭｰ管理 WITH (NOLOCK) "
        xSql = xSql & "     WHERE "
        xSql = xSql & "       M_ﾒﾆｭｰ管理.企業CD = ? "
        xSql = xSql & "       AND M_ﾒﾆｭｰ管理.ユーザID = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD, numeric(8, 0)
        Call xParameterList.AddVarchar(apstrLogonUserId, 8)         'ユーザID, varchar(8)
        xSql = xSql & "       ) "
        xSql = xSql & "     AND M_ﾒﾆｭｰ定義.GPID = ? "
        Call xParameterList.AddNumeric(apstrComType, 1, 0)          'GPID, numeric(1, 0)
        xSql = xSql & "     AND M_ﾒﾆｭｰ定義.ﾒﾆｭｰID NOT IN ( "
        xSql = xSql & "         SELECT "
        xSql = xSql & "           ﾒﾆｭｰID "
        xSql = xSql & "         FROM "
        xSql = xSql & "           M_未使用PGﾒﾆｭｰ WITH (NOLOCK) "
        xSql = xSql & "         WHERE "
        xSql = xSql & "           企業CD = ? "
        xSql = xSql & "           AND ユーザID = ? "
        xSql = xSql & "           AND GPID = ? "
        xSql = xSql & "           AND 表示ﾌﾗｸﾞ = 0 "
        xSql = xSql & "           AND M_未使用PGﾒﾆｭｰ.LinkURL = MNT_簡単ﾛｸﾞｵﾝ対象PGﾒﾆｭｰ.LinkURL "
        xSql = xSql & "     ) "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD, numeric(8, 0)
        Call xParameterList.AddVarchar(apstrLogonUserId, 8)         'ユーザID, varchar(8)
        Call xParameterList.AddNumeric(apstrComType, 1, 0)          'GPID, numeric(1, 0)

    End If

    Set apMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "afGetEasyLogonMeisai(default_vbsfunction.asp)")
    Select Case apMeisaiDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        aplngErrorCode = P_CON_EASY_LOGON_POSSIBLE_PAGE_NONE
    Case Else
        'SQL_NG
        If apMeisaiDBResult.IsSystemRetryPossible() Then
            aplngErrorCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngErrorCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing

	afGetEasyLogonMeisai = True
	
End Function

Sub asCreateHtml_Common_Message()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Common_Message() 
'*  機能概要    : メッセージ表示用のHTMLを生成する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 16.9.14 新規作成 by 力久
'************************************************************************
%>
<div id="idCommonMessageBlock" class="nodisp messageBlock" style="margin-top:20px; margin-bottom:20px;">
    <div class="forMessage" id="spanJyokenMessage" style="width:900px; text-align:center;"></div>
</div>
<%
End Sub
%>
