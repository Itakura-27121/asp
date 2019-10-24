<!-- default_vbsfunction.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_vbsfunction.asp
'*  機能概要    : プログラム固有の画面共通関数VBScript
'*  備考        : 
'*  更新履歴    : Rev 17.2.6 新規作成 by 力久
'************************************************************************

Function afGetMessage(ByVal vErrorCode)
'************************************************************************
'*  関数名      : Function afGetMessage
'*  機能概要    : エラーメッセージを取得
'*  引数        : ByVal vErrorCode : エラーコード(IN)
'*  戻り値      : エラーメッセージ
'*  備考        :
'*  更新履歴    : Rev 17.2.6 新規作成 by 力久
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
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        '"現在アクセスが集中しているか、処理に時間がかかっている可能性があります。<br>大変申し訳ありませんが、 しばらく時間をあけてから再度実行してください。<br>※検索条件がある場合は項目を絞り込んでから再度実行してください。"
        xMessage = MSG_ERR001
    Case P_CON_RESULT_CODE_DATA_NONE
        '"ユーザによりデータが削除されています。<br>検索をやり直してください。"
        xMessage = MSG_ERR002
    Case P_CON_RESULT_CODE_NG_GET_POST_VALUE
        xMessage = "情報の取得に失敗しました。調理工程表一覧画面から検索しなおしてください。"
    Case P_CON_RESULT_CODE_NG_DELETE_MENU_INFO
        xMessage = "他ユーザにより対象のメニューが削除されています。調理工程表一覧画面から検索しなおしてください。"
    Case P_CON_RESULT_CODE_NG_DELETE_HANSEIHIN_INFO
        xMessage = "他ユーザにより対象の半製品が削除されています。調理工程表一覧画面から検索しなおしてください。"
    Case P_CON_RESULT_CODE_NG_DELETE_CHOURI_KOUTEIHYO
        xMessage = "他ユーザにより対象の調理工程表が削除されています。調理工程表一覧画面から検索しなおしてください。"
    Case P_CON_RESULT_CODE_FAILED_EXE_KICK
        xMessage = "公開処理バッチの起動に失敗しました。再度公開処理を行ってください。 "
    Case P_CON_RESULT_CODE_NOW_EXPOSE
        xMessage = "他ユーザにより公開処理中です。調理工程表一覧画面から検索しなおしてください。"
    Case P_CON_RESULT_CODE_AFTER_UPDATE
        xMessage = "調理工程表が他ユーザにより変更されています。調理工程表一覧画面から検索しなおしてください。"
    Case Else
        '"内部的なエラーが発生しているため<br>データベースサーバーに接続できません。<br>大変申し訳ありませんが、しばらく時間をあけて頂くか<br>ヘルプデスク（0120-453-016）までご連絡ください。"
        xMessage = MSG_ERR057
    End Select
    
    afGetMessage = xMessage
    
End Function

Sub asCreateHtml_Common_Message()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Common_Message() 
'*  機能概要    : メッセージ表示用のHTMLを生成する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 17.2.6 新規作成 by 力久
'************************************************************************
%>
<div id="idCommonMessageBlock" class="nodisp messageBlock" style="margin-top:40px; margin-bottom:20px;">
    <div class="forMessage" id="spanJyokenMessage" style="width:900px; text-align:center;"></div>
</div>
<%
End Sub

Function afGetKessanDayGatsudoFlg(ByVal vlngKigyoCd, ByRef rlngKessanDay, ByRef rlngGatsudoFlg)
'************************************************************************
'*  関数名      : Function afGetKessanDayGatsudoFlg
'*  機能概要    : 決算日と月度ﾌﾗｸﾞを取得
'*  引数        : ByVal vlngKigyoCd    : 企業CD(OUT)
'*              : ByRef rlngKessanDay  : 決算日(OUT)
'*              : ByRef rlngGatsudoFlg : 月度ﾌﾗｸﾞ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.6 新規作成 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetKessanDayGatsudoFlg = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [M_企業].[決算日]"
    xSql = xSql & ",[M_企業].[月度ﾌﾗｸﾞ]"
    xSql = xSql & " FROM [M_企業] WITH(NOLOCK)"
    If vlngKigyoCd > 0 Then
        xSql = xSql & " WHERE [企業CD] = ?"
        Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)   '企業CD:Numeric(8, 0)
    Else
        xSql = xSql & " WHERE EXISTS "
        xSql = xSql & "(SELECT * FROM ("
        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, 0, "0", xParameterList)
        xSql = xSql & ") AS WK_店舗"
        xSql = xSql & " WHERE WK_店舗.企業CD = [M_企業].[企業CD]"
        xSql = xSql & ")"
        xSql = xSql & " ORDER BY [M_企業].[企業CD]"
    End If
    
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetKessanDayGatsudoFlg(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rlngKessanDay     = CLng(xDBResult.RecordTbl(0,0))
        rlngGatsudoFlg    = CLng(xDBResult.RecordTbl(1,0))
        afGetKessanDayGatsudoFlg = True
    Case SQL_DATA_NONE
        Call csOutputSqlLogError_Param("afGetKessanDayGatsudoFlg(default_vbsfunction.asp):SQL_DATA_NONE", xSql, xParameterList)
    Case Else
        'SQL_NG
    End Select
    Set xParameterList = Nothing
    
End Function

Function afGetExposeStatusSentence(ByVal vExposeStatus)
'************************************************************************
'*  関数名      : Function afGetExposeStatus
'*  機能概要    : 公開ステータス表示文字列を取得
'*  引数        : ByVal vExposeStatus         : 公開ステータス
'*              : ByVal vNotExposeFlg         : 非公開有無フラグ(0:無 1:有)
'*              : ByVal rExposeStatus         : 公開ステータス(OUT)
'*              : ByVal rExposeStatusSentence : 公開ステータス表示文(OUT)
'*  戻り値      : 公開ステータス表示文
'*  備考        :
'*  更新履歴    : Rev 17.2.6 新規作成 by 力久
'************************************************************************
Dim xResultSenetence

    Select Case CLng(vExposeStatus)
    Case P_CON_EXPOSE_STATUS_NOT_EXPOSE
        xResultSenetence = "未公開"
    Case P_CON_EXPOSE_STATUS_NOW_EXPOSE
        xResultSenetence = "公開中"
    Case P_CON_EXPOSE_STATUS_NOT_EXPOSE_A_PART
        xResultSenetence = "一部非公開"
    Case P_CON_EXPOSE_STATUS_NOW_EXPOSE_EXIST_NEW_DATA
        xResultSenetence = "公開中（最新未公開データ有）"
    Case P_CON_EXPOSE_STATUS_NOT_EXPOSE_A_PART_EXIST_NEW_DATA
        xResultSenetence = "一部非公開（最新未公開データ有）"
    Case P_CON_EXPOSE_STATUS_STOP_EXPOSE_EXIST_NEW_DATA
        xResultSenetence = "公開停止（最新未公開データ有）"
    Case P_CON_EXPOSE_STATUS_STOP_EXPOSE
        xResultSenetence = "公開停止"
    Case Else
    End Select

    afGetExposeStatusSentence = xResultSenetence

End Function

%>
