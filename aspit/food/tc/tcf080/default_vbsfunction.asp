<!-- default_vbsfunction.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_vbsfunction.asp
'*  機能概要    : プログラム固有の画面共通関数VBScript
'*  備考        : 
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************

Function afGetMessage(ByVal vErrorCode)
'************************************************************************
'*  関数名      : Function afGetMessage
'*  機能概要    : エラーメッセージを取得
'*  引数        : ByVal vErrorCode : エラーコード(IN)
'*  戻り値      : エラーメッセージ
'*  備考        :
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
    Dim xMessage
    
    Select Case vErrorCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        xMessage = ""
    Case G_CON_RESULT_CODE_NO_DATA
        xMessage = "データ無し"
    Case G_CON_RESULT_CODE_DUPLICATE
        xMessage = "重複あり"
    Case G_CON_RESULT_CODE_UPDATED_OTHER
        xMessage = "他ユーザ更新済"
    Case P_CON_RESULT_CODE_KIGYO_MASTER_NONE
        '"企業マスタが登録されていません。"
        xMessage = Replace(MSG_INF005, "{0}", "企業")
    Case P_CON_RESULT_CODE_KOTEIHYO_NONE
        '"調理工程表レイアウトマスタが登録されていません。"
        xMessage = Replace(MSG_INF005, "{0}", "調理工程表レイアウト")
    Case P_CON_RESULT_CODE_GYOTAI_MASTER_NONE
        '"業態マスタが登録されていません。"
        xMessage = Replace(MSG_INF005, "{0}", "業態")
    Case P_CON_RESULT_CODE_TENPO_MASTER_NONE
        '"店舗マスタが登録されていません。"
        xMessage = Replace(MSG_INF005, "{0}", "店舗")
    Case P_CON_RESULT_CODE_MENU_DATA_NONE
        xMessage = "参照するメニューがありませんでした。"
    Case P_CON_RESULT_CODE_OTHER_DEL
        xMessage = "他ユーザによりデータが削除されています。調理工程表一覧画面から検索しなおしてください。"
    Case P_CON_RESULT_CODE_NO_COPY_FROM
        xMessage = "複写元となる調理工程表が存在しません。複写元対象を再度選択してください。"
    Case P_CON_RESULT_CODE_KOTEIHYO_EXIST
        xMessage = "調理工程表は既に存在します。調理工程表一覧画面から検索しなおしてください。"
    Case P_CON_RESULT_CODE_EXISTS_COPY_FAILED
        xMessage = "複写に一部失敗しました。処理に失敗した業態／店舗については、時間をおいて再度実行してください。"
    Case P_CON_RESULT_CODE_ALL_COPY_FAILED
        xMessage = "複写に失敗しました。時間をおいて再度実行してください。"

    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        '"現在アクセスが集中しているか、処理に時間がかかっている可能性があります。<br>大変申し訳ありませんが、 しばらく時間をあけてから再度実行してください。<br>※検索条件がある場合は項目を絞り込んでから再度実行してください。"
        xMessage = MSG_ERR001
    Case Else
        '"内部的なエラーが発生しているため<br>データベースサーバーに接続できません。<br>大変申し訳ありませんが、しばらく時間をあけて頂くか<br>ヘルプデスク（0120-453-016）までご連絡ください。"
        xMessage = MSG_ERR057
    End Select
    
    afGetMessage = xMessage
    
End Function



'******
'*----- HTML関数
'******

Sub asCreateHtml_Common_Message()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Common_Message() 
'*  機能概要    : メッセージ表示用のHTMLを生成する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
%>
<div id="idCommonMessageBlock" class="nodisp messageBlock" style="margin-top:20px; margin-bottom:20px;">
    <div class="forMessage" id="spanJyokenMessage" style="width:900px; text-align:center;"></div>
</div>
<%
End Sub

'******
'*----- DB関連関数
'******

Function afGetKessanDayGatsudoFlg(ByVal vlngKigyoCd, ByRef rlngKessanDay, ByRef rlngGatsudoFlg)
'************************************************************************
'*  関数名      : Function afGetKessanDayGatsudoFlg
'*  機能概要    : 決算日と月度ﾌﾗｸﾞを取得
'*  引数        : ByVal vlngKigyoCd    : 企業CD(OUT)
'*              : ByRef rlngKessanDay  : 決算日(OUT)
'*              : ByRef rlngGatsudoFlg : 月度ﾌﾗｸﾞ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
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

Function afCheckLoginTenpoKubun()
'************************************************************************
'*  関数名      : Function afCheckLoginTenpoKubun
'*  機能概要    : ログイン店舗が配送部門か否かを判断
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 店舗ログイン時に使用
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
    '[M_店舗].[店舗区分]
    Const CON_TENPO_KUBUN_TENPO  = 0    '店舗
    Const CON_TENPO_KUBUN_HONBU  = 1    '本部
    Const CON_TENPO_KUBUN_HAISOU = 2    '配送

    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xlngTenpoKubun
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT [店舗区分]"
    xSql = xSql & " FROM [M_店舗] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    xSql = xSql & "   AND [店舗CD] = ?"
    
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(aplngLogonTenpoCd, 4, 0) '店舗CD, Numeric(4, 0)
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afCheckLoginTenpoKubun(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        xlngTenpoKubun = cfTryCLng(xDBResult.FirstData,0)
        If xlngTenpoKubun = CON_TENPO_KUBUN_HAISOU Then
            apblnIsHaisouBumon = True
            '検索対象の初期値を半製品にセット
            aplngChouriKouteiKubun = P_CON_CHOURI_KBN_HANSEIHIN
        End If
        afCheckLoginTenpoKubun = True
    Case SQL_DATA_NONE
        Call csOutputSqlLog_Param(0,"DATA_NONE：","afCheckLoginTenpoKubun(default_vbsfunction.asp)", xSql, xParameterList, "Error", agstrLogName, True)
    Case Else
        'SQL_NG
    End Select

    Set xParameterList = Nothing
    
End Function

Function afSelectLayoutList()
'************************************************************************
'*  関数名      : Function afSelectLayoutList
'*  機能概要    : ログイン企業用のレイアウトリストを取得
'*  引数        : 無し
'*  戻り値      : DBResultオブジェクト
'*  備考        :
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [レイアウトCD]"
    xSql = xSql & ",[レイアウト名称]"
    xSql = xSql & " FROM [M_調理工程帳票レイアウト] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] IN (0, ?)"
    xSql = xSql & " ORDER BY"
    xSql = xSql & " [企業CD] DESC"
    xSql = xSql & ",[レイアウトCD]"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD:Numeric(8, 0)
    
    Set afSelectLayoutList = cfSelectArrayData(xSql, xParameterList, "afSelectLayoutList(default_vbsfunction.asp)")
    
End Function
%>
