<!-- default_vbsfunction.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_vbsfunction.asp
'*  機能概要    : プログラム固有の画面共通関数VBScript
'*  備考        : 
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
'************************************************************************

Function afGetMessage(ByVal vErrorCode)
'************************************************************************
'*  関数名      : Function afGetMessage
'*  機能概要    : エラーメッセージを取得
'*  引数        : ByVal vErrorCode : エラーコード(IN)
'*  戻り値      : エラーメッセージ
'*  備考        :
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
'************************************************************************
    Dim xMessage
    
    Select Case vErrorCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        xMessage = ""
    Case P_CON_RESULT_CODE_KIGYO_MASTER_NONE
        '"企業マスタに必要なデータが存在しませんでした。"
        xMessage = Replace(MSG_INF006, "{0}", "企業マスタ")
    Case P_CON_RESULT_CODE_TENPO_MASTER_NONE
        '"店舗マスタに必要なデータが存在しませんでした。"
        xMessage = Replace(MSG_INF006, "{0}", "店舗マスタ")
    Case P_CON_RESULT_CODE_SHIIRESAKI_NONE
        '"企業仕入先マスタが登録されていません。"
        xMessage = Replace(MSG_INF005, "{0}", "企業仕入先マスタ")
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        '"現在アクセスが集中しているか、処理に時間がかかっている可能性があります。<br>大変申し訳ありませんが、 しばらく時間をあけてから再度実行してください。<br>※検索条件がある場合は項目を絞り込んでから再度実行してください。"
        xMessage = MSG_ERR001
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
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
'************************************************************************
%>
<div id="idCommonMessageBlock" class="nodisp messageBlock" style="margin-top:20px; margin-bottom:20px;">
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
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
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

Function afGetTenpoCd(ByVal vKigyoCd, ByVal vTenpoIdx)
'************************************************************************
'*	関数名			: Function afGetTenpoCd
'*	機能概要		: 表示順から店舗CDの取得処理
'*	引数			: ByVal vKigyoCd     :企業CD(IN)
'*					: ByVal vTenpoIdx    :店舗表示順(IN)
'*	戻り値			: 店舗CD
'*	備考			:
'*  更新履歴        : Rev 16.8.24 新規作成 by 力久
'************************************************************************
Dim xSql
Dim xParameterList
Dim xDBResult
	
    Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " TMP_店舗.[店舗CD]"
	xSql = xSql & " FROM ("
	xSql = xSql & cfGetTenpoSelectSqlSubQuery_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, xParameterList)
	xSql = xSql & ") TMP_店舗"
	xSql = xSql & " WHERE TMP_店舗.企業CD = ? "
    Call xParameterList.AddNumeric(vKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
	xSql = xSql &   " AND TMP_店舗.表示順 = ? "
    Call xParameterList.AddNumeric(vTenpoIdx, 4, 0)      '店舗CD, numeric(4, 0)
	
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetTenpoCd(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afGetTenpoCd = CLng(xDBResult.FirstData)
    Case Else
        'SQL_NG & SQL_DATA_NONE
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    
    Set xParameterList = Nothing
	
End Function

Function afGetTenpoName(ByVal vKigyoCd, ByVal vTenpoCode)
'************************************************************************
'*	関数名			: Function afGetTenpoName
'*	機能概要		: 店舗CDからの店舗名称の取得処理
'*	引数			: ByVal vKigyoCd     :企業CD(IN)
'*					: ByVal vTenpoCode   :店舗CD(IN)
'*	戻り値			: 店舗名称
'*	備考			:
'*  更新履歴        : Rev 16.8.24 新規作成 by 力久
'************************************************************************
Dim xSql
Dim xParameterList
Dim xDBResult
	
    Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " 店舗名称 "
	xSql = xSql & " FROM M_店舗 WITH (NOLOCK) "
	xSql = xSql & " WHERE M_店舗.企業CD = ? "
    Call xParameterList.AddNumeric(vKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
	xSql = xSql &   " AND M_店舗.店舗CD = ? "
    Call xParameterList.AddNumeric(vTenpoCode, 4, 0)      '店舗CD, numeric(4, 0)
	
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetTenpoName(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afGetTenpoName = CStr(xDBResult.FirstData)
    Case Else
        'SQL_NG & SQL_DATA_NONE
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    
    Set xParameterList = Nothing
	
End Function
        
Function afGetTenpoIdx(ByVal vTenpoCd, ByRef rTenpoIdx)
'************************************************************************
'*	関数名		: afGetTenpoIdx 
'*	機能概要	: 表示順を取得
'*	引数		: rTenpoIdx : 店舗表示順
'*	戻り値		: True:成功、False:失敗
'*	備考		:
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
'************************************************************************
Dim xSql
Dim xDBResult
Dim xParameterList
	
	afGetTenpoIdx = False

    Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "     表示順 "
	xSql = xSql & " FROM MT_店舗選択表示 WITH (NOLOCK) "
	xSql = xSql & " WHERE"
	xSql = xSql & "     ﾛｸﾞｵﾝ企業CD = ? "
	xSql = xSql & " AND 表示店舗CD = ? "
        
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(vTenpoCd, 4, 0)                  '店舗CD, numeric(4, 0)

	'SQL実行
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetTenpoIdx(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rTenpoIdx = CLng(xDBResult.FirstData)
    Case Else
        'SQL_NG & SQL_DATA_NONE
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

	afGetTenpoIdx = True
	
End Function

Function afIsExistShiiresaki_TenpoShitei_List_Param(ByVal vTenpoCD _
                                                          ,ByVal vKijunbi _
                                                          ,ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfIsExistShiiresaki_thf020_TenpoShitei_List_Param
'*  機能概要    : 仕入先リストデータの存在チェック
'*  引数        : ByVal vstrLogonUserId        : ログオンユーザID(IN)
'*              : ByVal vstrKitenDay           : 基点日(IN)
'*              : ByVal vblnLogFlg             : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : True:存在する False:存在しない
'*  備考        : selectbox_special/shiiresaki_thf020/Shiiresaki_thf020_Select.aspのafCreateSqlShiiresaki_thf020()より引用
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
'************************************************************************
	Dim xSql
    Dim xDBResult
	Dim xParameterList
	Set xParameterList = New ParameterList

    afIsExistShiiresaki_TenpoShitei_List_Param = False

    'SQL生成
    Call afCreateSqlShiiresaki(xSql _
                                     ,xParameterList _
                                     ,vTenpoCD _
                                     ,vKijunbi _ 
                                    , True)   
    
    xSql = xSql & "   ) AS 仕入先_TMP "
    xSql = xSql & "   LEFT JOIN M_発注用仕入先ｸﾞﾙｰﾌﾟ WITH (NOLOCK) "
    xSql = xSql & "     ON M_発注用仕入先ｸﾞﾙｰﾌﾟ.仕入先CD = 仕入先_TMP.表示用仕入先CD "

	'SQL実行
    Set xDBResult = cfIsExistData(xSql, xParameterList, "afIsExistShiiresaki_TenpoShitei_List_Param(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
		afIsExistShiiresaki_TenpoShitei_List_Param = True
    Case SQL_DATA_NONE
        aplngErrorCode = P_CON_RESULT_CODE_SHIIRESAKI_NONE
        Exit Function
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngErrorCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngErrorCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

	Set xParameterList = Nothing
	
End Function

Sub afCreateSqlShiiresaki(ByRef rSql _
                            ,ByRef rParameterList _
                            ,ByVal vTenpoCD _
                            ,ByVal vKijunbi _
                            ,ByVal vSelectFlg)
'************************************************************************
'*  関数名      : afCreateSqlShiiresaki
'*  機能概要    : SQL生成
'*  引数        : ByRef rSql                        ：SQL
'*              : ByRef rParameterList              ：パラメーターリスト
'*              : ByVal vTenpoCD                    ：店舗CD
'*              : ByVal vKijunbi                    ：基準日
'*              : ByVal vSelectFlg                   : Select句の使用ﾌﾗｸﾞ
'*  備考        : selectbox_special/shiiresaki_thf020/Shiiresaki_thf020_Select.aspのafCreateSqlShiiresaki_thf020()より引用
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
'************************************************************************

    If vSelectFlg Then
    rSql = rSql & " SELECT 仕入先_TMP.仕入先CD "
    rSql = rSql & "   , 仕入先_TMP.仕入先略称 "
    rSql = rSql & "   , 仕入先_TMP.表示用仕入先CD "
    rSql = rSql & "   , 仕入先_TMP.仕入先区分 "
    rSql = rSql & "   , 仕入先_TMP.優先順位 "
    rSql = rSql & "   , 仕入先_TMP.表示順 "
    rSql = rSql & "   , M_発注用仕入先ｸﾞﾙｰﾌﾟ.仕入先CD AS 仕入先ｸﾞﾙｰﾌﾟ用仕入先CD "
    rSql = rSql & "   , ROW_NUMBER() OVER ( ORDER BY 仕入先_TMP.表示順 ) As 行番号"

    rSql = rSql & " FROM ( "

    End If

    '仕入先
    rSql = rSql & "SELECT DISTINCT "
    rSql = rSql & "      100000000 + M_店舗仕入先選択.仕入先CD AS 仕入先CD "
    rSql = rSql & "    , M_企業仕入先.仕入先略称 "
    rSql = rSql & "    , M_店舗仕入先選択.仕入先CD             AS 表示用仕入先CD "
    rSql = rSql & "    , 1                                     AS 仕入先区分  "
    If vTenpoCD = "0" Then
        rSql = rSql & "    , 1 AS 優先順位 "
    Else
        rSql = rSql & "    , M_店舗仕入先選択.優先順位 "
    End If
    rSql = rSql & "    , 1                                     AS 表示順  "
    rSql = rSql & "FROM M_店舗仕入先選択 WITH (NOLOCK)  "
    rSql = rSql & "    INNER JOIN M_企業仕入先 WITH (NOLOCK)  "
    rSql = rSql & "        ON M_企業仕入先.企業CD = M_店舗仕入先選択.企業CD  "
    rSql = rSql & "        AND M_企業仕入先.仕入先CD = M_店舗仕入先選択.仕入先CD  "
    rSql = rSql & "        AND M_企業仕入先.発注未使用区分 = 0 "

    If vTenpoCD = "0" Then
	    rSql = rSql & "WHERE "
	    rSql = rSql & "    M_店舗仕入先選択.企業CD = ? "
	    rSql = rSql & "    AND M_店舗仕入先選択.取引終了日 >= ? "
	    rSql = rSql & "    AND EXISTS (  "
	    rSql = rSql & "        SELECT "
	    rSql = rSql & "              'X'  "
	    rSql = rSql & "        FROM M_配送基本2014 WITH (NOLOCK)  "
	    rSql = rSql & "        WHERE "
	    rSql = rSql & "            M_配送基本2014.企業CD = M_店舗仕入先選択.企業CD  "
	    rSql = rSql & "            AND M_配送基本2014.仕入先CD = M_店舗仕入先選択.仕入先CD "
	    rSql = rSql & "    )  "
		Call rParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
	    Call rParameterList.AddVarchar(vKijunbi, 10)                '基準日
    Else
	    rSql = rSql & "WHERE "
	    rSql = rSql & "    M_店舗仕入先選択.企業CD = ? "
	    rSql = rSql & "    AND M_店舗仕入先選択.店舗CD = ? "
	    rSql = rSql & "    AND M_店舗仕入先選択.取引終了日 >= ? "
	    rSql = rSql & "    AND EXISTS (  "
	    rSql = rSql & "        SELECT "
	    rSql = rSql & "              'X'  "
	    rSql = rSql & "        FROM M_配送基本2014 WITH (NOLOCK)  "
	    rSql = rSql & "        WHERE "
	    rSql = rSql & "            M_配送基本2014.企業CD = M_店舗仕入先選択.企業CD  "
	    rSql = rSql & "            AND M_配送基本2014.仕入先CD = M_店舗仕入先選択.仕入先CD "
	    rSql = rSql & "    )  "
		Call rParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
	    Call rParameterList.AddNumeric(vTenpoCD, 4, 0)	            '店舗CD
	    Call rParameterList.AddVarchar(vKijunbi, 10)                '基準日
	End If

    rSql = rSql & "UNION  "

    '配送部門(配送店舗設定)
    rSql = rSql & "SELECT "
    rSql = rSql & "      200000000 + M_店舗.店舗CD   AS 仕入先CD "
    rSql = rSql & "    , '(配送)' + M_店舗.店舗名称  AS 仕入先略称 "
    rSql = rSql & "    , M_店舗.店舗CD               AS 表示用仕入先CD "
    rSql = rSql & "    , 2                           AS 仕入先区分  "
    rSql = rSql & "    , 0                           AS 優先順位 "
    rSql = rSql & "    , 2                           AS 表示順  "
    rSql = rSql & "FROM M_店舗 WITH (NOLOCK) "
    rSql = rSql & "    INNER JOIN (  "
    rSql = rSql & "        SELECT "
    rSql = rSql & "              M_配送店舗設定.企業CD "
    rSql = rSql & "            , M_配送店舗設定.配送部門CD "
    rSql = rSql & "        FROM M_配送店舗設定 WITH (NOLOCK) "
    rSql = rSql & "        WHERE "
    rSql = rSql & "            M_配送店舗設定.企業CD = ? "
    Call rParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
    If vTenpoCD <> "0" Then
    rSql = rSql & "            AND M_配送店舗設定.店舗CD = ? "
        Call rParameterList.AddNumeric(vTenpoCD, 4, 0)	            '店舗CD
    End If
    rSql = rSql & "    ) AS TMP_配送店舗設定  "
    rSql = rSql & "        ON TMP_配送店舗設定.企業CD = M_店舗.企業CD  "
    rSql = rSql & "        AND TMP_配送店舗設定.配送部門CD = M_店舗.店舗CD "
    
    If vTenpoCD = "0" Then
	    rSql = rSql & "WHERE "
	    rSql = rSql & "    M_店舗.企業CD = ? "
	    rSql = rSql & "    AND M_店舗.店舗区分 = 2  "
		Call rParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
    Else
	    rSql = rSql & "WHERE "
	    rSql = rSql & "    M_店舗.企業CD = ? "
	    rSql = rSql & "    AND M_店舗.店舗CD <> ? "
	    rSql = rSql & "    AND M_店舗.店舗区分 = 2  "
		Call rParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
		Call rParameterList.AddNumeric(vTenpoCD, 4, 0)	            '店舗CD
	End If

    '配送部門(企業食材で配送部門設定あり)
    rSql = rSql & "UNION  "
    rSql = rSql & "SELECT "
    rSql = rSql & "      200000000 + VM_店舗.配送部門CD AS 仕入先CD "
    rSql = rSql & "    , '(配送)' + WK_配送.店舗名称    AS 仕入先略称 "
    rSql = rSql & "    , VM_店舗.配送部門CD             AS 表示用仕入先CD "
    rSql = rSql & "    , 2                              AS 仕入先区分  "
    rSql = rSql & "    , 0                              AS 優先順位 "
    rSql = rSql & "    , 2                              AS 表示順  "
    rSql = rSql & "FROM (  "
    rSql = rSql & "        SELECT "
    rSql = rSql & "              企業CD "
    rSql = rSql & "            , 配送部門CD  "
    rSql = rSql & "        FROM "
    If vTenpoCD = "0" Then
        rSql = rSql & "          M_企業食材 企業食材 WITH (NOLOCK) "
    Else
	    rSql = rSql & "            (  "
	    rSql = rSql & "                SELECT "
	    rSql = rSql & "                      M_企業食材.*  "
	    rSql = rSql & "                FROM M_企業食材 WITH (NOLOCK)  "
	    rSql = rSql & "                    LEFT JOIN (SELECT * FROM M_使用食材選択 WHERE 区分 = 0) WK_業態食材  "
	    rSql = rSql & "                        ON M_企業食材.企業CD = WK_業態食材.企業CD  "
	    rSql = rSql & "                        AND WK_業態食材.KEYCD = (  "
	    rSql = rSql & "                            SELECT "
	    rSql = rSql & "                                  業態CD  "
	    rSql = rSql & "                            FROM M_店舗 WITH (NOLOCK) "
	    rSql = rSql & "                            WHERE "
	    rSql = rSql & "                                企業CD = ? "
	    rSql = rSql & "                                AND 店舗CD = ? "
	    Call rParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
	    Call rParameterList.AddNumeric(vTenpoCD, 4, 0)	            '店舗CD
	    rSql = rSql & "                        )  "
	    rSql = rSql & "                        AND M_企業食材.企業食材CD = WK_業態食材.企業食材CD  "
	    rSql = rSql & "                    LEFT JOIN (SELECT * FROM M_使用食材選択 WHERE 区分 = 1) WK_店舗食材  "
	    rSql = rSql & "                        ON M_企業食材.企業CD = WK_店舗食材.企業CD  "
	    If vTenpoCD <> "0" Then
	    rSql = rSql & "                        AND WK_店舗食材.KEYCD = ? "
		Call rParameterList.AddNumeric(vTenpoCD, 4, 0)	            '店舗CD
		End If
	    rSql = rSql & "                        AND M_企業食材.企業食材CD = WK_業態食材.企業食材CD  "
	    rSql = rSql & "                WHERE "
	    rSql = rSql & "                    WK_業態食材.企業食材CD IS NULL  "
	    rSql = rSql & "                    AND WK_店舗食材.企業食材CD IS NULL "
	    rSql = rSql & "            ) 企業食材  "
    End If
    rSql = rSql & "        WHERE "
    rSql = rSql & "            企業CD = ? "
	Call rParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
    rSql = rSql & "            AND 配送部門CD <> 0  "
    rSql = rSql & "        GROUP BY "
    rSql = rSql & "            企業CD "
    rSql = rSql & "            , 配送部門CD "
    rSql = rSql & "    ) VM_店舗  "
    rSql = rSql & "    LEFT JOIN (  "
    rSql = rSql & "        SELECT "
    rSql = rSql & "              *  "
    rSql = rSql & "        FROM M_店舗 WITH (NOLOCK)  "
    rSql = rSql & "        WHERE "
    rSql = rSql & "            企業CD = ? "
	Call rParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
    rSql = rSql & "            AND 店舗区分 = 2 "
    rSql = rSql & "    ) WK_配送  "
    rSql = rSql & "        ON VM_店舗.企業CD = WK_配送.企業CD  "
    rSql = rSql & "        AND VM_店舗.配送部門CD = WK_配送.店舗CD  "
        
    If vTenpoCD = "0" Then
	    rSql = rSql & "WHERE "
	    rSql = rSql & "    VM_店舗.企業CD = ? "
		Call rParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
	    rSql = rSql & "    AND ISNULL(WK_配送.企業CD, 0) <> 0  "
    Else
	    rSql = rSql & "WHERE "
	    rSql = rSql & "    VM_店舗.企業CD = ? "
	    rSql = rSql & "    AND VM_店舗.配送部門CD <> ? "
		Call rParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
		Call rParameterList.AddNumeric(vTenpoCD, 4, 0)	            '店舗CD
	    rSql = rSql & "    AND ISNULL(WK_配送.企業CD, 0) <> 0  "
	End If
    

End Sub

%>
