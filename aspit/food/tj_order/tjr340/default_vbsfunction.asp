<!-- default_vbsfunction.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_vbsfunction.asp
'*  機能概要    : プログラム固有の画面共通関数VBScript
'*  備考        : 
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
'*              : Rev 17.3.1  No.16_090 発注書兼納品書　項目追加 by 藤本
'*              : Rev 17.5.25 備考登録内容によりキー違反になる不具合対応 by 力久
'*              : Rev 18.2.8 【保守対応】複数の発注者が存在する場合の伝票不具合修正（help-1711） by 末永
'*			    : Rev 19.7.9    軽減税率対応(s-57)のため処理を追加 by 小川
'*			    : Rev 23.5.11 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'*			    : Rev 25.3.7  V2A9-1092 トーホー様買掛案件の追加対応（3次）（s-1353）by メーダーヴィ
'************************************************************************

Function afGetMessage(ByVal vErrorCode)
'************************************************************************
'*  関数名      : Function afGetMessage
'*  機能概要    : エラーメッセージを取得
'*  引数        : ByVal vErrorCode : エラーコード(IN)
'*  戻り値      : エラーメッセージ
'*  備考        :
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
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
    Case P_CON_RESULT_CODE_TARGET_NONE
        xMessage = "対象企業ではありません。"
    Case P_CON_RESULT_CODE_TARGET_KIGYO_NONE
        xMessage = "ソフトメリット連携の対象企業がありません。"
    Case P_CON_RESULT_CODE_SHIIRESAKI_NONE
        xMessage = "仕入先マスタが登録されていません。"
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        '"現在アクセスが集中しているか、処理に時間がかかっている可能性があります。<br>大変申し訳ありませんが、 しばらく時間をあけてから再度実行してください。<br>※検索条件がある場合は項目を絞り込んでから再度実行してください。"
        xMessage = MSG_ERR001
    Case P_CON_RESULT_MAX_RECORD_COUNT_OVER
        '"表示件数が、{0} 件を超えました。<br>条件を絞って検索からやり直してください。"
        xMessage = Replace(MSG_INF024,"{0}",cfFormatCommaNumber(P_CON_MAX_RECORD_COUNT, 0))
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
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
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
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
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

Function afIsExistSoftMeritKigyo()
'************************************************************************
'*  関数名      : Function afExistSoftMeritKigyo
'*  機能概要    : ソフメリ区分 = 1の企業が存在するかチェック
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afIsExistSoftMeritKigyo = False

    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "  [M_企業仕入先].企業CD "
    xSql = xSql & "FROM M_企業仕入先 WITH(NOLOCK) "
    xSql = xSql & "  INNER JOIN M_発注ｺﾝﾄﾛｰﾙ WITH(NOLOCK) "
    xSql = xSql & "    ON [M_企業仕入先].企業CD = [M_発注ｺﾝﾄﾛｰﾙ].企業CD "
    xSql = xSql & "WHERE "
    xSql = xSql & "  [M_企業仕入先].仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)      '仕入先CD, numeric(8, 0)
    xSql = xSql & "  AND [M_発注ｺﾝﾄﾛｰﾙ].ｿﾌﾒﾘ使用ﾌﾗｸﾞ = 1 "

    Set xDBResult = cfIsExistData(xSql, xParameterList, "afIsExistSoftMeritKigyo(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afIsExistSoftMeritKigyo = True
    Case SQL_DATA_NONE
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
        Else
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

End Function
    
Function afIsSoftMeritKigyo()
'************************************************************************
'*  関数名      : Function afIsSoftMeritKigyo
'*  機能概要    : ソフメリ区分 = 1の企業かチェック
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afIsSoftMeritKigyo = False

    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "  [M_発注ｺﾝﾄﾛｰﾙ].企業CD "
    xSql = xSql & "FROM M_発注ｺﾝﾄﾛｰﾙ WITH(NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "  [M_発注ｺﾝﾄﾛｰﾙ].企業CD = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    xSql = xSql & "  AND [M_発注ｺﾝﾄﾛｰﾙ].ｿﾌﾒﾘ使用ﾌﾗｸﾞ = 1 "

    Set xDBResult = cfIsExistData(xSql, xParameterList, "afIsSoftMeritKigyo(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afIsSoftMeritKigyo = True
    Case SQL_DATA_NONE
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
        Else
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

End Function

Function selectExistAllEigyoshoControlFlg()
    '************************************************************************
    '*  関数名      : Function afselectExistAll()
    '*  機能概要    : ログイン営業所CD = 0 かつ M_仕入先.営業所無しユーザ全営業所操作フラグ = True であるかどうか判定
    '*  引数        : なし
	'*  戻り値      : True/False
    '*  備考        : TJR240からコピー
	'*  更新履歴    : Rev 23.4.28 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
    '************************************************************************
	Dim xSql
	Dim xParameterList
    Dim rListTbl()
    Dim rListCnt
    selectExistAllEigyoshoControlFlg = False
	Set xParameterList = New ParameterList
	
	xSql = "SELECT"
	xSql = xSql & " [M_仕入先].[営業所無しユーザ全営業所操作フラグ]"
	xSql = xSql & " FROM [M_仕入先] WITH(NOLOCK)" 
	xSql = xSql & " WHERE [M_仕入先].[仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)			'仕入先CD:Numeric(8, 0)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, rListCnt, rListTbl, "selectExistAllEigyoshoControlFlg(meisai_vbs.asp)", agstrLogName, agblnDebugMode)
	Case SQL_SUCCESS
		'SQL_SUCCESS
        If aplngLogonEigyoshoCd = 0 Then
	        apblnEigyoshoResultFlg = rListTbl(0, 0)
        End If
		selectExistAllEigyoshoControlFlg = True
	Case Else
	End Select
	Set xParameterList = Nothing

End Function

Function afSelectKigyoShortName(ByVal vKigyoCode)
'************************************************************************
'*  関数名      : Function afSelectKigyoShortName
'*  機能概要    : 企業略称を取得する
'*  引数        : ByVal vKigyoCode   :   企業CD
'*  戻り値      : 企業略称
'*  備考        :
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "  企業略称 "
    xSql = xSql & "FROM M_企業 WITH(NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "  企業CD = ? "
    Call xParameterList.AddNumeric(vKigyoCode, 8, 0)      '企業CD, numeric(8, 0)

    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afSelectKigyoShortName(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afSelectKigyoShortName = CStr(xDBResult.FirstData)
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
    
Function afSelectTenpoShortName(ByVal vKigyoCode, ByVal vTenpoCode)
'************************************************************************
'*  関数名      : Function afSelectTenpoShortName
'*  機能概要    : 企業略称を取得する
'*  引数        : ByVal vTenpoCode   :   店舗CD
'*  戻り値      : 店舗略称
'*  備考        :
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "  店舗名称 "
    xSql = xSql & "FROM M_店舗 WITH(NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "  企業CD = ? "
    xSql = xSql & "  AND 店舗CD = ? "
    Call xParameterList.AddNumeric(vKigyoCode, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(vTenpoCode, 4, 0)      '店舗CD, numeric(4, 0)

    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afSelectTenpoShortName(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afSelectTenpoShortName = CStr(xDBResult.FirstData)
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

    
Function afSelectShiiresakiShortName(ByVal vShiiresakiCode)
'************************************************************************
'*  関数名      : Function afSelectShiiresakiShortName
'*  機能概要    : 企業略称を取得する
'*  引数        : ByVal vShiiresakiCode   :   仕入先CD
'*  戻り値      : 仕入先略称
'*  備考        :
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "  仕入先略称 "
    xSql = xSql & "FROM M_仕入先 WITH(NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "  仕入先CD = ? "
    Call xParameterList.AddNumeric(vShiiresakiCode, 8, 0)      '仕入先CD, numeric(8, 0)

    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afSelectShiiresakiShortName(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afSelectShiiresakiShortName = CStr(xDBResult.FirstData)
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

Function afGetTenpoCd(ByVal vKigyoCd, ByVal vTenpoIdx)
'************************************************************************
'*	関数名			: Function afGetTenpoCd
'*	機能概要		: 表示順からの店舗CDの取得処理
'*	引数			: ByVal vKigyoCd     :企業CD(IN)
'*					: ByVal vTenpoIdx    :店舗表示順(IN)
'*	戻り値			: 店舗CD
'*	備考			:
'*  更新履歴        : Rev 16.4.22 新規作成 by 力久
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

Sub asCreateHacchuNouhinSql(ByVal vMode, ByRef rSql, ByRef rParameterList)
'************************************************************************
'*  関数名      : Function asCreateHacchuNouhinSql
'*  機能概要    : WJ_発注書兼納品書取得のSQLを作成する
'*  引数        : ByVal vMode             :   作成するSqlの種類 1:明細用 2:帳票用
'*  　　        : ByRef rSql              :   作成したSQL文
'*  　　        : ByRef rParameterList    :   パラメータリスト
'*  備考        :
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
'*              : Rev 17.3.1  No.16_090 発注書兼納品書　項目追加 by 藤本
'*              : Rev 17.5.25 備考登録内容によりキー違反になる不具合対応 by 力久
'*			    : Rev 19.7.9    軽減税率対応(s-57)のため処理を追加 by 小川
'*			    : Rev 23.5.11 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'************************************************************************
    Dim xArray
    Dim xIdx

    '---------------------------------------------
    '発注未締データ
    '---------------------------------------------
    rSql = rSql & " (SELECT "
    rSql = rSql & "   ? AS SESSIONID "
    rSql = rSql & "   , ? AS 作成日時 "
    rSql = rSql & "   , ? AS サーバー名 "
    Call rParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call rParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call rParameterList.AddVarchar(apstrServerName, 20) 'サーバー名, varchar(20)
    rSql = rSql & "   , 発注未締.企業CD "
    rSql = rSql & "   , 発注未締.仕入先CD "
    rSql = rSql & "   , 発注未締.店舗CD "
    rSql = rSql & "   , 発注未締.納品日 "
    rSql = rSql & "   , IsNull(発注未締.発注書兼納品書番号, 0) AS 発注書兼納品書番号 "
    rSql = rSql & "   , '' AS 備考 "
    rSql = rSql & "   , 1 AS 作成元区分 "

    If vMode = P_CON_GET_MEISAI_SQL Then
        rSql = rSql & "   , COUNT(発注未締.ID) AS 明細行数 "
        rSql = rSql & "   , SUM(発注未締.発注金額) AS 合計金額 "
        rSql = rSql & "   , 0 AS 発注未締ﾌﾗｸﾞ "
        rSql = rSql & "   , 0 AS 出力指定ﾌﾗｸﾞ "
    Else 
        rSql = rSql & "   , IsNull(発注未締.発注日, '') AS 発注日 "
        rSql = rSql & " , IsNull(発注未締_発注者.発注者, '') AS 発注者 "
        rSql = rSql & " , IsNull(発注未締.発注書兼納品書番号, 0) AS 連番No "
        rSql = rSql & " , 発注未締.企業食材CD "
        rSql = rSql & " , IsNull(発注未締.実施日, '') AS 実施日 "
        rSql = rSql & " , 発注未締.発注数量 "
        rSql = rSql & " , 0 AS 出荷数量 "
        rSql = rSql & " , 発注未締.発注金額 / 発注未締.発注数量 AS 店舗売価 "
        rSql = rSql & " , 発注未締.発注金額 "
        rSql = rSql & " , 発注未締.提供時間CD "
        rSql = rSql & " , IsNull(発注未締.食種名, '') AS 食種名 "
        rSql = rSql & " , IsNull(発注未締.料理名, '') AS 料理名 "
        rSql = rSql & " , IsNull(発注未締.摘要文言, '') AS 業者指示 "
        rSql = rSql & " , 0 AS 企業伝票番号 "
        rSql = rSql & " , 0 AS 行番号 "
        rSql = rSql & " , 0 AS 消費税率区分 "
        rSql = rSql & " , 0 AS 消費税区分 "
    End If

    rSql = rSql & " FROM ( SELECT H_発注F.* "
    rSql = rSql & " FROM H_発注F WITH(NOLOCK) "
    rSql = rSql & " LEFT JOIN M_発注ｺﾝﾄﾛｰﾙ WITH(NOLOCK) "
    rSql = rSql & "     ON H_発注F.企業CD = M_発注ｺﾝﾄﾛｰﾙ.企業CD "
    rSql = rSql & " WHERE "
    rSql = rSql & "   H_発注F.発注締ﾌﾗｸﾞ = 0 "
    rSql = rSql & "   AND H_発注F.発注数量 <> 0 "
    rSql = rSql & "   AND M_発注ｺﾝﾄﾛｰﾙ.ｿﾌﾒﾘ使用ﾌﾗｸﾞ = 1 "
    '検索条件WHERE句作成
    Call asCreateSearchJyoken(P_CON_BEFORE_SHIME, rSql, rParameterList)
    rSql = rSql & " ) 発注未締 "

    If vMode = P_CON_GET_PREVIEW_SQL Then   '発注者検出用SQL
        rSql = rSql & "         LEFT JOIN ( SELECT "
        rSql = rSql & "               H_発注F.発注者 "
        rSql = rSql & "             , H_発注F.企業CD "
        rSql = rSql & "             , H_発注F.仕入先CD "
        rSql = rSql & "             , H_発注F.店舗CD "
        rSql = rSql & "             , H_発注F.納品日 "
        rSql = rSql & "             , H_発注F.発注書兼納品書番号 "
        rSql = rSql & "           FROM "
        rSql = rSql & "             H_発注F WITH (NOLOCK) "
        rSql = rSql & "             LEFT JOIN M_発注ｺﾝﾄﾛｰﾙ WITH (NOLOCK) "
        rSql = rSql & "               ON H_発注F.企業CD = M_発注ｺﾝﾄﾛｰﾙ.企業CD "
        rSql = rSql & "           WHERE "
        rSql = rSql & "                 H_発注F.発注締ﾌﾗｸﾞ = 0 "
        rSql = rSql & "             AND H_発注F.発注数量 <> 0 "
        rSql = rSql & "             AND M_発注ｺﾝﾄﾛｰﾙ.ｿﾌﾒﾘ使用ﾌﾗｸﾞ = 1 "
        '検索条件WHERE句作成
        Call asCreateSearchJyoken(P_CON_BEFORE_SHIME, rSql, rParameterList)
        rSql = rSql & "             AND NOT EXISTS ( "
        rSql = rSql & "             SELECT 'X' FROM H_発注F 発注未締_先頭 "
        rSql = rSql & "              WHERE 発注未締_先頭.企業CD = H_発注F.企業CD "
        rSql = rSql & "              AND 発注未締_先頭.仕入先CD = H_発注F.仕入先CD "
        rSql = rSql & "              AND 発注未締_先頭.店舗CD = H_発注F.店舗CD "
        rSql = rSql & "              AND 発注未締_先頭.発注書兼納品書番号 = H_発注F.発注書兼納品書番号 "
        rSql = rSql & "              AND 発注未締_先頭.納品日 = H_発注F.納品日 "
        rSql = rSql & "              AND 発注未締_先頭.ID < H_発注F.ID "
        rSql = rSql & "              AND 発注未締_先頭.発注締ﾌﾗｸﾞ = 0 "
        rSql = rSql & "              AND 発注未締_先頭.発注数量 <> 0 "
        rSql = rSql & "             ) "
        rSql = rSql & "         ) 発注未締_発注者 "
        rSql = rSql & "           ON 発注未締.企業CD = 発注未締_発注者.企業CD "
        rSql = rSql & "           AND 発注未締.仕入先CD = 発注未締_発注者.仕入先CD "
        rSql = rSql & "           AND 発注未締.店舗CD = 発注未締_発注者.店舗CD "
        rSql = rSql & "           AND 発注未締.納品日 = 発注未締_発注者.納品日 "
        rSql = rSql & "           AND 発注未締.発注書兼納品書番号 = 発注未締_発注者.発注書兼納品書番号 "

    End If

    If apstrBikouFrom <> "" And apstrBikouFrom <> "0" Then               '備考が検索条件にあった場合、発注未締データは出力しない
        rSql = rSql & " WHERE 1 = 0 "
    End If

    If vMode = P_CON_GET_MEISAI_SQL Then
        rSql = rSql & " GROUP BY "
        rSql = rSql & "    発注未締.企業CD "
        rSql = rSql & "   , 発注未締.店舗CD "
        rSql = rSql & "   , 発注未締.仕入先CD "
        rSql = rSql & "   , 発注未締.納品日 "
        rSql = rSql & "   , 発注未締.発注書兼納品書番号 "
    End If
    rSql = rSql & "    )  "

    '---------------------------------------------
    '発注締済データ
    '---------------------------------------------
    rSql = rSql & " UNION "
    rSql = rSql & " ( SELECT "
    rSql = rSql & "     ? AS SESSIONID "
    rSql = rSql & "     , ? AS 作成日時 "
    rSql = rSql & "     , ? AS サーバー名 "
    Call rParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call rParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call rParameterList.AddVarchar(apstrServerName, 20) 'サーバー名, varchar(20)
    rSql = rSql & "     , 出荷未確定.企業CD "
    rSql = rSql & "     , 出荷未確定.仕入先CD "
    rSql = rSql & "     , 出荷未確定.店舗CD "
    rSql = rSql & "     , 出荷未確定.仕入日 AS 納品日 "
    rSql = rSql & "     , IsNull(出荷未確定.発注書兼納品書番号, 0) AS 発注書兼納品書番号 "
    rSql = rSql & "     , IsNull(CASE WHEN  ISNUMERIC(出荷未確定.備考) = 1 AND LEN(出荷未確定.備考) <= 12 AND 出荷未確定.備考 >= '0' THEN 出荷未確定.備考 ELSE '' END, '') AS 備考 "
    rSql = rSql & "     , 2 AS 作成元区分 "

    If vMode = P_CON_GET_MEISAI_SQL Then
        rSql = rSql & "     , COUNT(出荷未確定.行番号) AS 明細行数 "
        rSql = rSql & "     , SUM(出荷未確定.合計金額元) AS 合計金額 "
        rSql = rSql & "     , 1 AS 発注未締ﾌﾗｸﾞ "
        rSql = rSql & "     , 0 AS 出力指定ﾌﾗｸﾞ "
    Else
        rSql = rSql & "     , IsNull(出荷未確定.発注日, '') AS 発注日 "
        rSql = rSql & "     , 出荷未確定.発注者 "
        rSql = rSql & "     , CASE WHEN IsNull(出荷未確定.発注書兼納品書番号, 0) = 0 "
        rSql = rSql & "           THEN "
        rSql = rSql & "             CASE WHEN IsNumeric(出荷未確定.備考) = 1 AND LEN(出荷未確定.備考) <= 12 AND 出荷未確定.備考 >= '0' "
        rSql = rSql & "             THEN CONVERT(decimal,出荷未確定.備考) "
        rSql = rSql & "             ELSE 0 "
        rSql = rSql & "             END "
        rSql = rSql & "           ELSE IsNull(出荷未確定.発注書兼納品書番号, 0) "
        rSql = rSql & "            END AS 連番No "

        rSql = rSql & "     , 出荷未確定.企業食材CD "
        rSql = rSql & "     , 出荷未確定.実施日 "
        rSql = rSql & "     , 出荷未確定.発注数量 "
        rSql = rSql & "     , 出荷未確定.出荷数量 "
        rSql = rSql & "     , 出荷未確定.店舗仕入単価 AS 店舗売価 "
        rSql = rSql & "     , 出荷未確定.発注金額 "
        rSql = rSql & "     , 出荷未確定.提供時間CD "
        rSql = rSql & "     , 出荷未確定.食種名 "
        rSql = rSql & "     , 出荷未確定.料理名 "
        rSql = rSql & "     , 出荷未確定.摘要文言 AS 業者指示 "
        rSql = rSql & "     , 出荷未確定.企業伝票番号 "
        rSql = rSql & "     , 出荷未確定.行番号 "
        rSql = rSql & "     , 出荷未確定.消費税率区分 "
        rSql = rSql & "     , 出荷未確定.消費税区分 "
    End If

    rSql = rSql & "   FROM ( SELECT "

    '明細用Select句
    rSql = rSql & "         S_入出荷予定伝票HF.企業CD "
    rSql = rSql & "         , S_入出荷予定伝票HF.仕入先CD "
    rSql = rSql & "         , S_入出荷予定伝票HF.店舗CD "
    rSql = rSql & "         , IsNull(S_入出荷予定伝票HF.発注日, '') AS 発注日 "
    rSql = rSql & "         , S_入出荷予定伝票HF.仕入日 "
    rSql = rSql & "         , IsNull(S_入出荷予定伝票ｻﾌﾞMF.発注書兼納品書番号,  0) AS 発注書兼納品書番号 "
    rSql = rSql & "         , S_入出荷予定伝票MF.行番号 "
    rSql = rSql & "         , S_入出荷予定伝票MF.店舗仕入金額 "
    rSql = rSql & "         , IsNull(S_仕入伝票HF.備考, ISNULL( S_ﾄｰﾎｰ発注伝票付加情報HF.伝票備考, '')) AS 備考 "
    rSql = rSql & "         , CASE WHEN S_入出荷予定伝票HF.伝票区分 = 1 THEN S_入出荷予定伝票MF.店舗仕入金額 * -1 ELSE S_入出荷予定伝票MF.店舗仕入金額 END AS 合計金額元 "

    '帳票用Select句
    rSql = rSql & "         , S_入出荷予定伝票MF.企業食材CD "
    rSql = rSql & "         , ISNULL(S_入出荷予定伝票ｻﾌﾞMF.実施日,'') AS 実施日 "
    rSql = rSql & "         , 0 AS 出荷数量 "
    rSql = rSql & "         , S_入出荷予定伝票MF.店舗仕入単価 "
    rSql = rSql & "         , ISNULL(S_入出荷予定伝票ｻﾌﾞMF.提供時間CD,0) AS 提供時間CD "
    rSql = rSql & "         , ISNULL(S_入出荷予定伝票ｻﾌﾞMF.食種名,'') AS 食種名 "
    rSql = rSql & "         , ISNULL(S_入出荷予定伝票ｻﾌﾞMF.料理名,'') AS 料理名 "
    rSql = rSql & "         , IsNull(S_入出荷予定伝票MF.摘要文言,'') AS 摘要文言 "
    rSql = rSql & "         , S_入出荷予定伝票MF.企業伝票番号 "
    rSql = rSql & "         , CASE WHEN S_入出荷予定伝票HF.伝票区分 = 1 THEN S_入出荷予定伝票MF.発注数量 * -1 ELSE S_入出荷予定伝票MF.発注数量 END AS 発注数量 "
    rSql = rSql & "         , CASE WHEN S_入出荷予定伝票HF.伝票区分 = 1 THEN S_入出荷予定伝票MF.店舗仕入金額 * -1 ELSE S_入出荷予定伝票MF.店舗仕入金額 END AS 発注金額 "
    rSql = rSql & "         , ISNULL(S_入出荷予定伝票ｻﾌﾞMF.発注者,'') AS 発注者 "
    rSql = rSql & "         , S_入出荷予定伝票MF.消費税率区分 "
    rSql = rSql & "         , S_入出荷予定伝票MF.消費税区分 "

    rSql = rSql & "       FROM S_入出荷予定伝票HF  WITH(NOLOCK) "
    rSql = rSql & "         LEFT JOIN S_入出荷予定伝票MF WITH(NOLOCK) "
    rSql = rSql & "           ON S_入出荷予定伝票HF.企業CD = S_入出荷予定伝票MF.企業CD "
    rSql = rSql & "           AND S_入出荷予定伝票HF.企業伝票番号 = S_入出荷予定伝票MF.企業伝票番号 "
    rSql = rSql & "         LEFT JOIN S_入出荷予定伝票ｻﾌﾞMF WITH(NOLOCK) "
    rSql = rSql & "           ON S_入出荷予定伝票MF.企業CD = S_入出荷予定伝票ｻﾌﾞMF.企業CD "
    rSql = rSql & "           AND S_入出荷予定伝票MF.企業伝票番号 = S_入出荷予定伝票ｻﾌﾞMF.企業伝票番号 "
    rSql = rSql & "           AND S_入出荷予定伝票MF.行番号 = S_入出荷予定伝票ｻﾌﾞMF.行番号 "
    rSql = rSql & "         LEFT JOIN S_仕入伝票HF WITH(NOLOCK) "
    rSql = rSql & "           ON S_入出荷予定伝票HF.企業CD = S_仕入伝票HF.企業CD "
    rSql = rSql & "           AND S_入出荷予定伝票HF.企業伝票番号 = S_仕入伝票HF.企業伝票番号 "
    rSql = rSql & "         LEFT JOIN S_ﾄｰﾎｰ発注伝票付加情報HF WITH(NOLOCK) "
    rSql = rSql & "           ON S_入出荷予定伝票HF.企業CD = S_ﾄｰﾎｰ発注伝票付加情報HF.企業CD "
    rSql = rSql & "           AND S_入出荷予定伝票HF.企業伝票番号 = S_ﾄｰﾎｰ発注伝票付加情報HF.企業伝票番号 "
    rSql = rSql & "         LEFT JOIN M_発注ｺﾝﾄﾛｰﾙ WITH(NOLOCK) "
    rSql = rSql & "           ON S_入出荷予定伝票HF.企業CD = M_発注ｺﾝﾄﾛｰﾙ.企業CD "
    rSql = rSql & "       WHERE "
    rSql = rSql & "         S_入出荷予定伝票HF.出荷確定フラグ = 0 "
    rSql = rSql & "         AND M_発注ｺﾝﾄﾛｰﾙ.ｿﾌﾒﾘ使用ﾌﾗｸﾞ = 1 "
    '検索条件SQL文作成
    Call asCreateSearchJyoken(P_CON_BEFORE_SHUKKA, rSql, rParameterList)
    rSql = rSql & "     ) 出荷未確定 "

    If vMode = P_CON_GET_MEISAI_SQL Then
        rSql = rSql & "   GROUP BY "
        rSql = rSql & "     出荷未確定.企業CD "
        rSql = rSql & "     , 出荷未確定.仕入先CD "
        rSql = rSql & "     , 出荷未確定.店舗CD "
        rSql = rSql & "     , 出荷未確定.仕入日 "
        rSql = rSql & "     , 出荷未確定.発注書兼納品書番号 "
        rSql = rSql & "     , IsNull(CASE WHEN  ISNUMERIC(出荷未確定.備考) = 1 AND LEN(出荷未確定.備考) <= 12 AND 出荷未確定.備考 >= '0' THEN 出荷未確定.備考 ELSE '' END, '') "
    End If
    rSql = rSql & " ) "

    '---------------------------------------------
    '出荷確定データ1
    '---------------------------------------------
    rSql = rSql & " UNION "
    rSql = rSql & " ( SELECT "
    rSql = rSql & "     ? AS SESSIONID "
    rSql = rSql & "     , ? AS 作成日時 "
    rSql = rSql & "     , ? AS サーバー名 "
    Call rParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call rParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call rParameterList.AddVarchar(apstrServerName, 20) 'サーバー名, varchar(20)
    rSql = rSql & "     , 出荷確定1.企業CD "
    rSql = rSql & "     , 出荷確定1.仕入先CD "
    rSql = rSql & "     , 出荷確定1.店舗CD "
    rSql = rSql & "     , 出荷確定1.出荷日 AS 納品日 "
    rSql = rSql & "     , IsNull(出荷確定1.発注書兼納品書番号, 0) AS 発注書兼納品書番号 "
    rSql = rSql & "     , IsNull(CASE WHEN  ISNUMERIC(出荷確定1.備考) = 1 AND LEN(出荷確定1.備考) <= 12 AND 出荷確定1.備考 >= '0' THEN 出荷確定1.備考 ELSE '' END, '') AS 備考 "
    rSql = rSql & "     , 3 AS 作成元区分 "

    If vMode = P_CON_GET_MEISAI_SQL Then

        rSql = rSql & "     , COUNT(出荷確定1.行番号) AS 明細行数 "
        rSql = rSql & "     , SUM(出荷確定1.合計金額元) AS 合計金額 "
        rSql = rSql & "     , 1 AS 発注未締ﾌﾗｸﾞ "
        rSql = rSql & "     , 0 AS 出力指定ﾌﾗｸﾞ "
    Else
        rSql = rSql & "     , IsNull(出荷確定1.発注日, '') AS 発注日 "
        rSql = rSql & "     , 出荷確定1.発注者 "
        rSql = rSql & "     , CASE WHEN IsNull(出荷確定1.発注書兼納品書番号, 0) = 0 "
        rSql = rSql & "           THEN "
        rSql = rSql & "             CASE WHEN IsNumeric(出荷確定1.備考) = 1 AND LEN(出荷確定1.備考) <= 12 AND 出荷確定1.備考 >= '0'  "
        rSql = rSql & "             THEN CONVERT(decimal,出荷確定1.備考) "
        rSql = rSql & "             ELSE 0 "
        rSql = rSql & "             END "
        rSql = rSql & "           ELSE IsNull(出荷確定1.発注書兼納品書番号, 0) "
        rSql = rSql & "            END AS 連番No "
        rSql = rSql & "     , 出荷確定1.企業食材CD "
        rSql = rSql & "     , 出荷確定1.実施日 "
        rSql = rSql & "     , 出荷確定1.発注数量 "
        rSql = rSql & "     , 出荷確定1.出荷数量 "
        rSql = rSql & "     , 出荷確定1.店舗売上単価 AS 店舗売価 "
        rSql = rSql & "     , 出荷確定1.発注金額 "
        rSql = rSql & "     , 出荷確定1.提供時間CD "
        rSql = rSql & "     , 出荷確定1.食種名 "
        rSql = rSql & "     , 出荷確定1.料理名 "
        rSql = rSql & "     , 出荷確定1.摘要文言 AS 業者指示 "
        rSql = rSql & "     , 出荷確定1.企業伝票番号 "
        rSql = rSql & "     , 出荷確定1.行番号 "
        rSql = rSql & "     , 出荷確定1.消費税率区分 "
        rSql = rSql & "     , 出荷確定1.消費税区分 "
    End If

    rSql = rSql & "   FROM ( SELECT "
    '明細用Select句
    rSql = rSql & "         S_売上伝票HF.企業CD "
    rSql = rSql & "         , S_売上伝票HF.仕入先CD "
    rSql = rSql & "         , S_売上伝票HF.店舗CD "
    rSql = rSql & "         , IsNull(S_売上伝票HF.発注日, '') AS 発注日 "
    rSql = rSql & "         , S_売上伝票HF.出荷日 "
    rSql = rSql & "         , IsNull(S_売上伝票ｻﾌﾞMF.発注書兼納品書番号, 0) AS 発注書兼納品書番号 "
    rSql = rSql & "         , S_売上伝票MF.行番号 "
    rSql = rSql & "         , S_売上伝票MF.店舗売上金額 "
    rSql = rSql & " 		, CASE "
    rSql = rSql & " 			WHEN S_仕入伝票HF.企業伝票番号 IS NULL "
    rSql = rSql & " 			THEN IsNull(S_売上伝票HF.備考, '') "
    rSql = rSql & " 			ELSE CASE "
    rSql = rSql & " 			     WHEN ISNULL(S_売上伝票HF.備考, '') = '' "
    rSql = rSql & " 			     THEN IsNull(S_仕入伝票HF.備考, ISNULL( S_ﾄｰﾎｰ発注伝票付加情報HF.伝票備考, '')) "
    rSql = rSql & " 			     ELSE ISNULL(S_売上伝票HF.備考, '') "
    rSql = rSql & " 			     END "
    rSql = rSql & " 			END AS 備考 "
    rSql = rSql & "         , CASE WHEN S_売上伝票HF.伝票区分=1 THEN S_売上伝票MF.店舗売上金額 * -1 ELSE S_売上伝票MF.店舗売上金額 END AS 合計金額元 "

    '帳票用Select句
    rSql = rSql & "         , S_売上伝票MF.企業食材CD "
    rSql = rSql & "         , ISNULL(S_売上伝票ｻﾌﾞMF.実施日,'') AS 実施日 "
    rSql = rSql & "         , S_売上伝票MF.売上数量 "
    rSql = rSql & "         , S_売上伝票MF.店舗売上単価 "
    rSql = rSql & "         , ISNULL(S_売上伝票ｻﾌﾞMF.提供時間CD,0) AS 提供時間CD "
    rSql = rSql & "         , ISNULL(S_売上伝票ｻﾌﾞMF.食種名,'') AS 食種名 "
    rSql = rSql & "         , ISNULL(S_売上伝票ｻﾌﾞMF.料理名,'') AS 料理名 "
    rSql = rSql & "         , ISNULL(S_売上伝票MF.摘要文言,'') AS 摘要文言 "
    rSql = rSql & "         , S_売上伝票HF.企業伝票番号 "
    rSql = rSql & "         , ISNULL(S_売上伝票ｻﾌﾞMF.発注者,'') AS 発注者 "
    rSql = rSql & "         , CASE WHEN S_入出荷予定伝票HF.伝票区分=1 THEN ISNULL(S_入出荷予定伝票MF.発注数量,0) * -1 ELSE ISNULL(S_入出荷予定伝票MF.発注数量,0) END AS 発注数量 "
    rSql = rSql & "         , CASE WHEN S_売上伝票HF.伝票区分=1 THEN S_売上伝票MF.店舗売上金額 * -1 ELSE S_売上伝票MF.店舗売上金額 END AS 発注金額 "
    rSql = rSql & "         , CASE WHEN S_売上伝票HF.伝票区分=1 THEN S_売上伝票MF.出荷数量 * -1 ELSE S_売上伝票MF.出荷数量 END AS 出荷数量 "
    rSql = rSql & "         , S_売上伝票MF.消費税率区分 "
    rSql = rSql & "         , S_売上伝票MF.消費税区分 "

    rSql = rSql & "       FROM S_売上伝票HF WITH(NOLOCK) "
    rSql = rSql & "         LEFT JOIN S_売上伝票MF WITH(NOLOCK) "
    rSql = rSql & "           ON S_売上伝票HF.企業CD = S_売上伝票MF.企業CD "
    rSql = rSql & "           AND S_売上伝票HF.企業伝票番号 = S_売上伝票MF.企業伝票番号 "
    rSql = rSql & "         LEFT JOIN S_売上伝票ｻﾌﾞMF WITH(NOLOCK) "
    rSql = rSql & "           ON S_売上伝票MF.企業CD = S_売上伝票ｻﾌﾞMF.企業CD "
    rSql = rSql & "           AND S_売上伝票MF.企業伝票番号 = S_売上伝票ｻﾌﾞMF.企業伝票番号 "
    rSql = rSql & "           AND S_売上伝票MF.行番号 = S_売上伝票ｻﾌﾞMF.行番号 "
    rSql = rSql & "         LEFT JOIN M_仕入先 WITH(NOLOCK) "
    rSql = rSql & "           ON S_売上伝票HF.仕入先CD = M_仕入先.仕入先CD "
    rSql = rSql & "         LEFT JOIN M_仕入先営業所 WITH(NOLOCK) "
    rSql = rSql & "           ON S_売上伝票HF.仕入先CD = M_仕入先営業所.仕入先CD "
    rSql = rSql & "           AND S_売上伝票HF.仕入先営業所CD = M_仕入先営業所.営業所CD "
    rSql = rSql & "         LEFT JOIN M_発注ｺﾝﾄﾛｰﾙ WITH(NOLOCK) "
    rSql = rSql & "           ON S_売上伝票HF.企業CD = M_発注ｺﾝﾄﾛｰﾙ.企業CD "
    rSql = rSql & "         LEFT JOIN S_仕入伝票HF "
    rSql = rSql & "             ON S_売上伝票HF.企業CD = S_仕入伝票HF.企業CD "
    rSql = rSql & "             AND S_売上伝票HF.企業伝票番号 = S_仕入伝票HF.企業伝票番号 "
    rSql = rSql & "         LEFT JOIN S_ﾄｰﾎｰ発注伝票付加情報HF WITH(NOLOCK) "
    rSql = rSql & "           ON S_売上伝票HF.企業CD = S_ﾄｰﾎｰ発注伝票付加情報HF.企業CD "
    rSql = rSql & "           AND S_売上伝票HF.企業伝票番号 = S_ﾄｰﾎｰ発注伝票付加情報HF.企業伝票番号 "
    rSql = rSql & "         LEFT JOIN S_入出荷予定伝票HF WITH(NOLOCK) "
    rSql = rSql & "            ON S_売上伝票HF.企業CD = S_入出荷予定伝票HF.企業CD "
    rSql = rSql & "           AND S_売上伝票HF.企業伝票番号 = S_入出荷予定伝票HF.企業伝票番号 "
    rSql = rSql & "         LEFT JOIN S_入出荷予定伝票MF WITH(NOLOCK) "
    rSql = rSql & "           ON S_売上伝票MF.企業CD = S_入出荷予定伝票MF.企業CD "
    rSql = rSql & "           AND S_売上伝票MF.企業伝票番号 = S_入出荷予定伝票MF.企業伝票番号 "
    rSql = rSql & "           AND S_売上伝票MF.行番号 = S_入出荷予定伝票MF.行番号 "

    rSql = rSql & "       WHERE 1 = 1"
    rSql = rSql & "         AND M_発注ｺﾝﾄﾛｰﾙ.ｿﾌﾒﾘ使用ﾌﾗｸﾞ = 1 "
    '検索条件WHERE句作成
    Call asCreateSearchJyoken(P_CON_AFTER_SHUKKA1, rSql, rParameterList)
    If apstrWkComType = CON_SIIRE AND Not(apblnEigyoshoResultFlg) Then
        If aplngLogonEigyoshoCd = 0 Then
            rSql = rSql & " AND M_仕入先.発注区分 < 3 "
        Else
            rSql = rSql & " AND M_仕入先営業所.発注区分 < 3 "
        End If
    Else
        rSql = rSql & " AND CASE "
        rSql = rSql & "   WHEN S_売上伝票HF.仕入先営業所CD = 0 "
        rSql = rSql & "   THEN M_仕入先.発注区分 "
        rSql = rSql & "   ELSE M_仕入先営業所.発注区分 "
        rSql = rSql & "   END < 3 "
    End If
    rSql = rSql & "     ) 出荷確定1 "

    If vMode = P_CON_GET_MEISAI_SQL Then
        rSql = rSql & "   GROUP BY "
        rSql = rSql & "     出荷確定1.企業CD "
        rSql = rSql & "     , 出荷確定1.仕入先CD "
        rSql = rSql & "     , 出荷確定1.店舗CD "
        rSql = rSql & "     , 出荷確定1.出荷日 "
        rSql = rSql & "     , 出荷確定1.発注書兼納品書番号 "
        rSql = rSql & "     , IsNull(CASE WHEN  ISNUMERIC(出荷確定1.備考) = 1 AND LEN(出荷確定1.備考) <= 12 AND 出荷確定1.備考 >= '0' THEN 出荷確定1.備考 ELSE '' END, '') "

    End If
    rSql = rSql & " ) "

    '---------------------------------------------
    '出荷確定データ2
    '---------------------------------------------
    rSql = rSql & " UNION "
    rSql = rSql & " ( SELECT "
    rSql = rSql & "     ? AS SESSIONID "
    rSql = rSql & "     , ? AS 作成日時 "
    rSql = rSql & "     , ? AS サーバー名 "
    Call rParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call rParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call rParameterList.AddVarchar(apstrServerName, 20) 'サーバー名, varchar(20)
    rSql = rSql & "   , 出荷確定2.企業CD "
    rSql = rSql & "   , 出荷確定2.仕入先CD "
    rSql = rSql & "   , 出荷確定2.店舗CD "
    rSql = rSql & "   , 出荷確定2.仕入日 AS 納品日 "
    rSql = rSql & "   , IsNull(出荷確定2.発注書兼納品書番号, 0) AS 発注書兼納品書番号 "
    rSql = rSql & "   , IsNull(CASE WHEN  ISNUMERIC(出荷確定2.備考) = 1 AND LEN(出荷確定2.備考) <= 12 AND 出荷確定2.備考 >= '0' THEN 出荷確定2.備考 ELSE '' END, '') AS 備考 "
    rSql = rSql & "   , 4 AS 作成元区分 "

    If vMode = P_CON_GET_MEISAI_SQL Then
        rSql = rSql & "   , COUNT(出荷確定2.行番号) AS 明細行数 "
        rSql = rSql & "   , SUM(出荷確定2.合計金額元) AS 合計金額 "
        rSql = rSql & "   , 1 AS 発注未締ﾌﾗｸﾞ "
        rSql = rSql & "   , 0 AS 出力指定ﾌﾗｸﾞ "
    Else
        rSql = rSql & "   , IsNull(出荷確定2.発注日, '') AS 発注日 "
        rSql = rSql & "     , 出荷確定2.発注者 "
        rSql = rSql & "     , IsNull(出荷確定2.発注書兼納品書番号, 0) AS 連番No "
        rSql = rSql & "     , 出荷確定2.企業食材CD "
        rSql = rSql & "     , 出荷確定2.実施日 "
        rSql = rSql & "     , 出荷確定2.発注数量 "
        rSql = rSql & "     , 出荷確定2.出荷数量 "
        rSql = rSql & "     , 出荷確定2.店舗仕入単価 AS 店舗売価 "
        rSql = rSql & "     , 出荷確定2.発注金額 "
        rSql = rSql & "     , 出荷確定2.提供時間CD "
        rSql = rSql & "     , 出荷確定2.食種名 "
        rSql = rSql & "     , 出荷確定2.料理名 "
        rSql = rSql & "     , 出荷確定2.摘要文言 AS 業者指示 "
        rSql = rSql & "     , 出荷確定2.企業伝票番号 "
        rSql = rSql & "     , 出荷確定2.行番号 "
        rSql = rSql & "     , 出荷確定2.消費税率区分 "
        rSql = rSql & "     , 出荷確定2.消費税区分 "
    End If

    rSql = rSql & " FROM ( SELECT "

    '明細用Select句
    rSql = rSql & "       S_入出荷予定伝票HF.企業CD "
    rSql = rSql & "       , S_入出荷予定伝票HF.仕入先CD "
    rSql = rSql & "       , S_入出荷予定伝票HF.店舗CD "
    rSql = rSql & "       , IsNull(S_入出荷予定伝票HF.発注日, '') AS 発注日 "
    rSql = rSql & "       , S_入出荷予定伝票HF.仕入日 "
    rSql = rSql & "       , IsNull(S_入出荷予定伝票ｻﾌﾞMF.発注書兼納品書番号, 0) AS 発注書兼納品書番号 "
    rSql = rSql & "       , S_入出荷予定伝票MF.行番号 "
    rSql = rSql & "       , S_入出荷予定伝票MF.店舗仕入金額 "
    rSql = rSql & "       , '' AS 備考 "
    rSql = rSql & "       , CASE WHEN S_入出荷予定伝票HF.伝票区分 = 1 THEN S_入出荷予定伝票MF.店舗仕入金額 * - 1 ELSE S_入出荷予定伝票MF.店舗仕入金額 END AS 合計金額元 "
    rSql = rSql & "       , S_入出荷予定伝票HF.伝票区分 "

    '帳票用Select句
    rSql = rSql & "         , S_入出荷予定伝票MF.企業食材CD "
    rSql = rSql & "         , ISNULL(S_入出荷予定伝票ｻﾌﾞMF.実施日, '') AS 実施日 "
    rSql = rSql & "         , 0 AS 出荷数量 "
    rSql = rSql & "         , S_入出荷予定伝票MF.店舗仕入単価 "
    rSql = rSql & "         , ISNULL(S_入出荷予定伝票ｻﾌﾞMF.提供時間CD,0) AS 提供時間CD "
    rSql = rSql & "         , ISNULL(S_入出荷予定伝票ｻﾌﾞMF.食種名, '') AS 食種名 "
    rSql = rSql & "         , ISNULL(S_入出荷予定伝票ｻﾌﾞMF.料理名, '') AS 料理名 "
    rSql = rSql & "         , ISNULL(S_入出荷予定伝票MF.摘要文言, '') AS 摘要文言 "
    rSql = rSql & "         , S_入出荷予定伝票MF.企業伝票番号 "
    rSql = rSql & "         , ISNULL(S_入出荷予定伝票ｻﾌﾞMF.発注者, '') AS 発注者 "
    rSql = rSql & "         , CASE WHEN S_入出荷予定伝票HF.伝票区分 = 1 THEN S_入出荷予定伝票MF.発注数量 * -1 ELSE S_入出荷予定伝票MF.発注数量 END AS 発注数量 "
    rSql = rSql & "         , CASE WHEN S_入出荷予定伝票HF.伝票区分 = 1 THEN S_入出荷予定伝票MF.店舗仕入金額 * -1 ELSE S_入出荷予定伝票MF.店舗仕入金額 END AS 発注金額 "
    rSql = rSql & "         , S_入出荷予定伝票MF.消費税率区分 "
    rSql = rSql & "         , S_入出荷予定伝票MF.消費税区分 "

    rSql = rSql & "     FROM S_入出荷予定伝票HF  WITH(NOLOCK) "
    rSql = rSql & "       LEFT JOIN S_入出荷予定伝票MF WITH(NOLOCK) "
    rSql = rSql & "         ON S_入出荷予定伝票HF.企業CD = S_入出荷予定伝票MF.企業CD "
    rSql = rSql & "         AND S_入出荷予定伝票HF.企業伝票番号 = S_入出荷予定伝票MF.企業伝票番号 "
    rSql = rSql & "       LEFT JOIN S_入出荷予定伝票ｻﾌﾞMF WITH(NOLOCK)"
    rSql = rSql & "         ON S_入出荷予定伝票MF.企業CD = S_入出荷予定伝票ｻﾌﾞMF.企業CD "
    rSql = rSql & "         AND S_入出荷予定伝票MF.企業伝票番号 = S_入出荷予定伝票ｻﾌﾞMF.企業伝票番号 "
    rSql = rSql & "         AND S_入出荷予定伝票MF.行番号 = S_入出荷予定伝票ｻﾌﾞMF.行番号 "
    rSql = rSql & "       LEFT JOIN M_仕入先 WITH(NOLOCK) "
    rSql = rSql & "         ON S_入出荷予定伝票HF.仕入先CD = M_仕入先.仕入先CD "
    rSql = rSql & "       LEFT JOIN M_仕入先営業所 WITH(NOLOCK) "
    rSql = rSql & "         ON S_入出荷予定伝票HF.仕入先CD = M_仕入先営業所.仕入先CD "
    rSql = rSql & "         AND S_入出荷予定伝票HF.仕入先営業所CD = M_仕入先営業所.営業所CD "
    rSql = rSql & "       LEFT JOIN M_発注ｺﾝﾄﾛｰﾙ WITH(NOLOCK) "
    rSql = rSql & "         ON S_入出荷予定伝票HF.企業CD = M_発注ｺﾝﾄﾛｰﾙ.企業CD "
    rSql = rSql & "     WHERE "
    rSql = rSql & "       S_入出荷予定伝票HF.出荷確定フラグ = 1 "
    rSql = rSql & "         AND M_発注ｺﾝﾄﾛｰﾙ.ｿﾌﾒﾘ使用ﾌﾗｸﾞ = 1 "


    '検索条件WHERE句作成
    Call asCreateSearchJyoken(P_CON_AFTER_SHUKKA2, rSql, rParameterList)

    If apstrWkComType = CON_SIIRE AND Not(apblnEigyoshoResultFlg) Then
        If aplngLogonEigyoshoCd = 0 Then
            rSql = rSql & " AND M_仕入先.発注区分 > 2 "
        Else
            rSql = rSql & " AND M_仕入先営業所.発注区分 > 2 "
        End If
    Else
        rSql = rSql & " AND CASE "
        rSql = rSql & "   WHEN S_入出荷予定伝票HF.仕入先営業所CD = 0 "
        rSql = rSql & "   THEN M_仕入先.発注区分 "
        rSql = rSql & "   ELSE M_仕入先営業所.発注区分 "
        rSql = rSql & "   END > 2 "
    End If

    rSql = rSql & "   ) 出荷確定2 "
    
    If apstrBikouFrom <> "" And apstrBikouFrom <> "0" Then               '備考が検索条件にあった場合、出荷確定2データは出力しない
        rSql = rSql & " WHERE 1 = 0 "
    End If


    If vMode = P_CON_GET_MEISAI_SQL Then
        rSql = rSql & " GROUP BY "
        rSql = rSql & "   出荷確定2.企業CD "
        rSql = rSql & "   , 出荷確定2.仕入先CD "
        rSql = rSql & "   , 出荷確定2.店舗CD "
        rSql = rSql & "   , 出荷確定2.仕入日 "
        rSql = rSql & "   , 出荷確定2.発注書兼納品書番号 "
        rSql = rSql & "   , IsNull(CASE WHEN  ISNUMERIC(出荷確定2.備考) = 1 AND LEN(出荷確定2.備考) <= 12 AND 出荷確定2.備考 >= '0' THEN 出荷確定2.備考 ELSE '' END, '') "
    End If
    rSql = rSql & " ) "

End Sub

Sub asCreateSearchJyoken(ByVal vMode, ByRef rSql, ByRef rParameterList)
'************************************************************************
'*  関数名      : Function asCreateSearchJyoken
'*  機能概要    : 検索条件のWhere句SQLを作成する
'*  引数        : ByVal vMode             :   対象テーブルモード
'*  　　        : ByRef rSql              :   作成したSQL文
'*  　　        : ByRef rParameterList    :   パラメータリスト
'*  備考        :
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
'*			    : Rev 23.5.11 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'************************************************************************
    Dim xArray
    Dim xIdx
    Dim xCommonTableName
    Dim xHacchusNouhinNoTableName
    Dim xBikouTableName
    Dim xNouhinDay
    Dim xEigyousho

    Select Case vMode
    Case P_CON_BEFORE_SHIME
        xCommonTableName = "H_発注F"
        xHacchusNouhinNoTableName = "H_発注F"
        xBikouTableName = "H_発注F"
        xNouhinDay = "納品日"
        xEigyousho = "営業所CD"
    Case P_CON_BEFORE_SHUKKA
        xCommonTableName = "S_入出荷予定伝票HF"
        xHacchusNouhinNoTableName = "S_入出荷予定伝票ｻﾌﾞMF"
        xBikouTableName = "S_仕入伝票HF"
        xNouhinDay = "仕入日"
        xEigyousho = "仕入先営業所CD"
    Case P_CON_AFTER_SHUKKA1
        xCommonTableName = "S_売上伝票HF"
        xHacchusNouhinNoTableName = "S_売上伝票ｻﾌﾞMF"
        xBikouTableName = " S_売上伝票HF"
        xNouhinDay = "出荷日"
        xEigyousho = "仕入先営業所CD"
    Case P_CON_AFTER_SHUKKA2
        xCommonTableName = "S_入出荷予定伝票HF"
        xHacchusNouhinNoTableName = "S_入出荷予定伝票ｻﾌﾞMF"
        xBikouTableName = ""
        xNouhinDay = "仕入日"
        xEigyousho = "仕入先営業所CD"
    End Select

    If apstrWkComType = CON_SIIRE Then
        '納品日指定が単日指定の場合
        If aplngNouhinDayShitei = P_CON_DATE_SHITEI_SINGLE Then
            rSql = rSql & "   AND " & xCommonTableName & "." & xNouhinDay & " = ? "
            Call rParameterList.AddVarchar(apdateNouhinDayDateFrom, 19)     '納品日From, varchar(19)
        Else
            rSql = rSql & "   AND " & xCommonTableName & "." & xNouhinDay & " BETWEEN ? AND ? "
            Call rParameterList.AddVarchar(apdateNouhinDayDateFrom, 19)     '納品日From, varchar(19)
            Call rParameterList.AddVarchar(apdateNouhinDayDateTo, 19)       '納品日To, varchar(19)
        End If
    Else
        '仕入日指定が単日指定の場合
        If aplngShiireDayShitei = P_CON_DATE_SHITEI_SINGLE Then
            rSql = rSql & "   AND " & xCommonTableName & "." & xNouhinDay & "= ? "
            Call rParameterList.AddVarchar(apdateShiireDayDateFrom, 19)     '仕入日From, varchar(19)
        Else
            rSql = rSql & "   AND " & xCommonTableName & "." & xNouhinDay & " BETWEEN ? AND ? "
            Call rParameterList.AddVarchar(apdateShiireDayDateFrom, 19)     '仕入日From, varchar(19)
            Call rParameterList.AddVarchar(apdateShiireDayDateTo, 19)       '仕入日To, varchar(19)
        End If
    End If
    '発注納品No.(ラジオボタン)が値指定の場合
    If aplngHachuNouhinNoMethod = G_CON_SHITEI_METHOD_VALUE Then
        If apstrHachuNouhinNoFrom <> "" Then
            rSql = rSql & "   AND " & xHacchusNouhinNoTableName & ".発注書兼納品書番号 = ? "
            Call rParameterList.AddVarchar(apstrHachuNouhinNoFrom, 12)    '発注書兼納品書No., varchar(12)
        End If
    Else
        If apstrHachuNouhinNo <> "" Then
            xArray = Split(apstrHachuNouhinNo, vbLf)
            rSql = rSql & " AND  " & xHacchusNouhinNoTableName & ".発注書兼納品書番号 IN ("
            For xIdx = 0 To UBound(xArray)
                If xIdx > 0 Then
                    rSql = rSql & ", ?"
                Else
                    rSql = rSql & "?"
                End If
                Call rParameterList.AddVarchar(Trim(xArray(xIdx)), 12)    '発注書兼納品書No., varchar(12)
            Next
            rSql = rSql & ")"
        End If
    End If    
    If apstrWkComType = CON_SIIRE Then
        rSql = rSql & " AND " & xCommonTableName & ".仕入先CD = ? "
        Call rParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)        '仕入先コード, numeric(8, 0)
        If Not(apblnEigyoshoResultFlg) Then
            '営業所セレクトボックスが存在しない場合
            rSql = rSql & " AND " & xCommonTableName & "." & xEigyousho & " = ? "
            Call rParameterList.AddNumeric(aplngLogonEigyoshoCd, 4, 0)      'ログオン営業所コード, numeric(4, 0)
        ElseIf apstrSelectEigyoshoCode <> "9999" Then
            '「全ての営業所」以外を選択した場合
            rSql = rSql & " AND " & xCommonTableName & "." & xEigyousho & " = ? "
            Call rParameterList.AddNumeric(apstrSelectEigyoshoCode, 4, 0)   '選択営業所コード, numeric(4, 0)
        End If
        '企業を選択した場合
        If apstrSelectKigyoCode <> "" And apstrSelectKigyoCode <> "0" Then
            rSql = rSql & " AND " & xCommonTableName & ".企業CD = ? "
            Call rParameterList.AddNumeric(apstrSelectKigyoCode, 8, 0)      '企業コード, numeric(8, 0)
        End If
        '店舗を選択した場合
        If apstrSelectTenpoCode <> "" And apstrSelectTenpoCode <> "0" Then
            rSql = rSql & " AND " & xCommonTableName & ".店舗CD = ? "
            Call rParameterList.AddNumeric(apstrSelectTenpoCode, 4, 0)      '店舗コード, numeric(4, 0)
        End If
    Else
        rSql = rSql & " AND " & xCommonTableName & ".企業CD = ? "
        Call rParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)             '企業コード, numeric(8, 0)
        If apstrSelectShiireCode <> "" And apstrSelectShiireCode <> "0" Then
            rSql = rSql & " AND " & xCommonTableName & ".仕入先CD = ? "
            Call rParameterList.AddNumeric(apstrSelectShiireCode, 8, 0)     '仕入先コード, numeric(8, 0)
        End If
        If Not apblnIsTenpo Then
            If apstrSelectTenpoCode <> "" And apstrSelectTenpoCode <> "0" Then
                rSql = rSql & " AND " & xCommonTableName & ".店舗CD = ? "
                Call rParameterList.AddNumeric(apstrSelectTenpoCode, 4, 0)  '店舗コード, numeric(4, 0)
            End If
        Else
            rSql = rSql & " AND " & xCommonTableName & ".店舗CD = ? "
            Call rParameterList.AddNumeric(aplngLogonTenpoCd, 4, 0)         '店舗コード, numeric(4, 0)
        End If
    End If
    '備考検索
    If vMode = P_CON_BEFORE_SHUKKA Or vMode = P_CON_AFTER_SHUKKA1 Then
        If apstrBikouFrom <> "" And apstrBikouFrom <> "0" Then
            rSql = rSql & " AND " & xBikouTableName & ".備考 LIKE ? "
            Select Case aplngBikouMethod
            Case G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH                   '部分一致
                Call rParameterList.AddVarchar("%" & apstrBikouFrom & "%", 14)   '備考, varchar(12 + 2)
            Case G_CON_NAME_SHITEI_METHOD_EXACT_MATCH                    '完全一致
                Call rParameterList.AddVarchar(apstrBikouFrom, 12)               '備考, varchar(12)
            Case G_CON_NAME_SHITEI_METHOD_FORWARD_MATCH                  '前方一致
                Call rParameterList.AddVarchar(apstrBikouFrom & "%", 13)         '備考, varchar(12 + 1)
            Case G_CON_NAME_SHITEI_METHOD_BACKWARD_MATCH                 '後方一致
                Call rParameterList.AddVarchar("%" & apstrBikouFrom, 13)         '備考, varchar(12 + 1)
            End Select
        End If
    End If
End Sub

Sub asCreateHacchuNouhinSqlByWorkTable(ByRef rSql, ByRef rParameterList)
'************************************************************************
'*  関数名      : Function asCreateHacchuNouhinSqlByWorkTable
'*  機能概要    : SVJ_発注書兼納品書取得のSQLを作成する
'*  引数        : ByRef rSql              :   作成したSQL文
'*  　　        : ByRef rParameterList    :   パラメータリスト
'*  備考        :
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
'*              : Rev 17.3.1  No.16_090 発注書兼納品書　項目追加 by 藤本
'*              : Rev 18.2.8 【保守対応】複数の発注者が存在する場合の伝票不具合修正（help-1711） by 末永
'*			    : Rev 19.7.9    軽減税率対応(s-57)のため処理を追加 by 小川
'************************************************************************
    Dim xArray
    Dim xIdx

    '---------------------------------------------
    '発注未締データ
    '---------------------------------------------
    rSql = rSql & "     ( "
    rSql = rSql & "       SELECT "
    rSql = rSql & "         明細一覧1.SESSIONID "
    rSql = rSql & "         , 明細一覧1.作成日時 "
    rSql = rSql & "         , 明細一覧1.サーバー名 "
    rSql = rSql & "         , H_発注F.企業CD "
    rSql = rSql & "         , H_発注F.仕入先CD "
    rSql = rSql & "         , H_発注F.店舗CD "
    rSql = rSql & "         , H_発注F.発注日 "
    rSql = rSql & "         , H_発注F.納品日 "
    rSql = rSql & "         , ISNULL(H_発注F.発注書兼納品書番号, 0) AS 連番No "
    rSql = rSql & "         , ISNULL(H_発注F.発注書兼納品書番号, 0) AS 発注書兼納品書番号 "
    rSql = rSql & "         , '' AS 備考 "
    rSql = rSql & "         , ISNULL(発注未締_発注者.発注者, '') AS 発注者 "
    rSql = rSql & "         , H_発注F.企業食材CD "
    rSql = rSql & "         , ISNULL(H_発注F.実施日, '') AS 実施日 "
    rSql = rSql & "         , H_発注F.発注数量 "
    rSql = rSql & "         , 0 AS 出荷数量 "
    rSql = rSql & "         , H_発注F.発注金額 / H_発注F.発注数量 AS 店舗売価 "
    rSql = rSql & "         , H_発注F.発注金額 "
    rSql = rSql & "         , ISNULL(H_発注F.提供時間CD, 0) AS 提供時間CD "
    rSql = rSql & "         , ISNULL(H_発注F.食種名, '') AS 食種名 "
    rSql = rSql & "         , ISNULL(H_発注F.料理名, '') AS 料理名 "
    rSql = rSql & "         , ISNULL(H_発注F.摘要文言, '') AS 業者指示 "
    rSql = rSql & "         , 0 AS 企業伝票番号 "
    rSql = rSql & "         , 0 AS 行番号 "
    rSql = rSql & "         , 0 AS 消費税率区分 "
    rSql = rSql & "         , 0 AS 消費税区分 "
    rSql = rSql & "         , 明細一覧1.作成元区分 "
    rSql = rSql & "       FROM "
    rSql = rSql & "         ( "
    rSql = rSql & "           SELECT "
    rSql = rSql & "             * "
    rSql = rSql & "           FROM WJ_発注書兼納品書一覧 WITH(NOLOCK) "
    rSql = rSql & "           WHERE "
    rSql = rSql & "                 SESSIONID = ? "
    rSql = rSql & "             AND 作成日時 = ? "
    rSql = rSql & "             AND サーバー名 = ? "
    Call rParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call rParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call rParameterList.AddVarchar(apstrServerName, 20) 'サーバー名, varchar(20)
    rSql = rSql & "             AND 出力指定ﾌﾗｸﾞ = 1 "
    rSql = rSql & "             AND 作成元区分 = 1 "
    rSql = rSql & "         ) 明細一覧1 "
    rSql = rSql & "         LEFT JOIN H_発注F WITH(NOLOCK) "
    rSql = rSql & "           ON 明細一覧1.企業CD = H_発注F.企業CD "
    rSql = rSql & "           AND 明細一覧1.店舗CD = H_発注F.店舗CD "
    rSql = rSql & "           AND 明細一覧1.仕入先CD = H_発注F.仕入先CD "
    rSql = rSql & "           AND 明細一覧1.納品日 = H_発注F.納品日 "
    rSql = rSql & "           AND 明細一覧1.発注書兼納品書番号 = ISNULL(H_発注F.発注書兼納品書番号,0) "
    rSql = rSql & "           AND H_発注F.発注締ﾌﾗｸﾞ = 0 "
    rSql = rSql & "           AND H_発注F.発注数量 <> 0 "
    rSql = rSql & "       LEFT JOIN ( SELECT "
    rSql = rSql & "               H_発注F.発注者 "
    rSql = rSql & "             , H_発注F.企業CD "
    rSql = rSql & "             , H_発注F.仕入先CD "
    rSql = rSql & "             , H_発注F.店舗CD "
    rSql = rSql & "             , H_発注F.納品日 "
    rSql = rSql & "             , ISNULL(H_発注F.発注書兼納品書番号, 0) AS 発注書兼納品書番号 "
    rSql = rSql & "       FROM H_発注F WITH(NOLOCK) "
    rSql = rSql & "       WHERE H_発注F.発注締ﾌﾗｸﾞ = 0 "
    rSql = rSql & "         AND H_発注F.発注数量 <> 0 "
    rSql = rSql & "         AND NOT EXISTS ( "
    rSql = rSql & "             SELECT 'X' FROM H_発注F 発注未締_先頭 "
    rSql = rSql & "              WHERE 発注未締_先頭.企業CD = H_発注F.企業CD "
    rSql = rSql & "              AND 発注未締_先頭.仕入先CD = H_発注F.仕入先CD "
    rSql = rSql & "              AND 発注未締_先頭.店舗CD = H_発注F.店舗CD "
    rSql = rSql & "              AND 発注未締_先頭.発注書兼納品書番号 = ISNULL(H_発注F.発注書兼納品書番号, 0) "
    rSql = rSql & "              AND 発注未締_先頭.納品日 = H_発注F.納品日 "
    rSql = rSql & "              AND 発注未締_先頭.発注締ﾌﾗｸﾞ = 0 "
    rSql = rSql & "              AND 発注未締_先頭.発注数量 <> 0 "
    rSql = rSql & "              AND 発注未締_先頭.ID < H_発注F.ID ) "
    rSql = rSql & "       ) 発注未締_発注者 "
    rSql = rSql & "         ON 明細一覧1.企業CD = 発注未締_発注者.企業CD "
    rSql = rSql & "          AND 明細一覧1.店舗CD = 発注未締_発注者.店舗CD "
    rSql = rSql & "          AND 明細一覧1.仕入先CD = 発注未締_発注者.仕入先CD "
    rSql = rSql & "          AND 明細一覧1.納品日 = 発注未締_発注者.納品日 "
    rSql = rSql & "          AND 明細一覧1.発注書兼納品書番号 = 発注未締_発注者.発注書兼納品書番号 "
    rSql = rSql & "     ) "

    '---------------------------------------------
    '発注締済データ
    '---------------------------------------------

    rSql = rSql & "    UNION ( "
    rSql = rSql & "       SELECT "
    rSql = rSql & "         明細一覧2.SESSIONID "
    rSql = rSql & "         , 明細一覧2.作成日時 "
    rSql = rSql & "         , 明細一覧2.サーバー名 "
    rSql = rSql & "         , 出荷未確定明細.企業CD "
    rSql = rSql & "         , 出荷未確定明細.仕入先CD "
    rSql = rSql & "         , 出荷未確定明細.店舗CD "
    rSql = rSql & "         , 出荷未確定明細.発注日 "
    rSql = rSql & "         , 出荷未確定明細.納品日 "
    rSql = rSql & "         , 出荷未確定明細.連番No "
    rSql = rSql & "         , 出荷未確定明細.発注書兼納品書番号 "
    rSql = rSql & "         , 出荷未確定明細.備考 "
    rSql = rSql & "         , 出荷未確定明細.発注者 "
    rSql = rSql & "         , 出荷未確定明細.企業食材CD "
    rSql = rSql & "         , 出荷未確定明細.実施日 "
    rSql = rSql & "         , 出荷未確定明細.発注数量 "
    rSql = rSql & "         , 出荷未確定明細.出荷数量 "
    rSql = rSql & "         , 出荷未確定明細.店舗売価 "
    rSql = rSql & "         , 出荷未確定明細.発注金額 "
    rSql = rSql & "         , 出荷未確定明細.提供時間CD "
    rSql = rSql & "         , 出荷未確定明細.食種名 "
    rSql = rSql & "         , 出荷未確定明細.料理名 "
    rSql = rSql & "         , 出荷未確定明細.業者指示 "
    rSql = rSql & "         , 出荷未確定明細.企業伝票番号 "
    rSql = rSql & "         , 出荷未確定明細.行番号 "
    rSql = rSql & "         , 出荷未確定明細.消費税率区分 "
    rSql = rSql & "         , 出荷未確定明細.消費税区分 "
    rSql = rSql & "         , 明細一覧2.作成元区分 "
    rSql = rSql & "       FROM ( "
    rSql = rSql & "           SELECT "
    rSql = rSql & "             * "
    rSql = rSql & "           FROM WJ_発注書兼納品書一覧 WITH(NOLOCK) "
    rSql = rSql & "           WHERE "
    rSql = rSql & "                 SESSIONID = ? "
    rSql = rSql & "             AND 作成日時 = ? "
    rSql = rSql & "             AND サーバー名 = ? "
    Call rParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call rParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call rParameterList.AddVarchar(apstrServerName, 20) 'サーバー名, varchar(20)
    rSql = rSql & "             AND 出力指定ﾌﾗｸﾞ = 1 "
    rSql = rSql & "             AND 作成元区分 = 2 "
    rSql = rSql & "         ) 明細一覧2 "
    rSql = rSql & "         LEFT JOIN ( "
    rSql = rSql & "           SELECT "
    rSql = rSql & "             S_入出荷予定伝票HF.企業CD "
    rSql = rSql & "             , S_入出荷予定伝票HF.仕入先CD "
    rSql = rSql & "             , S_入出荷予定伝票HF.店舗CD "
    rSql = rSql & "             , S_入出荷予定伝票HF.発注日 "
    rSql = rSql & "             , S_入出荷予定伝票HF.仕入日 AS 納品日 "

    rSql = rSql & "             , CASE WHEN IsNull(S_入出荷予定伝票ｻﾌﾞMF.発注書兼納品書番号, 0) = 0 "
    rSql = rSql & "             THEN "
    rSql = rSql & "                 CASE WHEN IsNumeric(S_仕入伝票HF.備考) = 1 AND LEN(S_仕入伝票HF.備考) <= 12 AND S_仕入伝票HF.備考 >= '0' "
    rSql = rSql & "                 THEN CONVERT(decimal,S_仕入伝票HF.備考) "
    rSql = rSql & "                 ELSE 0 "
    rSql = rSql & "                 END "
    rSql = rSql & "             ELSE IsNull(S_入出荷予定伝票ｻﾌﾞMF.発注書兼納品書番号, 0) "
    rSql = rSql & "             END AS 連番No "

    rSql = rSql & "             , ISNULL(S_入出荷予定伝票ｻﾌﾞMF.発注書兼納品書番号, 0) AS 発注書兼納品書番号 "
    rSql = rSql & "             , IsNull(CASE WHEN  ISNUMERIC(ISNULL(S_仕入伝票HF.備考,S_ﾄｰﾎｰ発注伝票付加情報HF.伝票備考)) = 1 AND LEN(ISNULL(S_仕入伝票HF.備考,S_ﾄｰﾎｰ発注伝票付加情報HF.伝票備考)) <= 12 AND ISNULL(S_仕入伝票HF.備考,S_ﾄｰﾎｰ発注伝票付加情報HF.伝票備考) >= '0' THEN ISNULL(S_仕入伝票HF.備考,S_ﾄｰﾎｰ発注伝票付加情報HF.伝票備考) ELSE '' END, '') AS 備考 "
    rSql = rSql & "             , ISNULL(S_入出荷予定伝票ｻﾌﾞMF.発注者, '') AS 発注者 "
    rSql = rSql & "             , S_入出荷予定伝票MF.企業食材CD "
    rSql = rSql & "             , ISNULL(S_入出荷予定伝票ｻﾌﾞMF.実施日, '') AS 実施日 "
    rSql = rSql & "             , 0 AS 出荷数量 "
    rSql = rSql & "             , CASE WHEN S_入出荷予定伝票HF.伝票区分 = 1 THEN S_入出荷予定伝票MF.発注数量 * -1 ELSE S_入出荷予定伝票MF.発注数量 END AS 発注数量 "
    rSql = rSql & "             , S_入出荷予定伝票MF.店舗仕入単価 AS 店舗売価 "
    rSql = rSql & "             , CASE WHEN S_入出荷予定伝票HF.伝票区分 = 1 THEN S_入出荷予定伝票MF.店舗仕入金額 * -1 ELSE S_入出荷予定伝票MF.店舗仕入金額 END AS 発注金額 "
    rSql = rSql & "             , ISNULL(S_入出荷予定伝票ｻﾌﾞMF.提供時間CD, 0) AS 提供時間CD "
    rSql = rSql & "             , ISNULL(S_入出荷予定伝票ｻﾌﾞMF.食種名, '') AS 食種名 "
    rSql = rSql & "             , ISNULL(S_入出荷予定伝票ｻﾌﾞMF.料理名, '') AS 料理名 "
    rSql = rSql & "             , ISNULL(S_入出荷予定伝票MF.摘要文言, '') AS 業者指示 "
    rSql = rSql & "             , S_入出荷予定伝票MF.企業伝票番号 "
    rSql = rSql & "             , S_入出荷予定伝票MF.行番号 "
    rSql = rSql & "             , S_入出荷予定伝票MF.消費税率区分 "
    rSql = rSql & "             , S_入出荷予定伝票MF.消費税区分 "
    rSql = rSql & "           FROM S_入出荷予定伝票HF WITH(NOLOCK) "
    rSql = rSql & "             LEFT JOIN S_入出荷予定伝票MF WITH(NOLOCK) "
    rSql = rSql & "               ON S_入出荷予定伝票HF.企業CD = S_入出荷予定伝票MF.企業CD "
    rSql = rSql & "               AND S_入出荷予定伝票HF.企業伝票番号 = S_入出荷予定伝票MF.企業伝票番号 "
    rSql = rSql & "             LEFT JOIN S_入出荷予定伝票ｻﾌﾞMF WITH(NOLOCK) "
    rSql = rSql & "               ON S_入出荷予定伝票MF.企業CD = S_入出荷予定伝票ｻﾌﾞMF.企業CD "
    rSql = rSql & "               AND S_入出荷予定伝票MF.企業伝票番号 = S_入出荷予定伝票ｻﾌﾞMF.企業伝票番号 "
    rSql = rSql & "               AND S_入出荷予定伝票MF.行番号 = S_入出荷予定伝票ｻﾌﾞMF.行番号 "
    rSql = rSql & "             LEFT JOIN S_仕入伝票HF WITH(NOLOCK) "
    rSql = rSql & "               ON S_入出荷予定伝票HF.企業CD = S_仕入伝票HF.企業CD "
    rSql = rSql & "               AND S_入出荷予定伝票HF.企業伝票番号 = S_仕入伝票HF.企業伝票番号 "
    rSql = rSql & "             LEFT JOIN S_ﾄｰﾎｰ発注伝票付加情報HF WITH(NOLOCK) "
    rSql = rSql & "               ON S_入出荷予定伝票HF.企業CD = S_ﾄｰﾎｰ発注伝票付加情報HF.企業CD "
    rSql = rSql & "               AND S_入出荷予定伝票HF.企業伝票番号 = S_ﾄｰﾎｰ発注伝票付加情報HF.企業伝票番号 "

    rSql = rSql & "           WHERE "
    rSql = rSql & "             S_入出荷予定伝票HF.出荷確定フラグ = 0 "
    rSql = rSql & "         ) 出荷未確定明細 "
    rSql = rSql & "           ON 明細一覧2.企業CD = 出荷未確定明細.企業CD "
    rSql = rSql & "           AND 明細一覧2.店舗CD = 出荷未確定明細.店舗CD "
    rSql = rSql & "           AND 明細一覧2.仕入先CD = 出荷未確定明細.仕入先CD "
    rSql = rSql & "           AND 明細一覧2.納品日 = 出荷未確定明細.納品日 "
    rSql = rSql & "           AND ( "
    rSql = rSql & "             明細一覧2.発注書兼納品書番号 = 出荷未確定明細.連番No "
    rSql = rSql & "             OR (明細一覧2.備考 = 出荷未確定明細.備考 AND 出荷未確定明細.備考 <> '') "
    rSql = rSql & "           ) "
    rSql = rSql & "     ) "

    
    '---------------------------------------------
    '出荷確定データ1
    '---------------------------------------------
    rSql = rSql & "    UNION ( "
    rSql = rSql & "       SELECT "
    rSql = rSql & "         明細一覧3.SESSIONID "
    rSql = rSql & "         , 明細一覧3.作成日時 "
    rSql = rSql & "         , 明細一覧3.サーバー名 "
    rSql = rSql & "         , 出荷確定済1明細.企業CD "
    rSql = rSql & "         , 出荷確定済1明細.仕入先CD "
    rSql = rSql & "         , 出荷確定済1明細.店舗CD "
    rSql = rSql & "         , 出荷確定済1明細.発注日 "
    rSql = rSql & "         , 出荷確定済1明細.納品日 "
    rSql = rSql & "         , 出荷確定済1明細.連番No "
    rSql = rSql & "         , 出荷確定済1明細.発注書兼納品書番号 "
    rSql = rSql & "         , 明細一覧3.備考 "
    rSql = rSql & "         , 出荷確定済1明細.発注者 "
    rSql = rSql & "         , 出荷確定済1明細.企業食材CD "
    rSql = rSql & "         , 出荷確定済1明細.実施日 "
    rSql = rSql & "         , 出荷確定済1明細.発注数量 "
    rSql = rSql & "         , 出荷確定済1明細.出荷数量 "
    rSql = rSql & "         , 出荷確定済1明細.店舗売価 "
    rSql = rSql & "         , 出荷確定済1明細.発注金額 "
    rSql = rSql & "         , 出荷確定済1明細.提供時間CD "
    rSql = rSql & "         , 出荷確定済1明細.食種名 "
    rSql = rSql & "         , 出荷確定済1明細.料理名 "
    rSql = rSql & "         , 出荷確定済1明細.業者指示 "
    rSql = rSql & "         , 出荷確定済1明細.企業伝票番号 "
    rSql = rSql & "         , 出荷確定済1明細.行番号 "
    rSql = rSql & "         , 出荷確定済1明細.消費税率区分 "
    rSql = rSql & "         , 出荷確定済1明細.消費税区分 "
    rSql = rSql & "         , 明細一覧3.作成元区分 "
    rSql = rSql & "       FROM ( "
    rSql = rSql & "           SELECT "
    rSql = rSql & "             * "
    rSql = rSql & "           FROM WJ_発注書兼納品書一覧 WITH(NOLOCK) "
    rSql = rSql & "           WHERE "
    rSql = rSql & "                 SESSIONID = ? "
    rSql = rSql & "             AND 作成日時 = ? "
    rSql = rSql & "             AND サーバー名 = ? "
    Call rParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call rParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call rParameterList.AddVarchar(apstrServerName, 20) 'サーバー名, varchar(20)
    rSql = rSql & "             AND 出力指定ﾌﾗｸﾞ = 1 "
    rSql = rSql & "             AND 作成元区分 = 3 "
    rSql = rSql & "         ) 明細一覧3 "
    rSql = rSql & "         LEFT JOIN ( "
    rSql = rSql & "           SELECT "
    rSql = rSql & "             S_売上伝票HF.企業CD "
    rSql = rSql & "             , S_売上伝票HF.仕入先CD "
    rSql = rSql & "             , S_売上伝票HF.店舗CD "
    rSql = rSql & "             , S_売上伝票HF.発注日 "
    rSql = rSql & "             , S_売上伝票HF.出荷日 AS 納品日 "
    
    rSql = rSql & "             , CASE WHEN IsNull(S_売上伝票ｻﾌﾞMF.発注書兼納品書番号, 0) = 0 "
    rSql = rSql & "             THEN "
    rSql = rSql & "                 CASE WHEN IsNumeric(CASE "
    rSql = rSql & " 			    WHEN S_仕入伝票HF.企業伝票番号 IS NULL "
    rSql = rSql & " 			    THEN IsNull(S_売上伝票HF.備考, '') "
    rSql = rSql & " 			    ELSE CASE "
    rSql = rSql & " 			    WHEN ISNULL(S_売上伝票HF.備考, '') = '' "
    rSql = rSql & " 			    THEN IsNull(S_仕入伝票HF.備考, '') "
    rSql = rSql & " 			    ELSE ISNULL(S_売上伝票HF.備考, '') "
    rSql = rSql & " 			    END "
    rSql = rSql & " 			    END "
    rSql = rSql & "                 ) = 1 AND LEN(S_売上伝票HF.備考) <= 12 AND S_売上伝票HF.備考 >= '0'  "
    rSql = rSql & "                 THEN CONVERT(decimal, CASE "
    rSql = rSql & " 			    WHEN S_仕入伝票HF.企業伝票番号 IS NULL "
    rSql = rSql & " 			    THEN IsNull(S_売上伝票HF.備考, '') "
    rSql = rSql & " 			    ELSE CASE "
    rSql = rSql & " 			    WHEN ISNULL(S_売上伝票HF.備考, '') = '' "
    rSql = rSql & " 			    THEN IsNull(S_仕入伝票HF.備考, '') "
    rSql = rSql & " 			    ELSE ISNULL(S_売上伝票HF.備考, '') "
    rSql = rSql & " 			    END "
    rSql = rSql & " 			    END ) "
    rSql = rSql & "                 ELSE 0 "
    rSql = rSql & "                 END "
    rSql = rSql & "             ELSE IsNull(S_売上伝票ｻﾌﾞMF.発注書兼納品書番号, 0) "
    rSql = rSql & "             END AS 連番No "
    rSql = rSql & " 		    , CASE "
    rSql = rSql & " 			    WHEN S_仕入伝票HF.企業伝票番号 IS NULL "
    rSql = rSql & " 			    THEN IsNull(S_売上伝票HF.備考, '') "
    rSql = rSql & " 			    ELSE CASE "
    rSql = rSql & " 			        WHEN ISNULL(S_売上伝票HF.備考, '') = '' "
    rSql = rSql & " 			        THEN IsNull(S_仕入伝票HF.備考, ISNULL( S_ﾄｰﾎｰ発注伝票付加情報HF.伝票備考, '')) "
    rSql = rSql & " 			        ELSE ISNULL(S_売上伝票HF.備考, '') "
    rSql = rSql & " 			        END "
    rSql = rSql & " 			    END AS 備考 "
    rSql = rSql & "             , ISNULL(S_売上伝票ｻﾌﾞMF.発注書兼納品書番号, 0) AS 発注書兼納品書番号 "
    rSql = rSql & "             , ISNULL(S_売上伝票ｻﾌﾞMF.発注者, '') AS 発注者 "
    rSql = rSql & "             , S_売上伝票MF.企業食材CD "
    rSql = rSql & "             , ISNULL(S_売上伝票ｻﾌﾞMF.実施日, '') AS 実施日 "
    rSql = rSql & "             , CASE WHEN S_入出荷予定伝票HF.伝票区分=1 THEN ISNULL(S_入出荷予定伝票MF.発注数量,0) * -1 ELSE ISNULL(S_入出荷予定伝票MF.発注数量,0) END AS 発注数量 "
    rSql = rSql & "             , S_売上伝票MF.店舗売上単価 AS 店舗売価 "
    rSql = rSql & "             , CASE WHEN S_売上伝票HF.伝票区分 = 1 THEN S_売上伝票MF.店舗売上金額 * -1 ELSE S_売上伝票MF.店舗売上金額 END AS 発注金額 "
    rSql = rSql & "             , CASE WHEN S_売上伝票HF.伝票区分=1 THEN S_売上伝票MF.出荷数量 * -1 ELSE S_売上伝票MF.出荷数量 END AS 出荷数量 "
    rSql = rSql & "             , ISNULL(S_売上伝票ｻﾌﾞMF.提供時間CD, 0) AS 提供時間CD "
    rSql = rSql & "             , ISNULL(S_売上伝票ｻﾌﾞMF.食種名, '') AS 食種名 "
    rSql = rSql & "             , ISNULL(S_売上伝票ｻﾌﾞMF.料理名, '') AS 料理名 "
    rSql = rSql & "             , ISNULL(S_売上伝票MF.摘要文言, '') AS 業者指示 "
    rSql = rSql & "             , S_売上伝票MF.企業伝票番号 "
    rSql = rSql & "             , S_売上伝票MF.行番号 "
    rSql = rSql & "             , S_売上伝票MF.消費税率区分 "
    rSql = rSql & "             , S_売上伝票MF.消費税区分 "
    rSql = rSql & "           FROM S_売上伝票HF WITH(NOLOCK) "
    rSql = rSql & "             LEFT JOIN S_売上伝票MF WITH(NOLOCK) "
    rSql = rSql & "               ON S_売上伝票HF.企業CD = S_売上伝票MF.企業CD "
    rSql = rSql & "               AND S_売上伝票HF.企業伝票番号 = S_売上伝票MF.企業伝票番号 "
    rSql = rSql & "             LEFT JOIN S_売上伝票ｻﾌﾞMF WITH(NOLOCK) "
    rSql = rSql & "               ON S_売上伝票MF.企業CD = S_売上伝票ｻﾌﾞMF.企業CD "
    rSql = rSql & "               AND S_売上伝票MF.企業伝票番号 = S_売上伝票ｻﾌﾞMF.企業伝票番号 "
    rSql = rSql & "               AND S_売上伝票MF.行番号 = S_売上伝票ｻﾌﾞMF.行番号 "
    rSql = rSql & "             LEFT JOIN S_仕入伝票HF "
    rSql = rSql & "               ON S_売上伝票HF.企業CD = S_仕入伝票HF.企業CD "
    rSql = rSql & "               AND S_売上伝票HF.企業伝票番号 = S_仕入伝票HF.企業伝票番号 "
    rSql = rSql & "             LEFT JOIN S_ﾄｰﾎｰ発注伝票付加情報HF WITH(NOLOCK) "
    rSql = rSql & "               ON S_売上伝票HF.企業CD = S_ﾄｰﾎｰ発注伝票付加情報HF.企業CD "
    rSql = rSql & "               AND S_売上伝票HF.企業伝票番号 = S_ﾄｰﾎｰ発注伝票付加情報HF.企業伝票番号 "
    rSql = rSql & "             LEFT JOIN S_入出荷予定伝票HF WITH(NOLOCK) "
    rSql = rSql & "                ON S_売上伝票HF.企業CD = S_入出荷予定伝票HF.企業CD "
    rSql = rSql & "               AND S_売上伝票HF.企業伝票番号 = S_入出荷予定伝票HF.企業伝票番号 "
    rSql = rSql & "             LEFT JOIN S_入出荷予定伝票MF WITH(NOLOCK) "
    rSql = rSql & "               ON S_売上伝票MF.企業CD = S_入出荷予定伝票MF.企業CD "
    rSql = rSql & "               AND S_売上伝票MF.企業伝票番号 = S_入出荷予定伝票MF.企業伝票番号 "
    rSql = rSql & "               AND S_売上伝票MF.行番号 = S_入出荷予定伝票MF.行番号 "

    rSql = rSql & "         ) 出荷確定済1明細 "
    rSql = rSql & "           ON 明細一覧3.企業CD = 出荷確定済1明細.企業CD "
    rSql = rSql & "           AND 明細一覧3.店舗CD = 出荷確定済1明細.店舗CD "
    rSql = rSql & "           AND 明細一覧3.仕入先CD = 出荷確定済1明細.仕入先CD "
    rSql = rSql & "           AND 明細一覧3.納品日 = 出荷確定済1明細.納品日 "
    rSql = rSql & "           AND 明細一覧3.備考 = CASE WHEN  ISNUMERIC(出荷確定済1明細.備考) = 1 AND LEN(出荷確定済1明細.備考) <= 12 AND 出荷確定済1明細.備考 >= '0' THEN 出荷確定済1明細.備考 ELSE '' END"
    rSql = rSql & "     ) "

    
    '---------------------------------------------
    '出荷確定データ2
    '---------------------------------------------

    rSql = rSql & "     UNION ( "
    rSql = rSql & "       SELECT "
    rSql = rSql & "         明細一覧4.SESSIONID "
    rSql = rSql & "         , 明細一覧4.作成日時 "
    rSql = rSql & "         , 明細一覧4.サーバー名 "
    rSql = rSql & "         , 出荷確定済2明細.企業CD "
    rSql = rSql & "         , 出荷確定済2明細.仕入先CD "
    rSql = rSql & "         , 出荷確定済2明細.店舗CD "
    rSql = rSql & "         , 出荷確定済2明細.発注日 "
    rSql = rSql & "         , 出荷確定済2明細.納品日 "
    rSql = rSql & "         , 出荷確定済2明細.連番No "
    rSql = rSql & "         , 出荷確定済2明細.発注書兼納品書番号 "
    rSql = rSql & "         , 出荷確定済2明細.備考 "
    rSql = rSql & "         , 出荷確定済2明細.発注者 "
    rSql = rSql & "         , 出荷確定済2明細.企業食材CD "
    rSql = rSql & "         , 出荷確定済2明細.実施日 "
    rSql = rSql & "         , 出荷確定済2明細.発注数量 "
    rSql = rSql & "         , 出荷確定済2明細.出荷数量 "
    rSql = rSql & "         , 出荷確定済2明細.店舗売価 "
    rSql = rSql & "         , 出荷確定済2明細.発注金額 "
    rSql = rSql & "         , 出荷確定済2明細.提供時間CD "
    rSql = rSql & "         , 出荷確定済2明細.食種名 "
    rSql = rSql & "         , 出荷確定済2明細.料理名 "
    rSql = rSql & "         , 出荷確定済2明細.業者指示 "
    rSql = rSql & "         , 出荷確定済2明細.企業伝票番号 "
    rSql = rSql & "         , 出荷確定済2明細.行番号 "
    rSql = rSql & "         , 出荷確定済2明細.消費税率区分 "
    rSql = rSql & "         , 出荷確定済2明細.消費税区分 "

    rSql = rSql & "         , 明細一覧4.作成元区分 "
    rSql = rSql & "       FROM "
    rSql = rSql & "         ( "
    rSql = rSql & "           SELECT "
    rSql = rSql & "             * "
    rSql = rSql & "           FROM WJ_発注書兼納品書一覧 WITH(NOLOCK) "
    rSql = rSql & "           WHERE "
    rSql = rSql & "                 SESSIONID = ? "
    rSql = rSql & "             AND 作成日時 = ? "
    rSql = rSql & "             AND サーバー名 = ? "
    Call rParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call rParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call rParameterList.AddVarchar(apstrServerName, 20) 'サーバー名, varchar(20)
    rSql = rSql & "             AND 出力指定ﾌﾗｸﾞ = 1 "
    rSql = rSql & "             AND 作成元区分 = 4 "
    rSql = rSql & "         ) 明細一覧4 "
    rSql = rSql & "         LEFT JOIN ( "
    rSql = rSql & "           SELECT "
    rSql = rSql & "             S_入出荷予定伝票HF.企業CD "
    rSql = rSql & "             , S_入出荷予定伝票HF.仕入先CD "
    rSql = rSql & "             , S_入出荷予定伝票HF.店舗CD "
    rSql = rSql & "             , S_入出荷予定伝票HF.発注日 "
    rSql = rSql & "             , S_入出荷予定伝票HF.仕入日 AS 納品日 "
    rSql = rSql & "             , ISNULL(S_入出荷予定伝票ｻﾌﾞMF.発注書兼納品書番号, 0) AS 連番No "
    rSql = rSql & "             , ISNULL(S_入出荷予定伝票ｻﾌﾞMF.発注書兼納品書番号, 0) AS 発注書兼納品書番号 "
    rSql = rSql & "             , '' AS 備考 "
    rSql = rSql & "             , ISNULL(S_入出荷予定伝票ｻﾌﾞMF.発注者, '') AS 発注者 "
    rSql = rSql & "             , S_入出荷予定伝票MF.企業食材CD "
    rSql = rSql & "             , ISNULL(S_入出荷予定伝票ｻﾌﾞMF.実施日, '') AS 実施日 "
    rSql = rSql & "             , CASE WHEN S_入出荷予定伝票HF.伝票区分 = 1 THEN ISNULL(S_入出荷予定伝票MF.発注数量,0) * -1 ELSE ISNULL(S_入出荷予定伝票MF.発注数量,0) END AS 発注数量 "
    rSql = rSql & "             , 0 AS 出荷数量 "
    rSql = rSql & "             , S_入出荷予定伝票MF.店舗仕入単価 AS 店舗売価 "
    rSql = rSql & "             , CASE WHEN S_入出荷予定伝票HF.伝票区分 = 1 THEN S_入出荷予定伝票MF.店舗仕入金額 * -1 ELSE S_入出荷予定伝票MF.店舗仕入金額 END AS 発注金額 "
    rSql = rSql & "             , ISNULL(S_入出荷予定伝票ｻﾌﾞMF.提供時間CD, 0) AS 提供時間CD "
    rSql = rSql & "             , ISNULL(S_入出荷予定伝票ｻﾌﾞMF.食種名, '') AS 食種名 "
    rSql = rSql & "             , ISNULL(S_入出荷予定伝票ｻﾌﾞMF.料理名, '') AS 料理名 "
    rSql = rSql & "             , ISNULL(S_入出荷予定伝票MF.摘要文言, '') AS  業者指示 "
    rSql = rSql & "             , S_入出荷予定伝票MF.企業伝票番号 "
    rSql = rSql & "             , S_入出荷予定伝票MF.行番号 "
    rSql = rSql & "             , S_入出荷予定伝票MF.消費税率区分 "
    rSql = rSql & "             , S_入出荷予定伝票MF.消費税区分 "
    rSql = rSql & "           FROM S_入出荷予定伝票HF WITH(NOLOCK) "
    rSql = rSql & "             LEFT JOIN S_入出荷予定伝票MF WITH(NOLOCK) "
    rSql = rSql & "               ON S_入出荷予定伝票HF.企業CD = S_入出荷予定伝票MF.企業CD "
    rSql = rSql & "               AND S_入出荷予定伝票HF.企業伝票番号 = S_入出荷予定伝票MF.企業伝票番号 "
    rSql = rSql & "             LEFT JOIN S_入出荷予定伝票ｻﾌﾞMF WITH(NOLOCK) "
    rSql = rSql & "               ON S_入出荷予定伝票MF.企業CD = S_入出荷予定伝票ｻﾌﾞMF.企業CD "
    rSql = rSql & "               AND S_入出荷予定伝票MF.企業伝票番号 = S_入出荷予定伝票ｻﾌﾞMF.企業伝票番号 "
    rSql = rSql & "               AND S_入出荷予定伝票MF.行番号 = S_入出荷予定伝票ｻﾌﾞMF.行番号 "
    rSql = rSql & "           WHERE S_入出荷予定伝票HF.出荷確定フラグ = 1 "
    rSql = rSql & "         ) 出荷確定済2明細 "
    rSql = rSql & "           ON 明細一覧4.企業CD = 出荷確定済2明細.企業CD "
    rSql = rSql & "           AND 明細一覧4.店舗CD = 出荷確定済2明細.店舗CD "
    rSql = rSql & "           AND 明細一覧4.仕入先CD = 出荷確定済2明細.仕入先CD "
    rSql = rSql & "           AND 明細一覧4.納品日 = 出荷確定済2明細.納品日 "
    rSql = rSql & "           AND 明細一覧4.発注書兼納品書番号 = 出荷確定済2明細.連番No "
    rSql = rSql & "     ) "


End Sub

Function afGetYoubi(ByVal vDate)
'************************************************************************
'*  関数名      : Function afGetYoubi
'*  機能概要    : 日付から曜日を返す
'*  引数        : ByVal vDate : 日付(IN)
'*  戻り値      : 曜日
'*  備考        :
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
'************************************************************************
    Dim xlngYoubi

    xlngYoubi = Weekday(vDate)
    Select Case xlngYoubi
    Case 1
        afGetYoubi = "(日)"
    Case 2
        afGetYoubi = "(月)"
    Case 3
        afGetYoubi = "(火)"
    Case 4
        afGetYoubi = "(水)"
    Case 5
        afGetYoubi = "(木)"
    Case 6
        afGetYoubi = "(金)"
    Case 7
        afGetYoubi = "(土)"
    End Select


End Function

Function afMinusValueCheck(vValue)
'************************************************************************
'*  関数名      : Function afMinusValueCheck()
'*  機能概要    : 値がマイナスかチェックし、クラス名を返す
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.4 新規作成 by 力久
'************************************************************************
    If Not ISNULL(vValue) Then
        If  CLng(vValue) < 0 Then
            afMinusValueCheck = "MinusValue"
        Else
            afMinusValueCheck = ""
        End If
    End If

End Function

%>
