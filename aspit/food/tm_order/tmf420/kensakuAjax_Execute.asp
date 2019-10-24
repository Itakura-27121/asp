<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/maintenance_vbs.asp"-->   <%'モニターログ出力用'%>
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf420/const.asp"-->
<!--#INCLUDE FILE="../tmf420/default_vbs.asp"-->

<%
'************************************************************************
'*  ファイル名  : kensakuAjax_Execute.asp
'*  機能概要    : 承認実行処理
'*  備考        : 
'*  更新履歴    : Rev 16.12.16 No.16_060 食材一括承認処理の完全対応(新規作成) by 藤本
'*              : Rev 17.3.24  タブレットで利用できなくなる不具合を修正 by 末永
'************************************************************************
    Dim apRequestDataMap

    Dim apstrShoriId
    Dim apstrSearchTime
    Dim apstrStatusName
    Dim apstrShiiresakiName
    Dim apstrTaishoKikanFrom
    Dim apstrTaishoKikanTo
    Dim aplngSyokuzaiCodeSearchKbn
    Dim apstrSyokuzaiCodeFrom
    Dim apstrSyokuzaiCodeTo
    Dim apstrSyokuzaiCode
    Dim apstrSyokuzaiName
    Dim apstrDaiBunruiName
    Dim apstrChuBunruiName
    Dim aplngSort
    Dim apblnIkkatsuFlg

    Dim apstrMessage
    Dim aplngDataCnt

    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Response.Status = "error"
   	    Err.Raise 9999, , "Session Timeout"
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    
    agstrLogName                = apRequestDataMap.GetStr("strLogName")
	apintDefault_ShoriMode		= apRequestDataMap.GetLng("hidDefault_ShoriMode", P_CON_SHORI_MODE_SYONIN)
    apstrSearchTime             = apRequestDataMap.GetStr("hidSearchTime")
	apstrStatusName             = apRequestDataMap.GetStr("strStatusName")
	apstrShiiresakiName         = apRequestDataMap.GetStr("strShiiresakiName")
	apstrTaishoKikanFrom        = apRequestDataMap.GetStr("strTaisyoKikanFrom")
	apstrTaishoKikanTo          = apRequestDataMap.GetStr("strTaisyoKikanTo")
	aplngSyokuzaiCodeSearchKbn  = apRequestDataMap.GetLng("intShokuzaiCDSearchKbn", P_CON_SEARCH_KUBUN_CODE_SINGLE)
	apstrSyokuzaiCodeFrom       = apRequestDataMap.GetStr("strSyokuzaiCDFrom")
	apstrSyokuzaiCodeTo         = apRequestDataMap.GetStr("strSyokuzaiCDTo")
	apstrSyokuzaiCode           = apRequestDataMap.GetStr("strSyokuzaiCDMulti")
	apstrSyokuzaiName           = apRequestDataMap.GetStr("strSyokuzaiNM")
	apstrDaiBunruiName          = apRequestDataMap.GetStr("strDainbunruiNM")
	apstrChuBunruiName          = apRequestDataMap.GetStr("strChunbunruiNM")
	aplngSort                   = apRequestDataMap.GetLng("intSort",P_CON_SORT_SHOKUZAICD)
    apblnIkkatsuFlg             = apRequestDataMap.GetBool("hidIkkatsuFlg")

	aplngDataCnt                = apRequestDataMap.GetLng("hidMeisai_DataCnt", 0)
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then        
    
        Call csCollectOperationLog("承認／確認処理実行")

        'メイン処理呼び出し
        Call asAjaxMain()
        
        'DB接続解除
        Call cfCloseDatabase
        
    Else
        'DB接続エラー
        apstrMessage = MSG_ERR001
    End If
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    Response.Write "{""strMessage"" : """ & apstrMessage & """"
    Response.Write ",""strShoriId"" : """ & apstrShoriId & """"
    Response.Write "}"
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.12.16 No.16_060 食材一括承認処理の完全対応(新規作成) by 藤本
'************************************************************************
    Dim xIsFirst
    Dim xIdx
    
    '--------------------------------------------------
    ' 画面状態をワークへ反映
    '--------------------------------------------------
    If Not afUpdateWorkData_Input(aplngDataCnt) Then
        Exit Sub
    End If  
    
    '--------------------------------------------------
    ' 一括承認/確認の場合は、ワーク中で対象となる食材IDに対象ﾌﾗｸﾞを立てる
    '--------------------------------------------------
    If apblnIkkatsuFlg Then
        If Not afUpdateWorkData_AllShoriTaishoFlgOn() Then
            Exit Sub
        End If
    End If

    '--------------------------------------------------
    ' [L_食材承認実行ログ]・[L_食材承認実行ログ_検索条件]へ登録
    '--------------------------------------------------
    If Not afInsertLogTable(apstrShoriId) Then
        apstrMessage = MSG_ERR001
        Exit Sub
    End If
        
    '------------------------------------
    'M_業者企業食材_処理中へのデータ登録
    '------------------------------------
    If Not afInsert_GyoshaKigyoShokuzai_Shorichu(apstrShoriId) Then
        apstrMessage = MSG_ERR001
        Exit Sub
    End If
    
    '--------------------------------------------------
    ' バッチ処理EXEを実行
    '--------------------------------------------------
    If Not afExecuteBatch(apstrShoriId) Then
        apstrMessage = MSG_ERR001
        Exit Sub
    End If
    
End Sub



Function afUpdateWorkData_AllShoriTaishoFlgOn()
'************************************************************************
'*  関数名      : Function afUpdateWorkData_AllShoriTaishoFlgOn
'*  機能概要    : M_業者企業食材_処理中へのデータ登録
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 16.12.16 No.16_060 食材一括承認処理の完全対応(新規作成) by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xSqlWhere

    afUpdateWorkData_AllShoriTaishoFlgOn = False

    xSqlWhere = ""

    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & " UPDATE [WTM_業者企業食材_承認一覧] SET "
    xSql = xSql & " 処理対象ﾌﾗｸﾞ = 1 "
    xSql = xSql & " WHERE  SESSIONID = ? "
    xSql = xSql & "   AND   作成日時 = ? "
    xSql = xSql & "   AND サーバー名 = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrSearchTime, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & "   AND 処理中ﾌﾗｸﾞ = 0 "
    If apintDefault_ShoriMode = P_CON_SHORI_MODE_SYONIN Then
        xSql = xSql & "   AND (ｽﾃｰﾀｽ = 0 OR ｽﾃｰﾀｽ = 1) "
    Else
        xSql = xSql & "   AND  ｽﾃｰﾀｽ = 2 "
        xSql = xSql & "   AND  承認2重化使用ﾌﾗｸﾞ = 1 "
    End If
	
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWorkData_AllShoriTaishoFlgOn(meisai_ajax_search.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
    afUpdateWorkData_AllShoriTaishoFlgOn = True

End Function



Function afInsert_GyoshaKigyoShokuzai_Shorichu(ByVal vShoriId)
'************************************************************************
'*  関数名      : Function afInsert_GyoshaKigyoShokuzai_Shorichu
'*  機能概要    : M_業者企業食材_処理中へのデータ登録
'*  引数        : vShoriId : 処理ID
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 16.12.16 No.16_060 食材一括承認処理の完全対応(新規作成) by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xSqlWhere

    afInsert_GyoshaKigyoShokuzai_Shorichu = False

    xSqlWhere = ""

    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & " INSERT INTO [M_業者企業食材_処理中] " 
    xSql = xSql & " (  食材ID "
    xSql = xSql & "   ,処理ID "
    xSql = xSql & "   ,処理開始日時) "
    xSql = xSql & " SELECT "
    xSql = xSql & "    食材ID "
    xSql = xSql & "   ,? "
    xSql = xSql & "   ,? "
    Call xParameterList.AddNumeric(vShoriId, 32, 0)        '処理ID
    Call xParameterList.AddVarchar(cfSetDatetime(), 19)    '処理開始日時
    xSql = xSql & "   FROM WTM_業者企業食材_承認一覧 "
    xSql = xSql & " WHERE  SESSIONID = ? "
    xSql = xSql & "   AND   作成日時 = ? "
    xSql = xSql & "   AND サーバー名 = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrSearchTime, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & "   AND 処理対象ﾌﾗｸﾞ = 1 "
    xSql = xSql & "   AND NOT EXISTS ( "
    xSql = xSql & "       SELECT * FROM [M_業者企業食材_処理中] "
    xSql = xSql & "       WHERE [WTM_業者企業食材_承認一覧].[食材ID] = [M_業者企業食材_処理中].[食材ID] "
    xSql = xSql & "   ) "
	
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsert_GyoshaKigyoShokuzai_Shorichu(meisai_ajax_search.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
    afInsert_GyoshaKigyoShokuzai_Shorichu = True

End Function


Function afInsertLogTable(ByRef rstrShoriId)
'************************************************************************
'*  関数名      : Function afInsertLogTable
'*  機能概要    : [L_食材承認実行ログ]・[L_食材承認実行ログ_検索条件]へ登録
'*  引数        : ByRef rstrShoriId  : 処理ID(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.16 No.16_060 食材一括承認処理の完全対応(新規作成) by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xTemp
    Dim xTempArr
    Dim xSkipFlag
    Dim xIdx
    Dim xName
    Dim xValue
    Dim xHyojiId
    
    afInsertLogTable = False
    
    Set xParameterList = New ParameterList
    '--------------------------------------------------
    ' [L_食材承認実行ログ]へ登録
    '--------------------------------------------------
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [L_食材承認実行ログ] ( "
    xSql = xSql & "    SESSIONID "
    xSql = xSql & "  , [作成日時] "
    xSql = xSql & "  , [ｻｰﾊﾞｰ名] "
    xSql = xSql & "  , [実行日時] "
    xSql = xSql & "  , [企業CD] "
    xSql = xSql & "  , [実行ﾕｰｻﾞID] "
    xSql = xSql & "  , [ComType] "
    xSql = xSql & "  , [処理ｽﾃｰﾀｽ] "
    xSql = xSql & "  , [処理ﾓｰﾄﾞ] "
    xSql = xSql & ") VALUES ("
    xSql = xSql & "    ? "
    xSql = xSql & "  , ? "
    xSql = xSql & "  , ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrSearchTime, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    xSql = xSql & "  , ? "
    Call xParameterList.AddVarchar(cfSetDatetime(), 19)     '実行日時, varchar(19)
    xSql = xSql & "  , ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
    xSql = xSql & "  , ? "
	Call xParameterList.AddVarchar(apstrLogonUserId,8)	    'ﾕｰｻﾞID…Varchar(8)
    xSql = xSql & "  , ? "
	Call xParameterList.AddNumeric(SESSION("ComType"),1,0)	'ComType…Numeric(1,0)
    xSql = xSql & "  , 0 "                                  '処理ｽﾃｰﾀｽ
    xSql = xSql & "  , ? "
	Call xParameterList.AddNumeric(apintDefault_ShoriMode,1,0)	'処理ﾓｰﾄﾞ…Numeric(1,0)
    xSql = xSql & " ) "
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertLogTable(kensakuAjax_Execute.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()
    
    
    'SQL文(IDの取得)
    xSql = "SELECT"
    xSql = xSql & " @@IDENTITY"
    xSql = xSql & " FROM [L_食材承認実行ログ] WITH(NOLOCK) "
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afInsertLogTable(kensakuAjax_Execute.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rstrShoriId = CStr(xDBResult.FirstData)
    Case Else
        'SQL_NG & SQL_DATA_NONE
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()
    
    
    '--------------------------------------------------
    ' [L_食材承認実行ログ_検索条件]へ登録
    '--------------------------------------------------
    '---ステータス
    xHyojiId = P_CON_HYOJIJUN_TARGET_STATUS
    If Not afInsertKensakuJokenF(rstrShoriId,xHyojiId,"ステータス",apstrStatusName) Then
        Exit Function
    End If

    '---仕入先名
    xHyojiId = P_CON_HYOJIJUN_TARGET_SHIIRESAKI_NAME
    If Not afInsertKensakuJokenF(rstrShoriId,xHyojiId,"仕入先名",apstrShiiresakiName) Then
        Exit Function
    End If

    '---対象期間
    xHyojiId = P_CON_HYOJIJUN_TARGET_TAISHO_KIKAN
    xValue = apstrTaishoKikanFrom & " ～ " & apstrTaishoKikanTo
    If Not afInsertKensakuJokenF(rstrShoriId,xHyojiId,"対象期間",xValue) Then
        Exit Function
    End If

    '---企業食材コード
    xHyojiId = P_CON_HYOJIJUN_TARGET_KIGYO_SHOKUZAI_CODE
    xValue = "指定無し"
    Select Case aplngSyokuzaiCodeSearchKbn
    Case P_CON_SEARCH_KUBUN_CODE_SINGLE
        If apstrSyokuzaiCode <> "" Then
            xValue = apstrSyokuzaiCodeFrom
        End If
    Case P_CON_SEARCH_KUBUN_CODE_MULTI
        If apstrSyokuzaiCode <> "" Then
            xTempArr = Split(Replace(apstrSyokuzaiCode,vbCrLf,vbLf),vbLf)
            xValue = xTempArr(0)
            If UBound(xTempArr) > 0 Then
                xValue = xValue & "  他" & UBound(xTempArr) & "企業食材コード"
            End If
        End If
    Case P_CON_SEARCH_KUBUN_CODE_FORWARD
        If apstrSyokuzaiCodeFrom <> "" Then
            xValue = apstrSyokuzaiCodeFrom & "から始まる企業食材コード"
        End If
    Case Else
        If apstrSyokuzaiCodeFrom <> "" Or apstrSyokuzaiCodeTo <> "" Then
            xValue = apstrSyokuzaiCodeFrom & " ～ " & apstrSyokuzaiCodeTo
        End If
    End Select

    If Not afInsertKensakuJokenF(rstrShoriId,xHyojiId,"企業食材コード",xValue) Then
        Exit Function
    End If

    '---企業食材名称
    xHyojiId = P_CON_HYOJIJUN_TARGET_KIGYO_SHOKUZAI_NAME
    If apstrSyokuzaiName <> "" Then
        xValue = apstrSyokuzaiName
    Else
        xValue = "指定無し"
    End If
    If Not afInsertKensakuJokenF(rstrShoriId,xHyojiId,"企業食材名称",xValue) Then
        Exit Function
    End If

    '---大分類名
    xHyojiId = P_CON_HYOJIJUN_TARGET_DAIBUNRUI_NAME
    If Not afInsertKensakuJokenF(rstrShoriId,xHyojiId,"大分類名",apstrDaiBunruiName) Then
        Exit Function
    End If

    '---中分類名
    xHyojiId = P_CON_HYOJIJUN_TARGET_CHUBUNRUI_NAME
    If Not afInsertKensakuJokenF(rstrShoriId,xHyojiId,"中分類名",apstrChuBunruiName) Then
        Exit Function
    End If

    '---表示順
    xHyojiId = P_CON_HYOJIJUN_TARGET_ORDER
	Select Case aplngSort
	Case P_CON_SORT_SHOKUZAICD
	    xValue = "企業食材コード"
	Case P_CON_SORT_DAIBUNRUI
	    xValue = "大分類"
	Case P_CON_SORT_DAIBUNRUI_CHUBUNRUI
	    xValue = "大分類／中分類"
	Case P_CON_SORT_SHIIRESAKI
	    xValue = "仕入先"
	End Select
    If Not afInsertKensakuJokenF(rstrShoriId,xHyojiId,"表示順",xValue) Then
        Exit Function
    End If
    
    Set xParameterList = Nothing
    
    afInsertLogTable = True
    
End Function


Function afGetStrValueForMultiSelectedTenpo()
'************************************************************************
'*  関数名      : Function afGetStrValueForMultiSelectedTenpo
'*  機能概要    : [L_ダウンロード検索条件F].[検索条件値]へのセット文字列の生成(店舗名)
'*  引数        : 無し
'*  戻り値      : 生成文字列
'*  備考        :
'*  更新履歴    : Rev 16.12.16 No.16_060 食材一括承認処理の完全対応(新規作成) by 藤本
'************************************************************************
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
    Dim xResultCode
    Dim xParameterList
    
    Set xParameterList = New ParameterList

	afGetStrValueForMultiSelectedTenpo = ""
	xSql = ""
	xSql = xSql & "SELECT WK_名称.名称 + CASE WHEN WK_件数.件数 = 0 THEN '' ELSE ' 他' + WK_件数.件数 + '店舗' END"
	xSql = xSql & "  FROM (SELECT TOP 1 M_店舗.店舗名称 AS 名称"
	xSql = xSql & "          FROM WTB_給与連携DL対象店舗 WITH(NOLOCK) "
	xSql = xSql & "          LEFT JOIN"
	xSql = xSql & "               M_店舗 WITH(NOLOCK) "
	xSql = xSql & "            ON WTB_給与連携DL対象店舗.選択企業CD = M_店舗.企業CD"
	xSql = xSql & "           AND WTB_給与連携DL対象店舗.選択店舗CD = M_店舗.店舗CD"
	xSql = xSql & "         WHERE SESSIONID = ? "
	xSql = xSql & "           AND 作成日時 = ? "
    Call xParameterList.AddVarchar(apstrSessionId, 20)      '<SESSIONID, varchar(20),>
    Call xParameterList.AddVarchar(apstrCreateDate, 19)     '<作成日時, varchar(19),>
	xSql = xSql & "       ) WK_名称"
	xSql = xSql & "     , (SELECT Convert(varchar,COUNT(*)-1) AS 件数"
	xSql = xSql & "          FROM WTB_給与連携DL対象店舗 WITH(NOLOCK) "
	xSql = xSql & "         WHERE SESSIONID = ? "
	xSql = xSql & "           AND 作成日時 = ? "
    Call xParameterList.AddVarchar(apstrSessionId, 20)      '<SESSIONID, varchar(20),>
    Call xParameterList.AddVarchar(apstrCreateDate, 19)     '<作成日時, varchar(19),>
	xSql = xSql & "       ) WK_件数"

	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetStrValueForMultiSelectedTenpo(kensakuAjax_Execute.asp.asp)", SESSION("PROCID"), apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
			afGetStrValueForMultiSelectedTenpo = Trim(CStr(xTempTbl(0, 0)))
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
        Else
        End If
    End Select

    Set xParameterList = Nothing

End Function

Function afGetStrValueForMultiSelectedBusho()
'************************************************************************
'*  関数名      : Function afGetStrValueForMultiSelectedBusho
'*  機能概要    : [L_ダウンロード検索条件F].[検索条件値]へのセット文字列の生成(部署名)
'*  引数        : 無し
'*  戻り値      : 生成文字列
'*  備考        :
'*  更新履歴    : Rev 16.12.16 No.16_060 食材一括承認処理の完全対応(新規作成) by 藤本
'************************************************************************
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
    Dim xResultCode
    Dim xParameterList
    
    Set xParameterList = New ParameterList

	afGetStrValueForMultiSelectedBusho = ""
	xSql = ""
	xSql = xSql & "SELECT WK_名称.名称 + CASE WHEN WK_件数.件数 = 0 THEN '' ELSE ' 他' + WK_件数.件数 + '部署' END"
	xSql = xSql & "  FROM (SELECT TOP 1 M_部署.部署名称 AS 名称"
	xSql = xSql & "          FROM WTB_給与連携DL対象部署 WITH(NOLOCK) "
	xSql = xSql & "          LEFT JOIN"
	xSql = xSql & "               M_部署 WITH(NOLOCK) "
	xSql = xSql & "            ON WTB_給与連携DL対象部署.選択企業CD = M_部署.企業CD"
	xSql = xSql & "           AND WTB_給与連携DL対象部署.選択部署CD = M_部署.部署CD"
	xSql = xSql & "         WHERE SESSIONID = ? "
	xSql = xSql & "           AND 作成日時 = ? "
    Call xParameterList.AddVarchar(apstrSessionId, 20)      '<SESSIONID, varchar(20),>
    Call xParameterList.AddVarchar(apstrCreateDate, 19)     '<作成日時, varchar(19),>
	xSql = xSql & "       ) WK_名称"
	xSql = xSql & "     , (SELECT Convert(varchar,COUNT(*)-1) AS 件数"
	xSql = xSql & "          FROM WTB_給与連携DL対象部署 WITH(NOLOCK) "
	xSql = xSql & "         WHERE SESSIONID = ? "
	xSql = xSql & "           AND 作成日時 = ? "
    Call xParameterList.AddVarchar(apstrSessionId, 20)      '<SESSIONID, varchar(20),>
    Call xParameterList.AddVarchar(apstrCreateDate, 19)     '<作成日時, varchar(19),>
	xSql = xSql & "       ) WK_件数"

	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetStrValueForMultiSelectedBusho(kensakuAjax_Execute.asp.asp)", SESSION("PROCID"), apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
			afGetStrValueForMultiSelectedBusho = Trim(CStr(xTempTbl(0, 0)))
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
        Else
        End If
    End Select

    Set xParameterList = Nothing
    
End Function


Function afGetStrValueForKanriKubun()
'************************************************************************
'*  関数名      : Function afInsertLogTable
'*  機能概要    : [L_ダウンロード検索条件F].[検索条件値]へのセット文字列の生成(管理区分)
'*  引数        : 無し
'*  戻り値      : 生成文字列
'*  備考        : 
'*  更新履歴    : Rev 16.12.16 No.16_060 食材一括承認処理の完全対応(新規作成) by 藤本
'************************************************************************
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
    Dim xResultCode
    Dim xParameterList
    
    Set xParameterList = New ParameterList

	afGetStrValueForKanriKubun = ""
	If apstrKanriKbn1 = "0" And apstrKanriKbn2 = "0" And apstrKanriKbn3 = "0" Then
		afGetStrValueForKanriKubun = "選択無し"
	Else
		xSql = ""
		xSql = xSql & "SELECT 管理区分名称"
		xSql = xSql & "  FROM M_管理区分 WITH(NOLOCK) "
		xSql = xSql & " WHERE Right('00000000' + Convert(Varchar, 企業CD), 8) + Right('00' + Convert(Varchar, 管理区分CD), 2)"
		xSql = xSql & " IN (?,?,?) "
    	Call xParameterList.AddVarchar(apstrKanriKbn1, 10)      '<管理区分1, varchar(10),>
    	Call xParameterList.AddVarchar(apstrKanriKbn2, 10)      '<管理区分2, varchar(10),>
    	Call xParameterList.AddVarchar(apstrKanriKbn3, 10)      '<管理区分3, varchar(10),>

	    'SQL実行
        xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetStrValueForKanriKubun(kensakuAjax_Execute.asp)", SESSION("PROCID"), apblnDegugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
			afGetStrValueForKanriKubun = Trim(CStr(xTempTbl(0, 0)))
			If xTempCnt > 1 Then
				afGetStrValueForKanriKubun = afGetStrValueForKanriKubun & "　他" & (xTempCnt - 1) & "管理区分"
			End If
        Case SQL_DATA_NONE
        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
            Else
            End If
        End Select
	End If
	
    Set xParameterList = Nothing

End Function


Function afInsertKensakuJokenF(ByVal vShoriId , ByVal vHyojijun , ByVal vName , ByVal vValue)
'************************************************************************
'*  関数名      : Function afInsertLogTable
'*  機能概要    : [L_食材承認実行ログ_検索条件]へデータを1件登録
'*  引数        : ByVal vShoriId   : 処理ID
'*              : ByVal vHyojijun  : 表示順
'*              : ByVal vName      : 検索条件名
'*              : ByVal vValue     : 検索条件値
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.16 No.16_060 食材一括承認処理の完全対応(新規作成) by 藤本
'************************************************************************
    Dim xSql
    Dim xSkipFlag
    Dim xParameterList
    Dim xDBResult

    afInsertKensakuJokenF = False

    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "INSERT INTO [L_食材承認実行ログ_検索条件] "
    xSql = xSql & "([処理ID]"
    xSql = xSql & ",[表示ID]"
    xSql = xSql & ",[検索条件名]"
    xSql = xSql & ",[検索条件値]"
    xSql = xSql & ") VALUES ("
    xSql = xSql & " ?"
    Call xParameterList.AddNumeric(vShoriId, 32, 0)
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(vHyojijun, 2, 0)
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(vName, 20)
    xSql = xSql & ",? "
    Call xParameterList.AddVarchar(vValue, 100)
    xSql = xSql & ")"
        
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertLogTable(kensakuAjax_Execute.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afInsertKensakuJokenF = True

End Function


Function afGetTargetKigyoList(ByVal vSessionId, ByVal vCreateDate, ByRef rListTbl())
'************************************************************************
'*	関数名			: Function afGetTargetKigyoList
'*	機能概要		: 対象企業リストの取得処理
'*	引数			: ByVal vSessionId：SESSIONID(IN)
'*					: ByVal vCreateDate：作成日時(IN)
'*					: ByRef rListTbl：リストデータ(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴        : Rev 16.12.16 No.16_060 食材一括承認処理の完全対応(新規作成) by 藤本
'************************************************************************
Dim xListCnt
Dim xListTbl()
Dim xKigyoCd
Dim xIdx
Dim xResultIdx
Dim xResultCode
Dim xParameterList

    Set xParameterList = New ParameterList
    	
	afGetTargetKigyoList = False
	
	'SQL文
	xStr = "SELECT DISTINCT"
	xStr = xStr & " [選択企業CD]"
	xStr = xStr & " FROM [WTB_給与連携DL対象店舗] WITH(NOLOCK) "
	xStr = xStr & "  WHERE [SESSIONID] = ? "
	xStr = xStr & "    AND [作成日時]  = ? "
	xStr = xStr & "    AND [ｻｰﾊﾞｰ名]   = ? "
    Call xParameterList.AddVarchar(apstrSessionId, 20)           'SESSIONID…Varchar(20)
    Call xParameterList.AddVarchar(apstrCreateDate, 19)          '作成日時…Varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)          'サーバー名…varchar(20)
	xStr = xStr & " ORDER BY"
	xStr = xStr & " [選択企業CD]"
	 
    xResultCode = cfSelectArrayData_CPT(xStr, xParameterList, xListCnt, rListTbl, "afGetTargetKigyoList(kensakuAjax_Execute.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
		'SQL_SUCCESS
    Case SQL_DATA_NONE
		apstrMessage = MSG_ERR001
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
		    apstrMessage = MSG_ERR001
        Else
		    apstrMessage = MSG_ERR057
        End If
        Set xParameterList = Nothing
		Exit Function
    End Select
	
    Set xParameterList = Nothing

	afGetTargetKigyoList = True
	
End Function

Function afExecuteBatch(ByVal vstrShoriId)
'************************************************************************
'*  関数名      : Function afExecuteBatch
'*  機能概要    : バッチ処理EXEを実行
'*  引数        : ByVal vstrShoriId  : 処理ID(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.16 No.16_060 食材一括承認処理の完全対応 by 藤本
'************************************************************************
    Dim xExe        '実行するバッチコマンドのフルパス＋引数
    Dim xWshShell   'WScript.Shellオブジェクト
    
    afExecuteBatch = False
    
    'TBP210.exe (起動タイプ) (処理ID)
    xExe = ""
    xExe = xExe & SERVER_EXEPATH & "\BATCH\TMPK70\TMPK70.exe"
    xExe = xExe & " """ & vstrShoriId & """"
    If agblnDebugMode Then
        Call csWriteDebugLog("afExecuteBatch(kensakuAjax_Execute.asp)", "xExe=" & xExe)
    End If
    
On Error Resume Next 'Require For ExecuteBatch : バッチ起動の為に必要
    
    'EXE実行
    Set xWshShell = Server.CreateObject("WScript.Shell")
    xWshShell.Run xExe
    Set xWshShell = Nothing
    If err <> 0 Then
        Call csWriteErrorLog("afExecuteBatch(kensakuAjax_Execute.asp)", "バッチ起動エラー:" & err.Description)
        Exit Function
    End If
    
    afExecuteBatch = True
    
End Function
%>
