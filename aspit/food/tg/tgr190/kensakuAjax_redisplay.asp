<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tgr190/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_redisplay.asp
'*  機能概要    : FCｼﾞｰ/ｻﾞｰ/SVR時はM_在庫ｺﾝﾄﾛｰﾙ情報で画面制御を行う
'*  備考        : 
'*  更新履歴    : Rev 15.2.27 新規作成 by 田中
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
    Dim xintBunruiTanaorosiKubun        '分類別棚卸区分
    Dim xintTanaorosiJissiKubun         '棚卸実施区分
    Dim xintTanaorosiRironUseKubun      '棚卸理論値使用区分
    Dim xintHattyuEnableNotIncluded     '発注分類セレクトボックス選択無し表示フラグ(0:表示しない、1:表示する、2:連動の直近の親(店舗)が選択無しの場合選択無しのみ)
    Dim xintHattyuEnableIncludedAny     '発注分類セレクトボックス1:"いずれかの発注分類に含まれる食材"(値=999999999)を追加する、0:追加しない
    Dim xintBumonFlagNoSelect           '部門セレクトボックス選択無し表示フラグ(0:表示しない、1:表示する、2:連動の直近の親(店舗)が選択無しの場合選択無しのみ)
    Dim xintBumonEnableNoConfig         '部門セレクトボックス未設定有効化フラグ(0:「未設定」を表示しない、1:「未設定」を表示する)
    Dim xKigyoCdCnt                     'FCｼﾞｰｻﾞｰSVRｵｰﾅｰ企業に紐付く企業件数
    Dim xKigyoData()                    'FCｼﾞｰｻﾞｰSVRｵｰﾅｰ企業に紐付く企業CD
    Dim xintBunruiTanaorosiKubunHattyu  '発注分類リスト表示設定ﾌﾗｸﾞ
    Dim xintShuturyokuTaniJudgeFlg      '出力単位表示非表示ﾌﾗｸﾞ
    Dim xintBunruiTanaorosiKubunJudgeFlg'現在庫数>0活性非活性ﾌﾗｸﾞ
    Dim xstrShimeYm                     '締年月
    Dim xintTanaorosiRironUseKubunFlg   '棚卸理論値使用区分ﾌﾗｸﾞ
    
    xintBunruiTanaorosiKubunHattyu   = 0
    xintShuturyokuTaniJudgeFlg       = 0
    xintBunruiTanaorosiKubunJudgeFlg = 0
    xintTanaorosiRironUseKubunFlg    = 0
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Response.End
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    apstrLogName                        = apRequestDataMap.GetStr("strLogName")
    apintFcMode                         = apRequestDataMap.GetInt("idSelect_Common_Mode", G_CON_FC_MODE_NORMAL)
    aplngKigyoCd                        = apRequestDataMap.GetLng("lngKigyo", 0)
    apintTenpoCd                        = apRequestDataMap.GetInt("intTenpo", apintLogonTenpoCd)    
    aplngOutputConf                     = P_CON_OUTPUT_CONF_ENTRY_A
    apintVarCode                        = P_CON_OUTPUT_VARCODE_TENPO
    apintHanseihinKubun                 = P_CON_HANSEIHIN_KUBUN_ALL
    apintIncludeKeihiKamokuShokuzai     = P_CON_INCLUDE_KEIHI_KAMOKU_SHOKUZAI_INCLUDE
    apintMonthOfNoUseForFilter          = cfTryCLng(Request.Cookies("intMonthOfNoUseForFilter"), 1)

    apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Response.End
    End If

    '--------------------------------------------------
    ' 画面制御
    '--------------------------------------------------
    Select Case apintFcMode  
    Case G_CON_FC_MODE_SEE
        ' 企業情報取得(FCｼﾞｰ)
        Call asGetKigyoCdSee(xKigyoCdCnt, xKigyoData)

    Case G_CON_FC_MODE_SER
        ' 企業情報取得(FCｻﾞｰ)
        Call asGetKigyoCdSer(xKigyoCdCnt, xKigyoData)

    Case G_CON_FC_MODE_SVR
        ' 部門リスト、発注分類リスト情報取得(SVR)
        Call asGetListSvr()
        ' 企業情報取得(SVR)
        Call asGetKigyoCdSvr(xKigyoCdCnt, xKigyoData)

    End Select

    ' 画面表示判定        
    Call asJudgeDisplay()

    ' 対象開始日、対象終了日設定
    Call asTaisyoYm()

    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    Call asMain_Preview()
    
    '--------------------------------------------------
    'M_発注ｺﾝﾄﾛｰﾙのデータ取得(発注分類表示制御使用ﾌﾗｸﾞ_部門：発注分類リスト制御)
    '--------------------------------------------------
    Select Case apintFcMode  
    Case G_CON_FC_MODE_SEE
        aplngKigyoCd = aplngKigyoCd
    Case G_CON_FC_MODE_SER
        aplngKigyoCd = aplngKigyoCd
    Case G_CON_FC_MODE_SVR
        aplngKigyoCd = aplngKigyoCdSvr
    End Select
    Call afGetHacchuBunruiBindBumonKubun(aplngKigyoCd, apintHacchuBunruiBindBumonKubun)

    '--------------------------------------------------
    ' DB接続解除
    '--------------------------------------------------
    Call cfCloseDatabase
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Call asCreateJSON_Preview()
    Set apRequestDataMap = Nothing
    
    
Sub asMain_Preview()
'************************************************************************
'*  関数名      : Sub asMain_Preview()
'*  機能概要    : 画面制御用ﾃﾞｰﾀ設定
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.27 新規作成 by 田中
'************************************************************************
    
    '発注分類リスト制御：分類別棚卸区分
    Select Case xintBunruiTanaorosiKubunHattyu
    Case 0 '分類別棚卸を実施しない
        xintHattyuEnableNotIncluded = 1
        xintHattyuEnableIncludedAny = 1
    Case 1 '分類別棚卸を実施する
        xintHattyuEnableNotIncluded = 1
        xintHattyuEnableIncludedAny = 0
    Case Else
        xintHattyuEnableNotIncluded = 1
        xintHattyuEnableIncludedAny = 0
    End Select
    '出力単位表示非表示制御(FCｼﾞｰｻﾞｰ時)
    apintBunruiTanaorosiKubun = xintBunruiTanaorosiKubunHattyu

    '部門リスト制御：棚卸実施区分
    Select Case xintTanaorosiJissiKubun
    Case 1 '部門単位
        xintBumonFlagNoSelect = 1
        xintBumonEnableNoConfig = 0
    Case 2 '店舗単位
        xintBumonFlagNoSelect = 1
        xintBumonEnableNoConfig = 1
    Case Else
        xintBumonFlagNoSelect = 1
        xintBumonEnableNoConfig = 0
    End Select
        
End Sub


Sub asGetListSvr()
'************************************************************************
'*  関数名      : Sub asGetListSvr()
'*  機能概要    : SVRの場合、部門/発注分類セレクトボックス用のデータを取得
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.27 新規作成 by 田中
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode    
	Set xParameterList = New ParameterList
    
    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & "     M_発注ｺﾝﾄﾛｰﾙ.企業CD "
    xSql = xSql & "    ,MAX(発注分類表示制御使用ﾌﾗｸﾞ_部門) "
    xSql = xSql & " FROM M_発注ｺﾝﾄﾛｰﾙ WITH(NOLOCK) "
    
    '店舗情報のSQL(店舗ログイン時以外)
    If Not apblnIsTenpo Then
	    '店舗情報のSQL
	    xSql = xSql & " INNER JOIN ( "
	    xSql = xSql &       cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, aplngKigyoCd, apintTenpoCd, xParameterList)
		xSql = xSql & "     ) AS WK_選択店舗"
		xSql = xSql & "     ON WK_選択店舗.企業CD = [M_発注ｺﾝﾄﾛｰﾙ].[企業CD]"
	Else
		xSql = xSql & " WHERE M_発注ｺﾝﾄﾛｰﾙ.企業CD = ? "
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD:Numeric(8, 0)
	End If
	
	xSql = xSql & " GROUP BY M_発注ｺﾝﾄﾛｰﾙ.企業CD "
    

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "asGetListSvr(kensakuAjax_redisplay.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        aplngKigyoCd = aparrRecordTbl(0, 0)  
    Case SQL_DATA_NONE
        Erase aparrRecordTbl
    Case Else
        'SQL_NG
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Sub
    End Select

End Sub


Sub asGetKigyoCdSee(ByRef rKigyoCnt , ByRef rKigyoData())
'************************************************************************
'*  関数名      : Sub asGetKigyoCdSee()
'*  機能概要    : FCｼﾞｰﾛｸﾞｲﾝ時にFCｵｰﾅｰ企業の全店舗企業CD取得処理
'*  引数        : ByRef rKigyoCnt  : 取得企業件数(OUT)
'*              : ByRef rKigyoData : 取得企業情報(OUT)
'*  備考        : 
'*  更新履歴    : Rev 15.2.27 新規作成 by 田中
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
	Set xParameterList = New ParameterList
    
    xSql = ""
    xSql = xSql & " SELECT DISTINCT "
    xSql = xSql & "     M_店舗.企業CD "
    xSql = xSql & "    ,M_在庫ｺﾝﾄﾛｰﾙ.分類別棚卸区分 "
    xSql = xSql & "    ,M_在庫ｺﾝﾄﾛｰﾙ.棚卸実施区分 "
    xSql = xSql & "    ,M_在庫ｺﾝﾄﾛｰﾙ.棚卸理論値使用区分 "
	xSql = xSql & "    ,row_number() OVER (ORDER BY M_店舗.企業CD, M_店舗.店舗CD) AS 表示順"
    xSql = xSql & "    ,M_在庫ｺﾝﾄﾛｰﾙ.締年月 "
    xSql = xSql & " FROM M_店舗 WITH(NOLOCK) "
    xSql = xSql & " LEFT JOIN M_在庫ｺﾝﾄﾛｰﾙ WITH(NOLOCK) "
    xSql = xSql & " ON M_店舗.企業CD = M_在庫ｺﾝﾄﾛｰﾙ.企業CD "
    xSql = xSql & " WHERE M_店舗.FCｵｰﾅｰ企業CD = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD:Numeric(8, 0)
    xSql = xSql & " AND M_店舗.真FC区分 = 1 "

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, rKigyoCnt, rKigyoData, "asGetKigyoCdSee(kensakuAjax_redisplay.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        Erase rKigyoData
    Case Else
        'SQL_NG
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Sub
    End Select	
    
End Sub


Sub asGetKigyoCdSer(ByRef rKigyoCnt , ByRef rKigyoData())
'************************************************************************
'*  関数名      : Sub asGetKigyoCdSer()
'*  機能概要    : FCｻﾞｰﾛｸﾞｲﾝ時にFCｵｰﾅｰ企業の全店舗企業CD取得処理
'*  引数        : ByRef rKigyoCnt  : 取得企業件数(OUT)
'*              : ByRef rKigyoData : 取得企業情報(OUT)
'*  備考        : 
'*  更新履歴    : Rev 15.2.27 新規作成 by 田中
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
	Set xParameterList = New ParameterList
    
    xSql = ""
    xSql = xSql & " SELECT DISTINCT "
    xSql = xSql & "     TMP店舗.企業CD "
    xSql = xSql & "    ,M_在庫ｺﾝﾄﾛｰﾙ.分類別棚卸区分 "
    xSql = xSql & "    ,M_在庫ｺﾝﾄﾛｰﾙ.棚卸実施区分 "
    xSql = xSql & "    ,M_在庫ｺﾝﾄﾛｰﾙ.棚卸理論値使用区分 "
	xSql = xSql & "    ,row_number() OVER (ORDER BY CASE WHEN TMP店舗.企業CD = ? THEN 0 ELSE TMP店舗.企業CD END, TMP店舗.店舗CD) AS 表示順 "
    xSql = xSql & "    ,M_在庫ｺﾝﾄﾛｰﾙ.締年月 "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD:Numeric(8, 0)
	xSql = xSql & "FROM "
	xSql = xSql & "(SELECT"
	xSql = xSql & "     M_店舗.企業CD"
	xSql = xSql & "    ,M_店舗.店舗CD"
	xSql = xSql & " "
	xSql = xSql & "FROM M_店舗 WITH(NOLOCK) "
	xSql = xSql & " LEFT JOIN M_企業 WITH(NOLOCK) "
	xSql = xSql & " ON M_店舗.企業CD = M_企業.企業CD"
	xSql = xSql & " "
	xSql = xSql & "WHERE M_店舗.企業CD = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD:Numeric(8, 0)
	xSql = xSql & " "
	xSql = xSql & "UNION"
	xSql = xSql & " "
	xSql = xSql & "SELECT"
	xSql = xSql & "     M_店舗.企業CD"
	xSql = xSql & "    ,M_店舗.店舗CD"
	xSql = xSql & " "
	xSql = xSql & "FROM M_店舗 WITH(NOLOCK) "
	xSql = xSql & " LEFT JOIN M_企業 WITH(NOLOCK) "
	xSql = xSql & " ON M_店舗.企業CD = M_企業.企業CD"
	xSql = xSql & " WHERE FCｻﾞｰ企業CD = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD:Numeric(8, 0)
	xSql = xSql & " AND M_店舗.真FC区分 = 1"	                    '←念のため、真FC区分も条件に追加
	xSql = xSql & ") TMP店舗"
    xSql = xSql & " LEFT JOIN M_在庫ｺﾝﾄﾛｰﾙ WITH(NOLOCK) "
    xSql = xSql & " ON TMP店舗.企業CD = M_在庫ｺﾝﾄﾛｰﾙ.企業CD "

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, rKigyoCnt, rKigyoData, "asGetKigyoCdSer(kensakuAjax_redisplay.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        Erase rKigyoData
    Case Else
        'SQL_NG
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Sub
    End Select    
    
End Sub


Sub asGetKigyoCdSvr(ByRef rKigyoCnt , ByRef rKigyoData())
'************************************************************************
'*  関数名      : Sub asGetKigyoCdSvr()
'*  機能概要    : SVRﾛｸﾞｲﾝ時にSVR企業の全店舗企業CD取得処理
'*  引数        : ByRef rKigyoCnt  : 取得企業件数(OUT)
'*              : ByRef rKigyoData : 取得企業情報(OUT)
'*  備考        : 
'*  更新履歴    : Rev 15.2.27 新規作成 by 田中
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
	Set xParameterList = New ParameterList
    
    xSql = ""
    xSql = xSql & " SELECT DISTINCT "
    xSql = xSql & "     M_店舗.企業CD "
    xSql = xSql & "    ,M_在庫ｺﾝﾄﾛｰﾙ.分類別棚卸区分 "
    xSql = xSql & "    ,M_在庫ｺﾝﾄﾛｰﾙ.棚卸実施区分 "
    xSql = xSql & "    ,M_在庫ｺﾝﾄﾛｰﾙ.棚卸理論値使用区分 "
	xSql = xSql & "    ,row_number() OVER (ORDER BY CASE WHEN M_店舗.企業CD = ? THEN 0 ELSE M_店舗.企業CD END, M_店舗.店舗CD) AS 表示順"
    xSql = xSql & "    ,M_在庫ｺﾝﾄﾛｰﾙ.締年月 "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD:Numeric(8, 0)
    xSql = xSql & " FROM M_店舗 WITH(NOLOCK) "
    xSql = xSql & " INNER JOIN M_企業 WITH(NOLOCK) "
    xSql = xSql & " ON M_店舗.企業CD = M_企業.企業CD "
    xSql = xSql & " LEFT JOIN M_在庫ｺﾝﾄﾛｰﾙ WITH(NOLOCK) "
    xSql = xSql & " ON M_店舗.企業CD = M_在庫ｺﾝﾄﾛｰﾙ.企業CD "
    xSql = xSql & " WHERE EXISTS ( "
    xSql = xSql & " SELECT * FROM M_SVR担当店舗 WITH(NOLOCK) "
	xSql = xSql & " WHERE M_SVR担当店舗.企業CD = M_店舗.企業CD"
	xSql = xSql & " AND M_SVR担当店舗.店舗CD = M_店舗.店舗CD"
	xSql = xSql & " AND M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD = ?"
	xSql = xSql & " AND M_SVR担当店舗.ﾛｸﾞｲﾝﾕｰｻﾞID = ?"
	xSql = xSql & " ) "
	xSql = xSql & " ORDER BY 表示順 "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD:Numeric(8, 0)
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)		        'ﾛｸﾞｲﾝﾕｰｻﾞID…Varchar(8)
	
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, rKigyoCnt, rKigyoData, "asGetKigyoCdSvr(kensakuAjax_redisplay.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        Erase rKigyoData
    Case Else
        'SQL_NG
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Sub
    End Select    
    
End Sub


Sub asJudgeDisplay()
'************************************************************************
'*  関数名      : Sub asJudgeDisplay()
'*  機能概要    : FCｼﾞｰｻﾞｰ時、FCｵｰﾅｰ企業に紐付く企業のM_在庫ｺﾝﾄﾛｰﾙ情報で画面表示制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.27 新規作成 by 田中
'************************************************************************
    Dim xIdx
    
    '取得企業の表示制御ﾌﾗｸﾞｾｯﾄ
    For xIdx = 0 to xKigyoCdCnt - 1

        '分類別棚卸区分が1以外の企業があるとき、表示(1)
	    xintBunruiTanaorosiKubun    = cfTryCLng(xKigyoData(1,xIdx), 0)
        If cfTryCLng(xKigyoData(1,xIdx), 0) <> 1 Then
            xintShuturyokuTaniJudgeFlg = 1
        End If

        '棚卸理論値使用区分が0以外の企業があるとき、表示(1)
        If cfTryCLng(xKigyoData(3,xIdx), 0) = 1 Then
            xintTanaorosiRironUseKubunFlg = 1
        End If
        
        Select Case apintFcMode  
        Case G_CON_FC_MODE_SEE, G_CON_FC_MODE_SER
            '選択された企業の出力単位の活性/非活性の制御情報を取得
            if CLng(aplngKigyoCd) = CLng(xKigyoData(0,xIdx)) Then
		        xintBunruiTanaorosiKubunHattyu      = cfTryCLng(xKigyoData(1,xIdx), 0)
		        xintBunruiTanaorosiKubunJudgeFlg    = cfTryCLng(xKigyoData(1,xIdx), 0)
		        xintTanaorosiJissiKubun             = cfTryCLng(xKigyoData(2,xIdx), 0)
		        xintTanaorosiRironUseKubun          = cfTryCLng(xKigyoData(3,xIdx), 0)
		        apstrShimeYmFc                      = cfTryCStr(xKigyoData(5,xIdx))
		        if apstrShimeYmFc <> "" Then
    		        apstrShimeYmFc2                     = DateAdd("m",3,apstrShimeYmFc)
    		    Else
    		        apstrShimeYmFc2                     = DateAdd("m",3,Left(cfFormatDateYMD(Now), 7))
		        End If
		        xstrShimeYm                         = cfTryCStr(xKigyoData(5,xIdx))
		        if xstrShimeYm = "" Then
    		        xstrShimeYm                     = DateAdd("m",3,Left(cfFormatDateYMD(Now), 7))
		        End If
            End If
        Case G_CON_FC_MODE_SVR
            '選択された店舗の所属企業の出力単位の活性/非活性の制御情報を取得
            if CLng(apintTenpoCd) = CLng(xKigyoData(4,xIdx)) Then
		        xintBunruiTanaorosiKubunHattyu      = cfTryCLng(xKigyoData(1,xIdx), 0)
		        xintBunruiTanaorosiKubunJudgeFlg    = cfTryCLng(xKigyoData(1,xIdx), 0)
		        xintTanaorosiJissiKubun             = cfTryCLng(xKigyoData(2,xIdx), 0)
		        xintTanaorosiRironUseKubun          = cfTryCLng(xKigyoData(3,xIdx), 0)
		        apstrShimeYmFc                      = cfTryCStr(xKigyoData(5,xIdx))
		        if apstrShimeYmFc <> "" Then
    		        apstrShimeYmFc2                     = DateAdd("m",3,apstrShimeYmFc)
    		    Else
    		        apstrShimeYmFc2                     = DateAdd("m",3,Left(cfFormatDateYMD(Now), 7))
		        End If
		        aplngKigyoCdSvr                     = CLng(xKigyoData(0,xIdx))
		        xstrShimeYm                         = cfTryCStr(xKigyoData(5,xIdx))
		        if xstrShimeYm = "" Then
    		        xstrShimeYm                     = DateAdd("m",3,Left(cfFormatDateYMD(Now), 7))
		        End If
            End If
        End Select        
    Next

End Sub


Sub asTaisyoYm()
'************************************************************************
'*  関数名      : Sub asTaisyoYm()
'*  機能概要    : FCｼﾞｰｻﾞｰSVR時、各企業の締年月から対象開始日、対象終了日をセット
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.27 新規作成 by 田中
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
    Dim xstrStartDay

    '--------------------------------------------------
    'M_企業情報(決算日＆月度ﾌﾗｸﾞ)を取得
    '--------------------------------------------------
    If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg)) Then
        Exit Sub
    End If

    '--------------------------------------------------
    '出力対象期間FROMを取得
    '--------------------------------------------------
    Call csGetGetudoDate(xstrShimeYm, apintKessanDay, apintGatsudoFlg, apstrStartDay, apstrEndDay)
    '対象From
    apstrTaisyoFrom = DateAdd("d", 1, apstrEndDay)
    apstrTaisyoFrom = Datepart("yyyy",apstrTaisyoFrom) & "/" & right("0" & Datepart("m",apstrTaisyoFrom),2) & "/" & right("0" & apstrTaisyoFrom, 2)
    
    '--------------------------------------------------
    '出力対象期間TOを取得
    '--------------------------------------------------
    xstrStartDay = DateAdd("m", 2, apstrEndDay)
    Call csGetGetudoDate(xstrStartDay, apintKessanDay, apintGatsudoFlg, apstrStartDay, apstrEndDay)
    '対象To
    apstrTaisyoTo = apstrEndDay
    
End Sub


Sub asCreateJSON_Preview()
'************************************************************************
'*  関数名      : Sub asCreateJSON_Preview()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.27 新規作成 by 田中
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
    Dim xMessage
    Select Case apintResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        'メッセージなし
        xMessage = ""
    Case G_CON_RESULT_CODE_NO_DATA
        '"在庫基本マスタが登録されていません。"
        xMessage = Replace(MSG_INF005, "{0}", "在庫基本")
    Case G_CON_RESULT_CODE_NG
        'サーバーエラーです。
        xMessage = MSG_ERR057
    Case Else
        '"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
        xMessage = MSG_ERR001
    End Select

    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "intResultCode"                        : <% cwStr(apintResultCode) %>
,"intBunruiTanaorosiKubun"              : <% cwStr(cfNullToDefault(xintBunruiTanaorosiKubun,0)) %>
,"intHattyuEnableNotIncluded"           : <% cwStr(cfNullToDefault(xintHattyuEnableNotIncluded,0)) %>
,"intHattyuEnableIncludedAny"           : <% cwStr(cfNullToDefault(xintHattyuEnableIncludedAny,0)) %>
,"intTanaorosiJissiKubun"               : <% cwStr(cfNullToDefault(xintTanaorosiJissiKubun,0)) %>
,"intBumonFlagNoSelect"                 : <% cwStr(cfNullToDefault(xintBumonFlagNoSelect,0)) %>
,"intBumonEnableNoConfig"               : <% cwStr(cfNullToDefault(xintBumonEnableNoConfig,0)) %>
,"intTanaorosiRironUseKubun"            : <% cwStr(cfNullToDefault(xintTanaorosiRironUseKubun,0)) %>
,"intShuturyokuTaniJudgeFlg"            : <% cwStr(cfNullToDefault(xintShuturyokuTaniJudgeFlg,0)) %>
,"intBunruiTanaorosiKubunJudgeFlg"      : <% cwStr(cfNullToDefault(xintBunruiTanaorosiKubunJudgeFlg,0)) %>
,"intTanaorosiRironUseKubunFlg"         : <% cwStr(cfNullToDefault(xintTanaorosiRironUseKubunFlg,0)) %>
,"strShimeYmFc"                         : "<% cwStr(apstrShimeYmFc) %>"
,"strShimeYmFc2"                        : "<% cwStr(apstrShimeYmFc2) %>"
,"lngKigyoCdSvr"                        : "<% cwStr(aplngKigyoCdSvr) %>"
,"strTaisyoFrom"                        : "<% cwStr(apstrTaisyoFrom) %>"
,"strTaisyoTo"                          : "<% cwStr(apstrTaisyoTo) %>"
}
<%
End Sub
%>
