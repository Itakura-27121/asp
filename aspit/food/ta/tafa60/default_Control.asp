<!-- default_Control.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: default_Control.asp
'*	機能概要		: 売上データダウンロード：DBアクセス等の関数群
'*	備考			: 
'*  更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'*  更新履歴		: Rev 16.8.18  変数名の修正(No.16_021 売上データダウンロードの汎用項目追加（#218)) by 藤本
'*                  : Rev 17.2.3   No.16_071 売上データダウンロード検索条件制御 by 江崎
'*                  : Rev 18.6.20  No.18_019  売上データダウンロード項目追加の件(s-843) by 藤本
'*                  : Rev 18.8.2   No.18_034 売上データダウンロード項目追加の件②(s-853) by 松尾み
'*                  : Rev 19.9.12  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 白水
'*                  : Rev 20.12.25 No.219 【保守】携帯の検品画面に本部単価合計が表示されている by 松尾
'*                  : Rev 21.6.25  No.208 NEC集信売上区分取込処理拡張の件（s-1087） by 倉元
'*                  : Rev 22.3.3   No.213 ポケットフーズ様専用画面ブラウザ対応（s-1090）by tamura
'*	             	: Rev 22.11.24  V2A9-372 クレジット会社別、金券別の売上データダウンロード機能追加（s-1163） by 中間
'*	             	: Rev 24.3.8   V2A9-964 売上日報データにTEC専用項目を追加する件（s-1276） 新規作成 by 白水
'*                  : Rev 25.7.10  V2A9-1219 売上データダウンロード 値引区分16～91追加（s-1413）by 藤原
'************************************************************************



'************************************************************************
'*----- ダウンロード画面固有
'************************************************************************

Function afGetDLPatternList(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetDLPatternList
'*	機能概要		: パターンリストの取得処理
'*	引数			: ByRef rListTbl：リストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'*  				: Rev 16.8.18  afGetPatternListと統合(No.16_021 売上データダウンロードの汎用項目追加（#218)) by 藤本
'*                  : Rev 17.2.3   No.16_071 売上データダウンロード検索条件制御 by 江崎
'*                  : Rev 20.12.25 No.219 【保守】携帯の検品画面に本部単価合計が表示されている by 松尾
'************************************************************************
Dim xParameterList
Dim xStr
Dim xResultCode

	afGetDLPatternList = False
	

	Set xParameterList = New ParameterList

    'SQL文
    xStr = "SELECT"
    xStr = xStr & " ﾊﾟﾀｰﾝCD"
    xStr = xStr & ",ﾊﾟﾀｰﾝ名称"
    xStr = xStr & ",DLﾌｧｲﾙ名"
    xStr = xStr & ",企業CD"
    xStr = xStr & ",区分"
    '企業CD＞０ かつ（特定ユーザID＝'' または ログオンユーザ）の場合
    xStr = xStr & ",CASE WHEN 企業CD > 0 "
    xStr = xStr & "      THEN CASE WHEN (特定ﾕｰｻﾞID = '' OR 特定ﾕｰｻﾞID = ?) "
    xStr = xStr & "                THEN 2 "
    xStr = xStr & "                ELSE 1 END "
    xStr = xStr & "      ELSE 0 END AS 編集可否区分"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)
    xStr = xStr & ",店舗日付件数制御"
    xStr = xStr & ",対象Viewﾃｰﾌﾞﾙ名"
    xStr = xStr & " FROM M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ"
    xStr = xStr & " WHERE "
    xStr = xStr & "  ([企業CD] = 0 "
    xStr = xStr & "  OR ( [企業CD] = ? AND FCMode = ? "
 	Call xParameterList.AddNumeric(apstrLogonKigyoCd, 8, 0)
 	Call xParameterList.AddNumeric(apintFcMode, 1, 0)
    xStr = xStr & "       AND (    [DL対象] = 0 "
    xStr = xStr & "            OR ([DL対象] = 1 AND [店舗CD] = ? )"
 	Call xParameterList.AddNumeric(apstrLogonTenpoCd, 8, 0)
    xStr = xStr & "            OR ([DL対象] = 2 AND [特定ﾕｰｻﾞID] = ? )"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)
    xStr = xStr & "       ) "
    xStr = xStr & "  )) "
    '【保守】暫定対応：企業CD = 1517045 の店舗ユーザには FL管理用データ を表示しない
    xStr = xStr & "  AND (対象Viewﾃｰﾌﾞﾙ名 <> 'VA_FL管理用データ' OR ? <> 1517045 OR ? = 9999) "
    Call xParameterList.AddNumeric(apstrLogonKigyoCd, 8, 0)
    Call xParameterList.AddNumeric(apstrLogonTenpoCd, 8, 0)
    xStr = xStr & " ORDER BY"
    xStr = xStr & " 企業CD DESC"
    xStr = xStr & " ,表示順"
    xStr = xStr & " ,ﾊﾟﾀｰﾝ名称"
    xStr = xStr & " ,ﾊﾟﾀｰﾝCD"

    xResultCode = cfSelectArrayData_CPT(xStr, xParameterList, rListCnt, rListTbl, "afGetDLPatternList(default_Control.asp)", apstrPGID, apblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		'SQL_SUCCESS
		Set xParameterList = Nothing
		afGetDLPatternList = True
    Case SQL_DATA_NONE
		Set xParameterList = Nothing
		Erase rListTbl
		rListCnt = 0
		afGetDLPatternList = True
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
        Else
        End If
		Set xParameterList = Nothing
		apstrMessage = MSG_ERR001
		Exit Function
    End Select
	
End Function

'************************************************************************
'*----- 表示用名称関連
'************************************************************************

'************************************************************************
'*----- パターン設定画面固有
'************************************************************************

Function afGetPatternInfoData(ByRef rListTbl(), ByRef rListCnt, ByRef rViewName)
'************************************************************************
'*	関数名			: Function afGetPatternInfoData
'*	機能概要		: パターン情報の取得処理
'*	引数			: ByRef rListTbl：パターン情報データ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*					: ByRef rViewName：対象Viewﾃｰﾌﾞﾙ名(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'*                  : Rev 25.7.18  V2A9-1219 売上データダウンロード 値引区分16～91追加（s-1413）by 藤原
'************************************************************************
Dim xParameterList
Dim xResultCode
    	
	afGetPatternInfoData = False

	Set xParameterList = New ParameterList
	
	xStr = "SELECT"
	xStr = xStr & " [ﾊﾟﾀｰﾝ名称]"
	xStr = xStr & ",[出力形式]"
	xStr = xStr & ",[ﾍｯﾀﾞ出力有無]"
	xStr = xStr & ",[DLﾌｧｲﾙ名]"
    If Request("hidPatternCd") = 1 and afGetNebikikubun16ikouhyoujiFlg(Session("WK_ComCd")) Then
        'VA_日報ﾃﾞｰﾀ(パターンCd:1)かつ値引区分表示ﾌﾗｸﾞONの場合、Viewの切り替え
        xStr = xStr & ",'VA_日報ﾃﾞｰﾀ_値引明細2拡張' AS [対象Viewﾃｰﾌﾞﾙ名]"
    Else
        xStr = xStr & ",[対象Viewﾃｰﾌﾞﾙ名]"
    End If
	xStr = xStr & ",[区分]"
	xStr = xStr & ",[DL対象]"
	xStr = xStr & ",[店舗日付件数制御]"
	xStr = xStr & " FROM"
	xStr = xStr & " M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ"
	
	xStr = xStr & " WHERE ﾊﾟﾀｰﾝCD = ? "
	Call xParameterList.AddNumeric(Request("hidPatternCd"), 4, 0)
	
    xResultCode = cfSelectArrayData_CPT(xStr, xParameterList, rListCnt, rListTbl, "afGetPatternInfoData(default_Control.asp)", apstrPGID, apblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		rViewName = rListTbl(4, 0)
    Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
        Else
        End If
		Set xParameterList = Nothing
		apstrMessage = MSG_ERR001
		Exit Function
    End Select
	
	Set xParameterList = Nothing
	afGetPatternInfoData = True
	
End Function

Function afGetColumnMotoList(ByRef rListTbl(), ByRef rListCnt, ByVal vViewName)
'************************************************************************
'*	関数名			: Function afGetColumnMotoList
'*	機能概要		: 選択元項目リストの取得処理
'*	引数			: ByRef rListTbl：リストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*					: ByVal vViewName：ビュー名(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'*  更新履歴		: Rev 16.8.18  計算式のSELECT文をUNION句に追加 by 藤本
'*                  : Rev 21.6.25  No.208 NEC集信売上区分取込処理拡張の件（s-1087） by 倉元
'*	             	: Rev 24.3.8   V2A9-964 売上日報データにTEC専用項目を追加する件（s-1276） 新規作成 by 白水
'*                  : Rev 25.7.10  V2A9-1219 売上データダウンロード 値引区分16～91追加（s-1413）by 藤原
'*                  : Rev 25.10.1  V2A9-1219 売上データダウンロード 値引区分16～91追加（s-1413）help-14543対応 by 藤原
'************************************************************************
Dim xParameterList
Dim xResultCode

    afGetColumnMotoList = False

    If vViewName = "VA_日報ﾃﾞｰﾀ" Then
        If afGetNebikikubun16ikouhyoujiFlg(Session("WK_ComCd")) Then
            'vViewName=VA_日報ﾃﾞｰﾀの時に作成したパターンを値引区分表示ﾌﾗｸﾞ=1の状態で複写/編集する場合、Viewの切り替え
            '値引区分16以降表示ﾌﾗｸﾞ=0であっても、値引区分16以降表示ﾌﾗｸﾞ=1の時に複写されたパターンの場合は、
            '値引区分16以降の項目が表示される。（値引区分16以降表示ﾌﾗｸﾞ=1→0の変更を認めない運用で回避する）
            vViewName = "VA_日報ﾃﾞｰﾀ_値引明細2拡張"
        End If
    End If

    'SQL文
    xStr = "SELECT"
    xStr = xStr & " TMP.固定値区分"
    xStr = xStr & ",TMP.項目名"
    xStr = xStr & ",TMP.項目型"
    xStr = xStr & ",TMP.column_id"
    xStr = xStr & ",TMP.ﾌｫｰﾏｯﾄ対象"
    xStr = xStr & ",TMP.ソート用"
    xStr = xStr & " FROM"
    xStr = xStr & " (SELECT"
    xStr = xStr & " 4 AS 固定値区分"
    xStr = xStr & ",'ダミー項目' AS 項目名"
    xStr = xStr & ",1 AS 項目型"
    xStr = xStr & ",0 AS column_id"
    xStr = xStr & ",1 AS ﾌｫｰﾏｯﾄ対象"
    xStr = xStr & ",1 AS ソート用"
    xStr = xStr & " ) AS TMP"
    xStr = xStr & " UNION"
    xStr = xStr & " SELECT"
    xStr = xStr & " 5 AS 固定値区分"
    xStr = xStr & ",'計算式' AS 項目名"
    xStr = xStr & ",0 AS 項目型"
    xStr = xStr & ",0 AS column_id"
    xStr = xStr & ",0 AS ﾌｫｰﾏｯﾄ対象"
    xStr = xStr & ",2 AS ソート用"
    xStr = xStr & " UNION"
    xStr = xStr & " SELECT"
    xStr = xStr & " 0 AS 固定値区分"
    xStr = xStr & ",sys.columns.name AS 項目名"
    xStr = xStr & ",(CASE sys.columns.system_type_id WHEN 56 THEN 0 WHEN 60 THEN 0 WHEN 108 THEN 0 ELSE 1 END) AS 項目型" '型情報詳細はsys.types参照
    xStr = xStr & ",sys.columns.column_id"
    xStr = xStr & ",M_DL項目設定.項目型 AS ﾌｫｰﾏｯﾄ対象"
    xStr = xStr & ",3 AS ソート用"
    xStr = xStr & " FROM sys.columns"
    xStr = xStr & " LEFT JOIN sys.objects"
    xStr = xStr & " ON sys.objects.object_id = sys.columns.object_id"
    xStr = xStr & " LEFT JOIN M_DL項目設定"
    xStr = xStr & " ON M_DL項目設定.ﾃｰﾌﾞﾙ名 = sys.objects.name"
    xStr = xStr & " AND M_DL項目設定.項目名 = sys.columns.name"
    xStr = xStr & " WHERE sys.objects.name = '" & vViewName & "'"
    xStr = xStr & " AND sys.columns.name <> 'SESSIONID'"
    xStr = xStr & " AND sys.columns.name <> '作成日時'"
    xStr = xStr & " AND sys.columns.name <> 'ｻｰﾊﾞｰ名'"
    xStr = xStr & " AND sys.columns.name <> 'ﾕｰｻﾞID'"
    xStr = xStr & " AND sys.columns.name <> '更新日付'"
    If vViewName = "VA_日報ﾃﾞｰﾀ" or vViewName = "VA_日報ﾃﾞｰﾀ_値引明細2拡張" Then
        If afGetHihyojiFlg(Session("WK_ComCd")) = 0 Then
            xStr = xStr & "   AND sys.columns.name  NOT IN (SELECT 項目名 FROM MNT_売上基本_支払明細2非表示項目 WITH (NOLOCK) "
            xStr = xStr & "                                   WHERE ﾃｰﾌﾞﾙ名='VA_日報ﾃﾞｰﾀ') "
        End If
        'TECPOS利用フラグが0:利用しない時
        If apTecPosUseFlg = 0 Then
            If vViewName = "VA_日報ﾃﾞｰﾀ" Then
                'vViewName=VA_日報ﾃﾞｰﾀの時、TEC専用項目(350（店内飲食合計内税抜）～372（テイクアウトのみ取引客数)を非表示にする
                xStr =xStr & " AND " & P_CON_SQL_PARTS_HIDE_TEC_COLUMNS
            ELSE
                'vViewName=VA_日報ﾃﾞｰﾀ_値引明細2拡張の時、TEC専用項目(502（店内飲食合計内税抜）～524（テイクアウトのみ取引客数)を非表示にする
                xStr =xStr & " AND sys.columns.column_id NOT BETWEEN 502 AND 524"
            End If
        End If
    End If
    xStr = xStr & " ORDER BY ソート用, column_id"

    xResultCode = cfSelectArrayData_CPT(xStr, Nothing, rListCnt, rListTbl, "afGetColumnMotoList(default_Control.asp)" , apstrPGID, apblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        Erase rListTbl
        rListCnt = 0
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
        Else
        End If
        apstrMessage = MSG_ERR001
        apstrDetail = "afGetColumnMotoList(default_Control.asp):" & Err.Description & "【SQL】" & xStr
        Call asErrorLogTxt(apstrDetail)
        Exit Function
    End Select

    afGetColumnMotoList = True

End Function

Function afGetTorikomiKanriKobetuSetteiCheck(ByVal vKigyoCD,ByVal vTenpoCD)
'************************************************************************
'*	関数名			: Function afGetTorikomiKanriKobetuSetteiCheck
'*	機能概要		: M_売上ﾃﾞｰﾀ取込管理で店舗個別設定が存在してるかをチェック
'*	引数			: ByVal vKigyoCD：対象企業CD
'*	    			: ByVal vTenpoCD：対象店舗CD
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴	    : Rev 24.3.8   V2A9-964 売上日報データにTEC専用項目を追加する件（s-1276） 新規作成 by 白水
'************************************************************************
    Dim xSql
    Dim rValue
    afGetTorikomiKanriKobetuSetteiCheck = False
	'SQL文
    xSql = " SELECT"
	xSql = xSql & " 1 "
	xSql = xSql & " FROM [M_売上ﾃﾞｰﾀ取込管理] AS 店舗個別設定 WITH (NOLOCK) "
	xSql = xSql & " WHERE [企業CD] = " & vKigyoCD
    xSql = xSql & " AND [店舗CD] = " & vTenpoCD
    	
	Select Case cfGetSearchData(xSql, rValue, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetTorikomiKanriKobetuCheck(pattern_Control.asp):" & err.Description & "【SQL】" & xSql
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		apTorikomiKanriKobetuSetteiUseFlg = 0
	Case Else
		'SQL_SUCCESS
	    apTorikomiKanriKobetuSetteiUseFlg = 1
	End Select
    afGetTorikomiKanriKobetuSetteiCheck = True

End Function


Function afGetTecPosUseCheck(ByVal vKigyoCD,ByVal vTenpoCD)
'************************************************************************
'*	関数名			: Function afGetTecPosUseCheck
'*	機能概要		: TECPOS利用かどうかをチェック
'*	引数			: ByVal vKigyoCD：対象企業CD
'*	    			: ByVal vTenpoCD：対象店舗CD
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴	    : Rev 24.3.8   V2A9-964 売上日報データにTEC専用項目を追加する件（s-1276） 新規作成 by 白水
'************************************************************************
    Dim xSql
    Dim rValue
    afGetTecPosUseCheck = False
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " 1 "
	xSql = xSql & " FROM [M_売上ﾃﾞｰﾀ取込管理] WITH (NOLOCK) "
	xSql = xSql & " WHERE [企業CD] = " & vKigyoCD
    If apblnIsTenpo Then
        If apTorikomiKanriKobetuSetteiUseFlg Then
            '店舗個別設定をチェック
            xSql = xSql & " AND [店舗CD] = " & vTenpoCD
        Else
            '全店設定をチェック
            xSql = xSql & " AND [店舗CD] = 0" 
        End If
    End If
	xSql = xSql & " AND [POS種別] = 0"
    	
	Select Case cfGetSearchData(xSql, rValue, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetTecPosUseCheck(pattern_Control.asp):" & err.Description & "【SQL】" & xSql
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		apTecPosUseFlg = 0
	Case Else
		'SQL_SUCCESS
	    apTecPosUseFlg = 1
	End Select
    afGetTecPosUseCheck = True

End Function

Function afGetHihyojiFlg(ByVal xKigyoCD)
'************************************************************************
'*	関数名			: Function afGetHihyojiFlg
'*	機能概要		: 支払明細2表示ﾌﾗｸﾞ取得処理
'*	引数			: ByRef KigyoCD：対象企業CD
'*	戻り値			: MAX(支払明細2表示ﾌﾗｸﾞ) 
'*	備考			:
'*	更新履歴		: Rev 21.6.29  新規作成 by 倉元
'************************************************************************
    Dim xSql
    Dim rValue
        	
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " ISNULL([支払明細2表示ﾌﾗｸﾞ],0) "
	xSql = xSql & " FROM [M_売上基本] WITH (NOLOCK) "
	xSql = xSql & " WHERE [企業CD] = " & xKigyoCD
    	
	Select Case cfGetSearchData(xSql, rValue, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetHihyojiFlg(pattern_Control.asp):" & err.Description & "【SQL】" & xSql
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		afGetHihyojiFlg = 0
	Case Else
		'SQL_SUCCESS
	    afGetHihyojiFlg = rValue
	End Select

End Function

Function afGetNebikikubun16ikouhyoujiFlg(ByVal xKigyoCD)
'************************************************************************
'*	関数名			: Function afGetNebikikubun16ikouhyoujiFlg
'*	機能概要		: 値引区分16以降表示ﾌﾗｸﾞ取得処理
'*	引数			: ByVal xKigyoCD：対象企業CD
'*	戻り値			: True:値引区分16以降を表示する、False:値引区分16以降を表示しない
'*	備考			:
'*	更新履歴		: Rev 25.7.10  V2A9-1219 売上データダウンロード 値引区分16～91追加（s-1413）by 藤原
'************************************************************************
Dim xSql
Dim rValue

    'SQL
    xSql = "SELECT"
    xSql = xSql & " [値引区分16以降表示ﾌﾗｸﾞ]"
    xSql = xSql & " FROM [M_売上基本] WITH (NOLOCK) "
    xSql = xSql & " WHERE [企業CD] = " & xKigyoCD

    Select Case cfGetSearchData(xSql, rValue, False)
    Case SQL_NG
        apstrMessage = MSG_ERR001
        apstrDetail = "afGetNebikikubun16ikouhyoujiFlg(default_Control.asp):" & err.Description & "【SQL】" & xSql
        Call asErrorLogTxt(apstrDetail)
        Exit Function
    Case SQL_DATA_NONE
        afGetNebikikubun16ikouhyoujiFlg = False
    Case Else
        'SQL_SUCCESS
        afGetNebikikubun16ikouhyoujiFlg = rValue
    End Select
     
End Function

Function afMakeWorkPatternDetailList()
'************************************************************************
'*	関数名			: Function afMakeWorkPatternDetailList
'*	機能概要		: パターン詳細リストワークの作成処理
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'*  				: Rev 16.8.18  計算式項目の追加,項目順の10倍表示 by 藤本
'*                  : Rev 18.8.2   No.18_034 売上データダウンロード項目追加の件②(s-853) by 松尾み
'*	             	: Rev 22.11.24  V2A9-372 クレジット会社別、金券別の売上データダウンロード機能追加（s-1163） by 中間
'************************************************************************
Dim xPatternKbn
Dim xPatternKbnName
Dim xValue
Dim xRecCnt
Dim xResultCode

Dim xParameterList
	
	afMakeWorkPatternDetailList = False
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xStr = "INSERT INTO [WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細]"
	xStr = xStr & "([SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[ｻｰﾊﾞｰ名]"
	xStr = xStr & ",[ﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[項目CD]"
	xStr = xStr & ",[wk項目順]"
	xStr = xStr & ",[ﾍｯﾀﾞ項目名]"
	xStr = xStr & ",[対象View項目名]"
	xStr = xStr & ",[項目型]"
	xStr = xStr & ",[ｼｽﾃﾑ項目型]"
	xStr = xStr & ",[固定出力区分]"
	xStr = xStr & ",[固定出力内容]"
	xStr = xStr & ",[出力桁数]"
	xStr = xStr & ",[出力小数点桁数]"
	xStr = xStr & ",[出力ﾌｫｰﾏｯﾄ]"
	xStr = xStr & ",[変換区分]"
	xStr = xStr & ",[ﾃﾞｰﾀ切捨て部分]"
	xStr = xStr & ",[ﾃﾞｰﾀ切捨て桁数]"
	xStr = xStr & ",[ﾃﾞｰﾀ切捨て方法]"
	xStr = xStr & ",[ｿｰﾄ優先順]"
	xStr = xStr & ",[ｿｰﾄ方法]"
	xStr = xStr & ",[集計対象]"
	xStr = xStr & ",[ﾌｫｰﾏｯﾄ対象]"
	xStr = xStr & ",[計算実施区分] "
	xStr = xStr & ",[計算View項目名1] "
	xStr = xStr & ",[計算View項目名2] "
	xStr = xStr & ",[計算View項目名3] "
	xStr = xStr & ",[計算View項目名4] "
	xStr = xStr & ",[計算View項目名5] "
    xStr = xStr & ",[計算View項目名6] "
	xStr = xStr & ",[計算演算子1] "
	xStr = xStr & ",[計算演算子2] "
	xStr = xStr & ",[計算演算子3] "
	xStr = xStr & ",[計算演算子4] "
    xStr = xStr & ",[計算演算子5] "
	xStr = xStr & ",[左括弧1] "
	xStr = xStr & ",[左括弧2] "
	xStr = xStr & ",[左括弧3] "
	xStr = xStr & ",[左括弧4] "
    xStr = xStr & ",[左括弧5] "
	xStr = xStr & ",[右括弧2] "
	xStr = xStr & ",[右括弧3] "
	xStr = xStr & ",[右括弧4] "
	xStr = xStr & ",[右括弧5] "
    xStr = xStr & ",[右括弧6] "
	xStr = xStr & ",[計算入力値1] "
	xStr = xStr & ",[計算入力値2] "
	xStr = xStr & ",[計算入力値3] "
	xStr = xStr & ",[計算入力値4] "
    xStr = xStr & ",[計算入力値5] "
	xStr = xStr & ",[計算入力値6]"
	xStr = xStr & ",[CD指定]"
	xStr = xStr & ",[CD指定区分]) "
	
	xStr = xStr & "SELECT"
	xStr = xStr & " ? "
	Call xParameterList.AddVarchar(apstrSessionId, 20)     '<sessinid, varchar(20)>
	
	xStr = xStr & ",? "
	Call xParameterList.AddVarchar(apstrCreateDate, 19)     '<作成日時, varchar(19)>
	
	xStr = xStr & ",? "
    Call xParameterList.AddVarchar(apstrServerName, 20)     '<サーバー名, varchar(20)>
	
	xStr = xStr & ",[M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[ﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[項目CD]"
	xStr = xStr & ",[項目CD] * 10 AS wk項目順"
	xStr = xStr & ",[ﾍｯﾀﾞ項目名]"
	xStr = xStr & ",[対象View項目名]"
	xStr = xStr & ",[M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[項目型]"
	xStr = xStr & ",(CASE sys.columns.system_type_id WHEN 56 THEN 0 WHEN 60 THEN 0 WHEN 106 THEN 0 WHEN 108 THEN 0 ELSE 1 END) AS 項目型"
	
	xStr = xStr & ",[固定出力区分]"
	xStr = xStr & ",[固定出力内容]"
	xStr = xStr & ",[出力桁数]"
	xStr = xStr & ",[出力小数点桁数]"
	xStr = xStr & ",[出力ﾌｫｰﾏｯﾄ]"
	
	xStr = xStr & ",[変換区分]"
	xStr = xStr & ",[ﾃﾞｰﾀ切捨て部分]"
	xStr = xStr & ",[ﾃﾞｰﾀ切捨て桁数]"
	xStr = xStr & ",[ﾃﾞｰﾀ切捨て方法]"
	xStr = xStr & ",[ｿｰﾄ優先順]"
	xStr = xStr & ",[ｿｰﾄ方法]"	
	
	xStr = xStr & ",[集計対象]"
	xStr = xStr & ",[M_DL項目設定].[項目型] AS [ﾌｫｰﾏｯﾄ対象]"

	xStr = xStr & ",[M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[計算実施区分] "
	xStr = xStr & ",[M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[計算View項目名1] "
	xStr = xStr & ",[M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[計算View項目名2] "
	xStr = xStr & ",[M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[計算View項目名3] "
	xStr = xStr & ",[M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[計算View項目名4] "
	xStr = xStr & ",[M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[計算View項目名5] "
    xStr = xStr & ",[M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[計算View項目名6] "
	xStr = xStr & ",[M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[計算演算子1] "
	xStr = xStr & ",[M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[計算演算子2] "
	xStr = xStr & ",[M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[計算演算子3] "
	xStr = xStr & ",[M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[計算演算子4] "
    xStr = xStr & ",[M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[計算演算子5] "
	xStr = xStr & ",[M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[左括弧1] "
	xStr = xStr & ",[M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[左括弧2] "
	xStr = xStr & ",[M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[左括弧3] "
	xStr = xStr & ",[M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[左括弧4] "
    xStr = xStr & ",[M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[左括弧5] "
	xStr = xStr & ",[M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[右括弧2] "
	xStr = xStr & ",[M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[右括弧3] "
	xStr = xStr & ",[M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[右括弧4] "
	xStr = xStr & ",[M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[右括弧5] "
    xStr = xStr & ",[M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[右括弧6] "
	xStr = xStr & ",[M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[計算入力値1] "
	xStr = xStr & ",[M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[計算入力値2] "
	xStr = xStr & ",[M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[計算入力値3] "
	xStr = xStr & ",[M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[計算入力値4] "
	xStr = xStr & ",[M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[計算入力値5] "
    xStr = xStr & ",[M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[計算入力値6] "

    xStr = xStr & ",[M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[CD指定] "
    xStr = xStr & ",[M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[CD指定区分] "

	xStr = xStr & " FROM [M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細]"
	
	xStr = xStr & " LEFT JOIN [M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ]"
	xStr = xStr & " ON [M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝCD] = [M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[ﾊﾟﾀｰﾝCD]"
	
	xStr = xStr & " LEFT JOIN [M_DL項目設定]"
	xStr = xStr & " ON [M_DL項目設定].[ﾃｰﾌﾞﾙ名] = [M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ].[対象Viewﾃｰﾌﾞﾙ名]"
	xStr = xStr & " AND [M_DL項目設定].[項目名] = [M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[対象View項目名]"
	
	xStr = xStr & " LEFT JOIN sys.objects"
	xStr = xStr & " ON  [M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ].[対象Viewﾃｰﾌﾞﾙ名] = sys.objects.name"

	xStr = xStr & " LEFT JOIN sys.columns"
	xStr = xStr & " ON [M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[対象View項目名] = sys.columns.name"
	xStr = xStr & " AND sys.objects.object_id = sys.columns.object_id"
	
	xStr = xStr & " WHERE [M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[ﾊﾟﾀｰﾝCD] = ? "	
	Call xParameterList.AddNumeric(Request("hidPatternCd"), 4, 0)
	
	'INSERT実行
	xResultCode = cfExecuteSql_CPT(xStr, xParameterList, xRecCnt, "afMakeWorkPatternDetailList(default_Control.asp)", apstrPGID, apblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
        Else
        End If
		Set xParameterList = Nothing   
        apstrMessage = MSG_ERR001
		Exit Function
    End Select
		
	afMakeWorkPatternDetailList = True
	
End Function

Function afGetWorkPatternDetailList(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetWorkPatternDetailList
'*	機能概要		: パターン詳細リストワークの取得処理
'*	引数			: ByRef rListTbl：リストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'*                  : Rev 18.8.2   No.18_034 売上データダウンロード項目追加の件②(s-853) by 松尾み
'*	             	: Rev 22.11.24 V2A9-372 クレジット会社別、金券別の売上データダウンロード機能追加（s-1163） by 中間
'************************************************************************
Dim xParameterList
Dim xResultCode
	
	afGetWorkPatternDetailList = False

	Set xParameterList = New ParameterList
	
	xStr = "SELECT"
	xStr = xStr & " [項目CD]"
	xStr = xStr & ",[wk項目順]"
	xStr = xStr & ",[ﾍｯﾀﾞ項目名]"
	xStr = xStr & ",[対象View項目名]"
	xStr = xStr & ",[項目型]"
	xStr = xStr & ",[固定出力区分]"
	xStr = xStr & ",[固定出力内容]"
	xStr = xStr & ",[出力桁数]"
	xStr = xStr & ",[出力小数点桁数]"
	xStr = xStr & ",[出力ﾌｫｰﾏｯﾄ]"
	xStr = xStr & ",[集計対象]"
	xStr = xStr & ",[ﾌｫｰﾏｯﾄ対象]"
	
	xStr = xStr & ",[変換区分]"
	xStr = xStr & ",[ﾃﾞｰﾀ切捨て部分]"
	xStr = xStr & ",[ﾃﾞｰﾀ切捨て桁数]"
	xStr = xStr & ",[ﾃﾞｰﾀ切捨て方法]"
	xStr = xStr & ",[ｿｰﾄ優先順]"
	xStr = xStr & ",[ｿｰﾄ方法]"
	
	xStr = xStr & ",[ｼｽﾃﾑ項目型]"
	xStr = xStr & ",[計算実施区分] "
	xStr = xStr & ",[計算View項目名1] "
	xStr = xStr & ",[計算View項目名2] "
	xStr = xStr & ",[計算View項目名3] "
	xStr = xStr & ",[計算View項目名4] "
	xStr = xStr & ",[計算View項目名5] "
    xStr = xStr & ",[計算View項目名6] "
	xStr = xStr & ",[計算演算子1] "
	xStr = xStr & ",[計算演算子2] "
	xStr = xStr & ",[計算演算子3] "
	xStr = xStr & ",[計算演算子4] "
    xStr = xStr & ",[計算演算子5] "
	xStr = xStr & ",[左括弧1] "
	xStr = xStr & ",[左括弧2] "
	xStr = xStr & ",[左括弧3] "
	xStr = xStr & ",[左括弧4] "
    xStr = xStr & ",[左括弧5] "
	xStr = xStr & ",[右括弧2] "
	xStr = xStr & ",[右括弧3] "
	xStr = xStr & ",[右括弧4] "
	xStr = xStr & ",[右括弧5] "
    xStr = xStr & ",[右括弧6] "
	xStr = xStr & ",[計算入力値1] "
	xStr = xStr & ",[計算入力値2] "
	xStr = xStr & ",[計算入力値3] "
	xStr = xStr & ",[計算入力値4] "
	xStr = xStr & ",[計算入力値5] "
    xStr = xStr & ",[計算入力値6] "

    xStr = xStr & ",[CD指定] "
    xStr = xStr & ",[CD指定区分] "
	
	xStr = xStr & " FROM"
	xStr = xStr & " [WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細]"
	xStr = xStr & " WHERE [SESSIONID] = ? "
	Call xParameterList.AddVarchar(apstrSessionId, 20)
	
	xStr = xStr & "   AND [作成日時] = ? "
	Call xParameterList.AddVarchar(apstrCreateDate, 19)
	
	xStr = xStr & "   AND [サーバー名] = ? "
    Call xParameterList.AddVarchar(apstrServerName, 20)
	
	xStr = xStr & "   AND [ﾊﾟﾀｰﾝCD] = ? "
	Call xParameterList.AddNumeric(Request("hidPatternCd"), 4, 0)

	xStr = xStr & " ORDER BY "
    xStr = xStr & "     [項目CD]"
	xStr = xStr & "    ,[wk項目順]"
	
    xResultCode = cfSelectArrayData_CPT(xStr, xParameterList, rListCnt, rListTbl, "afGetWorkPatternDetailList(default_Control.asp)", apstrPGID, apblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
        Else
        End If
		Set xParameterList = Nothing
		apstrMessage = MSG_ERR001
		Exit Function
    End Select	
	
	Set xParameterList = Nothing
	afGetWorkPatternDetailList = True
	
End Function


Function afGetPatternCd(ByRef rValue)
'************************************************************************
'*	関数名			: Function afGetPatternCd
'*	機能概要		: パターンCDの取得処理
'*	引数			: ByRef rValue：：ﾊﾟﾀｰﾝCD(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'************************************************************************
Dim xListTbl()
Dim xListCnt
Dim xIdx
Const MIN_PATTERN_NO = 11
Dim xParameterList
Dim xResultCode

	
	afGetPatternCd = False
	

	Set xParameterList = New ParameterList
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [ﾊﾟﾀｰﾝCD]"
	xStr = xStr & " FROM"
	xStr = xStr & " M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ"
	xStr = xStr & " WHERE [ﾊﾟﾀｰﾝCD] >= ? "
	Call xParameterList.AddNumeric(MIN_PATTERN_NO, 4, 0)
	
	xStr = xStr & " ORDER BY [ﾊﾟﾀｰﾝCD]"

    xResultCode = cfSelectArrayData_CPT(xStr, xParameterList, xListCnt, xListTbl, "afGetPatternCd(default_Control.asp)", apstrPGID, apblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		rValue = MIN_PATTERN_NO
		For xIdx = 0 To UBound(xListTbl, 2)
			If CLng(rValue) < CLng(xListTbl(0, xIdx)) Then
				Exit For
			Else
				rValue = CLng(xListTbl(0, xIdx)) + 1
			End If
		Next
    Case SQL_DATA_NONE
		rValue = MIN_PATTERN_NO
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
        Else
        End If
		Set xParameterList = Nothing
		apstrMessage = MSG_ERR001
		Exit Function
    End Select
	
	Set xParameterList = Nothing
	afGetPatternCd = True
	
End Function

Function afGetFormatTextList(ByRef rListTbl(), ByRef rListCnt, ByVal vFormatTarget)
'************************************************************************
'*	関数名			: Function afGetFormatTextList
'*	機能概要		: フォーマット形式リストの取得処理
'*	引数			: ByRef rListTbl：リストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*					: ByVal vFormatTarget：フォーマット対象(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'************************************************************************
Dim xParameterList
Dim xResultCode
	
	afGetFormatTextList = False
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [形式CD]"
	xStr = xStr & ",[形式名]"
	xStr = xStr & ",[表示順]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付]"
	xStr = xStr & " FROM"
	xStr = xStr & " [MT_ﾌｫｰﾏｯﾄ形式]"
	xStr = xStr & " WHERE [形式区分] = ? "
	Call xParameterList.AddNumeric(vFormatTarget, 1, 0)
	
	xStr = xStr & " ORDER BY"
	xStr = xStr & " [表示順]"
	xStr = xStr & ",[形式CD]"
	
    xResultCode = cfSelectArrayData_CPT(xStr, xParameterList, rListCnt, rListTbl, "afGetFormatTextList(default_Control.asp)", apstrPGID, apblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
        Else
        End If
		Set xParameterList = Nothing
		apstrMessage = MSG_ERR001
		Exit Function
    End Select
	
	Set xParameterList = Nothing
	afGetFormatTextList = True
	
End Function

Function afGetCaluculateItemNameList(ByRef rListTbl(), ByRef rListCnt, ByVal vViewName)
'************************************************************************
'*	関数名			: Function afGetCaluculateItemNameList
'*	機能概要		: 計算View項目リストの取得処理
'*	引数			: ByRef rListTbl：リストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*					: ByVal vViewName：対象Viewﾃｰﾌﾞﾙ名(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			: tbf200(勤怠データダウンロード)より転用
'*  更新履歴		: Rev 16.8.18  新規作成 by 藤本
'*                  : Rev 21.6.25  No.208 NEC集信売上区分取込処理拡張の件（s-1087） by 倉元
'*	             	: Rev 24.3.8   V2A9-964 売上日報データにTEC専用項目を追加する件（s-1276） 新規作成 by 白水
'*                  : Rev 25.10.1  V2A9-1219 売上データダウンロード 値引区分16～91追加（s-1413）help-14543対応 by 藤原
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xResultCode
	
	afGetCaluculateItemNameList = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " sys.columns.name AS 項目名"
	xSql = xSql & ",sys.columns.column_id AS ソート順"
	xSql = xSql & " FROM sys.columns"
	xSql = xSql & " LEFT JOIN sys.objects"
	xSql = xSql & " ON sys.objects.object_id = sys.columns.object_id"
	xSql = xSql & " WHERE sys.objects.name = ?"
	xSql = xSql & " AND sys.columns.system_type_id IN (56, 60, 106, 108)"
	xSql = xSql & " AND sys.columns.name IN ("
	xSql = xSql & "     SELECT MNT_DLﾊﾟﾀｰﾝ計算項目.View項目名"
	xSql = xSql & "     FROM MNT_DLﾊﾟﾀｰﾝ計算項目"
    If vViewName = "VA_日報ﾃﾞｰﾀ" or vViewName = "VA_日報ﾃﾞｰﾀ_値引明細2拡張" Then
        If afGetHihyojiFlg(Session("WK_ComCd")) = 0 Then
            xSql = xSql & "   WHERE MNT_DLﾊﾟﾀｰﾝ計算項目.View項目名  NOT IN (SELECT 項目名 FROM MNT_売上基本_支払明細2非表示項目 WITH (NOLOCK) "
            xSql = xSql & "                                                 WHERE ﾃｰﾌﾞﾙ名='VA_日報ﾃﾞｰﾀ') )"
        ELSE
            xSql = xSql & " ) "
        End If
        'TECPOS利用フラグが0:利用しない時
        If apTecPosUseFlg = 0 Then
            If vViewName = "VA_日報ﾃﾞｰﾀ" Then
                'vViewName=VA_日報ﾃﾞｰﾀの時、TEC専用項目(350（店内飲食合計内税抜）～372（テイクアウトのみ取引客数)を非表示にする
                xSql =xSql & " AND " & P_CON_SQL_PARTS_HIDE_TEC_COLUMNS
            ELSE
                'vViewName=VA_日報ﾃﾞｰﾀ_値引明細2拡張の時、TEC専用項目(502（店内飲食合計内税抜）～524（テイクアウトのみ取引客数)を非表示にする
                xSql =xSql & " AND sys.columns.column_id NOT BETWEEN 502 AND 524"
            End If
        End If
    ELSE
        xSql = xSql & " ) "
    End If
	Call xParameterList.AddVarchar(vViewName, 50)	'対象Viewﾃｰﾌﾞﾙ名:Varchar(50)
	xSql = xSql & " UNION"
	xSql = xSql & " SELECT '" & P_CON_LABEL_INPUT & "' AS 項目名"
	xSql = xSql & ",99999 AS ソート順"
	xSql = xSql & " ORDER BY ソート順"
        
	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, rListCnt, rListTbl, "afGetCaluculateItemNameList(pattern_Control.asp)", apstrPGID, apblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		'SQL_SUCCESS
    Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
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
	
	afGetCaluculateItemNameList = True
	
End Function

Function afGetConvertData(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*  関数名          : Function afGetConvertData
'*  機能概要        : 売上データ変換区分リストの取得処理
'*  引数            : ByRef rListTbl：売上データ変換区分リストデータ(OUT)
'*                  : ByRef rListCnt：検索結果レコード数(OUT)
'*  戻り値          : True:正常時、False:異常時
'*  備考            :
'*  更新履歴        : Rev 13.7.22  新規作成 by 佐藤
'************************************************************************
Dim xParameterList
Dim xResultCode

    afGetConvertData = False

    Set xParameterList = New ParameterList


    'SQL文
    xStr = "SELECT"
    xStr = xStr & " [変換区分]"
    xStr = xStr & ",[変換区分名]"
    xStr = xStr & ",(SELECT COUNT(*) FROM [M_売上ﾃﾞｰﾀ変換表]"
    xStr = xStr & " WHERE [M_売上ﾃﾞｰﾀ変換表].[企業CD]=[M_売上ﾃﾞｰﾀ変換区分表].[企業CD]"
    xStr = xStr & " AND [M_売上ﾃﾞｰﾀ変換表].[変換区分]=[M_売上ﾃﾞｰﾀ変換区分表].[変換区分]"
    xStr = xStr & ") AS 変換設定件数"
    xStr = xStr & " FROM [M_売上ﾃﾞｰﾀ変換区分表]"
    xStr = xStr & " WHERE [企業CD]= ? "
    Call xParameterList.AddNumeric(apstrLogonKigyoCd, 8, 0)
    
    xResultCode = cfSelectArrayData_CPT(xStr, xParameterList, rListCnt, rListTbl, "afGetConvertData(convert_Control.asp)", apstrPGID, apblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        Erase rListTbl
        rListCnt = 0
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
        Else
        End If
        Set xParameterList = Nothing
        apstrMessage = MSG_ERR001
        Exit Function
    End Select

    Set xParameterList = Nothing
    afGetConvertData = True

End Function



Function afUpdateWorkPatternDetailList_Detail()
'************************************************************************
'*	関数名			: Function afUpdateWorkPatternDetailList_Detail
'*	機能概要		: パターン詳細リストワークの更新処理(Step3更新時)
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			: Step3では「項目編集(=UPDATE)」「項目解除(=DELETE)」が有効
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'*          		: Rev 16.8.18  処理を分割し、更新すべき項目のみ更新するよう修正 by 藤本
'*                  : Rev 18.6.20  No.18_019  売上データダウンロード項目追加の件(s-843) by 藤本
'*                  : Rev 18.8.2   No.18_034 売上データダウンロード項目追加の件②(s-853) by 松尾み
'*	             	: Rev 22.11.24  V2A9-372 クレジット会社別、金券別の売上データダウンロード機能追加（s-1163） by 中間
'************************************************************************
Dim xSortOrder
Dim xHeadColName
Dim xViewColName
Dim xColType
Dim xColFixType
Dim xColFixValue
Dim xColFormatTarget
Dim xRecCnt
Dim xIdx
Dim xResultCode

Dim xParameterList	
	
	afUpdateWorkPatternDetailList_Detail = False

	Set xParameterList = New ParameterList

	
	If CLng(Request("hidPatternDetailListCnt")) > 0 Then
		For xIdx = 0 To CLng(Request("hidPatternDetailListCnt")) - 1
			
			If Request("hidMeisaiDeleted_" & xIdx) = "1" Then
				'削除する
				
				xParameterList.Clear()
				
				'SQL文
				xStr = "DELETE FROM [WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細]"
				xStr = xStr & " WHERE [SESSIONID] = ? "
				Call xParameterList.AddVarchar(apstrSessionId, 20)
	
				xStr = xStr & "   AND [作成日時] = ? "
				Call xParameterList.AddVarchar(apstrCreateDate, 19)
				
				xStr = xStr & "   AND [サーバー名] = ? "
				Call xParameterList.AddVarchar(apstrServerName, 20)
				
				xStr = xStr & "   AND [ﾊﾟﾀｰﾝCD] = ? "
				Call xParameterList.AddNumeric(Request("hidPatternCd"), 4, 0)
				
				xStr = xStr & "   AND [項目CD] = ? "
				Call xParameterList.AddNumeric(Request("hidColCd_" & xIdx), 3, 0)
				
				'DELETE実行
			    xResultCode = cfExecuteSql_CPT(xStr, xParameterList, xRecCnt, "afUpdateWorkPatternDetailList_Detail(default_Control.asp)", apstrPGID, apblnDebugMode)
			    Select Case xResultCode
			    Case SQL_SUCCESS
			    Case Else
			        'SQL_NG
			        If cfSystemRetryPossible(xResultCode) Then
			        Else
			        End If
					Set xParameterList = Nothing
					apstrMessage = MSG_ERR001
					Exit Function
			    End Select
			
			Else
			
				'更新する
				If IsNumeric(Request("txtOrder_" & xIdx)) Then
					xSortOrder = Request("txtOrder_" & xIdx)
				Else
					xSortOrder = 9999.99
				End If
				xHeadColName = cfCheckNullToDefault(Request("txtHeadColName_" & xIdx), Request("txtHeadColName_" & xIdx), NULL)
				xColType = cfNullToZero(Request("selColType_" & xIdx))
				xColFixType = cfNullToZero(Request("hidColFixType_" & xIdx))
				xColFixValue = cfIIf(xColFixType = 0 Or xColFixType = 5, NULL, Request("txtColFixValue_" & xIdx))

				xParameterList.Clear()
				

				'SQL文
				xStr = "UPDATE [WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細] SET"
				xStr = xStr & " [wk項目順] = ? "
				Call xParameterList.AddNumeric(xSortOrder, 6, 2)
				
				xStr = xStr & ",[ﾍｯﾀﾞ項目名] = ? "
				Call xParameterList.AddVarchar(xHeadColName, 50)
				
				xStr = xStr & ",[項目型] = ? "
				Call xParameterList.AddNumeric(xColType, 1, 0)
				
				xStr = xStr & ",[固定出力区分] = ? "
				Call xParameterList.AddNumeric(xColFixType, 2, 0)
				
				xStr = xStr & ",[固定出力内容] = ? "
				Call xParameterList.AddVarchar(xColFixValue, 30)
				
				xStr = xStr & ",[出力桁数] = ? "
				Call xParameterList.AddNumeric(cfNullToZero(Request("txtColLength_" & xIdx)), 4, 0)
				
				xStr = xStr & ",[出力小数点桁数] = ? "
				Call xParameterList.AddNumeric(cfNullToZero(Request("txtColScale_" & xIdx)), 1, 0)
				
				xStr = xStr & ",[出力ﾌｫｰﾏｯﾄ] = ? "
				Call xParameterList.AddNumeric(cfNullToZero(Request("selColFormat_" & xIdx)), 2, 0)
				
				xStr = xStr & ",[集計対象] = ? "
				Call xParameterList.AddNumeric(cfNullToDefault(Request("chkIsSummary_" & xIdx), 0), 1, 0)
				
				xStr = xStr & ",[変換区分] = ? "
				if (Request("selConvKbn_" & xIdx) <> "") then
					Call xParameterList.AddVarchar(Request("selConvKbn_" & xIdx), 4)
				else
					Call xParameterList.AddVarchar(NULL, 4)
				end if
				
				xStr = xStr & ",[ﾃﾞｰﾀ切捨て部分] = ? "
				Call xParameterList.AddNumeric(cfNullToZero(Request("selKirisuteBubun_" & xIdx)), 1, 0)
				
				xStr = xStr & ",[ﾃﾞｰﾀ切捨て桁数] = ? "
				Call xParameterList.AddNumeric(cfNullToZero(Request("txtKirisuteKeta_" & xIdx)), 3, 0)
				
				
				xStr = xStr & ",[ﾃﾞｰﾀ切捨て方法] = ? "
				Call xParameterList.AddNumeric(cfNullToZero(Request("selKirisuteHoho_" & xIdx)), 1, 0)
				
				xStr = xStr & ",[ｿｰﾄ優先順] = ? "
				Call xParameterList.AddNumeric(cfNullToZero(Request("txtSort_" & xIdx)), 3, 0)
				
				xStr = xStr & ",[ｿｰﾄ方法] = ? "
				Call xParameterList.AddNumeric(cfNullToZero(Request("selSortType_" & xIdx)), 1, 0)

                xStr = xStr & ",[計算実施区分] = ? "
			    Call xParameterList.AddNumeric(cfNullToDefault(Request("hidCalcHiritsu_" & xIdx), 0), 1, 0)

                xStr = xStr & ",[計算View項目名1] = ? "
			    Call xParameterList.AddVarchar(cfNullToDefault(Request("hidCalcName1_" & xIdx),""), 50)

                xStr = xStr & ",[計算View項目名2] = ? "
			    Call xParameterList.AddVarchar(cfNullToDefault(Request("hidCalcName2_" & xIdx),""), 50)

                xStr = xStr & ",[計算View項目名3] = ? "
			    Call xParameterList.AddVarchar(cfNullToDefault(Request("hidCalcName3_" & xIdx),""), 50)

                xStr = xStr & ",[計算View項目名4] = ? "
			    Call xParameterList.AddVarchar(cfNullToDefault(Request("hidCalcName4_" & xIdx),""), 50)

                xStr = xStr & ",[計算View項目名5] = ? "
			    Call xParameterList.AddVarchar(cfNullToDefault(Request("hidCalcName5_" & xIdx),""), 50)

                xStr = xStr & ",[計算View項目名6] = ? "
			    Call xParameterList.AddVarchar(cfNullToDefault(Request("hidCalcName6_" & xIdx),""), 50)

                xStr = xStr & ",[計算演算子1] = ? "
			    Call xParameterList.AddNumeric(cfNullToDefault(Request("hidOperater1_" & xIdx), 0), 1, 0)

                xStr = xStr & ",[計算演算子2] = ? "
			    Call xParameterList.AddNumeric(cfNullToDefault(Request("hidOperater2_" & xIdx), 0), 1, 0)

                xStr = xStr & ",[計算演算子3] = ? "
			    Call xParameterList.AddNumeric(cfNullToDefault(Request("hidOperater3_" & xIdx), 0), 1, 0)

                xStr = xStr & ",[計算演算子4] = ? "
			    Call xParameterList.AddNumeric(cfNullToDefault(Request("hidOperater4_" & xIdx), 0), 1, 0)

                xStr = xStr & ",[計算演算子5] = ? "
			    Call xParameterList.AddNumeric(cfNullToDefault(Request("hidOperater5_" & xIdx), 0), 1, 0)

                xStr = xStr & ",[左括弧1] = ? "
			    Call xParameterList.AddNumeric(cfNullToDefault(Request("hidLeftKakko1_" & xIdx), 0), 1, 0)

                xStr = xStr & ",[左括弧2] = ? "
			    Call xParameterList.AddNumeric(cfNullToDefault(Request("hidLeftKakko2_" & xIdx), 0), 1, 0)

                xStr = xStr & ",[左括弧3] = ? "
			    Call xParameterList.AddNumeric(cfNullToDefault(Request("hidLeftKakko3_" & xIdx), 0), 1, 0)

                xStr = xStr & ",[左括弧4] = ? "
			    Call xParameterList.AddNumeric(cfNullToDefault(Request("hidLeftKakko4_" & xIdx), 0), 1, 0)

                xStr = xStr & ",[左括弧5] = ? "
			    Call xParameterList.AddNumeric(cfNullToDefault(Request("hidLeftKakko5_" & xIdx), 0), 1, 0)

                xStr = xStr & ",[右括弧2] = ? "
			    Call xParameterList.AddNumeric(cfNullToDefault(Request("hidRightKakko2_" & xIdx), 0), 1, 0)

                xStr = xStr & ",[右括弧3] = ? "
			    Call xParameterList.AddNumeric(cfNullToDefault(Request("hidRightKakko3_" & xIdx), 0), 1, 0)

                xStr = xStr & ",[右括弧4] = ? "
			    Call xParameterList.AddNumeric(cfNullToDefault(Request("hidRightKakko4_" & xIdx), 0), 1, 0)

                xStr = xStr & ",[右括弧5] = ? "
			    Call xParameterList.AddNumeric(cfNullToDefault(Request("hidRightKakko5_" & xIdx), 0), 1, 0)

                xStr = xStr & ",[右括弧6] = ? "
			    Call xParameterList.AddNumeric(cfNullToDefault(Request("hidRightKakko6_" & xIdx), 0), 1, 0)

                xStr = xStr & ",[計算入力値1] = ? "
			    Call xParameterList.AddNumeric(cfNullToDefault(Request("hidCalcInput1_" & xIdx), 0), 9, 2)

                xStr = xStr & ",[計算入力値2] = ? "
			    Call xParameterList.AddNumeric(cfNullToDefault(Request("hidCalcInput2_" & xIdx), 0), 9, 2)

                xStr = xStr & ",[計算入力値3] = ? "
			    Call xParameterList.AddNumeric(cfNullToDefault(Request("hidCalcInput3_" & xIdx), 0), 9, 2)

                xStr = xStr & ",[計算入力値4] = ? "
			    Call xParameterList.AddNumeric(cfNullToDefault(Request("hidCalcInput4_" & xIdx), 0), 9, 2)

                xStr = xStr & ",[計算入力値5] = ? "	
			    Call xParameterList.AddNumeric(cfNullToDefault(Request("hidCalcInput5_" & xIdx), 0), 9, 2)	

                xStr = xStr & ",[計算入力値6] = ? "	
			    Call xParameterList.AddNumeric(cfNullToDefault(Request("hidCalcInput6_" & xIdx), 0), 9, 2)

                xStr = xStr & ",[CD指定] = ? "	
			    Call xParameterList.AddNumeric(cfNullToDefault(Request("txtCdDes_" & xIdx), 0), 8, 0)

				xStr = xStr & " WHERE [SESSIONID] = ? "
				Call xParameterList.AddVarchar(apstrSessionId, 20)
				
				xStr = xStr & "   AND [作成日時] = ? "
				Call xParameterList.AddVarchar(apstrCreateDate, 19)
				
				xStr = xStr & "   AND [サーバー名] = ? "
				Call xParameterList.AddVarchar(apstrServerName, 20)
				
				xStr = xStr & "   AND [ﾊﾟﾀｰﾝCD] = ? "
				Call xParameterList.AddNumeric(Request("hidPatternCd"), 4, 0)
				
				xStr = xStr & "   AND [項目CD] = ? "	
				Call xParameterList.AddNumeric(Request("hidColCd_" & xIdx), 3, 0)
				
				'UPDATE実行
			    xResultCode = cfExecuteSql_CPT(xStr, xParameterList, xRecCnt, "afUpdateWorkPatternDetailList_Detail(default_Control.asp)", apstrPGID, apblnDebugMode)
			    Select Case xResultCode
			    Case SQL_SUCCESS
			    Case Else
			        'SQL_NG
			        If cfSystemRetryPossible(xResultCode) Then
			        Else
			        End If
					Set xParameterList = Nothing
					apstrMessage = MSG_ERR001
					Exit Function
			    End Select
				
			End If
		Next
	End If
	
	xParameterList.Clear()
	
	'ソートする
	If Not afUpdateWorkPatternDetailList_SortUpdate() Then
		Exit Function
	End If
	
	afUpdateWorkPatternDetailList_Detail = True
	
End Function


Function afUpdateWorkPatternDetailList_Summary()
'************************************************************************
'*	関数名			: Function afUpdateWorkPatternDetailList_Summary
'*	機能概要		: パターン詳細リストワークの更新処理(Step2-->Step3移行時)
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			: Step2-->3では「項目追加(=INSERT)」「項目解除(=DELETE)」が有効
'*  更新履歴	    : Rev 16.8.18  新規作成 by 藤本
'*                  : Rev 18.6.20  No.18_019  売上データダウンロード項目追加の件(s-843) by 藤本
'*                  : Rev 18.8.2   No.18_034 売上データダウンロード項目追加の件②(s-853) by 松尾み
'*                  : Rev 19.9.12  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 白水
'*           	  	: Rev 22.11.24  V2A9-372 クレジット会社別、金券別の売上データダウンロード機能追加（s-1163） by 中間
'************************************************************************
Dim xSortOrder
Dim xHeadColName
Dim xViewColName
Dim xColType
Dim xColFixType
Dim xColFixValue
Dim xColFormatTarget
Dim xCdDes
Dim xRecCnt
Dim xIdx
Dim xResultCode

Dim xParameterList	
	
	afUpdateWorkPatternDetailList_Summary = False

	Set xParameterList = New ParameterList

	
	If CLng(Request("hidPatternDetailListCnt")) > 0 Then
		For xIdx = 0 To CLng(Request("hidPatternDetailListCnt")) - 1
			
			If Request("hidMeisaiDeleted_" & xIdx) = "1" Then
				'削除する
				
				xParameterList.Clear()
				
				'SQL文
				xStr = "DELETE FROM [WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細]"
				xStr = xStr & " WHERE [SESSIONID] = ? "
				Call xParameterList.AddVarchar(apstrSessionId, 20)
	
				xStr = xStr & "   AND [作成日時] = ? "
				Call xParameterList.AddVarchar(apstrCreateDate, 19)
				
				xStr = xStr & "   AND [サーバー名] = ? "
				Call xParameterList.AddVarchar(apstrServerName, 20)
				
				xStr = xStr & "   AND [ﾊﾟﾀｰﾝCD] = ? "
				Call xParameterList.AddNumeric(Request("hidPatternCd"), 4, 0)
				
				xStr = xStr & "   AND [項目CD] = ? "
				Call xParameterList.AddNumeric(Request("hidColCd_" & xIdx), 3, 0)
				
				'DELETE実行
			    xResultCode = cfExecuteSql_CPT(xStr, xParameterList, xRecCnt, "afUpdateWorkPatternDetailList_Detail(default_Control.asp)", apstrPGID, apblnDebugMode)
			    Select Case xResultCode
			    Case SQL_SUCCESS
			    Case Else
			        'SQL_NG
			        If cfSystemRetryPossible(xResultCode) Then
			        Else
			        End If
					Set xParameterList = Nothing
					apstrMessage = MSG_ERR001
					Exit Function
			    End Select
			
			Else
			
				'更新する
				If IsNumeric(Request("txtOrder_" & xIdx)) Then
					xSortOrder = Request("txtOrder_" & xIdx)
				Else
					xSortOrder = 9999.99
				End If
				xHeadColName = cfCheckNullToDefault(Request("txtHeadColName_" & xIdx), Request("txtHeadColName_" & xIdx), NULL)
				xColType = cfNullToZero(Request("selColType_" & xIdx))
				xColFixType = cfNullToZero(Request("hidColFixType_" & xIdx))
				xColFixValue = cfIIf(xColFixType = 0 Or xColFixType = 5, NULL, Request("txtColFixValue_" & xIdx))
				xCdDes = cfCheckNullToDefault(Request("txtCdDes_" & xIdx),Request("txtCdDes_" & xIdx),NULL)

				xParameterList.Clear()
				
				'SQL文
				xStr = "UPDATE [WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細] SET"
				xStr = xStr & " [wk項目順] = ? "
				Call xParameterList.AddNumeric(xSortOrder, 6, 2)

                If Request("hidStep") <> "3" Then
				    xStr = xStr & ",[ﾍｯﾀﾞ項目名] = ? "
				    Call xParameterList.AddVarchar(xHeadColName, 50)
				
				    xStr = xStr & ",[項目型] = ? "
				    Call xParameterList.AddNumeric(xColType, 1, 0)
				
				    xStr = xStr & ",[固定出力区分] = ? "
				    Call xParameterList.AddNumeric(xColFixType, 2, 0)
				
				    xStr = xStr & ",[固定出力内容] = ? "
				    Call xParameterList.AddVarchar(xColFixValue, 30)
				
				    xStr = xStr & ",[出力桁数] = ? "
				    Call xParameterList.AddNumeric(cfNullToZero(Request("txtColLength_" & xIdx)), 4, 0)
				
				    xStr = xStr & ",[出力小数点桁数] = ? "
				    Call xParameterList.AddNumeric(cfNullToZero(Request("txtColScale_" & xIdx)), 1, 0)
				
				    xStr = xStr & ",[出力ﾌｫｰﾏｯﾄ] = ? "
				    Call xParameterList.AddNumeric(cfNullToZero(Request("selColFormat_" & xIdx)), 2, 0)
				
				    xStr = xStr & ",[集計対象] = ? "
				    Call xParameterList.AddNumeric(cfNullToDefault(Request("chkIsSummary_" & xIdx), 0), 1, 0)
				
				    xStr = xStr & ",[変換区分] = ? "
				    if (Request("selConvKbn_" & xIdx) <> "") then
					    Call xParameterList.AddVarchar(Request("selConvKbn_" & xIdx), 4)
				    else
					    Call xParameterList.AddVarchar(NULL, 4)
				    end if
				
				    xStr = xStr & ",[ﾃﾞｰﾀ切捨て部分] = ? "
				    Call xParameterList.AddNumeric(cfNullToZero(Request("selKirisuteBubun_" & xIdx)), 1, 0)
				
				    xStr = xStr & ",[ﾃﾞｰﾀ切捨て桁数] = ? "
				    Call xParameterList.AddNumeric(cfNullToZero(Request("txtKirisuteKeta_" & xIdx)), 3, 0)
				
				
				    xStr = xStr & ",[ﾃﾞｰﾀ切捨て方法] = ? "
				    Call xParameterList.AddNumeric(cfNullToZero(Request("selKirisuteHoho_" & xIdx)), 1, 0)
				
				    xStr = xStr & ",[ｿｰﾄ優先順] = ? "
				    Call xParameterList.AddNumeric(cfNullToZero(Request("txtSort_" & xIdx)), 3, 0)
				
				    xStr = xStr & ",[ｿｰﾄ方法] = ? "
				    Call xParameterList.AddNumeric(cfNullToZero(Request("selSortType_" & xIdx)), 1, 0)

                    If xColFixType = 5 Then
                        xStr = xStr & ",[計算実施区分] = ? "
			            Call xParameterList.AddNumeric(cfNullToDefault(Request("hidCalcHiritsu_" & xIdx), 0), 1, 0)

                        xStr = xStr & ",[計算View項目名1] = ? "
			            Call xParameterList.AddVarchar(cfNullToDefault(Request("hidCalcName1_" & xIdx),""), 50)

                        xStr = xStr & ",[計算View項目名2] = ? "
			            Call xParameterList.AddVarchar(cfNullToDefault(Request("hidCalcName2_" & xIdx),""), 50)

                        xStr = xStr & ",[計算View項目名3] = ? "
			            Call xParameterList.AddVarchar(cfNullToDefault(Request("hidCalcName3_" & xIdx),""), 50)

                        xStr = xStr & ",[計算View項目名4] = ? "
			            Call xParameterList.AddVarchar(cfNullToDefault(Request("hidCalcName4_" & xIdx),""), 50)

                        xStr = xStr & ",[計算View項目名5] = ? "
			            Call xParameterList.AddVarchar(cfNullToDefault(Request("hidCalcName5_" & xIdx),""), 50)

                        xStr = xStr & ",[計算View項目名6] = ? "
			            Call xParameterList.AddVarchar(cfNullToDefault(Request("hidCalcName6_" & xIdx),""), 50)

                        xStr = xStr & ",[計算演算子1] = ? "
			            Call xParameterList.AddNumeric(cfNullToDefault(Request("hidOperater1_" & xIdx), 0), 1, 0)

                        xStr = xStr & ",[計算演算子2] = ? "
			            Call xParameterList.AddNumeric(cfNullToDefault(Request("hidOperater2_" & xIdx), 0), 1, 0)

                        xStr = xStr & ",[計算演算子3] = ? "
			            Call xParameterList.AddNumeric(cfNullToDefault(Request("hidOperater3_" & xIdx), 0), 1, 0)

                        xStr = xStr & ",[計算演算子4] = ? "
			            Call xParameterList.AddNumeric(cfNullToDefault(Request("hidOperater4_" & xIdx), 0), 1, 0)

                        xStr = xStr & ",[計算演算子5] = ? "
			            Call xParameterList.AddNumeric(cfNullToDefault(Request("hidOperater5_" & xIdx), 0), 1, 0)

                        xStr = xStr & ",[左括弧1] = ? "
			            Call xParameterList.AddNumeric(cfNullToDefault(Request("hidLeftKakko1_" & xIdx), 0), 1, 0)

                        xStr = xStr & ",[左括弧2] = ? "
			            Call xParameterList.AddNumeric(cfNullToDefault(Request("hidLeftKakko2_" & xIdx), 0), 1, 0)

                        xStr = xStr & ",[左括弧3] = ? "
			            Call xParameterList.AddNumeric(cfNullToDefault(Request("hidLeftKakko3_" & xIdx), 0), 1, 0)

                        xStr = xStr & ",[左括弧4] = ? "
			            Call xParameterList.AddNumeric(cfNullToDefault(Request("hidLeftKakko4_" & xIdx), 0), 1, 0)

                        xStr = xStr & ",[左括弧5] = ? "
			            Call xParameterList.AddNumeric(cfNullToDefault(Request("hidLeftKakko5_" & xIdx), 0), 1, 0)

                        xStr = xStr & ",[右括弧2] = ? "
			            Call xParameterList.AddNumeric(cfNullToDefault(Request("hidRightKakko2_" & xIdx), 0), 1, 0)

                        xStr = xStr & ",[右括弧3] = ? "
			            Call xParameterList.AddNumeric(cfNullToDefault(Request("hidRightKakko3_" & xIdx), 0), 1, 0)

                        xStr = xStr & ",[右括弧4] = ? "
			            Call xParameterList.AddNumeric(cfNullToDefault(Request("hidRightKakko4_" & xIdx), 0), 1, 0)

                        xStr = xStr & ",[右括弧5] = ? "
			            Call xParameterList.AddNumeric(cfNullToDefault(Request("hidRightKakko5_" & xIdx), 0), 1, 0)

                        xStr = xStr & ",[右括弧6] = ? "
			            Call xParameterList.AddNumeric(cfNullToDefault(Request("hidRightKakko6_" & xIdx), 0), 1, 0)

                        xStr = xStr & ",[計算入力値1] = ? "
			            Call xParameterList.AddNumeric(cfNullToDefault(Request("hidCalcInput1_" & xIdx), 0), 9, 2)

                        xStr = xStr & ",[計算入力値2] = ? "
			            Call xParameterList.AddNumeric(cfNullToDefault(Request("hidCalcInput2_" & xIdx), 0), 9, 2)

                        xStr = xStr & ",[計算入力値3] = ? "
			            Call xParameterList.AddNumeric(cfNullToDefault(Request("hidCalcInput3_" & xIdx), 0), 9, 2)

                        xStr = xStr & ",[計算入力値4] = ? "
			            Call xParameterList.AddNumeric(cfNullToDefault(Request("hidCalcInput4_" & xIdx), 0), 9, 2)

                        xStr = xStr & ",[計算入力値5] = ? "	
			            Call xParameterList.AddNumeric(cfNullToDefault(Request("hidCalcInput5_" & xIdx), 0), 9, 2)
                        
                        xStr = xStr & ",[計算入力値6] = ? "	
			            Call xParameterList.AddNumeric(cfNullToDefault(Request("hidCalcInput6_" & xIdx), 0), 9, 2)
    	
                    End If
                End If

				xStr = xStr & ",[CD指定] = ? "
				Call xParameterList.AddNumeric(xCdDes, 8, 0)

				xStr = xStr & " WHERE [SESSIONID] = ? "
				Call xParameterList.AddVarchar(apstrSessionId, 20)
				
				xStr = xStr & "   AND [作成日時] = ? "
				Call xParameterList.AddVarchar(apstrCreateDate, 19)
				
				xStr = xStr & "   AND [サーバー名] = ? "
				Call xParameterList.AddVarchar(apstrServerName, 20)
				
				xStr = xStr & "   AND [ﾊﾟﾀｰﾝCD] = ? "
				Call xParameterList.AddNumeric(Request("hidPatternCd"), 4, 0)
				
				xStr = xStr & "   AND [項目CD] = ? "	
				Call xParameterList.AddNumeric(Request("hidColCd_" & xIdx), 3, 0)
				
                'UPDATE実行
			    xResultCode = cfExecuteSql_CPT(xStr, xParameterList, xRecCnt, "afUpdateWorkPatternDetailList_Detail(default_Control.asp)", apstrPGID, apblnDebugMode)
                Select Case xResultCode
			    Case SQL_SUCCESS
			    Case Else
			        'SQL_NG
			        If cfSystemRetryPossible(xResultCode) Then
			        Else
			        End If
					Set xParameterList = Nothing
					apstrMessage = MSG_ERR001
					Exit Function
			    End Select
				
			End If
		Next
	End If
	
	If CLng(Request("hidAddCount")) > 0 Then
	'追加行分
	
		For xIdx = 0 To CLng(Request("hidAddCount")) - 1
			xViewColName = Request("hidAddViewColName_" & xIdx)
			If Not(IsEmpty(xViewColName)) And Not(IsNull(xViewColName)) Then
				xColType = cfNullToZero(Request("hidAddColType_" & xIdx))
				xColFixType = cfNullToZero(Request("hidAddColFixType_" & xIdx))
				xColFixValue = cfIIf(xColFixType = 0 Or xColFixType = 5, NULL, "")
				xColFormatTarget = cfNullToZero(Request("hidAddFormatTarget_" & xIdx))
				
				If IsNumeric(Request("txtAddOrder_" & xIdx)) Then
					xSortOrder = Request("txtAddOrder_" & xIdx)
				Else
					xSortOrder = 999
				End If
				
				xParameterList.Clear()
				
				'SQL文
				xStr = "INSERT INTO [WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細]"
				xStr = xStr & "([SESSIONID]"
				xStr = xStr & ",[作成日時]"
				xStr = xStr & ",[ｻｰﾊﾞｰ名]"
				xStr = xStr & ",[ﾊﾟﾀｰﾝCD]"
				xStr = xStr & ",[項目CD]"
				xStr = xStr & ",[wk項目順]"
				xStr = xStr & ",[ﾍｯﾀﾞ項目名]"
				xStr = xStr & ",[対象View項目名]"
				xStr = xStr & ",[項目型]"
				xStr = xStr & ",[ｼｽﾃﾑ項目型]"
				xStr = xStr & ",[固定出力区分]"
				xStr = xStr & ",[固定出力内容]"
				xStr = xStr & ",[出力桁数]"
				xStr = xStr & ",[出力小数点桁数]"
				xStr = xStr & ",[出力ﾌｫｰﾏｯﾄ]"
				xStr = xStr & ",[集計対象]"
				xStr = xStr & ",[ﾌｫｰﾏｯﾄ対象]"
				xStr = xStr & ",[CD指定]"
				xStr = xStr & ",[CD指定区分])"
				
				xStr = xStr & "VALUES"
				xStr = xStr & "(? "
				Call xParameterList.AddVarchar(apstrSessionId, 20)
				
				xStr = xStr & ",? "
				Call xParameterList.AddVarchar(apstrCreateDate, 19)
				
				xStr = xStr & ",? "
				Call xParameterList.AddVarchar(apstrServerName, 20)
				
				xStr = xStr & ",? "
				Call xParameterList.AddNumeric(Request("hidPatternCd"), 4, 0)
				
				xStr = xStr & ",? "
				Call xParameterList.AddNumeric((-1 - xIdx), 3, 0)
				
				xStr = xStr & ",? "
				Call xParameterList.AddNumeric(xSortOrder, 6, 2)
				
				xStr = xStr & ",? "
				Call xParameterList.AddVarchar(xViewColName, 50)
				
				xStr = xStr & ",? "
				Call xParameterList.AddVarchar(xViewColName, 50)
				
				xStr = xStr & ",? "
				Call xParameterList.AddNumeric(xColType, 1, 0)

				xStr = xStr & ",? "
				Call xParameterList.AddNumeric(xColType, 1, 0)
								
				xStr = xStr & ",? "
				Call xParameterList.AddNumeric(xColFixType, 2, 0)
				
				
				xStr = xStr & ",? "
				Call xParameterList.AddVarchar(xColFixValue, 30)				
				
				xStr = xStr & ",0"							
				xStr = xStr & ",0"							
				xStr = xStr & ",0"							
				xStr = xStr & ",0"							
				xStr = xStr & ", ?" 
				Call xParameterList.AddNumeric(xColFormatTarget, 1, 0)
				
				xStr = xStr & ", NULL" 

				SELECT CASE xViewColName
					CASE "クレジット会社CD指定_件数"
						xStr = xStr & ",1)"
					CASE "クレジット会社CD指定_金額"
						xStr = xStr & ",2)"
					CASE "チケットCD指定_件数"
						xStr = xStr & ",3)"
					CASE "チケットCD指定_金額"
						xStr = xStr & ",4)"
					CASE Else
						xStr = xStr & ",0)"
				End SELECT

				'INSERT実行
			    xResultCode = cfExecuteSql_CPT(xStr, xParameterList, xRecCnt, "afUpdateWorkPatternDetailList_Detail(default_Control.asp)", apstrPGID, apblnDebugMode)
			    Select Case xResultCode
			    Case SQL_SUCCESS
			    Case Else
			        'SQL_NG
			        If cfSystemRetryPossible(xResultCode) Then
			        Else
			        End If
					Set xParameterList = Nothing
					apstrMessage = MSG_ERR001
					Exit Function
			    End Select
			End If
		Next
	End If
	
	xParameterList.Clear()
	
	'ソートする
	If Not afUpdateWorkPatternDetailList_SortUpdate() Then
		Exit Function
	End If
	
	afUpdateWorkPatternDetailList_Summary = True
	
End Function


Function afUpdateWorkPatternDetailList_SortUpdate()
'************************************************************************
'*	関数名			: Function afUpdateWorkPatternDetailList_SortUpdate
'*	機能概要		: パターン詳細リストワークの[項目CD]および[wk項目順]の更新処理
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴	    : Rev 16.8.18  新規作成 by 藤本
'************************************************************************
Dim xSortOrder
Dim xHeadColName
Dim xViewColName
Dim xColType
Dim xColFixType
Dim xColFixValue
Dim xColFormatTarget
Dim xRecCnt
Dim xIdx
Dim xResultCode

Dim xParameterList	
	
	afUpdateWorkPatternDetailList_SortUpdate = False

	Set xParameterList = New ParameterList

	'ソートする
	'SQL文
	xStr = "UPDATE [WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細] SET"
	xStr = xStr & " [項目CD] = TMP.項目順"
	xStr = xStr & ",[wk項目順] = TMP.項目順 * 10"
	xStr = xStr & " FROM"
	xStr = xStr & " ("
	xStr = xStr & "SELECT"
	xStr = xStr & " RANK() OVER (ORDER BY [wk項目順],[対象View項目名],[項目CD]) 項目順"
	xStr = xStr & ",[SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[ｻｰﾊﾞｰ名]"
	xStr = xStr & ",[ﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[項目CD]"
	xStr = xStr & ",[wk項目順]"
	xStr = xStr & " FROM [WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細]"
	xStr = xStr & " WHERE [SESSIONID] = ? "
	Call xParameterList.AddVarchar(apstrSessionId, 20)
	
	xStr = xStr & " AND [作成日時] = ? "
	Call xParameterList.AddVarchar(apstrCreateDate, 19)
	
	xStr = xStr & " AND [サーバー名] = ? "
	Call xParameterList.AddVarchar(apstrServerName, 20)
	
	xStr = xStr & " AND [ﾊﾟﾀｰﾝCD] = ? "
	Call xParameterList.AddNumeric(Request("hidPatternCd"), 4, 0)
	
	xStr = xStr & ") AS TMP"
	xStr = xStr & " WHERE [WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[SESSIONID] = TMP.[SESSIONID]"
	xStr = xStr & " AND [WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[作成日時] = TMP.[作成日時]"
	xStr = xStr & " AND [WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[ｻｰﾊﾞｰ名] = TMP.[ｻｰﾊﾞｰ名]"
	xStr = xStr & " AND [WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[ﾊﾟﾀｰﾝCD] = TMP.[ﾊﾟﾀｰﾝCD]"
	xStr = xStr & " AND [WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[項目CD] = TMP.[項目CD]"
	xStr = xStr & " AND [WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細].[wk項目順] = TMP.[wk項目順]"
	
    xResultCode = cfExecuteSql_CPT(xStr, xParameterList, xRecCnt, "afUpdateWorkPatternDetailList_Detail(default_Control.asp)", apstrPGID, apblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
        Else
        End If
		Set xParameterList = Nothing
		apstrMessage = MSG_ERR001
		Exit Function
    End Select
	
	afUpdateWorkPatternDetailList_SortUpdate = True
	
End Function






Function afInsertPatternData(ByVal vPatternCd)
'************************************************************************
'*	関数名			: Function afInsertPatternData
'*	機能概要		: M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝデータの追加処理
'*	引数			: ByVal vPatternCd：ﾊﾟﾀｰﾝCD(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'*                  : Rev 22.3.3   No.213 ポケットフーズ様専用画面ブラウザ対応（s-1090）by tamura
'************************************************************************
Dim xRecCnt
Dim xResultCode
	
Dim xParameterList	

	afInsertPatternData = False
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xStr = "INSERT INTO [M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ]"
	xStr = xStr & "([ﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[ﾊﾟﾀｰﾝ名称]"
	xStr = xStr & ",[FCMode]"
	xStr = xStr & ",[企業CD]"
	xStr = xStr & ",[店舗CD]"
	xStr = xStr & ",[特定ﾕｰｻﾞID]"
	xStr = xStr & ",[区分]"
	xStr = xStr & ",[出力形式]"
	xStr = xStr & ",[ﾍｯﾀﾞ出力有無]"
	xStr = xStr & ",[表示順]"
	xStr = xStr & ",[DL対象]"
	xStr = xStr & ",[DLﾌｧｲﾙ名]"
	xStr = xStr & ",[対象Viewﾃｰﾌﾞﾙ名]"
	xStr = xStr & ",[店舗日付件数制御]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付])"
	xStr = xStr & " VALUES "
	
	xStr = xStr & "( ? " '<ﾊﾟﾀｰﾝCD, numeric(4,0),>
	Call xParameterList.AddNumeric(vPatternCd, 4, 0)
	
	xStr = xStr & ", ? " '<ﾊﾟﾀｰﾝ名称, varchar(30),>
	Call xParameterList.AddVarchar(Request("txtDLPatternName"), 30)
	
	xStr = xStr & ", ? " '<FCMode, numeric(1,0),>
	Call xParameterList.AddNumeric(apintFcMode, 1, 0)
	
	xStr = xStr & ", ? " '<企業CD, numeric(8,0),>
	Call xParameterList.AddNumeric(apstrLogonKigyoCd, 8, 0)
	
	xStr = xStr & ", ? " '<店舗CD, numeric(4,0),>
	Call xParameterList.AddNumeric(apstrLogonTenpoCd, 4, 0)
	
	xStr = xStr & ", ? " '<特定ﾕｰｻﾞID, varchar(8),>
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)
	
	xStr = xStr & ", ? " '<区分, numeric(1,0),>
	Call xParameterList.AddNumeric(Request("hidDLFileKbn"), 1, 0)
	
	xStr = xStr & ", ? " '<出力形式, numeric(1,0),>
	Call xParameterList.AddNumeric(Request("rdoOutputType"), 1, 0)
	
	xStr = xStr & ", ? " '<ﾍｯﾀﾞ出力有無, numeric(1,0),>
	Call xParameterList.AddNumeric(cfNullToZero(Request("chkOutputHeader")), 1, 0)
	
	xStr = xStr & ",0" '<表示順, numeric(4,0),>
	
	xStr = xStr & ", ? "  '<DL対象, numeric(1,0),>0:企業内全ﾕｰｻﾞ、1:店舗内全ﾕｰｻﾞ、2:特定ﾕｰｻﾞ
	Call xParameterList.AddNumeric(cfNullToDefault(Request("rdoDLTarget"),P_CON_TARGET_ALL_TENPO), 1, 0)
	
	xStr = xStr & ", ? "  '<DLﾌｧｲﾙ名, varchar(30),>
	Call xParameterList.AddVarchar(Request("txtDLFileName"), 30)
	
	xStr = xStr & ", ? " '<対象Viewﾃｰﾌﾞﾙ名, varchar(50),>
	Call xParameterList.AddVarchar(Request("hidViewName"), 50)
	
	xStr = xStr & ", ? " '<店舗日付件数制御, numeric(8,0),>
	Call xParameterList.AddNumeric(Request("hidTenpoDateCntControl"), 8, 0)
	
	xStr = xStr & ", ? " '<ﾕｰｻﾞID, varchar(8),>
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)
	
	xStr = xStr & ", ? ) " '<更新日付, varchar(19),>
	Call xParameterList.AddVarchar(cfSetDateTime(), 19)
	
	
	'INSERT実行
    xResultCode = cfExecuteSql_CPT(xStr, xParameterList, xRecCnt, "afInsertPatternData(default_Control.asp)", apstrPGID, apblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		Set xParameterList = Nothing 
		Call csInsLog(1, xStr, xRecCnt, err.number, err.Description, False)
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
        Else
        End If
		Set xParameterList = Nothing 
		Call csInsLog(1, xStr, 0, err.number, err.Description, False)
		apstrMessage = MSG_ERR001
		Exit Function
    End Select

	afInsertPatternData = True
	
End Function

Function afInsertPatternDetailList(ByVal vPatternCd)
'************************************************************************
'*	関数名			: Function afInsertPatternDetailList
'*	機能概要		: M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細データの追加処理
'*	引数			: ByVal vPatternCd：ﾊﾟﾀｰﾝCD(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			: ワークを元に追加
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'*  				: Rev 16.8.18  計算式項目の追加 by 藤本
'*                  : Rev 18.8.2   No.18_034 売上データダウンロード項目追加の件②(s-853) by 松尾み
'*           	  	: Rev 22.11.24  V2A9-372 クレジット会社別、金券別の売上データダウンロード機能追加（s-1163） by 中間
'************************************************************************
Dim xSortOrder
Dim xHeadColName
Dim xViewColName
Dim xRecCnt
Dim xResultCode
	
Dim xParameterList

	afInsertPatternDetailList = False
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xStr = "INSERT INTO [M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細]"
	xStr = xStr & "([ﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[項目CD]"
	xStr = xStr & ",[ﾍｯﾀﾞ項目名]"
	xStr = xStr & ",[対象View項目名]"
	xStr = xStr & ",[項目型]"
	xStr = xStr & ",[固定出力区分]"
	xStr = xStr & ",[固定出力内容]"
	xStr = xStr & ",[出力桁数]"
	xStr = xStr & ",[出力小数点桁数]"
	xStr = xStr & ",[出力ﾌｫｰﾏｯﾄ]"

	xStr = xStr & ",[変換区分]"
	xStr = xStr & ",[ﾃﾞｰﾀ切捨て部分]"
	xStr = xStr & ",[ﾃﾞｰﾀ切捨て桁数]"
	xStr = xStr & ",[ﾃﾞｰﾀ切捨て方法]"
	xStr = xStr & ",[ｿｰﾄ優先順]"
	xStr = xStr & ",[ｿｰﾄ方法]"

	xStr = xStr & ",[集計対象]"
	
    xStr = xStr & ",[計算実施区分] "
    xStr = xStr & ",[計算View項目名1] "
    xStr = xStr & ",[計算View項目名2] "
    xStr = xStr & ",[計算View項目名3] "
    xStr = xStr & ",[計算View項目名4] "
    xStr = xStr & ",[計算View項目名5] "
    xStr = xStr & ",[計算View項目名6] "
    xStr = xStr & ",[計算演算子1] "
    xStr = xStr & ",[計算演算子2] "
    xStr = xStr & ",[計算演算子3] "
    xStr = xStr & ",[計算演算子4] "
    xStr = xStr & ",[計算演算子5] "
    xStr = xStr & ",[左括弧1] "
    xStr = xStr & ",[左括弧2] "
    xStr = xStr & ",[左括弧3] "
    xStr = xStr & ",[左括弧4] "
    xStr = xStr & ",[左括弧5] "
    xStr = xStr & ",[右括弧2] "
    xStr = xStr & ",[右括弧3] "
    xStr = xStr & ",[右括弧4] "
    xStr = xStr & ",[右括弧5] "
    xStr = xStr & ",[右括弧6] "
    xStr = xStr & ",[計算入力値1] "
    xStr = xStr & ",[計算入力値2] "
    xStr = xStr & ",[計算入力値3] "
    xStr = xStr & ",[計算入力値4] "
    xStr = xStr & ",[計算入力値5] "
	xStr = xStr & ",[計算入力値6] "

    xStr = xStr & ",[CD指定] "
	xStr = xStr & ",[CD指定区分] "

	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付]"
	xStr = xStr & ")"
	xStr = xStr & " "
	xStr = xStr & "SELECT"
	xStr = xStr & " ? "  '& vPatternCd
	Call xParameterList.AddNumeric(vPatternCd, 4, 0)
	
	xStr = xStr & ",[項目CD]"
	xStr = xStr & ",[ﾍｯﾀﾞ項目名]"
	xStr = xStr & ",[対象View項目名]"
	xStr = xStr & ",[項目型]"
	xStr = xStr & ",[固定出力区分]"
	xStr = xStr & ",[固定出力内容]"
	xStr = xStr & ",[出力桁数]"
	xStr = xStr & ",[出力小数点桁数]"
	xStr = xStr & ",[出力ﾌｫｰﾏｯﾄ]"
	
	xStr = xStr & ",[変換区分]"
	xStr = xStr & ",[ﾃﾞｰﾀ切捨て部分]"
	xStr = xStr & ",[ﾃﾞｰﾀ切捨て桁数]"
	xStr = xStr & ",[ﾃﾞｰﾀ切捨て方法]"
	xStr = xStr & ",[ｿｰﾄ優先順]"
	xStr = xStr & ",[ｿｰﾄ方法]"
	
	
	xStr = xStr & ",[集計対象]"

    xStr = xStr & ",[計算実施区分] "
    xStr = xStr & ",[計算View項目名1] "
    xStr = xStr & ",[計算View項目名2] "
    xStr = xStr & ",[計算View項目名3] "
    xStr = xStr & ",[計算View項目名4] "
    xStr = xStr & ",[計算View項目名5] "
    xStr = xStr & ",[計算View項目名6] "
    xStr = xStr & ",[計算演算子1] "
    xStr = xStr & ",[計算演算子2] "
    xStr = xStr & ",[計算演算子3] "
    xStr = xStr & ",[計算演算子4] "
    xStr = xStr & ",[計算演算子5] "
    xStr = xStr & ",[左括弧1] "
    xStr = xStr & ",[左括弧2] "
    xStr = xStr & ",[左括弧3] "
    xStr = xStr & ",[左括弧4] "
    xStr = xStr & ",[左括弧5] "
    xStr = xStr & ",[右括弧2] "
    xStr = xStr & ",[右括弧3] "
    xStr = xStr & ",[右括弧4] "
    xStr = xStr & ",[右括弧5] "
    xStr = xStr & ",[右括弧6] "
    xStr = xStr & ",[計算入力値1] "
    xStr = xStr & ",[計算入力値2] "
    xStr = xStr & ",[計算入力値3] "
    xStr = xStr & ",[計算入力値4] "
    xStr = xStr & ",[計算入力値5] "
    xStr = xStr & ",[計算入力値6] "

    xStr = xStr & ",[CD指定] "
	xStr = xStr & ",[CD指定区分] "
	
	xStr = xStr & ", ? "
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)
	
	xStr = xStr & ", ? "
	Call xParameterList.AddVarchar(cfSetDateTime(), 19)
	
	xStr = xStr & " FROM"
	xStr = xStr & " [WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細]"
	xStr = xStr & " WHERE [SESSIONID] = ? "
	Call xParameterList.AddVarchar(apstrSessionId, 20)
	
	xStr = xStr & "   AND [作成日時] = ? "
	Call xParameterList.AddVarchar(apstrCreateDate, 19)
	
	xStr = xStr & "   AND [ｻｰﾊﾞｰ名] = ? "
    Call xParameterList.AddVarchar(apstrServerName, 20)
	
	xStr = xStr & "   AND [ﾊﾟﾀｰﾝCD] = ? "
	Call xParameterList.AddNumeric(Request("hidPatternCd"), 4, 0)
	
	'INSERT実行
    xResultCode = cfExecuteSql_CPT(xStr, xParameterList, xRecCnt, "afInsertPatternDetailList(default_Control.asp)", apstrPGID, apblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		Set xParameterList = Nothing 
		Call csInsLog(1, xStr, xRecCnt, err.number, err.Description, False)
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
        Else
        End If
		Set xParameterList = Nothing 
		Call csInsLog(1, xStr, 0, err.number, err.Description, False)
		apstrMessage = MSG_ERR001
		Exit Function
    End Select
	
	afInsertPatternDetailList = True
	
End Function

Function afUpdatePatternData()
'************************************************************************
'*	関数名			: Function afUpdatePatternData
'*	機能概要		: M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝデータの更新処理
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'*          		: Rev 16.8.18  No.16_021 売上データダウンロードの汎用項目追加（#218）by 藤本
'*                  : Rev 25.7.10  V2A9-1219 売上データダウンロード 値引区分16～91追加（s-1413）by 藤原
'************************************************************************
Dim xRecCnt
Dim xParameterList
Dim xResultCode
	
	afUpdatePatternData = False
	
	Set xParameterList = New ParameterList

    xStr = "UPDATE [M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ] SET"
    xStr = xStr & " [ﾊﾟﾀｰﾝ名称] = ? "
    Call xParameterList.AddVarchar(Request("txtDLPatternName"), 30)
    
    xStr = xStr & ",[出力形式] = ? "
    Call xParameterList.AddNumeric(Request("rdoOutputType"), 1, 0)
    
    xStr = xStr & ",[ﾍｯﾀﾞ出力有無] = ? "
    Call xParameterList.AddNumeric(cfNullToZero(Request("chkOutputHeader")), 1, 0)

    xStr = xStr & ",[DL対象] = ? "
    Call xParameterList.AddNumeric(cfNullToDefault(Request("rdoDLTarget"),P_CON_TARGET_ALL_TENPO), 1, 0)
    
    xStr = xStr & ",[DLﾌｧｲﾙ名] = ? "
    Call xParameterList.AddVarchar(Request("txtDLFileName"), 30)

    If Request("hidViewName") = "VA_日報ﾃﾞｰﾀ" and afGetNebikikubun16ikouhyoujiFlg(Session("WK_ComCd")) Then
        'VA_日報ﾃﾞｰﾀかつ値引区分表示ﾌﾗｸﾞONの場合、Viewの切り替え
        xStr = xStr & ",[対象Viewﾃｰﾌﾞﾙ名] = ? "
        Call xParameterList.AddVarchar("VA_日報ﾃﾞｰﾀ_値引明細2拡張", 50)
    End If
    
    xStr = xStr & ",[ﾕｰｻﾞID] = ? "
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)
    
    xStr = xStr & ",[更新日付] = ? "
    Call xParameterList.AddVarchar(cfSetDateTime(), 19)
    
    xStr = xStr & " WHERE [ﾊﾟﾀｰﾝCD] = ? "
    Call xParameterList.AddNumeric( Request("hidPatternCd"), 4, 0)

	
	'UPDATE実行
    xResultCode = cfExecuteSql_CPT(xStr, xParameterList, xRecCnt, "afUpdatePatternData(default_Control.asp)", apstrPGID, apblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		Set xParameterList = Nothing 
		Call csInsLog(1, xStr, xRecCnt, err.number, err.Description, False)
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
        Else
        End If
		Set xParameterList = Nothing 
		Call csInsLog(1, xStr, 0, err.number, err.Description, False)
		apstrMessage = MSG_ERR001
		Exit Function
    End Select
	
	afUpdatePatternData = True
	
End Function

Function afDeletePatternData()
'************************************************************************
'*	関数名			: Function afDeletePatternData
'*	機能概要		: M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝデータの削除処理
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'************************************************************************
Dim xRecCnt
Dim xParameterList
Dim xResultCode
	
	afDeletePatternData = False
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xStr = "DELETE FROM [M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ]"
	xStr = xStr & " WHERE [ﾊﾟﾀｰﾝCD] = ? "
	Call xParameterList.AddNumeric( Request("hidPatternCd"), 4, 0)
	
	'DELETE実行
    xResultCode = cfExecuteSql_CPT(xStr, xParameterList, xRecCnt, "afDeletePatternData(default_Control.asp)", apstrPGID, apblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		Set xParameterList = Nothing 
		Call csInsLog(1, xStr, xRecCnt, err.number, err.Description, False)
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
        Else
        End If
		Set xParameterList = Nothing 
		Call csInsLog(1, xStr, 0, err.number, err.Description, False)
		apstrMessage = MSG_ERR001
		Exit Function
    End Select
	
	afDeletePatternData = True
	
End Function

Function afDeletePatternDetailList()
'************************************************************************
'*	関数名			: Function afDeletePatternDetailList
'*	機能概要		: M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細データの削除処理
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'************************************************************************
Dim xRecCnt
Dim xParameterList
Dim xResultCode
	
	afDeletePatternDetailList = False

	Set xParameterList = New ParameterList
	
	'SQL文
	xStr = "DELETE FROM [M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細]"
	xStr = xStr & " WHERE [ﾊﾟﾀｰﾝCD] = ? "
	Call xParameterList.AddNumeric( Request("hidPatternCd"), 4, 0)
	
	'DELETE実行
    xResultCode = cfExecuteSql_CPT(xStr, xParameterList, xRecCnt, "afDeletePatternData(default_Control.asp)", apstrPGID, apblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		Set xParameterList = Nothing 
		Call csInsLog(1, xStr, xRecCnt, err.number, err.Description, False)
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
        Else
        End If
		Set xParameterList = Nothing 
		Call csInsLog(1, xStr, 0, err.number, err.Description, False)
		apstrMessage = MSG_ERR001
		Exit Function
    End Select
	
	afDeletePatternDetailList = True
	
End Function



'************************************************************************
'*----- 以下は無条件で用意した汎用関数(default_Common.asp変数にのみ依存)
'************************************************************************

Function afGetKessanDayGatsudoFlg(ByRef rintKessanDay, ByRef rintGatsudoFlg, ByRef rintKessanM, ByRef rintNencoFlg, ByRef rstrShonichi, ByRef rintShoyobi)
'************************************************************************
'*	関数名			: Function afGetKessanDayGatsudoFlg
'*	機能概要		: 決算日と月度ﾌﾗｸﾞを取得
'*	引数			: ByRef rintKessanDay	: 決算日(OUT)
'*					: ByRef rintGatsudoFlg	: 月度ﾌﾗｸﾞ(OUT)
'*					: ByRef rintKessanM		: 決算月(OUT)
'*					: ByRef rintNencoFlg	: 年度ﾌﾗｸﾞ(OUT)
'*					: ByRef rstrShonichi	: 週初日(OUT)
'*					: ByRef rintShoyobi		: 週初曜日(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'************************************************************************
Dim xTempCnt
Dim xTempTbl()
Dim xResultCode
	
Dim xParameterList

	afGetKessanDayGatsudoFlg = False
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [M_企業].[決算日]"
	xStr = xStr & ",[M_企業].[月度ﾌﾗｸﾞ]"

	xStr = xStr & ",[M_企業].[決算月]"
	xStr = xStr & ",[M_企業].[年度ﾌﾗｸﾞ]"
	xStr = xStr & ",[M_企業].[週初日]"
	xStr = xStr & ",[M_企業].[週初曜日]"
	
	
	xStr = xStr & " FROM [M_企業]"
	xStr = xStr & " WHERE [M_企業].[企業CD] = ? "
	Call xParameterList.AddNumeric(apstrLogonKigyoCd, 8, 0)
	
    xResultCode = cfSelectArrayData_CPT(xStr, xParameterList, xTempCnt, xTempTbl, "afGetKessanDayGatsudoFlg(default_Control.asp)", apstrPGID, apblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		rintKessanDay   = CLng(xTempTbl(0,0))
		rintGatsudoFlg  = CLng(xTempTbl(1,0))
		rintKessanM		= CLng(xTempTbl(2,0))
		rintNencoFlg    = CLng(xTempTbl(3,0))
		rstrShonichi    = xTempTbl(4,0)
		rintShoyobi    = CLng(xTempTbl(5,0))
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
        Else
        End If
		Set xParameterList = Nothing
		apstrMessage = MSG_ERR001
		Exit Function
    End Select
	
	afGetKessanDayGatsudoFlg = True
	
End Function

Function afGetTaishoKikanFromAndTo(vTaishoKikanShiteiMethod,vTaishoKikanShiteiRange,rTaishoKikanFrom,rTaishoKikanTo)
'************************************************************************
'*  関数名      : Function afGetTaishoKikanFromAndTo
'*  機能概要    : 対象期間From / Toをyyyy/mm/ddまで決定しセットする
'*  引数        : vTaishoKikanShiteiMethod : 対象期間の指定条件
'*  引数        : vTaishoKikanShiteiRange  : 対象期間の指定範囲(単日指定or範囲指定)
'*              : rTaishoKikanFrom : 対象期間From
'*              : rTaishoKikanTo   : 対象期間To
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴	: Rev 16.8.18  新規作成 by 藤本
'************************************************************************
    Dim xintKessanDay		'決算日
    Dim xintGatsudoFlg		'月度ﾌﾗｸﾞ
    Dim xintKessanM			'決算月
    Dim xWeekday			'曜日
    Dim xintNendoFlg    	'年度ﾌﾗｸﾞ
    Dim xstrShonichi    	'週初日
    Dim xintShoyobi    	    '週初曜日
    Dim xstrTaishoKikanFrom '対象期間From

    afGetTaishoKikanFromAndTo = False

    Select Case vTaishoKikanShiteiMethod
    Case P_CON_DATEKIKAN_DATEKUBUN_NENDO , P_CON_DATEKIKAN_DATEKUBUN_GATSUDO
	    '決算日＆月度ﾌﾗｸﾞを取得
	    If Not(afGetKessanDayGatsudoFlg(xintKessanDay, xintGatsudoFlg, xintKessanM, xintNendoFlg, xstrShonichi, xintShoyobi)) Then
		    apstrMessage = MSG_ERR001
	        Exit Function
	    End If
    End Select

    Select Case vTaishoKikanShiteiMethod
    Case P_CON_DATEKIKAN_DATEKUBUN_NENDO
	    'Fromの年度より年度開始日と年度終了日を取得し、それぞれ対象期間FromとToへセット
        Call csChangeNendo(Left(apRequestDataMap.GetStr("dateTaishoDateFrom"),4),xintKessanM,xintKessanDay,xintNendoFlg,xintGatsudoFlg,rTaishoKikanFrom,rTaishoKikanTo)
        If vTaishoKikanShiteiRange = P_CON_DATEKIKAN_HANNI Then
	        '範囲指定であれば、Toの年度より年度終了日を取得し対象期間Toに上書き
	        Call csChangeNendo(Left(apRequestDataMap.GetStr("dateTaishoDateTo"),4), xintKessanM , xintKessanDay, xintNendoFlg , xintGatsudoFlg, xstrTaishoKikanFrom, rTaishoKikanTo)
        End If
    Case P_CON_DATEKIKAN_DATEKUBUN_GATSUDO
	    'Fromの年月より月度開始日と終了日を取得し、それぞれ対象期間FromとToへセット
	    Call csGetGetudoDate(Left(apRequestDataMap.GetStr("dateTaishoDateFrom"),7), xintKessanDay, xintGatsudoFlg, rTaishoKikanFrom, rTaishoKikanTo)
        If vTaishoKikanShiteiRange = P_CON_DATEKIKAN_HANNI Then
	        '範囲指定であれば、Toの年月より終了日を取得し対象期間Toに上書き
	        Call csGetGetudoDate(Left(apRequestDataMap.GetStr("dateTaishoDateTo"),7), xintKessanDay, xintGatsudoFlg, xstrTaishoKikanFrom, rTaishoKikanTo)
        End If
    Case P_CON_DATEKIKAN_DATEKUBUN_WEEK
        rTaishoKikanFrom = apRequestDataMap.GetStr("hidTaishoDateFrom_WeekFirstDate")
        rTaishoKikanTo   = apRequestDataMap.GetStr("hidTaishoDateTo_WeekLastDate")
    Case Else
        If vTaishoKikanShiteiRange = P_CON_DATEKIKAN_TANJITSU Then
            rTaishoKikanFrom = apRequestDataMap.GetStr("dateTaishoDateFrom")
            rTaishoKikanTo = rTaishoKikanFrom
        Else
            rTaishoKikanFrom = apRequestDataMap.GetStr("dateTaishoDateFrom")
            rTaishoKikanTo = apRequestDataMap.GetStr("dateTaishoDateTo")
        End If
    End Select

    afGetTaishoKikanFromAndTo = True
End Function

Function afGetTaishoTenpoSubQuery(vintFcMode,vstrLogonKigyoCd,vstrLogonUserId,vlngKigyoCode,vstrTenpoCodeCsv,vstrGyotaiCodeCsv,vstrChikuCodeCsv,vstrBunsekiGroupCodeCsv,vGroupFlg,rParameterList)
'************************************************************************
'*  関数名      : Function afGetTaishoKikanFromAndTo
'*  機能概要    : 対象店舗をSELECTするサブクエリを生成し返却する
'*  引数        : vintFcMode        : FCMode
'*              : vstrLogonKigyoCd  : ログオン企業CD
'*              : vstrLogonUserId   : ログオンユーザID
'*              : vlngKigyoCode     : 企業セレクトの選択値
'*              : vstrTenpoCodeCsv  : 店舗セレクトの選択値
'*              : vstrGyotaiCodeCsv : 業態セレクトの選択値
'*              : vstrChikuCodeCsv  : 地区セレクトの選択値
'*              : vstrBunsekiGroupCodeCsv : 分析グループセレクトの選択値
'*              : vGroupFlg         : グループ化するかのフラグ(True：グループ化、False：グループ化しない)
'*              : rParameterList    : Parameterリスト
'*  戻り値      : 返却するSQL文字列
'*  備考        :
'*  更新履歴	: Rev 16.8.18  新規作成 by 藤本
'*              : Rev 17.2.3   No.16_071 売上データダウンロード検索条件制御 by 江崎
'************************************************************************
    Dim xSql
    Dim xValues
    Dim xIdx

    xSql = ""
    If vGroupFlg Then
	    xSql = xSql & " SELECT M_店舗.企業CD "
    Else
	    xSql = xSql & " SELECT * "
    End If
	xSql = xSql & " FROM M_店舗 WITH(NOLOCK) "
    '店舗絞り込み
	xSql = xSql & " WHERE EXISTS ( "
	xSql = xSql & "        SELECT * FROM ( "
	'店舗セレクトが選択なしの場合は、閉店店舗も表示するため、基点日は指定しない
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(vintFcMode, vstrLogonKigyoCd, vstrLogonUserId, 9, "", vlngKigyoCode, vstrTenpoCodeCsv, rParameterList)
	xSql = xSql & "       ) WK_選択店舗 "
	xSql = xSql & "       WHERE M_店舗.企業CD = WK_選択店舗.企業CD AND M_店舗.店舗CD = WK_選択店舗.店舗CD "
	xSql = xSql & "   ) "
		
	'業態絞り込み
    If vstrGyotaiCodeCsv <> "" And InStr("," & vstrGyotaiCodeCsv & ",", ",0,") <= 0 Then
		xSql = xSql & "   AND EXISTS ( "
		xSql = xSql & "      SELECT * "
		xSql = xSql & "        FROM M_業態 WITH(NOLOCK) "
		xSql = xSql & "       WHERE M_業態.企業CD = M_店舗.企業CD"
		xSql = xSql & "         AND M_業態.業態CD = M_店舗.業態CD"
	    xSql = xSql & "         AND ( "
		'業態CD指定
		xValues = Split(vstrGyotaiCodeCsv, ",")
		For xIdx = 0 To UBound(xValues)
			If (xIdx <> 0) Then
			    xSql = xSql & " OR "
			End If
	        xSql = xSql & "        ( [M_業態].[企業CD] = ? AND [M_業態].[業態CD] = ? ) "
            Call rParameterList.AddNumeric(CLng(Left(xValues(xIdx),8)),8,0)	    '業態CD左8桁(企業CD)
            Call rParameterList.AddNumeric(CLng(Right(xValues(xIdx),4)),4,0)	'業態CD右4桁(業態CD)
		Next
		xSql = xSql & "         ) "
		xSql = xSql & "   ) "
	End If
		
	'地区絞り込み
    If vstrChikuCodeCsv <> "" And InStr("," & vstrChikuCodeCsv & ",", ",0,") <= 0 Then
		xSql = xSql & "   AND EXISTS ( "
		xSql = xSql & "      SELECT * "
		xSql = xSql & "        FROM M_地区 WITH(NOLOCK) "
		xSql = xSql & "       WHERE M_地区.企業CD = M_店舗.企業CD"
		xSql = xSql & "         AND M_地区.地区CD = M_店舗.地区CD"
	    xSql = xSql & "         AND ( "
	    '地区CD指定
        xValues = Split(vstrChikuCodeCsv, ",")
	    For xIdx = 0 To UBound(xValues)
		    If (xIdx <> 0) Then
			    xSql = xSql & " OR "
		    End If
	        xSql = xSql & "        ( [M_地区].[企業CD] = ? AND [M_地区].[地区CD] = ? ) "
            Call rParameterList.AddNumeric(CLng(Left(xValues(xIdx),8)),8,0)	    '地区CD左8桁(企業CD)
            Call rParameterList.AddNumeric(CLng(Right(xValues(xIdx),4)),4,0)	'地区CD右4桁(地区CD)
	    Next
	    xSql = xSql & "        ) "
		xSql = xSql & "   ) "
	End If
		
	'分析ｸﾞﾙｰﾌﾟ絞り込み
    If vstrBunsekiGroupCodeCsv <> "" And InStr("," & vstrBunsekiGroupCodeCsv & ",", ",0,") <= 0 Then
		xSql = xSql & "   AND EXISTS ( "
		xSql = xSql & "      SELECT * "
		xSql = xSql & "            FROM MT_分析ｸﾞﾙｰﾌﾟ WITH(NOLOCK) "
		xSql = xSql & "      INNER JOIN MT_分析ｸﾞﾙｰﾌﾟ設定 WITH(NOLOCK) "
		xSql = xSql & "              ON MT_分析ｸﾞﾙｰﾌﾟ設定.企業CD       = MT_分析ｸﾞﾙｰﾌﾟ.企業CD "
		xSql = xSql & "             AND MT_分析ｸﾞﾙｰﾌﾟ設定.分析ｸﾞﾙｰﾌﾟCD = MT_分析ｸﾞﾙｰﾌﾟ.分析ｸﾞﾙｰﾌﾟCD "
		xSql = xSql & "      WHERE MT_分析ｸﾞﾙｰﾌﾟ設定.店舗CD = M_店舗.店舗CD "
	    xSql = xSql & "        AND ( "
	    '分析ｸﾞﾙｰﾌﾟCD
        xValues = Split(vstrBunsekiGroupCodeCsv, ",")
	    For xIdx = 0 To UBound(xValues)
		    If (xIdx <> 0) Then
			    xSql = xSql & " OR "
		    End If
	        xSql = xSql & "        ( [MT_分析ｸﾞﾙｰﾌﾟ設定].[企業CD] = ? AND [MT_分析ｸﾞﾙｰﾌﾟ設定].[分析ｸﾞﾙｰﾌﾟCD] = ? ) "
            Call rParameterList.AddNumeric(CLng(Left(xValues(xIdx),8)),8,0)	    '分析ｸﾞﾙｰﾌﾟCD左8桁(企業CD)
            Call rParameterList.AddNumeric(CLng(Right(xValues(xIdx),4)),4,0)	'分析ｸﾞﾙｰﾌﾟCD右4桁(分析ｸﾞﾙｰﾌﾟCD)
	    Next
	    xSql = xSql & "        ) "
		xSql = xSql & "   ) "
	End If

    If vGroupFlg Then
	    xSql = xSql & " GROUP BY M_店舗.企業CD"
    End If

    afGetTaishoTenpoSubQuery = xSql

End Function

%>
