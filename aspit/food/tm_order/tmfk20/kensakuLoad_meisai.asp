<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)   
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfk20/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_meisai.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'*              : Rev 18.10.16 No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'*              : Rev 20.10.14 【保守対応】No.195 食材名称が正常に表示されない（食材使用可否・取扱終了設定） by 松尾
'*              : Rev 22.4.13  【保守対応】No.360 タイムアウトエラーの頻発 by 松尾
'*              : Rev 22.6.8   V2A9-488 トーホー様買掛システム（1次フェーズ）店舗毎単価対応 by 廣瀬
'************************************************************************
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Err.Raise 9999, , "Session Timeout"
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    '基本情報
	agstrLogName				= apRequestDataMap.GetStr("strLogName")
	apstrWorkCreateDate			= apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
	apstrSourceId				= apRequestDataMap.GetStr("strSourceId")
	apstrServerName             = cfGetServerName()

    '取得済み引き継ぎ情報
	apblnEnabledZaiko					= apRequestDataMap.GetBool("blnEnabledZaiko")
	apblnToriatsukai_Hacchu				= apRequestDataMap.GetBool("blnToriatsukai_Hacchu")
	apblnToriatsukai_Zaiko				= apRequestDataMap.GetBool("blnToriatsukai_Zaiko")

	apstrKitenDay                       = apRequestDataMap.GetStr("idSelect_Common_KitenDay")
	apintOrderbookKubun                 = apRequestDataMap.GetInt("intOrderbookKubun", P_CON_ORDERBOOK_KUBUN_ANY)
    aplngSiyoShokuzaiKubunValue         = apRequestDataMap.GetLng("hidSiyoShokuzaiKubun", -1)
    aplngGyotaiEndSiyoKubunValue        = apRequestDataMap.GetLng("hidGyotaiEndSiyoKubun", -1)
	If apstrWkComType = CON_SIIRE Then
	    apintOrderbookKubun = P_CON_ORDERBOOK_KUBUN_HACCHU
	End If

    aplngCurrentPage			        = apRequestDataMap.GetInt("lngCurrentPage", 1)
    If (aplngCurrentPage <= 0) Then
        aplngCurrentPage = 1
    End If

    Call csOutputLogDebug("Main(kensakuLoad_meisai.asp)", "【処理時間確認】リクエストパラメタ読込開始", agblnDebugMode)

    '画面入力の読込「検索基準区分（食材ベース／業態ベース／店舗ベース）」により分岐
    Call asGetRequestParametersFromInput()
    
    If apstrSourceId = "" Then
        Call csCollectOperationLog("検索実行")
    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    Call csOutputLogDebug("Main(kensakuLoad_meisai.asp)", "【処理時間確認】DB処理開始", agblnDebugMode)
    If cfConnectDatabase Then
        'メイン処理呼び出し
        Call asAjaxMain()
        
        'DB接続解除
        Call cfCloseDatabase
    Else
        'DB接続エラー
        aplngResultCode = G_CON_RESULT_CODE_NG
    End If
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Call csOutputLogDebug("Main(kensakuLoad_meisai.asp)", "【処理時間確認】描画処理開始", agblnDebugMode)
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        If aplngSearchMode = P_CON_SEARCH_MODE_SEARCH Then
            Call asCreateHtml_MeisaiSearch()
        Else
            aplngResultCode = P_CON_RESULT_CODE_CSV_DOWNLOAD_OK
            Call asCreateHtml_MeisaiSearch_DownLoad()
        End If
    Else
        Call asCreateHtml_MeisaiSearch_Error()
    End If
    Set apRequestDataMap = Nothing
    Call csOutputLogDebug("Main(kensakuLoad_meisai.asp)", "【処理時間確認】処理終了：終了値" & aplngResultCode, agblnDebugMode)

Sub asGetRequestParametersFromInput()
'************************************************************************
'*  関数名      : Sub asGetRequestParametersFromInput()
'*  機能概要    : 画面からのパラメタ取得
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by　八太
'************************************************************************
    Dim xstrSuffix
    xstrSuffix = ""

    '検索モード（検索／CSVダウンロード）
    aplngSearchMode                     = apRequestDataMap.GetLng("lngSearchMode", P_CON_SEARCH_MODE_SEARCH)

    '検索基準区分
	aplngKensakuKijunKubun		        = apRequestDataMap.GetLng("hidKensakuKijunKubun", P_CON_DISPLAY_SHOKUZAI_BASE)

    Select Case aplngKensakuKijunKubun
        Case P_CON_DISPLAY_SHOKUZAI_BASE
            xstrSuffix = ""
        Case P_CON_DISPLAY_GYOTAI_BASE
            xstrSuffix = "Gyotai"
        Case P_CON_DISPLAY_TENPO_BASE
            xstrSuffix = "Tenpo"
    End Select
	aplngDisplayCount					= apRequestDataMap.GetLng("lngDisplayCount" & xstrSuffix, apRequestDataMap.GetLng("lngDisplayCount", P_CON_MAX_COUNT_DEFAULT))

	apstrKigyoShokuzaiCd				= apRequestDataMap.GetStrNullToDefault("strKigyoShokuzaiCd", "")
    apstrGyoshaShokuzaiCd               = apRequestDataMap.GetStrNullToDefault("strGyoshaShokuzaiCd", "")
    aplngShiiresakiCd                   = apRequestDataMap.GetLng("strSiiresakiCd", 0)

	aplngKigyoCd						= apRequestDataMap.GetLng("lngKigyoCd" & xstrSuffix, apRequestDataMap.GetLng("hidKigyoCd", 0))
    aplngGyotaiCd						= apRequestDataMap.GetLng("lngGyotaiCd" & "Gyotai", apRequestDataMap.GetLng("hidReuseGyotaiCd", 0))
    aplngTenpoCd						= apRequestDataMap.GetLng("lngTenpoCd" & "Tenpo", apRequestDataMap.GetLng("hidReuseTenpoCd", 0))

	aplngEigyoshoCd                     = apRequestDataMap.GetLng("lngEigyoshoCd", 0)
    apstrGyotaiCdCSV					= apRequestDataMap.GetStrNullToDefault("lngGyotaiCd" & xstrSuffix, "")
	apstrChikuCdCSV						= apRequestDataMap.GetStrNullToDefault("lngChikuCd" & xstrSuffix, "")
    apstrTenpoCdCSV                     = apRequestDataMap.GetStrNullToDefault("lngTenpoCd" & xstrSuffix, "")
	apstrShiiresakiCdCSV	         	= apRequestDataMap.GetStrNullToDefault("lngShiiresakiCd" & xstrSuffix, "")
	apintSortOrder						= apRequestDataMap.GetInt("intSortOrder" & xstrSuffix, apRequestDataMap.GetLng("hidSortOrder", cfIIf(aplngKensakuKijunKubun = P_CON_DISPLAY_SHOKUZAI_BASE, cfIIf(apstrWkComType = CON_SIIRE, P_CON_SORT_EIGYOSHO_TENPO_CD, P_CON_SORT_GYOTAI_TENPO_CD), P_CON_SORT_SHOKUZAI_CD)))

    aplngDaiBunruiCd                    = apRequestDataMap.GetLng("lngDaiBunruiCd" & xstrSuffix, 0)
    aplngChuBunruiCd                    = apRequestDataMap.GetLng("lngChuBunruiCd" & xstrSuffix, 0)
	apdateKijunDate						= apRequestDataMap.GetStrNullToDefault("dateKijunDate" & xstrSuffix, apRequestDataMap.GetStr("dateKijunDate"))
    apstrKigyoShokuzaiCdFrom     		= Trim(apRequestDataMap.GetStrNullToDefault("strKigyoShokuzaiCdFrom" & xstrSuffix, ""))
    apstrKigyoShokuzaiCdTo     		    = Trim(apRequestDataMap.GetStrNullToDefault("strKigyoShokuzaiCdTo" & xstrSuffix, ""))
    apstrShokuzaiName                   = Trim(apRequestDataMap.GetStrNullToDefault("strKigyoShokuzaiName" & xstrSuffix, ""))

    apintHacchuShiire                   = apRequestDataMap.GetInt("intHacchuShiire" & xstrSuffix, P_CON_TENPO_CONDITION_HACCHU_ZAIKO_ALL)
    apintChkNoTrade                     = apRequestDataMap.GetInt("chkNoTrade" & xstrSuffix, 0)
    apintZaikoTanaoroshi                = apRequestDataMap.GetInt("intZaikoTanaoroshi" & xstrSuffix, P_CON_TENPO_CONDITION_HACCHU_ZAIKO_ALL)
    apintOBHacchu                       = apRequestDataMap.GetInt("intOBHacchu" & xstrSuffix, P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_ALL)
    apintOBZaiko                        = apRequestDataMap.GetInt("intOBZaiko" & xstrSuffix, P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_ALL)
	apstrGyotaiOBCSV    	         	= apRequestDataMap.GetStrNullToDefault("lngHacchuBunruiCd" & "Gyotai", "")
	apstrTenpoOBCSV    	         		= apRequestDataMap.GetStrNullToDefault("lngHacchuBunruiCd" & "Tenpo", "")
    apintChkTradeOnTenpo                = apRequestDataMap.GetInt("chkTradeOnTenpo" & xstrSuffix, 0)
	apintFcKubun						= apRequestDataMap.GetInt("intFCKubun" & xstrSuffix, P_CON_FC_KUBUN_ALL)

    aplngOutputCondition                = apRequestDataMap.GetLng("lngOutputCondition" & xstrSuffix, apRequestDataMap.GetLng("hidOutputCondition", P_CON_OUTPUT_CONDITION_SHOKUZAI))

    '企業CDの設定
    If apstrWkComType = CON_HONBU Then
        aplngWorkKigyoCd = aplngLogonKigyoCd
    ElseIf apstrWkComType = CON_SIIRE Then
        aplngWorkKigyoCd = aplngKigyoCd
    End If

End Sub
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
    
    If apstrSourceId = "" Then

		'--------------------------------------------------------
		' ワークテーブル内のデータ事前削除
		'--------------------------------------------------------
		If Not afDeleteWork_MeisaiSearch() Then
			Exit Sub
		End If

		'--------------------------------------------------------
		' 検索結果を全てワークテーブルに登録（店舗ベース）
		'--------------------------------------------------------
        If aplngKensakuKijunKubun <> P_CON_DISPLAY_GYOTAI_BASE Then
		    If Not afInsertWork_MeisaiSearch_Tenpo() Then
			    Exit Sub
		    End If
        End If

		'--------------------------------------------------------
		' 検索結果を全てワークテーブルに登録（業態ベース）
		'--------------------------------------------------------
        If aplngKensakuKijunKubun = P_CON_DISPLAY_GYOTAI_BASE Then
		    If Not afInsertWork_MeisaiSearch_Gyotai() Then
			    Exit Sub
		    End If
        End If

	    '--------------------------------------------------------
	    ' 画面指定に応じてワークテーブルの行番号と単価を更新
	    '--------------------------------------------------------
		If Not afUpdateWork_RowNumberAndUnitCost() Then
			Exit Sub
		End If
	End If
	
    If aplngSearchMode = P_CON_SEARCH_MODE_DONWLOAD Then
	    '--------------------------------------------------------
	    ' CSVDL時は件数が0件か否かを確認する
	    '--------------------------------------------------------
	    If Not afGetWorkDataCount_ForCSV() Then
		    Exit Sub
	    End If
    Else
	    '--------------------------------------------------------
	    ' 明細表示用データを取得
	    '--------------------------------------------------------
	    If Not afGetWorkDataList() Then
		    Exit Sub
	    End If

	    '--------------------------------------------------------
	    ' 検索条件用データを取得
	    '--------------------------------------------------------
        If Not afGetKensakuJyokenData() Then
            Exit Sub
        End If

	    If apstrSourceId = "" And aplngDataCount = 0 Then
		    aplngResultCode = G_CON_RESULT_CODE_NO_DATA
	    End If
    End If    

    '--------------------------------------------------------
    ' 店舗毎単価の使用有無を取得
    '--------------------------------------------------------
    If Not afGetPerTenpoTankaUsing() Then
        Exit Sub
    End If

    
End Sub


Function afDeleteWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afDeleteWork_MeisaiSearch
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteWork_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文
	xSql = ""
	xSql = xSql & "DELETE FROM [WM_食材設定状況確認] "
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [サーバー名] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	Call xParameterList.AddVarchar(apstrServerName, 20)		'サーバー名, varchar(20)
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteWork_MeisaiSearch(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afDeleteWork_MeisaiSearch = True
    Case Else
        'SQL_NG
        afDeleteWork_MeisaiSearch = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function afInsertWork_MeisaiSearch_Tenpo()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch_Tenpo
'*  機能概要    : 検索結果をワークテーブルに登録（店舗ベース）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.8 新規作成 by　八太
'************************************************************************
 	Dim xSql
	Dim xParameterList
	Dim xDBResult
    Dim xlngRealMaxCountPlusOne

    afInsertWork_MeisaiSearch_Tenpo = False

    '先行して処理件数の確認（検索時5,000件、DL時100,000件を超える場合は処理中断）

    If cLng(aplngSearchMode) = P_CON_SEARCH_MODE_SEARCH Then
        xlngRealMaxCountPlusOne = P_CON_MAX_VALUE_SEARCH
    Else
        xlngRealMaxCountPlusOne = P_CON_MAX_VALUE_DOWNLOAD
    End If
    xlngRealMaxCountPlusOne = xlngRealMaxCountPlusOne + 1

	Set xParameterList = New ParameterList
	'SQL文
    xSql = ""    
    '--INSERT
    xSql = xSql & afCreateSql_InsertPhrase_Tenpo(xParameterList)
    '--SELECT
    xSql = xSql & afCreateSql_SelectPhrase_Tenpo(xParameterList, xlngRealMaxCountPlusOne)
	'--FROM
    xSql = xSql & afCreateSql_FromPhrase_Tenpo(xParameterList)
	'--WHERE
    xSql = xSql & afCreateSql_WherePhrase_Tenpo(xParameterList)

	'INSERT実行
    xParameterList.CommandTimeout = SQL_TIMEOUT
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_MeisaiSearch_Tenpo(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        '件数オーバーなら終了
        If  xDBResult.RecordCnt = xlngRealMaxCountPlusOne Then
            If cLng(aplngSearchMode) = P_CON_SEARCH_MODE_SEARCH Then
                aplngResultCode = P_CON_RESULT_CODE_MAXCOUNT_OVER_SEARCH
            Else
                aplngResultCode = P_CON_RESULT_CODE_MAXCOUNT_OVER_DOWNLOAD
            End If            
	        Set xParameterList = Nothing
            Exit Function
        Else
            '処理続行
        End If
        afInsertWork_MeisaiSearch_Tenpo = True
    Case Else
        'SQL_NG
        afInsertWork_MeisaiSearch_Tenpo = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select

	Set xParameterList = Nothing
	
End Function


Function afCreateSql_InsertPhrase_Tenpo(ByRef rParameterList)
'************************************************************************
'*  関数名      : Function afCreateSql_InsertPhrase_Tenpo
'*  機能概要    : SQL作成・INSERT部（店舗ベース）
'*  引数        : rParameterList：パラメタリスト（参照渡し）
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.8 新規作成 by　八太
'************************************************************************
    Dim xSql
    afCreateSql_InsertPhrase_Tenpo = ""
    xSql = xSql & " INSERT INTO WM_食材設定状況確認 ("
    xSql = xSql & "     SESSIONID"
    xSql = xSql & "   , 作成日時"
    xSql = xSql & "   , サーバー名"
    xSql = xSql & "   , 企業CD"
    xSql = xSql & "   , 店舗CD"
    xSql = xSql & "   , 企業食材CD"
    xSql = xSql & "   , 業者食材CD"
    xSql = xSql & "   , 業態CD"
    xSql = xSql & "   , 地区CD"
    xSql = xSql & "   , 食材ID"
    xSql = xSql & "   , 店舗名称"
    xSql = xSql & "   , 食材名称"
    xSql = xSql & "   , 業態名称"
    xSql = xSql & "   , 半製品区分"
    xSql = xSql & "   , 承認ステータス"
    xSql = xSql & "   , 単価"
    xSql = xSql & "   , 本部売価"
    xSql = xSql & "   , 店舗売価"
    xSql = xSql & "   , 単価単位"
    xSql = xSql & "   , 発注単位"
    xSql = xSql & "   , 発注入数"
    xSql = xSql & "   , 発注単価"
    xSql = xSql & "   , 仕入先CD"
    xSql = xSql & "   , 仕入先名称"
    xSql = xSql & "   , 配送部門CD"
    xSql = xSql & "   , 配送部門名称"
    xSql = xSql & "   , 営業所CD"
    xSql = xSql & "   , 営業所名称"
    xSql = xSql & "   , 店舗仕入先選択存在ﾌﾗｸﾞ"
    xSql = xSql & "   , 業態不使用ﾌﾗｸﾞ"
    xSql = xSql & "   , 店舗不使用ﾌﾗｸﾞ"
    xSql = xSql & "   , 仕入先取引終了日"
    xSql = xSql & "   , 取扱開始日"
    xSql = xSql & "   , 取扱終了日_食材ﾏｽﾀ"
    xSql = xSql & "   , 取扱終了日_発注仕入"
    xSql = xSql & "   , 取扱終了日_在庫"
    xSql = xSql & "   , 店舗終了日ﾌﾗｸﾞ_発注"
    xSql = xSql & "   , 店舗終了日ﾌﾗｸﾞ_在庫"
    xSql = xSql & "   , OB登録"
    xSql = xSql & "   , 発注分類CD"
    xSql = xSql & "   , 発注分類名称"
    xSql = xSql & "   , 企業食材マスタ関連付けﾌﾗｸﾞ"
    xSql = xSql & "   , 大分類CD"
    xSql = xSql & "   , 中分類CD"
    xSql = xSql & "   , 更新日"
    xSql = xSql & "   , 優先順位"
    xSql = xSql & "   , 行番号"
    xSql = xSql & " )"

    afCreateSql_InsertPhrase_Tenpo = xSql
End Function

Function afCreateSql_SelectPhrase_Tenpo(ByRef rParameterList, byVal vlngRealMaxCountPlusOne)
'************************************************************************
'*  関数名      : Function afCreateSql_SelectPhrase_Tenpo
'*  機能概要    : SQL作成・SELECT部（店舗ベース）
'*  引数        : rParameterList：パラメタリスト（参照渡し）
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.8 新規作成 by　八太
'************************************************************************
    Dim xSql
    Dim xSqlTop
    afCreateSql_SelectPhrase_Tenpo = ""

    xSqlTop = "TOP " & cStr(vlngRealMaxCountPlusOne) & " "

    xSql = xSql & " SELECT " & xSqlTop
	xSql = xSql & " ? AS [SESSIONID]"
	xSql = xSql & ",? AS [作成日時]"
	xSql = xSql & ",? AS [サーバー名]"
	Call rParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call rParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	Call rParameterList.AddVarchar(apstrServerName, 20)				'サーバー名, varchar(20)
    xSql = xSql & ", M_店舗.企業CD "
    xSql = xSql & ", M_店舗.店舗CD "
    xSql = xSql & ", ISNULL(TMP_食材半製品.企業食材CD, '') AS 企業食材CD "
    xSql = xSql & ", TMP_食材半製品.業者食材CD "
    xSql = xSql & ", M_店舗.業態CD " 
    xSql = xSql & ", M_店舗.地区CD "
    xSql = xSql & ", TMP_食材半製品.食材ID "
    xSql = xSql & ", M_店舗.店舗名称 "
    If apstrWkComType = CON_SIIRE And aplngKensakuKijunKubun = P_CON_DISPLAY_TENPO_BASE Then
        '仕入先ログイン時の店舗のときは、食材名は明細内で使うため、業者食材名称が優先
        xSql = xSql & ", ISNULL(TMP_食材半製品.業者食材名称, ISNULL(M_企業食材.企業食材名称, TMP_食材半製品.企業食材名称)) AS 企業食材名称 "
    Else
        '上記以外は起業食材名が優先（食材検索の検索条件ラベル表示、本部ログインでの店舗明細内とも企業食材名称）
        xSql = xSql & ", ISNULL(M_企業食材.企業食材名称, TMP_食材半製品.企業食材名称) AS 企業食材名称 "
    End If
    xSql = xSql & ", '' AS 業態名称 "
    xSql = xSql & ", TMP_食材半製品.半製品区分 "
    xSql = xSql & ", CASE WHEN TMP_食材半製品.承認ステータス IS NULL THEN ( "
    xSql = xSql & "      CASE WHEN TMP_食材半製品.企業反映日付 IS NULL THEN 0     "
    xSql = xSql & "           WHEN TMP_食材半製品.企業反映日付 < ISNULL(TMP_食材半製品.修正日付,TMP_食材半製品.登録日付) THEN 1  "
    xSql = xSql & "           ELSE 2 END "
    xSql = xSql & "       ) "
    xSql = xSql & "       ELSE TMP_食材半製品.承認ステータス "
    xSql = xSql & "  END AS 承認ステータス "
    xSql = xSql & ", CASE WHEN M_企業仕入先.店舗毎単価使用区分 = 1 AND M_業者企業食材_店舗毎.適用開始日 <= ? AND ? <= M_業者企業食材_店舗毎.適用終了日 "
    xSql = xSql & "      THEN CASE WHEN M_業者企業食材_店舗毎.新単価開始日 <= ? "
    Call rParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
    Call rParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
    Call rParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
    xSql = xSql & "          THEN M_業者企業食材_店舗毎.本部新売価 "
    xSql = xSql & "          ELSE M_業者企業食材_店舗毎.本部旧売価 "
    xSql = xSql & "      END "
    xSql = xSql & "      ELSE ISNULL(TMP_食材半製品.単価, 0) "
    xSql = xSql & "  END AS 単価 "
    xSql = xSql & ", CASE WHEN M_企業仕入先.店舗毎単価使用区分 = 1 AND M_業者企業食材_店舗毎.適用開始日 <= ? AND ? <= M_業者企業食材_店舗毎.適用終了日 "
    xSql = xSql & "      THEN CASE WHEN M_業者企業食材_店舗毎.新単価開始日 <= ? "
    Call rParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
    Call rParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
    Call rParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
    xSql = xSql & "          THEN M_業者企業食材_店舗毎.本部新売価 "
    xSql = xSql & "          ELSE M_業者企業食材_店舗毎.本部旧売価 "
    xSql = xSql & "      END "
    xSql = xSql & "      ELSE ISNULL(TMP_食材半製品.単価, 0) "
    xSql = xSql & "  END AS 本部売価 "
    xSql = xSql & ", CASE WHEN M_企業仕入先.店舗毎単価使用区分 = 1 AND M_業者企業食材_店舗毎.適用開始日 <= ? AND ? <= M_業者企業食材_店舗毎.適用終了日 "
    xSql = xSql & "      THEN CASE WHEN M_業者企業食材_店舗毎.新単価開始日 <= ? "
    Call rParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
    Call rParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
    Call rParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
    xSql = xSql & "          THEN CASE M_業者企業食材_店舗毎.店舗新単価適用区分 "
    xSql = xSql & "              WHEN 0 THEN M_業者企業食材_店舗毎.本部新売価 * (100 + M_業者企業食材_店舗毎.店舗新売価) / 100 "
    xSql = xSql & "              WHEN 1 THEN M_業者企業食材_店舗毎.本部新売価 + M_業者企業食材_店舗毎.店舗新売価 "
    xSql = xSql & "              ELSE M_業者企業食材_店舗毎.店舗新売価 "
    xSql = xSql & "          END "
    xSql = xSql & "          ELSE CASE M_業者企業食材_店舗毎.店舗旧単価適用区分 "
    xSql = xSql & "              WHEN 0 THEN M_業者企業食材_店舗毎.本部旧売価 * (100 + M_業者企業食材_店舗毎.店舗旧売価) / 100 "
    xSql = xSql & "              WHEN 1 THEN M_業者企業食材_店舗毎.本部旧売価 + M_業者企業食材_店舗毎.店舗旧売価 "
    xSql = xSql & "              ELSE M_業者企業食材_店舗毎.店舗旧売価 "
    xSql = xSql & "          END "
    xSql = xSql & "      END "
    xSql = xSql & "      ELSE ISNULL(TMP_食材半製品.店舗売価, 0) "
    xSql = xSql & "  END AS 店舗売価 "
    xSql = xSql & ", ISNULL(WK_単価単位.単位名称, '') AS 単価単位 "
    xSql = xSql & ", ISNULL(WK_単価単位.単位名称, '') AS 発注単位 "
    xSql = xSql & ", TMP_食材半製品.発注入数 "
    xSql = xSql & ", 0 AS 発注単価 "
    xSql = xSql & ", TMP_食材半製品.業者CD "
    xSql = xSql & ", ISNULL(M_仕入先.仕入先名称, '') AS 仕入先名称 "
    xSql = xSql & ", CASE WHEN M_企業食材.配送区分 = 0 THEN M_企業食材.配送部門CD ELSE ISNULL(M_配送店舗設定.配送部門CD, 0) END AS 配送部門CD "
    xSql = xSql & ", '' AS 配送部門名称 "
    xSql = xSql & ", ISNULL(M_仕入先営業所設定.営業所CD, 0) AS 営業所CD "
    xSql = xSql & ", ISNULL(M_仕入先営業所.営業所名称, '') AS 営業所名称 "
    xSql = xSql & ", CASE WHEN M_店舗仕入先選択.企業CD IS NULL THEN 0 ELSE 1 END AS 店舗仕入先選択存在ﾌﾗｸﾞ "
    xSql = xSql & ", CASE WHEN WK_業態不使用食材.企業CD IS NULL THEN 0 ELSE 1 END AS 業態不使用ﾌﾗｸﾞ "
    xSql = xSql & ", CASE WHEN WK_店舗不使用食材.企業CD IS NULL THEN 0 ELSE 1 END AS 店舗不使用ﾌﾗｸﾞ "
    xSql = xSql & ", ISNULL(M_店舗仕入先選択.取引終了日, '9999/99/99') AS 仕入先取引終了日 "
    xSql = xSql & ", CASE WHEN TMP_食材半製品.半製品区分 = 0 "
    xSql = xSql & "       THEN TMP_食材半製品.取扱開始日 "
    xSql = xSql & "       ELSE M_企業食材.半製品取扱開始日 "
    xSql = xSql & "  END AS 取扱開始日 "
    xSql = xSql & ", CASE WHEN TMP_食材半製品.半製品区分 = 0 "
    xSql = xSql & "       THEN TMP_食材半製品.取扱終了日 "
    xSql = xSql & "       ELSE M_企業食材.半製品取扱終了日 "
    xSql = xSql & "  END AS 取扱終了日_食材ﾏｽﾀ "
    xSql = xSql & ", ISNULL( "
    xSql = xSql & "  CASE WHEN ISNULL(M_店舗別食材終了日設定.取扱終了日_発注仕入, '9999/99/99') < ISNULL(M_業態別食材終了日設定.取扱終了日_発注仕入, '9999/99/99') "
    xSql = xSql & "       THEN M_店舗別食材終了日設定.取扱終了日_発注仕入 "
    xSql = xSql & "       ELSE M_業態別食材終了日設定.取扱終了日_発注仕入  "
    xSql = xSql & "  END, '9999/99/99') AS 取扱終了日_発注仕入 "
    xSql = xSql & ", ISNULL( "
    xSql = xSql & "  CASE WHEN ISNULL(M_店舗別食材終了日設定.取扱終了日_在庫, '9999/99/99') < ISNULL(M_業態別食材終了日設定.取扱終了日_在庫, '9999/99/99') "
    xSql = xSql & "       THEN M_店舗別食材終了日設定.取扱終了日_在庫 "
    xSql = xSql & "       ELSE M_業態別食材終了日設定.取扱終了日_在庫  "
    xSql = xSql & "  END, '9999/99/99') AS 取扱終了日_在庫 "
    xSql = xSql & ", 0 AS 店舗終了日ﾌﾗｸﾞ_発注 "
    xSql = xSql & ", 0 AS 店舗終了日ﾌﾗｸﾞ_在庫 "
    xSql = xSql & ", 0 AS OB登録 "
    If aplngOutputCondition = P_CON_OUTPUT_CONDITION_OB_AND_SHOKUZAI Or _
       apintSortOrder = P_CON_SORT_OB_PRIORITY Then
        xSql = xSql & ", CASE WHEN WK_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IS NOT NULL "
        xSql = xSql & "    THEN CONVERT(numeric, CONVERT(varchar, WK_ｵｰﾀﾞﾌﾞｯｸ.Key区分) + RIGHT('0000' + CONVERT(varchar, WK_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD), 4)) "
        xSql = xSql & "    ELSE '99999' "
        xSql = xSql & "  END AS 発注分類CD "
        xSql = xSql & ", CASE WHEN WK_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IS NOT NULL "
        xSql = xSql & "    THEN WK_ｵｰﾀﾞﾌﾞｯｸ.発注分類名称 "
        xSql = xSql & "    ELSE 'オーダーブック登録なし' "
        xSql = xSql & "  END AS 発注分類名称 "
    Else
        xSql = xSql & ", 0 AS 発注分類CD "
        xSql = xSql & ", '' AS 発注分類名称 "
    End If
    xSql = xSql & ", CASE WHEN M_企業食材.企業食材CD IS NULL THEN 0 ELSE 1 END AS 企業食材マスタ関連付けﾌﾗｸﾞ "
    xSql = xSql & ", TMP_食材半製品.大分類CD "
    xSql = xSql & ", TMP_食材半製品.中分類CD "
	xSql = xSql & ", SUBSTRING(ISNULL( "
	xSql = xSql & "  CASE WHEN ISNULL(TMP_食材半製品.[登録日付]    , '') >= ISNULL(TMP_食材半製品.[修正日付], '') AND ISNULL(TMP_食材半製品.[登録日付]    , '') >= ISNULL(TMP_食材半製品.[企業反映日付], '') THEN TMP_食材半製品.[登録日付] "
    xSql = xSql & "       WHEN ISNULL(TMP_食材半製品.[修正日付]    , '') >= ISNULL(TMP_食材半製品.[登録日付], '') AND ISNULL(TMP_食材半製品.[修正日付]    , '') >= ISNULL(TMP_食材半製品.[企業反映日付], '') THEN TMP_食材半製品.[修正日付] "
    xSql = xSql & "       WHEN ISNULL(TMP_食材半製品.[企業反映日付], '') >= ISNULL(TMP_食材半製品.[登録日付], '') AND ISNULL(TMP_食材半製品.[企業反映日付], '') >= ISNULL(TMP_食材半製品.[修正日付]    , '') THEN TMP_食材半製品.[企業反映日付] "
    xSql = xSql & "  END, ''), 1, 10) AS 更新日 "
    If aplngOutputCondition = P_CON_OUTPUT_CONDITION_OB_AND_SHOKUZAI Or _
       apintSortOrder = P_CON_SORT_OB_PRIORITY Then
        xSql = xSql & ", ISNULL(WK_ｵｰﾀﾞﾌﾞｯｸ.優先順位, 0) AS 優先順位 "
    Else
        xSql = xSql & ", 0 AS 優先順位 "
    End If
    xSql = xSql & ", 0 AS 行番号 "
    afCreateSql_SelectPhrase_Tenpo = xSql


End Function


Function afCreateSql_FromPhrase_Tenpo(ByRef rParameterList)
'************************************************************************
'*  関数名      : Function afCreateSql_FromPhrase_Tenpo
'*  機能概要    : SQL作成・FROM部（業態ベース）
'*  引数        : rParameterList：パラメタリスト（参照渡し）
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.8 新規作成 by　八太
'************************************************************************
    Dim xSql
	Dim xArray
    Dim xIdx

    afCreateSql_FromPhrase_Tenpo = ""

    xSql = ""
	xSql = xSql & "FROM M_店舗 WITH(NOLOCK) "

    '＞FROM句共通JOIN部
    '注意：共通といってもJOIN単位に共通なだけで、中身は店舗と業態で異なる個所あり
    xSql = xSql & afCreateSql_FromPhraseCommon(rParameterList, 1)

    '＞店舗独自のJOIN

    '店舗セレクト
    'SELECTBOX選択
    xSql = xSql & "  INNER JOIN (  "
    If apstrWkComType = CON_HONBU Then
        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(SYS_PORTAL_ID_LOGIN_KBN_NORMAL, aplngWorkKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, apstrKitenDay, 0, apstrTenpoCdCSV, rParameterList)
    ElseIf apstrWkComType = CON_SIIRE Then
        xSql = xSql & "  SELECT 表示企業CD AS 企業CD, 表示店舗CD AS 店舗CD FROM MT_店舗選択表示 WITH (NOLOCK) "
        xSql = xSql & "  WHERE 表示企業CD = ? "
        xSql = xSql & "    AND 表示切替日 >= ? "
        Call rParameterList.AddNumeric(aplngWorkKigyoCd, 8, 0)			    '企業CD, numeric(8, 0)
        Call rParameterList.AddVarchar(apstrKitenDay, 10)			        '表示切替日, varchar(10)
        If apstrTenpoCdCSV  <> "" And apstrTenpoCdCSV  <> "0" And (InStr("," & apstrTenpoCdCSV & ",", ",0,") = 0) Then
            xSql = xSql & "  AND 表示店舗CD IN ( "
		    xArray = Split(apstrTenpoCdCSV, ",")
		    For xIdx = 0 To UBound(xArray)
			    If xIdx > 0 Then
				    xSql = xSql & ","
			    End If
			    xSql = xSql & "?"
			    Call rParameterList.AddNumeric(xArray(xIdx), 4, 0)		        '店舗CD…Numeric(4, 0)
		    Next
		    xSql = xSql & ")"
        End If
    End If
    xSql = xSql & "  ) AS WK_選択店舗  "
    xSql = xSql & "    ON WK_選択店舗.企業CD = M_店舗.企業CD  "
    xSql = xSql & "    AND WK_選択店舗.店舗CD = M_店舗.店舗CD  "

    '仕入先、配送部門のマスタ（店舗固有）
    xSql = xSql & "  LEFT JOIN M_配送店舗設定 WITH (NOLOCK)  "
    xSql = xSql & "    ON M_配送店舗設定.企業CD = M_店舗.企業CD  "
    xSql = xSql & "    AND M_配送店舗設定.店舗CD = M_店舗.店舗CD  "
    xSql = xSql & "  LEFT JOIN M_店舗仕入先選択 WITH (NOLOCK)  "
    xSql = xSql & "    ON M_店舗仕入先選択.企業CD = TMP_食材半製品.企業CD  "
    xSql = xSql & "    AND M_店舗仕入先選択.店舗CD = CASE  "
    xSql = xSql & "      WHEN M_企業食材.配送区分 = 1  "
    xSql = xSql & "      AND ISNULL(M_配送店舗設定.配送部門CD, 0) <> 0  "
    xSql = xSql & "      THEN M_配送店舗設定.配送部門CD  "
    xSql = xSql & "      WHEN M_企業食材.配送区分 <> 1  "
    xSql = xSql & "      AND M_企業食材.配送部門CD <> 0  "
    xSql = xSql & "      THEN M_企業食材.配送部門CD  "
    xSql = xSql & "      ELSE M_店舗.店舗CD  "
    xSql = xSql & "      END  "
    xSql = xSql & "    AND M_店舗仕入先選択.仕入先CD = TMP_食材半製品.業者CD  "
    xSql = xSql & "  LEFT JOIN M_仕入先営業所設定 WITH (NOLOCK)  "
    xSql = xSql & "    ON M_仕入先営業所設定.企業CD = M_店舗.企業CD  "
    xSql = xSql & "    AND M_仕入先営業所設定.店舗CD = M_店舗.店舗CD  "
    xSql = xSql & "    AND M_仕入先営業所設定.仕入先CD = TMP_食材半製品.業者CD  "
    xSql = xSql & "  LEFT JOIN M_仕入先営業所 WITH (NOLOCK)  "
    xSql = xSql & "    ON M_仕入先営業所.仕入先CD = TMP_食材半製品.業者CD  "
    xSql = xSql & "    AND M_仕入先営業所.営業所CD = M_仕入先営業所設定.営業所CD "

    '使用選択・店舗別終了設定関連のマスタ（店舗固有）
    xSql = xSql & "  LEFT JOIN M_使用食材選択 AS WK_店舗不使用食材 WITH (NOLOCK)  "
    xSql = xSql & "    ON WK_店舗不使用食材.企業CD = M_店舗.企業CD  "
    xSql = xSql & "    AND WK_店舗不使用食材.KeyCD = M_店舗.店舗CD  "
    xSql = xSql & "    AND WK_店舗不使用食材.企業食材CD = TMP_食材半製品.企業食材CD  "
    xSql = xSql & "    AND WK_店舗不使用食材.区分 = 1  "
    xSql = xSql & "  LEFT JOIN M_店舗別食材終了日設定 WITH (NOLOCK)  "
    xSql = xSql & "    ON M_店舗別食材終了日設定.企業CD = M_店舗.企業CD  "
    xSql = xSql & "    AND M_店舗別食材終了日設定.店舗CD = M_店舗.店舗CD  "
    xSql = xSql & "    AND M_店舗別食材終了日設定.企業食材CD = TMP_食材半製品.企業食材CD "
    xSql = xSql & "  LEFT JOIN M_企業仕入先 "
    xSql = xSql & "    ON M_企業仕入先.企業CD = M_店舗.企業CD "
    xSql = xSql & "    AND M_企業仕入先.仕入先CD = TMP_食材半製品.業者CD "
    xSql = xSql & "  LEFT JOIN M_業者企業食材_店舗毎 "
    xSql = xSql & "    ON M_業者企業食材_店舗毎.食材ID = TMP_食材半製品.食材ID "
    xSql = xSql & "    AND M_業者企業食材_店舗毎.店舗CD = M_店舗.店舗CD "


    afCreateSql_FromPhrase_Tenpo = xSql
End Function


Function afCreateSql_WherePhrase_Tenpo(byRef rParameterList)
'************************************************************************
'*  関数名      : Function afCreateSql_WherePhrase_Tenpo
'*  機能概要    : SQL作成・WHERE部（店舗ベース）
'*  引数        : rParameterList：パラメタリスト（参照渡し）
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.8 新規作成 by　八太
'************************************************************************
    Dim xSql
    Dim xArray
    Dim xIdx
    afCreateSql_WherePhrase_Tenpo = ""

    xSql = ""
	'--WHERE
    xSql = xSql & "WHERE "

    'WHERE句共通
    xSql = xSql & afCreateSql_WherePhraseCommon(rParameterList, 1)

    If apstrTenpoCdCSV  <> "" And apstrTenpoCdCSV  <> "0" And (InStr("," & apstrTenpoCdCSV & ",", ",0,") = 0) Then
        xSql = xSql & "  AND EXISTS ( "
        xSql = xSql & "    SELECT * FROM ("

        If apstrWkComType = CON_HONBU Then
            xSql = xSql & cfGetSelectedTenpoSubQuery_Param(SYS_PORTAL_ID_LOGIN_KBN_NORMAL, aplngWorkKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, apstrKitenDay, 0, apstrTenpoCdCSV, rParameterList)
        ElseIf apstrWkComType = CON_SIIRE Then
            xSql = xSql & "  SELECT 企業CD, 店舗CD FROM M_店舗 WK_JOIN店舗 WITH (NOLOCK) WHERE 企業CD = ? "
            Call rParameterList.AddNumeric(aplngWorkKigyoCd, 8, 0)			    '企業CD, numeric(8, 0)
            xSql = xSql & "  AND 店舗CD IN ( "
		    xArray = Split(apstrTenpoCdCSV, ",")
		    For xIdx = 0 To UBound(xArray)
			    If xIdx > 0 Then
				    xSql = xSql & ","
			    End If
			    xSql = xSql & "?"
			    Call rParameterList.AddNumeric(xArray(xIdx), 4, 0)		        '店舗CD…Numeric(4, 0)
		    Next
		    xSql = xSql & ")"
        End If

        xSql = xSql & "    ) AS WK_選択店舗 "
        xSql = xSql & "    WHERE "
        xSql = xSql & "          WK_選択店舗.企業CD = M_店舗.企業CD "
        xSql = xSql & "      AND WK_選択店舗.店舗CD = M_店舗.店舗CD "
        xSql = xSql & "  ) "
    End If

    'FC区分
    If apintFcKubun = P_CON_FC_KUBUN_DIRECT Or apintFcKubun = P_CON_FC_KUBUN_FC Then
        xSql = xSql & "  AND M_店舗.真FC区分 = ? "
        Call rParameterList.AddNumeric(apintFcKubun, 1, 0)		    'FC区分, numeric(1, 0)    0または1
    End If
	If apstrGyotaiCdCSV <> "" And apstrGyotaiCdCSV <> "0" And (InStr("," & apstrGyotaiCdCSV & ",", ",0,") = 0) Then
		xSql = xSql & " AND M_店舗.[業態CD] IN ("
		xArray = Split(apstrGyotaiCdCSV, ",")
		For xIdx = 0 To UBound(xArray)
			If xIdx > 0 Then
				xSql = xSql & ","
			End If
			xSql = xSql & "?"
			Call rParameterList.AddNumeric(xArray(xIdx), 4, 0)		    '業態CD…Numeric(4, 0)
		Next
		xSql = xSql & ")"
	End If
	If apstrChikuCdCSV <> "" And (InStr("," & apstrChikuCdCSV & ",", ",0,") = 0) Then
		xSql = xSql & " AND M_店舗.[地区CD] IN ("
		xArray = Split(apstrChikuCdCSV, ",")
		For xIdx = 0 To UBound(xArray)
			If xIdx > 0 Then
				xSql = xSql & ","
			End If
			xSql = xSql & "?"
			Call rParameterList.AddNumeric(xArray(xIdx), 4, 0)		    '地区CD…Numeric(4, 0)
		Next
		xSql = xSql & ")"
	End If

    afCreateSql_WherePhrase_Tenpo = xSql
End Function


Function afInsertWork_MeisaiSearch_Gyotai()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch_Gyotai
'*  機能概要    : 検索結果をワークテーブルに登録（業態ベース）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.8 新規作成 by　八太
'************************************************************************
 	Dim xSql
	Dim xParameterList
	Dim xDBResult
    Dim xlngRealMaxCountPlusOne
	
	afInsertWork_MeisaiSearch_Gyotai = False

    '処理件数の確認（検索時5,000件、DL時100,000件を超える場合は処理中断）
    If cLng(aplngSearchMode) = P_CON_SEARCH_MODE_SEARCH Then
        xlngRealMaxCountPlusOne = P_CON_MAX_VALUE_SEARCH
    Else
        xlngRealMaxCountPlusOne = P_CON_MAX_VALUE_DOWNLOAD
    End If
    '許容数＋１件を取得
    xlngRealMaxCountPlusOne = xlngRealMaxCountPlusOne + 1

	Set xParameterList = New ParameterList
	'SQL文
    xSql = ""    
    '--INSERT
    xSql = xSql & afCreateSql_InsertPhrase_Gyotai(xParameterList)
    '--SELECT
    xSql = xSql & afCreateSql_SelectPhrase_Gyotai(xParameterList, xlngRealMaxCountPlusOne)
	'--FROM
    xSql = xSql & afCreateSql_FromPhrase_Gyotai(xParameterList)
	'--WHERE
    xSql = xSql & afCreateSql_WherePhrase_Gyotai(xParameterList)

	'INSERT実行
    xParameterList.CommandTimeout = SQL_TIMEOUT
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_MeisaiSearch_Gyotai(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        '件数オーバーなら終了
        If  xDBResult.RecordCnt = xlngRealMaxCountPlusOne Then
            If cLng(aplngSearchMode) = P_CON_SEARCH_MODE_SEARCH Then
                aplngResultCode = P_CON_RESULT_CODE_MAXCOUNT_OVER_SEARCH
            Else
                aplngResultCode = P_CON_RESULT_CODE_MAXCOUNT_OVER_DOWNLOAD
            End If            
            Exit Function
        Else
            '処理続行（正常、０件）
        End If
        afInsertWork_MeisaiSearch_Gyotai = True
    Case Else
        'SQL_NG
        afInsertWork_MeisaiSearch_Gyotai = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select

	Set xParameterList = Nothing
	
End Function


Function afCreateSql_InsertPhrase_Gyotai(byRef rParameterList)
'************************************************************************
'*  関数名      : Function afCreateSql_InsertPhrase_Gyotai
'*  機能概要    : SQL作成・INSERT部（業態ベース）
'*  引数        : rParameterList：パラメタリスト（参照渡し）
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.8 新規作成 by　八太
'************************************************************************
    Dim xSql
    afCreateSql_InsertPhrase_Gyotai = ""
    xSql = xSql & " INSERT INTO WM_食材設定状況確認 ("
    xSql = xSql & "     SESSIONID"
    xSql = xSql & "   , 作成日時"
    xSql = xSql & "   , サーバー名"
    xSql = xSql & "   , 企業CD"
    xSql = xSql & "   , 店舗CD"
    xSql = xSql & "   , 企業食材CD"
    xSql = xSql & "   , 業者食材CD"
    xSql = xSql & "   , 業態CD"
    xSql = xSql & "   , 地区CD"
    xSql = xSql & "   , 食材ID"
    xSql = xSql & "   , 店舗名称"
    xSql = xSql & "   , 食材名称"
    xSql = xSql & "   , 業態名称"
    xSql = xSql & "   , 半製品区分"
    xSql = xSql & "   , 承認ステータス"
    xSql = xSql & "   , 単価"
    xSql = xSql & "   , 本部売価"
    xSql = xSql & "   , 店舗売価"
    xSql = xSql & "   , 単価単位"
    xSql = xSql & "   , 発注単位"
    xSql = xSql & "   , 発注入数"
    xSql = xSql & "   , 発注単価"
    xSql = xSql & "   , 仕入先CD"
    xSql = xSql & "   , 仕入先名称"
    xSql = xSql & "   , 配送部門CD"
    xSql = xSql & "   , 配送部門名称"
    xSql = xSql & "   , 営業所CD"
    xSql = xSql & "   , 営業所名称"
    xSql = xSql & "   , 店舗仕入先選択存在ﾌﾗｸﾞ"
    xSql = xSql & "   , 業態不使用ﾌﾗｸﾞ"
    xSql = xSql & "   , 店舗不使用ﾌﾗｸﾞ"
    xSql = xSql & "   , 仕入先取引終了日"
    xSql = xSql & "   , 取扱開始日"
    xSql = xSql & "   , 取扱終了日_食材ﾏｽﾀ"
    xSql = xSql & "   , 取扱終了日_発注仕入"
    xSql = xSql & "   , 取扱終了日_在庫"
    xSql = xSql & "   , 店舗終了日ﾌﾗｸﾞ_発注"
    xSql = xSql & "   , 店舗終了日ﾌﾗｸﾞ_在庫"
    xSql = xSql & "   , OB登録"
    xSql = xSql & "   , 発注分類CD"
    xSql = xSql & "   , 発注分類名称"
    xSql = xSql & "   , 企業食材マスタ関連付けﾌﾗｸﾞ"
    xSql = xSql & "   , 大分類CD"
    xSql = xSql & "   , 中分類CD"
    xSql = xSql & "   , 更新日"
    xSql = xSql & "   , 優先順位"
    xSql = xSql & "   , 行番号"
    xSql = xSql & " )"

    afCreateSql_InsertPhrase_Gyotai = xSql

End Function


Function afCreateSql_SelectPhrase_Gyotai(byRef rParameterList, byVal vlngRealMaxCountPlusOne)
'************************************************************************
'*  関数名      : Function afCreateSql_SelectPhrase_Gyotai
'*  機能概要    : SQL作成・SELECT部（業態ベース）
'*  引数        : rParameterList：パラメタリスト（参照渡し）
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.8 新規作成 by　八太
'************************************************************************
    Dim xSql
    Dim xSqlTop
    afCreateSql_SelectPhrase_Gyotai = ""

    xSqlTop = "TOP " & cStr(vlngRealMaxCountPlusOne) & " "

    xSql = xSql & " SELECT " & xSqlTop
	xSql = xSql & " ? AS [SESSIONID]"
	xSql = xSql & ",? AS [作成日時]"
	xSql = xSql & ",? AS [サーバー名]"
	Call rParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call rParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	Call rParameterList.AddVarchar(apstrServerName, 20)				'サーバー名, varchar(20)
    xSql = xSql & ", M_業態.企業CD "
    xSql = xSql & ", 0 AS 店舗CD "
    xSql = xSql & ", ISNULL(TMP_食材半製品.企業食材CD, '') AS 企業食材CD "
    xSql = xSql & ", TMP_食材半製品.業者食材CD "
    xSql = xSql & ", M_業態.業態CD " 
    xSql = xSql & ", 0 AS 地区CD "
    xSql = xSql & ", TMP_食材半製品.食材ID "
    xSql = xSql & ", '' AS 店舗名称 "
    If apstrWkComType = CON_HONBU Then
        xSql = xSql & ", ISNULL(M_企業食材.企業食材名称, TMP_食材半製品.企業食材名称) AS 企業食材名称 "
    Else
        xSql = xSql & ", ISNULL(TMP_食材半製品.業者食材名称, ISNULL(M_企業食材.企業食材名称, TMP_食材半製品.企業食材名称)) AS 企業食材名称 "
    End If
    xSql = xSql & ", M_業態.業態名称 "
    xSql = xSql & ", TMP_食材半製品.半製品区分 "
    xSql = xSql & ", CASE WHEN TMP_食材半製品.承認ステータス IS NULL THEN ( "
    xSql = xSql & "      CASE WHEN TMP_食材半製品.企業反映日付 IS NULL THEN 0     "
    xSql = xSql & "           WHEN TMP_食材半製品.企業反映日付 < ISNULL(TMP_食材半製品.修正日付,TMP_食材半製品.登録日付) THEN 1  "
    xSql = xSql & "           ELSE 2 END "
    xSql = xSql & "       ) "
    xSql = xSql & "       ELSE TMP_食材半製品.承認ステータス "
    xSql = xSql & "  END AS 承認ステータス "
    xSql = xSql & ", ISNULL(TMP_食材半製品.単価,0) 単価 "
    xSql = xSql & ", ISNULL(TMP_食材半製品.本部売価,0) 本部売価 "
    xSql = xSql & ", ISNULL(TMP_食材半製品.店舗売価,0) 店舗売価 "
    xSql = xSql & ", WK_単価単位.単位名称 AS 単価単位 "
    xSql = xSql & ", WK_単価単位.単位名称 AS 発注単位 "
    xSql = xSql & ", TMP_食材半製品.発注入数 "
    xSql = xSql & ", TMP_食材半製品.本部売価 * TMP_食材半製品.発注入数 AS 発注単価 "
    xSql = xSql & ", TMP_食材半製品.業者CD AS 仕入先CD "
    xSql = xSql & ", ISNULL(M_仕入先.仕入先名称, '') AS 仕入先名称 "
    xSql = xSql & ", ISNULL(M_企業食材.配送部門CD, 0) AS 配送部門CD "
    xSql = xSql & ", '' AS 配送部門名称 "
    xSql = xSql & ", 0 AS 営業所CD "
    xSql = xSql & ", '' AS 営業所名称 "
    xSql = xSql & ", 0 AS 店舗仕入先選択存在ﾌﾗｸﾞ "
    xSql = xSql & ", CASE WHEN WK_業態不使用食材.企業CD IS NULL THEN 0 ELSE 1 END AS 業態不使用ﾌﾗｸﾞ "
    xSql = xSql & ", CASE WHEN WK_店舗不使用食材_業態単位.企業CD IS NULL THEN 0 ELSE 1 END AS 店舗不使用ﾌﾗｸﾞ "
    xSql = xSql & ", '9999/99/99' AS 仕入先取引終了日 "
    xSql = xSql & ", CASE WHEN TMP_食材半製品.半製品区分 = 0 "
    xSql = xSql & "       THEN TMP_食材半製品.取扱開始日 "
    xSql = xSql & "       ELSE M_企業食材.半製品取扱開始日 "
    xSql = xSql & "  END AS 取扱開始日 "
    xSql = xSql & ", CASE WHEN TMP_食材半製品.半製品区分 = 0 "
    xSql = xSql & "       THEN TMP_食材半製品.取扱終了日 "
    xSql = xSql & "       ELSE M_企業食材.半製品取扱終了日 "
    xSql = xSql & "  END AS 取扱終了日_食材ﾏｽﾀ "
    xSql = xSql & ", ISNULL(M_業態別食材終了日設定.取扱終了日_発注仕入, '9999/99/99') AS 取扱終了日_発注仕入 "
    xSql = xSql & ", ISNULL(M_業態別食材終了日設定.取扱終了日_在庫, '9999/99/99') AS 取扱終了日_在庫 "
    xSql = xSql & ", CASE WHEN WK_店舗別発注終了日_業態単位.企業CD IS NULL THEN 0 ELSE 1 END AS 店舗終了日ﾌﾗｸﾞ_発注 "
    xSql = xSql & ", CASE WHEN WK_店舗別在庫終了日_業態単位.企業CD IS NULL THEN 0 ELSE 1 END AS 店舗終了日ﾌﾗｸﾞ_在庫 "
    xSql = xSql & ", 0 AS OB登録 "
    If aplngOutputCondition = P_CON_OUTPUT_CONDITION_OB_AND_SHOKUZAI Or _
       apintSortOrder = P_CON_SORT_OB_PRIORITY Then
        xSql = xSql & ", CASE WHEN WK_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IS NOT NULL "
        xSql = xSql & "    THEN CONVERT(numeric, CONVERT(varchar, WK_ｵｰﾀﾞﾌﾞｯｸ.Key区分) + RIGHT('0000' + CONVERT(varchar, WK_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD), 4)) "
        xSql = xSql & "    ELSE '99999' "
        xSql = xSql & "  END AS 発注分類CD "
        xSql = xSql & ", CASE WHEN WK_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IS NOT NULL "
        xSql = xSql & "    THEN '（業態）' + WK_ｵｰﾀﾞﾌﾞｯｸ.発注分類名称 "
        xSql = xSql & "    ELSE 'オーダーブック登録なし' "
        xSql = xSql & "  END AS 発注分類CD "
    Else
        xSql = xSql & ", 0 AS 発注分類CD "
        xSql = xSql & ", '' AS 発注分類名称 "
    End If
    xSql = xSql & ", CASE WHEN M_企業食材.企業食材CD IS NULL THEN 0 ELSE 1 END AS 企業食材マスタ関連付けﾌﾗｸﾞ "
    xSql = xSql & ", TMP_食材半製品.大分類CD "
    xSql = xSql & ", TMP_食材半製品.中分類CD "
	xSql = xSql & ", SUBSTRING(ISNULL( "
	xSql = xSql & "  CASE WHEN ISNULL(TMP_食材半製品.[登録日付]    , '') >= ISNULL(TMP_食材半製品.[修正日付], '') AND ISNULL(TMP_食材半製品.[登録日付]    , '') >= ISNULL(TMP_食材半製品.[企業反映日付], '') THEN TMP_食材半製品.[登録日付] "
    xSql = xSql & "       WHEN ISNULL(TMP_食材半製品.[修正日付]    , '') >= ISNULL(TMP_食材半製品.[登録日付], '') AND ISNULL(TMP_食材半製品.[修正日付]    , '') >= ISNULL(TMP_食材半製品.[企業反映日付], '') THEN TMP_食材半製品.[修正日付] "
    xSql = xSql & "       WHEN ISNULL(TMP_食材半製品.[企業反映日付], '') >= ISNULL(TMP_食材半製品.[登録日付], '') AND ISNULL(TMP_食材半製品.[企業反映日付], '') >= ISNULL(TMP_食材半製品.[修正日付]    , '') THEN TMP_食材半製品.[企業反映日付] "
    xSql = xSql & "  END, ''), 1, 10) AS 更新日 "
    If aplngOutputCondition = P_CON_OUTPUT_CONDITION_OB_AND_SHOKUZAI Or _
       apintSortOrder = P_CON_SORT_OB_PRIORITY Then
        xSql = xSql & ", ISNULL(WK_ｵｰﾀﾞﾌﾞｯｸ.優先順位, 0) AS 優先順位 "
    Else
        xSql = xSql & ", 0 AS 優先順位 "
    End If
    xSql = xSql & ", 0 AS 行番号 "

    afCreateSql_SelectPhrase_Gyotai = xSql
End Function


Function afCreateSql_FromPhrase_Gyotai(byRef rParameterList)
'************************************************************************
'*  関数名      : Function afCreateSql_FromPhrase_Gyotai
'*  機能概要    : SQL作成・FROM部（業態ベース）
'*  引数        : rParameterList：パラメタリスト（参照渡し）
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.8 新規作成 by　八太
'************************************************************************
    Dim xSql
    afCreateSql_FromPhrase_Gyotai = ""

    xSql = ""
	xSql = xSql & "FROM M_業態 WITH(NOLOCK) "

    '＞FROM句共通JOIN部
    '注意：共通といってもJOIN単位に共通なだけで、中身は店舗と業態で異なる個所あり
    xSql = xSql & afCreateSql_FromPhraseCommon(rParameterList, 0)

    '使用選択・店舗別終了設定関連のマスタ（業態固有）
    xSql = xSql & "  LEFT JOIN (  "
    xSql = xSql & "    SELECT DISTINCT "
    xSql = xSql & "      M_使用食材選択.企業CD "
    xSql = xSql & "      , M_店舗.業態CD "
    xSql = xSql & "      , M_使用食材選択.企業食材CD  "
    xSql = xSql & "    FROM M_使用食材選択 WITH (NOLOCK)  "
    xSql = xSql & "      LEFT JOIN M_店舗 WITH (NOLOCK) "
    xSql = xSql & "        ON M_店舗.企業CD = M_使用食材選択.企業CD  "
    xSql = xSql & "        AND M_店舗.店舗CD = M_使用食材選択.KeyCD  "
    xSql = xSql & "    WHERE "
    xSql = xSql & "      M_使用食材選択.区分 = 1 "
    xSql = xSql & "  ) AS WK_店舗不使用食材_業態単位  "
    xSql = xSql & "    ON WK_店舗不使用食材_業態単位.企業CD = M_業態.企業CD  "
    xSql = xSql & "    AND WK_店舗不使用食材_業態単位.業態CD = M_業態.業態CD  "
    xSql = xSql & "    AND WK_店舗不使用食材_業態単位.企業食材CD = TMP_食材半製品.企業食材CD  "
    xSql = xSql & "  LEFT JOIN (  "
    xSql = xSql & "    SELECT DISTINCT "
    xSql = xSql & "      M_店舗別食材終了日設定.企業CD "
    xSql = xSql & "      , M_店舗.業態CD "
    xSql = xSql & "      , M_店舗別食材終了日設定.企業食材CD  "
    xSql = xSql & "    FROM M_店舗別食材終了日設定 WITH (NOLOCK)  "
    xSql = xSql & "      LEFT JOIN M_店舗 WITH (NOLOCK) "
    xSql = xSql & "        ON M_店舗.企業CD = M_店舗別食材終了日設定.企業CD  "
    xSql = xSql & "        AND M_店舗.店舗CD = M_店舗別食材終了日設定.店舗CD  "
    xSql = xSql & "    WHERE "
    xSql = xSql & "      M_店舗別食材終了日設定.取扱終了日_発注仕入 <> '9999/99/99' "
    xSql = xSql & "  ) AS WK_店舗別発注終了日_業態単位  "
    xSql = xSql & "    ON WK_店舗別発注終了日_業態単位.企業CD = M_業態.企業CD  "
    xSql = xSql & "    AND WK_店舗別発注終了日_業態単位.業態CD = M_業態.業態CD  "
    xSql = xSql & "    AND WK_店舗別発注終了日_業態単位.企業食材CD = TMP_食材半製品.企業食材CD  "
    xSql = xSql & "  LEFT JOIN (  "
    xSql = xSql & "    SELECT DISTINCT "
    xSql = xSql & "      M_店舗別食材終了日設定.企業CD "
    xSql = xSql & "      , M_店舗.業態CD "
    xSql = xSql & "      , M_店舗別食材終了日設定.企業食材CD  "
    xSql = xSql & "    FROM M_店舗別食材終了日設定 WITH (NOLOCK)  "
    xSql = xSql & "      LEFT JOIN M_店舗 WITH (NOLOCK) "
    xSql = xSql & "        ON M_店舗.企業CD = M_店舗別食材終了日設定.企業CD  "
    xSql = xSql & "        AND M_店舗.店舗CD = M_店舗別食材終了日設定.店舗CD  "
    xSql = xSql & "    WHERE "
    xSql = xSql & "      M_店舗別食材終了日設定.取扱終了日_在庫 <> '9999/99/99' "
    xSql = xSql & "  ) AS WK_店舗別在庫終了日_業態単位  "
    xSql = xSql & "    ON WK_店舗別在庫終了日_業態単位.企業CD = M_業態.企業CD  "
    xSql = xSql & "    AND WK_店舗別在庫終了日_業態単位.業態CD = M_業態.業態CD  "
    xSql = xSql & "    AND WK_店舗別在庫終了日_業態単位.企業食材CD = TMP_食材半製品.企業食材CD "

    afCreateSql_FromPhrase_Gyotai = xSql
End Function


Function afCreateSql_WherePhrase_Gyotai(byRef rParameterList)
'************************************************************************
'*  関数名      : Function afCreateSql_WherePhrase_Gyotai
'*  機能概要    : SQL作成・WHERE部（業態ベース）
'*  引数        : rParameterList：パラメタリスト（参照渡し）
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.8 新規作成 by　八太
'************************************************************************
    Dim xSql
    afCreateSql_WherePhrase_Gyotai = ""

    xSql = ""
    xSql = xSql & "WHERE "

    'WHERE句共通
    xSql = xSql & afCreateSql_WherePhraseCommon(rParameterList, 0)

    If aplngKensakuKijunKubun = P_CON_DISPLAY_GYOTAI_BASE Then
        If aplngGyotaiCd <> 0 Then
            xSql = xSql & "  AND M_業態.業態CD = ? "
            Call rParameterList.AddNumeric(aplngGyotaiCd, 4, 0)			    '業態CD, numeric(4, 0)
        End If
    End If

    afCreateSql_WherePhrase_Gyotai = xSql
End Function


Function afCreateSql_FromPhraseCommon(byRef rParameterList, byVal vType)
'************************************************************************
'*  関数名      : afCreateSql_FromPhraseCommon
'*  機能概要    : FROM句の共通JOIN部分作成
'*  引数        : rParameterList：パラメタリスト（アドレス渡し）
'*              : vType         ：処理タイプ（0：業態、1：店舗）
'*  戻り値      : 作成SQL
'*  備考        :
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xstrBaseTableName

    afCreateSql_FromPhraseCommon = ""

    If vType = 0 Then
        xstrBaseTableName = "M_業態"
    Else 
        xstrBaseTableName = "M_店舗"
    End If

    xSql = ""
    '食材＋半製品
    xSql = xSql & "  LEFT JOIN (  "
    xSql = xSql & afCreateSql_ShokuzaiUnionAllHanseihin(rParameterList, vType)
    xSql = xSql & "  ) TMP_食材半製品  "
    xSql = xSql & "    ON TMP_食材半製品.企業CD = " & xstrBaseTableName & ".企業CD  "

    '食材関連のマスタ
    If apintHacchuShiire = P_CON_TENPO_CONDITION_HACCHU_ZAIKO_CANUSE And _
       aplngKensakuKijunKubun = P_CON_DISPLAY_TENPO_BASE Then            
        xSql = xSql & "  INNER JOIN M_企業食材 WITH (NOLOCK)  "
    Else
        xSql = xSql & "  LEFT JOIN M_企業食材 WITH (NOLOCK)  "
    End If
    xSql = xSql & "    ON M_企業食材.企業CD = TMP_食材半製品.企業CD  "
    xSql = xSql & "    AND M_企業食材.企業食材CD = TMP_食材半製品.企業食材CD  "
    xSql = xSql & "  LEFT JOIN M_単位 AS WK_単価単位 WITH (NOLOCK)  "
    xSql = xSql & "    ON WK_単価単位.単位CD = TMP_食材半製品.単価単位  "


    '仕入先、配送部門のマスタ（共通）
    xSql = xSql & "  LEFT JOIN M_仕入先 WITH (NOLOCK)  "
    xSql = xSql & "    ON M_仕入先.仕入先CD = TMP_食材半製品.業者CD  "

    '使用選択・店舗別終了設定関連のマスタ　TODO：M_店舗使用箇所を業態と切り替える処理必要
    xSql = xSql & "  LEFT JOIN M_使用食材選択 AS WK_業態不使用食材 WITH (NOLOCK)  "
    xSql = xSql & "    ON WK_業態不使用食材.企業CD = " & xstrBaseTableName & ".企業CD  "
    xSql = xSql & "    AND WK_業態不使用食材.KeyCD = " & xstrBaseTableName & ".業態CD  "
    xSql = xSql & "    AND WK_業態不使用食材.企業食材CD = TMP_食材半製品.企業食材CD  "
    xSql = xSql & "    AND WK_業態不使用食材.区分 = 0  "
    xSql = xSql & "  LEFT JOIN M_業態別食材終了日設定 WITH (NOLOCK)  "
    xSql = xSql & "    ON M_業態別食材終了日設定.企業CD = " & xstrBaseTableName & ".企業CD  "
    xSql = xSql & "    AND M_業態別食材終了日設定.業態CD = " & xstrBaseTableName & ".業態CD  "
    xSql = xSql & "    AND M_業態別食材終了日設定.企業食材CD = TMP_食材半製品.企業食材CD "

    'ｵｰﾀﾞﾌﾞｯｸ関連のマスタ
    If aplngOutputCondition = P_CON_OUTPUT_CONDITION_OB_AND_SHOKUZAI Or _
       apintSortOrder = P_CON_SORT_OB_PRIORITY Then
        xSql = xSql & "  LEFT JOIN (  "
        'ここは店舗のみ
        If vType = 1 Then
            xSql = xSql & "    SELECT "
            xSql = xSql & "      M_ｵｰﾀﾞﾌﾞｯｸ.企業CD "
            xSql = xSql & "      , M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD AS KeyCD "
            xSql = xSql & "      , M_ｵｰﾀﾞﾌﾞｯｸ.食材CD "
            xSql = xSql & "      , M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD "
            xSql = xSql & "      , M_ｵｰﾀﾞﾌﾞｯｸ.優先順位 "
            xSql = xSql & "      , M_発注分類.発注分類名称 "
            xSql = xSql & "      , 0 AS Key区分  "
            xSql = xSql & "    FROM M_ｵｰﾀﾞﾌﾞｯｸ WITH (NOLOCK)  "
            xSql = xSql & "      LEFT JOIN M_発注分類 WITH (NOLOCK)  "
            xSql = xSql & "        ON M_発注分類.企業CD = M_ｵｰﾀﾞﾌﾞｯｸ.企業CD  "
            xSql = xSql & "        AND M_発注分類.店舗CD = M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD  "
            xSql = xSql & "        AND M_発注分類.発注分類CD = M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD  "
            xSql = xSql & "    WHERE "
            xSql = xSql & "      M_ｵｰﾀﾞﾌﾞｯｸ.企業CD = ?  "
            Call rParameterList.AddNumeric(aplngWorkKigyoCd, 8, 0)			        '企業CD, numeric(8, 0)
            xSql = xSql & "    UNION ALL "
        End If
        xSql = xSql & "    SELECT "
        xSql = xSql & "      M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD "
        xSql = xSql & "      , M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD AS KeyCD "
        xSql = xSql & "      , M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD "
        xSql = xSql & "      , M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD "
        xSql = xSql & "      , M_業態ｵｰﾀﾞﾌﾞｯｸ.優先順位 "
        xSql = xSql & "      , M_業態発注分類.発注分類名称 "
        xSql = xSql & "      , 1 AS Key区分  "
        xSql = xSql & "    FROM M_業態ｵｰﾀﾞﾌﾞｯｸ WITH (NOLOCK)  "
        xSql = xSql & "      LEFT JOIN M_業態発注分類 WITH (NOLOCK)  "
        xSql = xSql & "        ON M_業態発注分類.企業CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD  "
        xSql = xSql & "        AND M_業態発注分類.業態CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD  "
        xSql = xSql & "        AND M_業態発注分類.発注分類CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD "
        xSql = xSql & "    WHERE "
        xSql = xSql & "      M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD = ?  "
        Call rParameterList.AddNumeric(aplngWorkKigyoCd, 8, 0)			        '企業CD, numeric(8, 0)
        xSql = xSql & "  ) AS WK_ｵｰﾀﾞﾌﾞｯｸ  "
        xSql = xSql & "    ON WK_ｵｰﾀﾞﾌﾞｯｸ.企業CD = " & xstrBaseTableName & ".企業CD "
        If vType = 1 Then
            xSql = xSql & "    AND WK_ｵｰﾀﾞﾌﾞｯｸ.KeyCD = CASE  "
            xSql = xSql & "      WHEN WK_ｵｰﾀﾞﾌﾞｯｸ.Key区分 = 0  "
            xSql = xSql & "      THEN M_店舗.店舗CD  "
            xSql = xSql & "      ELSE M_店舗.業態CD  "
            xSql = xSql & "      END "
        Else
            xSql = xSql & "    AND WK_ｵｰﾀﾞﾌﾞｯｸ.KeyCD =M_業態.業態CD "
        End If
        xSql = xSql & "    AND WK_ｵｰﾀﾞﾌﾞｯｸ.食材CD = TMP_食材半製品.企業食材CD "
    End If

    afCreateSql_FromPhraseCommon = xSql
End Function


Function afCreateSql_ShokuzaiUnionAllHanseihin(byRef rParameterList, byVal vType)
'************************************************************************
'*  関数名      : afCreateSql_ShokuzaiUnionAllHanseihin
'*  機能概要    : 食材と半製品のUNIONSQL作成
'*  引数        : rParameterList：パラメタリスト（アドレス渡し）
'*              : vType         ：処理タイプ（0：業態、1：店舗）
'*  戻り値      : 作成SQL
'*  備考        :
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'*              : Rev 18.10.16 No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
    Dim xSql

    afCreateSql_ShokuzaiUnionAllHanseihin = ""

    xSql = ""
    xSql = xSql & "    SELECT "
    xSql = xSql & "      M_業者企業食材.食材ID "
    xSql = xSql & "      , M_業者企業食材.企業CD "
    xSql = xSql & "      , M_業者企業食材.企業食材CD "
    xSql = xSql & "      , M_業者企業食材.業者CD "
    xSql = xSql & "      , M_業者企業食材.業者食材CD "
    xSql = xSql & "      , 0 AS 半製品区分 "
    xSql = xSql & "      , ISNULL(M_業者企業食材.企業食材名称, '') AS 企業食材名称 "
    xSql = xSql & "      , ISNULL(M_業者企業食材.企業食材ｶﾅ名称, '') AS 企業食材ｶﾅ名称 "
    xSql = xSql & "      , ISNULL(M_業者企業食材.業者食材名称, '') AS 業者食材名称 "
    xSql = xSql & "      , ISNULL(M_業者企業食材.業者食材ｶﾅ名称, '') AS 業者食材ｶﾅ名称 "
    xSql = xSql & "      , WK_承認履歴.ステータス AS 承認ステータス "
    xSql = xSql & "      , M_業者企業食材.本部新売価 "
    xSql = xSql & "      , M_業者企業食材.単価単位 "
    xSql = xSql & "      , M_業者企業食材.取扱開始日 "
    xSql = xSql & "      , CASE WHEN M_業者企業食材.取扱終了日 = '' THEN '9999/99/99' ELSE M_業者企業食材.取扱終了日 END AS 取扱終了日 "
    xSql = xSql & "      , M_業者企業食材.企業反映日付 "
    xSql = xSql & "      , M_業者企業食材.修正日付 "
    xSql = xSql & "      , M_業者企業食材.登録日付 "
    xSql = xSql & "      , CASE WHEN M_業者企業食材.新単価開始日 > ? THEN M_業者企業食材.本部旧売価 "
    xSql = xSql & "                                                  ELSE M_業者企業食材.本部新売価 "
    xSql = xSql & "             END AS 単価 "
    Call rParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
    xSql = xSql & "      , CASE WHEN M_業者企業食材.新単価開始日 > ? THEN M_業者企業食材.本部旧売価 "
    xSql = xSql & "                                                  ELSE M_業者企業食材.本部新売価 "
    xSql = xSql & "             END AS 本部売価 "
    Call rParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
    xSql = xSql & "      , CASE WHEN M_業者企業食材.新単価開始日  > ? AND M_業者企業食材.店舗旧単価適用区分 = 0 THEN M_業者企業食材.本部旧売価 * (100 + M_業者企業食材.店舗旧売価) / 100 "
    xSql = xSql & "             WHEN M_業者企業食材.新単価開始日  > ? AND M_業者企業食材.店舗旧単価適用区分 = 1 THEN M_業者企業食材.本部旧売価 + M_業者企業食材.店舗旧売価 "
    xSql = xSql & "             WHEN M_業者企業食材.新単価開始日  > ? AND M_業者企業食材.店舗旧単価適用区分 = 2 THEN M_業者企業食材.店舗旧売価 "
    xSql = xSql & "             WHEN M_業者企業食材.新単価開始日 <= ? AND M_業者企業食材.店舗新単価適用区分 = 0 THEN M_業者企業食材.本部新売価 * (100 + M_業者企業食材.店舗新売価) / 100 "
    xSql = xSql & "             WHEN M_業者企業食材.新単価開始日 <= ? AND M_業者企業食材.店舗新単価適用区分 = 1 THEN M_業者企業食材.本部新売価 + M_業者企業食材.店舗新売価 "
    xSql = xSql & "             WHEN M_業者企業食材.新単価開始日 <= ? AND M_業者企業食材.店舗新単価適用区分 = 2 THEN M_業者企業食材.店舗新売価 "
    xSql = xSql & "             END AS 店舗売価 "
    Call rParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
    Call rParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
    Call rParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
    Call rParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
    Call rParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
    Call rParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
    xSql = xSql & "      , M_業者企業食材.発注入数 "
    xSql = xSql & "      , M_業者企業食材.大分類CD "
    xSql = xSql & "      , M_業者企業食材.中分類CD "
    xSql = xSql & "      , M_業者企業食材.削除予定日付 "
    xSql = xSql & "    FROM M_業者企業食材 WITH (NOLOCK)  "
    xSql = xSql & "      LEFT JOIN (  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "          食材ID "
    xSql = xSql & "          , ステータス "
    xSql = xSql & "          , 更新日時 "
    xSql = xSql & "        FROM M_業者企業食材_承認履歴 WITH (NOLOCK)  "
    xSql = xSql & "        WHERE "
    xSql = xSql & "          NOT EXISTS (  "
    xSql = xSql & "            SELECT "
    xSql = xSql & "              *  "
    xSql = xSql & "            FROM M_業者企業食材_承認履歴 AS TMP WITH (NOLOCK) "
    xSql = xSql & "            WHERE "
    xSql = xSql & "              TMP.食材ID = M_業者企業食材_承認履歴.食材ID  "
    xSql = xSql & "              AND TMP.更新日時 > M_業者企業食材_承認履歴.更新日時 "
    xSql = xSql & "          ) "
    xSql = xSql & "          AND M_業者企業食材_承認履歴.企業CD = ? "
    Call rParameterList.AddNumeric(aplngWorkKigyoCd, 8, 0)			        '企業CD, numeric(8, 0)
    If aplngKensakuKijunKubun = P_CON_DISPLAY_SHOKUZAI_BASE Then            
        If apstrKigyoShokuzaiCd <> "" Then
            xSql = xSql & "          AND M_業者企業食材_承認履歴.企業食材CD = ? "
            Call rParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)    	        '企業食材CD…Varchar(13)
        End If
        If apstrGyoshaShokuzaiCd <> "" Then
            xSql = xSql & "          AND M_業者企業食材_承認履歴.業者食材CD = ?  "
            Call rParameterList.AddVarchar(apstrGyoshaShokuzaiCd, 13)    	    '業者食材CD…Varchar(13)
        End If
        If aplngShiiresakiCd <> 0 Then
            xSql = xSql & "          AND M_業者企業食材_承認履歴.業者CD = ?  "
            Call rParameterList.AddNumeric(aplngShiiresakiCd, 8, 0)    	        '業者CD…numeric(8, 0)
        End If
    End If
    xSql = xSql & "        GROUP BY "
    xSql = xSql & "          食材ID "
    xSql = xSql & "          , ステータス "
    xSql = xSql & "          , 更新日時 "
    xSql = xSql & "        HAVING "
    xSql = xSql & "          更新日時 = MAX(更新日時) "

    xSql = xSql & "      ) AS WK_承認履歴  "
    xSql = xSql & "        ON WK_承認履歴.食材ID = M_業者企業食材.食材ID  "
    xSql = xSql & "    WHERE "
    xSql = xSql & "      M_業者企業食材.企業CD = ? "
    Call rParameterList.AddNumeric(aplngWorkKigyoCd, 8, 0)			        '企業CD, numeric(8, 0)
    '企業ログイン、仕入先ログインに関わらず、食材ベースタブの食材指定は「企業食材CD」（レイヤで選択する食材CDのため）
    If aplngKensakuKijunKubun = P_CON_DISPLAY_SHOKUZAI_BASE Then            
        If apstrKigyoShokuzaiCd <> "" Then
            xSql = xSql & "      AND M_業者企業食材.企業食材CD = ?  "
        	Call rParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)    	    '企業食材CD…Varchar(13)
        End If
        If apstrGyoshaShokuzaiCd <> "" Then
            xSql = xSql & "      AND M_業者企業食材.業者食材CD = ?  "
            Call rParameterList.AddVarchar(apstrGyoshaShokuzaiCd, 13)    	    '業者食材CD…Varchar(13)
        End If
        If aplngShiiresakiCd <> 0 Then
            xSql = xSql & "      AND M_業者企業食材.業者CD = ?  "
            Call rParameterList.AddNumeric(aplngShiiresakiCd, 8, 0)    	        '業者CD…numeric(8, 0)
        End If
    End If
    If apstrWkComType = CON_SIIRE Then
        xSql = xSql & "      AND M_業者企業食材.業者CD = ? "
        Call rParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			    '企業CD, numeric(8, 0)
    End If

    If apstrWkComType = CON_HONBU Then
        '半製品は「本部ログイン」のみ
        xSql = xSql & "    UNION ALL  "

        xSql = xSql & "    SELECT "
        xSql = xSql & "      0 AS 食材ID "
        xSql = xSql & "      , M_企業食材.企業CD "
        xSql = xSql & "      , M_企業食材.企業食材CD "
        xSql = xSql & "      , 0 AS 業者CD "
        xSql = xSql & "      , '' AS 業者食材CD "
        xSql = xSql & "      , 半製品区分 "
        xSql = xSql & "      , ISNULL(M_企業食材.企業食材名称, '') AS 企業食材名称 "
        xSql = xSql & "      , ISNULL(M_企業食材.企業食材ｶﾅ名称, '') AS 企業食材ｶﾅ名称 "
        xSql = xSql & "      , '' AS 業者食材名称 "
        xSql = xSql & "      , '' AS 業者食材ｶﾅ名称 "
        xSql = xSql & "      , 99 AS 承認ステータス "
        xSql = xSql & "      , M_企業食材.新半製品原価 AS 本部新売価 "
        xSql = xSql & "      , M_企業食材.本部在庫単位 AS 単価単位 "
        xSql = xSql & "      , M_企業食材.半製品取扱開始日 AS 取扱開始日 "
        xSql = xSql & "      , CASE WHEN M_企業食材.半製品取扱終了日 = '' THEN '9999/99/99' ELSE M_企業食材.半製品取扱終了日 END AS 取扱終了日 "
        xSql = xSql & "      , '' AS 企業反映日付 "
        xSql = xSql & "      , '' AS 修正日付 "
        xSql = xSql & "      , '' AS 登録日付 "
        xSql = xSql & "      , CASE WHEN M_企業食材.半製品取扱開始日 > ? THEN  M_企業食材.半製品原価 "
        xSql = xSql & "                                                  ELSE  M_企業食材.新半製品原価 "
        xSql = xSql & "             END AS 単価 "
        Call rParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
        xSql = xSql & "      , 0 AS 本部売価 "
        xSql = xSql & "      , 0 AS 店舗売価 "
        xSql = xSql & "      , 0 AS 発注入数 "
        xSql = xSql & "      , M_企業食材.大分類CD "
        xSql = xSql & "      , M_企業食材.中分類CD "
        xSql = xSql & "      , M_企業食材.削除予定日付 "
        xSql = xSql & "    FROM M_企業食材 WITH (NOLOCK)  "
        xSql = xSql & "    WHERE "
        xSql = xSql & "      M_企業食材.半製品区分 = ? "
        Call rParameterList.AddNumeric(P_CON_HANSEIHIN_KUBUN_ON, 1, 0)			'半製品区分, numeric(1, 0)
        If apstrWkComType = CON_HONBU Then
            xSql = xSql & "      AND M_企業食材.企業CD = ? "
            Call rParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			    '企業CD, numeric(8, 0)
        End If
        If aplngKensakuKijunKubun = P_CON_DISPLAY_SHOKUZAI_BASE Then            
            xSql = xSql & "      AND M_企業食材.企業食材CD = ? "
    	    Call rParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)    	    '企業食材CD…Varchar(13)
         End If
    End If
            
    afCreateSql_ShokuzaiUnionAllHanseihin = xSql

End Function


Function afCreateSql_WherePhraseCommon(byRef rParameterList, byVal vType)
'************************************************************************
'*  関数名      : afCreateSql_WherePhraseCommon
'*  機能概要    : WHERE句の共通部分作成
'*  引数        : rParameterList：パラメタリスト（アドレス渡し）
'*              : vType         ：処理タイプ（0：業態、1：店舗）
'*  戻り値      : 作成SQL
'*  備考        :
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'*              : Rev 18.10.16 No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
    Dim xSql
    Dim xstrBaseTableName
    Dim xstrWorkNot
    Dim xstrWorkUseKubun
    Dim xArray
    Dim xIdx

    afCreateSql_WherePhraseCommon = ""

    If vType = 0 Then
        xstrBaseTableName = "M_業態"
    Else 
        xstrBaseTableName = "M_店舗"
    End If

    xSql = ""

    xSql = xSql & "  " & xstrBaseTableName  & ".企業CD = ? "
    Call rParameterList.AddNumeric(aplngWorkKigyoCd, 8, 0)			    '企業CD, numeric(8, 0)

    
    If apstrShiiresakiCdCSV <> "" And (InStr("," & apstrShiiresakiCdCSV & ",", ",0,") = 0) Then
	    xSql = xSql & " AND TMP_食材半製品.業者CD in ( "
        xArray = Split(apstrShiiresakiCdCSV, ",")
	    For xIdx = 0 To UBound(xArray)
		    If xIdx > 0 Then
			    xSql = xSql & ","
		    End If
		    xSql = xSql & "?"
		    Call rParameterList.AddNumeric(xArray(xIdx), 8, 0)		'仕入先CD…Numeric(8, 0)
	    Next
	    xSql = xSql & ")"
    End If
    
    '営業所CDの指定は食材指定時のみのため、絞込も食材指定時のみ
    If aplngKensakuKijunKubun = P_CON_DISPLAY_SHOKUZAI_BASE Then
        If aplngEigyoshoCd <> 0 Then
    	    xSql = xSql & "  AND M_仕入先営業所設定.営業所CD = ? "
		    Call rParameterList.AddNumeric(aplngEigyoshoCd, 8, 0)		'営業所CD…Numeric(8, 0)
        End If
    End If

    If aplngDaiBunruiCd <> 0 Then
	    xSql = xSql & "  AND M_企業食材.大分類CD = ( ? ) "
		Call rParameterList.AddNumeric(aplngDaiBunruiCd, 4, 0)		'大分類CD…Numeric(4, 0)
    End If
    If aplngChuBunruiCd <> 0 Then
	    xSql = xSql & "  AND M_企業食材.中分類CD = ( ? ) "
		Call rParameterList.AddNumeric(aplngChuBunruiCd, 4, 0)		'中分類CD…Numeric(4, 0)
    End If
    
    '食材CD、食材名称指定有り
    If apstrWkComType = CON_HONBU Then
        If apstrKigyoShokuzaiCdFrom <> "" Then
    	    xSql = xSql & "  AND TMP_食材半製品.企業食材CD >= ? "
            Call rParameterList.AddVarchar(apstrKigyoShokuzaiCdFrom, 13)		'企業食材CD…Varchar(13)
        End If
        If apstrKigyoShokuzaiCdTo <> "" Then
    	    xSql = xSql & "  AND TMP_食材半製品.企業食材CD <= ? "
            Call rParameterList.AddVarchar(apstrKigyoShokuzaiCdTo, 13)		    '企業食材CD…Varchar(13)
        End If
    End If
    If apstrWkComType = CON_SIIRE Then
        If apstrKigyoShokuzaiCdFrom <> "" Then
    	    xSql = xSql & "  AND TMP_食材半製品.業者食材CD >= ? "
            Call rParameterList.AddVarchar(apstrKigyoShokuzaiCdFrom, 13)		'業者食材CD…Varchar(13)
        End If
        If apstrKigyoShokuzaiCdTo <> "" Then
    	    xSql = xSql & "  AND TMP_食材半製品.業者食材CD <= ? "
            Call rParameterList.AddVarchar(apstrKigyoShokuzaiCdTo, 13)		    '業者食材CD…Varchar(13)
        End If
    End If
        
    If apstrShokuzaiName <> "" Then
        xSql = xSql & "  AND (ISNULL(M_企業食材.企業食材名称,TMP_食材半製品.企業食材名称) like ? "
        Call rParameterList.AddVarchar("%" & apstrShokuzaiName & "%", 52)		    '食材名…Varchar(50+2)
        xSql = xSql & "    OR ISNULL(M_企業食材.企業食材ｶﾅ名称,TMP_食材半製品.企業食材ｶﾅ名称) like ? "
        Call rParameterList.AddVarchar("%" & apstrShokuzaiName & "%", 52)		    '食材名…Varchar(50+2)
        If apstrWkComType = CON_SIIRE Then
            xSql = xSql & "    OR TMP_食材半製品.業者食材名称 like ? "
            Call rParameterList.AddVarchar("%" & apstrShokuzaiName & "%", 52)		    '食材名…Varchar(50+2)
            xSql = xSql & "    OR TMP_食材半製品.業者食材ｶﾅ名称 like ? "
            Call rParameterList.AddVarchar("%" & apstrShokuzaiName & "%", 52)		    '食材名…Varchar(50+2)
        End If
        xSql = xSql & "  )"
    End If

    '発注・仕入チェック
    If apintHacchuShiire <> P_CON_TENPO_CONDITION_HACCHU_ZAIKO_ALL Then
        If apintHacchuShiire = P_CON_TENPO_CONDITION_HACCHU_ZAIKO_CANUSE Then
            xstrWorkNot = ""
        Else
            xstrWorkNot = " NOT "
        End If
        
	    xSql = xSql & "  AND " & xstrWorkNot & " ( "
	    '--WKをJOINした場合のみの条件
	    xSql = xSql & "        WK_業態不使用食材.企業CD IS NULL AND "
        If aplngKensakuKijunKubun <> P_CON_DISPLAY_GYOTAI_BASE Then
        	xSql = xSql & "        WK_店舗不使用食材.企業CD IS NULL AND "
        End If
	    xSql = xSql & "        CASE WHEN M_企業食材.半製品区分 = 0 THEN TMP_食材半製品.取扱開始日 "
	    xSql = xSql & "             ELSE M_企業食材.半製品取扱開始日  "
	    xSql = xSql & "        END <= ? "
    	Call rParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
	    xSql = xSql & "    AND CASE WHEN M_企業食材.半製品区分 = 0 THEN TMP_食材半製品.取扱終了日 "
	    xSql = xSql & "             ELSE M_企業食材.半製品取扱終了日  "
	    xSql = xSql & "        END >= ? "
	    Call rParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
        If aplngKensakuKijunKubun <> P_CON_DISPLAY_GYOTAI_BASE Then
    	    xSql = xSql & "    AND ISNULL(M_店舗仕入先選択.取引終了日, CASE WHEN M_企業食材.半製品区分 = 0 THEN '0000/00/00' ELSE '9999/99/99' END ) >= ? "
    	    Call rParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
	        xSql = xSql & "    AND ISNULL(M_店舗別食材終了日設定.取扱終了日_発注仕入, '9999/99/99') >= ? "
    	    Call rParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
        End If
	    xSql = xSql & "    AND ISNULL(M_業態別食材終了日設定.取扱終了日_発注仕入, '9999/99/99') >= ? "
    	Call rParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
	    xSql = xSql & "    AND ((M_企業食材.半製品区分 = 0 AND TMP_食材半製品.企業反映日付 IS NOT NULL AND TMP_食材半製品.企業反映日付 <> '') OR "
	    xSql = xSql & "         (M_企業食材.半製品区分 = 1) )  "
	    xSql = xSql & "  ) "
    End If

    xSql = xSql & "      AND ( "
    xSql = xSql & "        EXISTS ( "
    xSql = xSql & "          SELECT"
    xSql = xSql & "            * "
    xSql = xSql & "          FROM M_企業仕入先 WITH (NOLOCK) "
    xSql = xSql & "          WHERE"
    xSql = xSql & "            M_企業仕入先.企業CD = TMP_食材半製品.企業CD "
    xSql = xSql & "            AND M_企業仕入先.仕入先CD = TMP_食材半製品.業者CD"
    xSql = xSql & "        ) "
    xSql = xSql & "        OR TMP_食材半製品.半製品区分 = 1"
    xSql = xSql & "    ) "

    If apintChkNoTrade = 1  Then
	    xSql = xSql & "  AND ( "
	    xSql = xSql & "      M_店舗仕入先選択.仕入先CD IS NOT NULL  "
	    xSql = xSql & "   OR (M_企業食材.半製品区分 = 1 AND CASE WHEN M_企業食材.配送区分 = 1 THEN M_配送店舗設定.配送部門CD "
	    xSql = xSql & "                                          ELSE M_企業食材.配送部門CD "
	    xSql = xSql & "                                     END  <> 0 ) "
	    xSql = xSql & "  ) "
	    xSql = xSql & "  AND M_店舗仕入先選択.取引終了日 >= ? "
        Call rParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
    End If

    '在庫・棚卸チェック
    If apintZaikoTanaoroshi <> P_CON_TENPO_CONDITION_HACCHU_ZAIKO_ALL Then
        If apintZaikoTanaoroshi = P_CON_TENPO_CONDITION_HACCHU_ZAIKO_CANUSE Then
            xstrWorkNot = ""
        Else
            xstrWorkNot = " NOT "
        End If
        
        xSql = xSql & "  AND " & xstrWorkNot & " ( "
	    xSql = xSql & "        WK_業態不使用食材.企業CD IS NULL  "
	    If aplngKensakuKijunKubun <> P_CON_DISPLAY_GYOTAI_BASE Then
	        xSql = xSql & "        AND WK_店舗不使用食材.企業CD IS NULL "
    	    xSql = xSql & "        AND ISNULL(M_店舗別食材終了日設定.取扱終了日_在庫, '9999/99/99') >= ? "
        	Call rParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
        End If
	    xSql = xSql & "    AND ISNULL(M_業態別食材終了日設定.取扱終了日_在庫, '9999/99/99') >= ? "
    	Call rParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
	    xSql = xSql & "    AND (TMP_食材半製品.企業反映日付 IS NOT NULL AND TMP_食材半製品.企業反映日付 <> '') "
	    xSql = xSql & "  ) "
    End If

    xstrWorkNot  = ""
    xstrWorkUseKubun = ""
    '●オーダーブックのラジオ選択について、業態と店舗・食材とで分岐
    If vType = 0 Then
        '業態の場合は、一括で見る
        If Not(apintOBHacchu = P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_ALL And apintOBZaiko = P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_ALL) Then
            Select Case True
                Case apintOBHacchu = P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_REGISTER    And apintOBZaiko = P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_REGISTER 
                    xstrWorkUseKubun = "(0)"
                Case apintOBHacchu = P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_REGISTER    And apintOBZaiko = P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_NOTREGISTER 
                    xstrWorkUseKubun = "(1)"
                Case apintOBHacchu = P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_NOTREGISTER And apintOBZaiko = P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_REGISTER 
                    xstrWorkUseKubun = "(2)"
                Case apintOBHacchu = P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_REGISTER    And apintOBZaiko = P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_ALL
                    xstrWorkUseKubun = "(0, 1)"
                Case apintOBHacchu = P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_ALL         And apintOBZaiko = P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_REGISTER 
                    xstrWorkUseKubun = "(0, 2)"
                Case apintOBHacchu = P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_NOTREGISTER And apintOBZaiko = P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_ALL
                    xstrWorkNot    = " NOT "
                    xstrWorkUseKubun = "(0, 1)"
                Case apintOBHacchu = P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_ALL         And apintOBZaiko = P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_NOTREGISTER 
                    xstrWorkNot    = " NOT "
                    xstrWorkUseKubun = "(0, 2)"
                Case apintOBHacchu = P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_NOTREGISTER And apintOBZaiko = P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_NOTREGISTER 
                    xstrWorkNot    = " NOT "
                    xstrWorkUseKubun = "(0, 1, 2)"
            End Select
    	    xSql = xSql & "  AND " & xstrWorkNot
            xSql = xSql & "    EXISTS ( "
            xSql = xSql & afCreateSql_SubQueryExistsOBGyotai("M_業態", xstrWorkUseKubun)
            xSql = xSql & "    ) "
        End If
    Else
        '店舗の場合は、業態と店舗両方みる
	    If (apintOBHacchu <> P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_ALL And apintOBZaiko = P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_ALL) Or _
            (apintOBHacchu = P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_ALL And apintOBZaiko <> P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_ALL) Then
        '２－１．発注、在庫いずれかのみ指定の場合（表示無しも含む）は、店舗OB、業態OBそれぞれに対して発注または在庫の条件を指定
            Select Case True
                Case apintOBHacchu = P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_REGISTER
                    xstrWorkUseKubun = "(0, 1)"
                Case apintOBHacchu = P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_NOTREGISTER
                    xstrWorkNot  = " NOT "
                    xstrWorkUseKubun = "(0, 1)"
                Case apintOBZaiko = P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_REGISTER
                    xstrWorkUseKubun = "(0, 2)"
                Case apintOBZaiko = P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_NOTREGISTER
                    xstrWorkNot  = " NOT "
                    xstrWorkUseKubun = "(0, 2)"
            End Select
	        xSql = xSql & "  AND " & xstrWorkNot & " ( "
            xSql = xSql & "    EXISTS ( "
            xSql = xSql & afCreateSql_SubQueryExistsOBGyotai("M_店舗", xstrWorkUseKubun)
            xSql = xSql & "    ) "
            xSql = xSql & "    OR EXISTS ( "
            xSql = xSql & afCreateSql_SubQueryExistsOBTenpo("M_店舗", xstrWorkUseKubun)
            xSql = xSql & "    )"
            xSql = xSql & "  ) "
        ElseIf (apintOBHacchu <> P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_ALL And apintOBZaiko <> P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_ALL) Then
        '２－２．発注、在庫ともに指定がある場合
            If apintOBHacchu = P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_NOTREGISTER And apintOBZaiko = P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_NOTREGISTER Then
            '２－２－１．発注在庫とも「登録無し」を指定の場合は、店舗OB業態OBどちらにも「使用区分がない」ものを抽出
                xstrWorkNot    = " NOT "
                xstrWorkUseKubun = "(0, 1, 2)"
	            xSql = xSql & "  AND " & xstrWorkNot & " ( "
                xSql = xSql & "    EXISTS ( "
                xSql = xSql & afCreateSql_SubQueryExistsOBGyotai("M_店舗", xstrWorkUseKubun)
                xSql = xSql & "    ) "
                xSql = xSql & "    OR EXISTS ( "
                xSql = xSql & afCreateSql_SubQueryExistsOBTenpo("M_店舗", xstrWorkUseKubun)
                xSql = xSql & "    )"
                xSql = xSql & "  )"
            Else
            '２－２－２．発注在庫いずれかが「登録無し」ではない場合、発注に対する店舗OBと業態OB、在庫に対する店舗OBと業態OBをそれぞれ分けて抽出する
                '発注、在庫それぞれにサブクエリ（EXISTS句）を作成
                '発注
                If apintOBHacchu <> P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_ALL Then
	                '--　利用可能店舗（食材）の場合はAND（条件） "
	                '--　利用不可店舗（食材）の場合はAND NOT（条件） "
                    If apintOBHacchu = P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_REGISTER Then
                        xstrWorkNot = ""
                    Else
                        xstrWorkNot = " NOT "
                    End If
                    xstrWorkUseKubun = "(0, 1)"
	                xSql = xSql & "  AND " & xstrWorkNot & " ( "
                    xSql = xSql & "    EXISTS ( "
                    xSql = xSql & afCreateSql_SubQueryExistsOBGyotai("M_店舗", xstrWorkUseKubun)
                    xSql = xSql & "    ) "
                    xSql = xSql & "    OR EXISTS ( "
                    xSql = xSql & afCreateSql_SubQueryExistsOBTenpo("M_店舗", xstrWorkUseKubun)
                    xSql = xSql & "    )"
                    xSql = xSql & "  )"
                End If

                '在庫
                If apintOBZaiko <> P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_ALL Then
	                '--　登録がある店舗（食材）のみの場合は EXISTS
	                '--　登録が無い店舗（食材）のみの場合は NOT EXISTS
                    If apintOBZaiko = P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_REGISTER Then
                        xstrWorkNot = ""
                    Else
                        xstrWorkNot = " NOT "
                    End If
                    xstrWorkUseKubun = "(0, 2)"
	                xSql = xSql & "  AND " & xstrWorkNot & " ( "
                    xSql = xSql & "    EXISTS ( "
                    xSql = xSql & afCreateSql_SubQueryExistsOBGyotai("M_店舗", xstrWorkUseKubun)
                    xSql = xSql & "    ) "
                    xSql = xSql & "    OR EXISTS ( "
                    xSql = xSql & afCreateSql_SubQueryExistsOBTenpo("M_店舗", xstrWorkUseKubun)
                    xSql = xSql & "    )"
                    xSql = xSql & "  )"
                End If
            End If
        End If
    End If

    '--業態ベースの検索時は業態のOBセレクトBOX、店舗ベースの場合は店舗のOBセレクトBOXを使用
    If aplngKensakuKijunKubun = P_CON_DISPLAY_GYOTAI_BASE Then
	    '--※業態OB選択時のみ
	    If apstrGyotaiOBCSV <> "" And (InStr("," & apstrGyotaiOBCSV & ",", ",0,") = 0) And _
           apintOBHacchu <> P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_NOTREGISTER          And _
           (apintOBZaiko <> P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_NOTREGISTER Or apblnEnabledZaiko = false) Then
	        xSql = xSql & "  AND EXISTS ( "
	        xSql = xSql & "    SELECT * FROM M_業態ｵｰﾀﾞﾌﾞｯｸ WITH (NOLOCK) "
	        xSql = xSql & "    WHERE M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD = M_業態.企業CD "
	        xSql = xSql & "      AND M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD = M_業態.業態CD "
	        xSql = xSql & "      AND M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD = M_企業食材.企業食材CD "
	        xSql = xSql & "      AND M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD in ( "
    	    xArray = Split(apstrGyotaiOBCSV, ",")
		    For xIdx = 0 To UBound(xArray)
			    If xIdx > 0 Then
				    xSql = xSql & ","
			    End If
			    xSql = xSql & "?"
			    Call rParameterList.AddNumeric(xArray(xIdx), 4, 0)		'発注分類CD…Numeric(4, 0)
		    Next
            xSql = xSql & "    ) "
	        xSql = xSql & "  ) "
        End If

        If apstrGyotaiOBCSV <> "" And (InStr("," & apstrGyotaiOBCSV & ",", ",0,") = 0) And _
           (aplngOutputCondition = P_CON_OUTPUT_CONDITION_OB_AND_SHOKUZAI Or apintSortOrder = P_CON_SORT_OB_PRIORITY) Then
            '指定した発注分類のみに絞り込む
	        xSql = xSql & "      AND WK_ｵｰﾀﾞﾌﾞｯｸ.Key区分 = 1 "
	        xSql = xSql & "      AND WK_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD in ( "
    	    xArray = Split(apstrGyotaiOBCSV, ",")
		    For xIdx = 0 To UBound(xArray)
			    If xIdx > 0 Then
				    xSql = xSql & ","
			    End If
			    xSql = xSql & "?"
			    Call rParameterList.AddNumeric(xArray(xIdx), 4, 0)		'発注分類CD…Numeric(4, 0)
		    Next
	        xSql = xSql & "  ) "
        End If

    ElseIf aplngKensakuKijunKubun = P_CON_DISPLAY_TENPO_BASE Then

	    '--※店舗OB選択時のみ
	    If apstrTenpoOBCSV <> "" And (InStr("," & apstrTenpoOBCSV & ",", ",0,") = 0) And _
           apintOBHacchu <> P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_NOTREGISTER        And _
           (apintOBZaiko <> P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_NOTREGISTER Or apblnEnabledZaiko = false) Then
            Dim xarrTenpoOBCSV_Gyotai()
            Dim xarrTenpoOBCSV_Tenpo()
            ReDim xarrTenpoOBCSV_Gyotai(0)
            ReDim xarrTenpoOBCSV_Tenpo(0)
            xarrTenpoOBCSV_Gyotai(0) = ""
            xarrTenpoOBCSV_Tenpo(0) = ""

		    xArray = Split(apstrTenpoOBCSV, ",")
		    For xIdx = 0 To UBound(xArray)  
                '対象の発注分類CDが「店舗」「業態」いずれかかを判断」
                If Mid(xArray(xIdx), 1, 1) = "0" Then
                    If xarrTenpoOBCSV_Gyotai(0) <> "" Then
                        ReDim Preserve xarrTenpoOBCSV_Gyotai(Ubound(xarrTenpoOBCSV_Gyotai) + 1)
                    End If
                    xarrTenpoOBCSV_Gyotai(Ubound(xarrTenpoOBCSV_Gyotai)) = cLng(Mid(xArray(xIdx), 2, 4))
                Else
                    If xarrTenpoOBCSV_Tenpo(0) <> "" Then
                        ReDim Preserve xarrTenpoOBCSV_Tenpo(Ubound(xarrTenpoOBCSV_Tenpo) + 1)
                    End If
                    xarrTenpoOBCSV_Tenpo(Ubound(xarrTenpoOBCSV_Tenpo)) = cLng(Mid(xArray(xIdx), 2, 4))
                End If
            Next

            'OBSELECTBOXの選択有無
            Dim xSqlOB
            xSqlOB = ""
            '業態OBのデータ
            If xarrTenpoOBCSV_Gyotai(0) <> "" Then
	            xSqlOB = xSqlOB & "  EXISTS ( "
	            xSqlOB = xSqlOB & "    SELECT *  "
	            xSqlOB = xSqlOB & "    FROM M_業態ｵｰﾀﾞﾌﾞｯｸ WITH (NOLOCK) "
	            xSqlOB = xSqlOB & "    WHERE M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD = M_店舗.企業CD "
	            xSqlOB = xSqlOB & "      AND M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD = M_店舗.業態CD "
	            xSqlOB = xSqlOB & "      AND M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD = M_企業食材.企業食材CD "
	            xSqlOB = xSqlOB & "      AND M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD in ( "
		        For xIdx = 0 To UBound(xarrTenpoOBCSV_Gyotai)
			        If xIdx > 0 Then
				        xSqlOB = xSqlOB & ","
			        End If
			        xSqlOB = xSqlOB & "?"
			        Call rParameterList.AddNumeric(xarrTenpoOBCSV_Gyotai(xIdx), 4, 0)		'発注分類CD…Numeric(4, 0)
		        Next
	            xSqlOB = xSqlOB & "      ) "
    	        xSqlOB = xSqlOB & "  ) "

                If aplngOutputCondition = P_CON_OUTPUT_CONDITION_OB_AND_SHOKUZAI Or _
                   apintSortOrder = P_CON_SORT_OB_PRIORITY Then
                    '指定した発注分類のみに絞り込む
	                xSql = xSql & "      AND WK_ｵｰﾀﾞﾌﾞｯｸ.Key区分 = 1 "
	                xSql = xSql & "      AND WK_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD in ( "
		            For xIdx = 0 To UBound(xarrTenpoOBCSV_Gyotai)
			            If xIdx > 0 Then
				            xSql = xSql & ","
			            End If
			            xSql = xSql & "?"
			            Call rParameterList.AddNumeric(xarrTenpoOBCSV_Gyotai(xIdx), 4, 0)		'発注分類CD…Numeric(4, 0)
		            Next
	                xSql = xSql & "  ) "
                End If
            End If


            '店舗OBのデータ
            If xarrTenpoOBCSV_Tenpo(0) <> "" Then
                If xSqlOB <> "" Then
                    xSqlOB = xSqlOB & " OR "
                End If
	            xSqlOB = xSqlOB & "  EXISTS ( "
	            xSqlOB = xSqlOB & "    SELECT *  "
	            xSqlOB = xSqlOB & "    FROM M_ｵｰﾀﾞﾌﾞｯｸ WITH (NOLOCK) "
	            xSqlOB = xSqlOB & "    WHERE M_ｵｰﾀﾞﾌﾞｯｸ.企業CD = M_店舗.企業CD "
	            xSqlOB = xSqlOB & "      AND M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD = M_店舗.店舗CD "
	            xSqlOB = xSqlOB & "      AND M_ｵｰﾀﾞﾌﾞｯｸ.食材CD = M_企業食材.企業食材CD "
	            xSqlOB = xSqlOB & "      AND M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD in ( "
		        For xIdx = 0 To UBound(xarrTenpoOBCSV_Tenpo)
			        If xIdx > 0 Then
				        xSqlOB = xSqlOB & ","
			        End If
			        xSqlOB = xSqlOB & "?"
			        Call rParameterList.AddNumeric(xarrTenpoOBCSV_Tenpo(xIdx), 4, 0)		'発注分類CD…Numeric(4, 0)
		        Next
	            xSqlOB = xSqlOB & "      ) "
    	        xSqlOB = xSqlOB & "  ) "

                If aplngOutputCondition = P_CON_OUTPUT_CONDITION_OB_AND_SHOKUZAI Or _
                   apintSortOrder = P_CON_SORT_OB_PRIORITY Then
                    '指定した発注分類のみに絞り込む
	                xSql = xSql & "      AND WK_ｵｰﾀﾞﾌﾞｯｸ.Key区分 = 0 "
	                xSql = xSql & "      AND WK_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD in ( "
		            For xIdx = 0 To UBound(xarrTenpoOBCSV_Tenpo)
			            If xIdx > 0 Then
				            xSql = xSql & ","
			            End If
			            xSql = xSql & "?"
			            Call rParameterList.AddNumeric(xarrTenpoOBCSV_Tenpo(xIdx), 4, 0)		'発注分類CD…Numeric(4, 0)
		            Next
	                xSql = xSql & "  ) "
                End If

            End If

            If xSqlOB <> "" Then
                xSql = xSql & " AND ( " & xSqlOB & " ) "
            End If
        End If

    End If

    If apintChkTradeOnTenpo = 1 Then
        xSql = xSql & "  AND M_仕入先営業所設定.営業所CD = ? "
		Call rParameterList.AddNumeric(aplngLogonEigyoshoCd, 8, 0)	'営業所CD, numeric(8, 0)
    End If

    '削除予定日付の設定がある食材は検索対象外とする
    If apstrWkComType = CON_HONBU  Then
        '企業ログオン時はM_企業食材.削除予定日付を見る
        xSql = xSql & "  AND ISNULL(M_企業食材.削除予定日付, '9999/99/99') = '9999/99/99' "
    Else
        '仕入先ログオン時はM_業者企業食材.削除予定日付を見る
        xSql = xSql & "  AND ISNULL(TMP_食材半製品.削除予定日付, '9999/99/99') = '9999/99/99' "
    End If
    
    afCreateSql_WherePhraseCommon = xSql
End Function


Function afCreateSql_SubQueryExistsOBGyotai(byVal vstrBaseTableName, byVal vstrIn)
'************************************************************************
'*  関数名      : Function afCreateSql_SubQueryExistsOBGyotai
'*  機能概要    : 業態オーダーブックのEXISTSサブクエリ用SELECT部分作成
'*  引数        : byVal vstrBaseTabbleName ：結合対象のテーブル名（M_業態／M_店舗いずれか）
'*              : byVal vstrIn             ：IN句の指定文言（半角カッコつきで記載）
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
    Dim xSql
    afCreateSql_SubQueryExistsOBGyotai = ""

    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & "   * "
    xSql = xSql & " FROM M_業態発注分類 WITH (NOLOCK) "
    xSql = xSql & "   LEFT JOIN M_業態ｵｰﾀﾞﾌﾞｯｸ WITH (NOLOCK) "
    xSql = xSql & "     ON M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD = M_業態発注分類.企業CD "
    xSql = xSql & "     AND M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD = M_業態発注分類.業態CD "
    xSql = xSql & "     AND M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = M_業態発注分類.発注分類CD "
    xSql = xSql & " WHERE"
    xSql = xSql & "   M_業態発注分類.企業CD = " & vstrBaseTableName  & ".企業CD "
    xSql = xSql & "   AND M_業態発注分類.業態CD = " & vstrBaseTableName  & ".業態CD "
    xSql = xSql & "   AND M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD = TMP_食材半製品.企業食材CD "
    xSql = xSql & "   AND M_業態発注分類.使用区分 in " & vstrIn

    afCreateSql_SubQueryExistsOBGyotai = xSql
End Function

Function afCreateSql_SubQueryExistsOBTenpo(byVal vstrBaseTableName, byVal vstrIn)
'************************************************************************
'*  関数名      : Function afCreateSql_SubQueryExistsOBTenpo
'*  機能概要    : 店舗オーダーブックのEXISTSサブクエリ用SELECT部分作成
'*  引数        : byVal vstrBaseTabbleName ：結合対象のテーブル名（M_業態／M_店舗いずれか）
'*              : byVal vstrIn             ：IN句の指定文言（半角カッコつきで記載）
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
    Dim xSql
    afCreateSql_SubQueryExistsOBTenpo = ""

    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & "   * "
    xSql = xSql & " FROM M_発注分類 WITH (NOLOCK) "
    xSql = xSql & "   LEFT JOIN M_ｵｰﾀﾞﾌﾞｯｸ WITH (NOLOCK) "
    xSql = xSql & "     ON M_ｵｰﾀﾞﾌﾞｯｸ.企業CD = M_発注分類.企業CD "
    xSql = xSql & "     AND M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD = M_発注分類.店舗CD "
    xSql = xSql & "     AND M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = M_発注分類.発注分類CD "
    xSql = xSql & " WHERE"
    xSql = xSql & "   M_発注分類.企業CD = " & vstrBaseTableName & ".企業CD "
    xSql = xSql & "   AND M_発注分類.店舗CD = " & vstrBaseTableName & ".店舗CD "
    xSql = xSql & "   AND M_ｵｰﾀﾞﾌﾞｯｸ.食材CD = TMP_食材半製品.企業食材CD "
    xSql = xSql & "   AND M_発注分類.使用区分 in " & vstrIn

    afCreateSql_SubQueryExistsOBTenpo = xSql
End Function


Function afUpdateWork_RowNumberAndUnitCost()
'************************************************************************
'*  関数名      : Function afUpdateWork_RowNumberAndUnitCost
'*  機能概要    : ワークテーブルの更新親処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
    afUpdateWork_RowNumberAndUnitCost = False

    '１．基本の単価を登録
    '基本の単価は最初のINSERT時点で設定済み
    
    '２(A)．企業食材マスタ関連付け
    If afCheckExists_OtherShokuzaiID() Then
        If Not(afUpdateWork_UnitCost_KanrenFlag()) Then
            Exit Function
        End If
    End If

    '2(B)．N価
    If afCheckExists_OtherNPrice() Then
        If Not(afUpdateWork_UnitCost_N_Price()) Then
            Exit Function
        End If
    End If

    '３．店舗価格マスタの設定があれば反映
    If afCheckExists_TankaMaster() Or _
       afCheckExists_TankaHasuMaster() Then
        If Not(afUpdateWork_UnitCost_TenpoMaster()) Then
            Exit Function
        End If
    End If

    '４－１．店舗単価を使用するかどうかを反映（食材のみ）
    If aplngKensakuKijunKubun <> P_CON_DISPLAY_GYOTAI_BASE Then
        '食材、店舗の場合は、店舗基準で更新
        If Not(afUpdateWork_UnitCost_TenpoCost()) Then
            Exit Function
        End If
    Else
        '業態の場合は店舗無視で更新
        If Not(afUpdateWork_UnitCost_TenpoCost_WithGyotai()) Then
            Exit Function
        End If
    End If

    '４－２．振替単価を反映（配送部門に発注するもののみ））
    If Not(afUpdateWork_UnitCost_FurikaeCost()) Then
        Exit Function
    End If

    'OB登録情報を反映
    If Not(afUpdateWork_OrderBook()) Then
        Exit Function
    End If

    '行番号、名称
    If Not(afUpdateWork_RowNumberAndNames()) Then
        Exit Function
    End If

    afUpdateWork_RowNumberAndUnitCost = True

End Function
    

Function afCheckExists_OtherShokuzaiID()
'************************************************************************
'*  関数名      : Function afCheckExists_OtherShokuzaiID
'*  機能概要    : 同一食材CDの別食材IDがあるか確認
'*  引数        : 無し
'*  戻り値      : True:同一あり、False:同一なし
'*  備考        :
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************

	Dim xSql
	Dim xParameterList
    Dim xDBResult

    afCheckExists_OtherShokuzaiID = False

	Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "  TOP 1 WM_食材設定状況確認.企業CD "
    xSql = xSql & "FROM WM_食材設定状況確認 WITH (NOLOCK) "
    xSql = xSql & "  LEFT  JOIN M_業者企業食材 AS TMP WITH (NOLOCK) "
    xSql = xSql & "    ON  TMP.企業CD = WM_食材設定状況確認.企業CD "
    xSql = xSql & "    AND TMP.企業食材CD = WM_食材設定状況確認.企業食材CD "
    xSql = xSql & "    AND TMP.食材ID <> WM_食材設定状況確認.食材ID "
    xSql = xSql & "    AND TMP.企業食材CD <> '' "                           '仕入先主導の企業未承認食材は除外
    xSql = xSql & "    AND TMP.企業食材CD IS NOT NULL "
    xSql = xSql & "WHERE "
    xSql = xSql & "      WM_食材設定状況確認.SESSIONID = ? "
    xSql = xSql & "  AND WM_食材設定状況確認.作成日時  = ? "
    xSql = xSql & "  AND WM_食材設定状況確認.ｻｰﾊﾞｰ名   = ? "
    xSql = xSql & "  AND WM_食材設定状況確認.企業CD    = ? "
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	Call xParameterList.AddVarchar(apstrServerName, 20)		'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(aplngWorkKigyoCd, 8, 0)  '企業CD, numeric(8, 0)

    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afCheckExists_OtherShokuzaiID(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afCheckExists_OtherShokuzaiID = True
    Case SQL_DATA_NONE
        afCheckExists_OtherShokuzaiID = False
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
    xParameterList.Clear()

End Function


Function afCheckExists_OtherNPrice()
'************************************************************************
'*  関数名      : Function afCheckExists_OtherNPrice
'*  機能概要    : 同一食材CDの別N価があるか確認
'*  引数        : 無し
'*  戻り値      : True:同一あり、False:同一なし
'*  備考        :
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
    Dim xSql
	Dim xParameterList
    Dim xDBResult

    afCheckExists_OtherNPrice = False

	Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "  TOP 1 WM_食材設定状況確認.企業CD "
    xSql = xSql & "FROM WM_食材設定状況確認 WITH (NOLOCK) "
    xSql = xSql & "  INNER JOIN M_業者企業食材_単価 WITH (NOLOCK) "
    xSql = xSql & "     ON M_業者企業食材_単価.食材ID = WM_食材設定状況確認.食材ID "
    xSql = xSql & "WHERE "
    xSql = xSql & "      WM_食材設定状況確認.SESSIONID = ? "
    xSql = xSql & "  AND WM_食材設定状況確認.作成日時  = ? "
    xSql = xSql & "  AND WM_食材設定状況確認.ｻｰﾊﾞｰ名   = ? "
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	Call xParameterList.AddVarchar(apstrServerName, 20)		'サーバー名, varchar(20)
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afCheckExists_OtherNPrice(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afCheckExists_OtherNPrice = True
    Case SQL_DATA_NONE
        afCheckExists_OtherNPrice = False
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
    xParameterList.Clear()

End Function



Function afUpdateWork_UnitCost_KanrenFlag()
'************************************************************************
'*  関数名      : Function afUpdateWork_UnitCost_KanrenFlag
'*  機能概要    : ワークテーブルの更新（企業マスタ関連付けﾌﾗｸﾞ）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xDBResult

    afUpdateWork_UnitCost_KanrenFlag = False

	Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "UPDATE WM_食材設定状況確認  "
    xSql = xSql & "SET "
    xSql = xSql & "    企業食材マスタ関連付けﾌﾗｸﾞ = 0 "
    xSql = xSql & "FROM "
    xSql = xSql & "  (  "
    xSql = xSql & "    SELECT "
    xSql = xSql & "      WM_食材設定状況確認.食材ID AS 業者企業単価食材ID "
    xSql = xSql & "      , M_食材地区単価一覧.食材ID AS 地区食材ID "
    xSql = xSql & "      , M_食材店舗単価一覧.食材ID AS 店舗食材ID "
    xSql = xSql & "      , M_食材企業単価一覧.食材ID AS 企業食材ID "
    xSql = xSql & "      , WM_食材設定状況確認.企業CD "
    xSql = xSql & "      , WM_食材設定状況確認.店舗CD "
    xSql = xSql & "      , WM_食材設定状況確認.企業食材CD "
    xSql = xSql & "      , WM_食材設定状況確認.業者食材CD "
    xSql = xSql & "      , WM_食材設定状況確認.業態CD "
    xSql = xSql & "      , WM_食材設定状況確認.仕入先CD "
    xSql = xSql & "      , WM_食材設定状況確認.発注分類CD  "
    xSql = xSql & "    FROM "
    xSql = xSql & "      WM_食材設定状況確認 WITH (NOLOCK)  "
    xSql = xSql & "      LEFT JOIN M_食材企業単価一覧 WITH (NOLOCK)  "
    xSql = xSql & "        ON M_食材企業単価一覧.企業CD = WM_食材設定状況確認.企業CD  "
    xSql = xSql & "        AND M_食材企業単価一覧.企業食材CD = WM_食材設定状況確認.企業食材CD  "
    xSql = xSql & "        AND M_食材企業単価一覧.開始日 <= ?  "
    xSql = xSql & "        AND M_食材企業単価一覧.終了日 > ?  "
    Call xParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
    Call xParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
    xSql = xSql & "      LEFT JOIN M_食材地区単価一覧 WITH (NOLOCK)  "
    xSql = xSql & "        ON M_食材地区単価一覧.企業CD = WM_食材設定状況確認.企業CD  "
    xSql = xSql & "        AND M_食材地区単価一覧.地区CD = WM_食材設定状況確認.地区CD  "
    xSql = xSql & "        AND M_食材地区単価一覧.企業食材CD = WM_食材設定状況確認.企業食材CD  "
    xSql = xSql & "        AND M_食材地区単価一覧.開始日 <= ?  "
    xSql = xSql & "        AND M_食材地区単価一覧.終了日 > ?  "
    Call xParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
    Call xParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
    xSql = xSql & "      LEFT JOIN M_食材店舗単価一覧 WITH (NOLOCK)  "
    xSql = xSql & "        ON M_食材店舗単価一覧.企業CD = WM_食材設定状況確認.企業CD  "
    xSql = xSql & "        AND M_食材店舗単価一覧.店舗CD = WM_食材設定状況確認.店舗CD  "
    xSql = xSql & "        AND M_食材店舗単価一覧.企業食材CD = WM_食材設定状況確認.企業食材CD  "
    xSql = xSql & "        AND M_食材店舗単価一覧.開始日 <= ?  "
    xSql = xSql & "        AND M_食材店舗単価一覧.終了日 > ?  "
    Call xParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
    Call xParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)

    xSql = xSql & "    WHERE "
    xSql = xSql & "      [WM_食材設定状況確認].[SESSIONID] = ?  "
    xSql = xSql & "      AND [WM_食材設定状況確認].[作成日時] = ?  "
    xSql = xSql & "      AND [WM_食材設定状況確認].[サーバー名] = ? "
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	Call xParameterList.AddVarchar(apstrServerName, 20)		'サーバー名, varchar(20)
    xSql = xSql & "  ) TMP  "
    xSql = xSql & "WHERE "
    xSql = xSql & "  [WM_食材設定状況確認].[SESSIONID] = ?  "
    xSql = xSql & "  AND [WM_食材設定状況確認].[作成日時] = ?  "
    xSql = xSql & "  AND [WM_食材設定状況確認].[サーバー名] = ?  "
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	Call xParameterList.AddVarchar(apstrServerName, 20)		'サーバー名, varchar(20)
    xSql = xSql & "  AND WM_食材設定状況確認.企業CD = TMP.企業CD  "
    xSql = xSql & "  AND WM_食材設定状況確認.店舗CD = TMP.店舗CD  "
    xSql = xSql & "  AND WM_食材設定状況確認.企業食材CD = TMP.企業食材CD  "
    xSql = xSql & "  AND WM_食材設定状況確認.業者食材CD = TMP.業者食材CD  "
    xSql = xSql & "  AND WM_食材設定状況確認.業態CD = TMP.業態CD  "
    xSql = xSql & "  AND WM_食材設定状況確認.仕入先CD = TMP.仕入先CD  "
    xSql = xSql & "  AND WM_食材設定状況確認.発注分類CD = TMP.発注分類CD  "
    xSql = xSql & "  AND WM_食材設定状況確認.食材ID = TMP.業者企業単価食材ID "
    xSql = xSql & "AND ISNULL( "
    xSql = xSql & "      TMP.店舗食材ID "
    xSql = xSql & "      , ISNULL(TMP.地区食材ID, ISNULL(TMP.企業食材ID, 0)) "
    xSql = xSql & "    ) <> TMP.業者企業単価食材ID "

	'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_UnitCost_KanrenFlag(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWork_UnitCost_KanrenFlag = True
    Case Else
        afUpdateWork_UnitCost_KanrenFlag = False
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing

End Function





Function afUpdateWork_UnitCost_N_Price()
'************************************************************************
'*  関数名      : Function afUpdateWork_UnitCost_N_Price
'*  機能概要    : ワークテーブルの更新（N価）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xDBResult

    afUpdateWork_UnitCost_N_Price = False

	Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "UPDATE WM_食材設定状況確認 "
    xSql = xSql & "SET "
    xSql = xSql & "    単価     = CASE WHEN TMP.新単価開始日 > ? THEN TMP.本部旧売価 ELSE TMP.本部新売価 END "
    xSql = xSql & "  , 本部売価 = CASE WHEN TMP.新単価開始日 > ? THEN TMP.本部旧売価 ELSE TMP.本部新売価 END "
    xSql = xSql & "  , 店舗売価 = CASE WHEN TMP.新単価開始日 > ? THEN TMP.店舗旧売価 ELSE TMP.店舗新売価 END "
    Call xParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
    Call xParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
    Call xParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
    xSql = xSql & "  , 企業食材マスタ関連付けﾌﾗｸﾞ = CASE WHEN "
    If aplngKensakuKijunKubun <> P_CON_DISPLAY_GYOTAI_BASE Then
        xSql = xSql & "      ISNULL(TMP.店舗食材ID, ISNULL(TMP.地区食材ID, ISNULL(TMP.企業食材ID, 0))) "
    Else 
        xSql = xSql & "      ISNULL(TMP.企業食材ID, 0) "
    End If
    xSql = xSql & "  = TMP.業者企業単価食材ID THEN 1 ELSE 0 END "

    xSql = xSql & "FROM( "
    xSql = xSql & "  SELECT "
    If aplngKensakuKijunKubun <> P_CON_DISPLAY_GYOTAI_BASE Then
        xSql = xSql & "      M_業者企業食材_単価.食材ID "
        xSql = xSql & "    , M_業者企業食材_単価.食材ID枝番 "
        xSql = xSql & "    , M_食材地区単価一覧.食材ID AS 地区食材ID "
        xSql = xSql & "    , M_食材店舗単価一覧.食材ID AS 店舗食材ID "
        xSql = xSql & "    , M_業者企業食材_単価.本部新売価 "
        xSql = xSql & "    , M_業者企業食材_単価.本部旧売価 "
        xSql = xSql & "    , M_業者企業食材_単価.店舗新売価 "
        xSql = xSql & "    , M_業者企業食材_単価.店舗旧売価 "
        xSql = xSql & "    , M_業者企業食材_単価.新単価開始日 "
        xSql = xSql & "    , M_業者企業食材_単価.食材ID AS 業者企業単価食材ID "
    Else
        xSql = xSql & "      M_食材企業単価一覧.食材ID "
        xSql = xSql & "    , 0 AS 食材ID枝番 "
        xSql = xSql & "    , 0 AS 地区食材ID "
        xSql = xSql & "    , 0 AS 店舗食材ID "
        xSql = xSql & "    , WM_食材設定状況確認.本部売価 AS 本部新売価 "
        xSql = xSql & "    , WM_食材設定状況確認.本部売価 AS 本部旧売価 "
        xSql = xSql & "    , WM_食材設定状況確認.店舗売価 AS 店舗新売価 "
        xSql = xSql & "    , WM_食材設定状況確認.店舗売価 AS 店舗旧売価 "
        xSql = xSql & "    , ? AS 新単価開始日 "
        Call xParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
        xSql = xSql & "    , WM_食材設定状況確認.食材ID AS 業者企業単価食材ID "

    End If
    xSql = xSql & "    , M_食材企業単価一覧.食材ID AS 企業食材ID "

    'UPDATE用キー項目
    xSql = xSql & "    , WM_食材設定状況確認.企業CD "
    xSql = xSql & "    , WM_食材設定状況確認.店舗CD "
    xSql = xSql & "    , WM_食材設定状況確認.企業食材CD "
    xSql = xSql & "    , WM_食材設定状況確認.業者食材CD "
    xSql = xSql & "    , WM_食材設定状況確認.業態CD "
    xSql = xSql & "    , WM_食材設定状況確認.仕入先CD "
    xSql = xSql & "    , WM_食材設定状況確認.発注分類CD "

    xSql = xSql & "  FROM WM_食材設定状況確認 WITH (NOLOCK) "
    xSql = xSql & "    LEFT JOIN M_食材企業単価一覧 WITH(NOLOCK) "
    xSql = xSql & "      ON M_食材企業単価一覧.企業CD = WM_食材設定状況確認.企業CD "
    xSql = xSql & "     AND M_食材企業単価一覧.企業食材CD = WM_食材設定状況確認.企業食材CD "
    xSql = xSql & "     AND M_食材企業単価一覧.開始日 <= ? "
    xSql = xSql & "     AND M_食材企業単価一覧.終了日 >  ? "
    Call xParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
    Call xParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
    If aplngKensakuKijunKubun <> P_CON_DISPLAY_GYOTAI_BASE Then
        xSql = xSql & "    LEFT JOIN M_食材地区単価一覧 WITH (NOLOCK) "
        xSql = xSql & "      ON M_食材地区単価一覧.企業CD = WM_食材設定状況確認.企業CD "
        xSql = xSql & "     AND M_食材地区単価一覧.地区CD = WM_食材設定状況確認.地区CD "
        xSql = xSql & "     AND M_食材地区単価一覧.企業食材CD = WM_食材設定状況確認.企業食材CD "
        xSql = xSql & "     AND M_食材地区単価一覧.開始日 <= ? "
        xSql = xSql & "     AND M_食材地区単価一覧.終了日 >  ? "
        Call xParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
        Call xParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
        xSql = xSql & "    LEFT JOIN M_食材店舗単価一覧 WITH(NOLOCK) "
        xSql = xSql & "      ON M_食材店舗単価一覧.企業CD = WM_食材設定状況確認.企業CD "
        xSql = xSql & "     AND M_食材店舗単価一覧.店舗CD = WM_食材設定状況確認.店舗CD "
        xSql = xSql & "     AND M_食材店舗単価一覧.企業食材CD = WM_食材設定状況確認.企業食材CD "
        xSql = xSql & "     AND M_食材店舗単価一覧.開始日 <= ? "
        xSql = xSql & "     AND M_食材店舗単価一覧.終了日 >  ? "
        Call xParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
        Call xParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)

        xSql = xSql & "    LEFT JOIN M_業者企業食材_単価 WITH (NOLOCK) "
        xSql = xSql & "      ON M_業者企業食材_単価.食材ID =  "
        xSql = xSql & "         ISNULL(M_食材店舗単価一覧.食材ID, ISNULL(M_食材地区単価一覧.食材ID, ISNULL(M_食材企業単価一覧.食材ID, 0))) "
        xSql = xSql & "     AND M_業者企業食材_単価.食材ID枝番 = "
        xSql = xSql & "         ISNULL(M_食材店舗単価一覧.食材ID枝番, ISNULL(M_食材地区単価一覧.食材ID枝番, 0)) "

    End If
    xSql = xSql & "    WHERE [WM_食材設定状況確認].[SESSIONID]  = ? "
    xSql = xSql & "      AND [WM_食材設定状況確認].[作成日時]   = ? "
    xSql = xSql & "      AND [WM_食材設定状況確認].[サーバー名] = ? "
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	Call xParameterList.AddVarchar(apstrServerName, 20)		'サーバー名, varchar(20)

    xSql = xSql & ")TMP "
    xSql = xSql & "WHERE [WM_食材設定状況確認].[SESSIONID]  = ? "
    xSql = xSql & "  AND [WM_食材設定状況確認].[作成日時]   = ? "
    xSql = xSql & "  AND [WM_食材設定状況確認].[サーバー名] = ? "
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	Call xParameterList.AddVarchar(apstrServerName, 20)		'サーバー名, varchar(20)
    xSql = xSql & "  AND WM_食材設定状況確認.企業CD     = TMP.企業CD "
    xSql = xSql & "  AND WM_食材設定状況確認.店舗CD     = TMP.店舗CD "
    xSql = xSql & "  AND WM_食材設定状況確認.企業食材CD = TMP.企業食材CD "
    xSql = xSql & "  AND WM_食材設定状況確認.業者食材CD = TMP.業者食材CD "
    xSql = xSql & "  AND WM_食材設定状況確認.業態CD     = TMP.業態CD "
    xSql = xSql & "  AND WM_食材設定状況確認.仕入先CD   = TMP.仕入先CD "
    xSql = xSql & "  AND WM_食材設定状況確認.発注分類CD = TMP.発注分類CD "
    xSql = xSql & "  AND WM_食材設定状況確認.食材ID     = TMP.食材ID "

	'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_UnitCost_N_Price(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWork_UnitCost_N_Price = True
    Case Else
        afUpdateWork_UnitCost_N_Price = False
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing

End Function


Function afCheckExists_TankaMaster()
'************************************************************************
'*  関数名      : Function afCheckExists_TankaMaster
'*  機能概要    : 店舗仕入単価設定があるか確認
'*  引数        : 無し
'*  戻り値      : True:同一あり、False:同一なし
'*  備考        :
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
    Dim xSql
	Dim xParameterList
    Dim xDBResult

    afCheckExists_TankaMaster = False

	Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "  TOP 1 企業CD "
    xSql = xSql & "FROM M_店舗仕入単価設定 WITH (NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "  企業CD = ? "
    Call xParameterList.AddNumeric(aplngWorkKigyoCd, 8, 0)			        '企業CD, numeric(8, 0)

    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afCheckExists_TankaMaster(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        aplngDataCount = CLng(xDBResult.FirstData)
        afCheckExists_TankaMaster = True
    Case SQL_DATA_NONE
        aplngDataCount = 0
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
    xParameterList.Clear()
End Function


Function afCheckExists_TankaHasuMaster()
'************************************************************************
'*  関数名      : Function afCheckExists_TankaHasuMaster
'*  機能概要    : 店舗仕入単価端数設定があるか確認
'*  引数        : 無し
'*  戻り値      : True:同一あり、False:同一なし
'*  備考        :
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
    Dim xSql
	Dim xParameterList
    Dim xDBResult

    afCheckExists_TankaHasuMaster = False

	Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "  TOP 1 企業CD "
    xSql = xSql & "FROM M_店舗仕入単価端数設定 WITH (NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "  企業CD = ? "
    Call xParameterList.AddNumeric(aplngWorkKigyoCd, 8, 0)			        '企業CD, numeric(8, 0)

    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afCheckExists_TankaHasuMaster(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        aplngDataCount = CLng(xDBResult.FirstData)
        afCheckExists_TankaHasuMaster = True
    Case SQL_DATA_NONE
        aplngDataCount = 0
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
    xParameterList.Clear()
End Function


Function afUpdateWork_UnitCost_TenpoMaster()
'************************************************************************
'*  関数名      : Function afUpdateWork_UnitCost_TenpoMaster
'*  機能概要    : ワークテーブルの更新（店舗価格設定）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xDBResult

    afUpdateWork_UnitCost_TenpoMaster = False

	Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "UPDATE WM_食材設定状況確認 "
    xSql = xSql & "SET "
    xSql = xSql & "    店舗売価 = DBO.fn_GetTenpoShiireTanka(TMP.本部売価, TMP.店舗売価, 1, TMP.UP率, TMP.UP額, TMP.端数処理区分, TMP.端数桁数) "
    xSql = xSql & "FROM( "
    xSql = xSql & "  SELECT "
    xSql = xSql & "    WM_食材設定状況確認.本部売価 "
    xSql = xSql & "    , WM_食材設定状況確認.店舗売価 "
    xSql = xSql & "    , VM_店舗仕入単価設定.UP率 "
    xSql = xSql & "    , VM_店舗仕入単価設定.UP額 "
    xSql = xSql & "    , VM_店舗仕入単価端数設定.端数桁数  "
    xSql = xSql & "    , VM_店舗仕入単価端数設定.端数処理区分  "
    xSql = xSql & "    , [WM_食材設定状況確認].[企業CD] "
    xSql = xSql & "    , [WM_食材設定状況確認].[店舗CD] "
    xSql = xSql & "    , [WM_食材設定状況確認].[企業食材CD] "
    xSql = xSql & "    , [WM_食材設定状況確認].[業者食材CD] "
    xSql = xSql & "    , [WM_食材設定状況確認].[業態CD] "
    xSql = xSql & "    , [WM_食材設定状況確認].[仕入先CD] "
    xSql = xSql & "    , [WM_食材設定状況確認].[発注分類CD] "
    xSql = xSql & "  FROM WM_食材設定状況確認 WITH (NOLOCK) "
    xSql = xSql & "    LEFT JOIN VM_店舗仕入単価設定 WITH (NOLOCK) "
    xSql = xSql & "      ON VM_店舗仕入単価設定.企業CD = WM_食材設定状況確認.企業CD  "
    xSql = xSql & "      AND VM_店舗仕入単価設定.店舗CD = WM_食材設定状況確認.店舗CD  "
    xSql = xSql & "      AND VM_店舗仕入単価設定.仕入先CD = WM_食材設定状況確認.仕入先CD  "
    xSql = xSql & "      AND VM_店舗仕入単価設定.企業食材CD = WM_食材設定状況確認.企業食材CD  "
    xSql = xSql & "      AND VM_店舗仕入単価設定.開始日 <= ? "
    xSql = xSql & "      AND VM_店舗仕入単価設定.終了日 > ? "
    Call xParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
    Call xParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
    xSql = xSql & "    LEFT JOIN VM_店舗仕入単価端数設定 WITH (NOLOCK) "
    xSql = xSql & "      ON VM_店舗仕入単価端数設定.企業CD = WM_食材設定状況確認.企業CD  "
    xSql = xSql & "      AND VM_店舗仕入単価端数設定.店舗CD = WM_食材設定状況確認.店舗CD "
    xSql = xSql & "  WHERE "
    xSql = xSql & "        [WM_食材設定状況確認].[SESSIONID]  = ? "
    xSql = xSql & "    AND [WM_食材設定状況確認].[作成日時]   = ? "
    xSql = xSql & "    AND [WM_食材設定状況確認].[サーバー名] = ? "
    xSql = xSql & "    AND [WM_食材設定状況確認].[企業CD]     = ? "
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	Call xParameterList.AddVarchar(apstrServerName, 20)		'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(aplngWorkKigyoCd, 8, 0)  '企業CD, numeric(8, 0)
    xSql = xSql & ")TMP "
    xSql = xSql & "WHERE [WM_食材設定状況確認].[SESSIONID]  = ? "
    xSql = xSql & "  AND [WM_食材設定状況確認].[作成日時]   = ? "
    xSql = xSql & "  AND [WM_食材設定状況確認].[サーバー名] = ? "
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	Call xParameterList.AddVarchar(apstrServerName, 20)		'サーバー名, varchar(20)
    xSql = xSql & "  AND [WM_食材設定状況確認].[企業CD]     = TMP.[企業CD] "
    xSql = xSql & "  AND [WM_食材設定状況確認].[店舗CD]     = TMP.[店舗CD] "
    xSql = xSql & "  AND [WM_食材設定状況確認].[企業食材CD] = TMP.[企業食材CD] "
    xSql = xSql & "  AND [WM_食材設定状況確認].[業者食材CD] = TMP.[業者食材CD] "
    xSql = xSql & "  AND [WM_食材設定状況確認].[業態CD]     = TMP.[業態CD] "
    xSql = xSql & "  AND [WM_食材設定状況確認].[仕入先CD]   = TMP.[仕入先CD] "
    xSql = xSql & "  AND [WM_食材設定状況確認].[発注分類CD] = TMP.[発注分類CD] "

	'UPDATE実行
    Call csOutputLogDebug("afUpdateWork_UnitCost_TenpoMaster(kensakuLoad_meisai.asp)", "SQL実行前：時間確認", agblnDebugMode)

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_UnitCost_TenpoMaster(kensakuLoad_meisai.asp)")

    Call csOutputLogDebug("afUpdateWork_UnitCost_TenpoMaster(kensakuLoad_meisai.asp)", "SQL実行後：時間確認", agblnDebugMode)

    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWork_UnitCost_TenpoMaster = True
    Case Else
        afUpdateWork_UnitCost_TenpoMaster = False
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
End Function


    
Function afUpdateWork_UnitCost_TenpoCost()
'************************************************************************
'*  関数名      : Function afUpdateWork_UnitCost_TenpoCost
'*  機能概要    : ワークテーブルの更新（店舗単価）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xDBResult

    afUpdateWork_UnitCost_TenpoCost = False

	Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "UPDATE WM_食材設定状況確認 "
    xSql = xSql & "SET "
    xSql = xSql & "    単価 = TMP.店舗売価 "
    xSql = xSql & "FROM( "
    xSql = xSql & "  SELECT "
    xSql = xSql & "    WM_食材設定状況確認.店舗売価  "
    xSql = xSql & "    , [WM_食材設定状況確認].[企業CD] "
    xSql = xSql & "    , [WM_食材設定状況確認].[店舗CD] "
    xSql = xSql & "    , [WM_食材設定状況確認].[企業食材CD] "
    xSql = xSql & "    , [WM_食材設定状況確認].[業者食材CD] "
    xSql = xSql & "    , [WM_食材設定状況確認].[業態CD] "
    xSql = xSql & "    , [WM_食材設定状況確認].[仕入先CD] "
    xSql = xSql & "    , [WM_食材設定状況確認].[発注分類CD] "
    xSql = xSql & "  FROM WM_食材設定状況確認 WITH (NOLOCK) "
    xSql = xSql & "    LEFT JOIN M_店舗 WITH (NOLOCK) "
    xSql = xSql & "      ON M_店舗.企業CD = WM_食材設定状況確認.企業CD  "
    xSql = xSql & "      AND M_店舗.店舗CD = CASE  "
    xSql = xSql & "        WHEN WM_食材設定状況確認.配送部門CD <> 0  "
    xSql = xSql & "        THEN WM_食材設定状況確認.配送部門CD  "
    xSql = xSql & "        ELSE WM_食材設定状況確認.店舗CD  "
    xSql = xSql & "        END  "
    xSql = xSql & "  WHERE [WM_食材設定状況確認].[SESSIONID]  = ? "
    xSql = xSql & "    AND [WM_食材設定状況確認].[作成日時]   = ? "
    xSql = xSql & "    AND [WM_食材設定状況確認].[サーバー名] = ? "
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	Call xParameterList.AddVarchar(apstrServerName, 20)		'サーバー名, varchar(20)
    xSql = xSql & "    AND M_店舗.FC区分 = 1  "
    xSql = xSql & "    AND WM_食材設定状況確認.半製品区分 = 0 "
    xSql = xSql & ")TMP "
    xSql = xSql & "WHERE [WM_食材設定状況確認].[SESSIONID]  = ? "
    xSql = xSql & "  AND [WM_食材設定状況確認].[作成日時]   = ? "
    xSql = xSql & "  AND [WM_食材設定状況確認].[サーバー名] = ? "
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	Call xParameterList.AddVarchar(apstrServerName, 20)		'サーバー名, varchar(20)
    xSql = xSql & "  AND [WM_食材設定状況確認].[企業CD]     = TMP.[企業CD] "
    xSql = xSql & "  AND [WM_食材設定状況確認].[店舗CD]     = TMP.[店舗CD] "
    xSql = xSql & "  AND [WM_食材設定状況確認].[企業食材CD] = TMP.[企業食材CD] "
    xSql = xSql & "  AND [WM_食材設定状況確認].[業者食材CD] = TMP.[業者食材CD] "
    xSql = xSql & "  AND [WM_食材設定状況確認].[業態CD]     = TMP.[業態CD] "
    xSql = xSql & "  AND [WM_食材設定状況確認].[仕入先CD]   = TMP.[仕入先CD] "
    xSql = xSql & "  AND [WM_食材設定状況確認].[発注分類CD] = TMP.[発注分類CD] "

    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_UnitCost_TenpoCost(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWork_UnitCost_TenpoCost = True
    Case Else
        afUpdateWork_UnitCost_TenpoCost = False
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
End Function

    
Function afUpdateWork_UnitCost_TenpoCost_WithGyotai()
'************************************************************************
'*  関数名      : Function afUpdateWork_UnitCost_TenpoCost_WithGyotai
'*  機能概要    : ワークテーブルの更新（単価、業態検索での更新）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xDBResult

    afUpdateWork_UnitCost_TenpoCost_WithGyotai = False

	Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "UPDATE WM_食材設定状況確認 "
    xSql = xSql & "SET "
    xSql = xSql & "    単価 = TMP.店舗売価 "
    xSql = xSql & "FROM( "
    xSql = xSql & "  SELECT "
    xSql = xSql & "    WM_食材設定状況確認.店舗売価  "
    xSql = xSql & "    , [WM_食材設定状況確認].[企業CD] "
    xSql = xSql & "    , [WM_食材設定状況確認].[店舗CD] "
    xSql = xSql & "    , [WM_食材設定状況確認].[企業食材CD] "
    xSql = xSql & "    , [WM_食材設定状況確認].[業者食材CD] "
    xSql = xSql & "    , [WM_食材設定状況確認].[業態CD] "
    xSql = xSql & "    , [WM_食材設定状況確認].[仕入先CD] "
    xSql = xSql & "    , [WM_食材設定状況確認].[発注分類CD] "
    xSql = xSql & "  FROM WM_食材設定状況確認 WITH (NOLOCK) "
    xSql = xSql & "  WHERE [WM_食材設定状況確認].[SESSIONID]  = ? "
    xSql = xSql & "    AND [WM_食材設定状況確認].[作成日時]   = ? "
    xSql = xSql & "    AND [WM_食材設定状況確認].[サーバー名] = ? "
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	Call xParameterList.AddVarchar(apstrServerName, 20)		'サーバー名, varchar(20)
    xSql = xSql & "    AND WM_食材設定状況確認.半製品区分 = 0 "
    xSql = xSql & ")TMP "
    xSql = xSql & "WHERE [WM_食材設定状況確認].[SESSIONID]  = ? "
    xSql = xSql & "  AND [WM_食材設定状況確認].[作成日時]   = ? "
    xSql = xSql & "  AND [WM_食材設定状況確認].[サーバー名] = ? "
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	Call xParameterList.AddVarchar(apstrServerName, 20)		'サーバー名, varchar(20)
    xSql = xSql & "  AND [WM_食材設定状況確認].[企業CD]     = TMP.[企業CD] "
    xSql = xSql & "  AND [WM_食材設定状況確認].[店舗CD]     = TMP.[店舗CD] "
    xSql = xSql & "  AND [WM_食材設定状況確認].[企業食材CD] = TMP.[企業食材CD] "
    xSql = xSql & "  AND [WM_食材設定状況確認].[業者食材CD] = TMP.[業者食材CD] "
    xSql = xSql & "  AND [WM_食材設定状況確認].[業態CD]     = TMP.[業態CD] "
    xSql = xSql & "  AND [WM_食材設定状況確認].[仕入先CD]   = TMP.[仕入先CD] "
    xSql = xSql & "  AND [WM_食材設定状況確認].[発注分類CD] = TMP.[発注分類CD] "

    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_UnitCost_TenpoCost_WithGyotai(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWork_UnitCost_TenpoCost_WithGyotai = True
    Case Else
        afUpdateWork_UnitCost_TenpoCost_WithGyotai = False
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
End Function

Function afUpdateWork_UnitCost_FurikaeCost()
'************************************************************************
'*  関数名      : Function afUpdateWork_UnitCost_FurikaeCost
'*  機能概要    : ワークテーブルの更新（振替単価）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xDBResult

    afUpdateWork_UnitCost_FurikaeCost = False

	Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "UPDATE WM_食材設定状況確認 "
    xSql = xSql & "SET "
    xSql = xSql & "  単価 = "
    xSql = xSql & "  CASE TMP.振替単価適用区分  "
    xSql = xSql & "    WHEN 0 THEN TMP.単価 * (1 + TMP.振替単価 * 0.01) "
    xSql = xSql & "    WHEN 1 THEN TMP.単価 + TMP.振替単価 "
    xSql = xSql & "    ELSE        TMP.振替単価 "
    xSql = xSql & "  END "
    xSql = xSql & "FROM( "
    xSql = xSql & "  SELECT "
    xSql = xSql & "    WM_食材設定状況確認.単価  "
    xSql = xSql & "    , CASE WHEN M_企業食材.新振替単価開始日 > ? "
    Call xParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
    xSql = xSql & "      THEN  "
    xSql = xSql & "        M_企業食材.振替単価   "
    xSql = xSql & "      ELSE "
    xSql = xSql & "        M_企業食材.新振替単価   "
    xSql = xSql & "      END AS 振替単価 "
    xSql = xSql & "    , CASE WHEN M_企業食材.新振替単価開始日 > ? "
    Call xParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
    xSql = xSql & "      THEN  "
    xSql = xSql & "        M_企業食材.振替単価適用区分   "
    xSql = xSql & "      ELSE "
    xSql = xSql & "        M_企業食材.新振替単価適用区分   "
    xSql = xSql & "      END AS 振替単価適用区分 "
    xSql = xSql & "    , [WM_食材設定状況確認].[企業CD] "
    xSql = xSql & "    , [WM_食材設定状況確認].[店舗CD] "
    xSql = xSql & "    , [WM_食材設定状況確認].[企業食材CD] "
    xSql = xSql & "    , [WM_食材設定状況確認].[業者食材CD] "
    xSql = xSql & "    , [WM_食材設定状況確認].[業態CD] "
    xSql = xSql & "    , [WM_食材設定状況確認].[仕入先CD] "
    xSql = xSql & "    , [WM_食材設定状況確認].[発注分類CD] "
    xSql = xSql & "  FROM WM_食材設定状況確認 WITH (NOLOCK) "
    xSql = xSql & "    INNER JOIN M_企業食材 WITH (NOLOCK) "
    xSql = xSql & "      ON M_企業食材.企業CD = WM_食材設定状況確認.企業CD  "
    xSql = xSql & "      AND M_企業食材.企業食材CD = WM_食材設定状況確認.企業食材CD  "
    xSql = xSql & "      AND WM_食材設定状況確認.企業食材CD <> ''  "
    xSql = xSql & "      AND WM_食材設定状況確認.企業食材CD IS NOT NULL  "
    xSql = xSql & "  WHERE [WM_食材設定状況確認].配送部門CD <> 0 "
    xSql = xSql & "    AND [WM_食材設定状況確認].[SESSIONID]  = ? "
    xSql = xSql & "    AND [WM_食材設定状況確認].[作成日時]   = ? "
    xSql = xSql & "    AND [WM_食材設定状況確認].[サーバー名] = ? "
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	Call xParameterList.AddVarchar(apstrServerName, 20)		'サーバー名, varchar(20)
    xSql = xSql & ")TMP "
    xSql = xSql & "WHERE [WM_食材設定状況確認].[SESSIONID]  = ? "
    xSql = xSql & "  AND [WM_食材設定状況確認].[作成日時]   = ? "
    xSql = xSql & "  AND [WM_食材設定状況確認].[サーバー名] = ? "
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	Call xParameterList.AddVarchar(apstrServerName, 20)		'サーバー名, varchar(20)
    xSql = xSql & "  AND [WM_食材設定状況確認].[企業CD]     = TMP.[企業CD] "
    xSql = xSql & "  AND [WM_食材設定状況確認].[店舗CD]     = TMP.[店舗CD] "
    xSql = xSql & "  AND [WM_食材設定状況確認].[企業食材CD] = TMP.[企業食材CD] "
    xSql = xSql & "  AND [WM_食材設定状況確認].[業者食材CD] = TMP.[業者食材CD] "
    xSql = xSql & "  AND [WM_食材設定状況確認].[業態CD]     = TMP.[業態CD] "
    xSql = xSql & "  AND [WM_食材設定状況確認].[仕入先CD]   = TMP.[仕入先CD] "
    xSql = xSql & "  AND [WM_食材設定状況確認].[発注分類CD] = TMP.[発注分類CD] "

    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_UnitCost_FurikaeCost(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWork_UnitCost_FurikaeCost = True
    Case Else
        afUpdateWork_UnitCost_FurikaeCost = False
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
End Function


Function afUpdateWork_OrderBook()
'************************************************************************
'*  関数名      : Function afUpdateWork_OrderBook
'*  機能概要    : ワークテーブルの更新（オーダーブック登録区分）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xDBResult

    afUpdateWork_OrderBook = False

	Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "UPDATE WM_食材設定状況確認 "
    xSql = xSql & "SET "
    xSql = xSql & "  OB登録 = 1 "
    xSql = xSql & "WHERE [WM_食材設定状況確認].[SESSIONID]  = ? "
    xSql = xSql & "  AND [WM_食材設定状況確認].[作成日時]   = ? "
    xSql = xSql & "  AND [WM_食材設定状況確認].[サーバー名] = ? "
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	Call xParameterList.AddVarchar(apstrServerName, 20)		'サーバー名, varchar(20)
    xSql = xSql & "  AND ( "
    xSql = xSql & "    EXISTS ( "
    xSql = xSql & "      SELECT * FROM M_業態ｵｰﾀﾞﾌﾞｯｸ WITH (NOLOCK) "
    xSql = xSql & "      WHERE "
    xSql = xSql & "        M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD = ? "
    Call xParameterList.AddNumeric(aplngWorkKigyoCd, 8, 0)	'企業CD, numeric(8, 0)
    xSql = xSql & "        AND M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD = WM_食材設定状況確認.業態CD "
    xSql = xSql & "        AND M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD = WM_食材設定状況確認.企業食材CD "
    xSql = xSql & "    ) "
    If aplngKensakuKijunKubun <> P_CON_DISPLAY_GYOTAI_BASE Then
        xSql = xSql & "    OR EXISTS ( "
        xSql = xSql & "      SELECT * FROM M_ｵｰﾀﾞﾌﾞｯｸ WITH (NOLOCK) "
        xSql = xSql & "      WHERE "
        xSql = xSql & "        M_ｵｰﾀﾞﾌﾞｯｸ.企業CD = ? "
        Call xParameterList.AddNumeric(aplngWorkKigyoCd, 8, 0)	'企業CD, numeric(8, 0)
        xSql = xSql & "        AND M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD = WM_食材設定状況確認.店舗CD "
        xSql = xSql & "        AND M_ｵｰﾀﾞﾌﾞｯｸ.食材CD = WM_食材設定状況確認.企業食材CD "
        xSql = xSql & "    ) "
    End If
    xSql = xSql & "  ) "

    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_OrderBook(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWork_OrderBook = True
    Case Else
        afUpdateWork_OrderBook = False
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing

End Function


Function afUpdateWork_RowNumberAndNames()
'************************************************************************
'*  関数名      : Function afUpdateWork_RowNumberAndNames
'*  機能概要    : 画面指定に応じて行番号を更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : TMFK00の同名Functionをもとに作成（表示フラグ、設定単位のみ除外）
'*  更新履歴    : Rev 16.2.8 新規作成 by　八太
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xDBResult
	Dim xSqlOrderGyotai
	Dim xSqlOrderOB
	Dim xSqlOrderOther

	afUpdateWork_RowNumberAndNames = False
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [WM_食材設定状況確認] SET"
	xSql = xSql & "   [行番号]       = TMP.行番号"
	xSql = xSql & " , [配送部門名称] = TMP.店舗名称"
	xSql = xSql & " , [業態名称]     = TMP.業態名称"
	xSql = xSql & " FROM (SELECT"
	xSql = xSql & " [WM_食材設定状況確認].[SESSIONID]"
	xSql = xSql & ",[WM_食材設定状況確認].[作成日時]"
	xSql = xSql & ",[WM_食材設定状況確認].[サーバー名]"
	xSql = xSql & ",[WM_食材設定状況確認].[企業CD]"
	xSql = xSql & ",[WM_食材設定状況確認].[店舗CD]"
	xSql = xSql & ",[WM_食材設定状況確認].[企業食材CD]"
	xSql = xSql & ",[WM_食材設定状況確認].[食材ID]"
	xSql = xSql & ",[WM_食材設定状況確認].[業態CD]"
	xSql = xSql & ",ISNULL([M_店舗].[店舗名称], '') AS 店舗名称 "
	xSql = xSql & ",ISNULL([M_業態].[業態名称], '') AS 業態名称 "
	xSql = xSql & ",[WM_食材設定状況確認].[仕入先CD]"
	xSql = xSql & ",[WM_食材設定状況確認].[発注分類CD]"
	xSql = xSql & ",ROW_NUMBER() OVER "
	xSql = xSql & "(ORDER BY"

    'ソート順の処理
	Select Case True
    Case aplngKensakuKijunKubun = P_CON_DISPLAY_SHOKUZAI_BASE And apstrWkComType = CON_HONBU 
        xSqlOrderGyotai = ""
        xSqlOrderOther  = ""

	    Select Case apintSortOrder
	    Case P_CON_SORT_GYOTAI_TENPO_CD
            xSqlOrderGyotai = ""    '業態CDは重複になるので削除
		    xSqlOrderOther = xSqlOrderOther & " [WM_食材設定状況確認].[業態CD]"
		    xSqlOrderOther = xSqlOrderOther & ",[WM_食材設定状況確認].[店舗CD]"
	    Case P_CON_SORT_CHIKU_TENPO_CD
		    xSqlOrderOther = xSqlOrderOther & " [WM_食材設定状況確認].[地区CD]"
		    xSqlOrderOther = xSqlOrderOther & ",[WM_食材設定状況確認].[店舗CD]"
	    Case P_CON_SORT_TENPO_CD
		    xSqlOrderOther = xSqlOrderOther & " [WM_食材設定状況確認].[店舗CD]"
        Case P_CON_SORT_TENPO_NAME
		    xSqlOrderOther = xSqlOrderOther & " [WM_食材設定状況確認].[店舗名称]"
		    xSqlOrderOther = xSqlOrderOther & ",[WM_食材設定状況確認].[店舗CD]"
        Case P_CON_SORT_SHIIRESAKI_NAME
		    xSqlOrderOther = xSqlOrderOther & " [WM_食材設定状況確認].[仕入先名称]"
		    xSqlOrderOther = xSqlOrderOther & ",[WM_食材設定状況確認].[店舗CD]"
        Case Else
		    xSqlOrderOther = xSqlOrderOther & " [WM_食材設定状況確認].[店舗CD]"
        End Select
        xSql = xSql & xSqlOrderGyotai & xSqlOrderOther

    Case aplngKensakuKijunKubun <> P_CON_DISPLAY_SHOKUZAI_BASE And apstrWkComType = CON_HONBU 
        xSqlOrderOB    = ""
        xSqlOrderOther = ""
        '業態タブ、店舗タブでは「全業態、全店舗」がありうるので、ソートキーはそれぞれ業態CD、店舗CDが最優先
        If aplngKensakuKijunKubun = P_CON_DISPLAY_GYOTAI_BASE Then
            xSqlOrderGyotai = " [WM_食材設定状況確認].[業態CD], "
        Else
            xSqlOrderGyotai = " [WM_食材設定状況確認].[店舗CD], "
        End If
        If aplngOutputCondition = P_CON_OUTPUT_CONDITION_OB_AND_SHOKUZAI Or _
            apintSortOrder = P_CON_SORT_OB_PRIORITY Then
		    xSqlOrderOB = xSqlOrderOB & " [WM_食材設定状況確認].[発注分類CD], "
        End If
	    Select Case apintSortOrder
        Case P_CON_SORT_SHOKUZAI_CD
		    xSqlOrderOther = xSqlOrderOther & " [WM_食材設定状況確認].[企業食材CD]"
        Case P_CON_SORT_SHOKUZAI_NAME
		    xSqlOrderOther = xSqlOrderOther & " [WM_食材設定状況確認].[食材名称]"
		    xSqlOrderOther = xSqlOrderOther & ",[WM_食材設定状況確認].[企業食材CD]"
        Case P_CON_SORT_DAI_CHU_SHOKUZAI_CD
		    xSqlOrderOther = xSqlOrderOther & " [WM_食材設定状況確認].[大分類CD]"
		    xSqlOrderOther = xSqlOrderOther & ",[WM_食材設定状況確認].[中分類CD]"
		    xSqlOrderOther = xSqlOrderOther & ",[WM_食材設定状況確認].[企業食材CD]"
        Case P_CON_SORT_SHIIRESAKI_NAME
		    xSqlOrderOther = xSqlOrderOther & " [WM_食材設定状況確認].[仕入先名称]"
		    xSqlOrderOther = xSqlOrderOther & ",[WM_食材設定状況確認].[企業食材CD]"
        Case P_CON_SORT_OB_PRIORITY
            xSqlOrderOB = ""    '発注分類CDは重複になるので削除
		    xSqlOrderOther = xSqlOrderOther & " [WM_食材設定状況確認].[発注分類CD]"
		    xSqlOrderOther = xSqlOrderOther & ",[WM_食材設定状況確認].[優先順位]"
		    xSqlOrderOther = xSqlOrderOther & ",[WM_食材設定状況確認].[企業食材CD]"
        Case Else
		    xSqlOrderOther = xSqlOrderOther & " [WM_食材設定状況確認].[企業食材CD]"
        End Select
        xSql = xSql & xSqlOrderGyotai & xSqlOrderOB & xSqlOrderOther

    Case aplngKensakuKijunKubun = P_CON_DISPLAY_SHOKUZAI_BASE And apstrWkComType = CON_SIIRE 
        xSqlOrderGyotai = ""
        xSqlOrderOther  = ""
	    Select Case apintSortOrder
        Case P_CON_SORT_EIGYOSHO_TENPO_CD
		    xSqlOrderOther = xSqlOrderOther & " [WM_食材設定状況確認].[営業所CD]"
		    xSqlOrderOther = xSqlOrderOther & ",[WM_食材設定状況確認].[店舗CD]"
	    Case P_CON_SORT_GYOTAI_TENPO_CD
            xSqlOrderGyotai = ""    '業態CDは重複になるので削除
		    xSqlOrderOther = xSqlOrderOther & " [WM_食材設定状況確認].[業態CD]"
		    xSqlOrderOther = xSqlOrderOther & ",[WM_食材設定状況確認].[店舗CD]"
	    Case P_CON_SORT_CHIKU_TENPO_CD
		    xSqlOrderOther = xSqlOrderOther & " [WM_食材設定状況確認].[地区CD]"
		    xSqlOrderOther = xSqlOrderOther & ",[WM_食材設定状況確認].[店舗CD]"
	    Case P_CON_SORT_TENPO_CD
		    xSqlOrderOther = xSqlOrderOther & " [WM_食材設定状況確認].[店舗CD]"
        Case Else
		    xSqlOrderOther = xSqlOrderOther & " [WM_食材設定状況確認].[営業所CD]"
		    xSqlOrderOther = xSqlOrderOther & ",[WM_食材設定状況確認].[店舗CD]"
        End Select
        xSql = xSql & xSqlOrderGyotai & xSqlOrderOther

    Case aplngKensakuKijunKubun <> P_CON_DISPLAY_SHOKUZAI_BASE And apstrWkComType = CON_SIIRE 
        xSqlOrderOB    = ""
        xSqlOrderOther = ""
        '業態タブ、店舗タブでは「全業態、全店舗」がありうるので、ソートキーはそれぞれ業態CD、店舗CDが最優先
        If aplngKensakuKijunKubun = P_CON_DISPLAY_GYOTAI_BASE Then
            xSqlOrderGyotai = " [WM_食材設定状況確認].[業態CD], "
        Else
            xSqlOrderGyotai = " [WM_食材設定状況確認].[店舗CD], "
        End If
        If aplngOutputCondition = P_CON_OUTPUT_CONDITION_OB_AND_SHOKUZAI Or _
            apintSortOrder = P_CON_SORT_OB_PRIORITY Then
		    xSqlOrderOB = xSqlOrderOB & " [WM_食材設定状況確認].[発注分類CD], "
        End If
	    Select Case apintSortOrder
        Case P_CON_SORT_SHOKUZAI_CD
		    xSqlOrderOther = xSqlOrderOther & " [WM_食材設定状況確認].[企業食材CD]"
        Case P_CON_SORT_SHOKUZAI_NAME
		    xSqlOrderOther = xSqlOrderOther & " [WM_食材設定状況確認].[食材名称]"
		    xSqlOrderOther = xSqlOrderOther & ",[WM_食材設定状況確認].[企業食材CD]"
        Case P_CON_SORT_UPDATE_DATE
		    xSqlOrderOther = xSqlOrderOther & " [WM_食材設定状況確認].[更新日]"
		    xSqlOrderOther = xSqlOrderOther & ",[WM_食材設定状況確認].[企業食材CD]"
        Case Else
		    xSqlOrderOther = xSqlOrderOther & " [WM_食材設定状況確認].[企業食材CD]"
        End Select
        xSql = xSql & xSqlOrderGyotai & xSqlOrderOB & xSqlOrderOther

    End Select

	xSql = xSql & ") AS 行番号"
	xSql = xSql & " FROM [WM_食材設定状況確認] WITH (NOLOCK) "
	xSql = xSql & " LEFT JOIN [M_店舗] WITH (NOLOCK) "
	xSql = xSql & "   ON [M_店舗].[企業CD] = [WM_食材設定状況確認].[企業CD] "
	xSql = xSql & "  AND [M_店舗].[店舗CD] = [WM_食材設定状況確認].[配送部門CD] "
	xSql = xSql & " LEFT JOIN [M_業態] WITH (NOLOCK) "
	xSql = xSql & "   ON [M_業態].[企業CD] = [WM_食材設定状況確認].[企業CD] "
	xSql = xSql & "  AND [M_業態].[業態CD] = [WM_食材設定状況確認].[業態CD] "

	xSql = xSql & " WHERE [WM_食材設定状況確認].[SESSIONID] = ?"
	xSql = xSql & " AND [WM_食材設定状況確認].[作成日時] = ?"
	xSql = xSql & " AND [WM_食材設定状況確認].[サーバー名] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	Call xParameterList.AddVarchar(apstrServerName, 20)		'サーバー名, varchar(20)
	xSql = xSql & ") AS TMP"
	xSql = xSql & " WHERE TMP.[SESSIONID] = [WM_食材設定状況確認].[SESSIONID]"
	xSql = xSql & " AND TMP.[作成日時] = [WM_食材設定状況確認].[作成日時]"
	xSql = xSql & " AND TMP.[サーバー名] = [WM_食材設定状況確認].[サーバー名]"
	xSql = xSql & " AND TMP.[企業CD] = [WM_食材設定状況確認].[企業CD]"
	xSql = xSql & " AND TMP.[店舗CD] = [WM_食材設定状況確認].[店舗CD]"
	xSql = xSql & " AND TMP.[企業食材CD] = [WM_食材設定状況確認].[企業食材CD]"
	xSql = xSql & " AND TMP.[食材ID] = [WM_食材設定状況確認].[食材ID]"
	xSql = xSql & " AND TMP.[業態CD] = [WM_食材設定状況確認].[業態CD]"
	xSql = xSql & " AND TMP.[仕入先CD] = [WM_食材設定状況確認].[仕入先CD]"
	xSql = xSql & " AND TMP.[発注分類CD] = [WM_食材設定状況確認].[発注分類CD]"

	'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_RowNumberAndNames(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWork_RowNumberAndNames = True
    Case Else
        afUpdateWork_RowNumberAndNames = False
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing

End Function


Function afGetWorkDataCount_ForCSV()
'************************************************************************
'*  関数名      : Function afGetWorkDataCount_ForCSV
'*  機能概要    : 明細表示用データを取得（CSVDL用）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetWorkDataCount_ForCSV = False
    
    Set xParameterList = New ParameterList
    'SQL文(件数取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " TOP 1 企業CD "
    xSql = xSql & " FROM [WM_食材設定状況確認] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ? "
    xSql = xSql & " AND [行番号] > 0"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
	Call xParameterList.AddVarchar(apstrServerName, 20)		'サーバー名, varchar(20)

    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetWorkDataCount_ForCSV(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        '正常（処理続行）
    Case SQL_DATA_NONE
        'データ無し（終了）
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    afGetWorkDataCount_ForCSV = True
    Set xParameterList = Nothing

End Function

Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'*              : Rev 18.10.16 No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
    Dim xlngRecordFrom              '検索行番号開始
    Dim xlngRecordTo                '検索行番号開始
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetWorkDataList = False
    
    xlngRecordFrom = aplngDisplayCount * (aplngCurrentPage - 1) + 1
    xlngRecordTo   = aplngDisplayCount * aplngCurrentPage
    
    Set xParameterList = New ParameterList
    'SQL文(件数取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " COUNT(*) AS 件数"
    xSql = xSql & " FROM [WM_食材設定状況確認] WITH(NOLOCK)"
    xSql = xSql & "  LEFT  JOIN [MT_店舗選択表示] WITH (NOLOCK) "
    xSql = xSql & "    ON  [WM_食材設定状況確認].[企業CD] = [MT_店舗選択表示].[表示企業CD] "
    xSql = xSql & "    AND [WM_食材設定状況確認].[店舗CD] = [MT_店舗選択表示].[表示店舗CD] "
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ? "
    xSql = xSql & " AND [行番号] > 0"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
	Call xParameterList.AddVarchar(apstrServerName, 20)		'サーバー名, varchar(20)

    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        aplngDataCount = CLng(xDBResult.FirstData)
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
    xParameterList.Clear()
    
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "   [WM_食材設定状況確認].[企業CD] "
    xSql = xSql & "  ,[WM_食材設定状況確認].[店舗CD] "
    xSql = xSql & "  ,[WM_食材設定状況確認].[企業食材CD] "
    xSql = xSql & "  ,[WM_食材設定状況確認].[業者食材CD] "
    xSql = xSql & "  ,[WM_食材設定状況確認].[業態CD] "
    xSql = xSql & "  ,[WM_食材設定状況確認].[地区CD] "
    xSql = xSql & "  ,[WM_食材設定状況確認].[食材ID] "
    xSql = xSql & "  ,[WM_食材設定状況確認].[店舗名称] "
    xSql = xSql & "  ,[WM_食材設定状況確認].[食材名称] "
    xSql = xSql & "  ,[WM_食材設定状況確認].[業態名称] "
    xSql = xSql & "  ,[WM_食材設定状況確認].[半製品区分] "
    xSql = xSql & "  ,[WM_食材設定状況確認].[承認ステータス] "
    xSql = xSql & "  ,[WM_食材設定状況確認].[単価] "
    xSql = xSql & "  ,[WM_食材設定状況確認].[本部売価] "
    xSql = xSql & "  ,[WM_食材設定状況確認].[店舗売価] "
    xSql = xSql & "  ,[WM_食材設定状況確認].[単価単位] "
    xSql = xSql & "  ,[WM_食材設定状況確認].[発注単位] "
    xSql = xSql & "  ,[WM_食材設定状況確認].[発注入数] "
    xSql = xSql & "  ,[WM_食材設定状況確認].[発注単価] "
    xSql = xSql & "  ,[WM_食材設定状況確認].[仕入先CD] "
    xSql = xSql & "  ,[WM_食材設定状況確認].[仕入先名称] "
    xSql = xSql & "  ,[WM_食材設定状況確認].[配送部門CD] "
    xSql = xSql & "  ,[WM_食材設定状況確認].[配送部門名称] "
    xSql = xSql & "  ,[WM_食材設定状況確認].[営業所CD] "
    xSql = xSql & "  ,[WM_食材設定状況確認].[営業所名称] "
    xSql = xSql & "  ,[WM_食材設定状況確認].[店舗仕入先選択存在ﾌﾗｸﾞ] "
    xSql = xSql & "  ,[WM_食材設定状況確認].[業態不使用ﾌﾗｸﾞ] "
    xSql = xSql & "  ,[WM_食材設定状況確認].[店舗不使用ﾌﾗｸﾞ] "
    xSql = xSql & "  ,[WM_食材設定状況確認].[仕入先取引終了日] "
    xSql = xSql & "  ,[WM_食材設定状況確認].[取扱開始日] "
    xSql = xSql & "  ,[WM_食材設定状況確認].[取扱終了日_食材ﾏｽﾀ] "
    xSql = xSql & "  ,[WM_食材設定状況確認].[取扱終了日_発注仕入] "
    xSql = xSql & "  ,[WM_食材設定状況確認].[取扱終了日_在庫] "
    xSql = xSql & "  ,[WM_食材設定状況確認].[店舗終了日ﾌﾗｸﾞ_発注] "
    xSql = xSql & "  ,[WM_食材設定状況確認].[店舗終了日ﾌﾗｸﾞ_在庫] "
    xSql = xSql & "  ,[WM_食材設定状況確認].[OB登録] "
    xSql = xSql & "  ,[WM_食材設定状況確認].[発注分類CD] "
    xSql = xSql & "  ,[WM_食材設定状況確認].[発注分類名称] "
    xSql = xSql & "  ,[WM_食材設定状況確認].[企業食材マスタ関連付けﾌﾗｸﾞ] "
    xSql = xSql & "  ,[WM_食材設定状況確認].[大分類CD] "
    xSql = xSql & "  ,[WM_食材設定状況確認].[中分類CD] "
    xSql = xSql & "  ,[WM_食材設定状況確認].[更新日] "
    xSql = xSql & "  ,[WM_食材設定状況確認].[行番号] "
    xSql = xSql & "  ,CASE WHEN [M_企業仕入先].[店舗毎単価使用区分] = 1"
    xSql = xSql & "   AND [M_業者企業食材_店舗毎].[適用開始日] <= ? AND ? <= [M_業者企業食材_店舗毎].[適用終了日]"
    xSql = xSql & "   THEN 1 ELSE 0 END AS 店舗毎単価フラグ"
    Call xParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
    Call xParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
    If apstrWkComType = CON_HONBU Then
        xSql = xSql & "  ,[MT_店舗選択表示].[表示順] "
        xSql = xSql & "FROM [WM_食材設定状況確認] WITH (NOLOCK) "
        xSql = xSql & "  LEFT  JOIN [MT_店舗選択表示] WITH (NOLOCK) "
        xSql = xSql & "    ON  [WM_食材設定状況確認].[企業CD] = [MT_店舗選択表示].[表示企業CD] "
        xSql = xSql & "    AND [WM_食材設定状況確認].[店舗CD] = [MT_店舗選択表示].[表示店舗CD] "
    Else
        xSql = xSql & "  ,[WM_食材設定状況確認].[店舗CD] "
        xSql = xSql & "  ,[M_業者企業食材].[業者食材名称] "
        xSql = xSql & "FROM [WM_食材設定状況確認] WITH (NOLOCK) "
        xSql = xSql & "LEFT JOIN [M_業者企業食材] WITH(NOLOCK) "
        xSql = xSql & "  ON [M_業者企業食材].[食材ID] = [WM_食材設定状況確認].[食材ID] "
    End If
    xSql = xSql & " LEFT JOIN [M_企業仕入先]"
    xSql = xSql & " ON [M_企業仕入先].[企業CD] = [WM_食材設定状況確認].[企業CD]"
    xSql = xSql & " AND [M_企業仕入先].[仕入先CD] = [WM_食材設定状況確認].[仕入先CD]"
    xSql = xSql & " LEFT JOIN [M_業者企業食材_店舗毎]"
    xSql = xSql & " ON [M_業者企業食材_店舗毎].[食材ID] = [WM_食材設定状況確認].[食材ID]"
    xSql = xSql & " AND [M_業者企業食材_店舗毎].[店舗CD] = [WM_食材設定状況確認].[店舗CD]"
    xSql = xSql & " WHERE [WM_食材設定状況確認].[SESSIONID] = ?"
    xSql = xSql & " AND [WM_食材設定状況確認].[作成日時] = ?"
    xSql = xSql & " AND [WM_食材設定状況確認].[サーバー名] = ? "
    xSql = xSql & " AND [WM_食材設定状況確認].[行番号] BETWEEN ? AND ?"
    xSql = xSql & " ORDER BY [WM_食材設定状況確認].[行番号]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
	Call xParameterList.AddVarchar(apstrServerName, 20)		'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(xlngRecordFrom, 6, 0)    '行番号, numeric(6, 0)
    Call xParameterList.AddNumeric(xlngRecordTo, 6, 0)      '行番号, numeric(6, 0)
    
    Set apMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_meisai.asp)")
    Select Case apMeisaiDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apMeisaiDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetWorkDataList = True
    
End Function


Function afGetKensakuJyokenData()
'************************************************************************
'*  関数名      : afGetKensakuJyokenData
'*  機能概要    : 検索条件表示に必要なデータを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xDBResult
    Dim xlngWorkKigyoCd
	
	afGetKensakuJyokenData = False
	
	Set xParameterList = New ParameterList

	'SQL文
	xSql = ""
	xSql = xSql & "SELECT TOP 1 "
	xSql = xSql & "  M_企業.企業CD "
	xSql = xSql & "  , M_企業.企業名称 "
	xSql = xSql & "  , M_企業.企業略称 "
	xSql = xSql & "FROM M_企業 WITH(NOLOCK) "
	xSql = xSql & "WHERE M_企業.企業CD = ? "
    Call xParameterList.AddNumeric(aplngWorkKigyoCd, 8, 0)			'企業CD, numeric(8, 0)
            
    Set apKensakuJyokenInfo = cfSelectArrayData(xSql, xParameterList, "afGetKensakuJyokenData(kensakuLoad_meisai.asp)")
    Select Case apKensakuJyokenInfo.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If apKensakuJyokenInfo.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

	afGetKensakuJyokenData = True
    
End Function

Function afGetPerTenpoTankaUsing()
'************************************************************************
'*  関数名      : Function afGetPerTenpoTankaUsing
'*  機能概要    : 店舗毎単価の使用有無を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 22.6.8   V2A9-488 トーホー様買掛システム（1次フェーズ）店舗毎単価対応 by 廣瀬
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetPerTenpoTankaUsing = False
    
    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "  SUM(CASE WHEN [M_企業仕入先].[店舗毎単価使用区分] = 1 THEN 1 ELSE 0 END) "
    xSql = xSql & "FROM [M_企業仕入先]"
    If apstrWkComType = CON_HONBU Then
        xSql = xSql & " WHERE [M_企業仕入先].[企業CD] = ?"
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)  '企業CD, numeric(8, 0)
    Else
        xSql = xSql & " WHERE [M_企業仕入先].[仕入先CD] = ?"
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)  '仕入先CD, numeric(8, 0)
    End If
    
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetPerTenpoTankaUsing(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        apPerTenpoTankaUsing = xDBResult.RecordTbl(0, 0) > 0
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetPerTenpoTankaUsing = True
    
End Function

Function afGetIsPerTenpoTanka(byVal vIdx)
'************************************************************************
'*  関数名      : Function afGetIsPerTenpoTanka
'*  機能概要    : asMeisaiDBResultの指定したデータが店舗毎単価であるか取得
'*  引数        : byVal vIdx：asMeisaiDBResultのインデックス
'*  戻り値      : True:店舗毎単価である、False:店舗毎単価でない
'*  備考        :
'*  更新履歴    : Rev 22.6.22   V2A9-488 トーホー様買掛システム（1次フェーズ）店舗毎単価対応 by 廣瀬
'************************************************************************
    afGetIsPerTenpoTanka = apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_PER_TENPO_TANKA_FLAG, vIdx) and cLng(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_HAISO_BUMON_CD, vIdx)) = 0
End Function

Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
    If apstrSourceId = "" Then
        '検索ボタン押下時
%>
        <div class="clearfix">
        </div>
        <% Call asCreateHtml_MeisaiSearch_Result() %>
        <%
    Else
        'ページ遷移時
        Call asCreateHtml_MeisaiSearch_Result()
    End If
End Sub

Sub asCreateHtml_MeisaiSearch_Result()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Result()
'*  機能概要    : 検索処理結果HTMLを出力する(検索条件部以外)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
    Dim xMaxPage            '総ページ数
	Dim xStyleBtnPrev		'前ページボタン表示スタイル
	Dim xStyleBtnNext		'次ページボタン表示スタイル
    Dim xIdx
    Dim xstrMeisaiWidth

    xstrMeisaiWidth = "1200px"      '1280pxの画面に入るのはだいたいこれくらいのサイズのテーブル

	' 総ページ数
	xMaxPage = (aplngDataCount + aplngDisplayCount - 1) \ aplngDisplayCount
	xStyleBtnPrev = "display:none;"
	xStyleBtnNext = "display:none;"
	If aplngCurrentPage > 1 Then
		xStyleBtnPrev = "display:inline;"
	End If
	If apMeisaiDBResult.RecordCnt > 0 And aplngCurrentPage < xMaxPage Then
		xStyleBtnNext = "display:inline;"
	End If
Response.Clear()
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"
%>
    <% '●検索条件表示部'
    Call asCreateHtmlKensakuJyoken()
    %>
<div id="divPageButtons" style="margin-top:5px;">
    <% '●ページネーション制御部' %>
	<table style="margin-left:20px">
	<tr>
		<td width="45px">
			<img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV2) %>" id="imgPagePrev2_MeisaiSearch" class="img_button" style="<% cwStr(xStyleBtnPrev) %>" alt="先頭ページに戻る" title="先頭ページに戻る"
			 onclick="asReDisplay_MeisaiSearch(this);" />
		</td>
		<td width="45px">
			<img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV) %>" id="imgPagePrev_MeisaiSearch" class="img_button" style="<% cwStr(xStyleBtnPrev) %>" alt="前ページに戻る" title="前ページに戻る"
			 onclick="asReDisplay_MeisaiSearch(this);" />
		</td>
		<td width="140px" class="cell_right">
			<select id="lngCurrentPage" class="selNum4" onchange="asReDisplay_MeisaiSearch(this);">
			<% If apMeisaiDBResult.RecordCnt > 0 Then %>
			<%	For xIdx = 1 To xMaxPage %>
				<option value="<% cwStr(xIdx) %>" <% cwStr(cfCompareToSelected(xIdx, aplngCurrentPage)) %>><% cwStr(xIdx) %></option>
			<%	Next %>
			<% Else %>
				<option value="0" selected>0</option>
			<% End If %>
			</select>
			/<% cwStr(xMaxPage) %>ページ
		</td>
		<td width="60px" class="cell_left">
			（<% cwStr(aplngDataCount) %>件）
		</td>
		<td width="45px">
			<img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT) %>" id="imgPageNext_MeisaiSearch" class="img_button" style="<% cwStr(xStyleBtnNext) %>" alt="次ページに進む" title="次ページに進む"
			 onclick="asReDisplay_MeisaiSearch(this);" />
		</td>
		<td width="45px">
			<img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT2) %>" id="imgPageNext2_MeisaiSearch" class="img_button" style="<% cwStr(xStyleBtnNext) %>" alt="最終ページに進む" title="最終ページに進む"
			 onclick="asReDisplay_MeisaiSearch(this);" />
		</td>
		<td width="140px" class="cell_right" style="padding-right: 10px">
			表示件数
			<select id="lngMeisaiDisplayCount" onchange="asReDisplay_MeisaiSearch(this);">
			<% For xIdx = 0 To UBound(aparrMaxCount) %>
				<option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(aplngDisplayCount, aparrMaxCount(xIdx))) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
			<% Next %>
			</select>
			件
		</td>
		<td width="*">
		</td>
	</tr>
	</table>
</div>

<div id="divColorExplanation">
    <table class="tbl_radius tbl_shadow" >
        <tr>
            <td class="cell_size cell_field_gray" style="width:20px;">
                
            </td>
            <td class="cell_size" style="width:250px" >
                ：<% cwStr(apdateKijunDate) %>（<% cwStr(weekdayname(weekday(apdateKijunDate),true)) %>）時点で利用不可
            </td>
            <td class="cell_size cell_highlight_red" style="width:20px">
                
            </td>
            <td class="cell_size" style="width:400px;">
                ：<% cwStr(apdateKijunDate) %>（<% cwStr(weekdayname(weekday(apdateKijunDate),true)) %>）時点で利用できない原因となる設定
            </td>
            <% If aplngKensakuKijunKubun <> P_CON_DISPLAY_GYOTAI_BASE AND apPerTenpoTankaUsing Then %>
                <td class="cell_size" style="width:400px;">
                    ※店舗毎単価が反映された単価
                </td>
            <% End If %>
        </tr>
    </table>

</div>

<div id="divResult_MeisaiSearch">
	<table class="tbl_radius tbl_shadow tbl_border" style="width:<% cwStr(xstrMeisaiWidth) %>;">
	<%
    '●検索結果の表示明細部
    Select Case aplngKensakuKijunKubun
        Case P_CON_DISPLAY_SHOKUZAI_BASE
        	Call asCreateHtml_MeisaiSearch_TableHeader_Shokuzai()
            Call asCreateHtml_MeisaiSearch_TableField_Shokuzai()
        Case P_CON_DISPLAY_GYOTAI_BASE
        	Call asCreateHtml_MeisaiSearch_TableHeader_Gyotai()
            Call asCreateHtml_MeisaiSearch_TableField_Gyotai()
        Case P_CON_DISPLAY_TENPO_BASE
        	Call asCreateHtml_MeisaiSearch_TableHeader_Tenpo()
            Call asCreateHtml_MeisaiSearch_TableField_Tenpo()
    End Select

	%>
	</table>
</div>
<input type="hidden" id="hidMeisaiSearchResult"	value="0" />
<input type="hidden" id="strWorkCreateDate"		value="<% cwStr(apstrWorkCreateDate) %>" />
<input type="hidden" id="lngRecordCnt"			value="<% cwStr(apMeisaiDBResult.RecordCnt) %>" />
<input type="hidden" id="hidCurrentPage"		value="<% cwStr(aplngCurrentPage) %>" />
<input type="hidden" id="hidMaxPage"			value="<% cwStr(xMaxPage) %>" />
<input type="hidden" id="strSourceId" />

<input type="hidden" id="hidKijunDate"			value="<% cwStr(apdateKijunDate) %>" />
<input type="hidden" id="hidEnabledZaiko" 		value="<% cwStr(cfIIf(apblnEnabledZaiko, 1, 0)) %>">
<input type="hidden" id="hidKigyoShokuzaiCd" 	value="<% cwStr(apstrKigyoShokuzaiCd) %>">
<input type="hidden" id="hidSortOrder" 			value="<% cwStr(apintSortOrder) %>">
<input type="hidden" id="hidKigyoCd" 			value="<% cwStr(aplngKigyoCd) %>">
<input type="hidden" id="hidReuseGyotaiCd" 		value="<% cwStr(aplngGyotaiCd) %>">
<input type="hidden" id="hidReuseTenpoCd" 		value="<% cwStr(aplngTenpoCd) %>">
<input type="hidden" id="hidOutputCondition"    value="<% cwStr(aplngOutputCondition) %>">
<input type="hidden" id="hidSiyoShokuzaiKubun_work"       value="<% cwStr(aplngSiyoShokuzaiKubunValue) %>">
<input type="hidden" id="hidGyotaiEndSiyoKubun_work"      value="<% cwStr(aplngGyotaiEndSiyoKubunValue) %>">
<input type="hidden" id="hidKensakuKijunKubun_work"       value="<% cwStr(aplngKensakuKijunKubun) %>">

<%
End Sub


Sub asCreateHtmlKensakuJyoken()
'************************************************************************
'*  関数名      : Sub asCreateHtmlKensakuJyoken()
'*  機能概要    : 検索条件表示の作成（振り分け）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
    
    Select Case True
    Case aplngKensakuKijunKubun = P_CON_DISPLAY_SHOKUZAI_BASE And apstrWkComType = CON_HONBU, _
         aplngKensakuKijunKubun = P_CON_DISPLAY_SHOKUZAI_BASE And apstrWkComType = CON_SIIRE, _
         aplngKensakuKijunKubun = P_CON_DISPLAY_GYOTAI_BASE And apstrWkComType = CON_SIIRE, _
         aplngKensakuKijunKubun = P_CON_DISPLAY_TENPO_BASE And apstrWkComType = CON_SIIRE
        %>
        <div class="divKensakuJyoken" style="margin-top:5px;width:650px">
        <%
        Select Case True
        Case aplngKensakuKijunKubun = P_CON_DISPLAY_SHOKUZAI_BASE And apstrWkComType = CON_HONBU
            '食材表示（食材検索＋本部ログイン）
            Call asCreateHtmlKensakuJyoken_Shokuzai()
        Case aplngKensakuKijunKubun = P_CON_DISPLAY_SHOKUZAI_BASE And apstrWkComType = CON_SIIRE
            '企業＋食材表示（食材検索＋仕入先ログイン）
            Call asCreateHtmlKensakuJyoken_KigyoAndShokuzai()
        Case aplngKensakuKijunKubun = P_CON_DISPLAY_GYOTAI_BASE And apstrWkComType = CON_SIIRE, _
                aplngKensakuKijunKubun = P_CON_DISPLAY_TENPO_BASE And apstrWkComType = CON_SIIRE
            '企業表示（業態、店舗検索＋仕入先ログイン）
            Call asCreateHtmlKensakuJyoken_Kigyo()
        End Select
        %>
        </div>
        <%
    Case Else
        '出力なし（divタグもなし）
    End Select

End Sub


Sub asCreateHtmlKensakuJyoken_Shokuzai()
'************************************************************************
'*  関数名      : Sub asCreateHtmlKensakuJyoken_Shokuzai()
'*  機能概要    : 検索条件表示（食材）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by　八太
'*              : Rev 20.10.14 【保守対応】No.195 食材名称が正常に表示されない（食材使用可否・取扱終了設定） by 松尾
'************************************************************************
    Dim xstrOutputShokuzaiName
    Dim xstrShokuzaiCd
    Dim xstrShokuzaiName

    xstrShokuzaiCd = ""
    xstrShokuzaiName = ""
    If apstrWkComType = CON_HONBU Then
        xstrShokuzaiCd   = cStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_KIGYO_SHOKUZAI_CD, 0))
    Else
        xstrShokuzaiCd   = cStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOSHA_SHOKUZAI_CD, 0))
    End If
    xstrShokuzaiName = cStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_SYOKUZAI_NAME, 0))
    
    If xstrShokuzaiCd = "" Then
        xstrShokuzaiCd = "（未設定）"
    Else
        xstrShokuzaiCd = "（" & xstrShokuzaiCd & "）"
    End If
    If xstrShokuzaiName = "" And xstrShokuzaiCd <> "（未設定）" Then
        xstrShokuzaiName = "（未設定）"
    End If
    xstrOutputShokuzaiName = xstrShokuzaiCd & xstrShokuzaiName
%>
    <table>
        <tr>
            <td>食材名</td>
            <td>：</td>
            <td><span id="idKigyoShokuzaiLabel_Jyoken"><% cwStr(xstrOutputShokuzaiName) %></span><span id="idGyoshaShokuzaiLabel_Jyoken"></span></td>
        </tr>
    </table>
<%
End Sub


Sub asCreateHtmlKensakuJyoken_KigyoAndShokuzai()
'************************************************************************
'*  関数名      : Sub asCreateHtmlKensakuJyoken_KigyoAndShokuzai()
'*  機能概要    : 検索条件表示（企業＋食材）
'*  引数        : 無し
'*  備考        : 食材はステータスも同時表示
'*  更新履歴    : Rev 16.2.8 新規作成 by　八太
'*              : Rev 18.10.16 No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'*              : Rev 20.10.14 【保守対応】No.195 食材名称が正常に表示されない（食材使用可否・取扱終了設定） by 松尾
'************************************************************************
    Dim xstrOutputKigyoName
    Dim xstrOutputShokuzaiName
    Dim xstrOutputGyoshaShokuzaiName
    Dim xstrOutputShokuzaiStatus

    xstrOutputKigyoName = "（" & apKensakuJyokenInfo.RecordTbl(P_CON_JYOKEN_KIGYO_CD, 0) & "）" & apKensakuJyokenInfo.RecordTbl(P_CON_JYOKEN_KIGYO_NAME, 0)

    Dim xstrShokuzaiCd
    Dim xstrShokuzaiName
    Dim xstrGyoshaShokuzaiCd
    Dim xstrGyoshaShokuzaiName

    xstrShokuzaiCd = ""
    xstrShokuzaiName = ""
    xstrGyoshaShokuzaiCd = ""
    xstrGyoshaShokuzaiName = ""
    xstrShokuzaiCd   = cStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_KIGYO_SHOKUZAI_CD, 0))
    xstrShokuzaiName = cStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_SYOKUZAI_NAME, 0))
    xstrGyoshaShokuzaiCd   = cStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOSHA_SHOKUZAI_CD, 0))
    xstrGyoshaShokuzaiName = cStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOSHA_SHOKUZAI_NAME, 0))
    
    If xstrShokuzaiCd = "" Then
        xstrShokuzaiCd = "（未設定）"
    Else
        xstrShokuzaiCd = "（" & xstrShokuzaiCd & "）"
    End If
    If xstrShokuzaiName = "" And xstrShokuzaiCd <> "（未設定）" Then
        xstrShokuzaiName = "（未設定）"
    End If
    If xstrGyoshaShokuzaiCd = "" Then
        xstrGyoshaShokuzaiCd = "（未設定）"
    Else
        xstrGyoshaShokuzaiCd = "（" & xstrGyoshaShokuzaiCd & "）"
    End If
    If xstrGyoshaShokuzaiName = "" And xstrGyoshaShokuzaiCd <> "（未設定）" Then
        xstrGyoshaShokuzaiName = "（未設定）"
    End If
    xstrOutputShokuzaiName = xstrShokuzaiCd & xstrShokuzaiName
    xstrOutputGyoshaShokuzaiName = xstrGyoshaShokuzaiCd & xstrGyoshaShokuzaiName

    xstrOutputShokuzaiStatus = "　　　【" & aparrApproveStatusNameJyoken(cLng(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_APPROVE_STATUS, 0))) & "】"

%>
    <table>
        <tr>
            <td>企業名</td>
            <td>：</td>
            <td><% cwStr(xstrOutputKigyoName) %></td>
        </tr>
        <tr>
            <td>食材名[企業]</td>
            <td>：</td>
            <td><span id="idKigyoShokuzaiLabel_Jyoken"><% cwStr(xstrOutputShokuzaiName) %></span></td>
        </tr>
        <tr>
            <td><span style="visibility:hidden;">食材名</span>[仕入先]</td>
            <td>：</td>
            <td><span id="idGyoshaShokuzaiLabel_Jyoken"><% cwStr(xstrOutputGyoshaShokuzaiName) %></span><span id="idShokuzaiStatus_Jyoken"><% cwStr(xstrOutputShokuzaiStatus) %></span></td>
        </tr>
    </table>
<%
End Sub


Sub asCreateHtmlKensakuJyoken_Kigyo()
'************************************************************************
'*  関数名      : Sub asCreateHtmlKensakuJyoken_Kigyo()
'*  機能概要    : 検索条件表示（企業）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by　八太
'*              : Rev 20.10.14 【保守対応】No.195 食材名称が正常に表示されない（食材使用可否・取扱終了設定） by 松尾
'************************************************************************
    Dim xstrOutputKigyoName

    xstrOutputKigyoName = "（" & apKensakuJyokenInfo.RecordTbl(P_CON_JYOKEN_KIGYO_CD, 0) & "）" & apKensakuJyokenInfo.RecordTbl(P_CON_JYOKEN_KIGYO_NAME, 0)

%>
    <table>
        <tr>
            <td>企業名</td>
            <td>：</td>
            <td><% cwStr(xstrOutputKigyoName) %></td>
        </tr>
    </table>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader_Shokuzai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader_Shokuzai()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する（食材ベース）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by　八太
'************************************************************************
    Dim xlngColspan
    If apblnEnabledZaiko Then
        xlngColspan = 2
    Else
        xlngColspan = 1
    End If
%>

    <tr>
	    <td class="cell_header2 cell_center" rowspan="2" nowrap>ステータス</td>
        <% If apstrWkComType = CON_HONBU Then  %>	
	    <td class="cell_header2 cell_center" rowspan="2" nowrap>店舗コード</td>
        <% End If %>	
	    <td class="cell_header2 cell_center" rowspan="2" nowrap>店舗名称</td>
        <% If apstrWkComType = CON_SIIRE Then  %>	
	    <td class="cell_header2 cell_center" rowspan="2" nowrap>営業所名</td>
        <% End If %>	
	    <td class="cell_header2 cell_center" rowspan="2" nowrap>単価</td>
	    <td class="cell_header2 cell_center" rowspan="2" nowrap>単価単位</td>
        <% If apstrWkComType = CON_HONBU Then  %>	
	    <td class="cell_header2 cell_center" rowspan="2" nowrap>仕入先</td>
        <% End If %>	
	    <td class="cell_header2 cell_center" rowspan="2" nowrap>使用食材選択</td>

        <% If apstrWkComType = CON_HONBU Then  %>	
	    <td class="cell_header2 cell_center" colspan="2" nowrap>食材設定</td>
	    <td class="cell_header2 cell_center" colspan="<% cwStr(xlngColspan) %>" nowrap>業態・店舗設定</td>
        <% Else %>
	    <td class="cell_header2 cell_center" colspan="3" nowrap>食材設定</td>
	    <td class="cell_header2 cell_center" colspan="1" nowrap>業態・店舗設定</td>
        <% End If %>	

        <td class="cell_header2 cell_center" rowspan="2" nowrap>OB登録</td>

    </tr>
    <tr>
        <% If apstrWkComType = CON_HONBU Then  %>	
	    <td class="cell_header2 cell_center cell_header_color_child" nowrap>取扱開始日</td>
	    <td class="cell_header2 cell_center cell_header_color_child" nowrap>取扱終了日</td>
	    <td class="cell_header2 cell_center cell_header_color_child" nowrap>発注・仕入<br />取扱終了日</td>
            <% If apblnEnabledZaiko Then %>
	        <td class="cell_header2 cell_center cell_header_color_child" nowrap>在庫<br />取扱終了日</td>
            <% End If %>
        <% Else %>
	    <td class="cell_header2 cell_center cell_header_color_child" nowrap>食材仕入先設定</td>
	    <td class="cell_header2 cell_center cell_header_color_child" nowrap>取扱開始日</td>
	    <td class="cell_header2 cell_center cell_header_color_child" nowrap>取扱終了日</td>
	    <td class="cell_header2 cell_center cell_header_color_child" nowrap>発注・仕入<br />取扱終了日</td>
        <% End If %>	
    </tr>

<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableField_Shokuzai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField_Shokuzai()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する(食材ベース)
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by　八太
'************************************************************************
    Dim xIdx

    If apMeisaiDBResult.RecordCnt > 0 Then
	    For xIdx = 0 To apMeisaiDBResult.RecordCnt - 1
    	    Call asCreateHtml_MeisaiSearch_TableField_Shokuzai_Shokuzai(xIdx)
	    Next
    End If

End Sub


Sub asCreateHtml_MeisaiSearch_TableField_Shokuzai_Shokuzai(byVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField_Shokuzai_Shokuzai()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する(食材ベースの業食材態部)
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by　八太
'*              : Rev 20.10.14 【保守対応】No.195 食材名称が正常に表示されない（食材使用可否・取扱終了設定） by 松尾
'************************************************************************

	Dim xFieldClass
    Dim xblnUseOnOffFlag
    Dim xstrCellGray

    Dim xstrApproveStatusName
    Dim xstrTenpoName
    Dim xstrTenpoNameAdd
    Dim xstrShiiresakiName
    Dim xstrShiiresakiNameAdd
    Dim xstrNoUse
    Dim xstrShiiresakiConfig
    Dim xdateStartDate
    Dim xdateEndDate_Shokuzai
	Dim xdateEndDate_Hacchu
    Dim xdateEndDate_Hacchu_Add
	Dim xdateEndDate_Zaiko
	Dim xdateEndDate_Zaiko_Add
    Dim xstrWork
    Dim xstrOBExist

    '赤背景となる対象数は「７」つ
    Dim xarrBackgroundRed(7)
    Dim xIdx
    For xIdx = 0 To 7
        xarrBackgroundRed(xIdx) = ""
    Next

    xblnUseOnOffFlag       = apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_NO_USE_FLAG      , vIdx)

    '●赤背景対象の項目を取得

    '０．ステータス
    xstrApproveStatusName = ""
    If cLng(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_APPROVE_STATUS, vIdx)) < 10 Then
        xstrApproveStatusName = aparrApproveStatusName(cLng(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_APPROVE_STATUS, vIdx)))
        If cLng(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_APPROVE_STATUS, vIdx)) = P_CON_APPROVAL_STATUS_NEW Or _
           cLng(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_APPROVE_STATUS, vIdx)) = P_CON_APPROVAL_STATUS_REJECT_NEW Then
            xarrBackgroundRed(0) = P_CON_CSSCLASS_HIGHLIGHT_RED
        End If
    End If

    '１．店舗名称
    xstrTenpoName = Trim(cStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_NAME, vIdx)))
	If apstrWkComType = CON_HONBU Then
        xstrTenpoNameAdd = ""
    Else
        '仕入先ログイン時
        xstrTenpoNameAdd = apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_END_DATE_SHIIRESAKI, vIdx)
        '日付設定のパターン
        If apdateKijunDate > xstrTenpoNameAdd Then
            xarrBackgroundRed(1) = P_CON_CSSCLASS_HIGHLIGHT_RED
        End If
        xstrTenpoNameAdd = afFormat_Date(xstrTenpoNameAdd)
        If xstrTenpoNameAdd <> "" Then
            xstrTenpoNameAdd = "（～" & xstrTenpoNameAdd & "）"
        End If
        '仕入先無しのパターン
        If apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPOSIIRESAKI_EXIST_FLAG, vIdx) = False Then
            xstrTenpoNameAdd = "（" & P_CON_TENPO_SHIIRESAKI_NONE & "）"
            xarrBackgroundRed(1) = P_CON_CSSCLASS_HIGHLIGHT_RED
        End If
    End If

    '２．仕入先
    If cLng(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_HAISO_BUMON_CD, vIdx)) <> 0 Then
        xstrShiiresakiName = cStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_HAISO_BUMON_NAME, vIdx)) & P_CON_SIIRESAKI_ADD_HAISO
    Else
        xstrShiiresakiName = cStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_SHIIRESAKI_NAME, vIdx))
        If apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPOSIIRESAKI_EXIST_FLAG, vIdx) = False Then
            xstrShiiresakiName = xstrShiiresakiName & P_CON_SIIRESAKI_ADD_NOSET
            xarrBackgroundRed(2) = P_CON_CSSCLASS_HIGHLIGHT_RED
        End If
    End If
	If apstrWkComType = CON_SIIRE Then
        xstrShiiresakiNameAdd = ""
    Else
        '本部ログイン時
        xstrShiiresakiNameAdd = afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_END_DATE_SHIIRESAKI, vIdx))
        If apdateKijunDate > apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_END_DATE_SHIIRESAKI, vIdx) Then
            xarrBackgroundRed(2) = P_CON_CSSCLASS_HIGHLIGHT_RED
        End If
    End If
    If xstrShiiresakiName <> "" And xstrShiiresakiNameAdd <> "" Then
        xstrShiiresakiNameAdd = "（～" & xstrShiiresakiNameAdd & "）"
    End If

    '３．使用食材選択
    xstrNoUse = ""
    Select Case True
        Case apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_NO_USE_FLAG, vIdx) And apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_NO_USE_FLAG, vIdx)
            xstrNoUse = P_CON_SHOKUZAI_NOUSE_DOUBLE
            xarrBackgroundRed(3) = P_CON_CSSCLASS_HIGHLIGHT_RED
        Case apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_NO_USE_FLAG, vIdx) And apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_NO_USE_FLAG, vIdx) = False
            xstrNoUse = P_CON_SHOKUZAI_NOUSE_GYOTAI_ONLY
            xarrBackgroundRed(3) = P_CON_CSSCLASS_HIGHLIGHT_RED
        Case apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_NO_USE_FLAG, vIdx) = False And apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_NO_USE_FLAG, vIdx)
            xstrNoUse = P_CON_SHOKUZAI_NOUSE_TENPO_ONLY
            xarrBackgroundRed(3) = P_CON_CSSCLASS_HIGHLIGHT_RED
    End Select
     
    '４．食材仕入先設定
    xstrShiiresakiConfig = ""
    If apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_KIGYOSHOKUZAI_RELATION_FLAG, vIdx) = False Then
        xstrShiiresakiConfig = P_CON_SHOKUZAI_SHIIRESAKI_NONE
        xarrBackgroundRed(4) = P_CON_CSSCLASS_HIGHLIGHT_RED
    End If

    '５．取扱開始日
	xdateStartDate        = afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TREAT_START_DATE, vIdx))
    If apdateKijunDate < apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TREAT_START_DATE, vIdx) And xdateStartDate <> "" Then
        xarrBackgroundRed(5) = P_CON_CSSCLASS_HIGHLIGHT_RED
    End If

    '６．取扱終了日
	xdateEndDate_Shokuzai = afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TREAT_END_DATE_SHOKUZAI, vIdx))
    If apdateKijunDate > xdateEndDate_Shokuzai And xdateEndDate_Shokuzai <> "" Then
        xarrBackgroundRed(6) = P_CON_CSSCLASS_HIGHLIGHT_RED
    End If

    '７．発注・仕入／取扱終了日
	xdateEndDate_Hacchu	  = afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TREAT_END_DATE_HACCHU, vIdx))
    If apdateKijunDate > xdateEndDate_Hacchu And xdateEndDate_Hacchu <> "" Then
        xarrBackgroundRed(7) = P_CON_CSSCLASS_HIGHLIGHT_RED
    End If
    xdateEndDate_Hacchu_Add = ""
    If apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_END_DATE_HACCHU, vIdx) Then
        xdateEndDate_Hacchu_Add = P_CON_END_A_PORTION_OF_TENPO
    End If
    Call afConvert_EndDateString(xdateEndDate_Hacchu, xdateEndDate_Hacchu_Add)

    '●背景色グレー有無
    xstrCellGray = ""
    For xIdx = 0 To 7
        If xarrBackgroundRed(xIdx) = P_CON_CSSCLASS_HIGHLIGHT_RED Then
            xstrCellGray = P_CON_CSSCLASS_FIELD_GRAY
        End If
    Next
	xFieldClass = "cell_field " & xstrCellGray
    
    '●赤背景以外の項目を取得
    '在庫・棚卸／取扱終了日
	xdateEndDate_Zaiko		 = afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TREAT_END_DATE_ZAIKO, vIdx))
    xdateEndDate_Zaiko_Add = ""
    If apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_END_DATE_ZAIKO, vIdx) Then
        xdateEndDate_Zaiko_Add = P_CON_END_A_PORTION_OF_TENPO
    End If
    Call afConvert_EndDateString(xdateEndDate_Zaiko, xdateEndDate_Zaiko_Add)

    'OB登録
    If apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_OB_REGISTRATION_FLAG, vIdx) Then
        xstrOBExist = P_CON_OB_REGISTRATION_EXISTS    
    End If


%>
<tr style="height:26px">
    <% '０．ステータス' %>
	<td class="<% cwStr(xFieldClass & xarrBackgroundRed(0)) %> cell_center" id="tdStatus_<% cwStr(vIdx) %>" nowrap>
		<% cwStr(xstrApproveStatusName) %>
    </td>

    <% '店舗CD' %>
    <% If apstrWkComType = CON_HONBU Then %>
	<td class="<% cwStr(xFieldClass) %> cell_left" id="tdTenpoCd_<% cwStr(vIdx) %>" nowrap>
        <a href="#" onclick="asOpenPopupDetailLayer(<% cwStr(vIdx) %>);">
    		<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_CD, vIdx)) %>
        </a>
	</td>
    <% End If %>

    <% '１．店舗名' %>
    <td class="<% cwStr(xFieldClass & xarrBackgroundRed(1)) %> cell_left" id="tdTenpoName_<% cwStr(vIdx) %>" nowrap>
        <a href="#" onclick="asOpenPopupDetailLayer(<% cwStr(vIdx) %>);">
            <% cwStr(xstrTenpoName) %>
            <% If xstrTenpoName <> "" And xstrTenpoNameAdd <> "" Then %>
                <br />
            <% End If %>
            <% cwStr(xstrTenpoNameAdd) %>    
        </a>
		<input type="hidden" id="lngRowIndex_<% cwStr(vIdx) %>" value="<% cwStr(vIdx) %>" />
		<input type="hidden" id="lngKigyoCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_KIGYO_CD, vIdx)) %>" />
		<input type="hidden" id="lngGyotaiCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_CD, vIdx)) %>" />
		<input type="hidden" id="lngTenpoCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_CD, vIdx)) %>" />
		<input type="hidden" id="lngTenpoCode_Hyojijun_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPOSENTAKU_HYOJIJUN, vIdx)) %>" />
		<input type="hidden" id="lngShiiresakiCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_SHIIRESAKI_CD, vIdx)) %>" />
		<input type="hidden" id="strKigyoShokuzaiCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_KIGYO_SHOKUZAI_CD, vIdx)) %>" />
		<input type="hidden" id="strGyoshaShokuzaiCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOSHA_SHOKUZAI_CD, vIdx)) %>" />
		<input type="hidden" id="lngShokuzaiID_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_SYOKUZAI_ID, vIdx)) %>" />
		<input type="hidden" id="lngApprovalStatus_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_APPROVE_STATUS, vIdx)) %>" />
        <input type="hidden" id="blnIsPerTenpoTanka_<% cwStr(vIdx) %>" value="<% cwStr(cfIIf(afGetIsPerTenpoTanka(vIdx), 1, 0)) %>" />
    </td>

    <% '営業所名' %>
	<% If apstrWkComType = CON_SIIRE Then %>
    <td class="<% cwStr(xFieldClass) %> cell_left" id="tdEigyoshoName_<% cwStr(vIdx) %>" nowrap>
		<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_EIGYOSHO_NAME, vIdx)) %>
    </td>
	<% End If %>

    <% '単価' %>
    <td class="<% cwStr(xFieldClass) %> cell_right" id="tdUnitPrice_<% cwStr(vIdx) %>" nowrap>
        <% If afGetIsPerTenpoTanka(vIdx) Then %>
            <span style="float:left">
                ※
            </span>
        <% End If %>
        <% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_UNIT_PRICE, vIdx)) %>
    </td>

    <% '単価単位' %>
    <td class="<% cwStr(xFieldClass) %> cell_center" id="tdCost_<% cwStr(vIdx) %>" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_COST, vIdx)) %>
    </td>

    <% '２．仕入先' %>
	<% If apstrWkComType = CON_HONBU Then %>
    <td class="<% cwStr(xFieldClass & xarrBackgroundRed(2)) %> cell_left" id="tdShiiresakiName_<% cwStr(vIdx) %>" nowrap>
        <% cwStr(xstrShiiresakiName) %>
        <% If xstrShiiresakiName <> "" And xstrShiiresakiNameAdd <> "" Then %>
            <br />
        <% End If %>
        <% cwStr(xstrShiiresakiNameAdd) %>    
    </td>
    <% End If %>

    <% '３．使用食材選択' %>
    <td class="<% cwStr(xFieldClass & xarrBackgroundRed(3)) %> cell_center" id="tdGyotaiTenpo_NoUse_<% cwStr(vIdx) %>" nowrap>
        <% cwStr(xstrNoUse) %>
    </td>

    <% '４．食材仕入先設定' %>
	<% If apstrWkComType = CON_SIIRE Then %>
    <td class="<% cwStr(xFieldClass & xarrBackgroundRed(4)) %> cell_center" id="tdShokuzaiShiiresakiConfig_<% cwStr(vIdx) %>" nowrap>
        <% cwStr(xstrShiiresakiConfig) %>
    </td>
    <% End If %>

    <% '５．取扱開始日' %>
    <td class="<% cwStr(xFieldClass & xarrBackgroundRed(5)) %> cell_center" id="tdStartDate_<% cwStr(vIdx) %>" nowrap>
        <% cwStr(xdateStartDate) %>
    </td>

    <% '６．取扱終了日' %>
    <td class="<% cwStr(xFieldClass & xarrBackgroundRed(6)) %> cell_center" id="tdEndDate_Shokuzai_<% cwStr(vIdx) %>" nowrap>
        <% cwStr(xdateEndDate_Shokuzai) %>
    </td>

    <% '７．発注・仕入／取扱終了日' %>
    <td class="<% cwStr(xFieldClass & xarrBackgroundRed(7)) %> cell_center" id="tdEndDate_Hacchu_<% cwStr(vIdx) %>" nowrap>
        <% cwStr(xdateEndDate_Hacchu) %>
        <% If xdateEndDate_Hacchu <> "" And xdateEndDate_Hacchu_Add <> "" Then %>
            <br />
        <% End If %>
        <% cwStr(xdateEndDate_Hacchu_Add) %>
    </td>

    <% '在庫棚卸取扱終了日' %>
	<% If apblnEnabledZaiko Then %>
    <td class="<% cwStr(xFieldClass) %> cell_center" id="tdEndDate_Zaiko_<% cwStr(vIdx) %>" nowrap>
        <% cwStr(xdateEndDate_Zaiko) %>
        <% If xdateEndDate_Zaiko <> "" And xdateEndDate_Zaiko_Add <> "" Then %>
            <br />
        <% End If %>
        <% cwStr(xdateEndDate_Zaiko_Add) %>
    </td>
    <% End If %>
    
    <% 'OB登録' %>
	<td class="<% cwStr(xFieldClass) %> cell_center" id="tdOBRegistration_<% cwStr(vIdx) %>" nowrap>
		<% cwStr(xstrOBExist) %>
	</td>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader_Gyotai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader_Gyotai()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する（業態ベース）
'*  引数        : 無し
'*  備考        : 店舗と項目が全く同じため、店舗のSubを呼ぶ形とする
'*              : 今後、業態／店舗の差異が生じた場合は改めて実装すること
'*  更新履歴    : Rev 16.2.8 新規作成 by　八太
'************************************************************************

    Call asCreateHtml_MeisaiSearch_TableHeader_Tenpo()

End Sub


Sub asCreateHtml_MeisaiSearch_TableField_Gyotai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField_Gyotai()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する(業態ベース)
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by　八太
'************************************************************************
    Dim xIdx
    Dim xlngOBKey
    Dim xlngGyotaiCd_Pre

    xlngGyotaiCd_Pre = 0
    xlngOBKey = 0

    If apMeisaiDBResult.RecordCnt > 0 Then
    
	    For xIdx = 0 To apMeisaiDBResult.RecordCnt - 1
            If cLng(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_CD, xIdx)) <> xlngGyotaiCd_Pre Then
                Call asCreateHtml_MeisaiSearch_TableField_Gyotai_GyotaiLabel(xIdx) 
                '業態ラベルを出したら「前回出力分」としてセット、またOB側のキーもリセット
                xlngGyotaiCd_Pre  = cLng(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_CD, xIdx))
                xlngOBKey = 0
            End If
            If (aplngOutputCondition = P_CON_OUTPUT_CONDITION_OB_AND_SHOKUZAI Or apintSortOrder = P_CON_SORT_OB_PRIORITY) And _
               (xlngOBKey <> cLng(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_HACCHU_BUNRUI_CD, xIdx)) Or xIdx = 0) Then
                'OB指定でページ単位の表示１行目が「業態」の場合は、OBのレコードを補完出力
    		    Call asCreateHtml_MeisaiSearch_TableField_Gyotai_OBLabelWithGyotai(xIdx)
                xlngOBKey = cLng(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_HACCHU_BUNRUI_CD, xIdx))
            End If
    	    Call asCreateHtml_MeisaiSearch_TableField_Gyotai_Gyotai(xIdx)

	    Next
    End If

End Sub

Sub asCreateHtml_MeisaiSearch_TableField_Gyotai_GyotaiLabel(byVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField_Gyotai_GyotaiLabel()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する（業態ベースの業態ラベル部分）
'*  引数        : byVal vIdx :該当レコードのIdx（１ページ内行番号）
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by　八太
'*              : Rev 20.10.14 【保守対応】No.195 食材名称が正常に表示されない（食材使用可否・取扱終了設定） by 松尾
'************************************************************************
    Dim xlngColSpanSize
    Dim xlngGyotaiCd
    Dim xstrGyotaiName

	If apstrWkComType = CON_HONBU Then
        If apblnEnabledZaiko Then
            xlngColSpanSize = 12
        Else
            xlngColSpanSize = 11
        End If
    Else 
        xlngColSpanSize = 11
    End If

    xlngGyotaiCd   = apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_CD, vIdx)
    xstrGyotaiName = apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_NAME, vIdx)
    
%>
<tr style="height:26px">
	<td class="cell_header cell_left" nowrap colspan="<% cwStr(xlngColSpanSize) %>" ">
		<% cwStr(cStr(xlngGyotaiCd) & "：" & xstrGyotaiName) %>
	</td>
</tr>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_TableField_Gyotai_OBLabelWithGyotai(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField_Gyotai_OBLabelWithGyotai()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する（業態ベースのOB部分）
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by　八太
'*              : Rev 20.10.14 【保守対応】No.195 食材名称が正常に表示されない（食材使用可否・取扱終了設定） by 松尾
'************************************************************************

    Dim xlngColSpanSize
    Dim xlngOBCd
    Dim xstrOBName

	If apstrWkComType = CON_HONBU Then
        If apblnEnabledZaiko Then
            xlngColSpanSize = 12
        Else
            xlngColSpanSize = 11
        End If
    Else 
        xlngColSpanSize = 11
    End If

    xlngOBCd   = cLng(RIGHT("0000" & cStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_HACCHU_BUNRUI_CD, vIdx)), 4))
    xstrOBName = apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_HACCHU_BUNRUI_NAME, vIdx)
    
%>
<tr style="height:26px">
	<td class="cell_break_level1 cell_left" nowrap colspan="<% cwStr(xlngColSpanSize) %>" id="tdOneLineAll_<% cwStr(vIdx) %>">
		<% cwStr(cStr(xlngOBCd) & "：" & xstrOBName) %>
	</td>
</tr>
<%

End Sub


Sub asCreateHtml_MeisaiSearch_TableField_Gyotai_Gyotai(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField_Gyotai_Gyotai()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する(業態ベースの業態部)
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by　八太
'*              : Rev 20.10.14 【保守対応】No.195 食材名称が正常に表示されない（食材使用可否・取扱終了設定） by 松尾
'************************************************************************

	Dim xFieldClass
    Dim xblnUseOnOffFlag
    Dim xstrCellGray

    Dim xstrApproveStatusName
    Dim xstrShiiresakiName
    Dim xstrNoUse
    Dim xstrShiiresakiConfig
    Dim xdateStartDate
    Dim xdateEndDate_Shokuzai
	Dim xdateEndDate_Hacchu
    Dim xdateEndDate_Hacchu_Add
	Dim xdateEndDate_Zaiko
	Dim xdateEndDate_Zaiko_Add
    Dim xstrOBExist

    '店舗との共通性を持たせるため「６」で定義（使用するのは０、２～６）
    Dim xarrBackgroundRed(6)
    Dim xIdx
    For xIdx = 0 To 6
        xarrBackgroundRed(xIdx) = ""
    Next

    xblnUseOnOffFlag       = apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_NO_USE_FLAG      , vIdx)

    '●赤背景対象の項目を取得
    '０．ステータス
    xstrApproveStatusName = ""
    If cLng(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_APPROVE_STATUS, vIdx)) < 10 Then
        xstrApproveStatusName = aparrApproveStatusName(cLng(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_APPROVE_STATUS, vIdx)))
        If cLng(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_APPROVE_STATUS, vIdx)) = P_CON_APPROVAL_STATUS_NEW Or _
           cLng(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_APPROVE_STATUS, vIdx)) = P_CON_APPROVAL_STATUS_REJECT_NEW Then
            xarrBackgroundRed(0) = P_CON_CSSCLASS_HIGHLIGHT_RED
        End If
    End If

    '２．使用食材選択
    xstrNoUse = ""
    Select Case True
        Case apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_NO_USE_FLAG, vIdx) And apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_NO_USE_FLAG, vIdx)
            xstrNoUse = P_CON_SHOKUZAI_NOUSE_GYOTAI_ONLY
            xarrBackgroundRed(2) = P_CON_CSSCLASS_HIGHLIGHT_RED
        Case apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_NO_USE_FLAG, vIdx) And apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_NO_USE_FLAG, vIdx) = False
            xstrNoUse = P_CON_SHOKUZAI_NOUSE_GYOTAI_ONLY
            xarrBackgroundRed(2) = P_CON_CSSCLASS_HIGHLIGHT_RED
        Case apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_NO_USE_FLAG, vIdx) = False And apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_NO_USE_FLAG, vIdx)
            xstrNoUse = P_CON_SHOKUZAI_NOUSE_A_PORTION
            xarrBackgroundRed(2) = P_CON_CSSCLASS_HIGHLIGHT_RED
    End Select
     
    '３．食材仕入先設定
    xstrShiiresakiConfig = ""
    If apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_KIGYOSHOKUZAI_RELATION_FLAG, vIdx) = False Then
        xstrShiiresakiConfig = P_CON_SHOKUZAI_SHIIRESAKI_NONE
        xarrBackgroundRed(3) = P_CON_CSSCLASS_HIGHLIGHT_RED
    End If

    '４．取扱開始日
	xdateStartDate        = afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TREAT_START_DATE, vIdx))
    If apdateKijunDate < apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TREAT_START_DATE, vIdx) And xdateStartDate <> "" Then
        xarrBackgroundRed(4) = P_CON_CSSCLASS_HIGHLIGHT_RED
    End If

    '５．取扱終了日
	xdateEndDate_Shokuzai = afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TREAT_END_DATE_SHOKUZAI, vIdx))
    If apdateKijunDate > xdateEndDate_Shokuzai And xdateEndDate_Shokuzai <> "" Then
        xarrBackgroundRed(5) = P_CON_CSSCLASS_HIGHLIGHT_RED
    End If

    '６．発注・仕入／取扱終了日
	xdateEndDate_Hacchu	  = afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TREAT_END_DATE_HACCHU, vIdx))
    If apdateKijunDate > xdateEndDate_Hacchu And xdateEndDate_Hacchu <> "" Then
        xarrBackgroundRed(6) = P_CON_CSSCLASS_HIGHLIGHT_RED
    End If
    xdateEndDate_Hacchu_Add = ""
    If apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_END_DATE_HACCHU, vIdx) Then
        xdateEndDate_Hacchu_Add = P_CON_END_A_PORTION_OF_TENPO
    End If
    Call afConvert_EndDateString(xdateEndDate_Hacchu, xdateEndDate_Hacchu_Add)

    '●背景色グレー有無
    xstrCellGray = ""
    For xIdx = 0 To 6
        If xarrBackgroundRed(xIdx) = P_CON_CSSCLASS_HIGHLIGHT_RED Then
            xstrCellGray = P_CON_CSSCLASS_FIELD_GRAY
        End If
    Next
	xFieldClass = "cell_field " & xstrCellGray
    
    '●赤背景以外の項目を取得
    '仕入先
    If cLng(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_HAISO_BUMON_CD, vIdx)) <> 0 Then
        xstrShiiresakiName = cStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_HAISO_BUMON_NAME, vIdx)) & P_CON_SIIRESAKI_ADD_HAISO
    Else
        xstrShiiresakiName = cStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_SHIIRESAKI_NAME, vIdx))
    End If

    '在庫・棚卸／取扱終了日
	xdateEndDate_Zaiko		 = afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TREAT_END_DATE_ZAIKO, vIdx))
    xdateEndDate_Zaiko_Add = ""
    If apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_END_DATE_ZAIKO, vIdx) Then
        xdateEndDate_Zaiko_Add = P_CON_END_A_PORTION_OF_TENPO
    End If
    Call afConvert_EndDateString(xdateEndDate_Zaiko, xdateEndDate_Zaiko_Add)

    'OB登録
    If apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_OB_REGISTRATION_FLAG, vIdx) Then
        xstrOBExist = P_CON_OB_REGISTRATION_EXISTS    
    End If


%>
<tr style="height:26px">
    <% '０．ステータス' %>
	<td class="<% cwStr(xFieldClass & xarrBackgroundRed(0)) %> cell_center" id="tdStatus_<% cwStr(vIdx) %>" nowrap>
		<% cwStr(xstrApproveStatusName) %>
		<input type="hidden" id="lngRowIndex_<% cwStr(vIdx) %>" value="<% cwStr(vIdx) %>" />
		<input type="hidden" id="lngKigyoCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_KIGYO_CD, vIdx)) %>" />
		<input type="hidden" id="lngGyotaiCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_CD, vIdx)) %>" />
		<input type="hidden" id="lngTenpoCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_CD, vIdx)) %>" />
		<input type="hidden" id="lngTenpoCode_Hyojijun_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPOSENTAKU_HYOJIJUN, vIdx)) %>" />
		<input type="hidden" id="lngShiiresakiCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_SHIIRESAKI_CD, vIdx)) %>" />
		<input type="hidden" id="strKigyoShokuzaiCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_KIGYO_SHOKUZAI_CD, vIdx)) %>" />
		<input type="hidden" id="strGyoshaShokuzaiCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOSHA_SHOKUZAI_CD, vIdx)) %>" />
		<input type="hidden" id="lngShokuzaiID_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_SYOKUZAI_ID, vIdx)) %>" />
		<input type="hidden" id="lngApprovalStatus_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_APPROVE_STATUS, vIdx)) %>" />
        <input type="hidden" id="blnIsPerTenpoTanka_<% cwStr(vIdx) %>" value="<% cwStr(cfIIf(afGetIsPerTenpoTanka(vIdx), 1, 0)) %>" />
    </td>
	<td class="<% cwStr(xFieldClass) %> cell_left" id="tdKigyoShokuzaiCd_<% cwStr(vIdx) %>" nowrap>
        <a href="#" onclick="asOpenPopupDetailLayer(<% cwStr(vIdx) %>);">
            <% If apstrWkComType = CON_HONBU Then %>
    		    <% cwStr(cfIIf(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_KIGYO_SHOKUZAI_CD, vIdx) = "", "（未設定）", apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_KIGYO_SHOKUZAI_CD, vIdx))) %>
            <% Else %>
    		    <% cwStr(cfIIf(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOSHA_SHOKUZAI_CD, vIdx) = "", "（未設定）", apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOSHA_SHOKUZAI_CD, vIdx))) %>
            <% End If %>
        </a>
	</td>

    <td class="<% cwStr(xFieldClass) %> cell_left" id="tdKigyoShokuzaiName_<% cwStr(vIdx) %>" nowrap>
        <a href="#" onclick="asOpenPopupDetailLayer(<% cwStr(vIdx) %>);">
            <% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_SYOKUZAI_NAME, vIdx)) %>
        </a>
    </td>

    <td class="<% cwStr(xFieldClass) %> cell_right" id="tdUnitPrice_<% cwStr(vIdx) %>" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_UNIT_PRICE, vIdx)) %>
    </td>

    <td class="<% cwStr(xFieldClass) %> cell_center" id="tdCost_<% cwStr(vIdx) %>" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_COST, vIdx)) %>
    </td>

	<% If apstrWkComType = CON_HONBU Then %>
    <td class="<% cwStr(xFieldClass) %> cell_left" id="tdShiiresakiName_<% cwStr(vIdx) %>" nowrap>
        <% cwStr(xstrShiiresakiName) %>
    </td>
    <% End If %>

    <% '２．使用食材選択' %>
    <td class="<% cwStr(xFieldClass & xarrBackgroundRed(2)) %> cell_center" id="tdGyotaiTenpo_NoUse_<% cwStr(vIdx) %>" nowrap>
        <% cwStr(xstrNoUse) %>
    </td>

    <% '３．食材仕入先設定' %>
	<% If apstrWkComType = CON_SIIRE Then %>
    <td class="<% cwStr(xFieldClass & xarrBackgroundRed(3)) %> cell_center" id="tdShokuzaiShiiresakiConfig_<% cwStr(vIdx) %>" nowrap>
        <% cwStr(xstrShiiresakiConfig) %>
    </td>
    <% End If %>

    <% '４．取扱開始日' %>
    <td class="<% cwStr(xFieldClass & xarrBackgroundRed(4)) %> cell_center" id="tdStartDate_<% cwStr(vIdx) %>" nowrap>
        <% cwStr(xdateStartDate) %>
    </td>

    <% '５．取扱終了日' %>
    <td class="<% cwStr(xFieldClass & xarrBackgroundRed(5)) %> cell_center" id="tdEndDate_Shokuzai_<% cwStr(vIdx) %>" nowrap>
        <% cwStr(xdateEndDate_Shokuzai) %>
    </td>

    <% '６．発注・仕入／取扱終了日' %>
    <td class="<% cwStr(xFieldClass & xarrBackgroundRed(6)) %> cell_center" id="tdEndDate_Hacchu_<% cwStr(vIdx) %>" nowrap>
        <% cwStr(xdateEndDate_Hacchu) %>
        <% If xdateEndDate_Hacchu <> "" And xdateEndDate_Hacchu_Add <> "" Then %>
            <br />
        <% End If %>
        <% cwStr(xdateEndDate_Hacchu_Add) %>
    </td>

	<% If apblnEnabledZaiko Then %>
    <td class="<% cwStr(xFieldClass) %> cell_center" id="tdEndDate_Zaiko_<% cwStr(vIdx) %>" nowrap>
        <% cwStr(xdateEndDate_Zaiko) %>
        <% If xdateEndDate_Zaiko <> "" And xdateEndDate_Zaiko_Add <> "" Then %>
            <br />
        <% End If %>
        <% cwStr(xdateEndDate_Zaiko_Add) %>
    </td>
    <% End If %>
    
	<td class="<% cwStr(xFieldClass) %> cell_center" id="tdOBRegistration_<% cwStr(vIdx) %>" nowrap>
		<% cwStr(xstrOBExist) %>
	</td>
</tr>
<%

End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader_Tenpo()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader_Tenpo()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する（店舗ベース）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by　八太
'************************************************************************
    Dim xlngColspan
    If apblnEnabledZaiko Then
        xlngColspan = 2
    Else
        xlngColspan = 1
    End If
%>

    <tr>
	    <td class="cell_header2 cell_center" rowspan="2" nowrap>ステータス</td>
	    <td class="cell_header2 cell_center" rowspan="2" nowrap>食材コード</td>
	    <td class="cell_header2 cell_center" rowspan="2" nowrap>食材名</td>
	    <td class="cell_header2 cell_center" rowspan="2" nowrap>単価</td>
	    <td class="cell_header2 cell_center" rowspan="2" nowrap>単価単位</td>
        <% If apstrWkComType = CON_HONBU Then  %>	
	    <td class="cell_header2 cell_center" rowspan="2" nowrap>仕入先</td>
        <% End If %>	
	    <td class="cell_header2 cell_center" rowspan="2" nowrap>使用食材選択</td>

        <% If apstrWkComType = CON_HONBU Then  %>	
	    <td class="cell_header2 cell_center" colspan="2" nowrap>食材設定</td>
	    <td class="cell_header2 cell_center" colspan="<% cwStr(xlngColspan) %>" nowrap>業態・店舗設定</td>
        <% Else %>
	    <td class="cell_header2 cell_center" colspan="3" nowrap>食材設定</td>
	    <td class="cell_header2 cell_center" colspan="1" nowrap>業態・店舗設定</td>
        <% End If %>	

        <td class="cell_header2 cell_center" rowspan="2" nowrap>OB登録</td>

    </tr>
    <tr>
        <% If apstrWkComType = CON_HONBU Then  %>	
	    <td class="cell_header2 cell_center cell_header_color_child" nowrap>取扱開始日</td>
	    <td class="cell_header2 cell_center cell_header_color_child" nowrap>取扱終了日</td>
	    <td class="cell_header2 cell_center cell_header_color_child" nowrap>発注・仕入<br />取扱終了日</td>
	        <% If apblnEnabledZaiko Then %>
            <td class="cell_header2 cell_center cell_header_color_child" nowrap>在庫<br />取扱終了日</td>
            <% End If %>
        <% Else %>
	    <td class="cell_header2 cell_center cell_header_color_child" nowrap>食材仕入先設定</td>
	    <td class="cell_header2 cell_center cell_header_color_child" nowrap>取扱開始日</td>
	    <td class="cell_header2 cell_center cell_header_color_child" nowrap>取扱終了日</td>
	    <td class="cell_header2 cell_center cell_header_color_child" nowrap>発注・仕入<br />取扱終了日</td>
        <% End If %>	
    </tr>

<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableField_Tenpo()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField_Tenpo()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する(店舗ベース)
'*  引数        : なし
'*  備考        : TMF430よりロジック流用
'*  更新履歴    : Rev 16.2.8 新規作成 by　八太
'************************************************************************
    Dim xIdx
    Dim xlngOBKey
    Dim xlngTenpoCd_Pre

    xlngTenpoCd_Pre = 0
    xlngOBKey = 0

    If apMeisaiDBResult.RecordCnt > 0 Then
	    For xIdx = 0 To apMeisaiDBResult.RecordCnt - 1
            If cLng(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_CD, xIdx)) <> xlngTenpoCd_Pre Then
            	Call asCreateHtml_MeisaiSearch_TableField_Tenpo_TenpoLabel(xIdx)
                '店舗のラベルを出したら前回出力分としてセット、またOB側のキーもリセット
                xlngTenpoCd_Pre  = cLng(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_CD, xIdx))
                xlngOBKey = 0
            End If
            If (aplngOutputCondition = P_CON_OUTPUT_CONDITION_OB_AND_SHOKUZAI Or apintSortOrder = P_CON_SORT_OB_PRIORITY) And _
               (xlngOBKey <> cLng(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_HACCHU_BUNRUI_CD, xIdx)) Or xIdx = 0) Then
                'OB指定でページ単位の表示１行目が「店舗」の場合は、OBのレコードを補完出力
    		    Call asCreateHtml_MeisaiSearch_TableField_Tenpo_OBLabelWithTenpo(xIdx)
                xlngOBKey = cLng(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_HACCHU_BUNRUI_CD, xIdx))
            End If
    	    Call asCreateHtml_MeisaiSearch_TableField_Tenpo_Tenpo(xIdx)

	    Next
    End If
End Sub


Sub asCreateHtml_MeisaiSearch_TableField_Tenpo_TenpoLabel(byVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField_Tenpo_TenpoLabel()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する（店舗ベースの店舗ラベル部分）
'*  引数        : byVal vIdx :該当レコードのIdx（１ページ内行番号）
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by　八太
'*              : Rev 20.10.14 【保守対応】No.195 食材名称が正常に表示されない（食材使用可否・取扱終了設定） by 松尾
'************************************************************************
    Dim xlngColSpanSize
    Dim xlngTenpoCd
    Dim xstrTenpoName

	If apstrWkComType = CON_HONBU Then
        If apblnEnabledZaiko Then
            xlngColSpanSize = 12
        Else
            xlngColSpanSize = 11
        End If
    Else 
        xlngColSpanSize = 11
    End If

    xlngTenpoCd   = apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_CD, vIdx)
    xstrTenpoName = apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_NAME, vIdx)
    
%>
<tr style="height:26px">
	<td class="cell_header cell_left" nowrap colspan="<% cwStr(xlngColSpanSize) %>" ">
		<% cwStr(cStr(xlngTenpoCd) & "：" & xstrTenpoName) %>
	</td>
</tr>
<%


End Sub

Sub asCreateHtml_MeisaiSearch_TableField_Tenpo_OBLabelWithTenpo(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField_Tenpo_OBLabelWithTenpo()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する（店舗ベースのOB部分）
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by　八太
'*              : Rev 20.10.14 【保守対応】No.195 食材名称が正常に表示されない（食材使用可否・取扱終了設定） by 松尾
'************************************************************************

    Dim xlngColSpanSize
    Dim xlngOBCd
    Dim xstrOBName

	If apstrWkComType = CON_HONBU Then
        If apblnEnabledZaiko Then
            xlngColSpanSize = 12
        Else
            xlngColSpanSize = 11
        End If
    Else 
        xlngColSpanSize = 11
    End If

    xlngOBCd   = cLng(RIGHT("0000" & cStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_HACCHU_BUNRUI_CD, vIdx)), 4))
    xstrOBName = apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_HACCHU_BUNRUI_NAME, vIdx)
    
%>
<tr style="height:26px">
	<td class="cell_break_level1 cell_left" nowrap colspan="<% cwStr(xlngColSpanSize) %>" id="tdOneLineAll_<% cwStr(vIdx) %>">
		<% cwStr(cStr(xlngOBCd) & "：" & xstrOBName) %>
	</td>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableField_Tenpo_Tenpo(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField_Tenpo_Tenpo()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する(店舗ベースの店舗部)
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by　八太
'*              : Rev 20.10.14 【保守対応】No.195 食材名称が正常に表示されない（食材使用可否・取扱終了設定） by 松尾
'************************************************************************

	Dim xFieldClass
    Dim xblnUseOnOffFlag
    Dim xstrCellGray

    Dim xstrApproveStatusName
    Dim xstrShiireDate
    Dim xstrShiiresakiName
    Dim xstrShiiresakiNameAdd
    Dim xstrNoUse
    Dim xstrShiiresakiConfig
    Dim xdateStartDate
    Dim xdateEndDate_Shokuzai
	Dim xdateEndDate_Hacchu
    Dim xstrWork
	Dim xdateEndDate_Zaiko
    Dim xstrOBExist

    Dim xarrBackgroundRed(6)
    Dim xIdx
    For xIdx = 0 To 6
        xarrBackgroundRed(xIdx) = ""
    Next

    xblnUseOnOffFlag       = apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_NO_USE_FLAG      , vIdx)

    '●赤背景対象の項目を取得

    '０．ステータス
    xstrApproveStatusName = ""
    If cLng(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_APPROVE_STATUS, vIdx)) < 10 Then
        xstrApproveStatusName = aparrApproveStatusName(cLng(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_APPROVE_STATUS, vIdx)))
        If cLng(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_APPROVE_STATUS, vIdx)) = P_CON_APPROVAL_STATUS_NEW Or _
           cLng(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_APPROVE_STATUS, vIdx)) = P_CON_APPROVAL_STATUS_REJECT_NEW Then
            xarrBackgroundRed(0) = P_CON_CSSCLASS_HIGHLIGHT_RED
        End If
    End If

    '１．仕入先
    If cLng(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_HAISO_BUMON_CD, vIdx)) <> 0 Then
        xstrShiiresakiName = cStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_HAISO_BUMON_NAME, vIdx)) & P_CON_SIIRESAKI_ADD_HAISO
    Else
        xstrShiiresakiName = cStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_SHIIRESAKI_NAME, vIdx))
        If apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPOSIIRESAKI_EXIST_FLAG, vIdx) = False Then
            xstrShiiresakiName = xstrShiiresakiName & P_CON_SIIRESAKI_ADD_NOSET
            xarrBackgroundRed(1) = P_CON_CSSCLASS_HIGHLIGHT_RED
        End If
    End If
	If apstrWkComType = CON_SIIRE Then
        xstrShiiresakiNameAdd = ""
    Else
        '本部ログイン時
        If apdateKijunDate > apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_END_DATE_SHIIRESAKI, vIdx) Then
            xarrBackgroundRed(1) = P_CON_CSSCLASS_HIGHLIGHT_RED
        End If
    End If
    If xstrShiiresakiName <> "" And xstrShiiresakiNameAdd <> "" Then
        xstrShiiresakiNameAdd = "（～" & xstrShiiresakiNameAdd & "）"
    End If


    '２．使用食材選択
    xstrNoUse = ""
    Select Case True
        Case apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_NO_USE_FLAG, vIdx) And apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_NO_USE_FLAG, vIdx)
            xstrNoUse = P_CON_SHOKUZAI_NOUSE_DOUBLE
            xarrBackgroundRed(2) = P_CON_CSSCLASS_HIGHLIGHT_RED
        Case apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_NO_USE_FLAG, vIdx) And apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_NO_USE_FLAG, vIdx) = False
            xstrNoUse = P_CON_SHOKUZAI_NOUSE_GYOTAI_ONLY
            xarrBackgroundRed(2) = P_CON_CSSCLASS_HIGHLIGHT_RED
        Case apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_NO_USE_FLAG, vIdx) = False And apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_NO_USE_FLAG, vIdx)
            xstrNoUse = P_CON_SHOKUZAI_NOUSE_TENPO_ONLY
            xarrBackgroundRed(2) = P_CON_CSSCLASS_HIGHLIGHT_RED
    End Select
     
    '３．食材仕入先設定
    xstrShiiresakiConfig = ""
    If apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_KIGYOSHOKUZAI_RELATION_FLAG, vIdx) = False Then
        xstrShiiresakiConfig = P_CON_SHOKUZAI_SHIIRESAKI_NONE
        xarrBackgroundRed(3) = P_CON_CSSCLASS_HIGHLIGHT_RED
    End If

    '４．取扱開始日
	xdateStartDate        = afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TREAT_START_DATE, vIdx))
    If apdateKijunDate < apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TREAT_START_DATE, vIdx) And xdateStartDate <> "" Then
        xarrBackgroundRed(4) = P_CON_CSSCLASS_HIGHLIGHT_RED
    End If

    '５．取扱終了日
	xdateEndDate_Shokuzai = afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TREAT_END_DATE_SHOKUZAI, vIdx))
    If apdateKijunDate > xdateEndDate_Shokuzai And xdateEndDate_Shokuzai <> "" Then
        xarrBackgroundRed(5) = P_CON_CSSCLASS_HIGHLIGHT_RED
    End If

    '６．発注・仕入／取扱終了日
	xdateEndDate_Hacchu	  = afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TREAT_END_DATE_HACCHU, vIdx))
    If apdateKijunDate > xdateEndDate_Hacchu And xdateEndDate_Hacchu <> "" Then
        xarrBackgroundRed(6) = P_CON_CSSCLASS_HIGHLIGHT_RED
    End If
    xstrWork = ""       '参照渡し引数のためのダミー値
    Call afConvert_EndDateString(xdateEndDate_Hacchu, xstrWork)

    '●背景色グレー有無
    xstrCellGray = ""
    For xIdx = 0 To 6
        If xarrBackgroundRed(xIdx) = P_CON_CSSCLASS_HIGHLIGHT_RED Then
            xstrCellGray = P_CON_CSSCLASS_FIELD_GRAY
        End If
    Next
	xFieldClass = "cell_field " & xstrCellGray
    
    '●赤背景以外の項目を取得
    '在庫・棚卸／取扱終了日
	xdateEndDate_Zaiko		 = afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TREAT_END_DATE_ZAIKO, vIdx))
    xstrWork = ""
    Call afConvert_EndDateString(xdateEndDate_Zaiko, xstrWork)

    'OB登録
    If apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_OB_REGISTRATION_FLAG, vIdx) Then
        xstrOBExist = P_CON_OB_REGISTRATION_EXISTS    
    End If


%>
<tr style="height:26px">
    <% '０．ステータス' %>
	<td class="<% cwStr(xFieldClass & xarrBackgroundRed(0)) %> cell_center" id="tdStatus_<% cwStr(vIdx) %>" nowrap>
		<% cwStr(xstrApproveStatusName) %>
		<input type="hidden" id="lngRowIndex_<% cwStr(vIdx) %>" value="<% cwStr(vIdx) %>" />
		<input type="hidden" id="lngKigyoCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_KIGYO_CD, vIdx)) %>" />
		<input type="hidden" id="lngGyotaiCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_CD, vIdx)) %>" />
		<input type="hidden" id="lngTenpoCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_CD, vIdx)) %>" />
		<input type="hidden" id="lngTenpoCode_Hyojijun_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPOSENTAKU_HYOJIJUN, vIdx)) %>" />
		<input type="hidden" id="lngShiiresakiCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_SHIIRESAKI_CD, vIdx)) %>" />
		<input type="hidden" id="strKigyoShokuzaiCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_KIGYO_SHOKUZAI_CD, vIdx)) %>" />
		<input type="hidden" id="strGyoshaShokuzaiCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOSHA_SHOKUZAI_CD, vIdx)) %>" />
		<input type="hidden" id="lngShokuzaiID_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_SYOKUZAI_ID, vIdx)) %>" />
		<input type="hidden" id="lngApprovalStatus_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_APPROVE_STATUS, vIdx)) %>" />
        <input type="hidden" id="blnIsPerTenpoTanka_<% cwStr(vIdx) %>" value="<% cwStr(cfIIf(afGetIsPerTenpoTanka(vIdx), 1, 0)) %>" />
    </td>
	<td class="<% cwStr(xFieldClass) %> cell_left" id="tdKigyoShokuzaiCd_<% cwStr(vIdx) %>" nowrap>
        <a href="#" onclick="asOpenPopupDetailLayer(<% cwStr(vIdx) %>);">
            <% If apstrWkComType = CON_HONBU Then %>
        		<% cwStr(cfIIf(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_KIGYO_SHOKUZAI_CD, vIdx) = "", "（未設定）", apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_KIGYO_SHOKUZAI_CD, vIdx))) %>
            <% Else %>
    		    <% cwStr(cfIIf(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOSHA_SHOKUZAI_CD, vIdx) = "", "（未設定）", apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOSHA_SHOKUZAI_CD, vIdx))) %>
            <% End If %>
        </a>
	</td>

    <td class="<% cwStr(xFieldClass) %> cell_left" id="tdKigyoShokuzaiName_<% cwStr(vIdx) %>" nowrap>
        <a href="#" onclick="asOpenPopupDetailLayer(<% cwStr(vIdx) %>);">
            <% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_SYOKUZAI_NAME, vIdx)) %>
        </a>
    </td>

    <td class="<% cwStr(xFieldClass) %> cell_right" id="tdUnitPrice_<% cwStr(vIdx) %>" nowrap>
        <% If afGetIsPerTenpoTanka(vIdx) Then %>
            <span style="float:left">
                ※
            </span>
        <% End If %>
        <% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_UNIT_PRICE, vIdx)) %>
    </td>

    <td class="<% cwStr(xFieldClass) %> cell_center" id="tdCost_<% cwStr(vIdx) %>" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_COST, vIdx)) %>
    </td>

    <% '１．仕入先' %>
	<% If apstrWkComType = CON_HONBU Then %>
    <td class="<% cwStr(xFieldClass & xarrBackgroundRed(1)) %> cell_left" id="tdShiiresakiName_<% cwStr(vIdx) %>" nowrap>
        <% cwStr(xstrShiiresakiName) %>
        <% If xstrShiiresakiNameAdd <> "" Then %>
            <br /><% cwStr(xstrShiiresakiNameAdd) %>
        <% End If %>
    </td>
    <% End If %>

    <% '２．使用食材選択' %>
    <td class="<% cwStr(xFieldClass & xarrBackgroundRed(2)) %> cell_center" id="tdGyotaiTenpo_NoUse_<% cwStr(vIdx) %>" nowrap>
        <% cwStr(xstrNoUse) %>
    </td>

    <% '３．食材仕入先設定' %>
	<% If apstrWkComType = CON_SIIRE Then %>
    <td class="<% cwStr(xFieldClass & xarrBackgroundRed(3)) %> cell_center" id="tdShokuzaiShiiresakiConfig_<% cwStr(vIdx) %>" nowrap>
        <% cwStr(xstrShiiresakiConfig) %>
    </td>
    <% End If %>

    <% '４．取扱開始日' %>
    <td class="<% cwStr(xFieldClass & xarrBackgroundRed(4)) %> cell_center" id="tdStartDate_<% cwStr(vIdx) %>" nowrap>
        <% cwStr(xdateStartDate) %>
    </td>

    <% '５．取扱終了日' %>
    <td class="<% cwStr(xFieldClass & xarrBackgroundRed(5)) %> cell_center" id="tdEndDate_Shokuzai_<% cwStr(vIdx) %>" nowrap>
        <% cwStr(xdateEndDate_Shokuzai) %>
    </td>

    <% '６．発注・仕入／取扱終了日' %>
    <td class="<% cwStr(xFieldClass & xarrBackgroundRed(6)) %> cell_center" id="tdEndDate_Hacchu_<% cwStr(vIdx) %>" nowrap>
        <% cwStr(xdateEndDate_Hacchu) %>
    </td>

	<% If apblnEnabledZaiko Then %>
    <td class="<% cwStr(xFieldClass) %> cell_center" id="tdEndDate_Zaiko_<% cwStr(vIdx) %>" nowrap>
        <% cwStr(xdateEndDate_Zaiko) %>
    </td>
    <% End If %>
    
	<td class="<% cwStr(xFieldClass) %> cell_center" id="tdOBRegistration_<% cwStr(vIdx) %>" nowrap>
		<% cwStr(xstrOBExist) %>
	</td>
</tr>
<%

End Sub


Function afFormat_Date(ByVal vValue)
'************************************************************************
'*  関数名      : Sub afFormat_Date()
'*  機能概要    : 日付をフォーマットして返却する
'*  引数        : ByVal vValue
'*  戻り値      : フォーマット済み日付
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by　八太
'************************************************************************
	If vValue = "0000/00/00" Or vValue = "9999/99/99" Then
		afFormat_Date = ""
	Else
		afFormat_Date = cfHtmlEncode(vValue)
	End If
End Function

Sub afConvert_EndDateString(ByRef rstrDate, ByRef rstrAdd)
'************************************************************************
'*  関数名      : afConvert_EndDateString
'*  機能概要    : 終了日と付加文字を定型の形に成形、変換する
'*  引数        : ByRef rstrDate：日付文字列
'*              : ByRef rstrAdd ：付加文字列
'*  備考        : 出力時にbrタグが入るため、別々に値を保持する
'*  更新履歴    : Rev 16.2.8 新規作成 by　八太
'************************************************************************
    If rstrDate <> "" Then
        rstrDate = "～" & rstrDate
        If rstrAdd <> "" Then
            rstrAdd = "（" & rstrAdd & "）"
        End If
    End If

End Sub

Sub asCreateHtml_MeisaiSearch_DownLoad()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_DownLoad()
'*  機能概要    : CSVダウンロード時のHTML出力
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************

    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>

<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(aplngResultCode) %>" />
<input type="hidden" id="strWorkCreateDate"		value="<% cwStr(apstrWorkCreateDate) %>" />

<input type="hidden" id="strSourceId" />
<input type="hidden" id="hidEnabledZaiko" 		value="<% cwStr(cfIIf(apblnEnabledZaiko, 1, 0)) %>">
<input type="hidden" id="hidSortOrder" 			value="<% cwStr(apintSortOrder) %>">
<input type="hidden" id="hidOutputCondition"    value="<% cwStr(aplngOutputCondition) %>">

<%  


End Sub


Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub
%>
