<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfk00/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_meisai.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'*              : Rev 16.10.31 タイムアウトエラー対応 by 末永
'*              : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'*              : Rev 19.8.7  レスポンス対応（暫定版） by 土井
'*              : Rev 19.9.24  No.19_026 レスポンス対応 by 川村
'*              : Rev 20.5.25  No.154 店舗を基準に設定する場合の「使用選択設定」の表示制御(help-5587) by 川村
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
	If apstrWkComType = CON_SIIRE Then
	    apintOrderbookKubun = P_CON_ORDERBOOK_KUBUN_HACCHU
	End If

    aplngCurrentPage			        = apRequestDataMap.GetInt("lngCurrentPage", 1)
    If (aplngCurrentPage <= 0) Then
        aplngCurrentPage = 1
    End If

    '画面入力の読込「検索基準区分（食材ベース／業態ベース／店舗ベース）」により分岐
    Call asGetRequestParametersFromInput()


    If apstrSourceId = "" Then
        Call csCollectOperationLog("検索実行")
    End If
    
    Call csOutputLogDebug("Main(kensakuLoad_meisai.asp)", "apdateKijunDate      = " & apdateKijunDate,      agblnDebugMode)
    Call csOutputLogDebug("Main(kensakuLoad_meisai.asp)", "apstrKigyoShokuzaiCd = " & apstrKigyoShokuzaiCd, agblnDebugMode)

    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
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
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        Call asCreateHtml_MeisaiSearch()
    Else
        Call asCreateHtml_MeisaiSearch_Error()
    End If
    Set apRequestDataMap = Nothing
    

Sub asGetRequestParametersFromInput()
'************************************************************************
'*  関数名      : Sub asGetRequestParametersFromInput()
'*  機能概要    : 画面からのパラメタ取得
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'*              : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
    Dim xstrSuffix
    xstrSuffix = ""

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
    aplngSiyoShokuzaiKubunValue         = apRequestDataMap.GetLng("hidSiyoShokuzaiKubun" & xstrSuffix, -1)
    aplngGyotaiEndSiyoKubunValue        = apRequestDataMap.GetLng("hidGyotaiEndSiyoKubun" & xstrSuffix, -1)
    aplngSiyoShokuzaiKubunValue_Shiiresaki         = apRequestDataMap.GetLng("hidSiyoShokuzaiKubunShiiresaki" & xstrSuffix, -1)

	aplngDisplayCount					= apRequestDataMap.GetLng("lngDisplayCount" & xstrSuffix, apRequestDataMap.GetLng("lngDisplayCount", P_CON_MAX_COUNT_DEFAULT))

	apstrKigyoShokuzaiCd				= apRequestDataMap.GetStrNullToDefault("strKigyoShokuzaiCd" & xstrSuffix, "")
    aplngSetteiTani(0)                  = apRequestDataMap.GetLng("intSetteiTani_0" & xstrSuffix, apRequestDataMap.GetLng("hidSetteiTani_0" & xstrSuffix, 1))
    aplngSetteiTani(1)                  = apRequestDataMap.GetLng("intSetteiTani_1" & xstrSuffix, apRequestDataMap.GetLng("hidSetteiTani_1" & xstrSuffix, 1))

	aplngKigyoCd						= apRequestDataMap.GetLng("lngKigyoCd" & xstrSuffix, apRequestDataMap.GetLng("hidKigyoCd", 0))
    '業態、店舗の「単一選択」時の値（それぞれ業態タブ、店舗タブでしか持たないためSuffixは固定）
    aplngGyotaiCd						= apRequestDataMap.GetLng("lngGyotaiCd" & "Gyotai", apRequestDataMap.GetLng("hidReuseGyotaiCd", 0))
    aplngTenpoCd						= apRequestDataMap.GetLng("lngTenpoCd" & "Tenpo", apRequestDataMap.GetLng("hidReuseTenpoCd", 0))

    '食材タブでの指定企業食材に対する企業仕入先CD
    aplngKigyoShiiresakiCd              = apRequestDataMap.GetLng("hidKigyoShiiresakiCd", 0)
        
    '業態タブ業態SELECTの要素数（仕入先ログイン時の業態無し企業用。業態タブ非表示時は、そもそも業態検索が動かない）
    aplngGyotaiOptionCount              = apRequestDataMap.GetLng("lngGyotaiOptionCount", 1)

    aplngEigyoshoCd                     = apRequestDataMap.GetLng("lngEigyoshoCd", 0)
	apstrGyotaiCdCSV					= apRequestDataMap.GetStrNullToDefault("lngGyotaiCd" & xstrSuffix, "")
	apstrChikuCdCSV						= apRequestDataMap.GetStrNullToDefault("lngChikuCd" & xstrSuffix, "")
    apstrTenpoCdCSV                     = apRequestDataMap.GetStrNullToDefault("lngTenpoCd" & xstrSuffix, "")
	apstrShiiresakiCdCSV	         	= apRequestDataMap.GetStrNullToDefault("lngShiiresakiCd" & xstrSuffix, "")
	apintSortOrder						= apRequestDataMap.GetInt("intSortOrder" & xstrSuffix, apRequestDataMap.GetLng("intSortOrder", cfIIf(aplngKensakuKijunKubun = P_CON_DISPLAY_SHOKUZAI_BASE, cfIIf(apstrWkComType = CON_SIIRE, P_CON_SORT_EIGYOSHO_TENPO_CD, P_CON_SORT_GYOTAI_TENPO_CD), P_CON_SORT_SHOKUZAI_CD)))

    aplngDaiBunruiCd                    = apRequestDataMap.GetLng("lngDaiBunruiCd" & xstrSuffix, 0)
    aplngChuBunruiCd                    = apRequestDataMap.GetLng("lngChuBunruiCd" & xstrSuffix, 0)
	apdateKijunDate						= apRequestDataMap.GetStrNullToDefault("dateKijunDate" & xstrSuffix, apRequestDataMap.GetStr("dateKijunDate"))
    apstrKigyoShokuzaiCdFrom     		= Trim(apRequestDataMap.GetStrNullToDefault("strKigyoShokuzaiCdFrom" & xstrSuffix, ""))
    apstrKigyoShokuzaiCdTo     		    = Trim(apRequestDataMap.GetStrNullToDefault("strKigyoShokuzaiCdTo" & xstrSuffix, ""))
    apstrShokuzaiName                   = Trim(apRequestDataMap.GetStrNullToDefault("strKigyoShokuzaiName" & xstrSuffix, ""))

    apintHacchuShiire                   = apRequestDataMap.GetInt("intHacchuShiire" & xstrSuffix, P_CON_TENPO_CONDITION_HACCHU_ZAIKO_ALL)
    apintChkNoTrade                     = apRequestDataMap.GetInt("chkNoTrade" & xstrSuffix, 0)
    apintZaikoTanaoroshi                = apRequestDataMap.GetInt("intZaikoTanaoroshi" & xstrSuffix, P_CON_TENPO_CONDITION_HACCHU_ZAIKO_ALL)
    apintChkZaikoTanaoroshiZero         = apRequestDataMap.GetInt("chkZaikoTanaoroshiZero" & xstrSuffix, 0)
    apintOBHacchu                       = apRequestDataMap.GetInt("intOBHacchu" & xstrSuffix, P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_ALL)
    apintOBZaiko                        = apRequestDataMap.GetInt("intOBZaiko" & xstrSuffix, P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_ALL)
	apstrGyotaiOBCSV    	         	= apRequestDataMap.GetStrNullToDefault("lngHacchuBunruiCd" & "Gyotai", "")
	apstrTenpoOBCSV    	         		= apRequestDataMap.GetStrNullToDefault("lngHacchuBunruiCd" & "Tenpo", "")
    apintChkTradeOnTenpo                = apRequestDataMap.GetInt("chkTradeOnTenpo" & xstrSuffix, 0)
	apintFcKubun						= apRequestDataMap.GetInt("intFCKubun" & xstrSuffix, P_CON_FC_KUBUN_ALL)

    aplngOutputCondition                = apRequestDataMap.GetLng("lngOutputCondition" & xstrSuffix, apRequestDataMap.GetLng("lngOutputCondition", P_CON_OUTPUT_CONDITION_SHOKUZAI))
    apstrSettingAllShoriMode            = apRequestDataMap.GetStrNullToDefault("strSettingAllShoriMode", "")
    apdateMeisaiDate                    = apRequestDataMap.GetStrNullToDefault("dateMeisaiDate", apdateKijunDate)

End Sub


Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'*              : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************

 	If apstrSourceId = "" Then

		'--------------------------------------------------------
		' 仕入先ログインかつ業態検索で業態無し企業選択時の処理
		'--------------------------------------------------------
        If apstrWkComType = CON_SIIRE Then
            If aplngKensakuKijunKubun = P_CON_DISPLAY_GYOTAI_BASE Or _
               (aplngKensakuKijunKubun = P_CON_DISPLAY_SHOKUZAI_BASE And aplngSetteiTani(0) = P_CON_SETTEI_TANI_ON) Then
                If aplngGyotaiOptionCount = 0 Then
                    'NOTFOUNDとして終了
                	aplngResultCode = G_CON_RESULT_CODE_NO_DATA
                    Exit Sub
                End If
            End If
        End If        

		'--------------------------------------------------------
		' 使用食材設定区分の取得
		'--------------------------------------------------------
        Dim xlngArgKigyoCd
        aplngSiyoShokuzaiKubunValue_Shiiresaki = P_CON_SIYO_SHOKUZAI_KUBUN_SIIRE_OFF
        If apstrWkComType = CON_HONBU Then
            '企業側
    	    xlngArgKigyoCd = aplngLogonKigyoCd
        ElseIf apstrWkComType = CON_SIIRE Then
    	    xlngArgKigyoCd = aplngKigyoCd
            '仕入先側は仕入先としての使用食材設定区分を取得する
		    If Not afGetSiyoShokuzaiKubun_Shiiresaki(aplngKigyoCd, aplngLogonShiiresakiCd) Then
			    Exit Sub
		    End If
        End If

		If Not afGetSiyoShokuzaiKubun(xlngArgKigyoCd) Then
			Exit Sub
		End If

		'--------------------------------------------------------
		' ワークテーブル内のデータ事前削除
		'--------------------------------------------------------
		If Not afDeleteWork_MeisaiSearch() Then
			Exit Sub
		End If


		'--------------------------------------------------------
		' 検索結果を全てワークテーブルに登録
		'--------------------------------------------------------
        '検索のオペレーションに合わせて、INSERT対象（業態のみ、店舗のみ、両方）を変える
        Select Case aplngKensakuKijunKubun
            Case P_CON_DISPLAY_SHOKUZAI_BASE
                '食材基準
                If aplngSetteiTani(0) = P_CON_SETTEI_TANI_ON Then
                    '業態選択ON
    	            If Not afInsertWork_MeisaiSearch_Gyotai() Then
			            Exit Sub
		            End If
                End If
                If aplngSetteiTani(1) = P_CON_SETTEI_TANI_ON Then
                    '店舗選択ON
		            If Not afInsertWork_MeisaiSearch_Tenpo() Then
			            Exit Sub
		            End If
                End If
            Case P_CON_DISPLAY_GYOTAI_BASE
                '業態基準
		        If Not afInsertWork_MeisaiSearch_Gyotai() Then
			        Exit Sub
		        End If
            Case P_CON_DISPLAY_TENPO_BASE 
                '店舗基準
		        If Not afInsertWork_MeisaiSearch_Tenpo() Then
			        Exit Sub
		        End If
        End Select

	    '--------------------------------------------------------
	    ' 仕入先業態単位設定不可ﾌﾗｸﾞの設定
	    '--------------------------------------------------------
        If apstrWkComType = CON_SIIRE Then
            '仕入先ログイン時
		    If Not afUpdateWork_GyotaiSetteiFukaFlag() Then
			    Exit Sub
		    End If
        End If

	    '--------------------------------------------------------
	    ' 画面指定に応じてワークテーブルの行番号と名称を更新
	    '--------------------------------------------------------
		If Not afUpdateWork_RowNumberAndNames() Then
			Exit Sub
		End If

        '--------------------------------------------------------
	    ' 使用実績有無フラグのセット
	    '--------------------------------------------------------
		If Not afUpdateWork_UseDataExistsFlag() Then
			Exit Sub
		End If

	    '--------------------------------------------------------
	    ' 検索条件用データを取得
        '--------------------------------------------------------
        If Not afGetKensakuJyokenData() Then
            Exit Sub
        End If
        If aplngKensakuKijunKubun = P_CON_DISPLAY_SHOKUZAI_BASE And apstrWkComType = CON_HONBU Then
            aplngKigyoShiiresakiCd = cLng(apKensakuJyokenInfo.RecordTbl(P_CON_IDX_LEFT_S_SHIIRESAKI_CD, 0))
        End If
		
	Else
		'--------------------------------------------------------
		' 画面の内容をワークテーブルに反映
		'--------------------------------------------------------
		If Not afUpdateWork_Input() Then
			Exit Sub
		End If
        '--------------------------------------------------------
		' 処理モードに応じてワークテーブルの更新（全終了/クリアボタン押下時）
		'--------------------------------------------------------
		If Not afUpdateWork_ShoriMode() Then
			Exit Sub
		End If
	End If
	
	'--------------------------------------------------------
	' 仕入先業態単位設定不可ﾌﾗｸﾞの確認
	'--------------------------------------------------------
    aplngGyotaiNoUseOnOff = 0
    If apstrWkComType = CON_SIIRE Then
        If Not afCheckGyotaiNoUseOnOff() Then
		    Exit Sub
	    End If
    End If

    '--------------------------------------------------------
	' 食材の取扱終了日設定ボタンの表示フラグを取得
	'--------------------------------------------------------
	If Not afGetWork_DisplayShokuzaiEndDateSetting() Then
		Exit Sub
	End If

	'--------------------------------------------------------
	' 明細表示用データを取得
	'--------------------------------------------------------
	If Not afGetWorkDataList() Then
		Exit Sub
	End If
	
    '--------------------------------------------------------
	' 確認メッセージ表示用の取扱終了日関連データを取得する
	'--------------------------------------------------------
	If Not afGetEndDateDataForAlert() Then
		Exit Sub
	End If

	If apstrSourceId = "" And aplngDataCount = 0 Then
		aplngResultCode = G_CON_RESULT_CODE_NO_DATA
	End If
    
End Sub


Function afDeleteWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afDeleteWork_MeisaiSearch
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xDBResult
	
	afDeleteWork_MeisaiSearch = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "DELETE FROM [WM_食材使用可否取扱終了設定] "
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
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'*              : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
 	Dim xSql
	Dim xParameterList
	Dim xDBResult
	Dim xArray
	Dim xIdx
    Dim xblnConnect_GyotaiNoUseShokuzai
    Dim xblnConnect_TenpoNoUseShokuzai
    Dim xstrWorkNot
    Dim xstrWorkUseKubun

    Dim xlngParameterKigyoCd
    Dim xlngWorkKigyoCd

    '企業CDは「本部ログイン」ならログイン企業CD、「仕入先ログイン」ならパラメタ指定企業CD（その他は無し）
    xlngParameterKigyoCd = aplngLogonKigyoCd
    If apstrWkComType = CON_SIIRE Then
        xlngParameterKigyoCd = aplngKigyoCd
    End If

	
	afInsertWork_MeisaiSearch_Tenpo = False
	
	Set xParameterList = New ParameterList
	'SQL文
    
    '--INSERT
    xSql = ""
    xSql = xSql & "INSERT INTO [WM_食材使用可否取扱終了設定] "
	xSql = xSql & "(  [SESSIONID] "
	xSql = xSql & " , [作成日時] "
	xSql = xSql & " , [サーバー名] "
	xSql = xSql & " , [企業CD] "
	xSql = xSql & " , [店舗CD] "
	xSql = xSql & " , [企業食材CD] "
	xSql = xSql & " , [業者食材CD] "
	xSql = xSql & " , [店舗名称] "
	xSql = xSql & " , [食材名称] "
	xSql = xSql & " , [食材ID] "
	xSql = xSql & " , [取扱終了日_食材ﾏｽﾀ] "
    xSql = xSql & " , [取扱終了日_食材ﾏｽﾀ編集] "
	xSql = xSql & " , [取扱終了日_店舗仕入先ﾏｽﾀ] "
	xSql = xSql & " , [店舗取扱終了日_発注仕入] "
	xSql = xSql & " , [店舗取扱終了日_発注仕入編集] "
	xSql = xSql & " , [店舗取扱終了日_在庫] "
	xSql = xSql & " , [店舗取扱終了日_在庫編集] "
	xSql = xSql & " , [業態取扱終了日_発注仕入] "
	xSql = xSql & " , [業態取扱終了日_発注仕入編集] "
	xSql = xSql & " , [業態取扱終了日_在庫] "
	xSql = xSql & " , [業態取扱終了日_在庫編集] "
	xSql = xSql & " , [仕入先CD] "
	xSql = xSql & " , [仕入先名称] "
	xSql = xSql & " , [配送部門CD] "
	xSql = xSql & " , [配送部門名称] "
	xSql = xSql & " , [営業所CD] "
	xSql = xSql & " , [営業所名称] "
	xSql = xSql & " , [業態CD] "
	xSql = xSql & " , [業態名称] "
	xSql = xSql & " , [業態不使用ﾌﾗｸﾞ] "
	xSql = xSql & " , [店舗不使用ﾌﾗｸﾞ] "
	xSql = xSql & " , [業態不使用ﾌﾗｸﾞ_編集] "
	xSql = xSql & " , [店舗不使用ﾌﾗｸﾞ_編集] "
	xSql = xSql & " , [行番号] "
	xSql = xSql & " , [発注分類_業店ﾌﾗｸﾞ] "
	xSql = xSql & " , [発注分類CD] "
	xSql = xSql & " , [発注分類名称] "
	xSql = xSql & " , [優先順位] "
	xSql = xSql & " , [地区CD] "
	xSql = xSql & " , [大分類CD] "
	xSql = xSql & " , [中分類CD] "
	xSql = xSql & " , [更新日] "
	xSql = xSql & " , [表示フラグ] "
	xSql = xSql & " , [仕入先業態単位設定不可ﾌﾗｸﾞ] "
	xSql = xSql & ") "

    '--SELECT
	xSql = xSql & "SELECT "
	xSql = xSql & " ? AS [SESSIONID]"
	xSql = xSql & ",? AS [作成日時]"
	xSql = xSql & ",? AS [サーバー名]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	Call xParameterList.AddVarchar(apstrServerName, 20)				'サーバー名, varchar(20)
    xSql = xSql & ", M_店舗.企業CD "
    xSql = xSql & ", M_店舗.店舗CD "
    xSql = xSql & ", M_企業食材.企業食材CD "
    xSql = xSql & ", ISNULL(M_業者企業食材.業者食材CD, '') AS 業者食材CD "
    xSql = xSql & ", M_店舗.店舗名称 "
    xSql = xSql & ", M_企業食材.企業食材名称 "
    xSql = xSql & ", CASE WHEN M_企業食材.半製品区分 <> 0 THEN 0 ELSE M_業者企業食材.食材ID END AS 食材ID "
    If apstrWkComType = CON_HONBU Then
        xSql = xSql & ", CASE WHEN M_企業食材.半製品区分 <> 0 THEN M_企業食材.半製品取扱終了日 ELSE M_業者企業食材.取扱終了日 END AS 取扱終了日_食材ﾏｽﾀ "
        xSql = xSql & ", CASE WHEN M_企業食材.半製品区分 <> 0 THEN M_企業食材.半製品取扱終了日 ELSE M_業者企業食材.取扱終了日 END AS 取扱終了日_食材ﾏｽﾀ編集 "
    Else
        xSql = xSql & ", CASE WHEN M_企業食材.半製品区分 <> 0 THEN M_企業食材.半製品取扱終了日 ELSE M_業者企業食材.業者取扱終了日 END AS 取扱終了日_食材ﾏｽﾀ "
        xSql = xSql & ", CASE WHEN M_企業食材.半製品区分 <> 0 THEN M_企業食材.半製品取扱終了日 ELSE M_業者企業食材.業者取扱終了日 END AS 取扱終了日_食材ﾏｽﾀ編集 "
    End If
    xSql = xSql & ", ISNULL(M_店舗仕入先選択.取引終了日, '9999/99/99') AS 取引終了日 "
    xSql = xSql & ", ISNULL(M_店舗別食材終了日設定.取扱終了日_発注仕入, '9999/99/99') AS 取扱終了日_発注仕入 "
    xSql = xSql & ", ISNULL(M_店舗別食材終了日設定.取扱終了日_発注仕入, '9999/99/99') AS 取扱終了日_発注仕入編集 "
    If apblnEnabledZaiko Then
        xSql = xSql & ", ISNULL(M_店舗別食材終了日設定.取扱終了日_在庫, '9999/99/99') AS 店舗取扱終了日_在庫 "
        xSql = xSql & ", ISNULL(M_店舗別食材終了日設定.取扱終了日_在庫, '9999/99/99') AS 店舗取扱終了日_在庫編集"
    Else
        xSql = xSql & ", '9999/99/99' AS 店舗取扱終了日_在庫 "
        xSql = xSql & ", '9999/99/99' AS 店舗取扱終了日_在庫編集 "
    End If
    xSql = xSql & ", ISNULL(M_業態別食材終了日設定.取扱終了日_発注仕入, '9999/99/99') AS 取扱終了日_発注仕入 "
    xSql = xSql & ", ISNULL(M_業態別食材終了日設定.取扱終了日_発注仕入, '9999/99/99') AS 取扱終了日_発注仕入編集"
    If apblnEnabledZaiko Then
        xSql = xSql & ", ISNULL(M_業態別食材終了日設定.取扱終了日_在庫, '9999/99/99') AS 業態取扱終了日_在庫 "
        xSql = xSql & ", ISNULL(M_業態別食材終了日設定.取扱終了日_在庫, '9999/99/99') AS 業態取扱終了日_在庫編集 "
    Else
        xSql = xSql & ", '9999/99/99' AS 業態取扱終了日_在庫 "
        xSql = xSql & ", '9999/99/99' AS 業態取扱終了日_在庫編集 "
    End If
    xSql = xSql & ", ISNULL(M_業者企業食材.業者CD, 0) AS 業者CD "
    xSql = xSql & ", ISNULL(M_仕入先.仕入先名称, '') AS 仕入先名称 "
    xSql = xSql & ", CASE WHEN M_企業食材.配送区分 = 0 THEN M_企業食材.配送部門CD ELSE ISNULL(M_配送店舗設定.配送部門CD, 0) END AS 配送部門CD "
    xSql = xSql & ", '' AS 配送部門名称 "   '配送部門名称は後程UPDATE
    If apstrWkComType = CON_SIIRE Then
        xSql = xSql & ", ISNULL(M_仕入先営業所設定.営業所CD, 0) AS 営業所CD "
        xSql = xSql & ", ISNULL(M_仕入先営業所.営業所名称, '') AS 営業所名称 "
    Else
        xSql = xSql & ", 0 AS 営業所CD "
        xSql = xSql & ", '' AS 営業所名称 "
    End If
    xSql = xSql & ", M_店舗.業態CD " 
    xSql = xSql & ", '' AS 業態名称 "       '業態名称は後程UPDATE
    If cLng(apSiyoShokuzaiKubun.RecordTbl(0, 0)) = P_CON_SIYO_SHOKUZAI_KUBUN_GYOTAI Then
        xSql = xSql & ", CASE WHEN WK_業態不使用食材.企業CD IS NULL THEN 0 ELSE 1 END AS 業態不使用ﾌﾗｸﾞ "
        xSql = xSql & ", 0 AS 店舗不使用ﾌﾗｸﾞ "
        xSql = xSql & ", CASE WHEN WK_業態不使用食材.企業CD IS NULL THEN 0 ELSE 1 END AS 業態不使用ﾌﾗｸﾞ_編集 "
        xSql = xSql & ", 0 AS 店舗不使用ﾌﾗｸﾞ_編集 "
    ElseIf cLng(apSiyoShokuzaiKubun.RecordTbl(0, 0)) = P_CON_SIYO_SHOKUZAI_KUBUN_TENPO Then
        xSql = xSql & ", 0 AS 業態不使用ﾌﾗｸﾞ "
        xSql = xSql & ", CASE WHEN WK_店舗不使用食材.企業CD IS NULL THEN 0 ELSE 1 END AS 店舗不使用ﾌﾗｸﾞ "
        xSql = xSql & ", 0 AS 業態不使用ﾌﾗｸﾞ_編集 "
        xSql = xSql & ", CASE WHEN WK_店舗不使用食材.企業CD IS NULL THEN 0 ELSE 1 END AS 店舗不使用ﾌﾗｸﾞ_編集 "
    Else
        xSql = xSql & ", CASE WHEN WK_業態不使用食材.企業CD IS NULL THEN 0 ELSE 1 END AS 業態不使用ﾌﾗｸﾞ "
        xSql = xSql & ", CASE WHEN WK_店舗不使用食材.企業CD IS NULL THEN 0 ELSE 1 END AS 店舗不使用ﾌﾗｸﾞ "
        xSql = xSql & ", CASE WHEN WK_業態不使用食材.企業CD IS NULL THEN 0 ELSE 1 END AS 業態不使用ﾌﾗｸﾞ_編集 "
        xSql = xSql & ", CASE WHEN WK_店舗不使用食材.企業CD IS NULL THEN 0 ELSE 1 END AS 店舗不使用ﾌﾗｸﾞ_編集 "
    End If
    xSql = xSql & ", 0 AS 行番号 "             '行番号は後程UPDATE
    xSql = xSql & ", 1 AS 発注分類_業店ﾌﾗｸﾞ "  '「1：店舗」固定
    If aplngOutputCondition = P_CON_OUTPUT_CONDITION_OB_AND_SHOKUZAI Or _
       apintSortOrder = P_CON_SORT_OB_PRIORITY Then
        xSql = xSql & ", ISNULL(WK_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD, 9999) AS 発注分類CD "
        xSql = xSql & ", ISNULL(WK_ｵｰﾀﾞﾌﾞｯｸ.発注分類名称, 'ｵｰﾀﾞｰﾌﾞｯｸ登録なし') AS 発注分類名称 "
        xSql = xSql & ", ISNULL(WK_ｵｰﾀﾞﾌﾞｯｸ.優先順位, 0) AS 優先順位 "
    Else
        xSql = xSql & ", 0 AS 発注分類CD "
        xSql = xSql & ", '' AS 発注分類名称 "
        xSql = xSql & ", 0 AS 優先順位 "
    End If
    xSql = xSql & ", M_店舗.地区CD "
	xSql = xSql & ", M_企業食材.大分類CD "
	xSql = xSql & ", M_企業食材.中分類CD "
	xSql = xSql & ", ISNULL( "
	xSql = xSql & "  CASE WHEN M_業者企業食材.[登録日付]     >= M_業者企業食材.[修正日付] AND M_業者企業食材.[登録日付]     >= M_業者企業食材.[企業反映日付] THEN M_業者企業食材.[登録日付] "
    xSql = xSql & "       WHEN M_業者企業食材.[修正日付]     >= M_業者企業食材.[登録日付] AND M_業者企業食材.[修正日付]     >= M_業者企業食材.[企業反映日付] THEN M_業者企業食材.[修正日付] "
    xSql = xSql & "       WHEN M_業者企業食材.[企業反映日付] >= M_業者企業食材.[登録日付] AND M_業者企業食材.[企業反映日付] >= M_業者企業食材.[修正日付]     THEN M_業者企業食材.[企業反映日付] "
    xSql = xSql & "  END, '') AS 更新日 "
    If aplngKensakuKijunKubun = P_CON_DISPLAY_SHOKUZAI_BASE And aplngSetteiTani(0) = P_CON_SETTEI_TANI_ON And aplngSetteiTani(1) = P_CON_SETTEI_TANI_OFF Or _
       aplngKensakuKijunKubun = P_CON_DISPLAY_GYOTAI_BASE Then
        '食材ベースで「業態」のみの場合、および業態ベースの場合は店舗のデータは「表示フラグを０」にセット
    	xSql = xSql & ", 0 AS 表示フラグ "
    Else
    	xSql = xSql & ", 1 AS 表示フラグ "
    End If
	xSql = xSql & ", 0 AS 仕入先業態単位設定不可ﾌﾗｸﾞ "

	'--FROM
	xSql = xSql & "FROM M_店舗 WITH(NOLOCK) "

	'--※店舗セレクトにて店舗選択有の場合のみ
	If apstrTenpoCdCSV  <> "" And (InStr("," & apstrTenpoCdCSV & ",", ",0,") = 0) Then
	    xSql = xSql & "  INNER JOIN( "
        If apstrWkComType = CON_HONBU Then
            xlngWorkKigyoCd = aplngLogonKigyoCd
            xSql = xSql & cfGetSelectedTenpoSubQuery_Param(SYS_PORTAL_ID_LOGIN_KBN_NORMAL, xlngWorkKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, apstrKitenDay, 0, apstrTenpoCdCSV, xParameterList)
        ElseIf apstrWkComType = CON_SIIRE Then
            xlngWorkKigyoCd = aplngKigyoCd
            xSql = xSql & "  SELECT 企業CD, 店舗CD FROM M_店舗 WK_JOIN店舗 WITH (NOLOCK) WHERE 企業CD = ? "
            Call xParameterList.AddNumeric(xlngParameterKigyoCd, 8, 0)			'企業CD, numeric(8, 0)
            xSql = xSql & "  AND 店舗CD IN ( "
		    xArray = Split(apstrTenpoCdCSV, ",")
		    For xIdx = 0 To UBound(xArray)
			    If xIdx > 0 Then
				    xSql = xSql & ","
			    End If
			    xSql = xSql & "?"
			    Call xParameterList.AddNumeric(xArray(xIdx), 4, 0)		        '店舗CD…Numeric(4, 0)
		    Next
		    xSql = xSql & ")"
        End If
	    xSql = xSql & "  ) AS WK_選択店舗 "
	    xSql = xSql & "    ON WK_選択店舗.企業CD = M_店舗.企業CD "
	    xSql = xSql & "   AND WK_選択店舗.店舗CD = M_店舗.店舗CD "
    End If

	xSql = xSql & "  INNER JOIN M_企業食材 WITH (NOLOCK) "
    xSql = xSql & "     ON  M_企業食材.企業CD = M_店舗.企業CD "

    If apstrWkComType = CON_SIIRE Then
    	xSql = xSql & "    AND M_企業食材.半製品区分 = 0"  '-- (食材)※仕入先ログイン時のみ
    End If

    '食材の絞込み（企業、地区、店舗単価一覧にHITするか、または半製品）はJOINで行い、仕入先ともリンクさせる
    xSql = xSql & "  LEFT JOIN M_食材企業単価一覧 WITH (NOLOCK)  "
    xSql = xSql & "    ON M_企業食材.企業CD = M_食材企業単価一覧.企業CD  "
    xSql = xSql & "    AND M_企業食材.企業食材CD = M_食材企業単価一覧.企業食材CD  "
    xSql = xSql & "    AND M_食材企業単価一覧.開始日 <= ?  "
    xSql = xSql & "    AND M_食材企業単価一覧.終了日 > ?  "
    Call xParameterList.AddVarchar(apdateKijunDate, 10)		'取引終了日, varchar(10)
    Call xParameterList.AddVarchar(apdateKijunDate, 10)		'取引終了日, varchar(10)
    xSql = xSql & "  LEFT JOIN M_食材店舗単価一覧 WITH (NOLOCK)  "
    xSql = xSql & "    ON M_店舗.企業CD = M_食材店舗単価一覧.企業CD  "
    xSql = xSql & "    AND M_店舗.店舗CD = M_食材店舗単価一覧.店舗CD  "
    xSql = xSql & "    AND M_企業食材.企業食材CD = M_食材店舗単価一覧.企業食材CD  "
    xSql = xSql & "    AND M_食材店舗単価一覧.開始日 <= ?  "
    xSql = xSql & "    AND M_食材店舗単価一覧.終了日 > ?  "
    Call xParameterList.AddVarchar(apdateKijunDate, 10)		'取引終了日, varchar(10)
    Call xParameterList.AddVarchar(apdateKijunDate, 10)		'取引終了日, varchar(10)
    xSql = xSql & "  LEFT JOIN M_食材地区単価一覧 WITH (NOLOCK)  "
    xSql = xSql & "    ON M_店舗.企業CD = M_食材地区単価一覧.企業CD  "
    xSql = xSql & "    AND M_店舗.地区CD = M_食材地区単価一覧.地区CD  "
    xSql = xSql & "    AND M_企業食材.企業食材CD = M_食材地区単価一覧.企業食材CD  "
    xSql = xSql & "    AND M_食材地区単価一覧.開始日 <= ?  "
    xSql = xSql & "    AND M_食材地区単価一覧.終了日 > ?  "
    Call xParameterList.AddVarchar(apdateKijunDate, 10)		'取引終了日, varchar(10)
    Call xParameterList.AddVarchar(apdateKijunDate, 10)		'取引終了日, varchar(10)

    If apstrWkComType = CON_HONBU Then
        '本部は半製品があるのでLEFTJOIN（業者企業食材に半製品はない）
    	xSql = xSql & "  LEFT JOIN M_業者企業食材 WITH (NOLOCK)  "
    Else
        '仕入先ログイン時は、業者CDでの絞込みが必要
	    xSql = xSql & "  INNER JOIN M_業者企業食材 WITH (NOLOCK)  "
    End If
	xSql = xSql & "    ON M_業者企業食材.企業CD = M_企業食材.企業CD  "
	xSql = xSql & "   AND M_業者企業食材.食材ID = "
    xSql = xSql & "        ISNULL(M_食材店舗単価一覧.食材ID "
    xSql = xSql & "        , ISNULL(M_食材地区単価一覧.食材ID "
    xSql = xSql & "          , ISNULL(M_食材企業単価一覧.食材ID, 0))) "

    If apstrWkComType = CON_SIIRE Then
        '仕入先ログイン時は、業者CDでの絞込みが必要
    	xSql = xSql & "   AND M_業者企業食材.業者CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'ログイン仕入先CD, numeric(8, 0)
    End If

	xSql = xSql & "  LEFT JOIN M_配送店舗設定 WITH (NOLOCK) "
	xSql = xSql & "    ON M_配送店舗設定.企業CD = M_店舗.企業CD "
	xSql = xSql & "   AND M_配送店舗設定.店舗CD=M_店舗.店舗CD "

	xSql = xSql & "  LEFT JOIN M_店舗仕入先選択 WITH (NOLOCK) "
	xSql = xSql & "    ON M_店舗仕入先選択.企業CD = M_店舗.企業CD "
	xSql = xSql & "   AND M_店舗仕入先選択.店舗CD = CASE WHEN M_企業食材.配送区分 = 1 AND ISNULL(M_配送店舗設定.配送部門CD, 0) <> 0 "
	xSql = xSql & "                                           THEN M_配送店舗設定.配送部門CD "
	xSql = xSql & "                                      WHEN M_企業食材.配送区分<>1 AND M_企業食材.配送部門CD <> 0 "
	xSql = xSql & "                                           THEN M_企業食材.配送部門CD "
	xSql = xSql & "                                      ELSE M_店舗.店舗CD "
	xSql = xSql & "                                 END "
	xSql = xSql & "   AND M_店舗仕入先選択.仕入先CD = M_業者企業食材.業者CD "

	xSql = xSql & "  LEFT  JOIN M_仕入先 WITH(NOLOCK) "
	xSql = xSql & "     ON M_仕入先.仕入先CD = M_業者企業食材.業者CD "

	'--仕入先ログインのみ
    If apstrWkComType = CON_SIIRE Then
	    xSql = xSql & "  LEFT JOIN M_仕入先営業所設定 WITH(NOLOCK) "
	    xSql = xSql & "    ON M_仕入先営業所設定.企業CD = M_店舗.企業CD "
	    xSql = xSql & "   AND M_仕入先営業所設定.店舗CD=M_店舗.店舗CD "
	    xSql = xSql & "   AND M_仕入先営業所設定.仕入先CD=M_業者企業食材.業者CD "
	    xSql = xSql & "  LEFT JOIN M_仕入先営業所 WITH(NOLOCK) "
	    xSql = xSql & "    ON M_仕入先営業所.仕入先CD = M_業者企業食材.業者CD "
	    xSql = xSql & "   AND M_仕入先営業所.営業所CD = M_仕入先営業所設定.営業所CD "
    End If

	'--使用食材設定区分が「0：業態、9：複合」
    xblnConnect_GyotaiNoUseShokuzai = False
    If cLng(apSiyoShokuzaiKubun.RecordTbl(0, 0)) = P_CON_SIYO_SHOKUZAI_KUBUN_GYOTAI Or cLng(apSiyoShokuzaiKubun.RecordTbl(0, 0)) = P_CON_SIYO_SHOKUZAI_KUBUN_HYBRID  Then
	    xSql = xSql & "  LEFT JOIN M_使用食材選択 AS WK_業態不使用食材 WITH (NOLOCK) "
	    xSql = xSql & "    ON WK_業態不使用食材.企業CD = M_店舗.企業CD "
	    xSql = xSql & "   AND WK_業態不使用食材.KeyCD = M_店舗.業態CD "
	    xSql = xSql & "   AND WK_業態不使用食材.企業食材CD = M_企業食材.企業食材CD "
	    xSql = xSql & "   AND WK_業態不使用食材.区分 = 0 "
        xblnConnect_GyotaiNoUseShokuzai = True
    End If

	'--使用食材設定区分が「1：店舗、9：複合」
    xblnConnect_TenpoNoUseShokuzai = False
    If cLng(apSiyoShokuzaiKubun.RecordTbl(0, 0)) = P_CON_SIYO_SHOKUZAI_KUBUN_TENPO Or cLng(apSiyoShokuzaiKubun.RecordTbl(0, 0)) = P_CON_SIYO_SHOKUZAI_KUBUN_HYBRID Then
	    xSql = xSql & "  LEFT JOIN M_使用食材選択 AS WK_店舗不使用食材 WITH (NOLOCK) "
	    xSql = xSql & "    ON WK_店舗不使用食材.企業CD = M_店舗.企業CD "
	    xSql = xSql & "   AND WK_店舗不使用食材.KeyCD = M_店舗.店舗CD "
	    xSql = xSql & "   AND WK_店舗不使用食材.企業食材CD = M_企業食材.企業食材CD "
	    xSql = xSql & "   AND WK_店舗不使用食材.区分 = 1 "
        xblnConnect_TenpoNoUseShokuzai = True
    End If

	xSql = xSql & "  LEFT JOIN M_店舗別食材終了日設定 WITH (NOLOCK) "
	xSql = xSql & "    ON M_店舗別食材終了日設定.企業CD = M_店舗.企業CD "
	xSql = xSql & "   AND M_店舗別食材終了日設定.店舗CD = M_店舗.店舗CD "
	xSql = xSql & "   AND M_店舗別食材終了日設定.企業食材CD =M_企業食材.企業食材CD "

	xSql = xSql & "  LEFT JOIN M_業態別食材終了日設定 WITH (NOLOCK) "
	xSql = xSql & "    ON M_業態別食材終了日設定.企業CD = M_店舗.企業CD "
	xSql = xSql & "   AND M_業態別食材終了日設定.業態CD = M_店舗.業態CD "
	xSql = xSql & "   AND M_業態別食材終了日設定.企業食材CD = M_企業食材.企業食材CD "
    
    '--出力条件「オーダーブック、食材単位」
    '  WK_ｵｰﾀﾞﾌﾞｯｸを使う場合に合わせて各条件を指定
    If aplngOutputCondition = P_CON_OUTPUT_CONDITION_OB_AND_SHOKUZAI Or _
       apintSortOrder = P_CON_SORT_OB_PRIORITY Then
	    xSql = xSql & "  LEFT JOIN (  "
	    xSql = xSql & "    SELECT M_ｵｰﾀﾞﾌﾞｯｸ.企業CD "
	    xSql = xSql & "          ,M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD AS KeyCD "
	    xSql = xSql & "          ,M_ｵｰﾀﾞﾌﾞｯｸ.食材CD "
	    xSql = xSql & "          ,M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD "
	    xSql = xSql & "          ,M_ｵｰﾀﾞﾌﾞｯｸ.優先順位 "
	    xSql = xSql & "          ,M_発注分類.発注分類名称 "
	    xSql = xSql & "          ,0 AS Key区分 "
	    xSql = xSql & "    FROM M_ｵｰﾀﾞﾌﾞｯｸ WITH(NOLOCK) "
	    xSql = xSql & "      LEFT JOIN M_発注分類 WITH(NOLOCK) "
	    xSql = xSql & "        ON M_発注分類.企業CD = M_ｵｰﾀﾞﾌﾞｯｸ.企業CD "
	    xSql = xSql & "       AND M_発注分類.店舗CD = M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD "
	    xSql = xSql & "       AND M_発注分類.発注分類CD = M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD "
	    xSql = xSql & "    WHERE M_ｵｰﾀﾞﾌﾞｯｸ.企業CD = ? "
        Call xParameterList.AddNumeric(xlngParameterKigyoCd, 8, 0)			'企業CD, numeric(8, 0)
	    xSql = xSql & "    UNION "
	    xSql = xSql & "    SELECT M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD "
	    xSql = xSql & "          ,M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD AS KeyCD "
	    xSql = xSql & "          ,M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD "
	    xSql = xSql & "          ,M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD "
	    xSql = xSql & "          ,M_業態ｵｰﾀﾞﾌﾞｯｸ.優先順位 "
	    xSql = xSql & "          ,M_業態発注分類.発注分類名称 "
	    xSql = xSql & "          ,1 AS Key区分 "
	    xSql = xSql & "    FROM M_業態ｵｰﾀﾞﾌﾞｯｸ WITH(NOLOCK) "
	    xSql = xSql & "      LEFT JOIN M_業態発注分類 WITH(NOLOCK) "
	    xSql = xSql & "        ON M_業態発注分類.企業CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD "
	    xSql = xSql & "       AND M_業態発注分類.業態CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD "
	    xSql = xSql & "       AND M_業態発注分類.発注分類CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD "
	    xSql = xSql & "    WHERE M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD = ? "
        Call xParameterList.AddNumeric(xlngParameterKigyoCd, 8, 0)			'企業CD, numeric(8, 0)
        xSql = xSql & "  ) AS WK_ｵｰﾀﾞﾌﾞｯｸ "
	    xSql = xSql & "    ON WK_ｵｰﾀﾞﾌﾞｯｸ.企業CD = M_店舗.企業CD "
	    xSql = xSql & "   AND WK_ｵｰﾀﾞﾌﾞｯｸ.KeyCD = CASE WHEN WK_ｵｰﾀﾞﾌﾞｯｸ.Key区分 = 0 THEN M_店舗.店舗CD "
	    xSql = xSql & "                                ELSE M_店舗.業態CD "
	    xSql = xSql & "                           END "
	    xSql = xSql & "   AND WK_ｵｰﾀﾞﾌﾞｯｸ.食材CD = M_企業食材.企業食材CD "
    End If

    '仕入先ログイン時は「企業仕入先に登録がある企業、仕入先」で絞り込む
    If apstrWkComType = CON_SIIRE Then
    	xSql = xSql & " INNER JOIN M_企業仕入先 WITH(NOLOCK) "
    	xSql = xSql & "    ON M_企業仕入先.企業CD = M_店舗.企業CD "
    	xSql = xSql & "   AND M_企業仕入先.仕入先CD = M_業者企業食材.業者CD "
    End If

	'--WHERE
	xSql = xSql & "WHERE "

	'--各行それぞれ条件あり（詳細設計要確認）
	xSql = xSql & "  M_店舗.企業CD = ? "    '--[ログイン企業CD]/[引継企業CD]
    Call xParameterList.AddNumeric(xlngParameterKigyoCd, 8, 0)			'企業CD, numeric(8, 0)

    '現地データに「半製品でないのにM_業者企業食材が無いもの」があるため、その対応
    xSql = xSql & " AND ( (M_企業食材.半製品区分 <> 0) OR "
    xSql = xSql & "       (M_企業食材.半製品区分 =  0 AND M_業者企業食材.食材ID IS NOT NULL) ) "

    '必須条件（店舗終了有無）
	If apstrTenpoCdCSV  <> "" And (InStr("," & apstrTenpoCdCSV & ",", ",0,") = 0) Then
        xSql = xSql & "  AND EXISTS ( "
        xSql = xSql & "    SELECT * FROM ("
        If apstrWkComType = CON_HONBU Then
            xSql = xSql & cfGetSelectedTenpoSubQuery_Param(SYS_PORTAL_ID_LOGIN_KBN_NORMAL, xlngParameterKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, apstrKitenDay, 0, apstrTenpoCdCSV, xParameterList)
        ElseIf apstrWkComType = CON_SIIRE Then
            xSql = xSql & "  SELECT 企業CD, 店舗CD FROM M_店舗 WK_JOIN店舗 WITH (NOLOCK) WHERE 企業CD = ? "
            Call xParameterList.AddNumeric(xlngParameterKigyoCd, 8, 0)			    '企業CD, numeric(8, 0)
            xSql = xSql & "  AND 店舗CD IN ( "
		    xArray = Split(apstrTenpoCdCSV, ",")
		    For xIdx = 0 To UBound(xArray)
			    If xIdx > 0 Then
				    xSql = xSql & "," 
			    End If
			    xSql = xSql & "?"
			    Call xParameterList.AddNumeric(xArray(xIdx), 4, 0)		        '店舗CD…Numeric(4, 0)
		    Next
		    xSql = xSql & ")"
        End If
        xSql = xSql & "    ) AS WK_選択店舗 "
        xSql = xSql & "    WHERE "
        xSql = xSql & "          WK_選択店舗.企業CD = M_店舗.企業CD "
        xSql = xSql & "      AND WK_選択店舗.店舗CD = M_店舗.店舗CD "
        xSql = xSql & "  ) "
    End If

    '必須条件（食材の配送設定有効）
    xSql = xSql & " AND (M_企業食材.[半製品区分] = 0 OR M_企業食材.[配送区分] = 1 OR M_企業食材.[配送部門CD] > 0) "

    If aplngKensakuKijunKubun = P_CON_DISPLAY_GYOTAI_BASE Then
    	xSql = xSql & "  AND M_店舗.業態CD = ? "                           '--[引継業態CD]
    	Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)		'業態CD, numeric(4, 0)
    End If

    If aplngKensakuKijunKubun = P_CON_DISPLAY_SHOKUZAI_BASE Then
        If apintFcKubun = P_CON_FC_KUBUN_DIRECT Or apintFcKubun = P_CON_FC_KUBUN_FC Then
        	xSql = xSql & "  AND M_店舗.真FC区分 = ? "
            Call xParameterList.AddNumeric(apintFcKubun, 1, 0)		    'FC区分, numeric(1, 0)    0または1
        End If
    End If

	If apstrGyotaiCdCSV <> "" And (InStr("," & apstrGyotaiCdCSV & ",", ",0,") = 0) Then
		xSql = xSql & " AND M_店舗.[業態CD] IN ("
		xArray = Split(apstrGyotaiCdCSV, ",")
		For xIdx = 0 To UBound(xArray)
			If xIdx > 0 Then
				xSql = xSql & ","
			End If
			xSql = xSql & "?"
			Call xParameterList.AddNumeric(xArray(xIdx), 4, 0)		'業態CD…Numeric(4, 0)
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
			Call xParameterList.AddNumeric(xArray(xIdx), 4, 0)		'地区CD…Numeric(4, 0)
		Next
		xSql = xSql & ")"
	End If

	If apstrShiiresakiCdCSV <> "" And (InStr("," & apstrShiiresakiCdCSV & ",", ",0,") = 0) Then
		xSql = xSql & " AND M_業者企業食材.[業者CD] IN ("
		xArray = Split(apstrShiiresakiCdCSV, ",")
		For xIdx = 0 To UBound(xArray)
			If xIdx > 0 Then
				xSql = xSql & ","
			End If
			xSql = xSql & "?"
			Call xParameterList.AddNumeric(xArray(xIdx), 8, 0)		'仕入先CD…Numeric(8, 0)
		Next
		xSql = xSql & ")"
	End If

    '店舗時のみ、画面選択営業所の絞込みを行う
    If aplngKensakuKijunKubun = P_CON_DISPLAY_SHOKUZAI_BASE Then
        '営業所CDの指定は食材指定時のみのため、絞込も食材指定時のみ
        If aplngEigyoshoCd <> 0 Then
    	    xSql = xSql & "  AND M_仕入先営業所設定.営業所CD = ? "
		    Call xParameterList.AddNumeric(aplngEigyoshoCd, 8, 0)		'営業所CD…Numeric(8, 0)
        End If
    End If

    If aplngDaiBunruiCd <> 0 Then
    	xSql = xSql & "  AND M_企業食材.大分類CD = ? "
		Call xParameterList.AddNumeric(aplngDaiBunruiCd, 4, 0)		'大分類CD…Numeric(4, 0)
    End If

    If aplngChuBunruiCd <> 0 Then
    	xSql = xSql & "  AND M_企業食材.中分類CD = ? "
		Call xParameterList.AddNumeric(aplngChuBunruiCd, 4, 0)		'中分類CD…Numeric(4, 0)
    End If

    If aplngKensakuKijunKubun = P_CON_DISPLAY_SHOKUZAI_BASE Then
    	xSql = xSql & "  AND M_企業食材.企業食材CD = ? "
    	Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)	    '企業食材CD…Varchar(13)
    End If

    If apstrKigyoShokuzaiCdFrom <> "" Then
    	xSql = xSql & "  AND M_企業食材.企業食材CD >= ? "
    	Call xParameterList.AddVarchar(apstrKigyoShokuzaiCdFrom, 13)		'企業食材CD…Varchar(13)
    End If

    If apstrKigyoShokuzaiCdTo <> "" Then
    	xSql = xSql & "  AND M_企業食材.企業食材CD <= ? "
    	Call xParameterList.AddVarchar(apstrKigyoShokuzaiCdTo, 13)		    '企業食材CD…Varchar(13)
    End If

    If apstrShokuzaiName <> "" Then
	    xSql = xSql & "  AND (M_企業食材.企業食材名称 like ? "
    	Call xParameterList.AddVarchar("%" & apstrShokuzaiName & "%", 52)		    '食材名…Varchar(50+2)
	    xSql = xSql & "    OR M_企業食材.企業食材ｶﾅ名称 like ? "
    	Call xParameterList.AddVarchar("%" & apstrShokuzaiName & "%", 52)		    '食材名…Varchar(50+2)
        If apstrWkComType = CON_SIIRE Then
	        xSql = xSql & "    OR M_業者企業食材.業者食材名称 like ? "
        	Call xParameterList.AddVarchar("%" & apstrShokuzaiName & "%", 52)		    '食材名…Varchar(50+2)
	        xSql = xSql & "    OR M_業者企業食材.業者食材ｶﾅ名称 like ? "
        	Call xParameterList.AddVarchar("%" & apstrShokuzaiName & "%", 52)		    '食材名…Varchar(50+2)
        End If
	    xSql = xSql & "  ) "
    End If

	'--発注仕入が全店舗（食材）でない場合
    If apintHacchuShiire <> P_CON_TENPO_CONDITION_HACCHU_ZAIKO_ALL Then
	    '--　利用可能店舗（食材）の場合はAND（条件）
	    '--　利用不可店舗（食材）の場合はAND NOT（条件）
        If apintHacchuShiire = P_CON_TENPO_CONDITION_HACCHU_ZAIKO_CANUSE Then
            xstrWorkNot = ""
        Else
            xstrWorkNot = " NOT "
        End If
	    xSql = xSql & "  AND " & xstrWorkNot & " ( "
	    '--WKをJOINした場合のみの条件
        If xblnConnect_GyotaiNoUseShokuzai Then
	        xSql = xSql & "        WK_業態不使用食材.企業CD IS NULL AND "
        End If
        If xblnConnect_TenpoNoUseShokuzai Then
	        xSql = xSql & "        WK_店舗不使用食材.企業CD IS NULL AND "
        End If
	    xSql = xSql & "        CASE WHEN M_企業食材.半製品区分 = 0 THEN M_業者企業食材.取扱開始日 "
	    xSql = xSql & "             ELSE M_企業食材.半製品取扱開始日  "
	    xSql = xSql & "        END <= ? "
    	Call xParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
	    xSql = xSql & "    AND CASE WHEN M_企業食材.半製品区分 = 0 THEN M_業者企業食材.取扱終了日 "
	    xSql = xSql & "             ELSE M_企業食材.半製品取扱終了日  "
	    xSql = xSql & "        END >= ? "
	    Call xParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
	    xSql = xSql & "    AND ISNULL(M_店舗仕入先選択.取引終了日, CASE WHEN M_企業食材.半製品区分 = 0 THEN '0000/00/00' ELSE '9999/99/99' END ) >= ? "
	    Call xParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
	    xSql = xSql & "    AND ISNULL(M_店舗別食材終了日設定.取扱終了日_発注仕入, '9999/99/99') >= ? "
    	Call xParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
	    xSql = xSql & "    AND ISNULL(M_業態別食材終了日設定.取扱終了日_発注仕入, '9999/99/99') >= ? "
    	Call xParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
	    xSql = xSql & "    AND ((M_企業食材.半製品区分 = 0 AND M_業者企業食材.企業反映日付 IS NOT NULL AND M_業者企業食材.企業反映日付 <> '') OR "
	    xSql = xSql & "         (M_企業食材.半製品区分 = 1) )  "
	    xSql = xSql & "  ) "
    End If
	'--※「取引が無い店舗を出力しない」が選択されている場合
    If apintChkNoTrade = 1 Then
	    xSql = xSql & "  AND ( "
	    xSql = xSql & "      M_店舗仕入先選択.仕入先CD IS NOT NULL  "
	    xSql = xSql & "   OR (M_企業食材.半製品区分 = 1 AND CASE WHEN M_企業食材.配送区分 = 1 THEN M_配送店舗設定.配送部門CD "
	    xSql = xSql & "                                          ELSE M_企業食材.配送部門CD "
	    xSql = xSql & "                                     END  <> 0 ) "
	    xSql = xSql & "  ) "
	    xSql = xSql & "  AND M_店舗仕入先選択.取引終了日 >= ? "
        Call xParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
    End If

	'--※在庫棚卸が全店舗（食材）でない場合
    If apintZaikoTanaoroshi <> P_CON_TENPO_CONDITION_HACCHU_ZAIKO_ALL Then
	    '--　利用可能店舗（食材）の場合はAND（条件） "
	    '--　利用不可店舗（食材）の場合はAND NOT（条件） "
        If apintZaikoTanaoroshi = P_CON_TENPO_CONDITION_HACCHU_ZAIKO_CANUSE Then
            xstrWorkNot = ""
        Else
            xstrWorkNot = " NOT "
        End If
	    xSql = xSql & "  AND " & xstrWorkNot & " ( "
	    '--WKをJOINした場合のみの条件
        If xblnConnect_GyotaiNoUseShokuzai Then
	        xSql = xSql & "        WK_業態不使用食材.企業CD IS NULL AND "
        End If
	    If xblnConnect_TenpoNoUseShokuzai Then
	        xSql = xSql & "        WK_店舗不使用食材.企業CD IS NULL AND "
        End If
	    xSql = xSql & "        ISNULL(M_店舗別食材終了日設定.取扱終了日_在庫, '9999/99/99') >= ? "
    	Call xParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
	    xSql = xSql & "    AND ISNULL(M_業態別食材終了日設定.取扱終了日_在庫, '9999/99/99') >= ? "
    	Call xParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
	    xSql = xSql & "    AND (M_業者企業食材.企業反映日付 IS NOT NULL AND M_業者企業食材.企業反映日付 <> '') "
	    xSql = xSql & "  ) "
    End If

	'--※「現時点で在庫数=0の店舗/食材のみ出力」が選択されている場合のみ
    If apintChkZaikoTanaoroshiZero = 1 Then
	    xSql = xSql & "  AND NOT EXISTS ( "
	    xSql = xSql & "    SELECT *  "
	    xSql = xSql & "    FROM  VG_在庫_店舗単位 WITH(NOLOCK) "
	    xSql = xSql & "    WHERE VG_在庫_店舗単位.企業CD = M_店舗.企業CD "
	    xSql = xSql & "      AND VG_在庫_店舗単位.店舗CD = M_店舗.店舗CD "
	    xSql = xSql & "      AND VG_在庫_店舗単位.企業食材CD = M_企業食材.企業食材CD "
	    xSql = xSql & "      AND (VG_在庫_店舗単位.翌月末理論在庫数 <> 0) "
	    xSql = xSql & "  ) "
    End If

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

    '--業態ベースの検索時は業態のOBセレクトBOX、店舗ベースの場合は店舗のOBセレクトBOXを使用
    If aplngKensakuKijunKubun = P_CON_DISPLAY_GYOTAI_BASE Then
	    '--※業態OB選択時のみ
	    If apstrGyotaiOBCSV <> "" And (InStr("," & apstrGyotaiOBCSV & ",", ",0,") = 0) And _
           apintOBHacchu <> P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_NOTREGISTER          And _
           (apintOBZaiko <> P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_NOTREGISTER Or apblnEnabledZaiko = false) Then
	        xSql = xSql & "  AND EXISTS ( "
	        xSql = xSql & "    SELECT * FROM M_業態ｵｰﾀﾞﾌﾞｯｸ WITH (NOLOCK) "
	        xSql = xSql & "    WHERE M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD = M_店舗.企業CD "
	        xSql = xSql & "      AND M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD = M_店舗.業態CD "
	        xSql = xSql & "      AND M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD = M_企業食材.企業食材CD "
	        xSql = xSql & "      AND M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD in ( "
    	    xArray = Split(apstrGyotaiOBCSV, ",")
		    For xIdx = 0 To UBound(xArray)
			    If xIdx > 0 Then
				    xSql = xSql & ","
			    End If
			    xSql = xSql & "?"
			    Call xParameterList.AddNumeric(xArray(xIdx), 4, 0)		'発注分類CD…Numeric(4, 0)
		    Next
            xSql = xSql & "    ) "
	        xSql = xSql & "  ) "
        End If

        If aplngOutputCondition = P_CON_OUTPUT_CONDITION_OB_AND_SHOKUZAI Or _
           apintSortOrder = P_CON_SORT_OB_PRIORITY Then
            '指定した発注分類のみに絞り込む
	        xSql = xSql & "      AND WK_ｵｰﾀﾞﾌﾞｯｸ.Key区分 = 1 "
	        xSql = xSql & "      AND WK_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD in ( "
    	    xArray = Split(apstrGyotaiOBCSV, ",")
		    For xIdx = 0 To UBound(xArray)
			    If xIdx > 0 Then
				    xSql = xSql & ","
			    End If
			    xSql = xSql & "?"
			    Call xParameterList.AddNumeric(xArray(xIdx), 4, 0)		'発注分類CD…Numeric(4, 0)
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
			        Call xParameterList.AddNumeric(xarrTenpoOBCSV_Gyotai(xIdx), 4, 0)		'発注分類CD…Numeric(4, 0)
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
			            Call xParameterList.AddNumeric(xarrTenpoOBCSV_Gyotai(xIdx), 4, 0)		'発注分類CD…Numeric(4, 0)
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
			        Call xParameterList.AddNumeric(xarrTenpoOBCSV_Tenpo(xIdx), 4, 0)		'発注分類CD…Numeric(4, 0)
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
			            Call xParameterList.AddNumeric(xarrTenpoOBCSV_Tenpo(xIdx), 4, 0)		'発注分類CD…Numeric(4, 0)
		            Next
	                xSql = xSql & "  ) "
                End If

            End If

            If xSqlOB <> "" Then
                xSql = xSql & " AND ( " & xSqlOB & " ) "
            End If
        End If

    End If

	'--※仕入先ログイン・「自営業所と取引のある店舗のみ表示」選択時のみ "
    If apintChkTradeOnTenpo = 1 Then
	    xSql = xSql & "  AND M_仕入先営業所設定.営業所CD = ? "
		Call xParameterList.AddNumeric(aplngLogonEigyoshoCd, 8, 0)	'営業所CD, numeric(8, 0)
    End If

    'タイムアウト120秒設定
    xParameterList.CommandTimeout = SQL_TIMEOUT
    Call csOutputLogDebug("afInsertWork_MeisaiSearch_Tenpo(kensakuLoad_meisai.asp)", "タイムアウト値：xParameterList.CommandTimeout = " & xParameterList.CommandTimeout, agblnDebugMode)
    
	'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_MeisaiSearch_Tenpo(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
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

Function afInsertWork_MeisaiSearch_Gyotai()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch_Gyotai
'*  機能概要    : 検索結果をワークテーブルに登録（業態ベース）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'*              : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
 	Dim xSql
	Dim xParameterList
	Dim xDBResult
	Dim xArray
	Dim xIdx
    Dim xblnConnect_GyotaiNoUseShokuzai 
    Dim xstrWorkNot
    Dim xstrWorkUseKubun

	afInsertWork_MeisaiSearch_Gyotai = False
	
	Set xParameterList = New ParameterList
	'SQL文
    
    '--INSERT
    xSql = ""
    xSql = xSql & "INSERT INTO [WM_食材使用可否取扱終了設定] "
	xSql = xSql & "(  [SESSIONID] "
	xSql = xSql & " , [作成日時] "
	xSql = xSql & " , [サーバー名] "
	xSql = xSql & " , [企業CD] "
	xSql = xSql & " , [店舗CD] "
	xSql = xSql & " , [企業食材CD] "
	xSql = xSql & " , [業者食材CD] "
	xSql = xSql & " , [店舗名称] "
	xSql = xSql & " , [食材名称] "
	xSql = xSql & " , [食材ID] "
	xSql = xSql & " , [取扱終了日_食材ﾏｽﾀ] "
    xSql = xSql & " , [取扱終了日_食材ﾏｽﾀ編集] "
	xSql = xSql & " , [取扱終了日_店舗仕入先ﾏｽﾀ] "
	xSql = xSql & " , [店舗取扱終了日_発注仕入] "
	xSql = xSql & " , [店舗取扱終了日_発注仕入編集] "
	xSql = xSql & " , [店舗取扱終了日_在庫] "
	xSql = xSql & " , [店舗取扱終了日_在庫編集] "
	xSql = xSql & " , [業態取扱終了日_発注仕入] "
	xSql = xSql & " , [業態取扱終了日_発注仕入編集] "
	xSql = xSql & " , [業態取扱終了日_在庫] "
	xSql = xSql & " , [業態取扱終了日_在庫編集] "
	xSql = xSql & " , [仕入先CD] "
	xSql = xSql & " , [仕入先名称] "
	xSql = xSql & " , [配送部門CD] "
	xSql = xSql & " , [配送部門名称] "
	xSql = xSql & " , [営業所CD] "
	xSql = xSql & " , [営業所名称] "
	xSql = xSql & " , [業態CD] "
	xSql = xSql & " , [業態名称] "
	xSql = xSql & " , [業態不使用ﾌﾗｸﾞ] "
	xSql = xSql & " , [店舗不使用ﾌﾗｸﾞ] "
	xSql = xSql & " , [業態不使用ﾌﾗｸﾞ_編集] "
	xSql = xSql & " , [店舗不使用ﾌﾗｸﾞ_編集] "
	xSql = xSql & " , [行番号] "
	xSql = xSql & " , [発注分類_業店ﾌﾗｸﾞ] "
	xSql = xSql & " , [発注分類CD] "
	xSql = xSql & " , [発注分類名称] "
	xSql = xSql & " , [優先順位] "
	xSql = xSql & " , [地区CD] "
	xSql = xSql & " , [大分類CD] "
	xSql = xSql & " , [中分類CD] "
	xSql = xSql & " , [更新日] "
	xSql = xSql & " , [表示フラグ] "
	xSql = xSql & " , [仕入先業態単位設定不可ﾌﾗｸﾞ] "
	xSql = xSql & ") "

    '--SELECT
	xSql = xSql & "SELECT "
	xSql = xSql & " ? AS [SESSIONID]"
	xSql = xSql & ",? AS [作成日時]"
	xSql = xSql & ",? AS [サーバー名]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	Call xParameterList.AddVarchar(apstrServerName, 20)				'サーバー名, varchar(20)
    xSql = xSql & ", M_業態.企業CD "
    xSql = xSql & ", 0 AS 店舗CD "
    xSql = xSql & ", M_企業食材.企業食材CD "
    xSql = xSql & ", ISNULL(M_業者企業食材.業者食材CD, '') AS 業者食材CD "
    xSql = xSql & ", '' AS 店舗名称 "
    xSql = xSql & ", M_企業食材.企業食材名称 "
    xSql = xSql & ", CASE WHEN M_企業食材.半製品区分 <> 0 THEN 0 ELSE M_業者企業食材.食材ID END AS 食材ID "
    If apstrWkComType = CON_HONBU Then
        xSql = xSql & ", CASE WHEN M_企業食材.半製品区分 <> 0 THEN '9999/99/99' ELSE M_業者企業食材.取扱終了日 END AS 取扱終了日_食材ﾏｽﾀ "
        xSql = xSql & ", CASE WHEN M_企業食材.半製品区分 <> 0 THEN '9999/99/99' ELSE M_業者企業食材.取扱終了日 END AS 取扱終了日_食材ﾏｽﾀ編集 "
    Else
        xSql = xSql & ", CASE WHEN M_企業食材.半製品区分 <> 0 THEN '9999/99/99' ELSE M_業者企業食材.業者取扱終了日 END AS 取扱終了日_食材ﾏｽﾀ "
        xSql = xSql & ", CASE WHEN M_企業食材.半製品区分 <> 0 THEN '9999/99/99' ELSE M_業者企業食材.業者取扱終了日 END AS 取扱終了日_食材ﾏｽﾀ編集 "
    End If
    xSql = xSql & ", '9999/99/99' AS 取引終了日 "
    xSql = xSql & ", '9999/99/99' AS 取扱終了日_発注仕入 "
    xSql = xSql & ", '9999/99/99' AS 取扱終了日_発注仕入編集 "
    xSql = xSql & ", '9999/99/99' AS 店舗取扱終了日_在庫 "
    xSql = xSql & ", '9999/99/99' AS 店舗取扱終了日_在庫編集 "
    xSql = xSql & ", ISNULL(M_業態別食材終了日設定.取扱終了日_発注仕入, '9999/99/99') AS 取扱終了日_発注仕入 "
    xSql = xSql & ", ISNULL(M_業態別食材終了日設定.取扱終了日_発注仕入, '9999/99/99') AS 取扱終了日_発注仕入編集"
    If apblnEnabledZaiko Then
        xSql = xSql & ", ISNULL(M_業態別食材終了日設定.取扱終了日_在庫, '9999/99/99') AS 業態取扱終了日_在庫 "
        xSql = xSql & ", ISNULL(M_業態別食材終了日設定.取扱終了日_在庫, '9999/99/99') AS 業態取扱終了日_在庫編集 "
    Else
        xSql = xSql & ", '9999/99/99' AS 業態取扱終了日_在庫 "
        xSql = xSql & ", '9999/99/99' AS 業態取扱終了日_在庫編集 "
    End If
    xSql = xSql & ", ISNULL(M_業者企業食材.業者CD, 0) AS 業者CD "
    xSql = xSql & ", ISNULL(M_仕入先.仕入先名称, '') AS 仕入先名称 "
    xSql = xSql & ", 0 AS 配送部門CD "
    xSql = xSql & ", '' AS 配送部門名称 "
    xSql = xSql & ", 0 AS 営業所CD "
    xSql = xSql & ", '' AS 営業所名称 "
    xSql = xSql & ", M_業態.業態CD " 
    xSql = xSql & ", M_業態.業態名称 "
    If cLng(apSiyoShokuzaiKubun.RecordTbl(0, 0)) = P_CON_SIYO_SHOKUZAI_KUBUN_GYOTAI Or cLng(apSiyoShokuzaiKubun.RecordTbl(0, 0)) = P_CON_SIYO_SHOKUZAI_KUBUN_HYBRID  Then
        xSql = xSql & ", CASE WHEN WK_業態不使用食材.企業CD IS NULL THEN 0 ELSE 1 END AS 業態不使用ﾌﾗｸﾞ "
        xSql = xSql & ", 0 AS 店舗不使用ﾌﾗｸﾞ "
        xSql = xSql & ", CASE WHEN WK_業態不使用食材.企業CD IS NULL THEN 0 ELSE 1 END AS 業態不使用ﾌﾗｸﾞ_編集 "
        xSql = xSql & ", 0 AS 店舗不使用ﾌﾗｸﾞ_編集 "
    Else 
        xSql = xSql & ", 0 AS 業態不使用ﾌﾗｸﾞ "
        xSql = xSql & ", 0 AS 店舗不使用ﾌﾗｸﾞ "
        xSql = xSql & ", 0 AS 業態不使用ﾌﾗｸﾞ_編集 "
        xSql = xSql & ", 0 AS 店舗不使用ﾌﾗｸﾞ_編集 "
    End If
    xSql = xSql & ", 0 AS 行番号 "             '行番号は後程UPDATE
    xSql = xSql & ", 0 AS 発注分類_業店ﾌﾗｸﾞ "
    If aplngOutputCondition = P_CON_OUTPUT_CONDITION_OB_AND_SHOKUZAI Or _
       apintSortOrder = P_CON_SORT_OB_PRIORITY Then
        xSql = xSql & ", ISNULL(WK_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD, 9999) AS 発注分類CD "
        xSql = xSql & ", ISNULL(WK_ｵｰﾀﾞﾌﾞｯｸ.発注分類名称, 'ｵｰﾀﾞｰﾌﾞｯｸ登録なし') AS 発注分類名称 "
        xSql = xSql & ", ISNULL(WK_ｵｰﾀﾞﾌﾞｯｸ.優先順位, 0) AS 優先順位 "
   Else
        xSql = xSql & ", 0 AS 発注分類CD "
        xSql = xSql & ", '' AS 発注分類名称 "
        xSql = xSql & ", 0 AS 優先順位 "
    End If
    xSql = xSql & ", 0 AS 地区CD "
	xSql = xSql & ", 0 AS 大分類CD "
	xSql = xSql & ", 0 AS 中分類CD "
	xSql = xSql & ", ISNULL( "
	xSql = xSql & "  CASE WHEN M_業者企業食材.[登録日付]     >= M_業者企業食材.[修正日付] AND M_業者企業食材.[登録日付]     >= M_業者企業食材.[企業反映日付] THEN M_業者企業食材.[登録日付] "
    xSql = xSql & "       WHEN M_業者企業食材.[修正日付]     >= M_業者企業食材.[登録日付] AND M_業者企業食材.[修正日付]     >= M_業者企業食材.[企業反映日付] THEN M_業者企業食材.[修正日付] "
    xSql = xSql & "       WHEN M_業者企業食材.[企業反映日付] >= M_業者企業食材.[登録日付] AND M_業者企業食材.[企業反映日付] >= M_業者企業食材.[修正日付]     THEN M_業者企業食材.[企業反映日付] "
    xSql = xSql & "  END, '') AS 更新日 "
    xSql = xSql & ", 1 AS 表示フラグ "
	xSql = xSql & ", 0 AS 仕入先業態単位設定不可ﾌﾗｸﾞ "
    '--FROM
	xSql = xSql & "FROM M_業態 WITH (NOLOCK) "
	
    '--条件なしINNERJOIN
	xSql = xSql & "INNER JOIN M_企業食材 WITH(NOLOCK) "
	xSql = xSql & "   ON M_企業食材.企業CD=M_業態.企業CD "
    If apstrWkComType = CON_SIIRE Then
	    xSql = xSql & "  AND M_企業食材.半製品区分 = 0 "
    End If
    	
    '業態も本部ログイン時は半製品のためにLEFTJOIN
    If apstrWkComType = CON_HONBU Then
    	xSql = xSql & "LEFT JOIN M_業者企業食材 WITH (NOLOCK) "
    Else
        xSql = xSql & "INNER JOIN M_業者企業食材 WITH (NOLOCK) "
    End If
	xSql = xSql & "  ON M_業者企業食材.企業CD = M_業態.企業CD "
	xSql = xSql & " AND M_業者企業食材.食材ID = CASE WHEN M_企業食材.新仕入先開始日 <> '9999/99/99' AND M_企業食材.新仕入先開始日 <= ? THEN M_企業食材.新食材ID "
	xSql = xSql & "                                  ELSE M_企業食材.旧食材ID  "
	xSql = xSql & "                             END "
    Call xParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)

    '仕入先ログイン時は「ログイン仕入先CD」での絞込が必要
    If apstrWkComType = CON_SIIRE Then
    	xSql = xSql & " AND M_業者企業食材.業者CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'ログイン仕入先CD, numeric(8, 0)
    End If
    
    xSql = xSql & "LEFT  JOIN M_仕入先 WITH(NOLOCK) "
	xSql = xSql & "    ON M_仕入先.仕入先CD = M_業者企業食材.業者CD "

    '--使用食材設定区分が「0：業態、9：複合
    xblnConnect_GyotaiNoUseShokuzai = False
    If cLng(apSiyoShokuzaiKubun.RecordTbl(0, 0)) = P_CON_SIYO_SHOKUZAI_KUBUN_GYOTAI Or cLng(apSiyoShokuzaiKubun.RecordTbl(0, 0)) = P_CON_SIYO_SHOKUZAI_KUBUN_HYBRID  Then
	    xSql = xSql & "LEFT JOIN M_使用食材選択 AS WK_業態不使用食材 WITH(NOLOCK) "
	    xSql = xSql & "  ON WK_業態不使用食材.企業CD = M_業態.企業CD "
	    xSql = xSql & " AND WK_業態不使用食材.KeyCD = M_業態.業態CD "
	    xSql = xSql & " AND WK_業態不使用食材.企業食材CD = M_企業食材.企業食材CD "
	    xSql = xSql & " AND WK_業態不使用食材.区分 = 0 "
        xblnConnect_GyotaiNoUseShokuzai = True
    End If

	'--条件なしLEFTJOIN
	xSql = xSql & "LEFT JOIN M_業態別食材終了日設定 WITH (NOLOCK) "
	xSql = xSql & "  ON M_業態別食材終了日設定.企業CD = M_業態.企業CD "
	xSql = xSql & " AND M_業態別食材終了日設定.業態CD = M_業態.業態CD "
	xSql = xSql & " AND M_業態別食材終了日設定.企業食材CD = M_企業食材.企業食材CD "

	'--出力条件「オーダーブック、食材単位」
    '  WK_ｵｰﾀﾞﾌﾞｯｸを使う場合に合わせて各条件を指定
    If aplngOutputCondition = P_CON_OUTPUT_CONDITION_OB_AND_SHOKUZAI Or _
       apintSortOrder = P_CON_SORT_OB_PRIORITY Then
	    xSql = xSql & "  LEFT JOIN (  "
	    xSql = xSql & "    SELECT M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD "
	    xSql = xSql & "          ,M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD AS KeyCD "
	    xSql = xSql & "          ,M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD "
	    xSql = xSql & "          ,M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD "
	    xSql = xSql & "          ,M_業態ｵｰﾀﾞﾌﾞｯｸ.優先順位 "
	    xSql = xSql & "          ,M_業態発注分類.発注分類名称 "
	    xSql = xSql & "          ,1 AS Key区分 "
	    xSql = xSql & "    FROM M_業態ｵｰﾀﾞﾌﾞｯｸ WITH(NOLOCK) "
	    xSql = xSql & "      LEFT JOIN M_業態発注分類 WITH(NOLOCK) "
	    xSql = xSql & "        ON M_業態発注分類.企業CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD "
	    xSql = xSql & "       AND M_業態発注分類.業態CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD "
	    xSql = xSql & "       AND M_業態発注分類.発注分類CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD "
	    xSql = xSql & "    WHERE M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD = ? "
        If apstrWkComType = CON_HONBU Then
            Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD, numeric(8, 0)
        ElseIf apstrWkComType = CON_SIIRE Then
            Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)		        '企業CD, numeric(8, 0)
        End If
        
        xSql = xSql & "  ) AS WK_ｵｰﾀﾞﾌﾞｯｸ "
	    xSql = xSql & "    ON WK_ｵｰﾀﾞﾌﾞｯｸ.企業CD = M_業態.企業CD "
	    xSql = xSql & "   AND WK_ｵｰﾀﾞﾌﾞｯｸ.KeyCD =  M_業態.業態CD "
	    xSql = xSql & "   AND WK_ｵｰﾀﾞﾌﾞｯｸ.食材CD = M_企業食材.企業食材CD "
    End If

    '--WHERE
	xSql = xSql & "WHERE "
	xSql = xSql & "  M_業態.企業CD = ? "
    If apstrWkComType = CON_HONBU Then
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD, numeric(8, 0)
    ElseIf apstrWkComType = CON_SIIRE Then
        Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)		        '企業CD, numeric(8, 0)
    End If

    '現地データに「半製品でないのにM_業者企業食材が無いもの」があるため、その対応
    xSql = xSql & " AND ( (M_企業食材.半製品区分 <> 0) OR "
    xSql = xSql & "       (M_企業食材.半製品区分 =  0 AND M_業者企業食材.食材ID IS NOT NULL) ) "

    '必須条件（食材の配送設定有効）
    xSql = xSql & " AND (M_企業食材.[半製品区分] = 0 OR M_企業食材.[配送区分] = 1 OR M_企業食材.[配送部門CD] > 0) "

    '業態CD
	If apstrGyotaiCdCSV <> "" And (InStr("," & apstrGyotaiCdCSV & ",", ",0,") = 0) Then
		xSql = xSql & " AND M_業態.[業態CD] IN ("
		xArray = Split(apstrGyotaiCdCSV, ",")
		For xIdx = 0 To UBound(xArray)
			If xIdx > 0 Then
				xSql = xSql & ","
			End If
			xSql = xSql & "?"
			Call xParameterList.AddNumeric(xArray(xIdx), 4, 0)		'業態CD…Numeric(4, 0)
		Next
		xSql = xSql & ")"
	End If

    '仕入先選択時
    If apstrShiiresakiCdCSV <> "" And (InStr("," & apstrShiiresakiCdCSV & ",", ",0,") = 0) Then
	    xSql = xSql & " AND M_業者企業食材.業者CD in ( "
        xArray = Split(apstrShiiresakiCdCSV, ",")
	    For xIdx = 0 To UBound(xArray)
		    If xIdx > 0 Then
			    xSql = xSql & ","
		    End If
		    xSql = xSql & "?"
		    Call xParameterList.AddNumeric(xArray(xIdx), 8, 0)		'仕入先CD…Numeric(8, 0)
	    Next
	    xSql = xSql & ")"
    End If

    '大分類CD指定あり
    If aplngDaiBunruiCd <> 0 Then
	    xSql = xSql & "  AND M_企業食材.大分類CD = ( ? ) "
		Call xParameterList.AddNumeric(aplngDaiBunruiCd, 4, 0)		'大分類CD…Numeric(4, 0)
    End If

    '中分類CD指定あり
    If aplngChuBunruiCd <> 0 Then
	    xSql = xSql & "  AND M_企業食材.中分類CD = ( ? ) "
		Call xParameterList.AddNumeric(aplngChuBunruiCd, 4, 0)		'中分類CD…Numeric(4, 0)
    End If
    
    If aplngKensakuKijunKubun = P_CON_DISPLAY_SHOKUZAI_BASE Then
    	xSql = xSql & "  AND M_企業食材.企業食材CD = ? "
    	Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)	    '企業食材CD…Varchar(13)
    End If

    '食材CD、食材名称指定有り
    If apstrKigyoShokuzaiCdFrom <> "" Then
    	xSql = xSql & "  AND M_企業食材.企業食材CD >= ? "
        Call xParameterList.AddVarchar(apstrKigyoShokuzaiCdFrom, 13)		    '企業食材CD…Varchar(13)
    End If
    If apstrKigyoShokuzaiCdTo <> "" Then
    	xSql = xSql & "  AND M_企業食材.企業食材CD <= ? "
        Call xParameterList.AddVarchar(apstrKigyoShokuzaiCdTo, 13)		    '企業食材CD…Varchar(13)
    End If
    If apstrShokuzaiName <> "" Then
	    xSql = xSql & "  AND (M_企業食材.企業食材名称 like ? "
        Call xParameterList.AddVarchar("%" & apstrShokuzaiName & "%", 52)		    '食材名…Varchar(50+2)
	    xSql = xSql & "       OR M_企業食材.企業食材ｶﾅ名称 like ? "
        Call xParameterList.AddVarchar("%" & apstrShokuzaiName & "%", 52)		    '食材名…Varchar(50+2)
	    '--仕入先ログイン時のみ
        If apstrWkComType = CON_SIIRE Then
	        xSql = xSql & "       OR M_業者企業食材.業者食材名称 like ? "
            Call xParameterList.AddVarchar("%" & apstrShokuzaiName & "%", 52)		    '食材名…Varchar(50+2)
	        xSql = xSql & "       OR M_業者企業食材.業者食材ｶﾅ名称 like ? "
            Call xParameterList.AddVarchar("%" & apstrShokuzaiName & "%", 52)		    '食材名…Varchar(50+2)
        End If
	    xSql = xSql & "       ) "
    End If

	'--※発注仕入が全店舗（食材）でない場合
    If apintHacchuShiire <> P_CON_TENPO_CONDITION_HACCHU_ZAIKO_ALL Then

	    '--利用可能店舗（食材）の場合はAND（条件）、利用不可店舗（食材）の場合はAND NOT（条件）
        If apintHacchuShiire = P_CON_TENPO_CONDITION_HACCHU_ZAIKO_CANUSE Then
            xstrWorkNot = ""
        Else
            xstrWorkNot = " NOT "
        End If
	    xSql = xSql & "  AND " & xstrWorkNot & " ( "
	    '--（M_使用食材選択をJOINしなかった場合は条件から外す）
        If xblnConnect_GyotaiNoUseShokuzai Then
	        xSql = xSql & "    WK_業態不使用食材.企業CD IS NULL  AND "
        End If
	    xSql = xSql & "        CASE WHEN M_企業食材.半製品区分 = 0  "
	    xSql = xSql & "               THEN M_業者企業食材.取扱開始日  "
	    xSql = xSql & "               ELSE M_企業食材.半製品取扱開始日  "
	    xSql = xSql & "        END <= ? "
        Call xParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
	    xSql = xSql & "    AND CASE WHEN M_企業食材.半製品区分 = 0  "
	    xSql = xSql & "               THEN M_業者企業食材.取扱終了日  "
	    xSql = xSql & "               ELSE M_企業食材.半製品取扱終了日  "
	    xSql = xSql & "             END >= ? "
        Call xParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
	    xSql = xSql & "    AND ISNULL(M_業態別食材終了日設定.取扱終了日_発注仕入, '9999/99/99') >= ? "
        Call xParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
	    xSql = xSql & "    AND (M_業者企業食材.企業反映日付 IS NOT NULL AND M_業者企業食材.企業反映日付 <> '') "
	    xSql = xSql & "  ) "
    End If

    '--※在庫棚卸が全店舗（食材）でない場合
    If apintZaikoTanaoroshi <> P_CON_TENPO_CONDITION_HACCHU_ZAIKO_ALL Then
    	'--利用可能店舗（食材）の場合はAND（条件）、利用不可店舗（食材）の場合はAND NOT（条件）
        If apintZaikoTanaoroshi = P_CON_TENPO_CONDITION_HACCHU_ZAIKO_CANUSE Then
            xstrWorkNot = ""
        Else
            xstrWorkNot = " NOT "
        End If
	    xSql = xSql & "  AND " & xstrWorkNot & " ( "
	    '--（M_使用食材選択をJOINしなかった場合は条件から外す）
        If xblnConnect_GyotaiNoUseShokuzai Then
    	    xSql = xSql & "    WK_業態不使用食材.企業CD IS NULL  AND "
        End If
	    xSql = xSql & "        ISNULL(M_業態別食材終了日設定.取扱終了日_在庫, '9999/99/99') >= ? "
        Call xParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
	    xSql = xSql & "    AND (M_業者企業食材.企業反映日付 IS NOT NULL AND M_業者企業食材.企業反映日付 <> '') "
	    xSql = xSql & "  ) "
    End If

	'--※OB登録（発注/在庫）が全店舗(全食材)でない場合
    '業態の場合は「業態のOBテーブル」に対して発注、在庫それぞれの使用区分をまとめて判定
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

	'--※業態OB選択の絞込み
	If aplngKensakuKijunKubun = P_CON_DISPLAY_GYOTAI_BASE And _
       apstrGyotaiOBCSV <> "" And (InStr("," & apstrGyotaiOBCSV & ",", ",0,") = 0) And _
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
			Call xParameterList.AddNumeric(xArray(xIdx), 4, 0)		'発注分類CD…Numeric(4, 0)
		Next
        xSql = xSql & "    ) "
	    xSql = xSql & "  ) "
    End If

    If aplngOutputCondition = P_CON_OUTPUT_CONDITION_OB_AND_SHOKUZAI Or _
       apintSortOrder = P_CON_SORT_OB_PRIORITY Then
        '指定した発注分類のみに絞り込む
	    xSql = xSql & "      AND WK_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD in ( "
    	xArray = Split(apstrGyotaiOBCSV, ",")
		For xIdx = 0 To UBound(xArray)
			If xIdx > 0 Then
				xSql = xSql & ","
			End If
			xSql = xSql & "?"
			Call xParameterList.AddNumeric(xArray(xIdx), 4, 0)		'発注分類CD…Numeric(4, 0)
		Next
	    xSql = xSql & "  ) "
    End If

	'--※「現時点で在庫数=0の店舗/食材のみ出力」が選択されている場合のみ
    If apintChkZaikoTanaoroshiZero = 1 Then
	    xSql = xSql & "  AND NOT EXISTS ( "
	    xSql = xSql & "    SELECT * FROM  VG_在庫_店舗単位 WITH(NOLOCK) "
	    xSql = xSql & "      LEFT JOIN M_店舗 WITH (NOLOCK) "
	    xSql = xSql & "        ON M_店舗.企業CD = VG_在庫_店舗単位.企業CD "
	    xSql = xSql & "       AND M_店舗.店舗CD = VG_在庫_店舗単位.店舗CD "
	    xSql = xSql & "    WHERE VG_在庫_店舗単位.企業CD = M_業態.企業CD "
	    xSql = xSql & "      AND M_店舗.業態CD = M_業態.業態CD "
	    xSql = xSql & "      AND VG_在庫_店舗単位.企業食材CD = M_企業食材.企業食材CD "
	    xSql = xSql & "      AND (VG_在庫_店舗単位.翌月末理論在庫数 <> 0) "
	    xSql = xSql & "  ) "
    End If

    'タイムアウト120秒設定
    xParameterList.CommandTimeout = SQL_TIMEOUT
    Call csOutputLogDebug("afInsertWork_MeisaiSearch_Gyotai(kensakuLoad_meisai.asp)", "タイムアウト値：xParameterList.CommandTimeout = " & xParameterList.CommandTimeout, agblnDebugMode)
    
	'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_MeisaiSearch_Gyotai(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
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


Function afCreateSql_SubQueryExistsOBGyotai(byVal vstrBaseTableName, byVal vstrIn)
'************************************************************************
'*  関数名      : Function afCreateSql_SubQueryExistsOBGyotai
'*  機能概要    : 業態オーダーブックのEXISTSサブクエリ用SELECT部分作成
'*  引数        : byVal vstrBaseTabbleName ：結合対象のテーブル名（M_業態／M_店舗いずれか）
'*              : byVal vstrIn             ：IN句の指定文言（半角カッコつきで記載）
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.6 新規作成 by 八太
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
    xSql = xSql & "   AND M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD = M_企業食材.企業食材CD "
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
'*  更新履歴    : Rev 16.1.6 新規作成 by 八太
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
    xSql = xSql & "   AND M_ｵｰﾀﾞﾌﾞｯｸ.食材CD = M_企業食材.企業食材CD "
    xSql = xSql & "   AND M_発注分類.使用区分 in " & vstrIn

    afCreateSql_SubQueryExistsOBTenpo = xSql
End Function


'************************************************************************
'*  関数名      : Function afUpdateWork_GyotaiSetteiFukaFlag
'*  機能概要    : 仕入先業態単位設定不可ﾌﾗｸﾞの更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'*              : Rev 16.10.31 タイムアウトエラー対応 by 末永
'*              : Rev 19.9.24  No.19_026 レスポンス対応 by 川村
'************************************************************************
Function afUpdateWork_GyotaiSetteiFukaFlag()
    afUpdateWork_GyotaiSetteiFukaFlag = False

    If apstrWkComType <> CON_SIIRE Then
        '仕入先ログインでない場合は終了
        afUpdateWork_GyotaiSetteiFukaFlag = True
        Exit Function    
    End If

 	Dim xSql
	Dim xParameterList
	Dim xDBResult

	Set xParameterList = New ParameterList

	'SQL文    
    '--SELECT
    xSql = ""
    xSql = xSql & "UPDATE [WM_食材使用可否取扱終了設定]  "
    xSql = xSql & "SET "
    xSql = xSql & "  [WM_食材使用可否取扱終了設定].仕入先業態単位設定不可ﾌﾗｸﾞ = 1  "
    xSql = xSql & "FROM (  "
    xSql = xSql & "    SELECT "
    xSql = xSql & "      W.[SESSIONID] "
    xSql = xSql & "      , W.[作成日時] "
    xSql = xSql & "      , W.[サーバー名] "
    xSql = xSql & "      , W.[企業CD] "
    xSql = xSql & "      , W.[店舗CD] "
    xSql = xSql & "      , W.[企業食材CD] "
    xSql = xSql & "      , W.[食材ID] "
    xSql = xSql & "      , W.[業態CD]  "
    xSql = xSql & "    FROM M_店舗 WITH (NOLOCK)  "
    xSql = xSql & "      INNER JOIN WM_食材使用可否取扱終了設定 AS W WITH (NOLOCK) "
    xSql = xSql & "        ON W.SESSIONID = ?  "
    xSql = xSql & "        AND W.作成日時 = ?  "
    xSql = xSql & "        AND W.ｻｰﾊﾞｰ名  = ?  "
    Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	Call xParameterList.AddVarchar(apstrServerName, 20)				'サーバー名, varchar(20)
    xSql = xSql & "        AND W.企業CD = M_店舗.企業CD  "
    xSql = xSql & "      LEFT JOIN M_業者企業食材 AS G WITH (NOLOCK) "
    xSql = xSql & "        ON G.企業CD = W.企業CD  "
    xSql = xSql & "        AND G.企業食材CD = W.企業食材CD  "
    xSql = xSql & "    WHERE "
    xSql = xSql & "      G.業者CD <> W.仕入先CD  "
    xSql = xSql & "      AND EXISTS (  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "          *  "
    xSql = xSql & "        FROM M_食材企業単価一覧 WITH (NOLOCK) "
    xSql = xSql & "          LEFT JOIN M_食材地区単価一覧 WITH (NOLOCK) "
    xSql = xSql & "            ON M_食材地区単価一覧.企業CD = M_食材企業単価一覧.企業CD  "
    xSql = xSql & "            AND M_食材地区単価一覧.地区CD = M_店舗.地区CD  "
    xSql = xSql & "            AND M_食材地区単価一覧.企業食材CD = M_食材企業単価一覧.企業食材CD  "
    xSql = xSql & "            AND M_食材地区単価一覧.開始日 <= ?  "
    xSql = xSql & "            AND M_食材地区単価一覧.終了日 > ?  "
    Call xParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
    Call xParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
    xSql = xSql & "          LEFT JOIN M_食材店舗単価一覧 WITH (NOLOCK) "
    xSql = xSql & "            ON M_食材店舗単価一覧.企業CD = M_食材企業単価一覧.企業CD  "
    xSql = xSql & "            AND M_食材店舗単価一覧.店舗CD = M_店舗.店舗CD  "
    xSql = xSql & "            AND M_食材店舗単価一覧.企業食材CD = M_食材企業単価一覧.企業食材CD  "
    xSql = xSql & "            AND M_食材店舗単価一覧.開始日 <= ?  "
    xSql = xSql & "            AND M_食材店舗単価一覧.終了日 > ?  "
    Call xParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
    Call xParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
    xSql = xSql & "        WHERE "
    xSql = xSql & "          M_食材企業単価一覧.企業CD = W.企業CD  "
    xSql = xSql & "          AND M_食材企業単価一覧.企業食材CD = W.企業食材CD  "
    xSql = xSql & "          AND M_食材企業単価一覧.開始日 <= ?  "
    xSql = xSql & "          AND M_食材企業単価一覧.終了日 > ?  "
    Call xParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
    Call xParameterList.AddVarchar(apdateKijunDate, 10)		'基準日, varchar(10)
    xSql = xSql & "          AND ISNULL(  "
    xSql = xSql & "            M_食材店舗単価一覧.食材ID "
    xSql = xSql & "            , ISNULL(M_食材地区単価一覧.食材ID, ISNULL(M_食材企業単価一覧.食材ID, 0)) "
    xSql = xSql & "          ) = W.食材ID "
    xSql = xSql & "      ) "
    xSql = xSql & "  ) AS TMP  "
    xSql = xSql & "WHERE "
    xSql = xSql & "  TMP.[SESSIONID] = [WM_食材使用可否取扱終了設定].[SESSIONID]  "
    xSql = xSql & "  AND TMP.[作成日時] = [WM_食材使用可否取扱終了設定].[作成日時]  "
    xSql = xSql & "  AND TMP.[サーバー名] = [WM_食材使用可否取扱終了設定].[サーバー名]  "
    xSql = xSql & "  AND TMP.[企業CD] = [WM_食材使用可否取扱終了設定].[企業CD]  "
    xSql = xSql & "  AND TMP.[企業食材CD] = [WM_食材使用可否取扱終了設定].[企業食材CD]  "
    xSql = xSql & "  AND TMP.[食材ID] = [WM_食材使用可否取扱終了設定].[食材ID]  "
    xSql = xSql & "  AND TMP.[業態CD] = [WM_食材使用可否取扱終了設定].[業態CD] "
    xSql = xSql & "  AND [WM_食材使用可否取扱終了設定].[店舗CD] = 0 " '店舗CD=0：業態
    xSql = xSql & "  AND TMP.[企業CD] = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			'企業CD, numeric(8, 0)

    
    'タイムアウト120秒設定
    xParameterList.CommandTimeout = 120
    Call csOutputLogDebug("afUpdateWork_GyotaiSetteiFukaFlag(kensakuLoad_meisai.asp)", "タイムアウト値：xParameterList.CommandTimeout = " & xParameterList.CommandTimeout, agblnDebugMode)

	'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_GyotaiSetteiFukaFlag(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWork_GyotaiSetteiFukaFlag = True
    Case Else
        afUpdateWork_GyotaiSetteiFukaFlag = False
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
'*  備考        :
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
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
	xSql = xSql & "UPDATE [WM_食材使用可否取扱終了設定] SET"
	xSql = xSql & "   [行番号]       = TMP.行番号"
	xSql = xSql & " , [配送部門名称] = TMP.店舗名称"
	xSql = xSql & " , [業態名称]     = TMP.業態名称"
	xSql = xSql & " FROM (SELECT"
	xSql = xSql & " [WM_食材使用可否取扱終了設定].[SESSIONID]"
	xSql = xSql & ",[WM_食材使用可否取扱終了設定].[作成日時]"
	xSql = xSql & ",[WM_食材使用可否取扱終了設定].[サーバー名]"
	xSql = xSql & ",[WM_食材使用可否取扱終了設定].[企業CD]"
	xSql = xSql & ",[WM_食材使用可否取扱終了設定].[店舗CD]"
	xSql = xSql & ",[WM_食材使用可否取扱終了設定].[企業食材CD]"
	xSql = xSql & ",[WM_食材使用可否取扱終了設定].[食材ID]"
	xSql = xSql & ",[WM_食材使用可否取扱終了設定].[業態CD]"
	xSql = xSql & ",ISNULL([M_店舗].[店舗名称], '') AS 店舗名称 "
	xSql = xSql & ",ISNULL([M_業態].[業態名称], '') AS 業態名称 "
	xSql = xSql & ",ROW_NUMBER() OVER "
	xSql = xSql & "(ORDER BY"

    'ソート順の処理
	Select Case True
    Case aplngKensakuKijunKubun = P_CON_DISPLAY_SHOKUZAI_BASE And apstrWkComType = CON_HONBU 
        xSqlOrderGyotai = ""
        xSqlOrderOther  = ""
        If aplngSetteiTani(0) = P_CON_SETTEI_TANI_ON Then
		    xSqlOrderGyotai = xSqlOrderGyotai & " [WM_食材使用可否取扱終了設定].[業態CD], "
        End If
	    Select Case apintSortOrder
	    Case P_CON_SORT_GYOTAI_TENPO_CD
            xSqlOrderGyotai = ""    '業態CDは重複になるので削除
		    xSqlOrderOther = xSqlOrderOther & " [WM_食材使用可否取扱終了設定].[業態CD]"
		    xSqlOrderOther = xSqlOrderOther & ",[WM_食材使用可否取扱終了設定].[店舗CD]"
	    Case P_CON_SORT_CHIKU_TENPO_CD
		    xSqlOrderOther = xSqlOrderOther & " [WM_食材使用可否取扱終了設定].[地区CD]"
		    xSqlOrderOther = xSqlOrderOther & ",[WM_食材使用可否取扱終了設定].[店舗CD]"
	    Case P_CON_SORT_TENPO_CD
		    xSqlOrderOther = xSqlOrderOther & " [WM_食材使用可否取扱終了設定].[店舗CD]"
        Case P_CON_SORT_TENPO_NAME
		    xSqlOrderOther = xSqlOrderOther & " [WM_食材使用可否取扱終了設定].[店舗名称]"
		    xSqlOrderOther = xSqlOrderOther & ",[WM_食材使用可否取扱終了設定].[店舗CD]"
        Case P_CON_SORT_SHIIRESAKI_NAME
		    xSqlOrderOther = xSqlOrderOther & " [WM_食材使用可否取扱終了設定].[仕入先名称]"
		    xSqlOrderOther = xSqlOrderOther & ",[WM_食材使用可否取扱終了設定].[店舗CD]"
        Case Else
		    xSqlOrderOther = xSqlOrderOther & " [WM_食材使用可否取扱終了設定].[店舗CD]"
        End Select
        xSql = xSql & xSqlOrderGyotai & xSqlOrderOther

    Case aplngKensakuKijunKubun <> P_CON_DISPLAY_SHOKUZAI_BASE And apstrWkComType = CON_HONBU 
        xSqlOrderOB    = ""
        xSqlOrderOther = ""
        If aplngOutputCondition = P_CON_OUTPUT_CONDITION_OB_AND_SHOKUZAI Or _
            apintSortOrder = P_CON_SORT_OB_PRIORITY  Then
		    xSqlOrderOB = xSqlOrderOB & " [WM_食材使用可否取扱終了設定].[発注分類CD], "
        End If
	    Select Case apintSortOrder
        Case P_CON_SORT_SHOKUZAI_CD
		    xSqlOrderOther = xSqlOrderOther & " [WM_食材使用可否取扱終了設定].[企業食材CD]"
        Case P_CON_SORT_SHOKUZAI_NAME
		    xSqlOrderOther = xSqlOrderOther & " [WM_食材使用可否取扱終了設定].[食材名称]"
		    xSqlOrderOther = xSqlOrderOther & ",[WM_食材使用可否取扱終了設定].[企業食材CD]"
        Case P_CON_SORT_DAI_CHU_SHOKUZAI_CD
		    xSqlOrderOther = xSqlOrderOther & " [WM_食材使用可否取扱終了設定].[大分類CD]"
		    xSqlOrderOther = xSqlOrderOther & ",[WM_食材使用可否取扱終了設定].[中分類CD]"
		    xSqlOrderOther = xSqlOrderOther & ",[WM_食材使用可否取扱終了設定].[企業食材CD]"
        Case P_CON_SORT_SHIIRESAKI_NAME
		    xSqlOrderOther = xSqlOrderOther & " [WM_食材使用可否取扱終了設定].[仕入先名称]"
		    xSqlOrderOther = xSqlOrderOther & ",[WM_食材使用可否取扱終了設定].[企業食材CD]"
        Case P_CON_SORT_OB_PRIORITY
            xSqlOrderOB = ""    '発注分類CDは重複になるので削除
		    xSqlOrderOther = xSqlOrderOther & " [WM_食材使用可否取扱終了設定].[発注分類CD]"
		    xSqlOrderOther = xSqlOrderOther & ",[WM_食材使用可否取扱終了設定].[優先順位]"
		    xSqlOrderOther = xSqlOrderOther & ",[WM_食材使用可否取扱終了設定].[企業食材CD]"
        Case Else
		    xSqlOrderOther = xSqlOrderOther & " [WM_食材使用可否取扱終了設定].[企業食材CD]"
        End Select
        xSql = xSql & xSqlOrderOB & xSqlOrderOther

    Case aplngKensakuKijunKubun = P_CON_DISPLAY_SHOKUZAI_BASE And apstrWkComType = CON_SIIRE 
        xSqlOrderGyotai = ""
        xSqlOrderOther  = ""
        If aplngSetteiTani(0) = P_CON_SETTEI_TANI_ON Then
		    xSqlOrderGyotai = xSqlOrderGyotai & " [WM_食材使用可否取扱終了設定].[業態CD], "
        End If
	    Select Case apintSortOrder
        Case P_CON_SORT_EIGYOSHO_TENPO_CD
		    xSqlOrderOther = xSqlOrderOther & " [WM_食材使用可否取扱終了設定].[営業所CD]"
		    xSqlOrderOther = xSqlOrderOther & ",[WM_食材使用可否取扱終了設定].[店舗CD]"
	    Case P_CON_SORT_GYOTAI_TENPO_CD
            xSqlOrderGyotai = ""    '業態CDは重複になるので削除
		    xSqlOrderOther = xSqlOrderOther & " [WM_食材使用可否取扱終了設定].[業態CD]"
		    xSqlOrderOther = xSqlOrderOther & ",[WM_食材使用可否取扱終了設定].[店舗CD]"
	    Case P_CON_SORT_CHIKU_TENPO_CD
		    xSqlOrderOther = xSqlOrderOther & " [WM_食材使用可否取扱終了設定].[地区CD]"
		    xSqlOrderOther = xSqlOrderOther & ",[WM_食材使用可否取扱終了設定].[店舗CD]"
	    Case P_CON_SORT_TENPO_CD
		    xSqlOrderOther = xSqlOrderOther & " [WM_食材使用可否取扱終了設定].[店舗CD]"
        Case Else
		    xSqlOrderOther = xSqlOrderOther & " [WM_食材使用可否取扱終了設定].[営業所CD]"
		    xSqlOrderOther = xSqlOrderOther & ",[WM_食材使用可否取扱終了設定].[店舗CD]"
        End Select
        xSql = xSql & xSqlOrderGyotai & xSqlOrderOther

    Case aplngKensakuKijunKubun <> P_CON_DISPLAY_SHOKUZAI_BASE And apstrWkComType = CON_SIIRE 
        xSqlOrderOB    = ""
        xSqlOrderOther = ""
        If aplngOutputCondition = P_CON_OUTPUT_CONDITION_OB_AND_SHOKUZAI Or _
            apintSortOrder = P_CON_SORT_OB_PRIORITY Then
		    xSqlOrderOB = xSqlOrderOB & " [WM_食材使用可否取扱終了設定].[発注分類CD], "
        End If
	    Select Case apintSortOrder
        Case P_CON_SORT_SHOKUZAI_CD
		    xSqlOrderOther = xSqlOrderOther & " [WM_食材使用可否取扱終了設定].[企業食材CD]"
        Case P_CON_SORT_SHOKUZAI_NAME
		    xSqlOrderOther = xSqlOrderOther & " [WM_食材使用可否取扱終了設定].[食材名称]"
		    xSqlOrderOther = xSqlOrderOther & ",[WM_食材使用可否取扱終了設定].[企業食材CD]"
        Case P_CON_SORT_UPDATE_DATE
		    xSqlOrderOther = xSqlOrderOther & " [WM_食材使用可否取扱終了設定].[更新日]"
		    xSqlOrderOther = xSqlOrderOther & ",[WM_食材使用可否取扱終了設定].[企業食材CD]"
        Case Else
		    xSqlOrderOther = xSqlOrderOther & " [WM_食材使用可否取扱終了設定].[企業食材CD]"
        End Select
        xSql = xSql & xSqlOrderOB & xSqlOrderOther

    End Select

	xSql = xSql & ") AS 行番号"
	xSql = xSql & " FROM [WM_食材使用可否取扱終了設定] WITH (NOLOCK) "
	xSql = xSql & " LEFT JOIN [M_店舗] WITH (NOLOCK)"
	xSql = xSql & "   ON [M_店舗].[企業CD] = [WM_食材使用可否取扱終了設定].[企業CD] "
	xSql = xSql & "  AND [M_店舗].[店舗CD] = [WM_食材使用可否取扱終了設定].[配送部門CD] "
	xSql = xSql & " LEFT JOIN [M_業態] WITH (NOLOCK)"
	xSql = xSql & "   ON [M_業態].[企業CD] = [WM_食材使用可否取扱終了設定].[企業CD] "
	xSql = xSql & "  AND [M_業態].[業態CD] = [WM_食材使用可否取扱終了設定].[業態CD] "

	xSql = xSql & " WHERE [WM_食材使用可否取扱終了設定].[SESSIONID] = ?"
	xSql = xSql & " AND [WM_食材使用可否取扱終了設定].[作成日時] = ?"
	xSql = xSql & " AND [WM_食材使用可否取扱終了設定].[サーバー名] = ?"
	xSql = xSql & " AND [WM_食材使用可否取扱終了設定].[表示フラグ] = 1"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	Call xParameterList.AddVarchar(apstrServerName, 20)		'サーバー名, varchar(20)
	xSql = xSql & ") AS TMP"
	xSql = xSql & " WHERE TMP.[SESSIONID] = [WM_食材使用可否取扱終了設定].[SESSIONID]"
	xSql = xSql & " AND TMP.[作成日時] = [WM_食材使用可否取扱終了設定].[作成日時]"
	xSql = xSql & " AND TMP.[サーバー名] = [WM_食材使用可否取扱終了設定].[サーバー名]"
	xSql = xSql & " AND TMP.[企業CD] = [WM_食材使用可否取扱終了設定].[企業CD]"
	xSql = xSql & " AND TMP.[店舗CD] = [WM_食材使用可否取扱終了設定].[店舗CD]"
	xSql = xSql & " AND TMP.[企業食材CD] = [WM_食材使用可否取扱終了設定].[企業食材CD]"
	xSql = xSql & " AND TMP.[食材ID] = [WM_食材使用可否取扱終了設定].[食材ID]"
	xSql = xSql & " AND TMP.[業態CD] = [WM_食材使用可否取扱終了設定].[業態CD]"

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

Function afUpdateWork_UseDataExistsFlag()
'************************************************************************
'*  関数名      : Function afUpdateWork_UseDataExistsFlag
'*  機能概要    : 使用実績有無フラグのセット
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'*              : Rev 19.8.7  レスポンス対応（暫定版） by 土井
'*              : Rev 19.9.24  No.19_026 レスポンス対応 by 川村
'*              : Rev 20.5.25  No.154 店舗を基準に設定する場合の「使用選択設定」の表示制御(help-5587) by 川村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xDBResult
    Dim xTotalCount

	afUpdateWork_UseDataExistsFlag = False
	
    Set xParameterList = New ParameterList

    '--------------------------------------------------------------------------------
    ' 
    ' ■ 実績データ分, 未締発注データ分（過去5年間）
    ' 
    ' ・「食材を基準に設定する」の場合、選択食材の企業食材CDで抽出。
    ' ・「業態を基準に設定する」の場合、M_店舗をJOINし、選択業態の業態CDで抽出。
    ' ・「店舗を基準に設定する」の場合、選択店舗サブクエリをJOINして絞り込み。
    '--------------------------------------------------------------------------------
    Dim xAddYear 
    Dim xlngParameterKigyoCd

    '企業CDは「本部ログイン」ならログイン企業CD、「仕入先ログイン」ならパラメタ指定企業CD（その他は無し）
    xlngParameterKigyoCd = aplngLogonKigyoCd
    If apstrWkComType = CON_SIIRE Then
        xlngParameterKigyoCd = aplngKigyoCd
    End If

    xAddYear = -5  '過去5年

    '使用食材一時テーブル作成
    xSql = ""
    xSql = xSql & " SELECT DISTINCT * INTO #shokuzaiList "
    xSql = xSql & " FROM ( "
    xSql = xSql & "       SELECT "
    xSql = xSql & "         [G_在庫F].[企業CD] "
    xSql = xSql & "       , [G_在庫F].[店舗CD] "
    xSql = xSql & "       , [G_在庫F].[企業食材CD] "
    xSql = xSql & "       FROM [G_在庫F] WITH (NOLOCK) "
    '指定基準によってテーブルを結合
    If aplngKensakuKijunKubun = P_CON_DISPLAY_GYOTAI_BASE Then
        xSql = xSql & "   INNER JOIN [M_店舗] WITH (NOLOCK) "
        xSql = xSql & "     ON [M_店舗].[企業CD] = [G_在庫F].[企業CD] "
        xSql = xSql & "     AND [M_店舗].[店舗CD] = [G_在庫F].[店舗CD] "
    ElseIf aplngKensakuKijunKubun = P_CON_DISPLAY_TENPO_BASE Then
        xSql = xSql & "   INNER JOIN ( "
        If apstrWkComType = CON_HONBU Then
            xSql = xSql & cfGetSelectedTenpoSubQuery_Param(SYS_PORTAL_ID_LOGIN_KBN_NORMAL, xlngParameterKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, apstrKitenDay, 0, aplngTenpoCd, xParameterList)
        ElseIf apstrWkComType = CON_SIIRE Then
            xSql = xSql & " SELECT [企業CD], [店舗CD] FROM [M_店舗] WITH (NOLOCK) WHERE [企業CD] = ? AND [店舗CD] = ? "
            Call xParameterList.AddNumeric(xlngParameterKigyoCd, 8, 0)  '企業CD, numeric(8, 0)
            Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)          '店舗CD…Numeric(4, 0)
        End If
        xSql = xSql & "   ) AS WK_選択店舗 "
        xSql = xSql & "     ON WK_選択店舗.[企業CD] = [G_在庫F].[企業CD] "
        xSql = xSql & "     AND WK_選択店舗.[店舗CD] = [G_在庫F].[店舗CD] "
    End If
    xSql = xSql & "       WHERE [G_在庫F].[企業CD] = ? "
    Call xParameterList.AddNumeric(xlngParameterKigyoCd, 8, 0)			'企業CD, numeric(8, 0)
    '指定基準によって抽出条件を追加
    If aplngKensakuKijunKubun = P_CON_DISPLAY_SHOKUZAI_BASE Then
        xSql = xSql & "     AND [G_在庫F].[企業食材CD] = ? "
        Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)		'企業食材CD…Varchar(13)
    ElseIf aplngKensakuKijunKubun = P_CON_DISPLAY_GYOTAI_BASE Then
        xSql = xSql & "     AND [M_店舗].[業態CD] = ? "
        Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)				'業態CD, numeric(4, 0)
    End If

    xSql = xSql & "     UNION ALL "
    '締済みであれば入出荷予定に存在するため除外
    xSql = xSql & "       SELECT "
    xSql = xSql & "         [H_発注F].[企業CD] "
    xSql = xSql & "       , [H_発注F].[店舗CD] "
    xSql = xSql & "       , [H_発注F].[企業食材CD] "
    xSql = xSql & "       FROM [H_発注F] WITH(NOLOCK) "
    '指定基準によってテーブルを結合
    If aplngKensakuKijunKubun = P_CON_DISPLAY_GYOTAI_BASE Then
        xSql = xSql & "   INNER JOIN [M_店舗] WITH (NOLOCK) "
        xSql = xSql & "     ON [M_店舗].[企業CD] = [H_発注F].[企業CD] "
        xSql = xSql & "     AND [M_店舗].[店舗CD] = [H_発注F].[店舗CD] "
    ElseIf aplngKensakuKijunKubun = P_CON_DISPLAY_TENPO_BASE Then
        xSql = xSql & "   INNER JOIN ( "
        If apstrWkComType = CON_HONBU Then
            xSql = xSql & cfGetSelectedTenpoSubQuery_Param(SYS_PORTAL_ID_LOGIN_KBN_NORMAL, xlngParameterKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, apstrKitenDay, 0, aplngTenpoCd, xParameterList)
        ElseIf apstrWkComType = CON_SIIRE Then
            xSql = xSql & " SELECT [企業CD], [店舗CD] FROM [M_店舗] WITH (NOLOCK) WHERE [企業CD] = ? AND [店舗CD] = ? "
            Call xParameterList.AddNumeric(xlngParameterKigyoCd, 8, 0)  '企業CD, numeric(8, 0)
            Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)          '店舗CD…Numeric(4, 0)
        End If
        xSql = xSql & "   ) AS WK_選択店舗 "
        xSql = xSql & "     ON WK_選択店舗.[企業CD] = [H_発注F].[企業CD] "
        xSql = xSql & "     AND WK_選択店舗.[店舗CD] = [H_発注F].[店舗CD] "
    End If
    xSql = xSql & "       WHERE [H_発注F].[企業CD] = ? "
    Call xParameterList.AddNumeric(xlngParameterKigyoCd, 8, 0)			'企業CD, numeric(8, 0)
    If apstrWkComType = CON_SIIRE Then
        '仕入先ログオンの場合は抽出条件に仕入先CD追加
        xSql = xSql & "     AND [H_発注F].[仕入先CD] = ? "
	    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD, numeric(8, 0)
    End If
    '指定基準によって抽出条件を追加
    If aplngKensakuKijunKubun = P_CON_DISPLAY_SHOKUZAI_BASE Then
        xSql = xSql & "     AND [H_発注F].[企業食材CD] = ? "
        Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)		'企業食材CD…Varchar(13)
    ElseIf aplngKensakuKijunKubun = P_CON_DISPLAY_GYOTAI_BASE Then
        xSql = xSql & "     AND [M_店舗].[業態CD] = ? "
        Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)				'業態CD, numeric(4, 0)
    End If
    xSql = xSql & "         AND [H_発注F].[発注締ﾌﾗｸﾞ] = 0 "
    xSql = xSql & "         AND [H_発注F].[発注数量] > 0 "
    xSql = xSql & "         AND [H_発注F].[発注日] >= CONVERT(VARCHAR, DATEADD(YEAR, ?, GETDATE()), 111) "
	Call xParameterList.AddNumeric(xAddYear, 2, 0)		                '抽出対象年間…Numeric(2, 0)

    xSql = xSql & "     UNION ALL "
    xSql = xSql & "       SELECT "
    xSql = xSql & "         [S_仕入伝票HF].[企業CD] "
    xSql = xSql & "       , [S_仕入伝票HF].[店舗CD] "
    xSql = xSql & "       , [S_仕入伝票MF].[企業食材CD] "
    xSql = xSql & "       FROM [S_仕入伝票HF] WITH (NOLOCK) "
    xSql = xSql & "       INNER JOIN [S_仕入伝票MF] WITH (NOLOCK) "
    xSql = xSql & "         ON [S_仕入伝票HF].[企業CD] = [S_仕入伝票MF].[企業CD] "
    xSql = xSql & "         AND [S_仕入伝票HF].[企業伝票番号] = [S_仕入伝票MF].[企業伝票番号] "
    '指定基準によってテーブルを結合
    If aplngKensakuKijunKubun = P_CON_DISPLAY_GYOTAI_BASE Then
        xSql = xSql & "   INNER JOIN [M_店舗] WITH (NOLOCK) "
        xSql = xSql & "     ON [M_店舗].[企業CD] = [S_仕入伝票HF].[企業CD] "
        xSql = xSql & "     AND [M_店舗].[店舗CD] = [S_仕入伝票HF].[店舗CD] "
    ElseIf aplngKensakuKijunKubun = P_CON_DISPLAY_TENPO_BASE Then
        xSql = xSql & "   INNER JOIN ( "
        If apstrWkComType = CON_HONBU Then
            xSql = xSql & cfGetSelectedTenpoSubQuery_Param(SYS_PORTAL_ID_LOGIN_KBN_NORMAL, xlngParameterKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, apstrKitenDay, 0, aplngTenpoCd, xParameterList)
        ElseIf apstrWkComType = CON_SIIRE Then
            xSql = xSql & " SELECT [企業CD], [店舗CD] FROM [M_店舗] WITH (NOLOCK) WHERE [企業CD] = ? AND [店舗CD] = ? "
            Call xParameterList.AddNumeric(xlngParameterKigyoCd, 8, 0)  '企業CD, numeric(8, 0)
            Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)          '店舗CD…Numeric(4, 0)
        End If
        xSql = xSql & "   ) AS WK_選択店舗 "
        xSql = xSql & "     ON WK_選択店舗.[企業CD] = [S_仕入伝票HF].[企業CD] "
        xSql = xSql & "     AND WK_選択店舗.[店舗CD] = [S_仕入伝票HF].[店舗CD] "
    End If
    xSql = xSql & "       WHERE [S_仕入伝票HF].[企業CD] = ? "
    Call xParameterList.AddNumeric(xlngParameterKigyoCd, 8, 0)			'企業CD, numeric(8, 0)
    If apstrWkComType = CON_SIIRE Then
        '仕入先ログオンの場合は抽出条件に仕入先CD追加
        xSql = xSql & "     AND [S_仕入伝票HF].[仕入先CD] = ? "
	    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD, numeric(8, 0)
    End If
    '指定基準によって抽出条件を追加
    If aplngKensakuKijunKubun = P_CON_DISPLAY_SHOKUZAI_BASE Then
        xSql = xSql & "     AND [S_仕入伝票MF].[企業食材CD] = ? "
    	Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)		'企業食材CD…Varchar(13)
    ElseIf aplngKensakuKijunKubun = P_CON_DISPLAY_GYOTAI_BASE Then
        xSql = xSql & "     AND [M_店舗].[業態CD] = ? "
    	Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)				'業態CD, numeric(4, 0)
    End If
    xSql = xSql & "         AND [S_仕入伝票HF].[精算仕入日] >= CONVERT(VARCHAR, DATEADD(YEAR, ?, GETDATE()), 111) "
	Call xParameterList.AddNumeric(xAddYear, 2, 0)		                '抽出対象年間…Numeric(2, 0)

    xSql = xSql & "     UNION ALL "
    '検品済みのものはS_仕入伝票で対象となるため対象から除外
    xSql = xSql & "       SELECT "
    xSql = xSql & "         [S_入出荷予定伝票HF].[企業CD] "
    xSql = xSql & "       , [S_入出荷予定伝票HF].[店舗CD] "
    xSql = xSql & "       , [S_入出荷予定伝票MF].[企業食材CD] "
    xSql = xSql & "       FROM [S_入出荷予定伝票HF] WITH (NOLOCK) "
    xSql = xSql & "       INNER JOIN [S_入出荷予定伝票MF] WITH (NOLOCK) "
    xSql = xSql & "         ON [S_入出荷予定伝票HF].[企業CD] = [S_入出荷予定伝票MF].[企業CD] "
    xSql = xSql & "         AND [S_入出荷予定伝票HF].[企業伝票番号] = [S_入出荷予定伝票MF].[企業伝票番号] "
    '指定基準によってテーブルを結合
    If aplngKensakuKijunKubun = P_CON_DISPLAY_GYOTAI_BASE Then
        xSql = xSql & "   INNER JOIN [M_店舗] WITH (NOLOCK) "
        xSql = xSql & "     ON [M_店舗].[企業CD] = [S_入出荷予定伝票HF].[企業CD] "
        xSql = xSql & "     AND [M_店舗].[店舗CD] = [S_入出荷予定伝票HF].[店舗CD] "
    ElseIf aplngKensakuKijunKubun = P_CON_DISPLAY_TENPO_BASE Then
        xSql = xSql & "   INNER JOIN ( "
        If apstrWkComType = CON_HONBU Then
            xSql = xSql & cfGetSelectedTenpoSubQuery_Param(SYS_PORTAL_ID_LOGIN_KBN_NORMAL, xlngParameterKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, apstrKitenDay, 0, aplngTenpoCd, xParameterList)
        ElseIf apstrWkComType = CON_SIIRE Then
            xSql = xSql & " SELECT [企業CD], [店舗CD] FROM [M_店舗] WITH (NOLOCK) WHERE [企業CD] = ? AND [店舗CD] = ? "
            Call xParameterList.AddNumeric(xlngParameterKigyoCd, 8, 0)  '企業CD, numeric(8, 0)
            Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)          '店舗CD…Numeric(4, 0)
        End If
        xSql = xSql & "   ) AS WK_選択店舗 "
        xSql = xSql & "     ON WK_選択店舗.[企業CD] = [S_入出荷予定伝票HF].[企業CD] "
        xSql = xSql & "     AND WK_選択店舗.[店舗CD] = [S_入出荷予定伝票HF].[店舗CD] "
    End If
    xSql = xSql & "       WHERE [S_入出荷予定伝票HF].[企業CD] = ? "
    Call xParameterList.AddNumeric(xlngParameterKigyoCd, 8, 0)			'企業CD, numeric(8, 0)
    If apstrWkComType = CON_SIIRE Then
        '仕入先ログオンの場合は抽出条件に仕入先CD追加
        xSql = xSql & "     AND [S_入出荷予定伝票HF].[仕入先CD] = ? "
	    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD, numeric(8, 0)
    End If
    '指定基準によって抽出条件を追加
    If aplngKensakuKijunKubun = P_CON_DISPLAY_SHOKUZAI_BASE Then
        xSql = xSql & "     AND [S_入出荷予定伝票MF].[企業食材CD] = ? "
    	Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)		'企業食材CD…Varchar(13)
    ElseIf aplngKensakuKijunKubun = P_CON_DISPLAY_GYOTAI_BASE Then
        xSql = xSql & "     AND [M_店舗].[業態CD] = ? "
    	Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)				'業態CD, numeric(4, 0)
    End If
    xSql = xSql & "         AND [S_入出荷予定伝票HF].[検品ﾌﾗｸﾞ] = 0 "
    xSql = xSql & "         AND [S_入出荷予定伝票HF].[精算仕入日] >= CONVERT(VARCHAR, DATEADD(YEAR, ?, GETDATE()), 111) "
	Call xParameterList.AddNumeric(xAddYear, 2, 0)		                '抽出対象年間…Numeric(2, 0)

    xSql = xSql & " ) AS TMP "
    xSql = xSql & " OPTION (RECOMPILE);"    '更新SQLと同時実行のため明記

    '使用食材一時テーブルに存在する食材の使用実績有無ﾌﾗｸﾞを1にする
    xSql = xSql & " UPDATE [WM_食材使用可否取扱終了設定] SET"
    xSql = xSql & "   [使用実績有無ﾌﾗｸﾞ] = 1 "
    xSql = xSql & " FROM [WM_食材使用可否取扱終了設定] WITH (NOLOCK) "
    xSql = xSql & " INNER JOIN [M_店舗] WITH (NOLOCK) "
    xSql = xSql & "   ON [M_店舗].[企業CD] = [WM_食材使用可否取扱終了設定].[企業CD] "
    Select Case aplngKensakuKijunKubun
        Case P_CON_DISPLAY_SHOKUZAI_BASE
            xSql = xSql & " AND (   [M_店舗].[店舗CD] = [WM_食材使用可否取扱終了設定].[店舗CD] "
            xSql = xSql & "      OR (    [WM_食材使用可否取扱終了設定].[店舗CD] = 0 "
            xSql = xSql & "          AND [WM_食材使用可否取扱終了設定].[業態CD] = [M_店舗].[業態CD]) "
            xSql = xSql & "     ) "
        Case P_CON_DISPLAY_GYOTAI_BASE
            xSql = xSql & " AND [WM_食材使用可否取扱終了設定].[業態CD] = [M_店舗].[業態CD] "
        Case P_CON_DISPLAY_TENPO_BASE
            xSql = xSql & " AND [WM_食材使用可否取扱終了設定].[店舗CD] = [M_店舗].[店舗CD] "
    End Select
    xSql = xSql & " WHERE [WM_食材使用可否取扱終了設定].[SESSIONID]   = ? "
    xSql = xSql & "   AND [WM_食材使用可否取扱終了設定].[作成日時]    = ? "
    xSql = xSql & "   AND [WM_食材使用可否取扱終了設定].[サーバー名]  = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	Call xParameterList.AddVarchar(apstrServerName, 20)		'サーバー名, varchar(20)
    xSql = xSql & "   AND [WM_食材使用可否取扱終了設定].[企業食材CD] IN ("
    xSql = xSql & "     SELECT [企業食材CD] "
    xSql = xSql & "     FROM #shokuzaiList AS [TMP] "
    xSql = xSql & "     WHERE [TMP].[企業CD] = [M_店舗].[企業CD] "
    xSql = xSql & "       AND [TMP].[店舗CD] = [M_店舗].[店舗CD] "
    xSql = xSql & "  )"
    xSql = xSql & " OPTION (RECOMPILE); " '一時テーブル生成SQLと同時実行のため明記


    'タイムアウト180秒設定
    xParameterList.CommandTimeout = 180
    Call csOutputLogDebug("afInsertWork_MeisaiSearch_Tenpo(kensakuLoad_meisai.asp)", "タイムアウト値：xParameterList.CommandTimeout = " & xParameterList.CommandTimeout, agblnDebugMode)

	'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_UseDataExistsFlag(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        xTotalCount = xTotalCount + xDBResult.RecordCnt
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
    afUpdateWork_UseDataExistsFlag = True

End Function


Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'*              : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
	Dim xlngRecordFrom				'検索行番号開始
	Dim xlngRecordTo				'検索行番号終了
	Dim xSql
	Dim xParameterList
	Dim xDBResult
	Dim xTemp
	Dim xTempCnt
	Dim xTempTbl()
	Dim xIdx
	
	afGetWorkDataList = False
	
	xlngRecordFrom = aplngDisplayCount * (aplngCurrentPage - 1) + 1
	xlngRecordTo   = aplngDisplayCount * aplngCurrentPage
	
	Set xParameterList = New ParameterList

    '件数取得は初回検索時のみ
    If apstrSourceId = "" Then

	    'SQL文(件数取得)
	    xSql = ""
	    xSql = xSql & "SELECT"
	    xSql = xSql & " COUNT(*) AS 件数"
	    xSql = xSql & " FROM [WM_食材使用可否取扱終了設定] WITH(NOLOCK)"
	    xSql = xSql & " WHERE [SESSIONID] = ?"
	    xSql = xSql & " AND [作成日時] = ?"
	    xSql = xSql & " AND [サーバー名] = ?"
	    xSql = xSql & " AND [行番号] > 0"
	    Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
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
    Else
        'すでに取得している場合はその値を使用
        aplngDataCount = apRequestDataMap.GetLng("hidDataCount", 0)
	End If

	'SQL文(表示用リスト取得)
	xSql = ""

	xSql = xSql & "SELECT "
	xSql = xSql & " [WM_食材使用可否取扱終了設定].[企業CD] "
	xSql = xSql & ",[WM_食材使用可否取扱終了設定].[店舗CD] "
	xSql = xSql & ",[WM_食材使用可否取扱終了設定].[企業食材CD] "
	xSql = xSql & ",[WM_食材使用可否取扱終了設定].[業者食材CD] "
	xSql = xSql & ",[WM_食材使用可否取扱終了設定].[店舗名称] "
	xSql = xSql & ",[WM_食材使用可否取扱終了設定].[食材名称] "
	xSql = xSql & ",[WM_食材使用可否取扱終了設定].[食材ID] "
	xSql = xSql & ",[WM_食材使用可否取扱終了設定].[取扱終了日_食材ﾏｽﾀ編集] "
	xSql = xSql & ",[WM_食材使用可否取扱終了設定].[取扱終了日_店舗仕入先ﾏｽﾀ] "
	xSql = xSql & ",[WM_食材使用可否取扱終了設定].[店舗取扱終了日_発注仕入] "
	xSql = xSql & ",[WM_食材使用可否取扱終了設定].[店舗取扱終了日_発注仕入編集] "
	xSql = xSql & ",[WM_食材使用可否取扱終了設定].[店舗取扱終了日_在庫] "
	xSql = xSql & ",[WM_食材使用可否取扱終了設定].[店舗取扱終了日_在庫編集] "
	xSql = xSql & ",[WM_食材使用可否取扱終了設定].[業態取扱終了日_発注仕入] "
	xSql = xSql & ",[WM_食材使用可否取扱終了設定].[業態取扱終了日_発注仕入編集] "
	xSql = xSql & ",[WM_食材使用可否取扱終了設定].[業態取扱終了日_在庫] "
	xSql = xSql & ",[WM_食材使用可否取扱終了設定].[業態取扱終了日_在庫編集] "
	xSql = xSql & ",[WM_食材使用可否取扱終了設定].[仕入先CD] "
	xSql = xSql & ",[WM_食材使用可否取扱終了設定].[仕入先名称] "
	xSql = xSql & ",[WM_食材使用可否取扱終了設定].[配送部門CD] "
	xSql = xSql & ",[WM_食材使用可否取扱終了設定].[配送部門名称] "
	xSql = xSql & ",[WM_食材使用可否取扱終了設定].[営業所CD] "
	xSql = xSql & ",[WM_食材使用可否取扱終了設定].[営業所名称] "
	xSql = xSql & ",[WM_食材使用可否取扱終了設定].[業態CD] "
	xSql = xSql & ",[WM_食材使用可否取扱終了設定].[業態名称] "
	xSql = xSql & ",[WM_食材使用可否取扱終了設定].[業態不使用ﾌﾗｸﾞ] "
	xSql = xSql & ",[WM_食材使用可否取扱終了設定].[店舗不使用ﾌﾗｸﾞ] "
	xSql = xSql & ",[WM_食材使用可否取扱終了設定].[業態不使用ﾌﾗｸﾞ_編集] "
	xSql = xSql & ",[WM_食材使用可否取扱終了設定].[店舗不使用ﾌﾗｸﾞ_編集] "
	xSql = xSql & ",[WM_食材使用可否取扱終了設定].[行番号] "
	xSql = xSql & ",[WM_食材使用可否取扱終了設定].[発注分類_業店ﾌﾗｸﾞ] "
	xSql = xSql & ",[WM_食材使用可否取扱終了設定].[発注分類CD] "
	xSql = xSql & ",[WM_食材使用可否取扱終了設定].[発注分類名称] "
	xSql = xSql & ",[WM_食材使用可否取扱終了設定].[優先順位] "
	xSql = xSql & ",[WM_食材使用可否取扱終了設定].[地区CD] "
	xSql = xSql & ",[WM_食材使用可否取扱終了設定].[大分類CD] "
	xSql = xSql & ",[WM_食材使用可否取扱終了設定].[中分類CD] "
	xSql = xSql & ",[WM_食材使用可否取扱終了設定].[更新日] "
	xSql = xSql & ",[WM_食材使用可否取扱終了設定].[表示フラグ] "
	xSql = xSql & ",[WM_食材使用可否取扱終了設定].[仕入先業態単位設定不可ﾌﾗｸﾞ] "
    xSql = xSql & ",[WM_食材使用可否取扱終了設定].[使用実績有無ﾌﾗｸﾞ] "
    xSql = xSql & ",ISNULL([M_業者企業食材].[取扱終了日], '9999/99/99') "

	xSql = xSql & " FROM [WM_食材使用可否取扱終了設定] WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN [M_業者企業食材] WITH(NOLOCK)"
    xSql = xSql & "   ON [M_業者企業食材].[食材ID] = [WM_食材使用可否取扱終了設定].[食材ID]"
	xSql = xSql & " WHERE [WM_食材使用可否取扱終了設定].[SESSIONID] = ?"
	xSql = xSql & " AND [WM_食材使用可否取扱終了設定].[作成日時] = ?"
	xSql = xSql & " AND [WM_食材使用可否取扱終了設定].[サーバー名] = ?"
	xSql = xSql & " AND [WM_食材使用可否取扱終了設定].[行番号] BETWEEN ? AND ?"
	xSql = xSql & " ORDER BY [WM_食材使用可否取扱終了設定].[行番号]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	Call xParameterList.AddVarchar(apstrServerName, 20)		'サーバー名, varchar(20)
	Call xParameterList.AddNumeric(xlngRecordFrom, 6, 0)	'行番号, numeric(6, 0)
	Call xParameterList.AddNumeric(xlngRecordTo, 6, 0)		'行番号, numeric(6, 0)

    Set apMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_meisai.asp)")
    Select Case apMeisaiDBResult.Code
    Case SQL_SUCCESS
        Dim xTempDate1
        Dim xTempDate2
        Dim xMinDate
        apMaxShokuzaiEndDate = "0000/00/00"
        For xIdx = 0 To apMeisaiDBResult.RecordCnt - 1
            xTempDate1 = CStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TREAT_END_DATE_SHOKUZAI, xIdx))
            If apstrWkComType = CON_SIIRE Then
                xTempDate2 = CStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_KIGYO_SHOKUZAI_END_DATE, xIdx))
            Else
                '本部ログオン時、M_業者企業食材.取扱終了日は参照する必要なし
                xTempDate2 = "9999/99/99"
            End If
            If xTempDate1 < xTempDate2 Then
                xMinDate = xTempDate1
            Else
                xMinDate = xTempDate2
            End If
            If xMinDate > apMaxShokuzaiEndDate Then
                apMaxShokuzaiEndDate = xMinDate
            End If
	    Next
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

Function afGetEndDateDataForAlert()
'************************************************************************
'*  関数名      : Function afGetEndDateDataForAlert
'*  機能概要    : 確認メッセージ表示用の取扱終了日関連データを取得する
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 表示中のページは画面操作によって設定が変動するため、取得対象は表示外のページのみ
'*  更新履歴    : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
	Dim xlngRecordFrom				'検索行番号開始
	Dim xlngRecordTo				'検索行番号終了
	Dim xSql
	Dim xParameterList
    Dim xTempDBResult
	
	afGetEndDateDataForAlert = False

    xlngRecordFrom = aplngDisplayCount * (aplngCurrentPage - 1) + 1
	xlngRecordTo   = aplngDisplayCount * aplngCurrentPage
	
	Set xParameterList = New ParameterList

	'SQL文
	xSql = ""
	xSql = xSql & "SELECT ISNULL(MAX(CASE WHEN [店舗CD] = 0 "
    xSql = xSql & "                THEN CASE WHEN [業態取扱終了日_発注仕入編集] <> '9999/99/99' "
    xSql = xSql & "                           AND [業態取扱終了日_在庫編集] = '9999/99/99' THEN [業態取扱終了日_発注仕入編集] ELSE '' END "
    xSql = xSql & "                ELSE CASE WHEN [店舗取扱終了日_発注仕入編集] <> '9999/99/99' "
    xSql = xSql & "                           AND [店舗取扱終了日_在庫編集] = '9999/99/99' THEN [店舗取扱終了日_発注仕入編集] ELSE '' END "
    xSql = xSql & "           END), '') AS 最大発注仕入終了日 "
    '★ 最小在庫棚卸終了日は運用上 '9999/99/99' 以外で取得されるパターンは無いが、既存に合わせて念のため実装 ★
    xSql = xSql & "      ,ISNULL(MIN(CASE WHEN [店舗CD] = 0 "
    xSql = xSql & "                THEN CASE WHEN [業態取扱終了日_発注仕入編集] = '9999/99/99' THEN [業態取扱終了日_在庫編集] ELSE '' END "
    xSql = xSql & "                ELSE CASE WHEN [業態取扱終了日_発注仕入編集] = '9999/99/99' THEN [店舗取扱終了日_在庫編集] ELSE '' END "
    xSql = xSql & "           END), '') AS 最小在庫棚卸終了日 "
    xSql = xSql & "      ,CASE WHEN SUM( "
    xSql = xSql & "                     CASE WHEN "
    xSql = xSql & "                          CASE WHEN [店舗CD] = 0 THEN CASE WHEN [業態不使用ﾌﾗｸﾞ_編集] = 0 THEN [業態取扱終了日_発注仕入編集] ELSE '0000/00/00' END "
    xSql = xSql & "                                                 ELSE CASE WHEN ([業態不使用ﾌﾗｸﾞ_編集] = 0 AND [店舗不使用ﾌﾗｸﾞ_編集] = 0) THEN [店舗取扱終了日_発注仕入編集] ELSE '0000/00/00' END "
    xSql = xSql & "                          END = '9999/99/99' THEN 1 ELSE 0 "
    xSql = xSql & "                     END "
    xSql = xSql & "                    ) > 0 THEN 1 ELSE 0 END AS 発注仕入終了日未設定行存在フラグ "
    xSql = xSql & "      ,CASE WHEN SUM( "
    xSql = xSql & "                     CASE WHEN "
    xSql = xSql & "                          CASE WHEN [店舗CD] = 0 THEN CASE WHEN [業態不使用ﾌﾗｸﾞ_編集] = 0 THEN [業態取扱終了日_在庫編集] ELSE '0000/00/00' END "
    xSql = xSql & "                                                 ELSE CASE WHEN ([業態不使用ﾌﾗｸﾞ_編集] = 0 AND [店舗不使用ﾌﾗｸﾞ_編集] = 0) THEN [店舗取扱終了日_在庫編集] ELSE '0000/00/00' END "
    xSql = xSql & "                          END <> '9999/99/99' THEN 1 ELSE 0 "
    xSql = xSql & "                     END "
    xSql = xSql & "                    ) > 0 THEN 1 ELSE 0 END AS 在庫棚卸終了日設定済行存在フラグ "
	xSql = xSql & "  FROM [WM_食材使用可否取扱終了設定] WITH(NOLOCK) "
	xSql = xSql & " WHERE [SESSIONID] = ? "
	xSql = xSql & "   AND [作成日時] = ? "
	xSql = xSql & "   AND [サーバー名] = ? "
    xSql = xSql & "   AND [行番号] NOT BETWEEN ? AND ?"

	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	Call xParameterList.AddVarchar(apstrServerName, 20)		'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(xlngRecordFrom, 6, 0)	'行番号, numeric(6, 0)
	Call xParameterList.AddNumeric(xlngRecordTo, 6, 0)		'行番号, numeric(6, 0)

    Set xTempDBResult = cfSelectArrayData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_meisai.asp)")
    Select Case xTempDBResult.Code
    Case SQL_SUCCESS
    '9999/99/99（未設定）は空文字として取得する
        apdateMaxEndDate_Hacchu = cfIIf(xTempDBResult.RecordTbl(0, 0) = "9999/99/99", "", xTempDBResult.RecordTbl(0, 0))
        apdateMinEndDate_Zaiko  = cfIIf(xTempDBResult.RecordTbl(1, 0) = "9999/99/99", "", xTempDBResult.RecordTbl(1, 0))
        apblnExistsEmptyEndDate_Hacchu   = (xTempDBResult.RecordTbl(2, 0) = "1")
        apblnExistsSettingEndDate_Zaiko  = (xTempDBResult.RecordTbl(3, 0) = "1")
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

	afGetEndDateDataForAlert = True
    
End Function

Function afGetWork_DisplayShokuzaiEndDateSetting()
'************************************************************************
'*  関数名      : Function afGetWork_DisplayShokuzaiEndDateSetting
'*  機能概要    : 食材の取扱終了日設定ボタンの表示フラグを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 食材ベース検索の場合のみSQL発行
'*  更新履歴    : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xTempDBResult
	
	afGetWork_DisplayShokuzaiEndDateSetting = False
	
	Set xParameterList = New ParameterList

	'SQL文（企業食材 1件 に対して業者食材 1件 が紐づいている または 半製品 であるか？）
	xSql = ""
	xSql = xSql & "SELECT TOP 1 'X' "
    xSql = xSql & "  FROM [M_企業食材] WITH(NOLOCK) "
    xSql = xSql & "  LEFT JOIN [M_業者企業食材] WITH(NOLOCK) "
    xSql = xSql & "    ON [M_業者企業食材].[企業CD]     = [M_企業食材].[企業CD] "
    xSql = xSql & "   AND [M_業者企業食材].[企業食材CD] = [M_企業食材].[企業食材CD] "
    xSql = xSql & " WHERE [M_企業食材].[企業CD]     = ? "
    xSql = xSql & "   AND [M_企業食材].[企業食材CD] = ? "
    If apstrWkComType = CON_HONBU Then
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD, numeric(8, 0)
    ElseIf apstrWkComType = CON_SIIRE Then
        Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)		        '企業CD, numeric(8, 0)
    End If
	Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)		'企業食材CD, varchar(13)
    xSql = xSql & " GROUP BY [M_企業食材].[企業食材CD], [M_企業食材].[半製品区分] "
    xSql = xSql & "HAVING COUNT([M_業者企業食材].[食材ID]) = 1 OR [M_企業食材].[半製品区分] = 1 "

    Set xTempDBResult = cfSelectArrayData(xSql, xParameterList, "afGetWork_DisplayShokuzaiEndDateSetting(kensakuLoad_meisai.asp)")
    Select Case xTempDBResult.Code
    Case SQL_SUCCESS
        '企業食材 1件 に対して業者食材 1件 が紐づいているならボタン表示
        apblnDisplayShokuzaiEndDateSetting = True
    Case SQL_DATA_NONE
        'レコードが取得されない = 業者食材が 2件 以上紐づいている
        apblnDisplayShokuzaiEndDateSetting = False
    Case Else
        'SQL_NG
        If xTempDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = New ParameterList

	'SQL文（承認チェック）
    '仕入先ログオン時は承認チェック不要
    If apblnDisplayShokuzaiEndDateSetting Then
        If apstrWkComType = CON_HONBU Then
	        xSql = ""
	        xSql = xSql & "SELECT TOP 1 [ステータス] "
            xSql = xSql & "  FROM [M_業者企業食材] WITH(NOLOCK) "
            xSql = xSql & " INNER JOIN [M_業者企業食材_承認履歴] WITH(NOLOCK) "
            xSql = xSql & "    ON [M_業者企業食材_承認履歴].[食材ID] = [M_業者企業食材].[食材ID] "
            xSql = xSql & " WHERE [M_業者企業食材].[企業CD]     = ? "
            xSql = xSql & "   AND [M_業者企業食材].[企業食材CD] = ? "
            If apstrWkComType = CON_HONBU Then
                Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD, numeric(8, 0)
            ElseIf apstrWkComType = CON_SIIRE Then
                Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)		        '企業CD, numeric(8, 0)
            End If
	        Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)		'企業食材CD, varchar(13)
            xSql = xSql & " ORDER BY [M_業者企業食材_承認履歴].[更新日時] DESC "

            Set xTempDBResult = cfSelectFirstData(xSql, xParameterList, "afGetWork_DisplayShokuzaiEndDateSetting(kensakuLoad_meisai.asp)")
            Select Case xTempDBResult.Code
            Case SQL_SUCCESS
                If CLng(xTempDBResult.FirstData) = P_CON_SHONIN_STATUS_APPROVED Or _
                   CLng(xTempDBResult.FirstData) = P_CON_SHONIN_STATUS_CONFIRMED Then
                    '承認済みの場合はチェックＯＫ
                    apblnDisplayShokuzaiEndDateSetting = True
                Else
                    '未承認、または却下済みの場合はチェックＮＧ
                    apblnDisplayShokuzaiEndDateSetting = False
                End If
            Case SQL_DATA_NONE
                '取得データ無しの場合はチェックＯＫ
                apblnDisplayShokuzaiEndDateSetting = True
            Case Else
                'SQL_NG
                If xTempDBResult.IsSystemRetryPossible() Then
                    aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
                Else
                    aplngResultCode = G_CON_RESULT_CODE_NG
                End If
                Set xParameterList = Nothing
                Exit Function
            End Select
        End If
    End If

    Set xParameterList = Nothing
	afGetWork_DisplayShokuzaiEndDateSetting = True
    
End Function


Function afCheckGyotaiNoUseOnOff()
'************************************************************************
'*  関数名      : afCheckGyotaiNoUseOnOff
'*  機能概要    : 業態編集使用不可の判定（業態単位で判定）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************

	Dim xSql
	Dim xParameterList
	Dim xDBResult

    afCheckGyotaiNoUseOnOff = False

	Set xParameterList = New ParameterList

	'SQL文(件数取得)
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " TOP 1 * "
	xSql = xSql & " FROM [WM_食材使用可否取扱終了設定] WITH(NOLOCK)"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [サーバー名] = ?"
	xSql = xSql & " AND [仕入先業態単位設定不可ﾌﾗｸﾞ] = 1"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	Call xParameterList.AddVarchar(apstrServerName, 20)		'サーバー名, varchar(20)
	
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afCheckGyotaiNoUseOnOff(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        aplngGyotaiNoUseOnOff = P_CON_GYOTAI_NOUSE_ON
    Case SQL_DATA_NONE
        aplngGyotaiNoUseOnOff = P_CON_GYOTAI_NOUSE_OFF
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
    xParameterList.Clear()
    afCheckGyotaiNoUseOnOff = True

End Function


Function afGetKensakuJyokenData()
'************************************************************************
'*  関数名      : afGetKensakuJyokenData
'*  機能概要    : 検索条件部表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'*              : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xDBResult
    Dim xlngWorkKigyoCd

    If apstrWkComType = CON_HONBU Then
        xlngWorkKigyoCd = aplngLogonKigyoCd
    ElseIf apstrWkComType = CON_SIIRE Then
        xlngWorkKigyoCd = aplngKigyoCd
    End If
	
	afGetKensakuJyokenData = False
	
	Set xParameterList = New ParameterList

	'SQL文
	xSql = ""
    Select Case True
        Case aplngKensakuKijunKubun = P_CON_DISPLAY_SHOKUZAI_BASE And apstrWkComType = CON_HONBU
		    xSql = xSql & "SELECT TOP 1  "
		    xSql = xSql & "  0 AS 企業CD "
		    xSql = xSql & "  , '' AS 企業名称 "
		    xSql = xSql & "  , '' AS 企業略称 "
		    xSql = xSql & "  , ISNULL([M_仕入先].[仕入先CD], 0) AS 仕入先CD "
		    xSql = xSql & "  , ISNULL([M_仕入先].[仕入先名称], '') AS 仕入先名称 "
		    xSql = xSql & "  , ISNULL([M_仕入先].[仕入先略称], '') AS 仕入先略称 "
		    xSql = xSql & "  , 0 AS 業態CD "
		    xSql = xSql & "  , '' AS 業態名称 "
		    xSql = xSql & "  , 0 AS 店舗CD "
		    xSql = xSql & "  , '' AS 店舗名称 "
		    xSql = xSql & "  , [M_企業食材].[企業食材CD] AS 食材CD "
		    xSql = xSql & "  , [M_企業食材].[企業食材名称] AS 食材名称 "
		    xSql = xSql & "  , ISNULL([M_業者企業食材].[規格], '') AS 規格名称 "
		    xSql = xSql & "FROM [M_企業食材] WITH (NOLOCK)  "
		    xSql = xSql & "  LEFT JOIN [M_業者企業食材] WITH (NOLOCK)  "
		    xSql = xSql & "    ON [M_業者企業食材].[食材ID] = CASE  "
		    xSql = xSql & "      WHEN [M_企業食材].[新仕入先開始日] <= ?  "
		    Call xParameterList.AddVarchar(apdateKijunDate, 10)		'新仕入先開始日, varchar(10)
		    xSql = xSql & "      THEN [M_企業食材].[新食材ID]  "
		    xSql = xSql & "      ELSE [M_企業食材].[旧食材ID]  "
		    xSql = xSql & "      END  "
		    xSql = xSql & "  LEFT JOIN [M_仕入先] WITH (NOLOCK)  "
		    xSql = xSql & "    ON [M_仕入先].[仕入先CD] = [M_業者企業食材].[業者CD]  "
		    xSql = xSql & "WHERE [M_企業食材].[企業CD] = ? "
		    xSql = xSql & "  AND [M_企業食材].[企業食材CD] = ? "
		    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD, numeric(8, 0)
		    Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)		'企業食材CD, varchar(13)

        Case aplngKensakuKijunKubun = P_CON_DISPLAY_SHOKUZAI_BASE And apstrWkComType = CON_SIIRE
		    xSql = xSql & "SELECT TOP 1  "
		    xSql = xSql & "  [M_企業].[企業CD] AS 企業CD "
		    xSql = xSql & "  , [M_企業].[企業名称] AS 企業名称 "
		    xSql = xSql & "  , [M_企業].[企業略称] AS 企業略称 "
		    xSql = xSql & "  , 0 AS 仕入先CD "
		    xSql = xSql & "  , '' AS 仕入先名称 "
		    xSql = xSql & "  , '' AS 仕入先略称 "
		    xSql = xSql & "  , 0 AS 業態CD "
		    xSql = xSql & "  , '' AS 業態名称 "
		    xSql = xSql & "  , 0 AS 店舗CD "
		    xSql = xSql & "  , '' AS 店舗名称 "
		    xSql = xSql & "  , [M_企業食材].[企業食材CD] AS 企業食材CD "
		    xSql = xSql & "  , [M_企業食材].[企業食材名称] AS 企業食材名称 "
		    xSql = xSql & "  , ISNULL([M_業者企業食材].[規格], '') AS 規格名称 "
            xSql = xSql & "  , [M_業者企業食材].[業者食材CD] AS 業者食材CD "
		    xSql = xSql & "  , [M_業者企業食材].[業者食材名称] AS 業者食材名称 "
		    xSql = xSql & "FROM [M_業者企業食材] WITH(NOLOCK) "
		    xSql = xSql & "  LEFT JOIN [M_企業食材] WITH(NOLOCK) "
		    xSql = xSql & "    ON [M_企業食材].[企業CD] = [M_業者企業食材].[企業CD] "
		    xSql = xSql & "   AND [M_企業食材].[企業食材CD] = [M_業者企業食材].[企業食材CD] "
		    xSql = xSql & "  LEFT JOIN [M_企業] WITH(NOLOCK) "
		    xSql = xSql & "    ON [M_企業].[企業CD] = [M_業者企業食材].[企業CD] "
		    xSql = xSql & "WHERE [M_業者企業食材].[業者CD] = ? "
		    xSql = xSql & "  AND [M_業者企業食材].[企業CD] = ? "
		    xSql = xSql & "  AND [M_業者企業食材].[企業食材CD] = ? "
		    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'業者CD, numeric(8, 0)
		    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			    '企業CD, numeric(8, 0)
		    Call xParameterList.AddVarchar(apstrKigyoShokuzaiCd, 13)		'企業食材CD, varchar(13)
        Case aplngKensakuKijunKubun = P_CON_DISPLAY_GYOTAI_BASE
		    xSql = xSql & "SELECT TOP 1 "
		    xSql = xSql & "  M_企業.企業CD "
		    xSql = xSql & "  , M_企業.企業名称 "
		    xSql = xSql & "  , M_業態.業態CD "
		    xSql = xSql & "  , M_業態.業態名称 "
		    xSql = xSql & "FROM M_業態 WITH(NOLOCK) "
		    xSql = xSql & "  INNER JOIN M_企業 WITH(NOLOCK) "
		    xSql = xSql & "    ON  M_業態.企業CD = M_企業.企業CD "
		    xSql = xSql & "WHERE "
		    xSql = xSql & "  M_業態.業態CD = ? "
		    xSql = xSql & "  AND M_業態.企業CD = ? "
    		Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)			        '業態CD, numeric(4, 0)
            Call xParameterList.AddNumeric(xlngWorkKigyoCd, 8, 0)			'企業CD, numeric(8, 0)
            
        Case aplngKensakuKijunKubun = P_CON_DISPLAY_TENPO_BASE
 		    xSql = xSql & "SELECT TOP 1 "
		    xSql = xSql & "  M_企業.企業CD "
		    xSql = xSql & "  , M_企業.企業名称 "
		    xSql = xSql & "  , M_業態.業態CD "
		    xSql = xSql & "  , M_業態.業態名称 "
		    xSql = xSql & "  , M_店舗.店舗CD "
		    xSql = xSql & "  , M_店舗.店舗名称 "
		    xSql = xSql & "FROM M_店舗 WITH(NOLOCK) "
		    xSql = xSql & "  INNER JOIN M_業態 WITH(NOLOCK) "
		    xSql = xSql & "    ON  M_店舗.企業CD = M_業態.企業CD "
		    xSql = xSql & "    AND M_店舗.業態CD = M_業態.業態CD "
		    xSql = xSql & "  INNER JOIN M_企業 WITH(NOLOCK) "
		    xSql = xSql & "    ON  M_店舗.企業CD = M_企業.企業CD "
	        xSql = xSql & "  INNER JOIN( "
            If apstrWkComType = CON_HONBU Then
                xSql = xSql & cfGetSelectedTenpoSubQuery_Param(SYS_PORTAL_ID_LOGIN_KBN_NORMAL, xlngWorkKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, apstrKitenDay, 0, aplngTenpoCd, xParameterList)
            ElseIf apstrWkComType = CON_SIIRE Then
                xSql = xSql & "  SELECT 企業CD, 店舗CD FROM M_店舗 WK_JOIN店舗 WITH (NOLOCK) WHERE 企業CD = ? "
                Call xParameterList.AddNumeric(xlngWorkKigyoCd, 8, 0)			'企業CD, numeric(8, 0)
                xSql = xSql & "  AND 店舗CD = ? "
			    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)		        '店舗CD…Numeric(4, 0)
            End If
	        xSql = xSql & "  ) AS WK_選択店舗 "
	        xSql = xSql & "    ON WK_選択店舗.企業CD = M_店舗.企業CD "
	        xSql = xSql & "   AND WK_選択店舗.店舗CD = M_店舗.店舗CD "
		    xSql = xSql & "WHERE "
		    xSql = xSql & "  M_店舗.企業CD = ? "
    		Call xParameterList.AddNumeric(xlngWorkKigyoCd, 8, 0)			'企業CD, numeric(8, 0)
    End Select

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


Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'*              : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************

	Dim xstrShokuzaiText
	Dim xMaxPage			'総ページ数
	Dim xStyleBtnPrev		'前ページボタン表示スタイル
	Dim xStyleBtnNext		'次ページボタン表示スタイル
	Dim xKeyBreakCodeGyotai
	Dim xKeyBreakNameGyotai
	Dim xKeyOutputCodeGyotai
	Dim xKeyOutputNameGyotai
	Dim xEndDateWidth
	Dim xIdx
    Dim xGyotaiIdx
    Dim xlngTableHeight
    Dim xlngMarginLeftComment
    Dim xstrKijunName
	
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

    If aplngKensakuKijunKubun = P_CON_DISPLAY_SHOKUZAI_BASE Then
        If apstrWkComType = CON_SIIRE Then
            xlngTableHeight = 60
        Else
            xlngTableHeight = 43
        End If
    Else
        xlngTableHeight = 30
    End If
	
Response.Clear()
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"
%>
<% If apstrSourceId = "" Then %>
	<table>
	<tr>
		<td>
			<div class="divKensakuJyoken" style="margin : 5px;height:<% cwStr(xlngTableHeight) %>px">
                <%
                    '●検索条件表示部
                    Call asCreateHtmlKensakuJyokenLeft()
                %>
			</div>
		</td>
		<td>
			<div class="divKensakuJyoken" style="margin : 5px;height:<% cwStr(xlngTableHeight) %>px">
                <%
                    '●終了日設定入力部
                    Call asCreateHtmlKensakuJyokenRight()
                %>

			</div>
		</td>
	</tr>
	</table>
<div id="divReDisplayArea">
<% End If %>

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
		<td width="70px" class="cell_left" nowrap>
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
		<td width="420" class="cell_center">
            <span style="color:red">文字色赤</span>
            <span>：業態、店舗で使用できなくなる原因となる日付設定</span>
		</td>
	</tr>
	</table>
</div>

<div id="divResult_MeisaiSearch">
	<table class="tbl_radius tbl_shadow " >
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

	xKeyBreakCodeGyotai = 0
	xKeyBreakNameGyotai = ""
	%>
	</table>
    <% If aplngGyotaiNoUseOnOff = P_CON_GYOTAI_NOUSE_ON Then %>
        <div style="margin-left:16px;margin-top:7px">
            <label class="lbl_highlight_red">※</label>
            <label>：企業側の設定により、業態設定不可の業態</label>
        </div>
    <% End If %>
    <% If aplngSiyoShokuzaiKubunValue_Shiiresaki = P_CON_SIYO_SHOKUZAI_KUBUN_SIIRE_OFF And apstrWkComType = CON_SIIRE Then %>
        <%
        If aplngGyotaiNoUseOnOff = P_CON_GYOTAI_NOUSE_ON Then
            '上記「企業側の設定により、・・・」のメッセージ表示時は、位置を合わせる
            xlngMarginLeftComment = "14px"
        Else
            xlngMarginLeftComment = "0px"
        End If 
        Select Case aplngKensakuKijunKubun
            Case P_CON_DISPLAY_SHOKUZAI_BASE
                Select Case True
                    Case aplngSetteiTani(0) = P_CON_SETTEI_TANI_ON  And aplngSetteiTani(1) = P_CON_SETTEI_TANI_ON
                        xstrKijunName = "業態、店舗"
                    Case aplngSetteiTani(0) = P_CON_SETTEI_TANI_ON  And aplngSetteiTani(1) = P_CON_SETTEI_TANI_OFF
                        xstrKijunName = "業態"
                    Case aplngSetteiTani(0) = P_CON_SETTEI_TANI_OFF And aplngSetteiTani(1) = P_CON_SETTEI_TANI_ON
                        xstrKijunName = "店舗"
                End Select
            Case P_CON_DISPLAY_GYOTAI_BASE
                xstrKijunName = "食材"
            Case P_CON_DISPLAY_TENPO_BASE
                xstrKijunName = "食材"
        End Select
        %>
        <% '使用不可の場合は追加メッセージあり' %>
        <table style="margin-top:3px;margin-left:<% cwStr(xlngMarginLeftComment) %>;">
            <tr>
                <td class="cell_field_gray" style="width:20px; height:20px">

                </td>
                <td>
                    ：企業設定で使用不可の<% cwStr(xstrKijunName) %>
                </td>
            </tr>
        </table>
    <% End If %>
</div>
<input type="hidden" id="hidMeisaiSearchResult"	value="0" />
<input type="hidden" id="strWorkCreateDate"		value="<% cwStr(apstrWorkCreateDate) %>" />
<input type="hidden" id="lngRecordCnt"			value="<% cwStr(apMeisaiDBResult.RecordCnt) %>" />
<input type="hidden" id="hidCurrentPage"		value="<% cwStr(aplngCurrentPage) %>" />
<input type="hidden" id="hidMaxPage"			value="<% cwStr(xMaxPage) %>" />
<input type="hidden" id="hidDataCount"			value="<% cwStr(aplngDataCount) %>" />
<input type="hidden" id="strSourceId" />
<input type="hidden" id="dateSystemDate"        value="<% cwStr(apdateSystemDate) %>" />
<input type="hidden" id="dateMaxEndDate_Hacchu" value="<% cwStr(apdateMaxEndDate_Hacchu) %>" />
<input type="hidden" id="dateMinEndDate_Zaiko"  value="<% cwStr(apdateMinEndDate_Zaiko) %>" />
<input type="hidden" id="blnExistsEmptyEndDate_Hacchu"   value="<% cwStr(cfIIf(apblnExistsEmptyEndDate_Hacchu, "true", "false")) %>" />
<input type="hidden" id="blnExistsSettingEndDate_Zaiko"  value="<% cwStr(cfIIf(apblnExistsSettingEndDate_Zaiko, "true", "false")) %>" />
<input type="hidden" id="strSettingAllShoriMode"         value="" />
<input type="hidden" id="strMaxShokuzaiEndDate"         value="<% cwStr(apMaxShokuzaiEndDate) %>" />

<input type="hidden" id="hidKijunDate"			value="<% cwStr(apdateKijunDate) %>" />
<input type="hidden" id="hidEnabledZaiko" 		value="<% cwStr(cfIIf(apblnEnabledZaiko, 1, 0)) %>">
<input type="hidden" id="hidKigyoShokuzaiCd" 	value="<% cwStr(apstrKigyoShokuzaiCd) %>">
<input type="hidden" id="hidSortOrder" 			value="<% cwStr(apintSortOrder) %>">
<input type="hidden" id="hidKigyoCd" 			value="<% cwStr(aplngKigyoCd) %>">
<input type="hidden" id="hidReuseGyotaiCd" 		value="<% cwStr(aplngGyotaiCd) %>">
<input type="hidden" id="hidReuseTenpoCd" 		value="<% cwStr(aplngTenpoCd) %>">
<input type="hidden" id="hidShokuzaiNameHokan"  value="<% cwStr(apstrShokuzaiName) %>">
<input type="hidden" id="hidSetteiTani_0"       value="<% cwStr(aplngSetteiTani(0)) %>">
<input type="hidden" id="hidSetteiTani_1"       value="<% cwStr(aplngSetteiTani(1)) %>">
<input type="hidden" id="hidOutputCondition"    value="<% cwStr(aplngOutputCondition) %>">
<input type="hidden" id="hidSiyoShokuzaiKubun_work"       value="<% cwStr(aplngSiyoShokuzaiKubunValue) %>">
<input type="hidden" id="hidGyotaiEndSiyoKubun_work"      value="<% cwStr(aplngGyotaiEndSiyoKubunValue) %>">
<input type="hidden" id="hidKensakuKijunKubun_work"       value="<% cwStr(aplngKensakuKijunKubun) %>">
<input type="hidden" id="hidSiyoShokuzaiKubunShiiresaki_work"       value="<% cwStr(aplngSiyoShokuzaiKubunValue_Shiiresaki) %>">
<input type="hidden" id="hidKigyoShiiresakiCd"  value="<% cwStr(aplngKigyoShiiresakiCd) %>" />

<% If apstrSourceId = "" Then %>
</div>
<% End If %>
<%
End Sub

%>
<%
Sub asCreateHtmlKensakuJyokenLeft()
'************************************************************************
'*  関数名      : Sub asCreateHtmlKensakuJyokenLeft()
'*  機能概要    : 検索条件表示の左側作成（振り分け）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
    Select Case aplngKensakuKijunKubun
        Case P_CON_DISPLAY_SHOKUZAI_BASE
            Call asCreateHtmlKensakuJyokenLeft_Shokuzai()
        Case P_CON_DISPLAY_GYOTAI_BASE
            Call asCreateHtmlKensakuJyokenLeft_Gyotai()
        Case P_CON_DISPLAY_TENPO_BASE
            Call asCreateHtmlKensakuJyokenLeft_Tenpo()
    End Select

End Sub

Sub asCreateHtmlKensakuJyokenLeft_Shokuzai()
'************************************************************************
'*  関数名      : Sub asCreateHtmlKensakuJyokenLeft_Shokuzai()
'*  機能概要    : 検索条件表示の左側作成（食材ベース検索時）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'*              : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
    Dim xstrKigyoCd
    Dim xstrKigyoName
    Dim xstrShiiresakiCd
    Dim xstrShiiresakiName
    Dim xstrShokuzaiCd
    Dim xstrShokuzaiName
    Dim xstrGyoshaShokuzaiCd
    Dim xstrGyoshaShokuzaiName
    Dim xstrKikakuName
    Dim xstrSetteiTani
    
    '企業CD、企業名
    If cLng(apKensakuJyokenInfo.RecordTbl(P_CON_IDX_LEFT_S_KIGYO_CD, 0)) = 0 Then
        xstrKigyoCd = ""
    Else
        xstrKigyoCd = "（" & cStr(apKensakuJyokenInfo.RecordTbl(P_CON_IDX_LEFT_S_KIGYO_CD, 0)) & "）"
    End If
    If cStr(apKensakuJyokenInfo.RecordTbl(P_CON_IDX_LEFT_S_KIGYO_NAME, 0)) = "" Then
        xstrKigyoName = ""
    Else
        xstrKigyoName = cStr(apKensakuJyokenInfo.RecordTbl(P_CON_IDX_LEFT_S_KIGYO_NAME, 0))
    End If

    '仕入先CD、仕入先名
    If cLng(apKensakuJyokenInfo.RecordTbl(P_CON_IDX_LEFT_S_SHIIRESAKI_CD, 0)) = 0 Then
        xstrShiiresakiCd = ""
    Else
        xstrShiiresakiCd = "（" & cStr(apKensakuJyokenInfo.RecordTbl(P_CON_IDX_LEFT_S_SHIIRESAKI_CD, 0)) & "）"
    End If
    If cStr(apKensakuJyokenInfo.RecordTbl(P_CON_IDX_LEFT_S_SHIIRESAKI_NAME, 0)) = "" Then
        xstrShiiresakiName = ""
    Else
        xstrShiiresakiName = cStr(apKensakuJyokenInfo.RecordTbl(P_CON_IDX_LEFT_S_SHIIRESAKI_NAME, 0))
    End If

    '企業食材CD、企業食材名、規格名
    If cStr(apKensakuJyokenInfo.RecordTbl(P_CON_IDX_LEFT_S_KIGYO_SHOKUZAI_CD, 0)) = "" Then
        xstrShokuzaiCd = ""
    Else
        xstrShokuzaiCd = "（" & cStr(apKensakuJyokenInfo.RecordTbl(P_CON_IDX_LEFT_S_KIGYO_SHOKUZAI_CD, 0)) & "）"
    End If
    apstrShokuzaiName = ""
    If cStr(apKensakuJyokenInfo.RecordTbl(P_CON_IDX_LEFT_S_KIGYO_SHOKUZAI_NAME, 0)) = "" Then
        xstrShokuzaiName = ""
    Else
        xstrShokuzaiName = cStr(apKensakuJyokenInfo.RecordTbl(P_CON_IDX_LEFT_S_KIGYO_SHOKUZAI_NAME, 0))
    End If
    apstrShokuzaiName = xstrShokuzaiName
    If cStr(apKensakuJyokenInfo.RecordTbl(P_CON_IDX_LEFT_S_KIKAKU_NAME, 0)) = "" Then
        xstrKikakuName = ""
    Else
        xstrKikakuName = "【" & cStr(apKensakuJyokenInfo.RecordTbl(P_CON_IDX_LEFT_S_KIKAKU_NAME, 0)) & "】"
    End If

    If apstrWkComType = CON_SIIRE Then
        '業者食材CD、業者食材名（仕入先ログオン時のみ）
        If cStr(apKensakuJyokenInfo.RecordTbl(P_CON_IDX_LEFT_S_GYOSHA_SHOKUZAI_CD, 0)) = "" Then
            xstrGyoshaShokuzaiCd = ""
        Else
            xstrGyoshaShokuzaiCd = "（" & cStr(apKensakuJyokenInfo.RecordTbl(P_CON_IDX_LEFT_S_GYOSHA_SHOKUZAI_CD, 0)) & "）"
        End If
        If cStr(apKensakuJyokenInfo.RecordTbl(P_CON_IDX_LEFT_S_GYOSHA_SHOKUZAI_NAME, 0)) = "" Then
            xstrGyoshaShokuzaiName = ""
        Else
            xstrGyoshaShokuzaiName = cStr(apKensakuJyokenInfo.RecordTbl(P_CON_IDX_LEFT_S_GYOSHA_SHOKUZAI_NAME, 0))
        End If
    End If

    '設定単位（食材ベースのみ）
    If (aplngSetteiTani(0) = P_CON_SETTEI_TANI_OFF And aplngSetteiTani(1) = P_CON_SETTEI_TANI_OFF) Then
        xstrSetteiTani = ""
    ElseIf (aplngSetteiTani(0) = P_CON_SETTEI_TANI_ON  And aplngSetteiTani(1) = P_CON_SETTEI_TANI_OFF) Then
        xstrSetteiTani = "業態単位"
    ElseIf (aplngSetteiTani(0) = P_CON_SETTEI_TANI_OFF And aplngSetteiTani(1) = P_CON_SETTEI_TANI_ON ) Then
        xstrSetteiTani = "店舗単位"
    ElseIf (aplngSetteiTani(0) = P_CON_SETTEI_TANI_ON  And aplngSetteiTani(1) = P_CON_SETTEI_TANI_ON ) Then
        xstrSetteiTani = "業態単位、店舗単位"
    End If
    
    %>
        <table style="width:500px">
    <%
    Select Case apstrWkComType
        Case CON_HONBU
            '本部
            %>
			<tr>
				<td style="width:60px">食材指定</td>
				<td>：</td>
				<td><% cwStr(xstrShokuzaiCd & xstrShokuzaiName & xstrKikakuName) %></td>
			</tr>
			<tr>
				<td>仕入先</td>
				<td>：</td>
				<td><% cwStr(xstrShiiresakiCd & xstrShiiresakiName) %></td>
			</tr>
			<tr>
				<td>設定単位</td>
				<td>：</td>
				<td><% cwStr(xstrSetteiTani) %></td>
			</tr>
            <%
        Case CON_SIIRE
            '仕入先
            %>
			<tr>
				<td style="width:60px">企業名</td>
				<td>：</td>
				<td><% cwStr(xstrKigyoCd & xstrKigyoName) %></td>
			</tr>
			<tr>
				<td>食材指定[企業]</td>
				<td>：</td>
				<td><% cwStr(xstrShokuzaiCd & xstrShokuzaiName) %></td>
			</tr>
            <tr>
				<td><span style="visibility:hidden;">食材指定</span>[仕入先]</td>
				<td>：</td>
				<td><% cwStr(xstrGyoshaShokuzaiCd & xstrGyoshaShokuzaiName & xstrKikakuName) %></td>
			</tr>
			<tr>
				<td>設定単位</td>
				<td>：</td>
				<td><% cwStr(xstrSetteiTani) %></td>
			</tr>
            <%
    End Select
    %>
	    </table>
    <%
End Sub
%>

<%
Sub asCreateHtmlKensakuJyokenLeft_Gyotai()
'************************************************************************
'*  関数名      : Sub asCreateHtmlKensakuJyokenLeft_Gyotai()
'*  機能概要    : 検索条件表示の左側作成（業態ベース検索時）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
    Dim xstrKigyoCd
    Dim xstrKigyoName
    Dim xstrGyotaiCd
    Dim xstrGyotaiName
    
    '企業CD、企業名
    If cLng(apKensakuJyokenInfo.RecordTbl(P_CON_IDX_LEFT_GT_KIGYO_CD, 0)) = 0 Then
        xstrKigyoCd = ""
    Else
        xstrKigyoCd = "（" & cStr(apKensakuJyokenInfo.RecordTbl(P_CON_IDX_LEFT_GT_KIGYO_CD, 0)) & "）"
    End If
    If cStr(apKensakuJyokenInfo.RecordTbl(P_CON_IDX_LEFT_GT_KIGYO_NAME, 0)) = "" Then
        xstrKigyoName = ""
    Else
        xstrKigyoName = cStr(apKensakuJyokenInfo.RecordTbl(P_CON_IDX_LEFT_GT_KIGYO_NAME, 0))
    End If

    '業態CD、業態名
    If cLng(apKensakuJyokenInfo.RecordTbl(P_CON_IDX_LEFT_GT_GYOTAI_CD, 0)) = 0 Then
        xstrGyotaiCd = ""
    Else
        xstrGyotaiCd = "（" & cStr(apKensakuJyokenInfo.RecordTbl(P_CON_IDX_LEFT_GT_GYOTAI_CD, 0)) & "）"
    End If
    If cStr(apKensakuJyokenInfo.RecordTbl(P_CON_IDX_LEFT_GT_GYOTAI_NAME, 0)) = "" Then
        xstrGyotaiName = ""
    Else
        xstrGyotaiName = cStr(apKensakuJyokenInfo.RecordTbl(P_CON_IDX_LEFT_GT_GYOTAI_NAME, 0))
    End If

    %>
        <table style="width:400px">
    <%
    Select Case True
        Case  apstrWkComType = CON_SIIRE
            '企業
            %>
			<tr>
				<td style="width:60px">企業名</td>
				<td>：</td>
				<td><% cwStr(xstrKigyoCd & xstrKigyoName) %></td>
			</tr>
            <%
    End Select

    %>
	        <tr>
		        <td style="width:60px">業態名</td>
		        <td>：</td>
		        <td><% cwStr(xstrGyotaiCd & xstrGyotaiName) %></td>
	        </tr>
	    </table>
    <%
End Sub
%>

<%
Sub asCreateHtmlKensakuJyokenLeft_Tenpo()
'************************************************************************
'*  関数名      : Sub asCreateHtmlKensakuJyokenLeft_Tenpo()
'*  機能概要    : 検索条件表示の左側作成（店舗ベース検索時）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
    Dim xstrKigyoCd
    Dim xstrKigyoName
    Dim xstrGyotaiCd
    Dim xstrGyotaiName
    Dim xstrTenpoCd
    Dim xstrTenpoName
    
    '企業CD、企業名
    If cLng(apKensakuJyokenInfo.RecordTbl(P_CON_IDX_LEFT_GT_KIGYO_CD, 0)) = 0 Then
        xstrKigyoCd = ""
    Else
        xstrKigyoCd = "（" & cStr(apKensakuJyokenInfo.RecordTbl(P_CON_IDX_LEFT_GT_KIGYO_CD, 0)) & "）"
    End If
    If cStr(apKensakuJyokenInfo.RecordTbl(P_CON_IDX_LEFT_GT_KIGYO_NAME, 0)) = "" Then
        xstrKigyoName = ""
    Else
        xstrKigyoName = cStr(apKensakuJyokenInfo.RecordTbl(P_CON_IDX_LEFT_GT_KIGYO_NAME, 0))
    End If

    '業態CD、業態名
    If cLng(apKensakuJyokenInfo.RecordTbl(P_CON_IDX_LEFT_GT_GYOTAI_CD, 0)) = 0 Then
        xstrGyotaiCd = ""
    Else
        xstrGyotaiCd = "（" & cStr(apKensakuJyokenInfo.RecordTbl(P_CON_IDX_LEFT_GT_GYOTAI_CD, 0)) & "）"
    End If
    If cStr(apKensakuJyokenInfo.RecordTbl(P_CON_IDX_LEFT_GT_GYOTAI_NAME, 0)) = "" Then
        xstrGyotaiName = ""
    Else
        xstrGyotaiName = cStr(apKensakuJyokenInfo.RecordTbl(P_CON_IDX_LEFT_GT_GYOTAI_NAME, 0))
    End If

    '店舗CD、店舗名
    If cLng(apKensakuJyokenInfo.RecordTbl(P_CON_IDX_LEFT_GT_TENPO_CD, 0)) = 0 Then
        xstrTenpoCd = ""
    Else
        xstrTenpoCd = "（" & cStr(apKensakuJyokenInfo.RecordTbl(P_CON_IDX_LEFT_GT_TENPO_CD, 0)) & "）"
    End If
    If cStr(apKensakuJyokenInfo.RecordTbl(P_CON_IDX_LEFT_GT_TENPO_NAME, 0)) = "" Then
        xstrTenpoName = ""
    Else
        xstrTenpoName = cStr(apKensakuJyokenInfo.RecordTbl(P_CON_IDX_LEFT_GT_TENPO_NAME, 0))
    End If

    %>
        <table style="width:600px">
    <%
    Select Case True
        Case  apstrWkComType = CON_SIIRE
            '企業
            %>
			<tr>
				<td style="width:60px">企業名</td>
				<td>：</td>
				<td><% cwStr(xstrKigyoCd & xstrKigyoName) %></td>
			</tr>
            <%
    End Select
    %>
	        <tr>
		        <td>店舗名</td>
		        <td>：</td>
		        <td><% cwStr(xstrTenpoCd & xstrTenpoName) %> &nbsp;&nbsp;（業態名： <% cwStr(xstrGyotaiCd & xstrGyotaiName) %> ）</td>
	        </tr>
	    </table>
    <%
End Sub
%>

<%
Sub asCreateHtmlKensakuJyokenRight()
'************************************************************************
'*  関数名      : Sub asCreateHtmlKensakuJyokenRight()
'*  機能概要    : 検索条件表示の右側作成（日付入力部分）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
%>
	<table style="width:250px">
	<tr>
		<td>終了日設定の日付</td>
	</tr>
	<tr>
		<td>
			<select id="dateMeisaiDate_Y" aspitdate="true">
				<% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateKijunDate), NULL) %>
			</select>年
			<select id="dateMeisaiDate_M" aspitdate="true">
				<% Call csMakeNumberList(1, 12, 2, cfMonth(apdateKijunDate), NULL) %>
			</select>月
			<select id="dateMeisaiDate_D" aspitdate="true">
				<% Call csMakeNumberList(1, 31, 2, cfDay(apdateKijunDate), NULL) %>
			</select>日
			<span id="dateMeisaiDate_W">　</span>
			<img name="imgMeisaiDate_Calender" id="imgMeisaiDate_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />                    
		</td>
	</tr>
	</table>
<%
End Sub
%>


<%
Sub asCreateHtml_MeisaiSearch_TableHeader_Shokuzai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader_Shokuzai()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する（企業食材ベース）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************

    Select Case True
    Case aplngSetteiTani(0) = P_CON_SETTEI_TANI_ON  And aplngSetteiTani(1) = P_CON_SETTEI_TANI_ON
        Call asCreateHtml_MeisaiSearch_TableHeader_Shokuzai_TenpoGyotai()
    Case aplngSetteiTani(0) = P_CON_SETTEI_TANI_ON  And aplngSetteiTani(1) = P_CON_SETTEI_TANI_OFF
        Call asCreateHtml_MeisaiSearch_TableHeader_Shokuzai_GyotaiOnly()
    Case aplngSetteiTani(0) = P_CON_SETTEI_TANI_OFF And aplngSetteiTani(1) = P_CON_SETTEI_TANI_ON
        Call asCreateHtml_MeisaiSearch_TableHeader_Shokuzai_TenpoOnly()
    End Select
End Sub

Sub asCreateHtml_MeisaiSearch_TableHeader_Shokuzai_TenpoGyotai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader_Shokuzai_TenpoGyotai()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する（食材ベース、店舗＋業態）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'*              : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
    Dim xlngColspanSize
    If apstrWkComType = CON_HONBU And apblnEnabledZaiko Then
        xlngColspanSize = 5
    ElseIf apstrWkComType = CON_SIIRE Then
        xlngColspanSize = 4
    Else
        xlngColspanSize = 3
    End If
%>
    <tr>
        <% If aplngGyotaiNoUseOnOff = P_CON_GYOTAI_NOUSE_ON Then %>
	    <td class="cell_center" rowspan="2" style="width:15px" nowrap></td>
        <% End If %>
	    <td class="cell_header2 cell_center" rowspan="2" style="width:60px" nowrap>店舗コード</td>
	    <td class="cell_header2 cell_center" rowspan="2" style="width:150px" nowrap>店舗名</td>
	    <td class="cell_header2 cell_center" rowspan="2" style="width:170px" nowrap>
            <table style="width:100%">
		    <tr>
			    <td class="cell_center" style="height:28px" nowrap>
                    <span style="color:white">
					    使用選択設定
                    </span>
			    </td>
		    </tr>
            <%
            If apstrWkComType = CON_HONBU Or aplngSiyoShokuzaiKubunValue_Shiiresaki = P_CON_SIYO_SHOKUZAI_KUBUN_SIIRE_ON Then
                Call asCreateHtml_HeaderButton_UseOnOff(True)
            End If
            %>
		    </table>
	    </td>
        <td class="cell_header2 cell_center" colspan="<% cwStr(xlngColspanSize) %>" nowrap>取扱終了日設定（実績があるものはこちらで設定します）</td>
	<% If apstrWkComType = CON_HONBU Then %>
        <td class="cell_header2 cell_center" rowspan="2" style="width:170px" nowrap>仕入先</td>
    <% End If %>
    </tr>
    <tr>
        <% If apblnEnabledZaiko Then %>
	    <td class="cell_header2 cell_header_color_child cell_center cell_nopadding" style="width:200px" nowrap>
		    <table style="width:100%">
		    <tr>
			    <td class="cell_center" nowrap>
                    <span style="color:white">
					    発注仕入・在庫棚卸 両設定
                    </span>
			    </td>
		    </tr>
            <%
            Call asCreateHtml_HeaderButton_BothEndDate()
            %>
		    </table>
	    </td>
        <% End If %>

	    <td class="cell_header2 cell_header_color_child cell_center cell_nopadding" style="width:200px" nowrap>
		    <table style="width:100%">
		    <tr>
			    <td class="cell_center" nowrap>
				    <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TMFK00_EndDate_Hacchu_Shiire')" style="color:white">
					    発注・仕入
				    </span>
			    </td>
		    </tr>
            <%
            Call asCreateHtml_HeaderButton_HacchuEndDate()
            %>
		    </table>
	    </td>

		<% If apblnEnabledZaiko Then %>
	    <td class="cell_header2 cell_header_color_child cell_center cell_nopadding" style="width:200px" nowrap>
		    <table style="width:100%">
		    <tr>
			    <td class="cell_center" nowrap>
				    <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TMFK00_EndDate_Zaiko_Tanaoroshi')" style="color:white">
					    在庫・棚卸
				    </span>
			    </td>
		    </tr>
            <%
            Call asCreateHtml_HeaderButton_ZaikoEndDate()
            %>
		    </table>
	    </td>
        <% End If %>
        <% If apstrWkComType = CON_SIIRE Then %>
        <td class="cell_header2 cell_header_color_child cell_center cell_nopadding" style="width:150px" nowrap>
		    <table style="width:100%">
		    <tr>
			    <td class="cell_center" nowrap>
				    <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TMFK00_EndDate_Shokuzai')" style="color:white">
					    食材の取扱終了日
				    </span>
			    </td>
		    </tr>
		    </table>
	    </td>
        <% End If %>
	    <td class="cell_header2 cell_header_color_child cell_center cell_nopadding" style="width:150px" nowrap>
		    <table style="width:100%">
		    <tr>
			    <td class="cell_center" nowrap>
				    <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TMFK00_EndDate_Shokuzai')" style="color:white">
					    <% cwStr(cfIIf(apstrWkComType = CON_HONBU, "食材の取扱終了日", "食材の取扱終了日（未承認）")) %>
				    </span>
			    </td>
		    </tr>
            <%
            If apblnDisplayShokuzaiEndDateSetting Then
                Call asCreateHtml_HeaderButton_ShokuzaiEndDate()
            End If
            %>
		    </table>
	    </td>
		<% If apstrWkComType = CON_HONBU Then %>
	    <td class="cell_header2 cell_header_color_child cell_center cell_nopadding" style="width:150px" nowrap>
		    <table style="width:100%">
		    <tr>
			    <td class="cell_center" nowrap>
				    <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TMFK00_EndDate_Shiiresaki_Deal')" style="color:white">
					    仕入先との取引終了日
				    </span>
			    </td>
		    </tr>
		    </table>
	    </td>
        <% End If %>
		<% If apstrWkComType = CON_SIIRE Then %>
	    <td class="cell_header2 cell_header_color_child cell_center cell_nopadding" style="width:150px" nowrap>
		    <table style="width:100%">
		    <tr>
			    <td class="cell_center" nowrap>
				    <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TMFK00_EndDate_Shiiresaki_Deal')" style="color:white">
					    店舗との取引終了日
				    </span>
			    </td>
		    </tr>
		    </table>
	    </td>
        <% End If %>

    </tr>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_TableHeader_Shokuzai_TenpoOnly()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader_Shokuzai_TenpoOnly()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する（食材ベース、店舗のみ）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'*              : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
    Dim xlngColspanSize
    Dim xlngColspanSize_UseSelect
    Dim xlngRowspanSize_UseSelect
    Dim xstrEndTitle

    xlngColspanSize = 7
    If apstrWkComType = CON_HONBU Then
        xstrEndTitle    = "仕入先との取引終了日"
    Else
        xstrEndTitle    = "店舗との取引終了日"
    End If

    '発注日（業態）の表示有無
    If aplngGyotaiEndSiyoKubunValue = P_CON_GYOTAIBASE_SEARCH_CANNOT_USE Then
        xlngColspanSize = xlngColspanSize - 1
    End If

    '発注日（店舗）は必須表示

    '在庫日（業態）の表示有無
    If aplngGyotaiEndSiyoKubunValue = P_CON_GYOTAIBASE_SEARCH_CANNOT_USE Or _
       Not(apblnEnabledZaiko) Or _
       apstrWkComType = CON_SIIRE Then
        xlngColspanSize = xlngColspanSize - 1
    End If

    '在庫日（店舗）の表示有無
    If Not(apblnEnabledZaiko) Or _
       apstrWkComType = CON_SIIRE Then
        xlngColspanSize = xlngColspanSize - 2   '両設定も不要になるのでマイナス２
    End If

    If aplngSiyoShokuzaiKubunValue = P_CON_SIYO_SHOKUZAI_KUBUN_HYBRID Then
        xlngColspanSize_UseSelect = 2
        xlngRowspanSize_UseSelect = 1
    Else
        xlngColspanSize_UseSelect = 1
        xlngRowspanSize_UseSelect = 2
    End If

%>
    <tr>
	    <td class="cell_header2 cell_center" rowspan="2" style="width:60px" nowrap>店舗コード</td>
	    <td class="cell_header2 cell_center" rowspan="2" style="width:150px" nowrap>店舗名</td>
	    <td class="cell_header2 cell_center" colspan="<% cwStr(xlngColspanSize_UseSelect) %>" rowspan="<% cwStr(xlngRowspanSize_UseSelect) %>" style="width:170px" nowrap>
            <table style="width:100%">
		    <tr>
			    <td class="cell_center" style="height:28px;" nowrap>
                    <span style="color:white;">
					    使用選択設定
                    </span>
			    </td>
		    </tr>
            <%
            If aplngSiyoShokuzaiKubunValue = P_CON_SIYO_SHOKUZAI_KUBUN_TENPO And (apstrWkComType = CON_HONBU Or aplngSiyoShokuzaiKubunValue_Shiiresaki = P_CON_SIYO_SHOKUZAI_KUBUN_SIIRE_ON) Then
                Call asCreateHtml_HeaderButton_UseOnOff(True)
            End If
            %>
		    </table>
	    </td>
        <td class="cell_header2 cell_center" colspan="<% cwStr(xlngColspanSize) %>" nowrap>取扱終了日設定（実績があるものはこちらで設定します）</td>

    <% If apstrWkComType = CON_HONBU Then %>
        <td class="cell_header2 cell_center" rowspan="2" style="width:200px" nowrap>仕入先</td>
    <% End If %>
    </tr>

    <tr>
        <% If aplngSiyoShokuzaiKubunValue = P_CON_SIYO_SHOKUZAI_KUBUN_HYBRID Then %>
	    <td class="cell_header2 cell_center cell_header_color_child" nowrap>業態使用可否情報</td>
	    <td class="cell_header2 cell_center cell_header_color_child" style="width:150px" nowrap>
            <table style="width:100%">
		    <tr>
			    <td class="cell_center" nowrap>
                    <span style="color:white">
					    使用選択設定
                    </span>
			    </td>
		    </tr>
            <%
            If aplngSiyoShokuzaiKubunValue <> P_CON_SIYO_SHOKUZAI_KUBUN_GYOTAI And (apstrWkComType = CON_HONBU Or aplngSiyoShokuzaiKubunValue_Shiiresaki = P_CON_SIYO_SHOKUZAI_KUBUN_SIIRE_ON) Then
                Call asCreateHtml_HeaderButton_UseOnOff(False)
            End If
            %>
		    </table>
	    </td>
        <% End If %>

        <% If apblnEnabledZaiko And apstrWkComType = CON_HONBU Then %>
	    <td class="cell_header2 cell_header_color_child cell_center cell_nopadding" style="width:200px" nowrap>
		    <table style="width:100%">
		    <tr>
			    <td class="cell_center" nowrap>
                    <span style="color:white">
					    発注仕入・在庫棚卸 両設定
                    </span>
			    </td>
		    </tr>
            <%
            Call asCreateHtml_HeaderButton_BothEndDate()
            %>
		    </table>
	    </td>
        <% End If %>

        <% If aplngGyotaiEndSiyoKubunValue = P_CON_GYOTAIBASE_SEARCH_CAN_USE Then %>
        <td class="cell_header2 cell_header_color_child cell_center cell_nopadding" nowrap>
			<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TMFK00_EndDate_Zaiko_Tanaoroshi')" style="color:white">
				発注・仕入（業態）
			</span>
        </td>
        <% End If %>
	    <td class="cell_header2 cell_header_color_child cell_center cell_nopadding" style="width:200px" nowrap>
		    <table style="width:100%">
		    <tr>
			    <td class="cell_center" nowrap>
				    <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TMFK00_EndDate_Hacchu_Shiire')" style="color:white">
					    発注・仕入（店舗）
				    </span>
			    </td>
		    </tr>
            <tr>
                <td class="cell_center" nowrap>
				    <img src="<% cwStr(P_CON_IMG_BUTTON_FINISH_FOR_ALL) %>" id="imgAllSetting_Hacchu" name="imgAllSetting_Hacchu" class="img_button" alt="全終了" title="全終了" style="margin:1px"
				        onclick="asSetEndDate(this);"/>
				    <img src="<% cwStr(P_CON_IMG_BUTTON_CLEAR_FOR_ALL) %>" id="imgAllClear_Hacchu" name="imgAllClear_Hacchu" class="img_button" alt="全クリア" title="全クリア" style="margin:1px"
				        onclick="asClearEndDate(this);"/>
                    <br />
                    <img src="<% cwStr(P_CON_IMG_BUTTON_FINISH_FOR_PAGE) %>" id="imgPageSetting_Hacchu" name="imgPageSetting_Hacchu" class="img_button" alt="ページ内終了" title="ページ内終了" style="margin:1px"
				        onclick="asSetEndDate(this);"/>
				    <img src="<% cwStr(P_CON_IMG_BUTTON_CLEAR_FOR_PAGE) %>" id="imgPageClear_Hacchu" name="imgPageClear_Hacchu" class="img_button" alt="ページ内クリア" title="ページ内クリア" style="margin:1px"
				        onclick="asClearEndDate(this);"/>
			    </td>
            </tr>
		    </table>
	    </td>
        <% If apblnEnabledZaiko And apstrWkComType = CON_HONBU Then %>
        <% If aplngGyotaiEndSiyoKubunValue = P_CON_GYOTAIBASE_SEARCH_CAN_USE Then %>
        <td class="cell_header2 cell_header_color_child cell_center cell_nopadding" nowrap>
			<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TMFK00_EndDate_Zaiko_Tanaoroshi')" style="color:white">
				在庫・棚卸（業態）
			</span>
        </td>
        <% End If %>
	    <td class="cell_header2 cell_header_color_child cell_center cell_nopadding" style="width:200px" nowrap>
		    <table style="width:100%">
		    <tr>
			    <td class="cell_center" nowrap>
				    <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TMFK00_EndDate_Zaiko_Tanaoroshi')" style="color:white">
					    在庫・棚卸（店舗）
				    </span>
			    </td>
		    </tr>
            <%
            Call asCreateHtml_HeaderButton_ZaikoEndDate()
            %>
		    </table>
	    </td>
        <% End If %>
        <% If apstrWkComType = CON_SIIRE Then %>
        <td class="cell_header2 cell_header_color_child cell_center cell_nopadding" style="width:150px" nowrap>
		    <table style="width:100%">
		    <tr>
			    <td class="cell_center" nowrap>
				    <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TMFK00_EndDate_Shokuzai')" style="color:white">
					    食材の取扱終了日
				    </span>
			    </td>
		    </tr>
		    </table>
	    </td>
        <% End If %>
	    <td class="cell_header2 cell_header_color_child cell_center cell_nopadding" style="width:150px" nowrap>
		    <table style="width:100%">
		    <tr>
			    <td class="cell_center" nowrap>
				    <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TMFK00_EndDate_Shokuzai')" style="color:white">
					    <% cwStr(cfIIf(apstrWkComType = CON_HONBU, "食材の取扱終了日", "食材の取扱終了日（未承認）")) %>
				    </span>
			    </td>
		    </tr>
            <%
            If apblnDisplayShokuzaiEndDateSetting Then
                Call asCreateHtml_HeaderButton_ShokuzaiEndDate()
            End If
            %>
		    </table>
	    </td>
	    <td class="cell_header2 cell_header_color_child cell_center cell_nopadding" style="width:150px" nowrap>
		    <table style="width:100%">
		    <tr>
			    <td class="cell_center" nowrap>
				    <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TMFK00_EndDate_Shiiresaki_Deal')" style="color:white">
					    <% cwStr(xstrEndTitle) %>
				    </span>
			    </td>
		    </tr>
		    </table>
	    </td>

    </tr>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_TableHeader_Shokuzai_GyotaiOnly()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader_Shokuzai_GyotaiOnly()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する（食材ベース、業態のみ）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'*              : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
    Dim xlngColspanSize

    xlngColspanSize = 5
    '発注日（業態）の表示非表示
    If aplngGyotaiEndSiyoKubunValue = P_CON_GYOTAIBASE_SEARCH_CANNOT_USE Then
        xlngColspanSize = xlngColspanSize - 1
    End If

    '在庫日（業態）の表示非表示
    If aplngGyotaiEndSiyoKubunValue = P_CON_GYOTAIBASE_SEARCH_CANNOT_USE Or _
       Not(apblnEnabledZaiko) Or _
       apstrWkComType = CON_SIIRE Then
        xlngColspanSize = xlngColspanSize - 2   '両設定も不要になるのでマイナス２
    End If

%>
    <tr>
        <% If aplngGyotaiNoUseOnOff = P_CON_GYOTAI_NOUSE_ON Then %>
	    <td class="cell_center" rowspan="2" style="width:15px" nowrap></td>
        <% End If %>
	    <td class="cell_header2 cell_center" rowspan="2" style="width:60px" nowrap>業態コード</td>
	    <td class="cell_header2 cell_center" rowspan="2" style="width:150px" nowrap>業態名</td>
        <% If aplngSiyoShokuzaiKubunValue <> P_CON_SIYO_SHOKUZAI_KUBUN_TENPO Then %>
	    <td class="cell_header2 cell_center" rowspan="2" style="width:170px" nowrap>
            <table style="width:100%">
		    <tr>
			    <td class="cell_center" style="height:28px" nowrap>
                    <span style="color:white">
					    使用選択設定
                    </span>
			    </td>
		    </tr>
            <%
            If aplngSiyoShokuzaiKubunValue <> P_CON_SIYO_SHOKUZAI_KUBUN_TENPO And (apstrWkComType = CON_HONBU Or aplngSiyoShokuzaiKubunValue_Shiiresaki = P_CON_SIYO_SHOKUZAI_KUBUN_SIIRE_ON) Then
                Call asCreateHtml_HeaderButton_UseOnOff(True)
            End If
            %>
		    </table>
	    </td>
        <% End If %>
        
        <td class="cell_header2 cell_center" colspan="<% cwStr(xlngColspanSize) %>" nowrap>取扱終了日設定（実績があるものはこちらで設定します）</td>
    </tr>
    <tr>
        <% If aplngGyotaiEndSiyoKubunValue = P_CON_GYOTAIBASE_SEARCH_CAN_USE And _
              apblnEnabledZaiko And _
              apstrWkComType = CON_HONBU Then %>
	    <td class="cell_header2 cell_header_color_child cell_center cell_nopadding" style="width:200px" nowrap>
		    <table style="width:100%">
		    <tr>
			    <td class="cell_center" nowrap>
				    <span style="color:white">
					    発注仕入・在庫棚卸 両設定
				    </span>
			    </td>
		    </tr>
            <%
            Call asCreateHtml_HeaderButton_BothEndDate()
            %>
		    </table>
	    </td>
        <% End If %>
        <% If aplngGyotaiEndSiyoKubunValue = P_CON_GYOTAIBASE_SEARCH_CAN_USE Then %>
	    <td class="cell_header2 cell_header_color_child cell_center cell_nopadding" style="width:200px" nowrap>
		    <table style="width:100%">
		    <tr>
			    <td class="cell_center" nowrap>
				    <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TMFK00_EndDate_Hacchu_Shiire')" style="color:white">
					    発注・仕入
				    </span>
			    </td>
		    </tr>
            <%
            Call asCreateHtml_HeaderButton_HacchuEndDate()
            %>
		    </table>
	    </td>
        <% End If %>
		<% If aplngGyotaiEndSiyoKubunValue = P_CON_GYOTAIBASE_SEARCH_CAN_USE And _
              apblnEnabledZaiko And _
              apstrWkComType = CON_HONBU Then %>
	    <td class="cell_header2 cell_header_color_child cell_center cell_nopadding" style="width:200px" nowrap>
		    <table style="width:100%">
		    <tr>
			    <td class="cell_center" nowrap>
				    <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TMFK00_EndDate_Zaiko_Tanaoroshi')" style="color:white">
					    在庫・棚卸
				    </span>
			    </td>
		    </tr>
            <%
            Call asCreateHtml_HeaderButton_ZaikoEndDate()
            %>
		    </table>
	    </td>
		<% End If %>
        <td class="cell_header2 cell_header_color_child cell_center cell_nopadding" style="width:85px" nowrap>
			<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TMFK00_EndDate_Zaiko_Tanaoroshi')" style="color:white">
				店舗別詳細
			</span>
        </td>
	    <% If apstrWkComType = CON_SIIRE Then %>
        <td class="cell_header2 cell_header_color_child cell_center cell_nopadding" style="width:150px" nowrap>
		    <table style="width:100%">
		    <tr>
			    <td class="cell_center" nowrap>
				    <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TMFK00_EndDate_Shokuzai')" style="color:white">
					    食材の取扱終了日
				    </span>
			    </td>
		    </tr>
		    </table>
	    </td>
        <% End If %>
	    <td class="cell_header2 cell_header_color_child cell_center cell_nopadding" style="width:150px" nowrap>
		    <table style="width:100%">
		    <tr>
			    <td class="cell_center" nowrap>
				    <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TMFK00_EndDate_Shokuzai')" style="color:white">
					    <% cwStr(cfIIf(apstrWkComType = CON_HONBU, "食材の取扱終了日", "食材の取扱終了日（未承認）")) %>
				    </span>
			    </td>
		    </tr>
            <%
            If apblnDisplayShokuzaiEndDateSetting Then
                Call asCreateHtml_HeaderButton_ShokuzaiEndDate()
            End If
            %>
		    </table>
	    </td>
    </tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableField_Shokuzai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField_Shokuzai()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する(食材ベース)
'*  引数        : なし
'*  備考        : TMF430よりロジック流用
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
    Dim xIdx
    Dim xlngGyotaiCdPre
    Dim xlngGyotaiCdNow

    If apMeisaiDBResult.RecordCnt > 0 Then
    xlngGyotaiCdPre = 0
    xlngGyotaiCdNow = 0
	For xIdx = 0 To apMeisaiDBResult.RecordCnt - 1
        xlngGyotaiCdNow = cLng(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_CD, xIdx))
        If aplngSetteiTani(0) = P_CON_SETTEI_TANI_ON And aplngSetteiTani(1) = P_CON_SETTEI_TANI_ON Then
            '「食材基準」の「業態、店舗双方出力」
            '「業態」のレコードか、「店舗」のレコードか判断して出力」
            If  cLng(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_CD, xIdx)) = 0 Then
                '業態（店舗CD=0）の場合は業態項目参照の表示処理
				Call asCreateHtml_MeisaiSearch_TableFieldGyotaiWithTenpo(xIdx)
            Else
                '店舗（店舗CD<>0）の場合
                If xIdx = 0 Or xlngGyotaiCdPre <> xlngGyotaiCdNow Then
                    'ページ単位の表示１行目が「店舗」の場合または、前のレコードと違う業態の場合、業態のレコード（業態名のみ）を補完出力
    				Call asCreateHtml_MeisaiSearch_TableFieldGyotaiLabelWithTenpo(xIdx)
                End If
    			Call asCreateHtml_MeisaiSearch_TableFieldTenpoWithGyotai(xIdx)
            End If
            '出力し終わったところで、前レコードの業態CDとして保持
            xlngGyotaiCdPre = xlngGyotaiCdNow
                            
        ElseIf aplngSetteiTani(0) = P_CON_SETTEI_TANI_ON  And aplngSetteiTani(1) = P_CON_SETTEI_TANI_OFF Then
			Call asCreateHtml_MeisaiSearch_TableFieldGyotaiOnly(xIdx)
        ElseIf aplngSetteiTani(0) = P_CON_SETTEI_TANI_OFF And aplngSetteiTani(1) = P_CON_SETTEI_TANI_ON  Then
			Call asCreateHtml_MeisaiSearch_TableFieldTenpoOnly(xIdx)
        End If

	Next
End If
End Sub

Sub asCreateHtml_MeisaiSearch_TableFieldEigyosho(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableFieldEigyosho()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する(表示順が営業所CDでのキーブレーク時)
'*  引数        : ByVal vIdx : インデックス
'*  備考        : TMF430よりロジック流用
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
	Const IDX_EIGYOSHO_CODE					= 12
	Const IDX_EIGYOSHO_NAME					= 13
	Dim xColSpan
	Dim xText
	xText = apMeisaiDBResult.RecordTbl(IDX_EIGYOSHO_CODE, vIdx) & "：" & apMeisaiDBResult.RecordTbl(IDX_EIGYOSHO_NAME, vIdx)
	xColSpan = 7
	If apblnEnabledZaiko Then
		xColSpan = xColSpan + 1
	End If
	If apblnRequireShiiresaki Then
		xColSpan = xColSpan + 1
	End If
%>
<tr>
	<td class="cell_break_level1 cell_left" colspan="<% cwStr(xColSpan) %>" nowrap><% cwStr(xText) %></td>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableFieldGyotaiWithTenpo(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableFieldGyotaiWithTenpo()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する(業態、店舗出力時の業態部)
'*  引数        : ByVal vIdx : インデックス
'*  備考        : TMF430より流用
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'*              : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************

	Dim xdateEndDate_Hacchu
	Dim xdateEndDate_Hacchu_Edit
	Dim xdateEndDate_Zaiko
	Dim xdateEndDate_Zaiko_Edit
	Dim xblnModified_Hacchu
	Dim xblnModified_Zaiko
	Dim xFieldClass
    Dim xblnUseOnOffFlag
    Dim xblnUseOnOffFlag_Edit
    Dim xstrCheckCanUse
    Dim xstrCheckCanNotUse
    Dim xstrCellGray
    Dim xblnGyotaiNoEdit
    Dim xintDisplayHacchu   '取扱終了日（発注・仕入）  0:非表示  1:終了  2:クリア
    Dim xintDisplayZaiko    '取扱終了日（在庫・棚卸）  0:非表示  1:終了  2:クリア
    Dim xblnCanUseFlag_DateCheck    '日付チェックによる使用可否フラグ
    Dim xstrRadioEnableOrDisable    '使用可否選択の有効/無効

    xblnUseOnOffFlag       = apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_NO_USE_FLAG      , vIdx)
    xblnUseOnOffFlag_Edit  = apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_NO_USE_FLAG_EDIT , vIdx)

    '実績あり かつ 使用可 が選択されているラジオボタンは非活性とする
    If apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_USE_DATA_EXISTS_FLAG, vIdx) And Not xblnUseOnOffFlag_Edit Then
        xstrRadioEnableOrDisable = "disabled "
    Else
        xstrRadioEnableOrDisable = ""
    End If

    '「NOUSE」がTRUE（使用不可フラグがON）なので、使用不可にチェック
    If xblnUseOnOffFlag_Edit Then
        xstrCheckCanUse    = ""
        xstrCheckCanNotUse = "checked"
        xstrCellGray       = "cell_field_gray"
    Else
        xstrCheckCanUse    = "checked"
        xstrCheckCanNotUse = ""
        xstrCellGray       = ""
    End If

	xdateEndDate_Hacchu		 = afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_END_DATE_HACCHU, vIdx))
	xdateEndDate_Hacchu_Edit = afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_END_DATE_HACCHU_EDIT, vIdx))
	xdateEndDate_Zaiko		 = afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_END_DATE_ZAIKO, vIdx))
	xdateEndDate_Zaiko_Edit	 = afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_END_DATE_ZAIKO_EDIT, vIdx))
	xblnModified_Hacchu		 = (xdateEndDate_Hacchu <> xdateEndDate_Hacchu_Edit)
	xblnModified_Zaiko		 = (xdateEndDate_Zaiko <> xdateEndDate_Zaiko_Edit)

    '取扱終了日（発注・仕入）、取扱終了日（在庫・棚卸）が両方設定されている かつ ともに昨日以前の日付の場合、使用不可
    If (xdateEndDate_Hacchu_Edit <> "" And xdateEndDate_Zaiko_Edit <> "" _
       And xdateEndDate_Hacchu_Edit < apdateSystemDate And xdateEndDate_Zaiko_Edit < apdateSystemDate) Then
        xstrCellGray             = "cell_field_gray"
        xblnCanUseFlag_DateCheck = "false"
    Else
        xblnCanUseFlag_DateCheck = "true"
    End If

	xFieldClass = "cell_break_level1 " & xstrCellGray & " cell_left" 

    xblnGyotaiNoEdit = cBool(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_NOEDIT, vIdx))

    '取扱終了日設定ボタンの表示区分
    If xblnUseOnOffFlag_Edit = True Then
        xintDisplayHacchu = 0
        xintDisplayZaiko  = 0
    Else
        xintDisplayHacchu = cfIIf(xdateEndDate_Hacchu_Edit = "", 1, 2)
        xintDisplayZaiko  = cfIIf(xdateEndDate_Zaiko_Edit  = "", 1, 2)
    End If
%>
<tr style="height:26px">
    <% If aplngGyotaiNoUseOnOff = P_CON_GYOTAI_NOUSE_ON Then %>
    <td><label class="lbl_highlight_red"><% cwStr(cfIIf(xblnGyotaiNoEdit, "※", "")) %></label></td>
    <% End If %>
	<td class="<% cwStr(xFieldClass) %> cell_left" nowrap colspan="2" id="tdGyotaiCdName_<% cwStr(vIdx) %>">
		<% cwStr(cfHtmlEncode(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_CD, vIdx)) & "：" & cfHtmlEncode(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_NAME, vIdx))) %>
		<input type="hidden" id="lngKigyoCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_KIGYO_CD, vIdx)) %>" />
		<input type="hidden" id="lngGyotaiCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_CD, vIdx)) %>" />
		<input type="hidden" id="lngTenpoCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_CD, vIdx)) %>" />
		<input type="hidden" id="strKigyoShokuzaiCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_KIGYO_SHOKUZAI_CD, vIdx)) %>" />
		<input type="hidden" id="strGyoshaShokuzaiCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOSHA_SHOKUZAI_CD, vIdx)) %>" />
		<input type="hidden" id="dateEndDate_Shokuzai_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TREAT_END_DATE_SHOKUZAI, vIdx)) %>" />
		<input type="hidden" id="dateEndDate_TenpoShiire_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TREAT_END_DATE_SHIIRE, vIdx)) %>" />
		<input type="hidden" id="lngShokuzaiID_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_SYOKUZAI_ID, vIdx)) %>" />
		<input type="hidden" id="lngShiiresakiCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_SHIIRESAKI_CD, vIdx)) %>" />

		<input type="hidden" id="dateEndDate_Hacchu_<% cwStr(vIdx) %>" value="<% cwStr(xdateEndDate_Hacchu) %>" />
		<input type="hidden" id="dateEndDate_Hacchu_JustBefore_<% cwStr(vIdx) %>" class="dateEndDate_Hacchu" value="<% cwStr(xdateEndDate_Hacchu_Edit) %>" />
		<input type="hidden" id="dateEndDate_Hacchu_Edit_<% cwStr(vIdx) %>" class="dateEndDate_Hacchu" value="<% cwStr(xdateEndDate_Hacchu_Edit) %>" />
		<input type="hidden" id="dateEndDate_Zaiko_<% cwStr(vIdx) %>" value="<% cwStr(xdateEndDate_Zaiko) %>" />
		<input type="hidden" id="dateEndDate_Zaiko_JustBefore_<% cwStr(vIdx) %>" class="dateEndDate_Zaiko" value="<% cwStr(xdateEndDate_Zaiko_Edit) %>" />
		<input type="hidden" id="dateEndDate_Zaiko_Edit_<% cwStr(vIdx) %>" class="dateEndDate_Zaiko" value="<% cwStr(xdateEndDate_Zaiko_Edit) %>" />
        <input type="hidden" id="blnCanUseFlag_DateCheck_<% cwStr(vIdx) %>" value="<% cwStr(xblnCanUseFlag_DateCheck) %>">
	</td>
	<td class="<% cwStr(xFieldClass) %> cell_center cell_nopadding use_on_off_cell" nowrap id="tdUseOnOff_<% cwStr(vIdx) %>">
        <% If aplngSiyoShokuzaiKubunValue <> P_CON_SIYO_SHOKUZAI_KUBUN_TENPO And _
              (apstrWkComType = CON_HONBU Or aplngSiyoShokuzaiKubunValue_Shiiresaki = P_CON_SIYO_SHOKUZAI_KUBUN_SIIRE_ON) Then %>
		<label for="rdoUseOnOff_<% cwStr(vIdx) %>_On">
			<input type="radio" name="rdoUseOnOff_<% cwStr(vIdx) %>"
				id="rdoUseOnOff_<% cwStr(vIdx) %>_On" class="rdoUseOnOff_On"
				value="1"
                <% cwStr(xstrRadioEnableOrDisable) %>
				<% cwStr(xstrCheckCanUse) %>
                onchange="asChangeNoUseOrUse_Gyotai(this, <% cwStr(vIdx) %>, false);"
				/>使用可
		</label>
		<label for="rdoUseOnOff_<% cwStr(vIdx) %>_Off">
			<input type="radio" name="rdoUseOnOff_<% cwStr(vIdx) %>"
				id="rdoUseOnOff_<% cwStr(vIdx) %>_Off" class="rdoUseOnOff_Off"
				value="0"
                <% cwStr(xstrRadioEnableOrDisable) %>
				<% cwStr(xstrCheckCanNotUse) %>
                onchange="asChangeNoUseOrUse_Gyotai(this, <% cwStr(vIdx) %>, true);"
				/>使用不可
		</label>
        <% Else %>
            <input type ="hidden" id="rdoUseOnOff_<% cwStr(vIdx) %>_On" name="rdoUseOnOff_<% cwStr(vIdx) %>" value="<% cwStr(cfIIf(xblnUseOnOffFlag_Edit = true, 0, 1)) %>"/>
        <% End If %>
        <input type="hidden" id="blnUseOnOffFlag_<% cwStr(vIdx) %>" value="<% cwStr(xblnUseOnOffFlag) %>" />
        <input type="hidden" id="blnUseOnOffFlag_JustBefore_<% cwStr(vIdx) %>" value="<% cwStr(xblnUseOnOffFlag_Edit) %>" />

	</td>
    <% If apblnEnabledZaiko And apstrWkComType = CON_HONBU Then %>
	<td class="<% cwStr(xFieldClass) %> cell_center" id="tdEndDate_HacchuZaiko_<% cwStr(vIdx) %>" nowrap>
        <% If aplngGyotaiEndSiyoKubunValue = P_CON_GYOTAIBASE_SEARCH_CAN_USE Then %>
		<table style="width:100%">
		<tr>
			<td class="cell_center" style="width:85px" nowrap>
				<img src="<% cwStr(P_CON_IMG_BUTTON_FINISH) %>" id="imgSettingEndDate_HacchuZaiko_Set_<% cwStr(vIdx) %>" name="imgSettingEndDate_HacchuZaiko_Set" class="img_button" alt="終了" title="終了"
				 onclick="asSettingBothEndDate(this, <% cwStr(vIdx) %>);" style="display:<% cwStr(cfIIf(xintDisplayHacchu = 1 Or xintDisplayZaiko = 1, "inline", "none")) %>"
				 />
			</td>
			<td class="cell_center" style="width:85px" nowrap>
				<img src="<% cwStr(P_CON_IMG_BUTTON_CLEAR) %>" id="imgSettingEndDate_HacchuZaiko_Clear_<% cwStr(vIdx) %>" name="imgSettingEndDate_HacchuZaiko_Clear" class="img_button" alt="クリア" title="クリア"
				 onclick="asSettingBothEndDate(this, <% cwStr(vIdx) %>);" style="display:<% cwStr(cfIIf(xintDisplayHacchu = 2 Or xintDisplayZaiko = 2, "inline", "none")) %>"
				 />
			</td>
		</tr>
		</table>
        <% End If %>
	</td>
	<% End If %>
	<td class="<% cwStr(xFieldClass) %> cell_center <% cwStr(cfIIf(xblnModified_Hacchu, "cell_field_orange", "")) %> end_date_hacchu_cell" id="tdEndDate_Hacchu_<% cwStr(vIdx) %>" nowrap>
        <% If aplngGyotaiEndSiyoKubunValue = P_CON_GYOTAIBASE_SEARCH_CAN_USE Then %>
		<table style="width:100%">
		<tr>
			<td class="cell_center" style="width:85px" nowrap>
				<img src="<% cwStr(P_CON_IMG_BUTTON_FINISH) %>" id="imgSettingEndDate_Hacchu_Set_<% cwStr(vIdx) %>" name="imgSettingEndDate_Hacchu_Set" class="img_button" alt="終了" title="終了"
				 onclick="asSetEndDate(this, <% cwStr(vIdx) %>);" style="display:<% cwStr(cfIIf(xintDisplayHacchu = 1, "inline", "none")) %>"
				 />
				<img src="<% cwStr(P_CON_IMG_BUTTON_CLEAR) %>" id="imgSettingEndDate_Hacchu_Clear_<% cwStr(vIdx) %>" name="imgSettingEndDate_Hacchu_Clear" class="img_button" alt="クリア" title="クリア"
				 onclick="asClearEndDate(this, <% cwStr(vIdx) %>);" style="display:<% cwStr(cfIIf(xintDisplayHacchu = 2, "inline", "none")) %>"
				 />		
			</td>
			<td class="cell_center" style="width:85px" nowrap>
				<span id="lblEndDate_Hacchu_<% cwStr(vIdx) %>" class="lblEndDate_Hacchu"><% cwStr(xdateEndDate_Hacchu_Edit) %></span>
			</td>
		</tr>
		</table>
        <% End If %>
	</td>
	<% If apblnEnabledZaiko And apstrWkComType = CON_HONBU Then %>
	<td class="<% cwStr(xFieldClass) %> cell_center <% cwStr(cfIIf(xblnModified_Zaiko, "cell_field_orange", "")) %> end_date_zaiko_cell" id="tdEndDate_Zaiko_<% cwStr(vIdx) %>" nowrap>
        <% If aplngGyotaiEndSiyoKubunValue = P_CON_GYOTAIBASE_SEARCH_CAN_USE Then %>
		<table style="width:100%">
		<tr>
			<td class="cell_center" style="width:85px" nowrap>
				<img src="<% cwStr(P_CON_IMG_BUTTON_FINISH) %>" id="imgSettingEndDate_Zaiko_Set_<% cwStr(vIdx) %>" name="imgSettingEndDate_Zaiko_Set" class="img_button" alt="終了" title="終了"
				 onclick="asSetEndDate(this, <% cwStr(vIdx) %>);" style="display:<% cwStr(cfIIf(xintDisplayZaiko = 1, "inline", "none")) %>"
				 />
				<img src="<% cwStr(P_CON_IMG_BUTTON_CLEAR) %>" id="imgSettingEndDate_Zaiko_Clear_<% cwStr(vIdx) %>" name="imgSettingEndDate_Zaiko_Clear" class="img_button" alt="クリア" title="クリア"
				 onclick="asClearEndDate(this, <% cwStr(vIdx) %>);" style="display:<% cwStr(cfIIf(xintDisplayZaiko = 2, "inline", "none")) %>"
				 />
			</td>
			<td class="cell_center" style="width:85px" nowrap>
				<span id="lblEndDate_Zaiko_<% cwStr(vIdx) %>" class="lblEndDate_Zaiko"><% cwStr(xdateEndDate_Zaiko_Edit) %></span>
			</td>
		</tr>
		</table>
        <% End If %>
	</td>
	<% End If %>
    <% If apstrWkComType = CON_SIIRE Then %>
    <td class="<% cwStr(xFieldClass) %> cell_center" nowrap id="tdEndDate_Kigyo_Shokuzai_<% cwStr(vIdx) %>">
        <span id="lblEndDate_Kigyo_Shokuzai_<% cwStr(vIdx) %>">
		<% cwStr(afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_KIGYO_SHOKUZAI_END_DATE, vIdx))) %>
        </span>
	</td>
    <% End If %>
	<td class="<% cwStr(xFieldClass) %> cell_center end_date_shokuzai_cell" nowrap id="tdEndDate_Shokuzai_<% cwStr(vIdx) %>">
        <span id="lblEndDate_Shokuzai_<% cwStr(vIdx) %>">
		<% cwStr(afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TREAT_END_DATE_SHOKUZAI, vIdx))) %>
        </span>
	</td>
	<td class="<% cwStr(xFieldClass) %> cell_center cell_nopadding" nowrap id="tdEndDate_Shiiresaki_<% cwStr(vIdx) %>">
        <span id="lblEndDate_Shiire_<% cwStr(vIdx) %>">
		<% cwStr(afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TREAT_END_DATE_SHIIRE, vIdx))) %>
        </span>
	</td>
	<% If apstrWkComType = CON_HONBU Then %>
	<td class="<% cwStr(xFieldClass) %> cell_left" nowrap id="tdShiiresaki_<% cwStr(vIdx) %>">
		<% '業態行の仕入先は出力なし（概念がない）' %>
	</td>
	<% End If %>
</tr>
<%

End Sub

Sub asCreateHtml_MeisaiSearch_TableFieldGyotaiLabelWithTenpo(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableFieldGyotaiLabelWithTenpo()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する(業態、店舗出力時の業態部ラベルのみ)
'*  引数        : ByVal vIdx : インデックス
'*  備考        : TMF430よりロジック流用
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
    Dim xlngColspanSize
	Dim xFieldClass
	xFieldClass = "cell_break_level1 cell_left"
    If apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_NO_USE_FLAG_EDIT , vIdx) Then
        xFieldClass = xFieldClass & " cell_field_gray"
    End If

    xlngColspanSize = 9
    '発注日は必須表示

    '在庫日の表示有無
    If Not(apblnEnabledZaiko) Or _
       apstrWkComType = CON_SIIRE Then
        xlngColspanSize = xlngColspanSize - 1
    End If

%>
<tr style="height:26px">
    <% If aplngGyotaiNoUseOnOff = P_CON_GYOTAI_NOUSE_ON Then %>
    <td></td>
    <% End If %>
	<td class="<% cwStr(xFieldClass) %> cell_left" nowrap colspan="<% cwStr(xlngColspanSize) %>" id="tdOneLineAll_<% cwStr(vIdx) %>">
		<% cwStr(cfHtmlEncode(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_CD, vIdx)) & "：" & cfHtmlEncode(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_NAME, vIdx))) %>
		<input type="hidden" id="lngKigyoCode_Gyotai_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_KIGYO_CD, vIdx)) %>" />
		<input type="hidden" id="lngTenpoCode_Gyotai_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_CD, vIdx)) %>" />
		<input type="hidden" id="dateEndDate_Shokuzai_Gyotai_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TREAT_END_DATE_SHOKUZAI, vIdx)) %>" />
		<input type="hidden" id="dateEndDate_TenpoShiire_Gyotai_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TREAT_END_DATE_SHIIRE, vIdx)) %>" />
	</td>
</tr>
<%

End Sub


Sub asCreateHtml_MeisaiSearch_TableFieldTenpoWithGyotai(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableFieldTenpoWithGyotai()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する（業態、店舗出力時の店舗）
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'*              : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************

	Dim xdateEndDate_Hacchu
	Dim xdateEndDate_Hacchu_Edit
	Dim xdateEndDate_Zaiko
	Dim xdateEndDate_Zaiko_Edit
	Dim xblnModified_Hacchu
	Dim xblnModified_Zaiko
    Dim xblnUseOnOffFlag
    Dim xblnUseOnOffFlag_Edit
    Dim xblnGyotaiUseOnOffFlag_Edit
	Dim xFieldClass
    Dim xstrCheckCanUse
    Dim xstrCheckCanNotUse
    Dim xstrCellGray
    Dim xintDisplayHacchu   '取扱終了日（発注・仕入）  0:非表示  1:終了  2:クリア
    Dim xintDisplayZaiko    '取扱終了日（在庫・棚卸）  0:非表示  1:終了  2:クリア
    Dim xdateEndDate_Hacchu_Gyotai
    Dim xdateEndDate_Zaiko_Gyotai
    Dim xblnCanUseFlag_DateCheck    '日付チェックによる使用可否フラグ
    Dim xstrRadioEnableOrDisable    '使用可否選択の有効/無効

    xblnUseOnOffFlag       = apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_NO_USE_FLAG      , vIdx)
    xblnUseOnOffFlag_Edit  = apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_NO_USE_FLAG_EDIT , vIdx)
    xblnGyotaiUseOnOffFlag_Edit = apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_NO_USE_FLAG_EDIT , vIdx)

    '実績あり かつ 使用可 が選択されているラジオボタンは非活性とする
    If apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_USE_DATA_EXISTS_FLAG, vIdx) And Not xblnUseOnOffFlag_Edit Then
        xstrRadioEnableOrDisable = "disabled "
    Else
        xstrRadioEnableOrDisable = ""
    End If

    '「NOUSE」がTRUE（使用不可フラグがON）なので、使用不可にチェック
    If xblnUseOnOffFlag_Edit Then
        xstrCheckCanUse    = ""
        xstrCheckCanNotUse = "checked"
        xstrCellGray       = "cell_field_gray"
    Else
        xstrCheckCanUse    = "checked"
        xstrCheckCanNotUse = ""
        xstrCellGray       = ""
    End If
    
    '「業態」が不使用ﾌﾗｸﾞONの場合もグレー
    If xblnGyotaiUseOnOffFlag_Edit Then
        xstrCellGray = "cell_field_gray"
    End If

	xdateEndDate_Hacchu		 = afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_END_DATE_HACCHU, vIdx))
	xdateEndDate_Hacchu_Edit = afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_END_DATE_HACCHU_EDIT, vIdx))
	xdateEndDate_Zaiko		 = afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_END_DATE_ZAIKO, vIdx))
	xdateEndDate_Zaiko_Edit	 = afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_END_DATE_ZAIKO_EDIT, vIdx))
    xdateEndDate_Hacchu_Gyotai = afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_END_DATE_HACCHU_EDIT, vIdx))
	xdateEndDate_Zaiko_Gyotai  = afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_END_DATE_ZAIKO_EDIT, vIdx))
	xblnModified_Hacchu		 = (xdateEndDate_Hacchu <> xdateEndDate_Hacchu_Edit)
	xblnModified_Zaiko		 = (xdateEndDate_Zaiko <> xdateEndDate_Zaiko_Edit)

    '取扱終了日（発注・仕入）、取扱終了日（在庫・棚卸）が両方設定されている かつ ともに昨日以前の日付の場合、使用不可
    If (xdateEndDate_Hacchu_Edit <> "" And xdateEndDate_Zaiko_Edit <> "" _
       And xdateEndDate_Hacchu_Edit < apdateSystemDate And xdateEndDate_Zaiko_Edit < apdateSystemDate) _
       Or (xdateEndDate_Hacchu_Gyotai <> "" And xdateEndDate_Zaiko_Gyotai <> "" _
           And xdateEndDate_Hacchu_Gyotai < apdateSystemDate And xdateEndDate_Zaiko_Gyotai < apdateSystemDate) Then
        xstrCellGray             = "cell_field_gray"
        xblnCanUseFlag_DateCheck = "false"
    Else
        xblnCanUseFlag_DateCheck = "true"
    End If

	xFieldClass = "cell_field " & xstrCellGray 
	If apstrWkComType = CON_SIIRE Then
		If apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_NO_USE_FLAG, vIdx) And xstrCellGray = "" Then
			'仕入先の使用不可店舗はグレー'
			xFieldClass = "cell_field cell_field_gray"
		End If
	End If

    '取扱終了日設定ボタンの表示区分
    If xblnUseOnOffFlag_Edit = True Or xblnGyotaiUseOnOffFlag_Edit = True Then
        xintDisplayHacchu = 0
        xintDisplayZaiko  = 0
    Else
        xintDisplayHacchu = cfIIf(xdateEndDate_Hacchu_Edit = "", 1, 2)
        xintDisplayZaiko  = cfIIf(xdateEndDate_Zaiko_Edit  = "", 1, 2)
    End If
%>
<tr style="height:26px">
    <% If aplngGyotaiNoUseOnOff = P_CON_GYOTAI_NOUSE_ON Then %>
    <td></td>
    <% End If %>
	<td class="<% cwStr(xFieldClass) %> cell_right" nowrap id="tdTenpoCd_<% cwStr(vIdx) %>">
		<% cwStr(cfHtmlEncode(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_CD, vIdx))) %>
		<input type="hidden" id="lngKigyoCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_KIGYO_CD, vIdx)) %>" />
		<input type="hidden" id="lngGyotaiCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_CD, vIdx)) %>" />
		<input type="hidden" id="lngTenpoCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_CD, vIdx)) %>" />
		<input type="hidden" id="strKigyoShokuzaiCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_KIGYO_SHOKUZAI_CD, vIdx)) %>" />
		<input type="hidden" id="strGyoshaShokuzaiCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOSHA_SHOKUZAI_CD, vIdx)) %>" />
		<input type="hidden" id="dateEndDate_Shokuzai_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TREAT_END_DATE_SHOKUZAI, vIdx)) %>" />
		<input type="hidden" id="dateEndDate_TenpoShiire_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TREAT_END_DATE_SHIIRE, vIdx)) %>" />
		<input type="hidden" id="lngShokuzaiID_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_SYOKUZAI_ID, vIdx)) %>" />
		<input type="hidden" id="lngShiiresakiCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_SHIIRESAKI_CD, vIdx)) %>" />

        <input type="hidden" id="blnUseOnOffFlag_<% cwStr(vIdx) %>" value="<% cwStr(xblnUseOnOffFlag) %>" />
        <input type="hidden" id="blnUseOnOffFlag_JustBefore_<% cwStr(vIdx) %>" value="<% cwStr(xblnUseOnOffFlag_Edit) %>" />
        <input type="hidden" id="blnUseOnOffFlag_Gyotai_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_NO_USE_FLAG_EDIT, vIdx)) %>" />
		<input type="hidden" id="dateEndDate_Hacchu_<% cwStr(vIdx) %>" value="<% cwStr(xdateEndDate_Hacchu) %>" />
		<input type="hidden" id="dateEndDate_Hacchu_JustBefore_<% cwStr(vIdx) %>" class="dateEndDate_Hacchu" value="<% cwStr(xdateEndDate_Hacchu_Edit) %>" />
		<input type="hidden" id="dateEndDate_Hacchu_Edit_<% cwStr(vIdx) %>" class="dateEndDate_Hacchu" value="<% cwStr(xdateEndDate_Hacchu_Edit) %>" />
        <input type="hidden" id="dateEndDate_Hacchu_Gyotai_<% cwStr(vIdx) %>" value="<% cwStr(xdateEndDate_Hacchu_Gyotai) %>" />
		<input type="hidden" id="dateEndDate_Zaiko_<% cwStr(vIdx) %>" value="<% cwStr(xdateEndDate_Zaiko) %>" />
		<input type="hidden" id="dateEndDate_Zaiko_JustBefore_<% cwStr(vIdx) %>" class="dateEndDate_Zaiko" value="<% cwStr(xdateEndDate_Zaiko_Edit) %>" />
		<input type="hidden" id="dateEndDate_Zaiko_Edit_<% cwStr(vIdx) %>" class="dateEndDate_Zaiko" value="<% cwStr(xdateEndDate_Zaiko_Edit) %>" />
        <input type="hidden" id="dateEndDate_Zaiko_Gyotai_<% cwStr(vIdx) %>" value="<% cwStr(xdateEndDate_Zaiko_Gyotai) %>" />
        <input type="hidden" id="blnCanUseFlag_DateCheck_<% cwStr(vIdx) %>" value="<% cwStr(xblnCanUseFlag_DateCheck) %>">
	</td>
	<td class="<% cwStr(xFieldClass) %> cell_left" id="tdTenpoName_<% cwStr(vIdx) %>" nowrap>
		<% cwStr(cfHtmlEncode(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_NAME, vIdx))) %>
	</td>
	<td class="<% cwStr(xFieldClass) %> cell_center cell_nopadding use_on_off_cell" nowrap id="tdUseOnOff_<% cwStr(vIdx) %>">
    <% If aplngSiyoShokuzaiKubunValue <> P_CON_SIYO_SHOKUZAI_KUBUN_GYOTAI And _
            (apstrWkComType = CON_HONBU Or aplngSiyoShokuzaiKubunValue_Shiiresaki = P_CON_SIYO_SHOKUZAI_KUBUN_SIIRE_ON) Then %>
		<label for="rdoUseOnOff_<% cwStr(vIdx) %>_On">
			<input type="radio" name="rdoUseOnOff_<% cwStr(vIdx) %>"
				id="rdoUseOnOff_<% cwStr(vIdx) %>_On" class="rdoUseOnOff_On"
				value="1"
                <% cwStr(xstrRadioEnableOrDisable) %>
                <% cwStr(xstrCheckCanUse) %>
                onchange="asChangeNoUseOrUse_Tenpo(this, <% cwStr(vIdx) %>, false);"
				/>使用可
		</label>
		<label for="rdoUseOnOff_<% cwStr(vIdx) %>_Off">
			<input type="radio" name="rdoUseOnOff_<% cwStr(vIdx) %>"
				id="rdoUseOnOff_<% cwStr(vIdx) %>_Off" class="rdoUseOnOff_Off"
				value="0"
                <% cwStr(xstrRadioEnableOrDisable) %>
                onchange="asChangeNoUseOrUse_Tenpo(this, <% cwStr(vIdx) %>, true);"
                <% cwStr(xstrCheckCanNotUse) %>
				/>使用不可
		</label>
    <% Else %>
        <input type ="hidden" id="rdoUseOnOff_<% cwStr(vIdx) %>_On" name="rdoUseOnOff_<% cwStr(vIdx) %>" value="<% cwStr(cfIIf(xblnUseOnOffFlag_Edit = true, 0, 1)) %>"/>
    <% End If %>
	</td>
    <% If apblnEnabledZaiko And apstrWkComType = CON_HONBU Then %>
	<td class="<% cwStr(xFieldClass) %> cell_center" id="tdEndDate_HacchuZaiko_<% cwStr(vIdx) %>" nowrap>
        <% If aplngGyotaiEndSiyoKubunValue = P_CON_GYOTAIBASE_SEARCH_CAN_USE Then %>
		<table style="width:100%">
		<tr>
			<td class="cell_center" style="width:85px" nowrap>
				<img src="<% cwStr(P_CON_IMG_BUTTON_FINISH) %>" id="imgSettingEndDate_HacchuZaiko_Set_<% cwStr(vIdx) %>" name="imgSettingEndDate_HacchuZaiko_Set" class="img_button" alt="終了" title="終了"
				 onclick="asSettingBothEndDate(this, <% cwStr(vIdx) %>);" style="display:<% cwStr(cfIIf(xintDisplayHacchu = 1 Or xintDisplayZaiko = 1, "inline", "none")) %>"
				 />
			</td>
			<td class="cell_center" style="width:85px" nowrap>
				<img src="<% cwStr(P_CON_IMG_BUTTON_CLEAR) %>" id="imgSettingEndDate_HacchuZaiko_Clear_<% cwStr(vIdx) %>" name="imgSettingEndDate_HacchuZaiko_Clear" class="img_button" alt="クリア" title="クリア"
				 onclick="asSettingBothEndDate(this, <% cwStr(vIdx) %>);" style="display:<% cwStr(cfIIf(xintDisplayHacchu = 2 Or xintDisplayZaiko = 2, "inline", "none")) %>"
				 />
			</td>
		</tr>
		</table>
        <% End If %>
	</td>
	<% End If %>
	<td class="<% cwStr(xFieldClass) %> cell_center <% cwStr(cfIIf(xblnModified_Hacchu, "cell_field_orange", "")) %> end_date_hacchu_cell" id="tdEndDate_Hacchu_<% cwStr(vIdx) %>" nowrap>
		<table style="width:100%">
		<tr>
			<td class="cell_center" style="width:85px" nowrap>
				<img src="<% cwStr(P_CON_IMG_BUTTON_FINISH) %>" id="imgSettingEndDate_Hacchu_Set_<% cwStr(vIdx) %>" name="imgSettingEndDate_Hacchu_Set" class="img_button" alt="終了" title="終了"
				 onclick="asSetEndDate(this, <% cwStr(vIdx) %>);" style="display:<% cwStr(cfIIf(xintDisplayHacchu = 1, "inline", "none")) %>"
				 />
				<img src="<% cwStr(P_CON_IMG_BUTTON_CLEAR) %>" id="imgSettingEndDate_Hacchu_Clear_<% cwStr(vIdx) %>" name="imgSettingEndDate_Hacchu_Clear" class="img_button" alt="クリア" title="クリア"
				 onclick="asClearEndDate(this, <% cwStr(vIdx) %>);" style="display:<% cwStr(cfIIf(xintDisplayHacchu = 2, "inline", "none")) %>"
				 />		
			</td>
			<td class="cell_center" style="width:85px" nowrap>
				<span id="lblEndDate_Hacchu_<% cwStr(vIdx) %>" class="lblEndDate_Hacchu"><% cwStr(xdateEndDate_Hacchu_Edit) %></span>
			</td>
		</tr>
		</table>
	</td>
	<% If apblnEnabledZaiko And apstrWkComType = CON_HONBU Then %>
	<td class="<% cwStr(xFieldClass) %> cell_center <% cwStr(cfIIf(xblnModified_Zaiko, "cell_field_orange", "")) %> end_date_zaiko_cell" id="tdEndDate_Zaiko_<% cwStr(vIdx) %>" nowrap>
		<table style="width:100%">
		<tr>
			<td class="cell_center" style="width:85px" nowrap>
				<img src="<% cwStr(P_CON_IMG_BUTTON_FINISH) %>" id="imgSettingEndDate_Zaiko_Set_<% cwStr(vIdx) %>" name="imgSettingEndDate_Zaiko_Set" class="img_button" alt="終了" title="終了"
				 onclick="asSetEndDate(this, <% cwStr(vIdx) %>);" style="display:<% cwStr(cfIIf(xintDisplayZaiko = 1, "inline", "none")) %>"
				 />
				<img src="<% cwStr(P_CON_IMG_BUTTON_CLEAR) %>" id="imgSettingEndDate_Zaiko_Clear_<% cwStr(vIdx) %>" name="imgSettingEndDate_Zaiko_Clear" class="img_button" alt="クリア" title="クリア"
				 onclick="asClearEndDate(this, <% cwStr(vIdx) %>);" style="display:<% cwStr(cfIIf(xintDisplayZaiko = 2, "inline", "none")) %>"
				 />
			</td>
			<td class="cell_center" style="width:85px" nowrap>
				<span id="lblEndDate_Zaiko_<% cwStr(vIdx) %>" class="lblEndDate_Zaiko"><% cwStr(xdateEndDate_Zaiko_Edit) %></span>
			</td>
		</tr>
		</table>
	</td>
	<% End If %>
    <% If apstrWkComType = CON_SIIRE Then %>
    <td class="<% cwStr(xFieldClass) %> cell_center" nowrap id="tdEndDate_Kigyo_Shokuzai_<% cwStr(vIdx) %>">
        <span id="lblEndDate_Kigyo_Shokuzai_<% cwStr(vIdx) %>">
		<% cwStr(afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_KIGYO_SHOKUZAI_END_DATE, vIdx))) %>
        </span>
	</td>
    <% End If %>
	<td class="<% cwStr(xFieldClass) %> cell_center end_date_shokuzai_cell" nowrap id="tdEndDate_Shokuzai_<% cwStr(vIdx) %>">
        <span id="lblEndDate_Shokuzai_<% cwStr(vIdx) %>">
		<% cwStr(afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TREAT_END_DATE_SHOKUZAI, vIdx))) %>
        </span>
	</td>
	<td class="<% cwStr(xFieldClass) %> cell_center cell_nopadding" nowrap id="tdEndDate_Shiiresaki_<% cwStr(vIdx) %>">
        <span id="lblEndDate_Shiire_<% cwStr(vIdx) %>">
		<% cwStr(afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TREAT_END_DATE_SHIIRE, vIdx))) %>
        </span>
	</td>
	<% If apstrWkComType = CON_HONBU Then %>
	<td class="<% cwStr(xFieldClass) %> cell_left" nowrap id="tdShiiresaki_<% cwStr(vIdx) %>">
		<% cwStr(afGetShiiresakiDisplayName(vIdx)) %>
	</td>
	<% End If %>
</tr>
<%
End Sub

Function afGetShiiresakiDisplayName(byVal vIdx)
'************************************************************************
'*  関数名      : Sub afGetShiiresakiDisplayName()
'*  機能概要    : 仕入先名に表示する名称の取得
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
    Dim xstrDisplayName
    Dim xstrListHaisouName
    Dim xstrListShiiresakiName
    Dim xlngListHaisouCd
    Dim xlngListShiiresakiCd

    afGetShiiresakiDisplayName = ""

    xlngListHaisouCd       = cLng(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_HAISO_BUMON_CD  , vIdx))
    xlngListShiiresakiCd   = cLng(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_SHIIRESAKI_CD  , vIdx))
    xstrListHaisouName     = cfHtmlEncode(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_HAISO_BUMON_NAME, vIdx))
    xstrListShiiresakiName = cfHtmlEncode(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_SHIIRESAKI_NAME , vIdx))

    If xlngListHaisouCd <> 0 And trim(xstrListHaisouName) <> "" Then
        xstrDisplayName = "(配送)" & trim(xstrListHaisouName)
    Else
        If aplngKigyoShiiresakiCd = xlngListShiiresakiCd Then
            xstrDisplayName = ""
        Else
            xstrDisplayName = xstrListShiiresakiName
        End If
    End If
    afGetShiiresakiDisplayName = xstrDisplayName

End Function


Sub asCreateHtml_MeisaiSearch_TableFieldGyotaiOnly(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableFieldGyotaiOnly()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する（業態のみ出力）
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'*              : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************

	Dim xdateEndDate_Hacchu
	Dim xdateEndDate_Hacchu_Edit
	Dim xdateEndDate_Zaiko
	Dim xdateEndDate_Zaiko_Edit
	Dim xblnModified_Hacchu
	Dim xblnModified_Zaiko
	Dim xFieldClass
    Dim xblnUseOnOffFlag
    Dim xblnUseOnOffFlag_Edit
    Dim xstrCheckCanUse
    Dim xstrCheckCanNotUse
    Dim xstrCellGray
    Dim xblnGyotaiNoEdit
    Dim xintDisplayHacchu   '取扱終了日（発注・仕入）  0:非表示  1:終了  2:クリア
    Dim xintDisplayZaiko    '取扱終了日（在庫・棚卸）  0:非表示  1:終了  2:クリア
    Dim xblnCanUseFlag_DateCheck    '日付チェックによる使用可否フラグ
    Dim xstrRadioEnableOrDisable    '使用可否選択の有効/無効

    '店舗部分の情報生成
    xblnUseOnOffFlag       = apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_NO_USE_FLAG      , vIdx)
    xblnUseOnOffFlag_Edit  = apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_NO_USE_FLAG_EDIT , vIdx)

    '実績あり かつ 使用可 が選択されているラジオボタンは非活性とする
    If apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_USE_DATA_EXISTS_FLAG, vIdx) And Not xblnUseOnOffFlag_Edit Then
        xstrRadioEnableOrDisable = "disabled "
    Else
        xstrRadioEnableOrDisable = ""
    End If

    If xblnUseOnOffFlag_Edit Then
        xstrCheckCanUse    = ""
        xstrCheckCanNotUse = "checked"
        xstrCellGray       = "cell_field_gray"
    Else
        xstrCheckCanUse    = "checked"
        xstrCheckCanNotUse = ""
        xstrCellGray       = ""
    End If

	xdateEndDate_Hacchu		 = afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_END_DATE_HACCHU, vIdx))
	xdateEndDate_Hacchu_Edit = afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_END_DATE_HACCHU_EDIT, vIdx))
	xdateEndDate_Zaiko		 = afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_END_DATE_ZAIKO, vIdx))
	xdateEndDate_Zaiko_Edit	 = afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_END_DATE_ZAIKO_EDIT, vIdx))
	xblnModified_Hacchu		 = (xdateEndDate_Hacchu <> xdateEndDate_Hacchu_Edit)
	xblnModified_Zaiko		 = (xdateEndDate_Zaiko <> xdateEndDate_Zaiko_Edit)

    '取扱終了日（発注・仕入）、取扱終了日（在庫・棚卸）が両方設定されている かつ ともに昨日以前の日付の場合、使用不可
    If (xdateEndDate_Hacchu_Edit <> "" And xdateEndDate_Zaiko_Edit <> "" _
       And xdateEndDate_Hacchu_Edit < apdateSystemDate And xdateEndDate_Zaiko_Edit < apdateSystemDate) Then
        xstrCellGray             = "cell_field_gray"
        xblnCanUseFlag_DateCheck = "false"
    Else
        xblnCanUseFlag_DateCheck = "true"
    End If

	xFieldClass = "cell_field " & xstrCellGray
	If apstrWkComType = CON_SIIRE Then
		If apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_NO_USE_FLAG, vIdx) Then
			'仕入先の使用不可店舗はグレー'
			xFieldClass = "cell_field cell_field_gray"
		End If
	End If
    xblnGyotaiNoEdit = cBool(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_NOEDIT, vIdx))

    '取扱終了日設定ボタンの表示区分
    If xblnUseOnOffFlag_Edit = True Then
        xintDisplayHacchu = 0
        xintDisplayZaiko  = 0
    Else
        xintDisplayHacchu = cfIIf(xdateEndDate_Hacchu_Edit = "", 1, 2)
        xintDisplayZaiko  = cfIIf(xdateEndDate_Zaiko_Edit  = "", 1, 2)
    End If
%>
<tr style="height:26px">
    <% If aplngGyotaiNoUseOnOff = P_CON_GYOTAI_NOUSE_ON Then %>
    <td><label class="lbl_highlight_red"><% cwStr(cfIIf(xblnGyotaiNoEdit, "※", "")) %></label></td>
    <% End If %>
	<td class="<% cwStr(xFieldClass) %> cell_right" id="tdGyotaiCd_<% cwStr(vIdx) %>" nowrap>
		<% cwStr(cfHtmlEncode(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_CD, vIdx))) %>
		<input type="hidden" id="lngKigyoCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_KIGYO_CD, vIdx)) %>" />
		<input type="hidden" id="lngGyotaiCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_CD, vIdx)) %>" />
		<input type="hidden" id="lngTenpoCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_CD, vIdx)) %>" />
		<input type="hidden" id="strKigyoShokuzaiCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_KIGYO_SHOKUZAI_CD, vIdx)) %>" />
		<input type="hidden" id="strGyoshaShokuzaiCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOSHA_SHOKUZAI_CD, vIdx)) %>" />
		<input type="hidden" id="dateEndDate_Shokuzai_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TREAT_END_DATE_SHOKUZAI, vIdx)) %>" />
		<input type="hidden" id="dateEndDate_TenpoShiire_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TREAT_END_DATE_SHIIRE, vIdx)) %>" />
		<input type="hidden" id="lngShokuzaiID_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_SYOKUZAI_ID, vIdx)) %>" />
		<input type="hidden" id="lngShiiresakiCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_SHIIRESAKI_CD, vIdx)) %>" />

        <% If aplngSiyoShokuzaiKubunValue = P_CON_SIYO_SHOKUZAI_KUBUN_TENPO Then %>
        <input type="hidden" id="rdoUseOnOff_<% cwStr(vIdx) %>_On" value="" />
        <% End If %>
        <input type="hidden" id="blnUseOnOffFlag_<% cwStr(vIdx) %>" value="<% cwStr(xblnUseOnOffFlag) %>" />
        <input type="hidden" id="blnUseOnOffFlag_JustBefore_<% cwStr(vIdx) %>" value="<% cwStr(xblnUseOnOffFlag_Edit) %>" />

		<input type="hidden" id="dateEndDate_Hacchu_<% cwStr(vIdx) %>" value="<% cwStr(xdateEndDate_Hacchu) %>" />
		<input type="hidden" id="dateEndDate_Hacchu_JustBefore_<% cwStr(vIdx) %>" class="dateEndDate_Hacchu" value="<% cwStr(xdateEndDate_Hacchu_Edit) %>" />
		<input type="hidden" id="dateEndDate_Hacchu_Edit_<% cwStr(vIdx) %>" class="dateEndDate_Hacchu" value="<% cwStr(xdateEndDate_Hacchu_Edit) %>" />
		<input type="hidden" id="dateEndDate_Zaiko_<% cwStr(vIdx) %>" value="<% cwStr(xdateEndDate_Zaiko) %>" />
		<input type="hidden" id="dateEndDate_Zaiko_JustBefore_<% cwStr(vIdx) %>" class="dateEndDate_Zaiko" value="<% cwStr(xdateEndDate_Zaiko_Edit) %>" />
		<input type="hidden" id="dateEndDate_Zaiko_Edit_<% cwStr(vIdx) %>" class="dateEndDate_Zaiko" value="<% cwStr(xdateEndDate_Zaiko_Edit) %>" />
        <input type="hidden" id="blnCanUseFlag_DateCheck_<% cwStr(vIdx) %>" value="<% cwStr(xblnCanUseFlag_DateCheck) %>">
	</td>
	<td class="<% cwStr(xFieldClass) %> cell_left" id="tdGyotaiName_<% cwStr(vIdx) %>" nowrap>
		<% cwStr(cfHtmlEncode(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_NAME, vIdx))) %>
	</td>
    <% If aplngSiyoShokuzaiKubunValue <> P_CON_SIYO_SHOKUZAI_KUBUN_TENPO Then %>
	    <td class="<% cwStr(xFieldClass) %> cell_center cell_nopadding use_on_off_cell" id="tdUseOnOff_<% cwStr(vIdx) %>" nowrap>
            <% If (apstrWkComType = CON_HONBU Or aplngSiyoShokuzaiKubunValue_Shiiresaki = P_CON_SIYO_SHOKUZAI_KUBUN_SIIRE_ON) Then %>
		        <label for="rdoUseOnOff_<% cwStr(vIdx) %>_On">
			        <input type="radio" name="rdoUseOnOff_<% cwStr(vIdx) %>"
				        id="rdoUseOnOff_<% cwStr(vIdx) %>_On" class="rdoUseOnOff_On"
				        value="1"
                        <% cwStr(xstrRadioEnableOrDisable) %>
                        onchange="asChangeNoUseOrUse_Gyotai(this, <% cwStr(vIdx) %>, false);"
                        <% cwStr(xstrCheckCanUse) %>
				        />使用可
		        </label>
		        <label for="rdoUseOnOff_<% cwStr(vIdx) %>_Off">
			        <input type="radio" name="rdoUseOnOff_<% cwStr(vIdx) %>"
				        id="rdoUseOnOff_<% cwStr(vIdx) %>_Off" class="rdoUseOnOff_Off"
				        value="0"
                        <% cwStr(xstrRadioEnableOrDisable) %>
                        onchange="asChangeNoUseOrUse_Gyotai(this, <% cwStr(vIdx) %>, true);"
                        <% cwStr(xstrCheckCanNotUse) %>
				        />使用不可
		        </label>
            <% Else %>
                <input type ="hidden" id="rdoUseOnOff_<% cwStr(vIdx) %>_On" name="rdoUseOnOff_<% cwStr(vIdx) %>" value="<% cwStr(cfIIf(xblnUseOnOffFlag_Edit = true, 0, 1)) %>"/>
            <% End If %>
	    </td>
    <% End If %>
    <% If aplngGyotaiEndSiyoKubunValue = P_CON_GYOTAIBASE_SEARCH_CAN_USE And apblnEnabledZaiko And apstrWkComType = CON_HONBU Then %>
	<td class="<% cwStr(xFieldClass) %> cell_center" id="tdEndDate_HacchuZaiko_<% cwStr(vIdx) %>" nowrap>
		<table style="width:100%">
		<tr>
			<td class="cell_center" style="width:85px" nowrap>
				<img src="<% cwStr(P_CON_IMG_BUTTON_FINISH) %>" id="imgSettingEndDate_HacchuZaiko_Set_<% cwStr(vIdx) %>" name="imgSettingEndDate_HacchuZaiko_Set" class="img_button" alt="終了" title="終了"
				 onclick="asSettingBothEndDate(this, <% cwStr(vIdx) %>);" style="display:<% cwStr(cfIIf(xintDisplayHacchu = 1 Or xintDisplayZaiko = 1, "inline", "none")) %>"
				 />
			</td>
			<td class="cell_center" style="width:85px" nowrap>
				<img src="<% cwStr(P_CON_IMG_BUTTON_CLEAR) %>" id="imgSettingEndDate_HacchuZaiko_Clear_<% cwStr(vIdx) %>" name="imgSettingEndDate_HacchuZaiko_Clear" class="img_button" alt="クリア" title="クリア"
				 onclick="asSettingBothEndDate(this, <% cwStr(vIdx) %>);" style="display:<% cwStr(cfIIf(xintDisplayHacchu = 2 Or xintDisplayZaiko = 2, "inline", "none")) %>"
				 />
			</td>
		</tr>
		</table>
	</td>
	<% End If %>
    <% If aplngGyotaiEndSiyoKubunValue = P_CON_GYOTAIBASE_SEARCH_CAN_USE Then %>
	<td class="<% cwStr(xFieldClass) %> cell_center <% cwStr(cfIIf(xblnModified_Hacchu, "cell_field_orange", "")) %> end_date_hacchu_cell" id="tdEndDate_Hacchu_<% cwStr(vIdx) %>" nowrap>
		<table style="width:100%">
		<tr>
			<td class="cell_center" style="width:85px" nowrap>
            <% If xblnGyotaiNoEdit = False Then %>
				<img src="<% cwStr(P_CON_IMG_BUTTON_FINISH) %>" id="imgSettingEndDate_Hacchu_Set_<% cwStr(vIdx) %>" name="imgSettingEndDate_Hacchu_Set" class="img_button" alt="終了" title="終了"
				 onclick="asSetEndDate(this, <% cwStr(vIdx) %>);" style="display:<% cwStr(cfIIf(xintDisplayHacchu = 1, "inline", "none")) %>"
				 />
				<img src="<% cwStr(P_CON_IMG_BUTTON_CLEAR) %>" id="imgSettingEndDate_Hacchu_Clear_<% cwStr(vIdx) %>" name="imgSettingEndDate_Hacchu_Clear" class="img_button" alt="クリア" title="クリア"
				 onclick="asClearEndDate(this, <% cwStr(vIdx) %>);" style="display:<% cwStr(cfIIf(xintDisplayHacchu = 2, "inline", "none")) %>"
				 />		
			<% End If %>
			</td>
			<td class="cell_center" style="width:85px" nowrap>
				<span id="lblEndDate_Hacchu_<% cwStr(vIdx) %>" class="lblEndDate_Hacchu"><% cwStr(xdateEndDate_Hacchu_Edit) %></span>
			</td>
		</tr>
		</table>
	</td>
    <% End If %>
    <% If aplngGyotaiEndSiyoKubunValue = P_CON_GYOTAIBASE_SEARCH_CAN_USE And apblnEnabledZaiko And apstrWkComType = CON_HONBU Then %>
	<td class="<% cwStr(xFieldClass) %> cell_center <% cwStr(cfIIf(xblnModified_Zaiko, "cell_field_orange", "")) %> end_date_zaiko_cell" id="tdEndDate_Zaiko_<% cwStr(vIdx) %>" nowrap>
		<table style="width:100%">
		<tr>
			<td class="cell_center" style="width:85px" nowrap>
				<img src="<% cwStr(P_CON_IMG_BUTTON_FINISH) %>" id="imgSettingEndDate_Zaiko_Set_<% cwStr(vIdx) %>" name="imgSettingEndDate_Zaiko_Set" class="img_button" alt="終了" title="終了"
				 onclick="asSetEndDate(this, <% cwStr(vIdx) %>);" style="display:<% cwStr(cfIIf(xintDisplayZaiko = 1, "inline", "none")) %>"
				 />
				<img src="<% cwStr(P_CON_IMG_BUTTON_CLEAR) %>" id="imgSettingEndDate_Zaiko_Clear_<% cwStr(vIdx) %>" name="imgSettingEndDate_Zaiko_Clear" class="img_button" alt="クリア" title="クリア"
				 onclick="asClearEndDate(this, <% cwStr(vIdx) %>);" style="display:<% cwStr(cfIIf(xintDisplayZaiko = 2, "inline", "none")) %>"
				 />
			</td>
			<td class="cell_center" style="width:85px" nowrap>
				<span id="lblEndDate_Zaiko_<% cwStr(vIdx) %>" class="lblEndDate_Zaiko"><% cwStr(xdateEndDate_Zaiko_Edit) %></span>
			</td>
		</tr>
		</table>
	</td>
    <% End If %>
	<td class="<% cwStr(xFieldClass) %> cell_center" nowrap id="tdDetail_<% cwStr(vIdx) %>">
		<a href="#" onclick="asOpenPopupConfirmLayer(<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_KIGYO_CD, vIdx)) %>, <% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_CD, vIdx)) %>, '<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_KIGYO_SHOKUZAI_CD, vIdx)) %>');">詳細表示</a>
	</td>
    <% If apstrWkComType = CON_SIIRE Then %>
    <td class="<% cwStr(xFieldClass) %> cell_center" nowrap id="tdEndDate_Kigyo_Shokuzai_<% cwStr(vIdx) %>">
        <span id="lblEndDate_Kigyo_Shokuzai_<% cwStr(vIdx) %>">
		<% cwStr(afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_KIGYO_SHOKUZAI_END_DATE, vIdx))) %>
        </span>
	</td>
    <% End If %>
	<td class="<% cwStr(xFieldClass) %> cell_center end_date_shokuzai_cell" nowrap id="tdEndDate_Shokuzai_<% cwStr(vIdx) %>">
        <span id="lblEndDate_Shokuzai_<% cwStr(vIdx) %>">
		<% cwStr(afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TREAT_END_DATE_SHOKUZAI, vIdx))) %>
        </span>
	</td>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableFieldTenpoOnly(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableFieldTenpoOnly()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する（店舗のみ出力）
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'*              : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************

	Dim xdateEndDate_Hacchu
	Dim xdateEndDate_Hacchu_Edit
	Dim xdateEndDate_Zaiko
	Dim xdateEndDate_Zaiko_Edit
	Dim xblnModified_Hacchu
	Dim xblnModified_Zaiko
	Dim xFieldClass
    Dim xstrCellGray
    Dim xblnUseOnOffFlag
    Dim xblnUseOnOffFlag_Edit
    Dim xstrCheckCanUse
    Dim xstrCheckCanNotUse

	Dim xdateEndDate_Hacchu_Gyotai
	Dim xdateEndDate_Zaiko_Gyotai
    Dim xblnUseOnOffFlag_Gyotai
    Dim xstrCheckCanUse_Gyotai
    Dim xintDisplayHacchu   '取扱終了日（発注・仕入）  0:非表示  1:終了  2:クリア
    Dim xintDisplayZaiko    '取扱終了日（在庫・棚卸）  0:非表示  1:終了  2:クリア
    Dim xblnCanUseFlag_DateCheck    '日付チェックによる使用可否フラグ
    Dim xstrRadioEnableOrDisable    '使用可否選択の有効/無効

    '店舗部分の情報生成
    xblnUseOnOffFlag       = apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_NO_USE_FLAG      , vIdx)
    xblnUseOnOffFlag_Edit  = apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_NO_USE_FLAG_EDIT , vIdx)

    '実績あり かつ 使用可 が選択されているラジオボタンは非活性とする
    If apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_USE_DATA_EXISTS_FLAG, vIdx) And Not xblnUseOnOffFlag_Edit Then
        xstrRadioEnableOrDisable = "disabled "
    Else
        xstrRadioEnableOrDisable = ""
    End If

    '業態部分の情報生成
    xblnUseOnOffFlag_Gyotai = apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_NO_USE_FLAG, vIdx)

    xstrCellGray = ""
    If xblnUseOnOffFlag_Gyotai Then
        xstrCheckCanUse_Gyotai = "使用不可"
        xstrCellGray = "cell_field_gray"
    Else
        xstrCheckCanUse_Gyotai = ""
    End If

    If xblnUseOnOffFlag_Edit Then
        xstrCheckCanUse    = ""
        xstrCheckCanNotUse = "checked"
        xstrCellGray       = "cell_field_gray"
    Else
        xstrCheckCanUse    = "checked"
        xstrCheckCanNotUse = ""
    End If
	xdateEndDate_Hacchu		 = afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_END_DATE_HACCHU, vIdx))
	xdateEndDate_Hacchu_Edit = afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_END_DATE_HACCHU_EDIT, vIdx))
	xdateEndDate_Zaiko		 = afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_END_DATE_ZAIKO, vIdx))
	xdateEndDate_Zaiko_Edit	 = afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_END_DATE_ZAIKO_EDIT, vIdx))
	xblnModified_Hacchu		 = (xdateEndDate_Hacchu <> xdateEndDate_Hacchu_Edit)
	xblnModified_Zaiko		 = (xdateEndDate_Zaiko <> xdateEndDate_Zaiko_Edit)
    xdateEndDate_Hacchu_Gyotai = afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_END_DATE_HACCHU_EDIT, vIdx))
	xdateEndDate_Zaiko_Gyotai  = afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_END_DATE_ZAIKO_EDIT, vIdx))

    '取扱終了日（発注・仕入）、取扱終了日（在庫・棚卸）が両方設定されている かつ ともに昨日以前の日付の場合、使用不可
    If (xdateEndDate_Hacchu_Edit <> "" And xdateEndDate_Zaiko_Edit <> "" _
       And xdateEndDate_Hacchu_Edit < apdateSystemDate And xdateEndDate_Zaiko_Edit < apdateSystemDate) _
       Or (xdateEndDate_Hacchu_Gyotai <> "" And xdateEndDate_Zaiko_Gyotai <> "" _
           And xdateEndDate_Hacchu_Gyotai < apdateSystemDate And xdateEndDate_Zaiko_Gyotai < apdateSystemDate) Then
        xstrCellGray             = "cell_field_gray"
        xblnCanUseFlag_DateCheck = "false"
    Else
        xblnCanUseFlag_DateCheck = "true"
    End If

    '色設定
	xFieldClass = "cell_field " & xstrCellGray
	If apstrWkComType = CON_SIIRE Then
		If apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_NO_USE_FLAG, vIdx) Then
			'仕入先の使用不可店舗はグレー'
			xFieldClass = "cell_field cell_field_gray"
		End If
	End If

    '取扱終了日設定ボタンの表示区分
    If xblnUseOnOffFlag_Edit = True Or xblnUseOnOffFlag_Gyotai = True Then
        xintDisplayHacchu = 0
        xintDisplayZaiko  = 0
    Else
        xintDisplayHacchu = cfIIf(xdateEndDate_Hacchu_Edit = "", 1, 2)
        xintDisplayZaiko  = cfIIf(xdateEndDate_Zaiko_Edit  = "", 1, 2)
    End If
%>
<tr style="height:26px">
	<td class="<% cwStr(xFieldClass) %> cell_right" id="tdTenpoCd_<% cwStr(vIdx) %>" nowrap>
		<% cwStr(cfHtmlEncode(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_CD, vIdx))) %>
		<input type="hidden" id="lngKigyoCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_KIGYO_CD, vIdx)) %>" />
		<input type="hidden" id="lngGyotaiCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_CD, vIdx)) %>" />
		<input type="hidden" id="lngTenpoCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_CD, vIdx)) %>" />
		<input type="hidden" id="strKigyoShokuzaiCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_KIGYO_SHOKUZAI_CD, vIdx)) %>" />
		<input type="hidden" id="strGyoshaShokuzaiCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOSHA_SHOKUZAI_CD, vIdx)) %>" />
		<input type="hidden" id="dateEndDate_Shokuzai_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TREAT_END_DATE_SHOKUZAI, vIdx)) %>" />
		<input type="hidden" id="dateEndDate_TenpoShiire_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TREAT_END_DATE_SHIIRE, vIdx)) %>" />
		<input type="hidden" id="lngShokuzaiID_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_SYOKUZAI_ID, vIdx)) %>" />
		<input type="hidden" id="lngShiiresakiCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_SHIIRESAKI_CD, vIdx)) %>" />

        <% If aplngSiyoShokuzaiKubunValue = P_CON_SIYO_SHOKUZAI_KUBUN_GYOTAI Then %>
        <input type="hidden" id="rdoUseOnOff_<% cwStr(vIdx) %>_On" value="" />
        <% End If %>
        <input type="hidden" id="blnUseOnOffFlag_<% cwStr(vIdx) %>" value="<% cwStr(xblnUseOnOffFlag) %>" />
        <input type="hidden" id="blnUseOnOffFlag_JustBefore_<% cwStr(vIdx) %>" value="<% cwStr(xblnUseOnOffFlag_Edit) %>" />

		<input type="hidden" id="dateEndDate_Hacchu_<% cwStr(vIdx) %>" value="<% cwStr(xdateEndDate_Hacchu) %>" />
		<input type="hidden" id="dateEndDate_Hacchu_JustBefore_<% cwStr(vIdx) %>" class="dateEndDate_Hacchu" value="<% cwStr(xdateEndDate_Hacchu_Edit) %>" />
		<input type="hidden" id="dateEndDate_Hacchu_Edit_<% cwStr(vIdx) %>" class="dateEndDate_Hacchu" value="<% cwStr(xdateEndDate_Hacchu_Edit) %>" />
        <input type="hidden" id="dateEndDate_Hacchu_Gyotai_<% cwStr(vIdx) %>" value="<% cwStr(xdateEndDate_Hacchu_Gyotai) %>" />
		<input type="hidden" id="dateEndDate_Zaiko_<% cwStr(vIdx) %>" value="<% cwStr(xdateEndDate_Zaiko) %>" />
		<input type="hidden" id="dateEndDate_Zaiko_JustBefore_<% cwStr(vIdx) %>" class="dateEndDate_Zaiko" value="<% cwStr(xdateEndDate_Zaiko_Edit) %>" />
		<input type="hidden" id="dateEndDate_Zaiko_Edit_<% cwStr(vIdx) %>" class="dateEndDate_Zaiko" value="<% cwStr(xdateEndDate_Zaiko_Edit) %>" />
        <input type="hidden" id="dateEndDate_Zaiko_Gyotai_<% cwStr(vIdx) %>" value="<% cwStr(xdateEndDate_Zaiko_Gyotai) %>" />
        <input type="hidden" id="blnCanUseFlag_DateCheck_<% cwStr(vIdx) %>" value="<% cwStr(xblnCanUseFlag_DateCheck) %>">
	</td>
	<td class="<% cwStr(xFieldClass) %> cell_left" id="tdTenpoName_<% cwStr(vIdx) %>" nowrap>
		<% cwStr(cfHtmlEncode(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_NAME, vIdx))) %>
	</td>

    <% If aplngSiyoShokuzaiKubunValue <> P_CON_SIYO_SHOKUZAI_KUBUN_TENPO Then %>
    <td class="<% cwStr(xFieldClass) %> cell_center" id="tdGyotaiUseOnOff_<% cwStr(vIdx) %>" nowrap>
        <% cwStr(xstrCheckCanUse_Gyotai) %>
        <input type="hidden" id="blnUseOnOffFlag_Gyotai_<% cwStr(vIdx) %>" value="<% cwStr(xblnUseOnOffFlag_Gyotai) %>" />
    </td>
    <% End If %>

    <% If aplngSiyoShokuzaiKubunValue <> P_CON_SIYO_SHOKUZAI_KUBUN_GYOTAI Then %>
	    <td class="<% cwStr(xFieldClass) %> cell_center cell_nopadding use_on_off_cell" id="tdUseOnOff_<% cwStr(vIdx) %>" nowrap>
            <% If (apstrWkComType = CON_HONBU Or aplngSiyoShokuzaiKubunValue_Shiiresaki = P_CON_SIYO_SHOKUZAI_KUBUN_SIIRE_ON) Then %>
		        <label for="rdoUseOnOff_<% cwStr(vIdx) %>_On">
			        <input type="radio" name="rdoUseOnOff_<% cwStr(vIdx) %>"
				        id="rdoUseOnOff_<% cwStr(vIdx) %>_On" class="rdoUseOnOff_On"
				        value="1"
                        <% cwStr(xstrRadioEnableOrDisable) %>
                        onchange="asChangeNoUseOrUse_Tenpo(this, <% cwStr(vIdx) %>, false);"
                        <% cwStr(xstrCheckCanUse) %>
				        />使用可
		        </label>
		        <label for="rdoUseOnOff_<% cwStr(vIdx) %>_Off" style="margin-right:5px">
			        <input type="radio" name="rdoUseOnOff_<% cwStr(vIdx) %>"
				        id="rdoUseOnOff_<% cwStr(vIdx) %>_Off" class="rdoUseOnOff_Off"
				        value="0"
                        <% cwStr(xstrRadioEnableOrDisable) %>
                        onchange="asChangeNoUseOrUse_Tenpo(this, <% cwStr(vIdx) %>, true);"
                        <% cwStr(xstrCheckCanNotUse) %>
				        />使用不可
		        </label>
            <% Else %>
                <input type ="hidden" id="rdoUseOnOff_<% cwStr(vIdx) %>_On" name="rdoUseOnOff_<% cwStr(vIdx) %>" value="<% cwStr(cfIIf(xblnUseOnOffFlag_Edit = true, 0, 1)) %>"/>
            <% End If %>
        </td>
    <% End If %>
    <% If apblnEnabledZaiko And apstrWkComType = CON_HONBU Then %>
	<td class="<% cwStr(xFieldClass) %> cell_center" id="tdEndDate_HacchuZaiko_<% cwStr(vIdx) %>" nowrap>
        <% If aplngGyotaiEndSiyoKubunValue = P_CON_GYOTAIBASE_SEARCH_CAN_USE Then %>
		<table style="width:100%">
		<tr>
			<td class="cell_center" style="width:85px" nowrap>
				<img src="<% cwStr(P_CON_IMG_BUTTON_FINISH) %>" id="imgSettingEndDate_HacchuZaiko_Set_<% cwStr(vIdx) %>" name="imgSettingEndDate_HacchuZaiko_Set" class="img_button" alt="終了" title="終了"
				 onclick="asSettingBothEndDate(this, <% cwStr(vIdx) %>);" style="display:<% cwStr(cfIIf(xintDisplayHacchu = 1 Or xintDisplayZaiko = 1, "inline", "none")) %>"
				 />
			</td>
			<td class="cell_center" style="width:85px" nowrap>
				<img src="<% cwStr(P_CON_IMG_BUTTON_CLEAR) %>" id="imgSettingEndDate_HacchuZaiko_Clear_<% cwStr(vIdx) %>" name="imgSettingEndDate_HacchuZaiko_Clear" class="img_button" alt="クリア" title="クリア"
				 onclick="asSettingBothEndDate(this, <% cwStr(vIdx) %>);" style="display:<% cwStr(cfIIf(xintDisplayHacchu = 2 Or xintDisplayZaiko = 2, "inline", "none")) %>"
				 />
			</td>
		</tr>
		</table>
        <% End If %>
	</td>
	<% End If %>
    <% If aplngGyotaiEndSiyoKubunValue = P_CON_GYOTAIBASE_SEARCH_CAN_USE Then %>
    <td class="<% cwStr(xFieldClass) %> cell_center" id="tdEndDate_Hacchu_Gyotai_<% cwStr(vIdx) %>" nowrap>
        <span id="lblEndDate_Hacchu_Gyotai_<% cwStr(vIdx) %>" class="lblEndDate_Hacchu"><% cwStr(xdateEndDate_Hacchu_Gyotai) %></span>
    </td>
    <% End If %>
	<td class="<% cwStr(xFieldClass) %> cell_center <% cwStr(cfIIf(xblnModified_Hacchu, "cell_field_orange", "")) %> end_date_hacchu_cell" id="tdEndDate_Hacchu_<% cwStr(vIdx) %>" nowrap>
		<table style="width:100%">
		<tr>
			<td class="cell_center" style="width:85px" nowrap>
				<img src="<% cwStr(P_CON_IMG_BUTTON_FINISH) %>" id="imgSettingEndDate_Hacchu_Set_<% cwStr(vIdx) %>" name="imgSettingEndDate_Hacchu_Set" class="img_button" alt="終了" title="終了"
				 onclick="asSetEndDate(this, <% cwStr(vIdx) %>);" style="display:<% cwStr(cfIIf(xintDisplayHacchu = 1, "inline", "none")) %>"
				 />
				<img src="<% cwStr(P_CON_IMG_BUTTON_CLEAR) %>" id="imgSettingEndDate_Hacchu_Clear_<% cwStr(vIdx) %>" name="imgSettingEndDate_Hacchu_Clear" class="img_button" alt="クリア" title="クリア"
				 onclick="asClearEndDate(this, <% cwStr(vIdx) %>);" style="display:<% cwStr(cfIIf(xintDisplayHacchu = 2, "inline", "none")) %>"
				 />		
			</td>
			<td class="cell_center" style="width:85px" nowrap>
				<span id="lblEndDate_Hacchu_<% cwStr(vIdx) %>" class="lblEndDate_Hacchu"><% cwStr(xdateEndDate_Hacchu_Edit) %></span>
			</td>
		</tr>
		</table>
	</td>
    <% If apblnEnabledZaiko And apstrWkComType = CON_HONBU Then %>
    <% If aplngGyotaiEndSiyoKubunValue = P_CON_GYOTAIBASE_SEARCH_CAN_USE Then %>
    <td class="<% cwStr(xFieldClass) %> cell_center" id="tdEndDate_Zaiko_Gyotai_<% cwStr(vIdx) %>" nowrap>
        <% cwStr(xdateEndDate_Zaiko_Gyotai) %>
    </td>
    <% End If %>
	<td class="<% cwStr(xFieldClass) %> cell_center <% cwStr(cfIIf(xblnModified_Zaiko, "cell_field_orange", "")) %> end_date_zaiko_cell" id="tdEndDate_Zaiko_<% cwStr(vIdx) %>" nowrap>
		<table style="width:100%">
		<tr>
			<td class="cell_center" style="width:85px" nowrap>
				<img src="<% cwStr(P_CON_IMG_BUTTON_FINISH) %>" id="imgSettingEndDate_Zaiko_Set_<% cwStr(vIdx) %>" name="imgSettingEndDate_Zaiko_Set" class="img_button" alt="終了" title="終了"
				 onclick="asSetEndDate(this, <% cwStr(vIdx) %>);" style="display:<% cwStr(cfIIf(xintDisplayZaiko = 1, "inline", "none")) %>"
				 />
				<img src="<% cwStr(P_CON_IMG_BUTTON_CLEAR) %>" id="imgSettingEndDate_Zaiko_Clear_<% cwStr(vIdx) %>" name="imgSettingEndDate_Zaiko_Clear" class="img_button" alt="クリア" title="クリア"
				 onclick="asClearEndDate(this, <% cwStr(vIdx) %>);" style="display:<% cwStr(cfIIf(xintDisplayZaiko = 2, "inline", "none")) %>"
				 />
			</td>
			<td class="cell_center" style="width:85px" nowrap>
				<span id="lblEndDate_Zaiko_<% cwStr(vIdx) %>" class="lblEndDate_Zaiko"><% cwStr(xdateEndDate_Zaiko_Edit) %></span>
			</td>
		</tr>
		</table>
	</td>
    <% End If %>
    <% If apstrWkComType = CON_SIIRE Then %>
    <td class="<% cwStr(xFieldClass) %> cell_center" nowrap id="tdEndDate_Kigyo_Shokuzai_<% cwStr(vIdx) %>">
        <span id="lblEndDate_Kigyo_Shokuzai_<% cwStr(vIdx) %>">
		<% cwStr(afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_KIGYO_SHOKUZAI_END_DATE, vIdx))) %>
        </span>
	</td>
    <% End If %>
	<td class="<% cwStr(xFieldClass) %> cell_center end_date_shokuzai_cell" id="tdEndDate_Shokuzai_<% cwStr(vIdx) %>" nowrap>
        <span id="lblEndDate_Shokuzai_<% cwStr(vIdx) %>">
		<% cwStr(afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TREAT_END_DATE_SHOKUZAI, vIdx))) %>
        </span>
	</td>
	<td class="<% cwStr(xFieldClass) %> cell_center cell_nopadding" id="tdEndDate_Shiiresaki_<% cwStr(vIdx) %>" nowrap>
        <span id="lblEndDate_Shiire_<% cwStr(vIdx) %>">
		<% cwStr(afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TREAT_END_DATE_SHIIRE, vIdx))) %>
        </span>
	</td>
    <% If apstrWkComType = CON_HONBU Then %>
	<td class="<% cwStr(xFieldClass) %> cell_left" id="tdShiiresaki_<% cwStr(vIdx) %>" nowrap>
		<% cwStr(afGetShiiresakiDisplayName(vIdx)) %>
	</td>
    <% End If %>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader_Gyotai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader_Gyotai()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する（業態ベース）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'*              : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
    Dim xlngColSpanSize

    xlngColSpanSize = 5

    '発注日（業態）の表示有無
    If aplngGyotaiEndSiyoKubunValue = P_CON_GYOTAIBASE_SEARCH_CANNOT_USE Then
        xlngColspanSize = xlngColspanSize - 1
    End If

    '在庫日（業態）の表示有無
    If aplngGyotaiEndSiyoKubunValue = P_CON_GYOTAIBASE_SEARCH_CANNOT_USE Or _
       Not(apblnEnabledZaiko) Or _
       apstrWkComType = CON_SIIRE Then
        xlngColspanSize = xlngColspanSize - 2   '両設定も不要になるのでマイナス２
    End If


%>

    <tr>
        <% If aplngGyotaiNoUseOnOff = P_CON_GYOTAI_NOUSE_ON Then %>
        <td class="cell_center" rowspan="2" style="width:15px" nowrap></td>
        <% End If %>
	    <td class="cell_header2 cell_center" rowspan="2" style="width:70px" nowrap>食材コード</td>
	    <td class="cell_header2 cell_center" rowspan="2" style="width:150px" nowrap>食材名</td>
        <% If aplngSiyoShokuzaiKubunValue <> P_CON_SIYO_SHOKUZAI_KUBUN_TENPO Then %>
	    <td class="cell_header2 cell_center" rowspan="2" style="width:170px" nowrap>
            <table style="width:100%">
		    <tr>
			    <td class="cell_center" style="height:28px" nowrap>
				    <span style="color:white">
					    使用選択設定
				    </span>
			    </td>
		    </tr>
            <%
            If aplngSiyoShokuzaiKubunValue <> P_CON_SIYO_SHOKUZAI_KUBUN_TENPO And (apstrWkComType = CON_HONBU Or aplngSiyoShokuzaiKubunValue_Shiiresaki = P_CON_SIYO_SHOKUZAI_KUBUN_SIIRE_ON) Then
                Call asCreateHtml_HeaderButton_UseOnOff(True)
            End If
            %>
		    </table>
	    </td>
        <% End If %>
        <td class="cell_header2 cell_center" colspan="<% cwStr(xlngColSpanSize) %>" nowrap>取扱終了日設定（実績があるものはこちらで設定します）</td>
    </tr>
    <tr>
        <% If apblnEnabledZaiko And apstrWkComType = CON_HONBU And aplngGyotaiEndSiyoKubunValue = P_CON_GYOTAIBASE_SEARCH_CAN_USE Then %>
	    <td class="cell_header2 cell_header_color_child cell_center cell_nopadding" style="width:200px" nowrap>
		    <table style="width:100%">
		    <tr>
			    <td class="cell_center" nowrap>
				    <span style="color:white">
					    発注仕入・在庫棚卸 両設定
				    </span>
			    </td>
		    </tr>
            <%
            Call asCreateHtml_HeaderButton_BothEndDate()
            %>
		    </table>
	    </td>
        <% End If %>

        <% If aplngGyotaiEndSiyoKubunValue = P_CON_GYOTAIBASE_SEARCH_CAN_USE Then %>
	    <td class="cell_header2 cell_header_color_child cell_center cell_nopadding" style="width:200px" nowrap>
		    <table style="width:100%">
		    <tr>
			    <td class="cell_center" nowrap>
				    <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TMFK00_EndDate_Hacchu_Shiire')" style="color:white">
					    発注・仕入
				    </span>
			    </td>
		    </tr>
            <%
            Call asCreateHtml_HeaderButton_HacchuEndDate()
            %>
		    </table>
	    </td>
        <% End If %>

        <% If apblnEnabledZaiko And apstrWkComType = CON_HONBU And aplngGyotaiEndSiyoKubunValue = P_CON_GYOTAIBASE_SEARCH_CAN_USE Then %>
	    <td class="cell_header2 cell_header_color_child cell_center cell_nopadding" style="width:200px" nowrap>
		    <table style="width:100%">
		    <tr>
			    <td class="cell_center" nowrap>
				    <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TMFK00_EndDate_Zaiko_Tanaoroshi')" style="color:white">
					    在庫・棚卸
				    </span>
			    </td>
		    </tr>
            <%
            Call asCreateHtml_HeaderButton_ZaikoEndDate()
            %>
		    </table>
	    </td>
        <% End If %>

        <td class="cell_header2 cell_header_color_child cell_center cell_nopadding" style="width:85px" nowrap>
			<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TMFK00_EndDate_Zaiko_Tanaoroshi')" style="color:white">
				店舗別詳細
			</span>
        </td>
	    <% If apstrWkComType = CON_SIIRE Then %>
        <td class="cell_header2 cell_header_color_child cell_center cell_nopadding" style="width:150px" nowrap>
		    <table style="width:100%">
		    <tr>
			    <td class="cell_center" nowrap>
				    <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TMFK00_EndDate_Shokuzai')" style="color:white">
					    食材の取扱終了日
				    </span>
			    </td>
		    </tr>
		    </table>
	    </td>
        <% End If %>
	    <td class="cell_header2 cell_header_color_child cell_center cell_nopadding" style="width:150px" nowrap>
		    <table style="width:100%">
		    <tr>
			    <td class="cell_center" nowrap>
				    <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TMFK00_EndDate_Shokuzai')" style="color:white">
					    <% cwStr(cfIIf(apstrWkComType = CON_HONBU, "食材の取扱終了日", "食材の取扱終了日（未承認）")) %>
				    </span>
			    </td>
		    </tr>
		    </table>
	    </td>
    </tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableField_Gyotai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField_Gyotai()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する(業態ベース)
'*  引数        : なし
'*  備考        : TMF430よりロジック流用
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
    Dim xIdx
    Dim xGyotaiIdx

    If apMeisaiDBResult.RecordCnt > 0 Then
        xGyotaiIdx = 0
	    For xIdx = 0 To apMeisaiDBResult.RecordCnt - 1
            If (aplngOutputCondition = P_CON_OUTPUT_CONDITION_OB_AND_SHOKUZAI Or apintSortOrder = P_CON_SORT_OB_PRIORITY) And xIdx = 0 Then
                'OB指定でページ単位の表示１行目が「店舗」の場合は、OBのレコードを補完出力
    		    Call asCreateHtml_MeisaiSearch_TableField_Gyotai_OBLabelWithGyotai(xIdx)
            End If
    	    Call asCreateHtml_MeisaiSearch_TableField_Gyotai_Gyotai(xIdx)

	    Next
    End If
End Sub


Sub asCreateHtml_MeisaiSearch_TableField_Gyotai_OBLabelWithGyotai(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField_Gyotai_OBLabelWithGyotai()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する（業態ベースのOB部分）
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'*              : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************

    Dim xlngColSpanSize
    Dim xlngOBCd
    Dim xstrOBName

    xlngColSpanSize = 8

    '使用選択設定を使わない場合
    If aplngSiyoShokuzaiKubunValue = P_CON_SIYO_SHOKUZAI_KUBUN_TENPO Then
        xlngColSpanSize = xlngColSpanSize - 1
    End If

    '発注日（業態）を使わない場合
    If aplngGyotaiEndSiyoKubunValue = P_CON_GYOTAIBASE_SEARCH_CANNOT_USE Then
        xlngColSpanSize = xlngColSpanSize - 1
    End If

    '在庫日（業態）を使わない場合
    If aplngGyotaiEndSiyoKubunValue = P_CON_GYOTAIBASE_SEARCH_CANNOT_USE Or _
       Not(apblnEnabledZaiko) Or _
       apstrWkComType = CON_SIIRE Then
        xlngColSpanSize = xlngColSpanSize - 2   '両設定も不要になるのでマイナス２
    End If

    xlngOBCd   = apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_HACCHU_BUNRUI_CD, vIdx)
    xstrOBName = apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_HACCHU_BUNRUI_NAME, vIdx)
    
%>
<tr style="height:26px">
    <% If aplngGyotaiNoUseOnOff = P_CON_GYOTAI_NOUSE_ON Then %>
    <td></td>
    <% End If %>
	<td class="cell_break_level1 cell_left" nowrap colspan="<% cwStr(xlngColSpanSize) %>" id="tdOneLineAll_<% cwStr(vIdx) %>">
		<% cwStr(cfHtmlEncode(cStr(xlngOBCd) & "：" & xstrOBName)) %>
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
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'*              : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************

	Dim xdateEndDate_Hacchu
	Dim xdateEndDate_Hacchu_Edit
	Dim xdateEndDate_Zaiko
	Dim xdateEndDate_Zaiko_Edit
	Dim xblnModified_Hacchu
	Dim xblnModified_Zaiko
	Dim xFieldClass
    Dim xblnUseOnOffFlag
    Dim xblnUseOnOffFlag_Edit
    Dim xstrCheckCanUse
    Dim xstrCheckCanNotUse
    Dim xstrCellGray
    Dim xstrFunctionName
    Dim xblnGyotaiNoEdit
    Dim xintDisplayHacchu   '取扱終了日（発注・仕入）  0:非表示  1:終了  2:クリア
    Dim xintDisplayZaiko    '取扱終了日（在庫・棚卸）  0:非表示  1:終了  2:クリア
    Dim xblnCanUseFlag_DateCheck    '日付チェックによる使用可否フラグ
    Dim xstrRadioEnableOrDisable    '使用可否選択の有効/無効

    xblnUseOnOffFlag       = apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_NO_USE_FLAG      , vIdx)
    xblnUseOnOffFlag_Edit  = apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_NO_USE_FLAG_EDIT , vIdx)

    '実績あり かつ 使用可 が選択されているラジオボタンは非活性とする
    If apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_USE_DATA_EXISTS_FLAG, vIdx) And Not xblnUseOnOffFlag_Edit Then
        xstrRadioEnableOrDisable = "disabled "
    Else
        xstrRadioEnableOrDisable = ""
    End If

    '「NOUSE」がTRUE（使用不可フラグがON）なので、使用不可にチェック
    If xblnUseOnOffFlag_Edit Then
        xstrCheckCanUse    = ""
        xstrCheckCanNotUse = "checked"
        xstrCellGray       = "cell_field_gray"
    Else
        xstrCheckCanUse    = "checked"
        xstrCheckCanNotUse = ""
        xstrCellGray       = ""
    End If

	xdateEndDate_Hacchu		 = afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_END_DATE_HACCHU, vIdx))
	xdateEndDate_Hacchu_Edit = afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_END_DATE_HACCHU_EDIT, vIdx))
	xdateEndDate_Zaiko		 = afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_END_DATE_ZAIKO, vIdx))
	xdateEndDate_Zaiko_Edit	 = afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_END_DATE_ZAIKO_EDIT, vIdx))
	xblnModified_Hacchu		 = (xdateEndDate_Hacchu <> xdateEndDate_Hacchu_Edit)
	xblnModified_Zaiko		 = (xdateEndDate_Zaiko <> xdateEndDate_Zaiko_Edit)

    '取扱終了日（発注・仕入）、取扱終了日（在庫・棚卸）が両方設定されている かつ ともに昨日以前の日付の場合、使用不可
    If (xdateEndDate_Hacchu_Edit <> "" And xdateEndDate_Zaiko_Edit <> "" _
       And xdateEndDate_Hacchu_Edit < apdateSystemDate And xdateEndDate_Zaiko_Edit < apdateSystemDate) Then
        xstrCellGray             = "cell_field_gray"
        xblnCanUseFlag_DateCheck = "false"
    Else
        xblnCanUseFlag_DateCheck = "true"
    End If

	xFieldClass = "cell_field " & xstrCellGray & " cell_left" 
    
    If apstrWkComType = CON_HONBU Then
        xstrFunctionName = "asOpenNewWindowKigyo"
    Else
        xstrFunctionName = "asOpenNewWindowGyosha"
    End If
    xblnGyotaiNoEdit = cBool(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_NOEDIT, vIdx))

    '取扱終了日設定ボタンの表示区分
    If xblnUseOnOffFlag_Edit = True Then
        xintDisplayHacchu = 0
        xintDisplayZaiko  = 0
    Else
        xintDisplayHacchu = cfIIf(xdateEndDate_Hacchu_Edit = "", 1, 2)
        xintDisplayZaiko  = cfIIf(xdateEndDate_Zaiko_Edit  = "", 1, 2)
    End If
%>
<tr style="height:26px">
    <% If aplngGyotaiNoUseOnOff = P_CON_GYOTAI_NOUSE_ON Then %>
    <td><label class="lbl_highlight_red"><% cwStr(cfIIf(xblnGyotaiNoEdit, "※", "")) %></label></td>
    <% End If %>
	<td class="<% cwStr(xFieldClass) %> cell_left" id="tdKigyoShokuzaiCd_<% cwStr(vIdx) %>">
		<a href="#" onclick="<% cwStr(xstrFunctionName) %>(<% cwStr(vIdx) %>);">
		<% cwStr(cfHtmlEncode(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_KIGYO_SHOKUZAI_CD, vIdx))) %>
        </a>
		<input type="hidden" id="lngKigyoCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_KIGYO_CD, vIdx)) %>" />
		<input type="hidden" id="lngGyotaiCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_CD, vIdx)) %>" />
		<input type="hidden" id="lngTenpoCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_CD, vIdx)) %>" />
		<input type="hidden" id="strKigyoShokuzaiCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_KIGYO_SHOKUZAI_CD, vIdx)) %>" />
		<input type="hidden" id="strGyoshaShokuzaiCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOSHA_SHOKUZAI_CD, vIdx)) %>" />
		<input type="hidden" id="dateEndDate_Shokuzai_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TREAT_END_DATE_SHOKUZAI, vIdx)) %>" />
		<input type="hidden" id="dateEndDate_TenpoShiire_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TREAT_END_DATE_SHIIRE, vIdx)) %>" />
		<input type="hidden" id="lngShokuzaiID_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_SYOKUZAI_ID, vIdx)) %>" />
		<input type="hidden" id="lngShiiresakiCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_SHIIRESAKI_CD, vIdx)) %>" />

        <input type="hidden" id="blnUseOnOffFlag_<% cwStr(vIdx) %>" value="<% cwStr(xblnUseOnOffFlag) %>" />
        <input type="hidden" id="blnUseOnOffFlag_JustBefore_<% cwStr(vIdx) %>" value="<% cwStr(xblnUseOnOffFlag_Edit) %>" />

		<input type="hidden" id="dateEndDate_Hacchu_<% cwStr(vIdx) %>" value="<% cwStr(xdateEndDate_Hacchu) %>" />
		<input type="hidden" id="dateEndDate_Hacchu_JustBefore_<% cwStr(vIdx) %>" class="dateEndDate_Hacchu" value="<% cwStr(xdateEndDate_Hacchu_Edit) %>" />
		<input type="hidden" id="dateEndDate_Hacchu_Edit_<% cwStr(vIdx) %>" class="dateEndDate_Hacchu" value="<% cwStr(xdateEndDate_Hacchu_Edit) %>" />
		<input type="hidden" id="dateEndDate_Zaiko_<% cwStr(vIdx) %>" value="<% cwStr(xdateEndDate_Zaiko) %>" />
		<input type="hidden" id="dateEndDate_Zaiko_JustBefore_<% cwStr(vIdx) %>" class="dateEndDate_Zaiko" value="<% cwStr(xdateEndDate_Zaiko_Edit) %>" />
		<input type="hidden" id="dateEndDate_Zaiko_Edit_<% cwStr(vIdx) %>" class="dateEndDate_Zaiko" value="<% cwStr(xdateEndDate_Zaiko_Edit) %>" />
        <input type="hidden" id="blnCanUseFlag_DateCheck_<% cwStr(vIdx) %>" value="<% cwStr(xblnCanUseFlag_DateCheck) %>">

        <% If aplngSiyoShokuzaiKubunValue = P_CON_SIYO_SHOKUZAI_KUBUN_TENPO Then %>
            <input type ="hidden" id="rdoUseOnOff_<% cwStr(vIdx) %>_On" name="rdoUseOnOff_<% cwStr(vIdx) %>" value="<% cwStr(cfIIf(xblnUseOnOffFlag_Edit = true, 1, 0)) %>"/>
        <% End If %>

	</td>
	<td class="<% cwStr(xFieldClass) %> cell_left" id="tdKigyoShokuzaiName_<% cwStr(vIdx) %>">
		<a href="#" onclick="<% cwStr(xstrFunctionName) %>(<% cwStr(vIdx) %>);">
        <% cwStr(cfHtmlEncode(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_SYOKUZAI_NAME, vIdx))) %>
        </a>
	</td>

    <% If aplngSiyoShokuzaiKubunValue <> P_CON_SIYO_SHOKUZAI_KUBUN_TENPO Then %>
	    <td class="<% cwStr(xFieldClass) %> cell_center cell_nopadding use_on_off_cell" nowrap id="tdUseOnOff_<% cwStr(vIdx) %>">
            <% If (apstrWkComType = CON_HONBU Or aplngSiyoShokuzaiKubunValue_Shiiresaki = P_CON_SIYO_SHOKUZAI_KUBUN_SIIRE_ON) Then %>
		        <label for="rdoUseOnOff_<% cwStr(vIdx) %>_On">
			        <input type="radio" name="rdoUseOnOff_<% cwStr(vIdx) %>"
				        id="rdoUseOnOff_<% cwStr(vIdx) %>_On" class="rdoUseOnOff_On"
				        value="1"
                        <% cwStr(xstrRadioEnableOrDisable) %>
				        <% cwStr(xstrCheckCanUse) %>
                        onchange="asChangeNoUseOrUse_Gyotai(this, <% cwStr(vIdx) %>, false);"
				        />使用可
		        </label>
		        <label for="rdoUseOnOff_<% cwStr(vIdx) %>_Off">
			        <input type="radio" name="rdoUseOnOff_<% cwStr(vIdx) %>"
				        id="rdoUseOnOff_<% cwStr(vIdx) %>_Off" class="rdoUseOnOff_Off"
				        value="0"
                        <% cwStr(xstrRadioEnableOrDisable) %>
				        <% cwStr(xstrCheckCanNotUse) %>
                        onchange="asChangeNoUseOrUse_Gyotai(this, <% cwStr(vIdx) %>, true);"
				        />使用不可
		        </label>
            <% Else %>
                <input type ="hidden" id="rdoUseOnOff_<% cwStr(vIdx) %>_On" name="rdoUseOnOff_<% cwStr(vIdx) %>" value="<% cwStr(cfIIf(xblnUseOnOffFlag_Edit = true, 0, 1)) %>"/>
            <% End If %>
        </td>
    <% End If %>
    <% If apblnEnabledZaiko And apstrWkComType = CON_HONBU And aplngGyotaiEndSiyoKubunValue = P_CON_GYOTAIBASE_SEARCH_CAN_USE Then %>
	<td class="<% cwStr(xFieldClass) %> cell_center" id="tdEndDate_HacchuZaiko_<% cwStr(vIdx) %>" nowrap>
		<table style="width:100%">
		<tr>
			<td class="cell_center" style="width:85px" nowrap>
				<img src="<% cwStr(P_CON_IMG_BUTTON_FINISH) %>" id="imgSettingEndDate_HacchuZaiko_Set_<% cwStr(vIdx) %>" name="imgSettingEndDate_HacchuZaiko_Set" class="img_button" alt="終了" title="終了"
				 onclick="asSettingBothEndDate(this, <% cwStr(vIdx) %>);" style="display:<% cwStr(cfIIf(xintDisplayHacchu = 1 Or xintDisplayZaiko = 1, "inline", "none")) %>"
				 />
			</td>
			<td class="cell_center" style="width:85px" nowrap>
				<img src="<% cwStr(P_CON_IMG_BUTTON_CLEAR) %>" id="imgSettingEndDate_HacchuZaiko_Clear_<% cwStr(vIdx) %>" name="imgSettingEndDate_HacchuZaiko_Clear" class="img_button" alt="クリア" title="クリア"
				 onclick="asSettingBothEndDate(this, <% cwStr(vIdx) %>);" style="display:<% cwStr(cfIIf(xintDisplayHacchu = 2 Or xintDisplayZaiko = 2, "inline", "none")) %>"
				 />
			</td>
		</tr>
		</table>
	</td>
	<% End If %>
    <% If aplngGyotaiEndSiyoKubunValue = P_CON_GYOTAIBASE_SEARCH_CAN_USE Then %>
	<td class="<% cwStr(xFieldClass) %> cell_center <% cwStr(cfIIf(xblnModified_Hacchu, "cell_field_orange", "")) %> end_date_hacchu_cell" id="tdEndDate_Hacchu_<% cwStr(vIdx) %>" nowrap>
		<table style="width:100%">
		<tr>
			<td class="cell_center" style="width:85px" nowrap>
            <% If xblnGyotaiNoEdit = False Then %>
				<img src="<% cwStr(P_CON_IMG_BUTTON_FINISH) %>" id="imgSettingEndDate_Hacchu_Set_<% cwStr(vIdx) %>" name="imgSettingEndDate_Hacchu_Set" class="img_button" alt="設定" title="設定"
				 onclick="asSetEndDate(this, <% cwStr(vIdx) %>);" style="display:<% cwStr(cfIIf(xintDisplayHacchu = 1, "inline", "none")) %>"
				 />
				<img src="<% cwStr(P_CON_IMG_BUTTON_CLEAR) %>" id="imgSettingEndDate_Hacchu_Clear_<% cwStr(vIdx) %>" name="imgSettingEndDate_Hacchu_Clear" class="img_button" alt="クリア" title="クリア"
				 onclick="asClearEndDate(this, <% cwStr(vIdx) %>);" style="display:<% cwStr(cfIIf(xintDisplayHacchu = 2, "inline", "none")) %>"
				 />		
            <% End If %>
			</td>
			<td class="cell_center" style="width:85px" nowrap>
				<span id="lblEndDate_Hacchu_<% cwStr(vIdx) %>" class="lblEndDate_Hacchu"><% cwStr(xdateEndDate_Hacchu_Edit) %></span>
			</td>
		</tr>
		</table>
	</td>
    <% End If %>
	<% If apblnEnabledZaiko And apstrWkComType = CON_HONBU And aplngGyotaiEndSiyoKubunValue = P_CON_GYOTAIBASE_SEARCH_CAN_USE Then %>
	<td class="<% cwStr(xFieldClass) %> cell_center <% cwStr(cfIIf(xblnModified_Zaiko, "cell_field_orange", "")) %> end_date_zaiko_cell" id="tdEndDate_Zaiko_<% cwStr(vIdx) %>" nowrap>
		<table style="width:100%">
		<tr>
			<td class="cell_center" style="width:85px" nowrap>
				<img src="<% cwStr(P_CON_IMG_BUTTON_FINISH) %>" id="imgSettingEndDate_Zaiko_Set_<% cwStr(vIdx) %>" name="imgSettingEndDate_Zaiko_Set" class="img_button" alt="設定" title="設定"
				 onclick="asSetEndDate(this, <% cwStr(vIdx) %>);" style="display:<% cwStr(cfIIf(xintDisplayZaiko = 1, "inline", "none")) %>"
				 />
				<img src="<% cwStr(P_CON_IMG_BUTTON_CLEAR) %>" id="imgSettingEndDate_Zaiko_Clear_<% cwStr(vIdx) %>" name="imgSettingEndDate_Zaiko_Clear" class="img_button" alt="クリア" title="クリア"
				 onclick="asClearEndDate(this, <% cwStr(vIdx) %>);" style="display:<% cwStr(cfIIf(xintDisplayZaiko = 2, "inline", "none")) %>"
				 />
			</td>
			<td class="cell_center" style="width:85px" nowrap>
				<span id="lblEndDate_Zaiko_<% cwStr(vIdx) %>" class="lblEndDate_Zaiko"><% cwStr(xdateEndDate_Zaiko_Edit) %></span>
			</td>
		</tr>
		</table>
	</td>
	<% End If %>
	<td class="<% cwStr(xFieldClass) %> cell_center" nowrap id="tdDetail_<% cwStr(vIdx) %>">
		<a href="#" onclick="asOpenPopupConfirmLayer(<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_KIGYO_CD, vIdx)) %>, <% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_CD, vIdx)) %>, '<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_KIGYO_SHOKUZAI_CD, vIdx)) %>');">詳細表示</a>
	</td>
    <% If apstrWkComType = CON_SIIRE Then %>
    <td class="<% cwStr(xFieldClass) %> cell_center" nowrap id="tdEndDate_Kigyo_Shokuzai_<% cwStr(vIdx) %>">
        <span id="lblEndDate_Kigyo_Shokuzai_<% cwStr(vIdx) %>">
		<% cwStr(afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_KIGYO_SHOKUZAI_END_DATE, vIdx))) %>
        </span>
	</td>
    <% End If %>
	<td class="<% cwStr(xFieldClass) %> cell_center end_date_shokuzai_cell" nowrap id="tdEndDate_Shokuzai_<% cwStr(vIdx) %>">
        <span id="lblEndDate_Shokuzai_<% cwStr(vIdx) %>">
		<% cwStr(afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TREAT_END_DATE_SHOKUZAI, vIdx))) %>
        </span>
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
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'*              : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
    Dim xlngColSpanSize
    Dim xlngColSpanSize_UseSelect
    Dim xlngRowSpanSize_UseSelect

    If apstrWkComType = CON_HONBU Then
        xlngColSpanSize = 7
    Else
        xlngColSpanSize = 8
    End If

    '発注日（業態）を使わない場合
    If aplngGyotaiEndSiyoKubunValue = P_CON_GYOTAIBASE_SEARCH_CANNOT_USE Then
        xlngColSpanSize = xlngColSpanSize - 1
    End If

    '発注日（店舗）は必須

    '在庫日（業態）を使わない場合
    If aplngGyotaiEndSiyoKubunValue = P_CON_GYOTAIBASE_SEARCH_CANNOT_USE Or _
       Not(apblnEnabledZaiko) Or _
       apstrWkComType = CON_SIIRE Then
        xlngColSpanSize = xlngColSpanSize - 1
    End If

    '在庫日（店舗）を使わない場合
    If Not(apblnEnabledZaiko) Or _
       apstrWkComType = CON_SIIRE Then
        xlngColSpanSize = xlngColSpanSize - 2   '両設定も不要になるのでマイナス２
    End If

    If aplngSiyoShokuzaiKubunValue = P_CON_SIYO_SHOKUZAI_KUBUN_HYBRID Then
        xlngColspanSize_UseSelect = 2
        xlngRowspanSize_UseSelect = 1
    Else
        xlngColspanSize_UseSelect = 1
        xlngRowspanSize_UseSelect = 2
    End If

%>

    <tr>
	    <td class="cell_header2 cell_center" rowspan="2" style="width:70px" nowrap>食材コード</td>
	    <td class="cell_header2 cell_center" rowspan="2" style="width:150px" nowrap>食材名</td>
	    <td class="cell_header2 cell_center" colspan="<% cwStr(xlngColspanSize_UseSelect) %>" rowspan="<% cwStr(xlngRowspanSize_UseSelect) %>" style="width:170px;" nowrap>
            <table style="width:100%;">
                <tr>
                    <td class="cell_center" style="height:28px" nowrap>
                        <span style="color:white">
                            使用選択設定
                        </span>
                    </td>
                </tr>
            <%
            If aplngSiyoShokuzaiKubunValue = P_CON_SIYO_SHOKUZAI_KUBUN_TENPO And (apstrWkComType = CON_HONBU Or aplngSiyoShokuzaiKubunValue_Shiiresaki = P_CON_SIYO_SHOKUZAI_KUBUN_SIIRE_ON) Then
                Call asCreateHtml_HeaderButton_UseOnOff(True)
            End If
            %>
            </table>
	    </td>
        <td class="cell_header2 cell_center" colspan="<% cwStr(xlngColSpanSize) %>" nowrap>取扱終了日設定（実績があるものはこちらで設定します）</td>
        <% If apstrWkComType = CON_HONBU Then  %>	
	    <td class="cell_header2 cell_center" rowspan="2" style="width:150px" nowrap>仕入先</td>
        <% End If %>	
    </tr>
    <tr>

        <% If aplngSiyoShokuzaiKubunValue = P_CON_SIYO_SHOKUZAI_KUBUN_HYBRID Then %>
        <td class="cell_header2 cell_header_color_child cell_center" nowrap>業態使用可否情報</td>
        <td class="cell_header2 cell_header_color_child cell_center" style="width:150px" nowrap>
            <table style="width:100%">
		    <tr>
			    <td class="cell_center" nowrap>
				    <span style="color:white">
					    店舗使用可否選択
				    </span>
			    </td>
		    </tr>
            <%
            If apstrWkComType = CON_HONBU Or aplngSiyoShokuzaiKubunValue_Shiiresaki = P_CON_SIYO_SHOKUZAI_KUBUN_SIIRE_ON Then
                Call asCreateHtml_HeaderButton_UseOnOff(False)
            End If
            %>
		    </table>
        </td>
        <% End If %>

        <% If apblnEnabledZaiko And apstrWkComType = CON_HONBU Then  %>	
	    <td class="cell_header2 cell_header_color_child cell_center cell_nopadding" style="width:200px" nowrap>
		    <table style="width:100%">
		    <tr>
			    <td class="cell_center" nowrap>
				    <span style="color:white">
					    発注仕入・在庫棚卸 両設定
				    </span>
			    </td>
		    </tr>
            <%
            Call asCreateHtml_HeaderButton_BothEndDate()
            %>
		    </table>
	    </td>
        <% End If %>

        <% If aplngGyotaiEndSiyoKubunValue = P_CON_GYOTAIBASE_SEARCH_CAN_USE Then %>
        <td class="cell_header2 cell_header_color_child cell_center" style="width:100px" nowrap>発注・仕入（業態）</td>
        <% End If %>
	    <td class="cell_header2 cell_header_color_child cell_center cell_nopadding" style="width:200px" nowrap>
		    <table style="width:100%">
		    <tr>
			    <td class="cell_center" nowrap>
				    <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TMFK00_EndDate_Hacchu_Shiire')" style="color:white">
					    発注・仕入（店舗）
				    </span>
			    </td>
		    </tr>
            <%
            Call asCreateHtml_HeaderButton_HacchuEndDate()
            %>
		    </table>
	    </td>

        <% If apblnEnabledZaiko And apstrWkComType = CON_HONBU Then  %>	
        <% If aplngGyotaiEndSiyoKubunValue = P_CON_GYOTAIBASE_SEARCH_CAN_USE Then %>
        <td class="cell_header2 cell_header_color_child cell_center" style="width:100px" nowrap>在庫・棚卸（業態）</td>
        <% End If %>
	    <td class="cell_header2 cell_header_color_child cell_center cell_nopadding" style="width:200px" nowrap>
		    <table style="width:100%">
		    <tr>
			    <td class="cell_center" nowrap>
				    <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TMFK00_EndDate_Zaiko_Tanaoroshi')" style="color:white">
					    在庫・棚卸（店舗）
				    </span>
			    </td>
		    </tr>
            <%
            Call asCreateHtml_HeaderButton_ZaikoEndDate()
            %>
		    </table>
	    </td>
        <% End If %>
        <% If apstrWkComType = CON_SIIRE Then %>
        <td class="cell_header2 cell_header_color_child cell_center cell_nopadding" style="width:150px" nowrap>
		    <table style="width:100%">
		    <tr>
			    <td class="cell_center" nowrap>
				    <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TMFK00_EndDate_Shokuzai')" style="color:white">
					    食材の取扱終了日
				    </span>
			    </td>
		    </tr>
		    </table>
	    </td>
        <% End If %>
	    <td class="cell_header2 cell_header_color_child cell_center cell_nopadding" style="width:150px" nowrap>
		    <table style="width:100%">
		    <tr>
			    <td class="cell_center" nowrap>
				    <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TMFK00_EndDate_Shokuzai')" style="color:white">
					    <% cwStr(cfIIf(apstrWkComType = CON_HONBU, "食材の取扱終了日", "食材の取扱終了日（未承認）")) %>
				    </span>
			    </td>
		    </tr>
		    </table>
	    </td>
        <% If apstrWkComType = CON_HONBU Then  %>	
	    <td class="cell_header2 cell_header_color_child cell_center cell_nopadding" style="width:150px" nowrap>
		    <table style="width:100%">
		    <tr>
			    <td class="cell_center" nowrap>
				    <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TMFK00_EndDate_Shokuzai')" style="color:white">
					    仕入先との取引終了日
				    </span>
			    </td>
		    </tr>
		    </table>
	    </td>
        <% ElseIf apstrWkComType = CON_SIIRE Then  %>	
	    <td class="cell_header2 cell_header_color_child cell_center cell_nopadding" style="width:150px" nowrap>
		    <table style="width:100%">
		    <tr>
			    <td class="cell_center" nowrap>
				    <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TMFK00_EndDate_Shokuzai')" style="color:white">
					    店舗との取引終了日
				    </span>
			    </td>
		    </tr>
		    </table>
	    </td>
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
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
    Dim xIdx
    Dim xTenpoIdx

    If apMeisaiDBResult.RecordCnt > 0 Then
        xTenpoIdx = 0
	    For xIdx = 0 To apMeisaiDBResult.RecordCnt - 1
            If (aplngOutputCondition = P_CON_OUTPUT_CONDITION_OB_AND_SHOKUZAI Or apintSortOrder = P_CON_SORT_OB_PRIORITY) And xIdx = 0 Then
                'OB指定でページ単位の表示１行目が「店舗」の場合は、OBのレコードを補完出力
    		    Call asCreateHtml_MeisaiSearch_TableField_Tenpo_OBLabelWithTenpo(xIdx)
            End If
    	    Call asCreateHtml_MeisaiSearch_TableField_Tenpo_Tenpo(xIdx)

	    Next
    End If
End Sub


Sub asCreateHtml_MeisaiSearch_TableField_Tenpo_OBLabelWithTenpo(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField_Tenpo_OBLabelWithTenpo()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する（店舗ベースのOB部分）
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'*              : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************

    Dim xlngColSpanSize
    Dim xlngOBCd
    Dim xstrOBName

    xlngColSpanSize = 12

    '使用選択が「両方使う」ではない場合、マイナス１
    If aplngSiyoShokuzaiKubunValue <> P_CON_SIYO_SHOKUZAI_KUBUN_HYBRID Then
        xlngColSpanSize = xlngColSpanSize - 1
    End If

    '発注日（業態）を使わない場合
    If aplngGyotaiEndSiyoKubunValue = P_CON_GYOTAIBASE_SEARCH_CANNOT_USE Then
        xlngColSpanSize = xlngColSpanSize - 1
    End If

    '発注日（店舗）は必ず使う

    '在庫日（業態）を使わない場合
    If aplngGyotaiEndSiyoKubunValue = P_CON_GYOTAIBASE_SEARCH_CANNOT_USE Or _
       Not(apblnEnabledZaiko) Or _
       apstrWkComType = CON_SIIRE Then
        xlngColSpanSize = xlngColSpanSize - 1
    End If

    '在庫日（店舗）を使わない場合
    If Not(apblnEnabledZaiko) Or _
       apstrWkComType = CON_SIIRE Then
        xlngColSpanSize = xlngColSpanSize - 2   '両設定も不要になるのでマイナス２
    End If

    '仕入先の表示有無
    If apstrWkComType = CON_SIIRE Then
        xlngColSpanSize = xlngColSpanSize - 1
    End If

    xlngOBCd   = apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_HACCHU_BUNRUI_CD, vIdx)
    xstrOBName = apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_HACCHU_BUNRUI_NAME, vIdx)
    
%>
<tr style="height:26px">
	<td class="cell_break_level1 cell_left" nowrap colspan="<% cwStr(xlngColSpanSize) %>" id="tdOneLineAll_<% cwStr(vIdx) %>">
		<% cwStr(cfHtmlEncode(cStr(xlngOBCd) & "：" & xstrOBName)) %>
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
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'*              : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************

	Dim xdateEndDate_Hacchu
	Dim xdateEndDate_Hacchu_Edit
	Dim xdateEndDate_Zaiko
	Dim xdateEndDate_Zaiko_Edit
	Dim xblnModified_Hacchu
	Dim xblnModified_Zaiko
	Dim xFieldClass
    Dim xstrFunctionName
    Dim xblnUseOnOffFlag
    Dim xblnUseOnOffFlag_Edit
    Dim xstrCheckCanUse
    Dim xstrCheckCanNotUse
    Dim xstrCellGray
    Dim xintDisplayHacchu   '取扱終了日（発注・仕入）  0:非表示  1:終了  2:クリア
    Dim xintDisplayZaiko    '取扱終了日（在庫・棚卸）  0:非表示  1:終了  2:クリア

    Dim xdateEndDate_Hacchu_Gyotai
	Dim xdateEndDate_Zaiko_Gyotai
    Dim xblnUseOnOffFlag_Gyotai
    Dim xblnCanUseFlag_DateCheck    '日付チェックによる使用可否フラグ
    Dim xstrRadioEnableOrDisable    '使用可否選択の有効/無効

    xblnUseOnOffFlag        = apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_NO_USE_FLAG      , vIdx)
    xblnUseOnOffFlag_Edit   = apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_NO_USE_FLAG_EDIT , vIdx)
	xblnUseOnOffFlag_Gyotai = apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_NO_USE_FLAG     , vIdx)

    '実績あり かつ 使用可 が選択されているラジオボタンは非活性とする
    If apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_USE_DATA_EXISTS_FLAG, vIdx) And Not xblnUseOnOffFlag_Edit Then
        xstrRadioEnableOrDisable = "disabled "
    Else
        xstrRadioEnableOrDisable = ""
    End If

    '「NOUSE」がTRUE（使用不可フラグがON）なので、使用不可にチェック
    If xblnUseOnOffFlag_Edit Then
        xstrCheckCanUse    = ""
        xstrCheckCanNotUse = "checked"
        xstrCellGray       = "cell_field_gray"
    Else
        xstrCheckCanUse    = "checked"
        xstrCheckCanNotUse = ""
        xstrCellGray       = ""
    End If
    '業態が「使用不可」の場合、色だけつける
    If xblnUseOnOffFlag_Gyotai Then
        xstrCellGray       = "cell_field_gray"
    End If
    
    xdateEndDate_Hacchu		 = afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_END_DATE_HACCHU, vIdx))
	xdateEndDate_Hacchu_Edit = afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_END_DATE_HACCHU_EDIT, vIdx))
	xdateEndDate_Zaiko		 = afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_END_DATE_ZAIKO, vIdx))
	xdateEndDate_Zaiko_Edit	 = afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_END_DATE_ZAIKO_EDIT, vIdx))
	xblnModified_Hacchu		 = (xdateEndDate_Hacchu <> xdateEndDate_Hacchu_Edit)
	xblnModified_Zaiko		 = (xdateEndDate_Zaiko <> xdateEndDate_Zaiko_Edit)
    xdateEndDate_Hacchu_Gyotai = afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_END_DATE_HACCHU_EDIT, vIdx))
	xdateEndDate_Zaiko_Gyotai  = afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_END_DATE_ZAIKO_EDIT, vIdx))

    '取扱終了日（発注・仕入）、取扱終了日（在庫・棚卸）が両方設定されている かつ ともに昨日以前の日付の場合、使用不可
    If (xdateEndDate_Hacchu_Edit <> "" And xdateEndDate_Zaiko_Edit <> "" _
       And xdateEndDate_Hacchu_Edit < apdateSystemDate And xdateEndDate_Zaiko_Edit < apdateSystemDate) _
       Or (xdateEndDate_Hacchu_Gyotai <> "" And xdateEndDate_Zaiko_Gyotai <> "" _
           And xdateEndDate_Hacchu_Gyotai < apdateSystemDate And xdateEndDate_Zaiko_Gyotai < apdateSystemDate) Then
        xstrCellGray             = "cell_field_gray"
        xblnCanUseFlag_DateCheck = "false"
    Else
        xblnCanUseFlag_DateCheck = "true"
    End If
    
	xFieldClass = "cell_field " & xstrCellGray & " cell_left" 

    If apstrWkComType = CON_HONBU Then
        xstrFunctionName = "asOpenNewWindowKigyo"
    Else
        xstrFunctionName = "asOpenNewWindowGyosha"
    End If

    '取扱終了日設定ボタンの表示区分
    If xblnUseOnOffFlag_Edit = True Or xblnUseOnOffFlag_Gyotai = True Then
        xintDisplayHacchu = 0
        xintDisplayZaiko  = 0
    Else
        xintDisplayHacchu = cfIIf(xdateEndDate_Hacchu_Edit = "", 1, 2)
        xintDisplayZaiko  = cfIIf(xdateEndDate_Zaiko_Edit  = "", 1, 2)
    End If
%>
<tr style="height:26px">
	<td class="<% cwStr(xFieldClass) %> cell_left" id="tdKigyoShokuzaiCd_<% cwStr(vIdx) %>">
		<a href="#" onclick="<% cwStr(xstrFunctionName) %>(<% cwStr(vIdx) %>);">
		<% cwStr(cfHtmlEncode(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_KIGYO_SHOKUZAI_CD, vIdx))) %>
        </a>
		<input type="hidden" id="lngKigyoCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_KIGYO_CD, vIdx)) %>" />
		<input type="hidden" id="lngGyotaiCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOTAI_CD, vIdx)) %>" />
		<input type="hidden" id="lngTenpoCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TENPO_CD, vIdx)) %>" />
		<input type="hidden" id="strKigyoShokuzaiCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_KIGYO_SHOKUZAI_CD, vIdx)) %>" />
		<input type="hidden" id="strGyoshaShokuzaiCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_GYOSHA_SHOKUZAI_CD, vIdx)) %>" />
		<input type="hidden" id="dateEndDate_Shokuzai_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TREAT_END_DATE_SHOKUZAI, vIdx)) %>" />
		<input type="hidden" id="dateEndDate_TenpoShiire_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TREAT_END_DATE_SHIIRE, vIdx)) %>" />
		<input type="hidden" id="lngShokuzaiID_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_SYOKUZAI_ID, vIdx)) %>" />
		<input type="hidden" id="lngShiiresakiCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_SHIIRESAKI_CD, vIdx)) %>" />

        <% If aplngSiyoShokuzaiKubunValue = P_CON_SIYO_SHOKUZAI_KUBUN_GYOTAI Then %>
			<input type="hidden" id="rdoUseOnOff_<% cwStr(vIdx) %>_On" value="" />
        <% End If %>
        <input type="hidden" id="blnUseOnOffFlag_<% cwStr(vIdx) %>" value="<% cwStr(xblnUseOnOffFlag) %>" />
        <input type="hidden" id="blnUseOnOffFlag_JustBefore_<% cwStr(vIdx) %>" value="<% cwStr(xblnUseOnOffFlag_Edit) %>" />

		<input type="hidden" id="dateEndDate_Hacchu_<% cwStr(vIdx) %>" value="<% cwStr(xdateEndDate_Hacchu) %>" />
		<input type="hidden" id="dateEndDate_Hacchu_JustBefore_<% cwStr(vIdx) %>" class="dateEndDate_Hacchu" value="<% cwStr(xdateEndDate_Hacchu_Edit) %>" />
		<input type="hidden" id="dateEndDate_Hacchu_Edit_<% cwStr(vIdx) %>" class="dateEndDate_Hacchu" value="<% cwStr(xdateEndDate_Hacchu_Edit) %>" />
        <input type="hidden" id="dateEndDate_Hacchu_Gyotai_<% cwStr(vIdx) %>" value="<% cwStr(xdateEndDate_Hacchu_Gyotai) %>" />
		<input type="hidden" id="dateEndDate_Zaiko_<% cwStr(vIdx) %>" value="<% cwStr(xdateEndDate_Zaiko) %>" />
		<input type="hidden" id="dateEndDate_Zaiko_JustBefore_<% cwStr(vIdx) %>" class="dateEndDate_Zaiko" value="<% cwStr(xdateEndDate_Zaiko_Edit) %>" />
		<input type="hidden" id="dateEndDate_Zaiko_Edit_<% cwStr(vIdx) %>" class="dateEndDate_Zaiko" value="<% cwStr(xdateEndDate_Zaiko_Edit) %>" />
        <input type="hidden" id="dateEndDate_Zaiko_Gyotai_<% cwStr(vIdx) %>" value="<% cwStr(xdateEndDate_Zaiko_Gyotai) %>" />
        <input type="hidden" id="blnCanUseFlag_DateCheck_<% cwStr(vIdx) %>" value="<% cwStr(xblnCanUseFlag_DateCheck) %>" />
	</td>

    <td class="<% cwStr(xFieldClass) %> cell_left" id="tdKigyoShokuzaiName_<% cwStr(vIdx) %>" nowrap>
		<a href="#" onclick="<% cwStr(xstrFunctionName) %>(<% cwStr(vIdx) %>);">
        <% cwStr(cfHtmlEncode(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_SYOKUZAI_NAME, vIdx))) %>
        </a>
    </td>

    <% If aplngSiyoShokuzaiKubunValue <> P_CON_SIYO_SHOKUZAI_KUBUN_TENPO Then %>
    <td class="<% cwStr(xFieldClass) %> cell_center" id="tdGyotaiUseOnOff_<% cwStr(vIdx) %>" >
        <% cwStr(cfIIf(xblnUseOnOffFlag_Gyotai, "使用不可", "")) %>
        <input type="hidden" id="blnUseOnOffFlag_Gyotai_<% cwStr(vIdx) %>" value="<% cwStr(xblnUseOnOffFlag_Gyotai) %>" />
	</td>
    <% End If %>

    <% If aplngSiyoShokuzaiKubunValue <> P_CON_SIYO_SHOKUZAI_KUBUN_GYOTAI Then %>
	    <td class="<% cwStr(xFieldClass) %> cell_center cell_nopadding use_on_off_cell" nowrap id="tdUseOnOff_<% cwStr(vIdx) %>" >
            <% If (apstrWkComType = CON_HONBU Or aplngSiyoShokuzaiKubunValue_Shiiresaki = P_CON_SIYO_SHOKUZAI_KUBUN_SIIRE_ON) Then %>
		        <label for="rdoUseOnOff_<% cwStr(vIdx) %>_On" >
			        <input type="radio" name="rdoUseOnOff_<% cwStr(vIdx) %>"
				        id="rdoUseOnOff_<% cwStr(vIdx) %>_On" class="rdoUseOnOff_On"
				        value="1"
                        <% cwStr(xstrRadioEnableOrDisable) %>
				        <% cwStr(xstrCheckCanUse) %>
                        onchange="asChangeNoUseOrUse_Tenpo(this, <% cwStr(vIdx) %>, false);"
				        />使用可
		        </label>
		        <label for="rdoUseOnOff_<% cwStr(vIdx) %>_Off" style="margin-right:5px">
			        <input type="radio" name="rdoUseOnOff_<% cwStr(vIdx) %>"
				        id="rdoUseOnOff_<% cwStr(vIdx) %>_Off" class="rdoUseOnOff_Off"
				        value="0"
                        <% cwStr(xstrRadioEnableOrDisable) %>
				        <% cwStr(xstrCheckCanNotUse) %>
                        onchange="asChangeNoUseOrUse_Tenpo(this, <% cwStr(vIdx) %>, true);"
				        />使用不可
		        </label>
            <% Else %>
                <input type ="hidden" id="rdoUseOnOff_<% cwStr(vIdx) %>_On" name="rdoUseOnOff_<% cwStr(vIdx) %>" value="<% cwStr(cfIIf(xblnUseOnOffFlag_Edit = true, 0, 1)) %>"/>
            <% End If %>
        </td>
    <% End If %>

    <% If apblnEnabledZaiko And apstrWkComType = CON_HONBU Then %>
	<td class="<% cwStr(xFieldClass) %> cell_center" id="tdEndDate_HacchuZaiko_<% cwStr(vIdx) %>" nowrap>
		<table style="width:100%">
		<tr>
			<td class="cell_center" style="width:85px" nowrap>
				<img src="<% cwStr(P_CON_IMG_BUTTON_FINISH) %>" id="imgSettingEndDate_HacchuZaiko_Set_<% cwStr(vIdx) %>" name="imgSettingEndDate_HacchuZaiko_Set" class="img_button" alt="終了" title="終了"
				 onclick="asSettingBothEndDate(this, <% cwStr(vIdx) %>);" style="display:<% cwStr(cfIIf(xintDisplayHacchu = 1 Or xintDisplayZaiko = 1, "inline", "none")) %>"
				 />
			</td>
			<td class="cell_center" style="width:85px" nowrap>
				<img src="<% cwStr(P_CON_IMG_BUTTON_CLEAR) %>" id="imgSettingEndDate_HacchuZaiko_Clear_<% cwStr(vIdx) %>" name="imgSettingEndDate_HacchuZaiko_Clear" class="img_button" alt="クリア" title="クリア"
				 onclick="asSettingBothEndDate(this, <% cwStr(vIdx) %>);" style="display:<% cwStr(cfIIf(xintDisplayHacchu = 2 Or xintDisplayZaiko = 2, "inline", "none")) %>"
				 />
			</td>
		</tr>
		</table>
	</td>
	<% End If %>

    <% If aplngGyotaiEndSiyoKubunValue = P_CON_GYOTAIBASE_SEARCH_CAN_USE Then %>
    <td class="<% cwStr(xFieldClass) %> cell_center" id="tdEndDate_Hacchu_Gyotai_<% cwStr(vIdx) %>" nowrap>
		<span id="lblEndDate_Hacchu_Gyotai_<% cwStr(vIdx) %>" class="lblEndDate_Hacchu"><% cwStr(xdateEndDate_Hacchu_Gyotai) %></span>
    </td>
    <% End If %>

	<td class="<% cwStr(xFieldClass) %> cell_center <% cwStr(cfIIf(xblnModified_Hacchu, "cell_field_orange", "")) %> end_date_hacchu_cell" id="tdEndDate_Hacchu_<% cwStr(vIdx) %>" nowrap>
		<table style="width:100%">
		<tr>
			<td class="cell_center" style="width:85px" nowrap>
				<img src="<% cwStr(P_CON_IMG_BUTTON_FINISH) %>" id="imgSettingEndDate_Hacchu_Set_<% cwStr(vIdx) %>" name="imgSettingEndDate_Hacchu_Set" class="img_button" alt="終了" title="終了"
				 onclick="asSetEndDate(this, <% cwStr(vIdx) %>);" style="display:<% cwStr(cfIIf(xintDisplayHacchu = 1, "inline", "none")) %>"
				 />
				<img src="<% cwStr(P_CON_IMG_BUTTON_CLEAR) %>" id="imgSettingEndDate_Hacchu_Clear_<% cwStr(vIdx) %>" name="imgSettingEndDate_Hacchu_Clear" class="img_button" alt="クリア" title="クリア"
				 onclick="asClearEndDate(this, <% cwStr(vIdx) %>);" style="display:<% cwStr(cfIIf(xintDisplayHacchu = 2, "inline", "none")) %>"
				 />		
			</td>
			<td class="cell_center" style="width:85px" nowrap>
				<span id="lblEndDate_Hacchu_<% cwStr(vIdx) %>" class="lblEndDate_Hacchu"><% cwStr(xdateEndDate_Hacchu_Edit) %></span>
			</td>
		</tr>
		</table>
	</td>
	<% If apblnEnabledZaiko And apstrWkComType = CON_HONBU Then %>
    <% If aplngGyotaiEndSiyoKubunValue = P_CON_GYOTAIBASE_SEARCH_CAN_USE Then %>
    <td class="<% cwStr(xFieldClass) %> cell_center" id="tdEndDate_Zaiko_Gyotai_<% cwStr(vIdx) %>" nowrap>
		<span id="lblEndDate_Zaiko_Gyotai_<% cwStr(vIdx) %>" class="lblEndDate_Zaiko"><% cwStr(xdateEndDate_Zaiko_Gyotai) %></span>
    </td>
    <% End If %>

	<td class="<% cwStr(xFieldClass) %> cell_center <% cwStr(cfIIf(xblnModified_Zaiko, "cell_field_orange", "")) %> end_date_zaiko_cell" id="tdEndDate_Zaiko_<% cwStr(vIdx) %>" nowrap>
		<table style="width:100%">
		<tr>
			<td class="cell_center" style="width:85px" nowrap>
				<img src="<% cwStr(P_CON_IMG_BUTTON_FINISH) %>" id="imgSettingEndDate_Zaiko_Set_<% cwStr(vIdx) %>" name="imgSettingEndDate_Zaiko_Set" class="img_button" alt="終了" title="終了"
				 onclick="asSetEndDate(this, <% cwStr(vIdx) %>);" style="display:<% cwStr(cfIIf(xintDisplayZaiko = 1, "inline", "none")) %>"
				 />
				<img src="<% cwStr(P_CON_IMG_BUTTON_CLEAR) %>" id="imgSettingEndDate_Zaiko_Clear_<% cwStr(vIdx) %>" name="imgSettingEndDate_Zaiko_Clear" class="img_button" alt="クリア" title="クリア"
				 onclick="asClearEndDate(this, <% cwStr(vIdx) %>);" style="display:<% cwStr(cfIIf(xintDisplayZaiko = 2, "inline", "none")) %>"
				 />
			</td>
			<td class="cell_center" style="width:85px" nowrap>
				<span id="lblEndDate_Zaiko_<% cwStr(vIdx) %>" class="lblEndDate_Zaiko"><% cwStr(xdateEndDate_Zaiko_Edit) %></span>
			</td>
		</tr>
		</table>
	</td>
	<% End If %>
    <% If apstrWkComType = CON_SIIRE Then %>
    <td class="<% cwStr(xFieldClass) %> cell_center" nowrap id="tdEndDate_Kigyo_Shokuzai_<% cwStr(vIdx) %>">
        <span id="lblEndDate_Kigyo_Shokuzai_<% cwStr(vIdx) %>">
		<% cwStr(afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_KIGYO_SHOKUZAI_END_DATE, vIdx))) %>
        </span>
	</td>
    <% End If %>
	<td class="<% cwStr(xFieldClass) %> cell_center end_date_shokuzai_cell" nowrap id="tdEndDate_Shokuzai_<% cwStr(vIdx) %>">
        <span id="lblEndDate_Shokuzai_<% cwStr(vIdx) %>">
		<% cwStr(afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TREAT_END_DATE_SHOKUZAI, vIdx))) %>
        </span>
	</td>
    <% '仕入先の終了日は、「本部ログイン」なら「仕入先との取引終了日」、「仕入先ログイン」なら「店舗との取引終了日」が入っている' %>
	<td class="<% cwStr(xFieldClass) %> cell_center" nowrap id="tdEndDate_Shiiresaki_<% cwStr(vIdx) %>">
        <span id="lblEndDate_Shiire_<% cwStr(vIdx) %>">
		<% cwStr(afFormat_Date(apMeisaiDBResult.RecordTbl(P_CON_MEISAI_IDX_TREAT_END_DATE_SHIIRE, vIdx))) %>
        </span>
	</td>
	<% If apstrWkComType = CON_HONBU Then %>
	<td class="<% cwStr(xFieldClass) %> cell_left" nowrap id="tdShiiresaki_<% cwStr(vIdx) %>">
		<% cwStr(afGetShiiresakiDisplayName(vIdx)) %>
	</td>
	<% End If %>
</tr>
<%

End Sub

Sub asCreateHtml_HeaderButton_UseOnOff(ByVal vPaddingFlag)
'************************************************************************
'*  関数名      : Sub asCreateHtml_HeaderButton_UseOnOff()
'*  機能概要    : テーブルヘッダHTMLの使用可否ボタンの tr要素 を出力する
'*  引数        : padding-topのスタイル設定 true:適用する 
'*  備考        : 
'*  更新履歴    : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
%>
    <tr>
        <% If vPaddingFlag Then %>
            <td class="cell_center" style="padding-top:16px" nowrap>
        <% Else %>
            <td class="cell_center" nowrap>
        <% End If %>
			<img src="<% cwStr(P_CON_IMG_BUTTON_ENABLE_FOR_ALL) %>" id="imgAllEnable" name="imgAllEnable" class="img_button" alt="全終了" title="全終了" style="margin:1px"
				onclick="asChangeNoUseOrUse_All(this);"/>
			<img src="<% cwStr(P_CON_IMG_BUTTON_DISABLE_FOR_ALL) %>" id="imgAllDisable" name="imgAllDisable" class="img_button" alt="全クリア" title="全クリア" style="margin:1px"
				onclick="asChangeNoUseOrUse_All(this);"/>
            <br />
            <img src="<% cwStr(P_CON_IMG_BUTTON_ENABLE_FOR_PAGE) %>" name="imgPageEnable" class="img_button" alt="ページ内終了" title="ページ内終了" style="margin:1px"
				onclick="asChangeNoUseOrUse_All(this);"/>
			<img src="<% cwStr(P_CON_IMG_BUTTON_DISABLE_FOR_PAGE) %>" name="imgPageDisable" class="img_button" alt="ページ内クリア" title="ページ内クリア" style="margin:1px"
				onclick="asChangeNoUseOrUse_All(this);"/>
		</td>
    </tr>
<%
End Sub

Sub asCreateHtml_HeaderButton_BothEndDate()
'************************************************************************
'*  関数名      : Sub asCreateHtml_HeaderButton_BothEndDate()
'*  機能概要    : テーブルヘッダHTMLの両設定ボタンの tr要素 を出力する
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
%>
    <tr>
        <td class="cell_center" nowrap>
			<img src="<% cwStr(P_CON_IMG_BUTTON_FINISH_FOR_ALL) %>" id="imgAllSetting_HacchuZaiko" name="imgAllSetting_HacchuZaiko" class="img_button" alt="全終了" title="全終了" style="margin:1px"
				onclick="asSettingBothEndDate(this);"/>
			<img src="<% cwStr(P_CON_IMG_BUTTON_CLEAR_FOR_ALL) %>" id="imgAllClear_HacchuZaiko" name="imgAllClear_HacchuZaiko" class="img_button" alt="全クリア" title="全クリア" style="margin:1px"
				onclick="asSettingBothEndDate(this);"/>
            <br />
            <img src="<% cwStr(P_CON_IMG_BUTTON_FINISH_FOR_PAGE) %>" name="imgPageSetting_HacchuZaiko" class="img_button" alt="ページ内終了" title="ページ内終了" style="margin:1px"
				onclick="asSettingBothEndDate(this);"/>
			<img src="<% cwStr(P_CON_IMG_BUTTON_CLEAR_FOR_PAGE) %>" name="imgPageClear_HacchuZaiko" class="img_button" alt="ページ内クリア" title="ページ内クリア" style="margin:1px"
				onclick="asSettingBothEndDate(this);"/>
		</td>
    </tr>
<%
End Sub

Sub asCreateHtml_HeaderButton_HacchuEndDate()
'************************************************************************
'*  関数名      : Sub asCreateHtml_HeaderButton_HacchuEndDate()
'*  機能概要    : テーブルヘッダHTMLの発注終了日のボタンの tr要素 を出力する
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
%>
    <tr>
        <td class="cell_center" nowrap>
			<img src="<% cwStr(P_CON_IMG_BUTTON_FINISH_FOR_ALL) %>" id="imgAllSetting_Hacchu" name="imgAllSetting_Hacchu" class="img_button" alt="全終了" title="全終了" style="margin:1px"
				onclick="asSetEndDate(this);"/>
			<img src="<% cwStr(P_CON_IMG_BUTTON_CLEAR_FOR_ALL) %>" id="imgAllClear_Hacchu" name="imgAllClear_Hacchu" class="img_button" alt="全クリア" title="全クリア" style="margin:1px"
				onclick="asClearEndDate(this);"/>
            <br />
            <img src="<% cwStr(P_CON_IMG_BUTTON_FINISH_FOR_PAGE) %>" id="imgPageSetting_Hacchu" name="imgPageSetting_Hacchu" class="img_button" alt="ページ内終了" title="ページ内終了" style="margin:1px"
				onclick="asSetEndDate(this);"/>
			<img src="<% cwStr(P_CON_IMG_BUTTON_CLEAR_FOR_PAGE) %>" id="imgPageClear_Hacchu" name="imgPageClear_Hacchu" class="img_button" alt="ページ内クリア" title="ページ内クリア" style="margin:1px"
				onclick="asClearEndDate(this);"/>
		</td>
    </tr>
<%
End Sub

Sub asCreateHtml_HeaderButton_ZaikoEndDate()
'************************************************************************
'*  関数名      : Sub asCreateHtml_HeaderButton_ZaikoEndDate()
'*  機能概要    : テーブルヘッダHTMLの在庫終了日のボタンの tr要素 を出力する
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
%>
    <tr>
        <td class="cell_center" nowrap>
			<img src="<% cwStr(P_CON_IMG_BUTTON_FINISH_FOR_ALL) %>" id="imgAllSetting_Zaiko" name="imgAllSetting_Zaiko" class="img_button" alt="全終了" title="全終了" style="margin:1px"
				onclick="asSetEndDate(this);"/>
			<img src="<% cwStr(P_CON_IMG_BUTTON_CLEAR_FOR_ALL) %>" id="imgAllClear_Zaiko" name="imgAllClear_Zaiko" class="img_button" alt="全クリア" title="全クリア" style="margin:1px"
				onclick="asClearEndDate(this);"/>
            <br />
            <img src="<% cwStr(P_CON_IMG_BUTTON_FINISH_FOR_PAGE) %>" id="imgPageSetting_Zaiko" name="imgPageSetting_Zaiko" class="img_button" alt="ページ内終了" title="ページ内終了" style="margin:1px"
				onclick="asSetEndDate(this);"/>
			<img src="<% cwStr(P_CON_IMG_BUTTON_CLEAR_FOR_PAGE) %>" id="imgPageClear_Zaiko" name="imgPageClear_Zaiko" class="img_button" alt="ページ内クリア" title="ページ内クリア" style="margin:1px"
				onclick="asClearEndDate(this);"/>
		</td>
    </tr>
<%
End Sub

Sub asCreateHtml_HeaderButton_ShokuzaiEndDate()
'************************************************************************
'*  関数名      : Sub asCreateHtml_HeaderButton_ShokuzaiEndDate()
'*  機能概要    : テーブルヘッダHTMLの食材終了日のボタンの tr要素 を出力する
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
%>
    <tr>
        <td class="cell_center" nowrap>
			<img src="<% cwStr(P_CON_IMG_BUTTON_FINISH_FOR_ALL_TENPO) %>" id="imgAllSetting_Shokuzai" name="imgAllSetting_Shokuzai" class="img_button" alt="全店取扱終了設定" title="全店取扱終了設定" style="margin:1px"
				onclick="asSettingEndDate_Shokuzai(this);"/>
			<img src="<% cwStr(P_CON_IMG_BUTTON_CLEAR_FOR_ALL_TENPO) %>" id="imgAllClear_Shokuzai" name="imgAllClear_Shokuzai" class="img_button" alt="全店取扱終了クリア" title="全店取扱終了クリア" style="margin:1px"
				onclick="asSettingEndDate_Shokuzai(this);"/>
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
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
	If vValue = "0000/00/00" Or vValue = "9999/99/99" Then
		afFormat_Date = ""
	Else
		afFormat_Date = cfHtmlEncode(vValue)
	End If
End Function

Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub
%>

