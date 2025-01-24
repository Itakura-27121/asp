<!-- meisai_ajax_function.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名		: meisai_ajax_function.asp
'*  機能概要		: ajaxでのワークテーブル作成時に使用する関数
'*  備考			: 
'*  更新履歴        : Rev 14.2.17 新規作成 by森川
'*                  : Rev 16.10.03 No.16_036 売掛元帳機能追加対応 by 佐藤
'*                  : Rev 17.4.3  No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554) by 力久
'*                  : Rev 18.4.22 17_081 新サーバー移行作業 by 鈴木
'*                  : Rev 19.4.23 No.19_007  イートアンド新受発注対応 by 松尾み
'*                  : Rev 19.9.11 No.19_024  納品明細書の検索項目追加2(s-1003) by 藤本
'*                  : Rev 19.10.2  No.19_024  納品明細書の検索項目追加2(s-1003) (2次フェーズ) by 藤本
'*                  : Rev 23.4.28  V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'*                  : Rev 23.6.8  V2A9-72 FC請求の適格請求書対応（s-1017） by 鷺山
'*                  : Rev 23.7.3  V2A9-464 適格請求書事業者管理機能の追加（s-1213） by 吉田
'*                  : Rev 24.1.11 V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 森口
'*                  : Rev 24.3.4  V2A9-935 適格請求書発行事業者情報 登録仕様の変更（s-1285）by 伊藤
'*                  : Rev 24.11.14 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257）   by 山下
'************************************************************************

Function afGetShiiresakiHacchuKubun(Byref rShiiresakiHacchuKubun)
'************************************************************************
'*	関数名		: Function afGetShiiresakiHacchuKubun 
'*	機能概要	: 仕入先発注区分の取得
'*	引数		: Byref rShiiresakiHacchuKubun : 仕入先発注区分(OUT)
'*	戻り値		: True:成功、False:失敗
'*	備考		:
'*  更新履歴　  : Rev 14.2.17 新規作成 by 森川
'*              : Rev 23.4.28  V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTemp
    Dim xEigyoshoCd
    
    afGetShiiresakiHacchuKubun = False
    
    Set xParameterList = New ParameterList

    If apEigyoshoResultFlg Then
        '営業所セレクトボックスが存在する
        xEigyoshoCd = xlngSelectEigyosho
    Else
        '営業所セレクトボックスが存在しない
        xEigyoshoCd = apintLogonEigyoshoCd
    End If  
    
    'SQL文
    xSql = "SELECT"
	xSql = xSql & "[発注区分]" 

	If xEigyoshoCd <> 0 And xEigyoshoCd <> 9999 Then
    '--*ﾛｸﾞｵﾝ(選択)営業所の設定がある場合
	    xSql = xSql & " FROM [M_仕入先営業所] WITH(NOLOCK)"
	    xSql = xSql & " WHERE [仕入先CD] = ?"
	    xSql = xSql & " AND [営業所CD] = ?"
	    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)   
	    Call xParameterList.AddNumeric(xEigyoshoCd, 4, 0)		'営業所CD:Numeric(8, 0)
	Else
	   xSql = xSql & " FROM [M_仕入先] WITH(NOLOCK)"
	   xSql = xSql & " WHERE [仕入先CD] = ?"
	   Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)   
	   
	End If
    
    Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp, "afGetShiiresakiHacchuKubun(meisai_ajax_function.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	Case SQL_DATA_NONE
	Case Else
		'SQL_SUCCESS
		rShiiresakiHacchuKubun = cfTryCInt(xTemp,0)
		afGetShiiresakiHacchuKubun = True
	End Select
	Set xParameterList = Nothing
    
End Function

Function afDeleteWorkData(ByVal vintOutputForm)
'************************************************************************
'*	関数名		: Function afDeleteWorkData 
'*	機能概要	: ﾜｰｸﾃﾞｰﾀ削除処理
'*	引数		: ByVal vintOutputForm : 出力形式(IN)
'*	戻り値		: True:成功、False:失敗
'*	備考		:
'*  更新履歴　  : Rev 14.2.17 新規作成 by 森川
'*              : Rev 19.4.23 No.19_007  イートアンド新受発注対応 by 松尾み
'*              : Rev 19.7.10  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterlist
    Dim xintCnt
    
    Dim xTable
    Dim xTargetTable
    
    afDeleteWorkData = False

    'ワーク削除は対象に限らず全て行う
    For xTargetTable = P_CON_SHORI_TARGET_TABLE_BEFORE_REDUCE To P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE
    
        xTable = afGetShoriTargetTableName(xTargetTable, vintOutputForm)
    
        Set xParameterList = New ParameterList
    
        xSql = "DELETE FROM [" & xTable & "]"
	    xSql = xSql & " WHERE SESSIONID = ? "
	    xSql = xSql & "   AND 作成日時 = ? "
        xSql = xSql & "   AND サーバー名 = ? "
            Call xParameterList.AddVarchar(apstrSessionID,20)	    'SESSIONID…Varchar(20)
            Call xParameterList.AddVarchar(apstrWkCreateTime,19)	'作成日付…Varchar(19)
            Call xParameterList.AddVarchar(apstrServerName,20)	    'サーバー名…Varchar(20)

        If Not cfExecSql_Param(xSql, xParameterList, xintCnt, "afDeleteWorkData(meisai_ajax_function.asp)", apstrLogName, apblnConst_DebugMode) Then
            Set xParameterList = Nothing
            apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
            Exit Function
        End If

        Set xParameterList = Nothing
    Next

    afDeleteWorkData = True

End Function

Function afInsertWorkDataFromDenshiChobo(ByVal vintHacchuKubun, ByVal vintOutputForm)
'************************************************************************
'*	関数名		: Function afInsertWorkData 
'*	機能概要	: ﾜｰｸﾃﾞｰﾀ作成処理(SVJ_納品明細書_通常伝票/SVJ_納品明細書)
'*              :   電子帳簿保存伝票取得
'*	引数		: ByVal vintHacchuKubun     : 発注区分(IN)
'*              : ByVal vintOutputForm      : 出力形式(IN)
'*	戻り値		: True:成功、False:失敗
'*	備考		:
'*  更新履歴　  : Rev 24.11.14 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257）   by 山下
'************************************************************************
    Dim xSql
    Dim xParameterlist
    Dim xIdx
    Dim xVal
    Dim xTargetTable
    
    Dim xTable
    
    afInsertWorkDataFromDenshiChobo = False
    

    For xTargetTable = apPdfOutputLoopFrom To apPdfOutputLoopTo

        '軽減税率月度開始日以降の場合、電子帳簿保存伝票は存在しないためスキップ
        If xTargetTable = P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE Then '[SVJ_納品明細書_通常伝票][SVJ_納品明細書]の場合
        
            Set xParameterList = New ParameterList
            xSql = ""
            xSql = xSql & afCreateInsertSubQuery(xTargetTable, vintOutputForm)
    
    
            If xintOutputKubun = P_CON_OUTPUT_KUBUN_ALL Then
            '--*出力区分が「全て」の場合
            '---入出荷予定伝票（未確定分）のデータの取得
                xSql = xSql & afCreateSearchSubQuery_DenshiChobo(P_CON_DENPYO_TABLE_NYUSHUKKAYOTEI, vintHacchuKubun, vintOutputForm, xTargetTable, xParameterList)
                xSql = xSql & "   AND [TBL_HF].[出荷確定ﾌﾗｸﾞ]= 0 "
                xSql = xSql & " UNION "
            End If
            If vintHacchuKubun > 2 Then
            '--*発注区分 > 2 (FAX,未参加)  の場合
            '---入出荷予定伝票（確定分）のデータの取得
                xSql = xSql & afCreateSearchSubQuery_DenshiChobo(P_CON_DENPYO_TABLE_NYUSHUKKAYOTEI, vintHacchuKubun, vintOutputForm, xTargetTable, xParameterList)
                xSql = xSql & "   AND [TBL_HF].[出荷確定ﾌﾗｸﾞ]= 1 "
            Else
            '--*発注区分 < 3 (WEB(DAT),FTP,WEB)の場合
            '---売上伝票のデータの取得
                xSql = xSql & afCreateSearchSubQuery_DenshiChobo(P_CON_DENPYO_TABLE_URIAGE, vintHacchuKubun, vintOutputForm, xTargetTable, xParameterList)
            End If

            If Not cfExecSql_Param(xSql, xParameterList, apintCntDenshiChobo, "afInsertWorkDataFromDenshiChobo(meisai_ajax_function.asp)", apstrLogName, apblnConst_DebugMode) Then
                Set xParameterList = Nothing
                apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
                Exit Function
            End If

            Set xParameterList = Nothing

        End If

    Next
    
    afInsertWorkDataFromDenshiChobo = True
    
End Function

Function afInsertWorkData(ByVal vintHacchuKubun, ByVal vintOutputForm)
'************************************************************************
'*	関数名		: Function afInsertWorkData 
'*	機能概要	: ﾜｰｸﾃﾞｰﾀ作成処理(SVJ_納品明細書_通常伝票/SVJ_納品明細書)
'*	引数		: ByVal vintHacchuKubun     : 発注区分(IN)
'*              : ByVal vintOutputForm      : 出力形式(IN)
'*	戻り値		: True:成功、False:失敗
'*	備考		:
'*  更新履歴　  : Rev 14.2.17 新規作成 by 森川
'*              : Rev 19.4.23 No.19_007  イートアンド新受発注対応 by 松尾み
'*              : Rev 19.7.10  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 19.9.11  No.19_024  納品明細書の検索項目追加2(s-1003) by 藤本
'*              : Rev 24.11.14 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257）   by 山下
'************************************************************************
    Dim xSql
    Dim xParameterlist
    Dim xIdx
    Dim xVal
    Dim xintCnt
    Dim xintCntSum
    Dim xTargetTable
    
    Dim xTable
    
    afInsertWorkData = False
    
    xintCntSum = 0
    For xTargetTable = apPdfOutputLoopFrom To apPdfOutputLoopTo
    
        Set xParameterList = New ParameterList
        xSql = ""
        xSql = xSql & afCreateInsertSubQuery(xTargetTable, vintOutputForm)
    
    
        If xintOutputKubun = P_CON_OUTPUT_KUBUN_ALL Then
        '--*出力区分が「全て」の場合
        '---入出荷予定伝票（未確定分）のデータの取得
            xSql = xSql & afCreateSearchSubQuery(P_CON_DENPYO_TABLE_NYUSHUKKAYOTEI, vintHacchuKubun, vintOutputForm, xTargetTable, xParameterList)
            xSql = xSql & "   AND [TBL_HF].[出荷確定ﾌﾗｸﾞ]= 0 "
            'J_電子帳簿データHF_納品明細書_仕入先に存在しないデータのみ取得
            xSql = xSql & "   AND NOT EXISTS (SELECT J_電子帳簿データ.* "
            xSql = xSql & "                   FROM  J_電子帳簿データHF_納品明細書_仕入先 AS J_電子帳簿データ "
            xSql = xSql & "                   WHERE J_電子帳簿データ.企業CD = [TBL_HF].企業CD "
            xSql = xSql & "                     AND J_電子帳簿データ.企業伝票番号 = [TBL_HF].企業伝票番号 ) "
            xSql = xSql & " UNION "
        End If
        If vintHacchuKubun > 2 Then
        '--*発注区分 > 2 (FAX,未参加)  の場合
        '---入出荷予定伝票（確定分）のデータの取得
            xSql = xSql & afCreateSearchSubQuery(P_CON_DENPYO_TABLE_NYUSHUKKAYOTEI, vintHacchuKubun, vintOutputForm, xTargetTable, xParameterList)
            xSql = xSql & "   AND [TBL_HF].[出荷確定ﾌﾗｸﾞ]= 1 "
        Else
        '--*発注区分 < 3 (WEB(DAT),FTP,WEB)の場合
        '---売上伝票のデータの取得
            xSql = xSql & afCreateSearchSubQuery(P_CON_DENPYO_TABLE_URIAGE, vintHacchuKubun, vintOutputForm, xTargetTable, xParameterList)
        End If
    
        'J_電子帳簿データHF_納品明細書_仕入先に存在しないデータのみ取得
        xSql = xSql & "   AND NOT EXISTS (SELECT J_電子帳簿データ.* "
        xSql = xSql & "                   FROM  J_電子帳簿データHF_納品明細書_仕入先 AS J_電子帳簿データ "
        xSql = xSql & "                   WHERE J_電子帳簿データ.企業CD = [TBL_HF].企業CD "
        xSql = xSql & "                     AND J_電子帳簿データ.企業伝票番号 = [TBL_HF].企業伝票番号 ) "
    
    
        If Not cfExecSql_Param(xSql, xParameterList, xintCnt, "afInsertWorkData(meisai_ajax_function.asp)", apstrLogName, apblnConst_DebugMode) Then
            Set xParameterList = Nothing
            apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
            Exit Function
        End If

        '軽減税率月度開始日以降の場合、電子帳簿保存伝票の登録件数と合算
        If xTargetTable = P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE Then '[SVJ_納品明細書k_通常伝票][SVJ_納品明細書k]の場合
            xintCnt = xintCnt + apintCntDenshiChobo 
        End If
         
        '登録結果による、売上日検索モードの再セットとカウント数の計上
        xintCntSum = afSetUriagebiSearchMode(xintCnt, xintCntSum, xTargetTable)

        Set xParameterList = Nothing

    Next
        
    '検索データ無しの場合
    If xintCntSum = 0 And apintAjaxShoriMode = P_CON_AJAX_PUBLISH_FROM_URIAGEDENPYO Then
	    Call csOutputSqlLog_Param(0, "SQL_DATA_NONE","afInsertWorkData(meisai_ajax_function.asp)", xSql, xParameterList, "Error", apstrLogName, True)
	    apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
	    Set xParameterList = Nothing
	    Exit Function
	End If
    
    afInsertWorkData = True
    
End Function

Function afSetUriagebiSearchMode(ByVal vRecordCount, ByVal vRecordCountSum, ByVal vTargetTable)
'************************************************************************
'*  関数名      : Function afSetUriagebiSearchMode() 
'*  機能概要    : 売上日検索モードの再セットを行い、レコード数の合計を行う
'*  引数        : ByVal vRecordCount        : レコード数(IN)
'*              : ByVal vRecordCountSum     : レコード数合計(IN)
'*              : ByVal vTargetTable        : 対象テーブル(IN)
'*  戻り値　　	: レコード数合計
'*  備考        :
'*  更新履歴　  : Rev 19.7.10  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'************************************************************************
        Dim xCountSum
        xCountSum = vRecordCountSum
        If vRecordCount = 0 Then
            '登録件数が0の場合、売上日による検索モードの切替を行う(これ以降処理をしないため)
            If aplngUriagebiSearchMode = P_CON_URIAGEBI_SEARCH_MODE_BEFORE_REDUCE OR aplngUriagebiSearchMode = P_CON_URIAGEBI_SEARCH_MODE_BEFORE_REDUCE Then
                '軽減税率月度開始日より前、以降どちらか片方の場合、検索データなし
                aplngUriagebiSearchMode = P_CON_URIAGEBI_SEARCH_MODE_NONE
            Else
                '軽減税率月度開始日を跨ぐ場合、現在の処理を処理しないよう切替
                If vTargetTable = P_CON_SHORI_TARGET_TABLE_BEFORE_REDUCE Then
                    aplngUriagebiSearchMode = P_CON_URIAGEBI_SEARCH_MODE_AFTER_REDUCE
                Else
                    aplngUriagebiSearchMode = P_CON_URIAGEBI_SEARCH_MODE_BEFORE_REDUCE
                End If
            End If
        Else
            xCountSum = xCountSum + vRecordCount '処理件数のカウント
        End If

        afSetUriagebiSearchMode = xCountSum

End Function

Function afCreateInsertSubQuery(ByVal xTargetTable, Byval vintOutputForm)
'************************************************************************
'*  関数名      : Function afCreateInsertSubQuery() 
'*  機能概要    : 検索SQLのｻﾌﾞｸｴﾘを作成する(Insert Into ～ )
'*  引数　　　  : Byval vTargetTable       :対象テーブル区分
'*      　　　  : Byval vintOutputForm     :出力形式(通常伝票がつくかどうか)
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴　  : Rev 24.11.14 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257）   by 山下
'************************************************************************
Dim xSql
Dim xTable

    xTable = afGetShoriTargetTableName(xTargetTable, vintOutputForm)
    
    xSql = "INSERT INTO [" & xTable & "]("
    '--共通項目
    xSql = xSql & " [SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[企業名]"
    xSql = xSql & ",[FCｵｰﾅｰ企業優先ﾌﾗｸﾞ]"
    xSql = xSql & ",[FCｵｰﾅｰ企業CD]"
    xSql = xSql & ",[FCｵｰﾅｰ企業名]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[店舗名]"
    xSql = xSql & ",[部門CD]"
    xSql = xSql & ",[部門名称]"
    '*
    xSql = xSql & ",[伝票番号]"
    xSql = xSql & ",[伝票区分]"
    xSql = xSql & ",[仕入先CD]"
    xSql = xSql & ",[仕入先名]"
    xSql = xSql & ",[営業所CD]"
    xSql = xSql & ",[営業所名]"
    '**
    xSql = xSql & ",[売上日]"
    xSql = xSql & ",[発注日]"
    xSql = xSql & ",[納品日]"
    xSql = xSql & ",[行番号]"
    xSql = xSql & ",[企業食材CD]"
    xSql = xSql & ",[企業食材名称]"
    xSql = xSql & ",[業者食材CD]"
    xSql = xSql & ",[業者食材名称]"
    xSql = xSql & ",[規格]"
    xSql = xSql & ",[入数]"
    xSql = xSql & ",[発注数量]"
    xSql = xSql & ",[発注単位]"
    xSql = xSql & ",[単位]"
    xSql = xSql & ",[納品数量]"
    xSql = xSql & ",[単価]"
    xSql = xSql & ",[食材合計金額]"
    '***
    xSql = xSql & ",[消費税]"
    xSql = xSql & ",[合計金額]"
    '****
    xSql = xSql & ",[店舗仕入単価設定区分]"
    xSql = xSql & ",[選択ﾌﾗｸﾞ]"
    '*****
    xSql = xSql & ",[伝票発行区分]"
    xSql = xSql & ",[更新ﾌﾗｸﾞ]"
    xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
    xSql = xSql & ",[配送ﾊﾟﾀｰﾝ名称]"
    
    If vintOutputForm = P_CON_OUTPUT_FORM_MEISAI_SINGLE Then
        '--単票(SVJ_納品明細書_通常伝票)固有項目
        '***
        xSql = xSql & ",[伝票判定区分]"
        xSql = xSql & ",[伝票符号]"
        xSql = xSql & ",[税出力区分]"
        xSql = xSql & ",[外税対象金額]"
        '****
        xSql = xSql & ",[伝票金額]"
        '*****
        xSql = xSql & ",[納品先CD]"
        xSql = xSql & ",[納品先名称]"
        xSql = xSql & ",[納品先住所]"
    
        xSql = xSql & ",[摘要文言]"
    Else
        '--一覧(SVJ_納品明細書)固有項目
        '*
        xSql = xSql & ",[表示ﾌﾗｸﾞ]"
        xSql = xSql & ",[控ﾌﾗｸﾞ]"
        xSql = xSql & ",[ﾍﾟｰｼﾞ数]"
        xSql = xSql & ",[違算ﾌﾗｸﾞ]"
        xSql = xSql & ",[会社名表示ﾌﾗｸﾞ]"
        xSql = xSql & ",[消費税計算区分]"
        '**
        xSql = xSql & ",[科目CD]"
        xSql = xSql & ",[科目名称]"
        '****
        xSql = xSql & ",[税込金額]"
        xSql = xSql & ",[備考区分]"
        xSql = xSql & ",[備考]"
        xSql = xSql & ",[初回登録ﾌﾗｸﾞ]"
    End If    

    If xTargetTable = P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE Then '[SVJ_納品明細書k_通常伝票][SVJ_納品明細書k]の場合に登録
            xSql = xSql & "   , [税率] "
            xSql = xSql & "   , [出荷明細備考] "
            xSql = xSql & "   , [単価ラベル] "
            xSql = xSql & "   , [合計欄_税抜合計] "
            xSql = xSql & "   , [合計欄_消費税] "
            xSql = xSql & "   , [合計欄_税込合計] "
            xSql = xSql & "   , [合計欄_旧税率_税抜合計] "
            xSql = xSql & "   , [合計欄_旧税率_消費税] "
            xSql = xSql & "   , [合計欄_旧税率_税込合計] "
            xSql = xSql & "   , [合計欄_旧税率_内税込合計] "
            xSql = xSql & "   , [合計欄_軽減税率_税率値] "
            xSql = xSql & "   , [合計欄_軽減税率_税抜合計] "
            xSql = xSql & "   , [合計欄_軽減税率_消費税] "
            xSql = xSql & "   , [合計欄_軽減税率_税込合計] "
            xSql = xSql & "   , [合計欄_軽減税率_内税込合計] "
            xSql = xSql & "   , [合計欄_標準税率_税率値] "
            xSql = xSql & "   , [合計欄_標準税率_税抜合計] "
            xSql = xSql & "   , [合計欄_標準税率_消費税] "
            xSql = xSql & "   , [合計欄_標準税率_税込合計] "
            xSql = xSql & "   , [合計欄_標準税率_内税込合計] "
            xSql = xSql & "   , [合計欄_非課税合計] "
            xSql = xSql & "   , [消費税計算方法区分] "
            xSql = xSql & "   , [消費税計算方法切替日] "
        If vintOutputForm = P_CON_OUTPUT_FORM_MEISAI_SINGLE Then
            '[SVJ_納品明細書k_通常伝票]
            xSql = xSql & "   , [適格請求書発行事業者番号] "
            xSql = xSql & "   , [返品元年月] "
            xSql = xSql & "   , [旧税率ﾌﾗｸﾞ] "
        Else
            '[SVJ_納品明細書k]
            xSql = xSql & "   , [伝票補足] "
            xSql = xSql & "   , [インボイス利用不可文言] "
        End If
    End If
	    xSql = xSql & ",[表示順用配送ﾙｰﾄCD]"
	    xSql = xSql & ",[表示順用優先順位]"

    xSql = xSql & ") "
    
	afCreateInsertSubQuery = xSql

End Function

Function afCreateSearchSubQuery(ByVal vDenpyoType, ByVal vintHacchuKubun, ByVal vintOutputForm, ByVal vTargetTable, ByRef rParameterList)
'************************************************************************
'*  関数名      : Function afCreateSearchSubQuery() 
'*  機能概要    : 検索SQLのｻﾌﾞｸｴﾘを作成する
'*  引数        : ByVal vDenpyoType         : 伝票(1:入出荷予定伝票 2:売上伝票)(IN)
'*              : ByVal vintHacchuKubun     : 発注区分(IN)
'*              : ByVal vintOutputForm      : 出力形式(IN)
'*              : ByVal vTargetTable        : 登録対象テーブル(IN)
'*              : ByRef rParameterList      : パラメータリスト(OUT)
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴　  : Rev 14.2.17 新規作成 by 森川
'*              : Rev 17.4.3  No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554) by 力久
'*              : Rev 17.9.25  売上伝票の明細表示における抽出条件の修正 by 松尾
'*              : Rev 19.4.23 No.19_007  イートアンド新受発注対応 by 松尾み
'*              : Rev 19.7.10  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 19.9.11  No.19_024  納品明細書の検索項目追加2(s-1003) by 藤本
'*              : Rev 23.4.28  V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'*              : Rev 23.6.8  V2A9-72 FC請求の適格請求書対応（s-1017） by 鷺山
'*              : Rev 23.7.3  V2A9-464 適格請求書事業者管理機能の追加（s-1213） by 吉田
'*              : Rev 24.1.11 V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 森口
'*              : Rev 24.3.4  V2A9-935 適格請求書発行事業者情報 登録仕様の変更（s-1285）by 伊藤
'************************************************************************
    Dim xSql
    Dim xTemp
    Dim xTempArray
    Dim xIdx
    Dim xUriageDate_Column
    Dim xMeisaiCalc_Column

    Dim xTankaColumnName
    Dim xKingakuColumnName
    Dim xNouhinDate_Column

	If vDenpyoType = P_CON_DENPYO_TABLE_NYUSHUKKAYOTEI Then
	    '--*入出荷予定伝票の場合
        xTankaColumnName = "店舗仕入単価"
        xKingakuColumnName = "店舗仕入金額"
        xUriageDate_Column = "[TBL_HF].[精算仕入日]"
        xNouhinDate_Column = "[TBL_HF].[仕入日]"
        xMeisaiCalc_Column = "[TBL_MF].[仕入数量]"
    Else
	    '--*売上伝票の場合
        xTankaColumnName = "店舗売上単価"
        xKingakuColumnName = "店舗売上金額"
        xUriageDate_Column = "[TBL_HF].[売上日]"
        xNouhinDate_Column = "[TBL_HF].[出荷日]"
        xMeisaiCalc_Column = "[TBL_MF].[売上数量]"
    End If
    
    xSql = " SELECT "
    '--【共通項目】-------------------------------------
    xSql = xSql & " ? AS SESSIONID"
        Call rParameterList.AddVarchar(apstrSessionID,20)	    'SESSIONID…Varchar(20)
    xSql = xSql & ",? AS 作成日付"
        Call rParameterList.AddVarchar(apstrWkCreateTime,19)	'作成日付…Varchar(19)
    xSql = xSql & ",? AS サーバー名"
        Call rParameterList.AddVarchar(apstrServerName,20)	    'サーバー名…Varchar(20)
    xSql = xSql & ",[TBL_HF].[企業CD]"
    xSql = xSql & ",[M_企業].[企業名称]  "
    xSql = xSql & ",ISNULL([M_取引設定].[FCｵｰﾅｰ企業名称表示区分], 0) AS FCオーナー企業名優先ﾌﾗｸﾞ"
    xSql = xSql & ",[M_店舗].[FCｵｰﾅｰ企業CD]"
    xSql = xSql & ",CASE WHEN ISNULL([M_取引設定].[FCｵｰﾅｰ企業名称表示区分],0) = 1 THEN [M_FC企業].[企業名称] ELSE '' END AS FCｵｰﾅｰ企業名 "
    xSql = xSql & ",[TBL_HF].[店舗CD]"
    xSql = xSql & ",[M_店舗].[店舗名称]"
	xSql = xSql & ",[TBL_HF].[部門CD]"
	xSql = xSql & ",[M_部門].[部門名称]"
	'*
	xSql = xSql & ",[TBL_HF].[企業伝票番号] AS 伝票番号"
	xSql = xSql & ",[TBL_HF].[伝票区分]"
	xSql = xSql & ",[TBL_HF].[仕入先CD]"
	xSql = xSql & ",[M_仕入先].[仕入先名称]"
	xSql = xSql & ",[TBL_HF].[仕入先営業所CD] AS 営業所CD"
	xSql = xSql & ",ISNULL([M_取引設定_営業所情報].[営業所名称], [M_仕入先営業所].[営業所名称]) AS 営業所名 "
	'**
	If vDenpyoType = P_CON_DENPYO_TABLE_NYUSHUKKAYOTEI Then
	'--*入出荷予定伝票の場合
	    xSql = xSql & ",[TBL_HF].[精算仕入日] AS 売上日"
	Else
	'--*売上伝票の場合
	    xSql = xSql & ",[TBL_HF].[売上日] AS 売上日"
	End If
	xSql = xSql & ",[TBL_HF].[発注日] AS 発注日"
	xSql = xSql & ", " & xNouhinDate_Column & " AS 納品日"
	xSql = xSql & ",[TBL_MF].[行番号] AS 行番号"
	xSql = xSql & ",[TBL_MF].[企業食材CD]"
	xSql = xSql & ",[M_企業食材].[企業食材名称] "
	xSql = xSql & ",[TBL_MF].[業者食材CD]"
	xSql = xSql & ",[M_業者企業食材].[業者食材名称] "
	xSql = xSql & ",[M_業者企業食材].[規格]"
	xSql = xSql & ",IsNull(S_ﾄｰﾎｰ発注伝票付加情報MF.発注単位数, [M_業者企業食材].[発注入数]) AS 入数"
	xSql = xSql & ",[TBL_MF].[発注数量]"
	xSql = xSql & ",IsNull(RTRIM(LTRIM(S_ﾄｰﾎｰ発注伝票付加情報MF.発注単位)), (SELECT 単位名称 FROM M_単位 WHERE 単位CD=M_業者企業食材.発注単位)) AS 発注単位"
	xSql = xSql & ",(SELECT 単位名称 FROM M_単位 WHERE 単位CD=M_業者企業食材.単価単位) AS 単位"
	xSql = xSql & ",CASE WHEN [TBL_HF].[伝票区分] = 1 THEN -[TBL_MF].[出荷数量] ELSE [TBL_MF].[出荷数量] END AS 納品数量"
    If vTargetTable = P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE Then '[SVJ_納品明細書k_通常伝票][SVJ_納品明細書k]の場合に登録
        xSql = xSql & "   , CASE WHEN dbo.fn_GetGetsudo(" & xUriageDate_Column &",[M_企業仕入先].[締日],1) < [M_企業仕入先].[消費税計算方法切替月度] "
        xSql = xSql & "          THEN [TBL_MF].[" & xTankaColumnName &"] "
        xSql = xSql & "          ELSE CASE WHEN [M_企業仕入先].[消費税計算方法区分] = 1 THEN [TBL_MF].[店舗税抜単価] "
        xSql = xSql & "                    WHEN [M_企業仕入先].[消費税計算方法区分] = 2 THEN [TBL_MF].[店舗税抜単価] + [TBL_MF].[店舗単価消費税] "
        xSql = xSql & "                    ELSE 0 "
        xSql = xSql & "               END "
        xSql = xSql & "     END AS [単価] "
        xSql = xSql & "   , CASE WHEN [TBL_HF].[伝票区分] = 1 THEN -1 ELSE 1 END * "
        xSql = xSql & "     CASE "
        '                        インボイス非対応計算の場合
        '                        　⇒明細金額そのまま（内税込）
        xSql = xSql & "          WHEN dbo.fn_GetGetsudo(" & xUriageDate_Column &",[M_企業仕入先].[締日],1) < [M_企業仕入先].[消費税計算方法切替月度] "
        xSql = xSql & "          THEN [TBL_MF].[" & xKingakuColumnName &"] "
        '                        インボイス対応計算（税抜積上）で内税食材の場合
        '                        　⇒税抜金額を計算 
        xSql = xSql & "          WHEN [M_企業仕入先].[消費税計算方法区分] = 1 AND [TBL_MF].[消費税区分] = 1"
        xSql = xSql & "          THEN dbo.fn_金額計算_整数端数処理([TBL_MF].[店舗税抜単価] * " & xMeisaiCalc_Column & ", [M_企業仕入先].[合計端数桁数], [M_企業仕入先].[合計端数処理区分]) "
        '                        インボイス対応計算（税込積上）で外税食材の場合
        '                        　⇒内税金額を計算 
        xSql = xSql & "          WHEN [M_企業仕入先].[消費税計算方法区分] = 2 AND [TBL_MF].[消費税区分] = 0"
        xSql = xSql & "          THEN dbo.fn_金額計算_整数端数処理(([TBL_MF].[店舗税抜単価] + [TBL_MF].[店舗単価消費税]) * " & xMeisaiCalc_Column & ", [M_企業仕入先].[合計端数桁数], [M_企業仕入先].[合計端数処理区分]) "
        '                        上記以外
        '                        　⇒明細金額そのまま（計算方法と明細金額が一致）
        xSql = xSql & "          ELSE [TBL_MF].[" & xKingakuColumnName &"] "
        xSql = xSql & "      END AS [食材合計金額] "
    Else
	    xSql = xSql & ",[TBL_MF].[" & xTankaColumnName &"] AS 単価"
	    xSql = xSql & ",CASE WHEN [TBL_HF].[伝票区分]=1 THEN -[TBL_MF].[" & xKingakuColumnName &"] ELSE [TBL_MF].[" & xKingakuColumnName &"] END AS 食材合計金額" 
    End If

    '[M_企業仕入先].[消費税計算方法切替月度]以降は、[TBL_HF].[店舗伝票金額_内税込]の値が「税抜」「税込」に変わるため、
    '「内税消費税込み」を出すのに、[TBL_HF].[店舗伝票金額_内税込]は使用できない。
    If vTargetTable = P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE Then '[SVJ_納品明細書k_通常伝票][SVJ_納品明細書k]の場合に登録
        xSql = xSql & ", CASE WHEN dbo.fn_GetGetsudo(" & xUriageDate_Column &",[M_企業仕入先].[締日], 1) < [M_企業仕入先].[消費税計算方法切替月度] "
        xSql = xSql & "       THEN [TBL_HF].[店舗伝票金額_外税消費税]"
        xSql = xSql & "       ELSE [TBL_HF].[店舗伝票金額_外税消費税] + [TBL_HF].[店舗伝票金額_内税消費税]"
        xSql = xSql & "   END AS 消費税"
        xSql = xSql & ",[TBL_HF].[店舗伝票金額_内税込] AS 合計金額"
    Else
        xSql = xSql & ", [TBL_HF].[店舗伝票金額_外税消費税] AS 消費税"
        xSql = xSql & ", [TBL_HF].[店舗伝票金額_内税込]     AS 合計金額 "
    End If
	'**** 
	xSql = xSql & ",[M_企業仕入先].[店舗仕入単価設定区分]"
    xSql = xSql & ",? AS 選択ﾌﾗｸﾞ"
        Call rParameterList.AddNumeric(cfIIf(apintAjaxShoriMode = P_CON_AJAX_PUBLISH_MODE Or apintAjaxShoriMode = P_CON_AJAX_PUBLISH_FROM_URIAGEDENPYO ,1,0),1,0)	    '選択ﾌﾗｸﾞ…Numeric(1,0) 
    '*****
	xSql = xSql & ",[TBL_HF].[伝票発行区分]"
	xSql = xSql & ",[TBL_HF].[更新ﾌﾗｸﾞ]"
	xSql = xSql & ",IsNull([TBL_HF].[配送ﾊﾟﾀｰﾝCD],-999) AS 配送ﾊﾟﾀｰﾝCD"
	xSql = xSql & ", CASE WHEN [TBL_HF].[配送ﾊﾟﾀｰﾝCD] IS NULL THEN ''"
	xSql = xSql & "       ELSE (CASE WHEN [TBL_HF].[配送ﾊﾟﾀｰﾝCD] = 0 THEN '基本配送'"
	xSql = xSql & "                  ELSE [M_仕入先配送ﾊﾟﾀｰﾝ].[配送ﾊﾟﾀｰﾝ名称] END)"
	xSql = xSql & " END AS 配送ﾊﾟﾀｰﾝ名称"
	
	If vintOutputForm = P_CON_OUTPUT_FORM_MEISAI_SINGLE Then
	'--【単票(SVJ_納品明細書_通常伝票)固有項目】-------------------------------------
        '***
        xSql = xSql & ",? AS 伝票判定区分"
            If vintHacchuKubun > 2 Then
                'FAX/不参加
                xTemp = 1
            Else
                'Web/WebDat/FTP発注
                xTemp = 0
            End If
            Call rParameterList.AddNumeric(xTemp,1,0)	    '伝票判定区分…Numeric(1,0)  
        xSql = xSql & ",CASE WHEN [TBL_HF].[伝票区分]=1 THEN -1 ELSE 1 END AS 伝票符号"
        xSql = xSql & ",[M_企業仕入先].[消費税計算区分] AS 税出力区分"
	    xSql = xSql & ",[TBL_HF].[店舗伝票金額_外税対象] AS 外税対象金額"
	    '****
	    xSql = xSql & ",[TBL_HF].[伝票金額_内税込]       AS 伝票金額"
	    '*****
        xSql = xSql & ",CASE WHEN [M_発注基本].[納品先使用ﾌﾗｸﾞ] = 1 THEN [M_納品先].[納品先CD] ELSE '' END AS 納品先CD"
	    xSql = xSql & ",CASE WHEN [M_発注基本].[納品先使用ﾌﾗｸﾞ] = 1 THEN [M_納品先].[納品先名称] ELSE '' END AS 納品先名称"
	    xSql = xSql & ",CASE WHEN [M_発注基本].[納品先使用ﾌﾗｸﾞ] = 1 THEN [M_納品先].[納品先住所] ELSE '' END AS 納品先住所"
	    
	    If vDenpyoType = P_CON_DENPYO_TABLE_NYUSHUKKAYOTEI Then
	        xSql = xSql & ", ''"
	    Else
	        xSql = xSql & ", (CASE WHEN IsNull([TBL_HF].[備考],'') = '' THEN '' ELSE '備考:' + [TBL_HF].[備考] + ' ' END)"
	    End If
	    xSql = xSql & " + (CASE WHEN IsNull(Wk_摘要文言_1.[摘要文言],'') = '' THEN '' ELSE '１:' +  Wk_摘要文言_1.[摘要文言] + '　' END) "
	    xSql = xSql & " + (CASE WHEN IsNull(Wk_摘要文言_2.[摘要文言],'') = '' THEN '' ELSE '２:' +  Wk_摘要文言_2.[摘要文言] + '　' END) "
	    xSql = xSql & " + (CASE WHEN IsNull(Wk_摘要文言_3.[摘要文言],'') = '' THEN '' ELSE '３:' + Wk_摘要文言_3.[摘要文言] + '　' END) "
	    xSql = xSql & " + (CASE WHEN IsNull(Wk_摘要文言_4.[摘要文言],'') = '' THEN '' ELSE '４:' + Wk_摘要文言_4.[摘要文言] + '　' END) "
	    xSql = xSql & " + (CASE WHEN IsNull(Wk_摘要文言_5.[摘要文言],'') = '' THEN '' ELSE '５:' + Wk_摘要文言_5.[摘要文言] + '　' END) "
	    xSql = xSql & " + (CASE WHEN IsNull(Wk_摘要文言_6.[摘要文言],'') = '' THEN '' ELSE '６:' + Wk_摘要文言_6.[摘要文言]  END) AS 備考・摘要文言"
	Else
	'--【一覧(SVJ_納品明細書)固有項目】-------------------------------------
	    '*
	    xSql = xSql & ","& P_CON_WK_NOHINMEISAI_DISPFLG_MEISAI & " AS 表示ﾌﾗｸﾞ"
	    xSql = xSql & ",0 AS 控ﾌﾗｸﾞ"
	    xSql = xSql & ",0 AS ﾍﾟｰｼﾞ数"
	    xSql = xSql & ",CASE WHEN IsNull(S_ﾄｰﾎｰ発注伝票付加情報MF.発注単位数, M_業者企業食材.発注入数)*[TBL_MF].発注数量=[TBL_MF].出荷数量 THEN 0 ELSE 1 END AS 違算ﾌﾗｸﾞ"
	    xSql = xSql & ",0 AS 会社名表示ﾌﾗｸﾞ"
	    xSql = xSql & ",[M_企業仕入先].[消費税計算区分]"
	    '**
	    xSql = xSql & ",[M_科目].[科目CD]"
	    xSql = xSql & ",[M_科目].[科目名称]"   
	    '****
	    xSql = xSql & ",[TBL_HF].[店舗伝票金額_税込] AS 税込金額 "
	    xSql = xSql & ", IsNull([M_摘要管理].[備考区分], 0) "
	    If vDenpyoType = P_CON_DENPYO_TABLE_NYUSHUKKAYOTEI Then
	        xSql = xSql & ", '' AS 備考"
	    Else
	        xSql = xSql & ", [TBL_HF].[備考]"
	    End If
        xSql = xSql & ",1 AS 初回登録ﾌﾗｸﾞ"
	End If	
    
    If vTargetTable = P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE Then '[SVJ_納品明細書k_通常伝票][SVJ_納品明細書k]の場合に登録
    
        xSql = xSql & "   , CASE WHEN [TBL_MF].[消費税区分] = 2 THEN 0 " '非課税
        xSql = xSql & "          ELSE CASE WHEN [TBL_MF].[消費税率区分] = 1 OR [TBL_HF].[旧税率ﾌﾗｸﾞ] = 1 "
        xSql = xSql & "                    THEN ISNULL([TBL_HF].[消費税率], 0) "
        xSql = xSql & "                    ELSE ISNULL([TBL_HF].[消費税率_軽減], 0) "
        xSql = xSql & "               END "
        xSql = xSql & "     END AS [税率] "
        xSql = xSql & "   , ISNULL([S_伝票明細備考].[明細備考], '') AS [出荷明細備考] "
        xSql = xSql & "   , CASE WHEN dbo.fn_GetGetsudo(" & xUriageDate_Column &",[M_企業仕入先].[締日],1) < [M_企業仕入先].[消費税計算方法切替月度] "
        xSql = xSql & "          THEN '単価' "
        xSql = xSql & "          ELSE CASE WHEN [M_企業仕入先].[消費税計算方法区分] = 1 THEN '税抜単価' "
        xSql = xSql & "                    WHEN [M_企業仕入先].[消費税計算方法区分] = 2 THEN '税込単価' "
        xSql = xSql & "                    ELSE '' "
        xSql = xSql & "               END "
        xSql = xSql & "     END AS [単価ラベル] "
        '合計金額
        xSql = xSql & "   , [TBL_HF].[店舗伝票金額_税抜]              AS [合計欄_税抜合計] "
        xSql = xSql & "   , [TBL_HF].[店舗伝票金額_消費税]            AS [合計欄_消費税] "
        xSql = xSql & "   , [TBL_HF].[店舗伝票金額_税込]              AS [合計欄_税込合計] "
        '旧税率                                                       
        xSql = xSql & "   , CASE WHEN " & xUriageDate_Column &" < [M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日] THEN 0 ELSE [TBL_HF].[店舗伝票金額_旧税率_税抜]      END AS [合計欄_旧税率_税抜合計] "
        xSql = xSql & "   , CASE WHEN " & xUriageDate_Column &" < [M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日] THEN 0 ELSE [TBL_HF].[店舗伝票金額_旧税率_消費税]    END AS [合計欄_旧税率_消費税] "
        xSql = xSql & "   , CASE WHEN " & xUriageDate_Column &" < [M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日] THEN 0 ELSE [TBL_HF].[店舗伝票金額_旧税率_税込]      END AS [合計欄_旧税率_税込合計] "
        xSql = xSql & "   , CASE WHEN " & xUriageDate_Column &" < [M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日] THEN 0 ELSE [TBL_HF].[店舗伝票金額_旧税率_内税対象] + [TBL_HF].[店舗伝票金額_旧税率_外税対象] END AS [合計欄_旧税率_内税込合計] "
        '軽減税率
        xSql = xSql & "   , [TBL_HF].[消費税率_軽減]                  AS [合計欄_軽減税率_税率値] "    
        xSql = xSql & "   , [TBL_HF].[店舗伝票金額_軽減税率_税抜]     AS [合計欄_軽減税率_税抜合計] "
        xSql = xSql & "   , [TBL_HF].[店舗伝票金額_軽減税率_消費税]   AS [合計欄_軽減税率_消費税] "
        xSql = xSql & "   , [TBL_HF].[店舗伝票金額_軽減税率_税込]     AS [合計欄_軽減税率_税込合計] "
        xSql = xSql & "   , [TBL_HF].[店舗伝票金額_軽減税率_内税対象] + [TBL_HF].[店舗伝票金額_軽減税率_外税対象] AS [合計欄_軽減税率_内税込合計] "
        '標準税率
        '軽減税率開始日より前の売上日では、旧税率は8%標準税率として登録
        xSql = xSql & "   , CASE WHEN " & xUriageDate_Column &" < [M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日] THEN 8 ELSE [TBL_HF].[消費税率] END AS [合計欄_標準税率_税率値] "    
        xSql = xSql & "   , CASE WHEN " & xUriageDate_Column &" < [M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日] THEN [TBL_HF].[店舗伝票金額_旧税率_税抜]   ELSE [TBL_HF].[店舗伝票金額_標準税率_税抜]    END AS [合計欄_標準税率_税抜合計] "
        xSql = xSql & "   , CASE WHEN " & xUriageDate_Column &" < [M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日] THEN [TBL_HF].[店舗伝票金額_旧税率_消費税] ELSE [TBL_HF].[店舗伝票金額_標準税率_消費税]  END AS [合計欄_標準税率_消費税] "
        xSql = xSql & "   , CASE WHEN " & xUriageDate_Column &" < [M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日] THEN [TBL_HF].[店舗伝票金額_旧税率_税込]   ELSE [TBL_HF].[店舗伝票金額_標準税率_税込]    END AS [合計欄_標準税率_税込合計] "
        xSql = xSql & "   , CASE WHEN " & xUriageDate_Column &" < [M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日] THEN [TBL_HF].[店舗伝票金額_旧税率_内税対象] + [TBL_HF].[店舗伝票金額_旧税率_外税対象] ELSE [TBL_HF].[店舗伝票金額_標準税率_内税対象] + [TBL_HF].[店舗伝票金額_標準税率_外税対象] END AS [合計欄_標準税率_内税込合計] "
        '非課税    
        xSql = xSql & "   , [TBL_HF].[店舗伝票金額_非課税対象]      AS [合計欄_非課税合計] "
        xSql = xSql & "   , [M_企業仕入先].[消費税計算方法区分] AS [消費税計算方法区分] "
        xSql = xSql & "   , LEFT(dbo.fn_GetGetsudoHanni2([M_企業仕入先].[消費税計算方法切替月度],[M_企業仕入先].[締日],1), 10) AS [消費税計算方法切替日] "
        If vintOutputForm = P_CON_OUTPUT_FORM_MEISAI_SINGLE Then
            '[SVJ_納品明細書k_通常伝票]
            xSql = xSql & "   , CASE "
            xSql = xSql & "          WHEN [M_企業仕入先].[消費税計算区分] = 1 "
            xSql = xSql & "               AND [M_企業仕入先].[適格請求書発行事業者登録番号出力区分] = 3 "
            xSql = xSql & "               AND [M_FC管理].[企業CD] IS NULL AND [M_FC管理].[FCｵｰﾅｰ企業CD] IS NULL "
            xSql = xSql & "               AND [M_FC管理2023].[企業CD] IS NULL AND [M_FC管理2023].[FCｵｰﾅｰ企業CD] IS NULL THEN "
            xSql = xSql & "                 CASE WHEN " & xUriageDate_Column & " >= M_企業仕入先.企業発行適格請求書_新事業者区分開始日 THEN"
			xSql = xSql & "                           CASE WHEN M_企業仕入先.企業発行適格請求書_新事業者区分 = 1 THEN"
			xSql = xSql & "                                     CASE "
			xSql = xSql & "                                          WHEN ? >= M_企業仕入先.企業発行適格請求書_事業者登録番号出力適用日 THEN M_企業仕入先.企業発行適格請求書_仕入先登録番号 "
			Call rParameterList.AddVarchar(xstrUriagebi_To,19)	'売上日To…Varchar(19)
			xSql = xSql & "                                          ELSE '' "
			xSql = xSql & "                                     END "
			xSql = xSql & "                                WHEN M_企業仕入先.企業発行適格請求書_新事業者区分 = 2 THEN '' "
			xSql = xSql & "                                WHEN M_企業仕入先.企業発行適格請求書_新事業者区分 = 0 THEN "
			xSql = xSql & "                                     CASE WHEN  " & xUriageDate_Column & " >= M_仕入先.新事業者区分開始日 THEN"
			xSql = xSql & "                                               CASE "
			xSql = xSql & "                                                    WHEN M_仕入先.新事業者区分 = 1 AND ? >= M_仕入先.事業者登録番号出力適用日 THEN M_仕入先.適格請求書発行事業者登録番号 "
			Call rParameterList.AddVarchar(xstrUriagebi_To,19)	'売上日To…Varchar(19)
			xSql = xSql & "                                                    ELSE '' "
			xSql = xSql & "                                               END "
			xSql = xSql & "                                          ELSE "
			xSql = xSql & "                                               CASE "
			xSql = xSql & "                                                    WHEN M_仕入先.事業者区分 = 1 AND ? >= M_仕入先.事業者登録番号出力適用日 THEN M_仕入先.適格請求書発行事業者登録番号 "
			Call rParameterList.AddVarchar(xstrUriagebi_To,19)	'売上日To…Varchar(19)
			xSql = xSql & "                                                    ELSE '' "
			xSql = xSql & "                                               END "
			xSql = xSql & "                                     END "
			xSql = xSql & "                           END "
			xSql = xSql & "                      ELSE "
			xSql = xSql & "                           CASE WHEN M_企業仕入先.企業発行適格請求書_事業者区分 = 1 THEN"
			xSql = xSql & "                                     CASE "
			xSql = xSql & "                                          WHEN ? >= M_企業仕入先.企業発行適格請求書_事業者登録番号出力適用日 THEN M_企業仕入先.企業発行適格請求書_仕入先登録番号 "
			Call rParameterList.AddVarchar(xstrUriagebi_To,19)	'売上日To…Varchar(19)
			xSql = xSql & "                                          ELSE '' "
			xSql = xSql & "                                     END "
			xSql = xSql & "                                WHEN M_企業仕入先.企業発行適格請求書_事業者区分 = 2 THEN '' "
			xSql = xSql & "                                WHEN M_企業仕入先.企業発行適格請求書_事業者区分 = 0 THEN "
			xSql = xSql & "                                     CASE WHEN " & xUriageDate_Column & " >= M_仕入先.新事業者区分開始日 THEN "
			xSql = xSql & "                                               CASE "
			xSql = xSql & "                                                    WHEN M_仕入先.新事業者区分 = 1 AND ? >= M_仕入先.事業者登録番号出力適用日 THEN M_仕入先.適格請求書発行事業者登録番号 "
			Call rParameterList.AddVarchar(xstrUriagebi_To,19)	'売上日To…Varchar(19)
			xSql = xSql & "                                                    ELSE '' "
			xSql = xSql & "                                               END "
			xSql = xSql & "                                          ELSE "
			xSql = xSql & "                                               CASE "
			xSql = xSql & "                                                    WHEN M_仕入先.事業者区分 = 1 AND ? >= M_仕入先.事業者登録番号出力適用日 THEN M_仕入先.適格請求書発行事業者登録番号 "
			Call rParameterList.AddVarchar(xstrUriagebi_To,19)	'売上日To…Varchar(19)
			xSql = xSql & "                                                    ELSE '' "
			xSql = xSql & "                                               END "
			xSql = xSql & "                                     END "
			xSql = xSql & "                           END "
			xSql = xSql & "                 END "
            xSql = xSql & "          ELSE '' "
            xSql = xSql & "     END AS [適格請求書発行事業者番号] "
            xSql = xSql & "   , ISNULL([TBL_HF].[返品元年月], '') AS [返品元年月] "
            xSql = xSql & "   , [TBL_HF].[旧税率ﾌﾗｸﾞ] AS [旧税率ﾌﾗｸﾞ] "

        Else
            '[SVJ_納品明細書k]
            xSql = xSql & "   , CASE WHEN ISNULL([TBL_HF].[返品元年月], '') <> ''"
            xSql = xSql & "          THEN '（返品元年月　' + LEFT([TBL_HF].[返品元年月], 4) + '年' + SUBSTRING([TBL_HF].[返品元年月], 6, 2) + '月）' "
            xSql = xSql & "          ELSE CASE WHEN [TBL_HF].旧税率ﾌﾗｸﾞ = 1 AND " & xUriageDate_Column &" >= [M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日] "
            xSql = xSql & "                    THEN '（旧税率　' + LEFT(" & xNouhinDate_Column &", 4) + '年' + SUBSTRING(" & xNouhinDate_Column &", 6, 2) + '月' + RIGHT(" & xNouhinDate_Column &", 2) + '日' + '納品）' "
            xSql = xSql & "                    ELSE '' "
            xSql = xSql & "               END "
            xSql = xSql & "     END AS [伝票補足] "
            xSql = xSql & "   , CASE WHEN [M_企業仕入先].[消費税計算区分] = 1 "
            xSql = xSql & "                 AND " & xUriageDate_Column & " >= [M_ｺﾝﾄﾛｰﾙ].[適格請求書開始日] "
            xSql = xSql & "          THEN '※インボイスとして利用することはできません。' "
            xSql = xSql & "          ELSE '' "
            xSql = xSql & "     END AS [インボイス利用不可文言] "
        End If
    End If
    
    'M_配送ﾙｰﾄﾊﾟﾀｰﾝJOIN時は配送ﾙｰﾄCD,優先順位を、非JOIN時は9999をセット
    If xstrHaisouRouteGroup <> "" And xstrHaisouRouteGroup <> "0" And xstrHaisouRoute <> "99999" Then
	    xSql = xSql & ",[M_配送ﾙｰﾄﾊﾟﾀｰﾝ].[配送ﾙｰﾄCD] AS 表示順用配送ﾙｰﾄCD "
	    xSql = xSql & ",[M_配送ﾙｰﾄﾊﾟﾀｰﾝ].[優先順位]  AS 表示順用優先順位 "
    Else
	    xSql = xSql & ",9999 AS [表示順用配送ﾙｰﾄCD]"
	    xSql = xSql & ",9999 AS [表示順用優先順位]"
    End If	
    
    If vDenpyoType = P_CON_DENPYO_TABLE_NYUSHUKKAYOTEI Then
        'FROM
        xSql = xSql & "  FROM [VS_入出荷予定伝票HF] AS TBL_HF WITH (NOLOCK)"
        '==JOIN==
        '---S_入出荷予定伝票MF
        xSql = xSql & "  LEFT JOIN [S_入出荷予定伝票MF] AS TBL_MF WITH (NOLOCK)"
        xSql = xSql & "    ON [TBL_HF].[企業CD]       = [TBL_MF].[企業CD]"
        xSql = xSql & "   AND [TBL_HF].[企業伝票番号] = [TBL_MF].[企業伝票番号]"
    Else
        'FROM
        xSql = xSql & "  FROM [VS_売上伝票HF] AS TBL_HF WITH (NOLOCK)"
        '==JOIN==
        '---S_売上伝票MF
        xSql = xSql & "  LEFT JOIN [S_売上伝票MF] AS TBL_MF WITH (NOLOCK)"
        xSql = xSql & "    ON [TBL_HF].[企業CD]       = [TBL_MF].[企業CD]"
        xSql = xSql & "   AND [TBL_HF].[企業伝票番号] = [TBL_MF].[企業伝票番号]"
    End If
    '---M_仕入先配送ﾊﾟﾀｰﾝ
    xSql = xSql & "  LEFT JOIN [M_仕入先配送ﾊﾟﾀｰﾝ] WITH (NOLOCK)"
    xSql = xSql & "    ON [TBL_HF].[企業CD] = [M_仕入先配送ﾊﾟﾀｰﾝ].[企業CD]"
    xSql = xSql & "   AND [TBL_HF].[仕入先CD] = [M_仕入先配送ﾊﾟﾀｰﾝ].[仕入先CD]"
    xSql = xSql & "   AND [TBL_HF].[配送ﾊﾟﾀｰﾝCD] = [M_仕入先配送ﾊﾟﾀｰﾝ].[配送ﾊﾟﾀｰﾝCD]"
    '---M_企業
    xSql = xSql & " INNER JOIN [M_企業] WITH (NOLOCK)"
    xSql = xSql & "    ON [TBL_HF].[企業CD]=[M_企業].[企業CD]"
    '---M_店舗
    xSql = xSql & " INNER JOIN [M_店舗] WITH (NOLOCK)"
    xSql = xSql & "    ON [TBL_HF].[企業CD] = [M_店舗].[企業CD]"
    xSql = xSql & "   AND [TBL_HF].[店舗CD] = [M_店舗].[店舗CD]"
	'---M_企業(FC企業名取得用)
	xSql = xSql & "  LEFT JOIN [M_企業] AS M_FC企業 WITH (NOLOCK)"
	xSql = xSql & "    ON [M_店舗].[FCｵｰﾅｰ企業CD] = M_FC企業.[企業CD]"
    '---M_部門
    xSql = xSql & "  LEFT JOIN [M_部門] WITH (NOLOCK)"
    xSql = xSql & "    ON [TBL_HF].[企業CD] = [M_部門].[企業CD]"
    xSql = xSql & "   AND [TBL_HF].[店舗CD] = [M_部門].[店舗CD]"
    xSql = xSql & "   AND [TBL_HF].[部門CD] = [M_部門].[部門CD]"
    '---M_企業仕入先
    xSql = xSql & " INNER JOIN [M_企業仕入先] WITH (NOLOCK)"
    xSql = xSql & "    ON [TBL_HF].[企業CD] = [M_企業仕入先].[企業CD]"
    xSql = xSql & "   AND [TBL_HF].[仕入先CD] = [M_企業仕入先].[仕入先CD]"
    '---M_仕入先
    xSql = xSql & " INNER JOIN [M_仕入先] WITH (NOLOCK)"
    xSql = xSql & "    ON [TBL_HF].[仕入先CD] = [M_仕入先].[仕入先CD]"
    '---M_仕入先営業所
    xSql = xSql & "  LEFT JOIN [M_仕入先営業所] WITH (NOLOCK)"
    xSql = xSql & "    ON [TBL_HF].[仕入先CD] = [M_仕入先営業所].[仕入先CD]"
    xSql = xSql & "   AND [TBL_HF].[仕入先営業所CD] = [M_仕入先営業所].[営業所CD]"
    '---M_仕入先営業所
    xSql = xSql & "  LEFT JOIN [M_仕入先営業所設定] WITH (NOLOCK)"
    xSql = xSql & "    ON [TBL_HF].[企業CD] = [M_仕入先営業所設定].[企業CD]"
    xSql = xSql & "   AND [TBL_HF].[仕入先CD] = [M_仕入先営業所設定].[仕入先CD]"
    xSql = xSql & "   AND [TBL_HF].[店舗CD] = [M_仕入先営業所設定].[店舗CD]"
    '---M_企業食材
    xSql = xSql & " INNER JOIN [M_企業食材] WITH (NOLOCK)"
    xSql = xSql & "    ON [TBL_MF].[企業CD] = [M_企業食材].[企業CD]"
    xSql = xSql & "   AND [TBL_MF].[企業食材CD] = [M_企業食材].[企業食材CD]"
    '---M_業者企業食材
    xSql = xSql & "  LEFT JOIN [M_業者企業食材] WITH (NOLOCK)"
    xSql = xSql & "    ON [TBL_HF].[仕入先CD] = [M_業者企業食材].[業者CD]"
    xSql = xSql & "   AND [TBL_MF].[業者食材CD] = [M_業者企業食材].[業者食材CD]"
    xSql = xSql & "   AND [TBL_MF].[企業CD] = [M_業者企業食材].[企業CD]"
    xSql = xSql & "   AND [TBL_MF].[企業食材CD] = [M_業者企業食材].[企業食材CD]"
    '---S_ﾄｰﾎｰ発注伝票付加情報MF
    xSql = xSql & "  LEFT JOIN [S_ﾄｰﾎｰ発注伝票付加情報MF] WITH (NOLOCK)"
    xSql = xSql & "    ON [TBL_HF].[企業CD] = [S_ﾄｰﾎｰ発注伝票付加情報MF].[企業CD]"
    xSql = xSql & "   AND [TBL_HF].[企業伝票番号] = [S_ﾄｰﾎｰ発注伝票付加情報MF].[企業伝票番号]"
    xSql = xSql & "   AND [TBL_MF].[行番号] = [S_ﾄｰﾎｰ発注伝票付加情報MF].[行番号]"
    xSql = xSql & "   AND RTRIM(LTRIM([S_ﾄｰﾎｰ発注伝票付加情報MF].[発注単位])) <> '' "
    '---M_FC管理
    xSql = xSql & "  LEFT JOIN [M_FC管理] WITH (NOLOCK)"
    xSql = xSql & "    ON [TBL_HF].[企業CD] = [M_FC管理].[FCｵｰﾅｰ企業CD]"
    '---M_FC管理2023
    xSql = xSql & "  LEFT JOIN [M_FC管理2023] WITH (NOLOCK)"
    xSql = xSql & "    ON [TBL_HF].[企業CD] = [M_FC管理2023].[FCｵｰﾅｰ企業CD]"
    If vintOutputForm = P_CON_OUTPUT_FORM_MEISAI_SINGLE Then
        '--納品先情報取得
	    xSql = xSql & "   LEFT JOIN [M_発注基本] WITH (NOLOCK) "
	    xSql = xSql & "     ON [TBL_HF].[企業CD] = [M_発注基本].[企業CD]  "
	    xSql = xSql & "   LEFT JOIN [M_納品先部門関連付け] WITH (NOLOCK) "
	    xSql = xSql & "     ON [TBL_HF].[企業CD] = [M_納品先部門関連付け].[企業CD]"
	    xSql = xSql & "    AND [TBL_HF].[店舗CD] = [M_納品先部門関連付け].[店舗CD]"
	    xSql = xSql & "    AND [TBL_HF].[部門CD] = [M_納品先部門関連付け].[部門CD]"
	    xSql = xSql & "   LEFT JOIN [M_納品先] WITH (NOLOCK) "
	    xSql = xSql & "     ON [M_納品先部門関連付け].[企業CD] = [M_納品先].[企業CD]"
	    xSql = xSql & "    AND [M_納品先部門関連付け].[納品先CD] = [M_納品先].[納品先CD]"
	    '--表示用摘要文言取得
       For xIdx = 1 To 6            
            If vDenpyoType = P_CON_DENPYO_TABLE_NYUSHUKKAYOTEI Then
	            xSql = xSql & " LEFT LOOP JOIN [S_入出荷予定伝票MF] AS Wk_摘要文言_" & xIdx & " WITH (NOLOCK) "
            Else
	            xSql = xSql & " LEFT LOOP JOIN [S_売上伝票MF] AS Wk_摘要文言_" & xIdx & " WITH (NOLOCK) "
            End If
            xSql = xSql & "  ON [TBL_MF].[企業CD]       = Wk_摘要文言_" & xIdx & ".[企業CD] "
            xSql = xSql & " AND [TBL_MF].[企業伝票番号] = Wk_摘要文言_" & xIdx & ".[企業伝票番号] "
            xSql = xSql & " AND Wk_摘要文言_" & xIdx & ".[行番号] = " & xIdx 
        Next
    Else
        xSql = xSql & "   LEFT JOIN [M_摘要管理] WITH (NOLOCK) "
        xSql = xSql & "     ON [TBL_HF].[企業CD] = [M_摘要管理].[企業CD] "
        xSql = xSql & "    AND [TBL_HF].[仕入先CD] = [M_摘要管理].[仕入先CD] "
        xSql = xSql & "   INNER JOIN [M_科目] WITH (NOLOCK) "
        xSql = xSql & "     ON [TBL_HF].[企業CD] = [M_科目].[企業CD]"
        xSql = xSql & "    AND [TBL_HF].[科目CD] = [M_科目].[科目CD] " 
    End If
    xSql = xSql & "   LEFT JOIN [M_取引設定] WITH (NOLOCK) "
    xSql = xSql & "     ON [TBL_HF].[企業CD] = [M_取引設定].[企業CD] "
    xSql = xSql & "    AND [TBL_HF].[仕入先CD] = [M_取引設定].[仕入先CD] "
    xSql = xSql & "   LEFT JOIN [M_取引設定_営業所情報] WITH (NOLOCK) "
    xSql = xSql & "     ON [TBL_HF].[企業CD] = [M_取引設定_営業所情報].[企業CD] "
    xSql = xSql & "    AND [TBL_HF].[仕入先CD] = [M_取引設定_営業所情報].[仕入先CD] "
    xSql = xSql & "    AND [TBL_HF].[仕入先営業所CD] = [M_取引設定_営業所情報].[営業所CD] "
    xSql = xSql & "   INNER JOIN [M_ｺﾝﾄﾛｰﾙ] WITH (NOLOCK) "
    xSql = xSql & "  ON [M_ｺﾝﾄﾛｰﾙ].ID       = 1 "
    
    '---S_伝票明細備考
    If vTargetTable = P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE Then '[SVJ_納品明細書k_通常伝票][SVJ_納品明細書k]の場合に登録
        xSql = xSql & "   LEFT JOIN [S_伝票明細備考] WITH (NOLOCK) "
        xSql = xSql & "  ON [S_伝票明細備考].企業CD       = [TBL_MF].[企業CD] "
        xSql = xSql & " AND [S_伝票明細備考].企業伝票番号 = [TBL_MF].[企業伝票番号] "
        xSql = xSql & " AND [S_伝票明細備考].行番号       = [TBL_MF].[行番号] " 
    End If
    
    '配送ルートグループが選択されていてかつ配送ルート指定が「未設定店舗」でない場合に配送ルート関連テーブルをJOIN
    If xstrHaisouRouteGroup <> "" And xstrHaisouRouteGroup <> "0" And xstrHaisouRoute <> "99999" Then
        xSql = xSql & "   INNER JOIN M_配送ﾙｰﾄﾊﾟﾀｰﾝ WITH (NOLOCK) "
        xSql = xSql & "      ON M_配送ﾙｰﾄﾊﾟﾀｰﾝ.仕入先CD  = TBL_HF.仕入先CD "
        xSql = xSql & "     AND M_配送ﾙｰﾄﾊﾟﾀｰﾝ.営業所CD  = TBL_HF.仕入先営業所CD "
        xSql = xSql & "     AND M_配送ﾙｰﾄﾊﾟﾀｰﾝ.企業CD    = TBL_HF.企業CD "
        xSql = xSql & "     AND M_配送ﾙｰﾄﾊﾟﾀｰﾝ.店舗CD    = TBL_HF.店舗CD "
        If xstrHaisouRoute <> "0" Then
            xSql = xSql & "     AND M_配送ﾙｰﾄﾊﾟﾀｰﾝ.配送ﾙｰﾄCD = ? "
            Call rParameterList.AddNumeric(xstrHaisouRoute, 4, 0)	        '配送ﾙｰﾄCD:Numeric(4, 0)   
        End If
        xSql = xSql & "     INNER JOIN [M_配送ﾙｰﾄ設定] WITH (NOLOCK) "
        xSql = xSql & "       ON [M_配送ﾙｰﾄ設定].[仕入先CD] = [M_配送ﾙｰﾄﾊﾟﾀｰﾝ].[仕入先CD] "
        xSql = xSql & "      AND [M_配送ﾙｰﾄ設定].[営業所CD] = [M_配送ﾙｰﾄﾊﾟﾀｰﾝ].[営業所CD] "
        xSql = xSql & "      AND [M_配送ﾙｰﾄ設定].[配送ﾙｰﾄCD] = [M_配送ﾙｰﾄﾊﾟﾀｰﾝ].[配送ﾙｰﾄCD] "
        xSql = xSql & "      AND [M_配送ﾙｰﾄ設定].[配送ﾙｰﾄｸﾞﾙｰﾌﾟCD] = ? "
        Call rParameterList.AddNumeric(xstrHaisouRouteGroup, 4, 0)	        '配送ﾙｰﾄｸﾞﾙｰﾌﾟCD:Numeric(4, 0)
    End If
    
    'WHERE
	xSql = xSql & " WHERE [TBL_HF].[仕入先CD] = ? "
	    Call rParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
	If xlngKigyo <> 0 Then  '企業選択有り
	    xSql = xSql & "   AND [TBL_HF].[企業CD] = ? "
	        Call rParameterList.AddNumeric(xlngKigyo, 8, 0)	                '企業CD:Numeric(8, 0) 
	End If
	If apintAjaxShoriMode = P_CON_AJAX_PUBLISH_FROM_URIAGEDENPYO Then
		xSql = xSql & "   AND [TBL_HF].[企業伝票番号] = ? "
		Call rParameterList.AddNumeric(aplngDenpyoNumber, 8, 0)	    '伝票番号…numeric(8,0)  
	Else
		If apEigyoshoResultFlg Then
			'営業所セレクトボックスが存在する場合
			If CStr(xlngSelectEigyosho) = CStr(G_CON_S_ALL_EIGYOSHO) Then
				'営業所セレクトで"全ての営業所"を選択の場合
				'　トーホー発注グループ利用企業仕入先→全営業所×全店で取引が発生しうるため、対象企業仕入先は全て抽出
				xSql = xSql & "   AND (    [M_企業仕入先].[ﾄｰﾎｰ発注グループ利用フラグ] = 1"
				xSql = xSql & "         OR [TBL_HF].[仕入先営業所CD] = ? "
				Call rParameterList.AddNumeric(apintLogonEigyoshoCd, 4, 0)	'ログオン営業所CD:Numeric(4, 0)
				If apintLogonEigyoshoCd = 0 Then
					'営業所なしユーザの場合
					xSql = xSql & "         OR [M_仕入先].[営業所無しユーザ全営業所操作フラグ] = 1"
				End If
				xSql = xSql & "       )"
			Else
				'営業所セレクトで"全ての営業所"以外を選択の場合
				xSql = xSql & "   AND [TBL_HF].[仕入先営業所CD] = ? "
				Call rParameterList.AddNumeric(xlngSelectEigyosho, 4, 0)	'選択営業所CD:Numeric(4, 0)
				If xlngSelectEigyosho <> apintLogonEigyoshoCd Then
					'選択営業所とログオン営業所が異なる場合
					xSql = xSql & "   AND (    [M_企業仕入先].[ﾄｰﾎｰ発注グループ利用フラグ] = 1"
					If apintLogonEigyoshoCd = 0 Then
						xSql = xSql & "         OR [M_仕入先].[営業所無しユーザ全営業所操作フラグ] = 1"
					End If
					xSql = xSql & "       )"
				End If
			End If
		Else
			'営業所セレクトボックスが存在しない場合
			xSql = xSql & "   AND [TBL_HF].[仕入先営業所CD] = ? "
			Call rParameterList.AddNumeric(apintLogonEigyoshoCd, 4, 0)	'ログオン営業所CD:Numeric(4, 0)
		End If
	    If xintKamoku <> 0 Then	'選択科目有り
		    xSql = xSql & "   AND [TBL_HF].[科目CD] = ? "
		        Call rParameterList.AddNumeric(xintKamoku, 4, 0)	            '科目CD:Numeric(8, 0)
	    End If
    
        '出荷金額
        If apDenshiChoboFlg Then
            If xstrSyukkaKingakuFrom <> "0" Then
		        xSql = xSql & "   AND [TBL_HF].[店舗伝票金額_内税込] >= ? "
		        Call rParameterList.AddNumeric(xstrSyukkaKingakuFrom, 8, 0)	            '出荷金額:Numeric(8, 0)
            End If
            If xstrSyukkaKingakuTo <> "0" Then
		        xSql = xSql & "   AND [TBL_HF].[店舗伝票金額_内税込] <= ? "
		        Call rParameterList.AddNumeric(xstrSyukkaKingakuFrom, 8, 0)	            '出荷金額:Numeric(8, 0)
            End If
        End If

	    If apintAjaxShoriMode = P_CON_AJAX_PUBLISH_MODE Or xintDenpyoPublishKubun <> P_CON_DENPYO_PUBLISH_ALL Then
	        xSql = xSql & "   AND [TBL_HF].[伝票発行区分] = ?"
                If apintAjaxShoriMode = P_CON_AJAX_MEISAI_MODE Then
	                Call rParameterList.AddNumeric(xintDenpyoPublishKubun,1,0)	    '伝票発行区分…Numeric(1,0)
	            Else
	                '発行コマンドボタン押下時は未発行のものを出力
	                Call rParameterList.AddNumeric(P_CON_DENPYO_PUBLISH_NOTYET,1,0)	'伝票発行区分…Numeric(1,0)
	            End If
	    End If
	    If xstrHaisouPattern <> "-999" Then '選択配送ﾊﾟﾀｰﾝ有り
	        xTempArray = Split(xstrHaisouPattern,",")
            xSql = xSql & "   AND [TBL_HF].配送ﾊﾟﾀｰﾝCD IN ("
            For xIdx = 0 To UBound(xTempArray)
                If xIdx > 0 Then
                    xSql = xSql & ", "
	            End If
	            xSql = xSql & "?"
	            Call rParameterList.AddNumeric(cfTryCInt(xTempArray(xIdx),0), 4, 0)	        '配送ﾊﾟﾀｰﾝCD:Numeric(4, 0)    
	        Next
	        xSql = xSql & ")"
	    End If
    	
        If xstrTenpo <> 0 Then  '店舗選択有り
            xTempArray = Split(xstrTenpo,",")
            xSql = xSql & "   AND [TBL_HF].店舗CD IN ("
            For xIdx = 0 To UBound(xTempArray)
                If xIdx > 0 Then
                    xSql = xSql & ", "
		        End If
		        xSql = xSql & "?"
		        Call rParameterList.AddNumeric(cfTryCInt(xTempArray(xIdx),0), 4, 0)	        '店舗CD:Numeric(4, 0)    
		    Next
		    xSql = xSql & ")"
        End If

        If vDenpyoType = P_CON_DENPYO_TABLE_NYUSHUKKAYOTEI Then
            '--*入出荷予定伝票の場合
            xSql = xSql & "   AND [TBL_HF].精算仕入日 BETWEEN ? AND ? "
        Else
            '--*売上伝票の場合
            xSql = xSql & "   AND [TBL_HF].売上日 BETWEEN ? AND ? "
        End If
	    Call rParameterList.AddVarchar(xstrUriagebi_From,19)	'売上日From…Varchar(19)
	    Call rParameterList.AddVarchar(xstrUriagebi_To,19)	'売上日To…Varchar(19)
	End If
    
    '旧フォーマットの日付検索条件は
    '検索条件：日付From ～ 「軽減税率開始日月度開始日」 - 1日
    '新フォーマットの日付検索条件は
    '検索条件：「軽減税率開始日月度開始日」 ～ 検索条件：日付To
    '例：検索条件：日付「2019/09/01 ～ 2019/10/31」　軽減税率開始日「2019/10/01」　締日「15」
    '旧フォーマット日付条件「2019/09/01 ～ 2019/09/15」
    '新フォーマット日付条件「2019/09/16 ～ 2019/10/31」
    If vDenpyoType = P_CON_DENPYO_TABLE_NYUSHUKKAYOTEI Then
        '--*入出荷予定伝票の場合
        If vTargetTable = P_CON_SHORI_TARGET_TABLE_BEFORE_REDUCE Then
            xSql = xSql & "   AND [TBL_HF].精算仕入日 < LEFT(dbo.fn_GetGetsudoHanni2(LEFT(M_ｺﾝﾄﾛｰﾙ.軽減税率開始日, 7),[M_企業仕入先].[締日],1), 10) "
        Else
            xSql = xSql & "   AND [TBL_HF].精算仕入日 >= LEFT(dbo.fn_GetGetsudoHanni2(LEFT(M_ｺﾝﾄﾛｰﾙ.軽減税率開始日, 7),[M_企業仕入先].[締日],1), 10) "
        End If
    Else
        '--*売上伝票の場合
        If vTargetTable = P_CON_SHORI_TARGET_TABLE_BEFORE_REDUCE Then
            xSql = xSql & "   AND [TBL_HF].売上日 < LEFT(dbo.fn_GetGetsudoHanni2(LEFT(M_ｺﾝﾄﾛｰﾙ.軽減税率開始日, 7),[M_企業仕入先].[締日],1), 10) "
        Else
            xSql = xSql & "   AND [TBL_HF].売上日 >= LEFT(dbo.fn_GetGetsudoHanni2(LEFT(M_ｺﾝﾄﾛｰﾙ.軽減税率開始日, 7),[M_企業仕入先].[締日],1), 10) "
        End If
    End If

    '伝票の絞り込み

    Select Case xintDenpyoFilter
    Case P_CON_DENPYO_FILTER_ORDER_INPUT
        '--*発注入力分
        xSql = xSql & "   AND [TBL_HF].発注日 <> '' "
    Case P_CON_DENPYO_FILTER_NEW
        '--*新規伝票(追加伝票+返品伝票)
        xSql = xSql & "   AND [TBL_HF].発注日 = '' "
    Case P_CON_DENPYO_FILTER_ADD
        '--*追加伝票
        xSql = xSql & "   AND [TBL_HF].伝票区分 = 0 "
        xSql = xSql & "   AND [TBL_HF].発注日 = '' "
    Case P_CON_DENPYO_FILTER_RETURNS
        '--*返品伝票
        xSql = xSql & "   AND [TBL_HF].伝票区分 = 1 "
    End Select
    
    '[配送ルート未設定店舗]の絞り込み
    If xstrHaisouRoute = "99999" Then
        xSql = xSql & "   AND NOT EXISTS ( "
        xSql = xSql & "     SELECT * "
        xSql = xSql & "     FROM [M_配送ﾙｰﾄﾊﾟﾀｰﾝ] WITH (NOLOCK) "
        xSql = xSql & "     INNER JOIN [M_配送ﾙｰﾄ設定] WITH (NOLOCK) "
        xSql = xSql & "       ON [M_配送ﾙｰﾄ設定].[仕入先CD] = [M_配送ﾙｰﾄﾊﾟﾀｰﾝ].[仕入先CD] "
        xSql = xSql & "      AND [M_配送ﾙｰﾄ設定].[営業所CD] = [M_配送ﾙｰﾄﾊﾟﾀｰﾝ].[営業所CD] "
        xSql = xSql & "      AND [M_配送ﾙｰﾄ設定].[配送ﾙｰﾄCD] = [M_配送ﾙｰﾄﾊﾟﾀｰﾝ].[配送ﾙｰﾄCD] "
        xSql = xSql & "      AND [M_配送ﾙｰﾄ設定].[配送ﾙｰﾄｸﾞﾙｰﾌﾟCD] = ? "
        Call rParameterList.AddNumeric(xstrHaisouRouteGroup, 4, 0)	        '配送ﾙｰﾄｸﾞﾙｰﾌﾟCD:Numeric(4, 0)
        xSql = xSql & "     WHERE [M_配送ﾙｰﾄﾊﾟﾀｰﾝ].[仕入先CD] = [TBL_HF].[仕入先CD] "
        xSql = xSql & "       AND [M_配送ﾙｰﾄﾊﾟﾀｰﾝ].[営業所CD] = [TBL_HF].[仕入先営業所CD] "
        xSql = xSql & "       AND [M_配送ﾙｰﾄﾊﾟﾀｰﾝ].[企業CD]   = [TBL_HF].[企業CD] "
        xSql = xSql & "       AND [M_配送ﾙｰﾄﾊﾟﾀｰﾝ].[店舗CD]   = [TBL_HF].[店舗CD] "
        xSql = xSql & "   ) "
    End If

    ' 参照不可店舗を除く
	xSql = xSql & "     AND NOT EXISTS ("
	xSql = xSql & "       SELECT * FROM [M_仕入先ユーザ参照不可店舗] WITH(NOLOCK)"
	xSql = xSql & "       WHERE [M_仕入先ユーザ参照不可店舗].[参照不可企業CD] = [TBL_HF].[企業CD]"
	xSql = xSql & "       AND [M_仕入先ユーザ参照不可店舗].[参照不可店舗CD] IN (0, [TBL_HF].[店舗CD])"
	xSql = xSql & "       AND [M_仕入先ユーザ参照不可店舗].[企業CD] = ?"
    Call rParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    xSql = xSql & "       AND [M_仕入先ユーザ参照不可店舗].[ﾕｰｻﾞID] = ?"
    Call rParameterList.AddVarchar(apstrLogonUserId, 8)		        'ユーザID 
	xSql = xSql & " )"
	
	afCreateSearchSubQuery = xSql
    
End Function


Function afCreateSearchSubQuery_DenshiChobo(ByVal vDenpyoType, ByVal vintHacchuKubun, ByVal vintOutputForm, ByVal vTargetTable, ByRef rParameterList)
'************************************************************************
'*  関数名      : Function afCreateSearchSubQuery_DenshiChobo() 
'*  機能概要    : 検索SQLのｻﾌﾞｸｴﾘを作成する
'*  引数        : ByVal vDenpyoType         : 伝票(1:入出荷予定伝票 2:売上伝票)(IN)
'*              : ByVal vintHacchuKubun     : 発注区分(IN)
'*              : ByVal vintOutputForm      : 出力形式(IN)
'*              : ByVal vTargetTable        : 登録対象テーブル(IN)
'*              : ByRef rParameterList      : パラメータリスト(OUT)
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴　  : Rev 24.11.14 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257）   by 山下
'************************************************************************
    Dim xSql
    Dim xTemp
    Dim xTempArray
    Dim xIdx
    Dim xUriageDate_Column
    Dim xNouhinDate_Column


	If vDenpyoType = P_CON_DENPYO_TABLE_NYUSHUKKAYOTEI Then
	    '--*入出荷予定伝票の場合
        xUriageDate_Column = "[TBL_HF].[精算仕入日]"
        xNouhinDate_Column = "[TBL_HF].[仕入日]"
    Else
	    '--*売上伝票の場合
        xUriageDate_Column = "[TBL_HF].[売上日]"
        xNouhinDate_Column = "[TBL_HF].[出荷日]"
    End If
    
    
    xSql = " SELECT "
    '--【共通項目】-------------------------------------
    xSql = xSql & " ? AS SESSIONID"
        Call rParameterList.AddVarchar(apstrSessionID,20)	    'SESSIONID…Varchar(20)
    xSql = xSql & ",? AS 作成日付"
        Call rParameterList.AddVarchar(apstrWkCreateTime,19)	'作成日付…Varchar(19)
    xSql = xSql & ",? AS サーバー名"
        Call rParameterList.AddVarchar(apstrServerName,20)	    'サーバー名…Varchar(20)
    xSql = xSql & ",[TBL_HF].[企業CD]"
    xSql = xSql & ",[M_企業].[企業名称]  "
    xSql = xSql & ",ISNULL([M_取引設定].[FCｵｰﾅｰ企業名称表示区分], 0) AS FCオーナー企業名優先ﾌﾗｸﾞ"
    xSql = xSql & ",[M_店舗].[FCｵｰﾅｰ企業CD]"
    xSql = xSql & ",CASE WHEN ISNULL([M_取引設定].[FCｵｰﾅｰ企業名称表示区分],0) = 1 THEN [M_FC企業].[企業名称] ELSE '' END AS FCｵｰﾅｰ企業名 "
    xSql = xSql & ",[TBL_HF].[店舗CD]"
    xSql = xSql & ",[M_店舗].[店舗名称]"
	xSql = xSql & ",[TBL_HF].[部門CD]"
	xSql = xSql & ",[M_部門].[部門名称]"
	'*
	xSql = xSql & ",[TBL_HF].[企業伝票番号] AS 伝票番号"
	xSql = xSql & ",[TBL_HF].[伝票区分]"
	xSql = xSql & ",[TBL_HF].[仕入先CD]"
	xSql = xSql & ",[M_仕入先].[仕入先名称]"
	xSql = xSql & ",[TBL_HF].[営業所CD] AS 営業所CD"
	xSql = xSql & ",ISNULL([M_取引設定_営業所情報].[営業所名称], [M_仕入先営業所].[営業所名称]) AS 営業所名 "
	xSql = xSql & "," & xUriageDate_Column &" AS 売上日"
	xSql = xSql & ",[TBL_HF].[発注日] AS 発注日"
	xSql = xSql & ", " & xNouhinDate_Column & " AS 納品日"
	xSql = xSql & ",[TBL_MF].[行番号] AS 行番号"
	xSql = xSql & ",[TBL_MF].[企業食材CD]"
	xSql = xSql & ",[M_企業食材].[企業食材名称] "
	xSql = xSql & ",[TBL_MF].[業者食材CD]"
	xSql = xSql & ",[M_業者企業食材].[業者食材名称] "
	xSql = xSql & ",[M_業者企業食材].[規格]"
	xSql = xSql & ",IsNull(S_ﾄｰﾎｰ発注伝票付加情報MF.発注単位数, [M_業者企業食材].[発注入数]) AS 入数"
	xSql = xSql & ",[TBL_MF].[発注数量]"
	xSql = xSql & ",IsNull(RTRIM(LTRIM(S_ﾄｰﾎｰ発注伝票付加情報MF.発注単位)), (SELECT 単位名称 FROM M_単位 WHERE 単位CD=M_業者企業食材.発注単位)) AS 発注単位"
	xSql = xSql & ",(SELECT 単位名称 FROM M_単位 WHERE 単位CD=M_業者企業食材.単価単位) AS 単位"
	xSql = xSql & ",CASE WHEN [TBL_HF].[伝票区分] = 1 THEN -[TBL_MF].[出荷数量] ELSE [TBL_MF].[出荷数量] END AS 納品数量"
    If vTargetTable = P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE Then '[SVJ_納品明細書k_通常伝票][SVJ_納品明細書k]の場合に登録
        xSql = xSql & "   , CASE WHEN dbo.fn_GetGetsudo(" & xUriageDate_Column &",[M_企業仕入先].[締日],1) < [M_企業仕入先].[消費税計算方法切替月度] "
        xSql = xSql & "          THEN [TBL_MF].[店舗売上単価] "
        xSql = xSql & "          ELSE CASE WHEN [M_企業仕入先].[消費税計算方法区分] = 1 THEN [TBL_MF].[店舗税抜単価] "
        xSql = xSql & "                    WHEN [M_企業仕入先].[消費税計算方法区分] = 2 THEN [TBL_MF].[店舗税抜単価] + [TBL_MF].[店舗単価消費税] "
        xSql = xSql & "                    ELSE 0 "
        xSql = xSql & "               END "
        xSql = xSql & "     END AS [単価] "
        xSql = xSql & "   , CASE WHEN [TBL_HF].[伝票区分] = 1 THEN -1 ELSE 1 END * "
        xSql = xSql & "     CASE "
        '                        インボイス非対応計算の場合
        '                        　⇒明細金額そのまま（内税込）
        xSql = xSql & "          WHEN dbo.fn_GetGetsudo(" & xUriageDate_Column &",[M_企業仕入先].[締日],1) < [M_企業仕入先].[消費税計算方法切替月度] "
        xSql = xSql & "          THEN [TBL_MF].[店舗売上金額] "
        '                        インボイス対応計算（税抜積上）で内税食材の場合
        '                        　⇒税抜金額を計算 
        xSql = xSql & "          WHEN [M_企業仕入先].[消費税計算方法区分] = 1 AND [TBL_MF].[消費税区分] = 1"
        xSql = xSql & "          THEN dbo.fn_金額計算_整数端数処理([TBL_MF].[店舗税抜単価] * [TBL_MF].[売上数量], [M_企業仕入先].[合計端数桁数], [M_企業仕入先].[合計端数処理区分]) "
        '                        インボイス対応計算（税込積上）で外税食材の場合
        '                        　⇒内税金額を計算 
        xSql = xSql & "          WHEN [M_企業仕入先].[消費税計算方法区分] = 2 AND [TBL_MF].[消費税区分] = 0"
        xSql = xSql & "          THEN dbo.fn_金額計算_整数端数処理(([TBL_MF].[店舗税抜単価] + [TBL_MF].[店舗単価消費税]) * [TBL_MF].[売上数量], [M_企業仕入先].[合計端数桁数], [M_企業仕入先].[合計端数処理区分]) "
        '                        上記以外
        '                        　⇒明細金額そのまま（計算方法と明細金額が一致）
        xSql = xSql & "          ELSE [TBL_MF].[店舗売上金額] "
        xSql = xSql & "      END AS [食材合計金額] "
    Else
	    xSql = xSql & ",[TBL_MF].[店舗売上単価] AS 単価"
	    xSql = xSql & ",CASE WHEN [TBL_HF].[伝票区分]=1 THEN -[TBL_MF].[店舗売上金額] ELSE [TBL_MF].[店舗売上金額] END AS 食材合計金額" 
    End If

    '[M_企業仕入先].[消費税計算方法切替月度]以降は、[TBL_HF].[店舗伝票金額_内税込]の値が「税抜」「税込」に変わるため、
    '「内税消費税込み」を出すのに、[TBL_HF].[店舗伝票金額_内税込]は使用できない。
    If vTargetTable = P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE Then '[SVJ_納品明細書k_通常伝票][SVJ_納品明細書k]の場合に登録
        xSql = xSql & ", CASE WHEN dbo.fn_GetGetsudo(" & xUriageDate_Column &",[M_企業仕入先].[締日], 1) < [M_企業仕入先].[消費税計算方法切替月度] "
        xSql = xSql & "       THEN [TBL_HF].[店舗伝票金額_外税消費税]"
        xSql = xSql & "       ELSE [TBL_HF].[店舗伝票金額_外税消費税] + [TBL_HF].[店舗伝票金額_内税消費税]"
        xSql = xSql & "   END AS 消費税"
        xSql = xSql & ",[TBL_HF].[店舗伝票金額_内税込] AS 合計金額"
    Else
        xSql = xSql & ", [TBL_HF].[店舗伝票金額_外税消費税] AS 消費税"
        xSql = xSql & ", [TBL_HF].[店舗伝票金額_内税込]     AS 合計金額 "
    End If
	'**** 
	xSql = xSql & ",[M_企業仕入先].[店舗仕入単価設定区分]"
    xSql = xSql & ",? AS 選択ﾌﾗｸﾞ"
        Call rParameterList.AddNumeric(cfIIf(apintAjaxShoriMode = P_CON_AJAX_PUBLISH_MODE Or apintAjaxShoriMode = P_CON_AJAX_PUBLISH_FROM_URIAGEDENPYO ,1,0),1,0)	    '選択ﾌﾗｸﾞ…Numeric(1,0) 
    '*****
	xSql = xSql & ",[TBL_HF].[伝票発行区分]"
	xSql = xSql & ",[TBL_HF].[更新ﾌﾗｸﾞ]"
	xSql = xSql & ",IsNull([TBL_HF].[配送ﾊﾟﾀｰﾝCD],-999) AS 配送ﾊﾟﾀｰﾝCD"
	xSql = xSql & ", CASE WHEN [TBL_HF].[配送ﾊﾟﾀｰﾝCD] IS NULL THEN ''"
	xSql = xSql & "       ELSE (CASE WHEN [TBL_HF].[配送ﾊﾟﾀｰﾝCD] = 0 THEN '基本配送'"
	xSql = xSql & "                  ELSE [M_仕入先配送ﾊﾟﾀｰﾝ].[配送ﾊﾟﾀｰﾝ名称] END)"
	xSql = xSql & " END AS 配送ﾊﾟﾀｰﾝ名称"
	
	If vintOutputForm = P_CON_OUTPUT_FORM_MEISAI_SINGLE Then
	'--【単票(SVJ_納品明細書_通常伝票)固有項目】-------------------------------------
        '***
        xSql = xSql & ",? AS 伝票判定区分"
            If vintHacchuKubun > 2 Then
                'FAX/不参加
                xTemp = 1
            Else
                'Web/WebDat/FTP発注
                xTemp = 0
            End If
            Call rParameterList.AddNumeric(xTemp,1,0)	    '伝票判定区分…Numeric(1,0)  
        xSql = xSql & ",CASE WHEN [TBL_HF].[伝票区分]=1 THEN -1 ELSE 1 END AS 伝票符号"
        xSql = xSql & ",[M_企業仕入先].[消費税計算区分] AS 税出力区分"
	    xSql = xSql & ",[TBL_HF].[店舗伝票金額_外税対象] AS 外税対象金額"
	    '****
	    xSql = xSql & ",[TBL_HF].[伝票金額_内税込]       AS 伝票金額"
	    '*****
        xSql = xSql & ",CASE WHEN [M_発注基本].[納品先使用ﾌﾗｸﾞ] = 1 THEN [M_納品先].[納品先CD] ELSE '' END AS 納品先CD"
	    xSql = xSql & ",CASE WHEN [M_発注基本].[納品先使用ﾌﾗｸﾞ] = 1 THEN [M_納品先].[納品先名称] ELSE '' END AS 納品先名称"
	    xSql = xSql & ",CASE WHEN [M_発注基本].[納品先使用ﾌﾗｸﾞ] = 1 THEN [M_納品先].[納品先住所] ELSE '' END AS 納品先住所"
	    
	    If vDenpyoType = P_CON_DENPYO_TABLE_NYUSHUKKAYOTEI Then
	        xSql = xSql & ", ''"
	    Else
	        xSql = xSql & ", (CASE WHEN IsNull([TBL_HF].[備考],'') = '' THEN '' ELSE '備考:' + [TBL_HF].[備考] + ' ' END)"
	    End If
	    xSql = xSql & " + (CASE WHEN IsNull(Wk_摘要文言_1.[摘要文言],'') = '' THEN '' ELSE '１:' +  Wk_摘要文言_1.[摘要文言] + '　' END) "
	    xSql = xSql & " + (CASE WHEN IsNull(Wk_摘要文言_2.[摘要文言],'') = '' THEN '' ELSE '２:' +  Wk_摘要文言_2.[摘要文言] + '　' END) "
	    xSql = xSql & " + (CASE WHEN IsNull(Wk_摘要文言_3.[摘要文言],'') = '' THEN '' ELSE '３:' + Wk_摘要文言_3.[摘要文言] + '　' END) "
	    xSql = xSql & " + (CASE WHEN IsNull(Wk_摘要文言_4.[摘要文言],'') = '' THEN '' ELSE '４:' + Wk_摘要文言_4.[摘要文言] + '　' END) "
	    xSql = xSql & " + (CASE WHEN IsNull(Wk_摘要文言_5.[摘要文言],'') = '' THEN '' ELSE '５:' + Wk_摘要文言_5.[摘要文言] + '　' END) "
	    xSql = xSql & " + (CASE WHEN IsNull(Wk_摘要文言_6.[摘要文言],'') = '' THEN '' ELSE '６:' + Wk_摘要文言_6.[摘要文言]  END) AS 備考・摘要文言"
	Else
	'--【一覧(SVJ_納品明細書)固有項目】-------------------------------------
	    '*
	    xSql = xSql & ","& P_CON_WK_NOHINMEISAI_DISPFLG_MEISAI & " AS 表示ﾌﾗｸﾞ"
	    xSql = xSql & ",0 AS 控ﾌﾗｸﾞ"
	    xSql = xSql & ",0 AS ﾍﾟｰｼﾞ数"
	    xSql = xSql & ",CASE WHEN IsNull(S_ﾄｰﾎｰ発注伝票付加情報MF.発注単位数, M_業者企業食材.発注入数)*[TBL_MF].発注数量=[TBL_MF].出荷数量 THEN 0 ELSE 1 END AS 違算ﾌﾗｸﾞ"
	    xSql = xSql & ",0 AS 会社名表示ﾌﾗｸﾞ"
	    xSql = xSql & ",[M_企業仕入先].[消費税計算区分]"
	    '**
	    xSql = xSql & ",[M_科目].[科目CD]"
	    xSql = xSql & ",[M_科目].[科目名称]"   
	    '****
	    xSql = xSql & ",[TBL_HF].[店舗伝票金額_税込] AS 税込金額 "
	    xSql = xSql & ", IsNull([M_摘要管理].[備考区分], 0) "
	    If vDenpyoType = P_CON_DENPYO_TABLE_NYUSHUKKAYOTEI Then
	        xSql = xSql & ", '' AS 備考"
	    Else
	        xSql = xSql & ", [TBL_HF].[備考]"
	    End If
        xSql = xSql & ",1 AS 初回登録ﾌﾗｸﾞ"
	End If	
    
    If vTargetTable = P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE Then '[SVJ_納品明細書k_通常伝票][SVJ_納品明細書k]の場合に登録
    
        xSql = xSql & "   , CASE WHEN [TBL_MF].[消費税区分] = 2 THEN 0 " '非課税
        xSql = xSql & "          ELSE CASE WHEN [TBL_MF].[消費税率区分] = 1 OR [TBL_HF].[旧税率ﾌﾗｸﾞ] = 1 "
        xSql = xSql & "                    THEN ISNULL([TBL_HF].[消費税率], 0) "
        xSql = xSql & "                    ELSE ISNULL([TBL_HF].[消費税率_軽減], 0) "
        xSql = xSql & "               END "
        xSql = xSql & "     END AS [税率] "
        xSql = xSql & "   , ISNULL([S_伝票明細備考].[明細備考], '') AS [出荷明細備考] "
        xSql = xSql & "   , CASE WHEN dbo.fn_GetGetsudo(" & xUriageDate_Column &",[M_企業仕入先].[締日],1) < [M_企業仕入先].[消費税計算方法切替月度] "
        xSql = xSql & "          THEN '単価' "
        xSql = xSql & "          ELSE CASE WHEN [M_企業仕入先].[消費税計算方法区分] = 1 THEN '税抜単価' "
        xSql = xSql & "                    WHEN [M_企業仕入先].[消費税計算方法区分] = 2 THEN '税込単価' "
        xSql = xSql & "                    ELSE '' "
        xSql = xSql & "               END "
        xSql = xSql & "     END AS [単価ラベル] "
        '合計金額
        xSql = xSql & "   , [TBL_HF].[店舗伝票金額_税抜]              AS [合計欄_税抜合計] "
        xSql = xSql & "   , [TBL_HF].[店舗伝票金額_消費税]            AS [合計欄_消費税] "
        xSql = xSql & "   , [TBL_HF].[店舗伝票金額_税込]              AS [合計欄_税込合計] "
        '旧税率                                                       
        xSql = xSql & "   , CASE WHEN " & xUriageDate_Column &" < [M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日] THEN 0 ELSE [TBL_HF].[店舗伝票金額_旧税率_税抜]      END AS [合計欄_旧税率_税抜合計] "
        xSql = xSql & "   , CASE WHEN " & xUriageDate_Column &" < [M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日] THEN 0 ELSE [TBL_HF].[店舗伝票金額_旧税率_消費税]    END AS [合計欄_旧税率_消費税] "
        xSql = xSql & "   , CASE WHEN " & xUriageDate_Column &" < [M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日] THEN 0 ELSE [TBL_HF].[店舗伝票金額_旧税率_税込]      END AS [合計欄_旧税率_税込合計] "
        xSql = xSql & "   , CASE WHEN " & xUriageDate_Column &" < [M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日] THEN 0 ELSE [TBL_HF].[店舗伝票金額_旧税率_内税対象] + [TBL_HF].[店舗伝票金額_旧税率_外税対象] END AS [合計欄_旧税率_内税込合計] "
        '軽減税率
        xSql = xSql & "   , [TBL_HF].[消費税率_軽減]                  AS [合計欄_軽減税率_税率値] "    
        xSql = xSql & "   , [TBL_HF].[店舗伝票金額_軽減税率_税抜]     AS [合計欄_軽減税率_税抜合計] "
        xSql = xSql & "   , [TBL_HF].[店舗伝票金額_軽減税率_消費税]   AS [合計欄_軽減税率_消費税] "
        xSql = xSql & "   , [TBL_HF].[店舗伝票金額_軽減税率_税込]     AS [合計欄_軽減税率_税込合計] "
        xSql = xSql & "   , [TBL_HF].[店舗伝票金額_軽減税率_内税対象] + [TBL_HF].[店舗伝票金額_軽減税率_外税対象] AS [合計欄_軽減税率_内税込合計] "
        '標準税率
        '軽減税率開始日より前の売上日では、旧税率は8%標準税率として登録
        xSql = xSql & "   , CASE WHEN " & xUriageDate_Column &" < [M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日] THEN 8 ELSE [TBL_HF].[消費税率] END AS [合計欄_標準税率_税率値] "    
        xSql = xSql & "   , CASE WHEN " & xUriageDate_Column &" < [M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日] THEN [TBL_HF].[店舗伝票金額_旧税率_税抜]   ELSE [TBL_HF].[店舗伝票金額_標準税率_税抜]    END AS [合計欄_標準税率_税抜合計] "
        xSql = xSql & "   , CASE WHEN " & xUriageDate_Column &" < [M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日] THEN [TBL_HF].[店舗伝票金額_旧税率_消費税] ELSE [TBL_HF].[店舗伝票金額_標準税率_消費税]  END AS [合計欄_標準税率_消費税] "
        xSql = xSql & "   , CASE WHEN " & xUriageDate_Column &" < [M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日] THEN [TBL_HF].[店舗伝票金額_旧税率_税込]   ELSE [TBL_HF].[店舗伝票金額_標準税率_税込]    END AS [合計欄_標準税率_税込合計] "
        xSql = xSql & "   , CASE WHEN " & xUriageDate_Column &" < [M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日] THEN [TBL_HF].[店舗伝票金額_旧税率_内税対象] + [TBL_HF].[店舗伝票金額_旧税率_外税対象] ELSE [TBL_HF].[店舗伝票金額_標準税率_内税対象] + [TBL_HF].[店舗伝票金額_標準税率_外税対象] END AS [合計欄_標準税率_内税込合計] "
        '非課税  
        xSql = xSql & "   , [TBL_HF].[店舗伝票金額_非課税対象]      AS [合計欄_非課税合計] "
        xSql = xSql & "   , [M_企業仕入先].[消費税計算方法区分] AS [消費税計算方法区分] "
        xSql = xSql & "   , LEFT(dbo.fn_GetGetsudoHanni2([M_企業仕入先].[消費税計算方法切替月度],[M_企業仕入先].[締日],1), 10) AS [消費税計算方法切替日] "
        If vintOutputForm = P_CON_OUTPUT_FORM_MEISAI_SINGLE Then
            '[SVJ_納品明細書k_通常伝票]
            xSql = xSql & "   , CASE "
            xSql = xSql & "          WHEN [M_企業仕入先].[消費税計算区分] = 1 "
            xSql = xSql & "               AND [M_企業仕入先].[適格請求書発行事業者登録番号出力区分] = 3 "
            xSql = xSql & "               AND [M_FC管理].[企業CD] IS NULL AND [M_FC管理].[FCｵｰﾅｰ企業CD] IS NULL "
            xSql = xSql & "               AND [M_FC管理2023].[企業CD] IS NULL AND [M_FC管理2023].[FCｵｰﾅｰ企業CD] IS NULL THEN "
            xSql = xSql & "                 CASE WHEN " & xUriageDate_Column & " >= M_企業仕入先.企業発行適格請求書_新事業者区分開始日 THEN"
			xSql = xSql & "                           CASE WHEN M_企業仕入先.企業発行適格請求書_新事業者区分 = 1 THEN"
			xSql = xSql & "                                     CASE "
			xSql = xSql & "                                          WHEN ? >= M_企業仕入先.企業発行適格請求書_事業者登録番号出力適用日 THEN M_企業仕入先.企業発行適格請求書_仕入先登録番号 "
			Call rParameterList.AddVarchar(xstrUriagebi_To,19)	'売上日To…Varchar(19)
			xSql = xSql & "                                          ELSE '' "
			xSql = xSql & "                                     END "
			xSql = xSql & "                                WHEN M_企業仕入先.企業発行適格請求書_新事業者区分 = 2 THEN '' "
			xSql = xSql & "                                WHEN M_企業仕入先.企業発行適格請求書_新事業者区分 = 0 THEN "
			xSql = xSql & "                                     CASE WHEN  " & xUriageDate_Column & " >= M_仕入先.新事業者区分開始日 THEN"
			xSql = xSql & "                                               CASE "
			xSql = xSql & "                                                    WHEN M_仕入先.新事業者区分 = 1 AND ? >= M_仕入先.事業者登録番号出力適用日 THEN M_仕入先.適格請求書発行事業者登録番号 "
			Call rParameterList.AddVarchar(xstrUriagebi_To,19)	'売上日To…Varchar(19)
			xSql = xSql & "                                                    ELSE '' "
			xSql = xSql & "                                               END "
			xSql = xSql & "                                          ELSE "
			xSql = xSql & "                                               CASE "
			xSql = xSql & "                                                    WHEN M_仕入先.事業者区分 = 1 AND ? >= M_仕入先.事業者登録番号出力適用日 THEN M_仕入先.適格請求書発行事業者登録番号 "
			Call rParameterList.AddVarchar(xstrUriagebi_To,19)	'売上日To…Varchar(19)
			xSql = xSql & "                                                    ELSE '' "
			xSql = xSql & "                                               END "
			xSql = xSql & "                                     END "
			xSql = xSql & "                           END "
			xSql = xSql & "                      ELSE "
			xSql = xSql & "                           CASE WHEN M_企業仕入先.企業発行適格請求書_事業者区分 = 1 THEN"
			xSql = xSql & "                                     CASE "
			xSql = xSql & "                                          WHEN ? >= M_企業仕入先.企業発行適格請求書_事業者登録番号出力適用日 THEN M_企業仕入先.企業発行適格請求書_仕入先登録番号 "
			Call rParameterList.AddVarchar(xstrUriagebi_To,19)	'売上日To…Varchar(19)
			xSql = xSql & "                                          ELSE '' "
			xSql = xSql & "                                     END "
			xSql = xSql & "                                WHEN M_企業仕入先.企業発行適格請求書_事業者区分 = 2 THEN '' "
			xSql = xSql & "                                WHEN M_企業仕入先.企業発行適格請求書_事業者区分 = 0 THEN "
			xSql = xSql & "                                     CASE WHEN " & xUriageDate_Column & " >= M_仕入先.新事業者区分開始日 THEN "
			xSql = xSql & "                                               CASE "
			xSql = xSql & "                                                    WHEN M_仕入先.新事業者区分 = 1 AND ? >= M_仕入先.事業者登録番号出力適用日 THEN M_仕入先.適格請求書発行事業者登録番号 "
			Call rParameterList.AddVarchar(xstrUriagebi_To,19)	'売上日To…Varchar(19)
			xSql = xSql & "                                                    ELSE '' "
			xSql = xSql & "                                               END "
			xSql = xSql & "                                          ELSE "
			xSql = xSql & "                                               CASE "
			xSql = xSql & "                                                    WHEN M_仕入先.事業者区分 = 1 AND ? >= M_仕入先.事業者登録番号出力適用日 THEN M_仕入先.適格請求書発行事業者登録番号 "
			Call rParameterList.AddVarchar(xstrUriagebi_To,19)	'売上日To…Varchar(19)
			xSql = xSql & "                                                    ELSE '' "
			xSql = xSql & "                                               END "
			xSql = xSql & "                                     END "
			xSql = xSql & "                           END "
			xSql = xSql & "                 END "
            xSql = xSql & "          ELSE '' "
            xSql = xSql & "     END AS [適格請求書発行事業者番号] "
            xSql = xSql & "   , ISNULL([TBL_HF].[返品元年月], '') AS [返品元年月] "
            xSql = xSql & "   , [TBL_HF].[旧税率ﾌﾗｸﾞ] AS [旧税率ﾌﾗｸﾞ] "

        Else
            '[SVJ_納品明細書k]
            xSql = xSql & "   , CASE WHEN ISNULL([TBL_HF].[返品元年月], '') <> ''"
            xSql = xSql & "          THEN '（返品元年月　' + LEFT([TBL_HF].[返品元年月], 4) + '年' + SUBSTRING([TBL_HF].[返品元年月], 6, 2) + '月）' "
            xSql = xSql & "          ELSE CASE WHEN [TBL_HF].旧税率ﾌﾗｸﾞ = 1 AND " & xUriageDate_Column &" >= [M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日] "
            xSql = xSql & "                    THEN '（旧税率　' + LEFT(" & xNouhinDate_Column &", 4) + '年' + SUBSTRING(" & xNouhinDate_Column &", 6, 2) + '月' + RIGHT(" & xNouhinDate_Column &", 2) + '日' + '納品）' "
            xSql = xSql & "                    ELSE '' "
            xSql = xSql & "               END "
            xSql = xSql & "     END AS [伝票補足] "
            xSql = xSql & "   , CASE WHEN [M_企業仕入先].[消費税計算区分] = 1 "
            xSql = xSql & "                 AND " & xUriageDate_Column & " >= [M_ｺﾝﾄﾛｰﾙ].[適格請求書開始日] "
            xSql = xSql & "          THEN '※インボイスとして利用することはできません。' "
            xSql = xSql & "          ELSE '' "
            xSql = xSql & "     END AS [インボイス利用不可文言] "
        End If
    End If
    
    'M_配送ﾙｰﾄﾊﾟﾀｰﾝJOIN時は配送ﾙｰﾄCD,優先順位を、非JOIN時は9999をセット
    If xstrHaisouRouteGroup <> "" And xstrHaisouRouteGroup <> "0" And xstrHaisouRoute <> "99999" Then
	    xSql = xSql & ",[M_配送ﾙｰﾄﾊﾟﾀｰﾝ].[配送ﾙｰﾄCD] AS 表示順用配送ﾙｰﾄCD "
	    xSql = xSql & ",[M_配送ﾙｰﾄﾊﾟﾀｰﾝ].[優先順位]  AS 表示順用優先順位 "
    Else
	    xSql = xSql & ",9999 AS [表示順用配送ﾙｰﾄCD]"
	    xSql = xSql & ",9999 AS [表示順用優先順位]"
    End If	
    
    If vDenpyoType = P_CON_DENPYO_TABLE_NYUSHUKKAYOTEI Then
        'FROM
        xSql = xSql & "  FROM [VJ_電子帳簿データHF_納品明細書_入出荷予定伝票] AS TBL_HF WITH (NOLOCK)"
    Else
        'FROM
        xSql = xSql & "  FROM [VJ_電子帳簿データHF_納品明細書_売上伝票] AS TBL_HF WITH (NOLOCK)"
    End If
    '---J_電子帳簿データMF_納品明細書_仕入先
    xSql = xSql & "  LEFT JOIN [J_電子帳簿データMF_納品明細書_仕入先] AS TBL_MF WITH (NOLOCK)"
    xSql = xSql & "    ON [TBL_HF].[企業CD]       = [TBL_MF].[企業CD]"
    xSql = xSql & "   AND [TBL_HF].[企業伝票番号] = [TBL_MF].[企業伝票番号]"
    '---M_仕入先配送ﾊﾟﾀｰﾝ
    xSql = xSql & "  LEFT JOIN [M_仕入先配送ﾊﾟﾀｰﾝ] WITH (NOLOCK)"
    xSql = xSql & "    ON [TBL_HF].[企業CD] = [M_仕入先配送ﾊﾟﾀｰﾝ].[企業CD]"
    xSql = xSql & "   AND [TBL_HF].[仕入先CD] = [M_仕入先配送ﾊﾟﾀｰﾝ].[仕入先CD]"
    xSql = xSql & "   AND [TBL_HF].[配送ﾊﾟﾀｰﾝCD] = [M_仕入先配送ﾊﾟﾀｰﾝ].[配送ﾊﾟﾀｰﾝCD]"
    '---M_企業
    xSql = xSql & " INNER JOIN [M_企業] WITH (NOLOCK)"
    xSql = xSql & "    ON [TBL_HF].[企業CD]=[M_企業].[企業CD]"
    '---M_店舗
    xSql = xSql & " INNER JOIN [M_店舗] WITH (NOLOCK)"
    xSql = xSql & "    ON [TBL_HF].[企業CD] = [M_店舗].[企業CD]"
    xSql = xSql & "   AND [TBL_HF].[店舗CD] = [M_店舗].[店舗CD]"
	'---M_企業(FC企業名取得用)
	xSql = xSql & "  LEFT JOIN [M_企業] AS M_FC企業 WITH (NOLOCK)"
	xSql = xSql & "    ON [M_店舗].[FCｵｰﾅｰ企業CD] = M_FC企業.[企業CD]"
    '---M_部門
    xSql = xSql & "  LEFT JOIN [M_部門] WITH (NOLOCK)"
    xSql = xSql & "    ON [TBL_HF].[企業CD] = [M_部門].[企業CD]"
    xSql = xSql & "   AND [TBL_HF].[店舗CD] = [M_部門].[店舗CD]"
    xSql = xSql & "   AND [TBL_HF].[部門CD] = [M_部門].[部門CD]"
    '---M_企業仕入先
    xSql = xSql & " INNER JOIN [M_企業仕入先] WITH (NOLOCK)"
    xSql = xSql & "    ON [TBL_HF].[企業CD] = [M_企業仕入先].[企業CD]"
    xSql = xSql & "   AND [TBL_HF].[仕入先CD] = [M_企業仕入先].[仕入先CD]"
    '---M_仕入先
    xSql = xSql & " INNER JOIN [M_仕入先] WITH (NOLOCK)"
    xSql = xSql & "    ON [TBL_HF].[仕入先CD] = [M_仕入先].[仕入先CD]"
    '---M_仕入先営業所
    xSql = xSql & "  LEFT JOIN [M_仕入先営業所] WITH (NOLOCK)"
    xSql = xSql & "    ON [TBL_HF].[仕入先CD] = [M_仕入先営業所].[仕入先CD]"
    xSql = xSql & "   AND [TBL_HF].[営業所CD] = [M_仕入先営業所].[営業所CD]"
    '---M_仕入先営業所
    xSql = xSql & "  LEFT JOIN [M_仕入先営業所設定] WITH (NOLOCK)"
    xSql = xSql & "    ON [TBL_HF].[企業CD] = [M_仕入先営業所設定].[企業CD]"
    xSql = xSql & "   AND [TBL_HF].[仕入先CD] = [M_仕入先営業所設定].[仕入先CD]"
    xSql = xSql & "   AND [TBL_HF].[店舗CD] = [M_仕入先営業所設定].[店舗CD]"
    '---M_企業食材
    xSql = xSql & " INNER JOIN [M_企業食材] WITH (NOLOCK)"
    xSql = xSql & "    ON [TBL_MF].[企業CD] = [M_企業食材].[企業CD]"
    xSql = xSql & "   AND [TBL_MF].[企業食材CD] = [M_企業食材].[企業食材CD]"
    '---M_業者企業食材
    xSql = xSql & "  LEFT JOIN [M_業者企業食材] WITH (NOLOCK)"
    xSql = xSql & "    ON [TBL_HF].[仕入先CD] = [M_業者企業食材].[業者CD]"
    xSql = xSql & "   AND [TBL_MF].[業者食材CD] = [M_業者企業食材].[業者食材CD]"
    xSql = xSql & "   AND [TBL_MF].[企業CD] = [M_業者企業食材].[企業CD]"
    xSql = xSql & "   AND [TBL_MF].[企業食材CD] = [M_業者企業食材].[企業食材CD]"
    '---S_ﾄｰﾎｰ発注伝票付加情報MF
    xSql = xSql & "  LEFT JOIN [S_ﾄｰﾎｰ発注伝票付加情報MF] WITH (NOLOCK)"
    xSql = xSql & "    ON [TBL_HF].[企業CD] = [S_ﾄｰﾎｰ発注伝票付加情報MF].[企業CD]"
    xSql = xSql & "   AND [TBL_HF].[企業伝票番号] = [S_ﾄｰﾎｰ発注伝票付加情報MF].[企業伝票番号]"
    xSql = xSql & "   AND [TBL_MF].[行番号] = [S_ﾄｰﾎｰ発注伝票付加情報MF].[行番号]"
    xSql = xSql & "   AND RTRIM(LTRIM([S_ﾄｰﾎｰ発注伝票付加情報MF].[発注単位])) <> '' "
    '---M_FC管理
    xSql = xSql & "  LEFT JOIN [M_FC管理] WITH (NOLOCK)"
    xSql = xSql & "    ON [TBL_HF].[企業CD] = [M_FC管理].[FCｵｰﾅｰ企業CD]"
    '---M_FC管理2023
    xSql = xSql & "  LEFT JOIN [M_FC管理2023] WITH (NOLOCK)"
    xSql = xSql & "    ON [TBL_HF].[企業CD] = [M_FC管理2023].[FCｵｰﾅｰ企業CD]"
    If vintOutputForm = P_CON_OUTPUT_FORM_MEISAI_SINGLE Then
        '--納品先情報取得
	    xSql = xSql & "   LEFT JOIN [M_発注基本] WITH (NOLOCK) "
	    xSql = xSql & "     ON [TBL_HF].[企業CD] = [M_発注基本].[企業CD]  "
	    xSql = xSql & "   LEFT JOIN [M_納品先部門関連付け] WITH (NOLOCK) "
	    xSql = xSql & "     ON [TBL_HF].[企業CD] = [M_納品先部門関連付け].[企業CD]"
	    xSql = xSql & "    AND [TBL_HF].[店舗CD] = [M_納品先部門関連付け].[店舗CD]"
	    xSql = xSql & "    AND [TBL_HF].[部門CD] = [M_納品先部門関連付け].[部門CD]"
	    xSql = xSql & "   LEFT JOIN [M_納品先] WITH (NOLOCK) "
	    xSql = xSql & "     ON [M_納品先部門関連付け].[企業CD] = [M_納品先].[企業CD]"
	    xSql = xSql & "    AND [M_納品先部門関連付け].[納品先CD] = [M_納品先].[納品先CD]"
	    '--表示用摘要文言取得
       For xIdx = 1 To 6            
	        xSql = xSql & " LEFT LOOP JOIN [J_電子帳簿データMF_納品明細書_仕入先] AS Wk_摘要文言_" & xIdx & " WITH (NOLOCK) "
            xSql = xSql & "  ON [TBL_MF].[企業CD]       = Wk_摘要文言_" & xIdx & ".[企業CD] "
            xSql = xSql & " AND [TBL_MF].[企業伝票番号] = Wk_摘要文言_" & xIdx & ".[企業伝票番号] "
            xSql = xSql & " AND Wk_摘要文言_" & xIdx & ".[行番号] = " & xIdx 
        Next
    Else
        xSql = xSql & "   LEFT JOIN [M_摘要管理] WITH (NOLOCK) "
        xSql = xSql & "     ON [TBL_HF].[企業CD] = [M_摘要管理].[企業CD] "
        xSql = xSql & "    AND [TBL_HF].[仕入先CD] = [M_摘要管理].[仕入先CD] "
        xSql = xSql & "   INNER JOIN [M_科目] WITH (NOLOCK) "
        xSql = xSql & "     ON [TBL_HF].[企業CD] = [M_科目].[企業CD]"
        xSql = xSql & "    AND [TBL_HF].[科目CD] = [M_科目].[科目CD] " 
    End If
    xSql = xSql & "   LEFT JOIN [M_取引設定] WITH (NOLOCK) "
    xSql = xSql & "     ON [TBL_HF].[企業CD] = [M_取引設定].[企業CD] "
    xSql = xSql & "    AND [TBL_HF].[仕入先CD] = [M_取引設定].[仕入先CD] "
    xSql = xSql & "   LEFT JOIN [M_取引設定_営業所情報] WITH (NOLOCK) "
    xSql = xSql & "     ON [TBL_HF].[企業CD] = [M_取引設定_営業所情報].[企業CD] "
    xSql = xSql & "    AND [TBL_HF].[仕入先CD] = [M_取引設定_営業所情報].[仕入先CD] "
    xSql = xSql & "    AND [TBL_HF].[営業所CD] = [M_取引設定_営業所情報].[営業所CD] "
    xSql = xSql & "   INNER JOIN [M_ｺﾝﾄﾛｰﾙ] WITH (NOLOCK) "
    xSql = xSql & "  ON [M_ｺﾝﾄﾛｰﾙ].ID       = 1 "
    
    '---S_伝票明細備考
    If vTargetTable = P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE Then '[SVJ_納品明細書k_通常伝票][SVJ_納品明細書k]の場合に登録
        xSql = xSql & "   LEFT JOIN [S_伝票明細備考] WITH (NOLOCK) "
        xSql = xSql & "  ON [S_伝票明細備考].企業CD       = [TBL_MF].[企業CD] "
        xSql = xSql & " AND [S_伝票明細備考].企業伝票番号 = [TBL_MF].[企業伝票番号] "
        xSql = xSql & " AND [S_伝票明細備考].行番号       = [TBL_MF].[行番号] " 
    End If
    
    '配送ルートグループが選択されていてかつ配送ルート指定が「未設定店舗」でない場合に配送ルート関連テーブルをJOIN
    If xstrHaisouRouteGroup <> "" And xstrHaisouRouteGroup <> "0" And xstrHaisouRoute <> "99999" Then
        xSql = xSql & "   INNER JOIN M_配送ﾙｰﾄﾊﾟﾀｰﾝ WITH (NOLOCK) "
        xSql = xSql & "      ON M_配送ﾙｰﾄﾊﾟﾀｰﾝ.仕入先CD  = TBL_HF.仕入先CD "
        xSql = xSql & "     AND M_配送ﾙｰﾄﾊﾟﾀｰﾝ.営業所CD  = TBL_HF.営業所CD "
        xSql = xSql & "     AND M_配送ﾙｰﾄﾊﾟﾀｰﾝ.企業CD    = TBL_HF.企業CD "
        xSql = xSql & "     AND M_配送ﾙｰﾄﾊﾟﾀｰﾝ.店舗CD    = TBL_HF.店舗CD "
        If xstrHaisouRoute <> "0" Then
            xSql = xSql & "     AND M_配送ﾙｰﾄﾊﾟﾀｰﾝ.配送ﾙｰﾄCD = ? "
            Call rParameterList.AddNumeric(xstrHaisouRoute, 4, 0)	        '配送ﾙｰﾄCD:Numeric(4, 0)   
        End If
        xSql = xSql & "     INNER JOIN [M_配送ﾙｰﾄ設定] WITH (NOLOCK) "
        xSql = xSql & "       ON [M_配送ﾙｰﾄ設定].[仕入先CD] = [M_配送ﾙｰﾄﾊﾟﾀｰﾝ].[仕入先CD] "
        xSql = xSql & "      AND [M_配送ﾙｰﾄ設定].[営業所CD] = [M_配送ﾙｰﾄﾊﾟﾀｰﾝ].[営業所CD] "
        xSql = xSql & "      AND [M_配送ﾙｰﾄ設定].[配送ﾙｰﾄCD] = [M_配送ﾙｰﾄﾊﾟﾀｰﾝ].[配送ﾙｰﾄCD] "
        xSql = xSql & "      AND [M_配送ﾙｰﾄ設定].[配送ﾙｰﾄｸﾞﾙｰﾌﾟCD] = ? "
        Call rParameterList.AddNumeric(xstrHaisouRouteGroup, 4, 0)	        '配送ﾙｰﾄｸﾞﾙｰﾌﾟCD:Numeric(4, 0)
    End If
    
    'WHERE
	xSql = xSql & " WHERE [TBL_HF].[仕入先CD] = ? "
	    Call rParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
	If xlngKigyo <> 0 Then  '企業選択有り
	    xSql = xSql & "   AND [TBL_HF].[企業CD] = ? "
	        Call rParameterList.AddNumeric(xlngKigyo, 8, 0)	                '企業CD:Numeric(8, 0) 
	End If
	If apintAjaxShoriMode = P_CON_AJAX_PUBLISH_FROM_URIAGEDENPYO Then
		xSql = xSql & "   AND [TBL_HF].[企業伝票番号] = ? "
		Call rParameterList.AddNumeric(aplngDenpyoNumber, 8, 0)	    '伝票番号…numeric(8,0)  
	Else
		If apEigyoshoResultFlg Then
			'営業所セレクトボックスが存在する場合
			If CStr(xlngSelectEigyosho) = CStr(G_CON_S_ALL_EIGYOSHO) Then
				'営業所セレクトで"全ての営業所"を選択の場合
				'　トーホー発注グループ利用企業仕入先→全営業所×全店で取引が発生しうるため、対象企業仕入先は全て抽出
				xSql = xSql & "   AND (    [M_企業仕入先].[ﾄｰﾎｰ発注グループ利用フラグ] = 1"
				xSql = xSql & "         OR [TBL_HF].[営業所CD] = ? "
				Call rParameterList.AddNumeric(apintLogonEigyoshoCd, 4, 0)	'ログオン営業所CD:Numeric(4, 0)
				If apintLogonEigyoshoCd = 0 Then
					'営業所なしユーザの場合
					xSql = xSql & "         OR [M_仕入先].[営業所無しユーザ全営業所操作フラグ] = 1"
				End If
				xSql = xSql & "       )"
			Else
				'営業所セレクトで"全ての営業所"以外を選択の場合
				xSql = xSql & "   AND [TBL_HF].[営業所CD] = ? "
				Call rParameterList.AddNumeric(xlngSelectEigyosho, 4, 0)	'選択営業所CD:Numeric(4, 0)
				If xlngSelectEigyosho <> apintLogonEigyoshoCd Then
					'選択営業所とログオン営業所が異なる場合
					xSql = xSql & "   AND (    [M_企業仕入先].[ﾄｰﾎｰ発注グループ利用フラグ] = 1"
					If apintLogonEigyoshoCd = 0 Then
						xSql = xSql & "         OR [M_仕入先].[営業所無しユーザ全営業所操作フラグ] = 1"
					End If
					xSql = xSql & "       )"
				End If
			End If
		Else
			'営業所セレクトボックスが存在しない場合
			xSql = xSql & "   AND [TBL_HF].[営業所CD] = ? "
			Call rParameterList.AddNumeric(apintLogonEigyoshoCd, 4, 0)	'ログオン営業所CD:Numeric(4, 0)
		End If
	    If xintKamoku <> 0 Then	'選択科目有り
		    xSql = xSql & "   AND [TBL_HF].[科目CD] = ? "
		        Call rParameterList.AddNumeric(xintKamoku, 4, 0)	            '科目CD:Numeric(8, 0)
	    End If
    
        '出荷金額
        If apDenshiChoboFlg Then
            If xstrSyukkaKingakuFrom <> "0" Then
		        xSql = xSql & "   AND [TBL_HF].[店舗伝票金額_内税込] >= ? "
		        Call rParameterList.AddNumeric(xstrSyukkaKingakuFrom, 8, 0)	            '出荷金額:Numeric(8, 0)
            End If
            If xstrSyukkaKingakuTo <> "0" Then
		        xSql = xSql & "   AND [TBL_HF].[店舗伝票金額_内税込] <= ? "
		        Call rParameterList.AddNumeric(xstrSyukkaKingakuFrom, 8, 0)	            '出荷金額:Numeric(8, 0)
            End If
        End If

	    If apintAjaxShoriMode = P_CON_AJAX_PUBLISH_MODE Or xintDenpyoPublishKubun <> P_CON_DENPYO_PUBLISH_ALL Then
	        xSql = xSql & "   AND [TBL_HF].[伝票発行区分] = ?"
                If apintAjaxShoriMode = P_CON_AJAX_MEISAI_MODE Then
	                Call rParameterList.AddNumeric(xintDenpyoPublishKubun,1,0)	    '伝票発行区分…Numeric(1,0)
	            Else
	                '発行コマンドボタン押下時は未発行のものを出力
	                Call rParameterList.AddNumeric(P_CON_DENPYO_PUBLISH_NOTYET,1,0)	'伝票発行区分…Numeric(1,0)
	            End If
	    End If
	    If xstrHaisouPattern <> "-999" Then '選択配送ﾊﾟﾀｰﾝ有り
	        xTempArray = Split(xstrHaisouPattern,",")
            xSql = xSql & "   AND [TBL_HF].配送ﾊﾟﾀｰﾝCD IN ("
            For xIdx = 0 To UBound(xTempArray)
                If xIdx > 0 Then
                    xSql = xSql & ", "
	            End If
	            xSql = xSql & "?"
	            Call rParameterList.AddNumeric(cfTryCInt(xTempArray(xIdx),0), 4, 0)	        '配送ﾊﾟﾀｰﾝCD:Numeric(4, 0)    
	        Next
	        xSql = xSql & ")"
	    End If
    	
        If xstrTenpo <> 0 Then  '店舗選択有り
            xTempArray = Split(xstrTenpo,",")
            xSql = xSql & "   AND [TBL_HF].店舗CD IN ("
            For xIdx = 0 To UBound(xTempArray)
                If xIdx > 0 Then
                    xSql = xSql & ", "
		        End If
		        xSql = xSql & "?"
		        Call rParameterList.AddNumeric(cfTryCInt(xTempArray(xIdx),0), 4, 0)	        '店舗CD:Numeric(4, 0)    
		    Next
		    xSql = xSql & ")"
        End If
        
        xSql = xSql & "   AND " & xUriageDate_Column & " BETWEEN ? AND ? "
        
	    Call rParameterList.AddVarchar(xstrUriagebi_From,19)	'売上日From…Varchar(19)
	    Call rParameterList.AddVarchar(xstrUriagebi_To,19)	'売上日To…Varchar(19)
	End If
    
    '新フォーマットの日付検索条件は
    '検索条件：「軽減税率開始日月度開始日」 ～ 検索条件：日付To
    '例：検索条件：日付「2019/09/01 ～ 2019/10/31」　軽減税率開始日「2019/10/01」　締日「15」
    '新フォーマット日付条件「2019/09/16 ～ 2019/10/31」
    xSql = xSql & "   AND " & xUriageDate_Column & " >= LEFT(dbo.fn_GetGetsudoHanni2(LEFT(M_ｺﾝﾄﾛｰﾙ.軽減税率開始日, 7),[M_企業仕入先].[締日],1), 10) "

    '伝票の絞り込み

    Select Case xintDenpyoFilter
    Case P_CON_DENPYO_FILTER_ORDER_INPUT
        '--*発注入力分
        xSql = xSql & "   AND [TBL_HF].発注日 <> '' "
    Case P_CON_DENPYO_FILTER_NEW
        '--*新規伝票(追加伝票+返品伝票)
        xSql = xSql & "   AND [TBL_HF].発注日 = '' "
    Case P_CON_DENPYO_FILTER_ADD
        '--*追加伝票
        xSql = xSql & "   AND [TBL_HF].伝票区分 = 0 "
        xSql = xSql & "   AND [TBL_HF].発注日 = '' "
    Case P_CON_DENPYO_FILTER_RETURNS
        '--*返品伝票
        xSql = xSql & "   AND [TBL_HF].伝票区分 = 1 "
    End Select
    
    '[配送ルート未設定店舗]の絞り込み
    If xstrHaisouRoute = "99999" Then
        xSql = xSql & "   AND NOT EXISTS ( "
        xSql = xSql & "     SELECT * "
        xSql = xSql & "     FROM [M_配送ﾙｰﾄﾊﾟﾀｰﾝ] WITH (NOLOCK) "
        xSql = xSql & "     INNER JOIN [M_配送ﾙｰﾄ設定] WITH (NOLOCK) "
        xSql = xSql & "       ON [M_配送ﾙｰﾄ設定].[仕入先CD] = [M_配送ﾙｰﾄﾊﾟﾀｰﾝ].[仕入先CD] "
        xSql = xSql & "      AND [M_配送ﾙｰﾄ設定].[営業所CD] = [M_配送ﾙｰﾄﾊﾟﾀｰﾝ].[営業所CD] "
        xSql = xSql & "      AND [M_配送ﾙｰﾄ設定].[配送ﾙｰﾄCD] = [M_配送ﾙｰﾄﾊﾟﾀｰﾝ].[配送ﾙｰﾄCD] "
        xSql = xSql & "      AND [M_配送ﾙｰﾄ設定].[配送ﾙｰﾄｸﾞﾙｰﾌﾟCD] = ? "
        Call rParameterList.AddNumeric(xstrHaisouRouteGroup, 4, 0)	        '配送ﾙｰﾄｸﾞﾙｰﾌﾟCD:Numeric(4, 0)
        xSql = xSql & "     WHERE [M_配送ﾙｰﾄﾊﾟﾀｰﾝ].[仕入先CD] = [TBL_HF].[仕入先CD] "
        xSql = xSql & "       AND [M_配送ﾙｰﾄﾊﾟﾀｰﾝ].[営業所CD] = [TBL_HF].[営業所CD] "
        xSql = xSql & "       AND [M_配送ﾙｰﾄﾊﾟﾀｰﾝ].[企業CD]   = [TBL_HF].[企業CD] "
        xSql = xSql & "       AND [M_配送ﾙｰﾄﾊﾟﾀｰﾝ].[店舗CD]   = [TBL_HF].[店舗CD] "
        xSql = xSql & "   ) "
    End If

    ' 参照不可店舗を除く
	xSql = xSql & "     AND NOT EXISTS ("
	xSql = xSql & "       SELECT * FROM [M_仕入先ユーザ参照不可店舗] WITH(NOLOCK)"
	xSql = xSql & "       WHERE [M_仕入先ユーザ参照不可店舗].[参照不可企業CD] = [TBL_HF].[企業CD]"
	xSql = xSql & "       AND [M_仕入先ユーザ参照不可店舗].[参照不可店舗CD] IN (0, [TBL_HF].[店舗CD])"
	xSql = xSql & "       AND [M_仕入先ユーザ参照不可店舗].[企業CD] = ?"
    Call rParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    xSql = xSql & "       AND [M_仕入先ユーザ参照不可店舗].[ﾕｰｻﾞID] = ?"
    Call rParameterList.AddVarchar(apstrLogonUserId, 8)		        'ユーザID 
	xSql = xSql & " )"
	
	afCreateSearchSubQuery_DenshiChobo = xSql
    
End Function



Function afSelectDenpyoSumInfo(ByRef rSumInfo, ByVal vintOutputForm)
'************************************************************************
'*	関数名		: Function afSelectDenpyoSumInfo
'*	機能概要	: 伝票別税種別合計情報の取得
'*  引数        : ByRef rSumInfo                   : 伝票別税種別合計情報
'*              : ByVal vintOutputForm             : 出力形式
'*	戻り値		: True:成功、False:失敗
'*	備考		: 
'*  更新履歴　  : Rev 19.7.10  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList    
    Dim xDBResult
    
    afSelectDenpyoSumInfo = False
    
    Set xParameterList = New ParameterList
    
    xSql = xSql & " SELECT "
    xSql = xSql & "   企業CD "
    xSql = xSql & "   , SUM(合計金額) AS 合計金額 "
    xSql = xSql & "   , SUM(合計欄_税抜合計) AS 合計欄_税抜合計 "
    xSql = xSql & "   , SUM(合計欄_消費税) AS 合計欄_消費税 "
    xSql = xSql & "   , SUM(合計欄_税込合計) AS 合計欄_税込合計 "
    xSql = xSql & "   , SUM(合計欄_旧税率_税抜合計) AS 合計欄_旧税率_税抜合計 "
    xSql = xSql & "   , SUM(合計欄_旧税率_消費税) AS 合計欄_旧税率_消費税 "
    xSql = xSql & "   , SUM(合計欄_旧税率_税込合計) AS 合計欄_旧税率_税込合計 "
    xSql = xSql & "   , SUM(合計欄_旧税率_内税込合計) AS 合計欄_旧税率_内税込合計 "
    xSql = xSql & "   , MAX(CASE WHEN 合計欄_旧税率_税込合計 = 0 THEN 合計欄_軽減税率_税率値 ELSE 0 END) AS 合計欄_軽減税率_税率値 "
    xSql = xSql & "   , SUM(合計欄_軽減税率_税抜合計) AS 合計欄_軽減税率_税抜合計 "
    xSql = xSql & "   , SUM(合計欄_軽減税率_消費税) AS 合計欄_軽減税率_消費税 "
    xSql = xSql & "   , SUM(合計欄_軽減税率_税込合計) AS 合計欄_軽減税率_税込合計 "
    xSql = xSql & "   , SUM(合計欄_軽減税率_内税込合計) AS 合計欄_軽減税率_内税込合計 "
    xSql = xSql & "   , MAX(CASE WHEN 合計欄_旧税率_税込合計 = 0 THEN 合計欄_標準税率_税率値 ELSE 0 END) AS 合計欄_標準税率_税率値 "
    xSql = xSql & "   , SUM(合計欄_標準税率_税抜合計) AS 合計欄_標準税率_税抜合計 "
    xSql = xSql & "   , SUM(合計欄_標準税率_消費税) AS 合計欄_標準税率_消費税 "
    xSql = xSql & "   , SUM(合計欄_標準税率_税込合計) AS 合計欄_標準税率_税込合計 "
    xSql = xSql & "   , SUM(合計欄_標準税率_内税込合計) AS 合計欄_標準税率_内税込合計 "
    xSql = xSql & "   , SUM(合計欄_非課税合計) AS 合計欄_非課税合計 "
    xSql = xSql & "   , 消費税計算方法区分 "
    xSql = xSql & "   , 消費税計算方法切替日 "
    xSql = xSql & "   , 売上日 "
    If vintOutputForm = P_CON_OUTPUT_FORM_MEISAI_SINGLE Then
        xSql = xSql & "   , 伝票番号 "
        xSql = xSql & "   , 税出力区分 "
    Else
        xSql = xSql & "   , 消費税計算区分 "
        xSql = xSql & "   , 納品日 "
        xSql = xSql & "   , 店舗CD "
        xSql = xSql & "   , 部門CD "
        xSql = xSql & "   , 仕入先CD "
        xSql = xSql & "   , 営業所CD "
        If xintKaiPageHaisouPattern = 1 Then
            '--*配送ﾊﾟﾀｰﾝ毎に改ページする場合のみ
            xSql = xSql & ", 配送ﾊﾟﾀｰﾝCD "
        End If
    End If
    If vintOutputForm = P_CON_OUTPUT_FORM_MEISAI_SINGLE Then
        xSql = xSql & " FROM SVJ_納品明細書k_通常伝票 WITH (NOLOCK) "
    Else
        xSql = xSql & " FROM SVJ_納品明細書k WITH (NOLOCK) "
    End If
    xSql = xSql & " WHERE 作成日時 = ? "
    xSql = xSql & "   AND SESSIONID = ? "
    xSql = xSql & "   AND サーバー名 = ? "    
    Call xParameterList.AddVarchar(apstrWkCreateTime,19)	            '作成日付…Varchar(19)
    Call xParameterList.AddVarchar(apstrSessionID,20)	                'SESSIONID…Varchar(20)
    Call xParameterList.AddVarchar(apstrServerName,20)	                'サーバー名…Varchar(20)
    xSql = xSql & "   AND 行番号 = 1 "    
    If vintOutputForm = P_CON_OUTPUT_FORM_MEISAI_FOURDENPYO Then
        xSql = xSql & "   AND 選択ﾌﾗｸﾞ = 1 "
        xSql = xSql & "   AND 店舗仕入単価設定区分 <> 1 "
    End If

    If vintOutputForm = P_CON_OUTPUT_FORM_MEISAI_SINGLE Then
        xSql = xSql & " GROUP BY 企業CD "
        xSql = xSql & " , 伝票番号 "
        xSql = xSql & " , 税出力区分 "
        xSql = xSql & " , 消費税計算方法区分 "
        xSql = xSql & " , 消費税計算方法切替日 "
        xSql = xSql & " , 売上日 "
        xSql = xSql & ", [合計欄_軽減税率_税率値] "
        xSql = xSql & ", [合計欄_標準税率_税率値] "
    Else   
        xSql = xSql & "GROUP BY [企業CD]"
        xSql = xSql & ",[店舗CD]"
        xSql = xSql & ",[部門CD]"
        xSql = xSql & ",[会社名表示ﾌﾗｸﾞ]"
        xSql = xSql & ",[消費税計算区分]"
        xSql = xSql & ",[仕入先CD]"
        xSql = xSql & ",[営業所CD]"
        xSql = xSql & ",[売上日]"
        xSql = xSql & ",[納品日]"
        xSql = xSql & ",[店舗仕入単価設定区分]"
        If xintKaiPageHaisouPattern = 1 Then
            '--*配送ﾊﾟﾀｰﾝ毎に改ページする場合のみ
            xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
            xSql = xSql & ",[配送ﾊﾟﾀｰﾝ名称]"
        End If
        xSql = xSql & ",[単価ラベル]"
        xSql = xSql & ", [消費税計算区分] "
        xSql = xSql & ", [消費税計算方法区分] "
        xSql = xSql & ", [消費税計算方法切替日] "
    End If

    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afSelectDenpyoSumInfo(meisai_ajax_function.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rSumInfo = xDBResult.RecordTbl
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing

    afSelectDenpyoSumInfo = True

End Function

Function afUpdateDenpyoSumData(ByVal vSumInfo)
'************************************************************************
'*	関数名		: Function afSelectDenpyoSumInfo
'*	機能概要	: 伝票別税種別合計情報の取得
'*  引数        : ByVal vDenpyoType : 伝票(1:入出荷予定伝票 2:売上伝票)(IN)
'*	    		: ByVal vSumInfo    : 伝票別税種別合計情報
'*	戻り値		: True:成功、False:失敗
'*	備考		: 
'*  更新履歴　  : Rev 19.7.10  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx
    Dim xIdx2

    afUpdateDenpyoSumData = False
        
    Dim xLeftLabel(3)
    Dim xLeftMoney(3) 
    Dim xCenterLabel(3)
    Dim xCenterMoney(3)
    Dim xRightLabel(3)
    Dim xRightMoney(3)    
    Dim xCount
    For xIdx = 0 To UBound(vSumInfo, 2)
    
        '初期化処理
        For xIdx2 = 0 To 3 
            xLeftLabel(xIdx2) = ""
            xLeftMoney(xIdx2) = 0
            xCenterLabel(xIdx2) = ""
            xCenterMoney(xIdx2) = 0
            xRightLabel(xIdx2) = ""
            xRightMoney(xIdx2) = 0
        Next
        xCount = 0     

        If CStr(vSumInfo(P_CON_TAX_OUTPUT_KUBUN, xIdx)) = "1" Then
            '[M_企業仕入先].[消費税計算区分]が伝票単位

            '合計行
            xLeftLabel(xCount) = "税抜合計"
            xLeftMoney(xCount) = vSumInfo(P_CON_SUM_COLUMN_EXCLUDETAX_SUM, xIdx)
            xCenterLabel(xCount) = "消費税"
            xCenterMoney(xCount) = vSumInfo(P_CON_SUM_COLUMN_TAX_MONEY, xIdx)
            xRightLabel(xCount) = "税込合計"
            xRightMoney(xCount) = vSumInfo(P_CON_SUM_COLUMN_INCLUDETAX_SUM, xIdx)
            xCount = xCount + 1

            '旧税
            If CStr(vSumInfo(P_CON_SUM_COLUMN_INCLUDETAX_SUM_OLD, xIdx)) <> "0" Then
                xLeftLabel(xCount) = "旧税率対象合計"
                xLeftMoney(xCount) = vSumInfo(P_CON_SUM_COLUMN_EXCLUDETAX_SUM_OLD, xIdx)
                xCenterLabel(xCount) = "旧税率消費税"
                xCenterMoney(xCount) = vSumInfo(P_CON_SUM_COLUMN_TAX_MONEY_OLD, xIdx)
                xRightLabel(xCount) = "旧税率税込合計"
                xRightMoney(xCount) = vSumInfo(P_CON_SUM_COLUMN_INCLUDETAX_SUM_OLD, xIdx)
                xCount = xCount + 1
            End If

            '軽減
            If CStr(vSumInfo(P_CON_SUM_COLUMN_INCLUDETAX_REDUCED, xIdx)) <> "0" Then
                xLeftLabel(xCount) = vSumInfo(P_CON_SUM_COLUMN_REDUCED_TAX_RATE, xIdx) & "%対象合計"
                xLeftMoney(xCount) = vSumInfo(P_CON_SUM_COLUMN_EXCLUDETAX_REDUCED, xIdx)
                xCenterLabel(xCount) = vSumInfo(P_CON_SUM_COLUMN_REDUCED_TAX_RATE, xIdx) & "%対象消費税"
                xCenterMoney(xCount) = vSumInfo(P_CON_SUM_COLUMN_TAX_MONEY_REDUCED, xIdx)
                xRightLabel(xCount) = vSumInfo(P_CON_SUM_COLUMN_REDUCED_TAX_RATE, xIdx) & "%税込合計"
                xRightMoney(xCount) = vSumInfo(P_CON_SUM_COLUMN_INCLUDETAX_REDUCED, xIdx)
                xCount = xCount + 1
            End If

            '標準
            If CStr(vSumInfo(P_CON_SUM_COLUMN_INCLUDETAX_STANDARD, xIdx)) <> "0" Then
                xLeftLabel(xCount) = vSumInfo(P_CON_SUM_COLUMN_STANDARD_TAX_RATE, xIdx) & "%対象合計"
                xLeftMoney(xCount) = vSumInfo(P_CON_SUM_COLUMN_EXCLUDETAX_STANDARD, xIdx)
                xCenterLabel(xCount) = vSumInfo(P_CON_SUM_COLUMN_STANDARD_TAX_RATE, xIdx) & "%対象消費税"
                xCenterMoney(xCount) = vSumInfo(P_CON_SUM_COLUMN_TAX_MONEY_STANDARD, xIdx)
                xRightLabel(xCount) = vSumInfo(P_CON_SUM_COLUMN_STANDARD_TAX_RATE, xIdx) & "%税込合計"
                xRightMoney(xCount) = vSumInfo(P_CON_SUM_COLUMN_INCLUDETAX_STANDARD, xIdx)
                xCount = xCount + 1
            End If

            '非課税
            If CStr(vSumInfo(P_CON_SUM_COLUMN_HIKAZEI, xIdx)) <> "0" Then
                xLeftLabel(xCount) = "非課税"
                xLeftMoney(xCount) = vSumInfo(P_CON_SUM_COLUMN_HIKAZEI, xIdx)
                xCenterLabel(xCount) = ""
                xCenterMoney(xCount) = 0
                xRightLabel(xCount) = ""
                xRightMoney(xCount) = 0
                xCount = xCount + 1
            End If
            

        ElseIf CStr(vSumInfo(P_CON_TAX_RATE_CALCULATE_METHOD_CHANGE_DATE, xIdx)) > CStr(vSumInfo(P_CON_URIAGEBI, xIdx)) Then
            'インボイス非対応
            xRightLabel(xCount) = "合計金額"
            xRightMoney(xCount) = vSumInfo(P_CON_SUM_MONEY, xIdx)
            xCount = xCount + 1

            '旧税
            If CStr(vSumInfo(P_CON_SUM_COLUMN_UCHIZEI_SUM_OLD, xIdx)) <> "0" Then
                xRightLabel(xCount) = "旧税率合計金額"
                xRightMoney(xCount) = vSumInfo(P_CON_SUM_COLUMN_UCHIZEI_SUM_OLD, xIdx)
                xCount = xCount + 1
            End If

            '軽減
            If CStr(vSumInfo(P_CON_SUM_COLUMN_UCHIZEI_REDUCED, xIdx)) <> "0" Then
                xRightLabel(xCount) = vSumInfo(P_CON_SUM_COLUMN_REDUCED_TAX_RATE, xIdx) & "%合計金額"
                xRightMoney(xCount) = vSumInfo(P_CON_SUM_COLUMN_UCHIZEI_REDUCED, xIdx)
                xCount = xCount + 1
            End If

            '標準
            If CStr(vSumInfo(P_CON_SUM_COLUMN_UCHIZEI_STANDARD, xIdx)) <> "0" Then
                xRightLabel(xCount) = vSumInfo(P_CON_SUM_COLUMN_STANDARD_TAX_RATE, xIdx) & "%合計金額"
                xRightMoney(xCount) = vSumInfo(P_CON_SUM_COLUMN_UCHIZEI_STANDARD, xIdx)
                xCount = xCount + 1
            End If

            '非課税
            If CStr(vSumInfo(P_CON_SUM_COLUMN_HIKAZEI, xIdx)) <> "0" Then
                xRightLabel(xCount) = "非課税"
                xRightMoney(xCount) = vSumInfo(P_CON_SUM_COLUMN_HIKAZEI, xIdx)
                xCount = xCount + 1
            End If
            
        ElseIf CStr(vSumInfo(P_CON_TAX_RATE_CALCULATE_METHOD_KUBUN, xIdx)) = "1" Then
            'インボイス対応後、税抜計算
            
            '合計行
            xRightLabel(xCount) = "税抜合計"
            xRightMoney(xCount) = vSumInfo(P_CON_SUM_COLUMN_EXCLUDETAX_SUM, xIdx)
            xCount = xCount + 1

            '旧税
            If CStr(vSumInfo(P_CON_SUM_COLUMN_EXCLUDETAX_SUM_OLD, xIdx)) <> "0" Then
                xRightLabel(xCount) = "旧税率税抜合計"
                xRightMoney(xCount) = vSumInfo(P_CON_SUM_COLUMN_EXCLUDETAX_SUM_OLD, xIdx)
                xCount = xCount + 1
            End If

            '軽減
            If CStr(vSumInfo(P_CON_SUM_COLUMN_EXCLUDETAX_REDUCED, xIdx)) <> "0" Then
                xRightLabel(xCount) = vSumInfo(P_CON_SUM_COLUMN_REDUCED_TAX_RATE, xIdx) & "%税抜合計"
                xRightMoney(xCount) = vSumInfo(P_CON_SUM_COLUMN_EXCLUDETAX_REDUCED, xIdx)
                xCount = xCount + 1
            End If

            '標準
            If CStr(vSumInfo(P_CON_SUM_COLUMN_EXCLUDETAX_STANDARD, xIdx)) <> "0" Then
                xRightLabel(xCount) = vSumInfo(P_CON_SUM_COLUMN_STANDARD_TAX_RATE, xIdx) & "%税抜合計"
                xRightMoney(xCount) = vSumInfo(P_CON_SUM_COLUMN_EXCLUDETAX_STANDARD, xIdx)
                xCount = xCount + 1
            End If

            '非課税
            If CStr(vSumInfo(P_CON_SUM_COLUMN_HIKAZEI, xIdx)) <> "0" Then
                xRightLabel(xCount) = "非課税"
                xRightMoney(xCount) = vSumInfo(P_CON_SUM_COLUMN_HIKAZEI, xIdx)
                xCount = xCount + 1
            End If
        Else
            'インボイス対応後、税込計算
            
            '合計行
            xRightLabel(xCount) = "税込合計"
            xRightMoney(xCount) = vSumInfo(P_CON_SUM_COLUMN_INCLUDETAX_SUM, xIdx)
            xCount = xCount + 1

            '旧税
            If CStr(vSumInfo(P_CON_SUM_COLUMN_INCLUDETAX_SUM_OLD, xIdx)) <> "0" Then
                xRightLabel(xCount) = "旧税率税込合計"
                xRightMoney(xCount) = vSumInfo(P_CON_SUM_COLUMN_INCLUDETAX_SUM_OLD, xIdx)
                xCount = xCount + 1
            End If

            '軽減
            If CStr(vSumInfo(P_CON_SUM_COLUMN_INCLUDETAX_REDUCED, xIdx)) <> "0" Then
                xRightLabel(xCount) = vSumInfo(P_CON_SUM_COLUMN_REDUCED_TAX_RATE, xIdx) & "%税込合計"
                xRightMoney(xCount) = vSumInfo(P_CON_SUM_COLUMN_INCLUDETAX_REDUCED, xIdx)
                xCount = xCount + 1
            End If

            '標準
            If CStr(vSumInfo(P_CON_SUM_COLUMN_INCLUDETAX_STANDARD, xIdx)) <> "0" Then
                xRightLabel(xCount) = vSumInfo(P_CON_SUM_COLUMN_STANDARD_TAX_RATE, xIdx) & "%税込合計"
                xRightMoney(xCount) = vSumInfo(P_CON_SUM_COLUMN_INCLUDETAX_STANDARD, xIdx)
                xCount = xCount + 1
            End If

            '非課税
            If CStr(vSumInfo(P_CON_SUM_COLUMN_HIKAZEI, xIdx)) <> "0" Then
                xRightLabel(xCount) = "非課税"
                xRightMoney(xCount) = vSumInfo(P_CON_SUM_COLUMN_HIKAZEI, xIdx)
                xCount = xCount + 1
            End If
            
        End If
    
        Set xParameterList = New ParameterList
    
        xSql = ""
        xSql = xSql & " UPDATE SVJ_納品明細書k_通常伝票 "
        xSql = xSql & " SET 企業CD = 企業CD "
        For xIdx2 = 0 To 3
            xSql = xSql & "   , 合計欄_左_ラベル_" & xIdx2 + 1 & " = ? "
            xSql = xSql & "   , 合計欄_左_金額_" & xIdx2 + 1 & " = ? "
            xSql = xSql & "   , 合計欄_中_ラベル_" & xIdx2 + 1 & " = ? "
            xSql = xSql & "   , 合計欄_中_金額_" & xIdx2 + 1 & " = ? "
            xSql = xSql & "   , 合計欄_右_ラベル_" & xIdx2 + 1 & " = ? "
            xSql = xSql & "   , 合計欄_右_金額_" & xIdx2 + 1 & " = ? "
            Call xParameterList.AddVarchar(xLeftLabel(xIdx2), 14)
            Call xParameterList.AddNumeric(xLeftMoney(xIdx2), 16, 4)
            Call xParameterList.AddVarchar(xCenterLabel(xIdx2), 14)
            Call xParameterList.AddNumeric(xCenterMoney(xIdx2), 16, 4)
            Call xParameterList.AddVarchar(xRightLabel(xIdx2), 14)
            Call xParameterList.AddNumeric(xRightMoney(xIdx2), 16, 4)
        Next
        xSql = xSql & " WHERE 作成日時 = ? "
        xSql = xSql & "   AND SESSIONID = ? "
        xSql = xSql & "   AND サーバー名 = ? "
        xSql = xSql & "   AND 企業CD = ? "
        xSql = xSql & "   AND 伝票番号 = ? "
    
        Call xParameterList.AddVarchar(apstrWkCreateTime,19)	                    '作成日付…Varchar(19)
        Call xParameterList.AddVarchar(apstrSessionID,20)	                        'SESSIONID…Varchar(20)
        Call xParameterList.AddVarchar(apstrServerName,20)	                        'サーバー名…Varchar(20)
        Call xParameterList.AddNumeric(vSumInfo(P_CON_KIGYO_CODE, xIdx), 8, 0)      '企業CD
        Call xParameterList.AddNumeric(vSumInfo(P_CON_DENPYO_NUMBER, xIdx), 8, 0)   '企業伝票番号
        
        Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateDenpyoSumData(meisai_ajax_function.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS
        Case Else
            Exit Function
        End Select
        Set xParameterList = Nothing     
    Next 

    afUpdateDenpyoSumData = True

End Function

Function afDelete_CreatedData(ByVal vintOutputNohinMain)
'************************************************************************
'*	関数名		: Function afDelete_CreatedData
'*	機能概要	: SVJ_納品明細書・ステップ処理にて追加されたデータの削除
'*	引数		: ByVal vintOutputNohinMain : 納品明細書本データ出力ﾌﾗｸﾞ 0:出力しない 1:出力する
'*	戻り値		: True:成功、False:失敗
'*	備考		: 企業食材CD IS NULL Or 控ﾌﾗｸﾞ = 1のデータをワークから削除する
'*  更新履歴　  : Rev 14.2.17 新規作成 by 森川
'*              : Rev 19.4.23 No.19_007  イートアンド新受発注対応 by 松尾み
'*              : Rev 19.7.10  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xintCnt
    
    afDelete_CreatedData = False
    
    Dim xTargetTable
    Dim xTable
    For xTargetTable = apPdfOutputLoopFrom To apPdfOutputLoopTo
    
        xTable = afGetShoriTargetTableName(xTargetTable, P_CON_OUTPUT_FORM_MEISAI_FOURDENPYO)

        Set xParameterList = New ParameterList
    
        xSql = "DELETE FROM [" & xTable & "] "
        xSql = xSql & " WHERE [" & xTable & "].[SESSIONID] = ? "
        xSql = xSql & " AND [" & xTable & "].[作成日時] = ? "
        xSql = xSql & " AND [" & xTable & "].[サーバー名] = ? "
            Call xParameterList.AddVarchar(apstrSessionID,20)	    'SESSIONID…Varchar(20)
            Call xParameterList.AddVarchar(apstrWkCreateTime,19)	'作成日付…Varchar(19)
            Call xParameterList.AddVarchar(apstrServerName,20)	    'サーバー名…Varchar(20)
        xSql = xSql & " AND [" & xTable & "].[初回登録ﾌﾗｸﾞ] = 0"
    
        If Not cfExecSql_Param(xSql, xParameterList, xintCnt, "afDelete_CreatedData(meisai_ajax_function.asp)", apstrLogName, apblnConst_DebugMode) Then
            Set xParameterList = Nothing
            apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
            Exit Function
        End If
    
        Set xParameterList = Nothing
    
        If vintOutputNohinMain = 0 Then
            '控データのみを出力する場合は初回登録のデータを控ﾌﾗｸﾞ=0に更新
            Set xParameterList = New ParameterList
        
            xSql = "UPDATE [" & xTable & "]"
	        xSql = xSql & " SET"
	        xSql = xSql & "  [控ﾌﾗｸﾞ] = 0"
	        xSql = xSql & " WHERE [SESSIONID] = ?"
	        xSql = xSql & " AND [作成日時] = ?"
            xSql = xSql & " AND [サーバー名] = ?"
	        xSql = xSql & " AND [初回登録ﾌﾗｸﾞ] = 1"
	        Call xParameterList.AddVarchar(apstrSessionID,20)	    'SESSIONID…Varchar(20)
            Call xParameterList.AddVarchar(apstrWkCreateTime,19)	'作成日付…Varchar(19)
            Call xParameterList.AddVarchar(apstrServerName,20)	    'サーバー名…Varchar(20)
        
            'UPDATE実行
	        If Not cfExecSql_Param(xSql, xParameterList, xintCnt, "afDelete_CreatedData(meisai_ajax_function.asp)", apstrLogName, apblnConst_DebugMode) Then
		        Set xParameterList = Nothing
		        Exit Function
	        End If
	        Set xParameterList = Nothing
        
        End If
    Next
        
    afDelete_CreatedData = True

End Function

Function afGetWkNohinMeisaishoData(ByRef rResultTbl())
'************************************************************************
'*	関数名		: Function afGetWkNohinMeisaishoData
'*	機能概要	: SVJ_納品明細書明細データを取得
'*	引数		: ByRef rResultTbl() : 検索データ格納配列(OUT)
'*	戻り値		: True:成功、False:失敗
'*	備考		:
'*  更新履歴　  : Rev 14.2.17 新規作成 by 森川
'*              : Rev 19.4.23 No.19_007  イートアンド新受発注対応 by 松尾み
'*              : Rev 19.7.10  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xintCnt

    afGetWkNohinMeisaishoData = False
    
    Set xParameterList = New ParameterList

    Dim xTargetTable
    Dim xTable
    xSql = " SELECT * FROM ("
    For xTargetTable = apPdfOutputLoopFrom To apPdfOutputLoopTo
    
        xTable = afGetShoriTargetTableName(xTargetTable, P_CON_OUTPUT_FORM_MEISAI_FOURDENPYO)
    
        xSql = xSql & " SELECT "
        xSql = xSql & " [企業CD]"
        xSql = xSql & ",[店舗CD]"
        xSql = xSql & ",[部門CD]"
        xSql = xSql & ",[伝票番号]"
        xSql = xSql & ",[売上日]"
        xSql = xSql & ",[納品日]"
        xSql = xSql & ",MAX([行番号]) AS 最終行"
        xSql = xSql & "," & xTargetTable & " AS 対象テーブル区分 "
    
        xSql = xSql & "  FROM [" & xTable & "] AS TMP_納品明細書 WITH (NOLOCK)"
        xSql = xSql & " WHERE [TMP_納品明細書].[SESSIONID] = ? "
        xSql = xSql & " AND [TMP_納品明細書].[作成日時] = ? "
        xSql = xSql & " AND [TMP_納品明細書].[サーバー名] = ? "
        Call xParameterList.AddVarchar(apstrSessionID,20)	    'SESSIONID…Varchar(20)
        Call xParameterList.AddVarchar(apstrWkCreateTime,19)	'作成日付…Varchar(19)
        Call xParameterList.AddVarchar(apstrServerName,20)	    'サーバー名…Varchar(20)
        xSql = xSql & " AND [TMP_納品明細書].[選択ﾌﾗｸﾞ] = 1 "
        xSql = xSql & " AND [TMP_納品明細書].[表示ﾌﾗｸﾞ] = " & P_CON_WK_NOHINMEISAI_DISPFLG_MEISAI
    
        xSql = xSql & " GROUP BY"
        xSql = xSql & " [企業CD]"
        xSql = xSql & ",[店舗CD]"
        xSql = xSql & ",[部門CD]"
        xSql = xSql & ",[伝票番号]"
        xSql = xSql & ",[売上日]"
        xSql = xSql & ",[納品日]"
        If apPdfOutputLoopTo - xTargetTable = 1 Then
            '軽減税率開始日を跨いでいるかつ、一回目の場合
            xSql = xSql & " UNION "
        End If

    Next
    
    xSql = xSql & " ) AS TMP_納品明細書 "
    xSql = xSql & " ORDER BY"
    xSql = xSql & " [企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[部門CD]"
    xSql = xSql & ",[売上日]"
    xSql = xSql & ",[納品日]"
    xSql = xSql & ",[伝票番号]"
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xintCnt, rResultTbl, "afGetWkNohinMeisaishoData(meisai_ajax_function.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		Set xParameterList = Nothing
		apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
		Exit Function
	Case SQL_DATA_NONE
		Set xParameterList = Nothing
		apintKensaku = P_CON_MEISAI_KENSAKU_NONE
		Exit Function
	Case Else
    End Select
    
    Set xParameterList = Nothing
        
    afGetWkNohinMeisaishoData = True
    
End Function

Function afInsertMeisaiAddData(ByVal vlngKigyoCd, ByVal vintTenpoCd, ByVal vintBumonCd, ByVal vlngDenpyoNumber, ByVal vstrUriageDate, ByVal vstrNohinDate, ByVal vintLastLine, ByVal vTargetTableKubun)
'************************************************************************
'*	関数名		: Function afInsertMeisaiAddData
'*	機能概要	: SVJ_納品明細書・明細データ追加
'*	引数		: ByVal vlngKigyoCd      : 企業CD (IN)
'*	　　		: ByVal vintTenpoCd      : 店舗CD (IN)
'*	　　		: ByVal vintBumonCd      : 部門CD (IN)
'*	　　		: ByVal vlngDenpyoNumber : 伝票番号 (IN)
'*	　　		: ByVal vstrUriageDate   : 売上日 (IN)
'*	　　		: ByVal vstrNohinDate    : 納品日 (IN)
'*	　　		: ByVal vintLastLine     : 最終行番号 (IN)
'*	　　		: ByVal vTargetTableKubun: 対象テーブル区分 (IN)
'*	戻り値		: True:成功、False:失敗
'*	備考		:
'*  更新履歴　  : Rev 14.2.17 新規作成 by 森川
'*              : Rev 19.4.23 No.19_007  イートアンド新受発注対応 by 松尾みs
'*              : Rev 19.7.10  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xintCnt
    Dim xIdx
    
    afInsertMeisaiAddData = False
    
    '６行目まである伝票は追加しない
    If vintLastLine = 6 Then
        afInsertMeisaiAddData = True
        Exit Function
    End If

    Dim xTable
    xTable = afGetShoriTargetTableName(vTargetTableKubun, P_CON_OUTPUT_FORM_MEISAI_FOURDENPYO)

    Set xParameterList = New ParameterList
    
    xSql = "INSERT INTO [" & xTable & "]("
    xSql = xSql & " [SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[企業名]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[店舗名]"
    xSql = xSql & ",[部門CD]"
    xSql = xSql & ",[部門名称]"
    xSql = xSql & ",[表示ﾌﾗｸﾞ]"
    xSql = xSql & ",[控ﾌﾗｸﾞ]"
    xSql = xSql & ",[ﾍﾟｰｼﾞ数]"
    xSql = xSql & ",[違算ﾌﾗｸﾞ]"
    xSql = xSql & ",[選択ﾌﾗｸﾞ]"
    xSql = xSql & ",[会社名表示ﾌﾗｸﾞ]"
    xSql = xSql & ",[消費税計算区分]"
    xSql = xSql & ",[伝票番号]"
    xSql = xSql & ",[伝票区分]"
    xSql = xSql & ",[仕入先CD]"
    xSql = xSql & ",[仕入先名]"
    xSql = xSql & ",[営業所CD]"
    xSql = xSql & ",[営業所名]"
    xSql = xSql & ",[科目CD]"
    xSql = xSql & ",[科目名称]"
    xSql = xSql & ",[売上日]"
    xSql = xSql & ",[発注日]"
    xSql = xSql & ",[納品日]"
    xSql = xSql & ",[行番号]"
    xSql = xSql & ",[合計金額]"    
    xSql = xSql & ",[消費税]"
    xSql = xSql & ",[税込金額]"
    xSql = xSql & ",[店舗仕入単価設定区分]"
    xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
    xSql = xSql & ",[配送ﾊﾟﾀｰﾝ名称]"
    If vTargetTableKubun = P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE Then
        xSql = xSql & ",[伝票補足]"
        xSql = xSql & ",[単価ラベル]"
        xSql = xSql & ",[インボイス利用不可文言]"
        xSql = xSql & ",[合計欄_税抜合計] "
        xSql = xSql & ",[合計欄_消費税] "
        xSql = xSql & ",[合計欄_税込合計] "
        xSql = xSql & ",[合計欄_旧税率_税抜合計] "
        xSql = xSql & ",[合計欄_旧税率_消費税] "
        xSql = xSql & ",[合計欄_旧税率_税込合計] "
        xSql = xSql & ",[合計欄_旧税率_内税込合計] "
        xSql = xSql & ",[合計欄_軽減税率_税率値] "
        xSql = xSql & ",[合計欄_軽減税率_税抜合計] "
        xSql = xSql & ",[合計欄_軽減税率_消費税] "
        xSql = xSql & ",[合計欄_軽減税率_税込合計] "
        xSql = xSql & ",[合計欄_軽減税率_内税込合計] "
        xSql = xSql & ",[合計欄_標準税率_税率値] "
        xSql = xSql & ",[合計欄_標準税率_税抜合計] "
        xSql = xSql & ",[合計欄_標準税率_消費税] "
        xSql = xSql & ",[合計欄_標準税率_税込合計] "
        xSql = xSql & ",[合計欄_標準税率_内税込合計] "
        xSql = xSql & ",[合計欄_非課税合計] "
    End If
	xSql = xSql & ",[表示順用配送ﾙｰﾄCD]"
	xSql = xSql & ",[表示順用優先順位]"
    xSql = xSql & " ) " 
    
    xSql = xSql & " SELECT "
    xSql = xSql & " TMP_納品明細書.[SESSIONID]"
    xSql = xSql & ",TMP_納品明細書.[作成日時]"
    xSql = xSql & ",TMP_納品明細書.[サーバー名]"
    xSql = xSql & ",TMP_納品明細書.[企業CD]"
    xSql = xSql & ",TMP_納品明細書.[企業名]"
    xSql = xSql & ",TMP_納品明細書.[店舗CD]"
    xSql = xSql & ",TMP_納品明細書.[店舗名]"
    xSql = xSql & ",TMP_納品明細書.[部門CD]"
    xSql = xSql & ",TMP_納品明細書.[部門名称]"
    xSql = xSql & "," & P_CON_WK_NOHINMEISAI_DISPFLG_MEISAI & " AS 表示ﾌﾗｸﾞ"
    xSql = xSql & ",0 AS 控ﾌﾗｸﾞ"
    xSql = xSql & ",0 AS ﾍﾟｰｼﾞ数"
    xSql = xSql & ",TMP_納品明細書.[違算ﾌﾗｸﾞ]"
    xSql = xSql & ",1 AS 選択ﾌﾗｸﾞ"
    xSql = xSql & ",TMP_納品明細書.[会社名表示ﾌﾗｸﾞ]"
    xSql = xSql & ",TMP_納品明細書.[消費税計算区分]"
    xSql = xSql & ",TMP_納品明細書.[伝票番号]"
    xSql = xSql & ",TMP_納品明細書.[伝票区分]"
    xSql = xSql & ",TMP_納品明細書.[仕入先CD]"
    xSql = xSql & ",TMP_納品明細書.[仕入先名]"
    xSql = xSql & ",TMP_納品明細書.[営業所CD]"
    xSql = xSql & ",TMP_納品明細書.[営業所名]"
    xSql = xSql & ",TMP_納品明細書.[科目CD]"
    xSql = xSql & ",TMP_納品明細書.[科目名称]"
    xSql = xSql & ",TMP_納品明細書.[売上日]"
    xSql = xSql & ",TMP_納品明細書.[発注日]"
    xSql = xSql & ",TMP_納品明細書.[納品日]"
    xSql = xSql & ",TMP_納品明細書.[行番号]" 
    xSql = xSql & ",TMP_納品明細書.[合計金額]"    
    xSql = xSql & ",TMP_納品明細書.[消費税]"
    xSql = xSql & ",TMP_納品明細書.[税込金額]"
    xSql = xSql & ",TMP_納品明細書.[店舗仕入単価設定区分]"
    xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
    xSql = xSql & ",[配送ﾊﾟﾀｰﾝ名称]"
    If vTargetTableKubun = P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE Then
        xSql = xSql & ",TMP_納品明細書.[伝票補足]"
        xSql = xSql & ",TMP_納品明細書.[単価ラベル]"
        xSql = xSql & ",TMP_納品明細書.[インボイス利用不可文言]"
        xSql = xSql & ",[合計欄_税抜合計] "
        xSql = xSql & ",[合計欄_消費税] "
        xSql = xSql & ",[合計欄_税込合計] "
        xSql = xSql & ",[合計欄_旧税率_税抜合計] "
        xSql = xSql & ",[合計欄_旧税率_消費税] "
        xSql = xSql & ",[合計欄_旧税率_税込合計] "
        xSql = xSql & ",[合計欄_旧税率_内税込合計] "
        xSql = xSql & ",[合計欄_軽減税率_税率値] "
        xSql = xSql & ",[合計欄_軽減税率_税抜合計] "
        xSql = xSql & ",[合計欄_軽減税率_消費税] "
        xSql = xSql & ",[合計欄_軽減税率_税込合計] "
        xSql = xSql & ",[合計欄_軽減税率_内税込合計] "
        xSql = xSql & ",[合計欄_標準税率_税率値] "
        xSql = xSql & ",[合計欄_標準税率_税抜合計] "
        xSql = xSql & ",[合計欄_標準税率_消費税] "
        xSql = xSql & ",[合計欄_標準税率_税込合計] "
        xSql = xSql & ",[合計欄_標準税率_内税込合計] "
        xSql = xSql & ",[合計欄_非課税合計] "
    End If
	xSql = xSql & ",[表示順用配送ﾙｰﾄCD]"
	xSql = xSql & ",[表示順用優先順位]"
    
    xSql = xSql & "  FROM ( "
    For xIdx = vintLastLine + 1  To 6
        If xIdx > vintLastLine + 1 Then
            xSql = xSql & " UNION "
        End If
        xSql = xSql & "  SELECT "
        xSql = xSql & " [SESSIONID]"
        xSql = xSql & ",[作成日時]"
        xSql = xSql & ",[サーバー名]"
        xSql = xSql & ",[企業CD]"
        xSql = xSql & ",[企業名]"
        xSql = xSql & ",[店舗CD]"
        xSql = xSql & ",[店舗名]"
        xSql = xSql & ",[部門CD]"
        xSql = xSql & ",[部門名称]"
        xSql = xSql & ",[違算ﾌﾗｸﾞ]"
        xSql = xSql & ",[会社名表示ﾌﾗｸﾞ]"
        xSql = xSql & ",[消費税計算区分]"
        xSql = xSql & ",[伝票番号]"
        xSql = xSql & ",[伝票区分]"
        xSql = xSql & ",[仕入先CD]"
        xSql = xSql & ",[仕入先名]"
        xSql = xSql & ",[営業所CD]"
        xSql = xSql & ",[営業所名]"
        xSql = xSql & ",[科目CD]"
        xSql = xSql & ",[科目名称]"
        xSql = xSql & ",[売上日]"
        xSql = xSql & ",[発注日]"
        xSql = xSql & ",[納品日]"
        xSql = xSql & "," & xIdx & " AS 行番号" 
        xSql = xSql & ",[合計金額]"    
        xSql = xSql & ",[消費税]"
        xSql = xSql & ",[税込金額]"
        xSql = xSql & ",[店舗仕入単価設定区分]"
        xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
        xSql = xSql & ",[配送ﾊﾟﾀｰﾝ名称]"
        If vTargetTableKubun = P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE Then
            xSql = xSql & ",[伝票補足]"
            xSql = xSql & ",[単価ラベル]"
            xSql = xSql & ",[インボイス利用不可文言]"
            xSql = xSql & ",[合計欄_税抜合計] "
            xSql = xSql & ",[合計欄_消費税] "
            xSql = xSql & ",[合計欄_税込合計] "
            xSql = xSql & ",[合計欄_旧税率_税抜合計] "
            xSql = xSql & ",[合計欄_旧税率_消費税] "
            xSql = xSql & ",[合計欄_旧税率_税込合計] "
            xSql = xSql & ",[合計欄_旧税率_内税込合計] "
            xSql = xSql & ",[合計欄_軽減税率_税率値] "
            xSql = xSql & ",[合計欄_軽減税率_税抜合計] "
            xSql = xSql & ",[合計欄_軽減税率_消費税] "
            xSql = xSql & ",[合計欄_軽減税率_税込合計] "
            xSql = xSql & ",[合計欄_軽減税率_内税込合計] "
            xSql = xSql & ",[合計欄_標準税率_税率値] "
            xSql = xSql & ",[合計欄_標準税率_税抜合計] "
            xSql = xSql & ",[合計欄_標準税率_消費税] "
            xSql = xSql & ",[合計欄_標準税率_税込合計] "
            xSql = xSql & ",[合計欄_標準税率_内税込合計] "
            xSql = xSql & ",[合計欄_非課税合計] "
        End If
	    xSql = xSql & ",[表示順用配送ﾙｰﾄCD]"
	    xSql = xSql & ",[表示順用優先順位]"
        
        xSql = xSql & "  FROM [" & xTable & "] AS WK_納品明細書 WITH (NOLOCK)"
        xSql = xSql & " WHERE [WK_納品明細書].[SESSIONID] = ? "
        xSql = xSql & " AND [WK_納品明細書].[作成日時] = ? "
        xSql = xSql & " AND [WK_納品明細書].[サーバー名] = ? "
        xSql = xSql & " AND [企業CD] = ?"
	    xSql = xSql & " AND [店舗CD] = ?"
	    xSql = xSql & " AND [部門CD] = ?"
	    xSql = xSql & " AND [伝票番号] = ?"
	    xSql = xSql & " AND [売上日] = ?"
	    xSql = xSql & " AND [納品日] = ?"
        Call xParameterList.AddVarchar(apstrSessionID,20)	    'SESSIONID…Varchar(20)
        Call xParameterList.AddVarchar(apstrWkCreateTime,19)	'作成日付…Varchar(19)
        Call xParameterList.AddVarchar(apstrServerName,20)	    'サーバー名…Varchar(20)
        Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)	    '企業CD…numeric(8,0)
	    Call xParameterList.AddNumeric(vintTenpoCd, 4, 0)	    '店舗CD…numeric(4,0)
	    Call xParameterList.AddNumeric(vintBumonCd, 4, 0)	    '部門CD…numeric(4,0)
	    Call xParameterList.AddNumeric(vlngDenpyoNumber, 8, 0)	'伝票番号…numeric(8,0)  
	    Call xParameterList.AddVarchar(vstrUriageDate,10)	    '売上日…Varchar(10)
	    Call xParameterList.AddVarchar(vstrNohinDate,10)	    '納品日…Varchar(10)
        xSql = xSql & " AND [WK_納品明細書].[選択ﾌﾗｸﾞ] = 1 "
        xSql = xSql & " AND [WK_納品明細書].[表示ﾌﾗｸﾞ] = " & P_CON_WK_NOHINMEISAI_DISPFLG_MEISAI
        xSql = xSql & " AND [WK_納品明細書].[行番号] = 1 "
      
    Next
    xSql = xSql & " ) AS TMP_納品明細書 "
    
    
    If Not cfExecSql_Param(xSql, xParameterList, xintCnt, "afInsertMeisaiAddData(meisai_ajax_function.asp)", apstrLogName, apblnConst_DebugMode) Then
        Set xParameterList = Nothing
        apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
        Exit Function
    End If
    
    Set xParameterList = Nothing
    
    afInsertMeisaiAddData = True

End Function

Function afInsertDenpyoSumData()
'************************************************************************
'*	関数名		: Function afInsertDenpyoSumData
'*	機能概要	: SVJ_納品明細書・伝票計登録
'*	引数		: 無し
'*	戻り値		: True:成功、False:失敗
'*	備考		:
'*  更新履歴　  : Rev 14.2.17 新規作成 by 森川
'*              : Rev 19.4.23 No.19_007  イートアンド新受発注対応 by 松尾み
'*              : Rev 19.7.10  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xintCnt
    
    afInsertDenpyoSumData = False
    
    Dim xTargetTable
    Dim xTable
    Dim xintCntSum
    For xTargetTable = apPdfOutputLoopFrom To apPdfOutputLoopTo
    
        xTable = afGetShoriTargetTableName(xTargetTable, P_CON_OUTPUT_FORM_MEISAI_FOURDENPYO)

        Set xParameterList = New ParameterList
    
        xSql = "INSERT INTO [" & xTable & "]("
        xSql = xSql & " [SESSIONID]"
        xSql = xSql & ",[作成日時]"
        xSql = xSql & ",[サーバー名]"
        xSql = xSql & ",[企業CD]"
        xSql = xSql & ",[企業名]"
        xSql = xSql & ",[店舗CD]"
        xSql = xSql & ",[店舗名]"
        xSql = xSql & ",[部門CD]"
        xSql = xSql & ",[部門名称]"
        xSql = xSql & ",[表示ﾌﾗｸﾞ]"
        xSql = xSql & ",[控ﾌﾗｸﾞ]"
        xSql = xSql & ",[ﾍﾟｰｼﾞ数]"
        xSql = xSql & ",[違算ﾌﾗｸﾞ]"
        xSql = xSql & ",[選択ﾌﾗｸﾞ]"
        xSql = xSql & ",[会社名表示ﾌﾗｸﾞ]"
        xSql = xSql & ",[消費税計算区分]"
        xSql = xSql & ",[伝票番号]"
        xSql = xSql & ",[伝票区分]"
        xSql = xSql & ",[仕入先CD]"
        xSql = xSql & ",[仕入先名]"
        xSql = xSql & ",[営業所CD]"
        xSql = xSql & ",[営業所名]"
        xSql = xSql & ",[科目CD]"
        xSql = xSql & ",[科目名称]"
        xSql = xSql & ",[売上日]"
        xSql = xSql & ",[納品日]"
        xSql = xSql & ",[行番号]"
        xSql = xSql & ",[合計金額]"    
        xSql = xSql & ",[消費税]"
        xSql = xSql & ",[税込金額]"
        xSql = xSql & ",[店舗仕入単価設定区分]"
        xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
        xSql = xSql & ",[配送ﾊﾟﾀｰﾝ名称]"
        If xTargetTable = P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE Then
            xSql = xSql & ",[伝票補足]"
            xSql = xSql & ",[単価ラベル]"
            xSql = xSql & ",[インボイス利用不可文言]"
            xSql = xSql & ",[合計欄_税抜合計] "
            xSql = xSql & ",[合計欄_消費税] "
            xSql = xSql & ",[合計欄_税込合計] "
            xSql = xSql & ",[合計欄_旧税率_税抜合計] "
            xSql = xSql & ",[合計欄_旧税率_消費税] "
            xSql = xSql & ",[合計欄_旧税率_税込合計] "
            xSql = xSql & ",[合計欄_旧税率_内税込合計] "
            xSql = xSql & ",[合計欄_軽減税率_税率値] "
            xSql = xSql & ",[合計欄_軽減税率_税抜合計] "
            xSql = xSql & ",[合計欄_軽減税率_消費税] "
            xSql = xSql & ",[合計欄_軽減税率_税込合計] "
            xSql = xSql & ",[合計欄_軽減税率_内税込合計] "
            xSql = xSql & ",[合計欄_標準税率_税率値] "
            xSql = xSql & ",[合計欄_標準税率_税抜合計] "
            xSql = xSql & ",[合計欄_標準税率_消費税] "
            xSql = xSql & ",[合計欄_標準税率_税込合計] "
            xSql = xSql & ",[合計欄_標準税率_内税込合計] "
            xSql = xSql & ",[合計欄_非課税合計] "
        End If
	    xSql = xSql & ",[表示順用配送ﾙｰﾄCD]"
	    xSql = xSql & ",[表示順用優先順位]"
        xSql = xSql & " ) "
    
        xSql = xSql & " SELECT "
        xSql = xSql & " [SESSIONID]"
        xSql = xSql & ",[作成日時]"
        xSql = xSql & ",[サーバー名]"
        xSql = xSql & ",[企業CD]"
        xSql = xSql & ",[企業名]"
        xSql = xSql & ",[店舗CD]"
        xSql = xSql & ",[店舗名]"
        xSql = xSql & ",[部門CD]"
        xSql = xSql & ",[部門名称]"
        xSql = xSql & "," & P_CON_WK_NOHINMEISAI_DISPFLG_DENPYOSUM & " AS 表示ﾌﾗｸﾞ"
        xSql = xSql & ",0 AS 控ﾌﾗｸﾞ"
        xSql = xSql & ",0 AS ﾍﾟｰｼﾞ数"
        xSql = xSql & ",0 AS 違算ﾌﾗｸﾞ"
        xSql = xSql & ",1 AS 選択ﾌﾗｸﾞ"
        xSql = xSql & ",[会社名表示ﾌﾗｸﾞ]"
        xSql = xSql & ",[消費税計算区分]"
        xSql = xSql & ",[伝票番号]"
        xSql = xSql & ",[伝票区分]"
        xSql = xSql & ",[仕入先CD]"
        xSql = xSql & ",[仕入先名]"
        xSql = xSql & ",[営業所CD]"
        xSql = xSql & ",[営業所名]"
        xSql = xSql & ",[科目CD]"
        xSql = xSql & ",[科目名称]"
        xSql = xSql & ",[売上日]"
        xSql = xSql & ",[納品日]"
        xSql = xSql & ",0 AS 行番号"
        xSql = xSql & ",[合計金額]"    
        xSql = xSql & ",[消費税]"
        xSql = xSql & ",[税込金額]"
        xSql = xSql & ",[店舗仕入単価設定区分]"
        xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
        xSql = xSql & ",[配送ﾊﾟﾀｰﾝ名称]"
        If xTargetTable = P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE Then
            xSql = xSql & ",[伝票補足]"
            xSql = xSql & ",[単価ラベル]"
            xSql = xSql & ",[インボイス利用不可文言]"
            xSql = xSql & ",[合計欄_税抜合計] "
            xSql = xSql & ",[合計欄_消費税] "
            xSql = xSql & ",[合計欄_税込合計] "
            xSql = xSql & ",[合計欄_旧税率_税抜合計] "
            xSql = xSql & ",[合計欄_旧税率_消費税] "
            xSql = xSql & ",[合計欄_旧税率_税込合計] "
            xSql = xSql & ",[合計欄_旧税率_内税込合計] "
            xSql = xSql & ",[合計欄_軽減税率_税率値] "
            xSql = xSql & ",[合計欄_軽減税率_税抜合計] "
            xSql = xSql & ",[合計欄_軽減税率_消費税] "
            xSql = xSql & ",[合計欄_軽減税率_税込合計] "
            xSql = xSql & ",[合計欄_軽減税率_内税込合計] "
            xSql = xSql & ",[合計欄_標準税率_税率値] "
            xSql = xSql & ",[合計欄_標準税率_税抜合計] "
            xSql = xSql & ",[合計欄_標準税率_消費税] "
            xSql = xSql & ",[合計欄_標準税率_税込合計] "
            xSql = xSql & ",[合計欄_標準税率_内税込合計] "
            xSql = xSql & ",[合計欄_非課税合計] "
        End If
	    xSql = xSql & ",[表示順用配送ﾙｰﾄCD]"
	    xSql = xSql & ",[表示順用優先順位]"
    
        xSql = xSql & "  FROM [" & xTable & "] AS TMP_納品明細書 WITH (NOLOCK)"
        xSql = xSql & " WHERE [TMP_納品明細書].[SESSIONID] = ? "
        xSql = xSql & " AND [TMP_納品明細書].[作成日時] = ? "
        xSql = xSql & " AND [TMP_納品明細書].[サーバー名] = ? "
            Call xParameterList.AddVarchar(apstrSessionID,20)	    'SESSIONID…Varchar(20)
            Call xParameterList.AddVarchar(apstrWkCreateTime,19)	'作成日付…Varchar(19)
            Call xParameterList.AddVarchar(apstrServerName,20)	    'サーバー名…Varchar(20)
        xSql = xSql & " AND [TMP_納品明細書].[選択ﾌﾗｸﾞ] = 1 "
        xSql = xSql & " AND [TMP_納品明細書].[表示ﾌﾗｸﾞ] = " & P_CON_WK_NOHINMEISAI_DISPFLG_MEISAI
        
        xSql = xSql & " GROUP BY"
        xSql = xSql & " [SESSIONID]"
        xSql = xSql & ",[作成日時]"
        xSql = xSql & ",[サーバー名]"
        xSql = xSql & ",[企業CD]"
        xSql = xSql & ",[企業名]"
        xSql = xSql & ",[店舗CD]"
        xSql = xSql & ",[店舗名]"
        xSql = xSql & ",[部門CD]"
        xSql = xSql & ",[部門名称]"
        xSql = xSql & ",[会社名表示ﾌﾗｸﾞ]"
        xSql = xSql & ",[消費税計算区分]"
        xSql = xSql & ",[伝票番号]"
        xSql = xSql & ",[伝票区分]"
        xSql = xSql & ",[仕入先CD]"
        xSql = xSql & ",[仕入先名]"
        xSql = xSql & ",[営業所CD]"
        xSql = xSql & ",[営業所名]"
        xSql = xSql & ",[科目CD]"
        xSql = xSql & ",[科目名称]"
        xSql = xSql & ",[売上日]"
        xSql = xSql & ",[納品日]"
        xSql = xSql & ",[合計金額]"    
        xSql = xSql & ",[消費税]"
        xSql = xSql & ",[税込金額]"
        xSql = xSql & ",[店舗仕入単価設定区分]"
        xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
        xSql = xSql & ",[配送ﾊﾟﾀｰﾝ名称]"
        If xTargetTable = P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE Then
            xSql = xSql & ",[伝票補足]"
            xSql = xSql & ",[単価ラベル]"
            xSql = xSql & ",[インボイス利用不可文言]"
            xSql = xSql & ",[合計欄_税抜合計] "
            xSql = xSql & ",[合計欄_消費税] "
            xSql = xSql & ",[合計欄_税込合計] "
            xSql = xSql & ",[合計欄_旧税率_税抜合計] "
            xSql = xSql & ",[合計欄_旧税率_消費税] "
            xSql = xSql & ",[合計欄_旧税率_税込合計] "
            xSql = xSql & ",[合計欄_旧税率_内税込合計] "
            xSql = xSql & ",[合計欄_軽減税率_税率値] "
            xSql = xSql & ",[合計欄_軽減税率_税抜合計] "
            xSql = xSql & ",[合計欄_軽減税率_消費税] "
            xSql = xSql & ",[合計欄_軽減税率_税込合計] "
            xSql = xSql & ",[合計欄_軽減税率_内税込合計] "
            xSql = xSql & ",[合計欄_標準税率_税率値] "
            xSql = xSql & ",[合計欄_標準税率_税抜合計] "
            xSql = xSql & ",[合計欄_標準税率_消費税] "
            xSql = xSql & ",[合計欄_標準税率_税込合計] "
            xSql = xSql & ",[合計欄_標準税率_内税込合計] "
            xSql = xSql & ",[合計欄_非課税合計] "
        End If
	    xSql = xSql & ",[表示順用配送ﾙｰﾄCD]"
	    xSql = xSql & ",[表示順用優先順位]"
    
        xSql = xSql & " ORDER BY"
        xSql = xSql & " [企業CD]"
        xSql = xSql & ",[店舗CD]"
        xSql = xSql & ",[部門CD]"
        xSql = xSql & ",[売上日]"
        xSql = xSql & ",[納品日]"
        xSql = xSql & ",[伝票番号]"    
    
        If Not cfExecSql_Param(xSql, xParameterList, xintCnt, "afInsertDenpyoSumData(meisai_ajax_function.asp)", apstrLogName, apblnConst_DebugMode) Then
            Set xParameterList = Nothing
            apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
            Exit Function
        End If
        
        '登録結果による、売上日検索モードの再セットとカウント数の計上
        xintCntSum = afSetUriagebiSearchMode(xintCnt, xintCntSum, xTargetTable)
    
        Set xParameterList = Nothing
    Next 

    If xintCntSum = 0 Then
        Set xParameterList = Nothing
        apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
        Exit Function
    End If
    
    afInsertDenpyoSumData = True

End Function

Function afInsertBikouData()
'************************************************************************
'*	関数名		: Function afInsertBikouData
'*	機能概要	: SVJ_納品明細書・備考登録
'*	引数		: 無し
'*	戻り値		: True:成功、False:失敗
'*	備考		:
'*  更新履歴　  : Rev 14.2.17 新規作成 by 森川
'*              : Rev 19.4.23 No.19_007  イートアンド新受発注対応 by 松尾み
'*              : Rev 19.7.10  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xintCnt
    
    afInsertBikouData = False
    
    Dim xTargetTable
    Dim xTable
    For xTargetTable = apPdfOutputLoopFrom To apPdfOutputLoopTo
    
        xTable = afGetShoriTargetTableName(xTargetTable, P_CON_OUTPUT_FORM_MEISAI_FOURDENPYO)

        Set xParameterList = New ParameterList
    
        xSql = "INSERT INTO [" & xTable & "]("
        xSql = xSql & " [SESSIONID]"
        xSql = xSql & ",[作成日時]"
        xSql = xSql & ",[サーバー名]"
        xSql = xSql & ",[企業CD]"
        xSql = xSql & ",[企業名]"
        xSql = xSql & ",[店舗CD]"
        xSql = xSql & ",[店舗名]"
        xSql = xSql & ",[部門CD]"
        xSql = xSql & ",[部門名称]"
        xSql = xSql & ",[表示ﾌﾗｸﾞ]"
        xSql = xSql & ",[控ﾌﾗｸﾞ]"
        xSql = xSql & ",[ﾍﾟｰｼﾞ数]"
        xSql = xSql & ",[違算ﾌﾗｸﾞ]"
        xSql = xSql & ",[選択ﾌﾗｸﾞ]"
        xSql = xSql & ",[伝票番号]"
        xSql = xSql & ",[仕入先CD]"
        xSql = xSql & ",[仕入先名]"
        xSql = xSql & ",[営業所CD]"
        xSql = xSql & ",[営業所名]"
        xSql = xSql & ",[科目CD]"
        xSql = xSql & ",[売上日]"
        xSql = xSql & ",[発注日]"
        xSql = xSql & ",[納品日]"
        xSql = xSql & ",[行番号]"
        xSql = xSql & ",[備考区分]"
        xSql = xSql & ",[備考]"
        xSql = xSql & ",[店舗仕入単価設定区分]"
        xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
        xSql = xSql & ",[配送ﾊﾟﾀｰﾝ名称]"
        If xTargetTable = P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE Then
            xSql = xSql & ",[単価ラベル]"
            xSql = xSql & ",[インボイス利用不可文言]"
        End If
	    xSql = xSql & ",[表示順用配送ﾙｰﾄCD]"
	    xSql = xSql & ",[表示順用優先順位]"
        xSql = xSql & " ) "
    
        xSql = xSql & " SELECT "
        xSql = xSql & " [SESSIONID]"
        xSql = xSql & ",[作成日時]"
        xSql = xSql & ",[サーバー名]"
        xSql = xSql & ",[企業CD]"
        xSql = xSql & ",[企業名]"
        xSql = xSql & ",[店舗CD]"
        xSql = xSql & ",[店舗名]"
        xSql = xSql & ",[部門CD]"
        xSql = xSql & ",[部門名称]"
        xSql = xSql & "," & P_CON_WK_NOHINMEISAI_DISPFLG_BIKOU & " AS 表示ﾌﾗｸﾞ"
        xSql = xSql & ",0 AS 控ﾌﾗｸﾞ"
        xSql = xSql & ",0 AS ﾍﾟｰｼﾞ数"
        xSql = xSql & ",0 AS 違算ﾌﾗｸﾞ"
        xSql = xSql & ",1 AS 選択ﾌﾗｸﾞ"
        xSql = xSql & ",[伝票番号]"
        xSql = xSql & ",[仕入先CD]"
        xSql = xSql & ",[仕入先名]"
        xSql = xSql & ",[営業所CD]"
        xSql = xSql & ",[営業所名]"
        xSql = xSql & ",[科目CD]"
        xSql = xSql & ",[売上日]"
        xSql = xSql & ",[発注日]"
        xSql = xSql & ",[納品日]"
        xSql = xSql & ",0 AS 行番号"
        xSql = xSql & ",[備考区分]"
        xSql = xSql & ",[備考]"
        xSql = xSql & ",[店舗仕入単価設定区分]"
        xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
        xSql = xSql & ",[配送ﾊﾟﾀｰﾝ名称]"
        If xTargetTable = P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE Then
            xSql = xSql & ",[単価ラベル]"
            xSql = xSql & ",[インボイス利用不可文言]"
        End If
	    xSql = xSql & ",[表示順用配送ﾙｰﾄCD]"
	    xSql = xSql & ",[表示順用優先順位]"
    
        xSql = xSql & "  FROM [" & xTable & "] AS TMP_納品明細書 WITH (NOLOCK)"
        xSql = xSql & " WHERE [TMP_納品明細書].[SESSIONID] = ? "
        xSql = xSql & " AND [TMP_納品明細書].[作成日時] = ? "
        xSql = xSql & " AND [TMP_納品明細書].[サーバー名] = ? "
            Call xParameterList.AddVarchar(apstrSessionID,20)	    'SESSIONID…Varchar(20)
            Call xParameterList.AddVarchar(apstrWkCreateTime,19)	'作成日付…Varchar(19)
            Call xParameterList.AddVarchar(apstrServerName,20)	    'サーバー名…Varchar(20)
        xSql = xSql & " AND [TMP_納品明細書].[選択ﾌﾗｸﾞ] = 1 "
        xSql = xSql & " AND [TMP_納品明細書].[備考区分] = 1 "
        xSql = xSql & " GROUP BY"
        xSql = xSql & " [SESSIONID]"
        xSql = xSql & ",[作成日時]"
        xSql = xSql & ",[サーバー名]"
        xSql = xSql & ",[企業CD]"
        xSql = xSql & ",[企業名]"
        xSql = xSql & ",[店舗CD]"
        xSql = xSql & ",[店舗名]"
        xSql = xSql & ",[部門CD]"
        xSql = xSql & ",[部門名称]"
        xSql = xSql & ",[伝票番号]"
        xSql = xSql & ",[仕入先CD]"
        xSql = xSql & ",[仕入先名]"
        xSql = xSql & ",[営業所CD]"
        xSql = xSql & ",[営業所名]"
        xSql = xSql & ",[科目CD]"
        xSql = xSql & ",[売上日]"
        xSql = xSql & ",[発注日]"
        xSql = xSql & ",[納品日]"
        xSql = xSql & ",[備考区分]"
        xSql = xSql & ",[備考]"
        xSql = xSql & ",[店舗仕入単価設定区分]"
        xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
        xSql = xSql & ",[配送ﾊﾟﾀｰﾝ名称]"
        If xTargetTable = P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE Then
            xSql = xSql & ",[単価ラベル]"
            xSql = xSql & ",[インボイス利用不可文言]"
        End If
	    xSql = xSql & ",[表示順用配送ﾙｰﾄCD]"
	    xSql = xSql & ",[表示順用優先順位]"
    
        If Not cfExecSql_Param(xSql, xParameterList, xintCnt, "afInsertBikouData(meisai_ajax_function.asp)", apstrLogName, apblnConst_DebugMode) Then
            Set xParameterList = Nothing
            apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
            Exit Function
        End If
    
        Set xParameterList = Nothing
    Next 
    
    afInsertBikouData = True
    
End Function

Function afCreateKamokuData()
'************************************************************************
'*	関数名		: Function afCreateKamokuData
'*	機能概要	: SVJ_納品明細書・科目計データ作成処理
'*	引数		: 無し
'*	戻り値		: True:成功、False:失敗
'*	備考		:
'*  更新履歴　  : Rev 14.2.17 新規作成 by 森川
'*              : Rev 19.4.23 No.19_007  イートアンド新受発注対応 by 松尾み
'*              : Rev 19.7.10  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'************************************************************************

    '【項目INDEX】
    Const X_CON_COL_KEYCD           = 0     'KeyCD
    Const X_CON_COL_KIGYOCD         = 1     '企業CD
    Const X_CON_COL_TENPOCD         = 2     '店舗CD
    Const X_CON_COL_BUMONCD         = 3     '部門CD
    Const X_CON_COL_URIAGEDATE      = 4     '売上日
    Const X_CON_COL_NOHINDATE       = 5     '納品日
    Const X_CON_COL_KAMOKUCD        = 6     '科目CD
    Const X_CON_COL_HAISOUPATTERN   = 7     '配送ﾊﾟﾀｰﾝCD
    
    Dim xSql
    Dim xParameterList
    Dim xintCnt
    Dim xTempTbl()
    Dim xIdx
    
    Dim xTempKey            'KeyCD
    Dim xRowNumber          '行番号
    Dim xTempKamokuCD       '科目CD
    Dim xTempHaisouPattern  '配送ﾊﾟﾀｰﾝCD
    
    
    afCreateKamokuData = False
    
    Dim xTargetTable
    Dim xTable
    For xTargetTable = apPdfOutputLoopFrom To apPdfOutputLoopTo
    
        xTable = afGetShoriTargetTableName(xTargetTable, P_CON_OUTPUT_FORM_MEISAI_FOURDENPYO)

    
        '◆KeyCD毎にデータを取得する
    
        Set xParameterList = New ParameterList

        xSql = " SELECT "
        xSql = xSql & "  RIGHT('00000000' + CONVERT(VARCHAR,[企業CD]), 8)"
        xSql = xSql & "+ RIGHT('0000' + CONVERT(VARCHAR,[店舗CD]), 4)"
        xSql = xSql & "+ RIGHT('0000' + CONVERT(VARCHAR,[部門CD]), 4)"
        xSql = xSql & "+ REPLACE([売上日],'/','')"
        xSql = xSql & "+ REPLACE([納品日],'/','')"
        '▼配送ﾊﾟﾀｰﾝで改ﾍﾟｰｼﾞする場合のみ
        If xintKaiPageHaisouPattern = 1 Then
            xSql = xSql & "+ RIGHT('0000' + CONVERT(VARCHAR,[配送ﾊﾟﾀｰﾝCD]), 4)"
        End If
        xSql = xSql & " AS KeyCD"
        xSql = xSql & ",[企業CD]"
        xSql = xSql & ",[店舗CD]"
        xSql = xSql & ",[部門CD]"
        xSql = xSql & ",[売上日]"
        xSql = xSql & ",[納品日]"
        xSql = xSql & ",[科目CD]"
        '▼配送ﾊﾟﾀｰﾝで改ﾍﾟｰｼﾞする場合のみ
        If xintKaiPageHaisouPattern = 1 Then
            xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
        End If
        xSql = xSql & "  FROM [" & xTable & "] AS TMP_納品明細書 WITH (NOLOCK)"
        xSql = xSql & " WHERE [TMP_納品明細書].[SESSIONID] = ? "
        xSql = xSql & " AND [TMP_納品明細書].[作成日時] = ? "
        xSql = xSql & " AND [TMP_納品明細書].[サーバー名] = ? "
            Call xParameterList.AddVarchar(apstrSessionID,20)	    'SESSIONID…Varchar(20)
            Call xParameterList.AddVarchar(apstrWkCreateTime,19)	'作成日付…Varchar(19)
            Call xParameterList.AddVarchar(apstrServerName,20)	    'サーバー名…Varchar(20)
        xSql = xSql & " AND [TMP_納品明細書].[選択ﾌﾗｸﾞ] = 1 "
        xSql = xSql & " AND [TMP_納品明細書].[表示ﾌﾗｸﾞ] = " & P_CON_WK_NOHINMEISAI_DISPFLG_DENPYOSUM
    
        xSql = xSql & " GROUP BY"
        xSql = xSql & " [企業CD]"
        xSql = xSql & ",[店舗CD]"
        xSql = xSql & ",[部門CD]"
        xSql = xSql & ",[売上日]"
        xSql = xSql & ",[納品日]"
        '▼配送ﾊﾟﾀｰﾝで改ﾍﾟｰｼﾞする場合のみ
        If xintKaiPageHaisouPattern = 1 Then
            xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
        End If
        xSql = xSql & ",[科目CD]"
    
        xSql = xSql & " ORDER BY"
        xSql = xSql & " [企業CD]"
        xSql = xSql & ",[店舗CD]"
        xSql = xSql & ",[部門CD]"
        xSql = xSql & ",[売上日]"
        xSql = xSql & ",[納品日]"
        '▼配送ﾊﾟﾀｰﾝで改ﾍﾟｰｼﾞする場合のみ
        If xintKaiPageHaisouPattern = 1 Then
            xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
        End If
        xSql = xSql & ",[科目CD]"
    
        Select Case cfMkArraySearchData_Param(xSql, xParameterList, xintCnt, xTempTbl, "afCreateKamokuData(meisai_ajax_function.asp)", apstrLogName, apblnConst_DebugMode)
	    Case SQL_NG
		    Set xParameterList = Nothing
		    apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
		    Exit Function
	    Case SQL_DATA_NONE
		    Set xParameterList = Nothing
		    apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
		    Exit Function
	    Case Else
        End Select
    
        Set xParameterList = Nothing
    
        '◆科目計のセット
        xRowNumber      = 0
        xTempKey        = cfTryCStr(xTempTbl(X_CON_COL_KEYCD,0))
        xTempKamokuCD   = cfTryCLng(xTempTbl(X_CON_COL_KAMOKUCD,0),0)
        For xIdx = 0 To UBound(xTempTbl,2)
    
            '--前回のデータとキー項目が同じかどうか
            If xTempKey = cfTryCStr(xTempTbl(X_CON_COL_KEYCD,xIdx)) Then
                '行番号のセット
                If xTempKamokuCD = cfTryCLng(xTempTbl(X_CON_COL_KAMOKUCD,xIdx),0) Then
                    xRowNumber   = 0
                Else
                    xRowNumber   = xRowNumber + 1
                End If
            Else
                '行番号をクリア
                xRowNumber      = 0
            End If
        
            '--科目計データのINSERT
            If xintKaiPageHaisouPattern = 1 Then
                '--*配送ﾊﾟﾀｰﾝで改ﾍﾟｰｼﾞする場合のみ
                xTempHaisouPattern = xTempTbl(X_CON_COL_HAISOUPATTERN,xIdx)
            Else
                xTempHaisouPattern = -999
            End If
        
            If Not afInsertKamokuSumData(xTempTbl(X_CON_COL_KIGYOCD,xIdx), xTempTbl(X_CON_COL_TENPOCD,xIdx), xTempTbl(X_CON_COL_BUMONCD,xIdx), _
                    xTempTbl(X_CON_COL_URIAGEDATE,xIdx), xTempTbl(X_CON_COL_NOHINDATE,xIdx), xTempTbl(X_CON_COL_KAMOKUCD,xIdx), xTempHaisouPattern, xRowNumber, xTargetTable) Then
                    Exit Function
            End If
        
        
            '--現在のキーをセット
            xTempKey        = cfTryCStr(xTempTbl(X_CON_COL_KEYCD,xIdx))
            xTempKamokuCD   = cfTryCInt(xTempTbl(X_CON_COL_KAMOKUCD,xIdx),0)    

        Next
    Next
    
    afCreateKamokuData = True

End Function

Function afInsertKamokuSumData(ByVal vlngKigyoCd, ByVal vintTenpoCd, ByVal vintBumonCd, ByVal vstrUriageDate, ByVal vstrNohinDate,  ByVal vintKamokuCd, ByVal vintHaisouPatternCd, ByVal vintRowNumber, ByVal vTargetTable)
'************************************************************************
'*	関数名		: Function afInsertKamokuSumData
'*	機能概要	: SVJ_納品明細書・科目計登録
'*	引数		: ByVal vlngKigyoCd          : 企業CD (IN)
'*	　　		: ByVal vintTenpoCd          : 店舗CD (IN)
'*	　　		: ByVal vintBumonCd          : 部門CD (IN)
'*	　　		: ByVal vstrUriageDate       : 売上日 (IN)
'*	　　		: ByVal vstrNohinDate        : 納品日 (IN)
'*	　　		: ByVal vintKamokuCd         : 科目CD (IN)
'*	　　		: ByVal vintHaisouPatternCd  : 配送ﾊﾟﾀｰﾝCD (IN)
'*	　　		: ByVal vintRowNumber        : 行番号 (IN)
'*	　　		: ByVal vTargetTable         : 登録対象テーブル区分 (IN)
'*	戻り値		: True:成功、False:失敗
'*	備考		:
'*  更新履歴　  : Rev 14.2.17 新規作成 by 森川
'*              : Rev 19.4.23 No.19_007  イートアンド新受発注対応 by 松尾み
'*              : Rev 19.7.10  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xintCnt
    
    afInsertKamokuSumData = False

    Dim xTable
    xTable = afGetShoriTargetTableName(vTargetTable, P_CON_OUTPUT_FORM_MEISAI_FOURDENPYO)
    
    Set xParameterList = New ParameterList
    
    xSql = "INSERT INTO [" & xTable & "]("
    xSql = xSql & " [SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[企業名]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[店舗名]"
    xSql = xSql & ",[部門CD]"
    xSql = xSql & ",[部門名称]"
    xSql = xSql & ",[表示ﾌﾗｸﾞ]"
    xSql = xSql & ",[控ﾌﾗｸﾞ]"
    xSql = xSql & ",[ﾍﾟｰｼﾞ数]"
    xSql = xSql & ",[違算ﾌﾗｸﾞ]"
    xSql = xSql & ",[選択ﾌﾗｸﾞ]"
    xSql = xSql & ",[会社名表示ﾌﾗｸﾞ]"
    xSql = xSql & ",[消費税計算区分]"
    xSql = xSql & ",[伝票番号]"
    xSql = xSql & ",[仕入先CD]"
    xSql = xSql & ",[仕入先名]"
    xSql = xSql & ",[営業所CD]"
    xSql = xSql & ",[営業所名]"
    xSql = xSql & ",[科目CD]"
    xSql = xSql & ",[科目名称]"
    xSql = xSql & ",[売上日]"
    xSql = xSql & ",[納品日]"
    xSql = xSql & ",[行番号]"
    xSql = xSql & ",[合計金額]"    
    xSql = xSql & ",[消費税]"
    xSql = xSql & ",[税込金額]"
    xSql = xSql & ",[店舗仕入単価設定区分]"
    If xintKaiPageHaisouPattern = 1 Then
        '--*配送ﾊﾟﾀｰﾝ毎に改ページする場合のみ
        xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
        xSql = xSql & ",[配送ﾊﾟﾀｰﾝ名称]"
    End If
    If vTargetTable = P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE Then
        xSql = xSql & ",[単価ラベル]"
            xSql = xSql & ",[インボイス利用不可文言]"
    End If
	xSql = xSql & ",[表示順用配送ﾙｰﾄCD]"
	xSql = xSql & ",[表示順用優先順位]"
    xSql = xSql & " ) "
    
    xSql = xSql & " SELECT "
    xSql = xSql & " [SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[企業名]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[店舗名]"
    xSql = xSql & ",[部門CD]"
    xSql = xSql & ",[部門名称]"
    xSql = xSql & "," & P_CON_WK_NOHINMEISAI_DISPFLG_KAMOKUSUM & " AS 表示ﾌﾗｸﾞ"
    xSql = xSql & ",0 AS 控ﾌﾗｸﾞ"
    xSql = xSql & ",0 AS ﾍﾟｰｼﾞ数"
    xSql = xSql & ",0 AS 違算ﾌﾗｸﾞ"
    xSql = xSql & ",1 AS 選択ﾌﾗｸﾞ"
    xSql = xSql & ",[会社名表示ﾌﾗｸﾞ]"
    xSql = xSql & ",[消費税計算区分]"
    xSql = xSql & ",99999999 AS 伝票番号"
    xSql = xSql & ",[仕入先CD]"
    xSql = xSql & ",[仕入先名]"
    xSql = xSql & ",[営業所CD]"
    xSql = xSql & ",[営業所名]"
    xSql = xSql & ",[科目CD]"
    xSql = xSql & ",[科目名称]"
    xSql = xSql & ",[売上日]"
    xSql = xSql & ",[納品日]"
    xSql = xSql & ",? AS 行番号"
        Call xParameterList.AddNumeric(vintRowNumber, 1, 0)	    '行番号…numeric(1,0)
    xSql = xSql & ",SUM([合計金額]) AS 合計金額"    
    xSql = xSql & ",SUM([消費税]) AS 消費税"
    xSql = xSql & ",SUM([税込金額]) AS 税込金額"
    xSql = xSql & ",[店舗仕入単価設定区分]"
    If xintKaiPageHaisouPattern = 1 Then
        '--*配送ﾊﾟﾀｰﾝ毎に改ページする場合のみ
        xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
        xSql = xSql & ",[配送ﾊﾟﾀｰﾝ名称]"
    End If   
    If vTargetTable = P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE Then
        xSql = xSql & ",[単価ラベル]"
        xSql = xSql & ",[インボイス利用不可文言]"
    End If
	xSql = xSql & ",[表示順用配送ﾙｰﾄCD]"
	xSql = xSql & ",[表示順用優先順位]"
    
    xSql = xSql & "  FROM [" & xTable & "] AS TMP_納品明細書 WITH (NOLOCK)"
    xSql = xSql & " WHERE [TMP_納品明細書].[SESSIONID] = ? "
    xSql = xSql & " AND [TMP_納品明細書].[作成日時] = ? "
    xSql = xSql & " AND [TMP_納品明細書].[サーバー名] = ? "
    xSql = xSql & " AND [TMP_納品明細書].[企業CD] = ? "
    xSql = xSql & " AND [TMP_納品明細書].[店舗CD] = ? "
    xSql = xSql & " AND [TMP_納品明細書].[部門CD] = ? "
    xSql = xSql & " AND [TMP_納品明細書].[科目CD] = ? "
    
        Call xParameterList.AddVarchar(apstrSessionID,20)	    'SESSIONID…Varchar(20)
        Call xParameterList.AddVarchar(apstrWkCreateTime,19)	'作成日付…Varchar(19)
        Call xParameterList.AddVarchar(apstrServerName,20)	    'サーバー名…Varchar(20)
        Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)	    '企業CD…numeric(8,0)
	    Call xParameterList.AddNumeric(vintTenpoCd, 4, 0)	    '店舗CD…numeric(4,0)
	    Call xParameterList.AddNumeric(vintBumonCd, 4, 0)	    '部門CD…numeric(4,0)
	    Call xParameterList.AddNumeric(vintKamokuCd, 4, 0)	    '科目CD…numeric(4,0)
    xSql = xSql & " AND [TMP_納品明細書].[選択ﾌﾗｸﾞ] = 1 "
    xSql = xSql & " AND [TMP_納品明細書].[表示ﾌﾗｸﾞ] = " & P_CON_WK_NOHINMEISAI_DISPFLG_DENPYOSUM
    xSql = xSql & " AND [TMP_納品明細書].[売上日] = ? "
    xSql = xSql & " AND [TMP_納品明細書].[納品日] = ? "
        Call xParameterList.AddVarchar(vstrUriageDate,10)	    '売上日…Varchar(10)
	    Call xParameterList.AddVarchar(vstrNohinDate,10)	    '納品日…Varchar(10)
    If xintKaiPageHaisouPattern = 1 Then
	'--*配送ﾊﾟﾀｰﾝ毎に改ページする場合
	    xSql = xSql & " AND [TMP_納品明細書].[配送ﾊﾟﾀｰﾝCD] = ?"
	        Call xParameterList.AddNumeric(vintHaisouPatternCd, 4, 0)	    '配送ﾊﾟﾀｰﾝCD…numeric(4,0)
	End If
       
    xSql = xSql & " GROUP BY"
    xSql = xSql & " [SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[企業名]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[店舗名]"
    xSql = xSql & ",[部門CD]"
    xSql = xSql & ",[部門名称]"
    xSql = xSql & ",[会社名表示ﾌﾗｸﾞ]"
    xSql = xSql & ",[消費税計算区分]"
    xSql = xSql & ",[仕入先CD]"
    xSql = xSql & ",[仕入先名]"
    xSql = xSql & ",[営業所CD]"
    xSql = xSql & ",[営業所名]"
    xSql = xSql & ",[科目CD]"
    xSql = xSql & ",[科目名称]"
    xSql = xSql & ",[売上日]"
    xSql = xSql & ",[納品日]"
    xSql = xSql & ",[店舗仕入単価設定区分]"
    If xintKaiPageHaisouPattern = 1 Then
        '--*配送ﾊﾟﾀｰﾝ毎に改ページする場合のみ
        xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
        xSql = xSql & ",[配送ﾊﾟﾀｰﾝ名称]"
    End If
    If vTargetTable = P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE Then
        xSql = xSql & ",[単価ラベル]"
        xSql = xSql & ",[インボイス利用不可文言]"
    End If
	xSql = xSql & ",[表示順用配送ﾙｰﾄCD]"
	xSql = xSql & ",[表示順用優先順位]"
    
    xSql = xSql & " ORDER BY"
    xSql = xSql & " [企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[部門CD]"
    xSql = xSql & ",[売上日]"
    xSql = xSql & ",[納品日]"
    
    If Not cfExecSql_Param(xSql, xParameterList, xintCnt, "afInsertKamokuSumData(meisai_ajax_function.asp)", apstrLogName, apblnConst_DebugMode) Then
        Set xParameterList = Nothing
        apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
        Exit Function
    End If
    
    Set xParameterList = Nothing
    
    
    afInsertKamokuSumData = True
    
End Function

Function afInsertEmptyLine(ByVal vintDispFlg)
'************************************************************************
'*	関数名		: Function afInsertEmptyLine
'*	機能概要	: SVJ_納品明細書・空行データの作成
'*	引数		: ByVal vintDispFlg : 3:科目計前の空行 5:総計前の空行
'*	戻り値		: True:成功、False:失敗
'*	備考		:
'*  更新履歴　  : Rev 14.2.17 新規作成 by 森川
'*              : Rev 19.4.23 No.19_007  イートアンド新受発注対応 by 松尾み
'*              : Rev 19.7.10  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xintCnt
    
    afInsertEmptyLine = False
    
    Dim xTargetTable
    Dim xTable
    For xTargetTable = apPdfOutputLoopFrom To apPdfOutputLoopTo
    
        xTable = afGetShoriTargetTableName(xTargetTable, P_CON_OUTPUT_FORM_MEISAI_FOURDENPYO)

        Set xParameterList = New ParameterList
    
        xSql = "INSERT INTO [" & xTable & "]("
        xSql = xSql & " [SESSIONID]"
        xSql = xSql & ",[作成日時]"
        xSql = xSql & ",[サーバー名]"
        xSql = xSql & ",[企業CD]"
        xSql = xSql & ",[企業名]"
        xSql = xSql & ",[店舗CD]"
        xSql = xSql & ",[店舗名]"
        xSql = xSql & ",[部門CD]"
        xSql = xSql & ",[部門名称]"
        xSql = xSql & ",[表示ﾌﾗｸﾞ]"
        xSql = xSql & ",[控ﾌﾗｸﾞ]"
        xSql = xSql & ",[ﾍﾟｰｼﾞ数]"
        xSql = xSql & ",[選択ﾌﾗｸﾞ]"
        xSql = xSql & ",[会社名表示ﾌﾗｸﾞ]"
        xSql = xSql & ",[消費税計算区分]"
        xSql = xSql & ",[伝票番号]"
        xSql = xSql & ",[仕入先CD]"
        xSql = xSql & ",[仕入先名]"
        xSql = xSql & ",[営業所CD]"
        xSql = xSql & ",[営業所名]"
        xSql = xSql & ",[売上日]"
        xSql = xSql & ",[納品日]"
        xSql = xSql & ",[行番号]"
        xSql = xSql & ",[合計金額]"    
        xSql = xSql & ",[消費税]"
        xSql = xSql & ",[税込金額]"
        xSql = xSql & ",[店舗仕入単価設定区分]"
        If xintKaiPageHaisouPattern = 1 Then
            '--*配送ﾊﾟﾀｰﾝ毎に改ページする場合のみ
            xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
            xSql = xSql & ",[配送ﾊﾟﾀｰﾝ名称]"
        End If
        If xTargetTable = P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE Then
            xSql = xSql & ",[単価ラベル]"
            xSql = xSql & ",[インボイス利用不可文言]"
        End If
	    xSql = xSql & ",[表示順用配送ﾙｰﾄCD]"
	    xSql = xSql & ",[表示順用優先順位]"
        xSql = xSql & " ) "
    
        xSql = xSql & " SELECT "
        xSql = xSql & " [SESSIONID]"
        xSql = xSql & ",[作成日時]"
        xSql = xSql & ",[サーバー名]"
        xSql = xSql & ",[企業CD]"
        xSql = xSql & ",[企業名]"
        xSql = xSql & ",[店舗CD]"
        xSql = xSql & ",[店舗名]"
        xSql = xSql & ",[部門CD]"
        xSql = xSql & ",[部門名称]"
        xSql = xSql & ",? AS 表示ﾌﾗｸﾞ"
            Call xParameterList.AddNumeric(vintDispFlg,1,0)	    '表示ﾌﾗｸﾞ…Numeric(1,0)
        xSql = xSql & ",0 AS 控ﾌﾗｸﾞ"
        xSql = xSql & ",0 AS ﾍﾟｰｼﾞ数"
        xSql = xSql & ",1 AS 選択ﾌﾗｸﾞ"
        xSql = xSql & ",[会社名表示ﾌﾗｸﾞ]"
        xSql = xSql & ",[消費税計算区分]"
        xSql = xSql & ",99999999 AS 伝票番号"
        xSql = xSql & ",[仕入先CD]"
        xSql = xSql & ",[仕入先名]"
        xSql = xSql & ",[営業所CD]"
        xSql = xSql & ",[営業所名]"
        xSql = xSql & ",[売上日]"
        xSql = xSql & ",[納品日]"
        xSql = xSql & ",0 AS 行番号"
        xSql = xSql & ",SUM([合計金額]) AS 合計金額"    
        xSql = xSql & ",SUM([消費税]) AS 消費税"
        xSql = xSql & ",SUM([税込金額]) AS 税込金額"
        xSql = xSql & ",[店舗仕入単価設定区分]"
        If xintKaiPageHaisouPattern = 1 Then
            '--*配送ﾊﾟﾀｰﾝ毎に改ページする場合のみ
            xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
            xSql = xSql & ",[配送ﾊﾟﾀｰﾝ名称]"
        End If
        If xTargetTable = P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE Then
            xSql = xSql & ",[単価ラベル]"
            xSql = xSql & ",[インボイス利用不可文言]"
        End If
	    xSql = xSql & ",[表示順用配送ﾙｰﾄCD]"
	    xSql = xSql & ",[表示順用優先順位]"
    
        xSql = xSql & "  FROM [" & xTable & "] AS TMP_納品明細書 WITH (NOLOCK)"
        xSql = xSql & " WHERE [TMP_納品明細書].[SESSIONID] = ? "
        xSql = xSql & " AND [TMP_納品明細書].[作成日時] = ? "
        xSql = xSql & " AND [TMP_納品明細書].[サーバー名] = ? "
            Call xParameterList.AddVarchar(apstrSessionID,20)	    'SESSIONID…Varchar(20)
            Call xParameterList.AddVarchar(apstrWkCreateTime,19)	'作成日付…Varchar(19)
            Call xParameterList.AddVarchar(apstrServerName,20)	    'サーバー名…Varchar(20)
        xSql = xSql & " AND [TMP_納品明細書].[選択ﾌﾗｸﾞ] = 1 "
        xSql = xSql & " AND [TMP_納品明細書].[表示ﾌﾗｸﾞ] = " & P_CON_WK_NOHINMEISAI_DISPFLG_DENPYOSUM
    
        xSql = xSql & " GROUP BY"
        xSql = xSql & " [SESSIONID]"
        xSql = xSql & ",[作成日時]"
        xSql = xSql & ",[サーバー名]"
        xSql = xSql & ",[企業CD]"
        xSql = xSql & ",[企業名]"
        xSql = xSql & ",[店舗CD]"
        xSql = xSql & ",[店舗名]"
        xSql = xSql & ",[部門CD]"
        xSql = xSql & ",[部門名称]"
        xSql = xSql & ",[会社名表示ﾌﾗｸﾞ]"
        xSql = xSql & ",[消費税計算区分]"
        xSql = xSql & ",[仕入先CD]"
        xSql = xSql & ",[仕入先名]"
        xSql = xSql & ",[営業所CD]"
        xSql = xSql & ",[営業所名]"
        xSql = xSql & ",[売上日]"
        xSql = xSql & ",[納品日]"
        xSql = xSql & ",[店舗仕入単価設定区分]"
        If xintKaiPageHaisouPattern = 1 Then
            '--*配送ﾊﾟﾀｰﾝ毎に改ページする場合のみ
            xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
            xSql = xSql & ",[配送ﾊﾟﾀｰﾝ名称]"
        End If
        If xTargetTable = P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE Then
            xSql = xSql & ",[単価ラベル]"
            xSql = xSql & ",[インボイス利用不可文言]"
        End If
	    xSql = xSql & ",[表示順用配送ﾙｰﾄCD]"
	    xSql = xSql & ",[表示順用優先順位]"
    
        If Not cfExecSql_Param(xSql, xParameterList, xintCnt, "afInsertEmptyLine(meisai_ajax_function.asp)", apstrLogName, apblnConst_DebugMode) Then
            Set xParameterList = Nothing
            apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
            Exit Function
        End If
    
        Set xParameterList = Nothing
    Next 
    
    afInsertEmptyLine = True
    
End Function

Function afInsertSumDataForTaxRates(ByVal vSumInfo, ByVal vintHacchuKubun)
'************************************************************************
'*	関数名		: Function afInsertSumDataForTaxRates
'*	機能概要	: SVJ_納品明細書・税率毎の合計行登録
'*  引数        : ByRef rSumInfo            : 伝票別税種別合計情報
'*	    		: ByVal vintHacchuKubun     : 発注区分(IN)
'*	戻り値		: True:成功、False:失敗
'*	備考		:
'*  更新履歴　  : Rev 19.7.10  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xintCnt
    
    afInsertSumDataForTaxRates = False
    

    Dim xIdx
    Dim xCount
    Dim xTempTax
    Dim xTempKingaku
    Dim xTempLabel
    For xIdx = 0 To UBound(vSumInfo, 2)
        If CStr(vSumInfo(P_CON_TAX_CALCULATE_KUBUN, xIdx)) = "1" Then '伝票単位のみ
            xCount = 0
            xTempTax = ""
            xTempKingaku = ""
            xTempLabel = ""
    
            '旧税
            If CStr(vSumInfo(P_CON_SUM_COLUMN_INCLUDETAX_SUM_OLD, xIdx)) <> "0" Then
                xTempTax = xTempTax & vSumInfo(P_CON_SUM_COLUMN_TAX_MONEY_OLD, xIdx) & ","
                xTempKingaku = xTempKingaku & vSumInfo(P_CON_SUM_COLUMN_EXCLUDETAX_SUM_OLD, xIdx) & ","
                xTempLabel = xTempLabel & "旧税率対象" & ","
                xCount = xCount + 1
            End If

            '軽減
            If CStr(vSumInfo(P_CON_SUM_COLUMN_INCLUDETAX_REDUCED, xIdx)) <> "0" Then
                xTempTax = xTempTax & vSumInfo(P_CON_SUM_COLUMN_TAX_MONEY_REDUCED, xIdx) & ","
                xTempKingaku = xTempKingaku & vSumInfo(P_CON_SUM_COLUMN_EXCLUDETAX_REDUCED, xIdx) & ","
                xTempLabel = xTempLabel & vSumInfo(P_CON_SUM_COLUMN_REDUCED_TAX_RATE, xIdx) & "%対象" & ","
                xCount = xCount + 1
            End If

            '標準
            If CStr(vSumInfo(P_CON_SUM_COLUMN_INCLUDETAX_STANDARD, xIdx)) <> "0" Then
                xTempTax = xTempTax & vSumInfo(P_CON_SUM_COLUMN_TAX_MONEY_STANDARD, xIdx) & ","
                xTempKingaku = xTempKingaku & vSumInfo(P_CON_SUM_COLUMN_EXCLUDETAX_STANDARD, xIdx) & ","
                xTempLabel = xTempLabel & vSumInfo(P_CON_SUM_COLUMN_STANDARD_TAX_RATE, xIdx) & "%対象" & ","
                xCount = xCount + 1
            End If

            '非課税
            If CStr(vSumInfo(P_CON_SUM_COLUMN_HIKAZEI, xIdx)) <> "0" Then
                xTempTax = xTempTax & "0" & ","
                xTempKingaku = xTempKingaku & vSumInfo(P_CON_SUM_COLUMN_HIKAZEI, xIdx) & ","
                xTempLabel = xTempLabel & "非課税対象" & ","
                xCount = xCount + 1
            End If

            If xCount <> 0 Then
                If xCount Mod 2 <> 0 Then
                    '取得した税率が2の倍数ではない場合、後ろに追加
                    xTempTax = xTempTax & "0"
                    xTempKingaku = xTempKingaku & "0"
                    xCount = xCount + 1
                Else
                    '取得した税率が2の倍数である場合、後ろのカンマ削除
                    xTempTax = Left(xTempTax, Len(xTempTax) - 1)
                    xTempKingaku = Left(xTempKingaku, Len(xTempKingaku) - 1)
                    xTempLabel = Left(xTempLabel, Len(xTempLabel) - 1)    
                End If
        
                Dim xIdx2
                Dim xInsertTax
                Dim xInsertKingaku
                Dim xInsertLabel
                xInsertTax = Split(xTempTax, ",")
                xInsertKingaku = Split(xTempKingaku, ",")
                xInsertLabel = Split(xTempLabel, ",")
                For xIdx2 = 0 To xCount - 1 STEP 2
            
                    Set xParameterList = New ParameterList
    
                    xSql = "INSERT INTO [SVJ_納品明細書k]("
                    xSql = xSql & " [SESSIONID]"
                    xSql = xSql & ",[作成日時]"
                    xSql = xSql & ",[サーバー名]"
                    xSql = xSql & ",[企業CD]"
                    xSql = xSql & ",[企業名]"
                    xSql = xSql & ",[店舗CD]"
                    xSql = xSql & ",[店舗名]"
                    xSql = xSql & ",[部門CD]"
                    xSql = xSql & ",[部門名称]"
                    xSql = xSql & ",[表示ﾌﾗｸﾞ]"
                    xSql = xSql & ",[控ﾌﾗｸﾞ]"
                    xSql = xSql & ",[ﾍﾟｰｼﾞ数]"
                    xSql = xSql & ",[選択ﾌﾗｸﾞ]"
                    xSql = xSql & ",[会社名表示ﾌﾗｸﾞ]"
                    xSql = xSql & ",[消費税計算区分]"
                    xSql = xSql & ",[伝票番号]"
                    xSql = xSql & ",[仕入先CD]"
                    xSql = xSql & ",[仕入先名]"
                    xSql = xSql & ",[営業所CD]"
                    xSql = xSql & ",[営業所名]"
                    xSql = xSql & ",[売上日]"
                    xSql = xSql & ",[納品日]"
                    xSql = xSql & ",[行番号]"
                    xSql = xSql & ",[店舗仕入単価設定区分]"
                    If xintKaiPageHaisouPattern = 1 Then
                        '--*配送ﾊﾟﾀｰﾝ毎に改ページする場合のみ
                        xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
                        xSql = xSql & ",[配送ﾊﾟﾀｰﾝ名称]"
                    End If
                    xSql = xSql & ",[単価ラベル]"
                    xSql = xSql & ",[インボイス利用不可文言]"
                    xSql = xSql & ",[ラベル用_税率1]"
                    xSql = xSql & ",[合計金額_税率1]"
                    xSql = xSql & ",[消費税_税率1]"
                    xSql = xSql & ",[ラベル用_税率2]"
                    xSql = xSql & ",[合計金額_税率2]"
                    xSql = xSql & ",[消費税_税率2]"
	                xSql = xSql & ",[表示順用配送ﾙｰﾄCD]"
	                xSql = xSql & ",[表示順用優先順位]"
                    xSql = xSql & " ) "
    
                    xSql = xSql & " SELECT "
                    xSql = xSql & " [SVJ_納品明細書k].[SESSIONID]"
                    xSql = xSql & ",[SVJ_納品明細書k].[作成日時]"
                    xSql = xSql & ",[SVJ_納品明細書k].[サーバー名]"
                    xSql = xSql & ",[SVJ_納品明細書k].[企業CD]"
                    xSql = xSql & ",[SVJ_納品明細書k].[企業名]"
                    xSql = xSql & ",[SVJ_納品明細書k].[店舗CD]"
                    xSql = xSql & ",[SVJ_納品明細書k].[店舗名]"
                    xSql = xSql & ",[SVJ_納品明細書k].[部門CD]"
                    xSql = xSql & ",[SVJ_納品明細書k].[部門名称]"
                    xSql = xSql & "," & P_CON_WK_NOHINMEISAI_DISPFLG_SUM_1 + (xIdx2 / 2) & " AS 表示ﾌﾗｸﾞ" '7:合計行1 8:合計行2
                    xSql = xSql & ",0 AS 控ﾌﾗｸﾞ"
                    xSql = xSql & ",0 AS ﾍﾟｰｼﾞ数"
                    xSql = xSql & ",1 AS 選択ﾌﾗｸﾞ"
                    xSql = xSql & ",[SVJ_納品明細書k].[会社名表示ﾌﾗｸﾞ]"
                    xSql = xSql & ",[SVJ_納品明細書k].[消費税計算区分]"
                    xSql = xSql & ",99999999 AS 伝票番号"
                    xSql = xSql & ",[SVJ_納品明細書k].[仕入先CD]"
                    xSql = xSql & ",[SVJ_納品明細書k].[仕入先名]"
                    xSql = xSql & ",[SVJ_納品明細書k].[営業所CD]"
                    xSql = xSql & ",[SVJ_納品明細書k].[営業所名]"
                    xSql = xSql & ",[SVJ_納品明細書k].[売上日]"
                    xSql = xSql & ",[SVJ_納品明細書k].[納品日]"
                    xSql = xSql & ",0 AS 行番号"
                    xSql = xSql & ",[SVJ_納品明細書k].[店舗仕入単価設定区分]"
                    If xintKaiPageHaisouPattern = 1 Then
                        '--*配送ﾊﾟﾀｰﾝ毎に改ページする場合のみ
                        xSql = xSql & ",[SVJ_納品明細書k].[配送ﾊﾟﾀｰﾝCD]"
                        xSql = xSql & ",[SVJ_納品明細書k].[配送ﾊﾟﾀｰﾝ名称]"
                    End If
                    xSql = xSql & ",[単価ラベル]"    
                    xSql = xSql & ",[インボイス利用不可文言]"
                    xSql = xSql & ", ? AS [ラベル用_税率1]"
                    xSql = xSql & ", ? AS [合計金額_税率1]"
                    xSql = xSql & ", ? AS [消費税_税率1]"
                    xSql = xSql & ", ? AS [ラベル用_税率2]"
                    xSql = xSql & ", ? AS [合計金額_税率2]"
                    xSql = xSql & ", ? AS [消費税_税率2]"
                    Call xParameterList.AddVarchar(xInsertLabel(xIdx2),20)	        'ラベル…Varchar(20)
                    Call xParameterList.AddNumeric(xInsertKingaku(xIdx2),16, 0)	    '金額…Numeric(16)
                    Call xParameterList.AddNumeric(xInsertTax(xIdx2),16, 0)	        '消費税…Numeric(16)
                    Call xParameterList.AddVarchar(xInsertLabel(xIdx2 + 1),20)	    'ラベル…Varchar(20)
                    Call xParameterList.AddNumeric(xInsertKingaku(xIdx2 + 1),16, 0)	'金額…Numeric(16)
                    Call xParameterList.AddNumeric(xInsertTax(xIdx2 + 1),16, 0)	    '消費税…Numeric(16)
	                xSql = xSql & ",[表示順用配送ﾙｰﾄCD]"
	                xSql = xSql & ",[表示順用優先順位]"
    
                    xSql = xSql & "  FROM [SVJ_納品明細書k] WITH (NOLOCK)"
                    xSql = xSql & " WHERE [SVJ_納品明細書k].[SESSIONID] = ? "
                    xSql = xSql & " AND [SVJ_納品明細書k].[作成日時] = ? "
                    xSql = xSql & " AND [SVJ_納品明細書k].[サーバー名] = ? "
                    Call xParameterList.AddVarchar(apstrSessionID,20)	    'SESSIONID…Varchar(20)
                    Call xParameterList.AddVarchar(apstrWkCreateTime,19)	'作成日付…Varchar(19)
                    Call xParameterList.AddVarchar(apstrServerName,20)	    'サーバー名…Varchar(20)
                    xSql = xSql & " AND [SVJ_納品明細書k].[選択ﾌﾗｸﾞ] = 1 "
                    xSql = xSql & " AND [SVJ_納品明細書k].[表示ﾌﾗｸﾞ] = " & P_CON_WK_NOHINMEISAI_DISPFLG_MEISAI
                    xSql = xSql & " AND [SVJ_納品明細書k].[行番号] = 1 "
                    xSql = xSql & " AND [SVJ_納品明細書k].[企業CD] = ? "
                    xSql = xSql & " AND [SVJ_納品明細書k].[売上日] = ? "
                    xSql = xSql & " AND [SVJ_納品明細書k].[納品日] = ? "
                    xSql = xSql & " AND [SVJ_納品明細書k].[店舗CD] = ? "
                    xSql = xSql & " AND [SVJ_納品明細書k].[部門CD] = ? "
                    xSql = xSql & " AND [SVJ_納品明細書k].[仕入先CD] = ? "
                    xSql = xSql & " AND [SVJ_納品明細書k].[営業所CD] = ? "
                    Call xParameterList.AddNumeric(vSumInfo(P_CON_KIGYO_CODE, xIdx), 8, 0)	    '企業CD…Numeric(8)
                    Call xParameterList.AddVarchar(vSumInfo(P_CON_URIAGEBI, xIdx), 10)	        '売上日…Varchar(20)
                    Call xParameterList.AddVarchar(vSumInfo(P_CON_NOUHINBI, xIdx), 10)	        '納品日…Varchar(20)
                    Call xParameterList.AddNumeric(vSumInfo(P_CON_TENPO_CODE     , xIdx), 4, 0)	'店舗CD…Numeric(4)
                    Call xParameterList.AddNumeric(vSumInfo(P_CON_BUMON_CODE     , xIdx), 4, 0)	'部門CD…Numeric(4)
                    Call xParameterList.AddNumeric(vSumInfo(P_CON_SHIIRESAKI_CODE, xIdx), 8, 0)	'仕入先CD…Numeric(8)
                    Call xParameterList.AddNumeric(vSumInfo(P_CON_EIGYOSHO_CODE  , xIdx), 4, 0)	'営業所CD…Numeric(4)
    
                    If xintKaiPageHaisouPattern = 1 Then
                        '--*配送ﾊﾟﾀｰﾝ毎に改ページする場合のみ
                        xSql = xSql & " AND [SVJ_納品明細書k].[配送ﾊﾟﾀｰﾝCD]   = ? "
                    Call xParameterList.AddNumeric(vSumInfo(P_CON_HAISOU_CODE, xIdx), 4, 0)	    '配送パターンCD…Numeric(4,0)
                    End If

                    xSql = xSql & " GROUP BY"
                    xSql = xSql & "  [SVJ_納品明細書k].[SESSIONID]"
                    xSql = xSql & ", [SVJ_納品明細書k].[作成日時]"
                    xSql = xSql & ", [SVJ_納品明細書k].[サーバー名]"
                    xSql = xSql & ", [SVJ_納品明細書k].[企業CD]"
                    xSql = xSql & ", [SVJ_納品明細書k].[企業名]"
                    xSql = xSql & ", [SVJ_納品明細書k].[店舗CD]"
                    xSql = xSql & ", [SVJ_納品明細書k].[店舗名]"
                    xSql = xSql & ", [SVJ_納品明細書k].[部門CD]"
                    xSql = xSql & ", [SVJ_納品明細書k].[部門名称]"
                    xSql = xSql & ", [SVJ_納品明細書k].[会社名表示ﾌﾗｸﾞ]"
                    xSql = xSql & ", [SVJ_納品明細書k].[消費税計算区分]"
                    xSql = xSql & ", [SVJ_納品明細書k].[仕入先CD]"
                    xSql = xSql & ", [SVJ_納品明細書k].[仕入先名]"
                    xSql = xSql & ", [SVJ_納品明細書k].[営業所CD]"
                    xSql = xSql & ", [SVJ_納品明細書k].[営業所名]"
                    xSql = xSql & ", [SVJ_納品明細書k].[売上日]"
                    xSql = xSql & ", [SVJ_納品明細書k].[納品日]"
                    xSql = xSql & ", [SVJ_納品明細書k].[店舗仕入単価設定区分]"
                    If xintKaiPageHaisouPattern = 1 Then
                        '--*配送ﾊﾟﾀｰﾝ毎に改ページする場合のみ
                        xSql = xSql & ", [SVJ_納品明細書k].[配送ﾊﾟﾀｰﾝCD]"
                        xSql = xSql & ", [SVJ_納品明細書k].[配送ﾊﾟﾀｰﾝ名称]"
                    End If
                    xSql = xSql & ", [SVJ_納品明細書k].[単価ラベル]"
                    xSql = xSql & ",[インボイス利用不可文言]"
	                xSql = xSql & ",[表示順用配送ﾙｰﾄCD]"
	                xSql = xSql & ",[表示順用優先順位]"

    
                    If Not cfExecSql_Param(xSql, xParameterList, xintCnt, "afInsertSumDataForTaxRates(meisai_ajax_function.asp)", apstrLogName, apblnConst_DebugMode) Then
                        Set xParameterList = Nothing
                        apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
                        Exit Function
                    End If
    
                    Set xParameterList = Nothing
                Next            
            End If
        End If

    Next
    
    afInsertSumDataForTaxRates = True
    
End Function

Function afInsertAllSumData()
'************************************************************************
'*	関数名		: Function afInsertAllSumData
'*	機能概要	: SVJ_納品明細書・総計登録
'*  引数        : 無し
'*	戻り値		: True:成功、False:失敗
'*	備考		:
'*  更新履歴　  : Rev 14.2.17 新規作成 by 森川
'*              : Rev 19.4.23 No.19_007  イートアンド新受発注対応 by 松尾み
'*              : Rev 19.7.10  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xintCnt
    
    afInsertAllSumData = False
    
    Dim xTargetTable
    Dim xTable
    For xTargetTable = apPdfOutputLoopFrom To apPdfOutputLoopTo
    
        xTable = afGetShoriTargetTableName(xTargetTable, P_CON_OUTPUT_FORM_MEISAI_FOURDENPYO)

        Set xParameterList = New ParameterList
    
        xSql = "INSERT INTO [" & xTable & "]("
        xSql = xSql & " [SESSIONID]"
        xSql = xSql & ",[作成日時]"
        xSql = xSql & ",[サーバー名]"
        xSql = xSql & ",[企業CD]"
        xSql = xSql & ",[企業名]"
        xSql = xSql & ",[店舗CD]"
        xSql = xSql & ",[店舗名]"
        xSql = xSql & ",[部門CD]"
        xSql = xSql & ",[部門名称]"
        xSql = xSql & ",[表示ﾌﾗｸﾞ]"
        xSql = xSql & ",[控ﾌﾗｸﾞ]"
        xSql = xSql & ",[ﾍﾟｰｼﾞ数]"
        xSql = xSql & ",[選択ﾌﾗｸﾞ]"
        xSql = xSql & ",[会社名表示ﾌﾗｸﾞ]"
        xSql = xSql & ",[消費税計算区分]"
        xSql = xSql & ",[伝票番号]"
        xSql = xSql & ",[仕入先CD]"
        xSql = xSql & ",[仕入先名]"
        xSql = xSql & ",[営業所CD]"
        xSql = xSql & ",[営業所名]"
        xSql = xSql & ",[売上日]"
        xSql = xSql & ",[納品日]"
        xSql = xSql & ",[行番号]"
        xSql = xSql & ",[合計金額]"    
        xSql = xSql & ",[消費税]"
        xSql = xSql & ",[税込金額]"
        xSql = xSql & ",[店舗仕入単価設定区分]"
        If xintKaiPageHaisouPattern = 1 Then
            '--*配送ﾊﾟﾀｰﾝ毎に改ページする場合のみ
            xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
            xSql = xSql & ",[配送ﾊﾟﾀｰﾝ名称]"
        End If
        If xTargetTable = P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE Then
            xSql = xSql & ",[単価ラベル]"
            xSql = xSql & ",[インボイス利用不可文言]"
            xSql = xSql & ", [合計欄_税抜合計] "
            xSql = xSql & ", [合計欄_消費税] "
            xSql = xSql & ", [合計欄_税込合計] "
            xSql = xSql & ", [合計欄_旧税率_税抜合計] "
            xSql = xSql & ", [合計欄_旧税率_消費税] "
            xSql = xSql & ", [合計欄_旧税率_税込合計] "
            xSql = xSql & ", [合計欄_旧税率_内税込合計] "
            xSql = xSql & ", [合計欄_軽減税率_税率値] "
            xSql = xSql & ", [合計欄_軽減税率_税抜合計] "
            xSql = xSql & ", [合計欄_軽減税率_消費税] "
            xSql = xSql & ", [合計欄_軽減税率_税込合計] "
            xSql = xSql & ", [合計欄_軽減税率_内税込合計] "
            xSql = xSql & ", [合計欄_標準税率_税率値] "
            xSql = xSql & ", [合計欄_標準税率_税抜合計] "
            xSql = xSql & ", [合計欄_標準税率_消費税] "
            xSql = xSql & ", [合計欄_標準税率_税込合計] "
            xSql = xSql & ", [合計欄_標準税率_内税込合計] "
            xSql = xSql & ", [合計欄_非課税合計] "
        End If
	    xSql = xSql & ",[表示順用配送ﾙｰﾄCD]"
	    xSql = xSql & ",[表示順用優先順位]"
        xSql = xSql & " ) "
    
        xSql = xSql & " SELECT "
        xSql = xSql & " [SESSIONID]"
        xSql = xSql & ",[作成日時]"
        xSql = xSql & ",[サーバー名]"
        xSql = xSql & ",[企業CD]"
        xSql = xSql & ",[企業名]"
        xSql = xSql & ",[店舗CD]"
        xSql = xSql & ",[店舗名]"
        xSql = xSql & ",[部門CD]"
        xSql = xSql & ",[部門名称]"
        If xTargetTable = P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE Then
            xSql = xSql & "," & P_CON_WK_NOHINMEISAI_DISPFLG_ALLSUM & " AS 表示ﾌﾗｸﾞ"
        Else
            xSql = xSql & ", 6 AS 表示ﾌﾗｸﾞ"
        End If
        xSql = xSql & ",0 AS 控ﾌﾗｸﾞ"
        xSql = xSql & ",0 AS ﾍﾟｰｼﾞ数"
        xSql = xSql & ",1 AS 選択ﾌﾗｸﾞ"
        xSql = xSql & ",[会社名表示ﾌﾗｸﾞ]"
        xSql = xSql & ",[消費税計算区分]"
        xSql = xSql & ",99999999 AS 伝票番号"
        xSql = xSql & ",[仕入先CD]"
        xSql = xSql & ",[仕入先名]"
        xSql = xSql & ",[営業所CD]"
        xSql = xSql & ",[営業所名]"
        xSql = xSql & ",[売上日]"
        xSql = xSql & ",[納品日]"
        xSql = xSql & ",0 AS 行番号"
        xSql = xSql & ",SUM([合計金額]) AS 合計金額"    
        xSql = xSql & ",SUM([消費税]) AS 消費税"
        xSql = xSql & ",SUM([税込金額]) AS 税込金額"
        xSql = xSql & ",[店舗仕入単価設定区分]"
        If xintKaiPageHaisouPattern = 1 Then
            '--*配送ﾊﾟﾀｰﾝ毎に改ページする場合のみ
            xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
            xSql = xSql & ",[配送ﾊﾟﾀｰﾝ名称]"
        End If
        If xTargetTable = P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE Then
            xSql = xSql & ",[単価ラベル]"
            xSql = xSql & ",[インボイス利用不可文言]"
            xSql = xSql & ", SUM([合計欄_税抜合計]) AS 合計欄_税抜合計 "
            xSql = xSql & ", SUM([合計欄_消費税]) AS 合計欄_消費税 "
            xSql = xSql & ", SUM([合計欄_税込合計]) AS 合計欄_税込合計 "
            xSql = xSql & ", SUM([合計欄_旧税率_税抜合計]) AS 合計欄_旧税率_税抜合計 "
            xSql = xSql & ", SUM([合計欄_旧税率_消費税]) AS 合計欄_旧税率_消費税 "
            xSql = xSql & ", SUM([合計欄_旧税率_税込合計]) AS 合計欄_旧税率_税込合計 "
            xSql = xSql & ", SUM([合計欄_旧税率_内税込合計]) AS 合計欄_旧税率_内税込合計 "
            xSql = xSql & ", MAX([合計欄_軽減税率_税率値]) AS 合計欄_軽減税率_税率値 "
            xSql = xSql & ", SUM([合計欄_軽減税率_税抜合計]) AS 合計欄_軽減税率_税抜合計 "
            xSql = xSql & ", SUM([合計欄_軽減税率_消費税]) AS 合計欄_軽減税率_消費税 "
            xSql = xSql & ", SUM([合計欄_軽減税率_税込合計]) AS 合計欄_軽減税率_税込合計 "
            xSql = xSql & ", SUM([合計欄_軽減税率_内税込合計]) AS 合計欄_軽減税率_内税込合計 "
            xSql = xSql & ", MAX([合計欄_標準税率_税率値]) AS 合計欄_標準税率_税率値 "
            xSql = xSql & ", SUM([合計欄_標準税率_税抜合計]) AS 合計欄_標準税率_税抜合計 "
            xSql = xSql & ", SUM([合計欄_標準税率_消費税]) AS 合計欄_標準税率_消費税 "
            xSql = xSql & ", SUM([合計欄_標準税率_税込合計]) AS 合計欄_標準税率_税込合計 "
            xSql = xSql & ", SUM([合計欄_標準税率_内税込合計]) AS 合計欄_標準税率_内税込合計 "
            xSql = xSql & ", SUM([合計欄_非課税合計]) AS 合計欄_非課税合計 "
        End If
	    xSql = xSql & ",[表示順用配送ﾙｰﾄCD]"
	    xSql = xSql & ",[表示順用優先順位]"
    
        xSql = xSql & "  FROM [" & xTable & "] AS TMP_納品明細書 WITH (NOLOCK)"
        xSql = xSql & " WHERE [TMP_納品明細書].[SESSIONID] = ? "
        xSql = xSql & " AND [TMP_納品明細書].[作成日時] = ? "
        xSql = xSql & " AND [TMP_納品明細書].[サーバー名] = ? "
            Call xParameterList.AddVarchar(apstrSessionID,20)	    'SESSIONID…Varchar(20)
            Call xParameterList.AddVarchar(apstrWkCreateTime,19)	'作成日付…Varchar(19)
            Call xParameterList.AddVarchar(apstrServerName,20)	    'サーバー名…Varchar(20)
        xSql = xSql & " AND [TMP_納品明細書].[選択ﾌﾗｸﾞ] = 1 "
        xSql = xSql & " AND [TMP_納品明細書].[表示ﾌﾗｸﾞ] = " & P_CON_WK_NOHINMEISAI_DISPFLG_DENPYOSUM
    
        xSql = xSql & " GROUP BY"
        xSql = xSql & " [SESSIONID]"
        xSql = xSql & ",[作成日時]"
        xSql = xSql & ",[サーバー名]"
        xSql = xSql & ",[企業CD]"
        xSql = xSql & ",[企業名]"
        xSql = xSql & ",[店舗CD]"
        xSql = xSql & ",[店舗名]"
        xSql = xSql & ",[部門CD]"
        xSql = xSql & ",[部門名称]"
        xSql = xSql & ",[会社名表示ﾌﾗｸﾞ]"
        xSql = xSql & ",[消費税計算区分]"
        xSql = xSql & ",[仕入先CD]"
        xSql = xSql & ",[仕入先名]"
        xSql = xSql & ",[営業所CD]"
        xSql = xSql & ",[営業所名]"
        xSql = xSql & ",[売上日]"
        xSql = xSql & ",[納品日]"
        xSql = xSql & ",[店舗仕入単価設定区分]"
        If xintKaiPageHaisouPattern = 1 Then
            '--*配送ﾊﾟﾀｰﾝ毎に改ページする場合のみ
            xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
            xSql = xSql & ",[配送ﾊﾟﾀｰﾝ名称]"
        End If
        If xTargetTable = P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE Then
            xSql = xSql & ",[単価ラベル]"
            xSql = xSql & ",[インボイス利用不可文言]"
        End If
	    xSql = xSql & ",[表示順用配送ﾙｰﾄCD]"
	    xSql = xSql & ",[表示順用優先順位]"
    
        If Not cfExecSql_Param(xSql, xParameterList, xintCnt, "afInsertAllSumData(meisai_ajax_function.asp)", apstrLogName, apblnConst_DebugMode) Then
            Set xParameterList = Nothing
            apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
            Exit Function
        End If
    
        Set xParameterList = Nothing
    Next
    
    afInsertAllSumData = True
    
End Function

Function afSetPageNumber()
'************************************************************************
'*	関数名		: Function afSetPageNumber
'*	機能概要	: SVJ_納品明細書・ページ数セット
'*	引数		: 無し
'*	戻り値		: True:成功、False:失敗
'*	備考		:
'*  更新履歴　  : Rev 14.2.17 新規作成 by 森川
'*              : Rev 19.4.23 No.19_007  イートアンド新受発注対応 by 松尾み
'*              : Rev 19.7.10  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'************************************************************************
    '【項目INDEX】
    Const X_CON_COL_PAGEKEY         = 0     '改ページキー
    Const X_CON_COL_KIGYOCD         = 1     '企業CD
    Const X_CON_COL_TENPOCD         = 2     '店舗CD
    Const X_CON_COL_BUMONCD         = 3     '部門CD
    Const X_CON_COL_URIAGEDATE      = 4     '売上日
    Const X_CON_COL_NOHINDATE       = 5     '納品日
    Const X_CON_COL_DENPYONUMBER    = 6     '伝票番号
    Const X_CON_COL_HAISOUPATTERN   = 7     '配送ﾊﾟﾀｰﾝCD
    
    Dim xSql
    Dim xParameterList
    Dim xintCnt
    Dim xTempTbl()
    Dim xIdx
    
    Dim xTempKey            '改ページキー
    Dim xPageNumber         'ﾍﾟｰｼﾞ数
    Dim xDenpyoCnt          'ﾍﾟｰｼﾞ内の伝票数
    Dim xDenpyoNumber       '伝票番号
    Dim xTempHaisouPattern  '配送ﾊﾟﾀｰﾝCD
    
    
    afSetPageNumber = False
    
    Dim xTargetTable
    Dim xTable
    For xTargetTable = apPdfOutputLoopFrom To apPdfOutputLoopTo
    
        If xTargetTable = P_CON_SHORI_TARGET_TABLE_BEFORE_REDUCE Then
            xTable = "SVJ_納品明細書"
        Else
            xTable = "SVJ_納品明細書k"
        End If
    
        '◆改ページキー毎にデータを取得する
    
        Set xParameterList = New ParameterList

        xSql = " SELECT "
        xSql = xSql & "  RIGHT('00000000' + CONVERT(VARCHAR,[企業CD]), 8)"
        xSql = xSql & "+ RIGHT('0000' + CONVERT(VARCHAR,[店舗CD]), 4)"
        xSql = xSql & "+ RIGHT('0000' + CONVERT(VARCHAR,[部門CD]), 4)"
        xSql = xSql & "+ REPLACE([売上日],'/','')"
        xSql = xSql & "+ REPLACE([納品日],'/','')"
        '▼配送ﾊﾟﾀｰﾝで改ﾍﾟｰｼﾞする場合のみ
        If xintKaiPageHaisouPattern = 1 Then
            xSql = xSql & "+ RIGHT('0000' + CONVERT(VARCHAR,[配送ﾊﾟﾀｰﾝCD]), 4)"
        End If
        xSql = xSql & " AS 改ページキー"
        xSql = xSql & ",[企業CD]"
        xSql = xSql & ",[店舗CD]"
        xSql = xSql & ",[部門CD]"
        xSql = xSql & ",[売上日]"
        xSql = xSql & ",[納品日]"
        xSql = xSql & ",[伝票番号]"
        '▼配送ﾊﾟﾀｰﾝで改ﾍﾟｰｼﾞする場合のみ
        If xintKaiPageHaisouPattern = 1 Then
            xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
        End If
        xSql = xSql & "  FROM [" & xTable & "] AS TMP_納品明細書 WITH (NOLOCK)"
        xSql = xSql & " WHERE [TMP_納品明細書].[SESSIONID] = ? "
        xSql = xSql & " AND [TMP_納品明細書].[作成日時] = ? "
        xSql = xSql & " AND [TMP_納品明細書].[サーバー名] = ? "
            Call xParameterList.AddVarchar(apstrSessionID,20)	    'SESSIONID…Varchar(20)
            Call xParameterList.AddVarchar(apstrWkCreateTime,19)	'作成日付…Varchar(19)
            Call xParameterList.AddVarchar(apstrServerName,20)	    'サーバー名…Varchar(20)
        xSql = xSql & " AND [TMP_納品明細書].[選択ﾌﾗｸﾞ] = 1 "
        xSql = xSql & " AND ([TMP_納品明細書].[表示ﾌﾗｸﾞ] = " & P_CON_WK_NOHINMEISAI_DISPFLG_DENPYOSUM
        If xintDispKamokuSum = 1 Then
            xSql = xSql & "      OR [TMP_納品明細書].[表示ﾌﾗｸﾞ] = " & P_CON_WK_NOHINMEISAI_DISPFLG_KAMOKUSUM
        Else
            If xTargetTable = P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE Then
                xSql = xSql & "      OR [TMP_納品明細書].[表示ﾌﾗｸﾞ] = " & P_CON_WK_NOHINMEISAI_DISPFLG_ALLSUM
            Else
                xSql = xSql & "      OR [TMP_納品明細書].[表示ﾌﾗｸﾞ] = 6 "
            End If
        End If
        xSql = xSql &  ") "
    
        xSql = xSql & " ORDER BY"
        xSql = xSql & " [企業CD]"
        xSql = xSql & ",[店舗CD]"
        xSql = xSql & ",[部門CD]"
        xSql = xSql & ",[売上日]"
        xSql = xSql & ",[納品日]"
        '▼配送ﾊﾟﾀｰﾝで改ﾍﾟｰｼﾞする場合のみ
        If xintKaiPageHaisouPattern = 1 Then
            xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
        End If
        xSql = xSql & ",[伝票番号]"
        xSql = xSql & ",[行番号]"
        xSql = xSql & ",[表示ﾌﾗｸﾞ]"
    
        Select Case cfMkArraySearchData_Param(xSql, xParameterList, xintCnt, xTempTbl, "afSetPageNumber(meisai_ajax_function.asp)", apstrLogName, apblnConst_DebugMode)
	    Case SQL_NG
		    Set xParameterList = Nothing
		    apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
		    Exit Function
	    Case SQL_DATA_NONE
		    Set xParameterList = Nothing
		    apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
		    Exit Function
	    Case Else
        End Select
    
        Set xParameterList = Nothing
    
        '◆ﾍﾟｰｼﾞ数のセット
        xDenpyoCnt      = 1
        xPageNumber     = 1
        xTempKey        = cfTryCStr(xTempTbl(X_CON_COL_PAGEKEY,0))
        xDenpyoNumber   = cfTryCLng(xTempTbl(X_CON_COL_DENPYONUMBER,0),0)
        For xIdx = 0 To UBound(xTempTbl,2)
            If Not (xDenpyoNumber = 99999999 And cfTryCLng(xTempTbl(X_CON_COL_DENPYONUMBER,xIdx),0) = 99999999) Then
                If xDenpyoNumber <> cfTryCLng(xTempTbl(X_CON_COL_DENPYONUMBER,xIdx),0) Then
                    xDenpyoCnt = xDenpyoCnt + 1
                End If
            
                '--前回のデータとキー項目が同じかどうか
                If xTempKey <> cfTryCStr(xTempTbl(X_CON_COL_PAGEKEY,xIdx)) Then
                    'ページ数をカウントアップ
                    xPageNumber = xPageNumber + 2
                    xDenpyoCnt = 1
                End If
            
                '--ページ数をUpdate
                If xintKaiPageHaisouPattern = 1 Then
                    '--*配送ﾊﾟﾀｰﾝで改ﾍﾟｰｼﾞする場合のみ
                    xTempHaisouPattern = xTempTbl(X_CON_COL_HAISOUPATTERN,xIdx)
                Else
                    xTempHaisouPattern = -999
                End If
            
                If Not afUpdatePageNumber(xTempTbl(X_CON_COL_KIGYOCD,xIdx), xTempTbl(X_CON_COL_TENPOCD,xIdx), xTempTbl(X_CON_COL_BUMONCD,xIdx), _
                        xTempTbl(X_CON_COL_URIAGEDATE,xIdx), xTempTbl(X_CON_COL_NOHINDATE,xIdx), xTempTbl(X_CON_COL_DENPYONUMBER,xIdx), xTempHaisouPattern, xPageNumber, xTable) Then
                        Exit Function
                End If
            
                '--明細が4つになったらページをカウントアップ
                If xDenpyoCnt Mod 4 = 0 Then
                    xPageNumber = xPageNumber + 2
                    xDenpyoCnt = 0
                End If
            Else
                If xDenpyoCnt = 0 Then
                    xDenpyoCnt = 1
                End If
            End If
        
            '--現在のキーをセット
            xTempKey        = cfTryCStr(xTempTbl(X_CON_COL_PAGEKEY,xIdx))
            xDenpyoNumber   = cfTryCLng(xTempTbl(X_CON_COL_DENPYONUMBER,xIdx),0)    
    
        Next
    Next
    
    
    afSetPageNumber = True
    
End Function

Function afUpdatePageNumber(ByVal vlngKigyoCd, ByVal vintTenpoCd, ByVal vintBumonCd, ByVal vstrUriageDate, ByVal vstrNohinDate,  ByVal vlngDenpyoNumber, ByVal vintHaisouPatternCd, ByVal vintPageNumber, ByVal vTableName)
'************************************************************************
'*	関数名		: Function afUpdatePageNumber 
'*	機能概要	: SVJ_納品明細書・ページ数更新処理
'*	引数		: ByVal vlngKigyoCd          : 企業CD (IN)
'*	　　		: ByVal vintTenpoCd          : 店舗CD (IN)
'*	　　		: ByVal vintBumonCd          : 部門CD (IN)
'*	　　		: ByVal vstrUriageDate       : 売上日 (IN)
'*	　　		: ByVal vstrNohinDate        : 納品日 (IN)
'*	　　		: ByVal vlngDenpyoNumber     : 伝票番号 (IN)
'*	　　		: ByVal vintHaisouPatternCd  : 配送ﾊﾟﾀｰﾝCD (IN)
'*	　　		: ByVal vintPageNumber       : ページ数 (IN)
'*	　　		: ByVal vTableName           : 更新対象テーブル名 (IN)
'*	戻り値		: True:成功、False:失敗
'*	備考		:
'*  更新履歴　  : Rev 14.2.17 新規作成 by 森川
'*              : Rev 19.4.23 No.19_007  イートアンド新受発注対応 by 松尾み
'*              : Rev 19.7.10  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xintCnt
    
    afUpdatePageNumber = False
    
    Set xParameterList = New ParameterList
    
    'SQL文
    xSql = xSql & "UPDATE [" & vTableName & "]"
    xSql = xSql & " SET [ﾍﾟｰｼﾞ数] = ?"
    xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
	xSql = xSql & " AND [企業CD] = ?"
	xSql = xSql & " AND [店舗CD] = ?"
	xSql = xSql & " AND [部門CD] = ?"
	xSql = xSql & " AND [売上日] = ?"
	xSql = xSql & " AND [納品日] = ?"
	xSql = xSql & " AND [伝票番号] = ?"
	If xintKaiPageHaisouPattern = 1 Then
	'--*配送ﾊﾟﾀｰﾝ毎に改ページする場合
	    xSql = xSql & " AND [配送ﾊﾟﾀｰﾝCD] = ?"
	End If
	xSql = xSql & " AND [選択ﾌﾗｸﾞ] = 1"

	Call xParameterList.AddNumeric(vintPageNumber, 4, 0)	'ﾍﾟｰｼﾞ数…numeric(4,0)
	Call xParameterList.AddVarchar(apstrSessionID,20)	    'SESSIONID…Varchar(20)
    Call xParameterList.AddVarchar(apstrWkCreateTime,19)	'作成日付…Varchar(19)
    Call xParameterList.AddVarchar(apstrServerName,20)	    'サーバー名…Varchar(20)
	Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)	    '企業CD…numeric(8,0)
	Call xParameterList.AddNumeric(vintTenpoCd, 4, 0)	    '店舗CD…numeric(4,0)
	Call xParameterList.AddNumeric(vintBumonCd, 4, 0)	    '部門CD…numeric(4,0)
	Call xParameterList.AddVarchar(vstrUriageDate,10)	    '売上日…Varchar(10)
	Call xParameterList.AddVarchar(vstrNohinDate,10)	    '納品日…Varchar(10)
	Call xParameterList.AddNumeric(vlngDenpyoNumber, 8, 0)	'伝票番号…numeric(8,0)
	If xintKaiPageHaisouPattern = 1 Then
	'--*配送ﾊﾟﾀｰﾝ毎に改ページする場合
	    Call xParameterList.AddNumeric(vintHaisouPatternCd, 4, 0)	    '配送ﾊﾟﾀｰﾝCD…numeric(4,0)
	End If
    
    'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xintCnt, "afUpdatePageNumber(meisai_ajax_function.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
    
    afUpdatePageNumber = True

End Function

Function afInsertSubData()
'************************************************************************
'*	関数名		: Function afInsertSubData
'*	機能概要	: SVJ_納品明細書・控えデータ登録処理
'*	引数		: 無し
'*	戻り値		: True:成功、False:失敗
'*	備考		:
'*  更新履歴　  : Rev 14.2.17 新規作成 by 森川
'*              : Rev 19.4.23 No.19_007  イートアンド新受発注対応 by 松尾み
'*              : Rev 19.7.10  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 19.9.11  No.19_024  納品明細書の検索項目追加2(s-1003) by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xintCnt
    
    afInsertSubData = False
    
    Dim xTargetTable
    Dim xTable
    For xTargetTable = apPdfOutputLoopFrom To apPdfOutputLoopTo
    
        xTable = afGetShoriTargetTableName(xTargetTable, P_CON_OUTPUT_FORM_MEISAI_FOURDENPYO)
    
        Set xParameterList = New ParameterList

        xSql = "INSERT INTO [" & xTable & "]("
        xSql = xSql & " [SESSIONID]"
        xSql = xSql & ",[作成日時]"
        xSql = xSql & ",[サーバー名]"
        xSql = xSql & ",[企業CD]"
        xSql = xSql & ",[企業名]"
        xSql = xSql & ",[店舗CD]"
        xSql = xSql & ",[店舗名]"
        xSql = xSql & ",[部門CD]"
        xSql = xSql & ",[部門名称]"
        xSql = xSql & ",[表示ﾌﾗｸﾞ]"
        xSql = xSql & ",[控ﾌﾗｸﾞ]"
        xSql = xSql & ",[ﾍﾟｰｼﾞ数]"
        xSql = xSql & ",[違算ﾌﾗｸﾞ]"
        xSql = xSql & ",[選択ﾌﾗｸﾞ]"
        xSql = xSql & ",[会社名表示ﾌﾗｸﾞ]"
        xSql = xSql & ",[消費税計算区分]"
        xSql = xSql & ",[伝票番号]"
        xSql = xSql & ",[伝票区分]"
        xSql = xSql & ",[仕入先CD]"
        xSql = xSql & ",[仕入先名]"
        xSql = xSql & ",[営業所CD]"
        xSql = xSql & ",[営業所名]"
        xSql = xSql & ",[科目CD]"
        xSql = xSql & ",[科目名称]"
        xSql = xSql & ",[売上日]"
        xSql = xSql & ",[発注日]"
        xSql = xSql & ",[納品日]"
        xSql = xSql & ",[行番号]"
        xSql = xSql & ",[企業食材CD]"
        xSql = xSql & ",[企業食材名称]"
        xSql = xSql & ",[業者食材CD]"
        xSql = xSql & ",[業者食材名称]"
        xSql = xSql & ",[規格]"
        xSql = xSql & ",[入数]"
        xSql = xSql & ",[発注数量]"
        xSql = xSql & ",[発注単位]"
        xSql = xSql & ",[納品数量]"
        xSql = xSql & ",[単位]"
        xSql = xSql & ",[単価]"
        xSql = xSql & ",[食材合計金額]"
        xSql = xSql & ",[合計金額]"    
        xSql = xSql & ",[消費税]"
        xSql = xSql & ",[税込金額]"
        xSql = xSql & ",[備考区分]"
        xSql = xSql & ",[備考]"
        xSql = xSql & ",[店舗仕入単価設定区分]"
        xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
        xSql = xSql & ",[配送ﾊﾟﾀｰﾝ名称]"
        If xTargetTable = P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE Then
            xSql = xSql & ",[税率]"
            xSql = xSql & ",[出荷明細備考]"
            xSql = xSql & ",[伝票補足]"
            xSql = xSql & ",[単価ラベル]"
            xSql = xSql & ",[インボイス利用不可文言]"
            xSql = xSql & ",[ラベル用_税率1]"
            xSql = xSql & ",[合計金額_税率1]"
            xSql = xSql & ",[消費税_税率1]"
            xSql = xSql & ",[ラベル用_税率2]"
            xSql = xSql & ",[合計金額_税率2]"
            xSql = xSql & ",[消費税_税率2]"
            xSql = xSql & ",[合計欄_税抜合計] "
            xSql = xSql & ",[合計欄_消費税] "
            xSql = xSql & ",[合計欄_税込合計] "
            xSql = xSql & ",[合計欄_旧税率_税抜合計] "
            xSql = xSql & ",[合計欄_旧税率_消費税] "
            xSql = xSql & ",[合計欄_旧税率_税込合計] "
            xSql = xSql & ",[合計欄_旧税率_内税込合計] "
            xSql = xSql & ",[合計欄_軽減税率_税率値] "
            xSql = xSql & ",[合計欄_軽減税率_税抜合計] "
            xSql = xSql & ",[合計欄_軽減税率_消費税] "
            xSql = xSql & ",[合計欄_軽減税率_税込合計] "
            xSql = xSql & ",[合計欄_軽減税率_内税込合計] "
            xSql = xSql & ",[合計欄_標準税率_税率値] "
            xSql = xSql & ",[合計欄_標準税率_税抜合計] "
            xSql = xSql & ",[合計欄_標準税率_消費税] "
            xSql = xSql & ",[合計欄_標準税率_税込合計] "
            xSql = xSql & ",[合計欄_標準税率_内税込合計] "
            xSql = xSql & ",[合計欄_非課税合計] "
        End If
	    xSql = xSql & ",[表示順用配送ﾙｰﾄCD]"
	    xSql = xSql & ",[表示順用優先順位]"
        xSql = xSql & " ) "
    
        xSql = xSql & " SELECT "
        xSql = xSql & " [SESSIONID]"
        xSql = xSql & ",[作成日時]"
        xSql = xSql & ",[サーバー名]"
        xSql = xSql & ",[企業CD]"
        xSql = xSql & ",[企業名]"
        xSql = xSql & ",[店舗CD]"
        xSql = xSql & ",[店舗名]"
        xSql = xSql & ",[部門CD]"
        xSql = xSql & ",[部門名称]"
        xSql = xSql & ",[表示ﾌﾗｸﾞ]"
        xSql = xSql & ",1 AS 控ﾌﾗｸﾞ"
        xSql = xSql & ",[ﾍﾟｰｼﾞ数]+1 AS ﾍﾟｰｼﾞ数"
        xSql = xSql & ",[違算ﾌﾗｸﾞ]"
        xSql = xSql & ",1 AS 選択ﾌﾗｸﾞ"
        xSql = xSql & ",[会社名表示ﾌﾗｸﾞ]"
        xSql = xSql & ",[消費税計算区分]"
        xSql = xSql & ",[伝票番号]"
        xSql = xSql & ",[伝票区分]"
        xSql = xSql & ",[仕入先CD]"
        xSql = xSql & ",[仕入先名]"
        xSql = xSql & ",[営業所CD]"
        xSql = xSql & ",[営業所名]"
        xSql = xSql & ",[科目CD]"
        xSql = xSql & ",[科目名称]"
        xSql = xSql & ",[売上日]"
        xSql = xSql & ",[発注日]"
        xSql = xSql & ",[納品日]"
        xSql = xSql & ",[行番号]"
        xSql = xSql & ",[企業食材CD]"
        xSql = xSql & ",[企業食材名称]"
        xSql = xSql & ",[業者食材CD]"
        xSql = xSql & ",[業者食材名称]"
        xSql = xSql & ",[規格]"
        xSql = xSql & ",[入数]"
        xSql = xSql & ",[発注数量]"
        xSql = xSql & ",[発注単位]"
        xSql = xSql & ",[納品数量]"
        xSql = xSql & ",[単位]"
        xSql = xSql & ",[単価]"
        xSql = xSql & ",[食材合計金額]"
        xSql = xSql & ",[合計金額]"    
        xSql = xSql & ",[消費税]"
        xSql = xSql & ",[税込金額]"
        xSql = xSql & ",[備考区分]"
        xSql = xSql & ",[備考]"
        xSql = xSql & ",[店舗仕入単価設定区分]"
        xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
        xSql = xSql & ",[配送ﾊﾟﾀｰﾝ名称]"
        If xTargetTable = P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE Then
            xSql = xSql & ",[税率]"
            xSql = xSql & ",[出荷明細備考]"
            xSql = xSql & ",[伝票補足]"
            xSql = xSql & ",[単価ラベル]"
            xSql = xSql & ",[インボイス利用不可文言]"
            xSql = xSql & ",[ラベル用_税率1]"
            xSql = xSql & ",[合計金額_税率1]"
            xSql = xSql & ",[消費税_税率1]"
            xSql = xSql & ",[ラベル用_税率2]"
            xSql = xSql & ",[合計金額_税率2]"
            xSql = xSql & ",[消費税_税率2]"
            xSql = xSql & ",[合計欄_税抜合計] "
            xSql = xSql & ",[合計欄_消費税] "
            xSql = xSql & ",[合計欄_税込合計] "
            xSql = xSql & ",[合計欄_旧税率_税抜合計] "
            xSql = xSql & ",[合計欄_旧税率_消費税] "
            xSql = xSql & ",[合計欄_旧税率_税込合計] "
            xSql = xSql & ",[合計欄_旧税率_内税込合計] "
            xSql = xSql & ",[合計欄_軽減税率_税率値] "
            xSql = xSql & ",[合計欄_軽減税率_税抜合計] "
            xSql = xSql & ",[合計欄_軽減税率_消費税] "
            xSql = xSql & ",[合計欄_軽減税率_税込合計] "
            xSql = xSql & ",[合計欄_軽減税率_内税込合計] "
            xSql = xSql & ",[合計欄_標準税率_税率値] "
            xSql = xSql & ",[合計欄_標準税率_税抜合計] "
            xSql = xSql & ",[合計欄_標準税率_消費税] "
            xSql = xSql & ",[合計欄_標準税率_税込合計] "
            xSql = xSql & ",[合計欄_標準税率_内税込合計] "
            xSql = xSql & ",[合計欄_非課税合計] "
        End If
	    xSql = xSql & ",[表示順用配送ﾙｰﾄCD]"
	    xSql = xSql & ",[表示順用優先順位]"
    
        xSql = xSql & "  FROM [" & xTable & "] AS TMP_納品明細書 WITH (NOLOCK)"
        xSql = xSql & " WHERE [TMP_納品明細書].[SESSIONID] = ? "
        xSql = xSql & " AND [TMP_納品明細書].[作成日時] = ? "
        xSql = xSql & " AND [TMP_納品明細書].[サーバー名] = ? "
            Call xParameterList.AddVarchar(apstrSessionID,20)	    'SESSIONID…Varchar(20)
            Call xParameterList.AddVarchar(apstrWkCreateTime,19)	'作成日付…Varchar(19)
            Call xParameterList.AddVarchar(apstrServerName,20)	    'サーバー名…Varchar(20)
        xSql = xSql & " AND [TMP_納品明細書].[選択ﾌﾗｸﾞ] = 1 "
    
        If Not cfExecSql_Param(xSql, xParameterList, xintCnt, "afInsertSubData(meisai_ajax_function.asp)", apstrLogName, apblnConst_DebugMode) Then
            Set xParameterList = Nothing
            apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
            Exit Function
        End If
    
        Set xParameterList = Nothing
    Next 
    
    afInsertSubData = True
    
    
End Function

Function afUpdateMainData_ToSubData()
'************************************************************************
'*	関数名		: Function afUpdateMainData_ToSubData
'*	機能概要	: SVJ_納品明細書・控えデータの作成,本データの削除
'*	引数		: 無し
'*	戻り値		: True:成功、False:失敗
'*	備考		:
'*  更新履歴　  : Rev 14.2.17 新規作成 by 森川
'*              : Rev 19.4.23 No.19_007  イートアンド新受発注対応 by 松尾み
'*              : Rev 19.7.10  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xintCnt
    
    afUpdateMainData_ToSubData = False
    
    Dim xTargetTable
    Dim xTable
    For xTargetTable = apPdfOutputLoopFrom To apPdfOutputLoopTo
    
        xTable = afGetShoriTargetTableName(xTargetTable, P_CON_OUTPUT_FORM_MEISAI_FOURDENPYO)
    
        Set xParameterList = New ParameterList
    
        xSql = ""
        xSql = xSql & "UPDATE [" & xTable & "]"
	    xSql = xSql & " SET [控ﾌﾗｸﾞ] = 1"
	    xSql = xSql & " WHERE [SESSIONID] = ?"
	    xSql = xSql & " AND [作成日時] = ?"
        xSql = xSql & " AND [サーバー名] = ?"
	    xSql = xSql & " AND [選択ﾌﾗｸﾞ] = 1"
	        Call xParameterList.AddVarchar(apstrSessionID,20)	    'SESSIONID…Varchar(20)
            Call xParameterList.AddVarchar(apstrWkCreateTime,19)	'作成日付…Varchar(19)
            Call xParameterList.AddVarchar(apstrServerName,20)	    'サーバー名…Varchar(20)
    
        'UPDATE実行
	    If Not cfExecSql_Param(xSql, xParameterList, xintCnt, "afUpdateMainData_ToSubData(meisai_ajax_function.asp)", apstrLogName, apblnConst_DebugMode) Then
		    Set xParameterList = Nothing
		    Exit Function
	    End If
	    Set xParameterList = Nothing
    Next
	
    
    afUpdateMainData_ToSubData = True

End Function

Function afUpdateFCKigyoData()
'************************************************************************
'*	関数名		: Function afUpdateFCKigyoData
'*	機能概要	: SVJ_納品明細書・FC企業関連データの追加行(空行、備考行など)への更新
'*	引数		: 無し
'*	戻り値		: True:成功、False:失敗
'*	備考		:
'*  更新履歴　  : Rev 14.2.17 新規作成 by 森川
'*              : Rev 17.4.3  No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554) by 力久
'*              : Rev 19.4.23 No.19_007  イートアンド新受発注対応 by 松尾み
'*              : Rev 19.7.10  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xintCnt
    
    afUpdateFCKigyoData = False
    
    Dim xTargetTable
    Dim xTable
    For xTargetTable = apPdfOutputLoopFrom To apPdfOutputLoopTo
    
        xTable = afGetShoriTargetTableName(xTargetTable, P_CON_OUTPUT_FORM_MEISAI_FOURDENPYO)
    
        Set xParameterList = New ParameterList
    
        xSql = ""
        xSql = xSql & "UPDATE [" & xTable & "]"
	    xSql = xSql & " SET"
	    xSql = xSql & "  [FCｵｰﾅｰ企業優先ﾌﾗｸﾞ] = 1"
	    xSql = xSql & " ,[FCｵｰﾅｰ企業CD] = [M_店舗].[FCｵｰﾅｰ企業CD]"
	    xSql = xSql & " ,[FCｵｰﾅｰ企業名] = [M_企業].[企業名称] "
	    xSql = xSql & " FROM [" & xTable & "] AS TMP_納品明細書 WITH (NOLOCK)"
	    xSql = xSql & " LEFT JOIN [M_店舗] WITH (NOLOCK)"
	    xSql = xSql & "    ON [TMP_納品明細書].[企業CD] = [M_店舗].[企業CD]"
        xSql = xSql & "   AND [TMP_納品明細書].[店舗CD] = [M_店舗].[店舗CD]"
        xSql = xSql & " LEFT JOIN [M_企業] WITH (NOLOCK)"
	    xSql = xSql & "    ON [M_店舗].[FCｵｰﾅｰ企業CD] = [M_企業].[企業CD]"
        xSql = xSql & " LEFT JOIN [M_取引設定] WITH (NOLOCK)"
	    xSql = xSql & "    ON [TMP_納品明細書].[企業CD] = [M_取引設定].[企業CD]"
        xSql = xSql & "   AND [TMP_納品明細書].[仕入先CD] = [M_取引設定].[仕入先CD]"
	    xSql = xSql & " WHERE [TMP_納品明細書].[SESSIONID] = ?"
	    xSql = xSql & " AND [TMP_納品明細書].[作成日時] = ?"
        xSql = xSql & " AND [TMP_納品明細書].[サーバー名] = ?"
	    xSql = xSql & " AND [TMP_納品明細書].[選択ﾌﾗｸﾞ] = 1"
        xSql = xSql & " AND [M_取引設定].[FCｵｰﾅｰ企業名称表示区分] = 1 "               'FCｵｰﾅｰ企業名称を表示する設定のもののみ
	        Call xParameterList.AddVarchar(apstrSessionID,20)	    'SESSIONID…Varchar(20)
            Call xParameterList.AddVarchar(apstrWkCreateTime,19)	'作成日付…Varchar(19) 
            Call xParameterList.AddVarchar(apstrServerName,20)	    'サーバー名…Varchar(20)
    
        'UPDATE実行
	    If Not cfExecSql_Param(xSql, xParameterList, xintCnt, "afUpdateFCKigyoData(meisai_ajax_function.asp)", apstrLogName, apblnConst_DebugMode) Then
		    Set xParameterList = Nothing
		    Exit Function
	    End If
	    Set xParameterList = Nothing
    Next
	
	afUpdateFCKigyoData = True
    
End Function

Function afUpdateCheckFlgAllToggle(ByVal vOutputForm, ByVal vintSelectFlg)
'************************************************************************
'*	関数名		: Function afUpdateCheckFlgAllToggle 
'*	機能概要	: ﾜｰｸﾃﾞｰﾀ更新処理(選択ﾌﾗｸﾞ全更新)
'*	引数		: ByVal vOutputForm          : 出力形式 (IN)
'*              : ByVal vintSelectFlg        : 選択ﾌﾗｸﾞ(IN)
'*	戻り値		: True:成功、False:失敗
'*	備考		:
'*  更新履歴　  : Rev 19.10.2  No.19_024  納品明細書の検索項目追加2(s-1003) (2次フェーズ) by 藤本
'************************************************************************

    afUpdateCheckFlgAllToggle = False

    '軽減税率対応前ワークに対する選択ﾌﾗｸﾞ更新
    If aplngUriagebiSearchMode = P_CON_URIAGEBI_SEARCH_MODE_BEFORE_REDUCE Or aplngUriagebiSearchMode = P_CON_URIAGEBI_SEARCH_MODE_BOTH Then
        If Not afUpdateWorkData(vOutputForm, vintSelectFlg, 0, 0, P_CON_SHORI_TARGET_TABLE_BEFORE_REDUCE) Then 
            Exit Function
        End If
    End If
    
    '軽減税率対応後ワークに対する選択ﾌﾗｸﾞ更新
    If aplngUriagebiSearchMode = P_CON_URIAGEBI_SEARCH_MODE_AFTER_REDUCE  Or aplngUriagebiSearchMode = P_CON_URIAGEBI_SEARCH_MODE_BOTH Then
        If Not afUpdateWorkData(vOutputForm, vintSelectFlg, 0, 0, P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE) Then 
            Exit Function
        End If
    End If

    afUpdateCheckFlgAllToggle = True

End Function

Function afUpdateWorkData(ByVal vOutputForm, ByVal vintSelectFlg, ByVal vlngKigyoCd, ByVal vlngDenpyoNumber, ByVal vTargetTableKubunTbl)
'************************************************************************
'*	関数名		: Function afUpdateWorkData 
'*	機能概要	: ﾜｰｸﾃﾞｰﾀ更新処理
'*	引数		: ByVal vOutputForm          : 出力形式 (IN)
'*              : ByVal vintSelectFlg        : 選択ﾌﾗｸﾞ(IN)
'*	　　		: ByVal vlngKigyoCd          : 企業CD (IN)
'*	　　		: ByVal vlngDenpyoNumber     : 伝票番号 (IN)
'*	　　		: ByVal vTargetTableKubunTbl : 対象テーブル区分 (IN)
'*	戻り値		: True:成功、False:失敗
'*	備考		:
'*  更新履歴　  : Rev 14.2.17 新規作成 by 森川
'*              : Rev 19.4.23 No.19_007  イートアンド新受発注対応 by 松尾み
'*              : Rev 19.10.2  No.19_024  納品明細書の検索項目追加2(s-1003) (2次フェーズ) by 藤本
'************************************************************************
    Dim xTable
    
    Dim xSql
    Dim xParameterList
    Dim xintCnt
    
    
    afUpdateWorkData = False
    
    xTable = afGetShoriTargetTableName(vTargetTableKubunTbl, vOutputForm)
    
    Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [" & xTable & "]"
	xSql = xSql & " SET [選択ﾌﾗｸﾞ] = ?"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
	Call xParameterList.AddNumeric(vintSelectFlg, 1, 0)		'選択ﾌﾗｸﾞ… numeric(1,0)
	Call xParameterList.AddVarchar(apstrSessionID,20)	    'SESSIONID…Varchar(20)
    Call xParameterList.AddVarchar(apstrWkCreateTime,19)	'作成日付…Varchar(19)
    Call xParameterList.AddVarchar(apstrServerName,20)	    'サーバー名…Varchar(20)

    If vlngKigyoCd <> 0 Then
	    xSql = xSql & " AND [企業CD] = ?"
	    Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)	    '企業CD…numeric(8,0)
    End If
    
    If vlngDenpyoNumber <> 0 Then
	    xSql = xSql & " AND [伝票番号] = ?"
	    Call xParameterList.AddNumeric(vlngDenpyoNumber, 8, 0)	'伝票番号…numeric(8,0)
    End If
	
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xintCnt, "afUpdateWorkData(meisai_ajax_function.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
    
    afUpdateWorkData = True

End Function

'******
'*----- 帳票用データ取得関数
'******

Function afCreateSQL_Publish_Normal()
'************************************************************************
'*  関数名　　  : Function afCreateSQL_Publish_Normal()
'*  機能概要　  : 明細取得SQLの作成（単票(6行明細)・帳票発行時）
'*  引数　　　  : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考　　　  :
'*  更新履歴    : Rev 14.2.17 新規作成 by 森川
'*              : Rev 16.10.03 No.16_036 売掛元帳機能追加対応 by 佐藤
'*              : Rev 17.4.3  No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554) by 力久
'*              : Rev 19.4.23 No.19_007  イートアンド新受発注対応 by 松尾み
'*              : Rev 19.7.10  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 19.9.11  No.19_024  納品明細書の検索項目追加2(s-1003) by 藤本
'************************************************************************
    Dim xSql
    Dim xTargetTable
    
    afCreateSQL_Publish_Normal = False
        
    For xTargetTable = apPdfOutputLoopFrom To apPdfOutputLoopTo
        Dim xTable
        xTable = afGetShoriTargetTableName(xTargetTable, P_CON_OUTPUT_FORM_MEISAI_SINGLE)
    
        xSql = "SELECT [SVJ_納品明細書_通常伝票].* "

	    xSql = xSql & ",CASE WHEN [FCｵｰﾅｰ企業優先ﾌﾗｸﾞ] = '1' AND [FCｵｰﾅｰ企業CD] <> '0' THEN "
	    xSql = xSql & "     [FCｵｰﾅｰ企業CD]"
	    xSql = xSql & " ELSE "
	    xSql = xSql & "     CASE WHEN DATALENGTH(ISNULL([M_取引設定].[企業表示名称], '')) <> 0 THEN "
	    xSql = xSql & "         0 " '[M_取引設定].[企業表示名称]の場合は企業CDは非表示
	    xSql = xSql & "     ELSE "
	    xSql = xSql & "         [SVJ_納品明細書_通常伝票].[企業CD] "
	    xSql = xSql & "     END "
	    xSql = xSql & " END AS 表示企業CD"

	    xSql = xSql & ",CASE WHEN [FCｵｰﾅｰ企業優先ﾌﾗｸﾞ] = '1' AND [FCｵｰﾅｰ企業CD] <> '0' THEN "
	    xSql = xSql & "     CASE WHEN ISNULL([FCｵｰﾅｰ企業名],'') <> '' THEN "
	    xSql = xSql & "         [FCｵｰﾅｰ企業名] "
	    xSql = xSql & "     ELSE "
	    xSql = xSql & "         CASE WHEN DATALENGTH(ISNULL([M_取引設定].[企業表示名称], '')) <> 0 THEN "
	    xSql = xSql & "             [M_取引設定].[企業表示名称] "
	    xSql = xSql & "         ELSE "
	    xSql = xSql & "             [企業名] "
	    xSql = xSql & "         END "
	    xSql = xSql & "     END "
	    xSql = xSql & " ELSE "
	    xSql = xSql & "     CASE WHEN DATALENGTH(ISNULL([M_取引設定].[企業表示名称], '')) <> 0 THEN "
	    xSql = xSql & "         [M_取引設定].[企業表示名称] "
	    xSql = xSql & "     ELSE  "
	    xSql = xSql & "         [企業名] "
	    xSql = xSql & "     END "
	    xSql = xSql & " END AS 表示企業名"


	    xSql = xSql & ",CASE WHEN DATALENGTH(ISNULL([M_取引設定].[自社表示名称], '')) <> 0 THEN "
	    xSql = xSql & "     0 "'[M_取引設定].[自社表示名称]の場合は、仕入先CDは非表示
	    xSql = xSql & " ELSE "
	    xSql = xSql & "     [SVJ_納品明細書_通常伝票].[仕入先CD] "
	    xSql = xSql & " END AS 表示仕入先CD"

	    xSql = xSql & ",CASE WHEN DATALENGTH(ISNULL([M_取引設定].[自社表示名称], '')) <> 0 THEN "
	    xSql = xSql & "     [M_取引設定].[自社表示名称] "
	    xSql = xSql & " ELSE "
	    xSql = xSql & "     [仕入先名] "
	    xSql = xSql & " END AS 表示仕入先名"


	    xSql = xSql & " ,ISNULL([M_取引設定].[自社表示区分],1) AS 自社表示区分" 
	    xSql = xSql & " ,ISNULL([M_取引設定].[企業表示区分],1) AS 企業表示区分" 

	    If xintOutputInfoGyosha <> 0 Then
	        xSql = xSql & "," & xintOutputInfoGyosha & " AS 出力情報"
	    End If    
	    xSql = xSql & " FROM [" & xTable & "] AS SVJ_納品明細書_通常伝票 WITH (NOLOCK) " 
	    xSql = xSql & " LEFT JOIN [M_取引設定] WITH (NOLOCK) " 
	    xSql = xSql & " ON [SVJ_納品明細書_通常伝票].[企業CD] = [M_取引設定].[企業CD] " 
	    xSql = xSql & " AND [SVJ_納品明細書_通常伝票].[仕入先CD] = [M_取引設定].[仕入先CD] " 

	    xSql = xSql & " WHERE [SESSIONID]='" & apstrSessionID & "'"
	    xSql = xSql & "   AND [作成日時]='" & apstrWkCreateTime & "'"
        xSql = xSql & "   AND [サーバー名]='" & apstrServerName & "'"
	    xSql = xSql & "   AND [選択ﾌﾗｸﾞ]=1"
	    xSql = xSql & " ORDER BY"
        '検索条件指定の表示順が「配送ルート、企業伝票番号順」の場合は先頭に配送ルートCDおよび優先順位を持ってくる
        If aplngDispOrder = P_CON_ORDER_HAISOUROUTE_DENPYO Then
	        xSql = xSql & " [SVJ_納品明細書_通常伝票].[表示順用配送ﾙｰﾄCD],"
	        xSql = xSql & " [SVJ_納品明細書_通常伝票].[表示順用優先順位],"
        End If
	    xSql = xSql & " [SVJ_納品明細書_通常伝票].[企業CD]"
        If aplngDispOrder = P_CON_ORDER_HAISOUROUTE_DENPYO Then
        '検索条件指定の表示順が「配送ルート、企業伝票番号順」の場合は単票表示であっても４伝票と表示順を合わせる
	        xSql = xSql & ", CASE WHEN [M_取引設定].[FCｵｰﾅｰ企業名称表示区分] = 1 THEN [SVJ_納品明細書_通常伝票].[FCｵｰﾅｰ企業CD] ELSE 99999999 END "
	        xSql = xSql & ", [SVJ_納品明細書_通常伝票].[店舗CD]"
	        xSql = xSql & ", [SVJ_納品明細書_通常伝票].[部門CD]"
	        xSql = xSql & ", [SVJ_納品明細書_通常伝票].[売上日]"
	        xSql = xSql & ", [SVJ_納品明細書_通常伝票].[納品日]"
	        xSql = xSql & ", [SVJ_納品明細書_通常伝票].[伝票番号]"
	        xSql = xSql & ", [SVJ_納品明細書_通常伝票].[行番号]"
        Else
	        xSql = xSql & ",[伝票番号]"
	        xSql = xSql & ",[納品日]"
	        xSql = xSql & ",[行番号]"
        End If
	
	    'ﾃﾞﾊﾞｯｸﾞﾛｸﾞ出力
	    If apblnConst_DebugMode Then
	        Call csOutputLogTxt(0, "afCreateSQL_Publish_Normal(meisai_ajax_function.asp)：【SQL】" & xSql, "Debug",apstrLogName)
	    End If
	
        Dim xDBResult
        Set xDBResult = cfIsExistData(xSql, Nothing, "afCreateSQL_Publish_Normal(meisai_ajax_function.asp)")
	    Select Case xDBResult.Code
	    Case SQL_NG
	        'SQLエラー
	        Call csOutputLogTxt(err.number, "afCreateSQL_Publish_Normal(meisai_ajax_function.asp)" & err.Description & "【SQL】" & xSql, "Error",apstrLogName)
	        apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
	        Exit Function
	    Case SQL_DATA_NONE
	        'データ無し            
            If xTargetTable = P_CON_SHORI_TARGET_TABLE_BEFORE_REDUCE Then
                '軽減税率月度開始日より前のデータの場合、売上日検索モードから軽減税率月度開始日より前を削除
                If aplngUriagebiSearchMode = P_CON_URIAGEBI_SEARCH_MODE_BOTH Then
                    aplngUriagebiSearchMode = P_CON_URIAGEBI_SEARCH_MODE_AFTER_REDUCE
                Else                        
	                If apintAjaxShoriMode = P_CON_AJAX_PUBLISH_FROM_URIAGEDENPYO Then
	                    apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
	                    Call csOutputLogTxt(0, "afCreateSQL_Publish_Normal(meisai_ajax_function.asp)：SQL_DATA_NONE【SQL】" & xSql, "Error",apstrLogName)
	                Else
                        aplngUriagebiSearchMode = P_CON_URIAGEBI_SEARCH_MODE_NONE
	                    apintKensaku = P_CON_MEISAI_KENSAKU_NONE
	                    Exit Function
	                End If
                End If                
            Else 
                '軽減税率月度開始日以降のデータの場合、売上日検索モードから軽減税率月度開始日以降を削除
                If aplngUriagebiSearchMode = P_CON_URIAGEBI_SEARCH_MODE_BOTH Then
                    aplngUriagebiSearchMode = P_CON_URIAGEBI_SEARCH_MODE_BEFORE_REDUCE
                Else    
	                If apintAjaxShoriMode = P_CON_AJAX_PUBLISH_FROM_URIAGEDENPYO Then
	                    apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
	                    Call csOutputLogTxt(0, "afCreateSQL_Publish_Normal(meisai_ajax_function.asp)：SQL_DATA_NONE【SQL】" & xSql, "Error",apstrLogName)
	                Else
                        aplngUriagebiSearchMode = P_CON_URIAGEBI_SEARCH_MODE_NONE
	                    apintKensaku = P_CON_MEISAI_KENSAKU_NONE
	                    Exit Function
	                End If
                End If
            End If
	    
	    Case Else
	        '帳票出力用のSQLに設定
	        apstrReportSql(xTargetTable - 1) = xSql
	    End Select
    Next     
        
    '情報のセット(ループ数など)
    Call asSetUriageSearchInfo()

    afCreateSQL_Publish_Normal = True

End Function

Function afCreateSQL_Publish_FourDenpyo()
'************************************************************************
'*  関数名　　  : Function afCreateSQL_Publish_FourDenpyo()
'*  機能概要　  : 明細取得SQLの作成（一覧(6行明細×4伝票)・帳票発行時）
'*  引数　　　  : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考　　　  :
'*  更新履歴    : Rev 14.2.17 新規作成 by 森川
'*              : Rev 16.10.03 No.16_036 売掛元帳機能追加対応 by 佐藤
'*              : Rev 17.4.3  No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554) by 力久
'*              : Rev 19.4.23 No.19_007  イートアンド新受発注対応 by 松尾み
'*              : Rev 19.7.10  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 19.9.11  No.19_024  納品明細書の検索項目追加2(s-1003) by 藤本
'************************************************************************
    Dim xSql
    Dim xTargetTable
    
    afCreateSQL_Publish_FourDenpyo = False
    
    For xTargetTable = apPdfOutputLoopFrom To apPdfOutputLoopTo
        Dim xTable
        xTable = afGetShoriTargetTableName(xTargetTable, P_CON_OUTPUT_FORM_MEISAI_FOURDENPYO)

        xSql = "SELECT [SVJ_納品明細書].* "
        xSql = xSql & ",[ﾍﾟｰｼﾞ数] AS 改ページキー"
        xSql = xSql & ",'" & SESSION("PROCID") & "' AS プログラムID"
        If xTargetTable = P_CON_SHORI_TARGET_TABLE_BEFORE_REDUCE Then
            '軽減税率開始より前対象
            xSql = xSql & ",CASE WHEN 表示ﾌﾗｸﾞ=6 OR 表示ﾌﾗｸﾞ=" & P_CON_WK_NOHINMEISAI_DISPFLG_DENPYOSUM & " THEN "
	        xSql = xSql & " (CASE WHEN 消費税計算区分 = 1 THEN '【合計金額:' + REPLACE(CONVERT(VARCHAR, CAST(合計金額 AS MONEY), 1),'.00','')"
	        xSql = xSql & "                                   +   ' 消費税:' + REPLACE(CONVERT(VARCHAR, CAST(消費税 AS MONEY), 1),'.00','')"
	        xSql = xSql & "                                   + ' 税込金額:' + REPLACE(CONVERT(VARCHAR, CAST(合計金額 + 消費税 AS MONEY), 1),'.00','') + '】' "
	        xSql = xSql & " ELSE '【合計金額:' + REPLACE(CONVERT(VARCHAR, CAST(合計金額 AS MONEY), 1),'.00','') + '】' END) "
	        xSql = xSql & " ELSE '' END AS 総計"
        Else
            '軽減税率開始以降対象
            xSql = xSql & ",CASE WHEN 表示ﾌﾗｸﾞ=" & P_CON_WK_NOHINMEISAI_DISPFLG_ALLSUM & " OR 表示ﾌﾗｸﾞ=" & P_CON_WK_NOHINMEISAI_DISPFLG_DENPYOSUM & " THEN "
	        xSql = xSql & "      CASE WHEN 消費税計算区分 = 1 THEN '【税抜合計金額:' + REPLACE(CONVERT(VARCHAR, CAST(合計欄_税抜合計 AS MONEY), 1),'.00','')"
	        xSql = xSql & "                                   +   ' 消費税:' + REPLACE(CONVERT(VARCHAR, CAST(合計欄_消費税 AS MONEY), 1),'.00','')"
	        xSql = xSql & "                                   + ' 税込合計金額:' + REPLACE(CONVERT(VARCHAR, CAST(合計欄_税込合計 AS MONEY), 1),'.00','') + '】' "
	        xSql = xSql & "           WHEN 表示ﾌﾗｸﾞ=" & P_CON_WK_NOHINMEISAI_DISPFLG_DENPYOSUM & " THEN '【' + [総計欄_総計] + '】' "
	        xSql = xSql & "           ELSE '【' + [総計欄_旧税率] + [総計欄_軽減税率] + [総計欄_標準税率] + [総計欄_非課税] + [総計欄_総計] + '】' " 'DBの計算式で実装
	        xSql = xSql & "      END "
	        xSql = xSql & " ELSE '' "
	        xSql = xSql & " END AS 総計"
        End If

	    xSql = xSql & ",CASE WHEN [FCｵｰﾅｰ企業優先ﾌﾗｸﾞ] = '1' AND [FCｵｰﾅｰ企業CD] <> '0' THEN "
	    xSql = xSql & "     CASE WHEN ISNULL([FCｵｰﾅｰ企業名],'') <> '' THEN "
	    xSql = xSql & "         [FCｵｰﾅｰ企業名] "
	    xSql = xSql & "     ELSE "
	    xSql = xSql & "         CASE WHEN DATALENGTH(ISNULL([M_取引設定].[企業表示名称], '')) <> 0 THEN "
	    xSql = xSql & "             [M_取引設定].[企業表示名称] "
	    xSql = xSql & "         ELSE "
	    xSql = xSql & "             [企業名] "
	    xSql = xSql & "         END "
	    xSql = xSql & "     END "
	    xSql = xSql & " ELSE "
	    xSql = xSql & "     CASE WHEN DATALENGTH(ISNULL([M_取引設定].[企業表示名称], '')) <> 0 THEN "
	    xSql = xSql & "         [M_取引設定].[企業表示名称] "
	    xSql = xSql & "     ELSE  "
	    xSql = xSql & "         [企業名] "
	    xSql = xSql & "     END "
	    xSql = xSql & " END AS 会社名"

	    xSql = xSql & ",CASE WHEN DATALENGTH(ISNULL([M_取引設定].[自社表示名称], '')) <> 0 THEN "
	    xSql = xSql & "     [M_取引設定].[自社表示名称] "
	    xSql = xSql & " ELSE "
	    xSql = xSql & "     [仕入先名] "
	    xSql = xSql & " END AS 表示仕入先名"

	    xSql = xSql & " ,ISNULL([M_取引設定].[自社表示区分],1) AS 自社表示区分" 
	    xSql = xSql & " ,ISNULL([M_取引設定].[企業表示区分],1) AS 企業表示区分" 

	    xSql = xSql & "," & xintOutputInfoGyosha & " AS 出力情報"
	    xSql = xSql & ",'" & apstrUriageDateLbl & "' AS 売上日ラベル"
	    xSql = xSql & ",'" & apstrNohinDateLbl & "' AS 納品日ラベル"    
	    xSql = xSql & " FROM [" & xTable & "] AS SVJ_納品明細書 WITH (NOLOCK) " 
	    xSql = xSql & " LEFT JOIN [M_取引設定] WITH (NOLOCK) " 
	    xSql = xSql & " ON [SVJ_納品明細書].[企業CD] = [M_取引設定].[企業CD] " 
	    xSql = xSql & " AND [SVJ_納品明細書].[仕入先CD] = [M_取引設定].[仕入先CD] " 

        xSql = xSql & " WHERE [SESSIONID] = '" & apstrSessionID & "'"
	    xSql = xSql & "   AND [作成日時]  = '" & apstrWkCreateTime & "'"
        xSql = xSql & "   AND [サーバー名]  = '" & apstrServerName & "'"
	    xSql = xSql & "   AND [選択ﾌﾗｸﾞ]  = 1"
	    xSql = xSql & " ORDER BY"
	    If xintOutputOrder = P_CON_OUTPUT_ORDER_MAIN_SUB Then
	        xSql = xSql & " [SVJ_納品明細書].[控ﾌﾗｸﾞ],"
	    End If    
        '検索条件指定の表示順が「配送ルート、企業伝票番号順」の場合は先頭に配送ルートCDおよび優先順位を持ってくる
        If aplngDispOrder = P_CON_ORDER_HAISOUROUTE_DENPYO Then
	        xSql = xSql & " [SVJ_納品明細書].[表示順用配送ﾙｰﾄCD],"
	        xSql = xSql & " [SVJ_納品明細書].[表示順用優先順位],"
        End If

	    xSql = xSql & " [SVJ_納品明細書].[企業CD]"
	    xSql = xSql & ", CASE WHEN [M_取引設定].[FCｵｰﾅｰ企業名称表示区分] = 1 THEN [SVJ_納品明細書].[FCｵｰﾅｰ企業CD] ELSE 99999999 END "
	    xSql = xSql & ", [SVJ_納品明細書].[店舗CD]"
	    xSql = xSql & ", [SVJ_納品明細書].[部門CD]"
	    xSql = xSql & ", [SVJ_納品明細書].[売上日]"
	    xSql = xSql & ", [SVJ_納品明細書].[納品日]"
	    xSql = xSql & ", [SVJ_納品明細書].[ﾍﾟｰｼﾞ数]"
	    If xintOutputOrder = P_CON_OUTPUT_ORDER_DENPYO Then
	        xSql = xSql & ", [SVJ_納品明細書].[控ﾌﾗｸﾞ]"
	    End If
	    xSql = xSql & ", [SVJ_納品明細書].[伝票番号]"
	    xSql = xSql & ", [SVJ_納品明細書].[表示ﾌﾗｸﾞ]"
	    xSql = xSql & ", [SVJ_納品明細書].[科目CD]"
	
	    'ﾃﾞﾊﾞｯｸﾞﾛｸﾞ出力
	    If apblnConst_DebugMode Then
	        Call csOutputLogTxt(0, "afCreateSQL_Publish_FourDenpyo(meisai_ajax_function.asp)：【SQL】" & xSql, "Debug",apstrLogName)
	    End If
	
        Dim xDBResult
        Set xDBResult = cfIsExistData(xSql, Nothing, "afCreateSQL_Publish_Normal(meisai_ajax_function.asp)")
	    Select Case xDBResult.Code
	    Case SQL_NG
	        'SQLエラー
	        Call csOutputLogTxt(err.number, "afCreateSQL_Publish_FourDenpyo(meisai_ajax_function.asp)" & err.Description & "【SQL】" & xSql, "Error",apstrLogName)
	        apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
	        Exit Function
	    Case SQL_DATA_NONE
	        'データ無し
            If xTargetTable = P_CON_SHORI_TARGET_TABLE_BEFORE_REDUCE Then
                '軽減税率月度開始日より前のデータの場合、売上日検索モードから軽減税率月度開始日より前を削除
                If aplngUriagebiSearchMode = P_CON_URIAGEBI_SEARCH_MODE_BOTH Then
                    aplngUriagebiSearchMode = P_CON_URIAGEBI_SEARCH_MODE_AFTER_REDUCE
                Else                
                    aplngUriagebiSearchMode = P_CON_URIAGEBI_SEARCH_MODE_NONE
	                apintKensaku = P_CON_MEISAI_KENSAKU_NONE	
	                Exit Function
                End If                
            Else 
                '軽減税率月度開始日以降のデータの場合、売上日検索モードから軽減税率月度開始日以降を削除
                If aplngUriagebiSearchMode = P_CON_URIAGEBI_SEARCH_MODE_BOTH Then
                    aplngUriagebiSearchMode = P_CON_URIAGEBI_SEARCH_MODE_BEFORE_REDUCE
                Else    
                    aplngUriagebiSearchMode = P_CON_URIAGEBI_SEARCH_MODE_NONE
	                apintKensaku = P_CON_MEISAI_KENSAKU_NONE	
	                Exit Function
                End If
            End If
	    Case Else
	        '帳票出力用のSQLに設定
	        apstrReportSql(xTargetTable - 1) = xSql
	    End Select
    Next 
        
    '情報のセット(ループ数など)
    Call asSetUriageSearchInfo()
    
	afCreateSQL_Publish_FourDenpyo = True
    
End Function

'******
'*----- 帳票作成時の関数群
'******

Function afUpdateDenpyoPublishKubun(ByVal vDenpyoType, ByVal vOutputForm)
'************************************************************************
'*	関数名		: Function afUpdateDenpyoPublishKubun 
'*	機能概要	: 伝票発行区分更新処理
'*	引数		: ByVal vDenpyoType         : 伝票(1:入出荷予定伝票 2:売上伝票)(IN)
'*	    		: ByVal vOutputForm         : 出力形式(0:単票 1:一覧)(IN)
'*	戻り値		: True:成功、False:失敗
'*	備考		:
'*  更新履歴　  : Rev 14.2.17 新規作成 by 森川
'*              : Rev 19.4.23 No.19_007  イートアンド新受発注対応 by 松尾み
'*              : Rev 19.7.10  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'************************************************************************
    Dim xTable
    Dim xTable_From
    
    Dim xSql
    Dim xParameterList
    Dim xintCnt
    Dim xTargetTable
    
    
    afUpdateDenpyoPublishKubun = False
    
    If vDenpyoType = P_CON_DENPYO_TABLE_NYUSHUKKAYOTEI Then
        xTable = "S_入出荷予定伝票HF"
    Else
        xTable = "S_売上伝票HF"
    End If

    For xTargetTable = apPdfOutputLoopFrom To apPdfOutputLoopTo
        xTable_From = afGetShoriTargetTableName(xTargetTable, vOutputForm)
    
        Set xParameterList = New ParameterList
	    'SQL文
	    xSql = ""
	    xSql = xSql & "UPDATE [" & xTable & "]"
	    xSql = xSql & " SET [伝票発行区分] = 1"
	    xSql = xSql & " WHERE EXISTS ("
	    xSql = xSql & " SELECT * "
	    xSql = xSql & " FROM [" & xTable_From & "]"
	    xSql = xSql & " WHERE [SESSIONID] = ?"
	    xSql = xSql & " AND [作成日時] = ?"
        xSql = xSql & " AND [サーバー名] = ?"
	    xSql = xSql & " AND [" & xTable_From & "].[企業CD] = [" & xTable & "].[企業CD]"
	    xSql = xSql & " AND [" & xTable_From & "].[伝票番号] = [" & xTable & "].[企業伝票番号]"
	    xSql = xSql & " AND [" & xTable_From & "].[選択ﾌﾗｸﾞ] = 1 )"
	    Call xParameterList.AddVarchar(apstrSessionID,20)	    'SESSIONID…Varchar(20)
        Call xParameterList.AddVarchar(apstrWkCreateTime,19)	'作成日付…Varchar(19)
	    Call xParameterList.AddVarchar(apstrServerName,20)	    'サーバー名…Varchar(20)
	
	    'UPDATE実行
	    If Not cfExecSql_Param(xSql, xParameterList, xintCnt, "afUpdateDenpyoPublishKubun(meisai_ajax_function.asp)", apstrLogName, apblnConst_DebugMode) Then
		    Set xParameterList = Nothing
		    Exit Function
	    End If
	    Set xParameterList = Nothing
    Next 
    
    afUpdateDenpyoPublishKubun = True

End Function

Function afGetShoriTargetTableName(ByVal vTargetTable, ByVal vintOutputForm)
'************************************************************************
'*  関数名　　  : Function afGetShoriTargetTableName()
'*  機能概要　  : 対象テーブル名取得処理
'*  引数　　　  : vTargetTable       :対象テーブル区分
'*      　　　  : vintOutputForm     :出力形式(通常伝票がつくかどうか)
'*  戻り値      : 対象テーブル名
'*  備考　　　  :
'*  更新履歴    : Rev 19.7.10  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'************************************************************************
    Dim xReturn
    Dim xAddName
    If vintOutputForm = P_CON_OUTPUT_FORM_MEISAI_SINGLE Then
        xAddName = "_通常伝票"
    Else
        xAddName = ""
    End If

    If vTargetTable = P_CON_SHORI_TARGET_TABLE_BEFORE_REDUCE Then
        xReturn = "SVJ_納品明細書" & xAddName
    Else
        xReturn = "SVJ_納品明細書k" & xAddName
    End If

    afGetShoriTargetTableName = xReturn
End Function

Sub asSetUriageSearchInfo()
'************************************************************************
'*  関数名　　  : Function asSetUriageSearchInfo()
'*  機能概要　  : 検索条件：売上日による情報をセット
'*  引数　　　  : 
'*  備考　　　  :
'*  更新履歴    : Rev 19.7.10  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'************************************************************************
    
        '帳票取得対象テーブルのループ回数設定
        If aplngUriagebiSearchMode = P_CON_URIAGEBI_SEARCH_MODE_BEFORE_REDUCE Then
            '軽減税率月度開始日より前の場合
            apPdfOutputLoopFrom = P_CON_SHORI_TARGET_TABLE_BEFORE_REDUCE
            apPdfOutputLoopTo = P_CON_SHORI_TARGET_TABLE_BEFORE_REDUCE
        ElseIf aplngUriagebiSearchMode = P_CON_URIAGEBI_SEARCH_MODE_AFTER_REDUCE Then
            '軽減税率月度開始日以降の場合
            apPdfOutputLoopFrom = P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE
            apPdfOutputLoopTo = P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE
        Else
            '軽減税率月度開始日を跨ぐ場合
            apPdfOutputLoopFrom = P_CON_SHORI_TARGET_TABLE_BEFORE_REDUCE
            apPdfOutputLoopTo = P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE     
        End If
End Sub

function afOpenReport()
'************************************************************************
'*  関数名　　  : function afOpenReport()
'*  機能概要　  : 帳票発行処理
'*  引数　　　  : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考　　　  :
'*  更新履歴    : Rev 14.2.17 新規作成 by 森川
'*              : Rev 19.7.10  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'************************************************************************
    Dim xobjSvf		'帳票エンジン
    Dim xTargetTable
    Dim bExePrcSuccess

    afOpenReport = False
    
    bRunSuccess(0) = True
    bRunSuccess(1) = True
    bExePrcSuccess = True    '電子帳簿保存成功チェック
    For xTargetTable = apPdfOutputLoopFrom To apPdfOutputLoopTo

        '帳票エンジンのオブジェクト生成
	    Set xobjSvf = New SvfAccessor
	
	    'レイアウトファイル名
        If xTargetTable = P_CON_SHORI_TARGET_TABLE_BEFORE_REDUCE Then
            '軽減税率開始より前対象
	        If xintOutputForm = P_CON_OUTPUT_FORM_MEISAI_SINGLE Then
	            xobjSvf.pLayoutFileName = "tjr080.xml"
	        Else
	            xobjSvf.pLayoutFileName = "tjr200.xml"
	        End If
        Else
            '軽減税率開始以降対象
	        If xintOutputForm = P_CON_OUTPUT_FORM_MEISAI_SINGLE Then
	            xobjSvf.pLayoutFileName = "tjr080k.xml"
	        Else
	            xobjSvf.pLayoutFileName = "tjr200k.xml"
	        End If
        End If
	
	    'データ抽出SQL
	    xobjSvf.pSql = apstrReportSql(xTargetTable - 1)
	    '出力形式(ページ,日付,時間)
	    xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	    '直接設定
	    xobjSvf.AddItemAssign "配送ﾊﾟﾀｰﾝ出力ﾌﾗｸﾞ" , xintOutputHaisouPattern
	
	
	    '帳票出力処理実行
	    fName(xTargetTable - 1) = xobjSvf.Execute()
	    bRunSuccess(xTargetTable - 1) = (fName(xTargetTable - 1) <> "")
	    iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	    'オブジェクトの破棄
	    Set xobjSvf = Nothing


        '--J_電子帳簿データHF_納品明細書_仕入先・J_電子帳簿データMF_納品明細書_仕入先を登録する
        If apDenshiChoboFlg And xShiiresakiHacchuKubun < 3 Then
            '電子帳簿保存利用ユーザかつ、発注区分 < 3 (WEB(DAT),FTP,WEB)の場合
            Dim xSubQuery
            If xTargetTable = P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE Then
                'サブクエリの取得
                xSubQuery = afGetSubQuery_ForPrc(xintOutputForm)
                'PJ_電子帳簿データ_納品明細書_仕入先を呼び出し
                If Not afExecProcedure(xSubQuery) Then
                    afOpenReport = False
                    Exit function
                End If
            End If
        End If

    Next 

    '----------------------------------------------
	'画面出力準備(エラーメッセージ用)
	'----------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	'帳票表示HTMLの生成
    

	If bRunSuccess(0) And bRunSuccess(1) Then
	    
	    '== 操作監視履歴（検索終了）==
	    if PG_KANSHI="ON" then
		    call cfSrchWriteEndLog(false,apstrWkCreateTime)
	    end if
	    
		'ﾎﾟｯﾌﾟｱｯﾌﾟでPDF表示%>
		<script type="text/javascript">
		<!--
		    //帳票が二つでる場合、アラートを表示
		    <%If apintAjaxShoriMode = P_CON_AJAX_PUBLISH_MODE Then%>
		        if ("<%cwStr(fName(0))%>" !== "" && "<%cwStr(fName(1))%>" !== "") {
		            alert("軽減税率開始日を含む月度以降と、それよりも前の月度は別の帳票として出力します。");
		        }
		    <%End If%>

		    var jOption
		    jOption = ''
		    jOption = jOption + 'width = 900'
		    jOption = jOption + ',height = 600'
		    jOption = jOption + ',menubar = no'
		    jOption = jOption + ',toolbar = no'
		    jOption = jOption + ',location = no'
		    jOption = jOption + ',status = no'
		    jOption = jOption + ',resizable = yes'
		    jOption = jOption + ',scrollbars = no'
		    if("<%cwStr(fName(0))%>" !== ""){
		        SubPdfWin1 = window.open('../tjr080/pop_pdf.asp?hidPdfName=<%cwStr(fName(0))%>', "1", jOption + ',left = 50,top = 50')
		    }
		    if("<%cwStr(fName(1))%>" !== ""){
		        SubPdfWin2 = window.open('../tjr080/pop_pdf.asp?hidPdfName=<%cwStr(fName(1))%>', "2", jOption + ',left = 100,top = 100')
		    }
			
		//-->
		</script>
<%	Else
	    '帳票出力ｴﾗｰ
		Call SendRunReportError()
	End If
	
	'*発行ボタン押下時に再度ワークを作成しようとするため処理ステップを更新
	If apintAjaxShoriMode = P_CON_AJAX_PUBLISH_MODE Then
	    Call asCreateHtml_WkCreateWaitDiv()
	End If
	
	Call CloseAndCleanup()

    afOpenReport = True

End function    

Function afGetSubQuery_ForPrc(ByVal vintOutputForm)
'************************************************************************
'*  関数名      : Function afGetSubQuery_ForPrc()
'*  機能概要    : サブクエリ構築
'*  引数        : vintOutputForm : 出力形式(0:単票 1:一覧)(IN)
'*  戻り値      : サブクエリ
'*  備考        : 
'*  更新履歴    : Rev 24.10.31 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257） by 山下
'************************************************************************
    Dim xSql
    Dim xTable

    
    xTable = afGetShoriTargetTableName(P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE, vintOutputForm)

    xSql = ""
    xSql = xSql & " SELECT DISTINCT"
    xSql = xSql & "  企業CD"
    xSql = xSql & " ,伝票番号 AS 企業伝票番号"
    xSql = xSql & " ,仕入先CD"
    xSql = xSql & " ,作成日時"
    xSql = xSql & " FROM [" & xTable & "] "
    xSql = xSql & " WHERE [SESSIONID] = '" & Session.SessionID & "'"
    xSql = xSql & " AND [作成日時] = '" & apstrWkCreateTime & "'"
    xSql = xSql & " AND [サーバー名] = '" & apstrServerName & "'"
    If apintAjaxShoriMode <> P_CON_AJAX_PUBLISH_MODE And apintAjaxShoriMode <> P_CON_AJAX_PUBLISH_FROM_URIAGEDENPYO Then
        xSql = xSql & " AND [選択ﾌﾗｸﾞ] = 1"
    End If

    afGetSubQuery_ForPrc = xSql
    
End Function

Function afExecProcedure(Byval vSubQuery)
'************************************************************************
'*  関数名　　  : Function afExecProcedure(xSubQuery)
'*  機能概要　  : PJ_電子帳簿データ_納品明細書_仕入先を呼び出す
'*  引数　　　  : Byval vSubQuery    : サブクエリ
'*  戻り値      : True:成功 False:失敗
'*  備考　　　  :
'*  更新履歴    : Rev 24.11.14 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257）   by 山下
'************************************************************************
Dim apobjCommand
Dim xErrorCd
Dim apstrMessage
Dim xSysDate
Dim xTableFlg
Dim xStrMessage

    afExecProcedure = False

    '作成日時取得
    xSysDate = cfSetdatetime()

    'ｵﾌﾞｼﾞｪｸﾄ生成
    Set apobjCommand = Server.CreateObject ("ADODB.Command")

    'J_電子帳簿データHF_納品明細書_仕入先・J_電子帳簿データMF_納品明細書_仕入先 登録処理
    With apobjCommand
        'ｺﾈｸﾄ
        Set .ActiveConnection = objConn
        'TimeOut時間の設定
        .CommandTimeout = SQL_TIMEOUT
        'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
        .CommandType = 4
        'ｽﾄｱﾄﾞ名を設定
        .CommandText = "PJ_電子帳簿データ_納品明細書_仕入先"
        'ﾊﾟﾗﾒｰﾀ設定
        .Parameters.Append .CreateParameter("R_value",3,4)                              '戻り値
        .Parameters.Append .CreateParameter("createDateTime",200,1,19,xSysDate)         '作成日時
        .Parameters.Append .CreateParameter("userID",200,1,8,apstrLogonUserId)          'ﾕｰｻﾞID 
        .Parameters.Append .CreateParameter("subQuery",200,1,400,vSubQuery)             'サブクエリ
        .Parameters.Append .CreateParameter("uriageDateTo",200,1,19,xstrUriagebi_To)    '売上日（To）　検索条件

    
    xStrMessage = " '" &xSysDate & "'  '" & apstrLogonUserId & "'  '" & vSubQuery & "'  '" & xstrUriagebi_To & "'"
    call csOutputLogTxt("PJ_電子帳簿データ_納品明細書_仕入先",xStrMessage, "Debug","TJR080")

        '実行
        .Execute

        'ｴﾗｰｺｰﾄﾞｾｯﾄ
        If .Parameters("R_Value").Value = "" Then
            xErrorCd = 99
        Else
            xErrorCd = .Parameters("R_Value").Value
        End If

        If xErrorCd <> 0 Then
            apstrMessage = MSG_ERR001
            Call csInsErrLog(1,err.Description)
            Set apobjCommand = Nothing
            afExecProcedure = False
            Exit Function
        End If
        
    End With
    
    Set apobjCommand = Nothing
    
    afExecProcedure = True
        
End Function

%>

