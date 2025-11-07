<!-- csvDownload_UriageConfig.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名	: csvDownload_UriageConfig.asp
'*  機能概要	: 売上ﾃﾞｰﾀ取込設定のCSVダウンロード処理
'*  備考		: 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.3.15  16_083 TECPOS客層別売上集信対応 by 八太
'*              : Rev 17.11.21 No.17_067 TEC_POS サーバ優先時の仕様変更(s-721) by 吉村み
'*              : Rev 18.7.6   No.18_031 CXD値引連携、No.18_034 売上データDL②対応 by 八太
'*              : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'*              : Rev 20.10.13 No.182 POSCUBE日報とASPIT日報の差異解消の改修（s-1077） by 松尾
'*              : Rev 21.11.2  No.215 スマレジとの売上連携対応（s-1091） by 西野
'*              : Rev 25.11.6  V2A9-1245 総売上金額算出方法の仕様改修について（s-1421） by 森口
'************************************************************************

Sub asExecute_DownloadData()

	Dim xintDownloadType
	Dim xSql
	Dim xParameterList
	Dim objCommand
	Dim xColCount
    Dim apResultCnt
    Dim apResultCode

    apstrWorkCreateDate     = apRequestDataMap.GetStr("hidCreateDate")
	agstrLogName		    = apRequestDataMap.GetStr("hidLogName")
	aplngYoutoCSV           = apRequestDataMap.GetLng("hidYoutoCSV", P_CON_YOUTO_ALL)
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
    Call csCollectOperationLog("売上ﾃﾞｰﾀ取込設定CSVダウンロード実施")
    Call csOutputLogDebug("MAIN(csvDownload_UriageConfig.asp)", "CSVダウンロード開始", agblnDebugMode)

	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	'上位（default_framework）で接続～切断は実行しているため、処理不要

	'--------------------------------------------------
	' CSVデータ取得【修正POINT：実績項目追加】【修正POINT：詳細項目追加】
	'--------------------------------------------------
	Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & "SELECT [SESSIONID] "
    xSql = xSql & "      ,[作成日時] "
    xSql = xSql & "      ,[サーバー名] "
    xSql = xSql & "      ,[企業CD] "
    xSql = xSql & "      ,[店舗CD] "
    xSql = xSql & "      ,[企業名称] "
    xSql = xSql & "      ,[店舗名称] "
    xSql = xSql & "      ,[ｽﾃｰﾀｽ] "
    xSql = xSql & "      ,[ﾒｰｶｰCD] "
    xSql = xSql & "      ,[ﾒｰｶｰ名称] "
    xSql = xSql & "      ,[POS種別] "
    xSql = xSql & "      ,[ﾌｫｰﾏｯﾄ名称] "
    xSql = xSql & "      ,[POS機種名] "
    xSql = xSql & "      ,[経路CD] "
    xSql = xSql & "      ,[経路名称] "
    xSql = xSql & "      ,[疎通要否] "
    xSql = xSql & "      ,[売上実績_時間別] "
    xSql = xSql & "      ,[時間別_税抜ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[時間別_単品値引ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[時間別_値引ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[時間別_席料ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[時間別_ｻｰﾋﾞｽ料ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[売上実績_ﾒﾆｭｰ別] "
    xSql = xSql & "      ,[ﾒﾆｭｰ別_税ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[ﾒﾆｭｰ別_単品値引ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[ﾒﾆｭｰ別_TEC売上税抜計算] "
    xSql = xSql & "      ,[ﾒﾆｭｰ別_TEC売上税抜計算端数処理区分] "
    xSql = xSql & "      ,[売上実績_時間別ﾒﾆｭｰ] "
    xSql = xSql & "      ,[売上実績_客層別] "
    xSql = xSql & "      ,[客層別_税ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[客層別_単品値引ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[客層別_値引ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[客層別_席料ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[客層別_ｻｰﾋﾞｽ料ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[客層別_TECﾌﾘｰ1集計区分] "
    xSql = xSql & "      ,[客層別_TECﾌﾘｰ2集計区分] "
    xSql = xSql & "      ,[客層別_TECﾌﾘｰ3集計区分] "
    xSql = xSql & "      ,[ﾒﾆｭｰ別_TECﾌﾘｰ集計区分] "
    xSql = xSql & "      ,[売上実績_時間別客層] "
    xSql = xSql & "      ,[売上実績_支払明細] "
    xSql = xSql & "      ,[売上実績_値引明細] "
    xSql = xSql & "      ,[売上実績_ﾁｹｯﾄ売上] "
    xSql = xSql & "      ,[ﾁｹｯﾄ_税抜ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[売上実績_ｸﾚｼﾞｯﾄ売上] "
    xSql = xSql & "      ,[売上実績_ﾃｲｸｱｳﾄ売上] "
    xSql = xSql & "      ,[売上実績_取消明細] "
    xSql = xSql & "      ,[売上実績_売上速報] "
    xSql = xSql & "      ,[ﾏｽﾀ_店舗ﾒﾆｭｰ] "
    xSql = xSql & "      ,[ﾏｽﾀ_店舗ﾒﾆｭｰ部門] "
    xSql = xSql & "      ,[ﾏｽﾀ_客層] "
    xSql = xSql & "      ,[ﾏｽﾀ_売上区分] "
    xSql = xSql & "      ,[ﾏｽﾀ_値引区分] "
    xSql = xSql & "      ,[ﾏｽﾀ_ｸﾚｼﾞｯﾄ会社] " 
    xSql = xSql & "      ,[ﾏｽﾀ_売上ﾁｹｯﾄ] "
    xSql = xSql & "      ,[ﾏｽﾀ_ﾒﾆｭｰｸﾞﾙｰﾌﾟ] "
    xSql = xSql & "      ,[poscube軽減税率対応ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[売上日判断基準日時] "
    xSql = xSql & "      ,[日報単品値割引ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[最終集信ﾒｰｶｰCD] "
    xSql = xSql & "      ,[最終集信ﾒｰｶｰ名称] "
    xSql = xSql & "      ,[最終集信POS種別] "
    xSql = xSql & "      ,[最終集信ﾌｫｰﾏｯﾄ名称] "
    xSql = xSql & "      ,[最終集信日時] "
    xSql = xSql & "      ,[集信終了日] "
    xSql = xSql & "      ,[行番号] "
    xSql = xSql & "FROM [WM_売上ﾃﾞｰﾀ取込検索] WITH(NOLOCK) "
    xSql = xSql & "WHERE  "
    xSql = xSql & "  [SESSIONID] = ? "
    xSql = xSql & "  AND [作成日時] = ? "
    xSql = xSql & "  AND [サーバー名] = ? "
    xSql = xSql & "ORDER BY "
    xSql = xSql & "   [行番号] "
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)

    Set apMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "MAIN(csvDownload_UriageConfig.asp)")
    Select Case apMeisaiDBResult.Code
        Case SQL_SUCCESS
            Call csOutputLogDebug("MAIN(csvDownload_UriageConfig.asp)", "SQL発行OK：" & xSql, agblnDebugMode)
        Case Else
            'SQL_NG
            Call csOutputLogDebug("MAIN(csvDownload_UriageConfig.asp)", "SQLエラー：エラーコード：" & apMeisaiDBResult.Code, agblnDebugMode)
            If apMeisaiDBResult.IsSystemRetryPossible() Then
                aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                aplngResultCode = G_CON_RESULT_CODE_NG
            End If
    End Select
    Set xParameterList = Nothing
	
	'--------------------------------------------------------
	' HTTPレスポンスの生成
	'--------------------------------------------------------

    If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
	    '--------------------------------------------------
	    ' DB接続解除
	    '--------------------------------------------------
        '正常時はこれで終わるため、切断実施
	    Call cfCloseDatabase

	    Response.Clear()
	    Response.ContentType = "application/octet-stream"
	    Response.AddHeader "Content-disposition", "attachment; filename=""" & P_CON_CSV_FILENAME & """"

        Call asWriteHeader(vbCrLf)
        Call asWriteData(vbCrLf)
        aplngCSVDownloadResultCode = P_CON_CSVDOWNLOAD_OK
    	Response.End()
    Else
        Response.Clear()
        Response.ContentType = "text/html"
        Response.Charset = "Shift_JIS"
        aplngCSVDownloadResultCode = P_CON_CSVDOWNLOAD_ERROR
        aplngResultCode = G_CON_RESULT_CODE_NG
    End If
End Sub

Sub asWriteHeader(ByVal vstrLineEnd)
'************************************************************************
'*  関数名      : asWriteHeader()
'*  機能概要    : ヘッダ出力
'*  引数        : ByVal vstrLineEnd : 行末文字（vbCrLf か vbLf を想定）
'*  戻り値      : CSV文字列（行末改行アリ）
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xIdx
    Dim xstrLine
    xstrLine = ""
    For xIdx = P_CON_IDX_WORKKENSAKU_KIGYOCD to P_CON_IDX_WORKKENSAKU_SHUSHIN_END_DAY  '出力する項目の範囲
        If afCheck_CsvColumunOutput(xIdx) = 1 Then
            If xIdx > P_CON_IDX_WORKKENSAKU_KIGYOCD Then
                xstrLine = xstrLine & ","
            End If
            xstrLine = xstrLine & aparrCsvTitle(xIdx)
        End If
    Next
    Call Response.Write(xstrLine & vbCrLf)
End Sub

Sub asWriteData(ByVal vstrLineEnd)
'************************************************************************
'*  関数名      : asWriteData()
'*  機能概要    : データ部出力
'*  引数        : ByVal vstrLineEnd : 行末文字（vbCrLf か vbLf を想定）
'*  戻り値      : CSV文字列（行末改行アリ）
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xIdx
    If apMeisaiDBResult.RecordCnt = 0 Then
		'データ無し
	Else
		For xIdx = 0 To apMeisaiDBResult.RecordCnt - 1
    		Response.Write afReadLine(vstrLineEnd, xIdx)
		Next
	End If
    
End Sub

Function afReadLine(ByVal vstrLineEnd, ByVal vIdx)
'************************************************************************
'*  関数名      : Sub afReadLine()
'*  機能概要    : CSV出力用に一行読込
'*  引数        : ByVal vstrLineEnd : 行末文字（vbCrLf か vbLf を想定）
'*              : ByVal vIdx        : SQLヒット行
'*  戻り値      : CSV文字列（行末改行アリ）
'*  備考        : 【修正POINT：詳細項目追加】
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.3.15  16_083 TECPOS客層別売上集信対応 by 八太
'*              : Rev 17.11.21 No.17_067 TEC_POS サーバ優先時の仕様変更(s-721) by 吉村み
'*              : Rev 18.7.6   No.18_031 CXD値引連携、No.18_034 売上データDL②対応 by 八太
'************************************************************************
	Dim xIdx
	Dim xstrLine
    Dim xstrData
    Dim xlngStatus
	xstrLine = ""
    xlngStatus = 9

    aplngPosType = CLng(apMeisaiDBResult.RecordTbl(P_CON_IDX_WORKKENSAKU_POSTYPE, vIdx))
    aplngMakerCd = CLng(apMeisaiDBResult.RecordTbl(P_CON_IDX_WORKKENSAKU_MAKERCD, vIdx))
	For xIdx = P_CON_IDX_WORKKENSAKU_KIGYOCD To P_CON_IDX_WORKKENSAKU_SHUSHIN_END_DAY
        If afCheck_CsvColumunOutput(xIdx) = 1 Then
            
		    If xIdx > P_CON_IDX_WORKKENSAKU_KIGYOCD Then
			    xstrLine = xstrLine & ","
		    End If
            xstrData = cfIIf(IsNull(apMeisaiDBResult.RecordTbl(xIdx, vIdx)), P_CON_KUBUN_NOT_COVERED, apMeisaiDBResult.RecordTbl(xIdx, vIdx))

            If xIdx < P_CON_IDX_WORKKENSAKU_LASTRCV_MAKERCD And xlngStatus = P_CON_STATUS_NOT_SET Then
                '未設定の場合は、以降の設定情報は全て空白（集信情報は必要）
                    xstrData = ""
            Else
                Select Case xIdx
                    Case P_CON_IDX_WORKKENSAKU_POSTYPE, P_CON_IDX_WORKKENSAKU_LASTRCV_POSTYPE
                        'POS種別（-1を空白に置換）
                        xstrData = cfIIf(xstrData = "-1", "", xstrData)
                    Case P_CON_IDX_WORKKENSAKU_MAKERCD, P_CON_IDX_WORKKENSAKU_KEIROCD, P_CON_IDX_WORKKENSAKU_LASTRCV_MAKERCD
                        'ﾒｰｶｰCD、経路CD（0を空白に置換）
                        xstrData = cfIIf(xstrData = "0", "", xstrData)

                    Case P_CON_IDX_WORKKENSAKU_STATUS
                        'ステータス
                        xlngStatus = cLng(xstrData)
                        xstrData = aparrStatusName(cLng(xstrData))

                    Case P_CON_IDX_WORKKENSAKU_KEIRONAME
                        If xlngStatus = P_CON_STATUS_FOLLOW_ZENTEN Or xlngStatus = P_CON_STATUS_ZENTEN_RESERVE Then
                            'ステータスが全店準拠の場合、全店準拠
                            xstrData = aparrStatusName(P_CON_STATUS_FOLLOW_ZENTEN)
                        End If

                    Case P_CON_IDX_WORKKENSAKU_SOTSU_UMU
                        '疎通有無
                        Select Case cLng(xstrData)
                            Case P_CON_SOTSU_NEEDNOT
                                xstrData = P_CON_SOTSU_MESSAGE_NEEDNOT
                            Case P_CON_SOTSU_NEED
                                xstrData = P_CON_SOTSU_MESSAGE_NEED
                            Case P_CON_SOTSU_ALREADY
                                xstrData = P_CON_SOTSU_MESSAGE_ALREADY
                        End Select

                    Case P_CON_IDX_WORKKENSAKU_TIME_TAX
                        '各詳細ﾌﾗｸﾞは設定対象でない場合に「9」が設定されていることがあるため、「0」に置き換える
                        '時間別_税抜ﾌﾗｸﾞ
                        xstrData = afGetStringByDetailFlag(P_CON_ARR_IDX_DETAIL_JIKANBETSUZEINUKI, xstrData, apMeisaiDBResult.RecordTbl(P_CON_IDX_WORKKENSAKU_JIKAN_RCV, vIdx), xlngStatus)
                    Case P_CON_IDX_WORKKENSAKU_TIME_DISCOUNTSEPARATE
                        '時間別_単品値引ﾌﾗｸﾞ
                       xstrData = afGetStringByDetailFlag(P_CON_ARR_IDX_DETAIL_JIKANBETSUTANNEBIKI, xstrData, apMeisaiDBResult.RecordTbl(P_CON_IDX_WORKKENSAKU_JIKAN_RCV, vIdx), xlngStatus)
                    Case P_CON_IDX_WORKKENSAKU_TIME_DISCOUNTPAY
                        '時間別_値引ﾌﾗｸﾞ
                        xstrData = afGetStringByDetailFlag(P_CON_ARR_IDX_DETAIL_JIKANBETSUKAINEBIKI, xstrData, apMeisaiDBResult.RecordTbl(P_CON_IDX_WORKKENSAKU_JIKAN_RCV, vIdx), xlngStatus)
                    Case P_CON_IDX_WORKKENSAKU_TIME_SEATCHARGE
                        '時間別_席料ﾌﾗｸﾞ
                        xstrData = afGetStringByDetailFlag(P_CON_ARR_IDX_DETAIL_JIKANBETSUSEKIRYO, xstrData, apMeisaiDBResult.RecordTbl(P_CON_IDX_WORKKENSAKU_JIKAN_RCV, vIdx), xlngStatus)
                    Case P_CON_IDX_WORKKENSAKU_TIME_SERVICE
                        '時間別_ｻｰﾋﾞｽ料ﾌﾗｸﾞ
                        xstrData = afGetStringByDetailFlag(P_CON_ARR_IDX_DETAIL_JIKANBETSUSERVICE, xstrData, apMeisaiDBResult.RecordTbl(P_CON_IDX_WORKKENSAKU_JIKAN_RCV, vIdx), xlngStatus)
            
                    Case P_CON_IDX_WORKKENSAKU_MENU_TAX
                        'ﾒﾆｭｰ別_税ﾌﾗｸﾞ
                        xstrData = afGetStringByDetailFlag(P_CON_ARR_IDX_DETAIL_MENUBETSUZEINUKI, xstrData, apMeisaiDBResult.RecordTbl(P_CON_IDX_WORKKENSAKU_MENU_RCV, vIdx), xlngStatus)
                    Case P_CON_IDX_WORKKENSAKU_MENU_DISCOUNTSEPARATE
                        'ﾒﾆｭｰ別_単品値引ﾌﾗｸﾞ
                        xstrData = afGetStringByDetailFlag(P_CON_ARR_IDX_DETAIL_MENUBESTUTANNEBIKI, xstrData, apMeisaiDBResult.RecordTbl(P_CON_IDX_WORKKENSAKU_MENU_RCV, vIdx), xlngStatus)
            
                    Case P_CON_IDX_WORKKENSAKU_KYAKU_TAX
                        '客層別_税ﾌﾗｸﾞ
                        xstrData = afGetStringByDetailFlag(P_CON_ARR_IDX_DETAIL_KYAKUSOBETSUZEINUKI, xstrData, apMeisaiDBResult.RecordTbl(P_CON_IDX_WORKKENSAKU_KYAKUSOJISSEKI_RCV, vIdx), xlngStatus)
                    Case P_CON_IDX_WORKKENSAKU_KYAKU_DISCOUNTSEPARATE
                        '客層別_単品値引ﾌﾗｸﾞ
                        xstrData = afGetStringByDetailFlag(P_CON_ARR_IDX_DETAIL_KYAKUSOBETSUTANNEBIKI, xstrData, apMeisaiDBResult.RecordTbl(P_CON_IDX_WORKKENSAKU_KYAKUSOJISSEKI_RCV, vIdx), xlngStatus)
                    Case P_CON_IDX_WORKKENSAKU_KYAKU_DISCOUNTPAY
                        '客層別_値引ﾌﾗｸﾞ
                        xstrData = afGetStringByDetailFlag(P_CON_ARR_IDX_DETAIL_KYAKUSOBETSUKAINEBIKI, xstrData, apMeisaiDBResult.RecordTbl(P_CON_IDX_WORKKENSAKU_KYAKUSOJISSEKI_RCV, vIdx), xlngStatus)
                    Case P_CON_IDX_WORKKENSAKU_YAKU_SEATCHARGE
                        '客層別_席料ﾌﾗｸﾞ
                        xstrData = afGetStringByDetailFlag(P_CON_ARR_IDX_DETAIL_KYAKUSOBETSUSEKIRYO, xstrData, apMeisaiDBResult.RecordTbl(P_CON_IDX_WORKKENSAKU_KYAKUSOJISSEKI_RCV, vIdx), xlngStatus)
                    Case P_CON_IDX_WORKKENSAKU_YAKU_SERVICE
                        '客層別_ｻｰﾋﾞｽ料ﾌﾗｸﾞ
                        xstrData = afGetStringByDetailFlag(P_CON_ARR_IDX_DETAIL_KYAKUSOBETSUSERVICE, xstrData, apMeisaiDBResult.RecordTbl(P_CON_IDX_WORKKENSAKU_KYAKUSOJISSEKI_RCV, vIdx), xlngStatus)
                    Case P_CON_IDX_WORKKENSAKU_KYAKU_TECFREE1SHUKEIKUBUN
                        '【16_083 TEC固有修正箇所】
                        '客層別_TECﾌﾘｰ1集計区分
                        If aplngPosType = P_CON_POSTYPE_TEC And _
                           aplngMakerCd <> P_CON_MAKERCODE_TEC Then
                            xstrData = ""
                        Else
                            xstrData = afGetStringByDetailFlag(P_CON_ARR_IDX_DETAIL_TECFREE1SHUKEIKUBUN, xstrData, apMeisaiDBResult.RecordTbl(P_CON_IDX_WORKKENSAKU_KYAKUSOJISSEKI_RCV, vIdx), xlngStatus)
                        End If
                    Case P_CON_IDX_WORKKENSAKU_KYAKU_TECFREE2SHUKEIKUBUN
                        '【16_083 TEC固有修正箇所】
                        '客層別_TECﾌﾘｰ2集計区分
                        If aplngPosType = P_CON_POSTYPE_TEC And _
                           aplngMakerCd <> P_CON_MAKERCODE_TEC Then
                            xstrData = ""
                        Else
                            xstrData = afGetStringByDetailFlag(P_CON_ARR_IDX_DETAIL_TECFREE2SHUKEIKUBUN, xstrData, apMeisaiDBResult.RecordTbl(P_CON_IDX_WORKKENSAKU_KYAKUSOJISSEKI_RCV, vIdx), xlngStatus)
                        End If
                    Case P_CON_IDX_WORKKENSAKU_KYAKU_TECFREE3SHUKEIKUBUN
                        '【16_083 TEC固有修正箇所】
                        '客層別_TECﾌﾘｰ3集計区分
                        If aplngPosType = P_CON_POSTYPE_TEC And _
                           aplngMakerCd <> P_CON_MAKERCODE_TEC Then
                            xstrData = ""
                        Else
                            xstrData = afGetStringByDetailFlag(P_CON_ARR_IDX_DETAIL_TECFREE3SHUKEIKUBUN, xstrData, apMeisaiDBResult.RecordTbl(P_CON_IDX_WORKKENSAKU_KYAKUSOJISSEKI_RCV, vIdx), xlngStatus)
                        End If
                    Case P_CON_IDX_WORKKENSAKU_MENU_TECFREESHUKEIKUBUN
                        '【18_034】
                        'ﾒﾆｭｰ別_TECﾌﾘｰ集計区分
                        If aplngPosType = P_CON_POSTYPE_TEC And _
                           aplngMakerCd <> P_CON_MAKERCODE_TEC Then
                            'TECのフォーマット（POS種別）でメーカーがTECでない場合は、出力しない
                            xstrData = ""
                        Else
                            '上位の取込設定は参照せずに、使用対象として設定
                            xstrData = afGetStringByDetailFlag(P_CON_ARR_IDX_DETAIL_TECMENUFREESHUKEIKUBUN, xstrData, P_CON_KUBUN_USE, xlngStatus)
                        End If
                    Case P_CON_IDX_WORKKENSAKU_TICKETTAX
                        'ﾁｹｯﾄ_税抜ﾌﾗｸﾞ
                        xstrData = afGetStringByDetailFlag(P_CON_ARR_IDX_DETAIL_TICKETZEINUKI, xstrData, apMeisaiDBResult.RecordTbl(P_CON_IDX_WORKKENSAKU_TICKETURIAGE, vIdx), xlngStatus)
                    Case Else
                        'そのまま出力か、各種取込フラグ（詳細フラグは設定済み）    
                        'If P_CON_IDX_WORKKENSAKU_SOTSU_UMU < xIdx And xIdx <= P_CON_IDX_WORKKENSAKU_CREDITMASTER_RCV Then
                            '各種フラグ（16～46）
                        If P_CON_IDX_WORKKENSAKU_SOTSU_UMU < xIdx And xIdx <= P_CON_IDX_WORKKENSAKU_MENUGROUPMASTER_RCV Then
                            '各種フラグ（16～48）
                            xstrData = aparrKubunName_CSV(cLng(xstrData))
                        Else
                            'そのまま出力
                        End If
                End Select
            End If
		    xstrLine = xstrLine & xstrData
        End If
	Next
    Call csOutputLogDebug("afReadLine(csvDownload_UriageConfig.asp)", "１行生成：" & xstrLine, agblnDebugMode)
	afReadLine = xstrLine & vstrLineEnd
End Function

Function afGetStringByTorikomiUmu(byVal vstrBase, byVal vobjTorikomi, byVal vlngStatus)
'************************************************************************
'*  関数名      : Function afGetStringByTorikomiUmu()
'*  機能概要    : CSVの文字変換、取込設定をもとに詳細ﾌﾗｸﾞ設定
'*  引数        : ByVal vstrBase      : 詳細ﾌﾗｸﾞの値
'*              : ByVal vobjTorikomi  : 取込設定の有無（NULLがあるのでOBJ）
'*              : ByVal vlngStatus    : 対象のｽﾃｰﾀｽ値
'*  戻り値      : 文字列
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************    
    afGetStringByTorikomiUmu = vstrBase

    If IsNull(vobjTorikomi) Then
        'NULL→全店準拠
        afGetStringByTorikomiUmu = aparrStatusName(P_CON_STATUS_FOLLOW_ZENTEN)
    Else
        If vlngStatus = P_CON_STATUS_FOLLOW_ZENTEN Or vlngStatus = P_CON_STATUS_ZENTEN_RESERVE Then
            'ステータスが全店準拠でも全店準拠
            afGetStringByTorikomiUmu = aparrStatusName(P_CON_STATUS_FOLLOW_ZENTEN)
        ElseIf cLng(vobjTorikomi) = P_CON_KUBUN_NO_USE Or cLng(vobjTorikomi) = P_CON_KUBUN_NOT_COVERED Then
            afGetStringByTorikomiUmu = ""
        End If
    End If
End Function


Function afGetStringByDetailFlag(ByVal vDetailIdx, byVal vstrData, byVal vobjTorikomi, byVal vlngStatus)
'************************************************************************
'*  関数名      : Function afGetStringByDetailFlag()
'*  機能概要    : 詳細項目の文字列取得
'*  引数        : ByVal vDetailIdx  : 詳細項目の順番
'*              : ByVal vstrData    : 変換前の項目値
'*              : ByVal vobjTorikomi: 上位の取込設定（NULLあり）
'*              : ByVal vlngStatus  : ステータス値（全店設定かを使用）
'*  戻り値      : 出力文字
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
    Dim xstrData

    afGetStringByDetailFlag = ""
    If vstrData = "9" Then
        xstrData = ""
    Else
    
        xstrData = afGetStringByTorikomiUmu(aparrDetailContents(vDetailIdx)(cLng(vstrData)), vobjTorikomi, vlngStatus)
    End If

    afGetStringByDetailFlag = xstrData

End Function



Function afCheck_CsvColumunOutput(ByVal vIdx)
'************************************************************************
'*  関数名      : Function afCheck_CsvColumunOutput()
'*  機能概要    : CSV項目の出力有無判定
'*  引数        : ByVal vIdx        : 項目の順番
'*  戻り値      : 0：出力なし／1：出力あり
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
    Dim xlngOutputDataON    '項目ごとの出力有無判定

    afCheck_CsvColumunOutput = 0
    Select Case True
        
        Case vIdx = P_CON_IDX_WORKKENSAKU_SESSIONID, _
             vIdx = P_CON_IDX_WORKKENSAKU_CREATEDATE, _
             vIdx = P_CON_IDX_WORKKENSAKU_SERVERNAME, _
             vIdx = P_CON_IDX_WORKKENSAKU_ROWNUMBER
            '出力しないもの
            xlngOutputDataON = 0
        Case  (P_CON_IDX_WORKKENSAKU_FORMATNAME < vIdx And vIdx < P_CON_IDX_WORKKENSAKU_ROWNUMBER) Or vIdx = P_CON_IDX_WORKKENSAKU_TENPOCD
            'ALL時のみ出力するもの
            If aplngYoutoCSV = P_CON_YOUTO_ALL Then
                xlngOutputDataON = 1
            Else
                xlngOutputDataON = 0
            End If
        Case Else
            'その他
            xlngOutputDataON = 1
    End Select

    afCheck_CsvColumunOutput = xlngOutputDataON

End Function

%>
