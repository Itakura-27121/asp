<!-- default_vbsfunction.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_vbsfunction.asp
'*  機能概要    : プログラム固有の画面共通関数VBScript
'*  備考        : 
'*  更新履歴    : Rev 15.2.27 新規作成 by 田中
'*              : Rev 15.6.30 プレビュー時のタイムアウトエラー対応 by tamura
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 16.1.21 部門マスタ存在しない企業(棚卸実施区分が部門単位)の場合、発注分類未設定食材の表示条件が有効とならない不具合対応 by tamura
'*      		: Rev 16.2.3  レスポンス対策(WITH NOLOCKヒント追加) by 田坂
'*              : Rev 16.2.25  No.15_015 食材ステータス管理 [M_業態別食材終了日設定]の追加に対応 By 吉村
'*              : Rev 16.3.14  No.15_085 棚卸記入表項目追加 By 力久
'*              : Rev 16.6.7  No.16_007 ホンダ開発 By 力久
'*              : Rev 17.7.3  No.17_015 【タイムアウト・内部エラー改善⑩】棚卸記入表(s-667) By 藤本
'*              : Rev 17.8.22  【保守対応】タイムアウト対応 (インデックス指定変更 PK_G_在庫履歴F ⇒ ID_S_G_在庫履歴F) by tamura
'*              : Rev 18.2.22 No.17_082 未検品一覧、棚卸一覧表、棚卸記入表のタイムアウトエラー改善 (s-814) By 矢俣
'*              : Rev 19.9.6  No.19_023  棚卸記入表が出力できない条件の改善(s-917) by 土井
'*              : Rev 24.2.5  V2A9-879 棚卸記入表の仕様改修（s-1274） by 鶴丸
'************************************************************************

Function afGetMessage(ByVal vErrorCode)
'************************************************************************
'*  関数名      : Function afGetMessage
'*  機能概要    : エラーメッセージを取得
'*  引数        : ByVal vErrorCode : エラーコード(IN)
'*  戻り値      : エラーメッセージ
'*  備考        :
'*  更新履歴    : Rev 15.2.27 新規作成 by 田中
'************************************************************************
    Dim xMessage
    
    Select Case vErrorCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        xMessage = ""
    Case 101
        xMessage = Replace(MSG_INF005, "{0}", "企業")
    Case 102
        xMessage = Replace(MSG_INF005, "{0}", "店舗")
    Case 103
        xMessage = Replace(MSG_INF005, "{0}", "大分類")
    Case 104
    	xMessage = Replace(MSG_INF005, "{0}", "在庫基本")
    Case 105
    	xMessage = Replace(MSG_INF005, "{0}", "発注分類")
	Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
		xMessage = MSG_ERR001
	Case G_CON_RESULT_CODE_NG
		xMessage = MSG_ERR057
    Case Else
        xMessage = MSG_ERR001
    End Select
    
    afGetMessage = xMessage
    
End Function


Function afInsertWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch
'*  機能概要    : 検索結果をワークテーブルに登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.27 新規作成 by 田中
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
    Dim xArray
    Dim xIdx
    
    Dim xWorkCreateConfigCnt
    Dim xWorkCreateConfigTbl()
    
    '--帳票設定 保持変数--
	Dim xstrJoinSql                         '帳票表示設定情報取得用の結合SQL
	Dim xstrItemKigyoCD_L                   '表示項目名_企業LCD
	Dim xstrItemKigyoNM_L                   '表示項目名_企業L名称
	Dim xstrItemKigyoDisp_R                 '表示項目名_企業R
	Dim xstrItemTenpoNM                     '表示項目名_店舗名称
	
    '--企業毎にセットする値--
    '企業関連情報
    Dim xTempKigyoCd                        '企業CD
    Dim xTempKessanDay                      '決算日
    Dim xTempGatsudoFlg                     '月度フラグ
    Dim xTempKitenDay                       '基点日
    Dim xTempEndDay                         '月度終了日
    
    '在庫関連情報
    Dim xTempRironchiDispFlg                '棚卸理論値使用区分
	Dim xTempShimeYM                        '締年月
    Dim xTankaKbn                           '単価単位使用区分
    Dim xHachuKbn                           '発注単位使用区分
    Dim xTanaKbn                            '棚卸単位使用区分
    Dim xChoriKbn                           '調理単位使用区分
	Dim xStrShimeYMD                        '在庫締年月
	Dim xTanaJissiKbn                       '棚卸実施区分
	
    '発注関連情報
	Dim xHattyuhyojiseigyoflg               '発注分類表示制御使用ﾌﾗｸﾞ_部門

    afInsertWork_MeisaiSearch = False
    
    '---------------------------------------------
    'M_在庫ｺﾝﾄﾛｰﾙデータ取得
    '---------------------------------------------
	If Not afGet_KigyoZaikoData(xWorkCreateConfigCnt,xWorkCreateConfigTbl) Then
        Exit Function
    End If

    '--------------------------------------------------
    '対象月度、基点日を取得
    '--------------------------------------------------
    Call csGetGetudo(apstrdateKijunDate, apintKessanDay, apintGatsudoFlg, apstrGatsudo)

    '取得企業ごと在庫情報をワークに登録する。（企業単位でループ）
    For xIdx = 0 to xWorkCreateConfigCnt - 1
		xTempKigyoCd            = cfTryCLng(xWorkCreateConfigTbl(0,xIdx),0)
		xTempKessanDay          = cfTryCLng(xWorkCreateConfigTbl(1,xIdx),99)
		xTempGatsudoFlg         = cfTryCLng(xWorkCreateConfigTbl(2,xIdx),0)
		xTempShimeYM            = cfTryCStr(xWorkCreateConfigTbl(3,xIdx))
		xTankaKbn               = cfTryCLng(xWorkCreateConfigTbl(4,xIdx),0)
		xHachuKbn               = cfTryCLng(xWorkCreateConfigTbl(5,xIdx),0)
		xTanaKbn                = cfTryCLng(xWorkCreateConfigTbl(6,xIdx),0)
		xChoriKbn               = cfTryCLng(xWorkCreateConfigTbl(7,xIdx),0)
		xTanaJissiKbn           = cfTryCLng(xWorkCreateConfigTbl(8,xIdx),0)
		xHattyuhyojiseigyoflg   = cfTryCLng(xWorkCreateConfigTbl(9,xIdx),0)
    
		'ループ企業の帳票表示設定を取得
	    If Not cfGetRptDispConf(Session("wk_ComCD"), Session("wk_BrcCD"), Session("wk_ComType"), "TBL_企業店舗食材", "企業CD", "店舗CD" _
						    , xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						    , xstrItemTenpoNM, False) Then
	        apintResultCode = G_CON_RESULT_CODE_NG
		    call csOutputLogTxt(err.number, "afInsertWork_MeisaiSearch(default_vbsfunction.asp)" & err.Description & "【SQL】" & xSql, "Error",agstrPrcID)
		    Exit Function
	    End If
		
    	If Not afCreateSVGTanaoroshiKinyuhyo2015(xTempKigyoCd, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R, xstrItemTenpoNM ,xTempShimeYM, xTankaKbn, xHachuKbn, xTanaKbn, xChoriKbn, xTanaJissiKbn, xHattyuhyojiseigyoflg) Then
            Exit Function
        End If

    Next
    
    afInsertWork_MeisaiSearch = True
    
End Function


Function afGet_KigyoZaikoData(ByRef rKigyoCnt , ByRef rKigyoData())
'************************************************************************
'*  関数名      : Function afGet_KigyoZaikoData
'*  機能概要    : 帳票表示用データのデータ取得
'*  引数        : ByRef rKigyoCnt  : 結果格納カウント配列
'*              : ByRef rTenpoData : 結果格納配列
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.27 新規作成 by 田中
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*      		: Rev 16.2.3  レスポンス対策(WITH NOLOCKヒント追加) by 田坂
'************************************************************************
    Dim xSql
	Dim xParameterList
	Dim xTempCnt
    Dim xResultCode
	afGet_KigyoZaikoData = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & "      M_企業.企業CD"
	xSql = xSql & "     ,M_企業.決算日"
	xSql = xSql & "     ,M_企業.月度ﾌﾗｸﾞ"
	xSql = xSql & "     ,M_在庫ｺﾝﾄﾛｰﾙ.締年月"
	xSql = xSql & "     ,M_在庫ｺﾝﾄﾛｰﾙ.単価単位使用区分"
	xSql = xSql & "     ,M_在庫ｺﾝﾄﾛｰﾙ.発注単位使用区分"
	xSql = xSql & "     ,M_在庫ｺﾝﾄﾛｰﾙ.棚卸単位使用区分"
	xSql = xSql & "     ,M_在庫ｺﾝﾄﾛｰﾙ.調理単位使用区分"
	xSql = xSql & "     ,M_在庫ｺﾝﾄﾛｰﾙ.棚卸実施区分"
	xSql = xSql & "     ,M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ_部門"
	xSql = xSql & " FROM M_企業 WITH(NOLOCK)"
	xSql = xSql & " INNER JOIN M_在庫ｺﾝﾄﾛｰﾙ WITH(NOLOCK)"
	xSql = xSql & " ON M_在庫ｺﾝﾄﾛｰﾙ.企業CD = M_企業.企業CD"
	xSql = xSql & " LEFT JOIN M_発注ｺﾝﾄﾛｰﾙ WITH(NOLOCK) "
  	xSql = xSql & " ON M_発注ｺﾝﾄﾛｰﾙ.企業CD = M_企業.企業CD "
	
	If aplngKigyoCd <> 0 Then
	'企業セレクトが選択されている場合
	    xSql = xSql & " WHERE M_企業.企業CD = ? "
	    If apintFcMode = G_CON_FC_MODE_SVR Then
    	    Call xParameterList.AddNumeric(aplngKigyoCdSvr, 8, 0)
	    Else
    	    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)
        EnD If
	    
        Call csMonitorLog("default_vbsfunction.asp", "afGet_KigyoZaikoData01")
	Else
	    Select Case apintFcMode
	    Case G_CON_FC_MODE_NORMAL
	        '本部
	        xSql = xSql & " WHERE M_企業.企業CD = ? "
	        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	        
            Call csMonitorLog("default_vbsfunction.asp", "afGet_KigyoZaikoData02")
	    Case Else
	        'FC-SEE/FC-SER
	        xSql = xSql & " WHERE M_企業.企業CD in ("
	        xSql = xSql & "    SELECT TEMP_店舗.企業CD"
	        xSql = xSql & "    FROM ("
	        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, "", "0", apintTenpoCd, xParameterList)
	        xSql = xSql & "    ) AS TEMP_店舗"
	        xSql = xSql & " )"
	        
            Call csMonitorLog("default_vbsfunction.asp", "afGet_KigyoZaikoData03")
	    End Select
	End If
	
    'ﾓﾆﾀﾛｸﾞ
    Call csSQLMonitorLog("default_vbsfunction.asp", "afGet_KigyoZaikoData", xSql, xParameterList)        


    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, rKigyoCnt, rKigyoData, "afGet_KigyoZaikoData(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        afGet_KigyoZaikoData = True
    Case SQL_DATA_NONE
        apintResultCode = G_CON_RESULT_CODE_NG
    Case Else
        'SQL_NG
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

        
    Set xParameterList = Nothing

End Function


Function afCreateSVGTanaoroshiKinyuhyo2015(vKigyoCd,vstrJoinSql _
                                                   ,vstrItemKigyoCD_L _
                                                   ,vstrItemKigyoNM_L _
                                                   ,vstrItemKigyoDisp_R _
                                                   ,vstrItemTenpoNM _
                                                   ,vStrShimeYMD _
                                                   ,vTankaKbn _
                                                   ,vHachuKbn _
                                                   ,vTanaKbn _
                                                   ,vChoriKbn _
                                                   ,vTanaJissiKbn _ 
                                                   ,vHattyuhyojiseigyoflg)
'************************************************************************
'*  関数名      : Function afCreateSVGTanaoroshiKinyuhyo2015
'*  機能概要    : SVG_棚卸記入表2015に棚卸データを登録
'*  引数        : vintKigyoCd                 : ループ企業CD
'*              : vstrJoinSql                 : 帳票表示設定 JOIN句SQL
'*              : vstrItemKigyoCD_L           : 企業CDLの項目
'*              : vstrItemKigyoNM_L           : 企業名称Lの項目
'*              : vstrItemKigyoDisp_R         : 企業Rの項目
'*              : vstrItemTenpoNM             : 店舗名称の項目
'*              : vStrShimeYMD                : 在庫の締年月日
'*              : vTankaKbn                   : 在庫の単価単位使用区分
'*              : vHachuKbn                   : 在庫の発注単位使用区分
'*              : vTanaKbn                    : 在庫の棚卸単位使用区分
'*              : vChoriKbn                   : 在庫の調理単位使用区分
'*              : vTanaJissiKbn               : 在庫の棚卸実施区分
'*              : vHattyuhyojiseigyoflg       : 発注の発注分類表示制御使用ﾌﾗｸﾞ_部門
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.27 新規作成 by 田中
'*              : Rev 15.6.30 プレビュー時のタイムアウトエラー対応 by tamura
'*              : Rev 16.1.21 部門マスタ存在しない企業(棚卸実施区分が部門単位)の場合、発注分類未設定食材の表示条件が有効とならない不具合対応 by tamura
'*              : Rev 16.2.3  レスポンス対策(WITH NOLOCKヒント追加) by 田坂
'*              : Rev 16.2.25  No.15_015 食材ステータス管理 [M_業態別食材終了日設定]の追加に対応 By 吉村
'*              : Rev 17.7.3  No.17_015 【タイムアウト・内部エラー改善⑩】棚卸記入表(s-667)(INSERT句の複数レコード対応/JOIN句の紐付け修正) By 藤本
'*              : Rev 17.8.22  【保守対応】タイムアウト対応 (インデックス指定変更 PK_G_在庫履歴F ⇒ ID_S_G_在庫履歴F) by tamura
'*              : Rev 18.2.22 No.17_082 未検品一覧、棚卸一覧表、棚卸記入表のタイムアウトエラー改善 (s-814) By 矢俣
'*              : Rev 19.9.6  No.19_023  棚卸記入表が出力できない条件の改善(s-917) by 土井
'*              : Rev 24.2.2  V2A9-879 棚卸記入表の仕様改修（s-1274） by 鶴丸
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    Dim xIdx
    Dim xTemp
    Dim xTempData()
    Dim xResultCode
	Dim xDummyCount
	Dim xKey
	Dim xDBunrui
	Dim xTBunrui
	Dim xDTBunrui
	Dim xTopFlg
	Dim	xRowCount
	Dim	xPageGyo
    Dim xBreakGyo
    Dim xIdx2
    Dim xPageRetu
	Dim xUnionSql 
    Dim dtkijunbiStart
    Dim dtkijunbiEnd
    Dim xObjArgument
    Dim xIdxBunrui
    Dim xHattyuBunruiCd1
    Dim xHattyuBunruiCd11
    Dim xHattu01
    Dim xHattu81
    Dim xHattu91
    Dim xSentakuNasi
    Dim xSentakuNasiOnly
    Dim xArray

    Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo2015")

    afCreateSVGTanaoroshiKinyuhyo2015 = False
    
    Set xParameterList = New ParameterList

    If apblnIsTenpo Then
        apintTenpoCd = apintLogonTenpoCd
    Else
        '店舗INDEX→店舗CD
        If apintFcMode = G_CON_FC_MODE_SVR Then
            aplngKigyoCd = aplngKigyoCdSvr
        End If
        apintTenpoCd = cfGetTenpoCd_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrTaisyoFrom, aplngKigyoCd, apintTenpoCd, apblnConst_DebugMode)
        Call csOutputLogDebug("afCreateSVGTanaoroshiKinyuhyo2015(default_vbsfunction.asp)", "apintTenpo=" & apintTenpoCd, apblnConst_DebugMode)
        Call csOutputLogDebug("afCreateSVGTanaoroshiKinyuhyo2015(default_vbsfunction.asp)", "apintTenpoCd=" & apintTenpoCd, apblnConst_DebugMode)
    End If

    '--------------------------------------------------------------------------------
    '発注分類_部門使用フラグ=1(使用する)の場合、選択店舗に部門が存在するかチェック
    ' → 存在しない場合、強制的に「0(使用しない)」にする
    '--------------------------------------------------------------------------------
    If CLng(vHattyuhyojiseigyoflg) = 1 Then
        If Not afExistsBumonData(vKigyoCd, apintTenpoCd, apstrTaisyoFrom) Then
            vHattyuhyojiseigyoflg = 0
        End If
    End If

    '---------------------------------------------
	'出力行数の設定(帳票の1ページの行列数設定)
    '---------------------------------------------
    Select Case aplngOutputConf
    Case P_CON_OUTPUT_CONF_ENTRY_A
        '記入表A
		xBreakGyo = 20
		xPageRetu = 2
    Case P_CON_OUTPUT_CONF_ENTRY_B
        '記入表B
		xBreakGyo = 20
		xPageRetu = 3
    Case P_CON_OUTPUT_CONF_ENTRY_VARCODE_128
        '記入表バーコード(CODE128)
		xBreakGyo = 12
		xPageRetu = 3
    Case P_CON_OUTPUT_CONF_ENTRY_VARCODE_JAN
        '記入表バーコード(JAN)
		xBreakGyo = 12
		xPageRetu = 3
	End Select

    '---------------------------------------------
    'cfGetSubQuery_TenpoShiyoShokuzaiにセットするパラメータを準備
    '---------------------------------------------
    Set xObjArgument = New Argument_TenpoShiyoShokuzai
    xObjArgument.Select_KigyoItem = True
    xObjArgument.Select_ShiiresakiItem = True

    '---------------------------------------------
    '対象データをWG_棚卸記入表2015_中間に出力
    '---------------------------------------------
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT * INTO #temp_tgr190_Shokuzai_01"
    xSql = xSql & "  FROM (SELECT *" 
    xSql = xSql & "          FROM (" & cfGetSubQuery_TenpoShiyoShokuzai(vKigyoCd, apintTenpoCd,xObjArgument) & ") AS TBL_企業店舗食材 "	 
    xSql = xSql & "         WHERE 企業CD = ?"
    xSql = xSql & "           AND 店舗CD = ?"
    Call xParameterList.AddNumeric(vKigyoCd    , 8, 0)      '企業CD, numeric(8,0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD, numeric(4,0)
    xSql = xSql & "       ) WK"
    xSql = xSql & " OPTION(RECOMPILE)"
    xSql = xSql & ";"
	xSql = xSql & " INSERT "
	xSql = xSql & " INTO WG_棚卸記入表2015_中間 ("
	xSql = xSql & "     SESSIONID"
	xSql = xSql & "    ,作成日時"
	xSql = xSql & "    ,ｻｰﾊﾞｰ名"
	xSql = xSql & "    ,企業CD"
	xSql = xSql & "    ,企業CDL"
	xSql = xSql & "    ,企業名称L"
	xSql = xSql & "    ,店舗CD"
	xSql = xSql & "    ,店舗名称"
	xSql = xSql & "    ,企業名称R"
	xSql = xSql & "    ,部門CD"
	xSql = xSql & "    ,部門名称"
	xSql = xSql & "    ,出力設定"
	xSql = xSql & "    ,登録区分"
	xSql = xSql & "    ,発注分類CD"
	xSql = xSql & "    ,発注分類名称"
	xSql = xSql & "    ,大分類CD"
	xSql = xSql & "    ,大分類名称"
	xSql = xSql & "    ,中分類CD"
	xSql = xSql & "    ,中分類名称"
	xSql = xSql & "    ,企業食材CD"
	xSql = xSql & "    ,企業食材名称"
	xSql = xSql & "    ,規格"
	xSql = xSql & "    ,入数"
	xSql = xSql & "    ,現在庫数"
	xSql = xSql & "    ,単位CD"
	xSql = xSql & "    ,単位名称"
	xSql = xSql & "    ,変換倍率"
	xSql = xSql & "    ,優先順位 "
	xSql = xSql & "    ,バーコード出力区分 "
	xSql = xSql & "    ,開始日 "
	xSql = xSql & "    ,取扱終了日_在庫 "
	xSql = xSql & " ) "
	xSql = xSql & " SELECT DISTINCT "
	xSql = xSql & "       SESSIONID"
	xSql = xSql & "      ,作成日時"
	xSql = xSql & "      ,ｻｰﾊﾞｰ名"
	xSql = xSql & "      ,企業CD"
	xSql = xSql & "      ,企業CDL"
	xSql = xSql & "      ,企業名称L"
	xSql = xSql & "      ,店舗CD"
	xSql = xSql & "      ,店舗名称"
	xSql = xSql & "      ,企業名称R"
    xSql = xSql & "      ,部門CD"
    xSql = xSql & "      ,部門名称"
	xSql = xSql & "      ,出力設定"
    xSql = xSql & "      ,登録区分"
    xSql = xSql & "      ,発注分類CD"
    xSql = xSql & "      ,発注分類名称"
	xSql = xSql & "      ,大分類CD"
	xSql = xSql & "      ,大分類名称"
	xSql = xSql & "      ,中分類CD"
	xSql = xSql & "      ,中分類名称"
	xSql = xSql & "      ,企業食材CD"
	xSql = xSql & "      ,企業食材名称"
    xSql = xSql & "      ,規格 "
    xSql = xSql & "      ,入数 "
    xSql = xSql & "      ,現在庫数 "
    xSql = xSql & "      ,単位CD"
	xSql = xSql & "      ,単位名称"
	xSql = xSql & "      ,変換倍率"
 	xSql = xSql & "      ,優先順位"
	xSql = xSql & "      ,バーコード出力区分"
	xSql = xSql & "      ,開始日 "
	xSql = xSql & "      ,取扱終了日_在庫 "
	xSql = xSql & " FROM ( "
	xSql = xSql & " SELECT ? AS SESSIONID "
	xSql = xSql & "      , ? AS 作成日時"
	xSql = xSql & "      , ? AS ｻｰﾊﾞｰ名"
    Call xParameterList.AddVarchar(Session.SessionID, 20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)
    Call xParameterList.AddVarchar(apstrServerName, 20)
	xSql = xSql & "      ,TBL_企業店舗食材.企業CD"
	xSql = xSql & "      , " & vstrItemKigyoCD_L & " AS 企業CDL"
	xSql = xSql & "      , " & vstrItemKigyoNM_L & " AS 企業名称L"
	xSql = xSql & "      ,TBL_企業店舗食材.店舗CD"
	xSql = xSql & "      , " & vstrItemTenpoNM & " AS 店舗名称"
	xSql = xSql & "      , " & vstrItemKigyoDisp_R & " AS 企業名称R"
    
    Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201501")
    '部門が未設定の場合、マスタ参照不要
    if apintBumonCd = -1 Then
        xSql = xSql & "      ,0 AS 部門CD"
        xSql = xSql & "      ,'未設定' AS 部門名称"
        
        Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201503")
    Else
        xSql = xSql & "      ,ISNULL(M_部門.部門CD, 0) AS 部門CD"
        xSql = xSql & "      ,ISNULL(M_部門.部門名称, '未設定') AS 部門名称"
        
        Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201504")
    End If
	xSql = xSql & "      , ? AS 出力設定"
    Call xParameterList.AddNumeric(aplngOutputConf, 1, 0)
	xSql = xSql & "      ,ISNULL(TBL_店舗ｵｰﾀﾞﾌﾞｯｸ.登録区分, 9) AS 登録区分"
    xSql = xSql & "      ,ISNULL(TBL_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD, 0) AS 発注分類CD"
    xSql = xSql & "      ,ISNULL(TBL_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類名称, '未設定') AS 発注分類名称"
	xSql = xSql & "      ,TBL_企業店舗食材.大分類CD"
	xSql = xSql & "      ,ISNULL(M_大分類.大分類名称, '未設定') AS 大分類名称"
	xSql = xSql & "      ,TBL_企業店舗食材.中分類CD"
	xSql = xSql & "      ,ISNULL(M_中分類.中分類名称, '未設定') AS 中分類名称"
	xSql = xSql & "      ,TBL_企業店舗食材.企業食材CD"
	xSql = xSql & "      ,TBL_企業店舗食材.企業食材名称"
    xSql = xSql & "      ,TBL_企業店舗食材.規格 AS 規格 "
    xSql = xSql & "      ,TBL_企業店舗食材.発注入数 AS 入数 "
    xSql = xSql & "      ,0 AS 現在庫数 "
    xSql = xSql & "      ,0 AS 単位CD "
	xSql = xSql & "      ,NULL AS 単位名称 "
	xSql = xSql & "      ,0 AS 変換倍率 "
	xSql = xSql & "      ,ISNULL(TBL_店舗ｵｰﾀﾞﾌﾞｯｸ.優先順位, 9999) AS 優先順位 "
	xSql = xSql & "      , ? AS バーコード出力区分 "
    Call xParameterList.AddNumeric(apintVarCode, 1, 0)
	xSql = xSql & "      , TBL_企業店舗食材.開始日 AS 開始日 "
	xSql = xSql & "      , " & cfGetMinVarchar2("M_店舗別食材終了日設定.取扱終了日_在庫", "M_業態別食材終了日設定.取扱終了日_在庫", "'9999/99/99'") & " AS 取扱終了日_在庫 "
	
    Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201505")
    If apintIncludeKeihiKamokuShokuzai = P_CON_INCLUDE_KEIHI_KAMOKU_SHOKUZAI_EXCLUDE Then
	    xSql = xSql & "      , M_科目.経費区分 AS 経費区分 "
	    
        Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201507")
	Else
    	xSql = xSql & "      , 0 AS 経費区分 "
    	
        Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201508")
    End If	
	xSql = xSql & "      , TBL_企業店舗食材.ロス管理対象区分 AS ロス管理対象区分 "
	xSql = xSql & "      , TBL_企業店舗食材.半製品区分 AS 半製品区分 "
	xSql = xSql & "      , TBL_企業店舗食材.終了日 AS 終了日 "
    xSql = xSql & "      , TBL_企業店舗食材.配送部門CD "
    xSql = xSql & "      , TBL_企業店舗食材.配送区分 "

    'FROM句
    
    xSql = xSql & " FROM #temp_tgr190_Shokuzai_01 AS TBL_企業店舗食材 "	                                                           
	'帳票表示設定情報のJOIN
	xSql = xSql & vstrJoinSql

    'M_部門
    xSql = xSql & " LEFT JOIN ( "
    xSql = xSql & " SELECT "
    xSql = xSql & "       企業CD "
    xSql = xSql & "      ,店舗CD "
    xSql = xSql & "      ,部門CD "
    xSql = xSql & "      ,部門名称 "
    xSql = xSql & " FROM M_部門 WITH(NOLOCK) "
    xSql = xSql & " WHERE "
    xSql = xSql & "     M_部門.終了日付 >= ? "
    Call xParameterList.AddVarchar(apstrTaisyoFrom, 10)
    if vTanaJissiKbn = P_CON_TANAOROSI_JISSI_TENPO_KUBUN Then
        xSql = xSql & " UNION "
        xSql = xSql & " SELECT DISTINCT "
        xSql = xSql & "       企業CD "
        xSql = xSql & "      ,店舗CD "
        xSql = xSql & "      ,0 AS 部門CD "
        xSql = xSql & "      ,'未設定' AS 部門名称 "
        xSql = xSql & " FROM M_店舗 WITH(NOLOCK) "

        Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201509")
    End If
    
    xSql = xSql & " ) AS M_部門 "
    xSql = xSql & " ON  TBL_企業店舗食材.企業CD = M_部門.企業CD "
    xSql = xSql & " AND TBL_企業店舗食材.店舗CD = M_部門.店舗CD "
    
    'M_大分類
    xSql = xSql & " LEFT JOIN M_大分類 WITH(NOLOCK)"
    xSql = xSql & " ON  TBL_企業店舗食材.企業CD = M_大分類.企業CD "
    xSql = xSql & " AND TBL_企業店舗食材.大分類CD = M_大分類.大分類CD "

    'M_中分類
    xSql = xSql & " LEFT JOIN M_中分類 WITH(NOLOCK)"
    xSql = xSql & " ON  TBL_企業店舗食材.企業CD = M_中分類.企業CD "
    xSql = xSql & " AND TBL_企業店舗食材.大分類CD = M_中分類.大分類CD "
    xSql = xSql & " AND TBL_企業店舗食材.中分類CD = M_中分類.中分類CD "

    'M_在庫ｺﾝﾄﾛｰﾙ
    xSql = xSql & " LEFT JOIN M_在庫ｺﾝﾄﾛｰﾙ WITH(NOLOCK)"
    xSql = xSql & " ON  TBL_企業店舗食材.企業CD = M_在庫ｺﾝﾄﾛｰﾙ.企業CD "

    'M_ｵｰﾀﾞﾌﾞｯｸ
    xSql = xSql & " LEFT JOIN ( "
    xSql = xSql & " SELECT"
    xSql = xSql & "       M_ｵｰﾀﾞﾌﾞｯｸ.企業CD AS 企業CD "
    xSql = xSql & "      ,M_店舗.業態CD AS 業態CD "
    xSql = xSql & "      ,M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD "
    xSql = xSql & "      ,M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD AS 発注分類CD "
    xSql = xSql & "      ,M_ｵｰﾀﾞﾌﾞｯｸ.食材CD AS 食材CD "
    xSql = xSql & "      ,M_ｵｰﾀﾞﾌﾞｯｸ.優先順位 AS 優先順位 "
    xSql = xSql & "      ,M_ｵｰﾀﾞﾌﾞｯｸ.表示色 AS 表示色 "
    xSql = xSql & "      ,M_ｵｰﾀﾞﾌﾞｯｸ.ﾕｰｻﾞID AS ﾕｰｻﾞID "
    xSql = xSql & "      ,M_ｵｰﾀﾞﾌﾞｯｸ.更新日付 AS 更新日付 "
    xSql = xSql & "      ,M_ｵｰﾀﾞﾌﾞｯｸ.登録日付 AS 登録日付 "
    xSql = xSql & "      ,TBL_発注分類.発注分類名称 AS 発注分類名称 "
    xSql = xSql & "      ,0 AS 登録区分 "
    xSql = xSql & "      ,TBL_発注分類.部門CD "
    xSql = xSql & " FROM "
    xSql = xSql & " M_ｵｰﾀﾞﾌﾞｯｸ WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN ( "
    xSql = xSql & " SELECT "
    xSql = xSql & "       M_発注分類.企業CD "
    xSql = xSql & "      ,M_発注分類.店舗CD "
    xSql = xSql & "      ,M_発注分類.発注分類CD "
    xSql = xSql & "      ,M_発注分類.発注分類名称 "
    '発注分類表示制御使用ﾌﾗｸﾞ_部門=0
    If vHattyuhyojiseigyoflg = 0 Then
        xSql = xSql & "      ,M_部門_TMP1.部門CD "
    Else
        xSql = xSql & "      ,M_部門発注分類選択.部門CD "
    End If
    xSql = xSql & " FROM M_発注分類 WITH(NOLOCK)"
    '発注分類表示制御使用ﾌﾗｸﾞ_部門=0
    If vHattyuhyojiseigyoflg = 0 Then
        xSql = xSql & " LEFT JOIN ( "

        xSql = xSql & " SELECT "
        xSql = xSql & "       企業CD "
        xSql = xSql & "      ,店舗CD "
        xSql = xSql & "      ,部門CD "
        xSql = xSql & "      ,部門名称 "
        xSql = xSql & " FROM M_部門 WITH(NOLOCK) "
        xSql = xSql & " WHERE "
        xSql = xSql & "     M_部門.終了日付 >= ? "
        Call xParameterList.AddVarchar(apstrTaisyoFrom, 10)
        xSql = xSql & " AND M_部門.店舗CD = ? "
        Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)
        if vTanaJissiKbn = P_CON_TANAOROSI_JISSI_TENPO_KUBUN Then
            xSql = xSql & " UNION "
            xSql = xSql & " SELECT DISTINCT "
            xSql = xSql & "       企業CD "
            xSql = xSql & "      ,店舗CD "
            xSql = xSql & "      ,0 AS 部門CD "
            xSql = xSql & "      ,'未設定' AS 部門名称 "
            xSql = xSql & " FROM M_店舗 WITH(NOLOCK) "
        End If

        xSql = xSql & " ) M_部門_TMP1 "
        xSql = xSql & " ON  M_発注分類.企業CD = M_部門_TMP1.企業CD "
        xSql = xSql & " AND M_発注分類.店舗CD = M_部門_TMP1.店舗CD "
    Else
        xSql = xSql & " LEFT JOIN M_発注ｺﾝﾄﾛｰﾙ WITH(NOLOCK)"
        xSql = xSql & " ON  M_発注分類.企業CD = M_発注ｺﾝﾄﾛｰﾙ.企業CD "
        xSql = xSql & " LEFT JOIN M_部門発注分類選択 WITH(NOLOCK)"
        xSql = xSql & " ON  M_発注分類.企業CD = M_部門発注分類選択.企業CD "
        xSql = xSql & " AND M_発注分類.店舗CD = M_部門発注分類選択.店舗CD "
        xSql = xSql & " AND M_発注分類.発注分類CD = M_部門発注分類選択.発注分類CD "
        xSql = xSql & " AND M_部門発注分類選択.業店判断ﾌﾗｸﾞ = 1 "
        xSql = xSql & " AND M_部門発注分類選択.店舗CD = ? "
        Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)
    End If
        
    Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201510")
    xSql = xSql & " WHERE "
    xSql = xSql & "     M_発注分類.使用開始日 <= ? "
    Call xParameterList.AddVarchar(apstrdateKijunDate, 10)
    xSql = xSql & " AND M_発注分類.使用終了日 >= ? "
    Call xParameterList.AddVarchar(apstrdateKijunDate, 10)
    xSql = xSql & " AND M_発注分類.使用区分 IN (0, 2) "
    '発注分類表示制御使用ﾌﾗｸﾞ_部門=0
    If vHattyuhyojiseigyoflg = 0 Then
    Else
        xSql = xSql & " AND ( "
        xSql = xSql & "     ( M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ_部門 = 1 "
        xSql = xSql & "     AND M_部門発注分類選択.部門CD IS NOT NULL "
        if apintBumonCd > 0 Then
            xSql = xSql & " AND M_部門発注分類選択.部門CD IN (?) "
            Call xParameterList.AddNumeric(apintBumonCd, 4, 0)
            
            Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201511")
        End If
        xSql = xSql & " ) OR ( "
        xSql = xSql & "     M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ_部門 = 0 "
        xSql = xSql & " OR  M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ_部門 IS NULL ) "
        xSql = xSql & " ) "
        
        Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201512")
    End If
    xSql = xSql & " ) AS TBL_発注分類 "
    xSql = xSql & " ON  M_ｵｰﾀﾞﾌﾞｯｸ.企業CD = TBL_発注分類.企業CD "
    xSql = xSql & " AND M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD = TBL_発注分類.店舗CD "
    xSql = xSql & " AND M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = TBL_発注分類.発注分類CD "
    xSql = xSql & " INNER JOIN M_店舗 WITH(NOLOCK) "
    xSql = xSql & " ON  M_ｵｰﾀﾞﾌﾞｯｸ.企業CD = M_店舗.企業CD "
    xSql = xSql & " AND M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD = M_店舗.店舗CD "
    'M_業態ｵｰﾀﾞﾌﾞｯｸ            
    xSql = xSql & " UNION"
    xSql = xSql & " SELECT"
    xSql = xSql & "       M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD AS 企業CD "
    xSql = xSql & "      ,M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD AS 業態CD "
    xSql = xSql & "      ,TBL_業態発注分類.店舗CD AS 店舗CD "
    xSql = xSql & "      ,M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD AS 発注分類CD "
    xSql = xSql & "      ,M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD AS 食材CD "
    xSql = xSql & "      ,M_業態ｵｰﾀﾞﾌﾞｯｸ.優先順位 AS 優先順位 "
    xSql = xSql & "      ,M_業態ｵｰﾀﾞﾌﾞｯｸ.表示色 AS 表示色 "
    xSql = xSql & "      ,M_業態ｵｰﾀﾞﾌﾞｯｸ.ﾕｰｻﾞID AS ﾕｰｻﾞID "
    xSql = xSql & "      ,M_業態ｵｰﾀﾞﾌﾞｯｸ.更新日付 AS 更新日付 "
    xSql = xSql & "      ,M_業態ｵｰﾀﾞﾌﾞｯｸ.登録日付 AS 登録日付 "
    xSql = xSql & "      ,'(業態)' + TBL_業態発注分類.発注分類名称 AS 発注分類名称 "
    xSql = xSql & "      ,1 AS 登録区分 "
    xSql = xSql & "      ,TBL_業態発注分類.部門CD AS 部門CD "
    xSql = xSql & " FROM"
    xSql = xSql & " M_業態ｵｰﾀﾞﾌﾞｯｸ WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN ( "
    xSql = xSql & "     SELECT "
    xSql = xSql & "       M_業態発注分類.企業CD "
    xSql = xSql & "      ,WK_店舗_TMP.店舗CD "
    xSql = xSql & "      ,M_業態発注分類.業態CD "
    xSql = xSql & "      ,M_業態発注分類.発注分類CD "
    xSql = xSql & "      ,M_業態発注分類.発注分類名称 "
    xSql = xSql & "      ,WK_店舗_TMP.部門CD "
    xSql = xSql & "     FROM M_業態発注分類 WITH(NOLOCK)"
    xSql = xSql & "     INNER JOIN "
    xSql = xSql & "      ( SELECT "
    xSql = xSql & "             WK_店舗.* "
    xSql = xSql & "            ,M_店舗.業態CD "
    '発注分類表示制御使用ﾌﾗｸﾞ_部門=0
    If vHattyuhyojiseigyoflg = 0 Then
        xSql = xSql & "            ,M_部門_TMP2.部門CD "
    Else
        xSql = xSql & "            ,M_部門発注分類選択.部門CD "
        xSql = xSql & "            ,M_部門発注分類選択.発注分類CD "
    End If
    xSql = xSql & "        FROM "
    xSql = xSql & "      ( " & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrTaisyoFrom, vKigyoCd, "0", xParameterList)
    xSql = xSql & "      AND 表示店舗CD = ? "
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)
    xSql = xSql & "      ) AS WK_店舗 "    
    xSql = xSql & "     INNER JOIN M_店舗 WITH(NOLOCK) "    
    xSql = xSql & "     ON  WK_店舗.企業CD = M_店舗.企業CD "    
    xSql = xSql & "     AND WK_店舗.店舗CD = M_店舗.店舗CD "    
    '発注分類表示制御使用ﾌﾗｸﾞ_部門=0
    If vHattyuhyojiseigyoflg = 0 Then
        xSql = xSql & "     LEFT JOIN ( "

        xSql = xSql & " SELECT "
        xSql = xSql & "       企業CD "
        xSql = xSql & "      ,店舗CD "
        xSql = xSql & "      ,部門CD "
        xSql = xSql & "      ,部門名称 "
        xSql = xSql & " FROM M_部門 WITH(NOLOCK) "
        xSql = xSql & " WHERE "
        xSql = xSql & "     M_部門.終了日付 >= ? "
        Call xParameterList.AddVarchar(apstrTaisyoFrom, 10)
        if vTanaJissiKbn = P_CON_TANAOROSI_JISSI_TENPO_KUBUN Then
            xSql = xSql & " UNION "
            xSql = xSql & " SELECT DISTINCT "
            xSql = xSql & "       企業CD "
            xSql = xSql & "      ,店舗CD "
            xSql = xSql & "      ,0 AS 部門CD "
            xSql = xSql & "      ,'未設定' AS 部門名称 "
            xSql = xSql & " FROM M_店舗 WITH(NOLOCK) "
        End If

        xSql = xSql & "     ) M_部門_TMP2 "
        xSql = xSql & "     ON  WK_店舗.企業CD = M_部門_TMP2.企業CD "
        xSql = xSql & "     AND WK_店舗.店舗CD = M_部門_TMP2.店舗CD "
    Else
        xSql = xSql & "     LEFT JOIN M_発注ｺﾝﾄﾛｰﾙ WITH(NOLOCK)"
        xSql = xSql & "     ON  WK_店舗.企業CD = M_発注ｺﾝﾄﾛｰﾙ.企業CD "
        xSql = xSql & "     LEFT JOIN M_部門発注分類選択 WITH(NOLOCK)"
        xSql = xSql & "     ON  WK_店舗.企業CD = M_部門発注分類選択.企業CD "
        xSql = xSql & "     AND WK_店舗.店舗CD = M_部門発注分類選択.店舗CD "
        xSql = xSql & "     AND M_部門発注分類選択.業店判断ﾌﾗｸﾞ = 0 "
    End If
    '発注分類表示制御使用ﾌﾗｸﾞ_部門=0
    If vHattyuhyojiseigyoflg = 0 Then
    Else
        xSql = xSql & "     WHERE "
        xSql = xSql & "     ( "
        xSql = xSql & "     ( M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ_部門 = 1 "
        xSql = xSql & "     AND M_部門発注分類選択.部門CD IS NOT NULL "
        if apintBumonCd > 0 Then
            xSql = xSql & " AND M_部門発注分類選択.部門CD IN (?) "
            Call xParameterList.AddNumeric(apintBumonCd, 4, 0)
        
            Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201513")
        End If
        xSql = xSql & " ) OR ( "
        xSql = xSql & "     M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ_部門 = 0 "
        xSql = xSql & " OR  M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ_部門 IS NULL ) "
        xSql = xSql & " ) "
    End If
    xSql = xSql & " ) AS WK_店舗_TMP"
    xSql = xSql & " ON  M_業態発注分類.企業CD = WK_店舗_TMP.企業CD "
    xSql = xSql & " AND M_業態発注分類.業態CD = WK_店舗_TMP.業態CD "
    '発注分類表示制御使用ﾌﾗｸﾞ_部門=0
    If vHattyuhyojiseigyoflg = 0 Then
    Else
        xSql = xSql & " AND M_業態発注分類.発注分類CD = WK_店舗_TMP.発注分類CD "
    End If
    xSql = xSql & " AND M_業態発注分類.使用開始日 <= ? "
    Call xParameterList.AddVarchar(apstrdateKijunDate, 10)
    xSql = xSql & " AND M_業態発注分類.使用終了日 >= ? "
    Call xParameterList.AddVarchar(apstrdateKijunDate, 10)
    xSql = xSql & " AND M_業態発注分類.使用区分 IN (0, 2) "

    Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201514")
    xSql = xSql & " ) AS TBL_業態発注分類 "
    xSql = xSql & " ON  M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD = TBL_業態発注分類.企業CD "
    xSql = xSql & " AND M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD = TBL_業態発注分類.業態CD "
    xSql = xSql & " AND M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = TBL_業態発注分類.発注分類CD "
    xSql = xSql & " ) AS TBL_店舗ｵｰﾀﾞﾌﾞｯｸ "
    xSql = xSql & " ON ( "
    xSql = xSql & "     TBL_企業店舗食材.企業CD = TBL_店舗ｵｰﾀﾞﾌﾞｯｸ.企業CD "
    xSql = xSql & " AND TBL_企業店舗食材.業態CD = TBL_店舗ｵｰﾀﾞﾌﾞｯｸ.業態CD "
    xSql = xSql & " AND TBL_企業店舗食材.店舗CD = TBL_店舗ｵｰﾀﾞﾌﾞｯｸ.店舗CD "
    xSql = xSql & " AND TBL_企業店舗食材.企業食材CD = TBL_店舗ｵｰﾀﾞﾌﾞｯｸ.食材CD "
    xSql = xSql & " AND ISNULL(M_部門.部門CD, 0) = ISNULL(TBL_店舗ｵｰﾀﾞﾌﾞｯｸ.部門CD, 0) "
    xSql = xSql & " ) "

    Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201515")

    '----------------------
    '経費科目に関するJOIN
    '----------------------
    If apintIncludeKeihiKamokuShokuzai = P_CON_INCLUDE_KEIHI_KAMOKU_SHOKUZAI_EXCLUDE Then

        'M_科目変換設定_優先順位1
        xSql = xSql & " LEFT JOIN M_科目変換設定 AS M_科目変換設定_優先順位1 WITH(NOLOCK) "
        xSql = xSql & " ON  TBL_企業店舗食材.企業CD = M_科目変換設定_優先順位1.企業CD "
        xSql = xSql & " AND TBL_企業店舗食材.店舗CD = M_科目変換設定_優先順位1.店舗CD "
        xSql = xSql & " AND M_科目変換設定_優先順位1.部門CD = M_部門.部門CD "
        xSql = xSql & " AND TBL_企業店舗食材.大分類CD = M_科目変換設定_優先順位1.大分類CD "
        xSql = xSql & " AND TBL_企業店舗食材.中分類CD = M_科目変換設定_優先順位1.中分類CD "

        'M_科目変換設定_優先順位2
        xSql = xSql & " LEFT JOIN M_科目変換設定 AS M_科目変換設定_優先順位2 WITH(NOLOCK) "
        xSql = xSql & " ON  TBL_企業店舗食材.企業CD = M_科目変換設定_優先順位2.企業CD "
        xSql = xSql & " AND TBL_企業店舗食材.店舗CD = M_科目変換設定_優先順位2.店舗CD "
        xSql = xSql & " AND M_科目変換設定_優先順位2.部門CD = M_部門.部門CD "
        xSql = xSql & " AND TBL_企業店舗食材.大分類CD = M_科目変換設定_優先順位2.大分類CD "
        xSql = xSql & " AND M_科目変換設定_優先順位2.中分類CD = 0 "

        'M_科目変換設定_優先順位3
        xSql = xSql & " LEFT JOIN M_科目変換設定 AS M_科目変換設定_優先順位3 WITH(NOLOCK) "
        xSql = xSql & " ON  TBL_企業店舗食材.企業CD = M_科目変換設定_優先順位3.企業CD "
        xSql = xSql & " AND M_科目変換設定_優先順位3.店舗CD = 0 "
        xSql = xSql & " AND M_科目変換設定_優先順位3.部門CD = M_部門.部門CD "
        xSql = xSql & " AND TBL_企業店舗食材.大分類CD = M_科目変換設定_優先順位3.大分類CD "
        xSql = xSql & " AND TBL_企業店舗食材.中分類CD = M_科目変換設定_優先順位3.中分類CD "

        'M_科目変換設定_優先順位4
        xSql = xSql & " LEFT JOIN M_科目変換設定 AS M_科目変換設定_優先順位4 WITH(NOLOCK) "
        xSql = xSql & " ON  TBL_企業店舗食材.企業CD = M_科目変換設定_優先順位4.企業CD "
        xSql = xSql & " AND M_科目変換設定_優先順位4.店舗CD = 0 "
        xSql = xSql & " AND M_科目変換設定_優先順位4.部門CD = M_部門.部門CD "
        xSql = xSql & " AND TBL_企業店舗食材.大分類CD = M_科目変換設定_優先順位4.大分類CD "
        xSql = xSql & " AND M_科目変換設定_優先順位4.中分類CD = 0 "

        'M_科目
        xSql = xSql & " LEFT JOIN M_科目 WITH(NOLOCK)"
        xSql = xSql & " ON  TBL_企業店舗食材.企業CD = M_科目.企業CD "
        xSql = xSql & " AND ISNULL(M_科目変換設定_優先順位1.変換後科目CD "
        xSql = xSql & "    ,ISNULL(M_科目変換設定_優先順位2.変換後科目CD "
        xSql = xSql & "    ,ISNULL(M_科目変換設定_優先順位3.変換後科目CD "
        xSql = xSql & "    ,ISNULL(M_科目変換設定_優先順位4.変換後科目CD "
        xSql = xSql & "    ,M_大分類.科目CD)))) = M_科目.科目CD "

        Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201516")
    End If
        
    xSql = xSql & " LEFT JOIN M_店舗別食材終了日設定 WITH(NOLOCK) "
    xSql = xSql & " ON  TBL_企業店舗食材.企業CD = M_店舗別食材終了日設定.企業CD "
    xSql = xSql & " AND TBL_企業店舗食材.店舗CD = M_店舗別食材終了日設定.店舗CD "
    xSql = xSql & " AND TBL_企業店舗食材.企業食材CD = M_店舗別食材終了日設定.企業食材CD "
    xSql = xSql & " LEFT JOIN M_業態別食材終了日設定 WITH(NOLOCK) "
    xSql = xSql & " ON  M_業態別食材終了日設定.企業CD = TBL_企業店舗食材.企業CD "
    xSql = xSql & " AND M_業態別食材終了日設定.業態CD = TBL_企業店舗食材.業態CD "
    xSql = xSql & " AND M_業態別食材終了日設定.企業食材CD = TBL_企業店舗食材.企業食材CD "
    
    'WHERE句
    xSql = xSql & " WHERE 1 = 1 "
    '発注分類CD
    For xIdxBunrui = 0 to UBound(Split(apstrHacchuBunrui,","))
        '選択なし
        If Split(apstrHacchuBunrui,",")(xIdxBunrui) = 0 Then
            xHattu01 = 1
            xSentakuNasi = 1
        End If
        'いづれの発注分類にも含まれない食材
        If Split(apstrHacchuBunrui,",")(xIdxBunrui) = 888888888 Then
            xHattu81 = 1
            xSentakuNasi = 1
        End If
        'いづれかの発注分類に含まれる食材
        If Split(apstrHacchuBunrui,",")(xIdxBunrui) = 999999999 Then
            xHattu91 = 1
        End If
        '上記以外の選択発注分類CDのINの中を生成
        if Split(apstrHacchuBunrui,",")(xIdxBunrui) <> 0 And Split(apstrHacchuBunrui,",")(xIdxBunrui) <> 888888888 And Split(apstrHacchuBunrui,",")(xIdxBunrui) <> 999999999 Then
            if Split(apstrHacchuBunrui,",")(xIdxBunrui) > 10000 and Split(apstrHacchuBunrui,",")(xIdxBunrui) < 20000 Then
                xHattyuBunruiCd11 = xHattyuBunruiCd11 + cStr(Split(apstrHacchuBunrui,",")(xIdxBunrui) - 10000)
            Else
                xHattyuBunruiCd1 = xHattyuBunruiCd1 + Split(apstrHacchuBunrui,",")(xIdxBunrui)
            End If
            if UBound(Split(apstrHacchuBunrui,",")) <> 0 Then
                if Split(apstrHacchuBunrui,",")(xIdxBunrui) > 10000 and Split(apstrHacchuBunrui,",")(xIdxBunrui) < 20000 Then
                    if xIdxBunrui < UBound(Split(apstrHacchuBunrui,",")) Then
                        xHattyuBunruiCd11 = xHattyuBunruiCd11 + ","
                    End If
                Else
                    if xIdxBunrui < UBound(Split(apstrHacchuBunrui,",")) Then
                        xHattyuBunruiCd1 = xHattyuBunruiCd1 + ","
                    End If
                End If
            End If
        End If
    Next
    '不要カンマ削除
    if len(xHattyuBunruiCd1) > 0 And right(xHattyuBunruiCd1, 1) = "," Then
        xHattyuBunruiCd1 = left(xHattyuBunruiCd1, len(xHattyuBunruiCd1)-1)
    End If
    if len(xHattyuBunruiCd11) > 0 And right(xHattyuBunruiCd11, 1) = "," Then
        xHattyuBunruiCd11 = left(xHattyuBunruiCd11, len(xHattyuBunruiCd11)-1)
    End If
    '発注分類CD用SQL生成
    if xSentakuNasi = 1 Then
        If apblnShowOnlyZaikoPositive = 1 Or apblnFilterNoUseShokuzai = 1  Then
            '発注分類未選択検索条件チェックあり時
            If xHattu01 = 1 Then
                '選択なし⇒条件不要

                Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201517")
            Else
                'いづれの発注分類にも含まれない食材(発注分類未選択検索条件があるとき2つ目のSQLで取得し、1つ目では取らない)
                If xHattu81 = 1 Then
                    xSql = xSql & " AND "
                    xSql = xSql & " ( TBL_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IS NOT NULL "
                    xSql = xSql & " OR TBL_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD <> 0 ) "
                    xSql = xSql & " AND "
                    xSql = xSql & " ( TBL_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IS NULL "
                    xSql = xSql & " OR TBL_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = 0 ) "
                    
                    Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201518")
                End If
                'いづれかの発注分類に含まれる食材
                If xHattu91 = 1 Then
                    xSql = xSql & " AND "
                    xSql = xSql & " ( TBL_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IS NOT NULL "
                    xSql = xSql & " OR TBL_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD <> 0 ) "

                    Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201519")
                End If
                '上記以外の選択発注分類CD
                '店舗発注分類CD、業態発注分類CDで検索
                if xHattyuBunruiCd1 <> 0 Or len(xHattyuBunruiCd11) > 0  Then
                    If xHattu81 = 1 Or xHattu91 = 1 Then                    
                        xSql = xSql & " OR ( "
                        
                        Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201520")
                    Else
                        xSql = xSql & " ( "

                        Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201521")
                    End If
                    if len(xHattyuBunruiCd1) > 0 then 
                        xArray = Split(xHattyuBunruiCd1, ",")
                        xSql = xSql & " (TBL_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IN ( "
                        For xIdx = 0 To UBound(xArray)
                            If xIdx > 0 Then
                                xSql = xSql & ", ?"
                            Else
                                xSql = xSql & "?"
                            End If
                            Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 4, 0)
                        Next
                        xSql = xSql & ")"
                        xSql = xSql & "  AND TBL_店舗ｵｰﾀﾞﾌﾞｯｸ.登録区分 = 0 ) "

                        Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201522")
                    End If
                    if len(xHattyuBunruiCd1) > 0 And len(xHattyuBunruiCd11) > 0 then 
                        xArray = Split(xHattyuBunruiCd11, ",")
                        xSql = xSql & " OR (TBL_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IN ( "
                        For xIdx = 0 To UBound(xArray)
                            If xIdx > 0 Then
                                xSql = xSql & ", ?"
                            Else
                                xSql = xSql & "?"
                            End If
                            Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 4, 0)
                        Next
                        xSql = xSql & ")"
                        xSql = xSql & "  AND TBL_店舗ｵｰﾀﾞﾌﾞｯｸ.登録区分 = 1 ) "
                        
                        Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201523")
                    End If
                    if len(xHattyuBunruiCd1) = 0 And len(xHattyuBunruiCd11) > 0 then 
                        xArray = Split(xHattyuBunruiCd11, ",")
                        xSql = xSql & " (TBL_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IN ( "
                        For xIdx = 0 To UBound(xArray)
                            If xIdx > 0 Then
                                xSql = xSql & ", ?"
                            Else
                                xSql = xSql & "?"
                            End If
                            Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 4, 0)
                        Next
                        xSql = xSql & ")"
                        xSql = xSql & "  AND TBL_店舗ｵｰﾀﾞﾌﾞｯｸ.登録区分 = 1 ) "

                        Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201524")
                    End If
                    xSql = xSql & " ) "

                    Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201525")
                End If
            End If
        Else
            '発注分類未選択検索条件チェックなし時
            If xHattu01 = 1 Then
                '選択なし⇒条件不要
            Else
                xSql = xSql & " AND "
                'いづれの発注分類にも含まれない食材
                If xHattu81 = 1 Then
			        xSql = xSql & "  NOT (EXISTS "
			        xSql = xSql & "(SELECT * FROM [M_ｵｰﾀﾞﾌﾞｯｸ] WITH(NOLOCK)"
                    xSql = xSql & " INNER JOIN ( "
                    xSql = xSql & " SELECT "
                    xSql = xSql & "       M_発注分類.企業CD "
                    xSql = xSql & "      ,M_発注分類.店舗CD "
                    xSql = xSql & "      ,M_発注分類.発注分類CD "
                    xSql = xSql & "      ,M_発注分類.発注分類名称 "
                    xSql = xSql & " FROM M_発注分類 WITH(NOLOCK)"
                    
                    '発注分類表示制御使用ﾌﾗｸﾞ_部門=0
                    If vHattyuhyojiseigyoflg = 0 Then
                        xSql = xSql & " LEFT JOIN ( "
                        xSql = xSql & " SELECT "
                        xSql = xSql & "       企業CD "
                        xSql = xSql & "      ,店舗CD "
                        xSql = xSql & "      ,部門CD "
                        xSql = xSql & "      ,部門名称 "
                        xSql = xSql & " FROM M_部門 WITH(NOLOCK) "
                        xSql = xSql & " WHERE "
                        xSql = xSql & "     M_部門.終了日付 >= ? "
                        Call xParameterList.AddVarchar(apstrTaisyoFrom, 10)
                        xSql = xSql & " AND M_部門.店舗CD = ? "
                        Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)
                        if vTanaJissiKbn = P_CON_TANAOROSI_JISSI_TENPO_KUBUN Then
                            xSql = xSql & " UNION "
                            xSql = xSql & " SELECT DISTINCT "
                            xSql = xSql & "       企業CD "
                            xSql = xSql & "      ,店舗CD "
                            xSql = xSql & "      ,0 AS 部門CD "
                            xSql = xSql & "      ,'未設定' AS 部門名称 "
                            xSql = xSql & " FROM M_店舗 WITH(NOLOCK) "
                        End If
                        xSql = xSql & " ) M_部門_TMP1 "
                        xSql = xSql & " ON  M_発注分類.企業CD = M_部門_TMP1.企業CD "
                        xSql = xSql & " AND M_発注分類.店舗CD = M_部門_TMP1.店舗CD "
                    Else
                        xSql = xSql & " LEFT JOIN M_発注ｺﾝﾄﾛｰﾙ WITH(NOLOCK)"
                        xSql = xSql & " ON  M_発注分類.企業CD = M_発注ｺﾝﾄﾛｰﾙ.企業CD "
                        xSql = xSql & " LEFT JOIN M_部門発注分類選択 WITH(NOLOCK)"
                        xSql = xSql & " ON  M_発注分類.企業CD = M_部門発注分類選択.企業CD "
                        xSql = xSql & " AND M_発注分類.店舗CD = M_部門発注分類選択.店舗CD "
                        xSql = xSql & " AND M_発注分類.発注分類CD = M_部門発注分類選択.発注分類CD "
			            xSql = xSql & " AND M_部門発注分類選択.部門CD = M_部門.部門CD "
                        xSql = xSql & " AND M_部門発注分類選択.業店判断ﾌﾗｸﾞ = 1 "
                        xSql = xSql & " AND M_部門発注分類選択.店舗CD = ? "
                        Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)
                    End If
                    
                    Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201526")
                    xSql = xSql & " WHERE "
                    xSql = xSql & "     M_発注分類.使用開始日 <= ? "
                    Call xParameterList.AddVarchar(apstrdateKijunDate, 10)
                    xSql = xSql & " AND M_発注分類.使用終了日 >= ? "
                    Call xParameterList.AddVarchar(apstrdateKijunDate, 10)
                    xSql = xSql & " AND M_発注分類.使用区分 IN (0, 2) "
                    '発注分類表示制御使用ﾌﾗｸﾞ_部門=0
                    If vHattyuhyojiseigyoflg = 0 Then
                    Else
                        xSql = xSql & " AND ( "
                        xSql = xSql & "     ( M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ_部門 = 1 "
                        xSql = xSql & "     AND M_部門発注分類選択.部門CD IS NOT NULL "
                        if apintBumonCd > 0 Then
                            xSql = xSql & " AND M_部門発注分類選択.部門CD IN (?) "
                            Call xParameterList.AddNumeric(apintBumonCd, 4, 0)
                            
                            Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201527")
                        End If
                        xSql = xSql & " ) OR ( "
                        xSql = xSql & "     M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ_部門 = 0 "
                        xSql = xSql & " OR  M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ_部門 IS NULL ) "
                        xSql = xSql & " ) "
                    
                        Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201528")
                    End If
			        xSql = xSql & " ) AS TBL_発注分類"
			        xSql = xSql & " ON  [M_ｵｰﾀﾞﾌﾞｯｸ].[企業CD] = TBL_発注分類.[企業CD]"
			        xSql = xSql & " AND [M_ｵｰﾀﾞﾌﾞｯｸ].[店舗CD] = TBL_発注分類.[店舗CD]"
			        xSql = xSql & " AND [M_ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD] = TBL_発注分類.[発注分類CD]"
			        xSql = xSql & " WHERE"
			        xSql = xSql & "     [M_ｵｰﾀﾞﾌﾞｯｸ].[企業CD] = TBL_企業店舗食材.[企業CD]"
			        xSql = xSql & " AND [M_ｵｰﾀﾞﾌﾞｯｸ].[店舗CD] = TBL_企業店舗食材.[店舗CD]"
			        xSql = xSql & " AND [M_ｵｰﾀﾞﾌﾞｯｸ].[食材CD] = TBL_企業店舗食材.[企業食材CD]"
                    
			        xSql = xSql & ")"
			        xSql = xSql & " OR EXISTS "
			        xSql = xSql & "(SELECT * FROM [M_業態ｵｰﾀﾞﾌﾞｯｸ] WITH(NOLOCK)"
                    xSql = xSql & " INNER JOIN ( "
                    xSql = xSql & "     SELECT "
                    xSql = xSql & "       M_業態発注分類.企業CD "
                    xSql = xSql & "      ,M_業態発注分類.業態CD "
                    xSql = xSql & "      ,M_業態発注分類.発注分類CD "
                    xSql = xSql & "      ,M_業態発注分類.発注分類名称 "
                    xSql = xSql & "     FROM M_業態発注分類 WITH(NOLOCK)"
                    xSql = xSql & "     WHERE EXISTS "
                    xSql = xSql & "      ( SELECT * FROM "
                    xSql = xSql & "      ( " & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrTaisyoFrom, vKigyoCd, "0", xParameterList)
                    xSql = xSql & "      AND 表示店舗CD = ? "
                    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)
                    xSql = xSql & "      ) AS WK_店舗 "
                    xSql = xSql & "     LEFT JOIN M_店舗 WITH(NOLOCK)"
                    xSql = xSql & "     ON  WK_店舗.企業CD = M_店舗.企業CD"
                    xSql = xSql & "     AND WK_店舗.店舗CD = M_店舗.店舗CD"
                    '発注分類表示制御使用ﾌﾗｸﾞ_部門=0
                    If vHattyuhyojiseigyoflg = 0 Then
                        xSql = xSql & "     LEFT JOIN ( "

                        xSql = xSql & " SELECT "
                        xSql = xSql & "       企業CD "
                        xSql = xSql & "      ,店舗CD "
                        xSql = xSql & "      ,部門CD "
                        xSql = xSql & "      ,部門名称 "
                        xSql = xSql & " FROM M_部門 WITH(NOLOCK) "
                        xSql = xSql & " WHERE "
                        xSql = xSql & "     M_部門.終了日付 >= ? "
                        Call xParameterList.AddVarchar(apstrTaisyoFrom, 10)
                        if vTanaJissiKbn = P_CON_TANAOROSI_JISSI_TENPO_KUBUN Then
                            xSql = xSql & " UNION "
                            xSql = xSql & " SELECT DISTINCT "
                            xSql = xSql & "       企業CD "
                            xSql = xSql & "      ,店舗CD "
                            xSql = xSql & "      ,0 AS 部門CD "
                            xSql = xSql & "      ,'未設定' AS 部門名称 "
                            xSql = xSql & " FROM M_店舗 WITH(NOLOCK) "
                        End If

                        xSql = xSql & "     ) M_部門_TMP2 "
                        xSql = xSql & "     ON  WK_店舗.企業CD = M_部門_TMP2.企業CD "
                        xSql = xSql & "     AND WK_店舗.店舗CD = M_部門_TMP2.店舗CD "
                    Else
                        xSql = xSql & "     LEFT JOIN M_発注ｺﾝﾄﾛｰﾙ WITH(NOLOCK)"
                        xSql = xSql & "     ON  WK_店舗.企業CD = M_発注ｺﾝﾄﾛｰﾙ.企業CD "
                        xSql = xSql & "     LEFT JOIN M_部門発注分類選択 WITH(NOLOCK)"
                        xSql = xSql & "     ON  WK_店舗.企業CD = M_部門発注分類選択.企業CD "
                        xSql = xSql & "     AND WK_店舗.店舗CD = M_部門発注分類選択.店舗CD "
			            xSql = xSql & "     AND M_部門発注分類選択.部門CD = M_部門.部門CD "
                        xSql = xSql & "     AND M_部門発注分類選択.業店判断ﾌﾗｸﾞ = 0 "
                    End If

                    xSql = xSql & "     WHERE "
                    xSql = xSql & "     M_業態発注分類.企業CD = WK_店舗.企業CD "
                    xSql = xSql & "     AND M_業態発注分類.業態CD = M_店舗.業態CD "
                    '発注分類表示制御使用ﾌﾗｸﾞ_部門=0
                    If vHattyuhyojiseigyoflg = 0 Then
                    Else
                        xSql = xSql & "     AND M_業態発注分類.発注分類CD = M_部門発注分類選択.発注分類CD "
                    End If
                    xSql = xSql & " AND M_業態発注分類.使用開始日 <= ? "
                    Call xParameterList.AddVarchar(apstrdateKijunDate, 10)
                    xSql = xSql & " AND M_業態発注分類.使用終了日 >= ? "
                    Call xParameterList.AddVarchar(apstrdateKijunDate, 10)
                    xSql = xSql & " AND M_業態発注分類.使用区分 IN (0, 2) "
                    '発注分類表示制御使用ﾌﾗｸﾞ_部門=0
                    If vHattyuhyojiseigyoflg = 0 Then
	    	            xSql = xSql & "    ) "
                    Else
                        xSql = xSql & " AND ( "
                        xSql = xSql & "     ( M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ_部門 = 1 "
                        xSql = xSql & "     AND M_部門発注分類選択.部門CD IS NOT NULL "
                        if apintBumonCd > 0 Then
                            xSql = xSql & " AND M_部門発注分類選択.部門CD IN (?) "
                            Call xParameterList.AddNumeric(apintBumonCd, 4, 0)
                        
                            Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201529")
                        End If
                        xSql = xSql & " ) OR ( "
                        xSql = xSql & "     M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ_部門 = 0 "
                        xSql = xSql & " OR  M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ_部門 IS NULL ) "
                        xSql = xSql & " ) "
                        xSql = xSql & " ) "

                        Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201530")
                    End If
		            xSql = xSql & "    ) AS TBL_業態発注分類"
		            xSql = xSql & " ON   [M_業態ｵｰﾀﾞﾌﾞｯｸ].[企業CD] = TBL_業態発注分類.[企業CD]"
		            xSql = xSql & " AND [M_業態ｵｰﾀﾞﾌﾞｯｸ].[業態CD] = TBL_業態発注分類.[業態CD]"
		            xSql = xSql & " AND [M_業態ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD] = TBL_業態発注分類.[発注分類CD]"
		            xSql = xSql & " WHERE"
		            xSql = xSql & "     [M_業態ｵｰﾀﾞﾌﾞｯｸ].[企業CD] = TBL_企業店舗食材.[企業CD]"
		            xSql = xSql & " AND [M_業態ｵｰﾀﾞﾌﾞｯｸ].[業態CD] = TBL_企業店舗食材.[業態CD]"
		            xSql = xSql & " AND [M_業態ｵｰﾀﾞﾌﾞｯｸ].[食材CD] = TBL_企業店舗食材.[企業食材CD]"
			        xSql = xSql & ")"
			        xSql = xSql & ")"
                    
                    Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201531")
                End If
                'いづれかの発注分類に含まれる食材
                If xHattu91 = 1 Then
                    If xHattu81 = 1 Then                    
                        xSql = xSql & " OR "
                    End If
                    xSql = xSql & " ( TBL_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD <> 0 "
                    xSql = xSql & " AND "
                    xSql = xSql & " TBL_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IS NOT NULL ) "

                    Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201532")
                End If
                '上記以外の選択発注分類CD
                '店舗発注分類CD、業態発注分類CDで検索
                if xHattyuBunruiCd1 <> 0 Or len(xHattyuBunruiCd11) > 0  Then
                    If xHattu81 = 1 Or xHattu91 = 1 Then                    
                        xSql = xSql & " OR ( "
    
                        Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201533")
                    Else
                        xSql = xSql & " ( "

                        Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201534")
                    End If
                    if len(xHattyuBunruiCd1) > 0 then 
                        xArray = Split(xHattyuBunruiCd1, ",")
                        xSql = xSql & " (TBL_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IN ( "
                        For xIdx = 0 To UBound(xArray)
                            If xIdx > 0 Then
                                xSql = xSql & ", ?"
                            Else
                                xSql = xSql & "?"
                            End If
                            Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 4, 0)
                        Next
                        xSql = xSql & ")"
                        xSql = xSql & "  AND TBL_店舗ｵｰﾀﾞﾌﾞｯｸ.登録区分 = 0 ) "

                        Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201535")
                    End If
                    if len(xHattyuBunruiCd1) > 0 And len(xHattyuBunruiCd11) > 0 then 
                        xArray = Split(xHattyuBunruiCd11, ",")
                        xSql = xSql & " OR (TBL_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IN ( "
                        For xIdx = 0 To UBound(xArray)
                            If xIdx > 0 Then
                                xSql = xSql & ", ?"
                            Else
                                xSql = xSql & "?"
                            End If
                            Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 4, 0)
                        Next
                        xSql = xSql & ")"
                        xSql = xSql & "  AND TBL_店舗ｵｰﾀﾞﾌﾞｯｸ.登録区分 = 1 ) "
                        
                        Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201536")
                    End If
                    if len(xHattyuBunruiCd1) = 0 And len(xHattyuBunruiCd11) > 0 then
                        xArray = Split(xHattyuBunruiCd11, ",")
                        xSql = xSql & " (TBL_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IN ( "
                        For xIdx = 0 To UBound(xArray)
                            If xIdx > 0 Then
                                xSql = xSql & ", ?"
                            Else
                                xSql = xSql & "?"
                            End If
                            Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 4, 0)
                        Next
                        xSql = xSql & ")"
                        xSql = xSql & "  AND TBL_店舗ｵｰﾀﾞﾌﾞｯｸ.登録区分 = 1 ) "

                        Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201537")
                    End If
                    xSql = xSql & " ) "

                    Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201538")
                End If
            End If
        End If
    Else    
        '発注分類未選択検索条件チェックなし且つ選択なし以外且ついづれの発注分類にも含まれない食材時
        If xHattu01 = 1 Then
            '選択なし⇒条件不要
        Else
            xSql = xSql & " AND "
            'いづれの発注分類にも含まれない食材
            If xHattu81 = 1 Then
		        xSql = xSql & "  NOT (EXISTS "
		        xSql = xSql & "(SELECT * FROM [M_ｵｰﾀﾞﾌﾞｯｸ] WITH(NOLOCK)"
                xSql = xSql & " INNER JOIN ( "
                xSql = xSql & " SELECT "
                xSql = xSql & "       M_発注分類.企業CD "
                xSql = xSql & "      ,M_発注分類.店舗CD "
                xSql = xSql & "      ,M_発注分類.発注分類CD "
                xSql = xSql & "      ,M_発注分類.発注分類名称 "
                xSql = xSql & " FROM M_発注分類 WITH(NOLOCK)"
                '発注分類表示制御使用ﾌﾗｸﾞ_部門=0
                If vHattyuhyojiseigyoflg = 0 Then
                    xSql = xSql & " LEFT JOIN ( "
                    xSql = xSql & " SELECT "
                    xSql = xSql & "       企業CD "
                    xSql = xSql & "      ,店舗CD "
                    xSql = xSql & "      ,部門CD "
                    xSql = xSql & "      ,部門名称 "
                    xSql = xSql & " FROM M_部門 WITH(NOLOCK) "
                    xSql = xSql & " WHERE "
                    xSql = xSql & "     M_部門.終了日付 >= ? "
                    Call xParameterList.AddVarchar(apstrTaisyoFrom, 10)
                    xSql = xSql & " AND M_部門.店舗CD = ? "
                    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)
                    if vTanaJissiKbn = P_CON_TANAOROSI_JISSI_TENPO_KUBUN Then
                        xSql = xSql & " UNION "
                        xSql = xSql & " SELECT DISTINCT "
                        xSql = xSql & "       企業CD "
                        xSql = xSql & "      ,店舗CD "
                        xSql = xSql & "      ,0 AS 部門CD "
                        xSql = xSql & "      ,'未設定' AS 部門名称 "
                        xSql = xSql & " FROM M_店舗 WITH(NOLOCK) "
                    End If
                    xSql = xSql & " ) M_部門_TMP1 "
                    xSql = xSql & " ON  M_発注分類.企業CD = M_部門_TMP1.企業CD "
                    xSql = xSql & " AND M_発注分類.店舗CD = M_部門_TMP1.店舗CD "
                Else
                    xSql = xSql & " LEFT JOIN M_発注ｺﾝﾄﾛｰﾙ WITH(NOLOCK)"
                    xSql = xSql & " ON  M_発注分類.企業CD = M_発注ｺﾝﾄﾛｰﾙ.企業CD "
                    xSql = xSql & " LEFT JOIN M_部門発注分類選択 WITH(NOLOCK)"
                    xSql = xSql & " ON  M_発注分類.企業CD = M_部門発注分類選択.企業CD "
                    xSql = xSql & " AND M_発注分類.店舗CD = M_部門発注分類選択.店舗CD "
                    xSql = xSql & " AND M_発注分類.発注分類CD = M_部門発注分類選択.発注分類CD "
		            xSql = xSql & " AND M_部門発注分類選択.部門CD = M_部門.部門CD "
                    xSql = xSql & " AND M_部門発注分類選択.業店判断ﾌﾗｸﾞ = 1 "
                    xSql = xSql & " AND M_部門発注分類選択.店舗CD = ? "
                    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)
                End If
                
                Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201539")
                xSql = xSql & " WHERE "
                xSql = xSql & "     M_発注分類.使用開始日 <= ? "
                Call xParameterList.AddVarchar(apstrdateKijunDate, 10)
                xSql = xSql & " AND M_発注分類.使用終了日 >= ? "
                Call xParameterList.AddVarchar(apstrdateKijunDate, 10)
                xSql = xSql & " AND M_発注分類.使用区分 IN (0, 2) "
                '発注分類表示制御使用ﾌﾗｸﾞ_部門=0
                If vHattyuhyojiseigyoflg = 0 Then
                Else
                    xSql = xSql & " AND ( "
                    xSql = xSql & "     ( M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ_部門 = 1 "
                    xSql = xSql & "     AND M_部門発注分類選択.部門CD IS NOT NULL "
                    if apintBumonCd > 0 Then
                        xSql = xSql & " AND M_部門発注分類選択.部門CD IN (?) "
                        Call xParameterList.AddNumeric(apintBumonCd, 4, 0)
                        
                        Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201540")
                    End If
                    xSql = xSql & " ) OR ( "
                    xSql = xSql & "     M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ_部門 = 0 "
                    xSql = xSql & " OR  M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ_部門 IS NULL ) "
                    xSql = xSql & " ) "
                    
                    Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201541")
                End If
		        xSql = xSql & " ) AS TBL_発注分類"
		        xSql = xSql & " ON  [M_ｵｰﾀﾞﾌﾞｯｸ].[企業CD] = TBL_発注分類.[企業CD]"
		        xSql = xSql & " AND [M_ｵｰﾀﾞﾌﾞｯｸ].[店舗CD] = TBL_発注分類.[店舗CD]"
		        xSql = xSql & " AND [M_ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD] = TBL_発注分類.[発注分類CD]"
		        xSql = xSql & " WHERE"
		        xSql = xSql & "     [M_ｵｰﾀﾞﾌﾞｯｸ].[企業CD] = TBL_企業店舗食材.[企業CD]"
		        xSql = xSql & " AND [M_ｵｰﾀﾞﾌﾞｯｸ].[店舗CD] = TBL_企業店舗食材.[店舗CD]"
		        xSql = xSql & " AND [M_ｵｰﾀﾞﾌﾞｯｸ].[食材CD] = TBL_企業店舗食材.[企業食材CD]"
                
		        xSql = xSql & ")"
		        xSql = xSql & " OR EXISTS "
		        xSql = xSql & "(SELECT * FROM [M_業態ｵｰﾀﾞﾌﾞｯｸ] WITH(NOLOCK)"
                xSql = xSql & " INNER JOIN ( "
                xSql = xSql & "     SELECT "
                xSql = xSql & "       M_業態発注分類.企業CD "
                xSql = xSql & "      ,M_業態発注分類.業態CD "
                xSql = xSql & "      ,M_業態発注分類.発注分類CD "
                xSql = xSql & "      ,M_業態発注分類.発注分類名称 "
                xSql = xSql & "     FROM M_業態発注分類 WITH(NOLOCK)"
                xSql = xSql & "     WHERE EXISTS "
                xSql = xSql & "      ( SELECT * FROM "
                xSql = xSql & "      ( " & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrTaisyoFrom, vKigyoCd, "0", xParameterList)
                xSql = xSql & "      AND 表示店舗CD = ? "
                Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)
                xSql = xSql & "      ) AS WK_店舗 "    
                xSql = xSql & "     LEFT JOIN M_店舗 WITH(NOLOCK)"
                xSql = xSql & "     ON  WK_店舗.企業CD = M_店舗.企業CD"
                xSql = xSql & "     AND WK_店舗.店舗CD = M_店舗.店舗CD"
                '発注分類表示制御使用ﾌﾗｸﾞ_部門=0
                If vHattyuhyojiseigyoflg = 0 Then
                    xSql = xSql & "     LEFT JOIN ( "

                    xSql = xSql & " SELECT "
                    xSql = xSql & "       企業CD "
                    xSql = xSql & "      ,店舗CD "
                    xSql = xSql & "      ,部門CD "
                    xSql = xSql & "      ,部門名称 "
                    xSql = xSql & " FROM M_部門 WITH(NOLOCK) "
                    xSql = xSql & " WHERE "
                    xSql = xSql & "     M_部門.終了日付 >= ? "
                    Call xParameterList.AddVarchar(apstrTaisyoFrom, 10)
                    if vTanaJissiKbn = P_CON_TANAOROSI_JISSI_TENPO_KUBUN Then
                        xSql = xSql & " UNION "
                        xSql = xSql & " SELECT DISTINCT "
                        xSql = xSql & "       企業CD "
                        xSql = xSql & "      ,店舗CD "
                        xSql = xSql & "      ,0 AS 部門CD "
                        xSql = xSql & "      ,'未設定' AS 部門名称 "
                        xSql = xSql & " FROM M_店舗 WITH(NOLOCK) "
                    End If

                    xSql = xSql & "     ) M_部門_TMP2 "
                    xSql = xSql & "     ON  WK_店舗.企業CD = M_部門_TMP2.企業CD "
                    xSql = xSql & "     AND WK_店舗.店舗CD = M_部門_TMP2.店舗CD "
                Else
                    xSql = xSql & "     LEFT JOIN M_発注ｺﾝﾄﾛｰﾙ WITH(NOLOCK)"
                    xSql = xSql & "     ON  WK_店舗.企業CD = M_発注ｺﾝﾄﾛｰﾙ.企業CD "
                    xSql = xSql & "     LEFT JOIN M_部門発注分類選択 WITH(NOLOCK)"
                    xSql = xSql & "     ON  WK_店舗.企業CD = M_部門発注分類選択.企業CD "
                    xSql = xSql & "     AND WK_店舗.店舗CD = M_部門発注分類選択.店舗CD "
		            xSql = xSql & "     AND M_部門発注分類選択.部門CD = M_部門.部門CD "
                    xSql = xSql & "     AND M_部門発注分類選択.業店判断ﾌﾗｸﾞ = 0 "
                End If

                xSql = xSql & "     WHERE "
                xSql = xSql & "     M_業態発注分類.企業CD = WK_店舗.企業CD "
                xSql = xSql & "     AND M_業態発注分類.業態CD = M_店舗.業態CD "
                '発注分類表示制御使用ﾌﾗｸﾞ_部門=0
                If vHattyuhyojiseigyoflg = 0 Then
                Else
                    xSql = xSql & "     AND M_業態発注分類.発注分類CD = M_部門発注分類選択.発注分類CD "
                End If
                xSql = xSql & " AND M_業態発注分類.使用開始日 <= ? "
                Call xParameterList.AddVarchar(apstrdateKijunDate, 10)
                xSql = xSql & " AND M_業態発注分類.使用終了日 >= ? "
                Call xParameterList.AddVarchar(apstrdateKijunDate, 10)
                xSql = xSql & " AND M_業態発注分類.使用区分 IN (0, 2) "
                '発注分類表示制御使用ﾌﾗｸﾞ_部門=0
                If vHattyuhyojiseigyoflg = 0 Then
    	            xSql = xSql & "    ) "
                Else
                    xSql = xSql & " AND ( "
                    xSql = xSql & "     ( M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ_部門 = 1 "
                    xSql = xSql & "     AND M_部門発注分類選択.部門CD IS NOT NULL "
                    if apintBumonCd > 0 Then
                        xSql = xSql & " AND M_部門発注分類選択.部門CD IN (?) "
                        Call xParameterList.AddNumeric(apintBumonCd, 4, 0)
                    
                        Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201542")
                    End If
                    xSql = xSql & " ) OR ( "
                    xSql = xSql & "     M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ_部門 = 0 "
                    xSql = xSql & " OR  M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ_部門 IS NULL ) "
                    xSql = xSql & " ) "
                    xSql = xSql & " ) "

                    Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201543")
                End If
	            xSql = xSql & "    ) AS TBL_業態発注分類"
	            xSql = xSql & " ON   [M_業態ｵｰﾀﾞﾌﾞｯｸ].[企業CD] = TBL_業態発注分類.[企業CD]"
	            xSql = xSql & " AND [M_業態ｵｰﾀﾞﾌﾞｯｸ].[業態CD] = TBL_業態発注分類.[業態CD]"
	            xSql = xSql & " AND [M_業態ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD] = TBL_業態発注分類.[発注分類CD]"
	            xSql = xSql & " WHERE"
	            xSql = xSql & "     [M_業態ｵｰﾀﾞﾌﾞｯｸ].[企業CD] = TBL_企業店舗食材.[企業CD]"
	            xSql = xSql & " AND [M_業態ｵｰﾀﾞﾌﾞｯｸ].[業態CD] = TBL_企業店舗食材.[業態CD]"
	            xSql = xSql & " AND [M_業態ｵｰﾀﾞﾌﾞｯｸ].[食材CD] = TBL_企業店舗食材.[企業食材CD]"
		        xSql = xSql & ")"
		        xSql = xSql & ")"

                Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201543")
            End If
            'いづれかの発注分類に含まれる食材
            If xHattu91 = 1 Then
                If xHattu81 = 1 Then                    
                    xSql = xSql & " OR "
                End If
                xSql = xSql & " ( TBL_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD <> 0 "
                xSql = xSql & " AND "
                xSql = xSql & " TBL_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IS NOT NULL ) "

                Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201544")
            End If
            '上記以外の選択発注分類CD
            '店舗発注分類CD、業態発注分類CDで検索
            if xHattyuBunruiCd1 <> 0 Or len(xHattyuBunruiCd11) > 0  Then
                If xHattu81 = 1 Or xHattu91 = 1 Then                    
                    xSql = xSql & " OR ( "
                    
                    Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201545")
                Else
                    xSql = xSql & " ( "

                    Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201546")
                End If
                if len(xHattyuBunruiCd1) > 0 then 
                    xArray = Split(xHattyuBunruiCd1, ",")
                    xSql = xSql & " (TBL_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IN ( "
                    For xIdx = 0 To UBound(xArray)
                        If xIdx > 0 Then
                            xSql = xSql & ", ?"
                        Else
                            xSql = xSql & "?"
                        End If
                        Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 4, 0)
                    Next
                    xSql = xSql & ")"
                    xSql = xSql & "  AND TBL_店舗ｵｰﾀﾞﾌﾞｯｸ.登録区分 = 0 ) "

                    Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201547")
                End If
                if len(xHattyuBunruiCd1) > 0 And len(xHattyuBunruiCd11) > 0 then 
                    xArray = Split(xHattyuBunruiCd11, ",")
                    xSql = xSql & " OR (TBL_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IN ( "
                    For xIdx = 0 To UBound(xArray)
                        If xIdx > 0 Then
                            xSql = xSql & ", ?"
                        Else
                            xSql = xSql & "?"
                        End If
                        Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 4, 0)
                    Next
                    xSql = xSql & ")"
                    xSql = xSql & "  AND TBL_店舗ｵｰﾀﾞﾌﾞｯｸ.登録区分 = 1 ) "
                    
                    Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201548")
                End If
                if len(xHattyuBunruiCd1) = 0 And len(xHattyuBunruiCd11) > 0 then 
                    xArray = Split(xHattyuBunruiCd11, ",")
                    xSql = xSql & " (TBL_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IN ( "
                    For xIdx = 0 To UBound(xArray)
                        If xIdx > 0 Then
                            xSql = xSql & ", ?"
                        Else
                            xSql = xSql & "?"
                        End If
                        Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 4, 0)
                    Next
                    xSql = xSql & ")"
                    xSql = xSql & "  AND TBL_店舗ｵｰﾀﾞﾌﾞｯｸ.登録区分 = 1 ) "
                    
                    Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201549")
                End If
                xSql = xSql & " ) "

                Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201550")
            End If
        End If
    End If

    xSql = xSql & " ) TBL_理論在庫 "

    'WHERE句
    xSql = xSql & " WHERE "
    xSql = xSql & "       TBL_理論在庫.企業CD = ? "
    Call xParameterList.AddNumeric(vKigyoCd, 8, 0)
    xSql = xSql & " AND   TBL_理論在庫.店舗CD = ? "
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)

    'WHERE句(共通関数:cfGetSubQuery_TenpoShiyoShokuzai用)
    xSql = xSql & " AND   TBL_理論在庫.開始日 <= ? "
    Call xParameterList.AddVarchar(apstrdateKijunDate, 10)
    xSql = xSql & " AND   TBL_理論在庫.終了日 > ? "
    Call xParameterList.AddVarchar(apstrdateKijunDate, 10)

    'WHERE句(検索条件選択時)
    '部門CD
    If apintBumonCd = 0 Then
        '選択なし⇒条件なし
    ElseIf apintBumonCd = -1 Then
        '未設定⇒0OrNull
        xSql = xSql & " AND   (TBL_理論在庫.部門CD = 0 "
        xSql = xSql & " OR     TBL_理論在庫.部門CD IS NULL) "

        Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201551")
    Else
        xSql = xSql & " AND   TBL_理論在庫.部門CD = ? "
        Call xParameterList.AddNumeric(apintBumonCd, 4, 0)

        Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201552")
    End If
	
    '大分類CD
    If apintDaiBunrui <> 0 Then
        xSql = xSql & " AND   TBL_理論在庫.大分類CD = ? "
        Call xParameterList.AddNumeric(apintDaiBunrui, 4, 0)

        Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201553")
    End If
	
    '中分類CD
    If apintChuBunrui <> 0 Then
        xSql = xSql & " AND   TBL_理論在庫.中分類CD = ? "
        Call xParameterList.AddNumeric(apintChuBunrui, 4, 0)
        
        Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201554")
    End If

    '検索条件：半製品区分
    Select Case apintHanseihinKubun
    Case P_CON_HANSEIHIN_KUBUN_SHOKUZAI_ONLY
        '半製品区分(食材のみ)
        xSql = xSql & " AND (    TBL_理論在庫.[半製品区分] = 0"
        xSql = xSql & "      OR (    TBL_理論在庫.[半製品区分] = 1"
        xSql = xSql & "          AND TBL_理論在庫.[ロス管理対象区分] <> 0"
        xSql = xSql & "          AND (TBL_理論在庫.[配送区分] <> 0 OR TBL_理論在庫.[配送部門CD] <> 0)"
        xSql = xSql & "         ) "
        xSql = xSql & "      ) "

        Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201555")
    Case P_CON_HANSEIHIN_KUBUN_HANSEIHIN_ONLY
        '半製品区分(半製品のみ)
        xSql = xSql & " AND TBL_理論在庫.半製品区分 = 1 "
        xSql = xSql & " AND TBL_理論在庫.ロス管理対象区分 <> 0 "
        xSql = xSql & " AND TBL_理論在庫.配送区分 = 0"
        xSql = xSql & " AND TBL_理論在庫.配送部門CD = 0"
        Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201556")
    Case P_CON_HANSEIHIN_KUBUN_ALL
        '半製品区分(全て)
        xSql = xSql & " AND (TBL_理論在庫.半製品区分 = 0 OR TBL_理論在庫.ロス管理対象区分 <> 0) "
        Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201557")
    End Select
    
    '経費科目食材
    If apintIncludeKeihiKamokuShokuzai	= P_CON_INCLUDE_KEIHI_KAMOKU_SHOKUZAI_EXCLUDE Then
        xSql = xSql & " AND   TBL_理論在庫.経費区分 <> 1 "
        
        Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201558")
    End If
        
    'ﾓﾆﾀﾛｸﾞ
    Call csSQLMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo2015", xSql, xParameterList)        

    'INSERT実行
    xParameterList.CommandTimeout = 60

    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afCreateSVGTanaoroshiKinyuhyo2015(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If

    '---------------------------------------------
    '対象データ(発注分類未設定)をWG_棚卸記入表2015_中間に出力
    '---------------------------------------------
    For xIdxBunrui = 0 to UBound(Split(apstrHacchuBunrui,","))
        '選択なし
        If Split(apstrHacchuBunrui,",")(xIdxBunrui) = 0 Then
            xSentakuNasiOnly = 1
        End If
    Next

    '発注分類選択無しの場合は、発注分類未設定分の抽出を行わない
    if xSentakuNasiOnly <> 1 Then
        If apblnShowOnlyZaikoPositive = 1 Or apblnFilterNoUseShokuzai = 1  Then

            Set xParameterList = New ParameterList

            'SQL文
            xSql = ""
            xSql = xSql & "SELECT * INTO #temp_tgr190_Shokuzai_02"
            xSql = xSql & "  FROM (SELECT *" 
            xSql = xSql & "          FROM (" & cfGetSubQuery_TenpoShiyoShokuzai(vKigyoCd, apintTenpoCd,xObjArgument) & ") AS TBL_企業店舗食材 "	 
            xSql = xSql & "         WHERE 企業CD = ?"
            xSql = xSql & "           AND 店舗CD = ?"
            Call xParameterList.AddNumeric(vKigyoCd    , 8, 0)      '企業CD, numeric(8,0)
            Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD, numeric(4,0)
            xSql = xSql & "       ) WK"
            xSql = xSql & " OPTION(RECOMPILE)"
            xSql = xSql & ";"
            xSql = xSql & " INSERT "
            xSql = xSql & " INTO WG_棚卸記入表2015_中間 ("
            xSql = xSql & "    SESSIONID"
            xSql = xSql & "   ,作成日時"
            xSql = xSql & "   ,ｻｰﾊﾞｰ名"
            xSql = xSql & "   ,企業CD"
            xSql = xSql & "   ,企業CDL"
            xSql = xSql & "   ,企業名称L"
            xSql = xSql & "   ,店舗CD"
            xSql = xSql & "   ,店舗名称"
            xSql = xSql & "   ,企業名称R"
            xSql = xSql & "   ,部門CD"
            xSql = xSql & "   ,部門名称"
            xSql = xSql & "   ,出力設定"
            xSql = xSql & "   ,登録区分"
            xSql = xSql & "   ,発注分類CD"
            xSql = xSql & "   ,発注分類名称"
            xSql = xSql & "   ,大分類CD"
            xSql = xSql & "   ,大分類名称"
            xSql = xSql & "   ,中分類CD"
            xSql = xSql & "   ,中分類名称"
            xSql = xSql & "   ,企業食材CD"
            xSql = xSql & "   ,企業食材名称"
            xSql = xSql & "   ,規格"
            xSql = xSql & "   ,入数"
            xSql = xSql & "   ,現在庫数"
            xSql = xSql & "   ,単位CD"
            xSql = xSql & "   ,単位名称"
            xSql = xSql & "   ,変換倍率"
            xSql = xSql & "   ,優先順位 "
            xSql = xSql & "   ,バーコード出力区分 "
            xSql = xSql & "   ,開始日 "
            xSql = xSql & "   ,取扱終了日_在庫 "
            xSql = xSql & " ) "
            xSql = xSql & " SELECT DISTINCT "
            xSql = xSql & "       SESSIONID"
            xSql = xSql & "      ,作成日時"
            xSql = xSql & "      ,ｻｰﾊﾞｰ名"
            xSql = xSql & "      ,企業CD"
            xSql = xSql & "      ,企業CDL"
            xSql = xSql & "      ,企業名称L"
            xSql = xSql & "      ,店舗CD"
            xSql = xSql & "      ,店舗名称"
            xSql = xSql & "      ,企業名称R"
            xSql = xSql & "      ,部門CD"
            xSql = xSql & "      ,部門名称"
            xSql = xSql & "      ,出力設定"
            xSql = xSql & "      ,登録区分"
            xSql = xSql & "      ,発注分類CD"
            xSql = xSql & "      ,発注分類名称"
            xSql = xSql & "      ,大分類CD"
            xSql = xSql & "      ,大分類名称"
            xSql = xSql & "      ,中分類CD"
            xSql = xSql & "      ,中分類名称"
            xSql = xSql & "      ,企業食材CD"
            xSql = xSql & "      ,企業食材名称"
            xSql = xSql & "      ,規格 "
            xSql = xSql & "      ,入数 "
            xSql = xSql & "      ,現在庫数 "
            xSql = xSql & "      ,単位CD"
            xSql = xSql & "      ,単位名称"
            xSql = xSql & "      ,変換倍率"
            xSql = xSql & "      ,優先順位"
            xSql = xSql & "      ,バーコード出力区分"
            xSql = xSql & "      ,開始日 "
            xSql = xSql & "      ,取扱終了日_在庫 "
            xSql = xSql & " FROM ( "
            xSql = xSql & " SELECT ? AS SESSIONID "
            xSql = xSql & "      , ? AS 作成日時"
            xSql = xSql & "      , ? AS ｻｰﾊﾞｰ名"
            Call xParameterList.AddVarchar(Session.SessionID, 20)
            Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)
            Call xParameterList.AddVarchar(apstrServerName, 20)
            xSql = xSql & "      ,TBL_企業店舗食材.企業CD"
            xSql = xSql & "      , " & vstrItemKigyoCD_L & " AS 企業CDL"
            xSql = xSql & "      , " & vstrItemKigyoNM_L & " AS 企業名称L"
            xSql = xSql & "      ,TBL_企業店舗食材.店舗CD"
            xSql = xSql & "      , " & vstrItemTenpoNM & " AS 店舗名称"
            xSql = xSql & "      , " & vstrItemKigyoDisp_R & " AS 企業名称R"

            Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo2015_tuika01")
            '部門が未設定の場合、マスタ参照不要
            if apintBumonCd = -1 Then
                xSql = xSql & "      ,0 AS 部門CD"
                xSql = xSql & "      ,'未設定' AS 部門名称"

                Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo2015_tuika03")
            Else
                xSql = xSql & "      ,ISNULL(M_部門.部門CD, 0) AS 部門CD"
                xSql = xSql & "      ,ISNULL(M_部門.部門名称, '未設定') AS 部門名称"

                Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo2015_tuika04")
            End If
            xSql = xSql & "      , ? AS 出力設定"
            Call xParameterList.AddNumeric(aplngOutputConf, 1, 0)
            xSql = xSql & "      ,ISNULL(TBL_店舗ｵｰﾀﾞﾌﾞｯｸ.登録区分, 9) AS 登録区分"
            xSql = xSql & "      ,ISNULL(TBL_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD, 9999) AS 発注分類CD"
            xSql = xSql & "      ,ISNULL(TBL_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類名称, '未設定') AS 発注分類名称"
            xSql = xSql & "      ,TBL_企業店舗食材.大分類CD"
            xSql = xSql & "      ,ISNULL(M_大分類.大分類名称, '未設定') AS 大分類名称"
            xSql = xSql & "      ,TBL_企業店舗食材.中分類CD"
            xSql = xSql & "      ,ISNULL(M_中分類.中分類名称, '未設定') AS 中分類名称"
            xSql = xSql & "      ,TBL_企業店舗食材.企業食材CD"
            xSql = xSql & "      ,TBL_企業店舗食材.企業食材名称"
            xSql = xSql & "      ,TBL_企業店舗食材.規格 AS 規格 "
            xSql = xSql & "      ,TBL_企業店舗食材.発注入数 AS 入数 "
            xSql = xSql & "      ,0 AS 現在庫数 "
            xSql = xSql & "      ,0 AS 単位CD "
            xSql = xSql & "      ,NULL AS 単位名称 "
            xSql = xSql & "      ,0 AS 変換倍率 "
            xSql = xSql & "      ,ISNULL(TBL_店舗ｵｰﾀﾞﾌﾞｯｸ.優先順位, 9999) AS 優先順位 "
            xSql = xSql & "      , ? AS バーコード出力区分 "
            Call xParameterList.AddNumeric(apintVarCode, 1, 0)

            Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo2015_tuika05")
            if apblnFilterNoUseShokuzai = 1 Then    
	            xSql = xSql & "      , G_在庫F.年月 AS 年月 "

                Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo2015_tuika07")
            Else
                xSql = xSql & "      , NULL AS 年月 "

                Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo2015_tuika08")
            End If
            If apintIncludeKeihiKamokuShokuzai = P_CON_INCLUDE_KEIHI_KAMOKU_SHOKUZAI_EXCLUDE Then
                xSql = xSql & "      , M_科目.経費区分 AS 経費区分 "
        	    
                Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo2015_tuika09")
            Else
	            xSql = xSql & "      , 0 AS 経費区分 "
        	    
                Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo2015_tuika10")
            End If	
            xSql = xSql & "      , TBL_企業店舗食材.ロス管理対象区分 AS ロス管理対象区分 "
            xSql = xSql & "      , TBL_企業店舗食材.半製品区分 AS 半製品区分 "
            xSql = xSql & "      , TBL_企業店舗食材.開始日 AS 開始日 "
            xSql = xSql & "      , TBL_企業店舗食材.終了日 AS 終了日 "
            xSql = xSql & "      , " & cfGetMinVarchar2("M_店舗別食材終了日設定.取扱終了日_在庫", "M_業態別食材終了日設定.取扱終了日_在庫", "'9999/99/99'") & " AS 取扱終了日_在庫 "
            xSql = xSql & "      , TBL_企業店舗食材.配送部門CD "
            xSql = xSql & "      , TBL_企業店舗食材.配送区分 "
            
            'FROM句
            xSql = xSql & " FROM #temp_tgr190_Shokuzai_02 AS TBL_企業店舗食材 "        	

            '帳票表示設定情報のJOIN
            xSql = xSql & vstrJoinSql

            'M_部門 
            xSql = xSql & " LEFT JOIN ( "
            xSql = xSql & " SELECT "
            xSql = xSql & "       企業CD "
            xSql = xSql & "      ,店舗CD "
            xSql = xSql & "      ,部門CD "
            xSql = xSql & "      ,部門名称 "
            xSql = xSql & " FROM M_部門 WITH(NOLOCK) "
            xSql = xSql & " WHERE "
            xSql = xSql & "      M_部門.終了日付 >= ? "
            Call xParameterList.AddVarchar(apstrTaisyoFrom, 10)
            if vTanaJissiKbn = P_CON_TANAOROSI_JISSI_TENPO_KUBUN Then
                xSql = xSql & " UNION "
                xSql = xSql & " SELECT DISTINCT "
                xSql = xSql & "       企業CD "
                xSql = xSql & "      ,店舗CD "
                xSql = xSql & "      ,0 AS 部門CD "
                xSql = xSql & "      ,'未設定' AS 部門名称 "
                xSql = xSql & " FROM M_店舗 WITH(NOLOCK) "
            End If

            Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo2015_tuika11")
            xSql = xSql & " ) AS M_部門 "
            xSql = xSql & " ON  TBL_企業店舗食材.企業CD = M_部門.企業CD "
            xSql = xSql & " AND TBL_企業店舗食材.店舗CD = M_部門.店舗CD "

            'M_大分類
            xSql = xSql & " LEFT JOIN M_大分類 WITH(NOLOCK)"
            xSql = xSql & " ON  TBL_企業店舗食材.企業CD = M_大分類.企業CD "
            xSql = xSql & " AND TBL_企業店舗食材.大分類CD = M_大分類.大分類CD "

            'M_中分類
            xSql = xSql & " LEFT JOIN M_中分類 WITH(NOLOCK)"
            xSql = xSql & " ON  TBL_企業店舗食材.企業CD = M_中分類.企業CD "
            xSql = xSql & " AND TBL_企業店舗食材.大分類CD = M_中分類.大分類CD "
            xSql = xSql & " AND TBL_企業店舗食材.中分類CD = M_中分類.中分類CD "

            'M_在庫ｺﾝﾄﾛｰﾙ
            xSql = xSql & " LEFT JOIN M_在庫ｺﾝﾄﾛｰﾙ WITH(NOLOCK)"
            xSql = xSql & " ON  TBL_企業店舗食材.企業CD = M_在庫ｺﾝﾄﾛｰﾙ.企業CD "

            'M_ｵｰﾀﾞﾌﾞｯｸ
            xSql = xSql & " LEFT JOIN ( "
            xSql = xSql & " SELECT"
            xSql = xSql & "       M_ｵｰﾀﾞﾌﾞｯｸ.企業CD AS 企業CD "
            xSql = xSql & "      ,M_店舗.業態CD AS 業態CD "
            xSql = xSql & "      ,M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD AS 店舗CD "
            xSql = xSql & "      ,M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD AS 発注分類CD "
            xSql = xSql & "      ,M_ｵｰﾀﾞﾌﾞｯｸ.食材CD AS 食材CD "
            xSql = xSql & "      ,M_ｵｰﾀﾞﾌﾞｯｸ.優先順位 AS 優先順位 "
            xSql = xSql & "      ,M_ｵｰﾀﾞﾌﾞｯｸ.表示色 AS 表示色 "
            xSql = xSql & "      ,M_ｵｰﾀﾞﾌﾞｯｸ.ﾕｰｻﾞID AS ﾕｰｻﾞID "
            xSql = xSql & "      ,M_ｵｰﾀﾞﾌﾞｯｸ.更新日付 AS 更新日付 "
            xSql = xSql & "      ,M_ｵｰﾀﾞﾌﾞｯｸ.登録日付 AS 登録日付 "
            xSql = xSql & "      ,TBL_発注分類.発注分類名称 AS 発注分類名称 "
            xSql = xSql & "      ,0 AS 登録区分 "
            xSql = xSql & "      ,TBL_発注分類.部門CD "
            xSql = xSql & " FROM "
            xSql = xSql & " M_ｵｰﾀﾞﾌﾞｯｸ WITH(NOLOCK)"
            xSql = xSql & " INNER JOIN ( "
            xSql = xSql & " SELECT "
            xSql = xSql & "       M_発注分類.企業CD "
            xSql = xSql & "      ,M_発注分類.店舗CD "
            xSql = xSql & "      ,M_発注分類.発注分類CD "
            xSql = xSql & "      ,M_発注分類.発注分類名称 "
            '発注分類表示制御使用ﾌﾗｸﾞ_部門=0
            If vHattyuhyojiseigyoflg = 0 Then
                xSql = xSql & "      ,M_部門_TMP3.部門CD "
            Else
                xSql = xSql & "      ,M_部門発注分類選択.部門CD "
            End If
            xSql = xSql & " FROM M_発注分類 WITH(NOLOCK)"
            '発注分類表示制御使用ﾌﾗｸﾞ_部門=0
            If vHattyuhyojiseigyoflg = 0 Then
                xSql = xSql & " LEFT JOIN ( "

                xSql = xSql & " SELECT "
                xSql = xSql & "       企業CD "
                xSql = xSql & "      ,店舗CD "
                xSql = xSql & "      ,部門CD "
                xSql = xSql & "      ,部門名称 "
                xSql = xSql & " FROM M_部門 WITH(NOLOCK) "
                xSql = xSql & " WHERE "
                xSql = xSql & "     M_部門.終了日付 >= ? "
                Call xParameterList.AddVarchar(apstrTaisyoFrom, 10)
                xSql = xSql & " AND M_部門.店舗CD = ? "
                Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)
                if vTanaJissiKbn = P_CON_TANAOROSI_JISSI_TENPO_KUBUN Then
                    xSql = xSql & " UNION "
                    xSql = xSql & " SELECT DISTINCT "
                    xSql = xSql & "       企業CD "
                    xSql = xSql & "      ,店舗CD "
                    xSql = xSql & "      ,0 AS 部門CD "
                    xSql = xSql & "      ,'未設定' AS 部門名称 "
                    xSql = xSql & " FROM M_店舗 WITH(NOLOCK) "
                End If

                xSql = xSql & " ) M_部門_TMP3 "
                xSql = xSql & " ON  M_発注分類.企業CD = M_部門_TMP3.企業CD "
                xSql = xSql & " AND M_発注分類.店舗CD = M_部門_TMP3.店舗CD "
            Else
                xSql = xSql & " LEFT JOIN M_発注ｺﾝﾄﾛｰﾙ WITH(NOLOCK)"
                xSql = xSql & " ON  M_発注分類.企業CD = M_発注ｺﾝﾄﾛｰﾙ.企業CD "
                xSql = xSql & " LEFT JOIN M_部門発注分類選択 WITH(NOLOCK)"
                xSql = xSql & " ON  M_発注分類.企業CD = M_部門発注分類選択.企業CD "
                xSql = xSql & " AND M_発注分類.店舗CD = M_部門発注分類選択.店舗CD "
                xSql = xSql & " AND M_発注分類.発注分類CD = M_部門発注分類選択.発注分類CD "
                xSql = xSql & " AND M_部門発注分類選択.業店判断ﾌﾗｸﾞ = 1 "
                xSql = xSql & " AND M_部門発注分類選択.店舗CD = ? "
                Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)
            End If
            Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo2015_tuika12")
            xSql = xSql & " WHERE "
            xSql = xSql & "     M_発注分類.使用開始日 <= ? "
            Call xParameterList.AddVarchar(apstrdateKijunDate, 10)
            xSql = xSql & " AND M_発注分類.使用終了日 >= ? "
            Call xParameterList.AddVarchar(apstrdateKijunDate, 10)
            xSql = xSql & " AND M_発注分類.使用区分 IN (0, 2) "
            '発注分類表示制御使用ﾌﾗｸﾞ_部門=0
            If vHattyuhyojiseigyoflg = 0 Then
            Else
                xSql = xSql & " AND ( "
                xSql = xSql & "     ( M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ_部門 = 1 "
                xSql = xSql & "     AND M_部門発注分類選択.部門CD IS NOT NULL "
                if apintBumonCd > 0 Then
                    xSql = xSql & " AND M_部門発注分類選択.部門CD IN (?) "
                    Call xParameterList.AddNumeric(apintBumonCd, 4, 0)
            	    
                    Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo2015_tuika13")
                End If
                xSql = xSql & " ) OR ( "
                xSql = xSql & "     M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ_部門 = 0 "
                xSql = xSql & " OR  M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ_部門 IS NULL ) "
                xSql = xSql & " ) "

                Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo2015_tuika14")
            End If
            xSql = xSql & " ) AS TBL_発注分類 "
            xSql = xSql & " ON  M_ｵｰﾀﾞﾌﾞｯｸ.企業CD = TBL_発注分類.企業CD "
            xSql = xSql & " AND M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD = TBL_発注分類.店舗CD "
            '発注分類表示制御使用ﾌﾗｸﾞ_部門=0
            If vHattyuhyojiseigyoflg = 0 Then
            Else
                xSql = xSql & " AND M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = TBL_発注分類.発注分類CD "
            End If
            xSql = xSql & " INNER JOIN M_店舗 WITH(NOLOCK) "
            xSql = xSql & " ON  M_ｵｰﾀﾞﾌﾞｯｸ.企業CD = M_店舗.企業CD "
            xSql = xSql & " AND M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD = M_店舗.店舗CD "
            
            'M_業態ｵｰﾀﾞﾌﾞｯｸ            
            xSql = xSql & " UNION"
            xSql = xSql & " SELECT"
            xSql = xSql & "       M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD AS 企業CD "
            xSql = xSql & "      ,M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD AS 業態CD "
            xSql = xSql & "      ,TBL_業態発注分類.店舗CD AS 店舗CD "
            xSql = xSql & "      ,M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD AS 発注分類CD "
            xSql = xSql & "      ,M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD AS 食材CD "
            xSql = xSql & "      ,M_業態ｵｰﾀﾞﾌﾞｯｸ.優先順位 AS 優先順位 "
            xSql = xSql & "      ,M_業態ｵｰﾀﾞﾌﾞｯｸ.表示色 AS 表示色 "
            xSql = xSql & "      ,M_業態ｵｰﾀﾞﾌﾞｯｸ.ﾕｰｻﾞID AS ﾕｰｻﾞID "
            xSql = xSql & "      ,M_業態ｵｰﾀﾞﾌﾞｯｸ.更新日付 AS 更新日付 "
            xSql = xSql & "      ,M_業態ｵｰﾀﾞﾌﾞｯｸ.登録日付 AS 登録日付 "
            xSql = xSql & "      ,'(業態)' + TBL_業態発注分類.発注分類名称 AS 発注分類名称 "
            xSql = xSql & "      ,1 AS 登録区分 "
            xSql = xSql & "      ,TBL_業態発注分類.部門CD AS 部門CD "
            xSql = xSql & " FROM"
            xSql = xSql & " M_業態ｵｰﾀﾞﾌﾞｯｸ WITH(NOLOCK)"
            xSql = xSql & " INNER JOIN ( "
            xSql = xSql & "     SELECT "
            xSql = xSql & "       M_業態発注分類.企業CD "
            xSql = xSql & "      ,M_業態発注分類.業態CD "
            xSql = xSql & "      ,WK_店舗_TMP.店舗CD "
            xSql = xSql & "      ,M_業態発注分類.発注分類CD "
            xSql = xSql & "      ,M_業態発注分類.発注分類名称 "
            xSql = xSql & "      ,WK_店舗_TMP.部門CD "
            xSql = xSql & "     FROM M_業態発注分類 WITH(NOLOCK)"
            xSql = xSql & "     INNER JOIN "
            xSql = xSql & "      ( SELECT "
            xSql = xSql & "             WK_店舗.* "
            xSql = xSql & "            ,M_店舗.業態CD "
            '発注分類表示制御使用ﾌﾗｸﾞ_部門=0
            If vHattyuhyojiseigyoflg = 0 Then
                xSql = xSql & "            ,M_部門_TMP4.部門CD "
            Else
                xSql = xSql & "            ,M_部門発注分類選択.部門CD "
                xSql = xSql & "            ,M_部門発注分類選択.発注分類CD "
            End If
            xSql = xSql & "       FROM "
            xSql = xSql & "      ( " & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrTaisyoFrom, vKigyoCd, "0", xParameterList)
            xSql = xSql & "      AND 表示店舗CD = ? "
            Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)
            xSql = xSql & "      ) AS WK_店舗 "    
            xSql = xSql & "     INNER JOIN M_店舗 WITH(NOLOCK) "    
            xSql = xSql & "     ON  WK_店舗.企業CD = M_店舗.企業CD "    
            xSql = xSql & "     AND WK_店舗.店舗CD = M_店舗.店舗CD "    
            '発注分類表示制御使用ﾌﾗｸﾞ_部門=0
            If vHattyuhyojiseigyoflg = 0 Then
                xSql = xSql & "     LEFT JOIN ( "

                xSql = xSql & " SELECT "
                xSql = xSql & "       企業CD "
                xSql = xSql & "      ,店舗CD "
                xSql = xSql & "      ,部門CD "
                xSql = xSql & "      ,部門名称 "
                xSql = xSql & " FROM M_部門 WITH(NOLOCK) "
                xSql = xSql & " WHERE "
                xSql = xSql & "     M_部門.終了日付 >= ? "
                Call xParameterList.AddVarchar(apstrTaisyoFrom, 10)
                if vTanaJissiKbn = P_CON_TANAOROSI_JISSI_TENPO_KUBUN Then
                    xSql = xSql & " UNION "
                    xSql = xSql & " SELECT DISTINCT "
                    xSql = xSql & "       企業CD "
                    xSql = xSql & "      ,店舗CD "
                    xSql = xSql & "      ,0 AS 部門CD "
                    xSql = xSql & "      ,'未設定' AS 部門名称 "
                    xSql = xSql & " FROM M_店舗 WITH(NOLOCK) "
                End If

                xSql = xSql & "     ) M_部門_TMP4 "
                xSql = xSql & "     ON  WK_店舗.企業CD = M_部門_TMP4.企業CD "
                xSql = xSql & "     AND WK_店舗.店舗CD = M_部門_TMP4.店舗CD "
            Else
                xSql = xSql & "     LEFT JOIN M_発注ｺﾝﾄﾛｰﾙ WITH(NOLOCK)"
                xSql = xSql & "     ON  WK_店舗.企業CD = M_発注ｺﾝﾄﾛｰﾙ.企業CD "
                xSql = xSql & "     LEFT JOIN M_部門発注分類選択 WITH(NOLOCK)"
                xSql = xSql & "     ON  WK_店舗.企業CD = M_部門発注分類選択.企業CD "
                xSql = xSql & "     AND WK_店舗.店舗CD = M_部門発注分類選択.店舗CD "
                xSql = xSql & "     AND M_部門発注分類選択.業店判断ﾌﾗｸﾞ = 0 "
            End If
            '発注分類表示制御使用ﾌﾗｸﾞ_部門=0
            If vHattyuhyojiseigyoflg = 0 Then
            Else
                xSql = xSql & "     WHERE "
                xSql = xSql & "     ( "
                xSql = xSql & "     ( M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ_部門 = 1 "
                xSql = xSql & "     AND M_部門発注分類選択.部門CD IS NOT NULL "
                if apintBumonCd > 0 Then
                    xSql = xSql & " AND M_部門発注分類選択.部門CD IN (?) "
                    Call xParameterList.AddNumeric(apintBumonCd, 4, 0)
            	    
                    Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo2015_tuika15")
                End If
                xSql = xSql & " ) OR ( "
                xSql = xSql & "     M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ_部門 = 0 "
                xSql = xSql & " OR  M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ_部門 IS NULL ) "
                xSql = xSql & " ) "
            End If
            xSql = xSql & " ) AS WK_店舗_TMP "
            xSql = xSql & " ON  M_業態発注分類.企業CD =WK_店舗_TMP.企業CD "
            xSql = xSql & " AND M_業態発注分類.業態CD = WK_店舗_TMP.業態CD "
            '発注分類表示制御使用ﾌﾗｸﾞ_部門=0
            If vHattyuhyojiseigyoflg = 0 Then
            Else
                xSql = xSql & " AND M_業態発注分類.発注分類CD = WK_店舗_TMP.発注分類CD "
            End If
            xSql = xSql & " AND M_業態発注分類.使用開始日 <= ? "
            Call xParameterList.AddVarchar(apstrdateKijunDate, 10)
            xSql = xSql & " AND M_業態発注分類.使用終了日 >= ? "
            Call xParameterList.AddVarchar(apstrdateKijunDate, 10)
            xSql = xSql & " AND M_業態発注分類.使用区分 IN (0, 2) "

            Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo2015_tuika16")
            xSql = xSql & " ) AS TBL_業態発注分類 "
            xSql = xSql & " ON  M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD = TBL_業態発注分類.企業CD "
            xSql = xSql & " AND M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD = TBL_業態発注分類.業態CD "
            xSql = xSql & " AND M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = TBL_業態発注分類.発注分類CD "
            xSql = xSql & " ) AS TBL_店舗ｵｰﾀﾞﾌﾞｯｸ "
            xSql = xSql & " ON ( "
            xSql = xSql & "     TBL_企業店舗食材.企業CD = TBL_店舗ｵｰﾀﾞﾌﾞｯｸ.企業CD "
            xSql = xSql & " AND WK_店舗.業態CD = TBL_店舗ｵｰﾀﾞﾌﾞｯｸ.業態CD "
            xSql = xSql & " AND TBL_企業店舗食材.店舗CD = TBL_店舗ｵｰﾀﾞﾌﾞｯｸ.店舗CD "
            xSql = xSql & " AND TBL_企業店舗食材.企業食材CD = TBL_店舗ｵｰﾀﾞﾌﾞｯｸ.食材CD "
            xSql = xSql & " AND ISNULL(M_部門.部門CD, 0) = ISNULL(TBL_店舗ｵｰﾀﾞﾌﾞｯｸ.部門CD, 0) "
            xSql = xSql & " ) "

            Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo2015_tuika17")

            '----------------------
            '経費科目に関するJOIN
            '----------------------
            If apintIncludeKeihiKamokuShokuzai = P_CON_INCLUDE_KEIHI_KAMOKU_SHOKUZAI_EXCLUDE Then

                'M_科目変換設定_優先順位1
                xSql = xSql & " LEFT JOIN M_科目変換設定 AS M_科目変換設定_優先順位1 WITH(NOLOCK) "
                xSql = xSql & " ON  TBL_企業店舗食材.企業CD = M_科目変換設定_優先順位1.企業CD "
                xSql = xSql & " AND TBL_企業店舗食材.店舗CD = M_科目変換設定_優先順位1.店舗CD "
                xSql = xSql & " AND M_科目変換設定_優先順位1.部門CD = M_部門.部門CD "
                xSql = xSql & " AND TBL_企業店舗食材.大分類CD = M_科目変換設定_優先順位1.大分類CD "
                xSql = xSql & " AND TBL_企業店舗食材.中分類CD = M_科目変換設定_優先順位1.中分類CD "

                'M_科目変換設定_優先順位2
                xSql = xSql & " LEFT JOIN M_科目変換設定 AS M_科目変換設定_優先順位2 WITH(NOLOCK) "
                xSql = xSql & " ON  TBL_企業店舗食材.企業CD = M_科目変換設定_優先順位2.企業CD "
                xSql = xSql & " AND TBL_企業店舗食材.店舗CD = M_科目変換設定_優先順位2.店舗CD "
                xSql = xSql & " AND M_科目変換設定_優先順位2.部門CD = M_部門.部門CD "
                xSql = xSql & " AND TBL_企業店舗食材.大分類CD = M_科目変換設定_優先順位2.大分類CD "
                xSql = xSql & " AND M_科目変換設定_優先順位2.中分類CD = 0 "

                'M_科目変換設定_優先順位3
                xSql = xSql & " LEFT JOIN M_科目変換設定 AS M_科目変換設定_優先順位3 WITH(NOLOCK) "
                xSql = xSql & " ON  TBL_企業店舗食材.企業CD = M_科目変換設定_優先順位3.企業CD "
                xSql = xSql & " AND M_科目変換設定_優先順位3.店舗CD = 0 "
                xSql = xSql & " AND M_科目変換設定_優先順位3.部門CD = M_部門.部門CD "
                xSql = xSql & " AND TBL_企業店舗食材.大分類CD = M_科目変換設定_優先順位3.大分類CD "
                xSql = xSql & " AND TBL_企業店舗食材.中分類CD = M_科目変換設定_優先順位3.中分類CD "

                'M_科目変換設定_優先順位4
                xSql = xSql & " LEFT JOIN M_科目変換設定 AS M_科目変換設定_優先順位4 WITH(NOLOCK) "
                xSql = xSql & " ON  TBL_企業店舗食材.企業CD = M_科目変換設定_優先順位4.企業CD "
                xSql = xSql & " AND M_科目変換設定_優先順位4.店舗CD = 0 "
                xSql = xSql & " AND M_科目変換設定_優先順位4.部門CD = M_部門.部門CD "
                xSql = xSql & " AND TBL_企業店舗食材.大分類CD = M_科目変換設定_優先順位4.大分類CD "
                xSql = xSql & " AND M_科目変換設定_優先順位4.中分類CD = 0 "

                'M_科目
                xSql = xSql & " LEFT JOIN M_科目 WITH(NOLOCK)"
                xSql = xSql & " ON  TBL_企業店舗食材.企業CD = M_科目.企業CD "
                xSql = xSql & " AND ISNULL(M_科目変換設定_優先順位1.変換後科目CD "
                xSql = xSql & "    ,ISNULL(M_科目変換設定_優先順位2.変換後科目CD "
                xSql = xSql & "    ,ISNULL(M_科目変換設定_優先順位3.変換後科目CD "
                xSql = xSql & "    ,ISNULL(M_科目変換設定_優先順位4.変換後科目CD "
                xSql = xSql & "    ,M_大分類.科目CD)))) = M_科目.科目CD "
        	    
                Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo2015_tuika18")
            End If
    
            '----------------------
            '動きのある食材に関するJOIN
            '----------------------
            if apblnFilterNoUseShokuzai = 1 Then    
                '検索条件部（基準日）の年月＝G_在庫F.年月
                if left(apstrdateKijunDate, 7) = left(DateAdd("m",1,vStrShimeYMD), 7)  Then
                    xSql = xSql & " LEFT JOIN G_在庫F WITH(NOLOCK)"
                    xSql = xSql & " ON  TBL_企業店舗食材.企業CD = G_在庫F.企業CD "
                    xSql = xSql & " AND TBL_企業店舗食材.店舗CD = G_在庫F.店舗CD "
                    xSql = xSql & " AND ISNULL(M_部門.部門CD,0) = G_在庫F.部門CD "
                    xSql = xSql & " AND TBL_企業店舗食材.企業食材CD = G_在庫F.企業食材CD "
        	    
                    Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo2015_tuika19")
                    '検索条件部（過去□ヶ月）>1の場合
                    if apintMonthOfNoUseForFilter = 1 Then
                        xSql = xSql & " AND G_在庫F.年月 = ? "
                        Call xParameterList.AddVarchar(apstrGatsudo, 7)
                        xSql = xSql & " AND ( " 
                        xSql = xSql & "       G_在庫F.当月仕入入庫数 <> 0 " 
                        xSql = xSql & " OR    G_在庫F.当月本部移動入庫数 <> 0 "
                        xSql = xSql & " OR    G_在庫F.当月移動入庫数 <> 0 "
                        xSql = xSql & " OR    G_在庫F.当月移動出庫数 <> 0 "
                        xSql = xSql & " OR    G_在庫F.当月売上出庫数 <> 0"
                        xSql = xSql & " OR    G_在庫F.当月入力出庫数 <> 0"
                        xSql = xSql & " OR    G_在庫F.当月ﾒﾆｭｰ廃棄数 <> 0"
                        xSql = xSql & " OR    G_在庫F.当月食材廃棄数 <> 0"
                        xSql = xSql & " OR    G_在庫F.当月棚卸出庫数 <> 0"
                        xSql = xSql & " OR    G_在庫F.当月生産出庫数 <> 0"
                        xSql = xSql & " OR    G_在庫F.当月生産入庫数 <> 0"
                        xSql = xSql & " OR    G_在庫F.前月末棚卸数 <> 0 ) "
        	    
                        Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo2015_tuika20")
                    End If
                    '検索条件部（過去□ヶ月）>1の場合
                    if apintMonthOfNoUseForFilter > 1 Then
                        if apintMonthOfNoUseForFilter = 2 Then
                            xSql = xSql & " AND ( "
                            xSql = xSql & " G_在庫F.年月 = ? "
                            Call xParameterList.AddVarchar(apstrGatsudo, 7)
                            xSql = xSql & " AND ( "
                            xSql = xSql & "       G_在庫F.当月仕入入庫数 <> 0 "
                            xSql = xSql & " OR    G_在庫F.当月本部移動入庫数 <> 0 "
                            xSql = xSql & " OR    G_在庫F.当月移動入庫数 <> 0 "
                            xSql = xSql & " OR    G_在庫F.当月移動出庫数 <> 0 "
                            xSql = xSql & " OR    G_在庫F.当月売上出庫数 <> 0"
                            xSql = xSql & " OR    G_在庫F.当月入力出庫数 <> 0"
                            xSql = xSql & " OR    G_在庫F.当月ﾒﾆｭｰ廃棄数 <> 0"
                            xSql = xSql & " OR    G_在庫F.当月食材廃棄数 <> 0"
                            xSql = xSql & " OR    G_在庫F.当月棚卸出庫数 <> 0"
                            xSql = xSql & " OR    G_在庫F.当月生産出庫数 <> 0"
                            xSql = xSql & " OR    G_在庫F.当月生産入庫数 <> 0"
                            xSql = xSql & " OR    G_在庫F.前月末棚卸数 <> 0 ) "
                            xSql = xSql & " ) "
                            xSql = xSql & " LEFT JOIN ( SELECT DISTINCT "
                            xSql = xSql & "         G_在庫履歴F.企業CD "
                            xSql = xSql & "        ,G_在庫履歴F.店舗CD "
                            xSql = xSql & "        ,G_在庫履歴F.部門CD "
                            xSql = xSql & "        ,G_在庫履歴F.企業食材CD "
                            xSql = xSql & "        FROM G_在庫履歴F WITH(NOLOCK, INDEX(ID_S_G_在庫履歴F))"
                            xSql = xSql & "         WHERE G_在庫履歴F.年月 >= ? "
                            dtkijunbiStart = DateAdd("m",-CLng(apintMonthOfNoUseForFilter)+1,apstrGatsudo)
                            dtkijunbiEnd = DateAdd("m",-1,apstrGatsudo)
                            Call xParameterList.AddVarchar(left(dtkijunbiStart, 7), 10)
                            xSql = xSql & " AND ( "
                            xSql = xSql & "       G_在庫履歴F.当月仕入入庫数 <> 0 "
                            xSql = xSql & " OR    G_在庫履歴F.当月本部移動入庫数 <> 0 "
                            xSql = xSql & " OR    G_在庫履歴F.当月移動入庫数 <> 0 "
                            xSql = xSql & " OR    G_在庫履歴F.当月移動出庫数 <> 0 "
                            xSql = xSql & " OR    G_在庫履歴F.当月売上出庫数 <> 0"
                            xSql = xSql & " OR    G_在庫履歴F.当月入力出庫数 <> 0"
                            xSql = xSql & " OR    G_在庫履歴F.当月ﾒﾆｭｰ廃棄数 <> 0"
                            xSql = xSql & " OR    G_在庫履歴F.当月食材廃棄数 <> 0"
                            xSql = xSql & " OR    G_在庫履歴F.当月棚卸出庫数 <> 0"
                            xSql = xSql & " OR    G_在庫履歴F.当月生産出庫数 <> 0"
                            xSql = xSql & " OR    G_在庫履歴F.当月生産入庫数 <> 0"
                            xSql = xSql & " OR    G_在庫履歴F.前月末棚卸数 <> 0 ) "
                            xSql = xSql & " ) TBL_在庫履歴F "
                            xSql = xSql & " ON  TBL_企業店舗食材.企業CD = TBL_在庫履歴F.企業CD "
                            xSql = xSql & " AND TBL_企業店舗食材.店舗CD = TBL_在庫履歴F.店舗CD "
                            xSql = xSql & " AND ISNULL(M_部門.部門CD,0) = TBL_在庫履歴F.部門CD "
                            xSql = xSql & " AND TBL_企業店舗食材.企業食材CD = TBL_在庫履歴F.企業食材CD "
        	    
                            Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo2015_tuika21")
                        End If
                        if apintMonthOfNoUseForFilter > 2 Then
                            xSql = xSql & " AND ( G_在庫F.年月 = ? "
                            Call xParameterList.AddVarchar(apstrGatsudo, 7)
                            xSql = xSql & " AND ( "
                            xSql = xSql & "       G_在庫F.当月仕入入庫数 <> 0 "
                            xSql = xSql & " OR    G_在庫F.当月本部移動入庫数 <> 0 "
                            xSql = xSql & " OR    G_在庫F.当月移動入庫数 <> 0 "
                            xSql = xSql & " OR    G_在庫F.当月移動出庫数 <> 0 "
                            xSql = xSql & " OR    G_在庫F.当月売上出庫数 <> 0"
                            xSql = xSql & " OR    G_在庫F.当月入力出庫数 <> 0"
                            xSql = xSql & " OR    G_在庫F.当月ﾒﾆｭｰ廃棄数 <> 0"
                            xSql = xSql & " OR    G_在庫F.当月食材廃棄数 <> 0"
                            xSql = xSql & " OR    G_在庫F.当月棚卸出庫数 <> 0"
                            xSql = xSql & " OR    G_在庫F.当月生産出庫数 <> 0"
                            xSql = xSql & " OR    G_在庫F.当月生産入庫数 <> 0"
                            xSql = xSql & " OR    G_在庫F.前月末棚卸数 <> 0 ) "
                            xSql = xSql & " ) "
                            xSql = xSql & " LEFT JOIN ( SELECT DISTINCT "
                            xSql = xSql & "         G_在庫履歴F.企業CD "
                            xSql = xSql & "        ,G_在庫履歴F.店舗CD "
                            xSql = xSql & "        ,G_在庫履歴F.部門CD "
                            xSql = xSql & "        ,G_在庫履歴F.企業食材CD "
                            xSql = xSql & "        FROM G_在庫履歴F WITH(NOLOCK, INDEX(ID_S_G_在庫履歴F))"
                            xSql = xSql & "         WHERE G_在庫履歴F.年月 >= ? "
                            dtkijunbiStart = DateAdd("m",-CLng(apintMonthOfNoUseForFilter)+1,apstrGatsudo)
                            dtkijunbiEnd = DateAdd("m",-1,apstrGatsudo)
                            Call xParameterList.AddVarchar(left(dtkijunbiStart, 7), 10)
                            xSql = xSql & " AND ( "
                            xSql = xSql & "       G_在庫履歴F.当月仕入入庫数 <> 0 "
                            xSql = xSql & " OR    G_在庫履歴F.当月本部移動入庫数 <> 0 "
                            xSql = xSql & " OR    G_在庫履歴F.当月移動入庫数 <> 0 "
                            xSql = xSql & " OR    G_在庫履歴F.当月移動出庫数 <> 0 "
                            xSql = xSql & " OR    G_在庫履歴F.当月売上出庫数 <> 0"
                            xSql = xSql & " OR    G_在庫履歴F.当月入力出庫数 <> 0"
                            xSql = xSql & " OR    G_在庫履歴F.当月ﾒﾆｭｰ廃棄数 <> 0"
                            xSql = xSql & " OR    G_在庫履歴F.当月食材廃棄数 <> 0"
                            xSql = xSql & " OR    G_在庫履歴F.当月棚卸出庫数 <> 0"
                            xSql = xSql & " OR    G_在庫履歴F.当月生産出庫数 <> 0"
                            xSql = xSql & " OR    G_在庫履歴F.当月生産入庫数 <> 0"
                            xSql = xSql & " OR    G_在庫履歴F.前月末棚卸数 <> 0 ) "
                            xSql = xSql & " ) TBL_在庫履歴F "
                            xSql = xSql & " ON  TBL_企業店舗食材.企業CD = TBL_在庫履歴F.企業CD "
                            xSql = xSql & " AND TBL_企業店舗食材.店舗CD = TBL_在庫履歴F.店舗CD "
                            xSql = xSql & " AND ISNULL(M_部門.部門CD,0) = TBL_在庫履歴F.部門CD "
                            xSql = xSql & " AND TBL_企業店舗食材.企業食材CD = TBL_在庫履歴F.企業食材CD "
        	    
                            Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo2015_tuika22")
                        End If
                    End If
                End If
                '検索条件部（基準日）の年月＞G_在庫F.年月
                if left(apstrdateKijunDate, 7) > left(DateAdd("m",1,vStrShimeYMD), 7)  Then
                    xSql = xSql & " LEFT JOIN G_在庫F WITH(NOLOCK) "
                    xSql = xSql & " ON  TBL_企業店舗食材.企業CD = G_在庫F.企業CD "
                    xSql = xSql & " AND TBL_企業店舗食材.店舗CD = G_在庫F.店舗CD "
                    xSql = xSql & " AND ISNULL(M_部門.部門CD,0) = G_在庫F.部門CD "
                    xSql = xSql & " AND TBL_企業店舗食材.企業食材CD = G_在庫F.企業食材CD "
        	    
                    Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo2015_tuika23")
                    '検索条件部（過去□ヶ月）>1の場合
                    if apintMonthOfNoUseForFilter = 1 Then
                        xSql = xSql & " AND ( G_在庫F.年月 = ? "
                        Call xParameterList.AddVarchar(left(DateAdd("m",-1,apstrGatsudo), 7), 7)
                        xSql = xSql & " AND ( "
                        xSql = xSql & "       G_在庫F.翌月仕入入庫数 <> 0 "
                        xSql = xSql & " OR    G_在庫F.翌月本部移動入庫数 <> 0 "
                        xSql = xSql & " OR    G_在庫F.翌月移動入庫数 <> 0 "
                        xSql = xSql & " OR    G_在庫F.翌月移動出庫数 <> 0 "
                        xSql = xSql & " OR    G_在庫F.翌月売上出庫数 <> 0"
                        xSql = xSql & " OR    G_在庫F.翌月入力出庫数 <> 0"
                        xSql = xSql & " OR    G_在庫F.翌月ﾒﾆｭｰ廃棄数 <> 0"
                        xSql = xSql & " OR    G_在庫F.翌月食材廃棄数 <> 0"
                        xSql = xSql & " OR    G_在庫F.翌月棚卸出庫数 <> 0"
                        xSql = xSql & " OR    G_在庫F.翌月生産出庫数 <> 0"
                        xSql = xSql & " OR    G_在庫F.翌月生産入庫数 <> 0"
                        xSql = xSql & " OR    G_在庫F.当月末棚卸数 <> 0 )) "
        	    
                        Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo2015_tuika24")
                    End If
                    '検索条件部（過去□ヶ月）>1の場合
                    if apintMonthOfNoUseForFilter > 1 Then
                        if apintMonthOfNoUseForFilter = 2 Then
                            xSql = xSql & " AND (( "
                            xSql = xSql & " G_在庫F.年月 = ? "
                            Call xParameterList.AddVarchar(left(DateAdd("m",-1,apstrGatsudo), 7), 7)
                            xSql = xSql & " AND ( "
                            xSql = xSql & "       G_在庫F.翌月仕入入庫数 <> 0 "
                            xSql = xSql & " OR    G_在庫F.翌月本部移動入庫数 <> 0 "
                            xSql = xSql & " OR    G_在庫F.翌月移動入庫数 <> 0 "
                            xSql = xSql & " OR    G_在庫F.翌月移動出庫数 <> 0 "
                            xSql = xSql & " OR    G_在庫F.翌月売上出庫数 <> 0"
                            xSql = xSql & " OR    G_在庫F.翌月入力出庫数 <> 0"
                            xSql = xSql & " OR    G_在庫F.翌月ﾒﾆｭｰ廃棄数 <> 0"
                            xSql = xSql & " OR    G_在庫F.翌月食材廃棄数 <> 0"
                            xSql = xSql & " OR    G_在庫F.翌月棚卸出庫数 <> 0"
                            xSql = xSql & " OR    G_在庫F.翌月生産出庫数 <> 0"
                            xSql = xSql & " OR    G_在庫F.翌月生産入庫数 <> 0"
                            xSql = xSql & " OR    G_在庫F.当月末棚卸数 <> 0 ) "
                            xSql = xSql & " ) "
                            xSql = xSql & " OR ( "
                            xSql = xSql & " G_在庫F.年月 = ? "
                            Call xParameterList.AddVarchar(left(DateAdd("m",-1,apstrGatsudo), 7), 7)
                            xSql = xSql & " AND ( "
                            xSql = xSql & "       G_在庫F.当月仕入入庫数 <> 0 "
                            xSql = xSql & " OR    G_在庫F.当月本部移動入庫数 <> 0 "
                            xSql = xSql & " OR    G_在庫F.当月移動入庫数 <> 0 "
                            xSql = xSql & " OR    G_在庫F.当月移動出庫数 <> 0 "
                            xSql = xSql & " OR    G_在庫F.当月売上出庫数 <> 0"
                            xSql = xSql & " OR    G_在庫F.当月入力出庫数 <> 0"
                            xSql = xSql & " OR    G_在庫F.当月ﾒﾆｭｰ廃棄数 <> 0"
                            xSql = xSql & " OR    G_在庫F.当月食材廃棄数 <> 0"
                            xSql = xSql & " OR    G_在庫F.当月棚卸出庫数 <> 0"
                            xSql = xSql & " OR    G_在庫F.当月生産出庫数 <> 0"
                            xSql = xSql & " OR    G_在庫F.当月生産入庫数 <> 0"
                            xSql = xSql & " OR    G_在庫F.前月末棚卸数 <> 0 ) "
                            xSql = xSql & " )) "
        	    
                            Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo2015_tuika25")
                        End If            
                        if apintMonthOfNoUseForFilter > 2 Then
                            xSql = xSql & " AND (( G_在庫F.年月 = ? "
                            Call xParameterList.AddVarchar(left(DateAdd("m",-1,apstrGatsudo), 7), 7)
                            xSql = xSql & " AND ( "
                            xSql = xSql & "       G_在庫F.翌月仕入入庫数 <> 0 "
                            xSql = xSql & " OR    G_在庫F.翌月本部移動入庫数 <> 0 "
                            xSql = xSql & " OR    G_在庫F.翌月移動入庫数 <> 0 "
                            xSql = xSql & " OR    G_在庫F.翌月移動出庫数 <> 0 "
                            xSql = xSql & " OR    G_在庫F.翌月売上出庫数 <> 0"
                            xSql = xSql & " OR    G_在庫F.翌月入力出庫数 <> 0"
                            xSql = xSql & " OR    G_在庫F.翌月ﾒﾆｭｰ廃棄数 <> 0"
                            xSql = xSql & " OR    G_在庫F.翌月食材廃棄数 <> 0"
                            xSql = xSql & " OR    G_在庫F.翌月棚卸出庫数 <> 0"
                            xSql = xSql & " OR    G_在庫F.翌月生産出庫数 <> 0"
                            xSql = xSql & " OR    G_在庫F.翌月生産入庫数 <> 0"
                            xSql = xSql & " OR    G_在庫F.当月末棚卸数 <> 0 )) "
                            xSql = xSql & " OR ( G_在庫F.年月 = ? "
                            Call xParameterList.AddVarchar(left(DateAdd("m",-1,apstrGatsudo), 7), 7)
                            xSql = xSql & " AND ( "
                            xSql = xSql & "       G_在庫F.当月仕入入庫数 <> 0 "
                            xSql = xSql & " OR    G_在庫F.当月本部移動入庫数 <> 0 "
                            xSql = xSql & " OR    G_在庫F.当月移動入庫数 <> 0 "
                            xSql = xSql & " OR    G_在庫F.当月移動出庫数 <> 0 "
                            xSql = xSql & " OR    G_在庫F.当月売上出庫数 <> 0"
                            xSql = xSql & " OR    G_在庫F.当月入力出庫数 <> 0"
                            xSql = xSql & " OR    G_在庫F.当月ﾒﾆｭｰ廃棄数 <> 0"
                            xSql = xSql & " OR    G_在庫F.当月食材廃棄数 <> 0"
                            xSql = xSql & " OR    G_在庫F.当月棚卸出庫数 <> 0"
                            xSql = xSql & " OR    G_在庫F.当月生産出庫数 <> 0"
                            xSql = xSql & " OR    G_在庫F.当月生産入庫数 <> 0"
                            xSql = xSql & " OR    G_在庫F.前月末棚卸数 <> 0 ) "
                            xSql = xSql & " )) "
                            xSql = xSql & " LEFT JOIN ( SELECT DISTINCT "
                            xSql = xSql & "         G_在庫履歴F.企業CD "
                            xSql = xSql & "        ,G_在庫履歴F.店舗CD "
                            xSql = xSql & "        ,G_在庫履歴F.部門CD "
                            xSql = xSql & "        ,G_在庫履歴F.企業食材CD "
                            xSql = xSql & "        FROM G_在庫履歴F WITH(NOLOCK, INDEX(ID_S_G_在庫履歴F))"
                            xSql = xSql & "         WHERE G_在庫履歴F.年月 >= ? "
                            dtkijunbiStart = DateAdd("m",-CLng(apintMonthOfNoUseForFilter)+1,apstrGatsudo)
                            dtkijunbiEnd = DateAdd("m",-1,apstrGatsudo)
                            Call xParameterList.AddVarchar(left(dtkijunbiStart, 7), 10)
                            xSql = xSql & " AND ( "
                            xSql = xSql & "       G_在庫履歴F.当月仕入入庫数 <> 0 "
                            xSql = xSql & " OR    G_在庫履歴F.当月本部移動入庫数 <> 0 "
                            xSql = xSql & " OR    G_在庫履歴F.当月移動入庫数 <> 0 "
                            xSql = xSql & " OR    G_在庫履歴F.当月移動出庫数 <> 0 "
                            xSql = xSql & " OR    G_在庫履歴F.当月売上出庫数 <> 0"
                            xSql = xSql & " OR    G_在庫履歴F.当月入力出庫数 <> 0"
                            xSql = xSql & " OR    G_在庫履歴F.当月ﾒﾆｭｰ廃棄数 <> 0"
                            xSql = xSql & " OR    G_在庫履歴F.当月食材廃棄数 <> 0"
                            xSql = xSql & " OR    G_在庫履歴F.当月棚卸出庫数 <> 0"
                            xSql = xSql & " OR    G_在庫履歴F.当月生産出庫数 <> 0"
                            xSql = xSql & " OR    G_在庫履歴F.当月生産入庫数 <> 0"
                            xSql = xSql & " OR    G_在庫履歴F.前月末棚卸数 <> 0 ) "
                            xSql = xSql & " ) TBL_在庫履歴F "
                            xSql = xSql & " ON  TBL_企業店舗食材.企業CD = TBL_在庫履歴F.企業CD "
                            xSql = xSql & " AND TBL_企業店舗食材.店舗CD = TBL_在庫履歴F.店舗CD "
                            xSql = xSql & " AND ISNULL(M_部門.部門CD,0) = TBL_在庫履歴F.部門CD "
                            xSql = xSql & " AND TBL_企業店舗食材.企業食材CD = TBL_在庫履歴F.企業食材CD "
        	    
                            Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo2015_tuika26")
                        End If            
                    End If
                End If
            End If
            xSql = xSql & " LEFT JOIN M_店舗別食材終了日設定 WITH(NOLOCK) "
            xSql = xSql & " ON  TBL_企業店舗食材.企業CD = M_店舗別食材終了日設定.企業CD "
            xSql = xSql & " AND TBL_企業店舗食材.店舗CD = M_店舗別食材終了日設定.店舗CD "
            xSql = xSql & " AND TBL_企業店舗食材.企業食材CD = M_店舗別食材終了日設定.企業食材CD "
            xSql = xSql & " LEFT JOIN M_業態別食材終了日設定 WITH(NOLOCK) "
            xSql = xSql & " ON  M_業態別食材終了日設定.企業CD = TBL_企業店舗食材.企業CD "
            xSql = xSql & " AND M_業態別食材終了日設定.業態CD = TBL_企業店舗食材.業態CD "
            xSql = xSql & " AND M_業態別食材終了日設定.企業食材CD = TBL_企業店舗食材.企業食材CD "
            
            'WHERE句
            xSql = xSql & " WHERE "
            '発注分類未設定食材の抽出
            xSql = xSql & " ( TBL_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = 0 "
            xSql = xSql & " OR "
            xSql = xSql & " TBL_店舗ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IS NULL ) "

            '動きのある食材を表示
            If apblnFilterNoUseShokuzai = 1 Then
                xSql = xSql & " AND ( "
                xSql = xSql & "     G_在庫F.企業CD IS NOT NULL "
                if apintMonthOfNoUseForFilter > 1 Then
                    if left(apstrGatsudo, 7) > left(DateAdd("m",1,vStrShimeYMD), 7) and apintMonthOfNoUseForFilter = 2 Then
                        '2ヶ月以内の動き表示は在庫履歴は見ない
                    else
                        '2ヶ月以降の動き表示は在庫履歴は見る
                        xSql = xSql & " OR  TBL_在庫履歴F.企業CD IS NOT NULL "
        	    
                        Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo2015_tuika27")
                    end if
                End If    
                xSql = xSql & " ) "
            End If    
            
            xSql = xSql & " ) TBL_理論在庫 "

            'WHERE句
            xSql = xSql & " WHERE "
            xSql = xSql & "       TBL_理論在庫.企業CD = ? "
            Call xParameterList.AddNumeric(vKigyoCd, 8, 0)
            xSql = xSql & " AND   TBL_理論在庫.店舗CD = ? "
            Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)

            'WHERE句(共通関数:cfGetSubQuery_TenpoShiyoShokuzai用)
            xSql = xSql & " AND   TBL_理論在庫.開始日 <= ? "
            Call xParameterList.AddVarchar(apstrdateKijunDate, 10)
            xSql = xSql & " AND   TBL_理論在庫.終了日 > ? "
            Call xParameterList.AddVarchar(apstrdateKijunDate, 10)

            'WHERE句(検索条件選択時)
            '部門CD
            If apintBumonCd = 0 Then
                '選択なし⇒条件なし
            ElseIf apintBumonCd = -1 Then
                '未設定⇒0OrNull
                xSql = xSql & " AND   (TBL_理論在庫.部門CD = 0 "
                xSql = xSql & " OR     TBL_理論在庫.部門CD IS NULL) "
        	    
                Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo2015_tuika28")
            Else
                xSql = xSql & " AND   TBL_理論在庫.部門CD = ? "
                Call xParameterList.AddNumeric(apintBumonCd, 4, 0)
        	    
                Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo2015_tuika29")
            End If
        	
            '大分類CD
            If apintDaiBunrui <> 0 Then
                xSql = xSql & " AND   TBL_理論在庫.大分類CD = ? "
                Call xParameterList.AddNumeric(apintDaiBunrui, 4, 0)
        	    
                Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo2015_tuika30")
            End If
        	
            '中分類CD
            If apintChuBunrui <> 0 Then
                xSql = xSql & " AND   TBL_理論在庫.中分類CD = ? "
                Call xParameterList.AddNumeric(apintChuBunrui, 4, 0)
        	    
                Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo2015_tuika31")
            End If
            
            '検索条件：半製品区分
            Select Case apintHanseihinKubun
            Case P_CON_HANSEIHIN_KUBUN_SHOKUZAI_ONLY
                '半製品区分(食材のみ)
                xSql = xSql & " AND (    TBL_理論在庫.[半製品区分] = 0"
                xSql = xSql & "      OR (    TBL_理論在庫.[半製品区分] = 1"
                xSql = xSql & "          AND TBL_理論在庫.[ロス管理対象区分] <> 0"
                xSql = xSql & "          AND (TBL_理論在庫.[配送区分] <> 0 OR TBL_理論在庫.[配送部門CD] <> 0)"
                xSql = xSql & "         ) "
                xSql = xSql & "      ) "

                Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201532")
            Case P_CON_HANSEIHIN_KUBUN_HANSEIHIN_ONLY
                '半製品区分(半製品のみ)
                xSql = xSql & " AND TBL_理論在庫.半製品区分 = 1 "
                xSql = xSql & " AND TBL_理論在庫.ロス管理対象区分 <> 0 "
                xSql = xSql & " AND TBL_理論在庫.配送区分 = 0"
                xSql = xSql & " AND TBL_理論在庫.配送部門CD = 0"
                Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201533")
            Case P_CON_HANSEIHIN_KUBUN_ALL
                '半製品区分(全て)
                xSql = xSql & " AND (TBL_理論在庫.半製品区分 = 0 OR TBL_理論在庫.ロス管理対象区分 <> 0) "
                Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo201534")
            End Select
            
            '経費科目食材
            If apintIncludeKeihiKamokuShokuzai	= P_CON_INCLUDE_KEIHI_KAMOKU_SHOKUZAI_EXCLUDE Then
                xSql = xSql & " AND   TBL_理論在庫.経費区分 <> 1 "
        	    
                Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo2015_tuika35")
            End If

            'ﾓﾆﾀﾛｸﾞ
            Call csSQLMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo2015_tuika", xSql, xParameterList)        

            'INSERT実行
            xParameterList.CommandTimeout = 60

            xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afCreateSVGTanaoroshiKinyuhyo2015_tuika(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
            If xResultCode <> SQL_SUCCESS Then
                apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
                Set xParameterList = Nothing
                Exit Function
            End If

        End If
    End If
    xParameterList.Clear

    '理論値を使用する場合、理論値使用区分が使用するなら理論在庫数算出
    If apintTanaorosiRironUseKubun = P_CON_TANAOROSI_RIRONTI_USE_KUBUN Then

        '---------------------------------------------
        '理論在庫値の更新
        '---------------------------------------------
        '---------------------------------------------
        '理論在庫数算出：WTG_在庫照会_食材に対象企業食材をｾｯﾄ
        '---------------------------------------------
        Set xParameterList = New ParameterList

        xSql = ""
        xSql = xSql & " INSERT INTO WTG_在庫照会_食材 "
        xSql = xSql & " ( "
        xSql = xSql & "      SESSIONID "
        xSql = xSql & "	    ,作成日時 "
        xSql = xSql & "	    ,サーバー名 "
        xSql = xSql & "	    ,企業CD "
        xSql = xSql & "	    ,企業食材CD "
        xSql = xSql & "	    ,企業食材名称 "
        xSql = xSql & "	    ,単位 "
        xSql = xSql & " ) "
        xSql = xSql & " SELECT DISTINCT "
        xSql = xSql & "      WG_棚卸記入表2015_中間.SESSIONID "
        xSql = xSql & "	    ,WG_棚卸記入表2015_中間.作成日時 "
        xSql = xSql & "	    ,WG_棚卸記入表2015_中間.サーバー名 "
        xSql = xSql & "	    ,WG_棚卸記入表2015_中間.企業CD "
        xSql = xSql & "	    ,WG_棚卸記入表2015_中間.企業食材CD "
        xSql = xSql & "	    ,WG_棚卸記入表2015_中間.企業食材名称 "
        xSql = xSql & "	    ,WG_棚卸記入表2015_中間.単位名称 "
        xSql = xSql & "	FROM "
        xSql = xSql & "	WG_棚卸記入表2015_中間 WITH(NOLOCK) "
        xSql = xSql & "	WHERE "
        xSql = xSql & "	     WG_棚卸記入表2015_中間.SESSIONID = ? "
        xSql = xSql & "	AND  WG_棚卸記入表2015_中間.作成日時 = ? "
        xSql = xSql & "	AND  WG_棚卸記入表2015_中間.ｻｰﾊﾞｰ名 = ? "
        Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID:Varchar(20)
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
        Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名:Varchar(20)

        'ﾓﾆﾀﾛｸﾞ
        Call csSQLMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo2015_rironShoku", xSql, xParameterList)        
        
        'INSERT実行
        xParameterList.CommandTimeout = 60

        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afCreateSVGTanaoroshiKinyuhyo2015_rironShoku(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
        If xResultCode <> SQL_SUCCESS Then
            apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
            Set xParameterList = Nothing
            Exit Function
        End If

        xParameterList.Clear

        '---------------------------------------------
        '理論在庫数算出：WTG_在庫照会_店舗部門に対象店舗部門をｾｯﾄ
        '---------------------------------------------
        Set xParameterList = New ParameterList

        xSql = ""
        xSql = xSql & " INSERT INTO WTG_在庫照会_店舗部門 "
        xSql = xSql & " ( "
        xSql = xSql & "      SESSIONID "
        xSql = xSql & "	    ,作成日時 "
        xSql = xSql & "	    ,サーバー名 "
        xSql = xSql & "	    ,企業CD "
        xSql = xSql & "	    ,店舗CD "
        xSql = xSql & "	    ,店舗名称 "
        xSql = xSql & "	    ,部門CD "
        xSql = xSql & "	    ,部門名称 "
        xSql = xSql & "	    ,店舗区分 "
        xSql = xSql & " ) "
        xSql = xSql & " SELECT DISTINCT "
        xSql = xSql & "      WG_棚卸記入表2015_中間.SESSIONID "
        xSql = xSql & "	    ,WG_棚卸記入表2015_中間.作成日時 "
        xSql = xSql & "	    ,WG_棚卸記入表2015_中間.サーバー名 "
        xSql = xSql & "	    ,WG_棚卸記入表2015_中間.企業CD "
        xSql = xSql & "	    ,WG_棚卸記入表2015_中間.店舗CD "
        xSql = xSql & "	    ,WG_棚卸記入表2015_中間.店舗名称 "
        xSql = xSql & "	    ,WG_棚卸記入表2015_中間.部門CD "
        xSql = xSql & "	    ,WG_棚卸記入表2015_中間.部門名称 "
        xSql = xSql & "	    ,? AS 店舗区分 "
        Call xParameterList.AddNumeric(apintTenpoKbn, 1, 0)          '店舗区分:Numeric(1)
        xSql = xSql & "	FROM "
        xSql = xSql & "	WG_棚卸記入表2015_中間 WITH(NOLOCK) "
        xSql = xSql & "	WHERE "
        xSql = xSql & "	     WG_棚卸記入表2015_中間.SESSIONID = ? "
        xSql = xSql & "	AND  WG_棚卸記入表2015_中間.作成日時 = ? "
        xSql = xSql & "	AND  WG_棚卸記入表2015_中間.ｻｰﾊﾞｰ名 = ? "
        xSql = xSql & "	AND  WG_棚卸記入表2015_中間.企業CD = ? "
        xSql = xSql & "	AND  WG_棚卸記入表2015_中間.店舗CD = ? "
        Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID:Varchar(20)
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
        Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名:Varchar(20)
        Call xParameterList.AddNumeric(vKigyoCd, 8, 0)          '企業CD:Numeric(8)
        Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4)
        
        'ﾓﾆﾀﾛｸﾞ
        Call csSQLMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo2015_rironTenpo", xSql, xParameterList)        
        
        'INSERT実行
        xParameterList.CommandTimeout = 60

        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afCreateSVGTanaoroshiKinyuhyo2015_rironTenpo(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
        If xResultCode <> SQL_SUCCESS Then
            apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
            Set xParameterList = Nothing
            Exit Function
        End If

        xParameterList.Clear
    
        '---------------------------------------------
        '理論在庫数算出：共通関数呼出し
        '---------------------------------------------
        If Not cfCalcRironZan(Session.SessionID, apstrWorkCreateDate, apstrServerName, vKigyoCd, apintTenpoCd, apstrdateKijunDate, apstrLogName, apblnConst_DebugMode) Then
            apintResultCode = cfIIf(apblnRetryPossible_ZaikoShokai, G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
            Set xParameterList = Nothing
            Exit Function
        End If

        '---------------------------------------------
        '理論在庫数算出：取得した理論在庫数をWG_棚卸記入表2015_中間に更新
        '---------------------------------------------
        Set xParameterList = New ParameterList

        xSql = ""
        xSql = xSql & " UPDATE WG_棚卸記入表2015_中間 SET "
        xSql = xSql & " 現在庫数 = WTG_在庫照会_実績.指定期間終了時理論在庫数 "
        xSql = xSql & " FROM "
        xSql = xSql & " WG_棚卸記入表2015_中間 WITH(NOLOCK) "
        xSql = xSql & " LEFT JOIN WTG_在庫照会_実績 WITH(NOLOCK) "
        xSql = xSql & " ON  WG_棚卸記入表2015_中間.SESSIONID = WTG_在庫照会_実績.SESSIONID "
        xSql = xSql & " AND WG_棚卸記入表2015_中間.作成日時 = WTG_在庫照会_実績.作成日時 "
        xSql = xSql & " AND WG_棚卸記入表2015_中間.サーバー名 = WTG_在庫照会_実績.サーバー名 "
        xSql = xSql & " AND WG_棚卸記入表2015_中間.企業CD = WTG_在庫照会_実績.企業CD "
        xSql = xSql & " AND WG_棚卸記入表2015_中間.店舗CD = WTG_在庫照会_実績.店舗CD "
        xSql = xSql & " AND WG_棚卸記入表2015_中間.部門CD = WTG_在庫照会_実績.部門CD "
        xSql = xSql & " AND WG_棚卸記入表2015_中間.企業食材CD = WTG_在庫照会_実績.企業食材CD "
        xSql = xSql & " WHERE "
        xSql = xSql & "     WG_棚卸記入表2015_中間.SESSIONID = ? "
        xSql = xSql & " AND WG_棚卸記入表2015_中間.作成日時 = ? "
        xSql = xSql & " AND WG_棚卸記入表2015_中間.ｻｰﾊﾞｰ名 = ? "
        Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
        Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバ名, varchar(20)

        'ﾓﾆﾀﾛｸﾞ
        Call csSQLMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo2015_rironUpdate", xSql, xParameterList)        
        
        'UPDATE実行
        xParameterList.CommandTimeout = 60
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afCreateSVGTanaoroshiKinyuhyo2015_rironUpdate(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
        If xResultCode <> SQL_SUCCESS Then
            apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
            Set xParameterList = Nothing
            Exit Function
        End If

    End If
    
    '---------------------------------------------
    '未設定食材を抽出後、理論在庫数>０表示の場合、０以下はSVFに渡す前に削除
    '---------------------------------------------
    If xSentakuNasiOnly <> 1 Then
        If apblnShowOnlyZaikoPositive = 1 Then
            Set xParameterList = New ParameterList
            
            xSql = ""
            xSql = xSql & " DELETE FROM WG_棚卸記入表2015_中間 "
            xSql = xSql & " WHERE SESSIONID = ?"
            xSql = xSql & " AND 作成日時 = ?"
            xSql = xSql & " AND サーバー名 = ?"
            xSql = xSql & " AND (WG_棚卸記入表2015_中間.発注分類CD = 9999 "
            xSql = xSql & " OR  WG_棚卸記入表2015_中間.発注分類CD IS NULL) "
            xSql = xSql & " AND (WG_棚卸記入表2015_中間.現在庫数 <= 0 "
            xSql = xSql & " OR WG_棚卸記入表2015_中間.現在庫数 IS NULL ) "
            Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID:Varchar(20)
            Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
            Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名:Varchar(20)

            'ﾓﾆﾀﾛｸﾞ
            Call csSQLMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo2015_delzero", xSql, xParameterList)        
            
            'DELETE実行
            xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afCreateSVGTanaoroshiKinyuhyo2015_delzero(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
            If xResultCode <> SQL_SUCCESS Then
                apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
                Set xParameterList = Nothing
                Exit Function
            End If

            xParameterList.Clear
            
        End If
    End If

    '---------------------------------------------
    '有効期限内食材の登録
    '---------------------------------------------
    xParameterList.Clear

    'SQL文
    xSql = ""
	xSql = xSql & " INSERT "
	xSql = xSql & " INTO SVG_棚卸記入表2015 ("
	xSql = xSql & "    SESSIONID"
	xSql = xSql & "   ,作成日時"
	xSql = xSql & "   ,ｻｰﾊﾞｰ名"
	xSql = xSql & "   ,企業CD"
	xSql = xSql & "   ,企業CDL"
	xSql = xSql & "   ,企業名称L"
	xSql = xSql & "   ,店舗CD"
	xSql = xSql & "   ,店舗名称"
	xSql = xSql & "   ,企業名称R"
	xSql = xSql & "   ,部門CD"
	xSql = xSql & "   ,部門名称"
	xSql = xSql & "   ,出力設定"
	xSql = xSql & "   ,登録区分"
	xSql = xSql & "   ,発注分類CD"
	xSql = xSql & "   ,発注分類名称"
	xSql = xSql & "   ,大分類CD"
	xSql = xSql & "   ,大分類名称"
	xSql = xSql & "   ,中分類CD"
	xSql = xSql & "   ,中分類名称"
	xSql = xSql & "   ,企業食材CD"
	xSql = xSql & "   ,企業食材名称"
	xSql = xSql & "   ,規格"
	xSql = xSql & "   ,入数"
	xSql = xSql & "   ,現在庫数"
	xSql = xSql & "   ,単位CD"
	xSql = xSql & "   ,単位名称"
	xSql = xSql & "   ,変換倍率"
	xSql = xSql & "   ,優先順位 "
	xSql = xSql & "   ,バーコード出力区分 "
	xSql = xSql & " ) "
	xSql = xSql & " SELECT DISTINCT "
	xSql = xSql & "    SESSIONID"
	xSql = xSql & "   ,作成日時"
	xSql = xSql & "   ,ｻｰﾊﾞｰ名"
	xSql = xSql & "   ,企業CD"
	xSql = xSql & "   ,企業CDL"
	xSql = xSql & "   ,企業名称L"
	xSql = xSql & "   ,店舗CD"
	xSql = xSql & "   ,店舗名称"
	xSql = xSql & "   ,企業名称R"
	xSql = xSql & "   ,部門CD"
	xSql = xSql & "   ,部門名称"
	xSql = xSql & "   ,出力設定"
    If apintShuturyokuTanni = P_CON_SHUTURYOKU_TANNI_TENPO_SHOKUZAI Then
        xSql = xSql & "   ,9 AS 登録区分"
	    xSql = xSql & "   ,9999 AS 発注分類CD"
        xSql = xSql & "   ,NULL AS 発注分類名称"
	Else
	    xSql = xSql & "   ,登録区分"
	    xSql = xSql & "   ,発注分類CD"
    	xSql = xSql & "   ,発注分類名称"
	End If
	xSql = xSql & "   ,大分類CD"
	xSql = xSql & "   ,大分類名称"
	xSql = xSql & "   ,中分類CD"
	xSql = xSql & "   ,中分類名称"
	xSql = xSql & "   ,企業食材CD"
	xSql = xSql & "   ,企業食材名称"
	xSql = xSql & "   ,規格"
	xSql = xSql & "   ,入数"
	xSql = xSql & "   ,現在庫数"
	xSql = xSql & "   ,単位CD"
	xSql = xSql & "   ,単位名称"
	xSql = xSql & "   ,変換倍率"
    If apintShuturyokuTanni = P_CON_SHUTURYOKU_TANNI_TENPO_SHOKUZAI Then
    	xSql = xSql & "   ,9999 AS 優先順位 "
    Else
    	xSql = xSql & "   ,優先順位 "
	End If
	xSql = xSql & "   ,バーコード出力区分 "
	xSql = xSql & " FROM "
	xSql = xSql & " WG_棚卸記入表2015_中間 WITH(NOLOCK) "
	xSql = xSql & " WHERE "
    xSql = xSql & "    ( WG_棚卸記入表2015_中間.取扱終了日_在庫 >= ? "
    Call xParameterList.AddVarchar(apstrdateKijunDate, 10)
    xSql = xSql & " OR (WG_棚卸記入表2015_中間.取扱終了日_在庫 < ? "
    Call xParameterList.AddVarchar(apstrdateKijunDate, 10)
    xSql = xSql & " AND WG_棚卸記入表2015_中間.現在庫数 > 0 )) "
    xSql = xSql & " AND WG_棚卸記入表2015_中間.SESSIONID = ? "
    xSql = xSql & " AND WG_棚卸記入表2015_中間.作成日時 = ? "
    xSql = xSql & " AND WG_棚卸記入表2015_中間.ｻｰﾊﾞｰ名 = ? "
    xSql = xSql & " AND WG_棚卸記入表2015_中間.企業CD = ? "
    xSql = xSql & " AND WG_棚卸記入表2015_中間.店舗CD = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバ名, varchar(20)
    Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '企業CD:Numeric(8)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)              '店舗CD:Numeric(4)

    'ﾓﾆﾀﾛｸﾞ
    Call csSQLMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo2015_syokuzai", xSql, xParameterList)        

    'INSERT実行
    xParameterList.CommandTimeout = 60
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afCreateSVGTanaoroshiKinyuhyo2015_syokuzai(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If

    '---------------------------------------------
    '単位用のWKテーブル(WG_棚卸記入表2015_単位)に該当単位分のレコード作成
    '---------------------------------------------
    xParameterList.Clear

    'SQL
    xSql = ""
	xSql = xSql & " INSERT "
	xSql = xSql & " INTO WG_棚卸記入表2015_単位 "
	xSql = xSql & " ( "
	xSql = xSql & "      SESSIONID "
	xSql = xSql & "     ,作成日時 "
	xSql = xSql & "     ,ｻｰﾊﾞｰ名 "
	xSql = xSql & "     ,企業CD "
    xSql = xSql & "     ,企業CDL"
    xSql = xSql & "     ,企業名称L"
    xSql = xSql & "     ,店舗CD"
    xSql = xSql & "     ,店舗名称"
    xSql = xSql & "     ,企業名称R"
    xSql = xSql & "     ,部門CD"
    xSql = xSql & "     ,部門名称"
    xSql = xSql & "     ,出力設定"
    xSql = xSql & "     ,登録区分"
    xSql = xSql & "     ,発注分類CD"
    xSql = xSql & "     ,発注分類名称"
    xSql = xSql & "     ,大分類CD"
    xSql = xSql & "     ,大分類名称"
    xSql = xSql & "     ,中分類CD"
    xSql = xSql & "     ,中分類名称"
    xSql = xSql & "     ,企業食材CD"
    xSql = xSql & "     ,企業食材名称"
    xSql = xSql & "     ,食材先頭ﾌﾗｸﾞ"
    xSql = xSql & "     ,食材行番号"
    xSql = xSql & "     ,規格"
    xSql = xSql & "     ,入数"
    xSql = xSql & "     ,現在庫数"
    xSql = xSql & "     ,変換倍率"
    xSql = xSql & "     ,単位CD"
    xSql = xSql & "     ,単位名称"
    xSql = xSql & "     ,優先順位"
    xSql = xSql & "     ,バーコード出力区分"
	xSql = xSql & " ) "
    xSql = xSql & " SELECT "
    xSql = xSql & "      SVG_棚卸記入表2015.SESSIONID "
    xSql = xSql & "     ,SVG_棚卸記入表2015.作成日時 "
    xSql = xSql & "     ,SVG_棚卸記入表2015.サーバー名 "
    xSql = xSql & "     ,SVG_棚卸記入表2015.企業CD "
    xSql = xSql & "     ,SVG_棚卸記入表2015.企業CDL "
    xSql = xSql & "     ,SVG_棚卸記入表2015.企業名称L "
    xSql = xSql & "     ,SVG_棚卸記入表2015.店舗CD "
    xSql = xSql & "     ,SVG_棚卸記入表2015.店舗名称 "
    xSql = xSql & "     ,SVG_棚卸記入表2015.企業名称R "
    xSql = xSql & "     ,SVG_棚卸記入表2015.部門CD "
    xSql = xSql & "     ,SVG_棚卸記入表2015.部門名称 "
    xSql = xSql & "     ,SVG_棚卸記入表2015.出力設定 "
    xSql = xSql & "     ,SVG_棚卸記入表2015.登録区分 "
    xSql = xSql & "     ,SVG_棚卸記入表2015.発注分類CD "
    xSql = xSql & "     ,SVG_棚卸記入表2015.発注分類名称 "
    xSql = xSql & "     ,SVG_棚卸記入表2015.大分類CD "
    xSql = xSql & "     ,SVG_棚卸記入表2015.大分類名称 "
    xSql = xSql & "     ,SVG_棚卸記入表2015.中分類CD "
    xSql = xSql & "     ,SVG_棚卸記入表2015.中分類名称 "
    xSql = xSql & "     ,SVG_棚卸記入表2015.企業食材CD "
    xSql = xSql & "     ,SVG_棚卸記入表2015.企業食材名称 "
    xSql = xSql & "     ,SVG_棚卸記入表2015.食材先頭ﾌﾗｸﾞ "
    xSql = xSql & "     ,SVG_棚卸記入表2015.食材行番号 "
    xSql = xSql & "     ,SVG_棚卸記入表2015.規格 "
    xSql = xSql & "     ,SVG_棚卸記入表2015.入数 "
    xSql = xSql & "     ,SVG_棚卸記入表2015.現在庫数 "
    xSql = xSql & "     ,ISNULL(SVG_棚卸記入表2015.変換倍率, 0) "
    xSql = xSql & "     ,ISNULL(SVG_棚卸記入表2015.単位CD, 0) "
    xSql = xSql & "     ,M_単位.単位名称 "
    xSql = xSql & "     ,SVG_棚卸記入表2015.優先順位 "
    xSql = xSql & "     ,SVG_棚卸記入表2015.バーコード出力区分 "
    xSql = xSql & " FROM "
    xSql = xSql & "      ( "
	'単価単位-A
	If CLng(vTankaKbn)=1 then
	    xSql = xSql & " SELECT "
        xSql = xSql & "      SVG_棚卸記入表2015.SESSIONID "
        xSql = xSql & "     ,SVG_棚卸記入表2015.作成日時 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.サーバー名 "
	    xSql = xSql & "     ,SVG_棚卸記入表2015.企業CD "
        xSql = xSql & "     ,SVG_棚卸記入表2015.企業CDL "
        xSql = xSql & "     ,SVG_棚卸記入表2015.企業名称L "
        xSql = xSql & "     ,SVG_棚卸記入表2015.店舗CD "
        xSql = xSql & "     ,SVG_棚卸記入表2015.店舗名称 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.企業名称R "
        xSql = xSql & "     ,SVG_棚卸記入表2015.部門CD "
        xSql = xSql & "     ,SVG_棚卸記入表2015.部門名称 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.出力設定 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.登録区分 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.発注分類CD "
        xSql = xSql & "     ,SVG_棚卸記入表2015.発注分類名称 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.大分類CD "
        xSql = xSql & "     ,SVG_棚卸記入表2015.大分類名称 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.中分類CD "
        xSql = xSql & "     ,SVG_棚卸記入表2015.中分類名称 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.企業食材CD "
        xSql = xSql & "     ,SVG_棚卸記入表2015.企業食材名称 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.食材先頭ﾌﾗｸﾞ "
        xSql = xSql & "     ,SVG_棚卸記入表2015.食材行番号 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.規格 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.入数 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.現在庫数 "
	    xSql = xSql & "     ,1 AS 変換倍率 "
	    xSql = xSql & "     ,CASE WHEN (TBL_企業店舗食材_TMP1.半製品区分 = 1) OR (TBL_企業店舗食材_TMP1.配送部門CD <> 0) OR (TBL_企業店舗食材_TMP1.配送区分 <> 0)"
	    xSql = xSql & "           THEN TBL_企業店舗食材_TMP1.本部在庫単位"
	    xSql = xSql & "		      ELSE TBL_企業店舗食材_TMP1.単価単位 "
	    xSql = xSql & "      END AS 単位CD "
        xSql = xSql & "     ,SVG_棚卸記入表2015.単位名称 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.優先順位 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.バーコード出力区分 "
	    xSql = xSql & " FROM "
	    xSql = xSql & "      SVG_棚卸記入表2015 WITH(NOLOCK) "
	    xSql = xSql & " LEFT JOIN "
        xSql = xSql & " ( " & cfGetSubQuery_TenpoShiyoShokuzai(vKigyoCd,apintTenpoCd,xObjArgument) & " ) AS TBL_企業店舗食材_TMP1 "
	    xSql = xSql & " ON  TBL_企業店舗食材_TMP1.企業CD = " & vKigyoCd
        xSql = xSql & " AND TBL_企業店舗食材_TMP1.店舗CD IN (" & apintTenpoCd & ")"    
	    xSql = xSql & " AND TBL_企業店舗食材_TMP1.企業食材CD = SVG_棚卸記入表2015.企業食材CD "
        xSql = xSql & " AND TBL_企業店舗食材_TMP1.開始日 <= ? "
        Call xParameterList.AddVarchar(apstrdateKijunDate, 10)
        xSql = xSql & " AND TBL_企業店舗食材_TMP1.終了日 > ? "
        Call xParameterList.AddVarchar(apstrdateKijunDate, 10)
	    xSql = xSql & " INNER JOIN M_在庫ｺﾝﾄﾛｰﾙ WITH(NOLOCK) "
	    xSql = xSql & " ON TBL_企業店舗食材_TMP1.企業CD = M_在庫ｺﾝﾄﾛｰﾙ.企業CD"
	    xSql = xSql & " WHERE "
	    xSql = xSql & "     M_在庫ｺﾝﾄﾛｰﾙ.単価単位使用区分 = 1"
        xSql = xSql & " AND SVG_棚卸記入表2015.SESSIONID = ? "
        xSql = xSql & " AND SVG_棚卸記入表2015.作成日時 = ? "
        xSql = xSql & " AND SVG_棚卸記入表2015.サーバー名 = ? "
        Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID:Varchar(20)
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
        Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名:Varchar(20)
	    xSql = xSql & " AND TBL_企業店舗食材_TMP1.企業CD = " & vKigyoCd
        xSql = xSql & " AND TBL_企業店舗食材_TMP1.店舗CD IN (" & apintTenpoCd & ")"    
        xSql = xSql & " AND TBL_企業店舗食材_TMP1.開始日 <= ? "
        Call xParameterList.AddVarchar(apstrdateKijunDate, 10)
        xSql = xSql & " AND TBL_企業店舗食材_TMP1.終了日 > ? "
        Call xParameterList.AddVarchar(apstrdateKijunDate, 10)
        xUnionSql=" UNION"

        Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo2015_tani01")
    End If
	'単価単位-B(単価単位使用区分が"2"の場合、棚卸単位が存在すればそちらを採用する)
	if CLng(vTankaKbn)=2 then
	    xSql = xSql & " SELECT "
        xSql = xSql & "      SVG_棚卸記入表2015.SESSIONID "
        xSql = xSql & "     ,SVG_棚卸記入表2015.作成日時 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.サーバー名 "
	    xSql = xSql & "     ,SVG_棚卸記入表2015.企業CD "
        xSql = xSql & "     ,SVG_棚卸記入表2015.企業CDL "
        xSql = xSql & "     ,SVG_棚卸記入表2015.企業名称L "
        xSql = xSql & "     ,SVG_棚卸記入表2015.店舗CD "
        xSql = xSql & "     ,SVG_棚卸記入表2015.店舗名称 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.企業名称R "
        xSql = xSql & "     ,SVG_棚卸記入表2015.部門CD "
        xSql = xSql & "     ,SVG_棚卸記入表2015.部門名称 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.出力設定 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.登録区分 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.発注分類CD "
        xSql = xSql & "     ,SVG_棚卸記入表2015.発注分類名称 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.大分類CD "
        xSql = xSql & "     ,SVG_棚卸記入表2015.大分類名称 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.中分類CD "
        xSql = xSql & "     ,SVG_棚卸記入表2015.中分類名称 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.企業食材CD "
        xSql = xSql & "     ,SVG_棚卸記入表2015.企業食材名称 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.食材先頭ﾌﾗｸﾞ "
        xSql = xSql & "     ,SVG_棚卸記入表2015.食材行番号 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.規格 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.入数 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.現在庫数 "
        xSql = xSql & "     ,CASE WHEN M_棚卸単位変換.変換後単価単位 IS NULL "
        xSql = xSql & "           THEN 1 "
        xSql = xSql & "           ELSE M_棚卸単位変換.変換倍率 "
        xSql = xSql & "           END AS 変換倍率 "
	    xSql = xSql & "     ,CASE WHEN M_棚卸単位変換.変換後単価単位 IS NULL "
	    xSql = xSql & "           THEN CASE WHEN (TBL_企業店舗食材_TMP2.半製品区分 = 1) OR (TBL_企業店舗食材_TMP2.配送部門CD <> 0) OR (TBL_企業店舗食材_TMP2.配送区分 <> 0)"
	    xSql = xSql & "			            THEN TBL_企業店舗食材_TMP2.本部在庫単位 "
	    xSql = xSql & "			            ELSE TBL_企業店舗食材_TMP2.単価単位 END  "
	    xSql = xSql & "			  ELSE M_棚卸単位変換.変換後単価単位 "
	    xSql = xSql & "			  END AS 単位CD "
        xSql = xSql & "     ,SVG_棚卸記入表2015.単位名称 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.優先順位 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.バーコード出力区分 "
	    xSql = xSql & " FROM "
	    xSql = xSql & "      SVG_棚卸記入表2015 WITH(NOLOCK) "
	    xSql = xSql & " LEFT JOIN "
        xSql = xSql & " ( " & cfGetSubQuery_TenpoShiyoShokuzai(vKigyoCd,apintTenpoCd,xObjArgument) & ") AS TBL_企業店舗食材_TMP2 "
	    xSql = xSql & " ON  TBL_企業店舗食材_TMP2.企業CD = " & vKigyoCd
        xSql = xSql & " AND TBL_企業店舗食材_TMP2.店舗CD IN (" & apintTenpoCd & ")"    
	    xSql = xSql & " AND TBL_企業店舗食材_TMP2.企業食材CD = SVG_棚卸記入表2015.企業食材CD "
        xSql = xSql & " AND TBL_企業店舗食材_TMP2.開始日 <= ? "
        Call xParameterList.AddVarchar(apstrdateKijunDate, 10)
        xSql = xSql & " AND TBL_企業店舗食材_TMP2.終了日 > ? "
        Call xParameterList.AddVarchar(apstrdateKijunDate, 10)
	    xSql = xSql & " INNER JOIN M_在庫ｺﾝﾄﾛｰﾙ WITH(NOLOCK) "
	    xSql = xSql & " ON TBL_企業店舗食材_TMP2.企業CD = M_在庫ｺﾝﾄﾛｰﾙ.企業CD"
        xSql = xSql & " LEFT JOIN M_棚卸単位変換 WITH(NOLOCK) "
        xSql = xSql & " ON  TBL_企業店舗食材_TMP2.企業CD = M_棚卸単位変換.企業CD "
        xSql = xSql & " AND TBL_企業店舗食材_TMP2.企業食材CD = M_棚卸単位変換.企業食材CD "
        xSql = xSql & " AND M_棚卸単位変換.仕入先CD = TBL_企業店舗食材_TMP2.仕入先CD "
        xSql = xSql & " AND M_棚卸単位変換.単価単位 = CASE WHEN (TBL_企業店舗食材_TMP2.半製品区分 = 1) OR (TBL_企業店舗食材_TMP2.配送部門CD <> 0) OR (TBL_企業店舗食材_TMP2.配送区分 <> 0) "
        xSql = xSql & "                                    THEN TBL_企業店舗食材_TMP2.本部在庫単位 "
        xSql = xSql & "                                    ELSE TBL_企業店舗食材_TMP2.単価単位 END "
        xSql = xSql & " AND IsNull(TBL_企業店舗食材_TMP2.業者食材CD, '') = M_棚卸単位変換.業者食材CD "
        xSql = xSql & " AND TBL_企業店舗食材_TMP2.配送部門CD = M_棚卸単位変換.配送部門CD "
	    xSql = xSql & " WHERE "
	    xSql = xSql & "     M_在庫ｺﾝﾄﾛｰﾙ.単価単位使用区分 = 2"
        xSql = xSql & " AND SVG_棚卸記入表2015.SESSIONID = ? "
        xSql = xSql & " AND SVG_棚卸記入表2015.作成日時 = ? "
        xSql = xSql & " AND SVG_棚卸記入表2015.サーバー名 = ? "
        Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID:Varchar(20)
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
        Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名:Varchar(20)
	    xSql = xSql & " AND TBL_企業店舗食材_TMP2.企業CD = " & vKigyoCd
        xSql = xSql & " AND TBL_企業店舗食材_TMP2.店舗CD IN (" & apintTenpoCd & ")"    
        xSql = xSql & " AND TBL_企業店舗食材_TMP2.開始日 <= ? "
        Call xParameterList.AddVarchar(apstrdateKijunDate, 10)
        xSql = xSql & " AND TBL_企業店舗食材_TMP2.終了日 > ? "
        Call xParameterList.AddVarchar(apstrdateKijunDate, 10)
        xUnionSql=" UNION"

        Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo2015_tani02")
    End If
	'発注単位
	if CLng(vHachuKbn)=1 then
	    xSql = xSql & xUnionSql
	    xSql = xSql & " SELECT "
        xSql = xSql & "      SVG_棚卸記入表2015.SESSIONID "
        xSql = xSql & "     ,SVG_棚卸記入表2015.作成日時 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.サーバー名 "
	    xSql = xSql & "     ,SVG_棚卸記入表2015.企業CD "
        xSql = xSql & "     ,SVG_棚卸記入表2015.企業CDL "
        xSql = xSql & "     ,SVG_棚卸記入表2015.企業名称L "
        xSql = xSql & "     ,SVG_棚卸記入表2015.店舗CD "
        xSql = xSql & "     ,SVG_棚卸記入表2015.店舗名称 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.企業名称R "
        xSql = xSql & "     ,SVG_棚卸記入表2015.部門CD "
        xSql = xSql & "     ,SVG_棚卸記入表2015.部門名称 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.出力設定 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.登録区分 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.発注分類CD "
        xSql = xSql & "     ,SVG_棚卸記入表2015.発注分類名称 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.大分類CD "
        xSql = xSql & "     ,SVG_棚卸記入表2015.大分類名称 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.中分類CD "
        xSql = xSql & "     ,SVG_棚卸記入表2015.中分類名称 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.企業食材CD "
        xSql = xSql & "     ,SVG_棚卸記入表2015.企業食材名称 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.食材先頭ﾌﾗｸﾞ "
        xSql = xSql & "     ,SVG_棚卸記入表2015.食材行番号 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.規格 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.入数 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.現在庫数 "
	    xSql = xSql & "     ,CASE WHEN (TBL_企業店舗食材_TMP3.半製品区分 = 1) OR (TBL_企業店舗食材_TMP3.配送部門CD <> 0) OR (TBL_企業店舗食材_TMP3.配送区分 <> 0) "
	    xSql = xSql & "           THEN (1 / ISNULL(CASE TBL_企業店舗食材_TMP3.本部入数 WHEN 0 THEN 1 ELSE TBL_企業店舗食材_TMP3.本部入数 END, 1)) "
	    xSql = xSql & "			  ELSE (1 / ISNULL(CASE TBL_企業店舗食材_TMP3.発注入数 WHEN 0 THEN 1 ELSE TBL_企業店舗食材_TMP3.発注入数 END, 1)) "
	    xSql = xSql & "			  END AS 変換倍率 "
	    xSql = xSql & "     ,CASE WHEN (TBL_企業店舗食材_TMP3.半製品区分 = 1) OR (TBL_企業店舗食材_TMP3.配送部門CD <> 0) OR (TBL_企業店舗食材_TMP3.配送区分 <> 0) "
	    xSql = xSql & "           THEN TBL_企業店舗食材_TMP3.本部発注単位"
	    xSql = xSql & "			  ELSE TBL_企業店舗食材_TMP3.発注単位 "
	    xSql = xSql & "			  END AS 単位CD "
        xSql = xSql & "     ,SVG_棚卸記入表2015.単位名称 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.優先順位 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.バーコード出力区分 "
	    xSql = xSql & " FROM "
	    xSql = xSql & "      SVG_棚卸記入表2015 WITH(NOLOCK) "
	    xSql = xSql & " LEFT JOIN "
        xSql = xSql & " ( " & cfGetSubQuery_TenpoShiyoShokuzai(vKigyoCd,apintTenpoCd,xObjArgument) & " ) AS TBL_企業店舗食材_TMP3 "
	    xSql = xSql & " ON  TBL_企業店舗食材_TMP3.企業CD = " & vKigyoCd
        xSql = xSql & " AND TBL_企業店舗食材_TMP3.店舗CD IN (" & apintTenpoCd & ")"    
	    xSql = xSql & " AND TBL_企業店舗食材_TMP3.企業食材CD = SVG_棚卸記入表2015.企業食材CD "
        xSql = xSql & " AND TBL_企業店舗食材_TMP3.開始日 <= ? "
        Call xParameterList.AddVarchar(apstrdateKijunDate, 10)
        xSql = xSql & " AND TBL_企業店舗食材_TMP3.終了日 > ? "
        Call xParameterList.AddVarchar(apstrdateKijunDate, 10)
	    xSql = xSql & " INNER JOIN M_在庫ｺﾝﾄﾛｰﾙ WITH(NOLOCK) "
	    xSql = xSql & " ON TBL_企業店舗食材_TMP3.企業CD = M_在庫ｺﾝﾄﾛｰﾙ.企業CD"
	    xSql = xSql & " WHERE "
	    xSql = xSql & "     M_在庫ｺﾝﾄﾛｰﾙ.発注単位使用区分 = 1"
        xSql = xSql & " AND SVG_棚卸記入表2015.SESSIONID = ? "
        xSql = xSql & " AND SVG_棚卸記入表2015.作成日時 = ? "
        xSql = xSql & " AND SVG_棚卸記入表2015.サーバー名 = ? "
        Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID:Varchar(20)
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
        Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名:Varchar(20)
	    xSql = xSql & " AND TBL_企業店舗食材_TMP3.企業CD = " & vKigyoCd
        xSql = xSql & " AND TBL_企業店舗食材_TMP3.店舗CD IN (" & apintTenpoCd & ")"    
        xSql = xSql & " AND TBL_企業店舗食材_TMP3.開始日 <= ? "
        Call xParameterList.AddVarchar(apstrdateKijunDate, 10)
        xSql = xSql & " AND TBL_企業店舗食材_TMP3.終了日 > ? "
        Call xParameterList.AddVarchar(apstrdateKijunDate, 10)
        xSql = xSql & " AND ISNULL(TBL_企業店舗食材_TMP3.発注入数, '') <> ''"

        Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo2015_tani02")
    End If
	'棚卸単位
	if CLng(vTanaKbn)=1 then
	    xSql = xSql & xUnionSql
	    xSql = xSql & " SELECT "
        xSql = xSql & "      SVG_棚卸記入表2015.SESSIONID "
        xSql = xSql & "     ,SVG_棚卸記入表2015.作成日時 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.サーバー名 "
	    xSql = xSql & "     ,SVG_棚卸記入表2015.企業CD "
        xSql = xSql & "     ,SVG_棚卸記入表2015.企業CDL "
        xSql = xSql & "     ,SVG_棚卸記入表2015.企業名称L "
        xSql = xSql & "     ,SVG_棚卸記入表2015.店舗CD "
        xSql = xSql & "     ,SVG_棚卸記入表2015.店舗名称 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.企業名称R "
        xSql = xSql & "     ,SVG_棚卸記入表2015.部門CD "
        xSql = xSql & "     ,SVG_棚卸記入表2015.部門名称 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.出力設定 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.登録区分 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.発注分類CD "
        xSql = xSql & "     ,SVG_棚卸記入表2015.発注分類名称 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.大分類CD "
        xSql = xSql & "     ,SVG_棚卸記入表2015.大分類名称 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.中分類CD "
        xSql = xSql & "     ,SVG_棚卸記入表2015.中分類名称 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.企業食材CD "
        xSql = xSql & "     ,SVG_棚卸記入表2015.企業食材名称 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.食材先頭ﾌﾗｸﾞ "
        xSql = xSql & "     ,SVG_棚卸記入表2015.食材行番号 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.規格 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.入数 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.現在庫数 "
        xSql = xSql & "     ,M_棚卸単位変換.変換倍率 AS 変換倍率 "
	    xSql = xSql & "     ,M_棚卸単位変換.変換後単価単位 AS 単位CD "
        xSql = xSql & "     ,SVG_棚卸記入表2015.単位名称 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.優先順位 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.バーコード出力区分 "
	    xSql = xSql & " FROM "
	    xSql = xSql & "      SVG_棚卸記入表2015 WITH(NOLOCK) "
	    xSql = xSql & " LEFT JOIN "
        xSql = xSql & " ( " & cfGetSubQuery_TenpoShiyoShokuzai(vKigyoCd,apintTenpoCd,xObjArgument) & " ) AS TBL_企業店舗食材_TMP4 "
	    xSql = xSql & " ON  TBL_企業店舗食材_TMP4.企業CD = " & vKigyoCd
        xSql = xSql & " AND TBL_企業店舗食材_TMP4.店舗CD IN (" & apintTenpoCd & ")"    
	    xSql = xSql & " AND TBL_企業店舗食材_TMP4.企業食材CD = SVG_棚卸記入表2015.企業食材CD "
        xSql = xSql & " AND TBL_企業店舗食材_TMP4.開始日 <= ? "
        Call xParameterList.AddVarchar(apstrdateKijunDate, 10)
        xSql = xSql & " AND TBL_企業店舗食材_TMP4.終了日 > ? "
        Call xParameterList.AddVarchar(apstrdateKijunDate, 10)
	    xSql = xSql & " INNER JOIN M_在庫ｺﾝﾄﾛｰﾙ WITH(NOLOCK) "
	    xSql = xSql & " ON TBL_企業店舗食材_TMP4.企業CD = M_在庫ｺﾝﾄﾛｰﾙ.企業CD"
        xSql = xSql & " LEFT JOIN M_棚卸単位変換 WITH(NOLOCK) "
        xSql = xSql & " ON  TBL_企業店舗食材_TMP4.企業CD = M_棚卸単位変換.企業CD "
        xSql = xSql & " AND TBL_企業店舗食材_TMP4.企業食材CD = M_棚卸単位変換.企業食材CD "
        xSql = xSql & " AND M_棚卸単位変換.仕入先CD = TBL_企業店舗食材_TMP4.仕入先CD "
        xSql = xSql & " AND M_棚卸単位変換.単価単位 = CASE WHEN (TBL_企業店舗食材_TMP4.半製品区分 = 1) OR (TBL_企業店舗食材_TMP4.配送部門CD <> 0) OR (TBL_企業店舗食材_TMP4.配送区分 <> 0) "
        xSql = xSql & "                                    THEN TBL_企業店舗食材_TMP4.本部在庫単位 "
        xSql = xSql & "                                    ELSE TBL_企業店舗食材_TMP4.単価単位 END "
        xSql = xSql & " AND IsNull(TBL_企業店舗食材_TMP4.業者食材CD, '') = M_棚卸単位変換.業者食材CD "
        xSql = xSql & " AND TBL_企業店舗食材_TMP4.配送部門CD = M_棚卸単位変換.配送部門CD "
	    xSql = xSql & " WHERE "
	    xSql = xSql & "     M_在庫ｺﾝﾄﾛｰﾙ.棚卸単位使用区分 = 1"
        xSql = xSql & " AND SVG_棚卸記入表2015.SESSIONID = ? "
        xSql = xSql & " AND SVG_棚卸記入表2015.作成日時 = ? "
        xSql = xSql & " AND SVG_棚卸記入表2015.サーバー名 = ? "
        Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID:Varchar(20)
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
        Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名:Varchar(20)
	    xSql = xSql & " AND TBL_企業店舗食材_TMP4.企業CD = " & vKigyoCd
        xSql = xSql & " AND TBL_企業店舗食材_TMP4.店舗CD IN (" & apintTenpoCd & ")"    
        xSql = xSql & " AND TBL_企業店舗食材_TMP4.開始日 <= ? "
        Call xParameterList.AddVarchar(apstrdateKijunDate, 10)
        xSql = xSql & " AND TBL_企業店舗食材_TMP4.終了日 > ? "
        Call xParameterList.AddVarchar(apstrdateKijunDate, 10)
        xSql = xSql & " AND M_棚卸単位変換.単価単位 IS NOT NULL "

        Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo2015_tani03")
    End If
	'調理単位
	if CLng(vChoriKbn)=1 then
	    xSql = xSql & xUnionSql
	    xSql = xSql & " SELECT "
        xSql = xSql & "      SVG_棚卸記入表2015.SESSIONID "
        xSql = xSql & "     ,SVG_棚卸記入表2015.作成日時 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.サーバー名 "
	    xSql = xSql & "     ,SVG_棚卸記入表2015.企業CD "
        xSql = xSql & "     ,SVG_棚卸記入表2015.企業CDL "
        xSql = xSql & "     ,SVG_棚卸記入表2015.企業名称L "
        xSql = xSql & "     ,SVG_棚卸記入表2015.店舗CD "
        xSql = xSql & "     ,SVG_棚卸記入表2015.店舗名称 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.企業名称R "
        xSql = xSql & "     ,SVG_棚卸記入表2015.部門CD "
        xSql = xSql & "     ,SVG_棚卸記入表2015.部門名称 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.出力設定 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.登録区分 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.発注分類CD "
        xSql = xSql & "     ,SVG_棚卸記入表2015.発注分類名称 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.大分類CD "
        xSql = xSql & "     ,SVG_棚卸記入表2015.大分類名称 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.中分類CD "
        xSql = xSql & "     ,SVG_棚卸記入表2015.中分類名称 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.企業食材CD "
        xSql = xSql & "     ,SVG_棚卸記入表2015.企業食材名称 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.食材先頭ﾌﾗｸﾞ "
        xSql = xSql & "     ,SVG_棚卸記入表2015.食材行番号 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.規格 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.入数 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.現在庫数 "
        xSql = xSql & "     ,TBL_企業店舗食材_TMP5.調理倍率 AS 変換倍率 "
	    xSql = xSql & "     ,TBL_企業店舗食材_TMP5.調理単位CD AS 単位CD "
        xSql = xSql & "     ,SVG_棚卸記入表2015.単位名称 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.優先順位 "
        xSql = xSql & "     ,SVG_棚卸記入表2015.バーコード出力区分 "
	    xSql = xSql & " FROM "
	    xSql = xSql & "      SVG_棚卸記入表2015 WITH(NOLOCK) "
	    xSql = xSql & " LEFT JOIN "
        xSql = xSql & " ( " & cfGetSubQuery_TenpoShiyoShokuzai(vKigyoCd,apintTenpoCd,xObjArgument) & " ) AS TBL_企業店舗食材_TMP5 "
	    xSql = xSql & " ON  TBL_企業店舗食材_TMP5.企業CD = " & vKigyoCd
        xSql = xSql & " AND TBL_企業店舗食材_TMP5.店舗CD IN (" & apintTenpoCd & ")"    
	    xSql = xSql & " AND TBL_企業店舗食材_TMP5.企業食材CD = SVG_棚卸記入表2015.企業食材CD "
        xSql = xSql & " AND TBL_企業店舗食材_TMP5.開始日 <= ? "
        Call xParameterList.AddVarchar(apstrdateKijunDate, 10)
        xSql = xSql & " AND TBL_企業店舗食材_TMP5.終了日 > ? "
        Call xParameterList.AddVarchar(apstrdateKijunDate, 10)
	    xSql = xSql & " INNER JOIN M_在庫ｺﾝﾄﾛｰﾙ WITH(NOLOCK) "
	    xSql = xSql & " ON TBL_企業店舗食材_TMP5.企業CD = M_在庫ｺﾝﾄﾛｰﾙ.企業CD"
	    xSql = xSql & " WHERE "
	    xSql = xSql & "     M_在庫ｺﾝﾄﾛｰﾙ.調理単位使用区分 = 1"
        xSql = xSql & " AND SVG_棚卸記入表2015.SESSIONID = ? "
        xSql = xSql & " AND SVG_棚卸記入表2015.作成日時 = ? "
        xSql = xSql & " AND SVG_棚卸記入表2015.サーバー名 = ? "
        Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID:Varchar(20)
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
        Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名:Varchar(20)
	    xSql = xSql & " AND TBL_企業店舗食材_TMP5.企業CD = " & vKigyoCd
        xSql = xSql & " AND TBL_企業店舗食材_TMP5.店舗CD IN (" & apintTenpoCd & ")"    
        xSql = xSql & " AND TBL_企業店舗食材_TMP5.開始日 <= ? "
        Call xParameterList.AddVarchar(apstrdateKijunDate, 10)
        xSql = xSql & " AND TBL_企業店舗食材_TMP5.終了日 > ? "
        Call xParameterList.AddVarchar(apstrdateKijunDate, 10)
        
        Call csMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo2015_tani04")
    End If
    xSql = xSql & ") AS SVG_棚卸記入表2015 "    
    xSql = xSql & " LEFT JOIN M_単位 WITH(NOLOCK) "
    xSql = xSql & " ON  M_単位.単位CD = SVG_棚卸記入表2015.単位CD "  

    'ﾓﾆﾀﾛｸﾞ
    Call csSQLMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo2015_tani", xSql, xParameterList)        

    'INSERT実行
    xParameterList.CommandTimeout = 60
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afCreateSVGTanaoroshiKinyuhyo2015_tani(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If

    xParameterList.Clear

    'cfGetSubQuery_TenpoShiyoShokuzai用パラメータクリア
    Set xObjArgument = Nothing
    
    '---------------------------------------------
    '棚卸記入表を単位毎に更新
    '---------------------------------------------
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " INSERT INTO SVG_棚卸記入表2015 "
    xSql = xSql & " (    SESSIONID"
    xSql = xSql & "     ,作成日時"
    xSql = xSql & "     ,ｻｰﾊﾞｰ名"
    xSql = xSql & "     ,企業CD"
    xSql = xSql & "     ,企業CDL"
    xSql = xSql & "     ,企業名称L"
    xSql = xSql & "     ,店舗CD"
    xSql = xSql & "     ,店舗名称"
    xSql = xSql & "     ,企業名称R"
    xSql = xSql & "     ,部門CD"
    xSql = xSql & "     ,部門名称"
    xSql = xSql & "     ,出力設定"
    xSql = xSql & "     ,登録区分"
    xSql = xSql & "     ,発注分類CD"
    xSql = xSql & "     ,発注分類名称"
    xSql = xSql & "     ,大分類CD"
    xSql = xSql & "     ,大分類名称"
    xSql = xSql & "     ,中分類CD"
    xSql = xSql & "     ,中分類名称"
    xSql = xSql & "     ,企業食材CD"
    xSql = xSql & "     ,企業食材名称"
    xSql = xSql & "     ,食材先頭ﾌﾗｸﾞ"
    xSql = xSql & "     ,食材行番号"
    xSql = xSql & "     ,規格"
    xSql = xSql & "     ,入数"
    xSql = xSql & "     ,現在庫数"
    xSql = xSql & "     ,変換倍率"
    xSql = xSql & "     ,単位CD"
    xSql = xSql & "     ,単位名称"
    xSql = xSql & "     ,優先順位"
    xSql = xSql & "     ,バーコード出力区分"
    xSql = xSql & " ) "
    xSql = xSql & "     SELECT"
    xSql = xSql & "          ? AS SESSIONID"
    xSql = xSql & "         ,? AS 作成日時"
    xSql = xSql & "         ,? AS ｻｰﾊﾞｰ名"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID:Varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名:Varchar(20)
    xSql = xSql & "         ,WG_棚卸記入表2015_単位.企業CD"
    xSql = xSql & "         ,WG_棚卸記入表2015_単位.企業CDL"
    xSql = xSql & "         ,WG_棚卸記入表2015_単位.企業名称L"
    xSql = xSql & "         ,WG_棚卸記入表2015_単位.店舗CD"
    xSql = xSql & "         ,WG_棚卸記入表2015_単位.店舗名称"
    xSql = xSql & "         ,WG_棚卸記入表2015_単位.企業名称R"
    xSql = xSql & "         ,WG_棚卸記入表2015_単位.部門CD"
    xSql = xSql & "         ,WG_棚卸記入表2015_単位.部門名称"
    xSql = xSql & "         ,WG_棚卸記入表2015_単位.出力設定"
    xSql = xSql & "         ,WG_棚卸記入表2015_単位.登録区分"
    xSql = xSql & "         ,WG_棚卸記入表2015_単位.発注分類CD"
    xSql = xSql & "         ,WG_棚卸記入表2015_単位.発注分類名称"
    xSql = xSql & "         ,WG_棚卸記入表2015_単位.大分類CD"
    xSql = xSql & "         ,WG_棚卸記入表2015_単位.大分類名称"
    xSql = xSql & "         ,WG_棚卸記入表2015_単位.中分類CD"
    xSql = xSql & "         ,WG_棚卸記入表2015_単位.中分類名称"
    xSql = xSql & "         ,WG_棚卸記入表2015_単位.企業食材CD"
    xSql = xSql & "         ,WG_棚卸記入表2015_単位.企業食材名称"
    xSql = xSql & "         ,WG_棚卸記入表2015_単位.食材先頭ﾌﾗｸﾞ"
    xSql = xSql & "         ,WG_棚卸記入表2015_単位.食材行番号"
    xSql = xSql & "         ,WG_棚卸記入表2015_単位.規格"
    xSql = xSql & "         ,WG_棚卸記入表2015_単位.入数"
    xSql = xSql & "         ,WG_棚卸記入表2015_単位.現在庫数"
    xSql = xSql & "         ,WG_棚卸記入表2015_単位.変換倍率"
    xSql = xSql & "         ,WG_棚卸記入表2015_単位.単位CD"
    xSql = xSql & "         ,M_単位.単位名称"
    xSql = xSql & "         ,WG_棚卸記入表2015_単位.優先順位"
    xSql = xSql & "         ,WG_棚卸記入表2015_単位.バーコード出力区分"
    xSql = xSql & " FROM WG_棚卸記入表2015_単位 WITH(NOLOCK) "
    xSql = xSql & " LEFT JOIN M_単位 WITH(NOLOCK) "
    xSql = xSql & " ON M_単位.単位CD = WG_棚卸記入表2015_単位.単位CD"
    xSql = xSql & " WHERE "
    xSql = xSql & "     WG_棚卸記入表2015_単位.SESSIONID = ? "
    xSql = xSql & " AND WG_棚卸記入表2015_単位.作成日時 = ? "
    xSql = xSql & " AND WG_棚卸記入表2015_単位.サーバー名 = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID:Varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名:Varchar(20)
    xSql = xSql & " AND WG_棚卸記入表2015_単位.企業CD = " & vKigyoCd
    xSql = xSql & " AND EXISTS "
    xSql = xSql & "(SELECT * FROM SVG_棚卸記入表2015 WITH(NOLOCK) "
    xSql = xSql & " WHERE "
    xSql = xSql & "     SVG_棚卸記入表2015.SESSIONID = ? "
    xSql = xSql & " AND SVG_棚卸記入表2015.作成日時 = ? "
    xSql = xSql & " AND SVG_棚卸記入表2015.サーバー名 = ? "
    xSql = xSql & " AND SVG_棚卸記入表2015.企業CD = WG_棚卸記入表2015_単位.企業CD"
    xSql = xSql & " AND SVG_棚卸記入表2015.店舗CD = WG_棚卸記入表2015_単位.店舗CD"
    xSql = xSql & " AND SVG_棚卸記入表2015.部門CD = WG_棚卸記入表2015_単位.部門CD"
    xSql = xSql & " AND SVG_棚卸記入表2015.登録区分 = WG_棚卸記入表2015_単位.登録区分"
    xSql = xSql & " AND SVG_棚卸記入表2015.発注分類CD = WG_棚卸記入表2015_単位.発注分類CD"
    xSql = xSql & " AND SVG_棚卸記入表2015.大分類CD = WG_棚卸記入表2015_単位.大分類CD"
    xSql = xSql & " AND SVG_棚卸記入表2015.中分類CD = WG_棚卸記入表2015_単位.中分類CD"
    xSql = xSql & " AND SVG_棚卸記入表2015.企業食材CD = WG_棚卸記入表2015_単位.企業食材CD"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID:Varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名:Varchar(20)
    xSql = xSql & ")"
    xSql = xSql & " AND NOT EXISTS "
    xSql = xSql & "(SELECT * FROM SVG_棚卸記入表2015 WITH(NOLOCK) "
    xSql = xSql & " WHERE SVG_棚卸記入表2015.SESSIONID = ?"
    xSql = xSql & " AND SVG_棚卸記入表2015.作成日時 = ?"
    xSql = xSql & " AND SVG_棚卸記入表2015.サーバー名 = ?"
    xSql = xSql & " AND SVG_棚卸記入表2015.企業CD = WG_棚卸記入表2015_単位.企業CD"
    xSql = xSql & " AND SVG_棚卸記入表2015.店舗CD = WG_棚卸記入表2015_単位.店舗CD"
    xSql = xSql & " AND SVG_棚卸記入表2015.部門CD = WG_棚卸記入表2015_単位.部門CD"
    xSql = xSql & " AND SVG_棚卸記入表2015.登録区分 = WG_棚卸記入表2015_単位.登録区分"
    xSql = xSql & " AND SVG_棚卸記入表2015.発注分類CD = WG_棚卸記入表2015_単位.発注分類CD"
    xSql = xSql & " AND SVG_棚卸記入表2015.大分類CD = WG_棚卸記入表2015_単位.大分類CD"
    xSql = xSql & " AND SVG_棚卸記入表2015.中分類CD = WG_棚卸記入表2015_単位.中分類CD"
    xSql = xSql & " AND SVG_棚卸記入表2015.企業食材CD = WG_棚卸記入表2015_単位.企業食材CD"
    xSql = xSql & " AND SVG_棚卸記入表2015.単位CD = WG_棚卸記入表2015_単位.単位CD"
    xSql = xSql & " AND SVG_棚卸記入表2015.変換倍率 = WG_棚卸記入表2015_単位.変換倍率"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID:Varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名:Varchar(20)
    xSql = xSql & ")"
    
    'ﾓﾆﾀﾛｸﾞ
    Call csSQLMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo2015_ins", xSql, xParameterList)        

    'INSERT実行
    xParameterList.CommandTimeout = 60
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afCreateSVGTanaoroshiKinyuhyo2015_ins(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If

    xParameterList.Clear
    
    '---------------------------------------------
    '棚卸記入表更新後の不要分削除
    '---------------------------------------------
    Set xParameterList = New ParameterList
    
    xSql = ""
    xSql = xSql & " DELETE FROM SVG_棚卸記入表2015 "
    xSql = xSql & " WHERE SESSIONID = ?"
    xSql = xSql & " AND 作成日時 = ?"
    xSql = xSql & " AND サーバー名 = ?"
    xSql = xSql & " AND ( SVG_棚卸記入表2015.単位CD = 0 AND SVG_棚卸記入表2015.単位名称 IS NULL AND SVG_棚卸記入表2015.変換倍率 = 0 ) "
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID:Varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名:Varchar(20)

    'ﾓﾆﾀﾛｸﾞ
    Call csSQLMonitorLog("default_vbsfunction.asp", "afCreateSVGTanaoroshiKinyuhyo2015_del", xSql, xParameterList)        
    
    'DELETE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afCreateSVGTanaoroshiKinyuhyo2015_del(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If

    xParameterList.Clear
    
    '---------------------------------------------
    '食材行番号の更新(レスポンス改善：空行取得前に採番)
    '---------------------------------------------
    If Not afUpdateWork_RowNumber() Then
        Exit Function
    End If  

    '---------------------------------------------
    '1ページ分の空行をSVG_棚卸記入表2015に出力
    '---------------------------------------------
	'SQL文作成
	xSql = ""
	xSql = xSql & " SELECT SVG_棚卸記入表2015.企業CD "
	xSql = xSql & "     ,SVG_棚卸記入表2015.店舗CD "
	xSql = xSql & "     ,isnull(企業CDL,0) "
	xSql = xSql & "     ,部門CD "
	xSql = xSql & "     ,登録区分 "
	xSql = xSql & "     ,発注分類CD "
	'企業CD,店舗CD,部門CD,発注分類CD,登録区分のうちいずれかがブレイク時に改頁
	xSql = xSql & "     ,CONVERT(VARCHAR, " & cfZeroFmt(vKigyoCd, 8) & ") "
	xSql = xSql & "        + RIGHT('0000'+ CONVERT(VARCHAR, 店舗CD), 4) "
    xSql = xSql & "        + RIGHT('0000'+ CONVERT(VARCHAR, 部門CD), 4) "
    xSql = xSql & "        + RIGHT('0'   + CONVERT(VARCHAR, ISNULL(登録区分, 0)), 1) "
    xSql = xSql & "        + RIGHT('0000'+ CONVERT(VARCHAR, ISNULL(発注分類CD, 0)), 4) 改頁項目 "
    Select Case apintHyojijun
    Case P_CON_HYOJIJUN_HACCHUBUNRUI
    	'発注分類優先順
        xSql = xSql & "     ,0 "
        xSql = xSql & "     ,0 "
        xSql = xSql & "     ,0 "
    Case P_CON_HYOJIJUN_SHOKUZAI_CODE
    	'食材コード順
        xSql = xSql & "     ,0 "
        xSql = xSql & "     ,0 "
        xSql = xSql & "     ,0 "
    Case P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU
    	'食材大分類/中分類順
		xSql = xSql & "     ,大分類CD "
		xSql = xSql & "     ,中分類CD "
		xSql = xSql & "     ,CONVERT(VARCHAR, 大分類CD) + CONVERT(VARCHAR, 中分類CD) "
    End Select
	xSql = xSql & "     ,企業名称L "
	xSql = xSql & "     ,店舗名称 "
	xSql = xSql & "     ,企業名称R "
	xSql = xSql & "     ,部門名称 "
	xSql = xSql & "     ,発注分類名称 "
	xSql = xSql & "     ,単位CD"
	xSql = xSql & "     ,単位名称 "
	xSql = xSql & "     ,変換倍率 "
	xSql = xSql & "     ,企業食材CD "
	xSql = xSql & "     ,企業食材名称 "
	xSql = xSql & " FROM SVG_棚卸記入表2015 WITH(NOLOCK) "
	xSql = xSql & " WHERE SVG_棚卸記入表2015.SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND SVG_棚卸記入表2015.作成日時 = '" & apstrWorkCreateDate & "'"
	xSql = xSql & "   AND SVG_棚卸記入表2015.ｻｰﾊﾞｰ名 = '" & apstrServerName & "'"
	xSql = xSql & "   AND SVG_棚卸記入表2015.企業CD = '" & vKigyoCd & "'"
	xSql = xSql & "   AND SVG_棚卸記入表2015.店舗CD = '" & apintTenpoCd & "'"
	xSql = xSql & " ORDER BY 改頁項目 "
	'ソート順
    Select Case apintHyojijun
    Case P_CON_HYOJIJUN_HACCHUBUNRUI
    	'発注分類優先順
        xSql = xSql & ", 優先順位 "
    Case P_CON_HYOJIJUN_SHOKUZAI_CODE
    	'食材コード順
    Case P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU
    	'食材大分類/中分類順
	    xSql = xSql & ", 大分類CD "
	    xSql = xSql & ", 中分類CD "
    End Select
	xSql = xSql & ", 企業食材CD "
	xSql = xSql & ", 変換倍率 "
	xSql = xSql & ", 単位CD "
	xSql = xSql & ", 単位名称 "

    xResultCode = cfSelectArrayData_CPT(xSql ,Nothing ,xTemp ,xTempData ,"afCreateSVGTanaoroshiKinyuhyo2015(default_vbsfunction.asp)" ,apstrLogName ,apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        apintResultCode = G_CON_RESULT_CODE_NO_DATA
        exit function
    Case Else
        'SQL_NG
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        exit function
    End Select
	
    '---------------------------------------------
    'SVFに渡す空行をSVG_棚卸記入表2015に追加
    '---------------------------------------------
	xDummyCount = 0
    xKey = xTempData(6,0)
	xDBunrui = xTempData(7,0)
	xTBunrui = xTempData(8,0)
	xDTBunrui = xTempData(9,0)

	xTopFlg = 1
	If apintHyojijun = P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU Then
        xRowCount = 2
        xPageGyo = 2
	Else
	    xRowCount = 0
	    xPageGyo = 0
	End if
    
    Dim xShokuzaiHeadFlgUpdateCnt
    Dim xShokuzaiHeadFlgUpdateSql
    xShokuzaiHeadFlgUpdateCnt = 0
    xShokuzaiHeadFlgUpdateSql = ""

	for xIdx=0 to Ubound(xTempData,2)
	
		'【空白行作成タイミング】改頁項目/サブブロック/ページが変わったとき
		if xKey <> xTempData(6,xIdx) or CStr(xDTBunrui) <> CStr(xTempData(9,xIdx)) or _
			xRowCount = xBreakGyo or CCur(xBreakGyo * xPageRetu) = CCur(xPageGyo) then
			
			'改頁項目が変わったとき
			if xKey <> xTempData(6,xIdx) then
				'空白行出力!!!!!
				xDummyCount = CCur(xBreakGyo * xPageRetu) - CCur(xPageGyo)
				'行数クリアするが、先頭に出力される行数(大/中分類見出し)分
				If apintHyojijun = P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU Then
				    xRowCount = 2
				    xPageGyo = 2
				Else
				    xRowCount = 0
				    xPageGyo = 0
				End if
				xTopFlg = 1
			else
				'ページが変わったとき
				if CCur(xBreakGyo * xPageRetu) = CCur(xPageGyo) then
					'行数クリアするが、先頭に出力される行数(大/中分類見出し)分
					If apintHyojijun = P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU Then
				        xRowCount = 2
				        xPageGyo = 2
					Else
				        xRowCount = 0
				        xPageGyo = 0
					End if
					xTopFlg = 1
				else
				
					'大中分類が変わったとき
					if CStr(xDTBunrui) <> CStr(xTempData(9,xIdx)) then
						'中分類のみ変わったとき
						if CStr(xDBunrui) = CStr(xTempData(7,xIdx)) and CStr(xTBunrui) <> CStr(xTempData(8,xIdx)) then
							xRowCount = xRowCount + 1
							xPageGyo = xPageGyo + 1
							if CCur(xRowCount) = CCur(xBreakGyo) then
								'空白行出力!!!!!
								xDummyCount = 1
								'行数クリアするが、先頭に出力される行数(中分類見出し)分
								xRowCount = 1
								xPageGyo = xPageGyo + 1

								'ページが変わるとき
								if CCur(xBreakGyo * xPageRetu) =< CCur(xPageGyo) then
									'先頭に出力される行数(大分類見出し)分をさらに追加
									xRowCount = xRowCount + 1
									xPageGyo = xPageGyo + 1
								end if

								xTopFlg = 1
							end if
						end if
						'大分類が変わったとき
						if CStr(xDBunrui) <> CStr(xTempData(7,xIdx)) then
							xRowCount = xRowCount + 2
							xPageGyo = xPageGyo + 2
							if CCur(xRowCount) = CCur(xBreakGyo) then
								'空白行出力!!!!!
								xDummyCount = 2
								'行数クリアするが、先頭に出力される行数(大/中分類見出し)分
								xRowCount = 2
								xPageGyo = xPageGyo + 2
								xTopFlg = 1
							end if
							if CCur(xRowCount -1) = CCur(xBreakGyo) then
								'空白行出力!!!!!
								xDummyCount = 1
								'行数クリアするが、先頭に出力される行数(大/中分類見出し)分
								xRowCount = 2
								xPageGyo = xPageGyo + 1
								xTopFlg = 1
							end if
						end if
								
					end if
					
					'サブブロックが変わったとき（大中分類は変化無し）
					if CCur(xPageGyo) = CCur(xBreakGyo) or _
						CCur(xPageGyo) = CCur(xBreakGyo * 2) or _
						 CCur(xPageGyo) = CCur(xBreakGyo * xPageRetu) then
						xRowCount = 0
						xTopFlg = 1
					end if	
				
				end if
			end if
            
            If xDummyCount > 0 Then
	            '空白行出力処理
		        xSql = "INSERT INTO SVG_棚卸記入表2015 (SESSIONID,作成日時,ｻｰﾊﾞｰ名,企業CD, "
		        xSql = xSql & "企業CDL,店舗CD,部門CD,登録区分,発注分類CD,企業食材CD, "
		        xSql = xSql & "大分類CD,中分類CD,現在庫数,食材先頭ﾌﾗｸﾞ "
		        xSql = xSql & ", 企業名称L,店舗名称,企業名称R,部門名称,発注分類名称"
		        xSql = xSql & ", 単位CD, 単位名称, 変換倍率,企業食材名称,規格,バーコード出力区分,食材行番号"
		        xSql = xSql & ") VALUES "
	            for xIdx2=0 to xDummyCount - 1
                    If xIdx2 > 0 Then
                        xSql = xSql & ","
                    End If
		            xSql = xSql & "("
		            xSql = xSql & "'" & Session.SessionID & "','" & apstrWorkCreateDate & "','" & apstrServerName & "', " & xTempData(0,xIdx - 1) & ","
		            xSql = xSql & xTempData(2,xIdx - 1) & ", " & xTempData(1,xIdx - 1) & ", "
		            xSql = xSql & xTempData(3,xIdx - 1) & ", " & xTempData(4,xIdx - 1) & ", " & xTempData(5,xIdx - 1) & ", "
		            xSql = xSql & "RIGHT('ZZZZZZZZZZZZZZZ'+CONVERT(VARCHAR," & (xIdx2) & ")" & ",15),"	
		            xSql = xSql & xTempData(7,xIdx - 1) & ", " & xTempData(8,xIdx - 1) & ", "
		            xSql = xSql & "NULL,1"
		            xSql = xSql & ",'" & xTempData(10,xIdx - 1) & "'"
		            xSql = xSql & ",'" & xTempData(11,xIdx - 1) & "'"
		            xSql = xSql & ",'" & xTempData(12,xIdx - 1) & "'"
		            xSql = xSql & ",'" & xTempData(13,xIdx - 1) & "'"
		            xSql = xSql & ",'" & xTempData(14,xIdx - 1) & "'"
		            xSql = xSql & "," & xTempData(15,xIdx - 1)
		            xSql = xSql & ",''," & xTempData(17,xIdx - 1) & ",'',''," & apintVarCode
		            xSql = xSql & ",1"
		            xSql = xSql & ")"
	            next
		
                'SQL実行
                xResultCode = cfExecuteSql_CPT(xSql, Nothing, xRcdCount, "afCreateSVGTanaoroshiKinyuhyo2015(default_vbsfunction.asp)", SESSION("PROCID"), apblnConst_DebugMode)
                If xResultCode <> SQL_SUCCESS Then
                    'SQL_NG
                    apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
                    Exit Function
                End If

            End If

		end if

		'先頭行はUPDATE
		if xTopFlg = 1 then
			'食材先頭ﾌﾗｸﾞの更新
            '(レスポンス遅延の為、ループ内で一定数UPDATEの条件を貯めて一気にUPDATEする)
			xSql = ""

            If xShokuzaiHeadFlgUpdateCnt = 0 Then
			    xSql = xSql & " UPDATE SVG_棚卸記入表2015"
			    xSql = xSql & " SET 食材先頭ﾌﾗｸﾞ = 1"
			    xSql = xSql & " FROM SVG_棚卸記入表2015 WITH(NOLOCK)"
			    xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
			    xSql = xSql & "   AND 作成日時  = '" & apstrWorkCreateDate & "'"
			    xSql = xSql & "   AND 企業CD  = " & xTempData(0,xIdx)
			    xSql = xSql & "   AND 店舗CD  = " & xTempData(1,xIdx)
			    xSql = xSql & "   AND ( "
            Else
			    xSql = xSql & "    OR "
            End If    
			              
			xSql = xSql & "    (      部門CD  = " & xTempData(3,xIdx)
			xSql = xSql & "       AND 登録区分  = " & xTempData(4,xIdx)
			xSql = xSql & "       AND 発注分類CD  = " & xTempData(5,xIdx)
			xSql = xSql & "       AND 企業食材CD  = '" & xTempData(18,xIdx) & "'"
			xSql = xSql & "       AND 単位CD  = " & xTempData(15,xIdx)
			xSql = xSql & "       AND 変換倍率  = " & xTempData(17,xIdx)
			xSql = xSql & "    ) "

            xShokuzaiHeadFlgUpdateSql = xShokuzaiHeadFlgUpdateSql & xSql
            xShokuzaiHeadFlgUpdateCnt = xShokuzaiHeadFlgUpdateCnt + 1
			
            'UPDATEのﾙｰﾌﾟ最大上限を超えたらその時点でUPDATEを１文発行する
            If xShokuzaiHeadFlgUpdateCnt > P_CON_SHOKUZAI_HEAD_FLG_UPDATE_LOOP_MAX Then
                xShokuzaiHeadFlgUpdateSql = xShokuzaiHeadFlgUpdateSql & " ) "
			    'SQL実行
                xResultCode = cfExecuteSql_CPT(xShokuzaiHeadFlgUpdateSql, Nothing, xRcdCount, "afCreateSVGTanaoroshiKinyuhyo2015(default_vbsfunction.asp)", SESSION("PROCID"), apblnConst_DebugMode)
                If xResultCode <> SQL_SUCCESS Then
                    'SQL_NG
                    apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
                    Exit Function
                End If
                xShokuzaiHeadFlgUpdateCnt = 0
                xShokuzaiHeadFlgUpdateSql = ""
            End If
			
			xTopFlg = 0
		end if
			
		xKey = xTempData(6,xIdx)
		xDBunrui = xTempData(7,xIdx)
		xTBunrui = xTempData(8,xIdx)
		xDTBunrui = xTempData(9,xIdx)
		xDummyCount = 0
		
		'データ行数
		xRowCount = xRowCount + 1
		if CCur(xRowCount) > CCur(xBreakGyo) then
			xRowCount = CCur(xRowCount) - CCur(xBreakGyo)
		end if
		xPageGyo = xPageGyo + 1
		if CCur(xPageGyo) > CCur(xBreakGyo * xPageRetu) then
			xPageGyo = CCur(xPageGyo) - CCur(xBreakGyo * xPageRetu)
		end if
	next

    'ループが終了した後に食材先頭ﾌﾗｸﾞUPDATE文がまだ残っていたらその残りの文を実行する
    If xShokuzaiHeadFlgUpdateSql <> "" Then
        xShokuzaiHeadFlgUpdateSql = xShokuzaiHeadFlgUpdateSql & " ) "
	    'SQL実行
        xResultCode = cfExecuteSql_CPT(xShokuzaiHeadFlgUpdateSql, Nothing, xRcdCount, "afCreateSVGTanaoroshiKinyuhyo2015(default_vbsfunction.asp)", SESSION("PROCID"), apblnConst_DebugMode)
        If xResultCode <> SQL_SUCCESS Then
            'SQL_NG
            apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
            Exit Function
        End If
    End If
	
	'空白行出力!!!!!
	xDummyCount = CCur(xBreakGyo * xPageRetu) - CCur(xPageGyo)
	if xDummyCount < 0 then
		xDummyCount = CCur(xDummyCount) + CCur(xBreakGyo * xPageRetu)
	end if
	
    If xDummyCount > 0 Then
		xSql = "INSERT INTO SVG_棚卸記入表2015 (SESSIONID,作成日時,ｻｰﾊﾞｰ名,企業CD, "
		xSql = xSql & "企業CDL,店舗CD,部門CD,登録区分,発注分類CD,企業食材CD, "
		xSql = xSql & "大分類CD,中分類CD,現在庫数,食材先頭ﾌﾗｸﾞ "
		xSql = xSql & ", 企業名称L,店舗名称,企業名称R,部門名称,発注分類名称"
		xSql = xSql & ", 単位CD, 単位名称, 変換倍率,企業食材名称,規格,バーコード出力区分,食材行番号"
		xSql = xSql & ") VALUES "
	    for xIdx2=0 to xDummyCount - 1
            If xIdx2 > 0 Then
                xSql = xSql & ","
            End If
		    xSql = xSql & "("
		    xSql = xSql & "'" & Session.SessionID & "','" & apstrWorkCreateDate & "','" & apstrServerName & "', " & xTempData(0,xIdx - 1) & ","
		    xSql = xSql & xTempData(2,xIdx - 1) & ", " & xTempData(1,xIdx - 1) & ", "
		    xSql = xSql & xTempData(3,xIdx - 1) & ", " & xTempData(4,xIdx - 1) & ", " & xTempData(5,xIdx - 1) & ", "
		    xSql = xSql & "RIGHT('ZZZZZZZZZZZZZZZ'+CONVERT(VARCHAR," & (xIdx2) & ")" & ",15),"	
		    xSql = xSql & xTempData(7,xIdx - 1) & ", " & xTempData(8,xIdx - 1) & ", "
		    xSql = xSql & "NULL,1"
		    xSql = xSql & ",'" & xTempData(10,xIdx - 1) & "'"
		    xSql = xSql & ",'" & xTempData(11,xIdx - 1) & "'"
		    xSql = xSql & ",'" & xTempData(12,xIdx - 1) & "'"
		    xSql = xSql & ",'" & xTempData(13,xIdx - 1) & "'"
		    xSql = xSql & ",'" & xTempData(14,xIdx - 1) & "'"
		    xSql = xSql & "," & xTempData(15,xIdx - 1)
		    xSql = xSql & ",''," & xTempData(17,xIdx - 1) & ",'',''," & apintVarCode
		    xSql = xSql & ",1"
		    xSql = xSql & ")"
	    next

		'SQL実行
        xResultCode = cfExecuteSql_CPT(xSql, Nothing, xRcdCount, "afCreateSVGTanaoroshiKinyuhyo2015(default_vbsfunction.asp)", SESSION("PROCID"), apblnConst_DebugMode)
        If xResultCode <> SQL_SUCCESS Then
            'SQL_NG
            apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
            Exit Function
        End If
    End If
    
    Set xParameterList = Nothing

    afCreateSVGTanaoroshiKinyuhyo2015 = True

End Function


Function afUpdateWork_RowNumber()
'************************************************************************
'*  関数名      : Function afUpdateWork_RowNumber
'*  機能概要    : 画面指定に応じて行番号を更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.27 新規作成 by 田中
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    
    afUpdateWork_RowNumber = False
    
    Call csMonitorLog("default_vbsfunction.asp", "afUpdateWork_RowNumber")
    
    Set xParameterList = New ParameterList
    
    'SQL文
    xSql = ""
    xSql = xSql & " UPDATE SVG_棚卸記入表2015 SET "
    xSql = xSql & " 食材行番号 = TMP.行番号 "
    xSql = xSql & " FROM "
    xSql = xSql & " SVG_棚卸記入表2015 WITH(NOLOCK) "
    xSql = xSql & " INNER JOIN "
    xSql = xSql & " (SELECT"
    xSql = xSql & "      SVG_棚卸記入表2015.SESSIONID"
    xSql = xSql & "     ,SVG_棚卸記入表2015.作成日時"
    xSql = xSql & "     ,SVG_棚卸記入表2015.サーバー名"
    xSql = xSql & "     ,SVG_棚卸記入表2015.企業CD"
    xSql = xSql & "     ,SVG_棚卸記入表2015.店舗CD "
    xSql = xSql & "     ,SVG_棚卸記入表2015.部門CD "
    xSql = xSql & "     ,SVG_棚卸記入表2015.登録区分 "
    xSql = xSql & "     ,SVG_棚卸記入表2015.発注分類CD "
	xSql = xSql & "     ,SVG_棚卸記入表2015.大分類CD"
	xSql = xSql & "     ,SVG_棚卸記入表2015.中分類CD"
    xSql = xSql & "     ,SVG_棚卸記入表2015.企業食材CD "
    xSql = xSql & "     ,SVG_棚卸記入表2015.変換倍率 "
    xSql = xSql & "     ,SVG_棚卸記入表2015.単位CD "
    xSql = xSql & "     ,ROW_NUMBER() OVER "
    xSql = xSql & "    ( PARTITION BY "
    xSql = xSql & "          SVG_棚卸記入表2015.企業CD "
    xSql = xSql & "         ,SVG_棚卸記入表2015.店舗CD "
    xSql = xSql & "         ,SVG_棚卸記入表2015.部門CD "
    xSql = xSql & "         ,SVG_棚卸記入表2015.登録区分 "
    xSql = xSql & "         ,SVG_棚卸記入表2015.発注分類CD "
    If apintHyojijun = P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU Then
	    xSql = xSql & "       ,SVG_棚卸記入表2015.大分類CD"
	    xSql = xSql & "       ,SVG_棚卸記入表2015.中分類CD"
        Call csMonitorLog("default_vbsfunction.asp", "afUpdateWork_RowNumber02")
    End If
    xSql = xSql & "         ,SVG_棚卸記入表2015.企業食材CD "
    xSql = xSql & "     ORDER BY"
    xSql = xSql & "          SVG_棚卸記入表2015.変換倍率 "
    xSql = xSql & "         ,SVG_棚卸記入表2015.単位CD "
    xSql = xSql & "    ) AS 行番号"
    xSql = xSql & " FROM "
    xSql = xSql & "      SVG_棚卸記入表2015 WITH(NOLOCK) "
    xSql = xSql & " WHERE "
    xSql = xSql & "     SVG_棚卸記入表2015.SESSIONID = ?"
    xSql = xSql & " AND SVG_棚卸記入表2015.作成日時 = ?"
    xSql = xSql & " AND SVG_棚卸記入表2015.ｻｰﾊﾞｰ名 = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバ名, varchar(20)
    xSql = xSql & " ) AS TMP"
    xSql = xSql & " ON "
    xSql = xSql & "     TMP.SESSIONID = SVG_棚卸記入表2015.SESSIONID"
    xSql = xSql & " AND TMP.作成日時 = SVG_棚卸記入表2015.作成日時"
    xSql = xSql & " AND TMP.サーバー名 = SVG_棚卸記入表2015.サーバー名"
    xSql = xSql & " AND TMP.企業CD = SVG_棚卸記入表2015.企業CD"
    xSql = xSql & " AND TMP.店舗CD = SVG_棚卸記入表2015.店舗CD"
    xSql = xSql & " AND TMP.部門CD = SVG_棚卸記入表2015.部門CD"
    xSql = xSql & " AND TMP.登録区分 = SVG_棚卸記入表2015.登録区分"
    xSql = xSql & " AND TMP.発注分類CD = SVG_棚卸記入表2015.発注分類CD"
	xSql = xSql & " AND TMP.大分類CD = SVG_棚卸記入表2015.大分類CD"
	xSql = xSql & " AND TMP.中分類CD = SVG_棚卸記入表2015.中分類CD"
    xSql = xSql & " AND TMP.企業食材CD = SVG_棚卸記入表2015.企業食材CD"
    xSql = xSql & " AND TMP.変換倍率 = SVG_棚卸記入表2015.変換倍率"
    xSql = xSql & " AND TMP.単位CD = SVG_棚卸記入表2015.単位CD"
    xSql = xSql & " WHERE "
    xSql = xSql & "     SVG_棚卸記入表2015.SESSIONID = ?"
    xSql = xSql & " AND SVG_棚卸記入表2015.作成日時 = ?"
    xSql = xSql & " AND SVG_棚卸記入表2015.ｻｰﾊﾞｰ名 = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバ名, varchar(20)

    'ﾓﾆﾀﾛｸﾞ
    Call csSQLMonitorLog("default_vbsfunction.asp", "afUpdateWork_RowNumber", xSql, xParameterList)        

    'UPDATE実行
    xParameterList.CommandTimeout = 60
    Dim xResultCode
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afUpdateWork_RowNumber(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If
    
    Set xParameterList = Nothing
    
    afUpdateWork_RowNumber = True
    
End Function

Function afGetZaikoControlM(ByRef rintTanaorosiJisiKubun, ByRef rintBunruiTanaorosiKubun, ByRef rintTanaorosiRironUseKubun, ByRef rstrShimeYm, ByRef rintRironZaikoDispKubun, ByRef rlngTankaTaniUseKubun, ByRef rlngBikouDispFlg)
'************************************************************************
'*  関数名      : Function afGetZaikoControlM
'*  機能概要    : 在庫基本マスタデータ(M_在庫ｺﾝﾄﾛｰﾙ)を取得する
'*  引数        : ByRef rintTanaorosiJisiKubun     : 棚卸実施区分(OUT)
'*              : ByRef rintBunruiTanaorosiKubun   : 分類別棚卸区分(OUT)
'*              : ByRef rintTanaorosiRironUseKubun : 棚卸理論値使用区分(OUT)
'*              : ByRef rstrShimeYm                : 締年月(OUT)
'*              : ByRef rintRironZaikoDispKubun    : 理論在庫表示区分(OUT)
'*              : ByRef rlngTankaTaniUseKubun      : 単価単位使用区分(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.27 新規作成 by 田中
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*      		: Rev 16.2.3  レスポンス対策(WITH NOLOCKヒント追加) by 田坂
'*              : Rev 16.3.14 No.15_085 棚卸記入表項目追加 By 力久
'*              : Rev 16.6.7  No.16_007 ホンダ開発 By 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTbl()
    Dim xResultCode

    afGetZaikoControlM = False
    
    Set xParameterList = New ParameterList

    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
	xSql = xSql & "      棚卸実施区分 "
	xSql = xSql & "     ,分類別棚卸区分 "
	xSql = xSql & "     ,棚卸理論値使用区分 "
	xSql = xSql & "     ,締年月 "
	xSql = xSql & "     ,理論在庫表示区分 "
	xSql = xSql & "     ,単価単位使用区分 "
	xSql = xSql & "     ,備考表示ﾌﾗｸﾞ "
    xSql = xSql & " FROM " & cfGetTargetMasterTableName_Param(apintFcMode) & " 店舗表示テーブル "
    xSql = xSql & " INNER JOIN [M_在庫ｺﾝﾄﾛｰﾙ] WITH(NOLOCK) "
    xSql = xSql & "    ON M_在庫ｺﾝﾄﾛｰﾙ.企業CD = 店舗表示テーブル.表示企業CD "
    xSql = xSql & " WHERE [店舗表示テーブル].[ﾛｸﾞｵﾝ企業CD] = ? "
    xSql = xSql & "   AND [M_在庫ｺﾝﾄﾛｰﾙ].[ﾃﾞｰﾀ移行済ﾌﾗｸﾞ] = 1 "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD:Numeric(8, 0)
    
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetZaikoControlM(kensaku_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        rintTanaorosiJisiKubun     = CLng(xTempTbl(0,0))
        rintBunruiTanaorosiKubun   = CLng(xTempTbl(1,0))
        rintTanaorosiRironUseKubun = CLng(xTempTbl(2,0))
        rstrShimeYm = xTempTbl(3,0)
        rintRironZaikoDispKubun    = CLng(xTempTbl(4,0))
        rlngTankaTaniUseKubun      = CLng(xTempTbl(5,0))
        rlngBikouDispFlg           = CLng(xTempTbl(6,0))
        afGetZaikoControlM = True
    Case SQL_DATA_NONE
        Call csOutputSqlLogError_Param("afGetZaikoControlM(default_vbsfunction.asp):SQL_NONE", xSql, xParameterList)
        apintErrorCode = 104
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        apintErrorCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
    
End Function


Function afGetHacchuBunruiBindBumonKubun(ByVal vlngKigyoCd, ByRef rintHacchuBunruiBindBumonKubun)
'************************************************************************
'*  関数名      : Function afGetHacchuBunruiBindBumonKubun
'*  機能概要    : M_発注ｺﾝﾄﾛｰﾙの発注分類表示制御使用ﾌﾗｸﾞ_部門を取得、
'*              : 発注分類リストの絞込み制御を行う
'*  引数        : ByVal vlngKigyoCd                    : 企業CD(IN)
'*              : ByRef rintHacchuBunruiBindBumonKubun : 発注分類表示制御使用ﾌﾗｸﾞ_部門(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.27 新規作成 by 田中
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
        
    afGetHacchuBunruiBindBumonKubun = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & "     発注分類表示制御使用ﾌﾗｸﾞ_部門"
    xSql = xSql & " FROM M_発注ｺﾝﾄﾛｰﾙ WITH(NOLOCK)"
    xSql = xSql & " WHERE 企業CD = ?"
    Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)   '企業CD:Numeric(8, 0)
    
    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, rintHacchuBunruiBindBumonKubun, "afGetHacchuBunruiBindBumonKubun(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        rintHacchuBunruiBindBumonKubun = CLng(rintHacchuBunruiBindBumonKubun)
        afGetHacchuBunruiBindBumonKubun = True
    Case SQL_DATA_NONE
        rintHacchuBunruiBindBumonKubun = 0
        afGetHacchuBunruiBindBumonKubun = True
    Case Else
        'SQL_NG
        apintErrorCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

    Set xParameterList = Nothing
    
End Function

Function afExistsBumonData(ByVal vlngKigyoCd, ByVal vlngTenpoCd, ByVal vstrTaisyoDateFrom)
'************************************************************************
'*  関数名      : Function afExistsBumonData
'*  機能概要    : 部門マスタ存在チェック
'*  引数        : ByVal vlngKigyoCd                    : 企業CD(IN)
'*              : ByVal vlngTenpoCd                    : 店舗CD(IN)
'*              : ByVal vstrTaisyoDateFrom             : 対象日付FROM(IN)
'*  戻り値      : True:存在する、False:存在しない or エラー
'*  備考        :
'*  更新履歴    : Rev 19.9.6  新規作成　No.19_023  棚卸記入表が出力できない条件の改善(s-917) by 土井
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
        
    afExistsBumonData = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & "     TOP 1 部門CD"
    xSql = xSql & "  FROM M_部門 WITH(NOLOCK)"
    xSql = xSql & " WHERE M_部門.企業CD = ?"
    Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)   '企業CD:Numeric(8, 0)
    xSql = xSql & "   AND M_部門.店舗CD = ? "
    Call xParameterList.AddNumeric(vlngTenpoCd, 4, 0)   '店舗CD, numeric(4,0)
    xSql = xSql & "   AND M_部門.終了日付 >= ? "
    Call xParameterList.AddVarchar(vstrTaisyoDateFrom, 10)

    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, 0, "afExistsBumonData(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        afExistsBumonData = True
    Case Else
        afExistsBumonData = False
    End Select

    Set xParameterList = Nothing

End Function

Function afGetKessanDayGatsudoFlg(ByRef rintKessanDay, ByRef rintGatsudoFlg)
'************************************************************************
'*  関数名      : Function afGetKessanDayGatsudoFlg
'*  機能概要    : 決算日と月度ﾌﾗｸﾞを取得
'*  引数        : ByRef rintKessanDay  : 決算日(OUT)
'*              : ByRef rintGatsudoFlg : 月度ﾌﾗｸﾞ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.27 新規作成 by 田中
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTbl()
    Dim xResultCode
        
    afGetKessanDayGatsudoFlg = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [M_企業].[決算日]"
    xSql = xSql & ",[M_企業].[月度ﾌﾗｸﾞ]"
    xSql = xSql & " FROM [M_企業] WITH(NOLOCK)"
    xSql = xSql & " WHERE [M_企業].[企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD:Numeric(8, 0)


    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetKessanDayGatsudoFlg(kensaku_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        rintKessanDay     = CLng(xTempTbl(0,0))
        rintGatsudoFlg    = CLng(xTempTbl(1,0))
        afGetKessanDayGatsudoFlg = True
    Case SQL_DATA_NONE
        Call csOutputSqlLogError_Param("afGetKessanDayGatsudoFlg(kensaku_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
        apintErrorCode = 101
    Case Else
        apintErrorCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select
    
    Set xParameterList = Nothing
    
End Function


Sub asCreateHtml_Common_Message()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Common_Message() 
'*  機能概要    : メッセージ表示用のHTMLを生成する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.2.27 新規作成 by 田中
'************************************************************************
%>
<div id="idCommonMessageBlock" class="nodisp messageBlock" style="margin-top:20px; margin-bottom:20px;">
    <div class="forMessage" id="spanJyokenMessage" style="width:900px; text-align:center;"></div>
</div>
<%
End Sub
%>
