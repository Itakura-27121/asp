
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--include_ajax.aspファイルはRev 18.2.22で追加したインクルードファイル(include_ajax_shokuzai_meisai等)にまとめました-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_meisai.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*      		: Rev 15.10.6 発注分類の開始日終了日の絞り込み判断を修正 by 森川
'*              : Rev 18.2.22 No.17_082 未検品一覧、棚卸一覧表、棚卸記入表のタイムアウトエラー改善 (s-814) By 矢俣
'*              : Rev 23.2.8 V2A9-398 棚卸関連機能の改修（先行着手分） by 村山
'*              : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
	Dim aplngTanaoroshiKinSum_DaiBunrui
	Dim aplngTanaoroshiKinSum_ChuBunrui
	Dim aplngTanaoroshiKinSum_HacchuBunrui
	Dim aplngTanaoroshiKinSum_HacchuBunrui_Jittana
	Dim aplngTanaoroshiKinSum_SyuturyokuTanni
	Dim aplngTanaoroshiKinSum_SyuturyokuTanni_Jittana
	
	Dim apstrCellBGColor    'HTML出力時に使用するセルの色指定Class
    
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
    apstrLogName                     = apRequestDataMap.GetStr("strLogName")
    apintDisplayCount                = apRequestDataMap.GetInt("intDisplayCount", P_CON_MAX_COUNT_DEFAULT)
    apstrWorkCreateDate              = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    apstrExeKickDateTime             = apRequestDataMap.GetStr("strExeKickDateTime")
    apintCurrentPage                 = apRequestDataMap.GetInt("intCurrentPage", 1)
    apstrSourceId                    = apRequestDataMap.GetStr("strSourceId")
    apintFcMode                      = apRequestDataMap.GetInt("idSelect_Common_Mode", G_CON_FC_MODE_NORMAL)
	apstrKitenDay                    = apRequestDataMap.GetStr("idSelect_Common_KitenDay")
    
    apstrdateTanaoroshiDate          = cfIIf( apRequestDataMap.GetStr("selTanaoroshiDate") <> "0" , apRequestDataMap.GetStr("selTanaoroshiDate") , apRequestDataMap.GetStr("dateTanaoroshiDate") )
    apintHyojijun                    = apRequestDataMap.GetInt("hidHyojijun", apRequestDataMap.GetInt("intHyojijun",P_CON_HYOJIJUN_SHOKUZAI_CODE))
    apintShuturyokuTanni             = apRequestDataMap.GetInt("hidShuturyokuTanni", apRequestDataMap.GetInt("intShuturyokuTanni", P_CON_SHUTURYOKU_TANNI_KIGYO))
    apstrShuturyokuTanniMeisho       = apRequestDataMap.GetStr("strShuturyokuTanniMeisho")
    aplngKigyoCd                     = apRequestDataMap.GetLng("lngKigyo", 0)
    
    If( apintShuturyokuTanni <> P_CON_SHUTURYOKU_TANNI_KIGYO )Then
	    apintTenpoCd                     = apRequestDataMap.GetInt("intTenpo", apintLogonTenpoCd)
	    apintBumonCd                     = apRequestDataMap.GetLng("intBumon", 0)
	    apstrHacchuBunrui                = apRequestDataMap.GetStr("lngHacchuBunrui")
	    apintDaiBunrui                   = apRequestDataMap.GetInt("intDaiBunrui", 0)
	    apintChuBunrui                   = apRequestDataMap.GetInt("intChuBunrui", 0)
	Else
	    apintTenpoCd                     = 0
	    apintBumonCd                     = 0
	    apstrHacchuBunrui                = "0"
	    apintDaiBunrui                   = 0
	    apintChuBunrui                   = 0
	End If
    
    apintBumonListExistFlg           = apRequestDataMap.GetInt("hidBumonListExistFlg",0)
    apintJittanaHyojiKubun           = apRequestDataMap.GetInt("intJittanaHyojiKubun", P_CON_JITTANA_HYOJI_KUBUN_NO)
    apintJittanaMinyuryokuHyojiKubun = apRequestDataMap.GetInt("hidJittanaMinyuryokuHyojiKubun", apRequestDataMap.GetInt("intJittanaMinyuryokuHyojiKubun", P_CON_JITTANA_MINYURYOKU_HYOJI_KUBUN_NO))
    
    aplngMeisaiSelListCnt            = apRequestDataMap.GetLng("hidlngMeisaiSelListCnt",0)
    
    If( apintShuturyokuTanni = P_CON_SHUTURYOKU_TANNI_KIGYO )Then
		aplngMeisaiSelCd             = apRequestDataMap.GetStrNullToDefault("lngKigyo_meisai", "")
	Else
		If( apintBumonListExistFlg = 1 AND apstrSourceId = "lngBumon_meisai")Then
			aplngMeisaiSelCd         = apRequestDataMap.GetStrNullToDefault("lngBumon_meisai", "")
		Else
			aplngMeisaiSelCd         = apRequestDataMap.GetStrNullToDefault("lngTenpo_meisai", "")
		End If
	End If
    
    apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    
    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Response.End
    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    Call asMain_MeisaiSearch()
    
    '--------------------------------------------------
    ' DB接続解除
    '--------------------------------------------------
    Call cfCloseDatabase
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    If apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        Call asCreateHtml_MeisaiSearch()
    Else
        Call asCreateHtml_MeisaiSearch_Error()
    End If
    
    Set apRequestDataMap = Nothing
    
Sub asMain_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asMain_MeisaiSearch()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev18.9.14 No.18_037 レスポンス改善(s-867) 操作監視履歴の終了ログが登録されない件に対応 By 松尾
'*              : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
    Dim xstrWorkCreateDate  '操作監視履歴 記録用 日時
    
    '直前で在庫単価計算共通バッチが実行された場合、apstrExeKickDateTime で操作監視履歴が開始済み
    xstrWorkCreateDate = cfIIf(apstrExeKickDateTime <> "", Left(apstrExeKickDateTime, 19), cfSetDatetime())
    
    
    If apstrSourceId = "" Then
        Call csCollectOperationLog("検索実行")
        '--------------------------------------------------------
    	' 検索ボタン押下時モニターログ出力(START)
        '--------------------------------------------------------
	    Call csMonitorLog("kensakuLoad_meisai.asp", "START")

        '--------------------------------------------------------
        ' ワークテーブル内のデータ事前削除
        '--------------------------------------------------------
        If Not afDeleteWork_MeisaiSearch() Then
            Exit Sub
        End If
        
        '--------------------------------------------------------
        ' 検索結果を全てワークテーブルに登録
        '--------------------------------------------------------
        If Not afInsertWork_MeisaiSearch() Then
            Exit Sub
        End If
        
		'③．検索部．出力単位 = 1（企業単位）の場合のみ、②の登録ワークをもとに企業集計処理を行う
		If( apintShuturyokuTanni = P_CON_SHUTURYOKU_TANNI_KIGYO )Then
			'③－１．企業計レコードを登録
	    	If Not afCreateSVGTanaoroshiItiranhyo2014_KigyoKei() Then
		        Exit Sub
		    End If
		    '③－２．企業計以外のレコードを削除
	    	If Not afDeleteSVGTanaoroshiItiranhyo2014_KigyoShoKei() Then
		        Exit Sub
		    End If
		End If
        
        '--------------------------------------------------------
        ' 画面指定に応じてワークテーブルの行番号を更新
        '--------------------------------------------------------
        If Not afUpdateWork_RowNumber() Then
            Exit Sub
        End If
        
        '--------------------------------------------------------
        ' 画面指定に応じてワークテーブルの明細罫線ﾌﾗｸﾞを更新
        '--------------------------------------------------------
        If Not afUpdateWork_MeisaiKeisenFlg() Then
            Exit Sub
        End If
        
        '--------------------------------------------------------
        ' 「合計用棚卸金額」「合計用実棚卸金額」を更新
        '--------------------------------------------------------
        If Not afUpdateWork_TanaoroshiGokei() Then
            Exit Sub
        End If

	    '--------------------------------------------------------
	    ' 明細部セレクト表示用データを取得
	    '--------------------------------------------------------
	    If Not apblnIsTenpo Then
			Select Case apintShuturyokuTanni
			Case P_CON_SHUTURYOKU_TANNI_KIGYO
			    If Not afGetSelListFromWorkData(P_CON_SELECTMODE_KIGYO,aplngMeisaiSelListCnt,aparrMeisaiSelListTbl) Then
			        Exit Sub
			    End If
			Case P_CON_SHUTURYOKU_TANNI_TENPO_SHOKUZAI , P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU
			    If Not afGetSelListFromWorkData(P_CON_SELECTMODE_TENPO,aplngMeisaiSelListCnt,aparrMeisaiSelListTbl) Then
			        Exit Sub
			    End If
			End Select
		End If
		
        '--------------------------------------------------------
    	' 検索ボタン押下時モニターログ出力(END)
        '--------------------------------------------------------
	    Call csMonitorLog("kensakuLoad_meisai.asp", "END")
    Else
        '前ページに戻る、次ページに進む
   
        '操作監視履歴(検索開始)
        If PG_KANSHI="ON" Then
            Call cfSrchWriteLog_Param(xstrWorkCreateDate)
        End If

    End If
    
    '--------------------------------------------------------
    ' 部門セレクト表示用データを取得
    '--------------------------------------------------------
    If apintShuturyokuTanni <> P_CON_SHUTURYOKU_TANNI_KIGYO AND apintBumonListExistFlg = 1 Then
	    If Not afGetSelListFromWorkData(P_CON_SELECTMODE_BUMON,aplngMeisaiBumonSelListCnt,aparrMeisaiBumonSelListTbl) Then
	        Exit Sub
	    End If
	End If
    
    '--------------------------------------------------------
    ' 明細表示用データを取得
    '--------------------------------------------------------
    If Not afGetWorkDataList() Then
        Exit Sub
    End If
    
    If apstrSourceId = "" And aplngDataCount = 0 Then
        apintResultCode = G_CON_RESULT_CODE_NO_DATA
    End If
    
	'操作監視履歴(検索終了)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteEndLog_Param(xstrWorkCreateDate)
	End If
    
End Sub


Function afDeleteWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afDeleteWork_MeisaiSearch
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 21.10.26 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    Dim xResultCode
        
    afDeleteWork_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [SVG_棚卸一覧表2015] "
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & " AND [AspitID] = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID , nvarchar(60)
    
    'DELETE実行

    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afDeleteWork_MeisaiSearch(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If

    Set xParameterList = Nothing
    
    afDeleteWork_MeisaiSearch = True
    
End Function


Function afGetSelListFromWorkData(ByVal vSelectMode , ByRef rSetCnt , ByRef rSetTbl)
'************************************************************************
'*  関数名      : Function afGetSelListFromWorkData
'*  機能概要    : 明細部の企業/店舗/部門セレクト用リストデータを取得
'*  引数        : SelectMode :  1:企業ﾘｽﾄﾃﾞｰﾀの生成   2:店舗ﾘｽﾄﾃﾞｰﾀの生成   3:部門ﾘｽﾄﾃﾞｰﾀの生成
'*              :    rSetCnt : リスト件数
'*              :    rSetTbl : リストテーブル
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    
    afGetSelListFromWorkData = False
    
    Set xParameterList = New ParameterList
    
    'SQL文(セレクト表示用リスト取得)
    xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & "    [SVG_棚卸一覧表2015].[企業CD]"
	xSql = xSql & "  , [企業CDL]"
	Select Case vSelectMode
	Case P_CON_SELECTMODE_KIGYO
		Select Case apintFcMode
	    Case G_CON_FC_MODE_NORMAL , G_CON_FC_MODE_SEE
	    	xSql = xSql & "  , M_企業.企業略称 AS 企業名称 "
	    Case G_CON_FC_MODE_SER
	    	xSql = xSql & "  , CASE WHEN [SVG_棚卸一覧表2015].[企業CD] = ? "
	    	xSql = xSql & "         THEN '自企業' "
	    	xSql = xSql & "         ELSE M_企業.企業略称 END AS 企業名称 "
	    	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD:Numeric(8, 0)
	    Case G_CON_FC_MODE_SVR
	    	xSql = xSql & "  , [企業名称SVR]  AS 企業名称 "
	    End Select
	    xSql = xSql & "  , 0 AS 店舗CD "
	    xSql = xSql & "  , '' AS 店舗名称 "
	    xSql = xSql & "  , 0 AS 部門CD "
	    xSql = xSql & "  , '' AS 部門名称 "
	Case P_CON_SELECTMODE_TENPO
		xSql = xSql & "  , M_企業.企業略称 AS 企業名称 "
	    xSql = xSql & "  , [SVG_棚卸一覧表2015].店舗CD "
	    xSql = xSql & "  , [SVG_棚卸一覧表2015].店舗名称 "
	    xSql = xSql & "  , MIN(部門CD) "
	    xSql = xSql & "  , '' AS 部門名称 "
	Case P_CON_SELECTMODE_BUMON
		xSql = xSql & "  , M_企業.企業略称 AS 企業名称 "
	    xSql = xSql & "  , [SVG_棚卸一覧表2015].店舗CD "
	    xSql = xSql & "  , [SVG_棚卸一覧表2015].店舗名称 "
	    xSql = xSql & "  , 部門CD "
	    xSql = xSql & "  , 部門名称 "
	End Select
	xSql = xSql & " FROM [SVG_棚卸一覧表2015] WITH(NOLOCK)"
	xSql = xSql & " LEFT JOIN M_企業  WITH(NOLOCK)"
	xSql = xSql & "     ON [SVG_棚卸一覧表2015].企業CD = M_企業.企業CD "
    xSql = xSql & " WHERE [SVG_棚卸一覧表2015].[作成日時] = ?"
    xSql = xSql & "   AND [SVG_棚卸一覧表2015].[AspitID] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate,19) '作成日時  , varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60) 'AspitID , nvarchar(60)
    
    If( vSelectMode = P_CON_SELECTMODE_BUMON )Then
    	If( aplngMeisaiSelCd <> "" )Then
	        xSql = xSql & " AND [SVG_棚卸一覧表2015].[企業CD] = ? "
	        Call xParameterList.AddNumeric(Split(aplngMeisaiSelCd,",")(0),8,0) '企業CD  , numeric(8,0)
	        xSql = xSql & " AND [SVG_棚卸一覧表2015].[店舗CD] = ? "
	        Call xParameterList.AddNumeric(Split(aplngMeisaiSelCd,",")(1),5,0) '店舗CD  , numeric(5,0)
	    End If
	End If
    
    xSql = xSql & " GROUP BY "
    xSql = xSql & "   [作成日時] "
    xSql = xSql & "  ,[AspitID] "
    xSql = xSql & "  ,[SVG_棚卸一覧表2015].[企業CD] "
    xSql = xSql & "  ,[企業CDL] "
    
	Select Case vSelectMode
	Case P_CON_SELECTMODE_KIGYO
		Select Case apintFcMode
	    Case G_CON_FC_MODE_NORMAL , G_CON_FC_MODE_SEE , G_CON_FC_MODE_SER
	    	xSql = xSql & "  , M_企業.企業略称 "
	    Case G_CON_FC_MODE_SVR
	    	xSql = xSql & "  , [企業名称SVR]  "
	    End Select
	Case P_CON_SELECTMODE_TENPO
		xSql = xSql & "  , M_企業.企業略称"
	    xSql = xSql & "  , [SVG_棚卸一覧表2015].[店舗CD] "
	    xSql = xSql & "  , [SVG_棚卸一覧表2015].[店舗名称] "
	Case P_CON_SELECTMODE_BUMON
		xSql = xSql & "  , M_企業.企業略称"
	    xSql = xSql & "  , [SVG_棚卸一覧表2015].[店舗CD] "
	    xSql = xSql & "  , [SVG_棚卸一覧表2015].[店舗名称] "
	    xSql = xSql & "  , 部門CD "
	    xSql = xSql & "  , 部門名称 "
	End Select	
	
	xSql = xSql & " ORDER BY "
	If( apintFcMode <> G_CON_FC_MODE_SER )Then
		xSql = xSql & "    [SVG_棚卸一覧表2015].[企業CD]"
	Else
		xSql = xSql & " CASE WHEN [SVG_棚卸一覧表2015].[企業CD] = [SVG_棚卸一覧表2015].[企業CDL] THEN 0 ELSE [SVG_棚卸一覧表2015].[企業CD] END "
	End If
	xSql = xSql & "  , [企業CDL]"
	Select Case vSelectMode
	Case P_CON_SELECTMODE_TENPO
	    xSql = xSql & "  , [SVG_棚卸一覧表2015].店舗CD "
	Case P_CON_SELECTMODE_BUMON
	    xSql = xSql & "  , [SVG_棚卸一覧表2015].店舗CD "
	    xSql = xSql & "  , 部門CD "
	End Select
	
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, rSetCnt, rSetTbl, "afGetSelListFromWorkData(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
	    ' 検索実行時は明細部セレクト先頭の値で明細を絞り込み
	    If apstrSourceId = "" Then
		    If( apintShuturyokuTanni = P_CON_SHUTURYOKU_TANNI_KIGYO )Then
				aplngMeisaiSelCd             = rSetTbl(P_CON_COL_SEL_KIGYO_CODE,0) & ",0,0"
			Else
				aplngMeisaiSelCd             = rSetTbl(P_CON_COL_SEL_KIGYO_CODE,0) & "," & rSetTbl(P_CON_COL_SEL_TENPO_CODE,0) & "," & rSetTbl(P_CON_COL_SEL_BUMON_CODE,0)
			End If
		End If
    Case SQL_DATA_NONE
        Erase rSetTbl
    Case Else
        'SQL_NG
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End Select


    Set xParameterList = Nothing
    
    afGetSelListFromWorkData = True

End Function


Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 21.10.26 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾
'*              : Rev 23.2.8 V2A9-398 棚卸関連機能の改修（先行着手分） By 村山
'************************************************************************
    Dim xSql
    Dim xSql_HyojiMeisai
    Dim xParameterList
    Dim xTemp
    Dim xTempCnt
    Dim xTempTbl()
    Dim xResultCode
    Dim xIdx
    Dim xMeisaiSelKigyoCd
    Dim xMeisaiSelTenpoCd
    Dim xMeisaiSelBumonCd
    
    afGetWorkDataList = False
    
    Set xParameterList = New ParameterList
    'SQL文(件数取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " COUNT(*) AS 件数"
	xSql = xSql & " FROM [SVG_棚卸一覧表2015]  WITH(NOLOCK)"
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & " AND [AspitID] = ?"
    xSql = xSql & " AND [行番号] > 0"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時  , varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID , nvarchar(60)
    
    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, xTemp, "afGetWorkDataList(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        aplngDataCount = CLng(xTemp)
        If( aplngDataCount <= 0 )Then
	        apintResultCode = G_CON_RESULT_CODE_NO_DATA
	        Set xParameterList = Nothing
	        Exit Function
	    End If
    Case SQL_DATA_NONE
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End Select
    
    xParameterList.Clear()
    
    'SQL文(表示用リスト取得)
    xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & "    [作成日時]"
	xSql = xSql & "  , [AspitID]"
	xSql = xSql & "  , [SVG_棚卸一覧表2015].[企業CD]"
	xSql = xSql & "  , [企業CDL]"
	xSql = xSql & "  , [企業名称L]"
	xSql = xSql & "  , [企業名称SVR]"
	xSql = xSql & "  , [企業名称R]"
	xSql = xSql & "  , [店舗CD]"
	xSql = xSql & "  , [店舗名称]"
	xSql = xSql & "  , [部門CD]"
	xSql = xSql & "  , [部門名称]"
	xSql = xSql & "  , [棚卸実施日]"
	xSql = xSql & "  , [発注分類CD]"
	xSql = xSql & "  , [発注分類名称]"
	xSql = xSql & "  , [優先順位]"
	xSql = xSql & "  , [大分類CD]"
	xSql = xSql & "  , [大分類名称]"
	xSql = xSql & "  , [中分類CD]"
	xSql = xSql & "  , [中分類名称]"
	xSql = xSql & "  , [企業食材CD]"
	xSql = xSql & "  , [企業食材名称]"
	xSql = xSql & "  , [規格]"
	xSql = xSql & "  , [棚卸数]"
	xSql = xSql & "  , [理論値ﾌﾗｸﾞ]"
	xSql = xSql & "  , ISNULL([棚卸金額],0) AS 棚卸金額"
	xSql = xSql & "  , [棚卸単価]"
	xSql = xSql & "  , [単位CD]"
	xSql = xSql & "  , [単位名称]"
	xSql = xSql & "  , [変換倍率]"
	xSql = xSql & "  , [行番号]"
	xSql = xSql & "  , ISNULL([合計用棚卸金額],0) AS 合計用棚卸金額"
	xSql = xSql & "  , ISNULL([合計用実棚卸金額],0) AS 合計用実棚卸金額"
	xSql = xSql & "  , M_企業.企業略称"
    xSql = xSql & "  , [棚卸単価_出力用]"
	xSql = xSql & "  , [合計用棚卸金額_出力用]"
	xSql = xSql & "  , [合計用実棚卸金額_出力用]"
	xSql = xSql & " FROM [SVG_棚卸一覧表2015]  WITH(NOLOCK)"
	xSql = xSql & " INNER JOIN M_企業 "
	xSql = xSql & "    ON M_企業.企業CD = [SVG_棚卸一覧表2015].企業CD "
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & " AND [AspitID] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID , nvarchar(60)

    '明細部セレクトによる明細の絞り込み(店舗ログイン以外)
	If( aplngMeisaiSelCd <> "" )Then
        xMeisaiSelKigyoCd = Split(aplngMeisaiSelCd,",")(0)
        xMeisaiSelTenpoCd = Split(aplngMeisaiSelCd,",")(1)
        xMeisaiSelBumonCd = Split(aplngMeisaiSelCd,",")(2)
    Else
        xMeisaiSelKigyoCd = aplngLogonKigyoCd
        xMeisaiSelTenpoCd = apintLogonTenpoCd
        xMeisaiSelBumonCd = 0
	End If
	
	If( xMeisaiSelKigyoCd <> 0 )Then
	    xSql = xSql & " AND [SVG_棚卸一覧表2015].[企業CD] = ? "
	    Call xParameterList.AddNumeric(xMeisaiSelKigyoCd, 8, 0)   '企業CD (Numeric , 8,0)
	End If
	
	If( apintShuturyokuTanni <> P_CON_SHUTURYOKU_TANNI_KIGYO)Then
	    xSql = xSql & " AND [店舗CD] = ? "
	    Call xParameterList.AddNumeric(xMeisaiSelTenpoCd, 5, 0)   '店舗CD (Numeric , 5,0)
	End If
    
	If( apintShuturyokuTanni <> P_CON_SHUTURYOKU_TANNI_KIGYO AND apintBumonListExistFlg = 1)Then
	    xSql = xSql & " AND [部門CD] = ? "
	    Call xParameterList.AddNumeric(xMeisaiSelBumonCd, 4, 0)   '部門CD (Numeric , 4,0)
	End If
	
	xSql_HyojiMeisai = xSql
	
    xSql = xSql & " ORDER BY "
    
	Select Case apintShuturyokuTanni
	Case P_CON_SHUTURYOKU_TANNI_KIGYO
    	xSql = xSql & " [SVG_棚卸一覧表2015].企業CD , 企業CDL "
	Case P_CON_SHUTURYOKU_TANNI_TENPO_SHOKUZAI
    	xSql = xSql & " [SVG_棚卸一覧表2015].企業CD , 企業CDL , 店舗CD , 部門CD "
	Case P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU
    	xSql = xSql & " [SVG_棚卸一覧表2015].企業CD , 企業CDL , 店舗CD , 部門CD , 発注分類CD"
    End Select    
    
    Select Case apintHyojijun
    Case P_CON_HYOJIJUN_SHOKUZAI_CODE
    	xSql = xSql & " , 企業食材CD , 行番号 "
    Case P_CON_HYOJIJUN_HACCHUBUNRUI
		xSql = xSql & " , 優先順位 , 企業食材CD , 行番号 "
    Case P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU
		xSql = xSql & " , 大分類CD , 中分類CD , 企業食材CD , 行番号 "
	End Select
    
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "afGetWorkDataList(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        Erase aparrRecordTbl
    Case Else
        'SQL_NG
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End Select

    xParameterList.Clear()
    
    
    
    'SQL文(同じ食材が複数の発注分類に含まれているかどうかのﾌﾗｸﾞ)
    xSql = ""
    xSql = xSql & "SELECT CASE WHEN MAX(食材CNT) > 1 THEN 1 ELSE 0 END "
    xSql = xSql & "FROM ("
    xSql = xSql & "    SELECT COUNT(企業食材CD) AS 食材CNT"
    xSql = xSql & "    FROM  ("
    xSql = xSql & "        SELECT DISTINCT"
    xSql = xSql & "          企業CD"
    xSql = xSql & "          , 企業CDL"
    xSql = xSql & "          , 店舗CD"
    xSql = xSql & "          , 部門CD"
    xSql = xSql & "          , 企業食材CD"
    xSql = xSql & "          , 発注分類CD"
    xSql = xSql & "        FROM ( " & xSql_HyojiMeisai & ") 表示明細 "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID , nvarchar(60)
	If( xMeisaiSelKigyoCd <> 0 )Then
	    Call xParameterList.AddNumeric(xMeisaiSelKigyoCd, 8, 0)   '企業CD (Numeric , 8,0)
	End If
	If( apintShuturyokuTanni <> P_CON_SHUTURYOKU_TANNI_KIGYO)Then
	    Call xParameterList.AddNumeric(xMeisaiSelTenpoCd, 5, 0)   '店舗CD (Numeric , 5,0)
	End If
	If( apintShuturyokuTanni <> P_CON_SHUTURYOKU_TANNI_KIGYO AND apintBumonListExistFlg = 1)Then
	    Call xParameterList.AddNumeric(xMeisaiSelBumonCd, 4, 0)   '部門CD (Numeric , 4,0)
	End If
    xSql = xSql & "      ) 発注分類単位食材一覧"
    xSql = xSql & "    GROUP BY"
    xSql = xSql & "      企業CD"
    xSql = xSql & "      , 企業CDL"
    xSql = xSql & "      , 店舗CD"
    xSql = xSql & "      , 部門CD"
    xSql = xSql & "      , 企業食材CD"
    xSql = xSql & "  ) 食材集約"
    
    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, apintShokuzaiFukusuHacchuBunruiExistFlg, "afGetWorkDataList(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    	apintShokuzaiFukusuHacchuBunruiExistFlg = 0
    Case Else
        'SQL_NG
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End Select

    xParameterList.Clear()
    
    apintBunruiBetuTanaoroshiKubun = 0
    If( apintShokuzaiFukusuHacchuBunruiExistFlg = 1 )Then
	    'SQL文(表示対象店舗企業のM_在庫ｺﾝﾄﾛｰﾙ.分類別棚卸区分を取得)
	    xSql = ""
	    xSql = xSql & "SELECT 分類別棚卸区分 "
	    xSql = xSql & "FROM M_在庫ｺﾝﾄﾛｰﾙ  WITH(NOLOCK)"
	    xSql = xSql & " WHERE 企業CD = ? "
		Call xParameterList.AddNumeric(aparrRecordTbl(P_CON_COL_KIGYO_CODE,0), 8, 0)   '企業CD (Numeric , 8,0)
	    
        xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, apintBunruiBetuTanaoroshiKubun, "afGetWorkDataList(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case SQL_DATA_NONE
            apintBunruiBetuTanaoroshiKubun = 0
        Case Else
            'SQL_NG
	        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
	        Set xParameterList = Nothing
	        Exit Function
        End Select

    End If

    Set xParameterList = Nothing
    
    afGetWorkDataList = True
    
End Function


Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'************************************************************************
Dim xMaxPage            '総ページ数
Dim xVisibleBtnPrev     '前ページボタン表示スタイル
Dim xVisibleBtnNext     '次ページボタン表示スタイル
Dim xIdx
    
    xVisibleBtnPrev = "hidden"
    xVisibleBtnNext = "hidden"
    If apintCurrentPage > 1 Then
        xVisibleBtnPrev = "visible"
    End If
    If aplngRecordCnt > 0 And apintCurrentPage < aplngMeisaiSelListCnt Then
        xVisibleBtnNext = "visible"
    End If
    
    If apstrSourceId = "" Then
        '検索ボタン押下時
%>
<table style="margin-top:10px">
<tr>
    <td width="100px">
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_PREV_DATA) %>" id="imgPagePrev_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="前ページに戻る" title="前ページに戻る"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="100px">
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_NEXT_DATA) %>" id="imgPageNext_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="次ページに進む" title="次ページに進む"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
</tr>
</table>
<div class="clearfix">
    <div class="divDescriptionFrame left" style="margin-bottom : 10px; width:670px;">
        <table>
        <colgroup>
            <col width="80px">
            <col width="*">
            <col width="220px">
            <col width="40px">
            <col width="60px">
            <col width="*">
            <col width="150px">
        </colgroup>
        <tr>
            <td>棚卸実施日</td>
            <td>：</td>
            <td>
                <% cwStr(cfFormatDateNengappi(apstrdateTanaoroshiDate) & "(" & Format(apstrdateTanaoroshiDate, "aaa") & ")" ) %>
            </td>
            <td>　</td>
            <td>出力単位</td>
            <td>：</td>
            <td>
				<% cwStr(apstrShuturyokuTanniMeisho) %>
            </td>
        </tr>
        <tr>
	        <% If( apintShuturyokuTanni = P_CON_SHUTURYOKU_TANNI_KIGYO )Then      '企業単位 %>
	        	<% If apintFcMode <> G_CON_FC_MODE_NORMAL Then %>
		            <td>企業名<% = cfIIf( apintFcMode = G_CON_FC_MODE_SEE , "(R)" , cfIIf( apintFcMode = G_CON_FC_MODE_SER ,"(E)" , "") ) %></td>
		            <td>：</td>
		            <td>
		            	<select id="lngKigyo_meisai" class="sel_100per" onChange="asReDisplay_MeisaiSearch(this);">
		            		<% For xIdx = 0 to aplngMeisaiSelListCnt - 1 %>
		            			<option value="<% cwStr(aparrMeisaiSelListTbl(P_CON_COL_SEL_KIGYO_CODE,xIdx) & ",0,0") %>"><% cwStr(aparrMeisaiSelListTbl(P_CON_COL_SEL_KIGYO_MEISHO,xIdx)) %></option>
		            		<% Next %>
	                    </select>
		            </td>
		         <% End If %>
		    <% Else %>
	        	<% If Not apblnIsTenpo Then %>
		            <td>店舗名</td>
		            <td>：</td>
		            <td>
		            	<select id="lngTenpo_meisai" class="sel_100per"  onChange="asReDisplay_MeisaiSearch(this);">
		            		<% For xIdx = 0 to aplngMeisaiSelListCnt - 1 %>
		            			<option value="<% cwStr(aparrMeisaiSelListTbl(P_CON_COL_SEL_KIGYO_CODE,xIdx) & "," & aparrMeisaiSelListTbl(P_CON_COL_SEL_TENPO_CODE,xIdx) & "," & aparrMeisaiSelListTbl(P_CON_COL_SEL_BUMON_CODE,xIdx)) %>">
		            			<% cwStr(aparrMeisaiSelListTbl(P_CON_COL_SEL_TENPO_MEISHO,xIdx)) %>
		            			</option>
		            		<% Next %>
	                    </select>
		            </td>
		            <% If apintFcMode = G_CON_FC_MODE_SEE OR apintFcMode = G_CON_FC_MODE_SER OR apintFcMode = G_CON_FC_MODE_SVR Then %>
			            <td>　</td>
			            <td>企業名<% = cfIIf( apintFcMode = G_CON_FC_MODE_SEE , "(R)" , cfIIf( apintFcMode = G_CON_FC_MODE_SER ,"(E)" , "") ) %></td>
			            <td>：</td>
			            <td><span id="spanKigyoMeisho"></span></td>
		            <% End If %>
		        <% End If %>
	        <% End If %>
        </tr>
        </table>
    </div>
</div>
<div id="divResult_MeisaiSearch">
<% Call asCreateHtml_MeisaiSearch_Result() %>
</div>
<%
    Else
        'ページ遷移時
        Call asCreateHtml_MeisaiSearch_Result()
    End If
%>
<input type="hidden" id="hidVisibleBtnPrev" value="<% cwStr(xVisibleBtnPrev) %>" />
<input type="hidden" id="hidVisibleBtnNext" value="<% cwStr(xVisibleBtnNext) %>" />
<% If( Not apblnIsTenpo )Then %>
	<input type="hidden" id="hidSelectedKigyoMeisho" value="<% cwStr(aparrRecordTbl(P_CON_COL_KIGYO_NAME,0)) %>" />
<% Else %>
	<input type="hidden" id="hidSelectedKigyoMeisho" value="" />
<% End If %>
<%

End Sub

Sub asCreateHtml_MeisaiSearch_Result()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Result()
'*  機能概要    : 検索処理結果HTMLを出力する(検索条件部以外)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'************************************************************************
Dim xIdx
	aplngTanaoroshiKinSum_DaiBunrui = 0
	aplngTanaoroshiKinSum_ChuBunrui = 0
	aplngTanaoroshiKinSum_HacchuBunrui = 0
	aplngTanaoroshiKinSum_HacchuBunrui_Jittana = 0
	aplngTanaoroshiKinSum_SyuturyokuTanni = 0
	aplngTanaoroshiKinSum_SyuturyokuTanni_Jittana = 0
%>
<table id="tblPageButtons" style="margin-bottom:8px">
<tr>
    <% If( aplngMeisaiSelListCnt > 1 )Then %>
	    <td width="90px">
			<img src="<% = G_CON_IMG_BTN_ALLDATA_PDF %>" name="imgAllDataPdf" alt="全データ出力" class="img_left img_button" style="margin-right: 10px;" />
	    </td>
	    <td width="90px">
			<img src="<% = G_CON_IMG_BTN_SELECTDATA_PDF %>" name="imgSelectDataPdf" alt="選択データ出力" class="img_left img_button" />
	    </td>
	<% Else %>
	    <td width="90px">
			<img src="<% = G_CON_IMG_BTN_DATA_PDF %>" name="imgDataPdf" alt="データ出力" class="img_left img_button" />
	    </td>
	    <td width="150px"></td>
	<% End If %>
	
	<% If( apintJittanaMinyuryokuHyojiKubun = P_CON_JITTANA_MINYURYOKU_HYOJI_KUBUN_YES )Then %>
		<td width="690px" class="cell_right" style="vertical-align:bottom;" nowrap>
			<% If( apintShuturyokuTanni <> P_CON_SHUTURYOKU_TANNI_KIGYO )Then %>
				<span style="color:red;">※「*」表記の食材は、棚卸数に理論値を表示しています。</span>
			<% Else %>
				<span style="color:red;">※「*」表記の食材は、棚卸数に理論値が含まれています。</span>
			<% End If %>
		</td>
	<% End If %>
</tr>
<% If apintShuturyokuTanni <> P_CON_SHUTURYOKU_TANNI_KIGYO AND apintBumonListExistFlg = 1 Then %>
	<tr>
	    <td colspan="2" style="padding-top:10px;" nowrap>
	        <span style="vertical-align:middle;">部門名：</span>
	        <select id="lngBumon_meisai" style="width:200px;"  onChange="asReDisplay_MeisaiSearch(this);">
		        <% For xIdx = 0 to aplngMeisaiBumonSelListCnt - 1 %>
		            <option value="<% cwStr(aparrMeisaiBumonSelListTbl(P_CON_COL_SEL_KIGYO_CODE,xIdx) & "," & aparrMeisaiBumonSelListTbl(P_CON_COL_SEL_TENPO_CODE,xIdx) & "," & aparrMeisaiBumonSelListTbl(P_CON_COL_SEL_BUMON_CODE,xIdx)) %>"
		            <% cwStr(cfCompareToSelected(aplngMeisaiSelCd, CStr(aparrMeisaiBumonSelListTbl(P_CON_COL_SEL_KIGYO_CODE,xIdx) & "," & aparrMeisaiBumonSelListTbl(P_CON_COL_SEL_TENPO_CODE,xIdx) & "," & aparrMeisaiBumonSelListTbl(P_CON_COL_SEL_BUMON_CODE,xIdx)))) %> >
		            <% cwStr(aparrMeisaiBumonSelListTbl(P_CON_COL_SEL_BUMON_MEISHO,xIdx)) %>
		            </option>
		        <% Next %>
		    </select>
	    </td>
	</tr>
<% End If %>
</table>
<table class="tbl_radius tbl_shadow tbl_border">
<%
Call asCreateHtml_MeisaiSearch_TableHeader()
If aplngRecordCnt > 0 Then
	apstrCellBGColor = "cell_field"
    For xIdx = 0 To aplngRecordCnt - 1
		Call asCreateHtml_MeisaiSearch_TableField_HyojijunHeader(xIdx)
        Call asCreateHtml_MeisaiSearch_TableField(xIdx)
        Call asCreateHtml_MeisaiSearch_TableField_HyojijunFooter(xIdx)
    Next
    If( apintHyojijun <> P_CON_HYOJIJUN_HACCHUBUNRUI )Then
		Call asCreateHtml_MeisaiSearch_TableField_SyuturyokuTanniFooter()
	End If
End If
%>
</table>
<% If( apintShuturyokuTanni = P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU AND CDbl(apintShokuzaiFukusuHacchuBunruiExistFlg) = 1 AND CDbl(apintBunruiBetuTanaoroshiKubun) = 0 )Then %>
    <table>
    <tr><td style="text-align:left;" >
        <span style="color:red;">※同じ食材が複数の発注分類に含まれています。</span>
    </td></tr>
    </table>
<% End If %>
		

<input type="hidden" id="hidMeisaiSearchResult" value="0" />
<input type="hidden" id="strWorkCreateDate"     value="<% cwStr(apstrWorkCreateDate) %>" />
<input type="hidden" id="lngRecordCnt"          value="<% cwStr(aplngRecordCnt) %>" />
<input type="hidden" id="hidCurrentPage"        value="<% cwStr(apintCurrentPage) %>" />
<input type="hidden" id="hidShuturyokuTanni"    value="<% cwStr(apintShuturyokuTanni) %>" />
<input type="hidden" id="hidHyojijun"           value="<% cwStr(apintHyojijun) %>" />
<input type="hidden" id="hidJittanaMinyuryokuHyojiKubun" value="<% cwStr(apintJittanaMinyuryokuHyojiKubun) %>" />
<input type="hidden" id="hidlngMeisaiSelListCnt" value="<% cwStr(aplngMeisaiSelListCnt) %>" />
<input type="hidden" id="strSourceId" />
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'************************************************************************
%>
<colgroup>
    <col width="150px"><%'食材コード%>
    <col width="300px"><%'食材名%>
    <col width="220px"><%'規格%>
    <col width="70px"><%'棚卸数%>
    <col width="20px"><%'理論値ﾌﾗｸﾞ%>
    <col width="60px"><%'棚卸単位%>
    <col width="60px"><%'評価単価%>
    <col width="70px"><%'棚卸金額%>
</colgroup>
<tr>
    <td class="cell_header cell_center" nowrap>食材コード</td>
    <td class="cell_header cell_center" nowrap>食材名</td>
    <td class="cell_header cell_center" nowrap>規格</td>
	<td class="cell_header cell_center" colspan="2" nowrap>棚卸数</td>
    <td class="cell_header cell_center" nowrap>棚卸単位</td>
    <td class="cell_header cell_center" nowrap>評価単価</td>
    <td class="cell_header cell_center" nowrap>棚卸金額</td>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableField_HyojijunHeader(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField_HyojijunHeader()
'*  機能概要    : 検索処理結果のテーブル明細HTML(表示順・出力単位の単位ごとのﾍｯﾀﾞ部分)を出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'************************************************************************
	If apintHyojijun = P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU Then
    	If( vIdx = 0 )Then
    		'先頭行であれば、大分類・中分類のﾍｯﾀﾞを表示
			Call asCreateHtml_MeisaiSearch_TableField_DaiAndChuBunruiHeader(vIdx)
		ElseIf( CStr(aparrRecordTbl(P_CON_COL_DAIBUNRUI_CODE,vIdx-1)) <> CStr(aparrRecordTbl(P_CON_COL_DAIBUNRUI_CODE,vIdx)) )Then
			'前のレコードの大分類CD <> 現在のレコードの大分類CD → 大分類・中分類のﾍｯﾀﾞを表示
			Call asCreateHtml_MeisaiSearch_TableField_DaiAndChuBunruiHeader(vIdx)
		ElseIf( CStr(aparrRecordTbl(P_CON_COL_CHUBUNRUI_CODE,vIdx-1)) <> CStr(aparrRecordTbl(P_CON_COL_CHUBUNRUI_CODE,vIdx)) )Then
			'前のレコードの中分類CD <> 現在のレコードの中分類CD → 中分類ﾍｯﾀﾞを表示
			Call asCreateHtml_MeisaiSearch_TableField_ChuBunruiHeader(vIdx)
		End If
	End If
	
	If( apintShuturyokuTanni = P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU )Then
    	If( vIdx = 0 )Then
			asCreateHtml_MeisaiSearch_TableField_HacchuBunruiHeader(vIdx)
		ElseIf( CStr(aparrRecordTbl(P_CON_COL_HACCHUBUNRUI_CODE,vIdx-1)) <> CStr(aparrRecordTbl(P_CON_COL_HACCHUBUNRUI_CODE,vIdx)) )Then
			asCreateHtml_MeisaiSearch_TableField_HacchuBunruiHeader(vIdx)
		End If
	End If
End Sub


Sub asCreateHtml_MeisaiSearch_TableField_DaiAndChuBunruiHeader(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField_DaiChuHeader()
'*  機能概要    : 検索処理結果のテーブル明細HTML(大分類＋中分類のﾍｯﾀﾞ部分)を出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'************************************************************************
Dim xDaiBunruiCode
	xDaiBunruiCode = CStr(aparrRecordTbl(P_CON_COL_DAIBUNRUI_CODE,vIdx))
	If( xDaiBunruiCode = "0" )Then
		xDaiBunruiCode = ""
	End If
%>
<tr>
	<td class="cell_field cell_field_sum1 cell_left" style="padding-left:10px;" nowrap colspan="8">
	大分類　：　<% cwStr(xDaiBunruiCode) %>　　<% cwStr(aparrRecordTbl(P_CON_COL_DAIBUNRUI_NAME,vIdx)) %>
	</td>
<tr>
<% 
Call asCreateHtml_MeisaiSearch_TableField_ChuBunruiHeader(vIdx)

End Sub


Sub asCreateHtml_MeisaiSearch_TableField_ChuBunruiHeader(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField_ChuBunruiHeader()
'*  機能概要    : 検索処理結果のテーブル明細HTML(中分類のﾍｯﾀﾞ部分)を出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'************************************************************************
Dim xChuBunruiCode
	xChuBunruiCode = CStr(aparrRecordTbl(P_CON_COL_CHUBUNRUI_CODE,vIdx))
	If( xChuBunruiCode = "0" )Then
		xChuBunruiCode = ""
	End If
%>
<tr>
	<td class="cell_field cell_field_sum1 cell_left" style="padding-left:20px;" nowrap colspan="8">
	中分類　：　<% = xChuBunruiCode  %>　<% cwStr(aparrRecordTbl(P_CON_COL_CHUBUNRUI_NAME,vIdx)) %>
	</td>
<tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableField_HacchuBunruiHeader(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField_DaiChuHeader()
'*  機能概要    : 検索処理結果のテーブル明細HTML(発注分類のﾍｯﾀﾞ部分)を出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'************************************************************************
Dim xlngHacchuBunruiCd	
	xlngHacchuBunruiCd = CDbl(RIGHT(CStr(aparrRecordTbl(P_CON_COL_HACCHUBUNRUI_CODE,vIdx)),4))
%>
<tr>
	<td class="cell_field cell_field_sum2 cell_left" style="padding-left:10px;" nowrap colspan="8">
		発注分類　：　<% cwStr(cfIIf( CStr(aparrRecordTbl(P_CON_COL_HACCHUBUNRUI_CODE,vIdx)) <> "99999" , xlngHacchuBunruiCd ,"" ) & "　" & aparrRecordTbl(P_CON_COL_HACCHUBUNRUI_NAME,vIdx)) %>
	</td>
</tr>
<% 
End Sub



Sub asCreateHtml_MeisaiSearch_TableField_HyojijunFooter(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField_HyojijunFooter()
'*  機能概要    : 各集計変数への足し込み・初期化を行い、検索処理結果のテーブル明細HTML(表示順・出力単位の単位ごとのﾌｯﾀ部分)を出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'*              : Rev 23.2.8 V2A9-398 棚卸関連機能の改修（先行着手分） By 村山
'************************************************************************
	aplngTanaoroshiKinSum_SyuturyokuTanni = aplngTanaoroshiKinSum_SyuturyokuTanni + CCur(aparrRecordTbl(P_CON_COL_SHUTSURYOKU_TANAOROSHI_KIN,vIdx))
	aplngTanaoroshiKinSum_SyuturyokuTanni_Jittana = aplngTanaoroshiKinSum_SyuturyokuTanni_Jittana + CCur(aparrRecordTbl(P_CON_COL_SHUTSURYOKU_JITTANA_KIN,vIdx))
	
	If( apintHyojijun = P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU )Then
	'食材大分類/中分類順におけるヘッダ・フッタ出力・集計変数への足し込み・初期化
        aplngTanaoroshiKinSum_DaiBunrui       = aplngTanaoroshiKinSum_DaiBunrui   + CCur(aparrRecordTbl(P_CON_COL_SHUTSURYOKU_TANAOROSHI_KIN,vIdx))
        aplngTanaoroshiKinSum_ChuBunrui       = aplngTanaoroshiKinSum_ChuBunrui   + CCur(aparrRecordTbl(P_CON_COL_SHUTSURYOKU_TANAOROSHI_KIN,vIdx))
		If( vIdx = aplngRecordCnt - 1 )Then
			Call asCreateHtml_MeisaiSearch_TableField_DaiAndChuBunruiFooter(vIdx)
			aplngTanaoroshiKinSum_DaiBunrui = 0
			aplngTanaoroshiKinSum_ChuBunrui = 0
			apstrCellBGColor = "cell_field"    'セル色も初期化
		ElseIf( CStr(aparrRecordTbl(P_CON_COL_DAIBUNRUI_CODE,vIdx)) <> CStr(aparrRecordTbl(P_CON_COL_DAIBUNRUI_CODE,vIdx+1)) )Then
			Call asCreateHtml_MeisaiSearch_TableField_DaiAndChuBunruiFooter(vIdx)
			aplngTanaoroshiKinSum_DaiBunrui = 0
			aplngTanaoroshiKinSum_ChuBunrui = 0
			apstrCellBGColor = "cell_field"
		ElseIf( CStr(aparrRecordTbl(P_CON_COL_CHUBUNRUI_CODE,vIdx)) <> CStr(aparrRecordTbl(P_CON_COL_CHUBUNRUI_CODE,vIdx+1)) )Then
			Call asCreateHtml_MeisaiSearch_TableField_ChuBunruiFooter(vIdx)
			aplngTanaoroshiKinSum_ChuBunrui = 0
			apstrCellBGColor = "cell_field"
		End If
	End If
	
	If( apintShuturyokuTanni = P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU )Then
	'店舗単位(発注分類単位)におけるヘッダ・フッタ出力・集計変数への足し込み・初期化
        aplngTanaoroshiKinSum_HacchuBunrui         = aplngTanaoroshiKinSum_HacchuBunrui         + CCur(aparrRecordTbl(P_CON_COL_SHUTSURYOKU_TANAOROSHI_KIN,vIdx))
        aplngTanaoroshiKinSum_HacchuBunrui_Jittana = aplngTanaoroshiKinSum_HacchuBunrui_Jittana + CCur(aparrRecordTbl(P_CON_COL_SHUTSURYOKU_JITTANA_KIN,vIdx))
		If( vIdx = aplngRecordCnt - 1 )Then
			Call asCreateHtml_MeisaiSearch_TableField_HacchuBunruiFooter(vIdx)
			aplngTanaoroshiKinSum_HacchuBunrui = 0
			aplngTanaoroshiKinSum_HacchuBunrui_Jittana = 0
			apstrCellBGColor = "cell_field"
		ElseIf( CStr(aparrRecordTbl(P_CON_COL_HACCHUBUNRUI_CODE,vIdx)) <> CStr(aparrRecordTbl(P_CON_COL_HACCHUBUNRUI_CODE,vIdx+1)) )Then
			Call asCreateHtml_MeisaiSearch_TableField_HacchuBunruiFooter(vIdx)
			aplngTanaoroshiKinSum_HacchuBunrui = 0
			aplngTanaoroshiKinSum_HacchuBunrui_Jittana = 0
			apstrCellBGColor = "cell_field"
		End If
	End If
	
End Sub




Sub asCreateHtml_MeisaiSearch_TableField_ChuBunruiFooter(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField_ChuBunruiFooter()
'*  機能概要    : 検索処理結果のテーブル明細HTML(中分類のﾌｯﾀ部分)を出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'************************************************************************
%>
<tr>
	<td class="cell_field cell_field_sum1 cell_right" style="padding-right:10px;" nowrap colspan="7">
	中分類　<% cwStr(aparrRecordTbl(P_CON_COL_CHUBUNRUI_NAME,vIdx)) %>　　計　　
	</td>
	<td class="cell_field cell_field_sum1 cell_right" nowrap>
		<% cwStr(FormatNumber(aplngTanaoroshiKinSum_ChuBunrui,False,True,False,True)) %>
	</td>
<tr>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_TableField_DaiAndChuBunruiFooter(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField_DaiAndChuBunruiFooter()
'*  機能概要    : 検索処理結果のテーブル明細HTML(中分類＋大分類のﾌｯﾀ部分)を出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'************************************************************************
Call asCreateHtml_MeisaiSearch_TableField_ChuBunruiFooter(vIdx)
%>
<tr>
	<td class="cell_field cell_field_sum1 cell_right" style="padding-right:10px;" nowrap colspan="7">
	大分類　<% cwStr(aparrRecordTbl(P_CON_COL_DAIBUNRUI_NAME,vIdx)) %>　　計　　
	</td>
	<td class="cell_field cell_field_sum1 cell_right" nowrap>
		<% cwStr(FormatNumber(aplngTanaoroshiKinSum_DaiBunrui,False,True,False,True)) %>
	</td>
<tr>
<% 
End Sub

Sub asCreateHtml_MeisaiSearch_TableField_HacchuBunruiFooter(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField_DaiAndChuBunruiFooter()
'*  機能概要    : 検索処理結果のテーブル明細HTML(発注分類のﾌｯﾀ部分)を出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'************************************************************************
%>
<tr>
	<td class="cell_field cell_field_sum2 cell_right" style="padding-right:10px;" nowrap colspan="7">
	発注分類　<% cwStr(aparrRecordTbl(P_CON_COL_HACCHUBUNRUI_NAME,vIdx)) %>　　計　　
	</td>
	<td class="cell_field cell_field_sum2 cell_right" nowrap>
		<% cwStr(FormatNumber(aplngTanaoroshiKinSum_HacchuBunrui,False,True,False,True)) %>
	</td>
<tr>
<% If( apintJittanaMinyuryokuHyojiKubun = P_CON_JITTANA_MINYURYOKU_HYOJI_KUBUN_YES )Then %>
	<tr>
		<td class="cell_field cell_field_sum2 cell_right" style="padding-right:10px;" nowrap colspan="7">
		（内、実棚金額 計） 　
		</td>
		<td class="cell_field cell_field_sum2 cell_right" nowrap>
			<% cwStr(FormatNumber(aplngTanaoroshiKinSum_HacchuBunrui_Jittana,False,True,False,True)) %>
		</td>
	<tr>
<% End If %>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableField_SyuturyokuTanniFooter()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField_SyuturyokuTanniFooter()
'*  機能概要    : 検索処理結果のテーブル明細HTML(出力単位ごとのﾌｯﾀ部分)を出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'************************************************************************
	Select Case apintShuturyokuTanni
	Case P_CON_SHUTURYOKU_TANNI_KIGYO
		%>
		<tr>
			<td class="cell_field cell_field_sum2 cell_right" style="padding-right:10px;" nowrap colspan="7">
			企業　計　
			</td>
			<td class="cell_field cell_field_sum2 cell_right" nowrap>
				<% cwStr(FormatNumber(aplngTanaoroshiKinSum_SyuturyokuTanni,False,True,False,True)) %>
			</td>
		<tr>
		<%
	Case P_CON_SHUTURYOKU_TANNI_TENPO_SHOKUZAI
		%>
		<tr>
			<td class="cell_field cell_field_sum2 cell_right" style="padding-right:10px;" nowrap colspan="7">
			<% = cfIIf(apintBumonListExistFlg=1,"部門　" & aparrRecordTbl(P_CON_COL_BUMON_NAME,0) ,"店舗　" & aparrRecordTbl(P_CON_COL_TENPO_NAME,0)) %>　　計　
			</td>
			<td class="cell_field cell_field_sum2 cell_right" nowrap>
				<% cwStr(FormatNumber(aplngTanaoroshiKinSum_SyuturyokuTanni,False,True,False,True)) %>
			</td>
		<tr>
		<%
	End Select
	%>
	<% If( apintJittanaMinyuryokuHyojiKubun = P_CON_JITTANA_MINYURYOKU_HYOJI_KUBUN_YES )Then %>
		<tr>
			<td class="cell_field cell_field_sum2 cell_right" style="padding-right:10px;" nowrap colspan="7">
			（内、実棚金額 計）　
			</td>
			<td class="cell_field cell_field_sum2 cell_right" nowrap>
				<% cwStr(FormatNumber(aplngTanaoroshiKinSum_SyuturyokuTanni_Jittana,False,True,False,True)) %>
			</td>
		<tr>
	<% End If %>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*              : (食材CD,食材名,規格,棚卸金額については、同一食材CDでまとめた表示をする)
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'*              : Rev 21.11.11 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾
'*              : Rev 23.2.8 V2A9-398 棚卸関連機能の改修（先行着手分） by 村山
'************************************************************************
    Const IDX_SHOKUZAI_CODE     = 19
    Const IDX_SHOKUZAI_NAME     = 20
    Const IDX_KIKAKU            = 21
    Const IDX_TANAOROSHI_SU     = 22
    Const IDX_RIRONCHI_FLG      = 23
    Const IDX_TANAOROSHI_TANNI  = 27
    Const IDX_TANKA             = 25
    Const IDX_TANAOROSHI_KIN    = 30
    Const IDX_SHUTSURYOKU_TANKA = 33
    Const IDX_SHUTSURYOKU_TANAOROSHI_KIN  = 34
    
    'RowSpanの計算
    Dim xShokuzaiMeiOutputFlg
    Dim xShokuzaiMeiRowSpan
    
    'セルの背景色class
    Dim xCellBGColor
    
	xShokuzaiMeiOutputFlg = 0
	xShokuzaiMeiRowSpan = 1
	
	If( vIdx = 0 )Then
		'1行目であれば、無条件に食材CD , 食材名 出力
		xShokuzaiMeiOutputFlg = 1
		xShokuzaiMeiRowSpan =  afCalcRowspan(vIdx)
        
    Else
    	If( CStr(aparrRecordTbl(P_CON_COL_SHOKUZAI_CODE,vIdx-1)) <> CStr(aparrRecordTbl(P_CON_COL_SHOKUZAI_CODE,vIdx)) )Then
			xShokuzaiMeiOutputFlg = 1
			xShokuzaiMeiRowSpan =  afCalcRowspan(vIdx)
		ElseIf( apintShuturyokuTanni = P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU )Then
			If( CStr(aparrRecordTbl(P_CON_COL_HACCHUBUNRUI_CODE,vIdx-1)) <> CStr(aparrRecordTbl(P_CON_COL_HACCHUBUNRUI_CODE,vIdx)) )Then
				xShokuzaiMeiOutputFlg = 1
				xShokuzaiMeiRowSpan =  afCalcRowspan(vIdx)
			End If
		End If
	End If
	
	If( xShokuzaiMeiOutputFlg = 1 )Then
		If( apstrCellBGColor = "cell_field" )Then
			apstrCellBGColor = "cell_field_odd"			'-- 白色
		Else
			apstrCellBGColor = "cell_field"				'-- 茶色
		End If
	End If
%>
<tr>
<% If( xShokuzaiMeiOutputFlg = 1 )Then %>
    <td class="<% cwStr(apstrCellBGColor) %> cell_left" rowspan="<% cwStr(xShokuzaiMeiRowSpan) %>" nowrap>
         <% cwStr(aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx)) %>
    </td>
    <td class="<% cwStr(apstrCellBGColor) %> cell_left" rowspan="<% cwStr(xShokuzaiMeiRowSpan) %>" nowrap>
         <% cwStr(aparrRecordTbl(IDX_SHOKUZAI_NAME, vIdx)) %>
    </td>
    <td class="<% cwStr(apstrCellBGColor) %> cell_left" rowspan="<% cwStr(xShokuzaiMeiRowSpan) %>" nowrap>
         <% cwStr(aparrRecordTbl(IDX_KIKAKU, vIdx)) %>
    </td>
<% End If %>
    <% If( apintJittanaMinyuryokuHyojiKubun = P_CON_JITTANA_MINYURYOKU_HYOJI_KUBUN_YES )Then %>
	    <td class="<% cwStr(apstrCellBGColor) %> cell_right" nowrap>
	         <% cwStr(FormatNumber(CCur(aparrRecordTbl(IDX_TANAOROSHI_SU, vIdx)),3,True,False,True)) %>
	    </td>
	    <td class="<% cwStr(apstrCellBGColor) %> cell_left" nowrap>
	         <span style="color:red;"><% = cfIIf( CDbl(aparrRecordTbl(IDX_RIRONCHI_FLG, vIdx)) = 1 , "*" , "") %></span>
	    </td>
	<% Else %>
	    <td class="<% cwStr(apstrCellBGColor) %> cell_right" colspan="2" nowrap>
	         <% cwStr(FormatNumber(CCur(aparrRecordTbl(IDX_TANAOROSHI_SU, vIdx)),3,True,False,True)) %>
	    </td>
	<% End If %>
    <td class="<% cwStr(apstrCellBGColor) %> cell_center" nowrap>
         <% cwStr(aparrRecordTbl(IDX_TANAOROSHI_TANNI, vIdx)) %>
    </td>
    <td class="<% cwStr(apstrCellBGColor) %> cell_right" nowrap>
         <% cwStr(FormatNumber(CCur(aparrRecordTbl(IDX_SHUTSURYOKU_TANKA, vIdx)),2,True,False,True)) %>
    </td>
<% If( xShokuzaiMeiOutputFlg = 1 )Then %>
    <td class="<% cwStr(apstrCellBGColor) %> cell_right" rowspan="<% cwStr(xShokuzaiMeiRowSpan) %>" nowrap>
         <% cwStr(FormatNumber(CCur(aparrRecordTbl(IDX_SHUTSURYOKU_TANAOROSHI_KIN, vIdx)),False,True,False,True)) %>
    </td>
<% End If %>
</tr>
<%
End Sub



Function afCalcRowspan(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub afCalcRowspan()
'*  機能概要    : 渡されたindex以降同じ食材CDの行のRowSpanを計算し、返す
'*  引数        : vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'************************************************************************
	Dim xIdx
	
	xIdx = vIdx
	afCalcRowspan = 1
	Do while( xIdx+1 < aplngRecordCnt )
		If( CStr(aparrRecordTbl(P_CON_COL_SHOKUZAI_CODE,xIdx)) <> CStr(aparrRecordTbl(P_CON_COL_SHOKUZAI_CODE,xIdx+1)) )Then
			Exit Do
		End If
		
		'発注分類ごとの出力単位の場合
		If( apintShuturyokuTanni = P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU )Then
			If( CStr(aparrRecordTbl(P_CON_COL_HACCHUBUNRUI_CODE,xIdx)) <> CStr(aparrRecordTbl(P_CON_COL_HACCHUBUNRUI_CODE,xIdx+1)) )Then
				Exit Do
			End If
		End If
		
		
		afCalcRowspan = afCalcRowspan + 1
		xIdx = xIdx + 1
	Loop
End Function



Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(apintResultCode) %>" />
<%  
End Sub
%>
