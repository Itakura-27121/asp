<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tjr240/const.asp"-->
<!--#INCLUDE FILE="../tjr240/meisai_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
'*              : Rev 14.10.22 MonitorLog出力 by 西野
'*              : Rev 17.10.10 No.17_030  ソフトメリット連携時の固有データのcsvダウンロード機能追加（s-707）by 藤本
'*              : Rev 17.11.28 検索条件で「配送パターンごとに改ページする」を選択するとエラーとなる不具合の修正 by 藤本
'*              : Rev 18.8.29  【保守対応】数量表示不具合対応(help-2978 s-886) by tamura
'*              : Rev 18.10.31 全営業所の受注予定照会DL機能(s-895) by 石川
'*              : Rev 20.1.30 No.34 店舗価格、本部価格の表示の改修（s-1014） by 川浪
'*              : Rev 23.4.28 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'*              : Rev 24.1.15  V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 白水
'************************************************************************
	'■定数宣言
	Const P_CON_IDX_KIGYOTENPO_TANNI_KIGYO_CODE			    = 0
	Const P_CON_IDX_KIGYOTENPO_TANNI_KIGYO_NAME			    = 1
	Const P_CON_IDX_KIGYOTENPO_TANNI_TENPO_CODE			    = 2
	Const P_CON_IDX_KIGYOTENPO_TANNI_TENPO_NAME			    = 3
	Const P_CON_IDX_KIGYOTENPO_TANNI_JUCHU_KENSU		    = 4
	Const P_CON_IDX_KIGYOTENPO_TANNI_JUCHU_KINGAKU		    = 5
	Const P_CON_IDX_KIGYOTENPO_TANNI_HAISOUPATTERN_CODE     = 6
	Const P_CON_IDX_KIGYOTENPO_TANNI_HAISOUPATTERN_NAME     = 7
	Const P_CON_IDX_KIGYOTENPO_TANNI_NOUHINBI			    = 8
	Const P_CON_IDX_KIGYOTENPO_TANNI_YOUBI			        = 9
	Const P_CON_IDX_KIGYOTENPO_TANNI_ROWSPAN                = 10
        '--▽出力時、受注予定金額制御のときに使用
	Const P_CON_IDX_MEISAI_TENPO_SHIIRE_TANKA_KUBUN         = 11
	
	
	Const P_CON_IDX_MEISAI_TANNI_NOUHINBI                   = 0
	Const P_CON_IDX_MEISAI_TANNI_SHOKUZAI_CODE              = 1
	Const P_CON_IDX_MEISAI_TANNI_SHOKUZAI_NAME              = 2
	Const P_CON_IDX_MEISAI_TANNI_KIKAKU                     = 3
	Const P_CON_IDX_MEISAI_TANNI_IRISU                      = 4
	Const P_CON_IDX_MEISAI_TANNI_JUCHU_AMOUNT               = 5
	Const P_CON_IDX_MEISAI_TANNI_HACCHU_TANNI               = 6
	Const P_CON_IDX_MEISAI_TANNI_HAISOUPATTERN_CODE         = 7
	Const P_CON_IDX_MEISAI_TANNI_HAISOUPATTERN_NAME         = 8
	'--▽出力方法が【食材別・店舗毎】OR 【店舗別・食材毎】のときに使用
	Const P_CON_IDX_MEISAI_TANNI_KIGYO_CODE                 = 9
	Const P_CON_IDX_MEISAI_TANNI_KIGYO_NAME                 = 10
	Const P_CON_IDX_MEISAI_TANNI_TENPO_CODE                 = 11
	Const P_CON_IDX_MEISAI_TANNI_TENPO_NAME                 = 12
	'--▽出力方法が【食材別・店舗毎】のときに使用
	Const P_CON_IDX_MEISAI_TANNI_ALL_SUM                    = 13
	Const P_CON_IDX_MEISAI_TANNI_KIGYO_SUM                  = 14
	Const P_CON_IDX_MEISAI_TANNI_TENPO_SUM                  = 15
	Const P_CON_IDX_MEISAI_TANNI_TENPO_COUNT                = 16
	'--*出力順が【納品日・食材・店舗】の時に使用
	Const P_CON_IDX_MEISAI_TANNI_HAISOUPATTERN_KEY          = 17
	'--*出力順が【食材・店舗・納品日】の時に使用
	Const P_CON_IDX_MEISAI_TANNI_NOUHINBI_COUNT             = 16
	Const P_CON_IDX_MEISAI_TANNI_TENPO_NOUHINBI_COUNT       = 17
	'--▽出力方法が【店舗別・食材毎】のときに使用
	Const P_CON_IDX_MEISAI_TANNI_KIGYOTENPO_KEY             = 13
	Const P_CON_IDX_MEISAI_TANNI_TENPO_SUM_EACH_SHOKUZAI    = 14

	
	Dim xintOutputTanni         '出力単位
	Dim xintOutputOrder         '出力順(検索条件表示部で使用)
	Dim xstrNouhinbiFrom        '納品日FROM
	Dim xstrNouhinbiTo          '納品日TO
	Dim xstrKigyoName           '企業名（検索条件表示部で使用）
	Dim xstrHaisouPatternName   '配送パターン名（検索条件表示部で使用）
	
	Call csMonitorLog("meisai_ajax_search.asp", "START")
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------------
	' POSTされた値を取得
	'--------------------------------------------------------
	Set apRequestDataMap = New RequestDataMap
	apstrLogName				= apRequestDataMap.GetStr("strLogName")
	apstrKitenDay               = apRequestDataMap.GetStr("idSelect_Common_KitenDay")
    apintEigyoshoSelectCd       = apRequestDataMap.GetInt("idSelect_Common_EigyoshoSelectCd", 0)
	apstrNouhinbiLbl            = apRequestDataMap.GetStr("hidNouhinbiLbl")
	
	apExistTohoOrderingGroupUseFlg = apRequestDataMap.GetBool("blnExistTohoOrderingGroupUseFlg")
	apintOutputTanni		    = apRequestDataMap.GetInt("intOutputTanni", P_CON_OUTPUT_TANNI_KIGYO) 
	apEigyoshoResultFlg         = apRequestDataMap.GetBool("blnEigyoshoResultFlg")
	apintSelectEigyoshoCd		= apRequestDataMap.GetStr("idEigyoshoSelector")
	apstrKigyoCd				= apRequestDataMap.GetStr("strKigyoCd")
	apstrHaisouPatternCd		= apRequestDataMap.GetStr("strHaisouPatternCd")
	apintKaiPageHaisouPattern   = apRequestDataMap.GetInt("intKaiPageHaisouPattern", 0)
	apdateNouhinbiFrom		    = apRequestDataMap.GetStr("dateNouhinbiFrom")
	apdateNouhinbiTo			= apRequestDataMap.GetStr("dateNouhinbiTo")
	apstrShiwakeGroupCd         = apRequestDataMap.GetStr("strShiwakeGroupCd")
	apstrShokuzaiCodeFrom		= apRequestDataMap.GetStr("strShokuzaiCodeFrom")
	apstrShokuzaiCodeTo		    = apRequestDataMap.GetStr("strShokuzaiCodeTo")
	apstrShokuzaiCode			= apRequestDataMap.GetStr("strShokuzaiCode")
	apintShokuzaiCodeMethod	    = apRequestDataMap.GetInt("intShokuzaiCodeShiteiMethod", G_CON_SHITEI_METHOD_VALUE)
	apstrShokuzaiName			= apRequestDataMap.GetStr("strShokuzaiName")
	apintJuchuKakuteiKubun      = apRequestDataMap.GetInt("intJuchuKakuteiKubun", P_CON_JUCHU_KAKUTEI_KUBUN_ONLY_MIKAKUTEI)
	apintShukeiTanni            = apRequestDataMap.GetInt("intShukeiTanni", P_CON_SHUKEI_TANNI_KIKAN)
	apintOutputMethod           = apRequestDataMap.GetInt("intOutputMethod", P_CON_OUTPUT_METHOD_SHOKUZAI_EACH_TENPO)
	apintOutputOrder            = apRequestDataMap.GetInt("intOutputOrder", P_CON_OUTPUT_ORDER_NOUHINBI_SHOKUZAI_TENPO)
	apintDisplayTanni           = apRequestDataMap.GetInt("intDisplayTanni", P_CON_DISPLAY_TANNI_HACCHU)
	
	apstrWorkCreateDate			= apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
	apstrSourceId				= apRequestDataMap.GetStr("strSourceId")
    '検索後、明細からダウンロードも可能であるためダウンロードフラグを立てる
    apblnDownloadFlg            = True
	apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL  
	
	xintOutputTanni = apintOutputTanni
	Select Case apstrSourceId
	Case "imgCmdOrdersByStore"
	    xintOutputTanni = P_CON_OUTPUT_TANNI_TENPO
	Case "imgCmdOrdersContents"
	    xintOutputTanni = P_CON_OUTPUT_TANNI_MEISAI
	End Select
	
	xintOutputOrder = apintOutputOrder
	If apintShukeiTanni = P_CON_SHUKEI_TANNI_KIKAN Or apintOutputMethod = P_CON_OUTPUT_METHOD_EACH_SHOKUZAI Then
	    xintOutputOrder = P_CON_OUTPUT_ORDER_NONE
	End If
	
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
	If apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
		If apstrSourceId = "" Then
		    Call asCreateHtml_MeisaiSearch()
		Else
		    Call asCreateHtml_Meisai_ResultDiv()
		End If
	Else
		Response.Clear()
		Call asCreateHtml_MeisaiSearch_Error()
	End If
	Set apRequestDataMap = Nothing
	
	Call csMonitorLog("meisai_ajax_search.asp", "END" & vbCrLf)
	
Sub asMain_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asMain_MeisaiSearch()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
'************************************************************************
    
    Call csMonitorLog("meisai_ajax_search.asp", "asMain_MeisaiSearch")
	
	If apstrSourceId = "" Then
	    '--------------------------------------------------------
		' 食材特殊フォーマット使用ﾌﾗｸﾞ等の取得
		'--------------------------------------------------------
		If Not afGetHacchuKihonData(apintSpecialFormatFlg, apintNouhinsakiFlg) Then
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
		If Not afInsertWork_MeisaiSearch() Then
			Exit Sub
		End If
		
	Else
		'--------------------------------------------------------
		' 画面の内容をワークテーブルに反映
		'--------------------------------------------------------
		If Not afUpdateWork_Input() Then
			Exit Sub
		End If
	End If
	
	
	If xintOutputTanni = P_CON_OUTPUT_TANNI_MEISAI Then
	'--*出力単位が【受注明細】の場合
	    '--------------------------------------------------------
	    ' 納品日FROM、納品日TOをセット
	    '--------------------------------------------------------
	    If Not afUpdateNouhinbi_FromTo() Then
	        Exit Sub
	    End If
	End If
	
	
    
	'--------------------------------------------------------
	' 明細表示用データを取得
	'--------------------------------------------------------
	If xintOutputTanni = P_CON_OUTPUT_TANNI_MEISAI Then
	'--*出力単位が【受注明細】の場合
	    ' 検索条件部の表示に使用する項目を取得
	    If Not afGetKensakuJokenLbl() Then
	        Exit Sub
	    End If
	End If
    
	Select Case xintOutputTanni
	Case  P_CON_OUTPUT_TANNI_KIGYO, P_CON_OUTPUT_TANNI_TENPO
	    '出力単位が【企業別受注状況】、【店舗別受注状況】の場合
	    If Not afGetWorkDataList_KigyoTenpo_Tanni() Then
	        Exit Sub
	    End If
	Case Else
	    '出力単位が【受注明細】の場合
	    Select Case apintOutputMethod
	    Case P_CON_OUTPUT_METHOD_SHOKUZAI_EACH_TENPO
	        '出力方法が【食材別・店舗毎】の場合
	        If Not afGetWork_MeisaiTanniData_ShokuzaiEachTenpo() Then
	            Exit Sub
	        End If
	    Case P_CON_OUTPUT_METHOD_TENPO_EACH_SHOKUZAI
	        '出力方法が【店舗別・食材毎】の場合
	        If Not afGetWork_MeisaiTanniData_TenpoEachShokuzai() Then
	            Exit Sub
	        End If
	    Case Else
	        '出力方法が【(納品先店舗に関わらず)食材毎】の場合
	        If Not afGetWork_MeisaiTanniData_EachShokuzai() Then
	            Exit Sub
	        End If
	    End Select
	End Select
	
	
End Sub

Function afGetKensakuJokenLbl()
'************************************************************************
'*  関数名      : Function afGetKensakuJokenLbl
'*  機能概要    : 検索条件部の表示に使用する項目を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 出力単位が"受注明細"の場合に使用
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
'************************************************************************
    Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	afGetKensakuJokenLbl = False
	Call csMonitorLog("meisai_ajax_search.asp", "afGetKensakuJokenLbl")
	Set xParameterList = New ParameterList
	
	'SQL文(件数取得)
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "  [企業名称]"
	xSql = xSql & " ,[配送ﾊﾟﾀｰﾝ名称]"
	xSql = xSql & " ,[納品日FROM]"
	xSql = xSql & " ,[納品日TO]"
	xSql = xSql & " FROM [SVJ_受注予定照会2014] WITH(NOLOCK)"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	If apintShukeiTanni = P_CON_SHUKEI_TANNI_NOUHINBI Then
	    xSql = xSql & " AND [納品日] <> ''"
	End If
	xSql = xSql & " AND [選択ﾌﾗｸﾞ] = 1"
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetKensakuJokenLbl(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
	    apintResultCode = G_CON_RESULT_CODE_NO_DATA
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
		xstrKigyoName           = cfTryCStr(xTempTbl(0,0))
		xstrHaisouPatternName   = cfTryCStr(xTempTbl(1,0))
		xstrNouhinbiFrom        = cfTryCStr(xTempTbl(2,0)) 
		xstrNouhinbiTo          = cfTryCStr(xTempTbl(3,0))
		
		
	End Select
	
    afGetKensakuJokenLbl = True

End Function


Function afGetWorkDataList_KigyoTenpo_Tanni()
'************************************************************************
'*  関数名      : Function afGetWorkDataList_KigyoTenpo_Tanni
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 出力単位が【企業別受注状況】、【店舗別受注状況】の場合に使用
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
'*              : Rev 17.10.10 No.17_030  ソフトメリット連携時の固有データのcsvダウンロード機能追加（s-707）by 藤本
'*              : Rev 20.1.30 No.34 店舗価格、本部価格の表示の改修（s-1014） by 川浪
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTemp
	Dim xTempCnt
	Dim xTempTbl()
	Dim xIdx
	
	afGetWorkDataList_KigyoTenpo_Tanni = False
	Call csMonitorLog("meisai_ajax_search.asp", "afGetWorkDataList_KigyoTenpo_Tanni1")
	Set xParameterList = New ParameterList
	
	'SQL文(表示用リスト取得)
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [SVJ_受注予定照会2014].[企業CD]"                                            '0
	xSql = xSql & ",[SVJ_受注予定照会2014].[企業名称]"			                                '1
	If xintOutputTanni = P_CON_OUTPUT_TANNI_TENPO Then
	    xSql = xSql & ",[SVJ_受注予定照会2014].[店舗CD]"			                            '2
	    xSql = xSql & ",[SVJ_受注予定照会2014].[店舗名称]"			                            '3
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWorkDataList_KigyoTenpo_Tanni2")
	Else
	    xSql = xSql & ",0 AS 店舗CD"			                                                '2
	    xSql = xSql & ",'' AS 店舗名称"			                                                '3
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWorkDataList_KigyoTenpo_Tanni3")
	End If
	xSql = xSql & ",COUNT(TMP.[企業CD]) AS 受注件数"		                                    '4
    xSql = xSql & ",IsNull(SUM([SVJ_受注予定照会2014].[受注予定金額]),0) AS 受注予定金額"	    '5
    If apintKaiPageHaisouPattern = 1 Then
	    xSql = xSql & ",[SVJ_受注予定照会2014].[配送ﾊﾟﾀｰﾝCD]"			                        '6
	    xSql = xSql & ",[SVJ_受注予定照会2014].[配送ﾊﾟﾀｰﾝ名称]"			                        '7
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWorkDataList_KigyoTenpo_Tanni4")
	Else
	    xSql = xSql & ",-999 AS [配送ﾊﾟﾀｰﾝCD]"			                                        '6
	    xSql = xSql & ",'' AS [配送ﾊﾟﾀｰﾝ名称]"			                                        '7
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWorkDataList_KigyoTenpo_Tanni5")
	End If
	If apintShukeiTanni = P_CON_SHUKEI_TANNI_NOUHINBI Then
	    xSql = xSql & ",[SVJ_受注予定照会2014].[納品日]"			                            '8
	    xSql = xSql & ",[SVJ_受注予定照会2014].[曜日]"			                                '9
	    xSql = xSql & ",(SELECT COUNT(ROWSPAN用.企業CD)"
	    xSql = xSql & " FROM ("
	    xSql = xSql & " SELECT"
	    xSql = xSql & "  [SESSIONID]"
	    xSql = xSql & " ,[作成日時]"
	    xSql = xSql & " ,[納品日]"
	    xSql = xSql & " ,[企業CD]"
	    If xintOutputTanni = P_CON_OUTPUT_TANNI_TENPO Then
	        xSql = xSql & ",[店舗CD]"
	        Call csMonitorLog("meisai_ajax_search.asp", "afGetWorkDataList_KigyoTenpo_Tanni6")
	    End If
	    xSql = xSql & "   FROM [SVJ_受注予定照会2014] WITH(NOLOCK)"
	    xSql = xSql & "   WHERE [SESSIONID] = ?"
	    xSql = xSql & "   AND [作成日時] = ?"
	    xSql = xSql & "   AND [納品日] <> ''"
	    xSql = xSql & "   AND [選択ﾌﾗｸﾞ] = 1"
	    Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	    xSql = xSql & "   GROUP BY"
	    xSql = xSql & "    [SESSIONID]"
	    xSql = xSql & "   ,[作成日時]"
	    xSql = xSql & "   ,[納品日]"
	    xSql = xSql & "   ,[企業CD]"
	    If xintOutputTanni = P_CON_OUTPUT_TANNI_TENPO Then
	        xSql = xSql & ",[店舗CD]"
	        Call csMonitorLog("meisai_ajax_search.asp", "afGetWorkDataList_KigyoTenpo_Tanni7")
	    End If
	    If apintKaiPageHaisouPattern = 1 Then
	        xSql = xSql & "   ,[配送ﾊﾟﾀｰﾝCD]"
	        Call csMonitorLog("meisai_ajax_search.asp", "afGetWorkDataList_KigyoTenpo_Tanni8")
	    End If
        xSql = xSql & " ) AS ROWSPAN用"
        xSql = xSql & " WHERE ROWSPAN用.納品日 = [SVJ_受注予定照会2014].[納品日]"
        xSql = xSql & " GROUP BY 納品日) AS 行数"                                               '10
        Call csMonitorLog("meisai_ajax_search.asp", "afGetWorkDataList_KigyoTenpo_Tanni9")
	Else
	    xSql = xSql & ",'' AS 納品日"			                                                '8
	    xSql = xSql & ",'' AS 曜日"			                                                    '9
	    xSql = xSql & ",1 AS 行数"			                                                    '10
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWorkDataList_KigyoTenpo_Tanni10")
	End If	
    xSql = xSql & ",[SVJ_受注予定照会2014].[店舗仕入単価設定区分]"                          '11
	
    xSql = xSql & "  FROM ( "
    xSql = xSql & "    SELECT "
    xSql = xSql & "      SESSIONID "
    xSql = xSql & "      , [作成日時] "
    xSql = xSql & "      , [SVJ_受注予定照会2014].[企業CD] "
    xSql = xSql & "      , [企業名称] "
    xSql = xSql & "      , [店舗CD] "
    xSql = xSql & "      , [店舗名称] "
    xSql = xSql & "      , [納品日] "
    xSql = xSql & "      , [曜日] "
    xSql = xSql & "      , [企業食材CD] "
    xSql = xSql & "      , [発注単位] "
    xSql = xSql & "      , SUM([受注予定金額]) AS 受注予定金額 "
    xSql = xSql & "      , [部門CD] "
    xSql = xSql & "      , [配送ﾊﾟﾀｰﾝCD] "
    xSql = xSql & "      , [店舗仕入単価設定区分] "
	If apintKaiPageHaisouPattern = 1 Then
        xSql = xSql & "  , [配送ﾊﾟﾀｰﾝ名称] "
    End If
    xSql = xSql & "      , [食材表示単位] "
    xSql = xSql & "      , [選択ﾌﾗｸﾞ] "
    xSql = xSql & "    FROM "
    xSql = xSql & "      [SVJ_受注予定照会2014] WITH (NOLOCK) "
    xSql = xSql & "      LEFT JOIN [M_企業仕入先] "
    xSql = xSql & "      ON [SVJ_受注予定照会2014].[企業CD]=[M_企業仕入先].[企業CD] "
    xSql = xSql & "      AND [SVJ_受注予定照会2014].[仕入先CD]=[M_企業仕入先].[仕入先CD] "
	xSql = xSql & "    WHERE [SESSIONID] = ?"
	xSql = xSql & "      AND [作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
    xSql = xSql & "    GROUP BY "
    xSql = xSql & "      SESSIONID "
    xSql = xSql & "      , [作成日時] "
    xSql = xSql & "      , [SVJ_受注予定照会2014].[企業CD] "
    xSql = xSql & "      , [企業名称] "
    xSql = xSql & "      , [店舗CD] "
    xSql = xSql & "      , [店舗名称] "
    xSql = xSql & "      , [納品日] "
    xSql = xSql & "      , [曜日] "
    xSql = xSql & "      , [企業食材CD] "
    xSql = xSql & "      , [発注単位] "
    xSql = xSql & "      , [部門CD] "
    xSql = xSql & "      , [配送ﾊﾟﾀｰﾝCD] "
    xSql = xSql & "      , [店舗仕入単価設定区分] "
	If apintKaiPageHaisouPattern = 1 Then
        xSql = xSql & "  , [配送ﾊﾟﾀｰﾝ名称] "
    End If
    xSql = xSql & "      , [食材表示単位] "
    xSql = xSql & "      , [選択ﾌﾗｸﾞ] "
    xSql = xSql & "  ) SVJ_受注予定照会2014 "
	
	'--受注件数カウント用のJOIN--
	If apintShukeiTanni = P_CON_SHUKEI_TANNI_NOUHINBI Then
	    xSql = xSql & " INNER JOIN ("
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWorkDataList_KigyoTenpo_Tanni11")
	Else
	    xSql = xSql & " LEFT JOIN ("
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWorkDataList_KigyoTenpo_Tanni12")
	End If
	xSql = xSql & " SELECT DISTINCT "
	xSql = xSql & " [SESSIONID]"
	xSql = xSql & ",[作成日時]"
	xSql = xSql & ",[企業CD]"
	xSql = xSql & ",[店舗CD]"
	xSql = xSql & ",[納品日]"			                        	                    
	xSql = xSql & ",[企業食材CD]"
	xSql = xSql & ",[部門CD]"
	xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"

    
	xSql = xSql & " FROM [SVJ_受注予定照会2014] WITH(NOLOCK)"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	xSql = xSql & " AND [納品日] <> ''"
	xSql = xSql & " AND [選択ﾌﾗｸﾞ] = 1"
    xSql = xSql & " ) AS TMP"
    xSql = xSql & " ON TMP.[SESSIONID] = [SVJ_受注予定照会2014].[SESSIONID]"
    xSql = xSql & " AND TMP.[作成日時] = [SVJ_受注予定照会2014].[作成日時]"
    xSql = xSql & " AND TMP.[企業CD] = [SVJ_受注予定照会2014].[企業CD]"
    xSql = xSql & " AND TMP.[店舗CD] = [SVJ_受注予定照会2014].[店舗CD]"
    xSql = xSql & " AND TMP.[納品日] = [SVJ_受注予定照会2014].[納品日]"
	xSql = xSql & " AND TMP.[企業食材CD] = [SVJ_受注予定照会2014].[企業食材CD]"
	xSql = xSql & " AND TMP.[部門CD] = [SVJ_受注予定照会2014].[部門CD]"
	xSql = xSql & " AND TMP.[配送ﾊﾟﾀｰﾝCD] = [SVJ_受注予定照会2014].[配送ﾊﾟﾀｰﾝCD]"
	
	xSql = xSql & " WHERE [SVJ_受注予定照会2014].[SESSIONID] = ?"
	xSql = xSql & " AND [SVJ_受注予定照会2014].[作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	If apintShukeiTanni = P_CON_SHUKEI_TANNI_NOUHINBI Or apintKaiPageHaisouPattern = 1 Or apstrSourceId <> "" Then
	'--*【納品日単位】の場合、配送ﾊﾟﾀｰﾝ毎に改ページする場合、『店舗別受注状況』ｺﾏﾝﾄﾞボタン押下時は実績のあるデータのみを表示する
	    xSql = xSql & " AND [SVJ_受注予定照会2014].[納品日] <> ''"
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWorkDataList_KigyoTenpo_Tanni13")
	End If
	xSql = xSql & " AND [選択ﾌﾗｸﾞ] = 1"
	
	xSql = xSql & " GROUP BY"
	xSql = xSql & " [SVJ_受注予定照会2014].[企業CD]"
	xSql = xSql & ",[SVJ_受注予定照会2014].[企業名称]"
    xSql = xSql & ",[SVJ_受注予定照会2014].[店舗仕入単価設定区分]"
	If xintOutputTanni = P_CON_OUTPUT_TANNI_TENPO Then
	    xSql = xSql & ",[SVJ_受注予定照会2014].[店舗CD]"
	    xSql = xSql & ",[SVJ_受注予定照会2014].[店舗名称]"
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWorkDataList_KigyoTenpo_Tanni14")
	End If
	If apintShukeiTanni = P_CON_SHUKEI_TANNI_NOUHINBI Then
	    xSql = xSql & ",[SVJ_受注予定照会2014].[納品日]"
	    xSql = xSql & ",[SVJ_受注予定照会2014].[曜日]"
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWorkDataList_KigyoTenpo_Tanni15")
	End If
	If apintKaiPageHaisouPattern = 1 Then
	    xSql = xSql & ",[SVJ_受注予定照会2014].[配送ﾊﾟﾀｰﾝCD]"
	    xSql = xSql & ",[SVJ_受注予定照会2014].[配送ﾊﾟﾀｰﾝ名称]"
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWorkDataList_KigyoTenpo_Tanni16")
	End If
	
	xSql = xSql & " ORDER BY"
	If apintShukeiTanni = P_CON_SHUKEI_TANNI_NOUHINBI Then
	    xSql = xSql & " [SVJ_受注予定照会2014].[納品日],"
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWorkDataList_KigyoTenpo_Tanni17")
	End If
	xSql = xSql & " [SVJ_受注予定照会2014].[企業CD]"
	If xintOutputTanni = P_CON_OUTPUT_TANNI_TENPO Then
	    xSql = xSql & ",[SVJ_受注予定照会2014].[店舗CD]"
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWorkDataList_KigyoTenpo_Tanni18")
	End if
	If apintKaiPageHaisouPattern = 1 Then
	    xSql = xSql & ",[SVJ_受注予定照会2014].[配送ﾊﾟﾀｰﾝCD]"
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWorkDataList_KigyoTenpo_Tanni19")
	End If
	
	Call csSQLMonitorLog("meisai_ajax_search.asp", "afGetWorkDataList_KigyoTenpo_Tanni", xSql, xParameterList)
	    Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "afGetWorkDataList_KigyoTenpo_Tanni(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
	    apintResultCode = G_CON_RESULT_CODE_NO_DATA
		Erase aparrRecordTbl
	Case Else
		'SQL_SUCCESS
		'検索条件表示部の企業名、配送ﾊﾟﾀｰﾝ名を取得
		xstrKigyoName = aparrRecordTbl(P_CON_IDX_KIGYOTENPO_TANNI_KIGYO_NAME, 0)
		xstrHaisouPatternName = aparrRecordTbl(P_CON_IDX_KIGYOTENPO_TANNI_HAISOUPATTERN_NAME, 0)
	End Select
	Set xParameterList = Nothing
	
	afGetWorkDataList_KigyoTenpo_Tanni = True
	
End Function


Function afGetWork_MeisaiTanniData_ShokuzaiEachTenpo()
'************************************************************************
'*  関数名      : Function afGetWork_MeisaiTanniData_ShokuzaiEachTenpo
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 出力単位が【受注明細】・出力方法が【食材別・店舗毎】の場合に使用
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
'*              : Rev 18.8.29  【保守対応】数量表示不具合対応(help-2978 s-886) by tamura
'************************************************************************
    Dim xSql
	Dim xParameterList
	
	Dim xHeaderKey
	Dim xTenpoKey
    Dim xHacchuTanniKey
    Dim xIrisuKey
	Dim xTenpo_NouhinbiCnt
	Dim xNouhinbiCnt
	Dim xIdx
	Dim xIdx_Header
	Dim xIdx_Tenpo
	
	Set xParameterList = New ParameterList
	Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_ShokuzaiEachTenpo1")
	
	'SQL文(表示用リスト取得)
	xSql = ""
	xSql = xSql & "SELECT"
	If apintShukeiTanni = P_CON_SHUKEI_TANNI_NOUHINBI Then
	    xSql = xSql & " [SVJ_受注予定照会2014].[納品日]"
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_ShokuzaiEachTenpo2")
	Else
	    xSql = xSql & " '' AS [納品日]"
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_ShokuzaiEachTenpo3")
	End If
	xSql = xSql & ",[SVJ_受注予定照会2014].[業者食材CD]"
	xSql = xSql & ",[SVJ_受注予定照会2014].[業者食材名称]"
	xSql = xSql & ",[SVJ_受注予定照会2014].[規格]"
	xSql = xSql & ",[SVJ_受注予定照会2014].[入数]"
	If apintDisplayTanni = P_CON_DISPLAY_TANNI_TANKA Then
	'--*【単価単位】で表示する場合
	    xSql = xSql & ",SUM([SVJ_受注予定照会2014].[受注予定数量]) AS 受注予定数量"
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_ShokuzaiEachTenpo4")
	Else
	'--*【発注単位】で表示する場合
        xSql = xSql & ",CASE WHEN [SVJ_受注予定照会2014].[入数] = 0 THEN 0 ELSE ROUND(SUM([SVJ_受注予定照会2014].[受注予定数量]) / [SVJ_受注予定照会2014].[入数], 1) END AS 受注予定数量"
        Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_ShokuzaiEachTenpo5")
    End If
	xSql = xSql & ",[SVJ_受注予定照会2014].[発注単位]"
	If apintKaiPageHaisouPattern = 1 Then
	    xSql = xSql & ",[SVJ_受注予定照会2014].[配送ﾊﾟﾀｰﾝCD]"
	    xSql = xSql & ",[SVJ_受注予定照会2014].[配送ﾊﾟﾀｰﾝ名称]"
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_ShokuzaiEachTenpo6")
	Else
	    xSql = xSql & ",-999 AS 配送ﾊﾟﾀｰﾝCD"
	    xSql = xSql & ",'' AS 配送ﾊﾟﾀｰﾝ名称"
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_ShokuzaiEachTenpo7")
	End If
	xSql = xSql & ",[SVJ_受注予定照会2014].[企業CD]"
	xSql = xSql & ",[SVJ_受注予定照会2014].[企業名称]"
	xSql = xSql & ",[SVJ_受注予定照会2014].[店舗CD]"
	xSql = xSql & ",[SVJ_受注予定照会2014].[店舗名称]"
	xSql = xSql & ",TBL_総合計.総合計"
	xSql = xSql & ",TBL_企業計.企業合計"
	If xintOutputOrder = P_CON_OUTPUT_ORDER_SHOKUZAI_TENPO_NOUHINBI Then
	    xSql = xSql & ",TBL_店舗計.店舗合計"
	    '===納品日数(ROWSPAN用)===
	    '(実際の値はSELECT結果から求める)
	    xSql = xSql & ",0 AS 納品日数"
	    
	    '===店舗・納品日数(ROWSPAN用)===
	    '(実際の値はSELECT結果から求める)
	    xSql = xSql & ",0 AS 店舗・納品日数"
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_ShokuzaiEachTenpo8")
	Else
	    xSql = xSql & ",0 AS 店舗合計"
	    '===店舗数(ROWSPAN用)===
	    xSql = xSql & ",( SELECT COUNT(TBL_店舗数.[店舗CD])"
	    xSql = xSql & " FROM ("
	    xSql = xSql & " SELECT"
	    xSql = xSql & " TMP.[業者食材CD]"
	    xSql = xSql & ",TMP.[企業CD]"
	    xSql = xSql & ",TMP.[店舗CD]"
	    xSql = xSql & ",TMP.[発注単位]"
	    xSql = xSql & ",TMP.[入数]"
	    If apintKaiPageHaisouPattern = 1 Then
	        xSql = xSql & ",TMP.[配送ﾊﾟﾀｰﾝCD]"
	        Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_ShokuzaiEachTenpo9")
	    End If
	    If apintShukeiTanni = P_CON_SHUKEI_TANNI_NOUHINBI Then
	        '--*【納品日単位】の場合
	        xSql = xSql & ",TMP.[納品日]"
	        Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_ShokuzaiEachTenpo10")
	    End If
	    xSql = xSql & " FROM [SVJ_受注予定照会2014] AS TMP WITH(NOLOCK)"
	    xSql = xSql & " WHERE TMP.[SESSIONID] = ?"
	    xSql = xSql & " AND TMP.[作成日時] = ?"
	    Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	    xSql = xSql & " AND TMP.[納品日] <> ''"
	    xSql = xSql & " AND TMP.[選択ﾌﾗｸﾞ] = 1"
	    xSql = xSql & " GROUP BY"
	    xSql = xSql & " TMP.[業者食材CD]"
	    xSql = xSql & ",TMP.[企業CD]"
	    xSql = xSql & ",TMP.[店舗CD]"
	    xSql = xSql & ",TMP.[発注単位]"
	    xSql = xSql & ",TMP.[入数]"
	    If apintKaiPageHaisouPattern = 1 Then
	    '--*配送ﾊﾟﾀｰﾝで改ページする場合
	        xSql = xSql & ",TMP.[配送ﾊﾟﾀｰﾝCD]"
	        Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_ShokuzaiEachTenpo11")
	    End If
	    If apintShukeiTanni = P_CON_SHUKEI_TANNI_NOUHINBI Then
	        '--*【納品日単位】の場合
	        xSql = xSql & ",TMP.[納品日]"
	        Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_ShokuzaiEachTenpo12")
	    End If
	    xSql = xSql & " ) AS TBL_店舗数"
	    xSql = xSql & " WHERE TBL_店舗数.[業者食材CD] = [SVJ_受注予定照会2014].[業者食材CD]"
	    xSql = xSql & " AND TBL_店舗数.[企業CD] = [SVJ_受注予定照会2014].[企業CD]"
	    xSql = xSql & " AND TBL_店舗数.[発注単位] = [SVJ_受注予定照会2014].[発注単位]"
	    xSql = xSql & " AND TBL_店舗数.[入数]     = [SVJ_受注予定照会2014].[入数]"
	    If apintKaiPageHaisouPattern = 1 Then
	    '--*配送ﾊﾟﾀｰﾝで改ページする場合
	        xSql = xSql & " AND TBL_店舗数.[配送ﾊﾟﾀｰﾝCD] = [SVJ_受注予定照会2014].[配送ﾊﾟﾀｰﾝCD]"
	        Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_ShokuzaiEachTenpo13")
	    End If
	    If apintShukeiTanni = P_CON_SHUKEI_TANNI_NOUHINBI Then
	        '--*【納品日単位】の場合
	        xSql = xSql & " AND TBL_店舗数.[納品日] = [SVJ_受注予定照会2014].[納品日]"
	        Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_ShokuzaiEachTenpo14")
	    End If
	    xSql = xSql & " GROUP BY"
	    xSql = xSql & " TBL_店舗数.[業者食材CD]"
	    xSql = xSql & ",TBL_店舗数.[企業CD]"
	    xSql = xSql & ",TBL_店舗数.[発注単位]"
	    xSql = xSql & ",TBL_店舗数.[入数]"
	    If apintKaiPageHaisouPattern = 1 Then
	    '--*配送ﾊﾟﾀｰﾝで改ページする場合
	        xSql = xSql & ",TBL_店舗数.[配送ﾊﾟﾀｰﾝCD]"
	        Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_ShokuzaiEachTenpo15")
	    End If
	    If apintShukeiTanni = P_CON_SHUKEI_TANNI_NOUHINBI Then
	        '--*【納品日単位】の場合
	        xSql = xSql & ",TBL_店舗数.[納品日]"
	        Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_ShokuzaiEachTenpo16")
	    End If
	    xSql = xSql & " ) AS 店舗数"
	    
	    '===配送ﾊﾟﾀｰﾝｷｰ（明細ヘッダー出力用）===
	    If apintKaiPageHaisouPattern = 1 Then
	    '--*配送ﾊﾟﾀｰﾝで改ページする場合
	        xSql = xSql & ",(RIGHT('00000000' + CONVERT(VARCHAR,[SVJ_受注予定照会2014].[企業CD]),8) + RIGHT('0000' + CONVERT(VARCHAR,[SVJ_受注予定照会2014].[配送ﾊﾟﾀｰﾝCD]),4)) AS 配送ﾊﾟﾀｰﾝｷｰ"
	        Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_ShokuzaiEachTenpo17")
	    Else
	        xSql = xSql & ",0 AS 配送ﾊﾟﾀｰﾝｷｰ"
	        Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_ShokuzaiEachTenpo18")
	    End If
	    
	End If
	
	
	xSql = xSql & " FROM [SVJ_受注予定照会2014] WITH(NOLOCK)"
	
	'====総合計の取得【TBL_総合計】=============================================
	xSql = xSql & " LEFT JOIN("
	xSql = xSql & " SELECT"
	xSql = xSql & " TMP.[SESSIONID]"
	xSql = xSql & ",TMP.[作成日時]"
	xSql = xSql & ",TMP.[業者食材CD]"
	xSql = xSql & ",TMP.[業者食材名称]"
	xSql = xSql & ",TMP.[規格]"
	xSql = xSql & ",TMP.[入数]"
	If apintKaiPageHaisouPattern = 1 Then
	'--*配送ﾊﾟﾀｰﾝで改ページする場合
	    xSql = xSql & ",TMP.[企業CD]"
	    xSql = xSql & ",TMP.[配送ﾊﾟﾀｰﾝCD]"
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_ShokuzaiEachTenpo19")
	End If
	If xintOutputOrder = P_CON_OUTPUT_ORDER_NOUHINBI_SHOKUZAI_TENPO Then
	    '--*【納品日単位】で【納品日・食材・店舗】順の場合
	    xSql = xSql & ",TMP.[納品日]"
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_ShokuzaiEachTenpo20")
	End If
	If apintDisplayTanni = P_CON_DISPLAY_TANNI_TANKA Then
	'--*【単価単位】で表示する場合
	    xSql = xSql & ",SUM(TMP.[受注予定数量]) AS 総合計"
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_ShokuzaiEachTenpo21")
	Else
	'--*【発注単位】で表示する場合
        xSql = xSql & ",CASE WHEN TMP.[入数] = 0 THEN 0 ELSE ROUND(SUM(TMP.[受注予定数量])/TMP.[入数],1) END AS 総合計"
        Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_ShokuzaiEachTenpo22")
    End If
	xSql = xSql & " FROM [SVJ_受注予定照会2014] AS TMP WITH(NOLOCK)"
	xSql = xSql & " WHERE TMP.[SESSIONID] = ?"
	xSql = xSql & " AND TMP.[作成日時] = ?"
	xSql = xSql & " AND TMP.[選択ﾌﾗｸﾞ] = 1"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	xSql = xSql & " GROUP BY"
	xSql = xSql & " TMP.[SESSIONID]"
	xSql = xSql & ",TMP.[作成日時]"
	xSql = xSql & ",TMP.[業者食材CD]"
	xSql = xSql & ",TMP.[業者食材名称]"
	xSql = xSql & ",TMP.[規格]"
	xSql = xSql & ",TMP.[入数]"
	If apintKaiPageHaisouPattern = 1 Then
	'--*配送ﾊﾟﾀｰﾝで改ページする場合
	    xSql = xSql & ",TMP.[企業CD]"
	    xSql = xSql & ",TMP.[配送ﾊﾟﾀｰﾝCD]"
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_ShokuzaiEachTenpo23")
	End If
	If xintOutputOrder = P_CON_OUTPUT_ORDER_NOUHINBI_SHOKUZAI_TENPO Then
	    '--*【納品日単位】で【納品日・食材・店舗】順の場合
	    xSql = xSql & ",TMP.[納品日]"
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_ShokuzaiEachTenpo24")
	End If
	xSql = xSql & " ) AS TBL_総合計"
	xSql = xSql & " ON TBL_総合計.[SESSIONID] = [SVJ_受注予定照会2014].[SESSIONID]"
	xSql = xSql & " AND TBL_総合計.[作成日時] = [SVJ_受注予定照会2014].[作成日時]"
	xSql = xSql & " AND TBL_総合計.[業者食材CD] = [SVJ_受注予定照会2014].[業者食材CD]"
	xSql = xSql & " AND TBL_総合計.[業者食材名称] = [SVJ_受注予定照会2014].[業者食材名称]"
	xSql = xSql & " AND TBL_総合計.[規格] = [SVJ_受注予定照会2014].[規格]"
	xSql = xSql & " AND TBL_総合計.[入数] = [SVJ_受注予定照会2014].[入数]"
	If apintKaiPageHaisouPattern = 1 Then
	'--*配送ﾊﾟﾀｰﾝで改ページする場合
	    xSql = xSql & " AND TBL_総合計.[企業CD] = [SVJ_受注予定照会2014].[企業CD]"
	    xSql = xSql & " AND TBL_総合計.[配送ﾊﾟﾀｰﾝCD] = [SVJ_受注予定照会2014].[配送ﾊﾟﾀｰﾝCD]"
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_ShokuzaiEachTenpo25")
	End If
	If xintOutputOrder = P_CON_OUTPUT_ORDER_NOUHINBI_SHOKUZAI_TENPO Then
	    '--*【納品日単位】で【納品日・食材・店舗】順の場合
	    xSql = xSql & " AND TBL_総合計.[納品日] = [SVJ_受注予定照会2014].[納品日]"
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_ShokuzaiEachTenpo26")
	End If
	
	'====企業計の取得【TBL_企業計】=============================================
	xSql = xSql & " LEFT JOIN("
	xSql = xSql & " SELECT"
	xSql = xSql & " TMP.[SESSIONID]"
	xSql = xSql & ",TMP.[作成日時]"
	xSql = xSql & ",TMP.[業者食材CD]"
	xSql = xSql & ",TMP.[業者食材名称]"
	xSql = xSql & ",TMP.[規格]"
	xSql = xSql & ",TMP.[入数]"
	xSql = xSql & ",TMP.[企業CD]"
	If apintKaiPageHaisouPattern = 1 Then
	'--*配送ﾊﾟﾀｰﾝで改ページする場合
	    xSql = xSql & ",TMP.[配送ﾊﾟﾀｰﾝCD]"
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_ShokuzaiEachTenpo27")
	End If
	If xintOutputOrder = P_CON_OUTPUT_ORDER_NOUHINBI_SHOKUZAI_TENPO Then
	    '--*【納品日単位】で【納品日・食材・店舗】順の場合
	    xSql = xSql & ",TMP.[納品日]"
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_ShokuzaiEachTenpo28")
	End If
	If apintDisplayTanni = P_CON_DISPLAY_TANNI_TANKA Then
	'--*【単価単位】で表示する場合
	    xSql = xSql & ",SUM(TMP.[受注予定数量]) AS 企業合計"
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_ShokuzaiEachTenpo29")
	Else
	'--*【発注単位】で表示する場合
        xSql = xSql & ",CASE WHEN TMP.[入数] = 0 THEN 0 ELSE ROUND(SUM(TMP.[受注予定数量])/TMP.[入数],1) END AS 企業合計"
        Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_ShokuzaiEachTenpo30")
    End If
	xSql = xSql & " FROM [SVJ_受注予定照会2014] AS TMP WITH(NOLOCK)"
	xSql = xSql & " WHERE TMP.[SESSIONID] = ?"
	xSql = xSql & " AND TMP.[作成日時] = ?"
	xSql = xSql & " AND TMP.[選択ﾌﾗｸﾞ] = 1"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	xSql = xSql & " GROUP BY"
	xSql = xSql & " TMP.[SESSIONID]"
	xSql = xSql & ",TMP.[作成日時]"
	xSql = xSql & ",TMP.[業者食材CD]"
	xSql = xSql & ",TMP.[業者食材名称]"
	xSql = xSql & ",TMP.[規格]"
	xSql = xSql & ",TMP.[入数]"
	xSql = xSql & ",TMP.[企業CD]"
	If apintKaiPageHaisouPattern = 1 Then
	'--*配送ﾊﾟﾀｰﾝで改ページする場合
	    xSql = xSql & ",TMP.[配送ﾊﾟﾀｰﾝCD]"
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_ShokuzaiEachTenpo31")
	End If
	If xintOutputOrder = P_CON_OUTPUT_ORDER_NOUHINBI_SHOKUZAI_TENPO Then
	    '--*【納品日単位】で【納品日・食材・店舗】順の場合
	    xSql = xSql & ",TMP.[納品日]"
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_ShokuzaiEachTenpo32")
	End If
	xSql = xSql & " ) AS TBL_企業計"
	xSql = xSql & " ON TBL_企業計.[SESSIONID] = [SVJ_受注予定照会2014].[SESSIONID]"
	xSql = xSql & " AND TBL_企業計.[作成日時] = [SVJ_受注予定照会2014].[作成日時]"
	xSql = xSql & " AND TBL_企業計.[業者食材CD] = [SVJ_受注予定照会2014].[業者食材CD]"
	xSql = xSql & " AND TBL_企業計.[業者食材名称] = [SVJ_受注予定照会2014].[業者食材名称]"
	xSql = xSql & " AND TBL_企業計.[規格] = [SVJ_受注予定照会2014].[規格]"
	xSql = xSql & " AND TBL_企業計.[入数] = [SVJ_受注予定照会2014].[入数]"
	xSql = xSql & " AND TBL_企業計.[企業CD] = [SVJ_受注予定照会2014].[企業CD]"
	If apintKaiPageHaisouPattern = 1 Then
	'--*配送ﾊﾟﾀｰﾝで改ページする場合
	    xSql = xSql & " AND TBL_企業計.[配送ﾊﾟﾀｰﾝCD] = [SVJ_受注予定照会2014].[配送ﾊﾟﾀｰﾝCD]"
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_ShokuzaiEachTenpo33")
	End If
	If xintOutputOrder = P_CON_OUTPUT_ORDER_NOUHINBI_SHOKUZAI_TENPO Then
	    '--*【納品日単位】で【納品日・食材・店舗】順の場合
	    xSql = xSql & " AND TBL_企業計.[納品日] = [SVJ_受注予定照会2014].[納品日]"
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_ShokuzaiEachTenpo34")
	End If
	
	If xintOutputOrder = P_CON_OUTPUT_ORDER_SHOKUZAI_TENPO_NOUHINBI Then
	'====店舗計の取得【TBL_店舗計】=============================================
	    xSql = xSql & " LEFT JOIN("
	    xSql = xSql & " SELECT"
	    xSql = xSql & " TMP.[SESSIONID]"
	    xSql = xSql & ",TMP.[作成日時]"
	    xSql = xSql & ",TMP.[業者食材CD]"
	    xSql = xSql & ",TMP.[業者食材名称]"
	    xSql = xSql & ",TMP.[規格]"
	    xSql = xSql & ",TMP.[入数]"
	    xSql = xSql & ",TMP.[企業CD]"
	    xSql = xSql & ",TMP.[店舗CD]"
	    If apintKaiPageHaisouPattern = 1 Then
	    '--*配送ﾊﾟﾀｰﾝで改ページする場合
	        xSql = xSql & ",TMP.[配送ﾊﾟﾀｰﾝCD]"
	        Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_ShokuzaiEachTenpo35")
	    End If
	    If apintDisplayTanni = P_CON_DISPLAY_TANNI_TANKA Then
	    '--*【単価単位】で表示する場合
	        xSql = xSql & ",SUM(TMP.[受注予定数量]) AS 店舗合計"
	        Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_ShokuzaiEachTenpo36")
	    Else
	    '--*【発注単位】で表示する場合
            xSql = xSql & ",CASE WHEN TMP.[入数] = 0 THEN 0 ELSE ROUND(SUM(TMP.[受注予定数量])/TMP.[入数],1) END AS 店舗合計"
            Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_ShokuzaiEachTenpo37")
        End If
	    xSql = xSql & " FROM [SVJ_受注予定照会2014] AS TMP WITH(NOLOCK)"
	    xSql = xSql & " WHERE TMP.[SESSIONID] = ?"
	    xSql = xSql & " AND TMP.[作成日時] = ?"
	    xSql = xSql & " AND TMP.[選択ﾌﾗｸﾞ] = 1"
	    Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	    xSql = xSql & " GROUP BY"
	    xSql = xSql & " TMP.[SESSIONID]"
	    xSql = xSql & ",TMP.[作成日時]"
	    xSql = xSql & ",TMP.[業者食材CD]"
	    xSql = xSql & ",TMP.[業者食材名称]"
	    xSql = xSql & ",TMP.[規格]"
	    xSql = xSql & ",TMP.[入数]"
	    xSql = xSql & ",TMP.[企業CD]"
	    xSql = xSql & ",TMP.[店舗CD]"
	    If apintKaiPageHaisouPattern = 1 Then
	    '--*配送ﾊﾟﾀｰﾝで改ページする場合
	        xSql = xSql & ",TMP.[配送ﾊﾟﾀｰﾝCD]"
	        Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_ShokuzaiEachTenpo38")
	    End If
	    xSql = xSql & " ) AS TBL_店舗計"
	    xSql = xSql & " ON TBL_店舗計.[SESSIONID] = [SVJ_受注予定照会2014].[SESSIONID]"
	    xSql = xSql & " AND TBL_店舗計.[作成日時] = [SVJ_受注予定照会2014].[作成日時]"
	    xSql = xSql & " AND TBL_店舗計.[業者食材CD] = [SVJ_受注予定照会2014].[業者食材CD]"
	    xSql = xSql & " AND TBL_店舗計.[業者食材名称] = [SVJ_受注予定照会2014].[業者食材名称]"
	    xSql = xSql & " AND TBL_店舗計.[規格] = [SVJ_受注予定照会2014].[規格]"
	    xSql = xSql & " AND TBL_店舗計.[入数] = [SVJ_受注予定照会2014].[入数]"
	    xSql = xSql & " AND TBL_店舗計.[企業CD] = [SVJ_受注予定照会2014].[企業CD]"
	    xSql = xSql & " AND TBL_店舗計.[店舗CD] = [SVJ_受注予定照会2014].[店舗CD]"
	    If apintKaiPageHaisouPattern = 1 Then
	    '--*配送ﾊﾟﾀｰﾝで改ページする場合
	        xSql = xSql & " AND TBL_店舗計.[配送ﾊﾟﾀｰﾝCD] = [SVJ_受注予定照会2014].[配送ﾊﾟﾀｰﾝCD]"
	        Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_ShokuzaiEachTenpo39")
	    End If
	End If
	
	
	
	
	xSql = xSql & " WHERE [SVJ_受注予定照会2014].[SESSIONID] = ?"
	xSql = xSql & " AND [SVJ_受注予定照会2014].[作成日時] = ?"
	xSql = xSql & " AND [SVJ_受注予定照会2014].[納品日] <> ''"
	xSql = xSql & " AND [SVJ_受注予定照会2014].[選択ﾌﾗｸﾞ] = 1"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	
	xSql = xSql & " GROUP BY"
    xSql = xSql & " [SVJ_受注予定照会2014].[業者食材CD]"
	xSql = xSql & ",[SVJ_受注予定照会2014].[業者食材名称]"
	xSql = xSql & ",[SVJ_受注予定照会2014].[規格]"
	xSql = xSql & ",[SVJ_受注予定照会2014].[入数]"
	xSql = xSql & ",[SVJ_受注予定照会2014].[発注単位]"
	If apintKaiPageHaisouPattern = 1 Then
	'--*配送ﾊﾟﾀｰﾝで改ページする場合
	    xSql = xSql & ",[SVJ_受注予定照会2014].[配送ﾊﾟﾀｰﾝCD]"
	    xSql = xSql & ",[SVJ_受注予定照会2014].[配送ﾊﾟﾀｰﾝ名称]"
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_ShokuzaiEachTenpo40")
	End If
	If apintShukeiTanni = P_CON_SHUKEI_TANNI_NOUHINBI Then
	    xSql = xSql & ",[SVJ_受注予定照会2014].[納品日]"
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_ShokuzaiEachTenpo41")
	End If
	xSql = xSql & ",[SVJ_受注予定照会2014].[企業CD]"
	xSql = xSql & ",[SVJ_受注予定照会2014].[企業名称]"
	xSql = xSql & ",[SVJ_受注予定照会2014].[店舗CD]"
	xSql = xSql & ",[SVJ_受注予定照会2014].[店舗名称]"
	xSql = xSql & ",TBL_総合計.総合計"
	xSql = xSql & ",TBL_企業計.企業合計"
	If xintOutputOrder = P_CON_OUTPUT_ORDER_SHOKUZAI_TENPO_NOUHINBI Then
	    xSql = xSql & ",TBL_店舗計.店舗合計"
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_ShokuzaiEachTenpo42")
	End If
	
	xSql = xSql & " ORDER BY"
	Select Case xintOutputOrder
	Case P_CON_OUTPUT_ORDER_NOUHINBI_SHOKUZAI_TENPO
	    '--*出力順が【納品日・食材・店舗】の場合
	    xSql = xSql & " [SVJ_受注予定照会2014].[納品日]"
	    xSql = xSql & ",[SVJ_受注予定照会2014].[業者食材CD]"
	    xSql = xSql & ",[SVJ_受注予定照会2014].[発注単位]"
	    xSql = xSql & ",[SVJ_受注予定照会2014].[入数]"
	    xSql = xSql & ",[SVJ_受注予定照会2014].[企業CD]"
	    xSql = xSql & ",[SVJ_受注予定照会2014].[店舗CD]"
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_ShokuzaiEachTenpo43")
	Case P_CON_OUTPUT_ORDER_SHOKUZAI_TENPO_NOUHINBI
	    '--*出力順が【食材・店舗・納品日】の場合
	    xSql = xSql & " [SVJ_受注予定照会2014].[業者食材CD]"
	    xSql = xSql & ",[SVJ_受注予定照会2014].[発注単位]"
	    xSql = xSql & ",[SVJ_受注予定照会2014].[入数]"
	    xSql = xSql & ",[SVJ_受注予定照会2014].[企業CD]"
	    If apintKaiPageHaisouPattern = 1 Then
	        xSql = xSql & ",[SVJ_受注予定照会2014].[配送ﾊﾟﾀｰﾝCD]"
	        Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_ShokuzaiEachTenpo44")
	    End If
	    xSql = xSql & ",[SVJ_受注予定照会2014].[店舗CD]"
	    xSql = xSql & ",[SVJ_受注予定照会2014].[納品日]"
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_ShokuzaiEachTenpo45")
	Case Else
	    '--*期間集計の場合
	    xSql = xSql & " [SVJ_受注予定照会2014].[業者食材CD]"
	    xSql = xSql & ",[SVJ_受注予定照会2014].[発注単位]"
	    xSql = xSql & ",[SVJ_受注予定照会2014].[入数]"
	    xSql = xSql & ",[SVJ_受注予定照会2014].[企業CD]"
	    xSql = xSql & ",[SVJ_受注予定照会2014].[店舗CD]"
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_ShokuzaiEachTenpo46")
	End Select
	
	Call csSQLMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_ShokuzaiEachTenpo", xSql, xParameterList)
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "afGetWork_MeisaiTanniData_ShokuzaiEachTenpo(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
	    apintResultCode = G_CON_RESULT_CODE_NO_DATA
		Erase aparrRecordTbl
	Case Else
		'SQL_SUCCESS
		If xintOutputOrder = P_CON_OUTPUT_ORDER_SHOKUZAI_TENPO_NOUHINBI Then
		'納品日数,店舗・納品日数のセット（Rowspan用）
		    xHeaderKey = Right("0000000000000" & cfTryCStr(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_SHOKUZAI_CODE,0)),13) & Right("00000000" & cfTryCStr(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_KIGYO_CODE,0)),8) & Right("0000" & cfTryCStr(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_HAISOUPATTERN_CODE,0)),4)
		    xTenpoKey = Right("0000" & cfTryCStr(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_TENPO_CODE,0)),4)
		    xHacchuTanniKey = cfTryCStr(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_HACCHU_TANNI,0))
		    xIrisuKey       = cfTryCStr(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_IRISU,0))
		    xTenpo_NouhinbiCnt = 0  '店舗・納品日数(企業のROWSPAN用）
		    xNouhinbiCnt = 0        '納品日数(店舗のROWSPAN用) 
		    xIdx_Header = 0
		    xIdx_Tenpo = 0
		    For xIdx = 0 To UBound(aparrRecordTbl,2)
		        
		        If xIdx >=1 Then
		            xHacchuTanniKey = cfTryCStr(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_HACCHU_TANNI,xIdx - 1))
		            xIrisuKey       = cfTryCStr(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_IRISU,xIdx - 1))
		        End If
		    
		        If xHeaderKey = Right("0000000000000" & cfTryCStr(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_SHOKUZAI_CODE,xIdx)),13) & Right("00000000" & cfTryCStr(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_KIGYO_CODE,xIdx)),8) & Right("0000" & cfTryCStr(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_HAISOUPATTERN_CODE,xIdx)),4) _
		        AND xHacchuTanniKey = cfTryCStr(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_HACCHU_TANNI,xIdx)) _
		        AND xIrisuKey       = cfTryCStr(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_IRISU,xIdx)) Then
		        '◆ﾍｯﾀﾞｰｷｰが同じ場合
		            
		            If xTenpoKey = Right("0000" & cfTryCStr(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_TENPO_CODE,xIdx)),4) Then
		                '店舗が同じ場合、納品日数をカウント
		                xNouhinbiCnt = xNouhinbiCnt + 1		            
		            Else
		                '店舗が異なる場合
		                '--納品日数+1(店舗の分の行数)をセット
		                aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_NOUHINBI_COUNT,xIdx_Tenpo) = xNouhinbiCnt + 1
		                '--店舗・納品日数に納品日数+1(店舗の分の行数)を追加
		                xTenpo_NouhinbiCnt = xTenpo_NouhinbiCnt + xNouhinbiCnt + 1
		                '--納品日数のカウント用変数の変更
		                xIdx_Tenpo = xIdx
		                xNouhinbiCnt = 1
		                xTenpoKey = Right("0000" & cfTryCStr(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_TENPO_CODE,xIdx)),4)
		            End If
		            '最終行の場合値をセット
		            If xIdx = Ubound(aparrRecordTbl,2) Then
		                aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_TENPO_NOUHINBI_COUNT,xIdx_Header) = xTenpo_NouhinbiCnt + xNouhinbiCnt + 1
		                aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_NOUHINBI_COUNT,xIdx_Tenpo) = xNouhinbiCnt + 1
		            End If
		        Else
		        '◆ﾍｯﾀﾞｰｷｰが異なる場合
		            '--納品日数、店舗・納品日数をセット
		            aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_TENPO_NOUHINBI_COUNT,xIdx_Header) = xTenpo_NouhinbiCnt + xNouhinbiCnt + 1
		            aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_NOUHINBI_COUNT,xIdx_Tenpo) = xNouhinbiCnt + 1
		            '--納品日数のカウント用変数の変更
		            xIdx_Header= xIdx
		            xIdx_Tenpo = xIdx
		            xTenpo_NouhinbiCnt = 0
		            xNouhinbiCnt = 1
		            xHeaderKey = Right("0000000000000" & cfTryCStr(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_SHOKUZAI_CODE,xIdx)),13) & Right("00000000" & cfTryCStr(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_KIGYO_CODE,xIdx)),8) & Right("0000" & cfTryCStr(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_HAISOUPATTERN_CODE,xIdx)),4)
		            xTenpoKey = Right("0000" & cfTryCStr(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_TENPO_CODE,xIdx)),4)
		            
		            '最終行の場合値をセット
		            If xIdx = Ubound(aparrRecordTbl,2) Then
		                aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_TENPO_NOUHINBI_COUNT,xIdx_Header) = 2
		                aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_NOUHINBI_COUNT,xIdx_Tenpo) = 2
		            End If
		        End If
		    Next
		    
		End If
	End Select
	Set xParameterList = Nothing
	
	
End Function

Function afGetWork_MeisaiTanniData_TenpoEachShokuzai()
'************************************************************************
'*  関数名      : Function afGetWork_MeisaiTanniData_TenpoEachShokuzai
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 出力単位が【受注明細】・出力方法が【店舗別・食材毎】の場合に使用
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
'*              : Rev 18.8.29  【保守対応】数量表示不具合対応(help-2978 s-886) by tamura
'************************************************************************
    Dim xSql
	Dim xParameterList
	
	afGetWork_MeisaiTanniData_TenpoEachShokuzai = False
	Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_TenpoEachShokuzai1")
	Set xParameterList = New ParameterList
	
	'SQL文(表示用リスト取得)
	xSql = ""
	xSql = xSql & "SELECT"
	If apintShukeiTanni = P_CON_SHUKEI_TANNI_NOUHINBI Then
	    xSql = xSql & " [SVJ_受注予定照会2014].[納品日]"
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_TenpoEachShokuzai2")
	Else
	    xSql = xSql & " '' AS [納品日]"
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_TenpoEachShokuzai3")
	End If
	xSql = xSql & ",[SVJ_受注予定照会2014].[業者食材CD]"
	xSql = xSql & ",[SVJ_受注予定照会2014].[業者食材名称]"
	xSql = xSql & ",[SVJ_受注予定照会2014].[規格]"
	xSql = xSql & ",[SVJ_受注予定照会2014].[入数]"
	If apintDisplayTanni = P_CON_DISPLAY_TANNI_TANKA Then
	'--*【単価単位】で表示する場合
	    xSql = xSql & ",SUM([SVJ_受注予定照会2014].[受注予定数量]) AS 受注予定数量"
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_TenpoEachShokuzai4")
	Else
	'--*【発注単位】で表示する場合
        xSql = xSql & ",CASE WHEN [SVJ_受注予定照会2014].[入数] = 0 THEN 0 ELSE ROUND(SUM([SVJ_受注予定照会2014].[受注予定数量]) / [SVJ_受注予定照会2014].[入数], 1) END AS 受注予定数量"
        Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_TenpoEachShokuzai5")
    End If
	xSql = xSql & ",[SVJ_受注予定照会2014].[発注単位]"
	If apintKaiPageHaisouPattern = 1 Then
	    xSql = xSql & ",[SVJ_受注予定照会2014].[配送ﾊﾟﾀｰﾝCD]"
	    xSql = xSql & ",[SVJ_受注予定照会2014].[配送ﾊﾟﾀｰﾝ名称]"
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_TenpoEachShokuzai6")
	Else
	    xSql = xSql & ",-999 AS [配送ﾊﾟﾀｰﾝCD]"
	    xSql = xSql & ",'' AS [配送ﾊﾟﾀｰﾝ名称]"
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_TenpoEachShokuzai7")
	End If
	xSql = xSql & ",[SVJ_受注予定照会2014].[企業CD]"
	xSql = xSql & ",[SVJ_受注予定照会2014].[企業名称]"
	xSql = xSql & ",[SVJ_受注予定照会2014].[店舗CD]"
	xSql = xSql & ",[SVJ_受注予定照会2014].[店舗名称]"
	xSql = xSql & ",(RIGHT('00000000' + CONVERT(VARCHAR,[SVJ_受注予定照会2014].[企業CD]),8) + RIGHT('0000' + CONVERT(VARCHAR,[SVJ_受注予定照会2014].[店舗CD]),4)) AS 企業店舗キー"
	If xintOutputOrder = P_CON_OUTPUT_ORDER_TENPO_SHOKUZAI_NOUHINBI Then
	    xSql = xSql & ",TBL_店舗計.店舗合計"
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_TenpoEachShokuzai8")
	End If
	
	xSql = xSql & " FROM [SVJ_受注予定照会2014] WITH(NOLOCK)"
	
	If xintOutputOrder = P_CON_OUTPUT_ORDER_TENPO_SHOKUZAI_NOUHINBI Then
	'====店舗計の取得【TBL_店舗計】=============================================
	    xSql = xSql & " LEFT JOIN("
	    xSql = xSql & " SELECT"
	    xSql = xSql & " TMP.[SESSIONID]"
	    xSql = xSql & ",TMP.[作成日時]"
	    xSql = xSql & ",TMP.[業者食材CD]"
	    xSql = xSql & ",TMP.[業者食材名称]"
	    xSql = xSql & ",TMP.[規格]"
	    xSql = xSql & ",TMP.[入数]"
	    xSql = xSql & ",TMP.[企業CD]"
	    xSql = xSql & ",TMP.[店舗CD]"
	    If apintKaiPageHaisouPattern = 1 Then
	        xSql = xSql & ",TMP.[配送ﾊﾟﾀｰﾝCD]"
	        Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_TenpoEachShokuzai9")
	    End If
	    If apintDisplayTanni = P_CON_DISPLAY_TANNI_TANKA Then
	    '--*【単価単位】で表示する場合
	        xSql = xSql & ",SUM(TMP.[受注予定数量]) AS 店舗合計"
	        Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_TenpoEachShokuzai10")
	    Else
	    '--*【発注単位】で表示する場合
            xSql = xSql & ",CASE WHEN TMP.[入数] = 0 THEN 0 ELSE ROUND(SUM(TMP.[受注予定数量])/TMP.[入数],1) END AS 店舗合計"
            Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_TenpoEachShokuzai11")
        End If
	    xSql = xSql & " FROM [SVJ_受注予定照会2014] AS TMP WITH(NOLOCK)"
	    xSql = xSql & " WHERE TMP.[SESSIONID] = ?"
	    xSql = xSql & " AND TMP.[作成日時] = ?"
	    xSql = xSql & " AND TMP.[選択ﾌﾗｸﾞ] = 1"
	    Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	    xSql = xSql & " GROUP BY"
	    xSql = xSql & " TMP.[SESSIONID]"
	    xSql = xSql & ",TMP.[作成日時]"
	    xSql = xSql & ",TMP.[業者食材CD]"
	    xSql = xSql & ",TMP.[業者食材名称]"
	    xSql = xSql & ",TMP.[規格]"
	    xSql = xSql & ",TMP.[入数]"
	    xSql = xSql & ",TMP.[企業CD]"
	    xSql = xSql & ",TMP.[店舗CD]"
	    If apintKaiPageHaisouPattern = 1 Then
	        xSql = xSql & ",TMP.[配送ﾊﾟﾀｰﾝCD]"
	        Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_TenpoEachShokuzai12")
	    End If
	    xSql = xSql & " ) AS TBL_店舗計"
	    xSql = xSql & " ON TBL_店舗計.[SESSIONID] = [SVJ_受注予定照会2014].[SESSIONID]"
	    xSql = xSql & " AND TBL_店舗計.[作成日時] = [SVJ_受注予定照会2014].[作成日時]"
	    xSql = xSql & " AND TBL_店舗計.[業者食材CD] = [SVJ_受注予定照会2014].[業者食材CD]"
	    xSql = xSql & " AND TBL_店舗計.[業者食材名称] = [SVJ_受注予定照会2014].[業者食材名称]"
	    xSql = xSql & " AND TBL_店舗計.[規格] = [SVJ_受注予定照会2014].[規格]"
	    xSql = xSql & " AND TBL_店舗計.[入数] = [SVJ_受注予定照会2014].[入数]"
	    xSql = xSql & " AND TBL_店舗計.[企業CD] = [SVJ_受注予定照会2014].[企業CD]"
	    xSql = xSql & " AND TBL_店舗計.[店舗CD] = [SVJ_受注予定照会2014].[店舗CD]"
	    If apintKaiPageHaisouPattern = 1 Then
	        xSql = xSql & " AND TBL_店舗計.[配送ﾊﾟﾀｰﾝCD] = [SVJ_受注予定照会2014].[配送ﾊﾟﾀｰﾝCD]"
	        Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_TenpoEachShokuzai13")
	    End If
	End If
	
	xSql = xSql & " WHERE [SVJ_受注予定照会2014].[SESSIONID] = ?"
	xSql = xSql & " AND [SVJ_受注予定照会2014].[作成日時] = ?"
	xSql = xSql & " AND [SVJ_受注予定照会2014].[納品日] <> ''"
	xSql = xSql & " AND [SVJ_受注予定照会2014].[選択ﾌﾗｸﾞ] = 1"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	
	xSql = xSql & " GROUP BY"
    xSql = xSql & " [SVJ_受注予定照会2014].[業者食材CD]"
	xSql = xSql & ",[SVJ_受注予定照会2014].[業者食材名称]"
	xSql = xSql & ",[SVJ_受注予定照会2014].[規格]"
	xSql = xSql & ",[SVJ_受注予定照会2014].[入数]"
	xSql = xSql & ",[SVJ_受注予定照会2014].[発注単位]"
	If apintKaiPageHaisouPattern = 1 Then
	    xSql = xSql & ",[SVJ_受注予定照会2014].[配送ﾊﾟﾀｰﾝCD]"
	    xSql = xSql & ",[SVJ_受注予定照会2014].[配送ﾊﾟﾀｰﾝ名称]"
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_TenpoEachShokuzai14")
	End If
	If apintShukeiTanni = P_CON_SHUKEI_TANNI_NOUHINBI Then
	    xSql = xSql & ",[SVJ_受注予定照会2014].[納品日]"
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_TenpoEachShokuzai15")
	End If
	xSql = xSql & ",[SVJ_受注予定照会2014].[企業CD]"
	xSql = xSql & ",[SVJ_受注予定照会2014].[企業名称]"
	xSql = xSql & ",[SVJ_受注予定照会2014].[店舗CD]"
	xSql = xSql & ",[SVJ_受注予定照会2014].[店舗名称]"
	If xintOutputOrder = P_CON_OUTPUT_ORDER_TENPO_SHOKUZAI_NOUHINBI Then
	    xSql = xSql & ",TBL_店舗計.店舗合計"
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_TenpoEachShokuzai16")
	End If
	
	xSql = xSql & " ORDER BY"
	Select Case xintOutputOrder
	Case P_CON_OUTPUT_ORDER_NOUHINBI_TENPO_SHOKUZAI
	'--*出力順が【納品日・店舗・食材】の場合
	    xSql = xSql & " [SVJ_受注予定照会2014].[納品日]"
	    xSql = xSql & ",[SVJ_受注予定照会2014].[企業CD]"
	    xSql = xSql & ",[SVJ_受注予定照会2014].[店舗CD]"
	    xSql = xSql & ",[SVJ_受注予定照会2014].[業者食材CD]"
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_TenpoEachShokuzai17")
	Case P_CON_OUTPUT_ORDER_TENPO_NOUHINBI_SHOKUZAI
	'--*出力順が【店舗・納品日・食材】の場合
	    xSql = xSql & " [SVJ_受注予定照会2014].[企業CD]"
	    xSql = xSql & ",[SVJ_受注予定照会2014].[店舗CD]"
	    xSql = xSql & ",[SVJ_受注予定照会2014].[納品日]"
	    xSql = xSql & ",[SVJ_受注予定照会2014].[業者食材CD]"
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_TenpoEachShokuzai18")
	Case P_CON_OUTPUT_ORDER_TENPO_SHOKUZAI_NOUHINBI
	'--*出力順が【店舗・食材・納品日】の場合
	    xSql = xSql & " [SVJ_受注予定照会2014].[企業CD]"
	    xSql = xSql & ",[SVJ_受注予定照会2014].[店舗CD]"
	    xSql = xSql & ",[SVJ_受注予定照会2014].[業者食材CD]"
	    xSql = xSql & ",[SVJ_受注予定照会2014].[納品日]"
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_TenpoEachShokuzai19")
	Case Else
	'--*期間集計の場合
	    xSql = xSql & " [SVJ_受注予定照会2014].[企業CD]"
	    xSql = xSql & ",[SVJ_受注予定照会2014].[店舗CD]"
	    xSql = xSql & ",[SVJ_受注予定照会2014].[業者食材CD]"
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_TenpoEachShokuzai20")
	End Select
	
	Call csSQLMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_TenpoEachShokuzai", xSql, xParameterList)
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "afGetWork_MeisaiTanniData_TenpoEachShokuzai(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
	    apintResultCode = G_CON_RESULT_CODE_NO_DATA
		Erase aparrRecordTbl
	Case Else
		'SQL_SUCCESS
	End Select
	Set xParameterList = Nothing
	
	afGetWork_MeisaiTanniData_TenpoEachShokuzai = True
	
End Function

Function afGetWork_MeisaiTanniData_EachShokuzai()
'************************************************************************
'*  関数名      : Function afGetWork_MeisaiTanniData_EachShokuzai
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 出力単位が【受注明細】・出力方法が【食材毎】の場合に使用
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
'*              : Rev 18.8.29  【保守対応】数量表示不具合対応(help-2978 s-886) by tamura
'************************************************************************
    Dim xSql
	Dim xParameterList
	
	
	afGetWork_MeisaiTanniData_EachShokuzai = False
	Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_EachShokuzai1")
	Set xParameterList = New ParameterList
	
	'SQL文(表示用リスト取得)
	xSql = ""
	xSql = xSql & "SELECT"
	If apintShukeiTanni = P_CON_SHUKEI_TANNI_NOUHINBI Then
	    xSql = xSql & " [SVJ_受注予定照会2014].[納品日]"
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_EachShokuzai2")
	Else
	    xSql = xSql & " '' AS [納品日]"
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_EachShokuzai3")
	End If
	xSql = xSql & ",[SVJ_受注予定照会2014].[業者食材CD]"
	xSql = xSql & ",[SVJ_受注予定照会2014].[業者食材名称]"
	xSql = xSql & ",[SVJ_受注予定照会2014].[規格]"
	xSql = xSql & ",[SVJ_受注予定照会2014].[入数]"
	If apintDisplayTanni = P_CON_DISPLAY_TANNI_TANKA Then
	'--*【単価単位】で表示する場合
	    xSql = xSql & ",SUM([SVJ_受注予定照会2014].[受注予定数量]) AS 受注予定数量"
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_EachShokuzai4")
	Else
	'--*【発注単位】で表示する場合
        xSql = xSql & ",CASE WHEN [SVJ_受注予定照会2014].[入数] = 0 THEN 0 ELSE ROUND(SUM([SVJ_受注予定照会2014].[受注予定数量]) / [SVJ_受注予定照会2014].[入数], 1) END AS 受注予定数量"
        Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_EachShokuzai5")
    End If
	xSql = xSql & ",[SVJ_受注予定照会2014].[発注単位]"
	If apintKaiPageHaisouPattern = 1 Then
	    xSql = xSql & ",[SVJ_受注予定照会2014].[配送ﾊﾟﾀｰﾝCD]"
	    xSql = xSql & ",[SVJ_受注予定照会2014].[配送ﾊﾟﾀｰﾝ名称]"
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_EachShokuzai6")
	Else
	    xSql = xSql & ",-999 AS [配送ﾊﾟﾀｰﾝCD]"
	    xSql = xSql & ",'' AS [配送ﾊﾟﾀｰﾝ名称]"
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_EachShokuzai7")
	End If
	
	xSql = xSql & " FROM [SVJ_受注予定照会2014] WITH(NOLOCK)"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [納品日] <> ''"
	xSql = xSql & " AND [選択ﾌﾗｸﾞ] = 1"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	xSql = xSql & " GROUP BY"
    xSql = xSql & " [SVJ_受注予定照会2014].[業者食材CD]"
	xSql = xSql & ",[SVJ_受注予定照会2014].[業者食材名称]"
	xSql = xSql & ",[SVJ_受注予定照会2014].[規格]"
	xSql = xSql & ",[SVJ_受注予定照会2014].[入数]"
	xSql = xSql & ",[SVJ_受注予定照会2014].[発注単位]"
	If apintKaiPageHaisouPattern = 1 Then
	    xSql = xSql & ",[SVJ_受注予定照会2014].[企業CD]"
	    xSql = xSql & ",[SVJ_受注予定照会2014].[配送ﾊﾟﾀｰﾝCD]"
	    xSql = xSql & ",[SVJ_受注予定照会2014].[配送ﾊﾟﾀｰﾝ名称]"
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_EachShokuzai8")
	End If
	If apintShukeiTanni = P_CON_SHUKEI_TANNI_NOUHINBI Then
	    xSql = xSql & ",[SVJ_受注予定照会2014].[納品日]"
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_EachShokuzai9")
	End If
	
	xSql = xSql & " ORDER BY"
	If apintShukeiTanni = P_CON_SHUKEI_TANNI_NOUHINBI Then
	    xSql = xSql & " [SVJ_受注予定照会2014].[納品日],"
	    Call csMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_EachShokuzai10")
	End If
	xSql = xSql & " [SVJ_受注予定照会2014].[業者食材CD]"
	
	Call csSQLMonitorLog("meisai_ajax_search.asp", "afGetWork_MeisaiTanniData_EachShokuzai", xSql, xParameterList)
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "afGetWork_MeisaiTanniData_EachShokuzai(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
	    apintResultCode = G_CON_RESULT_CODE_NO_DATA
		Erase aparrRecordTbl
	Case Else
		'SQL_SUCCESS
	End Select
	Set xParameterList = Nothing
	
	afGetWork_MeisaiTanniData_EachShokuzai = True
	
End Function

Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
'************************************************************************
	Dim xIdx
	Dim xTemp
	
	Dim xKigyoLbl
	Dim xHaisouPatternLbl
	Dim xShiwakeGroupLbl	
	
	If apstrKigyoCd = "0" Then
        xKigyoLbl = "選択無し"
    Else
        xKigyoLbl = xstrKigyoName
        xTemp = UBound(Split(apstrKigyoCd,","))
        If xTemp <> 0 Then
            xKigyoLbl = xKigyoLbl & " 他" & xTemp & "件"
        End If
    End If
    
    If apstrHaisouPatternCd = "-999" Then
        xHaisouPatternLbl = "選択無し"
    Else
        xHaisouPatternLbl = xstrHaisouPatternName
        xTemp = UBound(Split(apstrHaisouPatternCd,","))
        If xTemp <> 0 Then
            xHaisouPatternLbl = xHaisouPatternLbl & " 他" & xTemp & "件"
        End If
    End If
    
    xShiwakeGroupLbl = apRequestDataMap.GetStr("strShiwakeGroupName") 
	
	
Response.Clear()
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"
%>
<div>
<table>
<tr>
	<td colspan="9">
		<div class="divKensakuJyoken" style="margin : 5px;">
			<table>
			<colgroup>
				<col width="100px">
				<col width="*">
				<col width="300px">
				<col width="100px">
				<col width="*">
				<col width="250px">
			</colgroup>
			<tr>
				<td><%=apstrNouhinbiLbl %></td>
				<td>：</td>
				<td><%=afFormatDate_YYYYMMDD(apdateNouhinbiFrom) & "～" & afFormatDate_YYYYMMDD(apdateNouhinbiTo) %></td>
				<td>企業名</td>
				<td>：</td>
				<td><% = xKigyoLbl %></td>
			</tr>
			<tr>
				<td>配送パターン名</td>
				<td>：</td>
				<td><% = xHaisouPatternLbl %></td>
				<td>仕分グループ</td>
				<td>：</td>
				<td><% = xShiwakeGroupLbl %></td>
			</tr>
			<tr>
				<td>受注確定状況</td>
				<td>：</td>
				<td><% = afGetJuchuKakuteiLbl(apintJuchuKakuteiKubun) %></td>
				<td>集計単位</td>
				<td>：</td>
				<td><% = afGetShukeiTanniLbl(apintShukeiTanni) %></td>
			</tr>
			<tr>
				<td>出力方法</td>
				<td>：</td>
				<td><% = afGetOutputMethodLbl(apintOutputMethod) %></td>
				<td>出力順</td>
				<td>：</td>
				<td><% = afGetOutputOrderLbl(xintOutputOrder) %></td>
			</tr>
			<tr>
				<td>食材表示単位</td>
				<td>：</td>
				<td colspan="4"><% = afGetDisplayTanniLbl(apintDisplayTanni) %></td>
			</tr>
			</table>
		</div>
	</td>
</tr>
</table>
</div>
<div id="divResult_MeisaiSearch">
    <%Call asCreateHtml_Meisai_ResultDiv() %>
</div>

<%
End Sub

Sub asCreateHtml_Meisai_ResultDiv()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_ResultDiv()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
'************************************************************************
    Dim xIdx
    Dim xTempNouhinbi
    Dim xTempHeaderKey
    Dim xTempShokuzaiCd
    Dim xTempKigyoCd
    Dim xTempTenpoCd
    Dim xTempHaisouPatternCd
    Dim xTempHacchuTanni
    Dim xTempIrisu
    
    Dim xstrMessage
    'メッセージの作成
    If apintJuchuKakuteiKubun = P_CON_JUCHU_KAKUTEI_KUBUN_ONLY_MIKAKUTEI Then
        '--*受注確定状況が【未確定分のみ】の場合
        xstrMessage = "注)締時間前の未確定データが表示されます。<br>"
    Else
        '--*受注確定状況が【受注確定分及び未確定分】の場合
        xstrMessage = "注)締時間後の確定データ、および締時間前の未確定データが表示されます。<br>"
    End If
    xstrMessage = xstrMessage & "締時間付近での検索時は、画面を切り替えると件数や金額が変わる場合がございますのでご注意ください。"
    
    
%>
    <div id="divPageButtons">
    <%'ページボタン部のhtml
    Call asCreateHtml_PgaeButton()
    %>
    </div>
	<table class="tbl_radius tbl_shadow tbl_border">
	<%
	Select Case xintOutputTanni
	Case P_CON_OUTPUT_TANNI_KIGYO, P_CON_OUTPUT_TANNI_TENPO
	    Call asCreateHtml_MeisaiSearch_TableHeader_KigyoTenpo_Tanni()
	Case Else
	    Call asCreateHtml_MeisaiSearch_TableHeader_Meisai_Tanni()
	End Select
	If aplngRecordCnt > 0 Then
	    'ヘッダーとなる項目の初期化
	    xTempNouhinbi = ""
	    xTempHeaderKey = ""
	    xTempShokuzaiCd = ""
	    xTempKigyoCd = 0
	    xTempTenpoCd = 0
	    xTempHaisouPatternCd = -999
	    xTempHacchuTanni = ""
	    xTempIrisu       = ""
		For xIdx = 0 To aplngRecordCnt - 1
		    Select Case xintOutputTanni
	        Case P_CON_OUTPUT_TANNI_KIGYO, P_CON_OUTPUT_TANNI_TENPO
			    Call asCreateHtml_MeisaiSearch_TableField_KigyoTenpo_Tanni(xTempNouhinbi, xIdx)
			    xTempNouhinbi = aparrRecordTbl(P_CON_IDX_KIGYOTENPO_TANNI_NOUHINBI, xIdx)
			Case Else
			    Select Case apintOutputMethod
			    Case P_CON_OUTPUT_METHOD_SHOKUZAI_EACH_TENPO
			    '出力方法が【食材別・店舗毎】の場合
			        Select Case xintOutputOrder
			        Case P_CON_OUTPUT_ORDER_SHOKUZAI_TENPO_NOUHINBI
			        '--*出力順が『食材・店舗・納品日』の場合
			            Call asCreateHtml_MeisaiSearch_TableField_MeisaiTanni_ShokuzaiTenpoNouhinbi(xTempShokuzaiCd, xTempHaisouPatternCd, xTempKigyoCd, xTempTenpoCd, xIdx, xTempHacchuTanni, xTempIrisu)
			        Case Else
			        '--*出力順が『納品日・食材・店舗』OR集計単位が『期間集計』の場合
                        Call asCreateHtml_MeisaiSearch_TableField_MeisaiTanni_NouhinbiShokuzaiTenpo(xTempNouhinbi, xTempHeaderKey, xTempShokuzaiCd, xTempKigyoCd, xIdx, xTempHacchuTanni, xTempIrisu)
                    End Select
                    xTempShokuzaiCd     = aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_SHOKUZAI_CODE, xIdx) 
                    xTempKigyoCd        = aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_KIGYO_CODE, xIdx) 
                    xTempTenpoCd        = aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_TENPO_CODE, xIdx)
                    xTempHaisouPatternCd= aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_HAISOUPATTERN_CODE, xIdx)
                    xTempHeaderKey      = aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_HAISOUPATTERN_KEY, xIdx)
                    xTempHacchuTanni    = aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_HACCHU_TANNI, xIdx)
                    xTempIrisu          = aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_IRISU, xIdx)
			    Case P_CON_OUTPUT_METHOD_TENPO_EACH_SHOKUZAI
			    '出力方法が【店舗別・食材毎】の場合
			        Select Case xintOutputOrder
			        Case P_CON_OUTPUT_ORDER_TENPO_NOUHINBI_SHOKUZAI
			        '--*出力順が『店舗・納品日・食材』の場合
			            Call asCreateHtml_MeisaiSearch_TableField_MeisaiTanni_TenpoNouhinbiShokuzai(xTempNouhinbi, xTempHeaderKey, xIdx)
			        Case P_CON_OUTPUT_ORDER_TENPO_SHOKUZAI_NOUHINBI
			        '--*出力順が『店舗・食材・納品日』の場合
			            Call asCreateHtml_MeisaiSearch_TableField_MeisaiTanni_TenpoShokuzaiNouhinbi(xTempShokuzaiCd, xTempHaisouPatternCd, xTempHeaderKey, xIdx)
			            xTempShokuzaiCd = aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_SHOKUZAI_CODE, xIdx)
			            xTempHaisouPatternCd = aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_HAISOUPATTERN_CODE, xIdx)
			        Case Else
			        '--*出力順が『納品日・店舗・食材』OR集計単位が『期間集計』の場合
			            Call asCreateHtml_MeisaiSearch_TableField_MeisaiTanni_NouhinbiTenpoShokuzai(xTempNouhinbi, xTempHeaderKey, xIdx)
			        End Select
			        xTempHeaderKey = aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_KIGYOTENPO_KEY, xIdx)
			    Case P_CON_OUTPUT_METHOD_EACH_SHOKUZAI
			    '出力方法が【(納品先に関わらず)食材毎】の場合
			        Call asCreateHtml_MeisaiSearch_TableField_Meisai_Tanni(xTempNouhinbi, xIdx)
			    End Select
                xTempNouhinbi = aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_NOUHINBI, xIdx)
			End Select
		Next
	End If
	%>
	</table>

    <div style="width:900px; margin-top:10px; margin-bottom:10px;">
	    <div style="color:Red;"><%= xstrMessage %></div>
    </div>
<% 
End Sub



Sub asCreateHtml_PgaeButton()
'************************************************************************
'*  関数名      : Sub asCreateHtml_PgaeButton() 
'*  機能概要    : ボタン部のHTMLを出力する
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴　  : Rev 14.9.4 新規作成 by 森川
'************************************************************************
	Dim xVisibleBtnCheck    '全選択・選択解除ボタン表示スタイル
	
	xVisibleBtnCheck = "hidden"
    If xintOutputTanni <> P_CON_OUTPUT_TANNI_MEISAI Then
        xVisibleBtnCheck = "visible"
    End If
%>
<table>
<%If xintOutputTanni = P_CON_OUTPUT_TANNI_MEISAI Then %>
<tr>
    <td width="300px" class="cell_right cell_Redcharacter">
        <%=afFormatDate_YYYYMMDD(xstrNouhinbiFrom) & "～" & afFormatDate_YYYYMMDD(xstrNouhinbiTo) %>
    </td>
</tr>
<%End If %>
<tr>
	<td width="90px">
		<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL %>" id="imgSelectAll_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnCheck %>;" alt="全選択" title="全選択"
		 onclick="$('#divResult_MeisaiSearch input.select_active').prop('checked',true);" />
	</td>
	<td width="90px">
		<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL %>" id="imgSelectAllCancel_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnCheck %>;" alt="全選択解除" title="全選択解除"
		 onclick="$('#divResult_MeisaiSearch input.blnCheckFlg').prop('checked',false);" />
	</td>
	<td width="90px">
		<img src="<%=G_CON_IMG_BTN_SELECTDATA_PDF%>" id="imgbtnPDFSelect" class="img_button" alt="選択データ出力" title="選択データ出力"
		 onclick="asReDisplay_MeisaiSearch(this.id)" />
	</td>
	<td width="90px">
		<img src="<%=G_CON_IMG_BTN_SUB_DOWNLOAD%>" id="imgbtnDownloadSub" class="img_button" alt="ダウンロード" title="ダウンロード"
		 onclick="asReDisplay_MeisaiSearch(this.id)" />
	</td>
	<td width="60px" class="cell_left">
		（<% = aplngRecordCnt %>件）
	</td>
	
</tr>
</table>
<input type="hidden" id="hidMeisaiSearchResult"	value="0" />
<input type="hidden" id="strWorkCreateDate"		value="<% = apstrWorkCreateDate %>" />
<input type="hidden" id="lngRecordCnt"			value="<% = aplngRecordCnt %>" />
<input type="hidden" id="strSourceId" />
<input type="hidden" id="hidKaiPageHaisouPattern" value="<% = apintKaiPageHaisouPattern %>" />
<input type="hidden" id="hidJuchuKakuteiKubun" value="<% = apintJuchuKakuteiKubun %>" />
<input type="hidden" id="hidShukeiTanni"       value="<% = apintShukeiTanni %>" />
<input type="hidden" id="hidOutputMethod"      value="<% = apintOutputMethod %>" />
<input type="hidden" id="hidOutputOrder"       value="<% = apintOutputOrder %>" />
<input type="hidden" id="hidDisplayTanni"      value="<% = apintDisplayTanni %>" />
<input type="hidden" id="hidTmpOutputTanni"    value="<% = xintOutputTanni %>" />

<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader_KigyoTenpo_Tanni()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader_KigyoTenpo_Tanni()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 出力単位が【企業別受注状況】、【店舗別受注状況】の場合に使用
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
'************************************************************************
%>

<tr>
    <%If apintShukeiTanni = P_CON_SHUKEI_TANNI_NOUHINBI Then  %>
	    <td class="cell_header cell_center" colspan="2" nowrap><%=apstrNouhinbiLbl %></td>
	<%End If %>
	<td class="cell_header cell_center" nowrap>選択</td>
	<td class="cell_header cell_center" nowrap>企業コード</td>
	<td class="cell_header cell_center" nowrap>企業名称</td>
	<%If xintOutputTanni = P_CON_OUTPUT_TANNI_TENPO Then%>
	    <td class="cell_header cell_center" nowrap>店舗コード</td>
	    <td class="cell_header cell_center" nowrap>店舗名称</td>
	<%End If %>
	<td class="cell_header cell_center" nowrap>受注予定件数</td>
	<td class="cell_header cell_center" nowrap>受注予定金額</td>
	<%If apintKaiPageHaisouPattern = 1 Then %>
	    <td class="cell_header cell_center" nowrap>配送パターン</td>
	<%End If %>
</tr>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_TableHeader_Meisai_Tanni()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader_Meisai_Tanni()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 出力単位が【受注明細】の場合に使用
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
'************************************************************************
    Dim xstrTanniLbl
    
    xstrTanniLbl = cfIIf(apintDisplayTanni = P_CON_DISPLAY_TANNI_TANKA, "単価単位", "発注単位")

'出力方法によってテーブルの幅を変更
Select Case apintOutputMethod
Case P_CON_OUTPUT_METHOD_SHOKUZAI_EACH_TENPO
'--*【食材別・店舗毎】の場合
%>

<colgroup width="100px"></colgroup>
<colgroup width="250px"></colgroup>
<colgroup width="100px"></colgroup>
<colgroup width="110px"></colgroup>
<colgroup width="70px"></colgroup>
<colgroup width="70px"></colgroup>
<colgroup width="80px"></colgroup>
<colgroup width="120px"></colgroup>
<%If apintKaiPageHaisouPattern = 1 Then %>
    <colgroup width="100px"></colgroup>
<%End If %>

<tr>
	<td class="cell_header cell_center" nowrap>食材コード</td>
	<td class="cell_header cell_center" nowrap>食材名称</td>
	<td class="cell_header cell_center" colspan="2" nowrap>規格</td>
	<td class="cell_header cell_center" nowrap>入数</td>
	<td class="cell_header cell_center" colspan="2" nowrap>受注予定数量</td>
	<td class="cell_header cell_center" nowrap><%=xstrTanniLbl %></td>
	<%If apintKaiPageHaisouPattern = 1 Then %>
	    <td class="cell_header cell_center" nowrap>配送パターン</td>
	<%End If %>
</tr>
<%
Case P_CON_OUTPUT_METHOD_TENPO_EACH_SHOKUZAI
'--*【店舗別・食材毎】の場合
%>
<colgroup width="100px"></colgroup>
<colgroup width="300px"></colgroup>
<colgroup width="100px"></colgroup>
<colgroup width="60px"></colgroup>
<colgroup width="70px"></colgroup>
<colgroup width="100px"></colgroup>
<colgroup width="70px"></colgroup>
<%If apintKaiPageHaisouPattern = 1 Then %>
    <colgroup width="100px"></colgroup>
<%End If %>

<tr>
	<td class="cell_header cell_center" nowrap>食材コード</td>
	<td class="cell_header cell_center" nowrap>食材名称</td>
	<td class="cell_header cell_center" colspan="2" nowrap>規格</td>
	<td class="cell_header cell_center" nowrap>入数</td>
	<td class="cell_header cell_center" nowrap>受注予定数量</td>
	<td class="cell_header cell_center" nowrap><%=xstrTanniLbl %></td>
	<%If apintKaiPageHaisouPattern = 1 Then %>
	    <td class="cell_header cell_center" nowrap>配送パターン</td>
	<%End If %>
</tr>
<%
Case Else
'--*【(納品先に関わらず)食材毎】の場合
%>
<tr>
	<td class="cell_header cell_center" nowrap>食材コード</td>
	<td class="cell_header cell_center" nowrap>食材名称</td>
	<td class="cell_header cell_center" nowrap>規格</td>
	<td class="cell_header cell_center" nowrap>入数</td>
	<td class="cell_header cell_center" nowrap>受注予定数量</td>
	<td class="cell_header cell_center" nowrap><%=xstrTanniLbl %></td>
	<%If apintKaiPageHaisouPattern = 1 Then %>
	    <td class="cell_header cell_center" nowrap>配送パターン</td>
	<%End If %>
</tr>
<%
End Select

End Sub

Sub asCreateHtml_MeisaiSearch_TableField_KigyoTenpo_Tanni(ByVal vstrNouhinbi, ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField_KigyoTenpo_Tanni()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vstrNouhinbi : 納品日
'*              : ByVal vIdx         : インデックス
'*  備考        : 出力単位が【企業別受注状況】、【店舗別受注状況】の場合に使用
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
'*              : Rev 20.1.30 No.34 店舗価格、本部価格の表示の改修（s-1014） by 川浪
'************************************************************************	
	Dim xRowspan
	Dim xClass
	Dim xSelectFlg
	xRowspan = cfTryCLng(aparrRecordTbl(P_CON_IDX_KIGYOTENPO_TANNI_ROWSPAN, vIdx),1)

    '曜日別背景色の設定
	Select Case cfTryCstr(aparrRecordTbl(P_CON_IDX_KIGYOTENPO_TANNI_YOUBI, vIdx))
	Case "red"
	    xClass = "Holiday"
	Case "blue"
	    xClass = "Saturday"
	Case Else
	    xClass = ""
	End Select
	
	'セレクトボックスの設定
	If cfTryCInt(aparrRecordTbl(P_CON_IDX_KIGYOTENPO_TANNI_JUCHU_KENSU, vIdx), 0) = 0 Then
	'--実績が無い企業の場合→セレクトボックスは非活性
	    xSelectFlg = "disabled"
	Else
	'--実績がある企業の場合→セレクトボックスをチェックする
	    xSelectFlg = "checked"
	End If
	
%>
<tr>
    <%If apintShukeiTanni = P_CON_SHUKEI_TANNI_NOUHINBI Then  %>
        <%If cfTryCstr(vstrNouhinbi) <> cfTryCStr(aparrRecordTbl(P_CON_IDX_KIGYOTENPO_TANNI_NOUHINBI, vIdx)) Then %>
        <%'納品日 %>
	    <td class="cell_header cell_center" rowspan="<%=xRowspan %>" nowrap>
		    <% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_KIGYOTENPO_TANNI_NOUHINBI, vIdx)) %>
	    </td>
	    <%'曜日 %>
	    <td class="cell_header cell_center <%=xClass %>" rowspan="<%=xRowspan %>" nowrap>
		    <% = cfHtmlEncode(Mid(afFormatDate_YYYYMMDD(aparrRecordTbl(P_CON_IDX_KIGYOTENPO_TANNI_NOUHINBI, vIdx)), 13,1)) %>
	    </td>
	    <%End If %>
	<%End If %>
	<%'選択ﾌﾗｸﾞ %>
	<td class="cell_field cell_center" nowrap>
	    <input type="checkbox" id="blnCheckFlg_<% = vIdx %>" value="1" class="blnCheckFlg <%=cfIIf(xSelectFlg="checked", "select_active", "") %>" <%=xSelectFlg %> />
	</td>
	<%'企業CD %>
	<td class="cell_field cell_right" nowrap>
		<% = aparrRecordTbl(P_CON_IDX_KIGYOTENPO_TANNI_KIGYO_CODE, vIdx) %>
	</td>
	<%'企業名称 %>
	<td class="cell_field cell_left" nowrap>
		<% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_KIGYOTENPO_TANNI_KIGYO_NAME, vIdx)) %>
	</td>
	<%If xintOutputTanni = P_CON_OUTPUT_TANNI_TENPO then %>
	    <%'店舗CD %>
	    <td class="cell_field cell_right" nowrap>
		    <% = aparrRecordTbl(P_CON_IDX_KIGYOTENPO_TANNI_TENPO_CODE, vIdx) %>
	    </td>
	    <%'店舗名称 %>
	    <td class="cell_field cell_left" nowrap>
		    <% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_KIGYOTENPO_TANNI_TENPO_NAME, vIdx)) %>
	    </td>
	<%End If %>
    <%'受注予定件数 %>
	<td class="cell_field cell_right fontBold" nowrap>
		<% = cfHtmlEncode(afFormatDecimal(aparrRecordTbl(P_CON_IDX_KIGYOTENPO_TANNI_JUCHU_KENSU, vIdx),0)) %>
	</td>
	<%'受注予定金額 %>
	<td class="cell_field cell_right fontBold" nowrap>
        <%If aparrRecordTbl(P_CON_IDX_MEISAI_TENPO_SHIIRE_TANKA_KUBUN, vIdx) <> "1" then %>
		    <% = cfHtmlEncode(afFormatDecimal(aparrRecordTbl(P_CON_IDX_KIGYOTENPO_TANNI_JUCHU_KINGAKU, vIdx),0)) %>
        <%End If %>
     </td>
	<%If apintKaiPageHaisouPattern = 1 Then %>
	    <%'配送パターン %>
	    <td class="cell_field cell_left" nowrap>
		    <% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_KIGYOTENPO_TANNI_HAISOUPATTERN_NAME, vIdx)) %>
	    </td>
	<%End If %>
	<input type="hidden" id="hidKigyoCd_<%=vIdx %>" value="<%=aparrRecordTbl(P_CON_IDX_KIGYOTENPO_TANNI_KIGYO_CODE, vIdx) %>" />
	<input type="hidden" id="hidTenpoCd_<%=vIdx %>" value="<%=aparrRecordTbl(P_CON_IDX_KIGYOTENPO_TANNI_TENPO_CODE, vIdx) %>" />
	<input type="hidden" id="hidHaisouPatternCd_<%=vIdx %>" value="<%=aparrRecordTbl(P_CON_IDX_KIGYOTENPO_TANNI_HAISOUPATTERN_CODE, vIdx) %>" />
	<input type="hidden" id="hidNouhinbi_<%=vIdx %>" value="<%=aparrRecordTbl(P_CON_IDX_KIGYOTENPO_TANNI_NOUHINBI, vIdx) %>" />
	
</tr>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_TableField_MeisaiTanni_NouhinbiShokuzaiTenpo(ByVal vstrNouhinbi, ByVal vstrHaisouPatternKey, ByVal vstrShokuzaiCd, ByVal vlngKigyoCd, ByVal vIdx, ByVal vstrHacchuTanni, ByVal vstIrisu)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField_Meisai_Tanni()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vstrNouhinbi            : 納品日
'*              : ByVal vstrHaisouPatternKey    : 配送ﾊﾟﾀｰﾝｷｰ（企業CD+配送ﾊﾟﾀｰﾝCD）（※配送ﾊﾟﾀｰﾝで改ページする場合のみ使用）
'*              : ByVal vstrShokuzaiCd          : 食材CD
'*              : ByVal vlngKigyoCd             : 企業CD
'*              : ByVal vIdx                    : インデックス
'*              : ByVal vstrHacchuTanni         : 発注単位
'*              : ByVal vstIrisu                : 入数
'*  備考        : 出力単位が【受注明細】・出力方法が【食材別・店舗毎】
'*              : 出力順が【納品日・食材・店舗】OR集計単位が【期間集計】の場合に使用
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
'************************************************************************	
    Dim xJuchuAmount        '受注予定数量
    Dim xJuchuAmountAll     '受注予定数量(総計)
    Dim xJuchuAmountKigyo   '受注予定数量(企業計)
	Dim xDec                '受注予定数量の小数桁数
	Dim xHeaderOutputFlg    'ヘッダー出力ﾌﾗｸﾞ
	Dim xRowSpan
	
	If apintDisplayTanni = P_CON_DISPLAY_TANNI_TANKA Then
	'【単価単位】の場合
	    xDec = 3
	Else
	'【発注単位】の場合
	    xDec = 1
	End If
	xJuchuAmount        = cfTryCCur(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_JUCHU_AMOUNT, vIdx),0)
	xJuchuAmountAll     = cfTryCCur(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_ALL_SUM, vIdx),0)
	xJuchuAmountKigyo   = cfTryCCur(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_KIGYO_SUM, vIdx),0)
	
	xRowSpan = cfTryCInt(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_TENPO_COUNT, vIdx),0)
	
	'ヘッダー出力フラグの設定
	If cfTryCstr(vstrShokuzaiCd) <> cfTryCStr(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_SHOKUZAI_CODE, vIdx)) _
     Or cfTryCstr(vstrNouhinbi) <> cfTryCStr(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_NOUHINBI, vIdx)) _
     Or cfTryCstr(vstrHaisouPatternKey) <> cfTryCStr(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_HAISOUPATTERN_KEY, vIdx)) _
     Or cfTryCstr(vstrHacchuTanni) <> cfTryCStr(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_HACCHU_TANNI, vIdx)) _
     Or cfTryCstr(vstIrisu) <> cfTryCStr(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_IRISU, vIdx)) Then
        xHeaderOutputFlg = True
    Else
        xHeaderOutputFlg = False
    End If
%>
<%If apintShukeiTanni = P_CON_SHUKEI_TANNI_NOUHINBI Then  %>
        <%If cfTryCstr(vstrNouhinbi) <> cfTryCStr(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_NOUHINBI, vIdx)) Then %>
        <tr>
            <%'納品日 %>
            <td class="cell_Nouhinbi cell_field cell_left" colspan="<%=cfIIf(apintKaiPageHaisouPattern = 1,9,8) %>" nowrap>
	            <% = cfHtmlEncode(afFormatDate_YYYYMMDD(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_NOUHINBI, vIdx))) %>
            </td>
        </tr>
        <%End If %>
<%End If %>
<%If xHeaderOutputFlg Then %>
<tr>
	<%'食材CD %>
	<td class="cell_field cell_SubHeader cell_right" nowrap>
		<% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_SHOKUZAI_CODE, vIdx)) %>
	</td>
	<%'食材名称 %>
	<td class="cell_field cell_SubHeader cell_left fontBold" nowrap>
		<% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_SHOKUZAI_NAME, vIdx)) %>
	</td>
    <%'規格 %>
	<td class="cell_field cell_SubHeader cell_left fontBold" colspan="2" nowrap>
		<% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_KIKAKU, vIdx)) %>
	</td>
	<%'入数 %>
	<td class="cell_field cell_SubHeader cell_right" nowrap>
		<% = cfHtmlEncode(afFormatDecimal(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_IRISU, vIdx),3)) %>
	</td>
	<%'受注予定数量(総計)%>
    <td class="cell_field cell_SubHeader cell_right fontBold" colspan="2" nowrap>
	    <% = cfHtmlEncode(afFormatDecimal(xJuchuAmountAll,xDec)) %>
	</td>	
	<%'発注単位 %>
	<td class="cell_field cell_SubHeader cell_left" nowrap>
		<% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_HACCHU_TANNI, vIdx)) %>
	</td>
	<%If apintKaiPageHaisouPattern = 1 Then %>
        <%'配送パターン %>
	    <td class="cell_field cell_SubHeader cell_left" nowrap>
		    <% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_HAISOUPATTERN_NAME, vIdx)) %>
	    </td>
	<%End If %>
</tr>
<%End If %>
<%If cfTryCLng(vlngKigyoCd,0) <> cfTryCLng(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_KIGYO_CODE, vIdx),0) Or xHeaderOutputFlg Then %>
<tr>
    <%'企業CD %>
    <td class="cell_field cell_right" rowspan="<%=xRowSpan %>" nowrap>
	    <% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_KIGYO_CODE, vIdx)) %>
	</td>
    <%'企業名称 %>
    <td class="cell_field cell_left" rowspan="<%=xRowSpan %>" nowrap>
	    <% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_KIGYO_NAME, vIdx)) %>
	</td>
    <%'店舗CD %>
    <td class="cell_field cell_right" nowrap>
	    <% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_TENPO_CODE, vIdx)) %>
	</td>
    <%'店舗名称 %>
    <td class="cell_field cell_left" colspan="2" nowrap>
	    <% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_TENPO_NAME, vIdx)) %>
	</td>
    <%'受注予定数量 %>
	<td class="cell_field cell_right fontBold" nowrap>
	    <% = cfHtmlEncode(afFormatDecimal(xJuchuAmount,xDec)) %>
	</td>
	<%'受注予定数量(企業) %>
	<td class="cell_field cell_right fontBold" rowspan="<%=xRowSpan %>" nowrap>
	    <% = cfHtmlEncode(afFormatDecimal(xJuchuAmountKigyo,xDec)) %>
	</td>
	<%'空白セル %>
	<td class="cell_field" rowspan="<%=xRowSpan %>"></td>
	<%If apintKaiPageHaisouPattern = 1 Then %>
	    <td class="cell_field" rowspan="<%=xRowSpan %>"></td>
	<%End If %>
</tr>
<%Else %>
<tr>
    <%'店舗CD %>
    <td class="cell_field cell_right" nowrap>
        <% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_TENPO_CODE, vIdx)) %>
    </td>
    <%'店舗名称 %>
    <td class="cell_field cell_left" colspan="2" nowrap>
        <% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_TENPO_NAME, vIdx)) %>
    </td>
    <%'受注予定数量 %>
    <td class="cell_field cell_right fontBold" nowrap>
        <% = cfHtmlEncode(afFormatDecimal(xJuchuAmount,xDec)) %>
    </td>
</tr>
<%End If %>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_TableField_MeisaiTanni_ShokuzaiTenpoNouhinbi(ByVal vstrShokuzaiCd, ByVal vintHaisouPatternCd, ByVal vlngKigyoCd, Byval vintTenpoCd, ByVal vIdx, ByVal vstrHacchuTanni, ByVal vstIrisu)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField_Meisai_Tanni()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vstrShokuzaiCd          : 食材CD
'*              : ByVal vintHaisouPatternCd     : 配送ﾊﾟﾀｰﾝCD
'*              : ByVal vlngKigyoCd             : 企業CD
'*              : ByVal vintTenpoCd             : 店舗CD
'*              : ByVal vIdx         : インデックス
'*              : ByVal vstrHacchuTanni         : 発注単位
'*              : ByVal vstIrisu                : 入数
'*  備考        : 出力単位が【受注明細】・出力方法が【食材別・店舗毎】
'*              : 出力順が【食材・店舗・納品日】の場合に使用
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
'************************************************************************	
    Dim xJuchuAmount        '受注予定数量
    Dim xJuchuAmountAll     '受注予定数量(総計)
    Dim xJuchuAmountKigyo   '受注予定数量(企業計)
    Dim xJuchuAmountTenpo   '受注予定数量(店舗計)
	Dim xDec                '受注予定数量の小数桁数
	Dim xHeaderOutputFlg    'ヘッダー出力ﾌﾗｸﾞ
	
	Dim xRowspan_Kigyo      '企業項目のRowspan
	Dim xRowspan_Tenpo      '店舗項目のRowspan
	
	If apintDisplayTanni = P_CON_DISPLAY_TANNI_TANKA Then
	'【単価単位】の場合
	    xDec = 3
	Else
	'【発注単位】の場合
	    xDec = 1
	End If
	xJuchuAmount        = cfTryCCur(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_JUCHU_AMOUNT, vIdx),0)
	xJuchuAmountAll     = cfTryCCur(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_ALL_SUM, vIdx),0)
	xJuchuAmountKigyo   = cfTryCCur(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_KIGYO_SUM, vIdx),0)
	xJuchuAmountTenpo   = cfTryCCur(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_TENPO_SUM, vIdx),0)
	
	'Rowspanの設定
	xRowspan_Kigyo = cfTryCInt(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_TENPO_NOUHINBI_COUNT, vIdx),0)
	xRowspan_Tenpo = cfTryCInt(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_NOUHINBI_COUNT, vIdx),0)
	
	'ヘッダー出力フラグの設定
	If cfTryCLng(vlngKigyoCd,0) <> cfTryCLng(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_KIGYO_CODE, vIdx),0) _
     Or cfTryCInt(vintHaisouPatternCd,-999) <> cfTryCInt(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_HAISOUPATTERN_CODE, vIdx),-999) _
     Or cfTryCstr(vstrShokuzaiCd) <> cfTryCStr(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_SHOKUZAI_CODE, vIdx)) _
     Or cfTryCstr(vstrHacchuTanni) <> cfTryCStr(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_HACCHU_TANNI, vIdx)) _
     Or cfTryCstr(vstIrisu) <> cfTryCStr(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_IRISU, vIdx)) Then
        xHeaderOutputFlg = True
    Else
        xHeaderOutputFlg = False
    End If
%>
<%If xHeaderOutputFlg = True Then%>
<tr>
	<%'食材CD %>
	<td class="cell_field cell_SubHeader cell_right" nowrap>
		<% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_SHOKUZAI_CODE, vIdx)) %>
	</td>
	<%'食材名称 %>
	<td class="cell_field cell_SubHeader cell_left fontBold" nowrap>
		<% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_SHOKUZAI_NAME, vIdx)) %>
	</td>
    <%'規格 %>
	<td class="cell_field cell_SubHeader cell_left fontBold" colspan="2" nowrap>
		<% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_KIKAKU, vIdx)) %>
	</td>
	<%'入数 %>
	<td class="cell_field cell_SubHeader cell_right" nowrap>
		<% = cfHtmlEncode(afFormatDecimal(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_IRISU, vIdx),3)) %>
	</td>
	<%'受注予定数量(総計)%>
    <td class="cell_field cell_SubHeader cell_right fontBold" colspan="2" nowrap>
	    <% = cfHtmlEncode(afFormatDecimal(xJuchuAmountAll,xDec)) %>
	</td>	
	<%'発注単位 %>
	<td class="cell_field cell_SubHeader cell_left" nowrap>
		<% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_HACCHU_TANNI, vIdx)) %>
	</td>
	<%If apintKaiPageHaisouPattern = 1 Then %>
        <%'配送パターン %>
	    <td class="cell_field cell_SubHeader cell_left" nowrap>
		    <% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_HAISOUPATTERN_NAME, vIdx)) %>
	    </td>
	<%End If %>
</tr>
<tr>
    <%'企業CD %>
    <td class="cell_field cell_right" rowspan="<%=xRowspan_Kigyo %>" nowrap>
	    <% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_KIGYO_CODE, vIdx)) %>
	</td>
    <%'企業名称 %>
    <td class="cell_field cell_left" rowspan="<%=xRowspan_Kigyo %>" nowrap>
	    <% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_KIGYO_NAME, vIdx)) %>
	</td>
	<%'店舗CD %>
    <td class="cell_field cell_right" rowspan="<%=xRowspan_Tenpo %>" nowrap>
	    <% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_TENPO_CODE, vIdx)) %>
	</td>
    <%'店舗名称 %>
    <td class="cell_field cell_left" colspan="2" nowrap>
	    <% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_TENPO_NAME, vIdx)) %>
	</td>
	<%'受注予定数量(店舗) %>
	<td class="cell_field cell_right fontBold" nowrap>
	    <% = cfHtmlEncode(afFormatDecimal(xJuchuAmountTenpo,xDec)) %>
	</td>
	<%'受注予定数量(企業) %>
	<td class="cell_field cell_right fontBold" rowspan="<%=xRowspan_Kigyo %>" nowrap>
	    <% = cfHtmlEncode(afFormatDecimal(xJuchuAmountKigyo,xDec)) %>
	</td>
	<%'空白セル %>
	<td class="cell_field" rowspan="<%=xRowspan_Kigyo %>"></td>
	<%If apintKaiPageHaisouPattern = 1 Then %>
	    <td class="cell_field" rowspan="<%=xRowspan_Kigyo %>"></td>
	<%End If %>
</tr>
<%End If%>
<%If xHeaderOutputFlg = False And cfTryCInt(vintTenpoCd,0) <> cfTryCInt(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_TENPO_CODE, vIdx),0) Then %>
<tr>
    <%'店舗CD %>
    <td class="cell_field cell_right" rowspan="<%=xRowspan_Tenpo %>" nowrap>
	    <% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_TENPO_CODE, vIdx)) %>
	</td>
    <%'店舗名称 %>
    <td class="cell_field cell_left" colspan="2" nowrap>
	    <% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_TENPO_NAME, vIdx)) %>
	</td>
	<%'受注予定数量(店舗) %>
	<td class="cell_field cell_right fontBold" nowrap>
	    <% = cfHtmlEncode(afFormatDecimal(xJuchuAmountTenpo,xDec)) %>
	</td>
</tr>
<%End If %>
<tr>
    <%'納品日 %>
    <td class="cell_Nouhinbi cell_field cell_right" colspan="2" nowrap>
        <% = cfHtmlEncode(afFormatDate_YYYYMMDD(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_NOUHINBI, vIdx))) %>
    </td>
    <%'受注予定数量 %>
	<td class="cell_Nouhinbi cell_field cell_right fontBold" nowrap>
	    <% = cfHtmlEncode(afFormatDecimal(xJuchuAmount,xDec)) %>
	</td>
</tr>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_TableField_MeisaiTanni_NouhinbiTenpoShokuzai(ByVal vstrNouhinbi, ByVal vstrHeaderKey, ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField_MeisaiTanni_NouhinbiTenpoShokuzai()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vstrNouhinbi : 納品日
'*              : ByVal vstrHeaderKey: 企業店舗キー
'*              : ByVal vIdx         : インデックス
'*  備考        : 出力単位が"受注明細"・出力方法が【店舗別・食材毎】
'*              : 出力順が【納品日・店舗・食材】OR 【期間集計】の場合に使用の場合に使用
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
'************************************************************************	
	Dim xJuchuAmount    '受注予定数量
	Dim xDec            '受注予定数量の小数桁数
	
	If apintDisplayTanni = P_CON_DISPLAY_TANNI_TANKA Then
	'【単価単位】の場合
	    xDec = 3
	Else
	'【発注単位】の場合
	    xDec = 1
	End If
	xJuchuAmount = cfTryCCur(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_JUCHU_AMOUNT, vIdx),0)
	
%>
<%If apintShukeiTanni = P_CON_SHUKEI_TANNI_NOUHINBI Then  %>
    <%If cfTryCstr(vstrNouhinbi) <> cfTryCStr(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_NOUHINBI, vIdx)) Then %>
    <tr>
        <%'納品日 %>
        <td class="cell_Nouhinbi cell_field cell_left" colspan="8" nowrap>
	        <% = cfHtmlEncode(afFormatDate_YYYYMMDD(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_NOUHINBI, vIdx))) %>
        </td>
    </tr>
    <%End If %>
<%End If %>
<%If cfTryCstr(vstrHeaderKey) <> cfTryCStr(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_KIGYOTENPO_KEY, vIdx)) _
 Or cfTryCstr(vstrNouhinbi) <> cfTryCStr(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_NOUHINBI, vIdx)) Then %>
<tr>
    <%'企業CD %>
    <td class="cell_field cell_SubHeader cell_right" nowrap>
	    <% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_KIGYO_CODE, vIdx)) %>
	</td>
    <%'企業名称 %>
    <td class="cell_field cell_SubHeader cell_left" nowrap>
	    <% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_KIGYO_NAME, vIdx)) %>
	</td>
    <%'店舗CD %>
    <td class="cell_field cell_SubHeader cell_right" nowrap>
	    <% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_TENPO_CODE, vIdx)) %>
	</td>
    <%'店舗名称 %>
    <td class="cell_field cell_SubHeader cell_left" colspan="5" nowrap>
	    <% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_TENPO_NAME, vIdx)) %>
	</td>
</tr>
<%End If %>
<tr>
	<%'食材CD %>
	<td class="cell_field cell_right" nowrap>
		<% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_SHOKUZAI_CODE, vIdx)) %>
	</td>
	<%'食材名称 %>
	<td class="cell_field cell_left fontBold" nowrap>
		<% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_SHOKUZAI_NAME, vIdx)) %>
	</td>
    <%'規格 %>
	<td class="cell_field cell_left fontBold" colspan="2" nowrap>
		<% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_KIKAKU, vIdx)) %>
	</td>
	<%'入数 %>
	<td class="cell_field cell_right" nowrap>
		<% = cfHtmlEncode(afFormatDecimal(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_IRISU, vIdx),3)) %>
	</td>
	<%'受注予定数量 %>
	<td class="cell_field cell_right fontBold" nowrap>
		<% = cfHtmlEncode(afFormatDecimal(xJuchuAmount,xDec)) %>
	</td>
	<%'発注単位 %>
	<td class="cell_field cell_left" nowrap>
		<% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_HACCHU_TANNI, vIdx)) %>
	</td>
	<%If apintKaiPageHaisouPattern = 1 Then %>
	    <%'配送パターン %>
	    <td class="cell_field cell_left" nowrap>
		    <% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_HAISOUPATTERN_NAME, vIdx)) %>
	    </td>
	<%End If %>
</tr>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_TableField_MeisaiTanni_TenpoNouhinbiShokuzai(ByVal vstrNouhinbi, ByVal vstrHeaderKey, ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField_MeisaiTanni_TenpoNouhinbiShokuzai()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vstrNouhinbi : 納品日
'*              : ByVal vstrHeaderKey: 企業店舗キー
'*              : ByVal vIdx         : インデックス
'*  備考        : 出力単位が"受注明細"・出力方法が【店舗別・食材毎】
'*              : 出力順が【店舗・納品日・食材】の場合に使用の場合に使用
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
'************************************************************************	
	Dim xJuchuAmount    '受注予定数量
	Dim xDec            '受注予定数量の小数桁数
	
	If apintDisplayTanni = P_CON_DISPLAY_TANNI_TANKA Then
	'【単価単位】の場合
	    xDec = 3
	Else
	'【発注単位】の場合
	    xDec = 1
	End If
	xJuchuAmount = cfTryCCur(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_JUCHU_AMOUNT, vIdx),0)
	
%>

<%If cfTryCstr(vstrHeaderKey) <> cfTryCStr(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_KIGYOTENPO_KEY, vIdx)) Then %>
<tr>
    <%'企業CD %>
    <td class="cell_field cell_SubHeader cell_right" nowrap>
	    <% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_KIGYO_CODE, vIdx)) %>
	</td>
    <%'企業名称 %>
    <td class="cell_field cell_SubHeader cell_left" nowrap>
	    <% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_KIGYO_NAME, vIdx)) %>
	</td>
    <%'店舗CD %>
    <td class="cell_field cell_SubHeader cell_right" nowrap>
	    <% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_TENPO_CODE, vIdx)) %>
	</td>
    <%'店舗名称 %>
    <td class="cell_field cell_SubHeader cell_left" colspan="5" nowrap>
	    <% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_TENPO_NAME, vIdx)) %>
	</td>
</tr>
<%End If %>
<%If cfTryCstr(vstrNouhinbi) <> cfTryCStr(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_NOUHINBI, vIdx)) _
 Or cfTryCstr(vstrHeaderKey) <> cfTryCStr(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_KIGYOTENPO_KEY, vIdx)) Then %>
<tr>
    <%'納品日 %>
    <td class="cell_Nouhinbi cell_field cell_left" colspan="8" nowrap>
        <% = cfHtmlEncode(afFormatDate_YYYYMMDD(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_NOUHINBI, vIdx))) %>
    </td>
</tr>
<%End If %>
<tr>
	<%'食材CD %>
	<td class="cell_field cell_right" nowrap>
		<% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_SHOKUZAI_CODE, vIdx)) %>
	</td>
	<%'食材名称 %>
	<td class="cell_field cell_left fontBold" nowrap>
		<% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_SHOKUZAI_NAME, vIdx)) %>
	</td>
    <%'規格 %>
	<td class="cell_field cell_left fontBold" colspan="2" nowrap>
		<% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_KIKAKU, vIdx)) %>
	</td>
	<%'入数 %>
	<td class="cell_field cell_right" nowrap>
		<% = cfHtmlEncode(afFormatDecimal(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_IRISU, vIdx),3)) %>
	</td>
	<%'受注予定数量 %>
	<td class="cell_field cell_right fontBold" nowrap>
		<% = cfHtmlEncode(afFormatDecimal(xJuchuAmount,xDec)) %>
	</td>
	<%'発注単位 %>
	<td class="cell_field cell_left" nowrap>
		<% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_HACCHU_TANNI, vIdx)) %>
	</td>
	<%If apintKaiPageHaisouPattern = 1 Then %>
	    <%'配送パターン %>
	    <td class="cell_field cell_left" nowrap>
		    <% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_HAISOUPATTERN_NAME, vIdx)) %>
	    </td>
	<%End If %>
</tr>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_TableField_MeisaiTanni_TenpoShokuzaiNouhinbi(ByVal vstrShokuzaiCd, ByVal vintHaisouPatternCd, ByVal vstrHeaderKey, ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField_MeisaiTanni_TenpoShokuzaiNouhinbi()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vstrShokuzaiCd      : 食材CD
'*              : ByVal vintHaisouPatternCd : 配送ﾊﾟﾀｰﾝCD
'*              : ByVal vstrHeaderKey       : 企業店舗キー
'*              : ByVal vIdx                : インデックス
'*  備考        : 出力単位が【受注明細】・出力方法が【店舗別・食材毎】
'*              : 出力順が【店舗・食材・納品日】の場合に使用の場合に使用
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
'************************************************************************	
	Dim xJuchuAmount        '受注予定数量
	Dim xJuchuAmountTenpo   '受注予定数量(店舗計)
	Dim xDec                '受注予定数量の小数桁数
	
	If apintDisplayTanni = P_CON_DISPLAY_TANNI_TANKA Then
	'【単価単位】の場合
	    xDec = 3
	Else
	'【発注単位】の場合
	    xDec = 1
	End If
	
	xJuchuAmount = cfTryCCur(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_JUCHU_AMOUNT, vIdx),0)
	xJuchuAmountTenpo = cfTryCCur(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_TENPO_SUM_EACH_SHOKUZAI, vIdx),0)
%>

<%If cfTryCstr(vstrHeaderKey) <> cfTryCStr(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_KIGYOTENPO_KEY, vIdx)) Then %>
<tr>
    <%'企業CD %>
    <td class="cell_field cell_SubHeader cell_right" nowrap>
	    <% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_KIGYO_CODE, vIdx)) %>
	</td>
    <%'企業名称 %>
    <td class="cell_field cell_SubHeader cell_left" nowrap>
	    <% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_KIGYO_NAME, vIdx)) %>
	</td>
    <%'店舗CD %>
    <td class="cell_field cell_SubHeader cell_right" nowrap>
	    <% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_TENPO_CODE, vIdx)) %>
	</td>
    <%'店舗名称 %>
    <td class="cell_field cell_SubHeader cell_left" colspan="<%=cfIIf(apintKaiPageHaisouPattern = 1,5,4) %>" nowrap>
	    <% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_TENPO_NAME, vIdx)) %>
	</td>
</tr>
<%End If %>
<%If cfTryCstr(vstrShokuzaiCd) <> cfTryCStr(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_SHOKUZAI_CODE, vIdx)) _
 Or cfTryCInt(vintHaisouPatternCd,-999) <> cfTryCInt(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_HAISOUPATTERN_CODE, vIdx),-999) _
 Or cfTryCstr(vstrHeaderKey) <> cfTryCStr(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_KIGYOTENPO_KEY, vIdx)) Then %>
<tr>
	<%'食材CD %>
	<td class="cell_field cell_right" nowrap>
		<% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_SHOKUZAI_CODE, vIdx)) %>
	</td>
	<%'食材名称 %>
	<td class="cell_field cell_left fontBold" nowrap>
		<% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_SHOKUZAI_NAME, vIdx)) %>
	</td>
    <%'規格 %>
	<td class="cell_field cell_left fontBold" colspan="2" nowrap>
		<% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_KIKAKU, vIdx)) %>
	</td>
	<%'入数 %>
	<td class="cell_field cell_right" nowrap>
		<% = cfHtmlEncode(afFormatDecimal(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_IRISU, vIdx),3)) %>
	</td>
	<%'受注予定数量 %>
	<td class="cell_field cell_right fontBold" nowrap>
		<% = cfHtmlEncode(afFormatDecimal(xJuchuAmountTenpo,xDec)) %>
	</td>
	<%'発注単位 %>
	<td class="cell_field cell_left" nowrap>
		<% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_HACCHU_TANNI, vIdx)) %>
	</td>
	<%If apintKaiPageHaisouPattern = 1 Then %>
	    <%'配送パターン %>
	    <td class="cell_field cell_left" nowrap>
		    <% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_HAISOUPATTERN_NAME, vIdx)) %>
	    </td>
	<%End If %>
</tr>
<%End If %>
<tr>
    <%'納品日 %>
    <td class="cell_Nouhinbi cell_field cell_right" colspan="5" nowrap>
        <% = cfHtmlEncode(afFormatDate_YYYYMMDD(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_NOUHINBI, vIdx))) %>
    </td>
    <%'受注予定数量 %>
	<td class="cell_Nouhinbi cell_field cell_right fontBold" nowrap>
	    <% = cfHtmlEncode(afFormatDecimal(xJuchuAmount,xDec)) %>
	</td>
	<td class="cell_Nouhinbi cell_field"></td>
	<%If apintKaiPageHaisouPattern = 1 Then %>
	    <td class="cell_Nouhinbi cell_field"></td>
	<%End If %>
</tr>


<%
End Sub

Sub asCreateHtml_MeisaiSearch_TableField_Meisai_Tanni(ByVal vstrNouhinbi, ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField_Meisai_Tanni()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vstrNouhinbi : 納品日
'*              : ByVal vIdx         : インデックス
'*  備考        : 出力単位が【受注明細】・出力方法が【(納品先に関わらず)食材毎】の場合に使用
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
'************************************************************************	
	Dim xJuchuAmount    '受注予定数量
	Dim xDec            '受注予定数量の小数桁数
	
	If apintDisplayTanni = P_CON_DISPLAY_TANNI_TANKA Then
	'【単価単位】の場合
	    xDec = 3
	Else
	'【発注単位】の場合
	    xDec = 1
	End If
	
	xJuchuAmount = cfTryCCur(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_JUCHU_AMOUNT, vIdx),0)
	
%>
<%If apintShukeiTanni = P_CON_SHUKEI_TANNI_NOUHINBI Then  %>
    <%If cfTryCstr(vstrNouhinbi) <> cfTryCStr(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_NOUHINBI, vIdx)) Then %>
    <tr>
        <%'納品日 %>
        <td class="cell_Nouhinbi cell_field cell_left" colspan="7" nowrap>
	        <% = cfHtmlEncode(afFormatDate_YYYYMMDD(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_NOUHINBI, vIdx))) %>
        </td>
    </tr>
    <%End If %>
<%End If %>
<tr>
	<%'食材CD %>
	<td class="cell_field cell_right" nowrap>
		<% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_SHOKUZAI_CODE, vIdx)) %>
	</td>
	<%'食材名称 %>
	<td class="cell_field cell_left" nowrap>
		<% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_SHOKUZAI_NAME, vIdx)) %>
	</td>
    <%'規格 %>
	<td class="cell_field cell_left" nowrap>
		<% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_KIKAKU, vIdx)) %>
	</td>
	<%'入数 %>
	<td class="cell_field cell_right" nowrap>
		<% = cfHtmlEncode(afFormatDecimal(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_IRISU, vIdx),3)) %>
	</td>
	<%'受注予定数量 %>
	<td class="cell_field cell_right fontBold" nowrap>
		<% = cfHtmlEncode(afFormatDecimal(xJuchuAmount,xDec)) %>
	</td>
	<%'発注単位 %>
	<td class="cell_field cell_left" nowrap>
		<% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_HACCHU_TANNI, vIdx)) %>
	</td>
	<%If apintKaiPageHaisouPattern = 1 Then %>
	    <%'配送パターン %>
	    <td class="cell_field cell_left" nowrap>
		    <% = cfHtmlEncode(aparrRecordTbl(P_CON_IDX_MEISAI_TANNI_HAISOUPATTERN_NAME, vIdx)) %>
	    </td>
	<%End If %>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
'************************************************************************
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% = apintResultCode %>" />
<%	
End Sub

'******
'*----- 変換系の関数群（DBアクセスなし）
'******
Function afFormatDate_YYYYMMDD(ByVal vstrDate)
'************************************************************************
'*  関数名      : Function afFormatDate_YYYYMMDD()
'*  機能概要    : 日付のフォーマットを行う
'*  引数        : ByVal vstrDate : 対象日付(IN)
'*  戻り値      : "YYYY年MM月DD日(W)"の形式での日付
'*  備考        : もしも日付が空白だったら空白を返す
'*  更新履歴    : Rev 14.9.4　新規作成 by森川
'************************************************************************
    Dim xDate
    Dim xTemp
    xDate = cfNullToDefault(vstrDate,"9999/99/99")
    If xDate = "9999/99/99" Then
        afFormatDate_YYYYMMDD = ""
    Else
        xTemp = left(xDate,4) & "年" & mid(xDate,6,2) & "月" & right(xDate,2) & "日("
        xTemp = xTemp & WeekDayName(Weekday(xDate), True) & ")"
        afFormatDate_YYYYMMDD = xTemp
    End If
End Function

Function afGetJuchuKakuteiLbl(ByVal vintJuchuKakuteiKubun)
'************************************************************************
'*  関数名      : Function afGetJuchuKakuteiLbl()
'*  機能概要    : 受注確定状況のラベルを返却する
'*  引数        : ByVal vintJuchuKakuteiKubun : 受注確定状況(IN)
'*  戻り値      : 受注確定状況のラベル
'*  備考        : 
'*  更新履歴　  : Rev 14.9.4 新規作成 by 森川
'************************************************************************
	Select Case vintJuchuKakuteiKubun
	Case P_CON_JUCHU_KAKUTEI_KUBUN_ONLY_MIKAKUTEI
		afGetJuchuKakuteiLbl = "発注締前の未確定分のみ"
	Case P_CON_JUCHU_KAKUTEI_KUBUN_BOTH_KAKUTEI_AND_MIKAKUTEI
		afGetJuchuKakuteiLbl = "受注確定分および発注締前の未確定分"
	End Select
End Function

Function afGetShukeiTanniLbl(ByVal vintShukeiTanni)
'************************************************************************
'*  関数名      : Function afGetShukeiTanniLbl()
'*  機能概要    : 集計単位のラベルを返却する
'*  引数        : ByVal vintShukeiTanni : 集計単位(IN)
'*  戻り値      : 集計単位のラベル
'*  備考        : 
'*  更新履歴　  : Rev 14.9.4 新規作成 by 森川
'************************************************************************
	Select Case vintShukeiTanni
	Case P_CON_SHUKEI_TANNI_KIKAN
		afGetShukeiTanniLbl = "期間集計"
	Case P_CON_SHUKEI_TANNI_NOUHINBI
		afGetShukeiTanniLbl = apstrNouhinbiLbl & "単位"
	End Select
End Function

Function afGetOutputMethodLbl(ByVal vintOutputMethod)
'************************************************************************
'*  関数名      : Function afGetOutputMethodLbl()
'*  機能概要    : 出力方法のラベルを返却する
'*  引数        : ByVal vintOutputMethod : 出力方法(IN)
'*  戻り値      : 出力方法のラベル
'*  備考        : 
'*  更新履歴　  : Rev 14.9.4 新規作成 by 森川
'************************************************************************
	Select Case vintOutputMethod
	Case P_CON_OUTPUT_METHOD_SHOKUZAI_EACH_TENPO
		afGetOutputMethodLbl = "食材別に納品先店舗毎の受注数量を出力"
	Case P_CON_OUTPUT_METHOD_TENPO_EACH_SHOKUZAI
		afGetOutputMethodLbl = "納品先店舗別に食材毎の受注数量を出力"
	Case P_CON_OUTPUT_METHOD_EACH_SHOKUZAI
		afGetOutputMethodLbl = "納品先に関わらず食材毎の受注数量を出力"
	End Select
End Function

Function afGetOutputOrderLbl(ByVal vintOutputOrder)
'************************************************************************
'*  関数名      : Function afGetOutputOrderLbl()
'*  機能概要    : 出力順のラベルを返却する
'*  引数        : ByVal vintOutputMethod : 出力順(IN)
'*  戻り値      : 出力順のラベル
'*  備考        : 
'*  更新履歴　  : Rev 14.9.4 新規作成 by 森川
'************************************************************************
	If apintShukeiTanni = P_CON_SHUKEI_TANNI_KIKAN Or apintOutputMethod = P_CON_OUTPUT_METHOD_EACH_SHOKUZAI Then
	    afGetOutputOrderLbl = ""
	Else
	    Select Case vintOutputOrder
	    Case P_CON_OUTPUT_ORDER_NOUHINBI_SHOKUZAI_TENPO
		    afGetOutputOrderLbl = apstrNouhinbiLbl & "、店舗、食材"
	    Case P_CON_OUTPUT_ORDER_SHOKUZAI_TENPO_NOUHINBI
		    afGetOutputOrderLbl = "食材、店舗、" & apstrNouhinbiLbl
	    Case P_CON_OUTPUT_ORDER_NOUHINBI_TENPO_SHOKUZAI
		    afGetOutputOrderLbl = apstrNouhinbiLbl & "、店舗、食材"
	    Case P_CON_OUTPUT_ORDER_TENPO_NOUHINBI_SHOKUZAI
		    afGetOutputOrderLbl = "店舗、" & apstrNouhinbiLbl & "、食材"
	    Case P_CON_OUTPUT_ORDER_TENPO_SHOKUZAI_NOUHINBI
		    afGetOutputOrderLbl = "店舗、食材、" & apstrNouhinbiLbl
		Case Else
		    afGetOutputOrderLbl = ""
	    End Select
	End If
End Function

Function afGetDisplayTanniLbl(ByVal vintDisplayTanni)
'************************************************************************
'*  関数名      : Function afGetDisplayTanniLbl()
'*  機能概要    : 食材表示単位のラベルを返却する
'*  引数        : ByVal vintShukeiTanni : 食材表示単位(IN)
'*  戻り値      : 食材表示単位のラベル
'*  備考        : 
'*  更新履歴　  : Rev 14.9.4 新規作成 by 森川
'************************************************************************
	Select Case vintDisplayTanni
	Case P_CON_DISPLAY_TANNI_TANKA
		afGetDisplayTanniLbl = "単価単位"
	Case P_CON_DISPLAY_TANNI_HACCHU
		afGetDisplayTanniLbl = "発注単位"
	End Select
End Function

Function afFormatDecimal(ByVal vcurValue, ByVal vintDec)
'************************************************************************
'*  関数名      : Function afFormatDecimal()
'*  機能概要    : 小数桁数指定のフォーマット処理
'*  引数        : ByVal vcurValue : 値
'*              : ByVal vintDec  : 小数部桁数
'*  戻り値      : 率のフォーマット済み文字列
'*  備考        : 
'*  更新履歴　  : Rev 14.9.4 新規作成 by 森川
'************************************************************************
	afFormatDecimal = FormatNumber(vcurValue, vintDec, -1, 0, -1)
End Function
%>
