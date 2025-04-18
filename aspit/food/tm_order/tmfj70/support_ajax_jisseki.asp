<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'<!--#INCLUDE FILE="../tmfj70/support_html.asp"-->
'<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmfj70/const.asp"-->

<!--#INCLUDE FILE="../tmfj70/support_vbs.asp"-->

<!--#INCLUDE FILE="../../common_t/vbs_sql_shokuzai.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->			<% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->	<% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->

<%
'************************************************************************
'*  ファイル名  : support_ajax_redisplay.asp
'*  機能概要    : パターン設定画面の再表示ajax処理
'*  備考        : tmfi50をもとに新規作成 (tmfj70が標準。tmfi50はアメイズ専用)
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'*              : Rev 23.2.28  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'*              : Rev 25.4.11  V2A9-1105 スマートフォン・タブレット端末のAndroid14対応（s-1366 by メーダーヴィ
'************************************************************************
	'■変数宣言
	Dim apintResultCode				'結果コード
	Dim apstrWorkCreateDate			'ワーク作成日時
	Dim apstrUpdateDate				'更新日付
	Dim aplngDataCount				'データ件数
	Dim aplngRecordCnt				'表示レコード件数
	Dim aparrRecordTbl()			'表示レコード配列
	Dim apintCurrentPage			'現在ページ
	Dim apstrSourceId				'イベント起動元ID
	Dim apRequestDataMap
	Dim apMaxPage			        '総ページ数


    Dim apstrKitenDay
    
    '画面項目
    'STEP4  
	Dim apstrShiiresakiCd			'仕入先CD
	Dim aplngSelTenpoCd_Settei		'店舗選択(設定対象店舗)⇒表示順
	Dim aplngSelTenpoCd_Jisseki 	'店舗選択(実績元店舗)⇒表示順
    Dim apTenpoMeisho_JissekiSettei  '設定店舗名
    Dim apTenpoMeisho_JissekiMoto    '実績元店舗名
	Dim apstrSelHacchuBunrui	    '発注分類選択
	Dim aplngSelDaiBunrui		    '大分類選択	
	
	Dim apstrCodeFrom		        '食材コード(From)
	Dim apstrCodeTo		            '食材コード(To)
	Dim apstrCode                   '食材コード(複数指定)
	Dim apintCodeMethod	            'コード(指定条件)
	Dim apstrName			        '食材名称
	Dim apintShien_Misettei	        '発注支援方式(未設定)チェックボックス
	Dim apintShien_Kotei	        '発注支援方式(定量(固定))チェックボックス
	Dim apintShien_Rendo	        '発注支援方式(定量(売上連動))チェックボックス
	Dim apintShien_Yosoku	        '発注支援方式(使用量予測)チェックボックス
	Dim apintShien_Taishogai	    '発注支援方式(対象外)チェックボックス

    'STEP2 
    Dim apTenpoCd_Settei            '設定対象店舗⇒店舗CD
    
    'STEP3 
    Dim apTenpoCd_Jisseki           '実績元店舗⇒店舗CD
    Dim apstrTenpoNm_Jisseki        '店舗名称(実績元店舗)
    
    Dim apintAnzenchi               '安全値
    Dim apintAnzenKbn               '安全区分(0:日 1:％)
    
    Dim apintUriageNissu            '売上日数
    Dim aplngUriageKingaku          '売上金額
    Dim apKikanNissu                '対象期間日数

    Dim apKijunNissu                '基準日数
    Dim apKijunUriageKingaku        '基準売上金額

    'STEP5 
	Dim apintShienKubun_Shiborikomi	'発注支援方式(明細絞込み条件)
	Dim apintSetteiSa	            '現在設定値(明細絞込み条件)
	
	Dim apintShienKubun_Ikkatsu	    '発注支援方式(一括設定用)

    Dim apdateDateFrom              '対象期間FROM
    Dim apdateDateTo                '対象期間TO
    	
	'POSTされた値を取得
	Set apRequestDataMap = New RequestDataMap
	
	apstrLogName			= apRequestDataMap.GetStr("strLogName")
	apintShoriMode			= apRequestDataMap.GetInt("intShoriMode", 0)
	apstrKitenDay           = apRequestDataMap.GetStr("idSelect_Common_KitenDay")
	
    apintResultCode             = G_CON_RESULT_CODE_SUCCESSFUL	
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
    apintDisplayCount_Support	= apRequestDataMap.GetInt("intDisplayCount", P_CON_MAX_COUNT_DEFAULT)
    apstrWorkCreateDate			= apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    apintCurrentPage			= apRequestDataMap.GetInt("intCurrentPage", 1)

   '設定店舗CD
    If( apstrWkComType <> CON_TENPO )Then
	    aplngSelTenpoCd_Settei      = apRequestDataMap.GetLng("idTenpoSelector_JissekiSettei", 0)
	    apTenpoCd_Settei            = cfGetTenpoCd_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, aplngLogonKigyoCd, aplngSelTenpoCd_Settei, apblnConst_DebugMode)  
	Else
		aplngSelTenpoCd_Settei		= cfTryCLng(Trim(Session("wk_BrcCd")), 0)
		apTenpoCd_Settei			= cfTryCLng(Trim(Session("wk_BrcCd")), 0)
	End If
	
    '実績元・設定店舗の店舗CD,店舗名
    If( apstrWkComType <> CON_TENPO )Then
	    aplngSelTenpoCd_Jisseki		= apRequestDataMap.GetLng("idTenpoSelector_JissekiMoto", 0)
	    apTenpoCd_Jisseki           = cfGetTenpoCd_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, aplngLogonKigyoCd, aplngSelTenpoCd_Jisseki, apblnConst_DebugMode)
	Else
		aplngSelTenpoCd_Jisseki		= cfTryCLng(Trim(Session("wk_BrcCd")), 0)
		apTenpoCd_Jisseki			= cfTryCLng(Trim(Session("wk_BrcCd")), 0)
	End If

    apstrSourceId				= apRequestDataMap.GetStr("strSourceId")	
    apKijunNissu				= apRequestDataMap.GetLng("idKijunNissu", 0)

    apintAnzenchi				= apRequestDataMap.GetInt("idAnzenchi", 0)
    apintAnzenKbn				= apRequestDataMap.GetLng("idAnzenKbn", 0)
    
    apintShienKubun_Ikkatsu		= apRequestDataMap.GetInt("intShienKubun_Ikkatsu", P_CON_SHIEN_KUBUN_SENTAKUNASHI)
	apintUriageNissu			= apRequestDataMap.GetInt("idUriageNissu", 0)
	
    apdateDateFrom		        = apRequestDataMap.GetStr("dateDateFrom")
    apdateDateTo		        = apRequestDataMap.GetStr("dateDateTo")
    aplngUriageKingaku		    = apRequestDataMap.GetLng("idUriageKingaku", 0)
    apKikanNissu			    = apRequestDataMap.GetLng("idKikanNissu", 0)
    apKijunUriageKingaku        = apRequestDataMap.GetLng("idKijunUriageKingaku", 0)
	
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Select Case apintShoriMode
	'◆実績元情報確定処理
	Case P_CON_JISSEKI_MODE_JISSEKI_KAKUTEI 
   
        '対象期間の棚卸日チェック
        If afCheck_TaishoKikan() Then
 	        '設定店舗の安全値を更新
	        Call asUpdate_AnzenData()           
        End If

	
	'◆設定店舗変更処理
	Case P_CON_JISSEKI_MODE_SETTEITENPO 
    
	    '設定店舗の安全データを取得・表示
	     Call afGet_AnzenData()
	     
	    
	'◆実績店舗変更処理
	Case P_CON_JISSEKI_MODE_JISSEKITENPO
	    
	    '実績元店舗の棚卸日を取得・表示
	    Call afGet_TanaoroshiData()	
	
	'◆食材絞込み条件確定処理
	Case P_CON_JISSEKI_MODE_JOKENKAKUTEI
	
	    'STEP4
	    apintDisplayCount_Support	= apRequestDataMap.GetInt("intDisplayCount", P_CON_MAX_COUNT_DEFAULT)
	    apstrShiiresakiCd			= apRequestDataMap.GetLng("idShiiresakiSelector", 0)
	    apstrSelHacchuBunrui		= apRequestDataMap.GetStr("idHacchuBunruiSelector")
	    aplngSelDaiBunrui			= apRequestDataMap.GetLng("idDaiBunruiSelector", 0)

		apstrCodeFrom		        = apRequestDataMap.GetStrNullToDefault("hidCodeFrom",apRequestDataMap.GetStr("strCodeFrom"))
		apstrCodeTo		            = apRequestDataMap.GetStrNullToDefault("hidCodeTo" ,apRequestDataMap.GetStr("strCodeTo"))
		apstrCode		            = apRequestDataMap.GetStr("strCode")
	    apintCodeMethod	            = apRequestDataMap.GetInt("intShiteiMethod", G_CON_SHITEI_METHOD_VALUE)
	    apstrName			        = apRequestDataMap.GetStr("strShokuzaiMeisho")

	    apintShien_Misettei	        = apRequestDataMap.GetInt("chkMisettei", 0)
	    apintShien_Kotei	        = apRequestDataMap.GetInt("chkKotei", 0)
	    apintShien_Rendo	        = apRequestDataMap.GetInt("chkRendo", 0)
	    apintShien_Yosoku	        = apRequestDataMap.GetInt("chkYosoku", 0)
	    apintShien_Taishogai	    = apRequestDataMap.GetInt("chkTaishogai", 0)

	    Call asMain_MeisaiSearch()
	

	'◆再計算
	Case P_CON_JISSEKI_MODE_SAIKEISAN
       
	    Call asMain_Meisai_Ikkatsu()
	    
	'◆明細絞込み実行
	Case P_CON_JISSEKI_MODE_SHIBORIKOMIJIKKO
        
	    apintShienKubun_Shiborikomi	= apRequestDataMap.GetInt("intShienKubun_Shiborikomi", 9)
	    apintSetteiSa			    = apRequestDataMap.GetInt("intchkSetteiSa", 0)
	 
	    Call asMain_MeisaiSearch_Shiborikomi()
	    
	
	'◆明細絞込み解除処理
	Case P_CON_JISSEKI_MODE_SHIBORIKOMIKAIJO

	    Call asMain_MeisaiSearch_Shiborikomi()

	'◆一括設定,一括反映
	Case P_CON_JISSEKI_MODE_IKKATSUSETTEI,P_CON_JISSEKI_MODE_IKKATSUHANEI

	    Call asMain_Meisai_Ikkatsu()
	
	Case Else
	    '処理なし
	    
	End select
	
		
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------	
    Select Case apintResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
    
        Response.Clear()
        Response.ContentType = "text/html"
        Response.Charset = "Shift_JIS"    
    
	    Select Case apintShoriMode
	    '◆設定店舗変更処理
	    Case P_CON_JISSEKI_MODE_SETTEITENPO 
	
    	    Call asCreateHtml_AnzenData()
    	
	
	    '◆実績店舗変更処理
	    Case P_CON_JISSEKI_MODE_JISSEKITENPO
	    
    	    call asCreateHtml_TaishoKikan()
    	
    	
	    '◆食材絞込み条件確定処理
	    Case P_CON_JISSEKI_MODE_JOKENKAKUTEI
	    
            If apstrSourceId = "" Then
                Call asCreateHtml_MeisaiSearch()
            Else
                Call asCreateHtml_PageMeisai()
            End If	    
	    
	    '◆再計算,一括設定,一括反映,明細絞込み実行,明細絞込み解除処理
	    Case P_CON_JISSEKI_MODE_SAIKEISAN,P_CON_JISSEKI_MODE_IKKATSUSETTEI,P_CON_JISSEKI_MODE_IKKATSUHANEI,P_CON_JISSEKI_MODE_SHIBORIKOMIJIKKO,P_CON_JISSEKI_MODE_SHIBORIKOMIKAIJO
	    
	        Call asCreateHtml_PageMeisai()

        End Select
 
    Case P_CON_RESULT_CODE_NO_DATA_MEISAISHIBORIKOMI
    '明細絞込み該当データなしの場合（明細のヘッダーのみ表示する）
        Call asCreateHtml_PageMeisai()
        
    Case P_CON_RESULT_CODE_NO_DATA_TAISHOKIKAN_FROM,P_CON_RESULT_CODE_NO_DATA_TAISHOKIKAN_TO
    '棚卸日チェックエラー
	    Response.Clear()
		Call asCreateHtml_TanaoroshiCheck_Error() 

    Case Else
	    Response.Clear()
		Call asCreateHtml_MeisaiSearch_Error()
    End Select
	
	Set apRequestDataMap = Nothing


Sub asMain_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asMain_MeisaiSearch()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************

    '実績元・設定店舗の店舗名
    If( apstrWkComType <> CON_TENPO )Then
	    apTenpoMeisho_JissekiSettei  = apRequestDataMap.GetStr("idTenpoMeisho_JissekiSettei")
	    apTenpoMeisho_JissekiMoto    = apRequestDataMap.GetStr("idTenpoMeisho_JissekiMoto")
	Else
        '店舗名称を取得
        If Not afGetTenpoMeisho_SetteiTenpoAndJissekiMotoTenpo() Then
            Exit Sub
        End If
	End If
	
    If apstrSourceId = "" Then
    
        '--------------------------------------------------------
        ' ワークテーブル内のデータ事前削除
        '--------------------------------------------------------
        If Not afDeleteWork_MeisaiSearch() Then
            Exit Sub
        End If
        
        '--------------------------------------------------------
        ' M_発注支援基本設定を取得
        '--------------------------------------------------------
        If Not afGetM_HattyuShienKihonSettei() Then
	        Exit Sub
        End If
        
        '--------------------------------------------------------
        ' 実績店舗のデータを取得（売上日数・対象期間日数・対象期間売上金額）
        '--------------------------------------------------------
        If Not afGetM_UriageData() Then
	        Exit Sub
        End If
	
        '--------------------------------------------------------
        ' 検索結果を全てワークテーブルに登録
        '--------------------------------------------------------
        If Not afInsertWork_MeisaiSearch() Then
            Exit Sub
        End If
        
        
        '--------------------------------------------------------
        ' 計算値を更新
        '--------------------------------------------------------
        If Not afUpdateWork_Keisanchi() Then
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

    '--------------------------------------------------------
    ' 明細表示用データを取得
    '--------------------------------------------------------
    If Not afGetWorkDataList() Then
        Exit Sub
    End If

    If apstrSourceId = "" And aplngDataCount = 0 Then
        apintResultCode = G_CON_RESULT_CODE_NO_DATA
    End If

    
End Sub

Sub asMain_MeisaiSearch_Shiborikomi()
'************************************************************************
'*  関数名      : Sub asMain_MeisaiSearch_Shiborikomi()
'*  機能概要    : 明細絞込み処理実行
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************

    '--------------------------------------------------------
    ' 画面の内容をワークテーブルに反映
    '--------------------------------------------------------
    If Not afUpdateWork_Input() Then
        Exit Sub
    End If
    
    '--------------------------------------------------------
    ' 画面指定に応じてワークテーブルの行番号を更新
    '--------------------------------------------------------
	Select Case apintShoriMode
	'◆明細絞込み実行
	Case P_CON_JISSEKI_MODE_SHIBORIKOMIJIKKO
	
        If Not afUpdateWork_RowNumber_Shiborikomi() Then
            Exit Sub
        End If	
	
	'◆明細絞込み解除
	Case P_CON_JISSEKI_MODE_SHIBORIKOMIKAIJO
	
        If Not afUpdateWork_RowNumber_Shiborikomi_Kaijo() Then
            Exit Sub
        End If		
	End select	    
    
    '--------------------------------------------------------
    ' 明細表示用データを取得
    '--------------------------------------------------------
    If Not afGetWorkDataList() Then
        Exit Sub
    End If

    If aplngDataCount = 0 Then
        apintResultCode = P_CON_RESULT_CODE_NO_DATA_MEISAISHIBORIKOMI
    End If

End Sub

Sub asMain_Meisai_Ikkatsu()
'************************************************************************
'*  関数名      : Sub asMain_Meisai_Ikkatsu()
'*  機能概要    : 一括設定
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************

    '--------------------------------------------------------
    ' 画面の内容をワークテーブルに反映
    '--------------------------------------------------------
    If Not afUpdateWork_Input() Then
         Exit Sub
    End If
    
    '--------------------------------------------------------
    ' 画面指定に応じてワークテーブルの項目を更新
    '--------------------------------------------------------
	Select Case apintShoriMode
	'◆一括設定
	Case P_CON_JISSEKI_MODE_IKKATSUSETTEI
        '--------------------------------------------------------
        ' 支援方式を更新
        '--------------------------------------------------------
        If Not afUpdateWork_ShienHoshiki() Then
            Exit Sub
        End If		
	
	'◆一括反映
	Case P_CON_JISSEKI_MODE_IKKATSUHANEI
        '--------------------------------------------------------
        ' 定量数を更新
        '--------------------------------------------------------
        If Not afUpdateWork_Teiryosu() Then
           Exit Sub
        End If
        
	'◆再計算
	Case P_CON_JISSEKI_MODE_SAIKEISAN

        '--------------------------------------------------------
        ' 計算値を更新
        '--------------------------------------------------------
        If Not afUpdateWork_Keisanchi() Then
            Exit Sub
        End If  

	End select	 	
    
    '--------------------------------------------------------
    ' 明細表示用データを取得
    '--------------------------------------------------------
    If Not afGetWorkDataList() Then
        Exit Sub
    End If

    If aplngDataCount = 0 Then
        apintResultCode = G_CON_RESULT_CODE_NO_DATA
    End If

End Sub

Function afDeleteWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afDeleteWork_MeisaiSearch
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afDeleteWork_MeisaiSearch = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "DELETE FROM [WM_食材管理設定2014] "
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	
	'DELETE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteWork_MeisaiSearch(support_ajax_jisseki.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afDeleteWork_MeisaiSearch = True
	
End Function


Function afInsertWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch
'*  機能概要    : 検索結果をワークテーブルに登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'*              : Rev 15.6.5 No.15_020 食材管理設定項目追加 対応 by 藤本
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xArray
	Dim xIdx
    Dim xWhere_Shien
    Dim xDateFromAdd				'対象期間FROM＋1日

    '共通SQL関数用
    Dim xObjArgument
	
	afInsertWork_MeisaiSearch = False
	
	Set xParameterList = New ParameterList
	
    '共通SQL関数用オブジェクト生成
    Set xObjArgument = New Argument_TenpoShiyoShokuzai	

    xObjArgument.Select_KigyoItem = True
    xObjArgument.Select_ShiiresakiItem = True
    xObjArgument.Select_BaikaItem = True
    
    xDateFromAdd = format(dateadd("d",1,apdateDateFrom),"yyyy/mm/dd")
	
	
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO [WM_食材管理設定2014] "
	xSql = xSql & "([SESSIONID]"
	xSql = xSql & ",[作成日時]"
	xSql = xSql & ",[企業CD]"
	xSql = xSql & ",[業態CD]"
	xSql = xSql & ",[店舗CD]"
	xSql = xSql & ",[部門CD]"
	xSql = xSql & ",[企業食材CD]"
	xSql = xSql & ",[企業食材名称]"
	xSql = xSql & ",[規格]"
	xSql = xSql & ",[発注支援計算方法]"
	xSql = xSql & ",[現在設定値]"
	xSql = xSql & ",[単価単位]"
	xSql = xSql & ",[発注入数]"
	xSql = xSql & ",[発注単位]"
	xSql = xSql & ",[実使用量]"
	xSql = xSql & ",[計算値]"
	xSql = xSql & ",[明細ﾌﾗｸﾞ]"
	xSql = xSql & ",[発注定量]"
	xSql = xSql & ",[発注点数量ﾊﾟﾀｰﾝCD]"
	xSql = xSql & ",[発注点数量ﾊﾟﾀｰﾝ名称]"
	xSql = xSql & ",[発注点]"
	xSql = xSql & ",[適正在庫数]"
	xSql = xSql & ",[発注定量_単価単位]"
	xSql = xSql & ",[行番号]"
	xSql = xSql & ",[行番号_全行]"
    xSql = xSql & ",[単価] "
	xSql = xSql & ") "
	xSql = xSql & "SELECT"
	xSql = xSql & " ? AS [SESSIONID]"
	xSql = xSql & ",? AS [作成日時]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
    
    xSql = xSql & ",[WK_食材一覧].[企業CD]"
	xSql = xSql & ",0 AS [業態CD]"
	xSql = xSql & ",[WK_食材一覧].[店舗CD]"
	xSql = xSql & ",0 AS [部門CD]"
	xSql = xSql & ",[WK_食材一覧].[企業食材CD]"
	xSql = xSql & ",[WK_食材一覧].[企業食材名称]"
	xSql = xSql & ",[WK_食材一覧].[規格]"
	
	xSql = xSql & ",ISNULL(M_食材管理設定.発注支援計算方法,9)"
	xSql = xSql & ",ISNULL(M_食材管理設定.発注定量_単価単位,0)"
  
	xSql = xSql & ",TEMP_単価単位.単位名称 AS 単価単位名称"
	xSql = xSql & ",[WK_食材一覧].[発注入数]"
	xSql = xSql & ",TEMP_発注単位.単位名称 AS 発注単位名称"
	
	'実使用量
    xSql = xSql & ",  (ISNULL(TMP_前回棚卸.棚卸数,0) "
    xSql = xSql & " + ISNULL(TMP_仕入数量.仕入数量,0) "
    xSql = xSql & " + ISNULL(TMP_振替入庫.振替数量,0) "
    xSql = xSql & " - ISNULL(TMP_振替出庫.振替数量,0)"
    xSql = xSql & " - ISNULL(TMP_今回棚卸.棚卸数,0)) "
    '計算値
	xSql = xSql & " ,0 "
    '明細ﾌﾗｸﾞ
	xSql = xSql & " ,CASE WHEN WK_食材一覧_実績元.企業食材CD IS NULL THEN 1 ELSE 0 END "
	
	xSql = xSql & ",ISNULL(M_食材管理設定.発注定量,0) "
	xSql = xSql & ",0 AS 発注点数量ﾊﾟﾀｰﾝCD "
	xSql = xSql & ",'' AS 発注点数量ﾊﾟﾀｰﾝ名称"
	xSql = xSql & ",0 AS 発注点"
	xSql = xSql & ",0 AS 適正在庫数"
	xSql = xSql & ",ISNULL(M_食材管理設定.発注定量_単価単位,0)"
	
	xSql = xSql & ",DENSE_RANK() OVER (ORDER BY [WK_食材一覧].企業CD , [WK_食材一覧].店舗CD , [WK_食材一覧].企業食材CD ) AS 行番号 "
	xSql = xSql & ",DENSE_RANK() OVER (ORDER BY [WK_食材一覧].企業CD , [WK_食材一覧].店舗CD , [WK_食材一覧].企業食材CD ) AS 行番号_全行 "

    xSql = xSql & afGetSqlShokuzaiTanka(P_CON_RDO_SETTEITANNI_TENPO)
	
	xSql = xSql & " FROM ( " & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument) & ") AS WK_食材一覧"
    xSql = xSql & "    LEFT JOIN M_企業食材 "
    xSql = xSql & "        ON WK_食材一覧.企業CD     = M_企業食材.企業CD "
    xSql = xSql & "       AND WK_食材一覧.企業食材CD = M_企業食材.企業食材CD "
    xSql = xSql & "    LEFT JOIN M_単位 AS TEMP_単価単位 "
    xSql = xSql & "        ON WK_食材一覧.単価単位 = TEMP_単価単位.単位CD "
    xSql = xSql & "    LEFT JOIN M_単位 AS TEMP_発注単位 "
    xSql = xSql & "        ON WK_食材一覧.発注単位 = TEMP_発注単位.単位CD "
	xSql = xSql & "    LEFT JOIN M_食材管理設定"
	xSql = xSql & "        ON WK_食材一覧.企業CD = M_食材管理設定.企業CD"
	xSql = xSql & "        AND WK_食材一覧.店舗CD = M_食材管理設定.店舗CD"
	xSql = xSql & "        AND WK_食材一覧.企業食材CD = M_食材管理設定.企業食材CD"
	xSql = xSql & "        AND M_食材管理設定.業態CD = 0"
	xSql = xSql & "        AND M_食材管理設定.部門CD = 0"
	xSql = xSql & "        AND M_食材管理設定.発注点数量ﾊﾟﾀｰﾝCD = 0"

    xSql = xSql & " LEFT JOIN ( "
    xSql = xSql & "       SELECT 企業CD, 企業食材CD "
	xSql = xSql & "       FROM (" & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument) & ") AS WK_食材一覧 "
	xSql = xSql & "       WHERE [WK_食材一覧].[企業CD] = ? "
	xSql = xSql & "       AND   [WK_食材一覧].[店舗CD] = ? "
	xSql = xSql & "       AND   [WK_食材一覧].[開始日] <= ? "
	xSql = xSql & "       AND   [WK_食材一覧].[終了日] > ? "
	xSql = xSql & "       AND   [WK_食材一覧].[取扱開始日] <= ? "
	xSql = xSql & "       AND   [WK_食材一覧].[取扱終了日] > ? "
    xSql = xSql & "      ) AS WK_食材一覧_実績元 "
    xSql = xSql & " ON  [WK_食材一覧].[企業CD] =  [WK_食材一覧_実績元].[企業CD] "
    xSql = xSql & " AND [WK_食材一覧].[企業食材CD] =  [WK_食材一覧_実績元].[企業食材CD] "
	
	
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	            '企業CD
    Call xParameterList.AddNumeric(apTenpoCd_Jisseki, 4, 0)	            '設定店舗CD
	Call xParameterList.AddVarchar(left(apstrWorkCreateDate,10), 10)    '開始日
	Call xParameterList.AddVarchar(left(apstrWorkCreateDate,10), 10)   	'終了日
	Call xParameterList.AddVarchar(left(apstrWorkCreateDate,10), 10)    '取扱開始日
	Call xParameterList.AddVarchar(left(apstrWorkCreateDate,10), 10)   	'取扱終了日

    '--前回棚卸
    xSql = xSql & " LEFT JOIN ( "
    xSql = xSql & "        SELECT "
    xSql = xSql & "            企業CD, "
    xSql = xSql & "            企業食材CD, "
    xSql = xSql & "            SUM (棚卸数) AS 棚卸数 "
    xSql = xSql & "        FROM G_棚卸F WITH (NOLOCK) "
    xSql = xSql & "        WHERE "
    xSql = xSql & "            企業CD = ? "
    xSql = xSql & "        AND 店舗CD = ? "
    xSql = xSql & "        AND 年月日 = ? "
    xSql = xSql & "        GROUP BY "
    xSql = xSql & "            企業CD, "
    xSql = xSql & "            企業食材CD "
    xSql = xSql & "    ) TMP_前回棚卸 "
    xSql = xSql & " ON  WK_食材一覧.企業CD = TMP_前回棚卸.企業CD "
    xSql = xSql & " AND WK_食材一覧.企業食材CD = TMP_前回棚卸.企業食材CD "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	        '企業CD
    Call xParameterList.AddNumeric(apTenpoCd_Jisseki, 4, 0)	        '実績元店舗CD
	Call xParameterList.AddVarchar(apdateDateFrom, 10)              '対象期間FROM（前回棚卸日）


    '--		今回棚卸							
    xSql = xSql & " LEFT JOIN ( "
    xSql = xSql & "        SELECT "
    xSql = xSql & "            企業CD, "
    xSql = xSql & "            企業食材CD, "
    xSql = xSql & "            SUM (棚卸数) AS 棚卸数 "
    xSql = xSql & "        FROM G_棚卸F WITH (NOLOCK) "
    xSql = xSql & "        WHERE "
    xSql = xSql & "            企業CD = ? "
    xSql = xSql & "        AND 店舗CD = ? "
    xSql = xSql & "        AND 年月日 = ? "
    xSql = xSql & "        GROUP BY "
    xSql = xSql & "            企業CD, "
    xSql = xSql & "            企業食材CD "
    xSql = xSql & "    ) TMP_今回棚卸 "
    xSql = xSql & " ON  WK_食材一覧.企業CD = TMP_今回棚卸.企業CD "
    xSql = xSql & " AND WK_食材一覧.企業食材CD = TMP_今回棚卸.企業食材CD "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	        '企業CD
    Call xParameterList.AddNumeric(apTenpoCd_Jisseki, 4, 0)	        '実績元店舗CD
	Call xParameterList.AddVarchar(apdateDateTo, 10)                '対象期間TO（今回棚卸日）

     '--仕入数量
    xSql = xSql & " LEFT JOIN ( "
    xSql = xSql & "        SELECT "
    xSql = xSql & "            SH.企業CD, "
    xSql = xSql & "            SM.企業食材CD, "
    xSql = xSql & "            SUM (CASE WHEN SH.伝票区分 <> 1 THEN SM.仕入数量 ELSE - 1 * SM.仕入数量 END) AS 仕入数量 "
    xSql = xSql & "        FROM S_仕入伝票HF AS SH WITH (NOLOCK) "
    xSql = xSql & "           LEFT JOIN S_仕入伝票MF AS SM WITH (NOLOCK) "
    xSql = xSql & "                  ON SM.企業CD = SH.企業CD "
    xSql = xSql & "                 AND SM.企業伝票番号 = SH.企業伝票番号 "
    xSql = xSql & "        WHERE "
    xSql = xSql & "            SH.企業CD = ? "
    xSql = xSql & "        AND SH.店舗CD = ? "
    xSql = xSql & "        AND SH.精算仕入日 BETWEEN ? AND ? "
    xSql = xSql & "        GROUP BY "
    xSql = xSql & "            SH.企業CD, "
    xSql = xSql & "            SM.企業食材CD "
    xSql = xSql & "    ) TMP_仕入数量 "
    xSql = xSql & " ON  WK_食材一覧.企業CD = TMP_仕入数量.企業CD "
    xSql = xSql & " AND WK_食材一覧.企業食材CD = TMP_仕入数量.企業食材CD "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	        '企業CD
    Call xParameterList.AddNumeric(apTenpoCd_Jisseki, 4, 0)	        '実績元店舗CD
	Call xParameterList.AddVarchar(xDateFromAdd, 10)                '対象期間FROM + 1日（前回棚卸日＋ 1日）
 	Call xParameterList.AddVarchar(apdateDateTo, 10)                '対象期間TO（今回棚卸日）
  
    
    ' --TMP_振替入庫
    xSql = xSql & "LEFT JOIN ( "
    xSql = xSql & "        SELECT "
    xSql = xSql & "            企業CD, "
    xSql = xSql & "            企業食材CD, "
    xSql = xSql & "            SUM (振替数量) AS 振替数量 "
    xSql = xSql & "        FROM G_振替F WITH (NOLOCK) "
    xSql = xSql & "        WHERE "
    xSql = xSql & "            企業CD = ? "
    xSql = xSql & "        AND 振替先店舗CD = ? "
    xSql = xSql & "        AND 振替日 BETWEEN ? AND ? "
    xSql = xSql & "        GROUP BY "
    xSql = xSql & "            企業CD, "
    xSql = xSql & "            企業食材CD "
    xSql = xSql & "     ) TMP_振替入庫 "
    xSql = xSql & "ON  WK_食材一覧.企業CD = TMP_振替入庫.企業CD "
    xSql = xSql & "AND WK_食材一覧.企業食材CD = TMP_振替入庫.企業食材CD  "    
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	        '企業CD
    Call xParameterList.AddNumeric(apTenpoCd_Jisseki, 4, 0)	        '実績元店舗CD
	Call xParameterList.AddVarchar(xDateFromAdd, 10)                '対象期間FROM + 1日（前回棚卸日＋ 1日）
 	Call xParameterList.AddVarchar(apdateDateTo, 10)                '対象期間TO（今回棚卸日）
    
    '--TMP_振替出庫
    xSql = xSql & "LEFT JOIN ( "
    xSql = xSql & "        SELECT "
    xSql = xSql & "            企業CD, "
    xSql = xSql & "            企業食材CD, "
    xSql = xSql & "            SUM (振替数量) AS 振替数量 "
    xSql = xSql & "        FROM G_振替F WITH (NOLOCK) "
    xSql = xSql & "        WHERE "
    xSql = xSql & "            企業CD = ? "
    xSql = xSql & "        AND 振替元店舗CD = ? "
    xSql = xSql & "        AND 振替日 BETWEEN ? AND ? "
    xSql = xSql & "        GROUP BY "
    xSql = xSql & "            企業CD, "
    xSql = xSql & "            企業食材CD "
    xSql = xSql & "    ) TMP_振替出庫 "
    xSql = xSql & "ON  WK_食材一覧.企業CD = TMP_振替出庫.企業CD "
    xSql = xSql & "AND WK_食材一覧.企業食材CD = TMP_振替出庫.企業食材CD   " 
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	        '企業CD
    Call xParameterList.AddNumeric(apTenpoCd_Jisseki, 4, 0)	        '実績元店舗CD
	Call xParameterList.AddVarchar(xDateFromAdd, 10)                '対象期間FROM + 1日（前回棚卸日＋ 1日）
 	Call xParameterList.AddVarchar(apdateDateTo, 10)                '対象期間TO（今回棚卸日）    
    

    '発注分類CD(業態CD4桁+店舗CD4桁+発注分類CD4桁)
    If apstrSelHacchuBunrui <> "0" Then
        Dim xIntSelHacchuBunruiGyotaiCode   '選択した発注分類の業態CD
        Dim xIntSelHacchuBunruiTenpoCode    '選択した発注分類の店舗CD
        Dim xIntSelHacchuBunruiCode         '選択した発注分類の発注分類CD
        xIntSelHacchuBunruiGyotaiCode = Cint(Left(apstrSelHacchuBunrui,4))
        xIntSelHacchuBunruiTenpoCode = Cint(Mid(apstrSelHacchuBunrui,5,4))
        xIntSelHacchuBunruiCode = Cint(Right(apstrSelHacchuBunrui,4))

        If xIntSelHacchuBunruiTenpoCode <> 0 Then
            '発注分類(店舗発注分類)
            xSql = xSql & "    INNER JOIN M_ｵｰﾀﾞﾌﾞｯｸ "
            xSql = xSql & "        ON M_ｵｰﾀﾞﾌﾞｯｸ.企業CD = WK_食材一覧.企業CD "
            xSql = xSql & "        AND M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD = WK_食材一覧.店舗CD "
            xSql = xSql & "        AND M_ｵｰﾀﾞﾌﾞｯｸ.食材CD = WK_食材一覧.企業食材CD "
            xSql = xSql & "        AND M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = ? "
            Call xParameterList.AddNumeric(xIntSelHacchuBunruiCode, 4, 0)                      '発注分類CD
        ElseIf xIntSelHacchuBunruiGyotaiCode <> 0 Then
            '発注分類(業態発注分類)
            xSql = xSql & "    INNER JOIN M_業態ｵｰﾀﾞﾌﾞｯｸ  "
            xSql = xSql & "        ON M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD = WK_食材一覧.企業CD  "
            xSql = xSql & "        AND M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD = (  "
            xSql = xSql & "            SELECT "
            xSql = xSql & "                 M_店舗.業態CD  "
            xSql = xSql & "            FROM M_店舗  "
            xSql = xSql & "            WHERE "
            xSql = xSql & "                M_店舗.企業CD = WK_食材一覧.企業CD  "
            xSql = xSql & "                AND M_店舗.店舗CD = WK_食材一覧.店舗CD "
            xSql = xSql & "        )  "
            xSql = xSql & "        AND M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD = WK_食材一覧.企業食材CD  "
            xSql = xSql & "        AND M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = ? "
            Call xParameterList.AddNumeric(xIntSelHacchuBunruiCode, 4, 0)                      '発注分類CD
        End If
    End If

	xSql = xSql & "     WHERE [WK_食材一覧].[企業CD] = ? "
	xSql = xSql & "     AND   [WK_食材一覧].[店舗CD] = ? "
	xSql = xSql & "     AND   [WK_食材一覧].[開始日] <= ? "
	xSql = xSql & "     AND   [WK_食材一覧].[終了日] > ? "
	xSql = xSql & "     AND   [WK_食材一覧].[取扱開始日] <= ? "
	xSql = xSql & "     AND   [WK_食材一覧].[取扱終了日] > ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	            '企業CD
    Call xParameterList.AddNumeric(apTenpoCd_Settei, 4, 0)	            '設定店舗CD
	Call xParameterList.AddVarchar(left(apstrWorkCreateDate,10), 10)    '開始日
	Call xParameterList.AddVarchar(left(apstrWorkCreateDate,10), 10)   	'終了日
	Call xParameterList.AddVarchar(left(apstrWorkCreateDate,10), 10)    '取扱開始日
	Call xParameterList.AddVarchar(left(apstrWorkCreateDate,10), 10)   	'取扱終了日

    '仕入先CD
    If apstrShiiresakiCd <> 0 Then
        xSql = xSql & "    AND WK_食材一覧.仕入先CD = ? "
        Call xParameterList.AddNumeric(apstrShiiresakiCd, 8, 0)                                  '仕入先CD
    End If

    '大分類CD
    If aplngSelDaiBunrui <> 0 Then
        xSql = xSql & "    AND WK_食材一覧.大分類CD = ? "
        Call xParameterList.AddNumeric(aplngSelDaiBunrui, 4, 0)                                  '大分類CD
    End If

    '企業食材CD
    Select Case CInt(apintCodeMethod)
    Case G_CON_SHITEI_METHOD_VALUE  '値指定
        If apstrCodeFrom <> "" Then
            xSql = xSql & "    AND WK_食材一覧.企業食材CD = ? "
            Call xParameterList.AddVarchar(apstrCodeFrom,13)                        '企業食材CD_From
        End If
    Case G_CON_SHITEI_METHOD_MULTIPLE  '複数一致
        If apstrCode <> "" Then
            xArray = Split(apstrCode, vbLf)
            xSql = xSql & " AND WK_食材一覧.企業食材CD IN ("
            For xIdx = 0 To UBound(xArray)
                If xIdx > 0 Then
                    xSql = xSql & ", ?"
                Else
                    xSql = xSql & "?"
                End If
                Call xParameterList.AddVarchar(Trim(xArray(xIdx)), 13)    '企業食材CD
            Next
            xSql = xSql & ")"
        End If
    Case G_CON_SHITEI_METHOD_PREFIX_SEARCH    '前方一致
        If apstrCodeFrom <> "" Then
            xSql = xSql & " AND WK_食材一覧.企業食材CD LIKE ? "
            Call xParameterList.AddVarchar(apstrCodeFrom & "%", 13) '企業食材CD
        End If
    Case G_CON_SHITEI_METHOD_RANGE  '範囲指定
        If apstrCodeFrom <> "" And apstrCodeTo = "" Then
            'Fromのみ指定の場合
            xSql = xSql & "    AND WK_食材一覧.企業食材CD >= ? "
            Call xParameterList.AddVarchar(apstrCodeFrom ,13)                       '企業食材CD_From
        ElseIf apstrCodeFrom = "" And apstrCodeTo <> "" Then
            'Toのみ指定の場合
            xSql = xSql & "    AND WK_食材一覧.企業食材CD <= ? "
            Call xParameterList.AddVarchar(apstrCodeTo   ,13)                       '企業食材CD_To
        ElseIf apstrCodeFrom <> "" And apstrCodeTo <> "" Then
            'From,To指定の場合
            xSql = xSql & "    AND WK_食材一覧.企業食材CD BETWEEN ? AND ? "
            Call xParameterList.AddVarchar(apstrCodeFrom ,13)                       '企業食材CD_From
            Call xParameterList.AddVarchar(apstrCodeTo   ,13)                       '企業食材CD_To
        End If
    End Select

    '食材名称
    If apstrName <> "" Then
        xSql = xSql & "    AND (WK_食材一覧.企業食材名称 LIKE ? OR WK_食材一覧.企業食材ｶﾅ名称 LIKE ? ) "
        Call xParameterList.AddVarchar("%" & apstrName & "%", 52)                     '企業食材名称
        Call xParameterList.AddVarchar("%" & cfConvertToHanKana(apstrName) & "%", 52) '企業食材名称(ひらがな・カタカナを半角カタカナに変換)
    End If

    xWhere_Shien = ""
 
    '発注支援方式
    '＜未設定＞
    If apintShien_Misettei = 1 Then        
        xWhere_Shien = xWhere_Shien & " M_食材管理設定.発注支援計算方法 IS NULL "
    End If

    '＜定量(固定)＞
    If apintShien_Kotei = 1 Then
        If xWhere_Shien <> "" Then
            xWhere_Shien = xWhere_Shien & " OR "
        End If   
        xWhere_Shien = xWhere_Shien & " M_食材管理設定.発注支援計算方法 = " & P_CON_SHIEN_KUBUN_KOTEI
    End If
    
    '＜定量(売上連動)＞
    If apintShien_Rendo = 1 Then
        If xWhere_Shien <> "" Then
            xWhere_Shien = xWhere_Shien & " OR "
        End If   
        xWhere_Shien = xWhere_Shien & " M_食材管理設定.発注支援計算方法 = " & P_CON_SHIEN_KUBUN_RENDO
    End If    
    
    '＜使用量予測＞
    If apintShien_Yosoku = 1 Then
        If xWhere_Shien <> "" Then
            xWhere_Shien = xWhere_Shien & " OR "
        End If   
        xWhere_Shien = xWhere_Shien & " M_食材管理設定.発注支援計算方法 = " & P_CON_SHIEN_KUBUN_YOSOKU
    End If    
    
    '＜対象外＞
    If apintShien_Taishogai = 1 Then
        If xWhere_Shien <> "" Then
            xWhere_Shien = xWhere_Shien & " OR "
        End If   
        xWhere_Shien = xWhere_Shien & " M_食材管理設定.発注支援計算方法 = " & P_CON_SHIEN_KUBUN_TAISHOGAI
    End If 
      
    If xWhere_Shien <> "" Then
        xSql = xSql & " AND (" & xWhere_Shien & ")"
    End If        
        
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertWork_MeisaiSearch(support_ajax_jisseki.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
    Set xObjArgument = Nothing
 	
	afInsertWork_MeisaiSearch = True
	
End Function

Function afUpdateWork_Keisanchi()
'************************************************************************
'*  関数名      : Function afUpdateWork_Keisanchi
'*  機能概要    : 画面指定に応じて計算値を更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xUriageKingakuPerKijunNissu '基準日数あたりの売上金額
	
	afUpdateWork_Keisanchi = False
	
	'売上金額<>0 and 売上日数<>0の場合のみ更新処理を行う
	If (aplngUriageKingaku <> 0 and apintUriageNissu <> 0) Then
	
	    Set xParameterList = New ParameterList

	    'SQL文
	    xSql = ""
	    xSql = xSql & "UPDATE [WM_食材管理設定2014] SET"
    	
	    xSql = xSql & " [計算値] = "

        '計算値 = 実使用量(対象期間) ÷ 売上日数 × 基準日数 ×(基準売上金額÷基準日数あたりの対象期間売上金額) ÷ 発注入数
	    '安全区分:日⇒計算値 = 上記の計算値 ÷ 基準日数×(基準日数 + 安全日数)
	    '安全区分:率⇒計算値 = 上記の計算値 + (上記の計算値 × 安全率)

        '基準日数あたりの売上金額
        xUriageKingakuPerKijunNissu = Ccur(aplngUriageKingaku) / Cint(apintUriageNissu) * Cint(apKijunNissu)

        xSql = xSql & " ceiling([実使用量] / ? * ? * (? / ?) / 発注入数 "
        Call xParameterList.AddNumeric(apintUriageNissu, 2, 0)              '売上日数
        Call xParameterList.AddNumeric(apKijunNissu, 2, 0)                  '基準日数
        Call xParameterList.AddNumeric(apKijunUriageKingaku, 8, 0)          '基準売上金額
        Call xParameterList.AddNumeric(xUriageKingakuPerKijunNissu, 8, 0)   '基準日数あたりの売上金額

        If (apintAnzenKbn = 0) Then
        '日
            xSql = xSql & " / ? * (? + ?)) "
            Call xParameterList.AddNumeric(apKijunNissu, 2, 0)              '基準日数
            Call xParameterList.AddNumeric(apKijunNissu, 2, 0)              '基準日数
            Call xParameterList.AddNumeric(apintAnzenchi, 8, 0)             '安全日数
        Else
        '％
            xSql = xSql & " * ((100 + ?) / 100)) "
            Call xParameterList.AddNumeric(apintAnzenchi, 8, 0)             '安全率
        End If
        
	    xSql = xSql & " WHERE [SESSIONID] = ?"
	    xSql = xSql & " AND [作成日時] = ?"
	    Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
    	
    	
	    'UPDATE実行
	    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_Keisanchi(support_ajax_jisseki.asp)", apstrLogName, apblnConst_DebugMode) Then
		    apintResultCode = G_CON_RESULT_CODE_NG
		    Set xParameterList = Nothing
		    Exit Function
	    End If
    	
	    Set xParameterList = Nothing	
	
	End If

	
	afUpdateWork_Keisanchi = True
	
End Function

Function afUpdateWork_Input()
'************************************************************************
'*  関数名      : Function afUpdateWork_Input
'*  機能概要    : 画面の内容をワークテーブルに反映
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
	Dim xlngRecordCnt
	Dim xIdx
	
	afUpdateWork_Input = False
	
	xlngRecordCnt = apRequestDataMap.GetLng("lngRecordCnt", 0)
	Call csOutputLogDebug("afUpdateWork_Input(support_ajax_jisseki.asp)", err.Description & ":xlngRecordCnt=" & xlngRecordCnt, apblnConst_DebugMode)
	If xlngRecordCnt > 0 Then
		For xIdx = 0 To xlngRecordCnt - 1
			If Not afUpdateWork_Input_Sub(xIdx) Then
				Exit Function
			End If
		Next
	End If
	
	afUpdateWork_Input = True
	
End Function


Function afUpdateWork_Input_Sub(ByVal vIdx)
'************************************************************************
'*  関数名      : Function afUpdateWork_Input_Sub
'*  機能概要    : 画面の内容をワークテーブルに反映(レコード単位の処理)
'*  引数        : ByVal vIdx : 行INDEX
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
    Dim xstrShokuzaiCd
	Dim xlngTeiryo
    Dim xintKubun

	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateWork_Input_Sub = False

	xstrShokuzaiCd  = apRequestDataMap.GetStr("strShokuzaiCode_" & vIdx)
	xintKubun		= apRequestDataMap.GetInt("intShienKubun_" & vIdx, 0)
	xlngTeiryo		= apRequestDataMap.GetStr("txtTeiryo_" & vIdx)

	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [WM_食材管理設定2014] SET"

	xSql = xSql & "[発注支援計算方法] = ?"
	Call xParameterList.AddNumeric(xintKubun, 1, 0)	            '発注支援計算方法, numeric(1, 0)
    
    '対象外・使用量予測・選択なしの場合はNULLを更新
	If (xintKubun = P_CON_SHIEN_KUBUN_TAISHOGAI) or (xintKubun = P_CON_SHIEN_KUBUN_YOSOKU)  or (xintKubun = P_CON_SHIEN_KUBUN_SENTAKUNASHI) then
		xSql = xSql & ",[発注定量] = 0 "
        xSql = xSql & ",[発注定量_単価単位] = 0 "
	Else
	    If Not IsNull(xlngTeiryo) and (xlngTeiryo <> "") then
	        xSql = xSql & ",[発注定量_単価単位] = ?"
	        Call xParameterList.AddNumeric(xlngTeiryo, 7, 0)	        '発注定量, numeric(7, 0)
	    End if	
	End If   

	xSql = xSql & " WHERE [SESSIONID] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	xSql = xSql & " AND [企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD, numeric(8, 0)
	xSql = xSql & " AND [店舗CD] = ?"
	Call xParameterList.AddNumeric(apTenpoCd_Settei, 4, 0)		'店舗CD, numeric(4, 0)
	xSql = xSql & " AND [企業食材CD] = ?"
	Call xParameterList.AddVarchar(xstrShokuzaiCd, 13)		    '企業食材CD, varchar(13)
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_Input_Sub(support_ajax_jisseki.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afUpdateWork_Input_Sub = True
	
End Function


Function afUpdateWork_RowNumber_Shiborikomi()
'************************************************************************
'*  関数名      : Function afUpdateWork_RowNumber_Shiborikomi
'*  機能概要    : 画面指定に応じて行番号を更新(明細絞込み用)
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateWork_RowNumber_Shiborikomi = False
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [WM_食材管理設定2014] SET"
	xSql = xSql & " [行番号] = 0"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [企業CD] = ?"
	xSql = xSql & " AND [店舗CD] = ?"

	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	'企業CD, numeric(8, 0)
	Call xParameterList.AddNumeric(apTenpoCd_Settei, 4, 0)	'店舗CD, numeric(4, 0)
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_RowNumber_Shiborikomi(support_ajax_jisseki.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	xParameterList.Clear()
	
	
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [WM_食材管理設定2014] SET"
	xSql = xSql & " [行番号] = TMP.行番号"
	xSql = xSql & " FROM"
	xSql = xSql & "(SELECT"
	xSql = xSql & " [WM_食材管理設定2014].[SESSIONID]"
	xSql = xSql & ",[WM_食材管理設定2014].[作成日時]"
	xSql = xSql & ",[WM_食材管理設定2014].[企業CD]"
	xSql = xSql & ",[WM_食材管理設定2014].[店舗CD]"
	xSql = xSql & ",[WM_食材管理設定2014].[企業食材CD]"
	xSql = xSql & ",ROW_NUMBER() OVER "
	xSql = xSql & "(ORDER BY"
	xSql = xSql & " [WM_食材管理設定2014].[企業CD],[WM_食材管理設定2014].[店舗CD],[WM_食材管理設定2014].[企業食材CD]"
	xSql = xSql & ") AS 行番号"
	xSql = xSql & " FROM [WM_食材管理設定2014]"
	xSql = xSql & " WHERE [WM_食材管理設定2014].[SESSIONID] = ?"
	xSql = xSql & " AND [WM_食材管理設定2014].[作成日時] = ?"
	xSql = xSql & " AND [WM_食材管理設定2014].[企業CD] = ?"
	xSql = xSql & " AND [WM_食材管理設定2014].[店舗CD] = ?"
	
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	'企業CD, numeric(8, 0)
	Call xParameterList.AddNumeric(apTenpoCd_Settei, 4, 0)	'店舗CD, numeric(4, 0)
	
	
	'発注支援区分
    Select Case apintShienKubun_Shiborikomi
    Case P_CON_SHIEN_KUBUN_MISETTEI '未設定
        '未設定の場合、その抽出対象の中に、「対象外」も含む
 	    xSql = xSql & " AND ( [WM_食材管理設定2014].[発注支援計算方法] = " & P_CON_SHIEN_KUBUN_SENTAKUNASHI
 	    xSql = xSql & " OR [WM_食材管理設定2014].[発注支援計算方法] = " & P_CON_SHIEN_KUBUN_TAISHOGAI & ")"
   
    Case P_CON_SHIEN_KUBUN_KOTEI '定量(固定)
 	    xSql = xSql & " AND [WM_食材管理設定2014].[発注支援計算方法] = " & P_CON_SHIEN_KUBUN_KOTEI

    Case P_CON_SHIEN_KUBUN_RENDO '定量(売上連動)
  	    xSql = xSql & " AND [WM_食材管理設定2014].[発注支援計算方法] = " & P_CON_SHIEN_KUBUN_RENDO
   
    Case P_CON_SHIEN_KUBUN_TEIRYO '定量(固定)+定量(売上連動)
  	    xSql = xSql & " AND ( [WM_食材管理設定2014].[発注支援計算方法] = " & P_CON_SHIEN_KUBUN_RENDO
   	    xSql = xSql & " OR    [WM_食材管理設定2014].[発注支援計算方法] = " & P_CON_SHIEN_KUBUN_KOTEI & " ) "
    
    Case P_CON_SHIEN_KUBUN_YOSOKU '使用量予測
  	    xSql = xSql & " AND [WM_食材管理設定2014].[発注支援計算方法] = " & P_CON_SHIEN_KUBUN_YOSOKU
    
    Case P_CON_SHIEN_KUBUN_TAISHOGAI '対象外
   	    xSql = xSql & " AND [WM_食材管理設定2014].[発注支援計算方法] = " & P_CON_SHIEN_KUBUN_TAISHOGAI
	End Select
	
	'差分あり
	If (apintSetteiSa = 1) Then
	    xSql = xSql & " AND [WM_食材管理設定2014].[計算値] <> [WM_食材管理設定2014].[現在設定値]"
	End If
	
	xSql = xSql & " ) AS TMP"
	xSql = xSql & " WHERE TMP.[SESSIONID] = [WM_食材管理設定2014].[SESSIONID]"
	xSql = xSql & " AND TMP.[作成日時] = [WM_食材管理設定2014].[作成日時]"
	xSql = xSql & " AND TMP.[企業CD] = [WM_食材管理設定2014].[企業CD]"
	xSql = xSql & " AND TMP.[店舗CD] = [WM_食材管理設定2014].[店舗CD]"
	xSql = xSql & " AND TMP.[企業食材CD] = [WM_食材管理設定2014].[企業食材CD]"
	
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_RowNumber_Shiborikomi(support_ajax_jisseki.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afUpdateWork_RowNumber_Shiborikomi = True
	
End Function

Function afUpdateWork_RowNumber_Shiborikomi_Kaijo()
'************************************************************************
'*  関数名      : Function afUpdateWork_RowNumber_Shiborikomi_Kaijo
'*  機能概要    : 画面指定に応じて行番号を更新(明細絞込み解除用)
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateWork_RowNumber_Shiborikomi_Kaijo = False
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [WM_食材管理設定2014] SET"
	xSql = xSql & " [行番号] = [行番号_全行]"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [企業CD] = ?"
	xSql = xSql & " AND [店舗CD] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	'企業CD, numeric(8, 0)
	Call xParameterList.AddNumeric(apTenpoCd_Settei, 4, 0)	'店舗CD, numeric(4, 0)
	
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_RowNumber_Shiborikomi_Kaijo(support_ajax_jisseki.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afUpdateWork_RowNumber_Shiborikomi_Kaijo = True
	
End Function


Function afGetTenpoMeisho_SetteiTenpoAndJissekiMotoTenpo()
'************************************************************************
'*  関数名      : Function afGetTenpoMeisho_SetteiTenpoAndJissekiMotoTenpo
'*  機能概要    : 設定店舗と実績元店舗の店舗名称をそれぞれ取得()
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.6 新規作成 by 藤本
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xlngRecordCnt			'表示レコード件数
	Dim xarrRecordTbl()			'表示レコード配列

	afGetTenpoMeisho_SetteiTenpoAndJissekiMotoTenpo = False
	
	Set xParameterList = New ParameterList
	'SQL文
    xSql = ""
	xSql = xSql & "SELECT ISNULL(MAX(CASE 店舗CD WHEN ? THEN 店舗名称 ELSE NULL END),'') AS 実績元店舗名称"
		Call xParameterList.AddNumeric(aplngSelTenpoCd_Jisseki, 4, 0)		    '実績元店舗CD
	xSql = xSql & "     , ISNULL(MAX(CASE 店舗CD WHEN ? THEN 店舗名称 ELSE NULL END),'') AS 設定店舗名称 "
		Call xParameterList.AddNumeric(aplngSelTenpoCd_Settei, 4, 0)		    '設定店舗CD
	xSql = xSql & " FROM M_店舗"
	xSql = xSql & " WHERE 企業CD = ? "
	xSql = xSql & " GROUP BY 企業CD "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD

	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xlngRecordCnt, xarrRecordTbl, "afGetTenpoMeisho_SetteiTenpoAndJissekiMotoTenpo(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG,SQL_DATA_NONE
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
         apTenpoMeisho_JissekiMoto    = xarrRecordTbl(0, 0)
         apTenpoMeisho_JissekiSettei  = xarrRecordTbl(1, 0)
	End Select
	
	Set xParameterList = Nothing
	
	afGetTenpoMeisho_SetteiTenpoAndJissekiMotoTenpo = True
	
End Function



Function afUpdateWork_ShienHoshiki()
'************************************************************************
'*  関数名      : Function afUpdateWork_ShienHoshiki
'*  機能概要    : 発注支援方式を一括更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateWork_ShienHoshiki = False
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [WM_食材管理設定2014] SET"
	xSql = xSql & " [発注支援計算方法] = ?"
	Call xParameterList.AddNumeric(apintShienKubun_Ikkatsu, 1, 0)	'発注支援計算方法, numeric(1, 0)
	
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [企業CD] = ?"
	xSql = xSql & " AND [店舗CD] = ?"
	xSql = xSql & " AND [行番号] > 0"
	
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	'企業CD, numeric(8, 0)
	Call xParameterList.AddNumeric(apTenpoCd_Settei, 4, 0)	'店舗CD, numeric(4, 0)
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_ShienHoshiki(support_ajax_jisseki.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afUpdateWork_ShienHoshiki = True
	
End Function

Function afUpdateWork_Teiryosu()
'************************************************************************
'*  関数名      : Function afUpdateWork_Teiryosu
'*  機能概要    : 計算値を定量数に一括更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : ※CEILING : 小数点切り上げ
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateWork_Teiryosu = False
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [WM_食材管理設定2014] SET"

	xSql = xSql & " [発注定量_単価単位] = "
	xSql = xSql & "     CASE WHEN [計算値] >= 0 THEN [計算値] "
	xSql = xSql & "         ELSE [発注定量_単価単位]"
	xSql = xSql & "     END "
	xSql = xSql & ",[発注定量] = "
	xSql = xSql & "     CASE WHEN [計算値] >= 0 THEN CEILING([計算値] / [発注入数])  "
	xSql = xSql & "         ELSE CEILING( [発注定量_単価単位] / [発注入数] ) "
	xSql = xSql & "     END "
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [企業CD] = ?"
	xSql = xSql & " AND [店舗CD] = ?"
	xSql = xSql & " AND [行番号] > 0"
	xSql = xSql & " AND [明細ﾌﾗｸﾞ] = 0"
	xSql = xSql & " AND [発注支援計算方法] IN (" & P_CON_SHIEN_KUBUN_KOTEI & " ," & P_CON_SHIEN_KUBUN_RENDO & ")"
		 
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	'企業CD, numeric(8, 0)
	Call xParameterList.AddNumeric(apTenpoCd_Settei, 4, 0)	'店舗CD, numeric(4, 0)
	
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_Teiryosu(support_ajax_jisseki.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afUpdateWork_Teiryosu = True
	
End Function

Function afGetM_HattyuShienKihonSettei()
'************************************************************************
'*  関数名      : Function afGetM_HattyuShienKihonSettei
'*  機能概要    : M_発注支援基本設定を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xlngRecordCnt				'表示レコード件数
	Dim xarrRecordTbl()			'表示レコード配列

	afGetM_HattyuShienKihonSettei = False
	
	Set xParameterList = New ParameterList
	'SQL文
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      TOP 1 *  "
    xSql = xSql & "FROM ( "
    xSql = xSql & "        SELECT "
    xSql = xSql & "              M_発注支援基本設定.基準日数 "
    xSql = xSql & "            , M_発注支援基本設定.基準売上金額 "
    xSql = xSql & "            , 0 AS 優先順位  "
    xSql = xSql & "        FROM M_発注支援基本設定  "
    xSql = xSql & "        WHERE "
    xSql = xSql & "            M_発注支援基本設定.企業CD = ? "
	xSql = xSql & "            AND M_発注支援基本設定.店舗CD = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD, numeric(8, 0)
	Call xParameterList.AddNumeric(apTenpoCd_Settei, 4, 0)		'店舗CD, numeric(4, 0)

    xSql = xSql & "        UNION ALL  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "              M_発注支援基本設定.基準日数 "
    xSql = xSql & "            , M_発注支援基本設定.基準売上金額 "
    xSql = xSql & "            , 1 AS 優先順位  "
    xSql = xSql & "        FROM M_発注支援基本設定  "
    xSql = xSql & "        WHERE "
    xSql = xSql & "            M_発注支援基本設定.企業CD = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD, numeric(8, 0)
	xSql = xSql & "            AND M_発注支援基本設定.店舗CD = 0 "
    xSql = xSql & "        UNION ALL  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "               " & G_CON_KIJUN_DAY_DEFAULT
    xSql = xSql & "            , NULL "
    xSql = xSql & "            , 2 AS 優先順位 "
    xSql = xSql & "    ) AS TEMP  "
    xSql = xSql & "ORDER BY "
    xSql = xSql & "    優先順位 "

	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xlngRecordCnt, xarrRecordTbl, "afGetM_HattyuShienKihonSettei(support_ajax_jisseki.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG,SQL_DATA_NONE
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
        apKijunNissu = xarrRecordTbl(0, 0)
        apKijunUriageKingaku = xarrRecordTbl(1, 0)
	End Select
	
	Set xParameterList = Nothing
	
	afGetM_HattyuShienKihonSettei = True
	
End Function

Function afGetM_UriageData()
'************************************************************************
'*  関数名      : Function afGetM_UriageData
'*  機能概要    : 売上を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xlngRecordCnt       '表示レコード件数
	Dim xarrRecordTbl()	    '表示レコード配列
	Dim xDateFromAdd        '対象期間FROM＋1日

	afGetM_UriageData = False
	
	Set xParameterList = New ParameterList
	
	xDateFromAdd = format(dateadd("d",1,apdateDateFrom),"yyyy/mm/dd")
	
	
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "    SUM(CASE "
    xSql = xSql & "        WHEN 分析金額 = 0 THEN ISNULL(売上.総売上, 0) + ISNULL(売上.消費税, 0) + ISNULL(売上.値割引税, 0) "
    xSql = xSql & "        WHEN 分析金額 = 1 THEN ISNULL(売上.総売上, 0) "
    xSql = xSql & "        WHEN 分析金額 = 2 THEN ISNULL(売上.純売上, 0) + ISNULL(売上.消費税, 0) "
    xSql = xSql & "        WHEN 分析金額 = 3 THEN ISNULL(売上.純売上, 0) "
    xSql = xSql & "        ELSE ISNULL(売上.総売上, 0) "
    xSql = xSql & "    END) AS 売上金額, "
    xSql = xSql & "    ( "
    xSql = xSql & "        SELECT "
    xSql = xSql & "            COUNT (企業CD) "
    xSql = xSql & "        FROM A_日別売上F "
    xSql = xSql & "        WHERE "
    xSql = xSql & "            企業CD = ? "
    xSql = xSql & "        AND 店舗CD = ? "
    xSql = xSql & "        AND 売上日 BETWEEN ? AND ? "
    xSql = xSql & "    ) AS 売上日数 "
 	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD, numeric(8, 0)
	Call xParameterList.AddNumeric(apTenpoCd_Jisseki, 4, 0)		'実績元店舗CD, numeric(4, 0)
	Call xParameterList.AddVarchar(xDateFromAdd, 10)		    '対象期間FROM
	Call xParameterList.AddVarchar(apdateDateTo, 10)		    '対象期間TO   
    
    xSql = xSql & "FROM A_日別売上F 売上 "
    xSql = xSql & "    LEFT JOIN M_売上基本 "
    xSql = xSql & "           ON 売上.企業CD = M_売上基本.企業CD "
    xSql = xSql & "WHERE "
    xSql = xSql & "    売上.企業CD = ? "
    xSql = xSql & "AND 売上.店舗CD = ? "
    xSql = xSql & "AND 売上.売上日 BETWEEN ? AND ? "	
    xSql = xSql & "GROUP BY 売上.企業CD,売上.店舗CD,M_売上基本.分析金額"	

	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD, numeric(8, 0)
	Call xParameterList.AddNumeric(apTenpoCd_Jisseki, 4, 0)		'実績元店舗CD, numeric(4, 0)
	Call xParameterList.AddVarchar(xDateFromAdd, 10)		    '対象期間FROM
	Call xParameterList.AddVarchar(apdateDateTo, 10)		    '対象期間TO



	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xlngRecordCnt, xarrRecordTbl, "afGetM_UriageData(support_ajax_jisseki.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
        aplngUriageKingaku = 0
        apintUriageNissu = 0
        apKikanNissu = Cint(datediff("d",apdateDateFrom, apdateDateTo))
				
	Case Else
		'SQL_SUCCESS
        aplngUriageKingaku = Ccur(xarrRecordTbl(0, 0))
        apintUriageNissu =Cint( xarrRecordTbl(1, 0))
        apKikanNissu = Cint(datediff("d",apdateDateFrom, apdateDateTo))
	End Select
	
	Set xParameterList = Nothing
	
	afGetM_UriageData = True
	
End Function

Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
	Dim xlngRecordFrom				'検索行番号開始
	Dim xlngRecordTo				'検索行番号開始
	Dim xSql
	Dim xParameterList
	Dim xTemp
	Dim xIdx
	
	afGetWorkDataList = False
	
	xlngRecordFrom = apintDisplayCount_Support * (apintCurrentPage - 1) + 1
	xlngRecordTo   = apintDisplayCount_Support * apintCurrentPage
	
	Set xParameterList = New ParameterList
	'SQL文(件数取得)
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " COUNT(*) AS 件数"
	xSql = xSql & " FROM [WM_食材管理設定2014] WITH(NOLOCK)"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [企業CD] = ?"
	xSql = xSql & " AND [店舗CD] = ?"
	xSql = xSql & " AND [行番号] > 0"
	
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	'企業CD, numeric(8, 0)
	Call xParameterList.AddNumeric(apTenpoCd_Settei, 4, 0)	'店舗CD, numeric(4, 0)
	
	Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp, "afGetWorkDataList(support_ajax_jisseki.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG, SQL_DATA_NONE
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
		aplngDataCount = CLng(xTemp)
	End Select
	xParameterList.Clear()
	
	'SQL文(表示用リスト取得)
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [企業食材CD]"			'0
	xSql = xSql & ",[企業食材名称]"			'1
	xSql = xSql & ",[規格]"			        '2
	xSql = xSql & ",[発注支援計算方法]"		'3
	xSql = xSql & ",[発注定量]"			    '4
	xSql = xSql & ",[単価単位]"	            '5
	xSql = xSql & ",[発注入数]"	            '6
	xSql = xSql & ",[発注単位]"	            '7
	xSql = xSql & ",[店舗CD]"	            '8
	xSql = xSql & ",[実使用量]"			    '9
	xSql = xSql & ",ISNULL([計算値],0)"	    '10
	xSql = xSql & ",[現在設定値]"			'11
	xSql = xSql & ",[明細ﾌﾗｸﾞ]"			    '12
	xSql = xSql & ",ISNULL([発注定量_単価単位],0) " '13
	xSql = xSql & ",単価 " '14
	xSql = xSql & " FROM [WM_食材管理設定2014] WITH(NOLOCK)"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [企業CD] = ?"
	xSql = xSql & " AND [店舗CD] = ?"
	xSql = xSql & " AND [行番号] BETWEEN ? AND ?"
	xSql = xSql & " ORDER BY [行番号]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	'企業CD, numeric(8, 0)
	Call xParameterList.AddNumeric(apTenpoCd_Settei, 4, 0)	'店舗CD, numeric(4, 0)
	
	Call xParameterList.AddNumeric(xlngRecordFrom, 6, 0)	'行番号, numeric(6, 0)
	Call xParameterList.AddNumeric(xlngRecordTo, 6, 0)		'行番号, numeric(6, 0)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "afGetWorkDataList(support_ajax_jisseki.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		Erase aparrRecordTbl
	Case Else
		'SQL_SUCCESS
	End Select
	Set xParameterList = Nothing
	
	afGetWorkDataList = True
	
End Function
Sub asUpdate_AnzenData()
'************************************************************************
'*  関数名      : Sub asUpdate_AnzenData()
'*  機能概要    : 設定店舗の安全データを更新する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************

    '安全データ更新
    If Not afUpdate_AnzenData() Then
        exit sub
    End If

End Sub

Function afUpdate_AnzenData()
'************************************************************************
'*  関数名      : Function afUpdate_AnzenData
'*  機能概要    : 安全データ更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdate_AnzenData = False
	
	Set xParameterList = New ParameterList
	
 	'SQL文
	xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      TOP 1 * "
    xSql = xSql & "FROM [M_発注支援基本設定] WITH(NOLOCK) "
    xSql = xSql & "WHERE 企業CD = ? "
    xSql = xSql & "AND 店舗CD = ? "

    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apTenpoCd_Settei, 4, 0)  '設定店舗CD:Numeric(4, 0)

    Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "afGet_AnzenData(meisai_ajax_jisseki.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
       apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        '対象データがない場合は、登録処理
        xParameterList.Clear()
 
 	    'SQL文
	    xSql = ""
	    xSql = xSql & "INSERT INTO [M_発注支援基本設定] "
	    xSql = xSql & "([企業CD]"
	    xSql = xSql & ",[店舗CD]"
	    xSql = xSql & ",[基準日数]"
	    xSql = xSql & ",[安全値]"
	    xSql = xSql & ",[安全区分]"
	    xSql = xSql & ",[ﾕｰｻﾞID]"
	    xSql = xSql & ",[更新日付]) "
	    xSql = xSql & "VALUES ( "
	    xSql = xSql & " ?"
	    xSql = xSql & ",?"
	    xSql = xSql & "," & G_CON_KIJUN_DAY_DEFAULT
	    xSql = xSql & ",?"
	    xSql = xSql & ",?"
	    xSql = xSql & ",?"
	    xSql = xSql & ",?) "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(apTenpoCd_Settei, 4, 0)  '設定店舗CD:Numeric(4, 0)
 	    Call xParameterList.AddNumeric(apintAnzenchi, 2, 0)	    '安全値:Numeric(2, 0)
	    Call xParameterList.AddNumeric(apintAnzenKbn, 1, 0)	    '安全区分:Numeric(1, 0)
	    Call xParameterList.AddVarchar(apstrLogonUserId, 8)		'ﾕｰｻﾞID, varchar(8)
	    Call xParameterList.AddVarchar(cfSetDatetime(), 19)		'更新日付, varchar(19)
    Case Else
        'SQL_SUCCESS
        '対象データありの場合は、更新処理理
 
         xParameterList.Clear()
 
 	    'SQL文
	    xSql = ""
	    xSql = xSql & "UPDATE [M_発注支援基本設定] SET"
	    xSql = xSql & " [安全値] = ? "
	    xSql = xSql & ",[安全区分] = ? "
	    xSql = xSql & ",[ﾕｰｻﾞID] = ? "
	    xSql = xSql & ",[更新日付] = ? "
        xSql = xSql & " WHERE 企業CD = ?"
        xSql = xSql & " AND 店舗CD = ?"
  	    Call xParameterList.AddNumeric(apintAnzenchi, 2, 0)	    '安全値:Numeric(2, 0)
	    Call xParameterList.AddNumeric(apintAnzenKbn, 1, 0)	    '安全区分:Numeric(1, 0)
	    Call xParameterList.AddVarchar(apstrLogonUserId, 8)		'ﾕｰｻﾞID, varchar(8)
	    Call xParameterList.AddVarchar(cfSetDatetime(), 19)		'更新日付, varchar(19)
	    
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(apTenpoCd_Settei, 4, 0)  '設定店舗CD:Numeric(4, 0)

    End Select	
	
	
	'SQL実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdate_AnzenData(support_ajax_jisseki.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afUpdate_AnzenData = True
	
End Function

	
Function afGet_AnzenData()
'************************************************************************
'*  関数名      : Sub afGet_AnzenData()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
	Dim xSql
	Dim xParameterList


	afGet_AnzenData = False
	
	Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [安全値]"           '0
    xSql = xSql & ",[安全区分]"         '1
    xSql = xSql & " FROM [M_発注支援基本設定] WITH(NOLOCK) "
       
    xSql = xSql & " WHERE 企業CD = ?"
    xSql = xSql & " AND 店舗CD = ?"

    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apTenpoCd_Settei, 4, 0)  '店舗CD:Numeric(4, 0)

    Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "afGet_AnzenData(meisai_ajax_jisseki.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
       apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        '対象データがない場合は、初期値表示
        Redim aparrRecordTbl(1, 0)
        apintAnzenchi = 0   '安全値
        apintAnzenKbn = 0   '安全区分(初期値：0(日))
    Case Else
        'SQL_SUCCESS
        apintAnzenchi = aparrRecordTbl(0, 0)   '安全値
        apintAnzenKbn = aparrRecordTbl(1, 0)   '安全区分(初期値：0(日))
        
        
    End Select

    afGet_AnzenData = True

	Set xParameterList = Nothing

End Function

	
Function afGet_TanaoroshiData()
'************************************************************************
'*  関数名      : Sub afGet_TanaoroshiData()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
	Dim xSql
	Dim xParameterList

	afGet_TanaoroshiData = False
	
	Set xParameterList = New ParameterList
    
    xSql = ""

    xSql = xSql & "SELECT "
    xSql = xSql & "    TOP 2 年月日 "
    xSql = xSql & "FROM G_棚卸F WITH(NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "    企業CD = ? "
    xSql = xSql & "AND 店舗CD = ? "
    xSql = xSql & "GROUP BY "
    xSql = xSql & "    年月日 "
    xSql = xSql & "ORDER BY "
    xSql = xSql & "    年月日 DESC "


    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apTenpoCd_Jisseki, 4, 0) '実績元店舗CD:Numeric(4, 0)


    Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "afGet_TanaoroshiData(meisai_ajax_jisseki.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
       apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        '対象データがない場合は、システム日付を初期値表示
        apdateDateFrom = left(cfSetDatetime(),10)  
        apdateDateTo = left(cfSetDatetime(),10)    
    Case Else
        'SQL_SUCCESS
        If (aplngRecordCnt = 2) Then
            apdateDateFrom = aparrRecordTbl(0, 1)   '前々回棚卸日
            apdateDateTo = aparrRecordTbl(0, 0)     '前回棚卸日
        Else
            apdateDateFrom = aparrRecordTbl(0, 0) 
            apdateDateTo = aparrRecordTbl(0, 0)
        End If
        
    End Select


    afGet_TanaoroshiData = True

	Set xParameterList = Nothing

End Function

Function afCheck_TaishoKikan()
'************************************************************************
'*  関数名      : Sub afCheck_TaishoKikan()
'*  機能概要    : 棚卸日かどうかのチェックを行う
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xTemp
    Dim xIdx
    
	afCheck_TaishoKikan = False
	
	Set xParameterList = New ParameterList
    
    xSql = ""

    xSql = xSql & "SELECT "
    xSql = xSql & "    'X' "
    xSql = xSql & "FROM G_棚卸F WITH(NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "    企業CD = ? "
    xSql = xSql & "AND 店舗CD = ? "
    xSql = xSql & "AND 年月日 = ? "

    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apTenpoCd_Jisseki, 4, 0) '実績元店舗CD:Numeric(4, 0)
    Call xParameterList.AddVarchar(apdateDateFrom, 10)      '対象期間FROM


	Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp, "afCheck_TaishoKikan(support_ajax_jisseki.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG, SQL_DATA_NONE
		apintResultCode = P_CON_RESULT_CODE_NO_DATA_TAISHOKIKAN_FROM
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select
	
	IF  (apdateDateFrom <> apdateDateTo) Then
	    xParameterList.Clear()
	    xSql = ""
    	
        xSql = xSql & "SELECT "
        xSql = xSql & "    'X' "
        xSql = xSql & "FROM G_棚卸F WITH(NOLOCK) "
        xSql = xSql & "WHERE "
        xSql = xSql & "    企業CD = ? "
        xSql = xSql & "AND 店舗CD = ? "
        xSql = xSql & "AND 年月日 = ? "

        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(apTenpoCd_Jisseki, 4, 0) '実績元店舗CD:Numeric(4, 0)
        Call xParameterList.AddVarchar(apdateDateTo, 10)      '対象期間TO

	    Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp, "afCheck_TaishoKikan(support_ajax_jisseki.asp)", apstrLogName, apblnConst_DebugMode)
	    Case SQL_NG, SQL_DATA_NONE
		    apintResultCode = P_CON_RESULT_CODE_NO_DATA_TAISHOKIKAN_TO
		    Set xParameterList = Nothing
		    Exit Function
	    Case Else
		    'SQL_SUCCESS
	    End Select	
	End If

    afCheck_TaishoKikan = True

	Set xParameterList = Nothing

End Function


Function afFormatDecimal(ByVal vcurRate, ByVal vintDec)
'************************************************************************
'*  関数名      : Function afFormatDecimal()
'*  機能概要    : 小数桁数指定のフォーマット処理
'*  引数        : ByVal vcurRate : 率
'*              : ByVal vintDec  : 小数部桁数
'*  戻り値      : 率のフォーマット済み文字列
'*  備考        : 
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************

    If IsNull(vcurRate) or (vcurRate = "") Then
        afFormatDecimal = ""
    Else
        afFormatDecimal = FormatNumber(vcurRate, vintDec, -1, 0, 0)
    End If
    
End Function
Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
 
    Dim xShiiresakiMeisho           '仕入先名称
    Dim xHattyuBunruiMeisho         '発注分類名称
    Dim xDaiBunruiMeisho            '大分類名称
    Dim xJokenShokuzaiShiborikomi   '食材絞込み
    
    Dim xAnzenChi                   '安全値
    Dim xAnzenKubun                 '安全区分

    Dim xInfoMsg                    'メッセージ
    
    Dim xUriageKingaku              '売上金額/○日あたりの計算値
    Dim xShienKbn                   '発注支援方式
    Dim xDateFrom_W                 '対象期間FROM（曜日）
    Dim xDateTo_W                   '対象期間TO（曜日）
    Dim xDate_Disp                  '対象期間（表示用）
    
    Dim xArray
    Dim xIdx

    xShiiresakiMeisho = apRequestDataMap.GetStr("idShiiresakiMeisho")
    xHattyuBunruiMeisho = apRequestDataMap.GetStr("idHattyuBunruiMeisho")
    xDaiBunruiMeisho = apRequestDataMap.GetStr("idDaiBunruiMeisho")
    
    xDateFrom_W = apRequestDataMap.GetStr("idDateFrom_W")
    xDateTo_W = apRequestDataMap.GetStr("idDateTo_W")
    xDate_Disp = Left(apdateDateFrom,4) & "年" & Mid(apdateDateFrom,6,2) & "月" & Right(apdateDateFrom,2) & "日" & xDateFrom_W & " ～ " & Left(apdateDateTo,4) & "年" & Mid(apdateDateTo,6,2) & "月" & Right(apdateDateTo,2) & "日" & xDateTo_W
   
    xJokenShokuzaiShiborikomi=""
    '仕入先
    If xShiiresakiMeisho <> "選択無し" Then
        xJokenShokuzaiShiborikomi = "仕入先(" & xShiiresakiMeisho & ")<br>"
    End If
    '発注分類
    If xHattyuBunruiMeisho <> "選択無し" Then
        xJokenShokuzaiShiborikomi = xJokenShokuzaiShiborikomi & "発注分類(" & xHattyuBunruiMeisho & ")<br>"
    End If
    '大分類
    If xDaiBunruiMeisho <> "選択無し" Then
        xJokenShokuzaiShiborikomi = xJokenShokuzaiShiborikomi & "大分類(" & xDaiBunruiMeisho & ")<br>"
    End If
    
    '企業食材CD
    Select Case CInt(apintCodeMethod)
    Case G_CON_SHITEI_METHOD_VALUE  '値指定
        If apstrCodeFrom <> "" Then
            xJokenShokuzaiShiborikomi = xJokenShokuzaiShiborikomi & "食材CD(" & apstrCodeFrom & ")<br>"
        End If
    Case G_CON_SHITEI_METHOD_MULTIPLE
        If apstrCode <> "" Then
        	xJokenShokuzaiShiborikomi = xJokenShokuzaiShiborikomi & "<nobr>（"
            xArray = Split(apstrCode, vbLf)
            For xIdx = 0 To UBound(xArray)
            	If xIdx = 0 Then
                    xJokenShokuzaiShiborikomi = xJokenShokuzaiShiborikomi & xArray(xIdx)
                ElseIf xIdx < 3 Then
                    xJokenShokuzaiShiborikomi = xJokenShokuzaiShiborikomi & ", " & xArray(xIdx)
                Else
            		xJokenShokuzaiShiborikomi = xJokenShokuzaiShiborikomi & " その他 " & CLng( UBound(xArray) - xIdx + 1 ) & "件"
            		Exit For
                End If
            Next
            xJokenShokuzaiShiborikomi = xJokenShokuzaiShiborikomi & "）</nobr><br>"
        End If
    Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
    	If apstrCodeFrom <> "" Then
            xJokenShokuzaiShiborikomi = apstrCodeFrom & "(前方一致)"
        End If
    Case G_CON_SHITEI_METHOD_RANGE  '範囲指定
        If apstrCodeFrom <> "" And apstrCodeTo = "" Then
            'Fromのみ指定の場合
            xJokenShokuzaiShiborikomi = xJokenShokuzaiShiborikomi & "食材CD(" & apstrCodeFrom & "～)<br>"
        ElseIf apstrCodeFrom = "" And apstrCodeTo <> "" Then
            'Toのみ指定の場合
            xJokenShokuzaiShiborikomi = xJokenShokuzaiShiborikomi & "食材CD(～" & apstrCodeTo & ")<br>"
        ElseIf apstrCodeFrom <> "" And apstrCodeTo <> "" Then
            'From,To指定の場合
            xJokenShokuzaiShiborikomi = xJokenShokuzaiShiborikomi & "食材CD(" & apstrCodeFrom & "～" & apstrCodeTo & ")<br>"
        End If
    End Select
    
    '食材名称
    If apstrName <> "" Then
        xJokenShokuzaiShiborikomi = xJokenShokuzaiShiborikomi & "食材名称(" & apstrName & ")<br>"
    End If
    
    xShienKbn = ""
    '発注支援方式
    '＜未設定＞
    If apintShien_Misettei = 1 Then
        xShienKbn = xShienKbn & "未設定"       
    End If

    '＜定量(固定)＞
    If apintShien_Kotei = 1 Then
         If xShienKbn <> "" Then
            xShienKbn = xShienKbn & "・"
        End If
        xShienKbn = xShienKbn & "定量(固定)"       
    End If
    
    '＜定量(売上連動)＞
    If apintShien_Rendo = 1 Then
         If xShienKbn <> "" Then
            xShienKbn = xShienKbn & "・"
        End If
        xShienKbn = xShienKbn & "定量(売上連動)"   
    End If    
    
    '＜使用量予測＞
    If apintShien_Yosoku = 1 Then
         If xShienKbn <> "" Then
            xShienKbn = xShienKbn & "・"
        End If
        xShienKbn = xShienKbn & "使用量予測"   
    End If    
    
    '＜対象外＞
    If apintShien_Taishogai = 1 Then
         If xShienKbn <> "" Then
            xShienKbn = xShienKbn & "・"
        End If
        xShienKbn = xShienKbn & "対象外"   
    End If
         
    If xShienKbn <> "" Then
        xJokenShokuzaiShiborikomi = xJokenShokuzaiShiborikomi & "発注支援方式(" & xShienKbn & ")<br>"
    End If    
    
    
    '安全値
    If apintAnzenchi = 0 Then
        xAnzenKubun = "設定なし"
    Else
        If apintAnzenKbn = 0 Then
        '日
            xAnzenKubun = apintAnzenchi & "日"
        Else
        '率
            xAnzenKubun = apintAnzenchi & "％"
        End If
    End If
    
    If apintUriageNissu = apKikanNissu Then
        xInfoMsg = "　"
    Else
        xInfoMsg = "　　　※対象期間に売上実績未入力の日が存在します"
    End If
 
    '売上金額/○日あたりの計算値
    If Ccur(aplngUriageKingaku) = 0 Then
        xUriageKingaku = 0
    Else
        xUriageKingaku = Ccur(aplngUriageKingaku) / Cint(apintUriageNissu) * Cint(apKijunNissu)
    End If   
    
    

%>
<div id="divPageButtons">
    <div class="forMessage">
        ※入力内容を確認し、『更新』ボタンを押下してください。
    </div>
    <br /> 
	<div class="divKensakuJyoken" style="width:950px;margin : 5px;">
		<table>
		<tr>
			<td width="150px">設定店舗名</td>
			<td width="*">：</td>
			<td width="300px"><%=apTenpoMeisho_JissekiSettei%></td>
			<% If (xJokenShokuzaiShiborikomi <> "") Then %>
			    <td rowspan=4 class="cell_right" valign="top">食材絞り込み</td>
			    <td rowspan=4 valign="top">：</td>
			    <td rowspan=4 valign="top"><% = xJokenShokuzaiShiborikomi %></td>
			<% End If %>
		</tr>

		<tr>
			<td>対象期間</td>
			<td>：</td>
			<td><% = xDate_Disp %></td>
		</tr>
		<tr>
			<td>安全日数</td>
			<td>：</td>
			<td><% = xAnzenKubun %></td>
		</tr>
		<tr>
			<td>実績元店舗名</td>
			<td>：</td>
			<td><% = apTenpoMeisho_JissekiMoto %></td>
		</tr>
		<tr>
			<td>定量マスタ設定売上金額</td>
			<td>：</td>
			<td >
			    <table>
			        <tr>
			            <td width="130px" valign="middle">
			                <input type="text" id="idKijunUriageKingaku" class="txtNum8"  maxlength="8" value="<% = apKijunUriageKingaku %>" /> 円/
			                    <span><%=apKijunNissu%></span>日
			            </td>
			            <td valign= "top">
                            <img src="<% = G_CON_IMG_BTN_SAIKEISAN %>" id="imgSaikeisan" class="img_button" style="margin-top: 1px;"
                             alt="再計算" title="再計算" onclick="asReDisplay_MeisaiSearch_Jisseki(this);" />			            
			            </td>			            
			        </tr>
			    </table>

            </td>
            <td width="180px" class="cell_right">対象期間売上金額（参考値）</td>
            <td width="*">：</td>
            <td width="*"><%= FormatNumber(xUriageKingaku,0,-1,0,-1)%>円/<%=apKijunNissu%>日</td>
		</tr>
		<tr>
			<td>売上日数/対象期間</td>
			<td>：</td>
			<td colspan="4"><% = apintUriageNissu %>日/<% = apKikanNissu %>日<span class="forMessage"><% = xInfoMsg %></span></td>
		</tr>				
						
		</table>
	</div>

	<span id="spanShiborikomiLink" class="forLinkText" onclick="asDispShiborikomi();">
	    明細絞り込み条件を表示
	</span>

	<div id="divMeisaiShiborikomi"  class="divKensakuJyoken" style="width:800px;margin : 5px;display:none;">
		<table>
		<tr>
		    <td>
		        <table width="400px" class="tbl_radius tbl_shadow tbl_border">
		        <tr>
		            <td width="70px" class="cell_header" style="white-space:nowrap">
			            発注支援方式
			        </td>
                     <td width="330px" class="cell_field">
		                <select id="intShienKubun_Shiborikomi" class="clsShienKubun">
			                <option value="9" selected>選択なし</option>
			                <option value="10">未設定</option>
			                <option value="5">定量（固定）</option>
			                <option value="1">定量(売上連動)</option>
			                <option value="11">定量（固定）＋定量（売上連動）</option>
			                <option value="2">使用量予測</option>
			                <option value="0">対象外</option>
		                </select>
                    </td>  
		        </tr>
		        <tr>
		            <td class="cell_header" nowrap>
			            現在設定値
			        </td>
                     <td class="cell_field" style="white-space:nowrap">
		                <input type="checkbox" id="chkSetteiSa" value="1">
		                <label for="chkSetteiSa">【計算値】と【現在設定値】に差がある食材のみ</label>
                    </td>  
		        </tr>
        		
		        </table>		    
		    
		    </td>
		    <td style="vertical-align:bottom;">
                <img src="<% = G_CON_IMG_BTN_SHIBORIKOMI_EXEC %>" id="imgSiborikomiJikko" class="img_button right" style="margin-top: 10px;"
                 alt="明細絞り込み実行" title="明細絞り込み実行" onclick="asReDisplay_MeisaiSearch_Jisseki(this);" />
		    </td>		    
		    <td style="vertical-align:bottom;">
                <img src="<% = G_CON_IMG_BTN_SHIBORIKOMI_CANCEL %>" id="imgSiborikomiKaijo" class="img_button right" style="margin-top: 10px;"
                 alt="明細絞り込み解除" title="明細絞り込み解除" onclick="asReDisplay_MeisaiSearch_Jisseki(this);" />
		    </td>	
		</tr>
		</table>
	</div>
    <div id="divPage_Meisai">
        <% Call asCreateHtml_PageMeisai() %>
    </div>

</div>



<%
End Sub
%>

<%
Sub asCreateHtml_PageMeisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_PageMeisai()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
	Dim xVisibleBtnPrev		'前ページボタン表示スタイル
	Dim xVisibleBtnNext		'次ページボタン表示スタイル
	Dim xIdx

    ' 総ページ数
    apMaxPage = (aplngDataCount + apintDisplayCount_Support - 1) \ apintDisplayCount_Support
    xVisibleBtnPrev = "hidden"
    xVisibleBtnNext = "hidden"
    If apintCurrentPage > 1 Then
        xVisibleBtnPrev = "visible"
    End If
    If aplngRecordCnt > 0 And apintCurrentPage < apMaxPage Then
        xVisibleBtnNext = "visible"
    End If

%>

    <table>
    <tr style="white-space:nowrap">
	    <td width="90px">

	    </td>
	    <td width="90px">

	    </td>		
	    <td width="45px">
		    <img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" id="imgPagePrev2_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る" title="先頭ページに戻る"
		     onclick="asReDisplay_MeisaiSearch_Jisseki(this);" />
	    </td>
	    <td width="45px">
		    <img src="<% = G_CON_IMG_BTN_PAGE_PREV %>" id="imgPagePrev_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="前ページに戻る" title="前ページに戻る"
		     onclick="asReDisplay_MeisaiSearch_Jisseki(this);" />
	    </td>
	    <td width="140px" class="cell_right">
		    <select id="intCurrentPage" class="selNum4" onchange="asReDisplay_MeisaiSearch_Jisseki(this);" onfocus="this.prevValue=this.value;">
		    <% If aplngRecordCnt > 0 Then %>
		    <%	For xIdx = 1 To apMaxPage %>
			    <option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, apintCurrentPage) %>><% = xIdx %></option>
		    <%	Next %>
		    <% Else %>
			    <option value="0" selected>0</option>
		    <% End If %>
		    </select>
		    /<% = apMaxPage %>ページ
	    </td>
	    <td width="60px" class="cell_left">
		    （<% = aplngDataCount %>件）
	    </td>
	    <td width="45px">
		    <img src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" id="imgPageNext_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む" title="次ページに進む"
		     onclick="asReDisplay_MeisaiSearch_Jisseki(this);" />
	    </td>
	    <td width="45px">
		    <img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" id="imgPageNext2_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む" title="最終ページに進む"
		     onclick="asReDisplay_MeisaiSearch_Jisseki(this);" />
	    </td>
	    <td width="140px" class="cell_right" style="padding-right: 10px">
		    表示件数
		    <select id="intMeisaiDisplayCount" onchange="asReDisplay_MeisaiSearch_Jisseki(this);" onfocus="this.prevValue=this.value;">
		    <% For xIdx = 0 To UBound(aparrMaxCount) %>
			    <option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(apintDisplayCount_Support, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
		    <% Next %>
		    </select>
		    件
	    </td>
    </tr>
    </table>
    
    <div id="divResult_MeisaiSearch">
        <table>
        <%
        Call asCreateHtml_MeisaiSearch_TableHeader()
        If aplngRecordCnt > 0 Then
	        For xIdx = 0 To aplngRecordCnt - 1
		        Call asCreateHtml_MeisaiSearch_TableField(xIdx)
	        Next
        End If
        %>
        </table>
    </div>	    

    <input type="hidden" id="hidMeisaiSearchResult"	value="0" />
    <input type="hidden" id="strWorkCreateDate"		value="<% = apstrWorkCreateDate %>" />
    <input type="hidden" id="lngRecordCnt"			value="<% = aplngRecordCnt %>" />
    <input type="hidden" id="hidCurrentPage"		value="<% = apintCurrentPage %>" />
    <input type="hidden" id="hidMaxPage"			value="<% = apMaxPage %>" />
    <input type="hidden" id="strSourceId" />

    <input type="hidden" id="idTenpoSelector_JissekiSettei"		value="<% = aplngSelTenpoCd_Settei %>" />
    <input type="hidden" id="idTenpoSelector_JissekiMoto"		value="<% = aplngSelTenpoCd_Jisseki %>" />
    <input type="hidden" id="intShoriMode"  value="0">


    <%'明細再表示用%>
    <input type="hidden" id="idKijunNissu"		    value="<% = apKijunNissu %>" />
    <input type="hidden" id="idUriageNissu"		    value="<% = apintUriageNissu %>" />   
    <input type="hidden" id="idUriageKingaku"		value="<% = aplngUriageKingaku %>" />
    <input type="hidden" id="idKikanNissu"		    value="<% = apKikanNissu %>" />
    <input type="hidden" id="idAnzenchi"		    value="<% = apintAnzenchi %>" />
    <input type="hidden" id="idAnzenKbn"		    value="<% = apintAnzenKbn %>" />

    <%'更新用%>
    <input type="hidden" id="idTenpoCd"		        value="<% = apTenpoCd_Settei %>" />


<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'*              : Rev 15.6.5 No.15_020 食材管理設定項目追加 対応 by 藤本
'************************************************************************
%>
<% If ( aplngDataCount > 0 ) Then %>
    <tr>
    	<td colspan="3"></td>
        <td align="center" style="vertical-align:bottom;padding-bottom:5px">
            <select id="intShienKubun_Ikkatsu">
                <option value="9" <% If apintShienKubun_Ikkatsu = P_CON_SHIEN_KUBUN_SENTAKUNASHI Then %> selected <% end if %>></option>
	            <option value="0" <% If apintShienKubun_Ikkatsu = P_CON_SHIEN_KUBUN_TAISHOGAI Then %> selected <% end if %>>対象外</option>
	            <option value="5" <% If apintShienKubun_Ikkatsu = P_CON_SHIEN_KUBUN_KOTEI Then %> selected <% end if %>>定量(固定)</option>
	            <option value="1" <% If apintShienKubun_Ikkatsu = P_CON_SHIEN_KUBUN_RENDO Then %> selected <% end if %>>定量(売上連動)</option>
	            <option value="2" <% If apintShienKubun_Ikkatsu = P_CON_SHIEN_KUBUN_YOSOKU Then %> selected <% end if %>>使用量予測</option>
            </select>	    
        </td>
        <td colspan="2" style="vertical-align:middle;">
            <img src="<% = G_CON_IMG_BTN_ALLSETTING %>" id="imgIkkatsu_Settei" class="left" style="margin-top: 10px;"
                alt="一括設定" title="一括設定" onclick="asReDisplay_MeisaiSearch_Jisseki(this);" />
        </td>
        <td style="vertical-align:middle;">
            <img src="<% = G_CON_IMG_BTN_ALL_REFLECTION %>" id="imgIkkatsu_Hanei" class="right" style="margin-top: 10px;"
                alt="一括反映" title="一括反映" onclick="asReDisplay_MeisaiSearch_Jisseki(this);" />
        </td>
    </tr>
<% End If %>
<tr>
    <td colspan="4"></td>
    <td colspan="6" style="line-height:16px;">
        単価単位＝棚卸時に利用する単位<br/>
        発注単位＝発注時に利用する単位
    </td>
    <td align="right" style="line-height:16px;" valign="bottom" colspan="3" nowrap>
    ※基準日数<%=apKijunNissu%>日あたりの数量を表示<br/>
    ※発注単位の定量数＝単価単位の定量数／発注入数
    </td>
</tr>

<tr>
	<td class="cell_header cell_center" width="100px" rowspan="2" nowrap>食材コード</td>
	<td class="cell_header cell_center" width="310px" rowspan="2" nowrap>食材名称</td>
	<td class="cell_header cell_center" width="100px" rowspan="2" nowrap>規格</td>
	<td class="cell_header cell_center" width="130px" rowspan="2" nowrap>発注支援方式</td>
	<td class="cell_header cell_center" colspan="6" nowrap>単価単位</td>
	<td class="cell_header cell_break_level1 cell_center" colspan="3" nowrap>発注単位</td>

</tr>
<tr>
	<td class="cell_header cell_field_orange cell_center" width="55px" style="color:white;" nowrap>
        <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'JitsuShiyoryo')">
            実使用量
        </span>
	</td>
	<td class="cell_header cell_field_orange cell_center" width="40px" style="color:white;" nowrap>
        <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'Keisanchi')">
            計算値
        </span>	
	</td>
	<td class="cell_header cell_field_orange cell_center" width="80px" style="color:white;" nowrap>
        <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'Teiryosu')">
            定量数
        </span>		
	</td>
	<td class="cell_header cell_field_orange cell_center" width="70px" style="color:white;" nowrap>
        <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'GenzaiSetteichi')">
            現在設定値
        </span>		
	</td>
	<td class="cell_header cell_field_orange cell_center" width="70px" style="color:white;" nowrap>単位</td>
	<td class="cell_header cell_field_orange cell_center" width="60px" style="color:white;" nowrap>単価</td>
	<td class="cell_header cell_field_Blue cell_center" width="70px" nowrap>入数</td>
	<td class="cell_header cell_field_Blue cell_center" width="70px" nowrap>定量数</td>
	<td class="cell_header cell_field_Blue cell_center" width="70px" nowrap>単位</td>

</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'*              : Rev 15.6.5 No.15_020 食材管理設定項目追加 対応 by 藤本
'************************************************************************
	Const IDX_SHOKUZAI_CODE			= 0
	Const IDX_SHOKUZAI_NAME			= 1
	Const IDX_KIKAKU			    = 2
	Const IDX_SHIEN_KUBUN			= 3
	Const IDX_TEIRYO			    = 4
	Const IDX_TANKATANI		        = 5
	Const IDX_HACCHU_IRISU			= 6
	Const IDX_HACCHU_TANI			= 7

	Const IDX_JITSUSHIYORYO			= 9
	Const IDX_KEISANCHI			    = 10
	Const IDX_GENZAICHI			    = 11
	Const IDX_MEISAI_FLG			= 12
	Const IDX_TEIRYO_HACCHU_TANNI	= 13
	Const IDX_TANKA 		        = 14

	Dim xKubun          '発注支援方式
	Dim xMeisai_disp    '明細フラグ（0：実績元にある食材 / 1：実績元にない食材）
	Dim xJitsushiyoryo  '実使用量
	Dim xKeisanchi      '計算値
	Dim xMeisai_Flg     '明細フラグ（0：実績元にある食材 / 1：実績元にない食材 or実績元にあるけどマイナス値の食材）

	xKubun = cint(aparrRecordTbl(IDX_SHIEN_KUBUN, vIdx))

    Dim xTeiryoSuClass      '定量数クラス
    Dim xTeiryoSuDisabled   '定量数Disabled
    Dim xTeiryoSuValue      '定量数値
    
    Dim xHacchuTanniDisableColorClass  '発注単位(定量数・単位)セルのDisable
    
    Select Case xKubun
    Case 1,5 '定量(固定)、定量(売上連動)の場合
        xTeiryoSuClass = ""
        xTeiryoSuDisabled = ""
        xTeiryoSuValue = aparrRecordTbl(IDX_TEIRYO_HACCHU_TANNI, vIdx)
        
         '明細フラグ
        If (cint(aparrRecordTbl(IDX_MEISAI_FLG, vIdx)) = 0) Then
        '0：実績元にある食材
            xMeisai_disp = "visible;"
        Else
        '1：実績元にない食材
            xMeisai_disp = "hidden;"
        End If       
        xHacchuTanniDisableColorClass = ""
    Case Else
        '定量以外は定量数は無効にする
        xTeiryoSuClass = "txtDisabled"
        xTeiryoSuDisabled = "disabled"
        xTeiryoSuValue = aparrRecordTbl(IDX_TEIRYO_HACCHU_TANNI, vIdx)
        xMeisai_disp = "hidden;"
        xHacchuTanniDisableColorClass = "cell_field_gray"
    End Select
    
     '明細フラグ
    If (cint(aparrRecordTbl(IDX_MEISAI_FLG, vIdx)) = 0) Then
    '0：実績元にある食材
   
        If (apintUriageNissu = 0) Then
            xJitsushiyoryo = 0
        Else
            '実使用量 / 売上日数 * 基準日数
            xJitsushiyoryo = FormatNumber(Ccur(aparrRecordTbl(IDX_JITSUSHIYORYO, vIdx)) / Cint(apintUriageNissu) * Cint(apKijunNissu),3,-1,0,-1)
        End If
        
        If (Clng(aparrRecordTbl(IDX_KEISANCHI, vIdx)) >= 0) Then
            xKeisanchi = aparrRecordTbl(IDX_KEISANCHI, vIdx)
            xMeisai_Flg = 0
        Else
            xKeisanchi = ""
            xMeisai_disp = "hidden;"
            xMeisai_Flg = 1
        End If
        
    Else
    '1：実績元にない食材
        xJitsushiyoryo = ""
        xKeisanchi = ""
        xMeisai_Flg = 1
    End If       

    
%>
<tr>
    <!-- 食材コード -->
	<td class="cell_field cell_left" nowrap>
		<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>
		<input type="hidden" id="strShokuzaiCode_<% = vIdx %>" value="<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>" />
	</td>
	<!-- 食材名称 -->
	<td class="cell_field cell_left" nowrap>
	    <% = aparrRecordTbl(IDX_SHOKUZAI_NAME, vIdx) %>
	</td>
	<!-- 規格 -->
	<td class="cell_field cell_left" nowrap>
	    <% = aparrRecordTbl(IDX_KIKAKU, vIdx) %>
	</td>
	<!-- 発注支援方式 -->
	<td class="cell_field cell_center" nowrap>
		<select id="intShienKubun_<%=vIdx%>" class="clsShienKubun">
		    <option value="0" <% If xKubun = 0 Then %> selected <% end if %>>対象外</option>
		    <option value="5" <% If xKubun = 5 Then %> selected <% end if %>>定量(固定)</option>
		    <option value="1" <% If xKubun = 1 Then %> selected <% end if %>>定量(売上連動)</option>
		    <option value="2" <% If xKubun = 2 Then %> selected <% end if %>>使用量予測</option>
		</select>
	</td>
	<!-- 実使用量 -->
	<td class="cell_field cell_right" nowrap>
	    <% = xJitsushiyoryo %>
	</td>	
	<!-- 計算値 -->
	<td class="cell_field cell_right" nowrap>
	    <span id="idKeisanchi_<%=vIdx%>">
	        <% = xKeisanchi %>
	    </span>	
	</td>	
	<!-- ○日あたりの定量 -->
	<td class="cell_field cell_center" nowrap>
	    <span id="idYajirushi_<%=vIdx%>" class="forLinkText" style="visibility:<%=xMeisai_disp%>" onclick="asSetTeiryosu(<%=vIdx%>);">
	        →
	    </span>　
		<input type="text" id="txtTeiryo_<% = vIdx %>" class="txtNum6 <%=xTeiryoSuClass%> clsTeiryo_syokuzai_<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>" <%=xTeiryoSuDisabled%> maxlength="6"
		 value="<% = xTeiryoSuValue %>"  onChange="asTeiryoChange_HacchuTanniCalc(this.id);"  />
		 <input type="hidden" id="hidMeisaiFlg_<% = vIdx %>" value="<% = xMeisai_Flg %>" />
          <% If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_TABLET Then %>
                <button type='button' class='btnPlus clsTeiryo_syokuzai_<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>'  style='background-color:lightgray;' id="btnPlusTeiryo_<% = vIdx %>"
                 <%=xTeiryoSuDisabled%> onClick="asBtnPlusMinusTapped('txtTeiryo_<%=vIdx%>',1,0);asTeiryoChange_HacchuTanniCalc('txtTeiryo_<%=vIdx%>');"><span style="color:green">＋</span></button>
                <button type='button' class='btnMinus clsTeiryo_syokuzai_<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>' style='background-color:lightgray;' id="btnMinusTeiryo_<% = vIdx %>"
                 <%=xTeiryoSuDisabled%> onClick="asBtnPlusMinusTapped('txtTeiryo_<%=vIdx%>',-1,0);asTeiryoChange_HacchuTanniCalc('txtTeiryo_<%=vIdx%>');"><span style="color:red">－</span></button>
          <% End If %>
	</td>
	<!-- 現在設定値 -->
	<td class="cell_field cell_right" nowrap>
	    <% = aparrRecordTbl(IDX_GENZAICHI, vIdx) %>
	</td>
	<!-- 単価単位 -->
	<td class="cell_field cell_center" nowrap>
	    <% = aparrRecordTbl(IDX_TANKATANI, vIdx) %>
	</td>
	<!-- 単価 -->
	<td class="cell_field cell_right" nowrap>
	    <% = FormatNumber(CLng(aparrRecordTbl(IDX_TANKA, vIdx)),False,True,False,True) %>
	</td>
	<!-- 発注入数 -->
	<td class="cell_field cell_right" nowrap>
		<% = afFormatDecimal(aparrRecordTbl(IDX_HACCHU_IRISU, vIdx),3) %>
	</td>
	<!-- 定量数(発注単位) -->
	<td class="cell_field cell_right <% = xHacchuTanniDisableColorClass %> clsHacchuTeiryo_syokuzai_<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>" id="tdTeiryosu_HacchuTanni_<% = vIdx %>" nowrap>
		<span id="lblTeiryosu_HacchuTanni_<% = vIdx %>" class="clsTeiryoHacchuTanni_syokuzai_<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>"><% = aparrRecordTbl(IDX_TEIRYO, vIdx) %></span>
		<input type="hidden" id="hidTeiryosu_HacchuTanni_<% = vIdx %>" class="clshidTeiryoHacchuTanni_syokuzai_<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>" value="<% = aparrRecordTbl(IDX_TEIRYO, vIdx) %>">
	</td>
	<!-- 発注単位 -->
	<td class="cell_field cell_center" id="tdHacchuTanni_<% = vIdx %>"  nowrap>
		<% = aparrRecordTbl(IDX_HACCHU_TANI, vIdx) %>
	</td>
	<input type="hidden" id="hidHacchuIrisu_<% = vIdx %>" value="<% = afFormatDecimal(aparrRecordTbl(IDX_HACCHU_IRISU, vIdx),3) %>" />
	<input type="hidden" id="hidPatternCd_<% = vIdx %>" value="0" /><!-- ﾊﾟﾀｰﾝCD用hidden -->
</tr>
<%
End Sub

Sub asCreateHtml_AnzenData()
'************************************************************************
'*  関数名      : Sub asCreateHtml_AnzenData()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************

Dim xValue

    If (Cint(apintAnzenchi) = 0) Then
        xValue = ""
    Else
        xValue = apintAnzenchi
    End If
    
%>
<div id="divResult_Anzen">
    <!-- 安全値 -->
    <input type="text" id="idAnzenchi" class="txtAlphabet txtNum3" maxlength="2"
     value="<% = xValue %>" />
    <!-- 安全区分 -->   
       <select id="idAnzenKbn" class="selNum3">
            <option value="<% = G_CON_ANZEN_DAY %>" <% If Cint(apintAnzenKbn) = G_CON_ANZEN_DAY Then %> selected <% end if %>>日</option>
            <option value="<% = G_CON_ANZEN_RATE %>" <% If Cint(apintAnzenKbn) = G_CON_ANZEN_RATE Then %> selected <% end if %>>％</option>
        </select>         

</div>
<%
End Sub

Sub asCreateHtml_TaishoKikan()
'************************************************************************
'*  関数名      : Sub asCreateHtml_TaishoKikan()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
%>
<div id="divResult_Kikan">
    <select id="dateDateFrom_Y" aspitdate="true" onchange="asSetWeekName_From();">
        <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateDateFrom), "") %>
    </select>年
    <select id="dateDateFrom_M" aspitdate="true" onchange="asSetWeekName_From();">
        <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateDateFrom), "") %>
    </select>月
    <select id="dateDateFrom_D" aspitdate="true" onchange="asSetWeekName_From();">
        <% Call csMakeNumberList(1, 31, 2, cfDay(apdateDateFrom), "") %>
    </select>日
    <span id="dateDateFrom_W">　</span>
    <img name="imgDateFrom_Calender" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
    ～　
    <select id="dateDateTo_Y" aspitdate="true" onchange="asSetWeekName_To();">
        <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateDateTo), NULL) %>
    </select>年
    <select id="dateDateTo_M" aspitdate="true" onchange="asSetWeekName_To();">
        <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateDateTo), NULL) %>
    </select>月
    <select id="dateDateTo_D" aspitdate="true" onchange="asSetWeekName_To();">
        <% Call csMakeNumberList(1, 31, 2, cfDay(apdateDateTo), NULL) %>
    </select>日
    <span id="dateDateTo_W">　</span>
    <img name="imgDateTo_Calender" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
</div>
<%
End Sub
%>
<%
Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% = apintResultCode %>" />
<%	
End Sub
%>
<%
Sub asCreateHtml_TanaoroshiCheck_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_TanaoroshiCheck_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'************************************************************************
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidTanaoroshiCheckResult" value="<% = apintResultCode %>" />
<%	
End Sub
%>



