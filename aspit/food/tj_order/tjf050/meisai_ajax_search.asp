<%@ Language=VBScript %>
<% Option Explicit %>
<%
'<!-- meisai_ajax_search.asp -->
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/shiiresaki_haisou_pattern/ShiiresakiHaisouPatternSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kamoku/KamokuSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kamoku/KamokuSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql_shokuzai.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/maintenance_vbs.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tjf050/const.asp"-->
<!--#INCLUDE FILE="../tjf050/default_vbs.asp"-->
<!--#INCLUDE FILE="../tjf050/meisai_vbs.asp"-->
<!--#INCLUDE FILE="../tjf050/meisai_ajax_search_html.asp"-->
<!--#INCLUDE FILE="../tjf050/meisai_ajax_search_html_tablet.asp"-->
<!--#INCLUDE FILE="../tjf050/meisai_ajax_search_html_smartphone.asp"-->

<!--#INCLUDE FILE="../../../food/common_t/vbs_order.asp"-->
<%

'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理(初期画面、複写画面共通)
'*  備考        : 
'*  更新履歴    : Rev 14.3.17  新規作成 by 内田
'*              : Rev 14.7.24  ActionLog出力の障害対応 by 内田
'*              : Rev 14.10.22 MonitorLog出力 by 西野
'*              : Rev 14.12.3  発注区分対象追加対応 by 藤本
'*              : Rev 16.5.19  No.16_007 ホンダ開発(#208) by 藤本
'*              : Rev 17.5.22  相場品のマスタ単価を反映しないよう修正 by 末永
'*              : Rev 18.4.22  No.17_081 新サーバー移行作業 レスポンス改善 by 鈴木
'*              : Rev 18.4.23  No.17_081 新サーバー移行作業 レスポンス改善（追加対応） by 鈴木
'*              : Rev 18.5.7   マスタ単価反映のレスポンス改善 by 鈴木
'*              : Rev 18.5.11  レスポンス改善(help-2511) by 末永
'************************************************************************
	'■変数宣言
	Dim xintHiduke              '日付指定
    Dim xstrHidukeLbl           '指定日ラベル
	Dim xintShiteiDate_Kikan    '指定日検索期間(1:単日指定 2:範囲指定)
	Dim xstrStartDate           '指定日(From)
	Dim xstrEndDate             '指定日(To)
    Dim xlngKigyoCD             '企業CD
	Dim xstrKigyoNm             '企業名称
	Dim xstrTenpoCD             '店舗CD
    Dim xstrTenpoNm             '店舗名称
	Dim xintKamokuCD			'科目CD
	Dim xstrKamokuNm			'科目名称
	Dim xintHaisoPatternCD      '配送パターンCD
	Dim xstrHaisoPatternNm		'配送パターン名称
	Dim xintDenpyoType          '検索伝票番号種類(0:企業伝票番号 1:仕入先伝票番号)
	Dim xintDenpyoFlg		    '伝票番号検索指定
	Dim xlngDenpyoNo_From		'伝票番号(FROM)
	Dim xlngDenpyoNo_To		    '伝票番号(TO)
	Dim xstrDenpyoNo		    '伝票番号(複数指定)    
    Dim xintSoftoMeritUseFlg    'ソフトメリット対応ﾌﾗｸﾞ(発注書兼納品書番号の表示ﾌﾗｸﾞ)
	Dim xintHacchushoKenNohinshoNoKubun		'発注書兼納品書番号検索指定
	Dim xlngHacchushoKenNohinshoNo_From		'発注書兼納品書番号(FROM)
	Dim xstrHacchushoKenNohinshoNo		    '発注書兼納品書番号(複数指定)
	Dim xintTankaSai			'単価差異
	Dim xintTekiyo			    '摘要
	Dim xintBiko                '備考
    Dim xintBikoWordKubun       '備考(文言検索)区分値
	Dim xstrBikoWord            '備考(文言検索)検索文言
	Dim xintHacchuKbn           '発注区分対象
    Dim xstrChkDenpyoNo         '出荷確定されている伝票番号(カンマ区切り)
    Dim xstrDispDenpyoNo        '画面に表示されている伝票番号(カンマ区切り)

	Dim xintTekiyoFlg			'摘要非表示フラグ(0:非表示 1:表示)
	Dim xintBikoFlg             '備考非表示フラグ(0:非表示 1:表示)
	Dim xintHacchuKbnFlg		'発注区分対象表示フラグ(0:非表示 1:表示)
	Dim xintPickingbiFlg        'ﾋﾟｯｷﾝｸﾞ日非表示フラグ(0:非表示 1:表示)

    Dim xDenpyoSeigyoKbn        '伝票制御区分             
    Dim xintShoriMode           '0:検索実行 1:ページ遷移 2:マスタ単価反映 3:伝票検索実行

    Dim xTankaHaneiList()       'マスタ単価反映対象リスト
    Dim xTankaHaneiCnt          'マスタ単価反映対象件数
    Dim xstrTankaHanei

    Dim xstrShiteiDate_Jyoken   '検索条件部の指定年月日+曜日
    Dim xSearchKigyoDenpyoNo    '伝票表示で検索した企業伝票番号

    Dim xstrAllKigyoCD          'リスト内全企業CD(カンマ区切り)

	Dim aplngDispPage			'表示のページ数
	Dim aplngMeisaiDispCnt		'表示件数（明細セレクト）
	Dim aparrDisplayCount(6)	'表示件数セレクト
	aparrDisplayCount(0) = 5
	aparrDisplayCount(1) = 10
	aparrDisplayCount(2) = 15
	aparrDisplayCount(3) = 20
	aparrDisplayCount(4) = 25
	aparrDisplayCount(5) = 50
	aparrDisplayCount(6) = 100

	Dim apintMeisaiAllCnt       '明細全件数
	Dim xListCnt                'レコード件数
	Dim apListTbl()			    '結果が格納される配列
	Dim xEigyoshoDispFlg        '営業所列非表示フラグ(0:非表示 1:表示)
    
    Dim xintPageHoukou          'ページ遷移方向(0:初回 1:次ページ 2:前ページ)
    Dim apintRcdNumber          '検索開始レコード位置(初回0)
    
	Dim objBASP
	Dim xParameterList
	Dim xTemp()
	Dim xIdx

	Dim xObjSelectItem
    'サブクエリの準備
	Set xObjSelectItem = New Argument_TenpoShiyoShokuzai
    xObjSelectItem.Select_KigyoItem = True
	xObjSelectItem.Select_ShiiresakiItem = True
	xObjSelectItem.Select_BaikaItem = True
    
On Error Resume Next
	'--------------------------------------------------
	' POSTされた値を取得
	'--------------------------------------------------
On Error GoTo 0

    Call csMonitorLog("meisai_ajax_search.asp", "START")

	Call asRequestDataSet()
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
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asMeisai_Search_ajaxMain()
	
	Set xObjSelectItem = Nothing
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	Select Case apintResult
	Case P_CON_MEISAI_RESULT_ERROR		'エラー発生
		Response.Write("err")
		
	Case P_CON_MEISAI_RESULT_DATA_NONE	'検索結果無し
		Response.Write("data_none")
		
	Case P_CON_MEISAI_RESULT_NO_SELECT  '出荷確定対象なし
		Response.Write("no_select")
	
	Case P_CON_MEISAI_RESULT_KAIKAKE_SHIME  '買掛締済
		Response.Write("kaikake_shime")
	
	Case P_CON_MEISAI_RESULT_SUCCESS	'検索成功
        If xintShoriMode <> 3  Then
            '検索実行時
            If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
    		    Call asCreateHtml_Meisai_Search_SmartPhone()
            ElseIf cfEqDeviceType(G_CON_DEVICE_TABLET) Then
    		    Call asCreateHtml_Meisai_Search_Tablet()
            Else
    		    Call asCreateHtml_Meisai_Search()
            End If
        Else
            '伝票検索時は企業伝票番号を返す
            Response.Write(xSearchKigyoDenpyoNo)
        End If
	End Select

	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	Call csMonitorLog("meisai_ajax_search.asp", "END" & vbCrLf)

Sub asRequestDataSet
'************************************************************************
'*	関数名		: Sub asRequestDataSet
'*	機能概要	: 変数に値をセット
'*  引数        : 無し
'*  備考        : JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
'*  更新履歴    : Rev 14.3.17  新規作成 by 内田
'*              : Rev 16.5.19  No.16_007 ホンダ開発(#208) by 藤本
'************************************************************************
	Dim xstrRequest
	
	Call csMonitorLog("meisai_ajax_search.asp", "asRequestDataSet")
	
	'----------------------------------------------
	'　セッション/システム値/初期値を取得
	'----------------------------------------------
	apstrSessionID		= Session.SessionID
	apintFcMode			= cfRequestToCLng("intFcMode", 0)
	apstrLogName        = cfRequestToCStr("strLogName")
	apstrSysDate        = cfSetDatetime()
	apstrKitenDay       = cfRequestToCStr("strKitenDay")
    apintResult         = P_CON_MEISAI_RESULT_SUCCESS

    xintShoriMode       = cfRequestToCLng("intShoriMode", 0)
    
	Set objBASP = Server.CreateObject("BASP21")
	
	If xintShoriMode <> 3 Then
        '検索実行
        If xintShoriMode = 0 Then
    	    apstrSysDate        = cfSetDatetime()
	    Else
	        apstrSysDate        = cfRequestToCStr("strSysDate")
	    End If

        xintHiduke          = cfRequestToCLng("intHiduke", 0)
        xstrHidukeLbl       = cfRequestToCStrWithBASP("strHidukeLbl", objBASP)
    	xintShiteiDate_Kikan = cfRequestToCLng("intShiteiDate_Kikan", 0)
    	xstrStartDate       = cfRequestToCStr("strStartDate")
    	xstrEndDate         = cfRequestToCStr("strEndDate")
        xlngKigyoCD         = cfRequestToCLng("lngKigyoCD", 0)
        xstrTenpoCD         = cfRequestToCStr("strTenpoCD")
        xintKamokuCD        = cfRequestToCLng("intKamokuCD", 0)
	    xintHaisoPatternCD  = cfRequestToCLng("intHaisoPatternCD", 0)
	    xintDenpyoType      = cfRequestToCLng("intDenpyoType", 0)
	    xintDenpyoFlg       = cfRequestToCLng("intDenpyoFlg", 0)
	    xlngDenpyoNo_From   = cfRequestToCLng("lngDenpyoNo_From", 0)
	    xlngDenpyoNo_To     = cfRequestToCLng("lngDenpyoNo_To", 99999999)
	    xstrDenpyoNo        = cfRequestToCStr("strDenpyoNo")
        xintSoftoMeritUseFlg = cfRequestToCLng("intSoftoMeritUseFlg", 0)
	    xintHacchushoKenNohinshoNoKubun   = cfRequestToCLng("intHacchushoKenNohinshoNoKubun", 0)
	    xlngHacchushoKenNohinshoNo_From   = cfRequestToCCur("lngHacchushoKenNohinshoNo_From", 0)
	    xstrHacchushoKenNohinshoNo        = cfRequestToCStr("strHacchushoKenNohinshoNo")
	    xintTekiyo          = cfRequestToCLng("intTekiyo", 0)
	    xintBiko            = cfRequestToCLng("intBiko", 0)
	    xintHacchuKbn       = cfRequestToCLng("intHacchuKbn",0)
	    xintTekiyoFlg       = cfRequestToCLng("intTekiyoFlg", 0)
	    xintBikoFlg         = cfRequestToCLng("intBikoFlg", 0)
        xintBikoWordKubun   = cfRequestToCLng("intBikoWordKubun", 0)
        xstrBikoWord        = cfRequestToCStrWithBASP("strBikoWord", objBASP)
		xintHacchuKbnFlg	= cfRequestToCLng("intHacchuKbnFlg" , 0)
	    xintPickingbiFlg    = cfRequestToCLng("intPickingbiFlg", 0)
	    xintTankaSai        = cfRequestToCLng("intTankaSai", 0)
	    aplngDispPage		= cfRequestToCLng("lngDispPage", 0)			'-- 表示のページ数
	    aplngMeisaiDispCnt	= cfRequestToCLng("lngMeisaiDispCnt", 0)	'-- 表示件数（明細セレクト）
	    xintPageHoukou      = cfRequestToCLng("intPageHoukou", 0)		'-- ページ遷移方向
        apintRcdNumber      = cfRequestToCLng("intRcdNumber", 0)		'-- 検索開始レコード位置
        xEigyoshoDispFlg    = cfRequestToCLng("intEigyoshoDispFlg", 0)
        '企業名称
	    If xlngKigyoCD = 0 then
            xstrKigyoNm         = "選択無し"
        Else
    	    xstrKigyoNm         = cfRequestToCStrWithBASP("strKigyoNm", objBASP)
        End If
        '店舗名称
	    If xstrTenpoCD = 0 then
            xstrTenpoNm         = "選択無し"
        Else
    	    xstrTenpoNm         = cfRequestToCStrWithBASP("strTenpoNm", objBASP)
        End If
        '科目名称
	    If xintKamokuCD = 0 then
            xstrKamokuNm        = "選択無し"
        Else
    	    xstrKamokuNm        = cfRequestToCStrWithBASP("strKamokuNm", objBASP)
        End If
        '配送パターン名称
        If xintHaisoPatternCD = -999 Then
    	    xstrHaisoPatternNm  = "選択無し"
        Else
    	    xstrHaisoPatternNm  = cfRequestToCStrWithBASP("strHaisoPatternNm", objBASP)
        End If

        '日付
        xstrShiteiDate_Jyoken = Left(xstrStartDate, 4) & "年" & Mid(xstrStartDate, 6, 2) & "月" & Right(xstrStartDate, 2) & "日("
        xstrShiteiDate_Jyoken = xstrShiteiDate_Jyoken & afSelected_YobiGet(Weekday(xstrStartDate)) & ")"
        If xintShiteiDate_Kikan = P_CON_KIKAN_RANGE Then
            xstrShiteiDate_Jyoken = xstrShiteiDate_Jyoken & "　～　"
            xstrShiteiDate_Jyoken = xstrShiteiDate_Jyoken & Left(xstrEndDate, 4) & "年" & Mid(xstrEndDate, 6, 2) & "月" & Right(xstrEndDate, 2) & "日("
            xstrShiteiDate_Jyoken = xstrShiteiDate_Jyoken & afSelected_YobiGet(Weekday(xstrEndDate)) & ")"
        End If

        '伝票番号の複数指定に空白行を削除
        xstrDenpyoNo = Replace(xstrDenpyoNo, " ", "")
        Do While InStr(xstrDenpyoNo, ",,") > 0
            xstrDenpyoNo = Replace(xstrDenpyoNo, ",,", ",")
        Loop
        If Left(xstrDenpyoNo, 1) = "," Then
            xstrDenpyoNo = Right(xstrDenpyoNo, Len(xstrDenpyoNo) - 1)
        End If
        If Right(xstrDenpyoNo, 1) = "," Then
            xstrDenpyoNo = Left(xstrDenpyoNo, Len(xstrDenpyoNo) - 1)
        End If

        '発注書兼納品書番号の複数指定に空白行を削除
        xstrHacchushoKenNohinshoNo = Replace(xstrHacchushoKenNohinshoNo, " ", "")
        Do While InStr(xstrHacchushoKenNohinshoNo, ",,") > 0
            xstrHacchushoKenNohinshoNo = Replace(xstrHacchushoKenNohinshoNo, ",,", ",")
        Loop
        If Left(xstrHacchushoKenNohinshoNo, 1) = "," Then
            xstrHacchushoKenNohinshoNo = Right(xstrHacchushoKenNohinshoNo, Len(xstrHacchushoKenNohinshoNo) - 1)
        End If
        If Right(xstrHacchushoKenNohinshoNo, 1) = "," Then
            xstrHacchushoKenNohinshoNo = Left(xstrHacchushoKenNohinshoNo, Len(xstrHacchushoKenNohinshoNo) - 1)
        End If

        'ページ遷移、マスタ単価反映処理
        If xintShoriMode = 1 or xintShoriMode = 2 Then
            xstrChkDenpyoNo         = cfRequestToCStr("strChkDenpyoNo")
            xstrDispDenpyoNo        = cfRequestToCStr("strDispDenpyoNo")
        End If

    Else
        '伝票検索実行
        xlngKigyoCD         = cfRequestToCLng("lngKigyoCD", 0)
	    xintDenpyoType      = cfRequestToCLng("intDenpyoType", 0)
	    xlngDenpyoNo_From   = cfRequestToCLng("lngDenpyoNo_From", 0)
    End If

	Set objBASP = Nothing

End Sub

	
Sub asMeisai_Search_ajaxMain()

    Call csMonitorLog("meisai_ajax_search.asp", "asMeisai_Search_ajaxMain")

    If xintShoriMode <> 3 Then
        '検索実行orマスタ単価反映処理orページ遷移
        
       Select Case xintShoriMode
        Case 1  'ページ遷移時のみ
            '----------------------------------------------
            '　マスタ単価反映対象更新処理
            '----------------------------------------------
            If Not (afWKKoushin()) Then 
                Exit Sub
            End if
            
        Case 2  'マスタ単価反映処理
            '----------------------------------------------
            '　マスタ単価反映対象更新処理
            '----------------------------------------------
            If Not (afWKKoushin()) Then 
                Exit Sub
            End if
        
            '----------------------------------------------
            '　マスタ単価反映対象件数取得処理
            '----------------------------------------------
            If Not (afChkKoushin()) Then 
                Exit Sub
            End if

            If xTankaHaneiCnt = 0 Then
                'マスタ単価反映対象がない場合(レアケースだが一応チェック)
                apintResult = P_CON_MEISAI_RESULT_NO_SELECT
                Exit Sub
            End If

            '----------------------------------------------
            '　マスタ単価反映処理
            '----------------------------------------------
            If Not (afMstTanakaHanei()) Then 
                Exit Sub
            End if
            
            '作成日時をリセット
    	    apstrSysDate = cfSetDatetime()
    	    
        End Select

        Select Case xintShoriMode
        Case 0, 2   '検索実行、ﾏｽﾀ単価反映処理のみ
            '----------------------------------------------
            '　WJ_出荷確定一覧作成処理
            '----------------------------------------------
            If Not (afInsertWKData()) Then 
                Exit Sub
            End if
        End Select

        '----------------------------------------------
        '　マスタ単価反映対象件数取得処理
        '----------------------------------------------
        If Not (afChkKoushin()) Then 
            Exit Sub
        End if

        '----------------------------------------------
        '　明細表示データ取得処理
        '----------------------------------------------
        If Not (afSelectWKData()) Then 
            Exit Sub
        End if
        
    Else
        '伝票検索実行
        If Not (afSearchDenpyoSQL()) Then 
            Exit Sub
        End If
    End If

	apintResult = P_CON_MEISAI_RESULT_SUCCESS
	
End Sub

Function afInsertWKData()
'************************************************************************
'*	関数名		: Function afInsertWKData()
'*	機能概要	: 明細取得SQLの作成
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.3.17  新規作成 by 内田
'*              : Rev 14.7.25  タイムアウトエラー対応 by tamura
'*              : Rev 16.5.19  No.16_007 ホンダ開発(#208) by 藤本
'*              : Rev 18.5.11  レスポンス改善(help-2511) by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xInsCnt
    Dim xUpdCnt
    Dim xDelCnt
    Dim xIdx
    Dim xTempArr
    Dim xKensakuDenpyoType

	afInsertWKData = False
	Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData1")
	Set xParameterList = New ParameterList

	objConn.BeginTrans			'トランザクション

	'WJ_出荷確定一覧削除
	xSql = ""
	xSql = xSql & "DELETE FROM WJ_出荷確定一覧 "
    xSql = xSql & "WHERE SESSIONID = ? "
    xSql = xSql & "  AND 作成日時 = ? "
    Call xParameterList.AddVarchar(apstrSessionID, 20)	            'SessionID…Varchar(20)
    Call xParameterList.AddVarchar(apstrSysDate, 19)	            '更新日付…Varchar(19)
    
    Call csSQLMonitorLog("meisai_ajax_search.asp", "afInsertWKData", xSql, xParameterList)
    'DELETE実行
    If Not cfExecSql_Param(xSql, xParameterList, xDelCnt, "afInsertWKData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResult = P_CON_MEISAI_RESULT_ERROR
        Set xParameterList = Nothing
        objConn.RollbackTrans           'ロールバック
        Exit Function
    Else
        xParameterList.Clear()
    End If
    
    Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData2")

	'WJ_出荷確定一覧登録処理
	xSql = ""
	xSql = xSql & "INSERT INTO WJ_出荷確定一覧"
	xSql = xSql & " (SESSIONID "
	xSql = xSql & " ,作成日時 "
	xSql = xSql & " ,ﾏｽﾀ単価反映ﾌﾗｸﾞ "
	xSql = xSql & " ,ﾏｽﾀ単価差異 "
	xSql = xSql & " ,摘要 "
	xSql = xSql & " ,企業伝票番号 "
	xSql = xSql & " ,伝票区分 "
	xSql = xSql & " ,出荷日 "
	xSql = xSql & " ,企業CD "
	xSql = xSql & " ,企業名 "
	xSql = xSql & " ,店舗CD "
	xSql = xSql & " ,店舗名 "
	xSql = xSql & " ,部門CD "
	xSql = xSql & " ,部門名 "
	xSql = xSql & " ,仕入先CD "
	xSql = xSql & " ,仕入先名 "
	xSql = xSql & " ,出荷金額 "
	xSql = xSql & " ,自社伝票番号 "
	xSql = xSql & " ,仕入伝票備考 "
	xSql = xSql & " ,売上伝票備考 "
	xSql = xSql & " ,在庫管理制御ﾌﾗｸﾞ "
	xSql = xSql & " ,買掛締制御ﾌﾗｸﾞ "
	xSql = xSql & " ,伝票制御ﾌﾗｸﾞ "
	xSql = xSql & " ,ﾋﾟｯｷﾝｸﾞ日 "
	xSql = xSql & " ,伝票起票 "
	xSql = xSql & " ,配送ﾊﾟﾀｰﾝ名 "
	xSql = xSql & " ,営業所名 "
	xSql = xSql & " ,発注区分対象 "
	xSql = xSql & " ,発注書兼納品書番号 "
	xSql = xSql & ") "
	xSql = xSql & "SELECT "
	xSql = xSql & "  ? "
	xSql = xSql & " ,? "
    Call xParameterList.AddVarchar(apstrSessionID, 20)	            'SessionID…Varchar(20)
    Call xParameterList.AddVarchar(apstrSysDate, 19)	            '更新日付…Varchar(19)
	xSql = xSql & " ,0 AS ﾏｽﾀ単価反映ﾌﾗｸﾞ "

    'ﾏｽﾀ単価差異は後で更新
    xSql = xSql & " ,0 AS ﾏｽﾀ単価差異 "

	xSql = xSql & " ,S_売上伝票HF.摘要設定 "
	xSql = xSql & " ,S_売上伝票HF.企業伝票番号 "
	xSql = xSql & " ,S_売上伝票HF.伝票区分 "
	xSql = xSql & " ,S_売上伝票HF.出荷日 "
	xSql = xSql & " ,S_売上伝票HF.企業CD "
	xSql = xSql & " ,M_企業.企業略称 AS 企業名 "
	xSql = xSql & " ,S_売上伝票HF.店舗CD "
	xSql = xSql & " ,M_店舗.店舗名称 AS 店舗名 "
	xSql = xSql & " ,S_売上伝票HF.部門CD "
	xSql = xSql & " ,M_部門.部門名称 AS 部門名 "
	xSql = xSql & " ,S_売上伝票HF.仕入先CD "
	xSql = xSql & " ,M_企業仕入先.仕入先略称 AS 仕入先名 "
	xSql = xSql & " ,CASE WHEN S_売上伝票HF.伝票区分 = 1 "
	xSql = xSql & "     THEN S_売上伝票HF.伝票合計金額 * -1 "
	xSql = xSql & "     ELSE S_売上伝票HF.伝票合計金額 "
	xSql = xSql & "     END AS 出荷金額 "
	xSql = xSql & " ,CASE WHEN S_売上伝票HF.更新ﾌﾗｸﾞ = 9 "
	xSql = xSql & "     THEN '新規' "
	xSql = xSql & "     ELSE "
	xSql = xSql & "         CASE WHEN (S_売上伝票HF.発注日 = '' OR S_売上伝票HF.発注日 IS NULL) AND 仕入先企業伝票番号 <> 0 "
	xSql = xSql & "             THEN CONVERT(VARCHAR, 仕入先企業伝票番号) "
	xSql = xSql & "             ELSE '' "
	xSql = xSql & "             END "
	xSql = xSql & "     END AS 自社伝票番号 "
	xSql = xSql & " ,ISNULL(S_仕入伝票HF.備考, '') AS 仕入伝票備考 "
	xSql = xSql & " ,ISNULL(S_売上伝票HF.備考, '') AS 売上伝票備考 "
	xSql = xSql & " ,0 AS 在庫管理制御ﾌﾗｸﾞ "
	xSql = xSql & " ,CASE WHEN ISNULL(WK_最大買掛締.買掛締日, '') >= S_売上伝票HF.出荷日 "
	xSql = xSql & "     THEN 1 "
	xSql = xSql & "     ELSE 0 "
	xSql = xSql & "     END AS 買掛締制御ﾌﾗｸﾞ "
	xSql = xSql & " ,CASE WHEN (M_企業仕入先.伝票制御区分 = 0) "
	xStr = xStr & "         OR (M_企業仕入先.伝票制御区分 = 1 AND S_売上伝票HF.発注日 = '') "
	xStr = xStr & "         OR (M_企業仕入先.伝票制御区分 = 2 AND S_売上伝票HF.検品区分 = 0 AND S_売上伝票HF.発注日 = '') "
	xStr = xStr & "         OR (M_企業仕入先.伝票制御区分 = 3 AND S_売上伝票HF.検品区分 = 0) "
	xSql = xSql & "     THEN 0 "
	xSql = xSql & "     ELSE 1 "
	xSql = xSql & "     END AS 伝票制御ﾌﾗｸﾞ "
	xSql = xSql & " ,S_売上伝票ｻﾌﾞHF.ﾋﾟｯｷﾝｸﾞ日 "
	xSql = xSql & " ,CASE WHEN (S_売上伝票HF.発注日 = '' OR S_売上伝票HF.発注日 IS NULL) "
	xSql = xSql & "     THEN '新規' "
	xSql = xSql & "     ELSE '発注' "
	xSql = xSql & "     END AS 伝票情報 "
	xSql = xSql & " ,CASE WHEN S_売上伝票ｻﾌﾞHF.配送ﾊﾟﾀｰﾝCD = 0 "
	xSql = xSql & "     THEN '基本配送' "
	xSql = xSql & "     ELSE ISNULL(M_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝ名称, '') "
	xSql = xSql & "     END AS 配送ﾊﾟﾀｰﾝ名称 "
	xSql = xSql & " ,CASE WHEN S_売上伝票HF.仕入先営業所CD = ? THEN '' "
	xSql = xSql & "     WHEN S_売上伝票HF.仕入先営業所CD = 0 THEN '選択なし' "
	xSql = xSql & "     ELSE M_仕入先営業所.営業所略称 "
	xSql = xSql & "     END AS 営業所名 "
    Call xParameterList.AddNumeric(aplngEigyoshoCd, 8, 0)	'営業所CD:Numeric(8, 0)
	xSql = xSql & " ,IsNull(S_入出荷予定伝票ｻﾌﾞHF.追加配送区分,0) AS 発注区分対象 "
	xSql = xSql & " ,IsNull(売上伝票ｻﾌﾞMF.発注書兼納品書番号,0) AS 発注書兼納品書番号 "

	xSql = xSql & "FROM S_売上伝票HF "
	xSql = xSql & "LEFT JOIN M_企業 "
	xSql = xSql & "     ON  S_売上伝票HF.企業CD = M_企業.企業CD "
	xSql = xSql & "LEFT JOIN M_店舗 "
	xSql = xSql & "     ON S_売上伝票HF.企業CD = M_店舗.企業CD "
	xSql = xSql & "    AND S_売上伝票HF.店舗CD = M_店舗.店舗CD "
	xSql = xSql & "LEFT JOIN M_部門 "
	xSql = xSql & "     ON S_売上伝票HF.企業CD = M_部門.企業CD "
	xSql = xSql & "    AND S_売上伝票HF.店舗CD = M_部門.店舗CD "
	xSql = xSql & "    AND S_売上伝票HF.部門CD = M_部門.部門CD "
	xSql = xSql & "LEFT JOIN M_企業仕入先 "
	xSql = xSql & "     ON S_売上伝票HF.企業CD = M_企業仕入先.企業CD "
	xSql = xSql & "    AND S_売上伝票HF.仕入先CD = M_企業仕入先.仕入先CD "
    xSql = xSql & " LEFT LOOP JOIN M_仕入先営業所設定 WITH(NOLOCK) "
	xSql = xSql & "   ON M_仕入先営業所設定.企業CD = S_売上伝票HF.企業CD "
	xSql = xSql & "  AND M_仕入先営業所設定.仕入先CD = S_売上伝票HF.仕入先CD "
    xSql = xSql & "  AND M_仕入先営業所設定.店舗CD = S_売上伝票HF.店舗CD "
	xSql = xSql & "LEFT JOIN ( "
	xSql = xSql & "     SELECT "
	xSql = xSql & "          仕入先CD "
	xSql = xSql & "         ,企業CD "
	xSql = xSql & "         ,MAX(買掛締年月日) AS 買掛締日 "
	xSql = xSql & "     FROM VJ_買掛締 "
	xSql = xSql & "     WHERE 仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
	xSql = xSql & "     GROUP BY 仕入先CD, 企業CD "
	xSql = xSql & "     ) AS WK_最大買掛締 "
	xSql = xSql & "      ON S_売上伝票HF.企業CD = WK_最大買掛締.企業CD "
	xSql = xSql & "     AND S_売上伝票HF.仕入先CD = WK_最大買掛締.仕入先CD "
	xSql = xSql & "LEFT JOIN S_仕入伝票HF "
	xSql = xSql & "      ON S_売上伝票HF.企業CD = S_仕入伝票HF.企業CD "
	xSql = xSql & "     AND S_売上伝票HF.企業伝票番号 = S_仕入伝票HF.企業伝票番号 "
	xSql = xSql & "LEFT JOIN S_売上伝票ｻﾌﾞHF "
	xSql = xSql & "      ON S_売上伝票HF.企業CD = S_売上伝票ｻﾌﾞHF.企業CD "
	xSql = xSql & "     AND S_売上伝票HF.企業伝票番号 = S_売上伝票ｻﾌﾞHF.企業伝票番号 "
	xSql = xSql & "LEFT JOIN M_仕入先配送ﾊﾟﾀｰﾝ "
	xSql = xSql & "      ON S_売上伝票HF.企業CD = M_仕入先配送ﾊﾟﾀｰﾝ.企業CD "
	xSql = xSql & "     AND S_売上伝票HF.仕入先CD = M_仕入先配送ﾊﾟﾀｰﾝ.仕入先CD "
	xSql = xSql & "     AND S_売上伝票ｻﾌﾞHF.配送ﾊﾟﾀｰﾝCD = M_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD "
	xSql = xSql & "LEFT JOIN M_仕入先営業所 "
	xSql = xSql & "      ON S_売上伝票HF.仕入先CD = M_仕入先営業所.仕入先CD "
	xSql = xSql & "     AND S_売上伝票HF.仕入先営業所CD = M_仕入先営業所.営業所CD "
	xSql = xSql & "LEFT JOIN S_入出荷予定伝票ｻﾌﾞHF "
	xSql = xSql & "      ON S_売上伝票HF.企業CD = S_入出荷予定伝票ｻﾌﾞHF.企業CD "
	xSql = xSql & "     AND S_売上伝票HF.企業伝票番号 = S_入出荷予定伝票ｻﾌﾞHF.企業伝票番号 "
	xSql = xSql & "LEFT JOIN ( "
    xSql = xSql & "      SELECT "
    xSql = xSql & "        企業CD "
    xSql = xSql & "        , 企業伝票番号 "
    xSql = xSql & "        , MAX(発注書兼納品書番号) AS 発注書兼納品書番号 "
    xSql = xSql & "      FROM S_売上伝票ｻﾌﾞMF WITH(NOLOCK) "
    xSql = xSql & "      GROUP BY "
    xSql = xSql & "        企業CD "
    xSql = xSql & "        , 企業伝票番号 "
	xSql = xSql & " ) 売上伝票ｻﾌﾞMF "
    xSql = xSql & "  ON S_売上伝票HF.企業CD = 売上伝票ｻﾌﾞMF.企業CD "
	xSql = xSql & " AND S_売上伝票HF.企業伝票番号 = 売上伝票ｻﾌﾞMF.企業伝票番号 "

	xSql = xSql & "WHERE S_売上伝票HF.仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
	If 	aplngEigyoshoCd <> 0 Then
        '◆ログイン営業所が設定されている場合（ログイン営業所<>0)
        xSql = xSql & "  AND (   S_売上伝票HF.仕入先営業所CD = ? "
        xSql = xSql & "       OR M_仕入先営業所設定.営業所CD = ? "
        xSql = xSql & "      ) "
        Call xParameterList.AddNumeric(aplngEigyoshoCd, 8, 0)	'営業所CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(aplngEigyoshoCd, 8, 0)	'営業所CD:Numeric(8, 0)
        Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData7")
    Else
        '◆ログイン営業所が設定されていない場合（ログイン営業所=0)
        xSql = xSql & "  AND (    S_売上伝票HF.仕入先営業所CD = ? "
        xSql = xSql & "        OR M_仕入先営業所設定.企業CD is null"
        xSql = xSql & "      ) "
        Call xParameterList.AddNumeric(aplngEigyoshoCd, 8, 0)	'営業所CD:Numeric(8, 0)
        Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData8")
    End If

    If 	xintShiteiDate_Kikan = P_CON_KIKAN_SINGLE Then
        '【単日指定】選択時
        If xintHiduke = P_CON_HIDUKE_NOHINBI Then
            '【納品日指定】選択時
	        xSql = xSql & "  AND S_売上伝票HF.出荷日 = ? "
            Call xParameterList.AddVarchar(xstrStartDate, 10)	        '発注日…Varchar(10)
            Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData9")
        Else
            '【ﾋﾟｯｷﾝｸﾞ日指定】選択時
	        xSql = xSql & "  AND ( "
	        xSql = xSql & "     CASE WHEN S_売上伝票ｻﾌﾞHF.ﾋﾟｯｷﾝｸﾞ日 IS NULL "
	        xSql = xSql & "         THEN S_売上伝票HF.出荷日 "
	        xSql = xSql & "         ELSE  S_売上伝票ｻﾌﾞHF.ﾋﾟｯｷﾝｸﾞ日 "
	        xSql = xSql & "         END = ?) "
            Call xParameterList.AddVarchar(xstrStartDate, 10)	        '発注日…Varchar(10)
            Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData10")
        End If
    Else
        '【範囲指定】選択時
        If xintHiduke = P_CON_HIDUKE_NOHINBI Then
            '【納品日指定】選択時
	        xSql = xSql & "  AND S_売上伝票HF.出荷日 >= ? "
	        xSql = xSql & "  AND S_売上伝票HF.出荷日 <= ? "
            Call xParameterList.AddVarchar(xstrStartDate, 10)	        '発注日…Varchar(10)
            Call xParameterList.AddVarchar(xstrEndDate, 10)	            '発注日…Varchar(10)
            Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData11")
        Else
            '【ﾋﾟｯｷﾝｸﾞ日指定】選択時
	        xSql = xSql & "  AND ( "
	        xSql = xSql & "     CASE WHEN S_売上伝票ｻﾌﾞHF.ﾋﾟｯｷﾝｸﾞ日 IS NULL "
	        xSql = xSql & "         THEN S_売上伝票HF.出荷日 "
	        xSql = xSql & "         ELSE  S_売上伝票ｻﾌﾞHF.ﾋﾟｯｷﾝｸﾞ日 "
	        xSql = xSql & "         END >= ?) "
            Call xParameterList.AddVarchar(xstrStartDate, 10)	        '発注日…Varchar(10)
	        xSql = xSql & "  AND ( "
	        xSql = xSql & "     CASE WHEN S_売上伝票ｻﾌﾞHF.ﾋﾟｯｷﾝｸﾞ日 IS NULL "
	        xSql = xSql & "         THEN S_売上伝票HF.出荷日 "
	        xSql = xSql & "         ELSE  S_売上伝票ｻﾌﾞHF.ﾋﾟｯｷﾝｸﾞ日 "
	        xSql = xSql & "         END <= ?) "
            Call xParameterList.AddVarchar(xstrEndDate, 10)	        '発注日…Varchar(10)
            Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData12")
        End If
    End If
    If xlngKigyoCD <> 0 Then
        '企業CDが選択無し以外の場合
	    xSql = xSql & "  AND S_売上伝票HF.企業CD = ? "
        Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)	    '企業CD:Numeric(8, 0)
        Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData13")
	End If
    If xstrTenpoCD <> 0 Then
        '店舗CDが選択無し以外の場合
	    xSql = xSql & "  AND S_売上伝票HF.店舗CD = ? "
        Call xParameterList.AddNumeric(xstrTenpoCD, 4, 0)	    '店舗CD:Numeric(4, 0)
        Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData14")
	End If
    If xintKamokuCD <> 0 Then
        '科目CDが選択無し以外の場合
	    xSql = xSql & "  AND S_売上伝票HF.科目CD = ? "
        Call xParameterList.AddNumeric(xintKamokuCD, 8, 0)	    '科目CD:Numeric(8, 0)
        Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData15")
    End If
    If xintHaisoPatternCD <> -999 Then
        '配送ﾊﾟﾀｰﾝCDが選択無し以外の場合
        xSql = xSql & "       AND S_売上伝票ｻﾌﾞHF.配送ﾊﾟﾀｰﾝCD = ? "
        Call xParameterList.AddNumeric(xintHaisoPatternCD, 4, 0)	'配送ﾊﾟﾀｰﾝCD:Numeric(4, 0)
        Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData16")
    End If
    
    If xintDenpyoType = P_CON_DENPYO_KIGYO Then
        xKensakuDenpyoType = "企業伝票番号"
        Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData17")
    Else
        xKensakuDenpyoType = "仕入先企業伝票番号"
        Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData18")
    End If
    
    Select Case xintDenpyoFlg
    Case P_CON_DENPYO_VALUE     '値指定
        If xlngDenpyoNo_From <> 0 Then
            '伝票番号が入力されている場合
            xSql = xSql & "         AND S_売上伝票HF." & xKensakuDenpyoType & "  = ? "
            Call xParameterList.AddNumeric(xlngDenpyoNo_From, 8, 0)		'企業(仕入先)伝票番号:Numeric(8, 0)
            Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData19")
        End If
         Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData20")
    Case P_CON_DENPYO_RANGE     '範囲指定
        xSql = xSql & "         AND S_売上伝票HF." & xKensakuDenpyoType & " >= ? "
        xSql = xSql & "         AND S_売上伝票HF." & xKensakuDenpyoType & " <= ? "
        Call xParameterList.AddNumeric(xlngDenpyoNo_From, 8, 0)		'企業(仕入先)伝票番号(FROM):Numeric(8, 0)
        Call xParameterList.AddNumeric(xlngDenpyoNo_To, 8, 0)		'企業(仕入先)伝票番号(TO):Numeric(8, 0)
        Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData21")
    Case Else                   '複数指定
        If Trim(xstrDenpyoNo) <> "" Then
            '伝票番号が入力されている場合
            xTempArr = Split(xstrDenpyoNo, ",")
            xSql = xSql & "         AND S_売上伝票HF." & xKensakuDenpyoType & " IN ("
            For xIdx = 0 To UBound(xTempArr)
                If xIdx = 0 Then
                    xSql = xSql & "?"
                Else
                    xSql = xSql & ", ?"
                End If
                Call xParameterList.AddNumeric(Trim(xTempArr(xIdx)), 8, 0)		'企業(仕入先)伝票番号(TO):Numeric(8, 0)
                Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData22")
            Next
            xSql = xSql & ") "
        End If
    End Select

    Select Case xintTekiyo
    Case P_CON_TEKIYO_ON
        xSql = xSql & "  AND S_売上伝票HF.摘要設定 = 1 "
        Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData23")
    Case P_CON_TEKIYO_OFF
        xSql = xSql & "  AND S_売上伝票HF.摘要設定 = 0 "
        Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData24")
    End Select

    Select Case xintBiko
    Case P_CON_BIKO_ON
        If Trim(xstrBikoWord) <> "" Then
            '備考区分が「有り」のときで備考テキストに入力があった場合、その内容で絞り込む
            Select Case xintBikoWordKubun
            Case G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH
	            xSql = xSql & "  AND (ISNULL(S_仕入伝票HF.備考, '') LIKE ? OR ISNULL(S_売上伝票HF.備考, '') LIKE ?) "
                Call xParameterList.AddVarchar("%" & Trim(xstrBikoWord) & "%", 102)		'S_仕入伝票HF.備考:Varchar(100)
                Call xParameterList.AddVarchar("%" & Trim(xstrBikoWord) & "%", 102)		'S_売上伝票HF.備考:Varchar(100)
            Case G_CON_NAME_SHITEI_METHOD_EXACT_MATCH
	            xSql = xSql & "  AND (ISNULL(S_仕入伝票HF.備考, '') = ? OR ISNULL(S_売上伝票HF.備考, '') = ?) "
                Call xParameterList.AddVarchar(Trim(xstrBikoWord), 100)		'S_仕入伝票HF.備考:Varchar(100)
                Call xParameterList.AddVarchar(Trim(xstrBikoWord), 100)		'S_売上伝票HF.備考:Varchar(100)
            Case G_CON_NAME_SHITEI_METHOD_FORWARD_MATCH
	            xSql = xSql & "  AND (ISNULL(S_仕入伝票HF.備考, '') LIKE ? OR ISNULL(S_売上伝票HF.備考, '') LIKE ?) "
                Call xParameterList.AddVarchar(Trim(xstrBikoWord) & "%", 101)		'S_仕入伝票HF.備考:Varchar(100)
                Call xParameterList.AddVarchar(Trim(xstrBikoWord) & "%", 101)		'S_売上伝票HF.備考:Varchar(100)
            Case G_CON_NAME_SHITEI_METHOD_BACKWARD_MATCH
	            xSql = xSql & "  AND (ISNULL(S_仕入伝票HF.備考, '') LIKE ? OR ISNULL(S_売上伝票HF.備考, '') LIKE ?) "
                Call xParameterList.AddVarchar("%" & Trim(xstrBikoWord), 101)		'S_仕入伝票HF.備考:Varchar(100)
                Call xParameterList.AddVarchar("%" & Trim(xstrBikoWord), 101)		'S_売上伝票HF.備考:Varchar(100)
            End Select
        Else
	        xSql = xSql & "  AND (ISNULL(S_仕入伝票HF.備考, '') <> '' OR ISNULL(S_売上伝票HF.備考, '') <> '') "
        End If
	    Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData25")
    Case P_CON_BIKO_OFF
	    xSql = xSql & "  AND (ISNULL(S_仕入伝票HF.備考, '') = '' AND ISNULL(S_売上伝票HF.備考, '') = '') "
	    Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData26")
    End Select



    
	'発注区分対象の絞り込み
	If( xintHacchuKbnFlg = 1 )Then
		Select Case xintHacchuKbn
		Case P_CON_HATTYU_KBN_NORMAL
			xSql = xSql & " AND ISNULL(S_入出荷予定伝票ｻﾌﾞHF.追加配送区分,0) <> 1"
		Case P_CON_HATTYU_KBN_ADD
			xSql = xSql & " AND ISNULL(S_入出荷予定伝票ｻﾌﾞHF.追加配送区分,0) = 1"
		Case Else
		End Select
	End If

    '発注書兼納品書№絞り込み
    If ( xintHacchushoKenNohinshoNoKubun = P_CON_HACCHUSHO_KEN_NOHINSHO_NO_VALUE AND Trim(xlngHacchushoKenNohinshoNo_From) <> 0 ) _
       Or ( xintHacchushoKenNohinshoNoKubun = P_CON_HACCHUSHO_KEN_NOHINSHO_NO_VALUES AND  Trim(xstrHacchushoKenNohinshoNo) <> "" ) Then
        xSql = xSql & " AND EXISTS ( "
        xSql = xSql & "   SELECT 'X' "
        xSql = xSql & "   FROM S_売上伝票ｻﾌﾞMF "
        xSql = xSql & "   WHERE "
        Select Case xintHacchushoKenNohinshoNoKubun
        Case P_CON_HACCHUSHO_KEN_NOHINSHO_NO_VALUE
            xSql = xSql & "         S_売上伝票ｻﾌﾞMF.発注書兼納品書番号 = ? "
            Call xParameterList.AddNumeric(xlngHacchushoKenNohinshoNo_From, 12, 0)	'発注書兼納品書番号:Numeric(12, 0)
        Case P_CON_HACCHUSHO_KEN_NOHINSHO_NO_VALUES
            xSql = xSql & "         S_売上伝票ｻﾌﾞMF.発注書兼納品書番号 IN ( "
            For xIdx = 0 to UBound(Split(xstrHacchushoKenNohinshoNo,","))
                If xIdx > 0 Then
                    xSql = xSql & " , "
                End If
                xSql = xSql & " ? "
                Call xParameterList.AddNumeric(Split(xstrHacchushoKenNohinshoNo,",")(xIdx), 12, 0)	'発注書兼納品書番号:Numeric(12, 0)
            Next
            xSql = xSql & "         ) "
        End Select
        xSql = xSql & "     AND S_売上伝票HF.企業CD       = S_売上伝票ｻﾌﾞMF.企業CD "
        xSql = xSql & "     AND S_売上伝票HF.企業伝票番号 = S_売上伝票ｻﾌﾞMF.企業伝票番号 "
        xSql = xSql & " ) "
    End If

    xSql = xSql & " OPTION(RECOMPILE) "

    Call csSQLMonitorLog("meisai_ajax_search.asp", "afInsertWKData1", xSql, xParameterList)
    'INSERT実行
    If Not cfExecSql_Param(xSql, xParameterList, xInsCnt, "afInsertWKData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
	    apintResult = P_CON_MEISAI_RESULT_ERROR
	    Set xParameterList = Nothing
        objConn.RollbackTrans           'ロールバック
        Exit Function
    Else
        xParameterList.Clear()
    End If

    

    '単価差異ﾌﾗｸﾞを更新
    xSql = "" 
	xSql = xSql & "UPDATE WJ_出荷確定一覧 "
    xSql = xSql & "   SET ﾏｽﾀ単価差異 = 1"
    xSql = xSql & "  FROM WJ_出荷確定一覧 AS S_売上伝票HF"
	xSql = xSql & " WHERE SESSIONID = ? "
	xSql = xSql & "   AND 作成日時 = ? "
    Call xParameterList.AddVarchar(apstrSessionID, 20)	            'SessionID…Varchar(20)
    Call xParameterList.AddVarchar(apstrSysDate, 19)	            '更新日付…Varchar(19)
    xSql = xSql & " AND EXISTS (" 
    '★単価差異の絞り込み
	xSql = xSql & "         SELECT 'X' "
	xSql = xSql & "         FROM ( "
	xSql = xSql & "             SELECT * "
	xSql = xSql & "             FROM S_売上伝票MF "
	xSql = xSql & "             WHERE S_売上伝票MF.企業CD = S_売上伝票HF.企業CD "
	xSql = xSql & "               AND S_売上伝票MF.企業伝票番号 = S_売上伝票HF.企業伝票番号 "
	xSql = xSql & "             ) AS S_売上伝票MF "
	xSql = xSql & "         LEFT JOIN M_企業仕入先 "
	xSql = xSql & "              ON S_売上伝票HF.企業CD = M_企業仕入先.企業CD "
	xSql = xSql & "             AND S_売上伝票HF.仕入先CD = M_企業仕入先.仕入先CD "
	xSql = xSql & "         LEFT JOIN ( "
	xSql = xSql & "             SELECT * "
    xSql = xSql & "             FROM (" & cfGetSubQuery_TenpoShiyoShokuzai(xObjSelectItem) & ") AS WK_店舗使用食材一覧 "
    xSql = xSql & "             WHERE 仕入先CD = " & aplngLogonShiiresakiCd
	xSql = xSql & "             ) AS VM_店舗使用食材一覧 "
	xSql = xSql & "              ON VM_店舗使用食材一覧.企業CD = S_売上伝票HF.企業CD "
	xSql = xSql & "             AND VM_店舗使用食材一覧.企業食材CD = S_売上伝票MF.企業食材CD "
	xSql = xSql & "             AND VM_店舗使用食材一覧.店舗CD = S_売上伝票HF.店舗CD "
	xSql = xSql & "             AND VM_店舗使用食材一覧.仕入先CD = S_売上伝票HF.仕入先CD "
	xSql = xSql & "             AND VM_店舗使用食材一覧.開始日 <= S_売上伝票HF.出荷日 "
	xSql = xSql & "             AND VM_店舗使用食材一覧.終了日 > S_売上伝票HF.出荷日 "
	xSql = xSql & "         LEFT JOIN VM_店舗仕入単価設定 "
	xSql = xSql & "              ON VM_店舗仕入単価設定.企業CD = S_売上伝票HF.企業CD "
	xSql = xSql & "             AND VM_店舗仕入単価設定.企業食材CD = S_売上伝票MF.企業食材CD "
	xSql = xSql & "             AND VM_店舗仕入単価設定.店舗CD = S_売上伝票HF.店舗CD "
	xSql = xSql & "             AND VM_店舗仕入単価設定.仕入先CD = S_売上伝票HF.仕入先CD "
	xSql = xSql & "             AND VM_店舗仕入単価設定.開始日 <= S_売上伝票HF.出荷日 "
	xSql = xSql & "             AND VM_店舗仕入単価設定.終了日 > S_売上伝票HF.出荷日 "
	xSql = xSql & "         LEFT JOIN VM_店舗仕入単価端数設定 "
	xSql = xSql & "              ON VM_店舗仕入単価端数設定.企業CD = S_売上伝票HF.企業CD "
	xSql = xSql & "             AND VM_店舗仕入単価端数設定.店舗CD = S_売上伝票HF.店舗CD "
	xSql = xSql & "         WHERE "
	xSql = xSql & "             CASE WHEN VM_店舗使用食材一覧.相場品区分 = 2 "
	xSql = xSql & "                 THEN S_売上伝票MF.売上単価 "
	xSql = xSql & "                 ELSE "
	xSql = xSql & "                     CASE WHEN ISNULL(VM_店舗使用食材一覧.新単価開始日, '9999/99/99') > S_売上伝票HF.出荷日 "
	xSql = xSql & "                         THEN VM_店舗使用食材一覧.本部旧売価 "
	xSql = xSql & "                         WHEN ISNULL(VM_店舗使用食材一覧.新単価開始日, '9999/99/99') <= S_売上伝票HF.出荷日 "
	xSql = xSql & "                         THEN VM_店舗使用食材一覧.本部新売価 "
	xSql = xSql & "                         ELSE 0 "
	xSql = xSql & "                         END "
	xSql = xSql & "                 END <> S_売上伝票MF.売上単価 "
	xSql = xSql & "             OR ("
	xSql = xSql & "                 ISNULL(M_企業仕入先.店舗仕入単価設定区分, 0) <> 1 "
	xSql = xSql & "                 AND "
	xSql = xSql & "                 CASE WHEN VM_店舗使用食材一覧.相場品区分 = 2 "
	xSql = xSql & "                     THEN S_売上伝票MF.店舗売上単価 "
	xSql = xSql & "                     ELSE "
	xSql = xSql & "                         CASE WHEN ISNULL(VM_店舗使用食材一覧.新単価開始日, '9999/99/99') > S_売上伝票HF.出荷日 "
	xSql = xSql & "                             THEN dbo.fn_GetTenpoShiireTanka(VM_店舗使用食材一覧.本部旧売価 "
	xSql = xSql & "                                                           , VM_店舗使用食材一覧.店舗旧売価 "
	xSql = xSql & "                                                           , VM_店舗使用食材一覧.店舗単価適用ﾌﾗｸﾞ "
	xSql = xSql & "                                                           , VM_店舗仕入単価設定.UP率 "
	xSql = xSql & "                                                           , VM_店舗仕入単価設定.UP額 "
	xSql = xSql & "                                                           , VM_店舗仕入単価端数設定.端数処理区分 "
	xSql = xSql & "                                                           , VM_店舗仕入単価端数設定.端数桁数 "
	xSql = xSql & "                                                           ) "
	xSql = xSql & "                             WHEN ISNULL(VM_店舗使用食材一覧.新単価開始日, '9999/99/99') <= S_売上伝票HF.出荷日 "
	xSql = xSql & "                             THEN dbo.fn_GetTenpoShiireTanka(VM_店舗使用食材一覧.本部新売価 "
	xSql = xSql & "                                                           , VM_店舗使用食材一覧.店舗新売価 "
	xSql = xSql & "                                                           , VM_店舗使用食材一覧.店舗単価適用ﾌﾗｸﾞ "
	xSql = xSql & "                                                           , VM_店舗仕入単価設定.UP率 "
	xSql = xSql & "                                                           , VM_店舗仕入単価設定.UP額 "
	xSql = xSql & "                                                           , VM_店舗仕入単価端数設定.端数処理区分 "
	xSql = xSql & "                                                           , VM_店舗仕入単価端数設定.端数桁数 "
	xSql = xSql & "                                                           ) "
	xSql = xSql & "                             ELSE 0 "
	xSql = xSql & "                             END "
	xSql = xSql & "                     END <> S_売上伝票MF.店舗売上単価 "
	xSql = xSql & "             ) "
	xSql = xSql & "         ) "

    'UPDATE実行
    If Not cfExecSql_Param(xSql, xParameterList, xInsCnt, "afInsertWKData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
	    apintResult = P_CON_MEISAI_RESULT_ERROR
	    Set xParameterList = Nothing
        objConn.RollbackTrans           'ロールバック
        Exit Function
    Else
        xParameterList.Clear()
    End If

    '発注差異が「全て」でない場合、発注差異の有無で不要な方のデータを削除
    If xintTankaSai <> P_CON_TANKASAI_ALL Then 
        xSql = "" 
	    xSql = xSql & "DELETE FROM WJ_出荷確定一覧 "
	    xSql = xSql & " WHERE SESSIONID = ? "
	    xSql = xSql & "   AND 作成日時 = ? "  
        Call xParameterList.AddVarchar(apstrSessionID, 20)	            'SessionID…Varchar(20)
        Call xParameterList.AddVarchar(apstrSysDate, 19)	            '更新日付…Varchar(19)
        Select Case xintTankaSai
        Case P_CON_TANKASAI_ON
	        xSql = xSql & "  AND ﾏｽﾀ単価差異 = 0"
	        Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData27")
        Case P_CON_TANKASAI_OFF
	        xSql = xSql & "  AND ﾏｽﾀ単価差異 = 1"
	        Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData28")
        End Select
        'DELETE実行
        If Not cfExecSql_Param(xSql, xParameterList, xInsCnt, "afInsertWKData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
	        apintResult = P_CON_MEISAI_RESULT_ERROR
	        Set xParameterList = Nothing
            objConn.RollbackTrans           'ロールバック
            Exit Function
        Else
            xParameterList.Clear()
        End If
    End If

    
	'ログイン営業所以外の営業所データ存在チェック
	xSql = " SELECT 営業所名 " 
	xSql = xSql & " FROM WJ_出荷確定一覧 "
	xSql = xSql & "WHERE SESSIONID = ? "
	xSql = xSql & "  AND 作成日時 = ? "
	xSql = xSql & "  AND ISNULL(営業所名, '') <> '' "
    Call xParameterList.AddVarchar(apstrSessionID, 20)	            'SessionID…Varchar(20)
    Call xParameterList.AddVarchar(apstrSysDate, 19)	            '更新日付…Varchar(19)
    
    Call csSQLMonitorLog("meisai_ajax_search.asp", "afInsertWKData2", xSql, xParameterList)
	Select Case cfIsExistData_Param(xSql, xParameterList, "afInsertWKData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	    apintResult = P_CON_MEISAI_RESULT_ERROR
    	Set xParameterList = Nothing
        objConn.RollbackTrans           'ロールバック
        Exit Function
	Case SQL_DATA_NONE
	    xEigyoshoDispFlg = 0
	Case Else
		'SQL_SUCCESS
	    xEigyoshoDispFlg = 1
	End Select
	
    Set xParameterList = Nothing

	objConn.CommitTrans		'コミット

	afInsertWKData = true

End Function

Function afSelectWKData()
'************************************************************************
'*  関数名      : Function afSelectWKData
'*  機能概要    : 明細表示データ取得処理
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.3.17  新規作成 by 内田
'*              : Rev 16.5.19  No.16_007 ホンダ開発(#208) by 藤本
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xIdx
	
	afSelectWKData = False
	Call csMonitorLog("meisai_ajax_search.asp", "afSelectWKData")
	Set xParameterList = New ParameterList
	
	'WJ_出荷確定一覧取得処理
	xSql = ""
	xSql = xSql & "SELECT "
	xSql = xSql & "      SESSIONID "
	xSql = xSql & "     ,作成日時 "
	xSql = xSql & "     ,ﾏｽﾀ単価反映ﾌﾗｸﾞ "
	xSql = xSql & "     ,ﾏｽﾀ単価差異 "
	xSql = xSql & "     ,摘要 "
	xSql = xSql & "     ,企業伝票番号 "
	xSql = xSql & "     ,伝票区分 "
	xSql = xSql & "     ,出荷日 "
	xSql = xSql & "     ,企業CD "
	xSql = xSql & "     ,企業名 "
	xSql = xSql & "     ,店舗CD "
	xSql = xSql & "     ,店舗名 "
	xSql = xSql & "     ,部門CD "
	xSql = xSql & "     ,部門名 "
	xSql = xSql & "     ,仕入先CD "
	xSql = xSql & "     ,仕入先名 "
	xSql = xSql & "     ,出荷金額 "
	xSql = xSql & "     ,自社伝票番号 "
	xSql = xSql & "     ,仕入伝票備考 "
	xSql = xSql & "     ,売上伝票備考 "
	xSql = xSql & "     ,在庫管理制御ﾌﾗｸﾞ "
	xSql = xSql & "     ,買掛締制御ﾌﾗｸﾞ "
	xSql = xSql & "     ,伝票制御ﾌﾗｸﾞ "
	xSql = xSql & "     ,ﾋﾟｯｷﾝｸﾞ日 "
	xSql = xSql & "     ,伝票起票 "
	xSql = xSql & "     ,配送ﾊﾟﾀｰﾝ名 "
	xSql = xSql & "     ,営業所名 "
	xSql = xSql & "     ,発注区分対象 "
	xSql = xSql & "     ,発注書兼納品書番号 "
	xSql = xSql & "FROM WJ_出荷確定一覧 "
	xSql = xSql & "WHERE SESSIONID = ? "
	xSql = xSql & "  AND 作成日時 = ? "
    Call xParameterList.AddVarchar(apstrSessionID, 20)	            'SessionID…Varchar(20)
    Call xParameterList.AddVarchar(apstrSysDate, 19)	            '更新日付…Varchar(19)
	xSql = xSql & "ORDER BY "
    xSql = xSql & "      企業CD "
    xSql = xSql & "     ,店舗CD "
    xSql = xSql & "     ,部門CD "
    xSql = xSql & "     ,企業伝票番号 "
    
    Call csSQLMonitorLog("meisai_ajax_search.asp", "afSelectWKData", xSql, xParameterList)
    Select Case cfMkSearchTbl_Param(xSQL, xParameterList, xintPageHoukou, aplngMeisaiDispCnt, apintRcdNumber, xListCnt, apListTbl, "afInsertWKData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
	    apintResult = P_CON_MEISAI_RESULT_ERROR
    	Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
	    apintResult = P_CON_MEISAI_RESULT_DATA_NONE
    	Set xParameterList = Nothing
        Exit Function
    Case Else
	    'SQL_SUCCESS
	    apintMeisaiAllCnt = xListCnt
    End Select
	
	Set xParameterList = Nothing

	afSelectWKData = True
	
End Function


Function afWKKoushin()
'************************************************************************
'*  関数名      : Function afWKKoushin
'*  機能概要    : 出荷確定対象更新処理
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.3.17  新規作成 by 内田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xIdx
	Dim xUpdCnt
	Dim xTempArr
	Dim xTempArr2
	
	afWKKoushin = False
	Call csMonitorLog("meisai_ajax_search.asp", "afWKKoushin1")
	Set xParameterList = New ParameterList
	
	objConn.BeginTrans			'トランザクション

    xTempArr = Split(xstrDispDenpyoNo, ",")

    '画面表示されていた伝票番号(企業CD+伝票番号)のﾏｽﾀ単価反映ﾌﾗｸﾞを全て０(対象外)にする
    xSql = ""
	xSql = xSql & "UPDATE WJ_出荷確定一覧 "
	xSql = xSql & " SET ﾏｽﾀ単価反映ﾌﾗｸﾞ = 0 "
    xSql = xSql & "WHERE SESSIONID = ? "
    xSql = xSql & "  AND 作成日時 = ? "
    xSql = xSql & "  AND ﾏｽﾀ単価反映ﾌﾗｸﾞ = 1 "
    Call xParameterList.AddVarchar(apstrSessionID, 20)	            'SessionID…Varchar(20)
    Call xParameterList.AddVarchar(apstrSysDate, 19)	            '更新日付…Varchar(19)

    xSql = xSql & "  AND REPLACE(STR(企業CD, 8) + STR(企業伝票番号, 8), ' ', 0) IN ("
    For xIdx = 0 To UBound(xTempArr)
        If xIdx = 0 Then
            xSql = xSql & "?"
        Else
            xSql = xSql & ", ?"
        End If
        Call xParameterList.AddNumeric(Trim(xTempArr(xIdx)), 16, 0)		'企業CD+企業伝票番号:Numeric(16, 0)
        Call csMonitorLog("meisai_ajax_search.asp", "afWKKoushin2")
    Next
    xSql = xSql & ") "
    
    Call csSQLMonitorLog("meisai_ajax_search.asp", "afWKKoushin1", xSql, xParameterList)
    'UPDATE実行
    If Not cfExecSql_Param(xSql, xParameterList, xUpdCnt, "afWKKoushin(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResult = P_CON_MEISAI_RESULT_ERROR
        objConn.RollbackTrans           'ロールバック
    	Set xParameterList = Nothing
        Exit Function
    Else
        xParameterList.Clear()
    End If

	Call csMonitorLog("meisai_ajax_search.asp", "afWKKoushin3")
	If Trim(xstrChkDenpyoNo) <> "" Then
        'ﾏｽﾀ単価反映指定されていた伝票番号のﾏｽﾀ単価反映ﾌﾗｸﾞを１(対象)にする
        xTempArr2 = Split(xstrChkDenpyoNo, ",")

        xSql = ""
	    xSql = xSql & "UPDATE WJ_出荷確定一覧 "
	    xSql = xSql & " SET ﾏｽﾀ単価反映ﾌﾗｸﾞ = 1 "
        xSql = xSql & "WHERE SESSIONID = ? "
        xSql = xSql & "  AND 作成日時 = ? "
        Call xParameterList.AddVarchar(apstrSessionID, 20)	            'SessionID…Varchar(20)
        Call xParameterList.AddVarchar(apstrSysDate, 19)	            '更新日付…Varchar(19)

        xSql = xSql & "  AND REPLACE(STR(企業CD, 8) + STR(企業伝票番号, 8), ' ', 0) IN ("
        For xIdx = 0 To UBound(xTempArr2)
            If xIdx = 0 Then
                xSql = xSql & "?"
            Else
                xSql = xSql & ", ?"
            End If
            Call xParameterList.AddNumeric(Trim(xTempArr2(xIdx)), 16, 0)	'企業CD+企業伝票番号:Numeric(16, 0)
            Call csMonitorLog("meisai_ajax_search.asp", "afWKKoushin4")
        Next
        xSql = xSql & ") "
        
        Call csSQLMonitorLog("meisai_ajax_search.asp", "afWKKoushin2", xSql, xParameterList)
        'UPDATE実行
        If Not cfExecSql_Param(xSql, xParameterList, xUpdCnt, "afWKKoushin(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
            apintResult = P_CON_MEISAI_RESULT_ERROR
            objConn.RollbackTrans           'ロールバック
        	Set xParameterList = Nothing
            Exit Function
        End If
    End If
    
	Set xParameterList = Nothing

	objConn.CommitTrans		'コミット

	afWKKoushin = True
	
End Function

Function afChkKoushin()
'************************************************************************
'*  関数名      : Function afChkKoushin
'*  機能概要    : マスタ単価反映対象取得
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.3.17  新規作成 by 内田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xIdx
	
	afChkKoushin = False
	Call csMonitorLog("meisai_ajax_search.asp", "afChkKoushin")
	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & "SELECT REPLACE(STR(企業CD, 8) + STR(企業伝票番号, 8), ' ', 0) "
	xSql = xSql & "FROM WJ_出荷確定一覧 "	
	xSql = xSql & "WHERE SESSIONID = ? "
	xSql = xSql & "  AND 作成日時 = ? "
	xSql = xSql & "  AND ﾏｽﾀ単価反映ﾌﾗｸﾞ = 1 "
    Call xParameterList.AddVarchar(apstrSessionID, 20)	            'SessionID…Varchar(20)
    Call xParameterList.AddVarchar(apstrSysDate, 19)	            '更新日付…Varchar(19)
	
	Call csSQLMonitorLog("meisai_ajax_search.asp", "afChkKoushin", xSql, xParameterList)
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTankaHaneiCnt, xTankaHaneiList, "afChkKoushin(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintResult = P_CON_MEISAI_RESULT_ERROR
    	Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
	Case Else
		'SQL_SUCCESS
		'更新対象伝票番号セット
	    For xIdx = 0 To UBound(xTankaHaneiList, 2)
	        If xIdx = 0 Then
        		xstrTankaHanei = xTankaHaneiList(0, xIdx)
        	Else
        	    xstrTankaHanei = xstrTankaHanei & "," & xTankaHaneiList(0, xIdx)
        	End If
	    Next
	End Select
	
	Set xParameterList = Nothing

	afChkKoushin = True
	
End Function

Function afMstTanakaHanei()
'************************************************************************
'*  関数名      : Function afMstTanakaHanei
'*  機能概要    : マスタ単価反映
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.3.17  新規作成 by 内田
'*              : Rev 14.7.24  ActionLog出力の障害対応 by 内田
'*              : Rev 16.5.19  CInt-->CLng対応 by 藤本
'*              : Rev 17.5.22  相場品のマスタ単価を反映しないよう修正 by 末永
'*              : Rev 18.5.7   マスタ単価反映のレスポンス改善 by 鈴木
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xIdx
    Dim xIdx2
	Dim xUpdInsCnt
	Dim xMstTankaCnt            '更新データ件数
	Dim xMstTankaList()         '更新データ
	
    Dim apobjCommand            'ｺﾏﾝﾄﾞ
    Dim xShouhizeiCnt
    Dim xShouhizeiList()
    Dim xstrNewTaxStartDate     '新消費税開始日
    Dim xstrNewTaxRate          '新消費税率
    Dim xstrOldTaxRate          '旧消費税率
    Dim xstrTaxRate             '消費税率
    
    Dim xMstKigyoCD             '企業CD
    Dim xMstDenpyoNo            '企業伝票番号
    Dim xMstTaxKbn				'消費税区分
    Dim xMstTaxHasuuKeta        '消費税端数桁数
    Dim xMstTaxHasuuKbn         '消費税端数処理区分
    Dim xMstTankaHaneiKbn       'ﾏｽﾀ単価自動反映区分
    Dim xMstFcKbn               'FC区分
    Dim xMstHasuuKeta           '端数桁数
    Dim xMstHasuuKbn            '端数処理区分
    Dim xMstDenpyoGokeiKingaku      '伝票合計金額
    Dim xMstDenpyoTaxTaishoKingaku  '伝票外税対象金額
    Dim xMstDenpyoTaxKingaku        '伝票外税消費税金額
    Dim xMstTenpoGokeiKingaku       '店舗伝票合計金額
    Dim xMstTenpoTaxTaishoKingaku   '店舗伝票外税対象金額
    Dim xMstTenpoTaxKingaku         '店舗伝票外税消費税金額
    Dim xMstDenpyoGokeiKingaku2     '伝票合計金額(S_入出荷予定伝票HF用)
    Dim xMstDenpyoTaxTaishoKingaku2 '伝票外税対象金額(S_入出荷予定伝票HF用)
    Dim xMstDenpyoTaxKingaku2       '伝票外税消費税金額(S_入出荷予定伝票HF用)
    Dim xMstTenpoGokeiKingaku2      '店舗伝票合計金額(S_入出荷予定伝票HF用)
    Dim xMstTenpoTaxTaishoKingaku2  '店舗伝票外税対象金額(S_入出荷予定伝票HF用)
    Dim xMstTenpoTaxKingaku2        '店舗伝票外税消費税金額(S_入出荷予定伝票HF用)
    Dim xMstKenpinFlg               '検品ﾌﾗｸﾞ

    Dim xMstDenpyoTax_InKingaku        '伝票内税消費税金額
    Dim xMstTenpoTax_InKingaku         '店舗伝票内税消費税金額
    Dim xMstDenpyoTax_InKingaku2       '伝票内税消費税金額(S_入出荷予定伝票ｻﾌﾞHF用)
    Dim xMstTenpoTax_InKingaku2        '店舗伝票内税消費税金額(S_入出荷予定伝票ｻﾌﾞHF用)

    Dim xMstGyoNo()				    '行番号
    Dim xMstSoubahinKbn()			'相場品区分
    Dim xMstUriageTanka()			'売上単価
    Dim xMstUriageKingaku()		    '売上金額
    Dim xMstTenpoUriageTanka()		'店舗売上単価
    Dim xMstTenpoUriageKingaku()	'店舗売上金額
    Dim xMstUriageKingaku2		    '売上金額(S_入出荷予定伝票HF用)
    Dim xMstTenpoUriageKingaku2	    '店舗売上金額(S_入出荷予定伝票HF用)
	
	afMstTanakaHanei = False
    Call csMonitorLog("meisai_ajax_search.asp", "afMstTanakaHanei1")
	Set xParameterList = New ParameterList
	
	'消費税率取得
	xSql = ""
	xSql = xSql & "SELECT "
	xSql = xSql & "      新消費税開始日 "
	xSql = xSql & "     ,新消費税率 "
	xSql = xSql & "     ,旧消費税率 "
	xSql = xSql & "FROM M_ｺﾝﾄﾛｰﾙ "
	xSql = xSql & "WHERE ID = 1 "
	
	Call csSQLMonitorLog("meisai_ajax_search.asp", "afMstTanakaHanei1", xSql, xParameterList)
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xShouhizeiCnt, xShouhizeiList, "afMstTanakaHanei(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG, SQL_DATA_NONE
	    apintResult = P_CON_MEISAI_RESULT_ERROR
    	Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
		xstrNewTaxStartDate = xShouhizeiList(0, 0)
		xstrNewTaxRate      = xShouhizeiList(1, 0)
		xstrOldTaxRate      = xShouhizeiList(2, 0)
	End Select

    xParameterList.Clear()
    Call csMonitorLog("meisai_ajax_search.asp", "afMstTanakaHanei2")
    
	'SQL文（更新元データ取得）
	xSql = ""
	xSql = xSql & "SELECT "
	xSql = xSql & "      S_売上伝票HF.企業CD "
	xSql = xSql & "     ,S_売上伝票HF.企業伝票番号 "
	xSql = xSql & "     ,VM_店舗使用食材単価一覧.消費税区分 AS 消費税区分 "
	xSql = xSql & "     ,M_企業仕入先.消費税端数桁数 "
	xSql = xSql & "     ,M_企業仕入先.消費税端数処理区分 "
	xSql = xSql & "     ,M_企業仕入先.ﾏｽﾀ単価自動反映区分 "
	xSql = xSql & "     ,M_店舗.FC区分 "
	xSql = xSql & "     ,S_売上伝票HF.出荷日 "
	xSql = xSql & "     ,S_売上伝票MF.行番号 "
	xSql = xSql & "     ,VM_店舗使用食材単価一覧.本部売価 AS 本部売価 "
	xSql = xSql & "     ,VM_店舗使用食材単価一覧.店舗売価 AS 店舗売価 "
	xSql = xSql & "     ,VM_店舗使用食材単価一覧.相場品区分 AS 相場品区分 "
	xSql = xSql & "     ,S_売上伝票MF.売上単価 "
	xSql = xSql & "     ,S_売上伝票MF.店舗売上単価 "
	xSql = xSql & "     ,S_売上伝票MF.売上数量 "
	xSql = xSql & "     ,S_入出荷予定伝票HF.検品ﾌﾗｸﾞ "
	xSql = xSql & "     ,S_入出荷予定伝票MF.仕入単価 "
	xSql = xSql & "     ,S_入出荷予定伝票MF.店舗仕入単価 "
	xSql = xSql & "     ,買掛締F.最大買掛締年月日 "
	xSql = xSql & "     ,M_企業仕入先.合計端数桁数 "
	xSql = xSql & "     ,M_企業仕入先.合計端数処理区分 "
	xSql = xSql & "     ,ISNULL(S_売上伝票ｻﾌﾞHF.消費税率, 0) "
    xSql = xSql & "  FROM WJ_出荷確定一覧 "
    xSql = xSql & " INNER JOIN"
    xSql = xSql & "       S_売上伝票HF "
	xSql = xSql & "    ON S_売上伝票HF.企業CD = WJ_出荷確定一覧.企業CD "
	xSql = xSql & "   AND S_売上伝票HF.企業伝票番号 = WJ_出荷確定一覧.企業伝票番号 "
    xSql = xSql & " INNER JOIN"
    xSql = xSql & "       S_売上伝票MF "
	xSql = xSql & "    ON S_売上伝票MF.企業CD = S_売上伝票HF.企業CD "
	xSql = xSql & "   AND S_売上伝票MF.企業伝票番号 = S_売上伝票HF.企業伝票番号 "
	xSql = xSql & " LEFT JOIN ( "	
	xSql = xSql & "     SELECT "	
	xSql = xSql & "          企業CD "
	xSql = xSql & "         ,仕入先CD "
	xSql = xSql & "         ,MAX(買掛締年月日) AS 最大買掛締年月日 "
	xSql = xSql & "     FROM VJ_買掛締 "
	xSql = xSql & "     GROUP BY 企業CD, 仕入先CD "
	xSql = xSql & "     ) AS 買掛締F "
	xSql = xSql & "     ON S_売上伝票HF.企業CD = 買掛締F.企業CD "
	xSql = xSql & "    AND S_売上伝票HF.仕入先CD = 買掛締F.仕入先CD "
	xSql = xSql & "LEFT JOIN ( "
	xSql = xSql & cfGetSubQuery_TenpoShiyoShokuzai(xObjSelectItem)
	xSql = xSql & ") AS VM_店舗使用食材単価一覧 "
	xSql = xSql & "     ON S_売上伝票HF.企業CD = VM_店舗使用食材単価一覧.企業CD "
	xSql = xSql & "    AND S_売上伝票MF.企業食材CD = VM_店舗使用食材単価一覧.企業食材CD "
	xSql = xSql & "    AND S_売上伝票HF.店舗CD = VM_店舗使用食材単価一覧.店舗CD "
	xSql = xSql & "    AND S_売上伝票HF.仕入先CD = VM_店舗使用食材単価一覧.仕入先CD "
	xSql = xSql & "    AND S_売上伝票MF.業者食材CD = VM_店舗使用食材単価一覧.業者食材CD "
	xSql = xSql & "    AND S_売上伝票HF.出荷日 >= VM_店舗使用食材単価一覧.開始日 "
	xSql = xSql & "    AND S_売上伝票HF.出荷日 < VM_店舗使用食材単価一覧.終了日 "
	xSql = xSql & "LEFT JOIN M_企業仕入先 "
	xSql = xSql & "     ON M_企業仕入先.企業CD = S_売上伝票HF.企業CD "
	xSql = xSql & "    AND M_企業仕入先.仕入先CD = S_売上伝票HF.仕入先CD "
	xSql = xSql & "LEFT JOIN M_店舗 "
	xSql = xSql & "     ON M_店舗.企業CD = S_売上伝票HF.企業CD "
	xSql = xSql & "    AND M_店舗.店舗CD = S_売上伝票HF.店舗CD "
	xSql = xSql & "LEFT JOIN S_入出荷予定伝票HF "
	xSql = xSql & "     ON S_入出荷予定伝票HF.企業CD = S_売上伝票HF.企業CD "
	xSql = xSql & "    AND S_入出荷予定伝票HF.企業伝票番号 = S_売上伝票HF.企業伝票番号 "
	xSql = xSql & "LEFT JOIN S_入出荷予定伝票MF "
	xSql = xSql & "     ON S_入出荷予定伝票MF.企業CD = S_売上伝票MF.企業CD "
	xSql = xSql & "    AND S_入出荷予定伝票MF.企業伝票番号 = S_売上伝票MF.企業伝票番号 "
	xSql = xSql & "    AND S_入出荷予定伝票MF.行番号 = S_売上伝票MF.行番号 "
	xSql = xSql & "LEFT JOIN S_売上伝票ｻﾌﾞHF "
	xSql = xSql & "     ON S_売上伝票ｻﾌﾞHF.企業CD = S_売上伝票HF.企業CD "
	xSql = xSql & "    AND S_売上伝票ｻﾌﾞHF.企業伝票番号 = S_売上伝票HF.企業伝票番号 "
	xSql = xSql & "WHERE WJ_出荷確定一覧.ﾏｽﾀ単価反映ﾌﾗｸﾞ = 1 "
	xSql = xSql & "  AND WJ_出荷確定一覧.SESSIONID = ? "
	xSql = xSql & "  AND WJ_出荷確定一覧.作成日時 = ? "
    Call xParameterList.AddVarchar(apstrSessionID, 20)	            'SessionID…Varchar(20)
    Call xParameterList.AddVarchar(apstrSysDate, 19)	            '更新日付…Varchar(19)
	xSql = xSql & "ORDER BY S_売上伝票HF.企業CD, S_売上伝票HF.企業伝票番号, S_売上伝票MF.行番号 "
    
    Call csSQLMonitorLog("meisai_ajax_search.asp", "afMstTanakaHanei2", xSql, xParameterList)
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xMstTankaCnt, xMstTankaList, "afMstTanakaHanei(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG, SQL_DATA_NONE
	    apintResult = P_CON_MEISAI_RESULT_ERROR
    	Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
        xParameterList.Clear()
	End Select

	'買掛締チェック
	xIdx = 0
	Do While xIdx <= UBound(xMstTankaList, 2)
		If xMstTankaList(P_CON_COL_MST_SHIME_DATE, xIdx) >= xMstTankaList(P_CON_COL_MST_SHUKKA_DATE, xIdx) Then
			apintResult = P_CON_MEISAI_RESULT_KAIKAKE_SHIME
    	    Set xParameterList = Nothing
			Exit Function
		End If
		xIdx = xIdx +1
	Loop
    
	objConn.BeginTrans			'トランザクション
	
	'更新データループ
	xIdx = 0
	Do While xIdx <= UBound(xMstTankaList, 2)
        xMstKigyoCD         = CLng(xMstTankaList(P_CON_COL_MST_KIGYO_CD, xIdx))
        xMstDenpyoNo        = CLng(xMstTankaList(P_CON_COL_MST_DENPYO_NO, xIdx))
        xMstTaxHasuuKeta    = CLng(xMstTankaList(P_CON_COL_MST_TAX_HASUU_KETA, xIdx))
        xMstTaxHasuuKbn     = CLng(xMstTankaList(P_CON_COL_MST_TAX_HASUU_KBN, xIdx))
        xMstHasuuKeta       = CLng(xMstTankaList(P_CON_COL_MST_HASUU_KETA, xIdx))
        xMstHasuuKbn        = CLng(xMstTankaList(P_CON_COL_MST_HASUU_KBN, xIdx))
        xMstTankaHaneiKbn   = CLng(xMstTankaList(P_CON_COL_MST_TANKA_HANEI_KBN, xIdx))
		xMstKenpinFlg       = CLng(afIIf(IsNull(xMstTankaList(P_CON_COL_MST_KENPIN_FLG, xIdx)), 1, xMstTankaList(P_CON_COL_MST_KENPIN_FLG, xIdx)))
        xMstFcKbn           = CLng(xMstTankaList(P_CON_COL_MST_FC_KBN, xIdx))
		If CDbl(xMstTankaList(P_CON_COL_MST_SHOHIZEI_RITU, xIdx)) <> 0 Then
		    xstrTaxRate = CDbl(xMstTankaList(P_CON_COL_MST_SHOHIZEI_RITU, xIdx))
		Else
		    If xMstTankaList(P_CON_COL_MST_SHUKKA_DATE, xIdx) < xstrNewTaxStartDate Then
			    xstrTaxRate = xstrOldTaxRate
		    Else
			    xstrTaxRate = xstrNewTaxRate
		    End If
        End If
        
        xMstDenpyoGokeiKingaku = 0
        xMstDenpyoTaxTaishoKingaku = 0
        xMstDenpyoTaxKingaku = 0
        xMstTenpoGokeiKingaku = 0
        xMstTenpoTaxTaishoKingaku = 0
        xMstTenpoTaxKingaku = 0

        xMstDenpyoGokeiKingaku2 = 0
        xMstDenpyoTaxTaishoKingaku2 = 0
        xMstDenpyoTaxKingaku2 = 0
        xMstTenpoGokeiKingaku2 = 0
        xMstTenpoTaxTaishoKingaku2 = 0
        xMstTenpoTaxKingaku2 = 0

        xMstDenpyoTax_InKingaku = 0
        xMstTenpoTax_InKingaku = 0

        xMstDenpyoTax_InKingaku2 = 0
        xMstTenpoTax_InKingaku2 = 0

		'再計算処理
		Erase xMstGyoNo
		Erase xMstSoubahinKbn
		Erase xMstUriageTanka
		Erase xMstUriageKingaku
		Erase xMstTenpoUriageTanka
		Erase xMstTenpoUriageKingaku
		
		xIdx2 = 0
		Do While xIdx <= UBound(xMstTankaList, 2)
            xMstTaxKbn = CLng(xMstTankaList(P_CON_COL_MST_TAX_KBN, xIdx2))

			Redim Preserve xMstGyoNo(xIdx2)
			Redim Preserve xMstSoubahinKbn(xIdx2)
			Redim Preserve xMstUriageTanka(xIdx2)
			Redim Preserve xMstUriageKingaku(xIdx2)
			Redim Preserve xMstTenpoUriageTanka(xIdx2)
			Redim Preserve xMstTenpoUriageKingaku(xIdx2)
			
			xMstGyoNo(xIdx2) = xMstTankaList(P_CON_COL_MST_GYO_NO, xIdx)
			xMstSoubahinKbn(xIdx2) = CLng(xMstTankaList(P_CON_COL_MST_SOUBA_KBN, xIdx))
			If xMstSoubahinKbn(xIdx2) = 2 Then
				'相場品
				'売上金額 = 端数処理(S_売上伝票MF.売上単価 * S_売上伝票MF.売上数量)
				'売上金額(入出荷) = 端数処理(S_入出荷予定伝票MF.仕入単価 *  S_売上伝票MF.売上数量)
				xMstUriageKingaku(xIdx2) = afRoundSyori(xMstTankaList(P_CON_COL_MST_HONBU_PRICE_OLD_U, xIdx) * xMstTankaList(P_CON_COL_MST_URIAGE_SUURYO, xIdx), xMstHasuuKeta, xMstHasuuKbn)
				xMstUriageKingaku2 = afRoundSyori(xMstTankaList(P_CON_COL_MST_HONBU_PRICE_OLD_Y, xIdx) * xMstTankaList(P_CON_COL_MST_URIAGE_SUURYO, xIdx), xMstHasuuKeta, xMstHasuuKbn)
				If xMstFcKbn = 0 Then
					'FC区分=0 → 
					'店舗売上金額 = 端数処理(売上伝票MF.売上単価 * S_売上伝票MF.売上数量)
					'店舗売上金額(入出荷) = 端数処理(S_入出荷予定伝票MF.仕入単価 * S_売上伝票MF.売上数量)
					xMstTenpoUriageKingaku(xIdx2) = afRoundSyori(xMstTankaList(P_CON_COL_MST_HONBU_PRICE_OLD_U, xIdx) * xMstTankaList(P_CON_COL_MST_URIAGE_SUURYO, xIdx), xMstHasuuKeta, xMstHasuuKbn)
				    xMstTenpoUriageKingaku2 = afRoundSyori(xMstTankaList(P_CON_COL_MST_HONBU_PRICE_OLD_Y, xIdx) * xMstTankaList(P_CON_COL_MST_URIAGE_SUURYO, xIdx), xMstHasuuKeta, xMstHasuuKbn)
				Else
					'FC区分=1 → 
					'店舗売上金額 = 端数処理(売上伝票MF.店舗売上単価 * S_売上伝票MF.売上数量)
					'店舗売上金額(入出荷) = 端数処理(S_入出荷予定伝票MF.店舗仕入単価 * S_売上伝票MF.仕入数量)
				    xMstTenpoUriageKingaku(xIdx2) = afRoundSyori(xMstTankaList(P_CON_COL_MST_TENPO_PRICE_OLD_U, xIdx) * xMstTankaList(P_CON_COL_MST_URIAGE_SUURYO, xIdx), xMstHasuuKeta, xMstHasuuKbn)
				    xMstTenpoUriageKingaku2 = afRoundSyori(xMstTankaList(P_CON_COL_MST_TENPO_PRICE_OLD_Y, xIdx) * xMstTankaList(P_CON_COL_MST_URIAGE_SUURYO, xIdx), xMstHasuuKeta, xMstHasuuKbn)
                End If
			Else
				'通常
				'売上単価 = 本部売価
				'売上金額 = 端数処理(本部売価 * S_売上伝票MF.売上数量)
				'売上金額(入出荷) = 売上金額(=端数処理(本部売価 * S_売上伝票MF.売上数量))
				xMstUriageTanka(xIdx2) = xMstTankaList(P_CON_COL_MST_HONBU_PRICE, xIdx)
				xMstUriageKingaku(xIdx2) = afRoundSyori(xMstTankaList(P_CON_COL_MST_HONBU_PRICE, xIdx) * xMstTankaList(P_CON_COL_MST_URIAGE_SUURYO, xIdx), xMstHasuuKeta, xMstHasuuKbn)
				xMstUriageKingaku2 = xMstUriageKingaku(xIdx2)
				If xMstFcKbn = 0 Then
					'FC区分=0 → 
					'店舗売上単価 = 本部売価
					'店舗売上金額 = 端数処理(本部売価 * S_売上伝票MF.売上数量)
					'店舗売上金額(入出荷) = 店舗売上金額(=端数処理(本部売価 * S_売上伝票MF.売上数量))
					xMstTenpoUriageTanka(xIdx2) = xMstTankaList(P_CON_COL_MST_HONBU_PRICE, xIdx)
				    xMstTenpoUriageKingaku(xIdx2) = afRoundSyori(xMstTankaList(P_CON_COL_MST_HONBU_PRICE, xIdx) * xMstTankaList(P_CON_COL_MST_URIAGE_SUURYO, xIdx), xMstHasuuKeta, xMstHasuuKbn)
				    xMstTenpoUriageKingaku2 = xMstTenpoUriageKingaku(xIdx2)
				Else
					'FC区分=1 → 
					'店舗売上単価 = 店舗売価
					'店舗売上金額 = 端数処理(店舗売価 * S_売上伝票MF.売上数量)
					'店舗売上金額(入出荷) = 店舗売上金額(=端数処理(店舗売価 * S_売上伝票MF.売上数量))
					xMstTenpoUriageTanka(xIdx2) = xMstTankaList(P_CON_COL_MST_TENPO_PRICE, xIdx)
				    xMstTenpoUriageKingaku(xIdx2) = afRoundSyori(xMstTankaList(P_CON_COL_MST_TENPO_PRICE, xIdx) * xMstTankaList(P_CON_COL_MST_URIAGE_SUURYO, xIdx), xMstHasuuKeta, xMstHasuuKbn)
				    xMstTenpoUriageKingaku2 = xMstTenpoUriageKingaku(xIdx2)
				End If
			End If
			'集計
			'伝票合計金額 = 売上金額の集計
			'店舗伝票合計金額 = 店舗売上金額の集計
			xMstDenpyoGokeiKingaku = xMstDenpyoGokeiKingaku + xMstUriageKingaku(xIdx2) 
			xMstTenpoGokeiKingaku = xMstTenpoGokeiKingaku + xMstTenpoUriageKingaku(xIdx2) 
			If xMstTaxKbn = 0 Then
			    '消費税区分 = 0(外税)
			    '伝票外税対象金額 = 売上金額の集計
			    '店舗伝票外税対象金額 = 店舗売上金額の集計
				xMstDenpyoTaxTaishoKingaku = xMstDenpyoTaxTaishoKingaku + xMstUriageKingaku(xIdx2) 
				xMstTenpoTaxTaishoKingaku = xMstTenpoTaxTaishoKingaku + xMstTenpoUriageKingaku(xIdx2)
			ElseIf xMstTaxKbn = 1 Then
			    '消費税区分 = 1(内税)
			    '伝票内税消費税金額 = 【売上金額 * 消費税率 / (100 + 消費税率)】の集計
			    '店舗伝票内税消費税金額 = 【店舗売上金額 * 消費税率 / (100 + 消費税率)】の集計
			    xMstDenpyoTax_InKingaku = xMstDenpyoTax_InKingaku + afCalcTax_In(xMstUriageKingaku(xIdx2), xstrTaxRate, xMstTaxHasuuKeta, xMstTaxHasuuKbn)
			    xMstTenpoTax_InKingaku = xMstTenpoTax_InKingaku + afCalcTax_In(xMstTenpoUriageKingaku(xIdx2), xstrTaxRate, xMstTaxHasuuKeta, xMstTaxHasuuKbn)
			    If xMstTankaHaneiKbn = 1 and xMstKenpinFlg = 0 Then
			        '伝票内税消費税金額(入出荷ｻﾌﾞ) = 【売上金額(入出荷) * 消費税率 / (100 + 消費税率)】の集計
			        '店舗伝票内税消費税金額(入出荷ｻﾌﾞ) = 【店舗売上金額(入出荷) * 消費税率 / (100 + 消費税率)】の集計
			        xMstDenpyoTax_InKingaku2 = xMstDenpyoTax_InKingaku2 + afCalcTax_In(xMstUriageKingaku2, xstrTaxRate, xMstTaxHasuuKeta, xMstTaxHasuuKbn)
			        xMstTenpoTax_InKingaku2 = xMstTenpoTax_InKingaku2 + afCalcTax_In(xMstTenpoUriageKingaku2, xstrTaxRate, xMstTaxHasuuKeta, xMstTaxHasuuKbn)
			    End If
			End If

		    If xMstTankaHaneiKbn = 1 and xMstKenpinFlg = 0 Then
			    '伝票合計金額(入出荷) = 売上金額(入出荷)の集計
			    '店舗伝票合計金額(入出荷) = 店舗(入出荷)金額の集計
                xMstDenpyoGokeiKingaku2 = xMstDenpyoGokeiKingaku2 + xMstUriageKingaku2
                xMstTenpoGokeiKingaku2 = xMstTenpoGokeiKingaku2 + xMstTenpoUriageKingaku2
			    If xMstTaxKbn = 0 Then
			        '消費税区分 = 0(外税)
			        '伝票外税対象金額(入出荷) = 売上金額(入出荷)の集計
			        '店舗伝票外税対象金額(入出荷) = 店舗売上金額(入出荷)の集計
			        xMstDenpyoTaxTaishoKingaku2 = xMstDenpyoTaxTaishoKingaku2 + xMstUriageKingaku2
			        xMstTenpoTaxTaishoKingaku2 = xMstTenpoTaxTaishoKingaku2 + xMstTenpoUriageKingaku2
			    End If
			End If

			'キーブレイク判定
			If (xIdx = UBound(xMstTankaList, 2)) Then
			    '最終レコードの場合ﾙｰﾌﾟを抜ける
				Exit Do
			End If
			If (xMstKigyoCD <> CLng(xMstTankaList(P_CON_COL_MST_KIGYO_CD, xIdx + 1))) Or (xMstDenpyoNo <> CLng(xMstTankaList(P_CON_COL_MST_DENPYO_NO, xIdx + 1))) Then
			    '現レコードと次レコードの企業CDか企業伝票番号が異なる場合ﾙｰﾌﾟを抜ける
				Exit Do
			End If

			xIdx = xIdx + 1
			xIdx2 = xIdx2 + 1
		Loop

		'消費税額計算(伝票外税消費税金額、店舗伝票外税消費税金額)
		xMstDenpyoTaxKingaku = afCalcTax(xMstDenpyoTaxTaishoKingaku, xstrTaxRate, xMstTaxHasuuKeta, xMstTaxHasuuKbn)
		xMstTenpoTaxKingaku = afCalcTax(xMstTenpoTaxTaishoKingaku, xstrTaxRate, xMstTaxHasuuKeta, xMstTaxHasuuKbn)
	    If xMstTankaHaneiKbn = 1 and xMstKenpinFlg = 0 Then
    		'消費税額計算(伝票外税消費税金額(入出荷)、店舗伝票外税消費税金額(入出荷))
		    xMstDenpyoTaxKingaku2 = afCalcTax(xMstDenpyoTaxTaishoKingaku2, xstrTaxRate, xMstTaxHasuuKeta, xMstTaxHasuuKbn)
		    xMstTenpoTaxKingaku2 = afCalcTax(xMstTenpoTaxTaishoKingaku2, xstrTaxRate, xMstTaxHasuuKeta, xMstTaxHasuuKbn)
		End If

		For xIdx2 = 0 To UBound(xMstGyoNo)
			If xMstSoubahinKbn(xIdx2) <> 2 Then
				'相場品でないときマスタ単価反映
                'SQL文（S_売上伝票MF更新）
                xSql = ""
                xSql = xSql & "UPDATE S_売上伝票MF "
                xSql = xSql & "SET 店舗売上単価 = ? "	
                xSql = xSql & "   ,店舗売上金額 = ? "
                xSql = xSql & "   ,売上単価 = ? "
                xSql = xSql & "   ,売上金額 = ? "
                xSql = xSql & "   ,ﾕｰｻﾞID = ? "
                xSql = xSql & "   ,更新日付 = ? "
                Call xParameterList.AddMoney(xMstTenpoUriageTanka(xIdx2))		'店舗売上単価…Money
                Call xParameterList.AddMoney(xMstTenpoUriageKingaku(xIdx2))		'店舗売上金額…Money
                Call xParameterList.AddMoney(xMstUriageTanka(xIdx2))	        '売上単価…Money
                Call xParameterList.AddMoney(xMstUriageKingaku(xIdx2))	        '売上金額…Money
                Call xParameterList.AddVarchar(apstrLogonUserId, 8)		        'ﾕｰｻﾞID…Varchar(8)
                Call xParameterList.AddVarchar(apstrSysDate, 19)	            '更新日付…Varchar(19)
                xSql = xSql & "WHERE 企業CD = ? "
                xSql = xSql & "  AND 企業伝票番号 = ? "
                xSql = xSql & "  AND 行番号 = ? "
                Call xParameterList.AddNumeric(xMstKigyoCD, 8, 0)		'企業CD:Numeric(8, 0)
                Call xParameterList.AddNumeric(xMstDenpyoNo, 8, 0)		'企業伝票番号:Numeric(8, 0)
                Call xParameterList.AddNumeric(xMstGyoNo(xIdx2), 2, 0)	'行番号:Numeric(8, 0)

                '操作ログ
                Call csPutActionLog_Param("action_asp", "更新", xSql, xParameterList, apstrLogName, "S", aplngLogonShiiresakiCd)
                Call csSQLMonitorLog("meisai_ajax_search.asp", "afMstTanakaHanei3", xSql, xParameterList)
                
                'UPDATE実行
                If Not cfExecSql_Param(xSql, xParameterList, xUpdInsCnt, "afMstTanakaHanei(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
                    apintResult = P_CON_MEISAI_RESULT_ERROR
                    objConn.RollbackTrans           'ロールバック
	                Set xParameterList = Nothing
                    Exit Function
                End If

                xParameterList.Clear()
            End If
        Next

		'SQL文（S_売上伝票HF更新）
        xSql = ""
        xSql = xSql & "UPDATE S_売上伝票HF "
        xSql = xSql & "SET 店舗伝票合計金額 = ? "
        xSql = xSql & "   ,店舗伝票外税対象金額 = ? "
        xSql = xSql & "   ,店舗伝票外税消費税金額 = ? "
        xSql = xSql & "   ,伝票合計金額 = ? "	
        xSql = xSql & "   ,伝票外税対象金額 = ? "
        xSql = xSql & "   ,伝票外税消費税金額 = ? "
        xSql = xSql & "   ,ﾕｰｻﾞID = ? "
        xSql = xSql & "   ,更新日付 = ? "
        Call xParameterList.AddMoney(xMstTenpoGokeiKingaku)		    '店舗伝票合計金額…Money
        Call xParameterList.AddMoney(xMstTenpoTaxTaishoKingaku)	    '店舗伝票外税対象金額…Money
        Call xParameterList.AddMoney(xMstTenpoTaxKingaku)	        '店舗伝票外税消費税金額…Money
        Call xParameterList.AddMoney(xMstDenpyoGokeiKingaku)		'伝票合計金額…Money
        Call xParameterList.AddMoney(xMstDenpyoTaxTaishoKingaku)	'伝票外税対象金額…Money
        Call xParameterList.AddMoney(xMstDenpyoTaxKingaku)	        '伝票外税消費税金額…Money
        Call xParameterList.AddVarchar(apstrLogonUserId, 8)		    'ﾕｰｻﾞID…Varchar(8)
        Call xParameterList.AddVarchar(apstrSysDate, 19)	        '更新日付…Varchar(19)
        xSql = xSql & "WHERE 企業CD = ? "
        xSql = xSql & "  AND 企業伝票番号 = ? "
        Call xParameterList.AddNumeric(xMstKigyoCD, 8, 0)		'企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xMstDenpyoNo, 8, 0)		'企業伝票番号:Numeric(8, 0)

        '操作ログ
        Call csPutActionLog_Param("action_asp", "更新", xSql, xParameterList, apstrLogName, "S", aplngLogonShiiresakiCd)
        Call csSQLMonitorLog("meisai_ajax_search.asp", "afMstTanakaHanei4", xSql, xParameterList)
        
        'UPDATE実行
        If Not cfExecSql_Param(xSql, xParameterList, xUpdInsCnt, "afMstTanakaHanei(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
            apintResult = P_CON_MEISAI_RESULT_ERROR
            objConn.RollbackTrans           'ロールバック
            Set xParameterList = Nothing
            Exit Function
        End If

        xParameterList.Clear()

		'SQL文（S_売上伝票ｻﾌﾞHF更新）
        xSql = ""
        xSql = xSql & "UPDATE S_売上伝票ｻﾌﾞHF "
        xSql = xSql & "SET 伝票内税消費税金額 = ? "	
        xSql = xSql & "   ,店舗伝票内税消費税金額 = ? "
        xSql = xSql & "   ,ﾕｰｻﾞID = ? "
        xSql = xSql & "   ,更新日付 = ? "
        Call xParameterList.AddMoney(xMstDenpyoTax_InKingaku)	    '伝票内税消費税金額…Money
        Call xParameterList.AddMoney(xMstTenpoTax_InKingaku)	    '店舗伝票内税消費税金額…Money
        Call xParameterList.AddVarchar(apstrLogonUserId, 8)		    'ﾕｰｻﾞID…Varchar(8)
        Call xParameterList.AddVarchar(apstrSysDate, 19)	        '更新日付…Varchar(19)
        xSql = xSql & "WHERE 企業CD = ? "
        xSql = xSql & "  AND 企業伝票番号 = ? "
        Call xParameterList.AddNumeric(xMstKigyoCD, 8, 0)		'企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xMstDenpyoNo, 8, 0)		'企業伝票番号:Numeric(8, 0)

        '操作ログ
        Call csPutActionLog_Param("action_asp", "更新", xSql, xParameterList, apstrLogName, "S", aplngLogonShiiresakiCd)
        Call csSQLMonitorLog("meisai_ajax_search.asp", "afMstTanakaHanei5", xSql, xParameterList)
        
        'UPDATE実行
        If Not cfExecSql_Param(xSql, xParameterList, xUpdInsCnt, "afMstTanakaHanei(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
            apintResult = P_CON_MEISAI_RESULT_ERROR
            objConn.RollbackTrans           'ロールバック
            Set xParameterList = Nothing
            Exit Function
        End If

        xParameterList.Clear()

	    If xMstTankaHaneiKbn = 1 and xMstKenpinFlg = 0 Then

		    For xIdx2 = 0 To UBound(xMstGyoNo)

                If xMstSoubahinKbn(xIdx2) <> 2 Then
                    '相場品でないときマスタ単価反映
		            'SQL文（S_入出荷予定伝票MF更新）
                    xSql = ""
                    xSql = xSql & "UPDATE S_入出荷予定伝票MF "
                    xSql = xSql & "SET 仕入単価 = ? "	
                    xSql = xSql & "   ,仕入金額 = ? "
                    xSql = xSql & "   ,店舗仕入単価 = ? "
                    xSql = xSql & "   ,店舗仕入金額 = ? "
                    xSql = xSql & "   ,ﾕｰｻﾞID = ? "
                    xSql = xSql & "   ,更新日付 = ? "
                    Call xParameterList.AddMoney(xMstUriageTanka(xIdx2))	    '売上単価…Money
                    Call xParameterList.AddMoney(xMstUriageKingaku(xIdx2))	    '売上金額…Money
                    Call xParameterList.AddMoney(xMstTenpoUriageTanka(xIdx2))	'店舗売上単価…Money
                    Call xParameterList.AddMoney(xMstTenpoUriageKingaku(xIdx2))	'店舗売上金額…Money
                    Call xParameterList.AddVarchar(apstrLogonUserId, 8)		    'ﾕｰｻﾞID…Varchar(8)
                    Call xParameterList.AddVarchar(apstrSysDate, 19)	        '更新日付…Varchar(19)
                    xSql = xSql & "WHERE 企業CD = ? "
                    xSql = xSql & "  AND 企業伝票番号 = ? "
                    xSql = xSql & "  AND 行番号 = ? "
                    Call xParameterList.AddNumeric(xMstKigyoCD, 8, 0)		'企業CD:Numeric(8, 0)
                    Call xParameterList.AddNumeric(xMstDenpyoNo, 8, 0)		'企業伝票番号:Numeric(8, 0)
                    Call xParameterList.AddNumeric(xMstGyoNo(xIdx2), 2, 0)	'行番号:Numeric(8, 0)

                    '操作ログ
                    Call csPutActionLog_Param("action_asp", "更新", xSql, xParameterList, apstrLogName, "S", aplngLogonShiiresakiCd)
                    Call csSQLMonitorLog("meisai_ajax_search.asp", "afMstTanakaHanei6", xSql, xParameterList)
                
                    'UPDATE実行
                    If Not cfExecSql_Param(xSql, xParameterList, xUpdInsCnt, "afMstTanakaHanei(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
                        apintResult = P_CON_MEISAI_RESULT_ERROR
                        objConn.RollbackTrans           'ロールバック
                        Set xParameterList = Nothing
                        Exit Function
                    End If

                    xParameterList.Clear()
                End If

		    Next

	        'SQL文（S_入出荷予定伝票HF更新）
            xSql = ""
            xSql = xSql & "UPDATE S_入出荷予定伝票HF "
            xSql = xSql & "SET 伝票合計金額 = ? "	
            xSql = xSql & "   ,伝票外税対象金額 = ? "
            xSql = xSql & "   ,伝票外税消費税金額 = ? "
            xSql = xSql & "   ,店舗伝票合計金額 = ? "
            xSql = xSql & "   ,店舗伝票外税対象金額 = ? "
            xSql = xSql & "   ,店舗伝票外税消費税金額 = ? "
            xSql = xSql & "   ,ﾕｰｻﾞID = ? "
            xSql = xSql & "   ,更新日付 = ? "
            Call xParameterList.AddMoney(xMstDenpyoGokeiKingaku2)	    '売上単価…Money
            Call xParameterList.AddMoney(xMstDenpyoTaxTaishoKingaku2)	'売上金額…Money
            Call xParameterList.AddMoney(xMstDenpyoTaxKingaku2)	        '店舗売上単価…Money
            Call xParameterList.AddMoney(xMstTenpoGokeiKingaku2)	    '店舗売上金額…Money
            Call xParameterList.AddMoney(xMstTenpoTaxTaishoKingaku2)	'店舗売上金額…Money
            Call xParameterList.AddMoney(xMstTenpoTaxKingaku2)	        '店舗売上金額…Money
            Call xParameterList.AddVarchar(apstrLogonUserId, 8)		    'ﾕｰｻﾞID…Varchar(8)
            Call xParameterList.AddVarchar(apstrSysDate, 19)	        '更新日付…Varchar(19)
            xSql = xSql & "WHERE 企業CD = ? "
            xSql = xSql & "  AND 企業伝票番号 = ? "
            Call xParameterList.AddNumeric(xMstKigyoCD, 8, 0)		'企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(xMstDenpyoNo, 8, 0)		'企業伝票番号:Numeric(8, 0)

            '操作ログ
            Call csPutActionLog_Param("action_asp", "更新", xSql, xParameterList, apstrLogName, "S", aplngLogonShiiresakiCd)
            Call csSQLMonitorLog("meisai_ajax_search.asp", "afMstTanakaHanei7", xSql, xParameterList)
            
            'UPDATE実行
            If Not cfExecSql_Param(xSql, xParameterList, xUpdInsCnt, "afMstTanakaHanei(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
                apintResult = P_CON_MEISAI_RESULT_ERROR
                objConn.RollbackTrans           'ロールバック
                Set xParameterList = Nothing
                Exit Function
            End If

            xParameterList.Clear()

	        'SQL文（S_入出荷予定伝票ｻﾌﾞHF更新）
            xSql = ""
            xSql = xSql & "UPDATE S_入出荷予定伝票ｻﾌﾞHF "
            xSql = xSql & "SET 伝票内税消費税金額 = ? "	
            xSql = xSql & "   ,店舗伝票内税消費税金額 = ? "
            xSql = xSql & "   ,ﾕｰｻﾞID = ? "
            xSql = xSql & "   ,更新日付 = ? "
            Call xParameterList.AddMoney(xMstDenpyoTax_InKingaku2)	'伝票内税消費税金額…Money
            Call xParameterList.AddMoney(xMstTenpoTax_InKingaku2)	'店舗伝票内税消費税金額…Money
            Call xParameterList.AddVarchar(apstrLogonUserId, 8)		'ﾕｰｻﾞID…Varchar(8)
            Call xParameterList.AddVarchar(apstrSysDate, 19)	    '更新日付…Varchar(19)
            xSql = xSql & "WHERE 企業CD = ? "
            xSql = xSql & "  AND 企業伝票番号 = ? "
            Call xParameterList.AddNumeric(xMstKigyoCD, 8, 0)		'企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(xMstDenpyoNo, 8, 0)		'企業伝票番号:Numeric(8, 0)

            '操作ログ
            Call csPutActionLog_Param("action_asp", "更新", xSql, xParameterList, apstrLogName, "S", aplngLogonShiiresakiCd)
            Call csSQLMonitorLog("meisai_ajax_search.asp", "afMstTanakaHanei8", xSql, xParameterList)
            
            'UPDATE実行
            If Not cfExecSql_Param(xSql, xParameterList, xUpdInsCnt, "afMstTanakaHanei(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
                apintResult = P_CON_MEISAI_RESULT_ERROR
                objConn.RollbackTrans           'ロールバック
                Set xParameterList = Nothing
                Exit Function
            End If

            xParameterList.Clear()

        End If
        
		xIdx = xIdx +1
	Loop

	objConn.CommitTrans		'コミット
'	objConn.RollbackTrans   'デバッグ用ロールバック

	Set xParameterList = Nothing

	afMstTanakaHanei = True
	
End Function


Function afSearchDenpyoSQL()
'************************************************************************
'*	関数名		: Function afSearchDenpyoSQL
'*	機能概要	: 伝票検索
'*	引数		: なし
'*	戻り値		: なし
'*	備考		:
'*  更新履歴    : Rev 14.3.17  新規作成 by 内田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()

	afSearchDenpyoSQL = false
    Call csMonitorLog("meisai_ajax_search.asp", "afSearchDenpyoSQL1")
	Set xParameterList = New ParameterList
	
	'SQL文
	xSql = "SELECT S_売上伝票HF.企業伝票番号 "
	xSql = xSql & "FROM S_売上伝票HF "
	xSql = xSql & "WHERE 仕入先CD = ? "
	xSql = xSql & "  AND 企業CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		    '企業CD:Numeric(8, 0)
    If xintDenpyoType = P_CON_DENPYO_KIGYO Then
	    xSql = xSql & "  AND 企業伝票番号 = ? "
    Else
	    xSql = xSql & "  AND 仕入先企業伝票番号 = ? "
	End If
    Call xParameterList.AddNumeric(xlngDenpyoNo_From, 8, 0)		'伝票番号:Numeric(8, 0)
	
	xSql = xSql & "  AND (    S_売上伝票HF.仕入先営業所CD = ? "
	xSql = xSql & "        OR (    S_売上伝票HF.仕入先営業所CD <> ? "
    Call xParameterList.AddNumeric(aplngEigyoshoCd, 8, 0)	'営業所CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(aplngEigyoshoCd, 8, 0)	'営業所CD:Numeric(8, 0)
    If 	aplngEigyoshoCd <> 0 Then
        '◆ログイン営業所が設定されている場合（ログイン営業所<>0)
        xSql = xSql & "             AND EXISTS ( "
        xSql = xSql & "                 SELECT 'X' "
        xSql = xSql & "                 FROM M_仕入先営業所設定 "
        xSql = xSql & "                 WHERE M_仕入先営業所設定.企業CD = S_売上伝票HF.企業CD "
        xSql = xSql & "                   AND M_仕入先営業所設定.仕入先CD = S_売上伝票HF.仕入先CD "
        xSql = xSql & "                   AND M_仕入先営業所設定.店舗CD = S_売上伝票HF.店舗CD "
        xSql = xSql & "                   AND M_仕入先営業所設定.仕入先CD = ? "
        xSql = xSql & "                   AND M_仕入先営業所設定.営業所CD = ? "
        xSql = xSql & "                 ) "
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(aplngEigyoshoCd, 8, 0)	        '営業所CD:Numeric(8, 0)
        Call csMonitorLog("meisai_ajax_search.asp", "afSearchDenpyoSQL2")
    Else
        '◆ログイン営業所が設定されていない場合（ログイン営業所=0)
	    xSql = xSql & "             AND NOT EXISTS ( "
	    xSql = xSql & "                 SELECT 'X' "
	    xSql = xSql & "                 FROM M_仕入先営業所設定 "
	    xSql = xSql & "                 WHERE M_仕入先営業所設定.企業CD = S_売上伝票HF.企業CD "
	    xSql = xSql & "                   AND M_仕入先営業所設定.仕入先CD = S_売上伝票HF.仕入先CD "
	    xSql = xSql & "                   AND M_仕入先営業所設定.店舗CD = S_売上伝票HF.店舗CD "
	    xSql = xSql & "                   AND M_仕入先営業所設定.仕入先CD = ? "
	    xSql = xSql & "                 ) "
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
        Call csMonitorLog("meisai_ajax_search.asp", "afSearchDenpyoSQL3")
    End If
	xSql = xSql & "                 ) "
	xSql = xSql & "             ) "

    Call csSQLMonitorLog("meisai_ajax_search.asp", "afSearchDenpyoSQL", xSql, xParameterList)
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afSearchDenpyoSQL(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
	    apintResult = P_CON_MEISAI_RESULT_ERROR
    Case SQL_DATA_NONE
	    apintResult = P_CON_MEISAI_RESULT_DATA_NONE
	Case Else
		'SQL_SUCCESS
		afSearchDenpyoSQL = true
		xSearchKigyoDenpyoNo = xTempTbl(0, 0)
	End Select
	
	Set xParameterList = Nothing
	
End Function

Function afCalcTax(vintTaxTaishoKingaku, vstrTaxRate, vTaxHasuuKeta, vTaxHasuuKbn)
'************************************************************************
'*	関数名			: Function afCalcTax
'*	版数			: 001
'*	機能概要		: 消費税額計算（端数処理込み）
'*	引数			: vintTaxTaishoKingaku：外税対象金額(IN)
'*					: vstrTaxRate：消費税率(IN)
'*					: vTaxHasuuKeta：消費税端数桁数(IN)
'*					: vTaxHasuuKbn：消費税端数処理区分(IN)
'*	戻り値			: 端数処理された消費税額
'*	備考			:
'*  更新履歴        : Rev 14.3.17  新規作成 by 内田
'************************************************************************
Dim xKeta
Dim xMinus

	xKeta = 10 ^ (vTaxHasuuKeta - 1)
	if vintTaxTaishoKingaku<0 then
		xMinus=-1
	else
		xMinus=1
	end if
	
	Select Case vTaxHasuuKbn
	Case 0
		'切捨て
		afCalcTax = xMinus * Int(((abs(vintTaxTaishoKingaku) * vstrTaxRate / 100) / xKeta)) * xKeta
	Case 1
		'四捨五入
		afCalcTax = xMinus * Int(((abs(vintTaxTaishoKingaku) * vstrTaxRate / 100) / xKeta) + 0.5) * xKeta
	Case 2
		'切上げ
		afCalcTax = xMinus * Int(((abs(vintTaxTaishoKingaku) * vstrTaxRate / 100) / xKeta) + 0.9999) * xKeta
	End Select
End Function


Function afCalcTax_In(vintTaxTaishoKingaku, vstrTaxRate, vTaxHasuuKeta, vTaxHasuuKbn)
'************************************************************************
'*	関数名			: Function afCalcTax_In
'*	版数			: 001
'*	機能概要		: 消費税額計算（端数処理込み・内税）
'*	引数			: vintTaxTaishoKingaku：内税対象金額(IN)
'*					: vstrTaxRate：消費税率(IN)
'*					: vTaxHasuuKeta：消費税端数桁数(IN)
'*					: vTaxHasuuKbn：消費税端数処理区分(IN)
'*	戻り値			: 端数処理された消費税額
'*	備考			:
'*  更新履歴        : Rev 14.3.17  新規作成 by 内田
'************************************************************************
Dim xKeta
Dim xMinus

	xKeta = 10 ^ (vTaxHasuuKeta - 1)
	if vintTaxTaishoKingaku<0 then
		xMinus=-1
	else
		xMinus=1
	end if
	
	Select Case vTaxHasuuKbn
	Case 0
		'切捨て
		afCalcTax_In = xMinus * Int(((abs(vintTaxTaishoKingaku) * vstrTaxRate / (100 + vstrTaxRate)) / xKeta)) * xKeta
	Case 1
		'四捨五入
		afCalcTax_In = xMinus * Int(((abs(vintTaxTaishoKingaku) * vstrTaxRate / (100 + vstrTaxRate)) / xKeta) + 0.5) * xKeta
	Case 2
		'切上げ
		afCalcTax_In = xMinus * Int(((abs(vintTaxTaishoKingaku) * vstrTaxRate / (100 + vstrTaxRate)) / xKeta) + 0.9999) * xKeta
	End Select
End Function

Function afRoundSyori(vintTaxTaishoKingaku, vTaxHasuuKeta, vTaxHasuuKbn)
'************************************************************************
'*	関数名			: Function afRoundSyori
'*	版数			: 001
'*	機能概要		: 端数処理込み
'*	引数			: vintTaxTaishoKingaku：対象金額(IN)
'*					: vTaxHasuuKeta：端数桁数(IN)
'*					: vTaxHasuuKbn：処理区分(IN)
'*	戻り値			: 端数処理された額
'*	備考			:
'*  更新履歴        : Rev 14.3.17  新規作成 by 内田
'************************************************************************
Dim xKeta
Dim xMinus

	xKeta = 10 ^ (vTaxHasuuKeta - 1)
	if vintTaxTaishoKingaku<0 then
		xMinus=-1
	else
		xMinus=1
	end if
	
	Select Case vTaxHasuuKbn
	Case 0
		'切捨て
		afRoundSyori = xMinus * Int((abs(vintTaxTaishoKingaku) / xKeta)) * xKeta
	Case 1
		'四捨五入
		afRoundSyori = xMinus * Int((abs(vintTaxTaishoKingaku) / xKeta) + 0.5) * xKeta
	Case 2
		'切上げ
		afRoundSyori = xMinus * Int((abs(vintTaxTaishoKingaku) / xKeta) + 0.9999) * xKeta
	End Select
End Function

Function afIIf(vExpr, vTruepart, vFalsepart)
'************************************************************************
'*	関数名			: Function afIIf
'*	版数			: 001
'*	機能概要		: 式の評価によって、2 つの引数のうち 1 つを返します。
'*					: VBのIIf関数、C、Java、JavaScriptの三項演算子と同じです
'*	引数			: vExpr:評価対象の式
'*					: vTruepart:expr が真 (True) の場合に返す値または式
'*					: vFalsepart:expr が偽 (False) の場合に返す値または式
'*	戻り値			: vExprが真の場合 vTruepart、偽の場合 vFalsepart
'*	備考			:
'*  更新履歴        : Rev 14.3.17  新規作成 by 内田
'************************************************************************
	If vExpr Then afIIf = vTruepart Else afIIf = vFalsepart
End Function

%>
