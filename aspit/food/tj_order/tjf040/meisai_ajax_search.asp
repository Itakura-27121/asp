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
<!--#INCLUDE FILE="../tjf040/const.asp"-->
<!--#INCLUDE FILE="../tjf040/default_vbs.asp"-->
<!--#INCLUDE FILE="../tjf040/meisai_vbs.asp"-->
<!--#INCLUDE FILE="../tjf040/meisai_ajax_search_html.asp"-->
<!--#INCLUDE FILE="../tjf040/meisai_ajax_search_html_tablet.asp"-->
<!--#INCLUDE FILE="../tjf040/meisai_ajax_search_html_smartphone.asp"-->

<!--#INCLUDE FILE="../../../food/common_t/vbs_order.asp"-->
<%

'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理(初期画面、複写画面共通)
'*  備考        : 
'*  更新履歴    : Rev 14.2.12  新規作成 by 内田
'*              : Rev 14.7.24  WG_卸在庫引当食材の登録・ActionLog出力の障害対応 by 内田
'*              : Rev 14.10.22 MonitorLog出力 by 西野
'*              : Rev 14.10.29 SQLのレスポンスアップ対応 by 山村
'*              : Rev 14.12.2  発注区分対象追加対応 by 藤本
'*              : Rev 16.3.14  SQLのタイムアウトエラー修正 by 末永
'*              : Rev 16.5.19  No.16_007 ホンダ開発(#208) by 藤本
'*              : Rev 17.11.16 No.17_066 買掛締済の未検品、未出荷伝票の表示制御(s-50) by 吉村み
'*              : Rev 18.6.15  No.18_029  【ウオクニ様対応含む】使用日対応(s-856)対応 by 石川
'*              : Rev 18.9.4   No.18_037 レスポンス改善(s-867)対応 by 鈴木
'************************************************************************
	'■変数宣言
	Dim xintHiduke              '日付指定
    Dim xstrHidukeLbl           '指定日ラベル
	Dim xstrStartDate           '指定日
    Dim xlngKigyoCD             '企業CD
	Dim xstrKigyoNm             '企業名称
	Dim xstrTenpoCD             '店舗CD
    Dim xstrTenpoNm             '店舗名称
	Dim xintKamokuCD			'科目CD
	Dim xstrKamokuNm			'科目名称
	Dim xintHaisoPatternCD      '配送パターンCD
	Dim xstrHaisoPatternNm		'配送パターン名称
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
    Dim xlngShimeZumiKbn		'締済伝票表示区分

	Dim xintTekiyoFlg			'摘要非表示フラグ(0:非表示 1:表示)
	Dim xintBikoFlg             '備考非表示フラグ(0:非表示 1:表示)
	Dim xintHacchuKbnFlg		'発注区分対象表示フラグ(0:非表示 1:表示)
	Dim xintPickingbiFlg        'ﾋﾟｯｷﾝｸﾞ日非表示フラグ(0:非表示 1:表示)

    Dim xDenpyoSeigyoKbn        '伝票制御区分             
    Dim xintShoriMode           '0:検索実行 1:ページ遷移 2:出荷確定 3:マスタ単価反映 4:伝票検索実行

    Dim xShukkaTaishoList()     '出荷確定対象リスト
    Dim xShukkaTaishoCnt        '出荷確定対象件数
    Dim xstrShukka

    Dim xstrShiireDate_Jyoken   '検索条件部の指定年月日+曜日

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
	
	Case P_CON_MEISAI_RESULT_SUCCESS	'検索成功
        If xintShoriMode <> 4  Then
            '検索実行時
            If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
    		    Call asCreateHtml_Meisai_Search_SmartPhone()
            ElseIf cfEqDeviceType(G_CON_DEVICE_TABLET) Then
    		    Call asCreateHtml_Meisai_Search_Tablet()
            Else
    		    Call asCreateHtml_Meisai_Search()
            End If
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
'*  更新履歴    : Rev 14.2.12  新規作成 by 内田
'*              : Rev 16.5.19  No.16_007 ホンダ開発(#208) by 藤本
'*              : Rev 17.11.16 No.17_066 買掛締済の未検品、未出荷伝票の表示制御(s-50) by 吉村み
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
	
	If xintShoriMode <> 4 Then
        '検索実行または、売上伝票画面で出荷確定後
        If xintShoriMode = 0 or xintShoriMode = 5 Then
    	    apstrSysDate        = cfSetDatetime()
	    Else
	        apstrSysDate        = cfRequestToCStr("strSysDate")
	    End If

        xintHiduke          = cfRequestToCLng("intHiduke", 0)
        xstrHidukeLbl       = cfRequestToCStrWithBASP("strHidukeLbl", objBASP)
    	xstrStartDate       = cfRequestToCStr("strStartDate")
        xlngKigyoCD         = cfRequestToCLng("lngKigyoCD", 0)
        xstrTenpoCD         = cfRequestToCStr("strTenpoCD")
        xintKamokuCD        = cfRequestToCLng("intKamokuCD", 0)
	    xintHaisoPatternCD  = cfRequestToCLng("intHaisoPatternCD", 0)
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
	    xintHacchuKbn		= cfRequestToCLng("intHacchuKbn",0)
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
        xlngShimeZumiKbn    = cfRequestToCLng("lngShimeZumiKbn", 0)
        '企業名称
	    If xlngKigyoCD = 0 then
            xstrKigyoNm         = "全ての企業"
        Else
    	    xstrKigyoNm         = cfRequestToCStrWithBASP("strKigyoNm", objBASP)
        End If
        '店舗名称
	    If xstrTenpoCD = 0 then
            xstrTenpoNm         = "全ての店舗"
        Else
    	    xstrTenpoNm         = cfRequestToCStrWithBASP("strTenpoNm", objBASP)
        End If
        '科目名称
	    If xintKamokuCD = 0 then
            xstrKamokuNm        = "全ての科目"
        Else
    	    xstrKamokuNm        = cfRequestToCStrWithBASP("strKamokuNm", objBASP)
        End If
        '配送パターン名称
        If xintHaisoPatternCD = -999 Then
    	    xstrHaisoPatternNm  = "全ての配送パターン"
        Else
    	    xstrHaisoPatternNm  = cfRequestToCStrWithBASP("strHaisoPatternNm", objBASP)
        End If

        '日付
        If xintHiduke = P_CON_HIDUKE_SHITEINASHI Then
            xstrShiireDate_Jyoken = "指定無し"
        Else
            xstrShiireDate_Jyoken = Left(xstrStartDate, 4) & "年" & Mid(xstrStartDate, 6, 2) & "月" & Right(xstrStartDate, 2) & "日("
            xstrShiireDate_Jyoken = xstrShiireDate_Jyoken & afSelected_YobiGet(Weekday(xstrStartDate)) & ")"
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

        'ページ遷移、検品処理
        If xintShoriMode = 1 or xintShoriMode = 2 or xintShoriMode = 3 Then
            xstrChkDenpyoNo         = cfRequestToCStr("strChkDenpyoNo")
            xstrDispDenpyoNo        = cfRequestToCStr("strDispDenpyoNo")
        End If

    Else
        '伝票検索実行
        xlngKigyoCD         = cfRequestToCLng("lngKigyoCD", 0)
	    xlngDenpyoNo_From   = cfRequestToCLng("lngDenpyoNo_From", 0)
    End If

	Set objBASP = Nothing

End Sub

	
Sub asMeisai_Search_ajaxMain()

    Call csMonitorLog("meisai_ajax_search.asp", "asMeisai_Search_ajaxMain")

    If xintShoriMode <> 4 Then
        '検索実行or出荷確定処理orマスタ単価反映処理orページ遷移
        
        '初期表示時にafAjaxSearch_EscapeSJISでエラーになるためここで置換データ取得
        If xstrHidukeLbl = "" Then
            If Not(afGetHidukeLbl()) Then 
                Exit Sub
            End If
        End If
    
        Select Case xintShoriMode
        Case 1  'ページ遷移時のみ
            '----------------------------------------------
            '　出荷確定対象更新処理
            '----------------------------------------------
            If Not (afWKKoushin()) Then 
                Exit Sub
            End if
            
        Case 2, 3  '出荷確定処理
            '----------------------------------------------
            '　出荷確定対象更新処理
            '----------------------------------------------
            If Not (afWKKoushin()) Then 
                Exit Sub
            End if
        
            '----------------------------------------------
            '　出荷確定対象件数取得処理
            '----------------------------------------------
            If Not (afChkKoushin()) Then 
                Exit Sub
            End if

            If xShukkaTaishoCnt = 0 Then
                '出荷確定対象がない場合(レアケースだが一応チェック)
                apintResult = P_CON_MEISAI_RESULT_NO_SELECT
                Exit Sub
            End If

            If xintShoriMode = 2 Then
                '----------------------------------------------
                '　出荷確定処理
                '----------------------------------------------
                If Not (afShukkaKakutei()) Then 
                    Exit Sub
                End if
            Else
                '----------------------------------------------
                '　マスタ単価反映処理
                '----------------------------------------------
                If Not (afMstTanakaHanei()) Then 
                    Exit Sub
                End if
            End If
            
            '作成日時をリセット
    	    apstrSysDate = cfSetDatetime()
    	    
        End Select

        Select Case xintShoriMode
        Case 0, 2, 3, 5  '検索実行、出荷確定処理、ﾏｽﾀ単価反映処理、売上伝票で出荷確定後のみ
            '----------------------------------------------
            '　全企業CD取得
            '----------------------------------------------				
            If Not(afGetAllKigyoCD()) Then 
                Exit Sub
            End If

            '----------------------------------------------
            '　WJ_未出荷一覧作成処理
            '----------------------------------------------
            If Not (afInsertWKData()) Then 
                Exit Sub
            End if
        End Select

        '----------------------------------------------
        '　検品対象件数取得処理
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

Function afGetHidukeLbl()
'************************************************************************
'*  関数名      : Function afGetHidukeLbl
'*  機能概要    : 納品日の置換データを取得する
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.2.12  新規作成 by 内田
'*              : Rev.17.5.16  No.17_014 タイムアウト・内部エラー改善  by 西野
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	Dim xIdx
	Dim xResultCode

	afGetHidukeLbl = False
	Call csMonitorLog("meisai_ajax_search.asp", "afGetHidukeLbl")
	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & "SELECT 置換ﾗﾍﾞﾙ"
	xSql = xSql & "  FROM MNT_特別ﾗﾍﾞﾙ置換 WITH(NOLOCK) "
	xSql = xSql & " WHERE 企業区分 = 2"
	xSql = xSql & "   AND 企業CD = ?"
	xSql = xSql & "   AND 元ﾗﾍﾞﾙ = '納品日'"
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)
    
    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, xstrHidukeLbl, "afGetHidukeLbl(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        afGetHidukeLbl = True
    Case SQL_DATA_NONE
        xstrHidukeLbl = "納品日"
    	afGetHidukeLbl = True
    Case Else
        'SQL_NG
		apintResult = P_CON_MEISAI_RESULT_ERROR
    End Select
	
	Set xParameterList = Nothing
	
End Function

Function afGetAllKigyoCD()
'************************************************************************
'*  関数名      : Function afGetAllKigyoCD
'*  機能概要    : 全企業CDを取得
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.2.12  新規作成 by 内田
'*              : Rev.17.5.16  No.17_014 タイムアウト・内部エラー改善  by 西野
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	Dim xIdx
    Dim xResultCode
	
	afGetAllKigyoCD = False
	Call csMonitorLog("meisai_ajax_search.asp", "afGetAllKigyoCD1")
	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & "SELECT 企業CD "
	xSql = xSql & "  FROM M_企業仕入先 WITH(NOLOCK) "	
	xSql = xSql & " WHERE 仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
	If xlngKigyoCD <> 0 Then
    	xSql = xSql & "   AND 企業CD = ?"
        Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)	        '企業CD:Numeric(8, 0)
        Call csMonitorLog("meisai_ajax_search.asp", "afGetAllKigyoCD2")
	End If
	
	Call csSQLMonitorLog("meisai_ajax_search.asp", "afGetAllKigyoCD", xSql, xParameterList)	
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetAllKigyoCD(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    	For xIdx = 0 To UBound(xTempTbl, 2)
		    If xIdx = 0 Then
        	    xstrAllKigyoCD = xTempTbl(0, xIdx)
	        Else
	            xstrAllKigyoCD = xstrAllKigyoCD & "," & xTempTbl(0, xIdx)
	        End If
	    Next
		afGetAllKigyoCD = True
    Case Else
        'SQL_NG, SQL_DATA_NONE
		apintResult = P_CON_MEISAI_RESULT_ERROR
    End Select

	Set xParameterList = Nothing
	
End Function

Function afInsertWKData()
'************************************************************************
'*	関数名		: Function afInsertWKData()
'*	機能概要	: 明細取得SQLの作成
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.2.12  新規作成 by 内田
'*              : Rev 14.7.25  タイムアウトエラー対応 by tamura
'*              : Rev 16.3.14  SQLのタイムアウトエラー修正 by 末永
'*              : Rev 16.5.19  No.16_007 ホンダ開発(#208) by 藤本
'*              : Rev.17.5.16  No.17_014 タイムアウト・内部エラー改善  by 西野
'*              : Rev 17.11.16 No.17_066 買掛締済の未検品、未出荷伝票の表示制御(s-50) by 吉村み
'*              : Rev 18.9.4   No.18_037 レスポンス改善(s-867)対応 by 鈴木
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xInsCnt
    Dim xUpdCnt
    Dim xDelCnt
    Dim xLogTenpoCd
    Dim xDenpyoSeigyoKbn
    Dim xIdx
    Dim xTempArr
    Dim xArrAllKigyoCD
    Dim xResultCode
    Dim xRetryCnt
    Dim xTempCnt     
    Dim xTempTbl() 

	afInsertWKData = False
	xArrAllKigyoCD = Split(xstrAllKigyoCD, ",")
	Set xParameterList = New ParameterList


    '---------------------------------------------------
	' 伝票制御情報取得
    '---------------------------------------------------
	Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData1")
	xSql = ""
    xSql = xSql & "SELECT 伝票制御区分 " 
	xSql = xSql & "  FROM M_企業仕入先 WITH(NOLOCK)"
	xSql = xSql & " WHERE 仕入先CD = ? "
    xSql = xSql & "   AND 伝票制御区分 IN (2, 3) "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    'SQL実行
    Call csSQLMonitorLog("meisai_ajax_search.asp", "afInsertWKData1", xSql, xParameterList)
    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afInsertWKData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
         xDenpyoSeigyoKbn = 1
    Case SQL_DATA_NONE
         xDenpyoSeigyoKbn = 0
    Case Else
        'SQL_NG
	    apintResult = P_CON_MEISAI_RESULT_ERROR
    	Set xParameterList = Nothing
        Exit Function
    End Select

    xParameterList.Clear()


    '---------------------------------------------------
	' ワークテーブルの事前削除（WJ_未出荷一覧）
    '---------------------------------------------------
    Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData2")
    xSql = ""
	xSql = xSql & "DELETE FROM WJ_未出荷一覧 "
    xSql = xSql & " WHERE 作成日時 = ? "
    xSql = xSql & "   AND SESSIONID = ? "
    xSql = xSql & "   AND 業者CD = ? "
    Call xParameterList.AddVarchar(apstrSysDate, 19)	            '更新日付…Varchar(19)
    Call xParameterList.AddVarchar(apstrSessionID, 20)	            'SessionID…Varchar(20)
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    'SQL実行
    Call csSQLMonitorLog("meisai_ajax_search.asp", "afInsertWKData2", xSql, xParameterList)
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xDelCnt, "afInsertWKData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        xParameterList.Clear()
    Case Else
        'SQL_NG
        apintResult = P_CON_MEISAI_RESULT_ERROR
        Set xParameterList = Nothing
        Exit Function
    End Select

    '---------------------------------------------------
	' ワークテーブルの事前削除（WJ_未出荷一覧明細）
    '---------------------------------------------------
	Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData3")
    xSql = ""
	xSql = xSql & "DELETE FROM WJ_未出荷一覧明細 "
    xSql = xSql & " WHERE 作成日時 = ? "
    xSql = xSql & "   AND SESSIONID = ? "
    xSql = xSql & "   AND 業者CD = ? "
    Call xParameterList.AddVarchar(apstrSysDate, 19)	            '更新日付…Varchar(19)
    Call xParameterList.AddVarchar(apstrSessionID, 20)	            'SessionID…Varchar(20)
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    'SQL実行
    Call csSQLMonitorLog("meisai_ajax_search.asp", "afInsertWKData3", xSql, xParameterList)
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xDelCnt, "afInsertWKData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        xParameterList.Clear()
    Case Else
        'SQL_NG
        apintResult = P_CON_MEISAI_RESULT_ERROR
        Set xParameterList = Nothing
        Exit Function
    End Select



	'タイムアウト時間を60に変更
    xParameterList.CommandTimeout = 60
 
    '---------------------------------------------------
	' ワークテーブルにデータ登録（WJ_未出荷一覧）
    '---------------------------------------------------
    Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData4")
	'WJ_未出荷一覧
    xSql = ""
	xSql = xSql & "INSERT INTO WJ_未出荷一覧"
	xSql = xSql & " (業者CD "
	xSql = xSql & " ,SESSIONID "
	xSql = xSql & " ,作成日時 "
	xSql = xSql & " ,伝票番号 "
	xSql = xSql & " ,出荷確定ﾌﾗｸﾞ "
	xSql = xSql & " ,出荷日 "
	xSql = xSql & " ,企業CD "
	xSql = xSql & " ,企業名 "
	xSql = xSql & " ,店舗CD "
	xSql = xSql & " ,店舗名 "
	xSql = xSql & " ,部門CD "
	xSql = xSql & " ,部門名 "
	xSql = xSql & " ,受注金額 "
	xSql = xSql & " ,受注日 "
	xSql = xSql & " ,新規ﾌﾗｸﾞ "
	xSql = xSql & " ,伝票制御区分 "
	xSql = xSql & " ,売上日 "
	xSql = xSql & " ,買掛締日 "
	xSql = xSql & " ,摘要 "
	xSql = xSql & " ,備考 "
	xSql = xSql & " ,在庫管理制御ﾌﾗｸﾞ "
	xSql = xSql & " ,仕入先名 "
	xSql = xSql & " ,ﾋﾟｯｷﾝｸﾞ日 "
	xSql = xSql & " ,伝票起票 "
	xSql = xSql & " ,配送ﾊﾟﾀｰﾝ名 "
	xSql = xSql & " ,営業所名 "
	xSql = xSql & " ,発注区分対象 "
	xSql = xSql & " ,発注書兼納品書番号 ) "
	xSql = xSql & "SELECT "
	xSql = xSql & "  S_入出荷予定伝票HF.仕入先CD AS 業者CD "
	xSql = xSql & " ,? "
	xSql = xSql & " ,? "
    Call xParameterList.AddVarchar(apstrSessionID, 20)	            'SessionID…Varchar(20)
    Call xParameterList.AddVarchar(apstrSysDate, 19)	            '更新日付…Varchar(19)
	xSql = xSql & " ,S_入出荷予定伝票HF.企業伝票番号 AS 伝票番号 "
	xSql = xSql & " ,S_入出荷予定伝票HF.出荷確定ﾌﾗｸﾞ "
	xSql = xSql & " ,S_入出荷予定伝票HF.仕入日 AS 出荷日 "
	xSql = xSql & " ,S_入出荷予定伝票HF.企業CD "
	xSql = xSql & " ,M_企業.企業略称 AS 企業名 "
	xSql = xSql & " ,S_入出荷予定伝票HF.店舗CD "
	xSql = xSql & " ,M_店舗.店舗名称 AS 店舗名 "
	xSql = xSql & " ,S_入出荷予定伝票HF.部門CD "
	xSql = xSql & " ,M_部門.部門名称 AS 部門名 "
	xSql = xSql & " ,S_入出荷予定伝票HF.伝票合計金額 * "
	xSql = xSql & "     CASE WHEN S_入出荷予定伝票HF.伝票区分 = 1 "
	xSql = xSql & "         THEN -1 "
	xSql = xSql & "         ELSE 1 "
	xSql = xSql & "         END AS 受注金額 "
	xSql = xSql & " ,S_入出荷予定伝票HF.発注日 AS 受注日 "
	xSql = xSql & " ,S_入出荷予定伝票HF.更新ﾌﾗｸﾞ AS 新規ﾌﾗｸﾞ "
	'伝票制御区分
	If xDenpyoSeigyoKbn = 0 Then
    	xSql = xSql & " ,0 AS 伝票制御区分 "
    	    Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData5")
	Else
		'・未検品          →0
		'・伝票制御区分<=1 →0
		'・検品済＆伝票制御区分>1 で S_入出荷予定伝票 と S_仕入伝票について、伝票金額と 買掛月度が同じ → 0
		'・上記以外        →1 （検品済＆伝票制御区分>1＆金額か買掛月度が違う）
	    xSql = xSql & " ,CASE WHEN S_入出荷予定伝票HF.検品ﾌﾗｸﾞ = 1 AND M_企業仕入先.伝票制御区分 > 1 "
	    xSql = xSql & "     THEN "
	    xSql = xSql & "         CASE WHEN S_入出荷予定伝票HF.伝票合計金額 + S_入出荷予定伝票HF.伝票外税消費税金額 = S_仕入伝票HF.伝票合計金額 + S_仕入伝票HF.伝票外税消費税金額 "
	    xSql = xSql & "                   AND CASE WHEN M_企業仕入先.締日 >= RIGHT(S_入出荷予定伝票HF.精算仕入日, 2) "
	    xSql = xSql & "                         THEN LEFT(S_入出荷予定伝票HF.精算仕入日, 7) "
	    xSql = xSql & "                         ELSE LEFT(CONVERT(varchar, DATEADD(mm, 1, S_入出荷予定伝票HF.精算仕入日), 111), 7) "
	    xSql = xSql & "                         END "
	    xSql = xSql & "                       = "
	    xSql = xSql & "                       CASE WHEN M_企業仕入先.締日 >= RIGHT(S_仕入伝票HF.精算仕入日, 2) "
	    xSql = xSql & "                         THEN LEFT(S_仕入伝票HF.精算仕入日, 7) "
	    xSql = xSql & "                         ELSE LEFT(CONVERT(varchar, DATEADD(mm, 1, S_仕入伝票HF.精算仕入日), 111), 7) "
	    xSql = xSql & "                         END "
	    xSql = xSql & "             THEN 0 "
	    xSql = xSql & "             ELSE 1 "
	    xSql = xSql & "             END "
	    xSql = xSql & "     ELSE 0 "
	    xSql = xSql & "     END AS 伝票制御区分 "
	    Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData6")
	End If
	xSql = xSql & " ,S_入出荷予定伝票HF.精算仕入日 AS 売上 "
	xSql = xSql & " ,ISNULL(WK_最大買掛締.買掛締日, '') AS 買掛締日 "
	xSql = xSql & " ,CASE WHEN S_入出荷予定伝票HF.摘要設定 = 1 "
	xSql = xSql & "     THEN '有' "
	xSql = xSql & "     ELSE '　' "
	xSql = xSql & "     END AS 摘要 "
	xSql = xSql & " ,S_仕入伝票HF.備考 "
	xSql = xSql & " ,0 AS 在庫管理制御ﾌﾗｸﾞ "
	xSql = xSql & " ,'' AS 仕入先名 "
	xSql = xSql & " , S_入出荷予定伝票ｻﾌﾞHF.ﾋﾟｯｷﾝｸﾞ日 "
	xSql = xSql & " ,CASE WHEN (S_入出荷予定伝票HF.発注日 = '' OR S_入出荷予定伝票HF.発注日 IS NULL) "
	xSql = xSql & "     THEN '新規' "
	xSql = xSql & "     ELSE '発注' "
	xSql = xSql & "     END AS 伝票情報 "
	xSql = xSql & " ,CASE WHEN S_入出荷予定伝票ｻﾌﾞHF.配送ﾊﾟﾀｰﾝCD = 0 "
	xSql = xSql & "     THEN '基本配送' "
	xSql = xSql & "     ELSE ISNULL(M_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝ名称, '') "
	xSql = xSql & "     END AS 配送ﾊﾟﾀｰﾝ名 "
	xSql = xSql & " ,CASE WHEN S_入出荷予定伝票HF.仕入先営業所CD = ? THEN ''"
	xSql = xSql & "     WHEN S_入出荷予定伝票HF.仕入先営業所CD = 0 THEN '選択なし' "
	xSql = xSql & "     ELSE M_仕入先営業所.営業所略称 "
	xSql = xSql & "     END AS 営業所名 "
    Call xParameterList.AddNumeric(aplngEigyoshoCd, 8, 0)	'営業所CD:Numeric(8, 0)
	xSql = xSql & " ,ISNULL(S_入出荷予定伝票ｻﾌﾞHF.追加配送区分,0) AS 発注区分対象 "
	xSql = xSql & " ,ISNULL(入出荷予定伝票ｻﾌﾞMF.発注書兼納品書番号,0) AS 発注書兼納品書番号 "
	
	xSql = xSql & "FROM S_入出荷予定伝票HF WITH(NOLOCK)"

	xSql = xSql & "LEFT JOIN M_仕入先営業所設定 WITH(NOLOCK) "
	xSql = xSql & "      ON S_入出荷予定伝票HF.企業CD = M_仕入先営業所設定.企業CD "
	xSql = xSql & "     AND S_入出荷予定伝票HF.仕入先CD = M_仕入先営業所設定.仕入先CD "
	xSql = xSql & "     AND S_入出荷予定伝票HF.店舗CD = M_仕入先営業所設定.店舗CD "
	xSql = xSql & "LEFT JOIN S_入出荷予定伝票ｻﾌﾞHF WITH(NOLOCK) "
	xSql = xSql & "      ON S_入出荷予定伝票HF.企業CD = S_入出荷予定伝票ｻﾌﾞHF.企業CD "
	xSql = xSql & "     AND S_入出荷予定伝票HF.企業伝票番号 = S_入出荷予定伝票ｻﾌﾞHF.企業伝票番号 "
	xSql = xSql & "LEFT JOIN M_企業 WITH(NOLOCK) "
	xSql = xSql & "      ON S_入出荷予定伝票HF.企業CD = M_企業.企業CD "
	xSql = xSql & "LEFT JOIN M_店舗 WITH(NOLOCK) "
	xSql = xSql & "      ON S_入出荷予定伝票HF.企業CD = M_店舗.企業CD "
	xSql = xSql & "     AND S_入出荷予定伝票HF.店舗CD = M_店舗.店舗CD "
	xSql = xSql & "LEFT JOIN M_部門 WITH(NOLOCK) "
	xSql = xSql & "      ON S_入出荷予定伝票HF.企業CD = M_部門.企業CD "
	xSql = xSql & "     AND S_入出荷予定伝票HF.店舗CD = M_部門.店舗CD "
	xSql = xSql & "     AND S_入出荷予定伝票HF.部門CD = M_部門.部門CD "
	xSql = xSql & "LEFT JOIN M_企業仕入先 WITH(NOLOCK) "
	xSql = xSql & "      ON S_入出荷予定伝票HF.企業CD = M_企業仕入先.企業CD "
	xSql = xSql & "     AND S_入出荷予定伝票HF.仕入先CD = M_企業仕入先.仕入先CD "
	xSql = xSql & "LEFT JOIN ( "
	xSql = xSql & "     SELECT "
	xSql = xSql & "          仕入先CD "
	xSql = xSql & "         ,企業CD "
	xSql = xSql & "         ,MAX(買掛締年月日) AS 買掛締日 "
	xSql = xSql & "     FROM VJ_買掛締 WITH(NOLOCK) "
	xSql = xSql & "     WHERE 仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
	xSql = xSql & "     GROUP BY 仕入先CD, 企業CD "
	xSql = xSql & "     ) AS WK_最大買掛締 "
	xSql = xSql & "      ON S_入出荷予定伝票HF.企業CD = WK_最大買掛締.企業CD "
	xSql = xSql & "     AND S_入出荷予定伝票HF.仕入先CD = WK_最大買掛締.仕入先CD "
	xSql = xSql & "LEFT JOIN S_仕入伝票HF WITH(NOLOCK) "
	xSql = xSql & "      ON S_入出荷予定伝票HF.企業CD = S_仕入伝票HF.企業CD "
	xSql = xSql & "     AND S_入出荷予定伝票HF.企業伝票番号 = S_仕入伝票HF.企業伝票番号 "
	xSql = xSql & "LEFT JOIN M_仕入先配送ﾊﾟﾀｰﾝ WITH(NOLOCK) "
	xSql = xSql & "      ON S_入出荷予定伝票HF.企業CD = M_仕入先配送ﾊﾟﾀｰﾝ.企業CD "
	xSql = xSql & "     AND S_入出荷予定伝票HF.仕入先CD = M_仕入先配送ﾊﾟﾀｰﾝ.仕入先CD "
	xSql = xSql & "     AND S_入出荷予定伝票ｻﾌﾞHF.配送ﾊﾟﾀｰﾝCD = M_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD "
	xSql = xSql & "LEFT JOIN M_仕入先営業所 WITH(NOLOCK) "
	xSql = xSql & "      ON S_入出荷予定伝票HF.仕入先CD = M_仕入先営業所.仕入先CD "
	xSql = xSql & "     AND S_入出荷予定伝票HF.仕入先営業所CD = M_仕入先営業所.営業所CD "
	xSql = xSql & "LEFT JOIN ( "
    xSql = xSql & "      SELECT "
    xSql = xSql & "        企業CD "
    xSql = xSql & "        , 企業伝票番号 "
    xSql = xSql & "        , MAX(発注書兼納品書番号) AS 発注書兼納品書番号 "
    xSql = xSql & "      FROM S_入出荷予定伝票ｻﾌﾞMF WITH(NOLOCK) "
    xSql = xSql & "      GROUP BY "
    xSql = xSql & "        企業CD "
    xSql = xSql & "        , 企業伝票番号 "
	xSql = xSql & " ) 入出荷予定伝票ｻﾌﾞMF "
    xSql = xSql & "  ON S_入出荷予定伝票HF.企業CD = 入出荷予定伝票ｻﾌﾞMF.企業CD "
	xSql = xSql & " AND S_入出荷予定伝票HF.企業伝票番号 = 入出荷予定伝票ｻﾌﾞMF.企業伝票番号 "

    xSql = xSql & " WHERE S_入出荷予定伝票HF.仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
	xSql = xSql &  " AND (S_入出荷予定伝票HF.仕入先営業所CD = ? "
    Call xParameterList.AddNumeric(aplngEigyoshoCd, 3, 0)	'営業所CD:Numeric(3, 0)
	xSql = xSql &       " OR M_仕入先営業所設定.営業所CD = ?) "
    Call xParameterList.AddNumeric(aplngEigyoshoCd, 3, 0)	'営業所CD:Numeric(3, 0)
    xSql = xSql &  " AND S_入出荷予定伝票HF.出荷確定ﾌﾗｸﾞ = 0 "

    If UBound(xArrAllKigyoCD) = 0 Then
        '企業数 = 1件の場合は企業条件を追加
	    xSql = xSql & "       AND S_入出荷予定伝票HF.企業CD = ? "
        Call xParameterList.AddNumeric(xArrAllKigyoCD(0), 8, 0)	'企業CD:Numeric(8, 0)
        Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData12")
	End If
    If xstrTenpoCD <> 0 Then
        '店舗CDが選択無し以外の場合
	    xSql = xSql & "       AND S_入出荷予定伝票HF.店舗CD = ? "
        Call xParameterList.AddNumeric(xstrTenpoCD, 4, 0)	    '店舗CD:Numeric(4, 0)
        Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData13")
    End If
    If xintKamokuCD <> 0 Then
        '科目CDが選択無し以外の場合
	    xSql = xSql & "       AND S_入出荷予定伝票HF.科目CD = ? "
        Call xParameterList.AddNumeric(xintKamokuCD, 8, 0)	    '科目CD:Numeric(8, 0)
        Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData14")
    End If
    Select Case xintHiduke
    Case P_CON_HIDUKE_JUCHUBI
        xSql = xSql & "       AND S_入出荷予定伝票HF.発注日 = ? "
        Call xParameterList.AddVarchar(xstrStartDate, 10)	        '発注日…Varchar(10)
        Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData15")
    Case P_CON_HIDUKE_NOHINBI
        xSql = xSql & "       AND S_入出荷予定伝票HF.仕入日 = ? "
        Call xParameterList.AddVarchar(xstrStartDate, 10)	        '仕入日…Varchar(10)
        Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData16")
    Case P_CON_HIDUKE_PICKINGBI
        xSql = xSql & "       AND ("
        xSql = xSql & "         CASE WHEN S_入出荷予定伝票ｻﾌﾞHF.ﾋﾟｯｷﾝｸﾞ日 IS NULL "
        xSql = xSql & "             THEN S_入出荷予定伝票HF.仕入日 "
        xSql = xSql & "             ELSE S_入出荷予定伝票ｻﾌﾞHF.ﾋﾟｯｷﾝｸﾞ日 "
        xSql = xSql & "             END = ?) "
        Call xParameterList.AddVarchar(xstrStartDate, 10)
        Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData17")
    End Select
    Select Case xintTekiyo
    Case P_CON_TEKIYO_ON
        xSql = xSql & "       AND S_入出荷予定伝票HF.摘要設定 = 1 "
        Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData18")
    Case P_CON_TEKIYO_OFF
        xSql = xSql & "       AND S_入出荷予定伝票HF.摘要設定 = 0 "
        Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData19")
    End Select

    If xintHaisoPatternCD <> -999 Then
        xSql = xSql & "       AND S_入出荷予定伝票ｻﾌﾞHF.配送ﾊﾟﾀｰﾝCD = ? "
        Call xParameterList.AddNumeric(xintHaisoPatternCD, 4, 0)	'配送ﾊﾟﾀｰﾝCD:Numeric(4, 0)
        Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData20")
    End If

    Select Case xintDenpyoFlg
    Case P_CON_DENPYO_VALUE     '値指定
        If xlngDenpyoNo_From <> 0 Then
            '伝票番号が入力されている場合
            xSql = xSql & "         AND S_入出荷予定伝票HF.企業伝票番号 = ? "
            Call xParameterList.AddNumeric(xlngDenpyoNo_From, 8, 0)		'企業伝票番号:Numeric(8, 0)
            Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData21")
        End If
        
    Case P_CON_DENPYO_RANGE     '範囲指定
        xSql = xSql & "         AND S_入出荷予定伝票HF.企業伝票番号 >= ? "
        xSql = xSql & "         AND S_入出荷予定伝票HF.企業伝票番号 <= ? "
        Call xParameterList.AddNumeric(xlngDenpyoNo_From, 8, 0)		'企業伝票番号(FROM):Numeric(8, 0)
        Call xParameterList.AddNumeric(xlngDenpyoNo_To, 8, 0)		'企業伝票番号(TO):Numeric(8, 0)
        Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData22")
    Case Else                   '複数指定
        If Trim(xstrDenpyoNo) <> "" Then
            '伝票番号が入力されている場合
            xTempArr = Split(xstrDenpyoNo, ",")
            xSql = xSql & "         AND S_入出荷予定伝票HF.企業伝票番号 IN ("
            For xIdx = 0 To UBound(xTempArr)
                If xIdx = 0 Then
                    xSql = xSql & "?"
                Else
                    xSql = xSql & ", ?"
                End If
                Call xParameterList.AddNumeric(Trim(xTempArr(xIdx)), 8, 0)		'企業伝票番号(TO):Numeric(8, 0)
                Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData23")
            Next
            xSql = xSql & ") "
        End If
    End Select

	Select Case xintBiko
    Case P_CON_BIKO_ON
        If Trim(xstrBikoWord) <> "" Then
            '備考区分が「有り」のときで備考テキストに入力があった場合、その内容で絞り込む
            Select Case xintBikoWordKubun
            Case G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH
	            xSql = xSql & "  AND (ISNULL(S_仕入伝票HF.備考, '') LIKE ?) "
                Call xParameterList.AddVarchar("%" & Trim(xstrBikoWord) & "%", 102)		'備考:Varchar(100)
            Case G_CON_NAME_SHITEI_METHOD_EXACT_MATCH
	            xSql = xSql & "  AND (ISNULL(S_仕入伝票HF.備考, '') = ?) "
                Call xParameterList.AddVarchar(Trim(xstrBikoWord), 100)		'備考:Varchar(100)
            Case G_CON_NAME_SHITEI_METHOD_FORWARD_MATCH
	            xSql = xSql & "  AND (ISNULL(S_仕入伝票HF.備考, '') LIKE ?) "
                Call xParameterList.AddVarchar(Trim(xstrBikoWord) & "%", 101)		'備考:Varchar(100)
            Case G_CON_NAME_SHITEI_METHOD_BACKWARD_MATCH
	            xSql = xSql & "  AND (ISNULL(S_仕入伝票HF.備考, '') LIKE ?) "
                Call xParameterList.AddVarchar("%" & Trim(xstrBikoWord), 101)		'備考:Varchar(100)
            End Select
        Else
	        xSql = xSql & "  AND (ISNULL(S_仕入伝票HF.備考, '') <> '') "
        End If
	    Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData24")
    Case P_CON_BIKO_OFF
	    xSql = xSql & "  AND (ISNULL(S_仕入伝票HF.備考, '') = '') "
	    Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData25")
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
        xSql = xSql & "   FROM S_入出荷予定伝票ｻﾌﾞMF "
        xSql = xSql & "   WHERE "
        Select Case xintHacchushoKenNohinshoNoKubun
        Case P_CON_HACCHUSHO_KEN_NOHINSHO_NO_VALUE
            xSql = xSql & "         S_入出荷予定伝票ｻﾌﾞMF.発注書兼納品書番号 = ? "
            Call xParameterList.AddNumeric(xlngHacchushoKenNohinshoNo_From, 12, 0)	'発注書兼納品書番号:Numeric(12, 0)
        Case P_CON_HACCHUSHO_KEN_NOHINSHO_NO_VALUES
            xSql = xSql & "         S_入出荷予定伝票ｻﾌﾞMF.発注書兼納品書番号 IN ( "
            For xIdx = 0 to UBound(Split(xstrHacchushoKenNohinshoNo,","))
                If xIdx > 0 Then
                    xSql = xSql & " , "
                End If
                xSql = xSql & " ? "
                Call xParameterList.AddNumeric(Split(xstrHacchushoKenNohinshoNo,",")(xIdx), 12, 0)	'発注書兼納品書番号:Numeric(12, 0)
            Next
            xSql = xSql & "         ) "
        End Select
        xSql = xSql & "     AND S_入出荷予定伝票HF.企業CD       = S_入出荷予定伝票ｻﾌﾞMF.企業CD "
        xSql = xSql & "     AND S_入出荷予定伝票HF.企業伝票番号 = S_入出荷予定伝票ｻﾌﾞMF.企業伝票番号 "
        xSql = xSql & " ) "
    End If

    '締済伝票表示区分の絞り込み
    If xlngShimeZumiKbn = P_CON_SHIME_ZUMI_HIDE Then
        xSql = xSql & "  AND S_入出荷予定伝票HF.精算仕入日 > ISNULL(WK_最大買掛締.買掛締日, '') "
    End If

	xSql = xSql & " OPTION(RECOMPILE) "

    'SQL実行
    Call csSQLMonitorLog("meisai_ajax_search.asp", "afInsertWKData4", xSql, xParameterList)
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xInsCnt, "afInsertWKData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        xParameterList.Clear()
    Case Else
        'SQL_NG
	    apintResult = P_CON_MEISAI_RESULT_ERROR
	    Set xParameterList = Nothing
        Exit Function
    End Select


    '---------------------------------------------------
	' ワークテーブルにデータ登録（WJ_未出荷一覧明細）
    '---------------------------------------------------
    xSql = ""
	xSql = xSql & "INSERT INTO WJ_未出荷一覧明細"
	xSql = xSql & "     ( 作成日時 "
    xSql = xSql & "     , SESSIONID "
    xSql = xSql & "     , 業者CD"
    xSql = xSql & "     , 伝票番号"
    xSql = xSql & "     , 企業CD"
    xSql = xSql & "     , 店舗CD"
    xSql = xSql & "     , 出荷日"
    xSql = xSql & "     , 行番号"
    xSql = xSql & "     , 企業食材CD"
    xSql = xSql & "     , 業者食材CD"
    xSql = xSql & "     , 仕入単価"
    xSql = xSql & "     , 店舗仕入単価"
    xSql = xSql & ") "
    xSql = xSql & "SELECT WJ_未出荷一覧.作成日時"
    xSql = xSql & "     , WJ_未出荷一覧.SESSIONID "
    xSql = xSql & "     , WJ_未出荷一覧.業者CD"
    xSql = xSql & "     , WJ_未出荷一覧.伝票番号"
    xSql = xSql & "     , WJ_未出荷一覧.企業CD"
    xSql = xSql & "     , WJ_未出荷一覧.店舗CD"
    xSql = xSql & "     , WJ_未出荷一覧.出荷日"
    xSql = xSql & "     , S_入出荷予定伝票MF.行番号"
    xSql = xSql & "     , S_入出荷予定伝票MF.企業食材CD"
    xSql = xSql & "     , S_入出荷予定伝票MF.業者食材CD"
    xSql = xSql & "     , S_入出荷予定伝票MF.仕入単価"
    xSql = xSql & "     , S_入出荷予定伝票MF.店舗仕入単価"
    xSql = xSql & "  FROM WJ_未出荷一覧 WITH(NOLOCK)"
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       S_入出荷予定伝票MF WITH(NOLOCK) "
	xSql = xSql & "    ON S_入出荷予定伝票MF.企業CD = WJ_未出荷一覧.企業CD "
	xSql = xSql & "   AND S_入出荷予定伝票MF.企業伝票番号 = WJ_未出荷一覧.伝票番号 "
    xSql = xSql & " WHERE WJ_未出荷一覧.作成日時 = ? "
    xSql = xSql & "   AND WJ_未出荷一覧.SESSIONID = ? "
	xSql = xSql & "   AND WJ_未出荷一覧.業者CD = ? "
    Call xParameterList.AddVarchar(apstrSysDate, 19)	            '更新日付…Varchar(19)
    Call xParameterList.AddVarchar(apstrSessionID, 20)	            'SessionID…Varchar(20)
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    xSql = xSql & " OPTION(RECOMPILE) "
    'SQL実行
    Call csSQLMonitorLog("meisai_ajax_search.asp", "afInsertWKData5", xSql, xParameterList)
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xInsCnt, "afInsertWKData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        xParameterList.Clear()
    Case Else
        'SQL_NG
	    apintResult = P_CON_MEISAI_RESULT_ERROR
	    Set xParameterList = Nothing
        Exit Function
    End Select


    '---------------------------------------------------
	' マスタ単価差異の判定
    '---------------------------------------------------
    'WJ_未出荷一覧.企業CD取得（共通食材SQLに利用）
	xSql = ""
    xSql = xSql & "SELECT DISTINCT 企業CD " 
	xSql = xSql & "  FROM WJ_未出荷一覧 WITH(NOLOCK) "
	xSql = xSql & " WHERE 作成日時 = ? "
    xSql = xSql & "   AND SESSIONID = ? "
    xSql = xSql & "   AND 業者CD = ? "
    Call xParameterList.AddVarchar(apstrSysDate, 19)	            '更新日付…Varchar(19)
    Call xParameterList.AddVarchar(apstrSessionID, 20)	            'SessionID…Varchar(20)
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    'SQL実行
    Call csSQLMonitorLog("meisai_ajax_search.asp", "afInsertWKData:WJ_未出荷一覧.企業CD取得", xSql, xParameterList)
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afInsertWKData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    	For xIdx = 0 To UBound(xTempTbl, 2)
    		If xIdx = 0 Then
        	    xObjSelectItem.Condition_KigyoCd = xTempTbl(0, xIdx)
	        Else
	            xObjSelectItem.Condition_KigyoCd = xObjSelectItem.Condition_KigyoCd & "," & xTempTbl(0, xIdx)
	        End If
	    Next
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
		apintResult = P_CON_MEISAI_RESULT_ERROR
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()

    'ﾏｽﾀ単価差異更新
	xSql = ""
	xSql = xSql & "UPDATE WJ_未出荷一覧"
    xSql = xSql & "   SET ﾏｽﾀ単価差異 = CASE WHEN EXISTS"
    '                      ▽▽▽▽▽ EXISTS条件 ▽▽▽▽▽
    xSql = xSql & "        (SELECT 'X'"
	xSql = xSql & "           FROM WJ_未出荷一覧明細 AS WK_伝票 WITH(NOLOCK) "
	xSql = xSql & "           LEFT JOIN"
	xSql = xSql & "                (SELECT * "
    xSql = xSql & "                   FROM (" & cfGetSubQuery_TenpoShiyoShokuzai(xObjSelectItem) & ") AS WK_店舗使用食材一覧 "
    xSql = xSql & "                  WHERE 仕入先CD = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
	'↓この条件があると遅くなる場合があるためコメント化
    'If UBound(xArrAllKigyoCD) = 0 Then
	'    '企業数 = 1件の場合は企業条件を追加
    '    xSql = xSql & "                   AND 企業CD = ? "
    '    Call xParameterList.AddNumeric(xArrAllKigyoCD(0), 8, 0)	'企業CD:Numeric(8, 0)
    '    Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData8")
	'End If
	xSql = xSql & "                ) AS VM_店舗使用食材一覧 "
	xSql = xSql & "             ON WK_伝票.企業CD = VM_店舗使用食材一覧.企業CD "
	xSql = xSql & "            AND WK_伝票.店舗CD = VM_店舗使用食材一覧.店舗CD "
	xSql = xSql & "            AND WK_伝票.業者CD = VM_店舗使用食材一覧.仕入先CD "
	xSql = xSql & "            AND WK_伝票.企業食材CD = VM_店舗使用食材一覧.企業食材CD "
	xSql = xSql & "            AND WK_伝票.出荷日 >= VM_店舗使用食材一覧.開始日 "
	xSql = xSql & "            AND WK_伝票.出荷日 < VM_店舗使用食材一覧.終了日 "
	xSql = xSql & "           LEFT JOIN"
    xSql = xSql & "                VM_店舗仕入単価設定_暫定_DISTINCT無し WITH(NOLOCK) "
	xSql = xSql & "             ON WK_伝票.企業CD = VM_店舗仕入単価設定_暫定_DISTINCT無し.企業CD "
	xSql = xSql & "            AND WK_伝票.店舗CD = VM_店舗仕入単価設定_暫定_DISTINCT無し.店舗CD "
	xSql = xSql & "            AND WK_伝票.業者CD = VM_店舗仕入単価設定_暫定_DISTINCT無し.仕入先CD "
	xSql = xSql & "            AND WK_伝票.企業食材CD = VM_店舗仕入単価設定_暫定_DISTINCT無し.企業食材CD "
	xSql = xSql & "            AND WK_伝票.出荷日 >= VM_店舗仕入単価設定_暫定_DISTINCT無し.開始日 "
	xSql = xSql & "            AND WK_伝票.出荷日 < VM_店舗仕入単価設定_暫定_DISTINCT無し.終了日 "
	xSql = xSql & "           LEFT JOIN"
    xSql = xSql & "                VM_店舗仕入単価端数設定 WITH(NOLOCK) "
	xSql = xSql & "             ON WK_伝票.企業CD = VM_店舗仕入単価端数設定.企業CD "
	xSql = xSql & "            AND WK_伝票.店舗CD = VM_店舗仕入単価端数設定.店舗CD "
	xSql = xSql & "           LEFT JOIN"
    xSql = xSql & "                M_企業仕入先 WITH(NOLOCK) "
	xSql = xSql & "             ON WK_伝票.企業CD = M_企業仕入先.企業CD "
	xSql = xSql & "            AND WK_伝票.業者CD = M_企業仕入先.仕入先CD "
	xSql = xSql & "          WHERE WK_伝票.作成日時  = WJ_未出荷一覧.作成日時 "
    xSql = xSql & "            AND WK_伝票.SESSIONID = WJ_未出荷一覧.SESSIONID "
	xSql = xSql & "            AND WK_伝票.業者CD = WJ_未出荷一覧.業者CD "
    xSql = xSql & "            AND WK_伝票.伝票番号 = WJ_未出荷一覧.伝票番号 "
	xSql = xSql & "            AND WK_伝票.企業CD = WJ_未出荷一覧.企業CD "
    xSql = xSql & "            AND ( "
	xSql = xSql & "                 CASE WHEN VM_店舗使用食材一覧.相場品区分 = 2 "
	xSql = xSql & "                     THEN WK_伝票.仕入単価 "
	xSql = xSql & "                     ELSE "
	xSql = xSql & "                         CASE WHEN ISNULL(VM_店舗使用食材一覧.新単価開始日, '9999/99/99') > WK_伝票.出荷日 "
	xSql = xSql & "                             THEN VM_店舗使用食材一覧.本部旧売価 "
	xSql = xSql & "                             WHEN ISNULL(VM_店舗使用食材一覧.新単価開始日, '9999/99/99') <= WK_伝票.出荷日 "
	xSql = xSql & "                             THEN VM_店舗使用食材一覧.本部新売価 "
	xSql = xSql & "                             ELSE 0 "
	xSql = xSql & "                             END "
	xSql = xSql & "                     END <> WK_伝票.仕入単価 "
	xSql = xSql & "                 OR ("
	xSql = xSql & "                     ISNULL(M_企業仕入先.店舗仕入単価設定区分, 0) <> 1 "
	xSql = xSql & "                     AND "
	xSql = xSql & "                     CASE WHEN VM_店舗使用食材一覧.相場品区分 = 2 "
	xSql = xSql & "                         THEN WK_伝票.店舗仕入単価 "
	xSql = xSql & "                         ELSE "
	xSql = xSql & "                             CASE WHEN ISNULL(VM_店舗使用食材一覧.新単価開始日, '9999/99/99') > WK_伝票.出荷日 "
	xSql = xSql & "                                 THEN dbo.fn_GetTenpoShiireTanka(VM_店舗使用食材一覧.本部旧売価 "
	xSql = xSql & "                                                               , VM_店舗使用食材一覧.店舗旧売価 "
	xSql = xSql & "                                                               , VM_店舗使用食材一覧.店舗単価適用ﾌﾗｸﾞ "
	xSql = xSql & "                                                               , VM_店舗仕入単価設定_暫定_DISTINCT無し.UP率 "
	xSql = xSql & "                                                               , VM_店舗仕入単価設定_暫定_DISTINCT無し.UP額 "
	xSql = xSql & "                                                               , VM_店舗仕入単価端数設定.端数処理区分 "
	xSql = xSql & "                                                               , VM_店舗仕入単価端数設定.端数桁数 "
	xSql = xSql & "                                                               ) "
	xSql = xSql & "                                 WHEN ISNULL(VM_店舗使用食材一覧.新単価開始日, '9999/99/99') <= WK_伝票.出荷日 "
	xSql = xSql & "                                 THEN dbo.fn_GetTenpoShiireTanka(VM_店舗使用食材一覧.本部新売価 "
	xSql = xSql & "                                                               , VM_店舗使用食材一覧.店舗新売価 "
	xSql = xSql & "                                                               , VM_店舗使用食材一覧.店舗単価適用ﾌﾗｸﾞ "
	xSql = xSql & "                                                               , VM_店舗仕入単価設定_暫定_DISTINCT無し.UP率 "
	xSql = xSql & "                                                               , VM_店舗仕入単価設定_暫定_DISTINCT無し.UP額 "
	xSql = xSql & "                                                               , VM_店舗仕入単価端数設定.端数処理区分 "
	xSql = xSql & "                                                               , VM_店舗仕入単価端数設定.端数桁数 "
	xSql = xSql & "                                                               ) "
	xSql = xSql & "                                 ELSE 0 "
	xSql = xSql & "                                 END "
	xSql = xSql & "                         END <> WK_伝票.店舗仕入単価 "
	xSql = xSql & "                     ) "
	xSql = xSql & "                 ) "
    xSql = xSql & "        ) "
    '                      △△△△△ EXISTS条件 △△△△△
    xSql = xSql & "                          THEN 1 "
	xSql = xSql & "                          ELSE 0 "
	xSql = xSql & "                           END "
    xSql = xSql & " WHERE 作成日時 = ? "
    xSql = xSql & "   AND SESSIONID = ? "
    Call xParameterList.AddVarchar(apstrSysDate, 19)	            '更新日付…Varchar(19)
    Call xParameterList.AddVarchar(apstrSessionID, 20)	            'SessionID…Varchar(20)
    xSql = xSql & " OPTION(RECOMPILE) "
    'SQL実行
    Call csSQLMonitorLog("meisai_ajax_search.asp", "afInsertWKData6", xSql, xParameterList)
    For xRetryCnt = 0 To P_CON_RETRY_COUNT
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xUpdCnt, "afInsertWKData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
            xParameterList.Clear()
            If xRetryCnt > 0 Then
                Call csOutputLogTxt(0, "afInsertWKData(meisai_ajax_search.asp)：マスタ単価差異更新：リトライ" & xRetryCnt& "回目で成功", "Error",apstrLogName)
            End If
            Exit For
        Case SQL_NG_DEADLOCK    
            If xRetryCnt = P_CON_RETRY_COUNT Then
                Call csOutputLogTxt(xResultCode, "afInsertWKData(meisai_ajax_search.asp)：マスタ単価差異更新：リトライオーバー", "Error",apstrLogName)
                apintResult = P_CON_MEISAI_RESULT_ERROR
                Set xParameterList = Nothing
                Exit Function
            End If
            Call csOutputLogTxt(xResultCode, "afInsertWKData(meisai_ajax_search.asp)：マスタ単価差異更新：リトライ実施" & xRetryCnt + 1 & "回目", "Error",apstrLogName)
        Case Else
            'SQL_NG
    	    apintResult = P_CON_MEISAI_RESULT_ERROR
	        Set xParameterList = Nothing
            Exit Function
        End Select
    Next


    '---------------------------------------------------
	' マスタ単価差異による絞り込み
    '---------------------------------------------------
    If xintTankaSai = P_CON_TANKASAI_ON Or xintTankaSai = P_CON_TANKASAI_OFF Then
        xSql = ""
	    xSql = xSql & "DELETE "
        xSql = xSql & "  FROM WJ_未出荷一覧 "
        xSql = xSql & " WHERE 作成日時 = ? "
        xSql = xSql & "   AND SESSIONID = ? "
        xSql = xSql & "   AND 業者CD = ? "
        Call xParameterList.AddVarchar(apstrSysDate, 19)	            '更新日付…Varchar(19)
        Call xParameterList.AddVarchar(apstrSessionID, 20)	            'SessionID…Varchar(20)
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
        Select Case xintTankaSai
	    Case P_CON_TANKASAI_ON
    	    xSql = xSql & "   AND ﾏｽﾀ単価差異 = 0"
	    Case P_CON_TANKASAI_OFF
		    xSql = xSql & "   AND ﾏｽﾀ単価差異 = 1"
        End Select
        'SQL実行
        Call csSQLMonitorLog("meisai_ajax_search.asp", "afInsertWKData7", xSql, xParameterList)
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xDelCnt, "afInsertWKData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
            xParameterList.Clear()
        Case Else
            'SQL_NG
            apintResult = P_CON_MEISAI_RESULT_ERROR
            Set xParameterList = Nothing
            Exit Function
        End Select

    End If


    '---------------------------------------------------
	' ログイン営業所以外の営業所データ存在チェック
    '---------------------------------------------------
    Call csMonitorLog("meisai_ajax_search.asp", "afInsertWKData30")
	xSql = ""
    xSql = xSql & "SELECT TOP 1 営業所名 " 
	xSql = xSql & "  FROM WJ_未出荷一覧 WITH(NOLOCK) "
	xSql = xSql & " WHERE 作成日時 = ? "
    xSql = xSql & "   AND SESSIONID = ? "
    xSql = xSql & "   AND 業者CD = ? "
    xSql = xSql & "   AND ISNULL(営業所名, '') <> '' "
    Call xParameterList.AddVarchar(apstrSysDate, 19)	            '更新日付…Varchar(19)
    Call xParameterList.AddVarchar(apstrSessionID, 20)	            'SessionID…Varchar(20)
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    'SQL実行
    Call csSQLMonitorLog("meisai_ajax_search.asp", "afInsertWKData8", xSql, xParameterList)
    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afInsertWKData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        xEigyoshoDispFlg = 1
    Case SQL_DATA_NONE
    	xEigyoshoDispFlg = 0
    Case Else
        'SQL_NG
	    apintResult = P_CON_MEISAI_RESULT_ERROR
    	Set xParameterList = Nothing
        Exit Function
    End Select
	
    Set xParameterList = Nothing

	afInsertWKData = true

End Function

Function afSelectWKData()
'************************************************************************
'*  関数名      : Function afSelectWKData
'*  機能概要    : 明細表示データ取得処理
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.2.12  新規作成 by 内田
'*              : Rev 16.5.19  No.16_007 ホンダ開発(#208) by 藤本
'*              : Rev.17.5.16  No.17_014 タイムアウト・内部エラー改善  by 西野
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xIdx
    Dim xResultCode
	
	afSelectWKData = False
	Call csMonitorLog("meisai_ajax_search.asp", "afSelectWKData1")
	Set xParameterList = New ParameterList
	
	'WJ_未出荷一覧取得処理
	xSql = ""
	xSql = xSql & "SELECT "
	xSql = xSql & "      WJ_未出荷一覧.業者CD "
	xSql = xSql & "     ,WJ_未出荷一覧.SESSIONID "
	xSql = xSql & "     ,WJ_未出荷一覧.作成日時 "
	xSql = xSql & "     ,WJ_未出荷一覧.伝票番号 "
	xSql = xSql & "     ,WJ_未出荷一覧.出荷確定ﾌﾗｸﾞ "
	xSql = xSql & "     ,WJ_未出荷一覧.出荷日 "
	xSql = xSql & "     ,WJ_未出荷一覧.企業CD "
	xSql = xSql & "     ,WJ_未出荷一覧.企業名 "
	xSql = xSql & "     ,WJ_未出荷一覧.店舗CD "
	xSql = xSql & "     ,WJ_未出荷一覧.店舗名 "
	xSql = xSql & "     ,WJ_未出荷一覧.部門CD "
	xSql = xSql & "     ,WJ_未出荷一覧.部門名 "
	xSql = xSql & "     ,WJ_未出荷一覧.受注金額 AS 伝票金額 "
	xSql = xSql & "     ,WJ_未出荷一覧.受注日 "
	xSql = xSql & "     ,CASE WHEN WJ_未出荷一覧.新規ﾌﾗｸﾞ = 9 "
	xSql = xSql & "         THEN '" & P_CON_HENPIN_DISP & "' "
	xSql = xSql & "         ELSE ( "
	xSql = xSql & "             CASE WHEN (S_入出荷予定伝票HF.発注日 = '' OR S_入出荷予定伝票HF.発注日 IS NULL) AND 仕入先伝票番号 <> 0 "
	xSql = xSql & "                 THEN CONVERT(VARCHAR,仕入先伝票番号) "
	xSql = xSql & "                 ELSE '' "
	xSql = xSql & "                 END "
	xSql = xSql & "             ) "
	xSql = xSql & "         END AS 新規伝票ﾌﾗｸﾞ "
	xSql = xSql & "     ,CASE WHEN S_入出荷予定伝票HF.伝票区分 = 1 "
	xSql = xSql & "         THEN '返品' "
	xSql = xSql & "         ELSE ( "
	xSql = xSql & "             CASE WHEN S_入出荷予定伝票HF.伝票区分 = 3 "
	xSql = xSql & "                 THEN '値引' "
	xSql = xSql & "                 ELSE '　' "
	xSql = xSql & "                 END "
	xSql = xSql & "             ) "
	xSql = xSql & "         END AS 伝票区分 "
	xSql = xSql & "     ,WJ_未出荷一覧.伝票制御区分 "
	xSql = xSql & "     ,WJ_未出荷一覧.売上日 "
	xSql = xSql & "     ,WJ_未出荷一覧.買掛締日 "
	xSql = xSql & "     ,WJ_未出荷一覧.摘要 "
	xSql = xSql & "     ,WJ_未出荷一覧.備考 "
	xSql = xSql & "     ,CASE WJ_未出荷一覧.ﾏｽﾀ単価差異 WHEN 1 "
	xSql = xSql & "         THEN '有' "
	xSql = xSql & "         ELSE '　' "
	xSql = xSql & "         END AS ﾏｽﾀ単価差異 "
	xSql = xSql & "     ,WJ_未出荷一覧.在庫管理制御ﾌﾗｸﾞ "
	xSql = xSql & "     ,WJ_未出荷一覧.仕入先名 "
	xSql = xSql & "     ,WJ_未出荷一覧.ﾋﾟｯｷﾝｸﾞ日 "
	xSql = xSql & "     ,WJ_未出荷一覧.伝票起票 "
	xSql = xSql & "     ,WJ_未出荷一覧.配送ﾊﾟﾀｰﾝ名 "
	xSql = xSql & "     ,WJ_未出荷一覧.営業所名 "
	xSql = xSql & "     ,WJ_未出荷一覧.発注区分対象 "
	xSql = xSql & "     ,WJ_未出荷一覧.発注書兼納品書番号 "
	xSql = xSql & "FROM WJ_未出荷一覧 WITH(NOLOCK) "
	xSql = xSql & "INNER JOIN S_入出荷予定伝票HF WITH(NOLOCK) "
	xSql = xSql & "      ON S_入出荷予定伝票HF.企業CD = WJ_未出荷一覧.企業CD "
	xSql = xSql & "     AND S_入出荷予定伝票HF.企業伝票番号 = WJ_未出荷一覧.伝票番号 "
	xSql = xSql & "WHERE WJ_未出荷一覧.業者CD = ? "
	xSql = xSql & "  AND WJ_未出荷一覧.SESSIONID = ? "
	xSql = xSql & "  AND WJ_未出荷一覧.作成日時 = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    Call xParameterList.AddVarchar(apstrSessionID, 20)	            'SessionID…Varchar(20)
    Call xParameterList.AddVarchar(apstrSysDate, 19)	            '更新日付…Varchar(19)
	xSql = xSql & "ORDER BY "
	If cfEqDeviceType(G_CON_DEVICE_PC) Then
		'PCの場合
	    xSql = xSql & "      WJ_未出荷一覧.業者CD "
	    xSql = xSql & "     ,WJ_未出荷一覧.出荷日 "
	    xSql = xSql & "     ,WJ_未出荷一覧.企業CD "
	    xSql = xSql & "     ,WJ_未出荷一覧.店舗CD "
	    xSql = xSql & "     ,WJ_未出荷一覧.部門CD "
	    xSql = xSql & "     ,WJ_未出荷一覧.伝票番号 "
	    Call csMonitorLog("meisai_ajax_search.asp", "afSelectWKData2")
    Else
		'ｽﾏﾎ・ﾀﾌﾞﾚｯﾄの場合
	    xSql = xSql & "      WJ_未出荷一覧.業者CD "
	    xSql = xSql & "     ,WJ_未出荷一覧.企業CD "
	    xSql = xSql & "     ,WJ_未出荷一覧.店舗CD "
	    xSql = xSql & "     ,WJ_未出荷一覧.部門CD "
	    xSql = xSql & "     ,WJ_未出荷一覧.出荷日 "
	    xSql = xSql & "     ,WJ_未出荷一覧.伝票番号 "
	    Call csMonitorLog("meisai_ajax_search.asp", "afSelectWKData2")
	End If
    
    Call csSQLMonitorLog("meisai_ajax_search.asp", "afSelectWKData", xSql, xParameterList)    
    xResultCode = cfSelectPageData_CPT(xSQL, xParameterList, xintPageHoukou, aplngMeisaiDispCnt, apintRcdNumber, xListCnt, apListTbl, "afInsertWKData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case BUTTON_NONE, BUTTON_BACK, BUTTON_BOTH, BUTTON_NEXT
        apintMeisaiAllCnt = xListCnt
    Case SQL_DATA_NONE
	    apintResult = P_CON_MEISAI_RESULT_DATA_NONE
    	Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
	    apintResult = P_CON_MEISAI_RESULT_ERROR
    	Set xParameterList = Nothing
        Exit Function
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
'*  更新履歴    : Rev 14.2.12  新規作成 by 内田
'*              : Rev.17.5.16  No.17_014 タイムアウト・内部エラー改善  by 西野
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xIdx
	Dim xUpdCnt
	Dim xTempArr
	Dim xTempArr2
    Dim xResultCode
	
	afWKKoushin = False
	Call csMonitorLog("meisai_ajax_search.asp", "afWKKoushin1")
	Set xParameterList = New ParameterList

    xTempArr = Split(xstrDispDenpyoNo, ",")

    '画面表示されていた伝票番号(企業CD+伝票番号)の検品ﾌﾗｸﾞを全て０(対象外)にする
    xSql = ""
	xSql = xSql & "UPDATE WJ_未出荷一覧 "
	xSql = xSql & " SET 出荷確定ﾌﾗｸﾞ = 0 "
	xSql = xSql & "WHERE 業者CD = ? "
    xSql = xSql & "  AND SESSIONID = ? "
    xSql = xSql & "  AND 作成日時 = ? "
    xSql = xSql & "  AND 出荷確定ﾌﾗｸﾞ = 1 "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    Call xParameterList.AddVarchar(apstrSessionID, 20)	            'SessionID…Varchar(20)
    Call xParameterList.AddVarchar(apstrSysDate, 19)	            '更新日付…Varchar(19)

    xSql = xSql & "  AND REPLACE(STR(企業CD, 8) + STR(伝票番号, 8), ' ', 0) IN ("
    For xIdx = 0 To UBound(xTempArr)
        If xIdx = 0 Then
            xSql = xSql & "?"
        Else
            xSql = xSql & ", ?"
        End If
        Call xParameterList.AddNumeric(Trim(xTempArr(xIdx)), 16, 0)		'企業CD+伝票番号:Numeric(16, 0)
        Call csMonitorLog("meisai_ajax_search.asp", "afWKKoushin2")
    Next
    xSql = xSql & ") "
    
    Call csSQLMonitorLog("meisai_ajax_search.asp", "afWKKoushin1", xSql, xParameterList)
    'UPDATE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xUpdCnt, "afWKKoushin(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        xParameterList.Clear()
    Case Else
        'SQL_NG
        apintResult = P_CON_MEISAI_RESULT_ERROR
    	Set xParameterList = Nothing
        Exit Function
    End Select

	Call csMonitorLog("meisai_ajax_search.asp", "afWKKoushin2")
	If Trim(xstrChkDenpyoNo) <> "" Then
        '検品指定されていた伝票番号の検品ﾌﾗｸﾞを１(対象)にする
        xTempArr2 = Split(xstrChkDenpyoNo, ",")

        xSql = ""
	    xSql = xSql & "UPDATE WJ_未出荷一覧 "
	    xSql = xSql & " SET 出荷確定ﾌﾗｸﾞ = 1 "
	    xSql = xSql & "WHERE 業者CD = ? "
        xSql = xSql & "  AND SESSIONID = ? "
        xSql = xSql & "  AND 作成日時 = ? "
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
        Call xParameterList.AddVarchar(apstrSessionID, 20)	            'SessionID…Varchar(20)
        Call xParameterList.AddVarchar(apstrSysDate, 19)	            '更新日付…Varchar(19)

        xSql = xSql & "  AND REPLACE(STR(企業CD, 8) + STR(伝票番号, 8), ' ', 0) IN ("
        For xIdx = 0 To UBound(xTempArr2)
            If xIdx = 0 Then
                xSql = xSql & "?"
            Else
                xSql = xSql & ", ?"
            End If
            Call xParameterList.AddNumeric(Trim(xTempArr2(xIdx)), 16, 0)	'企業CD+伝票番号:Numeric(16, 0)
            Call csMonitorLog("meisai_ajax_search.asp", "afWKKoushin3")
        Next
        xSql = xSql & ") "
        
        Call csSQLMonitorLog("meisai_ajax_search.asp", "afWKKoushin2", xSql, xParameterList)
        'UPDATE実行
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xUpdCnt, "afWKKoushin(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case Else
            'SQL_NG
            apintResult = P_CON_MEISAI_RESULT_ERROR
        	Set xParameterList = Nothing
            Exit Function
        End Select
    End If
    
	Set xParameterList = Nothing

	afWKKoushin = True
	
End Function

Function afChkKoushin()
'************************************************************************
'*  関数名      : Function afChkKoushin
'*  機能概要    : 出荷確定対象取得
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.2.12  新規作成 by 内田
'*              : Rev.17.5.16  No.17_014 タイムアウト・内部エラー改善  by 西野
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xIdx
    Dim xResultCode
	
	afChkKoushin = False
	Call csMonitorLog("meisai_ajax_search.asp", "afChkKoushin")
	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & "SELECT REPLACE(STR(企業CD, 8) + STR(伝票番号, 8), ' ', 0) "
	xSql = xSql & "FROM WJ_未出荷一覧 "	
	xSql = xSql & "WHERE SESSIONID = ? "
	xSql = xSql & "  AND 作成日時 = ? "
	xSql = xSql & "  AND 出荷確定ﾌﾗｸﾞ = 1 "
    Call xParameterList.AddVarchar(apstrSessionID, 20)	            'SessionID…Varchar(20)
    Call xParameterList.AddVarchar(apstrSysDate, 19)	            '更新日付…Varchar(19)
    
    Call csSQLMonitorLog("meisai_ajax_search.asp", "afChkKoushin", xSql, xParameterList)
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xShukkaTaishoCnt, xShukkaTaishoList, "afChkKoushin(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        '更新対象伝票番号セット
	    For xIdx = 0 To UBound(xShukkaTaishoList, 2)
	        If xIdx = 0 Then
        		xstrShukka = xShukkaTaishoList(0, xIdx)
        	Else
        	    xstrShukka = xstrShukka & "," & xShukkaTaishoList(0, xIdx)
        	End If
	    Next
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
		apintResult = P_CON_MEISAI_RESULT_ERROR
    	Set xParameterList = Nothing
		Exit Function
    End Select
	
	Set xParameterList = Nothing

	afChkKoushin = True
	
End Function

Function afShukkaKakutei()
'************************************************************************
'*  関数名      : Function afShukkaKakutei
'*  機能概要    : 出荷確定
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.2.12  新規作成 by 内田
'*              : Rev 14.7.24  WG_卸在庫引当食材の登録・ActionLog出力の障害対応 by 内田
'*              : Rev.17.5.16  No.17_014 タイムアウト・内部エラー改善  by 西野
'*            　: Rev 18.6.15   No.18_029  【ウオクニ様対応含む】使用日対応(s-856)対応 by 石川
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xUpdInsCnt
    Dim apobjCommand            'ｺﾏﾝﾄﾞ
    Dim xResultCode
	
	afShukkaKakutei = False
	Call csMonitorLog("meisai_ajax_search.asp", "afShukkaKakutei1")
	Set xParameterList = New ParameterList
	
	objConn.BeginTrans			'トランザクション
	
	'SQL文（S_売上伝票MF新規作成）
	xSql = ""
	xSql = xSql & "INSERT INTO S_売上伝票MF "
	xSql = xSql & "     (企業CD "	
	xSql = xSql & "     ,企業伝票番号 "	
	xSql = xSql & "     ,行番号 "	
	xSql = xSql & "     ,企業食材CD "	
	xSql = xSql & "     ,業者食材CD "	
	xSql = xSql & "     ,発注数量 "	
	xSql = xSql & "     ,出荷数量 "	
	xSql = xSql & "     ,売上数量 "	
	xSql = xSql & "     ,店舗売上単価 "	
	xSql = xSql & "     ,店舗売上金額 "	
	xSql = xSql & "     ,売上単価 "	
	xSql = xSql & "     ,売上金額 "	
	xSql = xSql & "     ,摘要CD "	
	xSql = xSql & "     ,摘要文言 "	
	xSql = xSql & "     ,ﾕｰｻﾞID "	
	xSql = xSql & "     ,更新日付) "	
	xSql = xSql & "SELECT "	
	xSql = xSql & "      S_入出荷予定伝票MF.企業CD "	
	xSql = xSql & "     ,S_入出荷予定伝票MF.企業伝票番号 "	
	xSql = xSql & "     ,S_入出荷予定伝票MF.行番号 "	
	xSql = xSql & "     ,S_入出荷予定伝票MF.企業食材CD "	
	xSql = xSql & "     ,S_入出荷予定伝票MF.業者食材CD "	
	xSql = xSql & "     ,S_入出荷予定伝票MF.発注数量 "	
	xSql = xSql & "     ,S_入出荷予定伝票MF.出荷数量 "	
	xSql = xSql & "     ,S_入出荷予定伝票MF.仕入数量 "	
	xSql = xSql & "     ,S_入出荷予定伝票MF.店舗仕入単価 "	
	xSql = xSql & "     ,S_入出荷予定伝票MF.店舗仕入金額 "	
	xSql = xSql & "     ,S_入出荷予定伝票MF.仕入単価 "	
	xSql = xSql & "     ,S_入出荷予定伝票MF.仕入金額 "	
	xSql = xSql & "     ,S_入出荷予定伝票MF.摘要CD "	
	xSql = xSql & "     ,S_入出荷予定伝票MF.摘要文言 "	
	xSql = xSql & "     ,? "
	xSql = xSql & "     ,? "
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)		    'ﾕｰｻﾞID…Varchar(8)
    Call xParameterList.AddVarchar(apstrSysDate, 19)	        '更新日付…Varchar(19)
	xSql = xSql & "FROM "	
	xSql = xSql & "  WJ_未出荷一覧 "	
	xSql = xSql & " INNER JOIN S_入出荷予定伝票MF "	
	xSql = xSql & "    ON WJ_未出荷一覧.企業CD = S_入出荷予定伝票MF.企業CD "	
	xSql = xSql & "   AND WJ_未出荷一覧.伝票番号 = S_入出荷予定伝票MF.企業伝票番号 "	
	xSql = xSql & " INNER JOIN S_入出荷予定伝票HF "	
	xSql = xSql & "    ON S_入出荷予定伝票MF.企業CD = S_入出荷予定伝票HF.企業CD "	
	xSql = xSql & "   AND S_入出荷予定伝票MF.企業伝票番号 = S_入出荷予定伝票HF.企業伝票番号 "	
	xSql = xSql & " LEFT JOIN ( "	
	xSql = xSql & "      SELECT "	
	xSql = xSql & "            企業CD "
	xSql = xSql & "           ,仕入先CD "
	xSql = xSql & "           ,MAX(買掛締年月日) AS 最大買掛締年月日 "
	xSql = xSql & "        FROM VJ_買掛締 "
    xSql = xSql & "       WHERE 仕入先CD = ? "
	xSql = xSql & "       GROUP BY 企業CD, 仕入先CD "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)    '仕入先CD:Numeric(8, 0)
	xSql = xSql & "    ) AS 買掛締F "
	xSql = xSql & "   ON S_入出荷予定伝票HF.企業CD = 買掛締F.企業CD "
	xSql = xSql & "  AND S_入出荷予定伝票HF.仕入先CD = 買掛締F.仕入先CD "
	xSql = xSql & "WHERE WJ_未出荷一覧.出荷確定ﾌﾗｸﾞ = 1 "
	xSql = xSql & "  AND WJ_未出荷一覧.SESSIONID = ? "
	xSql = xSql & "  AND WJ_未出荷一覧.作成日時 = ? "
    Call xParameterList.AddVarchar(apstrSessionID, 20)	            'SessionID…Varchar(20)
    Call xParameterList.AddVarchar(apstrSysDate, 19)	            '更新日付…Varchar(19)
	xSql = xSql & "  AND (買掛締F.最大買掛締年月日 < S_入出荷予定伝票HF.精算仕入日 OR 買掛締F.最大買掛締年月日 IS NULL) "	
	xSql = xSql & "  AND S_入出荷予定伝票HF.出荷確定ﾌﾗｸﾞ = 0 "	

    '操作ログ
	Call csPutActionLog_Param("action_asp", "登録", xSql, xParameterList, apstrLogName, "S", aplngLogonShiiresakiCd)
    Call csSQLMonitorLog("meisai_ajax_search.asp", "afShukkaKakutei1", xSql, xParameterList)
    
    'INSERT実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xUpdInsCnt, "afShukkaKakutei(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        apintResult = P_CON_MEISAI_RESULT_ERROR
        objConn.RollbackTrans           'ロールバック
    	Set xParameterList = Nothing
        Exit Function
    End Select


    xParameterList.Clear()
    Call csMonitorLog("meisai_ajax_search.asp", "afShukkaKakutei1_2")

	'SQL文（S_売上伝票ｻﾌﾞMF新規作成）
	xSql = ""
    xSql = xSql & "INSERT INTO [S_売上伝票ｻﾌﾞMF] ( "
    xSql = xSql & "  [企業CD] "
    xSql = xSql & "  , [企業伝票番号] "
    xSql = xSql & "  , [行番号] "
    xSql = xSql & "  , [発注書兼納品書番号] "
    xSql = xSql & "  , [実施日] "
    xSql = xSql & "  , [食種名] "
    xSql = xSql & "  , [提供時間CD] "
    xSql = xSql & "  , [料理名] "
    xSql = xSql & "  , [発注者] "
    xSql = xSql & "  , [責任者] "
    xSql = xSql & "  , [小分け行番号] "
    xSql = xSql & "  , [ﾕｰｻﾞID] "
    xSql = xSql & "  , [更新日付] "
    xSql = xSql & ") "
	xSql = xSql & " SELECT "	
	xSql = xSql & "      S_入出荷予定伝票ｻﾌﾞMF.企業CD "	
	xSql = xSql & "     ,S_入出荷予定伝票ｻﾌﾞMF.企業伝票番号 "	
	xSql = xSql & "     ,S_入出荷予定伝票ｻﾌﾞMF.行番号 "	
    xSql = xSql & "     ,S_入出荷予定伝票ｻﾌﾞMF.発注書兼納品書番号 "
    xSql = xSql & "     ,S_入出荷予定伝票ｻﾌﾞMF.実施日 "
    xSql = xSql & "     ,S_入出荷予定伝票ｻﾌﾞMF.食種名 "
    xSql = xSql & "     ,S_入出荷予定伝票ｻﾌﾞMF.提供時間CD "
    xSql = xSql & "     ,S_入出荷予定伝票ｻﾌﾞMF.料理名 "
    xSql = xSql & "     ,S_入出荷予定伝票ｻﾌﾞMF.発注者 "
    xSql = xSql & "     ,S_入出荷予定伝票ｻﾌﾞMF.責任者 "
    xSql = xSql & "     ,S_入出荷予定伝票ｻﾌﾞMF.小分け行番号 "
	xSql = xSql & "     ,? "
	xSql = xSql & "     ,? "
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)		    'ﾕｰｻﾞID…Varchar(8)
    Call xParameterList.AddVarchar(apstrSysDate, 19)	        '更新日付…Varchar(19)
	xSql = xSql & "FROM "	
	xSql = xSql & "  WJ_未出荷一覧 "	
	xSql = xSql & " INNER JOIN S_入出荷予定伝票ｻﾌﾞMF "	
	xSql = xSql & "    ON WJ_未出荷一覧.企業CD = S_入出荷予定伝票ｻﾌﾞMF.企業CD "	
	xSql = xSql & "   AND WJ_未出荷一覧.伝票番号 = S_入出荷予定伝票ｻﾌﾞMF.企業伝票番号 "	
	xSql = xSql & " INNER JOIN S_入出荷予定伝票HF "	
	xSql = xSql & "    ON S_入出荷予定伝票ｻﾌﾞMF.企業CD = S_入出荷予定伝票HF.企業CD "	
	xSql = xSql & "   AND S_入出荷予定伝票ｻﾌﾞMF.企業伝票番号 = S_入出荷予定伝票HF.企業伝票番号 "	
	xSql = xSql & "  LEFT JOIN ( "	
	xSql = xSql & "       SELECT "	
	xSql = xSql & "             企業CD "
	xSql = xSql & "            ,仕入先CD "
	xSql = xSql & "            ,MAX(買掛締年月日) AS 最大買掛締年月日 "
	xSql = xSql & "        FROM VJ_買掛締 "
    xSql = xSql & "       WHERE 仕入先CD = ? "
	xSql = xSql & "       GROUP BY 企業CD, 仕入先CD "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)    '仕入先CD:Numeric(8, 0)
	xSql = xSql & "    ) AS 買掛締F "
	xSql = xSql & "   ON S_入出荷予定伝票HF.企業CD = 買掛締F.企業CD "
	xSql = xSql & "  AND S_入出荷予定伝票HF.仕入先CD = 買掛締F.仕入先CD "
	xSql = xSql & "WHERE WJ_未出荷一覧.出荷確定ﾌﾗｸﾞ = 1 "
	xSql = xSql & "  AND WJ_未出荷一覧.SESSIONID = ? "
	xSql = xSql & "  AND WJ_未出荷一覧.作成日時 = ? "
    Call xParameterList.AddVarchar(apstrSessionID, 20)	            'SessionID…Varchar(20)
    Call xParameterList.AddVarchar(apstrSysDate, 19)	            '更新日付…Varchar(19)
	xSql = xSql & "  AND (買掛締F.最大買掛締年月日 < S_入出荷予定伝票HF.精算仕入日 OR 買掛締F.最大買掛締年月日 IS NULL) "	
	xSql = xSql & "  AND S_入出荷予定伝票HF.出荷確定ﾌﾗｸﾞ = 0 "	

    '操作ログ
	Call csPutActionLog_Param("action_asp", "登録", xSql, xParameterList, apstrLogName, "S", aplngLogonShiiresakiCd)
    Call csSQLMonitorLog("meisai_ajax_search.asp", "afShukkaKakutei1_2", xSql, xParameterList)
    
    'INSERT実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xUpdInsCnt, "afShukkaKakutei(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        apintResult = P_CON_MEISAI_RESULT_ERROR
        objConn.RollbackTrans           'ロールバック
    	Set xParameterList = Nothing
        Exit Function
    End Select

    xParameterList.Clear()
    Call csMonitorLog("meisai_ajax_search.asp", "afShukkaKakutei2")
    
	'SQL文（S_売上伝票HF新規作成）
	xSql = ""
	xSql = xSql & "INSERT INTO S_売上伝票HF "
	xSql = xSql & "     (企業CD "	
	xSql = xSql & "     ,企業伝票番号 "	
	xSql = xSql & "     ,元企業伝票番号 "	
	xSql = xSql & "     ,仕入先企業伝票番号 "	
	xSql = xSql & "     ,店舗CD "	
	xSql = xSql & "     ,部門CD "	
	xSql = xSql & "     ,仕入先CD "	
	xSql = xSql & "     ,仕入先営業所CD "	
	xSql = xSql & "     ,科目CD "	
	xSql = xSql & "     ,発注日 "	
	xSql = xSql & "     ,出荷日 "	
	xSql = xSql & "     ,売上日 "	
	xSql = xSql & "     ,検品区分 "	
	xSql = xSql & "     ,伝票区分 "	
	xSql = xSql & "     ,支払区分 "	
	xSql = xSql & "     ,店舗伝票合計金額 "	
	xSql = xSql & "     ,店舗伝票外税対象金額 "	
	xSql = xSql & "     ,店舗伝票外税消費税金額 "	
	xSql = xSql & "     ,伝票合計金額 "	
	xSql = xSql & "     ,伝票外税対象金額 "	
	xSql = xSql & "     ,伝票外税消費税金額 "	
	xSql = xSql & "     ,更新ﾌﾗｸﾞ "	
	xSql = xSql & "     ,確定日時 "	
	xSql = xSql & "     ,伝票発行区分 "	
	xSql = xSql & "     ,備考 "	
	xSql = xSql & "     ,摘要設定 "	
	xSql = xSql & "     ,ﾕｰｻﾞID "	
	xSql = xSql & "     ,更新日付) "	
	xSql = xSql & "SELECT "	
	xSql = xSql & "      S_入出荷予定伝票HF.企業CD "	
	xSql = xSql & "     ,S_入出荷予定伝票HF.企業伝票番号 "	
	xSql = xSql & "     ,S_入出荷予定伝票HF.元企業伝票番号 "	
	xSql = xSql & "     ,S_入出荷予定伝票HF.仕入先伝票番号 "	
	xSql = xSql & "     ,S_入出荷予定伝票HF.店舗CD "	
	xSql = xSql & "     ,S_入出荷予定伝票HF.部門CD "	
	xSql = xSql & "     ,S_入出荷予定伝票HF.仕入先CD "	
	xSql = xSql & "     ,S_入出荷予定伝票HF.仕入先営業所CD "	
	xSql = xSql & "     ,S_入出荷予定伝票HF.科目CD "	
	xSql = xSql & "     ,S_入出荷予定伝票HF.発注日 "	
	xSql = xSql & "     ,S_入出荷予定伝票HF.仕入日 "	
	xSql = xSql & "     ,S_入出荷予定伝票HF.精算仕入日 "	
	xSql = xSql & "     ,S_入出荷予定伝票HF.検品区分 "	
	xSql = xSql & "     ,S_入出荷予定伝票HF.伝票区分 "	
	xSql = xSql & "     ,S_入出荷予定伝票HF.支払区分 "	
	xSql = xSql & "     ,S_入出荷予定伝票HF.店舗伝票合計金額 "	
	xSql = xSql & "     ,S_入出荷予定伝票HF.店舗伝票外税対象金額 "	
	xSql = xSql & "     ,S_入出荷予定伝票HF.店舗伝票外税消費税金額 "	
	xSql = xSql & "     ,S_入出荷予定伝票HF.伝票合計金額 "	
	xSql = xSql & "     ,S_入出荷予定伝票HF.伝票外税対象金額 "	
	xSql = xSql & "     ,S_入出荷予定伝票HF.伝票外税消費税金額 "	
	xSql = xSql & "     ,S_入出荷予定伝票HF.更新ﾌﾗｸﾞ "	
	xSql = xSql & "     ,? "
    Call xParameterList.AddVarchar(apstrSysDate, 19)	            '更新日付…Varchar(19)
	xSql = xSql & "     ,CASE WHEN S_入出荷予定伝票HF.更新ﾌﾗｸﾞ = 9 "	
	xSql = xSql & "         THEN 1 "
	xSql = xSql & "         ELSE S_入出荷予定伝票HF.伝票発行区分 "
	xSql = xSql & "         END "
	xSql = xSql & "     ,'' "	
	xSql = xSql & "     ,ISNULL(S_入出荷予定伝票HF.摘要設定, 0) "	
	xSql = xSql & "     ,? "
	xSql = xSql & "     ,? "
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)		    'ﾕｰｻﾞID…Varchar(8)
    Call xParameterList.AddVarchar(apstrSysDate, 19)	        '更新日付…Varchar(19)
	xSql = xSql & "FROM "	
	xSql = xSql & "  WJ_未出荷一覧 "	
	xSql = xSql & " INNER JOIN S_入出荷予定伝票HF "	
	xSql = xSql & "    ON WJ_未出荷一覧.企業CD = S_入出荷予定伝票HF.企業CD "	
	xSql = xSql & "   AND WJ_未出荷一覧.伝票番号 = S_入出荷予定伝票HF.企業伝票番号 "
	xSql = xSql & "  LEFT JOIN ( "	
	xSql = xSql & "       SELECT "	
	xSql = xSql & "             企業CD "
	xSql = xSql & "            ,仕入先CD "
	xSql = xSql & "            ,MAX(買掛締年月日) AS 最大買掛締年月日 "
	xSql = xSql & "         FROM VJ_買掛締 "
    xSql = xSql & "        WHERE 仕入先CD = ? "
	xSql = xSql & "        GROUP BY 企業CD, 仕入先CD "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)    '仕入先CD:Numeric(8, 0)
	xSql = xSql & "    ) AS 買掛締F "
	xSql = xSql & "   ON S_入出荷予定伝票HF.企業CD = 買掛締F.企業CD "
	xSql = xSql & "  AND S_入出荷予定伝票HF.仕入先CD = 買掛締F.仕入先CD "
	xSql = xSql & "WHERE WJ_未出荷一覧.出荷確定ﾌﾗｸﾞ = 1 "
	xSql = xSql & "  AND WJ_未出荷一覧.SESSIONID = ? "
	xSql = xSql & "  AND WJ_未出荷一覧.作成日時 = ? "
    Call xParameterList.AddVarchar(apstrSessionID, 20)	            'SessionID…Varchar(20)
    Call xParameterList.AddVarchar(apstrSysDate, 19)	            '更新日付…Varchar(19)
	xSql = xSql & "  AND (買掛締F.最大買掛締年月日 < S_入出荷予定伝票HF.精算仕入日 OR 買掛締F.最大買掛締年月日 IS NULL) "	
	xSql = xSql & "  AND S_入出荷予定伝票HF.出荷確定ﾌﾗｸﾞ = 0 "	

    '操作ログ
	Call csPutActionLog_Param("action_asp", "登録", xSql, xParameterList, apstrLogName, "S", aplngLogonShiiresakiCd)
    Call csSQLMonitorLog("meisai_ajax_search.asp", "afShukkaKakutei2", xSql, xParameterList)
    
    'INSERT実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xUpdInsCnt, "afShukkaKakutei(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        apintResult = P_CON_MEISAI_RESULT_ERROR
        objConn.RollbackTrans           'ロールバック
    	Set xParameterList = Nothing
        Exit Function
    End Select

    xParameterList.Clear()
    Call csMonitorLog("meisai_ajax_search.asp", "afShukkaKakutei3")
    
	'SQL文（S_売上伝票ｻﾌﾞHF新規作成）
	xSql = ""
	xSql = xSql & "INSERT INTO S_売上伝票ｻﾌﾞHF "
	xSql = xSql & "     (企業CD "	
	xSql = xSql & "     ,企業伝票番号 "	
	xSql = xSql & "     ,配送ﾊﾟﾀｰﾝCD "	
	xSql = xSql & "     ,消費税率 "	
	xSql = xSql & "     ,ﾋﾟｯｷﾝｸﾞ日 "	
	xSql = xSql & "     ,伝票内税消費税金額 "	
	xSql = xSql & "     ,店舗伝票内税消費税金額 "	
	xSql = xSql & "     ,ﾕｰｻﾞID "	
	xSql = xSql & "     ,更新日付) "	
	xSql = xSql & "SELECT "	
	xSql = xSql & "      S_入出荷予定伝票ｻﾌﾞHF.企業CD "	
	xSql = xSql & "     ,S_入出荷予定伝票ｻﾌﾞHF.企業伝票番号 "	
	xSql = xSql & "     ,S_入出荷予定伝票ｻﾌﾞHF.配送ﾊﾟﾀｰﾝCD "	
	xSql = xSql & "     ,S_入出荷予定伝票ｻﾌﾞHF.消費税率 "	
	xSql = xSql & "     ,S_入出荷予定伝票ｻﾌﾞHF.ﾋﾟｯｷﾝｸﾞ日 "	
	xSql = xSql & "     ,S_入出荷予定伝票ｻﾌﾞHF.伝票内税消費税金額 "	
	xSql = xSql & "     ,S_入出荷予定伝票ｻﾌﾞHF.店舗伝票内税消費税金額 "	
	xSql = xSql & "     ,? "
	xSql = xSql & "     ,? "
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)		    'ﾕｰｻﾞID…Varchar(8)
    Call xParameterList.AddVarchar(apstrSysDate, 19)	        '更新日付…Varchar(19)
	xSql = xSql & "FROM "	
	xSql = xSql & "  WJ_未出荷一覧 WITH(NOLOCK) "	
	xSql = xSql & " INNER JOIN S_入出荷予定伝票ｻﾌﾞHF WITH(NOLOCK) "	
	xSql = xSql & "    ON WJ_未出荷一覧.企業CD = S_入出荷予定伝票ｻﾌﾞHF.企業CD "	
	xSql = xSql & "   AND WJ_未出荷一覧.伝票番号 = S_入出荷予定伝票ｻﾌﾞHF.企業伝票番号 "	
	xSql = xSql & " INNER JOIN S_入出荷予定伝票HF WITH(NOLOCK) "	
	xSql = xSql & "    ON S_入出荷予定伝票ｻﾌﾞHF.企業CD = S_入出荷予定伝票HF.企業CD "	
	xSql = xSql & "   AND S_入出荷予定伝票ｻﾌﾞHF.企業伝票番号 = S_入出荷予定伝票HF.企業伝票番号 "	
	xSql = xSql & "  LEFT JOIN ( "
	xSql = xSql & "       SELECT "	
	xSql = xSql & "             企業CD "
	xSql = xSql & "            ,仕入先CD "
	xSql = xSql & "            ,MAX(買掛締年月日) AS 最大買掛締年月日 "
	xSql = xSql & "         FROM VJ_買掛締 WITH(NOLOCK) "
    xSql = xSql & "        WHERE 仕入先CD = ? "
	xSql = xSql & "        GROUP BY 企業CD, 仕入先CD "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)    '仕入先CD:Numeric(8, 0)
	xSql = xSql & "    ) AS 買掛締F "
	xSql = xSql & "   ON S_入出荷予定伝票HF.企業CD = 買掛締F.企業CD "
	xSql = xSql & "  AND S_入出荷予定伝票HF.仕入先CD = 買掛締F.仕入先CD "
	xSql = xSql & "WHERE WJ_未出荷一覧.出荷確定ﾌﾗｸﾞ = 1 "
	xSql = xSql & "  AND WJ_未出荷一覧.SESSIONID = ? "
	xSql = xSql & "  AND WJ_未出荷一覧.作成日時 = ? "
    Call xParameterList.AddVarchar(apstrSessionID, 20)	            'SessionID…Varchar(20)
    Call xParameterList.AddVarchar(apstrSysDate, 19)	            '更新日付…Varchar(19)
	xSql = xSql & "  AND (買掛締F.最大買掛締年月日 < S_入出荷予定伝票HF.精算仕入日 OR 買掛締F.最大買掛締年月日 IS NULL) "	
	xSql = xSql & "  AND S_入出荷予定伝票HF.出荷確定ﾌﾗｸﾞ = 0 "	

    '操作ログ
	Call csPutActionLog_Param("action_asp", "登録", xSql, xParameterList, apstrLogName, "S", aplngLogonShiiresakiCd)
    Call csSQLMonitorLog("meisai_ajax_search.asp", "afShukkaKakutei3", xSql, xParameterList)
    
    'INSERT実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xUpdInsCnt, "afShukkaKakutei(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        apintResult = P_CON_MEISAI_RESULT_ERROR
        objConn.RollbackTrans           'ロールバック
    	Set xParameterList = Nothing
        Exit Function
    End Select

    xParameterList.Clear()
    Call csMonitorLog("meisai_ajax_search.asp", "afShukkaKakutei4")
    
	'SQL文（WG_卸在庫引当食材）
	xSql = ""
	xSql = xSql & "INSERT INTO WG_卸在庫引当食材 "
	xSql = xSql & "     (SESSIONID "	
	xSql = xSql & "     ,作成日時 "	
	xSql = xSql & "     ,仕入先CD "	
	xSql = xSql & "     ,業者食材CD "	
	xSql = xSql & "     ,賞味期限 "	
	xSql = xSql & "     ,ロット番号 "	
	xSql = xSql & "     ,営業所CD "	
	xSql = xSql & "     ,企業CD "	
	xSql = xSql & "     ,店舗CD "	
	xSql = xSql & "     ,データ種別 "	
	xSql = xSql & "     ,データ区分 "	
	xSql = xSql & "     ,数量 "	
	xSql = xSql & "     ,企業伝票番号 "	
	xSql = xSql & "     ,行番号 "
	xSql = xSql & "     ,年月日 "
	xSql = xSql & "     ,在庫管理区分1 "
	xSql = xSql & "     ,在庫管理区分2 "
	xSql = xSql & "     ,在庫管理単位 "
	xSql = xSql & "     ,出荷可能期限 "
	xSql = xSql & "     ,ﾕｰｻﾞID) "	
	xSql = xSql & "SELECT "	
	xSql = xSql & "      ? "
	xSql = xSql & "     ,? "
    Call xParameterList.AddVarchar(apstrSessionID, 20)	        'SessionID…Varchar(20)
    Call xParameterList.AddVarchar(apstrSysDate, 19)	        '更新日付…Varchar(19)
	xSql = xSql & "     ,S_入出荷予定伝票HF.仕入先CD "
	xSql = xSql & "     ,S_入出荷予定伝票MF.業者食材CD "
	xSql = xSql & "     ,'' AS 賞味期限 "
	xSql = xSql & "     ,'' AS ロット番号 "
	xSql = xSql & "     ,S_入出荷予定伝票HF.仕入先営業所CD "
	xSql = xSql & "     ,S_入出荷予定伝票HF.企業CD "
	xSql = xSql & "     ,S_入出荷予定伝票HF.店舗CD "
	xSql = xSql & "     ,CASE WHEN S_入出荷予定伝票MF.出荷数量 >= 0 "
	xSql = xSql & "         THEN 'S' "
	xSql = xSql & "         ELSE 'N' "
	xSql = xSql & "         END AS データ種別 "
	xSql = xSql & "     ,CASE WHEN S_入出荷予定伝票MF.出荷数量 >= 0 "
	xSql = xSql & "         THEN 0 "
	xSql = xSql & "         ELSE 2 "
	xSql = xSql & "         END AS データ区分 "
	xSql = xSql & "     ,ABS(CASE WHEN M_食材在庫情報_卸.在庫管理単位 = 0 "
	xSql = xSql & "         THEN S_入出荷予定伝票MF.出荷数量 / M_業者企業食材.発注入数 "
	xSql = xSql & "         ELSE S_入出荷予定伝票MF.出荷数量 "
	xSql = xSql & "         END) AS 数量 "
	xSql = xSql & "     ,S_入出荷予定伝票HF.企業伝票番号 "
	xSql = xSql & "     ,S_入出荷予定伝票MF.行番号 "
	xSql = xSql & "     ,S_入出荷予定伝票HF.仕入日 "
	xSql = xSql & "     ,M_食材在庫情報_卸.在庫管理区分1 "
	xSql = xSql & "     ,M_食材在庫情報_卸.在庫管理区分2 "
	xSql = xSql & "     ,M_食材在庫情報_卸.在庫管理単位 "
	xSql = xSql & "     ,M_食材在庫情報_卸.出荷可能期限 "
	xSql = xSql & "     ,? "
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)		    'ﾕｰｻﾞID…Varchar(8)
	xSql = xSql & "FROM "	
	xSql = xSql & "  WJ_未出荷一覧 WITH(NOLOCK) "	
	xSql = xSql & " INNER JOIN S_入出荷予定伝票HF WITH(NOLOCK) "	
	xSql = xSql & "    ON WJ_未出荷一覧.企業CD = S_入出荷予定伝票HF.企業CD "	
	xSql = xSql & "   AND WJ_未出荷一覧.伝票番号 = S_入出荷予定伝票HF.企業伝票番号 "	
	xSql = xSql & " INNER JOIN S_入出荷予定伝票MF WITH(NOLOCK) "	
	xSql = xSql & "    ON S_入出荷予定伝票MF.企業CD = WJ_未出荷一覧.企業CD "	
	xSql = xSql & "   AND S_入出荷予定伝票MF.企業伝票番号 = WJ_未出荷一覧.伝票番号 "	
	xSql = xSql & "  LEFT JOIN ( "	
	xSql = xSql & "       SELECT "	
	xSql = xSql & "             企業CD "
	xSql = xSql & "            ,仕入先CD "
	xSql = xSql & "            ,MAX(買掛締年月日) AS 最大買掛締年月日 "
	xSql = xSql & "         FROM VJ_買掛締 WITH(NOLOCK) "
    xSql = xSql & "        WHERE 仕入先CD = ? "
	xSql = xSql & "        GROUP BY 企業CD, 仕入先CD "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)    '仕入先CD:Numeric(8, 0)
	xSql = xSql & "          ) AS 買掛締F "
	xSql = xSql & "         ON S_入出荷予定伝票HF.企業CD = 買掛締F.企業CD "
	xSql = xSql & "        AND S_入出荷予定伝票HF.仕入先CD = 買掛締F.仕入先CD "
	xSql = xSql & " INNER JOIN M_食材在庫情報_卸 WITH(NOLOCK) "	
	xSql = xSql & "         ON M_食材在庫情報_卸.業者CD = S_入出荷予定伝票HF.仕入先CD "	
	xSql = xSql & "        AND M_食材在庫情報_卸.企業CD = S_入出荷予定伝票HF.企業CD "
	xSql = xSql & "        AND M_食材在庫情報_卸.業者食材CD = S_入出荷予定伝票MF.業者食材CD "
	xSql = xSql & " INNER JOIN M_業者企業食材 WITH(NOLOCK) "	
	xSql = xSql & "         ON M_業者企業食材.業者CD = S_入出荷予定伝票HF.仕入先CD "
	xSql = xSql & "        AND M_業者企業食材.企業CD = S_入出荷予定伝票HF.企業CD "
	xSql = xSql & "        AND M_業者企業食材.業者食材CD = S_入出荷予定伝票MF.業者食材CD "
	xSql = xSql & "WHERE WJ_未出荷一覧.出荷確定ﾌﾗｸﾞ = 1 "
	xSql = xSql & "  AND WJ_未出荷一覧.SESSIONID = ? "
	xSql = xSql & "  AND WJ_未出荷一覧.作成日時 = ? "
    Call xParameterList.AddVarchar(apstrSessionID, 20)	            'SessionID…Varchar(20)
    Call xParameterList.AddVarchar(apstrSysDate, 19)	            '更新日付…Varchar(19)
	xSql = xSql & "  AND (買掛締F.最大買掛締年月日 < S_入出荷予定伝票HF.精算仕入日 OR 買掛締F.最大買掛締年月日 IS NULL) "	
	xSql = xSql & "  AND S_入出荷予定伝票HF.出荷確定ﾌﾗｸﾞ = 0 "	
	xSql = xSql & "  AND (M_食材在庫情報_卸.業者食材CD IS NOT NULL OR M_食材在庫情報_卸.業者食材CD = '') "	
	xSql = xSql & "  AND M_食材在庫情報_卸.在庫管理区分1 > 0 "	
	xSql = xSql & "  AND S_入出荷予定伝票HF.仕入日 BETWEEN M_食材在庫情報_卸.在庫管理期間開始日 AND M_食材在庫情報_卸.在庫管理期間終了日 "	
   
    Call csSQLMonitorLog("meisai_ajax_search.asp", "afShukkaKakutei4", xSql, xParameterList)
    'INSERT実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xUpdInsCnt, "afShukkaKakutei(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        apintResult = P_CON_MEISAI_RESULT_ERROR
        objConn.RollbackTrans           'ロールバック
    	Set xParameterList = Nothing
        Exit Function
    End Select

    xParameterList.Clear()
    
	'SQL文（S_売上伝票HF更新）
    Call csMonitorLog("meisai_ajax_search.asp", "afShukkaKakutei5")
	xSql = ""
	xSql = xSql & "UPDATE S_入出荷予定伝票HF "
	xSql = xSql & "SET 出荷確定ﾌﾗｸﾞ = WJ_未出荷一覧.出荷確定ﾌﾗｸﾞ "	
	xSql = xSql & "   ,ﾕｰｻﾞID = ? "
	xSql = xSql & "   ,更新日付 = ? "
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)		    'ﾕｰｻﾞID…Varchar(8)
    Call xParameterList.AddVarchar(apstrSysDate, 19)	            '更新日付…Varchar(19)
	xSql = xSql & "FROM "	
	xSql = xSql & "  WJ_未出荷一覧 WITH(NOLOCK) "	
	xSql = xSql & " INNER JOIN S_入出荷予定伝票HF WITH(NOLOCK) "	
	xSql = xSql & "    ON WJ_未出荷一覧.企業CD = S_入出荷予定伝票HF.企業CD "	
	xSql = xSql & "   AND WJ_未出荷一覧.伝票番号 = S_入出荷予定伝票HF.企業伝票番号 "	
	xSql = xSql & "  LEFT JOIN ( "	
	xSql = xSql & "       SELECT "	
	xSql = xSql & "             企業CD "
	xSql = xSql & "            ,仕入先CD "
	xSql = xSql & "            ,MAX(買掛締年月日) AS 最大買掛締年月日 "
	xSql = xSql & "         FROM VJ_買掛締 WITH(NOLOCK) "
    xSql = xSql & "        WHERE 仕入先CD = ? "
	xSql = xSql & "         GROUP BY 企業CD, 仕入先CD "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)    '仕入先CD:Numeric(8, 0)
	xSql = xSql & "      ) AS 買掛締F "
	xSql = xSql & "     ON S_入出荷予定伝票HF.企業CD = 買掛締F.企業CD "
	xSql = xSql & "    AND S_入出荷予定伝票HF.仕入先CD = 買掛締F.仕入先CD "
	xSql = xSql & "WHERE WJ_未出荷一覧.出荷確定ﾌﾗｸﾞ = 1 "
	xSql = xSql & "  AND WJ_未出荷一覧.SESSIONID = ? "
	xSql = xSql & "  AND WJ_未出荷一覧.作成日時 = ? "
    Call xParameterList.AddVarchar(apstrSessionID, 20)	            'SessionID…Varchar(20)
    Call xParameterList.AddVarchar(apstrSysDate, 19)	            '更新日付…Varchar(19)
	xSql = xSql & "  AND (買掛締F.最大買掛締年月日 < S_入出荷予定伝票HF.精算仕入日 OR 買掛締F.最大買掛締年月日 IS NULL) "	
	xSql = xSql & "  AND S_入出荷予定伝票HF.出荷確定ﾌﾗｸﾞ = 0 "	

    '操作ログ
	Call csPutActionLog_Param("action_asp", "更新", xSql, xParameterList, apstrLogName, "S", aplngLogonShiiresakiCd)
    Call csSQLMonitorLog("meisai_ajax_search.asp", "afShukkaKakutei5", xSql, xParameterList)
    
    'UPDATE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xUpdInsCnt, "afShukkaKakutei(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        apintResult = P_CON_MEISAI_RESULT_ERROR
        objConn.RollbackTrans           'ロールバック
    	Set xParameterList = Nothing
        Exit Function
    End Select

    
    Call csMonitorLog("meisai_ajax_search.asp", "afShukkaKakutei6")
	'■■■PG_在庫引当 プロシージャ起動
    '操作ログ
	Call csPutActionLog("action_asp", "EXE実行開始", "PG_在庫引当", apstrLogName, "S", aplngLogonShiiresakiCd)

	'ｵﾌﾞｼﾞｪｸﾄ生成
	Set apobjCommand = Server.CreateObject ("ADODB.Command")

	'出荷データより在庫引当を行う
	With apobjCommand
		'ｺﾈｸﾄ
		Set .ActiveConnection = objConn
		'TimeOut時間の設定
		.CommandTimeout = SQL_TIMEOUT
		'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
		.CommandType = 4
		'ｽﾄｱﾄﾞ名設定	
		.CommandText = "PG_在庫引当"
		'ﾊﾟﾗﾒｰﾀ設定
		.Parameters.Append .CreateParameter("errcd", 20, 4) '戻り値
		.Parameters.Append .CreateParameter("SessionID", 200, 1, 20, apstrSessionID)
		.Parameters.Append .CreateParameter("CreateDate", 200, 1, 23, apstrSysDate)
		
		'実行
		.Execute
	End With

	If Err.number<>0 Then
		objConn.RollbackTrans
		'DBエラー発生時
		apintResult = P_CON_MEISAI_RESULT_ERROR
		call csOutputLogTxt(err.number, "PG_在庫引当(meisai_ajax_search.asp):" & err.Description, "Error",SESSION("PROCID"))
		Set apobjCommand = Nothing
    	Set xParameterList = Nothing
		Exit Function
	End If
	
	'ｵﾌﾞｼﾞｪｸﾄ解放
	Set apobjCommand = Nothing
	
	objConn.CommitTrans		'コミット
'	objConn.RollbackTrans   'デバッグ用ロールバック

	Set xParameterList = Nothing

	afShukkaKakutei = True
	
End Function

Function afMstTanakaHanei()
'************************************************************************
'*  関数名      : Function afMstTanakaHanei
'*  機能概要    : マスタ単価反映
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.2.12  新規作成 by 内田
'*              : Rev 14.7.24  WG_卸在庫引当食材の登録・ActionLog出力の障害対応 by 内田
'*              : Rev 16.5.19  No.16_007 ホンダ開発(#208)(CInt-->CLng対応) by 藤本
'*              : Rev.17.5.16  No.17_014 タイムアウト・内部エラー改善  by 西野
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

    Dim xMstDenpyoTax_InKingaku        '伝票内税消費税金額
    Dim xMstTenpoTax_InKingaku         '店舗伝票内税消費税金額

    Dim xMstGyoNo()				    '行番号
    Dim xMstSoubahinKbn()			'相場品区分
    Dim xMstShiireTanka()			'仕入単価
    Dim xMstShiireKingaku()		    '仕入金額
    Dim xMstTenpoShiireTanka()		'店舗仕入単価
    Dim xMstTenpoShiireKingaku()	'店舗仕入金額

    Dim xResultCode
	
	afMstTanakaHanei = False
	Call csMonitorLog("meisai_ajax_search.asp", "afMstTanakaHanei1")
	Set xParameterList = New ParameterList
	
	'消費税率取得
	xSql = ""
	xSql = xSql & "SELECT "
	xSql = xSql & "      新消費税開始日 "
	xSql = xSql & "     ,新消費税率 "
	xSql = xSql & "     ,旧消費税率 "
	xSql = xSql & "FROM M_ｺﾝﾄﾛｰﾙ WITH(NOLOCK) "
	xSql = xSql & "WHERE ID = 1 "
    Call csSQLMonitorLog("meisai_ajax_search.asp", "afMstTanakaHanei1", xSql, xParameterList)
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xShouhizeiCnt, xShouhizeiList, "afMstTanakaHanei(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    	xstrNewTaxStartDate = xShouhizeiList(0, 0)
		xstrNewTaxRate      = xShouhizeiList(1, 0)
		xstrOldTaxRate      = xShouhizeiList(2, 0)
    Case Else
        'SQL_NG, SQL_DATA_NONE
	    apintResult = P_CON_MEISAI_RESULT_ERROR
    	Set xParameterList = Nothing
		Exit Function
    End Select

    xParameterList.Clear()

	'SQL文（更新元データ取得）
    Call csMonitorLog("meisai_ajax_search.asp", "afMstTanakaHanei2")
	xSql = ""
	xSql = xSql & "SELECT "
	xSql = xSql & "      S_入出荷予定伝票HF.企業CD "
	xSql = xSql & "     ,S_入出荷予定伝票HF.企業伝票番号 "
	xSql = xSql & "     ,VM_店舗使用食材単価一覧.消費税区分 AS 消費税区分 "
	xSql = xSql & "     ,M_企業仕入先.消費税端数桁数 "
	xSql = xSql & "     ,M_企業仕入先.消費税端数処理区分 "
	xSql = xSql & "     ,M_企業仕入先.ﾏｽﾀ単価自動反映区分 "
	xSql = xSql & "     ,M_店舗.FC区分 "
	xSql = xSql & "     ,S_入出荷予定伝票HF.仕入日 "
	xSql = xSql & "     ,S_入出荷予定伝票MF.行番号 "
	xSql = xSql & "     ,VM_店舗使用食材単価一覧.本部売価 AS 本部売価 "
	xSql = xSql & "     ,VM_店舗使用食材単価一覧.店舗売価 AS 店舗売価 "
	xSql = xSql & "     ,VM_店舗使用食材単価一覧.相場品区分 AS 相場品区分 "
	xSql = xSql & "     ,S_入出荷予定伝票MF.仕入単価 "
	xSql = xSql & "     ,S_入出荷予定伝票MF.店舗仕入単価 "
	xSql = xSql & "     ,S_入出荷予定伝票MF.仕入数量 "
	xSql = xSql & "     ,M_企業仕入先.合計端数桁数 "
	xSql = xSql & "     ,M_企業仕入先.合計端数処理区分 "
	xSql = xSql & "     ,ISNULL(S_入出荷予定伝票ｻﾌﾞHF.消費税率, 0) "
	xSql = xSql & "FROM S_入出荷予定伝票HF WITH(NOLOCK) "
	xSql = xSql & "INNER JOIN S_入出荷予定伝票MF WITH(NOLOCK) "
	xSql = xSql & "     ON S_入出荷予定伝票MF.企業CD = S_入出荷予定伝票HF.企業CD "
	xSql = xSql & "    AND S_入出荷予定伝票MF.企業伝票番号 = S_入出荷予定伝票HF.企業伝票番号 "
	xSql = xSql & "INNER JOIN WJ_未出荷一覧 WITH(NOLOCK) "
	xSql = xSql & "     ON S_入出荷予定伝票MF.企業CD = WJ_未出荷一覧.企業CD "
	xSql = xSql & "    AND S_入出荷予定伝票MF.企業伝票番号 = WJ_未出荷一覧.伝票番号 "
	xSql = xSql & "LEFT JOIN ( "	
	xSql = xSql & "     SELECT "	
	xSql = xSql & "          企業CD "
	xSql = xSql & "         ,仕入先CD "
	xSql = xSql & "         ,MAX(買掛締年月日) AS 最大買掛締年月日 "
	xSql = xSql & "     FROM VJ_買掛締 WITH(NOLOCK) "
	xSql = xSql & "     GROUP BY 企業CD, 仕入先CD "
	xSql = xSql & "     ) AS 買掛締F "
	xSql = xSql & "     ON S_入出荷予定伝票HF.企業CD = 買掛締F.企業CD "
	xSql = xSql & "    AND S_入出荷予定伝票HF.仕入先CD = 買掛締F.仕入先CD "
	xSql = xSql & "LEFT JOIN ( "
	xSql = xSql & cfGetSubQuery_TenpoShiyoShokuzai(xObjSelectItem)
	xSql = xSql & ") AS VM_店舗使用食材単価一覧 "
	xSql = xSql & "     ON S_入出荷予定伝票MF.企業CD = VM_店舗使用食材単価一覧.企業CD "
	xSql = xSql & "    AND S_入出荷予定伝票HF.店舗CD = VM_店舗使用食材単価一覧.店舗CD "
	xSql = xSql & "    AND S_入出荷予定伝票HF.仕入先CD = VM_店舗使用食材単価一覧.仕入先CD "
	xSql = xSql & "    AND S_入出荷予定伝票MF.企業食材CD = VM_店舗使用食材単価一覧.企業食材CD "
	xSql = xSql & "    AND S_入出荷予定伝票HF.仕入日 >= VM_店舗使用食材単価一覧.開始日 "
	xSql = xSql & "    AND S_入出荷予定伝票HF.仕入日 < VM_店舗使用食材単価一覧.終了日 "
	xSql = xSql & "LEFT JOIN M_企業仕入先 WITH(NOLOCK) "
	xSql = xSql & "     ON M_企業仕入先.企業CD = S_入出荷予定伝票HF.企業CD "
	xSql = xSql & "    AND M_企業仕入先.仕入先CD = S_入出荷予定伝票HF.仕入先CD "
	xSql = xSql & "LEFT JOIN M_店舗 WITH(NOLOCK) "
	xSql = xSql & "     ON M_店舗.企業CD = S_入出荷予定伝票HF.企業CD "
	xSql = xSql & "    AND M_店舗.店舗CD = S_入出荷予定伝票HF.店舗CD "
	xSql = xSql & "LEFT JOIN S_入出荷予定伝票ｻﾌﾞHF WITH(NOLOCK) "
	xSql = xSql & "     ON S_入出荷予定伝票ｻﾌﾞHF.企業CD = S_入出荷予定伝票HF.企業CD "
	xSql = xSql & "    AND S_入出荷予定伝票ｻﾌﾞHF.企業伝票番号 = S_入出荷予定伝票HF.企業伝票番号 "
	xSql = xSql & "WHERE WJ_未出荷一覧.出荷確定ﾌﾗｸﾞ = 1 "
	xSql = xSql & "  AND WJ_未出荷一覧.SESSIONID = ? "
	xSql = xSql & "  AND WJ_未出荷一覧.作成日時 = ? "
    Call xParameterList.AddVarchar(apstrSessionID, 20)	            'SessionID…Varchar(20)
    Call xParameterList.AddVarchar(apstrSysDate, 19)	            '更新日付…Varchar(19)
	xSql = xSql & "  AND (買掛締F.最大買掛締年月日 < S_入出荷予定伝票HF.精算仕入日 OR 買掛締F.最大買掛締年月日 IS NULL) "	
	xSql = xSql & "  AND S_入出荷予定伝票HF.出荷確定ﾌﾗｸﾞ = 0 "	
	
	Call csSQLMonitorLog("meisai_ajax_search.asp", "afMstTanakaHanei2", xSql, xParameterList)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xMstTankaCnt, xMstTankaList, "afMstTanakaHanei(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        xParameterList.Clear()
    Case Else
	    apintResult = P_CON_MEISAI_RESULT_ERROR
    	Set xParameterList = Nothing
		Exit Function
    End Select

	objConn.BeginTrans			'トランザクション
	
	'更新データループ
	xIdx = 0
	Do While xIdx <= UBound(xMstTankaList, 2)
        xMstKigyoCD         = CLng(xMstTankaList(P_CON_COL_MST_KIGYO_CD, xIdx))
        xMstDenpyoNo        = CLng(xMstTankaList(P_CON_COL_MST_DENPYO_NO, xIdx))
        xMstTaxHasuuKeta    = CLng(xMstTankaList(P_CON_COL_MST_TAX_HASUU_KETA, xIdx))
        xMstTaxHasuuKbn     = CLng(xMstTankaList(P_CON_COL_MST_TAX_HASUU_KBN, xIdx))
        xMstTankaHaneiKbn   = CLng(xMstTankaList(P_CON_COL_MST_TANKA_HANEI_KBN, xIdx))
        xMstFcKbn           = CLng(xMstTankaList(P_CON_COL_MST_FC_KBN, xIdx))
        xMstHasuuKeta       = CLng(xMstTankaList(P_CON_COL_MST_HASUU_KETA, xIdx))
        xMstHasuuKbn        = CLng(xMstTankaList(P_CON_COL_MST_HASUU_KBN, xIdx))
		If CDbl(xMstTankaList(P_CON_COL_MST_SHOHIZEI_RITU, xIdx)) <> 0 Then
		    xstrTaxRate = CDbl(xMstTankaList(P_CON_COL_MST_SHOHIZEI_RITU, xIdx))
		Else
		    If xMstTankaList(P_CON_COL_MST_SHIIRE_DATE, xIdx) < xstrNewTaxStartDate Then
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
        xMstDenpyoTax_InKingaku = 0
        xMstTenpoTax_InKingaku = 0

		'再計算処理
		Erase xMstGyoNo
		Erase xMstSoubahinKbn
		Erase xMstShiireTanka
		Erase xMstShiireKingaku
		Erase xMstTenpoShiireTanka
		Erase xMstTenpoShiireKingaku
		
		xIdx2 = 0
		Do While xIdx <= UBound(xMstTankaList,2)
            xMstTaxKbn = CLng(xMstTankaList(P_CON_COL_MST_TAX_KBN, xIdx2))

			Redim Preserve xMstGyoNo(xIdx2)
			Redim Preserve xMstSoubahinKbn(xIdx2)
			Redim Preserve xMstShiireTanka(xIdx2)
			Redim Preserve xMstShiireKingaku(xIdx2)
			Redim Preserve xMstTenpoShiireTanka(xIdx2)
			Redim Preserve xMstTenpoShiireKingaku(xIdx2)
			
			xMstGyoNo(xIdx2) = xMstTankaList(P_CON_COL_MST_GYO_NO, xIdx)
			xMstSoubahinKbn(xIdx2) = CLng(xMstTankaList(P_CON_COL_MST_SOUBA_KBN, xIdx))
			If xMstSoubahinKbn(xIdx2) = 2 Then
				'相場品
				'仕入単価 = S_入出荷予定伝票MF.仕入単価
				'仕入金額 = 端数処理(S_入出荷予定伝票MF.仕入単価 * 仕入数量)
				xMstShiireTanka(xIdx2) = xMstTankaList(P_CON_COL_MST_HONBU_PRICE_OLD_Y, xIdx)
				xMstShiireKingaku(xIdx2) = afRoundSyori(xMstTankaList(P_CON_COL_MST_HONBU_PRICE_OLD_Y, xIdx) * xMstTankaList(P_CON_COL_MST_SHIIRE_SUURYO, xIdx), xMstHasuuKeta, xMstHasuuKbn)
				If xMstFcKbn = 0 Then
					'FC区分=0 → 
					'店舗仕入単価 = 入出荷予定伝票MF.仕入単価
					'店舗仕入金額 = 端数処理(S_入出荷予定伝票MF.仕入単価 * 仕入数量)
					xMstTenpoShiireTanka(xIdx2) = xMstTankaList(P_CON_COL_MST_HONBU_PRICE_OLD_Y, xIdx)
				    xMstTenpoShiireKingaku(xIdx2) = afRoundSyori(xMstTankaList(P_CON_COL_MST_HONBU_PRICE_OLD_Y, xIdx) * xMstTankaList(P_CON_COL_MST_SHIIRE_SUURYO, xIdx), xMstHasuuKeta, xMstHasuuKbn)
				Else
					'FC区分=1 → 
					'店舗仕入単価 = 入出荷予定伝票MF.店舗仕入単価
					'店舗仕入金額 = 端数処理(S_入出荷予定伝票MF.店舗仕入単価 * 仕入数量)
					xMstTenpoShiireTanka(xIdx2) = xMstTankaList(P_CON_COL_MST_TENPO_PRICE_OLD_Y, xIdx)
				    xMstTenpoShiireKingaku(xIdx2) = afRoundSyori(xMstTankaList(P_CON_COL_MST_TENPO_PRICE_OLD_Y, xIdx) * xMstTankaList(P_CON_COL_MST_SHIIRE_SUURYO, xIdx), xMstHasuuKeta, xMstHasuuKbn)
                End If
			Else
				'通常
				'仕入単価 = 本部売価
				'仕入金額 = 端数処理(本部売価 * 仕入数量)
				xMstShiireTanka(xIdx2) = xMstTankaList(P_CON_COL_MST_HONBU_PRICE, xIdx)
				xMstShiireKingaku(xIdx2) = afRoundSyori(xMstTankaList(P_CON_COL_MST_HONBU_PRICE, xIdx) * xMstTankaList(P_CON_COL_MST_SHIIRE_SUURYO, xIdx), xMstHasuuKeta, xMstHasuuKbn)
				If xMstFcKbn = 0 Then
					'FC区分=0 → 
					'店舗仕入単価 = 本部売価
					'店舗仕入金額 = 端数処理(本部売価 * 仕入数量)
					xMstTenpoShiireTanka(xIdx2) = xMstTankaList(P_CON_COL_MST_HONBU_PRICE, xIdx)
				    xMstTenpoShiireKingaku(xIdx2) = afRoundSyori(xMstTankaList(P_CON_COL_MST_HONBU_PRICE, xIdx) * xMstTankaList(P_CON_COL_MST_SHIIRE_SUURYO, xIdx), xMstHasuuKeta, xMstHasuuKbn)
				Else
					'FC区分=1 → 
					'店舗仕入単価 = 店舗売価
					'店舗仕入金額 = 端数処理(店舗売価 * 仕入数量)
					xMstTenpoShiireTanka(xIdx2) = xMstTankaList(P_CON_COL_MST_TENPO_PRICE, xIdx)
				    xMstTenpoShiireKingaku(xIdx2) = afRoundSyori(xMstTankaList(P_CON_COL_MST_TENPO_PRICE, xIdx) * xMstTankaList(P_CON_COL_MST_SHIIRE_SUURYO, xIdx), xMstHasuuKeta, xMstHasuuKbn)
				End If
			End If
			'集計
			'伝票合計金額 = 仕入金額の集計
			'店舗伝票合計金額 = 店舗仕入金額の集計
			xMstDenpyoGokeiKingaku = xMstDenpyoGokeiKingaku + xMstShiireKingaku(xIdx2) 
			xMstTenpoGokeiKingaku = xMstTenpoGokeiKingaku + xMstTenpoShiireKingaku(xIdx2) 
			If xMstTaxKbn = 0 Then
			    '消費税区分 = 0(外税)
			    '伝票外税対象金額 = 仕入金額の集計
			    '店舗伝票外税対象金額 = 店舗仕入金額の集計
				xMstDenpyoTaxTaishoKingaku = xMstDenpyoTaxTaishoKingaku + xMstShiireKingaku(xIdx2) 
				xMstTenpoTaxTaishoKingaku = xMstTenpoTaxTaishoKingaku + xMstTenpoShiireKingaku(xIdx2)
			ElseIf xMstTaxKbn = 1 Then
			    '消費税区分 = 1(内税)
			    '伝票内税消費税金額 = 【仕入金額 * 消費税率 / (100 + 消費税率)】の集計
			    '店舗伝票内税消費税金額 = 【店舗仕入金額 * 消費税率 / (100 + 消費税率)】の集計
			    xMstDenpyoTax_InKingaku = xMstDenpyoTax_InKingaku + afCalcTax_In(xMstShiireKingaku(xIdx2), xstrTaxRate, xMstTaxHasuuKeta, xMstTaxHasuuKbn)
			    xMstTenpoTax_InKingaku = xMstTenpoTax_InKingaku + afCalcTax_In(xMstTenpoShiireKingaku(xIdx2), xstrTaxRate, xMstTaxHasuuKeta, xMstTaxHasuuKbn)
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
        Call csMonitorLog("meisai_ajax_search.asp", "afMstTanakaHanei3")
        
		If xMstTankaHaneiKbn = 1 Then
			'ﾏｽﾀ単価反映区分=1の場合のみ更新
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
                    Call xParameterList.AddMoney(xMstShiireTanka(xIdx2))		'仕入単価…Money
                    Call xParameterList.AddMoney(xMstShiireKingaku(xIdx2))		'仕入金額…Money
                    Call xParameterList.AddMoney(xMstTenpoShiireTanka(xIdx2))	'店舗仕入単価…Money
                    Call xParameterList.AddMoney(xMstTenpoShiireKingaku(xIdx2))	'店舗仕入金額…Money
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
                    Call csSQLMonitorLog("meisai_ajax_search.asp", "afMstTanakaHanei3", xSql, xParameterList)
                    
                    'UPDATE実行
                    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xUpdInsCnt, "afMstTanakaHanei(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
                    Select Case xResultCode
                    Case SQL_SUCCESS
                    Case Else
                        'SQL_NG
                        apintResult = P_CON_MEISAI_RESULT_ERROR
                        objConn.RollbackTrans           'ロールバック
    	                Set xParameterList = Nothing
                        Exit Function
                    End Select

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
            Call xParameterList.AddMoney(xMstDenpyoGokeiKingaku)		'伝票合計金額…Money
            Call xParameterList.AddMoney(xMstDenpyoTaxTaishoKingaku)	'伝票外税対象金額…Money
            Call xParameterList.AddMoney(xMstDenpyoTaxKingaku)	        '伝票外税消費税金額…Money
            Call xParameterList.AddMoney(xMstTenpoGokeiKingaku)		    '店舗伝票合計金額…Money
            Call xParameterList.AddMoney(xMstTenpoTaxTaishoKingaku)	    '店舗伝票外税対象金額…Money
            Call xParameterList.AddMoney(xMstTenpoTaxKingaku)	        '店舗伝票外税消費税金額…Money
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
            xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xUpdInsCnt, "afMstTanakaHanei(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
            Select Case xResultCode
            Case SQL_SUCCESS
            Case Else
                'SQL_NG
                apintResult = P_CON_MEISAI_RESULT_ERROR
                objConn.RollbackTrans           'ロールバック
                Set xParameterList = Nothing
                Exit Function
            End Select

            xParameterList.Clear()

			'SQL文（S_入出荷予定伝票ｻﾌﾞHF更新）
            xSql = ""
            xSql = xSql & "UPDATE S_入出荷予定伝票ｻﾌﾞHF "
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
            xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xUpdInsCnt, "afMstTanakaHanei(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
            Select Case xResultCode
            Case SQL_SUCCESS
            Case Else
                'SQL_NG
                apintResult = P_CON_MEISAI_RESULT_ERROR
                objConn.RollbackTrans           'ロールバック
                Set xParameterList = Nothing
                Exit Function
            End Select

            xParameterList.Clear()

        End If
        
        Call csMonitorLog("meisai_ajax_search.asp", "afMstTanakaHanei4")

		For xIdx2=0 To UBound(xMstGyoNo)
			'SQL文（S_売上伝票MF新規作成）
	        xSql = ""
	        xSql = xSql & "INSERT INTO S_売上伝票MF "
	        xSql = xSql & "     (企業CD "	
	        xSql = xSql & "     ,企業伝票番号 "	
	        xSql = xSql & "     ,行番号 "	
	        xSql = xSql & "     ,企業食材CD "	
	        xSql = xSql & "     ,業者食材CD "	
	        xSql = xSql & "     ,発注数量 "	
	        xSql = xSql & "     ,出荷数量 "	
	        xSql = xSql & "     ,売上数量 "	
	        xSql = xSql & "     ,店舗売上単価 "	
	        xSql = xSql & "     ,店舗売上金額 "	
	        xSql = xSql & "     ,売上単価 "	
	        xSql = xSql & "     ,売上金額 "	
	        xSql = xSql & "     ,摘要CD "	
	        xSql = xSql & "     ,摘要文言 "	
	        xSql = xSql & "     ,ﾕｰｻﾞID "	
	        xSql = xSql & "     ,更新日付) "	
	        xSql = xSql & "SELECT "	
	        xSql = xSql & "      S_入出荷予定伝票MF.企業CD "	
	        xSql = xSql & "     ,S_入出荷予定伝票MF.企業伝票番号 "	
	        xSql = xSql & "     ,S_入出荷予定伝票MF.行番号 "	
	        xSql = xSql & "     ,S_入出荷予定伝票MF.企業食材CD "	
	        xSql = xSql & "     ,S_入出荷予定伝票MF.業者食材CD "	
	        xSql = xSql & "     ,S_入出荷予定伝票MF.発注数量 "	
	        xSql = xSql & "     ,S_入出荷予定伝票MF.出荷数量 "	
	        xSql = xSql & "     ,S_入出荷予定伝票MF.仕入数量 "	
	        xSql = xSql & "     ,? "
	        xSql = xSql & "     ,? "
	        xSql = xSql & "     ,? "
	        xSql = xSql & "     ,? "
            Call xParameterList.AddMoney(xMstTenpoShiireTanka(xIdx2))		'店舗仕入単価…Money
            Call xParameterList.AddMoney(xMstTenpoShiireKingaku(xIdx2))	    '店舗仕入金額…Money
            Call xParameterList.AddMoney(xMstShiireTanka(xIdx2))	        '仕入単価…Money
            Call xParameterList.AddMoney(xMstShiireKingaku(xIdx2))		    '仕入金額…Money
	        xSql = xSql & "     ,S_入出荷予定伝票MF.摘要CD "	
	        xSql = xSql & "     ,S_入出荷予定伝票MF.摘要文言 "	
	        xSql = xSql & "     ,? "	
	        xSql = xSql & "     ,? "	
            Call xParameterList.AddVarchar(apstrLogonUserId, 8)		    'ﾕｰｻﾞID…Varchar(8)
            Call xParameterList.AddVarchar(apstrSysDate, 19)	        '更新日付…Varchar(19)
	        xSql = xSql & "FROM S_入出荷予定伝票MF WITH(NOLOCK) "	
	        xSql = xSql & "WHERE S_入出荷予定伝票MF.企業CD = ? "	
	        xSql = xSql & "  AND S_入出荷予定伝票MF.企業伝票番号 = ? "	
	        xSql = xSql & "  AND S_入出荷予定伝票MF.行番号 = ? "	
            Call xParameterList.AddNumeric(xMstKigyoCD, 8, 0)		'企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(xMstDenpyoNo, 8, 0)		'企業伝票番号:Numeric(8, 0)
            Call xParameterList.AddNumeric(xMstGyoNo(xIdx2), 2, 0)	'行番号:Numeric(8, 0)

            '操作ログ
            Call csPutActionLog_Param("action_asp", "登録", xSql, xParameterList, apstrLogName, "S", aplngLogonShiiresakiCd)
            Call csSQLMonitorLog("meisai_ajax_search.asp", "afMstTanakaHanei6", xSql, xParameterList)
            
            'INSERT実行
            xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xUpdInsCnt, "afMstTanakaHanei(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
            Select Case xResultCode
            Case SQL_SUCCESS
            Case Else
                'SQL_NG
                apintResult = P_CON_MEISAI_RESULT_ERROR
                objConn.RollbackTrans           'ロールバック
                Set xParameterList = Nothing
                Exit Function
            End Select

            xParameterList.Clear()

		Next
		
		Call csMonitorLog("meisai_ajax_search.asp", "afMstTanakaHanei5")
		'SQL文（S_売上伝票HF新規作成）
        xSql = ""
        xSql = xSql & "INSERT INTO S_売上伝票HF "
        xSql = xSql & "     (企業CD "	
        xSql = xSql & "     ,企業伝票番号 "	
        xSql = xSql & "     ,元企業伝票番号 "	
        xSql = xSql & "     ,仕入先企業伝票番号 "	
        xSql = xSql & "     ,店舗CD "	
        xSql = xSql & "     ,部門CD "	
        xSql = xSql & "     ,仕入先CD "	
        xSql = xSql & "     ,仕入先営業所CD "	
        xSql = xSql & "     ,科目CD "	
        xSql = xSql & "     ,発注日 "	
        xSql = xSql & "     ,出荷日 "	
        xSql = xSql & "     ,売上日 "	
        xSql = xSql & "     ,検品区分 "	
        xSql = xSql & "     ,伝票区分 "	
        xSql = xSql & "     ,支払区分 "	
        xSql = xSql & "     ,店舗伝票合計金額 "	
        xSql = xSql & "     ,店舗伝票外税対象金額 "	
        xSql = xSql & "     ,店舗伝票外税消費税金額 "	
        xSql = xSql & "     ,伝票合計金額 "	
        xSql = xSql & "     ,伝票外税対象金額 "	
        xSql = xSql & "     ,伝票外税消費税金額 "	
        xSql = xSql & "     ,更新ﾌﾗｸﾞ "	
        xSql = xSql & "     ,確定日時 "	
        xSql = xSql & "     ,伝票発行区分 "	
        xSql = xSql & "     ,備考 "	
        xSql = xSql & "     ,摘要設定 "	
        xSql = xSql & "     ,ﾕｰｻﾞID "	
        xSql = xSql & "     ,更新日付) "	
        xSql = xSql & "SELECT "	
	    xSql = xSql & "      S_入出荷予定伝票HF.企業CD "	
	    xSql = xSql & "     ,S_入出荷予定伝票HF.企業伝票番号 "	
	    xSql = xSql & "     ,S_入出荷予定伝票HF.元企業伝票番号 "	
	    xSql = xSql & "     ,S_入出荷予定伝票HF.仕入先伝票番号 "	
	    xSql = xSql & "     ,S_入出荷予定伝票HF.店舗CD "	
	    xSql = xSql & "     ,S_入出荷予定伝票HF.部門CD "	
	    xSql = xSql & "     ,S_入出荷予定伝票HF.仕入先CD "	
	    xSql = xSql & "     ,S_入出荷予定伝票HF.仕入先営業所CD "	
	    xSql = xSql & "     ,S_入出荷予定伝票HF.科目CD "	
	    xSql = xSql & "     ,S_入出荷予定伝票HF.発注日 "	
	    xSql = xSql & "     ,S_入出荷予定伝票HF.仕入日 "	
	    xSql = xSql & "     ,S_入出荷予定伝票HF.精算仕入日 "	
	    xSql = xSql & "     ,S_入出荷予定伝票HF.検品区分 "	
	    xSql = xSql & "     ,S_入出荷予定伝票HF.伝票区分 "	
	    xSql = xSql & "     ,S_入出荷予定伝票HF.支払区分 "	
	    xSql = xSql & "     ,? "	
	    xSql = xSql & "     ,? "	
	    xSql = xSql & "     ,? "	
	    xSql = xSql & "     ,? "	
	    xSql = xSql & "     ,? "	
	    xSql = xSql & "     ,? "	
        Call xParameterList.AddMoney(xMstTenpoGokeiKingaku)		    '店舗伝票合計金額…Money
        Call xParameterList.AddMoney(xMstTenpoTaxTaishoKingaku)		'店舗伝票外税対象金額…Money
        Call xParameterList.AddMoney(xMstTenpoTaxKingaku)		    '店舗伝票外税消費税金額…Money
        Call xParameterList.AddMoney(xMstDenpyoGokeiKingaku)		'伝票合計金額…Money
        Call xParameterList.AddMoney(xMstDenpyoTaxTaishoKingaku)	'伝票外税対象金額…Money
        Call xParameterList.AddMoney(xMstDenpyoTaxKingaku)		    '伝票外税消費税金額…Money
	    xSql = xSql & "     ,S_入出荷予定伝票HF.更新ﾌﾗｸﾞ "	
	    xSql = xSql & "     ,? "
        Call xParameterList.AddVarchar(apstrSysDate, 19)	            '更新日付…Varchar(19)
	    xSql = xSql & "     ,CASE WHEN S_入出荷予定伝票HF.更新ﾌﾗｸﾞ = 9 "	
	    xSql = xSql & "         THEN 1 "
	    xSql = xSql & "         ELSE S_入出荷予定伝票HF.伝票発行区分 "
	    xSql = xSql & "         END "
	    xSql = xSql & "     ,'' "	
	    xSql = xSql & "     ,ISNULL(S_入出荷予定伝票HF.摘要設定, 0) "	
	    xSql = xSql & "     ,? "
	    xSql = xSql & "     ,? "
        Call xParameterList.AddVarchar(apstrLogonUserId, 8)		    'ﾕｰｻﾞID…Varchar(8)
        Call xParameterList.AddVarchar(apstrSysDate, 19)	        '更新日付…Varchar(19)
        xSql = xSql & "FROM S_入出荷予定伝票HF WITH(NOLOCK) "	
        xSql = xSql & "WHERE S_入出荷予定伝票HF.企業CD = ? "	
        xSql = xSql & "  AND S_入出荷予定伝票HF.企業伝票番号 = ? "	
        Call xParameterList.AddNumeric(xMstKigyoCD, 8, 0)		'企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xMstDenpyoNo, 8, 0)		'企業伝票番号:Numeric(8, 0)

        '操作ログ
        Call csPutActionLog_Param("action_asp", "登録", xSql, xParameterList, apstrLogName, "S", aplngLogonShiiresakiCd)
        Call csSQLMonitorLog("meisai_ajax_search.asp", "afMstTanakaHanei7", xSql, xParameterList)
        'INSERT実行
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xUpdInsCnt, "afMstTanakaHanei(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case Else
            'SQL_NG
            apintResult = P_CON_MEISAI_RESULT_ERROR
            objConn.RollbackTrans           'ロールバック
            Set xParameterList = Nothing
            Exit Function
        End Select

        xParameterList.Clear()
        Call csMonitorLog("meisai_ajax_search.asp", "afMstTanakaHanei6")
		'SQL文（S_売上伝票ｻﾌﾞHF新規作成）
        xSql = ""
        xSql = xSql & "INSERT INTO S_売上伝票ｻﾌﾞHF "
        xSql = xSql & "     (企業CD "	
        xSql = xSql & "     ,企業伝票番号 "	
        xSql = xSql & "     ,配送ﾊﾟﾀｰﾝCD "	
        xSql = xSql & "     ,消費税率 "	
        xSql = xSql & "     ,ﾋﾟｯｷﾝｸﾞ日 "	
        xSql = xSql & "     ,伝票内税消費税金額 "	
        xSql = xSql & "     ,店舗伝票内税消費税金額 "	
        xSql = xSql & "     ,ﾕｰｻﾞID "	
        xSql = xSql & "     ,更新日付) "	
        xSql = xSql & "SELECT "	
	    xSql = xSql & "      S_入出荷予定伝票ｻﾌﾞHF.企業CD "	
	    xSql = xSql & "     ,S_入出荷予定伝票ｻﾌﾞHF.企業伝票番号 "	
	    xSql = xSql & "     ,S_入出荷予定伝票ｻﾌﾞHF.配送ﾊﾟﾀｰﾝCD "	
	    xSql = xSql & "     ,S_入出荷予定伝票ｻﾌﾞHF.消費税率 "	
	    xSql = xSql & "     ,S_入出荷予定伝票ｻﾌﾞHF.ﾋﾟｯｷﾝｸﾞ日 "	
	    xSql = xSql & "     ,? "
	    xSql = xSql & "     ,? "
	    xSql = xSql & "     ,? "
	    xSql = xSql & "     ,? "
        Call xParameterList.AddMoney(xMstDenpyoTax_InKingaku)	    '伝票内税消費税金額…Money
        Call xParameterList.AddMoney(xMstTenpoTax_InKingaku)	    '店舗伝票内税消費税金額…Money
        Call xParameterList.AddVarchar(apstrLogonUserId, 8)		    'ﾕｰｻﾞID…Varchar(8)
        Call xParameterList.AddVarchar(apstrSysDate, 19)	        '更新日付…Varchar(19)
        xSql = xSql & "FROM S_入出荷予定伝票ｻﾌﾞHF WITH(NOLOCK) "	
        xSql = xSql & "WHERE S_入出荷予定伝票ｻﾌﾞHF.企業CD = ? "	
        xSql = xSql & "  AND S_入出荷予定伝票ｻﾌﾞHF.企業伝票番号 = ? "	
        Call xParameterList.AddNumeric(xMstKigyoCD, 8, 0)		'企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xMstDenpyoNo, 8, 0)		'企業伝票番号:Numeric(8, 0)

        '操作ログ
        Call csPutActionLog_Param("action_asp", "登録", xSql, xParameterList, apstrLogName, "S", aplngLogonShiiresakiCd)
        Call csSQLMonitorLog("meisai_ajax_search.asp", "afMstTanakaHanei8", xSql, xParameterList)
        'INSERT実行
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xUpdInsCnt, "afMstTanakaHanei(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case Else
            'SQL_NG
            apintResult = P_CON_MEISAI_RESULT_ERROR
            objConn.RollbackTrans           'ロールバック
            Set xParameterList = Nothing
            Exit Function
        End Select

        xParameterList.Clear()

		xIdx = xIdx +1
	Loop
    
	'SQL文（WG_卸在庫引当食材）
    Call csMonitorLog("meisai_ajax_search.asp", "afMstTanakaHanei7")
	xSql = ""
	xSql = xSql & "INSERT INTO WG_卸在庫引当食材 "
	xSql = xSql & "     (SESSIONID "	
	xSql = xSql & "     ,作成日時 "	
	xSql = xSql & "     ,仕入先CD "	
	xSql = xSql & "     ,業者食材CD "	
	xSql = xSql & "     ,賞味期限 "	
	xSql = xSql & "     ,ロット番号 "	
	xSql = xSql & "     ,営業所CD "	
	xSql = xSql & "     ,企業CD "	
	xSql = xSql & "     ,店舗CD "	
	xSql = xSql & "     ,データ種別 "	
	xSql = xSql & "     ,データ区分 "	
	xSql = xSql & "     ,数量 "	
	xSql = xSql & "     ,企業伝票番号 "	
	xSql = xSql & "     ,行番号 "
	xSql = xSql & "     ,年月日 "
	xSql = xSql & "     ,在庫管理区分1 "
	xSql = xSql & "     ,在庫管理区分2 "
	xSql = xSql & "     ,在庫管理単位 "
	xSql = xSql & "     ,出荷可能期限 "
	xSql = xSql & "     ,ﾕｰｻﾞID) "	
	xSql = xSql & "SELECT "	
	xSql = xSql & "      ? "
	xSql = xSql & "     ,? "
    Call xParameterList.AddVarchar(apstrSessionID, 20)	        'SessionID…Varchar(20)
    Call xParameterList.AddVarchar(apstrSysDate, 19)	        '更新日付…Varchar(19)
	xSql = xSql & "     ,S_入出荷予定伝票HF.仕入先CD "
	xSql = xSql & "     ,S_入出荷予定伝票MF.業者食材CD "
	xSql = xSql & "     ,'' AS 賞味期限 "
	xSql = xSql & "     ,'' AS ロット番号 "
	xSql = xSql & "     ,S_入出荷予定伝票HF.仕入先営業所CD "
	xSql = xSql & "     ,S_入出荷予定伝票HF.企業CD "
	xSql = xSql & "     ,S_入出荷予定伝票HF.店舗CD "
	xSql = xSql & "     ,CASE WHEN S_入出荷予定伝票MF.出荷数量 >= 0 "
	xSql = xSql & "         THEN 'S' "
	xSql = xSql & "         ELSE 'N' "
	xSql = xSql & "         END AS データ種別 "
	xSql = xSql & "     ,CASE WHEN S_入出荷予定伝票MF.出荷数量 >= 0 "
	xSql = xSql & "         THEN 0 "
	xSql = xSql & "         ELSE 2 "
	xSql = xSql & "         END AS データ区分 "
	xSql = xSql & "     ,ABS(CASE WHEN M_食材在庫情報_卸.在庫管理単位 = 0 "
	xSql = xSql & "         THEN S_入出荷予定伝票MF.出荷数量 / M_業者企業食材.発注入数 "
	xSql = xSql & "         ELSE S_入出荷予定伝票MF.出荷数量 "
	xSql = xSql & "         END) AS 数量 "
	xSql = xSql & "     ,S_入出荷予定伝票HF.企業伝票番号 "
	xSql = xSql & "     ,S_入出荷予定伝票MF.行番号 "
	xSql = xSql & "     ,S_入出荷予定伝票HF.仕入日 "
	xSql = xSql & "     ,M_食材在庫情報_卸.在庫管理区分1 "
	xSql = xSql & "     ,M_食材在庫情報_卸.在庫管理区分2 "
	xSql = xSql & "     ,M_食材在庫情報_卸.在庫管理単位 "
	xSql = xSql & "     ,M_食材在庫情報_卸.出荷可能期限 "
	xSql = xSql & "     ,? "
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)		    'ﾕｰｻﾞID…Varchar(8)
	xSql = xSql & "FROM "	
	xSql = xSql & "  WJ_未出荷一覧 WITH(NOLOCK) "	
	xSql = xSql & " INNER JOIN S_入出荷予定伝票HF WITH(NOLOCK) "	
	xSql = xSql & "    ON WJ_未出荷一覧.企業CD = S_入出荷予定伝票HF.企業CD "	
	xSql = xSql & "   AND WJ_未出荷一覧.伝票番号 = S_入出荷予定伝票HF.企業伝票番号 "	
	xSql = xSql & " INNER JOIN S_入出荷予定伝票MF WITH(NOLOCK) "	
	xSql = xSql & "   ON S_入出荷予定伝票MF.企業CD = WJ_未出荷一覧.企業CD "	
	xSql = xSql & "   AND S_入出荷予定伝票MF.企業伝票番号 = WJ_未出荷一覧.伝票番号 "	
	xSql = xSql & "  LEFT JOIN ( "	
	xSql = xSql & "       SELECT "	
	xSql = xSql & "             企業CD "
	xSql = xSql & "            ,仕入先CD "
	xSql = xSql & "            ,MAX(買掛締年月日) AS 最大買掛締年月日 "
	xSql = xSql & "         FROM VJ_買掛締 WITH(NOLOCK) "
    xSql = xSql & "        WHERE 仕入先CD = ? "
	xSql = xSql & "        GROUP BY 企業CD, 仕入先CD "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)    '仕入先CD:Numeric(8, 0)
	xSql = xSql & "     ) AS 買掛締F "
	xSql = xSql & "    ON S_入出荷予定伝票HF.企業CD = 買掛締F.企業CD "
	xSql = xSql & "   AND S_入出荷予定伝票HF.仕入先CD = 買掛締F.仕入先CD "
	xSql = xSql & " INNER JOIN M_食材在庫情報_卸 WITH(NOLOCK) "	
	xSql = xSql & "    ON M_食材在庫情報_卸.業者CD = S_入出荷予定伝票HF.仕入先CD "	
	xSql = xSql & "   AND M_食材在庫情報_卸.企業CD = S_入出荷予定伝票HF.企業CD "
	xSql = xSql & "   AND M_食材在庫情報_卸.業者食材CD = S_入出荷予定伝票MF.業者食材CD "
	xSql = xSql & " INNER JOIN M_業者企業食材 WITH(NOLOCK) "	
	xSql = xSql & "   ON M_業者企業食材.業者CD = S_入出荷予定伝票HF.仕入先CD "
	xSql = xSql & "  AND M_業者企業食材.企業CD = S_入出荷予定伝票HF.企業CD "
	xSql = xSql & "  AND M_業者企業食材.業者食材CD = S_入出荷予定伝票MF.業者食材CD "
	xSql = xSql & "WHERE WJ_未出荷一覧.出荷確定ﾌﾗｸﾞ = 1 "
	xSql = xSql & "  AND WJ_未出荷一覧.SESSIONID = ? "
	xSql = xSql & "  AND WJ_未出荷一覧.作成日時 = ? "
    Call xParameterList.AddVarchar(apstrSessionID, 20)	            'SessionID…Varchar(20)
    Call xParameterList.AddVarchar(apstrSysDate, 19)	            '更新日付…Varchar(19)
	xSql = xSql & "  AND (買掛締F.最大買掛締年月日 < S_入出荷予定伝票HF.精算仕入日 OR 買掛締F.最大買掛締年月日 IS NULL) "	
	xSql = xSql & "  AND S_入出荷予定伝票HF.出荷確定ﾌﾗｸﾞ = 0 "	
	xSql = xSql & "  AND (M_食材在庫情報_卸.業者食材CD IS NOT NULL OR M_食材在庫情報_卸.業者食材CD = '') "	
	xSql = xSql & "  AND M_食材在庫情報_卸.在庫管理区分1 > 0 "	
 
    Call csSQLMonitorLog("meisai_ajax_search.asp", "afMstTanakaHanei9", xSql, xParameterList)
    'INSERT実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xUpdInsCnt, "afMstTanakaHanei(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        apintResult = P_CON_MEISAI_RESULT_ERROR
        objConn.RollbackTrans           'ロールバック
    	Set xParameterList = Nothing
        Exit Function
    End Select

    xParameterList.Clear()
	
	'SQL文（S_売上伝票HF更新）
    Call csMonitorLog("meisai_ajax_search.asp", "afMstTanakaHanei8")
	xSql = ""
	xSql = xSql & "UPDATE S_入出荷予定伝票HF "
	xSql = xSql & "SET 出荷確定ﾌﾗｸﾞ = WJ_未出荷一覧.出荷確定ﾌﾗｸﾞ "	
	xSql = xSql & "   ,ﾕｰｻﾞID = ? "
	xSql = xSql & "   ,更新日付 = ? "
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)		    'ﾕｰｻﾞID…Varchar(8)
    Call xParameterList.AddVarchar(apstrSysDate, 19)	            '更新日付…Varchar(19)
	xSql = xSql & "FROM "	
	xSql = xSql & "  WJ_未出荷一覧 WITH(NOLOCK) "	
	xSql = xSql & " INNER JOIN S_入出荷予定伝票HF WITH(NOLOCK) "	
	xSql = xSql & "    ON WJ_未出荷一覧.企業CD = S_入出荷予定伝票HF.企業CD "	
	xSql = xSql & "   AND WJ_未出荷一覧.伝票番号 = S_入出荷予定伝票HF.企業伝票番号 "	
	xSql = xSql & " LEFT JOIN ( "	
	xSql = xSql & "      SELECT "	
	xSql = xSql & "            企業CD "
	xSql = xSql & "           ,仕入先CD "
	xSql = xSql & "           ,MAX(買掛締年月日) AS 最大買掛締年月日 "
	xSql = xSql & "        FROM VJ_買掛締 WITH(NOLOCK) "
    xSql = xSql & "       WHERE 仕入先CD = ? "
	xSql = xSql & "       GROUP BY 企業CD, 仕入先CD "
     Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)    '仕入先CD:Numeric(8, 0)
	xSql = xSql & "    ) AS 買掛締F "
	xSql = xSql & "   ON S_入出荷予定伝票HF.企業CD = 買掛締F.企業CD "
	xSql = xSql & "  AND S_入出荷予定伝票HF.仕入先CD = 買掛締F.仕入先CD "
	xSql = xSql & "WHERE WJ_未出荷一覧.出荷確定ﾌﾗｸﾞ = 1 "
	xSql = xSql & "  AND WJ_未出荷一覧.SESSIONID = ? "
	xSql = xSql & "  AND WJ_未出荷一覧.作成日時 = ? "
    Call xParameterList.AddVarchar(apstrSessionID, 20)	            'SessionID…Varchar(20)
    Call xParameterList.AddVarchar(apstrSysDate, 19)	            '更新日付…Varchar(19)
	xSql = xSql & "  AND (買掛締F.最大買掛締年月日 < S_入出荷予定伝票HF.精算仕入日 OR 買掛締F.最大買掛締年月日 IS NULL) "	
	xSql = xSql & "  AND S_入出荷予定伝票HF.出荷確定ﾌﾗｸﾞ = 0 "	

    '操作ログ
	Call csPutActionLog_Param("action_asp", "更新", xSql, xParameterList, apstrLogName, "S", aplngLogonShiiresakiCd)
    Call csSQLMonitorLog("meisai_ajax_search.asp", "afMstTanakaHanei10", xSql, xParameterList)
    'UPDATE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xUpdInsCnt, "afMstTanakaHanei(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        apintResult = P_CON_MEISAI_RESULT_ERROR
        objConn.RollbackTrans           'ロールバック
    	Set xParameterList = Nothing
        Exit Function
    End Select

	'■■■PG_在庫引当 プロシージャ起動
    '操作ログ
	Call csPutActionLog("action_asp", "EXE実行開始", "PG_在庫引当", apstrLogName, "S", aplngLogonShiiresakiCd)
    Call csMonitorLog("meisai_ajax_search.asp", "afMstTanakaHanei9")
    
	'ｵﾌﾞｼﾞｪｸﾄ生成
	Set apobjCommand = Server.CreateObject ("ADODB.Command")

	'出荷データより在庫引当を行う
	With apobjCommand
		'ｺﾈｸﾄ
		Set .ActiveConnection = objConn
		'TimeOut時間の設定
		.CommandTimeout = SQL_TIMEOUT
		'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
		.CommandType = 4
		'ｽﾄｱﾄﾞ名設定	
		.CommandText = "PG_在庫引当"
		'ﾊﾟﾗﾒｰﾀ設定
		.Parameters.Append .CreateParameter("errcd", 20, 4) '戻り値
		.Parameters.Append .CreateParameter("SessionID", 200, 1, 20, apstrSessionID)
		.Parameters.Append .CreateParameter("CreateDate", 200, 1, 23, apstrSysDate)
		
		'実行
		.Execute
	End With

	If Err.number<>0 Then
		objConn.RollbackTrans
		'DBエラー発生時
		apintResult = P_CON_MEISAI_RESULT_ERROR
		call csOutputLogTxt(err.number, "PG_在庫引当(meisai_ajax_search.asp):" & err.Description, "Error",SESSION("PROCID"))
		Set apobjCommand = Nothing
    	Set xParameterList = Nothing
		Exit Function
	End If
	
	'ｵﾌﾞｼﾞｪｸﾄ解放
	Set apobjCommand = Nothing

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
'*  更新履歴    : Rev 14.2.12  新規作成 by 内田
'*              : Rev.17.5.16  No.17_014 タイムアウト・内部エラー改善  by 西野
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
    Dim xResultCode

	afSearchDenpyoSQL = false
    Call csMonitorLog("meisai_ajax_search.asp", "afSearchDenpyoSQL1")
	Set xParameterList = New ParameterList
	
	'SQL文
	xSql = "SELECT TOP 1 S_入出荷予定伝票HF.* "
	xSql = xSql & "FROM S_入出荷予定伝票HF WITH(NOLOCK) "
	xSql = xSql & "WHERE 企業CD = ? "
	xSql = xSql & "  AND 企業伝票番号 = ? "
	xSql = xSql & "  AND 仕入先CD = ? "
    Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		    '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xlngDenpyoNo_From, 8, 0)		'伝票番号:Numeric(8, 0)
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
	xSql = xSql & "  AND (    S_入出荷予定伝票HF.仕入先営業所CD = ? "
	xSql = xSql & "        OR (    S_入出荷予定伝票HF.仕入先営業所CD <> ? "
    Call xParameterList.AddNumeric(aplngEigyoshoCd, 8, 0)	'営業所CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(aplngEigyoshoCd, 8, 0)	'営業所CD:Numeric(8, 0)
    If 	aplngEigyoshoCd <> 0 Then
        '◆ログイン営業所が設定されている場合（ログイン営業所<>0)
        xSql = xSql & "             AND EXISTS ( "
        xSql = xSql & "                 SELECT 'X' "
        xSql = xSql & "                 FROM M_仕入先営業所設定 WITH(NOLOCK) "
        xSql = xSql & "                 WHERE M_仕入先営業所設定.企業CD = S_入出荷予定伝票HF.企業CD "
        xSql = xSql & "                   AND M_仕入先営業所設定.仕入先CD = S_入出荷予定伝票HF.仕入先CD "
        xSql = xSql & "                   AND M_仕入先営業所設定.店舗CD = S_入出荷予定伝票HF.店舗CD "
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
	    xSql = xSql & "                 FROM M_仕入先営業所設定 WITH(NOLOCK) "
	    xSql = xSql & "                 WHERE M_仕入先営業所設定.企業CD = S_入出荷予定伝票HF.企業CD "
	    xSql = xSql & "                   AND M_仕入先営業所設定.仕入先CD = S_入出荷予定伝票HF.仕入先CD "
	    xSql = xSql & "                   AND M_仕入先営業所設定.店舗CD = S_入出荷予定伝票HF.店舗CD "
	    xSql = xSql & "                   AND M_仕入先営業所設定.仕入先CD = ? "
	    xSql = xSql & "                 ) "
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
        Call csMonitorLog("meisai_ajax_search.asp", "afSearchDenpyoSQL3")
    End If
	xSql = xSql & "                 ) "
	xSql = xSql & "             ) "
	
	Call csSQLMonitorLog("meisai_ajax_search.asp", "afSearchDenpyoSQL", xSql, xParameterList)
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afSearchDenpyoSQL(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        afSearchDenpyoSQL = true
    Case SQL_DATA_NONE
        apintResult = P_CON_MEISAI_RESULT_DATA_NONE
    Case Else
        apintResult = P_CON_MEISAI_RESULT_ERROR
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
'*  更新履歴        : Rev 14.2.12  新規作成 by 内田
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
'*  更新履歴        : Rev 14.2.12  新規作成 by 内田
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
'*  更新履歴        : Rev 14.2.12  新規作成 by 内田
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

%>
