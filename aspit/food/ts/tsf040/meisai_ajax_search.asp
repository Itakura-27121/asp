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
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bumon/BumonSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki_haisou_pattern/ShiiresakiHaisouPatternSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql_shokuzai.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/maintenance_vbs.asp"-->

<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tsf040/const.asp"-->
<!--#INCLUDE FILE="../tsf040/default_vbs.asp"-->
<!--#INCLUDE FILE="../tsf040/meisai_vbs.asp"-->
<!--#INCLUDE FILE="../tsf040/meisai_ajax_search_html.asp"-->
<!--#INCLUDE FILE="../tsf040/meisai_ajax_search_html_tablet.asp"-->
<!--#INCLUDE FILE="../tsf040/meisai_ajax_search_html_smartphone.asp"-->
<%

'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理(初期画面、複写画面共通)
'*  備考        : 
'*  更新履歴    : Rev.13.12.17 新規作成 by 内田
'*              : Rev.14.10.20 検索SQL高速化 by 鈴木
'*              : Rev 14.10.22 MonitorLog出力 by 西野
'*              : Rev 15.10.14 No.15_055 伝票制御の区分追加 by 末永
'*              : Rev 16.5.19  No.16_007 ホンダ開発(#208) by 藤本
'*              : Rev 16.8.23  No.16_034 レスポンス改善対応 by 森川
'************************************************************************
	'■変数宣言
	Dim xintShiireDate_Kikan    '仕入日検索期間(1:単日指定 2:範囲指定)
	Dim xstrShiireDate_From     '仕入日(From)
	Dim xstrShiireDate_To       '仕入日(To)
	Dim xlngKigyo               '企業CD
	Dim xstrKigyoNm             '企業名称
	Dim xintTenpoIdx            '店舗CD(検索条件で選択した表示順)
    Dim xstrTenpoNm             '店舗名称
	Dim xintBumon				'部門CD
	Dim xstrBumonNm				'部門名称
    Dim xlngShiiresaki          '仕入先CD
    Dim xstrShiiresakiNm        '仕入先名称
	Dim xintHaiso				'配送パターンCD
	Dim xstrHaisoNm			    '配送パターン名称
	Dim xintKingaku				'金額表示区分
	Dim xintDenpyoFlg		    '伝票番号検索指定
	Dim xlngDenpyoNo_From		'伝票番号(FROM)
	Dim xlngDenpyoNo_To		    '伝票番号(TO)
	Dim xstrDenpyoNo		    '伝票番号(複数指定)
    Dim xintSoftoMeritUseFlg    'ソフトメリット対応ﾌﾗｸﾞ(発注書兼納品書番号の表示ﾌﾗｸﾞ)
	Dim xintHacchushoKenNohinshoNoKubun		'発注書兼納品書番号検索指定
	Dim xlngHacchushoKenNohinshoNo_From		'発注書兼納品書番号(FROM)
	Dim xstrHacchushoKenNohinshoNo		    '発注書兼納品書番号(複数指定)
	Dim xintTekiyo			    '摘要
	Dim xintBiko                '備考
    Dim xintBikoWordKubun       '備考(文言検索)区分値
	Dim xstrBikoWord            '備考(文言検索)検索文言
	Dim xintHacchu				'発注差異
	Dim xintDenpyo				'伝票起票

    Dim xstrShiireDate_Jyoken  '検索条件部の仕入日+曜日

	Dim xintKingakuFlg			'金額表示区分非表示フラグ(0:非表示 1:表示)
	Dim xintTekiyoFlg			'摘要非表示フラグ(0:非表示 1:表示)
	Dim xintBikoFlg             '備考非表示フラグ(0:非表示 1:表示)

    Dim xintShoriMode           '0:検索実行 1:伝票検索実行


	Dim xintKobetu				'表示条件1
	Dim xintJyoui				'表示条件2
	Dim xintSettei			    '配送設定
	Dim xintKensaku				'検索条件

	Dim xstrTenpoCD             '店舗CD

    Dim apstrWorkCreateDate     'ワーク作成日時
    Dim apstrServerName         'サーバー名
    Dim apintWorkCreateFlg      'ワーク作成フラグ（0:ワークテーブルを作成しない 1:ワークテーブルを作成する）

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
    
    Dim xintPageHoukou          'ページ遷移方向(0:初回 1:次ページ 2:前ページ)
    Dim apintRcdNumber          '検索開始レコード位置(初回0)
    
	Dim objBASP
	Dim xParameterList
	Dim xTemp()
	Dim xIdx

	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not cfValidateSessionConnection() Then
		Response.End()
	End If

    Call csCollectOperationLog("検索実行")
	'--------------------------------------------------
	' POSTされた値を取得
	'--------------------------------------------------
    
    Call csMonitorLog("meisai_ajax_search.asp", "START")

	Call asRequestDataSet()

	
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
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	Select Case apintResult
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE 'タイムアウト
        Response.Write("timeout")
	Case P_CON_MEISAI_RESULT_ERROR		'エラー発生
		Response.Write("err")
	Case P_CON_MEISAI_RESULT_DATA_NONE	'検索結果無し
		Response.Write("data_none")
	Case P_CON_MEISAI_RESULT_SUCCESS	'検索成功
        If xintShoriMode = 0 Then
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
	
	Call csMonitorLog("meisai_ajax_search.asp", "END" & vbCrLf)

Sub asRequestDataSet
'************************************************************************
'*	関数名		: Sub asRequestDataSet
'*	機能概要	: 変数に値をセット
'*  引数        : 無し
'*  備考        : JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
'*  更新履歴　  : Rev.13.12.17 新規作成 by 内田
'*              : Rev 16.5.19  No.16_007 ホンダ開発(#208) by 藤本
'*              : Rev 16.8.23  No.16_034 レスポンス改善対応 by 森川
'************************************************************************
	Dim xstrRequest
	
	Call csMonitorLog("meisai_ajax_search.asp", "asRequestDataSet")
	
	'----------------------------------------------
	'　セッション/システム値/初期値を取得
	'----------------------------------------------
	apstrSessionID		= Session.SessionID
    apstrServerName     = cfGetServerName()
	apintFcMode			= cfRequestToCLng("intFcMode", 0)
	aplngTenpoCd		= Trim(CStr(Session("wk_BrcCD")))
	apstrKitenDay       = cfRequestToCStr("strKitenDay")
    apintResult         = P_CON_MEISAI_RESULT_ERROR
    apstrLogName        = cfRequestToCStr("strLogName")

    xintShoriMode       = cfRequestToCLng("intShoriMode", 0)

	Set objBASP = Server.CreateObject("BASP21")
	
	If xintShoriMode = 0 Then
        '検索実行
        apintWorkCreateFlg  = cfRequestToCLng("intWorkCreateFlg", 1)
        If apintWorkCreateFlg = 0 Then
            apstrWorkCreateDate = cfRequestToCStr("strWorkCreateDate")
        Else
            apstrWorkCreateDate = cfSetDatetime()
        End If
	    apstrSysDate        = cfRequestToCStr("strSysDate")
	    xintShiireDate_Kikan    = cfRequestToCLng("intShiireDate_Kikan", 1)
	    xstrShiireDate_From = cfRequestToCStr("strShiireDate_From")
	    xstrShiireDate_To   = cfRequestToCStr("strShiireDate_To")
	    xlngKigyo           = cfRequestToCLng("lngKigyo", 0)
        If apstrWkComType = CON_TENPO Then
            '店舗ログイン時はログイン名称を設定
            xstrTenpoNm     = Trim(Session("wk_BrcName"))
        Else
            '上記以外は選択店舗CD(INDEX)を設定
    '        xintTenpoIdx    = cfRequestToCLng("intTenpo", 0)
	    End If
        xintTenpoIdx        = cfRequestToCLng("intTenpo", 0)
	    xintBumon           = cfRequestToCLng("intBumon", 0)
	    xlngShiiresaki      = cfRequestToCLng("lngShiireSaki", 0)
	    xintHaiso           = cfRequestToCLng("intHaiso", 0)
	    xintKingaku         = cfRequestToCLng("intKingaku", 0)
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
	    xintHacchu          = cfRequestToCLng("intHacchu", 0)
	    xintDenpyo          = cfRequestToCLng("intDenpyo", 0)
	    xintKingakuFlg      = cfRequestToCLng("intKingakuFlg", 0)
	    xintTekiyoFlg       = cfRequestToCLng("intTekiyoFlg", 0)
	    xintBikoFlg         = cfRequestToCLng("intBikoFlg", 0)
        xintBikoWordKubun   = cfRequestToCLng("intBikoWordKubun", 0)
        xstrBikoWord        = cfRequestToCStrWithBASP("strBikoWord", objBASP)
	    aplngDispPage		= cfRequestToCLng("lngDispPage", 0)			'-- 表示のページ数
	    aplngMeisaiDispCnt	= cfRequestToCLng("lngMeisaiDispCnt", 0)	'-- 表示件数（明細セレクト）
	    xintPageHoukou      = cfRequestToCLng("intPageHoukou", 0)		'-- ページ遷移方向
        apintRcdNumber      = cfRequestToCLng("intRcdNumber", 0)		'-- 検索開始レコード位置

        '部門名称
	    If xintBumon = 0 then
            xstrBumonNm         = "選択無し"
        Else
    	    xstrBumonNm         = cfRequestToCStrWithBASP("strBumonNm", objBASP)
        End If
        '仕入先名称
        If xlngShiiresaki = 0 Then
    	    xstrShiiresakiNm    = "選択無し"
        Else
    	    xstrShiiresakiNm    = cfRequestToCStrWithBASP("strShiireSakiNm", objBASP)
        End If
        '配送パターン名称
        If xintHaiso = -999 Then
    	    xstrHaisoNm         = "選択無し"
        Else
    	    xstrHaisoNm         = cfRequestToCStrWithBASP("strHaisoNm", objBASP)
        End If

        xstrShiireDate_Jyoken = Left(xstrShiireDate_From, 4) & "年" & Mid(xstrShiireDate_From, 6, 2) & "月" & Right(xstrShiireDate_From, 2) & "日("
        xstrShiireDate_Jyoken = xstrShiireDate_Jyoken & afSelected_YobiGet(Weekday(xstrShiireDate_From)) & ")"
        '仕入日範囲指定時は終了日も付加
        If xintShiireDate_Kikan = P_CON_KIKAN_RANGE Then
            xstrShiireDate_Jyoken = xstrShiireDate_Jyoken & "　～　"
            xstrShiireDate_Jyoken = xstrShiireDate_Jyoken & Left(xstrShiireDate_To, 4) & "年" & Mid(xstrShiireDate_To, 6, 2) & "月" & Right(xstrShiireDate_To, 2) & "日("
            xstrShiireDate_Jyoken = xstrShiireDate_Jyoken & afSelected_YobiGet(Weekday(xstrShiireDate_To)) & ")"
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

    Else
        '伝票検索実行
	    xlngKigyo           = cfRequestToCLng("lngKigyo", 0)
	    xlngDenpyoNo_From   = cfRequestToCLng("lngDenpyoNo_From", 0)
    End If
        	
	Set objBASP = Nothing

End Sub

	
Sub asMeisai_Search_ajaxMain()


    If xintShoriMode = 0 Then
        '検索実行
        '----------------------------------------------
        '　企業名の取得(ザーログイン時のみ)
        '----------------------------------------------
        If apintFcMode = G_CON_FC_MODE_SER Then
            If Not(afGetKigyoName(xlngKigyo)) Then 
                Exit Sub
            End If
        End If

        '----------------------------------------------
        '　店舗CD取得(店舗ログイン時以外)
        '----------------------------------------------				
        If apstrwkComType <> CON_TENPO Then
            If xintTenpoIdx = 0 Then
                xstrTenpoNm = "選択無し"
            Else
                If Not(afGetTenpo(aplngTenpoCd, xintTenpoIdx)) Then 
                    Exit Sub
                End If
            End If
        End If

        '----------------------------------------------
        '　表示データ取得
        '----------------------------------------------
        If apintWorkCreateFlg = 1 Then
            '伝票データをワークに登録（レスポンス対応）
            If Not afInsertWork_DenpyoHF() Then
                Exit Sub
            End If
            '表示対象データをワークに登録
            If Not afInsertWork_MeisaiSearch() Then
                Exit Sub
            End If
        End If
        
        'ワークからデータ取得
        If Not (afCreateSQL()) Then 
            Exit Sub
        End if
    Else
        '伝票検索実行
        If Not (afSearchDenpyoSQL()) Then 
            Exit Sub
        End if
    End If

	apintResult = P_CON_MEISAI_RESULT_SUCCESS
	
End Sub

Function afGetKigyoName(ByVal vlngKigyo)
'************************************************************************
'*	関数名			: Function afGetKigyoName
'*	機能概要		: 企業名の取得
'*	引数			: ByVal vlngKigyo :企業CD(IN)
'*	戻り値			: 企業名
'*	備考			:
'*  更新履歴　      : Rev.13.12.17 新規作成 by 内田
'*                  : Rev 15.10.14 No.15_055 伝票制御の区分追加 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
    Dim xResultCode

	afGetKigyoName = true
	Call csMonitorLog("meisai_ajax_search.asp", "afGetKigyoName")
	Set xParameterList = New ParameterList
	
	If vlngKigyo = 0 Then
		xstrKigyoNm = "選択無し"
'	ElseIf vlngKigyo = apstrLogonKigyoCd Then
'		xstrKigyoNm = "(自企業)"
	Else
		'SQL文
		xSql = "SELECT"
		xSql = xSql & " 企業略称"
		xSql = xSql & " FROM M_企業"
		xSql = xSql & " WHERE 企業CD = ?"
        Call xParameterList.AddNumeric(vlngKigyo, 8, 0)		    '企業CD:Numeric(8, 0)

        xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetKigyoName(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
            xstrKigyoNm = Trim(CStr(xTempTbl(0, 0)))
        Case SQL_DATA_NONE
		    apintResult = P_CON_MEISAI_RESULT_ERROR
	        afGetKigyoName = false
        Case Else
            'SQL_NG
            apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, P_CON_MEISAI_RESULT_ERROR)
            afGetKigyoName = false
        End Select

	End If
	
	Set xParameterList = Nothing
	
End Function


Function afGetTenpo(ByRef rTenpoCd, ByVal vSelectIdx)
'************************************************************************
'*  関数名      : Function afGetTenpo
'*  機能概要    : 店舗CDを取得
'*  引数        : ByRef rTenpoCd    : 選択店舗CD(OUT)
'*		        : ByVal vSelectIdx  : 選択店舗INDEX(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴　  : Rev.13.12.17 新規作成 by 内田
'*              : Rev 15.10.14 No.15_055 伝票制御の区分追加 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
    Dim xResultCode
	
	afGetTenpo = False
	Call csMonitorLog("meisai_ajax_search.asp", "afGetTenpo")
	Set xParameterList = New ParameterList
	
	xSql = "SELECT "
	xSql = xSql & "  [店舗CD]"
	xSql = xSql & " ,[店舗名称]"
	xSql = xSql & " FROM [M_店舗] WITH (NOLOCK)"	
	xSql = xSql & " WHERE EXISTS "
	xSql = xSql & "(SELECT * FROM ("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, "0", vSelectIdx, xParameterList)
	xSql = xSql & ") AS WK_店舗"
	xSql = xSql & " WHERE WK_店舗.企業CD = [M_店舗].[企業CD]"
	xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
	xSql = xSql & ")"
	
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetTenpo(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
	    rTenpoCd = xTempTbl(0, 0)
	    xstrTenpoNm = xTempTbl(1, 0)

		afGetTenpo = True
    Case SQL_DATA_NONE
		apintResult = P_CON_MEISAI_RESULT_ERROR
    Case Else
        'SQL_NG
        apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, P_CON_MEISAI_RESULT_ERROR)
    End Select
	
	Set xParameterList = Nothing
	
End Function

Function afInsertWork_DenpyoHF()
'************************************************************************
'*	関数名		: Function afInsertWork_DenpyoHF()
'*	機能概要	: ワークテーブル作成(WS_仕入伝票一覧_伝票HF)
'*  引数        : 無し
'*  備考        : レスポンス対応のため、S_仕入伝票HFのデータをあらかじめワーク登録しておく
'*  更新履歴    : Rev 16.8.23  No.16_034 レスポンス改善対応 afCreateSQLから分離して新規作成 by 森川
'************************************************************************
    Dim xSql
	Dim xParameterList
    Dim xRcdCount
    Dim xResultCode
    Dim xIdx
    Dim xTempArr

    afInsertWork_DenpyoHF = False
    Call csMonitorLog("meisai_ajax_search.asp", "afInsertWork_DenpyoHF1")

    Set xParameterList = New ParameterList
	
    '----------------------------------------------
    '　WS_仕入伝票一覧_伝票HFにデータを登録（レスポンス対応）
    '----------------------------------------------
	xSql = ""
    xSql = xSql & "INSERT INTO [WS_仕入伝票一覧_伝票HF] ( "
    xSql = xSql & "  [SESSIONID]"
    xSql = xSql & "  , [作成日時]"
    xSql = xSql & "  , [サーバー名]"
    xSql = xSql & "  , [企業CD]"
    xSql = xSql & "  , [企業伝票番号]"
    xSql = xSql & "  , [元企業伝票番号]"
    xSql = xSql & "  , [仕入先伝票番号]"
    xSql = xSql & "  , [店舗CD]"
    xSql = xSql & "  , [部門CD]"
    xSql = xSql & "  , [仕入先CD]"
    xSql = xSql & "  , [仕入先営業所CD]"
    xSql = xSql & "  , [科目CD]"
    xSql = xSql & "  , [発注日]"
    xSql = xSql & "  , [仕入日]"
    xSql = xSql & "  , [精算仕入日]"
    xSql = xSql & "  , [検品区分]"
    xSql = xSql & "  , [伝票区分]"
    xSql = xSql & "  , [支払区分]"
    xSql = xSql & "  , [店舗伝票合計金額]"
    xSql = xSql & "  , [店舗伝票外税対象金額]"
    xSql = xSql & "  , [店舗伝票外税消費税金額]"
    xSql = xSql & "  , [伝票合計金額]"
    xSql = xSql & "  , [伝票外税対象金額]"
    xSql = xSql & "  , [伝票外税消費税金額]"
    xSql = xSql & "  , [検品日時]"
    xSql = xSql & "  , [更新ﾌﾗｸﾞ]"
    xSql = xSql & "  , [伝票発行区分]"
    xSql = xSql & "  , [備考]"
    xSql = xSql & "  , [摘要設定]"
    xSql = xSql & "  , [ﾕｰｻﾞID]"
    xSql = xSql & "  , [更新日付]"
    xSql = xSql & "  , [配送ﾊﾟﾀｰﾝCD]"
    xSql = xSql & ") "

    If (apintFcMode <> G_CON_FC_MODE_SER) or _
       (apintFcMode = G_CON_FC_MODE_SER and (xlngKigyo = 0 or xlngKigyo = aplngLogonKigyoCd)) Then
        'ザーログイン時以外または、ザーログイン時で企業選択なしor自企業選択時
        xSql = xSql & " SELECT "
        xSql = xSql & "    ? "    'SESSIONID
        xSql = xSql & "  , ? "    '作成日時
        xSql = xSql & "  , ? "    'サーバー名
        Call xParameterList.AddVarchar(apstrSessionID, 20)
	    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)
	    Call xParameterList.AddVarchar(apstrServerName, 20)
        xSql = xSql & "  , [S_仕入伝票HF].[企業CD]"
        xSql = xSql & "  , [S_仕入伝票HF].[企業伝票番号]"
        xSql = xSql & "  , [S_仕入伝票HF].[元企業伝票番号]"
        xSql = xSql & "  , [S_仕入伝票HF].[仕入先伝票番号]"
        xSql = xSql & "  , [S_仕入伝票HF].[店舗CD]"
        xSql = xSql & "  , [S_仕入伝票HF].[部門CD]"
        xSql = xSql & "  , [S_仕入伝票HF].[仕入先CD]"
        xSql = xSql & "  , [S_仕入伝票HF].[仕入先営業所CD]"
        xSql = xSql & "  , [S_仕入伝票HF].[科目CD]"
        xSql = xSql & "  , [S_仕入伝票HF].[発注日]"
        xSql = xSql & "  , [S_仕入伝票HF].[仕入日]"
        xSql = xSql & "  , [S_仕入伝票HF].[精算仕入日]"
        xSql = xSql & "  , [S_仕入伝票HF].[検品区分]"
        xSql = xSql & "  , [S_仕入伝票HF].[伝票区分]"
        xSql = xSql & "  , [S_仕入伝票HF].[支払区分]"
        xSql = xSql & "  , [S_仕入伝票HF].[店舗伝票合計金額]"
        xSql = xSql & "  , [S_仕入伝票HF].[店舗伝票外税対象金額]"
        xSql = xSql & "  , [S_仕入伝票HF].[店舗伝票外税消費税金額]"
        xSql = xSql & "  , [S_仕入伝票HF].[伝票合計金額]"
        xSql = xSql & "  , [S_仕入伝票HF].[伝票外税対象金額]"
        xSql = xSql & "  , [S_仕入伝票HF].[伝票外税消費税金額]"
        xSql = xSql & "  , [S_仕入伝票HF].[検品日時]"
        xSql = xSql & "  , [S_仕入伝票HF].[更新ﾌﾗｸﾞ]"
        xSql = xSql & "  , [S_仕入伝票HF].[伝票発行区分]"
        xSql = xSql & "  , [S_仕入伝票HF].[備考]"
        xSql = xSql & "  , [S_仕入伝票HF].[摘要設定]"
        xSql = xSql & "  , [S_仕入伝票HF].[ﾕｰｻﾞID]"
        xSql = xSql & "  , [S_仕入伝票HF].[更新日付] "
        xSql = xSql & "  , ISNULL([S_仕入伝票ｻﾌﾞHF].[配送ﾊﾟﾀｰﾝCD], -9999) AS 配送ﾊﾟﾀｰﾝCD "
        xSql = xSql & " FROM [S_仕入伝票HF] WITH(NOLOCK)"
        xSql = xSql & " LEFT JOIN [S_仕入伝票ｻﾌﾞHF] WITH(NOLOCK)"
        xSql = xSql & "      ON [S_仕入伝票HF].[企業CD] = [S_仕入伝票ｻﾌﾞHF].[企業CD] "
        xSql = xSql & "     AND [S_仕入伝票HF].[企業伝票番号] = [S_仕入伝票ｻﾌﾞHF].[企業伝票番号] "
        xSql = xSql & " WHERE [S_仕入伝票HF].[企業CD] = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		    'ログイン企業CD:Numeric(8, 0)

        If xintShiireDate_Kikan = P_CON_KIKAN_SINGLE Then
            '単日指定
            xSql = xSql & "   AND [S_仕入伝票HF].[仕入日] = ? "
	        Call xParameterList.AddVarchar(xstrShiireDate_From, 10)     '仕入日:Varchar(10)
	        Call csMonitorLog("meisai_ajax_search.asp", "afInsertWork_DenpyoHF2")
        Else
            '範囲指定
            xSql = xSql & "   AND [S_仕入伝票HF].[仕入日] >= ? "
            xSql = xSql & "   AND [S_仕入伝票HF].[仕入日] <= ? "
	        Call xParameterList.AddVarchar(xstrShiireDate_From, 10)     '仕入日:Varchar(10)
	        Call xParameterList.AddVarchar(xstrShiireDate_To, 10)       '仕入日:Varchar(10)
	        Call csMonitorLog("meisai_ajax_search.asp", "afInsertWork_DenpyoHF3")
        End If

        xSql = xSql & "   AND [S_仕入伝票HF].[伝票区分] <> 2 "

        If apstrWkComType = CON_TENPO or xintTenpoIdx <> 0 Then
            '店舗ログイン時または、選択店舗が選択無し以外
            xSql = xSql & "   AND [S_仕入伝票HF].[店舗CD] = ? "
            Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)		    '店舗CD:Numeric(4, 0)
            Call csMonitorLog("meisai_ajax_search.asp", "afInsertWork_DenpyoHF4")
        End If
        If xintBumon <> 0 Then
            '選択部門が選択無し以外
            xSql = xSql & "   AND [S_仕入伝票HF].[部門CD] = ? "
            Call xParameterList.AddNumeric(xintBumon, 4, 0)		        '部門CD:Numeric(4, 0)
            Call csMonitorLog("meisai_ajax_search.asp", "afInsertWork_DenpyoHF5")
        End If
        If xlngShiiresaki <> 0 Then
            '選択仕入先が選択無し以外
            xSql = xSql & "   AND [S_仕入伝票HF].[仕入先CD] = ? "
            Call xParameterList.AddNumeric(xlngShiiresaki, 8, 0)		'仕入先CD:Numeric(8, 0)
            Call csMonitorLog("meisai_ajax_search.asp", "afInsertWork_DenpyoHF6")
        End If
        
        Select Case xintDenpyoFlg
        Case P_CON_DENPYO_VALUE     '値指定
            If xlngDenpyoNo_From <> 0 Then
                '伝票番号が入力されている場合
                xSql = xSql & "   AND [S_仕入伝票HF].[企業伝票番号] = ? "
                Call xParameterList.AddNumeric(xlngDenpyoNo_From, 8, 0)	'企業伝票番号:Numeric(8, 0)
                Call csMonitorLog("meisai_ajax_search.asp", "afInsertWork_DenpyoHF7")
            End If
        Case P_CON_DENPYO_RANGE     '範囲指定
            xSql = xSql & "   AND [S_仕入伝票HF].[企業伝票番号] >= ? "
            xSql = xSql & "   AND [S_仕入伝票HF].[企業伝票番号] <= ? "
            Call xParameterList.AddNumeric(xlngDenpyoNo_From, 8, 0)		'企業伝票番号(FROM):Numeric(8, 0)
            Call xParameterList.AddNumeric(xlngDenpyoNo_To, 8, 0)		'企業伝票番号(TO):Numeric(8, 0)
            Call csMonitorLog("meisai_ajax_search.asp", "afInsertWork_DenpyoHF8")
        Case Else                   '複数指定
            If Trim(xstrDenpyoNo) <> "" Then
                '伝票番号が入力されている場合
                xTempArr = Split(xstrDenpyoNo, ",")
                xSql = xSql & "   AND [S_仕入伝票HF].[企業伝票番号] IN ("
                For xIdx = 0 To UBound(xTempArr)
                    If xIdx = 0 Then
                        xSql = xSql & "?"
                    Else
                        xSql = xSql & ", ?"
                    End If
                    Call xParameterList.AddNumeric(Trim(xTempArr(xIdx)), 8, 0)	'企業伝票番号(TO):Numeric(8, 0)
                    Call csMonitorLog("meisai_ajax_search.asp", "afInsertWork_DenpyoHF9")
                Next
                xSql = xSql & ") "
            End If
        End Select
        
        If xintHaiso <> -999 Then
            '選択配送パターンが選択無し以外
            xSql = xSql & "   AND [S_仕入伝票ｻﾌﾞHF].[配送ﾊﾟﾀｰﾝCD] = ? "
            Call xParameterList.AddNumeric(xintHaiso, 4, 0)		        '配送ﾊﾟﾀｰﾝCD:Numeric(4, 0)
            Call csMonitorLog("meisai_ajax_search.asp", "afInsertWork_DenpyoHF10")
        End If
        If xintTekiyoFlg = 1 Then
            '摘要表示時のみ
            Select Case xintTekiyo
            Case P_CON_TEKIYO_ON
                '有
                xSql = xSql & "   AND [S_仕入伝票HF].[摘要設定] = 1 "
                Call csMonitorLog("meisai_ajax_search.asp", "afInsertWork_DenpyoHF11")
            Case P_CON_TEKIYO_OFF
                '無
                xSql = xSql & "   AND [S_仕入伝票HF].[摘要設定] = 0 "
                Call csMonitorLog("meisai_ajax_search.asp", "afInsertWork_DenpyoHF12")
            End Select
        End If
        Select Case xintDenpyo
        Case P_CON_DENPYO_HACCHU
            '発注伝票
            xSql = xSql & "   AND ([S_仕入伝票HF].[発注日] <> '' AND [S_仕入伝票HF].[発注日] IS NOT NULL)"
            Call csMonitorLog("meisai_ajax_search.asp", "afInsertWork_DenpyoHF13")
        Case P_CON_DENPYO_SINKI
            '新規伝票起票
            xSql = xSql & "   AND ([S_仕入伝票HF].[発注日] = '' OR [S_仕入伝票HF].[発注日] IS NULL)"
            Call csMonitorLog("meisai_ajax_search.asp", "afInsertWork_DenpyoHF14")
        End Select
    End If
    
    If apintFcMode = G_CON_FC_MODE_SER and (xlngKigyo = 0 or xlngKigyo <> aplngLogonKigyoCd) Then
        'ザーログイン時で企業選択なしor自企業以外選択時
        If xlngKigyo = 0 Then
            '企業選択なしの場合はUNION
            xSql = xSql & " UNION "
            Call csMonitorLog("meisai_ajax_search.asp", "afInsertWork_DenpyoHF15")
        End If
        xSql = xSql & " SELECT "
        xSql = xSql & "    ? "    'SESSIONID
        xSql = xSql & "  , ? "    '作成日時
        xSql = xSql & "  , ? "    'サーバー名
        Call xParameterList.AddVarchar(apstrSessionID, 20)
	    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)
	    Call xParameterList.AddVarchar(apstrServerName, 20)
        xSql = xSql & "  , [S_仕入伝票HF].[企業CD]"
        xSql = xSql & "  , [S_仕入伝票HF].[企業伝票番号]"
        xSql = xSql & "  , [S_仕入伝票HF].[元企業伝票番号]"
        xSql = xSql & "  , [S_仕入伝票HF].[仕入先伝票番号]"
        xSql = xSql & "  , [S_仕入伝票HF].[店舗CD]"
        xSql = xSql & "  , [S_仕入伝票HF].[部門CD]"
        xSql = xSql & "  , [S_仕入伝票HF].[仕入先CD]"
        xSql = xSql & "  , [S_仕入伝票HF].[仕入先営業所CD]"
        xSql = xSql & "  , [S_仕入伝票HF].[科目CD]"
        xSql = xSql & "  , [S_仕入伝票HF].[発注日]"
        xSql = xSql & "  , [S_仕入伝票HF].[仕入日]"
        xSql = xSql & "  , [S_仕入伝票HF].[精算仕入日]"
        xSql = xSql & "  , [S_仕入伝票HF].[検品区分]"
        xSql = xSql & "  , [S_仕入伝票HF].[伝票区分]"
        xSql = xSql & "  , [S_仕入伝票HF].[支払区分]"
        xSql = xSql & "  , [S_仕入伝票HF].[店舗伝票合計金額]"
        xSql = xSql & "  , [S_仕入伝票HF].[店舗伝票外税対象金額]"
        xSql = xSql & "  , [S_仕入伝票HF].[店舗伝票外税消費税金額]"
        xSql = xSql & "  , [S_仕入伝票HF].[伝票合計金額]"
        xSql = xSql & "  , [S_仕入伝票HF].[伝票外税対象金額]"
        xSql = xSql & "  , [S_仕入伝票HF].[伝票外税消費税金額]"
        xSql = xSql & "  , [S_仕入伝票HF].[検品日時]"
        xSql = xSql & "  , [S_仕入伝票HF].[更新ﾌﾗｸﾞ]"
        xSql = xSql & "  , [S_仕入伝票HF].[伝票発行区分]"
        xSql = xSql & "  , [S_仕入伝票HF].[備考]"
        xSql = xSql & "  , [S_仕入伝票HF].[摘要設定]"
        xSql = xSql & "  , [S_仕入伝票HF].[ﾕｰｻﾞID]"
        xSql = xSql & "  , [S_仕入伝票HF].[更新日付] "
        xSql = xSql & "  , ISNULL([S_仕入伝票ｻﾌﾞHF].[配送ﾊﾟﾀｰﾝCD], -9999) AS 配送ﾊﾟﾀｰﾝCD "
        xSql = xSql & " FROM [S_仕入伝票HF] WITH(NOLOCK)"
        xSql = xSql & " INNER JOIN ( "
        xSql = xSql & "     SELECT "
        xSql = xSql & "          [企業CD] "
        xSql = xSql & "         ,[店舗CD] "
        xSql = xSql & "     FROM [M_店舗] WITH(NOLOCK)"
        xSql = xSql & "     WHERE [FCｻﾞｰ企業CD] = ?"
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		    'ログイン企業CD:Numeric(8, 0)
        xSql = xSql & "     ) AS M_店舗SUB "
        xSql = xSql & "      ON [S_仕入伝票HF].[企業CD] = [M_店舗SUB].[企業CD] "
        xSql = xSql & "     AND [S_仕入伝票HF].[店舗CD] = [M_店舗SUB].[店舗CD] "
        xSql = xSql & " LEFT JOIN [S_仕入伝票ｻﾌﾞHF] WITH(NOLOCK)"
        xSql = xSql & "      ON [S_仕入伝票HF].[企業CD] = [S_仕入伝票ｻﾌﾞHF].[企業CD] "
        xSql = xSql & "     AND [S_仕入伝票HF].[企業伝票番号] = [S_仕入伝票ｻﾌﾞHF].[企業伝票番号] "

        If xintShiireDate_Kikan = P_CON_KIKAN_SINGLE Then
            '単日指定
            xSql = xSql & " WHERE [S_仕入伝票HF].[仕入日] = ? "
	        Call xParameterList.AddVarchar(xstrShiireDate_From, 10)     '仕入日:Varchar(10)
	        Call csMonitorLog("meisai_ajax_search.asp", "afInsertWork_DenpyoHF16")
        Else
            '範囲指定
            xSql = xSql & " WHERE [S_仕入伝票HF].[仕入日] >= ? "
            xSql = xSql & "   AND [S_仕入伝票HF].[仕入日] <= ? "
	        Call xParameterList.AddVarchar(xstrShiireDate_From, 10)     '仕入日:Varchar(10)
	        Call xParameterList.AddVarchar(xstrShiireDate_To, 10)       '仕入日:Varchar(10)
	        Call csMonitorLog("meisai_ajax_search.asp", "afInsertWork_DenpyoHF17")
        End If

        xSql = xSql & "   AND [S_仕入伝票HF].[伝票区分] <> 2 "

        If xlngKigyo <> 0 Then
            '選択企業が選択無し以外
            xSql = xSql & "   AND [S_仕入伝票HF].[企業CD] = ? "
            Call xParameterList.AddNumeric(xlngKigyo, 8, 0)		        '企業CD:Numeric(8, 0)
            Call csMonitorLog("meisai_ajax_search.asp", "afInsertWork_DenpyoHF18")
        End If
        If xintTenpoIdx <> 0 Then
            '選択店舗が選択無し以外
            xSql = xSql & "   AND [S_仕入伝票HF].[店舗CD] = ? "
            Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)		    '店舗CD:Numeric(4, 0)
            Call csMonitorLog("meisai_ajax_search.asp", "afInsertWork_DenpyoHF19")
        End If
        If xintBumon <> 0 Then
            '選択部門が選択無し以外
            xSql = xSql & "   AND [S_仕入伝票HF].[部門CD] = ? "
            Call xParameterList.AddNumeric(xintBumon, 4, 0)		        '部門CD:Numeric(4, 0)
            Call csMonitorLog("meisai_ajax_search.asp", "afInsertWork_DenpyoHF20")
        End If
        If xlngShiiresaki <> 0 Then
            '選択仕入先が選択無し以外
            xSql = xSql & "   AND [S_仕入伝票HF].[仕入先CD] = ? "
            Call xParameterList.AddNumeric(xlngShiiresaki, 8, 0)		'仕入先CD:Numeric(8, 0)
            Call csMonitorLog("meisai_ajax_search.asp", "afInsertWork_DenpyoHF21")
        End If
        
        Select Case xintDenpyoFlg
        Case P_CON_DENPYO_VALUE     '値指定
            If xlngDenpyoNo_From <> 0 Then
                '伝票番号が入力されている場合
                xSql = xSql & "   AND [S_仕入伝票HF].[企業伝票番号] = ? "
                Call xParameterList.AddNumeric(xlngDenpyoNo_From, 8, 0)	'企業伝票番号:Numeric(8, 0)
                Call csMonitorLog("meisai_ajax_search.asp", "afInsertWork_DenpyoHF22")
            End If
        Case P_CON_DENPYO_RANGE     '範囲指定
            xSql = xSql & "   AND [S_仕入伝票HF].[企業伝票番号] >= ? "
            xSql = xSql & "   AND [S_仕入伝票HF].[企業伝票番号] <= ? "
            Call xParameterList.AddNumeric(xlngDenpyoNo_From, 8, 0)		'企業伝票番号(FROM):Numeric(8, 0)
            Call xParameterList.AddNumeric(xlngDenpyoNo_To, 8, 0)		'企業伝票番号(TO):Numeric(8, 0)
            Call csMonitorLog("meisai_ajax_search.asp", "afInsertWork_DenpyoHF23")
        Case Else                   '複数指定
            If Trim(xstrDenpyoNo) <> "" Then
                '伝票番号が入力されている場合
                xTempArr = Split(xstrDenpyoNo, ",")
                xSql = xSql & "   AND [S_仕入伝票HF].[企業伝票番号] IN ("
                For xIdx = 0 To UBound(xTempArr)
                    If xIdx = 0 Then
                        xSql = xSql & "?"
                    Else
                        xSql = xSql & ", ?"
                    End If
                    Call xParameterList.AddNumeric(Trim(xTempArr(xIdx)), 8, 0)	'企業伝票番号(TO):Numeric(8, 0)
                    Call csMonitorLog("meisai_ajax_search.asp", "afInsertWork_DenpyoHF24")
                Next
                xSql = xSql & ") "
            End If
        End Select
        
        If xintHaiso <> -999 Then
            '選択配送パターンが選択無し以外
            xSql = xSql & "   AND [S_仕入伝票ｻﾌﾞHF].[配送ﾊﾟﾀｰﾝCD] = ? "
            Call xParameterList.AddNumeric(xintHaiso, 4, 0)		        '配送ﾊﾟﾀｰﾝCD:Numeric(4, 0)
            Call csMonitorLog("meisai_ajax_search.asp", "afInsertWork_DenpyoHF25")
        End If
        If xintTekiyoFlg = 1 Then
            '摘要表示時のみ
            Select Case xintTekiyo
            Case P_CON_TEKIYO_ON
                xSql = xSql & "   AND [S_仕入伝票HF].[摘要設定] = 1 "
                Call csMonitorLog("meisai_ajax_search.asp", "afInsertWork_DenpyoHF26")
            Case P_CON_TEKIYO_OFF
                xSql = xSql & "   AND [S_仕入伝票HF].[摘要設定] = 0 "
                Call csMonitorLog("meisai_ajax_search.asp", "afInsertWork_DenpyoHF27")
            End Select
        End If
        Select Case xintDenpyo
        Case P_CON_DENPYO_HACCHU
            '発注伝票
            xSql = xSql & "   AND ([S_仕入伝票HF].[発注日] <> '' AND [S_仕入伝票HF].[発注日] IS NOT NULL)"
            Call csMonitorLog("meisai_ajax_search.asp", "afInsertWork_DenpyoHF28")
        Case P_CON_DENPYO_SINKI
            '新規伝票起票
            xSql = xSql & "   AND ([S_仕入伝票HF].[発注日] = '' OR [S_仕入伝票HF].[発注日] IS NULL)"
            Call csMonitorLog("meisai_ajax_search.asp", "afInsertWork_DenpyoHF29")
        End Select
    End If

    Call csSQLMonitorLog("meisai_ajax_search.asp", "afInsertWork_DenpyoHF", xSql, xParameterList)

    'INSERT実行
	xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afInsertWork_DenpyoHF(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        afInsertWork_DenpyoHF	= True
	End Select
	
	Set xParameterList = Nothing

End Function

Function afInsertWork_MeisaiSearch()
'************************************************************************
'*	関数名		: Function afInsertWork_MeisaiSearch()
'*	機能概要	: ワークテーブル作成(WS_仕入伝票一覧)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.8.23  No.16_034 レスポンス改善対応 afCreateSQLから分離して新規作成 by 森川
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xRcdCount
    Dim xResultCode
	Dim xStart
	Dim xEnd
	Dim xstrArrTemp
    Dim xHTKingakuKbn   '1:本部仕入金額 2:店舗仕入金額
    Dim xstrWhere
    Dim xIdx

	afInsertWork_MeisaiSearch = False
    Call csMonitorLog("meisai_ajax_search.asp", "afInsertWork_MeisaiSearch1")


    '金額表示区分を判定
    If apstrWkComType = CON_TENPO Then
        '店舗ログイン時は店舗仕入金額
        xHTKingakuKbn = P_CON_KINGAKU_TENPO
    Else
        If xintKingakuFlg = 0 Then
            '金額表示区分が非表示の時は本部仕入金額
            xHTKingakuKbn = P_CON_KINGAKU_HONBU
        Else
            '金額表示区分が表示の時は選択仕入金額を設定
            xHTKingakuKbn = xintKingaku
        End If
    End If


	Set xParameterList = New ParameterList
	
    '----------------------------------------------
    '　WS_仕入伝票一覧にデータを登録
    '----------------------------------------------
	xSql = ""
    xSql = xSql & "INSERT INTO [WS_仕入伝票一覧] ( "
    xSql = xSql & "  [SESSIONID]"
    xSql = xSql & "  , [作成日時]"
    xSql = xSql & "  , [サーバー名]"
    xSql = xSql & "  , [検品区分]"
    xSql = xSql & "  , [企業略称]"
    xSql = xSql & "  , [企業伝票番号]"
    xSql = xSql & "  , [仕入日]"
    xSql = xSql & "  , [店舗名称]"
    xSql = xSql & "  , [部門名称]"
    xSql = xSql & "  , [仕入先略称]"
    xSql = xSql & "  , [仕入金額]"
    xSql = xSql & "  , [仕入先伝票番号]"
    xSql = xSql & "  , [企業CD]"
    xSql = xSql & "  , [備考_仕入伝票]"
    xSql = xSql & "  , [備考_売上伝票]"
    xSql = xSql & "  , [摘要設定]"
    xSql = xSql & "  , [差異ﾌﾗｸﾞ]"
    xSql = xSql & "  , [店舗CD]"
    xSql = xSql & "  , [部門CD]"
    xSql = xSql & "  , [仕入先CD]"
    xSql = xSql & "  , [伝票起票区分]"
    xSql = xSql & "  , [配送ﾊﾟﾀｰﾝ名称]"
    xSql = xSql & "  , [発注書兼納品書番号]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT ?"    'SESSIONID
    xSql = xSql & "     , ?"    '作成日時
    xSql = xSql & "     , ?"    'サーバー名
    Call xParameterList.AddVarchar(apstrSessionID, 20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)
	Call xParameterList.AddVarchar(apstrServerName, 20)
    xSql = xSql & "     , WK_伝票HF.検品区分"
    xSql = xSql & "     , M_企業.企業略称"
    xSql = xSql & "     , WK_伝票HF.企業伝票番号"
    xSql = xSql & "     , WK_伝票HF.仕入日"
    xSql = xSql & "     , M_店舗.店舗名称"
    xSql = xSql & "     , M_部門.部門名称"
    xSql = xSql & "     , M_企業仕入先.仕入先略称"
    If xHTKingakuKbn = P_CON_KINGAKU_HONBU Then
        xSql = xSql & "     , CASE WK_伝票HF.伝票区分 WHEN 1 THEN -1 ELSE 1 END * WK_伝票HF.伝票合計金額 AS 仕入金額"
    Else
        xSql = xSql & "     , CASE WK_伝票HF.伝票区分 WHEN 1 THEN -1 ELSE 1 END * WK_伝票HF.店舗伝票合計金額 AS 仕入金額"
    End If
    xSql = xSql & "     , CASE WHEN ((WK_伝票HF.発注日 = '' OR WK_伝票HF.発注日 IS NULL) AND WK_伝票HF.仕入先伝票番号 <> 0)"
    xSql = xSql & "            THEN CONVERT(VARCHAR,WK_伝票HF.仕入先伝票番号) "
    xSql = xSql & "            ELSE '' "
    xSql = xSql & "        END AS 仕入先伝票番号 "
    xSql = xSql & "     , WK_伝票HF.企業CD "
    xSql = xSql & "     , ISNULL(WK_伝票HF.備考, '') "
    xSql = xSql & "     , ISNULL(S_売上伝票HF.備考, '') "
    xSql = xSql & "     , WK_伝票HF.摘要設定 "
    xSql = xSql & "     , SUM(CASE WHEN S_仕入伝票MF.発注数量 * ISNULL(ISNULL(M_業者企業食材_単価.発注入数 ,M_業者企業食材.発注入数), 1) <> S_仕入伝票MF.仕入数量 THEN 1 ELSE 0 END) AS 差異ﾌﾗｸﾞ "
    xSql = xSql & "     , WK_伝票HF.店舗CD "
    xSql = xSql & "     , WK_伝票HF.部門CD "
    xSql = xSql & "     , WK_伝票HF.仕入先CD "
    xSql = xSql & "     , CASE WHEN (WK_伝票HF.発注日 = '' OR WK_伝票HF.発注日 IS NULL) "
    xSql = xSql & "            THEN '新規' "
    xSql = xSql & "            ELSE '発注' "
    xSql = xSql & "        END AS 伝票起票 "
    xSql = xSql & "     , CASE WHEN WK_伝票HF.配送ﾊﾟﾀｰﾝCD = 0 "
    xSql = xSql & "            THEN '基本配送' "
    xSql = xSql & "            ELSE ISNULL(M_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝ名称, '') "
    xSql = xSql & "        END AS 配送ﾊﾟﾀｰﾝ名称 "
    xSql = xSql & "     , ISNULL(仕入伝票ｻﾌﾞMF.発注書兼納品書番号,0) AS 発注書兼納品書番号 "
    
    xSql = xSql & "FROM [WS_仕入伝票一覧_伝票HF] AS WK_伝票HF WITH(NOLOCK)"

    xSql = xSql & "  LEFT JOIN M_企業 WITH(NOLOCK)"
    xSql = xSql & "    ON WK_伝票HF.企業CD = M_企業.企業CD "

    xSql = xSql & "  LEFT JOIN M_店舗 WITH(NOLOCK)"
    xSql = xSql & "    ON WK_伝票HF.企業CD = M_店舗.企業CD "
    xSql = xSql & "   AND WK_伝票HF.店舗CD = M_店舗.店舗CD "
    If apstrWkComType = CON_TENPO Then
        xSql = xSql & "   AND [M_店舗].[企業CD] = ? "
        xSql = xSql & "   AND [M_店舗].[店舗CD] = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
        Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)
        Call csMonitorLog("meisai_ajax_search.asp", "afInsertWork_MeisaiSearch2")
    Else
        xSql = xSql & " INNER JOIN"
        xSql = xSql & "       (" & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, apstrKitenDay, xlngKigyo, xintTenpoIdx, xParameterList)
        xSql = xSql & "       ) AS WK_選択店舗 "
        xSql = xSql & "    ON [M_店舗].[企業CD] = [WK_選択店舗].[企業CD] "
        xSql = xSql & "   AND [M_店舗].[店舗CD] = [WK_選択店舗].[店舗CD] "
        Call csMonitorLog("meisai_ajax_search.asp", "afInsertWork_MeisaiSearch3")
    End If
    xSql = xSql & "  LEFT JOIN M_部門 WITH(NOLOCK)"
    xSql = xSql & "    ON WK_伝票HF.企業CD = M_部門.企業CD "
    xSql = xSql & "   AND WK_伝票HF.店舗CD = M_部門.店舗CD "
    xSql = xSql & "   AND WK_伝票HF.部門CD = M_部門.部門CD "

    xSql = xSql & "  LEFT JOIN M_仕入先配送ﾊﾟﾀｰﾝ WITH(NOLOCK)"
    xSql = xSql & "    ON WK_伝票HF.企業CD = M_仕入先配送ﾊﾟﾀｰﾝ.企業CD "
    xSql = xSql & "   AND WK_伝票HF.仕入先CD = M_仕入先配送ﾊﾟﾀｰﾝ.仕入先CD "
    xSql = xSql & "   AND WK_伝票HF.配送ﾊﾟﾀｰﾝCD = M_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD "

    xSql = xSql & "  LEFT JOIN M_企業仕入先 WITH(INDEX(PK_M_企業仕入先) NOLOCK)"
    xSql = xSql & "    ON WK_伝票HF.企業CD = M_企業仕入先.企業CD "
    xSql = xSql & "   AND WK_伝票HF.仕入先CD = M_企業仕入先.仕入先CD "

    xSql = xSql & "  LEFT JOIN S_売上伝票HF WITH(NOLOCK)"
    xSql = xSql & "    ON WK_伝票HF.企業CD = S_売上伝票HF.企業CD "
    xSql = xSql & "   AND WK_伝票HF.企業伝票番号 = S_売上伝票HF.企業伝票番号 "
    
    xSql = xSql & "  LEFT JOIN S_仕入伝票MF WITH(NOLOCK)"
    xSql = xSql & "    ON S_仕入伝票MF.企業CD = WK_伝票HF.企業CD"
    xSql = xSql & "   AND S_仕入伝票MF.企業伝票番号 = WK_伝票HF.企業伝票番号"
    xSql = xSql & "  LEFT JOIN M_食材企業単価一覧 WITH(NOLOCK)"
    xSql = xSql & "    ON M_食材企業単価一覧.企業CD      = WK_伝票HF.企業CD"
    xSql = xSql & "   AND M_食材企業単価一覧.企業食材CD  = S_仕入伝票MF.企業食材CD"
    xSql = xSql & "   AND M_食材企業単価一覧.開始日      <= WK_伝票HF.仕入日"
    xSql = xSql & "   AND M_食材企業単価一覧.終了日      > WK_伝票HF.仕入日"

    xSql = xSql & "  LEFT JOIN M_食材地区単価一覧 WITH(NOLOCK)"
    xSql = xSql & "    ON M_食材地区単価一覧.企業CD      = WK_伝票HF.企業CD"
    xSql = xSql & "   AND M_食材地区単価一覧.地区CD      = M_店舗.地区CD"
    xSql = xSql & "   AND M_食材地区単価一覧.企業食材CD  = S_仕入伝票MF.企業食材CD"
    xSql = xSql & "   AND M_食材地区単価一覧.開始日      <= WK_伝票HF.仕入日"
    xSql = xSql & "   AND M_食材地区単価一覧.終了日      > WK_伝票HF.仕入日"

    xSql = xSql & "  LEFT JOIN M_食材店舗単価一覧 WITH(NOLOCK)"
    xSql = xSql & "    ON M_食材店舗単価一覧.企業CD      = WK_伝票HF.企業CD"
    xSql = xSql & "   AND M_食材店舗単価一覧.店舗CD      = M_店舗.店舗CD"
    xSql = xSql & "   AND M_食材店舗単価一覧.企業食材CD  = S_仕入伝票MF.企業食材CD"
    xSql = xSql & "   AND M_食材店舗単価一覧.開始日      <= WK_伝票HF.仕入日"
    xSql = xSql & "   AND M_食材店舗単価一覧.終了日      > WK_伝票HF.仕入日"

    xSql = xSql & "  LEFT JOIN M_業者企業食材 WITH(NOLOCK)"
    xSql = xSql & "    ON M_業者企業食材.食材ID = ISNULL(M_食材店舗単価一覧.食材ID, ISNULL(M_食材地区単価一覧.食材ID,M_食材企業単価一覧.食材ID)) "

    xSql = xSql & "  LEFT JOIN M_業者企業食材_単価 WITH(NOLOCK)"
    xSql = xSql & "    ON M_業者企業食材_単価.食材ID = ISNULL(M_食材店舗単価一覧.食材ID, ISNULL(M_食材地区単価一覧.食材ID,M_食材企業単価一覧.食材ID)) "
    xSql = xSql & "   AND M_業者企業食材_単価.食材ID枝番 = ISNULL(M_食材店舗単価一覧.食材ID枝番,M_食材地区単価一覧.食材ID枝番)"

	xSql = xSql & "  LEFT JOIN ( "
    xSql = xSql & "      SELECT "
    xSql = xSql & "        企業CD "
    xSql = xSql & "        , 企業伝票番号 "
    xSql = xSql & "        , MAX(発注書兼納品書番号) AS 発注書兼納品書番号 "
    xSql = xSql & "      FROM S_仕入伝票ｻﾌﾞMF WITH(NOLOCK) "
    xSql = xSql & "      GROUP BY "
    xSql = xSql & "        企業CD "
    xSql = xSql & "        , 企業伝票番号 "
	xSql = xSql & " ) 仕入伝票ｻﾌﾞMF "
    xSql = xSql & "  ON WK_伝票HF.企業CD = 仕入伝票ｻﾌﾞMF.企業CD "
	xSql = xSql & " AND WK_伝票HF.企業伝票番号 = 仕入伝票ｻﾌﾞMF.企業伝票番号 "

    
    xSql = xSql & " WHERE WK_伝票HF.SESSIONID = ? "
    xSql = xSql & " AND WK_伝票HF.作成日時 = ? "
    xSql = xSql & " AND WK_伝票HF.サーバー名 = ? "
    Call xParameterList.AddVarchar(apstrSessionID, 20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)
	Call xParameterList.AddVarchar(apstrServerName, 20)
    If xintBikoFlg = 1 Or (cfEqDeviceType(G_CON_DEVICE_PC) And xintSoftoMeritUseFlg = 1) Then
        '備考表示時のみ
        Select Case xintBiko
            Case P_CON_BIKO_ON  '備考 - 有
                If Trim(xstrBikoWord) <> "" Then
                    '備考区分が「有り」のときで備考テキストに入力があった場合、その内容で絞り込む
                    Select Case xintBikoWordKubun
                    Case G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH
	                    xSql = xSql & "  AND (ISNULL(WK_伝票HF.備考, '') LIKE ? OR ISNULL(S_売上伝票HF.備考, '') LIKE ?) "
                        Call xParameterList.AddVarchar("%" & Trim(xstrBikoWord) & "%", 102)		'S_仕入伝票HF.備考:Varchar(100)
                        Call xParameterList.AddVarchar("%" & Trim(xstrBikoWord) & "%", 102)		'S_売上伝票HF.備考:Varchar(100)
                    Case G_CON_NAME_SHITEI_METHOD_EXACT_MATCH
	                    xSql = xSql & "  AND (ISNULL(WK_伝票HF.備考, '') = ? OR ISNULL(S_売上伝票HF.備考, '') = ?) "
                        Call xParameterList.AddVarchar(Trim(xstrBikoWord), 100)		'S_仕入伝票HF.備考:Varchar(100)
                        Call xParameterList.AddVarchar(Trim(xstrBikoWord), 100)		'S_売上伝票HF.備考:Varchar(100)
                    Case G_CON_NAME_SHITEI_METHOD_FORWARD_MATCH
	                    xSql = xSql & "  AND (ISNULL(WK_伝票HF.備考, '') LIKE ? OR ISNULL(S_売上伝票HF.備考, '') LIKE ?) "
                        Call xParameterList.AddVarchar(Trim(xstrBikoWord) & "%", 101)		'S_仕入伝票HF.備考:Varchar(100)
                        Call xParameterList.AddVarchar(Trim(xstrBikoWord) & "%", 101)		'S_売上伝票HF.備考:Varchar(100)
                    Case G_CON_NAME_SHITEI_METHOD_BACKWARD_MATCH
	                    xSql = xSql & "  AND (ISNULL(WK_伝票HF.備考, '') LIKE ? OR ISNULL(S_売上伝票HF.備考, '') LIKE ?) "
                        Call xParameterList.AddVarchar("%" & Trim(xstrBikoWord), 101)		'S_仕入伝票HF.備考:Varchar(100)
                        Call xParameterList.AddVarchar("%" & Trim(xstrBikoWord), 101)		'S_売上伝票HF.備考:Varchar(100)
                    End Select
                    Call csMonitorLog("meisai_ajax_search.asp", "afInsertWork_MeisaiSearch4")
                Else
                    xSql = xSql & " AND (ISNULL(WK_伝票HF.備考, '') <> '' OR ISNULL(S_売上伝票HF.備考, '') <> '') "
                    Call csMonitorLog("meisai_ajax_search.asp", "afInsertWork_MeisaiSearch5")
                End If
            Case P_CON_BIKO_OFF '備考 - 無
                xSql = xSql & " AND (ISNULL(WK_伝票HF.備考, '') = '' AND ISNULL(S_売上伝票HF.備考, '') = '') "
                Call csMonitorLog("meisai_ajax_search.asp", "afInsertWork_MeisaiSearch6")
        End Select
    End If
    
    '発注書兼納品書№絞り込み
    If ( xintHacchushoKenNohinshoNoKubun = P_CON_HACCHUSHO_KEN_NOHINSHO_NO_VALUE AND Trim(xlngHacchushoKenNohinshoNo_From) <> 0 ) _
       Or ( xintHacchushoKenNohinshoNoKubun = P_CON_HACCHUSHO_KEN_NOHINSHO_NO_VALUES AND  Trim(xstrHacchushoKenNohinshoNo) <> "" ) Then
        xSql = xSql & " AND EXISTS ( "
        xSql = xSql & "   SELECT 'X' "
        xSql = xSql & "   FROM S_仕入伝票ｻﾌﾞMF "
        xSql = xSql & "   WHERE "
        Select Case xintHacchushoKenNohinshoNoKubun
        Case P_CON_HACCHUSHO_KEN_NOHINSHO_NO_VALUE
            xSql = xSql & "         S_仕入伝票ｻﾌﾞMF.発注書兼納品書番号 = ? "
            Call xParameterList.AddNumeric(xlngHacchushoKenNohinshoNo_From, 12, 0)	'発注書兼納品書番号:Numeric(12, 0)
        Case P_CON_HACCHUSHO_KEN_NOHINSHO_NO_VALUES
            xSql = xSql & "         S_仕入伝票ｻﾌﾞMF.発注書兼納品書番号 IN ( "
            For xIdx = 0 to UBound(Split(xstrHacchushoKenNohinshoNo,","))
                If xIdx > 0 Then
                    xSql = xSql & " , "
                End If
                xSql = xSql & " ? "
                Call xParameterList.AddNumeric(Split(xstrHacchushoKenNohinshoNo,",")(xIdx), 12, 0)	'発注書兼納品書番号:Numeric(12, 0)
            Next
            xSql = xSql & "         ) "
        End Select
        xSql = xSql & "     AND WK_伝票HF.企業CD       = S_仕入伝票ｻﾌﾞMF.企業CD "
        xSql = xSql & "     AND WK_伝票HF.企業伝票番号 = S_仕入伝票ｻﾌﾞMF.企業伝票番号 "
        xSql = xSql & " ) "
    End If

    xSql = xSql & " GROUP BY"
    xSql = xSql & "       WK_伝票HF.検品区分"
    xSql = xSql & "     , M_企業.企業略称"
    xSql = xSql & "     , WK_伝票HF.企業伝票番号"
    xSql = xSql & "     , WK_伝票HF.仕入日"
    xSql = xSql & "     , M_店舗.店舗名称"
    xSql = xSql & "     , M_部門.部門名称"
    xSql = xSql & "     , M_企業仕入先.仕入先略称"
    xSql = xSql & "     , WK_伝票HF.伝票区分"
    If xHTKingakuKbn = P_CON_KINGAKU_HONBU Then
        xSql = xSql & "     , WK_伝票HF.伝票合計金額"
        Call csMonitorLog("meisai_ajax_search.asp", "afInsertWork_MeisaiSearch7")
    Else
        xSql = xSql & "     , WK_伝票HF.店舗伝票合計金額"
        Call csMonitorLog("meisai_ajax_search.asp", "afInsertWork_MeisaiSearch8")
    End If
    xSql = xSql & "     , WK_伝票HF.発注日"
    xSql = xSql & "     , WK_伝票HF.仕入先伝票番号"
    xSql = xSql & "     , WK_伝票HF.企業CD "
    xSql = xSql & "     , WK_伝票HF.備考"
    xSql = xSql & "     , S_売上伝票HF.備考"
    xSql = xSql & "     , WK_伝票HF.摘要設定 "
    xSql = xSql & "     , WK_伝票HF.店舗CD "
    xSql = xSql & "     , WK_伝票HF.部門CD "
    xSql = xSql & "     , WK_伝票HF.仕入先CD "
    xSql = xSql & "     , CASE WHEN WK_伝票HF.配送ﾊﾟﾀｰﾝCD = 0 THEN '基本配送' ELSE ISNULL(M_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝ名称, '') END"
    xSql = xSql & "     , 仕入伝票ｻﾌﾞMF.発注書兼納品書番号 "
    
    Select Case xintHacchu
        Case P_CON_HACCHU_ON  '発注差異 - 有
            xSql = xSql & " HAVING SUM(CASE WHEN S_仕入伝票MF.発注数量 * ISNULL(ISNULL(M_業者企業食材_単価.発注入数, M_業者企業食材.発注入数), 1) <> S_仕入伝票MF.仕入数量 THEN 1 ELSE 0 END) >= 1 "
            Call csMonitorLog("meisai_ajax_search.asp", "afInsertWork_MeisaiSearch9")
        Case P_CON_HACCHU_OFF '発注差異 - 無
            xSql = xSql & " HAVING SUM(CASE WHEN S_仕入伝票MF.発注数量 * ISNULL(ISNULL(M_業者企業食材_単価.発注入数, M_業者企業食材.発注入数), 1) <> S_仕入伝票MF.仕入数量 THEN 1 ELSE 0 END) = 0"
            Call csMonitorLog("meisai_ajax_search.asp", "afInsertWork_MeisaiSearch10")
    End Select
    xSql = xSql & " OPTION(RECOMPILE)"

    Call csSQLMonitorLog("meisai_ajax_search.asp", "afInsertWork_MeisaiSearch", xSql, xParameterList)

    xParameterList.CommandTimeout = 120

    'INSERT実行
	xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afInsertWork_MeisaiSearch(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        afInsertWork_MeisaiSearch	= True
	End Select
	
	Set xParameterList = Nothing

End Function

Function afCreateSQL()
'************************************************************************
'*	関数名		: Function afCreateSQL()
'*	機能概要	: 明細取得SQLの作成
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev.13.12.17 新規作成 by 内田
'*              : Rev.14.10.20 検索SQL高速化 by 鈴木
'*              : Rev 15.10.14 No.15_055 伝票制御の区分追加 by 末永
'*              : Rev 16.5.19  No.16_007 ホンダ開発(#208) by 藤本
'*              : Rev 16.8.23  No.16_034 レスポンス改善対応 （ワーク作成とワークからの取得に処理を分離） by 森川
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode

    afCreateSQL = False

    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & "  [検品区分]"
    xSql = xSql & "  , [企業略称]"
    xSql = xSql & "  , [企業伝票番号]"
    xSql = xSql & "  , [仕入日]"
    xSql = xSql & "  , [店舗名称]"
    xSql = xSql & "  , [部門名称]"
    xSql = xSql & "  , [仕入先略称]"
    xSql = xSql & "  , [仕入金額]"
    xSql = xSql & "  , [仕入先伝票番号]"
    xSql = xSql & "  , [企業CD]"
    xSql = xSql & "  , [備考_仕入伝票]"
    xSql = xSql & "  , [備考_売上伝票]"
    xSql = xSql & "  , [摘要設定]"
    xSql = xSql & "  , [差異ﾌﾗｸﾞ]"
    xSql = xSql & "  , [店舗CD]"
    xSql = xSql & "  , [部門CD]"
    xSql = xSql & "  , [仕入先CD]"
    xSql = xSql & "  , [伝票起票区分]"
    xSql = xSql & "  , [配送ﾊﾟﾀｰﾝ名称]"
    xSql = xSql & "  , [発注書兼納品書番号]"
    xSql = xSql & "FROM [WS_仕入伝票一覧]"
    xSql = xSql & "WHERE [SESSIONID] = ? "
    xSql = xSql & "  AND [作成日時] = ? "
    xSql = xSql & "  AND [サーバー名] = ? "
    xSql = xSql & "ORDER BY"
    xSql = xSql & "    [企業CD]"
    xSql = xSql & "  , [店舗CD]"
    xSql = xSql & "  , [部門CD]"
    xSql = xSql & "  , [仕入先CD]"
    xSql = xSql & "  , [企業伝票番号] "
    Call xParameterList.AddVarchar(apstrSessionID, 20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)
	Call xParameterList.AddVarchar(apstrServerName, 20)

    xResultCode = cfSelectPageData_CPT(xSQL, xParameterList, xintPageHoukou, aplngMeisaiDispCnt, apintRcdNumber, xListCnt, apListTbl, "afCreateSQL(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case BUTTON_NONE, BUTTON_BACK, BUTTON_BOTH, BUTTON_NEXT
	    apintMeisaiAllCnt = xListCnt
    	afCreateSQL	= True
    Case SQL_DATA_NONE
        apintResult = P_CON_MEISAI_RESULT_DATA_NONE
    Case Else
        'SQL_NG
        apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, P_CON_MEISAI_RESULT_ERROR)
    End Select

    Set xParameterList = Nothing

End Function

Function afSearchDenpyoSQL()
'************************************************************************
'*	関数名			: Function afSearchDenpyoSQL
'*	機能概要		: 伝票検索
'*	引数			: なし
'*	戻り値			: なし
'*	備考			:
'*  更新履歴　      : Rev.13.12.17 新規作成 by 内田
'*                  : Rev 15.10.14 No.15_055 伝票制御の区分追加 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
    Dim xWkKigyoCD
    Dim xResultCode

	afSearchDenpyoSQL = false
	Call csMonitorLog("meisai_ajax_search.asp", "afSearchDenpyoSQL1")

    If apintFcMode = G_CON_FC_MODE_SER Then
        xWkKigyoCD = xlngKigyo
    Else
        xWkKigyoCD = aplngLogonKigyoCd
    End If
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xSql = "SELECT TOP 1 S_仕入伝票HF.* "
	xSql = xSql & "FROM S_仕入伝票HF "
	xSql = xSql & "WHERE 企業CD = ? "
	xSql = xSql & "  AND 企業伝票番号 = ? "
    Call xParameterList.AddNumeric(xWkKigyoCD, 8, 0)		    '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(xlngDenpyoNo_From, 8, 0)		'伝票番号:Numeric(8, 0)
    If apstrWkComType = CON_TENPO Then
        '店舗ログイン時は店舗CDも条件に追加
    	xSql = xSql & "  AND 店舗CD = ? "
        Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)		'店舗CD:Numeric(4, 0)
        Call csMonitorLog("meisai_ajax_search.asp", "afSearchDenpyoSQL2")
    End If
   
    Call csSQLMonitorLog("meisai_ajax_search.asp", "afSearchDenpyoSQL", xSql, xParameterList)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afSearchDenpyoSQL(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		afSearchDenpyoSQL = true
    Case SQL_DATA_NONE
        apintResult = P_CON_MEISAI_RESULT_DATA_NONE
    Case Else
        'SQL_NG
        apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, P_CON_MEISAI_RESULT_ERROR)
    End Select

	Set xParameterList = Nothing
	
End Function

Function afIsExistSelect(ByVal vSelectValues)
'************************************************************************
'*  関数名      : Function afIsExistSelect()
'*  機能概要    : 選択有無の判定処理
'*  引数        : ByVal vSelectValues : 選択値(IN)
'*  戻り値      : 0:"選択無し"の選択時、1:"選択無し"以外の選択時
'*  備考        :
'*  更新履歴　  : Rev.13.12.17 新規作成 by 内田
'************************************************************************
	afIsExistSelect = cfIIf(InStr("," & vSelectValues & "," , ",0,") <> 0, 0, 1)
End Function

	
%>
