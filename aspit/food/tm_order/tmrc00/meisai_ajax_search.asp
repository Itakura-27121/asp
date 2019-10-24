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
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_order.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->

<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmrc00/const.asp"-->
<!--#INCLUDE FILE="../tmrc00/default_vbs.asp"-->
<!--#INCLUDE FILE="../tmrc00/meisai_vbs.asp"-->
<!--#INCLUDE FILE="../tmrc00/meisai_ajax_search_html.asp"-->
<%

'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 13.11.21  新規作成 by 内田
'*              : Rev 14.9.30   追加配送機能追加(追加配送区分取得テーブルの変更対応) by 森川
'*              : Rev 14.11.13  追加配送設定取得方法の変更対応 by 森川
'*              : Rev 15.1.20   タイムアウトエラー対応 by 森川
'************************************************************************
	'■変数宣言
	Dim xintPdfFlg              'PDF出力ﾌﾗｸﾞ(0:検索 1:プレビュー)
	Dim xintPattern             '表示パターン
	Dim xstrStartDate           '対象期間(開始日)
	Dim xstrEndDate             '対象期間(終了日)
    Dim xlngKigyoCD             '企業CD
    Dim xstrKigyoNm             '企業名
    Dim xlngShiireCD            '仕入先CD
    Dim xstrShiireNm            '仕入先名称
	Dim xstrTenpoCD             '店舗CD
	Dim xstrTenpoIdx            '店舗CD(検索条件で選択した表示順)
    Dim xstrTenpoNm             '店舗名称
    Dim xintHyojiTani           '表示単位

    Dim xintAddJyokenFlg        '検索条件追加ﾌﾗｸﾞ(0：検索条件に店舗(仕入先)CD含めない　1：検索条件に店舗(仕入先)CD含める)
    Dim xintWkCreateFlg         'WKテーブル作成ﾌﾗｸﾞ(0作成しない　1：作成)

    Dim apstrSelTaishoKikan     '対象期間(From-To)
    
    Dim apstrSelectSysDate      'Wk作成日時
    Dim apintTenpoCnt
    Dim apstrSelTenpoData()
    Dim apstrDispKigyoNm
    Dim apstrSelectTenpoCd      '明細表示対象店舗CD

    Dim apintShiireCnt
    Dim apstrSelShiireData()
    Dim apstrSelectShiireCd     '明細表示対象仕入先CD

	Dim apTuikaHaisoKbnList()    '追加配送区分リスト
	Dim apintTuikaHaisoKbnCnt       '追加配送区分件数
    Dim xArrShiiresakiCD        '選択仕入先CD
    
	Dim xSVM2014List()
	Dim xSVM2014Cnt
	
	Dim apobjOrder              '【発注関連共通関数用】

    '■帳票
    Dim rptServer
    Dim fName
    Dim bRunSuccess
    Dim bHeaderAdded
    Dim iWhichRpt
    Dim apstrSql
    Dim xPdfIdx	
    
    Dim xstrJoinSql
    Dim xstrItemKigyoCD_L
    Dim xstrItemKigyoNM_L
    Dim xstrItemKigyoDisp_R
    Dim xstrItemTenpoNM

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

	Dim apstrHoliday(9)		    '祝祭日
	
	Dim xListCnt                'レコード件数
	Dim apListTbl()			    '結果が格納される配列
	
	Dim apArrHaiso_Pattern()
    
	Dim objBASP
	Dim xTemp()
	
On Error Resume Next
	'--------------------------------------------------
	' POSTされた値を取得
	'--------------------------------------------------
On Error GoTo 0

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
	
	'操作監視履歴(検索開始)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteLog(False,apstrSysDate)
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
	Case P_CON_MEISAI_RESULT_ERROR		'エラー発生
		Response.Write("err")
	Case P_CON_MEISAI_RESULT_DATA_NONE	'検索結果無し
		Response.Write("data_none")
	Case P_CON_MEISAI_RESULT_TIME_OUT   'タイムアウト
		Response.Write("time_out")
	Case P_CON_MEISAI_RESULT_SUCCESS	'検索成功
	    If xintPdfFlg = 0 Then

		    '操作監視履歴(検索終了)
		    If PG_KANSHI="ON" Then
			    Call cfSrchWriteEndLog(false,apstrSysDate)
		    End If

		    Call asCreateHtml_Meisai_Search()
		Else
		    If Not(afOpenReportHTML) Then 
			    Response.End	
		    End if
		End If
	End Select

Sub asRequestDataSet
'************************************************************************
'*	関数名		: Sub asRequestDataSet
'*	機能概要	: 変数に値をセット
'*  引数        : 無し
'*  備考        : JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
'*  更新履歴    : Rev 13.11.21  新規作成 by 内田
'************************************************************************
	Dim xstrRequest
	
	'----------------------------------------------
	'　セッション/システム値/初期値を取得
	'----------------------------------------------
	apstrSessionID		= Session.SessionID
	apintFcMode			= cfRequestToCInt("intFcMode", 0)
	aplngTenpoCd		= Trim(CStr(Session("wk_BrcCD")))
	apstrKitenDay       = cfRequestToCStr("strKitenDay")
	
    apintResult         = P_CON_MEISAI_RESULT_ERROR

	Set objBASP = Server.CreateObject("BASP21")
	
	apstrLogName        = cfRequestToCStr("strLogName")
	apstrSysDate        = cfSetDatetime()
	apstrSelectSysDate  = cfRequestToCStr("strWkCreateDate")
	If CStr(apstrSelectSysDate) <> "" Then
		'引継時は引継日付を入れる
		apstrSysDate = apstrSelectSysDate
	End If	

	xintPdfFlg          = cfRequestToCInt("intPdfFlg", 0)
	xintPattern         = cfRequestToCInt("intPattern", 0)
	xstrStartDate       = cfRequestToCStr("strStartDate")
	xintAddJyokenFlg    = cfRequestToCInt("intAddJyokenFlg", 0)
	xintWkCreateFlg     = cfRequestToCInt("intWkCreateFlg", 0)
	
	'対象期間(From-To)算出
	xstrEndDate = DateAdd("d", 30, xstrStartDate)
	apstrSelTaishoKikan = left(xstrStartDate,4) & "年" & mid(xstrStartDate,6,2) & "月" & right(xstrStartDate,2) & "日("
	apstrSelTaishoKikan = apstrSelTaishoKikan  & afSelected_YobiGet(Weekday(xstrStartDate)) & ") ～ "
	apstrSelTaishoKikan = apstrSelTaishoKikan  & left(xstrEndDate,4) & "年" & mid(xstrEndDate,6,2) & "月" & right(xstrEndDate,2) & "日("
	apstrSelTaishoKikan = apstrSelTaishoKikan  & afSelected_YobiGet(Weekday(xstrEndDate)) & ")"
	
    If apstrWkComType = CON_SIIRE Then
        '仕入先ログイン
        If xintWkCreateFlg = 1 Then
            'WK作成する場合は検索条件から取得
            xlngKigyoCD         = cfRequestToCLng("lngKigyoCD", 0)
        Else
            'WK作成しない場合は引継ぎ値から取得
            xlngKigyoCD         = cfRequestToCLng("lngSelKigyoCD", 0)
        End If
        xlngShiireCD        = aplngLogonKigyoCd
	    xstrTenpoCD         = cfRequestToCStr("intTenpo")
	    xstrTenpoNm         = cfRequestToCStrWithBASP("strTenpoNm", objBASP)

    ElseIf apstrWkComType = CON_TENPO Then
        '店舗ログイン時はログイン仕入先CD・名称を設定
        xlngShiireCD       = cfRequestToCLng("lngShiireCD", 0)
        If xlngShiireCD = 0 Then
	        '選択無しだと名称が取得できないことがあるので設定する
            xstrShiireNm         = "選択無し"
        Else
	        xstrShiireNm         = cfRequestToCStrWithBASP("strShiireNm", objBASP)
        End If
    Else
        '上記以外
        If xintWkCreateFlg = 1 Then
            'WK作成する場合は検索条件から取得
	        xstrTenpoIdx        = cfRequestToCStr("intTenpo")
            If xstrTenpoIdx = 0 Then
	            '選択無しだと名称が取得できないことがあるので設定する
                xstrTenpoNm         = "選択無し"
            Else
	            xstrTenpoNm         = cfRequestToCStrWithBASP("strTenpoNm", objBASP)
            End If
            xlngShiireCD        = cfRequestToCLng("lngShiireCD", 0)
            If xlngShiireCD = 0 Then
	            '選択無しだと名称が取得できないことがあるので設定する
                xstrShiireNm         = "選択無し"
            Else
	            xstrShiireNm         = cfRequestToCStrWithBASP("strShiireNm", objBASP)
            End If

            xlngKigyoCD         = cfRequestToCLng("lngKigyoCD", 0)
            If xlngKigyoCD = 0 Then
	            '選択無しだと名称が取得できないことがあるので設定する
                xstrKigyoNm         = "選択無し"
            Else
	            xstrKigyoNm         = cfRequestToCStrWithBASP("strKigyoNm", objBASP)
            End If
        Else
            'WK作成しない場合は引継ぎ値から取得
	        xstrTenpoIdx        = cfRequestToCStr("strSelTenpoCD")
            xstrTenpoNm         = cfRequestToCStrWithBASP("strSelTenpoNm", objBASP)
            xlngShiireCD        = cfRequestToCLng("lngSelShiireCD", 0)
            xstrShiireNm        = cfRequestToCStrWithBASP("strSelShiireNm", objBASP)
            xlngKigyoCD         = cfRequestToCLng("lngSelKigyoCD", 0)
            xstrKigyoNm         = cfRequestToCStrWithBASP("strSelKigyoNm", objBASP)
        End If
    	apstrSelectTenpoCd = cfRequestToCStr("strSearchTenpoCD")				'検索対象店舗CD(明細HTML表示時のみ)
    	apstrSelectShiireCd = cfRequestToCStr("strSearchShiireCD")				'検索対象仕入先CD(明細HTML表示時のみ)

	End If
	
    If xintWkCreateFlg = 1 Then
        'WK作成する場合は検索条件から取得
    	xintHyojiTani       = cfRequestToCInt("intHyojiTani", 0)		'-- 表示単位
        If apstrWkComType <> CON_SIIRE Then
            xArrShiiresakiCD = Split(cfRequestToCStr("strListShiireCD"), ",")
        End If
	Else
        'WK作成しない場合は引継ぎ値から取得
		xintHyojiTani       = cfRequestToCInt("intSelHyoujiTani", 0)	'-- 表示単位
	End If
	
	Set objBASP = Nothing

End Sub

Sub asMeisai_Search_ajaxMain()
'************************************************************************
'*	関数名		: Sub asMeisai_Search_ajaxMain
'*	機能概要	: メイン処理(meisai_ajax_search.asp)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.21  新規作成 by 内田
'*              : Rev 14.05.22  追加配送機能追加 by 内田
'*              : Rev 14.9.30   追加配送機能追加(追加配送区分取得テーブルの変更対応) by 森川
'*              : Rev 14.11.13  追加配送設定取得方法の変更対応 by 森川
'************************************************************************	
    '▼※処理時間計測用
    'Dim xTimer1 
	'Dim xTimer2
    
    '▼※処理時間計測用
    'xTimer1 = CDbl(Timer())
    
    If apstrWkComType = CON_SIIRE Then
        '----------------------------------------------
        '　企業名称取得
        '----------------------------------------------
        If Not(afGetKigyoName(xlngKigyoCD)) Then 
            apintResult = P_CON_MEISAI_RESULT_ERROR
            Exit Sub
        End If
    Else
        If apstrWkComType <> CON_TENPO Then
            '----------------------------------------------
            '　店舗CD取得
            '----------------------------------------------				
            If Not(afGetTenpo(xstrTenpoCD, xstrTenpoIdx)) Then 
                apintResult = P_CON_MEISAI_RESULT_ERROR
                Exit Sub
            End If
        End If
    End If

    '----------------------------------------------
    '　表示データ取得
    '----------------------------------------------
    If xintWkCreateFlg = 1 Then
        '追加配送を使用するデータの取得
        If Not (afGetTuikaHaisoKubun()) Then 
	        Exit Sub
        End if

        '祝祭日データ取得
        If Not (afGetHoliDay()) Then 
	        Exit Sub
        End if

        '対象店舗データの取得
        If Not (afCreateSQL()) Then 
	        Exit Sub
        End if

        '仕入先配送パターンの取得・WKテーブル登録
        If Not (afCalendarSQL("Shiire")) Then 
	        Exit Sub
        End if
        
    End If

    If apstrWkComType <> CON_SIIRE Then
        '仕入先ログイン以外は配送部門データも取得
        If xintWkCreateFlg = 1 Then
            '配送部門配送パターンの取得・WKテーブル登録
            If Not (afCalendarSQL("Haiso")) Then 
	            Exit Sub
            End if
        End If
        
	    '結果表示処理(0:明細表示 1:PDFﾎﾟｯﾌﾟｱｯﾌﾟ)分岐
	    If CInt(xintPdfFlg) = 0 Then
		    'セレクトボックス用店舗データ取得
		    If xintHyojiTani = P_CON_KENSAKU_TENPO_TANI Then
		        If Not(afGetTenpoData) Then
	                Exit Sub
		        End If
            Else
		        If Not(afGetShiireData) Then
	                Exit Sub
		        End If
            End If
	    End If	

    End If


    'WKデータの取得
    If Not (afGetCalendarData()) Then
	    Exit Sub
    End If
    
    '▼※処理時間計測用
    'xTimer2 = CDbl(Timer())
    'Call csOutputLogDebug("◆◆(meisai_ajax_search.asp)", err.Description & ":全体処理秒数=" & (xTimer2 - xTimer1), True)

	apintResult = P_CON_MEISAI_RESULT_SUCCESS
	
End Sub


Function afGetTenpo(ByRef rSelectCd, ByVal vSelectIdx)
'************************************************************************
'*  関数名      : Function afGetTenpo
'*  機能概要    : 店舗CDを取得
'*  引数        : ByRef rTenpoCd    : 選択店舗CD(OUT)
'*		        : ByVal vSelectIdx  : 選択店舗INDEX(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.21  新規作成 by 内田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	afGetTenpo = False
	
	Set xParameterList = New ParameterList
	
	xSql = "SELECT "
	xSql = xSql & "  [店舗CD]"
	xSql = xSql & " ,[店舗名称]"
	xSql = xSql & " FROM [M_店舗] WITH (NOLOCK)"	
	xSql = xSql & " WHERE EXISTS "
	xSql = xSql & "(SELECT * FROM ("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, apstrKitenDay, "0", vSelectIdx, xParameterList)
	xSql = xSql & ") AS WK_店舗"
	xSql = xSql & " WHERE WK_店舗.企業CD = [M_店舗].[企業CD]"
	xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
	xSql = xSql & ")"
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetTenpo(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG, SQL_DATA_NONE
		apintResult = P_CON_MEISAI_RESULT_ERROR
        Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
	    rSelectCd = xTempTbl(0, 0)
	End Select
	
	Set xParameterList = Nothing

	afGetTenpo = true
	
End Function

Function afGetKigyoName(vKigyoCd)
'************************************************************************
'*  関数名      : Function afGetKigyoName
'*  機能概要    : 企業名を取得
'*  引数        : vKigyoCd
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.21  新規作成 by 内田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	afGetKigyoName = False
	
	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & "SELECT [企業略称] "
	xSql = xSql & "FROM [M_企業] WITH (NOLOCK) "
	xSql = xSql & "WHERE [企業CD] = ? "
    Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		'企業CD:Numeric(8, 0)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetKigyoName(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG, SQL_DATA_NONE
		apintResult = P_CON_MEISAI_RESULT_ERROR
        Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
	    xstrKigyoNm = xTempTbl(0, 0)
	End Select
	
	Set xParameterList = Nothing

	afGetKigyoName = true
	
End Function

Function afGetTuikaHaisoKubun()
'************************************************************************
'*	関数名		: Function afGetTuikaHaisoKubun()
'*	機能概要	: [M_取引設定].[追加配送区分]の取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 無し
'*  更新履歴    : Rev 13.11.21  新規作成 by 内田
'*              : Rev 14.9.30   追加配送機能追加(追加配送区分取得テーブルの変更対応) by 森川
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xParameterList

	afGetTuikaHaisoKubun = False
	
	Set xParameterList = New ParameterList
	
    '----------------------------------------------
    '　 M_取引設定データ取得
    '----------------------------------------------
	xSql = ""	
    xSql = xSql & "SELECT "
    xSql = xSql & "	 [M_取引設定].[仕入先CD] "
    xSql = xSql & "FROM [M_取引設定] "
    xSql = xSql & "WHERE [追加配送区分] = 1 "
    
    If apstrWkComType = CON_SIIRE Then
        '仕入先ログイン
    	xSql = xSql & "  AND [仕入先CD] = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'仕入先CD:Numeric(8, 0)
        xSql = xSql & "  AND [企業CD] = ? "
        Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)		    '企業CD:Numeric(8, 0)
	Else
	    '仕入先ログイン以外
	    xSql = xSql & "  AND [企業CD] = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		    '企業CD:Numeric(8, 0)
    	xSql = xSql & "  AND [仕入先CD] IN ("
        For xIdx = 0 To UBound(xArrShiiresakiCD)
            If xIdx = 0 then
                xSql = xSql & "?"
            Else
                xSql = xSql & ", ?"
            End If
            Call xParameterList.AddNumeric(Trim(xArrShiiresakiCD(xIdx)), 8, 0)	'仕入先CD:Numeric(8, 0)
        Next
        xSql = xSql & ") "
    End If
    
    'SELECT実行
    Select Case cfMkArraySearchData_Param(xSQL, xParameterList, apintTuikaHaisoKbnCnt, apTuikaHaisoKbnList, "afGetTuikaHaisoKubun(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
	    apintResult = P_CON_MEISAI_RESULT_ERROR
        Set xParameterList = Nothing
        Exit Function
    Case Else
	    'SQL_DATA_NONE,SQL_SUCCESS
    End Select

	Set xParameterList = Nothing

	afGetTuikaHaisoKubun	= True

End Function

Function afGetHoliDay()
'************************************************************************
'*	関数名		: Function afGetHoliDay()
'*	機能概要	: 祝祭日取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 無し
'*  更新履歴    : Rev 13.11.21  新規作成 by 内田
'*              : Rev 19.4.2   No.19_005 配送確認カレンダの祝日表示改修(s-928) by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xstrArrTemp()
	Dim xintArrCnt
	Dim xIdx

	afGetHoliDay = False
	
	For xIdx = 0 To 9
	    apstrHoliday(xIdx) = ""
	Next

	Set xParameterList = New ParameterList
	
    '----------------------------------------------
    '　祝祭日取得処理
    '----------------------------------------------
	xSql = ""	
    xSql = xSql & "SELECT "
    xSql = xSql & "	 [年月日] "
    xSql = xSql & "FROM [M_祝祭日] "
	xSql = xSql & "WHERE [年月日] >= ? "
	xSql = xSql & "AND   [年月日] <= ? "
	Call xParameterList.AddVarchar(xstrStartDate, 10)
	Call xParameterList.AddVarchar(Format(DateAdd("d", 30, xstrStartDate), "yyyy/mm/dd"), 10)

    'SELECT実行
    Select Case cfMkArraySearchData_Param(xSQL, xParameterList, xintArrCnt, xstrArrTemp, "afGetHoliDay(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
	    apintResult = P_CON_MEISAI_RESULT_ERROR
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
    Case Else
	    'SQL_SUCCESS
        For xIdx = 0 To UBound(xstrArrTemp, 2)
            apstrHoliday(xIdx) = xstrArrTemp(0, xIdx)
            If xIdx = 9 Then Exit For
        Next
    End Select

	Set xParameterList = Nothing

	afGetHoliDay	= True

End Function

Function afCheckIsPublicHoliDay(ByVal vDate)
'************************************************************************
'*	関数名		: Function afCheckIsPublicHoliDay()
'*	機能概要	: 指定日付が祝祭日かチェックする
'*  引数        : ByVal vDate   : 日付指定文字列(YYYY/MM/DD)
'*  戻り値      : True:祝祭日、False:祝祭日でない
'*  備考        : afGetHoliDay()で取得した祝祭日の配列を利用する
'*  更新履歴    : Rev 15.1.20 新規作成(タイムアウトエラー対応) by 森川 
'************************************************************************
    Dim xIdx
    
    afCheckIsPublicHoliDay = False
    
    If cfTryCstr(apstrHoliday(0)) <> "" Then
        For xIdx = 0 To UBound(apstrHoliday)
            If cfTryCStr(vDate) = cfTryCstr(apstrHoliday(xIdx)) Then
                '指定日が祝祭日
                afCheckIsPublicHoliDay = True
                Exit Function
            End If
        Next
    End If

End Function

Function afCreateSQL()
'************************************************************************
'*	関数名		: Function afCreateSQL()
'*	機能概要	: 対象店舗データの取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 無し
'*  更新履歴    : Rev 13.11.21  新規作成 by 内田
'************************************************************************
	Dim xSql
	Dim xIdx
	Dim xParameterList
	Dim xstrArrTemp

	afCreateSQL = False

	Set xParameterList = New ParameterList
	
    '----------------------------------------------
    '　結果表示処理
    '----------------------------------------------
    If apstrWkComType = CON_SIIRE Then
        '仕入先ログイン
	    xSql = ""	
        xSql = xSql & "SELECT "
        xSql = xSql & "	 [M_企業].[企業略称] "
        xSql = xSql & "	,[WK_対象店舗].[店舗CD] "
        xSql = xSql & " ,[M_店舗].[店舗名称] "
        xSql = xSql & "	,[M_店舗].[地区CD] "
        xSql = xSql & "	,[M_店舗].[企業CD] "
        xSql = xSql & "	,0 AS 企業CDL "
        xSql = xSql & "	,NULL AS 企業名称L "
        xSql = xSql & "	,NULL AS 企業名称R "
        xSql = xSql & "FROM "
        xSql = xSql & "	    (SELECT * "
        xSql = xSql & "	     FROM [M_店舗仕入先選択] WITH(NOLOCK) "
        xSql = xSql & "	     WHERE [仕入先CD] = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'仕入先CD:Numeric(8, 0)
        xSql = xSql & "	     AND   [店舗CD] <> 0 "
        xSql = xSql & "	     AND   [企業CD] = ?"
        Call xParameterList.AddNumeric(xlngKigyoCD, 8, 0)       '企業CD:Numeric(8, 0)
        xSql = xSql & "	    ) AS WK_対象店舗 "
        xSql = xSql & "LEFT JOIN [M_企業] WITH(NOLOCK) "
        xSql = xSql & "     ON [WK_対象店舗].[企業CD] = [M_企業].[企業CD] "
        xSql = xSql & "LEFT JOIN [M_店舗] WITH(NOLOCK) "
        xSql = xSql & "     ON  [WK_対象店舗].[企業CD] = [M_店舗].[企業CD] "
        xSql = xSql & "     AND [WK_対象店舗].[店舗CD] = [M_店舗].[店舗CD] "
        xstrArrTemp = Split(xstrTenpoCD, ",")
        xSql = xSql & "WHERE [M_店舗].[店舗CD] IN ("
        For xIdx = 0 To UBound(xstrArrTemp)
            If xIdx = 0 then
                xSql = xSql & "?"
            Else
                xSql = xSql & ", ?"
            End If
            Call xParameterList.AddNumeric(Trim(xstrArrTemp(xIdx)), 4, 0)	'店舗CD:Numeric(4, 0)
        Next
        xSql = xSql & ") "
    Else
        '仕入先ログイン以外
		'帳票表示設定を取得
		If Not cfGetRptDispConf( Session("wk_ComCD"), Session("wk_BrcCD"), Session("wk_ComType"), "M_店舗", "企業CD", "店舗CD" _
							, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
							, xstrItemTenpoNM, False) Then
	        apintResult = P_CON_MEISAI_RESULT_ERROR
            Exit Function
		End If
    
	    xSql = ""	
        xSql = xSql & "SELECT "
        xSql = xSql & "	 [M_企業].[企業略称] "
        xSql = xSql & "	,[M_店舗].[店舗CD] "
        xSql = xSql & " ," & xstrItemTenpoNM & " AS 店舗名称 "
        xSql = xSql & "	,[M_店舗].[地区CD] "
        xSql = xSql & "	,[M_店舗].[企業CD] "
        xSql = xSql & " ," & xstrItemKigyoCD_L & " AS 企業CDL "
        xSql = xSql & " ," & xstrItemKigyoNM_L & " AS 企業名称L "
        xSql = xSql & " ," & xstrItemKigyoDisp_R & " AS 企業名称R "
        xSql = xSql & "FROM [M_企業] "
        xSql = xSql & "INNER JOIN [M_店舗] "
        xSql = xSql & "     ON  [M_企業].[企業CD] = [M_店舗].[企業CD] "
        If apstrWkComType = CON_TENPO Then
            xSql = xSql & "     AND [M_店舗].[企業CD] = ? "
            xSql = xSql & "     AND [M_店舗].[店舗CD] = ? "
            Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
            Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)
        Else
            xSql = xSql & "INNER JOIN ( "
            xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, apstrKitenDay, xlngKigyoCD, xstrTenpoIdx, xParameterList)
            xSql = xSql & "	) AS WK_選択店舗 "
            xSql = xSql & "     ON  [M_店舗].[企業CD] = [WK_選択店舗].[企業CD] "
            xSql = xSql & "     AND [M_店舗].[店舗CD] = [WK_選択店舗].[店舗CD] "
        End If
        xSql = xSql & xstrJoinSql

    End If

    'SELECT実行
    Select Case cfMkArraySearchData_Param(xSQL, xParameterList, xListCnt, apListTbl, "afCreateSQL(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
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
    End Select

	Set xParameterList = Nothing

	afCreateSQL	= True

End Function


Function afCalendarSQL(vstrType)
'************************************************************************
'*	関数名		: Function afCalendarSQL()
'*	機能概要	: SVM_配送確認カレンダにデータを登録する
'*  引数        : vstrType："Shiire"→仕入先データ　"Haiso"→配送部門データ
'*  戻り値      : True:正常時、False:異常時
'*  備考        : ワークテーブルへの登録は"afInsertCalndarData()"で行う
'*  更新履歴    : Rev 13.11.21  新規作成 by 内田
'*              : Rev 14.05.22  追加配送機能追加 by 内田
'*              : Rev 14.9.30   追加配送機能追加(追加配送区分取得テーブルの変更対応) by 森川
'*              : Rev 14.11.13  追加配送設定取得方法の変更対応 by 森川
'*              : Rev 15.1.20   タイムアウトエラー対応 by 森川
'************************************************************************
	
	Dim xIdx                '店舗リストインデックス
	Dim xIdx2               '配送ﾊﾟﾀｰﾝリストインデックス
	Dim xShiireHaisoKbn     '0:仕入先 1:配送部門
	Dim xHaisoPatternCnt    '配送ﾊﾟﾀｰﾝ件数
	
	Dim xarrTenpoHolidayList()          '店休日格納配列
	Dim xarrSpecialHolidayList()        '特殊休日設定格納配列
	Dim xarrHaisoLeadTimeList()         '配送設定格納配列
	Dim xarrHaisoLeadTimeList_Tuika()   '追加配送設定格納配列
	Dim xTemp

    Dim xBlnTuikaFlg        '追加配送データを取得するか
    Dim xIdxJuchu
    
    Dim xWkShiireCD
    
    '▼※処理時間計測用
    'Dim xTimer1
	'Dim xTimer2

	afCalendarSQL = False

    set apobjOrder = new vbs_order
    
    Call apobjOrder.SetRequiredItem(apstrLogName, apblnConst_DebugMode)

    xShiireHaisoKbn = 0
	
	'▼※処理時間計測用
	'xTimer1 = CDbl(Timer())
	
	For xIdx = 0 To UBound(apListTbl, 2)
		If DateDiff("s", apstrSysDate, now) > (P_CON_AJAX_TIMEOUT / 1000) Then
	        '処理タイムアウト
		    '操作監視履歴(検索終了)
		    If PG_KANSHI="ON" Then
			    Call cfSrchWriteEndLog(false,apstrSysDate)
		    End If
	        apintResult = P_CON_MEISAI_RESULT_TIME_OUT            
            Set apobjOrder = Nothing
            Exit Function
        End If
        
        '【①店休日を配列で取得】
        If Not afGetTenpoHolidayList(apListTbl(P_CON_COL_TARGET_KIGYO_CD, xIdx) _
                                    ,apListTbl(P_CON_COL_TARGET_TENPO_CD, xIdx) _
                                    ,xstrStartDate _
                                    ,xarrTenpoHolidayList) Then
            apintResult = P_CON_MEISAI_RESULT_ERROR
            Set apobjOrder = Nothing
            Exit Function
        End If
        

	    '【②配送ﾊﾟﾀｰﾝを取得】
	    If vstrType = "Shiire" Then
	        '仕入先
	        xShiireHaisoKbn = 0
            If xlngShiireCD > 100000000 Then
                '仕入先に配送部門が選択されている場合、取得しない
                xHaisoPatternCnt = 0
            Else
                If xlngShiireCD = 0 then
                    '仕入先が選択無しの場合、引数設定なし
                    xWkShiireCD = ""
                Else
                    xWkShiireCD = xlngShiireCD
                End If
                '通常の配送ﾊﾟﾀｰﾝを取得
                xHaisoPatternCnt = apobjOrder.cfGetShiiresakiHaisoPattern( _
                                         "" _
                                        ,apListTbl(P_CON_COL_TARGET_KIGYO_CD, xIdx) _
                                        ,apListTbl(P_CON_COL_TARGET_TENPO_CD, xIdx) _
                                        ,"" _
                                        ,xstrStartDate _
                                        ,xWkShiireCD _
                                        ,"" _
                                        ,"" _
                                        ,"" _
                                        ,apArrHaiso_Pattern )
            End If
        Else
            '配送部門
	        xShiireHaisoKbn = 1
            If xlngShiireCD <> 0 and xlngShiireCD < 100000000 then
                '仕入先が選択無し以外且つ、仕入先に配送部門が選択されていない場合、取得しない
                xHaisoPatternCnt = 0
            Else
                If xlngShiireCD = 0 then
                    '仕入先が選択無しの場合、引数設定なし
                    xWkShiireCD = ""
                Else
                    xWkShiireCD = Mid(xlngShiireCD, 2)
                End If
                '通常の配送ﾊﾟﾀｰﾝを取得
	            xHaisoPatternCnt = apobjOrder.cfGetHaisobumonHaisoPattern( _
	                                     "" _
	                                    ,apListTbl(P_CON_COL_TARGET_KIGYO_CD, xIdx) _
	                                    ,apListTbl(P_CON_COL_TARGET_TENPO_CD, xIdx) _
                                        ,"" _
                                        ,xstrStartDate _
                                        ,xWkShiireCD _
                                        ,"" _
                                        ,"" _
                                        ,"" _
                                        ,apArrHaiso_Pattern )
            End If
        End If
	    If xHaisoPatternCnt = -99 Then
	        '取得エラー
	        apintResult = P_CON_MEISAI_RESULT_ERROR
            Set apobjOrder = Nothing
            Exit Function
	    End If
	    
	    '【③上記で取得した件数分ループ】
	    For xIdx2 = 0 to xHaisoPatternCnt - 1
	        
	        If Not CInt(xintPattern) = P_CON_KENSAKU_SHIME Then
	        '配送・締情報 or 配送情報検索時
	            If vstrType = "Shiire" Then
	                '仕入先
        	        
	                '----------------------------------------------
                    '　特殊休日設定を配列で取得
                    '----------------------------------------------
                    If Not afGetShiiresakiSpecialHolidayList(apListTbl(P_CON_COL_TARGET_KIGYO_CD, xIdx) _
                                                            ,apArrHaiso_Pattern(P_CON_COL_PATTERN_SHIIRE_CD, xIdx2) _
                                                            ,apArrHaiso_Pattern(P_CON_COL_PATTERN_HAISO_CD, xIdx2) _
                                                            ,apArrHaiso_Pattern(P_CON_COL_PATTERN_EIGYO_CD, xIdx2) _
                                                            ,apArrHaiso_Pattern(P_CON_COL_PATTERN_TENPO_CD, xIdx2) _
                                                            ,xarrSpecialHolidayList) Then
                        apintResult = P_CON_MEISAI_RESULT_ERROR
                        Set apobjOrder = Nothing
                        Exit Function
                    End If
                    
                    '----------------------------------------------
                    '　配送設定を配列で取得
                    '----------------------------------------------
                    If Not afGetShiiresakiHaisoLeadTime(apListTbl(P_CON_COL_TARGET_KIGYO_CD, xIdx) _
                                                       ,apArrHaiso_Pattern(P_CON_COL_PATTERN_SHIIRE_CD, xIdx2) _
                                                       ,apArrHaiso_Pattern(P_CON_COL_PATTERN_HAISO_CD, xIdx2) _
                                                       ,apArrHaiso_Pattern(P_CON_COL_PATTERN_EIGYO_CD, xIdx2) _
                                                       ,apArrHaiso_Pattern(P_CON_COL_PATTERN_TENPO_CD, xIdx2) _
                                                       ,"Normal" _
                                                       ,xTemp _
                                                       ,xarrHaisoLeadTimeList) Then
                        apintResult = P_CON_MEISAI_RESULT_ERROR
                        Set apobjOrder = Nothing
                        Exit Function
                    End If
                    
	            Else
	                '配送部門
        	        
	                '----------------------------------------------
                    '　特殊休日設定を配列で取得
                    '----------------------------------------------
                    If Not afGetHaisobumonSpecialHolidayList(apListTbl(P_CON_COL_TARGET_KIGYO_CD, xIdx) _
                                                            ,apArrHaiso_Pattern(P_CON_COL_PATTERN_SHIIRE_CD, xIdx2) _
                                                            ,apArrHaiso_Pattern(P_CON_COL_PATTERN_HAISO_CD, xIdx2) _
                                                            ,apArrHaiso_Pattern(P_CON_COL_PATTERN_EIGYO_CD, xIdx2) _
                                                            ,apArrHaiso_Pattern(P_CON_COL_PATTERN_TENPO_CD, xIdx2) _
                                                            ,xarrSpecialHolidayList) Then
                        apintResult = P_CON_MEISAI_RESULT_ERROR
                        Set apobjOrder = Nothing
                        Exit Function
                    End If
                    
                    '----------------------------------------------
                    '　配送設定を配列で取得
                    '----------------------------------------------
                    If Not afGetHaisobumonHaisoLeadTime(apListTbl(P_CON_COL_TARGET_KIGYO_CD, xIdx) _
                                                       ,apArrHaiso_Pattern(P_CON_COL_PATTERN_SHIIRE_CD, xIdx2) _
                                                       ,apArrHaiso_Pattern(P_CON_COL_PATTERN_HAISO_CD, xIdx2) _
                                                       ,apArrHaiso_Pattern(P_CON_COL_PATTERN_EIGYO_CD, xIdx2) _
                                                       ,apArrHaiso_Pattern(P_CON_COL_PATTERN_TENPO_CD, xIdx2) _
                                                       ,"Normal" _
                                                       ,xTemp _
                                                       ,xarrHaisoLeadTimeList) Then
                        apintResult = P_CON_MEISAI_RESULT_ERROR
                        Set apobjOrder = Nothing
                        Exit Function
                    End If
	            End If
	        End If
	        
	        '通常配送のデータを登録
	        If Not afInsertCalndarData(xIdx _
	                                  ,xIdx2 _
	                                  ,xShiireHaisoKbn _
	                                  ,"Normal" _
	                                  ,xarrTenpoHolidayList _
	                                  ,xarrSpecialHolidayList _
	                                  ,xarrHaisoLeadTimeList _
	                                  ,xarrHaisoLeadTimeList_Tuika) Then
	            apintResult = P_CON_MEISAI_RESULT_ERROR
	            Set apobjOrder = Nothing
                Exit Function
	        End If
	        
	        
	        '通常配送と同じ階層に追加配送のデータがあるかチェック
	        If vstrType = "Shiire" Then
	            '仕入
	            'M_取引設定に該当データ(追加配送を使用する仕入先)がある場合は追加配送を取得する
                '(※ｼﾞｰ、ｻﾞｰ、SVRログイン時はログイン企業以外で追加配送区分の設定がある可能性があるので、
                '追加配送区分=1のデータがなくても追加配送を取得しにいく)
                If apintTuikaHaisoKbnCnt > 0 Or apintFcMode <> G_CON_FC_MODE_NORMAL Then
                    '----------------------------------------------
                    '　配送設定を配列で取得（追加配送）
                    '----------------------------------------------
                    If Not afGetShiiresakiHaisoLeadTime(apListTbl(P_CON_COL_TARGET_KIGYO_CD, xIdx) _
                                                       ,apArrHaiso_Pattern(P_CON_COL_PATTERN_SHIIRE_CD, xIdx2) _
                                                       ,apArrHaiso_Pattern(P_CON_COL_PATTERN_HAISO_CD, xIdx2) _
                                                       ,apArrHaiso_Pattern(P_CON_COL_PATTERN_EIGYO_CD, xIdx2) _
                                                       ,apArrHaiso_Pattern(P_CON_COL_PATTERN_TENPO_CD, xIdx2) _
                                                       ,"Add" _
                                                       ,xBlnTuikaFlg _
                                                       ,xarrHaisoLeadTimeList_Tuika) Then
                        apintResult = P_CON_MEISAI_RESULT_ERROR
                        Set apobjOrder = Nothing
                        Exit Function
                    End If
                    
	            Else
	                xBlnTuikaFlg = False
                End If
	        Else
	            '配送部門
	            '----------------------------------------------
                '　配送設定を配列で取得（追加配送）
                '----------------------------------------------
	            If Not afGetHaisobumonHaisoLeadTime(apListTbl(P_CON_COL_TARGET_KIGYO_CD, xIdx) _
                                                   ,apArrHaiso_Pattern(P_CON_COL_PATTERN_SHIIRE_CD, xIdx2) _
                                                   ,apArrHaiso_Pattern(P_CON_COL_PATTERN_HAISO_CD, xIdx2) _
                                                   ,apArrHaiso_Pattern(P_CON_COL_PATTERN_EIGYO_CD, xIdx2) _
                                                   ,apArrHaiso_Pattern(P_CON_COL_PATTERN_TENPO_CD, xIdx2) _
                                                   ,"Add" _
                                                   ,xBlnTuikaFlg _
                                                   ,xarrHaisoLeadTimeList_Tuika) Then
                    apintResult = P_CON_MEISAI_RESULT_ERROR
                    Set apobjOrder = Nothing
                    Exit Function
                End If
	        End If	       
	        
	        '追加配送のデータがあれば登録する
	        If xBlnTuikaFlg = True Then
	            If Not afInsertCalndarData(xIdx _
	                                      ,xIdx2 _
	                                      ,xShiireHaisoKbn _
	                                      ,"Add" _
	                                      ,xarrTenpoHolidayList _
	                                      ,xarrSpecialHolidayList _
	                                      ,xarrHaisoLeadTimeList _
	                                      ,xarrHaisoLeadTimeList_Tuika) Then
	                apintResult = P_CON_MEISAI_RESULT_ERROR
	                Set apobjOrder = Nothing
                    Exit Function
	            End If
	        End If    
	    Next
	Next
	
	'▼※処理時間計測用
	'xTimer2 = CDbl(Timer())
	'Call csOutputLogDebug("◆(meisai_ajax_search.asp)", err.Description & vstrType & vstrTuikaKbn & ":処理秒数=" & (xTimer2 - xTimer1), True)
	
    Set apobjOrder = Nothing
	
	afCalendarSQL = true

End Function

Function afGetTenpoHolidayList(ByVal vKigyoCD _
                              ,ByVal vTenpoCD _
                              ,ByVal vStartDate _
                              ,ByRef rHolidayList())
'************************************************************************
'*  関数名      : afGetTenpoHolidayList
'*  機能概要    : 店舗毎の店休日リストを取得する
'*  引数        : ByVal vKigyoCD          ：企業CD(IN)
'*              : ByVal vTenpoCD          ：店舗CD(IN)
'*              : ByVal vStartDate        ：基点日(IN)
'*              : ByRef rHolidayList()    ：店休日リスト(OUT)
'*  戻り値      : True:正常時、False:異常時 
'*  備考        : 基点日から31日後までの店休日データを取得する
'*  更新履歴    : Rev 15.1.20 新規作成(タイムアウトエラー対応) by 森川
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    
    Set xParameterList = New ParameterList                 
                            
    afGetTenpoHolidayList = False
    
    xSql = ""
    xSql = xSql & "SELECT [年月日]"
    xSql = xSql & "FROM [M_店休日] WITH(NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "    [M_店休日].[企業CD] = ? "
    xSql = xSql & "    AND [M_店休日].[店舗CD] = ? "
    xSql = xSql & "    AND [M_店休日].[年月日] BETWEEN ? AND ? "

    Call xParameterList.AddNumeric(vKigyoCD, 8, 0)  '企業CD
    Call xParameterList.AddNumeric(vTenpoCD, 4, 0)  '店舗CD
    Call xParameterList.AddVarchar(vStartDate, 10)  '基点日
    Call xParameterList.AddVarchar(cfFormatDateYMD(DateAdd("d", 31, vStartDate)), 10)  '基点日 + 31日
    
    'SQL実行
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, rHolidayList, "afGetTenpoHolidayList(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        'データが無いことが分かるように値をセット
        Redim rHolidayList(0,0)
        rHolidayList(0,0) = "9999/99/99"
    Case Else
        'SQL_SUCCESS
    End Select
    
    Set xParameterList = Nothing
    
    afGetTenpoHolidayList = True

End Function

Function afGetShiiresakiSpecialHolidayList(ByVal vKigyoCD _
                                          ,ByVal vShiiresakiCD _
                                          ,ByVal vHaisoPatternCD _
                                          ,ByVal vEigyoshoCD _
                                          ,ByVal vTenpoCD _
                                          ,ByRef rHolidayList())
'************************************************************************
'*  関数名      : afGetShiiresakiSpecialHolidayList
'*  機能概要    : 配送ﾊﾟﾀｰﾝ毎の特殊休日リストを取得する
'*  引数        : ByVal vKigyoCD          ：企業CD(IN)
'*              : ByVal vShiiresakiCD     ：仕入先CD(IN)
'*              : ByVal vHaisoPatternCD   ：配送ﾊﾟﾀｰﾝCD(IN)
'*              : ByVal vEigyoshoCD       ：営業所CD(IN)
'*              : ByVal vTenpoCD          ：店舗CD(IN)
'*              : ByRef rHolidayList()    ：特殊休日リスト(OUT)
'*  戻り値      : True:正常時、False:異常時 
'*  備考        : 仕入先配送ﾊﾟﾀｰﾝのデータを取得
'*  更新履歴    : Rev 15.1.20 新規作成(タイムアウトエラー対応) by 森川
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    
    Set xParameterList = New ParameterList                 
                            
    afGetShiiresakiSpecialHolidayList = False
    
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & "  [第何曜日]"
    xSql = xSql & " ,[曜日]"
    xSql = xSql & " FROM [M_配送休日設定] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    xSql = xSql & " AND [仕入先CD] = ?"
    xSql = xSql & " AND [配送ﾊﾟﾀｰﾝCD] = ?"
    xSql = xSql & " AND [営業所CD] = ?"
    xSql = xSql & " AND [店舗CD] = ?"
    xSql = xSql & " ORDER BY [第何曜日],[曜日]"
    Call xParameterList.AddNumeric(vKigyoCD, 8, 0)              '企業CD
    Call xParameterList.AddNumeric(vShiiresakiCD, 8, 0)         '仕入先CD
    Call xParameterList.AddNumeric(vHaisoPatternCD, 4, 0)       '配送ﾊﾟﾀｰﾝCD
    Call xParameterList.AddNumeric(vEigyoshoCD, 4, 0)           '営業所CD
    Call xParameterList.AddNumeric(vTenpoCD, 4, 0)              '店舗CD
    
    'SQL実行
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, rHolidayList, "afGetShiiresakiSpecialHolidayList(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        'データが無いことが分かるように値をセット
        Redim rHolidayList(0,0)
        rHolidayList(0,0) = -99
    Case Else
        'SQL_SUCCESS
    End Select
    
    Set xParameterList = Nothing
    
    afGetShiiresakiSpecialHolidayList = True

End Function

Function afGetHaisobumonSpecialHolidayList(ByVal vKigyoCD _
                                          ,ByVal vHaisoBumonCD _
                                          ,ByVal vHaisoPatternCD _
                                          ,ByVal vChikuCD _
                                          ,ByVal vTenpoCD _
                                          ,ByRef rHolidayList())
'************************************************************************
'*  関数名      : afGetHaisobumonSpecialHolidayList
'*  機能概要    : 配送ﾊﾟﾀｰﾝ毎の特殊休日リストを取得する
'*  引数        : ByVal vKigyoCD            ：企業CD(IN)
'*              : ByVal vHaisoBumonCD       ：配送部門CD(IN)
'*              : ByVal vHaisoPatternCD     ：配送ﾊﾟﾀｰﾝCD(IN)
'*              : ByVal vChikuCD            ：地区CD(IN)
'*              : ByVal vTenpoCD            ：店舗CD(IN)
'*              : ByRef rHolidayList()    ：特殊休日リスト(OUT)
'*  戻り値      : True:正常時、False:異常時 
'*  備考        : 配送部門配送ﾊﾟﾀｰﾝのデータを取得
'*  更新履歴    : Rev 15.1.20 新規作成(タイムアウトエラー対応) by 森川
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    
    Set xParameterList = New ParameterList                 
                            
    afGetHaisobumonSpecialHolidayList = False
    
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & "  [第何曜日]"
    xSql = xSql & " ,[曜日]"
    xSql = xSql & " FROM [M_配送部門用配送休日設定] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    xSql = xSql & " AND [配送部門CD] = ?"
    xSql = xSql & " AND [配送ﾊﾟﾀｰﾝCD] = ?"
    xSql = xSql & " AND [地区CD] = ?"
    xSql = xSql & " AND [店舗CD] = ?"
    xSql = xSql & " ORDER BY [第何曜日],[曜日]"
    Call xParameterList.AddNumeric(vKigyoCD, 8, 0)              '企業CD
    Call xParameterList.AddNumeric(vHaisoBumonCD, 4, 0)         '配送部門CD
    Call xParameterList.AddNumeric(vHaisoPatternCD, 4, 0)       '配送ﾊﾟﾀｰﾝCD
    Call xParameterList.AddNumeric(vChikuCD, 4, 0)              '地区CD
    Call xParameterList.AddNumeric(vTenpoCD, 4, 0)              '店舗CD
    
    'SQL実行
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, rHolidayList, "afGetHaisobumonSpecialHolidayList(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        'データが無いことが分かるように値をセット
        Redim rHolidayList(0,0)
        rHolidayList(0,0) = -99
    Case Else
        'SQL_SUCCESS
    End Select
    
    Set xParameterList = Nothing
    
    afGetHaisobumonSpecialHolidayList = True

End Function

Function afGetShiiresakiHaisoLeadTime(ByVal vlngKigyoCD _
                                     ,ByVal vlngShiiresakiCD _
                                     ,ByVal vintHaisoPatternCD _
                                     ,ByVal vintEigyoshoCD _
                                     ,ByVal vintTenpoCD _
                                     ,ByVal vstrTuikaKbn _
                                     ,ByRef rblnTuikaFlg _
                                     ,ByRef rHaisoLeadTimeList())
'************************************************************************
'*  関数名      : afGetShiiresakiHaisoLeadTime
'*  機能概要    : 配送ﾊﾟﾀｰﾝ毎の配送設定を取得する
'*  引数        : ByVal vlngKigyoCD            ：企業CD(IN)
'*              : ByVal vlngShiiresakiCD       ：仕入先CD(IN)
'*              : ByVal vintHaisoPatternCD     ：配送ﾊﾟﾀｰﾝCD(IN)
'*              : ByVal vintEigyoshoCD         ：営業所CD(IN)
'*              : ByVal vintTenpoCD            ：店舗CD(IN)
'*              : ByVal vstrTuikaKbn           ："Normal"→通常配送　"Add"→追加配送
'*              : ByRef rblnTuikaFlg           ：追加配送存在ﾌﾗｸﾞ(OUT)
'*              : ByRef rHaisoLeadTimeList()   ：配送設定配列(OUT)
'*  戻り値      : True:正常時、False:異常時 
'*  備考        : 仕入先配送ﾊﾟﾀｰﾝのデータを取得
'*  更新履歴    : Rev 15.1.20 新規作成(タイムアウトエラー対応) by 森川
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    
    Set xParameterList = New ParameterList                 
                            
    afGetShiiresakiHaisoLeadTime = False
    
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & "  [納品日1]"
    xSql = xSql & " ,[納品日2]"
    xSql = xSql & " ,[納品日3]"
    xSql = xSql & " ,[納品日4]"
    xSql = xSql & " ,[納品日5]"
    xSql = xSql & " ,[納品日6]"
    xSql = xSql & " ,[納品日7]"
    If vstrTuikaKbn = "Normal" Then
        xSql = xSql & " FROM [M_配送基本2014] WITH(NOLOCK)"
    Else
        xSql = xSql & " FROM [M_配送基本2014_追加] WITH(NOLOCK)"
    End If
    xSql = xSql & " WHERE [企業CD] = ?"
    xSql = xSql & " AND [仕入先CD] = ?"
    xSql = xSql & " AND [配送ﾊﾟﾀｰﾝCD] = ?"
    xSql = xSql & " AND [営業所CD] = ?"
    xSql = xSql & " AND [店舗CD] = ?"
    Call xParameterList.AddNumeric(vlngKigyoCD, 8, 0)              '企業CD
    Call xParameterList.AddNumeric(vlngShiiresakiCD, 8, 0)         '仕入先CD
    Call xParameterList.AddNumeric(vintHaisoPatternCD, 4, 0)       '配送ﾊﾟﾀｰﾝCD
    Call xParameterList.AddNumeric(vintEigyoshoCD, 4, 0)           '営業所CD
    Call xParameterList.AddNumeric(vintTenpoCD, 4, 0)              '店舗CD
    
    'SQL実行
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, rHaisoLeadTimeList, "afGetShiiresakiHaisoLeadTime(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        If vstrTuikaKbn = "Normal" Then
            'ﾛｸﾞを出力
            Call csOutputSqlLogError_Param("afGetShiiresakiHaisoLeadTime(meisai_ajax_search.asp):SQL_DATA_NONE", xSql, xParameterList)
        Else
            rblnTuikaFlg = False
            afGetShiiresakiHaisoLeadTime = True
        End If
    Case Else
        'SQL_SUCCESS
        rblnTuikaFlg = True
        afGetShiiresakiHaisoLeadTime = True
    End Select
    
    Set xParameterList = Nothing

End Function

Function afGetHaisobumonHaisoLeadTime(ByVal vlngKigyoCD _
                                     ,ByVal vintHaisoBumonCD _
                                     ,ByVal vintHaisoPatternCD _
                                     ,ByVal vintChikuCD _
                                     ,ByVal vintTenpoCD _
                                     ,ByVal vstrTuikaKbn _
                                     ,ByRef rblnTuikaFlg _
                                     ,ByRef rHaisoLeadTimeList())
'************************************************************************
'*  関数名      : afGetHaisobumonHaisoLeadTime
'*  機能概要    : 配送ﾊﾟﾀｰﾝ毎の配送設定を取得する
'*  引数        : ByVal vlngKigyoCD            ：企業CD(IN)
'*              : ByVal vintHaisoBumonCD       ：配送部門CD(IN)
'*              : ByVal vintHaisoPatternCD     ：配送ﾊﾟﾀｰﾝCD(IN)
'*              : ByVal vintChikuCD            ：地区CD(IN)
'*              : ByVal vintTenpoCD            ：店舗CD(IN)
'*              : ByVal vstrTuikaKbn           ："Normal"→通常配送　"Add"→追加配送
'*              : ByRef rblnTuikaFlg           ：追加配送存在ﾌﾗｸﾞ(OUT)
'*              : ByRef rHaisoLeadTimeList()：配送設定配列(OUT)
'*  戻り値      : True:正常時、False:異常時 
'*  備考        : 配送部門配送ﾊﾟﾀｰﾝのデータを取得
'*  更新履歴    : Rev 15.1.20 新規作成(タイムアウトエラー対応) by 森川
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    
    Set xParameterList = New ParameterList                 
                            
    afGetHaisobumonHaisoLeadTime = False
    
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & "  [納品日1]"
    xSql = xSql & " ,[納品日2]"
    xSql = xSql & " ,[納品日3]"
    xSql = xSql & " ,[納品日4]"
    xSql = xSql & " ,[納品日5]"
    xSql = xSql & " ,[納品日6]"
    xSql = xSql & " ,[納品日7]"
    If vstrTuikaKbn = "Normal" Then
        xSql = xSql & " FROM [M_配送部門用配送基本2014] WITH(NOLOCK)"
    Else
        xSql = xSql & " FROM [M_配送部門用配送基本2014_追加] WITH(NOLOCK)"
    End If
    xSql = xSql & " WHERE [企業CD] = ?"
    xSql = xSql & " AND [配送部門CD] = ?"
    xSql = xSql & " AND [配送ﾊﾟﾀｰﾝCD] = ?"
    xSql = xSql & " AND [地区CD] = ?"
    xSql = xSql & " AND [店舗CD] = ?"
    Call xParameterList.AddNumeric(vlngKigyoCD, 8, 0)              '企業CD
    Call xParameterList.AddNumeric(vintHaisoBumonCD, 4, 0)         '配送部門CD
    Call xParameterList.AddNumeric(vintHaisoPatternCD, 4, 0)       '配送ﾊﾟﾀｰﾝCD
    Call xParameterList.AddNumeric(vintChikuCD, 4, 0)              '地区CD
    Call xParameterList.AddNumeric(vintTenpoCD, 4, 0)              '店舗CD
    
    'SQL実行
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, rHaisoLeadTimeList, "afGetHaisobumonHaisoLeadTime(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        If vstrTuikaKbn = "Normal" Then
            'ﾛｸﾞを出力
            Call csOutputSqlLogError_Param("afGetHaisobumonHaisoLeadTime(meisai_ajax_search.asp):SQL_DATA_NONE", xSql, xParameterList)
        Else
            rblnTuikaFlg = False
            afGetHaisobumonHaisoLeadTime = True
        End If
    Case Else
        'SQL_SUCCESS
        rblnTuikaFlg = True
        afGetHaisobumonHaisoLeadTime = True
    End Select
    
    Set xParameterList = Nothing 

End Function

Function afInsertCalndarData(ByVal vIdx_Tenpo _
                            ,ByVal vIdx_Pattern _
                            ,ByVal vintShiireHaisoKbn _
                            ,ByVal vstrTuikaKbn _
                            ,ByVal vTenpoHolidayList() _
                            ,ByVal varrSpecialHolidayList() _
                            ,ByVal vHaisoLeadTimeList() _
                            ,ByVal vHaisoLeadTimeList_Tuika())
'************************************************************************
'*	関数名		: Function afInsertCalndarData()
'*	機能概要	: SVM_配送確認カレンダにデータを登録する
'*  引数        : vIdx_Tenpo                ：店舗リストインデックス
'*              : vIdx_Pattern              ：配送パターンリストインデックス
'*              : vintShiireHaisoKbn        ：0→仕入先データ　1→配送部門データ
'*              : vstrTuikaKbn              ："Normal"→通常配送　"Add"→追加配送
'*              : vTenpoHolidayList()       ：店休日格納配列（締情報検索時は使用しない）
'*              : varrSpecialHolidayList()  ：特殊休日格納配列（締情報検索時は使用しない）
'*              : vHaisoLeadTimeList()      ：配送設定格納配列（締情報検索時は使用しない）
'*              : vHaisoLeadTimeList_Tuika()：追加配送設定格納配列（締情報検索時or通常配送取得時は使用しない）
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 追加配送設定の取得方法の変更のため、"afCalendarSQL()"から分離
'*  更新履歴    : Rev 14.11.13  新規作成 by 森川
'*              : Rev 15.1.20   タイムアウトエラー対応 by 森川
'*              : Rev 15.6.10  No.15_010 先付締設定対応 by 安田
'*              : Rev 19.4.2   No.19_005 配送確認カレンダの祝日表示改修(s-928) by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
	Dim xNohinDate                  '納品日
	Dim xNohinYobiIdx               '納品日の曜日Index(日:0 ～ 土:6)
	Dim xLeadTime_Tuika             '追加配送のﾘｰﾄﾞﾀｲﾑ(追加配送情報取得時に使用)
	Dim xHaisoName                  '配送ﾊﾟﾀｰﾝ名称
	Dim xIdxIns
	Dim xInsCnt
    Dim xDayCnt
    Dim xRetVal
    Dim xHacchubiShimejikan
    Dim xHaisoKbn
    Dim xShimeKbn
    Dim xRinjiSetteiKbn
    Dim xRinjiSetteiKbn_Shime
    Dim xarrRinjiSettei()           '臨時設定
    Dim xintRinjiSetteiCnt          '臨時設定取得件数
    Dim xIdxRinji
    Dim xstrRinjiHacchubi           '臨時設定から取得した発注日
    Dim xHacchuDate_Normal          '通常配送の発注日（追加配送取得時のみ使用）
    
    Dim xListHacchubiShimejikan
    Dim xListRinjiSetteiKbn
    Dim xListRinjiSetteiKbn_Shime
    Dim xShimeTime24
    
    afInsertCalndarData = False

    Set xParameterList = New ParameterList
    
    If vstrTuikaKbn = "Normal" Then
    '--*通常配送時→配送ﾊﾟﾀｰﾝ名称を取得
        If CInt(apArrHaiso_Pattern(P_CON_COL_PATTERN_HAISO_CD, vIdx_Pattern)) = 0 Then
	        xHaisoName = "基本配送"
	    Else
            '----------------------------------------------
            '　配送ﾊﾟﾀｰﾝ名称取得処理
            '----------------------------------------------
	        If vintShiireHaisoKbn = P_CON_SHIIREHAISO_KBN_SHIIRE Then
	            '仕入先
	            xSql = ""	
                xSql = xSql & "SELECT "
                xSql = xSql & "	 [配送ﾊﾟﾀｰﾝ名称] "
                xSql = xSql & "FROM [M_仕入先配送ﾊﾟﾀｰﾝ] "
	            xSql = xSql & "WHERE [企業CD] = ? "
	            xSql = xSql & "AND   [仕入先CD] = ? "
	            xSql = xSql & "AND   [配送ﾊﾟﾀｰﾝCD] = ? "
                Call xParameterList.AddNumeric(apListTbl(P_CON_COL_TARGET_KIGYO_CD, vIdx_Tenpo), 8, 0)
                Call xParameterList.AddNumeric(apArrHaiso_Pattern(P_CON_COL_PATTERN_SHIIRE_CD, vIdx_Pattern), 8, 0)
                Call xParameterList.AddNumeric(apArrHaiso_Pattern(P_CON_COL_PATTERN_HAISO_CD, vIdx_Pattern), 4, 0)
            Else
                '配送部門
	            xSql = ""	
                xSql = xSql & "SELECT "
                xSql = xSql & "	 [配送ﾊﾟﾀｰﾝ名称] "
                xSql = xSql & "FROM [M_配送ﾊﾟﾀｰﾝ] "
	            xSql = xSql & "WHERE [企業CD] = ? "
	            xSql = xSql & "AND   [配送ﾊﾟﾀｰﾝCD] = ? "
                Call xParameterList.AddNumeric(apListTbl(P_CON_COL_TARGET_KIGYO_CD, vIdx_Tenpo), 8, 0)
                Call xParameterList.AddNumeric(apArrHaiso_Pattern(P_CON_COL_PATTERN_HAISO_CD, vIdx_Pattern), 4, 0)
            End If

            'SELECT実行
            Select Case cfGetSearchData_Param(xSql, xParameterList, xHaisoName, "afInsertCalndarData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
            Case SQL_NG
	            apintResult = P_CON_MEISAI_RESULT_ERROR
                Set xParameterList = Nothing
                Exit Function
            Case SQL_DATA_NONE
                '配送ﾊﾟﾀｰﾝテーブルにデータが無い場合は名称を空白で出力
                xHaisoName = ""
                xParameterList.Clear()
            Case Else
	            'SQL_SUCCESS
                xParameterList.Clear()
            End Select
	    End If
	Else
	'--*追加配送時→配送ﾊﾟﾀｰﾝ名称は"即受追加"
	    xHaisoName = " 即受追加"
	End If
    
	If CInt(xintPattern) = P_CON_KENSAKU_SHIME Then
	    '◆締情報検索時
	    '----------------------------------------------
	    '締時間を31日分取得
	    '----------------------------------------------
	    For xDayCnt = 0 to 30
	        xShimeKbn = 0
	        If vintShiireHaisoKbn = P_CON_SHIIREHAISO_KBN_SHIIRE Then
	            '仕入先
                If vstrTuikaKbn = "Normal" Then
                    '通常配送
	                xRetVal = apobjOrder.cfGetShiireShimeTime( _
	                                 apListTbl(P_CON_COL_TARGET_KIGYO_CD, vIdx_Tenpo) _
	                                ,apListTbl(P_CON_COL_TARGET_TENPO_CD, vIdx_Tenpo) _
                                    ,apArrHaiso_Pattern(P_CON_COL_PATTERN_SHIIRE_CD, vIdx_Pattern) _
                                    ,apArrHaiso_Pattern(P_CON_COL_PATTERN_T_EIGYO_CD, vIdx_Pattern) _
                                    ,apArrHaiso_Pattern(P_CON_COL_PATTERN_HAISO_CD, vIdx_Pattern) _
                                    ,Format(DateAdd("d", xDayCnt, xstrStartDate), "yyyy/mm/dd") _
                                    ,xShimeKbn)
                Else
                    '追加配送
	                xRetVal = apobjOrder.cfGetShiireShimeTime_Tuika( _
	                                 apListTbl(P_CON_COL_TARGET_KIGYO_CD, vIdx_Tenpo) _
	                                ,apListTbl(P_CON_COL_TARGET_TENPO_CD, vIdx_Tenpo) _
                                    ,apArrHaiso_Pattern(P_CON_COL_PATTERN_SHIIRE_CD, vIdx_Pattern) _
                                    ,apArrHaiso_Pattern(P_CON_COL_PATTERN_T_EIGYO_CD, vIdx_Pattern) _
                                    ,apArrHaiso_Pattern(P_CON_COL_PATTERN_HAISO_CD, vIdx_Pattern) _
                                    ,Format(DateAdd("d", xDayCnt, xstrStartDate), "yyyy/mm/dd") _
                                    ,xShimeKbn)
                End If
            Else
	            '配送部門
                If vstrTuikaKbn = "Normal" Then
                    '通常配送
	                xRetVal = apobjOrder.cfGetHaisoShimeTime( _
	                                 apListTbl(P_CON_COL_TARGET_KIGYO_CD, vIdx_Tenpo) _
	                                ,apListTbl(P_CON_COL_TARGET_TENPO_CD, vIdx_Tenpo) _
                                    ,apArrHaiso_Pattern(P_CON_COL_PATTERN_SHIIRE_CD, vIdx_Pattern) _
                                    ,apArrHaiso_Pattern(P_CON_COL_PATTERN_HAISO_CD, vIdx_Pattern) _
                                    ,Format(DateAdd("d", xDayCnt, xstrStartDate), "yyyy/mm/dd") _
                                    ,xShimeKbn)
                Else
                    '追加配送
	                xRetVal = apobjOrder.cfGetHaisoShimeTime_Tuika( _
	                                 apListTbl(P_CON_COL_TARGET_KIGYO_CD, vIdx_Tenpo) _
	                                ,apListTbl(P_CON_COL_TARGET_TENPO_CD, vIdx_Tenpo) _
                                    ,apArrHaiso_Pattern(P_CON_COL_PATTERN_SHIIRE_CD, vIdx_Pattern) _
                                    ,apArrHaiso_Pattern(P_CON_COL_PATTERN_HAISO_CD, vIdx_Pattern) _
                                    ,Format(DateAdd("d", xDayCnt, xstrStartDate), "yyyy/mm/dd") _
                                    ,xShimeKbn)
                End If
            End If
            
            If xRetVal = -99 Then
                '取得エラー
                apintResult = P_CON_MEISAI_RESULT_ERROR
                Set xParameterList = Nothing
                Exit Function
            Else
                '戻り値を24時間表記にする
                xShimeTime24 = afShimeTimeCast(xRetVal)
                xShimeKbn = xShimeKbn & xShimeTime24    '締時間設定区分 + hh:mm
            End If
            
            'カンマ区切りで取得値を格納
            If xDayCnt = 0 Then
                xHacchubiShimejikan = xShimeTime24
                xRinjiSetteiKbn_Shime = xShimeKbn
            Else
                xHacchubiShimejikan = xHacchubiShimejikan & "," & xShimeTime24
                xRinjiSetteiKbn_Shime = xRinjiSetteiKbn_Shime & "," & xShimeKbn
            End If
            
	    Next

        xListHacchubiShimejikan   = Split(xHacchubiShimejikan, ",")
        xListRinjiSetteiKbn_Shime = Split(xRinjiSetteiKbn_Shime, ",")
    Else
	    '◆配送情報or配送・締情報検索時
	    '----------------------------------------------
	    ' 臨時配送設定の取得
	    '----------------------------------------------
	    If vintShiireHaisoKbn = P_CON_SHIIREHAISO_KBN_SHIIRE Then
	        '仕入先
            If Not afGetShiiresakiSpecialHaisoPattern(apArrHaiso_Pattern(P_CON_COL_PATTERN_SHIIRE_CD, vIdx_Pattern) _
                                                    , xstrStartDate _
                                                    , apArrHaiso_Pattern(P_CON_COL_PATTERN_HAISO_CD, vIdx_Pattern) _
                                                    , apArrHaiso_Pattern(P_CON_COL_PATTERN_T_EIGYO_CD, vIdx_Pattern) _
                                                    , apListTbl(P_CON_COL_TARGET_TENPO_CD, vIdx_Tenpo) _
                                                    , apListTbl(P_CON_COL_TARGET_KIGYO_CD, vIdx_Tenpo) _
                                                    , xarrRinjiSettei _
                                                    , xintRinjiSetteiCnt) Then
                Exit Function
            End If
	    Else
	        '配送部門
	        If Not afGetHaisoBumonSpecialHaisoPattern(apArrHaiso_Pattern(P_CON_COL_PATTERN_SHIIRE_CD, vIdx_Pattern) _
                                                    , xstrStartDate _
                                                    , apArrHaiso_Pattern(P_CON_COL_PATTERN_HAISO_CD, vIdx_Pattern) _
                                                    , apArrHaiso_Pattern(P_CON_COL_PATTERN_T_EIGYO_CD, vIdx_Pattern) _
                                                    , apListTbl(P_CON_COL_TARGET_TENPO_CD, vIdx_Tenpo) _
                                                    , apListTbl(P_CON_COL_TARGET_KIGYO_CD, vIdx_Tenpo) _
                                                    , xarrRinjiSettei _
                                                    , xintRinjiSetteiCnt) Then
                Exit Function
            End If
	    End If
	    
	    For xDayCnt = 0 to 30
	        xHaisoKbn = 0
	        xShimeKbn = 0
	        xstrRinjiHacchubi = ""
	        
	        '----------------------------------------------
	        '　発注日と締時間を31日分取得(通常配送も追加配送も同じ関数を使用)
	        '----------------------------------------------
	        '納品日をセット
	        xNohinDate = cfFormatDateYMD(DateAdd("d", xDayCnt, xstrStartDate))
	        '納品日の曜日Indexを取得(日:0 ～ 土:6)
            xNohinYobiIdx = CInt(WeekDay(xNohinDate, 1)) -1
            '追加配送のﾘｰﾄﾞﾀｲﾑをセット
            If vstrTuikaKbn = "Normal" Then
                '通常配送取得時は使用しない
                xLeadTime_Tuika = -1
            Else
                xLeadTime_Tuika = vHaisoLeadTimeList_Tuika(xNohinYobiIdx,0)
            End If

            '臨時設定されているか確認
            If xintRinjiSetteiCnt > 0 Then
                For xIdxRinji = 0 To Ubound(xarrRinjiSettei,2)
                    If xNohinDate = xarrRinjiSettei(0, xIdxRinji) Then
                        If xarrRinjiSettei(2, xIdxRinji) = "0" Then
                        '臨時休日設定の場合、発注日に"0000/00/00"をセット
                            xstrRinjiHacchubi = "0000/00/00"
                        Else
                            xstrRinjiHacchubi = xarrRinjiSettei(1, xIdxRinji)
                        End If
                    End If
                Next
            End If
	        
            '臨時設定されているか確認
            If xintRinjiSetteiCnt > 0 Then
                For xIdxRinji = 0 To Ubound(xarrRinjiSettei,2)
                    If xNohinDate = xarrRinjiSettei(0, xIdxRinji) Then
                        If xarrRinjiSettei(2, xIdxRinji) = "0" Then
                        '臨時休日設定の場合、発注日に"0000/00/00"をセット
                            xstrRinjiHacchubi = "0000/00/00"
                        Else
                            xstrRinjiHacchubi = xarrRinjiSettei(1, xIdxRinji)
                        End If
                    End If
                Next
            End If

	        If vintShiireHaisoKbn = P_CON_SHIIREHAISO_KBN_SHIIRE Then
	            '仕入先:最終発注日を取得
	            xRetVal = afGetShiiresakiHacchuDate( _
	                                 apArrHaiso_Pattern(P_CON_COL_PATTERN_HOLIDAY_SP, vIdx_Pattern) _
                                    ,xNohinDate _
                                    ,vHaisoLeadTimeList(xNohinYobiIdx,0) _
                                    ,xLeadTime_Tuika _
                                    ,vTenpoHolidayList _
                                    ,varrSpecialHolidayList _
                                    ,vstrTuikaKbn _
                                    ,xHaisoKbn _
                                    ,xShimeKbn _
                                    ,xHacchuDate_Normal _
                                    ,xstrRinjiHacchubi)
                If xRetVal <> -99 And xRetVal <> "99:99" Then
                    '仕入先：最終発注日締時間を取得
	            xRetVal = afGetShiiresakiHacchuDateTime( _
	                                 apListTbl(P_CON_COL_TARGET_KIGYO_CD, vIdx_Tenpo) _
	                                ,apListTbl(P_CON_COL_TARGET_TENPO_CD, vIdx_Tenpo) _
                                    ,apArrHaiso_Pattern(P_CON_COL_PATTERN_SHIIRE_CD, vIdx_Pattern) _
                                    ,apArrHaiso_Pattern(P_CON_COL_PATTERN_T_EIGYO_CD, vIdx_Pattern) _
                                    ,apArrHaiso_Pattern(P_CON_COL_PATTERN_HAISO_CD, vIdx_Pattern) _
                                        ,vstrTuikaKbn _
                                        ,xHaisoKbn _
                                        ,xShimeKbn _
                                        ,xRetVal _
                                         ,xHacchuDate_Normal)
                End If
            Else
	            '配送部門：最終発注日を取得
	            xRetVal = afGetHaisobumonHacchuDate( _
                                         apArrHaiso_Pattern(P_CON_COL_PATTERN_HOLIDAY_SP, vIdx_Pattern) _
                                    ,xNohinDate _
                                    ,vHaisoLeadTimeList(xNohinYobiIdx,0) _
                                    ,xLeadTime_Tuika _
                                    ,vTenpoHolidayList _
                                    ,varrSpecialHolidayList _
                                    ,vstrTuikaKbn _
                                    ,xHaisoKbn _
                                        ,xShimeKbn _
                                        ,xHacchuDate_Normal _
                                        ,xstrRinjiHacchubi)
                If xRetVal <> -99 And xRetVal <> "99:99" Then
                    '配送部門：最終発注日締時間を取得
	            xRetVal = afGetHaisobumonHacchuDateTime( _
	                                     apListTbl(P_CON_COL_TARGET_KIGYO_CD, vIdx_Tenpo) _
	                                    ,apListTbl(P_CON_COL_TARGET_TENPO_CD, vIdx_Tenpo) _
                                        ,apArrHaiso_Pattern(P_CON_COL_PATTERN_SHIIRE_CD, vIdx_Pattern) _
                                        ,apArrHaiso_Pattern(P_CON_COL_PATTERN_T_EIGYO_CD, vIdx_Pattern) _
                                        ,apArrHaiso_Pattern(P_CON_COL_PATTERN_HAISO_CD, vIdx_Pattern) _
                                        ,vstrTuikaKbn _
                                        ,xHaisoKbn _
                                    ,xShimeKbn _
                                    ,xRetVal _
                                    ,xHacchuDate_Normal)
            End If
            End If
            
            If xRetVal = -99 Then
                '取得エラー
                apintResult = P_CON_MEISAI_RESULT_ERROR
                Set xParameterList = Nothing
                Exit Function
            Else
                If xRetVal <> "99:99" Then
                    '配送締時間設定がある場合、時間を24時間表記にする
                    xRetVal = afShimeTimeCast2(xRetVal)
                    xShimeKbn = afShimeTimeCast2(xShimeKbn)
                End If
            End If
            
            'カンマ区切りで取得値を格納
            If xDayCnt = 0 Then
                xHacchubiShimejikan = xRetVal
                xRinjiSetteiKbn_Shime = xShimeKbn

                If CInt(xintPattern) = P_CON_KENSAKU_HAISOSHIME Then
                    '配送・締情報の場合、発注日に配送臨時区分+締時間臨時区分+発注日を設定
                    If Len(xHaisoKbn) > 1 Then
                        xRinjiSetteiKbn = Left(xHaisoKbn, 1) & Left(xShimeKbn, 1) & Right(xHaisoKbn, 10)
                    Else
                        '休日設定などの場合は配送臨時区分+締時間臨時区分を設定
                        xRinjiSetteiKbn = xHaisoKbn & Left(xShimeKbn, 1)
                    End If
                Else
                    '配送情報の場合、発注日に配送臨時区分+発注日を設定
                    xRinjiSetteiKbn = xHaisoKbn
                End If
            Else
                xHacchubiShimejikan = xHacchubiShimejikan & "," & xRetVal
                xRinjiSetteiKbn_Shime = xRinjiSetteiKbn_Shime & "," & xShimeKbn

                If CInt(xintPattern) = P_CON_KENSAKU_HAISOSHIME Then
                    '配送・締情報の場合、発注日に配送臨時区分+締時間臨時区分+発注日を設定
                    If Len(xHaisoKbn) > 1 Then
                        xRinjiSetteiKbn = xRinjiSetteiKbn & "," & Left(xHaisoKbn, 1) & Left(xShimeKbn, 1) & Right(xHaisoKbn, 10)
                    Else
                        '休日設定などの場合は配送臨時区分+締時間臨時区分を設定
                        xRinjiSetteiKbn = xRinjiSetteiKbn & "," & xHaisoKbn & Left(xShimeKbn, 1)
                    End If
                Else
                    '配送情報の場合、発注日に配送臨時区分+発注日を設定
                    xRinjiSetteiKbn = xRinjiSetteiKbn & "," & xHaisoKbn
                End If
            End If
            
	    Next

        xListHacchubiShimejikan   = Split(xHacchubiShimejikan, ",")
        xListRinjiSetteiKbn       = Split(xRinjiSetteiKbn, ",")
        xListRinjiSetteiKbn_Shime = Split(xRinjiSetteiKbn_Shime, ",")
	End If

    '----------------------------------------------
    ' 先行で締処理が行われる設定の取得
    '----------------------------------------------
    If CInt(xintPattern) <> P_CON_KENSAKU_SHIME And vstrTuikaKbn = "Normal" And xintRinjiSetteiCnt > 0Then
        If Not afGetPrevShimeSetting(xintPattern _
                                    ,vintShiireHaisoKbn _
                                    ,xstrStartDate _
                                    ,apArrHaiso_Pattern(P_CON_COL_PATTERN_HOLIDAY_SP, vIdx_Pattern) _
                                    ,vHaisoLeadTimeList _
                                    ,vTenpoHolidayList _
                                    ,varrSpecialHolidayList _
                                    ,xarrRinjiSettei _
                                    ,xListRinjiSetteiKbn) Then
            apintResult = P_CON_MEISAI_RESULT_ERROR
            Exit Function
        End If
    End If
    
    '----------------------------------------------
    ' 先行で締処理が行われる設定の取得
    '----------------------------------------------
    If CInt(xintPattern) <> P_CON_KENSAKU_SHIME And vstrTuikaKbn = "Normal" And xintRinjiSetteiCnt > 0Then
        If Not afGetPrevShimeSetting(xintPattern _
                                    ,vintShiireHaisoKbn _
                                    ,xstrStartDate _
                                    ,apArrHaiso_Pattern(P_CON_COL_PATTERN_HOLIDAY_SP, vIdx_Pattern) _
                                    ,vHaisoLeadTimeList _
                                    ,vTenpoHolidayList _
                                    ,varrSpecialHolidayList _
                                    ,xarrRinjiSettei _
                                    ,xListRinjiSetteiKbn) Then
            apintResult = P_CON_MEISAI_RESULT_ERROR
            Exit Function
        End If
    End If

    '----------------------------------------------
	'SVM_配送確認カレンダにデータを登録する
    '----------------------------------------------
	xSql = ""
	xSql = xSql & "INSERT INTO SVM_配送確認カレンダ2014 "
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 企業CDL"
	xSql = xSql & "     , 企業名称L"
	xSql = xSql & "     , 仕入先CD"
	xSql = xSql & "     , 仕入先名称"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 店舗名称"
	xSql = xSql & "     , 企業名称R"
	xSql = xSql & "     , 配送ﾊﾟﾀｰﾝCD"
	xSql = xSql & "     , 配送ﾊﾟﾀｰﾝ名称"
    For xIdxIns = 1 To 31  '発注日1～31
	    xSql = xSql & "     , 発注日" & xIdxIns
	Next
    For xIdxIns = 1 To 31  '表示日01～31
        xSql = xSql & "     , 表示日" & Right("0" & CStr(xIdxIns), 2)
	Next
    For xIdxIns = 1 To 31  '表示月01～31
        xSql = xSql & "     , 表示月" & Right("0" & CStr(xIdxIns), 2)
	Next
	xSql = xSql & "     , 選択判定ﾌﾗｸﾞ"
	xSql = xSql & "     , 項目判定ﾌﾗｸﾞ"
	xSql = xSql & "     , 納品日開始日付"
	xSql = xSql & "     , 当日納品区分"
	xSql = xSql & "     , 優先順位"
	xSql = xSql & "     , 祝日1"
	xSql = xSql & "     , 祝日2"
	xSql = xSql & "     , 祝日3"
	xSql = xSql & "     , 祝日4"
	xSql = xSql & "     , 祝日5"
    xSql = xSql & "     , 祝日6"
    xSql = xSql & "     , 祝日7"
    xSql = xSql & "     , 祝日8"
    xSql = xSql & "     , 祝日9"
    xSql = xSql & "     , 祝日10"
	xSql = xSql & "     , ｸﾞﾙｰﾌﾟ判定ｷｰ"
	xSql = xSql & "     , 出力帳票ﾌﾗｸﾞ"
	xSql = xSql & "     , 仕入先判定区分"
    xSql = xSql & "     , 追加配送ﾌﾗｸﾞ"
	xSql = xSql & "     ) "

	'SESSIONID
	xSql = xSql & "VALUES ( ? "
	Call xParameterList.AddVarchar(apstrSessionID, 20)
    
	'作成日時
	xSql = xSql & "     , ? "
	Call xParameterList.AddVarchar(apstrSysDate, 19)

    '企業CD
	xSql = xSql & "     , ? "
    Call xParameterList.AddNumeric(apListTbl(P_CON_COL_TARGET_KIGYO_CD, vIdx_Tenpo), 8, 0)
    
    '企業CDL
	xSql = xSql & "     , ? "
    Call xParameterList.AddNumeric(apListTbl(P_CON_COL_TARGET_KIGYO_CDL, vIdx_Tenpo), 8, 0)
    
    '企業名称L
	xSql = xSql & "     , ? "
    Call xParameterList.AddVarchar(apListTbl(P_CON_COL_TARGET_KIGYO_NML, vIdx_Tenpo), 50)

    '仕入先CD
	xSql = xSql & "     , ? "
    Call xParameterList.AddNumeric(apArrHaiso_Pattern(P_CON_COL_PATTERN_SHIIRE_CD, vIdx_Pattern), 9, 0)

    '仕入先名称
	xSql = xSql & "     , ? "
    If vintShiireHaisoKbn = P_CON_SHIIREHAISO_KBN_SHIIRE Then
        Call xParameterList.AddVarchar(apArrHaiso_Pattern(P_CON_COL_PATTERN_SHIIRE_NM, vIdx_Pattern), 40)
    Else
        Call xParameterList.AddVarchar("(配送)" & apArrHaiso_Pattern(P_CON_COL_PATTERN_SHIIRE_NM, vIdx_Pattern), 40)
    End If

    '店舗CD
	xSql = xSql & "     , ? "
    Call xParameterList.AddNumeric(apListTbl(P_CON_COL_TARGET_TENPO_CD, vIdx_Tenpo), 4, 0)
    
    If (CInt(apintFcMode) = G_CON_FC_MODE_SEE or CInt(apintFcMode) = G_CON_FC_MODE_SER) and xintHyojiTani = P_CON_KENSAKU_SHIIRESAKI_TANI Then
        'ジー・ザーログイン且つ、仕入先単位の場合
        '店舗名称
	    xSql = xSql & "     , ? "
        Call xParameterList.AddVarchar(apListTbl(P_CON_COL_TARGET_TENPO_NM, vIdx_Tenpo) & "(" & apListTbl(P_CON_COL_TARGET_KIGYO_NM, vIdx_Tenpo) & ")", 100)

        '企業名称R
	    xSql = xSql & "     , NULL "
    Else
        '店舗名称
	    xSql = xSql & "     , ? "
        Call xParameterList.AddVarchar(apListTbl(P_CON_COL_TARGET_TENPO_NM, vIdx_Tenpo), 100)

        '企業名称R
	    xSql = xSql & "     , ? "
        Call xParameterList.AddVarchar(apListTbl(P_CON_COL_TARGET_KIGYO_NMR, vIdx_Tenpo), 100)
    End If

    '配送ﾊﾟﾀｰﾝCD
	xSql = xSql & "     , ? "
    Call xParameterList.AddNumeric(apArrHaiso_Pattern(P_CON_COL_PATTERN_HAISO_CD, vIdx_Pattern), 4, 0)

    '配送ﾊﾟﾀｰﾝ名称
	xSql = xSql & "     , ? "
    Call xParameterList.AddVarchar(xHaisoName, 30)

	'発注日1～31
	For xIdxIns = 0 To 30
	    xSql = xSql & "     , ? "
	    If CInt(xintPattern) = P_CON_KENSAKU_SHIME Then
	        '締情報
            Call xParameterList.AddVarchar(xListRinjiSetteiKbn_Shime(xIdxIns), 12)
	    Else
	        '配送情報or配送・締情報
            Call xParameterList.AddVarchar(xListRinjiSetteiKbn(xIdxIns), 12)
	    End If
	Next

	'表示日01～31
	For xIdxIns = 0 To 30
	    If CInt(xintPattern) = P_CON_KENSAKU_SHIME Then
	        '締情報【mm】
	        If Right(xListHacchubiShimejikan(xIdxIns), 2) = "30" Then
	            xSql = xSql & "     , '30' "
	        Else
	            xSql = xSql & "     , '' "
	        End If
	    Else
	        If Left(xListRinjiSetteiKbn(xIdxIns), 1) = "1" Then
	            '臨時で休日設定あり
    	        xSql = xSql & "     , '休' "
	        ElseIf xListRinjiSetteiKbn(xIdxIns) = "0" or xListRinjiSetteiKbn(xIdxIns) = "00" or xListHacchubiShimejikan(xIdxIns) = "99:99" Then
	            '基本で休日設定あり or 締時間設定無し
		        xSql = xSql & "     , '' "
	        Else
	            '通常配送
	            If CInt(xintPattern) = P_CON_KENSAKU_HAISO Then
	                '配送情報【dd】
    	            xSql = xSql & "     , ? "
                    Call xParameterList.AddVarchar(Clng(Right(Left(xListHacchubiShimejikan(xIdxIns), 10), 2)), 4)
	            Else
	                '配送・締情報【hhmm】
    	            xSql = xSql & "     , ? "
                    Call xParameterList.AddVarchar(Clng(Replace(Right(xListHacchubiShimejikan(xIdxIns), 5), ":" ,"")), 4)
	            End If
            End If
	    End If
	Next

	'表示月01～31
	For xIdxIns = 0 To 30
	    If CInt(xintPattern) = P_CON_KENSAKU_SHIME Then
	        '締情報【hh】
	        If Trim(xListHacchubiShimejikan(xIdxIns)) = "" Then
	            xSql = xSql & "     , 0 "
	        Else
	            xSql = xSql & "     , ? "
                Call xParameterList.AddVarchar(Clng(Left(Right(xListHacchubiShimejikan(xIdxIns), 5), 2)), 2)
            End If
        Else
	        If Left(xListRinjiSetteiKbn(xIdxIns), 1) = "1" Then
	            '臨時で休日設定あり
    	        xSql = xSql & "     , 0 "
	        ElseIf xListRinjiSetteiKbn(xIdxIns) = "0" or xListRinjiSetteiKbn(xIdxIns) = "00" or xListHacchubiShimejikan(xIdxIns) = "99:99" Then
	            '基本で休日設定あり or 締時間設定無し
	            xSql = xSql & "     , 0 "
            Else
	            '通常配送
	            If CInt(xintPattern) = P_CON_KENSAKU_HAISO Then
	                '配送情報【MM】
    	            xSql = xSql & "     , ? "
                    Call xParameterList.AddVarchar(Clng(Right(Left(xListHacchubiShimejikan(xIdxIns), 7), 2)), 2)
	            Else
	                '配送・締情報【dd】(納品日との比較のために月まで取得)
    	            xSql = xSql & "     , ? "
                    Call xParameterList.AddVarchar(Clng(Replace(Right(Left(xListHacchubiShimejikan(xIdxIns), 10), 5), "/", "")), 4)
	            End If
            End If
        End If
	Next

	'選択判定ﾌﾗｸﾞ(未使用っぽいので0固定)
    xSql = xSql & "     , 0 "
    
	'項目判定ﾌﾗｸﾞ(未使用っぽいので0固定)
    xSql = xSql & "     , 0 "
    
    '納品日開始日付
    xSql = xSql & "     , ? "
	Call xParameterList.AddVarchar(xstrStartDate, 10)

	'当日納品区分
    xSql = xSql & "     , 0 "

	'優先順位
    xSql = xSql & "     , ? "
    Call xParameterList.AddNumeric(apArrHaiso_Pattern(P_CON_COL_PATTERN_YUSEN, vIdx_Pattern), 5, 0)

	'祝日1～10
	For xIdxIns = 0 To 9
        xSql = xSql & "     , ? "
        Call xParameterList.AddVarchar(apstrHoliday(xIdxIns), 10)
    Next

    'ｸﾞﾙｰﾌﾟ判定ｷｰ(未使用っぽいので0固定)
    xSql = xSql & "     , 0 "

	'出力帳票ﾌﾗｸﾞ
    xSql = xSql & "     , ? "
    Call xParameterList.AddNumeric(xintPattern, 1, 0)
    
    '仕入先判定区分
    xSql = xSql & "     , ? "
    Call xParameterList.AddNumeric(vintShiireHaisoKbn, 1, 0)
    '追加配送ﾌﾗｸﾞ
    If vstrTuikaKbn = "Normal" Then
        '通常配送
        xSql = xSql & "     , 0) "
    Else                
        '追加配送
        xSql = xSql & "     , 1) "
    End If
                
    'INSERT実行
    If Not cfExecSql_Param(xSql, xParameterList, xInsCnt, "afCalendarSQL(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
        Set xParameterList = Nothing
        apintResult = P_CON_MEISAI_RESULT_ERROR
        Exit Function
    End If

    Set xParameterList = Nothing
    

    afInsertCalndarData = True

End Function


Function afGetShiiresakiHacchuDate(ByVal vPublicHolidayKbn _
                                      ,ByVal vNohinbi _
                                      ,ByVal vNormalLeadTime _
                                      ,ByVal vAdditionalLeadTime _
                                      ,ByVal vTenpoHolidayList() _
                                      ,ByVal vSpecialHolidayList() _
                                      ,ByVal vTuikaKbn _
                                      ,ByRef rSpecialHaisoKbn _
                                  ,ByRef rSpecialShimeKbn _
                                  ,ByRef rHacchuDate_Normal _
                                  ,ByVal vstrRinjiHacchubi)
'************************************************************************
'*  関数名      : afGetShiiresakiHacchuDate
'*  機能概要    : 最終発注日を取得する。（仕入先配送ﾊﾟﾀｰﾝ）
'*  引数        : vPublicHolidayKbn     ：祝祭日休業設定
'*              : vNohinbi              ：納品日
'*              : vNormalLeadTime       ：通常配送のﾘｰﾄﾞﾀｲﾑ
'*              : vAdditionalLeadTime   ：追加配送のﾘｰﾄﾞﾀｲﾑ
'*              : vTenpoHolidayList()   ：店休日のリスト
'*              : vSpecialHolidayList() ：特殊休日設定のリスト
'*              : vTuikaKbn             ："Normal"→通常配送　"Add"→追加配送
'*              : rSpecialHaisoKbn      ：臨時設定区分
'*              : rSpecialShimeKbn      ：臨時締時間設定区分
'*              : rHacchuDate_Normal    ：通常配送の発注日（追加配送取得時のみ使用）
'*              : vstrRinjiHacchubi     : 臨時設定発注日("":臨時設定なし、"0000/00/00":休日設定)
'*  戻り値      : 設定有 ：発注日(YYYY/MM/DD)
'*              : 休日   ：99:99
'*              : エラー ：-99
'*  備考        : vbs_order.aspのcfGetShiiresakiHacchuDateTime(_Tuika)を基に
'*              : 発行SQLが少なくなるように作成
'*  更新履歴    : Rev 15.1.20 新規作成(タイムアウトエラー対応) by 森川
'*              : Rev 15.6.10  No.15_010 先付締設定対応 by 安田
'************************************************************************
    Dim xIdx
    Dim xRet
    Dim xRetWeek
    Dim xNohinYobiKbn   '納品日の曜日区分
    Dim xHaisoLeadTime  '取得する配送設定のﾘｰﾄﾞﾀｲﾑ
    
    
    afGetShiiresakiHacchuDate = -99
    
    '1.納品日の曜日区分を取得(日:1 ～ 土:7)
    xNohinYobiKbn = WeekDay(vNohinbi, 1)
    
    '2.指定納品日が店休日でないかチェックする([M_店休日]にデータが存在する場合のみ)
    If cfTryCStr(vTenpoHolidayList(0,0)) <> "9999/99/99" Then
        For xIdx = 0 To UBound(vTenpoHolidayList, 2)
            If cfFormatDateYMD(vTenpoHolidayList(0, xIdx)) = cfFormatDateYMD(vNohinbi) Then
                '納品日が休日設定となっている
                afGetShiiresakiHacchuDate = "99:99"
                rSpecialHaisoKbn = "0"
                Exit Function
            End If
        Next
    End If
    
    If vstrRinjiHacchubi <> "" Then
        Select Case vstrRinjiHacchubi
    Case "0000/00/00"   '休日設定
                afGetShiiresakiHacchuDate = "99:99"
        rSpecialHaisoKbn = "1"
        Exit Function

            Case Else           '臨時配送設定あり
                If vTuikaKbn = "Normal" Then
                    rSpecialHaisoKbn = "2" & vstrRinjiHacchubi
                    afGetShiiresakiHacchuDate = vstrRinjiHacchubi
                Else
                    '※追加配送設定取得時は空白表示
                    afGetShiiresakiHacchuDate = "99:99"
                    rSpecialHaisoKbn = "0"
                   rSpecialShimeKbn = ""
                    Exit Function
                End If
        End Select
    Else
        If CInt(vPublicHolidayKbn) = 1 Then
            '3-2.祝祭日かチェック（祝祭日休業設定が休業の場合のみ祝祭日を格納した配列のデータと比較）
            If afCheckIsPublicHoliDay(vNohinbi) Then
                '納品日が祝祭日
                afGetShiiresakiHacchuDate = "99:99"
                rSpecialHaisoKbn = "1"
                Exit Function
            End If
            
        End If
    
        '3-3.納品日が特殊休日に該当するかチェック([M_配送休日設定]にデータが存在する場合のみ)
        If cfTryCInt(vSpecialHolidayList(0,0), -99) <> -99 Then
            '引数の納品日が第何曜日か取得
            xRetWeek = cfGetMonthWeekNumber(vNohinbi)
            
            For xIdx = 0 To UBound(vSpecialHolidayList, 2)
                If CInt(vSpecialHolidayList(0, xIdx)) = CInt(xRetWeek) And CInt(vSpecialHolidayList(1, xIdx)) = CInt(xNohinYobiKbn) Then
                    '第何曜日と曜日が納品日と一致した場合→納品日が休日設定となっている
                    afGetShiiresakiHacchuDate = "99:99"
                    rSpecialHaisoKbn = "1"
                    Exit Function
                End If
            Next
        End If
        
        '3-4.引数の配送設定情報のﾘｰﾄﾞﾀｲﾑから発注日を取得
        If vTuikaKbn = "Normal" Then
            xHaisoLeadTime = CInt(vNormalLeadTime)
        Else
            xHaisoLeadTime = CInt(vAdditionalLeadTime)
        End If
        
        If xHaisoLeadTime = -1 Then
            '休日設定
            afGetShiiresakiHacchuDate = "99:99"
            rSpecialHaisoKbn = "0"
            Exit Function
        Else
            '通常設定
            afGetShiiresakiHacchuDate = cfFormatDateYMD(DateAdd("d", xHaisoLeadTime * -1, vNohinbi))
            rSpecialHaisoKbn = "0" & afGetShiiresakiHacchuDate
            If vTuikaKbn = "Add" Then
                '※追加配送設定取得時→臨時締時間設定を取得できるように通常配送の発注日も取得する
                rHacchuDate_Normal = cfFormatDateYMD(DateAdd("d", CInt(vNormalLeadTime) * -1, vNohinbi))
            End If
        End If
    End If
End Function

Function afGetShiiresakiHacchuDateTime(ByVal vKigyoCD _
                                      ,ByVal vTenpoCD _
                                      ,ByVal vShiiresakiCD _
                                      ,ByVal vEigyoshoCD _
                                      ,ByVal vHaisoPatternCD _
                                      ,ByVal vTuikaKbn _
                                      ,ByRef rSpecialHaisoKbn _
                                      ,ByRef rSpecialShimeKbn _
                                      ,ByVal vHacchuDate _
                                      ,ByVal vHacchuDate_Normal)
'************************************************************************
'*  関数名      : afGetShiiresakiHacchuDateTime
'*  機能概要    : 最終発注日締時間を取得する。（仕入先配送ﾊﾟﾀｰﾝ）
'*  引数        : vKigyo                ：企業CD
'*              : vTenpoCD              ：店舗CD
'*              : vShiiresakiCD         ：仕入先CD
'*              : vEigyoshoCD           ：営業所CD
'*              : vHaisoPatternCD       ：配送パターンCD
'*              : vTuikaKbn             ："Normal"→通常配送　"Add"→追加配送
'*              : rSpecialHaisoKbn      ：臨時設定区分
'*              : rSpecialShimeKbn      ：臨時締時間設定区分
'*              : vHacchuDate           ：発注日
'*              : vHacchuDate_Normal    ：通常配送の発注日（追加配送取得時のみ使用）
'*  戻り値      : 設定有 ：発注締時間(YYYY/MM/DD hh:mm)
'*              : 休日   ：99:99
'*              : エラー ：-99
'*  備考        : vbs_order.aspのcfGetShiiresakiHacchuDateTime(_Tuika)を基に
'*              : 発行SQLが少なくなるように作成
'*  更新履歴    : Rev 15.1.20 新規作成(タイムアウトエラー対応) by 森川
'*              : Rev 15.6.10  No.15_010 先付締設定対応 by 安田
'************************************************************************
    Dim xRet

    afGetShiiresakiHacchuDateTime = -99

    '4.発注日の締時間を取得
    If vTuikaKbn = "Normal" Then
        xRet = apobjOrder.cfGetShiireShimeTime(vKigyoCD, _
                                               vTenpoCD, _
                                               vShiiresakiCD, _
                                               vEigyoshoCD, _
                                               vHaisoPatternCD, _
                                               vHacchuDate, _
                                               rSpecialShimeKbn)
    Else
        '※追加配送設定取得時も臨時設定の有無を確認するため、まず通常配送の締時間を取得する
        xRet = apobjOrder.cfGetShiireShimeTime(vKigyoCD, _
                                               vTenpoCD, _
                                               vShiiresakiCD, _
                                               vEigyoshoCD, _
                                               vHaisoPatternCD, _
                                               vHacchuDate_Normal, _
                                               rSpecialShimeKbn)
    End If
    
    Select Case xRet
    Case SQL_NG     'エラー
        afGetShiiresakiHacchuDateTime = -99
        Exit Function
                
    Case ""         'データ無し
        afGetShiiresakiHacchuDateTime = "99:99"
        rSpecialShimeKbn = "0"
        Exit Function
    Case Else
        If vTuikaKbn = "Normal" Then
            afGetShiiresakiHacchuDateTime = vHacchuDate & " " & xRet  'YYYY/MM/DD hh:mm
            rSpecialShimeKbn = rSpecialShimeKbn & xRet
        Else
            '※追加配送設定取得時は臨時締時間有なら空白表示
            If rSpecialShimeKbn = 2 Then
                afGetShiiresakiHacchuDateTime = "99:99"
                rSpecialHaisoKbn = "0"
                rSpecialShimeKbn = ""
                Exit Function
            End If
        End If
    End Select
    
    '追加配送の締時間を取得（追加配送設定取得時のみ）
    If vTuikaKbn = "Add" Then
        '臨時締時間設定区分をリセット
        rSpecialShimeKbn = ""
        
        xRet = apobjOrder.cfGetShiireShimeTime_Tuika(vKigyoCD, _
                                    	             vTenpoCD, _
                                    	             vShiiresakiCD, _
                                    	             vEigyoshoCD, _
                                    	             vHaisoPatternCD, _
                                    	             vHacchuDate, _
                                    	             rSpecialShimeKbn)
        
        Select Case xRet
        Case SQL_NG     'エラー
            afGetShiiresakiHacchuDateTime = -99
            Exit Function
                    
        Case ""         'データ無し
            afGetShiiresakiHacchuDateTime = "99:99"
            rSpecialShimeKbn = "0"
        
        Case Else
            afGetShiiresakiHacchuDateTime = vHacchuDate & " " & xRet  'YYYY/MM/DD hh:mm
            rSpecialShimeKbn = rSpecialShimeKbn & xRet
        End Select
        
    End If
End Function

Function afGetHaisobumonHacchuDate(ByVal vPublicHolidayKbn _
                                      ,ByVal vNohinbi _
                                      ,ByVal vNormalLeadTime _
                                      ,ByVal vAdditionalLeadTime _
                                      ,ByVal vTenpoHolidayList() _
                                      ,ByVal vSpecialHolidayList() _
                                      ,ByVal vTuikaKbn _
                                      ,ByRef rSpecialHaisoKbn _
                                  ,ByRef rSpecialShimeKbn _
                                  ,ByRef rHacchuDate_Normal _
                                  ,ByVal vstrRinjiHacchubi)
'************************************************************************
'*  関数名      : afGetHaisobumonHacchuDate
'*  機能概要    : 最終発注日を取得する。（配送部門配送ﾊﾟﾀｰﾝ）
'*  引数        : vPublicHolidayKbn     ：祝祭日休業設定
'*              : vNohinbi              ：納品日
'*              : vNormalLeadTime       ：通常配送のﾘｰﾄﾞﾀｲﾑ
'*              : vAdditionalLeadTime   ：追加配送のﾘｰﾄﾞﾀｲﾑ
'*              : vTenpoHolidayList()   ：店休日のリスト
'*              : vSpecialHolidayList() ：特殊休日設定のリスト
'*              : vTuikaKbn             ："Normal"→通常配送　"Add"→追加配送
'*              : rSpecialHaisoKbn      ：臨時設定区分
'*              : rSpecialShimeKbn      ：臨時締時間設定区分
'*              : rHacchuDate_Normal    ：通常配送の発注日（追加配送取得時のみ使用）
'*              : vstrRinjiHacchubi     : 臨時設定発注日("":臨時設定なし、"0000/00/00":休日設定)
'*  戻り値      : 設定有 ：発注日(YYYY/MM/DD)
'*              : 休日   ：99:99
'*              : エラー ：-99
'*  備考        : vbs_order.aspのcfGetHaisobumonHacchuDateTime(_Tuika)を基に
'*              : 発行SQLが少なくなるように作成
'*  更新履歴    : Rev 15.1.20 新規作成(タイムアウトエラー対応) by 森川
'*              : Rev 15.6.10  No.15_010 先付締設定対応 by 安田
'************************************************************************
    Dim xIdx
    Dim xRet
    Dim xRetWeek
    Dim xNohinYobiKbn   '納品日の曜日区分
    Dim xHaisoLeadTime  '取得する配送設定のﾘｰﾄﾞﾀｲﾑ
    
    
    afGetHaisobumonHacchuDate = -99
    
    '1.納品日の曜日区分を取得(日:1 ～ 土:7)
    xNohinYobiKbn = WeekDay(vNohinbi, 1)
    
    '2.指定納品日が店休日でないかチェックする([M_店休日]にデータが存在する場合のみ)
    If cfTryCStr(vTenpoHolidayList(0,0)) <> "9999/99/99" Then
        For xIdx = 0 To UBound(vTenpoHolidayList,2)
            If cfFormatDateYMD(vTenpoHolidayList(0,xIdx)) = cfFormatDateYMD(vNohinbi) Then
                '納品日が休日設定となっている
                afGetHaisobumonHacchuDate = "99:99"
                rSpecialHaisoKbn = "0"
                Exit Function
            End If
        Next
    End If
    
    If vstrRinjiHacchubi <> "" Then
        Select Case vstrRinjiHacchubi
    Case "0000/00/00"   '休日設定
                afGetHaisobumonHacchuDate = "99:99"
        rSpecialHaisoKbn = "1"
        Exit Function
            Case Else           '臨時配送設定あり
                If vTuikaKbn = "Normal" Then
                    rSpecialHaisoKbn = "2" & vstrRinjiHacchubi
                    afGetHaisobumonHacchuDate = vstrRinjiHacchubi
                Else
                    '※追加配送設定取得時は空白表示
                    afGetHaisobumonHacchuDate = "99:99"
                    rSpecialHaisoKbn = "0"
                    rSpecialShimeKbn = ""
                    Exit Function
                End If
        End Select
    Else
        If CInt(vPublicHolidayKbn) = 1 Then
            '3-2.祝祭日かチェック（祝祭日休業設定が休業の場合のみ祝祭日を格納した配列のデータと比較）
            If afCheckIsPublicHoliDay(vNohinbi) Then
                '納品日が祝祭日
                afGetHaisobumonHacchuDate = "99:99"
                rSpecialHaisoKbn = "1"
                Exit Function
            End If
            
        End If
    

        '3-3.納品日が特殊休日に該当するかチェック([M_配送部門用配送休日設定]にデータが存在する場合のみ)
        If cfTryCInt(vSpecialHolidayList(0,0), -99) <> -99 Then
            '引数の納品日が第何曜日か取得
            xRetWeek = cfGetMonthWeekNumber(vNohinbi)
            
            For xIdx = 0 To UBound(vSpecialHolidayList, 2)
                If CInt(vSpecialHolidayList(0, xIdx)) = CInt(xRetWeek) And CInt(vSpecialHolidayList(1, xIdx)) = CInt(xNohinYobiKbn) Then
                    '第何曜日と曜日が納品日と一致した場合→納品日が休日設定となっている
                    afGetHaisobumonHacchuDate = "99:99"
                    rSpecialHaisoKbn = "1"
                    Exit Function
                End If
            Next
        End If
        
        '3-4.引数の配送設定情報のﾘｰﾄﾞﾀｲﾑから発注日を取得
        If vTuikaKbn = "Normal" Then
            xHaisoLeadTime = CInt(vNormalLeadTime)
        Else
            xHaisoLeadTime = CInt(vAdditionalLeadTime)
        End If
        
        If xHaisoLeadTime = -1 Then
            '休日設定
            afGetHaisobumonHacchuDate = "99:99"
            rSpecialHaisoKbn = "0"
            Exit Function
        Else
            '通常設定
            afGetHaisobumonHacchuDate = cfFormatDateYMD(DateAdd("d", xHaisoLeadTime * -1, vNohinbi))
            rSpecialHaisoKbn = "0" & afGetHaisobumonHacchuDate
            If vTuikaKbn = "Add" Then
                '※追加配送設定取得時→臨時締時間設定を取得できるように通常配送の発注日も取得する
                rHacchuDate_Normal = cfFormatDateYMD(DateAdd("d", CInt(vNormalLeadTime) * -1, vNohinbi))
            End If

        End If
    End If

End Function

Function afGetHaisobumonHacchuDateTime(ByVal vKigyoCD _
                                      ,ByVal vTenpoCD _
                                      ,ByVal vHaisoBumonCD _
                                      ,ByVal vChikuCD _
                                      ,ByVal vHaisoPatternCD _
                                      ,ByVal vTuikaKbn _
                                      ,ByRef rSpecialHaisoKbn _
                                      ,ByRef rSpecialShimeKbn _
                                      ,ByVal vHacchuDate _
                                      ,ByVal vHacchuDate_Normal)
'************************************************************************
'*  関数名      : afGetHaisobumonHacchuDateTime
'*  機能概要    : 最終発注日締時間を取得する。（配送部門配送ﾊﾟﾀｰﾝ）
'*  引数        : vKigyo                ：企業CD
'*              : vTenpoCD              ：店舗CD
'*              : vHaisoBumonCD         ：配送部門CD
'*              : vChikuCD              ：地区CD
'*              : vHaisoPatternCD       ：配送パターンCD
'*              : vTuikaKbn             ："Normal"→通常配送　"Add"→追加配送
'*              : rSpecialHaisoKbn      ：臨時設定区分
'*              : rSpecialShimeKbn      ：臨時締時間設定区分
'*              : vHacchuDate           ：発注日
'*              : vHacchuDate_Normal    ：通常配送の発注日（追加配送取得時のみ使用）
'*  戻り値      : 発注締時間(YYYY/MM/DD hh:mm)
'*              : 休日   ：99:99
'*              : エラー ：-99
'*  備考        : vbs_order.aspのcfGetHaisobumonHacchuDateTime(_Tuika)を基に
'*              : 発行SQLが少なくなるように作成
'*  更新履歴    : Rev 15.1.20 新規作成(タイムアウトエラー対応) by 森川
'*              : Rev 15.6.10  No.15_010 先付締設定対応 by 安田
'************************************************************************
    Dim xIdx
    Dim xRet
    Dim xRetWeek
    Dim xNohinYobiKbn   '納品日の曜日区分
    Dim xHaisoLeadTime  '取得する配送設定のﾘｰﾄﾞﾀｲﾑ


    afGetHaisobumonHacchuDateTime = -99
    
    '4.発注日の締時間を取得
    If vTuikaKbn = "Normal" Then
        xRet = apobjOrder.cfGetHaisoShimeTime(vKigyoCD, _
                                              vTenpoCD, _
                                              vHaisoBumonCD, _
                                              vHaisoPatternCD, _
                                              vHacchuDate, _
                                              rSpecialShimeKbn)
    Else
        '※追加配送設定取得時も臨時設定の有無を確認するため、まず通常配送の締時間を取得する
        xRet = apobjOrder.cfGetHaisoShimeTime(vKigyoCD, _
                                              vTenpoCD, _
                                              vHaisoBumonCD, _
                                              vHaisoPatternCD, _
                                              vHacchuDate_Normal, _
                                              rSpecialShimeKbn)
    End If
    
    Select Case xRet
    Case SQL_NG     'エラー
        afGetHaisobumonHacchuDateTime = -99
        Exit Function
                
    Case ""         'データ無し
        afGetHaisobumonHacchuDateTime = "99:99"
        rSpecialShimeKbn = "0"
    
    Case Else
        If vTuikaKbn = "Normal" Then
            afGetHaisobumonHacchuDateTime = vHacchuDate & " " & xRet  'YYYY/MM/DD hh:mm
            rSpecialShimeKbn = rSpecialShimeKbn & xRet
        Else
            '※追加配送設定取得時は臨時締時間有なら空白表示
            If rSpecialShimeKbn = 2 Then
                afGetHaisobumonHacchuDateTime = "99:99"
                rSpecialHaisoKbn = "0"
                rSpecialShimeKbn = ""
                Exit Function
            End If
        End If
    End Select
    
    '追加配送の締時間を取得（追加配送設定取得時のみ）
    If vTuikaKbn = "Add" Then
        '臨時締時間設定区分をリセット
        rSpecialShimeKbn = ""
        
        xRet = apobjOrder.cfGetHaisoShimeTime_Tuika(vKigyoCD, _
                                                    vTenpoCD, _
                                                    vHaisoBumonCD, _
                                                    vHaisoPatternCD, _
                                                    vHacchuDate, _
                                                    rSpecialShimeKbn)
        Select Case xRet
        Case SQL_NG     'エラー
            afGetHaisobumonHacchuDateTime = -99
            Exit Function
                    
        Case ""         'データ無し
            afGetHaisobumonHacchuDateTime = "99:99"
            rSpecialShimeKbn = "0"
        
        Case Else
            afGetHaisobumonHacchuDateTime = vHacchuDate & " " & xRet  'YYYY/MM/DD hh:mm
            rSpecialShimeKbn = rSpecialShimeKbn & xRet
        End Select
    End If


End Function

Function afGetPrevShimeSetting(ByVal vintPattern _
                              ,ByVal vintShiireHaisoKbn _
                              ,ByVal vstrStartDate _
                              ,ByVal vintPublicHolidayKbn _
                              ,ByVal varrHaisoLeadTimeList() _
                              ,ByVal varrTenpoHolidayList() _
                              ,ByVal varrSpecialHolidayList() _
                              ,ByVal varrRinjiSettei() _
                              ,ByRef rarrHacchubiList())
'************************************************************************
'*  関数名      : Function afGetPrevShimeSetting()
'*  機能概要    : 先行で締処理が行われる設定の取得
'*  引数        : ByVal vintPattern              : 表示ﾊﾟﾀｰﾝ
'*              : vintShiireHaisoKbn             ：0→仕入先データ　1→配送部門データ
'*              : ByVal vstrStartDate            : 納品日(開始日)
'*              : ByVal vintPublicHolidayKbn     ：祝祭日休業設定
'*              : ByVal varrHaisoLeadTimeList()  ：通常配送のﾘｰﾄﾞﾀｲﾑ
'*              : ByVal varrTenpoHolidayList()   ：店休日のリスト
'*              : ByVal varrSpecialHolidayList() ：特殊休日設定のリスト
'*              : ByVal varrRinjiSettei()        : 臨時設定配列
'*              : ByRef rarrHacchubiList         : 発注日配列
'*  戻り値      : True:正常終了、False：異常終了
'*  備考        :
'*  更新履歴    : Rev 15.6.10  No.15_010 先付締設定対応 by 安田
'************************************************************************
	Dim xPrevShimeIdx
	Dim xHaisoIdx
	Dim xIdx
	Dim xIdxRinji
	Dim xDayCnt            '先付締設定されている日のカウント
	Dim xMinHacchuday      '対象期間後の臨時配送設定最小発注日
	Dim xarrPrevShimeDate()'先付している納品日・発注日配列
	Dim xPrevHacchuDate    '前日(前回)発注日
	Dim xNohinYobiIdx
	Dim xNohinDate
	Dim xRetVal
	Dim xHaisoKbn
	Dim xShimeKbn
	Dim xstrRinjiHacchubi
	Dim xstrDummyHacchuDate

    afGetPrevShimeSetting = False

	xMinHacchuday = "9999/99/99"
    '----------------------------------------------
    ' 対象期間後の直近発注日臨時設定を取得
    '----------------------------------------------
    For xIdxRinji = 0 To Ubound(varrRinjiSettei,2)
        If varrRinjiSettei(0, xIdxRinji) > cfFormatDateYMD(DateAdd("d", 30, vstrStartDate)) Then
            If varrRinjiSettei(1, xIdxRinji) < xMinHacchuday And varrRinjiSettei(2, xIdxRinji) = "1" Then
                 xMinHacchuday = varrRinjiSettei(1, xIdxRinji)
            End If
        End If
    Next

    '----------------------------------------------
    ' 対象期間後の直近発注日通常設定を取得（最大31日間）
    '----------------------------------------------
    For xIdx = 1 To 31
	    xHaisoKbn = 0
	    xShimeKbn = 0
	    xstrRinjiHacchubi = ""

	    xNohinDate = cfFormatDateYMD(DateAdd("d",30 + xIdx, xstrStartDate))
	    '納品日の曜日Indexを取得(日:0 ～ 土:6)
        xNohinYobiIdx = CInt(WeekDay(xNohinDate, 1)) -1

        '臨時設定されている納品日かチェック
        For xIdxRinji = 0 To Ubound(varrRinjiSettei,2)
            If xNohinDate = varrRinjiSettei(0, xIdxRinji) Then
                 xstrRinjiHacchubi = "0000/00/00"
                 Exit For
            End If
        Next

        '臨時設定でない場合、配送基本から発注日取得
        If xstrRinjiHacchubi = "" Then
            If vintShiireHaisoKbn = P_CON_SHIIREHAISO_KBN_SHIIRE Then
                '仕入先
                xRetVal = afGetShiiresakiHacchuDate( _
                                                    vintPublicHolidayKbn _
                                                   ,xNohinDate _
                                                   ,varrHaisoLeadTimeList(xNohinYobiIdx,0) _
                                                   ,"" _
                                                   ,varrTenpoHolidayList _
                                                   ,varrSpecialHolidayList _
                                                   ,"Normal" _
                                                   ,xHaisoKbn _
                                                   ,xShimeKbn _
                                                   ,xstrDummyHacchuDate _
                                                   ,xstrRinjiHacchubi)
            Else
            '配送部門
                xRetVal = afGetHaisobumonHacchuDate( _
                                                   vintPublicHolidayKbn _
                                                   ,xNohinDate _
                                                   ,varrHaisoLeadTimeList(xNohinYobiIdx,0) _
                                                   ,"" _
                                                   ,varrTenpoHolidayList _
                                                   ,varrSpecialHolidayList _
                                                   ,"Normal" _
                                                   ,xHaisoKbn _
                                                   ,xShimeKbn _
                                                   ,xstrDummyHacchuDate _
                                                   ,xstrRinjiHacchubi)
             End If

            If xRetVal = -99 Then
                '取得エラー
                apintResult = P_CON_MEISAI_RESULT_ERROR
                Set xParameterList = Nothing
                Exit Function
            Else
                If xRetVal <> "99:99" Then
                    If Right(xHaisoKbn,10) < Right(xMinHacchuday,10) Then
                        xMinHacchuday = xHaisoKbn
                    End If
                    xMinHacchuday = afFormatHacchuDate(vintPattern, 2 , xMinHacchuday)
                    Exit For
                End If
            End If
        End If
    Next

    '----------------------------------------------
    ' 先付締設定されている日(逆転している日)を取得
    '----------------------------------------------
    xDayCnt = 0
    xPrevHacchuDate = afFormatHacchuDate(vintPattern, 0 , "0000/00/00")
    For xHaisoIdx = 0 to 30
	    If Left(rarrHacchubiList(xHaisoIdx), 1) <> "1" And rarrHacchubiList(xHaisoIdx) <> "00"And rarrHacchubiList(xHaisoIdx) <> "0" Then
	        '前日（前回）の発注日と逆転している納品日・発注日を取得
	        If Right(xPrevHacchuDate,10) > Right(rarrHacchubiList(xHaisoIdx), 10) Then
	            Redim Preserve xarrPrevShimeDate(1, xDayCnt)
	            xarrPrevShimeDate(0, xDayCnt) = cfFormatDateYMD(DateAdd("d", xHaisoIdx, vstrStartDate))
	            xarrPrevShimeDate(1, xDayCnt) = rarrHacchubiList(xHaisoIdx)
	            xDayCnt = xDayCnt + 1
	        End If
           xPrevHacchuDate = rarrHacchubiList(xHaisoIdx)
	    End If
	Next

    If Right(xMinHacchuday,10) <> "9999/99/99" Then
        '対象期間後に臨時配送設定がある場合、
        '対象期間最終日が先付締設定されている日(逆転している日)かどうか判断する
         If Right(xPrevHacchuDate,10) > Right(xMinHacchuday, 10) Then
             Redim Preserve xarrPrevShimeDate(1, xDayCnt)
             xarrPrevShimeDate(0, xDayCnt) = "9999/99/99"
             xarrPrevShimeDate(1, xDayCnt) = xMinHacchuday
             xDayCnt = xDayCnt + 1
         End If
    End If

    If xDayCnt = 0 Then
        afGetPrevShimeSetting = True
        Exit Function
    End If

    '----------------------------------------------
    ' 先行で締処理が行われる日を取得
    '----------------------------------------------
    For xPrevShimeIdx = 0 to Ubound(xarrPrevShimeDate, 2)
	    For xHaisoIdx = 0 To 30
    	    If xarrPrevShimeDate(0, xPrevShimeIdx) = cfFormatDateYMD(DateAdd("d", xHaisoIdx, vstrStartDate)) Then
	            Exit For
	        End If

            If Right(xarrPrevShimeDate(1, xPrevShimeIdx), 10) < Right(rarrHacchubiList(xHaisoIdx), 10) Then
	            rarrHacchubiList(xHaisoIdx) = afFormatHacchuDate(vintPattern, 3 , rarrHacchubiList(xHaisoIdx))
	        End If
	    Next
	Next

    afGetPrevShimeSetting = True
End Function


Function afGetShiiresakiSpecialHaisoPattern(ByVal vlngShiiresakiCD _
                                          , ByVal vstrStartNouhinDate _
                                          , ByVal vintHaisoPatternCD _
                                          , ByVal vintEigyoshoCD _
                                          , ByVal vintTenpoCD _
                                          , ByVal vlngKigyoCD _
                                          , ByRef rarrSpecialHaiso _
                                          , ByRef rintSpecialHaisoCnt )
'************************************************************************
'*  関数名      : afGetShiiresakiSpecialHaisoPattern
'*  機能概要    : 臨時配送設定の取得（仕入先）
'*  引数        : ByVal vlngShiiresakiCD       ：仕入先CD(IN)
'*              : ByVal vstrStartNouhinDate    ：対象期間開始日(IN)
'*              : ByVal vintHaisoPatternCD     ：配送ﾊﾟﾀｰﾝCD(IN)
'*              : ByVal vintEigyoshoCD         ：営業所CD(IN)
'*              : ByVal vintTenpoCD            ：店舗CD(IN)
'*              : ByVal vlngKigyoCD            ：企業CD(IN)
'*              : ByRef rarrSpecialHaiso       ：臨時設定格納配列(OUT)
'*              : ByRef rintSpecialHaisoCnt    ：臨時設定取得件数(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.6.10  No.15_010 先付締設定対応 by 安田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt

    Set xParameterList = New ParameterList
    
    afGetShiiresakiSpecialHaisoPattern = False

    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & "     [日付]"
    xSql = xSql & "   , [発注日]"
    xSql = xSql & "   , [休日区分]"
    xSql = xSql & " FROM [M_仕入先ｶﾚﾝﾀﾞ] "
    xSql = xSql & " WHERE [仕入先CD] = ? "
    xSql = xSql & "   AND [日付] >= ? "
    xSql = xSql & "   AND [日付] <= ? "
    xSql = xSql & "   AND [配送ﾊﾟﾀｰﾝCD] IN( ?, 99999) "
    xSql = xSql & "   AND [営業所CD] IN(?, 0) "
    xSql = xSql & "   AND [店舗CD] IN(?, 0) "
    xSql = xSql & "   AND [企業CD] IN(?, 0) "
    Call xParameterList.AddNumeric(vlngShiiresakiCD, 8, 0)
    Call xParameterList.AddVarchar(vstrStartNouhinDate, 10)
    Call xParameterList.AddVarchar(Format(DateAdd("d", 61, vstrStartNouhinDate), "yyyy/mm/dd"), 10)
    Call xParameterList.AddNumeric(vintHaisoPatternCD, 8, 0)
    Call xParameterList.AddNumeric(vintEigyoshoCD, 4, 0)
    Call xParameterList.AddNumeric(vintTenpoCD, 4, 0)
    Call xParameterList.AddNumeric(vlngKigyoCD, 8, 0)
    xSql = xSql & "   AND NOT EXISTS( "
    xSql = xSql & "     SELECT * "
    xSql = xSql & "     FROM   [M_仕入先ｶﾚﾝﾀﾞ] TMP "
    xSql = xSql & "     WHERE TMP.[仕入先CD] = ? "
    xSql = xSql & "       AND TMP.[配送ﾊﾟﾀｰﾝCD] IN( ?, 99999) "
    xSql = xSql & "       AND TMP.[営業所CD] IN(?, 0) "
    xSql = xSql & "       AND TMP.[店舗CD] IN(?, 0) "
    xSql = xSql & "       AND TMP.[企業CD] IN(?, 0) "
    Call xParameterList.AddNumeric(vlngShiiresakiCD, 8, 0)
    Call xParameterList.AddNumeric(vintHaisoPatternCD, 8, 0)
    Call xParameterList.AddNumeric(vintEigyoshoCD, 4, 0)
    Call xParameterList.AddNumeric(vintTenpoCD, 4, 0)
    Call xParameterList.AddNumeric(vlngKigyoCD, 8, 0)
    xSql = xSql & "       AND TMP.[日付] = M_仕入先ｶﾚﾝﾀﾞ.[日付] "
    xSql = xSql & "       AND TMP.[店舗CD] > M_仕入先ｶﾚﾝﾀﾞ.[店舗CD]"
    xSql = xSql & "   ) "
    xSql = xSql & "   AND NOT EXISTS( "
    xSql = xSql & "     SELECT * "
    xSql = xSql & "     FROM   [M_仕入先ｶﾚﾝﾀﾞ] TMP "
    xSql = xSql & "     WHERE TMP.[仕入先CD] = ? "
    xSql = xSql & "       AND TMP.[配送ﾊﾟﾀｰﾝCD] IN( ?, 99999) "
    xSql = xSql & "       AND TMP.[営業所CD] IN(?, 0) "
    xSql = xSql & "       AND TMP.[企業CD] IN(?, 0) "
    Call xParameterList.AddNumeric(vlngShiiresakiCD, 8, 0)
    Call xParameterList.AddNumeric(vintHaisoPatternCD, 8, 0)
    Call xParameterList.AddNumeric(vintEigyoshoCD, 4, 0)
    Call xParameterList.AddNumeric(vlngKigyoCD, 8, 0)
    xSql = xSql & "       AND TMP.[日付] = M_仕入先ｶﾚﾝﾀﾞ.[日付] "
    xSql = xSql & "       AND TMP.[営業所CD] > M_仕入先ｶﾚﾝﾀﾞ.[営業所CD] "
    xSql = xSql & "       AND TMP.[店舗CD] = M_仕入先ｶﾚﾝﾀﾞ.[店舗CD]"
    xSql = xSql & "   ) "
    xSql = xSql & "   AND NOT EXISTS( "
    xSql = xSql & "     SELECT * "
    xSql = xSql & "     FROM   [M_仕入先ｶﾚﾝﾀﾞ] TMP "
    xSql = xSql & "     WHERE TMP.[仕入先CD] = ? "
    xSql = xSql & "       AND TMP.[配送ﾊﾟﾀｰﾝCD] IN( ?, 99999) "
    xSql = xSql & "       AND TMP.[企業CD] IN(?, 0) "
    Call xParameterList.AddNumeric(vlngShiiresakiCD, 8, 0)
    Call xParameterList.AddNumeric(vintHaisoPatternCD, 8, 0)
    Call xParameterList.AddNumeric(vlngKigyoCD, 8, 0)
    xSql = xSql & "       AND TMP.[日付] = M_仕入先ｶﾚﾝﾀﾞ.[日付] "
    xSql = xSql & "       AND TMP.[企業CD] > M_仕入先ｶﾚﾝﾀﾞ.[企業CD] "
    xSql = xSql & "       AND TMP.[店舗CD] = M_仕入先ｶﾚﾝﾀﾞ.[店舗CD]"
    xSql = xSql & "       AND TMP.[営業所CD] = M_仕入先ｶﾚﾝﾀﾞ.[営業所CD] "
    xSql = xSql & "   ) "
    xSql = xSql & "   AND NOT EXISTS( "
    xSql = xSql & "     SELECT * "
    xSql = xSql & "     FROM   [M_仕入先ｶﾚﾝﾀﾞ] TMP "
    xSql = xSql & "     WHERE TMP.[仕入先CD] = ? "
    xSql = xSql & "       AND TMP.[配送ﾊﾟﾀｰﾝCD] IN( ?, 99999) "
    Call xParameterList.AddNumeric(vlngShiiresakiCD, 8, 0)
    Call xParameterList.AddNumeric(vintHaisoPatternCD, 8, 0)
    xSql = xSql & "       AND TMP.[日付] = M_仕入先ｶﾚﾝﾀﾞ.[日付]"
    xSql = xSql & "       AND TMP.[配送ﾊﾟﾀｰﾝCD] < M_仕入先ｶﾚﾝﾀﾞ.[配送ﾊﾟﾀｰﾝCD] "
    xSql = xSql & "       AND TMP.[店舗CD] = M_仕入先ｶﾚﾝﾀﾞ.[店舗CD] "
    xSql = xSql & "       AND TMP.[営業所CD] = M_仕入先ｶﾚﾝﾀﾞ.[営業所CD] "
    xSql = xSql & "       AND TMP.[企業CD] = M_仕入先ｶﾚﾝﾀﾞ.[企業CD]"
    xSql = xSql & "   ) "
    xSql = xSql & "   ORDER BY [日付]"

    'SQL実行
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, rintSpecialHaisoCnt, rarrSpecialHaiso, "afGetShiiresakiSpecialHaisoPattern(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
   afGetShiiresakiSpecialHaisoPattern = True
End Function

Function afGetHaisoBumonSpecialHaisoPattern(ByVal vintHaisoBumonCD _
                                          , ByVal vstrStartNouhinDate _
                                          , ByVal vintHaisoPatternCD _
                                          , ByVal vintChikuCD _
                                          , ByVal vintTenpoCD _
                                          , ByVal vlngKigyoCD _
                                          , ByRef rarrSpecialHaiso _
                                          , ByRef rintSpecialHaisoCnt )
'************************************************************************
'*  関数名      : afGetHaisoBumonSpecialHaisoPattern
'*  機能概要    : 臨時配送設定の取得（配送部門）
'*  引数        : ByVal vintHaisoBumonCD       ：配送部門CD(IN)
'*              : ByVal vstrStartNouhinDate    ：対象期間開始日(IN)
'*              : ByVal vintHaisoPatternCD     ：配送ﾊﾟﾀｰﾝCD(IN)
'*              : ByVal vintChikuCD            ：地区CD(IN)
'*              : ByVal vintTenpoCD            ：店舗CD(IN)
'*              : ByVal vlngKigyoCD            ：企業CD(IN)
'*              : ByRef rarrSpecialHaiso       ：臨時設定格納配列(OUT)
'*              : ByRef rintSpecialHaisoCnt    ：臨時設定取得件数(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.6.10  No.15_010 先付締設定対応 by 安田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt

    Set xParameterList = New ParameterList

    afGetHaisoBumonSpecialHaisoPattern = False

    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & "     [納品日]"
    xSql = xSql & "   , [発注日]"
    xSql = xSql & "   , CASE WHEN [発注日] = '' "
    xSql = xSql & "          THEN 0"
    xSql = xSql & "          ELSE 1 END AS [休日区分]"
    xSql = xSql & " FROM [M_配送ｶﾚﾝﾀﾞ] "
    xSql = xSql & " WHERE [配送部門CD] = ? "
    xSql = xSql & "   AND [納品日] >= ? "
    xSql = xSql & "   AND [納品日] <= ? "
    xSql = xSql & "   AND [配送ﾊﾟﾀｰﾝCD] IN( ?, 99999) "
    xSql = xSql & "   AND [地区CD] IN(?, 0) "
    xSql = xSql & "   AND [店舗CD] IN(?, 0) "
    xSql = xSql & "   AND [企業CD] IN(?, 0) "
    Call xParameterList.AddNumeric(vintHaisoBumonCD, 8, 0)
    Call xParameterList.AddVarchar(vstrStartNouhinDate, 10)
    Call xParameterList.AddVarchar(Format(DateAdd("d", 61, vstrStartNouhinDate), "yyyy/mm/dd"), 10)
    Call xParameterList.AddNumeric(vintHaisoPatternCD, 8, 0)
    Call xParameterList.AddNumeric(vintChikuCD, 4, 0)
    Call xParameterList.AddNumeric(vintTenpoCD, 4, 0)
    Call xParameterList.AddNumeric(vlngKigyoCD, 8, 0)
    xSql = xSql & "   AND NOT EXISTS( "
    xSql = xSql & "     SELECT * "
    xSql = xSql & "     FROM  [M_配送ｶﾚﾝﾀﾞ] TMP "
    xSql = xSql & "     WHERE TMP.[配送部門CD] = ? "
    xSql = xSql & "       AND TMP.[配送ﾊﾟﾀｰﾝCD] IN( ?, 99999) "
    xSql = xSql & "       AND TMP.[地区CD] IN(?, 0) "
    xSql = xSql & "       AND TMP.[店舗CD] IN(?, 0) "
    xSql = xSql & "       AND TMP.[企業CD] IN(?, 0) "
    Call xParameterList.AddNumeric(vintHaisoBumonCD, 8, 0)
    Call xParameterList.AddNumeric(vintHaisoPatternCD, 8, 0)
    Call xParameterList.AddNumeric(vintChikuCD, 4, 0)
    Call xParameterList.AddNumeric(vintTenpoCD, 4, 0)
    Call xParameterList.AddNumeric(vlngKigyoCD, 8, 0)
    xSql = xSql & "       AND TMP.[納品日] = M_配送ｶﾚﾝﾀﾞ.[納品日] "
    xSql = xSql & "       AND TMP.[店舗CD] > M_配送ｶﾚﾝﾀﾞ.[店舗CD]" 
    xSql = xSql & "   ) "
    xSql = xSql & "   AND NOT EXISTS( "
    xSql = xSql & "     SELECT * "
    xSql = xSql & "     FROM   [M_配送ｶﾚﾝﾀﾞ] TMP "
    xSql = xSql & "     WHERE TMP.[配送部門CD] = ? "
    xSql = xSql & "       AND TMP.[配送ﾊﾟﾀｰﾝCD] IN( ?, 99999) "
    xSql = xSql & "       AND TMP.[地区CD] IN(?, 0) "
    xSql = xSql & "       AND TMP.[企業CD] IN(?, 0) "
    Call xParameterList.AddNumeric(vintHaisoBumonCD, 8, 0)
    Call xParameterList.AddNumeric(vintHaisoPatternCD, 8, 0)
    Call xParameterList.AddNumeric(vintChikuCD, 4, 0)
    Call xParameterList.AddNumeric(vlngKigyoCD, 8, 0)
    xSql = xSql & "       AND TMP.[納品日] = M_配送ｶﾚﾝﾀﾞ.[納品日] "
    xSql = xSql & "       AND TMP.[地区CD] > M_配送ｶﾚﾝﾀﾞ.[地区CD] "
    xSql = xSql & "       AND TMP.[店舗CD] = M_配送ｶﾚﾝﾀﾞ.[店舗CD]"
    xSql = xSql & "   ) "
    xSql = xSql & "   AND NOT EXISTS( "
    xSql = xSql & "     SELECT * "
    xSql = xSql & "     FROM   [M_配送ｶﾚﾝﾀﾞ] TMP "
    xSql = xSql & "     WHERE TMP.[配送部門CD] = ? "
    xSql = xSql & "       AND TMP.[配送ﾊﾟﾀｰﾝCD] IN( ?, 99999) "
    xSql = xSql & "       AND TMP.[企業CD] IN(?, 0) "
    Call xParameterList.AddNumeric(vintHaisoBumonCD, 8, 0)
    Call xParameterList.AddNumeric(vintHaisoPatternCD, 8, 0)
    Call xParameterList.AddNumeric(vlngKigyoCD, 8, 0)
    xSql = xSql & "       AND TMP.[納品日] = M_配送ｶﾚﾝﾀﾞ.[納品日] "
    xSql = xSql & "       AND TMP.[企業CD] > M_配送ｶﾚﾝﾀﾞ.[企業CD] "
    xSql = xSql & "       AND TMP.[店舗CD] = M_配送ｶﾚﾝﾀﾞ.[店舗CD]"
    xSql = xSql & "       AND TMP.[地区CD] = M_配送ｶﾚﾝﾀﾞ.[地区CD] "
    xSql = xSql & "   ) "
    xSql = xSql & "   AND NOT EXISTS( "
    xSql = xSql & "     SELECT * "
    xSql = xSql & "     FROM   [M_配送ｶﾚﾝﾀﾞ] TMP "
    xSql = xSql & "     WHERE TMP.[配送部門CD] = ? "
    xSql = xSql & "       AND TMP.[配送ﾊﾟﾀｰﾝCD] IN( ?, 99999) "
    Call xParameterList.AddNumeric(vintHaisoBumonCD, 8, 0)
    Call xParameterList.AddNumeric(vintHaisoPatternCD, 8, 0)
    xSql = xSql & "       AND TMP.[納品日] = M_配送ｶﾚﾝﾀﾞ.[納品日]"
    xSql = xSql & "       AND TMP.[配送ﾊﾟﾀｰﾝCD] < M_配送ｶﾚﾝﾀﾞ.[配送ﾊﾟﾀｰﾝCD] "
    xSql = xSql & "       AND TMP.[店舗CD] = M_配送ｶﾚﾝﾀﾞ.[店舗CD]"
    xSql = xSql & "       AND TMP.[地区CD] = M_配送ｶﾚﾝﾀﾞ.[地区CD] "
    xSql = xSql & "       AND TMP.[企業CD] = M_配送ｶﾚﾝﾀﾞ.[企業CD]"
    xSql = xSql & "   ) "
    xSql = xSql & "   ORDER BY [納品日]"

    'SQL実行
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, rintSpecialHaisoCnt, rarrSpecialHaiso, "afGetHaisoBumonSpecialHaisoPattern(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
   afGetHaisoBumonSpecialHaisoPattern = True
End Function

Function afFormatHacchuDate(ByVal vintPattern _
                           ,ByVal vintHaisoDispKbn _
                           ,ByVal vstrHacchuDay)
'************************************************************************
'*  関数名      : Function afSetHaisouDispKbn()
'*  機能概要    : 発注日の配送予定表示区分設定フォーマット処理
'*  引数        : ByVal vintPattern      : 表示ﾊﾟﾀｰﾝ(IN)
'*              : ByVal vintHaisoDispKbn : 配送予定表示区分(IN)
'*              : ByVal vstrHacchuDay    : 日付(IN)
'*  戻り値      : 配送予定表示区分付き発注日
'*  備考        :
'*  更新履歴    : Rev 15.6.10  No.15_010 先付締設定対応 by 安田
'************************************************************************
     afFormatHacchuDate = ""

    If vstrHacchuDay = "" Then
       Exit Function

    ElseIf Len(vstrHacchuDay) = 10 Then
        If vintPattern = P_CON_KENSAKU_HAISO Then
	        afFormatHacchuDate = vintHaisoDispKbn & vstrHacchuDay
	    Else
	        afFormatHacchuDate = vintHaisoDispKbn & "0" & vstrHacchuDay
	    End If
    Else
	    If vintPattern = P_CON_KENSAKU_HAISO Then
	        afFormatHacchuDate = vintHaisoDispKbn & Right(vstrHacchuDay,10)
	    Else
	        afFormatHacchuDate = vintHaisoDispKbn & Right(vstrHacchuDay,11)
	    End If
	End If

End Function

Function afGetCalendarData()
'************************************************************************
'*	関数名		: Function afGetCalendarData()
'*	機能概要	: WKテーブルからデータ取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 無し
'*  更新履歴    : Rev 13.11.21  新規作成 by 内田
'*              : Rev 14.05.22  追加配送機能追加 by 内田
'************************************************************************
    Dim xSQL
    Dim xParameterList

    afGetCalendarData = false
    
	Set xParameterList = New ParameterList
    
    '----------------------------------------------
    '　WKテーブルからデータ取得
    '----------------------------------------------
    xSql = ""	
    xSql = xSql & "SELECT * "
    If xintPdfFlg = 1 Then
        If apstrWkComType = CON_SIIRE Then
            xSql = xSql & " ,1 AS 仕入起動ﾌﾗｸﾞ "
		    xSql = xSql & ",'" & xstrKigyoNm & "' AS 企業略称 "
		    xSql = xSql & ", RIGHT('000000000' + CONVERT(Varchar, [仕入先CD]), 9) AS 改ページキー "
            xSql = xSql & " ,[店舗CD] AS ヘッダCD "
            xSql = xSql & " ,CONVERT(Varchar, [店舗CD]) + '：' + [店舗名称] AS ヘッダ名称 "
        Else
            xSql = xSql & " ,0 AS 仕入起動ﾌﾗｸﾞ "
            If xintHyojiTani = P_CON_KENSAKU_TENPO_TANI Then
                '店舗単位
                xSql = xSql & " ,0 AS 表示単位 "
    			xSql = xSql & ", RIGHT('00000000' + CONVERT(Varchar, [企業CD]), 8) + RIGHT('0000' + CONVERT(Varchar, [店舗CD]), 4) AS 改ページキー "
                xSql = xSql & " ,[仕入先CD] AS ヘッダCD "
                xSql = xSql & " ,CONVERT(Varchar, [仕入先CD]) + '：' + [仕入先名称] AS ヘッダ名称 "
            Else
                '仕入先単位
                xSql = xSql & " ,1 AS 表示単位 "
    			xSql = xSql & " ,RIGHT('000000000' + CONVERT(Varchar, [仕入先CD]), 9) AS 改ページキー "
                xSql = xSql & " ,CONVERT(Varchar, [企業CD]) + CONVERT(Varchar, [店舗CD]) AS ヘッダCD "
                xSql = xSql & " ,CONVERT(Varchar, [店舗CD]) + '：' + [店舗名称] AS ヘッダ名称 "
            End If
        End If
    End If
    xSql = xSql & "FROM [SVM_配送確認カレンダ2014] "       
    
    xSql = xSql & "WHERE [SESSIONID] = '" & apstrSessionID & "' "
    xSql = xSql & "AND   [作成日時] = '" & apstrSysDate & "' "
    If apstrWkComType = CON_SIIRE Then
        '仕入先ログイン
        xSql = xSql & " ORDER BY [仕入先判定区分], [仕入先CD], [店舗CD] "        
    ElseIf apstrWkComType = CON_TENPO Then
        '店舗ログイン
        xSql = xSql & " ORDER BY [企業CD], [店舗CD], [優先順位], [仕入先CD], [配送ﾊﾟﾀｰﾝCD], [追加配送ﾌﾗｸﾞ] "
        
    Else
        If xintHyojiTani = P_CON_KENSAKU_TENPO_TANI Then
            '店舗単位
            If xintAddJyokenFlg = 1 Then
                xSql = xSql & "   AND CONVERT(NUMERIC,RIGHT('00000000' + CONVERT(Varchar, [企業CD]), 8) + RIGHT('0000' + CONVERT(Varchar, [店舗CD]), 4)) =  " & apstrSelectTenpoCd
            End If

            xSql = xSql & " ORDER BY  "
            xSql = xSql & "     CASE WHEN [企業CD] = " & aplngLogonKigyoCd & " THEN 0 ELSE [企業CD] END "
            xSql = xSql & "     , [店舗CD], [優先順位], [仕入先CD], [配送ﾊﾟﾀｰﾝCD], [追加配送ﾌﾗｸﾞ] "
            
        Else
            '仕入先単位
            If xintAddJyokenFlg = 1 Then
               xSql = xSql & "   AND CONVERT(NUMERIC, RIGHT('00000000' + CONVERT(Varchar, [仕入先CD]), 8) + CONVERT(Varchar, [仕入先判定区分])) =  " & apstrSelectShiireCd
            End If

            xSql = xSql & " ORDER BY [仕入先判定区分], [仕入先CD], [店舗CD] "
            xSql = xSql & "     , CASE WHEN [企業CD] = " & aplngLogonKigyoCd & " THEN 0 ELSE [企業CD] END "
        End If        
    End If
        
    If xintPdfFlg = 0 Then
        'SELECT実行
        Select Case cfMkArraySearchData_Param(xSQL, xParameterList, xSVM2014Cnt, xSVM2014List, "afGetCalendarData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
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
        End Select
    Else
        '帳票データの存在チェック
        apintResult = csIsReportDataExist(xSql, False)
        
        Select Case apintResult
        Case SQL_NG
            'SQLエラー
            apintResult = P_CON_MEISAI_RESULT_ERROR
            Set xParameterList = Nothing
            Exit Function
        Case SQL_DATA_NONE
            apintResult = P_CON_MEISAI_RESULT_DATA_NONE
            Set xParameterList = Nothing
            Exit Function
        Case Else
			apstrSql = xSql
        End Select    
    End If

	Set xParameterList = Nothing
    
    afGetCalendarData = true

End Function

Function afGetTenpoData()
'************************************************************************
'*  関数名　　: Function afGetTenpoData() 
'*  機能概要　: 明細の店舗セレクトボックス内容を取得する
'*  戻り値    : True:成功 False:失敗
'*  引数　　　: 
'*  備考　　　:
'*  更新履歴  : Rev 13.11.21  新規作成 by 内田
'************************************************************************
Dim xSql
Dim xSelectListCnt
Dim xResult
Dim xParameterList

	afGetTenpoData = False

	'SQL作成
	Set xParameterList = New ParameterList
	
	xSql = "SELECT [店舗CD], [店舗名称] ,[企業CD] "
	xSql = xSql & " FROM [SVM_配送確認カレンダ2014] "
	xSql = xSql & " WHERE [SESSIONID] = ? "
	xSql = xSql & "   AND [作成日時] = ? "
	Call xParameterList.AddVarchar(apstrSessionID, 20)
	Call xParameterList.AddVarchar(apstrSysDate, 19)
	
	xSql = xSql & " GROUP BY [企業CD], [店舗CD], [店舗名称] "
	xSql = xSql & " ORDER BY"
	xSql = xSql & "     CASE WHEN [企業CD] = ? THEN 0 ELSE [企業CD] END"
	xSql = xSql & "     , [店舗CD]"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)

	apintResult = cfMkArraySearchData_Param(xSql, xParameterList, xSelectListCnt, apstrSelTenpoData, "afGetTenpoData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	
	Set xParameterList = Nothing
	
	If (apintResult = SQL_SUCCESS) Then

		apintTenpoCnt = xSelectListCnt -1

		If cstr(apstrSelectTenpoCd) = "" Then
			'初回起動時の場合、検索対象の店舗CDを設定(企業CD + 店舗CD)
			apstrSelectTenpoCd = Right("00000000" & apstrSelTenpoData(2,0), 8) & Right("0000" & apstrSelTenpoData(0,0), 4)
		End If

		'ｼﾞｰ・ｻﾞｰの場合は表示企業名称を取得
		If (CInt(apintFcMode) = 1 Or CInt(apintFcMode) = 2) Then
			If Not(afGetKigyoNm(Left(apstrSelectTenpoCd, 8))) Then
				Exit Function
			End If
		End If

		afGetTenpoData = True
    ElseIf (apintResult = SQL_DATA_NONE) Then
        apintResult = P_CON_MEISAI_RESULT_DATA_NONE
    Else
        apintResult = P_CON_MEISAI_RESULT_ERROR
        Exit Function
	End If	

End Function

Function afGetShiireData()
'************************************************************************
'*  関数名　　: Function afGetShiireData() 
'*  機能概要　: 明細の仕入先セレクトボックス内容を取得する
'*  戻り値    : True:成功 False:失敗
'*  引数　　　: 
'*  備考　　　:
'*  更新履歴  : Rev 13.11.21  新規作成 by 内田
'************************************************************************
Dim xSql
Dim xSelectListCnt
Dim xResult
Dim xParameterList

	afGetShiireData = False

	'SQL作成
	Set xParameterList = New ParameterList
	
	xSql = "SELECT [仕入先CD], [仕入先名称], [仕入先判定区分] "
	xSql = xSql & " FROM [SVM_配送確認カレンダ2014] "
	xSql = xSql & " WHERE [SESSIONID] = ? "
	xSql = xSql & "   AND [作成日時] = ? "
	Call xParameterList.AddVarchar(apstrSessionID, 20)
	Call xParameterList.AddVarchar(apstrSysDate, 19)
	
	xSql = xSql & " GROUP BY [仕入先CD], [仕入先名称], [仕入先判定区分] "
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       [仕入先判定区分] "
	xSql = xSql & "     , [仕入先CD]"

	apintResult = cfMkArraySearchData_Param(xSql, xParameterList, xSelectListCnt, apstrSelShiireData, "afGetShiireData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	
	Set xParameterList = Nothing
	
	If (apintResult = SQL_SUCCESS) Then

		apintShiireCnt = xSelectListCnt -1

		If cstr(apstrSelectShiireCd) = "" Then
			'初回起動時の場合、検索対象の仕入先CDを設定(仕入先CD + 仕入先判定区分)
			apstrSelectShiireCd = Right("00000000" & apstrSelShiireData(0, 0), 8) & apstrSelShiireData(2, 0)
		End If

		'ｼﾞｰ・ｻﾞｰの場合は表示企業名称を取得
'		If (CInt(apintFcMode) = 1 Or CInt(apintFcMode) = 2) Then
'			If Not(afGetKigyoNm(Left(apstrSelectShiireCd, 8))) Then
'				Exit Function
'			End If
'		End If

		afGetShiireData = True
    ElseIf (apintResult = SQL_DATA_NONE) Then
        apintResult = P_CON_MEISAI_RESULT_DATA_NONE
    Else
        apintResult = P_CON_MEISAI_RESULT_ERROR
        Set xParameterList = Nothing
        Exit Function

	End If	

    Set xParameterList = New ParameterList

End Function

Function afGetKigyoNm(xKigyoCd)
'************************************************************************
'*  関数名　　: Function afGetKigyoNm() 
'*  機能概要　: 企業名取得(ｼﾞｰ・ｻﾞｰのみ)
'*  引数　　　: 企業Cd
'*  戻り値    : True:成功 False:失敗
'*  備考　　　:
'*  更新履歴  : Rev 13.11.21  新規作成 by 内田
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()

Dim xSelectListCnt
Dim xResult
Dim xParameterList

	'初期化
	afGetKigyoNm = False
	
	if (xKigyoCd = "99999999") then
		apstrDispKigyoNm = ""
		afGetKigyoNm = True
		exit function
	end if

	Set xParameterList = New ParameterList

	xSql = "SELECT 企業略称 FROM M_企業 WHERE CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)) = ? "
	'Parameter:企業CD
	Call xParameterList.AddNumeric(xKigyoCd, 8, 0)
	
	apintResult = cfGetSearchData_Param(xSql, xParameterList, apstrDispKigyoNm, "afGetKigyoNm(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	
	Set xParameterList = Nothing
	
	If (apintResult = SQL_SUCCESS) Then
		afGetKigyoNm = True
	End If	
	
End Function



Function afIsExistSelect(ByVal vSelectValues)
'************************************************************************
'*  関数名      : Function afIsExistSelect()
'*  機能概要    : 選択有無の判定処理
'*  引数        : ByVal vSelectValues : 選択値(IN)
'*  戻り値      : 0:"選択無し"の選択時、1:"選択無し"以外の選択時
'*  備考        :
'*  更新履歴    : Rev 13.11.21  新規作成 by 内田
'************************************************************************
	afIsExistSelect = cfIIf(InStr("," & vSelectValues & "," , ",0,") <> 0, 0, 1)
End Function
%>
