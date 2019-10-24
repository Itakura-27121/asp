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
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->

<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmfb70/const.asp"-->
<!--#INCLUDE FILE="../tmfb70/default_vbs.asp"-->
<!--#INCLUDE FILE="../tmfb70/meisai_vbs.asp"-->
<!--#INCLUDE FILE="../tmfb70/meisai_ajax_search_html.asp"-->
<!--#INCLUDE FILE="../tmfb70/copy_vbs.asp"-->
<!--#INCLUDE FILE="../tmfb70/copy_ajax_redisplay.asp"-->
<%

'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理(初期画面、複写画面共通)
'*  備考        : 
'*  更新履歴    : Rev 13.10.23 新規作成 by 内田
'*              : Rev 14.6.4   追加配送設定機能追加 by 内田
'*              : Rev 14.9.29  追加配送設定機能を追加(文言修正) by 森川
'************************************************************************
	'■変数宣言
	Dim xintBumon				'配送部門CD
	Dim xstrBumonNm				'配送部門名称
	Dim xstrTenpoIdx            '店舗CD(検索条件で選択した表示順)
    Dim xstrTenpoNm             '店舗名称
	Dim xintHaiso				'配送パターンCD
	Dim xstrHaisoNm			    '配送パターン名称
	Dim xintKobetu				'表示条件1
	Dim xintJyoui				'表示条件2
	Dim xintSettei			    '配送設定
	Dim xintKensaku				'検索条件
	Dim xintDisplayInfo			'表示情報
    Dim xintUseTuikaHaisoKbn    '追加配送設定可能区分(0:設定不可 1:設定可能)

	Dim xstrTenpoCD             '店舗CD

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

    Dim apintCopyFrom_Nohinbi_0	
    Dim apintCopyFrom_Nohinbi_1	
    Dim apintCopyFrom_Nohinbi_2	
    Dim apintCopyFrom_Nohinbi_3	
    Dim apintCopyFrom_Nohinbi_4	
    Dim apintCopyFrom_Nohinbi_5	
    Dim apintCopyFrom_Nohinbi_6	
	
	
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
	Case P_CON_MEISAI_RESULT_SUCCESS	'検索成功
	    If apintDefault_ShoriMode = P_CON_SHORI_MODE_MEISAI Then
    		'初期画面
    		Call asCreateHtml_Meisai_Search()
    	Else
    	    '複写設定画面
    		Call asCreateHtml_CopyTo_Search()
        End If
	End Select

Sub asRequestDataSet
'************************************************************************
'*	関数名		: Sub asRequestDataSet
'*	機能概要	: 変数に値をセット
'*  引数        : 無し
'*  備考        : JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
'*  更新履歴    : Rev 13.10.23 新規作成 by 内田
'*              : Rev 14.6.4   追加配送設定機能追加 by 内田
'*              : Rev 14.9.29  追加配送設定機能を追加(文言修正) by 森川
'************************************************************************
	Dim xstrRequest
	
	'----------------------------------------------
	'　セッション/システム値/初期値を取得
	'----------------------------------------------
	apstrSessionID		= Session.SessionID
	apintFcMode			= G_CON_FC_MODE_NORMAL
	aplngTenpoCd		= Trim(CStr(Session("wk_BrcCD")))
	apstrKitenDay       = cfRequestToCStr("strKitenDay")
	apintDefault_ShoriMode = cfRequestToCInt("intShoriMode", 1)
	
    If apintDefault_ShoriMode = P_CON_SHORI_MODE_COPY Then
        '複写処理
        apintCopyFrom_BumonCD       = cfRequestToCInt("intCopyFromBumon", 0)
        apintCopyFrom_JChikuCD      = cfRequestToCInt("intCopyFromJChikuCD", 0)
        apintCopyFrom_TenpoCD       = cfRequestToCInt("intCopyFromTenpo", 0)
        apintCopyFrom_HaisoCD       = cfRequestToCInt("intCopyFromHaiso", 0)
        apintCopyFrom_Nohinbi_0     = cfRequestToCInt("intCopyFromNohinbi_0", 0)
        apintCopyFrom_Nohinbi_1     = cfRequestToCInt("intCopyFromNohinbi_1", 0)
        apintCopyFrom_Nohinbi_2     = cfRequestToCInt("intCopyFromNohinbi_2", 0)
        apintCopyFrom_Nohinbi_3     = cfRequestToCInt("intCopyFromNohinbi_3", 0)
        apintCopyFrom_Nohinbi_4     = cfRequestToCInt("intCopyFromNohinbi_4", 0)
        apintCopyFrom_Nohinbi_5     = cfRequestToCInt("intCopyFromNohinbi_5", 0)
        apintCopyFrom_Nohinbi_6     = cfRequestToCInt("intCopyFromNohinbi_6", 0)

 	    xintDisplayInfo		        = cfRequestToCInt("intCopyTuikaHaisoKbn", P_CON_TUJYO_HAISO)
    Else
        '明細表示処理
 	    xintDisplayInfo		        = cfRequestToCInt("intDisplayInfo", P_CON_TUJYO_HAISO)
    End If

    apintResult         = P_CON_MEISAI_RESULT_ERROR

	Set objBASP = Server.CreateObject("BASP21")
	apstrLogName        = cfRequestToCStr("strLogName")
	apstrSysDate        = cfRequestToCStr("strSysDate")
    If apstrWkComType = CON_TENPO Then
        '店舗（配送部門）ログイン時はログイン店舗コード・名称を設定
        xintBumon       = aplngTenpoCd
        xstrBumonNm     = Trim(Session("wk_BrcName"))
    Else
        '上記以外は選択配送部門CD(INDEX)を設定
        xintBumon           = cfRequestToCLng("intBumon", 0)
	End If
	xstrTenpoIdx        = cfRequestToCStr("intTenpo")
	xstrTenpoNm         = cfRequestToCStrWithBASP("strTenpoNm", objBASP)
	xintHaiso           = cfRequestToCInt("intHaiso", 0)
	xstrHaisoNm         = cfRequestToCStrWithBASP("strHaisoNm", objBASP)
	xintKobetu          = cfRequestToCInt("intKobetu", 0)
	xintJyoui           = cfRequestToCInt("intJyoui", 0)
	xintSettei          = cfRequestToCInt("intSettei", 0)
	xintKensaku         = cfRequestToCInt("intKensaku", 0)
	aplngDispPage		= cfRequestToCInt("lngDispPage", 0)			'-- 表示のページ数
	aplngMeisaiDispCnt	= cfRequestToCLng("lngMeisaiDispCnt", 0)	'-- 表示件数（明細セレクト）
	xintPageHoukou      = cfRequestToCInt("intPageHoukou", 0)		'-- ページ遷移方向
    apintRcdNumber      = cfRequestToCInt("intRcdNumber", 0)		'-- 検索開始レコード位置
    	
	Set objBASP = Nothing

End Sub

	
Sub asMeisai_Search_ajaxMain()


	'----------------------------------------------
	'　配送部門CD取得
	'----------------------------------------------
	If apstrwkComType <> CON_TENPO Then
	    If Not(afGetTenpo(aplngTenpoCd, xintBumon, G_CON_TENPO_KBN_HAISOU)) Then 
		    apintResult = P_CON_MEISAI_RESULT_ERROR
		    Exit Sub
        End If
	End If

	'----------------------------------------------
	'　店舗CD取得
	'----------------------------------------------				
    If Not(afGetTenpo(xstrTenpoCD, xstrTenpoIdx, G_CON_TENPO_KBN_ALL)) Then 
	    apintResult = P_CON_MEISAI_RESULT_ERROR
	    Exit Sub
    End If


    '----------------------------------------------
    '　表示データ取得
    '----------------------------------------------
    If Not (afCreateSQL()) Then 
	    Exit Sub
    End if

    If xintKensaku = P_CON_KENSAKU_HAISO Then
        '検索条件：配送選択時
        If Not (afCreateHolidaySQL()) Then 
            Exit Sub
        End if
    End If

	apintResult = P_CON_MEISAI_RESULT_SUCCESS
	
End Sub


Function afGetTenpo(ByRef rSelectCd, ByVal vSelectIdx, ByVal vTenpoKbn)
'************************************************************************
'*  関数名      : Function afGetTenpo
'*  機能概要    : 店舗CDを取得
'*  引数        : ByRef rTenpoCd    : 選択店舗CD(OUT)
'*		        : ByVal vSelectIdx  : 選択店舗INDEX(IN)
'*		        : ByVal vTenpoKbn   : 店舗区分(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.10.23 新規作成 by 内田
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
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, vTenpoKbn, apstrKitenDay, "0", vSelectIdx, xParameterList)
	xSql = xSql & ") AS WK_店舗"
	xSql = xSql & " WHERE WK_店舗.企業CD = [M_店舗].[企業CD]"
	xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
	xSql = xSql & ")"
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetTenpo(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG, SQL_DATA_NONE
		apintResult = P_CON_MEISAI_RESULT_ERROR
	Case Else
		'SQL_SUCCESS
		For xIdx = 0 To UBound(xTempTbl, 2)
		    If xIdx = 0 Then
    		    rSelectCd = xTempTbl(0, 0)
		    Else
    		    rSelectCd = rSelectCd & "," & xTempTbl(0, xIdx)
		    End If
		Next
		
		'配送部門の場合、配送部門名取得
		If vTenpoKbn = G_CON_TENPO_KBN_HAISOU Then
		    xstrBumonNm = xTempTbl(1, 0)
		End If
		afGetTenpo = True
	End Select
	
	Set xParameterList = Nothing
	
End Function

Function afCreateSQL()
'************************************************************************
'*	関数名		: Function afCreateSQL()
'*	機能概要	: 明細取得SQLの作成
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 無し
'*  更新履歴    : Rev 13.10.23 新規作成 by 内田
'*              : Rev 14.6.4   追加配送設定機能追加 by 内田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xStart
	Dim xEnd
	Dim xstrArrTemp
	Dim xstrJyoken

	afCreateSQL = False

	Set xParameterList = New ParameterList
	
    '----------------------------------------------
    '　結果表示処理
    '----------------------------------------------
	xSql = ""	
    xSql = xSql & "SELECT "
    xSql = xSql & "	 [地区店舗].[区分] "
    xSql = xSql & "	,[地区店舗].[企業CD] "
    xSql = xSql & " ,[地区店舗].[地区CD] "
    xSql = xSql & "	,[地区店舗].[店舗CD] "
    xSql = xSql & "	,[地区店舗].[コード] "
    xSql = xSql & "	,[地区店舗].[名称] "
    xSql = xSql & "	,[地区店舗].[上位名称] "
    xSql = xSql & "	,[地区店舗].[上位地区CD] "
    
    If xintDisplayInfo = P_CON_TUJYO_HAISO Then
        '--*通常配送検索時
        '上位情報を表示するのでそれぞれの上位情報を取得(基本→自身、地区→基本、店舗→地区→なければ基本)
        '納品日
        xSql = xSql & "	,CASE WHEN [配送].[企業CD] IS NOT NULL "
        xSql = xSql & "	    THEN [配送].[納品日1] "
        xSql = xSql & "	    ELSE CASE WHEN [地区配送].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [地区配送].[納品日1] "
        xSql = xSql & "	         ELSE [基本配送].[納品日1] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS 納品日1 "
        xSql = xSql & "	,CASE WHEN [配送].[企業CD] IS NOT NULL "
        xSql = xSql & "	    THEN [配送].[納品日2] "
        xSql = xSql & "	    ELSE CASE WHEN [地区配送].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [地区配送].[納品日2] "
        xSql = xSql & "	         ELSE [基本配送].[納品日2] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS 納品日2 "
        xSql = xSql & "	,CASE WHEN [配送].[企業CD] IS NOT NULL "
        xSql = xSql & "	    THEN [配送].[納品日3] "
        xSql = xSql & "	    ELSE CASE WHEN [地区配送].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [地区配送].[納品日3] "
        xSql = xSql & "	         ELSE [基本配送].[納品日3] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS 納品日3 "
        xSql = xSql & "	,CASE WHEN [配送].[企業CD] IS NOT NULL "
        xSql = xSql & "	    THEN [配送].[納品日4] "
        xSql = xSql & "	    ELSE CASE WHEN [地区配送].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [地区配送].[納品日4] "
        xSql = xSql & "	         ELSE [基本配送].[納品日4] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS 納品日4 "
        xSql = xSql & "	,CASE WHEN [配送].[企業CD] IS NOT NULL "
        xSql = xSql & "	    THEN [配送].[納品日5] "
        xSql = xSql & "	    ELSE CASE WHEN [地区配送].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [地区配送].[納品日5] "
        xSql = xSql & "	         ELSE [基本配送].[納品日5] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS 納品日5 "
        xSql = xSql & "	,CASE WHEN [配送].[企業CD] IS NOT NULL "
        xSql = xSql & "	    THEN [配送].[納品日6] "
        xSql = xSql & "	    ELSE CASE WHEN [地区配送].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [地区配送].[納品日6] "
        xSql = xSql & "	         ELSE [基本配送].[納品日6] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS 納品日6 "
        xSql = xSql & "	,CASE WHEN [配送].[企業CD] IS NOT NULL "
        xSql = xSql & "	    THEN [配送].[納品日7] "
        xSql = xSql & "	    ELSE CASE WHEN [地区配送].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [地区配送].[納品日7] "
        xSql = xSql & "	         ELSE [基本配送].[納品日7] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS 納品日7 "
        '締時間
        xSql = xSql & "	,CASE WHEN [締時間].[企業CD] IS NOT NULL "
        xSql = xSql & "	    THEN [締時間].[締時間1] "
        xSql = xSql & "	    ELSE CASE WHEN [地区締時間].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [地区締時間].[締時間1] "
        xSql = xSql & "	         ELSE [基本締時間].[締時間1] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS 締時間1 "
        xSql = xSql & "	,CASE WHEN [締時間].[企業CD] IS NOT NULL "
        xSql = xSql & "	    THEN [締時間].[締時間2] "
        xSql = xSql & "	    ELSE CASE WHEN [地区締時間].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [地区締時間].[締時間2] "
        xSql = xSql & "	         ELSE [基本締時間].[締時間2] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS 締時間2 "
        xSql = xSql & "	,CASE WHEN [締時間].[企業CD] IS NOT NULL "
        xSql = xSql & "	    THEN [締時間].[締時間3] "
        xSql = xSql & "	    ELSE CASE WHEN [地区締時間].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [地区締時間].[締時間3] "
        xSql = xSql & "	         ELSE [基本締時間].[締時間3] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS 締時間3 "
        xSql = xSql & "	,CASE WHEN [締時間].[企業CD] IS NOT NULL "
        xSql = xSql & "	    THEN [締時間].[締時間4] "
        xSql = xSql & "	    ELSE CASE WHEN [地区締時間].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [地区締時間].[締時間4] "
        xSql = xSql & "	         ELSE [基本締時間].[締時間4] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS 締時間4 "
        xSql = xSql & "	,CASE WHEN [締時間].[企業CD] IS NOT NULL "
        xSql = xSql & "	    THEN [締時間].[締時間5] "
        xSql = xSql & "	    ELSE CASE WHEN [地区締時間].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [地区締時間].[締時間5] "
        xSql = xSql & "	         ELSE [基本締時間].[締時間5] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS 締時間5 "
        xSql = xSql & "	,CASE WHEN [締時間].[企業CD] IS NOT NULL "
        xSql = xSql & "	    THEN [締時間].[締時間6] "
        xSql = xSql & "	    ELSE CASE WHEN [地区締時間].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [地区締時間].[締時間6] "
        xSql = xSql & "	         ELSE [基本締時間].[締時間6] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS 締時間6 "
        xSql = xSql & "	,CASE WHEN [締時間].[企業CD] IS NOT NULL "
        xSql = xSql & "	    THEN [締時間].[締時間7] "
        xSql = xSql & "	    ELSE CASE WHEN [地区締時間].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [地区締時間].[締時間7] "
        xSql = xSql & "	         ELSE [基本締時間].[締時間7] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS 締時間7 "
        'ﾋﾟｯｷﾝｸﾞ日
        If xintJyoui = P_CON_JYOUI_OFF Then
            '「上位の設定情報を表示しない」を選択時
            xSql = xSql & "	,TBL_ﾋﾟｯｷﾝｸﾞ日.[ﾋﾟｯｷﾝｸﾞ日] "
        Else
            '「上位の設定情報を表示する」を選択時
            xSql = xSql & "	,CASE WHEN [配送].[企業CD] IS NOT NULL "
            xSql = xSql & "	    THEN TBL_ﾋﾟｯｷﾝｸﾞ日.[ﾋﾟｯｷﾝｸﾞ日] "
            xSql = xSql & "	    ELSE CASE WHEN [地区配送].[企業CD] IS NOT NULL "
            xSql = xSql & "	         THEN [地区ﾋﾟｯｷﾝｸﾞ].[ﾋﾟｯｷﾝｸﾞ日] "
            xSql = xSql & "	         ELSE [基本ﾋﾟｯｷﾝｸﾞ].[ﾋﾟｯｷﾝｸﾞ日] "
            xSql = xSql & "	         END "
            xSql = xSql & "	    END AS ﾋﾟｯｷﾝｸﾞ日 "
        End If
    Else
        '--*追加配送検索時
         '同一階層に通常配送設定があれば上位の設定は取得しない（店舗のレコードは上位地区の通常設定があれば地区の設定までしか取得しない）
         '納品日
        xSql = xSql & "	,CASE WHEN [配送_追加].[企業CD] IS NOT NULL OR [配送].[企業CD] IS NOT NULL OR ([地区配送_通常].[企業CD] IS NOT NULL AND [地区配送].[企業CD] IS NULL) "
        xSql = xSql & "	    THEN [配送_追加].[納品日1] "
        xSql = xSql & "	    ELSE CASE WHEN [地区配送].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [地区配送].[納品日1] "
        xSql = xSql & "	         ELSE [基本配送].[納品日1] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS 納品日1 "
        xSql = xSql & "	,CASE WHEN [配送_追加].[企業CD] IS NOT NULL OR [配送].[企業CD] IS NOT NULL OR ([地区配送_通常].[企業CD] IS NOT NULL AND [地区配送].[企業CD] IS NULL) "
        xSql = xSql & "	    THEN [配送_追加].[納品日2] "
        xSql = xSql & "	    ELSE CASE WHEN [地区配送].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [地区配送].[納品日2] "
        xSql = xSql & "	         ELSE [基本配送].[納品日2] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS 納品日2 "
        xSql = xSql & "	,CASE WHEN [配送_追加].[企業CD] IS NOT NULL OR [配送].[企業CD] IS NOT NULL OR ([地区配送_通常].[企業CD] IS NOT NULL AND [地区配送].[企業CD] IS NULL) "
        xSql = xSql & "	    THEN [配送_追加].[納品日3] "
        xSql = xSql & "	    ELSE CASE WHEN [地区配送].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [地区配送].[納品日3] "
        xSql = xSql & "	         ELSE [基本配送].[納品日3] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS 納品日3 "
        xSql = xSql & "	,CASE WHEN [配送_追加].[企業CD] IS NOT NULL OR [配送].[企業CD] IS NOT NULL OR ([地区配送_通常].[企業CD] IS NOT NULL AND [地区配送].[企業CD] IS NULL) "
        xSql = xSql & "	    THEN [配送_追加].[納品日4] "
        xSql = xSql & "	    ELSE CASE WHEN [地区配送].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [地区配送].[納品日4] "
        xSql = xSql & "	         ELSE [基本配送].[納品日4] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS 納品日4 "
        xSql = xSql & "	,CASE WHEN [配送_追加].[企業CD] IS NOT NULL OR [配送].[企業CD] IS NOT NULL OR ([地区配送_通常].[企業CD] IS NOT NULL AND [地区配送].[企業CD] IS NULL) "
        xSql = xSql & "	    THEN [配送_追加].[納品日5] "
        xSql = xSql & "	    ELSE CASE WHEN [地区配送].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [地区配送].[納品日5] "
        xSql = xSql & "	         ELSE [基本配送].[納品日5] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS 納品日5 "
        xSql = xSql & "	,CASE WHEN [配送_追加].[企業CD] IS NOT NULL OR [配送].[企業CD] IS NOT NULL OR ([地区配送_通常].[企業CD] IS NOT NULL AND [地区配送].[企業CD] IS NULL) "
        xSql = xSql & "	    THEN [配送_追加].[納品日6] "
        xSql = xSql & "	    ELSE CASE WHEN [地区配送].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [地区配送].[納品日6] "
        xSql = xSql & "	         ELSE [基本配送].[納品日6] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS 納品日6 "
        xSql = xSql & "	,CASE WHEN [配送_追加].[企業CD] IS NOT NULL OR [配送].[企業CD] IS NOT NULL OR ([地区配送_通常].[企業CD] IS NOT NULL AND [地区配送].[企業CD] IS NULL) "
        xSql = xSql & "	    THEN [配送_追加].[納品日7] "
        xSql = xSql & "	    ELSE CASE WHEN [地区配送].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [地区配送].[納品日7] "
        xSql = xSql & "	         ELSE [基本配送].[納品日7] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS 納品日7 "
        '締時間
        xSql = xSql & "	,CASE WHEN [締時間_追加].[企業CD] IS NOT NULL OR [締時間].[企業CD] IS NOT NULL OR ([地区締時間_通常].[企業CD] IS NOT NULL AND [地区締時間].[企業CD] IS NULL) "
        xSql = xSql & "	    THEN [締時間_追加].[締時間1] "
        xSql = xSql & "	    ELSE CASE WHEN [地区締時間].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [地区締時間].[締時間1] "
        xSql = xSql & "	         ELSE [基本締時間].[締時間1] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS 締時間1 "
        xSql = xSql & "	,CASE WHEN [締時間_追加].[企業CD] IS NOT NULL OR [締時間].[企業CD] IS NOT NULL OR ([地区締時間_通常].[企業CD] IS NOT NULL AND [地区締時間].[企業CD] IS NULL) "
        xSql = xSql & "	    THEN [締時間_追加].[締時間2] "
        xSql = xSql & "	    ELSE CASE WHEN [地区締時間].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [地区締時間].[締時間2] "
        xSql = xSql & "	         ELSE [基本締時間].[締時間2] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS 締時間2 "
        xSql = xSql & "	,CASE WHEN [締時間_追加].[企業CD] IS NOT NULL OR [締時間].[企業CD] IS NOT NULL OR ([地区締時間_通常].[企業CD] IS NOT NULL AND [地区締時間].[企業CD] IS NULL) "
        xSql = xSql & "	    THEN [締時間_追加].[締時間3] "
        xSql = xSql & "	    ELSE CASE WHEN [地区締時間].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [地区締時間].[締時間3] "
        xSql = xSql & "	         ELSE [基本締時間].[締時間3] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS 締時間3 "
        xSql = xSql & "	,CASE WHEN [締時間_追加].[企業CD] IS NOT NULL OR [締時間].[企業CD] IS NOT NULL OR ([地区締時間_通常].[企業CD] IS NOT NULL AND [地区締時間].[企業CD] IS NULL) "
        xSql = xSql & "	    THEN [締時間_追加].[締時間4] "
        xSql = xSql & "	    ELSE CASE WHEN [地区締時間].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [地区締時間].[締時間4] "
        xSql = xSql & "	         ELSE [基本締時間].[締時間4] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS 締時間4 "
        xSql = xSql & "	,CASE WHEN [締時間_追加].[企業CD] IS NOT NULL OR [締時間].[企業CD] IS NOT NULL OR ([地区締時間_通常].[企業CD] IS NOT NULL AND [地区締時間].[企業CD] IS NULL) "
        xSql = xSql & "	    THEN [締時間_追加].[締時間5] "
        xSql = xSql & "	    ELSE CASE WHEN [地区締時間].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [地区締時間].[締時間5] "
        xSql = xSql & "	         ELSE [基本締時間].[締時間5] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS 締時間5 "
        xSql = xSql & "	,CASE WHEN [締時間_追加].[企業CD] IS NOT NULL OR [締時間].[企業CD] IS NOT NULL OR ([地区締時間_通常].[企業CD] IS NOT NULL AND [地区締時間].[企業CD] IS NULL) "
        xSql = xSql & "	    THEN [締時間_追加].[締時間6] "
        xSql = xSql & "	    ELSE CASE WHEN [地区締時間].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [地区締時間].[締時間6] "
        xSql = xSql & "	         ELSE [基本締時間].[締時間6] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS 締時間6 "
        xSql = xSql & "	,CASE WHEN [締時間_追加].[企業CD] IS NOT NULL OR [締時間].[企業CD] IS NOT NULL OR ([地区締時間_通常].[企業CD] IS NOT NULL AND [地区締時間].[企業CD] IS NULL) "
        xSql = xSql & "	    THEN [締時間_追加].[締時間7] "
        xSql = xSql & "	    ELSE CASE WHEN [地区締時間].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [地区締時間].[締時間7] "
        xSql = xSql & "	         ELSE [基本締時間].[締時間7] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS 締時間7 "
        'ﾋﾟｯｷﾝｸﾞ日
        If xintJyoui = P_CON_JYOUI_OFF Then
            '「上位の設定情報を表示しない」を選択時
            xSql = xSql & "	,TBL_ﾋﾟｯｷﾝｸﾞ日.[ﾋﾟｯｷﾝｸﾞ日] "
        Else
            '「上位の設定情報を表示する」を選択時
            xSql = xSql & "	,CASE WHEN [配送_追加].[企業CD] IS NOT NULL OR [配送].[企業CD] IS NOT NULL OR ([地区配送_通常].[企業CD] IS NOT NULL AND [地区配送].[企業CD] IS NULL) "
            xSql = xSql & "	    THEN TBL_ﾋﾟｯｷﾝｸﾞ日.[ﾋﾟｯｷﾝｸﾞ日] "
            xSql = xSql & "	    ELSE CASE WHEN [地区配送].[企業CD] IS NOT NULL "
            xSql = xSql & "	         THEN [地区ﾋﾟｯｷﾝｸﾞ].[ﾋﾟｯｷﾝｸﾞ日] "
            xSql = xSql & "	         ELSE [基本ﾋﾟｯｷﾝｸﾞ].[ﾋﾟｯｷﾝｸﾞ日] "
            xSql = xSql & "	         END "
            xSql = xSql & "	    END AS ﾋﾟｯｷﾝｸﾞ日 "
        End If
    End If   
    If xintKensaku = P_CON_KENSAKU_HAISO Then
        '検索条件：配送選択時
        xSql = xSql & "	,CASE WHEN("
        xSql = xSql & "		   [配送].[納品日1] IS NOT NULL "
        xSql = xSql & "		OR [配送].[納品日2] IS NOT NULL "
        xSql = xSql & "		OR [配送].[納品日3] IS NOT NULL "
        xSql = xSql & "		OR [配送].[納品日4] IS NOT NULL "
        xSql = xSql & "		OR [配送].[納品日5] IS NOT NULL "
        xSql = xSql & "		OR [配送].[納品日6] IS NOT NULL "
        xSql = xSql & "		OR [配送].[納品日7] IS NOT NULL " 
        xSql = xSql & "	    ) THEN 1 "
        xSql = xSql & "	    ELSE 0 "
        xSql = xSql & "	    END AS 個別設定フラグ "
        '自身or基本or地区でどの休日設定を参照するか判定
        If xintJyoui = P_CON_JYOUI_OFF Then
            '「上位の設定情報を表示しない」を選択時
            xSql = xSql & "	,0 AS 休日配送設定フラグ "
        Else
        '「上位の設定情報を表示する」を選択時
            If xintDisplayInfo = P_CON_TUJYO_HAISO Then
            '*通常設定検索時([M_配送部門用配送休日設定]のどの階層の設定を見るかの判断に使用)
                xSql = xSql & "	,CASE WHEN [配送].[企業CD] IS NOT NULL "
                xSql = xSql & "	    THEN 0 "
                xSql = xSql & "	    ELSE "
                xSql = xSql & "	        CASE WHEN [地区配送].[企業CD] IS NOT NULL "
                xSql = xSql & "	        THEN 1 "
                xSql = xSql & "	        ELSE 2 "
                xSql = xSql & "	        END "
                xSql = xSql & "	    END AS 休日配送設定フラグ "
            Else
            '*追加設定検索時([M_配送部門用配送休日設定]のどの階層の設定を見るかの判断に使用。通常配送に個別設定がある場合はそれより上位の設定は見ない）
               xSql = xSql & "	,CASE WHEN [配送].[企業CD] IS NOT NULL OR ([地区配送_通常].[企業CD] IS NOT NULL AND [地区配送].[企業CD] IS NULL) OR [基本配送].[企業CD] IS NULL "
               xSql = xSql & "	    THEN 0 "
               xSql = xSql & "	    ELSE "
               xSql = xSql & "	        CASE WHEN [地区配送_通常].[企業CD] IS NOT NULL "
               xSql = xSql & "	        THEN 1 "
               xSql = xSql & "	        ELSE 2 "
               xSql = xSql & "	        END "
               xSql = xSql & "	    END AS 休日配送設定フラグ " 
            End If
        End If
        xSql = xSql & "	,CASE WHEN("
        xSql = xSql & "		   [配送_追加].[納品日1] IS NOT NULL "
        xSql = xSql & "		OR [配送_追加].[納品日2] IS NOT NULL "
        xSql = xSql & "		OR [配送_追加].[納品日3] IS NOT NULL "
        xSql = xSql & "		OR [配送_追加].[納品日4] IS NOT NULL "
        xSql = xSql & "		OR [配送_追加].[納品日5] IS NOT NULL "
        xSql = xSql & "		OR [配送_追加].[納品日6] IS NOT NULL "
        xSql = xSql & "		OR [配送_追加].[納品日7] IS NOT NULL " 
        xSql = xSql & "	    ) THEN 1 "
        xSql = xSql & "	    ELSE 0 "
        xSql = xSql & "	    END AS 個別設定フラグ_追加 "
    Else
        '検索条件：締時間選択時
        xSql = xSql & "	,CASE WHEN( "
        xSql = xSql & "		   [締時間].[締時間1] IS NOT NULL "
        xSql = xSql & "		OR [締時間].[締時間2] IS NOT NULL "
        xSql = xSql & "		OR [締時間].[締時間3] IS NOT NULL "
        xSql = xSql & "		OR [締時間].[締時間4] IS NOT NULL "
        xSql = xSql & "		OR [締時間].[締時間5] IS NOT NULL "
        xSql = xSql & "		OR [締時間].[締時間6] IS NOT NULL "
        xSql = xSql & "		OR [締時間].[締時間7] IS NOT NULL "
        xSql = xSql & "	    ) THEN 1 "
        xSql = xSql & "	    ELSE 0 "
        xSql = xSql & "	    END AS 個別設定フラグ "
        xSql = xSql & "	,0 AS 休日配送設定フラグ "
        xSql = xSql & "	,CASE WHEN( "
        xSql = xSql & "		   [締時間_追加].[締時間1] IS NOT NULL "
        xSql = xSql & "		OR [締時間_追加].[締時間2] IS NOT NULL "
        xSql = xSql & "		OR [締時間_追加].[締時間3] IS NOT NULL "
        xSql = xSql & "		OR [締時間_追加].[締時間4] IS NOT NULL "
        xSql = xSql & "		OR [締時間_追加].[締時間5] IS NOT NULL "
        xSql = xSql & "		OR [締時間_追加].[締時間6] IS NOT NULL "
        xSql = xSql & "		OR [締時間_追加].[締時間7] IS NOT NULL "
        xSql = xSql & "	    ) THEN 1 "
        xSql = xSql & "	    ELSE 0 "
        xSql = xSql & "	    END AS 個別設定フラグ_追加 "
    End If
    If apintDefault_ShoriMode = P_CON_SHORI_MODE_COPY AND xintKensaku = P_CON_KENSAKU_HAISO Then
    '複写・配送設定検索時のみ
        If xintDisplayInfo = P_CON_TUJYO_HAISO Then
            '*通常設定検索時
            xSql = xSql & "	,CASE WHEN [配送_追加].[企業CD] IS NULL THEN 2"
        Else
            '*追加設定検索時
            xSql = xSql & "	,CASE WHEN [配送].[企業CD] IS NULL THEN 2"
        End If
        xSql = xSql & " ELSE CASE WHEN IsNull(TBL_ﾋﾟｯｷﾝｸﾞ日_比較.[ﾋﾟｯｷﾝｸﾞ日],-1) = -1"
        xSql = xSql & "	          THEN 0 "
        xSql = xSql & "	          ELSE 1 "
        xSql = xSql & "	          END "
        xSql = xSql & "	END AS 比較先_ﾋﾟｯｷﾝｸﾞ区分 "
    End If

    xSql = xSql & "FROM ( "
	'--基本設定データ
    xSql = xSql & " SELECT "
    xSql = xSql & "		 1 AS 区分 "
    xSql = xSql & "		,[企業CD] "
    xSql = xSql & "		,0 AS 地区CD "
    xSql = xSql & "		,0 AS 店舗CD "
    xSql = xSql & "		,0 AS コード "
    xSql = xSql & "		,'基本設定' AS 名称 "
    xSql = xSql & "		,0 AS 上位地区CD "
    xSql = xSql & "		,NULL AS 上位名称 "
    xSql = xSql & "	FROM [M_企業] WITH(NOLOCK) "
    xSql = xSql & "	WHERE [M_企業].[企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		    '企業CD:Numeric(8, 0)
	'--地区データ
    xSql = xSql & "	UNION "
    xSql = xSql & "	SELECT "
    xSql = xSql & "		 2 AS 区分 "
    xSql = xSql & "		,[M_店舗].[企業CD] "
    xSql = xSql & "		,[M_店舗].[地区CD] "
    xSql = xSql & "		,0 AS 店舗CD "
    xSql = xSql & "		,[M_店舗].[地区CD] AS コード "
    xSql = xSql & "		,[M_地区].[地区名称] AS 名称 "
    xSql = xSql & "		,[M_店舗].[地区CD] AS 上位地区CD "
    xSql = xSql & "		,'基本設定' AS 上位名称 "
    xSql = xSql & "	FROM [M_地区] WITH(NOLOCK) "
    xSql = xSql & "	INNER JOIN [M_店舗] WITH(NOLOCK) "
    xSql = xSql & "		ON  [M_地区].[地区CD] = [M_店舗].[地区CD] "
    xSql = xSql & "		AND [M_地区].[企業CD] = [M_店舗].[企業CD] "
    If xintSettei = P_CON_HAISO_SETTEI_ON Then
        '配送設定：『設定』の場合
        xSql = xSql & "	INNER JOIN [M_配送店舗設定] WITH(NOLOCK) "
        xSql = xSql & "		ON  [M_店舗].[企業CD] = [M_配送店舗設定].[企業CD] "
        xSql = xSql & "		AND [M_店舗].[店舗CD] = [M_配送店舗設定].[店舗CD] "
    ElseIf xintSettei = P_CON_HAISO_SETTEI_OFF Then
        '配送設定：『未設定』の場合
        xSql = xSql & "	LEFT JOIN [M_配送店舗設定] WITH(NOLOCK) "
        xSql = xSql & "		ON  [M_店舗].[企業CD] = [M_配送店舗設定].[企業CD] "
        xSql = xSql & "		AND [M_店舗].[店舗CD] = [M_配送店舗設定].[店舗CD] "
    End If
    xSql = xSql & "	INNER JOIN ( "
    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, apstrKitenDay, "0", xstrTenpoIdx, xParameterList)
    xSql = xSql & "	) AS WK_選択店舗 "
    xSql = xSql & "		ON  [M_店舗].[企業CD] = [WK_選択店舗].[企業CD] "
    xSql = xSql & "		AND [M_店舗].[店舗CD] = [WK_選択店舗].[店舗CD] "
    xSql = xSql & "	WHERE [M_店舗].[企業CD] = ? "
    xSql = xSql & "	  AND [M_店舗].[店舗CD] <> ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		    '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)		        '配送部門CD:Numeric(4, 0)
    If xintSettei = P_CON_HAISO_SETTEI_ON Then
        '配送設定：『設定』の場合
        xSql = xSql & "  AND [M_配送店舗設定].[配送部門CD] = ? "
        Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)		    '配送部門CD:Numeric(4, 0)
    ElseIf xintSettei = P_CON_HAISO_SETTEI_OFF Then
        '配送設定：『未設定』の場合
        xSql = xSql & "  AND [M_配送店舗設定].[企業CD] IS NULL "
    End If
    xSql = xSql & "	GROUP BY [M_店舗].[企業CD],[M_店舗].[地区CD],[M_地区].[地区名称] "
	'--店舗データ
    xSql = xSql & "	UNION "
    xSql = xSql & "	SELECT "
    xSql = xSql & "		 3 AS 区分 "
    xSql = xSql & "		,[M_店舗].[企業CD] "
    xSql = xSql & "		,0 AS 地区CD "
    xSql = xSql & "		,[M_店舗].[店舗CD] "
    xSql = xSql & "		,[M_店舗].[店舗CD] AS コード "
    xSql = xSql & "		,[M_店舗].[店舗名称] AS 名称 "
    xSql = xSql & "		,[M_店舗].[地区CD] AS 上位地区CD "
    xSql = xSql & "		,[M_地区].[地区名称] AS 上位名称 "
    xSql = xSql & "	FROM [M_地区] WITH(NOLOCK) "
    xSql = xSql & "	INNER JOIN [M_店舗] WITH(NOLOCK) "
    xSql = xSql & "		ON  [M_地区].[地区CD] = [M_店舗].[地区CD] "
    xSql = xSql & "		AND [M_地区].[企業CD] = [M_店舗].[企業CD] "
    If xintSettei = P_CON_HAISO_SETTEI_ON Then
        '配送設定：『設定』の場合
        xSql = xSql & "	INNER JOIN [M_配送店舗設定] WITH(NOLOCK) "
        xSql = xSql & "		ON  [M_店舗].[企業CD] = [M_配送店舗設定].[企業CD] "
        xSql = xSql & "		AND [M_店舗].[店舗CD] = [M_配送店舗設定].[店舗CD] "
    ElseIf xintSettei = P_CON_HAISO_SETTEI_OFF Then
        '配送設定：『未設定』の場合
        xSql = xSql & "	LEFT JOIN [M_配送店舗設定] WITH(NOLOCK) "
        xSql = xSql & "		ON  [M_店舗].[企業CD] = [M_配送店舗設定].[企業CD] "
        xSql = xSql & "		AND [M_店舗].[店舗CD] = [M_配送店舗設定].[店舗CD] "
    End If
    xSql = xSql & "	INNER JOIN ( "
    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, apstrKitenDay, "0", xstrTenpoIdx, xParameterList)
    xSql = xSql & "	) AS WK_選択店舗 "
    xSql = xSql & "		ON  [M_店舗].[企業CD] = [WK_選択店舗].[企業CD] "
    xSql = xSql & "		AND [M_店舗].[店舗CD] = [WK_選択店舗].[店舗CD] "
    xSql = xSql & "	WHERE [M_店舗].[企業CD] = ? "
    xSql = xSql & "	  AND [M_店舗].[店舗CD] <> ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		    '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)		        '配送部門CD:Numeric(4, 0)
    If xintSettei = P_CON_HAISO_SETTEI_ON Then
        '配送設定：『設定』の場合
        xSql = xSql & "  AND [M_配送店舗設定].[配送部門CD] = ? "
        Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)		    '配送部門CD:Numeric(4, 0)
    ElseIf xintSettei = P_CON_HAISO_SETTEI_OFF Then
        '配送設定：『未設定』の場合
        xSql = xSql & "  AND [M_配送店舗設定].[企業CD] IS NULL "
    End If
    xSql = xSql & ") AS 地区店舗 "
    
    '配送データ(通常配送)
    xSql = xSql & "LEFT JOIN ( "
    xSql = xSql & "	SELECT "
    xSql = xSql & "		 [企業CD] "
    xSql = xSql & "		,[配送部門CD] "
    xSql = xSql & "		,[配送ﾊﾟﾀｰﾝCD] "
    xSql = xSql & "		,[地区CD] "
    xSql = xSql & "		,[店舗CD] "
    xSql = xSql & "		,[納品日1] "
    xSql = xSql & "		,[納品日2] "
    xSql = xSql & "		,[納品日3] "
    xSql = xSql & "		,[納品日4] "
    xSql = xSql & "		,[納品日5] "
    xSql = xSql & "		,[納品日6] "
    xSql = xSql & "		,[納品日7] "
    xSql = xSql & "	FROM [M_配送部門用配送基本2014] WITH(NOLOCK) "
    xSql = xSql & "	WHERE [企業CD] = ? "
    xSql = xSql & "	  AND [配送部門CD] = ? "
    xSql = xSql & "	  AND [配送ﾊﾟﾀｰﾝCD] = ? "
    xSql = xSql & "	 ) AS 配送"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)		    '配送部門CD:Numeric(4, 0)
    Call xParameterList.AddNumeric(xintHaiso, 4, 0)		        '配送ﾊﾟﾀｰﾝCD:Numeric(4, 0)
    xSql = xSql & "	ON  [地区店舗].[店舗CD] = [配送].[店舗CD] "
    xSql = xSql & "	AND [地区店舗].[地区CD] = [配送].[地区CD] "
    xSql = xSql & "	AND [地区店舗].[企業CD] = [配送].[企業CD] "

    '配送データ(追加配送)
    xSql = xSql & "LEFT JOIN ( "
    xSql = xSql & "	SELECT "
    xSql = xSql & "		 [企業CD] "
    xSql = xSql & "		,[配送部門CD] "
    xSql = xSql & "		,[配送ﾊﾟﾀｰﾝCD] "
    xSql = xSql & "		,[地区CD] "
    xSql = xSql & "		,[店舗CD] "
    xSql = xSql & "		,[納品日1] "
    xSql = xSql & "		,[納品日2] "
    xSql = xSql & "		,[納品日3] "
    xSql = xSql & "		,[納品日4] "
    xSql = xSql & "		,[納品日5] "
    xSql = xSql & "		,[納品日6] "
    xSql = xSql & "		,[納品日7] "
    xSql = xSql & "	FROM [M_配送部門用配送基本2014_追加] WITH(NOLOCK) "
    xSql = xSql & "	WHERE [企業CD] = ? "
    xSql = xSql & "	  AND [配送部門CD] = ? "
    xSql = xSql & "	  AND [配送ﾊﾟﾀｰﾝCD] = ? "
    xSql = xSql & "	 ) AS 配送_追加"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)		    '配送部門CD:Numeric(4, 0)
    Call xParameterList.AddNumeric(xintHaiso, 4, 0)		        '配送ﾊﾟﾀｰﾝCD:Numeric(4, 0)
    xSql = xSql & "	ON  [地区店舗].[店舗CD] = [配送_追加].[店舗CD] "
    xSql = xSql & "	AND [地区店舗].[地区CD] = [配送_追加].[地区CD] "
    xSql = xSql & "	AND [地区店舗].[企業CD] = [配送_追加].[企業CD] "

    '締時間データ(通常配送)
    xSql = xSql & "LEFT JOIN ( "
    xSql = xSql & "	SELECT "
    xSql = xSql & "		 [企業CD] "
    xSql = xSql & "		,[配送部門CD] "
    xSql = xSql & "		,[配送ﾊﾟﾀｰﾝCD] "
    xSql = xSql & "		,[地区CD] "
    xSql = xSql & "		,[店舗CD] "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 1 THEN [発注締時間] END) AS 締時間1 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 2 THEN [発注締時間] END) AS 締時間2 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 3 THEN [発注締時間] END) AS 締時間3 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 4 THEN [発注締時間] END) AS 締時間4 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 5 THEN [発注締時間] END) AS 締時間5 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 6 THEN [発注締時間] END) AS 締時間6 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 7 THEN [発注締時間] END) AS 締時間7 "
    xSql = xSql & "	FROM [M_発注締時間配送] WITH(NOLOCK) "
    xSql = xSql & "	WHERE [企業CD] = ? "
    xSql = xSql & "	  AND [配送部門CD] = ? "
    xSql = xSql & "	  AND [配送ﾊﾟﾀｰﾝCD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)		    '配送部門CD:Numeric(4, 0)
    Call xParameterList.AddNumeric(xintHaiso, 5, 0)		        '配送ﾊﾟﾀｰﾝCD:Numeric(5, 0)
    xSql = xSql & "	AND   [発注日] = '9999/99/99' "
    xSql = xSql & "	AND   [当日納品区分] = 0 "
    xSql = xSql & "	GROUP BY "
    xSql = xSql & "		[企業CD],[配送部門CD],[配送ﾊﾟﾀｰﾝCD],[地区CD],[店舗CD] "
    xSql = xSql & "	) AS 締時間 "
    xSql = xSql & "	ON  [地区店舗].[店舗CD] = [締時間].[店舗CD] "
    xSql = xSql & "	AND [地区店舗].[地区CD] = [締時間].[地区CD] "
    xSql = xSql & "	AND [地区店舗].[企業CD] = [締時間].[企業CD] "

    '締時間データ(追加配送)
    xSql = xSql & "LEFT JOIN ( "
    xSql = xSql & "	SELECT "
    xSql = xSql & "		 [企業CD] "
    xSql = xSql & "		,[配送部門CD] "
    xSql = xSql & "		,[配送ﾊﾟﾀｰﾝCD] "
    xSql = xSql & "		,[地区CD] "
    xSql = xSql & "		,[店舗CD] "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 1 THEN [発注締時間] END) AS 締時間1 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 2 THEN [発注締時間] END) AS 締時間2 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 3 THEN [発注締時間] END) AS 締時間3 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 4 THEN [発注締時間] END) AS 締時間4 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 5 THEN [発注締時間] END) AS 締時間5 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 6 THEN [発注締時間] END) AS 締時間6 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 7 THEN [発注締時間] END) AS 締時間7 "
    xSql = xSql & "	FROM [M_発注締時間配送_追加] WITH(NOLOCK) "
    xSql = xSql & "	WHERE [企業CD] = ? "
    xSql = xSql & "	  AND [配送部門CD] = ? "
    xSql = xSql & "	  AND [配送ﾊﾟﾀｰﾝCD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)		    '配送部門CD:Numeric(4, 0)
    Call xParameterList.AddNumeric(xintHaiso, 5, 0)		        '配送ﾊﾟﾀｰﾝCD:Numeric(5, 0)
    xSql = xSql & "	AND   [発注日] = '9999/99/99' "
    xSql = xSql & "	AND   [当日納品区分] = 0 "
    xSql = xSql & "	GROUP BY "
    xSql = xSql & "		[企業CD],[配送部門CD],[配送ﾊﾟﾀｰﾝCD],[地区CD],[店舗CD] "
    xSql = xSql & "	) AS 締時間_追加 "
    xSql = xSql & "	ON  [地区店舗].[店舗CD] = [締時間_追加].[店舗CD] "
    xSql = xSql & "	AND [地区店舗].[地区CD] = [締時間_追加].[地区CD] "
    xSql = xSql & "	AND [地区店舗].[企業CD] = [締時間_追加].[企業CD] "

    '--ﾋﾟｯｷﾝｸﾞデータ
    If xintDisplayInfo = P_CON_TUJYO_HAISO Then
        xSql = xSql & "LEFT JOIN [M_配送ﾋﾟｯｷﾝｸﾞ日] AS TBL_ﾋﾟｯｷﾝｸﾞ日 WITH(NOLOCK) "
    Else
        xSql = xSql & "LEFT JOIN [M_配送ﾋﾟｯｷﾝｸﾞ日_追加] AS TBL_ﾋﾟｯｷﾝｸﾞ日 WITH(NOLOCK) "
    End If
    xSql = xSql & "	ON  [地区店舗].[店舗CD] = TBL_ﾋﾟｯｷﾝｸﾞ日.[店舗CD] "
    xSql = xSql & "	AND [地区店舗].[地区CD] = TBL_ﾋﾟｯｷﾝｸﾞ日.[地区CD] "
    xSql = xSql & "	AND [地区店舗].[企業CD] = TBL_ﾋﾟｯｷﾝｸﾞ日.[企業CD] "
    xSql = xSql & "	AND TBL_ﾋﾟｯｷﾝｸﾞ日.[配送部門CD] = ? "
    xSql = xSql & "	AND TBL_ﾋﾟｯｷﾝｸﾞ日.[配送ﾊﾟﾀｰﾝCD] = ? "
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)		    '配送部門CD:Numeric(4, 0)
    Call xParameterList.AddNumeric(xintHaiso, 4, 0)		        '配送ﾊﾟﾀｰﾝCD:Numeric(4, 0)

    '基本配送データ
    xSql = xSql & "LEFT JOIN ( "
    xSql = xSql & "	SELECT "
    xSql = xSql & "		 [企業CD] "
    xSql = xSql & "		,[納品日1] "
    xSql = xSql & "		,[納品日2] "
    xSql = xSql & "		,[納品日3] "
    xSql = xSql & "		,[納品日4] "
    xSql = xSql & "		,[納品日5] "
    xSql = xSql & "		,[納品日6] "
    xSql = xSql & "		,[納品日7] "
    If xintDisplayInfo = P_CON_TUJYO_HAISO Then
        xSql = xSql & "	FROM [M_配送部門用配送基本2014] WITH(NOLOCK) "
    Else
        xSql = xSql & "	FROM [M_配送部門用配送基本2014_追加] WITH(NOLOCK) "
    End If
    xSql = xSql & "	WHERE [企業CD] = ? "
    xSql = xSql & "	  AND [配送部門CD] = ? "
    xSql = xSql & "	  AND [配送ﾊﾟﾀｰﾝCD] = ? "
    xSql = xSql & "	  AND [地区CD] = 0 "
    xSql = xSql & "	  AND [店舗CD] = 0 "
    xSql = xSql & "	 ) AS 基本配送"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)		    '配送部門CD:Numeric(4, 0)
    Call xParameterList.AddNumeric(xintHaiso, 4, 0)		        '配送ﾊﾟﾀｰﾝCD:Numeric(4, 0)
    xSql = xSql & "	ON  [地区店舗].[企業CD] = [基本配送].[企業CD] "

    '地区配送データ
    xSql = xSql & "LEFT JOIN ( "
    xSql = xSql & "	SELECT "
    xSql = xSql & "		 [企業CD] "
    xSql = xSql & "		,[地区CD] "
    xSql = xSql & "		,[納品日1] "
    xSql = xSql & "		,[納品日2] "
    xSql = xSql & "		,[納品日3] "
    xSql = xSql & "		,[納品日4] "
    xSql = xSql & "		,[納品日5] "
    xSql = xSql & "		,[納品日6] "
    xSql = xSql & "		,[納品日7] "
    If xintDisplayInfo = P_CON_TUJYO_HAISO Then
        xSql = xSql & "	FROM [M_配送部門用配送基本2014] WITH(NOLOCK) "
    Else
        xSql = xSql & "	FROM [M_配送部門用配送基本2014_追加] WITH(NOLOCK) "
    End If
    xSql = xSql & "	WHERE [企業CD] = ? "
    xSql = xSql & "	  AND [配送部門CD] = ? "
    xSql = xSql & "	  AND [配送ﾊﾟﾀｰﾝCD] = ? "
    xSql = xSql & "	  AND [地区CD] <> 0 "
    xSql = xSql & "	  AND [店舗CD] = 0 "
    xSql = xSql & "	 ) AS 地区配送"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)		    '配送部門CD:Numeric(4, 0)
    Call xParameterList.AddNumeric(xintHaiso, 4, 0)		        '配送ﾊﾟﾀｰﾝCD:Numeric(4, 0)
    xSql = xSql & "	ON  [地区店舗].[企業CD] = [地区配送].[企業CD] "
    xSql = xSql & "	AND [地区店舗].[上位地区CD] = [地区配送].[地区CD] "

    '基本締時間データ
    xSql = xSql & "LEFT JOIN ( "
    xSql = xSql & "	SELECT "
    xSql = xSql & "		 [企業CD] "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 1 THEN [発注締時間] END) AS 締時間1 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 2 THEN [発注締時間] END) AS 締時間2 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 3 THEN [発注締時間] END) AS 締時間3 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 4 THEN [発注締時間] END) AS 締時間4 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 5 THEN [発注締時間] END) AS 締時間5 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 6 THEN [発注締時間] END) AS 締時間6 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 7 THEN [発注締時間] END) AS 締時間7 "
    If xintDisplayInfo = P_CON_TUJYO_HAISO Then
        xSql = xSql & "	FROM [M_発注締時間配送] WITH(NOLOCK) "
    Else
        xSql = xSql & "	FROM [M_発注締時間配送_追加] WITH(NOLOCK) "
    End If
    
    xSql = xSql & "	WHERE [企業CD] = ? "
    xSql = xSql & "	  AND [配送部門CD] = ? "
    xSql = xSql & "	  AND [配送ﾊﾟﾀｰﾝCD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)		    '配送部門CD:Numeric(4, 0)
    Call xParameterList.AddNumeric(xintHaiso, 5, 0)		        '配送ﾊﾟﾀｰﾝCD:Numeric(5, 0)
    xSql = xSql & "	AND   [発注日] = '9999/99/99' "
    xSql = xSql & "	AND   [当日納品区分] = 0 "
    xSql = xSql & "	AND   [地区CD] = 0 "
    xSql = xSql & "	AND   [店舗CD] = 0 "
    xSql = xSql & "	GROUP BY "
    xSql = xSql & "		[企業CD] "
    xSql = xSql & "	) AS 基本締時間 "
    xSql = xSql & "	ON  [地区店舗].[企業CD] = [基本締時間].[企業CD] "

    '地区締時間データ
    xSql = xSql & "LEFT JOIN ( "
    xSql = xSql & "	SELECT "
    xSql = xSql & "		 [企業CD] "
    xSql = xSql & "		,[地区CD] "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 1 THEN [発注締時間] END) AS 締時間1 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 2 THEN [発注締時間] END) AS 締時間2 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 3 THEN [発注締時間] END) AS 締時間3 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 4 THEN [発注締時間] END) AS 締時間4 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 5 THEN [発注締時間] END) AS 締時間5 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 6 THEN [発注締時間] END) AS 締時間6 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 7 THEN [発注締時間] END) AS 締時間7 "
    If xintDisplayInfo = P_CON_TUJYO_HAISO Then
        xSql = xSql & "	FROM [M_発注締時間配送] WITH(NOLOCK) "
    Else
        xSql = xSql & "	FROM [M_発注締時間配送_追加] WITH(NOLOCK) "
    End If
    xSql = xSql & "	WHERE [企業CD] = ? "
    xSql = xSql & "	  AND [配送部門CD] = ? "
    xSql = xSql & "	  AND [配送ﾊﾟﾀｰﾝCD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)		    '配送部門CD:Numeric(4, 0)
    Call xParameterList.AddNumeric(xintHaiso, 5, 0)		        '配送ﾊﾟﾀｰﾝCD:Numeric(5, 0)
    xSql = xSql & "	AND   [発注日] = '9999/99/99' "
    xSql = xSql & "	AND   [当日納品区分] = 0 "
    xSql = xSql & "	AND   [地区CD] <> 0 "
    xSql = xSql & "	AND   [店舗CD] = 0 "
    xSql = xSql & "	GROUP BY "
    xSql = xSql & "		[企業CD],[地区CD] "
    xSql = xSql & "	) AS 地区締時間 "
    xSql = xSql & "	ON  [地区店舗].[企業CD] = [地区締時間].[企業CD] "
    xSql = xSql & "	AND [地区店舗].[上位地区CD] = [地区締時間].[地区CD] "
    
    If xintDisplayInfo = P_CON_TUIKA_HAISO Then
    '追加配送検索時→上位地区の通常設定データを取得
        '配送
        xSql = xSql & "LEFT JOIN ( "
        xSql = xSql & "	SELECT "
        xSql = xSql & "		 [企業CD] "
        xSql = xSql & "		,[地区CD] "
        xSql = xSql & "		,[納品日1] "
        xSql = xSql & "		,[納品日2] "
        xSql = xSql & "		,[納品日3] "
        xSql = xSql & "		,[納品日4] "
        xSql = xSql & "		,[納品日5] "
        xSql = xSql & "		,[納品日6] "
        xSql = xSql & "		,[納品日7] "
        xSql = xSql & "	FROM [M_配送部門用配送基本2014] WITH(NOLOCK) "        
        xSql = xSql & "	WHERE [企業CD] = ? "
        xSql = xSql & "	  AND [配送部門CD] = ? "
        xSql = xSql & "	  AND [配送ﾊﾟﾀｰﾝCD] = ? "
        xSql = xSql & "	  AND [地区CD] <> 0 "
        xSql = xSql & "	  AND [店舗CD] = 0 "
        xSql = xSql & "	 ) AS 地区配送_通常"
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)		    '配送部門CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(xintHaiso, 4, 0)		        '配送ﾊﾟﾀｰﾝCD:Numeric(4, 0)
        xSql = xSql & "	ON  [地区店舗].[企業CD] = [地区配送_通常].[企業CD] "
        xSql = xSql & "	AND [地区店舗].[上位地区CD] = [地区配送_通常].[地区CD] "
        
        '締時間
        xSql = xSql & "LEFT JOIN ( "
        xSql = xSql & "	SELECT "
        xSql = xSql & "		 [企業CD] "
        xSql = xSql & "		,[地区CD] "
        xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 1 THEN [発注締時間] END) AS 締時間1 "
        xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 2 THEN [発注締時間] END) AS 締時間2 "
        xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 3 THEN [発注締時間] END) AS 締時間3 "
        xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 4 THEN [発注締時間] END) AS 締時間4 "
        xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 5 THEN [発注締時間] END) AS 締時間5 "
        xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 6 THEN [発注締時間] END) AS 締時間6 "
        xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 7 THEN [発注締時間] END) AS 締時間7 "
        xSql = xSql & "	FROM [M_発注締時間配送] WITH(NOLOCK) "
        xSql = xSql & "	WHERE [企業CD] = ? "
        xSql = xSql & "	  AND [配送部門CD] = ? "
        xSql = xSql & "	  AND [配送ﾊﾟﾀｰﾝCD] = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)		    '配送部門CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(xintHaiso, 5, 0)		        '配送ﾊﾟﾀｰﾝCD:Numeric(5, 0)
        xSql = xSql & "	AND   [発注日] = '9999/99/99' "
        xSql = xSql & "	AND   [当日納品区分] = 0 "
        xSql = xSql & "	AND   [地区CD] <> 0 "
        xSql = xSql & "	AND   [店舗CD] = 0 "
        xSql = xSql & "	GROUP BY "
        xSql = xSql & "		[企業CD],[地区CD] "
        xSql = xSql & "	) AS 地区締時間_通常 "
        xSql = xSql & "	ON  [地区店舗].[企業CD] = [地区締時間_通常].[企業CD] "
        xSql = xSql & "	AND [地区店舗].[上位地区CD] = [地区締時間_通常].[地区CD] "
    End If

    '--基本ﾋﾟｯｷﾝｸﾞデータ
    If xintDisplayInfo = P_CON_TUJYO_HAISO Then
        xSql = xSql & "LEFT JOIN [M_配送ﾋﾟｯｷﾝｸﾞ日] AS 基本ﾋﾟｯｷﾝｸﾞ WITH(NOLOCK) "
    Else
        xSql = xSql & "LEFT JOIN [M_配送ﾋﾟｯｷﾝｸﾞ日_追加] AS 基本ﾋﾟｯｷﾝｸﾞ WITH(NOLOCK) "
    End If
    xSql = xSql & "	ON  [地区店舗].[企業CD] = [基本ﾋﾟｯｷﾝｸﾞ].[企業CD] "
    xSql = xSql & "	AND [基本ﾋﾟｯｷﾝｸﾞ].[配送部門CD] = ? "
    xSql = xSql & "	AND [基本ﾋﾟｯｷﾝｸﾞ].[配送ﾊﾟﾀｰﾝCD] = ? "
    xSql = xSql & "	AND [基本ﾋﾟｯｷﾝｸﾞ].[地区CD] = 0 "
    xSql = xSql & "	AND [基本ﾋﾟｯｷﾝｸﾞ].[店舗CD] = 0 "
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)		    '配送部門CD:Numeric(4, 0)
    Call xParameterList.AddNumeric(xintHaiso, 4, 0)		        '配送ﾊﾟﾀｰﾝCD:Numeric(4, 0)

    '--地区ﾋﾟｯｷﾝｸﾞデータ
    If xintDisplayInfo = P_CON_TUJYO_HAISO Then
        xSql = xSql & "LEFT JOIN [M_配送ﾋﾟｯｷﾝｸﾞ日] AS 地区ﾋﾟｯｷﾝｸﾞ WITH(NOLOCK) "
    Else
        xSql = xSql & "LEFT JOIN [M_配送ﾋﾟｯｷﾝｸﾞ日_追加] AS 地区ﾋﾟｯｷﾝｸﾞ WITH(NOLOCK) "
    End If
    xSql = xSql & "	ON  [地区店舗].[企業CD] = [地区ﾋﾟｯｷﾝｸﾞ].[企業CD] "
    xSql = xSql & "	AND [地区店舗].[上位地区CD] = [地区ﾋﾟｯｷﾝｸﾞ].[地区CD] "
    xSql = xSql & "	AND [地区ﾋﾟｯｷﾝｸﾞ].[配送部門CD] = ? "
    xSql = xSql & "	AND [地区ﾋﾟｯｷﾝｸﾞ].[配送ﾊﾟﾀｰﾝCD] = ? "
    xSql = xSql & "	AND [地区ﾋﾟｯｷﾝｸﾞ].[地区CD] <> 0 "
    xSql = xSql & "	AND [地区ﾋﾟｯｷﾝｸﾞ].[店舗CD] = 0 "
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)		    '配送部門CD:Numeric(4, 0)
    Call xParameterList.AddNumeric(xintHaiso, 4, 0)		        '配送ﾊﾟﾀｰﾝCD:Numeric(4, 0)
    
    If apintDefault_ShoriMode = P_CON_SHORI_MODE_COPY AND xintKensaku = P_CON_KENSAKU_HAISO Then
    '*複写検索時→比較対象の同一階層のﾋﾟｯｷﾝｸﾞ設定を取得
        If xintDisplayInfo = P_CON_TUJYO_HAISO Then
            xSql = xSql & "LEFT JOIN [M_配送ﾋﾟｯｷﾝｸﾞ日_追加] AS TBL_ﾋﾟｯｷﾝｸﾞ日_比較 WITH(NOLOCK) "
        Else
            xSql = xSql & "LEFT JOIN [M_配送ﾋﾟｯｷﾝｸﾞ日] AS TBL_ﾋﾟｯｷﾝｸﾞ日_比較 WITH(NOLOCK) "
        End If
        xSql = xSql & "	ON  [地区店舗].[店舗CD] = TBL_ﾋﾟｯｷﾝｸﾞ日_比較.[店舗CD] "
        xSql = xSql & "	AND [地区店舗].[地区CD] = TBL_ﾋﾟｯｷﾝｸﾞ日_比較.[地区CD] "
        xSql = xSql & "	AND [地区店舗].[企業CD] = TBL_ﾋﾟｯｷﾝｸﾞ日_比較.[企業CD] "
        xSql = xSql & "	AND TBL_ﾋﾟｯｷﾝｸﾞ日_比較.[配送部門CD] = ? "
        xSql = xSql & "	AND TBL_ﾋﾟｯｷﾝｸﾞ日_比較.[配送ﾊﾟﾀｰﾝCD] = ? "
        Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)		    '配送部門CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(xintHaiso, 4, 0)		        '配送ﾊﾟﾀｰﾝCD:Numeric(4, 0)
    End If
        
    '--取得条件
    xstrJyoken = "WHERE"
    
    If apintDefault_ShoriMode = P_CON_SHORI_MODE_COPY and xintDisplayInfo = P_CON_TUIKA_HAISO Then
        '複写処理且つ、追加配送の場合、条件追加(同一階層の通常配送存在チェック)
        xSql = xSql & "	WHERE [配送].[企業CD] IS NOT NULL "
        xSql = xSql & "	AND [締時間].[企業CD] IS NOT NULL "
            
        xstrJyoken = "AND"
    End If

    If xintKobetu = P_CON_KOBETU_ONLY Then
        '個別設定の登録データのみ表示を選択時
        If xintKensaku = P_CON_KENSAKU_HAISO Then
            '配送選択時
            If xintDisplayInfo = P_CON_TUJYO_HAISO Then
                '*通常設定検索時
                xSql = xSql & xstrJyoken & " (   [配送].[納品日1] IS NOT NULL "
                xSql = xSql & "	 OR [配送].[納品日2] IS NOT NULL "
                xSql = xSql & "	 OR [配送].[納品日3] IS NOT NULL "
                xSql = xSql & "	 OR [配送].[納品日4] IS NOT NULL "
                xSql = xSql & "	 OR [配送].[納品日5] IS NOT NULL "
                xSql = xSql & "	 OR [配送].[納品日6] IS NOT NULL "
                xSql = xSql & "	 OR [配送].[納品日7] IS NOT NULL "
                xSql = xSql & "	) "
            Else
                '*追加設定検索時
                xSql = xSql & xstrJyoken & " (   [配送_追加].[納品日1] IS NOT NULL "
                xSql = xSql & "	 OR [配送_追加].[納品日2] IS NOT NULL "
                xSql = xSql & "	 OR [配送_追加].[納品日3] IS NOT NULL "
                xSql = xSql & "	 OR [配送_追加].[納品日4] IS NOT NULL "
                xSql = xSql & "	 OR [配送_追加].[納品日5] IS NOT NULL "
                xSql = xSql & "	 OR [配送_追加].[納品日6] IS NOT NULL "
                xSql = xSql & "	 OR [配送_追加].[納品日7] IS NOT NULL "
                xSql = xSql & "	) "
            End If
        ElseIf xintKensaku = P_CON_KENSAKU_SHIME Then
            '締時間選択時
            If xintDisplayInfo = P_CON_TUJYO_HAISO Then
                '*通常設定検索時
                xSql = xSql & xstrJyoken & " (   [締時間].[締時間1]  IS NOT NULL "
                xSql = xSql & "	 OR [締時間].[締時間2]  IS NOT NULL "
                xSql = xSql & "	 OR [締時間].[締時間3]  IS NOT NULL "
                xSql = xSql & "	 OR [締時間].[締時間4]  IS NOT NULL "
                xSql = xSql & "	 OR [締時間].[締時間5]  IS NOT NULL "
                xSql = xSql & "	 OR [締時間].[締時間6]  IS NOT NULL "
                xSql = xSql & "	 OR [締時間].[締時間7]  IS NOT NULL "
                xSql = xSql & "	 ) "
            Else
                xSql = xSql & xstrJyoken & " (   [締時間_追加].[締時間1]  IS NOT NULL "
                xSql = xSql & "	 OR [締時間_追加].[締時間2]  IS NOT NULL "
                xSql = xSql & "	 OR [締時間_追加].[締時間3]  IS NOT NULL "
                xSql = xSql & "	 OR [締時間_追加].[締時間4]  IS NOT NULL "
                xSql = xSql & "	 OR [締時間_追加].[締時間5]  IS NOT NULL "
                xSql = xSql & "	 OR [締時間_追加].[締時間6]  IS NOT NULL "
                xSql = xSql & "	 OR [締時間_追加].[締時間7]  IS NOT NULL "
                xSql = xSql & "	 ) "
            End If
        End If
    End If
    
    xSql = xSql & "ORDER BY "
    xSql = xSql & "  [地区店舗].[上位地区CD] "
    xSql = xSql & " ,[地区店舗].[店舗CD] "


    If apintDefault_ShoriMode = P_CON_SHORI_MODE_MEISAI Then
        '初期画面
        Select Case cfMkSearchTbl_Param(xSQL, xParameterList, xintPageHoukou, aplngMeisaiDispCnt, apintRcdNumber, xListCnt, apListTbl, "afCreateSQL(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	    Case SQL_NG
		    apintResult = P_CON_MEISAI_RESULT_ERROR
            Exit Function
	    Case SQL_DATA_NONE
		    apintResult = P_CON_MEISAI_RESULT_DATA_NONE
            Exit Function
	    Case Else
		    'SQL_SUCCESS
		    apintMeisaiAllCnt = xListCnt
	    End Select
	Else
	    '複写設定画面(ページ遷移処理がないため初期画面とは違う関数を使用)
        Select Case cfMkArraySearchData_Param(xSQL, xParameterList, xListCnt, apListTbl, "afCreateSQL(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	    Case SQL_NG
		    apintResult = P_CON_MEISAI_RESULT_ERROR
            Exit Function
	    Case SQL_DATA_NONE
		    apintResult = P_CON_MEISAI_RESULT_DATA_NONE
            Exit Function
	    Case Else
		    'SQL_SUCCESS
	    End Select
    End If

	Set xParameterList = Nothing

	afCreateSQL	= True

End Function


Function afCreateHolidaySQL()
'************************************************************************
'*	関数名		: Function afCreateHolidaySQL()
'*	機能概要	: 明細(その他休日データ)取得SQLの作成
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 無し
'*  更新履歴    : Rev 13.10.23 新規作成 by 内田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xStart
	Dim xEnd
	Dim xstrArrTemp

	afCreateHolidaySQL = False

	Set xParameterList = New ParameterList
	
    '----------------------------------------------
    '　その他休日データ取得処理
    '----------------------------------------------
    '--基本データ
	xSql = ""	
    xSql = xSql & "SELECT "
    xSql = xSql & "	 [地区CD] "
    xSql = xSql & " ,[店舗CD] "
    xSql = xSql & "	,[第何曜日] "
    xSql = xSql & "	,[曜日] "
    xSql = xSql & "FROM [M_配送部門用配送休日設定] "
    xSql = xSql & "WHERE [企業CD] = ? "
    xSql = xSql & "AND   [配送部門CD] = ? "
    xSql = xSql & "AND   [配送ﾊﾟﾀｰﾝCD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	    '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)		    '配送部門CD:Numeric(4, 0)
    Call xParameterList.AddNumeric(xintHaiso, 4, 0)		        '配送パターンCD:Numeric(4, 0)
    xSql = xSql & "AND   [地区CD] = 0 "
    xSql = xSql & "AND   [店舗CD] = 0 "

    '--地区データ
    xSql = xSql & "UNION "
    xSql = xSql & "SELECT "
    xSql = xSql & "	 [地区CD] "
    xSql = xSql & " ,[店舗CD] "
    xSql = xSql & "	,[第何曜日] "
    xSql = xSql & "	,[曜日] "
    xSql = xSql & "FROM [M_配送部門用配送休日設定] "
    xSql = xSql & "WHERE [企業CD] = ? "
    xSql = xSql & "AND   [配送部門CD] = ? "
    xSql = xSql & "AND   [配送ﾊﾟﾀｰﾝCD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	    '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)		    '配送部門CD:Numeric(4, 0)
    Call xParameterList.AddNumeric(xintHaiso, 4, 0)		        '配送パターンCD:Numeric(4, 0)
    xSql = xSql & "AND   [地区CD] <> 0 "
    xSql = xSql & "AND   [店舗CD] = 0 "

    '--店舗データ
    xSql = xSql & "UNION "
    xSql = xSql & "SELECT "
    xSql = xSql & "	 [地区CD] "
    xSql = xSql & " ,[店舗CD] "
    xSql = xSql & "	,[第何曜日] "
    xSql = xSql & "	,[曜日] "
    xSql = xSql & "FROM [M_配送部門用配送休日設定] "
    xSql = xSql & "WHERE [企業CD] = ? "
    xSql = xSql & "AND   [配送部門CD] = ? "
    xSql = xSql & "AND   [配送ﾊﾟﾀｰﾝCD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	    '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)		    '配送部門CD:Numeric(4, 0)
    Call xParameterList.AddNumeric(xintHaiso, 4, 0)		        '配送パターンCD:Numeric(4, 0)
    xSql = xSql & "AND   [地区CD] = 0 "
    If afIsExistSelect(xstrTenpoCD) = 1 Then
        '選択店舗CDに"選択無し"が含まれていない場合
        xstrArrTemp = Split(xstrTenpoCD, ",")
        xSql = xSql & "	AND   [店舗CD] IN ("
        For xIdx = 0 To Ubound(xstrArrTemp)
            If xIdx = 0 Then
                xSql = xSql & "?"
            Else
                xSql = xSql & ", ?"
            End If
            Call xParameterList.AddNumeric(Trim(xstrArrTemp(xIdx)), 4, 0)   '店舗CD:Numeric(12, 0)
        Next
        xSql = xSql & ") "
    End If
    xSql = xSql & "AND   [店舗CD] <> 0 "

    xSql = xSql & "ORDER BY "
    xSql = xSql & "  [地区CD] "
    xSql = xSql & " ,[店舗CD]"
    xSql = xSql & " ,[第何曜日]"
    xSql = xSql & " ,[曜日]"

	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apintSearchHolidayListCnt, apstrSearchHolidayList, "afCreateHolidaySQL(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintResult = P_CON_MEISAI_RESULT_ERROR
        Exit Function
	Case Else
		'SQL_SUCCESS
	End Select
    
	Set xParameterList = Nothing

	afCreateHolidaySQL	= True

End Function

Function afIsExistSelect(ByVal vSelectValues)
'************************************************************************
'*  関数名      : Function afIsExistSelect()
'*  機能概要    : 選択有無の判定処理
'*  引数        : ByVal vSelectValues : 選択値(IN)
'*  戻り値      : 0:"選択無し"の選択時、1:"選択無し"以外の選択時
'*  備考        :
'*  更新履歴    : Rev 13.10.23 新規作成 by 内田
'************************************************************************
	afIsExistSelect = cfIIf(InStr("," & vSelectValues & "," , ",0,") <> 0, 0, 1)
End Function

	
%>
