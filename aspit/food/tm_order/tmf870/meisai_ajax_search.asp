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
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/eigyosho/EigyoshoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/eigyosho/EigyoshoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/eigyosho/EigyoshoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/eigyosho/EigyoshoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch_js.asp"-->

<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf870/const.asp"-->
<!--#INCLUDE FILE="../tmf870/default_vbs.asp"-->
<!--#INCLUDE FILE="../tmf870/meisai_vbs.asp"-->
<!--#INCLUDE FILE="../tmf870/meisai_ajax_search_html.asp"-->
<!--#INCLUDE FILE="../tmf870/copy_vbs.asp"-->
<!--#INCLUDE FILE="../tmf870/copy_ajax_redisplay.asp"-->

<%
'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理(初期画面、複写画面共通)
'*  備考        : 
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'*              : Rev 14.5.19 追加配送設定機能追加 by 内田
'*              : Rev 14.9.29 追加配送設定機能を追加(文言修正) by 森川
'************************************************************************
	'■変数宣言
	Dim xintList				'選択データの値（企業CD）
	Dim xstrListName			'選択データのテキスト（企業名称）

	'tmf870
	Dim xlngEigyosho			'営業所CD
	Dim xstrEigyoshoNm			'営業所名称
	Dim xlngKigyo				'企業CD
	Dim xstrKigyoNm				'企業名称
	Dim xstrTenpo               '店舗CD
    Dim xstrTenpoNm             '店舗名称
	Dim xintHaiso				'配送パターンCD
	Dim xstrHaisoNm			    '配送パターン名称
	Dim xintKobetu				'表示条件1
	Dim xintJyoui				'表示条件2
	Dim xintTorihiki			'表示条件3
	Dim xintKensaku				'検索条件
	Dim xintDisplayInfo			'表示情報
    Dim xintUseTuikaHaisoKbn    '追加配送設定可能区分(0:設定不可 1:設定可能)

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
    Dim xintCopyFromIkoFlg
    Dim xstrSelectedKigyoCD     '複写処理時の選択企業CD(カンマ区切り)
	
On Error Resume Next
	'--------------------------------------------------
	' POSTされた値を取得
	'--------------------------------------------------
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
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'*              : Rev 14.5.19 追加配送設定機能追加 by 内田
'************************************************************************
	Dim xstrRequest
	
	'----------------------------------------------
	'　セッション/システム値/初期値を取得
	'----------------------------------------------
	apstrSessionID		= Session.SessionID
	apintFcMode			= G_CON_FC_MODE_NORMAL
	aplngTenpoCd		= Trim(CStr(Session("wk_BrcCD")))
	apintDefault_ShoriMode = cfRequestToCInt("intShoriMode", 1)
	
    If apintDefault_ShoriMode = P_CON_SHORI_MODE_COPY Then
        '複写処理
        aplngCopyFrom_KigyoCD       = cfRequestToCLng("lngCopyFromKigyo", 0)
        aplngCopyFrom_SEigyoshoCD   = cfRequestToCLng("lngCopyFromEigyosho", 0)
        apintCopyFrom_TenpoCD       = cfRequestToCInt("intCopyFromTenpo", 0)
        apintCopyFrom_HaisoCD       = cfRequestToCInt("intCopyFromHaiso", 0)
        apintCopyFrom_Nohinbi_0     = cfRequestToCInt("intCopyFromNohinbi_0", 0)
        apintCopyFrom_Nohinbi_1     = cfRequestToCInt("intCopyFromNohinbi_1", 0)
        apintCopyFrom_Nohinbi_2     = cfRequestToCInt("intCopyFromNohinbi_2", 0)
        apintCopyFrom_Nohinbi_3     = cfRequestToCInt("intCopyFromNohinbi_3", 0)
        apintCopyFrom_Nohinbi_4     = cfRequestToCInt("intCopyFromNohinbi_4", 0)
        apintCopyFrom_Nohinbi_5     = cfRequestToCInt("intCopyFromNohinbi_5", 0)
        apintCopyFrom_Nohinbi_6     = cfRequestToCInt("intCopyFromNohinbi_6", 0)
        xintCopyFromIkoFlg          = cfRequestToCInt("intCopyFromIkoFlg", 0)
        xstrSelectedKigyoCD         = cfRequestToCStr("strSelectedKigyoCD")

 	    xintDisplayInfo		        = cfRequestToCInt("intCopyTuikaHaisoKbn", P_CON_TUJYO_HAISO)
    Else
        '明細表示処理
 	    xintDisplayInfo		        = cfRequestToCInt("intDisplayInfo", P_CON_TUJYO_HAISO)
    End If

    apintResult         = ""

	Set objBASP = Server.CreateObject("BASP21")
	apstrLogName        = cfRequestToCStr("strLogName")
	apstrSysDate        = cfRequestToCStr("strSysDate")
	xlngEigyosho        = cfRequestToCLng("lngEigyosho", 0)
	If xlngEigyosho = 0 Then
	    '選択無しだと名称が取得できないことがあるので設定する
        xstrEigyoshoNm      = "選択無し"
    Else
        xstrEigyoshoNm      = cfRequestToCStrWithBASP("strEigyoshoNm", objBASP)
    End If

    xlngKigyo           = cfRequestToCLng("lngKigyo", 0)
    If xlngKigyo = 0 Then
	    '選択無しだと名称が取得できないことがあるので設定する
        xstrKigyoNm         = "選択無し"
	Else
	    xstrKigyoNm         = cfRequestToCStrWithBASP("strKigyoNm", objBASP)
	End If
	xstrTenpo           = cfRequestToCStr("intTenpo")
	xstrTenpoNm         = cfRequestToCStrWithBASP("strTenpoNm", objBASP)
	xintHaiso           = cfRequestToCInt("intHaiso", 0)
	xstrHaisoNm         = cfRequestToCStrWithBASP("strHaisoNm", objBASP)
	xintKobetu          = cfRequestToCInt("intKobetu", 0)
	xintJyoui           = cfRequestToCInt("intJyoui", 0)
	xintTorihiki        = cfRequestToCInt("intTorihiki", 0)
	xintKensaku         = cfRequestToCInt("intKensaku", 0)
	aplngDispPage		= cfRequestToCInt("lngDispPage", 0)			'-- 表示のページ数
	aplngMeisaiDispCnt	= cfRequestToCLng("lngMeisaiDispCnt", 0)	'-- 表示件数（明細セレクト）
	xintPageHoukou      = cfRequestToCInt("intPageHoukou", 0)		'-- ページ遷移方向
    apintRcdNumber      = cfRequestToCInt("intRcdNumber", 0)		'-- 検索開始レコード位置
    xintUseTuikaHaisoKbn = cfRequestToCInt("intUseTuikaHaisoKbn", 0)

	Set objBASP = Nothing

End Sub

	
Sub asMeisai_Search_ajaxMain()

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

Function afCreateSQL()
'************************************************************************
'*	関数名		: Function afCreateSQL()
'*	機能概要	: 明細取得SQLの作成
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 無し
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'*              : Rev 14.5.19 追加配送設定機能追加 by 内田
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
    xSql = xSql & "	 [企業営業所店舗].[区分] "
    xSql = xSql & "	,[企業営業所店舗].[企業CD] "
    xSql = xSql & " ,[企業営業所店舗].[営業所CD] "
    xSql = xSql & "	,[企業営業所店舗].[店舗CD] "
    xSql = xSql & "	,[企業営業所店舗].[コード] "
    xSql = xSql & "	,[企業営業所店舗].[名称] "
    xSql = xSql & "	,[企業営業所店舗].[上位名称] "
    xSql = xSql & "	,[企業営業所店舗].[仕入先営業所CD] "
    xSql = xSql & "	,[企業営業所店舗].[上位企業名称] "
    If xintDisplayInfo = P_CON_TUJYO_HAISO Then
        '◆通常配送検索時
        '上位情報を表示するのでそれぞれの上位情報を取得(企業→自身、営業所→企業、店舗→営業所→なければ企業)
        '納品日
        xSql = xSql & "	,CASE WHEN [M_配送基本2014].[企業CD] IS NOT NULL "
        xSql = xSql & "	    THEN [M_配送基本2014].[納品日1] "
        xSql = xSql & "	    ELSE CASE WHEN [営業所配送].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [営業所配送].[納品日1] "
        xSql = xSql & "	         ELSE [企業配送].[納品日1] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS 納品日1 "
        xSql = xSql & "	,CASE WHEN [M_配送基本2014].[企業CD] IS NOT NULL "
        xSql = xSql & "	    THEN [M_配送基本2014].[納品日2] "
        xSql = xSql & "	    ELSE CASE WHEN [営業所配送].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [営業所配送].[納品日2] "
        xSql = xSql & "	         ELSE [企業配送].[納品日2] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS 納品日2 "
        xSql = xSql & "	,CASE WHEN [M_配送基本2014].[企業CD] IS NOT NULL "
        xSql = xSql & "	    THEN [M_配送基本2014].[納品日3] "
        xSql = xSql & "	    ELSE CASE WHEN [営業所配送].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [営業所配送].[納品日3] "
        xSql = xSql & "	         ELSE [企業配送].[納品日3] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS 納品日3 "
        xSql = xSql & "	,CASE WHEN [M_配送基本2014].[企業CD] IS NOT NULL "
        xSql = xSql & "	    THEN [M_配送基本2014].[納品日4] "
        xSql = xSql & "	    ELSE CASE WHEN [営業所配送].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [営業所配送].[納品日4] "
        xSql = xSql & "	         ELSE [企業配送].[納品日4] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS 納品日4 "
        xSql = xSql & "	,CASE WHEN [M_配送基本2014].[企業CD] IS NOT NULL "
        xSql = xSql & "	    THEN [M_配送基本2014].[納品日5] "
        xSql = xSql & "	    ELSE CASE WHEN [営業所配送].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [営業所配送].[納品日5] "
        xSql = xSql & "	         ELSE [企業配送].[納品日5] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS 納品日5 "
        xSql = xSql & "	,CASE WHEN [M_配送基本2014].[企業CD] IS NOT NULL "
        xSql = xSql & "	    THEN [M_配送基本2014].[納品日6] "
        xSql = xSql & "	    ELSE CASE WHEN [営業所配送].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [営業所配送].[納品日6] "
        xSql = xSql & "	         ELSE [企業配送].[納品日6] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS 納品日6 "
        xSql = xSql & "	,CASE WHEN [M_配送基本2014].[企業CD] IS NOT NULL "
        xSql = xSql & "	    THEN [M_配送基本2014].[納品日7] "
        xSql = xSql & "	    ELSE CASE WHEN [営業所配送].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [営業所配送].[納品日7] "
        xSql = xSql & "	         ELSE [企業配送].[納品日7] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS 納品日7 "
        'ﾋﾟｯｷﾝｸﾞ日
        xSql = xSql & "	,CASE WHEN [M_配送基本2014].[企業CD] IS NOT NULL "
        xSql = xSql & "	    THEN [M_配送基本2014].[ﾋﾟｯｷﾝｸﾞ日1] "
        xSql = xSql & "	    ELSE CASE WHEN [営業所配送].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [営業所配送].[ﾋﾟｯｷﾝｸﾞ日1] "
        xSql = xSql & "	         ELSE [企業配送].[ﾋﾟｯｷﾝｸﾞ日1] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS ﾋﾟｯｷﾝｸﾞ日1 "
        xSql = xSql & "	,CASE WHEN [M_配送基本2014].[企業CD] IS NOT NULL "
        xSql = xSql & "	    THEN [M_配送基本2014].[ﾋﾟｯｷﾝｸﾞ日2] "
        xSql = xSql & "	    ELSE CASE WHEN [営業所配送].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [営業所配送].[ﾋﾟｯｷﾝｸﾞ日2] "
        xSql = xSql & "	         ELSE [企業配送].[ﾋﾟｯｷﾝｸﾞ日2] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS ﾋﾟｯｷﾝｸﾞ日2 "
        xSql = xSql & "	,CASE WHEN [M_配送基本2014].[企業CD] IS NOT NULL "
        xSql = xSql & "	    THEN [M_配送基本2014].[ﾋﾟｯｷﾝｸﾞ日3] "
        xSql = xSql & "	    ELSE CASE WHEN [営業所配送].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [営業所配送].[ﾋﾟｯｷﾝｸﾞ日3] "
        xSql = xSql & "	         ELSE [企業配送].[ﾋﾟｯｷﾝｸﾞ日3] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS ﾋﾟｯｷﾝｸﾞ日3 "
        xSql = xSql & "	,CASE WHEN [M_配送基本2014].[企業CD] IS NOT NULL "
        xSql = xSql & "	    THEN [M_配送基本2014].[ﾋﾟｯｷﾝｸﾞ日4] "
        xSql = xSql & "	    ELSE CASE WHEN [営業所配送].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [営業所配送].[ﾋﾟｯｷﾝｸﾞ日4] "
        xSql = xSql & "	         ELSE [企業配送].[ﾋﾟｯｷﾝｸﾞ日4] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS ﾋﾟｯｷﾝｸﾞ日4 "
        xSql = xSql & "	,CASE WHEN [M_配送基本2014].[企業CD] IS NOT NULL "
        xSql = xSql & "	    THEN [M_配送基本2014].[ﾋﾟｯｷﾝｸﾞ日5] "
        xSql = xSql & "	    ELSE CASE WHEN [営業所配送].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [営業所配送].[ﾋﾟｯｷﾝｸﾞ日5] "
        xSql = xSql & "	         ELSE [企業配送].[ﾋﾟｯｷﾝｸﾞ日5] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS ﾋﾟｯｷﾝｸﾞ日5 "
        xSql = xSql & "	,CASE WHEN [M_配送基本2014].[企業CD] IS NOT NULL "
        xSql = xSql & "	    THEN [M_配送基本2014].[ﾋﾟｯｷﾝｸﾞ日6] "
        xSql = xSql & "	    ELSE CASE WHEN [営業所配送].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [営業所配送].[ﾋﾟｯｷﾝｸﾞ日6] "
        xSql = xSql & "	         ELSE [企業配送].[ﾋﾟｯｷﾝｸﾞ日6] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS ﾋﾟｯｷﾝｸﾞ日6 "
        xSql = xSql & "	,CASE WHEN [M_配送基本2014].[企業CD] IS NOT NULL "
        xSql = xSql & "	    THEN [M_配送基本2014].[ﾋﾟｯｷﾝｸﾞ日7] "
        xSql = xSql & "	    ELSE CASE WHEN [営業所配送].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [営業所配送].[ﾋﾟｯｷﾝｸﾞ日7] "
        xSql = xSql & "	         ELSE [企業配送].[ﾋﾟｯｷﾝｸﾞ日7] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS ﾋﾟｯｷﾝｸﾞ日7 "
        '締時間
        xSql = xSql & "	,CASE WHEN [締時間].[企業CD] IS NOT NULL "
        xSql = xSql & "	    THEN [締時間].[締時間1] "
        xSql = xSql & "	    ELSE CASE WHEN [営業所締時間].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [営業所締時間].[締時間1] "
        xSql = xSql & "	         ELSE [企業締時間].[締時間1] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS 締時間1 "
        xSql = xSql & "	,CASE WHEN [締時間].[企業CD] IS NOT NULL "
        xSql = xSql & "	    THEN [締時間].[締時間2] "
        xSql = xSql & "	    ELSE CASE WHEN [営業所締時間].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [営業所締時間].[締時間2] "
        xSql = xSql & "	         ELSE [企業締時間].[締時間2] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS 締時間2 "
        xSql = xSql & "	,CASE WHEN [締時間].[企業CD] IS NOT NULL "
        xSql = xSql & "	    THEN [締時間].[締時間3] "
        xSql = xSql & "	    ELSE CASE WHEN [営業所締時間].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [営業所締時間].[締時間3] "
        xSql = xSql & "	         ELSE [企業締時間].[締時間3] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS 締時間3 "
        xSql = xSql & "	,CASE WHEN [締時間].[企業CD] IS NOT NULL "
        xSql = xSql & "	    THEN [締時間].[締時間4] "
        xSql = xSql & "	    ELSE CASE WHEN [営業所締時間].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [営業所締時間].[締時間4] "
        xSql = xSql & "	         ELSE [企業締時間].[締時間4] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS 締時間4 "
        xSql = xSql & "	,CASE WHEN [締時間].[企業CD] IS NOT NULL "
        xSql = xSql & "	    THEN [締時間].[締時間5] "
        xSql = xSql & "	    ELSE CASE WHEN [営業所締時間].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [営業所締時間].[締時間5] "
        xSql = xSql & "	         ELSE [企業締時間].[締時間5] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS 締時間5 "
        xSql = xSql & "	,CASE WHEN [締時間].[企業CD] IS NOT NULL "
        xSql = xSql & "	    THEN [締時間].[締時間6] "
        xSql = xSql & "	    ELSE CASE WHEN [営業所締時間].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [営業所締時間].[締時間6] "
        xSql = xSql & "	         ELSE [企業締時間].[締時間6] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS 締時間6 "
        xSql = xSql & "	,CASE WHEN [締時間].[企業CD] IS NOT NULL "
        xSql = xSql & "	    THEN [締時間].[締時間7] "
        xSql = xSql & "	    ELSE CASE WHEN [営業所締時間].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [営業所締時間].[締時間7] "
        xSql = xSql & "	         ELSE [企業締時間].[締時間7] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS 締時間7 "
    Else
        '◆追加配送検索時
        '同一階層に通常配送設定があれば上位の設定は取得しない（店舗のレコードは上位営業所の通常設定があれば営業所の設定までしか取得しない）
        '納品日
        xSql = xSql & "	,CASE WHEN [M_配送基本2014].[企業CD] IS NOT NULL OR [M_配送基本2014_追加].[企業CD] IS NOT NULL OR ([営業所配送_通常].[企業CD] IS NOT NULL AND [営業所配送].[企業CD] IS NULL) "
        xSql = xSql & "	    THEN [M_配送基本2014_追加].[納品日1] "
        xSql = xSql & "	    ELSE CASE WHEN [営業所配送].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [営業所配送].[納品日1] "
        xSql = xSql & "	         ELSE [企業配送].[納品日1] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS 納品日1 "
        xSql = xSql & "	,CASE WHEN [M_配送基本2014].[企業CD] IS NOT NULL OR [M_配送基本2014_追加].[企業CD] IS NOT NULL OR ([営業所配送_通常].[企業CD] IS NOT NULL AND [営業所配送].[企業CD] IS NULL) "
        xSql = xSql & "	    THEN [M_配送基本2014_追加].[納品日2] "
        xSql = xSql & "	    ELSE CASE WHEN [営業所配送].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [営業所配送].[納品日2] "
        xSql = xSql & "	         ELSE [企業配送].[納品日2] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS 納品日2 "
        xSql = xSql & "	,CASE WHEN [M_配送基本2014].[企業CD] IS NOT NULL OR [M_配送基本2014_追加].[企業CD] IS NOT NULL OR ([営業所配送_通常].[企業CD] IS NOT NULL AND [営業所配送].[企業CD] IS NULL) "
        xSql = xSql & "	    THEN [M_配送基本2014_追加].[納品日3] "
        xSql = xSql & "	    ELSE CASE WHEN [営業所配送].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [営業所配送].[納品日3] "
        xSql = xSql & "	         ELSE [企業配送].[納品日3] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS 納品日3 "
        xSql = xSql & "	,CASE WHEN [M_配送基本2014].[企業CD] IS NOT NULL OR [M_配送基本2014_追加].[企業CD] IS NOT NULL OR ([営業所配送_通常].[企業CD] IS NOT NULL AND [営業所配送].[企業CD] IS NULL) "
        xSql = xSql & "	    THEN [M_配送基本2014_追加].[納品日4] "
        xSql = xSql & "	    ELSE CASE WHEN [営業所配送].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [営業所配送].[納品日4] "
        xSql = xSql & "	         ELSE [企業配送].[納品日4] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS 納品日4 "
        xSql = xSql & "	,CASE WHEN [M_配送基本2014].[企業CD] IS NOT NULL OR [M_配送基本2014_追加].[企業CD] IS NOT NULL OR ([営業所配送_通常].[企業CD] IS NOT NULL AND [営業所配送].[企業CD] IS NULL) "
        xSql = xSql & "	    THEN [M_配送基本2014_追加].[納品日5] "
        xSql = xSql & "	    ELSE CASE WHEN [営業所配送].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [営業所配送].[納品日5] "
        xSql = xSql & "	         ELSE [企業配送].[納品日5] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS 納品日5 "
        xSql = xSql & "	,CASE WHEN [M_配送基本2014].[企業CD] IS NOT NULL OR [M_配送基本2014_追加].[企業CD] IS NOT NULL OR ([営業所配送_通常].[企業CD] IS NOT NULL AND [営業所配送].[企業CD] IS NULL) "
        xSql = xSql & "	    THEN [M_配送基本2014_追加].[納品日6] "
        xSql = xSql & "	    ELSE CASE WHEN [営業所配送].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [営業所配送].[納品日6] "
        xSql = xSql & "	         ELSE [企業配送].[納品日6] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS 納品日6 "
        xSql = xSql & "	,CASE WHEN [M_配送基本2014].[企業CD] IS NOT NULL OR [M_配送基本2014_追加].[企業CD] IS NOT NULL OR ([営業所配送_通常].[企業CD] IS NOT NULL AND [営業所配送].[企業CD] IS NULL) "
        xSql = xSql & "	    THEN [M_配送基本2014_追加].[納品日7] "
        xSql = xSql & "	    ELSE CASE WHEN [営業所配送].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [営業所配送].[納品日7] "
        xSql = xSql & "	         ELSE [企業配送].[納品日7] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS 納品日7 "
        'ﾋﾟｯｷﾝｸﾞ日
        xSql = xSql & "	,CASE WHEN [M_配送基本2014].[企業CD] IS NOT NULL OR [M_配送基本2014_追加].[企業CD] IS NOT NULL OR ([営業所配送_通常].[企業CD] IS NOT NULL AND [営業所配送].[企業CD] IS NULL) "
        xSql = xSql & "	    THEN [M_配送基本2014_追加].[ﾋﾟｯｷﾝｸﾞ日1] "
        xSql = xSql & "	    ELSE CASE WHEN [営業所配送].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [営業所配送].[ﾋﾟｯｷﾝｸﾞ日1] "
        xSql = xSql & "	         ELSE [企業配送].[ﾋﾟｯｷﾝｸﾞ日1] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS ﾋﾟｯｷﾝｸﾞ日1 "
        xSql = xSql & "	,CASE WHEN [M_配送基本2014].[企業CD] IS NOT NULL OR [M_配送基本2014_追加].[企業CD] IS NOT NULL OR ([営業所配送_通常].[企業CD] IS NOT NULL AND [営業所配送].[企業CD] IS NULL) "
        xSql = xSql & "	    THEN [M_配送基本2014_追加].[ﾋﾟｯｷﾝｸﾞ日2] "
        xSql = xSql & "	    ELSE CASE WHEN [営業所配送].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [営業所配送].[ﾋﾟｯｷﾝｸﾞ日2] "
        xSql = xSql & "	         ELSE [企業配送].[ﾋﾟｯｷﾝｸﾞ日2] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS ﾋﾟｯｷﾝｸﾞ日2 "
        xSql = xSql & "	,CASE WHEN [M_配送基本2014].[企業CD] IS NOT NULL OR [M_配送基本2014_追加].[企業CD] IS NOT NULL OR ([営業所配送_通常].[企業CD] IS NOT NULL AND [営業所配送].[企業CD] IS NULL) "
        xSql = xSql & "	    THEN [M_配送基本2014_追加].[ﾋﾟｯｷﾝｸﾞ日3] "
        xSql = xSql & "	    ELSE CASE WHEN [営業所配送].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [営業所配送].[ﾋﾟｯｷﾝｸﾞ日3] "
        xSql = xSql & "	         ELSE [企業配送].[ﾋﾟｯｷﾝｸﾞ日3] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS ﾋﾟｯｷﾝｸﾞ日3 "
        xSql = xSql & "	,CASE WHEN [M_配送基本2014].[企業CD] IS NOT NULL OR [M_配送基本2014_追加].[企業CD] IS NOT NULL OR ([営業所配送_通常].[企業CD] IS NOT NULL AND [営業所配送].[企業CD] IS NULL) "
        xSql = xSql & "	    THEN [M_配送基本2014_追加].[ﾋﾟｯｷﾝｸﾞ日4] "
        xSql = xSql & "	    ELSE CASE WHEN [営業所配送].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [営業所配送].[ﾋﾟｯｷﾝｸﾞ日4] "
        xSql = xSql & "	         ELSE [企業配送].[ﾋﾟｯｷﾝｸﾞ日4] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS ﾋﾟｯｷﾝｸﾞ日4 "
        xSql = xSql & "	,CASE WHEN [M_配送基本2014].[企業CD] IS NOT NULL OR [M_配送基本2014_追加].[企業CD] IS NOT NULL OR ([営業所配送_通常].[企業CD] IS NOT NULL AND [営業所配送].[企業CD] IS NULL) "
        xSql = xSql & "	    THEN [M_配送基本2014_追加].[ﾋﾟｯｷﾝｸﾞ日5] "
        xSql = xSql & "	    ELSE CASE WHEN [営業所配送].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [営業所配送].[ﾋﾟｯｷﾝｸﾞ日5] "
        xSql = xSql & "	         ELSE [企業配送].[ﾋﾟｯｷﾝｸﾞ日5] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS ﾋﾟｯｷﾝｸﾞ日5 "
        xSql = xSql & "	,CASE WHEN [M_配送基本2014].[企業CD] IS NOT NULL OR [M_配送基本2014_追加].[企業CD] IS NOT NULL OR ([営業所配送_通常].[企業CD] IS NOT NULL AND [営業所配送].[企業CD] IS NULL) "
        xSql = xSql & "	    THEN [M_配送基本2014_追加].[ﾋﾟｯｷﾝｸﾞ日6] "
        xSql = xSql & "	    ELSE CASE WHEN [営業所配送].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [営業所配送].[ﾋﾟｯｷﾝｸﾞ日6] "
        xSql = xSql & "	         ELSE [企業配送].[ﾋﾟｯｷﾝｸﾞ日6] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS ﾋﾟｯｷﾝｸﾞ日6 "
        xSql = xSql & "	,CASE WHEN [M_配送基本2014].[企業CD] IS NOT NULL OR [M_配送基本2014_追加].[企業CD] IS NOT NULL OR ([営業所配送_通常].[企業CD] IS NOT NULL AND [営業所配送].[企業CD] IS NULL) "
        xSql = xSql & "	    THEN [M_配送基本2014_追加].[ﾋﾟｯｷﾝｸﾞ日7] "
        xSql = xSql & "	    ELSE CASE WHEN [営業所配送].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [営業所配送].[ﾋﾟｯｷﾝｸﾞ日7] "
        xSql = xSql & "	         ELSE [企業配送].[ﾋﾟｯｷﾝｸﾞ日7] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS ﾋﾟｯｷﾝｸﾞ日7 "
        '締時間
        xSql = xSql & "	,CASE WHEN [締時間].[企業CD] IS NOT NULL OR [締時間_追加].[企業CD] IS NOT NULL OR ([営業所締時間_通常].[企業CD] IS NOT NULL AND [営業所締時間].[企業CD] IS NULL) "
        xSql = xSql & "	    THEN [締時間_追加].[締時間1] "
        xSql = xSql & "	    ELSE CASE WHEN [営業所締時間].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [営業所締時間].[締時間1] "
        xSql = xSql & "	         ELSE [企業締時間].[締時間1] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS 締時間1 "
        xSql = xSql & "	,CASE WHEN [締時間].[企業CD] IS NOT NULL OR [締時間_追加].[企業CD] IS NOT NULL OR ([営業所締時間_通常].[企業CD] IS NOT NULL AND [営業所締時間].[企業CD] IS NULL) "
        xSql = xSql & "	    THEN [締時間_追加].[締時間2] "
        xSql = xSql & "	    ELSE CASE WHEN [営業所締時間].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [営業所締時間].[締時間2] "
        xSql = xSql & "	         ELSE [企業締時間].[締時間2] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS 締時間2 "
        xSql = xSql & "	,CASE WHEN [締時間].[企業CD] IS NOT NULL OR [締時間_追加].[企業CD] IS NOT NULL OR ([営業所締時間_通常].[企業CD] IS NOT NULL AND [営業所締時間].[企業CD] IS NULL) "
        xSql = xSql & "	    THEN [締時間_追加].[締時間3] "
        xSql = xSql & "	    ELSE CASE WHEN [営業所締時間].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [営業所締時間].[締時間3] "
        xSql = xSql & "	         ELSE [企業締時間].[締時間3] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS 締時間3 "
        xSql = xSql & "	,CASE WHEN [締時間].[企業CD] IS NOT NULL OR [締時間_追加].[企業CD] IS NOT NULL OR ([営業所締時間_通常].[企業CD] IS NOT NULL AND [営業所締時間].[企業CD] IS NULL) "
        xSql = xSql & "	    THEN [締時間_追加].[締時間4] "
        xSql = xSql & "	    ELSE CASE WHEN [営業所締時間].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [営業所締時間].[締時間4] "
        xSql = xSql & "	         ELSE [企業締時間].[締時間4] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS 締時間4 "
        xSql = xSql & "	,CASE WHEN [締時間].[企業CD] IS NOT NULL OR [締時間_追加].[企業CD] IS NOT NULL OR ([営業所締時間_通常].[企業CD] IS NOT NULL AND [営業所締時間].[企業CD] IS NULL) "
        xSql = xSql & "	    THEN [締時間_追加].[締時間5] "
        xSql = xSql & "	    ELSE CASE WHEN [営業所締時間].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [営業所締時間].[締時間5] "
        xSql = xSql & "	         ELSE [企業締時間].[締時間5] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS 締時間5 "
        xSql = xSql & "	,CASE WHEN [締時間].[企業CD] IS NOT NULL OR [締時間_追加].[企業CD] IS NOT NULL OR ([営業所締時間_通常].[企業CD] IS NOT NULL AND [営業所締時間].[企業CD] IS NULL) "
        xSql = xSql & "	    THEN [締時間_追加].[締時間6] "
        xSql = xSql & "	    ELSE CASE WHEN [営業所締時間].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [営業所締時間].[締時間6] "
        xSql = xSql & "	         ELSE [企業締時間].[締時間6] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS 締時間6 "
        xSql = xSql & "	,CASE WHEN [締時間].[企業CD] IS NOT NULL OR [締時間_追加].[企業CD] IS NOT NULL OR ([営業所締時間_通常].[企業CD] IS NOT NULL AND [営業所締時間].[企業CD] IS NULL) "
        xSql = xSql & "	    THEN [締時間_追加].[締時間7] "
        xSql = xSql & "	    ELSE CASE WHEN [営業所締時間].[企業CD] IS NOT NULL "
        xSql = xSql & "	         THEN [営業所締時間].[締時間7] "
        xSql = xSql & "	         ELSE [企業締時間].[締時間7] "
        xSql = xSql & "	         END "
        xSql = xSql & "	    END AS 締時間7 "
    End If
    If xintKensaku = P_CON_KENSAKU_HAISO Then
        '検索条件：配送選択時
        xSql = xSql & "	,CASE WHEN("
        xSql = xSql & "		   [M_配送基本2014].[納品日1] IS NOT NULL "
        xSql = xSql & "		OR [M_配送基本2014].[納品日2] IS NOT NULL "
        xSql = xSql & "		OR [M_配送基本2014].[納品日3] IS NOT NULL "
        xSql = xSql & "		OR [M_配送基本2014].[納品日4] IS NOT NULL "
        xSql = xSql & "		OR [M_配送基本2014].[納品日5] IS NOT NULL "
        xSql = xSql & "		OR [M_配送基本2014].[納品日6] IS NOT NULL "
        xSql = xSql & "		OR [M_配送基本2014].[納品日7] IS NOT NULL " 
        xSql = xSql & "	    ) THEN 1 "
        xSql = xSql & "	    ELSE 0 "
        xSql = xSql & "	    END AS 個別設定フラグ "
        If xintJyoui = P_CON_JYOUI_OFF Then
            '「上位の設定情報を表示しない」を選択時
            If xintDisplayInfo = P_CON_TUJYO_HAISO Then
                '*通常設定検索時
                xSql = xSql & "	,CASE WHEN( "
                xSql = xSql & "		   [M_配送基本2014].[ﾋﾟｯｷﾝｸﾞ日1] <> -1 "
                xSql = xSql & "		OR [M_配送基本2014].[ﾋﾟｯｷﾝｸﾞ日2] <> -1 "
                xSql = xSql & "		OR [M_配送基本2014].[ﾋﾟｯｷﾝｸﾞ日3] <> -1 "
                xSql = xSql & "		OR [M_配送基本2014].[ﾋﾟｯｷﾝｸﾞ日4] <> -1 "
                xSql = xSql & "		OR [M_配送基本2014].[ﾋﾟｯｷﾝｸﾞ日5] <> -1 "
                xSql = xSql & "		OR [M_配送基本2014].[ﾋﾟｯｷﾝｸﾞ日6] <> -1 "
                xSql = xSql & "		OR [M_配送基本2014].[ﾋﾟｯｷﾝｸﾞ日7] <> -1 "
                xSql = xSql & "	    ) THEN 1 "
                xSql = xSql & "	    ELSE 0 "
                xSql = xSql & "	    END AS ピッキングフラグ "
            Else
                '*追加設定検索時
                xSql = xSql & "	,CASE WHEN( "
                xSql = xSql & "		   [M_配送基本2014_追加].[ﾋﾟｯｷﾝｸﾞ日1] <> -1 "
                xSql = xSql & "		OR [M_配送基本2014_追加].[ﾋﾟｯｷﾝｸﾞ日2] <> -1 "
                xSql = xSql & "		OR [M_配送基本2014_追加].[ﾋﾟｯｷﾝｸﾞ日3] <> -1 "
                xSql = xSql & "		OR [M_配送基本2014_追加].[ﾋﾟｯｷﾝｸﾞ日4] <> -1 "
                xSql = xSql & "		OR [M_配送基本2014_追加].[ﾋﾟｯｷﾝｸﾞ日5] <> -1 "
                xSql = xSql & "		OR [M_配送基本2014_追加].[ﾋﾟｯｷﾝｸﾞ日6] <> -1 "
                xSql = xSql & "		OR [M_配送基本2014_追加].[ﾋﾟｯｷﾝｸﾞ日7] <> -1 "
                xSql = xSql & "	    ) THEN 1 "
                xSql = xSql & "	    ELSE 0 "
                xSql = xSql & "	    END AS ピッキングフラグ "
            End If
            xSql = xSql & "	,0 AS 休日配送設定フラグ "
        Else
            '「上位の設定情報を表示する」を選択時
            If xintDisplayInfo = P_CON_TUJYO_HAISO Then
                '*通常設定検索時
                xSql = xSql & "	,CASE WHEN( "
                xSql = xSql & "	       (ISNULL(CASE WHEN [M_配送基本2014].[企業CD] IS NOT NULL "
                xSql = xSql & "	        THEN [M_配送基本2014].[ﾋﾟｯｷﾝｸﾞ日1] "
                xSql = xSql & "	        ELSE CASE WHEN [営業所配送].[企業CD] IS NOT NULL "
                xSql = xSql & "	            THEN [営業所配送].[ﾋﾟｯｷﾝｸﾞ日1] "
                xSql = xSql & "	            ELSE [企業配送].[ﾋﾟｯｷﾝｸﾞ日1] "
                xSql = xSql & "	            END "
                xSql = xSql & "	        END, -1) <> -1) "
                xSql = xSql & "	    OR (ISNULL(CASE WHEN [M_配送基本2014].[企業CD] IS NOT NULL "
                xSql = xSql & "	        THEN [M_配送基本2014].[ﾋﾟｯｷﾝｸﾞ日2] "
                xSql = xSql & "	        ELSE CASE WHEN [営業所配送].[企業CD] IS NOT NULL "
                xSql = xSql & "	            THEN [営業所配送].[ﾋﾟｯｷﾝｸﾞ日2] "
                xSql = xSql & "	            ELSE [企業配送].[ﾋﾟｯｷﾝｸﾞ日2] "
                xSql = xSql & "	            END "
                xSql = xSql & "	        END, -1) <> -1) "
                xSql = xSql & "	    OR (ISNULL(CASE WHEN [M_配送基本2014].[企業CD] IS NOT NULL "
                xSql = xSql & "	        THEN [M_配送基本2014].[ﾋﾟｯｷﾝｸﾞ日3] "
                xSql = xSql & "	        ELSE CASE WHEN [営業所配送].[企業CD] IS NOT NULL "
                xSql = xSql & "	            THEN [営業所配送].[ﾋﾟｯｷﾝｸﾞ日3] "
                xSql = xSql & "	            ELSE [企業配送].[ﾋﾟｯｷﾝｸﾞ日3] "
                xSql = xSql & "	            END "
                xSql = xSql & "	        END, -1) <> -1) "
                xSql = xSql & "	    OR (ISNULL(CASE WHEN [M_配送基本2014].[企業CD] IS NOT NULL "
                xSql = xSql & "	        THEN [M_配送基本2014].[ﾋﾟｯｷﾝｸﾞ日4] "
                xSql = xSql & "	        ELSE CASE WHEN [営業所配送].[企業CD] IS NOT NULL "
                xSql = xSql & "	            THEN [営業所配送].[ﾋﾟｯｷﾝｸﾞ日4] "
                xSql = xSql & "	            ELSE [企業配送].[ﾋﾟｯｷﾝｸﾞ日4] "
                xSql = xSql & "	            END "
                xSql = xSql & "	        END, -1) <> -1) "
                xSql = xSql & "	    OR (ISNULL(CASE WHEN [M_配送基本2014].[企業CD] IS NOT NULL "
                xSql = xSql & "	        THEN [M_配送基本2014].[ﾋﾟｯｷﾝｸﾞ日5] "
                xSql = xSql & "	        ELSE CASE WHEN [営業所配送].[企業CD] IS NOT NULL "
                xSql = xSql & "	            THEN [営業所配送].[ﾋﾟｯｷﾝｸﾞ日5] "
                xSql = xSql & "	            ELSE [企業配送].[ﾋﾟｯｷﾝｸﾞ日5] "
                xSql = xSql & "	            END "
                xSql = xSql & "	        END, -1) <> -1) "
                xSql = xSql & "	    OR (ISNULL(CASE WHEN [M_配送基本2014].[企業CD] IS NOT NULL "
                xSql = xSql & "	        THEN [M_配送基本2014].[ﾋﾟｯｷﾝｸﾞ日6] "
                xSql = xSql & "	        ELSE CASE WHEN [営業所配送].[企業CD] IS NOT NULL "
                xSql = xSql & "	            THEN [営業所配送].[ﾋﾟｯｷﾝｸﾞ日6] "
                xSql = xSql & "	            ELSE [企業配送].[ﾋﾟｯｷﾝｸﾞ日6] "
                xSql = xSql & "	            END "
                xSql = xSql & "	        END, -1) <> -1) "
                xSql = xSql & "	    OR (ISNULL(CASE WHEN [M_配送基本2014].[企業CD] IS NOT NULL "
                xSql = xSql & "	        THEN [M_配送基本2014].[ﾋﾟｯｷﾝｸﾞ日7] "
                xSql = xSql & "	        ELSE CASE WHEN [営業所配送].[企業CD] IS NOT NULL "
                xSql = xSql & "	            THEN [営業所配送].[ﾋﾟｯｷﾝｸﾞ日7] "
                xSql = xSql & "	            ELSE [企業配送].[ﾋﾟｯｷﾝｸﾞ日7] "
                xSql = xSql & "	            END "
                xSql = xSql & "	        END, -1) <> -1) "
                xSql = xSql & "	    ) THEN 1 "
                xSql = xSql & "	    ELSE 0 "
                xSql = xSql & "	    END AS ピッキングフラグ "
                '--休日配送設定([M_配送休日設定]のどの階層の設定を見るかの判断に使用)
                xSql = xSql & "	,CASE WHEN [M_配送基本2014].[企業CD] IS NOT NULL "
                xSql = xSql & "	    THEN 0 "
                xSql = xSql & "	    ELSE "
                xSql = xSql & "	        CASE WHEN [営業所配送].[企業CD] IS NOT NULL "
                xSql = xSql & "	        THEN 1 "
                xSql = xSql & "	        ELSE 2 "
                xSql = xSql & "	        END "
                xSql = xSql & "	    END AS 休日配送設定フラグ "
            Else
                '*追加設定検索時
                xSql = xSql & "	,CASE WHEN( "
                xSql = xSql & "	       (ISNULL(CASE WHEN [M_配送基本2014_追加].[企業CD] IS NOT NULL "
                xSql = xSql & "	        THEN [M_配送基本2014_追加].[ﾋﾟｯｷﾝｸﾞ日1] "
                xSql = xSql & "	        ELSE CASE WHEN [営業所配送].[企業CD] IS NOT NULL "
                xSql = xSql & "	            THEN [営業所配送].[ﾋﾟｯｷﾝｸﾞ日1] "
                xSql = xSql & "	            ELSE [企業配送].[ﾋﾟｯｷﾝｸﾞ日1] "
                xSql = xSql & "	            END "
                xSql = xSql & "	        END, -1) <> -1) "
                xSql = xSql & "	    OR (ISNULL(CASE WHEN [M_配送基本2014_追加].[企業CD] IS NOT NULL "
                xSql = xSql & "	        THEN [M_配送基本2014_追加].[ﾋﾟｯｷﾝｸﾞ日2] "
                xSql = xSql & "	        ELSE CASE WHEN [営業所配送].[企業CD] IS NOT NULL "
                xSql = xSql & "	            THEN [営業所配送].[ﾋﾟｯｷﾝｸﾞ日2] "
                xSql = xSql & "	            ELSE [企業配送].[ﾋﾟｯｷﾝｸﾞ日2] "
                xSql = xSql & "	            END "
                xSql = xSql & "	        END, -1) <> -1) "
                xSql = xSql & "	    OR (ISNULL(CASE WHEN [M_配送基本2014_追加].[企業CD] IS NOT NULL "
                xSql = xSql & "	        THEN [M_配送基本2014_追加].[ﾋﾟｯｷﾝｸﾞ日3] "
                xSql = xSql & "	        ELSE CASE WHEN [営業所配送].[企業CD] IS NOT NULL "
                xSql = xSql & "	            THEN [営業所配送].[ﾋﾟｯｷﾝｸﾞ日3] "
                xSql = xSql & "	            ELSE [企業配送].[ﾋﾟｯｷﾝｸﾞ日3] "
                xSql = xSql & "	            END "
                xSql = xSql & "	        END, -1) <> -1) "
                xSql = xSql & "	    OR (ISNULL(CASE WHEN [M_配送基本2014_追加].[企業CD] IS NOT NULL "
                xSql = xSql & "	        THEN [M_配送基本2014_追加].[ﾋﾟｯｷﾝｸﾞ日4] "
                xSql = xSql & "	        ELSE CASE WHEN [営業所配送].[企業CD] IS NOT NULL "
                xSql = xSql & "	            THEN [営業所配送].[ﾋﾟｯｷﾝｸﾞ日4] "
                xSql = xSql & "	            ELSE [企業配送].[ﾋﾟｯｷﾝｸﾞ日4] "
                xSql = xSql & "	            END "
                xSql = xSql & "	        END, -1) <> -1) "
                xSql = xSql & "	    OR (ISNULL(CASE WHEN [M_配送基本2014_追加].[企業CD] IS NOT NULL "
                xSql = xSql & "	        THEN [M_配送基本2014_追加].[ﾋﾟｯｷﾝｸﾞ日5] "
                xSql = xSql & "	        ELSE CASE WHEN [営業所配送].[企業CD] IS NOT NULL "
                xSql = xSql & "	            THEN [営業所配送].[ﾋﾟｯｷﾝｸﾞ日5] "
                xSql = xSql & "	            ELSE [企業配送].[ﾋﾟｯｷﾝｸﾞ日5] "
                xSql = xSql & "	            END "
                xSql = xSql & "	        END, -1) <> -1) "
                xSql = xSql & "	    OR (ISNULL(CASE WHEN [M_配送基本2014_追加].[企業CD] IS NOT NULL "
                xSql = xSql & "	        THEN [M_配送基本2014_追加].[ﾋﾟｯｷﾝｸﾞ日6] "
                xSql = xSql & "	        ELSE CASE WHEN [営業所配送].[企業CD] IS NOT NULL "
                xSql = xSql & "	            THEN [営業所配送].[ﾋﾟｯｷﾝｸﾞ日6] "
                xSql = xSql & "	            ELSE [企業配送].[ﾋﾟｯｷﾝｸﾞ日6] "
                xSql = xSql & "	            END "
                xSql = xSql & "	        END, -1) <> -1) "
                xSql = xSql & "	    OR (ISNULL(CASE WHEN [M_配送基本2014_追加].[企業CD] IS NOT NULL "
                xSql = xSql & "	        THEN [M_配送基本2014_追加].[ﾋﾟｯｷﾝｸﾞ日7] "
                xSql = xSql & "	        ELSE CASE WHEN [営業所配送].[企業CD] IS NOT NULL "
                xSql = xSql & "	            THEN [営業所配送].[ﾋﾟｯｷﾝｸﾞ日7] "
                xSql = xSql & "	            ELSE [企業配送].[ﾋﾟｯｷﾝｸﾞ日7] "
                xSql = xSql & "	            END "
                xSql = xSql & "	        END, -1) <> -1) "
                xSql = xSql & "	    ) THEN 1 "
                xSql = xSql & "	    ELSE 0 "
                xSql = xSql & "	    END AS ピッキングフラグ "
                '--休日配送設定([M_配送休日設定]のどの階層の設定を見るかの判断に使用。通常配送に個別設定がある場合はそれより上位の設定は見ない）
                xSql = xSql & "	,CASE WHEN [M_配送基本2014].[企業CD] IS NOT NULL OR ([営業所配送_通常].[企業CD] IS NOT NULL AND [営業所配送].[企業CD] IS NULL) OR [企業配送].[企業CD] IS NULL "
                xSql = xSql & "	    THEN 0 "
                xSql = xSql & "	    ELSE "
                xSql = xSql & "	        CASE WHEN [営業所配送_通常].[企業CD] IS NOT NULL "
                xSql = xSql & "	        THEN 1 "
                xSql = xSql & "	        ELSE 2 "
                xSql = xSql & "	        END "
                xSql = xSql & "	    END AS 休日配送設定フラグ "
            End If
        End If
        '追加配送の個別設定ﾌﾗｸﾞ
        xSql = xSql & "	,CASE WHEN("
        xSql = xSql & "		   [M_配送基本2014_追加].[納品日1] IS NOT NULL "
        xSql = xSql & "		OR [M_配送基本2014_追加].[納品日2] IS NOT NULL "
        xSql = xSql & "		OR [M_配送基本2014_追加].[納品日3] IS NOT NULL "
        xSql = xSql & "		OR [M_配送基本2014_追加].[納品日4] IS NOT NULL "
        xSql = xSql & "		OR [M_配送基本2014_追加].[納品日5] IS NOT NULL "
        xSql = xSql & "		OR [M_配送基本2014_追加].[納品日6] IS NOT NULL "
        xSql = xSql & "		OR [M_配送基本2014_追加].[納品日7] IS NOT NULL " 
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
        xSql = xSql & "	,0 AS ピッキングフラグ "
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
    xSql = xSql & "	,IsNull([企業営業所店舗].[追加配送区分],0) AS 追加配送設定可能企業ﾌﾗｸﾞ "
    If apintDefault_ShoriMode = P_CON_SHORI_MODE_COPY And xintKensaku = P_CON_KENSAKU_HAISO Then
        '複写処理かつ配送設定の場合比較対象のピッキング設定を取得
        If xintDisplayInfo = P_CON_TUJYO_HAISO Then
        '--*通常配送複写時→同一階層の追加ピッキング設定を取得
            xSql = xSql & "	,CASE WHEN [M_配送基本2014_追加].[企業CD] IS NULL THEN 2"
            xSql = xSql & "	 ELSE CASE WHEN( "
            xSql = xSql & "		   [M_配送基本2014_追加].[ﾋﾟｯｷﾝｸﾞ日1] <> -1 "
            xSql = xSql & "		OR [M_配送基本2014_追加].[ﾋﾟｯｷﾝｸﾞ日2] <> -1 "
            xSql = xSql & "		OR [M_配送基本2014_追加].[ﾋﾟｯｷﾝｸﾞ日3] <> -1 "
            xSql = xSql & "		OR [M_配送基本2014_追加].[ﾋﾟｯｷﾝｸﾞ日4] <> -1 "
            xSql = xSql & "		OR [M_配送基本2014_追加].[ﾋﾟｯｷﾝｸﾞ日5] <> -1 "
            xSql = xSql & "		OR [M_配送基本2014_追加].[ﾋﾟｯｷﾝｸﾞ日6] <> -1 "
            xSql = xSql & "		OR [M_配送基本2014_追加].[ﾋﾟｯｷﾝｸﾞ日7] <> -1 "
            xSql = xSql & "	    ) THEN 1 "
            xSql = xSql & "	    ELSE 0 "
            xSql = xSql & "	    END "
            xSql = xSql & "	END AS 比較先_ピッキングフラグ "
        Else
        '--*追加配送複写時→同一階層の通常ピッキング設定を取得
            xSql = xSql & "	,CASE WHEN [M_配送基本2014].[企業CD] IS NULL THEN 2"
            xSql = xSql & "	 ELSE CASE WHEN( "
            xSql = xSql & "		   [M_配送基本2014].[ﾋﾟｯｷﾝｸﾞ日1] <> -1 "
            xSql = xSql & "		OR [M_配送基本2014].[ﾋﾟｯｷﾝｸﾞ日2] <> -1 "
            xSql = xSql & "		OR [M_配送基本2014].[ﾋﾟｯｷﾝｸﾞ日3] <> -1 "
            xSql = xSql & "		OR [M_配送基本2014].[ﾋﾟｯｷﾝｸﾞ日4] <> -1 "
            xSql = xSql & "		OR [M_配送基本2014].[ﾋﾟｯｷﾝｸﾞ日5] <> -1 "
            xSql = xSql & "		OR [M_配送基本2014].[ﾋﾟｯｷﾝｸﾞ日6] <> -1 "
            xSql = xSql & "		OR [M_配送基本2014].[ﾋﾟｯｷﾝｸﾞ日7] <> -1 "
            xSql = xSql & "	    ) THEN 1 "
            xSql = xSql & "	    ELSE 0 "
            xSql = xSql & "	    END "
            xSql = xSql & "	END AS 比較先_ピッキングフラグ "
        End If
    End If

    xSql = xSql & "FROM ( "
	    '--企業データ
    xSql = xSql & " SELECT "
    xSql = xSql & "		 1 AS 区分 "
    xSql = xSql & "		,[M_企業選択].[仕入先CD] "
    xSql = xSql & "		,[M_企業選択].[企業CD] "
    xSql = xSql & "		,0 AS 営業所CD "
    xSql = xSql & "		,0 AS 仕入先営業所CD "
    xSql = xSql & "		,0 AS 店舗CD "
    xSql = xSql & "		,[M_企業選択].[企業CD] AS コード "
    xSql = xSql & "		,[M_企業].[企業略称] AS 名称 "
    xSql = xSql & "		,NULL AS 上位名称 "
    xSql = xSql & "		,[M_企業].[企業略称] AS 上位企業名称 "
    xSql = xSql & "		,[M_取引設定].[追加配送区分] "
    xSql = xSql & "	FROM [M_企業選択] WITH(NOLOCK) "
    xSql = xSql & "	INNER JOIN [M_企業] WITH(NOLOCK) "
    xSql = xSql & "		ON [M_企業選択].[企業CD] = [M_企業].[企業CD] "
    xSql = xSql & "	INNER JOIN [M_店舗] WITH(NOLOCK) "
    xSql = xSql & "		ON  [M_企業選択].[企業CD] = [M_店舗].[企業CD] "
    xSql = xSql & "	LEFT JOIN [M_仕入先営業所設定] WITH(NOLOCK) "
    xSql = xSql & "		ON  [M_企業選択].[企業CD] = [M_仕入先営業所設定].[企業CD] "
    xSql = xSql & "		AND [M_企業選択].[仕入先CD] = [M_仕入先営業所設定].[仕入先CD] "
    xSql = xSql & "		AND [M_店舗].[店舗CD] = [M_仕入先営業所設定].[店舗CD] "
    If xintTorihiki = P_CON_TORIHIKI_ONLY Then
        '取引のある店舗データのみ表示を選択時
        xSql = xSql & "	INNER JOIN [M_店舗仕入先選択] WITH(NOLOCK) "
        xSql = xSql & "		ON  [M_企業選択].[企業CD] = [M_店舗仕入先選択].[企業CD] "
        xSql = xSql & "		AND [M_企業選択].[仕入先CD] = [M_店舗仕入先選択].[仕入先CD] "
        xSql = xSql & "		AND [M_店舗].[店舗CD] = [M_店舗仕入先選択].[店舗CD] "
    End If
    If afIsExistSelect(xstrTenpo) <> 1 Then
        '選択店舗CDに"選択無し"が含まれている場合(閉店店舗対応)
        xSql = xSql & "	LEFT JOIN [M_店舗詳細] WITH(NOLOCK) "
        xSql = xSql & "		ON  [M_店舗].[企業CD] = [M_店舗詳細].[企業CD] "
        xSql = xSql & "		AND [M_店舗].[店舗CD] = [M_店舗詳細].[店舗CD] "
        xSql = xSql & "	LEFT JOIN [M_企業修正] WITH(NOLOCK) "
        xSql = xSql & "		ON  [M_店舗].[企業CD] = [M_企業修正].[企業CD] "
    End If
    If apintDefault_ShoriMode = P_CON_SHORI_MODE_COPY And xintDisplayInfo = P_CON_TUIKA_HAISO Then
        '追加配送を複写時は追加配送設定が可能なもののみを表示
        xSql = xSql & "	INNER JOIN [M_取引設定] WITH(NOLOCK) "
        xSql = xSql & "		ON  [M_企業選択].[企業CD] = [M_取引設定].[企業CD] "
        xSql = xSql & "		AND [M_企業選択].[仕入先CD] = [M_取引設定].[仕入先CD] "
        xSql = xSql & "		AND [M_取引設定].[追加配送区分] = 1 "
    Else
        xSql = xSql & "	LEFT JOIN [M_取引設定] WITH(NOLOCK) "
        xSql = xSql & "		ON  [M_企業選択].[企業CD] = [M_取引設定].[企業CD] "
        xSql = xSql & "		AND [M_企業選択].[仕入先CD] = [M_取引設定].[仕入先CD] "
    End If
    xSql = xSql & "	WHERE [M_企業選択].[仕入先CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		    '仕入先CD:Numeric(8, 0)

    If afIsExistSelect(xlngKigyo) = 1 Then
        xSql = xSql & "	AND   [M_企業選択].[企業CD] = ? "
        Call xParameterList.AddNumeric(xlngKigyo, 8, 0)		        '企業CD:Numeric(8, 0)
    End If

    If afIsExistSelect(xlngEigyosho) = 1 Then
        xSql = xSql & "	AND   [M_仕入先営業所設定].[営業所CD] = ? "
        Call xParameterList.AddNumeric(xlngEigyosho, 4, 0)		    '営業所CD:Numeric(4, 0)
    End If

    If afIsExistSelect(xstrTenpo) = 1 Then
        '選択店舗CDに"選択無し"が含まれていない場合
        xstrArrTemp = Split(xstrTenpo, ",")
        xSql = xSql & "	AND   CONVERT (NUMERIC, "
        xSql = xSql & "				 RIGHT('00000000' + CONVERT(VARCHAR, [M_店舗].[企業CD]), 8) "
        xSql = xSql & "			     + RIGHT('0000' + CONVERT(VARCHAR, [M_店舗].[店舗CD]), 4)) IN ("
        For xIdx = 0 To Ubound(xstrArrTemp)
            If xIdx = 0 Then
                xSql = xSql & "?"
            Else
                xSql = xSql & ", ?"
            End If
            Call xParameterList.AddNumeric(Trim(xstrArrTemp(xIdx)), 12, 0)		    '企業CD+店舗CD:Numeric(12, 0)
        Next
        xSql = xSql & ") "
    Else
        '選択店舗CDに"選択無し"が含まれている場合(閉店店舗対応)
        xSql = xSql & "	AND   (CASE WHEN [M_店舗詳細].[ASPITﾃﾞｰﾀ終了日付] <> '9999/99/99' "
        xSql = xSql & "		   THEN CONVERT(VARCHAR, DATEADD(MONTH, [M_企業修正].[終了店舗表示期間], [M_店舗詳細].[ASPITﾃﾞｰﾀ終了日付]), 111) "
        xSql = xSql & "		   ELSE '9999/99/99' "
        xSql = xSql & "		   END) >= ? "
    	Call xParameterList.AddVarchar(apstrSysDate, 10)			'システム日付…Varchar(10)
    End If

	'--営業所データ
    xSql = xSql & "	UNION "
    xSql = xSql & "	SELECT "
    xSql = xSql & "		 2 AS 区分 "
    xSql = xSql & "		,[M_企業選択].[仕入先CD] "
    xSql = xSql & "		,[M_企業選択].[企業CD] "
    xSql = xSql & "		,CASE WHEN [M_仕入先営業所設定].[営業所CD] IS NULL "
    xSql = xSql & "		    THEN 0 "
    xSql = xSql & "		    ELSE [M_仕入先営業所設定].[営業所CD] "
    xSql = xSql & "		    END AS 営業所CD "
    xSql = xSql & "		,CASE WHEN [M_仕入先営業所設定].[営業所CD] IS NULL "
    xSql = xSql & "		    THEN 0 "
    xSql = xSql & "		    ELSE [M_仕入先営業所設定].[営業所CD] "
    xSql = xSql & "		    END AS 仕入先営業所CD "
    xSql = xSql & "		,0 AS 店舗CD "
    xSql = xSql & "		,CASE WHEN [M_仕入先営業所設定].[営業所CD] IS NULL "
    xSql = xSql & "		    THEN 0 "
    xSql = xSql & "		    ELSE [M_仕入先営業所設定].[営業所CD] "
    xSql = xSql & "		    END AS コード "
    xSql = xSql & "		,[M_仕入先営業所].[営業所略称] AS 名称 "
    xSql = xSql & "		,[M_企業].[企業略称] AS 上位名称 "
    xSql = xSql & "		,[M_企業].[企業略称] AS 上位企業名称 "
    xSql = xSql & "		,[M_取引設定].[追加配送区分] "
    xSql = xSql & "	FROM [M_企業選択] WITH(NOLOCK) "
    xSql = xSql & "	INNER JOIN [M_企業] WITH(NOLOCK) "
    xSql = xSql & "		ON  [M_企業選択].[企業CD] = [M_企業].[企業CD] "
    xSql = xSql & "	INNER JOIN [M_店舗] WITH(NOLOCK) "
    xSql = xSql & "     ON  [M_企業選択].[企業CD] = [M_店舗].[企業CD] "
    xSql = xSql & "	INNER JOIN [M_仕入先営業所設定] WITH(NOLOCK) "
    xSql = xSql & "     ON  [M_企業選択].[企業CD] = [M_仕入先営業所設定].[企業CD] "
    xSql = xSql & "     AND [M_企業選択].[仕入先CD] = [M_仕入先営業所設定].[仕入先CD] "
    xSql = xSql & "     AND [M_店舗].[店舗CD] = [M_仕入先営業所設定].[店舗CD] "
    xSql = xSql & " LEFT JOIN [M_仕入先営業所] WITH(NOLOCK) "
    xSql = xSql & "		ON  [M_仕入先営業所設定].[仕入先CD] = [M_仕入先営業所].[仕入先CD] "
    xSql = xSql & "		AND [M_仕入先営業所設定].[営業所CD] = [M_仕入先営業所].[営業所CD] "

    If xintTorihiki = P_CON_TORIHIKI_ONLY Then
        '取引のある店舗データのみ表示を選択時
        xSql = xSql & "	INNER JOIN [M_店舗仕入先選択] WITH(NOLOCK) "
        xSql = xSql & "		ON  [M_企業選択].[企業CD] = [M_店舗仕入先選択].[企業CD] "
        xSql = xSql & "		AND [M_企業選択].[仕入先CD] = [M_店舗仕入先選択].[仕入先CD] "
        xSql = xSql & "		AND [M_店舗].[店舗CD] = [M_店舗仕入先選択].[店舗CD] "
    End If
    If afIsExistSelect(xstrTenpo) <> 1 Then
        '選択店舗CDに"選択無し"が含まれている場合(閉店店舗対応)
        xSql = xSql & "	LEFT JOIN [M_店舗詳細] WITH(NOLOCK) "
        xSql = xSql & "		ON  [M_店舗].[企業CD] = [M_店舗詳細].[企業CD] "
        xSql = xSql & "		AND [M_店舗].[店舗CD] = [M_店舗詳細].[店舗CD] "
        xSql = xSql & "	LEFT JOIN [M_企業修正] WITH(NOLOCK) "
        xSql = xSql & "		ON  [M_店舗].[企業CD] = [M_企業修正].[企業CD] "
    End If
    If apintDefault_ShoriMode = P_CON_SHORI_MODE_COPY And xintDisplayInfo = P_CON_TUIKA_HAISO Then
        '追加配送を複写時は追加配送設定が可能なもののみを表示
        xSql = xSql & "	INNER JOIN [M_取引設定] WITH(NOLOCK) "
        xSql = xSql & "		ON  [M_企業選択].[企業CD] = [M_取引設定].[企業CD] "
        xSql = xSql & "		AND [M_企業選択].[仕入先CD] = [M_取引設定].[仕入先CD] "
        xSql = xSql & "		AND [M_取引設定].[追加配送区分] = 1 "
    Else
        xSql = xSql & "	LEFT JOIN [M_取引設定] WITH(NOLOCK) "
        xSql = xSql & "		ON  [M_企業選択].[企業CD] = [M_取引設定].[企業CD] "
        xSql = xSql & "		AND [M_企業選択].[仕入先CD] = [M_取引設定].[仕入先CD] "
    End If
    xSql = xSql & "	WHERE [M_企業選択].[仕入先CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		    '仕入先CD:Numeric(8, 0)

    If afIsExistSelect(xlngKigyo) = 1 Then
        xSql = xSql & "	AND   [M_企業選択].[企業CD] = ? "
        Call xParameterList.AddNumeric(xlngKigyo, 8, 0)		        '企業CD:Numeric(8, 0)
    End If

    If afIsExistSelect(xlngEigyosho) = 1 Then
        xSql = xSql & "	AND   [M_仕入先営業所設定].[営業所CD] = ? "
        Call xParameterList.AddNumeric(xlngEigyosho, 4, 0)		    '営業所CD:Numeric(4, 0)
    End If

    If afIsExistSelect(xstrTenpo) = 1 Then
        '選択店舗CDに"選択無し"が含まれていない場合
        xstrArrTemp = Split(xstrTenpo, ",")
        xSql = xSql & "	AND   CONVERT (NUMERIC, "
        xSql = xSql & "				 RIGHT('00000000' + CONVERT(VARCHAR, [M_店舗].[企業CD]), 8) "
        xSql = xSql & "			     + RIGHT('0000' + CONVERT(VARCHAR, [M_店舗].[店舗CD]), 4)) IN ("
        For xIdx = 0 To Ubound(xstrArrTemp)
            If xIdx = 0 Then
                xSql = xSql & "?"
            Else
                xSql = xSql & ", ?"
            End If
            Call xParameterList.AddNumeric(Trim(xstrArrTemp(xIdx)), 12, 0)		    '企業CD+店舗CD:Numeric(12, 0)
        Next
        xSql = xSql & ") "
    Else
        '選択店舗CDに"選択無し"が含まれている場合(閉店店舗対応)
        xSql = xSql & "	AND   (CASE WHEN [M_店舗詳細].[ASPITﾃﾞｰﾀ終了日付] <> '9999/99/99' "
        xSql = xSql & "		   THEN CONVERT(VARCHAR, DATEADD(MONTH, [M_企業修正].[終了店舗表示期間], [M_店舗詳細].[ASPITﾃﾞｰﾀ終了日付]), 111) "
        xSql = xSql & "		   ELSE '9999/99/99' "
        xSql = xSql & "		   END) >= ? "
    	Call xParameterList.AddVarchar(apstrSysDate, 10)			'システム日付…Varchar(10)
    End If

	'--店舗データ
    xSql = xSql & "	UNION "
    xSql = xSql & "	SELECT "
    xSql = xSql & "		 3 AS 区分 "
    xSql = xSql & "		,[M_企業選択].[仕入先CD] "
    xSql = xSql & "		,[M_企業選択].[企業CD] "
    xSql = xSql & "		,0 AS 営業所CD "
    xSql = xSql & "		,CASE WHEN [M_仕入先営業所設定].[営業所CD] IS NULL "
    xSql = xSql & "		 THEN 0 "
    xSql = xSql & "		 ELSE [M_仕入先営業所設定].[営業所CD] "
    xSql = xSql & "		 END AS 仕入先営業所CD "
    xSql = xSql & "		,[M_店舗].[店舗CD] AS 店舗CD "
    xSql = xSql & "		,[M_店舗].[店舗CD] AS コード "
    xSql = xSql & "		,[M_店舗].[店舗名称] AS 名称 "
    xSql = xSql & "		,CASE WHEN [M_仕入先営業所設定].[営業所CD] IS NULL "
    xSql = xSql & "		 THEN [M_企業].[企業略称] "
    xSql = xSql & "		 ELSE [M_仕入先営業所].[営業所略称] "
    xSql = xSql & "		 END AS 上位名称 "
    xSql = xSql & "		,[M_企業].[企業略称] AS 上位企業名称 "
    xSql = xSql & "		,[M_取引設定].[追加配送区分] "
    xSql = xSql & "	FROM [M_企業選択] "
    xSql = xSql & "	INNER JOIN [M_企業] WITH(NOLOCK) "
    xSql = xSql & "		ON [M_企業選択].[企業CD] = [M_企業].[企業CD] "
    xSql = xSql & "	INNER JOIN [M_店舗] WITH(NOLOCK) "
    xSql = xSql & "     ON  [M_企業選択].[企業CD] = [M_店舗].[企業CD] "
    xSql = xSql & "	LEFT JOIN [M_仕入先営業所設定] WITH(NOLOCK) "
    xSql = xSql & "     ON  [M_企業選択].[企業CD] = [M_仕入先営業所設定].[企業CD] "
    xSql = xSql & "     AND [M_企業選択].[仕入先CD] = [M_仕入先営業所設定].[仕入先CD] "
    xSql = xSql & "     AND [M_店舗].[店舗CD] = [M_仕入先営業所設定].[店舗CD] "
    xSql = xSql & " LEFT JOIN [M_仕入先営業所] WITH(NOLOCK) "
    xSql = xSql & "		ON  [M_仕入先営業所設定].[仕入先CD] = [M_仕入先営業所].[仕入先CD] "
    xSql = xSql & "		AND [M_仕入先営業所設定].[営業所CD] = [M_仕入先営業所].[営業所CD] "

    If xintTorihiki = P_CON_TORIHIKI_ONLY Then
        '取引のある店舗データのみ表示を選択時
        xSql = xSql & "	INNER JOIN [M_店舗仕入先選択] WITH(NOLOCK) "
        xSql = xSql & "		ON  [M_企業選択].[企業CD] = [M_店舗仕入先選択].[企業CD] "
        xSql = xSql & "		AND [M_企業選択].[仕入先CD] = [M_店舗仕入先選択].[仕入先CD] "
        xSql = xSql & "		AND [M_店舗].[店舗CD] = [M_店舗仕入先選択].[店舗CD] "
    End If
    If afIsExistSelect(xstrTenpo) <> 1 Then
        '選択店舗CDに"選択無し"が含まれている場合(閉店店舗対応)
        xSql = xSql & "	LEFT JOIN [M_店舗詳細] WITH(NOLOCK) "
        xSql = xSql & "		ON  [M_店舗].[企業CD] = [M_店舗詳細].[企業CD] "
        xSql = xSql & "		AND [M_店舗].[店舗CD] = [M_店舗詳細].[店舗CD] "
        xSql = xSql & "	LEFT JOIN [M_企業修正] WITH(NOLOCK) "
        xSql = xSql & "		ON  [M_店舗].[企業CD] = [M_企業修正].[企業CD] "
    End If
    If apintDefault_ShoriMode = P_CON_SHORI_MODE_COPY And xintDisplayInfo = P_CON_TUIKA_HAISO Then
        '追加配送を複写時は追加配送設定が可能なもののみを表示
        xSql = xSql & "	INNER JOIN [M_取引設定] WITH(NOLOCK) "
        xSql = xSql & "		ON  [M_企業選択].[企業CD] = [M_取引設定].[企業CD] "
        xSql = xSql & "		AND [M_企業選択].[仕入先CD] = [M_取引設定].[仕入先CD] "
        xSql = xSql & "		AND [M_取引設定].[追加配送区分] = 1 "
    Else
        xSql = xSql & "	LEFT JOIN [M_取引設定] WITH(NOLOCK) "
        xSql = xSql & "		ON  [M_企業選択].[企業CD] = [M_取引設定].[企業CD] "
        xSql = xSql & "		AND [M_企業選択].[仕入先CD] = [M_取引設定].[仕入先CD] "
    End If
    xSql = xSql & "	WHERE [M_企業選択].[仕入先CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		    '仕入先CD:Numeric(8, 0)

    If afIsExistSelect(xlngKigyo) = 1 Then
        xSql = xSql & "	AND   [M_企業選択].[企業CD] = ? "
        Call xParameterList.AddNumeric(xlngKigyo, 8, 0)		        '企業CD:Numeric(8, 0)
    End If

    If afIsExistSelect(xlngEigyosho) = 1 Then
        xSql = xSql & "	AND   [M_仕入先営業所設定].[営業所CD] = ? "
        Call xParameterList.AddNumeric(xlngEigyosho, 4, 0)		    '営業所CD:Numeric(4, 0)
    End If

    If afIsExistSelect(xstrTenpo) = 1 Then
        '選択店舗CDに"選択無し"が含まれていない場合
        xstrArrTemp = Split(xstrTenpo, ",")
        xSql = xSql & "	AND   CONVERT (NUMERIC, "
        xSql = xSql & "				 RIGHT('00000000' + CONVERT(VARCHAR, [M_店舗].[企業CD]), 8) "
        xSql = xSql & "			     + RIGHT('0000' + CONVERT(VARCHAR, [M_店舗].[店舗CD]), 4)) IN ("
        For xIdx = 0 To Ubound(xstrArrTemp)
            If xIdx = 0 Then
                xSql = xSql & "?"
            Else
                xSql = xSql & ", ?"
            End If
            Call xParameterList.AddNumeric(Trim(xstrArrTemp(xIdx)), 12, 0)		    '企業CD+店舗CD:Numeric(12, 0)
        Next
        xSql = xSql & ") "
    Else
        '選択店舗CDに"選択無し"が含まれている場合(閉店店舗対応)
        xSql = xSql & "	AND   (CASE WHEN [M_店舗詳細].[ASPITﾃﾞｰﾀ終了日付] <> '9999/99/99' "
        xSql = xSql & "		   THEN CONVERT(VARCHAR, DATEADD(MONTH, [M_企業修正].[終了店舗表示期間], [M_店舗詳細].[ASPITﾃﾞｰﾀ終了日付]), 111) "
        xSql = xSql & "		   ELSE '9999/99/99' "
        xSql = xSql & "		   END) >= ? "
    	Call xParameterList.AddVarchar(apstrSysDate, 10)			'システム日付…Varchar(10)
    End If
    xSql = xSql & ") AS 企業営業所店舗 "
    
    If apintDefault_ShoriMode = P_CON_SHORI_MODE_COPY and xintCopyFromIkoFlg = 1 Then
        '複写処理且つ、複写元が新Ver.移行後の場合、条件追加
        xSql = xSql & "INNER JOIN [M_発注ｺﾝﾄﾛｰﾙ] WITH(NOLOCK) "
        xSql = xSql & "	 ON [企業営業所店舗].[企業CD] = [M_発注ｺﾝﾄﾛｰﾙ].[企業CD] "
        xSql = xSql & "	AND [M_発注ｺﾝﾄﾛｰﾙ].[使用開始日] <= ? "
        Call xParameterList.AddVarchar(apstrSysDate, 10)		        'システム日付
    End If
    
    '--配送データ(通常)
    xSql = xSql & "LEFT JOIN [M_配送基本2014] WITH(NOLOCK) "
    xSql = xSql & "	ON  [企業営業所店舗].[仕入先CD] = [M_配送基本2014].[仕入先CD] "
    xSql = xSql & "	AND [企業営業所店舗].[企業CD] = [M_配送基本2014].[企業CD] "
    xSql = xSql & "	AND [企業営業所店舗].[営業所CD] = [M_配送基本2014].[営業所CD] "
    xSql = xSql & "	AND [企業営業所店舗].[店舗CD] = [M_配送基本2014].[店舗CD] "
    xSql = xSql & "	AND [M_配送基本2014].[配送ﾊﾟﾀｰﾝCD] = ? "
    Call xParameterList.AddNumeric(xintHaiso, 4, 0)		        '配送パターンCD:Numeric(4, 0)

    '--配送データ(追加)
    xSql = xSql & "LEFT JOIN [M_配送基本2014_追加] WITH(NOLOCK) "
    xSql = xSql & "	ON  [企業営業所店舗].[仕入先CD] = [M_配送基本2014_追加].[仕入先CD] "
    xSql = xSql & "	AND [企業営業所店舗].[企業CD] = [M_配送基本2014_追加].[企業CD] "
    xSql = xSql & "	AND [企業営業所店舗].[営業所CD] = [M_配送基本2014_追加].[営業所CD] "
    xSql = xSql & "	AND [企業営業所店舗].[店舗CD] = [M_配送基本2014_追加].[店舗CD] "
    xSql = xSql & "	AND [M_配送基本2014_追加].[配送ﾊﾟﾀｰﾝCD] = ? "
    Call xParameterList.AddNumeric(xintHaiso, 4, 0)		        '配送パターンCD:Numeric(4, 0)
    
    '--締時間データ(通常)
    xSql = xSql & "LEFT JOIN ( "
    xSql = xSql & "	SELECT "
    xSql = xSql & "		 [仕入先CD] "
    xSql = xSql & "		,[企業CD] "
    xSql = xSql & "		,[営業所CD] "
    xSql = xSql & "		,[店舗CD] "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 1 THEN [発注締時間] END) AS 締時間1 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 2 THEN [発注締時間] END) AS 締時間2 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 3 THEN [発注締時間] END) AS 締時間3 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 4 THEN [発注締時間] END) AS 締時間4 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 5 THEN [発注締時間] END) AS 締時間5 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 6 THEN [発注締時間] END) AS 締時間6 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 7 THEN [発注締時間] END) AS 締時間7 "
    xSql = xSql & "	FROM [M_発注締時間] WITH(NOLOCK) "
    xSql = xSql & "	WHERE [仕入先CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		    '仕入先CD:Numeric(8, 0)
    xSql = xSql & "	AND   [当日納品区分] = 0 "
    xSql = xSql & "	AND   [発注日] = '9999/99/99' "
    xSql = xSql & "	AND   [配送ﾊﾟﾀｰﾝCD] = ? "
    Call xParameterList.AddNumeric(xintHaiso, 5, 0)		        '配送パターンCD:Numeric(5, 0)
    xSql = xSql & "	GROUP BY "
    xSql = xSql & "		[仕入先CD],[企業CD],[営業所CD],[店舗CD] "
    xSql = xSql & "	) AS 締時間 "
    xSql = xSql & "	ON  [企業営業所店舗].[仕入先CD] = [締時間].[仕入先CD] "
    xSql = xSql & "	AND [企業営業所店舗].[企業CD] = [締時間].[企業CD] "
    xSql = xSql & "	AND [企業営業所店舗].[営業所CD] = [締時間].[営業所CD] "
    xSql = xSql & "	AND [企業営業所店舗].[店舗CD] = [締時間].[店舗CD] "
    
    '--締時間データ(追加)
    xSql = xSql & "LEFT JOIN ( "
    xSql = xSql & "	SELECT "
    xSql = xSql & "		 [仕入先CD] "
    xSql = xSql & "		,[企業CD] "
    xSql = xSql & "		,[営業所CD] "
    xSql = xSql & "		,[店舗CD] "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 1 THEN [発注締時間] END) AS 締時間1 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 2 THEN [発注締時間] END) AS 締時間2 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 3 THEN [発注締時間] END) AS 締時間3 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 4 THEN [発注締時間] END) AS 締時間4 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 5 THEN [発注締時間] END) AS 締時間5 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 6 THEN [発注締時間] END) AS 締時間6 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 7 THEN [発注締時間] END) AS 締時間7 "
    xSql = xSql & "	FROM [M_発注締時間_追加] WITH(NOLOCK) "
    xSql = xSql & "	WHERE [仕入先CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		    '仕入先CD:Numeric(8, 0)
    xSql = xSql & "	AND   [当日納品区分] = 0 "
    xSql = xSql & "	AND   [発注日] = '9999/99/99' "
    xSql = xSql & "	AND   [配送ﾊﾟﾀｰﾝCD] = ? "
    Call xParameterList.AddNumeric(xintHaiso, 5, 0)		        '配送パターンCD:Numeric(5, 0)
    xSql = xSql & "	GROUP BY "
    xSql = xSql & "		[仕入先CD],[企業CD],[営業所CD],[店舗CD] "
    xSql = xSql & "	) AS 締時間_追加 "
    xSql = xSql & "	ON  [企業営業所店舗].[仕入先CD] = [締時間_追加].[仕入先CD] "
    xSql = xSql & "	AND [企業営業所店舗].[企業CD] = [締時間_追加].[企業CD] "
    xSql = xSql & "	AND [企業営業所店舗].[営業所CD] = [締時間_追加].[営業所CD] "
    xSql = xSql & "	AND [企業営業所店舗].[店舗CD] = [締時間_追加].[店舗CD] "

    '上位企業配送データ
    If xintDisplayInfo = P_CON_TUJYO_HAISO Then
        '*通常設定検索時
        xSql = xSql & "	LEFT JOIN [M_配送基本2014] AS 企業配送 WITH(NOLOCK) "
    Else
        '*追加設定検索時
        xSql = xSql & "	LEFT JOIN [M_配送基本2014_追加] AS 企業配送 WITH(NOLOCK) "
    End If
    xSql = xSql & "		ON  [企業営業所店舗].[企業CD] = [企業配送].[企業CD] "
    xSql = xSql & "		AND [企業営業所店舗].[仕入先CD] = [企業配送].[仕入先CD] "
    xSql = xSql & "		AND [企業配送].[営業所CD] = 0 "
    xSql = xSql & "		AND [企業配送].[店舗CD] = 0 "
    xSql = xSql & "	    AND [企業配送].[配送ﾊﾟﾀｰﾝCD] = ? "
    Call xParameterList.AddNumeric(xintHaiso, 4, 0)		        '配送パターンCD:Numeric(4, 0)

    '上位営業所配送データ
    If xintDisplayInfo = P_CON_TUJYO_HAISO Then
        '*通常設定検索時
        xSql = xSql & "	LEFT JOIN [M_配送基本2014] AS 営業所配送 WITH(NOLOCK) "
    Else
        '*追加設定検索時
        xSql = xSql & "	LEFT JOIN [M_配送基本2014_追加] AS 営業所配送 WITH(NOLOCK) "
    End If
    xSql = xSql & "		ON  [企業営業所店舗].[企業CD] = [営業所配送].[企業CD] "
    xSql = xSql & "		AND [企業営業所店舗].[仕入先CD] = [営業所配送].[仕入先CD] "
    xSql = xSql & "		AND [企業営業所店舗].[仕入先営業所CD] = [営業所配送].[営業所CD] "
    xSql = xSql & "		AND [営業所配送].[営業所CD] <> 0 "
    xSql = xSql & "		AND [営業所配送].[店舗CD] = 0 "
    xSql = xSql & "	    AND [営業所配送].[配送ﾊﾟﾀｰﾝCD] = ? "
    Call xParameterList.AddNumeric(xintHaiso, 4, 0)		        '配送パターンCD:Numeric(4, 0)

    '上位企業締時間データ
    xSql = xSql & "LEFT JOIN ( "
    xSql = xSql & "	SELECT "
    xSql = xSql & "		 [企業CD] "
    xSql = xSql & "		,[仕入先CD] "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 1 THEN [発注締時間] END) AS 締時間1 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 2 THEN [発注締時間] END) AS 締時間2 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 3 THEN [発注締時間] END) AS 締時間3 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 4 THEN [発注締時間] END) AS 締時間4 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 5 THEN [発注締時間] END) AS 締時間5 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 6 THEN [発注締時間] END) AS 締時間6 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 7 THEN [発注締時間] END) AS 締時間7 "
    If xintDisplayInfo = P_CON_TUJYO_HAISO Then
        '*通常設定検索時
        xSql = xSql & " FROM [M_発注締時間] WITH(NOLOCK) "
    Else
        '*追加設定検索時
        xSql = xSql & "	FROM [M_発注締時間_追加] WITH(NOLOCK) "
    End If
    xSql = xSql & "	WHERE [仕入先CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		    '仕入先CD:Numeric(8, 0)
    xSql = xSql & "	AND   [当日納品区分] = 0 "
    xSql = xSql & "	AND   [発注日] = '9999/99/99' "
    xSql = xSql & "	AND   [配送ﾊﾟﾀｰﾝCD] = ? "
    Call xParameterList.AddNumeric(xintHaiso, 5, 0)		        '配送パターンCD:Numeric(5, 0)
    xSql = xSql & "	AND   [営業所CD] = 0 "
    xSql = xSql & "	AND   [店舗CD] = 0 "
    xSql = xSql & "	GROUP BY "
    xSql = xSql & "		[企業CD],[仕入先CD] "
    xSql = xSql & "	) AS 企業締時間 "
    xSql = xSql & "	ON  [企業営業所店舗].[企業CD] = [企業締時間].[企業CD] "
    xSql = xSql & "	AND [企業営業所店舗].[仕入先CD] = [企業締時間].[仕入先CD] "

    '上位営業所締時間データ
    xSql = xSql & "LEFT JOIN ( "
    xSql = xSql & "	SELECT "
    xSql = xSql & "		 [企業CD] "
    xSql = xSql & "		,[営業所CD] "
    xSql = xSql & "		,[仕入先CD] "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 1 THEN [発注締時間] END) AS 締時間1 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 2 THEN [発注締時間] END) AS 締時間2 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 3 THEN [発注締時間] END) AS 締時間3 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 4 THEN [発注締時間] END) AS 締時間4 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 5 THEN [発注締時間] END) AS 締時間5 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 6 THEN [発注締時間] END) AS 締時間6 "
    xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 7 THEN [発注締時間] END) AS 締時間7 "
    If xintDisplayInfo = P_CON_TUJYO_HAISO Then
        '*通常設定検索時
        xSql = xSql & "	FROM [M_発注締時間] WITH(NOLOCK) "
    Else
        '*追加設定検索時
        xSql = xSql & "	FROM [M_発注締時間_追加] WITH(NOLOCK) "
    End If
    xSql = xSql & "	WHERE [仕入先CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		    '仕入先CD:Numeric(8, 0)
    xSql = xSql & "	AND   [当日納品区分] = 0 "
    xSql = xSql & "	AND   [発注日] = '9999/99/99' "
    xSql = xSql & "	AND   [配送ﾊﾟﾀｰﾝCD] = ? "
    Call xParameterList.AddNumeric(xintHaiso, 5, 0)		        '配送パターンCD:Numeric(5, 0)
    xSql = xSql & "	AND   [営業所CD] <> 0 "
    xSql = xSql & "	AND   [店舗CD] = 0 "
    xSql = xSql & "	GROUP BY "
    xSql = xSql & "		[企業CD],[営業所CD],[仕入先CD] "
    xSql = xSql & "	) AS 営業所締時間 "
    xSql = xSql & "	ON  [企業営業所店舗].[企業CD] = [営業所締時間].[企業CD] "
    xSql = xSql & "	AND [企業営業所店舗].[仕入先営業所CD] = [営業所締時間].[営業所CD] "
    xSql = xSql & "	AND [企業営業所店舗].[仕入先CD] = [営業所締時間].[仕入先CD] "
    
    If xintDisplayInfo = P_CON_TUIKA_HAISO Then
    '追加配送複写時→上位営業所の通常設定データを取得
        '上位営業所配送データ（通常）
        xSql = xSql & "	LEFT JOIN [M_配送基本2014] AS 営業所配送_通常 WITH(NOLOCK) "
        xSql = xSql & "		ON  [企業営業所店舗].[企業CD] = [営業所配送_通常].[企業CD] "
        xSql = xSql & "		AND [企業営業所店舗].[仕入先CD] = [営業所配送_通常].[仕入先CD] "
        xSql = xSql & "		AND [企業営業所店舗].[仕入先営業所CD] = [営業所配送_通常].[営業所CD] "
        xSql = xSql & "		AND [営業所配送_通常].[営業所CD] <> 0 "
        xSql = xSql & "		AND [営業所配送_通常].[店舗CD] = 0 "
        xSql = xSql & "	    AND [営業所配送_通常].[配送ﾊﾟﾀｰﾝCD] = ? "
        Call xParameterList.AddNumeric(xintHaiso, 4, 0)		        '配送パターンCD:Numeric(4, 0)
        
        xSql = xSql & "LEFT JOIN ( "
        xSql = xSql & "	SELECT "
        xSql = xSql & "		 [企業CD] "
        xSql = xSql & "		,[営業所CD] "
        xSql = xSql & "		,[仕入先CD] "
        xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 1 THEN [発注締時間] END) AS 締時間1 "
        xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 2 THEN [発注締時間] END) AS 締時間2 "
        xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 3 THEN [発注締時間] END) AS 締時間3 "
        xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 4 THEN [発注締時間] END) AS 締時間4 "
        xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 5 THEN [発注締時間] END) AS 締時間5 "
        xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 6 THEN [発注締時間] END) AS 締時間6 "
        xSql = xSql & "		,MAX(CASE WHEN [発注曜日] = 7 THEN [発注締時間] END) AS 締時間7 "
        xSql = xSql & "	FROM [M_発注締時間] WITH(NOLOCK) "
        xSql = xSql & "	WHERE [仕入先CD] = ? "
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		    '仕入先CD:Numeric(8, 0)
        xSql = xSql & "	AND   [当日納品区分] = 0 "
        xSql = xSql & "	AND   [発注日] = '9999/99/99' "
        xSql = xSql & "	AND   [配送ﾊﾟﾀｰﾝCD] = ? "
        Call xParameterList.AddNumeric(xintHaiso, 5, 0)		        '配送パターンCD:Numeric(5, 0)
        xSql = xSql & "	AND   [営業所CD] <> 0 "
        xSql = xSql & "	AND   [店舗CD] = 0 "
        xSql = xSql & "	GROUP BY "
        xSql = xSql & "		[企業CD],[営業所CD],[仕入先CD] "
        xSql = xSql & "	) AS 営業所締時間_通常 "
        xSql = xSql & "	ON  [企業営業所店舗].[企業CD] = [営業所締時間_通常].[企業CD] "
        xSql = xSql & "	AND [企業営業所店舗].[仕入先営業所CD] = [営業所締時間_通常].[営業所CD] "
        xSql = xSql & "	AND [企業営業所店舗].[仕入先CD] = [営業所締時間_通常].[仕入先CD] "
    End If


    xstrJyoken = "WHERE"

    If apintDefault_ShoriMode = P_CON_SHORI_MODE_COPY and xintDisplayInfo = P_CON_TUIKA_HAISO Then
        '複写処理且つ、追加配送の場合、条件追加(同一階層の通常配送存在チェック)
        xSql = xSql & "	WHERE [M_配送基本2014].[企業CD] IS NOT NULL "
        xSql = xSql & "	AND [締時間].[企業CD] IS NOT NULL "
        xstrJyoken = "AND"
    End If
    
    '--取得条件
    If apintDefault_ShoriMode = P_CON_SHORI_MODE_COPY and xintCopyFromIkoFlg = 0 Then
        '複写処理且つ、複写元が新Ver.移行前の場合、条件追加(当日配送区分チェック)
        xstrArrTemp = Split(xstrSelectedKigyoCD, ",")
        
        xSql = xSql & xstrJyoken & " NOT EXISTS ( "
        xSql = xSql & "	    SELECT 'X' "
        xSql = xSql & "	    FROM ( "
        xSql = xSql & "	        SELECT "
        xSql = xSql & "	             [M_配送基本].[仕入先CD] "
        xSql = xSql & "	            ,[M_配送基本].[企業CD] "
        xSql = xSql & "	        FROM [M_配送基本] "
        If apblnConst_IkoSeigyo = True Then
            '移行判定を行う場合のみ(移行判定を行わない場合は複写先も全て移行前企業とするためM_発注ｺﾝﾄﾛｰﾙを参照しない)
            xSql = xSql & "	        LEFT JOIN [M_発注ｺﾝﾄﾛｰﾙ] "
            xSql = xSql & "	             ON [M_配送基本].[企業CD] = [M_発注ｺﾝﾄﾛｰﾙ].[企業CD] "
            xSql = xSql & "	            AND [M_発注ｺﾝﾄﾛｰﾙ].[使用開始日] <= ? "
            Call xParameterList.AddVarchar(apstrSysDate, 10)		        'システム日付
        End If
        xSql = xSql & "	        WHERE [M_配送基本].[企業CD] IN ("
        For xIdx = 0 To Ubound(xstrArrTemp)
            If xIdx = 0 Then
                xSql = xSql & "?"
            Else
                xSql = xSql & ", ?"
            End If
            Call xParameterList.AddNumeric(Trim(xstrArrTemp(xIdx)), 8, 0)		    '企業CD:Numeric(8, 0)
        Next
        xSql = xSql & ") "
        xSql = xSql & "	        AND   [M_配送基本].[仕入先CD] = ? "
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		    '仕入先CD:Numeric(8, 0)
        xSql = xSql & "	        AND   [M_配送基本].[当日納品区分] = 1 "
        If apblnConst_IkoSeigyo = True Then
            '移行判定を行う場合のみ(移行判定を行わない場合は複写先も全て移行前企業とするためM_発注ｺﾝﾄﾛｰﾙを参照しない)
            xSql = xSql & "	        AND   [M_発注ｺﾝﾄﾛｰﾙ].[企業CD] IS NULL "
        End If
        xSql = xSql & "	        UNION "
        xSql = xSql & "	        SELECT "
        xSql = xSql & "	             [M_配送基本地区].[仕入先CD] "
        xSql = xSql & "	            ,[M_配送基本地区].[企業CD] "
        xSql = xSql & "	        FROM [M_配送基本地区] "
        If apblnConst_IkoSeigyo = True Then
            '移行判定を行う場合のみ(移行判定を行わない場合は複写先も全て移行前企業とするためM_発注ｺﾝﾄﾛｰﾙを参照しない)
            xSql = xSql & "	        LEFT JOIN [M_発注ｺﾝﾄﾛｰﾙ] "
            xSql = xSql & "	             ON [M_配送基本地区].[企業CD] = [M_発注ｺﾝﾄﾛｰﾙ].[企業CD] "
            xSql = xSql & "	            AND [M_発注ｺﾝﾄﾛｰﾙ].[使用開始日] <= ? "
            Call xParameterList.AddVarchar(apstrSysDate, 10)		        'システム日付
        End If
        xSql = xSql & "	        WHERE [M_配送基本地区].[企業CD] IN ("
        For xIdx = 0 To Ubound(xstrArrTemp)
            If xIdx = 0 Then
                xSql = xSql & "?"
            Else
                xSql = xSql & ", ?"
            End If
            Call xParameterList.AddNumeric(Trim(xstrArrTemp(xIdx)), 8, 0)		    '企業CD:Numeric(8, 0)
        Next
        xSql = xSql & ") "
        xSql = xSql & "	        AND   [M_配送基本地区].[仕入先CD] = ? "
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		    '仕入先CD:Numeric(8, 0)
        xSql = xSql & "	        AND   [M_配送基本地区].[当日納品区分] = 1 "
        If apblnConst_IkoSeigyo = True Then
            '移行判定を行う場合のみ(移行判定を行わない場合は複写先も全て移行前企業とするためM_発注ｺﾝﾄﾛｰﾙを参照しない)
            xSql = xSql & "	        AND   [M_発注ｺﾝﾄﾛｰﾙ].[企業CD] IS NULL "
        End If
        xSql = xSql & "	        UNION "
        xSql = xSql & "	        SELECT "
        xSql = xSql & "	             [M_配送基本店舗].[仕入先CD] "
        xSql = xSql & "	            ,[M_配送基本店舗].[企業CD] "
        xSql = xSql & "	        FROM [M_配送基本店舗] "
        If apblnConst_IkoSeigyo = True Then
            '移行判定を行う場合のみ(移行判定を行わない場合は複写先も全て移行前企業とするためM_発注ｺﾝﾄﾛｰﾙを参照しない)
            xSql = xSql & "	        LEFT JOIN [M_発注ｺﾝﾄﾛｰﾙ] "
            xSql = xSql & "	             ON [M_配送基本店舗].[企業CD] = [M_発注ｺﾝﾄﾛｰﾙ].[企業CD] "
            xSql = xSql & "	            AND [M_発注ｺﾝﾄﾛｰﾙ].[使用開始日] <= ? "
            Call xParameterList.AddVarchar(apstrSysDate, 10)		        'システム日付
        End If
        xSql = xSql & "	        WHERE [M_配送基本店舗].[企業CD] IN ("
        For xIdx = 0 To Ubound(xstrArrTemp)
            If xIdx = 0 Then
                xSql = xSql & "?"
            Else
                xSql = xSql & ", ?"
            End If
            Call xParameterList.AddNumeric(Trim(xstrArrTemp(xIdx)), 8, 0)		    '企業CD:Numeric(8, 0)
        Next
        xSql = xSql & ") "
        xSql = xSql & "	        AND   [M_配送基本店舗].[仕入先CD] = ? "
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		    '仕入先CD:Numeric(8, 0)
        xSql = xSql & "	        AND   [M_配送基本店舗].[当日納品区分] = 1 "
        If apblnConst_IkoSeigyo = True Then
            '移行判定を行う場合のみ(移行判定を行わない場合は複写先も全て移行前企業とするためM_発注ｺﾝﾄﾛｰﾙを参照しない)
            xSql = xSql & "	        AND   [M_発注ｺﾝﾄﾛｰﾙ].[企業CD] IS NULL "
        End If
        xSql = xSql & "	        UNION "
        xSql = xSql & "	        SELECT "
        xSql = xSql & "	             [M_発注締時間].[仕入先CD] "
        xSql = xSql & "	            ,[M_発注締時間].[企業CD] "
        xSql = xSql & "	        FROM [M_発注締時間] "
        If apblnConst_IkoSeigyo = True Then
            '移行判定を行う場合のみ(移行判定を行わない場合は複写先も全て移行前企業とするためM_発注ｺﾝﾄﾛｰﾙを参照しない)
            xSql = xSql & "	        LEFT JOIN [M_発注ｺﾝﾄﾛｰﾙ] "
            xSql = xSql & "	             ON [M_発注締時間].[企業CD] = [M_発注ｺﾝﾄﾛｰﾙ].[企業CD] "
            xSql = xSql & "	            AND [M_発注ｺﾝﾄﾛｰﾙ].[使用開始日] <= ? "
            Call xParameterList.AddVarchar(apstrSysDate, 10)		        'システム日付
        End If
        xSql = xSql & "	        WHERE [M_発注締時間].[企業CD] IN ("
        For xIdx = 0 To Ubound(xstrArrTemp)
            If xIdx = 0 Then
                xSql = xSql & "?"
            Else
                xSql = xSql & ", ?"
            End If
            Call xParameterList.AddNumeric(Trim(xstrArrTemp(xIdx)), 8, 0)		    '企業CD:Numeric(8, 0)
        Next
        xSql = xSql & ") "
        xSql = xSql & "	        AND   [M_発注締時間].[仕入先CD] = ? "
        Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		    '仕入先CD:Numeric(8, 0)
        xSql = xSql & "	        AND   [M_発注締時間].[当日納品区分] = 1 "
        If apblnConst_IkoSeigyo = True Then
            '移行判定を行う場合のみ(移行判定を行わない場合は複写先も全て移行前企業とするためM_発注ｺﾝﾄﾛｰﾙを参照しない)
            xSql = xSql & "	        AND   [M_発注ｺﾝﾄﾛｰﾙ].[企業CD] IS NULL "
        End If
        xSql = xSql & "	    ) AS 配送基本 "
        xSql = xSql & "	    WHERE [企業営業所店舗].[企業CD] = [配送基本].[企業CD] "
        xSql = xSql & "	    AND   [企業営業所店舗].[仕入先CD] = [配送基本].[仕入先CD] "
        xSql = xSql & "	) "

        xstrJyoken = "AND"

    End If
    
    If xintKobetu = P_CON_KOBETU_ONLY Then
        '個別設定の登録データのみ表示を選択時
        If xintKensaku = P_CON_KENSAKU_HAISO Then
            '配送選択時
            If xintDisplayInfo = P_CON_TUJYO_HAISO Then
                '*通常設定検索時
                xSql = xSql & xstrJyoken & " (   [M_配送基本2014].[納品日1] IS NOT NULL "
                xSql = xSql & "	 OR [M_配送基本2014].[納品日2] IS NOT NULL "
                xSql = xSql & "	 OR [M_配送基本2014].[納品日3] IS NOT NULL "
                xSql = xSql & "	 OR [M_配送基本2014].[納品日4] IS NOT NULL "
                xSql = xSql & "	 OR [M_配送基本2014].[納品日5] IS NOT NULL "
                xSql = xSql & "	 OR [M_配送基本2014].[納品日6] IS NOT NULL "
                xSql = xSql & "	 OR [M_配送基本2014].[納品日7] IS NOT NULL "
                xSql = xSql & "	) "
            Else
                '*追加設定検索時
                xSql = xSql & xstrJyoken & " (   [M_配送基本2014_追加].[納品日1] IS NOT NULL "
                xSql = xSql & "	 OR [M_配送基本2014_追加].[納品日2] IS NOT NULL "
                xSql = xSql & "	 OR [M_配送基本2014_追加].[納品日3] IS NOT NULL "
                xSql = xSql & "	 OR [M_配送基本2014_追加].[納品日4] IS NOT NULL "
                xSql = xSql & "	 OR [M_配送基本2014_追加].[納品日5] IS NOT NULL "
                xSql = xSql & "	 OR [M_配送基本2014_追加].[納品日6] IS NOT NULL "
                xSql = xSql & "	 OR [M_配送基本2014_追加].[納品日7] IS NOT NULL "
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
                '*追加設定検索時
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
    xSql = xSql & "  [企業営業所店舗].[企業CD] "
    xSql = xSql & " ,[企業営業所店舗].[仕入先営業所CD]"
    xSql = xSql & " ,[企業営業所店舗].[店舗CD]"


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
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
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
    '--企業データ
	xSql = ""	
    xSql = xSql & "SELECT "
    xSql = xSql & "	 [企業CD] "
    xSql = xSql & " ,[仕入先CD] "
    xSql = xSql & "	,[営業所CD] "
    xSql = xSql & "	,[店舗CD] "
    xSql = xSql & "	,[配送ﾊﾟﾀｰﾝCD] "
    xSql = xSql & "	,[第何曜日] "
    xSql = xSql & "	,[曜日] "
    xSql = xSql & "FROM [M_配送休日設定] "
    xSql = xSql & "WHERE [仕入先CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    If afIsExistSelect(xlngKigyo) = 1 Then
        xSql = xSql & "AND   [企業CD] = ? "
        Call xParameterList.AddNumeric(xlngKigyo, 8, 0)		        '企業CD:Numeric(8, 0)
    End If
    xSql = xSql & "AND   [配送ﾊﾟﾀｰﾝCD] = ? "
    Call xParameterList.AddNumeric(xintHaiso, 4, 0)		        '配送パターンCD:Numeric(4, 0)
    xSql = xSql & "AND   [営業所CD] = 0 "
    xSql = xSql & "AND   [店舗CD] = 0 "

    '--営業所データ
    xSql = xSql & "UNION "
    xSql = xSql & "SELECT "
    xSql = xSql & "	 [企業CD] "
    xSql = xSql & " ,[仕入先CD] "
    xSql = xSql & "	,[営業所CD] "
    xSql = xSql & "	,[店舗CD] "
    xSql = xSql & "	,[配送ﾊﾟﾀｰﾝCD] "
    xSql = xSql & "	,[第何曜日] "
    xSql = xSql & "	,[曜日] "
    xSql = xSql & "FROM [M_配送休日設定] "
    xSql = xSql & "WHERE [仕入先CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    If afIsExistSelect(xlngKigyo) = 1 Then
        xSql = xSql & "AND   [企業CD] = ? "
        Call xParameterList.AddNumeric(xlngKigyo, 8, 0)		        '企業CD:Numeric(8, 0)
    End If
    xSql = xSql & "AND   [配送ﾊﾟﾀｰﾝCD] = ? "
    Call xParameterList.AddNumeric(xintHaiso, 4, 0)		        '配送パターンCD:Numeric(4, 0)
    If afIsExistSelect(xlngEigyosho) = 1 Then
        xSql = xSql & "AND   [営業所CD] = ? "
        Call xParameterList.AddNumeric(xlngEigyosho, 4, 0)		    '営業所CD:Numeric(4, 0)
    End If
    xSql = xSql & "AND   [営業所CD] <> 0 "
    xSql = xSql & "AND   [店舗CD] = 0 "

    '--店舗データ
    xSql = xSql & "UNION "
    xSql = xSql & "SELECT "
    xSql = xSql & "	 [企業CD] "
    xSql = xSql & " ,[仕入先CD] "
    xSql = xSql & "	,[営業所CD] "
    xSql = xSql & "	,[店舗CD] "
    xSql = xSql & "	,[配送ﾊﾟﾀｰﾝCD] "
    xSql = xSql & "	,[第何曜日] "
    xSql = xSql & "	,[曜日] "
    xSql = xSql & "FROM [M_配送休日設定] "
    xSql = xSql & "WHERE [仕入先CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
    If afIsExistSelect(xlngKigyo) = 1 Then
        xSql = xSql & "AND   [企業CD] = ? "
        Call xParameterList.AddNumeric(xlngKigyo, 8, 0)		        '企業CD:Numeric(8, 0)
    End If
    xSql = xSql & "AND   [配送ﾊﾟﾀｰﾝCD] = ? "
    Call xParameterList.AddNumeric(xintHaiso, 4, 0)		        '配送パターンCD:Numeric(4, 0)
    xSql = xSql & "AND   [営業所CD] = 0 "
    If afIsExistSelect(xstrTenpo) = 1 Then
        '選択店舗CDに"選択無し"が含まれていない場合
        xstrArrTemp = Split(xstrTenpo, ",")
        xSql = xSql & "	AND   CONVERT (NUMERIC, "
        xSql = xSql & "				 RIGHT('00000000' + CONVERT(VARCHAR, [企業CD]), 8) "
        xSql = xSql & "			     + RIGHT('0000' + CONVERT(VARCHAR, [店舗CD]), 4)) IN ("
        For xIdx = 0 To Ubound(xstrArrTemp)
            If xIdx = 0 Then
                xSql = xSql & "?"
            Else
                xSql = xSql & ", ?"
            End If
            Call xParameterList.AddNumeric(Trim(xstrArrTemp(xIdx)), 12, 0)		    '企業CD+店舗CD:Numeric(12, 0)
        Next
        xSql = xSql & ") "
    End If
    xSql = xSql & "AND   [店舗CD] <> 0 "

    xSql = xSql & "ORDER BY "
    xSql = xSql & "  [企業CD] "
    xSql = xSql & " ,[営業所CD]"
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
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'************************************************************************
	afIsExistSelect = cfIIf(InStr("," & vSelectValues & "," , ",0,") <> 0, 0, 1)
End Function


	
%>
