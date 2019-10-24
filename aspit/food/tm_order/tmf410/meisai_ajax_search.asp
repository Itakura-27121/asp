<%@ Language=VBScript %>
<% Option Explicit %>
<%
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
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/tenpo_tmf410/Tenpo_tmf410_Select_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/tenpo_tmf410/Tenpo_tmf410_Search.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/tenpo_tmf410/Tenpo_tmf410_Search_js.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf410/const.asp"-->
<!--#INCLUDE FILE="../tmf410/default_vbs.asp"-->
<!--#INCLUDE FILE="../tmf410/meisai_js.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
	'【明細の列INDEX】
	Dim P_CON_COL_XCOLUMN_CD           '項目CD（業態CD or 店舗CD)
	Dim P_CON_COL_XCOLUMN_NM           '項目名称(業態名称 or 店舗名称)
	Dim P_CON_COL_HACCHUBUNRUI_CD      '発注分類CD
	Dim P_CON_COL_HACCHUBUNRUI_NM      '発注分類名称
	Dim P_CON_COL_START_DAY            '使用開始日
	Dim P_CON_COL_END_DAY              '使用終了日
	Dim P_CON_COL_USE_KUBUN            '使用区分
	Dim P_CON_COL_HBSELECT_FLG         'M_発注分類選択のデータの有無
	Dim P_CON_COL_BUMON_HBSELECT_FLG   'M_部門発注分類選択のデータの有無
	Dim P_CON_COL_HBCTRL_SHIIRE_FLG    'M_発注分類制御_仕入先のデータの有無
	Dim P_CON_COL_HBCTRL_TENPO_OB      'M_発注分類制御_店舗・オーダーブック制御区分
	
	'■変数宣言
	Dim apintKensaku                '処理結果
	Dim xintDirection               'ページ遷移方向【0:そのまま -1:前のページ 1:次のページ】
	Dim xlngRcdNum                  '選択レコード
	Dim xintMaxCount				'表示件数
	Dim xintHacchuBunruiTanni		'発注分類設定単位
	Dim xstrGyotai                  '業態CD
	Dim xarrGyotaiCD                '業態CD格納配列
	Dim xstrTenpoIdx                '店舗インデックス
	Dim xstrShiteibi			    '使用期間・指定日
	Dim xintUseEndFlg               '使用期間区分・使用終了  【0:False 1:True】
	Dim xintUseNowFlg               '使用期間区分・使用中    【0:False 1:True】
	Dim xintUseBeforeFlg            '使用期間区分・使用開始前【0:False 1:True】
	Dim xintShiyouGyomuKbn			'使用業務区分
	Dim xintHacchuBunruiKbn         '発注分類指定区分
	Dim xstrHacchuBunruiCD_From		'発注分類コード(From)
	Dim xintHacchuBunruiCD_To		'発注分類コード(To)
	Dim xstrHacchuBunruiNm			'発注分類名称
	
	Dim apintHBDispFlg_Shiiresaki   '発注分類表示制御使用フラグ_仕入先【0:使用しない 1:使用する】
	Dim apintHBDispFlg_Bumon        '発注分類表示制御使用フラグ_部門  【0:使用しない 1:使用する】
	Dim apintSearchResult              '検索結果
	Dim aparrMeisaiData()           '検索データ格納配列
	Dim apMeisaiListCnt             '検索データ件数
	
	Dim objBASP
	Dim xSql
	Dim xParameterList
	Dim xTemp()
	Dim xIdx
	
	
	'POSTされた値を取得
	'JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
On Error Resume Next
	Set objBASP = Server.CreateObject("BASP21")
	apstrLogName            = cfRequestToCStr("strLogName")
	apstrKitenDay           = cfRequestToCStr("strKitenDay")
	xintDirection           = cfRequestToCInt("intDirection", 0)
	xlngRcdNum              = cfRequestToCLng("lngRcdNumber", 0)
	xintMaxCount            = cfRequestToCInt("intMaxCount", 15)
	xintHacchuBunruiTanni   = cfRequestToCInt("intHacchuBunruiTanni", 0)
	xstrGyotai            = cfRequestToCStr("strGyotai")
	xstrTenpoIdx            = cfRequestToCStr("strTenpo")
	xstrShiteibi            = cfRequestToCStr("strShiteibi")
	xintUseEndFlg           = cfRequestToCInt("chkShiyouKikanEnd", 0)
	xintUseNowFlg           = cfRequestToCInt("chkShiyouKikanNow", 0)
	xintUseBeforeFlg        = cfRequestToCInt("chkShiyouKikanBefore", 0)
	xintShiyouGyomuKbn        = cfRequestToCInt("intShiyouGyomuKbn", 111)
	xintHacchuBunruiKbn     = cfRequestToCInt("intHacchuBunruiShitei", 0)
	xstrHacchuBunruiCD_From = cfRequestToCStr("strHacchuBunruiCD_From")
	xintHacchuBunruiCD_To   = cfRequestToCInt("intHacchuBunruiCD_To", 0)
	xstrHacchuBunruiNm      = cfRequestToCStrWithBASP("strHacchuBunruiNM", objBASP)
	
	
	Set objBASP = Nothing
On Error GoTo 0

    If apstrwkComType = CON_TENPO Then
        xintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO
    End If

    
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
	Select Case apintKensaku
	Case P_CON_MEISAI_KENSAKU_ERROR		'エラー発生
		Response.Write("err")
	Case P_CON_MEISAI_KENSAKU_NONE		'検索結果無し
		Response.Write("data_none")
	Case P_CON_MEISAI_KENSAKU_SUCCESS	'検索成功
		Call asCreateHtml_Kensaku()
		Call asCreateHtml_Meisai()
		Call asCreateJavascript_AfterMeisaiSearch()
	End Select
	
Sub asMeisai_Search_ajaxMain()
'************************************************************************
'*  関数名      : Sub asMeisai_Search_ajaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴　  : Rev 13.10.4 新規作成 by 森川
'************************************************************************
    
    '発注分類表示制御使用フラグ取得
    If Not afGetHBDispCtrlFlg(apintHBDispFlg_Shiiresaki,apintHBDispFlg_Bumon) Then
        apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
        Exit Sub
    End If
    
    If apintHBDispFlg_Bumon = 1 Then
        '部門存在チェック
        If Not afIsExistBumon(apintHBDispFlg_Bumon) Then
            apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
            Exit Sub
        End If
    End If
    
    '定数の指定
    Call asSetConst()
    
    
    '明細のデータ取得
    If Not afSearchData() Then
        Exit Sub
    End If
    
    
	apintKensaku      = P_CON_MEISAI_KENSAKU_SUCCESS
End Sub


Sub asSetConst()
'************************************************************************
'*  関数名      : Function afGetHBDispCtrlFlg()
'*  機能概要    : 定数の指定
'*  引数        : 
'*  備考        : 
'*  更新履歴　  : Rev 13.10.4 新規作成 by 森川
'************************************************************************
    Dim xIndex
    
    P_CON_COL_XCOLUMN_CD         = 0
    P_CON_COL_XCOLUMN_NM         = 1
    P_CON_COL_HACCHUBUNRUI_CD    = 2
    P_CON_COL_HACCHUBUNRUI_NM    = 3
    P_CON_COL_START_DAY          = 4
    P_CON_COL_END_DAY            = 5
    P_CON_COL_USE_KUBUN          = 6
	
    xIndex = 7
    
    '▼発注分類表示制御使用フラグ_仕入先 = 1のとき
    If apintHBDispFlg_Shiiresaki = 1 Then
        '--M_発注分類選択のデータの有無
        P_CON_COL_HBSELECT_FLG = xIndex
        xIndex = xIndex + 1
    End If
        
    '▼発注分類表示制御使用フラグ_部門 = 1のとき
    If apintHBDispFlg_Bumon = 1 Then
        '--M_部門発注分類選択のデータの有無
        P_CON_COL_BUMON_HBSELECT_FLG = xIndex
        xIndex = xIndex + 1
    End If
    
    '--M_発注分類制御_仕入先のデータの有無  
    P_CON_COL_HBCTRL_SHIIRE_FLG = xIndex
    xIndex = xIndex + 1
    
    '▼発注分類設定単位 = 店舗の場合
    If xintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO Then
        '--M_発注分類制御_店舗のOB制御区分
        P_CON_COL_HBCTRL_TENPO_OB = xIndex
    End If
         
    

End Sub

Function afSearchData()
'************************************************************************
'*  関数名　　: Function afSearchData()
'*  機能概要　: 明細取得SQLの作成
'*  引数　　　: 無し
'*  戻り値    : True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 13.10.4 新規作成 by 森川
'************************************************************************
    Dim xSql
    Dim xParameterlist
    Dim xIdx
    Dim xVal
    
    Dim xarrHacchuBunruiCD  '発注分類CD用配列
    Dim xKbn                '使用業務区分
    Dim xSign               '使用業務区分・抽出記号
    
    Dim xTable      'テーブル名
    Dim xColumn     'カラム名
    Dim xJoin       'JOINするテーブル名
    Dim xName     'JOINしたテーブルから取得する値のカラム名
  
    
    afSearchData = False
    
    If apstrwkComType = CON_HONBU Then
        '業態CDを配列にセット
	    If xstrGyotai <> 0 then
            xarrGyotaiCD = Split(xstrGyotai,",")
        End If
    End If
    
    '使用業務区分のセット
    Select Case xintShiyouGyomuKbn
    Case 1
        xKbn = P_CON_GYOMU_ZAIKO_HACCHU
        xSign = "="
    Case 10
        xKbn = P_CON_GYOMU_HACCHU_ONLY
        xSign = "="
    Case 100
        xKbn = P_CON_GYOMU_ZAIKO_ONLY
        xSign = "="
    Case 11
        xKbn = P_CON_GYOMU_ZAIKO_ONLY
        xSign = "<>"
    Case 101
        xKbn = P_CON_GYOMU_HACCHU_ONLY
        xSign = "<>"
    Case 110
        xKbn = P_CON_GYOMU_ZAIKO_HACCHU
        xSign = "<>"
    End Select
    
    If xintHacchuBunruiKbn = P_CON_INPUT_SHITEI_MULTI Then     '発注分類指定区分・複数選択時
        '発注分類CDを配列にセット
	    If xstrHacchuBunruiCD_From <> "" then
    	    xarrHacchuBunruiCD = Split(xstrHacchuBunruiCD_From,",")
        End If
    End If    
    
    'データを取得するテーブルなどの設定
    If xintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI Then
        xTable    = "M_業態発注分類"
        xColumn   = "業態CD"
        xJoin     = "M_業態"
        xName   = "業態名称"
    Else
        xTable  = "M_発注分類"
        xColumn = "店舗CD"
        xJoin   = "M_店舗"
        xName = "店舗名称"
    End If
    
    Set xParameterList = New ParameterList
    
    xSql = "SELECT DISTINCT "        
    xSql = xSql & xTable & "." & xColumn 
    xSql = xSql & ", " & xJoin & "." & xName 
    xSql = xSql & ", " & xTable & ".発注分類CD"
    xSql = xSql & ", " & xTable & ".発注分類名称"
    xSql = xSql & ", " & xTable & ".使用開始日"
    xSql = xSql & ", " & xTable & ".使用終了日"
    xSql = xSql & ", " & xTable & ".使用区分"
    '▼発注コントロール・発注分類表示制御使用フラグ＿仕入先 = 1 のときのみ
    If apintHBDispFlg_Shiiresaki = 1 Then
        xSql = xSql & " , CASE WHEN TEMP_発注分類選択.企業CD IS NULL "
        xSql = xSql & " THEN 0"
        xSql = xSql & " ELSE 1"
        xSql = xSql & " END AS 発注分類選択存在ﾌﾗｸﾞ "
    End If
        
    '▼発注コントロール・発注分類表示制御使用フラグ＿部門 = 1 かつ 部門が存在するときのみ
    If apintHBDispFlg_Bumon = 1 Then
        xSql = xSql & " , CASE WHEN TEMP_部門発注分類選択.企業CD IS NULL "
        xSql = xSql & " THEN 0"
        xSql = xSql & " ELSE 1"
        xSql = xSql & " END AS 部門発注分類選択存在ﾌﾗｸﾞ "
    End If
        
    xSql = xSql & " , CASE WHEN M_発注分類制御_仕入先.企業CD IS NULL "
    xSql = xSql & " THEN 0"
    xSql = xSql & " ELSE 1"
    xSql = xSql & " END AS 発注分類制御_仕入先存在ﾌﾗｸﾞ "
    
    '▼発注分類設定単位 = 店舗 のときのみ
    If xintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO Then
        xSql = xSql & " , M_発注分類制御_店舗.OB制御区分 "
    End If
 
    xSql = xSql & " FROM " & xTable
    
    If xintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI Then
        xSql = xSql & " LEFT JOIN " & xJoin
        xSql = xSql & " ON " & xTable & ".企業CD = " & xJoin & ".企業CD"
        xSql = xSql & " AND " & xTable & "." & xColumn & " = " & xJoin & "." & xColumn
    Else
        xSql = xSql & " INNER JOIN " & xJoin
        xSql = xSql & " ON " & xTable & ".企業CD = " & xJoin & ".企業CD"
        xSql = xSql & " AND " & xTable & "." & xColumn & " = " & xJoin & "." & xColumn
        If apstrwkComType = CON_HONBU Then
            xSql = xSql & " INNER JOIN("
	        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(G_CON_FC_MODE_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, "", "0", xstrTenpoIdx, xParameterList)
            xSql = xSql & " ) WK_選択店舗 "
            xSql = xSql & "ON "
            xSql = xSql & " M_店舗.企業CD = WK_選択店舗.企業CD AND M_店舗.店舗CD = WK_選択店舗.店舗CD "
        End If
    End If
    
    
    '▼M_発注コントロール.発注分類表示制御使用フラグ_仕入先 = 1のときのみ
    If apintHBDispFlg_Shiiresaki = 1 Then
        If xintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO Then
        '--*店舗発注分類の場合
            xSql = xSql & " LEFT JOIN M_発注分類選択 AS TEMP_発注分類選択 "
            xSql = xSql & "  ON M_発注分類.企業CD = TEMP_発注分類選択.企業CD "
            xSql = xSql & "  AND M_発注分類.店舗CD = TEMP_発注分類選択.店舗CD "
            xSql = xSql & "  AND M_発注分類.発注分類CD = TEMP_発注分類選択.発注分類CD "
            xSql = xSql & "  AND TEMP_発注分類選択.業店判断ﾌﾗｸﾞ = ? "
                Call xParameterList.AddNumeric(xintHacchuBunruiTanni,1,0)	'発注分類設定単位…Numeric(1,0)
        Else
        '--*業態発注分類の場合
            xSql = xSql & " LEFT JOIN ( "
            xSql = xSql & " SELECT "
            xSql = xSql & " M_発注分類選択.企業CD "
            xSql = xSql & ",M_発注分類選択.店舗CD "
            xSql = xSql & ",M_発注分類選択.仕入先CD "
            xSql = xSql & ",M_発注分類選択.発注分類CD "
            xSql = xSql & ",M_発注分類選択.業店判断ﾌﾗｸﾞ "
            xSql = xSql & ",M_発注分類選択.規定値ﾌﾗｸﾞ "
            xSql = xSql & ",M_店舗.業態CD "
            xSql = xSql & " FROM M_発注分類選択 "
            xSql = xSql & " LEFT JOIN M_店舗 "
            xSql = xSql & " ON M_発注分類選択.企業CD = M_店舗.企業CD "
            xSql = xSql & " AND M_発注分類選択.店舗CD = M_店舗.店舗CD "
            xSql = xSql & " ) AS TEMP_発注分類選択 "
            xSql = xSql & " ON M_業態発注分類.企業CD = TEMP_発注分類選択.企業CD "
            xSql = xSql & " AND M_業態発注分類.発注分類CD = TEMP_発注分類選択.発注分類CD "
            xSql = xSql & " AND M_業態発注分類.業態CD = TEMP_発注分類選択.業態CD "
            xSql = xSql & "  AND TEMP_発注分類選択.業店判断ﾌﾗｸﾞ = ? "
                Call xParameterList.AddNumeric(xintHacchuBunruiTanni,1,0)	'発注分類設定単位…Numeric(1,0)
        End If
        
    End If
    
    '▼M_発注コントロール.発注分類表示制御使用フラグ_部門 = 1 かつ 部門が存在するときのみ
    If apintHBDispFlg_Bumon = 1 Then
        If xintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO Then
        '--*店舗発注分類の場合
            xSql = xSql & " LEFT JOIN M_部門発注分類選択 AS TEMP_部門発注分類選択 "
            xSql = xSql & "  ON M_発注分類.企業CD = TEMP_部門発注分類選択.企業CD "
            xSql = xSql & "  AND M_発注分類.店舗CD = TEMP_部門発注分類選択.店舗CD " 
            xSql = xSql & "  AND M_発注分類.発注分類CD = TEMP_部門発注分類選択.発注分類CD " 
            xSql = xSql & "  AND TEMP_部門発注分類選択.業店判断ﾌﾗｸﾞ = ? "
                Call xParameterList.AddNumeric(xintHacchuBunruiTanni,1,0)	'発注分類設定単位…Numeric(1,0)
        Else
        '--*業態発注分類の場合
            xSql = xSql & " LEFT JOIN ( "
            xSql = xSql & " SELECT "
            xSql = xSql & " M_部門発注分類選択.企業CD "
            xSql = xSql & ",M_部門発注分類選択.店舗CD "
            xSql = xSql & ",M_部門発注分類選択.部門CD "
            xSql = xSql & ",M_部門発注分類選択.発注分類CD "
            xSql = xSql & ",M_部門発注分類選択.業店判断ﾌﾗｸﾞ "
            xSql = xSql & ",M_部門発注分類選択.規定値ﾌﾗｸﾞ "
            xSql = xSql & ",M_店舗.業態CD "
            xSql = xSql & " FROM M_部門発注分類選択 "
            xSql = xSql & " LEFT JOIN M_店舗 "
            xSql = xSql & " ON M_部門発注分類選択.企業CD = M_店舗.企業CD "
            xSql = xSql & " AND M_部門発注分類選択.店舗CD = M_店舗.店舗CD "
            xSql = xSql & " ) AS TEMP_部門発注分類選択 "
            xSql = xSql & " ON M_業態発注分類.企業CD = TEMP_部門発注分類選択.企業CD "
            xSql = xSql & " AND M_業態発注分類.発注分類CD = TEMP_部門発注分類選択.発注分類CD "
            xSql = xSql & " AND M_業態発注分類.業態CD = TEMP_部門発注分類選択.業態CD "
            xSql = xSql & "  AND TEMP_部門発注分類選択.業店判断ﾌﾗｸﾞ = ? "
                Call xParameterList.AddNumeric(xintHacchuBunruiTanni,1,0)	'発注分類設定単位…Numeric(1,0)    
        End If
    End If
        
    xSql = xSql & " LEFT JOIN M_発注分類制御_仕入先 "
    xSql = xSql & "  ON " & xTable & ".企業CD  = M_発注分類制御_仕入先.企業CD "
    xSql = xSql & "  AND M_発注分類制御_仕入先.Key区分 = ? "
        Call xParameterList.AddNumeric(xintHacchuBunruiTanni,1,0)	'発注分類設定単位…Numeric(1,0) 
    xSql = xSql & "  AND "& xTable & "." & xColumn & "= M_発注分類制御_仕入先.KeyCD " 
    xSql = xSql & "  AND " & xTable & ".発注分類CD  = M_発注分類制御_仕入先.発注分類CD "
    xSql = xSql & " AND EXISTS ("
    xSql = xSql & " SELECT  * "
    xSql = xSql & " FROM M_企業仕入先 "
    xSql = xSql & "  WHERE M_発注分類制御_仕入先.企業CD = M_企業仕入先.企業CD "
    xSql = xSql & "  AND M_発注分類制御_仕入先.仕入先CD = M_企業仕入先.仕入先CD "
    xSql = xSql & "  AND M_企業仕入先.OBﾒﾝﾃ区分 = " & P_CON_OBMAINTENANCE_LIMITED & " ) "
    
    '--14/6/6-------------------------------------------------------------------------------
    'If apintHBDispFlg_Shiiresaki = 1 Then
    '    xSql = xSql & " AND EXISTS ("
    '    xSql = xSql & " SELECT  * "
    '    xSql = xSql & " FROM "
    '    xSql = xSql & " M_発注分類選択 "
    '    If xintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI Then
        '--*業態発注分類の場合
    '        xSql = xSql & " INNER JOIN "
    '        xSql = xSql & " M_店舗 "
    '        xSql = xSql & " ON "
    '        xSql = xSql & " M_発注分類選択.企業CD = M_店舗.企業CD  "
    '        xSql = xSql & " AND "
    '        xSql = xSql & " M_発注分類選択.店舗CD = M_店舗.店舗CD  "
    '    End If
    '    xSql = xSql & " WHERE "
    '    xSql = xSql & " M_発注分類選択.企業CD = M_発注分類制御_仕入先.企業CD  "
    '    xSql = xSql & " AND "
    '    xSql = xSql & " M_発注分類選択.仕入先CD = M_発注分類制御_仕入先.仕入先CD "
    '    If xintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO Then
        '--*店舗発注分類の場合
    '        xSql = xSql & " AND "
    '        xSql = xSql & "M_発注分類選択.店舗CD = M_発注分類制御_仕入先.KeyCD "
    '    Else
        '--*業態発注分類の場合
    '        xSql = xSql & " AND "
    '        xSql = xSql & "M_店舗.業態CD = M_発注分類制御_仕入先.KeyCD " 
    '    End If
    '    xSql = xSql & " AND "
    '    xSql = xSql & "M_発注分類選択.発注分類CD = M_発注分類制御_仕入先.発注分類CD "
    '    xSql = xSql & " AND "
    '    xSql = xSql & "M_発注分類選択.業店判断ﾌﾗｸﾞ = M_発注分類制御_仕入先.Key区分 ) " 
    'End If
    '---------------------------------------------------------------------------------------
    
    '▼発注分類設定単位 = 店舗 のときのみ
    If xintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO Then
        xSql = xSql & " LEFT JOIN M_発注分類制御_店舗 "
        xSql = xSql & "  ON " & xTable & ".企業CD  = M_発注分類制御_店舗.企業CD " 
        xSql = xSql & "  AND " & xTable & ".店舗CD  = M_発注分類制御_店舗.店舗CD " 
        xSql = xSql & "  AND " & xTable & ".発注分類CD  = M_発注分類制御_店舗.発注分類CD " 
    End If
        
    xSql = xSql & " WHERE "
    xSql = xSql & xTable & ".企業CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
    If apstrwkComType = CON_HONBU Then
        If xintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI And xstrGyotai <> 0 Then
            xSql = xSql & " AND "
            xSql = xSql & "M_業態発注分類.業態CD IN ( "
            For xIdx = 0 To Ubound(xarrGyotaiCD)-1
	            'パラメータ入力用に値をセット
	            xVal = CInt(xarrGyotaiCD(xIdx))
	            xSql = xSql & "?,"
	                Call xParameterList.AddNumeric(xVal,4,0)	'業態CD…Numeric(4,0)
	        Next
	        xVal = CInt(xarrGyotaiCD(xIdx))
	        xSql = xSql & "?) "
	            Call xParameterList.AddNumeric(xVal,4,0)	'業態CD…Numeric(4,0) 
        ElseIf xintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO And xstrGyotai <> 0 Then
            xSql = xSql & " AND "
            xSql = xSql & "M_店舗.業態CD IN ("
            For xIdx = 0 To Ubound(xarrGyotaiCD)-1
	            'パラメータ入力用に値をセット
	            xVal = CInt(xarrGyotaiCD(xIdx))
	            xSql = xSql & "?,"
	                Call xParameterList.AddNumeric(xVal,4,0)	'業態CD…Numeric(4,0)
	        Next
	        xVal = CInt(xarrGyotaiCD(xIdx))
	        xSql = xSql & "?) "
	            Call xParameterList.AddNumeric(xVal,4,0)	'業態CD…Numeric(4,0)   
        End If
    Else
        xSql = xSql & " AND "
        xSql = xSql & "M_発注分類.店舗CD = ? "
            Call xParameterList.AddNumeric(apintLogonTenpoCd,4,0)	'店舗CD…Numeric(4,0)
    End If   
        
         
    
    '▼使用期間の条件
    '--使用終了がチェックされていない場合
    If xintUseEndFlg = 0 Then
        xSql = xSql & " AND "
        xSql = xSql & xTable & ".使用終了日 >= ? "
            Call xParameterList.AddVarchar(xstrShiteibi,10)	'指定日付…Varchar(10)
    End If
    
    '--使用中がチェックされていない場合
    If xintUseNowFlg = 0 Then
        xSql = xSql & " AND ("
        xSql = xSql & xTable & ".使用終了日 < ? "
            Call xParameterList.AddVarchar(xstrShiteibi,10)	'指定日付…Varchar(10)
        xSql = xSql & " OR "
        xSql = xSql & xTable & ".使用開始日 > ? ) "
            Call xParameterList.AddVarchar(xstrShiteibi,10)	'指定日付…Varchar(10)
    End If
    
    '--使用開始前がチェックされていない場合
    If xintUseBeforeFlg = 0 Then
        xSql = xSql & " AND "
        xSql = xSql & xTable & ".使用開始日 <= ? "
            Call xParameterList.AddVarchar(xstrShiteibi,10)	'指定日付…Varchar(10)
    End If
    
    '▼使用業務区分の条件
    If xintShiyouGyomuKbn <> 111 Then
        xSql = xSql & " AND "
        xSql = xSql & xTable & ".使用区分 " & xSign & " ? "
            Call xParameterList.AddNumeric(xKbn,1,0)	'使用業務区分…Numeric(1,0)
    End If 
    
    '▼発注分類CDの条件
    If xstrHacchuBunruiCD_From <> "" Or xintHacchuBunruiCD_To <> 0 Then                      
        Select Case xintHacchuBunruiKbn
        '--値指定の場合
        Case P_CON_INPUT_SHITEI_VALUE
            xSql = xSql & " AND "
            xSql = xSql & xTable & ".発注分類CD = ? "
                Call xParameterList.AddNumeric(xstrHacchuBunruiCD_From,4,0)	'発注分類CD…Numeric(4,0)    
        
        '--複数指定の場合
        Case P_CON_INPUT_SHITEI_MULTI
            xSql = xSql & " AND "
            xSql = xSql & xTable & ".発注分類CD in ( "
                For xIdx = 0 To Ubound(xarrHacchuBunruiCD)-1
	                'パラメータ入力用に値をセット
	                xVal = CInt(xarrHacchuBunruiCD(xIdx))
	                xSql = xSql & "?,"
	                    Call xParameterList.AddNumeric(xVal,4,0)	'発注分類CD…Numeric(4,0)
	            Next
	        xVal = CInt(xarrHacchuBunruiCD(xIdx))
	        xSql = xSql & "?) "
	            Call xParameterList.AddNumeric(xVal,4,0)	'発注分類CD…Numeric(4,0) 
        
        '--前方一致の場合
        Case P_CON_INPUT_SHITEI_FRONTMATCH
            xSql = xSql & " AND "
            xSql = xSql & xTable & ".発注分類CD like ? "
                Call xParameterList.AddVarchar(xstrHacchuBunruiCD_From & "%",5)	'発注分類CD…Varchar(5)
            
        '--範囲指定の場合
        Case P_CON_INPUT_SHITEI_RANGE
            If xstrHacchuBunruiCD_From <> "" Then
                xSql = xSql & " AND "
                xSql = xSql & xTable & ".発注分類CD >= ? "
                    Call xParameterList.AddNumeric(xstrHacchuBunruiCD_From,4,0)	'発注分類CD…Numeric(4,0)
            End If
            If xintHacchuBunruiCD_To <> 0 Then
                xSql = xSql & " AND "
                xSql = xSql & xTable & ".発注分類CD <= ? "
                    Call xParameterList.AddNumeric(xintHacchuBunruiCD_To,4,0)	'発注分類CD…Numeric(4,0)
            End If  
        End Select
    End If
    
    If xstrHacchuBunruiNm <> "" Then
        xSql = xSql & " AND "
        xSql = xSql & xTable & ".発注分類名称 like ? "
            Call xParameterList.AddVarchar("%" & xstrHacchuBunruiNm & "%",22)	'発注分類名称…Varchar(22)
    End If
    xSql = xSql & " ORDER BY "
    xSql = xSql & xColumn & ",発注分類CD"
    
    apintSearchResult = cfMkSearchTbl_Param(xSql,xParameterList,xintDirection,xintMaxCount,xlngRcdNum,apMeisaiListCnt,aparrMeisaiData,"afSearchData(meisai_ajax_search.asp)",apstrLogName,apblnConst_DebugMode) 
    Select Case apintSearchResult
	    Case SQL_NG
	        Set xParameterList = Nothing
	        apintKensaku = P_CON_MEISAI_KENSAKU_ERROR
	        Exit Function
	    Case SQL_DATA_NONE
	        Set xParameterList = Nothing
	        apintKensaku = P_CON_MEISAI_KENSAKU_NONE
            Exit Function
	End Select
    
    
       
    Set xParameterList = Nothing
    
    afSearchData = True

End Function

Sub asCreateHtml_Kensaku()
'************************************************************************
'*  関数名　　: Sub asCreateHtml_Kensaku() 
'*  機能概要　: 明細HTML作成(検索条件表示部)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 13.10.4 新規作成 by 森川
'************************************************************************
    Dim xstrHBTanniNM       '発注分類設定単位ラベル
    Dim xstrShiyouKikanNM   '使用期間ラベル
    Dim xstrShiyouGyomuKbnNM  '使用業務区分ラベル
    
    Dim xPage       '現在ページ
    Dim xPageMax    '総ページ数
    Dim xVisibleBtnPrev     '前ページボタン・表示ﾌﾗｸﾞ
    Dim xVisibleBtnNext     '次ページボタン・表示ﾌﾗｸﾞ
    
    
    
    
    '◆発注分類設定単位のラベルを取得
    If xintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI Then
        xstrHBTanniNM = "業態"
    Else
        xstrHBTanniNM = "店舗"
    End If
    
    '◆使用期間ラベルを取得
    xstrShiyouKikanNM = ""
    If xintUseEndFlg = 1 And xintUseNowFlg = 1 And xintUseBeforeFlg = 1 Then
        xstrShiyouKikanNM = "全て"
    Else 
        If xintUseEndFlg = 1 then
            If xintUseNowFlg = 0 And xintUseBeforeFlg = 0 Then
                xstrShiyouKikanNM = xstrShiteibi & " 時点で使用終了"
            Else
                xstrShiyouKikanNM = xstrShiteibi & " 時点で使用終了、　"
            End If
        End If
        If xintUseNowFlg = 1 then
            If xintUseBeforeFlg = 0 Then
                xstrShiyouKikanNM = xstrShiyouKikanNM & xstrShiteibi & " 時点で使用中"
            Else
                xstrShiyouKikanNM = xstrShiyouKikanNM & xstrShiteibi & " 時点で使用中、　"
            End If
        End If
        If xintUseBeforeFlg = 1 Then
            xstrShiyouKikanNM = xstrShiyouKikanNM & xstrShiteibi & " 時点で使用開始前"
        End If
    End If
            

    '◆使用業務区分のラベルを取得
    Select Case xintShiyouGyomuKbn
    Case 1
        xstrShiyouGyomuKbnNm = "両方で使用"
    Case 10
        xstrShiyouGyomuKbnNm = "発注でのみ使用"
    Case 100
        xstrShiyouGyomuKbnNm = "在庫・棚卸で使用"
    Case 11
        xstrShiyouGyomuKbnNm = "発注でのみ使用、両方で使用"
    Case 101
        xstrShiyouGyomuKbnNm = "在庫・棚卸で使用、両方で使用"
    Case 110
        xstrShiyouGyomuKbnNm = "発注でのみ使用、在庫・棚卸で使用"
    Case 111
        xstrShiyouGyomuKbnNm = "全て"
    End Select
    
    '◆ページ遷移ボタンの設定
    '--現在ページ
    xPage = CLng(xlngRcdNum)/CLng(xintMaxCount) + 1
    '--総ページ数
    xPageMax = (CLng(apMeisaiListCnt) + CLng(xintMaxCount) -1 ) \CLng(xintMaxCount)
    '--ボタン表示制御
    If apintSearchResult = BUTTON_BACK Or apintSearchResult = BUTTON_BOTH Then
		xVisibleBtnPrev = "visible"
	Else
		xVisibleBtnPrev = "hidden"
	End If
	If apintSearchResult = BUTTON_NEXT Or apintSearchResult = BUTTON_BOTH Then
		xVisibleBtnNext = "visible"
	Else
		xVisibleBtnNext = "hidden"
	End If
    

'検索処理結果HTMLを作成
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"
%>
<div id="divMeisai_jouken" style="width:1000px;">
<!-- 検索条件表示部 -->
	<div class="divKensakuFrame">
	<table width="1000px">
	<colgroup>
	    <col width="120px">
	    <col width="10px">
	    <col width="270px">
	    <col width="100px">
	    <col width="10px">
	    <col width="*">
	</colgroup>
	    <tr>
	    <%If apstrwkComType = CON_HONBU Then %>    
	        <td nowrap>発注分類設定単位</td>
	        <td> &nbsp;：&nbsp; </td>
	        <td><%=xstrHBTanniNM %></td>
	    <%End If %>
	        <td>使用期間</td>
	        <td> &nbsp;：&nbsp; </td>
	    <%If apstrwkComType = CON_HONBU Then %>
	        <td><%=xstrShiyouKikanNM %></td>
	    <%Else %>
	        <td colspan = "4"><%=xstrShiyouKikanNM %></td>
	    <%End If %>
	    </tr>
	    <tr>
	        <td nowrap>使用業務区分</td>
	        <td> &nbsp;：&nbsp; </td>
	        <td><%=xstrShiyouGyomuKbnNm %></td>
	        <td>発注分類コード</td>
	        <td> &nbsp;：&nbsp; </td>
	        <td>
	            <%=xstrHacchuBunruiCD_From %>
            <%If xintHacchuBunruiKbn = P_CON_INPUT_SHITEI_FRONTMATCH _
                Or xintHacchuBunruiKbn = P_CON_INPUT_SHITEI_RANGE Then%>
	            &nbsp;～&nbsp;
	        <%End If %>
	        <%If xintHacchuBunruiKbn = P_CON_INPUT_SHITEI_RANGE _
	            And xintHacchuBunruiCD_To <> 0 Then %> 
	            <%=xintHacchuBunruiCD_To %>
	        <%End If %>
	       </td>
	    </tr>
	    <tr>
	       <td nowrap>発注分類名称</td>
	        <td> &nbsp;：&nbsp; </td>
	       <td><%=xstrHacchuBunruiNm %></td> 
	    </tr>
	</table>
	</div>
<br>
    <div id="divMeisaiPageButtons">
	<table>
	<tr>
	<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" id="imgMeisai_PagePrev2" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る"
			 onclick="asPageMove_Meisai(this);" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV %>" id="imgMeisai_PagePrev" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="前ページに戻る"
			 onclick="asPageMove_Meisai(this);" />
		</td>
		<td width="140px" class="cell_right">
			<select id="selMeisai_Page" class="selNum4" onchange="asPageMove_Meisai(this);" style="vertical-align:middle;">
			<%	For xIdx = 1 To xPageMax %>
				<option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, xPage) %>><% = xIdx %></option>
			<%	Next %>
			</select>
			/<% = xPageMax %>ページ
		</td>
		<td width="60px" class="cell_left">
			（<% = apMeisaiListCnt %>件）
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" id="imgMeisai_PageNext" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む"
			 onclick="asPageMove_Meisai(this);" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" id="imgMeisai_PageNext2" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む"
			 onclick="asPageMove_Meisai(this);" />
		</td>
		<td width="250px" class="cell_right">
			表示件数
			<select id="selMeisai_MaxCount" class="selNum3" onchange="asRedisplay_MeisaiSearch(0,0,this.value);">
			<% For xIdx = 0 To UBound(aparrMaxCount) %>
				<option value="<%= aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(xintMaxCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
			<% Next %>
			</select>
			件
		</td>
	</tr>
	</table>
	<input type="hidden" id="hidMeisai_RcdNumber" name="hidMeisai_RcdNumber" value = "<%=xlngRcdNum %>" >
	<input type="hidden" id="hidMeisai_MaxCount" name="hidMeisai_MaxCount" value = "<%=xintMaxCount %>" >	
	<input type="hidden" id="hidMeisai_PageMax" name="hidMeisai_PageMax" value = "<%=xPageMax %>">
	</div>


<%
End Sub

Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai() 
'*  機能概要    : 明細表示画面のHTMLを出力する
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'************************************************************************
    Dim xIdx
    Dim xColCnt         '列幅
    Dim xColumnCD       '項目CD（改ヘッダー条件）
    Dim xStartDayLbl    '開始日（表示用）
    Dim xEndDayLbl      '終了日（表示用）
    Dim xOBTenpoLbl     '発注分類制御_店舗.OB制御区分（表示用）
    
    '初期化
    xColumnCD = 0
%>

<!-- 明細部作成 -->
<div id="divMeisai_Meisai" style="height:auto;"> 
<table class="tbl_radius tbl_shadow tbl_border" style="width:1100px;" name = "table_Main">
    <colgroup>
        <col width="100px">
	    <col width="200px">
	    <col width="120px">
	    <col width="120px">
	    <col width="50px">
	    <col width="50px">
	    <%If apintHBDispFlg_Shiiresaki = 1 AND apintHBDispFlg_Bumon = 1 Then %>
	        <col width="110px">
	        <col width="100px">
	        <%xColCnt = 2 %>
	    <%ElseIf apintHBDispFlg_Shiiresaki = 1 OR apintHBDispFlg_Bumon = 1 Then %>
	        <col width="210px">
	        <%xColCnt = 1 %>
	    <%End If %>
	    <%If xintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI Then %>
	        <col width="250px">
	    <%Else %>
	        <col width="125px">
	        <col width="125px">
	    <%End If %>
    </colgroup>

    <tr>
        <td rowspan = "2" class="cell_header cell_field_orange cell_whitecharacter cell_center">発注分類コード</td>
        <td rowspan = "2" class="cell_header cell_field_orange cell_whitecharacter cell_center">発注分類名称</td>
        <td colspan = "2" class="cell_header cell_field_orange cell_whitecharacter cell_center">使用期間</td>
        <td colspan = "2" class="cell_header cell_field_orange cell_whitecharacter cell_center">使用業務区分</td>
        <%If apintHBDispFlg_Shiiresaki = 1 OR apintHBDispFlg_Bumon = 1 Then %>
            <td colspan = "<%=xColCnt %>" class="cell_header cell_field_orange cell_whitecharacter cell_center">表示制御設定</td>
        <%End If %>
        <td colspan = "2" class="cell_header cell_field_orange cell_whitecharacter cell_center">オーダーブックメンテナンス権限設定</td>
    </tr>
    <tr>
        <td class="cell_header cell_field_orange cell_whitecharacter cell_center">開始日</td>
        <td class="cell_header cell_field_orange cell_whitecharacter cell_center">終了日</td>
        <td class="cell_header cell_field_orange cell_whitecharacter cell_center">発注</td>
        <td class="cell_header cell_field_orange cell_whitecharacter cell_center">在庫</td>
        <%If apintHBDispFlg_Shiiresaki = 1 Then %>
            <td class="cell_header cell_field_orange cell_whitecharacter cell_center">仕入先別設定</td>
        <%End If %>
        <%If apintHBDispFlg_Bumon = 1 Then %>
            <td class="cell_header cell_field_orange cell_whitecharacter cell_center">部門別設定</td>
        <%End If %>
        <%If xintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI Then %>
            <td class="cell_header cell_field_orange cell_whitecharacter cell_center">仕入先設定</td>
        <%Else %>
            <td class="cell_header cell_field_orange cell_whitecharacter cell_center">仕入先設定</td>
            <td class="cell_header cell_field_orange cell_whitecharacter cell_center">店舗設定</td>
        <%End If %>
    </tr>
    <%For xIdx = 0 To UBound(aparrMeisaiData,2)
        If xColumnCD <> CInt(aparrMeisaiData(P_CON_COL_XCOLUMN_CD,xIdx)) Then 
        'サブヘッダーの表示
    %>
            <tr>
                <td colspan = "10" class="sub_cell_header cell_SubHeader"><%=aparrMeisaiData(P_CON_COL_XCOLUMN_NM,xIdx) %></td>
            </tr>
<%          '比較用変数のセット
            xColumnCD = CInt(aparrMeisaiData(P_CON_COL_XCOLUMN_CD,xIdx))
        End If
        
        '◆使用開始日・終了日表示設定
        '--使用開始日
        If aparrMeisaiData(P_CON_COL_START_DAY,xIdx) = "0000/00/00" Then
            xStartDayLbl = ""
        Else
            xStartDayLbl = Left(aparrMeisaiData(P_CON_COL_START_DAY,xIdx),4) & "年" & Mid(aparrMeisaiData(P_CON_COL_START_DAY,xIdx),6,2) & "月" & Right(aparrMeisaiData(P_CON_COL_START_DAY,xIdx),2) & "日"
        End If
        '--使用終了日
        If aparrMeisaiData(P_CON_COL_END_DAY,xIdx) = "9999/99/99" Then
            xEndDayLbl = ""
        Else
            xEndDayLbl = Left(aparrMeisaiData(P_CON_COL_END_DAY,xIdx),4) & "年" & Mid(aparrMeisaiData(P_CON_COL_END_DAY,xIdx),6,2) & "月" & Right(aparrMeisaiData(P_CON_COL_END_DAY,xIdx),2) & "日"
        End If
        
        '◆オーダーブックメンテナンス権限設定（店舗設定）のラベル取得
        Select Case cfTryCInt(aparrMeisaiData(P_CON_COL_HBCTRL_TENPO_OB,xIdx),P_CON_OB_TENPO_ADD_DELETE)
        Case P_CON_OB_TENPO_ADD_DELETE
            xOBTenpoLbl = "追加・削除可"
        Case P_CON_OB_TENPO_DELETE_ONLY
            xOBTenpoLbl = "削除のみ可"
        Case P_CON_OB_TENPO_UNAVAILABLE
            xOBTenpoLbl = "全て不可"
        End Select
%>
    <!--明細-->
    <tr>
        <!--発注分類コード-->
        <td class = "cell_field cell_right">
            <a  href="javascript:asOpenPopupTourokuLayer(<%=CInt(aparrMeisaiData(P_CON_COL_HACCHUBUNRUI_CD,xIdx))%>,<%=CInt(aparrMeisaiData(P_CON_COL_XCOLUMN_CD,xIdx))%>);">
            <%=CInt(aparrMeisaiData(P_CON_COL_HACCHUBUNRUI_CD,xIdx)) %>
            </a>
        </td>
        <!--発注分類名称-->
        <td class = "cell_field cell_left">
            <a  href="javascript:asOpenPopupTourokuLayer(<%=CInt(aparrMeisaiData(P_CON_COL_HACCHUBUNRUI_CD,xIdx))%>,<%=CInt(aparrMeisaiData(P_CON_COL_XCOLUMN_CD,xIdx))%>);">
            <%=(aparrMeisaiData(P_CON_COL_HACCHUBUNRUI_NM,xIdx)) %>
            </a>
        </td>
        <!--使用開始日-->
        <td class = "cell_field cell_center">
            <%=xStartDayLbl %>
        </td>
        <!--使用終了日-->
        <td class = "cell_field cell_center">
            <%=xEndDayLbl %>
        </td>
        <!--仕様業務区分・発注-->
        <%If CInt(aparrMeisaiData(P_CON_COL_USE_KUBUN,xIdx)) = P_CON_GYOMU_ZAIKO_HACCHU _
            Or CInt(aparrMeisaiData(P_CON_COL_USE_KUBUN,xIdx)) = P_CON_GYOMU_HACCHU_ONLY Then%>
            <td class = "cell_field cell_center">
                ○
            </td>
        <%Else %>
            <td class = "cell_field cell_center">
            </td>
        <%End If%>   
        <!--仕様業務区分・在庫-->
        <%If CInt(aparrMeisaiData(P_CON_COL_USE_KUBUN,xIdx)) = P_CON_GYOMU_ZAIKO_HACCHU _
            Or CInt(aparrMeisaiData(P_CON_COL_USE_KUBUN,xIdx)) = P_CON_GYOMU_ZAIKO_ONLY Then%>
            <td class = "cell_field cell_center">
                ○
            </td>
        <%Else %>
            <td class = "cell_field cell_center">
            </td>
        <%End If%>
        <%If apintHBDispFlg_Shiiresaki = 1 Then %>
            <!--表示制御設定・仕入先別-->
            <td class = "cell_field cell_center">
                <%=cfIIf(CInt(aparrMeisaiData(P_CON_COL_HBSELECT_FLG,xIdx)) = 1,"有","") %>
            </td>
        <%End If %>
        <%If apintHBDispFlg_Bumon = 1 Then %>
            <!--表示制御設定・部門別-->
            <td class = "cell_field cell_center">
                <%=cfIIf(CInt(aparrMeisaiData(P_CON_COL_BUMON_HBSELECT_FLG,xIdx)) = 1,"有","") %>
            </td>
        <%End If %>
        <!--OBメンテナンス権限設定・仕入先-->
        <td class = "cell_field cell_center">
            <%=cfIIf(CInt(aparrMeisaiData(P_CON_COL_HBCTRL_SHIIRE_FLG,xIdx)) = 1,"有","") %>
        </td>
        <%If xintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO Then %>
            <!--OBメンテナンス権限設定・店舗-->
            <td class = "cell_field cell_center">
                <%=xOBTenpoLbl %>
            </td>    
        <%End If %>
    </tr>
    
    <%Next %>
</table>
<!--登録レイヤー表示用hidden項目（更新・削除時）-->
<input type="hidden" id="hidHacchuBunruiTanni"     name="hidHacchuBunruiTanni"     value="<%= xintHacchuBunruiTanni %>">
</div>

<%End Sub %>