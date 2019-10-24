<%@ Language=VBScript %>
<% Option Explicit %>
<%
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
<!--#INCLUDE FILE="../tmf410/default_html.asp"-->
<!--#INCLUDE FILE="../tmf410/default_vbs.asp"-->
<!--#INCLUDE FILE="../tmf410/touroku_layer_js.asp"-->
<%
'************************************************************************
'*  ファイル名  : touroku_layer_ajax.asp
'*  機能概要    : 登録レイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
	'■定数宣言
	'削除モード時・削除対象テーブル区分値
	Const P_CON_TABLE_HACCHUBUNRUI                     = 1     'M_発注分類 or M_業態発注分類
	Const P_CON_TABLE_HACCHUBUNRUI_SELECT              = 2     'M_発注分類選択
	Const P_CON_TABLE_BUMONHACCHUBUNRUI_SELECT         = 3     'M_部門発注分類選択
	Const P_CON_TABLE_HACCHUBUNRUI_CONTOROL_SHIIRE     = 4     'M_発注分類制御_仕入先
	Const P_CON_TABLE_HACCHUBUNRUI_CONTOROL_TENPO      = 5     'M_発注分類制御_店舗
	Const P_CON_TABLE_ORDERBOOK                        = 6     'M_ｵｰﾀﾞﾌﾞｯｸ or M_業態ｵｰﾀﾞﾌﾞｯｸ
	
	'【削除条件の配列Index】
	Dim P_CON_COL_KIGYO_CD              '企業CD
	Dim P_CON_COL_TENPO_CD              '店舗CD
	Dim P_CON_COL_XCOLUMN_CD            '項目CD（仕入先CD or 部門CD)
	Dim P_CON_COL_HACCHUBUNRUI_CD       '発注分類CD
	Dim P_CON_COL_GYOMU_TENPO_FLG       '業店判断ﾌﾗｸﾞ
	Dim P_CON_COL_DEFAULT_FLG           '規定値ﾌﾗｸﾞ
	Dim P_CON_COL_KEY_KUBUN             'Key区分
	Dim P_CON_COL_KEY_CODE              'KeyCD
	'Dim P_CON_COL_OBCTRL_KUBUN          'OB制御区分
	'Dim P_CON_COL_OBMAINTENANCE_KUBUN   'OBﾒﾝﾃ区分
	
	'【更新画面表示用データ格納配列Index】
	Dim P_CON_COL_DISP_XCOLUMN_NM           '項目名称（業態名称 or 店舗名称）
	Dim P_CON_COL_DISP_HACCHUBUNRUI_NM      '発注分類名称
	Dim P_CON_COL_DISP_START_DAY            '使用開始日
	Dim P_CON_COL_DISP_END_DAY              '使用終了日
	Dim P_CON_COL_DISP_USE_KUBUN            '使用区分
	Dim P_CON_COL_DISP_HBSELECT_FLG         'M_発注分類選択のデータの有無
	Dim P_CON_COL_DISP_BUMON_HBSELECT_FLG   'M_部門発注分類選択のデータの有無
	Dim P_CON_COL_DISP_HBCTRL_SHIIRE_FLG    'M_発注分類制御_仕入先のデータの有無
	Dim P_CON_COL_DISP_HBCTRL_TENPO_OB      'M_発注分類制御_店舗・オーダーブック制御区分         
	
	'■変数宣言
	Dim apstrSessionID          'セッションID
	Dim apintShoriMode          '処理モード
	Dim xintTouroku				'登録処理結果
	Dim xstrSystemdate          'システム日付
    Dim apstrInitialTime        '初期表示時刻（ワーク登録用）
	
	Dim xintHacchuBunruiTanni		'発注分類設定単位
	Dim xintGyotaiCD                '業態CD
	Dim xintTenpoIdx                '店舗インデックス
	Dim xintxColumnCD               '項目コード（更新時・業態コード or 店舗コード）
	Dim xintHacchuBunruiCD  		'発注分類コード
	Dim xstrHacchuBunruiNm			'発注分類名称
	Dim xstrStartDay			    '使用期間・開始日
	Dim xstrEndDay  			    '使用期間・終了日
	Dim xintGyomuKbn_Hacchu         '仕様業務区分・発注
	Dim xintGyomuKbn_Zaiko          '仕様業務区分・在庫
	Dim xintOBTenpoSettei           'オーダーブック制御・店舗
	
	Dim apintHBDispFlg_Shiiresaki   '発注分類表示制御使用フラグ_仕入先【0:使用しない 1:使用する】
	Dim apintHBDispFlg_Bumon        '発注分類表示制御使用フラグ_部門  【0:使用しない 1:使用する】
	Dim apintOBMaintainFlg          'オーダーブックメンテナンス権限設定
	
	Dim aparrDataTbl()              '更新画面表示用データ格納配列
	Dim apOBExistFlg                'オーダーブック存在ﾌﾗｸﾞ
	
	Dim objBASP
	Dim xSql
	Dim xParameterList
	Dim xTemp()
	Dim xIdx
	
	'SESSIONIDの取得
	apstrSessionID = Session.SessionID
	'システム日付,初期表示時刻の取得
	xstrSystemdate = cfSetDatetime()
	
	
	'POSTされた値を取得
	'JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
On Error Resume Next
	Set objBASP = Server.CreateObject("BASP21")
	apstrLogName     = cfRequestToCStr("strLogName")
	apstrKitenday    = cfRequestToCStr("strKitenDay")
	apintFcMode      = cfRequestToCInt("intFcMode", 0)
	apintShoriMode   = cfRequestToCInt("intShoriMode", P_CON_TOUROKU_LAYER_OPEN_MODE_SHINKI)
	
	Select Case apintShoriMode
	Case P_CON_TOUROKU_LAYER_OPEN_MODE_SHINKI
	    apstrInitialTime = xstrSystemdate
	    xintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI
	Case P_CON_TOUROKU_LAYER_OPEN_MODE_KOUSHIN
	    apstrInitialTime = xstrSystemdate
	    xintHacchuBunruiTanni   = cfRequestToCInt("intHacchuBunruiTanni", 0)
	    xintHacchuBunruiCD      = cfRequestToCInt("intHacchuBunruiCD", 0)
	    xintxColumnCD           = cfRequestToCInt("intColumnCD", 0)
	Case P_CON_TOUROKU_LAYER_INSERT_MODE
	    apstrInitialTime        = cfRequestToCStr("strInitialTime")
	    '※本部ログイン時
    	If apstrwkComType = CON_HONBU Then
	    	xintHacchuBunruiTanni   = cfRequestToCInt("intHBTanni_Shinki", 0)
	    Else
	    	xintHacchuBunruiTanni   = P_CON_HB_TANNI_TENPO
	    End If
	    xintGyotaiCD            = cfRequestToCInt("intGyotai_Shinki", 0)
	    xintTenpoIdx            = cfRequestToCInt("intTenpo_Shinki", 0)
	    xintHacchuBunruiCD      = cfRequestToCInt("intHacchuBunruiCD", 0)
	    xstrHacchuBunruiNm      = cfRequestToCStrWithBASP("strHacchuBunruiNM", objBASP)
	    xstrStartDay            = cfRequestToCStr("strStartDay")
	    xstrEndDay              = cfRequestToCStr("strEndDay")
	    xintGyomuKbn_Hacchu     = cfRequestToCInt("chkGyomuKbn_Hacchu", 0)
	    xintGyomuKbn_Zaiko      = cfRequestToCInt("chkGyomuKbn_Zaiko", 0)
	    xintOBTenpoSettei       = cfRequestToCInt("intOBTenpoSettei", 0)
	Case Else
	    apstrInitialTime        = cfRequestToCStr("strInitialTime")
	    xintHacchuBunruiTanni   = cfRequestToCInt("intHBTanni_Koushin", 0)
	    xintxColumnCD           = cfRequestToCInt("intColumnCD_Koushin", 0)
	    xintHacchuBunruiCD      = cfRequestToCInt("intHacchuBunruiCD", 0)
	    xstrHacchuBunruiNm      = cfRequestToCStrWithBASP("strHacchuBunruiNM", objBASP)
	    xstrStartDay            = cfRequestToCStr("strStartDay")
	    xstrEndDay              = cfRequestToCStr("strEndDay")
	    xintGyomuKbn_Hacchu     = cfRequestToCInt("chkGyomuKbn_Hacchu", 0)
	    xintGyomuKbn_Zaiko      = cfRequestToCInt("chkGyomuKbn_Zaiko", 0)
	    xintOBTenpoSettei       = cfRequestToCInt("intOBTenpoSettei", 0)
	End Select
	
	
	
	Set objBASP = Nothing
On Error GoTo 0
	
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
	Call asTouroku_layer_ajaxMain()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	If xintTouroku = P_CON_LAYER_PROC_DISPLAY Then
	    Call asCreateHtml_Touroku_layer()
	Else
	    Call asCreateHtml_AfterProc_Touroku(xintTouroku) 
	End If
	
	
	Call asCreateJavascript_TourokuLayer
	
Sub asTouroku_layer_ajaxMain()
'************************************************************************
'*  関数名      : Sub asTouroku_layer_ajaxMain() 
'*  機能概要    : 登録画面メイン処理
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'************************************************************************
	
	'◆レイヤー表示時の処理◆
	If apintShoriMode = P_CON_TOUROKU_LAYER_OPEN_MODE_SHINKI Or apintShoriMode = P_CON_TOUROKU_LAYER_OPEN_MODE_KOUSHIN Then
	    '業態リストの存在チェック
	    If Not cfIsExistGyotaiList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		    xintTouroku = P_CON_LAYER_PROC_ERROR
		    Exit Sub
	    End If
    	
	    '店舗リストの存在チェック
	    If Not cfIsExistTenpoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		    xintTouroku = P_CON_LAYER_PROC_ERROR
		    Exit Sub
	    End If
	    
	    '発注分類表示制御使用フラグの取得
	    If Not afGetHBDispCtrlFlg(apintHBDispFlg_Shiiresaki,apintHBDispFlg_Bumon) Then
            xintTouroku = P_CON_LAYER_PROC_ERROR
            Exit Sub
        End If
        
        If apintHBDispFlg_Bumon = 1 Then
            '部門存在チェック
            If Not afIsExistBumon(apintHBDispFlg_Bumon) Then
                xintTouroku = P_CON_LAYER_PROC_ERROR
                Exit Sub
            End If
        End If
        
        '企業仕入先マスタのデータチェック（OBメンテ区分："特定分類のみ可"のデータ）
        If Not afCheckOBMaintenance() Then
            xintTouroku = P_CON_LAYER_PROC_ERROR
            Exit Sub
        End If    
        
        '--更新画面表示時
        If apintShoriMode = P_CON_TOUROKU_LAYER_OPEN_MODE_KOUSHIN Then
            '発注分類マスタデータ取得
            If Not afGetHacchuBunruiData() Then
                Exit Sub
            End If
            'オーダーブック存在ﾌﾗｸﾞの取得
            If Not afIsExistOrderBook() Then
                xintTouroku = P_CON_LAYER_PROC_ERROR
                Exit Sub
            End If
        End If    
	    
	    xintTouroku = P_CON_LAYER_PROC_DISPLAY
	    Exit Sub
	    
	End If
	
	'◆新規登録時の処理◆
	If apintShoriMode = P_CON_TOUROKU_LAYER_INSERT_MODE Then
	    '登録前チェック
	    If Not afCheckTouroku() then
	        Exit Sub
	    End If
	    
	    '▼▼トランザクションの開始▼▼
        objConn.begintrans
	    
	    'M_発注分類 OR M_業態発注分類の登録
	    If Not afInsert_HacchuBunrui() Then
	        objConn.rollbacktrans	'ロールバック
	        xintTouroku = P_CON_LAYER_PROC_ERROR
	        Exit Sub
	    ENd If
	    
	    'M_発注分類選択の登録
	    If Not afInsert_SetteiLayerTable(P_CON_SETTEI_LAYER_DISP_SHIIRE) Then
	        objConn.rollbacktrans	'ロールバック
	        xintTouroku = P_CON_LAYER_PROC_ERROR
	        Exit Sub
	    ENd If
	    
	    'M_部門発注分類選択の登録
	    If Not afInsert_SetteiLayerTable(P_CON_SETTEI_LAYER_DISP_BUMON) Then
	        objConn.rollbacktrans	'ロールバック
	        xintTouroku = P_CON_LAYER_PROC_ERROR
	        Exit Sub
	    ENd If
	    
	    'M_発注分類制御_仕入先の登録
	    If Not afInsert_SetteiLayerTable(P_CON_SETTEI_LAYER_OBCTRL_SHIIRE) Then
	        objConn.rollbacktrans	'ロールバック
	        xintTouroku = P_CON_LAYER_PROC_ERROR
	        Exit Sub
	    ENd If
	    
	    If xintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO Then
	        'M_発注分類制御_店舗の登録
	        '※本部ログイン時
    		If apstrwkComType = CON_HONBU Then
		        '--「追加・削除可」でない場合のみ登録
		        If xintOBTenpoSettei <> P_CON_OB_TENPO_ADD_DELETE Then
		            If Not afInsert_HBCtrl_Tenpo() Then
		                objConn.rollbacktrans	'ロールバック
		                xintTouroku = P_CON_LAYER_PROC_ERROR
		                Exit Sub
		            End If
		        End If
		    '※店舗ログイン時
'     		Else
'     			If Not afInsert_HBCtrl_Tenpo() Then
'		            objConn.rollbacktrans	'ロールバック
'		            xintTouroku = P_CON_LAYER_PROC_ERROR
'		            Exit Sub
'		        End If
		    End If
	    End If
	    
	    
	    objConn.committrans
	    '▲▲コミット▲▲
	    
	    xintTouroku = P_CON_LAYER_PROC_TOUROKU
	End If
	
	'◆更新時の処理◆
	If apintShoriMode = P_CON_TOUROKU_LAYER_UPDATE_MODE Then
	    '登録前チェック
	    If Not afCheckTouroku() then
	        Exit Sub
	    End If
	    
	    '▼▼トランザクションの開始▼▼
        objConn.begintrans
	    
	    'M_発注分類 OR M_業態発注分類の更新
	    If Not afUpdate_HacchuBunrui() Then
	        objConn.rollbacktrans	'ロールバック
	        xintTouroku = P_CON_LAYER_PROC_ERROR
	        Exit Sub
	    ENd If
	    
	    'M_発注分類選択の登録
	    If Not afInsert_SetteiLayerTable(P_CON_SETTEI_LAYER_DISP_SHIIRE) Then
	        objConn.rollbacktrans	'ロールバック
	        xintTouroku = P_CON_LAYER_PROC_ERROR
	        Exit Sub
	    ENd If
	    
	    'M_部門発注分類選択の登録
	    If Not afInsert_SetteiLayerTable(P_CON_SETTEI_LAYER_DISP_BUMON) Then
	        objConn.rollbacktrans	'ロールバック
	        xintTouroku = P_CON_LAYER_PROC_ERROR
	        Exit Sub
	    ENd If
	    
	    'M_発注分類制御_仕入先の登録
	    If Not afInsert_SetteiLayerTable(P_CON_SETTEI_LAYER_OBCTRL_SHIIRE) Then
	        objConn.rollbacktrans	'ロールバック
	        xintTouroku = P_CON_LAYER_PROC_ERROR
	        Exit Sub
	    ENd If
	    
	    If xintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO Then
	        '※本部ログイン時
    		If apstrwkComType = CON_HONBU Then
		        'M_発注分類制御_店舗の登録
		        '--M_発注分類制御_店舗の削除
		        If Not afDelete_TableData(P_CON_TABLE_HACCHUBUNRUI_CONTOROL_TENPO) Then
		            objConn.rollbacktrans	'ロールバック
		            xintTouroku = P_CON_LAYER_PROC_ERROR
		            Exit Sub
		        ENd If
		        '--「追加・削除可」でない場合のみ登録
		        If xintOBTenpoSettei <> P_CON_OB_TENPO_ADD_DELETE Then
		            If Not afInsert_HBCtrl_Tenpo() Then
		                objConn.rollbacktrans	'ロールバック
		                xintTouroku = P_CON_LAYER_PROC_ERROR
		                Exit Sub
		            ENd If
		        End If
		    End If
	    End If
	    
	    
	    objConn.committrans
	    '▲▲コミット▲▲
	    
	    xintTouroku = P_CON_LAYER_PROC_TOUROKU
	
	End If
	    
	    '◆削除時の処理◆
	If apintShoriMode = P_CON_TOUROKU_LAYER_DELETE_MODE Then
	    'オーダーブック削除確認
	    
	    '登録前チェック
	    If Not afCheckTouroku() then
	        Exit Sub
	    End If
	    
	    '▼▼トランザクションの開始▼▼
        objConn.begintrans
	    
	    'M_発注分類 OR M_業態発注分類の削除
	    If Not afDelete_TableData(P_CON_TABLE_HACCHUBUNRUI) Then
	        objConn.rollbacktrans	'ロールバック
	        xintTouroku = P_CON_LAYER_PROC_ERROR
	        Exit Sub
	    ENd If
	    
	    'M_発注分類選択の削除
	    If Not afDelete_TableData(P_CON_TABLE_HACCHUBUNRUI_SELECT) Then
	        objConn.rollbacktrans	'ロールバック
	        xintTouroku = P_CON_LAYER_PROC_ERROR
	        Exit Sub
	    ENd If
	    
	    'M_部門発注分類選択の削除
	    If Not afDelete_TableData(P_CON_TABLE_BUMONHACCHUBUNRUI_SELECT) Then
	        objConn.rollbacktrans	'ロールバック
	        xintTouroku = P_CON_LAYER_PROC_ERROR
	        Exit Sub
	    ENd If
	    
	    
	    'M_発注分類制御_仕入先の削除
	    If Not afDelete_TableData(P_CON_TABLE_HACCHUBUNRUI_CONTOROL_SHIIRE) Then
	        objConn.rollbacktrans	'ロールバック
	        xintTouroku = P_CON_LAYER_PROC_ERROR
	        Exit Sub
	    ENd If
	    
	    'M_発注分類制御_店舗の削除
	    If Not afDelete_TableData(P_CON_TABLE_HACCHUBUNRUI_CONTOROL_TENPO) Then
	        objConn.rollbacktrans	'ロールバック
	        xintTouroku = P_CON_LAYER_PROC_ERROR
	        Exit Sub
	    ENd If
	    
	    'オーダーブックの削除
	    If Not afDelete_TableData(P_CON_TABLE_ORDERBOOK) Then
	        objConn.rollbacktrans	'ロールバック
	        xintTouroku = P_CON_LAYER_PROC_ERROR
	        Exit Sub
	    ENd If
	    
	    objConn.committrans
	    '▲▲コミット▲▲
	    
	    xintTouroku = P_CON_LAYER_PROC_TOUROKU
	End If
	
End Sub

Function afCheckOBMaintenance()
'************************************************************************
'*  関数名      : Function afCheckOBMaintenance() 
'*  機能概要    : M_企業仕入先のOBメンテ区分のチェック
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'************************************************************************
    Dim xSql
    Dim xParameterlist
    Dim xTempCnt
    Dim xTempTbl()
    
    afCheckOBMaintenance = False
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT "
    xSql = xSql & " M_企業仕入先.企業CD "
    xSql = xSql & " FROM M_企業仕入先 " 
    xSql = xSql & " WHERE "
    xSql = xSql & " 企業CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
    xSql = xSql & " AND "
    xSql = xSql & " OBﾒﾝﾃ区分 = " & P_CON_OBMAINTENANCE_LIMITED    
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afCheckOBMaintenance(touroku_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        Set xParameterList = Nothing
	    Exit Function    
	Case SQL_DATA_NONE
		apintOBMaintainFlg = 0
	Case Else
		'SQL_SUCCESS
		apintOBMaintainFlg = 1
	End Select
    
    Set xParameterList = Nothing
    
    afCheckOBMaintenance = True
    
End Function

Function afGetHacchuBunruiData()
'************************************************************************
'*  関数名      : Function afGetHacchuBunruiData() 
'*  機能概要    : 発注分類マスタデータ取得
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'************************************************************************
    Dim xTable      'テーブル名
    Dim xColumn     'カラム名
    Dim xJoin       'JOINするテーブル名
    Dim xName       'JOINしたテーブルから取得する値のカラム名
    
    Dim xIndex
    
    Dim xSql
    Dim xParameterlist
    Dim xTempCnt

    
    afGetHacchuBunruiData = False
    
    If xintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI Then
        xTable  = "M_業態発注分類"
        xColumn = "業態CD"
        xJoin   = "M_業態"
        xName   = "業態名称"
    Else
        xTable  = "M_発注分類"
        xColumn = "店舗CD"
        xJoin   = "M_店舗"
        xName   = "店舗名称"
    End If
    
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT "
    xSql = xSql & xJoin & "." & xName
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
    
    xSql = xSql & " LEFT JOIN " & xJoin
    xSql = xSql & " ON " & xTable & ".企業CD = " & xJoin & ".企業CD"
    xSql = xSql & " AND " & xTable & "." & xColumn & " = " & xJoin & "." & xColumn
    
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
        '--*業態発注分類の場合（選択した業態に属する店舗のデータを検索）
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
        '--*業態発注分類の場合（選択した業態に属する店舗のデータを検索）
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
    '--M_企業仕入先のOBﾒﾝﾃ区分が「特定分類のみ可(=2)」のデータで絞り込み
    xSql = xSql & " AND EXISTS ("
        xSql = xSql & " SELECT  * "
        xSql = xSql & " FROM "
        xSql = xSql & " M_企業仕入先 "
        xSql = xSql & " WHERE M_企業仕入先.企業CD = M_発注分類制御_仕入先.企業CD "
        xSql = xSql & " AND M_企業仕入先.仕入先CD = M_発注分類制御_仕入先.仕入先CD "
        xSql = xSql & " AND M_企業仕入先.OBﾒﾝﾃ区分 = " & P_CON_OBMAINTENANCE_LIMITED & " ) "
    'If apintHBDispFlg_Shiiresaki = 1 Then
        '--M_発注分類選択に存在するデータで絞り込み
        'xSql = xSql & " AND EXISTS ("
        'xSql = xSql & " SELECT  * "
        'xSql = xSql & " FROM "
        'xSql = xSql & " M_発注分類選択 "
        'If xintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI Then
        '--*業態発注分類の場合
        '    xSql = xSql & " INNER JOIN "
        '    xSql = xSql & " M_店舗 "
        '    xSql = xSql & " ON "
        '    xSql = xSql & " M_発注分類選択.企業CD = M_店舗.企業CD  "
        '    xSql = xSql & " AND "
        '    xSql = xSql & " M_発注分類選択.店舗CD = M_店舗.店舗CD  "
        'End If
        'xSql = xSql & " WHERE "
        'xSql = xSql & " M_発注分類選択.企業CD = M_発注分類制御_仕入先.企業CD  "
        'xSql = xSql & " AND "
        'xSql = xSql & " M_発注分類選択.仕入先CD = M_発注分類制御_仕入先.仕入先CD "
        'If xintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO Then
        '--*店舗発注分類の場合
        '    xSql = xSql & " AND "
        '    xSql = xSql & "M_発注分類選択.店舗CD = M_発注分類制御_仕入先.KeyCD "
        'ELSE
        '--*業態発注分類の場合
        '    xSql = xSql & " AND "
        '    xSql = xSql & "M_店舗.業態CD = M_発注分類制御_仕入先.KeyCD " 
        'End If
        'xSql = xSql & " AND "
        'xSql = xSql & "M_発注分類選択.発注分類CD = M_発注分類制御_仕入先.発注分類CD "
        'xSql = xSql & " AND "
        'xSql = xSql & "M_発注分類選択.業店判断ﾌﾗｸﾞ = M_発注分類制御_仕入先.Key区分 ) " 
    'End If    
        
    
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
    xSql = xSql & " AND "
    xSql = xSql & xTable & "." &  xColumn & " = ? "
        Call xParameterList.AddNumeric(xintxColumnCD,4,0)	'項目CD…Numeric(4,0)
    xSql = xSql & " AND "
    xSql = xSql & xTable & ".発注分類CD = ? "
        Call xParameterList.AddNumeric(xintHacchuBunruiCD,4,0)	'発注分類CD…Numeric(4,0)
    
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, aparrDataTbl, "afGetHacchuBunruiData(touroku_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        Set xParameterList = Nothing
	    xintTouroku = P_CON_LAYER_PROC_ERROR
	    Exit Function  
	Case SQL_DATA_NONE
	    Set xParameterList = Nothing
		xintTouroku = P_CON_LAYER_PROC_DELETED
		Exit Function  
	Case Else
		'SQL_SUCCESS
		
		'--Indexの設定
		P_CON_COL_DISP_XCOLUMN_NM       = 0
		P_CON_COL_DISP_HACCHUBUNRUI_NM  = 1
		P_CON_COL_DISP_START_DAY        = 2
		P_CON_COL_DISP_END_DAY          = 3
		P_CON_COL_DISP_USE_KUBUN        = 4
		
		xIndex = 5
		
		'▼発注分類表示制御使用フラグ_仕入先 = 1のとき
        If apintHBDispFlg_Shiiresaki = 1 Then
            '--M_発注分類選択のデータの有無
            P_CON_COL_DISP_HBSELECT_FLG = xIndex
            xIndex = xIndex + 1
        End If
            
        '▼発注分類表示制御使用フラグ_部門 = 1のとき
        If apintHBDispFlg_Bumon = 1 Then
            '--M_部門発注分類選択のデータの有無
            P_CON_COL_DISP_BUMON_HBSELECT_FLG = xIndex
            xIndex = xIndex + 1
        End If
        
        '--M_発注分類制御_仕入先のデータの有無  
        P_CON_COL_DISP_HBCTRL_SHIIRE_FLG = xIndex
        xIndex = xIndex + 1
        
        '▼発注分類設定単位 = 店舗の場合
        If xintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO Then
            '--M_発注分類制御_店舗のOB制御区分
            P_CON_COL_DISP_HBCTRL_TENPO_OB = xIndex
        End If
		
	End Select    
    
    Set xParameterList = Nothing
    
    afGetHacchuBunruiData = True

End Function

Function afIsExistOrderBook()
'********************************************************************************************
'*  関数名      : Function afIsExistOrderBook
'*  機能概要    : オーダーブックの存在チェック
'*  引数        :  
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴　  : Rev 13.10.4 新規作成 by 森川
'********************************************************************************************
    Dim xTable
    Dim xColumn
    
    Dim xSql
    Dim xParameterlist
    
    
    afIsExistOrderBook = False
    
    If xintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI Then
        xTable = "M_業態ｵｰﾀﾞﾌﾞｯｸ"
        xColumn = "業態CD"
    Else
        xTable = "M_ｵｰﾀﾞﾌﾞｯｸ"
        xColumn = "店舗CD"
    End If
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT "
    xSql = xSql & xTable & ".企業CD"
    xSql = xSql & " FROM "
    xSql = xSql & xTable 
    xSql = xSql & " WHERE "
    xSql = xSql & xTable & ".企業CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)         
    xSql = xSql & " AND "
    xSql = xSql & xTable & "." & xColumn & " = ? "
        Call xParameterList.AddNumeric(xintxColumnCD,4,0)	    '項目CD…Numeric(4,0)
    xSql = xSql & " AND "
    xSql = xSql & xTable & ".発注分類CD = ? "
        Call xParameterList.AddNumeric(xintHacchuBunruiCD,4,0)	'発注分類CD…Numeric(4,0) 
        
    Select Case cfIsExistData_Param(xSql,xParameterList,"afIsExistOrderBook(touroku_layer_ajax.asp)",apstrLogName,apblnConst_DebugMode)
    Case SQL_NG
        Set xParameterList = Nothing
	    Exit Function    
	Case SQL_DATA_NONE
		apOBExistFlg      = 0
	Case Else
		'SQL_SUCCESS
		apOBExistFlg      = 1
	End Select
	
	Set xParameterList = Nothing
    
    afIsExistOrderBook = True
    
End Function

Function afCheckTouroku()
'************************************************************************
'*  関数名      : Function afCheckTouroku() 
'*  機能概要    : データ存在チェック
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResult
    
    Dim xTable
    Dim xGyotaiVal
    
    afCheckTouroku = False
    
    If xintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI Then
        xTable = "M_業態発注分類"
    Else
        xTable = "M_発注分類"
    End If
    
    '業態コードの指定
    If apintShoriMode = P_CON_TOUROKU_LAYER_INSERT_MODE Then
        xGyotaiVal = xintGyotaiCD
    Else
        xGyotaiVal = xintxColumnCD
    End If
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT " & xTable & ".企業CD"
    xSql = xSql & " FROM " & xTable
    '※本部ログイン時
    If apstrwkComType = CON_HONBU Then
	    If apintShoriMode = P_CON_TOUROKU_LAYER_INSERT_MODE And xintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO Then
	        xSql = xSql & " INNER JOIN("
		    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, "", "0", xintTenpoIdx, xParameterList)
	        xSql = xSql & " ) WK_選択店舗 "
	        xSql = xSql & "ON "
	        xSql = xSql & " M_発注分類.企業CD = WK_選択店舗.企業CD AND M_発注分類.店舗CD = WK_選択店舗.店舗CD "
	    End If
	End If
    xSql = xSql & " WHERE "
    xSql = xSql & xTable & ".企業CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8, 0)
    '※本部ログイン時
    If apstrwkComType = CON_HONBU Then
	    If xintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI Then
	        xSql = xSql & " AND "
	        xSql = xSql & " M_業態発注分類.業態CD = ? "
	            Call xParameterList.AddNumeric(xGyotaiVal,4,0)	    '業態CD…Numeric(4,0)
	    ElseIf apintShoriMode <> P_CON_TOUROKU_LAYER_INSERT_MODE And xintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO Then
	        xSql = xSql & " AND "
	        xSql = xSql & " M_発注分類.店舗CD = ? "
	            Call xParameterList.AddNumeric(xintxColumnCD,4,0)	    '店舗CD…Numeric(4,0)
	    End If
	'※店舗ログイン時
    Else
     	xSql = xSql & " AND "
	    xSql = xSql & " M_発注分類.店舗CD = ? "
	        Call xParameterList.AddNumeric(apintLogonTenpoCd,4,0)	    'ﾛｸﾞｵﾝ店舗CD…Numeric(4,0)
	End If
    xSql = xSql & " AND "
    xSql = xSql & xTable & ".発注分類CD = ? "
        Call xParameterList.AddNumeric(xintHacchuBunruiCD,4,0)	'発注分類CD…Numeric(4,0) 
    
    xResult = cfIsExistData_Param(xSql,xParameterList,"afCheckTouroku(touroku_layer_ajax.asp)",apstrLogName,apblnConst_DebugMode)
   
    Select Case xResult
    Case SQL_NG
        xintTouroku = P_CON_LAYER_PROC_ERROR
	    Set xParameterList = Nothing
	    Exit Function
	Case SQL_DATA_NONE
	    If apintShoriMode <> P_CON_TOUROKU_LAYER_INSERT_MODE Then
	        xintTouroku = P_CON_LAYER_PROC_DELETED
	        Set xParameterList = Nothing
	        Exit Function
	    End If
	Case SQL_SUCCESS
	    If apintShoriMode = P_CON_TOUROKU_LAYER_INSERT_MODE Then
	        xintTouroku = P_CON_LAYER_PROC_REGISTERED
	        Set xParameterList = Nothing
	        Exit Function
	    End If
	End Select
	
	Set xParameterList = Nothing   
    
    afCheckTouroku = True

End Function

Function afInsert_HacchuBunrui()
'************************************************************************
'*  関数名      : Function afInsert_HacchuBunrui() 
'*  機能概要    : 新規登録処理
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xintCnt
    
    Dim xShiyouKbn
    
    afInsert_HacchuBunrui = False
            
    
    '仕様業務区分の設定
    If xintGyomuKbn_Hacchu = 1 AND xintGyomuKbn_Zaiko = 1 Then
        xShiyouKbn = P_CON_GYOMU_ZAIKO_HACCHU
    ElseIf xintGyomuKbn_Hacchu = 1 AND xintGyomuKbn_Zaiko = 0 Then
        xShiyouKbn = P_CON_GYOMU_HACCHU_ONLY
    ElseIf xintGyomuKbn_Hacchu = 0 AND xintGyomuKbn_Zaiko = 1 Then
        xShiyouKbn = P_CON_GYOMU_ZAIKO_ONLY
    End If
    
    Set xParameterList = New ParameterList
    
    If xintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI Then
        xSql = " INSERT INTO M_業態発注分類 (" 
        xSql = xSql & " 企業CD,"
        xSql = xSql & " 業態CD," 
        xSql = xSql & " 発注分類CD,"
        xSql = xSql & " 発注分類名称,"
        If CInt(Right(xstrStartDay,2)) <> 99 Then
            xSql = xSql & " 使用開始日,"
        End If
        If CInt(Right(xstrEndDay,2)) <> 99 Then
            xSql = xSql & " 使用終了日,"
        End If
        xSql = xSql & " 使用区分,"
        xSql = xSql & " ﾕｰｻﾞID,"
        xSql = xSql & " 更新日付) "
        xSql = xSql & " VALUES ( "
        xSql = xSql & " ?," 
            Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8, 0)
        xSql = xSql & " ?,"
            Call xParameterList.AddNumeric(xintGyotaiCD,4,0)	    '業態CD…Numeric(4,0)
        xSql = xSql & " ?,"
            Call xParameterList.AddNumeric(xintHacchuBunruiCD,4,0)	'発注分類CD…Numeric(4,0)
        xSql = xSql & " ?,"
            Call xParameterList.AddVarchar(xstrHacchuBunruiNm,20)	'発注分類名称…Varchar(20)
        If CInt(Right(xstrStartDay,2)) <> 99 Then 
            xSql = xSql & " ?,"
                Call xParameterList.AddVarchar(xstrStartDay,10)	        '開始日…Varchar(10)
        End If
        If CInt(Right(xstrEndDay,2)) <> 99 Then 
            xSql = xSql & " ?,"
                Call xParameterList.AddVarchar(xstrEndDay,10)	        '終了日…Varchar(10)
        End If
        xSql = xSql & " ?,"
            Call xParameterList.AddNumeric(xShiyouKbn,1,0)	        '使用区分…Numeric(1,0)
        xSql = xSql & " ?,"
            Call xParameterList.AddVarchar(apstrLogonUserId,8)	    'ﾕｰｻﾞID…Varchar(8)
        xSql = xSql & " ?)"
            Call xParameterList.AddVarchar(xstrSystemdate,19)	    '更新日…Varchar(19)
    
    Else
        xSql = " INSERT INTO M_発注分類 (" 
        xSql = xSql & " 企業CD,"
        xSql = xSql & " 店舗CD,"
        xSql = xSql & " 発注分類CD,"
        xSql = xSql & " 発注分類名称,"
        If CInt(Right(xstrStartDay,2)) <> 99 Then
            xSql = xSql & " 使用開始日,"
        End If
        If CInt(Right(xstrEndDay,2)) <> 99 Then
            xSql = xSql & " 使用終了日,"
        End If
        xSql = xSql & " 使用区分,"
        xSql = xSql & " ﾕｰｻﾞID,"
        xSql = xSql & " 更新日付) "
        '※本部ログイン時
    	If apstrwkComType = CON_HONBU Then
	        xSql = xSql & " SELECT "
	        xSql = xSql & " ?,"
	            Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8, 0)
	        xSql = xSql & " WK_選択店舗.店舗CD,"
	        xSql = xSql & " ?,"
	            Call xParameterList.AddNumeric(xintHacchuBunruiCD,4,0)	'発注分類CD…Numeric(4,0)
	        xSql = xSql & " ?,"            
	            Call xParameterList.AddVarchar(xstrHacchuBunruiNm,20)	'発注分類名称…Varchar(20)
	        If CInt(Right(xstrStartDay,2)) <> 99 Then
	            xSql = xSql & " ?,"
	                Call xParameterList.AddVarchar(xstrStartDay,10)	        '開始日…Varchar(10)
	        End If
	        If CInt(Right(xstrEndDay,2)) <> 99 Then
	            xSql = xSql & " ?,"
	                Call xParameterList.AddVarchar(xstrEndDay,10)	        '終了日…Varchar(10)
	        End If
	        xSql = xSql & " ?,"
	            Call xParameterList.AddNumeric(xShiyouKbn,1,0)	        '使用区分…Numeric(1,0)
	        xSql = xSql & " ?,"
	            Call xParameterList.AddVarchar(apstrLogonUserId,8)	    'ﾕｰｻﾞID…Varchar(8)
	        xSql = xSql & " ? "
	            Call xParameterList.AddVarchar(xstrSystemdate,19)	    '更新日…Varchar(19)
	        
	        xSql = xSql & " FROM ("
	        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, 9, apstrKitenday, 0, xintTenpoIdx, xParameterList)
	        xSql = xSql & " ) WK_選択店舗 "
	    '※店舗ログイン時
     	Else
     		xSql = xSql & " VALUES ( "
	        xSql = xSql & " ?," 
	            Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8, 0)
	        xSql = xSql & " ?,"
	            Call xParameterList.AddNumeric(apintLogonTenpoCd,4,0)	    'ﾛｸﾞｵﾝ店舗CD…Numeric(4,0)
	        xSql = xSql & " ?,"
	            Call xParameterList.AddNumeric(xintHacchuBunruiCD,4,0)	'発注分類CD…Numeric(4,0)
	        xSql = xSql & " ?,"
	            Call xParameterList.AddVarchar(xstrHacchuBunruiNm,20)	'発注分類名称…Varchar(20)
	        If CInt(Right(xstrStartDay,2)) <> 99 Then 
	            xSql = xSql & " ?,"
	                Call xParameterList.AddVarchar(xstrStartDay,10)	        '開始日…Varchar(10)
	        End If
	        If CInt(Right(xstrEndDay,2)) <> 99 Then 
	            xSql = xSql & " ?,"
	                Call xParameterList.AddVarchar(xstrEndDay,10)	        '終了日…Varchar(10)
	        End If
	        xSql = xSql & " ?,"
	            Call xParameterList.AddNumeric(xShiyouKbn,1,0)	        '使用区分…Numeric(1,0)
	        xSql = xSql & " ?,"
	            Call xParameterList.AddVarchar(apstrLogonUserId,8)	    'ﾕｰｻﾞID…Varchar(8)
	        xSql = xSql & " ?)"
	            Call xParameterList.AddVarchar(xstrSystemdate,19)	    '更新日…Varchar(19)
	    End If
    End If 
    
    If Not cfExecSql_Param(xSql,xParameterList,xintCnt,"afCreateSql_Insert(touroku_layer_ajax.asp)",apstrLogName,apblnConst_DebugMode) Then
        '[L_ﾛｸﾞ]の出力
        Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0) 
	    Set xParameterList = Nothing
	    Exit Function
	End If
    
    '[L_ﾛｸﾞ]の出力
    Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xintCnt)
    
    Set xParameterList = Nothing
    
    afInsert_HacchuBunrui = True

End Function

Function afInsert_SetteiLayerTable(ByVal xLayerType)
'************************************************************************
'*  関数名      : Function afInsert_SetteiLayerTable() 
'*  機能概要    : 設定レイヤー・一時保存内容のマスタへの登録処理
'*  引数        : ByVal vLayerType : レイヤー・表示モード
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'************************************************************************
    Dim xTable
    Dim xColumn
    
    Dim xSql
    Dim xParameterlist
    Dim xintCnt
    Dim xDataTbl()
    
    afInsert_SetteiLayerTable = False
    
    Select Case xLayerType
    Case P_CON_SETTEI_LAYER_DISP_SHIIRE
        xTable = "発注分類選択"
        xColumn = "仕入先CD"
    Case P_CON_SETTEI_LAYER_DISP_BUMON
        xTable = "部門発注分類選択"
        xColumn = "部門CD"
    Case P_CON_SETTEI_LAYER_OBCTRL_SHIIRE
        xTable = "発注分類制御_仕入先"
        xColumn = "仕入先CD"
    End Select
    
    '一時保存ワークテーブルのデータの取得
    Select Case  afGet_TempSaveData(xLayerType,xDataTbl)
    Case SQL_NG
        Exit Function
    Case SQL_DATA_NONE
        afInsert_SetteiLayerTable = True
        Exit Function
    Case SQL_SUCCESS
        'テーブルの対象データ削除
        If Not afDelete_MasterData(xLayerType,xDataTbl) Then
            Exit Function
        End If
        
        'M_発注分類選択 or M_部門発注分類 or M_発注分類制御_仕入先の更新処理
        Set xParameterList = New ParameterList
        
        xSql = " INSERT INTO "
        
        Select Case xLayerType
        'テーブルごとに項目を指定
        Case P_CON_SETTEI_LAYER_DISP_SHIIRE
            xSql = xSql & " M_発注分類選択("
            xSql = xSql & " 企業CD "
            xSql = xSql & ",店舗CD "
            xSql = xSql & ",仕入先CD "
            xSql = xSql & ",発注分類CD "
            xSql = xSql & ",業店判断ﾌﾗｸﾞ "
            xSql = xSql & ",規定値ﾌﾗｸﾞ "
            xSql = xSql & ",ﾕｰｻﾞID "
            xSql = xSql & ",更新日付 "
            xSql = xSql & " )"
        Case P_CON_SETTEI_LAYER_DISP_BUMON
            xSql = xSql & " M_部門発注分類選択("
            xSql = xSql & " 企業CD "
            xSql = xSql & ",店舗CD "
            xSql = xSql & ",部門CD "
            xSql = xSql & ",発注分類CD "
            xSql = xSql & ",業店判断ﾌﾗｸﾞ "
            xSql = xSql & ",規定値ﾌﾗｸﾞ "
            xSql = xSql & ",ﾕｰｻﾞID "
            xSql = xSql & ",更新日付 "
            xSql = xSql & " )"
        Case P_CON_SETTEI_LAYER_OBCTRL_SHIIRE
            xSql = xSql & " M_発注分類制御_仕入先("
            xSql = xSql & " 企業CD "
            xSql = xSql & ",仕入先CD "
            xSql = xSql & ",Key区分 "
            xSql = xSql & ",KeyCD "
            xSql = xSql & ",発注分類CD "
            xSql = xSql & ",OB制御区分 "
            xSql = xSql & ",優先順位権限区分 "
            xSql = xSql & ",ﾕｰｻﾞID "
            xSql = xSql & ",更新日付 "
            xSql = xSql & " )"
        End Select
        
        xSql = xSql & " SELECT"
        xSql = xSql & "  WM_" & xTable & "_一時保存.企業CD"
        If xLayerType <> P_CON_SETTEI_LAYER_OBCTRL_SHIIRE Then
            xSql = xSql & " ,WM_" & xTable & "_一時保存.店舗CD"
        End If
        xSql = xSql & " ,WM_" & xTable & "_一時保存." & xColumn
        If xLayerType = P_CON_SETTEI_LAYER_OBCTRL_SHIIRE Then
            xSql = xSql & " ,WM_" & xTable & "_一時保存.Key区分"
            xSql = xSql & " ,WM_" & xTable & "_一時保存.KeyCD"
        End If
        xSql = xSql & " ,WM_" & xTable & "_一時保存.発注分類CD "
        If xLayerType <> P_CON_SETTEI_LAYER_OBCTRL_SHIIRE Then
            xSql = xSql & " ,WM_" & xTable & "_一時保存.業店判断ﾌﾗｸﾞ "
            xSql = xSql & " ,WM_" & xTable & "_一時保存.規定値ﾌﾗｸﾞ "
        Else 
            xSql = xSql & " ,WM_" & xTable & "_一時保存.OB制御区分 "
            xSql = xSql & " ,WM_" & xTable & "_一時保存.優先順位権限区分 "
        End If
        xSql = xSql & " , ? AS ﾕｰｻﾞID "
            Call xParameterList.AddVarchar(apstrLogonUserId,8)	    'ﾕｰｻﾞID…Varchar(8)
        xSql = xSql & " , ? AS 更新日付 "
            Call xParameterList.AddVarchar(xstrSystemdate,19)	    '更新日…Varchar(19)
        xSql = xSql & " FROM "
        xSql = xSql & " WM_" & xTable & "_一時保存 "
        xSql = xSql & " WHERE "
        xSql = xSql & " WM_" & xTable & "_一時保存.SESSIONID = ? "
            Call xParameterList.AddVarchar(apstrSessionID,20)	'SESSIONID…Varchar(20)
        xSql = xSql & " AND "
        xSql = xSql & " WM_" & xTable & "_一時保存.作成日時 = ? "
            Call xParameterList.AddVarchar(apstrInitialTime,19)	    '作成日時…Varchar(19) 
        xSql = xSql & " AND "
        xSql = xSql & " WM_" & xTable & "_一時保存.企業CD = ? "
            Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8, 0)
        If xLayerType <> P_CON_SETTEI_LAYER_OBCTRL_SHIIRE Then
            xSql = xSql & " AND "
            xSql = xSql & " WM_" & xTable & "_一時保存.表示ﾌﾗｸﾞ = 1 "
        Else
         '   xSql = xSql & " AND "
         '   xSql = xSql & " WM_" & xTable & "_一時保存.OBﾒﾝﾃ区分 = " & P_CON_OBMAINTENANCE_LIMITED
            'If apintHBDispFlg_Shiiresaki = 1 Then
                '---M_発注分類選択に存在するデータで絞り込み
            '    xSq l = xSql & " AND EXISTS ( "
            '    xSql = xSql & " SELECT * "
            '    xSql = xSql & " FROM M_発注分類選択 WITH(NOLOCK) "
            '    If xintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI Then
                '--*業態発注分類の場合
            '        xSql = xSql & " INNER JOIN "
            '        xSql = xSql & " M_店舗 "
            '        xSql = xSql & " ON "
            '        xSql = xSql & " M_発注分類選択.企業CD = M_店舗.企業CD  "
            '        xSql = xSql & " AND "
            '        xSql = xSql & " M_発注分類選択.店舗CD = M_店舗.店舗CD  "
            '    End If
            '    xSql = xSql & " WHERE WM_発注分類制御_仕入先_一時保存.企業CD = M_発注分類選択.企業CD "
            '    xSql = xSql & " AND WM_発注分類制御_仕入先_一時保存.仕入先CD = M_発注分類選択.仕入先CD "
            '    If xintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO Then
                '--*店舗発注分類の場合
            '        xSql = xSql & " AND "
            '        xSql = xSql & "M_発注分類選択.店舗CD = WM_発注分類制御_仕入先_一時保存.KeyCD "
            '    ELSE
                '--*業態発注分類の場合
            '        xSql = xSql & " AND "
            '        xSql = xSql & "M_店舗.業態CD = WM_発注分類制御_仕入先_一時保存.KeyCD " 
            '    End If
            '    xSql = xSql & " AND WM_発注分類制御_仕入先_一時保存.発注分類CD = M _発注分類選択.発注分類CD "
            '    xSql = xSql & " AND WM_発注分類制御_仕入先_一時保存.Key区分 = M_発注分類選択.業店判断ﾌﾗｸﾞ "
            '    xSql = xSql & " )"
            'End If
        End If
    
        If Not cfExecSql_Param(xSql,xParameterList,xintCnt,"afInsert_SetteiLayerTable(touroku_layer_ajax.asp)",apstrLogName,apblnConst_DebugMode) Then 
	        '[L_ﾛｸﾞ]の出力
	        Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0) 
	        Set xParameterList = Nothing
	        Exit Function
	    End If
        
        '[L_ﾛｸﾞ]の出力
        Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xintCnt)
        
        Set xParameterList = Nothing
    
        If xLayerType = P_CON_SETTEI_LAYER_DISP_SHIIRE AND apintShoriMode = P_CON_TOUROKU_LAYER_UPDATE_MODE Then
        '--*M_発注分類選択更新時
            '---M_発注分類制御_仕入先のM_発注分類選択にデータが無い仕入先のデータを削除する
            'If Not afDelete_OBCtrlShiireMaster() Then
            '    Exit Function
            'End If
                
        End If
         
    End Select 
    
    afInsert_SetteiLayerTable = True

End Function

Function afDelete_OBCtrlShiireMaster()
'************************************************************************ 
'*  関数名      : Function afDelete_OBCtrlShiireMaster() 
'*  機能概要    : M_発注分類制御_仕入先のデータの削除処理
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        : M_発注分類選択更新時に変更結果をM_発注分類制御_仕入先にも反映させる
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'************************************************************************
    Dim xSql
    Dim xParameterlist
    Dim xintCnt
    
    afDelete_OBCtrlShiireMaster = False
    
    Set xParameterList = New ParameterList
    
    xSql = " DELETE FROM "
    xSql = xSql & "M_発注分類制御_仕入先"
    xSql = xSql & " WHERE M_発注分類制御_仕入先.企業CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8, 0)    
    xSql = xSql & " AND M_発注分類制御_仕入先.Key区分 = ?"
        Call xParameterList.AddNumeric(xintHacchuBunruiTanni,1,0)	'業店判断ﾌﾗｸﾞ…Numeric(1, 0)
    xSql = xSql & " AND M_発注分類制御_仕入先.KeyCD = ?"
        Call xParameterList.AddNumeric(xintxColumnCD,4,0)	'KeyCD…Numeric(4, 0)
    xSql = xSql & " AND M_発注分類制御_仕入先.発注分類CD = ?"
        Call xParameterList.AddNumeric(xintHacchuBunruiCD,4,0)	'発注分類CD…Numeric(4, 0)
    xSql = xSql & " AND NOT EXISTS ( "
    xSql = xSql & " SELECT * "
    xSql = xSql & " FROM M_発注分類選択 WITH(NOLOCK) "
    If xintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI Then
    '--*業態発注分類の場合
        xSql = xSql & " INNER JOIN "
        xSql = xSql & " M_店舗 "
        xSql = xSql & " ON "
        xSql = xSql & " M_発注分類選択.企業CD = M_店舗.企業CD  "
        xSql = xSql & " AND "
        xSql = xSql & " M_発注分類選択.店舗CD = M_店舗.店舗CD  "
    End If
    xSql = xSql & " WHERE M_発注分類制御_仕入先.企業CD = M_発注分類選択.企業CD "
    xSql = xSql & " AND M_発注分類制御_仕入先.仕入先CD = M_発注分類選択.仕入先CD "
    If xintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO Then
    '--*店舗発注分類の場合
        xSql = xSql & " AND "
        xSql = xSql & "M_発注分類選択.店舗CD = M_発注分類制御_仕入先.KeyCD "
    ELSE
    '--*業態発注分類の場合
        xSql = xSql & " AND "
        xSql = xSql & "M_店舗.業態CD = M_発注分類制御_仕入先.KeyCD " 
    End If
    xSql = xSql & " AND M_発注分類制御_仕入先.発注分類CD = M_発注分類選択.発注分類CD "
    xSql = xSql & " AND M_発注分類制御_仕入先.Key区分 = M_発注分類選択.業店判断ﾌﾗｸﾞ "
    xSql = xSql & " )"
    
    If Not cfExecSql_Param(xSql,xParameterList,xintCnt,"afDelete_OBCtrlShiireMaster(touroku_layer_ajax.asp)",apstrLogName,apblnConst_DebugMode) Then 
	    '[L_ﾛｸﾞ]の出力
	    Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
	    Set xParameterList = Nothing
	    Exit Function
	End If
    
    '[L_ﾛｸﾞ]の出力
    Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xintCnt)
    
    Set xParameterList = Nothing
    
    
    afDelete_OBCtrlShiireMaster = True

End Function

Function afUpdate_HacchuBunrui()
'************************************************************************
'*  関数名      : Function afUpdate_HacchuBunrui() 
'*  機能概要    : 発注分類マスタ更新処理
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'************************************************************************
    Dim xTable
    Dim xColumn
    Dim xShiyouKbn
       
    Dim xSql
    Dim xParameterlist
    Dim xintCnt
    
    afUpdate_HacchuBunrui = False        
    
    '更新テーブルの設定
    If xintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI Then
        xTable = "M_業態発注分類"
        xColumn = "業態CD"
    Else
        xTable = "M_発注分類"
        xColumn = "店舗CD"
    End If
    
    '仕様業務区分の設定
    If xintGyomuKbn_Hacchu = 1 AND xintGyomuKbn_Zaiko = 1 Then
        xShiyouKbn = P_CON_GYOMU_ZAIKO_HACCHU
    ElseIf xintGyomuKbn_Hacchu = 1 AND xintGyomuKbn_Zaiko = 0 Then
        xShiyouKbn = P_CON_GYOMU_HACCHU_ONLY
    ElseIf xintGyomuKbn_Hacchu = 0 AND xintGyomuKbn_Zaiko = 1 Then
        xShiyouKbn = P_CON_GYOMU_ZAIKO_ONLY
    End If
        
    Set xParameterList = New ParameterList
    
    xSql = " UPDATE " & xTable
    xSql = xSql & " SET "
    xSql = xSql & xTable & ".発注分類名称 = ? "
        Call xParameterList.AddVarchar(xstrHacchuBunruiNm,20)	'発注分類名称…Varchar(20)
    If CInt(Right(xstrStartDay,2)) = 99 Then    
        xSql = xSql & "," & xTable & ".使用開始日 = ? "
            Call xParameterList.AddVarchar("0000/00/00",10)	        '開始日…Varchar(10)
    Else
        xSql = xSql & "," & xTable & ".使用開始日 = ? "
            Call xParameterList.AddVarchar(xstrStartDay,10)	        '開始日…Varchar(10)
    End If
    If CInt(Right(xstrEndDay,2)) = 99 Then
        xSql = xSql & "," & xTable & ".使用終了日 = ? "
            Call xParameterList.AddVarchar("9999/99/99",10)	        '終了日…Varchar(10)
    Else
        xSql = xSql & "," & xTable & ".使用終了日 = ? "
            Call xParameterList.AddVarchar(xstrEndDay,10)	        '終了日…Varchar(10)
    End If
    xSql = xSql & "," & xTable & ".使用区分 = ? "
        Call xParameterList.AddNumeric(xShiyouKbn,1,0)	        '使用区分…Numeric(1,0)
    xSql = xSql & "," & xTable & ".ﾕｰｻﾞID = ? "
        Call xParameterList.AddVarchar(apstrLogonUserId,8)	    'ﾕｰｻﾞID…Varchar(8)
    xSql = xSql & "," & xTable & ".更新日付 = ? "
        Call xParameterList.AddVarchar(xstrSystemdate,19)	    '更新日…Varchar(19)
    xSql = xSql & " WHERE "
    xSql = xSql & xTable & ".企業CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8, 0)
    xSql = xSql & " AND "
    xSql = xSql & xTable & "." & xColumn & " = ? "
        Call xParameterList.AddNumeric(xintxColumnCD,4,0)	    '項目CD…Numeric(4,0)
    xSql = xSql & " AND "
    xSql = xSql & xTable & ".発注分類CD = ? "
        Call xParameterList.AddNumeric(xintHacchuBunruiCD,4,0)	'発注分類CD…Numeric(4,0)
        
    If Not cfExecSql_Param(xSql,xParameterList,xintCnt,"afUpdate_HacchuBunrui(touroku_layer_ajax.asp)",apstrLogName,apblnConst_DebugMode) Then 
	    '[L_ﾛｸﾞ]の出力
	    Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0) 
	    Set xParameterList = Nothing
	    Exit Function
	End If
    
    '[L_ﾛｸﾞ]の出力
    Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xintCnt)
    
    Set xParameterList = Nothing
    
    afUpdate_HacchuBunrui = True
    
End Function

Function afDelete_TableData(ByVal vTable)
'************************************************************************
'*  関数名      : Function afDelete_TableData() 
'*  機能概要    : 発注分類マスタ削除処理
'*  引数        : ByVal vTable : 削除対象テーブル
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'*              : Rev 14.6.27 M_発注分類選択の削除条件に業店判断ﾌﾗｸﾞ追加 by 福岡
'************************************************************************
    Dim xTable
    Dim xColumn
    
    Dim xSql
    Dim xParameterlist
    Dim xintCnt
    
    afDelete_TableData = False
    
    '削除テーブルの設定
    Select Case vTable
    Case P_CON_TABLE_HACCHUBUNRUI 
        If xintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI Then
            xTable = "M_業態発注分類"
            xColumn = "業態CD"
        Else
            xTable = "M_発注分類"
            xColumn = "店舗CD"
        End If
    Case P_CON_TABLE_HACCHUBUNRUI_SELECT
        xTable = "M_発注分類選択"
        xColumn = "店舗CD"
    Case P_CON_TABLE_BUMONHACCHUBUNRUI_SELECT
        xTable = "M_部門発注分類選択"
        xColumn = "店舗CD"
    Case P_CON_TABLE_HACCHUBUNRUI_CONTOROL_SHIIRE
        xTable = "M_発注分類制御_仕入先"
        xColumn = "KeyCD"
    Case P_CON_TABLE_HACCHUBUNRUI_CONTOROL_TENPO
        xTable = "M_発注分類制御_店舗"
        xColumn = "店舗CD"
    Case P_CON_TABLE_ORDERBOOK
        If xintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI Then
            xTable = "M_業態ｵｰﾀﾞﾌﾞｯｸ"
            xColumn = "業態CD"
        Else
            xTable = "M_ｵｰﾀﾞﾌﾞｯｸ"
            xColumn = "店舗CD"
        End If
    End Select
    
    Set xParameterList = New ParameterList
    
    xSql = " DELETE " & xTable
    xSql = xSql & " FROM " & xTable
    If vTable = P_CON_TABLE_HACCHUBUNRUI_SELECT or vTable = P_CON_TABLE_BUMONHACCHUBUNRUI_SELECT Then
        '業態発注分類の場合は店舗の属する業態に絞り込む
        If xintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI Then
            xSql = xSql & " INNER JOIN M_店舗 "
            xSql = xSql & " ON " & xTable & ".企業CD = M_店舗.企業CD "
            xSql = xSql & " AND " & xTable & ".店舗CD = M_店舗.店舗CD "
            xSql = xSql & " AND M_店舗.業態CD = ? "
                Call xParameterList.AddNumeric(xintxColumnCD,4,0)	'業態CD or 店舗CD…Numeric(1,0)
        End If
    End If
    xSql = xSql & " WHERE "
    xSql = xSql & xTable & ".企業CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8, 0)
    If vTable = P_CON_TABLE_HACCHUBUNRUI_CONTOROL_SHIIRE Then
        xSql = xSql & " AND "
        xSql = xSql & xTable & ".Key区分 = ? "
        	Call xParameterList.AddNumeric(xintHacchuBunruiTanni,1,0)	'発注分類設定単位…Numeric(1,0)
        xSql = xSql & " AND "
        xSql = xSql & xTable & ".KeyCD = ? "
        	Call xParameterList.AddNumeric(xintxColumnCD,4,0)	'業態CD or 店舗CD…Numeric(1,0)
    ElseIf vTable = P_CON_TABLE_HACCHUBUNRUI_SELECT or vTable = P_CON_TABLE_BUMONHACCHUBUNRUI_SELECT Then
        If xintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO Then
            xSql = xSql & " AND "
            xSql = xSql & xTable & "." & xColumn & " = ? "
                Call xParameterList.AddNumeric(xintxColumnCD,4,0)	    '項目CD…Numeric(4,0)
        End If
' Add -S- Rev 14.6.27
        xSql = xSql & " AND "
        xSql = xSql & xTable & ".業店判断ﾌﾗｸﾞ = ? "
            Call xParameterList.AddNumeric(xintHacchuBunruiTanni,1,0)	    '業店判断ﾌﾗｸﾞ…Numeric(1,0)
' Add -E- Rev 14.6.27
    Else
        xSql = xSql & " AND "
        xSql = xSql & xTable & "." & xColumn & " = ? "
            Call xParameterList.AddNumeric(xintxColumnCD,4,0)	    '項目CD…Numeric(4,0)
    End If
    xSql = xSql & " AND "
    xSql = xSql & xTable & ".発注分類CD = ? "
        Call xParameterList.AddNumeric(xintHacchuBunruiCD,4,0)	'発注分類CD…Numeric(4,0)
        
    If Not cfExecSql_Param(xSql,xParameterList,xintCnt,"afDelete_HacchuBunrui(touroku_layer_ajax.asp)",apstrLogName,apblnConst_DebugMode) Then 
	    '[L_ﾛｸﾞ]の出力
	    Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0) 
	    Set xParameterList = Nothing
	    Exit Function
	End If
    
    '[L_ﾛｸﾞ]の出力
    Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xintCnt)
    
    Set xParameterList = Nothing
    
    afDelete_TableData = True

End Function

Function afGet_TempSaveData(ByVal vLayerType ,ByRef rTbl)
'************************************************************************
'*  関数名      : Function afGet_TempSaveData()
'*  機能概要    : 設定レイヤー・一時保存テーブルのデータ取得
'*  引数        : vLayerType   レイヤー・表示モード（in）   
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'************************************************************************
    Dim xTable
    Dim xColumn
    
    Dim xSql
    Dim xParameterList
    Dim xintCnt
    
    Select Case vLayerType
    Case P_CON_SETTEI_LAYER_DISP_SHIIRE
        xTable = "WM_発注分類選択_一時保存"
        xColumn = "仕入先CD"
    Case P_CON_SETTEI_LAYER_DISP_BUMON
        xTable = "WM_部門発注分類選択_一時保存"
        xColumn = "部門CD"
    Case P_CON_SETTEI_LAYER_OBCTRL_SHIIRE
        xTable = "WM_発注分類制御_仕入先_一時保存"
        xColumn = "仕入先CD"
    End Select
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT "
    xSql = xSql & xTable & ".企業CD "
    If vLayerType <> P_CON_SETTEI_LAYER_OBCTRL_SHIIRE Then
        xSql = xSql & "," & xTable & ".店舗CD "
    End If
    xSql = xSql & "," & xTable & "." & xColumn
    xSql = xSql & "," & xTable & ".発注分類CD "
    If vLayerType = P_CON_SETTEI_LAYER_OBCTRL_SHIIRE Then
        xSql = xSql & "," & xTable & ".Key区分 "
        xSql = xSql & "," & xTable & ".KeyCD "
        xSql = xSql & "," & xTable & ".OB制御区分 "
    Else
        xSql = xSql & "," & xTable & ".業店判断ﾌﾗｸﾞ "
        xSql = xSql & "," & xTable & ".規定値ﾌﾗｸﾞ "
    End IF
    xSql = xSql & " FROM "
    xSql = xSql & xTable
    xSql = xSql & " WHERE "
    xSql = xSql & xTable & ".SESSIONID = ? "
        Call xParameterList.AddVarchar(apstrSessionID,20)	'SESSIONID…Varchar(20)
    xSql = xSql & " AND "
    xSql = xSql & xTable & ".作成日時 = ? "
        Call xParameterList.AddVarchar(apstrInitialTime,19)	    '作成日時…Varchar(19) 
    xSql = xSql & " AND "
    xSql = xSql & xTable & ".企業CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8, 0)
    xSql = xSql & " AND "
    xSql = xSql & xTable & ".発注分類CD = ? "
        Call xParameterList.AddNumeric(xintHacchuBunruiCD,4,0)	'発注分類CD…Numeric(4, 0)
    
    
    afGet_TempSaveData = cfMkArraySearchData_Param( xSql, xParameterList, xintCnt, rTbl, "afGet_TempSaveData(touroku_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode) 
    
    Select Case vLayerType
    Case P_CON_SETTEI_LAYER_DISP_SHIIRE,P_CON_SETTEI_LAYER_DISP_BUMON
        
        P_CON_COL_KIGYO_CD        = 0         
	    P_CON_COL_TENPO_CD        = 1  
	    P_CON_COL_XCOLUMN_CD      = 2  
	    P_CON_COL_HACCHUBUNRUI_CD = 3  
	    P_CON_COL_GYOMU_TENPO_FLG = 4 
	    P_CON_COL_DEFAULT_FLG     = 5
    
    Case P_CON_SETTEI_LAYER_OBCTRL_SHIIRE
        P_CON_COL_KIGYO_CD        = 0           
	    P_CON_COL_XCOLUMN_CD      = 1  
	    P_CON_COL_HACCHUBUNRUI_CD = 2  
	    P_CON_COL_KEY_KUBUN       = 3 
	    P_CON_COL_KEY_CODE        = 4
	    'P_CON_COL_OBCTRL_KUBUN    = 5
    End Select
    
    Set xParameterList = Nothing

End Function

Function afDelete_MasterData(ByVal vLayerType ,ByVal vTbl)
'************************************************************************
'*  関数名      : Function afDelete_MasterData()
'*  機能概要    : マスタテーブルからデータの削除（登録処理時用）
'*  引数        : vLayerType   レイヤー・表示モード（in）
'*  　　        : vTbl         削除対象データ格納配列（in）
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'************************************************************************
    Dim xTable
    Dim xColumn
    Dim xNum
    Dim xIdx
    
    Dim xSql
    Dim xParameterList
    Dim xintCnt
    
    afDelete_MasterData = False
    
    Select Case vLayerType
    Case P_CON_SETTEI_LAYER_DISP_SHIIRE
        xTable = "M_発注分類選択"
        xColumn = "仕入先CD"
        xNum = 8
    Case P_CON_SETTEI_LAYER_DISP_BUMON
        xTable = "M_部門発注分類選択"
        xColumn = "部門CD"
        xNum = 4
    Case P_CON_SETTEI_LAYER_OBCTRL_SHIIRE
        xTable = "M_発注分類制御_仕入先"
        xColumn = "仕入先CD"
        'xNum = 8
    End Select
    
    For xIdx = 0 To UBound(vTbl,2)
    
        Set xParameterList = New ParameterList
        
        xSql = " DELETE FROM "
        xSql = xSql & xTable
        xSql = xSql & " WHERE "
        xSql = xSql & xTable & ".企業CD = ? "
            Call xParameterList.AddNumeric(vTbl(P_CON_COL_KIGYO_CD,xIdx),8,0)	'企業CD…Numeric(8, 0)    
        If vLayerType <> P_CON_SETTEI_LAYER_OBCTRL_SHIIRE Then
            xSql = xSql & " AND "
            xSql = xSql & xTable & ".店舗CD = ? "
                Call xParameterList.AddNumeric(vTbl(P_CON_COL_TENPO_CD,xIdx),4,0)	'店舗CD…Numeric(4, 0) 
            xSql = xSql & " AND "
            xSql = xSql & xTable & "." & xColumn & " = ? "
                Call xParameterList.AddNumeric(vTbl(P_CON_COL_XCOLUMN_CD,xIdx),xNum,0)	'項目CD…Numeric(xNum, 0)    
            xSql = xSql & " AND "
            xSql = xSql & xTable & ".発注分類CD = ? "
                Call xParameterList.AddNumeric(vTbl(P_CON_COL_HACCHUBUNRUI_CD,xIdx),4,0)	'発注分類CD…Numeric(4, 0)    
            xSql = xSql & " AND "
            xSql = xSql & xTable & ".業店判断ﾌﾗｸﾞ = ? "
                Call xParameterList.AddNumeric(vTbl(P_CON_COL_GYOMU_TENPO_FLG,xIdx),1,0)	'業店判断ﾌﾗｸﾞ…Numeric(1, 0) 
        Else
            xSql = xSql & " AND "
            xSql = xSql & xTable & ".仕入先CD = ? "
                Call xParameterList.AddNumeric(vTbl(P_CON_COL_XCOLUMN_CD,xIdx),8,0)	'仕入先CD…Numeric(8, 0)
            xSql = xSql & " AND "
            xSql = xSql & xTable & ".Key区分 = ? "
                Call xParameterList.AddNumeric(vTbl(P_CON_COL_KEY_KUBUN,xIdx),1,0)	'業店判断ﾌﾗｸﾞ…Numeric(1, 0)
            xSql = xSql & " AND "
            xSql = xSql & xTable & ".KeyCD = ? "
                Call xParameterList.AddNumeric(vTbl(P_CON_COL_KEY_CODE,xIdx),4,0)	'KeyCD…Numeric(4, 0)
            xSql = xSql & " AND "
            xSql = xSql & xTable & ".発注分類CD = ? "
                Call xParameterList.AddNumeric(vTbl(P_CON_COL_HACCHUBUNRUI_CD,xIdx),4,0)	'発注分類CD…Numeric(4, 0)
        End If
            
        If Not cfExecSql_Param(xSql,xParameterList,xintCnt,"afDelete_MasterData(touroku_layer_ajax.asp)",apstrLogName,apblnConst_DebugMode) Then 
	        '[L_ﾛｸﾞ]の出力
	        Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0) 
	        Set xParameterList = Nothing
	        Exit Function
	    End If
	    
	    '[L_ﾛｸﾞ]の出力
	    Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xintCnt)
        
        Set xParameterList = Nothing
        
        If vLayerType <> P_CON_SETTEI_LAYER_OBCTRL_SHIIRE Then
            If CInt(vTbl(P_CON_COL_DEFAULT_FLG,xIdx)) = 1 Then '規定値として設定されている場合
                
                Set xParameterList = New ParameterList
            
                xSql = " UPDATE "
                xSql = xSql & xTable
                xSql = xSql & " SET "
                xSql = xSql & xTable & ".規定値ﾌﾗｸﾞ = 0 "
                xSql = xSql & "," & xTable & ".ﾕｰｻﾞID = ? "
                    Call xParameterList.AddVarchar(apstrLogonUserId,8)	    'ﾕｰｻﾞID…Varchar(8)
                xSql = xSql & "," & xTable & ".更新日付 = ? "
                    Call xParameterList.AddVarchar(xstrSystemdate,19)	    '更新日…Varchar(19)
                xSql = xSql & " WHERE "
                xSql = xSql & xTable & ".企業CD = ? "
                    Call xParameterList.AddNumeric(vTbl(P_CON_COL_KIGYO_CD,xIdx),8,0)	'企業CD…Numeric(8, 0)    
                xSql = xSql & " AND "
                xSql = xSql & xTable & ".店舗CD = ? "
                    Call xParameterList.AddNumeric(vTbl(P_CON_COL_TENPO_CD,xIdx),4,0)	'店舗CD…Numeric(4, 0)    
                xSql = xSql & " AND "
                xSql = xSql & xTable & "." & xColumn & " = ? "
                    Call xParameterList.AddNumeric(vTbl(P_CON_COL_XCOLUMN_CD,xIdx),xNum,0)	'項目CD…Numeric(xNum, 0)
                xSql = xSql & " AND "
                xSql = xSql & xTable & ".規定値ﾌﾗｸﾞ = 1 "       
                
                    
                If Not cfExecSql_Param(xSql,xParameterList,xintCnt,"afDelete_MasterData(touroku_layer_ajax.asp)",apstrLogName,apblnConst_DebugMode) Then 
	                '[L_ﾛｸﾞ]の出力
	                Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0) 
	                Set xParameterList = Nothing
	                Exit Function
	            End If
                
                '[L_ﾛｸﾞ]の出力
	            Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xintCnt)
                
                Set xParameterList = Nothing 
                
            End If
        End If   
        
    Next
    
    afDelete_MasterData = True  
    
End Function

Function afInsert_HBCtrl_Tenpo()
'************************************************************************
'*  関数名      : Function afInsert_HBCtrl_Tenpo() 
'*  機能概要    : M_発注分類制御_店舗の登録処理
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xintCnt
    
    afInsert_HBCtrl_Tenpo = False
    
    Set xParameterList = New ParameterList
    
    If apintShoriMode = P_CON_TOUROKU_LAYER_INSERT_MODE Then    '◆新規登録時
        xSql = " INSERT INTO M_発注分類制御_店舗 ("
        xSql = xSql & " 企業CD "
        xSql = xSql & ",店舗CD "
        xSql = xSql & ",発注分類CD "
        xSql = xSql & ",OB制御区分 "
        xSql = xSql & ",ﾕｰｻﾞID "
        xSql = xSql & ",更新日付 ) "
        '※本部ログイン時
    	If apstrwkComType = CON_HONBU Then
	        xSql = xSql & " SELECT "
	        xSql = xSql & " ? AS 企業CD"
	            Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8, 0)    
	        xSql = xSql & " ,WK_選択店舗.店舗CD"    
	        xSql = xSql & " ,? AS 発注分類CD "
	            Call xParameterList.AddNumeric(xintHacchuBunruiCD,4,0)	'発注分類CD…Numeric(4,0)
	        xSql = xSql & " ,? AS OB制御区分 "
	            Call xParameterList.AddNumeric(xintOBTenpoSettei,1,0)	'OB制御区分…Numeric(1, 0)
	        xSql = xSql & " ,? AS ﾕｰｻﾞID "
	            Call xParameterList.AddVarchar(apstrLogonUserId,8)	    'ﾕｰｻﾞID…Varchar(8)    
	        xSql = xSql & " ,? AS 更新日付 "
	            Call xParameterList.AddVarchar(xstrSystemdate,19)	    '更新日…Varchar(19)
	        
	        xSql = xSql & " FROM ("
	        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, 9, apstrKitenday, 0, xintTenpoIdx, xParameterList)
	        xSql = xSql & " ) WK_選択店舗 "
	    '※店舗ログイン時
'	    Else
'	    	xSql = xSql & " VALUES ("
'	        xSql = xSql & " ? "
'	            Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8, 0)  
'	        xSql = xSql & ",? "
'	            Call xParameterList.AddNumeric(apintLogonTenpoCd,4,0)	    'ﾛｸﾞｵﾝ店舗CD…Numeric(4,0)
'	        xSql = xSql & ",? "
'	            Call xParameterList.AddNumeric(xintHacchuBunruiCD,4,0)	'発注分類CD…Numeric(4,0)
'	        xSql = xSql & "," & P_CON_OB_TENPO_ADD_DELETE
'	        xSql = xSql & ",? "
'	            Call xParameterList.AddVarchar(apstrLogonUserId,8)	    'ﾕｰｻﾞID…Varchar(8)    
'	        xSql = xSql & ",? )"
'	            Call xParameterList.AddVarchar(xstrSystemdate,19)	    '更新日…Varchar(19)
	    End If
        
    ELSE                                        '◆更新時
        xSql = " INSERT INTO M_発注分類制御_店舗 ( "
        xSql = xSql & " 企業CD "
        xSql = xSql & ",店舗CD "
        xSql = xSql & ",発注分類CD "
        xSql = xSql & ",OB制御区分 "
        xSql = xSql & ",ﾕｰｻﾞID "
        xSql = xSql & ",更新日付 ) "
        xSql = xSql & " VALUES ("
        xSql = xSql & " ? "
            Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8, 0)  
        xSql = xSql & ",? "
            Call xParameterList.AddNumeric(xintxColumnCD,4,0)	    '項目CD…Numeric(4,0)
        xSql = xSql & ",? "
            Call xParameterList.AddNumeric(xintHacchuBunruiCD,4,0)	'発注分類CD…Numeric(4,0)
        xSql = xSql & ",? "
            Call xParameterList.AddNumeric(xintOBTenpoSettei,1,0)	'OB制御区分…Numeric(1, 0)
        xSql = xSql & ",? "
            Call xParameterList.AddVarchar(apstrLogonUserId,8)	    'ﾕｰｻﾞID…Varchar(8)    
        xSql = xSql & ",? )"
            Call xParameterList.AddVarchar(xstrSystemdate,19)	    '更新日…Varchar(19)
    End If
    
    If Not cfExecSql_Param(xSql,xParameterList,xintCnt,"afInsert_HBCtrl_Tenpo(touroku_layer_ajax.asp)",apstrLogName,apblnConst_DebugMode) Then
        '[L_ﾛｸﾞ]の出力
        Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)  
	    Set xParameterList = Nothing
	    Exit Function
	End If
	
	'[L_ﾛｸﾞ]の出力
	Call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xintCnt)
	
	Set xParameterList = Nothing
    
    afInsert_HBCtrl_Tenpo = True
    

End Function

Sub asCreateHtml_Touroku_layer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Touroku_layer() 
'*  機能概要    : 登録画面のHTMLを出力する
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'************************************************************************
    Dim xHBTanniNM      '発注分類設定単位・ラベル
    Dim xColumnName     '業態名称 or 店舗名称
    Dim xHBName         '発注分類名称・ラベル
    Dim xChkHacchu      '使用業務区分・発注
    Dim xChkZaiko       '使用業務区分・在庫
    Dim xOBCtrl         'オーダーブック制御区分
    Dim xOBDisableFlg   'オーダーブックメンテナンス_店舗活性ﾌﾗｸﾞ
    
    If apintShoriMode = P_CON_TOUROKU_LAYER_OPEN_MODE_KOUSHIN Then
        '--発注分類設定単位
        If xintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI Then
            xHBTanniNM = "業態"
        Else
            xHBTanniNM = "店舗"
        End If
        '--業態名称 or 店舗名称
        xColumnName = aparrDataTbl(P_CON_COL_DISP_XCOLUMN_NM,0)
        '--発注分類名称
        xHBName = aparrDataTbl(P_CON_COL_DISP_HACCHUBUNRUI_NM,0)
        '--使用業務区分
        Select Case CInt(aparrDataTbl(P_CON_COL_DISP_USE_KUBUN,0))
        Case P_CON_GYOMU_ZAIKO_HACCHU
            xChkHacchu = 1
            xChkZaiko = 1
        Case P_CON_GYOMU_HACCHU_ONLY
            xChkHacchu = 1
            xChkZaiko = 0
        Case P_CON_GYOMU_ZAIKO_ONLY
            xChkHacchu = 0
            xChkZaiko = 1
        End Select
        '--オーダーブック制御区分
        If xintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI Then   
            xOBCtrl = 0
        Else
            xOBCtrl = cfTryCInt(aparrDataTbl(P_CON_COL_DISP_HBCTRL_TENPO_OB,0),P_CON_OB_TENPO_ADD_DELETE)
        End If
        
        '店舗ログイン時はオーダーブック制御_店舗は非活性
        If apstrwkComType = CON_TENPO Then
            xOBDisableFlg = "disabled"
        Else
            xOBDisableFlg = ""
        End If
        
    Else
        xHBName = ""
        xColumnName = ""
        xChkHacchu = 1
        xChkZaiko = 1
        xOBCtrl = 0
    End If
%>
<br>
<table class="tbl_radius tbl_shadow tbl_border" style="width:600px;">
<colgroup>
	<col width="200px">
	<col width="*">
</colgroup>
<tr>
    <td colspan = "2" class="search_cell_group_header cell_center">基本設定</td>
</tr>
<%If apstrwkComType = CON_HONBU Then %>
    <tr>
	    <td class="cell_header2">
		    <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this,'HacchuBunruiTanni_Layer')">
		    発注分類設定単位
		    </span>
	    </td>
	    <td class="sub_cell_field">
	        <%If apintShoriMode = P_CON_TOUROKU_LAYER_OPEN_MODE_SHINKI Then %>
	            <input type="radio" name="rdoHacchuBunruiTanni_Layer" id="rdoHacchuBunruiTanni_Layer_0" class = "HacchuBunruiTanni_Layer Touroku_Meisai" value="0" checked >
		        <label for="rdoHacchuBunruiTanni_Layer_0">業態</label>
		        <input type="radio" name="rdoHacchuBunruiTanni_Layer" id="rdoHacchuBunruiTanni_Layer_1" class = "HacchuBunruiTanni_Layer Touroku_Meisai" value="1" >
		        <label for="rdoHacchuBunruiTanni_Layer_1">店舗</label>
		    <%Else %>
		        <%=xHBTanniNM %>
		    <%End If %>
	    </td>
    </tr>
    <%If apintShoriMode = P_CON_TOUROKU_LAYER_OPEN_MODE_SHINKI Then     '--新規画面表示時%>
        <tr id="GyotaiSelect_Area" >
	        <td class="cell_header2" nowrap>
		        業態名称
	        </td>
	        <td  class="sub_cell_field" >
	                <select id="idGyotaiSelector_Layer" name="selGyotai_Layer" class="Touroku_Meisai" style = "width: 200px;" >
		            </select>
		            <input type="hidden" id="idGyotaiSelector_Layer_FlagNoSelect"  value="0">
		            <input type="hidden" id="idGyotaiSelector_Layer_FlagHacchuBunrui"  value="0">
		            <input type="hidden" id="idGyotaiSelector_Layer_ValueType"     value="<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE %>">
	        </td>
        </tr>
        <tr id ="TenpoSelect_Area">
            <td class="cell_header_search TenpoSearchAreaOpenerSecond" nowrap>
		        店舗名称
		        <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
		        <input type="hidden" class="Id_SelectBox" value="idTenpoSelector_Layer" />
		        <input type="hidden" class="LayerTop" value="" />
		        <input type="hidden" class="LayerLeft" value="350" />
	        </td>
	        <td class="sub_cell_field" >
		            <select id="idTenpoSelector_Layer" name="selTenpo_Layer" class="Touroku_Meisai" style = "width: 200px;">
		            </select>
		            <input type="hidden" id="idTenpoSelector_Layer_FlagNoSelect"  value="0">
		            <input type="hidden" id="idTenpoSelector_Layer_FlagHacchuBunrui"  value="0">
		            <input type="hidden" id="idTenpoSelector_Layer_ValueType"     value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
	        </td>
        </tr>
    <%Else                                                              '--更新画面表示時%>
        <tr>
        <%If xintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI Then %>
            <td class="cell_header2" nowrap>
		        業態名称
	        </td>
	    <%Else %>
	        <td class="cell_header2" nowrap>
		        店舗名称
	        </td>
	    <%End If %>
	    <td class="sub_cell_field" >
	        <span id = "idxColumnNM_Touroku"><%=xColumnName %></span>
    	      
	    </td> 
        </tr>
    <%End If %>
<%End If %>
<tr>
	<td class="cell_header2">
		<span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this,'HacchuBunruiCD_Layer')">
		発注分類コード
		</span>
	</td>
	<td class="sub_cell_field">
	    <%If apintShoriMode = P_CON_TOUROKU_LAYER_OPEN_MODE_SHINKI Then %>
		    <input type="text" name="txtHacchuBunruiCD_Layer" id="idtxtHacchuBunruiCD_Layer" class="Touroku_Meisai txtNum4 left" style="text-align: right;" maxlength="4">
		    <img class="right" name="imgCmdHissu"  alt="必須"     src="<%= G_CON_IMG_ICON_REQUIRED%>">
		<%Else %>
		    <%=xintHacchuBunruiCD %>
		    <input type="hidden" name="txtHacchuBunruiCD_Layer" id="idtxtHacchuBunruiCD_Layer" value = "<%=xintHacchuBunruiCD %>">
		<%End If %>
	</td>
</tr>
<tr>
	<td class="cell_header2">
		<span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this,'HacchuBunruiNM_Layer')">
		発注分類名称
		</span>
	</td>
	<td class="sub_cell_field  ">
	    <input type="text" name="txtHacchuBunruiNM_Layer" id="idtxtHacchuBunruiNM_Layer" class="Touroku_Meisai left"  style="width: 250px;" maxlength=20" value = "<%=xHBName %>">
		<img class="right" name="imgCmdHissu"  alt="必須"     src="<%= G_CON_IMG_ICON_REQUIRED%>">
	</td>
</tr>
<tr>
	<td colspan = "2" class="search_cell_group_header cell_center">
		使用期間設定
	</td>
</tr>
    <%Call asSet_Date() %>
<tr>
	<td colspan = "2" class="search_cell_group_header cell_center">
		表示制御設定
	</td>
</tr>
<tr>
    <td  class="cell_header2">
        <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this,'HacchuBunruiGyomuKbn_Layer')">
        使用業務区分
        </span>
    </td>
    <td class="sub_cell_field">
        <input type="checkbox" name="chkUse_Hacchu_Layer" id="chkUse_Hacchu_Layer" class="Touroku_Meisai" value="1" <% = cfCompareToChecked(xChkHacchu, 1) %>>
		<label for ="chkUse_Hacchu_Layer">発注で使用</label>
		<input type="checkbox" name="chkUse_Zaiko_Layer" id="chkUse_Zaiko_Layer" class="Touroku_Meisai" value="1" <% = cfCompareToChecked(xChkZaiko, 1) %>>
		<label for ="chkUse_Zaiko_Layer">在庫・棚卸で使用</label>
    </td>
</tr>
<%If apintHBDispFlg_Shiiresaki = 1 then %>
    <tr>
        <td class="cell_header2">
            <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this,'HacchuBunruiDispCtrl_Shiire_Layer')">
            仕入先別設定
            </span>
        </td>
        <td class="sub_cell_field">
            <span class = "left" id = "idDispShiiresakiLbl"></span>
            <img class="img_button right" name="imgCmdSettei_Disp_Shiire"  alt="設定表示"   src="<%= G_CON_IMG_BTN_SUB_DISPSETTEI%>">
        </td>
    </tr>
<%End If %>
<%If apintHBDispFlg_Bumon = 1 Then %>
    <tr>
        <td class="cell_header2">
            <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this,'HacchuBunruiDispCtrl_Bumon_Layer')">
            部門別設定
            </span>
        </td>
        <td class="sub_cell_field">
            <span class = "left" id = "idDispBumonLbl"></span>
            <img class="img_button right" name="imgCmdSettei_Disp_Bumon"  alt="設定表示"   src="<%= G_CON_IMG_BTN_SUB_DISPSETTEI%>">
        </td>
    </tr>
<%End If %>

<%If apintOBMaintainFlg = 1 Then %>
<tr>
	<td  colspan = "2" class="search_cell_group_header cell_center">
		オーダーブックメンテナンス権限設定
	</td>
</tr>
<tr>
    <td class="cell_header2">
        <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this,'OBCtrl_Shiire_Layer')">
        仕入先設定
        </span>
    </td>
    <td class="sub_cell_field">
        <span class = "left" id = "idOBMaintenanceLbl"></span>
        <img class="img_button right" name="imgCmdSettei_OBCtrl_Shiire"  alt="設定表示"   src="<%= G_CON_IMG_BTN_SUB_DISPSETTEI%>">
    </td>
</tr>
<%End If %>
<%If apintOBMaintainFlg = 0 Then %>
    <tr class ="OBCtrl_Tenpo_SetteiArea">
        <td  colspan = "2" class="search_cell_group_header cell_center">
	        オーダーブックメンテナンス権限設定
        </td>
    </tr>
<%End If %>
<tr class ="OBCtrl_Tenpo_SetteiArea">
    <td class="cell_header2">
	    <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this,'OBCtrl_Tenpo_Layer')">
	    店舗設定
	    </span>
    </td>
    <td class="sub_cell_field">
        <input type="radio" <%=xOBDisableFlg %> name="rdoTenpoSettei_Touroku" id="rdoTenpoSettei_Touroku_0" class="Touroku_Meisai" value="<%=P_CON_OB_TENPO_ADD_DELETE %>" <% = cfCompareToChecked(xOBCtrl, P_CON_OB_TENPO_ADD_DELETE) %>>
	    <label for="rdoTenpoSettei_Touroku_0">追加・削除可</label>
	    <input type="radio" <%=xOBDisableFlg %> name="rdoTenpoSettei_Touroku" id="rdoTenpoSettei_Touroku_1" class="Touroku_Meisai" value="<%=P_CON_OB_TENPO_DELETE_ONLY %>" <% = cfCompareToChecked(xOBCtrl, P_CON_OB_TENPO_DELETE_ONLY) %>>
	    <label for="rdoTenpoSettei_Touroku_1">削除のみ可</label>
	    <input type="radio" <%=xOBDisableFlg %> name="rdoTenpoSettei_Touroku" id="rdoTenpoSettei_Touroku_2" class="Touroku_Meisai" value="<%=P_CON_OB_TENPO_UNAVAILABLE %>" <% = cfCompareToChecked(xOBCtrl, P_CON_OB_TENPO_UNAVAILABLE) %>>
	    <label for="rdoTenpoSettei_Touroku_2">全て不可</label>	
    </td>
</tr>

</table>
<!--設定レイヤー表示用hidden項目-->
<input type="hidden" id="hidTourokuMode"     name="hidTourokuMode"     value="<%= apintShoriMode %>">
<input type="hidden" id="hidInitialTime"     name="hidInitialTime"     value="<%= apstrInitialTime %>">
<input type="hidden" id="hidHBTanni_Touroku"     name="hidHBTanni_Touroku"     value="<%= xintHacchuBunruiTanni %>">
<!--※OBメンテナンス権限設定レイヤーの検索条件で使用-->
<input type="hidden" id="hidHBDispFlg_Shiiresaki"     name="hidHBDispFlg_Shiiresaki"     value="<%= apintHBDispFlg_Shiiresaki %>">
<!--更新・削除処理用hidden項目-->
<input type="hidden" id="hidColumnCD_Touroku"     name="hidColumnCD_Touroku"     value="<%= xintxColumnCD %>">
<input type="hidden" id="hidOBExistFlg"     name="hidOBExistFlg"     value="<%= apOBExistFlg %>">
<!--複写登録用hidden項目-->
<input type="hidden" id="hidColumnNM"     name="hidColumnNM"     value="<%= xColumnName %>">
<input type="hidden" id="hidHBCode_Touroku"     name="hidHBCode_Touroku"     value="<%= xintHacchuBunruiCD %>">
<br>
<table width="600px">
    <img class="img_button right" name="imgCmdTouroku"  alt="登録"   src="<%= G_CON_IMG_BTN_SUB_INSERT%>">
    <%If apintShoriMode = P_CON_TOUROKU_LAYER_OPEN_MODE_KOUSHIN Then  %>
        <img class="img_button left" name="imgCmdTouroku_Copy"  alt="複写登録"   src="<%= G_CON_IMG_BTN_SUB_COPYINSERT%>">
        <img class="img_button right" name="imgCmdDelete"  alt="削除"   src="<%= G_CON_IMG_BTN_SUB_DELETE%>">
    <%End If %>
</table>
<!--編集中判断用-->
<input type="hidden" id="hidChangeMeisaiFlg" name="hidChangeMeisaiFlg" value="false">

<!--注意書き-->
<% If apintShoriMode = P_CON_TOUROKU_LAYER_OPEN_MODE_KOUSHIN Then  %>
<font color="red"><b>
注）オーダーブックの内容（食材）の複写ではなく<br />
　　発注分類名称の使用期間設定などの設定内容の複写となります。
</b></font>
<% End If %>
<%

End Sub	

Sub asSet_Date()
'************************************************************************
'*  関数名　　  : Sub asSet_Date() 
'*  機能概要　  : 登録用レイヤーの開始日・終了日の設定
'*  引数　　　  : 無し
'*  戻り値　　  : 無し
'*  備考　　　  : デフォルト値：システム日付
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
    Dim xStartYear      '開始年
    Dim xStartMonth     '開始月
    Dim xStartDay       '開始日
    Dim xEndYear        '終了年
    Dim xEndMonth       '終了月
    Dim xEndDay         '終了日
    
    If apintShoriMode = P_CON_TOUROKU_LAYER_OPEN_MODE_KOUSHIN Then
        '--使用期間・開始日の設定
        If Cstr(Left(aparrDataTbl(P_CON_COL_DISP_START_DAY,0),4)) = "0000" Then
            xStartYear    = ""
        Else
            xStartYear    = CInt(Left(aparrDataTbl(P_CON_COL_DISP_START_DAY,0),4))
        End If
        If Cstr(Mid(aparrDataTbl(P_CON_COL_DISP_START_DAY,0),6,2)) = "00" Then
            xStartMonth   = 99
        Else
            xStartMonth   = Cstr(Mid(aparrDataTbl(P_CON_COL_DISP_START_DAY,0),6,2))
        End If
        If Cstr(Right(aparrDataTbl(P_CON_COL_DISP_START_DAY,0),2)) = "00" Then
            xStartDay     = 99
        Else
            xStartDay     = Cstr(Right(aparrDataTbl(P_CON_COL_DISP_START_DAY,0),2))
        End If
        '--使用期間終了日の設定
        If CInt(Left(aparrDataTbl(P_CON_COL_DISP_END_DAY,0),4)) = 9999 Then
            xEndYear      = ""
        Else
            xEndYear      = CInt(Left(aparrDataTbl(P_CON_COL_DISP_END_DAY,0),4))
        End If
        xEndMonth         = Cstr(Mid(aparrDataTbl(P_CON_COL_DISP_END_DAY,0),6,2))
        xEndDay           = Cstr(Right(aparrDataTbl(P_CON_COL_DISP_END_DAY,0),2))
    Else
        xStartYear      = ""
        xStartMonth     = 99
        xStartDay       = 99
        xEndYear        = ""
        xEndMonth       = 99
        xEndDay         = 99
    End If
    
%>	
<tr>
    <td class="cell_header2">
    	<span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this,'HacchuBunruiStartDay_Layer')">
    	開始日
    	</span>
    </td>
    <td class="sub_cell_field">
        <!--年セット-->
	    <input type="text"  id="Start_Year" name="Start_Year" class="txtNum4" style="vertical-align:middle;" maxlength="4" value = "<%=xStartYear%>" onChange="afGetYoubi_Layer_StartDay();">
		&nbsp;年
		
			
	    <!--月セット-->
	 	<select size="1" id="Start_Month" name="Start_Month" class="selNum2" onChange="afGetYoubi_Layer_StartDay();">
	 	<% Call csMakeNumberListStep(1,12,1,2,xStartMonth,99,false) %>
	 	</select>
	 	月
			
	    <!--日セット-->
	 	<select size="1" id="Start_Day" name="Start_Day" class="selNum2" onChange="afGetYoubi_Layer_StartDay();">
	 	<% Call csMakeNumberListStep(1,31,1,2,xStartDay,99,false) %>
	 	</select>
	 	日
	 	<font id="Start_Youbi"></font>&nbsp;
		<img id="idCalender_StartDate" src="<%=G_CON_IMG_CALENDER%>" class="point imgCalender " alt="カレンダーを表示します" onclick="csSetCalender('Start_Year', 'Start_Month', 'Start_Day', '開始日', null,afGetYoubi_Layer_StartDay, null, null, 100, 180);">
    </td>
</tr>
<tr>
    <td class="cell_header2">
    	<span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this,'HacchuBunruiEndDay_Layer')">
    	終了日
    	</span>
    </td>
    <td class="sub_cell_field">
        <!--年セット-->
	    <input type="text"  id="End_Year" name="End_Year" class="txtNum4" style="vertical-align:middle;" maxlength="4" value = "<%=xEndYear%>" onChange="afGetYoubi_Layer_EndDay();">
		&nbsp;年
		
			
	    <!--月セット-->
	 	<select size="1" id="End_Month" name="End_Month" class="selNum2" onChange="afGetYoubi_Layer_EndDay();">
	 	<% Call csMakeNumberListStep(1,12,1,2,xEndMonth,99,false) %>
	 	</select>
	 	月
			
	    <!--日セット-->
	 	<select size="1" id="End_Day" name="End_Day" class="selNum2" onChange="afGetYoubi_Layer_EndDay();">
	 	<% Call csMakeNumberListStep(1,31,1,2,xEndDay,99,false) %>
	 	</select>
	 	日
	 	<font id="End_Youbi"></font>&nbsp;
		<img id="idCalender_EndDate" src="<%=G_CON_IMG_CALENDER%>" class="point imgCalender " alt="カレンダーを表示します" onclick="csSetCalender('End_Year', 'End_Month', 'End_Day', '終了日', null,afGetYoubi_Layer_EndDay, null, null, 100, 180);">
    </td>
</tr>

<%End Sub 
Sub asCreateHtml_AfterProc_Touroku(vResult)
'************************************************************************
'*  関数名      : Sub asCreateHtml_AfterProc_Touroku() 
'*  機能概要    : 登録処理実行後のHTMLを出力する
'*  引数        : vMessage 出力メッセージ
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'************************************************************************
    Dim xMessage
    Dim xTourokuKbn
    
    Select Case vResult
    Case P_CON_LAYER_PROC_TOUROKU
        Select Case apintShoriMode
        Case P_CON_TOUROKU_LAYER_INSERT_MODE
            xMessage = MSG_INF001
            xTourokuKbn ="登録"
        Case P_CON_TOUROKU_LAYER_DELETE_MODE
            xMessage = MSG_INF002
            'xMessage = "削除が終了しました。"
        Case P_CON_TOUROKU_LAYER_UPDATE_MODE
            xMessage = MSG_INF003
            'xMessage = "更新が終了しました。"
            xTourokuKbn ="更新"
        End Select
    Case P_CON_LAYER_PROC_NONE
        xMessage = MSG_INF007
    Case P_CON_LAYER_PROC_REGISTERED
        xMessage = Replace(MSG_ERR042,"{0}","発注分類")
        xMessage = Replace(xMessage,"{1}",xintHacchuBunruiCD)
    Case P_CON_LAYER_PROC_DELETED
        xMessage = MSG_ERR002
    Case P_CON_LAYER_PROC_ERROR
        xMessage = MSG_ERR001
    End Select
    
    Call asCreateHtml_CreateMessageHtml(xMessage)
   
   If xintTouroku = P_CON_LAYER_PROC_TOUROKU And apintShoriMode <> P_CON_TOUROKU_LAYER_DELETE_MODE Then 
%>
    <table width = "100%">
        <tr>
            <td class = "cell_center">
                <button type = "submit"  name ="cmdCopy" id = "idcmdCopyBtn" >
                <font size ="2"><%=xTourokuKbn %>した発注分類を複写する</font>
                </input>
            </td>
        </tr>
    </table>
<%
    End If
End Sub %>