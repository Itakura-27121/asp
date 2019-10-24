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
<!--#INCLUDE FILE="../tmf410/settei_layer_js.asp"-->
<!--#INCLUDE FILE="../tmf410/function_tourokucopy_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : touoku_copy_layer_ajax.asp
'*  機能概要    : 複写登録時・設定レイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
	'■変数宣言
	Dim P_CON_COL_SHIIRE_CD                  	'店舗CD
	Dim P_CON_COL_SHIIRE_NM                  	'店舗名称
	Dim P_CON_COL_OBMAINTENANCE_KBN          	'OBﾒﾝﾃ区分
    Dim P_CON_COL_OBCONTROL_KBN_SOURCE       	'OB制御区分（複写元）
    Dim P_CON_COL_OBCONTROL_KBN_TARGET       	'OB制御区分（複写先）
    Dim P_CON_COL_OBPRIORITY_KBN_SOURCE       	'優先順位権限区分（複写元）
    Dim P_CON_COL_OBPRIORITY_KBN_TARGET       	'優先順位権限区分（複写先）

	Dim xintShoriMode           					'設定レイヤー処理モード
	Dim xintTourokuMode         					'登録レイヤー処理モード
	Dim xintSettei									'設定処理結果
	
	Dim apstrSessionID          					'セッションID
	Dim xstrSystemDate          					'システム日付
	Dim apstrInitialTime        					'初期表示時刻（通常時・ワーク登録時刻）
	Dim apstrKitenday           					'基点日（引継値）
	
	Dim xWkCreateFlg                				'ワークテーブル作成フラグ
	Dim xintDirection               				'ページ遷移方向【0:そのまま -1:前のページ 1:次のページ】
	Dim xlngRcdNum                  				'選択レコード
	Dim xintMaxCount			    				'表示件数
	Dim xintHBDispFlg_Shiiresaki    				'発注分類表示制御使用フラグ
	Dim xHBSelect_TempExistFlg      				'発注分類選択_一時保存・データ存在ﾌﾗｸﾞ
	
	'複写元情報
	Dim xintHacchuBunruiTanni_Source       			'発注分類設定単位
	Dim xintKeyCD_Source                   			'KeyCD
	Dim xintHacchuBunruiCD_Source          			'発注分類CD
	
	'複写先情報
	Dim xintHacchuBunruiTanni_Target       			'発注分類設定単位
	Dim xintKeyCD_Target                   			'KeyCD
	Dim xintHacchuBunruiCD_Target          			'発注分類CD
	
	Dim apintSearchResult           				'検索結果
	Dim aparrMeisaiData()           				'検索データ格納配列
	Dim apMeisaiListCnt             				'検索データ件数
	
	Dim xTempSave_ExistFlg      					'一時保存テーブルのデータの有無
	Dim xSetteiExistFlg         					'設定の有無（登録レイヤー切替用）
	
	Dim objBASP
	Dim xSql
	Dim xParameterList
	Dim xTemp()
	Dim xIdx
	
	'SESSIONIDの取得
	apstrSessionID = Session.SessionID
	'システム日付の取得
	xstrSystemDate = cfSetDatetime()
	
	
	'POSTされた値を取得
	'JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
On Error Resume Next
	Set objBASP = Server.CreateObject("BASP21")
	apstrLogName     				= cfRequestToCStr("strLogName")
	apstrKitenday    				= cfRequestToCStr("strKitenDay")
	apintFcMode      				= cfRequestToCInt("intFcMode", 0)
	apstrInitialTime   				= cfRequestToCStr("strInitialTime")
	xintDirection      			    = cfRequestToCInt("intDirection", 0)
	xlngRcdNum         			    = cfRequestToCLng("lngRcdNumber", 0)
	xintMaxCount       			    = cfRequestToCInt("intMaxCount", 15)
	xintShoriMode 					= cfRequestToCInt("intShoriMode", P_CON_COPY_LAYER_SOURCE_DATA)
	xintTourokuMode 				= cfRequestToCInt("intTourokuMode", P_CON_TOUROKU_LAYER_OPEN_MODE_SHINKI)
	xintHacchuBunruiTanni_Source 	= cfRequestToCInt("intHacchuBunruiTanni", P_CON_HB_TANNI_GYOTAI)
	xintKeyCD_Source           		= cfRequestToCInt("intKeyCD", 0)
	xintHacchuBunruiCD_Source       = cfRequestToCInt("intHacchuBunruiCD", 0)
	xintHBDispFlg_Shiiresaki 		= cfRequestToCInt("intHBDisp_ShiiresakiFlg", 0)
	
	'複写先情報の取得
	xintHacchuBunruiTanni_Target 	= cfRequestToCInt("intHBTanniTarget", P_CON_HB_TANNI_GYOTAI)
	xintKeyCD_Target           		= cfRequestToCLng("intKeyCDTarget", 0)
	xintHacchuBunruiCD_Target       = cfRequestToCLng("intHBCDTarget", 0)	
	Set objBASP = Nothing
On Error GoTo 0

    '※店舗ログイン時
    If apstrwkComType = CON_TENPO Then
        xintHacchuBunruiTanni_Target = P_CON_HB_TANNI_TENPO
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
	Call asSettei_layer_ajaxMain()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	Select Case xintSettei
	Case P_CON_LAYER_PROC_ERROR
		'エラー発生
		Call asCreateHtml_CreateMessageHtml(MSG_ERR001)
	Case P_CON_LAYER_PROC_NONE
		'検索結果無し
		Call asCreateHtml_CreateMessageHtml(MSG_INF007)
	Case P_CON_LAYER_PROC_DISPLAY
		'初期表示・成功
		Call asCreateHtml_Settei_PageButton()
		If xintShoriMode = P_CON_COPY_LAYER_SOURCE_DATA Then
            Call asCreateHtml_Settei_Meisai_Source()
        Else
            Call asCreateHtml_Settei_Meisai_Compare()
        End If
    
	End Select

	
Sub asSettei_layer_ajaxMain()
'************************************************************************
'*  関数名      : Sub asSettei_layer_ajaxMain() 
'*  機能概要    : 設定画面メイン処理
'*  引数        : 無し
'*  戻り値		: 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'************************************************************************

    '発注分類選択の一時保存データの有無を取得
	 If Not afCheck_TempSaveData_CopyTouroku(P_CON_SETTEI_LAYER_DISP_SHIIRE,xHBSelect_TempExistFlg, apstrInitialTime) Then
	     xintSettei = P_CON_LAYER_PROC_ERROR
	     Exit Sub
 	 End If
 	 
 	 '発注分類制御_仕入先の一時保存データの有無を取得
 	 If Not afCheck_TempSaveData_CopyTouroku(P_CON_SETTEI_LAYER_OBCTRL_SHIIRE,xTempSave_ExistFlg, apstrInitialTime) Then
	     xintSettei = P_CON_LAYER_PROC_ERROR
	     Exit Sub
 	 End If
	
	If xintShoriMode = P_CON_COPY_LAYER_SOURCE_DATA Then
	'◆複写元情報表示時◆    	
	    If Not afSearch_SourceData() Then
	        Exit Sub
	    End If	    	
	Else
	'◆複写元・複写先比較表示時◆
	    If Not afSearch_CompareData() Then
	        Exit Sub
	    End If	
	End If
	
	xintSettei = P_CON_LAYER_PROC_DISPLAY
		
End Sub

Function afSearch_SourceData()
'************************************************************************
'*  関数名      : Function afSearch_SourceData()
'*  機能概要    : レイヤー（OBメンテナンス権限仕入先設定）・複写元データ検索処理
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xintCnt
    Dim xIdx
    
    afSearch_SourceData = False
       
    Set xParameterList = New ParameterList
        
    xSql = " SELECT DISTINCT "
    xSql = xSql & " M_企業仕入先.仕入先CD "
    xSql = xSql & ",M_仕入先.仕入先名称 "
    xSql = xSql & ",M_企業仕入先.OBﾒﾝﾃ区分 "
    xSql = xSql & ",TMP_発注分類制御_仕入先.OB制御区分 "
    xSql = xSql & ",TMP_発注分類制御_仕入先.優先順位権限区分 "
    
    xSql = xSql & " FROM "
    xSql = xSql & " M_企業仕入先 "
        
    xSql = xSql & " INNER JOIN "
    xSql = xSql & " M_仕入先 "
    xSql = xSql & " ON "
    xSql = xSql & " M_企業仕入先.仕入先CD = M_仕入先.仕入先CD "
    
    '仕入先OBメンテナンス情報の取得
    xSql = xSql & " INNER JOIN ( "
    xSql = xSql & afCreateSubQuery_HacchuBunruiCtrl_Shiiresaki(xTempSave_ExistFlg, xintTourokuMode, xintHacchuBunruiTanni_Source, xintKeyCD_Source, xintHacchuBunruiCD_Source, xParameterList)
    xSql = xSql & " ) AS TMP_発注分類制御_仕入先 "
    xSql = xSql & " ON M_企業仕入先.企業CD = TMP_発注分類制御_仕入先.企業CD "
    xSql = xSql & " AND M_企業仕入先.仕入先CD = TMP_発注分類制御_仕入先.仕入先CD "
    
    '▼M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用フラグ_仕入先 = 1 の場合→表示仕入先を発注分類選択に存在する仕入先で絞り込み
    'If xintHBDispFlg_Shiiresaki = 1 Then
    '    xSql = xSql & " INNER JOIN ( "
    '    xSql = xSql & afCreateSubQuery_HacchuBunruiSelect(xHBSelect_TempExistFlg, xintTourokuMode, xintHacchuBunruiTanni_Source, xintKeyCD_Source, xintHacchuBunruiCD_Source, xParameterList)
    '    xSql = xSql & " ) AS TMP_発注分類選択 "
    '    xSql = xSql & " ON M_企業仕入先.企業CD = TMP_発注分類選択.企業CD "
    '    xSql = xSql & " AND M_企業仕入先.仕入先CD = TMP_発注分類選択.仕入先CD " 
    'End If
    
    '-----14/6/6---------------------------------------------------------------------------------------------------    
    xSql = xSql & " INNER JOIN M_店舗仕入先選択 "
    xSql = xSql & " ON M_企業仕入先.企業CD = M_店舗仕入先選択.企業CD "
    xSql = xSql & " AND M_企業仕入先.仕入先CD = M_店舗仕入先選択.仕入先CD "
	xSql = xSql & " AND M_店舗仕入先選択.店舗CD = ? "
	Call xParameterList.AddNumeric(xintKeyCD_Source,4,0)	            '店舗CD…Numeric(4,0)
	'--------------------------------------------------------------------------------------------------------------
	
    xSql = xSql & " WHERE "
    xSql = xSql & " M_企業仕入先.企業CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
    
    xSql = xSql & " AND "
    xSql = xSql & " M_企業仕入先.OBﾒﾝﾃ区分 = " & P_CON_OBMAINTENANCE_LIMITED        
    
    xSql = xSql & " ORDER BY "
    xSql = xSql & " M_企業仕入先.仕入先CD"
    
    apintSearchResult = cfMkSearchTbl_Param(xSql,xParameterList,xintDirection,xintMaxCount,xlngRcdNum,apMeisaiListCnt,aparrMeisaiData,"afSearch_SourceData(tourokucopy_layer_ajax.asp)",apstrLogName,apblnConst_DebugMode) 
    Select Case apintSearchResult
	    Case SQL_NG
	        xintSettei = P_CON_LAYER_PROC_ERROR
	        Exit Function
	    Case SQL_DATA_NONE
	        xintSettei = P_CON_LAYER_PROC_NONE
            Exit Function
        Case Else
    End Select
    
    '項目インデックスの設定
    P_CON_COL_SHIIRE_CD             = 0
    P_CON_COL_SHIIRE_NM             = 1
    P_CON_COL_OBMAINTENANCE_KBN     = 2
    P_CON_COL_OBCONTROL_KBN_SOURCE  = 3
    P_CON_COL_OBPRIORITY_KBN_SOURCE = 4
    
    Set xParameterList = Nothing        
    
    afSearch_SourceData = True
End Function

Function afSearch_CompareData()
'************************************************************************
'*  関数名      : Function afSearch_CompareData()
'*  機能概要    : レイヤー（OBメンテナンス権限仕入先設定）・比較データ検索処理
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'************************************************************************
    
    Dim xSql
    Dim xParameterList
    Dim xintCnt
    Dim xIdx

    afSearch_CompareData = False
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT DISTINCT "
    xSql = xSql & " M_企業仕入先.仕入先CD "
    xSql = xSql & ",M_仕入先.仕入先名称 "
    xSql = xSql & ",M_企業仕入先.OBﾒﾝﾃ区分 "
    xSql = xSql & ",IsNull(発注分類制御_仕入先_複写元.OB制御区分,0) AS OB制御区分_複写元 "
    xSql = xSql & ",IsNull(発注分類制御_仕入先_複写先.OB制御区分,0) AS OB制御区分_複写先 "
    xSql = xSql & ",IsNull(発注分類制御_仕入先_複写元.優先順位権限区分,0) 優先順位権限区分_複写元 "
    xSql = xSql & ",IsNull(発注分類制御_仕入先_複写先.優先順位権限区分,0)  優先順位権限区分_複写先 "
    
    xSql = xSql & " FROM "
    xSql = xSql & " M_企業仕入先 "
    
    '-----14/6/6---------------------------------------------------------------------------------------------------    
    xSql = xSql & " INNER JOIN M_店舗仕入先選択 "
    xSql = xSql & " ON M_企業仕入先.企業CD = M_店舗仕入先選択.企業CD "
    xSql = xSql & " AND M_企業仕入先.仕入先CD = M_店舗仕入先選択.仕入先CD "
	xSql = xSql & " AND M_店舗仕入先選択.店舗CD = ? "
	Call xParameterList.AddNumeric(xintKeyCD_Target,4,0)	            '業態CD or 店舗CD…Numeric(4,0) 
	'--------------------------------------------------------------------------------------------------------------
	
    xSql = xSql & " INNER JOIN "
    xSql = xSql & " M_仕入先 "
    xSql = xSql & " ON "
    xSql = xSql & " M_企業仕入先.仕入先CD = M_仕入先.仕入先CD "
    
    '--*発注分類制御_仕入先 のJoin   (複写元)
    '仕入先OBメンテナンス情報の取得
    xSql = xSql & " LEFT JOIN ( "
    xSql = xSql & afCreateSubQuery_HacchuBunruiCtrl_Shiiresaki(xTempSave_ExistFlg, xintTourokuMode, xintHacchuBunruiTanni_Source, xintKeyCD_Source, xintHacchuBunruiCD_Source, xParameterList)
    xSql = xSql & " ) AS 発注分類制御_仕入先_複写元 "
    xSql = xSql & " ON M_企業仕入先.企業CD = 発注分類制御_仕入先_複写元.企業CD "
    xSql = xSql & " AND M_企業仕入先.仕入先CD = 発注分類制御_仕入先_複写元.仕入先CD "
    
    '▼M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用フラグ_仕入先 = 1 の場合→表示仕入先を発注分類選択に存在する仕入先で絞り込み
    'If xintHBDispFlg_Shiiresaki = 1 Then
    '    xSql = xSql & " AND EXISTS ( "
    '    xSql = xSql & "     SELECT * FROM ( "
    '    xSql = xSql & afCreateSubQuery_HacchuBunruiSelect(xHBSelect_TempExistFlg, xintTourokuMode, xintHacchuBunruiTanni_Source, xintKeyCD_Source, xintHacchuBunruiCD_Source, xParameterList)
    '    xSql = xSql & "     ) AS TMP_発注分類選択 "
    '    xSql = xSql & " WHERE 発注分類制御_仕入先_複写元.企業CD = TMP_発注分類選択.企業CD "
    '    xSql = xSql & " AND 発注分類制御_仕入先_複写元.仕入先CD = TMP_発注分類選択.仕入先CD "
    '    xSql = xSql & " )"        
    'End If
        
    '--*発注分類制御_仕入先 のJoin  (複写先)
    xSql = xSql & " LEFT JOIN M_発注分類制御_仕入先 AS 発注分類制御_仕入先_複写先 "
    xSql = xSql & " ON "
    xSql = xSql & "M_企業仕入先.企業CD = 発注分類制御_仕入先_複写先.企業CD "
    xSql = xSql & " AND "
    xSql = xSql & "M_企業仕入先.仕入先CD = 発注分類制御_仕入先_複写先.仕入先CD "
    xSql = xSql & " AND "
    xSql = xSql & "発注分類制御_仕入先_複写先.Key区分 = ? "
        Call xParameterList.AddNumeric(xintHacchuBunruiTanni_Target,1,0)	    '発注分類設定単位…Numeric(1,0)
    xSql = xSql & " AND "
    xSql = xSql & "発注分類制御_仕入先_複写先.KeyCD = ? "
        Call xParameterList.AddNumeric(xintKeyCD_Target,4,0)	            '業態CD or 店舗CD…Numeric(4,0) 
    xSql = xSql & " AND "
    xSql = xSql & "発注分類制御_仕入先_複写先.発注分類CD = ? "
        Call xParameterList.AddNumeric(xintHacchuBunruiCD_Target,4,0)	    '発注分類CD…Numeric(4,0)
       
    '--*M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用フラグ_仕入先 = 1 の場合→表示仕入先を発注分類選択に存在する仕入先で絞り込み（複写先）
    'If xintHBDispFlg_Shiiresaki = 1 Then
    '    xSql = xSql & " INNER JOIN "
    '    xSql = xSql & " ( SELECT  "
    '    xSql = xSql & " M_発注分類選択.企業CD "
    '    xSql = xSql & ",M_発注分類選択.店舗CD "
    '    xSql = xSql & ",M_発注分類選択.仕入先CD "
    '    xSql = xSql & ",M_発注分類選択.発注分類CD "
    '    xSql = xSql & ",M_発注分類選択.業店判断ﾌﾗｸﾞ "
    '    xSql = xSql & ",M_店舗.業態CD "
    '    xSql = xSql & " FROM M_発注分類選択 "
    '    xSql = xSql & " INNER JOIN "
    '    xSql = xSql & " M_店舗 "
    '    xSql = xSql & " ON "
    '    xSql = xSql & " M_発注分類選択.企業CD = M_店舗.企業CD "
    '    xSql = xSql & " AND "
    '    xSql = xSql & " M_発注分類選択.店舗CD = M_店舗.店舗CD "
    '    xSql = xSql & " ) AS TMP_発注分類選択  "
    '    xSql = xSql & " ON "
    '    xSql = xSql & "M_企業仕入先.企業CD = TMP_発注分類選択.企業CD "
    '    xSql = xSql & " AND "
    '    xSql = xSql & "M_企業仕入先.仕入先CD = TMP_発注分類選択.仕入先CD "
    '    If xintHacchuBunruiTanni_Target = P_CON_HB_TANNI_TENPO Then
    '        xSql = xSql & " AND "
    '        xSql = xSql & "TMP_発注分類選択.店舗CD = ? "
    '            Call xParameterList.AddNumeric(xintKeyCD_Target,4,0)	            '店舗CD…Numeric(4,0) 
    '    Else
    '        xSql = xSql & " AND "
    '        xSql = xSql & "TMP_発注分類選択.業態CD = ? "
    '            Call xParameterList.AddNumeric(xintKeyCD_Target,4,0)	            '業態CD…Numeric(4,0)  
    '    End If
    '    xSql = xSql & " AND "
    '    xSql = xSql & "TMP_発注分類選択.発注分類CD = ? "
    '        Call xParameterList.AddNumeric(xintHacchuBunruiCD_Target,4,0)	    '発注分類CD…Numeric(4,0) 
    '    xSql = xSql & " AND "
    '    xSql = xSql & "TMP_発注分類選択.業店判断ﾌﾗｸﾞ = ? " 
    '        Call xParameterList.AddNumeric(xintHacchuBunruiTanni_Target,1,0)	    '発注分類設定単位…Numeric(1,0)      
    'End If
    
    xSql = xSql & " WHERE "
    xSql = xSql & " M_企業仕入先.企業CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
    
    xSql = xSql & " AND "
    xSql = xSql & " M_企業仕入先.OBﾒﾝﾃ区分 = " & P_CON_OBMAINTENANCE_LIMITED
    
    '複写元にも複写先にもデータが無い仕入先のデータは除く
    xSql = xSql & " AND ( "
    xSql = xSql & " EXISTS ( "
    xSql = xSql & " SELECT * FROM ( "
    xSql = xSql & afCreateSubQuery_HacchuBunruiCtrl_Shiiresaki(xTempSave_ExistFlg, xintTourokuMode, xintHacchuBunruiTanni_Source, xintKeyCD_Source, xintHacchuBunruiCD_Source, xParameterList)
    xSql = xSql & " ) AS TMP_発注分類制御_複写元 "
    xSql = xSql & " WHERE M_企業仕入先.仕入先CD = TMP_発注分類制御_複写元.仕入先CD "
    xSql = xSql & " ) OR EXISTS ( "
    xSql = xSql & " SELECT * "
    xSql = xSql & " FROM M_発注分類制御_仕入先 AS TMP_発注分類制御_複写先 "
    xSql = xSql & " WHERE M_企業仕入先.仕入先CD = TMP_発注分類制御_複写先.仕入先CD "
    xSql = xSql & " AND 発注分類制御_仕入先_複写先.Key区分 = ? "
        Call xParameterList.AddNumeric(xintHacchuBunruiTanni_Target,1,0)	    '発注分類設定単位…Numeric(1,0)
    xSql = xSql & " AND 発注分類制御_仕入先_複写先.KeyCD = ? "
        Call xParameterList.AddNumeric(xintKeyCD_Target,4,0)	            '業態CD or 店舗CD…Numeric(4,0) 
    xSql = xSql & " AND 発注分類制御_仕入先_複写先.発注分類CD = ? )"
        Call xParameterList.AddNumeric(xintHacchuBunruiCD_Target,4,0)	    '発注分類CD…Numeric(4,0)
    xSql = xSql & " ) "
    
    xSql = xSql & " ORDER BY "
    xSql = xSql & " M_企業仕入先.仕入先CD"
    
    apintSearchResult = cfMkSearchTbl_Param(xSql,xParameterList,xintDirection,xintMaxCount,xlngRcdNum,apMeisaiListCnt,aparrMeisaiData,"afSearch_CompareData(tourokucopy_layer_ajax.asp)",apstrLogName,apblnConst_DebugMode) 
    Select Case apintSearchResult
	    Case SQL_NG
	        xintSettei = P_CON_LAYER_PROC_ERROR
	        Exit Function
	    Case SQL_DATA_NONE
	        xintSettei = P_CON_LAYER_PROC_NONE
            Exit Function
        Case Else
    End Select
    
    Set xParameterList = Nothing
    
    '項目インデックスの設定
    P_CON_COL_SHIIRE_CD             = 0
    P_CON_COL_SHIIRE_NM             = 1
    P_CON_COL_OBMAINTENANCE_KBN     = 2
    P_CON_COL_OBCONTROL_KBN_SOURCE  = 3
    P_CON_COL_OBCONTROL_KBN_TARGET  = 4
    P_CON_COL_OBPRIORITY_KBN_SOURCE = 5
    P_CON_COL_OBPRIORITY_KBN_TARGET = 6
    
    afSearch_CompareData = True
End Function


Sub asCreateHtml_Settei_PageButton()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Settei_PageButton() 
'*  機能概要    : ページ遷移ボタンの表示
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'************************************************************************
    Dim xPage       '現在ページ
    Dim xPageMax    '総ページ数
    Dim xVisibleBtnPrev     '前ページボタン・表示ﾌﾗｸﾞ
    Dim xVisibleBtnNext     '次ページボタン・表示ﾌﾗｸﾞ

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
<br>
    <div id="divSetteiiPageButtons">
	<table>
	<tr>
	    <td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" id="imgSettei_PagePrev2" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る"
			 onclick="asPageMove_SetteiLayer(this);" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV %>" id="imgSettei_PagePrev" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="前ページに戻る"
			 onclick="asPageMove_SetteiLayer(this);" />
		</td>
		<td width="140px" class="cell_right">
			<select id="selSettei_Page" class="selNum4" onchange="asPageMove_SetteiLayer(this);" style="vertical-align:middle;">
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
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" id="imgSettei_PageNext" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む"
			 onclick="asPageMove_SetteiLayer(this);" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" id="imgSettei_PageNext2" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む"
			 onclick="asPageMove_SetteiLayer(this);" />
		</td>
		<td width="200px" class="cell_right">
			表示件数
			<select id="selMeisai_MaxCount" class="selNum3" onchange="asReSearchSetteiLayer_CopyTouroku(0,0,this.value,<%=xintShoriMode %>,<%=xintKeyCD_Target %>,<%=xintHacchuBunruiCD_Target %>);">
			<% For xIdx = 0 To UBound(aparrMaxCount) %>
				<option value="<%= aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(xintMaxCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
			<% Next %>
			</select>
			件
		</td>
	</tr>
	</table>
	<!--ページ遷移用情報-->
	<input type="hidden" id="hidSettei_RcdNumber" name="hidSettei_RcdNumber" value = "<%=xlngRcdNum %>" >
	<input type="hidden" id="hidSettei_MaxCount" name="hidSettei_MaxCount" value = "<%=xintMaxCount %>" >	
	<input type="hidden" id="hidSettei_PageMax" name="hidSettei_PageMax" value = "<%=xPageMax %>">
	<input type="hidden" id="hidSettei_ShoriMode" name="hidSettei_ShoriMode" value = "<%=xintShoriMode %>">
	<input type="hidden" id="hidSettei_KeyCD" name="hidSettei_KeyCD" value = "<%=xintKeyCD_Target %>">
	<input type="hidden" id="hidSettei_HBCD" name="hidSettei_HBCD" value = "<%=xintHacchuBunruiCD_Target %>">	
	</div>

<%
End Sub

Sub asCreateHtml_Settei_Meisai_Source()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Settei_Meisai_Source() 
'*  機能概要    : 検索後の画面表示
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'************************************************************************
    Dim xWidth          '明細テーブルの幅
    Dim xstrOBCtrlLbl   'OBメンテナンス権限区分のラベル
    Dim xstrPriorityLbl '優先順位権限区分のラベル
%>

<table class="tbl_radius tbl_shadow tbl_border" style="width:700px;">
    <colgroup>
        <col width="80px">
        <col width="180px">
        <col width="*">
    </colgroup>
    <!--ヘッダー-->
    <tr>
        <td class="cell_header cell_field_orange cell_whitecharacter cell_center">仕入先コード</td>
        <td class="cell_header cell_field_orange cell_whitecharacter cell_center">仕入先名称</td>
        <td class="cell_header cell_field_orange cell_whitecharacter cell_center" nowrap>オーダーブックメンテナンス権限区分</td>
        <td class="cell_header cell_field_orange cell_whitecharacter cell_center" nowrap>優先順位権限区分</td>
    </tr>
    <%For xIdx = 0 To UBound(aparrMeisaiData,2)
        '--OBメンテナンス権限区分の取得
        Select Case CInt(aparrMeisaiData(P_CON_COL_OBMAINTENANCE_KBN,xIdx))
        Case P_CON_OBMAINTENANCE_DISABLED
            xstrOBCtrlLbl  = "全て不可"
        Case P_CON_OBMAINTENANCE_ENABLED
            xstrOBCtrlLbl  = "追加・削除可"
        Case P_CON_OBMAINTENANCE_LIMITED
            If IsNull(aparrMeisaiData(P_CON_COL_OBCONTROL_KBN_SOURCE,xIdx)) = True Then
                xstrOBCtrlLbl  = "全て不可"
            Else 
                Select Case CInt(aparrMeisaiData(P_CON_COL_OBCONTROL_KBN_SOURCE,xIdx))
                Case P_CON_OBCONTROL_SHIIRE_UNLIMITED
                    xstrOBCtrlLbl  = "追加・削除可"
                Case P_CON_OBCONTROL_SHIIRE_ADD_ONLY
                    xstrOBCtrlLbl  = "追加のみ可"
                Case Else
                    xstrOBCtrlLbl  = "全て不可"
                End Select
            End If
        End Select
        '--優先順位権限区分の取得
        Select Case cfTryCInt(aparrMeisaiData(P_CON_COL_OBPRIORITY_KBN_SOURCE,xIdx),P_CON_OBPRIORITY_DISABLED)
        Case P_CON_OBPRIORITY_DISABLED
            xstrPriorityLbl = "不可"
        Case P_CON_OBPRIORITY_ENABLED
            xstrPriorityLbl = "可"
        End Select
        
%>
            <tr>
                <!--仕入先コード-->
                <td class = "cell_field cell_right">
                        <% = aparrMeisaiData(P_CON_COL_SHIIRE_CD,xIdx)%>
                </td>
                <!--仕入先名称-->
	            <td class = "cell_field cell_left">
                    <% = aparrMeisaiData(P_CON_COL_SHIIRE_NM,xIdx)%>
                </td>
                <td class = "cell_field cell_center">
                    <%=xstrOBCtrlLbl%>
                </td>
                <td class = "cell_field cell_center">
                    <%=xstrPriorityLbl%>
                </td>
            </tr>
    <%Next %>
        
</table>
    
    <input type="hidden" id="hidDataCnt" name="hidDataCnt" value = "<%=UBound(aparrMeisaiData,2) %>">	<!--現在表示しているページのデータ件数-->    

<%
End Sub

Sub asCreateHtml_Settei_Meisai_Compare()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Settei_Meisai_Compare() 
'*  機能概要    : 検索後の画面表示
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'************************************************************************
    Dim xWidth      		'明細テーブルの幅
    Dim xOBCtrl_Source      'OBメンテナンス権限区分のラベル（複写元）
    Dim xOBCtrl_Target      'OBメンテナンス権限区分のラベル（複写先）
    Dim xPriority_Source    '優先順位権限区分のラベル（複写元）
    Dim xPriority_Target    '優先順位権限区分のラベル（複写先）
    Dim xClass_OBCtrl 		'セルの背景色(OBメンテナンス権限区分)
    Dim xClass_Priority 	'セルの背景色(優先順位権限区分) 
%>

<table class="tbl_radius tbl_shadow tbl_border" style="width:700px;">
    <colgroup>
        <col width="80px">
        <col width="180px">
        <col width="170px">
        <col width="170px">
    </colgroup>
    <!--ヘッダー-->
    <tr>
        <td rowspan = "2" class="cell_header cell_field_orange cell_whitecharacter cell_center">仕入先コード</td>
        <td rowspan = "2" class="cell_header cell_field_orange cell_whitecharacter cell_center">仕入先名称</td>
        <td colspan = "2" class="cell_header cell_field_orange cell_whitecharacter cell_center" nowrap>オーダーブックメンテナンス権限区分</td>
        <td colspan = "2" class="cell_header cell_field_orange cell_whitecharacter cell_center" nowrap>優先順位権限区分</td>
    </tr>
    <tr>
        <td class="cell_header cell_field_orange cell_whitecharacter cell_center">複写元</td>
        <td class="cell_header cell_field_orange cell_whitecharacter cell_center">複写先</td>
        <td class="cell_header cell_field_orange cell_whitecharacter cell_center">複写元</td>
        <td class="cell_header cell_field_orange cell_whitecharacter cell_center">複写先</td>    
    </tr>
    <%For xIdx = 0 To UBound(aparrMeisaiData,2)
        '◆OBメンテナンス権限区分
        Select Case CInt(aparrMeisaiData(P_CON_COL_OBMAINTENANCE_KBN,xIdx))
        Case P_CON_OBMAINTENANCE_DISABLED
            xOBCtrl_Source  = "全て不可"
            xOBCtrl_Target  = "全て不可"
            xClass_OBCtrl = "cell_field"
        Case P_CON_OBMAINTENANCE_ENABLED
            xOBCtrl_Source  = "追加・削除可"
            xOBCtrl_Target  = "追加・削除可"
            xClass_OBCtrl = "cell_field"
        Case P_CON_OBMAINTENANCE_LIMITED
            '--複写元
            Select Case cfTryCInt(aparrMeisaiData(P_CON_COL_OBCONTROL_KBN_SOURCE,xIdx),P_CON_OBCONTROL_SHIIRE_UNLIMITED)
            Case P_CON_OBCONTROL_SHIIRE_UNLIMITED
                xOBCtrl_Source  = "追加・削除可"
            Case P_CON_OBCONTROL_SHIIRE_ADD_ONLY
                xOBCtrl_Source  = "追加のみ可"
            Case Else
                xOBCtrl_Source  = "全て不可"
            End Select
            
            '--複写先
            Select Case cfTryCInt(aparrMeisaiData(P_CON_COL_OBCONTROL_KBN_TARGET,xIdx),P_CON_OBCONTROL_SHIIRE_UNLIMITED)
            Case P_CON_OBCONTROL_SHIIRE_UNLIMITED
                xOBCtrl_Target  = "追加・削除可"
            Case P_CON_OBCONTROL_SHIIRE_ADD_ONLY
                xOBCtrl_Target  = "追加のみ可"
            Case Else
                xOBCtrl_Target  = "全て不可"
            End Select
            
            '--セルの背景色
            If xOBCtrl_Source = xOBCtrl_Target Then
                xClass_OBCtrl = "cell_field"
            Else
                xClass_OBCtrl = "cell_ChangeColumn"
            End If
            
        End Select
        
        '◆優先順位権限区分
        '--複写元
        Select Case cfTryCInt(aparrMeisaiData(P_CON_COL_OBPRIORITY_KBN_SOURCE,xIdx),P_CON_OBPRIORITY_DISABLED)
        Case P_CON_OBPRIORITY_DISABLED
            xPriority_Source = "不可"
        Case P_CON_OBPRIORITY_ENABLED
            xPriority_Source = "可"
        End Select
        '--複写先
        Select Case cfTryCInt(aparrMeisaiData(P_CON_COL_OBPRIORITY_KBN_TARGET,xIdx),P_CON_OBPRIORITY_DISABLED)
        Case P_CON_OBPRIORITY_DISABLED
            xPriority_Target = "不可"
        Case P_CON_OBPRIORITY_ENABLED
            xPriority_Target = "可"
        End Select
        
        '--セルの背景色
        If xPriority_Source = xPriority_Target Then
            xClass_Priority = "cell_field"
        Else
            xClass_Priority = "cell_ChangeColumn"
        End If
        
%>
            <tr>
                <!--仕入先コード-->
                <td class = "cell_field cell_right">
                        <% = aparrMeisaiData(P_CON_COL_SHIIRE_CD,xIdx)%>
                </td>
                <!--仕入先名称-->
	            <td class = "cell_field cell_left">
                    <% = aparrMeisaiData(P_CON_COL_SHIIRE_NM,xIdx)%>
                </td>
                <!--*OBメンテナンス権限区分*-->
                <!--複写元-->
                <td class = "cell_field cell_center">
                    <%=xOBCtrl_Source%>
                </td>
                <!--複写先-->
                <td class = "<%=xClass_OBCtrl %> cell_center">
                    <%=xOBCtrl_Target%>
                </td>
                <!--*優先順位権限区分*-->
                <!--複写元-->
                <td class = "cell_field cell_center">
                    <%=xPriority_Source%>
                </td>
                <!--複写先-->
                <td class = "<%=xClass_Priority %> cell_center">
                    <%=xPriority_Target%>
                </td>
            </tr>
    <%Next %>
            
</table>
    
    <input type="hidden" id="hidDataCnt" name="hidDataCnt" value = "<%=UBound(aparrMeisaiData,2) %>">	<!--現在表示しているページのデータ件数-->    

<%
End Sub
%>