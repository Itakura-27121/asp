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
<%
'************************************************************************
'*  ファイル名  : settei_layer_ajax.asp
'*  機能概要    : 設定レイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'*              : Rev 19.9.6  No.19_023 棚卸記入表が出力できない条件の改善(s-917) (発注分類初期値の説明レイヤ削除) by 藤本
'*              : Rev 22.1.7   No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
	'■変数宣言
	Dim P_CON_COL_TENPO_CD          		'店舗CD
	Dim P_CON_COL_TENPO_NM          		'店舗名称
	Dim P_CON_COL_XCOLUMN_CD        		'項目CD（仕入先CD or 部門CD）
    Dim P_CON_COL_XCOLUMN_NM        		'項目名称（仕入先名称 or 部門名称）
    Dim P_CON_COL_HBSELECT_FLG      		'M_発注分類選択のデータの有無
    Dim P_CON_COL_DEFAULT_HB        		'現在の発注分類初期値
    Dim P_CON_COL_DEFAULT_FLG       		'M_発注分類選択・規定値ﾌﾗｸﾞ
    Dim P_CON_COL_OBCONTROL_KBN     		'OB制御区分
    Dim P_CON_COL_OBMAINTENANCE_KBN 		'OBﾒﾝﾃ区分
    Dim P_CON_COL_PRIOTITY_KBN              '優先順位権限区分
    	
	Dim apintSetteiMode         			'設定レイヤー表示モード
	Dim xintShoriMode           			'設定レイヤー処理モード
	Dim xintTourokuMode         			'登録レイヤー処理モード
	Dim xintSettei							'設定処理結果
	
	Dim apstrSessionID          			'セッションID
	Dim xstrSystemDate          			'システム日付
	Dim apstrInitialTime        			'初期表示時刻（ワーク登録用）
	Dim apstrKitenday           			'基点日（引継値）
	
	
	Dim xWkCreateFlg                		'ワークテーブル作成フラグ
	Dim xintDirection               		'ページ遷移方向【0:そのまま -1:前のページ 1:次のページ】
	Dim xlngRcdNum                  		'選択レコード
	Dim xintMaxCount			    		'表示件数
	Dim xintHBDispFlg_Shiiresaki    		'発注分類表示制御使用フラグ
	Dim xHBSelect_TempExistFlg      		'発注分類選択_一時保存・データ存在ﾌﾗｸﾞ
	Dim xHBCtrlShiire_ExistFlg      		'発注分類制御_仕入・データ存在ﾌﾗｸﾞ
	
	Dim xintHacchuBunruiTanni       		'発注分類設定単位
	Dim xstrTenpo                   		'選択店舗
	Dim xstrTenpoNM                 		'店舗名
	Dim xintHacchuBunruiCD          		'発注分類CD
	Dim xintGyotaiCD                		'業態CD
	Dim xintInputKbn                		'入力コード指定区分
	Dim xstrInputCD_From            		'入力コード(From)
	Dim xintInputCD_To              		'入力コード(To)
	Dim xstrInputNM                 		'入力名称
	Dim xarrInputCD                 		'入力コード複数指定時用配列
	Dim xintShiireCtrl_AddDelete    		'制御区分・追加削除可
	Dim xintShiireCtrl_AddOnly    			'制御区分・追加のみ可
	Dim xintShiireCtrl_Unavailable  		'制御区分・すべて不可
	
	Dim xstrTenpoCDTbl          			'ページ遷移時用・店舗CD情報
	Dim xstrColmnCDTbl          			'ページ遷移時用・項目CD情報
	Dim xstrDispFlgTbl          			'ページ遷移時用・表示ﾌﾗｸﾞ情報
	Dim xstrDefaultFlgTbl       			'ページ遷移時用・規定値ﾌﾗｸﾞ情報
	Dim xstrCtrlKbnTbl          			'ページ遷移時用・OB制御区分情報
	Dim xstrPriorityKbnTbl          		'ページ遷移時用・優先順位権限区分情報
	
	
	Dim apintSearchResult           		'検索結果
	Dim aparrMeisaiData()           		'検索データ格納配列
	Dim apMeisaiListCnt             		'検索データ件数
	Dim xstrMsg                             '一時保存成功時のメッセージ
	
	Dim xTempSave_ExistFlg   				'一時保存テーブルのデータの有無
	Dim xSetteiExistFlg         			'設定の有無（登録レイヤー切替用）
	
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
	apstrLogName     			= cfRequestToCStr("strLogName")
	apstrKitenday    			= cfRequestToCStr("strKitenDay")
	apintFcMode      			= cfRequestToCInt("intFcMode", 0)
	apstrInitialTime   			= cfRequestToCStr("strInitialTime")
	xWkCreateFlg           		= cfRequestToCInt("intWkCreateFlg", P_CON_WK_CREATE)
	xintDirection           	= cfRequestToCInt("intDirection", 0)
	xlngRcdNum              	= cfRequestToCLng("lngRcdNumber", 0)
	xintMaxCount            	= cfRequestToCInt("intMaxCount", 15)
	apintSetteiMode 			= cfRequestToCInt("intSetteiMode", 0)
	xintShoriMode 				= cfRequestToCInt("intShoriMode", P_CON_SETTEI_LAYER_OPEN_MODE)
	xintTourokuMode 			= cfRequestToCInt("intTourokuMode", P_CON_TOUROKU_LAYER_OPEN_MODE_SHINKI)
	xintHacchuBunruiTanni 		= cfRequestToCInt("intHacchuBunruiTanni", P_CON_HB_TANNI_GYOTAI)
	xstrTenpo            		= cfRequestToCStr("strTenpo")
	xstrTenpoNM    				= cfRequestToCStrWithBASP("strTenpoNM", objBASP)
	xintGyotaiCD   				= cfRequestToCInt("intGyotai", 0)
	xintHacchuBunruiCD      	= cfRequestToCInt("intHacchuBunruiCD", 0)
	xintInputKbn     			= cfRequestToCInt("intInputCDShitei", 0)
	xstrInputCD_From 			= cfRequestToCStr("strInputCD_From")
	xintInputCD_To   			= cfRequestToCLng("intInputCD_To", 0)
	xstrInputNM      			= cfRequestToCStrWithBASP("strInputNM", objBASP)
	xintShiireCtrl_AddDelete 	= cfRequestToCInt("chkCtrlAddDelete", 0)
	xintShiireCtrl_AddOnly 		= cfRequestToCInt("chkCtrlAddOnly", 0)
	xintShiireCtrl_Unavailable 	= cfRequestToCInt("chkCtrlUnavailable", 0)
	
	If xintShoriMode <> P_CON_SETTEI_LAYER_OPEN_MODE And apintSetteiMode = P_CON_SETTEI_LAYER_OBCTRL_SHIIRE Then
	    xintHBDispFlg_Shiiresaki = cfRequestToCInt("intHBDisp_ShiiresakiFlg", 0)
	End If
	     
	
	'--検索結果ワークテーブル更新用データの取得
	If xWkCreateFlg = P_CON_WK_NOT_CREATE Then
	    xstrTenpoCDTbl        = cfRequestToCStr("arrTenpoCD")
	    xstrColmnCDTbl        = cfRequestToCStr("arrColumnCD")
	    xstrDispFlgTbl        = cfRequestToCStr("arrDispFlg")
	    xstrDefaultFlgTbl     = cfRequestToCStr("arrDefaultFlg")
	    xstrCtrlKbnTbl        = cfRequestToCStr("arrCtrlKbn")       'OB制御設定レイヤーでのみ使用
	    xstrPriorityKbnTbl    = cfRequestToCStr("arrPriorityKbn")   'OB制御設定レイヤーでのみ使用
	End If
	
	Set objBASP = Nothing
On Error GoTo 0
    
    '※店舗ログイン時
    If apstrwkComType = CON_TENPO Then
        xintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO
    End If
    
    
    '入力CD指定区分・複数選択時
    If xintInputKbn = P_CON_INPUT_SHITEI_MULTI Then     
        '入力CDを配列にセット
	    If xstrInputCD_From <> "" then
    	    xarrInputCD = Split(xstrInputCD_From,",")
        End If
    End If
    
    '◆ページ遷移時・前頁情報を配列にセット
    If xWkCreateFlg = P_CON_WK_NOT_CREATE Then
        If apintSetteiMode <> P_CON_SETTEI_LAYER_OBCTRL_SHIIRE Then
            If xstrTenpoCDTbl <> "undefined" Then   'データの変更があるとき
                xstrTenpoCDTbl    = Split(xstrTenpoCDTbl,",")
	            xstrColmnCDTbl    = Split(xstrColmnCDTbl,",")
	            xstrDispFlgTbl    = Split(xstrDispFlgTbl,",")
	            xstrDefaultFlgTbl = Split(xstrDefaultFlgTbl,",")
	        Else                                    'データの変更がないとき
	            '検索結果ワークテーブルを更新しない
	            Redim xstrTenpoCDTbl(-1)
	        End If
	    Else
	        If xstrColmnCDTbl <> "undefined" Then   'データの変更があるとき
	            xstrColmnCDTbl     = Split(xstrColmnCDTbl,",")
	            xstrCtrlKbnTbl     = Split(xstrCtrlKbnTbl,",")
	            xstrPriorityKbnTbl = Split(xstrPriorityKbnTbl,",")
	        Else                                    'データの変更がないとき
	            '検索結果ワークテーブルを更新しない
	            Redim xstrColmnCDTbl(-1)
	        End If
	    End If    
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
	Case P_CON_LAYER_PROC_REGISTERED
	    xstrMsg = "発注分類コード「" & xintHacchuBunruiCD & "」は登録済みです。<br>"
	    xstrMsg = xstrMsg & "「閉じる」ボタン押下後の画面で、登録内容をご確認ください。"
	    Call asCreateHtml_CreateMessageHtml(xstrMsg)
	Case P_CON_LAYER_PROC_DISPLAY
		'初期表示・成功
		Call asCreateHtml_Settei_layer()
		Call asCreateJavascript_SetteiLayer_Open()
    Case P_CON_LAYER_PROC_KENSAKU
        '検索・成功
        Call asCreateHtml_Settei_PageButton()
        Call asCreateHtml_Settei_Meisai()
    Case P_CON_LAYER_PROC_TOUROKU
        '一時保存・成功
        xstrMsg = MSG_INF021 & "<br>"
        xstrMsg = xstrMsg & "「閉じる」ボタン押下後の画面で「登録」すると設定完了となります。"
        Call asCreateHtml_CreateMessageHtml(xstrMsg)
        Call asCreateJavascript_SetteiLayer_AfterTempSave(xSetteiExistFlg)
	End Select

	
Sub asSettei_layer_ajaxMain()
'************************************************************************
'*  関数名      : Sub asSettei_layer_ajaxMain() 
'*  機能概要    : 設定画面メイン処理
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'************************************************************************

	'◆レイヤー表示時の処理◆
	If xintShoriMode = P_CON_SETTEI_LAYER_OPEN_MODE Then
	    '店舗リストの存在チェック
	    If Not cfIsExistTenpoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		    xintSettei = P_CON_LAYER_PROC_ERROR
		    Exit Sub
	    End If
	    
	    If apintSetteiMode = P_CON_SETTEI_LAYER_OBCTRL_SHIIRE Then
	        '一時保存用ワークテーブルのデータ存在チェック→検索条件の『権限区分』チェックボックスの制御に使用
	        If Not afCheck_TempSaveData(P_CON_SETTEI_LAYER_OBCTRL_SHIIRE,xTempSave_ExistFlg) Then
	            Exit Sub
	        End If
	    End If
	
	    xintSettei = P_CON_LAYER_PROC_DISPLAY
	
	End If
	
	'◆検索時・一時保存時の処理◆（検索結果ワークテーブルの更新）
	If xintShoriMode = P_CON_SETTEI_LAYER_KENSAKU_MODE Or xWkCreateFlg = P_CON_WK_NOT_CREATE Then
	
	        '▼▼トランザクションの開始▼▼
            objConn.begintrans
            
            If xWkCreateFlg = P_CON_WK_CREATE Then      '--検索ボタン押下時
            
                '検索用ワークテーブルのデータ削除
                If Not afDeleteWk_Kensaku_Data() Then
                    objConn.rollbacktrans	'ロールバック
	                Exit Sub
	            End If
	            
	            '一時保存用ワークテーブルのデータ存在チェック
	            If Not afCheck_TempSaveData(apintSetteiMode,xTempSave_ExistFlg) Then
	                objConn.rollbacktrans	'ロールバック
	                Exit Sub
	            End If
	               
	            Select Case apintSetteiMode
	            Case P_CON_SETTEI_LAYER_DISP_SHIIRE
	                If Not afSetteiLayer_Search_Shiire() Then
	                    objConn.rollbacktrans	'ロールバック
	                    Exit Sub
	                End If
	            Case P_CON_SETTEI_LAYER_DISP_BUMON
	                If Not afSetteiLayer_Search_Bumon() Then
	                    objConn.rollbacktrans	'ロールバック
	                    Exit Sub
	                End If
	            Case P_CON_SETTEI_LAYER_OBCTRL_SHIIRE
	                '発注分類選択の一時保存データの有無を取得
	                If Not afCheck_TempSaveData(P_CON_SETTEI_LAYER_DISP_SHIIRE,xHBSelect_TempExistFlg) Then
	                    objConn.rollbacktrans	'ロールバック
	                    Exit Sub
	                End If
	                
	                If Not afSetteiLayer_Search_OBCtrl_Shiire() Then
	                    objConn.rollbacktrans	'ロールバック
	                    Exit Sub
	                End If
	            End Select
    	    
    	    Else                                        '--ページ遷移時
    	    
    	        Select Case apintSetteiMode
	            Case P_CON_SETTEI_LAYER_DISP_SHIIRE
	                If Not afSetteiLayer_WkUpdate_Shiire() Then
	                    objConn.rollbacktrans	'ロールバック
	                    Exit Sub
	                End If
	            Case P_CON_SETTEI_LAYER_DISP_BUMON
	                If Not afSetteiLayer_WkUpdate_Bumon() Then
	                    objConn.rollbacktrans	'ロールバック
	                    Exit Sub
	                End If
	            Case P_CON_SETTEI_LAYER_OBCTRL_SHIIRE
	                If Not afSetteiLayer_WkUpdate_OBCtrl_Shiire() Then
	                    objConn.rollbacktrans	'ロールバック
	                    Exit Sub
	                End If
	            End Select
	            
	        End If
    	    
    	    
	        objConn.committrans
	        '▲▲コミット▲▲
	    
	    If Not afCreateSQL() Then
	        Exit Sub
	    End If
	
	    xintSettei = P_CON_LAYER_PROC_KENSAKU
	
	End If
	
	'◆一時保存時の処理◆
	If xintShoriMode = P_CON_SETTEI_LAYER_TEMPSAVE_MODE Then
	    If xintTourokuMode = P_CON_TOUROKU_LAYER_OPEN_MODE_SHINKI Then
	    '--*新規登録の場合
	        '---発注分類CDの重複チェック
	        If Not afIsExist_HacchuBunruiMaster() Then
	            Exit Sub
	        End If
	        
	    End If
	
	
	    '▼▼トランザクションの開始▼▼
        objConn.begintrans
	    
	    '--一時保存用ワークテーブルの更新
	    If Not afUpdateWk_TempSave() Then
	        objConn.rollbacktrans	'ロールバック
	        Exit Sub
	    End If
	    
	    objConn.committrans
	    '▲▲コミット▲▲
	    
	    '--設定されたデータの有無をチェック
	    If Not afIsExist_SetteiData(apintSetteiMode,xSetteiExistFlg) Then
	        Exit Sub
	    End If
	    
	    '--仕入先別表示制御設定レイヤー時→M_発注分類制御_仕入先の表示可能データの有無のチェック
	    If apintSetteiMode = P_CON_SETTEI_LAYER_DISP_SHIIRE Then
	        If Not afCheck_OBCtrl_ShiireData(xHBCtrlShiire_ExistFlg) Then
	            Exit Sub
	        End If
	    End If
	    
	    xintSettei = P_CON_LAYER_PROC_TOUROKU
	    
	End If
	
	
End Sub

Function afDeleteWk_Kensaku_Data()
'************************************************************************
'*  関数名      : Function afDeleteWk_Kensaku_Data()
'*  機能概要    : 検索用ワークテーブルのデータ削除
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xintCnt
    Dim xTableNM    'ワークテーブル名
    
    afDeleteWk_Kensaku_Data = False
    
    Select Case apintSetteiMode
    Case P_CON_SETTEI_LAYER_DISP_SHIIRE
        xTableNM = "WM_発注分類選択_検索結果"
    Case P_CON_SETTEI_LAYER_DISP_BUMON
        xTableNM = "WM_部門発注分類選択_検索結果"
    Case P_CON_SETTEI_LAYER_OBCTRL_SHIIRE
        xTableNM = "WM_発注分類制御_仕入先_検索結果"
    End Select
    
    Set xParameterList = New ParameterList
    
    xSql = ""
    xSql = " DELETE FROM "
    xSql = xSql & xTableNM
    xSql = xSql & " WHERE "
    xSql = xSql & xTableNM & ".SESSIONID = ? "
        Call xParameterList.AddVarchar(apstrSessionID,20)	'SESSIONID…Varchar(20)
    xSql = xSql & " AND "
    xSql = xSql & xTableNM & ".作成日時 = ? "
        Call xParameterList.AddVarchar(apstrInitialTime,19)	    '作成日時…Varchar(19)
    xSql = xSql & " AND "
    xSql = xSql & xTableNM & ".企業CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8, 0)
        
    If Not cfExecSql_Param(xSql,xParameterList,xintCnt,"afDeleteWk_Kensaku_Data(settei_layer_ajax.asp)",apstrLogName,apblnConst_DebugMode) Then 
	    Set xParameterList = Nothing
	    xintSettei = P_CON_LAYER_PROC_ERROR
	    Exit Function
	End If
	
	Set xParameterList = Nothing
    
    afDeleteWk_Kensaku_Data = True

End Function

Function afSetteiLayer_Search_Shiire()
'************************************************************************
'*  関数名      : Function afSetteiLayer_Search_Shiire()
'*  機能概要    : 設定レイヤー（仕入先別表示制御設定）・検索処理
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xintCnt
    
    afSetteiLayer_Search_Shiire = False
    
    Set xParameterList = New ParameterList
        
    xSql = xSql & " INSERT INTO "
    xSql = xSql & " WM_発注分類選択_検索結果 ("
    xSql = xSql & " SESSIONID "
    xSql = xSql & ",作成日時 "
    xSql = xSql & ",企業CD "
    xSql = xSql & ",店舗CD "
    xSql = xSql & ",店舗名称 "
    xSql = xSql & ",仕入先CD "
    xSql = xSql & ",仕入先名称 "
    xSql = xSql & ",発注分類CD "
    xSql = xSql & ",業店判断ﾌﾗｸﾞ "
    xSql = xSql & ",現在の発注分類初期値 "
    '▼新規登録時以外
    '--M_発注分類選択のデータの取得
    If xintTourokuMode <> P_CON_TOUROKU_LAYER_OPEN_MODE_SHINKI or xTempSave_ExistFlg = P_CON_WK_DATA_EXIST Then
        xSql = xSql & ",表示ﾌﾗｸﾞ "
        xSql = xSql & ",規定値ﾌﾗｸﾞ"
    End If
    xSql = xSql & ",ﾕｰｻﾞID"
    xSql = xSql & ",更新日付 ) "
    
    If xTempSave_ExistFlg = P_CON_WK_DATA_NONE Then
        'M_発注分類選択のデータ取得
        xSql = xSql & afCreateSearchSql_ShiiresakiDispMaster(xParameterList)
        xSql = xSql & " ORDER BY "
        xSql = xSql & " M_店舗仕入先選択.店舗CD, M_店舗仕入先選択.仕入先CD"
    Else
        'WM_発注分類選択_一時保存のデータ取得
        xSql = xSql & afCreateSearchSql_ShiiresakiDispWkTbl(xParameterList)
        xSql = xSql & " UNION ("
        'M_発注分類選択のデータ取得
        xSql = xSql & afCreateSearchSql_ShiiresakiDispMaster(xParameterList)
        xSql = xSql & "  AND NOT EXISTS(  "
        xSql = xSql & "    SELECT "
        xSql = xSql & "      *  "
        xSql = xSql & "    FROM "
        xSql = xSql & "      WM_発注分類選択_一時保存  "
        xSql = xSql & "    WHERE "
        xSql = xSql & "      WM_発注分類選択_一時保存.SESSIONID = ? "
            Call xParameterList.AddVarchar(apstrSessionID,20)	'SESSIONID…Varchar(20)
        xSql = xSql & "      AND WM_発注分類選択_一時保存.作成日時 = ? "
            Call xParameterList.AddVarchar(apstrInitialTime,19)	 '作成日時…Varchar(19) 
        xSql = xSql & "      AND M_店舗仕入先選択.企業CD = WM_発注分類選択_一時保存.企業CD  "
        xSql = xSql & "      AND M_店舗仕入先選択.店舗CD = WM_発注分類選択_一時保存.店舗CD  "
        xSql = xSql & "      AND M_店舗仕入先選択.仕入先CD = WM_発注分類選択_一時保存.仕入先CD "
        xSql = xSql & "  ) "
        xSql = xSql & ") "
        xSql = xSql & " ORDER BY "
        xSql = xSql & " TMP_一時保存.店舗CD, TMP_一時保存.仕入先CD"
    End If
    
    If Not cfExecSql_Param(xSql,xParameterList,xintCnt,"afSetteiLayer_Search_Shiire(settei_layer_ajax.asp)",apstrLogName,apblnConst_DebugMode) Then 
	    Set xParameterList = Nothing
	    xintSettei = P_CON_LAYER_PROC_ERROR
	    Exit Function
	End If
    
    If xintCnt = 0 Then
        Set xParameterList = Nothing
        xintSettei = P_CON_LAYER_PROC_NONE
        Exit Function
    End If       
    
    Set xParameterList = Nothing
    
    afSetteiLayer_Search_Shiire = True
    
End Function
    
Function afCreateSearchSql_ShiiresakiDispMaster(ByRef rParameterList)
'************************************************************************
'*  関数名      : Function afCreateSearchSql_ShiiresakiDispMaster
'*  機能概要    : M_発注分類選択検索SQLの作成
'*  引数        : ByRef rParameterList : ﾊﾟﾗｰﾒｰﾀリスト(OUT)
'*  戻り値　　	: SQL文
'*  備考        :
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'************************************************************************
    Dim xSql
    Dim xIdx
    Dim xVal
    
    
    xSql = " SELECT DISTINCT "
    xSql = xSql & " ? AS SESSIONID "
        Call rParameterList.AddVarchar(apstrSessionID,20)	'SESSIONID…Varchar(20)    
    xSql = xSql & ",? AS 作成日時 "
        Call rParameterList.AddVarchar(apstrInitialTime,19)	    '作成日時…Varchar(19) 
    xSql = xSql & ",? AS 企業CD "
        Call rParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8, 0)
    xSql = xSql & ",M_店舗仕入先選択.店舗CD "
    xSql = xSql & ",M_店舗.店舗名称 "
    xSql = xSql & ",M_店舗仕入先選択.仕入先CD "
    xSql = xSql & ",M_仕入先.仕入先名称 "
    xSql = xSql & ",? AS 発注分類CD "
        Call rParameterList.AddNumeric(xintHacchuBunruiCD,4,0)	    '発注分類CD…Numeric(4,0)
    xSql = xSql & ",? AS 業店判断ﾌﾗｸﾞ "
        Call rParameterList.AddNumeric(xintHacchuBunruiTanni,1,0)	    '業店判断ﾌﾗｸﾞ…Numeric(1,0)  
    
    '--現在の発注分類初期値の取得
    xSql = xSql & " , CASE M_発注分類選択_発注分類初期値.業店判断ﾌﾗｸﾞ "
    xSql = xSql & " WHEN 0 THEN "
    xSql = xSql & " TEMP_業態発注分類.発注分類名称 "
    xSql = xSql & " ELSE "
    xSql = xSql & " M_発注分類.発注分類名称 "
    xSql = xSql & " END AS 現在の発注分類初期値 "
    '▼新規登録時以外
    If xintTourokuMode = P_CON_TOUROKU_LAYER_OPEN_MODE_KOUSHIN OR xTempSave_ExistFlg = P_CON_WK_DATA_EXIST Then
    '--M_発注分類選択のデータの有無取得
        xSql = xSql & " , CASE "
        xSql = xSql & " WHEN M_発注分類選択_表示ﾌﾗｸﾞ.企業CD IS NULL "
        xSql = xSql & " THEN 0"
        xSql = xSql & " ELSE 1"
        xSql = xSql & " END AS 表示ﾌﾗｸﾞ "
    '--M_発注分類選択の規定値ﾌﾗｸﾞの取得
        xSql = xSql & " , CASE WHEN M_発注分類選択_規定値ﾌﾗｸﾞ.企業CD IS NULL "
        xSql = xSql & " THEN 0"
        xSql = xSql & " ELSE M_発注分類選択_規定値ﾌﾗｸﾞ.規定値ﾌﾗｸﾞ "
        xSql = xSql & " END AS 規定値ﾌﾗｸﾞ "
    End If
    
    xSql = xSql & ",? AS ﾕｰｻﾞID "
        Call rParameterList.AddVarchar(apstrLogonUserId,8)	    'ﾕｰｻﾞID…Varchar(8)
    xSql = xSql & ",? AS 更新日 "
        Call rParameterList.AddVarchar(xstrSystemdate,19)	    '更新日…Varchar(19)
    
    xSql = xSql & " FROM "
    xSql = xSql & " M_店舗仕入先選択 "
    
    xSql = xSql & " INNER JOIN M_店舗 "
    xSql = xSql & " ON "
    xSql = xSql & " M_店舗.企業CD = M_店舗仕入先選択.企業CD "
    xSql = xSql & " AND "
    xSql = xSql & " M_店舗.店舗CD = M_店舗仕入先選択.店舗CD "
    '※本部ログイン時
    If apstrwkComType = CON_HONBU Then
        If xintTourokuMode = P_CON_TOUROKU_LAYER_OPEN_MODE_SHINKI or xintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI Then
            '--業態発注分類の場合は業態コードで店舗を絞込
            If xintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI Then
                xSql = xSql & " AND "
                xSql = xSql & " M_店舗.業態CD = ? "
                    Call rParameterList.AddNumeric(xintGyotaiCD,4,0)	    '業態CD…Numeric(4,0)              
            End If
        
            '--※新規登録時，業態発注分類更新時は店舗Indexで店舗を指定
            xSql = xSql & " INNER JOIN("
	        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenday, "0", xstrTenpo, rParameterList)
            xSql = xSql & " ) WK_選択店舗 "
            xSql = xSql & "ON "
            xSql = xSql & " M_店舗仕入先選択.企業CD = WK_選択店舗.企業CD "
            xSql = xSql & "AND "
            xSql = xSql & " M_店舗仕入先選択.店舗CD = WK_選択店舗.店舗CD "
        End If
    End If
    
    xSql = xSql & " INNER JOIN "
    xSql = xSql & " M_仕入先 "
    xSql = xSql & " ON "
    xSql = xSql & " M_店舗仕入先選択.仕入先CD = M_仕入先.仕入先CD "
    
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & "M_発注分類選択 AS M_発注分類選択_発注分類初期値 "
    xSql = xSql & " ON "
    xSql = xSql & "M_店舗仕入先選択.企業CD = M_発注分類選択_発注分類初期値.企業CD "
    xSql = xSql & " AND "
    xSql = xSql & "M_店舗仕入先選択.店舗CD = M_発注分類選択_発注分類初期値.店舗CD "
    xSql = xSql & " AND "
    xSql = xSql & "M_店舗仕入先選択.仕入先CD = M_発注分類選択_発注分類初期値.仕入先CD "
    xSql = xSql & " AND "
    xSql = xSql & "M_発注分類選択_発注分類初期値.規定値ﾌﾗｸﾞ = 1 "
                
    xSql = xSql & " LEFT JOIN ( "
    xSql = xSql & " SELECT "
    xSql = xSql & " M_業態発注分類.企業CD "
    xSql = xSql & ",M_業態発注分類.業態CD "
    xSql = xSql & ",M_業態発注分類.発注分類CD "
    xSql = xSql & ",M_業態発注分類.発注分類名称 "
    xSql = xSql & ",M_店舗.店舗CD "
    xSql = xSql & " FROM "
    xSql = xSql & " M_業態発注分類 "
    xSql = xSql & " INNER JOIN "
    xSql = xSql & " M_店舗 "
    xSql = xSql & " ON "
    xSql = xSql & "M_店舗.企業CD = M_業態発注分類.企業CD "
    xSql = xSql & " AND "
    xSql = xSql & "M_店舗.業態CD = M_業態発注分類.業態CD "
    xSql = xSql & " ) AS TEMP_業態発注分類 "
    
    xSql = xSql & " ON "
    xSql = xSql & "M_発注分類選択_発注分類初期値.企業CD = TEMP_業態発注分類.企業CD "
    xSql = xSql & " AND "
    xSql = xSql & "M_発注分類選択_発注分類初期値.発注分類CD = TEMP_業態発注分類.発注分類CD "
    xSql = xSql & " AND "
    xSql = xSql & "M_発注分類選択_発注分類初期値.店舗CD = "& "TEMP_業態発注分類.店舗CD "
        
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & "M_発注分類 "
    xSql = xSql & " ON "
    xSql = xSql & "M_発注分類選択_発注分類初期値.企業CD = M_発注分類.企業CD "
    xSql = xSql & " AND "
    xSql = xSql & "M_発注分類選択_発注分類初期値.店舗CD = M_発注分類.店舗CD "
    xSql = xSql & " AND "
    xSql = xSql & "M_発注分類選択_発注分類初期値.発注分類CD = M_発注分類.発注分類CD "

    '▼新規登録時以外
    If xintTourokuMode = P_CON_TOUROKU_LAYER_OPEN_MODE_KOUSHIN OR xTempSave_ExistFlg = P_CON_WK_DATA_EXIST Then
        '--M_発注分類選択（表示ﾌﾗｸﾞ用）のJoin
        xSql = xSql & " LEFT JOIN "
        xSql = xSql & "M_発注分類選択 AS M_発注分類選択_表示ﾌﾗｸﾞ "
        xSql = xSql & " ON "
        xSql = xSql & "M_店舗仕入先選択.企業CD = M_発注分類選択_表示ﾌﾗｸﾞ.企業CD "
        xSql = xSql & " AND "
        xSql = xSql & "M_店舗仕入先選択.店舗CD = M_発注分類選択_表示ﾌﾗｸﾞ.店舗CD "
        xSql = xSql & " AND "
        xSql = xSql & "M_店舗仕入先選択.仕入先CD = M_発注分類選択_表示ﾌﾗｸﾞ.仕入先CD "
        
        xSql = xSql & " AND "
        xSql = xSql & "M_発注分類選択_表示ﾌﾗｸﾞ.業店判断ﾌﾗｸﾞ = ? "
            Call rParameterList.AddNumeric(xintHacchuBunruiTanni,1,0)	    '業店判断ﾌﾗｸﾞ…Numeric(1,0)
        xSql = xSql & " AND "
        xSql = xSql & "M_発注分類選択_表示ﾌﾗｸﾞ.発注分類CD = ? "
            Call rParameterList.AddNumeric(xintHacchuBunruiCD,4,0)	    '発注分類CD…Numeric(4,0)
        '--M_発注分類選択（規定値ﾌﾗｸﾞ用）のJoin
        xSql = xSql & " LEFT JOIN "
        xSql = xSql & "M_発注分類選択 AS M_発注分類選択_規定値ﾌﾗｸﾞ "
        xSql = xSql & " ON "
        xSql = xSql & "M_店舗仕入先選択.企業CD = M_発注分類選択_規定値ﾌﾗｸﾞ.企業CD "
        xSql = xSql & " AND "
        xSql = xSql & "M_店舗仕入先選択.店舗CD = M_発注分類選択_規定値ﾌﾗｸﾞ.店舗CD "
        xSql = xSql & " AND "
        xSql = xSql & "M_店舗仕入先選択.仕入先CD = M_発注分類選択_規定値ﾌﾗｸﾞ.仕入先CD "
        
        xSql = xSql & " AND "
        xSql = xSql & "M_発注分類選択_規定値ﾌﾗｸﾞ.業店判断ﾌﾗｸﾞ = ? "
            Call rParameterList.AddNumeric(xintHacchuBunruiTanni,1,0)	    '業店判断ﾌﾗｸﾞ…Numeric(1,0)
        xSql = xSql & " AND "
        xSql = xSql & "M_発注分類選択_規定値ﾌﾗｸﾞ.発注分類CD = ? "        
            Call rParameterList.AddNumeric(xintHacchuBunruiCD,4,0)	    '発注分類CD…Numeric(4,0)
        
    End If
    
    xSql = xSql & " WHERE "
    xSql = xSql & " M_店舗仕入先選択.企業CD = ? "
        Call rParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
    
    '※本部ログイン時
    If apstrwkComType = CON_HONBU Then
        If xintTourokuMode = P_CON_TOUROKU_LAYER_OPEN_MODE_KOUSHIN And xintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO Then
        '--※店舗発注分類更新時は店舗コードで店舗を指定
            xSql = xSql & " AND "
            xSql = xSql & " M_店舗仕入先選択.店舗CD = ? "
                Call rParameterList.AddNumeric(xstrTenpo,4,0)	'店舗CD…Numeric(4,0) 
        End If
     '※店舗ログイン時
     Else
        xSql = xSql & " AND "
        xSql = xSql & " M_店舗仕入先選択.店舗CD = ? "
            Call rParameterList.AddNumeric(apintLogonTenpoCd,4,0)	'店舗CD…Numeric(4,0)
     End If 
    
    '▼仕入先CDの入力がある場合
    If xstrInputCD_From <> "" Or xintInputCD_To <> 0 Then                      
        Select Case xintInputKbn
        
        Case P_CON_INPUT_SHITEI_VALUE
        '--*値指定の場合
            xSql = xSql & " AND "
            xSql = xSql & "M_店舗仕入先選択.仕入先CD = ? "
                Call rParameterList.AddNumeric(xstrInputCD_From,8,0)	'仕入先CD…Numeric(8,0)    
        
        Case P_CON_INPUT_SHITEI_MULTI
        '--*複数指定の場合
            xSql = xSql & " AND "
            xSql = xSql & "M_店舗仕入先選択.仕入先CD in ( "
                For xIdx = 0 To Ubound(xarrInputCD)-1
	                'パラメータ入力用に値をセット
	                xVal = CLng(xarrInputCD(xIdx))
	                xSql = xSql & "?,"
	                    Call rParameterList.AddNumeric(xVal,8,0)	'仕入先CD…Numeric(8,0)
	            Next
	        xVal = CLng(xarrInputCD(xIdx))
	        xSql = xSql & "?) "
	            Call rParameterList.AddNumeric(xVal,8,0)	'仕入先CD…Numeric(8,0) 
        
        Case P_CON_INPUT_SHITEI_FRONTMATCH
        '--*前方一致の場合
            xSql = xSql & " AND "
            xSql = xSql & "M_店舗仕入先選択.仕入先CD like ? "
                Call rParameterList.AddVarchar(xstrInputCD_From & "%",9)	'仕入先CD…Varchar(9)
        
        Case P_CON_INPUT_SHITEI_RANGE
        '--*範囲指定の場合
            If xstrInputCD_From <> "" Then
                xSql = xSql & " AND "
                xSql = xSql & "M_店舗仕入先選択.仕入先CD >= ? "
                    Call rParameterList.AddNumeric(xstrInputCD_From,8,0)	'仕入先CD…Numeric(8,0)
            End If
            If xintInputCD_To <> 0 Then
                xSql = xSql & " AND "
                xSql = xSql & "M_店舗仕入先選択.仕入先CD <= ? "
                    Call rParameterList.AddNumeric(xintInputCD_To,8,0)	'仕入先CD…Numeric(8,0)
            End If
        End Select
   
    End If
    
    '▼仕入先名称の入力がある場合
    If xstrInputNM <> "" Then
        xSql = xSql & " AND "
        xSql = xSql & "M_仕入先.仕入先名称 like ? "
            Call rParameterList.AddVarchar("%" & xstrInputNM & "%",52)	'仕入先名称…Varchar(52)
    End If
    
    afCreateSearchSql_ShiiresakiDispMaster = xSql
    
End Function

Function afCreateSearchSql_ShiiresakiDispWkTbl(ByRef rParameterList)
'************************************************************************
'*  関数名      : Function afCreateSearchSql_ShiiresakiDispWkTbl()
'*  機能概要    : WM_発注分類選択_一時保存検索SQLの作成
'*  引数        : ByRef rParameterList : ﾊﾟﾗｰﾒｰﾀリスト(OUT)
'*  戻り値　　	: SQL文
'*  備考        :
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'************************************************************************
    Dim xSql
    Dim xIdx
    Dim xVal
    

    xSql = xSql & " SELECT "
    xSql = xSql & " TMP_一時保存.SESSIONID "
    xSql = xSql & ",TMP_一時保存.作成日時 "
    xSql = xSql & ",TMP_一時保存.企業CD "
    xSql = xSql & ",TMP_一時保存.店舗CD "
    xSql = xSql & ",TMP_一時保存.店舗名称 "
    xSql = xSql & ",TMP_一時保存.仕入先CD "
    xSql = xSql & ",TMP_一時保存.仕入先名称 "
    xSql = xSql & ",TMP_一時保存.発注分類CD "
    xSql = xSql & ",TMP_一時保存.業店判断ﾌﾗｸﾞ "
    xSql = xSql & ",TMP_一時保存.現在の発注分類初期値 "
    xSql = xSql & ",TMP_一時保存.表示ﾌﾗｸﾞ "
    xSql = xSql & ",TMP_一時保存.規定値ﾌﾗｸﾞ "
    xSql = xSql & ",TMP_一時保存.ﾕｰｻﾞID "
    xSql = xSql & ",TMP_一時保存.更新日付 "
    xSql = xSql & " FROM "
    xSql = xSql & "   WM_発注分類選択_一時保存 AS TMP_一時保存 "
    '※本部ログイン時
    If apstrwkComType = CON_HONBU Then
    '--※新規登録時，業態発注分類更新時は店舗Indexで店舗を指定
        If xintTourokuMode = P_CON_TOUROKU_LAYER_OPEN_MODE_SHINKI or xintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI Then
            xSql = xSql & " INNER JOIN("
	        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenday, "0", xstrTenpo, rParameterList)
            xSql = xSql & " ) WK_選択店舗 "
            xSql = xSql & "ON "
            xSql = xSql & " TMP_一時保存.企業CD = WK_選択店舗.企業CD "
            xSql = xSql & "AND "
            xSql = xSql & " TMP_一時保存.店舗CD = WK_選択店舗.店舗CD "
        End If
    End If
    xSql = xSql & " WHERE "
    xSql = xSql & "   TMP_一時保存.SESSIONID = ? "
        Call rParameterList.AddVarchar(apstrSessionID,20)	    'SESSIONID…Varchar(20)
    xSql = xSql & "   AND TMP_一時保存.作成日時 = ? "
        Call rParameterList.AddVarchar(apstrInitialTime,19)	    '作成日時…Varchar(19)
    xSql = xSql & "   AND TMP_一時保存.企業CD = ? "
        Call rParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8, 0)
    
    '▼仕入先CDの入力がある場合
    If xstrInputCD_From <> "" Or xintInputCD_To <> 0 Then                      
        Select Case xintInputKbn
        Case P_CON_INPUT_SHITEI_VALUE
        '--*値指定の場合
            xSql = xSql & " AND "
            xSql = xSql & "TMP_一時保存.仕入先CD = ? "
                Call rParameterList.AddNumeric(xstrInputCD_From,8,0)	'仕入先CD…Numeric(8,0)    
        Case P_CON_INPUT_SHITEI_MULTI
        '--*複数指定の場合
            xSql = xSql & " AND "
            xSql = xSql & "TMP_一時保存.仕入先CD in ( "
                For xIdx = 0 To Ubound(xarrInputCD)-1
	                'パラメータ入力用に値をセット
	                xVal = CLng(xarrInputCD(xIdx))
	                xSql = xSql & "?,"
	                    Call rParameterList.AddNumeric(xVal,8,0)	'仕入先CD…Numeric(8,0)
	            Next
	        xVal = CLng(xarrInputCD(xIdx))
	        xSql = xSql & "?) "
	            Call rParameterList.AddNumeric(xVal,8,0)	'仕入先CD…Numeric(8,0) 
        Case P_CON_INPUT_SHITEI_FRONTMATCH
        '--*前方一致の場合
            xSql = xSql & " AND "
            xSql = xSql & "TMP_一時保存.仕入先CD like ? "
                Call rParameterList.AddVarchar(xstrInputCD_From & "%",9)	'仕入先CD…Varchar(9)
        Case P_CON_INPUT_SHITEI_RANGE
        '--*範囲指定の場合
            If xstrInputCD_From <> "" Then
                xSql = xSql & " AND "
                xSql = xSql & "TMP_一時保存.仕入先CD >= ? "
                    Call rParameterList.AddNumeric(xstrInputCD_From,8,0)	'仕入先CD…Numeric(8,0)
            End If
            If xintInputCD_To <> 0 Then
                xSql = xSql & " AND "
                xSql = xSql & "TMP_一時保存.仕入先CD <= ? "
                    Call rParameterList.AddNumeric(xintInputCD_To,8,0)	'仕入先CD…Numeric(8,0)
            End If
        End Select
   
    End If
    
    '▼仕入先名称の入力がある場合
    If xstrInputNM <> "" Then
        xSql = xSql & " AND "
        xSql = xSql & "TMP_一時保存.仕入先名称 like ? "
            Call rParameterList.AddVarchar("%" & xstrInputNM & "%",52)	'仕入先名称…Varchar(52)
    End If
    
    afCreateSearchSql_ShiiresakiDispWkTbl = xSql 
    
End Function
  
Function afSetteiLayer_Search_Bumon()
'************************************************************************
'*  関数名      : Function afSetteiLayer_Search_Bumon()
'*  機能概要    : 設定レイヤー（部門別表示制御設定）・検索処理
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'************************************************************************
    Dim xSql
    Dim xSqlSub
    Dim xParameterList
    Dim xintCnt
    Dim xIdx
    Dim xVal
    
    
    afSetteiLayer_Search_Bumon = False
    
    
    Set xParameterList = New ParameterList
        
    xSql = xSql & " INSERT INTO "
    xSql = xSql & " WM_部門発注分類選択_検索結果 ("
    xSql = xSql & " SESSIONID "
    xSql = xSql & ",作成日時 "
    xSql = xSql & ",企業CD "
    xSql = xSql & ",店舗CD "
    xSql = xSql & ",店舗名称 "
    xSql = xSql & ",部門CD "
    xSql = xSql & ",部門名称 "
    xSql = xSql & ",発注分類CD "
    xSql = xSql & ",業店判断ﾌﾗｸﾞ "
    xSql = xSql & ",現在の発注分類初期値 "
    '▼新規登録時以外
    '--M_部門発注分類選択のデータの有無等の取得
    If xintTourokuMode <> P_CON_TOUROKU_LAYER_OPEN_MODE_SHINKI or xTempSave_ExistFlg = P_CON_WK_DATA_EXIST Then
        xSql = xSql & ",表示ﾌﾗｸﾞ "
        xSql = xSql & ",規定値ﾌﾗｸﾞ"
    End If
    xSql = xSql & ",ﾕｰｻﾞID"
    xSql = xSql & ",更新日付 ) "
    
    If xTempSave_ExistFlg = P_CON_WK_DATA_NONE Then
        'M_部門発注分類のデータの取得
        xSql = xSql & afCreateSearchSql_BumonDispMaster(xParameterList)
        xSql = xSql & " ORDER BY "
        xSql = xSql & " M_部門.店舗CD, M_部門.部門CD"
    Else
        'WM_部門発注分類選択_一時保存のデータ取得
        xSql = xSql & afCreateSearchSql_BumonDispWkTbl(xParameterList)
        xSql = xSql & " UNION ("
        'M_部門発注分類選択のデータ取得
        xSql = xSql & afCreateSearchSql_BumonDispMaster(xParameterList)
        xSql = xSql & "  AND NOT EXISTS(  "
        xSql = xSql & "    SELECT "
        xSql = xSql & "      WM_部門発注分類選択_一時保存.部門CD  "
        xSql = xSql & "    FROM "
        xSql = xSql & "      WM_部門発注分類選択_一時保存  "
        xSql = xSql & "    WHERE "
        xSql = xSql & "      WM_部門発注分類選択_一時保存.SESSIONID = ? "
            Call xParameterList.AddVarchar(apstrSessionID,20)	'SESSIONID…Varchar(20)
        xSql = xSql & "      AND WM_部門発注分類選択_一時保存.作成日時 = ? "
            Call xParameterList.AddVarchar(apstrInitialTime,19)	 '作成日時…Varchar(19) 
        xSql = xSql & "      AND M_部門.企業CD = WM_部門発注分類選択_一時保存.企業CD  "
        xSql = xSql & "      AND M_部門.店舗CD = WM_部門発注分類選択_一時保存.店舗CD  "
        xSql = xSql & "      AND M_部門.部門CD = WM_部門発注分類選択_一時保存.部門CD "
        xSql = xSql & "  ) "
        xSql = xSql & ") "
        xSql = xSql & " ORDER BY "
        xSql = xSql & " TMP_一時保存.店舗CD, TMP_一時保存.部門CD"
        
    End If
        
    If Not cfExecSql_Param(xSql,xParameterList,xintCnt,"afSetteiLayer_Search_Bumon(settei_layer_ajax.asp)",apstrLogName,apblnConst_DebugMode) Then 
	    Set xParameterList = Nothing
	    xintSettei = P_CON_LAYER_PROC_ERROR
	    Exit Function
	End If
    
    If xintCnt = 0 Then
        Set xParameterList = Nothing
        xintSettei = P_CON_LAYER_PROC_NONE
        Exit Function
    End If       
    
    Set xParameterList = Nothing
    
    afSetteiLayer_Search_Bumon = True
    
End Function
    
Function afCreateSearchSql_BumonDispMaster(ByRef rParameterList)
'************************************************************************
'*  関数名      : Function afCreateSearchSql_BumonDispMaster
'*  機能概要    : M_部門発注分類選択検索SQLの作成
'*  引数        : ByRef rParameterList : ﾊﾟﾗｰﾒｰﾀリスト(OUT)
'*  戻り値　　	: SQL文
'*  備考        :
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'************************************************************************
    Dim xSql
    Dim xIdx
    Dim xVal
    
    
    xSql = " SELECT "
    xSql = xSql & " ? AS SESSIONID "
        Call rParameterList.AddVarchar(apstrSessionID,20)	'SESSIONID…Varchar(20)    
    xSql = xSql & ",? AS 作成日時 "
        Call rParameterList.AddVarchar(apstrInitialTime,19)	    '作成日時…Varchar(19) 
    xSql = xSql & ",? AS 企業CD "
        Call rParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8, 0)
    xSql = xSql & ",M_店舗.店舗CD "
    xSql = xSql & ",M_店舗.店舗名称 "
    xSql = xSql & ",M_部門.部門CD "
    xSql = xSql & ",M_部門.部門名称 "
    xSql = xSql & ",? AS 発注分類CD "
        Call rParameterList.AddNumeric(xintHacchuBunruiCD,4,0)	    '発注分類CD…Numeric(4,0)
    xSql = xSql & ",? AS 業店判断ﾌﾗｸﾞ "
        Call rParameterList.AddNumeric(xintHacchuBunruiTanni,1,0)	    '業店判断ﾌﾗｸﾞ…Numeric(1,0)  
    '--現在の発注分類初期値の取得
    xSql = xSql & " , CASE M_部門発注分類選択_発注分類初期値.業店判断ﾌﾗｸﾞ "
    xSql = xSql & " WHEN 0 THEN "
    xSql = xSql & " TEMP_業態発注分類.発注分類名称 "
    xSql = xSql & " ELSE "
    xSql = xSql & " M_発注分類.発注分類名称 "
    xSql = xSql & " END AS 現在の発注分類初期値 "
    
    
    '▼新規登録時以外
    If xintTourokuMode = P_CON_TOUROKU_LAYER_OPEN_MODE_KOUSHIN Or xTempSave_ExistFlg = P_CON_WK_DATA_EXIST Then
    '--M_部門発注分類選択のデータの取得
        xSql = xSql & " , CASE "
        xSql = xSql & " WHEN M_部門発注分類選択_表示ﾌﾗｸﾞ.企業CD IS NULL "
        xSql = xSql & " THEN 0"
        xSql = xSql & " ELSE 1"
        xSql = xSql & " END AS 表示ﾌﾗｸﾞ "
    
    '--M_部門発注分類選択の規定値ﾌﾗｸﾞの取得
        xSql = xSql & " , CASE WHEN M_部門発注分類選択_規定値ﾌﾗｸﾞ.企業CD IS NULL "
        xSql = xSql & " THEN 0"
        xSql = xSql & " ELSE M_部門発注分類選択_規定値ﾌﾗｸﾞ.規定値ﾌﾗｸﾞ "
        xSql = xSql & " END AS 規定値ﾌﾗｸﾞ " 
    End If

    xSql = xSql & ",? AS ﾕｰｻﾞID "
        Call rParameterList.AddVarchar(apstrLogonUserId,8)	    'ﾕｰｻﾞID…Varchar(8)
    xSql = xSql & ",? AS 更新日 "
        Call rParameterList.AddVarchar(xstrSystemdate,19)	    '更新日…Varchar(19)
    
    xSql = xSql & " FROM "
    xSql = xSql & " M_部門 "
    
    xSql = xSql & " INNER JOIN M_店舗 "
    xSql = xSql & " ON "
    xSql = xSql & " M_店舗.企業CD = M_部門.企業CD "
    xSql = xSql & " AND "
    xSql = xSql & " M_店舗.店舗CD = M_部門.店舗CD "
    '※本部ログイン時
    If apstrwkComType = CON_HONBU Then    
        If xintTourokuMode = P_CON_TOUROKU_LAYER_OPEN_MODE_SHINKI or xintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI Then
            '--業態発注分類の場合は業態コードで店舗を絞込
            If xintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI Then
                xSql = xSql & " AND "
                xSql = xSql & " M_店舗.業態CD = ? "
                    Call rParameterList.AddNumeric(xintGyotaiCD,4,0)	    '業態CD…Numeric(4,0)              
            End If
            '--※新規登録時，業態発注分類更新時は店舗Indexで店舗を指定            
            xSql = xSql & " INNER JOIN("
	        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenday, "0", xstrTenpo, rParameterList)
            xSql = xSql & " ) WK_選択店舗 "
            xSql = xSql & "ON "
            xSql = xSql & " M_部門.企業CD = WK_選択店舗.企業CD "
            xSql = xSql & "AND "
            xSql = xSql & " M_部門.店舗CD = WK_選択店舗.店舗CD "
        End If
    End If
    
    '--M_部門発注分類選択（発注分類初期値用）のJoin
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & "M_部門発注分類選択 AS M_部門発注分類選択_発注分類初期値 "
    xSql = xSql & " ON "
    xSql = xSql & "M_部門.企業CD = M_部門発注分類選択_発注分類初期値.企業CD "
    xSql = xSql & " AND "
    xSql = xSql & "M_部門.店舗CD = M_部門発注分類選択_発注分類初期値.店舗CD "
    xSql = xSql & " AND "
    xSql = xSql & "M_部門.部門CD = M_部門発注分類選択_発注分類初期値.部門CD "
    xSql = xSql & " AND "
    xSql = xSql & "M_部門発注分類選択_発注分類初期値.規定値ﾌﾗｸﾞ = 1 "
            
    xSql = xSql & " LEFT JOIN ( "
    xSql = xSql & " SELECT "
    xSql = xSql & " M_業態発注分類.企業CD "
    xSql = xSql & ",M_業態発注分類.業態CD "
    xSql = xSql & ",M_業態発注分類.発注分類CD "
    xSql = xSql & ",M_業態発注分類.発注分類名称 "
    xSql = xSql & ",M_店舗.店舗CD "
    xSql = xSql & " FROM "
    xSql = xSql & " M_業態発注分類 "
    xSql = xSql & " INNER JOIN "
    xSql = xSql & " M_店舗 "
    xSql = xSql & " ON "
    xSql = xSql & "M_店舗.企業CD = M_業態発注分類.企業CD "
    xSql = xSql & " AND "
    xSql = xSql & "M_店舗.業態CD = M_業態発注分類.業態CD "
    xSql = xSql & " ) AS TEMP_業態発注分類 "
    
    xSql = xSql & " ON "
    xSql = xSql & "M_部門発注分類選択_発注分類初期値.企業CD = TEMP_業態発注分類.企業CD "
    xSql = xSql & " AND "
    xSql = xSql & "M_部門発注分類選択_発注分類初期値.発注分類CD = TEMP_業態発注分類.発注分類CD "
    xSql = xSql & " AND "
    xSql = xSql & "M_部門発注分類選択_発注分類初期値.店舗CD = "& "TEMP_業態発注分類.店舗CD "
 
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & "M_発注分類 "
    xSql = xSql & " ON "
    xSql = xSql & "M_部門発注分類選択_発注分類初期値.企業CD = M_発注分類.企業CD "
    xSql = xSql & " AND "
    xSql = xSql & "M_部門発注分類選択_発注分類初期値.店舗CD = M_発注分類.店舗CD "
    xSql = xSql & " AND "
    xSql = xSql & "M_部門発注分類選択_発注分類初期値.発注分類CD = M_発注分類.発注分類CD "

    
    '▼新規登録時以外
    If xintTourokuMode = P_CON_TOUROKU_LAYER_OPEN_MODE_KOUSHIN Or xTempSave_ExistFlg = P_CON_WK_DATA_EXIST Then
        '--M_部門発注分類選択（表示ﾌﾗｸﾞ用）のJoin
        xSql = xSql & " LEFT JOIN "
        xSql = xSql & "M_部門発注分類選択 AS M_部門発注分類選択_表示ﾌﾗｸﾞ "
        xSql = xSql & " ON "
        xSql = xSql & "M_部門.企業CD = M_部門発注分類選択_表示ﾌﾗｸﾞ.企業CD "
        xSql = xSql & " AND "
        xSql = xSql & "M_部門.店舗CD = M_部門発注分類選択_表示ﾌﾗｸﾞ.店舗CD "
        xSql = xSql & " AND "
        xSql = xSql & "M_部門.部門CD = M_部門発注分類選択_表示ﾌﾗｸﾞ.部門CD "
        xSql = xSql & " AND "
        xSql = xSql & "M_部門発注分類選択_表示ﾌﾗｸﾞ.発注分類CD = ? "
            Call rParameterList.AddNumeric(xintHacchuBunruiCD,4,0)	    '発注分類CD…Numeric(4,0)
        xSql = xSql & " AND "
        xSql = xSql & "M_部門発注分類選択_表示ﾌﾗｸﾞ.業店判断ﾌﾗｸﾞ = ? "
            Call rParameterList.AddNumeric(xintHacchuBunruiTanni,1,0)	    '業店判断ﾌﾗｸﾞ…Numeric(1,0)  
        '--M_部門発注分類選択（規定値ﾌﾗｸﾞ用）のJoin        
        xSql = xSql & " LEFT JOIN "
        xSql = xSql & "M_部門発注分類選択 AS M_部門発注分類選択_規定値ﾌﾗｸﾞ "
        xSql = xSql & " ON "
        xSql = xSql & "M_部門.企業CD = M_部門発注分類選択_規定値ﾌﾗｸﾞ.企業CD "
        xSql = xSql & " AND "
        xSql = xSql & "M_部門.店舗CD = M_部門発注分類選択_規定値ﾌﾗｸﾞ.店舗CD "
        xSql = xSql & " AND "
        xSql = xSql & "M_部門.部門CD = M_部門発注分類選択_規定値ﾌﾗｸﾞ.部門CD "
        xSql = xSql & " AND "
        xSql = xSql & "M_部門発注分類選択_規定値ﾌﾗｸﾞ.発注分類CD = ? "        
            Call rParameterList.AddNumeric(xintHacchuBunruiCD,4,0)	    '発注分類CD…Numeric(4,0)
        xSql = xSql & " AND "
        xSql = xSql & "M_部門発注分類選択_規定値ﾌﾗｸﾞ.業店判断ﾌﾗｸﾞ = ? "
            Call rParameterList.AddNumeric(xintHacchuBunruiTanni,1,0)	    '業店判断ﾌﾗｸﾞ…Numeric(1,0)          
    End If
    
    xSql = xSql & " WHERE "
    xSql = xSql & " M_部門.企業CD = ? "
        Call rParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
    '※本部ログイン時
    If apstrwkComType = CON_HONBU Then
        If xintTourokuMode = P_CON_TOUROKU_LAYER_OPEN_MODE_KOUSHIN And xintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO Then
        '--※店舗発注分類更新時は店舗コードで店舗を指定
            xSql = xSql & " AND "
            xSql = xSql & " M_部門.店舗CD = ? "
                Call rParameterList.AddNumeric(xstrTenpo,4,0)	'店舗CD…Numeric(4,0) 
        End If
    '※店舗ログイン時
    Else
        xSql = xSql & " AND "
        xSql = xSql & " M_部門.店舗CD = ? "
            Call rParameterList.AddNumeric(apintLogonTenpoCd,4,0)	'ﾛｸﾞｵﾝ店舗CD…Numeric(4,0)
    End If 
    
    '▼部門CDの入力がある場合
    If xstrInputCD_From <> "" Or xintInputCD_To <> 0 Then                      
        Select Case xintInputKbn
        Case P_CON_INPUT_SHITEI_VALUE
        '--*値指定の場合
            xSql = xSql & " AND "
            xSql = xSql & "M_部門.部門CD = ? "
                Call rParameterList.AddNumeric(xstrInputCD_From,4,0)	'部門CD…Numeric(4,0)
        Case P_CON_INPUT_SHITEI_MULTI
        '--*複数指定の場合
            xSql = xSql & " AND "
            xSql = xSql & "M_部門.部門CD in ( "
                For xIdx = 0 To Ubound(xarrInputCD)-1
	                'パラメータ入力用に値をセット
	                xVal = CInt(xarrInputCD(xIdx))
	                xSql = xSql & "?,"
	                    Call rParameterList.AddNumeric(xVal,4,0)	'部門CD…Numeric(4,0)    
	            Next
	        xVal = CInt(xarrInputCD(xIdx))
	        xSql = xSql & "?) "
	            Call rParameterList.AddNumeric(xVal,4,0)	'部門CD…Numeric(4,0)    
        
        Case P_CON_INPUT_SHITEI_FRONTMATCH
        '--*前方一致の場合
            xSql = xSql & " AND "
            xSql = xSql & "M_部門.部門CD like ? "
                Call rParameterList.AddVarchar(xstrInputCD_From & "%",5)	'部門CD…Varchar(5)    
        
        Case P_CON_INPUT_SHITEI_RANGE
        '--*範囲指定の場合
            If xstrInputCD_From <> "" Then
                xSql = xSql & " AND "
                xSql = xSql & "M_部門.部門CD >= ? "
                    Call rParameterList.AddNumeric(xstrInputCD_From,4,0)	'部門CD…Numeric(4,0)    
            End If
            If xintInputCD_To <> 0 Then
                xSql = xSql & " AND "
                xSql = xSql & "M_部門.部門CD <= ? "
                    Call rParameterList.AddNumeric(xintInputCD_To,4,0)	'部門CD…Numeric(4,0)    
            End If
        End Select
   
    End If
    
    '▼部門名称の入力がある場合
    If xstrInputNM <> "" Then
        xSql = xSql & " AND "
        xSql = xSql & "M_部門.部門名称 like ? "
            Call rParameterList.AddVarchar("%" & xstrInputNM & "%",52)	'部門名称…Varchar(52)
    End If
    
    afCreateSearchSql_BumonDispMaster = xSql

End Function   

Function afCreateSearchSql_BumonDispWkTbl(ByRef rParameterList)
'************************************************************************
'*  関数名      : Sub asCreateSearchSql_BumonDispWkTbl()
'*  機能概要    : WM_部門発注分類選択_一時保存検索SQLの作成
'*  引数        : ByRef rParameterList : ﾊﾟﾗｰﾒｰﾀリスト(OUT)
'*  戻り値　　	: SQL文
'*  備考        :
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'************************************************************************
    Dim xSql
    Dim xIdx
    Dim xVal
    

    xSql = " SELECT "
    xSql = xSql & " TMP_一時保存.SESSIONID "
    xSql = xSql & ",TMP_一時保存.作成日時 "
    xSql = xSql & ",TMP_一時保存.企業CD "
    xSql = xSql & ",TMP_一時保存.店舗CD "
    xSql = xSql & ",TMP_一時保存.店舗名称 "
    xSql = xSql & ",TMP_一時保存.部門CD "
    xSql = xSql & ",TMP_一時保存.部門名称 "
    xSql = xSql & ",TMP_一時保存.発注分類CD "
    xSql = xSql & ",TMP_一時保存.業店判断ﾌﾗｸﾞ "
    xSql = xSql & ",TMP_一時保存.現在の発注分類初期値 "
    xSql = xSql & ",TMP_一時保存.表示ﾌﾗｸﾞ "
    xSql = xSql & ",TMP_一時保存.規定値ﾌﾗｸﾞ "
    xSql = xSql & ",TMP_一時保存.ﾕｰｻﾞID "
    xSql = xSql & ",TMP_一時保存.更新日付 "
    xSql = xSql & " FROM "
    xSql = xSql & "   WM_部門発注分類選択_一時保存 AS TMP_一時保存 "
    '※本部ログイン時
    If apstrwkComType = CON_HONBU Then
    '--※新規登録時，業態発注分類更新時は店舗Indexで店舗を指定
        If xintTourokuMode = P_CON_TOUROKU_LAYER_OPEN_MODE_SHINKI or xintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI Then
            xSql = xSql & " INNER JOIN("
	        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenday, "0", xstrTenpo, rParameterList)
            xSql = xSql & " ) WK_選択店舗 "
            xSql = xSql & "ON "
            xSql = xSql & " TMP_一時保存.企業CD = WK_選択店舗.企業CD "
            xSql = xSql & "AND "
            xSql = xSql & " TMP_一時保存.店舗CD = WK_選択店舗.店舗CD "
        End If
    End If
    xSql = xSql & " WHERE "
    xSql = xSql & "   TMP_一時保存.SESSIONID = ? "
        Call rParameterList.AddVarchar(apstrSessionID,20)	    'SESSIONID…Varchar(20)
    xSql = xSql & "   AND TMP_一時保存.作成日時 = ? "
        Call rParameterList.AddVarchar(apstrInitialTime,19)	    '作成日時…Varchar(19)
    xSql = xSql & "   AND TMP_一時保存.企業CD = ? "
        Call rParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8, 0)
    
    '▼仕入先CDの入力がある場合
    If xstrInputCD_From <> "" Or xintInputCD_To <> 0 Then                      
        Select Case xintInputKbn
        Case P_CON_INPUT_SHITEI_VALUE
        '--*値指定の場合
            xSql = xSql & " AND "
            xSql = xSql & "TMP_一時保存.部門CD = ? "
                Call rParameterList.AddNumeric(xstrInputCD_From,8,0)	'部門CD…Numeric(8,0)    
        Case P_CON_INPUT_SHITEI_MULTI
        '--*複数指定の場合
            xSql = xSql & " AND "
            xSql = xSql & "TMP_一時保存.部門CD in ( "
                For xIdx = 0 To Ubound(xarrInputCD)-1
	                'パラメータ入力用に値をセット
	                xVal = CLng(xarrInputCD(xIdx))
	                xSql = xSql & "?,"
	                    Call rParameterList.AddNumeric(xVal,8,0)	'部門CD…Numeric(8,0)
	            Next
	        xVal = CLng(xarrInputCD(xIdx))
	        xSql = xSql & "?) "
	            Call rParameterList.AddNumeric(xVal,8,0)	'部門CD…Numeric(8,0) 
        Case P_CON_INPUT_SHITEI_FRONTMATCH
        '--*前方一致の場合
            xSql = xSql & " AND "
            xSql = xSql & "TMP_一時保存.部門CD like ? "
                Call rParameterList.AddVarchar(xstrInputCD_From & "%",9)	'部門CD…Varchar(9)
        Case P_CON_INPUT_SHITEI_RANGE
        '--*範囲指定の場合
            If xstrInputCD_From <> "" Then
                xSql = xSql & " AND "
                xSql = xSql & "TMP_一時保存.部門CD >= ? "
                    Call rParameterList.AddNumeric(xstrInputCD_From,8,0)	'部門CD…Numeric(8,0)
            End If
            If xintInputCD_To <> 0 Then
                xSql = xSql & " AND "
                xSql = xSql & "TMP_一時保存.部門CD <= ? "
                    Call rParameterList.AddNumeric(xintInputCD_To,8,0)	'部門CD…Numeric(8,0)
            End If
        End Select
   
    End If
    
    '▼仕入先名称の入力がある場合
    If xstrInputNM <> "" Then
        xSql = xSql & " AND "
        xSql = xSql & "TMP_一時保存.部門名称 like ? "
            Call rParameterList.AddVarchar("%" & xstrInputNM & "%",52)	'仕入先名称…Varchar(52)
    End If
    
    afCreateSearchSql_BumonDispWkTbl = xSql 
    
End Function

Function afSetteiLayer_Search_OBCtrl_Shiire()
'************************************************************************
'*  関数名      : Function afSetteiLayer_Search_OBCtrl_Shiire()
'*  機能概要    : 設定レイヤー（OBメンテナンス権限仕入先設定）・検索処理
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'************************************************************************
    Dim xKeyCode
    
    Dim xSql
    Dim xParameterList
    Dim xintCnt
    Dim xIdx
    Dim xVal
    
    
    
    afSetteiLayer_Search_OBCtrl_Shiire = False
    
    
    '--KeyCDの指定
    If xintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI Then
        xKeyCode = xintGyotaiCD
    Else
        xKeyCode = xstrTenpo
    End If
    
    Set xParameterList = New ParameterList
    
    xSql = xSql & " INSERT INTO "
    xSql = xSql & " WM_発注分類制御_仕入先_検索結果 ("
    xSql = xSql & " SESSIONID "
    xSql = xSql & ",作成日時 "
    xSql = xSql & ",企業CD "
    xSql = xSql & ",仕入先CD "
    xSql = xSql & ",仕入先名称 "
    xSql = xSql & ",Key区分 "
    xSql = xSql & ",KeyCD "
    xSql = xSql & ",発注分類CD "
    '▼新規登録時以外
    '--M_発注分類制御_仕入先のOB制御区分,優先順位権限区分の取得
    If xintTourokuMode <> P_CON_TOUROKU_LAYER_OPEN_MODE_SHINKI or xTempSave_ExistFlg = P_CON_WK_DATA_EXIST Then
        xSql = xSql & ",OB制御区分 "
        xSql = xSql & ",優先順位権限区分 "
    End If
    xSql = xSql & ",OBﾒﾝﾃ区分 "
    xSql = xSql & ",ﾕｰｻﾞID "
    xSql = xSql & ",更新日付 ) "
    
    xSql = xSql & " SELECT DISTINCT "
    xSql = xSql & " ? AS SESSIONID "
        Call xParameterList.AddVarchar(apstrSessionID,20)	'SESSIONID…Varchar(20)    
    xSql = xSql & ",? AS 作成日時 "
        Call xParameterList.AddVarchar(apstrInitialTime,19)	    '作成日時…Varchar(19) 
    xSql = xSql & ",? AS 企業CD "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8, 0)
    xSql = xSql & ",M_企業仕入先.仕入先CD "
    xSql = xSql & ",M_仕入先.仕入先名称 "
    xSql = xSql & ",? AS Key区分 "
        Call xParameterList.AddNumeric(xintHacchuBunruiTanni,1,0)	    '発注分類設定単位…Numeric(1,0)
        
    '※本部ログイン時
    If apstrwkComType = CON_HONBU Then
        If xintTourokuMode = P_CON_TOUROKU_LAYER_OPEN_MODE_SHINKI and xintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO Then
            xSql = xSql & ",WK_選択店舗.店舗CD "
        Else
            xSql = xSql & ",? AS KeyCD "
                Call xParameterList.AddNumeric(xKeyCode,4,0)	            '業態CD or 店舗CD…Numeric(4,0)
        End If
    '※店舗ログイン時
    Else
        xSql = xSql & ",? AS KeyCD "
            Call xParameterList.AddNumeric(apintLogonTenpoCd,4,0)	            'ﾛｸﾞｵﾝ店舗CD…Numeric(4,0)
    End If
        
    xSql = xSql & ",? AS 発注分類CD "
        Call xParameterList.AddNumeric(xintHacchuBunruiCD,4,0)	    '発注分類CD…Numeric(4,0)
        
    '▼新規登録時以外
    '--M_発注分類制御_仕入先のOB制御区分,優先順位権限区分の取得
    If xintTourokuMode = P_CON_TOUROKU_LAYER_OPEN_MODE_KOUSHIN Or xTempSave_ExistFlg = P_CON_WK_DATA_EXIST Then
        xSql = xSql & ",TMP_発注分類制御_仕入先.OB制御区分 "
        xSql = xSql & ", CASE WHEN TMP_発注分類制御_仕入先.優先順位権限区分 IS NULL "
        xSql = xSql & " THEN 0 "
        xSql = xSql & " ELSE TMP_発注分類制御_仕入先.優先順位権限区分 "
        xSql = xSql & " END AS 優先順位権限区分 "
    End If
    
    xSql = xSql & ",M_企業仕入先.OBﾒﾝﾃ区分 "
    xSql = xSql & ",? AS ﾕｰｻﾞID "
        Call xParameterList.AddVarchar(apstrLogonUserId,8)	    'ﾕｰｻﾞID…Varchar(8)
    xSql = xSql & ",? AS 更新日 "
        Call xParameterList.AddVarchar(xstrSystemdate,19)	    '更新日…Varchar(19)
    
    xSql = xSql & " FROM "
    xSql = xSql & " M_企業仕入先 "
        
    xSql = xSql & " INNER JOIN "                '※M_企業仕入先にデータがあってもM_仕入先から削除されていることがあるのでINNER JOIN
    xSql = xSql & " M_仕入先 "
    xSql = xSql & " ON "
    xSql = xSql & " M_企業仕入先.仕入先CD = M_仕入先.仕入先CD "
    
    '※本部ログイン時
    If apstrwkComType = CON_HONBU Then
        If xintTourokuMode = P_CON_TOUROKU_LAYER_OPEN_MODE_SHINKI and xintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO Then
            xSql = xSql & " LEFT JOIN("
	        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, "", "0", xKeyCode, xParameterList)
            xSql = xSql & " ) WK_選択店舗 "
            xSql = xSql & "ON "
            xSql = xSql & " M_企業仕入先.企業CD = WK_選択店舗.企業CD "
        End If
    End If
        
    '▼新規登録時以外
    '--M_発注分類制御_仕入先のJoin
    If xintTourokuMode = P_CON_TOUROKU_LAYER_OPEN_MODE_KOUSHIN Or xTempSave_ExistFlg = P_CON_WK_DATA_EXIST Then
        xSql = xSql & " LEFT JOIN ( "
        xSql = xSql & afCreateSubQuery_HacchuBunruiCtrl_Shiiresaki(xTempSave_ExistFlg,xParameterList)
        xSql = xSql & " ) AS TMP_発注分類制御_仕入先 "
        xSql = xSql & " ON M_企業仕入先.企業CD = TMP_発注分類制御_仕入先.企業CD "
        xSql = xSql & " AND M_企業仕入先.仕入先CD = TMP_発注分類制御_仕入先.仕入先CD "
    End If
        
    
    '▼M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用フラグ_仕入先 = 1 の場合→表示仕入先を発注分類選択に存在する仕入先で絞り込み
    'If xintHBDispFlg_Shiiresaki = 1 Then
    '    xSql = xSql & " LEFT JOIN ( "
    '    xSql = xSql & afCreateSubQuery_HacchuBunruiSelect(xHBSelect_TempExistFlg,xParameterList)
    '    xSql = xSql & " ) AS TMP_発注分類選択 "
    '    xSql = xSql & " ON M_企業仕入先.企業CD = TMP_発注分類選択.企業CD "
    '    xSql = xSql & " AND M_企業仕入先.仕入先CD = TMP_発注分類選択.仕入先CD "        
    'End If
    
    '-----14/6/6---------------------------------------------------------------------------------------------------    
    xSql = xSql & " INNER JOIN M_店舗仕入先選択 "
    xSql = xSql & " ON M_企業仕入先.企業CD = M_店舗仕入先選択.企業CD "
    xSql = xSql & " AND M_企業仕入先.仕入先CD = M_店舗仕入先選択.仕入先CD "
	xSql = xSql & " AND M_店舗仕入先選択.店舗CD = ? "
	Call xParameterList.AddNumeric(xKeyCode,4,0)	            '店舗CD…Numeric(4,0)
	'--------------------------------------------------------------------------------------------------------------
	
    xSql = xSql & " WHERE "
    xSql = xSql & " M_企業仕入先.企業CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
    
        
    '▼仕入先CDの入力がある場合
    If xstrInputCD_From <> "" Or xintInputCD_To <> 0 Then                      
        Select Case xintInputKbn
         
        '--値指定の場合
        Case P_CON_INPUT_SHITEI_VALUE
            xSql = xSql & " AND "
            xSql = xSql & "M_企業仕入先.仕入先CD = ? "
                Call xParameterList.AddNumeric(xstrInputCD_From,8,0)	'仕入先CD…Numeric(8,0)    
           
        '--複数指定の場合
        Case P_CON_INPUT_SHITEI_MULTI
            xSql = xSql & " AND "
            xSql = xSql & "M_企業仕入先.仕入先CD in ( "
                For xIdx = 0 To Ubound(xarrInputCD)-1
	                'パラメータ入力用に値をセット
	                xVal = CLng(xarrInputCD(xIdx))
	                xSql = xSql & "?,"
	                    Call xParameterList.AddNumeric(xVal,8,0)	'仕入先CD…Numeric(8,0)
	            Next
	        xVal = CLng(xarrInputCD(xIdx))
	        xSql = xSql & "?) "
	            Call xParameterList.AddNumeric(xVal,8,0)	'仕入先CD…Numeric(8,0) 
           
        '--前方一致の場合
        Case P_CON_INPUT_SHITEI_FRONTMATCH
            xSql = xSql & " AND "
            xSql = xSql & "M_企業仕入先.仕入先CD like ? "
                Call xParameterList.AddVarchar(xstrInputCD_From & "%",9)	'仕入先CD…Varchar(9)
            
        '--範囲指定の場合
        Case P_CON_INPUT_SHITEI_RANGE
            If xstrInputCD_From <> "" Then
                xSql = xSql & " AND "
                xSql = xSql & "M_企業仕入先.仕入先CD >= ? "
                    Call xParameterList.AddNumeric(xstrInputCD_From,8,0)	'仕入先CD…Numeric(8,0)
            End If
            If xintInputCD_To <> 0 Then
                xSql = xSql & " AND "
                xSql = xSql & "M_企業仕入先.仕入先CD <= ? "
                    Call xParameterList.AddNumeric(xintInputCD_To,8,0)	'仕入先CD…Numeric(8,0)
            End If
        End Select
       
    End If
        
    '▼仕入先名称の入力がある場合
    If xstrInputNM <> "" Then
        xSql = xSql & " AND "
        xSql = xSql & "M_仕入先.仕入先名称 like ? "
            Call xParameterList.AddVarchar("%" & xstrInputNM & "%",52)	'仕入先名称…Varchar(52)
    End If
    
    '▼制御区分の指定がある場合
    If Not (xintShiireCtrl_AddDelete = 1 And xintShiireCtrl_AddOnly = 1 And xintShiireCtrl_Unavailable = 1) Then
        xSql = xSql & " AND ("
        If xintShiireCtrl_AddDelete = 1 Then
            xSql = xSql & " ("
            xSql = xSql & " M_企業仕入先.OBﾒﾝﾃ区分 = " & P_CON_OBMAINTENANCE_ENABLED
            xSql = xSql & " OR ("
            xSql = xSql & " M_企業仕入先.OBﾒﾝﾃ区分 = " & P_CON_OBMAINTENANCE_LIMITED
            xSql = xSql & " AND "
             xSql = xSql & "(TMP_発注分類制御_仕入先.OB制御区分 Is Null "
            xSql = xSql & " OR "
            xSql = xSql & "TMP_発注分類制御_仕入先.OB制御区分 = " & P_CON_OBCONTROL_SHIIRE_UNLIMITED & ")"
            xSql = xSql & " ) "
            xSql = xSql & " ) "
        End If
        If xintShiireCtrl_AddOnly = 1 Then
            If xintShiireCtrl_AddDelete = 1 Then
                xSql = xSql & " OR "
            End If
            xSql = xSql & " ("
            xSql = xSql & " M_企業仕入先.OBﾒﾝﾃ区分 = " & P_CON_OBMAINTENANCE_LIMITED
            xSql = xSql & " AND "
            xSql = xSql & "TMP_発注分類制御_仕入先.OB制御区分 = " & P_CON_OBCONTROL_SHIIRE_ADD_ONLY
            xSql = xSql & " ) "
        End If
        If xintShiireCtrl_Unavailable = 1 Then
            If xintShiireCtrl_AddDelete = 1 or xintShiireCtrl_AddOnly = 1 Then
                xSql = xSql & " OR "
            End If
            xSql = xSql & " ("
            xSql = xSql & " M_企業仕入先.OBﾒﾝﾃ区分 = " & P_CON_OBMAINTENANCE_DISABLED
            xSql = xSql & " OR ("
            xSql = xSql & "  M_企業仕入先.OBﾒﾝﾃ区分 = " & P_CON_OBMAINTENANCE_LIMITED
            xSql = xSql & "  AND "
            xSql = xSql & "  TMP_発注分類制御_仕入先.OB制御区分 = " & P_CON_OBCONTROL_SHIIRE_UNAVAIRABLE 
            xSql = xSql & "  ) "
            xSql = xSql & " ) "
        End If
        xSql = xSql & " ) "
    End If
    
    
    xSql = xSql & " ORDER BY "
    xSql = xSql & " M_企業仕入先.仕入先CD"
    
    If Not cfExecSql_Param(xSql,xParameterList,xintCnt,"afSetteiLayer_Search_OBCtrl_Shiire(settei_layer_ajax.asp)",apstrLogName,apblnConst_DebugMode) Then 
	    Set xParameterList = Nothing
	    xintSettei = P_CON_LAYER_PROC_ERROR
	    Exit Function
	End If
    
    Set xParameterList = Nothing       
    
    afSetteiLayer_Search_OBCtrl_Shiire = True
End Function

Function afCreateSubQuery_HacchuBunruiCtrl_Shiiresaki(ByVal vTempSaveFlg, ByRef rParameterList)
'************************************************************************
'*  関数名      : Function afCreateSubQuery_HacchuBunruiCtrl_Shiiresaki()
'*  機能概要    : M_発注分類制御_仕入先のサブクエリを生成
'*  引数        : ByVal vTempSaveFlg : 一時保存データの有無 (IN)
'*              : ByRef rParameterList : ﾊﾟﾗｰﾒｰﾀリスト(OUT)
'*  戻り値　　	: SQL文
'*  備考        : 
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'************************************************************************
    Dim xSql
    Dim xIdx
    Dim xVal
    
    xSql = " SELECT "
    If vTempSaveFlg = P_CON_WK_DATA_EXIST Then
        xSql = xSql & "   WM_発注分類制御_仕入先_一時保存.企業CD "
        xSql = xSql & "   , WM_発注分類制御_仕入先_一時保存.仕入先CD "
        xSql = xSql & "   , WM_発注分類制御_仕入先_一時保存.Key区分 "
        xSql = xSql & "   , WM_発注分類制御_仕入先_一時保存.KeyCD "
        xSql = xSql & "   , WM_発注分類制御_仕入先_一時保存.発注分類CD "
        xSql = xSql & "   , WM_発注分類制御_仕入先_一時保存.OB制御区分 "
        xSql = xSql & "   , WM_発注分類制御_仕入先_一時保存.優先順位権限区分  "
        xSql = xSql & " FROM "
        xSql = xSql & "   WM_発注分類制御_仕入先_一時保存  "
        xSql = xSql & " WHERE "
        xSql = xSql & "   WM_発注分類制御_仕入先_一時保存.SESSIONID = ? "
            Call rParameterList.AddVarchar(apstrSessionID,20)	    'SESSIONID…Varchar(20)
        xSql = xSql & "   AND WM_発注分類制御_仕入先_一時保存.作成日時 = ? "
            Call rParameterList.AddVarchar(apstrInitialTime,19)	    '作成日時…Varchar(19) 
        xSql = xSql & "   AND WM_発注分類制御_仕入先_一時保存.企業CD = ? "
            Call rParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
        
        xSql = xSql & " UNION (  "
        xSql = xSql & "   SELECT "
    End If
    xSql = xSql & "     M_発注分類制御_仕入先.企業CD "
    xSql = xSql & "     , M_発注分類制御_仕入先.仕入先CD "
    xSql = xSql & "     , M_発注分類制御_仕入先.Key区分 "
    xSql = xSql & "     , M_発注分類制御_仕入先.KeyCD "
    xSql = xSql & "     , M_発注分類制御_仕入先.発注分類CD "
    xSql = xSql & "     , M_発注分類制御_仕入先.OB制御区分 "
    xSql = xSql & "     , M_発注分類制御_仕入先.優先順位権限区分  "
    xSql = xSql & "   FROM "
    xSql = xSql & "     M_発注分類制御_仕入先  "
    xSql = xSql & "   WHERE "
    xSql = xSql & "     M_発注分類制御_仕入先.企業CD = ? "
        Call rParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	    '企業CD…Numeric(8,0)
    xSql = xSql & "     AND M_発注分類制御_仕入先.発注分類CD = ? "
        Call rParameterList.AddNumeric(xintHacchuBunruiCD,4,0)	    '発注分類CD…Numeric(4,0)
    xSql = xSql & "     AND M_発注分類制御_仕入先.Key区分 = ? "
        Call rParameterList.AddNumeric(xintHacchuBunruiTanni,1,0)	'Key区分…Numeric(1,0)
    xSql = xSql & "     AND M_発注分類制御_仕入先.KeyCD = ? "
        If apstrwkComType = CON_HONBU Then
        '--*本部ログイン時
            Call rParameterList.AddNumeric(cfIIf(xintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI, xintGyotaiCD, xstrTenpo),4,0)	'KeyCD…Numeric(4,0)
        Else
        '--*店舗ログイン時
            Call rParameterList.AddNumeric(apintLogonTenpoCd,4,0)	'KeyCD…Numeric(4,0)
        End If
    If vTempSaveFlg = P_CON_WK_DATA_EXIST Then
        xSql = xSql & "     AND NOT EXISTS(  "
        xSql = xSql & "       SELECT "
        xSql = xSql & "         *  "
        xSql = xSql & "       FROM "
        xSql = xSql & "         WM_発注分類制御_仕入先_一時保存  "
        xSql = xSql & "       WHERE "
        xSql = xSql & "         WM_発注分類制御_仕入先_一時保存.SESSIONID = ? "
            Call rParameterList.AddVarchar(apstrSessionID,20)	    'SESSIONID…Varchar(20)
        xSql = xSql & "         AND WM_発注分類制御_仕入先_一時保存.作成日時 = ? "
            Call rParameterList.AddVarchar(apstrInitialTime,19)	    '作成日時…Varchar(19) 
        xSql = xSql & "         AND M_発注分類制御_仕入先.企業CD = WM_発注分類制御_仕入先_一時保存.企業CD  "
        xSql = xSql & "         AND M_発注分類制御_仕入先.仕入先CD = WM_発注分類制御_仕入先_一時保存.仕入先CD  "
        xSql = xSql & "         AND M_発注分類制御_仕入先.Key区分 = WM_発注分類制御_仕入先_一時保存.Key区分 "
        xSql = xSql & "         AND M_発注分類制御_仕入先.KeyCD = WM_発注分類制御_仕入先_一時保存.KeyCD  "
        xSql = xSql & "         AND M_発注分類制御_仕入先.発注分類CD = WM_発注分類制御_仕入先_一時保存.発注分類CD  "
        
        xSql = xSql & "     ) "
        xSql = xSql & " ) "
    End If
    
    
    afCreateSubQuery_HacchuBunruiCtrl_Shiiresaki = xSql
    
End Function

Function afCreateSubQuery_HacchuBunruiSelect(ByVal vTempSaveFlg, ByRef rParameterList)
'************************************************************************
'*  関数名      : Function afCreateSubQuery_HacchuBunruiSelect()
'*  機能概要    : M_発注分類選択のサブクエリを生成
'*  引数        : ByVal vTempSaveFlg : 一時保存データの有無 (IN)
'*              : ByRef rParameterList : ﾊﾟﾗｰﾒｰﾀリスト(OUT)
'*  戻り値　　	: SQL文
'*  備考        : OBメンテナンス権限仕入先設定レイヤー検索時の絞り込みに使用
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'************************************************************************
    Dim xSql
    Dim xIdx
    Dim xVal
    
    
    xSql = " SELECT "
    If vTempSaveFlg = P_CON_WK_DATA_EXIST Then
        xSql = xSql & " WM_発注分類選択_一時保存.企業CD "
        xSql = xSql & " , WM_発注分類選択_一時保存.仕入先CD  "
        xSql = xSql & " FROM "
        xSql = xSql & "   WM_発注分類選択_一時保存  "
        xSql = xSql & " WHERE "
        xSql = xSql & "   WM_発注分類選択_一時保存.SESSIONID = ? "
            Call rParameterList.AddVarchar(apstrSessionID,20)	'SESSIONID…Varchar(20)
        xSql = xSql & "   AND WM_発注分類選択_一時保存.作成日時 = ? "
            Call rParameterList.AddVarchar(apstrInitialTime,19)	    '作成日時…Varchar(19) 
        xSql = xSql & "   AND WM_発注分類選択_一時保存.表示ﾌﾗｸﾞ = 1  "
        
        xSql = xSql & " UNION (  "
        xSql = xSql & " SELECT "
    End If
    
    xSql = xSql & "   M_発注分類選択.企業CD "
    xSql = xSql & "   , M_発注分類選択.仕入先CD  "
    xSql = xSql & " FROM "
    xSql = xSql & "   M_発注分類選択  "
    If xintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI Then
        xSql = xSql & " INNER JOIN M_店舗 "
        xSql = xSql & " ON M_発注分類選択.企業CD = M_店舗.企業CD "
        xSql = xSql & " AND M_発注分類選択.店舗CD = M_店舗.店舗CD "
        xSql = xSql & " AND M_店舗.業態CD = ? "
            Call rParameterList.AddNumeric(xintGyotaiCD,4,0)	    '業態CD…Numeric(4,0)
    End If
    xSql = xSql & " WHERE "
    xSql = xSql & "   M_発注分類選択.企業CD = ? "
        Call rParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
    If xintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO Then
        xSql = xSql & "   AND M_発注分類選択.店舗CD = ? "
        If apstrwkComType = CON_HONBU Then
        '--*本部ログイン時
            Call rParameterList.AddNumeric(xstrTenpo,4,0)	        '店舗CD…Numeric(4,0)
        Else
        '--*店舗ログイン時
            Call rParameterList.AddNumeric(apintLogonTenpoCd,4,0)	'KeyCD…Numeric(4,0)
        End If
    End If
    xSql = xSql & "   AND M_発注分類選択.発注分類CD = ? "
        Call rParameterList.AddNumeric(xintHacchuBunruiCD,4,0)	    '発注分類CD…Numeric(4,0)
    xSql = xSql & "   AND M_発注分類選択.業店判断ﾌﾗｸﾞ = ? "
        Call rParameterList.AddNumeric(xintHacchuBunruiTanni,1,0)	'業店判断ﾌﾗｸﾞ…Numeric(1,0)
    If vTempSaveFlg = P_CON_WK_DATA_EXIST Then
        xSql = xSql & "   AND NOT EXISTS(  "
        xSql = xSql & "     SELECT "
        xSql = xSql & "       *  "
        xSql = xSql & "     FROM "
        xSql = xSql & "       WM_発注分類選択_一時保存  "
        xSql = xSql & "     WHERE "
        xSql = xSql & "       WM_発注分類選択_一時保存.SESSIONID = ? "
            Call rParameterList.AddVarchar(apstrSessionID,20)	    'SESSIONID…Varchar(20)    
        xSql = xSql & "       AND WM_発注分類選択_一時保存.作成日時 = ? "
            Call rParameterList.AddVarchar(apstrInitialTime,19)	    '作成日時…Varchar(19) 
        xSql = xSql & "       AND M_発注分類選択.企業CD = WM_発注分類選択_一時保存.企業CD  "
        xSql = xSql & "       AND M_発注分類選択.店舗CD = WM_発注分類選択_一時保存.店舗CD  "
        xSql = xSql & "       AND M_発注分類選択.仕入先CD = WM_発注分類選択_一時保存.仕入先CD  "
        xSql = xSql & "       AND M_発注分類選択.発注分類CD = WM_発注分類選択_一時保存.発注分類CD  "
        xSql = xSql & "       AND M_発注分類選択.業店判断ﾌﾗｸﾞ = WM_発注分類選択_一時保存.業店判断ﾌﾗｸﾞ "
        xSql = xSql & "   ) "
        xSql = xSql & " ) "
    End If
    
    afCreateSubQuery_HacchuBunruiSelect = xSql
    
End Function

Function afSetteiLayer_WkUpdate_Shiire()
'**********************************************************************************************************
'*  関数名      : Function afSetteiLayer_WkUpdate_Shiire()
'*  機能概要    : 設定レイヤー（仕入先別表示制御）・検索結果ワークテーブルの更新（ページ遷移，一時保存時）
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'**********************************************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xIdx
    Dim xintCnt
    
    afSetteiLayer_WkUpdate_Shiire = False
    
    For xIdx = 0 To UBound(xstrTenpoCDTbl)
    
        Set xParameterList = New ParameterList
        
        xSql = " UPDATE "
        xSql = xSql & " WM_発注分類選択_検索結果 "
        
        xSql = xSql & " SET "
        xSql = xSql & " WM_発注分類選択_検索結果.表示ﾌﾗｸﾞ = ? "
            Call xParameterList.AddNumeric(xstrDispFlgTbl(xIdx),1,0)	'表示ﾌﾗｸﾞ…Numeric(1,0)
        xSql = xSql & ",WM_発注分類選択_検索結果.規定値ﾌﾗｸﾞ = ? "
            Call xParameterList.AddNumeric(xstrDefaultFlgTbl(xIdx),1,0)	'規定値ﾌﾗｸﾞ…Numeric(1,0)
        xSql = xSql & ",WM_発注分類選択_検索結果.ﾕｰｻﾞID = ? "
            Call xParameterList.AddVarchar(apstrLogonUserId,8)	    'ﾕｰｻﾞID…Varchar(8)
        xSql = xSql & ",WM_発注分類選択_検索結果.更新日付 = ? "
            Call xParameterList.AddVarchar(xstrSystemdate,19)	    '更新日…Varchar(19)
        
        xSql = xSql & " WHERE "
        xSql = xSql & " WM_発注分類選択_検索結果.SESSIONID = ? "
            Call xParameterList.AddVarchar(apstrSessionID,20)	'SESSIONID…Varchar(20)    
        xSql = xSql & " AND "
        xSql = xSql & " WM_発注分類選択_検索結果.作成日時 = ? "
            Call xParameterList.AddVarchar(apstrInitialTime,19)	    '作成日時…Varchar(19) 
        xSql = xSql & " AND "
        xSql = xSql & " WM_発注分類選択_検索結果.企業CD = ? "
            Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
        xSql = xSql & " AND "
        xSql = xSql & " WM_発注分類選択_検索結果.店舗CD = ? "
            Call xParameterList.AddNumeric(xstrTenpoCDTbl(xIdx),4,0)	'店舗CD…Numeric(4,0)
        xSql = xSql & " AND "
        xSql = xSql & " WM_発注分類選択_検索結果.仕入先CD = ? "
            Call xParameterList.AddNumeric(xstrColmnCDTbl(xIdx),8,0)	'仕入先CD…Numeric(8,0)
        xSql = xSql & " AND "
        xSql = xSql & " WM_発注分類選択_検索結果.発注分類CD = ? "
            Call xParameterList.AddNumeric(xintHacchuBunruiCD,4,0)	    '発注分類CD…Numeric(4,0)   
        xSql = xSql & " AND "
        xSql = xSql & " WM_発注分類選択_検索結果.業店判断ﾌﾗｸﾞ = ? "
            Call xParameterList.AddNumeric(xintHacchuBunruiTanni,1,0)	    '業店判断ﾌﾗｸﾞ…Numeric(1,0)  
        
        If Not cfExecSql_Param(xSql,xParameterList,xintCnt,"afSetteiLayer_WkUpdate_Shiire(settei_layer_ajax.asp)",apstrLogName,apblnConst_DebugMode) Then 
	        Set xParameterList = Nothing
	        xintSettei = P_CON_LAYER_PROC_ERROR
	        Exit Function
	    End If
        
        If xintCnt = 0 Then
            Set xParameterList = Nothing
            xintSettei = P_CON_LAYER_PROC_NONE
            Exit Function
        End If       
        
        Set xParameterList = Nothing
        
    Next
    
    afSetteiLayer_WkUpdate_Shiire = True
    
End Function

Function afSetteiLayer_WkUpdate_Bumon()
'**********************************************************************************************************
'*  関数名      : Function afSetteiLayer_WkUpdate_Bumon()
'*  機能概要    : 設定レイヤー（部門別表示制御）・検索結果ワークテーブルの更新（ページ遷移，一時保存時）
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'**********************************************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xIdx
    Dim xintCnt
    
    afSetteiLayer_WkUpdate_Bumon = False
    
    For xIdx = 0 To UBound(xstrTenpoCDTbl)
    
        Set xParameterList = New ParameterList
        
        xSql = " UPDATE "
        xSql = xSql & " WM_部門発注分類選択_検索結果 "
        
        xSql = xSql & " SET "
        xSql = xSql & " WM_部門発注分類選択_検索結果.表示ﾌﾗｸﾞ = ? "
            Call xParameterList.AddNumeric(xstrDispFlgTbl(xIdx),1,0)	'表示ﾌﾗｸﾞ…Numeric(1,0)
        xSql = xSql & ",WM_部門発注分類選択_検索結果.規定値ﾌﾗｸﾞ = ? "
            Call xParameterList.AddNumeric(xstrDefaultFlgTbl(xIdx),1,0)	'規定値ﾌﾗｸﾞ…Numeric(1,0)
        xSql = xSql & ",WM_部門発注分類選択_検索結果.ﾕｰｻﾞID = ? "
            Call xParameterList.AddVarchar(apstrLogonUserId,8)	    'ﾕｰｻﾞID…Varchar(8)
        xSql = xSql & ",WM_部門発注分類選択_検索結果.更新日付 = ? "
            Call xParameterList.AddVarchar(xstrSystemdate,19)	    '更新日…Varchar(19)
        
        xSql = xSql & " WHERE "
        xSql = xSql & " WM_部門発注分類選択_検索結果.SESSIONID = ? "
            Call xParameterList.AddVarchar(apstrSessionID,20)	'SESSIONID…Varchar(20)    
        xSql = xSql & " AND "
        xSql = xSql & " WM_部門発注分類選択_検索結果.作成日時 = ? "
            Call xParameterList.AddVarchar(apstrInitialTime,19)	    '作成日時…Varchar(19) 
        xSql = xSql & " AND "
        xSql = xSql & " WM_部門発注分類選択_検索結果.企業CD = ? "
            Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8,0)
        xSql = xSql & " AND "
        xSql = xSql & " WM_部門発注分類選択_検索結果.店舗CD = ? "
            Call xParameterList.AddNumeric(xstrTenpoCDTbl(xIdx),4,0)	'店舗CD…Numeric(4,0)
        xSql = xSql & " AND "
        xSql = xSql & " WM_部門発注分類選択_検索結果.部門CD = ? "
            Call xParameterList.AddNumeric(xstrColmnCDTbl(xIdx),8,0)	'仕入先CD…Numeric(8,0)
        xSql = xSql & " AND "
        xSql = xSql & " WM_部門発注分類選択_検索結果.発注分類CD = ? "
            Call xParameterList.AddNumeric(xintHacchuBunruiCD,4,0)	    '発注分類CD…Numeric(4,0)   
        xSql = xSql & " AND "
        xSql = xSql & " WM_部門発注分類選択_検索結果.業店判断ﾌﾗｸﾞ = ? "
            Call xParameterList.AddNumeric(xintHacchuBunruiTanni,1,0)	    '業店判断ﾌﾗｸﾞ…Numeric(1,0)  
        
        If Not cfExecSql_Param(xSql,xParameterList,xintCnt,"afSetteiLayer_WkUpdate_Bumon(settei_layer_ajax.asp)",apstrLogName,apblnConst_DebugMode) Then 
	        Set xParameterList = Nothing
	        xintSettei = P_CON_LAYER_PROC_ERROR
	        Exit Function
	    End If
        
        If xintCnt = 0 Then
            Set xParameterList = Nothing
            xintSettei = P_CON_LAYER_PROC_NONE
            Exit Function
        End If       
        
        Set xParameterList = Nothing
        
    Next
    
    afSetteiLayer_WkUpdate_Bumon = True
    
End Function

Function afSetteiLayer_WkUpdate_OBCtrl_Shiire()
'**********************************************************************************************************
'*  関数名      : Function afSetteiLayer_WkUpdate_OBCtrl_Shiire()
'*  機能概要    : 設定レイヤー（OBメンテナンス権限仕入先設定）・検索結果ワークテーブルの更新（ページ遷移，一時保存時）
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'**********************************************************************************************************
    Dim xKeyCode
    Dim xSql
    Dim xParameterList
    Dim xIdx
    Dim xintCnt
    
    afSetteiLayer_WkUpdate_OBCtrl_Shiire = False
    
    
     For xIdx = 0 To UBound(xstrColmnCDTbl)
    
        Set xParameterList = New ParameterList
        
        xSql = " UPDATE "
        xSql = xSql & " WM_発注分類制御_仕入先_検索結果 "
        
        xSql = xSql & " SET "
        xSql = xSql & " WM_発注分類制御_仕入先_検索結果.OB制御区分 = ? "
            Call xParameterList.AddNumeric(xstrCtrlKbnTbl(xIdx),1,0)	    'OB制御区分…Numeric(1,0)
        xSql = xSql & ",WM_発注分類制御_仕入先_検索結果.優先順位権限区分 = ? "
            Call xParameterList.AddNumeric(xstrPriorityKbnTbl(xIdx),1,0)    '優先順位権限区分…Numeric(1,0)
        xSql = xSql & ",WM_発注分類制御_仕入先_検索結果.ﾕｰｻﾞID = ? "
            Call xParameterList.AddVarchar(apstrLogonUserId,8)	            'ﾕｰｻﾞID…Varchar(8)
        xSql = xSql & ",WM_発注分類制御_仕入先_検索結果.更新日付 = ? "
            Call xParameterList.AddVarchar(xstrSystemdate,19)	            '更新日…Varchar(19)
        
        xSql = xSql & " WHERE "
        xSql = xSql & " WM_発注分類制御_仕入先_検索結果.SESSIONID = ? "
            Call xParameterList.AddVarchar(apstrSessionID,20)	            'SESSIONID…Varchar(20)    
        xSql = xSql & " AND "
        xSql = xSql & " WM_発注分類制御_仕入先_検索結果.作成日時 = ? "
            Call xParameterList.AddVarchar(apstrInitialTime,19)	            '作成日時…Varchar(19) 
        xSql = xSql & " AND "
        xSql = xSql & " WM_発注分類制御_仕入先_検索結果.企業CD = ? "
            Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	        '企業CD…Numeric(8,0)
        xSql = xSql & " AND "
        xSql = xSql & " WM_発注分類制御_仕入先_検索結果.仕入先CD = ? "
            Call xParameterList.AddNumeric(xstrColmnCDTbl(xIdx),8,0)	    '仕入先CD…Numeric(8,0) 
        'xSql = xSql & " AND "                                      '▼UPDATEの絞り込みに必要ないのでコメント化
'        xSql = xSql & " WM_発注分類制御_仕入先_検索結果.Key区分 = ? "
'            Call xParameterList.AddNumeric(xintHacchuBunruiTanni,1,0)	'Key区分…Numeric(1,0) 
'        xSql = xSql & " AND "
'        xSql = xSql & " WM_発注分類制御_仕入先_検索結果.KeyCD = ? "
'            Call xParameterList.AddNumeric(xKeyCode,4,0)	'KeyCD…Numeric(4,0)
            
        
        If Not cfExecSql_Param(xSql,xParameterList,xintCnt,"afSetteiLayer_WkUpdate_OBCtrl_Shiire(settei_layer_ajax.asp)",apstrLogName,apblnConst_DebugMode) Then 
	        Set xParameterList = Nothing
	        xintSettei = P_CON_LAYER_PROC_ERROR
	        Exit Function
	    End If
        
        If xintCnt = 0 Then
            Set xParameterList = Nothing
            xintSettei = P_CON_LAYER_PROC_NONE
            Exit Function
        End If       
        
        Set xParameterList = Nothing
        
    Next
    
    afSetteiLayer_WkUpdate_OBCtrl_Shiire = True    
        
               

End Function

Function afCreateSQL()
'************************************************************************
'*  関数名　　: Function afCreateSQL()
'*  機能概要　: 明細取得SQLの作成
'*  引数　　　: 無し
'*  戻り値    : True:成功 False:失敗
'*  備考　　　:
'*  更新履歴  : Rev 13.10.4 新規作成 by 森川
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    afCreateSQL = False
    
    Set xParameterList = New ParameterList
    
    Select Case apintSetteiMode
	Case P_CON_SETTEI_LAYER_DISP_SHIIRE
	    xSql = " SELECT "
	    xSql = xSql & " WM_発注分類選択_検索結果.店舗CD "
	    xSql = xSql & ",WM_発注分類選択_検索結果.店舗名称 "
	    xSql = xSql & ",WM_発注分類選択_検索結果.仕入先CD "
	    xSql = xSql & ",WM_発注分類選択_検索結果.仕入先名称 "
	    xSql = xSql & ",WM_発注分類選択_検索結果.表示ﾌﾗｸﾞ "
	    xSql = xSql & ",WM_発注分類選択_検索結果.現在の発注分類初期値 "
	    xSql = xSql & ",WM_発注分類選択_検索結果.規定値ﾌﾗｸﾞ "
	    xSql = xSql & " FROM "
	    xSql = xSql & " WM_発注分類選択_検索結果 WITH(NOLOCK) "
	    xSql = xSql & " WHERE "
	    xSql = xSql & " WM_発注分類選択_検索結果.SESSIONID = ? "
	        Call xParameterList.AddVarchar(apstrSessionID,20)	'SESSIONID…Varchar(20)
	    xSql = xSql & " AND "
	    xSql = xSql & " WM_発注分類選択_検索結果.作成日時 = ? "
	        Call xParameterList.AddVarchar(apstrInitialTime,19)	    '作成日時…Varchar(19)
	    xSql = xSql & " AND "
	    xSql = xSql & " WM_発注分類選択_検索結果.企業CD = ? "
	        Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8, 0)
	
	Case P_CON_SETTEI_LAYER_DISP_BUMON
	    xSql = " SELECT "
	    xSql = xSql & " WM_部門発注分類選択_検索結果.店舗CD "
	    xSql = xSql & ",WM_部門発注分類選択_検索結果.店舗名称 "
	    xSql = xSql & ",WM_部門発注分類選択_検索結果.部門CD "
	    xSql = xSql & ",WM_部門発注分類選択_検索結果.部門名称 "
	    xSql = xSql & ",WM_部門発注分類選択_検索結果.表示ﾌﾗｸﾞ "
	    xSql = xSql & ",WM_部門発注分類選択_検索結果.現在の発注分類初期値 "
	    xSql = xSql & ",WM_部門発注分類選択_検索結果.規定値ﾌﾗｸﾞ "
	    xSql = xSql & " FROM "
	    xSql = xSql & " WM_部門発注分類選択_検索結果 WITH(NOLOCK) "
	    xSql = xSql & " WHERE "
	    xSql = xSql & " WM_部門発注分類選択_検索結果.SESSIONID = ? "
	        Call xParameterList.AddVarchar(apstrSessionID,20)	'SESSIONID…Varchar(20)
	    xSql = xSql & " AND "
	    xSql = xSql & " WM_部門発注分類選択_検索結果.作成日時 = ? "
	        Call xParameterList.AddVarchar(apstrInitialTime,19)	    '作成日時…Varchar(19)
	    xSql = xSql & " AND "
	    xSql = xSql & " WM_部門発注分類選択_検索結果.企業CD = ? "
	        Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8, 0)
	        
	Case P_CON_SETTEI_LAYER_OBCTRL_SHIIRE
	    xSql = " SELECT "
	    xSql = xSql & " WM_発注分類制御_仕入先_検索結果.仕入先CD "
	    xSql = xSql & ",WM_発注分類制御_仕入先_検索結果.仕入先名称 "
	    xSql = xSql & ",WM_発注分類制御_仕入先_検索結果.OB制御区分 "
	    xSql = xSql & ",WM_発注分類制御_仕入先_検索結果.OBﾒﾝﾃ区分 "
	    xSql = xSql & ",WM_発注分類制御_仕入先_検索結果.優先順位権限区分 "
	    xSql = xSql & " FROM "
	    xSql = xSql & " WM_発注分類制御_仕入先_検索結果 WITH(NOLOCK) "
	    xSql = xSql & " WHERE "
	    xSql = xSql & " WM_発注分類制御_仕入先_検索結果.SESSIONID = ? "
	        Call xParameterList.AddVarchar(apstrSessionID,20)	'SESSIONID…Varchar(20)
	    xSql = xSql & " AND "
	    xSql = xSql & " WM_発注分類制御_仕入先_検索結果.作成日時 = ? "
	        Call xParameterList.AddVarchar(apstrInitialTime,19)	    '作成日時…Varchar(19)
	    xSql = xSql & " AND "
	    xSql = xSql & " WM_発注分類制御_仕入先_検索結果.企業CD = ? "
	        Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8, 0)
	    
	
	End Select
	    
	apintSearchResult = cfMkSearchTbl_Param(xSql,xParameterList,xintDirection,xintMaxCount,xlngRcdNum,apMeisaiListCnt,aparrMeisaiData,"afCreateSQL(settei_layer_ajax.asp)",apstrLogName,apblnConst_DebugMode) 
    Select Case apintSearchResult
	    Case SQL_NG
	        Set xParameterList = Nothing
	        xintSettei = P_CON_LAYER_PROC_ERROR
	        Exit Function
	    Case SQL_DATA_NONE
	        Set xParameterList = Nothing
	        xintSettei = P_CON_LAYER_PROC_NONE
            Exit Function
        Case Else
            '定数の設定
            If apintSetteiMode <> P_CON_SETTEI_LAYER_OBCTRL_SHIIRE Then
                P_CON_COL_TENPO_CD = 0
                P_CON_COL_TENPO_NM = 1
                P_CON_COL_XCOLUMN_CD = 2
                P_CON_COL_XCOLUMN_NM = 3
                P_CON_COL_HBSELECT_FLG = 4
                P_CON_COL_DEFAULT_HB = 5
                P_CON_COL_DEFAULT_FLG = 6
            Else
                P_CON_COL_XCOLUMN_CD        = 0
                P_CON_COL_XCOLUMN_NM        = 1
                P_CON_COL_OBCONTROL_KBN     = 2
                P_CON_COL_OBMAINTENANCE_KBN = 3
                P_CON_COL_PRIOTITY_KBN      = 4
            End If
	End Select
	    
	Set xParameterList = Nothing
	
	afCreateSQL = True

End Function

Function afIsExist_HacchuBunruiMaster()
'************************************************************************
'*  関数名      : Function afIsExist_HacchuBunruiMaster()
'*  機能概要    : M_発注分類,M_業態発注分類の存在チェック
'*  引数        : 無し
'*  戻り値　　	: SQL_NG        異常終了
'*              : SQL_DATA_NONE データ無し
'*              : SQL_SUCCESS   データあり
'*  備考        : 
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'************************************************************************
    Dim xTable
    Dim xKeyCD
    
    Dim xSql
    Dim xParameterList
    
    afIsExist_HacchuBunruiMaster = False
    
    If xintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI Then
        xTable = "M_業態発注分類"
    Else
        xTable = "M_発注分類"
    End If
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT * "
    xSql = xSql & " FROM " & xTable & " AS TMP_発注分類"
    '--*本部ログイン時 かつ 店舗発注分類の場合
    If apstrwkComType = CON_HONBU AND xintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO Then
	    xSql = xSql & " INNER JOIN("
	    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, "", "0", xstrTenpo, xParameterList)
	    xSql = xSql & " ) WK_選択店舗 "
	    xSql = xSql & " ON TMP_発注分類.企業CD = WK_選択店舗.企業CD"
	    xSql = xSql & " AND TMP_発注分類.店舗CD = WK_選択店舗.店舗CD "
	End If
	xSql = xSql & " WHERE "
    xSql = xSql & " TMP_発注分類.企業CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	    '企業CD…Numeric(8, 0)
    '--*本部ログイン時 かつ 業態発注分類の場合
    If apstrwkComType = CON_HONBU AND xintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI Then
        xSql = xSql & " AND "
        xSql = xSql & " TMP_発注分類.業態CD = ? "
            Call xParameterList.AddNumeric(xintGyotaiCD,4,0)	    '業態CD…Numeric(4,0)
    End If
    '--*店舗ログイン時
    If apstrwkComType = CON_TENPO Then
        xSql = xSql & " AND "
        xSql = xSql & " TMP_発注分類.店舗CD = ? "
            Call xParameterList.AddNumeric(apintLogonTenpoCd,4,0)	'ﾛｸﾞｵﾝ店舗CD…Numeric(4,0)
    End If
    xSql = xSql & " AND "
    xSql = xSql & " TMP_発注分類.発注分類CD = ? "
        Call xParameterList.AddNumeric(xintHacchuBunruiCD,4,0)	'発注分類CD…Numeric(4,0)
    
    Select Case cfIsExistData_Param(xSql,xParameterList,"afIsExist_HacchuBunruiMaster(settei_layer_ajax.asp)",apstrLogName,apblnConst_DebugMode)
    Case SQL_NG
	    xintSettei = P_CON_LAYER_PROC_ERROR
	Case SQL_DATA_NONE
	    afIsExist_HacchuBunruiMaster = True
	Case SQL_SUCCESS
	    '発注分類CD重複エラー
	    xintSettei = P_CON_LAYER_PROC_REGISTERED
	End Select
     
    Set xParameterList = Nothing
    
End Function

Function afUpdateWk_TempSave()
'************************************************************************
'*  関数名      : Function afUpdateWk_TempSave()
'*  機能概要    : 設定レイヤー・一時保存処理
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'************************************************************************
    Dim xTable
    Dim xColumnCD
    Dim xColumnNM
    
    Dim xSql
    Dim xParameterList
    Dim xintCnt
    
    afUpdateWk_TempSave = False
    
    Select Case apintSetteiMode
    Case P_CON_SETTEI_LAYER_DISP_SHIIRE
        xTable = "WM_発注分類選択"
        xColumnCD = "仕入先CD"
        xColumnNM = "仕入先名称"
    Case P_CON_SETTEI_LAYER_DISP_BUMON
        xTable = "WM_部門発注分類選択"
        xColumnCD = "部門CD"
        xColumnNM = "部門名称"
    Case P_CON_SETTEI_LAYER_OBCTRL_SHIIRE
        xTable = "WM_発注分類制御_仕入先"
        xColumnCD = "仕入先CD"
        xColumnNM = "仕入先名称"
    End Select
    
    
    '◆一時保存用ワークテーブルのデータ削除
    Set xParameterList = New ParameterList
    
    xSql = ""
    xSql = " DELETE FROM "
    xSql = xSql & xTable & "_一時保存 "
    xSql = xSql & " WHERE "
    xSql = xSql & xTable & "_一時保存.SESSIONID = ? "
        Call xParameterList.AddVarchar(apstrSessionID,20)	'SESSIONID…Varchar(20)
    xSql = xSql & " AND "
    xSql = xSql & xTable & "_一時保存.作成日時 = ? "
        Call xParameterList.AddVarchar(apstrInitialTime,19)	    '作成日時…Varchar(19)
    xSql = xSql & " AND "
    xSql = xSql & xTable & "_一時保存.企業CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8, 0)
        
    If Not cfExecSql_Param(xSql,xParameterList,xintCnt,"afUpdateWk_TempSave(settei_layer_ajax.asp)",apstrLogName,apblnConst_DebugMode) Then 
	    Set xParameterList = Nothing
	    xintSettei = P_CON_LAYER_PROC_ERROR
	    Exit Function
	End If
	
	Set xParameterList = Nothing
    
    '◆一時保存用ワークテーブルにデータの登録
    Set xParameterList = New ParameterList
    
    xSql = ""
    xSql = " INSERT INTO "
    xSql = xSql & xTable & "_一時保存 ("
    xSql = xSql & " SESSIONID "
    xSql = xSql & ",作成日時 "
    xSql = xSql & ",企業CD "
    If apintSetteiMode <> P_CON_SETTEI_LAYER_OBCTRL_SHIIRE Then
        xSql = xSql & ",店舗CD "
        xSql = xSql & ",店舗名称 "
    End If
    xSql = xSql & " ," & xColumnCD
    xSql = xSql & " ," & xColumnNM
    If apintSetteiMode = P_CON_SETTEI_LAYER_OBCTRL_SHIIRE Then
        xSql = xSql & " ,Key区分 "
        xSql = xSql & " ,KeyCD "
    End If
    xSql = xSql & ",発注分類CD "
    If apintSetteiMode = P_CON_SETTEI_LAYER_OBCTRL_SHIIRE Then
        xSql = xSql & " ,OB制御区分 "
        xSql = xSql & " ,OBﾒﾝﾃ区分 "
        xSql = xSql & " ,優先順位権限区分 "
    Else
        xSql = xSql & " ,業店判断ﾌﾗｸﾞ "
        xSql = xSql & " ,表示ﾌﾗｸﾞ "
        xSql = xSql & " ,現在の発注分類初期値 "
        xSql = xSql & " ,規定値ﾌﾗｸﾞ "
    End If
    xSql = xSql & " ,ﾕｰｻﾞID "
    xSql = xSql & " ,更新日付 ) "
    
    xSql = xSql & " SELECT "
    xSql = xSql & xTable & "_検索結果.SESSIONID"
    xSql = xSql & " ," & xTable & "_検索結果.作成日時"
    xSql = xSql & " ," & xTable & "_検索結果.企業CD"
    If apintSetteiMode <> P_CON_SETTEI_LAYER_OBCTRL_SHIIRE Then
        xSql = xSql & " ," & xTable & "_検索結果.店舗CD"
        xSql = xSql & " ," & xTable & "_検索結果.店舗名称"
    End If
    xSql = xSql & " ," & xTable & "_検索結果." & xColumnCD
    xSql = xSql & " ," & xTable & "_検索結果." & xColumnNM
    If apintSetteiMode = P_CON_SETTEI_LAYER_OBCTRL_SHIIRE Then
        xSql = xSql & " ," & xTable & "_検索結果.Key区分"
        xSql = xSql & " ," & xTable & "_検索結果.KeyCD"    
    End If
    xSql = xSql & " ," & xTable & "_検索結果.発注分類CD"
    If apintSetteiMode = P_CON_SETTEI_LAYER_OBCTRL_SHIIRE Then
        xSql = xSql & " , CASE "
        xSql = xSql & " WHEN " & xTable & "_検索結果.OB制御区分 IS NULL "
        xSql = xSql & " THEN 0 "
        xSql = xSql & " ELSE " & xTable & "_検索結果.OB制御区分"
        xSql = xSql & " END AS OB制御区分 "
        xSql = xSql & " ," & xTable & "_検索結果.OBﾒﾝﾃ区分"
        xSql = xSql & " ," & xTable & "_検索結果.優先順位権限区分"
    Else
        xSql = xSql & " ," & xTable & "_検索結果.業店判断ﾌﾗｸﾞ"
        xSql = xSql & " ," & xTable & "_検索結果.表示ﾌﾗｸﾞ"
        xSql = xSql & " ," & xTable & "_検索結果.現在の発注分類初期値"
        xSql = xSql & " ," & xTable & "_検索結果.規定値ﾌﾗｸﾞ"
    End If
    xSql = xSql & " ,? AS ﾕｰｻﾞID"
        Call xParameterList.AddVarchar(apstrLogonUserId,8)	    'ﾕｰｻﾞID…Varchar(8)
    xSql = xSql & " ,? AS 更新日付"
        Call xParameterList.AddVarchar(xstrSystemdate,19)	    '更新日…Varchar(19)
    xSql = xSql & " FROM "
    xSql = xSql & xTable & "_検索結果 "
    xSql = xSql & " WHERE "
    xSql = xSql & xTable & "_検索結果.SESSIONID = ? "
        Call xParameterList.AddVarchar(apstrSessionID,20)	'SESSIONID…Varchar(20)
    xSql = xSql & " AND "
    xSql = xSql & xTable & "_検索結果.作成日時 = ? "
        Call xParameterList.AddVarchar(apstrInitialTime,19)	    '作成日時…Varchar(19)
    xSql = xSql & " AND "        
    xSql = xSql & xTable & "_検索結果.企業CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8, 0)
    
    If Not cfExecSql_Param(xSql,xParameterList,xintCnt,"afUpdateWk_TempSave(settei_layer_ajax.asp)",apstrLogName,apblnConst_DebugMode) Then 
	    Set xParameterList = Nothing
	    xintSettei = P_CON_LAYER_PROC_ERROR
	    Exit Function
	End If
    
    Set xParameterList = Nothing
    
    
    
    afUpdateWk_TempSave = True
    
    
    
End Function

Function afCheck_TempSaveData(ByVal vTable, ByRef rFlg)
'************************************************************************
'*  関数名      : Function afCheck_TempSaveData()
'*  機能概要    : 設定レイヤー・一時保存テーブルの存在チェック
'*  引数        : ByVal vTable （IN）  検索対象テーブルの指定  
'*              : ByRef rFlg （OUT）  0:データ無し    1:データ有り   
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'************************************************************************
    Dim xTable
    
    Dim xSql
    Dim xParameterList
    
    afCheck_TempSaveData = False
    
    Select Case vTable
    Case P_CON_SETTEI_LAYER_DISP_SHIIRE
        xTable = "WM_発注分類選択_一時保存"
    Case P_CON_SETTEI_LAYER_DISP_BUMON
        xTable = "WM_部門発注分類選択_一時保存"
    Case P_CON_SETTEI_LAYER_OBCTRL_SHIIRE
        xTable = "WM_発注分類制御_仕入先_一時保存"
    End Select
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT "
    xSql = xSql & xTable & ".企業CD "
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
    If xintShoriMode = P_CON_SETTEI_LAYER_TEMPSAVE_MODE  And vTable <> P_CON_SETTEI_LAYER_OBCTRL_SHIIRE Then
        xSql = xSql & " AND "
        xSql = xSql & xTable & ".表示ﾌﾗｸﾞ = 1 "
    ElseIf xintShoriMode = P_CON_SETTEI_LAYER_TEMPSAVE_MODE  And vTable = P_CON_SETTEI_LAYER_OBCTRL_SHIIRE Then
        xSql = xSql & " AND "
        xSql = xSql & xTable & ".OBﾒﾝﾃ区分 = " & P_CON_OBMAINTENANCE_LIMITED
    End If
    
    Select Case cfIsExistData_Param( xSql, xParameterList, "afCheck_TempSaveData(settei_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode) 
    Case SQL_NG
        Set xParameterList = Nothing
        xintSettei = P_CON_LAYER_PROC_ERROR
        Exit Function
    Case SQL_DATA_NONE
        rFlg = 0
    Case SQL_SUCCESS
        rFlg = 1
    End Select
    
    
    Set xParameterList = Nothing
    afCheck_TempSaveData = True

End Function

Function afIsExist_SetteiData(ByVal vTable, ByRef rFlg)
'************************************************************************
'*  関数名      : Function afIsExist_SetteiData()
'*  機能概要    : 設定レイヤー・一時保存後の設定済みデータの存在チェック
'*  引数        : ByVal vTable （IN）  検索対象テーブルの指定  
'*              : ByRef rFlg （OUT）  0:データ無し    1:データ有り   
'*  戻り値　　	: 無し
'*  備考        : 一時保存データとマスタテーブルに登録済みのデータを考慮する
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'************************************************************************
    Dim xTable
    
    Dim xSql
    Dim xParameterList
    
    Select Case vTable
    Case P_CON_SETTEI_LAYER_DISP_SHIIRE
        xTable = "発注分類選択"
    Case P_CON_SETTEI_LAYER_DISP_BUMON
        xTable = "部門発注分類選択"
    Case P_CON_SETTEI_LAYER_OBCTRL_SHIIRE
        xTable = "発注分類制御_仕入先"
    End Select
    
    afIsExist_SetteiData = False
    
    Set xParameterList = New ParameterList
    
    xSql = " SELECT "
    xSql = xSql & "TMP_一時保存テーブル.企業CD "
    xSql = xSql & " FROM WM_" & xTable & "_一時保存 AS TMP_一時保存テーブル"
    xSql = xSql & " WHERE "
    xSql = xSql & "TMP_一時保存テーブル.SESSIONID = ? "
        Call xParameterList.AddVarchar(apstrSessionID,20)	'SESSIONID…Varchar(20)
    xSql = xSql & " AND "
    xSql = xSql & "TMP_一時保存テーブル.作成日時 = ? "
        Call xParameterList.AddVarchar(apstrInitialTime,19)	    '作成日時…Varchar(19) 
    xSql = xSql & " AND "
    xSql = xSql & "TMP_一時保存テーブル.企業CD = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8, 0)
    If vTable = P_CON_SETTEI_LAYER_OBCTRL_SHIIRE Then
        xSql = xSql & " AND "
        xSql = xSql & "TMP_一時保存テーブル.OBﾒﾝﾃ区分 = " & P_CON_OBMAINTENANCE_LIMITED
    Else
        xSql = xSql & " AND "
        xSql = xSql & "TMP_一時保存テーブル.表示ﾌﾗｸﾞ = 1 "
    End If
    '--*更新時（マスタテーブルの存在もチェックする）
    If xintTourokuMode = P_CON_TOUROKU_LAYER_OPEN_MODE_KOUSHIN Then 
        xSql = xSql & " UNION ( "
        xSql = xSql & " SELECT "
        xSql = xSql & " TMP_マスタテーブル.企業CD "
        xSql = xSql & " FROM M_" & xTable & " AS TMP_マスタテーブル "
        If vTable <> P_CON_SETTEI_LAYER_OBCTRL_SHIIRE Then
            If xintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI Then
                xSql = xSql & " INNER JOIN M_店舗 "
                xSql = xSql & " ON "
                xSql = xSql & " TMP_マスタテーブル.企業CD = M_店舗.企業CD "
                xSql = xSql & " AND "
                xSql = xSql & " TMP_マスタテーブル.店舗CD = M_店舗.店舗CD "
                xSql = xSql & " AND "
                xSql = xSql & " M_店舗.業態CD = ? "
                    Call xParameterList.AddNumeric(xintGyotaiCD,4,0)	    '業態CD…Numeric(4,0)
            End If
        End If
        xSql = xSql & " WHERE "
        xSql = xSql & " TMP_マスタテーブル.企業CD = ? "
            Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8, 0)
        xSql = xSql & " AND TMP_マスタテーブル.発注分類CD = ? "
            Call xParameterList.AddNumeric(xintHacchuBunruiCD,4,0)	    '発注分類CD…Numeric(4,0)
        If vTable = P_CON_SETTEI_LAYER_OBCTRL_SHIIRE Then
            xSql = xSql & " AND TMP_マスタテーブル.Key区分 = ? "
                Call xParameterList.AddNumeric(xintHacchuBunruiTanni,1,0)	    '業店判断ﾌﾗｸﾞ…Numeric(1,0)  
            xSql = xSql & " AND TMP_マスタテーブル.KeyCD = ? "
                Call xParameterList.AddNumeric(cfIIf(xintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI, xintGyotaiCD, xstrTenpo),4,0)	    '業態CD…Numeric(4,0)
            
        Else
            xSql = xSql & " AND TMP_マスタテーブル.業店判断ﾌﾗｸﾞ = ? "
                Call xParameterList.AddNumeric(xintHacchuBunruiTanni,1,0)	    '業店判断ﾌﾗｸﾞ…Numeric(1,0)  
            If xintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO Then
                xSql = xSql & " AND TMP_マスタテーブル.店舗CD = ? "
                    Call xParameterList.AddNumeric(xstrTenpo,4,0)	    '店舗CD…Numeric(4,0)
            End If
        End If
        xSql = xSql & " AND NOT EXISTS ( "
        xSql = xSql & " SELECT * "
        xSql = xSql & " FROM WM_" & xTable & "_一時保存 AS TMP_一時保存済情報 "
        xSql = xSql & " WHERE "
        xSql = xSql & " TMP_一時保存済情報.SESSIONID = ? "
            Call xParameterList.AddVarchar(apstrSessionID,20)	'SESSIONID…Varchar(20)
        xSql = xSql & " AND TMP_一時保存済情報.作成日時 = ? "
            Call xParameterList.AddVarchar(apstrInitialTime,19)	'作成日時…Varchar(19) 
        xSql = xSql & " AND TMP_マスタテーブル.企業CD = TMP_一時保存済情報.企業CD "
        xSql = xSql & " AND TMP_マスタテーブル.発注分類CD = TMP_一時保存済情報.発注分類CD "
        If vTable = P_CON_SETTEI_LAYER_OBCTRL_SHIIRE Then
            xSql = xSql & " AND TMP_マスタテーブル.Key区分 = TMP_一時保存済情報.Key区分 "
        Else
            xSql = xSql & " AND TMP_マスタテーブル.業店判断ﾌﾗｸﾞ = TMP_一時保存済情報.業店判断ﾌﾗｸﾞ "
        End If
        Select Case vTable
        Case P_CON_SETTEI_LAYER_DISP_SHIIRE
            xSql = xSql & " AND TMP_マスタテーブル.店舗CD = TMP_一時保存済情報.店舗CD "
            xSql = xSql & " AND TMP_マスタテーブル.仕入先CD = TMP_一時保存済情報.仕入先CD "
        Case P_CON_SETTEI_LAYER_DISP_BUMON
            xSql = xSql & " AND TMP_マスタテーブル.店舗CD = TMP_一時保存済情報.店舗CD "
            xSql = xSql & " AND TMP_マスタテーブル.部門CD = TMP_一時保存済情報.部門CD "
        Case P_CON_SETTEI_LAYER_OBCTRL_SHIIRE
            xSql = xSql & " AND TMP_マスタテーブル.KeyCD = TMP_一時保存済情報.KeyCD "
            xSql = xSql & " AND TMP_マスタテーブル.仕入先CD = TMP_一時保存済情報.仕入先CD "
        End Select
        xSql = xSql & " ) "
        xSql = xSql & ") "
    
    End If
    
    Select Case cfIsExistData_Param( xSql, xParameterList, "afIsExist_SetteiData(settei_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode) 
    Case SQL_NG
        Set xParameterList = Nothing
        xintSettei = P_CON_LAYER_PROC_ERROR
        Exit Function
    Case SQL_DATA_NONE
        rFlg = 0
    Case SQL_SUCCESS
        rFlg = 1
    End Select
    
    
    Set xParameterList = Nothing
    
    
    
    afIsExist_SetteiData = True

End Function

Function afCheck_OBCtrl_ShiireData(ByRef rFlg)
'************************************************************************
'*  関数名      : Function afCheck_OBCtrl_ShiireData()
'*  機能概要    : M_発注分類制御_仕入先・表示可能データの存在チェック
'*  引数        :  ByRef rFlg （OUT）  0:データ無し    1:データ有り   
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xHBCtrl_TempSaveFlg
    Dim xTable
    
    afCheck_OBCtrl_ShiireData = False
    
    'M_発注分類制御_仕入先の一時保存データの有無を取得
    If Not afCheck_TempSaveData(P_CON_SETTEI_LAYER_OBCTRL_SHIIRE,xHBCtrl_TempSaveFlg) Then
        Exit Function
    End If
    
    If xHBCtrl_TempSaveFlg = P_CON_WK_DATA_NONE Then
        xTable = "M_発注分類制御_仕入先"
    Else
        xTable = "WM_発注分類制御_仕入先_一時保存"
    End If
    
    Set xParameterList = New ParameterList
    

    xSql = "SELECT * "
    xSql = xSql & " FROM "
    xSql = xSql & "(" & afCreateSubQuery_HacchuBunruiCtrl_Shiiresaki(xHBCtrl_TempSaveFlg, xParameterList)
    xSql = xSql & ") AS TMP_発注分類制御_仕入先"
    
    xSql = xSql & " INNER JOIN M_企業仕入先"
    xSql = xSql & " ON TMP_発注分類制御_仕入先.企業CD = M_企業仕入先.企業CD"
    xSql = xSql & " AND TMP_発注分類制御_仕入先.仕入先CD = M_企業仕入先.仕入先CD"
    xSql = xSql & " AND M_企業仕入先.OBﾒﾝﾃ区分 = " & P_CON_OBMAINTENANCE_LIMITED
    
    xSql = xSql & " INNER JOIN ("
    xSql = xSql & afCreateSubQuery_HacchuBunruiSelect(P_CON_WK_DATA_EXIST,xParameterList)
    xSql = xSql & " ) AS TMP_発注分類選択 "
    xSql = xSql & " ON TMP_発注分類制御_仕入先.企業CD = TMP_発注分類選択.企業CD "
    xSql = xSql & " AND TMP_発注分類制御_仕入先.仕入先CD = TMP_発注分類選択.仕入先CD "
    
    
    Select Case cfIsExistData_Param( xSql, xParameterList, "afCheck_OBCtrl_ShiireData(settei_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode) 
    Case SQL_NG
        Set xParameterList = Nothing
        xintSettei = P_CON_LAYER_PROC_ERROR
        Exit Function
    Case SQL_DATA_NONE
        rFlg = 0
    Case SQL_SUCCESS
        rFlg = 1
    End Select 

    
    Set xParameterList = Nothing
    
    afCheck_OBCtrl_ShiireData = True

End Function

Sub asCreateHtml_Settei_layer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Settei_layer() 
'*  機能概要    : 設定画面のHTMLを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'*              : Rev 22.1.7   No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
    Dim xintMaxCount        '検索条件部・表示件数
	Dim xCokkieNM           '表示件数・クッキー名
    Dim xNum    			'入力コード・文字数
    Dim xNumpx  			'複数選択時入力コード・幅
    Dim xWrapPx
    Dim xDisableFlg         'OB制御_仕入先・チェックボックス・活性／非活性
    
    Select Case apintSetteiMode
    Case P_CON_SETTEI_LAYER_DISP_SHIIRE
        xCokkieNM = "DefaultCount_ShiireDispLayer"
        xNum = 8
        xNumpx = 83
        xWrapPx = 100
    Case P_CON_SETTEI_LAYER_DISP_BUMON 
        xCokkieNM = "DefaultCount_BumonDispLayer"
        xNum = 4
        xNumpx = 55
        xWrapPx = 72
    Case P_CON_SETTEI_LAYER_OBCTRL_SHIIRE
        xCokkieNM = "DefaultCount_OBCtrlLayer" 
        xNum = 8
        xNumpx = 83
        xWrapPx = 100
        If xintTourokuMode = P_CON_TOUROKU_LAYER_OPEN_MODE_SHINKI And xTempSave_ExistFlg = P_CON_WK_DATA_NONE Then
            xDisableFlg = "disabled"
        Else
            xDisableFlg = ""
        End If
    End Select
    
    '◆検索条件・クッキー値取得
	'--表示件数
	xintMaxCount     = cfTryCInt(Trim(CStr(Request("sel_MaxCount_LayerSecond"))), cfNullToDefault(Trim(CStr(Request.Cookies(xCokkieNM))), 15))
%>   
    <%'※本部ログイン時
    If apstrwkComType = CON_HONBU Then %>
    
        <%If apintSetteiMode <> P_CON_SETTEI_LAYER_OBCTRL_SHIIRE Then %>
            <br>
            <table class="tbl_radius tbl_shadow tbl_border" style="width:400px;">
            <tr>
                <%If xintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI Then %>
                    <td class="cell_header_search Tenpo_tmf410_SearchAreaOpenerSecond" width="120px">
		                設定対象店舗
		                <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
		                <input type="hidden" class="Id_SelectBox" value="idTenpoSelector_LayerSecond" />
		                <input type="hidden" class="LayerTop" value="" />
		                <input type="hidden" class="LayerLeft" value="350" />
	                </td>
	                <td class="cell_field" style="padding: 3px;">
		                <select id="idTenpoSelector_LayerSecond" name="selTenpo_LayerSecond" class = "sel_100per" size = "5" multiple>
		                </select>
		                <input type="hidden" id="idTenpoSelector_InitValue"     value="<% = 0 %>">
		                <input type="hidden" id="idTenpoSelector_LayerSecond_FlagNoSelect"  value="1">
		                <input type="hidden" id="idTenpoSelector_LayerSecond_GyotaiCd"  value="<%=xintGyotaiCD %>">
		                <input type="hidden" id="idTenpoSelector_LayerSecond_ValueType"     value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
	                </td>
	            <%Else %>
	                <td class = "cell_header2" width="120px">
                        設定対象店舗
                    </td>
                    <td class = "sub_cell_field">
                        <%=xstrTenpoNM %>
                    </td>
               <%End If %>
            </tr>
                
            </table>
        <%End If %>
    <%End If %>


<br>
<table class="tbl_radius tbl_shadow tbl_border" style="width:720px;">
<tr>
	<td colspan = "2" class="search_cell_group_header cell_center">
		表示条件
	</td>
</tr>
<tr>
	<td width="120px" class="cell_header2" >
		表示件数
	</td>
	<td class="cell_left sub_cell_field">
		<select id="sel_MaxCount_LayerSecond" name="sel_MaxCount_LayerSecond" class="selNum4">
		<% For xIdx = 0 To UBound(aparrMaxCount) %>
			<option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(xintMaxCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
		<% Next %>
		</select>
		&nbsp;件
	</td>
</tr>
<tr>
    <td colspan = "2" class = "search_cell_group_header cell_center" >
    絞込条件
    </td>
</tr>
<tr>
		<td width="120px" class="cell_header2" nowrap>
		<%If apintSetteiMode = P_CON_SETTEI_LAYER_DISP_BUMON Then %>
		    部門コード
		<%Else %>
			仕入先コード
	    <%End If %>
		</td>
		<td class="sub_cell_field" nowrap>
		    <div style="min-width:<%=xWrapPx%>px;" class="left">
		        <textarea name="txtInputCD" id="idtxtInputCD" class ="textbox_multiple" style="width:<%=xNumpx%>px; text-align: right; ime-mode: disabled; display: none;" rows = "3"></textarea>
			    <input type="text" name="txtInputCD_F" id="idtxtInputCD_F" class="textbox_from txtNum<%=xNum + 3 %>" style="text-align: right;" maxlength="<%=xNum %>">
			</div>
			<div style="vertical-align: top;" class="left">
			    &nbsp;～&nbsp;
			    <input type="text" name="txtInputCD_T" id="idtxtInputCD_T" class="textbox_to txtNum<%=xNum + 3 %>" style="text-align: right;" maxlength="<%=xNum %>">
			    &nbsp;&nbsp;
			</div>
			<input type="radio" name="rdoInputShitei" id="rdoInputShitei_0" class="InputShitei" value="0"  checked>
			<label for="rdoInputShitei_0">値指定</label>
			<input type="radio" name="rdoInputShitei" id="rdoInputShitei_1" class="InputShitei" value="1" >
			<label for="rdoInputShitei_1">複数指定</label>
			<input type="radio" name="rdoInputShitei" id="rdoInputShitei_2" class="InputShitei" value="2" >
			<label for="rdoInputShitei_2">前方一致</label>
			<input type="radio" name="rdoInputShitei" id="rdoInputShitei_3" class="InputShitei" value="3" >
			<label for="rdoInputShitei_3">範囲指定</label>
		</td>
	</tr>
	<tr>
		<td width="120px" class="cell_header2" nowrap>
		<%If apintSetteiMode = P_CON_SETTEI_LAYER_DISP_BUMON Then %>
		    部門名称
		<%Else %>
			仕入先名称
	    <%End If %>
		</td>
		<td class="cell_field" nowrap>
			＊
			<input type="text" name="txtInputNM" id="idtxtInputNM"  style=" width: 250px;" maxlength="50">
			＊
		</td>
	</tr>
	<%If apintSetteiMode = P_CON_SETTEI_LAYER_OBCTRL_SHIIRE Then %>
	    <tr>
	        <td width="120px" class="cell_header2" nowrap>
	            権限区分
	        </td>
	        <td class="sub_cell_field">
	            <input type="checkbox" <%=xDisableFlg %> name="chkTenpoCtrl_SetteiLayer_AddDelete" id="chkTenpoCtrl_SetteiLayer_AddDelete" value="1" checked>
		        <label for="chkTenpoCtrl_SetteiLayer_AddDelete">追加・削除可</label>
		        <input type="checkbox" <%=xDisableFlg %> name="chkTenpoCtrl_SetteiLayer_AddOnly" id="chkTenpoCtrl_SetteiLayer_AddOnly" value="1" checked>
		        <label for="chkTenpoCtrl_SetteiLayer_AddOnly">追加のみ可</label>
		        <input type="checkbox" <%=xDisableFlg %> name="chkTenpoCtrl_SetteiLayer_Unavailable" id="chkTenpoCtrl_SetteiLayer_Unavailable" value="1" checked>
		        <label for="chkTenpoCtrl_SetteiLayer_Unavailable">全て不可</label>	
	        </td>
	    </tr>
	<%End If %>
</table>
<br>
<table width="700px">
    <img class="img_button right" name="imgCmdKensaku_Layer"  alt="検索"   src="<%= G_CON_IMG_BTN_SUB_SEARCH%>">
</table>

<!--検索条件用hidden項目-->
<input type="hidden" id="hidSetteiMode" value="<%= apintSetteiMode %>">
<input type="hidden" id="hidTourokuMode_SetteiLayer" value="<%= xintTourokuMode %>">
<input type="hidden" id="hidShoriMode_SetteiLayer" value="<%= xintShoriMode %>">
<input type="hidden" id="hidHBTanni" value="<%= xintHacchuBunruiTanni %>">
<input type="hidden" id="hidSelectedTenpo_LayerSecond"  value="<%=xstrTenpo %>">
<input type="hidden" id="hidSelectedGyotai_LayerSecond"  value="<%=xintGyotaiCD %>">
<input type="hidden" id="hidSelectedHacchuBunruiCD" value="<%= xintHacchuBunruiCD %>">
<input type="hidden" id="hidInitialTime_SetteiLayer" value="<%= apstrInitialTime %>">
<!--入力CD入力チェック用hideen項目-->
<input type="hidden" id="hidInputCodeMulti" >

<!--<div id = "SetteiLayer_Meisai"></div>-->
<%

End Sub


Sub asCreateHtml_Settei_PageButton()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Settei_PageButton() 
'*  機能概要    : 設定処理後のページ遷移ボタンの表示
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'************************************************************************
    Dim xPage       		'現在ページ
    Dim xPageMax    		'総ページ数
    Dim xVisibleBtnPrev     '前ページボタン・表示ﾌﾗｸﾞ
    Dim xVisibleBtnNext     '次ページボタン・表示ﾌﾗｸﾞ
    Dim xVisibleSelAllBtn   '全選択・解除ボタン　表示ﾌﾗｸﾞ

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
    
    If apintSetteiMode <> P_CON_SETTEI_LAYER_OBCTRL_SHIIRE Then
        xVisibleSelAllBtn = "visible"
	Else
		xVisibleSelAllBtn = "hidden"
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
			<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL %>" id="imgSettei_SelectAll" class="img_button" style="visibility:<% = xVisibleSelAllBtn %>;" alt="全選択" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL %>" id="imgSettei_SelectAll_Cancel" class="img_button" style="visibility:<% = xVisibleSelAllBtn %>;" alt="全選択解除"/>
		</td>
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
			<select id="selMeisai_MaxCount" class="selNum3" onchange="asSetteiLayer_Search(0,0,this.value,<%=P_CON_WK_NOT_CREATE %>);">
			<% For xIdx = 0 To UBound(aparrMaxCount) %>
				<option value="<%= aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(xintMaxCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
			<% Next %>
			</select>
			件
		</td>
	</tr>
	</table>
	<input type="hidden" id="hidSettei_RcdNumber" name="hidSettei_RcdNumber" value = "<%=xlngRcdNum %>" >
	<input type="hidden" id="hidSettei_MaxCount" name="hidSettei_MaxCount" value = "<%=xintMaxCount %>" >	
	<input type="hidden" id="hidSettei_PageMax" name="hidSettei_PageMax" value = "<%=xPageMax %>">
	</div>

<%
End Sub

Sub asCreateHtml_Settei_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Settei_Meisai() 
'*  機能概要    : 検索後の画面表示
'*  引数        : 無し
'*  戻り値　　	: 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'*              : Rev 19.9.6  No.19_023 棚卸記入表が出力できない条件の改善(s-917) (発注分類初期値の説明レイヤ削除) by 藤本
'************************************************************************
    Dim xColCDLbl
    Dim xColNMLbl
    Dim xRowIdx                 '背景色切替用
    Dim xBGColor                'セルの背景色
    
    Dim xTenpoCD                '店舗CD（表示切替判断用）
    Dim xDispFlg                '表示ﾌﾗｸﾞ
    Dim xDefaultFlg             '規定値ﾌﾗｸﾞ
    
    Dim xDisableFlg_OBCtrl      'OBメンテナンス権限区分・ラジオボタンの活性／非活性の制御
    Dim xOBCtrlVal              'OBメンテナンス権限区分のラジオボタンの値
    Dim xDisableFlg_Priority    '優先順位権限区分・ラジオボタンの活性／非活性の制御
    Dim xPriorityVal            '優先順位権限区分のラジオボタンの値
    
    
    Select Case apintSetteiMode
    
    Case P_CON_SETTEI_LAYER_DISP_SHIIRE 
        xColCDLbl = "仕入先コード"
        xColNMLbl = "仕入先名称"
    Case P_CON_SETTEI_LAYER_DISP_BUMON 
        xColCDLbl = "部門コード"
        xColNMLbl = "部門名称"
    Case P_CON_SETTEI_LAYER_OBCTRL_SHIIRE
        xColCDLbl = "仕入先コード"
        xColNMLbl = "仕入先名称"
    End Select
    
    '初期化
    xTenpoCD = 0
    xRowIdx  = 0
%>

<!-- 明細部作成 -->
    <%If apintSetteiMode <> P_CON_SETTEI_LAYER_OBCTRL_SHIIRE Then '▼表示制御設定レイヤーの場合（仕入先別・部門別）%>
        <table class="tbl_radius tbl_shadow tbl_border" style="width:860px;">
            <colgroup>
                <col width="80px">
	            <col width="160px">
	            <col width="90px">
	            <col width="160px">
	            <col width="70px">
	            <col width="180px">
	            <col width="120px">
	        </colgroup>
    	    <!--ヘッダー-->
	        <tr>
	            <td class="cell_header cell_field_orange cell_whitecharacter cell_center" nowrap>店舗コード</td>
	            <td class="cell_header cell_field_orange cell_whitecharacter cell_center" nowrap>店舗名称</td>
	            <td class="cell_header cell_field_orange cell_whitecharacter cell_center" nowrap><%=xColCDLbl %></td>
	            <td class="cell_header cell_field_orange cell_whitecharacter cell_center" nowrap><%=xColNMLbl %></td>
	            <td class="cell_header cell_field_orange cell_whitecharacter cell_center" nowrap>表示する</td>
	            <td class="cell_header cell_field_orange cell_whitecharacter cell_center" nowrap>現在の発注分類初期値</td>
	            <td class="cell_header cell_field_orange cell_whitecharacter cell_center" nowrap>
	                発注分類初期値
	            </td>
	        </tr>
	        
        	<%For xIdx = 0 To UBound(aparrMeisaiData,2) 
        	    '表示ﾌﾗｸﾞの設定
        	    If aparrMeisaiData(P_CON_COL_HBSELECT_FLG,xIdx) Then
        	        xDispFlg = "CHECKED"
        	    Else
        	        xDispFlg = ""
        	    End If
        	    '規定値ﾌﾗｸﾞの設定
        	    xDefaultFlg = CInt(aparrMeisaiData(P_CON_COL_DEFAULT_FLG,xIdx))   
        	%>
        	<tr>
        	<%If xTenpoCD <> CInt(aparrMeisaiData(P_CON_COL_TENPO_CD,xIdx)) Then    '店舗CDの表示 
        	    xBGColor = "cell_field"	'オレンジ色
    
                if xRowIdx mod 2 = 0 then
			            '店舗が変わるごとに背景色を変更
			            xBGColor = "cell_field_odd" '白
	            end if
        				
	            xRowIdx = xRowIdx + 1
	        %>
        	    <!--店舗コード-->
        	    <td class = "<%=xBGColor %> cell_right">
                    <% = CInt(aparrMeisaiData(P_CON_COL_TENPO_CD,xIdx))%>
                </td>
                <!--店舗名称-->
        	    <td class = "<%=xBGColor %> cell_left">
                    <% = aparrMeisaiData(P_CON_COL_TENPO_NM,xIdx)%>
                </td>
            <%  xTenpoCD = CInt(aparrMeisaiData(P_CON_COL_TENPO_CD,xIdx))
              Else %>
                <!--店舗コード-->
        	    <td class = "<%=xBGColor %> cell_right"></td>
                <!--店舗名称-->
        	    <td class = "<%=xBGColor %> cell_left"></td>
        	<%End If %>
        	<!--項目コード-->
            <td class = "<%=xBGColor %> cell_right">
                    <% = aparrMeisaiData(P_CON_COL_XCOLUMN_CD,xIdx)%>
            </td>
            <!--項目名称-->
        	    <td class = "<%=xBGColor %> cell_left">
                    <% = aparrMeisaiData(P_CON_COL_XCOLUMN_NM,xIdx)%>
                </td>
            <!--▼表示-->
        	    <td class = "<%=xBGColor %> cell_center">
                    <input type="checkbox"  id="idchkDisplay_Flg<%=xIdx %>" class = "InputCheckbox SelectColumn" value="1" onchange="asOnChange_SetteiLayerMeisai('<%=xIdx %>','<%=P_CON_SETTEI_CHECKBOX_DISPLAY %>')" <% = xDispFlg %>>
                </td>
            <!--▼現在の発注分類初期値-->
        	    <td class = "<%=xBGColor %> cell_left">
                    <% = aparrMeisaiData(P_CON_COL_DEFAULT_HB,xIdx)%>
                </td>
            <!--▼発注分類初期値-->
        	    <td class = "<%=xBGColor %> cell_center">
                    <input type="checkbox"  id="idchkDefault_Flg<%=xIdx %>" class = "InputCheckbox" value="1" onchange="asOnChange_SetteiLayerMeisai('<%=xIdx %>','<%=P_CON_SETTEI_CHECKBOX_DEFAULT %>')" <% = cfCompareToChecked(xDefaultFlg, 1) %>>
                </td>
                                       
        	    <input type ="hidden" id = "hidTenpoCDtxt<%=xIdx %>" value= "<% = CInt(aparrMeisaiData(P_CON_COL_TENPO_CD,xIdx))%>" />
        	    <input type ="hidden" id = "hidColumnCDtxt<%=xIdx %>" value= "<% = aparrMeisaiData(P_CON_COL_XCOLUMN_CD,xIdx)%>" />
        	    <input type ="hidden" id = "hidChangeFlg<%=xIdx %>" value= "0" class = "ChangeFlg" />
        	</tr>
        	<%Next %>
        </table>
        
        
    <%Else  '▼オーダーブックメンテナンス権限設定レイヤーの場合%>
        <table class="tbl_radius tbl_shadow tbl_border" style="width:850px;">
            <colgroup>
                <col width="80px">
	            <col width="180px">
	            <col width="*">
	        </colgroup>
	        <!--ヘッダー-->
	        <tr>
	            <td class="cell_header cell_field_orange cell_whitecharacter cell_center"><%=xColCDLbl %></td>
	            <td class="cell_header cell_field_orange cell_whitecharacter cell_center"><%=xColNMLbl %></td>
	            <td class="cell_header cell_field_orange cell_whitecharacter cell_center">オーダーブックメンテナンス権限区分</td>
	            <td class="cell_header cell_field_orange cell_whitecharacter cell_center">優先順位権限区分</td>
	        </tr>
	        <%For xIdx = 0 To UBound(aparrMeisaiData,2)
	            '*OB制御区分
	            Select Case CInt(aparrMeisaiData(P_CON_COL_OBMAINTENANCE_KBN,xIdx))
	            Case P_CON_OBMAINTENANCE_DISABLED
	                xDisableFlg_OBCtrl = "disabled"
	                xOBCtrlVal = P_CON_OB_TENPO_UNAVAILABLE
	            Case P_CON_OBMAINTENANCE_ENABLED
	                xDisableFlg_OBCtrl = "disabled"
	                xOBCtrlVal  = P_CON_OBCONTROL_SHIIRE_UNLIMITED
	            Case P_CON_OBMAINTENANCE_LIMITED
	                xDisableFlg_OBCtrl = ""
	                If IsNull(aparrMeisaiData(P_CON_COL_OBCONTROL_KBN,xIdx)) = True Then
	                    xOBCtrlVal  = P_CON_OBCONTROL_SHIIRE_UNLIMITED
	                Else 
	                    xOBCtrlVal  = CInt(aparrMeisaiData(P_CON_COL_OBCONTROL_KBN,xIdx))
	                End If
	            End Select
	            
	            '*優先順位権限区分
	            If cfTryCInt(aparrMeisaiData(P_CON_COL_OBMAINTENANCE_KBN,xIdx),P_CON_OBMAINTENANCE_DISABLED) = P_CON_OBMAINTENANCE_ENABLED Then
	                'M_企業仕入先のOBﾒﾝﾃ区分が「ﾒﾝﾃ可」の場合→優先順位権限区分も「可」
	                xDisableFlg_Priority = "disabled"
	                xPriorityVal = P_CON_OBPRIORITY_ENABLED
	            Else
	                If xOBCtrlVal  = 2 Then
	                'OB制御区分が「全て不可」の場合→優先順位権限区分も「不可」
	                    xDisableFlg_Priority = "disabled"
	                    xPriorityVal = P_CON_OBPRIORITY_DISABLED
	                Else
	                    xDisableFlg_Priority = ""
	                    xPriorityVal = cfTryCInt(aparrMeisaiData(P_CON_COL_PRIOTITY_KBN,xIdx),P_CON_OBPRIORITY_DISABLED)
	                End If
	            End If
	        %>
	        <tr>
	            <!--仕入先コード-->
                <td class = "cell_field cell_right">
                        <% = aparrMeisaiData(P_CON_COL_XCOLUMN_CD,xIdx)%>
                </td>
                <!--仕入先名称-->
        	    <td class = "cell_field cell_left">
                    <% = aparrMeisaiData(P_CON_COL_XCOLUMN_NM,xIdx)%>
                </td>
                <td class = "cell_field cell_left">
                    &nbsp; &nbsp; 
                    <input type="radio" name="rdoOBCtrl_Shiire<%=xIdx %>" id="rdoOBCtrl_Shiire<%=xIdx %>_0" class="rdoOBCtrl_Shiire" <%=xDisableFlg_OBCtrl %> value="<%=P_CON_OBCONTROL_SHIIRE_UNLIMITED %>"
                     onchange="asOnChange_SetteiLayerMeisai(<%=xIdx %>)" <%=cfCompareToChecked(xOBCtrlVal, P_CON_OBCONTROL_SHIIRE_UNLIMITED) %> >
			        <label for="rdoOBCtrl_Shiire<%=xIdx %>_0">追加・削除可</label>
			        &nbsp; &nbsp; 
			        <input type="radio" name="rdoOBCtrl_Shiire<%=xIdx %>" id="rdoOBCtrl_Shiire<%=xIdx %>_1" class="rdoOBCtrl_Shiire" <%=xDisableFlg_OBCtrl %> value="<%=P_CON_OBCONTROL_SHIIRE_ADD_ONLY %>"
			         onchange="asOnChange_SetteiLayerMeisai(<%=xIdx %>)" <%=cfCompareToChecked(xOBCtrlVal, P_CON_OBCONTROL_SHIIRE_ADD_ONLY) %> >
			        <label for="rdoOBCtrl_Shiire<%=xIdx %>_1">追加のみ可</label>
			        &nbsp; &nbsp; 
			        <input type="radio" name="rdoOBCtrl_Shiire<%=xIdx %>" id="rdoOBCtrl_Shiire<%=xIdx %>_2" class="rdoOBCtrl_Shiire" <%=xDisableFlg_OBCtrl %> value="2"
			         onchange="asOnChange_SetteiLayerMeisai(<%=xIdx %>)" <%=cfCompareToChecked(xOBCtrlVal, 2) %> >
			        <label for="rdoOBCtrl_Shiire<%=xIdx %>_2">全て不可</label>  
                </td>
                <td class = "cell_field cell_left">
                    &nbsp; &nbsp;
                    <input type="radio" name="rdoOB_Priority<%=xIdx %>" id="rdoOB_Priority<%=xIdx %>_1" <%=xDisableFlg_Priority %> value="<%=P_CON_OBPRIORITY_ENABLED %>"
                     onchange="asOnChange_SetteiLayerMeisai(<%=xIdx %>)" <%=cfCompareToChecked(xPriorityVal, P_CON_OBPRIORITY_ENABLED) %> >
			        <label for="rdoOB_Priority<%=xIdx %>_1">可</label>
                    &nbsp; &nbsp;
                    <input type="radio" name="rdoOB_Priority<%=xIdx %>" id="rdoOB_Priority<%=xIdx %>_0" <%=xDisableFlg_Priority %> value="<%=P_CON_OBPRIORITY_DISABLED %>"
                     onchange="asOnChange_SetteiLayerMeisai(<%=xIdx %>)" <%=cfCompareToChecked(xPriorityVal, P_CON_OBPRIORITY_DISABLED) %> >
			        <label for="rdoOB_Priority<%=xIdx %>_0">不可</label>
                </td>
                <input type ="hidden" id = "hidShiiresakiCD<%=xIdx %>" value= "<% = CLng(aparrMeisaiData(P_CON_COL_XCOLUMN_CD,xIdx))%>" />
        	    <input type ="hidden" id = "hidChangeFlg<%=xIdx %>" value= "0" />
	        </tr>
	        
	        <%Next %>
	            
	    </table>
	    
	<%End If %>
    <br>
    <table width="850px">
        <img class="img_button right" name="imgCmdTempSave"  alt="登録"   src="<%= G_CON_IMG_BTN_SUB_INSERT%>">
    </table>
    
    <input type="hidden" id="hidDataCnt" name="hidDataCnt" value = "<%=UBound(aparrMeisaiData,2) %>">	<!--現在表示しているページのデータ件数-->    

<%
End Sub
%>