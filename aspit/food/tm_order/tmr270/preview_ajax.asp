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
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/hacchu_bunrui_gyotai/HacchuBunruiGyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/hacchu_bunrui_gyotai/HacchuBunruiGyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/hacchu_bunrui_tenpo/HacchuBunruiTenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/hacchu_bunrui_tenpo/HacchuBunruiTenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/gyotai/GyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/gyotai/GyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/hacchu_bunrui_gyotai/HacchuBunruiGyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/hacchu_bunrui_tenpo/HacchuBunruiTenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_order.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql_shokuzai.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmr270/const.asp"-->
<%
'************************************************************************
'*  ファイル名　  : preview_ajax.asp
'*  機能概要        : オーダブック作成のプレビュー画面を表示
'*  備考            :
'*  更新履歴        : Rev 14.4.24 新規作成 by 原田
'*                  : Rev 17.5.25 店舗ログイン時、企業名称に別の企業の名称が入ってしまう不具合を修正(help-857) by 末永
'*          　      : Rev 17.8.18 【保守対応】同一企業食材CDで異なる業者食材情報が紐付いたデータ存在時の内部エラー対応(help-1378) by 末永
'*                  : Rev 18.7.17 オーダブック印刷レスポンス改善※タイムアウト秒数延長30s→90s)（help-2494）by 末永
'*                  : Rev 19.5.23 オーダブック印刷レスポンス改善（s-954）by 末永
'************************************************************************
    '■変数宣言
    Dim agResult                '実行結果
        agResult = false
    Dim agDataNoneFlg           'true:データ有り　false:データ無し
    Dim apstrSysDate	        'ｼｽﾃﾑ日付
	Dim apstrSysDate_Sub	    'ｼｽﾃﾑ日付（年月日）
	Dim apstrSessionID          'セッションID
	Dim apintComType            '利用者区分
    Dim agObjArgument_Tenpo     '[VM企業店舗食材]使用関数の引数
    Dim agObjArgument_Gyotai    '[VM企業業態食材]使用関数の引数
    
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTbl()
    Dim xIdx
    
    Dim rptServer
    Dim fName
    Dim xobjSvf
    Dim bRunSuccess
	Dim iWhichRpt
	Dim apstrSql
    
    '帳票設定の取得項目
    Dim xstrJoinSql             '帳票表示設定情報取得用の結合SQL
    Dim xstrItemKigyoCD_L       '表示項目名_企業LCD
    Dim xstrItemKigyoNM_L       '表示項目名_企業L名称
    Dim xstrItemKigyoDisp_R     '表示項目名_企業R
    Dim xstrItemTenpoNM         '表示項目名_店舗名称
      
    'POST値    
    Dim apintFcKubun            'FC区分
    Dim aplngKigyoCd	        '企業コード（ﾕｰｻﾞにより変化）
    Dim apintUnit	            '発注分類設定単位
    Dim apintGyotaiCd	        '業態コード
    Dim apintTenpoCd	        '店舗コード
    Dim apstrHacchuCd	        '発注分類コード    
    Dim apintTitleCd	        'タイトルコード    
    Dim apintFormat             'フォーマット
    Dim apstrPhase              '帳票区分
    Dim apintPreviewMode        '出力順 １：通常プレビュー ２：仕入先プレビュー
    Dim apintFoodInfo           '食材情報
    Dim apstrKitenDay           '基準日
    Dim apstrGyomu_Or           '使用業務区分(発注・在庫)
    Dim apstrGyomuHacchu        '使用業務区分(発注でのみ使用)
    Dim apstrGyomuZaiko         '使用業務区分(在庫でのみ使用)
    Dim xintUpdateFlg           '更新フラグ(0:なし　1:あり)
	Dim xArrStrSiireCode        '仕入先CD(明細表示分)
    Dim xArrStrOutPut           '出力有り(明細表示分)
    Dim xArrStrNextPage         '改ページ有り(明細表示分)
    Dim xintMeisaiCount         '明細件数
    Dim xintTenpoIndex          '店舗INDEX
    Dim apstrKitenDay2          '基点日
    
	'■POSTされた値を取得
    apstrLogName     = cfRequestToCStr("strLogName")	    'ログ名
    apintFcKubun     = cfRequestToCInt("intFcMode", 0)      'FC区分
    aplngKigyoCd	 = cfRequestToCLng("lngKigyo", 0)       '企業コード（ﾕｰｻﾞにより変化）
    apintUnit	     = cfRequestToCInt("intUnit", 0)        '発注分類設定単位
    If apintFcKubun = G_CON_FC_MODE_SVR Then
        apintGyotaiCd	 = cfRequestToCStr("intGyotai")      '業態コード
        apintTenpoCd	 = cfRequestToCStr("intTenpo")       '店舗コード
    Else    
        apintGyotaiCd	 = cfRequestToCInt("intGyotai", 0)      '業態コード
        apintTenpoCd	 = cfRequestToCInt("intTenpo", 0)       '店舗コード
    End If
    apstrHacchuCd	 = cfRequestToCStr("strHacchuCd")       '発注分類コード    
    apintTitleCd	 = cfRequestToCInt("intTitleCd", 0)     'タイトルコード    
    apintFormat      = cfRequestToCInt("intFormat", 0)      'フォーマット
    apstrPhase       = cfRequestToCStr("hidPhase")          '帳票区分
    apintPreviewMode = cfRequestToCInt("intPreviewMode", 1) '出力順 １：通常プレビュー ２：仕入先プレビュー
    apintFoodInfo    = cfRequestToCInt("intFoodInfo", 0)    '食材情報
    apstrKitenDay    = cfRequestToCStr("strKitenDay")       '基点日
	apstrGyomu_Or    = cfRequestToCStr("strGyomuOr")        '使用業務区分(発注・在庫)
	apstrGyomuHacchu = cfRequestToCStr("strGyomuHacchu")    '使用業務区分(発注でのみ使用)
	apstrGyomuZaiko  = cfRequestToCStr("strGyomuZaiko")     '使用業務区分(在庫でのみ使用)
	xintUpdateFlg    = cfRequestToCInt("intMode",0)
    If xintUpdateFlg = 1 Then
        xArrStrSiireCode    = Split(cfRequestToCStr("strSiireCode_csv"),",")
        xArrStrOutPut       = Split(cfRequestToCStr("strOutPut_csv"),",")
        xArrStrNextPage     = Split(cfRequestToCStr("strNextPage_csv"),",")
        xintMeisaiCount     = cfRequestToCInt("intMeisaiCount",0)
    End IF
    xintTenpoIndex  = apintTenpoCd
    apstrKitenDay2  = cfRequestToCStr("strKitenDay2")     '基点日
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
	' 値セット
	'--------------------------------------------------	
	apstrSysDate = cfSetDatetime()
	apstrSysDate_Sub = Left(cfSetDatetime(),10)
	apstrSessionID  = session.SessionID
	apintComType    = Trim(Session("wk_ComType"))		
    apintFcMode     = G_CON_FC_MODE_NORMAL
    
    '----------------------------------------------
	'　店舗CD取得
	'----------------------------------------------
	'仕入ログイン時は変換無し
    If apstrComType = CON_SIIRE Then
        apintTenpoCd = apintTenpoCd	
    ElseIf apstrComType = CON_TENPO Then
    '店舗ログイン時は自店舗コード	    
        apintTenpoCd   = aplngTenpoCd        
    Else
        '◆設定単位（店舗）選択時
        If apintUnit <> P_CON_UNIT_GYOTAI then
            If apintTenpoCd <> 0 Then	
                If Not(afGetTenpo(apintTenpoCd, apintTenpoCd, G_CON_TENPO_KBN_ALL)) Then 
                    Response.Clear()
                    Response.Write("err")
	                Response.End
                End If
            End If
        End If
    End IF
        
	'<企業コード>
	If apstrComType = CON_SIIRE OR apintFcKubun = G_CON_FC_MODE_SEE OR apintFcKubun = G_CON_FC_MODE_SER Then
        aplngKigyoCd = aplngKigyoCd           '選択企業CD:Numeric(8, 0)
    ElseIf apintFcKubun = G_CON_FC_MODE_SVR Then
        If apintUnit = P_CON_UNIT_GYOTAI Then	
            aplngKigyoCd    = CLng(Left(apintGyotaiCd,8))
            apintGyotaiCd   = CLng(Right(apintGyotaiCd,4))
        Else
            aplngKigyoCd    = CLng(Left(apintTenpoCd,8))
            apintTenpoCd    = CLng(Right(apintTenpoCd,4))  
        End If   
    Else
        aplngKigyoCd = aplngLogonKigyoCd   'ﾛｸﾞｲﾝ企業CD:Numeric(8, 0)    
    End If
        
	'<共通SQL関数>
	Set agObjArgument_Tenpo = New Argument_TenpoShiyoShokuzai
	agObjArgument_Tenpo.Select_KigyoItem = True
	agObjArgument_Tenpo.Select_ShiiresakiItem = True
	
	'--仕入先ﾛｸﾞｲﾝ時
    If apstrComType = CON_SIIRE then
	    agObjArgument_Tenpo.Condition_KigyoCd = aplngKigyoCd
	End If	
	Set agObjArgument_Gyotai = New Argument_KigyoGyotaiShokuzai
	agObjArgument_Gyotai.Select_KigyoItem = True
	agObjArgument_Gyotai.Select_ShiiresakiItem = True
	
	'操作監視履歴(検索開始)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteLog(False,apstrSysDate)
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asMain()		
		
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	If Not agResult Then
	    Response.Write("err_ajax")
	Else
	    If agDataNoneFlg Then
	        If Not(afOpenReportHTML) Then 
		        Response.Write("err")
            End If
        Else
            Response.Write("data_none")
        End If                
	End If
	
	'操作監視履歴(検索終了)
    If PG_KANSHI="ON" Then
	    Call cfSrchWriteEndLog(false,apstrSysDate)
    End If
    
    '--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
%>

<%
Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 14.4.24 新規作成 by 原田
'*          　: Rev 14.10.8 企業非表示時エラーの不具合対応 by 福岡
'*            : Rev 17.5.25 店舗ログイン時、企業名称に別の企業の名称が入ってしまう不具合を修正(help-857) by 末永
'************************************************************************
    
    '--------------------------------------------------------
	' 店舗ログイン時、自店舗コードより店舗INDEXを取得
	'--------------------------------------------------------
    If apstrComType = CON_TENPO Then    
        If Not afGetTenpoIndex(xintTenpoIndex,aplngTenpoCd) Then
	        Exit Sub
        End If
    End If
    
    '--------------------------------------------------------
	' 明細表示用データを更新
	'--------------------------------------------------------
	If xintUpdateFlg = 1 Then
	    If Not afMeisai_Update() Then
		    Exit Sub
	    End If
	End If
	
	'----------------------------------
    ' ワークテーブルの作成（仕入先分）
    '----------------------------------
    If Not afCreateWk(0) Then
	    Exit Sub
    End If
    
    '----------------------------------
    ' ワークテーブルの作成（配送部門分）
    '----------------------------------
    If apstrComType <> CON_SIIRE then
        If Not afCreateWk(1) Then
	        Exit Sub
        End If
    End If
    
    '----------------------------------
    ' 帳票表示設定の取得
    '----------------------------------
	If apstrComType <> CON_SIIRE And apstrComType <> CON_TENPO Then		
        '店舗ログイン時の場合、企業CDと企業名称はログイン企業の情報を使用
		If Not cfGetRptDispConf(aplngLogonKigyoCd,aplngTenpoCd,apstrComType,"SVM_ｵｰﾀﾞｰﾌﾞｯｸ作成","企業CD","店舗CD",xstrJoinSql,xstrItemKigyoCD_L,xstrItemKigyoNM_L,xstrItemKigyoDisp_R,xstrItemTenpoNM,False) Then
		    Exit Sub
		End If
	End If

    '----------------------------------
    ' 帳票表示設定の変換(NULL→'')
    '----------------------------------
	If xstrItemKigyoCD_L = "NULL" Then
	    xstrItemKigyoCD_L = 0
	End If
	If xstrItemKigyoNM_L = "NULL" Then
	    xstrItemKigyoNM_L = "''"
	End If

	'----------------------------------
	' 企業情報の更新
	'----------------------------------
	If apstrComType <> CON_SIIRE And apstrComType <> CON_TENPO Then		
		If Not afUpdateKigyo() Then
	        Exit Sub
        End If
	End If		
	
	'----------------------------------
	' ワークデータ取得SQLの作成
	'----------------------------------
	apstrSql = afCreateSql()			
End Sub
%>

<%
'************************************************************************
'*  関数名　　: Function afMeisai_Update()
'*  機能概要　: 明細更新
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : Rev 14.4.24 新規作成 by 原田
'************************************************************************
Function afMeisai_Update()
    Dim xstrSiireCd     '仕入先コード
    
    afMeisai_Update = false
    
'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next
    objconn.BeginTrans
        
    For xIdx = 0 To xintMeisaiCount
	    Set xParameterList = New ParameterList
	    
	    '--------------------------------------------------------------
        '配送部門は「1xxxxxxxx（xxxx=仕入先CD）」なので右8桁を取得
        xstrSiireCd = CLng(Right(xArrStrSiireCode(xIdx),8))
        '--------------------------------------------------------------
            
        If apintUnit = P_CON_UNIT_GYOTAI Then
        '①業態の場合
            If Ccur(xArrStrSiireCode(xIdx))>100000000 then
		    '(a)配送部門データの場合
			    xSql = "DELETE FROM M_配送ｵｰﾀﾞﾌﾞｯｸ指定"
			    xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd 
			     xSql = xSql & "  AND 店舗CD=" & apintTenpoCd
			    xSql = xSql & "   AND 配送部門CD=" & xstrSiireCd
    			
			    If Not cfExecSql_Param(xSql, xParameterList, xTempCnt, "afMeisai_Update(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		            objConn.RollbackTrans
		            call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
		            Set xParameterList = Nothing
		            Exit Function
		        ELSE
		            call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xTempCnt)
	            End If
    			
			    xSql = "INSERT INTO M_配送ｵｰﾀﾞﾌﾞｯｸ指定 (企業CD,店舗CD,配送部門CD,OB表改ﾍﾟｰｼﾞ有無,OB表出力有無,ﾕｰｻﾞID,更新日付)"
			    xSql = xSql & " VALUES"
			    xSql = xSql & " (" & aplngKigyoCd
		        xSql = xSql & "," & apintTenpoCd
		        xSql = xSql & "," & xstrSiireCd
		        xSql = xSql & "," & xArrStrNextPage(xIdx)
		        xSql = xSql & "," & xArrStrOutPut(xIdx)
		        xSql = xSql & ",'" & apstrLogonUserId & "'"
		        xSql = xSql & ",'" & apstrSysDate & "')"
    			
			    If Not cfExecSql_Param(xSql, xParameterList, xTempCnt, "afMeisai_Update(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		            objConn.RollbackTrans
		            call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
		            Set xParameterList = Nothing
		            Exit Function
		        Else
		            call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xTempCnt)
	            End If
		    Else
            '(a)仕入先データの場合
                xSql = "DELETE FROM M_業態ｵｰﾀﾞﾌﾞｯｸ出力"
		        xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd 
		        xSql = xSql & "   AND 業態CD =" & apintGyotaiCd
		        xSql = xSql & "   AND 仕入先CD=" & xstrSiireCd
        		
    		    If Not cfExecSql_Param(xSql, xParameterList, xTempCnt, "afMeisai_Update(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		            objConn.RollbackTrans
		            call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
		            Set xParameterList = Nothing
		            Exit Function
		        Else
		            call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xTempCnt)
	            End If
    			   
		        xSql = "INSERT INTO M_業態ｵｰﾀﾞﾌﾞｯｸ出力 (企業CD,業態CD,仕入先CD,OB表改ﾍﾟｰｼﾞ有無,OB表出力有無,ﾕｰｻﾞID,更新日付)"
		        xSql = xSql & " VALUES"
		        xSql = xSql & " (" & aplngKigyoCd
		        xSql = xSql & "," & apintGyotaiCd
		        xSql = xSql & "," & xstrSiireCd
		        xSql = xSql & "," & xArrStrNextPage(xIdx)
		        xSql = xSql & "," & xArrStrOutPut(xIdx)
		        xSql = xSql & ",'" & apstrLogonUserId & "'"
		        xSql = xSql & ",'" & apstrSysDate & "')"
        			
		        If Not cfExecSql_Param(xSql, xParameterList, xTempCnt, "afMeisai_Update(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		            objConn.RollbackTrans
		            call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
		            Set xParameterList = Nothing
		            Exit Function
		        Else
		            call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xTempCnt)
	            End If
	        End If
		Else  
        '②店舗の場合
            If Ccur(xArrStrSiireCode(xIdx))>100000000 then
		    '(a)配送部門データの場合
			    xSql = "DELETE FROM M_配送ｵｰﾀﾞﾌﾞｯｸ指定"
			    xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd
			    xSql = xSql & "   AND 店舗CD=" & apintTenpoCd
			    xSql = xSql & "   AND 配送部門CD=" & xstrSiireCd
    			
			    If Not cfExecSql_Param(xSql, xParameterList, xTempCnt, "afMeisai_Update(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		            objConn.RollbackTrans
		            call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
		            Set xParameterList = Nothing
		            Exit Function
		        Else
		            call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xTempCnt)
	            End If
    			
			    xSql = "INSERT INTO M_配送ｵｰﾀﾞﾌﾞｯｸ指定 (企業CD,店舗CD,配送部門CD,OB表改ﾍﾟｰｼﾞ有無,OB表出力有無,ﾕｰｻﾞID,更新日付)"
			    xSql = xSql & " VALUES"
			    xSql = xSql & " (" & aplngKigyoCd
		        xSql = xSql & "," & apintTenpoCd
		        xSql = xSql & "," & xstrSiireCd
		        xSql = xSql & "," & xArrStrNextPage(xIdx)
		        xSql = xSql & "," & xArrStrOutPut(xIdx)
		        xSql = xSql & ",'" & apstrLogonUserId & "'"
		        xSql = xSql & ",'" & apstrSysDate & "')"
    			
			    If Not cfExecSql_Param(xSql, xParameterList, xTempCnt, "afMeisai_Update(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		            objConn.RollbackTrans
		            call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
		            Set xParameterList = Nothing
		            Exit Function
		        Else
		            call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xTempCnt)
	            End If
		    Else
		    '(b)仕入先データの場合（店舗CD＝0の場合）        
			    if ccur(apintTenpoCd)=0 then
				    xSql = "DELETE FROM M_店舗仕入先選択"
				    xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd
				    xSql = xSql & "   AND 店舗CD=" & apintTenpoCd
				    xSql = xSql & "   AND 仕入先CD=" & xstrSiireCd
    			
				    If Not cfExecSql_Param(xSql, xParameterList, xTempCnt, "afMeisai_Update(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		                objConn.RollbackTrans
		                call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
		                Set xParameterList = Nothing
		                Exit Function
		            ELSE
		                call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xTempCnt)
	                End If

				    xSql = "INSERT INTO M_店舗仕入先選択 (企業CD,店舗CD,仕入先CD,OB表改ﾍﾟｰｼﾞ有無,OB表出力有無,ﾕｰｻﾞID,更新日付)"
				    xSql = xSql & " VALUES"
				    xSql = xSql & " (" & aplngKigyoCd
		            xSql = xSql & "," & apintTenpoCd
		            xSql = xSql & "," & xstrSiireCd
		            xSql = xSql & "," & xArrStrNextPage(xIdx)
		            xSql = xSql & "," & xArrStrOutPut(xIdx)
		            xSql = xSql & ",'" & apstrLogonUserId & "'"
		            xSql = xSql & ",'" & apstrSysDate & "')"
    			
				    If Not cfExecSql_Param(xSql, xParameterList, xTempCnt, "afMeisai_Update(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		                objConn.RollbackTrans
		                call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
		                Set xParameterList = Nothing
		                Exit Function
		            Else
		                call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xTempCnt)
	                End If
			    Else
			    '(c)仕入先データの場合（店舗CD≠0の場合）				
				    xSql = "UPDATE M_店舗仕入先選択 SET "
				    xSql = xSql & " OB表改ﾍﾟｰｼﾞ有無=" & xArrStrNextPage(xIdx)
				    xSql = xSql & ",OB表出力有無=" & xArrStrOutPut(xIdx)
				    xSql = xSql & ",ﾕｰｻﾞID='" & apstrLogonUserId & "'"
				    xSql = xSql & ",更新日付='" & apstrSysDate & "'"
				    xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd
				    xSql = xSql & "   AND 店舗CD=" & apintTenpoCd
				    xSql = xSql & "   AND 仕入先CD=" & xstrSiireCd
    			
				    If Not cfExecSql_Param(xSql, xParameterList, xTempCnt, "afMeisai_Update(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		                objConn.RollbackTrans
		                call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
		                Set xParameterList = Nothing
		                Exit Function
		            Else
		                call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xTempCnt)
	                End If
			    End If
		    End If
		End If
	Next
    
    objConn.CommitTrans
    afMeisai_Update = true
    
End Function
%>

<% 
Function afCreateWk(pKbn)
'************************************************************************
'*  関数名　　: afCreateWk() 
'*  機能概要　: WK作成部分をafOpenRptより分離
'*  引数　　　: pKbn 0…仕入先分　1…配送部門分
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 14.4.24 新規作成 by 原田
'*          　: Rev 17.8.18 【保守対応】同一企業食材CDで異なる業者食材情報が紐付いたデータ存在時の内部エラー対応(help-1378) by 末永
'*            : Rev 18.7.17 オーダブック印刷レスポンス改善※タイムアウト秒数延長30s→90s)（help-2494）by 末永
'*            : Rev 19.5.23 オーダブック印刷レスポンス改善（s-954）by 末永
'************************************************************************
on error resume next
    afCreateWk = false
    
    Set xParameterList = New ParameterList
    
	    'SQL文(条件緩めにまずは一時テーブルにINSERT)
    xSql = ""
    xSql = xSql & "SELECT TBL_食材.* INTO #temp_tmr270_Work FROM ("
    If apintUnit = P_CON_UNIT_GYOTAI Then
    '①業態の場合
	    xSql = xSql & "         SELECT 企業CD,業態CD KEYCD,企業食材CD,企業食材名称,大分類CD,中分類CD,配送部門CD"
	    xSql = xSql & "           ,CASE WHEN 新仕入先開始日> ? THEN 仕入先CD ELSE 新仕入先CD END 仕入先CD"
		xSql = xSql & "           ,CASE WHEN 新仕入先開始日> ? THEN 業者食材CD ELSE 新業者食材CD END 業者食材CD"
		xSql = xSql & "           ,CASE WHEN 新仕入先開始日> ? THEN 規格 ELSE 新規格 END 規格"
		xSql = xSql & "           ,CASE WHEN 配送部門CD <> 0 THEN 本部発注単位 ELSE CASE WHEN 新仕入先開始日> ? THEN 発注単位 ELSE 新発注単位 END END 発注単位"
		xSql = xSql & "           ,CASE WHEN 新仕入先開始日> ? THEN 取扱開始日 ELSE 新取扱開始日 END 取扱開始日"
		xSql = xSql & "           ,CASE WHEN 新仕入先開始日> ? THEN 取扱終了日 ELSE 新取扱終了日 END 取扱終了日"
		Call xParameterList.AddVarchar(apstrSysDate_Sub, 10)    'ｼｽﾃﾑ日付…Varchar(10)
		Call xParameterList.AddVarchar(apstrSysDate_Sub, 10)    'ｼｽﾃﾑ日付…Varchar(10)
		Call xParameterList.AddVarchar(apstrSysDate_Sub, 10)    'ｼｽﾃﾑ日付…Varchar(10)
		Call xParameterList.AddVarchar(apstrSysDate_Sub, 10)    'ｼｽﾃﾑ日付…Varchar(10)
		Call xParameterList.AddVarchar(apstrSysDate_Sub, 10)    'ｼｽﾃﾑ日付…Varchar(10)
		Call xParameterList.AddVarchar(apstrSysDate_Sub, 10)    'ｼｽﾃﾑ日付…Varchar(10)		
		xSql = xSql & "            FROM (" & cfGetSubQuery_KigyoGyotaiShokuzai(agObjArgument_Gyotai) & ") AS VM_企業業態食材 WHERE 企業CD = ? "
		Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD…Numeric(8, 0)	
		
		'仕入ログイン時
		If apintComType = CON_SIIRE Then
		    '未承認分をUNION'-------------------------------------------------------------------------------------------------------------
		    xSql = xSql & " UNION SELECT a.企業CD,M_業態.業態CD,a.企業食材CD,a.企業食材名称,a.大分類CD,a.中分類CD, ISNULL(配送部門CD,0)"
		    xSql = xSql & "             ,業者CD 仕入先CD, 業者食材CD, 規格, 発注単位, 取扱開始日, 取扱終了日 "
		    xSql = xSql & "     FROM M_業者企業食材 a WITH(NOLOCK)"
		    xSql = xSql & "     LEFT JOIN M_企業食材 b WITH(NOLOCK)"
		    xSql = xSql & "     ON b.企業CD = a.企業CD "
		    xSql = xSql & "     AND b.企業食材CD = a.企業食材CD "
		    xSql = xSql & "     LEFT JOIN M_業態 WITH(NOLOCK)"
		    xSql = xSql & "     ON M_業態.企業CD = a.企業CD "
		    xSql = xSql & "     WHERE a.企業CD= ? "
		    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD…Numeric(8, 0)	
		    xSql = xSql & "     and not exists( "
		    xSql = xSql & "         select * "
		    xSql = xSql & "         from M_業者企業食材 WITH(NOLOCK)"
		    xSql = xSql & "         where 企業CD=a.企業CD "
		    xSql = xSql & "         and 企業食材CD = a.企業食材CD "
		    xSql = xSql & "         and isnull(修正日付,登録日付) > isnull(a.修正日付,a.登録日付) "
		    xSql = xSql & "         ) "
		    xSql = xSql & "     and 企業反映日付 is null "	
		    '-----------------------------------------------------------------------------------------------------------------------------
		End If
		
        
    Else
    '②店舗の場合	 
		xSql = xSql & "         SELECT VM_企業店舗食材.企業CD,VM_企業店舗食材.店舗CD KEYCD,企業食材CD,企業食材名称,大分類CD,中分類CD,配送部門CD,仕入先CD,業者食材CD,規格,取扱開始日,取扱終了日"
		xSql = xSql & "           ,CASE WHEN 配送部門CD <> 0 THEN 本部発注単位 ELSE 発注単位 END 発注単位 "		
		xSql = xSql & "            FROM (" & cfGetSubQuery_TenpoShiyoShokuzai(agObjArgument_Tenpo) & ") AS VM_企業店舗食材"
		'---------仕入先ﾛｸﾞｲﾝ対応--------------------------------
	    If apintComType = CON_SIIRE Then 
		    xSql = xSql & " WHERE 企業CD= ? "
		    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '企業CD…Numeric(8, 0)
		    If apintTenpoCd <> 0 Then 
		        xSql = xSql & " AND 店舗CD= ? "
		        Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)  '店舗CD…Numeric(4, 0)
		    End If
	    Else	    
		    xSql = xSql & "             INNER JOIN ("
		    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcKubun,aplngLogonKigyoCd,apstrLogonUserId,apintTenpoKbn,apstrKitenDay,aplngKigyoCd,xintTenpoIndex,xParameterList)
		    xSql = xSql & "             ) AS WK_選択"
	        xSql = xSql & "             ON  VM_企業店舗食材.企業CD = WK_選択.企業CD"
	        xSql = xSql & "             AND VM_企業店舗食材.店舗CD = WK_選択.店舗CD"	
	    End If
	    xSql = xSql & "             AND VM_企業店舗食材.開始日 <= ? "
        xSql = xSql & "             AND VM_企業店舗食材.終了日 > ? "
        Call xParameterList.AddVarchar(apstrSysDate_Sub, 10)            'ｼｽﾃﾑ日付…Varchar(10)		
        Call xParameterList.AddVarchar(apstrSysDate_Sub, 10)            'ｼｽﾃﾑ日付…Varchar(10)		  
      
	    '仕入ログイン時
		If apintComType = CON_SIIRE Then
	        '未承認分をUNION'-------------------------------------------------------------------------------------------------------------
		    xSql = xSql & " UNION SELECT a.企業CD,M_店舗.店舗CD,a.企業食材CD,a.企業食材名称,a.大分類CD,a.中分類CD, ISNULL(配送部門CD,0)"
		    xSql = xSql & "             ,業者CD 仕入先CD, 業者食材CD, 規格, 取扱開始日, 取扱終了日, 発注単位 "
		    xSql = xSql & "     FROM M_業者企業食材 a WITH(NOLOCK)"
		    xSql = xSql & "     LEFT JOIN M_企業食材 b WITH(NOLOCK)"
		    xSql = xSql & "     ON b.企業CD = a.企業CD "
		    xSql = xSql & "     AND b.企業食材CD = a.企業食材CD "
		    xSql = xSql & "     LEFT JOIN M_店舗 WITH(NOLOCK)"
		    xSql = xSql & "     ON M_店舗.企業CD = a.企業CD "
		    xSql = xSql & "     WHERE a.企業CD= ? "
		    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD…Numeric(8, 0)	
		    xSql = xSql & "     and not exists( "
		    xSql = xSql & "         select * "
		    xSql = xSql & "         from M_業者企業食材 WITH(NOLOCK)"
		    xSql = xSql & "         where 企業CD=a.企業CD "
		    xSql = xSql & "         and 企業食材CD = a.企業食材CD "
		    xSql = xSql & "         and isnull(修正日付,登録日付) > isnull(a.修正日付,a.登録日付) "
		    xSql = xSql & "         ) "
		    xSql = xSql & "     and 企業反映日付 is null "	
		    '-----------------------------------------------------------------------------------------------------------------------------
        Else
            xSql = xSql & " WHERE VM_企業店舗食材.企業CD = ?"	
            Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD…Numeric(8, 0)	        
		End If


    End If
    xSql = xSql & ") AS TBL_食材"
    xSql = xSql & " INNER JOIN "
    If apintUnit = P_CON_UNIT_GYOTAI Then
        xSql = xSql & "  ( SELECT M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD KEYCD, M_業態ｵｰﾀﾞﾌﾞｯｸ.* FROM M_業態ｵｰﾀﾞﾌﾞｯｸ WITH(NOLOCK)"
    Else 
        xSql = xSql & "  ( SELECT M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD KEYCD, M_ｵｰﾀﾞﾌﾞｯｸ.* FROM M_ｵｰﾀﾞﾌﾞｯｸ WITH(NOLOCK)"
    End If
	xSql = xSql & ") AS TBL_ｵｰﾀﾞﾌﾞｯｸ "
	xSql = xSql & "   ON TBL_ｵｰﾀﾞﾌﾞｯｸ.企業CD=TBL_食材.企業CD"
	xSql = xSql & "  AND TBL_ｵｰﾀﾞﾌﾞｯｸ.KEYCD=TBL_食材.KEYCD"
	xSql = xSql & "  AND TBL_ｵｰﾀﾞﾌﾞｯｸ.食材CD=TBL_食材.企業食材CD"

    xSql = xSql & " WHERE TBL_食材.企業CD= ? "
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '企業CD…Numeric(8, 0)
	If apintComType = CON_SIIRE Then
        xSql = xSql & " AND TBL_食材.仕入先CD = ?"	
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     'ﾛｸﾞｲﾝCD…Numeric(8, 0)	   
    End If
    xSql = xSql & ";"


    'SQL文(一時テーブルを利用し[SVM_ｵｰﾀﾞｰﾌﾞｯｸ作成]へINSERT)
	xSql = xSql & " INSERT INTO SVM_ｵｰﾀﾞｰﾌﾞｯｸ作成 ( "
	xSql = xSql & " SESSIONID"
	xSql = xSql & ",作成日時"
	xSql = xSql & ",業店区分"
	xSql = xSql & ",出力ﾊﾟﾀｰﾝ"
	xSql = xSql & ",ｺｰﾄﾞ出力ﾌﾗｸﾞ"
	xSql = xSql & ",備考"
	xSql = xSql & ",改ページCD"
	xSql = xSql & ",企業CD"
	xSql = xSql & ",企業名称L"
	xSql = xSql & ",店舗CD"
	xSql = xSql & ",店舗名称"
	xSql = xSql & ",店舗TEL"
	xSql = xSql & ",店舗FAX"
	xSql = xSql & ",発注分類CD"
	xSql = xSql & ",発注分類名称"
	xSql = xSql & ",仕入先CD"
	xSql = xSql & ",仕入先名称"
	xSql = xSql & ",優先順位"
	xSql = xSql & ",食材CD"
	xSql = xSql & ",商品名称"
	xSql = xSql & ",規格"
	xSql = xSql & ",発注単位"
	xSql = xSql & ",大分類CD"
	xSql = xSql & ",大分類名称"
	xSql = xSql & ",中分類CD"
	xSql = xSql & ",ﾌｪｰｽﾞ"
	xSql = xSql & ",ﾀｲﾄﾙCD"
	xSql = xSql & ",ﾀｲﾄﾙ1"
	xSql = xSql & ",ﾀｲﾄﾙ2"
	xSql = xSql & ",食材優先順位"
	xSql = xSql & ",取扱開始日"
	xSql = xSql & ",取扱終了日"
	xSql = xSql & ",使用期間)"
	
	'取得項目
	xSql = xSql & " SELECT DISTINCT"
	xSql = xSql & " '" & apstrSessionID & "'"
	xSql = xSql & ",'" & apstrSysDate & "'"
	xSql = xSql & "," & apintUnit 
	xSql = xSql & "," & apintFormat
	xSql = xSql & "," & apintFoodInfo 
	xSql = xSql & ",M_企業修正.備考"
	xSql = xSql & ",CASE WHEN OB表改ﾍﾟｰｼﾞ有無 = 0 OR OB表改ﾍﾟｰｼﾞ有無 IS NULL THEN"
	xSql = xSql & "      RIGHT('0000'+CONVERT(VARCHAR,TBL_ｵｰﾀﾞﾌﾞｯｸ.KEYCD),4)+RIGHT('0000'+CONVERT(VARCHAR,TBL_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD),4)+'000000000000'"
	xSql = xSql & " ELSE RIGHT('0000'+CONVERT(VARCHAR,TBL_ｵｰﾀﾞﾌﾞｯｸ.KEYCD),4)+RIGHT('0000'+CONVERT(VARCHAR,TBL_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD),4)+RIGHT('0000'+CONVERT(VARCHAR,仕入先優先順位),4)"
	If Cint(pKbn)=0 Then
		xSql = xSql & "+RIGHT('00000000'+CONVERT(VARCHAR,TBL_食材.仕入先CD),8) END"
	Else
		xSql = xSql & "+RIGHT('00000000'+CONVERT(VARCHAR,TBL_食材.配送部門CD),8) END"
	End If
	xSql = xSql & ",M_企業.企業CD"
	xSql = xSql & ",M_企業.企業略称"
	xSql = xSql & ",TBL_ｵｰﾀﾞﾌﾞｯｸ.KEYCD"
	xSql = xSql & ",TBL_KEY.KEY名称"
	xSql = xSql & ",TBL_KEY.電話番号"
	xSql = xSql & ",TBL_KEY.FAX番号"
	xSql = xSql & ",TBL_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD"
	xSql = xSql & ",発注分類名称"
	If CInt(pKbn)=0 then
		xSql = xSql & ",M_企業仕入先.仕入先CD"
		xSql = xSql & ",M_企業仕入先.仕入先略称"
	Else
		xSql = xSql & ",TBL_食材.配送部門CD"
		xSql = xSql & ",WK_配送.配送部門名"
	End If
	If apintPreviewMode= P_CON_OUTPUT_SHOKUZAI Then
		xSql = xSql & ",ISNULL(TBL_ｵｰﾀﾞﾌﾞｯｸ.優先順位,9999)"
	Else
		xSql = xSql & ",ISNULL(仕入先優先順位,9999)"
	End If	
	xSql = xSql & ",TBL_ｵｰﾀﾞﾌﾞｯｸ.食材CD"
	xSql = xSql & ",TBL_食材.企業食材名称"
	
	Select Case apintFoodInfo
	Case 1	'規格
		xSql = xSql & ",TBL_食材.規格"
	Case 2	'業者食材ｺｰﾄﾞ
		If Request("hidPhase")="" Then
			xSql = xSql & "+CASE WHEN TBL_食材.規格 IS NULL OR TBL_食材.規格=''"
			xSql = xSql & " THEN '' ELSE ' 【' + TBL_食材.規格 + '】' END"
		End If
		xSql = xSql & ",TBL_食材.業者食材CD"
	Case 3	'企業食材ｺｰﾄﾞ
		If Request("hidPhase")="" Then
			xSql = xSql & "+CASE WHEN TBL_食材.規格 IS NULL OR TBL_食材.規格=''"
			xSql = xSql & " THEN '' ELSE ' 【' + TBL_食材.規格 + '】' END"
		End If
		xSql = xSql & ",TBL_食材.企業食材CD"
	End Select
	
	xSql = xSql & ",M_単位.単位名称"
	xSql = xSql & ",TBL_食材.大分類CD"
	xSql = xSql & ",M_大分類.大分類名称"
	xSql = xSql & ",TBL_食材.中分類CD"
	If apstrPhase="" Then
		xSql = xSql & ",0" 
	Else
		xSql = xSql & apstrPhase
	End If
	xSql = xSql & "," & apintTitleCd
	xSql = xSql & ",WK_ﾀｲﾄﾙ.ﾀｲﾄﾙ1"
	xSql = xSql & ",WK_ﾀｲﾄﾙ.ﾀｲﾄﾙ2"
	xSql = xSql & ",TBL_ｵｰﾀﾞﾌﾞｯｸ.優先順位"
	xSql = xSql & ",TBL_食材.取扱開始日"
	xSql = xSql & ",TBL_食材.取扱終了日"
	xSql = xSql & ", ISNULL(CASE 使用開始日 WHEN '0000/00/00' THEN CASE 使用終了日 WHEN '9999/99/99' THEN '設定無し' ELSE "
	xSql = xSql & "	'～'+LEFT(使用終了日,4)+'年'+SUBSTRING(使用終了日,6,2)+'月'+RIGHT(使用終了日,2)+'日' END"
	xSql = xSql & " ELSE CASE 使用終了日 WHEN '9999/99/99' THEN LEFT(使用開始日,4)+'年'+SUBSTRING(使用開始日,6,2)+'月'+RIGHT(使用開始日,2)+'日'+'～' ELSE "
	xSql = xSql & "	LEFT(使用開始日,4)+'年'+SUBSTRING(使用開始日,6,2)+'月'+RIGHT(使用開始日,2)+'日'+'～'+"
	xSql = xSql & "	LEFT(使用終了日,4)+'年'+SUBSTRING(使用終了日,6,2)+'月'+RIGHT(使用終了日,2)+'日' END"
	xSql = xSql & " END,'設定無し')"
			
    If apintUnit = P_CON_UNIT_GYOTAI Then
    '①業態の場合
	    xSql = xSql & " FROM ( SELECT M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD KEYCD, M_業態ｵｰﾀﾞﾌﾞｯｸ.* FROM M_業態ｵｰﾀﾞﾌﾞｯｸ WITH(NOLOCK)"
	    
	    xSql = xSql & " WHERE M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD=? "
	    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)         '企業CD…Numeric(8, 0)
	    If apintGyotaiCd <> 0 Then 
	        xSql = xSql & " AND 業態CD = ? "
	        Call xParameterList.AddNumeric(apintGyotaiCd, 4, 0) '業態CD…Numeric(4, 0)
	    ElseIF apstrComType = CON_TENPO Then
	    '店舗ログイン時は自店舗コードで業態を絞り込む
	        xSql = xSql & " AND 業態CD = (Select 業態CD FROM M_店舗 WITH(NOLOCK) WHERE 企業CD = ? AND 店舗CD = ?) "  
	        Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)         '企業CD…Numeric(8, 0)
	        Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)          '店舗CD…Numeric(4, 0)
	    End If	
	       
	    If Left(CLng(apstrHacchuCd),1) <> "0" Then
	        xSql = xSql & " AND 発注分類CD IN (" & apstrHacchuCd & ")"  '発注分類CD
	    End If
	    
	    
	    
	    '----基準日-------------------------------------------------
	    xSql = xSql & "     AND EXISTS ( "
        xSql = xSql & "         SELECT * "
        xSql = xSql & "         FROM M_業態発注分類 WITH(NOLOCK)"
        xSql = xSql & "         WHERE 企業CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD "
        xSql = xSql & "         AND 業態CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD "
        xSql = xSql & "         AND 発注分類CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD "
        If apstrKitenDay <> "9999/99/99" Then
            xSql = xSql & "     AND 使用開始日 <= '" & apstrKitenDay & "'"  '※基準日指定有の場合
            xSql = xSql & "     AND 使用終了日 >= '" & apstrKitenDay & "'"  '※基準日指定有の場合
        End If
        '◆使用業務区分が入力済みの場合
        If apstrGyomu_Or = "true" OR apstrGyomuHacchu = "true" OR apstrGyomuZaiko = "true" Then
            xSql = xSql & " AND( " 
            
            If apstrGyomu_Or = "true" Then  '※在庫・発注で使用ﾁｪｯｸONの場合
                xSql = xSql & " 使用区分 = 0 "
                If apstrGyomuHacchu = "true" OR apstrGyomuZaiko = "true" Then
                    xSql = xSql & " OR "
                End If
            End If
            
            If apstrGyomuHacchu = "true" Then   '※発注でのみ使用ﾁｪｯｸONの場合
                xSql = xSql & " 使用区分 = 1 "
                If apstrGyomuZaiko = "true" Then
                    xSql = xSql & " OR "
                End If
            End If
            
            If apstrGyomuZaiko = "true" Then    '※在庫でのみ使用ﾁｪｯｸONの場合
                xSql = xSql & " 使用区分 = 2 "
            End If            
            xSql = xSql & " ) " 
        End If
        xSql = xSql & " ) "
        '---------------------------------------------------------
        
	    xSql = xSql & ") AS TBL_ｵｰﾀﾞﾌﾞｯｸ "

		xSql = xSql & " LEFT JOIN #temp_tmr270_Work AS TBL_食材"							
		xSql = xSql & "   ON TBL_ｵｰﾀﾞﾌﾞｯｸ.企業CD=TBL_食材.企業CD"
		xSql = xSql & "  AND TBL_ｵｰﾀﾞﾌﾞｯｸ.KEYCD=TBL_食材.KEYCD"
		xSql = xSql & "  AND TBL_ｵｰﾀﾞﾌﾞｯｸ.食材CD=TBL_食材.企業食材CD"
		
		If Cint(pKbn)=0 Then
		'（A）仕入先データ抽出用SQL ----------------------------------------------------------------------------------------------------------------------
		    xSql = xSql & " LEFT JOIN (SELECT *,0 仕入先優先順位 FROM M_業態ｵｰﾀﾞﾌﾞｯｸ出力 WITH(NOLOCK) WHERE 企業CD= ? AND 業態CD= ? ) M_業態ｵｰﾀﾞﾌﾞｯｸ出力"
		    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)        '企業CD…Numeric(8, 0)
		    Call xParameterList.AddNumeric(apintGyotaiCd, 4, 0) '業態CD…Numeric(4, 0)
		    xSql = xSql & "   ON TBL_食材.企業CD=M_業態ｵｰﾀﾞﾌﾞｯｸ出力.企業CD"
		    xSql = xSql & "  AND TBL_食材.仕入先CD=M_業態ｵｰﾀﾞﾌﾞｯｸ出力.仕入先CD"
		Else
		'（B）配送部門データ抽出用SQL ----------------------------------------------------------------------------------------------------------------------
		    xSql = xSql & " LEFT JOIN (SELECT *,99999 仕入先優先順位 FROM M_配送ｵｰﾀﾞﾌﾞｯｸ指定 WITH(NOLOCK) WHERE 企業CD= ? AND 店舗CD= 0 ) M_店舗仕入先選択"
		    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)        '企業CD…Numeric(8, 0)		
		    xSql = xSql & "   ON TBL_食材.企業CD=M_店舗仕入先選択.企業CD"
		    xSql = xSql & "  AND TBL_食材.配送部門CD=M_店舗仕入先選択.配送部門CD"
		    xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD 配送部門CD,店舗名称 配送部門名 FROM M_店舗 WITH(NOLOCK) WHERE 店舗区分=2 AND 企業CD = ? ) WK_配送"
		    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)            '企業CD…Numeric(8, 0)
		    xSql = xSql & "   ON TBL_食材.企業CD=WK_配送.企業CD"
		    xSql = xSql & "  AND TBL_食材.配送部門CD=WK_配送.配送部門CD"
		End If		
		
		xSql = xSql & " LEFT JOIN (SELECT *,'' 電話番号,'' FAX番号,業態名称 KEY名称 FROM M_業態 WITH(NOLOCK)) TBL_KEY"
		xSql = xSql & "   ON TBL_ｵｰﾀﾞﾌﾞｯｸ.企業CD=TBL_KEY.企業CD"
		xSql = xSql & "  AND TBL_ｵｰﾀﾞﾌﾞｯｸ.KEYCD=TBL_KEY.業態CD"
		xSql = xSql & " LEFT JOIN M_業態発注分類 WITH(NOLOCK)"
		xSql = xSql & "   ON TBL_ｵｰﾀﾞﾌﾞｯｸ.企業CD = M_業態発注分類.企業CD"
		xSql = xSql & "  AND TBL_ｵｰﾀﾞﾌﾞｯｸ.業態CD = M_業態発注分類.業態CD"
		xSql = xSql & "  AND TBL_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = M_業態発注分類.発注分類CD"	
	Else
	'②店舗の場合	    
		xSql = xSql & " FROM (SELECT M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD KEYCD,M_ｵｰﾀﾞﾌﾞｯｸ.* FROM M_ｵｰﾀﾞﾌﾞｯｸ WITH(NOLOCK)"
		'---------仕入先ﾛｸﾞｲﾝ対応--------------------------------
		If apintComType = CON_SIIRE Then 
		    xSql = xSql & " WHERE 企業CD= ? "
		    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD…Numeric(8, 0)
		    If apintTenpoCd <> 0 Then 
		        xSql = xSql & " AND 店舗CD= ? "
		        Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)  '店舗CD…Numeric(4, 0)
		    End If
		    If Left(CLng(apstrHacchuCd),1) <> "0" Then
	            xSql = xSql & " AND 発注分類CD IN (" & apstrHacchuCd & ")"
	        End If
	    Else
		    xSql = xSql & "       INNER JOIN ("
		    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode,aplngLogonKigyoCd,apstrLogonUserId,apintTenpoKbn,apstrKitenDay,aplngKigyoCd,xintTenpoIndex,xParameterList)
		    xSql = xSql & "     ) AS WK_選択"
	        xSql = xSql & "     ON  M_ｵｰﾀﾞﾌﾞｯｸ.企業CD = WK_選択.企業CD"
	        xSql = xSql & "     AND M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD = WK_選択.店舗CD"
	        If Left(CLng(apstrHacchuCd),1) <> "0" Then
	            xSql = xSql & " WHERE 発注分類CD IN (" & apstrHacchuCd & ")"
	        End If
	    End If
	    
	    '----基準日-------------------------------------------------
	    xSql = xSql & "     AND EXISTS ( "
        xSql = xSql & "         SELECT * "
        xSql = xSql & "         FROM M_発注分類 WITH(NOLOCK) "
        xSql = xSql & "         WHERE 企業CD = M_ｵｰﾀﾞﾌﾞｯｸ.企業CD "
        xSql = xSql & "         AND 店舗CD = M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD "
        xSql = xSql & "         AND 発注分類CD = M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD "
        If apstrKitenDay <> "9999/99/99" Then
            xSql = xSql & "     AND 使用開始日 <= '" & apstrKitenDay & "'"  '※基準日指定有の場合
            xSql = xSql & "     AND 使用終了日 >= '" & apstrKitenDay & "'"  '※基準日指定有の場合
        End If
        '◆使用業務区分が入力済みの場合
        If apstrGyomu_Or = "true" OR apstrGyomuHacchu = "true" OR apstrGyomuZaiko = "true" Then
            xSql = xSql & " AND( " 
            
            If apstrGyomu_Or = "true" Then  '※在庫・発注で使用ﾁｪｯｸONの場合
                xSql = xSql & " 使用区分 = 0 "
                If apstrGyomuHacchu = "true" OR apstrGyomuZaiko = "true" Then
                    xSql = xSql & " OR "
                End If
            End If
            
            If apstrGyomuHacchu = "true" Then   '※発注でのみ使用ﾁｪｯｸONの場合
                xSql = xSql & " 使用区分 = 1 "
                If apstrGyomuZaiko = "true" Then
                    xSql = xSql & " OR "
                End If
            End If
            
            If apstrGyomuZaiko = "true" Then    '※在庫でのみ使用ﾁｪｯｸONの場合
                xSql = xSql & " 使用区分 = 2 "
            End If            
            xSql = xSql & " ) " 
        End If
	    xSql = xSql & " ) "
	    '---------------------------------------------------------   	    
	    
		xSql = xSql & ") TBL_ｵｰﾀﾞﾌﾞｯｸ"

        xSql = xSql & " LEFT JOIN #temp_tmr270_Work AS TBL_食材"	
		xSql = xSql & "   ON TBL_ｵｰﾀﾞﾌﾞｯｸ.企業CD=TBL_食材.企業CD"
		xSql = xSql & "  AND TBL_ｵｰﾀﾞﾌﾞｯｸ.KEYCD=TBL_食材.KEYCD"
		xSql = xSql & "  AND TBL_ｵｰﾀﾞﾌﾞｯｸ.食材CD=TBL_食材.企業食材CD"

		If Cint(pKbn)=0 Then
		    '(A)仕入先データ抽出用SQL----------------------------------------------------------		
		    If CINT(apintTenpoCd) = 0 Then
		    '(a)店舗未選択の場合
			    xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD,仕入先CD,優先順位 仕入先優先順位 FROM M_店舗仕入先選択 WITH(NOLOCK)"
			    xSql = xSql & " WHERE 企業CD = ? "
			    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)         '企業CD…Numeric(8, 0)
			    xSql = xSql & ") WK_仕入先順位"
			    xSql = xSql & "   ON TBL_食材.企業CD=WK_仕入先順位.企業CD"
			    xSql = xSql & "  AND TBL_食材.KEYCD=WK_仕入先順位.店舗CD"
			    xSql = xSql & "  AND TBL_食材.仕入先CD=WK_仕入先順位.仕入先CD"
			    xSql = xSql & " LEFT JOIN (SELECT M_店舗仕入先選択.* FROM M_店舗仕入先選択"
		        '------------------------------------------------------------------------------------
		        xSql = xSql & "             WHERE 企業CD = ? "
		        xSql = xSql & "               AND 店舗CD = 0 "
		        Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)         '企業CD…Numeric(8, 0)
		        xSql = xSql & ") M_店舗仕入先選択"
		        '------------------------------------------------------------------------------------	            
			    xSql = xSql & "   ON TBL_食材.企業CD   = M_店舗仕入先選択.企業CD"
			    xSql = xSql & "  AND TBL_食材.仕入先CD = M_店舗仕入先選択.仕入先CD"
		    Else
	        '(b)店舗選択済の場合
		        xSql = xSql & " LEFT JOIN (SELECT  M_店舗仕入先選択.*,M_店舗仕入先選択.優先順位 仕入先優先順位 FROM M_店舗仕入先選択 WITH(NOLOCK)"
		        '---------仕入先ﾛｸﾞｲﾝ対応--------------------------------
	            If apintComType = CON_SIIRE Then 
		            xSql = xSql & " WHERE 企業CD= ? "
		            Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '企業CD…Numeric(8, 0)
		            If apintTenpoCd <> 0 Then 
		                xSql = xSql & " AND 店舗CD= ? "
		                Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)  '店舗CD…Numeric(4, 0)
		            End If
	            Else	  	            
			        xSql = xSql & "     INNER JOIN ("
		            xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcKubun,aplngLogonKigyoCd,apstrLogonUserId,apintTenpoKbn,apstrKitenDay,aplngKigyoCd,xintTenpoIndex,xParameterList)
		            xSql = xSql & "     ) AS WK_選択"
		            xSql = xSql & "     ON  M_店舗仕入先選択.企業CD = WK_選択.企業CD"
	                xSql = xSql & "     AND M_店舗仕入先選択.店舗CD = WK_選択.店舗CD"
	            End If
		        '------------------------------------------------------------------------------------		
			    xSql = xSql & ") M_店舗仕入先選択"
			    xSql = xSql & "   ON TBL_食材.企業CD=M_店舗仕入先選択.企業CD"
			    xSql = xSql & "  AND TBL_食材.仕入先CD= M_店舗仕入先選択.仕入先CD"
		    End If	
		Else
		'(B)配送部門データ抽出用SQL--------------------------------------------------------
		    If CINT(apintTenpoCd) = 0 Then
		    '(a)店舗未選択の場合
			    xSql = xSql & " LEFT JOIN (SELECT M_配送ｵｰﾀﾞﾌﾞｯｸ指定.*,99999 仕入先優先順位 FROM M_配送ｵｰﾀﾞﾌﾞｯｸ指定 WITH(NOLOCK)"
	            xSql = xSql & "             WHERE 企業CD = ? "
		        xSql = xSql & "               AND 店舗CD = 0 "
		        Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)         '企業CD…Numeric(8, 0)
		        xSql = xSql & ") M_店舗仕入先選択"
		        xSql = xSql & "   ON TBL_食材.企業CD=M_店舗仕入先選択.企業CD"
		        xSql = xSql & "  AND TBL_食材.配送部門CD=M_店舗仕入先選択.配送部門CD"
		    Else
	        '(b)店舗選択済の場合
		        xSql = xSql & " LEFT JOIN (SELECT M_配送ｵｰﾀﾞﾌﾞｯｸ指定.*,99999 仕入先優先順位 FROM M_配送ｵｰﾀﾞﾌﾞｯｸ指定 WITH(NOLOCK)"
	            xSql = xSql & "     INNER JOIN ("
	            xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcKubun,aplngLogonKigyoCd,apstrLogonUserId,apintTenpoKbn,apstrKitenDay,aplngKigyoCd,xintTenpoIndex,xParameterList)
	            xSql = xSql & "     ) AS WK_選択"
                xSql = xSql & "     ON  M_配送ｵｰﾀﾞﾌﾞｯｸ指定.企業CD = WK_選択.企業CD"
                xSql = xSql & "     AND M_配送ｵｰﾀﾞﾌﾞｯｸ指定.配送部門CD = WK_選択.店舗CD"                
                xSql = xSql & ") M_店舗仕入先選択"
		        xSql = xSql & "   ON TBL_食材.企業CD=M_店舗仕入先選択.企業CD"
		        xSql = xSql & "  AND TBL_食材.配送部門CD=M_店舗仕入先選択.配送部門CD"
		    End If    
		End If
		
	    xSql = xSql & " LEFT JOIN (SELECT *,店舗名称 KEY名称 FROM M_店舗 WITH(NOLOCK)) TBL_KEY"
	    xSql = xSql & "   ON TBL_ｵｰﾀﾞﾌﾞｯｸ.企業CD=TBL_KEY.企業CD"
	    xSql = xSql & "  AND TBL_ｵｰﾀﾞﾌﾞｯｸ.KEYCD=TBL_KEY.店舗CD"
	    xSql = xSql & " LEFT JOIN M_発注分類 WITH(NOLOCK)"
	    xSql = xSql & "   ON TBL_ｵｰﾀﾞﾌﾞｯｸ.企業CD = M_発注分類.企業CD"
	    xSql = xSql & "  AND TBL_ｵｰﾀﾞﾌﾞｯｸ.店舗CD = M_発注分類.店舗CD"
	    xSql = xSql & "  AND TBL_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = M_発注分類.発注分類CD"
	    xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD 配送部門CD,店舗名称 配送部門名 FROM M_店舗 WITH(NOLOCK) WHERE 店舗区分=2 AND 企業CD = ? ) WK_配送"
	    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)            '企業CD…Numeric(8, 0)
	    xSql = xSql & "   ON TBL_食材.企業CD=WK_配送.企業CD" 
	    xSql = xSql & "  AND TBL_食材.配送部門CD=WK_配送.配送部門CD"
	End If
	
	'①業態②店舗共通
	xSql = xSql & " LEFT JOIN M_企業仕入先 WITH(NOLOCK)"
	xSql = xSql & "   ON TBL_食材.企業CD=M_企業仕入先.企業CD"
	xSql = xSql & "  AND TBL_食材.仕入先CD=M_企業仕入先.仕入先CD"
	xSql = xSql & " LEFT JOIN M_大分類 WITH(NOLOCK)"
	xSql = xSql & "   ON TBL_食材.企業CD=M_大分類.企業CD"
	xSql = xSql & "  AND TBL_食材.大分類CD=M_大分類.大分類CD"
	xSql = xSql & " LEFT JOIN M_単位 WITH(NOLOCK)"
	xSql = xSql & "   ON TBL_食材.発注単位=M_単位.単位CD"
	xSql = xSql & " LEFT JOIN M_企業 WITH(NOLOCK)"
	xSql = xSql & "   ON TBL_ｵｰﾀﾞﾌﾞｯｸ.企業CD = M_企業.企業CD"
	xSql = xSql & " LEFT JOIN M_企業修正 WITH(NOLOCK)"
	xSql = xSql & "   ON TBL_ｵｰﾀﾞﾌﾞｯｸ.企業CD = M_企業修正.企業CD"
	xSql = xSql & " LEFT JOIN (SELECT * FROM M_ｵｰﾀﾞﾌﾞｯｸﾀｲﾄﾙ WITH(NOLOCK) WHERE 企業CD IN (" & aplngKigyoCd & ") AND ﾀｲﾄﾙCD= ? ) WK_ﾀｲﾄﾙ"
	Call xParameterList.AddNumeric(apintTitleCd, 4, 0)            'ﾀｲﾄﾙCD…Numeric(4, 0)
	xSql = xSql & "   ON TBL_ｵｰﾀﾞﾌﾞｯｸ.企業CD=WK_ﾀｲﾄﾙ.企業CD"	
	
	'②店舗 かつ　仕入先ﾛｸﾞｲﾝ時
	If apintUnit = P_CON_UNIT_TENPO AND apintComType = CON_SIIRE Then
	    xSql = xSql & " LEFT JOIN M_店舗詳細 WITH(NOLOCK) "
	    xSql = xSql & "   ON TBL_ｵｰﾀﾞﾌﾞｯｸ.企業CD= M_店舗詳細.企業CD"
	    xSql = xSql & "  AND TBL_ｵｰﾀﾞﾌﾞｯｸ.KEYCD = M_店舗詳細.店舗CD"
	END IF		
	
	'【WHERE】
	'①業態②店舗共通	
	xSql = xSql & " WHERE"
	If apintComType = CON_SIIRE Then 
	'仕入先の場合-------------------------------------------------------------------------------
		xSql = xSql & " TBL_食材.仕入先CD IN( ? )"
		xSql = xSql & " AND TBL_食材.企業CD = ? "
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     'ﾛｸﾞｲﾝCD…Numeric(8, 0)
		Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)          '企業CD…Numeric(8, 0)
		xSql = xSql & " AND TBL_食材.配送部門CD=0 "
    Else
	'企業の場合---------------------------------------------------------------------------------
		xSql = xSql & " TBL_食材.企業CD = ? "
		Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)          '企業CD…Numeric(8, 0)		
		
        If Cint(pKbn)=0 Then
        '仕入先の場合---------------------------------------------------------------------------
			xSql = xSql & " AND TBL_食材.配送部門CD=0"
		Else
		'配送の場合-----------------------------------------------------------------------------
			xSql = xSql & " AND TBL_食材.配送部門CD<>0"
		End If
	End If
	
	'①業態②店舗共通
	xSql = xSql & " AND ISNULL(OB表出力有無,1) =1"
    If Left(CLng(apstrHacchuCd),1) <> "0" Then       
       xSql = xSql & " AND TBL_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IN (" & apstrHacchuCd & ")"  '発注分類CD
    End If
	xSql = xSql & " AND 取扱終了日>= ?"
	Call xParameterList.AddVarchar(apstrSysDate_Sub, 10)            'ｼｽﾃﾑ日付…Varchar(10)		
	
	'---nullが許可されていない為追加--------------------------
	If Cint(pKbn)=0 Then
	'(A)仕入先データ用
        xSql = xSql & " AND TBL_食材.仕入先CD IS NOT NULL "
        xSql = xSql & " AND M_企業仕入先.仕入先CD IS NOT NULL "
    End If
	'---------------------------------------------------------
	
	'②店舗 かつ　仕入先ﾛｸﾞｲﾝ時
	If apintUnit = P_CON_UNIT_TENPO AND apintComType = CON_SIIRE Then
	    xSql = xSql & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	    xSql = xSql & "   THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111)"
	    xSql = xSql & "  ELSE '9999/99/99' END)>= ? "
	    Call xParameterList.AddVarchar(apstrKitenDay2,10)	            '作成日時…Varchar(10)	    
	END IF	
	xParameterList.CommandTimeout = P_CON_SQL_TIMEOUT
	'----------------------------------------------
	' INSERT実行
	'----------------------------------------------		
	If Not (cfExecSql_Param(xSql, xParameterList, xTempCnt, "afCreateWk(preview_submit.asp)", apstrLogName, apblnConst_DebugMode)) Then	    
		Set xParameterList = Nothing		
		Exit Function
	End If
    
	Set xParameterList = Nothing
	afCreateWk=true

End Function
%>

<%
Function afUpdateKigyo()
'*******************************************************************************************************************
'*  関数名　　: afUpdateKigyo()
'*  機能概要　: 企業情報の更新
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: Rev 14.4.24 新規作成 by 原田
'*******************************************************************************************************************
'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next
    afUpdateKigyo = false
    objconn.BeginTrans
    Set xParameterList = New ParameterList
    
	xSql = ""	
	xSql = xSql & " UPDATE SVM_ｵｰﾀﾞｰﾌﾞｯｸ作成 SET "
	xSql = xSql & "     企業CD    = " & xstrItemKigyoCD_L
	xSql = xSql & "    ,企業名称L = " & xstrItemKigyoNM_L
	xSql = xSql & " FROM SVM_ｵｰﾀﾞｰﾌﾞｯｸ作成 " & xstrJoinSql
	xSql = xSql & " WHERE SVM_ｵｰﾀﾞｰﾌﾞｯｸ作成.SESSIONID = ?"
	xSql = xSql & "   AND SVM_ｵｰﾀﾞｰﾌﾞｯｸ作成.作成日時  = ?"
	Call xParameterList.AddVarchar(apstrSessionID,20)           'SESSIONID…Varchar(20)
	Call xParameterList.AddVarchar(apstrSysDate,19)	            '作成日時…Varchar(19)
		
	'SQL実行
    If Not cfExecSql_Param(xSql,xParameterList,xTempCnt,"afUpdateKigyo(preview_submit.asp)",apstrLogName,apblnConst_DebugMode) Then 
        objConn.RollbackTrans        
        Set xParameterList = Nothing  	    
	    Exit Function
    End If
    
    Set xParameterList = Nothing
    objConn.CommitTrans
	afUpdateKigyo = true
End Function
%>

<%
Function afCreateSql()
'************************************************************************
'*  関数名　　: afCreateSql
'*  機能概要　: ワークデータ取得SQLの作成
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 14.4.24 新規作成 by 原田
'************************************************************************
Dim xOrderBy
Dim xOrderBy2
Dim vSql

    afCreateSql = ""
    
    Set xParameterList = New ParameterList
    vSql = " SELECT SVM_ｵｰﾀﾞｰﾌﾞｯｸ作成.*" 
	vSql = vSql & " , RIGHT('00000000' + CONVERT(Varchar,改ページCD), 8) AS 改ページキー0"	
	'ﾌﾟﾚﾋﾞｭｰ=仕入先 And ﾌｫｰﾏｯﾄ=A4の場合、以下の項目を追加	
	If apintPreviewMode = P_CON_OUTPUT_SIIRE AND apintFormat = P_CON_FORMAT_A4 Then
	'プレビューモードは関係なし
	'If apintFormat = P_CON_FORMAT_A4 Then
		vSql = vSql & " , RIGHT('00000000' + CONVERT(Varchar,仕入先CD), 8) AS 改ページキー1"
		vSql = vSql & " , RIGHT('00000000' + CONVERT(Varchar,仕入先CD), 8) AS 改ページキー2"
	End If
	vSql = vSql & " , " & apintTitleCd & " AS タイトル区分"	
	
	vSql = vSql & " FROM SVM_ｵｰﾀﾞｰﾌﾞｯｸ作成" 

	'業態
	If apintUnit= P_CON_UNIT_GYOTAI then
		vSql = vSql & " LEFT JOIN (SELECT * FROM M_使用食材選択 WHERE 企業CD IN(" & aplngKigyoCd & ") AND 区分=0) WK_業態使用食材"
		vSql = vSql & "     ON  SVM_ｵｰﾀﾞｰﾌﾞｯｸ作成.店舗CD=WK_業態使用食材.KeyCD"
		vSql = vSql & "     AND SVM_ｵｰﾀﾞｰﾌﾞｯｸ作成.食材CD=WK_業態使用食材.企業食材CD"
		'----------------発注分類の使用開始日,終了日取得用-------------------
		vSql = vSql & " LEFT JOIN M_業態発注分類 AS 発注分類"
		vSql = vSql & "     ON 	発注分類.企業CD = SVM_ｵｰﾀﾞｰﾌﾞｯｸ作成.企業CD"
		vSql = vSql & "     AND 発注分類.発注分類CD = SVM_ｵｰﾀﾞｰﾌﾞｯｸ作成.発注分類CD"
		vSql = vSql & "     AND 発注分類.業態CD = SVM_ｵｰﾀﾞｰﾌﾞｯｸ作成.店舗CD"
	ELSE
        '----------------発注分類の使用開始日,終了日取得用-------------------
		vSql = vSql & " LEFT JOIN M_発注分類 AS 発注分類"
		vSql = vSql & "     ON 	発注分類.企業CD = SVM_ｵｰﾀﾞｰﾌﾞｯｸ作成.企業CD"
		vSql = vSql & "     AND 発注分類.発注分類CD = SVM_ｵｰﾀﾞｰﾌﾞｯｸ作成.発注分類CD"
		vSql = vSql & "     AND 発注分類.店舗CD = SVM_ｵｰﾀﾞｰﾌﾞｯｸ作成.店舗CD"
	End If
	vSql = vSql & " WHERE SESSIONID= '" & apstrSessionID & "'"
	vSql = vSql & "  AND  作成日時= '" & apstrSysDate & "'"
        
	'業態
	If apintUnit= P_CON_UNIT_GYOTAI then
        vSql = vSql & "  AND WK_業態使用食材.企業食材CD IS NULL"
    End If
    
    'プレビュー = 通常(1)
	If apintPreviewMode = P_CON_OUTPUT_SHOKUZAI then
		xOrderBy=""
	Else
		xOrderBy=",仕入先CD"	
	End If
	
	'ﾌｫｰﾏｯﾄ=B4 AND hidPhase="1"の場合 
	If apintFormat = P_CON_FORMAT_B4 AND apstrPhase= "1" then
		xOrderBy2=""
	Else
		xOrderBy2=",中分類CD"	
	End If
	
	vSql = vSql & " order by 改ページCD,優先順位" & xOrderBy & ",食材優先順位,大分類CD" & xOrderBy2 & ",食材CD"			    

    '■SQL実行           
    Select Case cfMkArraySearchData_Param(vSql, xParameterList, xTempCnt, xTempTbl, "afCreateSql(preview_ajax.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        agResult = false
    Case SQL_DATA_NONE
        agDataNoneFlg = false
        agResult = true
    Case Else
        agDataNoneFlg = true
        agResult = true
        afCreateSql = vSql
    End Select
    Set xParameterList = Nothing
End Function
%>

<%
Function afOpenReportHTML()
'************************************************************************
'*  関数名　　: Function afOpenReportHTML()
'*  機能概要　: 帳票表示HTMLの作成
'*  引数　　　: 無し
'*  戻り値    : True:成功 False:失敗
'*  備考　　　:
'*  更新履歴  : Rev 14.4.24 新規作成 by 原田
'************************************************************************	
    On Error Resume Next

	afOpenReportHTML = False

	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'----------------------------------
	' SVFレイアウトファイル名の設定
	'----------------------------------	
	If apintFormat = P_CON_FORMAT_A4 Then	    
	    If apstrPhase = "" Then
	        xobjSvf.pLayoutFileName = "tmr270_A4_1.xml"
	    Else
	        xobjSvf.pLayoutFileName = "tmr270_A4_2.xml"
	    End If
	Else
	    If apstrPhase = "" Then
	        xobjSvf.pLayoutFileName = "tmr270_B4_1.xml"
	    Else
	        xobjSvf.pLayoutFileName = "tmr270_B4_2.xml"
	    End If
	End If

	'----------------------------------
	' SVF帳票出力の実行
	'----------------------------------
	If xobjSvf.pLayoutFileName <> "tmr270_B4_2.xml" Then
	    xobjSvf.AddItemAssign "ｺｰﾄﾞ出力", apintFoodInfo	'コード出力区分
	End If
	
	If apintPreviewMode = P_CON_OUTPUT_SIIRE Then
	    xobjSvf.AddItemAssign "処理区分", 1	'仕入先ﾌﾟﾚﾋﾞｭｰ⇒１　通常ﾌﾟﾚﾋﾞｭｰ⇒2
	Else
	    xobjSvf.AddItemAssign "処理区分", 2	'仕入先ﾌﾟﾚﾋﾞｭｰ⇒１　通常ﾌﾟﾚﾋﾞｭｰ⇒2
	End If
	
	'データ抽出SQL
	xobjSvf.pSql = apstrSql
	
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing			
	    
	'帳票表示HTMLの生成
	If bRunSuccess Then
		'ﾎﾟｯﾌﾟｱｯﾌﾟでPDF表示%>
		<script language="javascript">
		<!--
    var jOption
    jOption = ''
    jOption = jOption + 'width = 900'
    jOption = jOption + ',height = 600'
    jOption = jOption + ',left = 50'
    jOption = jOption + ',top = 50'
    jOption = jOption + ',menubar = no'
    jOption = jOption + ',toolbar = no'
    jOption = jOption + ',location = no'
    jOption = jOption + ',status = no'
    jOption = jOption + ',resizable = yes'
    jOption = jOption + ',scrollbars = no'
    SubPdfWin = window.open('../tmr270/pop_pdf.asp?hidPdfName=<%=fName%>', '', jOption)
    //-->
		</script>
<%		
        afOpenReportHTML = True
	End If	
End Function
%>


<%
Function afGetTenpo(ByRef rSelectCd, ByVal vSelectIdx, ByVal vTenpoKbn)
'************************************************************************
'*  関数名      : Function afGetTenpo
'*  機能概要    : 店舗CDを取得
'*  引数        : ByRef rTenpoCd    : 選択店舗CD(OUT)
'*		        : ByVal vSelectIdx  : 選択店舗INDEX(IN)
'*		        : ByVal vTenpoKbn   : 店舗区分(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	afGetTenpo = False
	
	Set xParameterList = New ParameterList
	
	xSql = "SELECT "
	If apintFcKubun = G_CON_FC_MODE_SVR Then
	    xSql = xSql & " RIGHT('00000000' + convert(varchar,[企業CD] ),8) + RIGHT('0000' + convert(varchar,[店舗CD]), 4) "
	Else
	    xSql = xSql & " [店舗CD]"
	End If
	xSql = xSql & " ,[店舗名称]"
	xSql = xSql & " FROM [M_店舗] WITH (NOLOCK)"	
	xSql = xSql & " WHERE EXISTS "
	xSql = xSql & "(SELECT * FROM ("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcKubun, aplngLogonKigyoCd, apstrLogonUserId, vTenpoKbn, apstrKitenDay, "0", vSelectIdx, xParameterList)
	xSql = xSql & ") AS WK_店舗"
	xSql = xSql & " WHERE WK_店舗.企業CD = [M_店舗].[企業CD]"
	xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
	xSql = xSql & ")"
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetTenpo(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG, SQL_DATA_NONE
		Exit Function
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
%>

<%
Function afGetTenpoIndex(ByRef vSelectIdx, ByVal rSelectCd)
'************************************************************************
'*  関数名      : Function afGetTenpoIndex
'*  機能概要    : 店舗INDEX(表示順)を取得
'*  引数        : ByVal rTenpoCd    : 選択店舗CD(IN)
'*		        : ByRef vSelectIdx  : 選択店舗INDEX(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 店舗ログイン時
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	afGetTenpoIndex = False
	
	Set xParameterList = New ParameterList
	
	xSql = "SELECT [表示順]"
	xSql = xSql & " FROM [MT_店舗選択表示] WITH (NOLOCK)"		
	xSql = xSql & " WHERE [ﾛｸﾞｵﾝ企業CD] = ?"
	xSql = xSql & "   AND [表示店舗CD]  = ? "
	xSql = xSql & "   AND [表示切替日] >= ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     'ﾛｸﾞｲﾝ企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(rSelectCd, 8, 0)             '自店舗CD…Numeric(8, 0)
	Call xParameterList.AddVarchar(apstrKitenDay,10)	        '基点日…Varchar(10)	
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetTenpoIndex(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG, SQL_DATA_NONE
		Exit Function
	Case Else
		'SQL_SUCCESS
		vSelectIdx = xTempTbl(0, 0)
		afGetTenpoIndex = True
	End Select
	
	Set xParameterList = Nothing
	
End Function
%>