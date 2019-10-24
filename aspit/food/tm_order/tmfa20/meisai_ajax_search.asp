<!-- meisai_ajax_search.asp -->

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
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect_js.asp"-->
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
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="const.asp"-->
<!--#INCLUDE FILE="default_html.asp"-->
<!--#INCLUDE FILE="meisai_ajax_search_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_sql_shokuzai.asp"-->

<%
'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 13.10.15 新規作成 by 原田
'*              : Rev 15.2.28  複数食材を登録時エラー対応 by tamura
'*              : Rev 17.3.15  単一食材指定時でのキー重複エラー対応 by 力久
'************************************************************************

	'■変数宣言
	Dim agObjArgument_Tenpo
	Dim agObjArgument_Gyotai
	Dim xIntOB_Siire
	Dim agGyotaiArr             '選択業態格納配列
	Dim agTenpoArr              '選択店舗格納配列
	    
	Dim apSwitch                '使用区分の場合分けで使用
	    apSwitch = False
	
	Dim apstrKitenDay           '基点日
	Dim agstrSessionID		    'セッションID
	Dim agstrSysDate		    'システム日付
	Dim aplngKigyoCd            '企業コード
	Dim apintTouroku            '登録方法（現在指定中）
	Dim apintTourokuBefore      '登録方法（前回指定）
	Dim apintOrder              '表示順
	Dim apstrSelectFoodCd       '選択食材コード
	Dim apintGyotaiChk          '業態チェックボックス判定
	Dim apintTenpoChk           '店舗チェックボックス判定
	Dim apstrGyotaiCd           '業態コード
	Dim apstrTenpoCd            '店舗コード
	Dim apstrTenpoIndex         '店舗INDEX
	Dim apintHacchuCode_From    '発注分類コード(FROM)
	Dim apintHacchuCode_To      '発注分類コード(TO)
	Dim apintHacchuRange        '発注分類指定範囲
	Dim apstrHacchuName         '発注分類名称
	Dim apblnGyomuOr            '使用業務区分(発注・在庫)
    Dim apblnGyomuHacchu        '使用業務区分(発注)
    Dim apblnGyomuZaiko         '使用業務区分(在庫)
    Dim apintGyomuNm            '使用業務区分名
	Dim apintRecordDate         '基準日
	
	Dim agblnWK_Flg             'ワーク更新フラグ
	Dim agblnM_Flg              'マスタ更新フラグ
	Dim agblnWKRe_Flg           'ワーク再生成フラグ
	Dim agintMode               '選択フラグ
	Dim agintPage               'ページ方向
	Dim agintListCnt            '表示件数
	Dim agintRcdNum             '開始レコード位置
	
	Dim apintCsvKeyCode         'ワーク更新用のKEYCD
    Dim apintCsvHacchuCode      'ワーク更新用の発注分類CD
    Dim apintCsvFoodCode        'ワーク更新用の食材CD
    Dim apintCsvGyotaiTenpo     'ワーク更新用の業態店舗区分
    Dim apintCsvCheck_After     'ワーク更新用の選択状態
    Dim apintCsvYuusen_After    'ワーク更新用の優先順位
    'Dim apintOB                 'ｵｰﾀﾞｰﾌﾞｯｸ制御(店舗：0...制限無し,１...削除のみ可,２...全て不可)(仕入先:0...制限無し,１...追加のみ可)
    
    Dim apstrKigyoNm            '選択企業名
	Dim apstrSelectFoodCd_Sub   '選択食材コード（２件以上略）
	Dim apstrSelectFoodNm_Sub   '選択食材名（２件以上略）
	Dim apstrGyotaiNm           '選択業態名称（1件以上略）
	Dim apstrTenpoNm            '選択店舗名称（1件以上略）
	Dim objBASP

	'＜検索結果表示用＞
	Dim apintResult             '-- SQL実行結果
	Dim apMeisaiCount           '-- 総データ数
	Dim apMeisaiTbl()	        '-- データ配列
	
	Dim apMeisaiCount_Multi     '-- 総データ数(複数食材表示用）
	Dim apMeisaiTbl_Multi()	    '-- データ配列(複数食材表示用）
	
	'--色設定画面表示用
	Dim ColorCnt
	Dim ColorTbl()
	'--表示色更新用
	Dim apintColorFlg   '--表示色更新フラグ(0:更新しない 1:更新する)
	Dim apintSetColor   '--選択表示色コード
	
	'■変数セット
    agstrSessionID      = session.SessionID
	agstrSysDate        = cfSetDatetime() 	   
	
	'POSTされた値を取得
    Set objBASP = Server.CreateObject("BASP21")
	apstrLogName            = cfRequestToCStr("strLogName")
	apstrKitenDay           = cfRequestToCStr("strKitenDay")
	aplngKigyoCd            = cfRequestToCLng("lngKigyoCd", 0)
	apintTouroku            = cfRequestToCInt("intTouroku", 0)
	apintTourokuBefore      = cfRequestToCInt("intTourokuBefore", 0)
	apintOrder              = cfRequestToCInt("intOrder", 0)
	apstrSelectFoodCd       = request("hidSelectFoodCd")
	apintGyotaiChk          = request("blnGyotaiChk")
	apintTenpoChk           = request("blnTenpoChk")
    apstrGyotaiCd           = cfRequestToCStr("intGyotaiCd")
    apstrTenpoIndex         = cfRequestToCStr("intTenpoCd")   
    apintHacchuCode_From    = Replace(cfRequestToCStr("intHacchuCode_From")," ","")
	apintHacchuCode_To      = Replace(cfRequestToCStr("intHacchuCode_To")," ","")
	apintHacchuRange        = cfRequestToCInt("intHacchuRange", 0)
	apstrHacchuName         = cfRequestToCStrWithBASP("strHacchuName", objBASP)	
	apblnGyomuOr            = request("blnGyomuOr")
    apblnGyomuHacchu        = request("blnGyomuHacchu")
    apblnGyomuZaiko         = request("blnGyomuZaiko")
    apstrRecordDate         = cfRequestToCInt("intRecordYear", 0) & "/" & right("00" & cstr(request("intRecordMonth")),2) & "/" & right("00" & cstr(request("intRecordDay")),2) & " " & "00:00:00"
    agblnWK_Flg             = request("blnWK_Flg")
    agblnM_Flg              = request("blnM_Flg")
    agblnWKRe_Flg           = request("blnWKRe_Flg")
    agintMode               = cfRequestToCInt("intMode",P_CON_SELECT_ALL)
	agintPage               = cfRequestToCInt("intPage", 0)
	agintListCnt            = cfRequestToCInt("intListCnt", 0)
	agintRcdNum             = cfRequestToCInt("intRcdNum", 0)  	
	apintCsvKeyCode         = cfRequestToCStr("hidCsvKeyCode")
    apintCsvHacchuCode      = cfRequestToCStr("hidCsvHacchuCode")
    apintCsvFoodCode        = cfRequestToCStr("hidCsvFoodCode")
    apintCsvGyotaiTenpo     = cfRequestToCStr("hidCsvGyotaiTenpo")
    apintCsvCheck_After     = cfRequestToCStr("hidCsvCheck_After")
    apintCsvYuusen_After    = cfRequestToCStr("hidCsvYuusen_After")    
    apstrKigyoNm            = cfRequestToCStrWithBASP("strKigyoNm", objBASP)
    apstrSelectFoodCd_Sub   = cfRequestToCStrWithBASP("strSelectFoodCD", objBASP)	
    apstrSelectFoodNm_Sub   = cfRequestToCStrWithBASP("strSelectFoodNm", objBASP)
    apstrGyotaiNm           = cfRequestToCStrWithBASP("strGyotaiNm", objBASP)	
    apstrTenpoNm            = cfRequestToCStrWithBASP("strTenpoNm", objBASP)    
    apintColorFlg           = cfRequestToCInt("intColorFlg", 1)
    apintSetColor           = cfRequestToCInt("intSetColor", 0)
	Set objBASP = Nothing
	
	'ｵｰﾀﾞｰﾌﾞｯｸ制御初期値設定
	xIntOB_Siire = 0
	
	'選択業態・店舗コードセット
	If apintGyotaiChk = "true" Then
	    agGyotaiArr = (Split(apstrGyotaiCd, ","))
	End If
	
	If apintTenpoChk = "true" Then
	    agTenpoArr  = (Split(apstrTenpoCd, ","))
	End If		
	
	If apstrComType = CON_TENPO Then
	    agTenpoArr = (Split(cfTryCInt(Trim(Session("wk_BrcCd")),0), ","))
	    apintTenpoChk = "true"
	End IF
	
	'選択無しが含まれているか否か
	If left(apstrGyotaiCd,1) = "0" Then
	    apstrGyotaiCd = "0"
	End If
	
	If left(apstrTenpoCd,1) = "0" Then
	    apstrTenpoCd = "0"
	End If
	
    '登録状況、項目名セット
	If apblnGyomuOr = "true" Then
	    apintGyomuNm = "在庫・発注で使用、"
	End If
	
	If  apblnGyomuHacchu = "true" Then
	    apintGyomuNm = apintGyomuNm & "発注でのみ使用、"
	End If
	
	If  apblnGyomuZaiko = "true" Then
	    apintGyomuNm = apintGyomuNm & "在庫でのみ使用、"
	End If
	
	If apintGyomuNm <> "" Then
    	apintGyomuNm = 	Left(apintGyomuNm,Len(apintGyomuNm)-1)
	End If
	
	If apblnGyomuOr = "true" AND apblnGyomuHacchu = "true" AND apblnGyomuZaiko = "true" Then
	    apintGyomuNm = "全て"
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
	' 店舗コード取得
	'--------------------------------------------------
	Dim ArrTenpoIndex
	ArrTenpoIndex = Split(apstrTenpoIndex, ",")
	For xIdx = 0 To UBound(ArrTenpoIndex)
	    '店舗INDEXから店舗CD取得
		If apstrComType = CON_SIIRE then
            If xIdx = 0 Then
                apstrTenpoCd = ArrTenpoIndex(xId)
            Else
                apstrTenpoCd = apstrTenpoCd & "," & ArrTenpoIndex(xId)
            End If
        Else
            If xIdx = 0 Then
                apstrTenpoCd = cfGetTenpoCd_Param(G_CON_FC_MODE_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, apstrKitenDay, aplngLogonKigyoCd, ArrTenpoIndex(xIdx), apblnConst_DebugMode)
            Else
                apstrTenpoCd = apstrTenpoCd & "," & cfGetTenpoCd_Param(G_CON_FC_MODE_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, apstrKitenDay, aplngLogonKigyoCd, ArrTenpoIndex(xIdx), apblnConst_DebugMode)
            End If
        End If
    Next

	'店舗ﾛｸﾞｲﾝ時は店舗コードをﾛｸﾞｲﾝ企業に設定
	If apstrComType = CON_TENPO Then
        apstrTenpoCd = aplngLogonTempoCd
    End If
    
    '<共通SQL関数>
	Set agObjArgument_Tenpo = New Argument_TenpoShiyoShokuzai
	agObjArgument_Tenpo.Select_KigyoItem = True
	agObjArgument_Tenpo.Select_ShiiresakiItem = True
	
	'--仕入先ﾛｸﾞｲﾝ時
    If apstrComType = CON_SIIRE then
	    agObjArgument_Tenpo.Condition_KigyoCd = aglngKigyoCd
	End If
	
	Set agObjArgument_Gyotai = New Argument_KigyoGyotaiShokuzai
	agObjArgument_Gyotai.Select_KigyoItem = True
	agObjArgument_Gyotai.Select_ShiiresakiItem = True
	
	'--------------------------------------------------
	' ｵｰﾀﾞｰﾌﾞｯｸ制御_OBメンテ区分(仕入先の場合のみ）           
	'--------------------------------------------------
	If apstrComType = CON_SIIRE Then
	    Call afOrderBookCheck2()
	End If
	
	'■ワーク更新
	If agblnWK_Flg = "true" Then
	    agstrSysDate = CStr(Trim(Request("strSysDate")))
	    Call asUpdateWkData()
	End If

    '■マスタ更新
    If agblnM_Flg = "true" Then
	 
        ' 履歴登録（店舗）
        Call asRireki_Tenpo()
        ' 履歴登録（業態）
        Call asRireki_Gyotai()           
        
        agstrSysDate = CStr(Trim(Request("strSysDate")))                        
        
        ' マスタ更新（店舗）
        Call asUpdate_Tenpo()
        ' マスタ更新（業態）
        Call asUpdate_Gyotai()                        
                
        If apintColorFlg = P_CON_CHANGE_COLOR_ON Then
        '表示色が選択されている場合
            If apstrComType = CON_SIIRE AND xIntOB_Siire = 0 Then
            '仕入先ﾛｸﾞｲﾝでかつ、OBメンテ区分が0(全て不可)の場合は処理を飛ばす
            Else                
            '表示色の更新
                asUpdateColor_Tenpo()
                asUpdateColor_Gyotai()
            End If
        End If           
    End If
    
    '■ワーク削除・作成
	If agblnWKRe_Flg = "true" Then
	    	    
	    ' ワークテーブル削除
        Call asDeleteWkData()
        
        ' ワークテーブル作成(表示順：地区・店舗 
        If apintTenpoChk = "true" Then
            Call asCreateWkData()
        End If

        ' ワークテーブル作成(表示順：業態）
        If apintOrder = P_CON_ORDER_GYOTAI AND Not apstrComType = CON_TENPO Then
            If apintGyotaiChk = "true" Then
                Call asCreateWkData2()
            End If
        End If
    Else
       agstrSysDate = CStr(Trim(Request("strSysDate")))
    End If 
    
	'■表示データ取得		
	Call afGetData()
    
    '色設定テーブル、色件数取得
    Call asGetColor(ColorCnt,ColorTbl)
    
	' DB接続解除
	Call cfCloseDatabase
	
	' 返却データ作成（HTML作成）
	Response.Clear()
	Call asCreateHtml_Meisai_Search()
%>

<%'ｵｰﾀﾞｰﾌﾞｯｸ制御 %>
<%
Function afOrderBookCheck2()
'************************************************************************
'*  関数名      : Sub afOrderBookCheck2()
'*  機能概要    : ｵｰﾀﾞｰﾌﾞｯｸ制御
'*  引数        : 無し
'*  戻り値      : true:成功 false:失敗
'*  備考        : ﾛｸﾞｲﾝﾕｰｻﾞが仕入先の場合
'*  更新履歴    : Rev 13.09.11 新規作成 by 原田
'************************************************************************
Dim xSql
Dim xParameterList
Dim xCnt
Dim xTable()
    
    afOrderBookCheck2 = false
    
    Set xParameterList = New ParameterList
   
	xSql = ""	
	xSql = xSql & " SELECT OBﾒﾝﾃ区分 "
	xSql = xSql & " FROM M_企業仕入先 "
	xSql = xSql & " WHERE 企業CD = ?"
	xSql = xSql & " AND 仕入先CD = ?"
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)		    '企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'仕入先CD…Numeric(4, 0)		
	
	'SQL実行
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xCnt, xTable, "afOrderBookCheck2(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	    apintDefault_ErrCd = P_CON_MEISAI_RESULT_ERROR
	    Exit Function
	Case SQL_DATA_NONE	    
        apintOB = 0	
	Case Else
		'SQL_SUCCESS
		xIntOB_Siire = CInt(xTable(0,0))
	End Select
	
	Set xParameterList = Nothing
	afOrderBookCheck2 = true
End Function
%>

<%'ワーク更新 %>
<%
sub asUpdateWkData()
'************************************************************************
'*  関数名　　: Function asUpdateWkData()
'*  機能概要　: ワークテーブル2の更新処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴  : Rev 13.10.15 新規作成 by 原田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xCnt
    Dim xIdx
    Dim xItem1
    Dim xItem2
    Dim xItem3
    Dim xItem4
    Dim xItem5
    Dim xItem6

    '配列化
	xItem1 = Split(apintCsvKeyCode, ",")
	xItem2 = Split(apintCsvHacchuCode, ",")
	xItem3 = Split(apintCsvFoodCode, ",")
	xItem4 = Split(apintCsvGyotaiTenpo, ",")
	xItem5 = Split(apintCsvCheck_After, ",")
	xItem6 = Split(apintCsvYuusen_After, ",")
	
On Error Resume Next
    objconn.BeginTrans
    
    For xIdx = 0 To Ubound(xItem1)
        Set xParameterList = New ParameterList
		'----------------------------------------------
		'　ワーク更新
		'----------------------------------------------
		xSql = ""
		xSql = xSql & " UPDATE WM_ｵｰﾀﾞﾌﾞｯｸ2"
		xSql = xSql & "   SET 選択 = ?"
		Call xParameterList.AddNumeric(xItem5(xIdx),1,0)            '選択…Numeric(1,0)
		xSql = xSql & "  ,優先順位 = ?"
		Call xParameterList.AddNumeric(xItem6(xIdx),4,0)            '優先順位…Numeric(4,0)
		xSql = xSql & "  WHERE SESSIONID    = ?"
		Call xParameterList.AddVarchar(agstrSessionID,20)           'SESSIONID…Varchar(20) 
		xSql = xSql & "    AND 作成日時     = ?"
		Call xParameterList.AddVarchar(agstrSysDate,19)	            '作成日時…Varchar(19)
		xSql = xSql & "    AND 企業CD       = ?"
		Call xParameterList.AddNumeric(aplngKigyoCd,8,0)            '企業CD…Numeric(8,0)
		xSql = xSql & "    AND KEYCD        = ?" 
		Call xParameterList.AddNumeric(xItem1(xIdx),4,0)            'KEYCD…Numeric(4,0)
		xSql = xSql & "    AND 発注分類CD   = ?"
		Call xParameterList.AddNumeric(xItem2(xIdx),4,0)            '発注分類CD…Numeric(4,0)	
		
		If apintTourokuBefore = P_CON_METHOD_SINGLE Then
            xSql = xSql & " AND 食材CD    = ? "
            Call xParameterList.AddVarchar(xItem3(xIdx),13)         '食材CD…Varchar(13)    
        End If

		xSql = xSql & "    AND 業態店舗区分 = ?"
		Call xParameterList.AddNumeric(xItem4(xIdx),1,0)            '業態店舗区分…Numeric(1,0)
		
		'SQL実行
	    If Not cfExecSql_Param(xSql,xParameterList,xCnt,"asUpdateWkData(meisai_ajax_search.asp)",apstrLogName,apblnConst_DebugMode) Then 
	        Set xParameterList = Nothing
		    objConn.RollbackTrans
		    Response.Clear()
            Response.Write("err")
	        Response.End
	    End If
	    Set xParameterList = Nothing  
	Next
	objConn.CommitTrans	
End sub
%>

<%'ワーク削除 %>
<%
Sub asDeleteWkData()
'************************************************************************
'*  関数名      : Sub asDeleteWkData()
'*  機能概要    : WM_ｵｰﾀﾞﾌﾞｯｸ2削除
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.15 新規作成 by 原田
'************************************************************************
Dim xSql
Dim xParameterList
Dim xRecCnt

On Error Resume Next
    objconn.BeginTrans
    
    Set xParameterList = New ParameterList
   
	xSql = ""	
	xSql = xSql & " DELETE FROM [WM_ｵｰﾀﾞﾌﾞｯｸ2]"
	xSql = xSql & " WHERE [企業CD]    = ?"
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)          '企業CD…Numeric(8, 0)
	xSql = xSql & " AND [SESSIONID] = ?"
	Call xParameterList.AddVarchar(agstrSessionID,20)           'SESSIONID…Varchar(20) 

	'DELETE実行
    If Not cfExecSql_Param(xSql, xParameterList, xRecCnt, "asDeleteWkData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
	    Set xParameterList = Nothing
	    objConn.RollbackTrans
	    Response.Clear()
        Response.Write("err")
        Response.End
    End If
    Set xParameterList = Nothing  
    objConn.CommitTrans	
End Sub
%>

<%'ワーク作成 %>
<!--#############################################################################################-->
<!--####################                      店舗                        #######################-->
<!--#############################################################################################-->
<%
Sub asCreateWkData()
'************************************************************************
'*  関数名　　: function asCreateWkData()
'*  機能概要　: WM_ｵｰﾀﾞﾌﾞｯｸ2作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : Rev 13.10.15 新規作成 by 原田
'*            : Rev 15.2.28  複数食材を登録時エラー対応 by tamura
'*            : Rev 17.3.15  単一食材指定時でのキー重複エラー対応 by 力久
'************************************************************************
Dim	xSql
Dim	xCnt
Dim xstrArrCd
Dim xParameterList
Dim xControl
Dim xColumn
Dim xCode

    '■「仕入先」ユーザ
	If apstrComType = CON_SIIRE Then
	    xControl    = "M_発注分類制御_仕入先"
		xColumn     = "仕入先CD"
		xCode       = aplngLogonKigyoCd
    '■「店舗」ユーザ
	ElseIf apstrComType = CON_TENPO Then
	    xControl    = "M_発注分類制御_店舗"
		xColumn     = "店舗CD"
		xCode       = apstrTenpoCd
	End If

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next
    Set xParameterList = New ParameterList
		
    xSql = xSql & " INSERT "
    xSql = xSql & " INTO WM_ｵｰﾀﾞﾌﾞｯｸ2( "
    xSql = xSql & "     SESSIONID"
    xSql = xSql & "     , 作成日時"
    xSql = xSql & "     , 企業CD"
    xSql = xSql & "     , KEYCD"
    xSql = xSql & "     , 発注分類CD"
    xSql = xSql & "     , 業態店舗区分"
    xSql = xSql & "     , 発注分類名称"
    xSql = xSql & "     , OB制御区分"
    xSql = xSql & "     , 使用開始日"
    xSql = xSql & "     , 使用終了日"
    xSql = xSql & "     , 使用区分"
    xSql = xSql & "     , 業態地区CD"
    xSql = xSql & "     , 業態地区名称"
    xSql = xSql & "     , 店舗CD"
    xSql = xSql & "     , 店舗名称"
    xSql = xSql & "     , 優先順位"
    xSql = xSql & "     , 選択"
    xSql = xSql & "     , 検索ﾌﾗｸﾞ"
    xSql = xSql & "     , 食材CD"
    xSql = xSql & "     , 終了フラグ"
    xSql = xSql & "     , 取扱終了日"
    xSql = xSql & "     , 登録日付"     
    xSql = xSql & "     , 表示色"	        
    xSql = xSql & " ) "
    xSql = xSql & " SELECT DISTINCT"
    xSql = xSql & " ?"
    Call xParameterList.AddVarchar(agstrSessionID,20)           'SESSIONID…Varchar(20)
    xSql = xSql & " , ?"
    Call xParameterList.AddVarchar(agstrSysDate,19)	            '作成日時…Varchar(19) 	
    xSql = xSql & " , M_発注分類.企業CD "               '企業CD
    xSql = xSql & " , M_発注分類.店舗CD "               'KEYCD
    xSql = xSql & " , M_発注分類.発注分類CD "           '発注分類CD
    xSql = xSql & " , 1 "                               '業態店舗区分
    xSql = xSql & " , M_発注分類.発注分類名称 "         '発注分類名称
    
	'仕入先、店舗ﾛｸﾞｲﾝ時
	If apstrComType = CON_SIIRE OR apstrComType = CON_TENPO Then
	    xSql = xSql & " , ISNULL(" & xControl & ".OB制御区分,0)"	    
	Else
	    xSql = xSql & " ,0"
	End If
	
    xSql = xSql & " , M_発注分類.使用開始日 "           '使用開始日
    xSql = xSql & " , M_発注分類.使用終了日 "           '使用終了日
    xSql = xSql & " , M_発注分類.使用区分 "             '使用区分
    
    '表示順：業態順 or 店舗順
    If Not apintOrder = P_CON_ORDER_CHIKU Then          '業態地区CD, 業態地区名称
        xSql = xSql & " , M_業態.業態CD "
        xSql = xSql & " , M_業態.業態名称 "             
    Else
    '表示順：地区順
        xSql = xSql & " , M_地区.地区CD "
        xSql = xSql & " , M_地区.地区名称 "             
    End If
    
    xSql = xSql & " , M_店舗.店舗CD "                   '店舗CD
    xSql = xSql & " , M_店舗.店舗名称 "                 '店舗名称
    
    If apintTouroku = P_CON_METHOD_SINGLE Then          '優先順位,選択        
        xSql = xSql & " , ISNULL(ｵｰﾀﾞﾌﾞｯｸ.優先順位,9999) " 
        xSql = xSql & " , CASE WHEN ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IS NULL THEN '0' ELSE '1' END "
    Else
        xSql = xSql & " , '9999' " 
        xSql = xSql & " , '0' "                              
    End If
    
    xSql = xSql & "     , '0' " '検索ﾌﾗｸﾞ
    xSql = xSql & "     , ISNULL(企業店舗食材.企業食材CD, 業者食材.企業食材CD) "    '食材CD

    If apintTouroku = P_CON_METHOD_SINGLE Then
        xSql = xSql & " , CASE WHEN 企業店舗食材.取扱終了日 > ? THEN '1' ELSE '0' END " '終了フラグ
        Call xParameterList.AddVarchar(LEFT(agstrSysDate,10),10)    '作成日時…Varchar(10)        
        xSql = xSql & " , ISNULL(企業店舗食材.取扱終了日,'9999/99/99') AS 取扱終了日 "    '取扱終了日
    Else
        xSql = xSql & " , '0' "             '終了フラグ
        xSql = xSql & " , '9999/99/99' "    '取扱終了日 
    End If
    
    xSql = xSql & "     , ISNULL( ｵｰﾀﾞﾌﾞｯｸ.登録日付 , ? ) "     '登録日付   
    Call xParameterList.AddVarchar(agstrSysDate,19)	            '作成日時…Varchar(19)
            
    xSql = xSql & "     , ｵｰﾀﾞﾌﾞｯｸ.表示色 "
    
    '●FROM
    xSql = xSql & " FROM"    
    xSql = xSql & " M_発注分類 "
    
    '【業者食材マスタ(未承認食材)を取得するための結合】
    xSql = xSql & " LEFT JOIN ( SELECT 企業CD "
    xSql = xSql & "                  , 企業食材CD "
    If apstrComType = CON_SIIRE Then
        xSql = xSql & "             FROM M_業者企業食材 "
    Else
        xSql = xSql & "             FROM M_企業食材 "
    End If

    '企業食材CD
	xSql = xSql & " WHERE 企業食材CD IN ("
	xstrArrCd = Split(apstrSelectFoodCd, ",")
	For xIdx = 0 To UBound(xstrArrCd)
	  If xIdx > 0 Then
	    xSql = xSql & ", "
	  End If
	  xSql = xSql & "?"
	  Call xParameterList.AddVarchar(xstrArrCd(xIdx),13)
	Next
	xSql = xSql & ")"
    
    xSql = xSql & ") AS 業者食材 "
    xSql = xSql & "  ON  M_発注分類.企業CD = 業者食材.企業CD "
    
    '【終了フラグ・取扱終了日取得用外部結合】
    xSql = xSql & " LEFT JOIN ( "    
    xSql = xSql & "  SELECT * "    
    xSql = xSql & "  FROM (" & cfGetSubQuery_TenpoShiyoShokuzai(agObjArgument_Tenpo) & ") AS VM_企業店舗食材 "
    xSql = xSql & "  WHERE "
    
    '企業食材CD
    xstrArrCd = Split(apstrSelectFoodCd, ",")
        For xIdx = 0 To UBound(xstrArrCd)
        If xIdx = 0 Then
            xSql = xSql & " ( 企業食材CD = ?"
            Call xParameterList.AddVarchar(xstrArrCd(xIdx),13)       '企業食材CD…Varchar(13)  
        Else
            xSql = xSql & " OR 企業食材CD = ?"
            Call xParameterList.AddVarchar(xstrArrCd(xIdx),13)       '企業食材CD…Varchar(13)
        End If
    Next
    xSql = xSql & ")"
    
    xSql = xSql & " AND VM_企業店舗食材.開始日 <= ?"
    xSql = xSql & " AND VM_企業店舗食材.終了日 > ?"    
    If left(apstrRecordDate,1)<>"0" Then
        Call xParameterList.AddVarchar(apstrRecordDate,19)                  '基準日…Varchar(19)
        Call xParameterList.AddVarchar(apstrRecordDate,19)                  '基準日…Varchar(19)
    Else
        Call xParameterList.AddVarchar(agstrSysDate,19)                     'システム日付…Varchar(19)
        Call xParameterList.AddVarchar(agstrSysDate,19)                     'システム日付…Varchar(19)
    End If

    xSql = xSql & " ) AS 企業店舗食材 "
    xSql = xSql & "   ON  M_発注分類.企業CD = 企業店舗食材.企業CD "
    xSql = xSql & "   AND M_発注分類.店舗CD = 企業店舗食材.店舗CD "
    xSql = xSql & "   AND 業者食材.企業食材CD = 企業店舗食材.企業食材CD "
    
    '【優先順位・選択・登録日付の取得用外部結合】
    xSql = xSql & " LEFT JOIN ( "
    xSql = xSql & "  SELECT "
    xSql = xSql & "   企業CD "
    xSql = xSql & " , 店舗CD "
    xSql = xSql & " , 発注分類CD "
    xSql = xSql & " , 食材CD "
    xSql = xSql & " , 優先順位 "
    xSql = xSql & " , 登録日付 "    
    xSql = xSql & " , 表示色 "    
    xSql = xSql & "  FROM M_ｵｰﾀﾞﾌﾞｯｸ "
    xSql = xSql & "  WHERE "
    xSql = xSql & "       企業CD = ?"
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)          '企業CD…Numeric(8, 0)    
    '食材CD
    xstrArrCd = Split(apstrSelectFoodCd, ",")
        For xIdx = 0 To UBound(xstrArrCd)
        If xIdx = 0 Then
            xSql = xSql & " AND	( 食材CD = ?"
            Call xParameterList.AddVarchar(xstrArrCd(xIdx),13)       '食材CD…Varchar(13)  
        Else
            xSql = xSql & " OR 食材CD = ?"
            Call xParameterList.AddVarchar(xstrArrCd(xIdx),13)       '食材CD…Varchar(13)
        End If
    Next
    xSql = xSql + ")"    
    xSql = xSql & " ) AS ｵｰﾀﾞﾌﾞｯｸ "
    xSql = xSql & "    ON  M_発注分類.企業CD = ｵｰﾀﾞﾌﾞｯｸ.企業CD "
    xSql = xSql & "    AND M_発注分類.店舗CD = ｵｰﾀﾞﾌﾞｯｸ.店舗CD "
    xSql = xSql & "    AND M_発注分類.発注分類CD = ｵｰﾀﾞﾌﾞｯｸ.発注分類CD "
    'xSql = xSql & "    AND 企業店舗食材.企業食材CD = ｵｰﾀﾞﾌﾞｯｸ.食材CD "
    xSql = xSql & "    AND ｵｰﾀﾞﾌﾞｯｸ.食材CD = ISNULL(企業店舗食材.企業食材CD, 業者食材.企業食材CD) "    
    
    '【使用食材選択マスタで選択を外された業態を検索結果から除外】
    xSql = xSql & " LEFT JOIN M_店舗 "
    xSql = xSql & "  ON  M_店舗.企業CD = M_発注分類.企業CD "
    xSql = xSql & "  AND M_店舗.店舗CD = M_発注分類.店舗CD "
    
    xSql = xSql & " LEFT JOIN M_使用食材選択 AS TMP_使用食材選択_業態 "
    xSql = xSql & "  ON  TMP_使用食材選択_業態.企業CD = M_店舗.企業CD "
    xSql = xSql & "  AND TMP_使用食材選択_業態.KeyCD = M_店舗.業態CD "
    xSql = xSql & "  AND TMP_使用食材選択_業態.区分 = 0 "  
    
    '企業食材CD
    xstrArrCd = Split(apstrSelectFoodCd, ",")
        For xIdx = 0 To UBound(xstrArrCd)
        If xIdx = 0 Then
            xSql = xSql & " AND	( TMP_使用食材選択_業態.企業食材CD = ?"
            Call xParameterList.AddVarchar(xstrArrCd(xIdx),13)       '企業食材CD…Varchar(13)  
        Else
            xSql = xSql & " OR TMP_使用食材選択_業態.企業食材CD = ?"
            Call xParameterList.AddVarchar(xstrArrCd(xIdx),13)       '企業食材CD…Varchar(13)
        End If
    Next
    xSql = xSql + ")"
    
    '【使用食材選択マスタで選択を外された店舗を検索結果から除外】
    xSql = xSql & " LEFT JOIN M_使用食材選択 AS TMP_使用食材選択_店舗 "
    xSql = xSql & "  ON  TMP_使用食材選択_店舗.企業CD = M_発注分類.企業CD "
    xSql = xSql & "  AND TMP_使用食材選択_店舗.KeyCD = M_発注分類.店舗CD "
    xSql = xSql & "  AND TMP_使用食材選択_店舗.区分 = 1 "
    
    '企業食材CD
    xstrArrCd = Split(apstrSelectFoodCd, ",")
        For xIdx = 0 To UBound(xstrArrCd)
        If xIdx = 0 Then
            xSql = xSql & " AND	( TMP_使用食材選択_店舗.企業食材CD = ?"
            Call xParameterList.AddVarchar(xstrArrCd(xIdx),13)       '企業食材CD…Varchar(13)  
        Else
            xSql = xSql & " OR TMP_使用食材選択_店舗.企業食材CD = ?"
            Call xParameterList.AddVarchar(xstrArrCd(xIdx),13)       '企業食材CD…Varchar(13)
        End If
    Next
    xSql = xSql + ")"
    
    '【閉店店舗対応用外部結合】
    xSql = xSql & " LEFT JOIN M_店舗詳細 "
    xSql = xSql & "  ON  M_発注分類.企業CD = M_店舗詳細.企業CD "
    xSql = xSql & "  AND M_発注分類.店舗CD = M_店舗詳細.店舗CD "
    
    xSql = xSql & " LEFT JOIN M_企業修正 "
    xSql = xSql & "  ON M_発注分類.企業CD = M_企業修正.企業CD "

    '【店舗仕入先選択マスタで選択を外された店舗を検索結果から除外】
    xSql = xSql & " LEFT JOIN M_店舗仕入先選択 "
    xSql = xSql & "  ON  M_店舗仕入先選択.店舗CD = M_発注分類.店舗CD "
    xSql = xSql & "  AND M_店舗仕入先選択.企業CD = M_発注分類.企業CD "
    
    If apstrComType = CON_SIIRE Then 
        '仕入先ログイン時
        xSql = xSql & " AND M_店舗仕入先選択.仕入先CD = ?" 
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)          '仕入先CD…Numeric(8, 0)
	Else
        '本部・店舗ログイン時
		xSql = xSql & " AND M_店舗仕入先選択.仕入先CD = 企業店舗食材.仕入先CD "
    End If
    
    '【地区名称を取得するための結合】
    xSql = xSql & " LEFT JOIN M_地区 "
    xSql = xSql & "  ON  M_店舗.企業CD = M_地区.企業CD "
    xSql = xSql & "  AND M_店舗.地区CD = M_地区.地区CD "
    
    '【業態名称を取得するための結合】
    xSql = xSql & " LEFT JOIN M_業態 "
    xSql = xSql & "  ON  M_店舗.企業CD = M_業態.企業CD "
    xSql = xSql & "  AND M_店舗.業態CD = M_業態.業態CD "        
        
    '仕入先、店舗ﾛｸﾞｲﾝ時
	If apstrComType = CON_SIIRE OR apstrComType = CON_TENPO Then
	    xSql = xSql & " LEFT JOIN " & xControl
	    xSql = xSql & " ON  M_発注分類.企業CD =" & xControl &".企業CD "
	    xSql = xSql & " AND " & xCode & "=" & xControl &"." & xColumn
	    xSql = xSql & " AND M_発注分類.発注分類CD =" & xControl &".発注分類CD "
	    If apstrComType = CON_SIIRE Then
	        xSql = xSql & " AND M_発注分類.店舗CD = M_発注分類制御_仕入先.KeyCD "
	        xSql = xSql & " AND M_発注分類制御_仕入先.Key区分 = 1 "
	    End If
    End If
    
    '■WHERE
    xSql = xSql & " WHERE "
    xSql = xSql & "  M_発注分類.企業CD = ?"
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)          '企業CD…Numeric(8, 0)
    
    '【閉店店舗対応用条件】
    xSql = xSql & " AND ( CASE WHEN M_店舗詳細.ASPITデータ終了日付 <> '9999/99/99' "
    xSql = xSql & "     THEN " 
    xSql = xSql & "         CONVERT(VARCHAR, DATEADD(MONTH, M_企業修正.終了店舗表示期間, M_店舗詳細.ASPITデータ終了日付), 111) "
    xSql = xSql & "     ELSE "
    xSql = xSql & "         '9999/99/99' "
    xSql = xSql & "     END "
    xSql = xSql & "     ) >= ?"
    Call xParameterList.AddVarchar(apstrKitenDay,10)            '基点日…Varchar(10)
    
    '【使用食材選択マスタで選択を外された業態を検索結果から除外】
    xSql = xSql & " AND TMP_使用食材選択_業態.企業食材CD IS NULL "
    
    '【使用食材選択マスタで選択を外された店舗を検索結果から除外】
    xSql = xSql & "      AND TMP_使用食材選択_店舗.企業食材CD IS NULL "
    
    '【店舗仕入先選択マスタで選択を外された店舗を検索結果から除外】
    If apstrComType = CON_SIIRE Then        
        '仕入先ログイン時
        xSql = xSql & " AND (企業店舗食材.企業食材CD IS NULL "
        xSql = xSql & "     OR  ( "
        xSql = xSql & "             ( "
        xSql = xSql & "                 ( 企業店舗食材.半製品区分 = 0 "
        xSql = xSql & "                 AND "
        xSql = xSql & "                   M_店舗仕入先選択.企業CD IS NOT NULL "
        xSql = xSql & "                 ) "
        xSql = xSql & "                 OR 企業店舗食材.半製品区分 = 1 "
        xSql = xSql & "             ) "
        xSql = xSql & "         ) "
        xSql = xSql & "     ) "
        xSql = xSql & " AND M_店舗仕入先選択.仕入先CD = ?" 
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)          '仕入先CD…Numeric(8, 0)
    Else
        '本部・店舗ログイン時
        xSql = xSql & " AND ( "
        xSql = xSql & "         ( "
        xSql = xSql & "             企業店舗食材.半製品区分 = 0 "
        xSql = xSql & "         AND "
        xSql = xSql & "             M_店舗仕入先選択.企業CD IS NOT NULL "
        xSql = xSql & "         ) "
        xSql = xSql & "         OR 企業店舗食材.半製品区分 = 1 "
        xSql = xSql & "     ) "
    End If
    
    '●複数食材追加の場合条件追加
    If apintTouroku = P_CON_METHOD_MULTI_INSERT Then
        xSql = xSql & " AND ｵｰﾀﾞﾌﾞｯｸ.食材CD IS NULL "
    End If
    
    '●複数食材削除の場合条件追加
    If apintTouroku = P_CON_METHOD_MULTI_DELETE Then
        xSql = xSql & " AND ｵｰﾀﾞﾌﾞｯｸ.食材CD IS NOT NULL "
    End If
    
    '■店舗ﾛｸﾞｲﾝ時以外
    If Not apstrComType = CON_TENPO Then
        '業態コード
        If left(apstrGyotaiCd,1) <> "0" Then
            xstrArrCd = Split(apstrGyotaiCd, ",")
            For xIdx = 0 To UBound(xstrArrCd)
                If xIdx = 0 Then
                    xSql = xSql & " AND	( M_店舗.業態CD = ?"
                    Call xParameterList.AddNumeric(xstrArrCd(xIdx),4,0)	        '業態CD…Numeric(4)
                Else
                    xSql = xSql & " OR M_店舗.業態CD = ?"
                    Call xParameterList.AddNumeric(xstrArrCd(xIdx),4,0)	        '業態CD…Numeric(4)
                End If
	        Next
	        xSql = xSql + ")"   
        End If
    End If
    
    '店舗コード
    If left(apstrTenpoCd,1) <> "0" Then        
        xstrArrCd = Split(apstrTenpoCd, ",")
        For xIdx = 0 To UBound(xstrArrCd)
            If xIdx = 0 Then
                xSql = xSql & " AND	( M_店舗.店舗CD = ?"
                Call xParameterList.AddNumeric(xstrArrCd(xIdx),4,0)	        '店舗CD…Numeric(4)
            Else
                xSql = xSql & " OR M_店舗.店舗CD = ?"
                Call xParameterList.AddNumeric(xstrArrCd(xIdx),4,0)	        '店舗CD…Numeric(4)
            End If
        Next
        xSql = xSql + ")"   
    End If
    
    '発注分類検索範囲
    Select Case apintHacchuRange
        Case P_CON_HACCHURANGE_VALUE
            '--値指定
            If apintHacchuCode_From <> "" Then
                xSql = xSql & " AND M_発注分類.発注分類CD = ?"
                Call xParameterList.AddNumeric(apintHacchuCode_From,4,0)	        '発注分類CD…Numeric(4)  
            End If
                     
        Case P_CON_HACCHURANGE_MULTI
            '--複数指定
            If apintHacchuCode_From <> "" Then
                xstrArrCd = Split(apintHacchuCode_From, ",")
                For xIdx = 0 To UBound(xstrArrCd)
                    If xIdx = 0 Then
                        xSql = xSql & " AND	( M_発注分類.発注分類CD =?"
                        Call xParameterList.AddNumeric(xstrArrCd(xIdx),4,0)	        '発注分類CD…Numeric(4)  
                    Else
                        xSql = xSql & " OR M_発注分類.発注分類CD =?"
                        Call xParameterList.AddNumeric(xstrArrCd(xIdx),4,0)	        '発注分類CD…Numeric(4)  
                    End If
		        Next
		        xSql = xSql + ")"
            End If
            
        Case P_CON_HACCHURANGE_FRONTMATCH
            '--前方一致
            If apintHacchuCode_From <> "" Then
                xSql = xSql & " AND M_発注分類.発注分類CD Like ?"
                Call xParameterList.AddVarchar(apintHacchuCode_From & "%",5)	    '発注分類CD…Varchar(5)
                '※ここでは文字型で扱う
            End If

        Case P_CON_HACCHURANGE_FANGE
            '--範囲指定
            If apintHacchuCode_From <> "" Then
                xSql = xSql & " AND M_発注分類.発注分類CD >= ?"
                Call xParameterList.AddNumeric(apintHacchuCode_From,4,0)	        '発注分類CD…Numeric(4)
            End If
            
            If apintHacchuCode_To <> "" Then
                xSql = xSql & " AND M_発注分類.発注分類CD <= ?"
                Call xParameterList.AddNumeric(apintHacchuCode_To,4,0)	            '発注分類CD…Numeric(4)  
            End If   
    End Select
    
    '発注分類名称
    If apstrHacchuName <> "" Then
        xSql = xSql & " AND M_発注分類.発注分類名称 Like ?"
        Call xParameterList.AddVarchar("%" & apstrHacchuName & "%",52)              '発注分類名称…Varchar(52)
    End If
    
    '使用業務区分
    If Not apintGyomuNm = "選択無し" Then
        
        If apblnGyomuOr = "true" Then
            xSql = xSql & " AND ( M_発注分類.使用区分 = 0 "
            apSwitch = true
        End If
        
        If apblnGyomuHacchu = "true" Then
            If apSwitch = false Then
                xSql = xSql & " AND ( "
                apSwitch = true
            Else
                xSql = xSql & " OR "
            End If
            xSql = xSql & " M_発注分類.使用区分 = 1 "
        End If
        
        If apblnGyomuZaiko = "true" Then
            If apSwitch = false Then
                xSql = xSql & " AND ( "
                apSwitch = true
            Else
                xSql = xSql & " OR "
            End If           
            xSql = xSql & " M_発注分類.使用区分 = 2 "
        End If
        xSql = xSql & " ) "
    End If
    
    '基準日
    if left(apstrRecordDate,1) <> "0" then
	    xSql = xSql & " AND M_発注分類.使用開始日 <= ?"
	    Call xParameterList.AddVarchar(LEFT(apstrRecordDate,10),10) '基準日…Varchar(19) 
	    xSql = xSql & " AND M_発注分類.使用終了日 >= ?"
	    Call xParameterList.AddVarchar(LEFT(apstrRecordDate,10),10) '基準日…Varchar(19) 
    end if          
   	
   	'★トランザクション開始
	objconn.BeginTrans
	
	If Not cfExecSql_Param(xSql,xParameterList,xCnt,"asCreateWkData(meisai_ajax_serch.asp)",apstrLogName,apblnConst_DebugMode) Then 
	    Set xParameterList = Nothing
		objConn.RollbackTrans
		Response.Clear()
        Response.Write("err")
	    Response.End
	end if
	Set xParameterList = Nothing
	objConn.CommitTrans	   
	'★トランザクション終了
End Sub
%>

<!--#############################################################################################-->
<!--####################                      業態                        #######################-->
<!--#############################################################################################-->
<%
Sub asCreateWkData2()
'************************************************************************
'*  関数名　　: function asCreateWkData2()
'*  機能概要　: WM_ｵｰﾀﾞﾌﾞｯｸ2作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 表示順：業態の場合に実行
'*  更新履歴  : Rev 13.10.15 新規作成 by 原田
'*            : Rev 15.2.28  複数食材を登録時エラー対応 by tamura
'************************************************************************
Dim	xSql
Dim	xCnt
Dim xParameterList
Dim xstrArrCd
Dim xControl
Dim xColumn
Dim xCode

    '■「仕入先」ユーザ
	If apstrComType = CON_SIIRE Then
	    xControl    = "M_発注分類制御_仕入先"
		xColumn     = "仕入先CD"
		xCode       = aplngLogonKigyoCd
    '■「店舗」ユーザ
	ElseIf apstrComType = CON_TENPO Then
	    xControl    = "M_発注分類制御_店舗"
		xColumn     = "店舗CD"
		xCode       = apstrTenpoCd
	End If
	
'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next
    Set xParameterList = New ParameterList

    xSql = xSql & " INSERT "
    xSql = xSql & " INTO WM_ｵｰﾀﾞﾌﾞｯｸ2( "
    xSql = xSql & "     SESSIONID"
    xSql = xSql & "     , 作成日時"
    xSql = xSql & "     , 企業CD"
    xSql = xSql & "     , KEYCD"
    xSql = xSql & "     , 発注分類CD"
    xSql = xSql & "     , 業態店舗区分"
    xSql = xSql & "     , 発注分類名称"
    xSql = xSql & "     , OB制御区分"
    xSql = xSql & "     , 使用開始日"
    xSql = xSql & "     , 使用終了日"
    xSql = xSql & "     , 使用区分"
    xSql = xSql & "     , 業態地区CD"
    xSql = xSql & "     , 業態地区名称"
    xSql = xSql & "     , 店舗CD"
    xSql = xSql & "     , 店舗名称"
    xSql = xSql & "     , 優先順位"
    xSql = xSql & "     , 選択"
    xSql = xSql & "     , 検索ﾌﾗｸﾞ"
    xSql = xSql & "     , 食材CD"
    xSql = xSql & "     , 終了フラグ"
    xSql = xSql & "     , 取扱終了日"
    xSql = xSql & "     , 登録日付"	    
    xSql = xSql & "     , 表示色"	        
    xSql = xSql & " ) "
    xSql = xSql & " SELECT DISTINCT "
    xSql = xSql & " ?"               
    Call xParameterList.AddVarchar(agstrSessionID,20)   'SESSIONID…Varchar(20)
    xSql = xSql & " , ?"           
    Call xParameterList.AddVarchar(agstrSysDate,19)	    '作成日時…Varchar(19) 
    xSql = xSql & " , M_業態発注分類.企業CD "           '企業CD
    xSql = xSql & " , M_業態発注分類.業態CD "           'KEYCD
    xSql = xSql & " , M_業態発注分類.発注分類CD "       '発注分類CD
    xSql = xSql & " , 0 "                               '業態店舗区分
    xSql = xSql & " , M_業態発注分類.発注分類名称 "     '発注分類名称
        
	'仕入先、店舗ﾛｸﾞｲﾝ時
	If apstrComType = CON_SIIRE OR apstrComType = CON_TENPO Then
	    xSql = xSql & " , ISNULL(" & xControl & ".OB制御区分,0)"	    
	Else
	    xSql = xSql & " ,0"
	End If
	
    xSql = xSql & " , M_業態発注分類.使用開始日 "       '使用開始日
    xSql = xSql & " , M_業態発注分類.使用終了日 "       '使用終了日
    xSql = xSql & " , M_業態発注分類.使用区分 "         '使用区分
    xSql = xSql & " , 0 "                               '業態地区CD
    xSql = xSql & " , M_業態.業態名称 "                 '業態地区名称
    xSql = xSql & " , 0 "                               '店舗CD
    xSql = xSql & " , '' "                              '店舗名称
    
    If apintTouroku = P_CON_METHOD_SINGLE Then          '優先順位,選択        
        xSql = xSql & " , ISNULL(ｵｰﾀﾞﾌﾞｯｸ.優先順位,9999) " 
        xSql = xSql & " , CASE WHEN ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IS NULL THEN '0' ELSE '1' END "
    Else
        xSql = xSql & " , '9999' " 
        xSql = xSql & " , '0' "                              
    End If
    
    xSql = xSql & "     , '0' "                         '検索ﾌﾗｸﾞ
    xSql = xSql & "     , ISNULL( 企業業態食材.企業食材CD, 業者食材.企業食材CD) "         '食材CD

    If apintTouroku = P_CON_METHOD_SINGLE Then
        xSql = xSql & " , CASE WHEN 企業業態食材.取扱終了日 > ? THEN '1' ELSE '0' END "   '終了フラグ
        Call xParameterList.AddVarchar(LEFT(agstrSysDate,10),10)	'作成日時…Varchar(10) 		
        xSql = xSql & " , ISNULL(企業業態食材.取扱終了日,'9999/99/99') AS 取扱終了日 "    '取扱終了日
    Else
        xSql = xSql & " , '0' "             '終了フラグ
        xSql = xSql & " , '9999/99/99' "    '取扱終了日    
    End If
    
    xSql = xSql & "     , ISNULL( ｵｰﾀﾞﾌﾞｯｸ.登録日付 , ? ) "     '登録日付
    Call xParameterList.AddVarchar(agstrSysDate,19)	            '作成日時…Varchar(19)
    
    xSql = xSql & "     , ｵｰﾀﾞﾌﾞｯｸ.表示色 "    
    
    xSql = xSql & " FROM"    
    xSql = xSql & " M_業態発注分類 "
    
    '【業者食材マスタ(未承認食材)を取得するための結合】
    xSql = xSql & " LEFT JOIN ( SELECT 企業CD "
    xSql = xSql & "                   ,企業食材CD "
    If apstrComType = CON_SIIRE Then
        xSql = xSql & "             FROM M_業者企業食材 "
    Else
        xSql = xSql & "             FROM M_企業食材 "
    End If
    
	xSql = xSql & " WHERE 企業食材CD IN ("
	xstrArrCd = Split(apstrSelectFoodCd, ",")
	For xIdx = 0 To UBound(xstrArrCd)
	  If xIdx > 0 Then
	    xSql = xSql & ", "
	  End If
	  xSql = xSql & "?"
	  Call xParameterList.AddVarchar(xstrArrCd(xIdx),13)
	Next
	xSql = xSql & ")"

    xSql = xSql & ") AS 業者食材 "
    xSql = xSql & "  ON  M_業態発注分類.企業CD = 業者食材.企業CD "
    
    '【終了フラグ・取扱終了日取得用外部結合】
    xSql = xSql & " LEFT JOIN ( "    
    xSql = xSql & "  SELECT * "    
    xSql = xSql & "  FROM (" & cfGetSubQuery_KigyoGyotaiShokuzai(agObjArgument_Gyotai) & ") AS VM_企業業態食材 "      
    xSql = xSql & "  WHERE "
 
    xstrArrCd = Split(apstrSelectFoodCd, ",")
    For xIdx = 0 To UBound(xstrArrCd)
        If xIdx = 0 Then
            xSql = xSql & " ( VM_企業業態食材.企業食材CD = ?"
            Call xParameterList.AddVarchar(xstrArrCd(xIdx),13)	    '企業食材CD…Varchar(13)
        Else
            xSql = xSql & " OR VM_企業業態食材.企業食材CD = ?"
            Call xParameterList.AddVarchar(xstrArrCd(xIdx),13)	    '企業食材CD…Varchar(13)
        End If
    Next
    xSql = xSql & ")"
    
    xSql = xSql & " ) AS 企業業態食材 "
    xSql = xSql & "   ON  M_業態発注分類.企業CD = 企業業態食材.企業CD "
    xSql = xSql & "   AND M_業態発注分類.業態CD = 企業業態食材.業態CD "
    xSql = xSql & "   AND 業者食材.企業食材CD =  企業業態食材.企業食材CD "
    
    '【優先順位・選択・登録日付の取得用外部結合】
    xSql = xSql & " LEFT JOIN ( "
    xSql = xSql & "  SELECT "
    xSql = xSql & "   企業CD "
    xSql = xSql & " , 業態CD "
    xSql = xSql & " , 発注分類CD "
    xSql = xSql & " , 食材CD "
    xSql = xSql & " , 優先順位 "
    xSql = xSql & " , 登録日付 "    
    xSql = xSql & " , 表示色 "    
    xSql = xSql & "  FROM M_業態ｵｰﾀﾞﾌﾞｯｸ "
    xSql = xSql & "  WHERE "
    xSql = xSql & "       企業CD = ?"
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)              '企業CD…Numeric(8, 0)
    
    xstrArrCd = Split(apstrSelectFoodCd, ",")
    For xIdx = 0 To UBound(xstrArrCd)
        If xIdx = 0 Then
            xSql = xSql & " AND ( 食材CD = ?"
            Call xParameterList.AddVarchar(xstrArrCd(xIdx),13)	    '食材CD…Varchar(13)
        Else
            xSql = xSql & " OR 食材CD = ?"
            Call xParameterList.AddVarchar(xstrArrCd(xIdx),13)	    '食材CD…Varchar(13)
        End If
    Next
    xSql = xSql + ")"
    
    xSql = xSql & " ) AS ｵｰﾀﾞﾌﾞｯｸ "
    xSql = xSql & "    ON  M_業態発注分類.企業CD = ｵｰﾀﾞﾌﾞｯｸ.企業CD "
    xSql = xSql & "    AND M_業態発注分類.業態CD = ｵｰﾀﾞﾌﾞｯｸ.業態CD "
    xSql = xSql & "    AND M_業態発注分類.発注分類CD = ｵｰﾀﾞﾌﾞｯｸ.発注分類CD "    
    xSql = xSql & "    AND ｵｰﾀﾞﾌﾞｯｸ.食材CD = ISNULL(企業業態食材.企業食材CD, 業者食材.企業食材CD) "   
    
    '【使用食材選択マスタで選択を外された業態を検索結果から除外】
    xSql = xSql & " LEFT JOIN M_使用食材選択 AS TMP_使用食材選択_業態 "
    xSql = xSql & "  ON  TMP_使用食材選択_業態.企業CD = M_業態発注分類.企業CD "
    xSql = xSql & "  AND TMP_使用食材選択_業態.KeyCD = M_業態発注分類.業態CD "
    xSql = xSql & "  AND TMP_使用食材選択_業態.区分 = 0 "  

    xstrArrCd = Split(apstrSelectFoodCd, ",")
    For xIdx = 0 To UBound(xstrArrCd)
        If xIdx = 0 Then
            xSql = xSql & " AND ( TMP_使用食材選択_業態.企業食材CD = ?"
            Call xParameterList.AddVarchar(xstrArrCd(xIdx),13)	    '企業食材CD…Varchar(13)
        Else
            xSql = xSql & " OR TMP_使用食材選択_業態.企業食材CD = ?"
            Call xParameterList.AddVarchar(xstrArrCd(xIdx),13)	    '企業食材CD…Varchar(13)
        End If
    Next
    xSql = xSql + ")"
    
    '【業態名称の取得】
    xSql = xSql & " LEFT JOIN M_業態 "
    xSql = xSql & "  ON  M_業態発注分類.企業CD = M_業態.企業CD "
    xSql = xSql & "  AND M_業態発注分類.業態CD = M_業態.業態CD "
    
    '【店舗CDの取得】
    xSql = xSql & " LEFT JOIN M_店舗 "
    xSql = xSql & "  ON  M_業態発注分類.企業CD = M_店舗.企業CD "
    xSql = xSql & "  AND M_業態発注分類.業態CD = M_店舗.業態CD "       
    
    '=============================================================================
    '仕入先、店舗ﾛｸﾞｲﾝ時
	If apstrComType = CON_SIIRE OR apstrComType = CON_TENPO Then
	    xSql = xSql & " LEFT JOIN " & xControl
	    xSql = xSql & " ON  M_業態発注分類.企業CD =" & xControl &".企業CD "
	    xSql = xSql & " AND " & xCode & "=" & xControl &"." & xColumn
	    xSql = xSql & " AND M_業態発注分類.発注分類CD =" & xControl &".発注分類CD "
	    If apstrComType = CON_SIIRE Then
	        xSql = xSql & " AND M_業態発注分類.業態CD = M_発注分類制御_仕入先.KeyCD "
	        xSql = xSql & " AND M_発注分類制御_仕入先.Key区分 = 0 "
	    End If
    End If	
    '=============================================================================
     
    '■WHERE
    xSql = xSql & " WHERE "
    xSql = xSql & "  M_業態発注分類.企業CD = ?" 
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)          '企業CD…Numeric(8, 0)
    
    '【使用食材選択マスタで選択を外された業態を検索結果から除外】
    xSql = xSql & " AND TMP_使用食材選択_業態.企業食材CD IS NULL "

    '●複数食材追加の場合条件追加
    If apintTouroku = P_CON_METHOD_MULTI_INSERT Then
        xSql = xSql & " AND ｵｰﾀﾞﾌﾞｯｸ.食材CD IS NULL "
    End If
    
    '●複数食材削除の場合条件追加
    If apintTouroku = P_CON_METHOD_MULTI_DELETE Then
        xSql = xSql & " AND ｵｰﾀﾞﾌﾞｯｸ.食材CD IS NOT NULL "
    End If
    
    '業態コード
    If left(apstrGyotaiCd,1) <> "0" Then        
        xstrArrCd = Split(apstrGyotaiCd, ",")
        For xIdx = 0 To UBound(xstrArrCd)
            If xIdx = 0 Then
                xSql = xSql & " AND ( M_業態.業態CD = ?"
                Call xParameterList.AddNumeric(xstrArrCd(xIdx),4,0)	    '業態CD…Numeric(4)
            Else
                xSql = xSql & " OR M_業態.業態CD = ?"
                Call xParameterList.AddNumeric(xstrArrCd(xIdx),4,0)	    '業態CD…Numeric(4)
            End If
        Next
        xSql = xSql + ")"
    End If
    
    '店舗コード
    If left(apstrTenpoCd,1) <> "0" Then        
        xstrArrCd = Split(apstrTenpoCd, ",")
        For xIdx = 0 To UBound(xstrArrCd)
            If xIdx = 0 Then
                xSql = xSql & " AND ( M_店舗.店舗CD = ?"
                Call xParameterList.AddNumeric(xstrArrCd(xIdx),4,0)	    '店舗CD…Numeric(4)
            Else
                xSql = xSql & " OR M_店舗.店舗CD = ?"
                Call xParameterList.AddNumeric(xstrArrCd(xIdx),4,0)	    '店舗CD…Numeric(4)
            End If
        Next
        xSql = xSql + ")"
    End If
    
    '発注分類検索範囲
    Select Case apintHacchuRange
        Case P_CON_HACCHURANGE_VALUE
            '--値指定
            If apintHacchuCode_From <> "" Then
                xSql = xSql & " AND M_業態発注分類.発注分類CD = ?"  
                Call xParameterList.AddNumeric(apintHacchuCode_From,4,0)    '発注分類CD…Numeric(4)     
            End If
                     
        Case P_CON_HACCHURANGE_MULTI
            '--複数指定
            If apintHacchuCode_From <> "" Then
                xstrArrCd = Split(apintHacchuCode_From, ",")
                For xIdx = 0 To UBound(xstrArrCd)
                    If xIdx = 0 Then
                        xSql = xSql & " AND	( M_業態発注分類.発注分類CD =?"
                        Call xParameterList.AddNumeric(xstrArrCd(xIdx),4,0)    '発注分類CD…Numeric(4)
                    Else
                        xSql = xSql & " OR M_業態発注分類.発注分類CD =?"
                        Call xParameterList.AddNumeric(xstrArrCd(xIdx),4,0)    '発注分類CD…Numeric(4)
                    End If
		        Next
		        xSql = xSql + ")"
            End If
            
        Case P_CON_HACCHURANGE_FRONTMATCH
            '--前方一致
            If apintHacchuCode_From <> "" Then
                xSql = xSql & " AND M_業態発注分類.発注分類CD Like ?" 
                Call xParameterList.AddVarchar(apintHacchuCode_From & "%",5)    '発注分類CD…Varchar(5)
            End If

        Case P_CON_HACCHURANGE_FANGE
            '--範囲指定
            If apintHacchuCode_From <> "" Then
                xSql = xSql & " AND M_業態発注分類.発注分類CD >= ?"
                Call xParameterList.AddNumeric(apintHacchuCode_From,4,0)    '発注分類CD…Numeric(4)
            End If
                            
            If apintHacchuCode_To <> "" Then   
                xSql = xSql & " AND M_業態発注分類.発注分類CD <= ?" 
                Call xParameterList.AddNumeric(apintHacchuCode_To,4,0)      '発注分類CD…Numeric(4)
            End If   
    End Select
    
    '発注分類名称
    If apstrHacchuName <> "" Then
        xSql = xSql & " AND M_業態発注分類.発注分類名称 Like ?"
        Call xParameterList.AddVarchar("%" & apstrHacchuName & "%",52)      '発注分類名称…Varchar(52)
    End If
    
    '使用業務区分
    If Not apintGyomuNm = "選択無し" Then
        apSwitch = false
        If apblnGyomuOr = "true" Then
            xSql = xSql & " AND ( M_業態発注分類.使用区分 = 0 "
            apSwitch = true
        End If
        
        If apblnGyomuHacchu = "true" Then
            If apSwitch = false Then
                xSql = xSql & " AND ( "
                apSwitch = true
            Else
                xSql = xSql & " OR "
            End If
            xSql = xSql & " M_業態発注分類.使用区分 = 1 "
        End If
        
        If apblnGyomuZaiko = "true" Then
            If apSwitch = false Then
                xSql = xSql & " AND ( "
                apSwitch = true
            Else
                xSql = xSql & " OR "
            End If           
            xSql = xSql & " M_業態発注分類.使用区分 = 2 "
        End If
        xSql = xSql & " ) "
    End If
    
    '基準日
    if left(apstrRecordDate,1) <> "0" then
	    xSql = xSql & " AND M_業態発注分類.使用開始日 <= ?"
	    Call xParameterList.AddVarchar(LEFT(apstrRecordDate,10),10) '基準日…Varchar(19) 
	    xSql = xSql & " AND M_業態発注分類.使用終了日 >= ?"
	    Call xParameterList.AddVarchar(LEFT(apstrRecordDate,10),10) '基準日…Varchar(19) 
    end if
    
	objconn.BeginTrans
	
	If Not cfExecSql_Param(xSql,xParameterList,xCnt,"asCreateWkData(meisai_ajax_serch.asp)",apstrLogName,apblnConst_DebugMode) Then 
	    Set xParameterList = Nothing
		objConn.RollbackTrans
		Response.Clear()
        Response.Write("err")
	    Response.End
	End If
	Set xParameterList = Nothing
	objConn.CommitTrans	   
End Sub
%>


<!--#############################################################################################-->
<!--####################                表示データ取得 　　               #######################-->
<!--#############################################################################################-->
<%
sub afGetData()
'************************************************************************
'*  関数名      : Sub afGetData()
'*  機能概要    : 表示データ取得
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.15 新規作成 by 原田
'************************************************************************
Dim xSql
Dim xParameterList
Dim xRecCnt
Dim xControl
Dim xColumn
Dim xCode

    '■「仕入先」ユーザ
	If apstrComType = CON_SIIRE Then
	    xControl    = "M_発注分類制御_仕入先"
		xColumn     = "仕入先CD"
		xCode       = aplngLogonKigyoCd
    '■「店舗」ユーザ
	ElseIf apstrComType = CON_TENPO Then
	    xControl    = "M_発注分類制御_店舗"
		xColumn     = "店舗CD"
		xCode       = apstrTenpoCd
	End If
	   
    Set xParameterList = New ParameterList
   	
	xSql = xSql & " SELECT "
	xSql = xSql & "   WM_ｵｰﾀﾞﾌﾞｯｸ2.SESSIONID "
	xSql = xSql & " , WM_ｵｰﾀﾞﾌﾞｯｸ2.作成日時 "
	xSql = xSql & " , WM_ｵｰﾀﾞﾌﾞｯｸ2.企業CD "
	xSql = xSql & " , WM_ｵｰﾀﾞﾌﾞｯｸ2.KEYCD "
	xSql = xSql & " , WM_ｵｰﾀﾞﾌﾞｯｸ2.発注分類CD "
	xSql = xSql & " , WM_ｵｰﾀﾞﾌﾞｯｸ2.優先順位 "
	xSql = xSql & " , WM_ｵｰﾀﾞﾌﾞｯｸ2.選択 "
	
	'複数食材の場合、カウント項目追加
    If Not apintTouroku = P_CON_METHOD_SINGLE Then
	    xSql = xSql & " , COUNT(WM_ｵｰﾀﾞﾌﾞｯｸ2.食材CD) "
	Else 
	    xSql = xSql & " ,  ''"
	End If
	
	xSql = xSql & " , WM_ｵｰﾀﾞﾌﾞｯｸ2.発注分類名称 "
    xSql = xSql & " , WM_ｵｰﾀﾞﾌﾞｯｸ2.使用開始日 "
    xSql = xSql & " , WM_ｵｰﾀﾞﾌﾞｯｸ2.使用終了日 "
    xSql = xSql & " , WM_ｵｰﾀﾞﾌﾞｯｸ2.使用区分 "
    xSql = xSql & " , WM_ｵｰﾀﾞﾌﾞｯｸ2.業態地区名称 "
    xSql = xSql & " , WM_ｵｰﾀﾞﾌﾞｯｸ2.終了フラグ "	
	xSql = xSql & " , WM_ｵｰﾀﾞﾌﾞｯｸ2.取扱終了日"
    xSql = xSql & " , WM_ｵｰﾀﾞﾌﾞｯｸ2.店舗名称 "
    xSql = xSql & " , WM_ｵｰﾀﾞﾌﾞｯｸ2.業態店舗区分 "
    
    If apintTouroku = P_CON_METHOD_SINGLE Then
        xSql = xSql & " , WM_ｵｰﾀﾞﾌﾞｯｸ2.食材CD "
    Else
        xSql = xSql & " , ''"
    End If
       
	'仕入先、店舗ﾛｸﾞｲﾝ時
	If apstrComType = CON_SIIRE Then
	    xSql = xSql & " , WM_ｵｰﾀﾞﾌﾞｯｸ2.OB制御区分"
	    xSql = xSql & " ,ISNULL(" & xControl & ".優先順位権限区分,1)"
	ElseIf apstrComType = CON_TENPO Then
	    xSql = xSql & " , WM_ｵｰﾀﾞﾌﾞｯｸ2.OB制御区分"
	End IF
	
	xSql = xSql & " FROM WM_ｵｰﾀﾞﾌﾞｯｸ2 "
	
	'仕入先、店舗ﾛｸﾞｲﾝ時
	If apstrComType = CON_SIIRE OR apstrComType = CON_TENPO Then
	    xSql = xSql & " LEFT JOIN " & xControl
	    xSql = xSql & " ON  WM_ｵｰﾀﾞﾌﾞｯｸ2.企業CD =" & xControl &".企業CD "
	    xSql = xSql & " AND " & xCode & "=" & xControl &"." & xColumn
	    xSql = xSql & " AND WM_ｵｰﾀﾞﾌﾞｯｸ2.発注分類CD =" & xControl &".発注分類CD "
	    If apstrComType = CON_SIIRE Then
	        xSql = xSql & " AND WM_ｵｰﾀﾞﾌﾞｯｸ2.KEYCD = M_発注分類制御_仕入先.KeyCD "
	        xSql = xSql & " AND WM_ｵｰﾀﾞﾌﾞｯｸ2.業態店舗区分 = M_発注分類制御_仕入先.Key区分 "
	    End If
    End If	

	xSql = xSql & " WHERE "
	xSql = xSql & "     WM_ｵｰﾀﾞﾌﾞｯｸ2.SESSIONID = ?"
	Call xParameterList.AddVarchar(agstrSessionID,20)           'SESSIONID…Varchar(20)
	xSql = xSql & " AND WM_ｵｰﾀﾞﾌﾞｯｸ2.作成日時  = ?"
	Call xParameterList.AddVarchar(agstrSysDate,19)	            '作成日時…Varchar(19) 
	xSql = xSql & " AND WM_ｵｰﾀﾞﾌﾞｯｸ2.企業CD    = ?"
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)          '企業CD…Numeric(8, 0)
    
    '[選択分] or [未選択分]押下時
    If agintMode = P_CON_SELECT_CHECK Then
        xSql = xSql & " AND WM_ｵｰﾀﾞﾌﾞｯｸ2.選択 = 1 "
    ElseIf agintMode = P_CON_SELECT_NONE Then
        xSql = xSql & " AND WM_ｵｰﾀﾞﾌﾞｯｸ2.選択 = 0 "
    End If
    
    '複数食材の場合
    If Not apintTouroku = P_CON_METHOD_SINGLE Then
        xSql = xSql & " GROUP BY "
        xSql = xSql & "   SESSIONID "
        xSql = xSql & " , 作成日時 "
        xSql = xSql & " , WM_ｵｰﾀﾞﾌﾞｯｸ2.企業CD "
        xSql = xSql & " , WM_ｵｰﾀﾞﾌﾞｯｸ2.KEYCD "
        xSql = xSql & " , WM_ｵｰﾀﾞﾌﾞｯｸ2.発注分類CD "
        xSql = xSql & " , 優先順位 "
        xSql = xSql & " , 選択 "
        xSql = xSql & " , 発注分類名称"
        xSql = xSql & " , 使用開始日"
        xSql = xSql & " , 使用終了日"
        xSql = xSql & " , 使用区分"
        xSql = xSql & " , 業態地区名称"
        xSql = xSql & " , 終了フラグ"
        xSql = xSql & " , 取扱終了日"
        xSql = xSql & " , 店舗名称"
        xSql = xSql & " , 業態店舗区分"
        xSql = xSql & " , 業態地区CD"
        xSql = xSql & " , WM_ｵｰﾀﾞﾌﾞｯｸ2.店舗CD" 
        
        '--仕入先ﾛｸﾞｲﾝ時
        If apstrComType = CON_SIIRE Then
            xSql = xSql & " , WM_ｵｰﾀﾞﾌﾞｯｸ2.OB制御区分"
            xSql = xSql & " , M_発注分類制御_仕入先.優先順位権限区分"
	    '--店舗ﾛｸﾞｲﾝ時
        ElseIf apstrComType = CON_TENPO Then
            xSql = xSql & " , WM_ｵｰﾀﾞﾌﾞｯｸ2.OB制御区分"
        End If
    End If    	
	
    '■ORDER BY
	xSql = xSql & " ORDER BY WM_ｵｰﾀﾞﾌﾞｯｸ2.業態地区CD, WM_ｵｰﾀﾞﾌﾞｯｸ2.店舗CD, WM_ｵｰﾀﾞﾌﾞｯｸ2.発注分類CD "
    
    apintResult = cfMkSearchTbl_Param(xSql, xParameterList, agintPage, agintListCnt, agintRcdNum, apMeisaiCount, apMeisaiTbl, "afGetData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	
	Set xParameterList = Nothing
	
	Select Case apintResult
	    Case SQL_NG
		    Response.Clear()
            Response.Write("err")
	        Response.End
	    Case SQL_DATA_NONE
	        If ((agintMode = P_CON_SELECT_CHECK) OR (agintMode = P_CON_SELECT_NONE)) Then
	            apintResult = SQL_SUCCESS
	        Else
	            Response.Clear()
	            Response.Write("data_none")
	            Response.End
	        End If
	    Case Else
		    'SQL_SUCCESS
	End Select
End Sub
%>

<!--#############################################################################################-->
<!--####################                  履歴更新   　　               　#######################-->
<!--#############################################################################################-->
<%'店舗履歴更新 %>
<%
Sub asRireki_Tenpo()
'************************************************************************
'*  関数名      : Sub asRireki_Tenpo()
'*  機能概要    : 履歴登録（店舗）
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.15 新規作成 by 原田
'************************************************************************
Dim xSql
Dim xCnt
Dim xParameterList

On Error Resume Next
    Set xParameterList = New ParameterList
	
	xSql = "INSERT INTO M_履歴_オーダーブック"
	xSql = xSql & " SELECT" 
	xSql = xSql & " ?"
	Call xParameterList.AddVarchar(agstrSessionID,20)           'SESSIONID…Varchar(20) 
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(agstrSysDate,19)	            '作成日時…Varchar(19) 
	xSql = xSql & ", 1 " 
	xSql = xSql & ", M_ｵｰﾀﾞﾌﾞｯｸ.企業CD "
	xSql = xSql & ", M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD "
	xSql = xSql & ", M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD" 
	xSql = xSql & ", M_ｵｰﾀﾞﾌﾞｯｸ.食材CD"
	xSql = xSql & ", M_ｵｰﾀﾞﾌﾞｯｸ.優先順位"
	xSql = xSql & ", M_ｵｰﾀﾞﾌﾞｯｸ.表示色"
	xSql = xSql & ", M_ｵｰﾀﾞﾌﾞｯｸ.ﾕｰｻﾞID"
	xSql = xSql & ", M_ｵｰﾀﾞﾌﾞｯｸ.更新日付"
	xSql = xSql & ", M_ｵｰﾀﾞﾌﾞｯｸ.登録日付"
	
	xSql = xSql & " FROM M_ｵｰﾀﾞﾌﾞｯｸ "
	xSql = xSql & " INNER JOIN WM_ｵｰﾀﾞﾌﾞｯｸ2 "
	xSql = xSql & " ON  M_ｵｰﾀﾞﾌﾞｯｸ.企業CD           = WM_ｵｰﾀﾞﾌﾞｯｸ2.企業CD "
	xSql = xSql & " AND M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD           = WM_ｵｰﾀﾞﾌﾞｯｸ2.店舗CD "
	xSql = xSql & " AND M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD       = WM_ｵｰﾀﾞﾌﾞｯｸ2.発注分類CD "
	xSql = xSql & " AND M_ｵｰﾀﾞﾌﾞｯｸ.食材CD           = WM_ｵｰﾀﾞﾌﾞｯｸ2.食材CD "
	xSql = xSql & " AND WM_ｵｰﾀﾞﾌﾞｯｸ2.SESSIONID      = ?"
	Call xParameterList.AddVarchar(agstrSessionID,20)           'SESSIONID…Varchar(20) 
	xSql = xSql & " AND WM_ｵｰﾀﾞﾌﾞｯｸ2.作成日時       = ?"
	Call xParameterList.AddVarchar(agstrSysDate,19)	            '作成日時…Varchar(19)
	xSql = xSql & " AND WM_ｵｰﾀﾞﾌﾞｯｸ2.業態店舗区分   = 1 "	
	'-----------------------------------------------------
	'複数削除の場合は選択有り(=1)
	If apintTouroku = P_CON_METHOD_MULTI_DELETE Then
	    xSql = xSql & " AND WM_ｵｰﾀﾞﾌﾞｯｸ2.選択 = 1 "
	Else
	    xSql = xSql & " AND WM_ｵｰﾀﾞﾌﾞｯｸ2.選択 = 0 "
	End If
	'-----------------------------------------------------
	xSql = xSql & " WHERE "
	xSql = xSql & " M_ｵｰﾀﾞﾌﾞｯｸ.企業CD = ?"
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)          '企業CD…Numeric(8, 0)
	
	xstrArrCd = Split(apstrSelectFoodCd, ",")
    For xIdx = 0 To UBound(xstrArrCd)
        If xIdx = 0 Then
            xSql = xSql & " AND ( M_ｵｰﾀﾞﾌﾞｯｸ.食材CD = ?"
            Call xParameterList.AddVarchar(xstrArrCd(xIdx),13)	    '食材CD…Varchar(13)
        Else
            xSql = xSql & " OR M_ｵｰﾀﾞﾌﾞｯｸ.食材CD = ?"
            Call xParameterList.AddVarchar(xstrArrCd(xIdx),13)	    '食材CD…Varchar(13)
        End If
    Next
    xSql = xSql + ")"

	objconn.BeginTrans

	'SQL実行
    If Not cfExecSql_Param(xSql,xParameterList,xCnt,"asRireki_Tenpo(meisai_ajax_search.asp)",apstrLogName,apblnConst_DebugMode) Then 
        objConn.RollbackTrans
		Set xParameterList = Nothing
		Response.Clear()
        Response.Write("err")
        Response.End
    End If
    Set xParameterList = Nothing  
	objConn.CommitTrans	
End Sub
%>

<%'業態履歴更新 %>
<%
Sub asRireki_Gyotai()
'************************************************************************
'*  関数名      : Sub asRireki_Gyotai()
'*  機能概要    : 履歴登録（業態）
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.15 新規作成 by 原田
'************************************************************************
Dim xSql
Dim xCnt
Dim xParameterList

On Error Resume Next
    Set xParameterList = New ParameterList
	
	xSql = "INSERT INTO M_履歴_オーダーブック"
    
	xSql = xSql & " SELECT" 
	xSql = xSql & " ?"
	Call xParameterList.AddVarchar(agstrSessionID,20)           'SESSIONID…Varchar(20)
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(agstrSysDate,19)	            '作成日時…Varchar(19) 
	xSql = xSql & ", 0 " 
	xSql = xSql & ", M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD "
	xSql = xSql & ", M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD "
	xSql = xSql & ", M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD" 
	xSql = xSql & ", M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD"
	xSql = xSql & ", M_業態ｵｰﾀﾞﾌﾞｯｸ.優先順位"
	xSql = xSql & ", M_業態ｵｰﾀﾞﾌﾞｯｸ.表示色"
	xSql = xSql & ", M_業態ｵｰﾀﾞﾌﾞｯｸ.ﾕｰｻﾞID"
	xSql = xSql & ", M_業態ｵｰﾀﾞﾌﾞｯｸ.更新日付"
	xSql = xSql & ", M_業態ｵｰﾀﾞﾌﾞｯｸ.登録日付"
	
	xSql = xSql & " FROM M_業態ｵｰﾀﾞﾌﾞｯｸ "
	xSql = xSql & " INNER JOIN WM_ｵｰﾀﾞﾌﾞｯｸ2 "
	xSql = xSql & " ON  M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD       = WM_ｵｰﾀﾞﾌﾞｯｸ2.企業CD "
	xSql = xSql & " AND M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD       = WM_ｵｰﾀﾞﾌﾞｯｸ2.KEYCD"
	xSql = xSql & " AND M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD   = WM_ｵｰﾀﾞﾌﾞｯｸ2.発注分類CD "
	xSql = xSql & " AND M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD       = WM_ｵｰﾀﾞﾌﾞｯｸ2.食材CD "
	xSql = xSql & " AND WM_ｵｰﾀﾞﾌﾞｯｸ2.SESSIONID  = ?"
	Call xParameterList.AddVarchar(agstrSessionID,20)           'SESSIONID…Varchar(20)
	xSql = xSql & " AND WM_ｵｰﾀﾞﾌﾞｯｸ2.作成日時   = ?"
	Call xParameterList.AddVarchar(agstrSysDate,19)	            '作成日時…Varchar(19)
	xSql = xSql & " AND WM_ｵｰﾀﾞﾌﾞｯｸ2.業態店舗区分 = 0 "
	'-----------------------------------------------------
	'複数削除の場合は選択有り(=1)
	If apintTouroku = P_CON_METHOD_MULTI_DELETE Then
	    xSql = xSql & " AND WM_ｵｰﾀﾞﾌﾞｯｸ2.選択 = 1 "
	Else
	    xSql = xSql & " AND WM_ｵｰﾀﾞﾌﾞｯｸ2.選択 = 0 "
	End If
	'-----------------------------------------------------
	
	xSql = xSql & " WHERE "
	xSql = xSql & "     M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD = ?"
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)          '企業CD…Numeric(8,0)
	
	xstrArrCd = Split(apstrSelectFoodCd, ",")
    For xIdx = 0 To UBound(xstrArrCd)
        If xIdx = 0 Then
            xSql = xSql & " AND ( M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD = ?"
            Call xParameterList.AddVarchar(xstrArrCd(xIdx),13)	    '食材CD…Varchar(13)
        Else
            xSql = xSql & " OR M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD = ?"
            Call xParameterList.AddVarchar(xstrArrCd(xIdx),13)	    '食材CD…Varchar(13)
        End If
    Next
    xSql = xSql + ")"
    
	objconn.BeginTrans

	'SQL実行
    If Not cfExecSql_Param(xSql,xParameterList,xCnt,"asRireki_Gyotai(meisai_ajax_search.asp)",apstrLogName,apblnConst_DebugMode) Then 
        objConn.RollbackTrans
		Set xParameterList = Nothing
		Response.Clear()
        Response.Write("err")
        Response.End
    End If
    Set xParameterList = Nothing  
	objConn.CommitTrans	
End Sub
%>

<!--#############################################################################################-->
<!--####################                  マスタ更新   　　               #######################-->
<!--#############################################################################################-->
<%'ｵｰﾀﾞｰﾌﾞｯｸ更新（店舗） %>
<%
Sub asUpdate_Tenpo()
'************************************************************************
'*  関数名      : Sub Update_Tenpo()
'*  機能概要    : 更新処理（店舗）
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.15 新規作成 by 原田
'************************************************************************
Dim xSql
Dim xCnt
Dim xParameterList
Dim xControl
Dim xColumn
Dim xCode

    '■「仕入先」ユーザ
	If apstrComType = CON_SIIRE Then
	    xControl    = "M_発注分類制御_仕入先"
		xColumn     = "仕入先CD"
		xCode       = aplngLogonKigyoCd
    '■「店舗」ユーザ
	ElseIf apstrComType = CON_TENPO Then
	    xControl    = "M_発注分類制御_店舗"
		xColumn     = "店舗CD"
		xCode       = apstrTenpoCd
	End If
	
On Error Resume Next
    Set xParameterList = New ParameterList
	
	xSql = "DELETE M_ｵｰﾀﾞﾌﾞｯｸ "
	xSql = xSql & " FROM M_ｵｰﾀﾞﾌﾞｯｸ "
	
	'=============================================================================
    '仕入先、店舗ﾛｸﾞｲﾝ時
	If apstrComType = CON_SIIRE OR apstrComType = CON_TENPO Then
	    xSql = xSql & " LEFT JOIN " & xControl
	    xSql = xSql & " ON  M_ｵｰﾀﾞﾌﾞｯｸ.企業CD =" & xControl &".企業CD "
	    xSql = xSql & " AND " & xCode & "=" & xControl &"." & xColumn
	    xSql = xSql & " AND M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD =" & xControl &".発注分類CD "
	    If apstrComType = CON_SIIRE Then
	        xSql = xSql & " AND M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD = M_発注分類制御_仕入先.KeyCD "
	        xSql = xSql & " AND M_発注分類制御_仕入先.Key区分 = 1 "
	    End If
    End If	
    '=============================================================================
    
	xSql = xSql & " INNER JOIN "
	xSql = xSql & " WM_ｵｰﾀﾞﾌﾞｯｸ2 "
	xSql = xSql & " ON  M_ｵｰﾀﾞﾌﾞｯｸ.企業CD           = WM_ｵｰﾀﾞﾌﾞｯｸ2.企業CD" 
	xSql = xSql & " AND M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD           = WM_ｵｰﾀﾞﾌﾞｯｸ2.KEYCD"
	xSql = xSql & " AND M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD       = WM_ｵｰﾀﾞﾌﾞｯｸ2.発注分類CD"
	xSql = xSql & " AND M_ｵｰﾀﾞﾌﾞｯｸ.食材CD           = WM_ｵｰﾀﾞﾌﾞｯｸ2.食材CD"
	xSql = xSql & " AND WM_ｵｰﾀﾞﾌﾞｯｸ2.SESSIONID      = ?"
	Call xParameterList.AddVarchar(agstrSessionID,20)           'SESSIONID…Varchar(20)
	xSql = xSql & " AND WM_ｵｰﾀﾞﾌﾞｯｸ2.作成日時       = ?"
	Call xParameterList.AddVarchar(agstrSysDate,19)	            '作成日時…Varchar(19) 

	xSql = xSql & " AND WM_ｵｰﾀﾞﾌﾞｯｸ2.業態店舗区分   = 1 "
    
    xSql = xSql & " WHERE "
	xSql = xSql & " M_ｵｰﾀﾞﾌﾞｯｸ.企業CD = ?"
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)          '企業CD…Numeric(8,0)
	
	xstrArrCd = Split(apstrSelectFoodCd, ",")
    For xIdx = 0 To UBound(xstrArrCd)
        If xIdx = 0 Then
            xSql = xSql & " AND ( M_ｵｰﾀﾞﾌﾞｯｸ.食材CD = ?"
            Call xParameterList.AddVarchar(xstrArrCd(xIdx),13)	    '食材CD…Varchar(13)
        Else
            xSql = xSql & " OR M_ｵｰﾀﾞﾌﾞｯｸ.食材CD = ?"
            Call xParameterList.AddVarchar(xstrArrCd(xIdx),13)	    '食材CD…Varchar(13)
        End If
    Next
    xSql = xSql + ")"
	
	If apintTouroku = P_CON_METHOD_MULTI_DELETE Then
	    xSql = xSql &   " AND WM_ｵｰﾀﾞﾌﾞｯｸ2.選択 = 1 "
	End If
	'=============================================================================
    '仕入先、店舗ﾛｸﾞｲﾝ時
    If apstrComType = CON_SIIRE OR apstrComType = CON_TENPO Then
        xSql = xSql &   " AND ([WM_ｵｰﾀﾞﾌﾞｯｸ2].[OB制御区分] = 0 "
        xSql = xSql &   "   OR [WM_ｵｰﾀﾞﾌﾞｯｸ2].[OB制御区分] = 1) "
    End If
    '=============================================================================
	objconn.BeginTrans

	'SQL実行
    If Not cfExecSql_Param(xSql,xParameterList,xCnt,"asUpdate_Tenpo(meisai_ajax_search.asp)",apstrLogName,apblnConst_DebugMode) Then 
        objConn.RollbackTrans
		Set xParameterList = Nothing
		Response.Clear()
        Response.Write("err")
        Response.End
    End If
    
    Set xParameterList = New ParameterList
	
	If Not apintTouroku = P_CON_METHOD_MULTI_DELETE Then
	    xSql = "INSERT INTO M_ｵｰﾀﾞﾌﾞｯｸ "
	    xSql = xSql & "(企業CD" 
	    xSql = xSql & ",店舗CD"
	    xSql = xSql & ",発注分類CD"
	    xSql = xSql & ",食材CD" 
	    xSql = xSql & ",優先順位"
	    xSql = xSql & ",ﾕｰｻﾞID" 
	    xSql = xSql & ",更新日付"
        xSql = xSql & ",登録日付"
        '-----5/26追加--------------------
        xSql = xSql & ",表示色"	    
        '---------------------------------)"
        xSql = xSql & ") "
    	
	    xSql = xSql & " SELECT" 
	    xSql = xSql & " WM_ｵｰﾀﾞﾌﾞｯｸ2.企業CD"
	    xSql = xSql & ",WM_ｵｰﾀﾞﾌﾞｯｸ2.店舗CD"
	    xSql = xSql & ",WM_ｵｰﾀﾞﾌﾞｯｸ2.発注分類CD" 
	    xSql = xSql & ",食材CD"
	    xSql = xSql & ",優先順位"
	    xSql = xSql & ",?"
	    Call xParameterList.AddVarchar(apstrLogonUserId,8)          'ログインユーザID…Varchar(8) 
	    xSql = xSql & ",?"
	    Call xParameterList.AddVarchar(cfSetDatetime(),19)	        'システム日付…Varchar(19) 
        xSql = xSql & ",CASE WHEN 登録日付 IS NULL THEN ? ELSE 登録日付 END "
    	Call xParameterList.AddVarchar(cfSetDatetime(),19)	        'システム日付…Varchar(19) 
    	'-----5/26追加--------------------
        xSql = xSql & ",WM_ｵｰﾀﾞﾌﾞｯｸ2.表示色"
        '---------------------------------)"
	    xSql = xSql & " FROM WM_ｵｰﾀﾞﾌﾞｯｸ2 "
	    '=============================================================================
        '仕入先、店舗ﾛｸﾞｲﾝ時
	    If apstrComType = CON_SIIRE OR apstrComType = CON_TENPO Then
	        xSql = xSql & " LEFT JOIN " & xControl
	        xSql = xSql & " ON  WM_ｵｰﾀﾞﾌﾞｯｸ2.企業CD =" & xControl &".企業CD "
	        xSql = xSql & " AND " & xCode & "=" & xControl &"." & xColumn
	        xSql = xSql & " AND WM_ｵｰﾀﾞﾌﾞｯｸ2.発注分類CD =" & xControl &".発注分類CD "
	        If apstrComType = CON_SIIRE Then
	            xSql = xSql & " AND WM_ｵｰﾀﾞﾌﾞｯｸ2.店舗CD = M_発注分類制御_仕入先.KeyCD "
	            xSql = xSql & " AND M_発注分類制御_仕入先.Key区分 = 1 "
	        End If
        End If	
        '=============================================================================
	    xSql = xSql & " WHERE SESSIONID = ?"
	    Call xParameterList.AddVarchar(agstrSessionID,20)           'SESSIONID…Varchar(20) 
	    xSql = xSql &   " AND 作成日時 = ?"
	    Call xParameterList.AddVarchar(agstrSysDate,19)	            '作成日時…Varchar(19) 
	    xSql = xSql &   " AND WM_ｵｰﾀﾞﾌﾞｯｸ2.企業CD = ?"
	    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)          '企業CD…Numeric(8,0)
	    xSql = xSql &   " AND 業態店舗区分 = 1 "
    	
	    If apintTourokuBefore = P_CON_METHOD_SINGLE Then
            xstrArrCd = Split(apstrSelectFoodCd, ",")
            For xIdx = 0 To UBound(xstrArrCd)
                If xIdx = 0 Then
                    xSql = xSql & " AND ( 食材CD = ?"
                    Call xParameterList.AddVarchar(xstrArrCd(xIdx),13)	    '食材CD…Varchar(13)
                Else
                    xSql = xSql & " OR 食材CD = ?"
                    Call xParameterList.AddVarchar(xstrArrCd(xIdx),13)	    '食材CD…Varchar(13)
                End If
            Next
            xSql = xSql + ")"
        End If    	
	    xSql = xSql &   " AND 選択 = 1 "
	    '=============================================================================
        '仕入先、店舗ﾛｸﾞｲﾝ時
	    If apstrComType = CON_SIIRE OR apstrComType = CON_TENPO Then
            xSql = xSql &   " AND ([WM_ｵｰﾀﾞﾌﾞｯｸ2].[OB制御区分] = 0 "
            xSql = xSql &   "   OR [WM_ｵｰﾀﾞﾌﾞｯｸ2].[OB制御区分] = 1) "
        End If
        '=============================================================================

	    'SQL実行
        If Not cfExecSql_Param(xSql,xParameterList,xCnt,"asUpdate_Tenpo(meisai_ajax_search.asp)",apstrLogName,apblnConst_DebugMode) Then 
            objConn.RollbackTrans
		    Set xParameterList = Nothing
		    Response.Clear()
            Response.Write("err")
            Response.End
        End If
	End If
	
	Set xParameterList = Nothing  
	objConn.CommitTrans	
	
End Sub
%>

<%'ｵｰﾀﾞｰﾌﾞｯｸ更新（業態） %>
<%
Sub asUpdate_Gyotai()
'************************************************************************
'*  関数名      : Sub asUpdate_Gyotai()
'*  機能概要    : 更新処理（業態）
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.15 新規作成 by 原田
'************************************************************************
Dim xSql
Dim xCnt
Dim xParameterList
Dim xControl
Dim xColumn
Dim xCode

    '■「仕入先」ユーザ
	If apstrComType = CON_SIIRE Then
	    xControl    = "M_発注分類制御_仕入先"
		xColumn     = "仕入先CD"
		xCode       = aplngLogonKigyoCd
    '■「店舗」ユーザ
	ElseIf apstrComType = CON_TENPO Then
	    xControl    = "M_発注分類制御_店舗"
		xColumn     = "店舗CD"
		xCode       = apstrTenpoCd
	End If
	
On Error Resume Next
    Set xParameterList = New ParameterList
    
	xSql = "DELETE M_業態ｵｰﾀﾞﾌﾞｯｸ "
	xSql = xSql & " FROM M_業態ｵｰﾀﾞﾌﾞｯｸ "
	'=============================================================================
    '仕入先、店舗ﾛｸﾞｲﾝ時
	If apstrComType = CON_SIIRE OR apstrComType = CON_TENPO Then
	    xSql = xSql & " LEFT JOIN " & xControl
	    xSql = xSql & " ON  M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD =" & xControl &".企業CD "
	    xSql = xSql & " AND " & xCode & "=" & xControl &"." & xColumn
	    xSql = xSql & " AND M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD =" & xControl &".発注分類CD "
	    If apstrComType = CON_SIIRE Then
	        xSql = xSql & " AND M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD = M_発注分類制御_仕入先.KeyCD "
	        xSql = xSql & " AND M_発注分類制御_仕入先.Key区分 = 0 "
	    End If
    End If	
    '=============================================================================
	xSql = xSql & " INNER JOIN "
	xSql = xSql & " WM_ｵｰﾀﾞﾌﾞｯｸ2 "	
	xSql = xSql & " ON  M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD       = WM_ｵｰﾀﾞﾌﾞｯｸ2.企業CD" 
	xSql = xSql & " AND M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD       = WM_ｵｰﾀﾞﾌﾞｯｸ2.KEYCD"
	xSql = xSql & " AND M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD   = WM_ｵｰﾀﾞﾌﾞｯｸ2.発注分類CD"
	xSql = xSql & " AND M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD       = WM_ｵｰﾀﾞﾌﾞｯｸ2.食材CD"
	xSql = xSql & " AND WM_ｵｰﾀﾞﾌﾞｯｸ2.SESSIONID      = ?"
	Call xParameterList.AddVarchar(agstrSessionID,20)           'SESSIONID…Varchar(20) 
	xSql = xSql & " AND WM_ｵｰﾀﾞﾌﾞｯｸ2.作成日時       = ?"
	Call xParameterList.AddVarchar(agstrSysDate,19)	            '作成日時…Varchar(19) 
	xSql = xSql & " AND WM_ｵｰﾀﾞﾌﾞｯｸ2.業態店舗区分   = 0 "
    
    xSql = xSql & " WHERE "
	xSql = xSql & "     M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD = ?"
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)          '企業CD…Numeric(8,0)
	
	xstrArrCd = Split(apstrSelectFoodCd, ",")
    For xIdx = 0 To UBound(xstrArrCd)
        If xIdx = 0 Then
            xSql = xSql & " AND ( M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD = ?"
            Call xParameterList.AddVarchar(xstrArrCd(xIdx),13)	    '食材CD…Varchar(13)
        Else
            xSql = xSql & " OR M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD = ?"
            Call xParameterList.AddVarchar(xstrArrCd(xIdx),13)	    '食材CD…Varchar(13)
        End If
    Next
    xSql = xSql + ")"
    
	If apintTouroku = P_CON_METHOD_MULTI_DELETE Then
	    xSql = xSql &   " AND WM_ｵｰﾀﾞﾌﾞｯｸ2.選択 = 1 "
	End If
	'=============================================================================
    '仕入先、店舗ﾛｸﾞｲﾝ時
    If apstrComType = CON_SIIRE OR apstrComType = CON_TENPO Then
        xSql = xSql &   " AND ([WM_ｵｰﾀﾞﾌﾞｯｸ2].[OB制御区分] = 0 "
        xSql = xSql &   "   OR [WM_ｵｰﾀﾞﾌﾞｯｸ2].[OB制御区分] = 1) "
    End If
    '=============================================================================
	objconn.BeginTrans

	'SQL実行
    If Not cfExecSql_Param(xSql,xParameterList,xCnt,"asUpdate_Gyotai(meisai_ajax_search.asp)",apstrLogName,apblnConst_DebugMode) Then 
        objConn.RollbackTrans
		Set xParameterList = Nothing
		Response.Clear()
        Response.Write("err")
        Response.End
    End If
    
    Set xParameterList = New ParameterList
	
	If Not apintTouroku = P_CON_METHOD_MULTI_DELETE Then
	    xSql = "INSERT INTO M_業態ｵｰﾀﾞﾌﾞｯｸ "
	    xSql = xSql & "(企業CD" 
	    xSql = xSql & ",業態CD"
	    xSql = xSql & ",発注分類CD"
	    xSql = xSql & ",食材CD" 
	    xSql = xSql & ",優先順位"
	    xSql = xSql & ",ﾕｰｻﾞID" 
	    xSql = xSql & ",更新日付"
        xSql = xSql & ",登録日付"    
        xSql = xSql & ",表示色"	            
        xSql = xSql & ") "
    	
	    xSql = xSql & " SELECT" 
	    xSql = xSql & " WM_ｵｰﾀﾞﾌﾞｯｸ2.企業CD"
	    xSql = xSql & ",WM_ｵｰﾀﾞﾌﾞｯｸ2.KEYCD"
	    xSql = xSql & ",WM_ｵｰﾀﾞﾌﾞｯｸ2.発注分類CD" 
	    xSql = xSql & ",食材CD"
	    xSql = xSql & ",優先順位"
	    xSql = xSql & ",?"
	    Call xParameterList.AddVarchar(apstrLogonUserId,8)          'ログインユーザID…Varchar(8) 
	    xSql = xSql & ",?"
	    Call xParameterList.AddVarchar(cfSetDatetime(),19)	        'システム日付…Varchar(19) 
        xSql = xSql & ",CASE WHEN 登録日付 IS NULL THEN ? ELSE 登録日付 END "
        Call xParameterList.AddVarchar(cfSetDatetime(),19)	        'システム日付…Varchar(19)     	
        xSql = xSql & ",WM_ｵｰﾀﾞﾌﾞｯｸ2.表示色"        
        
	    xSql = xSql & " FROM WM_ｵｰﾀﾞﾌﾞｯｸ2 "
	    '=============================================================================
        '仕入先、店舗ﾛｸﾞｲﾝ時
	    If apstrComType = CON_SIIRE OR apstrComType = CON_TENPO Then
	        xSql = xSql & " LEFT JOIN " & xControl
	        xSql = xSql & " ON  WM_ｵｰﾀﾞﾌﾞｯｸ2.企業CD =" & xControl &".企業CD "
	        xSql = xSql & " AND " & xCode & "=" & xControl &"." & xColumn
	        xSql = xSql & " AND WM_ｵｰﾀﾞﾌﾞｯｸ2.発注分類CD =" & xControl &".発注分類CD "
	        If apstrComType = CON_SIIRE Then
	            xSql = xSql & " AND WM_ｵｰﾀﾞﾌﾞｯｸ2.KEYCD = M_発注分類制御_仕入先.KeyCD "
	            xSql = xSql & " AND M_発注分類制御_仕入先.Key区分 = 0 "
	        End If
        End If	
        '=============================================================================
	    xSql = xSql & " WHERE SESSIONID     = ?"
	    Call xParameterList.AddVarchar(agstrSessionID,20)           'SESSIONID…Varchar(20) 
	    xSql = xSql &   " AND 作成日時      = ?"
	    Call xParameterList.AddVarchar(agstrSysDate,19)	            '作成日時…Varchar(19) 
	    xSql = xSql &   " AND WM_ｵｰﾀﾞﾌﾞｯｸ2.企業CD        = ?"
	    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)          '企業CD…Numeric(8,0)
	    xSql = xSql &   " AND 業態店舗区分  = 0 "    	
	    If apintTourokuBefore = P_CON_METHOD_SINGLE Then
            xstrArrCd = Split(apstrSelectFoodCd, ",")
            For xIdx = 0 To UBound(xstrArrCd)
                If xIdx = 0 Then
                    xSql = xSql & " AND ( 食材CD = ?"
                    Call xParameterList.AddVarchar(xstrArrCd(xIdx),13)	    '食材CD…Varchar(13)
                Else
                    xSql = xSql & " OR 食材CD = ?"
                    Call xParameterList.AddVarchar(xstrArrCd(xIdx),13)	    '食材CD…Varchar(13)
                End If
            Next
            xSql = xSql + ")"
        End If    	
	    xSql = xSql &   " AND 選択 = 1 "
        '=============================================================================
        '仕入先、店舗ﾛｸﾞｲﾝ時
	    If apstrComType = CON_SIIRE OR apstrComType = CON_TENPO Then
            xSql = xSql &   " AND ([WM_ｵｰﾀﾞﾌﾞｯｸ2].[OB制御区分] = 0 "
            xSql = xSql &   "   OR [WM_ｵｰﾀﾞﾌﾞｯｸ2].[OB制御区分] = 1) "
        End If
        '=============================================================================
        
	    'SQL実行
        If Not cfExecSql_Param(xSql,xParameterList,xCnt,"asUpdate_Gyotai(meisai_ajax_search.asp)",apstrLogName,apblnConst_DebugMode) Then 
            objConn.RollbackTrans
		    Set xParameterList = Nothing
		    Response.Clear()
            Response.Write("err")
            Response.End
        End If
	End If
	
	Set xParameterList = Nothing  
	objConn.CommitTrans		
End Sub

'************************************************************************
'*  関数名      : Function asGetColor
'*  機能概要    : 色項目を取得
'*  引数        : なし
'*  備考        :
'*  更新履歴    : Rev 14.05.26 新規作成 by 原田
'************************************************************************
Sub asGetColor(ByRef rColorCnt, ByRef rColorTbl)

    Dim xSql
    Dim xParameterList
    
    Set xParameterList = New ParameterList
    
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "   色ID "
    xSql = xSql & " , 色コード"
    xSql = xSql & " FROM MNT_OB色設定"
	
    Call cfMkArraySearchData_Param(xSql, xParameterList, rColorCnt, rColorTbl, "asGetColor(default_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	
    Set xParameterList = Nothing
End Sub
%>

<%'ｵｰﾀﾞｰﾌﾞｯｸ更新（店舗） %>
<%
Sub asUpdateColor_Tenpo()
'************************************************************************
'*  関数名      : Sub asUpdateColor_Tenpo()
'*  機能概要    : 色更新処理（店舗）
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.15 新規作成 by 原田
'************************************************************************
    Dim xSql
    Dim xRcdCount
    Dim xParameterList 
    Dim xstrArrCd
    Dim xstrFoodCd
        xstrFoodCd = ""
        
    Set xParameterList = New ParameterList
    
    xstrArrCd = Split(apstrSelectFoodCd, ",")
    For xIdx = 0 To UBound(xstrArrCd)
        If xstrFoodCd = "" Then 
            xstrFoodCd = "'" & xstrArrCd(xIdx) & "'"
        Else 
            xstrFoodCd = xstrFoodCd & ",'" & xstrArrCd(xIdx) & "'"
        End If
    Next
    
    'SQL文
    xSql = ""
	xSql = xSql & " UPDATE [M_ｵｰﾀﾞﾌﾞｯｸ] SET"
	xSql = xSql & " [表示色] = ?,"
	xSql = xSql & " [ﾕｰｻﾞID] = ?,"
	xSql = xSql & " [更新日付] = ?,"
	xSql = xSql & " [登録日付] = [WM_ｵｰﾀﾞﾌﾞｯｸ2].[登録日付]"
	Call xParameterList.AddNumeric(apintSetColor, 2, 0)     '表示色…Numeric(2)		
	Call xParameterList.AddVarchar(apstrLogonUserId,8)      'ﾕｰｻﾞID…Varchar(8)	
	Call xParameterList.AddVarchar(agstrSysDate, 19)        '作成日時…varchar(19)
	xSql = xSql & " FROM( SELECT [WM_ｵｰﾀﾞﾌﾞｯｸ2].[企業CD], "
	xSql = xSql & "             [WM_ｵｰﾀﾞﾌﾞｯｸ2].[KEYCD], "
	xSql = xSql & "             [WM_ｵｰﾀﾞﾌﾞｯｸ2].[発注分類CD], "
	xSql = xSql & "             [WM_ｵｰﾀﾞﾌﾞｯｸ2].[食材CD], "
	xSql = xSql & "             [WM_ｵｰﾀﾞﾌﾞｯｸ2].[登録日付] "
	xSql = xSql & "        FROM [WM_ｵｰﾀﾞﾌﾞｯｸ2] "	
	xSql = xSql & "       WHERE [WM_ｵｰﾀﾞﾌﾞｯｸ2].[SESSIONID] = ?"
	xSql = xSql & "        AND  [WM_ｵｰﾀﾞﾌﾞｯｸ2].[作成日時] = ?"
	xSql = xSql & "        AND  [WM_ｵｰﾀﾞﾌﾞｯｸ2].[企業CD] = ?"
	xSql = xSql & "        AND  [WM_ｵｰﾀﾞﾌﾞｯｸ2].[業態店舗区分] = 1"
	xSql = xSql & "        AND  [WM_ｵｰﾀﾞﾌﾞｯｸ2].[食材CD] IN (" & xstrFoodCd & ")"
	xSql = xSql & "        AND  [WM_ｵｰﾀﾞﾌﾞｯｸ2].[選択] = 1"	
    
    If apstrComType = CON_TENPO Then
	'店舗ﾛｸﾞｲﾝ時
	    xSql = xSql & " AND [WM_ｵｰﾀﾞﾌﾞｯｸ2].[OB制御区分] = 0 "	    
	ElseIf apstrComType = CON_SIIRE Then
    '仕入先ﾛｸﾞｲﾝ時
        xSql = xSql & " AND [WM_ｵｰﾀﾞﾌﾞｯｸ2].[OB制御区分] <> 2 "
    End If
    
	xSql = xSql & " ) as WM_ｵｰﾀﾞﾌﾞｯｸ2 "
	Call xParameterList.AddVarchar(agstrSessionID, 20)      'SESSIONID…varchar(20)
	Call xParameterList.AddVarchar(agstrSysDate, 19)        '作成日時…varchar(19)
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD…Numeric(8,0)
	xSql = xSql & " WHERE [M_ｵｰﾀﾞﾌﾞｯｸ].[企業CD] = [WM_ｵｰﾀﾞﾌﾞｯｸ2].[企業CD] "
    xSql = xSql & "  AND  [M_ｵｰﾀﾞﾌﾞｯｸ].[店舗CD] = [WM_ｵｰﾀﾞﾌﾞｯｸ2].[KEYCD] "
    xSql = xSql & "  AND  [M_ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD] = [WM_ｵｰﾀﾞﾌﾞｯｸ2].[発注分類CD] "
    xSql = xSql & "  AND  [M_ｵｰﾀﾞﾌﾞｯｸ].[食材CD] IN (" & xstrFoodCd & ")"
	
	
    
	'UPDATE実行
	objconn.BeginTrans
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "asUpdateColor_Tenpo(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
	    objConn.RollbackTrans
	    Set xParameterList = Nothing
		Response.Clear()
        Response.Write("err")
        Response.End		
		Exit Sub
	End If
	Set xParameterList = Nothing
	objConn.CommitTrans	
End Sub
%>

<%'ｵｰﾀﾞｰﾌﾞｯｸ更新（業態） %>
<%
Sub asUpdateColor_Gyotai()
'************************************************************************
'*  関数名      : Sub asUpdateColor_Gyotai()
'*  機能概要    : 色更新処理（業態）
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.15 新規作成 by 原田
'************************************************************************
    Dim xSql
    Dim xRcdCount
    Dim xParameterList 
    Dim xstrArrCd
    Dim xstrFoodCd
        xstrFoodCd = ""
    
    Set xParameterList = New ParameterList
    
    xstrArrCd = Split(apstrSelectFoodCd, ",")
    For xIdx = 0 To UBound(xstrArrCd)
        If xstrFoodCd = "" Then 
            xstrFoodCd = "'" & xstrArrCd(xIdx) & "'"
        Else 
            xstrFoodCd = xstrFoodCd & ",'" & xstrArrCd(xIdx) & "'"
        End If
    Next

    'SQL文
	xSql = ""
	xSql = xSql & " UPDATE [M_業態ｵｰﾀﾞﾌﾞｯｸ] SET"
	xSql = xSql & " [表示色] = ?,"
	xSql = xSql & " [ﾕｰｻﾞID] = ?,"
	xSql = xSql & " [更新日付] = ?,"
	xSql = xSql & " [登録日付] = [WM_ｵｰﾀﾞﾌﾞｯｸ2].[登録日付]"
	Call xParameterList.AddNumeric(apintSetColor, 2, 0)     '表示色…Numeric(2)		
	Call xParameterList.AddVarchar(apstrLogonUserId,8)      'ﾕｰｻﾞID…Varchar(8)	
	Call xParameterList.AddVarchar(agstrSysDate, 19)        '作成日時…varchar(19)
	xSql = xSql & " FROM( SELECT [WM_ｵｰﾀﾞﾌﾞｯｸ2].[企業CD], "
	xSql = xSql & "             [WM_ｵｰﾀﾞﾌﾞｯｸ2].[KEYCD], "
	xSql = xSql & "             [WM_ｵｰﾀﾞﾌﾞｯｸ2].[発注分類CD], "
	xSql = xSql & "             [WM_ｵｰﾀﾞﾌﾞｯｸ2].[食材CD], "
	xSql = xSql & "             [WM_ｵｰﾀﾞﾌﾞｯｸ2].[登録日付] "
	xSql = xSql & "        FROM [WM_ｵｰﾀﾞﾌﾞｯｸ2] "
	xSql = xSql & "       WHERE [WM_ｵｰﾀﾞﾌﾞｯｸ2].[SESSIONID] = ?"
	xSql = xSql & "        AND  [WM_ｵｰﾀﾞﾌﾞｯｸ2].[作成日時] = ?"
	xSql = xSql & "        AND  [WM_ｵｰﾀﾞﾌﾞｯｸ2].[企業CD] = ?"
	xSql = xSql & "        AND  [WM_ｵｰﾀﾞﾌﾞｯｸ2].[業態店舗区分] = 0"
	xSql = xSql & "        AND  [WM_ｵｰﾀﾞﾌﾞｯｸ2].[食材CD] IN (" & xstrFoodCd & ")"
	xSql = xSql & "        AND  [WM_ｵｰﾀﾞﾌﾞｯｸ2].[選択] = 1"
	
	If apstrComType = CON_SIIRE Then
    '仕入先ﾛｸﾞｲﾝ時
        If xIntOB_Siire <> 1 Then
            xSql = xSql & " AND [WM_ｵｰﾀﾞﾌﾞｯｸ2].[OB制御区分] <> 2 "            
        End If
    End If
        
	xSql = xSql & " ) as WM_ｵｰﾀﾞﾌﾞｯｸ2 "
	Call xParameterList.AddVarchar(agstrSessionID, 20)      'SESSIONID…varchar(20)
	Call xParameterList.AddVarchar(agstrSysDate, 19)        '作成日時…varchar(19)
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD…Numeric(8,0)
	xSql = xSql & " WHERE [M_業態ｵｰﾀﾞﾌﾞｯｸ].[企業CD] = [WM_ｵｰﾀﾞﾌﾞｯｸ2].[企業CD] "
    xSql = xSql & "  AND  [M_業態ｵｰﾀﾞﾌﾞｯｸ].[業態CD] = [WM_ｵｰﾀﾞﾌﾞｯｸ2].[KEYCD] "
    xSql = xSql & "  AND  [M_業態ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD] = [WM_ｵｰﾀﾞﾌﾞｯｸ2].[発注分類CD] "
    xSql = xSql & "  AND  [M_業態ｵｰﾀﾞﾌﾞｯｸ].[食材CD] IN (" & xstrFoodCd & ")"
    
    
	'UPDATE実行
	objconn.BeginTrans
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "asUpdateColor_Gyotai(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
	    objConn.RollbackTrans
	    Set xParameterList = Nothing
		Response.Clear()
        Response.Write("err")
        Response.End		
		Exit Sub
	End If
	Set xParameterList = Nothing
	objConn.CommitTrans	
End Sub
%>