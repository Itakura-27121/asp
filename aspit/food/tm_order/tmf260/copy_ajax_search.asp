<!-- copy_ajax_search.asp -->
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
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/hacchu_bunrui_gyotai/HacchuBunruiGyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/hacchu_bunrui_gyotai/HacchuBunruiGyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/hacchu_bunrui_tenpo/HacchuBunruiTenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/hacchu_bunrui_tenpo/HacchuBunruiTenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/gyotai/GyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/gyotai/GyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/hacchu_bunrui_gyotai/HacchuBunruiGyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/hacchu_bunrui_gyotai/HacchuBunruiGyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/hacchu_bunrui_tenpo/HacchuBunruiTenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/hacchu_bunrui_tenpo/HacchuBunruiTenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="const.asp"-->
<!--#INCLUDE FILE="default_js.asp"-->
<!--#INCLUDE FILE="default_vbs.asp"-->
<!--#INCLUDE FILE="default_html.asp"-->
<!--#INCLUDE FILE="copy_ajax_search_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<%
'************************************************************************
'*  ファイル名  : copy_ajax_search.asp
'*  機能概要    : 複写元、複写先検索のajax処理
'*  備考        : 
'*  更新履歴    : Rev 13.09.11 新規作成 by 原田
'************************************************************************
    Dim xIntOB_Siire
    xIntOB_Siire = 1
    
	'■変数宣言
	Dim apSwitch                    '使用区分の場合分けで使用
	    apSwitch = False
	'＜検索結果表示用＞ 
	Dim agFromCount                 '複写元表示件数
	Dim agFromTbl()	                '複写元リスト配列
	Dim apResult_From               '複写元検索結果判定
	
	Dim agToCount                   '複写先表示件数
	Dim agToTbl()	                '複写先リスト配列
	Dim apResult_To                 '複写先検索結果判定
	
	'＜引継値用＞
	Dim objBASP
	Dim aplngKigyoCd                '企業CD
	Dim apintUnit_From              '発注分類設定単位（複写元）
	Dim apintGyotaiTenpoCd_From     '業態、店舗CD（複写元）
	Dim agstrGyoutaiTenpoIndex      '業態、店舗INDEX（複写元）
	Dim apintHacchuCd_From          '発注分類CD(複写元)
    
    Dim apintUnit_To                '発注分類設定単位（複写先）
	Dim apintHacchuCdFrom_To        '発注分類CD_From(複写先)
	Dim apintHacchuCdTo_To          '発注分類CD_To(複写先)
	Dim apintHacchuRange            '発注分類指定範囲
	Dim apintHacchuNm_To            '発注分類名称
    Dim apstrRecordDate             '基準日
    Dim apblnUse_Fin                '基準日時点で使用終了フラグ
    Dim apblnUse_Now                '基準日時点で使用中フラグ
    Dim apblnUse_Before             '基準日時点で使用開始前フラグ
    Dim apblnGyomuOr                '使用業務区分(発注・在庫)
    Dim apblnGyomuHacchu            '使用業務区分(発注)
    Dim apblnGyomuZaiko             '使用業務区分(在庫)
    Dim apintGyomuNm                '使用業務区分名
    
	'POSTされた値を取得
	Set objBASP = Server.CreateObject("BASP21")
	apstrLogName            = cfRequestToCStr("strLogName")
    aplngKigyoCd            = cfRequestToCLng("lngKigyoCd", 0)
	apintUnit_From          = cfRequestToCInt("intUnitFrom", 0)
    apintHacchuCd_From      = cfRequestToCInt("intHacchu", 0)
    apintUnit_To            = cfRequestToCInt("intUnitTo", 0)        
	apintHacchuCdFrom_To    = Replace(cfRequestToCStr("intHacchuCode_From")," ","")
	apintHacchuCdTo_To      = cfRequestToCStr("intHacchuCode_To")
	apintHacchuRange        = cfRequestToCInt("intHacchuRange", 0)
	apintHacchuNm_To        = cfRequestToCStrWithBASP("strHacchuName", objBASP)
	apstrRecordDate         = request("intRecordYear") & "/" & right("00" & cstr(request("intRecordMonth")),2) & "/" & right("00" & cstr(request("intRecordDay")),2) & " " & "00:00:00"
    apblnUse_Fin            = request("blnUse_Fin")
    apblnUse_Now            = request("blnUse_Now")
    apblnUse_Before         = request("blnUse_Before")
    apblnGyomuOr            = request("blnGyomuOr")
    apblnGyomuHacchu        = request("blnGyomuHacchu")
    apblnGyomuZaiko         = request("blnGyomuZaiko")
    Set objBASP = Nothing
    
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
	
	'■業態選択時
	If Cint(apintUnit_From)=1 Then
	    apintGyotaiTenpoCd_From = cfRequestToCInt("intGyotaiTenpo", 0)
    '■店舗選択時
	Else
		agstrGyoutaiTenpoIndex = cfRequestToCInt("intGyotaiTenpo", 0)
		'店舗INDEXから店舗CD取得
		If Not apstrComType = CON_SIIRE then
		    apintGyotaiTenpoCd_From =  cfGetTenpoCd_Param(G_CON_FC_MODE_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, apstrKitenDay, aplngLogonKigyoCd, agstrGyoutaiTenpoIndex, apblnConst_DebugMode)
	    Else
	        apintGyotaiTenpoCd_From = agstrGyoutaiTenpoIndex
	    End If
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
	' 返却データ作成（HTML作成）
	'--------------------------------------------------------
	Response.Clear()

	Select Case apintDefault_ErrCd
	    Case P_CON_MEISAI_RESULT_ERROR						'-- エラー発生
		    Call asCreateHtml_CreateMessageHtml(MSG_ERR001)
	    Case P_CON_MEISAI_RESULT_DATA_NONE					'-- データ無し
		    Call asCreateHtml_CreateMessageHtml(MSG_INF007)
	    Case P_CON_MEISAI_RESULT_SUCCESS					'-- 処理成功
	        If (agToCount = 1 AND CInt(agToTbl(P_CON_COL_HACCHU_CD_TO, 0)) = CInt(agFromTbl(P_CON_COL_HACCHU_CD_FROM, 0))) = true Then
    	        Call asCreateHtml_CreateMessageHtml(MSG_INF007)
    	    Else
    	        Call asCreateHtml_Copy_Search()
    	    End If
	End Select
%>

<% 'メイン処理 %>
<%	
Sub asMeisai_Search_ajaxMain()
'************************************************************************
'*  関数名　　: Sub asMeisai_Search_ajaxMain()
'*  機能概要　: データ取得処理を実行
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴    : Rev 13.09.11 新規作成 by 原田
'************************************************************************
    '--------------------------------------------------
	' ｵｰﾀﾞｰﾌﾞｯｸ制御_OBメンテ区分(仕入先の場合のみ）           
	'--------------------------------------------------
	If apstrComType = CON_SIIRE Then
	    If Not afOrderBookCheck2_x() Then Exit Sub
	End If
	
    '--------------------------------------------------
	' 複写元取得SQL（agFromCount,agFromTbl取得)
	'--------------------------------------------------
    If Not afFromSearch() Then Exit Sub

	'--------------------------------------------------
	' 複写先取得SQL（agToCount,agToTbl取得)
	'--------------------------------------------------
    If apintDefault_ErrCd <> P_CON_MEISAI_RESULT_ERROR then
        If Not afToSearch() Then Exit Sub
    End If
End Sub
%>

<%
Function afOrderBookCheck2_x()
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
    
    agLngShiiresakiCd = cfTryCLng(Trim(Session("wk_ComCd")), 0)
    
    Set xParameterList = New ParameterList
    
	xSql = ""	
	xSql = xSql & " SELECT OBﾒﾝﾃ区分 "
	xSql = xSql & " FROM M_企業仕入先 "
	xSql = xSql & " WHERE 企業CD = ?"
	xSql = xSql & " AND 仕入先CD = ?"
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)		    '企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(agLngShiiresakiCd, 8, 0)		'仕入先CD…Numeric(4, 0)		
	
	'SQL実行
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xCnt, xTable, "afOrderBookCheck2(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	    apintDefault_ErrCd = P_CON_MEISAI_RESULT_ERROR
	    Exit Function
	Case SQL_DATA_NONE	    
        xIntOB_Siire = 0	
	Case Else
		'SQL_SUCCESS
		xIntOB_Siire = CInt(xTable(0,0))
	End Select
	
	Set xParameterList = Nothing
	afOrderBookCheck2_x = true
End Function
%>

<%
Function afFromSearch()
'************************************************************************
'*	関数名		: Function afFromSearch()
'*	機能概要	: 複写元取得SQL
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 13.09.11 新規作成 by 原田
'************************************************************************
	Dim xSql
	Dim xParameterList
    
    Dim xTable
    Dim xColumn1
    Dim xColumn2
    Dim xMaster1
    Dim xMaster2
    
    afFromSearch = false
	Set xParameterList = New ParameterList
	
	'■「業態」選択時                                   
	If apintUnit_From = P_CON_UNIT_GYOTAI Then
        xTable       = "M_業態ｵｰﾀﾞﾌﾞｯｸ"
        xColumn1     = "業態CD"
        xColumn2     = "業態名称"
        xMaster1     = "M_業態発注分類"
        xMaster2     = "M_業態"
    '■「店舗」選択時
    Else 
        xTable       = "M_ｵｰﾀﾞﾌﾞｯｸ"
        xColumn1     = "店舗CD"
        xColumn2     = "店舗名称"
        xMaster1     = "M_発注分類"
        xMaster2     = "M_店舗"
    End If
    
    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql &       xMaster2 & "." & xColumn1
    xSql = xSql & "," & xMaster2 & "." & xColumn2
    xSql = xSql & "," & xMaster1 & ".発注分類CD"
    xSql = xSql & "," & xMaster1 & ".発注分類名称"
    xSql = xSql & "," & xMaster1 & ".使用開始日"
    xSql = xSql & "," & xMaster1 & ".使用終了日"
    xSql = xSql & "," & xMaster1 & ".使用区分"
    xSql = xSql & ", ISNULL( COUNT(" & xTable & "." & xColumn1 & "),0) as 登録件数"
    
    xSql = xSql & " FROM "
    xSql = xSql &       xMaster1
    xSql = xSql & " LEFT JOIN " & xTable
    xSql = xSql & " ON  " & xMaster1 & ".企業CD = " & xTable & ".企業CD"
    xSql = xSql & " AND " & xMaster1 & "." & xColumn1 & " = " & xTable & "." & xColumn1
    xSql = xSql & " AND " & xMaster1 & ".発注分類CD = " & xTable & ".発注分類CD"
    xSql = xSql & " INNER JOIN " & xMaster2
    xSql = xSql & " ON  " & xMaster1 & ".企業CD = " & xMaster2 & ".企業CD"
    xSql = xSql & " AND " & xMaster1 & "." & xColumn1 & " = " & xMaster2 & "." & xColumn1
    
    xSql = xSql & " WHERE "
    xSql = xSql &           xMaster1 & ".企業CD = ?"   
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)              '企業CD…Numeric(8, 0)
    xSql = xSql & " AND " & xMaster1 & "." & xColumn1 & " = ?"
    Call xParameterList.AddNumeric(apintGyotaiTenpoCd_From, 4, 0)   '業態CD,店舗CD…Numeric(4, 0)
    xSql = xSql & " AND " & xMaster1 & ".発注分類CD = ?"
    Call xParameterList.AddNumeric(apintHacchuCd_From, 4, 0)        '発注分類CD…Numeric(4, 0)	
    
    'ログインユーザが「仕入先」の場合
    If apstrComType = CON_SIIRE Then
        '承認分
        xSql = xSql & " AND ( "
        xSql = xSql & "     EXISTS( "
        xSql = xSql & "         SELECT * "
        xSql = xSql & "         FROM   M_企業食材 "
        xSql = xSql & "          LEFT JOIN M_業者企業食材 "
        xSql = xSql & "                ON  M_企業食材.企業CD = M_業者企業食材.企業CD "
        xSql = xSql & "                AND M_企業食材.企業食材CD = M_業者企業食材.企業食材CD "
        xSql = xSql & "                AND CASE WHEN ISNULL(M_企業食材.新仕入先開始日, '9999/99/99') > ? "
            Call xParameterList.AddVarchar(cfSetDatetime(),19)	        'システム日付…Varchar(19)            
        xSql = xSql & "                     THEN 旧食材ID "
        xSql = xSql & "                     ELSE 新食材ID "
        xSql = xSql & "                    END = M_業者企業食材.食材ID "
        xSql = xSql & "         WHERE M_企業食材.企業CD = " & xTable & ".企業CD "
        xSql = xSql & "           AND M_企業食材.企業食材CD = " & xTable & ".食材CD "
        xSql = xSql & "           AND M_業者企業食材.業者CD = ? "
             Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	'ログイン企業CD:Numeric(8, 0)
        xSql = xSql & "     ) "        
        
        '未承認分
        xSql = xSql & " OR "
        xSql = xSql & "     EXISTS( "
        xSql = xSql & "         SELECT * "
        xSql = xSql & "         FROM  M_業者企業食材 "
        xSql = xSql & "         WHERE M_業者企業食材.企業CD = " & xTable & ".企業CD"
        xSql = xSql & "           AND M_業者企業食材.企業食材CD = " & xTable & ".食材CD"
        xSql = xSql & "           AND M_業者企業食材.業者CD = ? "
            Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	'ログイン企業CD:Numeric(8, 0)
        xSql = xSql & "           AND ISNULL(M_業者企業食材.企業反映日付, '') = '' "
        xSql = xSql & "     ) "
        xSql = xSql & " ) "         
    End If
        
    xSql = xSql & " GROUP BY "
    xSql = xSql &       xMaster2 & "." & xColumn1
    xSql = xSql & "," & xMaster2 & "." & xColumn2
    xSql = xSql & "," & xMaster1 & ".発注分類CD"
    xSql = xSql & "," & xMaster1 & ".発注分類名称"
    xSql = xSql & "," & xMaster1 & ".使用開始日"
    xSql = xSql & "," & xMaster1 & ".使用終了日"
    xSql = xSql & "," & xMaster1 & ".使用区分"
    
    'SQL実行
    apResult_From = cfMkArraySearchData_Param(xSql, xParameterList, agFromCount, agFromTbl, "afFromSearch(copy_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)

	Select Case apResult_From
	Case SQL_NG
		apintDefault_ErrCd = P_CON_MEISAI_RESULT_ERROR
		exit function
	Case SQL_DATA_NONE
		apintDefault_ErrCd = P_CON_MEISAI_RESULT_DATA_NONE
		exit function
	Case SQL_SUCCESS
		apintDefault_ErrCd = P_CON_MEISAI_RESULT_SUCCESS
	End Select

	Set xParameterList = Nothing
    afFromSearch = true
End Function
%>

<%
Function afToSearch()
'************************************************************************
'*	関数名		: Function afToSearch()
'*	機能概要	: 複写先取得SQL
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 13.09.11 新規作成 by 原田
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xstrArrCd
    Dim xIdx
    
    Dim xTable
    Dim xColumn1
    Dim xColumn2
    Dim xMaster1
    Dim xMaster2
    
    afToSearch = false
	Set xParameterList = New ParameterList
	
	'■「業態」選択時                                   
	If apintUnit_To   = P_CON_UNIT_GYOTAI Then
        xTable       = "M_業態ｵｰﾀﾞﾌﾞｯｸ"
        xColumn1     = "業態CD"
        xColumn2     = "業態名称"
        xMaster1     = "M_業態発注分類"
        xMaster2     = "M_業態"
    '■「店舗」選択時
    Else 
        xTable       = "M_ｵｰﾀﾞﾌﾞｯｸ"
        xColumn1     = "店舗CD"
        xColumn2     = "店舗名称"
        xMaster1     = "M_発注分類"
        xMaster2     = "M_店舗"
    End If
    
    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql &       xMaster2 & "." & xColumn1
    xSql = xSql & "," & xMaster2 & "." & xColumn2
    xSql = xSql & "," & xMaster1 & ".発注分類CD"
    xSql = xSql & "," & xMaster1 & ".発注分類名称"
    xSql = xSql & "," & xMaster1 & ".使用開始日"
    xSql = xSql & "," & xMaster1 & ".使用終了日"
    xSql = xSql & ", ISNULL( COUNT(" & xTable & "." & xColumn1 & "),0) as 登録件数"
    
    xSql = xSql & " FROM "
    xSql = xSql &   xMaster1
    xSql = xSql & " LEFT JOIN " & xTable
    xSql = xSql & " ON  " & xMaster1 & ".企業CD = " & xTable & ".企業CD"
    xSql = xSql & " AND " & xMaster1 & "." & xColumn1 & " = " & xTable & "." & xColumn1
    xSql = xSql & " AND " & xMaster1 & ".発注分類CD = " & xTable & ".発注分類CD"
    xSql = xSql & " INNER JOIN " & xMaster2
    xSql = xSql & " ON  " & xMaster1 & ".企業CD = " & xMaster2 & ".企業CD"
    xSql = xSql & " AND " & xMaster1 & "." & xColumn1 & " = " & xMaster2 & "." & xColumn1
    
    xSql = xSql & " WHERE "
    xSql = xSql &   xMaster1 & ".企業CD = ?"
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)          '企業CD…Numeric(8, 0)
    
    '使用区分の絞り込み
    If Not apintGyomuNm = "選択無し" Then
        If apblnGyomuOr = "true" Then
            xSql = xSql & " AND ( " & xMaster1 & ".使用区分 = 0 "
            apSwitch = true
        End If
        If apblnGyomuHacchu = "true" Then
            If apSwitch = false Then
                xSql = xSql & " AND ( "
                apSwitch = true
            Else
                xSql = xSql & " OR "
            End If
            xSql = xSql & xMaster1 & ".使用区分 = 1 "
        End If    
        If apblnGyomuZaiko = "true" Then
            If apSwitch = false Then
                xSql = xSql & " AND ( "
                apSwitch = true
            Else
                xSql = xSql & " OR "
            End If           
            xSql = xSql & xMaster1 & ".使用区分 = 2 "
        End If
        xSql = xSql & " ) "
    End If
    
    '発注分類コードの指定範囲
	Select Case apintHacchuRange
	    Case P_CON_HACCHURANGE_VALUE
	        If apintHacchuCdFrom_To <> "" Then
                xSql = xSql & " AND " & xMaster1 & ".発注分類CD = ?" 
                Call xParameterList.AddNumeric(apintHacchuCdFrom_To, 4, 0)         '発注分類CD…Numeric(4, 0)	
            End If
	    
	    Case P_CON_HACCHURANGE_MULTI
	        If apintHacchuCdFrom_To <> "" Then
	            xstrArrCd = Split(apintHacchuCdFrom_To, ",")
	            For xIdx = 0 To UBound(xstrArrCd)
	                If xIdx = 0 Then
	                    xSql = xSql & " AND ( " & xMaster1 & ".発注分類CD = " & xstrArrCd(xIdx)
	                Else
	                    xSql = xSql & " OR " & xMaster1 & ".発注分類CD = " & xstrArrCd(xIdx)
	                End If
			    Next
			    xSql = xSql + ")"
	        End If
	        
	    Case P_CON_HACCHURANGE_FRONTMATCH
	        If apintHacchuCdFrom_To <> "" Then
                xSql = xSql & " AND " & xMaster1 & ".発注分類CD Like ?"      
                Call xParameterList.AddVarchar(apintHacchuCdFrom_To & "%",5)	'発注分類CD…Varchar(5, 0)
                '※ここだけ文字型として扱う
            End If
	        
	    Case P_CON_HACCHURANGE_FANGE
	        If apintHacchuCdFrom_To <> "" Then
	            xSql = xSql & " AND " & xMaster1 & ".発注分類CD >= ?"
	            Call xParameterList.AddNumeric(apintHacchuCdFrom_To, 4, 0)      '発注分類CD…Numeric(4, 0)
	        End If
	        
	        If apintHacchuCdTo_To <> "" Then
                xSql = xSql & " AND " & xMaster1 & ".発注分類CD <= ?"
                Call xParameterList.AddNumeric(apintHacchuCdTo_To, 4, 0)        '発注分類CD…Numeric(4, 0)
            End If            
	End Select
	
	If apintHacchuNm_To<>"" Then
		xSql = xSql & " AND " & xMaster1 & ".発注分類名称 Like ?"
		Call xParameterList.AddVarchar("%" & apintHacchuNm_To & "%",52)	        '発注分類名称…Varchar(52)
	End If

    '使用期間指定
    '--使用終了"非"選択時
    If apblnUse_Fin <> "true" Then
        xSql = xSql & " AND " & xMaster1 & ".使用終了日 >= ?"
        Call xParameterList.AddVarchar(LEFT(apstrRecordDate,10),10)   '基準日…Varchar(10)
    End If
    
    '--使用中"非"選択時
    If apblnUse_Now <> "true" Then
        xSql = xSql & " AND ("
        xSql = xSql & xMaster1 & ".使用終了日 < ?"
        Call xParameterList.AddVarchar(LEFT(apstrRecordDate,10),10)   '基準日…Varchar(10)
        xSql = xSql & "     OR " & xMaster1 & ".使用開始日 > ? )"
        Call xParameterList.AddVarchar(LEFT(apstrRecordDate,10),10)   '基準日…Varchar(10)
    End If
    
    '--使用開始前"非"選択時
    If apblnUse_Before <> "true" Then
        xSql = xSql & " AND " & xMaster1 & ".使用開始日 <= ?"
        Call xParameterList.AddVarchar(LEFT(apstrRecordDate,10),10)   '基準日…Varchar(10)
    End If

    'ログインユーザが「仕入先」の場合
    If apstrComType = CON_SIIRE Then
        IF CINT(xIntOB_Siire) <> 1 Then
        '承認分
        xSql = xSql & " AND NOT EXISTS( "
        xSql = xSql & "     SELECT * "
        xSql = xSql & "     FROM  M_発注分類制御_仕入先 "
        xSql = xSql & "     WHERE M_発注分類制御_仕入先.企業CD = " & xMaster1 & ".企業CD"
        
        '■「業態」選択時                                   
	    If apintUnit_To   = P_CON_UNIT_GYOTAI Then
            xSql = xSql & "   AND  M_発注分類制御_仕入先.Key区分 = 0 "
        '■「店舗」選択時                                   
        Else
            xSql = xSql & "   AND  M_発注分類制御_仕入先.Key区分 = 1 "
        End If
        
        xSql = xSql & "       AND  M_発注分類制御_仕入先.KeyCD = " & xMaster1 & "." & xColumn1
        xSql = xSql & "       AND  M_発注分類制御_仕入先.発注分類CD = " & xMaster1 & ".発注分類CD "
                
        xSql = xSql & "       AND  (M_発注分類制御_仕入先.OB制御区分 <> 0 AND M_発注分類制御_仕入先.OB制御区分 <> 1) "
                
        xSql = xSql & " ) "               
        End If
    End If
    
    xSql = xSql & " GROUP BY "
    xSql = xSql &       xMaster2 & "." & xColumn1
    xSql = xSql & "," & xMaster2 & "." & xColumn2
    xSql = xSql & "," & xMaster1 & ".発注分類CD"
    xSql = xSql & "," & xMaster1 & ".発注分類名称"
    xSql = xSql & "," & xMaster1 & ".使用開始日"
    xSql = xSql & "," & xMaster1 & ".使用終了日"
    
    'SQL実行
    apResult_To = cfMkArraySearchData_Param(xSql, xParameterList, agToCount, agToTbl, "afToSearch(copy_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)

	Select Case apResult_To
	Case SQL_NG
		apintDefault_ErrCd = P_CON_MEISAI_RESULT_ERROR
		exit function
	Case SQL_DATA_NONE
		apintDefault_ErrCd = P_CON_MEISAI_RESULT_DATA_NONE
		exit function
	Case SQL_SUCCESS
		apintDefault_ErrCd = P_CON_MEISAI_RESULT_SUCCESS
	End Select

	Set xParameterList = Nothing
    afToSearch = true
End Function
%>