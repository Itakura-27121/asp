<%@ language="VBScript" %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tsr070/const.asp"-->
<!--#INCLUDE FILE="../tsr070/meisai_vbs.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<% 'VBScript標準関数ファイル（任意追加機能） %>
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.7.15 新規作成 by末永
'************************************************************************
	    
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------------
	' POSTされた値を取得
	'--------------------------------------------------------
	Set apRequestDataMap = New RequestDataMap
	apstrSessionId	            = Session.SessionID                                 'セッションID
	apstrLogName				= apRequestDataMap.GetStr("strLogName")
	apstrSourceId				= apRequestDataMap.GetStr("strSourceId")
    apintFcMode                 = apRequestDataMap.GetInt("idSelect_Common_Mode",0)
    apintChikuIndex             = apRequestDataMap.GetInt("hidintChikuIndex",0)
    apintBumonIndex             = apRequestDataMap.GetInt("hidintBumonIndex",0)
    If apstrSourceId = "" Then
	    apintKikan                  = apRequestDataMap.GetInt("rdoKikan",0)	
	    apstrShiteiDateFrom		    = apRequestDataMap.GetStr("dateShiteiDateFrom")
	    apstrShiteiDateTo			= apRequestDataMap.GetStr("dateShiteiDateTo")
	    apintShukeiTani             = apRequestDataMap.GetInt("rdoShukei",0)            '集計分類
	    apintShutsuryokuTani        = apRequestDataMap.GetInt("rdoShutsuryoku",0)       '出力単位
	    apintMeisai                 = apRequestDataMap.GetInt("rdoMeisai",0)
	    apintChiku                  = apRequestDataMap.GetInt("rdoChiku",0)
	    apintGoukei                 = apRequestDataMap.GetInt("rdoGoukei",0)
	    apintKamoku                 = apRequestDataMap.GetInt("rdoKamoku",0)
	    apstrSelKigyoCd             = Replace(CStr(Request("idKigyoSelector")), " ", "")'選択企業
	    apstrSelTenpoCd             = Replace(CStr(Request("idTenpoSelector")), " ", "")'選択店舗
	    apstrSelectChikuCd          = apRequestDataMap.GetStr("intSearchChikuCd")       '選択地区(検索条件)
	    apstrSelectTenpoCd          = apRequestDataMap.GetStr("intSearchTenpoCd")       '選択店舗(検索条件)
	    apstrSelectBumonCd          = apRequestDataMap.GetStr("intSearchBumonCd")       '選択部門(検索条件)
	    apstrSysDateTime            = apRequestDataMap.GetStrNullToDefault("strSysDate", cfSetDatetime())   '作成日時    
	ElseIf apstrSourceId <> "" Then
	    apintKikan                  = apRequestDataMap.GetInt("hidintKikan",0)
    	apstrShiteiDateFrom		    = apRequestDataMap.GetStr("hidstrDateFrom")
    	apstrShiteiDateTo			= apRequestDataMap.GetStr("hidstrDateTo")
	    apintShukeiTani             = apRequestDataMap.GetInt("hidintShukeiTani",0)
	    apintMeisai                 = apRequestDataMap.GetInt("hidintMeisai",0)
	    apintChiku                  = apRequestDataMap.GetInt("hidintChiku",0)
	    apintGoukei                 = apRequestDataMap.GetInt("hidintGoukei",0)
	    apintKamoku                 = apRequestDataMap.GetInt("hidintKamoku",0)
	    apstrSelectChikuCd		    = apRequestDataMap.GetStr("hidselMeisaiChiku")
        apstrSelectTenpoCd			= apRequestDataMap.GetStr("hidselMeisaiTenpo")
        apstrSelectBumonCd			= apRequestDataMap.GetStr("hidselMeisaiBumon")
	    apstrSysDateTime            = apRequestDataMap.GetStr("strSysDate")
	    apintPrevOrNext             = apRequestDataMap.GetInt("hidintPrevOrNext",0)
	    apstrSelKigyoCd             = apRequestDataMap.GetInt("hidKigyoCd",0)
	End If
	apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
	
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' 操作監視履歴(検索開始)
	'--------------------------------------------------
	If PG_KANSHI = "ON" Then
		Call cfSrchWriteLog(False, apstrSysDateTime)
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asMain_MeisaiSearch()
	
	'--------------------------------------------------
	' 操作監視履歴(検索終了)
	'--------------------------------------------------
	If PG_KANSHI="ON" Then
		Call cfSrchWriteEndLog(False, apstrSysDateTime)
	End If

	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	If apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
	    If apstrSourceId = "" Then
    	    Call asCreateHtml_Kensaku()
	    	Call asCreateHtml_MeisaiSearch()
	    ElseIf apstrSourceId = "selChiku_Meisai" Then
            If apintMeisai = P_CON_MEISAI_TENPO Or apintMeisai = P_CON_MEISAI_TENPOANDBUMON Then
			    Call asCreateHtml_DivTenpo()
			ElseIf apintMeisai = P_CON_MEISAI_BUMON Then
				Call asCreateHtml_DivBumon()
			Else
				Call asCreateHtml_MeisaiSearch()     
			End If
		ElseIf apstrSourceId = "selTenpo_Meisai" Then
			If apintMeisai = P_CON_MEISAI_TENPOANDBUMON Then
				Call asCreateHtml_DivBumon()
	        Else
	            Call asCreateHtml_MeisaiSearch()
	        End If
	    ElseIf apstrSourceId = "selBumon_Meisai" Then
	        Call asCreateHtml_MeisaiSearch()
	    ElseIf apstrSourceId = "divPageButtons" Then
			Call asCreateHtml_DivPageButtons()        
	    End If
	Else
		Response.Clear()
		Call asCreateHtml_MeisaiSearch_Error()
	End If
	Set apRequestDataMap = Nothing
	
Sub asMain_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asMain_MeisaiSearch()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.7.15 新規作成 by末永
'************************************************************************
	

	'--------------------------------------------------------
	' 画面の内容をワークテーブルに反映(初回)
	'--------------------------------------------------------    
	If apstrSourceId = "" Then
	    '--------------------------------------------------------
	    ' 仕入日日次実績ファイルのデータチェック
	    '--------------------------------------------------------
	    If Not afIsExsistData() Then
            apintResultCode = G_CON_RESULT_CODE_NO_DATA
		    Exit Sub
        End If
		'--------------------------------------------------------
		' ワークテーブル内のデータ事前削除
		'--------------------------------------------------------
		If Not afDeleteWork_MeisaiSearch() Then
			Exit Sub
		End If
		'--------------------------------------------------------
		' ワークテーブルに実績データ登録
		'--------------------------------------------------------
		If Not afCreateWkData() Then
			Exit Sub
		End If
		
        '-------------------------------------
	    ' 比率、構成比を計算して更新
	    '-------------------------------------
	    If Not afUpdData() Then
		    Exit Sub
        End If
	End If
	
	'--------------------------------------------------------
	' 各セレクトボックスに表示させるデータを取得
	'--------------------------------------------------------	
    If Not (afGetChikuData()) Then
        apintResultCode = G_CON_RESULT_CODE_NO_DATA
        Exit Sub
    End If

    If apintMeisai = P_CON_MEISAI_TENPO Or apintMeisai = P_CON_MEISAI_TENPOANDBUMON Or apintMeisai = P_CON_MEISAI_BUMON Then
        If Not (afGetTenpoData()) Then
            Exit Sub
        End If
    End If
    
    If apintMeisai = P_CON_MEISAI_BUMON Or apintMeisai = P_CON_MEISAI_TENPOANDBUMON Then
        If Not (afGetBumonData()) Then
            Exit Sub
        End If
    End If

	'--------------------------------------------------------
	' 明細表示用データを取得
	'--------------------------------------------------------
	If Not afGetWorkDataList() Then
		Exit Sub
	End If
	If apstrSourceId = "" And aplngDataCount = 0 Then
		apintResultCode = G_CON_RESULT_CODE_NO_DATA
	End If
		
End Sub


Function afDeleteWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afDeleteWork_MeisaiSearch
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.7.15 新規作成 by末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afDeleteWork_MeisaiSearch = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "DELETE FROM SVS_分類別仕入実績 "
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrSysDateTime, 19)	'作成日時, varchar(19)
	
	'DELETE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteWork_MeisaiSearch(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afDeleteWork_MeisaiSearch = True
	
End Function


Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.7.15 新規作成 by末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTemp
	Dim xTempCnt
	Dim xTempTbl()
	Dim xIdx
	
	afGetWorkDataList = False
	
	Set xParameterList = New ParameterList
	'SQL文(件数取得)
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " COUNT(*) AS 件数"
	xSql = xSql & " FROM SVS_分類別仕入実績 WITH(NOLOCK)"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrSysDateTime, 19)	'作成日時, varchar(19)
	If apintChiku = P_CON_CHIKU_OFF And apintGoukei = P_CON_SUM_OFF Then
	    xSql = xSql & " AND 部門CD <> 0"
	End If

	Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp, "afGetWorkDataList(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG, SQL_DATA_NONE
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
		aplngDataCount = CLng(xTemp)
	End Select
	xParameterList.Clear()

	'SQL文(表示用リスト取得)
	xSql = ""
	xSql = xSql & "SELECT"
    xSql = xSql & " SVS_分類別仕入実績.科目CD"			    '0
    xSql = xSql & ",科目名"			    '1
    xSql = xSql & ",大分類名1"          '2
    xSql = xSql & ",大分類名2"
    xSql = xSql & ",大分類名3"
    xSql = xSql & ",大分類名4"
    xSql = xSql & ",大分類名5"
    xSql = xSql & ",大分類名6"
    xSql = xSql & ",大分類名7"
    xSql = xSql & ",大分類名8"          '9
    xSql = xSql & ",比率1"              '10
    xSql = xSql & ",仕入額1"            '11
    xSql = xSql & ",比率2"
    xSql = xSql & ",仕入額2"
    xSql = xSql & ",比率3"				
    xSql = xSql & ",仕入額3"
    xSql = xSql & ",比率4"
    xSql = xSql & ",仕入額4"
    xSql = xSql & ",比率5"
    xSql = xSql & ",仕入額5"
    xSql = xSql & ",比率6"
    xSql = xSql & ",仕入額6"
    xSql = xSql & ",比率7"
    xSql = xSql & ",仕入額7"
    xSql = xSql & ",比率8"
    xSql = xSql & ",仕入額8"
    xSql = xSql & ",行番号"             '26
	xSql = xSql & " FROM SVS_分類別仕入実績 WITH(NOLOCK)"
	xSql = xSql & " LEFT JOIN("
	xSql = xSql &   " SELECT"
	xSql = xSql &   " ROW_NUMBER() OVER(ORDER BY 企業CD,地区CD,店舗CD,部門CD,科目CD) AS 行番号"
    xSql = xSql &   " ,企業CD"
    xSql = xSql &   " ,地区CD"
    xSql = xSql &   " ,店舗CD"
    xSql = xSql &   " ,部門CD"
    xSql = xSql &   " ,科目CD"
    xSql = xSql &   " FROM SVS_分類別仕入実績 WITH(NOLOCK)"
	xSql = xSql &   " WHERE SESSIONID = ?"
	xSql = xSql &   " AND 作成日時 = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrSysDateTime, 19)	'作成日時, varchar(19)
	xSql = xSql &   " )WK_仕入実績"
	xSql = xSql &   " ON WK_仕入実績.企業CD = SVS_分類別仕入実績.企業CD"
	xSql = xSql &   " AND WK_仕入実績.地区CD = SVS_分類別仕入実績.地区CD "
	xSql = xSql &   " AND WK_仕入実績.店舗CD = SVS_分類別仕入実績.店舗CD"
	xSql = xSql &   " AND WK_仕入実績.部門CD = SVS_分類別仕入実績.部門CD"
	xSql = xSql &   " AND WK_仕入実績.科目CD = SVS_分類別仕入実績.科目CD"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrSysDateTime, 19)	'作成日時, varchar(19)
    If apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER Then
        xSql = xSql & " AND SVS_分類別仕入実績.企業CD = ?"
        Call xParameterList.AddNumeric(apstrSelKigyoCd, 8, 0)	'企業CD, numeric(8,0)
    End If	
    If apintChiku = P_CON_SORT_CHIKU Then
        xSql = xSql & " AND SVS_分類別仕入実績.地区CD = ?"
        Call xParameterList.AddNumeric(apstrSelectChikuCd, 5, 0)	'地区CD, numeric(5,0)
    End If
    If apintMeisai = P_CON_MEISAI_TENPO Or apintMeisai = P_CON_MEISAI_TENPOANDBUMON Or apintMeisai = P_CON_MEISAI_BUMON Then
        xSql = xSql & " AND SVS_分類別仕入実績.店舗CD = ?"
        Call xParameterList.AddNumeric(apstrSelectTenpoCd, 5, 0)	'店舗CD, numeric(5,0)
    End If
    If apintMeisai = P_CON_MEISAI_BUMON Or apintMeisai = P_CON_MEISAI_TENPOANDBUMON Then
        xSql = xSql & " AND SVS_分類別仕入実績.部門CD = ?"
        Call xParameterList.AddNumeric(apstrSelectBumonCd, 5, 0)	'部門CD, numeric(5,0)
    End If

	Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "afGetWorkDataList(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		Erase aparrRecordTbl
	Case Else
		'SQL_SUCCESS
	End Select
	Set xParameterList = Nothing
	
	afGetWorkDataList = True
	
End Function




Function afGetChikuData()
'************************************************************************
'*  関数名　　: Function afGetHaisouData() 
'*  機能概要　: 明細の地区(業態)セレクトボックス内容を取得する
'*  戻り値    : True:成功 False:失敗
'*  引数　　　: 
'*  備考　　　:
'*  更新履歴　: Rev 14.7.15 新規作成 by 末永
'************************************************************************
    Dim xSql
    Dim xintCnt
    Dim xResult
    Dim xParameterList

	afGetChikuData = False
	
	'SQL作成
	Set xParameterList = New ParameterList
	
	xSql = "SELECT DISTINCT 地区CD, 地区名, 企業CD"
	xSql = xSql & " FROM SVS_分類別仕入実績 WITH(NOLOCK) "
	xSql = xSql & " WHERE SESSIONID = ? "
    Call xParameterList.AddVarchar(apstrSessionID, 20)
	xSql = xSql & "   AND 作成日時 = ? "
    Call xParameterList.AddVarchar(apstrSysDateTime, 19)
	xSql = xSql & " ORDER BY 企業CD, 地区CD"
    
	xResult = cfMkArraySearchData_Param(xSql, xParameterList, xintCnt, apstrSelChikuData, "afGetChikuData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)    
	
	Set xParameterList = Nothing
	
	If xResult = SQL_SUCCESS Then
	    apintChikuCnt = xintCnt - 1
	    
	    If cstr(apstrSelectChikuCd) = "" Then
			'初回起動時の場合、検索対象の地区CDを設定
			apstrSelectChikuCd = Right("00000" & apstrSelChikuData(0,0), 5)	    	
		End If
        apstrSelKigyoCd  = Right("00000000" & apstrSelChikuData(2,apintChikuIndex), 8)
	    afGetChikuData = True
	End If

End Function

Function afGetTenpoData()
'************************************************************************
'*  関数名　　: Function afGetTenpoData() 
'*  機能概要　: 明細の店舗セレクトボックス内容を取得する
'*  戻り値    : True:成功 False:失敗
'*  引数　　　: 
'*  備考　　　:
'*  更新履歴　: Rev 14.7.15 新規作成 by 末永
'************************************************************************
    Dim xSql
    Dim xintCnt
    Dim xResult
    Dim xParameterList

	afGetTenpoData = False

	'SQL作成
	Set xParameterList = New ParameterList
	
	xSql = "SELECT 店舗CD, 店舗名  "
	xSql = xSql & " FROM SVS_分類別仕入実績 WITH(NOLOCK) "
	xSql = xSql & " WHERE SESSIONID = ? "
	Call xParameterList.AddVarchar(apstrSessionID, 20)
	xSql = xSql & "   AND 作成日時 = ? "
	Call xParameterList.AddVarchar(apstrSysDateTime, 19)
	If apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER Then
    	xSql = xSql & "   AND 企業CD = ? "
	    Call xParameterList.AddNumeric(apstrSelKigyoCd,8,0)	'企業CD…Numeric(8,0)
	End If
	xSql = xSql & "   AND 地区CD = ? "
	Call xParameterList.AddNumeric(apstrSelectChikuCd,5,0)	'地区CD…Numeric(5,0)
	
	xSql = xSql & " GROUP BY 店舗CD, 店舗名 "
	xSql = xSql & " ORDER BY"
	xSql = xSql & " 店舗CD"

	xResult = cfMkArraySearchData_Param(xSql, xParameterList, xintCnt, apstrSelTenpoData, "afGetTenpoData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	
	Set xParameterList = Nothing
	
	If (xResult = SQL_SUCCESS) Then

		apintTenpoCnt = xintCnt -1

		If cstr(apstrSelectTenpoCd) = "" Or apstrSourceId = "selChiku_Meisai" Then
			'初回起動時の場合、検索対象の店舗CDを設定
			If apintPrevOrNext <> P_CON_PREV_DATA Then
    			apstrSelectTenpoCd =  Right("00000" & apstrSelTenpoData(0,0), 5)
			Else
    		    apstrSelectTenpoCd =  Right("00000" & apstrSelTenpoData(0,UBound(apstrSelTenpoData, 2)), 5)
	        End If
		End If
        
		afGetTenpoData = True
    
	End If	


End Function


Function afGetBumonData()
'************************************************************************
'*  関数名　　: Function afGetTenpoData() 
'*  機能概要　: 明細の部門セレクトボックス内容を取得する
'*  戻り値    : True:成功 False:失敗
'*  引数　　　: 
'*  備考　　　:
'*  更新履歴　: Rev 14.7.15 新規作成 by 末永
'************************************************************************
    Dim xSql
    Dim xintCnt
    Dim xResult
    Dim xParameterList

	afGetBumonData = False

	'SQL作成
	Set xParameterList = New ParameterList
	
	xSql = "SELECT DISTINCT 部門CD, 部門名, 店舗CD, 企業CD "
	xSql = xSql & " FROM SVS_分類別仕入実績 WITH(NOLOCK) "
	xSql = xSql & " WHERE SESSIONID = ? "
    Call xParameterList.AddVarchar(apstrSessionID, 20)
	xSql = xSql & "   AND 作成日時 = ? "
    Call xParameterList.AddVarchar(apstrSysDateTime, 19)
	If apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER Then
    	xSql = xSql & "   AND 企業CD = ? "
	    Call xParameterList.AddNumeric(apstrSelKigyoCd,8,0)	'企業CD…Numeric(8,0)
	End If    
    xSql = xSql & "   AND 地区CD = ? "
    Call xParameterList.AddNumeric(apstrSelectChikuCd,5,0)	'地区CD…Numeric(5,0)
    If apintMeisai <> P_CON_MEISAI_BUMON Then
        xSql = xSql & "   AND 店舗CD = ? "
        Call xParameterList.AddNumeric(apstrSelectTenpoCd,5,0)	'店舗CD…Numeric(5,0)
	End If
	xSql = xSql & "   AND 部門CD <> 0 "
    If apstrSelectChikuCd <> "99999" And apstrSelectTenpoCd <> "99999" Then
    	xSql = xSql & "   AND NOT (店舗CD <> 99999 AND 部門CD = 99999) "
	End If
	xSql = xSql & " ORDER BY "
	xSql = xSql & " 企業CD, 店舗CD, 部門CD "
	xResult = cfMkArraySearchData_Param(xSql, xParameterList, xintCnt, apstrSelBumonData, "afGetBumonData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	
	Set xParameterList = Nothing
	
	If (xResult = SQL_SUCCESS) Then
		apintBumonCnt = xintCnt -1

		If cstr(apstrSelectBumonCd) = "" Or apstrSourceId = "selTenpo_Meisai" Then
			'初回起動時の場合、検索対象の部門CDを設定
			If apintPrevOrNext <> P_CON_PREV_DATA Then
    			apstrSelectBumonCd =  Right("00000" & apstrSelBumonData(0,0), 5)
            Else
    		    apstrSelectBumonCd =  Right("00000" & apstrSelBumonData(0,UBound(apstrSelBumonData, 2)), 5)
	        End If
		End If
		'店舗セレクトボックスがない場合、店舗CDも同時に取得
	    If apintMeisai = P_CON_MEISAI_BUMON And apstrSelBumonData(2,0) <> "99999" Then
		    apstrSelectTenpoCd =  Right("00000" & apstrSelBumonData(2,apintBumonIndex), 5)    
        End If
        
		afGetBumonData = True
    ElseIf xResult = SQL_DATA_NONE Then
		apintBumonCnt = xintCnt -1
		apstrSelectBumonCd = "00000"
		afGetBumonData = True
	End If	

End Function

Sub asCreateHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索条件HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.7.15 新規作成 by末永
'************************************************************************


	Dim xIdx
    Dim xVal
	
Response.Clear()
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"


'--------------------------------------------------
' 検索条件入出力部
'--------------------------------------------------

%>
<form name="frmMeisai">
<div id="divPageButtons">
    <%Call asCreateHtml_DivPageButtons() %>
</div>
<div id="divKensakuStatus" class="divKensakuFrame" style="height: auto; width: 750px;
    padding: 10px;">
    <table width="100%" style="line-height: 20px;">
        <colgroup>
            <col width="5px" />
            <col width="5px" />
        </colgroup>
        <tr>
            <td class="cell_left">
                仕入日
            </td>
            <td class="cell_left">
                ：
            </td>
            <td class="cell_left" style="width: 250px;">
                <%= Left(cfFormatDateTime_NenGatsuHi_HH_MM(apstrShiteiDateFrom),11) %>
            <%If apintKikan = P_CON_KIKAN_RANGE Then %>
                    ～<%= Left(cfFormatDateTime_NenGatsuHi_HH_MM(apstrShiteiDateTo),11) %>
                </td>
            <%Else %>
                </td>
            <%End If %>
                <td class="cell_left">
                    集計単位
                </td>
                <td class="cell_left">
                    ：
                </td>
            <%If apintShukeiTani = P_CON_SHUKEI_DAIBUNRUI Then %>
                <td class="cell_left" style="width: 250px;">
                    大分類
                </td>
            <%Else %>
                <td class="cell_left" style="width: 250px;">
                    集計分類
                </td>
            <%End If %>
        </tr>
        <tr>
            <%If apintShutsuryokuTani = P_CON_SORT_CHIKU Then %>
                <td class="cell_left">
                    地区
                </td>
                <td class="cell_left">
                    ：
                </td>
            <%Else %>
                <td class="cell_left">
                    業態
                </td>
                <td class="cell_left">
                    ：
                </td>
            <%End If %>
            <td>
                <div id="divChiku_Select">
                    <%If apintChikuCnt = 0 Then %>
                        &nbsp;&nbsp;<%=apstrSelChikuData(1, 0)%>
                        <input type="hidden" id="selChiku_Meisai" name="selChiku_Meisai" value="<%=Right("00000" & apstrSelChikuData(0,0), 5)%>">
                    <%Else %>
                        &nbsp;
                        <select id="selChiku_Meisai" name="selChiku_Meisai" onchange="asSelectChange(this.id,this.value)"  style="width:250px;">
                            <%	For xIdx = 0 To apintChikuCnt
                                xVal = Right("00000" & apstrSelChikuData(0,xIdx), 5)
                                If apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER Then
                                    If cstr(xVal) = cstr(apstrSelectChikuCd) And Right("00000000" & apstrSelChikuData(2,xIdx), 8) = apstrSelKigyoCd Then  %>
                                        <option value="<%=xVal%>" selected>
                                            <%=apstrSelChikuData(1, xIdx)%>
                                        </option>
                                    <%	else %>
                                        <option value="<%=xVal%>">
                                            <%=apstrSelChikuData(1, xIdx)%>
                                        </option>
                                    <%End if %>
                                <%Else %>
                                    <%If cstr(xVal) = cstr(apstrSelectChikuCd) Then  %>
                                        <option value="<%=xVal%>" selected>
                                            <%=apstrSelChikuData(1, xIdx)%>
                                        </option>
                                    <%	else %>
                                        <option value="<%=xVal%>">
                                            <%=apstrSelChikuData(1, xIdx)%>
                                        </option>
                                    <%End if %>                                
                                <%End If %>
                            <%  Next %>
                        </select>
                    <%End If %>
                </div>
            </td>
            <td class="cell_left">
                明細単位
            </td>
            <td class="cell_left">
                ：
            </td>
            <%If apintMeisai = P_CON_MEISAI_TENPO Then %>
            <td class="cell_left">
                店舗
            </td>
            <%ElseIf apintMeisai = P_CON_MEISAI_BUMON Then %>
            <td class="cell_left">
                部門
            </td>
            <%ElseIf apintMeisai = P_CON_MEISAI_TENPOANDBUMON Then %>
            <td class="cell_left">
                店舗/部門
            </td>
            <%Else %>
            <td class="cell_left">
                無
            </td>
            <%End If %>
        </tr>
        <tr>
            <%If apintShutsuryokuTani = P_CON_SORT_CHIKU Then %>
            <td class="cell_left">
                地区計
            </td>
            <td class="cell_left">
                ：
            </td>
            <%Else %>
            <td class="cell_left">
                業態計
            </td>
            <td class="cell_left">
                ：
            </td>
            <%End If %>
            <%If apintChiku = P_CON_CHIKU_ON Then %>
            <td class="cell_left">
                有
            </td>
            <%Else %>
            <td class="cell_left">
                無
            </td>
            <%End If %>
            <td class="cell_left">
                総合計
            </td>
            <td class="cell_left">
                ：
            </td>
            <%If apintGoukei = P_CON_SUM_ON Then %>
            <td class="cell_left">
                有
            </td>
            <%Else %>
            <td class="cell_left">
                無
            </td>
            <%End If %>
        </tr>
        <tr>
            <td class="cell_left">
                科目集計
            </td>
            <td class="cell_left">
                ：
            </td>
            <%If apintKamoku = P_CON_KAMOKUANDRATE_ON Then %>
                <td class="cell_left">
                    有(科目構成比)
                </td>
            <%ElseIf apintKamoku = P_CON_KAMOKU_ON Then %>
                <td class="cell_left">
                    有
                </td>
            <%Else %>
                <td class="cell_left">
                    無
                </td>
            <%End If %>
            <%If apintMeisai = P_CON_MEISAI_TENPO Or apintMeisai = P_CON_MEISAI_TENPOANDBUMON Then %>
                <td class="cell_left">
                    店舗名
                </td>
                <td class="cell_left">
                    ：
                </td>
                <td>
                    <div id="divTenpo_Select">
                        <% Call asCreateHtml_DivTenpo() %>
                    </div>
                </td>
            <%Else %>
                <input type="hidden" id="selTenpo_Meisai" />
            <%End If %>
            <%If apintMeisai = P_CON_MEISAI_BUMON Or apintMeisai = P_CON_MEISAI_TENPOANDBUMON Then %>
                <%If apintMeisai = P_CON_MEISAI_TENPOANDBUMON Then %>
                    </tr>
                    <tr>
                <%End If %>
                <td class="cell_left">
                    部門名
                </td>
                <td class="cell_left">
                    ：
                </td>
                <td>
                    <div id="divBumon_Select">
                        <%Call asCreateHtml_DivBumon() %>
                    </div>
                </td>
            <%Else %>
                <input type="hidden" id="selBumon_Meisai" />
            <%End If %>
        </tr>
    </table>
</div>
<div id="divDataPreview">
    <br>
    <table>
        <tr>
            <td width="90px">
                <img src="<% = G_CON_IMG_BTN_ALLDATA_PDF %>" id="imgAllDataPreview" class="img_button"
                    alt="全データ出力" title="全データ出力" onclick="asReDisplay_MeisaiSearch(this);" />
            </td>
            <td width="90px">
                &nbsp;
                <img src="<% = G_CON_IMG_BTN_SELECTDATA_PDF %>" id="imgSelectDataPreview" class="img_button"
                    alt="選択データ出力" title="選択データ出力" onclick="asReDisplay_MeisaiSearch(this);" />
            </td>
        </tr>
    </table>
</div>

<input type="hidden" name="hidselMeisaiChiku" id="hidselMeisaiChiku" />
<input type="hidden" name="hidselMeisaiTenpo" id="hidselMeisaiTenpo" />
<input type="hidden" name="hidselMeisaiBumon" id="hidselMeisaiBumon" />
<input type="hidden" id="hidintKikan" value="<%=apintKikan %>" />
<input type="hidden" id="hidstrDateFrom" value="<%=apstrShiteiDateFrom %>" />
<input type="hidden" id="hidstrDateTo" value="<%=apstrShiteiDateTo %>" />
<input type="hidden" id="hidintShukeiTani" value="<%=apintShukeiTani %>" />
<input type="hidden" id="hidintChiku" value="<%=apintChiku %>" />
<input type="hidden" id="hidintMeisai" value="<%=apintMeisai %>" />
<input type="hidden" id="hidintGoukei" value="<%=apintGoukei %>" />
<input type="hidden" id="hidintKamoku" value="<%=apintKamoku %>" />
<input type="hidden" id="hidintShutsuryoku" value="<%=apintShutsuryokuTani %>" />
<input type="hidden" id="hidKigyoCd" value="<%=apstrSelKigyoCd %>" />
<input type="hidden" name="hidintChikuIndex" id="hidintChikuIndex"/>
<input type="hidden" name="hidintBumonIndex" id="hidintBumonIndex"/>
<input type="hidden" id="hidintPrevOrNext"/>

</form>
<%
End Sub

Sub asCreateHtml_DivPageButtons()

	Dim xVisibleBtnPrev		'前ページボタン表示スタイル
	Dim xVisibleBtnNext		'次ページボタン表示スタイル
	

	xVisibleBtnPrev = "hidden"
	xVisibleBtnNext = "hidden"
	If CLng(aparrRecordTbl(26,0)) > 1 Then
		xVisibleBtnPrev = "visible"
	End If
	
	If CLng(aparrRecordTbl(26,0)) + aplngRecordCnt -1 < aplngDataCount Then
		xVisibleBtnNext = "visible"
	End If
%>
    <br>
    <table>
        <tr>
            <td width="90px">
                <img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA %>" id="imgMeisai_PrevSearch" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;"
                    alt="前のデータ" title="前のデータ" onclick="asReDisplay_MeisaiSearch(this);" />
            </td>
            <td width="90px">
                &nbsp;
                <img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA %>" id="imgMeisai_NextSearch" class="img_button" style="visibility:<% = xVisibleBtnNext %>;"
                    alt="次のデータ" title="次のデータ" onclick="asReDisplay_MeisaiSearch(this);" />
            </td>
        </tr>
    </table>

<% End Sub


Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.7.15 新規作成 by末永
'************************************************************************

	Dim xIdx

%>
<div id="divResult_MeisaiSearch">
    <table class="tbl_radius tbl_shadow tbl_border">
        <br>
        <%
	Call asCreateHtml_MeisaiSearch_TableHeader()
	If aplngRecordCnt > 0 Then
		For xIdx = 0 To aplngRecordCnt - 1
			Call asCreateHtml_MeisaiSearch_TableField(xIdx)
		Next
	End If
        %>
    </table>
</div>
<input type="hidden" id="hidMeisaiSearchResult" value="0" />
<input type="hidden" id="lngRecordCnt" value="<% = aplngRecordCnt %>" />
<input type="hidden" id="strSourceId" />
<input type="hidden" id="strSysDate" value="<%=apstrSysDateTime %>" />
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.7.15 新規作成 by末永
'************************************************************************
%>
<table class="tbl_radius tbl_shadow tbl_border" style="width: 1200px;" name="table_Header">
    <colgroup>
        <col width="1200px">
        <%'分類名%>
    </colgroup>
    <tr>
        <td class="cell_header cell_left" nowrap colspan="4">
            分類名
        </td>
    </tr>
</table>
<table style="width: 1200px;">
    <colgroup>
        <col width="100px">
        <%'比率%>
        <col width="1100px">
        <%'仕入額%>
    </colgroup>
    <tr>
        <td class="cell_header cell_left" nowrap colspan="1" style="border-style: none;">
            比率
        </td>
        <td class="cell_header cell_left" nowrap colspan="1" style="border-style: none;">
            仕入額
        </td>
    </tr>
</table>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 14.7.15 新規作成 by末永
'************************************************************************
	Const IDX_KAMOKU_CODE			    = 0
	Const IDX_KAMOKU_NAME			    = 1
	Const IDX_DAIBUNRUI_NAME 			= 2
	Const IDX_HIRITSU			        = 10
	Const IDX_SHIIREGAKU			    = 11
	Dim xCnt
	Dim xKubun

    xCnt = 0

%>
<table class="tbl_radius tbl_shadow tbl_border" style="width: 1200px;" name="table_SubHeader">
    <colgroup>
        <col width="150px">
        <%'科目CD%>
        <col width="1050px">
        <%'科目名%>
    </colgroup>
    <%If apintKamoku <> P_CON_KAMOKU_OFF Then %>
    <tr>
        <td class="cell_field2 cell_left" nowrap style="border-style: none;">
            <div class="left">
                科目名 :
            </div>
            <div class="right">
                <% = cfHtmlEncode(aparrRecordTbl(IDX_KAMOKU_CODE, vIdx)) %></div>
        </td>
        <td class="cell_field2 cell_left" nowrap style="border-style: none;">
            <div class="left">
                <% = aparrRecordTbl(IDX_KAMOKU_NAME, vIdx) %></div>
        </td>
    </tr>
    <%End If %>
</table>
<table class="tbl_radius tbl_shadow tbl_border" style="width: 1200px;">
    <colgroup>
        <%For xCnt = 0 To 7 %>
        <col width="150px">
        <%'大分類名%>
        <%Next%>
    </colgroup>
    <tr>
        <%xCnt = 0  %>
        <%For xCnt = 0 To 7 %>
        <td class="cell_field cell_left" nowrap>
            <% = aparrRecordTbl(IDX_DAIBUNRUI_NAME + xCnt, vIdx) %>
        </td>
        <%Next%>
    </tr>
</table>
<table class="tbl_radius tbl_shadow tbl_border" style="width: 1200px;">
    <colgroup>
        <%For xCnt = 0 To 7 %>
        <col width="150px">
        <%'大分類名%>
        <%Next%>
    </colgroup>
    <tr>
        <%For xCnt = 0 To 7 %>
        <td class="cell_field cell_left" nowrap>
            <%If aparrRecordTbl(IDX_DAIBUNRUI_NAME + xCnt, vIdx) <> "" Then %>
            <div class="left">
                <% = aparrRecordTbl(IDX_HIRITSU + xCnt * 2, vIdx) %>%</div>
            <div class="right">
                <% = cfIIF(aparrRecordTbl(IDX_SHIIREGAKU + xCnt * 2, vIdx) = "0",0, FormatNumber(aparrRecordTbl(IDX_SHIIREGAKU + xCnt * 2, vIdx),0,0,-1))%></div>
            <%End If %>
        </td>
        <%Next%>
    </tr>
</table>
<%
End Sub

Sub asCreateHtml_DivTenpo()
'************************************************************************
'*  関数名      : Sub asCreateHtml_DivTenpo()
'*  機能概要    : 検索処理結果の店舗セレクトボックスHTMLを出力する
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 14.7.15 新規作成 by末永
'************************************************************************

    Dim xIdx
    Dim xVal
    
%>
<%If apintTenpoCnt = 0 then %>
    <%If apstrSelTenpoData(0, 0) <> "99999" Then %>
        &nbsp;&nbsp;<%=apstrSelTenpoData(1, 0)%>
    <%End If %>
    <input type="hidden" id="selTenpo_Meisai" name="selTenpo_Meisai" value="<%=Right("00000" & apstrSelTenpoData(0,0), 5)%>">
<%Else %>
    &nbsp;
    <select id="selTenpo_Meisai" name="selTenpo_Meisai" onchange="asSelectChange(this.id,this.value)" style="width:250px;">
        <%	For xIdx = 0 To apintTenpoCnt
            xVal = Right("00000" & apstrSelTenpoData(0,xIdx), 5)
            if cstr(xVal) = cstr(apstrSelectTenpoCd) then  %>
                <option value="<%=xVal%>" selected>
                    <%=apstrSelTenpoData(1, xIdx)%>
                </option>
        <%	else %>
                <option value="<%=xVal%>">
                    <%=apstrSelTenpoData(1, xIdx)%>
                </option>
        <%  end if %>
        <%  Next %>
    </select>
<%End If %>
<%
End Sub

Sub asCreateHtml_DivBumon()
'************************************************************************
'*  関数名      : Sub asCreateHtml_DivBumon()
'*  機能概要    : 検索処理結果の部門セレクトボックスHTMLを出力する
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 14.7.15 新規作成 by末永
'************************************************************************
    Dim xIdx
    Dim xVal
%>
<%If apintBumonCnt = -1 Then %>
    <input type="hidden" id="selBumon_Meisai" name="selBumon_Meisai">
<%ElseIf apintBumonCnt = 0 then %>
    <%If apstrSelBumonData(0, 0) <> "99999" Then%>
        &nbsp;&nbsp;<%=apstrSelBumonData(1, 0)%>
    <%End If %>
    <input type="hidden" id="selBumon_Meisai" name="selBumon_Meisai" value="<%=Right("00000" & apstrSelBumonData(0,0), 5)%>">
<%Else %>
    &nbsp;
    <select id="selBumon_Meisai" name="selBumon_Meisai" onchange="asSelectChange(this.id,this.value)" style="width:250px;">
        <%	For xIdx = 0 To apintBumonCnt
                xVal = Right("00000" & apstrSelBumonData(0,xIdx), 5)
                if cstr(xVal) = cstr(apstrSelectBumonCd) then  %>
                    <option value="<%=xVal%>" selected>
                        <%=apstrSelBumonData(1, xIdx)%>
                    </option>
            <%	else %>
                    <option value="<%=xVal%>">
                        <%=apstrSelBumonData(1, xIdx)%>
                    </option>
            <%  end if %>
        <%  Next %>
    </select>
<%End If %>
<%

End Sub

Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.7.15 新規作成 by末永
'************************************************************************
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% = apintResultCode %>" />
<%	
End Sub
%>
