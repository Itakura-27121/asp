<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/maintenance_vbs.asp"-->   <%'モニターログ出力用'%>
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tafa60/default_Common.asp"-->
<!--#INCLUDE FILE="../tafa60/default_Control.asp"-->

<%
'************************************************************************
'*  ファイル名  : downloadExecute_ajax.asp
'*  機能概要    : ダウンロード実行処理
'*  備考        : koumokuSelect_regist_ajax.asp のロジックを多数流用
'*  更新履歴	: Rev 16.8.18  新規作成 by 藤本
'*              : Rev 17.2.3   No.16_071 売上データダウンロード検索条件制御 by 江崎
'*              : Rev 18.7.25  No.18_034 売上データダウンロード項目追加の件②(s-853) by 松尾み
'*              : Rev 21.1.19  No.223 売上モジュールにおける仕入価格表示の改修（s-1097） by 鈴木
'************************************************************************
Dim apintKoumokuSelectCnt       '全出力項目リスト件数
Dim apstrShoriId                '処理ID
Dim apRequestDataMap
Dim apintPatternCd
Dim apstrDLFileName
Dim apstrLogName
Dim apstrProgramId
Dim apblnIsExists_TaishoTenpo   '検索条件より抽出した対象店舗が1件以上あるかどうかのﾌﾗｸﾞ

Dim aplngKigyoCode
Dim apstrTenpoCodeCsv
Dim apstrGyotaiCodeCsv
Dim apstrChikuCodeCsv
Dim apstrBunsekiGroupCodeCsv

Dim aplngMenuChusyutsuJoken
Dim apstrMenuGroupCodeCsv
Dim apstrMenuBumonCodeCsv
Dim apstrMenuBunrui1CodeCsv
Dim apstrMenuBunrui2CodeCsv
Dim aplngTaishoKikanShiteiMethod
Dim aplngTaishoKikanShiteiRange
Dim apstrTaishoKikanFrom
Dim apstrTaishoKikanTo
Dim aplngInputCodeShiteiMethod
Dim apstrInputCodeFrom
Dim apstrInputCodeTo
Dim apstrInputCode
Dim apstrMenuName

Dim apstrKigyoName
Dim apstrGyotaiNameList
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Response.Status = "error"
   	    Err.Raise 9999, , "Session Timeout"
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    agstrLogName             = apRequestDataMap.GetStr("strLogName")
    apstrProgramId           = apRequestDataMap.GetStr("strProgramId")
    apintFcMode              = apRequestDataMap.GetLng("idSelect_Common_Mode", 0)
    apstrSessionId           = Session.SessionID
    apstrCreateDate          = cfSetDateTime()
    apstrServerName          = cfGetServerName()
    apintPatternCd           = apRequestDataMap.GetLng("selDLPattern", 0)
    apintKoumokuSelectCnt    = apRequestDataMap.GetLng("hidKoumokuSelectCnt", 0)
    apstrDLFileName          = cfNullToDefault(apRequestDataMap.GetStr("txtDLFileName"),apRequestDataMap.GetStr("hidDLFileName_" & apintPatternCd))
    Select Case apintFcMode
    Case G_CON_FC_MODE_NORMAL
        aplngKigyoCode        = apstrLogonKigyoCd
    Case G_CON_FC_MODE_SEE
        aplngKigyoCode        = apRequestDataMap.GetLng("idKigyoSelector",0)
    Case G_CON_FC_MODE_SER
        aplngKigyoCode        = apRequestDataMap.GetLng("idKigyoSelector",0)
    Case G_CON_FC_MODE_SVR
        aplngKigyoCode        = 0
    End Select
    If Not apblnIsTenpo Then
        apstrTenpoCodeCsv        = apRequestDataMap.GetStr("idTenpoSelector")
    Else
        apstrTenpoCodeCsv        = apstrLogonTenpoCd
    End If
    apstrGyotaiCodeCsv       = apRequestDataMap.GetStr("idGyotaiSelector")
    apstrChikuCodeCsv        = apRequestDataMap.GetStr("idChikuSelector")
    apstrBunsekiGroupCodeCsv = apRequestDataMap.GetStr("idBunsekiSelector")
    apstrMenuGroupCodeCsv    = apRequestDataMap.GetStr("idMenuGroupSelector")
    apstrMenuBumonCodeCsv    = apRequestDataMap.GetStr("idMenuBumonSelector")

    aplngMenuChusyutsuJoken  = apRequestDataMap.GetLng("MenuChusyutsuKubun", P_CON_MENU_CHUSYUTSU_JOKEN_NASHI)
    apstrMenuBunrui1CodeCsv  = apRequestDataMap.GetStr("idMenuBunrui1Selector")
    apstrMenuBunrui2CodeCsv  = apRequestDataMap.GetStr("idMenuBunrui2Selector")
    
    aplngTaishoKikanShiteiMethod = apRequestDataMap.GetLng("rdoDateJyoken", P_CON_DATEKIKAN_DATEKUBUN_DATE)
    aplngTaishoKikanShiteiRange  = apRequestDataMap.GetLng("rdoDateKikan", P_CON_DATEKIKAN_TANJITSU)

    aplngInputCodeShiteiMethod = apRequestDataMap.GetLng("rdoMenu",G_CON_SHITEI_METHOD_VALUE)
    apstrInputCodeFrom         = apRequestDataMap.GetStr("txtMenuCode_From")
    apstrInputCodeTo           = apRequestDataMap.GetStr("txtMenuCode_To")
    apstrInputCode             = apRequestDataMap.GetStr("txtMenuCode")
    apstrMenuName              = apRequestDataMap.GetStr("txtName")

    apstrKigyoName           = apRequestDataMap.GetStr("idKigyoSelectorName")
    apstrGyotaiNameList      = apRequestDataMap.GetStr("idGyotaiSelectorName")
    apstrLogName = agstrLogName
    apstrMessage = ""
    apblnIsExists_TaishoTenpo = True
    If agblnDebugMode Then
        Call csWriteDebugLog("(downloadExecute_ajax.asp)", "apstrCreateDate=" & apstrCreateDate)
        Call csWriteDebugLog("(downloadExecute_ajax.asp)", "apintPatternCd=" & apintPatternCd)
        Call csWriteDebugLog("(downloadExecute_ajax.asp)", "apintKoumokuSelectCnt=" & apintKoumokuSelectCnt)
    End If
    
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then        
    
        'メイン処理呼び出し
        Call asAjaxMain()
        
        'DB接続解除
        Call cfCloseDatabase
        
    Else
        'DB接続エラー
        apstrMessage = MSG_ERR001
    End If
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    Response.Write "{""strMessage"" : """ & apstrMessage & """"
    Response.Write ",""strShoriId"" : """ & apstrShoriId & """"
    Response.Write "}"
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴	: Rev 16.8.18  新規作成 by 藤本
'************************************************************************
    Dim xIsFirst
    Dim xIdx    

    
    '--------------------------------------------------
    ' 対象期間From / to のセット
    '--------------------------------------------------
    If Not afGetTaishoKikanFromAndTo(aplngTaishoKikanShiteiMethod,aplngTaishoKikanShiteiRange,apstrTaishoKikanFrom,apstrTaishoKikanTo) Then
        apstrMessage = MSG_ERR001
        Exit Sub
    End If
    
    '--------------------------------------------------
    ' 検索条件等をワークテーブルに登録
    '--------------------------------------------------
    If Not afInsertWorkPatternSearchData() Then
        apstrMessage = MSG_ERR001
        Exit Sub
    End If
    
    '--------------------------------------------------
    ' [L_ダウンロードログF]・[L_ダウンロード検索条件F]へ登録
    '--------------------------------------------------
    If Not afInsertLogTable(apstrShoriId) Then
        apstrMessage = MSG_ERR001
        Exit Sub
    End If
    
    
    '--------------------------------------------------
    ' バッチ処理EXEを実行(対象店舗存在時のみ)
    '--------------------------------------------------
    If apblnIsExists_TaishoTenpo Then
        If Not afExecuteBatch(apstrShoriId) Then
            apstrMessage = MSG_ERR001
            Exit Sub
        End If
    End If
    
End Sub

Function afInsertWorkPatternSearchData()
'************************************************************************
'*  関数名      : Function afInsertWorkPatternSearchData
'*  機能概要    : 入力された検索条件のワークテーブル登録処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴	: Rev 16.8.18  新規作成 by 藤本
'*              : Rev 17.2.3   No.16_071 売上データダウンロード検索条件制御 by 江崎
'*              :              ﾒﾆｭｰ抽出条件が表示されていない場合にﾒﾆｭｰCD、ﾒﾆｭｰ名称が引き継がれてしまう不具合修正
'*              : Rev 21.1.19  項目『本部項目DL可ﾌﾗｸﾞ』への値セット追加 by 鈴木
'************************************************************************
    Dim xParameterList
    Dim xResultCode
    Dim xRcdCount
    Dim xIdx
    Dim xSelChiku
	Dim xTemp
	Dim xKigyoCdTbl()
	Dim xShokuzaiDaiBunruiTbl()
	Dim xShokuzaiChuBunruiTbl()
	Dim xShokuzaiDaiBunruiList
	Dim xShokuzaiChuBunruiList
	    	
	afInsertWorkPatternSearchData = False

	'ワークテーブル事前削除(検索条件)
	If Not(afDeleteSearchConfig) Then
		Exit Function
	End If

    'ﾒﾆｭｰ条件の表示がない場合は以下の項目を空で登録(ﾒﾆｭｰCDFrom、ﾒﾆｭｰCDTo、ﾒﾆｭｰCD名称)
    If aplngMenuChusyutsuJoken = P_CON_MENU_CHUSYUTSU_JOKEN_NASHI Then
        apstrInputCodeFrom = ""
        apstrInputCodeTo = ""
        apstrMenuName = ""
    End If

	'WS_仕入実績DL_検索条件登録処理
	Set xParameterList = New ParameterList
	xStr = ""
    xStr = xStr & "INSERT INTO [WA_売上ﾃﾞｰﾀDL抽出条件] ( "
    xStr = xStr & "  SESSIONID "
    xStr = xStr & "  , [作成日時] "
    xStr = xStr & "  , [サーバー名] "
    xStr = xStr & "  , [企業CD] "
    xStr = xStr & "  , [店舗CD] "
    xStr = xStr & "  , [DLﾊﾟﾀｰﾝCD] "
    xStr = xStr & "  , [DLﾌｧｲﾙ名] "
    xStr = xStr & "  , [圧縮形式] "
    xStr = xStr & "  , [対象期間From] "
    xStr = xStr & "  , [対象期間To] "
    xStr = xStr & "  , [ﾒﾆｭｰCD指定] "
    xStr = xStr & "  , [ﾒﾆｭｰCDFrom] "
    xStr = xStr & "  , [ﾒﾆｭｰCDTo] "
    xStr = xStr & "  , [ﾒﾆｭｰ名] "
    xStr = xStr & "  , [ファイル出力先フォルダパス] "
    xStr = xStr & "  , [本部項目DL可ﾌﾗｸﾞ] "
    xStr = xStr & ") "
    xStr = xStr & "VALUES ( "
    xStr = xStr & " ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)			'<<SESSIONID, varchar(20),>"
    xStr = xStr & ",?"
    Call xParameterList.AddVarchar(apstrCreateDate, 19)				'<作成日時, varchar(19),>"
    xStr = xStr & ",?"
    Call xParameterList.AddVarchar(cfGetServerName(), 20)			'<サーバー名, varchar(20),>"
    xStr = xStr & ",?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)	'<ログイン企業CD, numeric(8,0),>"
    xStr = xStr & ",?"
    Call xParameterList.AddNumeric(aplngLogonTenpoCd, 8, 0)	'<ログイン店舗CD, numeric(8,0),>"
    xStr = xStr & ",?"
    Call xParameterList.AddNumeric(cfNullToDefault(Request("selDownLoadPattern"),Request("selDLPattern")), 5, 0)		'<ﾊﾟﾀｰﾝCD, numeric(5,0),>"
    xStr = xStr & ",?"
    Call xParameterList.AddVarchar(apstrDLFileName, 50)				
    xStr = xStr & ",?"
    Call xParameterList.AddNumeric(cfNullToZero(Request("rdoArchiveType")), 1, 0)									'<圧縮形式, numeric(1,0),>"
    xStr = xStr & ",?"
    Call xParameterList.AddVarchar(cfNullToDefault(apstrTaishoKikanFrom,""), 10)								'<対象期間From, varchar(10),>"
    xStr = xStr & ",?"
    Call xParameterList.AddVarchar(cfNullToDefault(apstrTaishoKikanTo,cfNullToDefault(apstrTaishoKikanFrom,"")), 10)	'<対象期間To, varchar(10),>"
    xStr = xStr & ",?"
    Call xParameterList.AddNumeric(aplngInputCodeShiteiMethod, 1,0)	            '<ﾒﾆｭｰCD指定, numeric(1,0)>"
    xStr = xStr & ",?"
    Call xParameterList.AddVarchar(apstrInputCodeFrom, 20)	        '<ﾒﾆｭｰCDFrom, varchar(20)>"
    xStr = xStr & ",?"
    Call xParameterList.AddVarchar(apstrInputCodeTo, 20)	        '<ﾒﾆｭｰCDTo  , varchar(20)>"
    xStr = xStr & ",?"
    Call xParameterList.AddVarchar(apstrMenuName, 50)	                '<ﾒﾆｭｰCD名称 , varchar(50)>"
    xStr = xStr & ",?"
    Call xParameterList.AddVarchar(Server.MapPath(G_CON_ALIAS_FILE_BACKUP) & "\tafa60\ASP", 100)						'<ファイル出力先フォルダパス, varchar(100),>"
    xStr = xStr & ",?"
    If (apintFcMode = SYS_PORTAL_ID_LOGIN_KBN_SEE) Or (apstrLogonComType = CON_TENPO) Then
        Call xParameterList.AddNumeric(0, 1, 0)
    Else
        Call xParameterList.AddNumeric(1, 1, 0)
    End If
    xStr = xStr & ") "
    
    'INSERT実行
    xResultCode = cfExecuteSql_CPT(xStr, xParameterList, xRcdCount, "afInsertWorkPatternSearchData(downloadExecute_ajax.asp)", apstrLogName, apblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
        Else
        End If
		apstrMessage = MSG_ERR001
	    Set xParameterList = Nothing
	    Exit Function
    End Select


    Set xParameterList = Nothing  

	'WA_売上ﾃﾞｰﾀDL選択店舗 登録処理
	If Not(afInsertWorkTenpoSelect()) Then
		Exit Function
	End If 			

    'ﾒﾆｭｰ条件の表示があった場合にのみ以下を登録
    If aplngMenuChusyutsuJoken = P_CON_MENU_CHUSYUTSU_JOKEN_ARI And apblnIsExists_TaishoTenpo Then

	    'WA_売上ﾃﾞｰﾀDL選択ﾒﾆｭｰｸﾞﾙｰﾌﾟ 登録処理
	    If Not(afInsertWorkMenuGroupSelect()) Then
		    Exit Function
	    End If

	    'WA_売上ﾃﾞｰﾀDL選択ﾒﾆｭｰ部門 登録処理
	    If Not(afInsertWorkMenuBumonSelect()) Then
		    Exit Function
	    End If
	
	    'WA_売上ﾃﾞｰﾀDL選択ﾒﾆｭｰ分類1 登録処理
	    If Not(afInsertWorkMenuBunruiSelect(1,apstrMenuBunrui1CodeCsv)) Then
		    Exit Function
	    End If

	    'WA_売上ﾃﾞｰﾀDL選択ﾒﾆｭｰ分類1 登録処理
	    If Not(afInsertWorkMenuBunruiSelect(2,apstrMenuBunrui2CodeCsv)) Then
		    Exit Function
	    End If

	    If aplngInputCodeShiteiMethod = G_CON_SHITEI_METHOD_MULTIPLE Then
		    'WA_売上ﾃﾞｰﾀDL入力ﾒﾆｭｰCD 登録処理
		    If Not(afInsertWorkMenuCdInput()) Then
			    Exit Function
		    End If
	    End If
    
    End If

	afInsertWorkPatternSearchData = True
	
End Function


Function afDeleteSearchConfig()
'************************************************************************
'*	関数名			: Function afDeletePatternInfoWorkData
'*	機能概要		: パターン検索条件ワークテーブル事前削除
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴	    : Rev 16.8.18  新規作成 by 藤本
'************************************************************************
	Dim xParameterList
    Dim xResultCode
	Dim xRcdCount
	Dim xIdx
	afDeleteSearchConfig = False

	Set xParameterList = New ParameterList    	
    xStr =" DELETE FROM WA_売上ﾃﾞｰﾀDL抽出条件 WHERE SESSIONID = ? AND 作成日時 = ? AND サーバー名 = ?"
 	Call xParameterList.AddVarchar(Session.SessionID,20)	'SESSIONID
	Call xParameterList.AddVarchar(apstrCreateDate,19)		'作成日時
	Call xParameterList.AddVarchar(cfGetServerName(),20)	'サーバー名  
	'DELETE実行
	xResultCode = cfExecuteSql_CPT(xStr, xParameterList, xRcdCount, "afDeletePatternInfoData(downloadExecute_ajax.asp)", apstrLogName, apblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
        Else
        End If
		apstrMessage = MSG_ERR001
		Set xParameterList = Nothing
		Exit Function
    End Select

	
    xStr =" DELETE FROM WA_売上ﾃﾞｰﾀDL選択店舗 WHERE SESSIONID = ? AND 作成日時 = ? AND サーバー名 = ?" 
    
	'DELETE実行
    xResultCode = cfExecuteSql_CPT(xStr, xParameterList, xRcdCount, "afDeletePatternInfoData(downloadExecute_ajax.asp)", apstrLogName, apblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
        Else
        End If
		apstrMessage = MSG_ERR001
		Set xParameterList = Nothing
		Exit Function
    End Select
    
    xStr =" DELETE FROM WA_売上ﾃﾞｰﾀDL選択ﾒﾆｭｰｸﾞﾙｰﾌﾟ WHERE SESSIONID = ? AND 作成日時 = ? AND サーバー名 = ?"

	'DELETE実行
    xResultCode = cfExecuteSql_CPT(xStr, xParameterList, xRcdCount, "afDeletePatternInfoData(downloadExecute_ajax.asp)", apstrLogName, apblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
        Else
        End If
    	apstrMessage = MSG_ERR001
		Set xParameterList = Nothing
		Exit Function
    End Select
    
    xStr =" DELETE FROM WA_売上ﾃﾞｰﾀDL選択ﾒﾆｭｰ部門 WHERE SESSIONID = ? AND 作成日時 = ? AND サーバー名 = ?"

	'DELETE実行
    xResultCode = cfExecuteSql_CPT(xStr, xParameterList, xRcdCount, "afDeletePatternInfoData(downloadExecute_ajax.asp)", apstrLogName, apblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
        Else
        End If
		apstrMessage = MSG_ERR001
		Set xParameterList = Nothing
		Exit Function
    End Select
    
    xStr =" DELETE FROM WA_売上ﾃﾞｰﾀDL選択ﾒﾆｭｰ分類 WHERE SESSIONID = ? AND 作成日時 = ? AND サーバー名 = ?"

	'DELETE実行
    xResultCode = cfExecuteSql_CPT(xStr, xParameterList, xRcdCount, "afDeletePatternInfoData(downloadExecute_ajax.asp)", apstrLogName, apblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
        Else
        End If
		apstrMessage = MSG_ERR001
		Set xParameterList = Nothing
		Exit Function
    End Select
    
    xStr =" DELETE FROM WA_売上ﾃﾞｰﾀDL入力ﾒﾆｭｰCD WHERE SESSIONID = ? AND 作成日時 = ? AND サーバー名 = ?"

	'DELETE実行
    xResultCode = cfExecuteSql_CPT(xStr, xParameterList, xRcdCount, "afDeletePatternInfoData(downloadExecute_ajax.asp)", apstrLogName, apblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
        Else
        End If
		apstrMessage = MSG_ERR001
		Set xParameterList = Nothing
		Exit Function
    End Select

	Set xParameterList = Nothing
	    
    afDeleteSearchConfig = True
    
End Function

Function afInsertWorkTenpoSelect()
'************************************************************************
'*	関数名			: Function afInsertWorkTenpoSelect
'*	機能概要		: WA_売上ﾃﾞｰﾀDL選択店舗ワークテーブル登録
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴	    : Rev 16.8.18  新規作成 by 藤本
'*                  : Rev 17.2.3   No.16_071 売上データダウンロード検索条件制御 by 江崎
'************************************************************************
	Dim xRcdCount
	Dim xParameterList
    Dim xResultCode
    Dim xValues
    Dim xIdx
	
	afInsertWorkTenpoSelect = False
		
	Set xParameterList = New ParameterList
	xStr = "INSERT INTO [WA_売上ﾃﾞｰﾀDL選択店舗]("
	xStr = xStr & " [SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[サーバー名]"
	xStr = xStr & ",[選択企業CD]"
	xStr = xStr & ",[選択店舗CD]"
	xStr = xStr & ") "
	If apblnIsTenpo Then
		xStr = xStr & "VALUES "
		xStr = xStr & "(?"
		Call xParameterList.AddVarchar(Session.SessionID,20)				'SESSIONID
		xStr = xStr & ",?"
		Call xParameterList.AddVarchar(apstrCreateDate,19)					'作成日時
		xStr = xStr & ",?"
		Call xParameterList.AddVarchar(cfGetServerName(),20)				'サーバー名
		xStr = xStr & ",?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)				'企業CD
		xStr = xStr & ",?"
		Call xParameterList.AddNumeric(apstrLogonTenpoCd,4,0)				'店舗CD
		xStr = xStr & ")"
	Else
		
		xStr = xStr & "SELECT"
		
		'SESSIONID
		xStr = xStr & " ? "
		Call xParameterList.AddVarchar(apstrSessionId, 20)
		
		'作成日時
		xStr = xStr & ",? " 
		Call xParameterList.AddVarchar(apstrCreateDate, 19)
		
		'サーバー名
		xStr = xStr & ",? " 
		Call xParameterList.AddVarchar(cfGetServerName(),20)
		
		xStr = xStr & "		, WK_対象店舗.企業CD"
		xStr = xStr & "     , WK_対象店舗.店舗CD"
		
	    xStr = xStr & "   FROM ( "
        xStr = xStr & afGetTaishoTenpoSubQuery(apintFcMode,apstrLogonKigyoCd,apstrLogonUserId,aplngKigyoCode _
                                               ,apstrTenpoCodeCsv,apstrGyotaiCodeCsv,apstrChikuCodeCsv,apstrBunsekiGroupCodeCsv,False,xParameterList)
	    xStr = xStr & "   ) WK_対象店舗 "

	End If

    'INSERT実行
    xResultCode = cfExecuteSql_CPT(xStr, xParameterList, xRcdCount, "afInsertWorkTenpoSelect(downloadExecute_ajax.asp)", apstrLogName, apblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
        Else
        End If
		apstrMessage = MSG_ERR001
	    Set xParameterList = Nothing
	    Exit Function
    End Select

    If xRcdCount = 0 Then
        apblnIsExists_TaishoTenpo = False
    End If

    Set xParameterList = Nothing  	
	
	afInsertWorkTenpoSelect = True

End Function

Function afInsertWorkMenuGroupSelect()
'************************************************************************
'*	関数名			: Function afInsertWorkMenuGroupSelect
'*	機能概要		: WA_売上ﾃﾞｰﾀDL選択ﾒﾆｭｰｸﾞﾙｰﾌﾟワークテーブル登録
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴	    : Rev 16.8.18  新規作成 by 藤本
'************************************************************************
	Dim xIdx
	Dim xRcdCount
	Dim xParameterList
    Dim xResultCode
	Dim xMenuGroupTbl
	afInsertWorkMenuGroupSelect = False
	
	xMenuGroupTbl = Split(apstrMenuGroupCodeCsv,",")
	If xMenuGroupTbl(0) = "0" Then
		afInsertWorkMenuGroupSelect = True
		Exit Function
	End If
	Set xParameterList = New ParameterList

	xStr = "INSERT INTO [WA_売上ﾃﾞｰﾀDL選択ﾒﾆｭｰｸﾞﾙｰﾌﾟ]("
	xStr = xStr & " [SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[サーバー名]"
	xStr = xStr & ",[選択企業CD]"
	xStr = xStr & ",[選択ﾒﾆｭｰｸﾞﾙｰﾌﾟCD]"
	xStr = xStr & ") SELECT DISTINCT "
	xStr = xStr & " ?"
	Call xParameterList.AddVarchar(Session.SessionID,20)				'SESSIONID
	xStr = xStr & ",?"
	Call xParameterList.AddVarchar(apstrCreateDate,19)					'作成日時	
	xStr = xStr & ",?"
	Call xParameterList.AddVarchar(cfGetServerName(),20)				'サーバー名	
	xStr = xStr & ",[M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ].[企業CD]"
	xStr = xStr & ",[M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ].[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD]"
	xStr = xStr & " FROM  [M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ] "

    xStr = xStr & " WHERE EXISTS ("
    xStr = xStr & "         SELECT * FROM ("
    xStr = xStr & cfGetSelectedTenpoSubQuery_Param(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId, 9, "" , aplngKigyoCode, apstrTenpoCodeCsv, xParameterList)
    xStr = xStr & "         ) WK_店舗 "
    xStr = xStr & "         WHERE WK_店舗.企業CD = [M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ].企業CD "	
    xStr = xStr & "   ) "
	xStr = xStr & "   AND ( "
    
	'ﾒﾆｭｰｸﾞﾙｰﾌﾟCD
	For xIdx = 0 To UBound(xMenuGroupTbl)
		If (xIdx <> 0) Then
			xStr = xStr & " OR "
		End If
	    xStr = xStr & "        ( [M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ].[企業CD] = ? AND [M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ].[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD] = ? ) "
        Call xParameterList.AddNumeric(CLng(Left(xMenuGroupTbl(xIdx),8)),8,0)	'ﾒﾆｭｰｸﾞﾙｰﾌﾟCD左8桁(企業CD)
        Call xParameterList.AddNumeric(CLng(Right(xMenuGroupTbl(xIdx),4)),4,0)	'ﾒﾆｭｰｸﾞﾙｰﾌﾟCD右4桁(ﾒﾆｭｰｸﾞﾙｰﾌﾟCD)
	Next
	xStr = xStr & "        ) "

	'INSERT実行
    xResultCode = cfExecuteSql_CPT(xStr, xParameterList, xRcdCount, "afInsertWorkMenuGroupSelect(downloadExecute_ajax.asp)", apstrLogName, apblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
        Else
        End If
		apstrMessage = MSG_ERR001		
		Set xParameterList = Nothing
		Exit Function
    End Select

	xParameterList.Clear()
	Set xParameterList = Nothing

	afInsertWorkMenuGroupSelect = True

End Function

Function afInsertWorkMenuBumonSelect()
'************************************************************************
'*	関数名			: Function afInsertWorkBumonSelect
'*	機能概要		: WA_売上ﾃﾞｰﾀDL選択ﾒﾆｭｰ部門ワークテーブル登録
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴	    : Rev 16.8.18  新規作成 by 藤本
'************************************************************************
	Dim xIdx
	Dim xRcdCount
	Dim xParameterList
    Dim xResultCode
	Dim xMenuBumonTbl
	afInsertWorkMenuBumonSelect = False
	
	xMenuBumonTbl = Split(apstrMenuBumonCodeCsv,",")
	If xMenuBumonTbl(0) = "0" Then
		afInsertWorkMenuBumonSelect = True
		Exit Function
	End If
	Set xParameterList = New ParameterList

	xStr = "INSERT INTO [WA_売上ﾃﾞｰﾀDL選択ﾒﾆｭｰ部門]("
	xStr = xStr & " [SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[サーバー名]"
	xStr = xStr & ",[選択企業CD]"
	xStr = xStr & ",[選択ﾒﾆｭｰ部門CD]"
	xStr = xStr & ") SELECT DISTINCT "
	xStr = xStr & " ?"
	Call xParameterList.AddVarchar(Session.SessionID,20)				'SESSIONID
	xStr = xStr & ",?"
	Call xParameterList.AddVarchar(apstrCreateDate,19)					'作成日時	
	xStr = xStr & ",?"
	Call xParameterList.AddVarchar(cfGetServerName(),20)				'サーバー名	
	xStr = xStr & ",ﾒﾆｭｰ部門.[企業CD] "
	xStr = xStr & ",ﾒﾆｭｰ部門.[ﾒﾆｭｰ部門CD] "
    xStr = xStr & " FROM ( "
    xStr = xStr & "    SELECT DISTINCT "
    xStr = xStr & "      企業CD "
    xStr = xStr & "     ,ﾒﾆｭｰ部門CD "
    xStr = xStr & "    FROM [M_ﾒﾆｭｰ部門] ﾒﾆｭｰ部門 WITH(NOLOCK) "
    xStr = xStr & afWhereSql_InsertWorkMenuBumonSelect(xMenuBumonTbl,xParameterList)
    xStr = xStr & "    UNION "
    xStr = xStr & "    SELECT DISTINCT "
    xStr = xStr & "      企業CD "
    xStr = xStr & "     ,ﾒﾆｭｰ部門CD "
    xStr = xStr & "    FROM [M_店舗ﾒﾆｭｰ部門] ﾒﾆｭｰ部門 WITH(NOLOCK) "
    xStr = xStr & afWhereSql_InsertWorkMenuBumonSelect(xMenuBumonTbl,xParameterList)
    xStr = xStr & "  ) ﾒﾆｭｰ部門 "

	'INSERT実行
    xResultCode = cfExecuteSql_CPT(xStr, xParameterList, xRcdCount, "afInsertWorkMenuBumonSelect(downloadExecute_ajax.asp)", apstrLogName, apblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
        Else
        End If
		apstrMessage = MSG_ERR001		
		Set xParameterList = Nothing
		Exit Function
    End Select

	xParameterList.Clear()

	Set xParameterList = Nothing

	afInsertWorkMenuBumonSelect = True

End Function

Function afWhereSql_InsertWorkMenuBumonSelect(ByVal vMenuBumonTbl,ByRef rParameterList)
'************************************************************************
'*	関数名			: Function afWhereSql_InsertWorkMenuBumonSelect
'*	機能概要		: WA_売上ﾃﾞｰﾀDL選択ﾒﾆｭｰ部門ワークテーブル登録時のwhere句の部分の生成
'*	引数			: vMenuBumonTbl: 選択されたﾒﾆｭｰ部門(IN)
'*	    			: rParameterList: パラメータ(IN/OUT)
'*	戻り値			: 返却するSQL文(WHERE句)
'*	備考			: UNION句でUNIONするデータをなるべく最小限に抑えるために
'*                  : 個々にWHERE句を付けるため当関数を作成
'*  更新履歴	    : Rev 16.8.18  新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xIdx

    afWhereSql_InsertWorkMenuBumonSelect = ""

    xSql = xSql & " WHERE EXISTS ("
    xSql = xSql & "         SELECT * FROM ("
    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId, 9, "" , aplngKigyoCode, apstrTenpoCodeCsv, rParameterList)
    xSql = xSql & "         ) WK_店舗 "
    xSql = xSql & "         WHERE WK_店舗.企業CD = ﾒﾆｭｰ部門.企業CD "	
    xSql = xSql & "   ) "	

	xSql = xSql & "   AND ( "
    
	'ﾒﾆｭｰ部門CD
	For xIdx = 0 To UBound(vMenuBumonTbl)
		If (xIdx <> 0) Then
			xSql = xSql & " OR "
		End If
	    xSql = xSql & "        ( ﾒﾆｭｰ部門.[企業CD] = ? AND ﾒﾆｭｰ部門.[ﾒﾆｭｰ部門CD] = ? ) "
        Call rParameterList.AddNumeric(CLng(Left(vMenuBumonTbl(xIdx),8)),8,0)	'ﾒﾆｭｰ部門CD左8桁(企業CD)
        Call rParameterList.AddNumeric(CLng(Right(vMenuBumonTbl(xIdx),4)),4,0)	'ﾒﾆｭｰ部門CD右4桁(ﾒﾆｭｰ部門CD)
	Next
	xSql = xSql & "        ) "

    afWhereSql_InsertWorkMenuBumonSelect = xSql
End Function

Function afInsertWorkMenuBunruiSelect(vBunruiKubun,vMenuGroupCdList)
'************************************************************************
'*	関数名			: Function afInsertWorkBumonSelect
'*	機能概要		: WA_売上ﾃﾞｰﾀDL選択ﾒﾆｭｰ部門ワークテーブル登録
'*	引数			: vBunruiKubun: ﾒﾆｭｰ分類区分
'*	    			: vBumonList: ﾒﾆｭｰ分類CDリスト
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴	    : Rev 16.8.18  新規作成 by 藤本
'************************************************************************
	Dim xIdx
	Dim xRcdCount
	Dim xParameterList
    Dim xResultCode
	Dim xMenuBunruiTbl
	afInsertWorkMenuBunruiSelect = False
	
	xMenuBunruiTbl = Split(vMenuGroupCdList,",")
	If xMenuBunruiTbl(0) = "0" Then
		afInsertWorkMenuBunruiSelect = True
		Exit Function
	End If
	Set xParameterList = New ParameterList

	xStr = "INSERT INTO [WA_売上ﾃﾞｰﾀDL選択ﾒﾆｭｰ分類]("
	xStr = xStr & " [SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[サーバー名]"
	xStr = xStr & ",[選択企業CD]"
	xStr = xStr & ",[ﾒﾆｭｰ分類区分]"
	xStr = xStr & ",[選択ﾒﾆｭｰ分類CD]"
	xStr = xStr & ") SELECT DISTINCT "
	xStr = xStr & " ?"
	Call xParameterList.AddVarchar(Session.SessionID,20)				'SESSIONID
	xStr = xStr & ",?"
	Call xParameterList.AddVarchar(apstrCreateDate,19)					'作成日時	
	xStr = xStr & ",?"
	Call xParameterList.AddVarchar(cfGetServerName(),20)				'サーバー名	
	xStr = xStr & ",[M_ﾒﾆｭｰ分類].[企業CD]"	
	xStr = xStr & ",[M_ﾒﾆｭｰ分類].[ﾒﾆｭｰ分類区分]"
	xStr = xStr & ",[M_ﾒﾆｭｰ分類].[ﾒﾆｭｰ分類CD]"
	xStr = xStr & "  FROM [M_ﾒﾆｭｰ分類] WITH(NOLOCK) "
    xStr = xStr & " WHERE EXISTS ("
    xStr = xStr & "         SELECT * FROM ("
    xStr = xStr & cfGetSelectedTenpoSubQuery_Param(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId, 9, "" , aplngKigyoCode, apstrTenpoCodeCsv, xParameterList)
    xStr = xStr & "         ) WK_店舗 "
    xStr = xStr & "         WHERE WK_店舗.企業CD = [M_ﾒﾆｭｰ分類].企業CD "	
    xStr = xStr & "   ) "	
	xStr = xStr & "   AND [M_ﾒﾆｭｰ分類].[ﾒﾆｭｰ分類区分] = ? "
	Call xParameterList.AddNumeric(vBunruiKubun,1,0)			        'ﾒﾆｭｰ分類区分
	xStr = xStr & "   AND [M_ﾒﾆｭｰ分類].[ﾒﾆｭｰ分類CD] IN ( "
	For xIdx = 0 To UBound(xMenuBunruiTbl,1)
		If (xIdx <> 0) Then
			xStr = xStr & ","
		End If
		xStr = xStr & "?"
	    Call xParameterList.AddNumeric(xMenuBunruiTbl(xIdx),4,0)		'ﾒﾆｭｰ分類CD
	Next
	xStr = xStr & ")"
	'INSERT実行
	xResultCode = cfExecuteSql_CPT(xStr, xParameterList, xRcdCount, "afInsertWorkMenuBunruiSelect(downloadExecute_ajax.asp)", apstrLogName, apblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
        Else
        End If
		apstrMessage = MSG_ERR001		
		Set xParameterList = Nothing
		Exit Function
    End Select

	xParameterList.Clear()
	Set xParameterList = Nothing

	afInsertWorkMenuBunruiSelect = True

End Function


Function afInsertWorkMenuCdInput()
'************************************************************************
'*	関数名			: Function afInsertWorkShokuzaiCode
'*	機能概要		: 検索条件_入力コードワークテーブル登録
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			: 検索指定条件が「複数指定」であった場合にのみ登録
'*  更新履歴	    : Rev 16.8.18  新規作成 by 藤本
'************************************************************************
	Dim xIdx
	Dim xParameterList
    Dim xResultCode
	Dim xRcdCount
	Dim xCodeTbl
	Dim xValuesSql
	afInsertWorkMenuCdInput = False
	
	xCodeTbl = Split(Replace(apstrInputCode,vbCrLf,vbLf),vbLf)
	Set xParameterList = New ParameterList
	
	xStr = " INSERT INTO [WA_売上ﾃﾞｰﾀDL入力ﾒﾆｭｰCD]("
	xStr = xStr & " [SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[サーバー名]"	
	xStr = xStr & ",[入力ﾒﾆｭｰCD]"
	xStr = xStr & ") "
	xStr = xStr & " VALUES "
	
	xValuesSql = ""
	For xIdx = 0 To UBound(xCodeTbl,1)
		If xCodeTbl(xIdx) <> "" Then
			If xIdx > 0 Then
				xValuesSql = xValuesSql & ","
			End If
			xValuesSql = xValuesSql & "("
			xValuesSql = xValuesSql & " ?"
			xValuesSql = xValuesSql & ",?"
			xValuesSql = xValuesSql & ",?"		
			xValuesSql = xValuesSql	& ",?"
			xValuesSql = xValuesSql & ")"
			Call xParameterList.AddVarchar(Session.SessionID,20)				'SESSIONID
			Call xParameterList.AddVarchar(apstrCreateDate,19)					'作成日時	
			Call xParameterList.AddVarchar(cfGetServerName(),20)				'サーバー名	
			Call xParameterList.AddVarchar(Trim(xCodeTbl(xIdx)),13)				'入力ﾒﾆｭｰCD
		End If 	
	Next
	
	If xValuesSql <> "" Then
		xStr = xStr & xValuesSql
		'INSERT実行
		xResultCode = cfExecuteSql_CPT(xStr, xParameterList, xRcdCount, "afInsertWorkShokuzaiCode(downloadExecute_ajax.asp)", apstrLogName, apblnDebugMode)
	    Select Case xResultCode
	    Case SQL_SUCCESS
	    Case Else
	        'SQL_NG
	        If cfSystemRetryPossible(xResultCode) Then
	        Else
	        End If
			apstrMessage = MSG_ERR001
			Set xParameterList = Nothing
			Exit Function
	    End Select
    End If
    
	Set xParameterList = Nothing 	
	afInsertWorkMenuCdInput = True	
	
End Function


Function afInsertLogTable(ByRef rstrShoriId)
'************************************************************************
'*  関数名      : Function afInsertLogTable
'*  機能概要    : [L_ダウンロードログF]・[L_ダウンロード検索条件F]へ登録
'*  引数        : ByRef rstrShoriId  : 処理ID(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴	: Rev 16.8.18  新規作成 by 藤本
'*              : Rev 18.7.25  No.18_034 売上データダウンロード項目追加の件②(s-853) by 松尾み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xTemp
    Dim xTempArr
    Dim xSkipFlag
    Dim xIdx
    Dim xName
    Dim xValue
    Dim xHyojijunCnt
    
    afInsertLogTable = False
    
    Set xParameterList = New ParameterList
    '--------------------------------------------------
    ' [L_ダウンロードログF]へ登録
    '--------------------------------------------------
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [L_ダウンロードログF] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[ProgramId]"
    xSql = xSql & ",[実行ﾕｰｻﾞID]"
    xSql = xSql & ",[ComType]"
    xSql = xSql & ",[ComCD]"
    xSql = xSql & ",[BrcCD]"
    xSql = xSql & ",[処理ｽﾃｰﾀｽ]"
    xSql = xSql & ")"
    xSql = xSql & " VALUES"
    xSql = xSql & "(?"
    Call xParameterList.AddVarchar(apstrSessionId, 20)      '<SESSIONID, varchar(20),>
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(apstrCreateDate, 19)     '<作成日時, varchar(19),>
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(apstrServerName, 20)     '<サーバー名, varchar(20),>
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(apstrProgramId, 20)      '<ProgramId, varchar(8),>
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(Session("LogonId"), 8)   '<実行ﾕｰｻﾞID, varchar(8),>
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(apstrComType, 1, 0)      '<ComType, numeric(1,0),>
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)   '<ComCD, numeric(8,0),>
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(Session("wk_BrcCd"), 4, 0)   '<BrcCD, numeric(4,0),>
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(cfIIf(apblnIsExists_TaishoTenpo,0,998), 3, 0)   '<処理ｽﾃｰﾀｽ, numeric(3,0),>
    xSql = xSql & ")"
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertLogTable(downloadExecute_ajax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()
    
    
    'SQL文(IDの取得)
    xSql = "SELECT"
    xSql = xSql & " @@IDENTITY"
    xSql = xSql & " FROM [L_ダウンロードログF]"
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afInsertLogTable(downloadExecute_ajax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rstrShoriId = CStr(xDBResult.FirstData)
    Case Else
        'SQL_NG & SQL_DATA_NONE
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()
    
    
    '--------------------------------------------------
    ' [L_ダウンロード検索条件F]へ登録
    '--------------------------------------------------
    xHyojijunCnt = 1
    '---DLパターン
    xValue = apRequestDataMap.GetStr("selDLPatternName")
    If Not afInsertKensakuJokenF(rstrShoriId,xHyojijunCnt,"DLパターン",xValue) Then
        Exit Function
    End If
    xHyojijunCnt = xHyojijunCnt + 1

    '---DLファイル名
    If Not afInsertKensakuJokenF(rstrShoriId,xHyojijunCnt,"DLファイル名",apstrDLFileName) Then
        Exit Function
    End If
    xHyojijunCnt = xHyojijunCnt + 1
    
    '---圧縮形式
    Select Case cfTryCLng(Request("rdoArchiveType"), 0)
    Case P_CON_PRESS_CAB
        xValue = "CAB形式"
    Case P_CON_PRESS_ZIP
        xValue = "ZIP形式"
    Case P_CON_PRESS_OFF
        xValue = "非圧縮"
    End Select
    If Not afInsertKensakuJokenF(rstrShoriId,xHyojijunCnt,"圧縮形式",xValue) Then
        Exit Function
    End If
    xHyojijunCnt = xHyojijunCnt + 1
    
    '---対象期間
    Select Case aplngTaishoKikanShiteiMethod
    Case P_CON_DATEKIKAN_DATEKUBUN_NENDO
        xValue = Left(apRequestDataMap.GetStr("dateTaishoDateFrom"),4) & "年度"
        If aplngTaishoKikanShiteiRange = P_CON_DATEKIKAN_HANNI Then
            xValue = xValue & " ～ " & Left(apRequestDataMap.GetStr("dateTaishoDateTo"),4) & "年度"
        End If
    Case P_CON_DATEKIKAN_DATEKUBUN_GATSUDO
        xValue = Left(apRequestDataMap.GetStr("dateTaishoDateFrom"),4) & "年" & Mid(apRequestDataMap.GetStr("dateTaishoDateFrom"),6,2) & "月度"
        If aplngTaishoKikanShiteiRange = P_CON_DATEKIKAN_HANNI Then
            xValue = xValue & " ～ " & Left(apRequestDataMap.GetStr("dateTaishoDateTo"),4) & "年" & Mid(apRequestDataMap.GetStr("dateTaishoDateTo"),6,2) & "月度"
        End If
    Case P_CON_DATEKIKAN_DATEKUBUN_WEEK
        xValue = apstrTaishoKikanFrom & " ～ " & apstrTaishoKikanTo
    Case Else
        xValue = apstrTaishoKikanFrom
        If aplngTaishoKikanShiteiRange = P_CON_DATEKIKAN_HANNI Then
            xValue = xValue & " ～ " & apstrTaishoKikanTo
        End If
    End Select

    If Not afInsertKensakuJokenF(rstrShoriId,xHyojijunCnt,"対象期間",xValue) Then
        Exit Function
    End If
    xHyojijunCnt = xHyojijunCnt + 1

    '---企業
    If apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER Then
        Select Case apintFcMode
        Case G_CON_FC_MODE_SEE
            xName = "企業(R)"
        Case G_CON_FC_MODE_SER
            xName = "企業(E)"
        End Select

        If Not afInsertKensakuJokenF(rstrShoriId,xHyojijunCnt,xName,apstrKigyoName) Then
            Exit Function
        End If
        xHyojijunCnt = xHyojijunCnt + 1
    End If

    If Not apblnIsTenpo Then
        '---業態
        xValue = afGetStrValueForMultiSelectedStatus("業態",apstrGyotaiNameList,apstrGyotaiCodeCsv)
        If Not afInsertKensakuJokenF(rstrShoriId,xHyojijunCnt,"業態",xValue) Then
            Exit Function
        End If 
        xHyojijunCnt = xHyojijunCnt + 1

        '---地区
        xValue = afGetStrValueForMultiSelectedStatus("地区",apRequestDataMap.GetStr("idChikuSelectorName"),apstrChikuCodeCsv)
        If Not afInsertKensakuJokenF(rstrShoriId,xHyojijunCnt,"地区",xValue) Then
            Exit Function
        End If 
        xHyojijunCnt = xHyojijunCnt + 1

        '---分析グループ
        xValue = afGetStrValueForMultiSelectedStatus("分析ｸﾞﾙｰﾌﾟ",apRequestDataMap.GetStr("idBunsekiSelectorName"),apstrBunsekiGroupCodeCsv)
        If Not afInsertKensakuJokenF(rstrShoriId,xHyojijunCnt,"分析ｸﾞﾙｰﾌﾟ",xValue) Then
            Exit Function
        End If 
        xHyojijunCnt = xHyojijunCnt + 1

        '---店舗
        xValue = afGetStrValueForMultiSelectedStatus("店舗",apRequestDataMap.GetStr("idTenpoSelectorName"),apstrTenpoCodeCsv)
        If Not afInsertKensakuJokenF(rstrShoriId,xHyojijunCnt,"店舗",xValue) Then
            Exit Function
        End If 
        xHyojijunCnt = xHyojijunCnt + 1
        
    End If
    
    'ﾒﾆｭｰ抽出条件が有る場合、ﾒﾆｭｰ抽出条件も検索条件Fへ登録する
    If aplngMenuChusyutsuJoken = P_CON_MENU_CHUSYUTSU_JOKEN_ARI Then

        '---ﾒﾆｭｰｸﾞﾙｰﾌﾟ
        xValue = afGetStrValueForMultiSelectedStatus("ﾒﾆｭｰｸﾞﾙｰﾌﾟ",apRequestDataMap.GetStr("idMenuGroupSelectorName"),apstrMenuGroupCodeCsv)
        If Not afInsertKensakuJokenF(rstrShoriId,xHyojijunCnt,"ﾒﾆｭｰｸﾞﾙｰﾌﾟ",xValue) Then
            Exit Function
        End If 
        xHyojijunCnt = xHyojijunCnt + 1

        '---ﾒﾆｭｰ部門
        xValue = afGetStrValueForMultiSelectedStatus("ﾒﾆｭｰ部門",apRequestDataMap.GetStr("idMenuBumonSelectorName"),apstrMenuBumonCodeCsv)
        If Not afInsertKensakuJokenF(rstrShoriId,xHyojijunCnt,"ﾒﾆｭｰ部門",xValue) Then
            Exit Function
        End If 
        xHyojijunCnt = xHyojijunCnt + 1
    
        '---ﾒﾆｭｰ分類1
        xValue = afGetStrValueForMultiSelectedStatus("ﾒﾆｭｰ分類1",apRequestDataMap.GetStr("idMenuBunrui1SelectorName"),apstrMenuBunrui1CodeCsv)
        If Not afInsertKensakuJokenF(rstrShoriId,xHyojijunCnt,"ﾒﾆｭｰ分類1",xValue) Then
            Exit Function
        End If
        xHyojijunCnt = xHyojijunCnt + 1
    
        '---ﾒﾆｭｰ分類2
        xValue = afGetStrValueForMultiSelectedStatus("ﾒﾆｭｰ分類2",apRequestDataMap.GetStr("idMenuBunrui2SelectorName"),apstrMenuBunrui2CodeCsv)
        If Not afInsertKensakuJokenF(rstrShoriId,xHyojijunCnt,"ﾒﾆｭｰ分類2",xValue) Then
            Exit Function
        End If 
        xHyojijunCnt = xHyojijunCnt + 1

        '---ﾒﾆｭｰｺｰﾄﾞ
        xValue = "指定無し"
        Select Case aplngInputCodeShiteiMethod
        Case G_CON_SHITEI_METHOD_VALUE , G_CON_SHITEI_METHOD_PREFIX_SEARCH
            If apstrInputCode <> "" Then
                xValue = apstrInputCodeFrom
            End If
        Case G_CON_SHITEI_METHOD_MULTIPLE
            If apstrInputCode <> "" Then
                xTempArr = Split(Replace(apstrInputCode,vbCrLf,vbLf),vbLf)
                xValue = xTempArr(0)
                If UBound(xTempArr) > 0 Then
                    xValue = xValue & "  他" & UBound(xTempArr) & "ﾒﾆｭｰｺｰﾄﾞ"
                End If
            End If
        Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
            If apstrInputCodeFrom <> "" Then
                xValue = apstrInputCodeFrom & "から始まるﾒﾆｭｰｺｰﾄﾞ"
            End If
        Case Else
            If apstrInputCodeFrom <> "" Or apstrInputCodeTo <> "" Then
                xValue = apstrInputCodeFrom & " ～ " & apstrInputCodeTo
            End If
        End Select

        If Not afInsertKensakuJokenF(rstrShoriId,xHyojijunCnt,"ﾒﾆｭｰｺｰﾄﾞ",xValue) Then
            Exit Function
        End If
        xHyojijunCnt = xHyojijunCnt + 1


        '---ﾒﾆｭｰ名
        If apstrMenuName <> "" Then
            xValue = apstrMenuName
        Else
            xValue = "指定無し"
        End If
        If Not afInsertKensakuJokenF(rstrShoriId,xHyojijunCnt,"ﾒﾆｭｰ名",xValue) Then
            Exit Function
        End If
    End If

    Set xParameterList = Nothing
    
    afInsertLogTable = True
    
End Function

Function afGetStrValueForMultiSelectedStatus(ByVal vName , ByVal vSelectedDaihyoName , ByVal vSelectedValue)
'************************************************************************
'*  関数名      : Function afInsertLogTable
'*  機能概要    : [L_ダウンロード検索条件F].[検索条件値]へのセット文字列の生成
'*  引数        : ByVal vName                : 検索条件名
'*              : ByVal vSelectedDaihyoName  : 検索条件値にセットする代表名
'*              : ByVal vSelectedValue       : カンマ区切りのセレクトの選択されたvalue値
'*  戻り値      : 生成文字列
'*  備考        :
'*  更新履歴	: Rev 16.8.18  新規作成 by 藤本
'*              : Rev 18.7.24  No.18_034 売上データダウンロード項目追加の件②(s-853) by 松尾み
'************************************************************************
    Dim xValue

    If Left(vSelectedValue,2) <> "0," Then
        xValue = vSelectedDaihyoName
        If UBound(Split(vSelectedValue,",")) > 0 Then
            xValue = xValue & "  他" & UBound(Split(vSelectedValue,",")) & vName
        End If
    Else
        If vName = "分析ｸﾞﾙｰﾌﾟ" Then
            xValue = "選択無し"
        Else 
            xValue = "全ての" & vName
        End If
    End If

    afGetStrValueForMultiSelectedStatus = xValue
End Function

Function afInsertKensakuJokenF(ByVal vShoriId , ByVal vHyojijun , ByVal vName , ByVal vValue)
'************************************************************************
'*  関数名      : Function afInsertLogTable
'*  機能概要    : [L_ダウンロード検索条件F]へデータを1件登録
'*  引数        : ByVal vShoriId   : 処理ID
'*              : ByVal vHyojijun  : 表示順
'*              : ByVal vName      : 検索条件名
'*              : ByVal vValue     : 検索条件値
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴	: Rev 16.8.18  新規作成 by 藤本
'************************************************************************
    Dim xSql
    Dim xSkipFlag
    Dim xParameterList
    Dim xDBResult

    afInsertKensakuJokenF = False

    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "INSERT INTO [L_ダウンロード検索条件F] "
    xSql = xSql & "([処理ID]"
    xSql = xSql & ",[表示順]"
    xSql = xSql & ",[検索条件名]"
    xSql = xSql & ",[検索条件値]"
    xSql = xSql & ") VALUES ("
    xSql = xSql & " ?"
    Call xParameterList.AddNumeric(vShoriId, 32, 0)
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(vHyojijun, 2, 0)
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(vName, 20)
    xSql = xSql & ",? "
    Call xParameterList.AddVarchar(vValue, 100)
    xSql = xSql & ")"
        
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertLogTable(downloadExecute_ajax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afInsertKensakuJokenF = True

End Function


Function afExecuteBatch(ByVal vstrShoriId)
'************************************************************************
'*  関数名      : Function afExecuteBatch
'*  機能概要    : バッチ処理EXEを実行
'*  引数        : ByVal vstrShoriId  : 処理ID(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴	: Rev 16.8.18  新規作成 by 藤本
'************************************************************************
    Dim xExe        '実行するバッチコマンドのフルパス＋引数
    Dim xWshShell   'WScript.Shellオブジェクト
    
    afExecuteBatch = False
    
    'TSP180.exe (起動タイプ) (処理ID)
    xExe = ""
    xExe = xExe & SERVER_EXEPATH & "\BATCH\TAPA70\TAPA70.exe"
    xExe = xExe & " """ & vstrShoriId & """"
    If agblnDebugMode Then
        Call csWriteDebugLog("afExecuteBatch(downloadExecute_ajax.asp)", "xExe=" & xExe)
    End If
    
On Error Resume Next 'Require For ExecuteBatch : バッチ起動の為に必要
    
    'EXE実行
    Set xWshShell = Server.CreateObject("WScript.Shell")
    xWshShell.Run xExe
    Set xWshShell = Nothing
    If err <> 0 Then
        Call csWriteErrorLog("afExecuteBatch(downloadExecute_ajax.asp)", "バッチ起動エラー:" & err.Description)
        Exit Function
    End If
    
    afExecuteBatch = True
    
End Function
%>
