<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf720/const.asp"-->
<!--#INCLUDE FILE="../tmf720/default_html.asp"-->
<%
'************************************************************************
'*  ファイル名  : foodInfo_layer_ajax_update.asp
'*  機能概要    : 食材情報設定レイヤの更新ajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 17.1.10  No.16_073 国分直送システム利用部署追加対応 by 江崎
'************************************************************************
	'■変数宣言
	Dim apintResultCode				'結果コード
	Dim apintSearchMode				'検索モード
	Dim apstrWorkCreateDate			'ワーク作成日時
	Dim apstrShokuzaiCode			'仕入先食材CD
	Dim apstrShokuzaiName			'食材名
	Dim apstrShokuzaiKanaName		'食材ｶﾅ名
	Dim apstrKikaku					'規格
	Dim apstrIrisu					'入数
	Dim apstrDaiBunruiCode			'大分類CD
	Dim apstrDaiBunruiName			'大分類名称
	Dim apstrChuBunruiCode			'中分類CD
	Dim apstrChuBunruiName			'中分類名称
	Dim apstrShoBunruiCode			'小分類CD
	Dim apstrShoBunruiName			'小分類名称
	Dim apstrOldShiiresakiCd_Aspit	'仕入先CD(旧発注先)（Aspitコード）
	Dim apstrNewShiiresakiCd_Aspit	'仕入先CD(新発注先)（Aspitコード）
	Dim apstrOldShiiresakiCode		'仕入先コード(旧発注先)
	Dim apstrOldShiiresakiName		'仕入先名称(旧発注先)
	Dim apstrNewShiiresakiCode		'仕入先コード(新発注先)
	Dim apstrNewShiiresakiName		'仕入先名称(新発注先)
	Dim apstrNewShiiresakiBeginDate	'新発注先仕入先開始日
	Dim apstrChokuKuraKubun			'直倉区分
	Dim apstrKeyword				'検索用キーワード
	Dim apstrBikou					'発注入力時備考
	Dim apstrDisconDate				'取扱終了日
	Dim apstrSysDate				'システム日付
	Dim objBASP
	
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	
	'--------------------------------------------------
	'POSTされた値を取得
	'--------------------------------------------------
On Error Resume Next
	Set objBASP = Server.CreateObject("BASP21")
	apstrLogName				= cfRequestToCStr("strLogName")
	apintSearchMode				= cfRequestToCInt("intSearchMode", P_CON_SEARCH_MODE_UPDATE)
	apstrWorkCreateDate			= cfRequestToCStr("strWorkCreateDate")
	apstrShokuzaiCode			= cfRequestToCStr("strShokuzaiCode")
	apstrShokuzaiName			= cfRequestToCStrWithBASP("strShokuzaiName", objBASP)
	apstrShokuzaiKanaName		= cfRequestToCStrWithBASP("strShokuzaiKanaName", objBASP)
	apstrKikaku					= cfRequestToCStrWithBASP("strKikaku", objBASP)
	apstrIrisu					= cfRequestToCStr("strIrisu")
	apstrDaiBunruiCode			= cfRequestToCStr("strDaiBunruiCode")
	apstrDaiBunruiName			= cfRequestToCStrWithBASP("strDaiBunruiName", objBASP)
	apstrChuBunruiCode			= cfRequestToCStr("strChuBunruiCode")
	apstrChuBunruiName			= cfRequestToCStrWithBASP("strChuBunruiName", objBASP)
	apstrShoBunruiCode			= cfRequestToCStr("strShoBunruiCode")
	apstrShoBunruiName			= cfRequestToCStrWithBASP("strShoBunruiName", objBASP)
	apstrOldShiiresakiCd_Aspit	= cfRequestToCStr("strOldShiiresakiCd_Aspit")
	apstrNewShiiresakiCd_Aspit	= cfRequestToCStr("strNewShiiresakiCd_Aspit")
	apstrOldShiiresakiCode		= cfRequestToCStr("strOldShiiresakiCode")
	apstrNewShiiresakiCode		= cfRequestToCStr("strNewShiiresakiCode")
	apstrNewShiiresakiBeginDate	= cfRequestToCStr("strNewShiiresakiBeginDate")
	apstrChokuKuraKubun			= cfRequestToCStr("strChokuKuraKubun")
	apstrKeyword				= cfRequestToCStrWithBASP("strKeyword", objBASP)
	apstrBikou					= cfRequestToCStrWithBASP("strBikou", objBASP)
	apstrDisconDate				= cfRequestToCStr("strDisconDate")
	apstrSysDate = Left(cfSetDatetime(), 10)
	apintResultCode = 0
	Set objBASP = Nothing
	If apstrNewShiiresakiBeginDate = "/99/99" Then
		apstrNewShiiresakiBeginDate = "9999/99/99"
	End If
On Error GoTo 0
	
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	
	'--------------------------------------------------------
	' 仕入先CD・名称の取得
	'--------------------------------------------------------
	If Not(afGetShiiresaki(apstrOldShiiresakiCd_Aspit, apstrOldShiiresakiName)) Then
		If apintResultCode = 0 Then
			apintResultCode = 1
		End If
		Call asCreateHtml_FoodInfo_layer_update()
		Call cfCloseDatabase
		Response.End
	End If
	If Not(afGetShiiresaki(apstrNewShiiresakiCd_Aspit, apstrNewShiiresakiName)) Then
		If apintResultCode = 0 Then
			apintResultCode = 2
		End If
		Call asCreateHtml_FoodInfo_layer_update()
		Call cfCloseDatabase
		Response.End
	End If
	
	
	'--------------------------------------------------
	' 更新メイン処理
	'--------------------------------------------------
	Select Case apintSearchMode
	Case P_CON_SEARCH_MODE_NEW
		Call afUpdateWorkTable()
	Case P_CON_SEARCH_MODE_UPDATE
		If afUpdateWorkTable() Then
			objConn.BeginTrans
			If afUpdateMasterTable() Then
				objConn.CommitTrans
			Else
				objConn.RollbackTrans
			End If
		End If
	End Select
	
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	Call asCreateHtml_FoodInfo_layer_update()


Function afGetShiiresaki(ByRef rstrShiiresakiCode, ByRef rstrShiiresakiName)
'************************************************************************
'*  関数名      : Function afGetShiiresaki
'*  機能概要    : 仕入先CD・名称の取得
'*  引数        : ByRef rstrShiiresakiCode : 仕入先CD（Aspitコード）(IN/OUT)
'*  	        : ByRef rstrShiiresakiName : 仕入先名称(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	If rstrShiiresakiCode = "" Then
		rstrShiiresakiCode = NULL
		rstrShiiresakiName = NULL
		afGetShiiresaki = True
		Exit Function
	End If
	
	afGetShiiresaki = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [仕入先名称]"
	xSql = xSql & " FROM [M_仕入先] WITH(NOLOCK)"
	xSql = xSql & " WHERE [仕入先CD] = ?"
	Call xParameterList.AddNumeric(rstrShiiresakiCode, 8, 0)	'仕入先CD, numeric(8, 0)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetShiiresaki(foodInfo_layer_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintResultCode = 99
	Case SQL_DATA_NONE
	Case Else
		'SQL_SUCCESS
		rstrShiiresakiName = xTempTbl(0,0)
		afGetShiiresaki = True
	End Select
	Set xParameterList = Nothing
	
End Function


Function afUpdateWorkTable()
'************************************************************************
'*  関数名      : Function afUpdateWorkTable()
'*  機能概要    : ワークテーブル更新処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 17.1.10  No.16_073 国分直送システム利用部署追加対応 by 江崎
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
    Dim xStatus
    Dim xStatusUpdateChk
	
	afUpdateWorkTable = False
	
    'ステータス判定
    xStatusUpdateChk = False
    If apstrNewShiiresakiBeginDate = "9999/99/99" Then
        If (apstrOldShiiresakiCode <> "" And apstrOldShiiresakiCd_Aspit <> "") Then
            xStatus = P_CON_RECORD_STATUS_REGISTRABLE
            xStatusUpdateChk = True
        End If
    Else
        If (apstrOldShiiresakiCode <> "" And apstrOldShiiresakiCd_Aspit <> "" And apstrNewShiiresakiCode <> "" And apstrNewShiiresakiCd_Aspit <> "") Then
            xStatus = P_CON_RECORD_STATUS_REGISTRABLE
            xStatusUpdateChk = True
        End If
    End If

	'--------------------------------------------------------
	' ワークテーブルの更新
	'--------------------------------------------------------
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [WTM_業者食材] SET"
	xSql = xSql & " [食材名] = ?"
	Call xParameterList.AddVarchar(apstrShokuzaiName, 50)
	xSql = xSql & ",[食材ｶﾅ名] = ?"
	Call xParameterList.AddVarchar(apstrShokuzaiKanaName, 50)
	xSql = xSql & ",[規格] = ?"
	Call xParameterList.AddVarchar(apstrKikaku, 20)
	xSql = xSql & ",[入数] = ?"
	Call xParameterList.AddNumeric(apstrIrisu, 7, 3)
	xSql = xSql & ",[大分類CD] = ?"
	Call xParameterList.AddNumeric(apstrDaiBunruiCode, 4, 0)
	xSql = xSql & ",[大分類名] = ?"
	Call xParameterList.AddVarchar(apstrDaiBunruiName, 50)
	xSql = xSql & ",[中分類CD] = ?"
	Call xParameterList.AddNumeric(apstrChuBunruiCode, 4, 0)
	xSql = xSql & ",[中分類名] = ?"
	Call xParameterList.AddVarchar(apstrChuBunruiName, 50)
	xSql = xSql & ",[小分類CD] = ?"
	Call xParameterList.AddNumeric(apstrShoBunruiCode, 4, 0)
	xSql = xSql & ",[小分類名] = ?"
	Call xParameterList.AddVarchar(apstrShoBunruiName, 50)
	xSql = xSql & ",[旧発注先仕入先CD] = ?"
	Call xParameterList.AddNumeric(apstrOldShiiresakiCd_Aspit, 8, 0)
	xSql = xSql & ",[新発注先仕入先CD] = ?"
	Call xParameterList.AddNumeric(apstrNewShiiresakiCd_Aspit, 8, 0)
	xSql = xSql & ",[新発注先仕入先開始日] = ?"
	Call xParameterList.AddVarchar(apstrNewShiiresakiBeginDate, 10)
	xSql = xSql & ",[旧発注先仕入先表示CD] = ?"
	Call xParameterList.AddVarchar(apstrOldShiiresakiCode, 20)
	xSql = xSql & ",[新発注先仕入先表示CD] = ?"
	Call xParameterList.AddVarchar(apstrNewShiiresakiCode, 20)
	xSql = xSql & ",[旧発注先仕入先名] = ?"
	Call xParameterList.AddVarchar(apstrOldShiiresakiName, 50)
	xSql = xSql & ",[新発注先仕入先名] = ?"
	Call xParameterList.AddVarchar(apstrNewShiiresakiName, 50)
	xSql = xSql & ",[直倉区分] = ?"
	Call xParameterList.AddNumeric(apstrChokuKuraKubun, 1, 0)
	xSql = xSql & ",[検索用キーワード] = ?"
	Call xParameterList.AddVarchar(apstrKeyword, 100)
	xSql = xSql & ",[発注入力時表示備考] = ?"
	Call xParameterList.AddVarchar(apstrBikou, 100)
	xSql = xSql & ",[取扱終了日] = ?"
	Call xParameterList.AddVarchar(apstrDisconDate, 10)

    If xStatusUpdateChk Then
	    xSql = xSql & ",[登録対象区分] = ?"
	    Call xParameterList.AddNumeric(xStatus, 1, 0)
    End If

	xSql = xSql & " WHERE [WTM_業者食材].[SESSIONID] = ?"
	xSql = xSql & " AND [WTM_業者食材].[作成日時] = ?"
	xSql = xSql & " AND [WTM_業者食材].[仕入先CD] = ?"
	xSql = xSql & " AND [WTM_業者食材].[仕入先食材CD] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD, numeric(8, 0)
	Call xParameterList.AddVarchar(apstrShokuzaiCode, 20)			'仕入先食材CD, varchar(20)
	
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWorkTable(foodInfo_layer_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = 9999
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afUpdateWorkTable = True
	
End Function


Function afUpdateMasterTable()
'************************************************************************
'*  関数名      : Function afUpdateMasterTable()
'*  機能概要    : マスタテーブル登録処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateMasterTable = False
	
	'--------------------------------------------------------
	' マスタテーブルの更新
	'--------------------------------------------------------
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [M_業者食材] SET"
	xSql = xSql & " [食材名] = ?"
	Call xParameterList.AddVarchar(apstrShokuzaiName, 50)
	xSql = xSql & ",[食材ｶﾅ名] = ?"
	Call xParameterList.AddVarchar(apstrShokuzaiKanaName, 50)
	xSql = xSql & ",[規格] = ?"
	Call xParameterList.AddVarchar(apstrKikaku, 20)
	xSql = xSql & ",[入数] = ?"
	Call xParameterList.AddNumeric(apstrIrisu, 7, 3)
	xSql = xSql & ",[大分類CD] = ?"
	Call xParameterList.AddNumeric(apstrDaiBunruiCode, 4, 0)
	xSql = xSql & ",[中分類CD] = ?"
	Call xParameterList.AddNumeric(apstrChuBunruiCode, 4, 0)
	xSql = xSql & ",[小分類CD] = ?"
	Call xParameterList.AddNumeric(apstrShoBunruiCode, 4, 0)
	xSql = xSql & ",[旧発注先仕入先CD] = ?"
	Call xParameterList.AddNumeric(apstrOldShiiresakiCd_Aspit, 8, 0)
	xSql = xSql & ",[新発注先仕入先CD] = ?"
	Call xParameterList.AddNumeric(apstrNewShiiresakiCd_Aspit, 8, 0)
	xSql = xSql & ",[新発注先仕入先開始日] = ?"
	Call xParameterList.AddVarchar(apstrNewShiiresakiBeginDate, 10)
	xSql = xSql & ",[直倉区分] = ?"
	Call xParameterList.AddNumeric(apstrChokuKuraKubun, 1, 0)
	xSql = xSql & ",[検索用キーワード] = ?"
	Call xParameterList.AddVarchar(apstrKeyword, 100)
	xSql = xSql & ",[発注入力時表示備考] = ?"
	Call xParameterList.AddVarchar(apstrBikou, 100)
	xSql = xSql & ",[取扱終了日] = ?"
	Call xParameterList.AddVarchar(apstrDisconDate, 10)
	xSql = xSql & ",[ﾕｰｻﾞID] = ?"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)
	xSql = xSql & ",[更新日付] = ?"
	Call xParameterList.AddVarchar(cfSetDatetime(), 19)
	xSql = xSql & " WHERE [仕入先CD] = ?"
	xSql = xSql & " AND [仕入先食材CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD, numeric(8, 0)
	Call xParameterList.AddVarchar(apstrShokuzaiCode, 20)			'仕入先食材CD, varchar(20)
	
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateMasterTable(foodInfo_layer_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = 9999
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afUpdateMasterTable = True
	
End Function


Sub asCreateHtml_FoodInfo_layer_update()
'************************************************************************
'*  関数名      : Sub asCreateHtml_FoodInfo_layer_update()
'*  機能概要    : 結果返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xMessage
	
Response.Clear()
	
	If apintSearchMode = P_CON_SEARCH_MODE_UPDATE Or apintResultCode > 0 Then
		Select Case apintResultCode
		Case 0
			xMessage = MSG_INF003
		Case 1
			xMessage = "旧発注先仕入先がマスタに存在しません"
		Case 2
			xMessage = "新発注先仕入先がマスタに存在しません"
		Case Else
			xMessage = MSG_ERR001
		End Select
		'メッセージ表示
		Call asCreateHtml_ResultMessage_Layer(xMessage)
	End If
%>
<input type="hidden" id="hidFoodInfoLayerUpdate_Result" value="<% = apintResultCode %>" />
<%
End Sub
%>
