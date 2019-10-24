<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tnf000/const.asp"-->
<!--#INCLUDE FILE="../tnf000/meisai_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : insertRecord_layer_ajax_insert.asp
'*  機能概要    : 食材コード無し行追加レイヤー一時保存処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 15.4.23   No.14_048 国分受発注４次 Include対応 by 藤本
'************************************************************************
	'■変数宣言
	Dim aplngHacchuSakiShiiresaki	'発注先仕入先CD
	Dim apintRecordCount			'レコード数（データ無し含む）
	Dim apintShokuzaiCnt			'登録済み食材件数
	Dim aparrShokuzaiTbl()			'登録済み食材リスト
	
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
	apstrLogName				= apRequestDataMap.GetStr("strLogName")
	apstrWorkCreateDate			= apRequestDataMap.GetStr("strWorkCreateDate")
	aplngKigyo					= apRequestDataMap.GetLng("hidKigyo", 0)
	apintTenpo					= apRequestDataMap.GetInt("hidTenpo", 0)
	apstrHacchuMotoDenpyoNo		= apRequestDataMap.GetStr("hidHacchuMotoDenpyoNo")
	aplngHacchuSakiShiiresaki	= apRequestDataMap.GetLng("strHacchuSakiShiiresakiText_InsertRecord_Select", 0)
	apintRecordCount			= apRequestDataMap.GetInt("intRecordCount_InsertRecord", 0)
	apintNouhinbiKubun			= apRequestDataMap.GetInt("hidNouhinbiKubun", P_CON_NOUHINBI_KUBUN_SHITEIBI)
	apdateNouhinbi				= apRequestDataMap.GetStr("hidNouhinbi")
	apintResultCode = G_CON_RESULT_CODE_NO_DATA
	apintShokuzaiCnt = 0
	Erase aparrShokuzaiTbl
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asMain_InsertRecord()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Call asCreateJSON_InsertRecord()
	
Sub asMain_InsertRecord()
'************************************************************************
'*  関数名      : Sub asMain_InsertRecord()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xstrKigyoCode
	Dim xstrShokuzaiName
	Dim xstrKikaku
	Dim xcurIrisu
	Dim xSql
	Dim xParameterList
	Dim xTemp
	Dim xRcdCount
	Dim xFlg
	Dim xIdx
	
	Set xParameterList = New ParameterList
	xSql = "SELECT * FROM [M_仕入先発注_発注先選択] WITH(NOLOCK)"
	xSql = xSql & " WHERE [発注元仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'発注元仕入先CD:Numeric(8, 0)
	xSql = xSql & " AND [発注元営業所CD] = ?"
	Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)		'発注元営業所CD:Numeric(3, 0)
	xSql = xSql & " AND [納品先企業CD] = ?"
	Call xParameterList.AddNumeric(aplngKigyo, 8, 0)				'納品先企業CD:Numeric(8, 0)
	xSql = xSql & " AND [納品先店舗CD] = ?"
	Call xParameterList.AddNumeric(apintTenpo, 4, 0)				'納品先店舗CD:Numeric(4, 0)
	xSql = xSql & " AND [発注先仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngHacchuSakiShiiresaki, 8, 0)	'発注先仕入先CD, numeric(8, 0)
	xSql = xSql & " AND [発注不可ﾌﾗｸﾞ] = 1"
	Select Case cfIsExistData_Param(xSql, xParameterList, "asMain_InsertRecord(insertRecord_layer_ajax_insert.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Sub
	Case SQL_DATA_NONE
	Case Else
		apintResultCode = P_CON_RESULT_CODE_UNABLED_TENPO
		Set xParameterList = Nothing
		Exit Sub
	End Select
	xParameterList.Clear()
	
	'選択された発注先仕入先が締情報ワークに存在するかチェック
	'SQL文(締情報取得)
	xSql = "SELECT [締区分] FROM [WTN_発注代行入力_締情報]"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [発注先仕入先CD] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)				'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)				'作成日時, varchar(19)
	Call xParameterList.AddNumeric(aplngHacchuSakiShiiresaki, 8, 0)		'発注先仕入先CD, numeric(8, 0)
	
	Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp, "asMain_InsertRecord(insertRecord_layer_ajax_insert.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Sub
	Case SQL_DATA_NONE
		Call asGetChokkinHacchuShimeDateTime(apstrChokkinHacchuShimeDate, apstrChokkinHacchuShimeTime)
		apstrChokkinHacchuShimeWeek	= Left(WeekDayName(Weekday(apstrChokkinHacchuShimeDate)), 2)
		'・仕入先別ワーク登録
		If Not afInsertShiiresakiWork_Specified(aplngHacchuSakiShiiresaki) Then
			Exit Sub
		End If
		If apintNouhinbiKubun = P_CON_NOUHINBI_KUBUN_SHITEIBI Then
			If apdateNouhinbi <> "9999/99/99" Then
				apstrNouhinbiWeek		= Left(WeekDayName(Weekday(apdateNouhinbi)), 2)
			End If
			'・締区分を指定日納品不可に更新
			If Not afUpdateShiiresakiWork_ShimeKubun_NouhinDisabled() Then
				Exit Sub
			End If
			'・締区分を締済に更新
			If Not afUpdateShiiresakiWork_ShimeKubun_Shimesumi() Then
				Exit Sub
			End If
		End If
		'・直近の発注可能日を算出する更新処理
		If Not afUpdateShiiresakiWork_Hacchubi() Then
			Exit Sub
		End If
		'・直近の納品可能日を算出する更新処理
		If Not afUpdateShiiresakiWork_ShimeKubun() Then
			Exit Sub
		End If
		
		Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp, "asMain_InsertRecord(insertRecord_layer_ajax_insert.asp)", apstrLogName, apblnConst_DebugMode)
		Case SQL_NG
			apintResultCode = G_CON_RESULT_CODE_NG
			Set xParameterList = Nothing
			Exit Sub
		Case SQL_DATA_NONE
			apintResultCode = P_CON_RESULT_CODE_UNABLED
			Exit Sub
		Case Else
			'SQL_SUCCESS
			Select Case cfTryCInt(xTemp, 3)
			Case 2
				apintResultCode = P_CON_RESULT_CODE_SHIME_SUMI
				Exit Sub
			Case 3
				apintResultCode = P_CON_RESULT_CODE_UNABLED
				Exit Sub
			End Select
		End Select
	Case Else
		'SQL_SUCCESS
		Select Case cfTryCInt(xTemp, 3)
		Case 2
			apintResultCode = P_CON_RESULT_CODE_SHIME_SUMI
			Exit Sub
		Case 3
			apintResultCode = P_CON_RESULT_CODE_UNABLED
			Exit Sub
		End Select
	End Select
	
	For xIdx = 0 To apintRecordCount
		xstrKigyoCode		= apRequestDataMap.GetStr("strKigyoCode_InsertRecord_" & xIdx)
		xstrShokuzaiName	= apRequestDataMap.GetStr("strShokuzaiName_InsertRecord_" & xIdx)
		xstrKikaku			= apRequestDataMap.GetStr("strKikaku_InsertRecord_" & xIdx)
		xcurIrisu			= apRequestDataMap.GetCur("curIrisu_InsertRecord_" & xIdx, Null)
		If xstrShokuzaiName <> "" Then
			xParameterList.Clear()
			'SQL文(存在チェック)
			xSql = "SELECT * FROM [WTN_発注代行入力_明細]"
			xSql = xSql & " WHERE [SESSIONID] = ?"
			xSql = xSql & " AND [作成日時] = ?"
			xSql = xSql & " AND [発注元仕入先食材CD] = ''"
			xSql = xSql & " AND [食材名称] = ?"
			Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
			Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
			Call xParameterList.AddVarchar(xstrShokuzaiName, 50)		'食材名称, varchar(50)
			Select Case cfIsExistData_Param(xSql, xParameterList, "asMain_InsertRecord(insertRecord_layer_ajax_insert.asp)", apstrLogName, apblnConst_DebugMode)
			Case SQL_NG
				apintResultCode = G_CON_RESULT_CODE_NG
				Set xParameterList = Nothing
				Exit Sub
			Case SQL_DATA_NONE
				'OK
				xFlg = True
			Case Else
				'SQL_SUCCESS
				ReDim Preserve aparrShokuzaiTbl(apintShokuzaiCnt)
				aparrShokuzaiTbl(apintShokuzaiCnt) = xstrShokuzaiName
				apintShokuzaiCnt = apintShokuzaiCnt + 1
				xFlg = False
			End Select
			
			If xFlg Then
				xParameterList.Clear()
				
				'明細ワークテーブルに画面入力データ、締済の実績データを登録する
				xSql = ""
				xSql = xSql & "INSERT INTO [WTN_発注代行入力_明細] "
				xSql = xSql & "([SESSIONID]"
				xSql = xSql & ",[作成日時]"
				xSql = xSql & ",[発注元仕入先CD]"
				xSql = xSql & ",[発注元仕入先食材CD]"
				xSql = xSql & ",[食材名称]"
				xSql = xSql & ",[規格]"
				xSql = xSql & ",[入数]"
				xSql = xSql & ",[企業食材CD]"
				xSql = xSql & ",[発注済数量]"
				xSql = xSql & ",[発注単位区分]"
				xSql = xSql & ",[発注先仕入先CD]"
				xSql = xSql & ",[発注先仕入先表示CD]"
				xSql = xSql & ",[発注先仕入先名称]"
				xSql = xSql & ",[直倉区分]"
				xSql = xSql & ",[実績取得フラグ]"
				xSql = xSql & ",[変更フラグ]"
				xSql = xSql & ") "
				xSql = xSql & "SELECT"
				xSql = xSql & " ? AS [SESSIONID]"
				xSql = xSql & ",? AS [作成日時]"
				Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
				Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
				xSql = xSql & ",TMP.[発注元仕入先CD]"
				xSql = xSql & ",'' AS [発注元仕入先食材CD]"
				xSql = xSql & ",? AS [食材名称]"
				xSql = xSql & ",? AS [規格]"
				xSql = xSql & ",? AS [入数]"
				xSql = xSql & ",? AS [企業食材CD]"
				Call xParameterList.AddVarchar(xstrShokuzaiName, 50)			'食材名称, varchar(50)
				Call xParameterList.AddVarchar(xstrKikaku, 20)					'規格, varchar(20)
				Call xParameterList.AddNumeric(xcurIrisu, 7, 3)					'入数, numeric(7,3)
				Call xParameterList.AddVarchar(xstrKigyoCode, 13)				'企業食材CD, varchar(13)
				xSql = xSql & ",TMP.[発注済数量]"
				xSql = xSql & ",TMP.[発注単位区分]"
				xSql = xSql & ",TMP.[発注先仕入先CD]"
				xSql = xSql & ",TMP.[発注先仕入先表示CD]"
				xSql = xSql & ",TMP.[発注先仕入先名称]"
				xSql = xSql & ",1 AS [直倉区分]"
				xSql = xSql & ",1 AS [実績取得フラグ]"
				xSql = xSql & ",1 AS [変更フラグ]"
				xSql = xSql & " FROM"
				xSql = xSql & "(SELECT"
				xSql = xSql & " ? AS 発注元仕入先CD"
				Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		'発注元仕入先CD, numeric(8, 0)
				xSql = xSql & ",[M_仕入先].[仕入先CD] AS 発注先仕入先CD"
				xSql = xSql & ",ISNULL(自社管理取引先.[取引仕入先自社管理CD], [M_仕入先].[仕入先CD]) AS 発注先仕入先表示CD"
				xSql = xSql & ",[M_仕入先].[仕入先名称] AS 発注先仕入先名称"
				xSql = xSql & ",ISNULL([N_発注F].[発注単位区分], 1) AS 発注単位区分"
				xSql = xSql & ",ISNULL(SUM([N_発注F].[発注数量]), 0) AS 発注済数量"
				xSql = xSql & " FROM [M_仕入先]"
				xSql = xSql & " LEFT JOIN [M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先] AS 自社管理取引先"
				xSql = xSql & " ON 自社管理取引先.[仕入先CD] = ?"
				xSql = xSql & " AND 自社管理取引先.[取引仕入先CD] = [M_仕入先].[仕入先CD]"
				Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		'発注元仕入先CD, numeric(8, 0)
				xSql = xSql & " LEFT JOIN [N_発注F]"
				xSql = xSql & " ON [N_発注F].[発注元仕入先CD] = ?"
				xSql = xSql & " AND [N_発注F].[発注元営業所CD] = ?"
				xSql = xSql & " AND [N_発注F].[納品先企業CD] = ?"
				xSql = xSql & " AND [N_発注F].[納品先店舗CD] = ?"
				xSql = xSql & " AND [N_発注F].[発注元受信伝票番号] = ?"
				xSql = xSql & " AND [N_発注F].[発注先仕入先CD] = ?"
				xSql = xSql & " AND [N_発注F].[締フラグ] = 1"
				xSql = xSql & " AND [N_発注F].[発注数量] <> 0"
				xSql = xSql & " AND [N_発注F].[発注元仕入先食材CD] = ''"
				xSql = xSql & " AND [N_発注F].[食材名称] = ?"
				Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		'発注元仕入先CD, numeric(8, 0)
				Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)			'発注元営業所CD, numeric(3, 0)
				Call xParameterList.AddNumeric(aplngKigyo, 8, 0)					'納品先企業CD:Numeric(8, 0)
				Call xParameterList.AddNumeric(apintTenpo, 4, 0)					'納品先店舗CD:Numeric(4, 0)
				Call xParameterList.AddVarchar(apstrHacchuMotoDenpyoNo, 18)			'発注元受信伝票番号, varchar(18)
				Call xParameterList.AddNumeric(aplngHacchuSakiShiiresaki, 8, 0)		'発注先仕入先CD, numeric(8, 0)
				Call xParameterList.AddVarchar(xstrShokuzaiName, 50)				'食材名称, varchar(50)
				xSql = xSql & " AND EXISTS "
				xSql = xSql & "(SELECT * FROM [WTN_発注代行入力_締情報]"
				xSql = xSql & " WHERE [WTN_発注代行入力_締情報].[SESSIONID] = ?"
				xSql = xSql & " AND [WTN_発注代行入力_締情報].[作成日時] = ?"
				xSql = xSql & " AND [WTN_発注代行入力_締情報].[発注先仕入先CD] = [N_発注F].[発注先仕入先CD]"
				xSql = xSql & " AND [WTN_発注代行入力_締情報].[納品日] = [N_発注F].[納品日]"
				Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
				Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
				xSql = xSql & ")"
				xSql = xSql & " WHERE [M_仕入先].[仕入先CD] = ?"
				Call xParameterList.AddNumeric(aplngHacchuSakiShiiresaki, 8, 0)		'発注先仕入先CD, numeric(8, 0)
				xSql = xSql & " GROUP BY"
				xSql = xSql & " [M_仕入先].[仕入先CD]"
				xSql = xSql & ",自社管理取引先.[取引仕入先自社管理CD]"
				xSql = xSql & ",[M_仕入先].[仕入先名称]"
				xSql = xSql & ",ISNULL([N_発注F].[発注単位区分], 1)"
				xSql = xSql & ") AS TMP"
				
				'INSERT実行
				If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "asMain_InsertRecord(insertRecord_layer_ajax_insert.asp)", apstrLogName, apblnConst_DebugMode) Then
					apintResultCode = G_CON_RESULT_CODE_NG
					Set xParameterList = Nothing
					Exit Sub
				End If
				
				apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
			End If
		End If
	Next
	
	Set xParameterList = Nothing
	
End Sub


Sub asCreateJSON_InsertRecord()
'************************************************************************
'*  関数名      : Sub asCreateJSON_InsertRecord()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xMessage
	Dim xCloseMeisai
	Dim xIdx
	
	Select Case apintResultCode
	Case G_CON_RESULT_CODE_SUCCESSFUL
		xMessage = "発注入力明細画面にコード無し食材の行を追加しました。"
		If apintShokuzaiCnt > 0 Then
			xMessage = xMessage & "<br><br>以下の食材は登録済です。"
			For xIdx = 0 To apintShokuzaiCnt - 1
				xMessage = xMessage & "<br><span class=\""RegisteredShokuzai\"">" & aparrShokuzaiTbl(xIdx) & "</span>"
			Next
		End If
		xCloseMeisai = "true"
	Case G_CON_RESULT_CODE_NO_DATA
		If apintShokuzaiCnt > 0 Then
			xMessage = xMessage & "以下の食材は登録済です。"
			For xIdx = 0 To apintShokuzaiCnt - 1
				xMessage = xMessage & "<br><span class=\""RegisteredShokuzai\"">" & aparrShokuzaiTbl(xIdx) & "</span>"
			Next
			xCloseMeisai = "false"
		Else
			xMessage = "入力が存在しません。"
			xCloseMeisai = "true"
		End If
	Case P_CON_RESULT_CODE_UNABLED
		xMessage = "選択された仕入先は指定納品日に納品を行う事はできません。"
		xCloseMeisai = "false"
	Case P_CON_RESULT_CODE_UNABLED_TENPO
		xMessage = "選択された仕入先は指定店舗に納品を行う事はできません。"
		xCloseMeisai = "false"
	Case P_CON_RESULT_CODE_SHIME_SUMI
		xMessage = "選択した発注先仕入先は締済です。"
		xCloseMeisai = "false"
	Case Else
		'"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
		xMessage = MSG_ERR001
		xCloseMeisai = "true"
	End Select
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
{
"intResultCode"     : <% = apintResultCode %>,
"blnCloseMeisai"    : <% = xCloseMeisai %>,
"strResultMessage"  : "<% = xMessage %>"
}
<%
End Sub
%>
