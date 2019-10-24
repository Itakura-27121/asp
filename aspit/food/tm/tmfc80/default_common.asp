<!-- default_common.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE
'************************************************************************
%>
<%
'************************************************************************
'*	ファイル名		: default_common.asp
'*	機能概要		: 管理区分マスタ共通処理
'*	備考			: default.aspから即INCLUDEされる
'*	更新履歴		: Rev 12.6.4  新規作成 by 高木
'************************************************************************
Dim apDataTbl()				    '管理区分データ

'検索条件保持、再検索用変数
Dim apstrSearchDispMaxCnt		'表示件数
Dim apstrSearchSelKigyoCd		'企業CD
Dim apstrSearchMasterCdFrom		'管理区分コード(FROM)
Dim apstrSearchMasterCdTo		'管理区分コード(TO)
Dim apstrSearchCdType			'指定条件(値/範囲)
Dim apstrSearchMasterNm			'管理区分名称
Dim apstrSearchNmType			'名称検索条件(曖昧検索/完全一致/前方一致/後方一致)
Dim apstrSearchRecNo			'ページ番号
Dim apstrSearchExecFlg			'検索実行ﾌﾗｸﾞ
Dim apstrSearchHoukou			'検索方向(次/前)

'管理区分データ関連定数
Const P_CON_COL_LAST			= 2 	'最終列INDEX（ReDim用）
Const P_CON_COL_MASTERCD		= 0		'管理区分コード
Const P_CON_COL_MASTERNAME		= 1		'管理区分名称


	'メイン処理
	Call asMain

Sub asMain()
'************************************************************************
'*	関数名			: Sub asMain
'*	機能概要		: メイン処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 12.6.4  新規作成 by 高木
'************************************************************************
Dim xValid
	
	'セッションの値設定
	if Not(cfSessionSet) Then
		Exit Sub
	end if
	
	'セッションチェック
	If Not(cfSessionCheck_t) Then
		Exit Sub
	End If
	
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	
	apstrUserId = CStr(SESSION("LogonID"))
	apstrKigyoCd = CStr(SESSION("WK_ComCD"))
	apstrMasterCd = CStr(Request("hidMasterCd"))
	If apstrMasterCd <> "" then
		apstrMasterCd = CInt(apstrMasterCd)
	End If
    
	apstrPhase = CStr(Request("hidPhase"))
	Select Case apstrPhase
	Case P_CON_PHASE_SEARCH
	Case P_CON_PHASE_SELECT
	Case P_CON_PHASE_NEW
	Case P_CON_PHASE_COPY
	Case P_CON_PHASE_RETRY
	Case P_CON_PHASE_DELETE
	Case P_CON_PHASE_INSERT
	Case P_CON_PHASE_UPDATE
	Case Else
		apstrPhase = P_CON_PHASE_SEARCH
	End Select
	
	'--- DB接続
	If Not(cfConnectDatabase) Then
		apstrMessage = MSG_ERR001
		'エラーログ
		Call csOutputLogTxt(err.number, "asMain(default_common.asp):" & err.Description, "Error", SESSION("PROCID"))
		Call asGotoErrorPage
		Response.End()
		Exit Sub
	End If
	
	
	'DB更新系処理
	Select Case apstrPhase
	Case P_CON_PHASE_INSERT
		'M_管理区分の登録処理
		xValid = True
		apstrMasterCd = CInt(Request("selMasterCd"))
		objConn.BeginTrans
		
		If xValid Then
			' 管理区分の存在チェック
			If afExist_Master() Then
				
				'管理区分CD「apstrMasterCd」は登録済みです
				apstrMessage = Replace(MSG_LCL_ERR001, "{0}", apstrMasterCd)
				objConn.RollbackTrans
				
				apstrPhase = P_CON_PHASE_COPY
				xValid = False
			End If
		End If
		If xValid Then
			' M_管理区分の登録
			If Not(afInsert_Master()) Then
				objConn.RollbackTrans
				Call cfCloseDatabase
				Call asGotoErrorPage
				Response.End()
				Exit Sub
			End If
			
			objConn.CommitTrans
			
			'DB切断
			Call cfCloseDatabase
			
			'登録が終了しました
			Call asMake_Html_Message(MSG_INF001, "")
			Response.End()
			Exit Sub
		End If
		
	Case P_CON_PHASE_UPDATE
		'M_管理区分の更新処理
		xValid = True
		objConn.BeginTrans
		
		If xValid Then
			' 管理区分の存在チェック
			If Not(afExist_Master()) Then
				'管理区分CD「apstrMasterCd」は、他のユーザにより<br>データが削除されています
				apstrMessage = Replace(MSG_LCL_ERR002, "{0}", apstrMasterCd)
				
				objConn.RollbackTrans
				Call cfCloseDatabase
				Call asGotoErrorPage
				Response.End()
				Exit Sub
			End If
		End If
		If xValid Then
			' M_管理区分の更新
			If Not(afUpdate_Master()) Then
				objConn.RollbackTrans
				Call cfCloseDatabase
				Call asGotoErrorPage
				Response.End()
				Exit Sub
			End If
			
			objConn.CommitTrans
			
			'DB切断
			Call cfCloseDatabase
			
			'更新が終了しました
			Call asMake_Html_Message(MSG_INF003, "")
			Response.End()
			Exit Sub
		End If
		
	Case P_CON_PHASE_DELETE
		'M_管理区分の削除処理
		xValid = True
		objConn.BeginTrans
		
		If xValid Then
			' 従業員マスタに登録の管理区分チェック
			If Not(afExist_SyainMaster()) Then
				
				objConn.RollbackTrans
				
				apstrPhase = P_CON_PHASE_SELECT
				xValid = False
			End If
		End If
		If xValid Then
			' M_管理区分の削除
			If Not(afDelete_Master()) Then
				objConn.RollbackTrans
				Call cfCloseDatabase
				Call asGotoErrorPage
				Response.End()
				Exit Sub
			End If
		
			objConn.CommitTrans
		
			'DB切断
			Call cfCloseDatabase
		
			'削除が終了しました
			Call asMake_Html_Message(MSG_INF002, "")
			Response.End()
			Exit Sub
		End If

	End Select
	
	
	'検索結果表示処理
	If apstrPhase = P_CON_PHASE_SELECT Then
		'管理区分データ取得
		If Not(afGetMasterData(apDataTbl)) Then
			Call cfCloseDatabase
			Call asGotoErrorPage
			Response.End()
			Exit Sub
		End If
	End If
	
	
	Select Case apstrPhase
	Case P_CON_PHASE_COPY
		'複写処理
		Call asCopyFromRequest(apDataTbl)
	Case P_CON_PHASE_RETRY
		'明細をRequestから取得
		Call asCopyFromRequest(apDataTbl)
		apstrPhase = P_CON_PHASE_SELECT
	End Select
	
	
	'ヘッダ表示制御
	Select Case apstrPhase
	Case P_CON_PHASE_SELECT
		'明細表示
		apblnImgDeleteVisible = True
		apblnImgCopyVisible = True
		apblnImgUpdateVisible = True
	Case P_CON_PHASE_NEW
		'新規登録
		Call asSetDefaultValue(apDataTbl)
		apblnImgInsertVisible = True
	Case P_CON_PHASE_COPY
		'複写登録
		apstrPhase = P_CON_PHASE_NEW
		apstrBkPhase = P_CON_PHASE_COPY
		apblnImgInsertVisible = True
	End Select
	
	'DB切断
	Call cfCloseDatabase
	
	'検索条件設定
	Call asSetSearchCondition
	
	'検索結果画面表示
	Call asMake_Html()
	Response.End()
	Exit Sub
	
End Sub

'******
'*----- HTMLの枠と初期ロードJavaScript処理
'******

Sub asMake_Html()
'************************************************************************
'*	関数名			: Sub asMake_Html
'*	機能概要		: HTML作成
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 12.6.4  新規作成 by 高木
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta name="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta http-equiv="Pragma" content="no-cache">
<meta http-equiv="Cache-Control" content="no-cache">
<meta http-equiv="Expires" content="0">
<%
	Call csIncludeCommonCssHtmlHeader()
	Call csIncludeCommonJavascriptHtmlHeader()
	Call csSetCookie()
	Call csGetCookie()
%>
<title><% = P_CON_TITLE %></title>
<link rel="StyleSheet" type="text/css" href="<% = TM_CSS %>">
<link rel="StyleSheet" type="text/css" href="<% = P_CON_CSS_TMFC80 %>">
<script type="text/javascript" src="<% = P_CON_JS_ECL %>"></script>
<script type="text/javascript" language="JavaScript">
</script>
</head>
<body onload="asjSearchAgainExecute('<%=Request("hidSearchClickFlg")%>');">
<div class="divHeader">
	<div class="divCommand">
		<%'コマンド用のASPファイルをインクルード%>
		<!--#INCLUDE FILE="../tmfc80/command.asp"-->
	</div>
	<div class="divTitle">
		<%'コマンド用のASPファイルをインクルード%>
		<!--#INCLUDE FILE="../tmfc80/title.asp"-->
	</div>
</div>
<div class="divMain">
<%	If apstrPhase = P_CON_PHASE_SEARCH Then %>
		<form action="default.asp" method="post" name="frmMain" id="frmMain" onsubmit="return false">
			<input type="hidden" id="hidStartMode" name="hidStartMode" value="<% = Request("hidStartMode") %>" />
			<input type="hidden" id="hidPhase" name="hidPhase" value="<% = P_CON_PHASE_SELECT %>" />
			<input type="hidden" id="hidKigyoCd" name="hidKigyoCd" />
			<input type="hidden" id="hidMasterCd" name="hidMasterCd" />
			
			<%'検索条件保持用hidden %>
			<input type="hidden" name="hidSearchDispMaxCnt"  value="<%=apstrSearchDispMaxCnt%>" />
			<input type="hidden" name="hidSearchSelKigyoCd"  value="<%=apstrSearchSelKigyoCd%>" />
			<input type="hidden" name="hidSearchMasterCdFrom" value="<%=apstrSearchMasterCdFrom%>" />
			<input type="hidden" name="hidSearchMasterCdTo"   value="<%=apstrSearchMasterCdTo%>" />
			<input type="hidden" name="hidSearchCdType"      value="<%=apstrSearchCdType%>" />
			<input type="hidden" name="hidSearchMasterNm"	 value="<%=apstrSearchMasterNm%>" />
			<input type="hidden" name="hidSearchNmType"      value="<%=apstrSearchNmType%>" />
			<input type="hidden" name="hidSearchRecNo"    id="hidSearchRecNo"	 value="<%=apstrSearchRecNo%>" />
			<input type="hidden" name="hidSearchHoukou"   id="hidSearchHoukou"	 value="<%=apstrSearchHoukou%>" />
			<input type="hidden" name="hidSearchExecFlg"  id="hidSearchExecFlg"  value="<%=apstrSearchExecFlg%>" />
			<input type="hidden" name="hidSearchClickFlg" id="hidSearchClickFlg" value="<%=Request("hidSearchClickFlg")%>" />
		</form>
<%	Else %>
		<%'メイン用のASPファイルをインクルード%>
		<!--#INCLUDE FILE="../tmfc80/meisai.asp"-->
<%	End If %>
</div>
<%'【POPUP】管理区分検索部 %>
<div id="divSearchMasterArea" class="PopupWrapper divSearchMasterArea">
	<%'管理区分検索画面（レイヤ）用のASPファイルをインクルード%>
	<!--#INCLUDE FILE="../tmfc80/search.asp"-->
</div>
<% 'ポップアップ時背景 %>
<%	Call csCommonDivHtml() %>

</body>
</html>
<%
End Sub


'******
'*----- 配列初期化関連の関数群
'******
Sub asSetDefaultValue(ByRef rListTbl())
'************************************************************************
'*	関数名			: Sub asSetDefaultValue
'*	機能概要		: 管理区分データの初期値を設定する
'*	引数			: ByRef rListTbl：管理区分データ(OUT)
'*	備考			:
'*	更新履歴		: Rev 12.6.4  新規作成 by 高木
'************************************************************************
	ReDim apDataTbl(P_CON_COL_LAST,0)
	
	apDataTbl(P_CON_COL_MASTERCD,0)		= ""	'管理区分コード
	apDataTbl(P_CON_COL_MASTERNAME,0)	= ""	'管理区分名称
	
End Sub


Sub asCopyFromRequest(ByRef rListTbl())
'************************************************************************
'*	関数名			: Sub asCopyFromRequest
'*	機能概要		: Requestパラメータを管理区分データにコピーする
'*	引数			: ByRef rListTbl：管理区分データ(OUT)
'*	備考			:
'*	更新履歴		: Rev 12.6.4  新規作成 by 高木
'************************************************************************
	ReDim apDataTbl(P_CON_COL_LAST,0)
	
	apDataTbl(P_CON_COL_MASTERCD, 0)	= CInt(Request("hidMasterCd"))
	apDataTbl(P_CON_COL_MASTERNAME, 0)	= CStr(Request("selMasterNm"))
	
End Sub

Function afExist_Master()
'************************************************************************
'*	関数名			: Function afExist_Master
'*	機能概要		: 管理区分の存在チェック
'*	引数			: なし
'*	戻り値			: True:レコードあり、False:レコードなし
'*	備考			:
'*	更新履歴		: Rev 12.6.4  新規作成 by 高木
'************************************************************************
Dim xValue
	
	afExist_Master = False
	
	If apblnDummyMode Then
		'ダミー時は処理なし
		afExist_Master = True
		Exit Function
	End If
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文作成
	xStr =""
	xStr = xStr & " SELECT 管理区分CD FROM M_管理区分"
	xStr = xStr & " WHERE 企業CD = " & apstrKigyoCd
	xStr = xStr & "   AND 管理区分CD = " & apstrMasterCd
	asOutputDebugModeSqlLogTxt("afExist_Master(default_common.asp)")
	
	'SELECT実行
	Select Case cfGetSearchData(xStr, xValue, False)
	Case SQL_NG,SQL_DATA_NONE
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select
	
	afExist_Master = True
	
End Function

Function afExist_SyainMaster()
'************************************************************************
'*	関数名			: Function afExist_SyainMaster
'*	機能概要		: 従業員マスタに登録の管理区分チェック
'*	引数			: なし
'*	戻り値			: True:レコードあり、False:レコードなし
'*	備考			:
'*	更新履歴		: Rev 12.6.4  新規作成 by 高木
'************************************************************************
Dim xValue
	
	afExist_SyainMaster = False
	
	If apblnDummyMode Then
		'ダミー時は処理なし
		afExist_SyainMaster = True
		Exit Function
	End If
	
'エラー時も次のステップへ進む
On Error Resume Next

	xStr = ""
	xStr = xStr & " SELECT COUNT(管理区分) FROM M_社員"
	xStr = xStr & " WHERE 企業CD = " & apstrKigyoCd
	xStr = xStr &	" AND"
	xStr = xStr &	" ("
	xStr = xStr & 		" 管理区分 = " & apstrMasterCd
	xStr = xStr & 		" OR 管理区分2 = " & apstrMasterCd
	xStr = xStr & 		" OR 管理区分3 = " & apstrMasterCd
	xStr = xStr & 	" )"
	asOutputDebugModeSqlLogTxt("afExist_SyainMaster(default_common.asp)")
	
	Select Case cfGetSearchData(xStr, xValue, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afExist_SyainMaster(default_common.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, apstrDetail, "Error", SESSION("PROCID"))
		Exit Function
	Case Else
		'SQL_SUCCESS,SQL_DATA_NONE
		If xValue > 0 Then
			apstrMessage = Replace(MSG_LCL_ERR003, "{0}", apstrMasterCd	)
			Exit Function
		End If
	End Select
	
	afExist_SyainMaster = True
	
End Function

Function afGetMasterData(ByRef rListTbl())
'************************************************************************
'*	関数名			: Function afGetMasterData
'*	機能概要		: 管理区分マスタデータ取得処理
'*	引数			: ByRef rListTbl：管理区分データ(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.6.4  新規作成 by 高木
'************************************************************************
Dim xListCnt
Dim xKigyoCd
Dim xCodeFrom
Dim xCodeTo
Dim xCodeType
Dim xName
	
	afGetMasterData = False
	
	If apblnDummyMode Then
		'ダミーデータ
		Erase rListTbl
		Redim Preserve rListTbl(100,0)
		rListCnt = 1
		afGetMasterData = True
		Exit Function
	End If
	
	xStr = ""
	xStr = xStr & " SELECT"
	xStr = xStr &	" 管理区分CD,"
	xStr = xStr &	" 管理区分名称"
	xStr = xStr & " FROM M_管理区分"
	xStr = xStr & " WHERE 企業CD = " & apstrKigyoCd
	xStr = xStr &	" AND 管理区分CD = " & apstrMasterCd
	asOutputDebugModeSqlLogTxt("afGetMasterData(default_common.asp)")
	
	Select Case cfMkArraySearchData(xStr, xListCnt, rListTbl, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetMasterData(default_common.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, apstrDetail, "Error", SESSION("PROCID"))
		Exit Function
	Case SQL_DATA_NONE
		'管理区分CD「apstrMasterCd」は、他のユーザによりデータが削除されています
		apstrMessage = Replace(MSG_ERR010, "{0}", apstrMasterCd)
		apstrDetail = "afGetMasterData(default_common.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, apstrDetail, "Error", SESSION("PROCID"))
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetMasterData = True
	
End Function


Function afInsert_Master()
'************************************************************************
'*	関数名			: Function afInsert_Master
'*	機能概要		: M_管理区分の登録
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.6.4  新規作成 by 高木
'************************************************************************
Dim xRecCnt
	
	afInsert_Master = False
	
	If apblnDummyMode Then
		'ダミー時は処理なし
		afInsert_Master = True
		Exit Function
	End If
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = ""
	xStr = xStr & " INSERT INTO [M_管理区分] ("
	xStr = xStr &	" [企業CD],"
	xStr = xStr &	" [管理区分CD],"
	xStr = xStr &	" [管理区分名称],"
	xStr = xStr &	" [ﾕｰｻﾞID],"
	xStr = xStr &	" [更新日付]"
	xStr = xStr & " ) VALUES ( "
	xStr = xStr & apstrKigyoCd							'<企業CD, numeric,>
	xStr = xStr & "," & apstrMasterCd					'<管理区分CD, numeric,>
	xStr = xStr & ",'" & Request("selMasterNm") & "'"	'<管理区分名称, varchar(50),>
	xStr = xStr & ",'" & SESSION("LogonID") & "'"		'<ﾕｰｻﾞID, varchar(8),>
	xStr = xStr & ",'" & cfSetDateTime() & "')"			'<更新日付, varchar(19),>
	asOutputDebugModeSqlLogTxt("afInsert_Master(default_common.asp)")
	
	'INSERT実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afInsert_Master(default_common.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, apstrDetail, "Error", SESSION("PROCID"))
		Call csInsLog(1, xStr, 0, ERR.NUMBER, ERR.DESCRIPTION, False)
		Exit Function
	End If
	
	Call csInsLog(1, xStr, xRecCnt, ERR.NUMBER, ERR.DESCRIPTION, False)
	
	afInsert_Master = True
	
End Function


Function afUpdate_Master()
'************************************************************************
'*	関数名			: Function afUpdate_Master
'*	機能概要		: M_管理区分の更新
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.6.4  新規作成 by 高木
'************************************************************************
Dim xRecCnt
	
	afUpdate_Master = False
	
	If apblnDummyMode Then
		'ダミー時は処理なし
		afUpdate_Master = True
		Exit Function
	End If
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = ""
	xStr = xStr & " UPDATE [M_管理区分] SET"
	xStr = xStr &	" [企業CD] = " & apstrKigyoCd
	xStr = xStr &	",[管理区分CD] = " & apstrMasterCd
	xStr = xStr &	",[管理区分名称] = '" & Request("selMasterNm") & "'"
	xStr = xStr &	",[ﾕｰｻﾞID] = '" & SESSION("LogonID") & "'"
	xStr = xStr &	",[更新日付] = '" & cfSetDatetime() & "'"
	xStr = xStr & " WHERE [企業CD] = " & apstrKigyoCd
	xStr = xStr &	" AND [管理区分CD] = " & apstrMasterCd
	asOutputDebugModeSqlLogTxt("afUpdate_Master(default_common.asp)")
	
	'UPDATE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afUpdate_Master(default_common.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, apstrDetail, "Error", SESSION("PROCID"))
		Call csInsLog(1, xStr, 0, ERR.NUMBER, ERR.DESCRIPTION, False)
		Exit Function
	End If
	
	Call csInsLog(1, xStr, xRecCnt, ERR.NUMBER, ERR.DESCRIPTION, False)
	
	afUpdate_Master = True
	
End Function


Function afDelete_Master()
'************************************************************************
'*	関数名			: Function afDelete_Master
'*	機能概要		: M_管理区分の削除
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.6.4  新規作成 by 高木
'************************************************************************
Dim xRecCnt
	
	afDelete_Master = False
	
	If apblnDummyMode Then
		'ダミー時は処理なし
		afDelete_Master = True
		Exit Function
	End If
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = ""
	xStr = xStr & " DELETE FROM M_管理区分"
	xStr = xStr & " WHERE 企業CD = " & apstrKigyoCd
	xStr = xStr &	" AND 管理区分CD = " & apstrMasterCd
	asOutputDebugModeSqlLogTxt("afDelete_Master(default_common.asp)")
	
	'DELETE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afDelete_Master(default_common.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, apstrDetail, "Error", SESSION("PROCID"))
		Call csInsLog(1, xStr, 0, ERR.NUMBER, ERR.DESCRIPTION, False)
		Exit Function
	End If
	
	Call csInsLog(1, xStr, xRecCnt, ERR.NUMBER, ERR.DESCRIPTION, False)
	
	afDelete_Master = True
	
End Function

Sub asSetSearchCondition()
'************************************************************************
'*	関数名			: Sub asSetSearchCondition
'*	機能概要		: 検索条件の設定
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 12.6.4  新規作成 by 高木
'************************************************************************
	
	'Requestﾊﾟﾗﾒｰﾀより検索条件を設定する
	apstrSearchDispMaxCnt	= Request("hidSearchDispMaxCnt")
	apstrSearchMasterCdFrom	= Request("hidSearchMasterCdFrom")
	apstrSearchMasterCdTo	= Request("hidSearchMasterCdTo")
	apstrSearchCdType		= Request("hidSearchCdType")
	apstrSearchMasterNm		= Request("hidSearchMasterNm")
	apstrSearchNmType		= Request("hidSearchNmType")
	apstrSearchHoukou		= Request("hidSearchHoukou")
	apstrSearchRecNo		= Request("hidSearchRecNo")
	apstrSearchExecFlg		= Request("hidSearchExecFlg")
	
	'取得値が空の場合、初期値を設定(ﾃｷｽﾄﾎﾞｯｸｽ項目除く)
	If apstrSearchDispMaxCnt = ""	Then apstrSearchDispMaxCnt	= "15"	End If
	If apstrSearchCdType	= ""	Then apstrSearchCdType		= "0"	End If
	If apstrSearchNmType	= ""	Then apstrSearchNmType		= "0"	End If
	If apstrSearchExecFlg	= ""	Then apstrSearchExecFlg		= "0"	End If
	If apstrSearchRecNo		= ""	Then apstrSearchRecNo		= "0"	End If
	If apstrSearchHoukou	= ""	Then apstrSearchHoukou		= "0"	End If
	
End Sub

%>