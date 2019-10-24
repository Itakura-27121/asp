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
'*	機能概要		: 納品先マスタ共通処理
'*	備考			: default.aspから即INCLUDEされる
'*	更新履歴		: Rev 13.1.29 新規作成 by 福岡
'*	　　　　		: Rev 13.6.22 ｾﾝﾀｰﾌｨｰ対応 by 酒匂
'************************************************************************
Dim apDataTbl()				    '納品先データ

'検索条件保持、再検索用変数
Dim apstrSearchDispMaxCnt		'表示件数
Dim apstrSearchSelKigyoCd		'企業CD
Dim apstrSearchMasterCdFrom		'納品先コード(FROM)
Dim apstrSearchMasterCdTo		'納品先コード(TO)
Dim apstrSearchCdType			'指定条件(値/範囲)
Dim apstrSearchMasterNm			'納品先名称
Dim apstrSearchNmType			'名称検索条件(曖昧検索/完全一致/前方一致/後方一致)
Dim apstrSearchCenterFee		'ｾﾝﾀｰﾌｨｰ(全て/対象/対象外)
Dim apstrSearchRecNo			'ページ番号
Dim apstrSearchExecFlg			'検索実行ﾌﾗｸﾞ
Dim apstrSearchHoukou			'検索方向(次/前)

Dim apstrSearchDispType			'表示
Dim apstrSearchTenpoCd			'店舗CD(INDEX)
Dim apstrSearchBumonCd			'部門CD(店舗CD+部門CD)

Dim apstrKitenbi				'閉店店舗用基点日

Dim apstrSearchResult			'納品先検索結果(成功:1/失敗:0)

'納品先データ関連定数
Const P_CON_COL_LAST			= 7 	'最終列INDEX（ReDim用）
Const P_CON_COL_TENPOCD			= 0		'店舗CD
Const P_CON_COL_TENPONM			= 1		'店舗名称
Const P_CON_COL_BUMONCD			= 2		'部門CD
Const P_CON_COL_BUMONNM			= 3		'部門名称
Const P_CON_COL_MASTERCD		= 4		'納品先CD
Const P_CON_COL_MASTERNAME		= 5		'納品先名称
Const P_CON_COL_ADDRESS			= 6		'納品先住所
Const P_CON_COL_CENTERFEE		= 7		'ｾﾝﾀｰﾌｨｰ


	'メイン処理
	Call asMain

Sub asMain()
'************************************************************************
'*	関数名			: Sub asMain
'*	機能概要		: メイン処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 13.1.29 新規作成 by 福岡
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
	
	apstrSearchDispType = CStr(Request("hidSearchDispType"))

	apstrTenpoCd = Request("hidTenpoCd")
	apstrBumonCd = Request("hidBumonCd")
	
	If apstrMasterCd <> "" then
		apstrMasterCd = CStr(apstrMasterCd)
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
	Case P_CON_PHASE_SEARCH_NOHIN
	Case Else
		apstrPhase = P_CON_PHASE_SEARCH
	End Select
	
	'--- DB接続
	If Not(cfConnectDatabase) Then
		apstrMessage = MSG_ERR001
		apstrPhase = P_CON_PHASE_ABORT
		Call asGotoErrorPage
		Response.End()
		Exit Sub
	End If

	'基点日取得
	If Not afGetKitenbi() Then
		apstrMessage = Replace(MSG_INF005, "{0}", "企業")
		apstrPhase = P_CON_PHASE_ABORT
		Call asGotoErrorPage
		Response.End()
		Exit Sub
	End If

	'店舗一覧をワークに登録(本部、店舗いずれの場合でも行う)
	If Not cfCheckSelectBoxMaster(0, apstrKigyoCd, apstrUserId, False) Then
		apstrMessage = Replace(MSG_INF006, "{0}", "店舗マスタ")
		apstrPhase = P_CON_PHASE_ABORT
		Call asGotoErrorPage
		Response.End()
		Exit Sub
	End If
	'店舗リストの存在チェック
	If Not cfIsExsistTenpoList(0, apstrKigyoCd, apstrUserId, 9, apstrKitenbi, False) Then
		apstrMessage = Replace(MSG_INF006, "{0}", "店舗マスタ")
		apstrPhase = P_CON_PHASE_ABORT
		Call asGotoErrorPage
		Response.End()
		Exit Sub
	End If

	'部門リストの存在チェック
	If Not cfIsExsistBumonList(0, apstrKigyoCd, 0, apstrUserId, 9, apstrKitenbi, False) Then
		apstrMessage = Replace(MSG_INF005, "{0}", "部門")
		apstrPhase = P_CON_PHASE_ABORT
		Call asGotoErrorPage
		Response.End()
		Exit Sub
	End If
	
	'DB更新系処理
	Select Case apstrPhase
	Case P_CON_PHASE_INSERT
		'新規登録機能なし
	Case P_CON_PHASE_UPDATE
		'M_納品先の更新処理
		xValid = True
		objConn.BeginTrans

		If apstrSearchDispType = P_CON_DISP_T_BUMON Or apstrSearchDispType = P_CON_DISP_T_NOHIN Then
			If xValid Then
				If Request("hidSearchResult") = "1" Then
					' M_納品先の存在チェック(存在すること)
					If Not afExist_Master() Then
				
						'納品先CD「apstrMasterCd」は、他のユーザにより<br>データが削除されています
						apstrMessage = Replace(MSG_LCL_ERR002, "{0}", apstrMasterCd)
						objConn.RollbackTrans
				
						apstrPhase = P_CON_PHASE_RETRY
						xValid = False
					End If
				Else
					' M_納品先の存在チェック(存在しないこと)
					If afExist_Master() Then
				
						'納品先CD「apstrMasterCd」は登録済みです
						apstrMessage = Replace(MSG_LCL_ERR001, "{0}", apstrMasterCd)
						objConn.RollbackTrans
				
						apstrPhase = P_CON_PHASE_RETRY
						xValid = False
					End If
				End If
			End If

			If xValid Then
				If Request("hidSearchResult") <> "1" Then
					' M_納品先の登録
					If Not(afInsert_Master()) Then
						objConn.RollbackTrans
						Call cfCloseDatabase
						Call asGotoErrorPage
						Response.End()
						Exit Sub
					End If
				End If
				' M_納品先部門関連付けの登録
				If Not(afInsert_MasterKanren()) Then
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
		Else
			If xValid Then
		
				' 納品先の存在チェック
				If Not(afExist_Master()) Then
			
					'納品先CD「apstrMasterCd」は、他のユーザにより<br>データが削除されています
					apstrMessage = Replace(MSG_LCL_ERR002, "{0}", apstrMasterCd)
				
					objConn.RollbackTrans
					Call cfCloseDatabase
					Call asGotoErrorPage
					Response.End()
					Exit Sub
				End If
			End If

			If xValid Then
		
				' M_納品先の更新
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
		End If
		
	Case P_CON_PHASE_DELETE
	
		'M_納品先の削除処理
		xValid = True
		objConn.BeginTrans

		If apstrSearchDispType = P_CON_DISP_T_BUMON Or apstrSearchDispType = P_CON_DISP_T_NOHIN Then
			If xValid Then
				' M_納品先部門関連付けの削除
				If Not(afDelete_MasterKanren()) Then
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
		Else
			If xValid Then
				' M_納品先部門関連付けの存在チェック
				If afExist_MasterKanrenDel() Then

					'納品先が部門で使用されているため、削除できません
					apstrMessage = MSG_LCL_ERR003
					objConn.RollbackTrans
				
					apstrPhase = P_CON_PHASE_RETRY
					xValid = False
				End If
			End If
			If xValid Then
				' M_納品先の削除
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
		End If
	End Select
	
	'検索結果表示処理
	If apstrPhase = P_CON_PHASE_SELECT Then
		If apstrSearchDispType = P_CON_DISP_T_BUMON Or apstrSearchDispType = P_CON_DISP_T_NOHIN Then
			'店舗・部門データ取得
			If Not(afGetTBumonData(Request("hidMasterCdFirst"), apDataTbl)) Then
				Call cfCloseDatabase
				'ユーザによりデータが削除されています。<br>検索をやり直してください
				If apstrMessage = "" Then apstrMessage = MSG_ERR002
				Call asGotoErrorPage
				Response.End()
				Exit Sub
			End If
		Else
			'納品先データ取得
			If Not(afGetMasterData(apDataTbl)) Then
				Call cfCloseDatabase
				'納品先CD「apstrMasterCd」は、他のユーザにより<br>データが削除されています
				If apstrMessage = "" Then apstrMessage = Replace(MSG_LCL_ERR002, "{0}", apstrMasterCd)
				Call asGotoErrorPage
				Response.End()
				Exit Sub
			End If
		End If
	End If
	
	
	Select Case apstrPhase
	Case P_CON_PHASE_COPY
		'複写処理なし
	Case P_CON_PHASE_RETRY
		'明細をRequestから取得
		Call asCopyFromRequest(apDataTbl)
		apstrPhase = P_CON_PHASE_SELECT
	Case P_CON_PHASE_SEARCH_NOHIN
		'明細をRequestと検索結果から取得
		If afCopyFromSearch(apDataTbl) = True Then
			apstrSearchResult = "1"
		End If
		apstrPhase = P_CON_PHASE_SELECT
	End Select
	
	
	'ヘッダ表示制御
	Select Case apstrPhase
	Case P_CON_PHASE_SELECT
		'明細表示
		If apstrSearchDispType = P_CON_DISP_T_BUMON Or apstrSearchDispType = P_CON_DISP_T_NOHIN Then
			If Request("hidMasterCdFirst") <> "" Then
				apblnImgDeleteVisible = True
			End If
		Else
			If CStr(Session("ComType")) = CON_ASPIT Then
				apblnImgDeleteVisible = True
			End If
		End If
		If apstrSearchDispType = P_CON_DISP_T_BUMON Or apstrSearchDispType = P_CON_DISP_T_NOHIN Then
			If Request("hidMasterCdFirst") = "" Then
				apblnImgUpdateVisible = True
			End If
		Else
			apblnImgUpdateVisible = True
		End If		
	Case P_CON_PHASE_NEW
		'新規登録なし
	Case P_CON_PHASE_COPY
		'複写登録なし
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
'*	更新履歴		: Rev 13.1.29 新規作成 by 福岡
'*	　　　　		: Rev 13.6.22 ｾﾝﾀｰﾌｨｰ対応 by 酒匂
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
<link rel="StyleSheet" type="text/css" href="<% = P_CON_CSS %>">
<script type="text/javascript" src="<% = P_CON_JS_ECL %>"></script>
<script type="text/javascript" language="JavaScript">
</script>
</head>
<body onload="asjSearchAgainExecute('<%=Request("hidSearchClickFlg")%>');">
<div class="divHeader">
	<div class="divCommand">
		<%'コマンド用のASPファイルをインクルード%>
		<!--#INCLUDE FILE="../tmfi60/command.asp"-->
	</div>
	<div class="divTitle">
		<%'コマンド用のASPファイルをインクルード%>
		<!--#INCLUDE FILE="../tmfi60/title.asp"-->
	</div>
</div>
<div class="divMain">
<%	If apstrPhase = P_CON_PHASE_SEARCH Then %>
		<form action="default.asp" method="post" name="frmMain" id="frmMain" onsubmit="return false">
			<input type="hidden" id="hidStartMode" name="hidStartMode" value="<% = Request("hidStartMode") %>" />
			<input type="hidden" id="hidPhase" name="hidPhase" value="<% = P_CON_PHASE_SELECT %>" />
			<input type="hidden" id="hidKigyoCd" name="hidKigyoCd" />
			<input type="hidden" id="hidTenpoCd" name="hidTenpoCd" />
			<input type="hidden" id="hidBumonCd" name="hidBumonCd" />
			<input type="hidden" id="hidMasterCd" name="hidMasterCd" />
			<input type="hidden" id="hidMasterCdFirst" name="hidMasterCdFirst" value="<% = Request("hidMasterCdFirst") %>" />
			
			<%'検索条件保持用hidden %>
			<input type="hidden" name="hidSearchDispMaxCnt"  value="<%=apstrSearchDispMaxCnt%>" />
			<input type="hidden" name="hidSearchDispType"      value="<%=apstrSearchDispType%>" />
			<input type="hidden" name="hidSearchSelKigyoCd"  value="<%=apstrSearchSelKigyoCd%>" />
			<input type="hidden" name="hidSearchMasterCdFrom" value="<%=apstrSearchMasterCdFrom%>" />
			<input type="hidden" name="hidSearchMasterCdTo"   value="<%=apstrSearchMasterCdTo%>" />
			<input type="hidden" name="hidSearchCdType"      value="<%=apstrSearchCdType%>" />
			<input type="hidden" name="hidSearchMasterNm"	 value="<%=apstrSearchMasterNm%>" />
			<input type="hidden" name="hidSearchNmType"      value="<%=apstrSearchNmType%>" />
			<input type="hidden" name="hidSearchCenterFee"      value="<%=apstrSearchCenterFee%>" />
			<input type="hidden" name="hidSearchRecNo"    id="hidSearchRecNo"	 value="<%=apstrSearchRecNo%>" />
			<input type="hidden" name="hidSearchHoukou"   id="hidSearchHoukou"	 value="<%=apstrSearchHoukou%>" />
			<input type="hidden" name="hidSearchExecFlg"  id="hidSearchExecFlg"  value="<%=apstrSearchExecFlg%>" />
			<input type="hidden" name="hidSearchClickFlg" id="hidSearchClickFlg" value="<%=Request("hidSearchClickFlg")%>" />

			<%  '店舗・部門用hidden %>
			<input type="hidden" name="hidSearchTenpoCd" value="<%=apstrSearchTenpoCd%>" />
			<input type="hidden" name="hidSearchBumonCd" value="<%=apstrSearchBumonCd%>" />
		</form>
<%	Else %>
		<%'メイン用のASPファイルをインクルード%>
		<!--#INCLUDE FILE="../tmfi60/meisai.asp"-->
<%	End If %>
</div>
<%'【POPUP】納品先検索部 %>
<div id="divSearchMasterArea" class="PopupWrapper divSearchMasterArea">
	<%'納品先検索画面（レイヤ）用のASPファイルをインクルード%>
	<!--#INCLUDE FILE="../tmfi60/search.asp"-->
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
'*	機能概要		: 納品先データの初期値を設定する
'*	引数			: ByRef rListTbl：納品先データ(OUT)
'*	備考			:
'*	更新履歴		: Rev 13.1.29 新規作成 by 福岡
'************************************************************************
	ReDim apDataTbl(P_CON_COL_LAST,0)
	
	apDataTbl(P_CON_COL_MASTERCD,0)		= ""	'納品先CD
	apDataTbl(P_CON_COL_MASTERNAME,0)	= ""	'納品先名称
	apDataTbl(P_CON_COL_ADDRESS,0)		= ""	'納品先住所
	apDataTbl(P_CON_COL_TENPOCD,0)		= 0		'店舗CD
	apDataTbl(P_CON_COL_BUMONCD,0)		= 0		'部門CD
	
End Sub


Sub asCopyFromRequest(ByRef rListTbl())
'************************************************************************
'*	関数名			: Sub asCopyFromRequest
'*	機能概要		: Requestパラメータを納品先データにコピーする
'*	引数			: ByRef rListTbl：納品先データ(OUT)
'*	備考			:
'*	更新履歴		: Rev 13.1.29 新規作成 by 福岡
'************************************************************************
	ReDim apDataTbl(P_CON_COL_LAST,0)
	
	apDataTbl(P_CON_COL_MASTERCD, 0)	= CStr(Request("hidMasterCd"))
	apDataTbl(P_CON_COL_MASTERNAME, 0)	= CStr(Request("selMasterNm"))
	apDataTbl(P_CON_COL_ADDRESS, 0)		= CStr(Request("selAddressNm"))
	apDataTbl(P_CON_COL_TENPOCD, 0)		= CStr(Request("hidTenpoCd"))
	apDataTbl(P_CON_COL_TENPONM, 0)		= CStr(Request("hidTenpoNm"))
	apDataTbl(P_CON_COL_BUMONCD, 0)		= CStr(Request("hidBumonCd"))
	apDataTbl(P_CON_COL_BUMONNM, 0)		= CStr(Request("hidBumonNm"))
	
End Sub

Function afCopyFromSearch(ByRef rListTbl())
'************************************************************************
'*	関数名			: Function afCopyFromSearch
'*	機能概要		: Requestパラメータを納品先データにコピーする
'*	引数			: ByRef rListTbl：納品先データ(OUT)
'*  戻り値　　    　: True:成功 / False:失敗
'*	備考			:
'*	更新履歴		: Rev 13.1.29 新規作成 by 福岡
'************************************************************************

	afCopyFromSearch = false
	
	ReDim apDataTbl(P_CON_COL_LAST,0)
	
	apDataTbl(P_CON_COL_MASTERCD, 0)	= CStr(Request("hidMasterCd"))
	apDataTbl(P_CON_COL_TENPOCD, 0)		= CStr(Request("hidTenpoCd"))
	apDataTbl(P_CON_COL_TENPONM, 0)		= CStr(Request("hidTenpoNm"))
	apDataTbl(P_CON_COL_BUMONCD, 0)		= CStr(Request("hidBumonCd"))
	apDataTbl(P_CON_COL_BUMONNM, 0)		= CStr(Request("hidBumonNm"))
	
	If afSearchMasterData(apDataTbl(P_CON_COL_MASTERNAME, 0),apDataTbl(P_CON_COL_ADDRESS, 0),apDataTbl(P_CON_COL_CENTERFEE, 0)) = False Then
		Exit Function
	End If

	afCopyFromSearch = true

End Function

Function afGetKitenbi()
'************************************************************************
'*  関数名　　　: Function afGetKitenbi()
'*  機能概要　　: 閉店店舗用の基点日取得処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*	更新履歴		: Rev 13.1.29 新規作成 by 福岡
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()		'決算ﾃﾞｰﾀ
Dim xKessanbi	'決算日
Dim xGatsudoFlg	'月度フラグ
Dim xGatsudo
Dim xGatsudoStart
Dim xGatsudoEnd


	afGetKitenbi = False

	'決算日を抽出
	xSql = ""
	xSql = xSql & " SELECT 決算日, 月度ﾌﾗｸﾞ "
	xSql = xSql & "   FROM M_企業 "
	xSql = xSql & "  WHERE 企業CD = " & apstrKigyoCd
	Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(Err.Number,"afGetKitenbi(kensaku.asp):" & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
			apintErrCd = P_CON_ERR_M_KIHON_NONE
			Exit Function
		Case SQL_SUCCESS
	End Select

	'決算日を求める
	xKessanbi   = Right("00" & xData(0,0) , 2)	'決算日
	xGatsudoFlg = xData(1,0)					'月度ﾌﾗｸﾞ

	'月度を検索
	Call csGetGetudo(Left(cfSetDatetime(), 10), xKessanbi, xGatsudoFlg, xGatsudo)
	'月度開始日検索
	Call csGetGetudoDate(xGatsudo, xKessanbi, xGatsudoFlg, xGatsudoStart, xGatsudoEnd)

	'基点日設定
	apstrKitenbi = xGatsudoStart

	afGetKitenbi = True

End function

Function afExist_Master()
'************************************************************************
'*	関数名			: Function afExist_Master
'*	機能概要		: M_納品先の存在チェック
'*	引数			: なし
'*	戻り値			: True:レコードあり、False:レコードなし
'*	備考			:
'*	更新履歴		: Rev 13.1.29 新規作成 by 福岡
'************************************************************************
Dim xValue
Dim xStr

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
	xStr = xStr & " SELECT 納品先CD FROM M_納品先"
	xStr = xStr & " WHERE 企業CD = " & apstrKigyoCd
	xStr = xStr & "   AND 納品先CD = '" & apstrMasterCd & "'"
	asOutputDebugModeSqlLogTxt("afExist_Master(default_common.asp)")
	
	'SELECT実行
	Select Case cfGetSearchData(xStr, xValue, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afExist_Master(default_common.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, apstrDetail, "Error", SESSION("PROCID"))
		Exit Function
	Case SQL_DATA_NONE
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select
	
	afExist_Master = True
	
End Function

Function afExist_MasterKanrenDel()
'************************************************************************
'*	関数名			: Function afExist_MasterKanrenDel
'*	機能概要		: M_納品先部門関連付けの存在チェック
'*	引数			: なし
'*	戻り値			: True:レコードあり、False:レコードなし
'*	備考			:
'*	更新履歴		: Rev 13.1.29 新規作成 by 福岡
'************************************************************************
Dim xValue
Dim xStr

	afExist_MasterKanrenDel = False
	
	If apblnDummyMode Then
		'ダミー時は処理なし
		afExist_MasterKanrenDel = True
		Exit Function
	End If
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文作成
	xStr =""
	xStr = xStr & " SELECT TOP (1) 納品先CD FROM M_納品先部門関連付け"
	xStr = xStr & " WHERE 企業CD = " & apstrKigyoCd
	xStr = xStr &	" AND 納品先CD = '" & apstrMasterCd & "'"
	asOutputDebugModeSqlLogTxt("afExist_MasterKanrenDel(default_common.asp)")
	
	'SELECT実行
	Select Case cfGetSearchData(xStr, xValue, False)
	Case SQL_NG,SQL_DATA_NONE
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select
	
	afExist_MasterKanrenDel = True
	
End Function

Function afSearchMasterData(ByRef rNohinNm, rAddressNm, rCenterFee)
'************************************************************************
'*	関数名			: Function afSearchMasterData
'*	機能概要		: 納品先マスタデータ取得処理
'*	引数			: ByRef rNohinNm  ：納品先名称(OUT)
'*	　　			: ByRef rAddressNm：納品先住所(OUT)
'*	　　			: ByRef rCenterFee：ｾﾝﾀｰﾌｨｰ対象ﾌﾗｸﾞ(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 13.1.29 新規作成 by 福岡
'*	　　　　		: Rev 13.6.22 ｾﾝﾀｰﾌｨｰ対応 by 酒匂
'************************************************************************
Dim xListTbl()
Dim xListCnt
Dim xStr
	
	afSearchMasterData = False
	
	If apblnDummyMode Then
		'ダミーデータ
		rNohinNm = ""
		rAddressNm = ""
		afSearchMasterData = True
		Exit Function
	End If
	
	xStr = ""
	xStr = xStr & " SELECT"
	xStr = xStr &	" M_納品先.納品先名称,"
	xStr = xStr &	" M_納品先.納品先住所,"
	xStr = xStr &	" M_納品先.ｾﾝﾀｰﾌｨｰ対象ﾌﾗｸﾞ"
	xStr = xStr & " FROM M_納品先"
	xStr = xStr & " WHERE M_納品先.企業CD = " & apstrKigyoCd
	xStr = xStr &	" AND M_納品先.納品先CD = '" & apstrMasterCd & "'"
	
	asOutputDebugModeSqlLogTxt("afSearchMasterData(default_common.asp)")
	
	Select Case cfMkArraySearchData(xStr, xListCnt, xListTbl, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afSearchMasterData(default_common.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, apstrDetail, "Error", SESSION("PROCID"))
		Exit Function
	Case SQL_DATA_NONE
		'検索データはありませんでした
		apstrMessage = MSG_INF007
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select

	
	rNohinNm = xListTbl(0, 0)
	rAddressNm = xListTbl(1, 0)
	rCenterFee = xListTbl(2, 0)
	
	afSearchMasterData = True
	
End Function

Function afGetMasterData(ByRef rListTbl())
'************************************************************************
'*	関数名			: Function afGetMasterData
'*	機能概要		: 納品先マスタデータ取得処理
'*	引数			: ByRef rListTbl：納品先データ(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 13.1.29 新規作成 by 福岡
'*	　　　　		: Rev 13.6.22 ｾﾝﾀｰﾌｨｰ対応 by 酒匂
'************************************************************************
Dim xListCnt
Dim xStr
	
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
	xStr = xStr &	" '',"
	xStr = xStr &	" '',"
	xStr = xStr &	" '',"
	xStr = xStr &	" '',"
	xStr = xStr &	" M_納品先.納品先CD,"
	xStr = xStr &	" M_納品先.納品先名称,"
	xStr = xStr &	" M_納品先.納品先住所,"
	xStr = xStr &	" M_納品先.ｾﾝﾀｰﾌｨｰ対象ﾌﾗｸﾞ"
	xStr = xStr & " FROM M_納品先"
	xStr = xStr & " WHERE M_納品先.企業CD = " & apstrKigyoCd
	xStr = xStr &	" AND M_納品先.納品先CD = '" & apstrMasterCd & "'"
	
	asOutputDebugModeSqlLogTxt("afGetMasterData(default_common.asp)")
	
	Select Case cfMkArraySearchData(xStr, xListCnt, rListTbl, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetMasterData(default_common.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, apstrDetail, "Error", SESSION("PROCID"))
		Exit Function
	Case SQL_DATA_NONE
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select

	afGetMasterData = True
	
End Function

Function afGetTBumonData(ByVal vNohinCd, ByRef rListTbl())
'************************************************************************
'*	関数名			: Function afGetTBumonData
'*	機能概要		: 店舗・部門データ取得処理
'*	引数			: ByVal vNohinCd：納品先CD(IN)
'*	　　			: ByRef rListTbl：店舗・部門データ(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 13.1.29 新規作成 by 福岡
'*	　　　　		: Rev 13.6.22 ｾﾝﾀｰﾌｨｰ対応 by 酒匂
'************************************************************************
Dim xListCnt
Dim xStr
	
	afGetTBumonData = False
	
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
	xStr = xStr &	" M_店舗.店舗CD,"
	xStr = xStr &	" M_店舗.店舗名称,"
	xStr = xStr &	" M_部門.部門CD,"
	xStr = xStr &	" M_部門.部門名称,"
	xStr = xStr &	" ISNULL(M_納品先.納品先CD, ''),"
	xStr = xStr &	" ISNULL(M_納品先.納品先名称, ''),"
	xStr = xStr &	" ISNULL(M_納品先.納品先住所, ''),"
	xStr = xStr &	" ISNULL(CONVERT(VARCHAR,M_納品先.ｾﾝﾀｰﾌｨｰ対象ﾌﾗｸﾞ), '')"
	xStr = xStr & " FROM M_店舗"
	xStr = xStr & "   INNER JOIN M_部門"
	xStr = xStr & "           ON M_店舗.企業CD = M_部門.企業CD"
	xStr = xStr & "          AND M_店舗.店舗CD = M_部門.店舗CD"
	xStr = xStr & "    LEFT JOIN M_納品先部門関連付け"
	xStr = xStr & "           ON M_部門.企業CD = M_納品先部門関連付け.企業CD"
	xStr = xStr & "          AND M_部門.店舗CD = M_納品先部門関連付け.店舗CD"
	xStr = xStr & "          AND M_部門.部門CD = M_納品先部門関連付け.部門CD"
	xStr = xStr & "    LEFT JOIN M_納品先"
	xStr = xStr & "           ON M_納品先部門関連付け.企業CD = M_納品先.企業CD"
	xStr = xStr & "          AND M_納品先部門関連付け.納品先CD = M_納品先.納品先CD"
	xStr = xStr & " WHERE M_部門.企業CD = " & apstrKigyoCd
	xStr = xStr &	" AND M_部門.店舗CD = " & apstrTenpoCd
	xStr = xStr &	" AND M_部門.部門CD = " & apstrBumonCd

	If vNohinCd <> "" Then
		xStr = xStr &	" AND M_納品先.納品先CD = '" & vNohinCd & "'"
	End If
	 
	asOutputDebugModeSqlLogTxt("afGetTBumonData(default_common.asp)")
	
	Select Case cfMkArraySearchData(xStr, xListCnt, rListTbl, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetTBumonData(default_common.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, apstrDetail, "Error", SESSION("PROCID"))
		Exit Function
	Case SQL_DATA_NONE
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select

	afGetTBumonData = True
	
End Function

Function afInsert_Master()
'************************************************************************
'*	関数名			: Function afInsert_Master
'*	機能概要		: M_納品先の登録
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 13.1.29 新規作成 by 福岡
'*	　　　　		: Rev 13.6.22 ｾﾝﾀｰﾌｨｰ対応 by 酒匂
'************************************************************************
Dim xRecCnt
Dim xStr
	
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
	xStr = xStr & " INSERT INTO [M_納品先] ("
	xStr = xStr &	" [企業CD],"
	xStr = xStr &	" [納品先CD],"
	xStr = xStr &	" [納品先名称],"
	xStr = xStr &	" [納品先住所],"
	xStr = xStr &	" [ｾﾝﾀｰﾌｨｰ対象ﾌﾗｸﾞ],"
	xStr = xStr &	" [ﾕｰｻﾞID],"
	xStr = xStr &	" [更新日付]"
	xStr = xStr & " ) VALUES ( "
	xStr = xStr & apstrKigyoCd							'<企業CD, numeric,>
	xStr = xStr & ",'" & apstrMasterCd & "'"			'<納品先CD, varchar(10),>
	xStr = xStr & ",'" & Request("selMasterNm") & "'"	'<納品先名称, varchar(50),>
	xStr = xStr & ",'" & Request("selAddressNm") & "'"	'<納品先住所, varchar(100),>
	xStr = xStr & ", " & Request("hidCenterFee") & ""	'<ｾﾝﾀｰﾌｨｰ対象ﾌﾗｸﾞ, numeric,>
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


Function afInsert_MasterKanren()
'************************************************************************
'*	関数名			: Function afInsert_MasterKanren
'*	機能概要		: M_納品先部門関連付けの登録
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 13.1.29 新規作成 by 福岡
'************************************************************************
Dim xRecCnt
Dim xStr
	
	afInsert_MasterKanren = False
	
	If apblnDummyMode Then
		'ダミー時は処理なし
		afInsert_MasterKanren = True
		Exit Function
	End If
	
'エラー時も次のステップへ進む
On Error Resume Next

	'SQL文
	xStr = ""
	xStr = xStr & " INSERT INTO [M_納品先部門関連付け] ("
	xStr = xStr &	" [企業CD],"
	xStr = xStr &	" [店舗CD],"
	xStr = xStr &	" [部門CD],"
	xStr = xStr &	" [納品先CD],"
	xStr = xStr &	" [ﾕｰｻﾞID],"
	xStr = xStr &	" [更新日付]"
	xStr = xStr & " ) VALUES ( "
	xStr = xStr & apstrKigyoCd								'<企業CD, numeric,>
	xStr = xStr & "," & CInt(Request("hidTenpoCd"))			'<店舗CD, numeric,>
	xStr = xStr & "," & CInt(Request("hidBumonCd"))			'<部門CD, numeric),>
	xStr = xStr & ",'" & apstrMasterCd & "'"				'<納品先CD, varchar(10),>
	xStr = xStr & ",'" & SESSION("LogonID") & "'"			'<ﾕｰｻﾞID, varchar(8),>
	xStr = xStr & ",'" & cfSetDateTime() & "')"				'<更新日付, varchar(19),>
	asOutputDebugModeSqlLogTxt("afInsert_Master(default_common.asp)")

	'INSERT実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afInsert_MasterKanren(default_common.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, apstrDetail, "Error", SESSION("PROCID"))
		Call csInsLog(1, xStr, 0, ERR.NUMBER, ERR.DESCRIPTION, False)
		Exit Function
	End If
	
	Call csInsLog(1, xStr, xRecCnt, ERR.NUMBER, ERR.DESCRIPTION, False)

	afInsert_MasterKanren = True
	
End Function

Function afUpdate_Master()
'************************************************************************
'*	関数名			: Function afUpdate_Master
'*	機能概要		: M_納品先の更新
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 13.1.29 新規作成 by 福岡
'*	　　　　		: Rev 13.6.22 ｾﾝﾀｰﾌｨｰ対応 by 酒匂
'************************************************************************
Dim xRecCnt
Dim xStr
	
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
	xStr = xStr & " UPDATE [M_納品先] SET"
	xStr = xStr &	" [企業CD] = " & apstrKigyoCd
	xStr = xStr &	",[納品先CD] = '" & apstrMasterCd & "'"
	xStr = xStr &	",[納品先名称] = '" & Request("selMasterNm") & "'"
	xStr = xStr &	",[納品先住所] = '" & Request("selAddressNm") & "'"
	xStr = xStr &	",[ｾﾝﾀｰﾌｨｰ対象ﾌﾗｸﾞ] = " & Request("hidCenterFee") & ""
	xStr = xStr &	",[ﾕｰｻﾞID] = '" & SESSION("LogonID") & "'"
	xStr = xStr &	",[更新日付] = '" & cfSetDatetime() & "'"
	xStr = xStr & " WHERE [企業CD] = " & apstrKigyoCd
	xStr = xStr &	" AND [納品先CD] = '" & apstrMasterCd & "'"
	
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
'*	機能概要		: M_納品先の削除
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 13.1.29 新規作成 by 福岡
'************************************************************************
Dim xRecCnt
Dim xStr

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
	xStr = xStr & " DELETE FROM M_納品先"
	xStr = xStr & " WHERE 企業CD = " & apstrKigyoCd
	xStr = xStr &	" AND 納品先CD = '" & apstrMasterCd & "'"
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

Function afDelete_MasterKanren()
'************************************************************************
'*	関数名			: Function afDelete_MasterKanren
'*	機能概要		: M_納品先部門関連付けの削除
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 13.1.29 新規作成 by 福岡
'************************************************************************
Dim xRecCnt
Dim xStr

	afDelete_MasterKanren = False
	
	If apblnDummyMode Then
		'ダミー時は処理なし
		afDelete_MasterKanren = True
		Exit Function
	End If
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = ""
	xStr = xStr & " DELETE FROM M_納品先部門関連付け"
	xStr = xStr & " WHERE 企業CD = " & apstrKigyoCd
	xStr = xStr &	" AND 店舗CD = " & Request("hidTenpoCd")
	xStr = xStr &	" AND 部門CD = " & Request("hidBumonCd")
	asOutputDebugModeSqlLogTxt("afDelete_Master(default_common.asp)")
	
	'DELETE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afDelete_MasterKanren(default_common.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, apstrDetail, "Error", SESSION("PROCID"))
		Call csInsLog(1, xStr, 0, ERR.NUMBER, ERR.DESCRIPTION, False)
		Exit Function
	End If
	
	Call csInsLog(1, xStr, xRecCnt, ERR.NUMBER, ERR.DESCRIPTION, False)
	
	afDelete_MasterKanren = True
	
End Function

Sub asSetSearchCondition()
'************************************************************************
'*	関数名			: Sub asSetSearchCondition
'*	機能概要		: 検索条件の設定
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 13.1.29 新規作成 by 福岡
'*	　　　　		: Rev 13.6.22 ｾﾝﾀｰﾌｨｰ対応 by 酒匂
'************************************************************************
	
	'Requestﾊﾟﾗﾒｰﾀより検索条件を設定する
	apstrSearchDispMaxCnt	= Request("hidSearchDispMaxCnt")
	apstrSearchDispType		= Request("hidSearchDispType")
	apstrSearchMasterCdFrom	= Request("hidSearchMasterCdFrom")
	apstrSearchMasterCdTo	= Request("hidSearchMasterCdTo")
	apstrSearchCdType		= Request("hidSearchCdType")
	apstrSearchMasterNm		= Request("hidSearchMasterNm")
	apstrSearchNmType		= Request("hidSearchNmType")
	apstrSearchCenterFee	= Request("hidSearchCenterFee")
	apstrSearchHoukou		= Request("hidSearchHoukou")
	apstrSearchRecNo		= Request("hidSearchRecNo")
	apstrSearchExecFlg		= Request("hidSearchExecFlg")

	'店舗・部門用
	apstrSearchTenpoCd		= Request("hidSearchTenpoCd")
	apstrSearchBumonCd		= Request("hidSearchBumonCd")

	'取得値が空の場合、初期値を設定(ﾃｷｽﾄﾎﾞｯｸｽ項目除く)
	If apstrSearchDispMaxCnt = ""	Then apstrSearchDispMaxCnt	= "15"	End If
	If apstrSearchDispType = ""		Then apstrSearchDispType	= "0"	End If
	If apstrSearchCdType	= ""	Then apstrSearchCdType		= "0"	End If
	If apstrSearchNmType	= ""	Then apstrSearchNmType		= "0"	End If
	If apstrSearchCenterFee	= ""	Then apstrSearchCenterFee	= "9"	End If
	If apstrSearchExecFlg	= ""	Then apstrSearchExecFlg		= "0"	End If
	If apstrSearchRecNo		= ""	Then apstrSearchRecNo		= "0"	End If
	If apstrSearchHoukou	= ""	Then apstrSearchHoukou		= "0"	End If
	
End Sub

%>