<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	Dim apdateTargetDateFrom		'対象日付(From)
	Dim apdateTargetDateTo			'対象日付(To)
	Dim aparrDownloadPatternTbl()   'ダウンロードパターンリスト
	Dim aparrDownloadPatternCnt     'ダウンロードパターンリスト数
	Dim apSearchConfigListTbl()		'検索条件設定リスト
	Dim apSearchConfigListFlg		'検索条件設定存在フラグ		
	Dim apintPatternCd              'ﾊﾟﾀｰﾝCD
	Dim apintPatternCd_Idx			'ﾀﾞｳﾝﾛｰﾄﾞﾊﾟﾀｰﾝｾﾚｸﾀindex
	Dim apintTanaoroshiJisshiKbn	'棚卸実施区分
	Dim aparrZaikoControlTbl()		'在庫ｺﾝﾄﾛｰﾙリスト
	Dim apintZaikoControlCnt		'在庫ｺﾝﾄﾛｰﾙ取得件数
	Dim apstrMessage				'メッセージ変数
	'■変数宣言(ajax処理用)
	Dim apstrCreateDate				'作成日時
	Dim apstrSessionId              'セッションID
	
Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 14.10.22  新規作成 by 末永
'************************************************************************
	
	'--------------------------------------------------
	'【tgf460】変数初期化処理
	'--------------------------------------------------
	apdateTargetDateFrom		= cfSetDatetime()
	apdateTargetDateTo			= cfSetDatetime()

	apintPatternCd              = 0
	
	'--------------------------------------------------
	'【tgf460】セレクトボックス・検索レイヤー用
	'--------------------------------------------------
	'決算日＆月度ﾌﾗｸﾞを取得
	If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg)) Then
		apintDefault_ErrCd = 1
		Exit Sub
	End If
	
	'月度開始日を取得
	Call csGetGetudo(cfSetDatetime, apintKessanDay, apintGatsudoFlg, apstrGatsudo)
	Call csGetGetudoDate(apstrGatsudo, apintKessanDay, apintGatsudoFlg, apstrKitenDay, apstrEndDay)
	
	'表示店舗一覧のマスタテーブルをチェック
	If Not cfCheckSelectBoxMaster_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 2
		Exit Sub
	End If
	
	'企業マスタ存在チェック(ザーログイン時)
	If apintFcMode = 2 Then
    	If Not cfIsExistKigyoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, False) Then
	        apintDefault_ErrCd = 1
	        Exit Sub
	    End If
	End If
	
	'地区マスタ存在チェック
	If Not cfIsExistChikuList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, False) Then
	    apintDefault_ErrCd = 5
	    Exit Sub
	End If
	
	'業態マスタ存在チェック
	If Not cfIsExistGyotaiList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, False) Then
	    apintDefault_ErrCd = 3
	    Exit Sub
	End If
	
	'店舗マスタ存在チェック
	If Not cfIsExistTenpoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, False) Then
	    apintDefault_ErrCd = 2
	    Exit Sub
	End If
	
	'在庫基本マスタ存在チェック
	If Not afIsExistZaikoList(aplngLogonKigyoCd) Then
	    apintDefault_ErrCd = 6
	    Exit Sub
	End If	
	
	'ダウンロードパターン取得
	If Not afGetDLPatternList(aparrDownloadPatternTbl,aparrDownloadPatternCnt, 0) Then
	    apintDefault_ErrCd = 7
	    Exit Sub
	End If	
	
			
End Sub

Sub asInitialize_BackToSelect()
'************************************************************************
'*  関数名      : Function asInitialize_BackToSelect()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 14.10.22  新規作成 by 末永
'************************************************************************
	apintDataType = Cint(Request("hidDataType"))
	apintPatternCd = Request("hidPatternCd")
	apintPatternCd_Idx = Request("apintPatternCd_Idx")
	Erase apSearchConfigListTbl
	apSearchConfigListFlg = 0
	'ダウンロードパターン取得
	If Not afGetDLPatternList(aparrDownloadPatternTbl,aparrDownloadPatternCnt, 1) Then
	    apintDefault_ErrCd = 99
	Else
		If aparrDownloadPatternCnt <> 0 Then
			'検索条件ワークリストの取得
			If Not(afGetWorkSearchConfigList(apSearchConfigListTbl,apSearchConfigListFlg)) Then
				apintDefault_ErrCd = 99
			End If			
		End If	

	End If
	
End Sub

Function afIsExistZaikoList(xlngLogonKigyoCd)
'************************************************************************
'*  関数名		: Function afIsExistZaikoList()
'*  機能概要	: 在庫基本マスタの存在チェック
'*  引数		: xlngLogonKigyoCd : ログオン企業CD
'*  戻り値		: True:存在する False:存在しない
'*  備考		: 
'*  更新履歴	: Rev 14.10.22 新規作成 By 末永
'************************************************************************
	Dim xSql
	Dim xFrom
	Dim xTo
	Dim xIdx
	Dim xParameterList
	afIsExistZaikoList = False
	
	Set xParameterList = New ParameterList
	xSql = ""
    xSql = xSql & "SELECT DISTINCT"
    xSql = xSql & " [棚卸実施区分]"
    xSql = xSql & ", [M_在庫ｺﾝﾄﾛｰﾙ].[企業CD]"
    xSql = xSql & ", [M_企業].[決算日]"
    xSql = xSql & ", [M_企業].[月度ﾌﾗｸﾞ]"    
	xSql = xSql & ",LEFT(CONVERT(varchar, DATEADD(month, 1, [締年月] + '/01'), 111), 10)"    
	xSql = xSql & ", '' AS 開始日"
	xSql = xSql & ", '' AS 終了日"       
    xSql = xSql & " FROM [M_在庫ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN M_企業"
    xSql = xSql & " ON M_企業.企業CD = [M_在庫ｺﾝﾄﾛｰﾙ].[企業CD]"
    xSql = xSql & " INNER JOIN "
    xSql = xSql & "("
    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, "0", "0", xParameterList)
    xSql = xSql & ") AS WK_店舗"
    xSql = xSql & " ON WK_店舗.企業CD = [M_在庫ｺﾝﾄﾛｰﾙ].[企業CD]"
    xSql = xSql & " WHERE IsNull([締年月], '') <> ''"
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apintZaikoControlCnt, aparrZaikoControlTbl, "afIsExistZaikoList(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
		Case SQL_NG
			Exit Function
		Case SQL_DATA_NONE
			Exit Function
		Case SQL_SUCCESS
			apintTanaoroshiJisshiKbn = CInt(aparrZaikoControlTbl(0, 0))
			'在庫回転期間From,To日を取得
            For xIdx = 0 To UBound(aparrZaikoControlTbl,2)
				Call csGetGetudoDate(aparrZaikoControlTbl(4, xIdx), aparrZaikoControlTbl(2, xIdx), aparrZaikoControlTbl(3, xIdx), xFrom, "")
				Call csGetGetudoDate(Format(dateadd("m", 1, aparrZaikoControlTbl(4, xIdx)),"yyyy/mm/dd"), aparrZaikoControlTbl(2, xIdx), aparrZaikoControlTbl(3, xIdx), "", xTo)
				aparrZaikoControlTbl(5, xIdx) = xFrom
				aparrZaikoControlTbl(6, xIdx) = xTo
			Next			
			afIsExistZaikoList = True
	End Select
	
End Function

Function afGetDLPatternList(ByRef rListTbl(), ByRef rListCnt, ByVal rGetConfig)
'************************************************************************
'*	関数名			: Function afGetDLPatternList
'*	機能概要		: パターンリストの取得処理
'*	引数			: ByRef rListTbl        ：リストデータ(OUT)
'*					: ByRef rListCnt        ：検索結果レコード数(OUT)
'*					: ByVal rGetConfig		：パターンリスト取得設定 0:全取得 1:選択データ種別のみ 2:履歴存在パターンのみ
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'************************************************************************
	
	Dim xParameterList
	afGetDLPatternList = False
	Set xParameterList = New ParameterList
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " ﾊﾟﾀｰﾝCD"
	xStr = xStr & ",ﾊﾟﾀｰﾝ名称"
	xStr = xStr & ",DLﾌｧｲﾙ名"
	xStr = xStr & ",圧縮形式"
	xStr = xStr & ",ﾚｼﾋﾟ展開区分"
	xStr = xStr & " FROM M_在庫DLﾊﾟﾀｰﾝ"
	xStr = xStr & " WHERE 企業CD IN(0,?) "
	xStr = xStr & " AND 店舗CD IN (0,?) "
	xStr = xStr & " AND 特定ﾕｰｻﾞID IN ('',?) "
	xStr = xStr & " AND 機能区分 IN (9,?)"
	xStr = xStr & " AND 画面表示ﾌﾗｸﾞ = 1"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)   '企業CD
    Call xParameterList.AddNumeric(aplngLogonTenpoCd,4,0)   '店舗CD
    Call xParameterList.AddVarChar(apstrLogonUserId,8)      '特定ﾕｰｻﾞID
	Call xParameterList.AddNumeric(Right(Session("PROCID"),1),1,0)  '機能区分
	If rGetConfig = 1 Then
		xStr = xStr & " AND ﾃﾞｰﾀ種別 = ?"
		Call xParameterList.AddNumeric(apintDataType,1,0)   'ﾃﾞｰﾀ種別
    ElseIf rGetConfig = 2 Then
        xStr = xStr & " AND EXISTS ( "
        xStr = xStr & " SELECT * FROM L_在庫DL定期出力結果 "
        xStr = xStr & " WHERE L_在庫DL定期出力結果.ﾊﾟﾀｰﾝCD = M_在庫DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD) "
    End If
	xStr = xStr & " ORDER BY"
	xStr = xStr & " ﾊﾟﾀｰﾝCD"
	
	Select Case cfMkArraySearchData_Param(xStr, xParameterList, rListCnt, rListTbl, "afIsExistZaikoList(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		Exit Function
	Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetDLPatternList = True
	
End Function

Function afInsertWorkPatternSearchData()
'************************************************************************
'*	関数名			: Function afInsertWorkPatternSearchData
'*	機能概要		: 入力された検索条件のワークテーブル登録処理
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'*                  : Rev 23.7.31   V2A9-482 棚卸関連機能の改修（s-1172）※２次着手分 by 山下
'************************************************************************
    Dim xParameterList
    Dim xRcdCount
    Dim xIdx
    Dim xDataType
    Dim xSelChiku
	Dim xTemp
	Dim xKigyoCdTbl()
	Dim xShokuzaiDaiBunruiTbl()
	Dim xShokuzaiChuBunruiTbl()
	Dim xShokuzaiDaiBunruiList
	Dim xShokuzaiChuBunruiList
	    	
	afInsertWorkPatternSearchData = False

	If Request("hidCreateDate") = Empty Then
		apstrCreateDate = cfSetDateTime()
	Else
		apstrCreateDate = Request("hidCreateDate")
	End If
	'ワークテーブル事前削除(検索条件)
	If Not(afDeleteSearchConfig) Then
		Exit Function
	End If

	'WG_在庫DL_検索条件登録処理
	Set xParameterList = New ParameterList
	xStr = ""
	xStr = xStr & " INSERT INTO [WG_在庫DL_検索条件] ("	
	xStr = xStr & " [SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[サーバー名]"
	xStr = xStr & ",[ﾊﾟﾀｰﾝCD]"
	If Request("hidStep") = 0 Then
		xStr = xStr & ",[検索実行ﾕｰｻﾞ企業CD]"
		xStr = xStr & ",[検索実行ﾕｰｻﾞID]"
		xStr = xStr & ",[機能区分]"
		xStr = xStr & ",[DLﾌｧｲﾙ名]"
		xStr = xStr & ",[圧縮形式]"
		xStr = xStr & ",[ﾚｼﾋﾟ展開区分]"
		xStr = xStr & ",[対象期間区分]"
	End If
	xStr = xStr & ",[対象期間From]"
	xStr = xStr & ",[対象期間To]"	
	xStr = xStr & ",[対象企業CD]"
	xStr = xStr & ",[対象店舗CD]"
	xStr = xStr & ",[店舗条件反転フラグ_通常]"
	xStr = xStr & ",[店舗条件反転フラグ_振替元]"
	xStr = xStr & ",[店舗条件反転フラグ_振替先]"
	xStr = xStr & ",[振替区分]"
	xStr = xStr & ",[廃棄区分]"
	xStr = xStr & ",[メニューコード区分]"
	xStr = xStr & ",[メニューコードFrom]"
	xStr = xStr & ",[メニューコードTo]"
	xStr = xStr & ",[メニュー名称]"
	xStr = xStr & ",[食材抽出対象区分]"
	xStr = xStr & ",[食材コード区分]"
	xStr = xStr & ",[食材コードFrom]"
	xStr = xStr & ",[食材コードTo]"
	xStr = xStr & ",[食材名称]"
	xStr = xStr & ",[半製品区分]"
	xStr = xStr & ",[実績ゼロデータ除外フラグ]"
	xStr = xStr & ") VALUES ("
	xStr = xStr & " '" & Session.SessionID & "'"
	xStr = xStr & ",'" & apstrCreateDate & "'"
	xStr = xStr & ",'" & cfGetServerName() & "'"
	xStr = xStr & ", " & cfNullToZero(Request("selDownLoadPattern"))	
	If Request("hidStep") = 0 Then
		xStr = xStr & ", " & aplngLogonKigyoCd
		xStr = xStr & ",'" & apstrLogonUserId & "'"
		xStr = xStr & ", " & Right(SESSION("PROCID"),1)
		xStr = xStr & ",'" & cfNullToDefault(Request("txtDLFileName"),Request("txtDefaultDLFileName")) & "'"
		xStr = xStr & ", " & cfNullToZero(Request("rdoPressFormat"))
		xStr = xStr & ", " & cfNullToZero(Request("rdoOpenRecipe"))
		If cfNullToZero(Request("rdoDateMode")) = 3 Then
			xStr = xStr & ", " & 2
		Else
			xStr = xStr & ", " & cfNullToZero(Request("rdoDateMode"))
		End If
	End If
	xStr = xStr & ",'" & cfNullToDefault(Request("hidDLTargetDateFrom"),"") & "'"
	xStr = xStr & ",'" & cfNullToDefault(Request("hidDLTargetDateTo"),Request("hidDLTargetDateFrom")) & "'"
	If ((apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER) And Trim(Session("wk_ComType")) = CON_HONBU) Or apintFcMode = G_CON_FC_MODE_SVR Then
		xStr = xStr & "," & cfNullToZero(Request("selKigyo"))
	Else
		xStr = xStr & ",0"
	End If
	If Trim(Session("wk_ComType")) = CON_TENPO Then
		xStr = xStr & "," & aplngLogonTenpoCd		
	Else
		xStr = xStr & ",0"
	End If
	xStr = xStr & "," & cfNullToZero(Request("chkSelectTenpo_Reverse"))
	xStr = xStr & "," & cfNullToZero(Request("chkSelectMotoTenpo_Reverse"))
	xStr = xStr & "," & cfNullToZero(Request("chkSelectSakiTenpo_Reverse"))		
	xStr = xStr & "," & cfNullToZero(Request("FurikaeKubun"))	
	xStr = xStr & "," & cfNullToZero(Request("HaikiKubun"))	
	If cfNullToDefault(Request("txtMenuCodeFrom"),"") = "" And cfNullToDefault(Request("txtMenuCodeTo"),"") = "" _
		And cfNullToDefault(Request("txtMenuCodeMulti"),"") = "" And cfNullToDefault(Request("txtMenuName"),"") = "" Then
		xStr = xStr & ",0"
	Else
		xStr = xStr & "," & cfNullToZero(Request("rdoMenuCodeSitei"))
	End If
	xStr = xStr & ",'" & cfNullToDefault(Request("txtMenuCodeFrom"),"") & "'"	
	xStr = xStr & ",'" & cfNullToDefault(Request("txtMenuCodeTo"),"") & "'"
	xStr = xStr & ",'" & cfNullToDefault(Request("txtMenuName"),"") & "'"
	xStr = xStr & ", " & cfNullToZero(Request("rdoOpenRecipeChk"))	
	If cfNullToDefault(Request("txtShokuzaiCodeFrom"),"") = "" And cfNullToDefault(Request("txtShokuzaiCodeTo"),"") = "" And cfNullToDefault(Request("txtShokuzaiCodeMulti"),"") = "" _
		And cfNullToZero(Request("rdoHanSeihinKubun")) = 0 And cfNullToDefault(Request("txtShokuzaiName"),"") = "" Then
		xStr = xStr & ",0"
	Else
		xStr = xStr & ", " & cfNullToZero(Request("rdoShokuzaiCodeSitei"))	
	End If
	xStr = xStr & ",'" & cfNullToDefault(Request("txtShokuzaiCodeFrom"),"") & "'"	
	xStr = xStr & ",'" & cfNullToDefault(Request("txtShokuzaiCodeTo"),"") & "'"
	xStr = xStr & ",'" & cfNullToDefault(Request("txtShokuzaiName"),"") & "'"
	xStr = xStr & ", " & cfNullToZero(Request("rdoHanSeihinKubun")) 
    If cfNullToZero(Request("chkSelectJissekizero_except")) = "false" Then
		xStr = xStr & ",  1 "
    Else
		xStr = xStr & ", " & cfNullToZero(Request("chkSelectJissekizero_except"))	
    End If
	xStr = xStr & ")"
	
    'INSERT実行
    If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afDeletePatternInfoData(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apstrMessage = MSG_ERR001
	    Set xParameterList = Nothing
	    Exit Function
    End If
    Set xParameterList = Nothing  
	xDataType = Cint(Request("hidDataType"))
	If xDataType <> P_CON_DATA_MODE_FURIKAE Then
		If Trim(Session("wk_ComType")) <> CON_TENPO Then
			'WG_在庫DL_検索条件_選択地区登録処理
			If Not(afInsertWorkChikuSelect(0,Request("selChiku"))) Then
				Exit Function
			End If 
			'WG_在庫DL_検索条件_選択業態登録処理
			If Not(afInsertWorkGyotaiSelect(0,Request("selGyotai"))) Then
				Exit Function
			End If 
			'WG_在庫DL_検索条件_選択店舗登録処理
			If Not(afInsertWorkTenpoSelect(0,Request("selTenpo"))) Then
				Exit Function
			End If 			
		End If
		'WG_在庫DL_検索条件_選択部門登録処理
		If Not(afInsertWorkBumonSelect(0,Request("selBumon"))) Then
			Exit Function
		End If 		

	Else
		'WG_在庫DL_検索条件_選択地区(振替元)登録処理
		If Not(afInsertWorkChikuSelect(1,Request("selMotoChiku"))) Then
			Exit Function
		End If 
		'WG_在庫DL_検索条件_選択地区(振替先)登録処理
		If Not(afInsertWorkChikuSelect(2,Request("selSakiChiku"))) Then
			Exit Function
		End If 		
		'WG_在庫DL_検索条件_選択業態(振替元)登録処理
		If Not(afInsertWorkGyotaiSelect(1,Request("selMotoGyotai"))) Then
			Exit Function
		End If 		
		'WG_在庫DL_検索条件_選択業態(振替先)登録処理
		If Not(afInsertWorkGyotaiSelect(2,Request("selSakiGyotai"))) Then
			Exit Function
		End If 		
		'WG_在庫DL_検索条件_選択店舗(振替元)登録処理
		If Not(afInsertWorkTenpoSelect(1,Request("selMotoTenpo"))) Then
			Exit Function
		End If 			
		'WG_在庫DL_検索条件_選択店舗(振替先)登録処理
		If Not(afInsertWorkTenpoSelect(2,Request("selSakiTenpo"))) Then
			Exit Function
		End If 		
		'WG_在庫DL_検索条件_選択部門(振替元)登録処理
		If Not(afInsertWorkBumonSelect(1,Request("selMotoBumon"))) Then
			Exit Function
		End If 		
		'WG_在庫DL_検索条件_選択部門(振替先)登録処理
		If Not(afInsertWorkBumonSelect(2,Request("selSakiBumon"))) Then
			Exit Function
		End If 		
		'WG_在庫DL_検索条件_選択科目(振替元)登録処理
		If Not(afInsertWorkKamokuSelect(1,Request("selMotoKamoku"))) Then
			Exit Function
		End If 		
		'WG_在庫DL_検索条件_選択科目(振替先)登録処理
		If Not(afInsertWorkKamokuSelect(2,Request("selSakiKamoku"))) Then
			Exit Function
		End If 		
	End If
	If xDataType = P_CON_DATA_MODE_FURIKAE Or xDataType = P_CON_DATA_MODE_HAIKI Or xDataType = P_CON_DATA_MODE_URIAGE Then
		'WG_在庫DL_検索条件_選択メニューグループ登録処理
		If Not(afInsertWorkMenuGroupSelect(Request("selMenuGroup"))) Then
			Exit Function
		End If 		
		'WG_在庫DL_検索条件_選択メニュー部門登録処理
		If Not(afInsertWorkMenuBumonSelect(Request("selMenuBumon"))) Then
			Exit Function
		End If 					
		'WG_在庫DL_検索条件_選択メニュー分類1登録処理
		If Not(afInsertWorkMenuBunruiSelect(1,Request("idMenuBunrui1Selector"))) Then
			Exit Function
		End If 		
		'WG_在庫DL_検索条件_選択メニュー分類2登録処理
		If Not(afInsertWorkMenuBunruiSelect(2,Request("idMenuBunrui2Selector"))) Then
			Exit Function
		End If 		
	End If
	'WG_在庫DL_検索条件_選択大分類登録処理
	If Not(afInsertWorkShokuzaiDaiBunruiSelect(Request("idDaiChuBunruiSelector"))) Then
		Exit Function
	End If 		
	'WG_在庫DL_検索条件_選択中分類登録処理
	If Not(afInsertWorkShokuzaiChuBunruiSelect(Request("idDaiChuBunruiSelector"))) Then
		Exit Function
	End If 		


	
	If Request("rdoMenuCodeSitei") = "2" Then
		'入力メニューコード登録処理
		If Not(afInsertWorkShokuzaiCode(1,Request("txtMenuCodeMulti"))) Then
			Exit Function
		End If
	End If

	If Request("rdoShokuzaiCodeSitei") = "2" Then
		'入力食材コード登録処理
		If Not(afInsertWorkShokuzaiCode(2,Request("txtShokuzaiCodeMulti"))) Then
			Exit Function
		End If
	End If
    	
	afInsertWorkPatternSearchData = True
	
End Function

Function afInsertWorkChikuSelect(vHoukou,vChikuCdList)
'************************************************************************
'*	関数名			: Function afInsertWorkChikuSelect
'*	機能概要		: 検索条件_選択地区ワークテーブル登録
'*	引数			: vHoukou	: 振替方向区分
'*					: vChikuList: 地区CDリスト
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'************************************************************************
	Dim xIdx
	Dim xRcdCount
	Dim xParameterList
	Dim xChikuTbl
	afInsertWorkChikuSelect = False
	
	xChikuTbl = Split(vChikuCdList,",",-1,1)
	If xChikuTbl(0) = "0" Then
		afInsertWorkChikuSelect = True
		Exit Function
	End If 
	
	Set xParameterList = New ParameterList
	
	For xIdx = 0 To UBound(xChikuTbl,1)
		xStr = "INSERT INTO [WG_在庫DL_検索条件_選択地区]("
		xStr = xStr & " [SESSIONID]"
		xStr = xStr & ",[作成日時]"
		xStr = xStr & ",[サーバー名]"
		xStr = xStr & ",[振替方向区分]"
		xStr = xStr & ",[選択企業CD]"
		xStr = xStr & ",[選択地区CD]"
		xStr = xStr & ") VALUES ( "
		xStr = xStr & " '" & Session.SessionID & "'"
		xStr = xStr & ",'" & apstrCreateDate & "'"
		xStr = xStr & ",'" & cfGetServerName() & "'"
		xStr = xStr & ", " & vHoukou
		xStr = xStr & ", " & Left(Trim(xChikuTbl(xIdx)),8)
		xStr = xStr & ", " & Right(Trim(xChikuTbl(xIdx)),4)
		xStr = xStr & ")"

		'INSERT実行
		If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertWorkChikuSelect(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			apstrMessage = MSG_ERR001		
			Set xParameterList = Nothing
			Exit Function
		End If
    Next
    Set xParameterList = Nothing  	
	
	afInsertWorkChikuSelect = True

End Function

Function afInsertWorkGyotaiSelect(vHoukou,vGyotaiCdList)
'************************************************************************
'*	関数名			: Function afInsertWorkGyotaiSelect
'*	機能概要		: 検索条件_選択業態ワークテーブル登録
'*	引数			: vHoukou	: 振替方向区分
'*					: vGyotaiList: 業態CDリスト
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'************************************************************************
	Dim xIdx
	Dim xRcdCount
	Dim xParameterList
	Dim xGyotaiTbl
	afInsertWorkGyotaiSelect = False
	
	xGyotaiTbl = Split(vGyotaiCdList,",",-1,1)
	If xGyotaiTbl(0) = "0" Then
		afInsertWorkGyotaiSelect = True
		Exit Function
	End If 
	
	Set xParameterList = New ParameterList
	
	For xIdx = 0 To UBound(xGyotaiTbl,1)
		xStr = "INSERT INTO [WG_在庫DL_検索条件_選択業態]("
		xStr = xStr & " [SESSIONID]"
		xStr = xStr & ",[作成日時]"
		xStr = xStr & ",[サーバー名]"
		xStr = xStr & ",[振替方向区分]"
		xStr = xStr & ",[選択企業CD]"
		xStr = xStr & ",[選択業態CD]"
		xStr = xStr & ") VALUES ( "
		xStr = xStr & " '" & Session.SessionID & "'"
		xStr = xStr & ",'" & apstrCreateDate & "'"
		xStr = xStr & ",'" & cfGetServerName() & "'"
		xStr = xStr & ", " & vHoukou
		xStr = xStr & ", " & Left(Trim(xGyotaiTbl(xIdx)),8)
		xStr = xStr & ", " & Right(Trim(xGyotaiTbl(xIdx)),4)
		xStr = xStr & ")"

		'INSERT実行
		If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertWorkGyotaiSelect(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			apstrMessage = MSG_ERR001		
			Set xParameterList = Nothing
			Exit Function
		End If
    Next
    Set xParameterList = Nothing  	  	
	
	afInsertWorkGyotaiSelect = True

End Function

Function afInsertWorkTenpoSelect(vHoukou,vTenpoIdxList)
'************************************************************************
'*	関数名			: Function afInsertWorkTenpoSelect
'*	機能概要		: 検索条件_選択店舗ワークテーブル登録
'*	引数			: vHoukou	: 振替方向区分
'*					: vTenpoList: 店舗CDリスト
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'************************************************************************
	Dim xRcdCount
	Dim xParameterList
	
	afInsertWorkTenpoSelect = False

	If Left(vTenpoIdxList,1) = "0" Then
		afInsertWorkTenpoSelect = True
		Exit Function
	End If
		
	Set xParameterList = New ParameterList
	xStr = "INSERT INTO [WG_在庫DL_検索条件_選択店舗]("
	xStr = xStr & " [SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[サーバー名]"
	xStr = xStr & ",[振替方向区分]"
	xStr = xStr & ",[選択企業CD]"
	xStr = xStr & ",[選択店舗CD]"
	xStr = xStr & ") SELECT DISTINCT"
	xStr = xStr & " '" & Session.SessionID & "'"
	xStr = xStr & ",'" & apstrCreateDate & "'"
	xStr = xStr & ",'" & cfGetServerName() & "'"
	xStr = xStr & ", " & vHoukou
	xStr = xStr & ",[表示企業CD]"
	xStr = xStr & ",[表示店舗CD]"
	If Cint(Right(Session("PROCID"),1)) = G_CON_FC_MODE_NORMAL Then
		xStr = xStr & " FROM [MT_店舗選択表示]"
	ElseIf Cint(Right(Session("PROCID"),1)) = G_CON_FC_MODE_SEE Then
		xStr = xStr & " FROM [MT_店舗選択表示_See]"
	ElseIf Cint(Right(Session("PROCID"),1)) = G_CON_FC_MODE_SER Then
		xStr = xStr & " FROM [MT_店舗選択表示_Sor]"
	ElseIf Cint(Right(Session("PROCID"),1)) = G_CON_FC_MODE_SVR Then
		xStr = xStr & " FROM [MT_店舗選択表示_Svr]"
	End If
	xStr = xStr & " WHERE ﾛｸﾞｵﾝ企業CD =" & aplngLogonKigyoCd
	xStr = xStr & " AND 表示順 IN(" & vTenpoIdxList & ")"		
    'INSERT実行
    If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertWorkTenpoSelect(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apstrMessage = MSG_ERR001
	    Set xParameterList = Nothing
	    Exit Function
    End If
    Set xParameterList = Nothing  	
	
	afInsertWorkTenpoSelect = True

End Function

Function afInsertWorkBumonSelect(vHoukou,vBumonCdList)
'************************************************************************
'*	関数名			: Function afInsertWorkBumonSelect
'*	機能概要		: 検索条件_選択部門ワークテーブル登録
'*	引数			: vHoukou	: 振替方向区分
'*					: vBumonList: 部門CDリスト
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'************************************************************************
	Dim xIdx
	Dim xRcdCount
	Dim xParameterList
	Dim xBumonTbl
	Dim xTenpoList
	afInsertWorkBumonSelect = False
	
	xBumonTbl = Split(vBumonCdList,",",-1,1)
	If xBumonTbl(0) = "0" Then
		afInsertWorkBumonSelect = True
		Exit Function
	End If
	If vHoukou = 0 Then
		xTenpoList = Request("selTenpo")
	ElseIf vHoukou = 1 Then
		xTenpoList = Request("selMotoTenpo")
	ElseIf vHoukou = 2 Then
		xTenpoList = Request("selSakiTenpo")
	End If
	For xIdx = 0 To UBound(xBumonTbl,1)
		Set xParameterList = New ParameterList
		xStr = "INSERT INTO [WG_在庫DL_検索条件_選択部門]("
		xStr = xStr & " [SESSIONID]"
		xStr = xStr & ",[作成日時]"
		xStr = xStr & ",[サーバー名]"
		xStr = xStr & ",[振替方向区分]"
		xStr = xStr & ",[選択企業CD]"
		xStr = xStr & ",[選択店舗CD]"
		xStr = xStr & ",[選択部門CD]"
		xStr = xStr & ") SELECT "
		xStr = xStr & " '" & Session.SessionID & "'"
		xStr = xStr & ",'" & apstrCreateDate & "'"
		xStr = xStr & ",'" & cfGetServerName() & "'"
		xStr = xStr & ", " & vHoukou
		xStr = xStr & ",[企業CD]"
		xStr = xStr & ",[店舗CD]"
		If Trim(xBumonTbl(xIdx)) = "-1" Then
			xStr = xStr & ",0"
			xStr = xStr & " FROM [M_店舗]"
			xStr = xStr & " WHERE 企業CD = ?"
			Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)       '企業CD
			If xTenpoList <> "0" Then
				xStr = xStr & " AND 店舗CD IN(" & xTenpoList & ")"	
			End If
		Else
			xStr = xStr & ",[部門CD]"
			xStr = xStr & " FROM [M_部門]"
			If Cint(Right(SESSION("PROCID"),1)) = G_CON_FC_MODE_NORMAL Then
				xStr = xStr & " WHERE 企業CD = ?"
				Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)       '企業CD
			Else
				xStr = xStr & " WHERE EXISTS "
				xStr = xStr & "(SELECT * FROM ("
				xStr = xStr & cfGetSelectedTenpoSubQuery_Param(Right(SESSION("PROCID"),1), aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, Request("selKigyo"), xTenpoList, xParameterList)
				xStr = xStr & ") AS WK_店舗"
				xStr = xStr & " WHERE WK_店舗.企業CD = [M_部門].[企業CD]"
				xStr = xStr & " AND WK_店舗.店舗CD = [M_部門].[店舗CD]"
				xStr = xStr & ")"		
			End If

			xStr = xStr & " AND 部門CD = ?"
			xStr = xStr & " AND 部門名称 = ?"		
			Call xParameterList.AddNumeric(Left(Trim(xBumonTbl(xIdx)),4),4,0)       '部門CD
			Call xParameterList.AddVarChar(Mid(Trim(xBumonTbl(xIdx)),5),50)		'部門名称		
		End If
		'INSERT実行
		If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertWorkBumonSelect(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			apstrMessage = MSG_ERR001		
			Set xParameterList = Nothing
			Exit Function
		End If
		Set xParameterList = Nothing  			
	Next


	afInsertWorkBumonSelect = True

End Function

Function afInsertWorkKamokuSelect(vHoukou,vKamokuCdList)
'************************************************************************
'*	関数名			: Function afInsertWorkKamokuSelect
'*	機能概要		: 検索条件_選択科目ワークテーブル登録
'*	引数			: vHoukou	: 振替方向区分
'*					: vKamokuList: 科目CDリスト
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'************************************************************************
	Dim xIdx
	Dim xRcdCount
	Dim xParameterList
	Dim xKamokuTbl
	afInsertWorkKamokuSelect = False
	
	xKamokuTbl = Split(vKamokuCdList,",",-1,1)
	If xKamokuTbl(0) = "0" Then
		afInsertWorkKamokuSelect = True
		Exit Function
	End If 
	
	Set xParameterList = New ParameterList
	
	For xIdx = 0 To UBound(xKamokuTbl,1)
		xStr = "INSERT INTO [WG_在庫DL_検索条件_選択科目]("
		xStr = xStr & " [SESSIONID]"
		xStr = xStr & ",[作成日時]"
		xStr = xStr & ",[サーバー名]"
		xStr = xStr & ",[振替方向区分]"
		xStr = xStr & ",[選択企業CD]"
		xStr = xStr & ",[選択科目CD]"
		xStr = xStr & ") VALUES ( "
		xStr = xStr & " '" & Session.SessionID & "'"
		xStr = xStr & ",'" & apstrCreateDate & "'"
		xStr = xStr & ",'" & cfGetServerName() & "'"
		xStr = xStr & ", " & vHoukou
		xStr = xStr & ", " & Left(Trim(xKamokuTbl(xIdx)),8)
		xStr = xStr & ", " & Right(Trim(xKamokuTbl(xIdx)),4)
		xStr = xStr & ")"

		'INSERT実行
		If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertWorkKamokuSelect(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			apstrMessage = MSG_ERR001		
			Set xParameterList = Nothing
			Exit Function
		End If
    Next
    Set xParameterList = Nothing  	
	
	afInsertWorkKamokuSelect = True

End Function

Function afInsertWorkMenuGroupSelect(vMenuGroupCdList)
'************************************************************************
'*	関数名			: Function afInsertWorkMenuGroupSelect
'*	機能概要		: 検索条件_選択メニューグループワークテーブル登録
'*	引数			: vMenuGroupList: メニューグループCDリスト
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'************************************************************************
	Dim xIdx
	Dim xRcdCount
	Dim xParameterList
	Dim xMenuGroupTbl
	Dim xTenpoList
	afInsertWorkMenuGroupSelect = False
	
	xMenuGroupTbl = Split(vMenuGroupCdList,",",-1,1)
	If xMenuGroupTbl(0) = "0" Then
		afInsertWorkMenuGroupSelect = True
		Exit Function
	End If
	If Cint(Request("hidDataType")) <> P_CON_DATA_MODE_FURIKAE Then
		xTenpoList = Request("selTenpo")
	Else
		xTenpoList = Request("selMotoTenpo")
	End If	
	For xIdx = 0 To UBound(xMenuGroupTbl,1)
		Set xParameterList = New ParameterList
		xStr = "INSERT INTO [WG_在庫DL_検索条件_選択メニューグループ]("
		xStr = xStr & " [SESSIONID]"
		xStr = xStr & ",[作成日時]"
		xStr = xStr & ",[サーバー名]"
		xStr = xStr & ",[選択企業CD]"
		xStr = xStr & ",[選択業態CD]"		
		xStr = xStr & ",[選択メニューグループCD]"
		xStr = xStr & ") SELECT "
		xStr = xStr & " '" & Session.SessionID & "'"
		xStr = xStr & ",'" & apstrCreateDate & "'"
		xStr = xStr & ",'" & cfGetServerName() & "'"
		xStr = xStr & ",[企業CD]"
		xStr = xStr & ",[業態CD]"		
		xStr = xStr & ",[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD]"
		xStr = xStr & " FROM [M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ]"
		If Cint(Right(SESSION("PROCID"),1)) = G_CON_FC_MODE_NORMAL Then
			xStr = xStr & " WHERE 企業CD = ?"
			Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)       '企業CD
		Else
			xStr = xStr & " WHERE EXISTS "
			xStr = xStr & "(SELECT * FROM ("
			xStr = xStr & cfGetSelectedTenpoSubQuery_Param(Right(SESSION("PROCID"),1), aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, Request("selKigyo"), xTenpoList, xParameterList)
			xStr = xStr & ") AS WK_店舗"
			xStr = xStr & " WHERE WK_店舗.企業CD = [M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ].[企業CD]"
			xStr = xStr & ")"		
		End If		
		xStr = xStr & " AND ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = ?"
		xStr = xStr & " AND ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 = ?"
		Call xParameterList.AddNumeric(Left(Trim(xMenuGroupTbl(xIdx)),4),4,0)       'ｸﾞﾙｰﾌﾟCD
		Call xParameterList.AddVarChar(Mid(Trim(xMenuGroupTbl(xIdx)),5),50)		'ｸﾞﾙｰﾌﾟ名称
		'INSERT実行
		If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertWorkMenuGroupSelect(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			apstrMessage = MSG_ERR001		
			Set xParameterList = Nothing
			Exit Function
		End If
		Set xParameterList = Nothing  			
	Next
	
	afInsertWorkMenuGroupSelect = True

End Function

Function afInsertWorkMenuBumonSelect(vMenuBumonCdList)
'************************************************************************
'*	関数名			: Function afInsertWorkMenuBumonSelect
'*	機能概要		: 検索条件_選択メニュー部門ワークテーブル登録
'*	引数			: vMenuBumonList: メニュー部門CDリスト
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'************************************************************************
	Dim xIdx
	Dim xRcdCount
	Dim xParameterList
	Dim xMenuBumonTbl
	Dim xTenpoList
	afInsertWorkMenuBumonSelect = False
	
	xMenuBumonTbl = Split(vMenuBumonCdList,",",-1,1)
	If xMenuBumonTbl(0) = "0" Then
		afInsertWorkMenuBumonSelect = True
		Exit Function
	End If
	If Cint(Request("hidDataType")) <> P_CON_DATA_MODE_FURIKAE Then
		xTenpoList = Request("selTenpo")
	Else
		xTenpoList = Request("selMotoTenpo")
	End If		
	For xIdx = 0 To UBound(xMenuBumonTbl,1)
		Set xParameterList = New ParameterList
		'部門CDと部門名称から業態CDを取得
		
		xStr = "INSERT INTO [WG_在庫DL_検索条件_選択メニュー部門]("
		xStr = xStr & " [SESSIONID]"
		xStr = xStr & ",[作成日時]"
		xStr = xStr & ",[サーバー名]"
		xStr = xStr & ",[選択企業CD]"
		xStr = xStr & ",[選択業態CD]"
		xStr = xStr & ",[選択店舗CD]"
		xStr = xStr & ",[選択メニュー部門CD]"
		xStr = xStr & ") SELECT "
		xStr = xStr & " '" & Session.SessionID & "'"
		xStr = xStr & ",'" & apstrCreateDate & "'"
		xStr = xStr & ",'" & cfGetServerName() & "'"
		xStr = xStr & ",[M_ﾒﾆｭｰ部門].[企業CD]"
		xStr = xStr & ",[M_ﾒﾆｭｰ部門].[業態CD]"
		xStr = xStr & ",0"		
		xStr = xStr & ",[M_ﾒﾆｭｰ部門].[ﾒﾆｭｰ部門CD]"
		xStr = xStr & " FROM [M_ﾒﾆｭｰ部門] "
		If Cint(Right(SESSION("PROCID"),1)) = G_CON_FC_MODE_NORMAL Then
			xStr = xStr & " WHERE 企業CD = ?"
			Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)       '企業CD
		Else
			xStr = xStr & " WHERE EXISTS "
			xStr = xStr & "(SELECT * FROM ("
			xStr = xStr & cfGetSelectedTenpoSubQuery_Param(Right(SESSION("PROCID"),1), aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, Request("selKigyo"), xTenpoList, xParameterList)
			xStr = xStr & ") AS WK_店舗"
			xStr = xStr & " WHERE WK_店舗.企業CD = [M_ﾒﾆｭｰ部門].[企業CD]"
			xStr = xStr & ")"		
		End If		
		xStr = xStr & " AND [M_ﾒﾆｭｰ部門].[ﾒﾆｭｰ部門CD] = ?"
		xStr = xStr & " AND [M_ﾒﾆｭｰ部門].[ﾒﾆｭｰ部門名称] = ?"
		Call xParameterList.AddNumeric(Left(Trim(xMenuBumonTbl(xIdx)),4),4,0)       '部門CD
		Call xParameterList.AddVarChar(Mid(Trim(xMenuBumonTbl(xIdx)),5),50)		'部門名称
		xStr = xStr & " UNION SELECT "
		xStr = xStr & " '" & Session.SessionID & "'"
		xStr = xStr & ",'" & apstrCreateDate & "'"
		xStr = xStr & ",'" & cfGetServerName() & "'"
		xStr = xStr & ",[M_店舗ﾒﾆｭｰ部門].[企業CD]"
		xStr = xStr & ",0"
		xStr = xStr & ",[M_店舗ﾒﾆｭｰ部門].[店舗CD]"
		xStr = xStr & ",[M_店舗ﾒﾆｭｰ部門].[ﾒﾆｭｰ部門CD]"
		xStr = xStr & " FROM [M_店舗ﾒﾆｭｰ部門] "
		If Cint(Right(SESSION("PROCID"),1)) = G_CON_FC_MODE_NORMAL Then
			xStr = xStr & " WHERE 企業CD = ?"
			Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)       '企業CD
		Else
			xStr = xStr & " WHERE EXISTS "
			xStr = xStr & "(SELECT * FROM ("
			xStr = xStr & cfGetSelectedTenpoSubQuery_Param(Right(SESSION("PROCID"),1), aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, Request("selKigyo"), xTenpoList, xParameterList)
			xStr = xStr & ") AS WK_店舗"
			xStr = xStr & " WHERE WK_店舗.企業CD = [M_店舗ﾒﾆｭｰ部門].[企業CD]"
			xStr = xStr & " AND WK_店舗.店舗CD = [M_店舗ﾒﾆｭｰ部門].[店舗CD]"
			xStr = xStr & ")"		
		End If		
		xStr = xStr & " AND [M_店舗ﾒﾆｭｰ部門].[ﾒﾆｭｰ部門CD] = ?"
		xStr = xStr & " AND [M_店舗ﾒﾆｭｰ部門].[ﾒﾆｭｰ部門名称] = ?"		
		Call xParameterList.AddNumeric(Left(Trim(xMenuBumonTbl(xIdx)),4),4,0)       '部門CD
		Call xParameterList.AddVarChar(Mid(Trim(xMenuBumonTbl(xIdx)),5),50)		'部門名称		
		'INSERT実行
		If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertWorkMenuBumonSelect(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			apstrMessage = MSG_ERR001
			Set xParameterList = Nothing
			Exit Function
		End If
		Set xParameterList = Nothing  			
	Next
	
	afInsertWorkMenuBumonSelect = True

End Function

Function afInsertWorkMenuBunruiSelect(vBunruiKbn,vMenuBunruiCdList)
'************************************************************************
'*	関数名			: Function afInsertWorkMenuBunruiSelect
'*	機能概要		: 検索条件_選択メニュー分類ワークテーブル登録
'*	引数			: vBunruiKbn	: 振替方向区分
'*					: vMenuBunruiList: メニュー分類CDリスト
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'************************************************************************
	Dim xRcdCount
	Dim xParameterList
	Dim xIdx
	Dim xMenuBunruiTbl
	afInsertWorkMenuBunruiSelect = False

	xMenuBunruiTbl = Split(vMenuBunruiCdList,",",-1,1)
	If xMenuBunruiTbl(0) = "0" Then
		afInsertWorkMenuBunruiSelect = True
		Exit Function
	End If	
	For xIdx = 0 To UBound(xMenuBunruiTbl,1)
		Set xParameterList = New ParameterList
		xStr = "INSERT INTO [WG_在庫DL_検索条件_選択メニュー分類]("
		xStr = xStr & " [SESSIONID]"
		xStr = xStr & ",[作成日時]"
		xStr = xStr & ",[サーバー名]"
		xStr = xStr & ",[選択企業CD]"
		xStr = xStr & ",[メニュー分類区分]"	
		xStr = xStr & ",[選択メニュー分類CD]"
		xStr = xStr & ") VALUES ("
		xStr = xStr & " '" & Session.SessionID & "'"
		xStr = xStr & ",'" & apstrCreateDate & "'"
		xStr = xStr & ",'" & cfGetServerName() & "'"
		xStr = xStr & ", " & Left(Trim(xMenuBunruiTbl(xIdx)), 8)
		xStr = xStr & ", " & vBunruiKbn	
		xStr = xStr & ", " & Right(Trim(xMenuBunruiTbl(xIdx)),4)
		xStr = xStr & ")"
		
		'INSERT実行
		If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertWorkMenuBunruiSelect(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			apstrMessage = MSG_ERR001
			Set xParameterList = Nothing
			Exit Function
		End If
		Set xParameterList = Nothing  	
	Next
	afInsertWorkMenuBunruiSelect = True

End Function

Function afInsertWorkShokuzaiDaiBunruiSelect(ByVal vShokuzaiBunruiCdList)
'************************************************************************
'*	関数名			: Function afInsertWorkShokuzaiDaiBunruiSelect
'*	機能概要		: 検索条件_選択大分類ワークテーブル登録
'*	引数			: vShokuzaiDaiBunruiList: 大分類CDリスト
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'************************************************************************
	Dim xRcdCount
	Dim xParameterList
	Dim xTemp
	Dim xIdx
	afInsertWorkShokuzaiDaiBunruiSelect = False
	xTemp = Split(vShokuzaiBunruiCdList,",",-1,1)
	ReDim xKigyoCdTbl(UBound(xTemp,1))
	ReDim xShokuzaiDaiBunruiTbl(UBound(xTemp,1))
	ReDim xShokuzaiChuBunruiTbl(UBound(xTemp,1))	
	For xIdx = 0 To UBound(xTemp,1)
		If xTemp(0) <> "0" Then
			xKigyoCdTbl(xIdx)			= CLng(Left(Trim(xTemp(xIdx)),8))
			xShokuzaiDaiBunruiTbl(xIdx) = CInt(Mid(Trim(xTemp(xIdx)),9,4))
			xShokuzaiChuBunruiTbl(xIdx) = CInt(Right(Trim(xTemp(xIdx)),4))
			If xShokuzaiDaiBunruiTbl(xIdx) <> 0 And xShokuzaiChuBunruiTbl(xIdx) = 0 Then
				Set xParameterList = New ParameterList
				xStr = "INSERT INTO [WG_在庫DL_検索条件_選択大分類]("
				xStr = xStr & " [SESSIONID]"
				xStr = xStr & ",[作成日時]"
				xStr = xStr & ",[サーバー名]"
				xStr = xStr & ",[選択企業CD]"
				xStr = xStr & ",[選択大分類CD]"
				xStr = xStr & ") VALUES ("
				xStr = xStr & " '" & Session.SessionID & "'"
				xStr = xStr & ",'" & apstrCreateDate & "'"
				xStr = xStr & ",'" & cfGetServerName() & "'"
				xStr = xStr & ", " & xKigyoCdTbl(xIdx)
				xStr = xStr & ", " & xShokuzaiDaiBunruiTbl(xIdx)
				xStr = xStr & ")"
				'INSERT実行
				If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertWorkShokuzaiDaiBunruiSelect(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
					apstrMessage = MSG_ERR001
					Set xParameterList = Nothing
					Exit Function
				End If
				Set xParameterList = Nothing  	
			End If		
		End If			
	Next	
	
	afInsertWorkShokuzaiDaiBunruiSelect = True

End Function

Function afInsertWorkShokuzaiChuBunruiSelect(ByVal vShokuzaiBunruiCdList)
'************************************************************************
'*	関数名			: Function afInsertWorkShokuzaiChuBunruiSelect
'*	機能概要		: 検索条件_選択中分類ワークテーブル登録
'*	引数			: vMenuBunruiList: 中分類CDリスト
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'************************************************************************
	Dim xRcdCount
	Dim xParameterList
	Dim xTemp
	Dim xIdx
	afInsertWorkShokuzaiChuBunruiSelect = False
	xTemp = Split(vShokuzaiBunruiCdList,",",-1,1)
	ReDim xKigyoCdTbl(UBound(xTemp,1))
	ReDim xShokuzaiDaiBunruiTbl(UBound(xTemp,1))
	ReDim xShokuzaiChuBunruiTbl(UBound(xTemp,1))	
	For xIdx = 0 To UBound(xTemp,1)
		If xTemp(0) <> "0" Then
			xKigyoCdTbl(xIdx)			= CLng(Left(Trim(xTemp(xIdx)),8))
			xShokuzaiDaiBunruiTbl(xIdx) = CInt(Mid(Trim(xTemp(xIdx)),9,4))
			xShokuzaiChuBunruiTbl(xIdx) = CInt(Right(Trim(xTemp(xIdx)),4))
			If xShokuzaiDaiBunruiTbl(xIdx) <> 0 And xShokuzaiChuBunruiTbl(xIdx) <> 0 Then
				Set xParameterList = New ParameterList
				xStr = "INSERT INTO [WG_在庫DL_検索条件_選択中分類]("
				xStr = xStr & " [SESSIONID]"
				xStr = xStr & ",[作成日時]"
				xStr = xStr & ",[サーバー名]"
				xStr = xStr & ",[選択企業CD]"
				xStr = xStr & ",[選択大分類CD]"
				xStr = xStr & ",[選択中分類CD]"
				xStr = xStr & ") VALUES ("
				xStr = xStr & " '" & Session.SessionID & "'"
				xStr = xStr & ",'" & apstrCreateDate & "'"
				xStr = xStr & ",'" & cfGetServerName() & "'"
				xStr = xStr & ", " & xKigyoCdTbl(xIdx)
				xStr = xStr & ", " & xShokuzaiDaiBunruiTbl(xIdx)
				xStr = xStr & ", " & xShokuzaiChuBunruiTbl(xIdx)
				xStr = xStr & ")"

				'INSERT実行
				If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertWorkShokuzaiChuBunruiSelect(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
					apstrMessage = MSG_ERR001
					Set xParameterList = Nothing
					Exit Function
				End If
				Set xParameterList = Nothing  
			End If		
		End If			
	Next	
	
	afInsertWorkShokuzaiChuBunruiSelect = True

End Function

Function afInsertWorkShokuzaiCode(ByVal vCodeKbn, ByVal vCodeList)
'************************************************************************
'*	関数名			: Function afInsertWorkShokuzaiCode
'*	機能概要		: 検索条件_入力コードワークテーブル登録
'*	引数			:
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'************************************************************************
	Dim xIdx
	Dim xParameterList
	Dim xRcdCount
	Dim xCodeTbl
	afInsertWorkShokuzaiCode = False
	
	xCodeTbl = Split(vCodeList,vbCrLf,-1,1)
	For xIdx = 0 To UBound(xCodeTbl,1)
		If xCodeTbl(xIdx) <> "" Then

			Set xParameterList = New ParameterList
			xStr = " INSERT INTO [WG_在庫DL_検索条件_入力コード]("
			xStr = xStr & " [SESSIONID]"
			xStr = xStr & ",[作成日時]"
			xStr = xStr & ",[サーバー名]"	
			xStr = xStr & ",[コード区分]"
			xStr = xStr & ",[入力コード]"
			xStr = xStr & ") VALUES ("
			xStr = xStr & " '" & Session.SessionID & "'"
			xStr = xStr & ",'" & apstrCreateDate & "'"
			xStr = xStr & ",'" & cfGetServerName() & "'"		
			xStr = xStr & ", " & vCodeKbn
			xStr = xStr	& ",'" & Trim(xCodeTbl(xIdx)) & "')"
			
			'INSERT実行
			If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertWorkShokuzaiCode(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
				apstrMessage = MSG_ERR001
				Set xParameterList = Nothing
				Exit Function
			End If
			Set xParameterList = Nothing 
		End If 	
	Next
	
	afInsertWorkShokuzaiCode = True	
	
End Function


Function afDeletePatternInfoWorkData()
'************************************************************************
'*	関数名			: Function afDeletePatternInfoWorkData
'*	機能概要		: パターン詳細＆検索条件ワークテーブル事前削除
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'************************************************************************
    Dim xIdx
    Dim xStrTbl(2)
    Dim xParameterList
    Dim xRcdCount

    afDeletePatternInfoWorkData = False
    
	If Not(afDeleteSearchConfig) Then
		Exit Function
	End If

	xStrTbl(0) = " DELETE FROM WM_在庫DLﾊﾟﾀｰﾝ              WHERE SESSIONID = ? AND 作成日時 = ? AND サーバー名 = ?"
	xStrTbl(1) = " DELETE FROM WM_在庫DLﾊﾟﾀｰﾝ詳細          WHERE SESSIONID = ? AND 作成日時 = ? AND サーバー名 = ?"
	xStrTbl(2) = " DELETE FROM WM_在庫DLﾊﾟﾀｰﾝ定期出力設定  WHERE SESSIONID = ? AND 作成日時 = ? AND サーバー名 = ?"
    For xIdx = 0 To UBound(xStrTbl,1)
		Set xParameterList = New ParameterList
		
		Call xParameterList.AddVarchar(Session.SessionID,20)	'SESSIONID
		Call xParameterList.AddVarchar(apstrCreateDate,19)		'作成日時
		Call xParameterList.AddVarchar(cfGetServerName(),20)	'サーバー名  
		'DELETE実行
		If Not cfExecSql_Param(xStrTbl(xIdx), xParameterList, xRcdCount, "afDeletePatternInfoData(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			apstrMessage = MSG_ERR001
			Set xParameterList = Nothing
			Exit Function
		End If
		Set xParameterList = Nothing
	    
    Next
  
	afDeletePatternInfoWorkData = True

End Function

Function afInsertPatternSearchData(ByVal vPatternCd)
'************************************************************************
'*	関数名			: Function afInsertPatternSearchData
'*	機能概要		: パターン検索条件設定のマスタ登録
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'*                  : Rev 23.7.31   V2A9-482 棚卸関連機能の改修（s-1172）※２次着手分 by 山下
'************************************************************************
	Dim xstrUpdateDate
	Dim xParameterList
	Dim xRcdCount
	
	afInsertPatternSearchData = True
	
	xstrUpdateDate = cfSetDatetime()
	
	'M_在庫DL_検索条件
	Set xParameterList = New ParameterList
	xStr =  " INSERT INTO M_在庫DL_検索条件("
	xStr = xStr & " [ﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[対象企業CD]"
	xStr = xStr & ",[対象店舗CD]"
	xStr = xStr & ",[店舗条件反転フラグ_通常]"
	xStr = xStr & ",[店舗条件反転フラグ_振替元]"
	xStr = xStr & ",[店舗条件反転フラグ_振替先]"
	xStr = xStr & ",[振替区分]"
	xStr = xStr & ",[廃棄区分]"
	xStr = xStr & ",[メニューコード区分]"
	xStr = xStr & ",[メニューコードFrom]"
	xStr = xStr & ",[メニューコードTo]"
	xStr = xStr & ",[メニュー名称]"
	xStr = xStr & ",[食材抽出対象区分]"
	xStr = xStr & ",[食材コード区分]"
	xStr = xStr & ",[食材コードFrom]"
	xStr = xStr & ",[食材コードTo]"
	xStr = xStr & ",[食材名称]"
	xStr = xStr & ",[半製品区分]"
	xStr = xStr & ",[実績ゼロデータ除外フラグ]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付]"
	xStr = xStr & ") SELECT "
	xStr = xStr & vPatternCd
	xStr = xStr & ",[対象企業CD]"
	xStr = xStr & ",[対象店舗CD]"
	xStr = xStr & ",[店舗条件反転フラグ_通常]"
	xStr = xStr & ",[店舗条件反転フラグ_振替元]"
	xStr = xStr & ",[店舗条件反転フラグ_振替先]"
	xStr = xStr & ",[振替区分]"
	xStr = xStr & ",[廃棄区分]"
	xStr = xStr & ",[メニューコード区分]"
	xStr = xStr & ",[メニューコードFrom]"
	xStr = xStr & ",[メニューコードTo]"
	xStr = xStr & ",[メニュー名称]"
	xStr = xStr & ",[食材抽出対象区分]"
	xStr = xStr & ",[食材コード区分]"
	xStr = xStr & ",[食材コードFrom]"
	xStr = xStr & ",[食材コードTo]"
	xStr = xStr & ",[食材名称]"
	xStr = xStr & ",[半製品区分]"
	xStr = xStr & ",[実績ゼロデータ除外フラグ]"
	xStr = xStr & ",'" & apstrLogonUserId & "'"
	xStr = xStr & ",'" & xstrUpdateDate & "'"
	xStr = xStr & " FROM WG_在庫DL_検索条件 "
	xStr = xStr & " WHERE "
	xStr = xStr & " [SESSIONID] = ?"
	xStr = xStr & " AND [作成日時] = ?"
	xStr = xStr & " AND [サーバー名] = ?"
	Call xParameterList.AddVarchar(Session.SessionID,20)       'SESSIONID
	Call xParameterList.AddVarchar(apstrCreateDate,19)'作成日時
	Call xParameterList.AddVarchar(cfGetServerName(),20)       'サーバー名
	
	'M_在庫DL_検索条件_選択地区
	xStr = xStr & " INSERT INTO M_在庫DL_検索条件_選択地区("
	xStr = xStr & " [ﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[振替方向区分]"
	xStr = xStr & ",[選択企業CD]"
	xStr = xStr & ",[選択地区CD]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付]"
	xStr = xStr & ") SELECT "
	xStr = xStr & vPatternCd
	xStr = xStr & ",[振替方向区分]"
	xStr = xStr & ",[選択企業CD]"
	xStr = xStr & ",[選択地区CD]"
	xStr = xStr & ",'" & apstrLogonUserId & "'"
	xStr = xStr & ",'" & xstrUpdateDate & "'"
	xStr = xStr & " FROM WG_在庫DL_検索条件_選択地区 "
	xStr = xStr & " WHERE "
	xStr = xStr & " [SESSIONID] = ?"
	xStr = xStr & " AND [作成日時] = ?"
	xStr = xStr & " AND [サーバー名] = ?"
	Call xParameterList.AddVarchar(Session.SessionID,20)       'SESSIONID
	Call xParameterList.AddVarchar(apstrCreateDate,19)'作成日時
	Call xParameterList.AddVarchar(cfGetServerName(),20)       'サーバー名	
	
	'M_在庫DL_検索条件_選択業態
	xStr = xStr & " INSERT INTO M_在庫DL_検索条件_選択業態("
	xStr = xStr & " [ﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[振替方向区分]"
	xStr = xStr & ",[選択企業CD]"
	xStr = xStr & ",[選択業態CD]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付]"
	xStr = xStr & ") SELECT "
	xStr = xStr & vPatternCd
	xStr = xStr & ",[振替方向区分]"
	xStr = xStr & ",[選択企業CD]"
	xStr = xStr & ",[選択業態CD]"
	xStr = xStr & ",'" & apstrLogonUserId & "'"
	xStr = xStr & ",'" & xstrUpdateDate & "'"
	xStr = xStr & " FROM WG_在庫DL_検索条件_選択業態 "
	xStr = xStr & " WHERE "
	xStr = xStr & " [SESSIONID] = ?"
	xStr = xStr & " AND [作成日時] = ?"
	xStr = xStr & " AND [サーバー名] = ?"
	Call xParameterList.AddVarchar(Session.SessionID,20)       'SESSIONID
	Call xParameterList.AddVarchar(apstrCreateDate,19)'作成日時
	Call xParameterList.AddVarchar(cfGetServerName(),20)       'サーバー名	
	
	'M_在庫DL_検索条件_選択店舗
	xStr = xStr & " INSERT INTO M_在庫DL_検索条件_選択店舗("
	xStr = xStr & " [ﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[振替方向区分]"
	xStr = xStr & ",[選択企業CD]"
	xStr = xStr & ",[選択店舗CD]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付]"
	xStr = xStr & ") SELECT "
	xStr = xStr & vPatternCd
	xStr = xStr & ",[振替方向区分]"
	xStr = xStr & ",[選択企業CD]"
	xStr = xStr & ",[選択店舗CD]"
	xStr = xStr & ",'" & apstrLogonUserId & "'"
	xStr = xStr & ",'" & xstrUpdateDate & "'"
	xStr = xStr & " FROM WG_在庫DL_検索条件_選択店舗 "
	xStr = xStr & " WHERE "
	xStr = xStr & " [SESSIONID] = ?"
	xStr = xStr & " AND [作成日時] = ?"
	xStr = xStr & " AND [サーバー名] = ?"
	Call xParameterList.AddVarchar(Session.SessionID,20)       'SESSIONID
	Call xParameterList.AddVarchar(apstrCreateDate,19)'作成日時
	Call xParameterList.AddVarchar(cfGetServerName(),20)       'サーバー名	
	
	'M_在庫DL_検索条件_選択部門
	xStr = xStr & " INSERT INTO M_在庫DL_検索条件_選択部門("
	xStr = xStr & " [ﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[振替方向区分]"
	xStr = xStr & ",[選択企業CD]"
	xStr = xStr & ",[選択店舗CD]"
	xStr = xStr & ",[選択部門CD]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付]"
	xStr = xStr & ") SELECT "
	xStr = xStr & vPatternCd
	xStr = xStr & ",[振替方向区分]"
	xStr = xStr & ",[選択企業CD]"
	xStr = xStr & ",[選択店舗CD]"
	xStr = xStr & ",[選択部門CD]"
	xStr = xStr & ",'" & apstrLogonUserId & "'"
	xStr = xStr & ",'" & xstrUpdateDate & "'"
	xStr = xStr & " FROM WG_在庫DL_検索条件_選択部門 "
	xStr = xStr & " WHERE "
	xStr = xStr & " [SESSIONID] = ?"
	xStr = xStr & " AND [作成日時] = ?"
	xStr = xStr & " AND [サーバー名] = ?"
	Call xParameterList.AddVarchar(Session.SessionID,20)       'SESSIONID
	Call xParameterList.AddVarchar(apstrCreateDate,19)'作成日時
	Call xParameterList.AddVarchar(cfGetServerName(),20)       'サーバー名

	'M_在庫DL_検索条件_選択科目
	xStr = xStr & " INSERT INTO M_在庫DL_検索条件_選択科目("
	xStr = xStr & " [ﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[振替方向区分]"
	xStr = xStr & ",[選択企業CD]"
	xStr = xStr & ",[選択科目CD]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付]"
	xStr = xStr & ") SELECT "
	xStr = xStr & vPatternCd
	xStr = xStr & ",[振替方向区分]"
	xStr = xStr & ",[選択企業CD]"
	xStr = xStr & ",[選択科目CD]"
	xStr = xStr & ",'" & apstrLogonUserId & "'"
	xStr = xStr & ",'" & xstrUpdateDate & "'"
	xStr = xStr & " FROM WG_在庫DL_検索条件_選択科目 "
	xStr = xStr & " WHERE "
	xStr = xStr & " [SESSIONID] = ?"
	xStr = xStr & " AND [作成日時] = ?"
	xStr = xStr & " AND [サーバー名] = ?"
	Call xParameterList.AddVarchar(Session.SessionID,20)       'SESSIONID
	Call xParameterList.AddVarchar(apstrCreateDate,19)'作成日時
	Call xParameterList.AddVarchar(cfGetServerName(),20)       'サーバー名

	'M_在庫DL_検索条件_選択大分類
	xStr = xStr & " INSERT INTO M_在庫DL_検索条件_選択大分類("
	xStr = xStr & " [ﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[選択企業CD]"
	xStr = xStr & ",[選択大分類CD]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付]"
	xStr = xStr & ") SELECT "
	xStr = xStr & vPatternCd
	xStr = xStr & ",[選択企業CD]"
	xStr = xStr & ",[選択大分類CD]"
	xStr = xStr & ",'" & apstrLogonUserId & "'"
	xStr = xStr & ",'" & xstrUpdateDate & "'"
	xStr = xStr & " FROM WG_在庫DL_検索条件_選択大分類 "
	xStr = xStr & " WHERE "
	xStr = xStr & " [SESSIONID] = ?"
	xStr = xStr & " AND [作成日時] = ?"
	xStr = xStr & " AND [サーバー名] = ?"
	Call xParameterList.AddVarchar(Session.SessionID,20)       'SESSIONID
	Call xParameterList.AddVarchar(apstrCreateDate,19)'作成日時
	Call xParameterList.AddVarchar(cfGetServerName(),20)       'サーバー名	
	
	'M_在庫DL_検索条件_選択中分類
	xStr = xStr & " INSERT INTO M_在庫DL_検索条件_選択中分類("
	xStr = xStr & " [ﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[選択企業CD]"
	xStr = xStr & ",[選択大分類CD]"	
	xStr = xStr & ",[選択中分類CD]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付]"
	xStr = xStr & ") SELECT "
	xStr = xStr & vPatternCd
	xStr = xStr & ",[選択企業CD]"
	xStr = xStr & ",[選択大分類CD]"	
	xStr = xStr & ",[選択中分類CD]"
	xStr = xStr & ",'" & apstrLogonUserId & "'"
	xStr = xStr & ",'" & xstrUpdateDate & "'"
	xStr = xStr & " FROM WG_在庫DL_検索条件_選択中分類 "
	xStr = xStr & " WHERE "
	xStr = xStr & " [SESSIONID] = ?"
	xStr = xStr & " AND [作成日時] = ?"
	xStr = xStr & " AND [サーバー名] = ?"
	Call xParameterList.AddVarchar(Session.SessionID,20)       'SESSIONID
	Call xParameterList.AddVarchar(apstrCreateDate,19)'作成日時
	Call xParameterList.AddVarchar(cfGetServerName(),20)       'サーバー名		
	
	'M_在庫DL_検索条件_選択メニューグループ
	xStr = xStr & " INSERT INTO M_在庫DL_検索条件_選択メニューグループ("
	xStr = xStr & " [ﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[選択企業CD]"
	xStr = xStr & ",[選択業態CD]"
	xStr = xStr & ",[選択メニューグループCD]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付]"
	xStr = xStr & ") SELECT "
	xStr = xStr & vPatternCd
	xStr = xStr & ",[選択企業CD]"
	xStr = xStr & ",[選択業態CD]"
	xStr = xStr & ",[選択メニューグループCD]"
	xStr = xStr & ",'" & apstrLogonUserId & "'"
	xStr = xStr & ",'" & xstrUpdateDate & "'"
	xStr = xStr & " FROM WG_在庫DL_検索条件_選択メニューグループ "
	xStr = xStr & " WHERE "
	xStr = xStr & " [SESSIONID] = ?"
	xStr = xStr & " AND [作成日時] = ?"
	xStr = xStr & " AND [サーバー名] = ?"
	Call xParameterList.AddVarchar(Session.SessionID,20)       'SESSIONID
	Call xParameterList.AddVarchar(apstrCreateDate,19)'作成日時
	Call xParameterList.AddVarchar(cfGetServerName(),20)       'サーバー名	
		
	'M_在庫DL_検索条件_選択メニュー部門
	xStr = xStr & " INSERT INTO M_在庫DL_検索条件_選択メニュー部門("
	xStr = xStr & " [ﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[選択企業CD]"
	xStr = xStr & ",[選択業態CD]"
	xStr = xStr & ",[選択店舗CD]"
	xStr = xStr & ",[選択メニュー部門CD]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付]"
	xStr = xStr & ") SELECT "
	xStr = xStr & vPatternCd
	xStr = xStr & ",[選択企業CD]"
	xStr = xStr & ",[選択業態CD]"
	xStr = xStr & ",[選択店舗CD]"	
	xStr = xStr & ",[選択メニュー部門CD]"
	xStr = xStr & ",'" & apstrLogonUserId & "'"
	xStr = xStr & ",'" & xstrUpdateDate & "'"
	xStr = xStr & " FROM WG_在庫DL_検索条件_選択メニュー部門 "
	xStr = xStr & " WHERE "
	xStr = xStr & " [SESSIONID] = ?"
	xStr = xStr & " AND [作成日時] = ?"
	xStr = xStr & " AND [サーバー名] = ?"
	Call xParameterList.AddVarchar(Session.SessionID,20)       'SESSIONID
	Call xParameterList.AddVarchar(apstrCreateDate,19)'作成日時
	Call xParameterList.AddVarchar(cfGetServerName(),20)       'サーバー名	
	
	'M_在庫DL_検索条件_選択メニュー分類
	xStr = xStr & " INSERT INTO M_在庫DL_検索条件_選択メニュー分類("
	xStr = xStr & " [ﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[選択企業CD]"
	xStr = xStr & ",[メニュー分類区分]"
	xStr = xStr & ",[選択メニュー分類CD]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付]"
	xStr = xStr & ") SELECT "
	xStr = xStr & vPatternCd
	xStr = xStr & ",[選択企業CD]"
	xStr = xStr & ",[メニュー分類区分]"
	xStr = xStr & ",[選択メニュー分類CD]"
	xStr = xStr & ",'" & apstrLogonUserId & "'"
	xStr = xStr & ",'" & xstrUpdateDate & "'"
	xStr = xStr & " FROM WG_在庫DL_検索条件_選択メニュー分類 "
	xStr = xStr & " WHERE "
	xStr = xStr & " [SESSIONID] = ?"
	xStr = xStr & " AND [作成日時] = ?"
	xStr = xStr & " AND [サーバー名] = ?"
	Call xParameterList.AddVarchar(Session.SessionID,20)       'SESSIONID
	Call xParameterList.AddVarchar(apstrCreateDate,19)'作成日時
	Call xParameterList.AddVarchar(cfGetServerName(),20)       'サーバー名
	
	'M_在庫DL_検索条件_入力コード
	xStr = xStr & " INSERT INTO M_在庫DL_検索条件_入力コード("
	xStr = xStr & " [ﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[コード区分]"
	xStr = xStr & ",[入力コード]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付]"
	xStr = xStr & ") SELECT "
	xStr = xStr & vPatternCd
	xStr = xStr & ",[コード区分]"
	xStr = xStr & ",[入力コード]"
	xStr = xStr & ",'" & apstrLogonUserId & "'"
	xStr = xStr & ",'" & xstrUpdateDate & "'"
	xStr = xStr & " FROM WG_在庫DL_検索条件_入力コード "
	xStr = xStr & " WHERE "
	xStr = xStr & " [SESSIONID] = ?"
	xStr = xStr & " AND [作成日時] = ?"
	xStr = xStr & " AND [サーバー名] = ?"
	Call xParameterList.AddVarchar(Session.SessionID,20)       'SESSIONID
	Call xParameterList.AddVarchar(apstrCreateDate,19)'作成日時
	Call xParameterList.AddVarchar(cfGetServerName(),20)       'サーバー名	
    'INSERT実行
	If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afDeletePatternInfoWorkData(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apstrMessage = MSG_ERR001		
		Set xParameterList = Nothing
		Exit Function
	End If
    Set xParameterList = Nothing  
  
	afInsertPatternSearchData = True		
	
	
End Function

Function afDeleteSearchConfig()
'************************************************************************
'*	関数名			: Function afDeletePatternInfoWorkData
'*	機能概要		: パターン検索条件ワークテーブル事前削除
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'************************************************************************
	Dim xParameterList
	Dim xRcdCount
	Dim xStrTbl(11)
	Dim xIdx
	afDeleteSearchConfig = False
	
    xStrTbl(0) =" DELETE FROM WG_在庫DL_検索条件 WHERE SESSIONID = ? AND 作成日時 = ? AND サーバー名 = ?"
    xStrTbl(1) =" DELETE FROM WG_在庫DL_検索条件_選択メニューグループ WHERE SESSIONID = ? AND 作成日時 = ? AND サーバー名 = ?"
    xStrTbl(2) =" DELETE FROM WG_在庫DL_検索条件_選択メニュー部門 WHERE SESSIONID = ? AND 作成日時 = ? AND サーバー名 = ?"
    xStrTbl(3) =" DELETE FROM WG_在庫DL_検索条件_選択メニュー分類 WHERE SESSIONID = ? AND 作成日時 = ? AND サーバー名 = ?"
    xStrTbl(4) =" DELETE FROM WG_在庫DL_検索条件_選択科目   WHERE SESSIONID = ? AND 作成日時 = ? AND サーバー名 = ?" 
    xStrTbl(5) =" DELETE FROM WG_在庫DL_検索条件_選択業態   WHERE SESSIONID = ? AND 作成日時 = ? AND サーバー名 = ?"
    xStrTbl(6) =" DELETE FROM WG_在庫DL_検索条件_選択大分類 WHERE SESSIONID = ? AND 作成日時 = ? AND サーバー名 = ?"
    xStrTbl(7) =" DELETE FROM WG_在庫DL_検索条件_選択地区   WHERE SESSIONID = ? AND 作成日時 = ? AND サーバー名 = ?"
    xStrTbl(8) =" DELETE FROM WG_在庫DL_検索条件_選択中分類 WHERE SESSIONID = ? AND 作成日時 = ? AND サーバー名 = ?"
    xStrTbl(9) =" DELETE FROM WG_在庫DL_検索条件_選択店舗   WHERE SESSIONID = ? AND 作成日時 = ? AND サーバー名 = ?"
	xStrTbl(10) =" DELETE FROM WG_在庫DL_検索条件_選択部門   WHERE SESSIONID = ? AND 作成日時 = ? AND サーバー名 = ?"
    xStrTbl(11) =" DELETE FROM WG_在庫DL_検索条件_入力コード WHERE SESSIONID = ? AND 作成日時 = ? AND サーバー名 = ?"
    For xIdx = 0 To UBound(xStrTbl,1)
		Set xParameterList = New ParameterList
		
		Call xParameterList.AddVarchar(Session.SessionID,20)	'SESSIONID
		Call xParameterList.AddVarchar(apstrCreateDate,19)		'作成日時
		Call xParameterList.AddVarchar(cfGetServerName(),20)	'サーバー名  
		'DELETE実行
		If Not cfExecSql_Param(xStrTbl(xIdx), xParameterList, xRcdCount, "afDeletePatternInfoData(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			apstrMessage = MSG_ERR001
			Set xParameterList = Nothing
			Exit Function
		End If
		Set xParameterList = Nothing
	    
    Next
    afDeleteSearchConfig = True
    
End Function

Function afGetSearchConfigList(ByRef rListTbl(), ByRef rListFlg)
'************************************************************************
'*	関数名			: Function afGetSearchConfigList
'*	機能概要		: 検索条件設定のリスト取得
'*	引数			: ByRef rListTbl：リストデータ(OUT)
'*					: ByRef rListFlg：検索結果存在フラグ(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'*                  : Rev 23.7.31   V2A9-482 棚卸関連機能の改修（s-1172）※２次着手分 by 山下
'************************************************************************
	Dim xParameterList

	afGetSearchConfigList = False

	Set xParameterList = New ParameterList
	xStr = " SELECT "
	xStr = xStr & " REPLACE(RTRIM((SELECT RIGHT('00000000' + LTRIM(STR([選択企業CD])),8) + RIGHT('0000' + LTRIM(STR([選択地区CD])),4) + ' '"
	xStr = xStr & "		FROM [M_在庫DL_検索条件_選択地区]"
	xStr = xStr & "		WHERE [M_在庫DL_検索条件_選択地区].[ﾊﾟﾀｰﾝCD] =  [M_在庫DL_検索条件].[ﾊﾟﾀｰﾝCD] FOR XML PATH('')"
	xStr = xStr & "		)),' ', ',') AS 選択地区CD_CSV"
	xStr = xStr & ",REPLACE(RTRIM((SELECT RIGHT('00000000' + LTRIM(STR([選択企業CD])),8) + RIGHT('0000' + LTRIM(STR([選択業態CD])),4) + ' '"
	xStr = xStr & "		FROM [M_在庫DL_検索条件_選択業態]"
	xStr = xStr & "		WHERE [M_在庫DL_検索条件_選択業態].[ﾊﾟﾀｰﾝCD] =  [M_在庫DL_検索条件].[ﾊﾟﾀｰﾝCD] FOR XML PATH('')"
	xStr = xStr & "		)),' ', ',') AS 選択業態CD_CSV"
	If apintFcMode = G_CON_FC_MODE_NORMAL Then	'通常ﾛｸﾞｲﾝ
		xStr = xStr & ",REPLACE(RTRIM((SELECT LTRIM(STR([MT_店舗選択表示].[表示順])) + ' '"
		xStr = xStr & "		FROM [MT_店舗選択表示] LEFT JOIN [M_在庫DL_検索条件_選択店舗]"
		xStr = xStr & "			ON  [MT_店舗選択表示].[表示企業CD]=[M_在庫DL_検索条件_選択店舗].[選択企業CD]"
		xStr = xStr & "			AND [MT_店舗選択表示].[表示店舗CD]=[M_在庫DL_検索条件_選択店舗].[選択店舗CD]"
		xStr = xStr & "		WHERE [MT_店舗選択表示].[ﾛｸﾞｵﾝ企業CD] = ?"
	ElseIf apintFcMode= G_CON_FC_MODE_SEE Then	'ｼﾞｰﾛｸﾞｲﾝ
		xStr = xStr & ",REPLACE(RTRIM((SELECT LTRIM(STR([MT_店舗選択表示_See].[表示順])) + ' '"
		xStr = xStr & "		FROM [MT_店舗選択表示_See] LEFT JOIN [M_在庫DL_検索条件_選択店舗]"
		xStr = xStr & "			ON  [MT_店舗選択表示_See].[表示企業CD]=[M_在庫DL_検索条件_選択店舗].[選択企業CD]"
		xStr = xStr & "			AND [MT_店舗選択表示_See].[表示店舗CD]=[M_在庫DL_検索条件_選択店舗].[選択店舗CD]"
		xStr = xStr & "		WHERE [MT_店舗選択表示_See].[ﾛｸﾞｵﾝ企業CD] = ?"	
	ElseIf apintFcMode= G_CON_FC_MODE_SER Then	'ｻﾞｰﾛｸﾞｲﾝ
		xStr = xStr & ",REPLACE(RTRIM((SELECT LTRIM(STR([MT_店舗選択表示_Sor].[表示順])) + ' '"
		xStr = xStr & "		FROM [MT_店舗選択表示_Sor] LEFT JOIN [M_在庫DL_検索条件_選択店舗]"
		xStr = xStr & "			ON  [MT_店舗選択表示_Sor].[表示企業CD]=[M_在庫DL_検索条件_選択店舗].[選択企業CD]"
		xStr = xStr & "			AND [MT_店舗選択表示_Sor].[表示店舗CD]=[M_在庫DL_検索条件_選択店舗].[選択店舗CD]"
		xStr = xStr & "		WHERE [MT_店舗選択表示_Sor].[ﾛｸﾞｵﾝ企業CD] = ?"	
	Else										'SVRﾛｸﾞｲﾝ
		xStr = xStr & ",REPLACE(RTRIM((SELECT LTRIM(STR([MT_店舗選択表示_Svr].[表示順])) + ' '"
		xStr = xStr & "		FROM [MT_店舗選択表示_Svr] LEFT JOIN [M_在庫DL_検索条件_選択店舗]"
		xStr = xStr & "			ON  [MT_店舗選択表示_Svr].[表示企業CD]=[M_在庫DL_検索条件_選択店舗].[選択企業CD]"
		xStr = xStr & "			AND [MT_店舗選択表示_Svr].[表示店舗CD]=[M_在庫DL_検索条件_選択店舗].[選択店舗CD]"
		xStr = xStr & "		WHERE [MT_店舗選択表示_Svr].[ﾛｸﾞｵﾝ企業CD] = ?"	
	End If
	Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)'ﾛｸﾞｵﾝ企業CD
	xStr = xStr & "		AND [M_在庫DL_検索条件_選択店舗].[ﾊﾟﾀｰﾝCD] =  [M_在庫DL_検索条件].[ﾊﾟﾀｰﾝCD] FOR XML PATH('')"
	xStr = xStr & "		)),' ', ',') AS 選択店舗CD_CSV"
	xStr = xStr & ",REPLACE(RTRIM((SELECT CASE WHEN [選択部門CD] = 0 THEN '-1' ELSE RIGHT('0000' + LTRIM(STR([選択部門CD])),4) + LTRIM([部門名称]) END + ' '"
	xStr = xStr & "		FROM [M_在庫DL_検索条件_選択部門] LEFT JOIN [M_部門] "
	xStr = xStr & "			ON  [M_部門].[企業CD]=[M_在庫DL_検索条件_選択部門].[選択企業CD]"
	xStr = xStr & "			AND [M_部門].[店舗CD]=[M_在庫DL_検索条件_選択部門].[選択店舗CD]"
	xStr = xStr & "			AND [M_部門].[部門CD]=[M_在庫DL_検索条件_選択部門].[選択部門CD]"
	xStr = xStr & "		WHERE [M_在庫DL_検索条件_選択部門].[ﾊﾟﾀｰﾝCD] =  [M_在庫DL_検索条件].[ﾊﾟﾀｰﾝCD] FOR XML PATH('')"
	xStr = xStr & "		)),' ', ',') AS 選択部門CD_CSV"
	xStr = xStr & ",REPLACE(RTRIM((SELECT RIGHT('00000000' + LTRIM(STR([選択企業CD])),8) + RIGHT('0000' + LTRIM(STR([選択地区CD])),4) + ' '"
	xStr = xStr & "		FROM [M_在庫DL_検索条件_選択地区]"
	xStr = xStr & "		WHERE [M_在庫DL_検索条件_選択地区].[ﾊﾟﾀｰﾝCD] =  [M_在庫DL_検索条件].[ﾊﾟﾀｰﾝCD]"
	xStr = xStr & "		AND [M_在庫DL_検索条件_選択地区].[振替方向区分] = 1 FOR XML PATH(''))),' ', ',') AS 選択振替元地区CD_CSV"
	xStr = xStr & ",REPLACE(RTRIM((SELECT RIGHT('00000000' + LTRIM(STR([選択企業CD])),8) + RIGHT('0000' + LTRIM(STR([選択地区CD])),4) + ' '"
	xStr = xStr & "		FROM [M_在庫DL_検索条件_選択地区]"
	xStr = xStr & "		WHERE [M_在庫DL_検索条件_選択地区].[ﾊﾟﾀｰﾝCD] =  [M_在庫DL_検索条件].[ﾊﾟﾀｰﾝCD]"
	xStr = xStr & "		AND [M_在庫DL_検索条件_選択地区].[振替方向区分] = 2 FOR XML PATH(''))),' ', ',') AS 選択振替先地区CD_CSV"
	xStr = xStr & ",REPLACE(RTRIM((SELECT RIGHT('00000000' + LTRIM(STR([選択企業CD])),8) + RIGHT('0000' + LTRIM(STR([選択業態CD])),4) + ' '"
	xStr = xStr & "		FROM [M_在庫DL_検索条件_選択業態]"
	xStr = xStr & "		WHERE [M_在庫DL_検索条件_選択業態].[ﾊﾟﾀｰﾝCD] =  [M_在庫DL_検索条件].[ﾊﾟﾀｰﾝCD]"
	xStr = xStr & "		AND [M_在庫DL_検索条件_選択業態].[振替方向区分] = 1 FOR XML PATH(''))),' ', ',') AS 選択振替元業態CD_CSV"
	xStr = xStr & ",REPLACE(RTRIM((SELECT RIGHT('00000000' + LTRIM(STR([選択企業CD])),8) + RIGHT('0000' + LTRIM(STR([選択業態CD])),4) + ' '"
	xStr = xStr & "		FROM [M_在庫DL_検索条件_選択業態]"
	xStr = xStr & "		WHERE [M_在庫DL_検索条件_選択業態].[ﾊﾟﾀｰﾝCD] =  [M_在庫DL_検索条件].[ﾊﾟﾀｰﾝCD]"
	xStr = xStr & "		AND [M_在庫DL_検索条件_選択業態].[振替方向区分] = 2 FOR XML PATH(''))),' ', ',') AS 選択振替先業態CD_CSV"
	If apintFcMode = G_CON_FC_MODE_NORMAL Then
		xStr = xStr & ",REPLACE(RTRIM((SELECT LTRIM(STR([MT_店舗選択表示].[表示順])) + ' '"
		xStr = xStr & "		FROM [MT_店舗選択表示] LEFT JOIN [M_在庫DL_検索条件_選択店舗]"
		xStr = xStr & "			ON  [MT_店舗選択表示].[表示企業CD]=[M_在庫DL_検索条件_選択店舗].[選択企業CD]"
		xStr = xStr & "			AND [MT_店舗選択表示].[表示店舗CD]=[M_在庫DL_検索条件_選択店舗].[選択店舗CD]"
		xStr = xStr & "		WHERE [MT_店舗選択表示].[ﾛｸﾞｵﾝ企業CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)'ﾛｸﾞｵﾝ企業CD
		xStr = xStr & "		AND [M_在庫DL_検索条件_選択店舗].[ﾊﾟﾀｰﾝCD] = [M_在庫DL_検索条件].[ﾊﾟﾀｰﾝCD]"
		xStr = xStr & "		AND [M_在庫DL_検索条件_選択店舗].[振替方向区分] = 1 FOR XML PATH(''))),' ', ',') AS 選択振替元店舗CD_CSV"
		xStr = xStr & ",REPLACE(RTRIM((SELECT LTRIM(STR([MT_店舗選択表示].[表示順])) + ' '"
		xStr = xStr & "		FROM [MT_店舗選択表示] LEFT JOIN [M_在庫DL_検索条件_選択店舗]"
		xStr = xStr & "			ON  [MT_店舗選択表示].[表示企業CD]=[M_在庫DL_検索条件_選択店舗].[選択企業CD]"
		xStr = xStr & "			AND [MT_店舗選択表示].[表示店舗CD]=[M_在庫DL_検索条件_選択店舗].[選択店舗CD]"
		xStr = xStr & "		WHERE [MT_店舗選択表示].[ﾛｸﾞｵﾝ企業CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)'ﾛｸﾞｵﾝ企業CD
		xStr = xStr & "		AND [M_在庫DL_検索条件_選択店舗].[ﾊﾟﾀｰﾝCD] = [M_在庫DL_検索条件].[ﾊﾟﾀｰﾝCD]"
		xStr = xStr & "		AND [M_在庫DL_検索条件_選択店舗].[振替方向区分] = 2 FOR XML PATH(''))),' ', ',') AS 選択振替先店舗CD_CSV"
	ElseIf apintFcMode = G_CON_FC_MODE_SEE Then
		xStr = xStr & ",REPLACE(RTRIM((SELECT LTRIM(STR([MT_店舗選択表示_See].[表示順])) + ' '"
		xStr = xStr & "		FROM [MT_店舗選択表示_See] LEFT JOIN [M_在庫DL_検索条件_選択店舗]"
		xStr = xStr & "			ON  [MT_店舗選択表示_See].[表示企業CD]=[M_在庫DL_検索条件_選択店舗].[選択企業CD]"
		xStr = xStr & "			AND [MT_店舗選択表示_See].[表示店舗CD]=[M_在庫DL_検索条件_選択店舗].[選択店舗CD]"
		xStr = xStr & "		WHERE [MT_店舗選択表示_See].[ﾛｸﾞｵﾝ企業CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)'ﾛｸﾞｵﾝ企業CD
		xStr = xStr & "		AND [M_在庫DL_検索条件_選択店舗].[ﾊﾟﾀｰﾝCD] = [M_在庫DL_検索条件].[ﾊﾟﾀｰﾝCD]"
		xStr = xStr & "		AND [M_在庫DL_検索条件_選択店舗].[振替方向区分] = 1 FOR XML PATH(''))),' ', ',') AS 選択振替元店舗CD_CSV"
		xStr = xStr & ",REPLACE(RTRIM((SELECT LTRIM(STR([MT_店舗選択表示_See].[表示順])) + ' '"
		xStr = xStr & "		FROM [MT_店舗選択表示_See] LEFT JOIN [M_在庫DL_検索条件_選択店舗]"
		xStr = xStr & "			ON  [MT_店舗選択表示_See].[表示企業CD]=[M_在庫DL_検索条件_選択店舗].[選択企業CD]"
		xStr = xStr & "			AND [MT_店舗選択表示_See].[表示店舗CD]=[M_在庫DL_検索条件_選択店舗].[選択店舗CD]"
		xStr = xStr & "		WHERE [MT_店舗選択表示_See].[ﾛｸﾞｵﾝ企業CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)'ﾛｸﾞｵﾝ企業CD
		xStr = xStr & "		AND [M_在庫DL_検索条件_選択店舗].[ﾊﾟﾀｰﾝCD] = [M_在庫DL_検索条件].[ﾊﾟﾀｰﾝCD]"
		xStr = xStr & "		AND [M_在庫DL_検索条件_選択店舗].[振替方向区分] = 2 FOR XML PATH(''))),' ', ',') AS 選択振替先店舗CD_CSV"
	ElseIf apintFcMode = G_CON_FC_MODE_SER Then
		xStr = xStr & ",REPLACE(RTRIM((SELECT LTRIM(STR([MT_店舗選択表示_Sor].[表示順])) + ' '"
		xStr = xStr & "		FROM [MT_店舗選択表示_Sor] LEFT JOIN [M_在庫DL_検索条件_選択店舗]"
		xStr = xStr & "			ON  [MT_店舗選択表示_Sor].[表示企業CD]=[M_在庫DL_検索条件_選択店舗].[選択企業CD]"
		xStr = xStr & "			AND [MT_店舗選択表示_Sor].[表示店舗CD]=[M_在庫DL_検索条件_選択店舗].[選択店舗CD]"
		xStr = xStr & "		WHERE [MT_店舗選択表示_Sor].[ﾛｸﾞｵﾝ企業CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)'ﾛｸﾞｵﾝ企業CD
		xStr = xStr & "		AND [M_在庫DL_検索条件_選択店舗].[ﾊﾟﾀｰﾝCD] = [M_在庫DL_検索条件].[ﾊﾟﾀｰﾝCD]"
		xStr = xStr & "		AND [M_在庫DL_検索条件_選択店舗].[振替方向区分] = 1 FOR XML PATH(''))),' ', ',') AS 選択振替元店舗CD_CSV"
		xStr = xStr & ",REPLACE(RTRIM((SELECT LTRIM(STR([MT_店舗選択表示_Sor].[表示順])) + ' '"
		xStr = xStr & "		FROM [MT_店舗選択表示_Sor] LEFT JOIN [M_在庫DL_検索条件_選択店舗]"
		xStr = xStr & "			ON  [MT_店舗選択表示_Sor].[表示企業CD]=[M_在庫DL_検索条件_選択店舗].[選択企業CD]"
		xStr = xStr & "			AND [MT_店舗選択表示_Sor].[表示店舗CD]=[M_在庫DL_検索条件_選択店舗].[選択店舗CD]"
		xStr = xStr & "		WHERE [MT_店舗選択表示_Sor].[ﾛｸﾞｵﾝ企業CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)'ﾛｸﾞｵﾝ企業CD
		xStr = xStr & "		AND [M_在庫DL_検索条件_選択店舗].[ﾊﾟﾀｰﾝCD] = [M_在庫DL_検索条件].[ﾊﾟﾀｰﾝCD]"
		xStr = xStr & "		AND [M_在庫DL_検索条件_選択店舗].[振替方向区分] = 2 FOR XML PATH(''))),' ', ',') AS 選択振替先店舗CD_CSV"
	Else
		xStr = xStr & ",REPLACE(RTRIM((SELECT LTRIM(STR([MT_店舗選択表示_Svr].[表示順])) + ' '"
		xStr = xStr & "		FROM [MT_店舗選択表示_Svr] LEFT JOIN [M_在庫DL_検索条件_選択店舗]"
		xStr = xStr & "			ON  [MT_店舗選択表示_Svr].[表示企業CD]=[M_在庫DL_検索条件_選択店舗].[選択企業CD]"
		xStr = xStr & "			AND [MT_店舗選択表示_Svr].[表示店舗CD]=[M_在庫DL_検索条件_選択店舗].[選択店舗CD]"
		xStr = xStr & "		WHERE [MT_店舗選択表示_Svr].[ﾛｸﾞｵﾝ企業CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)'ﾛｸﾞｵﾝ企業CD
		xStr = xStr & "		AND [M_在庫DL_検索条件_選択店舗].[ﾊﾟﾀｰﾝCD] = [M_在庫DL_検索条件].[ﾊﾟﾀｰﾝCD]"
		xStr = xStr & "		AND [M_在庫DL_検索条件_選択店舗].[振替方向区分] = 1 FOR XML PATH(''))),' ', ',') AS 選択振替元店舗CD_CSV"
		xStr = xStr & ",REPLACE(RTRIM((SELECT LTRIM(STR([MT_店舗選択表示_Svr].[表示順])) + ' '"
		xStr = xStr & "		FROM [MT_店舗選択表示_Svr] LEFT JOIN [M_在庫DL_検索条件_選択店舗]"
		xStr = xStr & "			ON  [MT_店舗選択表示_Svr].[表示企業CD]=[M_在庫DL_検索条件_選択店舗].[選択企業CD]"
		xStr = xStr & "			AND [MT_店舗選択表示_Svr].[表示店舗CD]=[M_在庫DL_検索条件_選択店舗].[選択店舗CD]"
		xStr = xStr & "		WHERE [MT_店舗選択表示_Svr].[ﾛｸﾞｵﾝ企業CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)'ﾛｸﾞｵﾝ企業CD
		xStr = xStr & "		AND [M_在庫DL_検索条件_選択店舗].[ﾊﾟﾀｰﾝCD] = [M_在庫DL_検索条件].[ﾊﾟﾀｰﾝCD]"
		xStr = xStr & "		AND [M_在庫DL_検索条件_選択店舗].[振替方向区分] = 2 FOR XML PATH(''))),' ', ',') AS 選択振替先店舗CD_CSV"
	End If
	xStr = xStr & ",REPLACE(RTRIM((SELECT CASE WHEN [選択部門CD] = 0 THEN '-1' ELSE RIGHT('0000' + LTRIM(STR([選択部門CD])),4) + LTRIM([部門名称]) END + ' '"
	xStr = xStr & "		FROM [M_在庫DL_検索条件_選択部門] LEFT JOIN [M_部門] "
	xStr = xStr & "			ON  [M_部門].[企業CD]=[M_在庫DL_検索条件_選択部門].[選択企業CD]"
	xStr = xStr & "			AND [M_部門].[店舗CD]=[M_在庫DL_検索条件_選択部門].[選択店舗CD]"
	xStr = xStr & "			AND [M_部門].[部門CD]=[M_在庫DL_検索条件_選択部門].[選択部門CD]"
	xStr = xStr & "		WHERE [M_在庫DL_検索条件_選択部門].[ﾊﾟﾀｰﾝCD] =  [M_在庫DL_検索条件].[ﾊﾟﾀｰﾝCD]"
	xStr = xStr & "		AND [M_在庫DL_検索条件_選択部門].[振替方向区分] = 1 FOR XML PATH(''))),' ', ',') AS 選択振替元部門CD_CSV"
	xStr = xStr & ",REPLACE(RTRIM((SELECT CASE WHEN [選択部門CD] = 0 THEN '-1' ELSE RIGHT('0000' + LTRIM(STR([選択部門CD])),4) + LTRIM([部門名称]) END + ' '"
	xStr = xStr & "		FROM [M_在庫DL_検索条件_選択部門] LEFT JOIN [M_部門] "
	xStr = xStr & "			ON  [M_部門].[企業CD]=[M_在庫DL_検索条件_選択部門].[選択企業CD]"
	xStr = xStr & "			AND [M_部門].[店舗CD]=[M_在庫DL_検索条件_選択部門].[選択店舗CD]"
	xStr = xStr & "			AND [M_部門].[部門CD]=[M_在庫DL_検索条件_選択部門].[選択部門CD]"
	xStr = xStr & "		WHERE [M_在庫DL_検索条件_選択部門].[ﾊﾟﾀｰﾝCD] =  [M_在庫DL_検索条件].[ﾊﾟﾀｰﾝCD]"
	xStr = xStr & "		AND [M_在庫DL_検索条件_選択部門].[振替方向区分] = 2 FOR XML PATH(''))),' ', ',') AS 選択振替先部門CD_CSV"	
	xStr = xStr & ",REPLACE(RTRIM((SELECT RIGHT('00000000' + LTRIM(STR([選択企業CD])),8) + RIGHT('0000' + LTRIM(STR([選択科目CD])),4) + ' '"
	xStr = xStr & "		FROM [M_在庫DL_検索条件_選択科目]"
	xStr = xStr & "		WHERE [M_在庫DL_検索条件_選択科目].[ﾊﾟﾀｰﾝCD] =  [M_在庫DL_検索条件].[ﾊﾟﾀｰﾝCD]"
	xStr = xStr & "		AND [M_在庫DL_検索条件_選択科目].[振替方向区分] = 1 FOR XML PATH(''))),' ', ',') AS 選択振替元科目CD_CSV"
	xStr = xStr & ",REPLACE(RTRIM((SELECT RIGHT('00000000' + LTRIM(STR([選択企業CD])),8) + RIGHT('0000' + LTRIM(STR([選択科目CD])),4) + ' '"
	xStr = xStr & "		FROM [M_在庫DL_検索条件_選択科目]"
	xStr = xStr & "		WHERE [M_在庫DL_検索条件_選択科目].[ﾊﾟﾀｰﾝCD] =  [M_在庫DL_検索条件].[ﾊﾟﾀｰﾝCD]"
	xStr = xStr & "		AND [M_在庫DL_検索条件_選択科目].[振替方向区分] = 2 FOR XML PATH(''))),' ', ',') AS 選択振替先科目CD_CSV"
	xStr = xStr & ",REPLACE(RTRIM((SELECT RIGHT('0000' + LTRIM(STR([選択メニューグループCD])),4) + LTRIM([ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称]) + ' '"
	xStr = xStr & "		FROM [M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ] LEFT JOIN [M_在庫DL_検索条件_選択メニューグループ] "
	xStr = xStr & "			ON  [M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ].[企業CD]=[M_在庫DL_検索条件_選択メニューグループ].[選択企業CD]"
	xStr = xStr & "			AND [M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ].[業態CD]=[M_在庫DL_検索条件_選択メニューグループ].[選択業態CD]"
	xStr = xStr & "			AND [M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ].[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD]=[M_在庫DL_検索条件_選択メニューグループ].[選択メニューグループCD]"
	xStr = xStr & "		WHERE [M_在庫DL_検索条件_選択メニューグループ].[ﾊﾟﾀｰﾝCD] =  [M_在庫DL_検索条件].[ﾊﾟﾀｰﾝCD] FOR XML PATH('')"
	xStr = xStr & "		)),' ', ',') AS 選択振替先メニューグループCD_CSV"
	xStr = xStr & ",REPLACE(RTRIM((SELECT CASE [選択業態CD] WHEN 0 THEN RIGHT('0000' + LTRIM(STR([選択メニュー部門CD])),4) + LTRIM([M_店舗ﾒﾆｭｰ部門].[ﾒﾆｭｰ部門名称]) + ' '"
	xStr = xStr & "							ELSE RIGHT('0000' + LTRIM(STR([選択メニュー部門CD])),4) + LTRIM([M_ﾒﾆｭｰ部門].[ﾒﾆｭｰ部門名称]) + ' ' END"
	xStr = xStr & "		FROM [M_在庫DL_検索条件_選択メニュー部門]"
	xStr = xStr & "		LEFT JOIN [M_店舗ﾒﾆｭｰ部門]"
	xStr = xStr & "			ON  [M_在庫DL_検索条件_選択メニュー部門].[選択企業CD] = [M_店舗ﾒﾆｭｰ部門].[企業CD]"
	xStr = xStr & "			AND [M_在庫DL_検索条件_選択メニュー部門].[選択店舗CD] = [M_店舗ﾒﾆｭｰ部門].[店舗CD]"
	xStr = xStr & "			AND [M_在庫DL_検索条件_選択メニュー部門].[選択メニュー部門CD] = [M_店舗ﾒﾆｭｰ部門].[ﾒﾆｭｰ部門CD]"
	xStr = xStr & "		LEFT JOIN [M_ﾒﾆｭｰ部門]"
	xStr = xStr & "			ON  [M_在庫DL_検索条件_選択メニュー部門].[選択企業CD] = [M_ﾒﾆｭｰ部門].[企業CD]"
	xStr = xStr & "			AND [M_在庫DL_検索条件_選択メニュー部門].[選択業態CD] = [M_ﾒﾆｭｰ部門].[業態CD]"	
	xStr = xStr & "			AND [M_在庫DL_検索条件_選択メニュー部門].[選択メニュー部門CD] = [M_ﾒﾆｭｰ部門].[ﾒﾆｭｰ部門CD]"	
	xStr = xStr & "		WHERE [M_在庫DL_検索条件_選択メニュー部門].[ﾊﾟﾀｰﾝCD] =  [M_在庫DL_検索条件].[ﾊﾟﾀｰﾝCD] FOR XML PATH('')"
	xStr = xStr & "		)),' ', ',') AS 選択振替先メニュー部門CD_CSV"	
	xStr = xStr & ",REPLACE(RTRIM((SELECT RIGHT('00000000' + LTRIM(STR([選択企業CD])),8) + RIGHT('0000' + LTRIM(STR([選択メニュー分類CD])),4) + ' '"
	xStr = xStr & "		FROM [M_在庫DL_検索条件_選択メニュー分類]"
	xStr = xStr & "		WHERE [M_在庫DL_検索条件_選択メニュー分類].[ﾊﾟﾀｰﾝCD] =  [M_在庫DL_検索条件].[ﾊﾟﾀｰﾝCD]"
	xStr = xStr & "		AND [M_在庫DL_検索条件_選択メニュー分類].[メニュー分類区分] = 1 FOR XML PATH(''))),' ', ',') AS 選択メニュー分類CD1_CSV"
	xStr = xStr & ",REPLACE(RTRIM((SELECT RIGHT('00000000' + LTRIM(STR([選択企業CD])),8) + RIGHT('0000' + LTRIM(STR([選択メニュー分類CD])),4) + ' '"
	xStr = xStr & "		FROM [M_在庫DL_検索条件_選択メニュー分類]"
	xStr = xStr & "		WHERE [M_在庫DL_検索条件_選択メニュー分類].[ﾊﾟﾀｰﾝCD] =  [M_在庫DL_検索条件].[ﾊﾟﾀｰﾝCD]"
	xStr = xStr & "		AND [M_在庫DL_検索条件_選択メニュー分類].[メニュー分類区分] = 2 FOR XML PATH(''))),' ', ',') AS 選択メニュー分類CD2_CSV"	
	xStr = xStr & ",REPLACE(RTRIM((SELECT RIGHT('00000000' + LTRIM(STR([選択企業CD])),8) + RIGHT('0000' + LTRIM(STR([選択大分類CD])),4) + '0000' + ' '"
	xStr = xStr & "		FROM [M_在庫DL_検索条件_選択大分類]"
	xStr = xStr & "		WHERE [M_在庫DL_検索条件_選択大分類].[ﾊﾟﾀｰﾝCD] =  [M_在庫DL_検索条件].[ﾊﾟﾀｰﾝCD] FOR XML PATH('')"
	xStr = xStr & "		)),' ', ',') AS 選択振替先大分類CD_CSV"
	xStr = xStr & ",REPLACE(RTRIM((SELECT RIGHT('00000000' + LTRIM(STR([選択企業CD])),8) + RIGHT('0000' + LTRIM(STR([選択大分類CD])),4) + RIGHT('0000' + LTRIM(STR([選択中分類CD])),4) + ' '"
	xStr = xStr & "		FROM [M_在庫DL_検索条件_選択中分類]"
	xStr = xStr & "		WHERE [M_在庫DL_検索条件_選択中分類].[ﾊﾟﾀｰﾝCD] =  [M_在庫DL_検索条件].[ﾊﾟﾀｰﾝCD] FOR XML PATH('')"
	xStr = xStr & "		)),' ', ',') AS 選択振替先中分類CD_CSV"	
	xStr = xStr & ",[M_在庫DL_検索条件].[店舗条件反転フラグ_通常]"
	xStr = xStr & ",[M_在庫DL_検索条件].[店舗条件反転フラグ_振替元]"
	xStr = xStr & ",[M_在庫DL_検索条件].[店舗条件反転フラグ_振替先]"
	xStr = xStr & ",[M_在庫DL_検索条件].[振替区分]"
	xStr = xStr & ",[M_在庫DL_検索条件].[廃棄区分]"
	xStr = xStr & ",[M_在庫DL_検索条件].[メニューコード区分]"
	xStr = xStr & ",[M_在庫DL_検索条件].[メニューコードFrom]"
	xStr = xStr & ",[M_在庫DL_検索条件].[メニューコードTo]"
	xStr = xStr & ",[M_在庫DL_検索条件].[メニュー名称]"
	xStr = xStr & ",[M_在庫DL_検索条件].[食材抽出対象区分]"
	xStr = xStr & ",[M_在庫DL_検索条件].[食材コード区分]"
	xStr = xStr & ",[M_在庫DL_検索条件].[食材コードFrom]"
	xStr = xStr & ",[M_在庫DL_検索条件].[食材コードTo]"
	xStr = xStr & ",[M_在庫DL_検索条件].[食材名称]"
	xStr = xStr & ",[M_在庫DL_検索条件].[半製品区分]"
	xStr = xStr & ",REPLACE(RTRIM((SELECT LTRIM([入力コード]) + ' '"
	xStr = xStr & "		FROM [M_在庫DL_検索条件_入力コード]"
	xStr = xStr & "		WHERE [M_在庫DL_検索条件_入力コード].[ﾊﾟﾀｰﾝCD] =  [M_在庫DL_検索条件].[ﾊﾟﾀｰﾝCD]"
	xStr = xStr & "		AND [M_在庫DL_検索条件_入力コード].[コード区分] = 1 FOR XML PATH('')"
	xStr = xStr & "		)),' ', ',') AS メニュー入力コード_CSV"
	xStr = xStr & ",REPLACE(RTRIM((SELECT LTRIM([入力コード]) + ' '"
	xStr = xStr & "		FROM [M_在庫DL_検索条件_入力コード]"
	xStr = xStr & "		WHERE [M_在庫DL_検索条件_入力コード].[ﾊﾟﾀｰﾝCD] =  [M_在庫DL_検索条件].[ﾊﾟﾀｰﾝCD]"
	xStr = xStr & "		AND [M_在庫DL_検索条件_入力コード].[コード区分] = 2 FOR XML PATH('')"	
	xStr = xStr & "		)),' ', ',') AS 食材入力コード_CSV"	
	xStr = xStr & ",[M_在庫DL_検索条件].[対象企業CD]"
	xStr = xStr & ",[M_在庫DL_検索条件].[実績ゼロデータ除外フラグ]"
	xStr = xStr & " FROM [M_在庫DL_検索条件] "
	
	xStr = xStr & " WHERE [ﾊﾟﾀｰﾝCD] = ?"
	Call xParameterList.AddNumeric(aparrDownloadPatternTbl(0,apintPatternCd_Idx),5,0)       'ﾊﾟﾀｰﾝCD
	Select Case cfMkArraySearchData_Param(xStr, xParameterList, rListFlg, rListTbl, "afGetSearchConfigList(pattern_vbs.asp)", Session("PROCID"), apblnConst_DebugMode)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		Exit Function
	Case SQL_DATA_NONE
		Erase rListTbl
		rListFlg = 0
	Case Else
		'SQL_SUCCESS
	End Select	    	
	
	afGetSearchConfigList = True
End Function

Function afGetWorkSearchConfigList(ByRef rListTbl(), ByRef rListFlg)
'************************************************************************
'*	関数名			: Function afGetWorkSearchConfigList
'*	機能概要		: 検索条件設定のワークリスト取得
'*	引数			: ByRef rListTbl：リストデータ(OUT)
'*					: ByRef rListFlg：検索結果存在フラグ(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'*                  : Rev 23.7.31   V2A9-482 棚卸関連機能の改修（s-1172）※２次着手分 by 山下
'************************************************************************
	Dim xParameterList

	afGetWorkSearchConfigList = False
	
	Set xParameterList = New ParameterList
	xStr = " SELECT "
	xStr = xStr & " REPLACE(RTRIM((SELECT RIGHT('00000000' + LTRIM(STR([選択企業CD])),8) + RIGHT('0000' + LTRIM(STR([選択地区CD])),4) + ' '"
	xStr = xStr & "		FROM [WG_在庫DL_検索条件_選択地区]"
	xStr = xStr & "		WHERE [WG_在庫DL_検索条件_選択地区].[SESSIONID] =  [WG_在庫DL_検索条件].[SESSIONID]"
	xStr = xStr & "		AND [WG_在庫DL_検索条件_選択地区].[作成日時] =  [WG_在庫DL_検索条件].[作成日時]"
	xStr = xStr & "		AND [WG_在庫DL_検索条件_選択地区].[サーバー名] =  [WG_在庫DL_検索条件].[サーバー名] FOR XML PATH('')"
	xStr = xStr & "		)),' ', ',') AS 選択地区CD_CSV"
	xStr = xStr & ",REPLACE(RTRIM((SELECT RIGHT('00000000' + LTRIM(STR([選択企業CD])),8) + RIGHT('0000' + LTRIM(STR([選択業態CD])),4) + ' '"
	xStr = xStr & "		FROM [WG_在庫DL_検索条件_選択業態]"
	xStr = xStr & "		WHERE [WG_在庫DL_検索条件_選択業態].[SESSIONID] =  [WG_在庫DL_検索条件].[SESSIONID]"
	xStr = xStr & "		AND [WG_在庫DL_検索条件_選択業態].[作成日時] =  [WG_在庫DL_検索条件].[作成日時]"
	xStr = xStr & "		AND [WG_在庫DL_検索条件_選択業態].[サーバー名] =  [WG_在庫DL_検索条件].[サーバー名] FOR XML PATH('')"
	xStr = xStr & "		)),' ', ',') AS 選択業態CD_CSV"
	If apintFcMode = G_CON_FC_MODE_NORMAL Then
		xStr = xStr & ",REPLACE(RTRIM((SELECT LTRIM(STR([MT_店舗選択表示].[表示順])) + ' '"
		xStr = xStr & "		FROM [MT_店舗選択表示] LEFT JOIN [WG_在庫DL_検索条件_選択店舗]"
		xStr = xStr & "			ON  [MT_店舗選択表示].[表示企業CD]=[WG_在庫DL_検索条件_選択店舗].[選択企業CD]"
		xStr = xStr & "			AND [MT_店舗選択表示].[表示店舗CD]=[WG_在庫DL_検索条件_選択店舗].[選択店舗CD]"
		xStr = xStr & "		WHERE [MT_店舗選択表示].[ﾛｸﾞｵﾝ企業CD] = ?"
	ElseIf apintFcMode = G_CON_FC_MODE_SEE Then
		xStr = xStr & ",REPLACE(RTRIM((SELECT LTRIM(STR([MT_店舗選択表示_See].[表示順])) + ' '"
		xStr = xStr & "		FROM [MT_店舗選択表示_See] LEFT JOIN [WG_在庫DL_検索条件_選択店舗]"
		xStr = xStr & "			ON  [MT_店舗選択表示_See].[表示企業CD]=[WG_在庫DL_検索条件_選択店舗].[選択企業CD]"
		xStr = xStr & "			AND [MT_店舗選択表示_See].[表示店舗CD]=[WG_在庫DL_検索条件_選択店舗].[選択店舗CD]"
		xStr = xStr & "		WHERE [MT_店舗選択表示_See].[ﾛｸﾞｵﾝ企業CD] = ?"	
	ElseIf apintFcMode = G_CON_FC_MODE_SER Then
		xStr = xStr & ",REPLACE(RTRIM((SELECT LTRIM(STR([MT_店舗選択表示_Sor].[表示順])) + ' '"
		xStr = xStr & "		FROM [MT_店舗選択表示_Sor] LEFT JOIN [WG_在庫DL_検索条件_選択店舗]"
		xStr = xStr & "			ON  [MT_店舗選択表示_Sor].[表示企業CD]=[WG_在庫DL_検索条件_選択店舗].[選択企業CD]"
		xStr = xStr & "			AND [MT_店舗選択表示_Sor].[表示店舗CD]=[WG_在庫DL_検索条件_選択店舗].[選択店舗CD]"
		xStr = xStr & "		WHERE [MT_店舗選択表示_Sor].[ﾛｸﾞｵﾝ企業CD] = ?"	
	Else
		xStr = xStr & ",REPLACE(RTRIM((SELECT LTRIM(STR([MT_店舗選択表示_Svr].[表示順])) + ' '"
		xStr = xStr & "		FROM [MT_店舗選択表示_Svr] LEFT JOIN [WG_在庫DL_検索条件_選択店舗]"
		xStr = xStr & "			ON  [MT_店舗選択表示_Svr].[表示企業CD]=[WG_在庫DL_検索条件_選択店舗].[選択企業CD]"
		xStr = xStr & "			AND [MT_店舗選択表示_Svr].[表示店舗CD]=[WG_在庫DL_検索条件_選択店舗].[選択店舗CD]"
		xStr = xStr & "		WHERE [MT_店舗選択表示_Svr].[ﾛｸﾞｵﾝ企業CD] = ?"	
	End If
	Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)'ﾛｸﾞｵﾝ企業CD
	xStr = xStr & "		AND [WG_在庫DL_検索条件_選択店舗].[SESSIONID] =  [WG_在庫DL_検索条件].[SESSIONID]"
	xStr = xStr & "		AND [WG_在庫DL_検索条件_選択店舗].[作成日時] =  [WG_在庫DL_検索条件].[作成日時]"
	xStr = xStr & "		AND [WG_在庫DL_検索条件_選択店舗].[サーバー名] =  [WG_在庫DL_検索条件].[サーバー名] FOR XML PATH('')"
	xStr = xStr & "		)),' ', ',') AS 選択店舗CD_CSV"
	xStr = xStr & ",REPLACE(RTRIM((SELECT CASE WHEN [選択部門CD] = 0 THEN '-1' ELSE RIGHT('0000' + LTRIM(STR([選択部門CD])),4) + LTRIM([部門名称]) END + ' '"
	xStr = xStr & "		FROM [WG_在庫DL_検索条件_選択部門] LEFT JOIN [M_部門] "
	xStr = xStr & "			ON  [M_部門].[企業CD]=[WG_在庫DL_検索条件_選択部門].[選択企業CD]"
	xStr = xStr & "			AND [M_部門].[店舗CD]=[WG_在庫DL_検索条件_選択部門].[選択店舗CD]"
	xStr = xStr & "			AND [M_部門].[部門CD]=[WG_在庫DL_検索条件_選択部門].[選択部門CD]"
	xStr = xStr & "		WHERE [WG_在庫DL_検索条件_選択部門].[SESSIONID] =  [WG_在庫DL_検索条件].[SESSIONID]"
	xStr = xStr & "		AND [WG_在庫DL_検索条件_選択部門].[作成日時] =  [WG_在庫DL_検索条件].[作成日時]"
	xStr = xStr & "		AND [WG_在庫DL_検索条件_選択部門].[サーバー名] =  [WG_在庫DL_検索条件].[サーバー名] FOR XML PATH('')"
	xStr = xStr & "		)),' ', ',') AS 選択部門CD_CSV"
	xStr = xStr & ",REPLACE(RTRIM((SELECT RIGHT('00000000' + LTRIM(STR([選択企業CD])),8) + RIGHT('0000' + LTRIM(STR([選択地区CD])),4) + ' '"
	xStr = xStr & "		FROM [WG_在庫DL_検索条件_選択地区]"
	xStr = xStr & "		WHERE [WG_在庫DL_検索条件_選択地区].[SESSIONID] =  [WG_在庫DL_検索条件].[SESSIONID]"
	xStr = xStr & "		AND [WG_在庫DL_検索条件_選択地区].[作成日時] =  [WG_在庫DL_検索条件].[作成日時]"
	xStr = xStr & "		AND [WG_在庫DL_検索条件_選択地区].[サーバー名] =  [WG_在庫DL_検索条件].[サーバー名]"
	xStr = xStr & "		AND [WG_在庫DL_検索条件_選択地区].[振替方向区分] = 1 FOR XML PATH(''))),' ', ',') AS 選択振替元地区CD_CSV"
	xStr = xStr & ",REPLACE(RTRIM((SELECT RIGHT('00000000' + LTRIM(STR([選択企業CD])),8) + RIGHT('0000' + LTRIM(STR([選択地区CD])),4) + ' '"
	xStr = xStr & "		FROM [WG_在庫DL_検索条件_選択地区]"
	xStr = xStr & "		WHERE [WG_在庫DL_検索条件_選択地区].[SESSIONID] =  [WG_在庫DL_検索条件].[SESSIONID]"
	xStr = xStr & "		AND [WG_在庫DL_検索条件_選択地区].[作成日時] =  [WG_在庫DL_検索条件].[作成日時]"
	xStr = xStr & "		AND [WG_在庫DL_検索条件_選択地区].[サーバー名] =  [WG_在庫DL_検索条件].[サーバー名]"
	xStr = xStr & "		AND [WG_在庫DL_検索条件_選択地区].[振替方向区分] = 2 FOR XML PATH(''))),' ', ',') AS 選択振替先地区CD_CSV"
	xStr = xStr & ",REPLACE(RTRIM((SELECT RIGHT('00000000' + LTRIM(STR([選択企業CD])),8) + RIGHT('0000' + LTRIM(STR([選択業態CD])),4) + ' '"
	xStr = xStr & "		FROM [WG_在庫DL_検索条件_選択業態]"
	xStr = xStr & "		WHERE [WG_在庫DL_検索条件_選択業態].[SESSIONID] =  [WG_在庫DL_検索条件].[SESSIONID]"
	xStr = xStr & "		AND [WG_在庫DL_検索条件_選択業態].[作成日時] =  [WG_在庫DL_検索条件].[作成日時]"
	xStr = xStr & "		AND [WG_在庫DL_検索条件_選択業態].[サーバー名] =  [WG_在庫DL_検索条件].[サーバー名]"
	xStr = xStr & "		AND [WG_在庫DL_検索条件_選択業態].[振替方向区分] = 1 FOR XML PATH(''))),' ', ',') AS 選択振替元業態CD_CSV"
	xStr = xStr & ",REPLACE(RTRIM((SELECT RIGHT('00000000' + LTRIM(STR([選択企業CD])),8) + RIGHT('0000' + LTRIM(STR([選択業態CD])),4) + ' '"
	xStr = xStr & "		FROM [WG_在庫DL_検索条件_選択業態]"
	xStr = xStr & "		WHERE [WG_在庫DL_検索条件_選択業態].[SESSIONID] =  [WG_在庫DL_検索条件].[SESSIONID]"
	xStr = xStr & "		AND [WG_在庫DL_検索条件_選択業態].[作成日時] =  [WG_在庫DL_検索条件].[作成日時]"
	xStr = xStr & "		AND [WG_在庫DL_検索条件_選択業態].[サーバー名] =  [WG_在庫DL_検索条件].[サーバー名]"
	xStr = xStr & "		AND [WG_在庫DL_検索条件_選択業態].[振替方向区分] = 2 FOR XML PATH(''))),' ', ',') AS 選択振替先業態CD_CSV"
	If apintFcMode = G_CON_FC_MODE_NORMAL Then
		xStr = xStr & ",REPLACE(RTRIM((SELECT LTRIM(STR([MT_店舗選択表示].[表示順])) + ' '"
		xStr = xStr & "		FROM [MT_店舗選択表示] LEFT JOIN [WG_在庫DL_検索条件_選択店舗]"
		xStr = xStr & "			ON  [MT_店舗選択表示].[表示企業CD]=[WG_在庫DL_検索条件_選択店舗].[選択企業CD]"
		xStr = xStr & "			AND [MT_店舗選択表示].[表示店舗CD]=[WG_在庫DL_検索条件_選択店舗].[選択店舗CD]"
		xStr = xStr & "		WHERE [MT_店舗選択表示].[ﾛｸﾞｵﾝ企業CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)'ﾛｸﾞｵﾝ企業CD
		xStr = xStr & "		AND [WG_在庫DL_検索条件_選択店舗].[SESSIONID] =  [WG_在庫DL_検索条件].[SESSIONID]"
		xStr = xStr & "		AND [WG_在庫DL_検索条件_選択店舗].[作成日時] =  [WG_在庫DL_検索条件].[作成日時]"
		xStr = xStr & "		AND [WG_在庫DL_検索条件_選択店舗].[サーバー名] =  [WG_在庫DL_検索条件].[サーバー名]"
		xStr = xStr & "		AND [WG_在庫DL_検索条件_選択店舗].[振替方向区分] = 1 FOR XML PATH(''))),' ', ',') AS 選択振替元店舗CD_CSV"
		xStr = xStr & ",REPLACE(RTRIM((SELECT LTRIM(STR([MT_店舗選択表示].[表示順])) + ' '"
		xStr = xStr & "		FROM [MT_店舗選択表示] LEFT JOIN [WG_在庫DL_検索条件_選択店舗]"
		xStr = xStr & "			ON  [MT_店舗選択表示].[表示企業CD]=[WG_在庫DL_検索条件_選択店舗].[選択企業CD]"
		xStr = xStr & "			AND [MT_店舗選択表示].[表示店舗CD]=[WG_在庫DL_検索条件_選択店舗].[選択店舗CD]"
		xStr = xStr & "		WHERE [MT_店舗選択表示].[ﾛｸﾞｵﾝ企業CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)'ﾛｸﾞｵﾝ企業CD
		xStr = xStr & "		AND [WG_在庫DL_検索条件_選択店舗].[SESSIONID] =  [WG_在庫DL_検索条件].[SESSIONID]"
		xStr = xStr & "		AND [WG_在庫DL_検索条件_選択店舗].[作成日時] =  [WG_在庫DL_検索条件].[作成日時]"
		xStr = xStr & "		AND [WG_在庫DL_検索条件_選択店舗].[サーバー名] =  [WG_在庫DL_検索条件].[サーバー名]"
		xStr = xStr & "		AND [WG_在庫DL_検索条件_選択店舗].[振替方向区分] = 2 FOR XML PATH(''))),' ', ',') AS 選択振替先店舗CD_CSV"	
	ElseIf apintFcMode = G_CON_FC_MODE_SEE Then
		xStr = xStr & ",REPLACE(RTRIM((SELECT LTRIM(STR([MT_店舗選択表示_See].[表示順])) + ' '"
		xStr = xStr & "		FROM [MT_店舗選択表示_See] LEFT JOIN [WG_在庫DL_検索条件_選択店舗]"
		xStr = xStr & "			ON  [MT_店舗選択表示_See].[表示企業CD]=[WG_在庫DL_検索条件_選択店舗].[選択企業CD]"
		xStr = xStr & "			AND [MT_店舗選択表示_See].[表示店舗CD]=[WG_在庫DL_検索条件_選択店舗].[選択店舗CD]"
		xStr = xStr & "		WHERE [MT_店舗選択表示_See].[ﾛｸﾞｵﾝ企業CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)'ﾛｸﾞｵﾝ企業CD
		xStr = xStr & "		AND [WG_在庫DL_検索条件_選択店舗].[SESSIONID] =  [WG_在庫DL_検索条件].[SESSIONID]"
		xStr = xStr & "		AND [WG_在庫DL_検索条件_選択店舗].[作成日時] =  [WG_在庫DL_検索条件].[作成日時]"
		xStr = xStr & "		AND [WG_在庫DL_検索条件_選択店舗].[サーバー名] =  [WG_在庫DL_検索条件].[サーバー名]"
		xStr = xStr & "		AND [WG_在庫DL_検索条件_選択店舗].[振替方向区分] = 1 FOR XML PATH(''))),' ', ',') AS 選択振替元店舗CD_CSV"
		xStr = xStr & ",REPLACE(RTRIM((SELECT LTRIM(STR([MT_店舗選択表示_See].[表示順])) + ' '"
		xStr = xStr & "		FROM [MT_店舗選択表示_See] LEFT JOIN [WG_在庫DL_検索条件_選択店舗]"
		xStr = xStr & "			ON  [MT_店舗選択表示_See].[表示企業CD]=[WG_在庫DL_検索条件_選択店舗].[選択企業CD]"
		xStr = xStr & "			AND [MT_店舗選択表示_See].[表示店舗CD]=[WG_在庫DL_検索条件_選択店舗].[選択店舗CD]"
		xStr = xStr & "		WHERE [MT_店舗選択表示_See].[ﾛｸﾞｵﾝ企業CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)'ﾛｸﾞｵﾝ企業CD
		xStr = xStr & "		AND [WG_在庫DL_検索条件_選択店舗].[SESSIONID] =  [WG_在庫DL_検索条件].[SESSIONID]"
		xStr = xStr & "		AND [WG_在庫DL_検索条件_選択店舗].[作成日時] =  [WG_在庫DL_検索条件].[作成日時]"
		xStr = xStr & "		AND [WG_在庫DL_検索条件_選択店舗].[サーバー名] =  [WG_在庫DL_検索条件].[サーバー名]"
		xStr = xStr & "		AND [WG_在庫DL_検索条件_選択店舗].[振替方向区分] = 2 FOR XML PATH(''))),' ', ',') AS 選択振替先店舗CD_CSV"	
	ElseIf apintFcMode = G_CON_FC_MODE_SER Then
		xStr = xStr & ",REPLACE(RTRIM((SELECT LTRIM(STR([MT_店舗選択表示_Sor].[表示順])) + ' '"
		xStr = xStr & "		FROM [MT_店舗選択表示_Sor] LEFT JOIN [WG_在庫DL_検索条件_選択店舗]"
		xStr = xStr & "			ON  [MT_店舗選択表示_Sor].[表示企業CD]=[WG_在庫DL_検索条件_選択店舗].[選択企業CD]"
		xStr = xStr & "			AND [MT_店舗選択表示_Sor].[表示店舗CD]=[WG_在庫DL_検索条件_選択店舗].[選択店舗CD]"
		xStr = xStr & "		WHERE [MT_店舗選択表示_Sor].[ﾛｸﾞｵﾝ企業CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)'ﾛｸﾞｵﾝ企業CD
		xStr = xStr & "		AND [WG_在庫DL_検索条件_選択店舗].[SESSIONID] =  [WG_在庫DL_検索条件].[SESSIONID]"
		xStr = xStr & "		AND [WG_在庫DL_検索条件_選択店舗].[作成日時] =  [WG_在庫DL_検索条件].[作成日時]"
		xStr = xStr & "		AND [WG_在庫DL_検索条件_選択店舗].[サーバー名] =  [WG_在庫DL_検索条件].[サーバー名]"
		xStr = xStr & "		AND [WG_在庫DL_検索条件_選択店舗].[振替方向区分] = 1 FOR XML PATH(''))),' ', ',') AS 選択振替元店舗CD_CSV"
		xStr = xStr & ",REPLACE(RTRIM((SELECT LTRIM(STR([MT_店舗選択表示_Sor].[表示順])) + ' '"
		xStr = xStr & "		FROM [MT_店舗選択表示_Sor] LEFT JOIN [WG_在庫DL_検索条件_選択店舗]"
		xStr = xStr & "			ON  [MT_店舗選択表示_Sor].[表示企業CD]=[WG_在庫DL_検索条件_選択店舗].[選択企業CD]"
		xStr = xStr & "			AND [MT_店舗選択表示_Sor].[表示店舗CD]=[WG_在庫DL_検索条件_選択店舗].[選択店舗CD]"
		xStr = xStr & "		WHERE [MT_店舗選択表示_Sor].[ﾛｸﾞｵﾝ企業CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)'ﾛｸﾞｵﾝ企業CD
		xStr = xStr & "		AND [WG_在庫DL_検索条件_選択店舗].[SESSIONID] =  [WG_在庫DL_検索条件].[SESSIONID]"
		xStr = xStr & "		AND [WG_在庫DL_検索条件_選択店舗].[作成日時] =  [WG_在庫DL_検索条件].[作成日時]"
		xStr = xStr & "		AND [WG_在庫DL_検索条件_選択店舗].[サーバー名] =  [WG_在庫DL_検索条件].[サーバー名]"
		xStr = xStr & "		AND [WG_在庫DL_検索条件_選択店舗].[振替方向区分] = 2 FOR XML PATH(''))),' ', ',') AS 選択振替先店舗CD_CSV"	
	Else
		xStr = xStr & ",REPLACE(RTRIM((SELECT LTRIM(STR([MT_店舗選択表示_Svr].[表示順])) + ' '"
		xStr = xStr & "		FROM [MT_店舗選択表示_Svr] LEFT JOIN [WG_在庫DL_検索条件_選択店舗]"
		xStr = xStr & "			ON  [MT_店舗選択表示_Svr].[表示企業CD]=[WG_在庫DL_検索条件_選択店舗].[選択企業CD]"
		xStr = xStr & "			AND [MT_店舗選択表示_Svr].[表示店舗CD]=[WG_在庫DL_検索条件_選択店舗].[選択店舗CD]"
		xStr = xStr & "		WHERE [MT_店舗選択表示_Svr].[ﾛｸﾞｵﾝ企業CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)'ﾛｸﾞｵﾝ企業CD
		xStr = xStr & "		AND [WG_在庫DL_検索条件_選択店舗].[SESSIONID] =  [WG_在庫DL_検索条件].[SESSIONID]"
		xStr = xStr & "		AND [WG_在庫DL_検索条件_選択店舗].[作成日時] =  [WG_在庫DL_検索条件].[作成日時]"
		xStr = xStr & "		AND [WG_在庫DL_検索条件_選択店舗].[サーバー名] =  [WG_在庫DL_検索条件].[サーバー名]"
		xStr = xStr & "		AND [WG_在庫DL_検索条件_選択店舗].[振替方向区分] = 1 FOR XML PATH(''))),' ', ',') AS 選択振替元店舗CD_CSV"
		xStr = xStr & ",REPLACE(RTRIM((SELECT LTRIM(STR([MT_店舗選択表示_Svr].[表示順])) + ' '"
		xStr = xStr & "		FROM [MT_店舗選択表示_Svr] LEFT JOIN [WG_在庫DL_検索条件_選択店舗]"
		xStr = xStr & "			ON  [MT_店舗選択表示_Svr].[表示企業CD]=[WG_在庫DL_検索条件_選択店舗].[選択企業CD]"
		xStr = xStr & "			AND [MT_店舗選択表示_Svr].[表示店舗CD]=[WG_在庫DL_検索条件_選択店舗].[選択店舗CD]"
		xStr = xStr & "		WHERE [MT_店舗選択表示_Svr].[ﾛｸﾞｵﾝ企業CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)'ﾛｸﾞｵﾝ企業CD
		xStr = xStr & "		AND [WG_在庫DL_検索条件_選択店舗].[SESSIONID] =  [WG_在庫DL_検索条件].[SESSIONID]"
		xStr = xStr & "		AND [WG_在庫DL_検索条件_選択店舗].[作成日時] =  [WG_在庫DL_検索条件].[作成日時]"
		xStr = xStr & "		AND [WG_在庫DL_検索条件_選択店舗].[サーバー名] =  [WG_在庫DL_検索条件].[サーバー名]"
		xStr = xStr & "		AND [WG_在庫DL_検索条件_選択店舗].[振替方向区分] = 2 FOR XML PATH(''))),' ', ',') AS 選択振替先店舗CD_CSV"	
	End If

	xStr = xStr & ",REPLACE(RTRIM((SELECT CASE WHEN [選択部門CD] = 0 THEN '-1' ELSE RIGHT('0000' + LTRIM(STR([選択部門CD])),4) + LTRIM([部門名称]) END + ' '"
	xStr = xStr & "		FROM [WG_在庫DL_検索条件_選択部門] LEFT JOIN [M_部門] "
	xStr = xStr & "			ON  [M_部門].[企業CD]=[WG_在庫DL_検索条件_選択部門].[選択企業CD]"
	xStr = xStr & "			AND [M_部門].[店舗CD]=[WG_在庫DL_検索条件_選択部門].[選択店舗CD]"
	xStr = xStr & "			AND [M_部門].[部門CD]=[WG_在庫DL_検索条件_選択部門].[選択部門CD]"
	xStr = xStr & "		WHERE [WG_在庫DL_検索条件_選択部門].[SESSIONID] =  [WG_在庫DL_検索条件].[SESSIONID]"
	xStr = xStr & "		AND [WG_在庫DL_検索条件_選択部門].[作成日時] =  [WG_在庫DL_検索条件].[作成日時]"
	xStr = xStr & "		AND [WG_在庫DL_検索条件_選択部門].[サーバー名] =  [WG_在庫DL_検索条件].[サーバー名]"
	xStr = xStr & "		AND [WG_在庫DL_検索条件_選択部門].[振替方向区分] = 1 FOR XML PATH(''))),' ', ',') AS 選択振替元部門CD_CSV"
	xStr = xStr & ",REPLACE(RTRIM((SELECT CASE WHEN [選択部門CD] = 0 THEN '-1' ELSE RIGHT('0000' + LTRIM(STR([選択部門CD])),4) + LTRIM([部門名称]) END + ' '"
	xStr = xStr & "		FROM [WG_在庫DL_検索条件_選択部門] LEFT JOIN [M_部門] "
	xStr = xStr & "			ON  [M_部門].[企業CD]=[WG_在庫DL_検索条件_選択部門].[選択企業CD]"
	xStr = xStr & "			AND [M_部門].[店舗CD]=[WG_在庫DL_検索条件_選択部門].[選択店舗CD]"
	xStr = xStr & "			AND [M_部門].[部門CD]=[WG_在庫DL_検索条件_選択部門].[選択部門CD]"
	xStr = xStr & "		WHERE [WG_在庫DL_検索条件_選択部門].[SESSIONID] =  [WG_在庫DL_検索条件].[SESSIONID]"
	xStr = xStr & "		AND [WG_在庫DL_検索条件_選択部門].[作成日時] =  [WG_在庫DL_検索条件].[作成日時]"
	xStr = xStr & "		AND [WG_在庫DL_検索条件_選択部門].[サーバー名] =  [WG_在庫DL_検索条件].[サーバー名]"
	xStr = xStr & "		AND [WG_在庫DL_検索条件_選択部門].[振替方向区分] = 2 FOR XML PATH(''))),' ', ',') AS 選択振替先部門CD_CSV"	
	xStr = xStr & ",REPLACE(RTRIM((SELECT RIGHT('00000000' + LTRIM(STR([選択企業CD])),8) + RIGHT('0000' + LTRIM(STR([選択科目CD])),4) + ' '"
	xStr = xStr & "		FROM [WG_在庫DL_検索条件_選択科目]"
	xStr = xStr & "		WHERE [WG_在庫DL_検索条件_選択科目].[SESSIONID] =  [WG_在庫DL_検索条件].[SESSIONID]"
	xStr = xStr & "		AND [WG_在庫DL_検索条件_選択科目].[作成日時] =  [WG_在庫DL_検索条件].[作成日時]"
	xStr = xStr & "		AND [WG_在庫DL_検索条件_選択科目].[サーバー名] =  [WG_在庫DL_検索条件].[サーバー名]"
	xStr = xStr & "		AND [WG_在庫DL_検索条件_選択科目].[振替方向区分] = 1 FOR XML PATH(''))),' ', ',') AS 選択振替元科目CD_CSV"
	xStr = xStr & ",REPLACE(RTRIM((SELECT RIGHT('00000000' + LTRIM(STR([選択企業CD])),8) + RIGHT('0000' + LTRIM(STR([選択科目CD])),4) + ' '"
	xStr = xStr & "		FROM [WG_在庫DL_検索条件_選択科目]"
	xStr = xStr & "		WHERE [WG_在庫DL_検索条件_選択科目].[SESSIONID] =  [WG_在庫DL_検索条件].[SESSIONID]"
	xStr = xStr & "		AND [WG_在庫DL_検索条件_選択科目].[作成日時] =  [WG_在庫DL_検索条件].[作成日時]"
	xStr = xStr & "		AND [WG_在庫DL_検索条件_選択科目].[サーバー名] =  [WG_在庫DL_検索条件].[サーバー名]"
	xStr = xStr & "		AND [WG_在庫DL_検索条件_選択科目].[振替方向区分] = 2 FOR XML PATH(''))),' ', ',') AS 選択振替先科目CD_CSV"
	xStr = xStr & ",REPLACE(RTRIM((SELECT RIGHT('0000' + LTRIM(STR([選択メニューグループCD])),4) + LTRIM([ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称]) + ' '"
	xStr = xStr & "		FROM [M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ] LEFT JOIN [WG_在庫DL_検索条件_選択メニューグループ] "
	xStr = xStr & "			ON  [M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ].[企業CD]=[WG_在庫DL_検索条件_選択メニューグループ].[選択企業CD]"
	xStr = xStr & "			AND [M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ].[業態CD]=[WG_在庫DL_検索条件_選択メニューグループ].[選択業態CD]"
	xStr = xStr & "			AND [M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ].[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD]=[WG_在庫DL_検索条件_選択メニューグループ].[選択メニューグループCD]"
	xStr = xStr & "		WHERE [WG_在庫DL_検索条件_選択メニューグループ].[SESSIONID] =  [WG_在庫DL_検索条件].[SESSIONID]"
	xStr = xStr & "		AND [WG_在庫DL_検索条件_選択メニューグループ].[作成日時] =  [WG_在庫DL_検索条件].[作成日時]"
	xStr = xStr & "		AND [WG_在庫DL_検索条件_選択メニューグループ].[サーバー名] =  [WG_在庫DL_検索条件].[サーバー名] FOR XML PATH('')"
	xStr = xStr & "		)),' ', ',') AS 選択メニューグループCD_CSV"
	xStr = xStr & ",REPLACE(RTRIM((SELECT CASE [選択業態CD] WHEN 0 THEN RIGHT('0000' + LTRIM(STR([選択メニュー部門CD])),4) + LTRIM([M_店舗ﾒﾆｭｰ部門].[ﾒﾆｭｰ部門名称]) + ' '"
	xStr = xStr & "							ELSE RIGHT('0000' + LTRIM(STR([選択メニュー部門CD])),4) + LTRIM([M_ﾒﾆｭｰ部門].[ﾒﾆｭｰ部門名称]) + ' ' END"
	xStr = xStr & "		FROM [WG_在庫DL_検索条件_選択メニュー部門]"
	xStr = xStr & "		LEFT JOIN [M_店舗ﾒﾆｭｰ部門]"
	xStr = xStr & "			ON  [WG_在庫DL_検索条件_選択メニュー部門].[選択企業CD] = [M_店舗ﾒﾆｭｰ部門].[企業CD]"
	xStr = xStr & "			AND [WG_在庫DL_検索条件_選択メニュー部門].[選択店舗CD] = [M_店舗ﾒﾆｭｰ部門].[店舗CD]"
	xStr = xStr & "			AND [WG_在庫DL_検索条件_選択メニュー部門].[選択メニュー部門CD] = [M_店舗ﾒﾆｭｰ部門].[ﾒﾆｭｰ部門CD]"
	xStr = xStr & "		LEFT JOIN [M_ﾒﾆｭｰ部門]"
	xStr = xStr & "			ON  [WG_在庫DL_検索条件_選択メニュー部門].[選択企業CD] = [M_ﾒﾆｭｰ部門].[企業CD]"
	xStr = xStr & "			AND [WG_在庫DL_検索条件_選択メニュー部門].[選択業態CD] = [M_ﾒﾆｭｰ部門].[業態CD]"	
	xStr = xStr & "			AND [WG_在庫DL_検索条件_選択メニュー部門].[選択メニュー部門CD] = [M_ﾒﾆｭｰ部門].[ﾒﾆｭｰ部門CD]"	
	xStr = xStr & "		WHERE [WG_在庫DL_検索条件_選択メニュー部門].[SESSIONID] =  [WG_在庫DL_検索条件].[SESSIONID]"
	xStr = xStr & "		AND [WG_在庫DL_検索条件_選択メニュー部門].[作成日時] =  [WG_在庫DL_検索条件].[作成日時]"
	xStr = xStr & "		AND [WG_在庫DL_検索条件_選択メニュー部門].[サーバー名] =  [WG_在庫DL_検索条件].[サーバー名] FOR XML PATH('')"
	xStr = xStr & "		)),' ', ',') AS 選択メニュー部門CD_CSV"	
	xStr = xStr & ",REPLACE(RTRIM((SELECT RIGHT('00000000' + LTRIM(STR([選択企業CD])),8) + RIGHT('0000' + LTRIM(STR([選択メニュー分類CD])),4) + ' '"
	xStr = xStr & "		FROM [WG_在庫DL_検索条件_選択メニュー分類]"
	xStr = xStr & "		WHERE [WG_在庫DL_検索条件_選択メニュー分類].[SESSIONID] =  [WG_在庫DL_検索条件].[SESSIONID]"
	xStr = xStr & "		AND [WG_在庫DL_検索条件_選択メニュー分類].[作成日時] =  [WG_在庫DL_検索条件].[作成日時]"
	xStr = xStr & "		AND [WG_在庫DL_検索条件_選択メニュー分類].[サーバー名] =  [WG_在庫DL_検索条件].[サーバー名]"
	xStr = xStr & "		AND [WG_在庫DL_検索条件_選択メニュー分類].[メニュー分類区分] = 1 FOR XML PATH(''))),' ', ',') AS 選択メニュー分類CD1_CSV"
	xStr = xStr & ",REPLACE(RTRIM((SELECT RIGHT('00000000' + LTRIM(STR([選択企業CD])),8) + RIGHT('0000' + LTRIM(STR([選択メニュー分類CD])),4) + ' '"
	xStr = xStr & "		FROM [WG_在庫DL_検索条件_選択メニュー分類]"
	xStr = xStr & "		WHERE [WG_在庫DL_検索条件_選択メニュー分類].[SESSIONID] =  [WG_在庫DL_検索条件].[SESSIONID]"
	xStr = xStr & "		AND [WG_在庫DL_検索条件_選択メニュー分類].[作成日時] =  [WG_在庫DL_検索条件].[作成日時]"
	xStr = xStr & "		AND [WG_在庫DL_検索条件_選択メニュー分類].[サーバー名] =  [WG_在庫DL_検索条件].[サーバー名]"
	xStr = xStr & "		AND [WG_在庫DL_検索条件_選択メニュー分類].[メニュー分類区分] = 2 FOR XML PATH(''))),' ', ',') AS 選択メニュー分類CD2_CSV"	
	xStr = xStr & ",REPLACE(RTRIM((SELECT RIGHT('00000000' + LTRIM(STR([選択企業CD])),8) + RIGHT('0000' + LTRIM(STR([選択大分類CD])),4) + '0000' + ' '"
	xStr = xStr & "		FROM [WG_在庫DL_検索条件_選択大分類]"
	xStr = xStr & "		WHERE [WG_在庫DL_検索条件_選択大分類].[SESSIONID] =  [WG_在庫DL_検索条件].[SESSIONID]"
	xStr = xStr & "		AND [WG_在庫DL_検索条件_選択大分類].[作成日時] =  [WG_在庫DL_検索条件].[作成日時]"
	xStr = xStr & "		AND [WG_在庫DL_検索条件_選択大分類].[サーバー名] =  [WG_在庫DL_検索条件].[サーバー名] FOR XML PATH('')"
	xStr = xStr & "		)),' ', ',') AS 選択振替先大分類CD_CSV"
	xStr = xStr & ",REPLACE(RTRIM((SELECT RIGHT('00000000' + LTRIM(STR([選択企業CD])),8) + RIGHT('0000' + LTRIM(STR([選択大分類CD])),4) + RIGHT('0000' + LTRIM(STR([選択中分類CD])),4) + ' '"
	xStr = xStr & "		FROM [WG_在庫DL_検索条件_選択中分類]"
	xStr = xStr & "		WHERE [WG_在庫DL_検索条件_選択中分類].[SESSIONID] =  [WG_在庫DL_検索条件].[SESSIONID]"
	xStr = xStr & "		AND [WG_在庫DL_検索条件_選択中分類].[作成日時] =  [WG_在庫DL_検索条件].[作成日時]"
	xStr = xStr & "		AND [WG_在庫DL_検索条件_選択中分類].[サーバー名] =  [WG_在庫DL_検索条件].[サーバー名] FOR XML PATH('')"
	xStr = xStr & "		)),' ', ',') AS 選択振替先中分類CD_CSV"	
	xStr = xStr & ",[WG_在庫DL_検索条件].[店舗条件反転フラグ_通常]"
	xStr = xStr & ",[WG_在庫DL_検索条件].[店舗条件反転フラグ_振替元]"
	xStr = xStr & ",[WG_在庫DL_検索条件].[店舗条件反転フラグ_振替先]"
	xStr = xStr & ",[WG_在庫DL_検索条件].[振替区分]"
	xStr = xStr & ",[WG_在庫DL_検索条件].[廃棄区分]"
	xStr = xStr & ",[WG_在庫DL_検索条件].[メニューコード区分]"
	xStr = xStr & ",[WG_在庫DL_検索条件].[メニューコードFrom]"
	xStr = xStr & ",[WG_在庫DL_検索条件].[メニューコードTo]"
	xStr = xStr & ",[WG_在庫DL_検索条件].[メニュー名称]"
	xStr = xStr & ",[WG_在庫DL_検索条件].[食材抽出対象区分]"
	xStr = xStr & ",[WG_在庫DL_検索条件].[食材コード区分]"
	xStr = xStr & ",[WG_在庫DL_検索条件].[食材コードFrom]"
	xStr = xStr & ",[WG_在庫DL_検索条件].[食材コードTo]"
	xStr = xStr & ",[WG_在庫DL_検索条件].[食材名称]"
	xStr = xStr & ",[WG_在庫DL_検索条件].[半製品区分]"
	xStr = xStr & ",REPLACE(RTRIM((SELECT LTRIM([入力コード]) + ' '"
	xStr = xStr & "		FROM [WG_在庫DL_検索条件_入力コード]"
	xStr = xStr & "		WHERE [WG_在庫DL_検索条件_入力コード].[SESSIONID] =  [WG_在庫DL_検索条件].[SESSIONID]"
	xStr = xStr & "		AND [WG_在庫DL_検索条件_入力コード].[作成日時] =  [WG_在庫DL_検索条件].[作成日時]"
	xStr = xStr & "		AND [WG_在庫DL_検索条件_入力コード].[サーバー名] =  [WG_在庫DL_検索条件].[サーバー名]"	
	xStr = xStr & "		AND [WG_在庫DL_検索条件_入力コード].[コード区分] = 1 FOR XML PATH('')"
	xStr = xStr & "		)),' ', ',') AS メニュー入力コード_CSV"
	xStr = xStr & ",REPLACE(RTRIM((SELECT LTRIM([入力コード]) + ' '"
	xStr = xStr & "		FROM [WG_在庫DL_検索条件_入力コード]"
	xStr = xStr & "		WHERE [WG_在庫DL_検索条件_入力コード].[SESSIONID] =  [WG_在庫DL_検索条件].[SESSIONID]"
	xStr = xStr & "		AND [WG_在庫DL_検索条件_入力コード].[作成日時] =  [WG_在庫DL_検索条件].[作成日時]"
	xStr = xStr & "		AND [WG_在庫DL_検索条件_入力コード].[サーバー名] =  [WG_在庫DL_検索条件].[サーバー名]"	
	xStr = xStr & "		AND [WG_在庫DL_検索条件_入力コード].[コード区分] = 2 FOR XML PATH('')"	
	xStr = xStr & "		)),' ', ',') AS 食材入力コード_CSV"
	xStr = xStr & ",[WG_在庫DL_検索条件].[対象企業CD]"
	xStr = xStr & ",[WG_在庫DL_検索条件].[実績ゼロデータ除外フラグ]"
	xStr = xStr & " FROM [WG_在庫DL_検索条件] "
	
	xStr = xStr & " WHERE [SESSIONID] = ?"
	xStr = xStr & " AND [作成日時] = ?"
	xStr = xStr & " AND [サーバー名] = ?"
	Call xParameterList.AddVarchar(Session.SessionID,20)       'SESSIONID
	Call xParameterList.AddVarchar(Request("hidCreateDate"),19)'作成日時
	Call xParameterList.AddVarchar(cfGetServerName(),20)'サーバー名	
	Select Case cfMkArraySearchData_Param(xStr, xParameterList, rListFlg, rListTbl, "afGetWorkSearchConfigList(pattern_vbs.asp)", Session("PROCID"), apblnConst_DebugMode)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		Exit Function
	Case SQL_DATA_NONE
		Erase rListTbl
		rListFlg = 0
	Case Else
		'SQL_SUCCESS
	End Select	 
	
	afGetWorkSearchConfigList = True	   	
End Function

Function afGetZaikoShime(ByVal xDbOpenFlg)
'************************************************************************
'*	関数名			: Function afGetZaikoShime
'*	機能概要		: 在庫締チェック
'*	引数			: ByVal xDbOpenFlg	:DB接続ﾌﾗｸﾞ 接続する:1 接続しない:0
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'*                  : Rev 22.11.11 【保守対応】V2A9-452 在庫DL アクセス集中エラー対応 by 西野
'************************************************************************
	Dim xParameterList
	Dim xDate
	
	afGetZaikoShime = ""
	'DB接続
	If xDbOpenFlg Then
		If Not cfConnectDatabase Then
			Exit Function
		End If
	End If
	
	Set xParameterList = New ParameterList 
	xStr = " SELECT "
	xStr = xStr & " LEFT(CONVERT(varchar, DATEADD(month, -1, MAX([年月]) + '/01'), 111), 7) "
	xStr = xStr & " FROM [G_在庫F] WITH(NOLOCK) "
	xStr = xStr & " WHERE 企業CD = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)		'ﾛｸﾞｵﾝ企業CD
	
	Select Case cfGetSearchData_Param(xStr, xParameterList, xDate, "afExistsPatternInfo(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	Case SQL_DATA_NONE
	Case Else
		'SQL_SUCCESS
		afGetZaikoShime = xDate
	End Select
	
	'DB接続解除
	If xDbOpenFlg Then
		Call cfCloseDatabase	
	End If
	
End Function

Function afGetZaikoKikan(ByVal vMode, ByVal xDbOpenFlg)
'************************************************************************
'*	関数名			: Function afGetZaikoKikan
'*	機能概要		: 在庫管理期間取得処理
'*	引数			: ByVal vMode		:取得モード 開始日:1   終了日:2
'*					: ByVal xDbOpenFlg	:DB接続ﾌﾗｸﾞ 接続する:1 接続しない:0
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	Dim xstrHaikiDate
	Dim xDateFrom
	Dim xDateTo
	Dim xTemp
	Dim xstrZaikoShimeYM
	Dim xstrNextZaikoShimeDay
	afGetZaikoKikan = ""
	'DB接続
	If xDbOpenFlg Then
		If Not cfConnectDatabase Then
			Exit Function
		End If
	End If
	If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg)) Then
		Exit Function
	End If

	Set xParameterList = New ParameterList
	
	xSql = "SELECT DISTINCT"
	xSql = xSql & " LEFT(CONVERT(varchar, DATEADD(month, 1, MIN([締年月]) + '/01'), 111), 10)"
    xSql = xSql & ", [M_企業].[決算日]"
    xSql = xSql & ", [M_企業].[月度ﾌﾗｸﾞ]"   
	xSql = xSql & " FROM [M_在庫ｺﾝﾄﾛｰﾙ] WITH (NOLOCK)"
	xSql = xSql & " INNER JOIN M_企業"
    xSql = xSql & " ON M_企業.企業CD = [M_在庫ｺﾝﾄﾛｰﾙ].[企業CD]"
    xSql = xSql & " INNER JOIN "
    xSql = xSql & "("
    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, "0", "0", xParameterList)
    xSql = xSql & ") AS WK_店舗"
    xSql = xSql & " ON WK_店舗.企業CD = [M_在庫ｺﾝﾄﾛｰﾙ].[企業CD]"	
	xSql = xSql & " GROUP BY "
    xSql = xSql & " [M_企業].[決算日]"
    xSql = xSql & ",[M_企業].[月度ﾌﾗｸﾞ]"   
    	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetZaikoKikan(download_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
	Case Else	'-- SQL_SUCCESS

		xstrZaikoShimeYM	= xTempTbl(0, 0)
		
        '次回在庫締日取得・在庫管理対象期間、開始日取得
        Call csGetGetudoDate(xstrZaikoShimeYM, xTempTbl(1, 0), xTempTbl(2, 0), xDateFrom, xstrNextZaikoShimeDay)

        '在庫管理対象期間、終了日取得
        Call csGetGetudoDate(Format(dateadd("m", 1, xstrNextZaikoShimeDay),"yyyy/mm/dd"), xTempTbl(1, 0), xTempTbl(2, 0), xTemp, xDateTo)		
		
		If vMode = 1 Then
			afGetZaikoKikan	= xDateFrom
		Else
			afGetZaikoKikan	= xDateTo
		End If
	End Select
	
	Set xParameterList = Nothing

	'DB接続解除
	If xDbOpenFlg Then
		Call cfCloseDatabase	
	End If
	
End Function


%>