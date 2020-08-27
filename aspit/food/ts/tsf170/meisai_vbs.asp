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
	Dim apstrRabel					'特別ﾗﾍﾞﾙ
	Dim apstrMessage				'メッセージ変数
	
	'■変数宣言(ajax処理用)
	Dim apstrCreateDate				'作成日時
	Dim apstrSessionId              'セッションID
	Dim apstrServerName				'サーバー名
	
	'■変数宣言(検索条件のうち日本語になりうるもの)
	Dim apstrDLFileName         'DLﾌｧｲﾙ名
	Dim apstrShokuzaiName       '食材名称
	Dim apstrJishaKanriKoumoku  '自社管理項目
	
Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
'*              : Rev 16.6.15  No.16_007 ホンダ開発(#208) 検索条件追加対応 by 吉村
'*              : Rev 20.8.19  No.130 仕入実績ダウンロード検索条件への「使用日」項目追加（s-1058） by 吉村み
'************************************************************************
	
	'--------------------------------------------------
	'【tsf170】変数初期化処理
	'--------------------------------------------------
	apdateTargetDateFrom		= cfSetDatetime()
	apdateTargetDateTo			= cfSetDatetime()

	apintPatternCd              = 0
	
	'--------------------------------------------------
	'【tsf170】セレクトボックス・検索レイヤー用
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
    	If Not cfIsExistKigyoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
	        apintDefault_ErrCd = 1
	        Exit Sub
	    End If
	End If
	
	'地区マスタ存在チェック
	If Not cfIsExistChikuList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
	    apintDefault_ErrCd = 5
	    Exit Sub
	End If
	
	'業態マスタ存在チェック
	If Not cfIsExistGyotaiList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
	    apintDefault_ErrCd = 3
	    Exit Sub
	End If
	
	'店舗マスタ存在チェック
	If Not cfIsExistTenpoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
	    apintDefault_ErrCd = 2
	    Exit Sub
	End If
	
	'仕入先マスタ存在チェック
	If Not cfIsExistShiiresakiList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
	    apintDefault_ErrCd = 4
	    Exit Sub
	End If	
	
	'ダウンロードパターン取得
	If Not afGetDLPatternList(aparrDownloadPatternTbl,aparrDownloadPatternCnt, 0) Then
	    apintDefault_ErrCd = 6
	    Exit Sub
	End If	
	
	If aparrDownloadPatternCnt <> 0 Then
		'検索条件リストの取得
		If Not(afGetSearchConfigList(apSearchConfigListTbl,apSearchConfigListFlg)) Then
			apintDefault_ErrCd = 99
		End If
	End If	

	'仕入日ラベルの取得
	If Not afGetShiireRabel(apstrRabel) Then
	    apintDefault_ErrCd = 99	    
	    Exit Sub
	End If

    '[ｿﾌﾒﾘ使用ﾌﾗｸﾞ]の取得
    If Not afGetUseSoftMerit(apblnUseSoftMerit) Then
        apintDefault_ErrCd = 99
        Exit Sub
    End If

    '[使用日表示ﾌﾗｸﾞ]の取得
    If Not afGetDisplayUseDate(aparrDownloadPatternTbl(0,0), apblnDisplayUseDate) Then
        apintDefault_ErrCd = 99
        Exit Sub
    End If

    '[ソフメリ項目有無]の取得
    If Not afGetItemSoftMerit(aparrDownloadPatternTbl(0,0), apblnItemSoftMerit) Then
        apintDefault_ErrCd = 99
        Exit Sub
    End If

    If apblnUseSoftMerit Then
        '提供時間リストの取得
        If Not afGetTeikyoTimeList(apTeikyoTimeDBResult) Then
            apintDefault_ErrCd = 99
            Exit Sub
        End If
    End If
	
End Sub

Sub asInitialize_BackToSelect()
'************************************************************************
'*  関数名      : Function asInitialize_BackToSelect()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
'************************************************************************

	apintPatternCd = Request("hidPatternCd")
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
	
	'仕入日ラベルの取得
	If Not afGetShiireRabel(apstrRabel) Then
	    apintDefault_ErrCd = 99	    
	    Exit Sub
	End If

End Sub


Function afGetDLPatternList(ByRef rListTbl(), ByRef rListCnt, ByVal rGetConfig)
'************************************************************************
'*	関数名			: Function afGetDLPatternList
'*	機能概要		: パターンリストの取得処理
'*	引数			: ByRef rListTbl        ：リストデータ(OUT)
'*					: ByRef rListCnt        ：検索結果レコード数(OUT)
'*					: ByVal rGetConfig		：パターンリスト取得設定 0:全取得 1:選択データ種別のみ 2:履歴存在パターンのみ
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.12.3  新規作成 by 末永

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
	xStr = xStr & " FROM M_仕入実績DLﾊﾟﾀｰﾝ WITH(NOLOCK)"
	xStr = xStr & " WHERE 企業CD IN(0,?) "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)   '企業CD
	xStr = xStr & " AND 店舗CD IN (0,?) "
	Call xParameterList.AddNumeric(aplngLogonTenpoCd,4,0)   '店舗CD
	xStr = xStr & " AND 特定ﾕｰｻﾞID IN ('',?) "
	Call xParameterList.AddVarChar(apstrLogonUserId,8)      '特定ﾕｰｻﾞID
	xStr = xStr & " AND 機能区分 IN (9,?)"
	Call xParameterList.AddNumeric(Right(Session("PROCID"),1),1,0)  '機能区分
	xStr = xStr & " AND 画面表示ﾌﾗｸﾞ = 1"

	If rGetConfig <> 2 Then
		xStr = xStr & " AND ﾊﾟﾀｰﾝCD NOT IN ("
		xStr = xStr & " (SELECT ﾊﾟﾀｰﾝCD FROM "
		xStr = xStr & " M_仕入実績DL_未使用ﾊﾟﾀｰﾝ TBL_SUB"
		xStr = xStr & "	WHERE TBL_SUB.企業CD = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)   '企業CD	
		xStr = xStr & " AND TBL_SUB.店舗CD = ?"
		Call xParameterList.AddNumeric(aplngLogonTenpoCd,4,0)   '店舗CD
		xStr = xStr & " AND TBL_SUB.利用ﾕｰｻﾞID = ?"
		Call xParameterList.AddVarChar(apstrLogonUserId,8)      '特定ﾕｰｻﾞID
		xStr = xStr & " ))"
		xStr = xStr & " AND NOT (企業CD = 0 AND ﾍｯﾀﾞﾃﾞｰﾀ有無区分 <> 0)"
	End If

	If Trim(Session("wk_ComType")) = CON_TENPO Or apintFcMode = G_CON_FC_MODE_SEE Then
		'ジー機能、店舗ユーザの場合は本部単価項目を含むパターンを除外
		xStr = xStr & " AND ( 企業CD = 0"
		xStr = xStr & "		  OR NOT EXISTS("
		xStr = xStr & "			SELECT M_仕入実績DLﾊﾟﾀｰﾝ詳細.ﾊﾟﾀｰﾝCD FROM M_仕入実績DLﾊﾟﾀｰﾝ詳細"
		xStr = xStr & "			WHERE M_仕入実績DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD = M_仕入実績DLﾊﾟﾀｰﾝ詳細.ﾊﾟﾀｰﾝCD"
		xStr = xStr & "			AND 本部単価項目ﾌﾗｸﾞ = 1"
		xStr = xStr & "		  )"
		xStr = xStr & "     )"
	End If
	If rGetConfig = 2 Then
        xStr = xStr & " AND EXISTS ( "
        xStr = xStr & " SELECT * FROM L_仕入実績DL定期出力結果 "
        xStr = xStr & " WHERE L_仕入実績DL定期出力結果.ﾊﾟﾀｰﾝCD = M_仕入実績DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD) "
    End If
	xStr = xStr & " ORDER BY"
	xStr = xStr & " 企業CD"
	xStr = xStr & " ,CASE WHEN 企業CD = 0 THEN 表示順 ELSE ﾊﾟﾀｰﾝCD END ASC"

	Select Case cfMkArraySearchData_Param(xStr, xParameterList, rListCnt, rListTbl, "afGetDLPatternList(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select
	
	Set xParameterList = Nothing
	
	afGetDLPatternList = True
	
End Function

Function afInsertWorkPatternSearchData()
'************************************************************************
'*  関数名      : Function afInsertWorkPatternSearchData
'*  機能概要    : 入力された検索条件のワークテーブル登録処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
'*              : Rev 16.6.15  No.16_007 ホンダ開発(#208) 検索条件追加対応・ファイル出力先フォルダパスを追加 by 吉村
'*              : Rev 20.8.19  No.130 仕入実績ダウンロード検索条件への「使用日」項目追加（s-1058） by 吉村み
'************************************************************************
    Dim xParameterList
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

	If Request("hidCreateDate") = Empty Then
		apstrCreateDate = cfSetDateTime()
	Else
		apstrCreateDate = Request("hidCreateDate")
	End If
	'ワークテーブル事前削除(検索条件)
	If Not(afDeleteSearchConfig) Then
		Exit Function
	End If

	'WS_仕入実績DL_検索条件登録処理
	Set xParameterList = New ParameterList
	xStr = ""
    xStr = xStr & "INSERT INTO [WS_仕入実績DL_検索条件] "
    xStr = xStr & "([SESSIONID]"
    xStr = xStr & ",[作成日時]"
    xStr = xStr & ",[サーバー名]"
    xStr = xStr & ",[ﾊﾟﾀｰﾝCD]"
    If Request("hidStep") = 0 Then
        xStr = xStr & ",[検索実行ﾕｰｻﾞ企業CD]"
        xStr = xStr & ",[検索実行ﾕｰｻﾞID]"
        xStr = xStr & ",[機能区分]"
        xStr = xStr & ",[DLﾌｧｲﾙ名]"
        xStr = xStr & ",[圧縮形式]"
        xStr = xStr & ",[対象日付区分]"
        xStr = xStr & ",[対象期間区分]"
    End If
    xStr = xStr & ",[対象期間From]"
    xStr = xStr & ",[対象期間To]"
    xStr = xStr & ",[対象企業CD]"
    xStr = xStr & ",[対象店舗CD]"
    xStr = xStr & ",[店舗条件反転フラグ]"
    xStr = xStr & ",[伝票区分]"
    xStr = xStr & ",[食材コード区分]"
    xStr = xStr & ",[食材コードFrom]"
    xStr = xStr & ",[食材コードTo]"
    xStr = xStr & ",[食材名称]"
    xStr = xStr & ",[本部単価項目出力ﾌﾗｸﾞ]"
    xStr = xStr & ",[自社管理項目]"
    xStr = xStr & ",[実施日From]"
    xStr = xStr & ",[実施日To]"
    xStr = xStr & ",[提供時間CD]"
    xStr = xStr & ",[ファイル出力先フォルダパス]"
    xStr = xStr & ") VALUES "
    xStr = xStr & "(?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)			'<<SESSIONID, varchar(20),>"
    xStr = xStr & ",?"
    Call xParameterList.AddVarchar(apstrCreateDate, 19)				'<作成日時, varchar(19),>"
    xStr = xStr & ",?"
    Call xParameterList.AddVarchar(cfGetServerName(), 20)			'<サーバー名, varchar(20),>"
    xStr = xStr & ",?"
    Call xParameterList.AddNumeric(cfNullToDefault(Request("selDownLoadPattern"),Request("hidPatternCd")), 5, 0)		'<ﾊﾟﾀｰﾝCD, numeric(5,0),>"
    If Request("hidStep") = 0 Then
        xStr = xStr & ",?"
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)															'<検索実行ﾕｰｻﾞ企業CD, numeric(8,0),>"
        xStr = xStr & ",?"
        Call xParameterList.AddVarchar(apstrLogonUserId, 8)																'<検索実行ﾕｰｻﾞID, varchar(8),>"
        xStr = xStr & ",?"
        Call xParameterList.AddNumeric(Right(SESSION("PROCID"),1), 1, 0)												'<機能区分, numeric(1,0),>"
        xStr = xStr & ",?"
        Call xParameterList.AddVarchar(apstrDLFileName, 50)																'<DLﾌｧｲﾙ名, varchar(50),>"
        xStr = xStr & ",?"
        Call xParameterList.AddNumeric(cfNullToZero(Request("rdoPressFormat")), 1, 0)									'<圧縮形式, numeric(1,0),>"
        xStr = xStr & ",?"
        Call xParameterList.AddNumeric(cfNullToZero(Request("rdoDatetype")), 1, 0)										'<対象日付区分, numeric(1,0),>"
        xStr = xStr & ",?"
        If cfNullToZero(Request("rdoDateMode")) = 3 Then
            Call xParameterList.AddNumeric(2, 1, 0)																		'<対象期間区分, numeric(1,0),>"
        Else
            Call xParameterList.AddNumeric(cfNullToZero(Request("rdoDateMode")), 1, 0)									'<対象期間区分, numeric(1,0),>"
        End If
    End If
    If cfNullToZero(Request("rdoDatetype")) = 4 Then
        xStr = xStr & ",''"
        xStr = xStr & ",''"
    Else
        '対象日付区分が「使用日」以外の場合のみセット
        xStr = xStr & ",?"
        Call xParameterList.AddVarchar(cfNullToDefault(Request("hidDLTargetDateFrom"),""), 10)								'<対象期間From, varchar(10),>"
        xStr = xStr & ",?"
        Call xParameterList.AddVarchar(cfNullToDefault(Request("hidDLTargetDateTo"),cfNullToDefault(Request("hidDLTargetDateFrom"),"")), 10)	'<対象期間To, varchar(10),>"
    End If
    xStr = xStr & ",?"
    If ((apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER) And Trim(Session("wk_ComType")) = CON_HONBU) Or apintFcMode = G_CON_FC_MODE_SVR Then
        Call xParameterList.AddNumeric(cfNullToZero(Request("selKigyo")), 8, 0)											'<対象企業CD, numeric(8,0),>"
    Else
        Call xParameterList.AddNumeric(0, 8, 0)																			'<対象企業CD, numeric(8,0),>"
    End If
    xStr = xStr & ",?"
    If Trim(Session("wk_ComType")) = CON_HONBU Or apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER Or apintFcMode = G_CON_FC_MODE_SVR Then
        Call xParameterList.AddNumeric(0, 4, 0)																			'<対象店舗CD, numeric(4,0),>"
    Else
        Call xParameterList.AddNumeric(aplngLogonTenpoCd, 4, 0)															'<対象店舗CD, numeric(4,0),>"
    End If
    xStr = xStr & ",?"
    Call xParameterList.AddNumeric(cfNullToZero(Request("chkSelectTenpo_Reverse")), 1, 0)								'<店舗条件反転フラグ, numeric(1,0),>"
    xStr = xStr & ",?"
    Call xParameterList.AddNumeric(cfNullToZero(Request("rdoDenpyoKbn")), 1, 0)											'<伝票区分, numeric(1,0),>"
    xStr = xStr & ",?"
    If cfNullToDefault(Request("txtShokuzaiCodeFrom"),"") = "" And _
        cfNullToDefault(Request("txtShokuzaiCodeTo"),"") = "" And _
        cfNullToDefault(Request("txtShokuzaiCodeMulti"),"") = "" And _
        apstrShokuzaiName = "" Then
        Call xParameterList.AddNumeric(0, 1, 0)																			'<食材コード区分, numeric(1,0),>"
    Else
        Call xParameterList.AddNumeric(cfNullToZero(Request("rdoShokuzaiCodeSitei")), 1, 0)								'<食材コード区分, numeric(1,0),>"
    End If
    xStr = xStr & ",?"
    Call xParameterList.AddVarchar(cfNullToDefault(Request("txtShokuzaiCodeFrom"),""), 13)								'<食材コードFrom, varchar(13),>"
    xStr = xStr & ",?"
    Call xParameterList.AddVarchar(cfNullToDefault(Request("txtShokuzaiCodeTo"),""), 13)								'<食材コードTo, varchar(13),>"
    xStr = xStr & ",?"
    Call xParameterList.AddVarchar(apstrShokuzaiName, 50)																'<食材名称, varchar(50),>"
    xStr = xStr & ",?"
    If Trim(Session("wk_ComType")) = CON_TENPO Or apintFcMode = G_CON_FC_MODE_SEE Then
        Call xParameterList.AddNumeric(0, 1, 0)																			'<本部単価項目出力ﾌﾗｸﾞ, numeric(1,0),>"
    Else
        Call xParameterList.AddNumeric(1, 1, 0)																			'<本部単価項目出力ﾌﾗｸﾞ, numeric(1,0),>"
    End If
    If cfNullToZero(Request("hidBlnItemSoftMerit")) = 1 Then
        'ソフメリ項目有の場合のみセット
        xStr = xStr & ",?"
        Call xParameterList.AddVarchar(apstrJishaKanriKoumoku, 50)															'<自社管理項目, varchar(50),>"
    Else
        xStr = xStr & ",''"
    End If
    If cfNullToZero(Request("rdoDatetype")) = 4 Then
        '対象日付区分が「使用日」の場合、対象期間の入力値からセット
        xStr = xStr & ",?"
        xStr = xStr & ",?"
        Call xParameterList.AddVarchar(cfNullToDefault(Request("hidDLTargetDateFrom"),""), 10)								'<対象期間From, varchar(10),>"
        Call xParameterList.AddVarchar(cfNullToDefault(Request("hidDLTargetDateTo"),cfNullToDefault(Request("hidDLTargetDateFrom"),"")), 10)	'<対象期間To, varchar(10),>"
    Else
        'それ以外の場合、実施日の入力値からセット  
        If cfNullToZero(Request("hidBlnItemSoftMerit")) = 1 Then  
            'ソフメリ項目有の場合のみセット
            xStr = xStr & ",?"
            xStr = xStr & ",?"
            Call xParameterList.AddVarchar(cfNullToDefault(Request("dateJisshiDateFrom"),""), 10)								'<実施日From, varchar(10),>"
            Call xParameterList.AddVarchar(cfNullToDefault(Request("dateJisshiDateTo"),""), 10)									'<実施日To, varchar(10),>"
        Else
            xStr = xStr & ",''"
            xStr = xStr & ",''"
        End If
    End If
    If cfNullToZero(Request("hidBlnItemSoftMerit")) = 1 Then
        'ソフメリ項目有の場合のみセット
        xStr = xStr & ",?"
        Call xParameterList.AddNumeric(cfTryCLng(Request("lngTeikyoTime"), 0), 8, 0)										'<提供時間CD, numeric(8,0),>"
    Else
        xStr = xStr & ",0"
    End If
    xStr = xStr & ",?"
    Call xParameterList.AddVarchar(Server.MapPath(G_CON_ALIAS_FILE_BACKUP) & "\tsf170\ASP", 100)						'<ファイル出力先フォルダパス, varchar(100),>"
    xStr = xStr & ")"
    
    'INSERT実行
    If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertWorkPatternSearchData(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apstrMessage = MSG_ERR001
	    Set xParameterList = Nothing
	    Exit Function
    End If
    Set xParameterList = Nothing  
	If Trim(Session("wk_ComType")) <> CON_TENPO Then
		'WS_仕入実績DL_検索条件_選択地区登録処理
		If Not(afInsertWorkChikuSelect(Request("selChiku"))) Then
			Exit Function
		End If 
		'WS_仕入実績DL_検索条件_選択業態登録処理
		If Not(afInsertWorkGyotaiSelect(Request("selGyotai"))) Then
			Exit Function
		End If 
		'WS_仕入実績DL_検索条件_選択店舗登録処理
		If Not(afInsertWorkTenpoSelect(Request("selTenpo"))) Then
			Exit Function
		End If 			
	End If
	'WS_仕入実績DL_検索条件_選択部門登録処理
	If Not(afInsertWorkBumonSelect(Request("selBumon"))) Then
		Exit Function
	End If

	'WS_仕入実績DL_検索条件_選択仕入先登録処理
	If Not(afInsertWorkShiiresakiSelect(Request("selShiiresaki"))) Then
		Exit Function
	End If 		
	
	'WS_仕入実績DL_検索条件_選択科目登録処理
	If Not(afInsertWorkKamokuSelect(Request("selKamoku"))) Then
		Exit Function
	End If 		
	
	'WS_仕入実績DL_検索条件_選択大分類登録処理
	If Not(afInsertWorkShokuzaiDaiBunruiSelect(Request("idDaiChuBunruiSelector"))) Then
		Exit Function
	End If 		
	'WS_仕入実績DL_検索条件_選択中分類登録処理
	If Not(afInsertWorkShokuzaiChuBunruiSelect(Request("idDaiChuBunruiSelector"))) Then
		Exit Function
	End If 		

	If Request("rdoShokuzaiCodeSitei") = "2" Then
		'入力食材コード登録処理
		If Not(afInsertWorkShokuzaiCode(2,Request("txtShokuzaiCodeMulti"))) Then
			Exit Function
		End If
	End If
    	
	afInsertWorkPatternSearchData = True
	
End Function

Function afInsertWorkChikuSelect(vChikuCdList)
'************************************************************************
'*	関数名			: Function afInsertWorkChikuSelect
'*	機能概要		: 検索条件_選択地区ワークテーブル登録
'*	引数			: vChikuList: 地区CDリスト
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.12.3  新規作成 by 末永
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
		xStr = "INSERT INTO [WS_仕入実績DL_検索条件_選択地区]("
		xStr = xStr & " [SESSIONID]"
		xStr = xStr & ",[作成日時]"
		xStr = xStr & ",[サーバー名]"
		xStr = xStr & ",[選択企業CD]"
		xStr = xStr & ",[選択地区CD]"
		xStr = xStr & ") VALUES ( "
		xStr = xStr & " ?"
		xStr = xStr & ",?"
		xStr = xStr & ",?"
		xStr = xStr & ",?"
		xStr = xStr & ",?"
		xStr = xStr & ")"
		Call xParameterList.AddVarchar(Session.SessionID,20)				'SESSIONID
		Call xParameterList.AddVarchar(apstrCreateDate,19)					'作成日時	
		Call xParameterList.AddVarchar(cfGetServerName(),20)				'サーバー名	
		Call xParameterList.AddNumeric(Left(Trim(xChikuTbl(xIdx)),8),8,0)	'選択企業CD
		Call xParameterList.AddNumeric(Right(Trim(xChikuTbl(xIdx)),4),4,0)	'選択地区CD	
		
		'INSERT実行
		If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertWorkChikuSelect(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			apstrMessage = MSG_ERR001		
			Set xParameterList = Nothing
			Exit Function
		End If
		xParameterList.Clear()		
    Next
    Set xParameterList = Nothing  	
	
	afInsertWorkChikuSelect = True

End Function

Function afInsertWorkGyotaiSelect(vGyotaiCdList)
'************************************************************************
'*	関数名			: Function afInsertWorkGyotaiSelect
'*	機能概要		: 検索条件_選択業態ワークテーブル登録
'*	引数			: vGyotaiList: 業態CDリスト
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.12.3  新規作成 by 末永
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
		xStr = "INSERT INTO [WS_仕入実績DL_検索条件_選択業態]("
		xStr = xStr & " [SESSIONID]"
		xStr = xStr & ",[作成日時]"
		xStr = xStr & ",[サーバー名]"
		xStr = xStr & ",[選択企業CD]"
		xStr = xStr & ",[選択業態CD]"
		xStr = xStr & ") VALUES ( "
		xStr = xStr & " ?"
		xStr = xStr & ",?"
		xStr = xStr & ",?"
		xStr = xStr & ",?"
		xStr = xStr & ",?"
		xStr = xStr & ")"
		Call xParameterList.AddVarchar(Session.SessionID,20)				'SESSIONID
		Call xParameterList.AddVarchar(apstrCreateDate,19)					'作成日時	
		Call xParameterList.AddVarchar(cfGetServerName(),20)				'サーバー名	
		Call xParameterList.AddNumeric(Left(Trim(xGyotaiTbl(xIdx)),8),8,0)	'選択企業CD
		Call xParameterList.AddNumeric(Right(Trim(xGyotaiTbl(xIdx)),4),4,0)	'選択業態CD	
		'INSERT実行
		If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertWorkGyotaiSelect(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			apstrMessage = MSG_ERR001		
			Set xParameterList = Nothing
			Exit Function
		End If
		xParameterList.Clear()
    Next
    Set xParameterList = Nothing  	  	
	
	afInsertWorkGyotaiSelect = True

End Function

Function afInsertWorkTenpoSelect(vTenpoIdxList)
'************************************************************************
'*	関数名			: Function afInsertWorkTenpoSelect
'*	機能概要		: 検索条件_選択店舗ワークテーブル登録
'*	引数			: vTenpoList: 店舗CDリスト
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.12.3  新規作成 by 末永
'*              : Rev 17.8.22   No.17_039 SVRログイン時の絞り込み条件に ﾛｸﾞｵﾝﾕｰｻﾞID 追加 by 松尾
'************************************************************************
	Dim xRcdCount
	Dim xParameterList
	
	afInsertWorkTenpoSelect = False

	If Left(vTenpoIdxList,1) = "0" Then
		afInsertWorkTenpoSelect = True
		Exit Function
	End If
		
	Set xParameterList = New ParameterList
	xStr = "INSERT INTO [WS_仕入実績DL_検索条件_選択店舗]("
	xStr = xStr & " [SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[サーバー名]"
	xStr = xStr & ",[選択企業CD]"
	xStr = xStr & ",[選択店舗CD]"
	xStr = xStr & ") SELECT "
	xStr = xStr & " ?"
	xStr = xStr & ",?"
	xStr = xStr & ",?"
    Call xParameterList.AddVarchar(Session.SessionID,20)				'SESSIONID
	Call xParameterList.AddVarchar(apstrCreateDate,19)					'作成日時	
	Call xParameterList.AddVarchar(cfGetServerName(),20)				'サーバー名
	xStr = xStr & ",[表示企業CD]"
	xStr = xStr & ",[表示店舗CD]"
	If CLng(Right(Session("PROCID"),1)) = G_CON_FC_MODE_NORMAL Then
		xStr = xStr & " FROM [MT_店舗選択表示] WITH(NOLOCK)"
	ElseIf CLng(Right(Session("PROCID"),1)) = G_CON_FC_MODE_SEE Then
		xStr = xStr & " FROM [MT_店舗選択表示_See] WITH(NOLOCK)"
	ElseIf CLng(Right(Session("PROCID"),1)) = G_CON_FC_MODE_SER Then
		xStr = xStr & " FROM [MT_店舗選択表示_Sor] WITH(NOLOCK)"
	ElseIf CLng(Right(Session("PROCID"),1)) = G_CON_FC_MODE_SVR Then
		xStr = xStr & " FROM [MT_店舗選択表示_Svr] WITH(NOLOCK)"
	End If
	xStr = xStr & " WHERE ﾛｸﾞｵﾝ企業CD = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)				'企業CD	
    If apintFcMode = G_CON_FC_MODE_SVR Then
        xStr = xStr & " AND ﾛｸﾞｵﾝﾕｰｻﾞID = ?"
        Call xParameterList.AddVarchar(apstrLogonUserId,8)			    'ﾛｸﾞｵﾝﾕｰｻﾞID
    End If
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

Function afInsertWorkBumonSelect(vBumonCdList)
'************************************************************************
'*	関数名			: Function afInsertWorkBumonSelect
'*	機能概要		: 検索条件_選択部門ワークテーブル登録
'*	引数			: vBumonList: 部門CDリスト
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.12.3  新規作成 by 末永
'*                  : Rev 17.1.12 部門選択時、文字化けにより内部エラーが発生する不具合修正 by 末永
'************************************************************************
	Dim xIdx
	Dim xRcdCount
	Dim xParameterList
	Dim xBumonTbl
    Dim objBASP

	afInsertWorkBumonSelect = False
	
    Set objBASP = Server.CreateObject("BASP21")

	xBumonTbl = Split(objBASP.Base64(vBumonCdList,5),",",-1,1)
	If xBumonTbl(0) = "0" Then
		afInsertWorkBumonSelect = True
		Exit Function
	End If
	Set xParameterList = New ParameterList
	For xIdx = 0 To UBound(xBumonTbl,1)

		xStr = "INSERT INTO [WS_仕入実績DL_検索条件_選択部門]("
		xStr = xStr & " [SESSIONID]"
		xStr = xStr & ",[作成日時]"
		xStr = xStr & ",[サーバー名]"
		xStr = xStr & ",[選択企業CD]"
		xStr = xStr & ",[選択店舗CD]"
		xStr = xStr & ",[選択部門CD]"
		xStr = xStr & ") SELECT "
		xStr = xStr & " ?"
		xStr = xStr & ",?"
		xStr = xStr & ",?"
		Call xParameterList.AddVarchar(Session.SessionID,20)				'SESSIONID
		Call xParameterList.AddVarchar(apstrCreateDate,19)					'作成日時	
		Call xParameterList.AddVarchar(cfGetServerName(),20)				'サーバー名			
		xStr = xStr & ",[企業CD]"
		xStr = xStr & ",[店舗CD]"
		xStr = xStr & ",[部門CD]"
		xStr = xStr & " FROM [M_部門] WITH(NOLOCK)"
		If CLng(Right(SESSION("PROCID"),1)) = G_CON_FC_MODE_NORMAL Then
			xStr = xStr & " WHERE 企業CD = ?"
			Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)       '企業CD
		Else
			xStr = xStr & " WHERE EXISTS "
			xStr = xStr & "(SELECT * FROM ("
			xStr = xStr & cfGetSelectedTenpoSubQuery_Param(Right(SESSION("PROCID"),1), aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, Request("selKigyo"), Request("selTenpo"), xParameterList)
			xStr = xStr & ") AS WK_店舗"
			xStr = xStr & " WHERE WK_店舗.企業CD = [M_部門].[企業CD]"
			xStr = xStr & " AND WK_店舗.店舗CD = [M_部門].[店舗CD]"
			xStr = xStr & ")"
		End If
		If Trim(Session("ComType")) = CON_TENPO Then
			xStr = xStr & " AND 店舗CD = ?"
			Call xParameterList.AddNumeric(aplngLogonTenpoCd,4,0)					'店舗CD		
		End If
		xStr = xStr & " AND 部門CD = ?"
		xStr = xStr & " AND 部門名称 = ?"		
		Call xParameterList.AddNumeric(Left(Trim(xBumonTbl(xIdx)),4),4,0)	'部門CD
		Call xParameterList.AddVarChar(Mid(Trim(xBumonTbl(xIdx)),5),50)		'部門名称
		'INSERT実行
		If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertWorkBumonSelect(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			apstrMessage = MSG_ERR001		
			Set xParameterList = Nothing
			Exit Function
		End If
		xParameterList.Clear()
	Next
	Set xParameterList = Nothing

	afInsertWorkBumonSelect = True

End Function

Function afInsertWorkShiiresakiSelect(vShiiresakiCdList)
'************************************************************************
'*	関数名			: Function afInsertWorkShiiresakiSelect
'*	機能概要		: 検索条件_選択仕入先ワークテーブル登録
'*	引数			: vShiiresakiList: 仕入先CDリスト
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.12.3  新規作成 by 末永
'************************************************************************
	Dim xIdx
	Dim xRcdCount
	Dim xParameterList
	Dim xShiiresakiTbl
	afInsertWorkShiiresakiSelect = False
	
	xShiiresakiTbl = Split(vShiiresakiCdList,",",-1,1)
	If xShiiresakiTbl(0) = "0" Then
		afInsertWorkShiiresakiSelect = True
		Exit Function
	End If 
	
	Set xParameterList = New ParameterList
	
	For xIdx = 0 To UBound(xShiiresakiTbl,1)
		xStr = "INSERT INTO [WS_仕入実績DL_検索条件_選択仕入先]("
		xStr = xStr & " [SESSIONID]"
		xStr = xStr & ",[作成日時]"
		xStr = xStr & ",[サーバー名]"
		xStr = xStr & ",[選択仕入先CD]"
		xStr = xStr & ") VALUES ( "
		xStr = xStr & " ?"
		xStr = xStr & ",?"
		xStr = xStr & ",?"
		xStr = xStr & ",?"
		xStr = xStr & ")"
		Call xParameterList.AddVarchar(Session.SessionID,20)				'SESSIONID
		Call xParameterList.AddVarchar(apstrCreateDate,19)					'作成日時
		Call xParameterList.AddVarchar(cfGetServerName(),20)				'サーバー名	
		Call xParameterList.AddNumeric(xShiiresakiTbl(xIdx),8,0)			'選択仕入先CD
		'INSERT実行
		If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertWorkShiiresakiSelect(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			apstrMessage = MSG_ERR001		
			Set xParameterList = Nothing
			Exit Function
		End If
		xParameterList.Clear()		
    Next
    Set xParameterList = Nothing  	
	
	afInsertWorkShiiresakiSelect = True

End Function

Function afInsertWorkKamokuSelect(vKamokuCdList)
'************************************************************************
'*	関数名			: Function afInsertWorkKamokuSelect
'*	機能概要		: 検索条件_選択科目ワークテーブル登録
'*	引数			: vKamokuList: 科目CDリスト
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.12.3  新規作成 by 末永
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
		xStr = "INSERT INTO [WS_仕入実績DL_検索条件_選択科目]("
		xStr = xStr & " [SESSIONID]"
		xStr = xStr & ",[作成日時]"
		xStr = xStr & ",[サーバー名]"
		xStr = xStr & ",[選択企業CD]"
		xStr = xStr & ",[選択科目CD]"
		xStr = xStr & ") VALUES ( "
		xStr = xStr & " ?"
		xStr = xStr & ",?"
		xStr = xStr & ",?"
		xStr = xStr & ",?"
		xStr = xStr & ",?"
		xStr = xStr & ")"
		Call xParameterList.AddVarchar(Session.SessionID,20)				'SESSIONID
		Call xParameterList.AddVarchar(apstrCreateDate,19)					'作成日時	
		Call xParameterList.AddVarchar(cfGetServerName(),20)				'サーバー名	
		Call xParameterList.AddNumeric(Left(Trim(xKamokuTbl(xIdx)),8),8,0)	'選択企業CD
		Call xParameterList.AddNumeric(Right(Trim(xKamokuTbl(xIdx)),4),4,0)	'選択科目CD	
		'INSERT実行
		If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertWorkKamokuSelect(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
			apstrMessage = MSG_ERR001		
			Set xParameterList = Nothing
			Exit Function
		End If
		xParameterList.Clear()
    Next
    Set xParameterList = Nothing  	
	
	afInsertWorkKamokuSelect = True

End Function

Function afInsertWorkShokuzaiDaiBunruiSelect(ByVal vShokuzaiBunruiCdList)
'************************************************************************
'*	関数名			: Function afInsertWorkShokuzaiDaiBunruiSelect
'*	機能概要		: 検索条件_選択大分類ワークテーブル登録
'*	引数			: vShokuzaiDaiBunruiList: 大分類CDリスト
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.12.3  新規作成 by 末永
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
			xShokuzaiDaiBunruiTbl(xIdx) = CLng(Mid(Trim(xTemp(xIdx)),9,4))
			xShokuzaiChuBunruiTbl(xIdx) = CLng(Right(Trim(xTemp(xIdx)),4))
			If xShokuzaiDaiBunruiTbl(xIdx) <> 0 And xShokuzaiChuBunruiTbl(xIdx) = 0 Then
				Set xParameterList = New ParameterList
				xStr = "INSERT INTO [WS_仕入実績DL_検索条件_選択大分類]("
				xStr = xStr & " [SESSIONID]"
				xStr = xStr & ",[作成日時]"
				xStr = xStr & ",[サーバー名]"
				xStr = xStr & ",[選択企業CD]"
				xStr = xStr & ",[選択大分類CD]"
				xStr = xStr & ") VALUES ("
				xStr = xStr & " ?"
				xStr = xStr & ",?"
				xStr = xStr & ",?"
				xStr = xStr & ",?"
				xStr = xStr & ",?"
				xStr = xStr & ")"
				Call xParameterList.AddVarchar(Session.SessionID,20)				'SESSIONID
				Call xParameterList.AddVarchar(apstrCreateDate,19)					'作成日時	
				Call xParameterList.AddVarchar(cfGetServerName(),20)				'サーバー名	
				Call xParameterList.AddNumeric(xKigyoCdTbl(xIdx),8,0)				'選択企業CD
				Call xParameterList.AddNumeric(xShokuzaiDaiBunruiTbl(xIdx),4,0)		'選択大分類CD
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
'*	更新履歴		: Rev 14.12.3  新規作成 by 末永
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
			xShokuzaiDaiBunruiTbl(xIdx) = CLng(Mid(Trim(xTemp(xIdx)),9,4))
			xShokuzaiChuBunruiTbl(xIdx) = CLng(Right(Trim(xTemp(xIdx)),4))
			If xShokuzaiDaiBunruiTbl(xIdx) <> 0 And xShokuzaiChuBunruiTbl(xIdx) <> 0 Then
				Set xParameterList = New ParameterList
				xStr = "INSERT INTO [WS_仕入実績DL_検索条件_選択中分類]("
				xStr = xStr & " [SESSIONID]"
				xStr = xStr & ",[作成日時]"
				xStr = xStr & ",[サーバー名]"
				xStr = xStr & ",[選択企業CD]"
				xStr = xStr & ",[選択大分類CD]"
				xStr = xStr & ",[選択中分類CD]"
				xStr = xStr & ") VALUES ("
				xStr = xStr & " ?"
				xStr = xStr & ",?"
				xStr = xStr & ",?"
				xStr = xStr & ",?"
				xStr = xStr & ",?"
				xStr = xStr & ",?"
				xStr = xStr & ")"
				Call xParameterList.AddVarchar(Session.SessionID,20)				'SESSIONID
				Call xParameterList.AddVarchar(apstrCreateDate,19)					'作成日時	
				Call xParameterList.AddVarchar(cfGetServerName(),20)				'サーバー名	
				Call xParameterList.AddNumeric(xKigyoCdTbl(xIdx),8,0)				'選択企業CD
				Call xParameterList.AddNumeric(xShokuzaiDaiBunruiTbl(xIdx),4,0)		'選択大分類CD	
				Call xParameterList.AddNumeric(xShokuzaiChuBunruiTbl(xIdx),4,0)		'選択中分類CD	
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
'*	更新履歴		: Rev 14.12.3  新規作成 by 末永
'************************************************************************
	Dim xIdx
	Dim xParameterList
	Dim xRcdCount
	Dim xCodeTbl
	afInsertWorkShokuzaiCode = False
	
	xCodeTbl = Split(vCodeList,vbCrLf,-1,1)
	Set xParameterList = New ParameterList
	For xIdx = 0 To UBound(xCodeTbl,1)
		If xCodeTbl(xIdx) <> "" Then

			xStr = " INSERT INTO [WS_仕入実績DL_検索条件_入力コード]("
			xStr = xStr & " [SESSIONID]"
			xStr = xStr & ",[作成日時]"
			xStr = xStr & ",[サーバー名]"	
			xStr = xStr & ",[入力コード]"
			xStr = xStr & ") VALUES ("
			xStr = xStr & " ?"
			xStr = xStr & ",?"
			xStr = xStr & ",?"		
			xStr = xStr	& ",?"
			xStr = xStr & ")"
			Call xParameterList.AddVarchar(Session.SessionID,20)				'SESSIONID
			Call xParameterList.AddVarchar(apstrCreateDate,19)					'作成日時	
			Call xParameterList.AddVarchar(cfGetServerName(),20)				'サーバー名	
			Call xParameterList.AddVarchar(Trim(xCodeTbl(xIdx)),13)				'入力コード
			'INSERT実行
			If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertWorkShokuzaiCode(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
				apstrMessage = MSG_ERR001
				Set xParameterList = Nothing
				Exit Function
			End If
			xParameterList.Clear()
		End If 	
	Next
	Set xParameterList = Nothing 	
	afInsertWorkShokuzaiCode = True	
	
End Function


Function afDeletePatternInfoWorkData()
'************************************************************************
'*	関数名			: Function afDeletePatternInfoWorkData
'*	機能概要		: パターン詳細＆検索条件ワークテーブル事前削除
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 14.12.3  新規作成 by 末永
'************************************************************************
    Dim xIdx
    Dim xStrTbl(2)
    Dim xParameterList
    Dim xRcdCount

    afDeletePatternInfoWorkData = False
    
	If Not(afDeleteSearchConfig) Then
		Exit Function
	End If

	xStrTbl(0) = " DELETE FROM WS_仕入実績DLﾊﾟﾀｰﾝ              WHERE SESSIONID = ? AND 作成日時 = ? AND サーバー名 = ?"
	xStrTbl(1) = " DELETE FROM WS_仕入実績DLﾊﾟﾀｰﾝ詳細          WHERE SESSIONID = ? AND 作成日時 = ? AND サーバー名 = ?"
	xStrTbl(2) = " DELETE FROM WS_仕入実績DLﾊﾟﾀｰﾝ定期出力設定  WHERE SESSIONID = ? AND 作成日時 = ? AND サーバー名 = ?"
    For xIdx = 0 To UBound(xStrTbl,1)
		Set xParameterList = New ParameterList
		
		Call xParameterList.AddVarchar(Session.SessionID,20)	'SESSIONID
		Call xParameterList.AddVarchar(apstrCreateDate,19)		'作成日時
		Call xParameterList.AddVarchar(cfGetServerName(),20)	'サーバー名  
		'DELETE実行
		If Not cfExecSql_Param(xStrTbl(xIdx), xParameterList, xRcdCount, "afDeletePatternInfoWorkData(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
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
'*  関数名      : Function afInsertPatternSearchData
'*  機能概要    : パターン検索条件設定のマスタ登録
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
'*              : Rev 16.6.15   No.16_007 ホンダ開発(#208) 検索条件追加対応 by 吉村
'************************************************************************
	Dim xstrUpdateDate
	Dim xParameterList
	Dim xRcdCount
	
	afInsertPatternSearchData = False
	
	xstrUpdateDate = cfSetDatetime()
	
	'M_仕入実績DL_検索条件
	Set xParameterList = New ParameterList
	xStr =  " INSERT INTO M_仕入実績DL_検索条件("
	xStr = xStr & " [ﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[対象企業CD]"
	xStr = xStr & ",[対象店舗CD]"
	xStr = xStr & ",[店舗条件反転フラグ]"
	xStr = xStr & ",[伝票区分]"
	xStr = xStr & ",[食材コード区分]"
	xStr = xStr & ",[食材コードFrom]"
	xStr = xStr & ",[食材コードTo]"
	xStr = xStr & ",[食材名称]"
	xStr = xStr & ",[自社管理項目]"
	xStr = xStr & ",[提供時間CD]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付]"
	xStr = xStr & ") "
	xStr = xStr & "SELECT "
	xStr = xStr & " ?"
	Call xParameterList.AddNumeric(vPatternCd,5,0)				'ﾊﾟﾀｰﾝCD
	xStr = xStr & ",[対象企業CD]"
	xStr = xStr & ",[対象店舗CD]"
	xStr = xStr & ",[店舗条件反転フラグ]"
	xStr = xStr & ",[伝票区分]"
	xStr = xStr & ",[食材コード区分]"
	xStr = xStr & ",[食材コードFrom]"
	xStr = xStr & ",[食材コードTo]"
	xStr = xStr & ",[食材名称]"
	xStr = xStr & ",[自社管理項目]"
	xStr = xStr & ",[提供時間CD]"
	xStr = xStr & ",?"
	Call xParameterList.AddVarchar(apstrLogonUserId,8)			'ﾕｰｻﾞID
	xStr = xStr & ",?"
	Call xParameterList.AddVarchar(xstrUpdateDate,19)			'更新日付
	xStr = xStr & " FROM WS_仕入実績DL_検索条件 "
	xStr = xStr & " WHERE "
	xStr = xStr & " [SESSIONID] = ?"
	xStr = xStr & " AND [作成日時] = ?"
	xStr = xStr & " AND [サーバー名] = ?"
	Call xParameterList.AddVarchar(Session.SessionID,20)		'SESSIONID
	Call xParameterList.AddVarchar(apstrCreateDate,19)			'作成日時
	Call xParameterList.AddVarchar(cfGetServerName(),20)		'サーバー名
    'INSERT実行
	If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afDeletePatternInfoWorkData(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apstrMessage = MSG_ERR001		
		Set xParameterList = Nothing
		Exit Function
	End If
    xParameterList.Clear
	
	'M_仕入実績DL_検索条件_選択地区
	xStr = " INSERT INTO M_仕入実績DL_検索条件_選択地区("
	xStr = xStr & " [ﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[選択企業CD]"
	xStr = xStr & ",[選択地区CD]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付]"
	xStr = xStr & ") SELECT "
	xStr = xStr & " ?"
	xStr = xStr & ",[選択企業CD]"
	xStr = xStr & ",[選択地区CD]"
	xStr = xStr & ",?"
	xStr = xStr & ",?"
	xStr = xStr & " FROM WS_仕入実績DL_検索条件_選択地区 "
	xStr = xStr & " WHERE "
	xStr = xStr & " [SESSIONID] = ?"
	xStr = xStr & " AND [作成日時] = ?"
	xStr = xStr & " AND [サーバー名] = ?"
	Call xParameterList.AddNumeric(vPatternCd,5,0)				'ﾊﾟﾀｰﾝCD
	Call xParameterList.AddVarchar(apstrLogonUserId,8)			'ﾕｰｻﾞID
	Call xParameterList.AddVarchar(xstrUpdateDate,19)			'更新日付	
	Call xParameterList.AddVarchar(Session.SessionID,20)		'SESSIONID
	Call xParameterList.AddVarchar(apstrCreateDate,19)			'作成日時
	Call xParameterList.AddVarchar(cfGetServerName(),20)		'サーバー名	
    'INSERT実行
	If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afDeletePatternInfoWorkData(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apstrMessage = MSG_ERR001		
		Set xParameterList = Nothing
		Exit Function
	End If
    xParameterList.Clear
	
	'M_仕入実績DL_検索条件_選択業態
	xStr = " INSERT INTO M_仕入実績DL_検索条件_選択業態("
	xStr = xStr & " [ﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[選択企業CD]"
	xStr = xStr & ",[選択業態CD]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付]"
	xStr = xStr & ") SELECT "
	xStr = xStr & " ?"
	xStr = xStr & ",[選択企業CD]"
	xStr = xStr & ",[選択業態CD]"
	xStr = xStr & ",?"
	xStr = xStr & ",?"
	xStr = xStr & " FROM WS_仕入実績DL_検索条件_選択業態 "
	xStr = xStr & " WHERE "
	xStr = xStr & " [SESSIONID] = ?"
	xStr = xStr & " AND [作成日時] = ?"
	xStr = xStr & " AND [サーバー名] = ?"
	Call xParameterList.AddNumeric(vPatternCd,5,0)				'ﾊﾟﾀｰﾝCD
	Call xParameterList.AddVarchar(apstrLogonUserId,8)			'ﾕｰｻﾞID
	Call xParameterList.AddVarchar(xstrUpdateDate,19)			'更新日付	
	Call xParameterList.AddVarchar(Session.SessionID,20)		'SESSIONID
	Call xParameterList.AddVarchar(apstrCreateDate,19)			'作成日時
	Call xParameterList.AddVarchar(cfGetServerName(),20)		'サーバー名	
    'INSERT実行
	If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afDeletePatternInfoWorkData(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apstrMessage = MSG_ERR001		
		Set xParameterList = Nothing
		Exit Function
	End If
    xParameterList.Clear
	
	'M_仕入実績DL_検索条件_選択店舗
	xStr = " INSERT INTO M_仕入実績DL_検索条件_選択店舗("
	xStr = xStr & " [ﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[選択企業CD]"
	xStr = xStr & ",[選択店舗CD]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付]"
	xStr = xStr & ") SELECT "
	xStr = xStr & " ?"
	xStr = xStr & ",[選択企業CD]"
	xStr = xStr & ",[選択店舗CD]"
	xStr = xStr & ",?"
	xStr = xStr & ",?"
	xStr = xStr & " FROM WS_仕入実績DL_検索条件_選択店舗 "
	xStr = xStr & " WHERE "
	xStr = xStr & " [SESSIONID] = ?"
	xStr = xStr & " AND [作成日時] = ?"
	xStr = xStr & " AND [サーバー名] = ?"
	Call xParameterList.AddNumeric(vPatternCd,5,0)				'ﾊﾟﾀｰﾝCD
	Call xParameterList.AddVarchar(apstrLogonUserId,8)			'ﾕｰｻﾞID
	Call xParameterList.AddVarchar(xstrUpdateDate,19)			'更新日付	
	Call xParameterList.AddVarchar(Session.SessionID,20)		'SESSIONID
	Call xParameterList.AddVarchar(apstrCreateDate,19)			'作成日時
	Call xParameterList.AddVarchar(cfGetServerName(),20)		'サーバー名	
    'INSERT実行
	If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afDeletePatternInfoWorkData(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apstrMessage = MSG_ERR001		
		Set xParameterList = Nothing
		Exit Function
	End If
    xParameterList.Clear
	
	'M_仕入実績DL_検索条件_選択部門
	xStr = " INSERT INTO M_仕入実績DL_検索条件_選択部門("
	xStr = xStr & " [ﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[選択企業CD]"
	xStr = xStr & ",[選択店舗CD]"
	xStr = xStr & ",[選択部門CD]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付]"
	xStr = xStr & ") SELECT "
	xStr = xStr &" ?"
	xStr = xStr & ",[選択企業CD]"
	xStr = xStr & ",[選択店舗CD]"
	xStr = xStr & ",[選択部門CD]"
	xStr = xStr & ",?"
	xStr = xStr & ",?"
	xStr = xStr & " FROM WS_仕入実績DL_検索条件_選択部門 "
	xStr = xStr & " WHERE "
	xStr = xStr & " [SESSIONID] = ?"
	xStr = xStr & " AND [作成日時] = ?"
	xStr = xStr & " AND [サーバー名] = ?"
	Call xParameterList.AddNumeric(vPatternCd,5,0)				'ﾊﾟﾀｰﾝCD
	Call xParameterList.AddVarchar(apstrLogonUserId,8)			'ﾕｰｻﾞID
	Call xParameterList.AddVarchar(xstrUpdateDate,19)			'更新日付	
	Call xParameterList.AddVarchar(Session.SessionID,20)		'SESSIONID
	Call xParameterList.AddVarchar(apstrCreateDate,19)			'作成日時
	Call xParameterList.AddVarchar(cfGetServerName(),20)		'サーバー名
    'INSERT実行
	If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afDeletePatternInfoWorkData(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apstrMessage = MSG_ERR001		
		Set xParameterList = Nothing
		Exit Function
	End If
    xParameterList.Clear

	'M_仕入実績DL_検索条件_選択仕入先
	xStr = " INSERT INTO M_仕入実績DL_検索条件_選択仕入先("
	xStr = xStr & " [ﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[選択仕入先CD]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付]"
	xStr = xStr & ") SELECT "
	xStr = xStr & " ?"
	xStr = xStr & ",[選択仕入先CD]"
	xStr = xStr & ",?"
	xStr = xStr & ",?"
	xStr = xStr & " FROM WS_仕入実績DL_検索条件_選択仕入先 "
	xStr = xStr & " WHERE "
	xStr = xStr & " [SESSIONID] = ?"
	xStr = xStr & " AND [作成日時] = ?"
	xStr = xStr & " AND [サーバー名] = ?"
	Call xParameterList.AddNumeric(vPatternCd,5,0)				'ﾊﾟﾀｰﾝCD
	Call xParameterList.AddVarchar(apstrLogonUserId,8)			'ﾕｰｻﾞID
	Call xParameterList.AddVarchar(xstrUpdateDate,19)			'更新日付	
	Call xParameterList.AddVarchar(Session.SessionID,20)		'SESSIONID
	Call xParameterList.AddVarchar(apstrCreateDate,19)			'作成日時
	Call xParameterList.AddVarchar(cfGetServerName(),20)		'サーバー名	
    'INSERT実行
	If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afDeletePatternInfoWorkData(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apstrMessage = MSG_ERR001		
		Set xParameterList = Nothing
		Exit Function
	End If
    xParameterList.Clear

	'M_仕入実績DL_検索条件_選択科目
	xStr = " INSERT INTO M_仕入実績DL_検索条件_選択科目("
	xStr = xStr & " [ﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[選択企業CD]"
	xStr = xStr & ",[選択科目CD]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付]"
	xStr = xStr & ") SELECT "
	xStr = xStr & " ?"
	xStr = xStr & ",[選択企業CD]"
	xStr = xStr & ",[選択科目CD]"
	xStr = xStr & ",?"
	xStr = xStr & ",?"
	xStr = xStr & " FROM WS_仕入実績DL_検索条件_選択科目 "
	xStr = xStr & " WHERE "
	xStr = xStr & " [SESSIONID] = ?"
	xStr = xStr & " AND [作成日時] = ?"
	xStr = xStr & " AND [サーバー名] = ?"
	Call xParameterList.AddNumeric(vPatternCd,5,0)				'ﾊﾟﾀｰﾝCD
	Call xParameterList.AddVarchar(apstrLogonUserId,8)			'ﾕｰｻﾞID
	Call xParameterList.AddVarchar(xstrUpdateDate,19)			'更新日付	
	Call xParameterList.AddVarchar(Session.SessionID,20)		'SESSIONID
	Call xParameterList.AddVarchar(apstrCreateDate,19)			'作成日時
	Call xParameterList.AddVarchar(cfGetServerName(),20)		'サーバー名
    'INSERT実行
	If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afDeletePatternInfoWorkData(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apstrMessage = MSG_ERR001		
		Set xParameterList = Nothing
		Exit Function
	End If
    xParameterList.Clear

	'M_仕入実績DL_検索条件_選択大分類
	xStr = " INSERT INTO M_仕入実績DL_検索条件_選択大分類("
	xStr = xStr & " [ﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[選択企業CD]"
	xStr = xStr & ",[選択大分類CD]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付]"
	xStr = xStr & ") SELECT "
	xStr = xStr & "?"
	xStr = xStr & ",[選択企業CD]"
	xStr = xStr & ",[選択大分類CD]"
	xStr = xStr & ",?"
	xStr = xStr & ",?"
	xStr = xStr & " FROM WS_仕入実績DL_検索条件_選択大分類 "
	xStr = xStr & " WHERE "
	xStr = xStr & " [SESSIONID] = ?"
	xStr = xStr & " AND [作成日時] = ?"
	xStr = xStr & " AND [サーバー名] = ?"
	Call xParameterList.AddNumeric(vPatternCd,5,0)				'ﾊﾟﾀｰﾝCD
	Call xParameterList.AddVarchar(apstrLogonUserId,8)			'ﾕｰｻﾞID
	Call xParameterList.AddVarchar(xstrUpdateDate,19)			'更新日付	
	Call xParameterList.AddVarchar(Session.SessionID,20)		'SESSIONID
	Call xParameterList.AddVarchar(apstrCreateDate,19)			'作成日時
	Call xParameterList.AddVarchar(cfGetServerName(),20)		'サーバー名	
    'INSERT実行
	If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afDeletePatternInfoWorkData(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apstrMessage = MSG_ERR001		
		Set xParameterList = Nothing
		Exit Function
	End If
    xParameterList.Clear
	
	'M_仕入実績DL_検索条件_選択中分類
	xStr = " INSERT INTO M_仕入実績DL_検索条件_選択中分類("
	xStr = xStr & " [ﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[選択企業CD]"
	xStr = xStr & ",[選択大分類CD]"	
	xStr = xStr & ",[選択中分類CD]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付]"
	xStr = xStr & ") SELECT "
	xStr = xStr & " ?"
	xStr = xStr & ",[選択企業CD]"
	xStr = xStr & ",[選択大分類CD]"	
	xStr = xStr & ",[選択中分類CD]"
	xStr = xStr & ",?"
	xStr = xStr & ",?"
	xStr = xStr & " FROM WS_仕入実績DL_検索条件_選択中分類 "
	xStr = xStr & " WHERE "
	xStr = xStr & " [SESSIONID] = ?"
	xStr = xStr & " AND [作成日時] = ?"
	xStr = xStr & " AND [サーバー名] = ?"
	Call xParameterList.AddNumeric(vPatternCd,5,0)				'ﾊﾟﾀｰﾝCD
	Call xParameterList.AddVarchar(apstrLogonUserId,8)			'ﾕｰｻﾞID
	Call xParameterList.AddVarchar(xstrUpdateDate,19)			'更新日付	
	Call xParameterList.AddVarchar(Session.SessionID,20)		'SESSIONID
	Call xParameterList.AddVarchar(apstrCreateDate,19)			'作成日時
	Call xParameterList.AddVarchar(cfGetServerName(),20)		'サーバー名		
    'INSERT実行
	If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afDeletePatternInfoWorkData(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apstrMessage = MSG_ERR001		
		Set xParameterList = Nothing
		Exit Function
	End If
    xParameterList.Clear
    	
	'M_仕入実績DL_検索条件_入力コード
	xStr = " INSERT INTO M_仕入実績DL_検索条件_入力コード("
	xStr = xStr & " [ﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[入力コード]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付]"
	xStr = xStr & ") SELECT "
	xStr = xStr & " ?"
	xStr = xStr & ",[入力コード]"
	xStr = xStr & ",?"
	xStr = xStr & ",?"
	xStr = xStr & " FROM WS_仕入実績DL_検索条件_入力コード "
	xStr = xStr & " WHERE "
	xStr = xStr & " [SESSIONID] = ?"
	xStr = xStr & " AND [作成日時] = ?"
	xStr = xStr & " AND [サーバー名] = ?"
	Call xParameterList.AddNumeric(vPatternCd,5,0)				'ﾊﾟﾀｰﾝCD
	Call xParameterList.AddVarchar(apstrLogonUserId,8)			'ﾕｰｻﾞID
	Call xParameterList.AddVarchar(xstrUpdateDate,19)			'更新日付	
	Call xParameterList.AddVarchar(Session.SessionID,20)		'SESSIONID
	Call xParameterList.AddVarchar(apstrCreateDate,19)			'作成日時
	Call xParameterList.AddVarchar(cfGetServerName(),20)		'サーバー名	
    'INSERT実行
	If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afDeletePatternInfoWorkData(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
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
'*	更新履歴		: Rev 14.12.3  新規作成 by 末永
'************************************************************************
	Dim xParameterList
	Dim xRcdCount
	Dim xIdx
	afDeleteSearchConfig = False

	Set xParameterList = New ParameterList    	
    xStr =" DELETE FROM WS_仕入実績DL_検索条件 WHERE SESSIONID = ? AND 作成日時 = ? AND サーバー名 = ?"
 	Call xParameterList.AddVarchar(Session.SessionID,20)	'SESSIONID
	Call xParameterList.AddVarchar(apstrCreateDate,19)		'作成日時
	Call xParameterList.AddVarchar(cfGetServerName(),20)	'サーバー名  
	'DELETE実行
	If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afDeletePatternInfoData(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apstrMessage = MSG_ERR001
		Set xParameterList = Nothing
		Exit Function
	End If	    
	
    xStr =" DELETE FROM WS_仕入実績DL_検索条件_選択科目   WHERE SESSIONID = ? AND 作成日時 = ? AND サーバー名 = ?" 
    
	'DELETE実行
	If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afDeletePatternInfoData(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apstrMessage = MSG_ERR001
		Set xParameterList = Nothing
		Exit Function
	End If
    
    xStr =" DELETE FROM WS_仕入実績DL_検索条件_選択業態   WHERE SESSIONID = ? AND 作成日時 = ? AND サーバー名 = ?"

	'DELETE実行
	If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afDeletePatternInfoData(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apstrMessage = MSG_ERR001
		Set xParameterList = Nothing
		Exit Function
	End If 
    
    xStr =" DELETE FROM WS_仕入実績DL_検索条件_選択大分類 WHERE SESSIONID = ? AND 作成日時 = ? AND サーバー名 = ?"

	'DELETE実行
	If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afDeletePatternInfoData(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apstrMessage = MSG_ERR001
		Set xParameterList = Nothing
		Exit Function
	End If
    
    xStr =" DELETE FROM WS_仕入実績DL_検索条件_選択地区   WHERE SESSIONID = ? AND 作成日時 = ? AND サーバー名 = ?"

	'DELETE実行
	If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afDeletePatternInfoData(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apstrMessage = MSG_ERR001
		Set xParameterList = Nothing
		Exit Function
	End If
    
    xStr =" DELETE FROM WS_仕入実績DL_検索条件_選択中分類 WHERE SESSIONID = ? AND 作成日時 = ? AND サーバー名 = ?"

	'DELETE実行
	If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afDeletePatternInfoData(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apstrMessage = MSG_ERR001
		Set xParameterList = Nothing
		Exit Function
	End If
    
    xStr =" DELETE FROM WS_仕入実績DL_検索条件_選択店舗   WHERE SESSIONID = ? AND 作成日時 = ? AND サーバー名 = ?"

	'DELETE実行
	If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afDeletePatternInfoData(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apstrMessage = MSG_ERR001
		Set xParameterList = Nothing
		Exit Function
	End If   
    
	xStr =" DELETE FROM WS_仕入実績DL_検索条件_選択部門   WHERE SESSIONID = ? AND 作成日時 = ? AND サーバー名 = ?"

	'DELETE実行
	If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afDeletePatternInfoData(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apstrMessage = MSG_ERR001
		Set xParameterList = Nothing
		Exit Function
	End If   
    
    xStr =" DELETE FROM WS_仕入実績DL_検索条件_選択仕入先 WHERE SESSIONID = ? AND 作成日時 = ? AND サーバー名 = ?"

	'DELETE実行
	If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afDeletePatternInfoData(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apstrMessage = MSG_ERR001
		Set xParameterList = Nothing
		Exit Function
	End If   
    
    xStr =" DELETE FROM WS_仕入実績DL_検索条件_入力コード WHERE SESSIONID = ? AND 作成日時 = ? AND サーバー名 = ?"
 
	'DELETE実行
	If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afDeletePatternInfoData(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apstrMessage = MSG_ERR001
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	    
    afDeleteSearchConfig = True
    
End Function

Function afGetSearchConfigList(ByRef rListTbl(), ByRef rListFlg)
'************************************************************************
'*  関数名      : Function afGetSearchConfigList
'*  機能概要    : 検索条件設定のリスト取得
'*  引数        : ByRef rListTbl：リストデータ(OUT)
'*              : ByRef rListFlg：検索結果存在フラグ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
'*              : Rev 16.6.15   No.16_007 ホンダ開発(#208) 検索条件追加対応 by 吉村
'************************************************************************
	Dim xParameterList

	afGetSearchConfigList = False

	Set xParameterList = New ParameterList
	xStr = " SELECT "
	xStr = xStr & " REPLACE(RTRIM((SELECT RIGHT('00000000' + LTRIM(STR([選択企業CD])),8) + RIGHT('0000' + LTRIM(STR([選択地区CD])),4) + ' '"
	xStr = xStr & "		FROM [M_仕入実績DL_検索条件_選択地区]"
	xStr = xStr & "		WHERE [M_仕入実績DL_検索条件_選択地区].[ﾊﾟﾀｰﾝCD] =  [M_仕入実績DL_検索条件].[ﾊﾟﾀｰﾝCD] FOR XML PATH('')"
	xStr = xStr & "		)),' ', ',') AS 選択地区CD_CSV"
	xStr = xStr & ",REPLACE(RTRIM((SELECT RIGHT('00000000' + LTRIM(STR([選択企業CD])),8) + RIGHT('0000' + LTRIM(STR([選択業態CD])),4) + ' '"
	xStr = xStr & "		FROM [M_仕入実績DL_検索条件_選択業態]"
	xStr = xStr & "		WHERE [M_仕入実績DL_検索条件_選択業態].[ﾊﾟﾀｰﾝCD] =  [M_仕入実績DL_検索条件].[ﾊﾟﾀｰﾝCD] FOR XML PATH('')"
	xStr = xStr & "		)),' ', ',') AS 選択業態CD_CSV"
	xStr = xStr & ",REPLACE(RTRIM((SELECT LTRIM(STR([WK_店舗].[表示順])) + ' '"
	xStr = xStr & "		FROM [M_仕入実績DL_検索条件_選択店舗]"
	xStr = xStr & "		INNER JOIN"
	xStr = xStr & "		("
	xStr = xStr & cfGetSelectedTenpoSubQuery_Param(CLng(Right(Session("PROCID"),1)), aplngLogonKigyoCd, apstrLogonUserId, 9, apstrKitenDay, "0", "0", xParameterList)
	xStr = xStr & "		) AS WK_店舗"
	xStr = xStr & "		ON  WK_店舗.企業CD = [M_仕入実績DL_検索条件_選択店舗].[選択企業CD]"
	xStr = xStr & "		AND WK_店舗.店舗CD = [M_仕入実績DL_検索条件_選択店舗].[選択店舗CD]"
	xStr = xStr & "		WHERE  [M_仕入実績DL_検索条件_選択店舗].[ﾊﾟﾀｰﾝCD] =  [M_仕入実績DL_検索条件].[ﾊﾟﾀｰﾝCD] FOR XML PATH('')"
	xStr = xStr & "		)),' ', ',') AS 選択店舗CD_CSV"
	xStr = xStr & ",REPLACE(RTRIM((SELECT RIGHT('0000' + LTRIM(STR([選択部門CD])),4) + LTRIM([部門名称]) + ' '"
	xStr = xStr & "		FROM [M_部門] LEFT JOIN [M_仕入実績DL_検索条件_選択部門] "
	xStr = xStr & "			ON  [M_部門].[企業CD]=[M_仕入実績DL_検索条件_選択部門].[選択企業CD]"
	xStr = xStr & "			AND [M_部門].[店舗CD]=[M_仕入実績DL_検索条件_選択部門].[選択店舗CD]"
	xStr = xStr & "			AND [M_部門].[部門CD]=[M_仕入実績DL_検索条件_選択部門].[選択部門CD]"
	xStr = xStr & "		WHERE [M_仕入実績DL_検索条件_選択部門].[ﾊﾟﾀｰﾝCD] =  [M_仕入実績DL_検索条件].[ﾊﾟﾀｰﾝCD] FOR XML PATH('')"
	xStr = xStr & "		)),' ', ',') AS 選択部門CD_CSV"
	xStr = xStr & ",REPLACE(RTRIM((SELECT LTRIM(STR([選択仕入先CD])) + ' '"
	xStr = xStr & "		FROM [M_仕入実績DL_検索条件_選択仕入先]"
	xStr = xStr & "		WHERE [M_仕入実績DL_検索条件_選択仕入先].[ﾊﾟﾀｰﾝCD] =  [M_仕入実績DL_検索条件].[ﾊﾟﾀｰﾝCD] FOR XML PATH(''))),' ', ',') AS 選択仕入先CD_CSV"
	xStr = xStr & ",REPLACE(RTRIM((SELECT RIGHT('00000000' + LTRIM(STR([選択企業CD])),8) + RIGHT('0000' + LTRIM(STR([選択科目CD])),4) + ' '"
	xStr = xStr & "		FROM [M_仕入実績DL_検索条件_選択科目]"
	xStr = xStr & "		WHERE [M_仕入実績DL_検索条件_選択科目].[ﾊﾟﾀｰﾝCD] =  [M_仕入実績DL_検索条件].[ﾊﾟﾀｰﾝCD] FOR XML PATH(''))),' ', ',') AS 選択科目CD_CSV"
	xStr = xStr & ",REPLACE(RTRIM((SELECT RIGHT('00000000' + LTRIM(STR([選択企業CD])),8) + RIGHT('0000' + LTRIM(STR([選択大分類CD])),4) + '0000' + ' '"
	xStr = xStr & "		FROM [M_仕入実績DL_検索条件_選択大分類]"
	xStr = xStr & "		WHERE [M_仕入実績DL_検索条件_選択大分類].[ﾊﾟﾀｰﾝCD] =  [M_仕入実績DL_検索条件].[ﾊﾟﾀｰﾝCD] FOR XML PATH('')"
	xStr = xStr & "		)),' ', ',') AS 選択大分類CD_CSV"
	xStr = xStr & ",REPLACE(RTRIM((SELECT RIGHT('00000000' + LTRIM(STR([選択企業CD])),8) + RIGHT('0000' + LTRIM(STR([選択大分類CD])),4) + RIGHT('0000' + LTRIM(STR([選択中分類CD])),4) + ' '"
	xStr = xStr & "		FROM [M_仕入実績DL_検索条件_選択中分類]"
	xStr = xStr & "		WHERE [M_仕入実績DL_検索条件_選択中分類].[ﾊﾟﾀｰﾝCD] =  [M_仕入実績DL_検索条件].[ﾊﾟﾀｰﾝCD] FOR XML PATH('')"
	xStr = xStr & "		)),' ', ',') AS 選択中分類CD_CSV"	
	xStr = xStr & ",[M_仕入実績DL_検索条件].[店舗条件反転フラグ]"
	xStr = xStr & ",[M_仕入実績DL_検索条件].[伝票区分]"
	xStr = xStr & ",[M_仕入実績DL_検索条件].[食材コード区分]"
	xStr = xStr & ",[M_仕入実績DL_検索条件].[食材コードFrom]"
	xStr = xStr & ",[M_仕入実績DL_検索条件].[食材コードTo]"
	xStr = xStr & ",[M_仕入実績DL_検索条件].[食材名称]"
	xStr = xStr & ",REPLACE(RTRIM((SELECT LTRIM([入力コード]) + ' '"
	xStr = xStr & "		FROM [M_仕入実績DL_検索条件_入力コード]"
	xStr = xStr & "		WHERE [M_仕入実績DL_検索条件_入力コード].[ﾊﾟﾀｰﾝCD] =  [M_仕入実績DL_検索条件].[ﾊﾟﾀｰﾝCD] FOR XML PATH('')"	
	xStr = xStr & "		)),' ', ',') AS 食材入力コード_CSV"
	xStr = xStr & ",[M_仕入実績DL_検索条件].[対象企業CD]"	
	xStr = xStr & ",[M_仕入実績DL_検索条件].[自社管理項目]"	
	xStr = xStr & ",[M_仕入実績DL_検索条件].[提供時間CD]"	
	xStr = xStr & " FROM [M_仕入実績DL_検索条件] "
	
	xStr = xStr & " WHERE [ﾊﾟﾀｰﾝCD] = ?"
	Call xParameterList.AddNumeric(aparrDownloadPatternTbl(0,apintPatternCd_Idx),5,0)       'ﾊﾟﾀｰﾝCD
	Select Case cfMkArraySearchData_Param(xStr, xParameterList, rListFlg, rListTbl, "afGetSearchConfigList(meisai_vbs.asp)", Session("PROCID"), apblnConst_DebugMode)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		Erase rListTbl
		rListFlg = 0
	Case Else
		'SQL_SUCCESS
	End Select	    	
	Set xParameterList = Nothing
	
	afGetSearchConfigList = True

End Function

Function afGetWorkSearchConfigList(ByRef rListTbl(), ByRef rListFlg)
'************************************************************************
'*  関数名      : Function afGetWorkSearchConfigList
'*  機能概要    : 検索条件設定のワークリスト取得
'*  引数        : ByRef rListTbl：リストデータ(OUT)
'*              : ByRef rListFlg：検索結果存在フラグ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
'*              : Rev 16.6.15   No.16_007 ホンダ開発(#208) 検索条件追加対応 by 吉村
'************************************************************************
	Dim xParameterList

	afGetWorkSearchConfigList = False
	
	Set xParameterList = New ParameterList
	xStr = " SELECT "
	xStr = xStr & " REPLACE(RTRIM((SELECT RIGHT('00000000' + LTRIM(STR([選択企業CD])),8) + RIGHT('0000' + LTRIM(STR([選択地区CD])),4) + ' '"
	xStr = xStr & "		FROM [WS_仕入実績DL_検索条件_選択地区]"
	xStr = xStr & "		WHERE [WS_仕入実績DL_検索条件_選択地区].[SESSIONID] =  [WS_仕入実績DL_検索条件].[SESSIONID]"
	xStr = xStr & "		AND [WS_仕入実績DL_検索条件_選択地区].[作成日時] =  [WS_仕入実績DL_検索条件].[作成日時]"
	xStr = xStr & "		AND [WS_仕入実績DL_検索条件_選択地区].[サーバー名] =  [WS_仕入実績DL_検索条件].[サーバー名] FOR XML PATH('')"
	xStr = xStr & "		)),' ', ',') AS 選択地区CD_CSV"
	xStr = xStr & ",REPLACE(RTRIM((SELECT RIGHT('00000000' + LTRIM(STR([選択企業CD])),8) + RIGHT('0000' + LTRIM(STR([選択業態CD])),4) + ' '"
	xStr = xStr & "		FROM [WS_仕入実績DL_検索条件_選択業態]"
	xStr = xStr & "		WHERE [WS_仕入実績DL_検索条件_選択業態].[SESSIONID] =  [WS_仕入実績DL_検索条件].[SESSIONID]"
	xStr = xStr & "		AND [WS_仕入実績DL_検索条件_選択業態].[作成日時] =  [WS_仕入実績DL_検索条件].[作成日時]"
	xStr = xStr & "		AND [WS_仕入実績DL_検索条件_選択業態].[サーバー名] =  [WS_仕入実績DL_検索条件].[サーバー名] FOR XML PATH('')"
	xStr = xStr & "		)),' ', ',') AS 選択業態CD_CSV"
	xStr = xStr & ",REPLACE(RTRIM((SELECT LTRIM(STR([WK_店舗].[表示順])) + ' '"
	xStr = xStr & "		FROM [WS_仕入実績DL_検索条件_選択店舗]"
	xStr = xStr & "		INNER JOIN"
	xStr = xStr & "		("
	xStr = xStr & cfGetSelectedTenpoSubQuery_Param(CLng(Right(Session("PROCID"),1)), aplngLogonKigyoCd, apstrLogonUserId, 9, apstrKitenDay, "0", "0", xParameterList)
	xStr = xStr & "		) AS WK_店舗"
	xStr = xStr & "		ON  WK_店舗.企業CD = [WS_仕入実績DL_検索条件_選択店舗].[選択企業CD]"
	xStr = xStr & "		AND WK_店舗.店舗CD = [WS_仕入実績DL_検索条件_選択店舗].[選択店舗CD]"
	xStr = xStr & "		WHERE [WS_仕入実績DL_検索条件_選択店舗].[SESSIONID] =  [WS_仕入実績DL_検索条件].[SESSIONID]"
	xStr = xStr & "		AND [WS_仕入実績DL_検索条件_選択店舗].[作成日時] =  [WS_仕入実績DL_検索条件].[作成日時]"
	xStr = xStr & "		AND [WS_仕入実績DL_検索条件_選択店舗].[サーバー名] =  [WS_仕入実績DL_検索条件].[サーバー名] FOR XML PATH('')"
	xStr = xStr & "		)),' ', ',') AS 選択店舗CD_CSV"
	xStr = xStr & ",REPLACE(RTRIM((SELECT RIGHT('0000' + LTRIM(STR([選択部門CD])),4) + LTRIM([部門名称]) + ' '"
	xStr = xStr & "		FROM [M_部門] LEFT JOIN [WS_仕入実績DL_検索条件_選択部門] "
	xStr = xStr & "			ON  [M_部門].[企業CD]=[WS_仕入実績DL_検索条件_選択部門].[選択企業CD]"
	xStr = xStr & "			AND [M_部門].[店舗CD]=[WS_仕入実績DL_検索条件_選択部門].[選択店舗CD]"
	xStr = xStr & "			AND [M_部門].[部門CD]=[WS_仕入実績DL_検索条件_選択部門].[選択部門CD]"
	xStr = xStr & "		WHERE [WS_仕入実績DL_検索条件_選択部門].[SESSIONID] =  [WS_仕入実績DL_検索条件].[SESSIONID]"
	xStr = xStr & "		AND [WS_仕入実績DL_検索条件_選択部門].[作成日時] =  [WS_仕入実績DL_検索条件].[作成日時]"
	xStr = xStr & "		AND [WS_仕入実績DL_検索条件_選択部門].[サーバー名] =  [WS_仕入実績DL_検索条件].[サーバー名] FOR XML PATH('')"
	xStr = xStr & "		)),' ', ',') AS 選択部門CD_CSV"
	xStr = xStr & ",REPLACE(RTRIM((SELECT LTRIM(STR([選択仕入先CD])) + ' '"
	xStr = xStr & "		FROM [WS_仕入実績DL_検索条件_選択仕入先]"
	xStr = xStr & "		WHERE [WS_仕入実績DL_検索条件_選択仕入先].[SESSIONID] =  [WS_仕入実績DL_検索条件].[SESSIONID]"
	xStr = xStr & "		AND [WS_仕入実績DL_検索条件_選択仕入先].[作成日時] =  [WS_仕入実績DL_検索条件].[作成日時]"
	xStr = xStr & "		AND [WS_仕入実績DL_検索条件_選択仕入先].[サーバー名] =  [WS_仕入実績DL_検索条件].[サーバー名] FOR XML PATH(''))),' ', ',') AS 選択仕入先CD_CSV"
	xStr = xStr & ",REPLACE(RTRIM((SELECT RIGHT('00000000' + LTRIM(STR([選択企業CD])),8) + RIGHT('0000' + LTRIM(STR([選択科目CD])),4) + ' '"
	xStr = xStr & "		FROM [WS_仕入実績DL_検索条件_選択科目]"
	xStr = xStr & "		WHERE [WS_仕入実績DL_検索条件_選択科目].[SESSIONID] =  [WS_仕入実績DL_検索条件].[SESSIONID]"
	xStr = xStr & "		AND [WS_仕入実績DL_検索条件_選択科目].[作成日時] =  [WS_仕入実績DL_検索条件].[作成日時]"
	xStr = xStr & "		AND [WS_仕入実績DL_検索条件_選択科目].[サーバー名] =  [WS_仕入実績DL_検索条件].[サーバー名] FOR XML PATH(''))),' ', ',') AS 選択科目CD_CSV"
	xStr = xStr & ",REPLACE(RTRIM((SELECT RIGHT('00000000' + LTRIM(STR([選択企業CD])),8) + RIGHT('0000' + LTRIM(STR([選択大分類CD])),4) + '0000' + ' '"
	xStr = xStr & "		FROM [WS_仕入実績DL_検索条件_選択大分類]"
	xStr = xStr & "		WHERE [WS_仕入実績DL_検索条件_選択大分類].[SESSIONID] =  [WS_仕入実績DL_検索条件].[SESSIONID]"
	xStr = xStr & "		AND [WS_仕入実績DL_検索条件_選択大分類].[作成日時] =  [WS_仕入実績DL_検索条件].[作成日時]"
	xStr = xStr & "		AND [WS_仕入実績DL_検索条件_選択大分類].[サーバー名] =  [WS_仕入実績DL_検索条件].[サーバー名] FOR XML PATH('')"
	xStr = xStr & "		)),' ', ',') AS 選択大分類CD_CSV"
	xStr = xStr & ",REPLACE(RTRIM((SELECT RIGHT('00000000' + LTRIM(STR([選択企業CD])),8) + RIGHT('0000' + LTRIM(STR([選択大分類CD])),4) + RIGHT('0000' + LTRIM(STR([選択中分類CD])),4) + ' '"
	xStr = xStr & "		FROM [WS_仕入実績DL_検索条件_選択中分類]"
	xStr = xStr & "		WHERE [WS_仕入実績DL_検索条件_選択中分類].[SESSIONID] =  [WS_仕入実績DL_検索条件].[SESSIONID]"
	xStr = xStr & "		AND [WS_仕入実績DL_検索条件_選択中分類].[作成日時] =  [WS_仕入実績DL_検索条件].[作成日時]"
	xStr = xStr & "		AND [WS_仕入実績DL_検索条件_選択中分類].[サーバー名] =  [WS_仕入実績DL_検索条件].[サーバー名] FOR XML PATH('')"
	xStr = xStr & "		)),' ', ',') AS 選択中分類CD_CSV"	
	xStr = xStr & ",[WS_仕入実績DL_検索条件].[店舗条件反転フラグ]"
	xStr = xStr & ",[WS_仕入実績DL_検索条件].[伝票区分]"
	xStr = xStr & ",[WS_仕入実績DL_検索条件].[食材コード区分]"
	xStr = xStr & ",[WS_仕入実績DL_検索条件].[食材コードFrom]"
	xStr = xStr & ",[WS_仕入実績DL_検索条件].[食材コードTo]"
	xStr = xStr & ",[WS_仕入実績DL_検索条件].[食材名称]"

	xStr = xStr & ",REPLACE(RTRIM((SELECT LTRIM([入力コード]) + ' '"
	xStr = xStr & "		FROM [WS_仕入実績DL_検索条件_入力コード]"
	xStr = xStr & "		WHERE [WS_仕入実績DL_検索条件_入力コード].[SESSIONID] =  [WS_仕入実績DL_検索条件].[SESSIONID]"
	xStr = xStr & "		AND [WS_仕入実績DL_検索条件_入力コード].[作成日時] =  [WS_仕入実績DL_検索条件].[作成日時]"
	xStr = xStr & "		AND [WS_仕入実績DL_検索条件_入力コード].[サーバー名] =  [WS_仕入実績DL_検索条件].[サーバー名] FOR XML PATH('')"	
	xStr = xStr & "		)),' ', ',') AS 食材入力コード_CSV"
	xStr = xStr & ",[WS_仕入実績DL_検索条件].[対象企業CD]"
	xStr = xStr & ",[WS_仕入実績DL_検索条件].[自社管理項目]"
	xStr = xStr & ",[WS_仕入実績DL_検索条件].[提供時間CD]"
	xStr = xStr & " FROM [WS_仕入実績DL_検索条件] "
	
	xStr = xStr & " WHERE [SESSIONID] = ?"
	xStr = xStr & " AND [作成日時] = ?"
	xStr = xStr & " AND [サーバー名] = ?"
	Call xParameterList.AddVarchar(Session.SessionID,20)       'SESSIONID
	Call xParameterList.AddVarchar(Request("hidCreateDate"),19)'作成日時
	Call xParameterList.AddVarchar(cfGetServerName(),20)'サーバー名	
	Select Case cfMkArraySearchData_Param(xStr, xParameterList, rListFlg, rListTbl, "afGetWorkSearchConfigList(meisai_vbs.asp)", Session("PROCID"), apblnConst_DebugMode)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		Erase rListTbl
		rListFlg = 0
	Case Else
		'SQL_SUCCESS
	End Select	 
	Set xParameterList = Nothing
	
	afGetWorkSearchConfigList = True	   	

End Function


Function afGetShiireRabel(ByRef vstrRabel)
'************************************************************************
'*  関数名      : Function afGetShiireRabel()
'*  機能概要    : 仕入ラベルの取得処理
'*  引数        : ByRef vstrRabel : ラベル(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.7.15 新規作成 by末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResult
    
    afGetShiireRabel = False

    Set xParameterList = New ParameterList
    
	xSql = ""
	xSql = xSql & " SELECT 置換ﾗﾍﾞﾙ"
	xSql = xSql & " FROM MNT_特別ﾗﾍﾞﾙ置換 WITH(NOLOCK)"
	xSql = xSql & " WHERE 企業区分 = 3"
	xSql = xSql & " AND 企業CD = ?"
	xSql = xSql & " AND 元ﾗﾍﾞﾙ = '仕入日'"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)

	'SQL実行
    Select Case cfGetSearchData_Param(xSql, xParameterList, xResult,"afGetShiireRabel(meisai_vbs.asp)",apstrLogName,apblnConst_DebugMode)
    Case SQL_NG
		apintDefault_ErrCd = 99
		Set xParameterList = Nothing
	    Exit Function    
	Case SQL_DATA_NONE
	    'ラベル名"仕入日"をセット
		vstrRabel = "仕入日"
	Case Else
		'SQL_SUCCESS
	    '金額表示区分表示
		vstrRabel = xResult
	End Select
	
    Set xParameterList = Nothing
    
    afGetShiireRabel = True
    
End Function

Function afInsertPatternDetailList(ByVal vPatternCd)
'************************************************************************
'*	関数名			: Function afInsertPatternDetailList
'*	機能概要		: 仕入実績DLﾊﾟﾀｰﾝ詳細データのマスタ登録処理
'*	引数			: ByVal vPatternCd：ﾊﾟﾀｰﾝCD(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			: ワークを元に追加
'*	更新履歴		: Rev 14.12.3  新規作成 by 末永
'*					: Rev 15.4.15  本部単価,納品先,自社管理項目ﾌﾗｸﾞ追加 by 末永
'************************************************************************
Dim xParameterList
Dim xRcdCount
Dim xIdx
	
	afInsertPatternDetailList = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xStr = "INSERT INTO [M_仕入実績DLﾊﾟﾀｰﾝ詳細]"
	xStr = xStr & "([ﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[項目CD]"
	xStr = xStr & ",[ﾍｯﾀﾞ項目名]"
	xStr = xStr & ",[対象View項目名]"
	xStr = xStr & ",[項目型]"
	xStr = xStr & ",[固定出力区分]"
	xStr = xStr & ",[固定出力内容]"
	xStr = xStr & ",[出力桁数]"
	xStr = xStr & ",[出力小数点桁数]"
	xStr = xStr & ",[出力ﾌｫｰﾏｯﾄ]"
	xStr = xStr & ",[変換区分]"
	xStr = xStr & ",[集計対象ﾌﾗｸﾞ]"
	xStr = xStr & ",[端数処理表示ﾌﾗｸﾞ]"
	xStr = xStr & ",[端数処理桁数]"
	xStr = xStr & ",[端数処理区分]"
	xStr = xStr & ",[本部単価項目ﾌﾗｸﾞ]"
	xStr = xStr & ",[自社管理項目ﾌﾗｸﾞ]"
	xStr = xStr & ",[納品先項目ﾌﾗｸﾞ]"	
	xStr = xStr & ",[ﾍｯﾀﾞﾃﾞｰﾀ区分]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付])"
	xStr = xStr & " SELECT "
	xStr = xStr & " ?"
	xStr = xStr & ",[項目CD]"
	xStr = xStr & ",[ﾍｯﾀﾞ項目名]"
	xStr = xStr & ",[対象View項目名]"
	xStr = xStr & ",[項目型]"
	xStr = xStr & ",[固定出力区分]"
	xStr = xStr & ",[固定出力内容]"
	xStr = xStr & ",[出力桁数]"
	xStr = xStr & ",[出力小数点桁数]"
	xStr = xStr & ",[出力ﾌｫｰﾏｯﾄ]"
	xStr = xStr & ",[変換区分]"
	xStr = xStr & ",[集計対象]"
	xStr = xStr & ",[端数処理表示ﾌﾗｸﾞ]"
	xStr = xStr & ",[端数処理桁数]"
	xStr = xStr & ",[端数処理区分]"
	xStr = xStr & ",[本部単価項目ﾌﾗｸﾞ]"
	xStr = xStr & ",[自社管理項目ﾌﾗｸﾞ]"
	xStr = xStr & ",[納品先項目ﾌﾗｸﾞ]"	
	xStr = xStr & ",[ﾍｯﾀﾞﾃﾞｰﾀ区分]"
	xStr = xStr & ",?"
	xStr = xStr & ",?"
	xStr = xStr & " FROM"
	xStr = xStr & " [WS_仕入実績DLﾊﾟﾀｰﾝ詳細]"
	xStr = xStr & " WHERE [SESSIONID] = ?"
	xStr = xStr & " AND [作成日時] = ?"
	xStr = xStr & " AND	[サーバー名] = ?"
	Call xParameterList.AddNumeric(vPatternCd,5,0)				'パターンCD
	Call xParameterList.AddVarchar(apstrLogonUserId,8)			'ﾕｰｻﾞID
	Call xParameterList.AddVarchar(cfSetDatetime(),19)			'更新日付	
	Call xParameterList.AddVarchar(Session.SessionID,20)		'SESSIONID
	Call xParameterList.AddVarchar(apstrCreateDate,19)			'作成日時	
	Call xParameterList.AddVarchar(cfGetServerName(),20)		'サーバー名	
	'INSERT実行
    If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertPatternDetailList(pattern_vbs.asp)", apstrLogName, apblnConst_DebugMode) Then
		apstrMessage = MSG_ERR001	    
		Set xParameterList = Nothing
		Exit Function
    End If
    Set xParameterList = Nothing  
	
	afInsertPatternDetailList = True
	
End Function
%>