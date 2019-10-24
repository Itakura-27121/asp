<!-- meisai.asp -->
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  機能概要　　　: 時間別必要人員入力の明細画面を表示
'*  備考　　　　　:
'*  更新履歴　    : Rev 12.6.4 新勤怠管理4次フェーズ対応 by 池松
'*				　: Rev 12.6.4 検索条件を明細に表示 by 高木
'*  　　　　  　　: Rev 15.8.17 No15-035 店舗ごとに部署作成・時間表記対応 by 力久
'************************************************************************

'************************************************************************
' 変数定義 
'************************************************************************
Dim apMeisaiMsgCd     '明細処理時メッセージ表示用コード

' --- 検索条件 ----
Dim apstrPTenpoIdx    '検索条件 - 店舗Index
Dim apstrPTenpoCd	  '検索条件 - 店舗CD(店舗Indexより変換)
Dim apstrPBusyoCd     '検索条件 - 部署CD
Dim apstrPTenpoNm	  '検索条件 - 店舗名称
Dim apstrPBusyoNm	  '検索条件 - 部署名称

'--- 勤怠基本マスタ設定項目 ---
Dim apRequiredWorkerKbn  '必要人数区分
Dim apAnalyzeTimeItem    '分析時間単位
Dim apStartTime			 '開始時間
Dim apEndTime			 '終了時間

'--- 明細表示項目 ---
Dim apMeisaiData()	  '明細表示用データ

'--- 明細カラム数定義 ---
Const P_CON_COL_TIME         = 0  '時間(0000)
Const P_CON_COL_TIME_DISP    = 1  '表示用時間(00時00分)
Const P_CON_COL_WORKER2      = 2  '入力データ(月)
Const P_CON_COL_WORKER3      = 3  '入力データ(火)
Const P_CON_COL_WORKER4      = 4  '入力データ(水)
Const P_CON_COL_WORKER5      = 5  '入力データ(木)
Const P_CON_COL_WORKER6      = 6  '入力データ(金)
Const P_CON_COL_WORKER7      = 7  '入力データ(土)
Const P_CON_COL_WORKER8      = 8  '入力データ(日)
Const P_CON_COL_NUM          = 8  '明細データ配列のカラム数
%>

<%
Sub asMeisaiInit()
'************************************************************************
'*  関数名　　: Sub asMeisaiInit() 
'*  機能概要　: 明細部共通初期処理
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.6.4 新勤怠管理4次フェーズ対応 by 池松
'************************************************************************

    'メッセージコード初期化
    apMeisaiMsgCd = 0
    
    '検索条件のパラメータを設定する
    If apstrPhase = P_CON_UPDATE Then
		apstrPTenpoIdx = Request("selMeisaiTenpoList")
		apstrPBusyoCd  = Request("selMeisaiBushoList")
	Else
		apstrPTenpoIdx = Request("selTenpoList")
		apstrPBusyoCd  = Request("selBushoList")
	End If
    
    '選択店舗情報取得(店舗Index⇒店舗CDへの変換)
    If Not afGetTenpoInfo Then
        Exit Sub
    End If

    '選択部署情報取得
    If Not afGetBusyoInfo Then
        Exit Sub
    End If
    
    '【各処理フェーズ共通】勤怠基本マスタ設定取得
	If Not afGetWorkConfig() Then
		Exit Sub
	End If			
    
    '処理フェーズにより、処理を振り分ける
    Select Case apstrPhase
        Case P_CON_SEARCH, P_CON_RECALC  '検索、再計算
        
            ' 各項目取得(明細データ)
			If Not afGetMeisaiData() Then
				Exit Sub
			End If

        Case P_CON_UPDATE  '更新
            If Not afUpdate() Then
				Exit Sub
            End If
    End Select
End Sub




%>

<%
Function afGetTenpoInfo()
'************************************************************************
'*  関数名　　: Function afGetTenpoInfo() 
'*  機能概要　: 店舗情報を取得する
'*  引数　　　: なし
'*  戻り値    : 成功時 true / 失敗時 false
'*  備考　　　:
'*  更新履歴　: Rev 12.6.4 新勤怠管理4次フェーズ対応 by 池松
'*			　: Rev 12.6.4 検索条件を明細に表示 by 高木
'************************************************************************
Dim xSql
Dim xCnt
Dim xArr()

    afGetTenpoInfo = False

    '店舗名を取得する
    xSql = ""
    xSql = xSql & " SELECT 表示店舗CD"
    xSql = xSql & "			,表示名称"
    xSql = xSql & " FROM MT_店舗選択表示 "
    xSql = xSql & " WHERE ﾛｸﾞｵﾝ企業CD = " & aplngKigyoCd
    xSql = xSql & "   AND 表示順 = " &  apstrPTenpoIdx
	Select Case cfMkArraySearchData(xSql,xCnt,xArr, False)
        Case SQL_NG
            'ｴﾗｰ
            apMeisaiMsgCd = SQL_NG
            Call csOutputLogTxt(err.number,"afGetTenpoInfo(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPGID)
            Exit Function
        Case SQL_DATA_NONE
            '検索ﾃﾞｰﾀ無し
            apMeisaiMsgCd = SQL_DATA_NONE
            Exit Function
    End Select
    
    apstrPTenpoCd = xArr(0, 0)
    apstrPTenpoNm = xArr(1, 0)

    afGetTenpoInfo = True
    
End Function
%>

<%
Function afGetBusyoInfo()
'************************************************************************
'*  関数名　　: Function afGetBusyoInfo() 
'*  機能概要　: 部署情報を取得する
'*  引数　　　: なし
'*  戻り値    : 成功時 true / 失敗時 false
'*  備考　　　:
'*  更新履歴　: Rev 12.6.4 新規作成 by 高木
'************************************************************************
Dim xSql

    afGetBusyoInfo = False

    '店舗名を取得する
    xSql = ""
    xSql = xSql & " SELECT 部署名称"
    xSql = xSql & " FROM M_部署 "
    xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
    xSql = xSql & "   AND 部署CD = " & Right(apstrPBusyoCd, 4)
    Select Case cfGetSearchData(xSql,apstrPBusyoNm, False)
        Case SQL_NG
            'ｴﾗｰ
            apMeisaiMsgCd = SQL_NG
            Call csOutputLogTxt(err.number,"afGetBusyoInfo(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPGID)
            Exit Function
        Case SQL_DATA_NONE
            '検索ﾃﾞｰﾀ無し
            apMeisaiMsgCd = SQL_DATA_NONE
            Exit Function
    End Select

    afGetBusyoInfo = True
    
End Function
%>

<%
Function afGetWorkConfig()
'************************************************************************
'*  関数名　　: Function afGetWorkConfig() 
'*  機能概要　: 勤怠設定取得
'*  引数　　　: 無し
'*  戻り値    : 成功時 true / 失敗時 false
'*  備考　　　:
'*  更新履歴　: 12.6.4 新勤怠管理4次フェーズ対応 by 池松
'************************************************************************
Dim xSql
Dim xCnt
Dim xArr()

	afGetWorkConfig = False
	
	'SQL作成
	xSql =        "SELECT "
	xSql = xSql & " 必要人数区分, 分析時間単位, 開始時間, 終了時間 FROM VM_店舗別勤怠設定 "
	xSql = xSql & "INNER JOIN M_店舗 ON "
	xSql = xSql & "       M_店舗.企業CD = VM_店舗別勤怠設定.企業CD "
	xSql = xSql & "  AND  M_店舗.店舗CD = VM_店舗別勤怠設定.店舗CD "
	xSql = xSql & "WHERE VM_店舗別勤怠設定.企業CD = " & aplngKigyoCd
	xSql = xSql & "  AND VM_店舗別勤怠設定.店舗CD = " & apstrPTenpoCd
	
	'SQL実行
	Select Case cfMkArraySearchData(xSql,xCnt,xArr, False)
		Case SQL_NG
			'ｴﾗｰ
			apMeisaiMsgCd = SQL_NG
			Call csOutputLogTxt(err.number, "afGetWorkConfig(meisai.asp):" & err.Description & _
											"【SQL】" & xSql, "Error",apstrPGID)
			Exit Function
		Case SQL_DATA_NONE
			'検索ﾃﾞｰﾀ無し(「勤怠基本マスタにデータがありません」)
			apMeisaiMsgCd = 5
			Exit Function
		Case SQL_SUCCESS
			'取得項目を変数に設定
			apRequiredWorkerKbn = CStr(xArr(0, 0))
			apAnalyzeTimeItem   = CStr(xArr(1, 0))
			apStartTime			= CStr(xArr(2, 0))
			apEndTime			= CStr(xArr(3, 0))
	End Select
	
	afGetWorkConfig = True
End Function
%>

<%
Function afGetMeisaiData()
'************************************************************************
'*  関数名　　: Function afGetMeisaiData() 
'*  機能概要　: 明細データ取得
'*  引数　　　: なし
'*  戻り値　　: 成功時 true / 失敗時 false
'*  備考　　　:
'*  更新履歴　: Rev 12.6.4 新勤怠管理4次フェーズ対応 by 池松
'*  　　  　　: Rev 15.8.17 No15-035 店舗ごとに部署作成・時間表記対応 by 力久
'************************************************************************
Dim xTimeTblData() '明細作成用一時データ(明細行数確定用)
Dim xTimeIdx       'ｼﾌﾄ時間帯件数
Dim xDataIdx	   '添え字
Dim xChgTime	   '分析が1時間単位の時 0分,30分単位の時 0or30分がセット
Dim xBunbo		   '分析が1時間単位の時 4,30分単位の時 2
Dim xTblNm		   'データ取得テーブル名
Dim xStr
Dim xDataCnt
Dim xArrData()

	'初期化
	afGetMeisaiData = False
	
	'明細データ用の配列定義(時間のみが入った空のテーブル)
	Call asCreateMeisaiDefaultData(xTimeTblData)
	
	'明細データテーブルサイズ定義(平均売上金額行表示の場合 + 1)
	Dim xWkSize
	xWkSize = UBound(xTimeTblData, 2)
	
	If apRequiredWorkerKbn <> "2" Then
		xWkSize = xWkSize + 1
	End If
	
	ReDim Preserve apMeisaiData(P_CON_COL_NUM, xWkSize) 
	
	'テーブルデータの初期化(時間のみをセット)
	For xTimeIdx = 0 To UBound(xTimeTblData, 2)
		apMeisaiData(P_CON_COL_TIME, CLng(xTimeIdx)) = xTimeTblData(0, xTimeIdx)
		apMeisaiData(P_CON_COL_TIME_DISP, CLng(xTimeIdx)) = xTimeTblData(1, xTimeIdx)
		apMeisaiData(P_CON_COL_WORKER2, CLng(xTimeIdx)) = 0
		apMeisaiData(P_CON_COL_WORKER3, CLng(xTimeIdx)) = 0
		apMeisaiData(P_CON_COL_WORKER4, CLng(xTimeIdx)) = 0
		apMeisaiData(P_CON_COL_WORKER5, CLng(xTimeIdx)) = 0
		apMeisaiData(P_CON_COL_WORKER6, CLng(xTimeIdx)) = 0
		apMeisaiData(P_CON_COL_WORKER7, CLng(xTimeIdx)) = 0
		apMeisaiData(P_CON_COL_WORKER8, CLng(xTimeIdx)) = 0
	Next
	
	'最終行(平均売上金額行 の初期化
	If apRequiredWorkerKbn <> "2" Then
		apMeisaiData(P_CON_COL_TIME, CLng(xWkSize)) = "平均売上金額"
		apMeisaiData(P_CON_COL_TIME_DISP, CLng(xWkSize)) = ""
		apMeisaiData(P_CON_COL_WORKER2, CLng(xWkSize)) = 0
		apMeisaiData(P_CON_COL_WORKER3, CLng(xWkSize)) = 0
		apMeisaiData(P_CON_COL_WORKER4, CLng(xWkSize)) = 0
		apMeisaiData(P_CON_COL_WORKER5, CLng(xWkSize)) = 0
		apMeisaiData(P_CON_COL_WORKER6, CLng(xWkSize)) = 0
		apMeisaiData(P_CON_COL_WORKER7, CLng(xWkSize)) = 0
		apMeisaiData(P_CON_COL_WORKER8, CLng(xWkSize)) = 0
	End If

	'集計単位、平均算出時の分母を取得
	If apAnalyzeTimeItem = "0" Then
		'分析時間単位 = "時間"
		xChgTime = 0 
		xBunbo = 4
	Else 
		'分析時間単位 = "時分"
		xChgTime = 30 
		xBunbo = 2
	End If
	
	'データの取得先を設定
	If apstrPhase = P_CON_RECALC Then  '再計算時
		xTblNm = "E_曜日別時間別人員WK"
	Else
		Select Case apRequiredWorkerKbn
			Case "0", "1", "3"		   '標準生産性、勤怠実績、全員配置
				xTblNm = "E_曜日別時間別人員F"
			Case "2"				   '確定人数
				xTblNm = "E_曜日別時間別確定人員F"
		End Select
	End If

	'SQL文作成
	xStr =        "SELECT "
	xStr = xStr & "  時間 "
	xStr = xStr & " ,CASE 分 WHEN 0  THEN 0 WHEN 15 THEN 0 "
	xStr = xStr & "          WHEN 30 THEN " & xChgTime & " " 
	xStr = xStr & "          WHEN 45 THEN " & xChgTime & " " 
	xStr = xStr & "  ELSE 0 END as 分 "
	xStr = xStr & " ,SUM(必要人数) / " & xBunbo & " as 必要人数 "
	xStr = xStr & " ,CASE 曜日 WHEN 1 THEN 8 ELSE 曜日 END as 曜日 "
	'2:確定人数以外の場合、平均売上金額を取得
	If apRequiredWorkerKbn <> "2" Then  
		xStr = xStr & ",平均売上金額 "
	End If
	
	'■FROM句
	If apstrPhase = P_CON_RECALC Then  '再計算時
        xStr = xStr & "FROM E_曜日別時間別人員WK "
	Else
		Select Case apRequiredWorkerKbn
			Case "0", "1", "3"		   '標準生産性、勤怠実績、全員配置
                xStr = xStr & "FROM E_曜日別時間別人員F "
			Case "2"				   '確定人数
                xStr = xStr & "FROM E_曜日別時間別確定人員F "
		End Select
	End If

	'■WHERE句
	xStr = xStr & "WHERE " & xTblNm & ".企業CD = " & aplngKigyoCd
	xStr = xStr & "  AND " & xTblNm & ".店舗CD = " & apstrPTenpoCd
	xStr = xStr & "  AND " & xTblNm & ".部署CD = " & apstrPBusyoCd
	'■GROUP BY句
	xStr = xStr & " GROUP BY "
	xStr = xStr & "   時間"
	xStr = xStr & "  ,CASE 分 WHEN 0 THEN 0 WHEN 15 THEN 0 "
	xStr = xStr & "           WHEN 30 THEN " & xChgTime & " " 
	xStr = xStr & "           WHEN 45 THEN " & xChgTime & " "
	xStr = xStr & "   ELSE 0 END "	
	xStr = xStr & "  ,CASE 曜日 WHEN 1 THEN 8 ELSE 曜日 END "
	'2:確定人数以外の場合、平均売上金額を追加
	If apRequiredWorkerKbn <> "2" Then
		xStr = xStr & ",平均売上金額 "
	End If
	
	'■ORDER BY句
	xStr = xStr & "ORDER BY "
	xStr = xStr & "  時間 "
	xStr = xStr & " ,CASE 分 WHEN 0 THEN 0 WHEN 15 THEN 0 "
	xStr = xStr & "          WHEN 30 THEN " & xChgTime & " " 
	xStr = xStr & "          WHEN 45 THEN " & xChgTime & " "
	xStr = xStr & "  ELSE 0 END "	
	xStr = xStr & " ,CASE 曜日 WHEN 1 THEN 8 ELSE 曜日 END"
	
	Select Case cfMkArraySearchData(xStr, xDataCnt, xArrData, False)
		Case SQL_NG
			'ｴﾗｰ
			apMeisaiMsgCd = SQL_NG
			Call csOutputLogTxt(err.number,"afGetMeisaiData(meisai.asp):" & _
								err.Description & "【SQL】" & xStr, "Error", apstrPGID)
			Exit Function
		Case SQL_SUCCESS
			'データ取得成功時、明細データ配列に詰め替える
			Dim xTempTime
			
			For xDataIdx = 0 To UBound(xArrData, 2)
				'タイムテーブル件数分繰り返す
				For xTimeIdx = 0 To UBound(xTimeTblData, 2)
					'時分(E_曜日別時間別人員F(WK)より取得)
					xTempTime = Right("0" & Trim(xArrData(0, xDataIdx)), 2) & Right("0" & Trim(xArrData(1, xDataIdx)), 2)
					If xTempTime = Trim(apMeisaiData(P_CON_COL_TIME, xTimeIdx)) Then
						'必要人数を設定(月～日)
						apMeisaiData(CStr(xArrData(3, xDataIdx)), xTimeIdx) = xArrData(2, xDataIdx)
						
						'2:確定人数以外の場合、平均売上金額を設定する
						If apRequiredWorkerKbn <> "2" Then
							apMeisaiData(CStr(xArrData(3, xDataIdx)), UBound(apMeisaiData, 2)) = xArrData(4, xDataIdx)
						End If
						
					End If
				Next
			Next
	End Select
	
	afGetMeisaiData = True
End Function
%>

<%
Sub asCreateMeisaiDefaultData(ByRef xTimeTbl)
'************************************************************************
'*  関数名　　: Sub asCreateMeisaiDefaultData() 
'*  機能概要　: 明細データ取得
'*  引数　　　: なし
'*  備考　　　:
'*  更新履歴　: Rev 12.6.4 新勤怠管理4次フェーズ対応 by 池松
'*  　　　  　: Rev 15.8.17 No15-035 店舗ごとに部署作成・時間表記対応 by 力久
'************************************************************************
Dim xIdx
Dim xWkTime
	
	'初期化
	xIdx = 0
	xWkTime = apStartTime
	
	Do
		'月曜～日曜×開始時間～終了時間のデータ配列を作成する
		'(時間(0800)、表示時間(8時00分)、必要人員初期値(0))
	
		ReDim Preserve xTimeTbl(2, xIdx) 
		
		'------ 各項目設定 ------
		'時間
		xTimeTbl(0, xIdx) = Left(xWkTime, 2) & Right(xWkTime, 2)
		
		'表示時間
		xTimeTbl(1, xIdx) = Left(xWkTime, 2) & "時"
		If apAnalyzeTimeItem = "1" Then
			'分析時間単位が「時分」の場合、"xx分" を付与
			xTimeTbl(1, xIdx) = xTimeTbl(1, xIdx) &  Right(xWkTime, 2) & "分"
		End If
		
		'必要人員
		xTimeTbl(2, xIdx) = 0
		
		'時間繰り上げ(次の時間を設定)
		If (apAnalyzeTimeItem = "0") or (apAnalyzeTimeItem = "1" and Right(xWkTime, 2) = "30") Then
			If CLng(Left(xWkTime, 2)) < 23 Then
				'現在のWkTimeが23時未満の場合は、時間に+1時間
				xWkTime = Right("0" & (Left(xWkTime, 2) + 1) & "00" ,4)
			Else
				'現在のWkTimeが23時の場合は、0時に戻す
				xWkTime = "0000"
			End If
		Else
			'分析時間単位が「時分」、かつ今設定している時間が「00分」⇒0030に繰り上げ
			xWkTime = Left(xWkTime, 2) & "30"
		End If
		
		'Loop終了判定
		If apAnalyzeTimeItem = "0" Then
			'分析時間単位=「時間」 ⇒ wkTimeと終了時間の時間が一致すればループを終了
			If Left(xWkTime, 2) = Left(apEndTime, 2) Then
				Exit Do
			End If
		Else
			'分析時間単位=「時分」 ⇒ wkTimeと終了時間が一致すればループを終了
			If xWkTime= Left(apEndTime, 2) & Right(apEndTime, 2) Then
				Exit Do
			End If
		End If
		
		'カウンタアップ
		xIdx = xIdx + 1		
	Loop
End Sub
%>

<%
Function afUpdate()
'************************************************************************
'*  関数名　　: afUpdate()
'*  機能概要　: 明細データの登録処理
'*  引数　　　: 無し
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 12.6.4 新勤怠管理4次フェーズ対応 by 池松
'*  　　　  　: Rev 15.8.17 No15-035 店舗ごとに部署作成・時間表記対応 by 力久
'************************************************************************
Dim xCnt    	'SQL実行件数
Dim xKensuu		'件数
Dim xIdx		'添え字
Dim xRecIdx		'添え字
Dim xRecCount   '総明細数
Dim xStr

	afUpdate = False
	
	'登録するデータの数を設定
	xRecCount = CLng(Request("hidRecCount"))

	'ﾄﾗﾝｻﾞｸｼｮﾝ開始
	objConn.BeginTrans	

	'(1)全件削除(Delete-Insertで登録のため)
	xStr = ""

    Select Case apRequiredWorkerKbn
		Case "0", "1", "3"		   '標準生産性、勤怠実績、全員配置
			xStr = xStr & " DELETE FROM E_曜日別時間別人員F "
		Case "2"				   '確定人数
			xStr = xStr & " DELETE FROM E_曜日別時間別確定人員F "
	End Select
	xStr = xStr & "  WHERE 企業CD = " & aplngKigyoCd
	xStr = xStr & "    AND 店舗CD = " & apstrPTenpoCd
	xStr = xStr & "    AND 部署CD = " & Right(apstrPBusyoCd, 4)

	'SQL実行
	objConn.EXECUTE xStr,xCnt
	If err<>0 Then
		'ｴﾗｰ発生時、ﾛｰﾙﾊﾞｯｸ
		objConn.RollbackTrans
		apMeisaiMsgCd = SQL_NG
		Call csOutputLogTxt(err.number,"afInsert(meisai.asp):" & _
						    err.Description & "【SQL】" & xSql, "Error", apstrPGID)
		Exit Function
	End If

	'(2)INSERT処理
	'分析時間単位が１時間の時は４件、３０分の時は２件登録
	If apAnalyzeTimeItem = "0" Then
		xKensuu = 4
	Else
		xKensuu = 2
	End If
	
	'登録処理(テキストボックスの数分ループ)
	For xRecIdx = 1 To xRecCount
		For xIdx = 1 To xKensuu step 1
			'INSERT文
            Select Case apRequiredWorkerKbn
		        Case "0", "1", "3"		   '標準生産性、勤怠実績、全員配置
			        xStr =          "INSERT INTO E_曜日別時間別人員F"
		        Case "2"				   '確定人数
			        xStr =          "INSERT INTO E_曜日別時間別確定人員F"
	        End Select

			xStr = xStr & " ( 企業CD "
			xStr = xStr & " , 店舗CD "
			xStr = xStr & " , 部署CD "
			xStr = xStr & " , 曜日 "
			xStr = xStr & " , 時間 "
			xStr = xStr & " , 分 "
			xStr = xStr & " , 必要人数 "
			If CStr(apRequiredWorkerKbn) <> "2" Then
				'2:確定人数以外の場合
				xStr = xStr & " , 平均売上金額 "
			End If
			xStr = xStr & " , ﾕｰｻﾞID "
			xStr = xStr & " , 更新日付 "
			xStr = xStr & ") VALUES ("
			xStr = xStr & aplngKigyoCd					'企業CD
			xStr = xStr & "," & apstrPTenpoCd			'店舗CD
			xStr = xStr & "," & Right(apstrPBusyoCd, 4)	'部署CD
			xStr = xStr & "," & (xRecIdx Mod 7) + 1		'曜日
			If xRecIdx Mod 7 = 0 Then
				xStr = xStr & "," & Request("hidHour")(xRecIdx / 7 )
				xStr = xStr & "," & CLng(Request("hidMinute")(xRecIdx / 7 )) + 15 * (xIdx - 1)
			Else
				xStr = xStr & "," & Request("hidHour")((xRecIdx + (7 - xRecIdx Mod 7)) / 7 )
				xStr = xStr & "," & CLng(Request("hidMinute")((xRecIdx + (7 - xRecIdx Mod 7)) / 7 )) + 15 * (xIdx - 1)
			End If
			xStr = xStr & "," & Request("txtNinzu")(xRecIdx)
			If CStr(apRequiredWorkerKbn) <> "2" Then
				'2:確定人数以外の場合					        '平均売上金額
				If xRecIdx Mod 7 = 0 Then
					xStr = xStr & "," & CLng(Request("txtKingaku")(xRecIdx Mod 7 + 7))
				Else
					xStr = xStr & "," & CLng(Request("txtKingaku")(xRecIdx Mod 7))
				End If
			End If
			xStr = xStr & ",'" & apstrLogonId & "'"
			xStr = xStr & ",'" & cfSetDateTime() & "')"
			
			'SQL実行
			objConn.EXECUTE xStr,xCnt
			If err<>0 Then
				'ﾛｰﾙﾊﾞｯｸ
				objConn.RollbackTrans
				apMeisaiMsgCd = SQL_NG
				Call csOutputLogTxt(err.number,"afUpdate(meisai.asp):" & _
						    err.Description & "【SQL】" & xSql, "Error", apstrPGID)
				Exit Function
			End If
		Next
	Next

	'ｺﾐｯﾄ
	objConn.CommitTrans

	'正常終了時、メッセージコードを設定
    apMeisaiMsgCd = UPDATE_SUCCESS

	afUpdate = True
End Function
%>

<%
Sub asMakeMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMakeMeisaiHTML() 
'*  機能概要　: 明細HTML作成メイン処理
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.6.4 新勤怠管理4次フェーズ対応 by 池松
'************************************************************************

    If apMeisaiMsgCd = 0 Then
        'エラーなし、かつ検索,再計算実行時は明細HTML作成
        If apstrPhase = P_CON_SEARCH or apstrPhase = P_CON_RECALC Then
        
            '明細メイン部HTML作成
            Call asMakeMainHTML()
        End If
    Else
        'メッセージコードが設定されている場合、メッセージを表示
        Call asEditError(apMeisaiMsgCd)
    End If
    
End Sub
%>

<%
Sub asMakeMainHTML()
'************************************************************************
'*  関数名　　: Sub asMakeMainHTML() 
'*  機能概要　: 明細メイン部分HTML文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.6.4 新勤怠管理4次フェーズ対応 by 池松
'*			　: Rev 12.6.4 検索条件を明細に表示 by 高木
'*　　　  　　: Rev 15.8.17 No15-035 店舗ごとに部署作成・時間表記対応 by 力久
'************************************************************************
Dim xAverageDispStyle  '平均売上金額表示スタイル
Dim xMaxLength		   '入力値最大桁数
Dim xPoint			   '小数点桁数
Dim xColIdx			   'Enterキーカーソル移動制御用Idx(明細)
Dim xRowIdx			   '平均売上金額行番号
Dim xRowNum			   '明細データ総行数
Dim xIdx
	
	'平均売上金額行の表示スタイル初期化
	xAverageDispStyle = ""
	
	'確定人数かそれ以外かで項目をセットする
	Select Case apRequiredWorkerKbn
		Case "0", "1", "3"   '標準生産性・勤怠実績・全員配置
			xAverageDispStyle = "block"
			xMaxLength = 6
			xPoint = 2
		Case "2"             '確定人数
			xAverageDispStyle = ""
			xMaxLength = 3
			xPoint = 0
	End Select
%>
  <br>
    <form name="frmMeisai" id="idFrmMeisai" action="../<%=LCase(apstrPGID)%>/default.asp" target="_self"
		  method="POST" onsubmit="return false">

	<label class="forMessage">店舗名 ： <%= apstrPTenpoNm %>　　部署名 ： <%= apstrPBusyoNm %></label>

    <table>

      <tr>
        <td width="100px" class="cell_header cell_center">時間</td>
        <% For xIdx = 2 To 7 %>
               <!-- 月曜日～土曜日 -->
               <td width="70px"  class="cell_header cell_center"><%=WeekDayName(xIdx, True)%></td>
        <% Next %>
        <!-- 日曜日 -->
		<td width="70px"  class="cell_header cell_center"><%=WeekDayName(1, True)%></td>
      </tr>
         
<%	  '明細総行数設定
	  xRowNum = UBound(apMeisaiData, 2)
	  
	  '明細メイン表示処理
	  For xIdx = 0 To xRowNum
	      xColIdx = xIdx + 1 
	      
		  '最終行の場合、平均売上金額行を表示(表示ありの場合のみ)
		  If xIdx = xRowNum and xAverageDispStyle = "block" Then %>
		      <tr>
		        <td class="cell_header cell_center">
		            <%=CStr(apMeisaiData(P_CON_COL_TIME, xRowNum))%></td>
<%			    For xRowIdx = 2 To 8 %>

					<td class="cell_header cell_right">
	  				<input type="text" class="txtNum10" id="idTxtInput<%=(xRowNum + 1) * (xRowIdx - 1)%>" 
	  	  				 maxlength="8" name="txtKingaku" onblur="asjTxtItemOnBlur(this, 0, 1)" 
	  	  				 value="<%=FormatNumber(apMeisaiData(xRowIdx, xRowNum), 0, -1, 0, -1)%>"></td>
	  	  				 
<%	            Next %>
		      </tr>
<%		  Else 
		  '明細行作成 %> 
			  <tr>
			    <td class="cell_field cell_center">
			      <%=CStr(apMeisaiData(P_CON_COL_TIME_DISP, xIdx))%>
				    <input type="hidden" name="hidHour" value="<%=CStr(Left(apMeisaiData(P_CON_COL_TIME, xIdx), 2))%>">
				    <input type="hidden" name="hidMinute" value="<%=CStr(Right(apMeisaiData(P_CON_COL_TIME, xIdx), 2))%>">
				</td>
				<!-- 月 -->
				<td class="cell_field cell_right">
					<input type="text" class="txtNum7" id="idTxtInput<%=xColIdx%>" 
						   maxlength="<%=xMaxLength%>" name="txtNinzu"
						   onblur="asjTxtItemOnBlur(this, <%=xPoint%>, 0)"
						   value="<%=cfRoundFormatNumber(apMeisaiData(P_CON_COL_WORKER2, xIdx), xPoint)%>"></td>
				<!-- 火 -->
				<td class="cell_field cell_right">
				    <input type="text" class="txtNum7" id="idTxtInput<%=xColIdx + 1 + xRowNum %>" 
						   maxlength="<%=xMaxLength%>" name="txtNinzu"
						   onblur="asjTxtItemOnBlur(this, <%=xPoint%>, 0)"
						   value="<%=cfRoundFormatNumber(apMeisaiData(P_CON_COL_WORKER3, xIdx), xPoint)%>"></td>
				<!-- 水 -->
				<td class="cell_field cell_right">
				    <input type="text" class="txtNum7" id="idTxtInput<%=xColIdx + 2 + xRowNum * 2%>" 
						   maxlength="<%=xMaxLength%>" name="txtNinzu" 
						   onblur="asjTxtItemOnBlur(this, <%=xPoint%>, 0)"
						   value="<%=cfRoundFormatNumber(apMeisaiData(P_CON_COL_WORKER4, xIdx), xPoint)%>"></td>
				<!-- 木 -->
				<td class="cell_field cell_right">
				    <input type="text" class="txtNum7" id="idTxtInput<%=xColIdx + 3 + xRowNum * 3%>" 
						   maxlength="<%=xMaxLength%>" name="txtNinzu" 
						   onblur="asjTxtItemOnBlur(this, <%=xPoint%>, 0)"
						   value="<%=cfRoundFormatNumber(apMeisaiData(P_CON_COL_WORKER5, xIdx), xPoint)%>"></td>
				<!-- 金 -->
				<td class="cell_field cell_right">
				    <input type="text" class="txtNum7" id="idTxtInput<%=xColIdx + 4 + xRowNum * 4%>" 
						   maxlength="<%=xMaxLength%>" name="txtNinzu" 
						   onblur="asjTxtItemOnBlur(this, <%=xPoint%>, 0)"
						   value="<%=cfRoundFormatNumber(apMeisaiData(P_CON_COL_WORKER6, xIdx), xPoint)%>"></td>
				<!-- 土 -->
				<td class="cell_field cell_right">
				    <input type="text" class="txtNum7" id="idTxtInput<%=xColIdx + 5 + xRowNum * 5%>" 
						   maxlength="<%=xMaxLength%>" name="txtNinzu"  
						   onblur="asjTxtItemOnBlur(this, <%=xPoint%>, 0)"
						   value="<%=cfRoundFormatNumber(apMeisaiData(P_CON_COL_WORKER7, xIdx), xPoint)%>"></td>
				<!-- 日 -->
				<td class="cell_field cell_right">
				    <input type="text" class="txtNum7" id="idTxtInput<%=xColIdx + 6 + xRowNum * 6%>" 
						   maxlength="<%=xMaxLength%>" name="txtNinzu" 
						   onblur="asjTxtItemOnBlur(this, <%=xPoint%>, 0)"
						   value="<%=cfRoundFormatNumber(apMeisaiData(P_CON_COL_WORKER8, xIdx), xPoint)%>"></td>
			  </tr>
<%		  End If	  
	    Next%>
    </table>
    
<%  'hidden項目配置 
	'明細ﾃｷｽﾄﾎﾞｯｸｽの総数を隠し項目にセット
	Dim xRecordCnt
	
	xRecordCnt = xRowNum  '最終行を除いた数
	
	'確定人数時は最終行まで含めてよいので、＋1 
	If apRequiredWorkerKbn = "2" Then
		xRecordCnt = xRecordCnt + 1
	End If
	
	xRecordCnt = xRecordCnt * 7 %>
	
	<input type="hidden" name="hidPhase">
	<input type="hidden" name="hidRecCount"  value="<%=xRecordCnt%>">
	<input type="hidden" name="selMeisaiTenpoList" value="<%=Request("selTenpoList")%>">
	<input type="hidden" name="selMeisaiBushoList" value="<%=Request("selBushoList")%>">
	
<%  'セッションチェック用hidden
    Call csSessionCheck_hiddenHtml() %>   
  </form>
<%
End Sub
%>


