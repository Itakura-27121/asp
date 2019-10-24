<!-- meisai.asp -->
<head>
    <style type="text/css">
        .auto-style1 {
            height: 44px;
        }
    </style>
</head>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  機能概要　　　: 曜日別売上割合入力の明細画面を表示
'*  備考　　　　　:
'*  更新履歴　    : Rev 12.6.27 新勤怠管理4次フェーズ対応 by 江崎
'*				　: Rev 12.6.27 検索条件を明細に表示 by 高木
'*          　　　: Rev 19.11.11 No.19_035  ios12,android9対応(s-978) by 川浪
'************************************************************************

'************************************************************************
' 変数定義 
'************************************************************************
Dim apMeisaiMsgCd			'明細処理時メッセージ表示用コード

' --- 検索条件 ----
Dim apstrPTenpoIdx			'検索条件 - 店舗Index
Dim apstrPTenpoCd			'検索条件 - 店舗CD(店舗Indexより変換)
Dim apstrPTenpoNm			'検索条件 - 店舗名称
Dim apstrPWeek				'検索条件 - 曜日

'--- 勤怠基本マスタ設定項目 ---
Dim apOutPutTimeDivision	'出力時間区分
Dim apAnalyzeTimeItem		'分析時間単位
Dim apStartTime				'開始時間
Dim apEndTime				'終了時間

'--- 明細表示項目 ---
Dim apMeisaiData()			'明細表示用データ

'--- テーブルカラム判定用 ---
Dim apColumu				'S(精算時間),O(オーダー時間)



'--- 明細カラム数定義 ---
Const P_CON_COL_TIME         = 0  '時間(0000)
Const P_CON_COL_TIME_DISP    = 1  '表示用時間(00時00分)
Const P_CON_COL_DISP2        = 2  '入力データ(平均売上金額)
Const P_CON_COL_DISP3        = 3  '表示データ(金額構成比)
Const P_CON_COL_DISP4        = 4  '入力データ(平均客数)
Const P_CON_COL_DISP5        = 5  '表示データ(客数構成比)
Const P_CON_COL_DISP6        = 6  '表示データ(客単価)
Const P_CON_COL_NUM          = 6  '明細データ配列のカラム数
%>

<%
Sub asMeisaiInit()
'************************************************************************
'*  関数名　　: Sub asMeisaiInit() 
'*  機能概要　: 明細部共通初期処理
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.6.27 新勤怠管理4次フェーズ対応 by 江崎
'************************************************************************

    'メッセージコード初期化
    apMeisaiMsgCd = 0
    
    '検索条件のパラメータを設定する
    If apstrPhase = P_CON_UPDATE Then
		apstrPTenpoIdx = Request("selMeisaiTenpoList")
	Else
		apstrPTenpoIdx = Request("selTenpoList")
	End If
    
    apstrPWeek = Request("selWeek")
    
    '選択店舗情報取得(店舗Index⇒店舗CDへの変換)
    If Not afGetTenpoInfo Then
        Exit Sub
    End If
    
    '【各処理フェーズ共通】勤怠基本マスタ設定取得
	If Not afGetWorkConfig() Then
		Exit Sub
	End If			

	'データの取得/更新先を設定
	If apOutPutTimeDivision = "0" Then
		'精算時間
		apColumu = "S"
	Else
		'オーダー時間
		apColumu = "O"
	End If

    '処理フェーズにより、処理を振り分ける
    Select Case apstrPhase
        Case P_CON_SEARCH  '検索
        
            ' 各項目取得(明細データ)
			If Not afGetMeisaiData() Then
				Exit Sub
			End If

        Case P_CON_UPDATE  '更新
            If Not afUpdate() Then
				Exit Sub
            End If

        Case P_CON_RECALC  '再計算
			If Not afReCalc() Then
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
'*  更新履歴　: Rev 12.6.27 新勤怠管理4次フェーズ対応 by 江崎
'*			　: Rev 12.6.27 検索条件を明細に表示 by 高木
'************************************************************************
Dim xSql
Dim xCnt
Dim xArr()

    afGetTenpoInfo = False

    '店舗名を取得する
    xSql = ""
    xSql = xSql & " SELECT 表示店舗CD"
    xSql = xSql & "			,表示名称 "
    xSql = xSql & " FROM MT_店舗選択表示 "
    xSql = xSql & " WHERE ﾛｸﾞｵﾝ企業CD = " & aplngKigyoCd
    xSql = xSql & "   AND 表示順      = " &  apstrPTenpoIdx
	Select Case cfMkArraySearchData(xSql,xCnt,xArr, False)
        Case SQL_NG
            'ｴﾗｰ
            apMeisaiMsgCd = SQL_NG
			Call csOutputLogTxt(err.number, "afGetTenpoInfo(meisai.asp):" & err.Description & _
											"【SQL】" & xSql, "Error",apstrPGID)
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
Function afGetWorkConfig()
'************************************************************************
'*  関数名　　: Function afGetWorkConfig() 
'*  機能概要　: 勤怠設定取得
'*  引数　　　: 無し
'*  戻り値    : 成功時 true / 失敗時 false
'*  備考　　　:
'*  更新履歴　: Rev 12.6.27 新勤怠管理4次フェーズ対応 by 江崎
'************************************************************************
Dim xSql
Dim xCnt
Dim xArr()

	afGetWorkConfig = False
	
	'SQL作成
	xSql =        "SELECT "
	xSql = xSql & " 出力時間区分,分析時間単位,開始時間,終了時間 "
	xSql = xSql & "FROM VM_店舗別勤怠設定 "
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
			apMeisaiMsgCd = 4
			Exit Function
		Case SQL_SUCCESS
			'取得項目を変数に設定
			apOutPutTimeDivision = CStr(xArr(0, 0))
			apAnalyzeTimeItem    = CStr(xArr(1, 0))
			apStartTime			 = CStr(xArr(2, 0))
			apEndTime			 = CStr(xArr(3, 0))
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
'*  更新履歴　: Rev 12.6.27 新勤怠管理4次フェーズ対応 by 江崎
'************************************************************************
Dim xStr
Dim xDataCnt
Dim xArrData()
Dim xTimeTblData()	'明細作成用一時データ(明細行数確定用)
Dim xTimeIdx		'ｼﾌﾄ時間帯件数
Dim xDataIdx		'添え字
Dim xTempTime		'時間比較用
Dim xKingakuGokei	'平均売上金額合計
Dim xKyakusuGokei	'平均客数合計
Dim xKyakuTanka		'客単価(計算用)
Dim xKouseihi		'構成比(計算用)

	'初期化
	afGetMeisaiData = False
	
	'明細データ用の配列定義(時間のみが入った空のテーブル)
	Call asCreateMeisaiDefaultData(xTimeTblData)
	
	'明細データテーブルサイズ定義
	Dim xWkSize
	xWkSize = UBound(xTimeTblData, 2) + 1
	
	ReDim Preserve apMeisaiData(P_CON_COL_NUM, xWkSize) 
	
	'テーブルデータの初期化(時間のみをセット)
	For xTimeIdx = 0 To UBound(xTimeTblData, 2)
		apMeisaiData(P_CON_COL_TIME, CInt(xTimeIdx)) = xTimeTblData(0, xTimeIdx)
		apMeisaiData(P_CON_COL_TIME_DISP, CInt(xTimeIdx)) = xTimeTblData(1, xTimeIdx)
		apMeisaiData(P_CON_COL_DISP2, CInt(xTimeIdx)) = 0
		apMeisaiData(P_CON_COL_DISP3, CInt(xTimeIdx)) = "0.00"
		apMeisaiData(P_CON_COL_DISP4, CInt(xTimeIdx)) = 0
		apMeisaiData(P_CON_COL_DISP5, CInt(xTimeIdx)) = "0.00"
		apMeisaiData(P_CON_COL_DISP6, CInt(xTimeIdx)) = 0
	Next
	
	'合計行 の初期化
	apMeisaiData(P_CON_COL_TIME, CInt(xWkSize)) = "合計"
	apMeisaiData(P_CON_COL_TIME_DISP, CInt(xWkSize)) = ""
	apMeisaiData(P_CON_COL_DISP2, CInt(xWkSize)) = 0
	apMeisaiData(P_CON_COL_DISP3, CInt(xWkSize)) = ""
	apMeisaiData(P_CON_COL_DISP4, CInt(xWkSize)) = 0
	apMeisaiData(P_CON_COL_DISP5, CInt(xWkSize)) = ""
	apMeisaiData(P_CON_COL_DISP6, CInt(xWkSize)) = 0


	'SQL文作成
	xStr =        "SELECT "
	xStr = xStr & "  時間, 分,"
	xStr = xStr &  apColumu & "平均売上金額, "
	xStr = xStr &  apColumu & "平均売上客数, "
	xStr = xStr &  apColumu & "金額構成比, "
	xStr = xStr &  apColumu & "客数構成比 "
	
	'■FROM句
	xStr = xStr & "FROM E_ｼﾌﾄ売上割合F "

	'■WHERE句
	xStr = xStr & "WHERE 企業CD = " & aplngKigyoCd
	xStr = xStr & "  AND 店舗CD = " & apstrPTenpoCd
	xStr = xStr & "  AND 曜日   = " & apstrPWeek
	
	Select Case cfMkArraySearchData(xStr, xDataCnt, xArrData, False)
		Case SQL_NG
			'ｴﾗｰ
			apMeisaiMsgCd = SQL_NG
			Call csOutputLogTxt(err.number,"afGetMeisaiData(meisai.asp):" & _
								err.Description & "【SQL】" & xStr, "Error", apstrPGID)
			Exit Function
		Case SQL_SUCCESS
			'データ取得成功時、明細データ配列に詰め替える
			
			For xDataIdx = 0 To UBound(xArrData, 2)
				'タイムテーブル件数分繰り返す
				For xTimeIdx = 0 To UBound(xTimeTblData, 2)
					'時分
					xTempTime = Right("0" & Trim(xArrData(0, xDataIdx)), 2) & Right("0" & Trim(xArrData(1, xDataIdx)), 2)
					If xTempTime = Trim(apMeisaiData(P_CON_COL_TIME, xTimeIdx)) Then

						'平均売上金額
						apMeisaiData(P_CON_COL_DISP2, xTimeIdx) = cfChgKingaku(cfRoundFormatNumber(xArrData(2, xDataIdx), 0))
						'金額構成比
						xKouseihi = 0
						xKouseihi = Ccur(xArrData(4, xDataIdx)) * 100
						apMeisaiData(P_CON_COL_DISP3, xTimeIdx) = cfRoundFormatNumber(xKouseihi, 2)
						'平均客数
						apMeisaiData(P_CON_COL_DISP4, xTimeIdx) = cfChgKingaku(cfRoundFormatNumber(xArrData(3, xDataIdx), 0))
						'客数構成比
						xKouseihi = 0
						xKouseihi = Ccur(xArrData(5, xDataIdx)) * 100
						apMeisaiData(P_CON_COL_DISP5, xTimeIdx) = cfRoundFormatNumber(xKouseihi, 2)
						'客単価
						xKyakuTanka = 0
						If Clng(xArrData(3, xDataIdx)) <> 0 Then
							xKyakuTanka = Clng(xArrData(2, xDataIdx)) / Clng(xArrData(3, xDataIdx))
						End If
						apMeisaiData(P_CON_COL_DISP6, xTimeIdx) = cfChgKingaku(cfRoundFormatNumber(xKyakuTanka, 0))
						
						xKingakuGokei = xKingakuGokei + Clng(xArrData(2, xDataIdx))
						xKyakusuGokei = xKyakusuGokei + Clng(xArrData(3, xDataIdx))
						
					End If
				Next
				
				'合計を設定
				apMeisaiData(P_CON_COL_DISP2, CInt(xWkSize)) = cfChgKingaku(cfRoundFormatNumber(xKingakuGokei, 0))
				apMeisaiData(P_CON_COL_DISP4, CInt(xWkSize)) = cfChgKingaku(cfRoundFormatNumber(xKyakusuGokei, 0))
				xKyakuTanka = 0
				If Clng(xKyakusuGokei) <> 0 Then
					xKyakuTanka = Clng(xKingakuGokei) / Clng(xKyakusuGokei)
					apMeisaiData(P_CON_COL_DISP6, CInt(xWkSize)) = cfChgKingaku(cfRoundFormatNumber(xKyakuTanka, 0))
				End If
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
'*  更新履歴　: Rev 12.6.27 新勤怠管理4次フェーズ対応 by 江崎
'************************************************************************
Dim xIdx
Dim xWkTime
	
	'初期化
	xIdx = 0
	xWkTime = apStartTime
	
	Do
		'月曜～日曜×開始時間～終了時間のデータ配列を作成する
		'(時間(0800)、表示時間(8時00分))
	
		ReDim Preserve xTimeTbl(1, xIdx) 
		
		'------ 各項目設定 ------
		'時間
		xTimeTbl(0, xIdx) = Left(xWkTime, 2) & Right(xWkTime, 2)
		
		'表示時間
		xTimeTbl(1, xIdx) = Left(xWkTime, 2) & "時"
		If apAnalyzeTimeItem = "1" Then
			'分析時間単位が「時分」の場合、"xx分" を付与
			xTimeTbl(1, xIdx) = xTimeTbl(1, xIdx) &  Right(xWkTime, 2) & "分"
		End If
		
		'時間繰り上げ(次の時間を設定)
		If (apAnalyzeTimeItem = "0") or (apAnalyzeTimeItem = "1" and Right(xWkTime, 2) = "30") Then
			If CInt(Left(xWkTime, 2)) < 23 Then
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
'*  更新履歴　: Rev 12.6.27 新勤怠管理4次フェーズ対応 by 江崎
'************************************************************************
Dim xCnt    		'SQL実行件数
Dim xKensuu			'件数
Dim xIdx			'添え字
Dim xRecIdx			'添え字
Dim xRecCount		'総明細数
Dim xStr
Dim xSalesWork		'平均売上金額用ワーク(カンマを外した値)
Dim xCustomersWork	'平均売上金額用ワーク(カンマを外した値)

	afUpdate = False

	'登録するデータの数を設定
	xRecCount = CInt(Request("hidRecCount"))

	'ﾄﾗﾝｻﾞｸｼｮﾝ開始
	objConn.BeginTrans	

	'(1)全件削除(Delete-Insertで登録のため)
	xStr = ""
	xStr = xStr & " DELETE FROM E_ｼﾌﾄ売上割合F "
	xStr = xStr & "  WHERE 企業CD = " & aplngKigyoCd
	xStr = xStr & "    AND 店舗CD = " & apstrPTenpoCd
	xStr = xStr & "    AND 曜日   = " & apstrPWeek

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
	'登録処理(テキストボックスの数分ループ)
	For xRecIdx = 1 To xRecCount
		'平均売上金額、平均客数のカンマをはずす
		xSalesWork = Replace(Request("txtSales")(xRecIdx), ",", "")
		xCustomersWork = Replace(Request("txtCustomers")(xRecIdx), ",", "")
	
		'INSERT文
		xStr =          "INSERT INTO E_ｼﾌﾄ売上割合F "
		xStr = xStr & " ( 企業CD "
		xStr = xStr & " , 店舗CD "
		xStr = xStr & " , 曜日 "
		xStr = xStr & " , 時間 "
		xStr = xStr & " , 分 "
		xStr = xStr & " , " & apColumu & "平均売上金額"
		xStr = xStr & " , " & apColumu & "金額構成比"
		xStr = xStr & " , " & apColumu & "平均売上客数"
		xStr = xStr & " , " & apColumu & "客数構成比"
		xStr = xStr & " , ﾕｰｻﾞID "
		xStr = xStr & " , 更新日付 "
		xStr = xStr & ") VALUES ("
		xStr = xStr & aplngKigyoCd								'企業CD
		xStr = xStr & "," & apstrPTenpoCd						'店舗CD
		xStr = xStr & "," & apstrPWeek							'曜日
		xStr = xStr & "," & Request("hidHour")(xRecIdx)			'時間
		xStr = xStr & "," & Request("hidMinute")(xRecIdx)		'分
		xStr = xStr & "," & xSalesWork							'平均売上金額
		xStr = xStr & "," & Request("hidSalesRatio")(xRecIdx)	'金額構成比
		xStr = xStr & "," & xCustomersWork						'平均客数
		xStr = xStr & "," & Request("hidCustRatio")(xRecIdx)	'客数構成比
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

	'ｺﾐｯﾄ
	objConn.CommitTrans

	'正常終了時、メッセージコードを設定
    apMeisaiMsgCd = UPDATE_SUCCESS

	afUpdate = True
End Function
%>

<%
Function afReCalc()
'************************************************************************
'*  関数名　　: Function afReCalc() 
'*  機能概要　: 再計算処理
'*  引数　　　: なし
'*  戻り値    : 成功時 true / 失敗時 false
'*  備考　　　:
'*  更新履歴　: Rev 12.6.27 新勤怠管理4次フェーズ対応 by 江崎
'************************************************************************
Dim xSql

    afReCalc = False

	'ﾄﾗﾝｻﾞｸｼｮﾝ開始
	objConn.BeginTrans	

	'"WE_曜日別平均売上"を作成するストアドを実行
	xStr = "PE_曜日別平均売上計算2 " & aplngKigyoCd & "," & apstrPTenpoCd
	objConn.EXECUTE xStr
	If err<>0 Then
		'ﾛｰﾙﾊﾞｯｸ
		objConn.RollbackTrans
		'ログ出力
		Call csOutputLogTxt(err.number,"afReCalc(meisai.asp):" & _
				    err.Description & "【SQL】" & xSql, "Error", apstrPGID)
		Exit Function
	End If

	'"WE_曜日別平均売上"から"E_ｼﾌﾄ売上割合F"を作成するストアドを実行
	xStr = "PE_曜日時間別平均売上計算2 " & aplngKigyoCd & "," & apstrPTenpoCd & ",'" & apstrLogonId & "'"
	objConn.EXECUTE xStr
	If err<>0 Then
		'ﾛｰﾙﾊﾞｯｸ
		objConn.RollbackTrans
		'ログ出力
		Call csOutputLogTxt(err.number,"afReCalc(meisai.asp):" & _
				    err.Description & "【SQL】" & xSql, "Error", apstrPGID)
		Exit Function
	End If


	'ｺﾐｯﾄ
	objConn.CommitTrans

	'正常終了時、メッセージコードを設定
    apMeisaiMsgCd = UPDATE_RECALC_SUCCESS
    
    afReCalc = True
    
End Function
%>

<%
Sub asMakeMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMakeMeisaiHTML() 
'*  機能概要　: 明細HTML作成メイン処理
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.6.27 新勤怠管理4次フェーズ対応 by 江崎
'************************************************************************

    If apMeisaiMsgCd = 0 Then
        'エラーなし、かつ検索時は明細HTML作成
        If apstrPhase = P_CON_SEARCH Then
        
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
'*  更新履歴　: Rev 12.6.27 新勤怠管理4次フェーズ対応 by 江崎
'*			　: Rev 12.6.27 検索条件を明細に表示 by 高木
'*          　: Rev 19.11.11 No.19_035  ios12,android9対応(s-978) by 川浪
'************************************************************************
Dim xMaxLength			'入力値最大桁数
Dim xPoint				'小数点桁数
Dim xRowIdx				'合計行番号
Dim xRowNum				'明細データ総行数
Dim xIdx
Dim xWeekDay
	
	select case request("selWeek")
	case "1"
		xWeekDay = "日"
	case "2"
		xWeekDay = "月"
	case "3"
		xWeekDay = "火"
	case "4"
		xWeekDay = "水"
	case "5"
		xWeekDay = "木"
	case "6"
		xWeekDay = "金"
	case "7"
		xWeekDay = "土"
	end select
%>
	<br>
    <form name="frmMeisai" id="idFrmMeisai" action="../<%=LCase(apstrPGID)%>/default.asp" target="_self"
		method="POST" onsubmit="return false">

	<label class="forMessage">店舗名 ： <%= apstrPTenpoNm %>　　曜日 ： <%= xWeekDay %></label>

    <table>
      <colgroup>
        <col width="100px" />
        <col width="100px" />
        <col width="120px" />
        <col width="70px" />
        <col width="120px" />
        <col width="100px" />
      </colgroup>
      <tr>
        <td class="auto-style1">時間</td>
        <td class="auto-style1">平均売上金額</td>
        <td class="auto-style1">金額構成比(%)</td>
        <td class="auto-style1">平均客数</td>
        <td class="auto-style1">客数構成比(%)</td>
        <td class="auto-style1">客単価</td>
      </tr>
         
<%	  '明細総行数設定
	  xRowNum = UBound(apMeisaiData, 2)
	  
	  '明細メイン表示処理
	  For xIdx = 0 To xRowNum
	      
		  '最終行の場合、合計行を表示
		  If xIdx = xRowNum Then %>
		      <tr>
		        <td class="cell_header cell_center">
		            <%=CStr(apMeisaiData(P_CON_COL_TIME, xRowNum))%>
		        </td>
				<td id="idSumSales" class="cell_header cell_right">
					<%= apMeisaiData(P_CON_COL_DISP2, xRowNum)%>
	  	  		</td>
				<td class="cell_header cell_right">
					<%= apMeisaiData(P_CON_COL_DISP3, xRowNum)%>
	  	  		</td>
				<td id="idSumCustomers" class="cell_header cell_right">
					<%= apMeisaiData(P_CON_COL_DISP4, xRowNum)%>
	  	  		</td>
				<td class="cell_header cell_right">
					<%= apMeisaiData(P_CON_COL_DISP5, xRowNum)%>
	  	  		</td>
				<td id="idSumCustTransaction" class="cell_header cell_right">
					<%= apMeisaiData(P_CON_COL_DISP6, xRowNum)%>
	  	  		</td>
		      </tr>
<%		  Else 
		  '明細行作成 %> 
			  <tr>
			    <td class="cell_field cell_center">
			      <%=CStr(apMeisaiData(P_CON_COL_TIME_DISP, xIdx))%>
				    <input type="hidden" name="hidHour" value="<%=CStr(Left(apMeisaiData(P_CON_COL_TIME, xIdx), 2))%>">
				    <input type="hidden" name="hidMinute" value="<%=CStr(Right(apMeisaiData(P_CON_COL_TIME, xIdx), 2))%>">
				    <input type="hidden" name="hidSalesRatio" value="<%=apMeisaiData(P_CON_COL_DISP3, xIdx)%>">
				    <input type="hidden" name="hidCustRatio" value="<%=apMeisaiData(P_CON_COL_DISP5, xIdx)%>">
				</td>
				<!-- 平均売上金額 -->
				<td class="cell_field cell_right">
					<input type="text" class="txtNum10" id="idTxtInput<%=xIdx%>" 
						   maxlength="10" name="txtSales"
						   onblur="asjTxtItemOnBlur(<%=xIdx%>, 'Kingaku')"
						   value="<%=apMeisaiData(P_CON_COL_DISP2, xIdx)%>">
				</td>
				<!-- 金額構成比(%) -->
				<td id="idSalesRatio" class="cell_field cell_right">
					<%=apMeisaiData(P_CON_COL_DISP3, xIdx)%>
				</td>
				<!-- 平均客数 -->
				<td class="cell_field cell_right">
					<input type="text" class="txtNum7" id="idTxtInput<%=xIdx + xRowNum%>" 
						   maxlength="7" name="txtCustomers"
						   onblur="asjTxtItemOnBlur(<%=xIdx%>, 'Kyakusu')"
						   value="<%=apMeisaiData(P_CON_COL_DISP4, xIdx)%>">
				</td>
				<!-- 客数構成比(%) -->
				<td id="idCustRatio" class="cell_field cell_right">
					<%=apMeisaiData(P_CON_COL_DISP5, xIdx)%>
				</td>
				<!-- 客単価 -->
				<td id="idCustTransaction" class="cell_field cell_right">
					<%=apMeisaiData(P_CON_COL_DISP6, xIdx)%>
				</td>
			  </tr>
<%		  End If	  
	    Next%>
    </table>
    
<%  'hidden項目配置 
	'明細ﾃｷｽﾄﾎﾞｯｸｽの総数を隠し項目にセット
	Dim xRecordCnt
	
	xRecordCnt = xRowNum  '最終行を除いた数
%>
	
	<input type="hidden" name="hidPhase">
	<input type="hidden" name="hidRecCount"  value="<%=xRecordCnt%>">
	<input type="hidden" name="selMeisaiTenpoList" value="<%=Request("selTenpoList")%>">
	<input type="hidden" name="selWeek" value="<%=Request("selWeek")%>">
	
	
<%  'セッションチェック用hidden
    Call csSessionCheck_hiddenHtml() %>   
  </form>
<%
End Sub
%>