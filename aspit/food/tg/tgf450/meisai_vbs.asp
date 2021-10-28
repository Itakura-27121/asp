<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	'セレクトボックス要素用配列
	Dim aparrMeisai_ZaikoCtrl()		'在庫ｺﾝﾄﾛｰﾙﾏｽﾀ配列
	Dim apintMeisai_ZaikoCtrlCnt	'在庫ｺﾝﾄﾛｰﾙﾏｽﾀ配列件数
	
	Dim apintZaikoKeijoKbn          'M_在庫ｺﾝﾄﾛｰﾙ.経費科目在庫計上区分
	Dim apintUriageShiyoKbn   	    'M_在庫ｺﾝﾄﾛｰﾙ.部門別売上使用区分
	Dim apintTanaoroshiJisshiKbn	'M_在庫ｺﾝﾄﾛｰﾙ.棚卸実施区分
    Dim apintBunruiBetsuTanaKubun   'M_在庫ｺﾝﾄﾛｰﾙ.分類別棚卸区分（0:食材単位、1:発注分類単位、2:ロケーション単位
	
	Dim apstrTenpoNm                '店舗名称
    Dim apstrZaikoShimeYM		    '在庫締年月（取得値＋１ヶ月度）
	Dim apstrZaikoShimeNextYMD      '在庫締年月の翌月開始日
    Dim apstrNextZaikoShimeDay	    '次回在庫締日
	Dim apintZaikoKanriFlg          '在庫管理対象期間内判定フラグ
	Dim apintZaikoMonthFlg          '在庫管理対象期間当月・来月判定フラグ
	
	Dim apintSearchResListCnt	    '検索結果表示件数
	Dim apstrSearchResList()	    '検索結果リスト配列
	Dim apintOutputFlg		        '出力ﾌﾗｸﾞ（1：検索実行、2：画面遷移自動検索、3：更新、4：ページ遷移）
	Dim apstrShiborikomi
	
	Dim apintMenuListCnt	    	'(一覧から遷移時)ﾒﾆｭｰﾘｽﾄのカウント
	Dim aparrMenuListTbl()	    	'(一覧から遷移時)ﾒﾆｭｰﾘｽﾄのﾃﾞｰﾀ配列

	Dim apblnExistBumonFlg			'部門存在フラグ
	'＜ワークテーブル更新用＞
	Dim apstrDataList_Disp_Num	    '表示順
	Dim apstrDataList_Row_Num	    '行番号
	Dim apstrDataList_Select_Riyu	'廃棄理由
	Dim apstrDataList_Input_Suryo	'廃棄数量
	Dim apstrDataList_Err_Warning	'エラー・警告判定
	Dim apstrDisp_Num	            '表示順

	Dim aplngHaikiRiyuInit		    '廃棄理由CD(初期値)

    Dim apintProductionControlMenuViewKbn   '生産管理ﾒﾆｭｰ表示区分
	
	'在庫締状況
	Dim apstrZaikoShimeJyokyoYM     '在庫締状況年月
	Dim apstrZaikoShimeJyokyoStatus '在庫締状況ｽﾃｰﾀｽ

Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.2 新規作成 by 内田
'*			    : Rev 15.1.30 検索条件の追加(廃棄一覧からの遷移時) by 末永
'*              : Rev 16.5.24  No.15_021 生産管理(ベーカリー店舗内向け) 2次ﾌｪｰｽﾞ by 高木
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	Dim xTempEndDay
    Dim xResultCode
    Dim xstrZaikoShimeYM
    Dim xstrZaikoShimeYMNext2
    Dim xTemp
    If cfRequestToCLng("TransitFlag",0) = 0 Then
        Call csCollectOperationLog("初期表示")
    Else
    	Call csCollectOperationLog("初期表示(廃棄一覧からの遷移)")    	
    End If
    '--------------------------------------------------
	'セレクトボックス・検索レイヤー用
	'--------------------------------------------------
	'決算日＆月度ﾌﾗｸﾞを取得
	If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg)) Then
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
	
	'店舗リストの存在チェック
	If Not cfIsExistTenpoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 2
		Exit Sub
	End If
	
	'大分類リストの存在チェック
	If Not cfIsExistShokuzaiDaiBunruiList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 3
		Exit Sub
	End If

	'部門存在フラグ取得
	apblnExistBumonFlg = cfIsExistBumonList_Param(RIGHT(Session("PROCID"),1), aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode)
	'在庫ｺﾝﾄﾛｰﾙﾏｽﾀの値を取得
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [経費科目在庫計上区分]"
	xSql = xSql & ",[部門別売上使用区分]"
	xSql = xSql & ",[棚卸実施区分]"
	xSql = xSql & ",[締年月] "
    xSql = xSql & ",[分類別棚卸区分]"
	xSql = xSql & " FROM [M_在庫ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
	xSql = xSql & " WHERE [企業CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, apintMeisai_ZaikoCtrlCnt, aparrMeisai_ZaikoCtrl, "asInitialize_Meisai(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		Call csOutputSqlLogError_Param("asInitialize_Meisai(meisai_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
		apintDefault_ErrCd = 4
		Set xParameterList = Nothing
		Exit Sub
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
		Exit Sub
    End Select

    'MNT_生産管理ｺﾝﾄﾛｰﾙの存在チェック
    If Not afConfirmProductionControlIsSelected(aplngLogonKigyoCd) Then
        Exit Sub
    End If

	'廃棄一覧からの遷移時で、食材指定検索時に、ﾒﾆｭｰ列リンクを押下した際は、その食材に含まれるメニューを取り出す
	apintMenuListCnt = 0
	If( cfRequestToCLng("TransitFlag",0) = "2" AND cfRequestToCLng("ShokuzaiShiteiFlg", 0) = "1" AND cfRequestToCLng("menu",0) = "0" )Then
		If Not afGetMenuList_IchiranSenni() Then
			Exit Sub
		End If
	End If
	
    '締年月の翌月の開始日を取得(部門リスト生成のhidden値で使用)
    Call csGetGetudoDate(Left(DateAdd("m","1",CStr(aparrMeisai_ZaikoCtrl(3, 0))),7), apintKessanDay, apintGatsudoFlg, apstrZaikoShimeNextYMD , xTempEndDay)
    xstrZaikoShimeYM = aparrMeisai_ZaikoCtrl(3, 0)
    xstrZaikoShimeYMNext2 = Left(cfFormatDateYMD(DateAdd("m", 2, xstrZaikoShimeYM & "/01")), 7)
    '・締年月の月度終了日・発注分類使用期間を取得
    Call csGetGetudoDate(xstrZaikoShimeYM, apintKessanDay, apintGatsudoFlg, apdateHacchuBunruiUseDateFrom, xTemp)
    Call csGetGetudoDate(xstrZaikoShimeYMNext2, apintKessanDay, apintGatsudoFlg, xTemp, apdateHacchuBunruiUseDateTo)    			
	'変数退避
	apintZaikoKeijoKbn = CLng(aparrMeisai_ZaikoCtrl(0, 0))
	apintUriageShiyoKbn = CLng(aparrMeisai_ZaikoCtrl(1, 0))
	apintTanaoroshiJisshiKbn = CLng(aparrMeisai_ZaikoCtrl(2, 0))
    apintBunruiBetsuTanaKubun = CLng(aparrMeisai_ZaikoCtrl(4, 0))
	Set xParameterList = Nothing

	
End Sub

Function afUpdateWK_HaikiNyuryoku(ByVal vstrSessionID, _
							        ByVal vstrStartUpDateTime, _
							        ByVal vstrDataList_Disp_Num, _
							        ByVal vstrDataList_Row_Num, _
							        ByVal vstrDataList_Select_Riyu, _
							        ByVal vstrDataList_Input_Suryo, _
							        ByVal vstrDataList_Err_Warning, _
							        ByVal vstrLogName)
'************************************************************************
'*  関数名      : Function afUpdateWK_HaikiNyuryoku()
'*  機能概要    : 画面表示の生産数をワークテーブルに更新
'*  引数        : ByVal vstrSessionID				: SessionID(IN)
'*		        : ByVal vstrStartUpDateTime			: 作成日時(IN)
'*              : ByVal vstrDataList_Select_Riyu	: 廃棄理由
'*              : ByVal vstrDataList_Input_Suryo	: 廃棄数量
'*              : ByVal vstrDataList_Err_Warning	: エラー・警告判定
'*              : ByVal vstrLogName					: ログ名称(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.10.2 新規作成 by 内田
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 16.1.29 No.15_021 生産管理(ベーカリー店舗内向け)廃棄理由の初期値設定対応 by 佐藤
'*              : Rev 21.10.27 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID削除 AspitID追加 by 横尾
'************************************************************************
	Dim objBASP
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xResultCode	
	Dim xIdx
	Dim xarrDisp_Num
	Dim xarrRow_Num
	Dim xarrSelect_Riyu
	Dim xarrInput_Suryo
	Dim xarrErr_Warning
	Dim xDisp_Num
	Dim xRow_Num
	Dim xSelect_Riyu
	Dim xInput_Suryo
	Dim xErr_Warning
	
	afUpdateWK_HaikiNyuryoku = False
	
	Set xParameterList = New ParameterList
	
	xIdx = 0
	For Each xDisp_Num In Split(vstrDataList_Disp_Num, vbLf)
	
		'-- 行番号
	    xarrRow_Num     = Split(vstrDataList_Row_Num, vbLf)
		xRow_Num        = Trim(xarrRow_Num(xIdx))
	
		'入力がない場合、０セット
		'-- 廃棄理由
		If vstrDataList_Select_Riyu = "" Then 
			xSelect_Riyu = 0
		Else
			xarrSelect_Riyu = Split(vstrDataList_Select_Riyu, vbLf)
		
			xSelect_Riyu = Trim(xarrSelect_Riyu(xIdx))
			if xSelect_Riyu = "" Then xSelect_Riyu = 0 End If
		End If
		'-- 廃棄数量
		If vstrDataList_Input_Suryo = "" Then 
			xInput_Suryo = 0
		Else
			xarrInput_Suryo = Split(vstrDataList_Input_Suryo, vbLf)
		
			xInput_Suryo = Trim(xarrInput_Suryo(xIdx))
			If xInput_Suryo = "" Then
			    xInput_Suryo = 0
            ElseIf xInput_Suryo = "0" Then
                '廃棄数量が0の時、廃棄理由を初期値にする
                xSelect_Riyu = aplngHaikiRiyuInit
            End If
		End If

		'-- エラー・警告判定
		If vstrDataList_Err_Warning = "" Then 
			xErr_Warning = ""
		Else
			xarrErr_Warning = Split(vstrDataList_Err_Warning, vbLf)
		
			xErr_Warning = Trim(xarrErr_Warning(xIdx))
		End If

		'SQL文
		xSql = "UPDATE [WTG_廃棄入力] SET"
		xSql = xSql & "  [廃棄理由CD] = ?"
		xSql = xSql & " ,[廃棄数量] = ?"
		Call xParameterList.AddMoney(xSelect_Riyu)		'-- 廃棄理由CD…money
		Call xParameterList.AddMoney(xInput_Suryo)		'-- 廃棄数量…money

		xSql = xSql & " WHERE [作成日時] = ?"
		xSql = xSql & " AND [AspitID] = ?"
		xSql = xSql & " AND [表示順] = ?"
		xSql = xSql & " AND [行番号] = ?"
		Call xParameterList.AddVarchar(vstrStartUpDateTime, 19)	'作成日時…Varchar(19)
        Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID …Nvarchar(60)
		Call xParameterList.AddNumeric(xDisp_Num, 4, 0)		    '表示順…Numeric(4)
		Call xParameterList.AddNumeric(xRow_Num, 4, 0)	        '行番号…Numeric(4)
		'UPDATE実行
		xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afUpdateWK_HaikiNyuryoku(meisai_vbs.asp)", vstrLogName, apblnConst_DebugMode)
		Select Case xResultCode
		Case SQL_SUCCESS
			xParameterList.Clear()
			xIdx = xIdx + 1
		Case Else
			'SQL_NG
			apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, P_CON_MEISAI_RESULT_ERROR)
			Set xParameterList = Nothing
			Exit Function
		End Select

	Next

	Set xParameterList = Nothing
	
	afUpdateWK_HaikiNyuryoku = True
	
End Function

Function afInsertWK_HaikiNyuryoku(ByVal vstrSessionID, _
							        ByVal vstrStartUpDateTime, _
							        ByVal vstrDisp_Num, _
							        ByVal vstrLogName)
'************************************************************************
'*  関数名      : Function afInsertWK_HaikiNyuryoku()
'*  機能概要    : 画面表示の生産数をワークテーブルに更新
'*  引数        : ByVal vstrSessionID				: SessionID(IN)
'*		        : ByVal vstrStartUpDateTime			: 作成日時(IN)
'*              : ByVal vstrDisp_Num	            : 表示順(IN)
'*              : ByVal vstrLogName					: ログ名称(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.10.2  新規作成 by 内田
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 16.01.29 No.15_021 生産管理(ベーカリー店舗内向け) by 佐藤
'*              : Rev 16.5.24  NOLOCKヒント追加 by 高木
'*              : Rev 21.10.27 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID削除 AspitID追加 by 横尾
'************************************************************************
	Dim objBASP
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xResultCode
	Dim xIdx
	Dim xarrDisp_Num
	Dim xDisp_Num
	
	afInsertWK_HaikiNyuryoku = False
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xSql = "INSERT INTO [WTG_廃棄入力] "
	xSql = xSql & "([作成日時]"
	xSql = xSql & ",[AspitID]"
	xSql = xSql & ",[企業CD]"
	xSql = xSql & ",[企業名称]"
	xSql = xSql & ",[店舗CD]"
	xSql = xSql & ",[店舗名称]"
	xSql = xSql & ",[部門CD]"
	xSql = xSql & ",[部門名称]"
	xSql = xSql & ",[廃棄日]"
	xSql = xSql & ",[メニュー区分]"
	xSql = xSql & ",[メニューCD]"
	xSql = xSql & ",[メニュー名称]"
	xSql = xSql & ",[企業食材CD]"
	xSql = xSql & ",[企業食材名称]"
	xSql = xSql & ",[廃棄理由CD]"
	xSql = xSql & ",[単位]"
	xSql = xSql & ",[廃棄数量]"
	xSql = xSql & ",[廃棄単価]"
	xSql = xSql & ",[表示順]"
	xSql = xSql & ",[行番号]"
	xSql = xSql & ",[更新前廃棄理由CD]"
	xSql = xSql & ",[更新前廃棄数量]"
	xSql = xSql & ",[調理倍率]"
	xSql = xSql & ",[調理単位名称]"
	xSql = xSql & ")"
	xSql = xSql & " SELECT"
	xSql = xSql & " ? AS 作成日時"
	xSql = xSql & ",? AS AspitID"
	Call xParameterList.AddVarchar(xstrWorkDateTime, 19)	'作成日時…Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID…Nvarchar(60)
	xSql = xSql & ",[企業CD]"
	xSql = xSql & ",[企業名称]"
	xSql = xSql & ",[店舗CD]"
	xSql = xSql & ",[店舗名称]"
	xSql = xSql & ",[部門CD]"
	xSql = xSql & ",[部門名称]"
	xSql = xSql & ",[廃棄日]"
	xSql = xSql & ",[メニュー区分]"
	xSql = xSql & ",[メニューCD]"
	xSql = xSql & ",[メニュー名称]"
	xSql = xSql & ",[企業食材CD]"
	xSql = xSql & ",[企業食材名称]"
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(aplngHaikiRiyuInit, 2, 0)		'廃棄理由CD…Numeric(2)
	xSql = xSql & ",[単位]"
	xSql = xSql & ",0"
	xSql = xSql & ",[廃棄単価]"
	xSql = xSql & ",[表示順]"
	xSql = xSql & ",MAX([行番号]) + 1"
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(aplngHaikiRiyuInit, 2, 0)		'更新前廃棄理由CD…Numeric(2)
	xSql = xSql & ",0"
	xSql = xSql & ",[調理倍率]"
	xSql = xSql & ",[調理単位名称]"
	
	xSql = xSql & " FROM [WTG_廃棄入力] WITH(NOLOCK)"

	xSql = xSql & " WHERE [作成日時] = ?"
	xSql = xSql & " AND [AspitID] = ?"
	xSql = xSql & " AND [表示順] = ?"
	Call xParameterList.AddVarchar(vstrStartUpDateTime, 19)	'作成日時…Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID…Nvarchar(60)
	Call xParameterList.AddNumeric(vstrDisp_Num, 4, 0)		'表示順…Numeric(4)
	xSql = xSql & " GROUP BY [作成日時],[AspitID],[企業CD],[企業名称],[店舗CD],[店舗名称],[部門CD],[部門名称],[廃棄日],[メニュー区分],[メニューCD],[メニュー名称],[企業食材CD],[企業食材名称],[単位],[廃棄単価],[表示順],[調理倍率],[調理単位名称]"

	'INSERT実行
	xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afInsertWK_HaikiNyuryoku(meisai_vbs.asp)", vstrLogName, apblnConst_DebugMode)
	Select Case xResultCode
	Case SQL_SUCCESS
		xParameterList.Clear()

		Set xParameterList = Nothing
	
		afInsertWK_HaikiNyuryoku = True
	Case Else
		'SQL_NG
		apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, P_CON_MEISAI_RESULT_ERROR)
		Set xParameterList = Nothing
		Exit Function
	End Select
	
End Function



Function afGetMenuList_IchiranSenni() 
'************************************************************************
'*  関数名      : Function afGetMenuList_IchiranSenni()
'*  機能概要    : 一覧から食材指定検索でﾒﾆｭｰ列リンク押下での遷移時、メニューのリストを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.3.30  新規作成 by 藤本
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 16.5.24  NOLOCKヒント追加 by 高木
'************************************************************************

	afGetMenuList_IchiranSenni = False
	
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xResultCode
	Dim xstrWorkDateTime
	Dim xstrHaikiDate
	Dim xintTenpoCd
	Dim xintBumonCd
	
	Set xParameterList = New ParameterList
	
	xstrWorkDateTime = cfRequestToCStr("MenuList_WkSystemTime")
	xstrHaikiDate    = cfRequestToCStr("Haikibi")
	xintTenpoCd      = cfRequestToCLng("Tempo",0)
	xintBumonCd      = cfRequestToCLng("Bumon",0)
	
	'SQL文
	xSql = ""
	xSql = xSql & " SELECT DISTINCT "
	xSql = xSql & "    ﾒﾆｭｰCD "
	xSql = xSql & " FROM WTG_廃棄一覧_ﾒﾆｭｰﾘｽﾄ WITH(NOLOCK)"
	xSql = xSql & " WHERE "
	xSql = xSql & "     [SESSIONID] = ?"
	xSql = xSql & " AND  [作成日時] = ?"
	xSql = xSql & " AND  [企業CD] = ? "
	xSql = xSql & " AND  [廃棄日] = ? "
	xSql = xSql & " AND  [店舗CD] = ? "
	xSql = xSql & " AND  [部門CD] = ? "
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID…Varchar(20)
	Call xParameterList.AddVarchar(xstrWorkDateTime, 19)	    '作成日時…Varchar(19)
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD…Numeric(8, 0)
	Call xParameterList.AddVarchar(xstrHaikiDate, 10)		    '廃棄日…Varchar(10)
	Call xParameterList.AddNumeric(xintTenpoCd, 4, 0)			'店舗CD…Numeric(4, 0)
	Call xParameterList.AddNumeric(xintBumonCd, 4, 0)			'部門CD…Numeric(4, 0)
	
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, apintMenuListCnt, aparrMenuListTbl, "afGetMenuList_IchiranSenni(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		apintMenuListCnt = 0
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End Select

	Set xParameterList = Nothing
	
	afGetMenuList_IchiranSenni = True

End Function

Function afConfirmProductionControlIsSelected(ByVal vlngKigyoCd)
'************************************************************************
'*  関数名      : Function afConfirmProductionControlIsSelected
'*  機能概要    : MNT_生産管理ｺﾝﾄﾛｰﾙにログイン企業のデータが存在するか確認
'*  引数        : ByVal vlngKigyoCd        : 企業CD
'*  戻り値      : True:正常時、False:異常時
'*  備考        : False時のapintResultCode
'*              : G_CON_RESULT_CODE_NG_RETRY_POSSIBLE:異常時（リトライ可能）
'*              : G_CON_RESULT_CODE_NG               :異常時
'*  更新履歴    : Rev 16.5.24  新規作成 by 高木
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xTemp

    afConfirmProductionControlIsSelected = False

    Set xParameterList = New ParameterList

    'SQL文
    xSql = ""
    xSql = xSql & "SELECT * FROM [MNT_生産管理ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
    xSql = xSql & " WHERE [MNT_生産管理ｺﾝﾄﾛｰﾙ].[企業CD] = ?"
    Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)   '企業CD:Numeric(8, 0)

    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afConfirmProductionControlIsSelected(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        'データあり⇒「生産管理ﾒﾆｭｰ」表示
        apintProductionControlMenuViewKbn = P_CON_PRODUCTION_CONTROL_MENU_DISPLAY
    Case SQL_DATA_NONE
        'データなし「生産管理ﾒﾆｭｰ」非表示
        apintProductionControlMenuViewKbn = P_CON_PRODUCTION_CONTROL_MENU_HIDE
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select

    afConfirmProductionControlIsSelected = True

End Function

Function afGetZaikoShimeJyokyo(ByRef vZaikoShimeJyokyoYM, ByRef vZaikoShimeJyokyoStatus)
'************************************************************************
'*  関数名      : Function afGetZaikoShimeJyokyo()
'*  機能概要    : 在庫締処理状況の取得
'*  引数        : vZaikoShimeJyokyoYM, vZaikoShimeJyokyoStatus
'*  備考        : 
'*  更新履歴    : Rev 21.1.22  No.181 在庫締と在庫操作のタイミング重複時の不正データ生成回避対応（s-1078） by 鈴木
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	Dim xResultCode
	
	afGetZaikoShimeJyokyo = False
	
	'在庫ｺﾝﾄﾛｰﾙﾏｽﾀの値を取得
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT 企業CD"
	xSql = xSql & "     , 締年月"
	xSql = xSql & "     , 処理ｽﾃｰﾀｽ"
	xSql = xSql & "  FROM VG_在庫締最新状況 WITH(NOLOCK)"
	xSql = xSql & " WHERE 企業CD = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)    '企業CD:Numeric(8, 0)
	'SQL実行
	xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetZaikoShimeJyokyo(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Select Case xResultCode
		Case SQL_DATA_NONE
			Call csOutputSqlLogError_Param("afGetZaikoShimeJyokyo(meisai_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
			apintResult = P_CON_MEISAI_RESULT_DATA_NONE
			Set xParameterList = Nothing
			Exit Function
		Case SQL_SUCCESS
			vZaikoShimeJyokyoYM     = CStr(xTempTbl(1, 0))
			vZaikoShimeJyokyoStatus = CStr(xTempTbl(2, 0))
		Case Else 'SQL_NG
			apintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, P_CON_MEISAI_RESULT_ERROR)
			Set xParameterList = Nothing
			Exit Function
	End Select
	
	'正常終了
	afGetZaikoShimeJyokyo = True
	
End Function


%>
