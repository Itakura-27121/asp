<!-- support_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	Dim apintDisplayCount_Support			'表示件数
		

    'STEP4
    '【実績】
	Dim apintCodeMethod_Support	            'コード(指定条件)

	
	'■変数宣言
    Dim apintShoriMode
    Dim aplngTenpoCd
    
	Dim apintSyukanHituyouAvailableFlg    '週間必要数量発注 利用可能ﾌﾗｸﾞ
    Dim apintHitanniHituyouAvailableFlg   '日単位の必要数量発注 利用可能ﾌﾗｸﾞ
	Dim apHacchuShienFukugouSetteiKubun   '発注支援複合設定区分

	
Sub asInitialize_Support()
'************************************************************************
'*  関数名      : Sub asInitialize_Support()
'*  機能概要    : パターン設定画面の初期処理
'*  引数        : 無し
'*  備考        : tmfi50をもとに新規作成 (tmfj70が標準。tmfi50はアメイズ専用)
'*  更新履歴    : Rev 15.1.6 新規作成  by 藤本
'*              : Rev 19.6.10 No.19_007  イートアンド新受発注対応_発注支援（s-898）by 白水
'************************************************************************
	
	apintCodeMethod_Support	= G_CON_SHITEI_METHOD_VALUE
    apintDisplayCount_Support			= P_CON_MAX_COUNT_DEFAULT	
    apintSettei			= 2
	
	
	'--------------------------------------------------
	'【prototype】セレクトボックス・検索レイヤー用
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
	
	
	'店舗リストの存在チェック
	If Not afIsExistTenpoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 2
		Exit Sub
	End If	
	
	'店舗ログイン時はログイン店舗CDをセット
	If (apstrWkComType = CON_TENPO) Then
	    aplngTenpoCd = cfTryCLng(Trim(Session("wk_BrcCD")), 0)
	Else
	    aplngTenpoCd = 0
	End If
	
	
	apintHacchuTenHacchuAvailableFlg = 0
	apintSyukanHituyouAvailableFlg   = 0
	apHacchuShienFukugouSetteiKubun  = 0
	
	'発注支援区分データ取得
	If Not afGetHacchuShienHoushiki() Then
		apintDefault_ErrCd = 5
		Exit Sub
	End If

	If( apintHacchuTenHacchuAvailableFlg = 1 )Then
		'発注点数量パターン  データ取得
		If Not afGetHacchuTenSuryouPattern() Then
			Exit Sub
		End If
	End If

End Sub






Function afGetHacchuShienHoushiki()
'************************************************************************
'*  関数名      : Sub afGetHacchuShienHoushiki()
'*  機能概要    : 発注支援方式データ取得
'*  引数        : 無し
'*  備考        : apHacchuShienHoushikiCnt , apHacchuShienHoushikiTbl にそれぞれデータ格納
'*  更新履歴    : Rev 15.1.6 新規作成 by 藤本
'*              : Rev 18.4.17 No.18_011  棚卸数の原価への反映と食材管理マスタの改修(s-833)  by 矢俣
'*              : Rev 19.6.10 No.19_007  イートアンド新受発注対応_発注支援（s-898）by 白水
'************************************************************************
Dim xSql
Dim xParameterList
	
	afGetHacchuShienHoushiki = False
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & "     発注支援区分 "
	xSql = xSql & "    ,発注支援方式_発注点発注方式 "
	xSql = xSql & "    ,発注支援方式_週間必要数量発注方式 "
	xSql = xSql & "    ,発注支援方式_日単位必要数量発注方式 "
	xSql = xSql & "    ,発注支援複合設定区分 "
	xSql = xSql & " FROM"
	xSql = xSql & "   M_発注ｺﾝﾄﾛｰﾙ "
	xSql = xSql & " WHERE "
	xSql = xSql & "   企業CD = ? "
	xSql = xSql & " AND 発注支援区分 = 1 "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '企業CD
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apHacchuShienHoushikiCnt, apHacchuShienHoushikiTbl, "asGetHacchuShienHoushiki(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		apintResultCode = G_CON_RESULT_CODE_NO_DATA
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
		If( CLng(apHacchuShienHoushikiTbl(P_CON_COL_SHIEN_KUBUN_HACCHUTEN,0)) = 1 )Then
			apintHacchuTenHacchuAvailableFlg = 1
		End If
		
		If( CLng(apHacchuShienHoushikiTbl(P_CON_COL_SHIEN_KUBUN_SHUUKAN,0)) = 1 )Then
			apintSyukanHituyouAvailableFlg = 1
		End If

    	If( CLng(apHacchuShienHoushikiTbl(P_CON_COL_SHIEN_KUBUN_HITANNI,0)) = 1 )Then
		    apintHitanniHituyouAvailableFlg = 1
		End If
		If( CLng(apHacchuShienHoushikiTbl(P_CON_COL_SHIEN_FUKUGOU_SETTEI,0)) = 1 )Then
			apHacchuShienFukugouSetteiKubun = 1
		End If

	End Select

    Set xParameterList = Nothing
    
	afGetHacchuShienHoushiki = True
End Function


Function afGetSqlShokuzaiTanka(ByVal vintSetteiTanni)
'************************************************************************
'*  関数名      : Sub afGetSqlShokuzaiTanka()
'*  機能概要    : 食材の単価を出すSQL項目抽出のSQLを書きだす
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.6.5 新規作成 by 藤本
'************************************************************************
    Dim xSql
    xSql = ""

    If( vintSetteiTanni = P_CON_RDO_SETTEITANNI_GYOTAI )Then
        xSql = xSql & ",CASE WHEN [WK_食材一覧].半製品区分 = 1  "
        xSql = xSql & "      THEN CASE WHEN ISNULL([M_企業食材].新半製品開始日,'9999/99/99') <= CONVERT(VARCHAR, GETDATE(), 111) "
        xSql = xSql & "                THEN [M_企業食材].新半製品原価 "
        xSql = xSql & "                ELSE [M_企業食材].半製品原価 END "
        xSql = xSql & "      ELSE CASE WHEN ISNULL([WK_食材一覧].新単価開始日 ,'9999/99/99')  <= CONVERT(VARCHAR, GETDATE(), 111) "
        xSql = xSql & "                THEN [WK_食材一覧].本部新売価 "
        xSql = xSql & "                ELSE [WK_食材一覧].本部旧売価 END "
        xSql = xSql & "      END  AS 単価 "
    Else
        xSql = xSql & ",CASE WHEN [WK_食材一覧].半製品区分 = 1  "
        xSql = xSql & "      THEN CASE WHEN ISNULL([WK_食材一覧].新半製品開始日,'9999/99/99') <= CONVERT(VARCHAR, GETDATE(), 111) "
        xSql = xSql & "                THEN [WK_食材一覧].新半製品原価 "
        xSql = xSql & "                ELSE [WK_食材一覧].半製品原価 END "
        If Cstr(Session("Wk_ComType")) = CON_HONBU Then
            xSql = xSql & "      ELSE 本部売価 "
        Else
            xSql = xSql & "      ELSE 店舗売価 "
        End If
        xSql = xSql & "      END  AS 単価 "
	End If

    afGetSqlShokuzaiTanka = xSql

End Function


%>
