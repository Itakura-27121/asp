<!-- Rev 14.7.9 vbs_vbscript_print.asp -->
<%
'************************************************************************
'*  モジュール名    : vbScript汎用関数（帳票用機能）
'*  機能概要        : 
'*  備考            : 帳票出力を行う画面で使用する関数のみ追加
'*  更新履歴        : Rev 14.7.9  vbs_vbscript.aspのRev 14.6.11から分離 by 吉村
'*                  :     実装関数
'*                  :     ・cfUpdateBatchParamRptDispConf
'*                  :     ・cfGetBatchParamRptDispConf
'*                  :     ・cfMakeJavaReportCommand
'************************************************************************

Function cfUpdateBatchParamRptDispConf(ByVal vstrSessionId, ByVal vstrCreateDate)
'************************************************************************
'*  関数名      : Function cfUpdateBatchParamRptDispConf
'*  機能概要    : WZ_ﾊﾞｯﾁ処理ﾊﾟﾗﾒｰﾀに帳票表示設定を追加
'*  引数        : ByVal vstrSessionId  :SESSIONID
'*              : ByVal vstrCreateDate :作成日時
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.4.24  新規作成 by 吉村
'************************************************************************
Dim xstrKigyoCd_L
Dim xstrKigyoNm_L
Dim xstrKigyoLb_R
Dim xstrKigyoCd_R
Dim xstrKigyoNm_R
Dim xstrTenpoNm
Dim xstrJoinSql
Dim xRecCnt
	
	cfUpdateBatchParamRptDispConf = False
	
	'帳票表示設定を取得
	If Not(cfGetBatchParamRptDispConf(SESSION("wk_ComCD"), SESSION("wk_BrcCD"), SESSION("wk_ComType"), "WZ_ﾊﾞｯﾁ処理ﾊﾟﾗﾒｰﾀ", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrKigyoCd_L, xstrKigyoNm_L, xstrKigyoLb_R, xstrKigyoCd_R, xstrKigyoNm_R _
						, xstrTenpoNm, False)) Then
		'エラー
		Call csOutputLogTxt(err.number, "cfUpdateBatchParamRptDispConf:" & err.Description & "【SQL】" & xStr, "Error", SESSION("PROCID"))
		Exit Function
	End If
	
	'SQL文
	xStr = "UPDATE [WZ_ﾊﾞｯﾁ処理ﾊﾟﾗﾒｰﾀ] SET"
	xStr = xStr & " [企業Lコード] = " & xstrKigyoCd_L
	xStr = xStr & ",[企業L名称] = "   & xstrKigyoNm_L
	xStr = xStr & ",[企業Rラベル] = " & xstrKigyoLb_R
	xStr = xStr & ",[企業Rコード] = " & xstrKigyoCd_R
	xStr = xStr & ",[企業R名称] = "   & xstrKigyoNm_R
	xStr = xStr & ",[店舗名称] = "    & xstrTenpoNm
	xStr = xStr & " FROM [WZ_ﾊﾞｯﾁ処理ﾊﾟﾗﾒｰﾀ]"
	xStr = xStr & xstrJoinSql
	xStr = xStr & " WHERE [WZ_ﾊﾞｯﾁ処理ﾊﾟﾗﾒｰﾀ].[SESSIONID] = '" & vstrSessionId & "'"
	xStr = xStr & "   AND [WZ_ﾊﾞｯﾁ処理ﾊﾟﾗﾒｰﾀ].[作成日時] = '" & vstrCreateDate & "'"
	
	'UPDATE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		Call csOutputLogTxt(err.number, "cfUpdateBatchParamRptDispConf:" & err.Description & "【SQL】" & xStr, "Error", SESSION("PROCID"))
		Exit Function
	End If
	
	cfUpdateBatchParamRptDispConf = True
	
End Function

Function cfGetBatchParamRptDispConf(ByVal vKigyoCd, ByVal vTenpoCd, ByVal vUserKbn, ByVal vDataTableName, ByVal vJoinItemNameKigyo, ByVal vJoinItemNameTenpo, _
									ByRef rstrJoinSql, ByRef rstrItemKigyoL_CD, ByRef rstrItemKigyoL_NM, _
									ByRef rstrItemKigyoR_LB, ByRef rstrItemKigyoR_CD, ByRef rstrItemKigyoR_NM, ByRef rstrItemTenpoNM, _
									ByVal vFlgConnectDB)
'************************************************************************
'*  関数名      : Function cfGetBatchParamRptDispConf
'*  機能概要    : 帳票表示設定を取得する
'*  引数        : ByVal vKigyoCd            : 企業CD
'*              : ByVal vTenpoCd            : 店舗CD
'*              : ByVal vUserKbn            : 利用者区分
'*              : ByVal vDataTableName      : 結合対象テーブル名
'*              : ByVal vJoinItemNameKigyo  : 結合対象テーブル内の企業CDを保持する項目名
'*              : ByVal vJoinItemNameTenpo  : 結合対象テーブル内の店舗CDを保持する項目名
'*              : ByRef rstrJoinSql         : (OUT)帳票表示設定情報取得用の結合SQL
'*              : ByRef rstrItemKigyoL_CD   : (OUT)表示項目名_企業Lコード
'*              : ByRef rstrItemKigyoL_NM   : (OUT)表示項目名_企業L名称
'*              : ByRef rstrItemKigyoR_Disp : (OUT)表示項目名_企業R
'*              : ByRef rstrItemKigyoR_LB   : (OUT)表示項目名_企業Rラベル
'*              : ByRef rstrItemKigyoR_CD   : (OUT)表示項目名_企業Rコード
'*              : ByRef rstrItemKigyoR_NM   : (OUT)表示項目名_企業R名称
'*              : ByRef rstrItemTenpoNM     : (OUT)表示項目名_店舗名称
'*              : ByVal vFlgConnectDB       : DB接続ﾌﾗｸﾞ(True:接続する、接続しない)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : food/common/vbscript.aspの「cfGetRptDispConf」では
'*              : 企業Rが分割されていなかったため作成
'*              : (rstrItemKigyoR_Dispを分割した以外は、殆どそのままコピー)
'*  更新履歴    : Rev 12.4.24  新規作成 by 吉村
'************************************************************************
Dim xSql
Dim xDataCnt
Dim xDataTbl()
Dim xblnZeeTenpo
Dim xblnZarTenpo
	
	cfGetBatchParamRptDispConf = False
	
On Error Resume Next
	
	'ﾃﾞﾌｫﾙﾄ値をｾｯﾄ
	xblnZeeTenpo = False
	xblnZarTenpo = False
	rstrItemKigyoL_CD  = "WK_企業_L.企業CD"
	rstrItemKigyoL_NM  = "WK_企業_L.企業略称"
	rstrItemTenpoNM    = "WK_店舗.店舗名称"
	If vUserKbn <> "4" Then
		'店舗ﾕｰｻﾞ以外の場合
		Select Case Right(Trim(CStr(SESSION("PROCID"))), 1)
			Case "0"	'通常
				rstrItemKigyoR_LB = "NULL"
				rstrItemKigyoR_CD = "NULL"
				rstrItemKigyoR_NM = "NULL"
			Case "1"	'ｼﾞｰ
				rstrItemKigyoR_LB = "'企業(R)'"
				rstrItemKigyoR_CD = "WK_企業_R.企業CD"
				rstrItemKigyoR_NM = "NULL"
			Case "2"	'ｻﾞｰ
				rstrItemKigyoR_LB = "'企業(E)'"
				rstrItemKigyoR_CD = "WK_企業_R.企業CD"
				rstrItemKigyoR_NM = "NULL"
			Case "3"	'SVR
				rstrItemKigyoR_LB = "NULL"
				rstrItemKigyoR_CD = "NULL"
				rstrItemKigyoR_NM = "NULL"
				rstrItemTenpoNM    = "CASE WHEN " & vDataTableName & "." & vJoinItemNameKigyo & " = " & vKigyoCd & " THEN WK_店舗.店舗名称 ELSE WK_店舗.店舗名称 + '(' + WK_企業_R.企業略称 + ')' END"
			Case Else	'ｼﾞｰ
				
		End Select
	Else
		'店舗ﾕｰｻﾞの場合
		xSql = ""
		xSql = xSql & "SELECT FCｵｰﾅｰ企業CD"
		xSql = xSql & "     , FCｻﾞｰ企業CD"
		xSql = xSql & "  FROM M_店舗"
		xSql = xSql & " WHERE 企業CD = " & vKigyoCd
		xSql = xSql & "   AND 店舗CD = " & vTenpoCd
		xSql = xSql & "   AND 真FC区分 = 1"
		xSql = xSql & "   AND ((FCｵｰﾅｰ企業CD <> 0) OR (FCｻﾞｰ企業CD <> 0))"
		Select Case cfMkArraySearchData(xSql, xDataCnt, xDataTbl, vFlgConnectDB)
			Case SQL_NG
				Exit Function
			Case SQL_DATA_NONE
				rstrItemKigyoR_LB = "NULL"
				rstrItemKigyoR_CD = "NULL"
				rstrItemKigyoR_NM = "NULL"
			Case SQL_SUCCESS
				xblnZeeTenpo = (Trim(CStr(xDataTbl(0, 0))) <> "0")
				xblnZarTenpo = (Not xblnZeeTenpo)
				rstrItemKigyoR_LB = "'企業(R)'"
				rstrItemKigyoR_CD = "WK_企業_R.企業CD"
				rstrItemKigyoR_NM = "NULL"
		End Select
	End If
	
	'SQL作成
	xSql = ""
	xSql = xSql & "SELECT 表示ﾌﾗｸﾞL"
	xSql = xSql & "     , 表示名称区分L"
	xSql = xSql & "     , 表示ﾌﾗｸﾞR"
	xSql = xSql & "     , 表示名称区分R"
	xSql = xSql & "  FROM (SELECT M_帳票表示設定.*"
	xSql = xSql & "          FROM M_帳票表示設定 WITH(NOLOCK)"
	xSql = xSql & "         WHERE EXISTS"
	xSql = xSql & "               (SELECT *"
	xSql = xSql & "                  FROM M_帳票表示設定 WK_TBL WITH(NOLOCK) "
	xSql = xSql & "                 WHERE M_帳票表示設定.企業CD     = WK_TBL.企業CD"
	xSql = xSql & "                   AND (   WK_TBL.店舗CD = " & vTenpoCd
	xSql = xSql & "                        OR WK_TBL.店舗CD = 0"
	xSql = xSql & "                       )"
	xSql = xSql & "                HAVING M_帳票表示設定.店舗CD = MAX(WK_TBL.店舗CD)"
	xSql = xSql & "               )"
	xSql = xSql & "       ) M_帳票表示設定"
	xSql = xSql & " WHERE 企業CD = " & vKigyoCd
	xSql = xSql & "   AND (   店舗CD = 0"
	xSql = xSql & "        OR 店舗CD = " & vTenpoCd
	xSql = xSql & "       )"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xDataCnt, xDataTbl, vFlgConnectDB)
		Case SQL_NG
			Exit Function
		Case SQL_DATA_NONE
			If (rstrItemKigyoR_LB <> "NULL") Then
				rstrItemKigyoR_NM = "WK_企業_R.企業略称"
			End If
		Case SQL_SUCCESS
			If (rstrItemKigyoL_CD <> "NULL") Then
				If (CInt(Trim(xDataTbl(0, 0))) = 0) Then
					rstrItemKigyoL_CD = "NULL"
					rstrItemKigyoL_NM = "NULL"
				Else
					If Trim(xDataTbl(1, 0)) = "0" Then
						rstrItemKigyoL_NM = "WK_企業_L.企業名称"
					End If
				End If
			End If
			If (rstrItemKigyoR_LB <> "NULL") Then
				If (CInt(Trim(xDataTbl(2, 0))) = 0) Then
					rstrItemKigyoR_LB = "NULL"
					rstrItemKigyoR_CD = "NULL"
					rstrItemKigyoR_NM = "NULL"
				Else
					If Trim(xDataTbl(3, 0)) = "0" Then
						rstrItemKigyoR_NM = "WK_企業_R.企業名称"
					Else
						rstrItemKigyoR_NM = "WK_企業_R.企業略称"
					End If
				End If
			End If
	End Select
	
	'左右の企業CDが同じ場合、右の企業名は非表示
	If rstrItemKigyoR_LB <> "NULL" Then
		rstrItemKigyoR_LB = " CASE WHEN WK_企業_L.企業CD = WK_企業_R.企業CD THEN NULL ELSE " & rstrItemKigyoR_LB & " END "
		rstrItemKigyoR_CD = " CASE WHEN WK_企業_L.企業CD = WK_企業_R.企業CD THEN NULL ELSE " & rstrItemKigyoR_CD & " END "
		rstrItemKigyoR_NM = " CASE WHEN WK_企業_L.企業CD = WK_企業_R.企業CD THEN NULL ELSE " & rstrItemKigyoR_NM & " END "
	End If
	
	'結合SQLの作成
	xSql = ""
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_店舗 WK_店舗"
	xSql = xSql & "    ON " & vDataTableName & "." & vJoinItemNameKigyo & " = WK_店舗.企業CD"
	xSql = xSql & "   AND " & vDataTableName & "." & vJoinItemNameTenpo & " = WK_店舗.店舗CD"
	'              左側表示企業情報の取得JOIN
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業 WK_企業_L"
	If vUserKbn <> "4" Then
		'店舗ﾕｰｻﾞ以外の場合
		Select Case Right(Trim(CStr(SESSION("PROCID"))), 1)
			Case "0"	'通常
				xSql = xSql & "    ON WK_店舗.企業CD = WK_企業_L.企業CD"
			Case Else
				xSql = xSql & "    ON WK_企業_L.企業CD = " & vKigyoCd
		End Select
	Else
		'店舗ﾕｰｻﾞの場合
		If xblnZeeTenpo Then
			xSql = xSql & "    ON CASE WHEN WK_店舗.真FC区分 = 0"
			xSql = xSql & "            THEN WK_店舗.企業CD"
			xSql = xSql & "            ELSE WK_店舗.FCｵｰﾅｰ企業CD"
			xSql = xSql & "        END = WK_企業_L.企業CD"
		Else
			xSql = xSql & "    ON WK_店舗.企業CD = WK_企業_L.企業CD"
		End If
	End If
	'              右側表示企業情報の取得JOIN
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業 WK_企業_R"
	If vUserKbn <> "4" Then
		'店舗ﾕｰｻﾞ以外の場合
		xSql = xSql & "    ON WK_店舗.企業CD = WK_企業_R.企業CD"
	Else
		'店舗ﾕｰｻﾞの場合
		If xblnZarTenpo Then
			'ｻﾞｰ店舗の場合
			xSql = xSql & "    ON CASE WHEN WK_店舗.真FC区分 = 0"
			xSql = xSql & "            THEN WK_店舗.企業CD"
			xSql = xSql & "            ELSE WK_店舗.FCｻﾞｰ企業CD"
			xSql = xSql & "        END = WK_企業_R.企業CD"
		Else
			xSql = xSql & "    ON WK_店舗.企業CD = WK_企業_R.企業CD"
		End If
	End If
	
	rstrJoinSql = xSql
	
	cfGetBatchParamRptDispConf = True
	
End Function

Function cfMakeJavaReportCommand(ByVal vClassKeyword, ByVal vOutLogName, ByVal vOutLogFlg, _
                                 ByVal vSessionId, ByVal vCreateDate, ByVal vTemplateId, _
                                 ByVal vFilePath, ByVal vOptionParams())
'************************************************************************
'*  関数名      : Function cfMakeJavaReportCommand
'*  機能概要    : Java帳票出力コマンド文字列を作成して返却する
'*  引数        : ByVal vClassKeyword:処理プログラム特定キー
'*              : ByVal vOutLogName  :イベントログファイル名
'*              : ByVal vOutLogFlg   :イベントログ出力フラグ
'*              : ByVal vSessionId   :SESSIONID
'*              : ByVal vCreateDate  :作成日時
'*              : ByVal vTemplateId  :出力テンプレートID
'*              : ByVal vFilePath    :ファイルパス
'*              : ByVal vOptionParams:オプションパラメータ(KEY=VALUE形式)
'*  戻り値      : Java帳票出力コマンド文字列
'*  備考        :
'*  更新履歴    : Rev 11.11.25  新規作成 by 吉村
'************************************************************************
Dim xExe
Dim xTemp
	xExe = ""
	xExe = xExe & SERVER_EXEPATH & SERVER_EXEPATH_FDB & "BatchFdb\batchReportMain.bat"
	xExe = xExe & " """ & vClassKeyword & """"
	xExe = xExe & " """ & vOutLogName & """"
	xExe = xExe & " """ & vOutLogFlg & """"
	xExe = xExe & " """ & vSessionId & """"
	xExe = xExe & " """ & Left(vCreateDate, 10) & "-" & Right(vCreateDate, 8) & """"
	xExe = xExe & " """ & Session("LogonID") & """"
	xExe = xExe & " """ & Session("PROCID") & """"
	xExe = xExe & " """ & vTemplateId & """"
	xExe = xExe & " """ & vFilePath & """"
	If Not(IsNull(vOptionParams)) Then
		If Not(IsEmpty(vOptionParams)) Then
			For Each xTemp In vOptionParams
				xExe = xExe & " """ & xTemp & """"
			Next
		End If
	End If
	cfMakeJavaReportCommand = xExe
End Function
%>
