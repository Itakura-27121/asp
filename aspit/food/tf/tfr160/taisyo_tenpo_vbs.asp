<!-- Rev 12.12.10 taisyo_tenpo_vbs.asp -->
<%
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ﾌｧｲﾙ名		: taisyo_tenpo_vbs.asp
'*  機能概要	: 対象店舗抽出処理
'*  備考		:
'*  更新履歴　　: Rev 12.12.10 新規作成　by 井上
'************************************************************************

Function afTaisyoTenpoMain()
'************************************************************************
'*	関数名			: Function afTaisyoTenpoMain
'*	機能概要		: 対象店舗抽出メイン処理
'*	引数			: 
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.12.10  新規作成 by 井上
'************************************************************************

	afTaisyoTenpoMain = False

	'対象店舗CDを取得
	If afGetTenpoCd() = False Then
		Exit Function
	End If

	'----------------------------------------------
	'　処理対象企業、店舗の設定
	'----------------------------------------------
	If Not afSetOutputKigyoTenpo() Then
		Exit Function
	End If

	afTaisyoTenpoMain = True

End Function

Function afGetTenpoCd()
'************************************************************************
'*  関数名　　　: Function afGetTenpoCd()
'*  機能概要　　: 店舗CDを取得
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.10 新規作成 by 井上
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
Dim xTenpoIdx
Dim xIdx
Dim xKigyoCd

	afGetTenpoCd = False

	If apblnFlgTenpoNoSelect = True Then
	'「選択なし」を選択している場合
		If Not cfGetTenpoCSV(aplngLogonKigyoCd, apstrLogonUserId, "", apintFcMode, apstrSelTenpoCd, True, True, "", False) Then
			Call csOutputLogTxt(err.number, "afGetTenpoCd(taisyo_tenpo_vbs.asp):" & err.Description, "Error", SESSION("PROCID"))
			apintErrCd = 99
			Exit Function
		End If
	Else
	'「選択なし」を選択していない場合	
		xKigyoCd  = aplngSelKigyoCd
		If Cstr(Session("PROCID")) = P_CON_SVR Then
			'SVRの時は企業CD=0で店舗CDを取得
			xKigyoCd = 0
		End If
	
		xSql = ""
		xSql = xSql & "SELECT 企業CD"
		xSql = xSql & "      ,店舗CD"
		xSql = xSql & "  FROM (" & cfGetSelectedTenpoSubQuery(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, "", xKigyoCd, apstrSelTenpoIdx)
		xSql = xSql & "       ) WK_選択店舗"
		'店舗CDﾃﾞｰﾀ取得
		Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
			Case SQL_NG
			'ｴﾗｰ
				Call csOutputLogTxt(err.number, "afGetTenpoCd(taisyo_tenpo_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
				apintErrCd = 99
				Exit Function
			Case SQL_DATA_NONE
				apintErrCd = 99
				Exit Function
			Case SQL_SUCCESS
		End Select

		For xIdx = 0 To Ubound(xData,2)
			If Cstr(apintFcMode) = 0 Then
			'【本部・店舗】
				'店舗CDのみ
				If xIdx = 0 Then
					apstrSelTenpoCd = "'" & xData(1,xIdx) & "'"
				Else
					apstrSelTenpoCd = apstrSelTenpoCd & ",'" & xData(1,xIdx) & "'"
				End If
			Else
			'【ｼﾞｰ・ｻﾞｰ・SVR】
				'企業CD + 店舗CD
				If xIdx = 0 Then
					apstrSelTenpoCd =  "'" & cfZeroFmt(Clng(xData(0,xIdx)),8) & cfZeroFmt(Clng(xData(1,xIdx)),4) & "'"
				Else
					apstrSelTenpoCd = apstrSelTenpoCd & ",'" & cfZeroFmt(Clng(xData(0,xIdx)),8) & cfZeroFmt(Clng(xData(1,xIdx)),4) & "'"
				End If
			End If
		Next

	End If

	afGetTenpoCd = True

End Function

Function afSetOutputKigyoTenpo()
'************************************************************************
'*  関数名　　　: Function afSetOutputKigyoTenpo()
'*  機能概要　　: 出力対象企業/店舗の設定
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.10 新規作成 by 井上
'************************************************************************
Dim xSql
Dim xIdx
Dim xJdx
Dim xintTempCnt
Dim xarrTempTbl()
	
On Error Resume Next
	
	afSetOutputKigyoTenpo = False
	
	'表示対象企業・店舗取得
	xSql = ""
	xSql = xSql & "SELECT M_店舗.企業CD"
	xSql = xSql & "     , M_店舗.店舗CD"
	xSql = xSql & "  FROM M_店舗 WITH(NOLOCK)"
	xSql = xSql & " WHERE 1 = 1"
	Select Case Cstr(Session("PROCID"))
		Case P_CON_HONBU
			'★通常機能
			xSql = xSql & "  AND M_店舗.企業CD = " & aplngLogonKigyoCd
			xSql = xSql & "  AND M_店舗.店舗CD IN (" & apstrSelTenpoCd & ")"
		Case P_CON_SEE,P_CON_SOR
			'★ｼﾞｰ/ｻﾞｰ機能
			If aplngSelKigyoCd <> "0" Then
				'企業選択が有る場合
				xSql = xSql & "  AND M_店舗.企業CD = " & aplngSelKigyoCd
			End If
			xSql = xSql & " AND Convert(Numeric,  Right('0000000' + Convert(Varchar, M_店舗.企業CD) ,8)"
			xSql = xSql & "                       + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) ) IN (" & apstrSelTenpoCd & ")"
		Case P_CON_SVR
			'★SVR機能
			xSql = xSql & " AND Convert(Numeric,  Right('0000000' + Convert(Varchar, M_店舗.企業CD) ,8)"
			xSql = xSql & "                       + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) ) IN (" & apstrSelTenpoCd & ")"
	End Select
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       M_店舗.企業CD"
	xSql = xSql & "      ,M_店舗.店舗CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempTbl, False)	
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afSetOutputKigyoTenpo(taisyo_tenpo_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = 99
			Exit Function
	End Select
		
	'取得データを企業別に分類しながら配列にセット
	apintKigyoCdLoopCnt = 0
	For xIdx = 0 To (xintTempCnt - 1)
		If xIdx = 0 Then
			'初回時、データセット
			Redim aparrKigyoLoopDataTbl(0)
			Redim aparrTenpoCSVLoopDataTbl(0)
			apintKigyoCdLoopCnt = 1
			aparrKigyoLoopDataTbl(0)    = clng(cfNullToZero(xarrTempTbl(0, 0)))
			aparrTenpoCSVLoopDataTbl(0) = cint(cfNullToZero(xarrTempTbl(1, 0)))
		Else
			'２回目以降、企業ブレイクを監視
			If clng(cfNullToZero(xarrTempTbl(0, xIdx - 1))) <> clng(cfNullToZero(xarrTempTbl(0, xIdx))) Then
				'企業ブレイク時、新たな配列を確保
				Redim Preserve aparrKigyoLoopDataTbl(apintKigyoCdLoopCnt)
				Redim Preserve aparrTenpoCSVLoopDataTbl(apintKigyoCdLoopCnt)
				aparrKigyoLoopDataTbl(apintKigyoCdLoopCnt)    = clng(cfNullToZero(xarrTempTbl(0, xIdx)))
				aparrTenpoCSVLoopDataTbl(apintKigyoCdLoopCnt) = clng(cfNullToZero(xarrTempTbl(1, xIdx)))
				apintKigyoCdLoopCnt = apintKigyoCdLoopCnt + 1
			Else
				'同一企業の場合、店舗CDを追加
				aparrTenpoCSVLoopDataTbl(apintKigyoCdLoopCnt - 1) = aparrTenpoCSVLoopDataTbl(apintKigyoCdLoopCnt - 1) & "," & clng(cfNullToZero(xarrTempTbl(1, xIdx)))
			End If
		End If
	Next
	
	afSetOutputKigyoTenpo = True

End Function

Function afGetKoguchiMData()
'************************************************************************
'*  関数名　　　: Function afGetKoguchiMData()
'*  機能概要　　: 小口現金基本マスタデータ取得
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.10 新規作成 by 井上
'************************************************************************
Dim xSql		'SQL文字列
Dim xintKensu	'件数
Dim xstrData()	'決算ﾃﾞｰﾀ
	
	afGetKoguchiMData = False
	
	'小口現金基本マスタデータを抽出
	xSql = ""
	xSql = xSql & "SELECT 締日"
	xSql = xSql & "     , 月度ﾌﾗｸﾞ"
	xSql = xSql & "  FROM M_小口現金基本 WITH(NOLOCK)"
	xSql = xSql & " WHERE 企業CD = " & apstrLoopKigyoCd
	Select Case cfMkArraySearchData(xSql,xintKensu,xstrData,False)
		Case SQL_NG
			'ｴﾗｰ
			Call csOutputLogTxt(err.number,"afGetKoguchiMData(taisyo_tenpo_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
			'検索ﾃﾞｰﾀ無し
			afGetKoguchiMData = True
			Exit Function
	End Select
	
	'取得データを変数に格納
	apintLoopShime       = cint(cfNullToZero(xstrData(0,0)))
	apintLoopGatsudoFlag = cint(cfNullToZero(xstrData(1,0)))

	'正常終了
	apblnFlgKoguchiKigyo = True
	apblnFlgKoguchi = True
	afGetKoguchiMData = True
	
End Function

Sub asGetHiduke()
'************************************************************************
'*  関数名　　　: Sub asGetHiduke()
'*  機能概要　　: 対象期間セット
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.10 新規作成 by 井上
'************************************************************************
Dim xstrHikaku		'対象月(YYYY/MM)
Dim xstrDateF
Dim xstrDateT
	
	xstrHikaku = Right("0000" & apintYear,4) & "/" & Right("00" & apintMonth,2)
	Call csGetGetudoDate(xstrHikaku,apintLoopShime,apintLoopGatsudoFlag,xstrDateF,xstrDateT)
		
	'対象日FROM
	apstrStartDay = Left(xstrDateF,4) & "/" & Mid(xstrDateF,6,2) & "/" & Right("00" & xstrDateF,2)
	'対象日TO
	apstrEndDay   = Left(xstrDateT,4) & "/" & Mid(xstrDateT,6,2) & "/" & Right("00" & xstrDateT,2)

End Sub

Function afGetTaisyoTenpo()
'************************************************************************
'*  関数名　　　: Function afGetTaisyoTenpo()
'*  機能概要　　: 対象店舗を取得
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.10 新規作成 by 井上
'************************************************************************
Dim xSql
Dim xstrJoinSql
Dim xstrItemKigyoCD_L
Dim xstrItemKigyoNM_L
Dim xstrItemKigyoDisp_R
Dim xstrItemTenpoNM

	afGetTaisyoTenpo = False

On Error Resume Next
	
	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(aplngLogonKigyoCd, apstrTenpoCd, apstrKigyoKbn, "WK_TBL", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'ｴﾗｰ
		apintErrCd = 99
		Call csOutputLogTxt(err.number, "afGetTaisyoTenpo(taisyo_tenpo_vbs.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error",SESSION("PROCID"))
		Exit Function
	End If
	
	'----------------------------------------------
	'　対象店舗を取得
	'----------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT WK_TBL.企業CD"
	xSql = xSql & "     , WK_TBL.店舗CD"
	xSql = xSql & "     , " & xstrItemTenpoNM     & " AS 店舗名称"
	xSql = xSql & "     , " & xstrItemKigyoCD_L   & " AS 企業CDL"
	xSql = xSql & "     , " & xstrItemKigyoNM_L   & " AS 企業名称L"
	xSql = xSql & "     , " & xstrItemKigyoDisp_R & " AS 企業名称R"
	xSql = xSql & " FROM ("
	xSql = xSql & "       SELECT 企業CD,店舗CD"
	xSql = xSql & "         FROM M_店舗 WITH(NOLOCK)"
	xSql = xSql & "        WHERE 企業CD = " & apstrLoopKigyoCd
	xSql = xSql & "          AND 店舗CD IN (" & apstrLoopTenpoCdCSV & ")"
	xSql = xSql & "      ) WK_TBL"
	xSql = xSql & xstrJoinSql
	
	'SQL実行
	Select Case cfMkArraySearchData(xSql, aplngJskTenpoCnt, aparrJskTenpoTbl, False)
		Case SQL_NG
		'ｴﾗｰ
		    apintErrCd = 99
			Call csOutputLogTxt(err.number, "afGetTaisyoTenpo(taisyo_tenpo_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
		'実績データ無し
			afGetTaisyoTenpo = True
			Exit Function
	End Select

	afGetTaisyoTenpo = True

End Function
%>
