<!-- Rev 12.9.4 meisai.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	'企業毎設定値
	Dim apintMeisai_KessanDay		'決算日
	Dim apstrMeisai_GatsudoFlag		'月度フラグ
	Dim apstrMeisai_KitenDay		'基点日
	Dim apstrMeisai_DefYear			'初期表示年度
	Dim apstrMeisai_DefMonth		'初期表示年月度
	Dim apstrMeisai_DefDay			'初期表示年月日
	Dim apstrMeisai_NendoStartMonth	'年度開始月度
	Dim apintMeisai_BunsekiKingaku	'分析金額
	Dim apintMeisai_JikanHyojiHouhou '時間表示方法
	Dim apstrNendoStartDay			'年度開始日
%>


<%
Function afGetKigyoSetting()
'************************************************************************
'*  関数名　　	: Function afGetKigyoSetting() 
'*  機能概要　	: 企業毎の設定値を取得
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		:
'*				: Rev 12.9.4 新規作成　by 高木
'*              : Rev 15.8.10  No15-035 店舗ごとに部署作成・時間表記対応 by 藤本
'************************************************************************
	Dim xSql
	Dim xintTempCnt
	Dim xarrTempTbl()
	Dim xstrKessanM		'決算月
	Dim xstrKessanD		'決算日
	Dim xintNendoFlg	'年度ﾌﾗｸﾞ
	Dim xintGetudoFlg	'月度ﾌﾗｸﾞ
	Dim xintGetsudo
    Dim xTemp
	
	afGetKigyoSetting = False
	
	'--------------------------------------------
	' 初期表示年月日を取得
	'--------------------------------------------
	'決算月・決算日を抽出
	xSql = ""
	xSql = xSql & "SELECT M_企業.決算月"
	xSql = xSql & "     , M_企業.決算日"
	xSql = xSql & "     , M_企業.年度ﾌﾗｸﾞ"
	xSql = xSql & "     , M_企業.月度ﾌﾗｸﾞ"
	xSql = xSql & "  FROM M_企業"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正"
	xSql = xSql & "    ON M_企業.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE M_企業.企業CD = " & Trim(CStr(Session("wk_ComCd")))
	Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetKigyoSetting(meisai_Control.asp):" & "【SQL】" & xSql, "Error", "taf000")
			apintPortal_ErrorCd = 99
			Exit Function
		Case SQL_DATA_NONE
			apintPortal_ErrorCd = 1
			Exit Function
	End Select
	'取得企業情報をセット
	xstrKessanD   = Right("00" & xarrTempTbl(1,0),2)	'決算日
	xstrKessanM   = Right("00" & xarrTempTbl(0,0),2)	'決算月
	xintNendoFlg  = CInt(xarrTempTbl(2,0))				'年度ﾌﾗｸﾞ
	xintGetudoFlg = CInt(xarrTempTbl(3,0))				'月度ﾌﾗｸﾞ
	
	'基点日の算出
	Call csGetGetudo(cfSetDatetime(), xstrKessanD ,xintGetudoFlg, xintGetsudo)
	Call csGetGetudoDate(xintGetsudo, xstrKessanD, xintGetudoFlg, apstrMeisai_KitenDay, xTemp)
	
	'初期表示年月日を算出(ドリルダウン時は引継値を利用)
	apstrMeisai_DefDay = Format(cfSetDatetime(), "yyyy/mm/dd")
	If apstrPortal_BackFlag = "1" Then
		If apstrPortal_BackArray(0) <> "" Then
			apstrMeisai_DefDay = apstrPortal_BackArray(0)
		End If
	End If
	'初期表示月度を算出
	Call csGetGetudo(apstrMeisai_DefDay, xstrKessanD, xintGetudoFlg, apstrMeisai_DefMonth)
	'初期表示年度を算出
	apstrMeisai_DefYear = cfGetTaisyoNendo(apstrMeisai_DefMonth, xstrKessanM, xstrKessanD, xintNendoFlg, xintGetudoFlg)
	
	'年度開始日を取得
	Dim xstrNendoStartDay
	Call csChangeNendo(apstrMeisai_DefYear, xstrKessanM, xstrKessanD, xintNendoFlg, xintGetudoFlg, xstrNendoStartDay, xTemp)
	Call csGetGetudo(xstrNendoStartDay, xstrKessanD, xintGetudoFlg, apstrMeisai_NendoStartMonth)
	
	'共通変数に格納
	apintMeisai_KessanDay   = xstrKessanD
	apstrMeisai_GatsudoFlag = xintGetudoFlg
	apstrNendoStartDay		= xstrNendoStartDay
	
	
	'--------------------------------------------
	' 分析金額区分を取得
	'--------------------------------------------
	apintMeisai_BunsekiKingaku = 1	'初期値⇒総売上(税抜)
	xSql = ""
	xSql = xSql & "SELECT 分析金額"
	xSql = xSql & "  FROM M_売上基本"
	xSql = xSql & " WHERE 企業CD = " & Trim(CStr(Session("wk_ComCd")))
	Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetKigyoSetting(meisai_Control.asp):" & "【SQL】" & xSql, "Error", apstrPortal_SessionID)
			apintPortal_ErrorCd = 99
			Exit Function
		Case SQL_SUCCESS
			apintMeisai_BunsekiKingaku = CInt(xarrTempTbl(0, 0))
	End Select

	'--------------------------------------------
	' M_勤怠基本より、時間表示方法を取得
	'--------------------------------------------
	apintMeisai_JikanHyojiHouhou = 1	'初期値⇒１(10進表示(99.99))
	xSql = ""
	xSql = xSql & "SELECT 時間表示方法"
	xSql = xSql & "  FROM M_勤怠基本"
	xSql = xSql & " WHERE 企業CD = " & Trim(CStr(Session("wk_ComCd")))
	Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetKigyoSetting(meisai_Control.asp):" & "【SQL】" & xSql, "Error", apstrPortal_SessionID)
			apintPortal_ErrorCd = 99
			Exit Function
		Case SQL_DATA_NONE
            'マスタなしの場合は、初期値のまま
		Case SQL_SUCCESS
			apintMeisai_JikanHyojiHouhou = CInt(xarrTempTbl(0, 0))
	End Select
	
	'正常終了
	afGetKigyoSetting = True
	
End Function
%>

