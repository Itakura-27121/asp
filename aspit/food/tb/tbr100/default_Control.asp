<!-- default_Control.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: default_Control.asp
'*	機能概要		: 共通的なDBアクセス処理asp
'*	備考			: どのプログラムでも使いそうなSELECT処理のみ切り出し
'*					: DBアクセス以外も少し含む
'*					: ※このaspの関数はセッション変数を使用しない。
'*					: ※グローバル変数はdefault_Default.aspで使えるもののみ。
'*  更新履歴		: default.aspに準じる
'*	                : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'************************************************************************


Function afGetKigyoName(ByVal vstrKigyoCd, ByRef rValue)
'************************************************************************
'*	関数名			: Function afGetKigyoName
'*	機能概要		: 企業名称の取得処理
'*	引数			: ByVal vstrKigyoCd  :企業CD(IN)
'*					: ByRef rValue       :企業名称(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: default.aspに準じる
'************************************************************************
	
	afGetKigyoName = False
	
	If vstrKigyoCd = "0" Then
		rValue = ""
		afGetKigyoName = True
		Exit Function
	End If
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " 企業名称"
	xStr = xStr & " FROM M_企業"
	xStr = xStr & " WHERE 企業CD = " & vstrKigyoCd
	Call asOutputDebugModeSqlLogTxt("afGetKigyoName(default_Control.asp)", xStr)
	
	Select Case cfGetSearchData(xStr, rValue, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetKigyoName(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		rValue = ""
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetKigyoName = True
	
End Function


Function afGetKigyoAbbr(ByVal vstrKigyoCd, ByRef rValue)
'************************************************************************
'*	関数名			: Function afGetKigyoAbbr
'*	機能概要		: 企業略称の取得処理
'*	引数			: ByVal vstrKigyoCd  :企業CD(IN)
'*					: ByRef rValue       :企業名称(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: default.aspに準じる
'************************************************************************
	
	afGetKigyoAbbr = False
	
	If vstrKigyoCd = "0" Then
		rValue = ""
		afGetKigyoAbbr = True
		Exit Function
	End If
	
	If vstrKigyoCd = apstrLogonKigyoCd Then
		rValue = "(自企業)"
		afGetKigyoAbbr = True
		Exit Function
	End If
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " CAST(企業CD AS VARCHAR) + ' ' + 企業略称"
	xStr = xStr & " FROM M_企業"
	xStr = xStr & " WHERE 企業CD = " & vstrKigyoCd
	Call asOutputDebugModeSqlLogTxt("afGetKigyoAbbr(default_Control.asp)", xStr)
	
	Select Case cfGetSearchData(xStr, rValue, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetKigyoAbbr(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		rValue = ""
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetKigyoAbbr = True
	
End Function

Function afGetTenpoName(ByVal vstrTenpoIndex, ByVal vstrHeitenKitenDay, ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetTenpoName
'*	機能概要		: 店舗名リストの取得処理
'*	引数			: ByVal vstrTenpoIndex    :店舗INDEX(IN)
'*					: ByVal vstrHeitenKitenDay:閉店起点日(yyyy/MM/dd)(IN)
'*					: ByRef rListTbl：リストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: default.aspに準じる
'************************************************************************
	
	afGetTenpoName = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " TMP_店舗.表示順"
	xStr = xStr & ",M_店舗.店舗名称"
	xStr = xStr & " FROM ("
	xStr = xStr & cfGetTenpoSelectSqlSubQuery(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId)
	xStr = xStr & ") AS TMP_店舗"
	xStr = xStr & " LEFT JOIN M_店舗"
	xStr = xStr & "  ON M_店舗.企業CD=TMP_店舗.企業CD"
	xStr = xStr & " AND M_店舗.店舗CD=TMP_店舗.店舗CD"
	If (apintFcMode = 0 And (apstrLogonComType = CON_TENPO)) Then
		xStr = xStr & " WHERE TMP_店舗.店舗CD = " & apstrLogonTenpoCd
	Else
		If vstrTenpoIndex = "0" Then
			xStr = xStr & " WHERE TMP_店舗.表示切替日 >= '" & vstrHeitenKitenDay & "'"
		Else
			xStr = xStr & " WHERE TMP_店舗.表示順 IN (" & vstrTenpoIndex & ")"
		End IF
	End If
	xStr = xStr & " ORDER BY"
	xStr = xStr & " TMP_店舗.表示順"
	Call asOutputDebugModeSqlLogTxt("afGetTenpoName(default_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
	Case SQL_NG,SQL_DATA_NONE
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetTenpoName(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetTenpoName = True
	
End Function


Sub asCheckNoSelect(ByRef rstrList)
'************************************************************************
'*	関数名			: Sub asCheckNoSelect
'*	機能概要		: カンマ区切りリスト文字列が"0"を含む時、"0"にする。
'*	引数			: ByRef rstrList :カンマ区切りリスト文字列(INOUT)
'*	備考			:
'*  更新履歴		: default.aspに準じる
'************************************************************************
Dim xTmpArr
Dim xTmp
	xTmpArr = Split(rstrList, ",")
	For Each xTmp In xTmpArr
		If Trim(xTmp) = "0" Then
			rstrList = "0"
			Exit For
		End If
	Next
End Sub

Function afFormatListToString(ByVal vListTbl(), ByVal vstrSeparator, ByVal vintMaxCount)
'************************************************************************
'*	関数名			: Function asFormatListToString
'*	機能概要		: リストのフォーマット処理
'*	引数			: ByVal vListTbl      :リストデータ(IN)
'*					: ByVal vstrSeparator :セパレータ文字列(IN)
'*					: ByVal vintMaxCount  :最大数（0は無制限）(IN)
'*	戻り値			: フォーマット済文字列
'*	備考			:
'*  更新履歴		: default.aspに準じる
'************************************************************************
Dim xResult
Dim xCnt
Dim xExtCnt
Dim xTmp
	xResult = ""
	xCnt = 0
	xExtCnt = 0
	For Each xTmp In vListTbl
		If Not(IsNull(xTmp)) And xTmp <> "" Then
			If vintMaxCount = 0 Or xCnt < vintMaxCount Then
				xResult = xResult & vstrSeparator & xTmp
				xCnt = xCnt + 1
			Else
				xExtCnt = xExtCnt + 1
			End If
		End If
	Next
	If xExtCnt > 0 Then
		xResult = xResult & vstrSeparator & "その他" & xExtCnt & "項目"
	End If
	If xResult = "" Then
		afFormatListToString = ""
	Else
		afFormatListToString = Mid(xResult, Len(vstrSeparator)+1)
	End If
End Function

Function afFormatNengappiName(ByVal vstrYear, ByVal vstrMonth, ByVal vstrDay)
'************************************************************************
'*	関数名			: Function afFormatNengappiName
'*	機能概要		: 年月日の曜日取得とフォーマット処理
'*	引数			: ByVal vstrYear     :年(IN)
'*					: ByVal vstrMonth    :月(IN)
'*					: ByVal vstrDay      :日(IN)
'*	戻り値			: フォーマット済年月日
'*	備考			:
'*  更新履歴		: default.aspに準じる
'*	                : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'************************************************************************
On Error Resume Next
	
	afFormatNengappiName = vstrYear & "年" & vstrMonth & "月" & vstrDay & "日"
	afFormatNengappiName = afFormatNengappiName & "(" & WeekDayName(Weekday(DateSerial(CLng(vstrYear), CLng(vstrMonth), CLng(vstrDay))), True) & ")"
	
End Function
%>
