<%
'************************************************************************
'*	ファイル名		: kensaku_sql.asp
'*	版数			: 001
'*	機能概要		: 検索画面のDBアクセス処理
'*	備考			:
'*	更新履歴		: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************
%>

<%
Function afGetShiiresakiList(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetShiiresakiList
'*	版数			: 001
'*	機能概要		: 仕入先リスト取得処理
'*	引数			: ByRef rListTbl：仕入先リストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************
	
	afGetShiiresakiList = False
	
	If agblnDummyMode Then
		'ダミーデータ
		Erase rListTbl
		Redim Preserve rListTbl(2,0)
		rListTbl(0,0) = 10000000
		rListTbl(1,0) = "仕入先Ａ"
		Redim Preserve rListTbl(2,1)
		rListTbl(0,1) = 10000001
		rListTbl(1,1) = "仕入先Ｂ"
		Redim Preserve rListTbl(2,2)
		rListTbl(0,2) = 10000002
		rListTbl(1,2) = "仕入先Ｃ"
		rListCnt = 3
		afGetShiiresakiList = True
		Exit Function
	End If
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & "  M_企業仕入先.仕入先CD"
	xStr = xStr & ", M_企業仕入先.仕入先略称"
	xStr = xStr & " FROM"
	xStr = xStr & "  M_企業仕入先"
	xStr = xStr & " INNER JOIN M_取引設定"
	xStr = xStr & "    ON M_取引設定.企業CD = M_企業仕入先.企業CD"
	xStr = xStr & "   AND M_取引設定.仕入先CD = M_企業仕入先.仕入先CD"
	xStr = xStr & "   AND M_取引設定.卸在庫管理使用区分 = 1"
	xStr = xStr & " WHERE"
	xStr = xStr & "  M_企業仕入先.企業CD = " & Session("WK_ComCD")
	xStr = xStr & " ORDER BY"
	xStr = xStr & "  M_企業仕入先.仕入先CD"
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, false)
	Case SQL_DATA_NONE
		agintError = P_CON_ERR_SHIIRESAKI_NONE
		agstrErrorDetail = xStr
		Exit Function
	Case SQL_NG
		agintError = P_CON_ERR_DATABASE_ERROR
		agstrErrorDetail = "afGetShiiresakiList(kensaku_sql.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, agstrErrorDetail, "Error","gmfh90")
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetShiiresakiList = True
	
End Function
%>

<%
Function afGetKigyoList(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetKigyoList
'*	版数			: 001
'*	機能概要		: 企業リスト取得処理
'*	引数			: ByRef rListTbl：企業リストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************
	
	afGetKigyoList = False
	
	If agblnDummyMode Then
		'ダミーデータ
		Erase rListTbl
		Redim Preserve rListTbl(2,0)
		rListTbl(0,0) = 10000000
		rListTbl(1,0) = "企業Ａ"
		Redim Preserve rListTbl(2,1)
		rListTbl(0,1) = 20000000
		rListTbl(1,1) = "企業Ｂ"
		Redim Preserve rListTbl(2,2)
		rListTbl(0,2) = 30000000
		rListTbl(1,2) = "企業Ｃ"
		rListCnt = 3
		afGetKigyoList = True
		Exit Function
	End If
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & "  M_企業.企業CD"
	xStr = xStr & ", M_企業.企業略称"
	xStr = xStr & " FROM"
	xStr = xStr & "  M_企業"
	xStr = xStr & " INNER JOIN M_企業仕入先"
	xStr = xStr & "    ON M_企業仕入先.企業CD = M_企業.企業CD"
	xStr = xStr & " INNER JOIN M_取引設定"
	xStr = xStr & "    ON M_取引設定.企業CD = M_企業.企業CD"
	xStr = xStr & "   AND M_取引設定.仕入先CD = M_企業仕入先.仕入先CD"
	xStr = xStr & "   AND M_取引設定.卸在庫管理使用区分 = 1"
	xStr = xStr & " WHERE M_企業仕入先.仕入先CD = " & Session("WK_ComCD")
	xStr = xStr & " ORDER BY"
	xStr = xStr & "  M_企業.企業CD"
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, false)
	Case SQL_DATA_NONE
		agintError = P_CON_ERR_KIGYO_NONE
		agstrErrorDetail = xStr
		Exit Function
	Case SQL_NG
		agintError = P_CON_ERR_DATABASE_ERROR
		agstrErrorDetail = "afGetKigyoList(kensaku_sql.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, agstrErrorDetail, "Error","gmfh90")
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetKigyoList = True
	
End Function
%>

<%
Function afGetDaibunruiList(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetDaibunruiList
'*	版数			: 001
'*	機能概要		: 大分類リスト取得処理
'*	引数			: ByRef rListTbl：大分類リストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************
	
	afGetDaibunruiList = False
	
	If agblnDummyMode Then
		'ダミーデータ
		Erase rListTbl
		If afIsKigyoLogin() Then
			Redim Preserve rListTbl(2,0)
			rListTbl(0,0) = 10000000
			rListTbl(1,0) = "大分類Ａ"
			Redim Preserve rListTbl(2,1)
			rListTbl(0,1) = 10000001
			rListTbl(1,1) = "大分類Ｂ"
			Redim Preserve rListTbl(2,2)
			rListTbl(0,2) = 10000002
			rListTbl(1,2) = "大分類Ｃ"
			rListCnt = 3
		Else
			Redim Preserve rListTbl(3,0)
			rListTbl(0,0) = 10000000
			rListTbl(1,0) = 10000000
			rListTbl(2,0) = "大分類Ａ"
			Redim Preserve rListTbl(3,1)
			rListTbl(0,1) = 10000000
			rListTbl(1,1) = 10000001
			rListTbl(2,1) = "大分類Ｂ"
			Redim Preserve rListTbl(3,2)
			rListTbl(0,2) = 20000000
			rListTbl(1,2) = 20000000
			rListTbl(2,2) = "大分類Ｃ"
			Redim Preserve rListTbl(3,3)
			rListTbl(0,3) = 30000000
			rListTbl(1,3) = 10000001
			rListTbl(2,3) = "大分類Ｂ"
			rListCnt = 4
		End If
		afGetDaibunruiList = True
		Exit Function
	End If
	
	'SQL文
	If afIsKigyoLogin() Then
		xStr = "SELECT"
		xStr = xStr & "  M_大分類.大分類CD"
		xStr = xStr & ", M_大分類.大分類名称"
		xStr = xStr & " FROM"
		xStr = xStr & "  M_大分類"
		xStr = xStr & " WHERE"
		xStr = xStr & "  M_大分類.企業CD = " & Session("WK_ComCD")
		xStr = xStr & " ORDER BY"
		xStr = xStr & "  大分類CD"
	Else
		xStr = "SELECT"
		xStr = xStr & "  M_大分類.企業CD"
		xStr = xStr & ", M_大分類.大分類CD"
		xStr = xStr & ", M_大分類.大分類名称"
		xStr = xStr & " FROM"
		xStr = xStr & "  M_大分類"
		xStr = xStr & " WHERE"
		xStr = xStr & "  EXISTS"
		xStr = xStr & "  (SELECT M_企業選択.企業CD"
		xStr = xStr & "   FROM M_企業選択"
		xStr = xStr & "   WHERE M_企業選択.企業CD = M_大分類.企業CD"
		xStr = xStr & "   AND M_企業選択.仕入先CD = " & Session("WK_ComCD")
		xStr = xStr & "  )"
		xStr = xStr & " ORDER BY"
		xStr = xStr & "  M_大分類.企業CD"
		xStr = xStr & " ,M_大分類.大分類CD"
	End If
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, false)
	Case SQL_DATA_NONE
		agintError = P_CON_ERR_DAIBUNRUI_NONE
		agstrErrorDetail = xStr
		Exit Function
	Case SQL_NG
		agintError = P_CON_ERR_DATABASE_ERROR
		agstrErrorDetail = "afGetDaibunruiList(kensaku_sql.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, agstrErrorDetail, "Error","gmfh90")
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetDaibunruiList = True
	
End Function
%>

<%
Function afGetLastUpdateDate(ByRef rDate)
'************************************************************************
'*	関数名			: Function afGetLastUpdateDate
'*	版数			: 001
'*	機能概要		: 最終更新日付取得処理
'*	引数			: ByRef rDate：最終更新日付(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************
	
	afGetLastUpdateDate = False
	
	If agblnDummyMode Then
		'ダミーデータ
		rDate = cfSetDatetime()
		afGetLastUpdateDate = True
		Exit Function
	End If
	
	'SQL文
	If afIsKigyoLogin() Then
		xStr = "SELECT"
		xStr = xStr & "  MAX(M_食材在庫情報_卸.更新日付)"
		xStr = xStr & " FROM"
		xStr = xStr & "  M_食材在庫情報_卸"
		xStr = xStr & " WHERE"
		xStr = xStr & "  M_食材在庫情報_卸.企業CD = " & Session("WK_ComCD")
	Else
		xStr = "SELECT"
		xStr = xStr & "  MAX(M_食材在庫情報_卸.更新日付)"
		xStr = xStr & " FROM"
		xStr = xStr & "  M_食材在庫情報_卸"
		xStr = xStr & " INNER JOIN"
		xStr = xStr & "  M_企業仕入先"
		xStr = xStr & " ON"
		xStr = xStr & "  M_企業仕入先.企業CD = M_食材在庫情報_卸.企業CD"
		xStr = xStr & " WHERE"
		xStr = xStr & "  M_企業仕入先.仕入先CD = " & Session("WK_ComCD")
	End If
	
	Select Case cfGetSearchData(xStr, rDate, false)
	Case SQL_NG
		agintError = P_CON_ERR_DATABASE_ERROR
		agstrErrorDetail = "afGetLastUpdateDate(kensaku_sql.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, agstrErrorDetail, "Error","gmfh90")
		Exit Function
	Case SQL_DATA_NONE
		'システム日付取得
		rDate = cfSetDatetime()
	Case Else
		'SQL_SUCCESS
		If IsNull(apstrUpdateDate) Then
			rDate = cfSetDatetime()
		End If
		If agblnDegugMode Then Response.Write "<!--rDate=" & rDate & "-->"
	End Select
	
	afGetLastUpdateDate = True
	
End Function
%>
