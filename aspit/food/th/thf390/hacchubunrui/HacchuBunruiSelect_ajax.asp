
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../../common_t/selectbox/common.asp"-->
<%
'************************************************************************
'*  ファイル名	: HacchuBunruiSelect_ajax.asp
'*  機能概要	: 発注分類セレクトボックスの中身を変更する
'*  備考		: 
'*  更新履歴	: Rev 12.10.22 新規作成 by tamura
'*           	: Rev 14.2.14  発注分類選択なし表示・非表示対応 by tamura
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xTemp
	Dim xSortFlg
	Dim xBumonSelFlg
	Dim xShiiresakiSelFlg
	Dim xTempCnt
	Dim xTempTbl()
	Dim xstrMode
	Dim xstrSelKigyoCd
	Dim xstrSelTenpoIndex
	Dim xstrSelTenpoCd
	Dim xstrSelBumonCd
	Dim xstrSelShiiresakiCd
	Dim xstrLogonKigyoCd
	Dim xstrLogonId
	Dim xstrKitenDay
	Dim xstrTenpoKbn
	Dim xstrInitSelected
	Dim xstrFlgNoSelect
	'オプション配列
	' 列0:区分(H:発注分類 G:業態発注分類) + 店舗CD(Or 業態CD) + 発注分類CD
	' 列1:表示名称
	' 列2:選択ﾌﾗｸﾞ(0:未選択 1:選択)
	Dim xintOptionIdx
	Dim xarrOptionTbl()
	Dim xOBSentakuKbn	'OB選択表示区分(0:無、1:有)
	
	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
	xstrMode         = Trim(CStr(Request("hidMode")))
	xstrLogonKigyoCd = Trim(CStr(Request("hidLogonKigyoCd")))
	xstrLogonId      = Trim(CStr(Request("hidLogonId")))
	xstrKitenDay     = Trim(CStr(Request("hidKintnDay")))
	xstrTenpoKbn     = Trim(CStr(Request("hidTenpoKbn")))
	xstrInitSelected = "," & Trim(CStr(Request("hidInitSelected"))) & ","
	xstrFlgNoSelect  = Trim(CStr(Request("hidFlagNoSelect")))
	xstrSelTenpoIndex   = Trim(CStr(Request("hidSelTenpoCd")))
	xstrSelBumonCd	 = Trim(CStr(Request("hidSelBumonCd")))
	if xstrSelBumonCd <> "" and xstrSelBumonCd <> "null" then
		xstrSelBumonCd = cint(right(xstrSelBumonCd,4))
	else
		xstrSelBumonCd = 0
	end if	
	xstrSelShiiresakiCd	 = Trim(CStr(Request("hidSelShiiresakiCd")))
	if xstrSelShiiresakiCd <> "" and xstrSelShiiresakiCd <> "null" then
		xstrSelShiiresakiCd = clng(right(xstrSelShiiresakiCd,8))
	else
		xstrSelShiiresakiCd = 0
	end if	
	
	'--- DB接続
	If Not cfConnectDatabase() Then
		Call cfCloseDatabase
		Response.End()
	End If
	
	'--------------------------------------------------------
	' 店舗表示順より店舗CDを取得
	'--------------------------------------------------------		
	xSql = ""
	xSql = xSql & "SELECT 表示店舗CD AS 店舗CD"
	xSql = xSql & "  FROM MT_店舗選択表示 "
	xSql = xSql & " WHERE ﾛｸﾞｵﾝ企業CD = " & xstrLogonKigyoCd
	xSql = xSql & "   AND 表示順 = " & xstrSelTenpoIndex
	xSql = xSql & "   AND 表示切替日 >= '" & xstrKitenDay & "'"
	
	'SQL実行
	'検索データの取得
	Select Case cfGetSearchData(xSql,xstrSelTenpoCd,false)
		Case SQL_SUCCESS
		Case else
			Call csOutputLogTxt(err.number, "HacchuBunruiSelect_ajax(HacchuBunruiSelect_ajax.asp):" & err.Description & "【SQL】" & xSql, "Error", "thf390")
			Call cfCloseDatabase
			Response.End()
	End Select
	
	'--------------------------------------------------------
	' 発注分類表示順の判定情報取得
	'--------------------------------------------------------	
	xSql = ""
	xSql = xSql & "SELECT 発注分類表示順区分"
	xSql = xSql & "  FROM M_企業修正 "
	xSql = xSql & " WHERE 企業CD = " & xstrLogonKigyoCd
	Select Case cfGetSearchData(xSql, xTemp, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "HacchuBunruiSelect_ajax(HacchuBunruiSelect_ajax.asp):" & err.Description & "【SQL】" & xSql, "Error", "thf390")
			Call cfCloseDatabase
			Response.End()
		Case SQL_SUCCESS
			xSortFlg = xTemp
		Case SQL_DATA_NONE
			xSortFlg = 0
	End Select
	
	'--------------------------------------------------------
	' 部門発注分類のデータ有無チェック
	'--------------------------------------------------------	
	xSql = ""
	xSql = xSql & "SELECT 発注分類CD"
	xSql = xSql & "  FROM M_部門発注分類選択"
	xSql = xSql & " WHERE 企業CD = " & xstrLogonKigyoCd
	xSql = xSql & "   AND 店舗CD = " & xstrSelTenpoCd 
	xSql = xSql & "   AND 部門CD = " & xstrSelBumonCd 
	Select Case cfGetSearchData(xSql, xTemp, false)
		Case SQL_SUCCESS
			xBumonSelFlg = true
		Case SQL_DATA_NONE
			xBumonSelFlg = false
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetHacchuBunrui_Common(vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error", "ghf020")
			Call cfCloseDatabase
			Response.End()
	End Select
	
	'--------------------------------------------------------
	' 発注分類選択のデータ有無チェック
	'--------------------------------------------------------	
	xSql = ""
	xSql = xSql & "SELECT 発注分類CD"
	xSql = xSql & "  FROM M_発注分類選択"
	xSql = xSql & " WHERE 企業CD = " & xstrLogonKigyoCd
	xSql = xSql & "   AND 店舗CD = " & xstrSelTenpoCd 
	xSql = xSql & "   AND 仕入先CD = " & xstrSelShiiresakiCd 
	Select Case cfGetSearchData(xSql, xTemp, false)
		Case SQL_SUCCESS
			xShiiresakiSelFlg = true
		Case SQL_DATA_NONE
			xShiiresakiSelFlg = false
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetHacchuBunrui_Common(vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error", "ghf020")
			Call cfCloseDatabase
			Response.End()
	End Select
	
	'--------------------------------------------------------
	' 表示発注分類リスト取得
	'--------------------------------------------------------	
	'発注分類データ取得 業店判断ﾌﾗｸﾞ 0:業態 1:店舗
	xSql = ""
	xSql = xSql & "SELECT M_発注分類.店舗CD AS 店舗業態CD"
	xSql = xSql & "     , CONVERT(varchar,M_発注分類.発注分類CD) AS 発注分類CD"
	xSql = xSql & "     , M_発注分類.発注分類名称"
	xSql = xSql & "     , 0 AS 分類ﾌﾗｸﾞ"	
	if CStr(xSortFlg) = "1" then
		xSql = xSql & ",RIGHT('000' + CONVERT(VARCHAR,M_発注分類.発注分類CD),4) AS 表示順発注分類CD "
	else
		xSql = xSql & ",CONVERT(VARCHAR,M_発注分類.発注分類CD) AS 表示順発注分類CD "
	end if
	xSql = xSql & "  FROM M_発注分類 "
	If xBumonSelFlg = True Then
		xSql = xSql & "INNER JOIN"
		xSql = xSql & "      (SELECT *"
		xSql = xSql & "         FROM M_部門発注分類選択"
		xSql = xSql & "        WHERE 企業CD = " & xstrLogonKigyoCd
		xSql = xSql & "          AND 店舗CD = " & xstrSelTenpoCd
		xSql = xSql & "          AND 部門CD = " & xstrSelBumonCd
		xSql = xSql & "          AND 業店判断ﾌﾗｸﾞ = 1"
		xSql = xSql & "      ) AS WK_部門選択 "
		xSql = xSql & "   ON M_発注分類.企業CD = WK_部門選択.企業CD"
		xSql = xSql & "  AND M_発注分類.店舗CD = WK_部門選択.店舗CD"
		xSql = xSql & "  AND M_発注分類.発注分類CD = WK_部門選択.発注分類CD"
	End If
	If xShiiresakiSelFlg = True Then
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       (SELECT *"
		xSql = xSql & "          FROM M_発注分類選択"
		xSql = xSql & "         WHERE 企業CD = " & xstrLogonKigyoCd
		xSql = xSql & "           AND 店舗CD = " & xstrSelTenpoCd
		xSql = xSql & "           AND 仕入先CD = " & xstrSelShiiresakiCd
		xSql = xSql & "           AND 業店判断ﾌﾗｸﾞ = 1"
		xSql = xSql & "       ) AS WK_仕入先選択"
		xSql = xSql & "    ON M_発注分類.企業CD = WK_仕入先選択.企業CD"
		xSql = xSql & "   AND M_発注分類.店舗CD = WK_仕入先選択.店舗CD"
		xSql = xSql & "   AND M_発注分類.発注分類CD = WK_仕入先選択.発注分類CD"
	End If
	xSql = xSql & " WHERE M_発注分類.企業CD = " & xstrLogonKigyoCd
	xSql = xSql & "   AND M_発注分類.店舗CD = " & xstrSelTenpoCd
	xSql = xSql & " UNION ALL "
	xSql = xSql & "SELECT M_業態発注分類.業態CD AS 店舗業態CD "
	xSql = xSql & "     , CONVERT(varchar,M_業態発注分類.発注分類CD) AS 発注分類CD "
	xSql = xSql & "     , '(業態)' + M_業態発注分類.発注分類名称"
	xSql = xSql & "     , 1 AS 分類ﾌﾗｸﾞ"
	if CStr(xSortFlg) = "1" then
		xSql = xSql & ",RIGHT('000' + CONVERT(VARCHAR,M_業態発注分類.発注分類CD),4) AS 表示順発注分類CD "
	else
		xSql = xSql & ",CONVERT(VARCHAR,M_業態発注分類.発注分類CD) AS 表示順発注分類CD "
	end if
	xSql = xSql & "  FROM M_業態発注分類"
	xSql = xSql & " RIGHT JOIN"
	xSql = xSql & "       M_店舗"
	xSql = xSql & "    ON M_業態発注分類.企業CD = M_店舗.企業CD "
	xSql = xSql & "   AND M_業態発注分類.業態CD = M_店舗.業態CD "
	If xBumonSelFlg = True Then
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       (SELECT *"
		xSql = xSql & "          FROM M_部門発注分類選択"
		xSql = xSql & "         WHERE 企業CD = " & xstrLogonKigyoCd
		xSql = xSql & "           AND 店舗CD = " & xstrSelTenpoCd
		xSql = xSql & "           AND 部門CD = " & xstrSelBumonCd
		xSql = xSql & "           AND 業店判断ﾌﾗｸﾞ = 0"
		xSql = xSql & "       ) AS WK_部門選択"
		xSql = xSql & "    ON M_店舗.企業CD = WK_部門選択.企業CD"
		xSql = xSql & "   AND M_店舗.店舗CD = WK_部門選択.店舗CD"
		xSql = xSql & "   AND M_業態発注分類.発注分類CD = WK_部門選択.発注分類CD"
	End If
	If xShiiresakiSelFlg = True Then
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       (SELECT *"
		xSql = xSql & "          FROM M_発注分類選択"
		xSql = xSql & "         WHERE 企業CD = " & xstrLogonKigyoCd
		xSql = xSql & "           AND 店舗CD = " & xstrSelTenpoCd
		xSql = xSql & "           AND 仕入先CD = " & xstrSelShiiresakiCd
		xSql = xSql & "           AND 業店判断ﾌﾗｸﾞ = 0"
		xSql = xSql & "       ) AS WK_仕入先選択"
		xSql = xSql & "    ON WK_仕入先選択.企業CD = M_店舗.企業CD "
		xSql = xSql & "   AND WK_仕入先選択.店舗CD = M_店舗.店舗CD "
		xSql = xSql & "   AND WK_仕入先選択.発注分類CD = M_業態発注分類.発注分類CD"
	End If
	xSql = xSql & " WHERE M_業態発注分類.企業CD = " & xstrLogonKigyoCd
	xSql = xSql & "   AND M_店舗.店舗CD = " & xstrSelTenpoCd 
	xSql = xSql & " ORDER BY 分類ﾌﾗｸﾞ,店舗業態CD,表示順発注分類CD"
	
		
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, false)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(HacchuBunruiSelect_ajax.asp):" & err.Description & "【SQL】" & xSql, "Error", "selectbox")	
			Call cfCloseDatabase
			Response.End()
	End Select
	
	
	'--------------------------------------------------------
	' M_発注入力項目設定のデータチェック
	'--------------------------------------------------------	
	xSql = ""
	xSql = xSql & "SELECT OB選択表示区分"
	xSql = xSql & "  FROM M_発注入力項目設定"
	xSql = xSql & " WHERE 企業CD = " & xstrLogonKigyoCd
	Select Case cfGetSearchData(xSql, xOBSentakuKbn, false)
		Case SQL_SUCCESS
		Case SQL_DATA_NONE
			xOBSentakuKbn = 0	'有
		Case SQL_NG
			Call csOutputLogTxt(err.number, "M_発注入力項目設定のデータチェック(HacchuBunruiSelect_ajax.asp):" & err.Description & "【SQL】" & xSql, "Error", "selectbox")
			Call cfCloseDatabase
			Response.End()
	End Select
	
	Call cfCloseDatabase
	
	'--------------------------------------------------------
	' オプション生成用の配列を作成
	'--------------------------------------------------------
	Dim xSelectedFlag
	xintOptionIdx = -1
	xSelectedFlag = False
	If xstrFlgNoSelect = "1" Then
		if cint(xOBSentakuKbn) = 0 then
		'選択無し行を作成
			xintOptionIdx = xintOptionIdx + 1
			Redim xarrOptionTbl(2, xintOptionIdx)
			xarrOptionTbl(0, xintOptionIdx) = "0"
			xarrOptionTbl(1, xintOptionIdx) = "選択無し"
			xarrOptionTbl(2, xintOptionIdx) = "0"
		end if
	ElseIf xstrFlgNoSelect = "2" Then
		'未設定行を作成
		xintOptionIdx = xintOptionIdx + 1
		Redim xarrOptionTbl(2, xintOptionIdx)
		xarrOptionTbl(0, xintOptionIdx) = "0"
		xarrOptionTbl(1, xintOptionIdx) = "未設定"
		xarrOptionTbl(2, xintOptionIdx) = "0"
	End If
	'DB取得項目が存在する場合配列に追加
	If CInt(xTempCnt) > 0 Then
		For xIdx = 0 To UBound(xTempTbl, 2)
			xintOptionIdx = xintOptionIdx + 1
			Redim Preserve xarrOptionTbl(2, xintOptionIdx)
			If CStr(xTempTbl(3, xIdx)) = "0" Then
				'発注分類
				xarrOptionTbl(0, xintOptionIdx) = "H" & Right("0000" & xTempTbl(0, xIdx), 4) & Right("0000" & xTempTbl(1, xIdx), 4)
			Else
				'業態発注分類
				xarrOptionTbl(0, xintOptionIdx) = "G" & Right("0000" & xTempTbl(0, xIdx), 4) & Right("0000" & xTempTbl(1, xIdx), 4)
			End If
			xarrOptionTbl(1, xintOptionIdx) = xTempTbl(2, xIdx)
			xarrOptionTbl(2, xintOptionIdx) = "0"
			'初期選択値の場合はselectedフラグを立てる
			If InStr(xstrInitSelected, "," & xarrOptionTbl(0, xintOptionIdx) & ",") <> 0 Then
				xarrOptionTbl(2, xintOptionIdx) = "1"
				xSelectedFlag = True
			End If
		Next
	End If
	
	'初期選択設定がなかった場合最初の行を初期選択
	If xSelectedFlag = False and xintOptionIdx <> -1 Then
		xarrOptionTbl(2, 0) = "1"
	End If
	
	'--------------------------------------------------------
	' HTML作成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
	If xintOptionIdx <> -1 Then
		For xIdx = 0 To UBound(xarrOptionTbl, 2)
%>
<option value="<%= xarrOptionTbl(0, xIdx)%>" <%= cfCompareToSelected(xarrOptionTbl(2, xIdx), "1")%>><%= xarrOptionTbl(1, xIdx)%></option>
<%
		Next
	else
%>
<option value="0"></option>
<%
	End If
%>
