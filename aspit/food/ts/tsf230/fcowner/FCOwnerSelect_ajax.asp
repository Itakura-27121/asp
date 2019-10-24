<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../../common_t/selectbox/common.asp"-->
<%
'************************************************************************
'*  ファイル名	: FCOwnerSelect_ajax.asp
'*  機能概要	: FCｵｰﾅｰ セレクトボックスの中身を変更する
'*  備考		:
'*  更新履歴	: Rev 11.10.13 新規作成 By 高木
'*              : Rev 17.6.6   No.17_003 会計連携ダウンロードの項目追加 by 力久
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
	Dim xstrMode
	Dim xstrSelKigyoCd
	Dim xstrLogonKigyoCd
	Dim xstrLogonId
	Dim xstrKitenDay
	Dim xstrTenpoKbn
	Dim xstrTenpoTankaFlg
	Dim xstrInitSelected
	Dim xstrFlgNoSelect
	'オプション配列
	' 列0:企業CD + FCｵｰﾅｰ企業CD
	' 列1:表示名称
	' 列2:選択ﾌﾗｸﾞ(0:未選択 1:選択)
	Dim xintOptionIdx
	Dim xarrOptionTbl()
	
	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
	xstrMode         = Trim(CStr(Request("hidMode")))
	xstrLogonKigyoCd = Trim(CStr(Request("hidLogonKigyoCd")))
	xstrLogonId      = Trim(CStr(Request("hidLogonId")))
	xstrKitenDay     = Trim(CStr(Request("hidKintnDay")))
	xstrTenpoKbn     = Trim(CStr(Request("hidTenpoKbn")))
	xstrTenpoTankaFlg= Trim(CStr(Request("hidTenpoTankaFlg")))
	xstrInitSelected = "," & Trim(CStr(Request("hidInitSelected"))) & ","
	xstrFlgNoSelect  = Trim(CStr(Request("hidFlagNoSelect")))
	xstrSelKigyoCd   = Trim(CStr(Request("hidSelKigyoCd")))
	
	'--------------------------------------------------------
	' 表示FCｵｰﾅｰリスト取得
	'--------------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT WK_FC.企業CD"
	xSql = xSql & "      ,WK_FC.FCｵｰﾅｰ企業CD"
	xSql = xSql & "      ,WK_FC.企業略称"
	xSql = xSql & "  FROM ("
	xSql = xSql & "        SELECT M_店舗.企業CD"
	xSql = xSql & "				 ,M_店舗.FCｵｰﾅｰ企業CD"
	xSql = xSql & "				 ,M_企業.企業略称"
	xSql = xSql & "          FROM M_店舗"
    xSql = xSql & "          LEFT JOIN"
    xSql = xSql & "            M_企業"
    xSql = xSql & "            ON"
    xSql = xSql & "                M_店舗.FCｵｰﾅｰ企業CD = M_企業.企業CD"
	xSql = xSql & "			 INNER JOIN"
	xSql = xSql & "				 (SELECT *"
	xSql = xSql & "					 FROM " & cfGetTargetMasterTableName(xstrMode)
	xSql = xSql & "					 WHERE ﾛｸﾞｵﾝ企業CD = " & xstrLogonKigyoCd
	If xstrMode = "3" Then
		xSql = xSql & "				   AND ﾛｸﾞｵﾝﾕｰｻﾞID = '" & xstrLogonId & "'"
	End If
	xSql = xSql & "					   AND 表示切替日 >= '" & xstrKitenDay & "'"
	If xstrSelKigyoCd <> "0" Then
		xSql = xSql & "				   AND 表示企業CD = " & xstrSelKigyoCd
	End If
	Select Case xstrTenpoKbn
		Case "0" '店舗
			xSql = xSql & "			   AND 表示店舗区分 = 0"
		Case "1" '店舗+本部
			xSql = xSql & "			   AND 表示店舗区分 IN (0, 1)"
		Case "2" '店舗+配送
			xSql = xSql & "			   AND 表示店舗区分 IN (0, 2)"
		Case "3" '本部+配送
			xSql = xSql & "			   AND 表示店舗区分 IN (1, 2)"
		Case "4" '配送
			xSql = xSql & "			   AND 表示店舗区分 = 2"
	End Select
	xSql =xSql & "				 ) WK_店舗"
	xSql =xSql & "				  ON M_店舗.企業CD = WK_店舗.表示企業CD"
	xSql =xSql & "				 AND M_店舗.店舗CD = WK_店舗.表示店舗CD"
    xSql = xSql & "        WHERE"
    xSql = xSql & "                M_店舗.企業CD = " & xstrLogonKigyoCd
    xSql = xSql & "            AND FCｵｰﾅｰ企業CD > 0"
	Select Case xstrTenpoTankaFlg
		Case "0"  '店舗単価適用しない
			xSql = xSql & " AND FC区分 = 0"
		Case "1"  '店舗単価適用する
			xSql = xSql & " AND FC区分 = 1"
		Case else '全て
	End Select
    xSql = xSql & "        GROUP BY"
    xSql = xSql & "            M_店舗.企業CD"
    xSql = xSql & "            ,M_店舗.FCｵｰﾅｰ企業CD"
    xSql = xSql & "            ,M_企業.企業略称"
    xSql = xSql & "		  ) WK_FC"
	xSql =xSql & " ORDER BY"
	xSql =xSql & "       WK_FC.企業CD"
	xSql =xSql & "     , WK_FC.FCｵｰﾅｰ企業CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(DaiBunruiSelect_ajax.asp):" & err.Description & "【SQL】" & xSql, "Error", "selectbox")	
			Response.End()
	End Select
	
	'--------------------------------------------------------
	' オプション生成用の配列を作成
	'--------------------------------------------------------
	Dim xSelectedFlag
	xintOptionIdx = -1
	xSelectedFlag = False
	If xstrFlgNoSelect = "1" Then
		'全ての企業行を作成
		xintOptionIdx = xintOptionIdx + 1
		Redim xarrOptionTbl(3, xintOptionIdx)
		xarrOptionTbl(0, xintOptionIdx) = "0"
		xarrOptionTbl(1, xintOptionIdx) = "全ての企業"
		xarrOptionTbl(2, xintOptionIdx) = "0"
		xarrOptionTbl(3, xintOptionIdx) = "0"
	End If
	'DB取得項目が存在する場合配列に追加
	If CInt(xTempCnt) > 0 Then
		For xIdx = 0 To UBound(xTempTbl, 2)
			xintOptionIdx = xintOptionIdx + 1
			Redim Preserve xarrOptionTbl(3, xintOptionIdx)
			xarrOptionTbl(0, xintOptionIdx) = Right("00000000" & xTempTbl(0, xIdx), 8) & Right("00000000" & xTempTbl(1, xIdx), 8)
			xarrOptionTbl(1, xintOptionIdx) = xTempTbl(2, xIdx)
			xarrOptionTbl(2, xintOptionIdx) = "0"
			'初期選択値の場合はselectedフラグを立てる
			If InStr(xstrInitSelected, "," & xarrOptionTbl(0, xintOptionIdx) & ",") <> 0 Then
				xarrOptionTbl(2, xintOptionIdx) = "1"
				xSelectedFlag = True
			End If
			xarrOptionTbl(3, xintOptionIdx) = Clng(Right("00000000" & xTempTbl(1, xIdx), 8))
		Next
	End If
	
	'初期選択設定がなかった場合最初の行を初期選択
	If xSelectedFlag = False Then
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
<option id="idFCOwnerSelectoeOption_<%= xarrOptionTbl(3, xIdx) %>"
	value="<%= xarrOptionTbl(0, xIdx)%>" <%= cfCompareToSelected(xarrOptionTbl(2, xIdx), "1")%>><%= xarrOptionTbl(1, xIdx)%>
</option>
<%
		Next
	End If
%>
