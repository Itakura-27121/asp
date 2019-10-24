<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../../food/common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../../../food/common_t/vbs_vbscript_view.asp"-->	

<%
'************************************************************************
'*  ファイル名　: KigyoFcOwnerSelect_ajax.asp
'*  機能概要　　: FCｵｰﾅｰ企業セレクトボックスの中身を変更する
'*  備考　　　　: [選択なし]…0
'*  　　　　　　: [直営店]  …999999990(9が8桁＋0)
'*  　　　　　　: [設定なし]…999999999(9が9桁)　　として作成する
'*  更新履歴　　: Rev 13.1.18 新規作成 by 神田
'*              : Rev 14.10.21 includeファイルの変更  by 末永
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
	Dim xstrMode
	Dim xstrLogonKigyoCd	'ログイン企業CD
	Dim xstrLogonId			'ユーザーID
	Dim xstrKitenDay		'基点日
	Dim xstrTenpoKbn		'店舗区分[0:店舗/1:店舗＋本部/2:店舗＋配送/3:本部＋配送/4:配送]
	Dim xstrInitSelected	'初期表示値
	Dim xstrFlgNoSelect		'選択無し行フラグ[1:有り]
	Dim xFcJouken	'FC店の条件
	Dim xTenpoTable	'対象店舗(閉店店舗・店舗区分対応)
	'オプション配列
	' 列0:店舗インデックス
	' 列1:表示名称
	' 列2:選択ﾌﾗｸﾞ(0:未選択 1:選択)
	' 列3:OPTIONのID名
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
	xstrInitSelected = "," & Trim(CStr(Request("hidInitSelected"))) & ","
	xstrFlgNoSelect  = Trim(CStr(Request("hidFlagNoSelect")))

	'--------------------------------------------------------
	' リスト取得変数のセット
	'--------------------------------------------------------
	'FC店舗の条件
	xFcJouken = ""
	xFcJouken = xFcJouken & "     M_店舗.真FC区分 = 1 "
	xFcJouken = xFcJouken & " AND ( (M_店舗.FCｵｰﾅｰ企業CD <> 0) "
	xFcJouken = xFcJouken & "      OR "
	xFcJouken = xFcJouken & "       (M_店舗.FCｵｰﾅｰ企業CD = 0 AND M_店舗.FCｻﾞｰ企業CD = 0) "
	xFcJouken = xFcJouken & "     ) "
	'M_店舗の条件
	xTenpoTable = ""
	xTenpoTable = xTenpoTable & " SELECT 表示企業CD AS 企業CD "
	xTenpoTable = xTenpoTable & "      , 表示店舗CD AS 店舗CD "
	xTenpoTable = xTenpoTable & "   FROM " & cfGetTargetMasterTableName(xstrMode)
	xTenpoTable = xTenpoTable & "  WHERE ﾛｸﾞｵﾝ企業CD = " & xstrLogonKigyoCd
	xTenpoTable = xTenpoTable & "    AND 表示切替日 >= '" & xstrKitenDay & "'"
	Select Case xstrTenpoKbn
		Case "0" '店舗
			xTenpoTable = xTenpoTable & " AND 表示店舗区分 = 0"
		Case "1" '店舗+本部
			xTenpoTable = xTenpoTable & " AND 表示店舗区分 IN (0, 1)"
		Case "2" '店舗+配送
			xTenpoTable = xTenpoTable & " AND 表示店舗区分 IN (0, 2)"
		Case "3" '本部+配送
			xTenpoTable = xTenpoTable & " AND 表示店舗区分 IN (1, 2)"
		Case "4" '配送
			xTenpoTable = xTenpoTable & " AND 表示店舗区分 = 2"
	End Select

	'--------------------------------------------------------
	' 表示FCｵｰﾅｰ企業リスト取得
	'--------------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT 企業CD "
	xSql = xSql & "     , 企業名称 "
	xSql = xSql & "  FROM ( "
	'-----------------------------------
	'直営店
	xSql = xSql & "SELECT 999999990 AS 企業CD "
	xSql = xSql & "     , '直営店' AS 企業名称 "
	xSql = xSql & "  FROM M_店舗 "
	xSql = xSql & " INNER JOIN "
	xSql = xSql & "       ( " & xTenpoTable & " ) WK_表示店舗 "
	xSql = xSql & "    ON M_店舗.企業CD = WK_表示店舗.企業CD "
	xSql = xSql & "   AND M_店舗.店舗CD = WK_表示店舗.店舗CD "
	xSql = xSql & " WHERE NOT ( " & xFcJouken & " ) "
	'UNION
	xSql = xSql & " UNION "
	'FC店
	xSql = xSql & "SELECT CASE WHEN M_店舗.FCｵｰﾅｰ企業CD = 0 THEN 999999999 ELSE M_店舗.FCｵｰﾅｰ企業CD END AS 企業CD "
	xSql = xSql & "     , ISNULL(M_企業.企業略称, '企業設定なし') AS 企業名称 "
	xSql = xSql & "  FROM M_店舗 "
	xSql = xSql & " INNER JOIN "
	xSql = xSql & "       ( " & xTenpoTable & " ) WK_表示店舗 "
	xSql = xSql & "    ON M_店舗.企業CD = WK_表示店舗.企業CD "
	xSql = xSql & "   AND M_店舗.店舗CD = WK_表示店舗.店舗CD "
	xSql = xSql & "  LEFT JOIN "
	xSql = xSql & "       M_企業 "
	xSql = xSql & "    ON M_店舗.FCｵｰﾅｰ企業CD = M_企業.企業CD "
	xSql = xSql & " WHERE " & xFcJouken
	xSql = xSql & " GROUP BY "
	xSql = xSql & "       CASE WHEN M_店舗.FCｵｰﾅｰ企業CD = 0 THEN 999999999 ELSE M_店舗.FCｵｰﾅｰ企業CD END "
	xSql = xSql & "     , ISNULL(M_企業.企業略称, '企業設定なし') "
	'-----------------------------------
	xSql = xSql & "       ) WK_表示企業 "
	xSql = xSql & " ORDER BY "
	xSql = xSql & "       CASE WHEN 企業CD = 999999990 THEN 0 ELSE 企業CD END "
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(KigyoFcOwnerSelect_ajax.asp):" & err.Description & "【SQL】" & xSql, "Error", "selectbox")	
			Response.End()
		Case SQL_DATA_NONE
			Response.End()
	End Select
	
	'--------------------------------------------------------
	' オプション生成用の配列を作成
	'--------------------------------------------------------
	Dim xSelectedFlag
	xintOptionIdx = -1
	xSelectedFlag = False
	If xstrFlgNoSelect = "1" Then
		'選択無し行を作成
		xintOptionIdx = xintOptionIdx + 1
		Redim xarrOptionTbl(3, xintOptionIdx)
		xarrOptionTbl(0, xintOptionIdx) = "0"
		xarrOptionTbl(1, xintOptionIdx) = "選択無し"
		xarrOptionTbl(2, xintOptionIdx) = "0"
		xarrOptionTbl(3, xintOptionIdx) = "idTenpoSelectoeOption_0"
	End If
	'DB取得項目が存在する場合配列に追加
	If CInt(xTempCnt) > 0 Then
		For xIdx = 0 To UBound(xTempTbl, 2)
			xintOptionIdx = xintOptionIdx + 1
			Redim Preserve xarrOptionTbl(3, xintOptionIdx)
			xarrOptionTbl(0, xintOptionIdx) = xTempTbl(0, xIdx)
			xarrOptionTbl(1, xintOptionIdx) = xTempTbl(1, xIdx)
			'初期選択値の場合はselectedフラグを立てる
			If InStr(xstrInitSelected, "," & xarrOptionTbl(0, xintOptionIdx) & ",") <> 0 Then
				xarrOptionTbl(2, xintOptionIdx) = "1"
				xSelectedFlag = True
			Else
				xarrOptionTbl(2, xintOptionIdx) = "0"
			End If
			xarrOptionTbl(3, xintOptionIdx) = "idTenpoSelectoeOption_" & xTempTbl(0, xIdx)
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
<option id="<%= xarrOptionTbl(3, xIdx)%>" value="<%= xarrOptionTbl(0, xIdx)%>" <%= cfCompareToSelected(xarrOptionTbl(2, xIdx), "1")%>><%= xarrOptionTbl(1, xIdx)%></option>
<%
		Next
	End If
%>
