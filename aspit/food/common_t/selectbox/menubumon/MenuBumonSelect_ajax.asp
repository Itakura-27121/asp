<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../include.asp"-->
<!--#INCLUDE FILE="../common.asp"-->
<%
'************************************************************************
'*  ファイル名	: MenuGroupSelect_ajax.asp
'*  機能概要	: メニューグループセレクトボックスの中身を変更する
'*  備考		:
'*  更新履歴	: Rev 11.6.20 新規作成 by 佐藤
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xSql_Join
	Dim xTempCnt
	Dim xTempTbl()
	Dim xstrMode
	Dim xstrLogonKigyoCd
	Dim xstrTenpoCd
	Dim xstrLogonId
	Dim xstrKitenDay	
	Dim xstrTenpoKbn
	Dim xstrInitSelected
	Dim xstrFlgNoSelect
	Dim xstrSelKigyoCd
	Dim xstrSelGroupCd
	'オプション配列
	' 列0:企業CD + 部署CD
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
	xstrInitSelected = "," & Trim(CStr(Request("hidInitSelected"))) & ","
	xstrFlgNoSelect  = Trim(CStr(Request("hidFlagNoSelect")))
	xstrSelKigyoCd   = Trim(CStr(Request("hidSelKigyoCd")))
	xstrSelMenuGroupCd   = Trim(CStr(Request("hidSelMenuGroupCd")))
	
	'--------------------------------------------------------
	' 表示ﾒﾆｭｰｸﾞﾙｰﾌﾟリスト取得
	'--------------------------------------------------------

	if (xstrSelMenuGroupCd ="0") then
		xTempCnt = 0
	else

		'------------------------------------------------------------------
		'JOIN部分
		xSql_Join = " INNER JOIN"
		xSql_Join = xSql_Join & "       (SELECT 表示企業CD"
		xSql_Join = xSql_Join & "             , MIN(表示順) AS 表示順"
		xSql_Join = xSql_Join & "          FROM " & cfGetTargetMasterTableName(xstrMode)
		xSql_Join = xSql_Join & "         WHERE ﾛｸﾞｵﾝ企業CD = " & xstrLogonKigyoCd
	
		If xstrMode = "3" Then
			xSql_Join = xSql_Join & "           AND ﾛｸﾞｵﾝﾕｰｻﾞID = '" & xstrLogonId & "'"
		End If
	
		xSql_Join = xSql_Join & "           AND 表示切替日 >= '" & xstrKitenDay & "'"
	
		'選択企業CD
		If xstrSelKigyoCd <> "0" Then
			xSql_Join = xSql_Join & "           AND 表示企業CD = " & xstrSelKigyoCd
		End If
	
		Select Case xstrTenpoKbn
			Case "0" '店舗
				xSql_Join = xSql_Join & "   AND 表示店舗区分 = 0"
			Case "1" '店舗+本部
				xSql_Join = xSql_Join & "   AND 表示店舗区分 IN (0, 1)"
			Case "2" '店舗+配送
				xSql_Join = xSql_Join & "   AND 表示店舗区分 IN (0, 2)"
			Case "3" '本部+配送
				xSql_Join = xSql_Join & "   AND 表示店舗区分 IN (1, 2)"
			Case "4" '配送
				xSql_Join = xSql_Join & "   AND 表示店舗区分 = 2"
		End Select
	
		xSql_Join = xSql_Join & "         GROUP BY"
		xSql_Join = xSql_Join & "               表示企業CD"
		xSql_Join = xSql_Join & "       ) WK_企業"

		'------------------------------------------------------------------

		'【M_ﾒﾆｭｰ部門】
		xSql = ""
'		xSql = xSql & "SELECT M_ﾒﾆｭｰ部門.企業CD"
		xSql = xSql & "SELECT M_ﾒﾆｭｰ部門.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
		xSql = xSql & "     , M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD"
		xSql = xSql & "     , M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門名称"
		xSql = xSql & "  FROM M_ﾒﾆｭｰ部門"
		
		'Join
		xSql = xSql & xSql_Join

		xSql =xSql & "    ON M_ﾒﾆｭｰ部門.企業CD = WK_企業.表示企業CD"

		'選択ﾒﾆｭｰｸﾞﾙｰﾌﾟCD
		If xstrSelGroupCd <> "0" Then
			xSql = xSql & "  where M_ﾒﾆｭｰ部門.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = " & xstrSelGroupCd
		End If	

		'UNION
		'【M_店舗ﾒﾆｭｰ部門】
		xSql = xSql & " UNION "
		'xSql = xSql & " SELECT M_店舗ﾒﾆｭｰ部門.企業CD"
		xSql = xSql & " SELECT M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
		xSql = xSql & "      , M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD"
		xSql = xSql & "      , M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門名称"
		xSql = xSql & "  FROM M_店舗ﾒﾆｭｰ部門"
		
		'Join
		xSql = xSql & xSql_Join

		xSql = xSql & "    ON M_店舗ﾒﾆｭｰ部門.企業CD = WK_企業.表示企業CD"

		'選択ﾒﾆｭｰｸﾞﾙｰﾌﾟCD
		If xstrSelGroupCd <> "0" Then
			xSql = xSql & "  where M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = " & xstrSelGroupCd
		End If	
		
		xSql =xSql & " ORDER BY"
		xSql =xSql & "     ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰ部門CD"


		'SQL実行
		Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, True)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "(MenuGroupSelect_ajax.asp):" & err.Description & "【SQL】" & xSql, "Error", "selectbox")	
				Response.End()
		End Select

	
	end if
	
	
	'--------------------------------------------------------
	' オプション生成用の配列を作成
	'--------------------------------------------------------
	Dim xSelectedFlag
	xintOptionIdx = -1
	xSelectedFlag = False
	If xstrFlgNoSelect = "1" Then
		'選択無し行を作成
		xintOptionIdx = xintOptionIdx + 1
		Redim xarrOptionTbl(2, xintOptionIdx)
		xarrOptionTbl(0, xintOptionIdx) = "0"
		xarrOptionTbl(1, xintOptionIdx) = "選択無し"
		xarrOptionTbl(2, xintOptionIdx) = "0"
	End If
	
	'DB取得項目が存在する場合配列に追加
	If CInt(xTempCnt) > 0 Then
		For xIdx = 0 To UBound(xTempTbl, 2)
			xintOptionIdx = xintOptionIdx + 1
			Redim Preserve xarrOptionTbl(2, xintOptionIdx)
			xarrOptionTbl(0, xintOptionIdx) = xTempTbl(1, xIdx)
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
	If xSelectedFlag = False Then
		xarrOptionTbl(2, 0) = "1"
	End If
	
	'--------------------------------------------------------
	' HTML作成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
	For xIdx = 0 To UBound(xarrOptionTbl, 2)
%>
<option value="<%= xarrOptionTbl(0, xIdx)%>" <%= cfCompareToSelected(xarrOptionTbl(2, xIdx), "1")%>><%= xarrOptionTbl(1, xIdx)%></option>
<%
	Next
%>
