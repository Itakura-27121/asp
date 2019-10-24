<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->	
<!--#INCLUDE FILE="../../common_t/selectbox/common.asp"-->
<%
'************************************************************************
'*  ファイル名	: MenuGroupSelect_ajax.asp
'*  機能概要	  : メニュー部門セレクトボックスの中身を変更する
'*  備考		    :
'*  更新履歴	  : Rev 11.7.5 新規作成 by 橋本
'*                : Rev 14.10.21 includeファイルの変更  by 末永
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xSql_Join
	Dim xTempCnt
	Dim xTempTbl()
	Dim xstrMode
	Dim xstrSelKigyoCd
	Dim xstrLogonKigyoCd
	Dim xstrTenpoCd
	Dim xstrLogonId
	Dim xstrKitenDay	
	Dim xstrTenpoKbn
	Dim xstrInitSelected
	Dim xstrFlgNoSelect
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
	xstrSelTenpoCd   = Trim(CStr(Request("hidSelTenpoCd")))
	xstrGyotaiCd   = Trim(CStr(Request("hidGyotaiCd")))
	
	If xstrGyotaiCd = "" Then
	  xSql = "SELECT"
	  xSql = xSql & " 業態CD"
	  xSql = xSql & " FROM M_業態"
	  xSql = xSql & " WHERE 企業CD = " & xstrSelKigyoCd
	  xSql = xSql & " AND 業態CD = "
	  xSql = xSql & " (SELECT 業態CD"
	  xSql = xSql & " FROM " & cfGetTargetMasterTableName(xstrMode)
	  xSql = xSql & " INNER JOIN M_店舗"
	  xSql = xSql & " ON MT_店舗選択表示.表示企業CD = M_店舗.企業CD"
	  xSql = xSql & " AND MT_店舗選択表示.表示店舗CD = M_店舗.店舗CD"
	  xSql = xSql & " WHERE 表示企業CD = " & xstrSelKigyoCd
	  xSql = xSql & " AND 表示順 = " & xstrSelTenpoCd & ")"
	  
	  Select Case cfGetSearchData(xSql, xstrGyotaiCd, True)
	  Case SQL_NG, SQL_DATA_NONE
	    Call csOutputLogTxt(err.number, "(MenuBumonSelect_ajax.asp):" & err.Description & "【SQL】" & xSql, "Error", P_CON_LOG_NAME)	
	    Response.End()
	  End Select
	End If
	  
	'------------------------------------------------------------------
	'JOIN部分
	xSql_Join = " INNER JOIN"
	xSql_Join = xSql_Join & "       (SELECT 表示企業CD, 表示店舗CD"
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
		
	'選択店舗(表示順)
	If xstrSelTenpoCd <> "0" Then
	  xSql_Join = xSql_Join & "           AND 表示順 = " & xstrSelTenpoCd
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
	xSql_Join = xSql_Join & "               表示企業CD,表示店舗CD"
	xSql_Join = xSql_Join & "       ) WK_企業"

	'------------------------------------------------------------------

	'【M_店舗ﾒﾆｭｰ部門】
	xSql = ""
	xSql = xSql & " SELECT M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xSql = xSql & "      , M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD"
	xSql = xSql & "      , M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門名称"
	xSql = xSql & "  FROM M_店舗ﾒﾆｭｰ部門"
		
	'Join
	xSql = xSql & xSql_Join

	xSql = xSql & "    ON M_店舗ﾒﾆｭｰ部門.企業CD = WK_企業.表示企業CD"
	xSql =xSql & "    AND M_店舗ﾒﾆｭｰ部門.店舗CD = WK_企業.表示店舗CD"
	xSql =xSql & " ORDER BY"
	xSql =xSql & "     ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰ部門CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, True)
	Case SQL_NG
	  Call csOutputLogTxt(err.number, "(MenuBumonSelect_ajax.asp):" & err.Description & "【SQL】" & xSql, "Error", "selectbox")	
	  Response.End()
	Case SQL_DATA_NONE
   	  '【M_ﾒﾆｭｰ部門】
   	  xSql = ""
   	  xSql = xSql & "SELECT M_ﾒﾆｭｰ部門.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
   	  xSql = xSql & "     , M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD"
   	  xSql = xSql & "     , M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門名称"
   	  xSql = xSql & "  FROM M_ﾒﾆｭｰ部門"
    		
   	  'Join
   	  xSql = xSql & xSql_Join

      xSql =xSql & "    ON M_ﾒﾆｭｰ部門.企業CD = WK_企業.表示企業CD"
   	  xSql =xSql & " WHERE M_ﾒﾆｭｰ部門.業態CD = " & xstrGyotaiCd
	  xSql =xSql & " ORDER BY"
   	  xSql =xSql & "     ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰ部門CD"
  	  Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, True)
   	  Case SQL_NG
   		Call csOutputLogTxt(err.number, "(MenuBumonSelect_ajax.asp):" & err.Description & "【SQL】" & xSql, "Error", "selectbox")	
   		Response.End()
	  End Select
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
	  Redim xarrOptionTbl(2, xintOptionIdx)
	  xarrOptionTbl(0, xintOptionIdx) = ""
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
