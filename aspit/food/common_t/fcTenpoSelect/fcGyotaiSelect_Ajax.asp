<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="./fcTenpoSelect.asp"-->
<%
'************************************************************************
'*  ファイル名	: fcGyotaiSelect_Ajax.asp
'*  版数		: 001
'*  機能概要	: 業態セレクトボックスの中身を変更する
'*  備考		:
'*  更新履歴	: 2011/06/7 Ver 001 版数を001とする by 池松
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
	Dim xstrInitSelected
	Dim xstrFlgNoSelect
	Dim xarrOptionTbl()
	
	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
	xstrMode         = Trim(CStr(Request("hidMode")))
	xstrSelKigyoCd   = Trim(CStr(Request("hidSelKigyoCd")))
	xstrLogonKigyoCd = Trim(CStr(Request("hidLogonKigyoCd")))
	xstrLogonId      = Trim(CStr(Request("hidLogonId")))
	xstrKitenDay     = Trim(CStr(Request("hidKintnDay")))
	xstrInitSelected = "," & Trim(CStr(Request("hidInitSelected"))) & ","
	xstrFlgNoSelect  = Trim(CStr(Request("hidFlagNoSelect")))

  'DB接続
	If cfConnectDatabase = False Then
    Response.End()
	End If
	
	'業態リスト取得
	If cfGetGyotaiList(xstrMode, xstrSelKigyoCd, xstrLogonKigyoCd, xstrLogonId, xstrKitenDay, xTempCnt, xTempTbl) Then
	
	  '--------------------------------------------------------
	  ' オプション生成用の配列を作成
	  '--------------------------------------------------------
	  Dim xCol
	  Dim xSelectedFlag
	  xCol = -1
	  xSelectedFlag = False
	  If xstrFlgNoSelect = "1" Then
	  	'選択無し行を作成
	  	xCol = xCol + 1
	  	Redim xarrOptionTbl(2, xCol)
	  	xarrOptionTbl(0, xCol) = "0"
	  	xarrOptionTbl(1, xCol) = "選択無し"
	  	xarrOptionTbl(2, xCol) = "0"
	  End If
	
	  'DB取得項目が存在する場合配列に追加
	  If CInt(xTempCnt) > 0 Then
	  	For xIdx = 0 To UBound(xTempTbl, 2)
	  		xCol = xCol + 1
	  		Redim Preserve xarrOptionTbl(2, xCol)
	  		xarrOptionTbl(0, xCol) = Right("00000000" & xTempTbl(0, xIdx), 8) & Right("0000" & xTempTbl(1, xIdx), 4)
	  		xarrOptionTbl(1, xCol) = xTempTbl(2, xIdx)
	  		'初期選択値の場合はselectedフラグを立てる
	  		If InStr(xstrInitSelected, "," & xarrOptionTbl(0, xCol) & ",") <> 0 Then
	  			xarrOptionTbl(2, xCol) = "1"
	  			xSelectedFlag = True
	  		Else
	  			xarrOptionTbl(2, xCol) = "0"
	  		End If
	  	Next
	  End If
	
	  '初期選択設定がなかった場合最初の行を初期選択
	  If (xSelectedFlag = False) And (xCol > 0) Then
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
	End If
		
	'DB切断
	Call cfCloseDatabase
%>
