<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../../common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../common.asp"-->
<%
'************************************************************************
'*  ファイル名	: MenuBumonSelect_Ajax.asp
'*  機能概要	: メニュー部門セレクトボックスの中身を変更する
'*  備考		: 
'*  更新履歴	: Rev12.5.25 新規作成 by 佐藤
'************************************************************************
	Dim objBASP
	Dim xIdx
	Dim xSql
	Dim xstrMode			'動作モード(0:通常)
	Dim xstrLogonKigyoCd	'ﾛｸﾞｵﾝ企業CD
	Dim xstrLogonId			'ﾛｸﾞｵﾝID
	Dim xstrSelKigyoCd		'画面情報 - 企業CD
	Dim xstrSelTenpoCd		'画面情報 - 店舗CD
	Dim xintDispMaxCnt
	Dim xintKensakuHoukou
	Dim xintOptionIdx
	Dim xstrInitSelected
	Dim xstrFlgNoSelect
	Dim xstrStartDay
	Dim xstrEndDay
	Dim xResult
	Dim xData()
	Dim xCnt
	Dim xTblFlg				'テーブル判定用フラグ(0:M_店舗ﾒﾆｭｰ 1:M_ﾒﾆｭｰ部門)

	Call asMain()

Sub asMain()

On Error Resume Next

	'ｾｯｼｮﾝﾁｪｯｸ
	If Not cfSessionCheck_t_Select Then
		Exit Sub
	End If

	'POSTされた値を取得
	Set objBASP = Server.CreateObject("BASP21")
	xstrMode          = Trim(CStr(Request("Mode")))
	xstrSelKigyoCd    = Trim(CStr(Request("SelKigyoCd")))
	xstrSelTenpoCd   = Trim(CStr(Request("SelTenpoCd")))
	xstrLogonKigyoCd  = Trim(CStr(Request("LogonKigyoCd")))
	xstrLogonId       = Trim(CStr(Request("LogonId")))
	xintDispMaxCnt    = CInt(Trim(CStr(Request("DispMaxCnt"))))
	xintKensakuHoukou = CInt(Trim(CStr(Request("KensakuHoukou"))))
	xstrInitSelected  = Trim(CStr(Request("InitSelected")))
	xstrFlgNoSelect   = Trim(CStr(Request("FlagNoSelect")))
	xstrStartDay      = Trim(CStr(Request("StartDay")))
	xstrEndDay        = Trim(CStr(Request("EndDay")))

	Set objBASP = Nothing

	'抽出SQL作成
	xSql = ""
	xSql = xSql & "SELECT COUNT(企業CD)"
	xSql = xSql & " FROM"
	xSql = xSql & " M_店舗ﾒﾆｭｰ"
	xSql = xSql & " WHERE 企業CD = " & xstrLogonKigyoCd
	xSql = xSql & " AND 店舗CD = " & xstrSelTenpoCd
	
	'SQL実行
	Select Case cfGetSearchData(xSql, xCnt, True)
	Case SQL_NG
   		Call csOutputLogTxt(err.number, "(MenuBumonSelect_ajax.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
   		Response.End()
	End Select
	
	If xCnt > 0 Then
		'M_店舗ﾒﾆｭｰから取得
		xTblFlg = 0
		xSql = ""
		xSql = xSql & "SELECT"
		xSql = xSql & " ﾒﾆｭｰ部門CD, ﾒﾆｭｰ部門名称"
		xSql = xSql & " FROM"
		xSql = xSql & " M_店舗ﾒﾆｭｰ部門"
		xSql = xSql & " WHERE 企業CD = " & xstrLogonKigyoCd
		xSql = xSql & " AND 店舗CD = " & xstrSelTenpoCd
	Else
		'M_ﾒﾆｭｰ部門から取得
		xTblFlg = 1
		xSql = ""
		xSql = xSql & "SELECT"
		xSql = xSql & " ﾒﾆｭｰ部門CD, ﾒﾆｭｰ部門名称"
		xSql = xSql & " FROM"
		xSql = xSql & " M_ﾒﾆｭｰ部門"
		xSql = xSql & " WHERE 企業CD = " & xstrLogonKigyoCd
		xSql = xSql & " AND 業態CD = "
		xSql = xSql & " (SELECT 業態CD "
		xSql = xSql & "  FROM M_店舗 WHERE 企業CD = " & xstrLogonKigyoCd
		xSql = xSql & " AND 店舗CD = " & xstrSelTenpoCd & ")"
	End If
	
	Select Case cfMkArraySearchData(xSql, xCnt, xData, True)
   	  Case SQL_NG
   		Call csOutputLogTxt(err.number, "(MenuBumonSelect_ajax.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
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
	  Redim xarrOptionTbl(2, xintOptionIdx)
	  xarrOptionTbl(0, xintOptionIdx) = ""
	  xarrOptionTbl(1, xintOptionIdx) = "選択無し"
	  xarrOptionTbl(2, xintOptionIdx) = "0"
	End If
	
	'DB取得項目が存在する場合配列に追加
	If CInt(xCnt) > 0 Then
	  For xIdx = 0 To UBound(xData, 2)
		xintOptionIdx = xintOptionIdx + 1
		Redim Preserve xarrOptionTbl(2, xintOptionIdx)
		xarrOptionTbl(0, xintOptionIdx) = xData(0, xIdx)
		xarrOptionTbl(1, xintOptionIdx) = xData(1, xIdx)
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
End Sub
%>

