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
'*  ファイル名　　: S_KigyoSelect_ajax.asp
'*  機能概要　　　: 企業セレクトボックスの中身を変更する
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.11.16 新規作成 by 神田
'*  更新履歴　　　: Rev 11.11.29 複数選択対応 by 田坂
'*  更新履歴　　　: Rev 12.6.15  閉店店舗対応を追加 by 神田
'*                : Rev 23.4.26  V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190） by 吉村
'*                : Rev 23.12.19 V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 廣瀬
'************************************************************************
Dim xIdx
Dim xSql
Dim xTempCnt
Dim xTempTbl()
Dim xMode			'(0:M_企業仕入先から取得 1:M_仕入先営業所設定から取得)
Dim xLogonShiireCd	'ﾛｸﾞｵﾝ仕入先CD
Dim xLogonEigyoCd	'ﾛｸﾞｵﾝ営業所CDまたは、選択営業所CD
Dim xInitSelected	'初期選択値
Dim xFlgNoSelect	'(「選択無し」を 0:非表示 / 1:表示)

'オプション配列
' 列0:企業CD
' 列1:表示名称
' 列2:選択ﾌﾗｸﾞ(0:未選択 1:選択)
' 列3:OPTIONのID名
Dim xOptionIdx
Dim xOptionTbl()
	
	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
	xMode          = Trim(CStr(Request("hidMode")))
	xLogonShiireCd = Trim(CStr(Request("hidLogonShiireCd")))
	xLogonEigyoCd  = Trim(CStr(Request("hidLogonEigyoCd")))
	xInitSelected  = "," & Trim(CStr(Request("hidInitSelected"))) & ","
	xFlgNoSelect   = Trim(CStr(Request("hidFlagNoSelect")))
	
	'--------------------------------------------------------
	' 表示企業リスト取得
	'--------------------------------------------------------
	xSql = ""
	Select Case CStr(xMode)
	Case "0"
		'●●M_企業仕入先から取得●●
		xSql = ""
		xSql = xSql & "SELECT M_企業仕入先.企業CD"
		xSql = xSql & "      ,M_企業.企業略称"
		xSql = xSql & "  FROM M_企業仕入先"
		xSql = xSql & " INNER JOIN M_企業"
		xSql = xSql & "    ON M_企業仕入先.企業CD = M_企業.企業CD"
		xSql = xSql & " WHERE M_企業仕入先.仕入先CD = " & xLogonShiireCd
		xSql = xSql & " ORDER BY M_企業仕入先.企業CD"
	Case "1" ,"2"
		'●●M_仕入先営業所設定から取得●●
		xSql = ""
		xSql = xSql & "SELECT M_店舗仕入先選択.企業CD"
		xSql = xSql & "      ,M_企業.企業略称"
		xSql = xSql & "  FROM M_店舗仕入先選択"
		xSql = xSql & "  LEFT JOIN M_仕入先営業所設定"
		xSql = xSql & "    ON M_仕入先営業所設定.企業CD = M_店舗仕入先選択.企業CD"
		xSql = xSql & "   AND M_仕入先営業所設定.仕入先CD = M_店舗仕入先選択.仕入先CD"
		xSql = xSql & "   AND M_仕入先営業所設定.店舗CD = M_店舗仕入先選択.店舗CD"
		xSql = xSql & "  LEFT JOIN M_企業"
		xSql = xSql & "    ON M_企業.企業CD = M_店舗仕入先選択.企業CD"
		xSql = xSql & "  LEFT JOIN M_店舗詳細 "
		xSql = xSql & "    ON M_店舗仕入先選択.企業CD = M_店舗詳細.企業CD "
		xSql = xSql & "   AND M_店舗仕入先選択.店舗CD = M_店舗詳細.店舗CD "
		xSql = xSql & "  LEFT JOIN M_企業修正 "
		xSql = xSql & "    ON M_店舗仕入先選択.企業CD = M_企業修正.企業CD "
		xSql = xSql & "  LEFT JOIN M_企業仕入先 "
		xSql = xSql & "    ON M_店舗仕入先選択.企業CD = M_企業仕入先.企業CD "
		xSql = xSql & "   AND M_店舗仕入先選択.仕入先CD = M_企業仕入先.仕入先CD "
		xSql = xSql & "  LEFT JOIN M_仕入先 "
		xSql = xSql & "    ON M_店舗仕入先選択.仕入先CD = M_仕入先.仕入先CD "
		xSql = xSql & " WHERE M_店舗仕入先選択.仕入先CD = " & xLogonShiireCd
		If Session("Wk_BrcCd") > 0 Then
			'営業所ありユーザの場合
			If CStr(xLogonEigyoCd) = Session("Wk_BrcCd") Or CStr(xLogonEigyoCd) = G_CON_S_ALL_EIGYOSHO Then
				'ログオン営業所と同じ営業所または全ての営業所を指定
				xSql = xSql & " AND ([M_企業仕入先].[ﾄｰﾎｰ発注グループ利用フラグ] = 1 OR [M_仕入先営業所設定].[営業所CD] = " & Session("Wk_BrcCd") & ")"
			Else
				'ログオン営業所と異なる営業所または営業所未設定を指定
				xSql = xSql & " AND ([M_企業仕入先].[ﾄｰﾎｰ発注グループ利用フラグ] = 1)"
			End If
		Else
			'営業所なしユーザの場合
			If CStr(xLogonEigyoCd) = "0" Or CStr(xLogonEigyoCd) = G_CON_S_ALL_EIGYOSHO Then
				'営業所未設定または全ての営業所を指定
				xSql = xSql & " AND ([M_企業仕入先].[ﾄｰﾎｰ発注グループ利用フラグ] = 1 OR [M_仕入先営業所設定].[営業所CD] IS NULL)"
			Else
				'営業所指定あり
				xSql = xSql & " AND ([M_企業仕入先].[ﾄｰﾎｰ発注グループ利用フラグ] = 1 OR ([M_仕入先].[営業所無しユーザ全営業所操作フラグ] = 1 AND [M_仕入先営業所設定].[営業所CD] = " & xLogonEigyoCd & "))"
			End If
		End If
		xSql = xSql & " AND (CASE WHEN M_店舗詳細.ASPITﾃﾞｰﾀ終了日付 <> '9999/99/99' "
		xSql = xSql & "           THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.ASPITデータ終了日付),111) "
		xSql = xSql & "           ELSE '9999/99/99' "
		xSql = xSql & "      END "
		xSql = xSql & "     ) >= '" & Format(Now(), "yyyy/mm/dd") & "'"
		' 参照可能店舗が存在しない企業を省く
		xSql = xSql & " AND NOT EXISTS"
		xSql = xSql & " (SELECT * FROM [M_仕入先ユーザ参照不可店舗] WITH(NOLOCK)"
		xSql = xSql & "   WHERE [M_仕入先ユーザ参照不可店舗].[参照不可企業CD] = [M_店舗仕入先選択].[企業CD]"
		xSql = xSql & "     AND [M_仕入先ユーザ参照不可店舗].[参照不可店舗CD] IN (0, [M_店舗仕入先選択].[店舗CD])"
		xSql = xSql & "     AND [M_仕入先ユーザ参照不可店舗].[企業CD] = " & Session("Wk_ComCd")
		xSql = xSql & "     AND [M_仕入先ユーザ参照不可店舗].[ﾕｰｻﾞID] = '" & Session("LogonId") & "'"
		xSql = xSql & " )"
		xSql = xSql & " GROUP BY M_店舗仕入先選択.企業CD,M_企業.企業略称"
		xSql = xSql & " ORDER BY M_店舗仕入先選択.企業CD"
	End Select
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(S_KigyoSelect_ajax.asp):" & err.Description & "【SQL】" & xSql, "Error", "selectbox")	
			Response.End()
	End Select
	
	'--------------------------------------------------------
	' オプション生成用の配列を作成
	'--------------------------------------------------------
	Dim xSelectedFlag
	xOptionIdx = -1
	xSelectedFlag = False
	If xFlgNoSelect = "1" Then
		'選択無し行を作成
		xOptionIdx = xOptionIdx + 1
		Redim xOptionTbl(3, xOptionIdx)
		xOptionTbl(0, xOptionIdx) = "0"
		xOptionTbl(1, xOptionIdx) = "選択無し"
		xOptionTbl(2, xOptionIdx) = "0"
		xOptionTbl(3, xOptionIdx) = "idSKigyoSelectoeOption_0"
	End If
	'DB取得項目が存在する場合配列に追加
	If CInt(xTempCnt) > 0 Then
		For xIdx = 0 To UBound(xTempTbl, 2)
			xOptionIdx = xOptionIdx + 1
			Redim Preserve xOptionTbl(3, xOptionIdx)
			xOptionTbl(0, xOptionIdx) = xTempTbl(0, xIdx)
			xOptionTbl(1, xOptionIdx) = xTempTbl(1, xIdx)
			xOptionTbl(2, xOptionIdx) = "0"
			'初期選択値の場合はselectedフラグを立てる
			If InStr(xInitSelected, "," & xOptionTbl(0, xOptionIdx) & ",") <> 0 Then
				xOptionTbl(2, xOptionIdx) = "1"
				xSelectedFlag = True
			End If
            xOptionTbl(3, xOptionIdx) = "idSKigyoSelectoeOption_" & xTempTbl(0, xIdx)
		Next
	End If
	
	'初期選択設定がなかった場合最初の行を初期選択
	If (xSelectedFlag = False) And (xOptionIdx <> -1) Then
		xOptionTbl(2, 0) = "1"
	End If
	
	'--------------------------------------------------------
	' HTML作成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
	If xOptionIdx <> -1 Then
		For xIdx = 0 To UBound(xOptionTbl, 2)
%>
<option id="<%= xOptionTbl(3, xIdx)%>" value="<%= xOptionTbl(0, xIdx)%>" <%= cfCompareToSelected(xOptionTbl(2, xIdx), "1")%>><%= xOptionTbl(1, xIdx)%></option>
<%
		Next
	End if
%>
