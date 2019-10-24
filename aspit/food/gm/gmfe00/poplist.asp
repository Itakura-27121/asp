<%@ Language=VBScript %> <% Option Explicit %>
<%
'************************************************************************
'*  ファイル名      : poplist.asp
'*  版数            : 001
'*  機能概要        : OB印刷画面を表示
'*  備考            :
'*  更新履歴        : 2007/01/14 Rev6.12.27 新規作成 by 安倍
'************************************************************************
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp" -->
<!--#INCLUDE FILE="../../common/putlog.asp" -->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<title>オーダブック印刷</title>
</head>

<script Language="JavaScript">
<!--
	history.forward();
-->
</script>

<%
	Dim aglngPhase
	Dim aglngScreenPhase
	Dim agstrSessionId
	Dim agstrSakuseiJikan
	Dim aglngKigyoCd
	Dim aglngTenpoCd
	Dim aglngKensakuJyouken		' 検索条件(0:業態 1:店舗)
	Dim aglngKeyCd				' 業態CD or 店舗CD
	Dim aglngHattyuBunruiCd		' 発注分類CD

	Dim agstrTitleTbl()			' ｵｰﾀﾞﾌﾞｯｸﾀｲﾄﾙ
	Dim aglngTitleCnt
	Dim aglngTitleResult

	Dim agstrWMInfoTbl()		' 処理対象発注分類情報
	Dim aglngWMInfoCnt
	Dim aglngWMInfoResult
	Dim aglngWMKeyCd			' 業態CD or 店舗CD
	Dim aglngWMHattyuBunruiCd	' 発注分類CD

	Dim agstrOBInfoTbl()		' OB印刷対象情報
	Dim aglngOBInfoCnt
	Dim aglngOBInfoResult

	Dim aglngTenpoKbn

	Call asMain()

Sub asMain()
	Dim xIdx

	' セッションチェック
	If Not cfSessionChk Then Exit Sub

	aglngPhase = Request("hidPhase")
	aglngScreenPhase = Request("hidScreenPhase")
	agstrSessionId = Session.SessionId
	agstrSakuseiJikan = Request("hidSakuseiJikan")
	aglngKigyoCd = Session("wk_ComCd")
	aglngTenpoCd = Session("wk_BrcCd")
	aglngKensakuJyouken = Request("hidKensakuJyouken")
''	aglngKeyCd = Request("hidKeyCd")
	aglngHattyuBunruiCd = Request("hidHattyuBunruiCd")

''Response.Write "[" & agstrSessionId & "]<br>"
''Response.Write "[" & agstrSakuseiJikan & "]<br>"
''Response.Write "[" & aglngKigyoCd & "]<br>"
''Response.Write "[" & aglngTenpoCd & "]<br>"
''Response.Write "[" & aglngKensakuJyouken & "]<br>"
''Response.Write "[" & aglngKeyCd & "]<br>"
''Response.Write "[" & aglngHattyuBunruiCd & "]<br>"
'' Response.End

	If cfConnectDatabase = False Then
		Exit Sub
	End If

	' ﾀｲﾄﾙ出力一覧を取得
	If afGetTitle = False Then
		Exit Sub
	End If

	' 店舗区分を取得
	If afGetTenpoKbn = False Then
		Exit Sub
	End If

	' 対象となる発注分類情報を取得
	If afGetHattyuBunruiInfo = False Then
		Exit Sub
	End If

	Select Case Request("hidUpFlg")
		Case "1"
			If afUpdateTenpoShiiresaki = False Then
			End If
	End Select

	' 対象仕入先一覧を取得
	If afGetOBInfo = False Then
		Exit Sub
	End If

	' HTML作成
	Call asEditHTML()

	Call cfCloseDatabase()
	Exit Sub
End Sub
%>
<%
Function afGetTitle()
'************************************************************************
'*  関数名      : Function afGetTitle
'*  版数        : 001
'*  機能概要    : OBﾀｲﾄﾙ配列作成
'*  引数        : 無し
'*  戻り値      : True:正常 False:異常
'*  備考        :
'*  更新履歴    : 2007/01/14 6.12.27 新規作成 by 安倍
'************************************************************************
	Dim xSql
	afGetTitle = False

	xSql = "select ﾀｲﾄﾙCD, ﾀｲﾄﾙ略称 from M_ｵｰﾀﾞﾌﾞｯｸﾀｲﾄﾙ "
	xSql = xSql & " where 企業CD = " & aglngKigyoCd
	xSql = xSql & " union select 0, '標準ﾀｲﾄﾙ' from M_ｵｰﾀﾞﾌﾞｯｸﾀｲﾄﾙ "
	xSql = xSql & " order by ﾀｲﾄﾙCD "
	Select Case cfMkArraySearchData(xSql, aglngTitleCnt, agstrTitleTbl, false)
		Case SQL_DATA_NONE
		Case SQL_SUCCESS
		Case Else
			Call csOutputLogTxt(Err.Number, Err.Description & ": [" & xSql & "]", "Error", "gmfe00")
			Call asErrorHTML(99)
			Exit Function
	End Select

	afGetTitle = True
	Exit Function
End Function
%>
<%
Function afGetTenpoKbn()
'************************************************************************
'*  関数名      : Function afGetTenpoKbn
'*  版数        : 001
'*  機能概要    : 店舗区分を取得
'*  引数        : 無し
'*  戻り値      : True:正常 False:異常
'*  備考        :
'*  更新履歴    : 2007/01/14 6.12.27 新規作成 by 安倍
'************************************************************************
	Dim xSql
	afGetTenpoKbn = False

	xSql = "select 店舗区分 from M_店舗 where 企業CD = " & aglngKigyoCd
	xSql = xSql & " and 店舗CD = " & aglngTenpoCd

	Select Case cfGetSearchData(xSql, aglngTenpoKbn, false)
		Case SQL_SUCCESS
		Case Else
			Call csOutputLogTxt(Err.Number, Err.Description & ": [" & xSql & "]", "Error", "gmfe00")
			Call asErrorHTML(99)
			Exit Function
	End Select

	afGetTenpoKbn = True
	Exit Function
End Function
%>
<%
Function afGetHattyuBunruiInfo()
'************************************************************************
'*  関数名      : Function afGetHattyuBunruiInfo
'*  版数        : 001
'*  機能概要    : WM_ｵｰﾀﾞﾌﾞｯｸ作成支援から処理対象発注分類を取得
'*  引数        : 無し
'*  戻り値      : True:正常 False:異常
'*  備考        :
'*  更新履歴    : 2007/01/16 6.12.27 新規作成 by 安倍
'************************************************************************
	Dim xSql
	afGetHattyuBunruiInfo = False

	xSql = "select KEY区分, KEYCD, 発注分類CD "
	xSql = xSql & " from WM_ｵｰﾀﾞﾌﾞｯｸ作成支援 "
	xSql = xSql & " where SESSIONID = '" & agstrSessionId & "' and 作成日時 = '" & agstrSakuseiJikan & "' "
	xSql = xSql & " and 反映区分 > 1 "
	xSql = xSql & " group by KEY区分, KEYCD, 発注分類CD "
	xSql = xSql & " order by KEYCD, 発注分類CD "

	Select Case cfMkArraySearchData(xSql, aglngWMInfoCnt, agstrWMInfoTbl, false)
		Case SQL_DATA_NONE
			Call asErrorHTML(2)
			Exit Function
		Case SQL_SUCCESS
		Case Else
			Call csOutputLogTxt(Err.Number, Err.Description & ": [" & xSql & "]", "Error", "gmfe00")
			Call asErrorHTML(99)
			Exit Function
	End Select

	If aglngWMInfoCnt > 1 Then
		' 複数選択されている場合はKeyCD,発注分類CDともに指定なしで検索
		aglngWMKeyCd = 0
		aglngWMHattyuBunruiCd = 0
	Else
		aglngWMKeyCd = CLng(agstrWMInfoTbl(1, 0))
		aglngWMHattyuBunruiCd = CLng(agstrWMInfoTbl(2, 0))
	End If

	afGetHattyuBunruiInfo = True
	Exit Function
End Function
%>
<%
Function afGetOBInfo()
'************************************************************************
'*  関数名      : Function afGetOBInfo
'*  版数        : 001
'*  機能概要    : OB情報取得
'*  引数        : 無し
'*  戻り値      : True:正常 False:異常
'*  備考        :
'*  更新履歴    : 2007/01/14 6.12.27 新規作成 by 安倍
'************************************************************************
	Dim xSql
	afGetOBInfo = False

	If CStr(aglngKensakuJyouken) = "0" Then
		'業態OB
		xSql = "SELECT VM_企業仕入先.仕入先CD, VM_企業仕入先.仕入先略称" 
		xSql = xSql & ",ISNULL(M_業態ｵｰﾀﾞﾌﾞｯｸ出力WK.OB表改ﾍﾟｰｼﾞ有無,1)" 
		xSql = xSql & ",ISNULL(M_業態ｵｰﾀﾞﾌﾞｯｸ出力WK.OB表出力有無,1)" 
		xSql = xSql & "," & aglngWMKeyCd & " as 業態CD " 
		xSql = xSql & " FROM VM_企業仕入先 LEFT JOIN  " 
		xSql = xSql & " (SELECT * FROM M_業態ｵｰﾀﾞﾌﾞｯｸ出力 WHERE 企業CD=" & aglngKigyoCd & " AND M_業態ｵｰﾀﾞﾌﾞｯｸ出力.業態CD=" & aglngWMKeyCd & " ) M_業態ｵｰﾀﾞﾌﾞｯｸ出力WK " 
		xSql = xSql & " ON M_業態ｵｰﾀﾞﾌﾞｯｸ出力WK.仕入先CD=VM_企業仕入先.仕入先CD" 
		xSql = xSql & " AND M_業態ｵｰﾀﾞﾌﾞｯｸ出力WK.企業CD=VM_企業仕入先.企業CD"
		If CLng(aglngTenpoKbn) <> 1 Then
			'店舗起動
			xSql = xSql & " INNER JOIN M_店舗仕入先選択 ON " 
			xSql = xSql & " VM_企業仕入先.仕入先CD = M_店舗仕入先選択.仕入先CD " 
		    xSql = xSql & " AND VM_企業仕入先.企業CD = M_店舗仕入先選択.企業CD " 
		End If
		xSql = xSql & " WHERE VM_企業仕入先.企業CD = " & aglngKigyoCd
		If CLng(aglngTenpoKbn) <> 1 Then
			'店舗起動
			xSql = xSql & " AND M_店舗仕入先選択.店舗CD = " & aglngWMKeyCd & " "
			xSql = xSql & " ORDER BY M_店舗仕入先選択.優先順位,VM_企業仕入先.仕入先CD"
		Else
			'本部起動
			xSql = xSql & " ORDER BY 1"
		End If
	Else
		'店舗OB
		xSql = "SELECT VM_企業仕入先.仕入先CD, VM_企業仕入先.仕入先略称, " 
		xSql = xSql & " isnull(M_店舗仕入先選択.OB表改ﾍﾟｰｼﾞ有無, 0), isnull(M_店舗仕入先選択.OB表出力有無, 0) "
		xSql = xSql & " FROM VM_企業仕入先"
		If aglngWMKeyCd = 0 Then
			xSql = xSql & " LEFT JOIN"
		Else
			xSql = xSql & " INNER JOIN"
		End If
		xSql = xSql & " (SELECT * FROM M_店舗仕入先選択 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & aglngWMKeyCd & ") M_店舗仕入先選択"
		xSql = xSql & " ON VM_企業仕入先.仕入先CD=M_店舗仕入先選択.仕入先CD " 
		xSql = xSql & " AND VM_企業仕入先.企業CD=M_店舗仕入先選択.企業CD"

		xSql = xSql & " WHERE VM_企業仕入先.企業CD=" & aglngKigyoCd 
		If aglngWMKeyCd = 0 Then		
			xSql = xSql & " UNION SELECT 100000000+WK_配送.店舗CD,'(配送)'+WK_配送.店舗名称"
			xSql = xSql & ",ISNULL(WK_OB出力.OB表改ﾍﾟｰｼﾞ有無,1)"
			xSql = xSql & ",ISNULL(WK_OB出力.OB表出力有無,1)"  
			xSql = xSql & " FROM (SELECT * FROM M_店舗 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗区分=2) WK_配送"
			xSql = xSql & " LEFT JOIN (SELECT * FROM M_配送ｵｰﾀﾞﾌﾞｯｸ指定 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & aglngWMKeyCd & ") WK_OB出力"
			xSql = xSql & " ON WK_配送.企業CD=WK_OB出力.企業CD"
			xSql = xSql & " AND WK_配送.店舗CD=WK_OB出力.配送部門CD"
			xSql = xSql & " WHERE IsNull(WK_配送.店舗CD,0)<>0"
		Else
			xSql = xSql & " AND M_店舗仕入先選択.店舗CD = " & aglngWMKeyCd
			xSql = xSql & " UNION SELECT 100000000+WK_配送.店舗CD,'(配送)'+WK_配送.店舗名称"
			xSql = xSql & ",ISNULL(WK_OB出力.OB表改ﾍﾟｰｼﾞ有無,1)"
			xSql = xSql & ",ISNULL(WK_OB出力.OB表出力有無,1)"
			xSql = xSql & " FROM (SELECT * FROM M_店舗 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & aglngWMKeyCd & " AND 店舗区分<>2) M_店舗"
			xSql = xSql & " LEFT JOIN (SELECT * FROM M_店舗 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗区分=2) WK_配送"
			xSql = xSql & " ON M_店舗.企業CD=WK_配送.企業CD"
			xSql = xSql & " INNER JOIN M_配送店舗設定"
			xSql = xSql & " ON M_配送店舗設定.企業CD=WK_配送.企業CD"
			xSql = xSql & " AND M_配送店舗設定.配送部門CD=WK_配送.店舗CD"
			xSql = xSql & " AND M_配送店舗設定.店舗CD=M_店舗.店舗CD"
			xSql = xSql & " LEFT JOIN (SELECT * FROM M_配送ｵｰﾀﾞﾌﾞｯｸ指定 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & aglngWMKeyCd & ") WK_OB出力"
			xSql = xSql & " ON M_店舗.企業CD=WK_OB出力.企業CD"
			xSql = xSql & " AND M_店舗.店舗CD=WK_OB出力.店舗CD"
			xSql = xSql & " AND WK_配送.店舗CD=WK_OB出力.配送部門CD"
			xSql = xSql & " WHERE M_店舗.店舗区分<>WK_配送.店舗区分"
			xSql = xSql & " UNION SELECT 100000000+WK_配送食材.配送部門CD,'(配送)'+WK_配送.店舗名称"
			xSql = xSql & ",ISNULL(WK_OB出力.OB表改ﾍﾟｰｼﾞ有無,1)"
			xSql = xSql & ",ISNULL(WK_OB出力.OB表出力有無,1)"
			xSql = xSql & " FROM (SELECT 企業CD,配送部門CD FROM M_企業食材 WHERE 企業CD=" & aglngKigyoCd & " AND 配送部門CD<>0 AND 配送部門CD<>" & aglngWMKeyCd
			xSql = xSql & "       GROUP BY 企業CD,配送部門CD) WK_配送食材"
			xSql = xSql & " INNER JOIN (SELECT * FROM M_店舗 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & aglngWMKeyCd & " AND 店舗区分<>2) WK_店舗"
			xSql = xSql & " ON WK_配送食材.企業CD=WK_店舗.企業CD"
			xSql = xSql & " LEFT JOIN (SELECT * FROM M_店舗 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗区分=2) WK_配送"
			xSql = xSql & " ON WK_配送食材.企業CD=WK_配送.企業CD"
			xSql = xSql & " AND WK_配送食材.配送部門CD=WK_配送.店舗CD"
			xSql = xSql & " LEFT JOIN (SELECT * FROM M_配送ｵｰﾀﾞﾌﾞｯｸ指定 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & aglngWMKeyCd & ") WK_OB出力"
			xSql = xSql & " ON WK_店舗.企業CD=WK_OB出力.企業CD"
			xSql = xSql & " AND WK_店舗.店舗CD=WK_OB出力.店舗CD"
			xSql = xSql & " AND WK_配送.店舗CD=WK_OB出力.配送部門CD"
			xSql = xSql & " WHERE IsNull(WK_配送.店舗CD,0)<>0"
		End If
	End If

	Select Case cfMkArraySearchData(xSql, aglngOBInfoCnt, agstrOBInfoTbl, false)
		Case SQL_DATA_NONE
		Case SQL_SUCCESS
		Case Else
			Call csOutputLogTxt(Err.Number, Err.Description & ": [" & xSql & "]", "Error", "gmfe00")
			Call asErrorHTML(99)
			Exit Function
	End Select

	afGetOBInfo = True
	Exit Function
End Function
%>
<%
Function afUpdateTenpoShiiresaki()
'************************************************************************
'*  関数名　　: Function afUpdateTenpoShiiresaki()
'*  版数　　　: 002
'*  機能概要　: 店舗仕入先選択に出力の有無と改ページの有無を更新
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2007/01/18 Rev6.12.27 新規作成 by 安倍
'************************************************************************
	Dim xSql
	Dim xIdx
	Dim xKigyo 
	Dim apintShuturyoku		'出力
	Dim apintKaipage		'改ページ
	Dim apintMeisaiCnt		'明細件数
	Dim xErrDisp

	'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
	On Error Resume Next
	afUpdateTenpoShiiresaki=false

	'明細件数セット
	apintMeisaiCnt = cint(Request("hidMeisaiCnt"))
	xKigyo=aglngKigyoCd

	objConn.BeginTrans
	For xIdx = 0 To apintMeisaiCnt
		If (Request("chkShuturyoku" & xIdx)="") Then
			apintShuturyoku = 0
		Else
			apintShuturyoku = 1
		End If
		
		If (Request("chkKaipage" & xIdx)="") Then
			apintKaipage = 0
		Else
			apintKaipage = 1
		End If
		
		If CInt(aglngKensakuJyouken) = 0 Then
			'業態OB
			xSql = "delete from M_業態ｵｰﾀﾞﾌﾞｯｸ出力"
			xSql = xSql & " where 企業CD = " & xKigyo & " and 業態CD = " & aglngWMKeyCd
''			xSql = xSql & " where 企業CD = " & xKigyo & " and 業態CD = " & aglngKeyCd
			xSql = xSql & "   and 仕入先CD = " & Request("hidShiiresakiCd" & xIdx)

			objconn.execute xSql
			If Err.number <> 0 Then
				xErrDisp = Err.Description
				objConn.RollbackTrans

				Call csOutputLogTxt(Err.Number, xErrDisp & ": [" & xSql & "]", "Error", "gmfe00")
				Call asErrorHTML(3)
				Exit Function
			End If

			xSql = "insert into M_業態ｵｰﾀﾞﾌﾞｯｸ出力 (企業CD,業態CD,仕入先CD,OB表改ﾍﾟｰｼﾞ有無,OB表出力有無,ﾕｰｻﾞID,更新日付) "
			xSql = xSql & " values "
			xSql = xSql & " (" & xKigyo
			xSql = xSql & "," & aglngWMKeyCd
''			xSql = xSql & "," & aglngKeyCd
			xSql = xSql & "," & Request("hidShiiresakiCd" & xIdx)
			xSql = xSql & "," & apintKaipage
			xSql = xSql & "," & apintShuturyoku
			xSql = xSql & ",'" & Session("LogonID") & "'"
			xSql = xSql & ",'" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "')"
				
			objConn.Execute xSql
			If Err.number <> 0 Then
				xErrDisp = Err.Description
				objConn.RollbackTrans

				Call csOutputLogTxt(Err.Number, xErrDisp & ": [" & xSql & "]", "Error", "gmfe00")
				Call asErrorHTML(3)
				Exit Function
			End If
		Else
			'店舗OB
			If CCur(Request("hidShiiresakiCd" & xIdx)) > 100000000 Then
				'配送部門
				xSql = "delete from M_配送ｵｰﾀﾞﾌﾞｯｸ指定 "
				xSql = xSql & " where 企業CD = " & xKigyo & " and 店舗CD = " & aglngWMKeyCd
''				xSql = xSql & " where 企業CD = " & xKigyo & " and 店舗CD = " & aglngKeyCd
				xSql = xSql & "   and 配送部門CD = " & CCur(Right(Request("hidShiiresakiCd" & xIdx),7))

				objConn.Execute xSql
				If Err.number <> 0 Then
					xErrDisp = Err.Description
					objConn.RollbackTrans

					Call csOutputLogTxt(Err.Number, xErrDisp & ": [" & xSql & "]", "Error", "gmfe00")
					Call asErrorHTML(3)
					Exit Function
				End If

				xSql = "insert into M_配送ｵｰﾀﾞﾌﾞｯｸ指定 (企業CD,店舗CD,配送部門CD,OB表改ﾍﾟｰｼﾞ有無,OB表出力有無,ﾕｰｻﾞID,更新日付) "
				xSql = xSql & " values "
				xSql = xSql & " (" & xKigyo
				xSql = xSql & "," & aglngWMKeyCd
''				xSql = xSql & "," & aglngKeyCd
				xSql = xSql & "," & CCur(Right(Request("hidShiiresakiCd" & xIdx),7))
				xSql = xSql & "," & apintKaipage
				xSql = xSql & "," & apintShuturyoku
				xSql = xSql & ",'" & Session("LogonID") & "'"
				xSql = xSql & ",'" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "')"
				
				objConn.Execute xSql
				If Err.Number <> 0 Then
					xErrDisp = Err.Description
					objConn.RollbackTrans

					Call csOutputLogTxt(Err.Number, xErrDisp & ": [" & xSql & "]", "Error", "gmfe00")
					Call asErrorHTML(3)
					Exit Function
				End If
			Else
				'仕入先
				If CLng(aglngTenpoCd)=0 Then
					xSql = "delete from M_店舗仕入先選択"
					xSql = xSql & " where 企業CD=" & xKigyo & " and 店舗CD=" & aglngTenpoCd
					xSql = xSql & "   and 仕入先CD=" & Request("hidShiiresakiCd" & xIdx)

					objconn.execute xSql

					xSql = "insert into M_店舗仕入先選択 (企業CD,店舗CD,仕入先CD,OB表改ﾍﾟｰｼﾞ有無,OB表出力有無,ﾕｰｻﾞID,更新日付)"
					xSql = xSql & " values "
					xSql = xSql & " (" & xKigyo
					xSql = xSql & "," & aglngTenpoCd
					xSql = xSql & "," & Request("hidShiiresakiCd" & xIdx)
					xSql = xSql & "," & apintKaipage
					xSql = xSql & "," & apintShuturyoku
					xSql = xSql & ",'" & Session("LogonID") & "'"
					xSql = xSql & ",'" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "')"
				
					objConn.Execute xSql
					If Err.number <> 0 Then
						xErrDisp = Err.Description
						objConn.RollbackTrans

						Call csOutputLogTxt(Err.Number, xErrDisp & ": [" & xSql & "]", "Error", "gmfe00")
						Call asErrorHTML(3)
						Exit Function
					End If
				Else
					xSql = "update M_店舗仕入先選択 set "
					xSql = xSql & " OB表改ﾍﾟｰｼﾞ有無=" & apintKaipage
					xSql = xSql & ",OB表出力有無=" & apintShuturyoku
					xSql = xSql & ",ﾕｰｻﾞID='" & Session("LogonID") & "'"
					xSql = xSql & ",更新日付='" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "'"
					xSql = xSql & " where 企業CD=" & xKigyo & " and 店舗CD=" & aglngWMKeyCd
''					xSql = xSql & " where 企業CD=" & xKigyo & " and 店舗CD=" & aglngKeyCd
					xSql = xSql & "   and 仕入先CD=" & Request("hidShiiresakiCd" & xIdx)
				
					objConn.Execute xSql
					If Err.Number <> 0 Then
						xErrDisp = Err.Description
						objConn.RollbackTrans

						Call csOutputLogTxt(Err.Number, xErrDisp & ": [" & xSql & "]", "Error", "gmfe00")
						Call asErrorHTML(3)
						Exit Function
					End If

				End If
			End If 
		End If
	Next

	objConn.CommitTrans
	afUpdateTenpoShiiresaki=true
end function
%>
<%
Sub asEditHTML()
'************************************************************************
'*  関数名      : Sub asEditHTML
'*  版数        : 001
'*  機能概要    : HTML作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2007/01/14 6.12.27 新規作成 by 安倍
'************************************************************************
	Dim xIdx
	Dim xChecked

	Call csGetCookie()
	Call csSetCookie()
%>
<script language="JavaScript">
<!--//
function afCheckSentaku() {
	var	apIdx;

	for(apIdx = 0 ; apIdx < frmPopPrint.elements.length ; apIdx++) {
		alert(frmPopPrint.elements[apIdx].name);
	}
}

var Win;
function afPreview(apVal) {
	var	apIdx;

	asSetCookie();
	frmRpt.action = "crw.asp?hidPhase=<%=Request("hidPhase")%>&hidPage=" + csGetCookie("hidPage") + "&hidDate=" + csGetCookie("hidDate") + "&hidTime=" + csGetCookie("hidTime") + "&xFlg=2";
	frmRpt.target = "RptFrame"
	frmRpt.hidHakkoKbn.value = apVal;
	for(apIdx = 0 ; apIdx < 3 ; apIdx++) {
		if(frmPopPrint.rdoCodePrn[apIdx].checked == true) {
			frmRpt.hidCodePrn2.value = apIdx + 1;
			break;
		}
	}
	Win = window.open("","RptFrame","width=800,height=600,toolbar=no,menubar=no,scrollbars=no,status=no,location=no,resizable=yes");
//
	frmRpt.selTitleList.value = frmPopPrint.selTitleList.value;

	if(frmPopPrint.rdoSize[0].checked == true) {
		frmRpt.rdoSize.value = "A4";
	} else {
		frmRpt.rdoSize.value = "B4";
	}
	frmPopPrint.hidUpFlg.value = 1;
	frmPopPrint.submit();
//
	frmRpt.submit();
	return true;
}
function asSetCookie() {
	var apIdx;
	// コード出力選択状態をCookieに保存
	for(apIdx = 0 ; apIdx < 3 ; apIdx++) {
		if(frmPopPrint.rdoCodePrn[apIdx].checked == true) {
			csSetCookie("DefaultCodePrn", frmPopPrint.rdoCodePrn[apIdx].value);
			break;
		}
	}
	// フォーマット選択状態をCookieに保存
	for(apIdx = 0 ; apIdx < 2 ; apIdx++) {
		if(frmPopPrint.rdoSize[apIdx].checked == true) {
			csSetCookie("DefaultSize", frmPopPrint.rdoSize[apIdx].value);
			break;
		}
	}
	// OBタイトルリスト選択状態をCookieに保存
	csSetCookie("DefaultTitle", frmPopPrint.selTitleList.value);

	return true;
}
function asGetCookie() {
	var apTemp;

	apTemp = csGetCookie("DefaultCodePrn");
	if(apTemp == "") {apTemp = 0;};
	frmPopPrint.rdoCodePrn[apTemp].checked = true;
	if(apTemp == 1) {
		//業者食材選択時はプレビューボタン押下不可
		document.frmPopPrint.btnPreview.disabled=true;
	}
	apTemp = csGetCookie("DefaultSize");
	if(apTemp == "") {apTemp = 0;};
	frmPopPrint.rdoSize[apTemp].checked = true;

	apTemp = csGetCookie("DefaultTitle");
	if(apTemp == "") {apTemp = 0;};
	frmPopPrint.selTitleList.value = apTemp;

	return true;
}
function afDisable(xFlg) {

	if(xFlg == 0) {
		document.frmPopPrint.btnPreview.disabled=false;
	}else{
		//業者食材選択時はプレビューボタン押下不可
		document.frmPopPrint.btnPreview.disabled=true;
	}

	return true;
}

//-->
</script>
<body onload="asGetCookie();">
	<p></p>
	<form name="frmPopPrint" action="" method="post" target="">
	<div style="" id="topLayer">
	<table width="700px" align="center" border="1" cellspacing="1" cellpadding="1"
			bordercolor="<%= MASTER_TABLE_BORDERCOLOR %>"
			bordercolordark="<%= MASTER_TABLE_BORDERCOLORDARK %>"
			bordercolorlight="<%= MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr height="23px">
			<td align="left" width="80px" nowrap bgcolor="<%=MASTER_TABLE_TITLE%>"><font color="white">ｺｰﾄﾞ出力</font></td>
			<td align="left" width="500px" nowrap bgcolor="<%=MASTER_TABLE_FIELD%>">
				<input type="radio" name="rdoCodePrn" value="0" checked onclick="afDisable(0);">なし
				<input type="radio" name="rdoCodePrn" value="1" onclick="afDisable(1);">業者食材
				<input type="radio" name="rdoCodePrn" value="2" onclick="afDisable(0);">企業食材
			</td>
			<td align="center" width="120px" nowrap bgcolor="<%=MASTER_TABLE_FIELD%>">
				<input type="button" name="btnPreview" style="width:100%;" value="プレビュー" onclick="afPreview(1);">
			</td>
		</tr>
		<tr height="23px">
			<td align="left" width="80px" nowrap bgcolor="<%=MASTER_TABLE_TITLE%>"><font color="white">ﾌｫｰﾏｯﾄ</font></td>
			<td align="left" width="500px" nowrap bgcolor="<%=MASTER_TABLE_FIELD%>">
				<input type="radio" name="rdoSize" value="0" checked onclick="">A4縦
				<input type="radio" name="rdoSize" value="1" onclick="">B4横
			</td>
			<td align="center" width="120px" nowrap bgcolor="<%=MASTER_TABLE_FIELD%>">
				<input type="button" name="btnSPreview" style="width:100%;" value="仕入先ﾌﾟﾚﾋﾞｭｰ" onclick="afPreview(0);">
			</td>
		</tr>
		<tr height="23px">
			<td align="left" width="80px" nowrap bgcolor="<%=MASTER_TABLE_TITLE%>"><font color="white">ﾀｲﾄﾙ出力</font></td>
			<td align="left" width="500px" nowrap bgcolor="<%=MASTER_TABLE_FIELD%>">
				<select name="selTitleList" style="width:100%;">
<%	For xIdx = 0 To aglngTitleCnt - 1 %>
					<option value="<%=agstrTitleTbl(0, xIdx)%>"><%=agstrTitleTbl(1, xIdx)%></option>
<%	Next %>
				</select>
			</td>
			<td align="center" width="120px" nowrap bgcolor="<%=MASTER_TABLE_FIELD%>">
				<input type="button" name="btnClose" style="width:100%;" value="閉じる" onclick="window.close();">
			</td>
		</tr>
	</table>
	</div>
	<p></p>
	<table height="5px" border="0" cellspacing="1" cellpadding="1"><td></td></table>
	<div style="position:absolute; width:100%; height:75%; overflow:auto;" id="btmLayer">
	<table width="400px" align="center" border="1" cellspacing="1" cellpadding="1"
			bordercolor="<%= MASTER_TABLE_BORDERCOLOR %>"
			bordercolordark="<%= MASTER_TABLE_BORDERCOLORDARK %>"
			bordercolorlight="<%= MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr height="23px">
			<td width="400px" align="center" nowrap bgcolor="<%=MASTER_TABLE_TITLE%>">
				<font color="white">件数 ： <strong><%= aglngOBInfoCnt %></strong>件</font>
			</td>
		</tr>
	</table>
	<table width="700px" align="center" border="1" cellspacing="1" cellpadding="1"
			bordercolor="<%= MASTER_TABLE_BORDERCOLOR %>"
			bordercolordark="<%= MASTER_TABLE_BORDERCOLORDARK %>"
			bordercolorlight="<%= MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr height="23px" bgcolor="<%=MASTER_TABLE_TITLE%>">
			<td width="600px" align="center" nowrap><font color="white">仕入先名</font></td>
			<td width="50px" align="center" nowrap><font color="white">出力有</font></td>
			<td width="50px" align="center" nowrap><font color="white">改頁有</font></td>
		</tr>
<%	For xIdx = 0 To aglngOBInfoCnt - 1 %>
		<tr height="23px" bgcolor="<%=MASTER_TABLE_FIELD%>">
			<!-- 仕入先名 -->
			<td width="600px" align="left" nowrap><%=agstrOBInfoTbl(1, xIdx)%>
				<input type="hidden" name="hidShiiresakiCd<%=xIdx%>" value="<%=agstrOBInfoTbl(0, xIdx)%>">
			</td>
			<!-- OB出力有 -->
<%	If CStr(agstrOBInfoTbl(3, xIdx)) = "1" Then %>
<%		xChecked = "checked" %>
<%	Else %>
<%		xChecked = "" %>
<%	End If %>
			<td width="50px" align="center" nowrap>
				<input type="checkbox" name="chkShuturyoku<%=xIdx%>" value="1" <%=xChecked%> onclick="">
			</td>
			<!-- OB改ﾍﾟｰｼﾞ有 -->
<%	If CStr(agstrOBInfoTbl(2, xIdx)) = "1" Then %>
<%		xChecked = "checked" %>
<%	Else %>
<%		xChecked = "" %>
<%	End If %>
			<td width="50px" align="center" nowrap>
				<input type="checkbox" name="chkKaipage<%=xIdx%>" value="1" <%=xChecked%> onclick="">
			</td>
		</tr>
<%	Next %>
	</table>
	</div>
		<input type="hidden" name="hidScreenPhase" value="<%=Request("hidScreenPhase")%>">
		<input type="hidden" name="hidPhase" value="<%=aglngPhase%>">
		<input type="hidden" name="hidSakuseiJikan" value="<%=Request("hidSakuseiJikan")%>">
		<input type="hidden" name="hidKensakuJyouken" value="<%=Request("hidKensakuJyouken")%>">
		<input type="hidden" name="hidKeyCd" value="<%=Request("hidKeyCd")%>">
		<input type="hidden" name="hidHattyuBunruiCd" value="<%=Request("hidHattyuBunruiCd")%>">
		<input type="hidden" name="hidMeisaiCnt" value="<%=aglngOBInfoCnt - 1%>">
		<input type="hidden" name="hidUpFlg" value="<%=Request("hidUpFlg")%>">
	</form>
	<form name="frmRpt" method="post" action="crw.asp" target="" >
		<input type="hidden" name="hidScreenPhase" value="<%=aglngScreenPhase%>">
		<input type="hidden" name="hidPhase" value="<%=aglngPhase%>">
		<input type="hidden" name="hidSessionId" value="<%=agstrSessionId%>">
		<input type="hidden" name="hidKigyoCd" value="<%=aglngKigyoCd%>">
		<input type="hidden" name="hidTenpoList" value="<%=aglngWMKeyCd%>">
		<input type="hidden" name="hidHakkoKbn">
		<input type="hidden" name="hidTenpoKbn">
		<input type="hidden" name="hidMeisai" value="<%=aglngWMHattyuBunruiCd%>">
		<input type="hidden" name="hidMeisaiCnt" value="<%=aglngOBInfoCnt - 1%>">
		<input type="hidden" name="hidKigyoNm">
		<input type="hidden" name="hidJyoken" value="<%=aglngKensakuJyouken + 1%>">
		<input type="hidden" name="hidCodePrn2">
		<input type="hidden" name="selTitleList">
		<input type="hidden" name="rdoSize">
	</form>
</body>
</html>
<%
	Exit Sub
End Sub
%>
<%
Sub asErrorHTML(apVal)
'************************************************************************
'*  関数名      : Sub asErrorHTML
'*  版数        : 001
'*  機能概要    : エラー画面表示
'*  引数        : apVal
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/12/26 6.12.27 新規作成 by 安倍
'************************************************************************
	Dim xMsg

	Select Case apVal
		Case 1
			xMsg = "ｵｰﾀﾞﾌﾞｯｸﾀｲﾄﾙに登録がありません"
		Case 2
			xMsg = "発注分類が選択されていません"
		Case 3
		Case Else
			xMsg = "処理がタイムアウトになりました<br>時間を置いて再度実行してください"
	End Select
%>
<body>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
		<tr>
			<td nowrap align="center">
			<center>
				<p align="center"><font color="red"><strong><%= xMsg %></strong></font></p>
				<br>
				<input type="button" name="btnClose" value="閉じる" style="width:80px;" onclick="window.close();">
			</center>
			</td>
		</tr>
<!--		<tr>
			<td nowrap align="center"><center>
				<input type="button" name="btnClose" value="閉じる" onclick="window.close();">
			</center></td>
		</tr>
-->	</table>
</body>
</html>

<%
	Exit Sub
End Sub
%>

