<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名  : download.asp
'*  機能概要    : ダウンロード実行
'*  備考        :
'*  更新履歴    : 2009/11/24 Rev 9.11.24 新規作成  by Seike
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No7 by 吉村
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp"-->
<!--#INCLUDE FILE="./apcommon.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">
<title>在庫実績ダウンロードデータ作成中</title>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
	
function ajDisable()
{
	parent.opener.frmDL.btnDL[0].disabled=false;
	parent.opener.frmDL.btnDL[1].disabled=false;
}
//-->
</script>
</head>

<%
'グローバルSession変数定義
Dim aplngKigyoCd				'所属企業コード
Dim apstrSession				'SESSIONID
Dim apintComType				'ComType(ログイン情報 3:本部,4:店舗)
'グローバルRequest変数定義
Dim apintPhase					'フェイズ
Dim apstrWkTime					'作成日時
Dim apstrCsvNm					'DLファイル名

'グローバル変数定義
Dim aplngTenpoCd				'所属店舗コード
Dim apstrKoumoku()				'DL項目

Dim aplngDLFlg					'ダウンロードﾊﾟﾀｰﾝ更新ﾌﾗｸﾞ(1:登録無し それ以外:登録)
Dim apstrDLPatternNM			'DLﾊﾟﾀｰﾝ名
Dim aplngSKigyo					' 集計_企業
Dim aplngSTiku					' 集計_地区
Dim aplngSGyotai				' 集計_業態
Dim aplngSTenpo					' 集計_店舗
Dim aplngSBumon					' 集計_部門
Dim aplngSHiduke				' 集計_日付
Dim aplngSDBunrui				' 集計_大分類
Dim aplngSCBunrui				' 集計_中分類
Dim aplngSSyokuzai				' 集計_食材

Dim xField()
	
	Call asMain()
	
Sub asMain()
'************************************************************************
'*  関数名      : Sub asMain()
'*  版数        : 001
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2009/11/24 Ver 001 版数を001とする by Seike
'************************************************************************
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ １．セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ２．Session/Request変数取得
	aplngKigyoCd=Session("WK_ComCD")
	apstrSession=Session.SessionID
	apintComType=Session("Wk_ComType")
	apintPhase=Request("hidPhase")
	apstrWkTime=Request("hidWkTime")
	apstrCsvNm=Replace(Replace(Request("txtDLName"),"'",""),"""","")
	If apstrCsvNm="" Then
		apstrCsvNm="在庫実績F"
	End If
	aplngDLFlg = Request("hidDLTouroku")
	apstrDLPatternNM = Request("txtDLPattern")

	' 集計ﾊﾟﾀｰﾝを取得
	aplngSKigyo = Request("chkSoshikiK")
	'▼企業▼
	If aplngSKigyo = "" Then
		aplngSKigyo = 0
	Else
		aplngSKigyo = 1
	End If
	'▼地区▼
	aplngSTiku = Request("chkSoshikiC")
	If aplngSTiku = "" Then
		aplngSTiku = 0
	Else
		aplngSTiku = 1
	End If
	'▼業態▼
	aplngSGyotai = Request("chkSoshikiG")
	If aplngSGyotai = "" Then
		aplngSGyotai = 0
	Else
		aplngSGyotai = 1
	End If
	'▼店舗▼
	aplngSTenpo = Request("chkSoshikiT")
	If aplngSTenpo = "" Then
		aplngSTenpo = 0
	Else
		aplngSTenpo = 1
	End If
	'▼部門▼
	aplngSBumon = Request("chkSoshikiB")
	If aplngSBumon = "" Then
		aplngSBumon = 0
	Else
		aplngSBumon = 1
	End If
	'▼日付▼
	aplngSHiduke = Request("chkDenpyoH")
	If aplngSHiduke = "" Then
		aplngSHiduke = 0
	Else
		aplngSHiduke = 1
	End If
	'▼大分類▼
	aplngSDBunrui = Request("chkSyokuzaiD")
	If aplngSDBunrui = "" Then
		aplngSDBunrui = 0
	Else
		aplngSDBunrui = 1
	End If
	'▼中分類▼
	aplngSCBunrui = Request("chkSyokuzaiC")
	If aplngSCBunrui = "" Then
		aplngSCBunrui = 0
	Else
		aplngSCBunrui = 1
	End If
	'▼食材▼
	aplngSSyokuzai = Request("chkSyokuzaiS")
	If aplngSSyokuzai = "" Then
		aplngSSyokuzai = 0
	Else
		aplngSSyokuzai = 1
	End If

	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ３．DB接続
	If Not(cfConnectDatabase) Then
		Call asErrorHTML(99)
		Exit Sub
	End If
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ４．フェイズ毎主処理
	Select Case CInt(apintPhase)
	Case 1
		'DL開始：SQL作成⇒exe開始⇒ファイル作成待ち
		If Not(asMakeDLSQL()) Then
			Call cfCloseDatabase
			Exit Sub
		End If
		' ダウンロードパターン更新
		If CStr(Session("ComType")) <> "1" And CStr(aplngDLFlg) = "0" Then
			' 管理者以外のユーザのみ登録更新が可能
			objConn.BeginTrans
			If afUpdateDLPattern = False Then
				objConn.RollbackTrans
				Call asErrorHTML(99)
				Exit Sub
			End If
			objConn.CommitTrans
		End If
		If Not(afExeKick()) Then
			Call cfCloseDatabase
			Exit Sub
		End If
		Call asLoopHTML
	Case 2
		'exe処理が終了待ち合わせ
		If Not(afChkFile()) Then
			Call cfCloseDatabase
			Exit Sub
		End If
	Case 3
		'CABファイルのダウンロード
		If Not(afCSVDL()) Then
			Call cfCloseDatabase
			Exit Sub
		End If
	End Select
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ９９．DB接続解除
	Call cfCloseDatabase

End Sub


Function asMakeDLSQL
'************************************************************************
'*  関数名      : Function asMakeDLSQL()
'*  版数        : 001
'*  機能概要    : ダウンロードファイル生成用SQL文の作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2009/11/24 Ver 001 版数を001とする  by Seike
'************************************************************************
Dim xResultFlg
Dim xCnt
Dim xSum
Dim	xIdx		'ｶｳﾝﾀ
Dim aglngDataCnt
Dim agstrTblData()
Dim xSql
Dim xSelect
Dim xWhere
Dim xGroup
Dim xLoopCnt
Dim xAvg
Dim xFlg
Dim xDLKoumoku
Dim xBumon

On Error Resume Next
	
	asMakeDLSQL=False
	
	apstrWkTime=Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ １．フィールド名取得
	xSql	=	" SELECT dbo.syscolumns.name,dbo.syscolumns.colorder "
	xSql	=	xSql	&	" FROM dbo.sysobjects LEFT JOIN dbo.syscolumns ON "
	xSql	=	xSql	&	" dbo.sysobjects.id=dbo.syscolumns.id "
	xSql	=	xSql	&	" WHERE dbo.sysobjects.name= 'VZ_在庫実績DL' "
	xSql	=	xSql	&	" AND dbo.syscolumns.colorder IN (" & Request("chkKoumoku") & ") "
	xSql	=	xSql	&	" ORDER BY dbo.syscolumns.colorder "
	
	'検索データの取得
	'Call asHTMLDEBUGtextarea("フィールド名取得<br>", xSql, 100, 5, False)

	xResultFlg = cfMkArraySearchData(xSql,xCnt,xField,False)
	If xResultFlg <> SQL_SUCCESS Then
		Exit Function
	End If
	xSum = Split(Request("hidSum"),",")
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ２．SQL文作成
	xSelect = ""
	xGroup = ""
	xIdx = 0
	
	'@@@@@@@@@@@@@ 2-1．SELECT対象項目、GROUP BY対象項目
	Do until xIdx > xCnt - 1
		If xSelect <> "" Then
			xSelect = xSelect & ","
		End If
		xFlg=0
		If Request("hidSum")<>"" Then
			For xLoopCnt=0 to ubound(xSum)
				If CInt(xSum(xLoopCnt))=CInt(xField(1,xIdx)) Then
				'集計項目
					xSelect = xSelect & "SUM(" & xField(0,xIdx) & ")"
					xFlg=1
					Exit For
				End If
			Next
		End If
		If xFlg<>1 Then
			xSelect = xSelect & xField(0,xIdx)
			If xGroup <> "" Then
				xGroup= xGroup & ","
			End If
			xGroup = xGroup & xField(0,xIdx)
		End If
		xDLKoumoku= xDLKoumoku & "," & xField(0,xIdx)
		xIdx = xIdx + 1
	loop
	
	If xGroup<>"" Then
		xGroup = " GROUP BY " & xGroup 
	End If
	
	'@@@@@@@@@@@@@ 2-2．WHERE検索条件
	
	'年月
	xWhere = "年月" & ">='" & request("hidFromDate") & "'"
	xWhere = xWhere & " AND " & "年月" & "<='" & request("hidToDate") & "'"
	'地区
	If left(request("selChiku"),8)<>"NOSELECT" Then
		xWhere = xWhere &  " AND 地区CD IN (" & request("selChiku") & ")"
	End If
	'業態
	If left(request("selGyotai"),8)<>"NOSELECT" Then
		xWhere = xWhere &  " AND 業態CD IN (" & request("selGyotai") & ")"
	End If
	'店舗
	If left(request("selTenpo"),8)<>"NOSELECT" Then
		xWhere = xWhere &  " AND 店舗CD IN (" & request("selTenpo") & ")"
	End If
	'部門
	If left(request("selBumon"),8)<>"NOSELECT" Then
		xBumon = Split(Request("selBumon"),",")
		xWhere = xWhere &  " AND LEFT('000'+CONVERT(VARCHAR,部門CD),4) + 部門名称 IN ("
		For xIdx=0 to ubound(xBumon)
			If xIdx<>0 Then
				xWhere = xWhere & ","
			End If
			xWhere = xWhere & "'" & Trim(xBumon(xIdx)) & "'"
		Next
		xWhere = xWhere & ")"
	End If
	
	'分類CD
	If left(request("selDBunrui"),8)<>"NOSELECT" Then
		xWhere = xWhere &  " AND CONVERT(varchar,大分類CD) IN (" & request("selDBunrui") & ")"
	End If
	'食材CDFrom
	If request("txtSyokuFrom")<>"" Then
		xWhere = xWhere &  " AND 企業食材CD >='" & request("txtSyokuFrom") & "'"
	End If
	'食材CDTo
	If request("txtSyokuTo")<>"" Then
		xWhere = xWhere &  " AND 企業食材CD <='" & request("txtSyokuTo") & "'"
	End If
	'食材名称
	If request("txtSyokuNm")<>"" Then
		xWhere = xWhere &  " AND 企業食材名称 LIKE '%" & request("txtSyokuNm") & "%'"
	End If
	
	'@@@@@@@@@@@@@ 2-3．SQL構築
	'Call asHTMLDEBUGtextarea("<hr>企業CD<br>", "Request(""selKigyo"")=" & Request("selKigyo"), 100, 2, False)
	If Request("selKigyo") = "" or Request("selKigyo") = CStr(aplngKigyoCd) Then
		'自社（既存動作）
		xSql = "SELECT " & xSelect & " FROM VZ_在庫実績DL"
		xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd & " AND " & xWhere
		xSql = xSql & xGroup
	ElseIf Request("selKigyo") = "NOSELECT" Then
		'自社＋FCジー企業
		xSql = "SELECT " & xSelect & " FROM VZ_在庫実績DL"
		xSql = xSql & " INNER JOIN"
		xSql = xSql & " (SELECT 企業CD AS W_店舗_企業CD,店舗CD AS W_店舗_店舗CD FROM M_店舗"
		xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd & " OR FCｻﾞｰ企業CD=" & aplngKigyoCd
		xSql = xSql & ") AS W_店舗"
		xSql = xSql & " ON W_店舗_企業CD=VZ_在庫実績DL.企業CD AND W_店舗_店舗CD=VZ_在庫実績DL.店舗CD"
		xSql = xSql & " WHERE " & xWhere
		xSql = xSql & xGroup
	Else
		'FCジー企業指定
		xSql = "SELECT " & xSelect & " FROM VZ_在庫実績DL"
		xSql = xSql & " INNER JOIN"
		xSql = xSql & " (SELECT 企業CD AS W_店舗_企業CD,店舗CD AS W_店舗_店舗CD FROM M_店舗"
		xSql = xSql & " WHERE (企業CD=" & Request("selKigyo") & " AND FCｻﾞｰ企業CD=" & aplngKigyoCd & ")"
		xSql = xSql & ") AS W_店舗"
		xSql = xSql & " ON W_店舗_企業CD=VZ_在庫実績DL.企業CD AND W_店舗_店舗CD=VZ_在庫実績DL.店舗CD"
		xSql = xSql & " WHERE 企業CD=" & Request("selKigyo") & " AND " & xWhere
		xSql = xSql & xGroup
	End If
	'@@@@@@@@@@@@@ 2-4．"'"をエスケープのため"$"に置換(実行exeで戻す)
	xSql = replace(xSql,"'","$")
	'Call asHTMLDEBUGtextarea("<hr>VS_仕入実績DLの検索<br>", xSql, 100, 11, False)
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ３．WM_CSVﾀﾞｳﾝﾛｰﾄﾞへの格納
	xStr = "INSERT INTO WM_CSVﾀﾞｳﾝﾛｰﾄﾞ " & _
		   "(SESSIONID,作成日時,SQL文,企業CD,処理ﾌﾗｸﾞ,ﾃｰﾌﾞﾙ名称,選択項目) VALUES " & _
		   "('" & apstrSession & "','" & apstrWkTime & "','" & xSql & "'" & _
		   "," & aplngKigyoCd & ",0,'" & apstrCsvNm & "','" & mid(xDLKoumoku,2) & "')"
	
	'Call asHTMLDEBUGtextarea("<hr>WM_CSVﾀﾞｳﾝﾛｰﾄﾞに格納<br>", xStr, 100, 14, True)
	objConn.execute xStr
	
	If err<>0 Then
		Call csOutputLogTxt(Err.Number, "asMakeDLSQL(download.asp) " & Err.Description & "：" & xSql, "Error", "GGF350")
		Call asErrorHTML(99)
		Exit Function
	End If
	
	asMakeDLSQL=True
	
End Function

Function afUpdateDLPattern()
'************************************************************************
'*  関数名      : Function afUpdateDLPattern()
'*  版数        : 001
'*  機能概要    : ダウンロードパターン更新
'*  引数        : 無し
'*  戻り値      : True:正常 False:異常
'*  備考        :
'*  更新履歴    : 2009/11/24 Rev9.11.24 新規作成 by Seike
'************************************************************************
	Dim xSql
	Dim xTemp()
	Dim xTempCnt
	Dim xMaxId
	Dim xIdx

	afUpdateDLPattern = False

	' ﾊﾟﾀｰﾝIDの最大値から次のIDを求める
	xSql = "select max(ﾊﾟﾀｰﾝID) from M_在庫実績集計ﾊﾟﾀｰﾝ管理 "
	xSql = xSql & " where 企業CD = " & aplngKigyoCd
	xSql = xSql & " and 更新ﾕｰｻﾞID = '" & Session("LogonID") & "' "
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTemp, false)
		Case SQL_SUCCESS
			If xTemp(0, 0) = "" Or IsNull(xTemp(0, 0)) Then
				xMaxId = 1
			Else
				xMaxId = CLng(xTemp(0, 0)) + 1
			End If
		Case Else
			Call csOutputLogTxt(Err.Number, "afUpdateDLPattern(download.asp) " & Err.Description & "：" & xSql, "Error", "GGF350")
			Exit Function
	End Select

	' ダウンロードを行おうとしているパターンが既に登録されていないか調べる
	xSql = "select ﾊﾟﾀｰﾝID from M_在庫実績集計ﾊﾟﾀｰﾝ管理 "
	xSql = xSql & " where 企業CD = " & aplngKigyoCd
	xSql = xSql & " and 更新ﾕｰｻﾞID = '" & Session("LogonID") & "' "
	xSql = xSql & " and ﾊﾟﾀｰﾝ名称 = '" & apstrDLPatternNM & "' "
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTemp, false)
		Case SQL_SUCCESS
			' 既に登録があるので更新処理実行
			xMaxId = xTemp(0, 0)

			xSql = "delete from M_在庫実績集計ﾊﾟﾀｰﾝ管理 "
			xSql = xSql & " where 企業CD = " & aplngKigyoCd
			xSql = xSql & " and 更新ﾕｰｻﾞID = '" & Session("LogonID") & "' "
			xSql = xSql & " and ﾊﾟﾀｰﾝID = " & xMaxId
			xSql = xSql & " and ﾊﾟﾀｰﾝ名称 = '" & apstrDLPatternNM & "' "
			objConn.Execute xSql
			If Err <> 0 Then
				Call csOutputLogTxt(Err.Number, "afUpdateDLPattern(download.asp) " & Err.Description & "：" & xSql, "Error", "GGF350")
				Exit Function
			End If

			xSql = "delete from M_在庫実績DLﾊﾟﾀｰﾝ管理 "
			xSql = xSql & " where 企業CD = " & aplngKigyoCd
			xSql = xSql & " and 更新ﾕｰｻﾞID = '" & Session("LogonID") & "' "
			xSql = xSql & " and ﾊﾟﾀｰﾝID = " & xMaxId
			objConn.Execute xSql
			If Err <> 0 Then
				Call csOutputLogTxt(Err.Number, "afUpdateDLPattern(download.asp) " & Err.Description & "：" & xSql, "Error", "GGF350")
				Exit Function
			End If
		Case SQL_DATA_NONE
			' 新規登録実行
		Case Else
			Call csOutputLogTxt(Err.Number, "afUpdateDLPattern(download.asp) " & Err.Description & "：" & xSql, "Error", "GGF350")
			Exit Function
	End Select

	xSql = "insert into M_在庫実績集計ﾊﾟﾀｰﾝ管理("
	xSql = xSql & " 企業CD, 更新ﾕｰｻﾞID, ﾊﾟﾀｰﾝID, ﾊﾟﾀｰﾝ名称 "
	xSql = xSql & ", 集計_企業, 集計_地区, 集計_業態, 集計_店舗, 集計_部門 "
	xSql = xSql & ", 集計_大分類 , 集計_中分類 , 集計_食材 "
	xSql = xSql & ", ﾕｰｻﾞID, 更新日付 "
	xSql = xSql & " ) values ( "
	xSql = xSql & aplngKigyoCd & ", '" & Session("LogonID") & "', " & xMaxId & ", '" & apstrDLPatternNM & "' "
	xSql = xSql & ", " & aplngSKigyo & ", " & aplngSTiku & ", " & aplngSGyotai & ", " & aplngSTenpo & ", " & aplngSBumon
	xSql = xSql & ", " & aplngSDBunrui & ", " & aplngSCBunrui & ", " & aplngSSyokuzai
	xSql = xSql & ", '" & Session("LogonID") & "', '"  & apstrWkTime & "') "
	objConn.Execute xSql
	If Err <> 0 Then
		Call csOutputLogTxt(Err.Number, "afUpdateDLPattern(download.asp) " & Err.Description & "：" & xSql, "Error", "GGF350")
		Exit Function
	End If

	For xIdx = 0 To UBound(xField, 2)
		xSql = "insert into M_在庫実績DLﾊﾟﾀｰﾝ管理( "
		xSql = xSql & " 利用区分, 項目列番, 企業CD, 更新ﾕｰｻﾞID, ﾊﾟﾀｰﾝID "
		xSql = xSql & ", ﾕｰｻﾞID, 更新日付 "
		xSql = xSql & ") "
		xSql = xSql & " select 利用区分, 項目列番, " & aplngKigyoCd & ", '" & Session("LogonID") & "', " & xMaxId
		xSql = xSql & ", '" & Session("LogonID") & "', '" & apstrWkTime & "' "
		xSql = xSql & " from (select * from M_在庫実績DL管理 where 利用区分 = 0 and 企業CD = 0 "
		xSql = xSql & " union select * from M_在庫実績DL管理 where 利用区分 = " & apintComType
		xSql = xSql & " union select * from M_在庫実績DL管理 where 利用区分 = 0 and 企業CD = " & aplngKigyoCd
		xSql = xSql & " union select * from M_在庫実績DL管理 where 利用区分 = " & apintComType & " and 企業CD = " & aplngKigyoCd
		xSql = xSql & " ) as TBL_DL "
		xSql = xSql & " where 項目列番 = " & xField(1, xIdx) & " and DL項目名 = '" & xField(0, xIdx) & "' "
		objConn.Execute xSql
		If Err <> 0 Then
			Call csOutputLogTxt(Err.Number, "afUpdateDLPattern(download.asp) " & Err.Description & "：" & xSql, "Error", "GGF350")
			Exit Function
		End If
	Next

	afUpdateDLPattern = True
	Exit Function
End Function

Function afExeKick()
'************************************************************************
'*  関数名      : Function afExeKick()
'*  版数        : 001
'*  機能概要    : exe起動
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2009/11/24 Ver 001 版数を001とする  by Seike
'************************************************************************
Dim wshShell		'オブジェクト
Dim xCommand

	afExeKick = False
	
	xCommand = right("00000000000000000000" & session.SessionID,20)	'セッションID
	xCommand = xCommand & apstrWkTime					'更新日付
	
	Set wshShell = Server.CreateObject("WScript.Shell")
	wshShell.Run SERVER_EXEPATH & "gmf510.exe " & xCommand & ASPIT_TYPE
	Set wshShell=Nothing
	
	afExeKick = True
	
End Function

Function afChkFile()
'************************************************************************
'*  関数名      : Function afChkFile()
'*  版数        : 001
'*  機能概要    : exe処理が終了したかどうか確認する
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2009/11/24 Ver 001 版数を001とする  by Seike
'************************************************************************
Dim xTemp()
Dim xCnt
Dim xSql

	afChkFile = False
	
	xSql = "SELECT 処理ﾌﾗｸﾞ FROM WM_CSVﾀﾞｳﾝﾛｰﾄﾞ"
	xSql = xSql & " WHERE SESSIONID = '" & apstrSession & "' AND 作成日時 = '" & Request("hidWkTime") & "'"
	'検索データの取得
	Select Case cfMkArraySearchData(xSql,xCnt,xTemp,False)
	Case SQL_NG
		Call csOutputLogTxt(Err.Number, "afChkFile(download.asp) " & Err.Description & "：" & xSql, "Error", "GGF350")
		Call asErrorHTML(99)
		Exit Function
	Case SQL_DATA_DEL,SQL_DATA_NONE
		Call csOutputLogTxt(Err.Number, "afChkFile(download.asp) " & Err.Description & "：" & xSql, "Error", "GGF350")
		Call asErrorHTML(2)
		Exit Function
	End Select
	Select Case CInt(xTemp(0,0))
	Case 0
		'処理ﾌﾗｸﾞ=0は処理中
		Call asLoopHTML
	Case Else
		'処理ﾌﾗｸﾞ=1は正常終了⇒フェイズ3（CABファイルDL）
		'処理ﾌﾗｸﾞ=0,1以外はエラー
		Call asErrorHTML(CInt(xTemp(0,0)))
	End Select
	
	afChkFile = True
	
End Function

Function afCSVDL()
'************************************************************************
'*  関数名      : Function afCSVDL()
'*  版数        : 001
'*  機能概要    : CABファイルのダウンロード
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2009/11/24 Ver 001 版数を001とする  by Seike
'************************************************************************
Dim xPath
Dim ReadDirectory	'読み込みファイル格納ディレクトリ
Dim FileNm
Dim objBASP
Dim Buffer
Dim FSO				'FileSystemObject

	xPath=CCur(apstrSession) & Replace(Replace(Replace(apstrWkTime,"/",""),":","")," ","")
	ReadDirectory = "c:\tempcab\" & xPath & "\"
	FileNm = apstrCsvNm & ".cab"
	
	Set FSO = CreateObject("Scripting.FileSystemObject")
	If not FSO.FileExists(ReadDirectory & FileNm) Then
		afCSVDL = False
		Call asErrorHTML(3)
		Exit Function
	End If
	
	Set objBASP = Server.CreateObject("BASP21")
	Buffer = objBASP.BinaryRead(ReadDirectory & FileNm)
	
	Response.Buffer = TRUE
	Response.Clear
	
	If InStr(Request.ServerVariables("HTTP_USER_AGENT"), " MSIE 5.5;") > 0 Then
	'IE 5.5 の場合の回避策
		Response.ContentType = "application/octet-stream-dummy"
	Else
	'その他のブラウザ
		Response.ContentType = "application/octet-stream"
	End If
	Response.AddHeader "content-disposition", "inline;filename="& FileNm
	Response.BinaryWrite Buffer
	FSO.deleteFile ReadDirectory & FileNm
	FSO.deletefolder left(ReadDirectory,len(ReadDirectory)-1)
	set objBASP=nothing
	Response.Flush 
	
	set FSO = nothing
	Response.Clear 
	
	afCSVDL = True
	
End Function

Sub asLoopHTML()
'************************************************************************
'*  関数名      : Sub asLoopHTML()
'*  機能概要    : ファイル作成待ち
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2009/11/24 Ver 001 版数を001とする  by Seike
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No7 by 吉村
'************************************************************************
	
%>
<body>
	<meta HTTP-EQUIV="Refresh" CONTENT="10;URL=download.asp?hidPhase=2&amp;hidWkTime=<%=apstrWkTime%>&amp;txtDLName=<%=apstrCsvNm%>">
	<table WIDTH="100%" HEIGHT="100%">
	<tr VALIGN="middle">
		<td ALIGN="center">
		<table BORDER="1" CELLSPACING="1" CELLPADDING="0" BORDERCOLOR="<% = GG_TABLE_BORDERCOLOR %>" BORDERCOLORDARK="<% = GG_TABLE_BORDERCOLORDARK %>" BORDERCOLORLIGHT="<% = GG_TABLE_BORDERCOLORLIGHT %>">
		<tr BGCOLOR="<% = GG_TABLE_FIELD %>" HEIGHT="40px" VALIGN="middle">
			<td nowrap WIDTH="300px" ALIGN="center">
				<font color="red">
					<b><marquee>＜只今、対象データの圧縮ファイルを作成中です。しばらくお待ち下さい。＞</marquee></b>
				</font>
			</td>
		</tr>
		</table>
		</td>
	</tr>
	</table>
</body>
<%
End Sub

Sub asErrorHTML(pErr)
'************************************************************************
'*  関数名      : Sub asErrorHTML(pErr)
'*  版数        : 001
'*  機能概要    : DBエラー時のHTML文作成
'*  引数        : pErr :エラーの種類
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2009/11/24 Ver 001 版数を001とする  by Seike
'************************************************************************
Dim xMsg  'エラーメッセージ
Dim xOnload
	
	xOnload=""
	'エラー分別
	Select Case CInt(pErr)
	Case 1
		xMsg = "圧縮ファイルの作成が正常に終了しました"
		xOnload="frmDL.submit();"
	Case 3
		xMsg = "対象データがありませんでした"
	Case 2
		xMsg = "処理がタイムアウトになりました<br>対象データが多すぎる可能性があります。条件を絞り込んで再度実行してください"
	Case 99
		xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	Case Else
		xMsg = "データの作成に失敗しました<br>時間をおいて再度実行してください"
	End Select
	
%>
<body onload="<%=xOnload%>" onunload="ajDisable();">
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center">
			<font color="red"><strong><% = xMsg %><strong></font>
			<br><br>
			<input type="button" name="btnClose" value="閉じる" onclick="window.close();">
			<form name="frmDL" action="download.asp" target="_self" method="POST" onsubmit="return false">
				<input type="hidden" name="hidPhase" value="3">
				<input type="hidden" name="hidWkTime" value="<%=apstrWkTime%>">
				<input type="hidden" name="txtDLName" value="<%=apstrCsvNm%>">
			</form>
		</td>
	</tr>
	</table>
	</center>
</body>
</html>
	
<%
End Sub
%>
