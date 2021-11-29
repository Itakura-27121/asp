<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="./apcommon.asp"-->
<%
'************************************************************************
'*  ファイル名  : download.asp
'*  機能概要    : ダウンロード処理用
'*  備考        :
'*  更新履歴    : 2004/09/30 Rev 4.9.30 新規登録 by やまむら
'*              : 2004/11/09 Rev 4.11.9 処理ステータス見直し by やまむら
'*              : 2006/09/14 Ver 6.9.14 FC対応＆店舗利用対応  by T.Yoshimura
'*              : 2007/04/12 Rev7.4.4 DLﾊﾟﾀｰﾝ対応 by 安倍
'*              : 2010/06/16 Rev 10.6.16 食材CD[]対応 by oisi
'*              : 2011/02/09 Rev 11.2.9 消費税項目追加対応 by 鈴木
'*              : 2011/03/17 Rev 11.3.17 SVR対応 by 樋野
'*              : 2012/03/16 Ver 12.3.16 集計項目のみ選択した場合にエラーとなるバグ修正 by 鈴木
'*              : Rev 16.1.13 食材名曖昧検索時のレスポンス対応 by 森川
'*              : Rev 18.7.15 データ削除ロールバックのロック待ちによるタイムアウト対応 by 鈴木
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No7 by 吉村
'************************************************************************
	'グローバルSession変数定義
	Dim aplngKigyoCd			'所属企業コード
	Dim apstrSession			'SESSIONID
	Dim apintComType			'ComType(ログイン情報 3:本部,4:店舗)
	'グローバルRequest変数定義
	Dim apintPhase				'フェイズ
	Dim apstrWkTime				'作成日時
	Dim apstrCsvNm				'DLファイル名
	'グローバル変数定義
	Dim aplngDLFlg				'ダウンロードﾊﾟﾀｰﾝ更新ﾌﾗｸﾞ(1:登録無し それ以外:登録)
	Dim apstrDLPatternNM		'DLﾊﾟﾀｰﾝ名
	Dim aplngSKigyo				' 集計_企業
	Dim aplngSTiku				' 集計_地区
	Dim aplngSGyotai			' 集計_業態
	Dim aplngSTenpo				' 集計_店舗
	Dim aplngSBumon				' 集計_部門
	Dim aplngSHiduke			' 集計_日付
	Dim aplngSSiiresaki			' 集計_仕入先
	Dim aplngSKamoku			' 集計_科目
	Dim aplngSDenpyo			' 集計_伝票
	Dim aplngSDenpyoM			' 集計_伝票明細
	Dim aplngSDBunrui			' 集計_大分類
	Dim aplngSTBunrui			' 集計_中分類
	Dim aplngSSyokuzai			' 集計_食材
	Dim aplngSyokuzaiKakko		'食材CD括弧付きﾌﾗｸﾞ
	Dim apFields()				'フィールド名一覧
	Dim apstrKigyoDataCsv		'SVR企業CSV
	Dim apstrTenpoDataCsv		'SVR企業+店舗CSV
	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PURCHASE_STYLESHEET %>">
<title>仕入実績ダウンロードデータ作成中</title>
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
	'主処理
	Call asMain()
%>

<%	
Sub asMain()
'************************************************************************
'*  関数名      : Sub asMain()
'*  版数        : 001
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2004/10/04 Ver 001 版数を001とする  by 山村
'*              : 2007/04/12 Rev7.4.4. DLﾊﾟﾀｰﾝ対応 by 安倍
'************************************************************************
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	Server.ScriptTimeout=360
	
	'引継値取得
	aplngKigyoCd = Session("WK_ComCD")
	apstrSession = Session.SessionID
	apintComType = Session("Wk_ComType")
	apintPhase   = Request("hidPhase")
	apstrWkTime  = Request("hidWkTime")
	apstrCsvNm   = Replace(Replace(Request("txtDLName"),"'",""),"""","")
	If apstrCsvNm = "" Then
		apstrCsvNm = "仕入実績F"
	End If
	aplngDLFlg   = Request("hidDLTouroku")
	apstrDLPatternNM = Request("txtDLPattern")
	If SESSION("PROCID") = "GSF173"	Then
		apstrKigyoDataCsv = Request("hidKigyoCsv")
		apstrTenpoDataCsv = Request("hidTenpoCsv")		
	End If
	'集計ﾊﾟﾀｰﾝを取得
	aplngSKigyo        = 0
	aplngSTiku         = 0
	aplngSGyotai       = 0
	aplngSTenpo        = 0
	aplngSBumon        = 0
	aplngSHiduke       = 0
	aplngSSiiresaki    = 0
	aplngSKamoku       = 0
	aplngSDenpyo       = 0
	aplngSDenpyoM      = 0
	aplngSDBunrui      = 0
	aplngSTBunrui      = 0
	aplngSSyokuzai     = 0
	aplngSyokuzaiKakko = 0
	If Trim(Cstr(Request("chkSoshikiK")))      <> "" Then aplngSKigyo        = 1 End If
	If Trim(Cstr(Request("chkSoshikiC")))      <> "" Then aplngSTiku         = 1 End If
	If Trim(Cstr(Request("chkSoshikiG")))      <> "" Then aplngSGyotai       = 1 End If
	If Trim(Cstr(Request("chkSoshikiT")))      <> "" Then aplngSTenpo        = 1 End If
	If Trim(Cstr(Request("chkSoshikiB")))      <> "" Then aplngSBumon        = 1 End If
	If Trim(Cstr(Request("chkDenpyoH")))       <> "" Then aplngSHiduke       = 1 End If
	If Trim(Cstr(Request("chkDenpyoS")))       <> "" Then aplngSSiiresaki    = 1 End If
	If Trim(Cstr(Request("chkDenpyoK")))       <> "" Then aplngSKamoku       = 1 End If
	If Trim(Cstr(Request("chkDenpyoD")))       <> "" Then aplngSDenpyo       = 1 End If
	If Trim(Cstr(Request("chkDenpyoDM")))      <> "" Then aplngSDenpyoM      = 1 End If
	If Trim(Cstr(Request("chkSyokuzaiD")))     <> "" Then aplngSDBunrui      = 1 End If
	If Trim(Cstr(Request("chkSyokuzaiC")))     <> "" Then aplngSTBunrui      = 1 End If
	If Trim(Cstr(Request("chkSyokuzaiS")))     <> "" Then aplngSSyokuzai     = 1 End If
	If Trim(Cstr(Request("chkSyokuzaiKakko"))) <> "" Then aplngSyokuzaiKakko = 1 End If

	'DB接続
	If Not(cfConnectDatabase) Then
		Call asErrorHTML(SQL_NG)
		Exit Sub
	End If
	
	'フェイズ毎主処理
	Select Case CInt(apintPhase)
		Case 1	'★『ﾀﾞｳﾝﾛｰﾄﾞ』押下時
			
			'フィールド名の一覧を取得
			If Not asGetFieldNames Then
				Call cfCloseDatabase
				Exit Sub
			End If
			
			'データ件数チェック
			If Not asCheckLimit Then
				Call cfCloseDatabase
				Exit Sub
			End If
			
			'操作監視履歴に開始を記録
			If PG_KANSHI = "ON" Then
				Call cfSrchWriteLog(False, apstrWkTime)
			End If
			
			'DLデータ取得用のSQLを作成・登録
			If Not(asMakeDLSQL()) Then
				Call cfCloseDatabase
				Exit Sub
			End If
			
			'ダウンロードパターン更新
			If CStr(Session("ComType")) <> "1" And CStr(aplngDLFlg) = "0" Then
				' 管理者以外のユーザのみ登録更新が可能
				objConn.BeginTrans
				If afUpdateDLPattern = False Then
					objConn.RollbackTrans
					Call asErrorHTML(SQL_NG)
					Exit Sub
				End If
				objConn.CommitTrans
			End If
			
			'DLファイル作成EXEを開始
			If Not(afExeKick()) Then
				Call cfCloseDatabase
				Exit Sub
			End If
			
			'処理待ち画面表示
			Call asLoopHTML
			
		Case 2	'★EXE処理中
			
			'EXEの終了チェック
			If Not(afChkFile()) Then
				Call cfCloseDatabase
				Exit Sub
			End If
			
		Case 3	'★EXE処理終了
			
			'CABファイルのダウンロード
			If Not(afCSVDL()) Then
				Call cfCloseDatabase
				Exit Sub
			End If
			
			'操作監視履歴(検索終了)
			If PG_KANSHI="ON" Then
				Call cfSrchWriteEndLog(False, apstrWkTime)
			End If
			
	End Select
	
	'DB接続解除
	Call cfCloseDatabase
	
End Sub
%>

<%
Function asGetFieldNames()
'************************************************************************
'*  関数名      : Function asGetFieldNames()
'*  版数        : 001
'*  機能概要    : フィールド名取得
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2011/02/09 Ver 001 新規作成 by 鈴木
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xTemp()
	
	asGetFieldNames = False
	
	'SQL作成
	xSql = ""
	xSql = xSql & "SELECT dbo.syscolumns.name"
	xSql = xSql & "     , dbo.syscolumns.colorder"
	xSql = xSql & "  FROM dbo.sysobjects"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       dbo.syscolumns"
	xSql = xSql & "    ON dbo.sysobjects.id = dbo.syscolumns.id"
	xSql = xSql & " WHERE dbo.sysobjects.name = 'VS_仕入実績DL'"
	xSql = xSql & "   AND dbo.syscolumns.colorder IN (" & Request("chkKoumoku") & ") "
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       dbo.syscolumns.colorder"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xCnt, apFields, False)
		Case SQL_NG
			Call csOutputLogTxt(Err.Number, "asGetFieldNames(download.asp) " & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			Call asErrorHTML(SQL_NG)
			Exit Function
		Case SQL_DATA_NONE
			Exit Function
	End Select
	
	'正常終了
	asGetFieldNames = True

End Function
%>

<%
Function asCheckLimit()
'************************************************************************
'*  関数名      : Function asCheckLimit()
'*  機能概要    : ダウンロード件数上限チェック
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2010/06/11 Ver 001 版数を001とする  by oisi
'*              : 2011/03/17 Ver 002 SQLをWM_CSVﾀﾞｳﾝﾛｰﾄに登録するSQLと同じにする  by 樋野
'*				: 2012/03/16 Ver 12.3.16 集計項目のみ選択した場合にエラーとなるバグ修正 by 鈴木
'************************************************************************
	Dim	xIdx
	Dim xSelect		'SQL - SELECT句
	Dim xGroup		'SQL - GROUP BY句
	Dim xSubQuery	'SQL - サブクエリ
	Dim xSql		'データ抽出SQL
	Dim xDLKoumoku
	Dim xstrTbl()
	Dim xCnt	
	Dim xkensu
	
On Error Resume Next
	
	asCheckLimit = False
	
	apstrWkTime = Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	
	'------------------------------------------
	' サブクエリを作成
	'------------------------------------------
	'SELECT句、GROUPBY句を作成
	xSelect = ""
	xGroup = ""
	For xIdx = 0 To UBound(apFields, 2)
		If xSelect <> "" Then
			xSelect = xSelect & ","
		End If
		xDLKoumoku= xDLKoumoku & "," & apFields(0,xIdx)
		'明細集計項目の判断
		Select Case afGetGroupType(CInt(apFields(1,xIdx)), "M")
			Case 0	'集計無し
				xSelect = xSelect & apFields(0,xIdx)
				If xGroup <> "" Then
					xGroup= xGroup & ","
				End If
				xGroup = xGroup & apFields(0,xIdx)
			Case 1	'SUM
				xSelect = xSelect & "SUM(" & apFields(0,xIdx) & ") AS " & apFields(0,xIdx) & " "
			Case 2	'AVG
				xSelect = xSelect & "AVG(" & apFields(0,xIdx) & ") AS " & apFields(0,xIdx) & " "
			Case 3	'MAX
				xSelect = xSelect & "MAX(" & apFields(0,xIdx) & ") AS " & apFields(0,xIdx) & " "
			Case 4	'MIN
				xSelect = xSelect & "MIN(" & apFields(0,xIdx) & ") AS " & apFields(0,xIdx) & " "
		End Select
	Next
	'サブクエリ構築
	xSubQuery = ""
	xSubQuery = xSubQuery & "SELECT " & xSelect 
	xSubQuery = xSubQuery & "  FROM " & afGetFromSql()
	xSubQuery = xSubQuery & " WHERE " & afGetWhereSql()
	If xGroup<>"" Then
		xSubQuery = xSubQuery & " GROUP BY " & xGroup 
	End If
	
	'------------------------------------------
	' データ抽出SQLを作成
	'------------------------------------------
	'SELECT句、GROUPBY句を作成
	xSelect = ""
	xGroup = ""
	For xIdx = 0 To UBound(apFields, 2)
		If xSelect <> "" Then
			xSelect = xSelect & ","
		End If
		'明細集計項目の判断
		Select Case afGetGroupType(CInt(apFields(1,xIdx)), "H")
			Case 0	'集計無し
				xSelect = xSelect & apFields(0,xIdx)
				If xGroup <> "" Then
					xGroup= xGroup & ","
				End If
				xGroup = xGroup & apFields(0,xIdx)
			Case 1	'SUM
				xSelect = xSelect & "SUM(" & apFields(0,xIdx) & ") AS " & apFields(0,xIdx) & " "
			Case 2	'AVG
				xSelect = xSelect & "AVG(" & apFields(0,xIdx) & ") AS " & apFields(0,xIdx) & " "
			Case 3	'MAX
				xSelect = xSelect & "MAX(" & apFields(0,xIdx) & ") AS " & apFields(0,xIdx) & " "
			Case 4	'MIN
				xSelect = xSelect & "MIN(" & apFields(0,xIdx) & ") AS " & apFields(0,xIdx) & " "
		End Select
	Next
	
	'データ抽出SQL構築
	xSql = ""
 	xSql = xSql & "SELECT COUNT(*)"
 	xSql = xSql & "  FROM (SELECT " & xSelect 
	xSql = xSql & "          FROM (" & xSubQuery & ") TBL_MAIN"
	If xGroup<>"" Then
		xSql = xSql & "     GROUP BY " & xGroup 
	End If
	xSql = xSql & "       ) AS CNT_TBL "
	Select Case cfMkArraySearchData(xSql, xCnt, xstrTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(Err.Number, "asCheckLimit(download.asp) " & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			Call asErrorHTML(SQL_NG)
			Exit Function
		Case SQL_DATA_NONE
			Call asErrorHTML(SQL_DATA_NONE)
			Exit Function
	End Select
	xkensu = xstrTbl(0,0)
	If xkensu > CSV_LIMIT_COUNT Then
		Call asErrorHTML(CSV_LIMIT_ERROR)
		Exit Function
	End If
	
	objRS.Close
	'正常終了
	asCheckLimit = True
	
End Function
%>

<%
Function asMakeDLSQL
'************************************************************************
'*  関数名      : Function asMakeDLSQL()
'*  版数        : 001
'*  機能概要    : ダウンロードファイル生成用SQL文の作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2004/10/04 Ver 001 版数を001とする  by 山村
'************************************************************************
	Dim	xIdx
	Dim xSelect		'SQL - SELECT句
	Dim xGroup		'SQL - GROUP BY句
	Dim xSubQuery	'SQL - サブクエリ
	Dim xSql		'データ抽出SQL
	Dim xDLKoumoku
	
On Error Resume Next
	
	asMakeDLSQL = False
	
	apstrWkTime = Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	
	'------------------------------------------
	' サブクエリを作成
	'------------------------------------------
	'SELECT句、GROUPBY句を作成
	xSelect = ""
	xGroup = ""
	For xIdx = 0 To UBound(apFields, 2)
		If xSelect <> "" Then
			xSelect = xSelect & ","
		End If
		xDLKoumoku= xDLKoumoku & "," & apFields(0,xIdx)
		'明細集計項目の判断
		Select Case afGetGroupType(CInt(apFields(1,xIdx)), "M")
			Case 0	'集計無し
				xSelect = xSelect & apFields(0,xIdx)
				If xGroup <> "" Then
					xGroup= xGroup & ","
				End If
				xGroup = xGroup & apFields(0,xIdx)
			Case 1	'SUM
				xSelect = xSelect & "SUM(" & apFields(0,xIdx) & ") AS " & apFields(0,xIdx) & " "
			Case 2	'AVG
				xSelect = xSelect & "AVG(" & apFields(0,xIdx) & ") AS " & apFields(0,xIdx) & " "
			Case 3	'MAX
				xSelect = xSelect & "MAX(" & apFields(0,xIdx) & ") AS " & apFields(0,xIdx) & " "
			Case 4	'MIN
				xSelect = xSelect & "MIN(" & apFields(0,xIdx) & ") AS " & apFields(0,xIdx) & " "
		End Select
	Next
	'サブクエリ構築
	xSubQuery = ""
	xSubQuery = xSubQuery & "SELECT " & xSelect
	xSubQuery = xSubQuery & "  FROM " & afGetFromSql()
	xSubQuery = xSubQuery & " WHERE " & afGetWhereSql()
	If xGroup<>"" Then
		xSubQuery = xSubQuery & " GROUP BY 企業CD, 企業伝票番号, " & xGroup 
	End If
	
	
	'------------------------------------------
	' データ抽出SQLを作成
	'------------------------------------------
	'SELECT句、GROUPBY句を作成
	xSelect = ""
	xGroup = ""
	For xIdx = 0 To UBound(apFields, 2)
		If xSelect <> "" Then
			xSelect = xSelect & ","
		End If
		'明細集計項目の判断
		Select Case afGetGroupType(CInt(apFields(1,xIdx)), "H")
			Case 0	'集計無し
				If InStr(1, apFields(0,xIdx), "食材CD") And aplngSyokuzaiKakko = 1 Then
					'食材CDを括弧付きにする
					xSelect = xSelect & "'[' + " & apFields(0,xIdx) & " + ']'"
				Else
					xSelect = xSelect & apFields(0,xIdx)
				End If
				If xGroup <> "" Then
					xGroup= xGroup & ","
				End If
				xGroup = xGroup & apFields(0,xIdx)
			Case 1	'SUM
				xSelect = xSelect & "SUM(" & apFields(0,xIdx) & ") AS " & apFields(0,xIdx) & " "
			Case 2	'AVG
				xSelect = xSelect & "AVG(" & apFields(0,xIdx) & ") AS " & apFields(0,xIdx) & " "
			Case 3	'MAX
				xSelect = xSelect & "MAX(" & apFields(0,xIdx) & ") AS " & apFields(0,xIdx) & " "
			Case 4	'MIN
				xSelect = xSelect & "MIN(" & apFields(0,xIdx) & ") AS " & apFields(0,xIdx) & " "
		End Select
	Next
	
	'データ抽出SQL構築
	xSql = ""
	xSql = xSql & "SELECT " & xSelect & ",''"
	xSql = xSql & "  FROM (" & xSubQuery & ") TBL_MAIN"
	If xGroup<>"" Then
		xSql = xSql & " GROUP BY " & xGroup 
	End If
	
	'------------------------------------------
	' SQLをワークテーブルに登録
	'------------------------------------------
	'シングルクォート(')をエスケープのため"$"に置換(実行exeで戻す)
	xSql = replace(xSql,"'","$")
	'WM_CSVﾀﾞｳﾝﾛｰﾄﾞへの格納
	xStr = ""
	xStr = xStr & "INSERT INTO WM_CSVﾀﾞｳﾝﾛｰﾄﾞ"
	xStr = xStr & "     ( SESSIONID"
	xStr = xStr & "     , 作成日時"
	xStr = xStr & "     , SQL文"
	xStr = xStr & "     , 企業CD"
	xStr = xStr & "     , 処理ﾌﾗｸﾞ"
	xStr = xStr & "     , ﾃｰﾌﾞﾙ名称"
	xStr = xStr & "     , 選択項目"
	xStr = xStr & ") VALUES ("
	xStr = xStr & "       '" & apstrSession & "'"
	xStr = xStr & "     , '" & apstrWkTime & "'"
	xStr = xStr & "     , '" & xSql & "'"
	xStr = xStr & "     , " & aplngKigyoCd
	xStr = xStr & "     , 0"
	xStr = xStr & "     , '" & apstrCsvNm & "'"
	xStr = xStr & "     , '" & mid(xDLKoumoku,2) & ",'"
	xStr = xStr & ")"
	'SQL実行
	objConn.execute xStr
	If err<>0 Then 
		Call csOutputLogTxt(Err.Number, "asMakeDLSQL(download.asp) " & Err.Description & "：" & xSql, "Error", SESSION("PROCID"))
		Call asErrorHTML(SQL_NG)
		Exit Function
	End If

	asMakeDLSQL = True
	
End Function
%>

<%
Function afGetGroupType(itemIndex, strMode)
'************************************************************************
'*  関数名      : Function afGetGroupType()
'*  版数        : 001
'*  機能概要    : 指定項目の集計方法を取得する
'*  引数        : itemIndex : 項目連番
'*				: strMode   : "H":伝票集計、"M"明細集計
'*  戻り値      : 0:集計しない、1:SUM、2:AVG、3:MAX、4:MIN
'*  備考        : 
'*  更新履歴    : 2011/02/09 Ver 001 新規作成 by 鈴木
'************************************************************************
	Dim xIdx
	Dim xSumCsv
	Dim xAvgCsv
	Dim xAvg
	Dim xSum
	
	afGetGroupType = 0
	
	'集計項目の配列を取得
	Select Case strMode
		Case "H"
			xSumCsv = Trim(CStr(Request("hidSum"))) & "," & Trim(CStr(Request("hidSumH")))
			xAvgCsv = Trim(CStr(Request("hidSum"))) & "," & Trim(CStr(Request("hidAvgH")))
		Case "M"
			xSumCsv = Trim(CStr(Request("hidSum")))
			xAvgCsv = Trim(CStr(Request("hidAvg")))
	End Select
	xSum = Split(xSumCsv, ",")
	xAvg = Split(xAvgCsv, ",")
	
	For xIdx = 0 To UBound(xSum)
		If Trim(xSum(xIdx)) <> "" Then
			If CInt(xSum(xIdx)) = itemIndex Then
				afGetGroupType = 1
				Exit Function
			End If
		End If
	Next
	
	For xIdx=0 to ubound(xAvg)
		If Trim(xAvg(xIdx)) <> "" Then
			If CInt(xAvg(xIdx)) = itemIndex Then
				Select Case Request("rdoAvg")
					Case 1
						afGetGroupType = 2
						Exit Function
					Case 2
						afGetGroupType = 3
						Exit Function
					Case 3
						afGetGroupType = 4
						Exit Function
					Case Else
						Exit Function
				End Select
			End If
		End If
	Next
	
End Function
%>

<%
Function afGetWhereSql()
'************************************************************************
'*  関数名      : Function afGetWhereSql()
'*  版数        : 001
'*  機能概要    : 共通のWHERE句を作成して返却する
'*  引数        : 無し
'*  戻り値      : WHERE句のSQL
'*  備考        : 
'*  更新履歴    : 2011/02/09 Ver 001 新規作成 by 鈴木
'*              : 2011/03/18 Ver 002 SVR対応 by 樋野
'*				: Rev 16.1.13 食材名曖昧検索時のレスポンス対応 by 森川
'************************************************************************
	Dim xSql
	Dim xBumon
	Dim xIdx
	
	xSql = ""
	
	'★ 伝票ヘッダ情報による絞込み
	'企業
	
	If SESSION("PROCID") = "GSF173"	Then
		xSql = xSql & " 企業CD IN (" & apstrKigyoDataCsv & ") AND "
	Else	
		If Request("selKigyo") = "" Or Request("selKigyo") = CStr(aplngKigyoCd) Then
			'自社（既存動作）
			xSql = xSql & " 企業CD = " & aplngKigyoCd & " AND "
		ElseIf Request("selKigyo") = "NOSELECT" Then
			'自社＋FCジー企業
		Else
			'FCジー企業指定
			xSql = xSql & " 企業CD = " & Request("selKigyo") & " AND "
		End If
	End If
	'日付
	xSql = xSql & Request("rdoDatePtn") & " >= '" & Request("hidFromDate") & "'"
	xSql = xSql & " AND " & Request("rdoDatePtn") & "<= '" & Request("hidToDate") & "'"
	'伝票
	Select Case Request("rdoDenpyo")
		Case "1"
			xSql = xSql &  " AND 発注日 <> ''"
		Case "4"
			xSql = xSql &  " AND 発注日 = ''"
		Case "3"
			xSql = xSql &  " AND 伝票区分 = 1"
		Case "2"
			xSql = xSql &  " AND 発注日 = '' AND 伝票区分 = 0"
	End Select
	'地区
	If Left(Request("selChiku"),8) <> "NOSELECT" And Request("selChiku") <> "" Then
		xSql = xSql &  " AND 地区CD IN (" & Request("selChiku") & ")"
	End If
	'業態
	If Left(Request("selGyotai"),8) <> "NOSELECT" And Request("selGyotai") <> "" Then
		xSql = xSql &  " AND 業態CD IN (" & Request("selGyotai") & ")"
	End If
	'店舗
	If SESSION("PROCID") = "GSF173"	Then	'SVR
		If Left(Request("selTenpo"),8) <> "NOSELECT" And Request("selTenpo") <> "" Then	'選択有
			xSql = xSql &  " AND 店舗CD IN (" & Request("selTenpo") & ")"
		Else												'選択無
			xSql = xSql &  " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)) IN (" & apstrTenpoDataCsv & ") "
		End If
	Else
		If Left(Request("selTenpo"),8) <> "NOSELECT" And Request("selTenpo") <> "" Then
			xSql = xSql &  " AND 店舗CD IN (" & Request("selTenpo") & ")"
		End If
	End If
	'部門
	If Left(Request("selBumon"),8) <> "NOSELECT" And Request("selBumon") <> "" Then
		xBumon = Split(Request("selBumon"),",")
		xSql = xSql &  " AND LEFT('000'+CONVERT(VARCHAR,部門CD),4) + 部門名称 IN ("
		For xIdx = 0 To UBound(xBumon)
			If xIdx<>0 Then
				xSql = xSql & ","
			End If
			xSql = xSql & "'" & Trim(xBumon(xIdx)) & "'"
		Next
		xSql = xSql & ")"
	End If
	'仕入先CD
	If Left(Request("selShiire"),8) <> "NOSELECT" And Request("selShiire") <> "" Then
		xSql = xSql &  " AND 仕入先CD IN (" & Request("selShiire") & ")"
	End If
	'科目CD
	If Left(Request("selKamoku"),8)<>"NOSELECT" And Request("selKamoku") <> "" Then
		xSql = xSql &  " AND 科目CD IN (" & Request("selKamoku") & ")"
	End If
	
	'★ 伝票明細情報による絞込み
	'分類CD
	If Left(Request("selDBunrui"),8)<>"NOSELECT" And Request("selDBunrui") <> "" Then
		xSql = xSql &  " AND CONVERT(varchar,大分類CD)+RIGHT('000'+CONVERT(varchar,中分類CD),4) IN (" & Request("selDBunrui") & ")"
	End If
	'食材CDFrom
	If Request("txtSyokuFrom")<>"" Then
		xSql = xSql &  " AND 企業食材CD >='" & Request("txtSyokuFrom") & "'"
	End If
	'食材CDTo
	If Request("txtSyokuTo")<>"" Then
		xSql = xSql &  " AND 企業食材CD <='" & Request("txtSyokuTo") & "'"
	End If
	'食材名称
	If Request("txtSyokuNm")<>"" Then
        xSql = xSql &  " AND EXISTS ("
        xSql = xSql &  "    SELECT * FROM M_企業食材"
        xSql = xSql &  "    WHERE"
        '企業CDのセット
        If SESSION("PROCID") = "GSF173"	Then
		    xSql = xSql & " M_企業食材.企業CD IN (" & apstrKigyoDataCsv & ") "
	    Else	
		    If Request("selKigyo") = "" Or Request("selKigyo") = CStr(aplngKigyoCd) Then
			    '自社（既存動作）
			    xSql = xSql & " M_企業食材.企業CD = " & aplngKigyoCd
		    ElseIf Request("selKigyo") = "NOSELECT" Then
			    '自社＋FCジー企業
                xSql = xSql & " M_企業食材.企業CD in (" 
                xSql = xSql & "     SELECT 企業CD FROM M_店舗 WHERE 企業CD =" & aplngKigyoCd & " OR FCｻﾞｰ企業CD = " & aplngKigyoCd
                xSql = xSql & " )"
		    Else
			    'FCジー企業指定
			    xSql = xSql & " M_企業食材.企業CD = " & Request("selKigyo")
		    End If
	    End If

        xSql = xSql &  "    AND M_企業食材.企業食材名称 LIKE '%" & Request("txtSyokuNm") & "%'"    
        xSql = xSql &  "    AND M_企業食材.企業CD = VS_仕入実績DL.企業CD"
        xSql = xSql &  "    AND M_企業食材.企業食材CD = VS_仕入実績DL.企業食材CD"
        xSql = xSql &  " )"
	End If
	
	'SQLを返却
	afGetWhereSql = xSql
End Function
%>

<%
Function afGetFromSql()
'************************************************************************
'*  関数名      : Function afGetFromSql()
'*  版数        : 001
'*  機能概要    : 共通のFROM句を作成して返却する
'*  引数        : 無し
'*  戻り値      : FROM句のSQL
'*  備考        : 
'*  更新履歴    : 2011/02/09 Ver 001 新規作成 by 鈴木
'************************************************************************
	Dim xSql
	
	xSql = ""
	If Request("selKigyo") = "" Or Request("selKigyo") = CStr(aplngKigyoCd) Then
		'自社（既存動作）
		xSql = xSql & " VS_仕入実績DL WITH(NOLOCK)"
	ElseIf Request("selKigyo") = "NOSELECT" Then
		'自社＋FCジー企業
		xSql = xSql & " VS_仕入実績DL WITH(NOLOCK)"
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       (SELECT 企業CD AS W_店舗_企業CD"
		xSql = xSql & "             , 店舗CD AS W_店舗_店舗CD"
		xSql = xSql & "          FROM M_店舗 WITH(NOLOCK)"
		xSql = xSql & "         WHERE 企業CD = " & aplngKigyoCd
		xSql = xSql & "            OR FCｻﾞｰ企業CD = " & aplngKigyoCd
		xSql = xSql & "       ) AS W_店舗"
		xSql = xSql & "    ON W_店舗_企業CD = VS_仕入実績DL.企業CD"
		xSql = xSql & "   AND W_店舗_店舗CD = VS_仕入実績DL.店舗CD"
	Else
		'FCジー企業指定
		xSql = xSql & " VS_仕入実績DL WITH(NOLOCK)"
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       (SELECT 企業CD AS W_店舗_企業CD"
		xSql = xSql & "             , 店舗CD AS W_店舗_店舗CD"
		xSql = xSql & "          FROM M_店舗 WITH(NOLOCK)"
		xSql = xSql & "         WHERE 企業CD = " & Request("selKigyo")
		xSql = xSql & "           AND FCｻﾞｰ企業CD = " & aplngKigyoCd
		xSql = xSql & "       ) AS W_店舗"
		xSql = xSql & "    ON W_店舗_企業CD = VS_仕入実績DL.企業CD"
		xSql = xSql & "   AND W_店舗_店舗CD = VS_仕入実績DL.店舗CD"
	End If
	
	'SQLを返却
	afGetFromSql = xSql
End Function
%>


<%
Function afUpdateDLPattern()
'************************************************************************
'*  関数名      : Function afUpdateDLPattern()
'*  版数        : 001
'*  機能概要    : ダウンロードパターン更新
'*  引数        : 無し
'*  戻り値      : True:正常 False:異常
'*  備考        :
'*  更新履歴    : 2007/04/12 Rev7.4.4. 新規作成 by 安倍
'************************************************************************
	Dim xSql
	Dim xTemp()
	Dim xTempCnt
	Dim xMaxId
	Dim xIdx
	
	afUpdateDLPattern = False

	' ﾊﾟﾀｰﾝIDの最大値から次のIDを求める
	xSql = "select max(ﾊﾟﾀｰﾝID) from M_仕入実績集計ﾊﾟﾀｰﾝ管理 "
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
			Call csOutputLogTxt(Err.Number, "afUpdateDLPattern(download.asp) " & Err.Description & "：" & xSql, "Error", SESSION("PROCID"))
			Exit Function
	End Select

	' ダウンロードを行おうとしているパターンが既に登録されていないか調べる
	xSql = "select ﾊﾟﾀｰﾝID from M_仕入実績集計ﾊﾟﾀｰﾝ管理 "
	xSql = xSql & " where 企業CD = " & aplngKigyoCd
	xSql = xSql & " and 更新ﾕｰｻﾞID = '" & Session("LogonID") & "' "
	xSql = xSql & " and ﾊﾟﾀｰﾝ名称 = '" & apstrDLPatternNM & "' "
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTemp, false)
		Case SQL_SUCCESS
			' 既に登録があるので更新処理実行
			xMaxId = xTemp(0, 0)

			xSql = "delete from M_仕入実績集計ﾊﾟﾀｰﾝ管理 "
			xSql = xSql & " where 企業CD = " & aplngKigyoCd
			xSql = xSql & " and 更新ﾕｰｻﾞID = '" & Session("LogonID") & "' "
			xSql = xSql & " and ﾊﾟﾀｰﾝID = " & xMaxId
			xSql = xSql & " and ﾊﾟﾀｰﾝ名称 = '" & apstrDLPatternNM & "' "
			objConn.Execute xSql
			If Err <> 0 Then
				Call csOutputLogTxt(Err.Number, "afUpdateDLPattern(download.asp) " & Err.Description & "：" & xSql, "Error", SESSION("PROCID"))
				Exit Function
			End If

			xSql = "delete from M_仕入実績DLﾊﾟﾀｰﾝ管理 "
			xSql = xSql & " where 企業CD = " & aplngKigyoCd
			xSql = xSql & " and 更新ﾕｰｻﾞID = '" & Session("LogonID") & "' "
			xSql = xSql & " and ﾊﾟﾀｰﾝID = " & xMaxId
			objConn.Execute xSql
			If Err <> 0 Then
				Call csOutputLogTxt(Err.Number, "afUpdateDLPattern(download.asp) " & Err.Description & "：" & xSql, "Error", SESSION("PROCID"))
				Exit Function
			End If
		Case SQL_DATA_NONE
			' 新規登録実行
		Case Else
			Call csOutputLogTxt(Err.Number, "afUpdateDLPattern(download.asp) " & Err.Description & "：" & xSql, "Error", SESSION("PROCID"))
			Exit Function
	End Select

	xSql = "insert into M_仕入実績集計ﾊﾟﾀｰﾝ管理("
	xSql = xSql & " 企業CD, 更新ﾕｰｻﾞID, ﾊﾟﾀｰﾝID, ﾊﾟﾀｰﾝ名称 "
	xSql = xSql & ", 集計_企業, 集計_地区, 集計_業態, 集計_店舗, 集計_部門, 集計_日付, 集計_仕入先 "
	xSql = xSql & ", 集計_科目, 集計_伝票, 集計_伝票明細, 集計_大分類, 集計_中分類, 集計_食材 "
	xSql = xSql & ", ﾕｰｻﾞID, 更新日付 "
	xSql = xSql & " ) values ( "
	xSql = xSql & aplngKigyoCd & ", '" & Session("LogonID") & "', " & xMaxId & ", '" & apstrDLPatternNM & "' "
	xSql = xSql & ", " & aplngSKigyo & ", " & aplngSTiku & ", " & aplngSGyotai & ", " & aplngSTenpo & ", " & aplngSBumon
	xSql = xSql & ", " & aplngSHiduke & ", " & aplngSSiiresaki & ", " & aplngSKamoku & ", " & aplngSDenpyo
	xSql = xSql & ", " & aplngSDenpyoM & ", " & aplngSDBunrui & ", " & aplngSTBunrui & ", " & aplngSSyokuzai
	xSql = xSql & ", '" & Session("LogonID") & "', '"  & apstrWkTime & "') "
	objConn.Execute xSql
	If Err <> 0 Then
		Call csOutputLogTxt(Err.Number, "afUpdateDLPattern(download.asp) " & Err.Description & "：" & xSql, "Error", SESSION("PROCID"))
		Exit Function
	End If

	For xIdx = 0 To UBound(apFields, 2)
		xSql = "insert into M_仕入実績DLﾊﾟﾀｰﾝ管理( "
		xSql = xSql & " 利用区分, 項目列番, 企業CD, 更新ﾕｰｻﾞID, ﾊﾟﾀｰﾝID "
		xSql = xSql & ", ﾕｰｻﾞID, 更新日付 "
		xSql = xSql & ") "
		xSql = xSql & " select 利用区分, 項目列番, " & aplngKigyoCd & ", '" & Session("LogonID") & "', " & xMaxId
		xSql = xSql & ", '" & Session("LogonID") & "', '" & apstrWkTime & "' "
		xSql = xSql & " from (select * from M_仕入実績DL管理 where 利用区分 = 0 and 企業CD = 0 "
		xSql = xSql & " union select * from M_仕入実績DL管理 where 利用区分 = " & apintComType
		xSql = xSql & " union select * from M_仕入実績DL管理 where 利用区分 = 0 and 企業CD = " & aplngKigyoCd
		xSql = xSql & " union select * from M_仕入実績DL管理 where 利用区分 = " & apintComType & " and 企業CD = " & aplngKigyoCd
		xSql = xSql & " ) as TBL_DL "
		xSql = xSql & " where 表示順位 = " & apFields(1, xIdx) & " and DL項目名 = '" & apFields(0, xIdx) & "' "
		objConn.Execute xSql
		If Err <> 0 Then
			Call csOutputLogTxt(Err.Number, "afUpdateDLPattern(download.asp) " & Err.Description & "：" & xSql, "Error", SESSION("PROCID"))
			Exit Function
		End If
	Next

	afUpdateDLPattern = True
	Exit Function
End Function
%>

<%
Function afExeKick()
'************************************************************************
'*  関数名      : Function afExeKick()
'*  版数        : 001
'*  機能概要    : exe起動
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2004/10/04 Ver 001 版数を001とする  by 山村
'************************************************************************
	Dim wshShell		'オブジェクト
	Dim xCommand

	afExeKick = False
	
	xCommand = right("00000000000000000000" & session.SessionID,20)	'セッションID
	xCommand = xCommand & apstrWkTime & ASPIT_TYPE					'更新日付
	Set wshShell = Server.CreateObject("WScript.Shell")
    'Call csOutputLogTxt(Err.Number, "afExeKick(download.asp) " & Err.Description & "：xCommand=" & xCommand, "Debug", SESSION("PROCID"))
	wshShell.Run SERVER_EXEPATH & "gmf515.exe " & xCommand
	Set wshShell=Nothing
	
	afExeKick = True
	
End Function
%>

<%
Function afChkFile()
'************************************************************************
'*  関数名      : Function afChkFile()
'*  版数        : 001
'*  機能概要    : exe処理が終了したかどうか確認する
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2004/10/04 Ver 001 版数を001とする  by 山村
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
			Call csOutputLogTxt(Err.Number, "afChkFile(download.asp) " & Err.Description & "：" & xSql, "Error", SESSION("PROCID"))
			Call asErrorHTML(SQL_NG)
			Exit Function
		Case SQL_DATA_DEL,SQL_DATA_NONE
			Call csOutputLogTxt(Err.Number, "afChkFile(download.asp) " & Err.Description & "：" & xSql, "Error", SESSION("PROCID"))
			Call asErrorHTML(SQL_DATA_NONE)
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
%>

<%
Function afCSVDL()
'************************************************************************
'*  関数名      : Function afCSVDL()
'*  機能概要    : CABファイルのダウンロード
'*  引数        : 無し
'*  戻り値      : ダウンロード成否
'*  備考        :
'*  更新履歴    : 2004/10/04 Ver 001 版数を001とする  by 山村
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
	Dim xPath
	Dim ReadDirectory	'読み込みファイル格納ディレクトリ
	Dim FileNm
	Dim objBASP
	Dim Buffer
	Dim FSO				'FileSystemObject
	Dim xFilePath

	xPath=CCur(apstrSession) & Replace(Replace(Replace(apstrWkTime,"/",""),":","")," ","")
	ReadDirectory = "c:\tempcab\" & xPath & "\"
	FileNm = apstrCsvNm & ".cab"
    xFilePath = ReadDirectory & FileNm
	
	Set FSO = CreateObject("Scripting.FileSystemObject")
    'Call csOutputLogTxt(Err.Number, "afCSVDL(download.asp) " & Err.Description & "：xFilePath=" & xFilePath, "Debug", SESSION("PROCID"))
	If not FSO.FileExists(xFilePath) Then
		afCSVDL = False
		Call asErrorHTML(SQL_DATA_NONE)
		Exit Function
	End If
	
	Set objBASP = Server.CreateObject("BASP21")
	Buffer = objBASP.BinaryRead(xFilePath)
	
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
	FSO.deleteFile xFilePath
	FSO.deletefolder left(ReadDirectory,len(ReadDirectory)-1)
	set objBASP=nothing
	Response.Flush 
	
	set FSO = nothing
	Response.Clear 
	
	afCSVDL = True
	
End Function
%>

<%
Sub asLoopHTML()
'************************************************************************
'*  関数名      : Sub asLoopHTML()
'*  機能概要    : ファイル作成待ち
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2004/10/04 Ver 001 版数を001とする  by 山村
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No7 by 吉村
'************************************************************************	
%>
<body>
<meta HTTP-EQUIV="Refresh" CONTENT="10;URL=download.asp?hidPhase=2&hidWkTime=<%=apstrWkTime%>&txtDLName=<%=apstrCsvNm%>">
<table WIDTH="100%" HEIGHT="100%">
<tr VALIGN="middle">
	<td ALIGN="center">
		<table BORDER="1" CELLSPACING="1" CELLPADDING="0" BORDERCOLOR="<% = PURCHASE_TABLE_BORDERCOLOR %>" BORDERCOLORDARK="<% = PURCHASE_TABLE_BORDERCOLORDARK %>" BORDERCOLORLIGHT="<% = PURCHASE_TABLE_BORDERCOLORLIGHT %>">
		<tr BGCOLOR="<% = PURCHASE_TABLE_FIELD %>" HEIGHT="40px" VALIGN="middle">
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
%>

<%
Sub asErrorHTML(pErr)
'************************************************************************
'*  関数名      : Sub asErrorHTML(pErr)
'*  版数        : 001
'*  機能概要    : DBエラー時のHTML文作成
'*  引数        : pErr :エラーの種類
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2004/10/01 Ver 001 版数を001とする  by 山村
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
		Case SQL_NG
			xMsg = "データベースエラー(管理者に問い合わせてください)"
		Case SQL_DATA_NONE
			xMsg = "対象データがありませんでした"
		Case CSV_LIMIT_ERROR
			xMsg = "出力件数が多すぎます。絞込条件を再入力してください"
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
		<form name="frmDL" action="download.asp" target="_self" method="POST" onsubmit="return false" >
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
