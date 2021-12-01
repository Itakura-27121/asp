<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="apcommon.asp"-->
<%
'************************************************************************
'*  ファイル名  : download.asp
'*  機能概要    : ダウンロード処理用
'*  備考        :
'*  更新履歴    : 2010/06/11 Rev 10.6.11 新規登録 by oisi
'*              : Rev 12.2.1 出荷確定ﾌﾗｸﾞを追加 by 神田
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No7 by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PURCHASE_STYLESHEET %>">
<title>未検品伝票ダウンロードデータ作成中</title>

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
Dim apstrDbName					'使用DB名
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
Dim aplngSSiiresaki				' 集計_仕入先
Dim aplngSKamoku				' 集計_科目
Dim aplngSDenpyo				' 集計_伝票
Dim aplngSDenpyoM				' 集計_伝票明細
Dim aplngSDBunrui				' 集計_大分類
Dim aplngSTBunrui				' 集計_中分類
Dim aplngSSyokuzai				' 集計_食材

Dim aplngSyokuzaiKakko			'食材CD括弧付きﾌﾗｸﾞ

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
'*  更新履歴    : 2004/10/04 Ver 001 版数を001とする  by 山村
'*              : 2007/04/12 Rev7.4.4. DLﾊﾟﾀｰﾝ対応 by 安倍
'************************************************************************
	Dim xIdx
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ １．セッションチェック
	If Not cfSessionChk Then Exit Sub
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ２．Session/Request変数取得
	aplngKigyoCd = Session("WK_ComCD")
	apstrSession = Session.SessionID
	apintComType = Session("Wk_ComType")
	apintPhase   = Request("hidPhase")
	apstrWkTime  = Request("hidWkTime")
	apstrCsvNm   = Replace(Replace(Request("txtDLName"),"'",""),"""","")
	apstrCsvNm   = Replace(apstrCsvNm,"\","")
	apstrCsvNm   = Replace(apstrCsvNm,"/","")
	apstrCsvNm   = Replace(apstrCsvNm,":","")
	apstrCsvNm   = Replace(apstrCsvNm,",","")
	apstrCsvNm   = Replace(apstrCsvNm,";","")
	apstrCsvNm   = Replace(apstrCsvNm,"*","")
	apstrCsvNm   = Replace(apstrCsvNm,"?","")
	apstrCsvNm   = Replace(apstrCsvNm,"""","")
	apstrCsvNm   = Replace(apstrCsvNm,"<","")
	apstrCsvNm   = Replace(apstrCsvNm,">","")
	apstrCsvNm   = Replace(apstrCsvNm,"|","")
	If apstrCsvNm="" Then
		apstrCsvNm="未検品伝票F"
	End If
	aplngDLFlg = Request("hidDLTouroku")
	apstrDLPatternNM = Request("txtDLPattern")
	'使用DB名を取得
	Dim arrTemp
	arrTemp = Split(CStr(Session("DB_CONNECTSTRING_MSSQL")), ";")
	For xIdx = 0 To UBound(arrTemp)
		If InStr(1, arrTemp(xIdx), "Database=") <> 0 Then
			apstrDbName = Replace(arrTemp(xIdx), "Database=", "")
			apstrDbName = apstrDbName & ".dbo"
		End If
	Next
	
	
	' 集計ﾊﾟﾀｰﾝを取得
	aplngSKigyo = Request("chkSoshikiK")
	If aplngSKigyo = "" Then
		aplngSKigyo = 0
	Else
		aplngSKigyo = 1
	End If
	aplngSTiku = Request("chkSoshikiC")
	If aplngSTiku = "" Then
		aplngSTiku = 0
	Else
		aplngSTiku = 1
	End If
	aplngSGyotai = Request("chkSoshikiG")
	If aplngSGyotai = "" Then
		aplngSGyotai = 0
	Else
		aplngSGyotai = 1
	End If
	aplngSTenpo = Request("chkSoshikiT")
	If aplngSTenpo = "" Then
		aplngSTenpo = 0
	Else
		aplngSTenpo = 1
	End If
	aplngSBumon = Request("chkSoshikiB")
	If aplngSBumon = "" Then
		aplngSBumon = 0
	Else
		aplngSBumon = 1
	End If
	aplngSHiduke = Request("chkDenpyoH")
	If aplngSHiduke = "" Then
		aplngSHiduke = 0
	Else
		aplngSHiduke = 1
	End If
	aplngSSiiresaki = Request("chkDenpyoS")
	If aplngSSiiresaki = "" Then
		aplngSSiiresaki = 0
	Else
		aplngSSiiresaki = 1
	End If
	aplngSKamoku = Request("chkDenpyoK")
	If aplngSKamoku = "" Then
		aplngSKamoku = 0
	Else
		aplngSKamoku = 1
	End If
	aplngSDenpyo = Request("chkDenpyoD")
	If aplngSDenpyo = "" Then
		aplngSDenpyo = 0
	Else
		aplngSDenpyo = 1
	End If
	aplngSDenpyoM = Request("chkDenpyoDM")
	If aplngSDenpyoM = "" Then
		aplngSDenpyoM = 0
	Else
		aplngSDenpyoM = 1
	End If
	aplngSDBunrui = Request("chkSyokuzaiD")
	If aplngSDBunrui = "" Then
		aplngSDBunrui = 0
	Else
		aplngSDBunrui = 1
	End If
	aplngSTBunrui = Request("chkSyokuzaiC")
	If aplngSTBunrui = "" Then
		aplngSTBunrui = 0
	Else
		aplngSTBunrui = 1
	End If
	aplngSSyokuzai = Request("chkSyokuzaiS")
	If aplngSSyokuzai = "" Then
		aplngSSyokuzai = 0
	Else
		aplngSSyokuzai = 1
	End If
	aplngSyokuzaiKakko = Request("chkSyokuzaiKakko")
	If aplngSyokuzaiKakko = "" Then
		aplngSyokuzaiKakko = 0
	Else
		aplngSyokuzaiKakko = 1
	End If

	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ３．DB接続
	If Not(cfConnectDatabase) Then
		Call asErrorHTML(SQL_NG)
		Exit Sub
	End If
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ４．フェイズ毎主処理
	Select Case CInt(apintPhase)
	Case 1
		'データ件数チェック
		If Not asCheckLimit() Then
			Call cfCloseDatabase()
			Exit Sub
		End If

		'操作監視履歴に開始を記録
		If PG_KANSHI = "ON" Then
			Call cfSrchWriteLog(False, apstrWkTime)
		End If

		'DL開始：SQL作成⇒exe開始⇒ファイル作成待ち
		If Not(afInsertWork()) Then
			Call cfCloseDatabase()
			Exit Sub
		End If

		' ダウンロードパターン更新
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
		'操作監視履歴(検索終了)
		If PG_KANSHI="ON" Then
			Call cfSrchWriteEndLog(False, apstrWkTime)
		End If
	End Select
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ９９．DB接続解除
	Call cfCloseDatabase
	
End Sub
%>

<%
Function asCheckLimit()
'************************************************************************
'*  関数名      : Function asCheckLimit()
'*  版数        : 001
'*  機能概要    : ダウンロード件数上限チェック
'*  引数        : 無し
'*  戻り値      : True:処理成功 / False:処理失敗
'*  備考        : 
'*  更新履歴    : 2010/06/11 Ver 001 版数を001とする  by oisi
'*              : Rev 12.2.1 出荷確定ﾌﾗｸﾞを追加 by 神田
'************************************************************************
Dim xSql
Dim xSelect
Dim xGroup
Dim xWhere
Dim xInnerJoin
Dim xDLKoumoku
Dim xTopArray
Dim xTopKoumoku
Dim xRecCount

On Error Resume Next


	asCheckLimit = False

	apstrWkTime = Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")


	'@@@@@@@@@@@@@@@@@@@@@@@@@@ １．DL生成用SQL文取得
	If Not afMakeDLSQL(xSelect, xGroup, xWhere, xInnerJoin, xDLKoumoku) Then
		Exit Function
	End If

	If InStr(1, xSelect, ",") > 0 Then
		'項目が2つ以上
		xTopArray = Split(xSelect,",")
		xTopKoumoku = xTopArray(0)
	Else
		xTopKoumoku = xSelect
	End If

	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ２．SQL文作成
	xSql = ""
	xSql = xSql & "SELECT COUNT(ｶｳﾝﾄ項目) "
	xSql = xSql & "  FROM (SELECT " & xTopKoumoku & " AS ｶｳﾝﾄ項目 "
	xSql = xSql & "          FROM " & apstrDbName & ".VS_未検品伝票DL"
	xSql = xSql &                 xInnerJoin
	xSql = xSql & "         WHERE " & xWhere
	xSql = xSql &                 xGroup
	xSql = xSql & "       ) TBL_VS "
	Select Case cfGetSearchData(xSql, xRecCount, False)
		Case SQL_NG
		'エラー
			Call csOutputLogTxt(Err.Number, "asCheckLimit(download.asp) " & Err.Description & "：" & xSql, "Error", SESSION("PROCID"))
			Call asErrorHTML(SQL_NG)
			Exit Function

		Case SQL_DATA_NONE
		'データ無し
			Call asErrorHTML(SQL_DATA_NONE)

		Case SQL_SUCCESS
		'データ有りの場合、レコード件数のチェック
			If xRecCount > CSV_LIMIT_COUNT Then
				Call asErrorHTML(CSV_LIMIT_ERROR)
				Exit Function
			End If
	End Select


	asCheckLimit = True

End Function
%>

<%
Function afInsertWork()
'************************************************************************
'*  関数名      : Function afInsertWork()
'*  版数        : 001
'*  機能概要    : ダウンロードファイル生成用ワークの登録処理
'*  引数        : 無し
'*  戻り値      : True:処理成功 / False:処理失敗
'*  備考        :
'*  更新履歴    : 2004/10/04 Ver 001 版数を001とする  by 山村
'*              : Rev 12.2.1 出荷確定ﾌﾗｸﾞを追加 by 神田
'************************************************************************
Dim xSql
Dim xSelect
Dim xGroup
Dim xWhere
Dim xInnerJoin
Dim xDLKoumoku

On Error Resume Next
	
	afInsertWork = False


	'@@@@@@@@@@@@@@@@@@@@@@@@@@ １．DL生成用SQL文取得
	If Not afMakeDLSQL(xSelect, xGroup, xWhere, xInnerJoin, xDLKoumoku) Then
		Exit Function
	End If


	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ２．SQL文作成
	xSql = ""
	xSql = xSql & "SELECT " & xSelect
	xSql = xSql & "  FROM " & apstrDbName & ".VS_未検品伝票DL"
	xSql = xSql & xInnerJoin
	xSql = xSql & " WHERE " & xWhere
	xSql = xSql & xGroup

	'@@@@@@@@@@@@@ 2-4．"'"をエスケープのため"$"に置換(実行exeで戻す)
	xSql = replace(xSql,"'","$")


	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ３．WM_CSVﾀﾞｳﾝﾛｰﾄﾞへの格納
	xStr = "INSERT INTO WM_CSVﾀﾞｳﾝﾛｰﾄﾞ " & _
		   "(SESSIONID,作成日時,SQL文,企業CD,処理ﾌﾗｸﾞ,ﾃｰﾌﾞﾙ名称,選択項目) VALUES " & _
		   "('" & apstrSession & "','" & apstrWkTime & "','" & xSql & "'" & _
		   "," & aplngKigyoCd & ",0,'" & apstrCsvNm & "','" & Mid(xDLKoumoku,2) & ",')"

	objConn.execute xStr
	If err<>0 Then
		Call csOutputLogTxt(Err.Number, "afInsertWork(download.asp) " & Err.Description & "：" & xSql, "Error", SESSION("PROCID"))
		Call asErrorHTML(SQL_NG)
		Exit Function
	End If

	afInsertWork = True
	
End Function
%>

<%
Function afMakeDLSQL(ByRef rSelect, ByRef rGroup, ByRef rWhere, ByRef rInnerJoin, ByRef rDLKoumoku)
'************************************************************************
'*  関数名      : Function afMakeDLSQL()
'*  機能概要    : ダウンロードファイル生成用SQL文の作成
'*  引数        : rSelect : SELECT項目SQL
'*              : rGroup  : GROUP BY項目SQL
'*              : rWhere  : WHERE項目SQL
'*              : rInnerJoin  : INNER JOIN項目SQL
'*              : rDLKoumoku  : DL項目SQL
'*  戻り値      : True:処理成功 / False:処理失敗
'*  備考        : 
'*  更新履歴    : Rev 12.2.1 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xSum	'集計項目配列
Dim xAvg	'選択値項目配列
Dim xBumon	'部門配列
Dim	xIdx	'ｶｳﾝﾀ
Dim xLoopCnt'ｶｳﾝﾀ
Dim xFlg	'GROUPﾌﾗｸﾞ(0:GROUP BY する項目 1:集計される項目)
Dim xSelect
Dim xWhere
Dim xGroup
Dim xDLKoumoku
Dim xInnerJoin


	afMakeDLSQL = False
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ １．フィールド名取得
	xSql = ""
	xSql = xSql & "SELECT " & apstrDbName & ".syscolumns.name"
	xSql = xSql & "     , " & apstrDbName & ".syscolumns.colorder"
	xSql = xSql & "  FROM " & apstrDbName & ".sysobjects"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       " & apstrDbName & ".syscolumns"
	xSql = xSql & "    ON " & apstrDbName & ".sysobjects.id   = " & apstrDbName & ".syscolumns.id"
	xSql = xSql & " WHERE " & apstrDbName & ".sysobjects.name = 'VS_未検品伝票DL'"
	xSql = xSql & "   AND " & apstrDbName & ".syscolumns.colorder IN (" & Request("chkKoumoku") & ")"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       " & apstrDbName & ".syscolumns.colorder"
	'検索データの取得
	Select Case cfMkArraySearchData(xSql,xCnt,xField,False)
		Case SQL_NG
		'DBエラー
			Call csOutputLogTxt(Err.number, "afMakeDLSQL(download.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asErrorHTML(SQL_NG)
			Exit Function
		Case SQL_DATA_NONE
		'データ無し
			Call asErrorHTML(SQL_NG)
			Exit Function
		Case SQL_SUCCESS
	End Select
	xSum = Split(Request("hidSum"),",")
	xAvg = Split(Request("hidAvg"),",")
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ２．SQL文作成
	xSelect = ""
	xGroup  = ""
	xIdx    = 0
	'@@@@@@@@@@@@@ 2-1．SELECT対象項目、GROUP BY対象項目
	Do Until xIdx > xCnt - 1
		If xSelect <> "" Then
			xSelect = xSelect & ","
		End If
		xFlg = 0

		'集計項目
		If CStr(Request("hidSum")) <> "" Then
			'集計項目が画面表示されている場合
			For xLoopCnt = 0 To Ubound(xSum)
				If CInt(xSum(xLoopCnt)) = CInt(xField(1,xIdx)) Then
					'集計項目としてSELECT項目に追加
					xSelect = xSelect & "SUM(" & xField(0,xIdx) & ")"
					xFlg = 1
					Exit For
				End If
			Next
		End If

		'設定値項目
		If CStr(Request("hidAvg")) <> "" Then
			'設定値項目が画面表示されている場合
			For xLoopCnt = 0 To Ubound(xAvg)
				If CInt(xAvg(xLoopCnt)) = CInt(xField(1,xIdx)) Then
					'設定値項目としてSELECT項目に追加
					Select Case CStr(Request("rdoAvg"))
					Case "0"
						'集計無し
						Exit For
					Case "1"
						'平均値
						xSelect = xSelect & "AVG(" & xField(0,xIdx) & ")"
					Case "2"
						'最高値
						xSelect = xSelect & "MAX(" & xField(0,xIdx) & ")"
					Case "3"
						'最安値
						xSelect = xSelect & "MIN(" & xField(0,xIdx) & ")"
					End Select
					xFlg = 1
					Exit For
				End If
			Next
		End If

		'通常項目
		If xFlg<>1 Then
			If InStr(1,xField(0,xIdx),"食材CD") And aplngSyokuzaiKakko = 1 Then
				'食材CDを括弧付きにする
				xSelect = xSelect & "'[' + " & xField(0,xIdx) & " + ']'"
			Else
				xSelect = xSelect & xField(0,xIdx)
			End If

			'GROUP BY の設定
			If xGroup <> "" Then
				xGroup= xGroup & ","
			End If
			xGroup = xGroup & xField(0,xIdx)
		End If

		'DL項目名を設定
		xDLKoumoku = xDLKoumoku & "," & xField(0,xIdx)
		xIdx = xIdx + 1
	Loop

	'SELECT項目の設定
	xSelect = xSelect + ",''"

	'GROUP BY の設定
	If xGroup<>"" Then
		xGroup = " GROUP BY " & xGroup 
	End If


	'@@@@@@@@@@@@@ 2-2．WHERE検索条件
	'日付
	xWhere = Request("rdoDatePtn") & " >= '" & Request("hidFromDate") & "'"
	xWhere = xWhere & " AND " & Request("rdoDatePtn") & " <= '" & Request("hidToDate") & "'"
	'出荷確定
	Select Case CStr(Request("rdoShukka"))
	Case "0"
		'済
		xWhere = xWhere &  " AND 出荷確定ﾌﾗｸﾞ = 1 "
	Case "1"
		'未
		xWhere = xWhere &  " AND 出荷確定ﾌﾗｸﾞ = 0 "
	Case "2"
		'全て
	End Select
	'伝票
	Select Case CStr(Request("rdoDenpyo"))
	Case "1"
		'発注入力分
		xWhere = xWhere &  " AND 発注日 <> '' "
	Case "4"
		'新規伝票
		xWhere = xWhere &  " AND 発注日 = '' "
	Case "2"
		'追加伝票
		xWhere = xWhere &  " AND 発注日 = '' "
		xWhere = xWhere &  " AND 伝票区分 = 0 "
	Case "3"
		'返品伝票
		xWhere = xWhere &  " AND 伝票区分 = 1 "
	End Select

	'地区
	If Left(Request("selChiku"),8) <> "NOSELECT" Then
		xWhere = xWhere &  " AND 地区CD IN (" & Request("selChiku") & ")"
	End If
	'業態
	If Left(Request("selGyotai"),8) <> "NOSELECT" Then
		xWhere = xWhere &  " AND 業態CD IN (" & Request("selGyotai") & ")"
	End If
	'店舗
	If Left(Request("selTenpo"),8) <> "NOSELECT" Then
		xWhere = xWhere &  " AND 店舗CD IN (" & Request("selTenpo") & ")"
	End If
	'部門
	If Left(Request("selBumon"),8) <> "NOSELECT" Then
		xBumon = Split(Request("selBumon"),",")
		xWhere = xWhere &  " AND LEFT('000'+CONVERT(VARCHAR,部門CD),4) + 部門名称 IN ("
		For xIdx = 0 To Ubound(xBumon)
			If xIdx <> 0 Then
				xWhere = xWhere & ","
			End If
			xWhere = xWhere & "'" & Trim(xBumon(xIdx)) & "'"
		Next
		xWhere = xWhere & ")"
	End If
	'仕入先CD
	If Left(Request("selShiire"),8) <> "NOSELECT" Then
		xWhere = xWhere &  " AND 仕入先CD IN (" & Request("selShiire") & ")"
	End If
	'科目CD
	If Left(Request("selKamoku"),8) <> "NOSELECT" Then
		xWhere = xWhere &  " AND 科目CD IN (" & Request("selKamoku") & ")"
	End If
	'分類CD
	If Left(Request("selDBunrui"),8) <> "NOSELECT" Then
		xWhere = xWhere &  " AND CONVERT(varchar,大分類CD)+RIGHT('000'+CONVERT(varchar,中分類CD),4) IN (" & Request("selDBunrui") & ")"
	End If
	'食材CDFrom
	If CStr(Request("txtSyokuFrom")) <> "" Then
		xWhere = xWhere &  " AND 企業食材CD >= '" & Request("txtSyokuFrom") & "'"
	End If
	'食材CDTo
	If CStr(Request("txtSyokuTo")) <> "" Then
		xWhere = xWhere &  " AND 企業食材CD <= '" & Request("txtSyokuTo") & "'"
	End If
	'食材名称
	If CStr(Request("txtSyokuNm")) <> "" Then
		xWhere = xWhere &  " AND 企業食材名称 LIKE '%" & Request("txtSyokuNm") & "%'"
	End If

	'@@@@@@@@@@@@@ 2-3．WHERE / INNER JOIN構築
	xInnerJoin = ""
	If CStr(Request("selKigyo")) = "" Or CStr(Request("selKigyo")) = CStr(aplngKigyoCd) Then
		'自社（既存動作）
		xWhere = " 企業CD = " & aplngKigyoCd & " AND " & xWhere
	ElseIf CStr(Request("selKigyo")) = "NOSELECT" Then
		'自社＋FCジー企業
		xInnerJoin = xInnerJoin & " INNER JOIN"
		xInnerJoin = xInnerJoin & "       (SELECT 企業CD AS W_店舗_企業CD"
		xInnerJoin = xInnerJoin & "             , 店舗CD AS W_店舗_店舗CD"
		xInnerJoin = xInnerJoin & "          FROM " & apstrDbName & ".M_店舗"
		xInnerJoin = xInnerJoin & "         WHERE 企業CD = " & aplngKigyoCd
		xInnerJoin = xInnerJoin & "            OR FCｻﾞｰ企業CD = " & aplngKigyoCd
		xInnerJoin = xInnerJoin & "       ) AS W_店舗"
		xInnerJoin = xInnerJoin & "    ON W_店舗_企業CD = VS_未検品伝票DL.企業CD"
		xInnerJoin = xInnerJoin & "   AND W_店舗_店舗CD = VS_未検品伝票DL.店舗CD"
	Else
		'FCジー企業指定
		xInnerJoin = xInnerJoin & " INNER JOIN"
		xInnerJoin = xInnerJoin & "       (SELECT 企業CD AS W_店舗_企業CD"
		xInnerJoin = xInnerJoin & "             , 店舗CD AS W_店舗_店舗CD"
		xInnerJoin = xInnerJoin & "          FROM " & apstrDbName & ".M_店舗"
		xInnerJoin = xInnerJoin & "         WHERE 企業CD = " & Request("selKigyo")
		xInnerJoin = xInnerJoin & "           AND FCｻﾞｰ企業CD = " & aplngKigyoCd
		xInnerJoin = xInnerJoin & "       ) AS W_店舗"
		xInnerJoin = xInnerJoin & "    ON W_店舗_企業CD = VS_未検品伝票DL.企業CD"
		xInnerJoin = xInnerJoin & "   AND W_店舗_店舗CD = VS_未検品伝票DL.店舗CD"

		xWhere = " 企業CD = " & Request("selKigyo") & " AND " & xWhere
	End If


	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ３．戻り値をセット
	rSelect = xSelect
	rGroup  = xGroup
	rWhere  = xWhere
	rInnerJoin = xInnerJoin
	rDLKoumoku = xDLKoumoku


	afMakeDLSQL = True
	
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
	xSql = "SELECT MAX(ﾊﾟﾀｰﾝID) FROM M_未検品伝票集計ﾊﾟﾀｰﾝ管理 "
	xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
	xSql = xSql & "   AND 更新ﾕｰｻﾞID = '" & Session("LogonID") & "'"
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
	xSql = "SELECT ﾊﾟﾀｰﾝID FROM M_未検品伝票集計ﾊﾟﾀｰﾝ管理 "
	xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
	xSql = xSql & "   AND 更新ﾕｰｻﾞID = '" & Session("LogonID") & "'"
	xSql = xSql & "   AND ﾊﾟﾀｰﾝ名称 = '" & apstrDLPatternNM & "'"
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTemp, false)
		Case SQL_SUCCESS
			' 既に登録があるので更新処理実行
			xMaxId = xTemp(0, 0)

			xSql = "DELETE FROM M_未検品伝票集計ﾊﾟﾀｰﾝ管理 "
			xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
			xSql = xSql & "   AND 更新ﾕｰｻﾞID = '" & Session("LogonID") & "'"
			xSql = xSql & "   AND ﾊﾟﾀｰﾝID = " & xMaxId
			xSql = xSql & "   AND ﾊﾟﾀｰﾝ名称 = '" & apstrDLPatternNM & "'"
			objConn.Execute xSql
			If Err <> 0 Then
				Call csOutputLogTxt(Err.Number, "afUpdateDLPattern(download.asp) " & Err.Description & "：" & xSql, "Error", SESSION("PROCID"))
				Exit Function
			End If

			xSql = "DELETE FROM M_未検品伝票DLﾊﾟﾀｰﾝ管理 "
			xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
			xSql = xSql & "   AND 更新ﾕｰｻﾞID = '" & Session("LogonID") & "'"
			xSql = xSql & "   AND ﾊﾟﾀｰﾝID = " & xMaxId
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

	xSql = "INSERT INTO M_未検品伝票集計ﾊﾟﾀｰﾝ管理("
	xSql = xSql & "   企業CD "
	xSql = xSql & " , 更新ﾕｰｻﾞID "
	xSql = xSql & " , ﾊﾟﾀｰﾝID "
	xSql = xSql & " , ﾊﾟﾀｰﾝ名称 "
	xSql = xSql & " , 集計_企業 "
	xSql = xSql & " , 集計_地区 "
	xSql = xSql & " , 集計_業態 "
	xSql = xSql & " , 集計_店舗 "
	xSql = xSql & " , 集計_部門 "
	xSql = xSql & " , 集計_日付 "
	xSql = xSql & " , 集計_仕入先 "
	xSql = xSql & " , 集計_科目 "
	xSql = xSql & " , 集計_伝票 "
	xSql = xSql & " , 集計_伝票明細 "
	xSql = xSql & " , 集計_大分類 "
	xSql = xSql & " , 集計_中分類 "
	xSql = xSql & " , 集計_食材 "
	xSql = xSql & " , ﾕｰｻﾞID "
	xSql = xSql & " , 更新日付 "
	xSql = xSql & " ) VALUES ( "
	xSql = xSql &          aplngKigyoCd
	xSql = xSql & " , '" & Session("LogonID") & "'"
	xSql = xSql & " , "  & xMaxId
	xSql = xSql & " , '" & apstrDLPatternNM & "'"
	xSql = xSql & " , "  & aplngSKigyo
	xSql = xSql & " , "  & aplngSTiku
	xSql = xSql & " , "  & aplngSGyotai
	xSql = xSql & " , "  & aplngSTenpo
	xSql = xSql & " , "  & aplngSBumon
	xSql = xSql & " , "  & aplngSHiduke
	xSql = xSql & " , "  & aplngSSiiresaki
	xSql = xSql & " , "  & aplngSKamoku
	xSql = xSql & " , "  & aplngSDenpyo
	xSql = xSql & " , "  & aplngSDenpyoM
	xSql = xSql & " , "  & aplngSDBunrui
	xSql = xSql & " , "  & aplngSTBunrui
	xSql = xSql & " , "  & aplngSSyokuzai
	xSql = xSql & " , '" & Session("LogonID") & "'"
	xSql = xSql & " , '"  & apstrWkTime & "'"
	xSql = xSql & ") "
	objConn.Execute xSql
	If Err <> 0 Then
		Call csOutputLogTxt(Err.Number, "afUpdateDLPattern(download.asp) " & Err.Description & "：" & xSql, "Error", SESSION("PROCID"))
		Exit Function
	End If

	For xIdx = 0 To UBound(xField, 2)
		xSql = "INSERT INTO M_未検品伝票DLﾊﾟﾀｰﾝ管理( "
		xSql = xSql & "   利用区分 "
		xSql = xSql & " , 項目列番 "
		xSql = xSql & " , 企業CD "
		xSql = xSql & " , 更新ﾕｰｻﾞID "
		xSql = xSql & " , ﾊﾟﾀｰﾝID "
		xSql = xSql & " , ﾕｰｻﾞID "
		xSql = xSql & " , 更新日付 "
		xSql = xSql & ") "
		xSql = xSql & " SELECT "
		xSql = xSql & "   利用区分 "
		xSql = xSql & " , 項目列番 "
		xSql = xSql & " , "  & aplngKigyoCd
		xSql = xSql & " , '" & Session("LogonID") & "'"
		xSql = xSql & " , "  & xMaxId
		xSql = xSql & " , '" & Session("LogonID") & "'"
		xSql = xSql & " , '" & apstrWkTime & "'"
		xSql = xSql & "   FROM (SELECT * FROM M_未検品伝票DL管理 WHERE 利用区分 = 0 AND 企業CD = 0 "
		xSql = xSql & "   UNION SELECT * FROM M_未検品伝票DL管理 WHERE 利用区分 = " & apintComType
		xSql = xSql & "   UNION SELECT * FROM M_未検品伝票DL管理 WHERE 利用区分 = 0 AND 企業CD = " & aplngKigyoCd
		xSql = xSql & "   UNION SELECT * FROM M_未検品伝票DL管理 WHERE 利用区分 = " & apintComType & " AND 企業CD = " & aplngKigyoCd
		xSql = xSql & "        ) AS TBL_DL "
		xSql = xSql & "  WHERE 表示順位 = " & xField(1, xIdx)
		xSql = xSql & "    AND DL項目名 = '" & xField(0, xIdx) & "'"
		objConn.Execute xSql
		If Err <> 0 Then
			Call csOutputLogTxt(Err.Number, "afUpdateDLPattern(download.asp) " & Err.Description & "：" & xSql, "Error", SESSION("PROCID"))
			Exit Function
		End If
	Next

	afUpdateDLPattern = True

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
	
	xCommand = Right("00000000000000000000" & session.SessionID,20)	'セッションID
	xCommand = xCommand & apstrWkTime & ASPIT_TYPE					'更新日付
	
	Set wshShell = Server.CreateObject("WScript.Shell")
	wshShell.Run SERVER_EXEPATH & "gmf515.exe " & xCommand
	Set wshShell = Nothing
	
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
'*  版数        : 001
'*  機能概要    : CABファイルのダウンロード
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2004/10/04 Ver 001 版数を001とする  by 山村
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
		Call asErrorHTML(SQL_DATA_NONE)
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
	set objBASP = nothing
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
	<META HTTP-EQUIV="Refresh" CONTENT="10;URL=download.asp?hidPhase=2&hidWkTime=<%=apstrWkTime%>&txtDLName=<%=apstrCsvNm%>">
	<table WIDTH="100%" HEIGHT="100%">
	<tr VALIGN="middle">
		<td ALIGN="center">
		<table BORDER="1" CELLSPACING="1" CELLPADDING="0"
		 BORDERCOLOR="<% = PURCHASE_TABLE_BORDERCOLOR %>"
		 BORDERCOLORDARK="<% = PURCHASE_TABLE_BORDERCOLORDARK %>"
		 BORDERCOLORLIGHT="<% = PURCHASE_TABLE_BORDERCOLORLIGHT %>">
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
