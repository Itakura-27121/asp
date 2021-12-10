<%@ Language=VBScript %>
<%Option Explicit%>
<%Response.Buffer = TRUE%>
<%
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp" -->
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<%
'************************************************************************
'*  ファイル名  : crw.asp
'*  機能概要    : レポート表示
'*  備考        :
'*  更新履歴    : 2008/03/21 Ver 001 版数を001とする  by 姫原
'*              : 2008/12/04 Ver 8.11.18 購入先の追加/CSVダウンロードの追加/店舗毎の締による修正 by 北原
'*              : 2010/03/26 Ver 003 帳票SVF化対応、ｼﾞｰ/ｻﾞｰ/SVR機能追加、閉店店舗対応 by 鈴木
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************
	'■ 変数宣言
	Dim apintErrCd
	Dim apblnFlgDL			'ダウンロード処理フラグ
	Dim apstrSysDate		'システム日時
	Dim apstrSessionID		'セッションID
	Dim apstrProcId			'プログラムID
	Dim apstrLogonUserID	'ログオンユーザID
	Dim apstrLogonKigyoCd	'ログオン企業CD
	Dim apstrLogonTenpoCd	'ログオン店舗CD
	Dim apstrLogonComType	'ログオン企業区分
	'前画面入力値
	Dim apstrReqSelKigyoCd	'選択企業CD(0:選択なし)
	Dim apstrReqSelTenpoCd	'選択店舗CD(NOSELECT:選択なし) ※カンマ区切り ※通常時は店舗CD、FC/SVR機能時は企業CD+店舗CDの12桁
	Dim apstrReqTaisyouYM	'対象年月(YYYY/MM)
	Dim apintReqMeisaiKbn	'明細出力区分(0:無 1:有)
	'企業毎ループ処理用変数
	Dim aparrLoopKigyoCdList()		'処理対象企業CDの配列
	Dim apstrLoopKigyoCd			'企業CD
	Dim apstrLoopGetsudoDateFrom	'月度開始年月日(YYYY/MM/DD)
	Dim apstrLoopGetsudoDateTo		'月度終了年月日(YYYY/MM/DD)
	Dim apstrLoopTenpoCd			'店舗CD ※カンマ区切り
	Dim apstrDownloadSql			'ダウンロードデータ取得用SQL			
	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GF_STYLESHEET %>">
<script language="javascript">
<!--
// ブラウザの戻るボタンを無効化
history.forward();

function ajPrevOn()
{
	parent.fraCommand.imgKensaku.removeAttribute("disabled");
	parent.fraCommand.imgKensaku.src="../images/preview.gif";
}

-->
</script>
<%
	
	'主処理
	Call asMain
%>

<%
Sub asMain()
'************************************************************************
'*  関数名		: Sub asMain() 
'*  版数		: 003
'*  機能概要	: メイン処理
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		: 
'*  更新履歴	: 2008/03/21 Ver 001 版数を001とする  by 姫原
'*				: 2008/12/03 Ver 002 CSVダウンロードの追加/店舗毎の締による修正  by 北原
'*				: 2010/03/26 Ver 003 帳票SVF化対応、ｼﾞｰ/ｻﾞｰ/SVR機能追加 by 鈴木
''************************************************************************
	Dim xIdx
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'--------------------------------------
	' ｾｯｼｮﾝ/ｼｽﾃﾑ値を取得
	'--------------------------------------
	apstrSessionID	  = Trim(CStr(Session.SessionID))			'セッションID
	apstrLogonUserID  = Trim(CStr(Request("hidUserId")))		'ユーザID
	apstrProcId       = Trim(CStr(Request("hidProcId")))		'プログラムID
	apstrLogonKigyoCd = Trim(CStr(Request("hidLogonKigyoCd")))	'ログオン企業CD
	apstrLogonTenpoCd = Trim(CStr(Request("hidLogonTenpoCd")))	'ログオン店舗CD
	apstrLogonComType = Trim(CStr(Request("hidLogonComType")))	'ログオン企業区分
	apstrSysDate      = cfSetDatetime()							'システム日時
	apblnFlgDL        = (Trim(CStr(Request("DownLoadFlg"))) = "1")
	
	'******* 進捗バー初期化 *******
	If Not apblnFlgDL Then
	    Call csSetPGSTATUS_H()	
		apcntStatus = 20
	End If
	
	'DB接続
	Call cfConnectDatabase
	
	'操作監視履歴に開始時刻を記録
	If PG_KANSHI = "ON" And Not apblnFlgDL Then
		Call cfSrchWriteLog(False, apstrSysDate)
	End If
	
	'******* 進捗バー + 2 *******
	If Not apblnFlgDL Then
		Call csSetPGSTATUS_Bar(2)
	End If
	
	
	'--------------------------------------
	' 前画面入力値を取得
	'--------------------------------------
	apstrReqTaisyouYM  = Trim(CStr(Request("Taisho_Year"))) & "/" & Trim(CStr(Request("Taisho_Month")))
	apintReqMeisaiKbn  = CInt(Trim(CStr(Request("hidMeisai"))))
	apstrReqSelKigyoCd = Replace(Trim(CStr(Request("selKigyo"))), " ", "")
	apstrReqSelTenpoCd = Replace(Trim(CStr(Request("selTenpo"))), " ", "")
	'店舗選択無しの場合、全店舗分のCSV文字列を取得する
	If InStr(apstrReqSelTenpoCd, "NOSELECT") <> 0 Then
		If Not cfGetTenpoCSV(apstrLogonKigyoCd, apstrLogonUserID, 0, Right(apstrProcId, 1), apstrReqSelTenpoCd, True, True, "", False) Then
			Call csOutputLogTxt(err.number, "asMain(crw.asp):店舗CSV取得ｴﾗｰ", "Error", "gfr160")
			apintErrCd = 99
			Call asErrorHTML()
			Call cfCloseDatabase
			Exit Sub
		End If
	Else
		'各コードをｼﾝｸﾞﾙｸｫｰﾄで囲う(SQL実行時のｵｰﾊﾞｰﾌﾛｰ回避のため)
		apstrReqSelTenpoCd = "'" & Replace(apstrReqSelTenpoCd, ",", "','") & "'"
	End If
	
	'******* 進捗バー + 2 *******
	If Not apblnFlgDL Then
		Call csSetPGSTATUS_Bar(2)
	End If
	
	
	'--------------------------------------
	' 処理対象の企業一覧を取得
	'--------------------------------------
	If Not afGetLoopKigyoList() Then
		Call asErrorHTML()
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'******* 進捗バー + 2 *******
	If Not apblnFlgDL Then
		Call csSetPGSTATUS_Bar(2)
	End If
	
	
	'--------------------------------------
	' 企業毎処理を実行
	'--------------------------------------
	apstrDownloadSql = ""
    For xIdx = 0 To UBound(aparrLoopKigyoCdList)
		
		'ループ変数に値をセット
		apstrLoopKigyoCd         = aparrLoopKigyoCdList(xIdx)
		apstrLoopGetsudoDateFrom = ""
		apstrLoopGetsudoDateTo   = ""
		apstrLoopTenpoCd         = ""
		
		'処理対象期間、店舗CDを取得
		If Not afGetKikan() Then
			Call asErrorHTML()
			Call cfCloseDatabase
			Exit Sub
		End If
		
		'処理対象店舗が存在する場合のみ処理実行
		If apstrLoopTenpoCd <> "" Then
			
			If apblnFlgDL Then
				'ダウンロードの場合
				Call asAppendDownloadSql
			Else
				'プレビューの場合
				If Not afInsertWorkData() Then
					Call asErrorHTML()
					Call cfCloseDatabase
					Exit Sub
				End If
			End If
			
		End If
		
		'******* 進捗バー + 1 *******
		If Not apblnFlgDL Then
			If Not apblnFlgDL Then
				Call csSetPGSTATUS_Bar(1)
			End If
		End If
		
	Next
	
	'******* 進捗バー + 2 *******
	If Not apblnFlgDL Then
		Call csSetPGSTATUS_Bar(2)
	End If
	
	
	'--------------------------------------
	' ダウンロード、帳票表示処理を実行
	'--------------------------------------
	If apblnFlgDL Then
		'ダウンロードの場合
		If Not afDownLoad() Then
			Call asErrorHTML()
			Call cfCloseDatabase
			Exit Sub
		End If
	Else
		'プレビューの場合
		
		'帳票表示名設定
		If Not afUpdateWorkDataDisplayName Then
			Call asErrorHTML()
			Call cfCloseDatabase
			Exit Sub
		End If
		
		'******* 進捗バー + 2 *******
		If Not apblnFlgDL Then
			Call csSetPGSTATUS_Bar(2)
		End If
		
		'帳票出力
		If Not afOpenRpt() Then
			Call asErrorHTML()
			Call cfCloseDatabase
			Exit Sub
		End If
	
	End If
	
	'DB接続解除
	Call cfCloseDatabase
	
End Sub
%>

<%
Function afGetLoopKigyoList() 
'************************************************************************
'*  関数名		: Function afGetLoopKigyoList()
'*  版数		: 003
'*  機能概要	: 処理対象企業の一覧を取得
'*  引数		: 無し
'*  戻り値		: True:正常 False:異常
'*  備考		:
'*  更新履歴	: 2010/03/26 Ver 001 新規作成 by 鈴木
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xintTempDataCnt
	Dim xarrTempDataTbl()
	
	afGetLoopKigyoList = False
	
	xSql = ""
	xSql = xSql & "SELECT DISTINCT 企業CD"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & " WHERE 1 = 1"
	If apstrReqSelKigyoCd <> "0" Then
		xSql = xSql & "   AND 企業CD = " & apstrReqSelKigyoCd
	End If
	If Right(apstrProcId, 1) = "0" Then
		'通常機能時
		xSql = xSql & "   AND 店舗CD  IN (" & apstrReqSelTenpoCd & ")"
	Else
		'FC/SVR機能時
		xSql = xSql & "   AND Right('0000000' + Convert(Varchar, 企業CD), 8)"
		xSql = xSql & "       + Right('000'   + Convert(Varchar, 店舗CD), 4) IN (" & apstrReqSelTenpoCd & ") "
	End If
	Select Case cfMkArraySearchData(xSql, xintTempDataCnt, xarrTempDataTbl, false)
		Case SQL_NG
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afGetLoopKigyoList(crw.asp):" & err.Description, "Error","gfr160")
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = 10
			Exit Function
	End Select
	
	'企業配列に追加
	Redim aparrLoopKigyoCdList(xintTempDataCnt - 1)
	For xIdx = 0 To xintTempDataCnt - 1
		aparrLoopKigyoCdList(xIdx) = xarrTempDataTbl(0, xIdx)
	Next
	
	'正常終了
	afGetLoopKigyoList = True
End Function
%>

<%
Function afGetKikan() 
'************************************************************************
'*  関数名		: Function afGetKikan()
'*  版数		: 003
'*  機能概要	: 処理対象期間、店舗を取得
'*  引数		: 無し
'*  戻り値		: True:正常 False:異常
'*  備考		:
'*  更新履歴	: 2008/03/21 Rev 8.3.21 新規作成
'*				: 2008/12/03 Ver 8.11.18 店舗毎の締による修正 by 北原
'*				: 2010/03/26 Ver 003 ｼﾞｰ/ｻﾞｰ/SVR機能追加 by 鈴木
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xintTempDataCnt
	Dim xarrTempDataTbl()
	Dim xShimeDay	'締日
	Dim xFlgGetsudo	'月度ﾌﾗｸﾞ
	Dim xstrShimeYM	'締年月
	
On Error Resume Next

	afGetKikan = False
	
	'M_小口現金基本のデータを取得
	xSql = " SELECT 締日,月度ﾌﾗｸﾞ FROM M_小口現金基本 WHERE 企業CD = " & apstrLoopKigyoCd
	Select Case cfMkArraySearchData(xSql, xintTempDataCnt, xarrTempDataTbl, false)
		Case SQL_NG
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afGetKikan(crw.asp):" & err.Description, "Error","gfr160")
			Exit Function
		Case SQL_DATA_NONE
			If apstrReqSelKigyoCd = "0" Then
				'選択企業なしの場合、次の企業ループに移る
				afGetKikan = True
				Exit Function
			Else
				'選択企業ありの場合、メッセージ表示
				apintErrCd = 2
				Exit Function
			End If
	End Select
	
	'月度の開始日、終了日、締年月を取得
	xShimeDay   = xarrTempDataTbl(0,0)
	xFlgGetsudo = xarrTempDataTbl(1,0)
	Call csGetGetudoDate(apstrReqTaisyouYM, xShimeDay, xFlgGetsudo, apstrLoopGetsudoDateFrom, apstrLoopGetsudoDateTo)
	xstrShimeYM = Left(apstrLoopGetsudoDateTo, 7)
	
	'処理対象店舗一覧を取得
	xSql = ""
	xSql = xSql & "SELECT 店舗CD"
	xSql = xSql & "  FROM F_小口現金締F" 
	xSql = xSql & " WHERE 企業CD = " & apstrLoopKigyoCd
	If Right(apstrProcId, 1) = "0" Then
		'通常機能時
		xSql = xSql & "   AND 店舗CD  IN (" & apstrReqSelTenpoCd & ")"
	Else
		'FC/SVR機能時
		xSql = xSql & "   AND Right('0000000' + Convert(Varchar, 企業CD), 8)"
		xSql = xSql & "       + Right('000'   + Convert(Varchar, 店舗CD), 4) IN (" & apstrReqSelTenpoCd & ") "
	End If
	xSql = xSql & "   AND LEFT(F_小口現金締F.締年月日, 7) = '" & xstrShimeYM & "'"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xintTempDataCnt, xarrTempDataTbl, False)
		Case SQL_NG
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afGetKikan(crw.asp):" & err.Description, "Error", "gfr160")
			Exit Function
		Case SQL_DATA_NONE
			If apstrReqSelKigyoCd = "0" Then
				'選択企業なしの場合、次の企業ループに移る
				afGetKikan = True
				Exit Function
			Else
				'選択企業ありの場合、メッセージ表示
				apintErrCd = 1
				Exit Function
			End If
	End Select
	
	'取得店舗一覧をループ変数にセット
	apstrLoopTenpoCd = ""
	For xIdx = 0 To (xintTempDataCnt - 1)
		If xIdx <> 0 Then
			apstrLoopTenpoCd = apstrLoopTenpoCd & ","
		End If
		apstrLoopTenpoCd = apstrLoopTenpoCd & xarrTempDataTbl(0, xIdx)
	Next
	
	afGetKikan = True

End Function
%>

<%
Function afInsertWorkData()
'************************************************************************
'*  関数名		: Function afInsertWorkData()
'*  版数		: 001
'*  機能概要	: ワークテーブルにデータ登録
'*  引数		: 
'*  戻り値		: True:正常 False:異常
'*  備考		:
'*  更新履歴	: 2008/03/21 Rev 8.3.21 新規作成
'*				: 2008/12/03 Ver 001 購入先の追加/店舗毎の締による修正  by 北原
'*				: 2010/03/26 Ver 003 SVF化、ｼﾞｰ/ｻﾞｰ/SVR機能追加 by 鈴木
'************************************************************************
	Dim xSql
	
	afInsertWorkData = False

On Error Resume Next
	
	'SQL作成
	xSql = ""
	xSql = xSql & "INSERT INTO SVF_小口現金出納帳 "
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 表示ﾌﾗｸﾞ"
	xSql = xSql & "     , 購入日"
	xSql = xSql & "     , 科目CD"
	xSql = xSql & "     , 科目名"
	xSql = xSql & "     , 品目"
	xSql = xSql & "     , 入金額"
	xSql = xSql & "     , 出金額"
	xSql = xSql & "     , 残高"
	xSql = xSql & "     , 購入先"
	xSql = xSql & "     ) "
	'******* 前月残高 *******
	xSql = xSql & "SELECT '" & apstrSessionID & "'"
	xSql = xSql & "     , '" & apstrSysDate & "'"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 0  AS 表示ﾌﾗｸﾞ"
	xSql = xSql & "     , '' AS 年月日"
	xSql = xSql & "     , 0  AS 科目CD"
	xSql = xSql & "     , '<<前月残高>>' AS 科目名称"
	xSql = xSql & "     , '' AS 品目"
	xSql = xSql & "     , NULL AS 入金額"
	xSql = xSql & "     , NULL AS 出金額"
	xSql = xSql & "     , Round(前月残高, 0) AS 残高"
	xSql = xSql & "     , '' AS 購入先"
	xSql = xSql & "  FROM F_小口現金締F"
	xSql = xSql & " WHERE 企業CD =   " & apstrLoopKigyoCd
	xSql = xSql & "   AND 店舗CD IN (" & apstrLoopTenpoCd & ")"
	xSql = xSql & "   AND LEFT(締年月日, 7) = '" & Left(apstrLoopGetsudoDateTo, 7) & "'"
	If apintReqMeisaiKbn = 1 Then
		'明細有りの場合
		'******* 小口入金 *******
		xSql = xSql & " UNION ALL "
		xSql = xSql & "SELECT '" & apstrSessionID & "' SESSIONID"
		xSql = xSql & "     , '" & apstrSysDate & "'"
		xSql = xSql & "     , 企業CD"
		xSql = xSql & "     , 店舗CD"
		xSql = xSql & "     , 1          AS 表示ﾌﾗｸﾞ"
		xSql = xSql & "     , 年月日     AS 年月日"
		xSql = xSql & "     , 0          AS 科目CD"
		xSql = xSql & "     , '小口入金' AS 科目名称"
		xSql = xSql & "     , ''         AS 品目"
		xSql = xSql & "     , 金額       AS 入金額"
		xSql = xSql & "     , NULL       AS 出金額"
		xSql = xSql & "     , 金額       AS 残高"
		xSql = xSql & "     , ''         AS 購入先名"
		xSql = xSql & "  FROM F_小口現金入金F"
		xSql = xSql & " WHERE 企業CD =   " & apstrLoopKigyoCd
		xSql = xSql & "   AND 店舗CD IN (" & apstrLoopTenpoCd & ")"
		xSql = xSql & "   AND 年月日 >= '" & apstrLoopGetsudoDateFrom & "'"
		xSql = xSql & "   AND 年月日 <= '" & apstrLoopGetsudoDateTo & "'"
		'******* 明細 *******
		xSql = xSql & " UNION ALL "
		xSql = xSql & "SELECT '" & apstrSessionID & "'"
		xSql = xSql & "     , '" & apstrSysDate & "'"
		xSql = xSql & "     , 出金F.企業CD"
		xSql = xSql & "     , 出金F.店舗CD"
		xSql = xSql & "     , 2              AS 表示ﾌﾗｸﾞ"
		xSql = xSql & "     , 出金F.年月日   AS 年月日"
		xSql = xSql & "     , 科目M.科目CD   AS 科目CD"
		xSql = xSql & "     , 科目M.科目名称 AS 科目名称"
		xSql = xSql & "     , 品目           AS 品目"
		xSql = xSql & "     , NULL           AS 入金額"
		xSql = xSql & "     , 金額           AS 出金額"
		xSql = xSql & "     , -金額          AS 残高"
		xSql = xSql & "     , 出金F.購入先名 AS 購入先名"
		xSql = xSql & "  FROM F_小口現金出金F 出金F"
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       M_小口現金科目 科目M"
		xSql = xSql & "    ON 出金F.企業CD = 科目M.企業CD"
		xSql = xSql & "   AND 出金F.科目CD = 科目M.科目CD"
		xSql = xSql & " WHERE 出金F.企業CD =   " & apstrLoopKigyoCd
		xSql = xSql & "   AND 出金F.店舗CD IN (" & apstrLoopTenpoCd & ")"
		xSql = xSql & "   AND 出金F.年月日 >= '" & apstrLoopGetsudoDateFrom & "'"
		xSql = xSql & "   AND 出金F.年月日 <= '" & apstrLoopGetsudoDateTo & "'"
	Else
		'明細なしの場合
		'******* 小口入金 *******
		xSql = xSql & " UNION ALL "
		xSql = xSql & "SELECT '" & apstrSessionID & "'"
		xSql = xSql & "     , '" & apstrSysDate & "'"
		xSql = xSql & "     , 企業CD"
		xSql = xSql & "     , 店舗CD"
		xSql = xSql & "     , 1          AS 表示ﾌﾗｸﾞ"
		xSql = xSql & "     , ''         AS 年月日"
		xSql = xSql & "     , 0          AS 科目CD"
		xSql = xSql & "     , '小口入金' AS 科目名称"
		xSql = xSql & "     , ''         AS 品目"
		xSql = xSql & "     , SUM(金額)  AS 入金額"
		xSql = xSql & "     , NULL       AS 出金額"
		xSql = xSql & "     , SUM(金額)  AS 残高"
		xSql = xSql & "     , ''         AS 購入先名"
		xSql = xSql & "  FROM F_小口現金入金F"
		xSql = xSql & " WHERE 企業CD =   " & apstrLoopKigyoCd
		xSql = xSql & "   AND 店舗CD IN (" & apstrLoopTenpoCd & ")"
		xSql = xSql & "   AND 年月日 >= '" & apstrLoopGetsudoDateFrom & "'"
		xSql = xSql & "   AND 年月日 <= '" & apstrLoopGetsudoDateTo & "'"
		xSql = xSql & " GROUP BY"
		xSql = xSql & "       企業CD"
		xSql = xSql & "     , 店舗CD"
		'******* 科目別の計 *******
		xSql = xSql & " UNION ALL "
		xSql = xSql & "SELECT '" & apstrSessionID & "'"
		xSql = xSql & "     , '" & apstrSysDate & "'"
		xSql = xSql & "     , 出金F.企業CD"
		xSql = xSql & "     , 出金F.店舗CD"
		xSql = xSql & "     , CASE 科目M.経費区分"
		xSql = xSql & "            WHEN 0 THEN 2"
		xSql = xSql & "            WHEN 1 THEN 4"
		xSql = xSql & "            WHEN 2 THEN 6"
		xSql = xSql & "        END             AS 表示ﾌﾗｸﾞ"
		xSql = xSql & "     , ''               AS 年月日"
		xSql = xSql & "     , 出金F.科目CD     AS 科目CD"
		xSql = xSql & "     , 科目M.科目名称   AS 科目名称"
		xSql = xSql & "     , ''               AS 品目"
		xSql = xSql & "     , null             AS 入金額"
		xSql = xSql & "     , sum(出金F.金額)  AS 出金額"
		xSql = xSql & "     , -sum(出金F.金額) AS 残高"
		xSql = xSql & "     , ''               AS 購入先名"
		xSql = xSql & "  FROM F_小口現金出金F 出金F"
		xSql = xSql & "     , M_小口現金科目 科目M "
		xSql = xSql & " WHERE 出金F.企業CD = 科目M.企業CD"
		xSql = xSql & "   AND 出金F.科目CD = 科目M.科目CD"
		xSql = xSql & "   AND 科目M.経費区分 IN (0, 1, 2)"
		xSql = xSql & "   AND 出金F.企業CD =   " & apstrLoopKigyoCd
		xSql = xSql & "   AND 出金F.店舗CD IN (" & apstrLoopTenpoCd & ")"
		xSql = xSql & "   AND 出金F.年月日 >= '" & apstrLoopGetsudoDateFrom & "'"
		xSql = xSql & "   AND 出金F.年月日 <= '" & apstrLoopGetsudoDateTo & "'"
		xSql = xSql & " GROUP BY"
		xSql = xSql & "       出金F.企業CD"
		xSql = xSql & "     , 出金F.店舗CD"
		xSql = xSql & "     , 出金F.科目CD"
		xSql = xSql & "     , 科目M.科目名称"
		xSql = xSql & "     , 科目M.経費区分"
		'******* 経費区分別の計 *******
		xSql = xSql & " UNION ALL "
		xSql = xSql & "SELECT '" & apstrSessionID & "'"
		xSql = xSql & "     , '" & apstrSysDate & "'"
		xSql = xSql & "     , 出金F.企業CD"
		xSql = xSql & "     , 出金F.店舗CD"
		xSql = xSql & "     , CASE 科目M.経費区分"
		xSql = xSql & "            WHEN 0 THEN 3"
		xSql = xSql & "            WHEN 1 THEN 5"
		xSql = xSql & "            WHEN 2 THEN 7"
		xSql = xSql & "        END AS 表示ﾌﾗｸﾞ"
		xSql = xSql & "     , ''   AS 年月日"
		xSql = xSql & "     , CASE 科目M.経費区分"
		xSql = xSql & "            WHEN 0 THEN 3"
		xSql = xSql & "            WHEN 1 THEN 5"
		xSql = xSql & "            WHEN 2 THEN 7"
		xSql = xSql & "        END AS 科目CD"
		xSql = xSql & "     , CASE 科目M.経費区分"
		xSql = xSql & "            WHEN 0 THEN '仕入科目計'"
		xSql = xSql & "            WHEN 1 THEN '経費科目計'"
		xSql = xSql & "            WHEN 2 THEN '原価科目計'"
		xSql = xSql & "        END AS 科目名称"
		xSql = xSql & "     , ''              AS 品目"
		xSql = xSql & "     , NULL            AS 入金額"
		xSql = xSql & "     , SUM(出金F.金額) AS 出金額"
		xSql = xSql & "     , 0               AS 残高"
		xSql = xSql & "     , ''              AS 購入先名"
		xSql = xSql & "  FROM F_小口現金出金F 出金F"
		xSql = xSql & "     , M_小口現金科目 科目M"
		xSql = xSql & " WHERE 出金F.企業CD = 科目M.企業CD"
		xSql = xSql & "   AND 出金F.科目CD = 科目M.科目CD"
		xSql = xSql & "   AND 科目M.経費区分 IN (0, 1, 2)"
		xSql = xSql & "   AND 出金F.企業CD =   " & apstrLoopKigyoCd
		xSql = xSql & "   AND 出金F.店舗CD IN (" & apstrLoopTenpoCd & ")"
		xSql = xSql & "   AND 出金F.年月日 >= '" & apstrLoopGetsudoDateFrom & "'"
		xSql = xSql & "   AND 出金F.年月日 <= '" & apstrLoopGetsudoDateTo & "'"
		xSql = xSql & " GROUP BY"
		xSql = xSql & "       出金F.企業CD"
		xSql = xSql & "     , 出金F.店舗CD"
		xSql = xSql & "     , 科目M.経費区分 "
	End If
	'******* 合計 *******
	xSql = xSql & " UNION ALL "
	xSql = xSql & "SELECT '" & apstrSessionID & "'"
	xSql = xSql & "     , '" & apstrSysDate & "'"
	xSql = xSql & "     , M_店舗.企業CD"
	xSql = xSql & "     , M_店舗.店舗CD"
	xSql = xSql & "     , 9            AS 表示ﾌﾗｸﾞ"
	xSql = xSql & "     , '9999/99/99' AS 年月日"
	xSql = xSql & "     , 0            AS 科目CD"
	xSql = xSql & "     , '<<合計>>'   AS 科目名称"
	xSql = xSql & "     , ''           AS 品目"
	xSql = xSql & "     , 入金F.入金額 AS 入金額"
	xSql = xSql & "     , 出金F.出金額 AS 出金額"
	xSql = xSql & "     , 0            AS 残高"
	xSql = xSql & "     , ''           AS 購入先"
	xSql = xSql & "  FROM M_店舗 "
	xSql = xSql & "  LEFT JOIN "
	xSql = xSql & "       (SELECT 企業CD"
	xSql = xSql & "             , 店舗CD 店舗CD"
	xSql = xSql & "             , SUM(金額) 入金額 "
	xSql = xSql & "          FROM F_小口現金入金F  "
	xSql = xSql & "         WHERE 企業CD = " & apstrLogonKigyoCd
	xSql = xSql & "           AND 年月日 BETWEEN '" & apstrLoopGetsudoDateFrom & "' AND '" & apstrLoopGetsudoDateTo & "'"
	xSql = xSql & "         GROUP BY"
	xSql = xSql & "               企業CD"
	xSql = xSql & "             , 店舗CD"
	xSql = xSql & "       ) 入金F"
	xSql = xSql & "    ON 入金F.店舗CD = M_店舗.店舗CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT 店舗CD"
	xSql = xSql & "             , SUM(金額) 出金額"
	xSql = xSql & "          FROM F_小口現金出金F"
	xSql = xSql & "         WHERE 企業CD = " & apstrLogonKigyoCd
	xSql = xSql & "           AND 年月日 BETWEEN '" & apstrLoopGetsudoDateFrom & "' AND '" & apstrLoopGetsudoDateTo & "'"	
	xSql = xSql & "         GROUP BY"
	xSql = xSql & "               店舗CD"
	xSql = xSql & "       ) 出金F "
	xSql = xSql & "    ON 出金F.店舗CD = M_店舗.店舗CD "
	xSql = xSql & " WHERE M_店舗.店舗区分 = 0 "
	xSql = xSql & "   AND M_店舗.企業CD =   " & apstrLoopKigyoCd
	xSql = xSql & "   AND M_店舗.店舗CD IN (" & apstrLoopTenpoCd & ")"
	
	'SQL実行
	objConn.execute xSql
	If err <> 0 Then
		apintErrCd = 99
		Call csOutputLogTxt(err.number, "afInsertWorkData(crw.asp):" & err.Description, "Error", "gfr160")
		Exit Function
	End If
	
	'正常終了
	afInsertWorkData = True
	
End Function
%>


<%
Function afUpdateWorkDataDisplayName()
'************************************************************************
'*  関数名		: afUpdateWorkDataDisplayName() 
'*  版数		: 001
'*  機能概要	: ワークデータの表示企業/店舗名を更新
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		:
'*  更新履歴	: 2010/03/26 Ver 001 新規作成 by 鈴木
'************************************************************************
	Dim xSql
	Dim xstrJoinSql
	Dim xstrItemKigyoCD_L
	Dim xstrItemKigyoNM_L
	Dim xstrItemKigyoDisp_R
	Dim xstrItemTenpoNM

On Error Resume Next
	
	afUpdateWorkDataDisplayName = False
	
	'帳票表示設定を取得
	If Not cfGetRptDispConf(apstrLogonKigyoCd, apstrLogonTenpoCd, apstrLogonComType, "SVF_小口現金出納帳", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'エラー
		Call csOutputLogTxt(err.number, "afUpdateWorkDataDisplayName(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error", "gfr160")
		apintErrCd = 99
		Exit Function
	End If
	
	xSql = ""
	xSql = xSql & "UPDATE SVF_小口現金出納帳"
	xSql = xSql & "   SET 企業CDL   = " & xstrItemKigyoCD_L
	xSql = xSql & "     , 企業名称L = " & xstrItemKigyoNM_L
	xSql = xSql & "     , 店舗名称  = " & xstrItemTenpoNM
	xSql = xSql & "     , 企業名称R = " & xstrItemKigyoDisp_R
	xSql = xSql & "  FROM SVF_小口現金出納帳"
	xSql = xSql & xstrJoinSql
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
	'SQL実行
	objconn.execute xSql
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afUpdateWorkDataDisplayName(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gfr160")
		apintErrCd = 99
		Exit Function
	End If
	
	'正常終了
	afUpdateWorkDataDisplayName = True
End Function
%>


<%
Sub asAppendDownloadSql()
'************************************************************************
'*  関数名		: Sub asAppendDownloadSql()
'*  版数		: 001
'*  機能概要	: ダウンロード用SQL変数にSQL文字列を追記する
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴	: 2010/03/26 Ver 001 新規作成 by 鈴木
'************************************************************************
	Dim xSql
	
	xSql = ""
	
	If apstrDownloadSql <> "" Then
		xSql = xSql & " UNION ALL "
	End If
	
	xSql = xSql & "SELECT M_店舗.店舗名称"
	xSql = xSql & "     , 出金F.年月日"
	xSql = xSql & "     , 科目M.科目CD"
	xSql = xSql & "     , 科目M.科目名称"
	xSql = xSql & "     , 出金F.購入先名"
	xSql = xSql & "     , 品目"
	xSql = xSql & "     , null 入金額"
	xSql = xSql & "     , 金額 出金額"
	xSql = xSql & "     , M_店舗.店舗CD"
	xSql = xSql & "  FROM F_小口現金出金F 出金F"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_小口現金科目 科目M"
	xSql = xSql & "    ON 出金F.企業CD = 科目M.企業CD"
	xSql = xSql & "   AND 出金F.科目CD = 科目M.科目CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_店舗"
	xSql = xSql & "    ON M_店舗.企業CD = 出金F.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = 出金F.店舗CD"
	xSql = xSql & " WHERE 出金F.企業CD =   " & apstrLoopKigyoCd
	xSql = xSql & "   AND 出金F.店舗CD IN (" & apstrLoopTenpoCd & ")"
	xSql = xSql & "   AND 出金F.年月日 >= '" & apstrLoopGetsudoDateFrom & "'"
	xSql = xSql & "   AND 出金F.年月日 <= '" & apstrLoopGetsudoDateTo & "'"
	xSql = xSql & " UNION ALL "
	xSql = xSql & "SELECT M_店舗.店舗名称"
	xSql = xSql & "     , 入金F.年月日"
	xSql = xSql & "     , 0 科目CD"
	xSql = xSql & "     , '小口入金'"
	xSql = xSql & "     , ''"
	xSql = xSql & "     , '' 品目"
	xSql = xSql & "     , 金額 入金額"
	xSql = xSql & "     , null 出金額"
	xSql = xSql & "     , M_店舗.店舗CD"
	xSql = xSql & "  FROM F_小口現金入金F 入金F"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_店舗"
	xSql = xSql & "    ON M_店舗.企業CD = 入金F.企業CD"
	xSql = xSql & "   AND M_店舗.店舗CD = 入金F.店舗CD"
	xSql = xSql & " WHERE 入金F.企業CD =   " & apstrLoopKigyoCd
	xSql = xSql & "   AND 入金F.店舗CD IN (" & apstrLoopTenpoCd & ")"
	xSql = xSql & "   AND 入金F.年月日 >= '" & apstrLoopGetsudoDateFrom & "'"
	xSql = xSql & "   AND 入金F.年月日 <= '" & apstrLoopGetsudoDateTo & "' "
	
	'ダウンロードデータ取得用SQL変数に追記
	apstrDownloadSql = apstrDownloadSql & xSql
	
End Sub
%>

<%
Function afOpenRpt()
'************************************************************************
'*  関数名　　: Function afOpenRpt() 
'*  版数　　　: 001
'*  機能概要　: 帳票表示HTMLの作成
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2010/03/26 Rev 10.3.26 SVF化対応 by 鈴木
'************************************************************************
	Dim xSql
	Dim xobjSvf
	
On Error Resume Next
	
	afOpenRpt = False
		
	'帳票データ抽出用SQL作成
	xSql = ""
	xSql = xSql & "SELECT SVF_小口現金出納帳.* "
	xSql = xSql & "     , Right('0000000' + Convert(Varchar,企業CD), 8) + Right('000' + Convert(Varchar,店舗CD), 4) AS 改ページキー"
	xSql = xSql & "  FROM SVF_小口現金出納帳 "
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'" 
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       CASE WHEN 企業CD = " & apstrLogonKigyoCd & " THEN 0 ELSE 企業CD END"
	xSql = xSql & "     , 店舗CD, 購入日, 表示ﾌﾗｸﾞ, 科目CD, 品目"
	
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afOpenRpt(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gfr160")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = 10
			Exit Function
	End Select
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "gfr160.xml"
	
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	'直接設定
	xobjSvf.AddItemAssign "対象期間" , Left(apstrReqTaisyouYM, 4) & "年" & Right(apstrReqTaisyouYM, 2) & "月度"
	
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(False, apstrSysDate)
	End If
	
	
	'******* 進捗バー 終了 *******
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
	
%>
<script language="javascript">
<!--
	ajPrevOn();
//-->
</script>
<%
	
	'帳票表示HTMLの生成
	If bRunSuccess Then
		Call SendActiveXHTML_PDF(False, "parent.fraCommand.afPreview();")
	Else
		Call SendRunReportError()
	End If
	Call CloseAndCleanUp()
	
	afOpenRpt = True
End Function
%>


<%
Function afDownLoad()
'************************************************************************
'*  関数名　　: Function afDownLoad() 
'*  版数		: 001
'*  機能概要	: ダウンロード実行
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		:
'*  更新履歴	: 2008/12/04 Ver 001 版数を001とする  by 北原
'*				: 2010/03/26 Ver 003 ｼﾞｰ/ｻﾞｰ/SVR機能追加 by 鈴木
'************************************************************************
	Dim xCol
	Dim xRow
	Dim xSqlOrder
	Dim xintTempDataCnt
	Dim xarrTempDataTbl()
	Dim xarrDLDataTbl()
	Dim apstrHeadder(1,7)	'ﾍｯﾀﾞｰ情報
	
	afDownLoad = False
	
	'ダウンロードデータ取得SQLがない場合、処理を行わない
	If apstrDownloadSql = "" Then
		apintErrCd = 10
		Exit Function
	End If
	
	'ﾍｯﾀﾞｰ情報を設定
	apstrHeadder(0, 0)="店舗名"
	apstrHeadder(0, 1)="日付"
	apstrHeadder(0, 2)="科目コード"
	apstrHeadder(0, 3)="科目名"
	apstrHeadder(0, 4)="購入先"
	apstrHeadder(0, 5)="品名"
	apstrHeadder(0, 6)="入金額"
	apstrHeadder(0, 7)="出金額"
	apstrHeadder(1, 0)="0"
	apstrHeadder(1, 1)="0"
	apstrHeadder(1, 2)="1"
	apstrHeadder(1, 3)="0"
	apstrHeadder(1, 4)="0"
	apstrHeadder(1, 5)="0"
	apstrHeadder(1, 6)="1"
	apstrHeadder(1, 7)="1"
	
	'ORDER句を作成
	xSqlOrder = " ORDER BY 店舗CD,年月日,科目M.科目CD,品目 "
	'SQL実行
	Select Case cfMkArraySearchData(apstrDownloadSql & xSqlOrder, xintTempDataCnt, xarrTempDataTbl, False)
		Case SQL_NG
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afDownLoad(crw.asp):" & err.Description, "Error","gfr160")
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = 10
			Exit Function
	End Select
	
	'店舗CDを配列から除去
	Redim xarrDLDataTbl(UBound(xarrTempDataTbl, 1) - 1, UBound(xarrTempDataTbl, 2))
	For xCol = 0 To UBound(xarrTempDataTbl, 1) - 1
		For xRow = 0 To UBound(xarrTempDataTbl, 2)
			xarrDLDataTbl(xCol, xRow) = xarrTempDataTbl(xCol, xRow)
		Next
	Next
	
	'CSVﾀﾞｳﾝﾛｰﾄﾞ関数呼出	
	Call csDownLoad(apstrHeadder, xarrDLDataTbl, "小口現金出納帳", False, False)
	
	'正常終了
	afDownLoad = True
	
End Function
%>


<%
Sub asErrorHTML()
'************************************************************************
'*  関数名		: Sub asErrorHTML() 
'*  版数		: 001
'*  機能概要	: メッセージHTML文作成
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴	: 2008/03/21 Ver 001 版数を001とする  by 姫原
'*				: 2008/11/17 Ver 001 CSVダウンロードの追加  by 北原
'************************************************************************
	Dim xMsg
	
	Select Case apintErrCd
		Case 1
			xMsg = Right(apstrReqTaisyouYM, 2) & "月度の小口現金締処理が行われていません"
		Case 2
			xMsg = "決算日が設定されていません"
		Case 10
			xMsg = "検索データはありませんでした"
		Case 99
			xMsg = "データベースエラー(管理者に問い合わせてください)"
	End Select
	
	If Not apblnFlgDL Then
		If apintErrCd <> 99 Then
			' 異常終了時は操作監視履歴を書き込まない
			If PG_KANSHI = "ON" Then
				' 操作監視履歴に終了時刻を記録
				Call cfSrchWriteEndLog(False, apstrSysDate)
			End If
		End If
		
		'******* 進捗バー終了 *******
		Call csSetPGSTATUS_F()
		Call csClsPGSTATUS()
	
	End If

%>
<body onload="ajPrevOn();">
<center>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
<tr align="center">
	<td NOWRAP align="center">
	<center>
		<font color="red"><strong><%= xMsg%></strong></font>
	</center>
	</td>
</tr>
</table>
</center>
</body>
</html>
<%
End Sub
%>

