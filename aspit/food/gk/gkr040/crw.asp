<%@ Language=VBScript %>
<% Option Explicit%>
<%
Response.Buffer = TRUE 

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
%>

<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Buying_StyleSheet %>">

<script language="javascript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//コマンドの検索ボタンを使用可能に
function ajButtonOn(){

	if (parent.fraCommand){
		parent.fraCommand.imgKensaku.disabled = false;
		parent.fraCommand.imgKensaku.src = "../images/preview.gif";
	}else{
		opener.parent.fraCommand.imgKensaku.disabled = false;
		opener.parent.fraCommand.imgKensaku.src = "../images/preview.gif";
	}
}

//再読込処理
function asReTry(){

	if (parent.fraCommand){
		parent.fraCommand.afPreview();
	}else{
		opener.parent.fraCommand.afPreview();
	}
}

//-->
</script>
<title>買掛元帳</title>
<%

Dim aplngKigyoCd		'ログイン企業CD
Dim apstrTenpoCd		'ログイン店舗CD
Dim apstrKigyoKbn		'企業区分
Dim apstrSessionID		'セッションID
Dim apstrSysDate		'システム日付
Dim apintHontenpoCD		'本店舗CD
Dim apintError	'ｴﾗｰｺｰﾄﾞ
'検索条件
Dim apstrShiireData		'仕入先選択データ
Dim apstrTenpoData		'店舗選択データ
Dim apblnTenpoSelFlag	'店舗選択フラグ[True:店舗絞込→支払・残高非表示]
Dim apstrDateF			'仕入日FROM
Dim apstrDateT			'仕入日TO
Dim apintKingaku		'金額表示区分
Dim apblnChkPopUp		'出力方法[True:ポップアップ表示]



Call Main()


%>

<%
Sub Main()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'************************************************************************


	'セッションチェック
	If Not cfSessionChk Then Exit Sub

'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_H()
	apcntStatus = 20
'☆☆☆　Satus表示　☆☆☆☆

	'DB接続
	If Not cfConnectDatabase() Then
		Call asErrorHTML(99)
		Exit Sub
	End If

	'レポート作成処理
	If Not afOpenRpt() Then
		'DB接続解除
		Call cfCloseDatabase()
		'メッセージ表示
		Call asErrorHTML(apintError)
		Exit Sub
	End If



End Sub
%>

<%
Function afOpenRpt()
'************************************************************************
'*  関数名　　: Function afOpenRpt()
'*  版数　　　: 001
'*  機能概要　: レポート表示
'*  引数　　　: 無し
'*  戻り値　　: True:正常 False:異常
'*  備考　　　:
'*  更新履歴　: 2001/02/09 Ver 001 版数を001とする  by 大谷
'*			  : 2001/04/02 Ver 002 現金は対象外　By 山村
'*			  : 2001/11/09 Ver 003 ソート順の変更(本部をｸﾞﾙｰﾌﾟの最後に出力)　By 宮城
'*			  : 2005/04/26 Ver 004 仕入先選択なしマルチ選択不具合対応 by toho大森
'*            : 2009/03/10 Rev 9.3.10 ストアド移行 by 鈴木
'*			　: 2010/03/16 Rev 10.3.26 SVF対応 by 弓山
'*			　: 2010/07/28 Rev 10.7.28 金額表示区分追加 by 樋野
'*			　: 2011/02/09 Rev 11.2.9 金額表示区分のバグ修正　by 東嶋
'*			　: 2011/10/17 Rev 11.10.17 店舗単位表示対応 by 酒匂
'*  　　　　　: Rev 13.1.7 各処理を関数化 by 神田
'************************************************************************

	afOpenRpt = False


	'システム日付取得(yyyy/mm/dd hh:nn:ss)
	apstrSysDate = cfSetDatetime()

	'操作監視履歴の開始
	If PG_KANSHI = "ON" Then
		Call cfSrchWriteLog(False, apstrSysDate)
	End If

	apstrSessionID = Request("hidSessionId")			'ｾｯｼｮﾝID
	aplngKigyoCd   = Request("hidKigyoCd")				'企業CD
	apstrTenpoCd   = Trim(CStr(Session("wk_BrcCD")))	'店舗CD
	apstrKigyoKbn  = Trim(CStr(Session("wk_ComType")))	'企業区分	

	'金額表示区分
	If CStr(Request("radKingakuHyojiKubn")) <> "1" Then
		'本部金額
		apintKingaku = 1
	Else
		'店舗金額
		apintKingaku = 0
	End If

	'明細セット
	'仕入先CDの選択なしが含まれている場合は他をカット → 追加
	If Left(CStr(Trim(Request("selShiire"))),2) = "0," Then
		apstrShiireData = "0"
	Else
		apstrShiireData	= Request("selShiire")
	End If

	'店舗データ
	If Left(CStr(Trim(Request("selTenpo"))),2) = "0," Then
		'"選択無し"を選択時
		apstrTenpoData    = "0"
		apblnTenpoSelFlag = False
	ElseIf CStr(Trim(Request("selTenpo"))) = "0" Then
		'"選択無し"を選択時
		apstrTenpoData    = "0"
		apblnTenpoSelFlag = False
	Else
		'店舗絞込
		apstrTenpoData	  = Request("selTenpo")
		apblnTenpoSelFlag = True
	End If

	'仕入日
	apstrDateF = Request("TaishoFrom_Year") & "/" & Right("00" & Request("TaishoFrom_Month"),2) & "/" & Right("00" & Request("TaishoFrom_Day"),2)
	apstrDateT = Request("TaishoTo_Year") & "/" & Right("00" & Request("TaishoTo_Month"),2) & "/" & Right("00" & Request("TaishoTo_Day"),2)

	'出力方法
	apblnChkPopUp = False
	If CStr(Trim(Request("chkPopUp"))) = "1" Then
		apblnChkPopUp = True
	End If


'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆


	'■■データ存在チェック■■
	If Not afCheckDataExist() Then
		Exit Function
	End If


'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆


'-----------------------2001/11/09	miyagi	本部の店舗CD取得
	'■■本部店舗CD取得■■
	If Not afGetHonbuCode() Then
		Exit Function
	End If
'-----------------------------------------

'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆


	'■■ワーク作成処理■■
	If Not afInsertWorkTable() Then
		Exit Function
	End If


'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆


	'■■部門・科目名称の更新■■
	If Not afUpdateBumonKamoku() Then
		Exit Function
	End If


'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆


	'企業CDL、企業名称L取得
	If (afUpdateWkData = False) Then
		Call asErrorHTML(apintError)
		Exit function
	End If


	'帳票出力（SVF使用）
	Call afReportHTML()


	'DB接続解除
	Call cfCloseDatabase()


	afOpenRpt = True

End Function
%>

<%
Function afCheckDataExist()
'************************************************************************
'*  関数名　　: Function afCheckDataExist()
'*  機能概要　: データ存在チェック
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 13.1.7 afOpenRpt()から移行 by 神田
'************************************************************************
Dim xSql1
Dim xSql2

On Error Resume Next

	afCheckDataExist = False


	'☆ 仕入伝票該当データ存在チェック
	'支払区分を条件に追加　2001/04/02 Ver 002 by 山村
	xSql1 = ""
	xSql1 = xSql1 & "SELECT 企業CD "
	xSql1 = xSql1 & "  FROM S_仕入伝票HF "
	xSql1 = xSql1 & " WHERE 企業CD = " & aplngKigyoCd
	If apstrShiireData <> "0" Then
	'仕入先選択あり
		xSql1 = xSql1 & " AND 仕入先CD IN (" & apstrShiireData & ")"
	End If
	If apstrTenpoData <> "0" Then
	'店舗選択あり
		xSql1 = xSql1 & " AND 店舗CD IN (" & apstrTenpoData & ")"
	End If
	xSql1 = xSql1 & "   AND 精算仕入日 >= '" & apstrDateF & "'"
	xSql1 = xSql1 & "   AND 精算仕入日 <= '" & apstrDateT & "'"
	xSql1 = xSql1 & "   AND 支払区分 = 0 "

	'★ 支払伝票該当データ存在チェック
	xSql2 = ""
	xSql2 = xSql2 & "SELECT 企業CD "
	xSql2 = xSql2 & "  FROM K_支払伝票HF "
	xSql2 = xSql2 & " WHERE 企業CD = " & aplngKigyoCd
	If apstrShiireData <> "0" Then
	'仕入先選択あり
		xSql1 = xSql1 & " AND 仕入先CD IN (" & apstrShiireData & ")"
	End If
	xSql2 = xSql2 & "   AND 支払日 >= '" & apstrDateF & "'"
	xSql2 = xSql2 & "   AND 支払日 <= '" & apstrDateT & "'"


	'☆ 仕入伝票該当データ存在チェック
	objRS.Open xSql1,objConn
	If Err <> 0 Then
		'エラー
	    apintError = 99
		Call csOutputLogTxt(err.number, "afCheckDataExist(crw.asp):" & err.Description & "【SQL】" & xSql1, "Error", SESSION("PROCID"))
		Exit Function
	End If
	If objRS.EOF Then
		objRS.close

		'★ 支払伝票該当データ存在チェック
		If apblnTenpoSelFlag = True Then
			'メッセージ表示(検索データ無し)
			apintError = 0
			Exit Function
		Else
			'店舗絞込時はチェックしない
			objRS.Open xSql2,objConn
			If Err <> 0 Then
				'エラー
				apintError = 99
				Call csOutputLogTxt(err.number, "afCheckDataExist(crw.asp):" & err.Description & "【SQL】" & xSql2, "Error", SESSION("PROCID"))
				Exit Function
			End If
			If objRS.EOF Then
				objRS.close
				'メッセージ表示(検索データ無し)
				apintError = 0
				Exit Function
			End If
		End If
	End If

	objRS.close

	afCheckDataExist = True

End Function
%>

<%
Function afGetHonbuCode()
'************************************************************************
'*  関数名　　: Function afGetHonbuCode()
'*  機能概要　: 本部店舗コードの取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 13.1.7 afOpenRpt()から移行 by 神田
'************************************************************************
Dim xSql

	afGetHonbuCode = False


	xSql = "SELECT 店舗CD FROM M_店舗 WHERE 企業CD = " & aplngKigyoCd & " AND 店舗区分 = 1 "
	Select Case cfGetSearchData(xSql, apintHontenpoCD, False)
		Case SQL_NG
		'エラー
			Call csOutputLogTxt(err.number, "afGetHonbuCode(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			apintError = 99
			Exit Function
		Case SQL_DATA_NONE
		'検索データ無し
			apintError = 1
			Exit Function
		Case SQL_SUCCESS

	End Select


	afGetHonbuCode = True

End Function
%>

<%
Function afInsertWorkTable()
'************************************************************************
'*  関数名　　: Function afInsertWorkTable()
'*  機能概要　: ワーク作成処理
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 13.1.7 afOpenRpt()から移行 by 神田
'************************************************************************
Dim xRecCnt
Dim xSql

On Error Resume Next

	afInsertWorkTable = False

	'ﾄﾗﾝｻﾞｸｼｮﾝ開始
	objConn.BeginTrans

	If apintKingaku = 1 Then		'本部のみ
		'**********************************************
		'                 残高金額入力
		'**********************************************
		Dim xIdx
		Dim xDataCnt
		Dim xDataArr()
		'仕入先ごとの締日・開始日付・当月買掛残高を取得
		'SQL作成
		xSql = ""
		xSql = xSql & "SELECT WK_仕入先.企業CD"
		xSql = xSql & "     , WK_仕入先.仕入先CD"
		xSql = xSql & "     , CASE WHEN S_買掛締F.買掛締年月日 IS NULL"
		'                          買掛締Fがﾃﾞｰﾀ無しの場合、4
		xSql = xSql & "            THEN 4"
		xSql = xSql & "            ELSE CASE WHEN S_買掛締F.買掛締年月日 = WK_仕入先.締日"
		'                                    買掛締年月日と締日が等しい場合、3
		xSql = xSql & "                      THEN 3"
		'                                    買掛締年月日と締日が等しくない場合、2
		xSql = xSql & "                      ELSE 2 END"
		xSql = xSql & "        END AS 仕入区分"
		xSql = xSql & "     , CASE WHEN S_買掛締F.買掛締年月日 IS NULL"
		'                          買掛締Fがﾃﾞｰﾀ無しの場合、ｵｰﾙｾﾞﾛ年月日
		xSql = xSql & "            THEN '0000/00/00'"
		xSql = xSql & "            ELSE CASE WHEN SUBSTRING(S_買掛締F.買掛締年月日, 9, 2) = '99'"
		'                                    買掛締年月日の日が"99"の場合、買掛締年月日の翌月の初日
		xSql = xSql & "                      THEN CONVERT(CHAR, DATEADD(month, 1, (SUBSTRING(S_買掛締F.買掛締年月日,1,8) + '01')), 111)"
		'                                    買掛締年月日の日が"99"以外の場合、買掛締年月日の次の日
		xSql = xSql & "                      ELSE CONVERT(CHAR, DATEADD(day, 1, S_買掛締F.買掛締年月日), 111) END"
		xSql = xSql & "        END AS 開始日付"
		xSql = xSql & "     , ISNULL(S_買掛締F.当月買掛残高, 0) AS 当月買掛残高"
		xSql = xSql & "  FROM (SELECT DISTINCT"'▼WK_仕入先ここから▼ -- 対象仕入先CDと、その締日を取得
		xSql = xSql & "               M_企業仕入先.企業CD"
		xSql = xSql & "             , M_企業仕入先.仕入先CD"
		xSql = xSql & "             , CASE WHEN M_企業仕入先.締日 < " & CInt(Right(apstrDateF, 2))
		'                                  仕入日(From)の日が締日より後の場合、当月の締日
		xSql = xSql & "                    THEN '" & Left(apstrDateF, 8) & "' + CONVERT(CHAR, M_企業仕入先.締日)"
		'                                  仕入日(From)の日が締日以前の場合、前月の締日
		xSql = xSql & "                    ELSE '" & Left(Format(dateadd("m", -1, CDate(apstrDateF)), "yyyy/mm/dd"),8) & "' + CONVERT(CHAR, M_企業仕入先.締日)"
		xSql = xSql & "                END AS 締日"
		xSql = xSql & "          FROM M_企業仕入先"
		xSql = xSql & "         INNER JOIN"
		xSql = xSql & "               (SELECT 企業CD"
		xSql = xSql & "                     , 仕入先CD"
		xSql = xSql & "                  FROM S_仕入伝票HF"
		xSql = xSql & "                 WHERE 企業CD      = " & aplngKigyoCd
		If apstrShiireData <> "0" Then
			'仕入先指定がある場合
			xSql = xSql & "               AND 仕入先CD IN (" & apstrShiireData & ")"
		End If
		If apstrTenpoData <> "0" Then
			'店舗選択あり
			xSql = xSql & "             AND 店舗CD IN (" & apstrTenpoData & ")"
		End If
		xSql = xSql & "                   AND 精算仕入日 >= '" & apstrDateF & "'"
		xSql = xSql & "                   AND 精算仕入日 <= '" & apstrDateT & "'"
		xSql = xSql & "                   AND 支払区分    = 0"
		xSql = xSql & "             UNION "
		xSql = xSql & "             SELECT 企業CD"
		xSql = xSql & "                  , 仕入先CD"
		xSql = xSql & "              FROM K_支払伝票HF"
		xSql = xSql & "             WHERE 企業CD   = " & aplngKigyoCd
		If apstrShiireData <> "0" Then
			'仕入先指定がある場合
			xSql = xSql & "           AND 仕入先CD IN (" & apstrShiireData & ")"
		End If
		xSql = xSql & "               AND 支払日  >= '" & apstrDateF & "'"
		xSql = xSql & "               AND 支払日  <= '" & apstrDateT & "'"
		xSql = xSql & "               ) WK_伝票HF"
		xSql = xSql & "            ON M_企業仕入先.企業CD = WK_伝票HF.企業CD"
		xSql = xSql & "           AND M_企業仕入先.仕入先CD = WK_伝票HF.仕入先CD"
		xSql = xSql & "         WHERE M_企業仕入先.企業CD = " & aplngKigyoCd
		xSql = xSql & "       ) WK_仕入先"'▲WK_仕入先ここまで▲
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       S_買掛締F"
		xSql = xSql & "    ON WK_仕入先.企業CD   = S_買掛締F.企業CD"
		xSql = xSql & "   AND WK_仕入先.仕入先CD = S_買掛締F.仕入先CD"
		xSql = xSql & "   AND WK_仕入先.締日    >= S_買掛締F.買掛締年月日"
		xSql = xSql & " WHERE (   S_買掛締F.買掛締年月日 IS NULL"
		'                         締日以前の買掛締年月日が存在する場合、その中の最新日付のみを抽出する
		xSql = xSql & "        OR S_買掛締F.買掛締年月日 = (SELECT MAX(買掛締年月日)"
		xSql = xSql & "                                        FROM S_買掛締F"
		xSql = xSql & "                                       WHERE S_買掛締F.企業CD = WK_仕入先.企業CD" 
		xSql = xSql & "                                         AND S_買掛締F.仕入先CD = WK_仕入先.仕入先CD" 
		xSql = xSql & "                                         AND 買掛締年月日 <= WK_仕入先.締日))"
		
		'SQL実行
		Erase xDataArr
		Select Case cfMkArraySearchData(xSql, xDataCnt, xDataArr, False)
			Case SQL_NG
				'エラー時、ログ出力
				Call csOutputLogTxt(err.number, "afInsertWorkTable(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
				'ﾛｰﾙﾊﾞｯｸ
				objConn.RollbackTrans
				apintError = 99
				Exit Function
		End Select
		
		'取得レコード数分データ挿入処理実行
		For xIdx = 0 To xDataCnt - 1
			'SQL作成
			xSql = ""
			xSql = xSql & "INSERT INTO SVK_仕入先元帳 ("
			xSql = xSql & "       企業CD"
			xSql = xSql & "     , 企業名称"
			xSql = xSql & "     , SESSIONID"
			xSql = xSql & "     , 作成日時"
			xSql = xSql & "     , 仕入先CD"
			xSql = xSql & "     , 仕入先名"
			xSql = xSql & "     , 税計算区分"
			xSql = xSql & "     , 仕入年月日"
			xSql = xSql & "     , 仕入区分"
			xSql = xSql & "     , 伝票番号"
			xSql = xSql & "     , 行番号"
			xSql = xSql & "     , 残高金額) "
			xSql = xSql & "SELECT M_企業仕入先.企業CD"
			xSql = xSql & "     , M_企業.企業略称"
			xSql = xSql & "     , '" & apstrSessionID & "'"
			xSql = xSql & "     , '" & apstrSysDate & "'"
			xSql = xSql & "     , M_企業仕入先.仕入先CD"
			xSql = xSql & "     , M_企業仕入先.仕入先略称"
			xSql = xSql & "     , M_企業仕入先.消費税計算区分"
			xSql = xSql & "     , '0000/00/00'"
			xSql = xSql & "     , " & xDataArr(2, xIdx)
			xSql = xSql & "     , 0"
			xSql = xSql & "     , 0"
			xSql = xSql & "     , (" & xDataArr(4, xIdx) & " + ISNULL(WK_仕入伝票.仕入金額,0) - ISNULL(WK_仕払伝票.支払金額,0))"
			xSql = xSql & "  FROM (SELECT *"
			xSql = xSql & "          FROM M_企業仕入先"
			xSql = xSql & "         WHERE 企業CD   = " & xDataArr(0, xIdx)
			xSql = xSql & "           AND 仕入先CD = " & xDataArr(1, xIdx)
			xSql = xSql & "       ) M_企業仕入先"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_企業"
			xSql = xSql & "    ON M_企業仕入先.企業CD = M_企業.企業CD"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       (SELECT 企業CD"
			xSql = xSql & "             , 仕入先CD"
			xSql = xSql & "             , SUM(CASE WHEN S_仕入伝票HF.伝票区分 = 1"
			'                                      伝票区分が1の場合、S_仕入伝票HFの金額の正負を反転する
			xSql = xSql & "                        THEN - (ISNULL(S_仕入伝票HF.伝票合計金額,0) + ISNULL(S_仕入伝票HF.伝票外税消費税金額,0))"
			xSql = xSql & "                        ELSE   (ISNULL(S_仕入伝票HF.伝票合計金額,0) + ISNULL(S_仕入伝票HF.伝票外税消費税金額,0))"
			xSql = xSql & "                    END ) AS 仕入金額"
			xSql = xSql & "          FROM S_仕入伝票HF"
			xSql = xSql & "         WHERE S_仕入伝票HF.精算仕入日 >= '" & xDataArr(3, xIdx) & "'"
			xSql = xSql & "           AND S_仕入伝票HF.精算仕入日 <  '" & apstrDateF & "'"
			xSql = xSql & "           AND S_仕入伝票HF.支払区分 = 0"
			xSql = xSql & "         GROUP BY"
			xSql = xSql & "               企業CD"
			xSql = xSql & "             , 仕入先CD"
			xSql = xSql & "       ) WK_仕入伝票"
			xSql = xSql & "    ON M_企業仕入先.企業CD   = WK_仕入伝票.企業CD"
			xSql = xSql & "   AND M_企業仕入先.仕入先CD = WK_仕入伝票.仕入先CD"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       (SELECT 企業CD"
			xSql = xSql & "             , 仕入先CD"
			xSql = xSql & "             , SUM(ISNULL(伝票合計金額,0)) AS 支払金額"
			xSql = xSql & "          FROM K_支払伝票HF"
			xSql = xSql & "         WHERE K_支払伝票HF.支払日 >= '" & xDataArr(3, xIdx) & "'"
			xSql = xSql & "           AND K_支払伝票HF.支払日 <  '" & apstrDateF & "'"
			xSql = xSql & "         GROUP BY"
			xSql = xSql & "               企業CD"
			xSql = xSql & "             , 仕入先CD"
			xSql = xSql & "       ) WK_仕払伝票"
			xSql = xSql & "    ON M_企業仕入先.企業CD   = WK_仕払伝票.企業CD"
			xSql = xSql & "   AND M_企業仕入先.仕入先CD = WK_仕払伝票.仕入先CD"
			'SQL実行
			objConn.execute xSql, xRecCnt
			If Err.Number <> 0 Then
				'エラー時、ログ出力
				Call csOutputLogTxt(err.number, "afInsertWorkTable(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
				'ﾛｰﾙﾊﾞｯｸ
				objConn.RollbackTrans
				apintError = 99
				Exit Function
			End If
		Next
	End If
	
	'**********************************************
	'                 仕入伝票入力
	'**********************************************
	'SQL文作成
	xSql = ""
	xSql = xSql & "INSERT INTO SVK_仕入先元帳 ("
	xSql = xSql & "       企業CD"
	xSql = xSql & "     , 企業名称"
	xSql = xSql & "     , SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 仕入先CD"
	xSql = xSql & "     , 仕入先名"
	xSql = xSql & "     , 税計算区分"
	xSql = xSql & "     , 科目CD"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 店舗名称"
	xSql = xSql & "     , 部門CD"
	xSql = xSql & "     , 仕入年月日"
	xSql = xSql & "     , 仕入区分"
	xSql = xSql & "     , 伝票番号"
	xSql = xSql & "     , 伝票区分"
	xSql = xSql & "     , 行番号"
	xSql = xSql & "     , 商品番号"
	xSql = xSql & "     , 商品名"
	xSql = xSql & "     , 単価"
	xSql = xSql & "     , 数量"
	xSql = xSql & "     , 仕入金額"
	xSql = xSql & "     , 消費税額"
	xSql = xSql & "     , 合計仕入金額) "
	xSql = xSql & "SELECT " & aplngKigyoCd
	xSql = xSql & "     , M_企業.企業略称"
	xSql = xSql & "     , '" & apstrSessionID & "'"
	xSql = xSql & "     , '" & apstrSysDate & "'"
	xSql = xSql & "     , S_仕入伝票HF.仕入先CD"
	xSql = xSql & "     , M_企業仕入先.仕入先略称"
	xSql = xSql & "     , M_企業仕入先.消費税計算区分"
	If CInt(Request("selMeisai")) = 2 And Request("selKamokuDsp") = "0" Then
		xSql = xSql & " , 0"    '★店舗合計で科目無しの場合　Rev11.10.17 add
	Else
		xSql = xSql & " , S_仕入伝票HF.科目CD"
	End If
	xSql = xSql & "     , S_仕入伝票HF.店舗CD"
	xSql = xSql & "     , M_店舗.店舗名称"
	If CInt(Request("selMeisai")) = 2 And Request("selBumonDsp") = "0" Then
		xSql = xSql & " , 0"    '★店舗合計で部門無しの場合　Rev11.10.17 add
	Else
		xSql = xSql & " , S_仕入伝票HF.部門CD"
	End If
	If CInt(Request("selMeisai")) <> 2 Then
		'★伝票単位、伝票明細単位の場合
		xSql = xSql & " , S_仕入伝票HF.精算仕入日"
		xSql = xSql & " , 0"
		xSql = xSql & " , S_仕入伝票HF.企業伝票番号"
		xSql = xSql & " , CASE S_仕入伝票HF.伝票区分"
		xSql = xSql & "        WHEN 1 THEN '返品'"
		xSql = xSql & "        WHEN 2 THEN '端数' END"
	Else
		'★店舗合計の場合　Rev11.10.17 add
		xSql = xSql & " , ''"
		xSql = xSql & " , 0"
		xSql = xSql & " , ROW_NUMBER() OVER (order by S_仕入伝票HF.仕入先CD)" '伝票番号（Key重複を防ぐため採番）
		xSql = xSql & " , NULL"
	End If
	Select Case CInt(Request("selMeisai"))
	Case 0
		'★伝票単位の場合
		xSql = xSql & "     , 1"			'行番号
		xSql = xSql & "     , NULL"			'商品番号
		xSql = xSql & "     , NULL"			'商品名
		xSql = xSql & "     , NULL"			'単価
		xSql = xSql & "     , NULL"			'数量
		'                   仕入金額 -- 伝票合計金額(伝票区分が1のとき正負反転)
		If apintKingaku = 1 Then		'本部
			xSql = xSql & " , CASE S_仕入伝票HF.伝票区分 WHEN 1"
			xSql = xSql & "        THEN S_仕入伝票HF.伝票合計金額 * -1"
			xSql = xSql & "        ELSE S_仕入伝票HF.伝票合計金額"
			xSql = xSql & "   END "
		Else							'店舗
			xSql = xSql & " , CASE S_仕入伝票HF.伝票区分 WHEN 1"
			xSql = xSql & "        THEN S_仕入伝票HF.店舗伝票合計金額 * -1"
			xSql = xSql & "        ELSE S_仕入伝票HF.店舗伝票合計金額"
			xSql = xSql & "   END "
		End If
		'                   消費税額 -- 伝票外税消費税金額(伝票区分が1のとき正負反転)
		If apintKingaku = 1 Then		'本部
			xSql = xSql & " , CASE S_仕入伝票HF.伝票区分 WHEN 1"
			xSql = xSql & "        THEN S_仕入伝票HF.伝票外税消費税金額 * -1"
			xSql = xSql & "        ELSE S_仕入伝票HF.伝票外税消費税金額"
			xSql = xSql & "   END "
		Else							'店舗
			xSql = xSql & " , CASE S_仕入伝票HF.伝票区分 WHEN 1"
			xSql = xSql & "        THEN S_仕入伝票HF.店舗伝票外税消費税金額 * -1"
			xSql = xSql & "        ELSE S_仕入伝票HF.店舗伝票外税消費税金額"
			xSql = xSql & "   END "
		End If
		'                   合計仕入金額 -- 伝票合計金額 + 伝票外税消費税金額(伝票区分が1のとき正負反転)
		If apintKingaku = 1 Then		'本部
			xSql = xSql & " , CASE S_仕入伝票HF.伝票区分 WHEN 1"
			xSql = xSql & "        THEN ([伝票合計金額]+[伝票外税消費税金額]) * -1"
			xSql = xSql & "        ELSE ([伝票合計金額]+[伝票外税消費税金額])"
			xSql = xSql & "   END"
		Else							'店舗
			xSql = xSql & " , CASE S_仕入伝票HF.伝票区分 WHEN 1"
			xSql = xSql & "        THEN ([店舗伝票合計金額]+[店舗伝票外税消費税金額]) * -1"
			xSql = xSql & "        ELSE ([店舗伝票合計金額]+[店舗伝票外税消費税金額])"
			xSql = xSql & "   END"
		End If
		xSql = xSql & "  FROM S_仕入伝票HF"
	Case 1
		'★伝票明細単位の場合
		xSql = xSql & "     , S_仕入伝票MF.行番号"
		xSql = xSql & "     , S_仕入伝票MF.企業食材CD"
		xSql = xSql & "     , M_企業食材.企業食材名称"
		If apintKingaku = 1 Then		'本部
			xSql = xSql & " , S_仕入伝票MF.仕入単価"
		Else							'店舗
			xSql = xSql & " , S_仕入伝票MF.店舗仕入単価"
		End If
		xSql = xSql & "     , S_仕入伝票MF.仕入数量"
		'                   仕入金額 -- 仕入金額(伝票区分が1のとき正負反転)
		If apintKingaku = 1 Then		'本部
			xSql = xSql & " , CASE S_仕入伝票HF.伝票区分 WHEN 1"
			xSql = xSql & "        THEN S_仕入伝票MF.仕入金額 * -1"
			xSql = xSql & "        ELSE S_仕入伝票MF.仕入金額"
			xSql = xSql & "   END "
		Else
			xSql = xSql & " , CASE S_仕入伝票HF.伝票区分 WHEN 1"
			xSql = xSql & "        THEN S_仕入伝票MF.店舗仕入金額 * -1"
			xSql = xSql & "        ELSE S_仕入伝票MF.店舗仕入金額"
			xSql = xSql & "   END "
		End If
		'                   消費税額 -- 伝票外税消費税金額(最初の行のみ出力、伝票区分が1のとき正負反転)
		If apintKingaku = 1 Then		'本部
			xSql = xSql & " , CASE S_仕入伝票MF.行番号 WHEN 1"
			xSql = xSql & "        THEN CASE S_仕入伝票HF.伝票区分 WHEN 1"
			xSql = xSql & "                   THEN S_仕入伝票HF.伝票外税消費税金額 * -1"
			xSql = xSql & "                   ELSE S_仕入伝票HF.伝票外税消費税金額"
			xSql = xSql & "             END "
			xSql = xSql & "        ELSE 0"
			xSql = xSql & "   END "
		Else							'店舗
			xSql = xSql & " , CASE S_仕入伝票MF.行番号 WHEN 1"
			xSql = xSql & "        THEN CASE S_仕入伝票HF.伝票区分 WHEN 1"
			xSql = xSql & "                  THEN S_仕入伝票HF.店舗伝票外税消費税金額 * -1"
			xSql = xSql & "                  ELSE S_仕入伝票HF.店舗伝票外税消費税金額"
			xSql = xSql & "             END "
			xSql = xSql & "         ELSE 0"
			xSql = xSql & "   END "
		End If

		'                   合計仕入金額 -- 伝票合計金額 + 伝票外税消費税金額(最初の行のみ出力、伝票区分が1のとき正負反転)
		If apintKingaku = 1 Then		'本部
			xSql = xSql & "     , CASE S_仕入伝票MF.行番号 WHEN 1"
			xSql = xSql & "            THEN CASE S_仕入伝票HF.伝票区分 WHEN 1"
			xSql = xSql & "                      THEN ([伝票合計金額]+[伝票外税消費税金額]) * -1"
			xSql = xSql & "                      ELSE ([伝票合計金額]+[伝票外税消費税金額])"
			xSql = xSql & "                  END "
			xSql = xSql & "            ELSE 0"
			xSql = xSql & "        END"
		Else							'店舗
			xSql = xSql & "     , CASE S_仕入伝票MF.行番号 WHEN 1"
			xSql = xSql & "            THEN CASE S_仕入伝票HF.伝票区分 WHEN 1"
			xSql = xSql & "                      THEN ([店舗伝票合計金額]+[店舗伝票外税消費税金額]) * -1"
			xSql = xSql & "                      ELSE ([店舗伝票合計金額]+[店舗伝票外税消費税金額])"
			xSql = xSql & "                  END "
			xSql = xSql & "            ELSE 0"
			xSql = xSql & "        END"
		End If
		xSql = xSql & "  FROM S_仕入伝票HF"
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       S_仕入伝票MF"
		xSql = xSql & "    ON S_仕入伝票HF.企業CD = S_仕入伝票MF.企業CD"
		xSql = xSql & "   AND S_仕入伝票HF.企業伝票番号 = S_仕入伝票MF.企業伝票番号"
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_企業食材"
		xSql = xSql & "    ON S_仕入伝票MF.企業CD = M_企業食材.企業CD"
		xSql = xSql & "   AND S_仕入伝票MF.企業食材CD = M_企業食材.企業食材CD"
		
	Case 2
		'★店舗合計の場合　Rev11.10.17 add
		xSql = xSql & "     , 1"            '行番号
		xSql = xSql & "     , NULL"			'商品番号
		xSql = xSql & "     , NULL"			'商品名
		xSql = xSql & "     , NULL"			'単価
		xSql = xSql & "     , NULL"			'数量
		'                   仕入金額 -- 伝票合計金額(伝票区分が1のとき正負反転)
		If apintKingaku = 1 Then		'本部
			xSql = xSql & " , SUM(CASE S_仕入伝票HF.伝票区分 WHEN 1"
			xSql = xSql & "        THEN S_仕入伝票HF.伝票合計金額 * -1"
			xSql = xSql & "        ELSE S_仕入伝票HF.伝票合計金額"
			xSql = xSql & "       END) "
		Else							'店舗
			xSql = xSql & " , SUM(CASE S_仕入伝票HF.伝票区分 WHEN 1"
			xSql = xSql & "        THEN S_仕入伝票HF.店舗伝票合計金額 * -1"
			xSql = xSql & "        ELSE S_仕入伝票HF.店舗伝票合計金額"
			xSql = xSql & "       END) "
		End If
		'                   消費税額 -- 伝票外税消費税金額(伝票区分が1のとき正負反転)
		If apintKingaku = 1 Then		'本部
			xSql = xSql & " , SUM(CASE S_仕入伝票HF.伝票区分 WHEN 1"
			xSql = xSql & "        THEN S_仕入伝票HF.伝票外税消費税金額 * -1"
			xSql = xSql & "        ELSE S_仕入伝票HF.伝票外税消費税金額"
			xSql = xSql & "       END) "
		Else							'店舗
			xSql = xSql & " , SUM(CASE S_仕入伝票HF.伝票区分 WHEN 1"
			xSql = xSql & "        THEN S_仕入伝票HF.店舗伝票外税消費税金額 * -1"
			xSql = xSql & "        ELSE S_仕入伝票HF.店舗伝票外税消費税金額"
			xSql = xSql & "       END) "
		End If
		'                   合計仕入金額 -- 伝票合計金額 + 伝票外税消費税金額(伝票区分が1のとき正負反転)
		If apintKingaku = 1 Then		'本部
			xSql = xSql & " , SUM(CASE S_仕入伝票HF.伝票区分 WHEN 1"
			xSql = xSql & "        THEN ([伝票合計金額]+[伝票外税消費税金額]) * -1"
			xSql = xSql & "        ELSE ([伝票合計金額]+[伝票外税消費税金額])"
			xSql = xSql & "       END) "
		Else							'店舗
			xSql = xSql & " , SUM(CASE S_仕入伝票HF.伝票区分 WHEN 1"
			xSql = xSql & "        THEN ([店舗伝票合計金額]+[店舗伝票外税消費税金額]) * -1"
			xSql = xSql & "        ELSE ([店舗伝票合計金額]+[店舗伝票外税消費税金額])"
			xSql = xSql & "       END) "
		End If
		xSql = xSql & "  FROM S_仕入伝票HF"
	End Select
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業"
	xSql = xSql & "    ON S_仕入伝票HF.企業CD = M_企業.企業CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業仕入先"
	xSql = xSql & "    ON S_仕入伝票HF.企業CD = M_企業仕入先.企業CD"
	xSql = xSql & "   AND S_仕入伝票HF.仕入先CD = M_企業仕入先.仕入先CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_店舗"
	xSql = xSql & "    ON S_仕入伝票HF.企業CD = M_店舗.企業CD"
	xSql = xSql & "   AND S_仕入伝票HF.店舗CD = M_店舗.店舗CD"
	xSql = xSql & " WHERE S_仕入伝票HF.企業CD = " & aplngKigyoCd
	If apstrShiireData <> "0" Then
		'仕入先指定がある場合
		xSql = xSql & "   AND S_仕入伝票HF.仕入先CD IN (" & apstrShiireData & ")"
	End If
	If apstrTenpoData <> "0" Then
		'店舗指定がある場合
		xSql = xSql & " AND S_仕入伝票HF.店舗CD IN (" & apstrTenpoData & ")"
	End If
	xSql = xSql & "   AND S_仕入伝票HF.精算仕入日 >= '" & apstrDateF & "'"
	xSql = xSql & "   AND S_仕入伝票HF.精算仕入日 <= '" & apstrDateT & "'"
	xSql = xSql & "   AND S_仕入伝票HF.支払区分 = 0"
	If CInt(Request("selMeisai")) = 2 Then
		'★店舗合計の場合　Rev11.10.17 add
		xSql = xSql & " GROUP BY "
		xSql = xSql & "     M_企業.企業略称"
		xSql = xSql & "   , S_仕入伝票HF.仕入先CD"
		xSql = xSql & "   , M_企業仕入先.仕入先略称"
		xSql = xSql & "   , M_企業仕入先.消費税計算区分"
		xSql = xSql & "   , S_仕入伝票HF.店舗CD"
		xSql = xSql & "   , M_店舗.店舗名称"
		If Request("selKamokuDsp") = "1" Then
			xSql = xSql & "   , S_仕入伝票HF.科目CD"
		End If
		If Request("selBumonDsp") = "1" Then
			xSql = xSql & "   , S_仕入伝票HF.部門CD"
		End If
	End If
	'SQL実行
	objConn.execute xSql, xRecCnt
	If Err.Number <> 0 Then
		'エラー時、ログ出力
		Call csOutputLogTxt(err.number, "afInsertWorkTable(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		'ﾛｰﾙﾊﾞｯｸ
		objConn.RollbackTrans
		apintError = 99
		Exit Function
	End If

	If apintKingaku = 1 And apblnTenpoSelFlag = False Then	'本部 And "店舗選択無し"選択時
		'**********************************************
		'                 支払伝票入力
		'**********************************************
		'SQL文作成
		xSql = ""
		xSql = xSql & "INSERT INTO SVK_仕入先元帳 ("
		xSql = xSql & "       企業CD"
		xSql = xSql & "     , 企業名称"
		xSql = xSql & "     , SESSIONID"
		xSql = xSql & "     , 作成日時"
		xSql = xSql & "     , 仕入先CD"
		xSql = xSql & "     , 仕入先名"
		xSql = xSql & "     , 税計算区分"
		xSql = xSql & "     , 仕入年月日"
		xSql = xSql & "     , 仕入区分"
		xSql = xSql & "     , 伝票番号"
		xSql = xSql & "     , 行番号"
		xSql = xSql & "     , 商品番号"
		xSql = xSql & "     , 商品名"
		xSql = xSql & "     , 支払金額) "
		xSql = xSql & "SELECT " & aplngKigyoCd
		xSql = xSql & "     , M_企業.企業略称"
		xSql = xSql & "     , '" & apstrSessionID & "'"
		xSql = xSql & "     , '" & apstrSysDate & "'"
		xSql = xSql & "     , K_支払伝票HF.仕入先CD"
		xSql = xSql & "     , M_企業仕入先.仕入先略称"
		xSql = xSql & "     , M_企業仕入先.消費税計算区分"
		If CInt(Request("selMeisai")) <> 2 Then
			'★伝票単位、伝票明細単位の場合
			xSql = xSql & " , K_支払伝票HF.支払日"
			xSql = xSql & " , 1"
			xSql = xSql & " , K_支払伝票HF.伝票番号"
		Else
			'★店舗合計の場合　Rev11.10.17 add
			xSql = xSql & " , '9999/99/99'"
			xSql = xSql & " , 1"
			xSql = xSql & " , ROW_NUMBER() OVER (order by K_支払伝票HF.仕入先CD)" '伝票番号（key重複を防ぐため採番）
		End if
		Select Case CInt(Request("selMeisai"))
		Case 0
			'★伝票単位の場合
			xSql = xSql & "     , 2"
			xSql = xSql & "     , NULL"
			xSql = xSql & "     , NULL"
			If apintKingaku = 1 Then	'本部
				xSql = xSql & " , K_支払伝票HF.伝票合計金額"
			Else						'店舗
				xSql = xSql & " , NULL"
			End If
			xSql = xSql & "  FROM K_支払伝票HF"
		Case 1
			'★伝票明細単位の場合
			xSql = xSql & "     , K_支払伝票MF.行番号"
			xSql = xSql & "     , K_支払伝票MF.支払方法"
			xSql = xSql & "     , CASE K_支払伝票MF.支払方法"
			xSql = xSql & "            WHEN 0 THEN '振込'"
			xSql = xSql & "            WHEN 1 THEN '現金'"
			xSql = xSql & "            WHEN 2 THEN '小切手'"
			xSql = xSql & "            WHEN 3 THEN '手形'"
			xSql = xSql & "            WHEN 4 THEN '相殺'"
			xSql = xSql & "            WHEN 5 THEN '値引'"
			xSql = xSql & "            WHEN 6 THEN '手数料' END"
			If apintKingaku = 1 Then	'本部
				xSql = xSql & " , K_支払伝票MF.支払金額"
			Else						'店舗
				xSql = xSql & " , NULL"
			End If
			xSql = xSql & "  FROM K_支払伝票HF"
			xSql = xSql & " INNER JOIN"
			xSql = xSql & "       K_支払伝票MF"
			xSql = xSql & "    ON K_支払伝票HF.企業CD   = K_支払伝票MF.企業CD"
			xSql = xSql & "   AND K_支払伝票HF.伝票番号 = K_支払伝票MF.伝票番号"
		Case 2
			'★店舗合計の場合　Rev11.10.17 add
			xSql = xSql & "     , 2" 
			xSql = xSql & "     , NULL"
			xSql = xSql & "     , NULL"
			If apintKingaku = 1 Then	'本部
				xSql = xSql & " , Sum(K_支払伝票HF.伝票合計金額)"
			Else						'店舗
				xSql = xSql & " , NULL"
			End If
			xSql = xSql & "  FROM K_支払伝票HF"
		End Select
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_企業"
		xSql = xSql & "    ON K_支払伝票HF.企業CD = M_企業.企業CD"
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_企業仕入先"
		xSql = xSql & "    ON K_支払伝票HF.企業CD = M_企業仕入先.企業CD"
		xSql = xSql & "   AND K_支払伝票HF.仕入先CD = M_企業仕入先.仕入先CD"
		xSql = xSql & " WHERE K_支払伝票HF.企業CD = " & aplngKigyoCd
		If apstrShiireData <> "0" Then
			'仕入先指定がある場合
			xSql = xSql & "   AND K_支払伝票HF.仕入先CD IN (" & apstrShiireData & ")"
		End If
		xSql = xSql & "   AND K_支払伝票HF.支払日 >= '" & apstrDateF & "'"
		xSql = xSql & "   AND K_支払伝票HF.支払日 <= '" & apstrDateT & "'"
		If CInt(request("selMeisai")) =2 Then
			'★店舗合計の場合　Rev11.10.17 add
			xSql = xSql & " GROUP BY "
			xSql = xSql & "   M_企業.企業略称"
			xSql = xSql & " , K_支払伝票HF.仕入先CD"
			xSql = xSql & " , M_企業仕入先.仕入先略称"
			xSql = xSql & " , M_企業仕入先.消費税計算区分"
		End If
		'SQL実行
		objConn.execute xSql, xRecCnt
		If Err.Number <> 0 Then
			'エラー時、ログ出力
			Call csOutputLogTxt(err.number, "afInsertWorkTable(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			'ﾛｰﾙﾊﾞｯｸ
			objConn.RollbackTrans
			apintError = 99
			Exit Function
		End If
	End If

	'正常終了 -- ｺﾐｯﾄ
	objConn.CommitTrans


	afInsertWorkTable = True

End Function
%>

<%
Function afUpdateBumonKamoku()
'************************************************************************
'*  関数名　　: Function afUpdateBumonKamoku()
'*  機能概要　: 部門名称・科目名称更新
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 13.1.7 afOpenRpt()から移行 by 神田
'************************************************************************
Dim xSql

	afUpdateBumonKamoku = False


	'部門名称更新
	If Request("selBumonDsp") = "1" Then
		xSql = ""
		xSql = xSql & " UPDATE SVK_仕入先元帳 "
		xSql = xSql & "    SET SVK_仕入先元帳.部門名称 = M_部門.部門名称"
		xSql = xSql & "   FROM M_部門"
		xSql = xSql & "  WHERE SVK_仕入先元帳.SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & "    AND SVK_仕入先元帳.作成日時  = '" & apstrSysDate & "'"
		xSql = xSql & "    AND M_部門.企業CD = " & aplngKigyoCd
		xSql = xSql & "    AND SVK_仕入先元帳.店舗CD = M_部門.店舗CD"
		xSql = xSql & "    AND SVK_仕入先元帳.部門CD = M_部門.部門CD"
		objConn.execute xSql
		If Err <> 0 Then
			'エラー
			apintError = 99
			Call csOutputLogTxt(err.number, "afUpdateBumonKamoku(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			Exit Function
		End If

	End If
	'科目名称更新
	If Request("selKamokuDsp") = "1" Then
		xSql = ""
		xSql = xSql & " UPDATE SVK_仕入先元帳 "
		xSql = xSql & "    SET SVK_仕入先元帳.科目名称 = M_科目.科目名称"
		xSql = xSql & "   FROM M_科目"
		xSql = xSql & "  WHERE SVK_仕入先元帳.SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & "    AND SVK_仕入先元帳.作成日時  = '" & apstrSysDate & "'"
		xSql = xSql & "    AND M_科目.企業CD = " & aplngKigyoCd
		xSql = xSql & "    AND SVK_仕入先元帳.科目CD = M_科目.科目CD"
		objConn.execute xSql
		If Err <> 0 Then
			'エラー
			apintError = 99
			Call csOutputLogTxt(err.number, "afUpdateBumonKamoku(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			Exit Function
		End If
	End If


	afUpdateBumonKamoku = True

End Function
%>

<%
Function afUpdateWkData()
'************************************************************************
'*  関数名　　: Function afUpdateWkData() 
'*  版数　　　: 001
'*  機能概要　: WKデータ更新
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　: 
'*  更新履歴　: 2010/02/15 Ver 001 版数を001とする by 弓山
'************************************************************************
	Dim xSql
	Dim xstrJoinSql
	Dim xstrItemKigyoCD_L
	Dim xstrItemKigyoNM_L
	Dim xstrItemKigyoDisp_R
	Dim xstrItemTenpoNM
	
	afUpdateWkData = False

On Error Resume Next
	
	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(aplngKigyoCd, apstrTenpoCd, apstrKigyoKbn, "WK_TBL", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'エラー
		apintError = 99
		Call csOutputLogTxt(err.number, "afUpdateWkData(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error", SESSION("PROCID"))
		Exit Function
	End If

	'----------------------------------------------
	'帳票表示名称を更新
	'----------------------------------------------
	xSql = ""
	xSql = xSql & "UPDATE SVK_仕入先元帳" 
	xSql = xSql & "   SET 企業CDL   = WK_マスタ.企業CDL"
	xSql = xSql & "     , 企業名称L = WK_マスタ.企業名称L"
	xSql = xSql & "     , 店舗名称  = WK_マスタ.店舗名称"
	xSql = xSql & "  FROM SVK_仕入先元帳" 
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "(SELECT WK_TBL.企業CD"
	xSql = xSql & "      , " & xstrItemKigyoCD_L   & " AS 企業CDL"
	xSql = xSql & "      , " & xstrItemKigyoNM_L   & " AS 企業名称L"
	xSql = xSql & "      , WK_TBL.店舗CD"
	xSql = xSql & "      , " & xstrItemTenpoNM     & " AS 店舗名称"
	xSql = xSql & "      , " & xstrItemKigyoDisp_R & " AS 企業名称R"
	xSql = xSql & "   FROM "
	xSql = xSql & "        (SELECT * "
	xSql = xSql & "           FROM SVK_仕入先元帳" 
	xSql = xSql & "          WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "            AND 作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & "        ) WK_TBL"
	xSql = xSql & xstrJoinSql
	xSql = xSql & " )WK_マスタ "
	xSql = xSql & "    ON SVK_仕入先元帳.企業CD = WK_マスタ.企業CD"
	xSql = xSql & "   AND SVK_仕入先元帳.店舗CD = WK_マスタ.店舗CD"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
	'SQL実行
	objConn.EXECUTE xSql
	If err <> 0 Then
		'エラー
	    apintError = 99
		Call csOutputLogTxt(err.number, "afUpdateWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		Exit Function
	End If	
	
	afUpdateWkData = True
	
End function
%>		

<%
Function afReportHTML()
'************************************************************************
'*  関数名　　: Function afReportHTML() 
'*  版数　　　: 001
'*  機能概要　: 帳票表示HTMLの作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/02/08 Ver 10.2.8　SVF化対応 by 大庭
'*			　: 2011/10/17 Rev 11.10.17 店舗単位表示対応 by 酒匂
'************************************************************************
	Dim xSql
	Dim xobjSvf		'帳票エンジン
	Dim xTaisyo

On Error Resume Next
	
	afReportHTML = False

'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	xTaisyo = left(apstrDateF,4) & "年" & mid(apstrDateF,6,2) & "月" & mid(apstrDateF,9,2) & "日" & "～" & left(apstrDateT,4) & "年" & mid(apstrDateT,6,2) & "月" & mid(apstrDateT,9,2) & "日"
	
	xSql = ""
	xSql = xSql & "SELECT *"
	xSql = xSql & "     , 0 AS ソート"
	xSql = xSql & "     , '" & xTaisyo & "' AS 対象日"
	xSql = xSql & "     , " & Request("selBumonDsp") & " AS 部門表示区分"
	xSql = xSql & "     , " & Request("selKamokuDsp") & " AS 科目表示区分"
	xSql = xSql & "     , '" & apintKingaku & "' AS 金額表示区分"
	xSql = xSql & "  FROM SVK_仕入先元帳"   
    xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
    xSql = xSql & "   AND 作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & "   AND 店舗CD <> " & apintHontenpoCD
	xSql = xSql & " UNION "
	xSql = xSql & "SELECT *"
	xSql = xSql & "     , 1 AS ソート"
	xSql = xSql & "     , '" & xTaisyo & "' AS 対象日"
	xSql = xSql & "     , " & Request("selBumonDsp") & " AS 部門表示区分"
	xSql = xSql & "     , " & Request("selKamokuDsp") & " AS 科目表示区分"
	xSql = xSql & "     , '" & apintKingaku & "' AS 金額表示区分"
	xSql = xSql & "  FROM SVK_仕入先元帳"      
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & "   AND 店舗CD = " & apintHontenpoCD
	xSql = xSql & " ORDER BY"
	
	'部門・科目表示あり
	If Request("selBumonDsp") = "1" And Request("selKamokuDsp") = "1" Then
		xSql = xSql & " 仕入先CD,ソート,店舗CD,部門CD,科目CD,仕入年月日,仕入区分,伝票番号,行番号"
	'部門表示あり・科目表示なし
	Elseif Request("selBumonDsp") = "1" And Request("selKamokuDsp") = "0" Then
		xSql = xSql & " 仕入先CD,ソート,店舗CD,部門CD,仕入年月日,仕入区分,伝票番号,行番号"
	'部門表示なし・科目表示あり
	Elseif Request("selBumonDsp") = "0" And Request("selKamokuDsp") = "1" Then
		xSql = xSql & " 仕入先CD,ソート,店舗CD,科目CD,仕入年月日,仕入区分,伝票番号,行番号"
	'その他
	Else
		xSql = xSql & " 仕入先CD,ソート,店舗CD,仕入年月日,仕入区分,伝票番号,行番号"
	End If
	
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, false)
		Case SQL_NG
			'SQLエラー
			Call asErrorHTML(1)
			Exit Function
		Case SQL_DATA_NONE
			'データ無し
			call asErrorHTML(0)
			
			If PG_KANSHI="ON" Then
				Call cfSrchWriteEndLog(False, apstrSysDate)
			End If
			Exit Function
	End Select
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆	
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	Select Case request("selMeisai")
	Case "1"
		'伝票明細単位
		xobjSvf.pLayoutFileName = "gkr040_1.xml"
	Case "0"
		'伝票単位
		xobjSvf.pLayoutFileName = "gkr040_2.xml"
	Case "2"
		'店舗合計　Rev11.10.17 add
		xobjSvf.pLayoutFileName = "gkr040_3.xml"
	End Select
	
	'部門表示有無
	If (request("selBumonDsp")="1") Then
		xobjSvf.AddItemAssign "部門区分", "1"
	Else
		xobjSvf.AddItemAssign "部門区分", "0"
	End If

	'科目表示有無
	If (request("selKamokuDsp")="1") Then
		xobjSvf.AddItemAssign "科目区分", "1"
	Else
		xobjSvf.AddItemAssign "科目区分", "0"
	End If
	
	'支払・残高非表示フラグ
	If apblnTenpoSelFlag Then
		xobjSvf.AddItemAssign "残高非表示フラグ", "1"
	Else
		xobjSvf.AddItemAssign "残高非表示フラグ", "0"
	End If
	
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing


	'操作監視履歴(検索終了)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteEndLog(False, apstrSysDate)
	End If
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

%>
<script language="javascript">
<!--
	ajButtonOn();
//-->
</script>
<%
	
	'帳票表示HTMLの生成
	If bRunSuccess Then
		Call SendActiveXHTML_PDF(apblnChkPopUp, "asReTry()")
	Else
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()
	
	afReportHTML = True

End Function
%>

<%
Sub asErrorHTML(vError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 山本
'*            : 2009/03/10 Rev 9.3.10 ストアド移行 by 鈴木
'************************************************************************
	Dim xMsg  'エラーメッセージ
	
	If PG_KANSHI = "ON" Then
		Call cfSrchWriteEndLog(false, apstrSysDate)
	End If
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

	
	'エラー分別
	Select Case vError
		Case 0
			xMsg = "検索データはありませんでした。"
		Case 1
			xMsg = "店舗マスタにデータがありませんでした。"
		Case 99
			xMsg = "処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
	End Select

%>
<script language="javascript">
<!--
ajButtonOn();
//-->
</script>
<body>
<table width="100%" height="100%">
<tr align="center">
	<td align="center">
		<strong><font color="red"><% = xMsg %></font></strong>
	</td>
</tr>
</table>
</body>
</html>
<%
End Sub
%>

