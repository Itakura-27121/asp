<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Buffer = true 

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
Dim SyainNM
Dim aglngSyainCd
Dim agstrErrMD

'************************************************************************
'*  ファイル名  : crw.asp
'*  機能概要    : 明細画面を表示
'*  備考        :
'*  更新履歴    : 2007/12/05 Rev7.12.10 新規作成 by 安倍
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'*  　　　　    : Rev 22.2.17 No.213 ポケットフーズ様専用画面ブラウザ対応（s-1090） by 西野
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>

<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/cTime.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% =  GE_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

function ajButtonOn(){
	parent.fraCommand.imgKensaku.removeAttribute("disabled");
	parent.fraCommand.imgKensaku.src="../images/preview.gif";
}

function ajSetname(pSyain){
	parent.list.idSyainNm.innerText = " " + pSyain;
}
//-->
</script>
</head>

<%
'使用する変数
Dim agstrSessionID				'SESSIONID
Dim agstrSystemDate				'システム日付
Dim agstrSyainCd				'社員ＣＤ	
Dim aglngKigyoCd				'引継企業CD
Dim aglngTenpoCd				'引継店舗CD
Dim aglngBusyoCd				'引継部署CD
Dim agstrNengetuTo				'引継年月To
Dim agstrNengetuFrom			'引継年月From
Dim agstrJyugyoinKbn			'従業員区分(0:社員, 1:PA, 2:全員)
dim agstrSyainNm				'社員名称
Dim aglngTotalData				'検索データ総数
Dim agstrTblData()				'検索データ
Dim agstrResultFlg				'検索結果フラグ
dim agInsData()                 'ワークテーブル登録用データ◆

Dim apstrTenpoCd				'選択店舗CD
Dim apstrKigyoCd				'選択企業CD
Dim apstrKigyoKbn				'企業区分

'ループ処理用変数
Dim aparrKigyoLoopDataTbl		'企業CDﾙｰﾌﾟの配列
Dim aparrTenpoCSVLoopDataTbl	'企業CDﾙｰﾌﾟで処理対象となる店舗CDCSVの配列
Dim apstrLoopKigyoCd			'ﾙｰﾌﾟ処理内企業CD
Dim apstrLoopTenpoCdCSV			'ﾙｰﾌﾟ処理内店舗CDCSV
Dim apintKigyoCdLoopCnt			'企業CDﾙｰﾌﾟの件数

Dim apintError					'ｴﾗｰｺｰﾄﾞ

const WORK_SET_ERR = -500		'Work作成時のエラー

	'メイン
	call asMain

Sub asMain()

	Dim xIdx				'ﾙｰﾌﾟｶｳﾝﾀ

	'セッションチェック
	if not cfSessionChk then exit sub

	'データベース接続
	call cfConnectDatabase

'☆☆☆　Satus表示　☆☆☆☆
	apcntStatus=20
	call csSetPGSTATUS_H()
'☆☆☆　Satus表示　☆☆☆☆
	
	'SVRでログイン時、店舗の企業と部門の企業が不一致の場合は、データなし
	IF Session("PROCID") = "GER163" AND Request("selBusyo") <> "NOSELECT" AND Request("selTenpo") <> "NOSELECT" then
		IF Trim(CStr(Left(Request("selTenpo"),8))) <> Trim(CStr(Left(Request("selBusyo"),8))) Then
			Call asErrorHTML(SQL_DATA_NONE)
			Exit Sub
		End if
	END IF
	
	agstrSessionID = Session.SessionID				'SESSIONID
	agstrSystemDate = cfSetDatetime()				'システム日付
	apstrKigyoCd	= Trim(CStr(Session("wk_ComCD")))				'企業CD
	apstrTenpoCd	= Trim(CStr(Session("wk_BrcCD")))				'店舗CD
	apstrKigyoKbn   = Trim(CStr(Session("wk_ComType")))				'企業区分
	aglngKigyoCd = Session("wk_ComCD")				'引継企業CD
	If Request("selTenpo") = "NOSELECT" Then		'引継店舗CD
		aglngTenpoCd = ""
	Else
		aglngTenpoCd = Request("selTenpo")
	End If
	If Request("selBusyo") = "NOSELECT" Then
		aglngBusyoCd = ""
	Else
		IF Session("PROCID") = "GER163" then
			aglngBusyoCd = Trim(CStr(Right(Request("selBusyo"),4)))
		else
			aglngBusyoCd = Request("selBusyo")
		end if
	End If
	If Request("txtSyainCd") = null Then			'社員CD
		agstrSyainCd = ""
	Else
		agstrSyainCd = Request("txtSyainCd")
	End If
	agstrNengetuFrom = Request("selYearFrom") & "/" & Request("selMonthFrom") & "/" & Request("selDayFrom")
	agstrNengetuTo = Format(DateAdd("d", 13, agstrNengetuFrom), "yyyy/mm/dd")
	agstrJyugyoinKbn = Request("rdoJugyoin")

''Response.Write "<br>" & agstrSessionID
''Response.Write "<br>" & agstrSystemDate
''Response.Write "<br>" & aglngKigyoCd
''Response.Write "<br>" & aglngTenpoCd
''Response.Write "<br>" & aglngBusyoCd
''Response.Write "<br>" & agstrSyainCd
''Response.Write "<br>" & agstrNengetuFrom
''Response.Write "<br>" & agstrNengetuTo
''Response.Write "<br>" & Request("rdoJugyoin")

	' 操作監視履歴テーブルに処理開始を記録
	If PG_KANSHI = "ON" Then
		Call cfSrchWriteLog(false, agstrSystemDate)
	End If
	
	
	'----------------------------------------------
	'　処理対象企業、店舗の設定
	'----------------------------------------------
	If Not afSetOutputKigyoTenpo() Then
		Call asErrorHTML(apintError)
		Exit Sub
	End If
	
	'----------------------------------------------
	'　企業毎ループでワーク登録処理実行
	'----------------------------------------------
	'▽▽▽▽ 企業毎ループここから ▽▽▽▽
	For xIdx = 0 To (apintKigyoCdLoopCnt - 1)
			
		'処理対象企業CD、店舗CDのセット
		
		aglngKigyoCd = aparrKigyoLoopDataTbl(xIdx)
		aglngTenpoCd = aparrTenpoCSVLoopDataTbl(xIdx)
		
		'処理対象店舗がある場合のみ以降の処理を行う
	'	If apstrTenpoCd <> "" Then
		
		
		'E_人員配置Fのチェック
		If afCheckHaichiTable = False Then
			Exit Sub
		End If
		
	'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(2)
	'☆☆☆　Satus表示　☆☆☆☆

		' ワークテーブル作成処理
		If afCreateWorkTable = False Then
		'	Exit Sub
		End If
		
	'	End If
			
	Next

	
		'ワークテーブル更新
		If (afUpdateWkData = False) Then
			Call asErrorHTML(apintError)
			Exit Sub
		End If
	
	' レポート出力
	'If afOpenRpt = False Then
	IF afReportHTML = false then
		Call asErrorHTML(apintError)
		Exit Sub
	End If

	%>
	<script Language="JavaScript">
	<!--
		parent.fraCommand.asEnablePreviewButton();
	//-->
	</script>
	<%

	'データベース接続解除
	call cfCloseDatabase
end sub
%>

<%
Function afSetOutputKigyoTenpo()
'************************************************************************
'*  関数名　　: Function afSetOutputKigyoTenpo() 
'*  版数　　　: 001
'*  機能概要　: 出力対象企業/店舗の設定
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2010/02/02 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xSql
	Dim xIdx
	Dim xJdx
	Dim xintTempCnt
	Dim xarrTempTbl()
	Dim xarrTempTenpos
	Dim xstrReqSelKigyoCSV	'前画面選択企業CDのCSV
	Dim xstrReqSelTenpoCSV	'前画面選択店舗CDのCSV(ｼﾞｰｻﾞｰSVRの場合は企業CD+店舗CD)
	
On Error Resume Next
	
	afSetOutputKigyoTenpo = False
	
	'合計出力フラグ、店舗選択フラグを初期化
	apblnFlgOutputSumKigyo   = False
	apblnFlgOutputSumTenpo   = False
	apblnFlgTenpoNoSelect    = False
	apblnFlgTenpoMultiSelect = False
	
	'前画面入力値を取得
	xstrReqSelKigyoCSV = Replace(CStr(Request("selKigyo")), " ", "")
	xstrReqSelTenpoCSV = Replace(CStr(Request("selTenpo")), " ", "")
	'店舗選択無しの場合、全店舗分のCSV文字列を取得する
	If InStr(xstrReqSelTenpoCSV, "NOSELECT") <> 0 Then
		apblnFlgTenpoNoSelect  = True
		If Not cfGetTenpoCSV(aglngKigyoCd, Session("LogonId"), 0, Right(Session("PROCID"),1), xstrReqSelTenpoCSV, True, True, "", False) Then
			Call csOutputLogTxt(err.number, "asMain(crw.asp):店舗CSV取得ｴﾗｰ", "Error", "gar590")
			apintError = SQL_NG
			Exit Function
		End If
	Else
		apblnFlgTenpoNoSelect    = False
		apblnFlgTenpoMultiSelect = (InStr(xstrReqSelTenpoCSV, ",") <> 0)
		'各コードをｼﾝｸﾞﾙｸｫｰﾄで囲う(SQL実行時のｵｰﾊﾞｰﾌﾛｰ回避のため)
		xstrReqSelTenpoCSV = "'" & Replace(xstrReqSelTenpoCSV, ",", "','") & "'"
	End If
	
	'表示対象企業・店舗取得
	xSql = ""
	xSql = xSql & "SELECT M_企業.企業CD"
	xSql = xSql & "     , M_店舗.店舗CD"
	xSql = xSql & "  FROM M_企業"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_店舗"
	xSql = xSql & "    ON M_企業.企業CD = M_店舗.企業CD"
	xSql = xSql & " WHERE 1 = 1"
	Select Case Right(Session("PROCID"), 1)
		Case "0"	'★通常機能
			xSql = xSql & "  AND M_企業.企業CD = " & xstrReqSelKigyoCSV
			xSql = xSql & "  AND M_店舗.店舗CD IN (" & xstrReqSelTenpoCSV & ")"
		Case "1","2"	'★ｼﾞｰ/ｻﾞｰ機能
			If xstrReqSelKigyoCSV <> "0" Then
				'企業選択が有る場合
				xSql = xSql & "  AND M_企業.企業CD = " & xstrReqSelKigyoCSV
			End If
			xSql = xSql & " AND Convert(Numeric,  Right('0000000' + Convert(Varchar, M_店舗.企業CD) ,8)"
			xSql = xSql & "                       + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) ) IN (" & xstrReqSelTenpoCSV & ")"
		Case "3"	'★SVR機能
			xSql = xSql & " AND Convert(Numeric,  Right('0000000' + Convert(Varchar, M_店舗.企業CD) ,8)"
			xSql = xSql & "                       + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) ) IN (" & xstrReqSelTenpoCSV & ")"
			If Request("selTenpo") = "NOSELECT" AND  Request("selBusyo") <> "NOSELECT" Then
				xSql = xSql & "  AND M_企業.企業CD = " & Trim(CStr(Left(Request("selBusyo"),8)))
			End if
	End Select
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       M_企業.企業CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempTbl, False)	
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afSetOutputKigyoTenpo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar590")
			apintError = 99
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			apintError = 0
			Exit Function
	End Select
	
	'取得データを企業別に分類しながら配列にセット
	apintKigyoCdLoopCnt = 0
	For xIdx = 0 To (xintTempCnt - 1)
		If xIdx = 0 Then
			'初回時、データセット
			Redim aparrKigyoLoopDataTbl(0)
			Redim aparrTenpoCSVLoopDataTbl(0)
			apintKigyoCdLoopCnt = 1
			aparrKigyoLoopDataTbl(0)    = Trim(CStr(xarrTempTbl(0, 0)))
			aparrTenpoCSVLoopDataTbl(0) = Trim(CStr(xarrTempTbl(1, 0)))
		Else
			'２回目以降、企業ブレイクを監視
			If Trim(CStr(xarrTempTbl(0, xIdx - 1))) <> Trim(CStr(xarrTempTbl(0, xIdx))) Then
				'企業か業態のブレイク時、新たな配列を確保
				Redim Preserve aparrKigyoLoopDataTbl(apintKigyoCdLoopCnt)
				Redim Preserve aparrTenpoCSVLoopDataTbl(apintKigyoCdLoopCnt)
				aparrKigyoLoopDataTbl(apintKigyoCdLoopCnt)    = Trim(CStr(xarrTempTbl(0, xIdx)))
				aparrTenpoCSVLoopDataTbl(apintKigyoCdLoopCnt) = Trim(CStr(xarrTempTbl(1, xIdx)))
				apintKigyoCdLoopCnt = apintKigyoCdLoopCnt + 1
			Else
				'同一企業の場合、店舗CDを追加
				aparrTenpoCSVLoopDataTbl(apintKigyoCdLoopCnt - 1) = aparrTenpoCSVLoopDataTbl(apintKigyoCdLoopCnt - 1) & "," & Trim(CStr(xarrTempTbl(1, xIdx)))
			End If
		End If
	Next
	
	'店舗選択無しの場合、合計フラグの設定を行う
	If apblnFlgTenpoNoSelect Then
		apblnFlgOutputSumKigyo = (apintKigyoCdLoopCnt <> 1)
		apblnFlgOutputSumTenpo = (apintKigyoCdLoopCnt = 1)
	End If
	
	afSetOutputKigyoTenpo = True
End Function
%>

<%
Function afCheckHaichiTable()
'************************************************************************
'*  関数名　　: Function afCheckHaichiTable() 
'*  版数　　　: 001
'*  機能概要　: E_人員配置Fのチェック
'*            :  1.所属店舗以外へのシフトの設定がないか
'*            :  2.所属部署以外へのシフトの設定がないか
'*            :  3.1日内に2度以上のシフト設定がされていないか
'*  引数　　　: 無し
'*  戻り値　　: True:正常, False:異常
'*  備考　　　:
'*  更新履歴　: 2007/12/26 Rev7.12.10 新規作成 by M.Iiduka
'************************************************************************
Dim xSql
Dim xIdx
Dim xJdx
Dim xDate
Dim xHaichiData()
Dim xHaichiCnt
Dim xCount
Dim xShainCd

	afCheckHaichiTable = False

	For xIdx = 0 To 13
		xDate = Format(DateAdd("d", xIdx, agstrNengetuFrom), "yyyy/mm/dd")
		'SQL文
		xSql = "select E_人員配置F.社員CD,E_人員配置F.店舗CD,E_人員配置F.部署CD"
		xSql = xSql & ",(case when M_社員.新店舗開始日 <= '" & xDate & "' then M_社員.新店舗CD else M_社員.店舗CD end) 真店舗CD"
		xSql = xSql & ",(case when M_社員.新店舗開始日 <= '" & xDate & "' then M_社員.新部署CD else M_社員.部署CD end) 真部署CD"
		xSql = xSql & " from E_人員配置F"
		xSql = xSql & " left join M_社員"
		xSql = xSql & " on E_人員配置F.企業CD = M_社員.企業CD"
		xSql = xSql & " and E_人員配置F.社員CD = M_社員.社員CD"
	
		xSql = xSql & " where E_人員配置F.企業CD = " & aglngKigyoCd
		If aglngTenpoCd <> "" Then
		'	xSql = xSql & " and (case when M_社員.新店舗開始日 <= '" & xDate & "' then M_社員.新店舗CD else M_社員.店舗CD end) in (" & aglngTenpoCd & ")"
			xSql = xSql & " and E_人員配置F.店舗CD in (" & aglngTenpoCd & ")"
		End If
		If aglngBusyoCd <> "" Then
			xSql = xSql & " and (case when M_社員.新店舗開始日 <= '" & xDate & "' then M_社員.新部署CD else M_社員.部署CD end) = " & aglngBusyoCd
		End If
		If agstrSyainCd <> "" Then
			xSql = xSql & " and E_人員配置F.社員CD = " & agstrSyainCd
		End If
		xSql = xSql & " 	and E_人員配置F.年月日 = '" & xDate & "'"
		Select Case agstrJyugyoinKbn
			Case 0
				' 社員の場合
				xSql = xSql & " and M_社員.社員区分 = 0 "
			Case 1
				' PAの場合
				xSql = xSql & " and M_社員.社員区分 in (1, 2) "
		End Select
	    xSql = xSql & " order by E_人員配置F.社員CD "
		Select Case cfMkArraySearchData(xSql, xHaichiCnt, xHaichiData, false)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afCheckHaichiTable(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","ger160")
			Call asErrorHTML(99)
			Exit Function
		End Select
		
		For xJdx = 0 To xHaichiCnt - 1
			'他店舗へのシフトチェック
			If CStr(xHaichiData(1,xJdx)) <> CStr(xHaichiData(3,xJdx)) Then
				aglngSyainCd = xHaichiData(0,xJdx)
				agstrErrMD = right(xDate,5)
				Call asErrorHTML(4)
				Exit Function
			End if
			'他部署へのシフトチェック
			If CStr(xHaichiData(2,xJdx)) <> CStr(xHaichiData(4,xJdx)) Then
				aglngSyainCd = xHaichiData(0,xJdx)
				agstrErrMD = right(xDate,5)
				Call asErrorHTML(5)
				Exit Function
			End if
		Next
		'1日内に2度以上のシフトチェック
		If xHaichiCnt > 0 Then
			xShainCd = xHaichiData(0,0)
		End If
		xCount = 0
		For xJdx = 0 To xHaichiCnt - 1
			If CStr(xShainCd) = CStr(xHaichiData(0,xJdx)) Then
				xCount = xCount + 1
				If xCount > 1 Then
					aglngSyainCd = xHaichiData(0,xJdx)
					agstrErrMD = right(xDate,5)
					Exit For
				End If
			Else
				xCount = 1
			End If
			xShainCd = xHaichiData(0,xJdx)
		Next
		If xCount > 1 Then
			Call asErrorHTML(6)
			Exit Function
		End If
		
	Next
	
	afCheckHaichiTable = True
	Exit Function
	
End Function
%>

<%
Function afCreateWorkTable()
'************************************************************************
'*  関数名　　: Function afCreateWorkTable() 
'*  版数　　　: 001
'*  機能概要　: シフト表出力データをワークテーブルに登録
'*  引数　　　: 無し
'*  戻り値　　: True:正常, False:異常
'*  備考　　　:
'*  更新履歴　: 2007/12/10 Rev7.12.10 新規作成 by 安倍
'************************************************************************
	Dim xSql
	Dim xHaichiTbl()
	Dim xHaichiCnt
	Dim xErrNumber
	Dim xErrDescription

	afCreateWorkTable = False

	' E_人員配置Fから対象となる従業員データをワークテーブルに登録
	If afInsertBase = False Then
		Exit Function
	End If

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(5)
'☆☆☆　Satus表示　☆☆☆☆

	' E_人員配置Fからシフト作成されているデータをワークテーブルに登録
	If afUpdateShiftData = False Then
		Exit Function
	End If

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(5)
'☆☆☆　Satus表示　☆☆☆☆

	' 必要人数をワークテーブルに登録
	If afUpdateNinzu = False Then
		Exit Function
	End If

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(5)
'☆☆☆　Satus表示　☆☆☆☆

	afCreateWorkTable = True
	Exit Function
	
End Function
%>

<%
Function afInsertBase()
'************************************************************************
'*  関数名　　: Function afInsertBase() 
'*  版数　　　: 001
'*  機能概要　: E_人員配置Fから指定検索条件に合致するデータをワークテーブルに登録
'*  引数　　　: 無し
'*  戻り値　　: True:正常, False:異常
'*  備考　　　:
'*  更新履歴　: 2007/12/10 Rev7.12.10 新規作成 by 安倍
'************************************************************************
	Dim xSql
	Dim xWhere
	Dim xErrNumber
	Dim xErrDescription

	afInsertBase = False
On Error Resume Next

	xWhere = xWhere & " where E_人員配置F.企業CD = " & aglngKigyoCd
	If aglngTenpoCd <> "" Then
		xWhere = xWhere & " and E_人員配置F.店舗CD in (" & aglngTenpoCd & ")"
	End If
	If aglngBusyoCd <> "" Then
		xWhere = xWhere & " and E_人員配置F.部署CD = " & aglngBusyoCd
	End If
	If agstrSyainCd <> "" Then
		xWhere = xWhere & " and E_人員配置F.社員CD = " & agstrSyainCd
	End If
	xWhere = xWhere & " 	and E_人員配置F.年月日 between '" & agstrNengetuFrom & "' and '" & agstrNengetuTo & "' "
	Select Case agstrJyugyoinKbn
		Case 0
			' 社員の場合
			xWhere = xWhere & " and M_社員.社員区分 = 0 "
		Case 1
			' PAの場合
			xWhere = xWhere & " and M_社員.社員区分 in (1, 2) "
	End Select

	' 対象期間内の人員配置されているデータからワークテーブルにデータ登録
	xSql = " insert into SVE_ｼﾌﾄ表15日 ( "
	xSql = xSql & " SESSIONID, 作成日時, 企業CD, 企業名称L, 年月日, ｼﾌﾄ作成日時, 店舗ﾌﾗｸﾞ, 店舗CD, 店舗名称, 部署CD, 部署名称, 社員CD, 氏名 "
	xSql = xSql & " ) "
	xSql = xSql & " select "
	xSql = xSql & " 	'" & agstrSessionID & "' as SESSIONID, '" & agstrSystemDate & "' as 作成日時, "
	xSql = xSql & " 	E_人員配置F.企業CD, M_企業.企業略称, "
	xSql = xSql & " 	'" & agstrNengetuFrom & "', W_ｼﾌﾄ作成日付.ｼﾌﾄ作成日付, "
	If Request("selBusyo") = "NOSELECT" Then
		xSql = xSql & " 1,"
	Else
		xSql = xSql & " 0,"
	End if
	xSql = xSql & " 	E_人員配置F.店舗CD, M_店舗.店舗名称, "
	xSql = xSql & " 	E_人員配置F.部署CD, M_部署.部署名称, "
	xSql = xSql & " 	E_人員配置F.社員CD, M_社員.氏名 "
	xSql = xSql & " from E_人員配置F "
	xSql = xSql & " left join M_企業 on "
	xSql = xSql & " 	E_人員配置F.企業CD = M_企業.企業CD "
	xSql = xSql & " left join M_店舗 on "
	xSql = xSql & " 	E_人員配置F.企業CD = M_店舗.企業CD and E_人員配置F.店舗CD = M_店舗.店舗CD "
	xSql = xSql & " left join M_部署 on "
	xSql = xSql & " 	E_人員配置F.企業CD = M_部署.企業CD and E_人員配置F.部署CD = M_部署.部署CD "
	xSql = xSql & " left join M_社員 on  "
	xSql = xSql & " 	E_人員配置F.企業CD = M_社員.企業CD and E_人員配置F.社員CD = M_社員.社員CD "

	xSql = xSql & " left join ( "
	xSql = xSql & " 	select E_人員配置F.企業CD,E_人員配置F.店舗CD,max(E_人員配置F.更新日付) as シフト作成日付 "
	xSql = xSql & " 	from E_人員配置F left join M_社員 on "
	xSql = xSql & " 		E_人員配置F.企業CD = M_社員.企業CD and E_人員配置F.社員CD = M_社員.社員CD " & xWhere
	xSql = xSql & " 	group by E_人員配置F.企業CD,E_人員配置F.店舗CD "
	xSql = xSql & " ) W_シフト作成日付 on "
	xSql = xSql & " 	E_人員配置F.企業CD = W_シフト作成日付.企業CD AND E_人員配置F.店舗CD = W_シフト作成日付.店舗CD "
	xSql = xSql & xWhere
	xSql = xSql & " group by "
	xSql = xSql & " 	E_人員配置F.企業CD, M_企業.企業略称, "
	xSql = xSql & " 	W_ｼﾌﾄ作成日付.ｼﾌﾄ作成日付, "
	xSql = xSql & " 	E_人員配置F.店舗CD, M_店舗.店舗名称, "
	xSql = xSql & " 	E_人員配置F.部署CD, M_部署.部署名称, "
	xSql = xSql & " 	E_人員配置F.社員CD, M_社員.氏名 "

	objConn.Execute xSql
	xErrNumber = Err.Number
	xErrDescription = Err.Description

	If xErrNumber <> 0 Then
		Call csOutputLogTxt(xErrNumber, "afInsertBase(crw.asp):" & xErrDescription & "【SQL】" & xSql, "Error", "ger160")
		Call asErrorHTML(99)
		Exit Function
	End If

	afInsertBase = True
	Exit Function
End Function
%>

<%
Function afUpdateShiftData()
'************************************************************************
'*  関数名　　: Function afUpdateShiftData() 
'*  版数　　　: 001
'*  機能概要　: E_人員配置Fからシフトされているデータをワークテーブルに登録
'*  引数　　　: 無し
'*  戻り値　　: True:正常, False:異常
'*  備考　　　:
'*  更新履歴　: 2007/12/10 Rev7.12.10 新規作成 by 安倍
'************************************************************************
	Dim xSql
	Dim xSyainTbl()
	Dim xSyainCnt
	Dim xShiftTbl()
	Dim xShiftCnt
	Dim xShiftTimeTotal
	Dim xShiftDateTotal
	Dim xIdx
	Dim xJdx
	Dim xErrNumber
	Dim xErrDescription

	afUpdateShiftData = False

	' ワークテーブルに登録されているレコードを取得
	xSql = "select SESSIONID, 作成日時, 企業CD, 店舗CD, 部署CD, 社員CD, 年月日 "
	xSql = xSql & " from SVE_ｼﾌﾄ表15日 "
	xSql = xSql & " where SESSIONID = '" & agstrSessionID & "' "
	xSql = xSql & " and 作成日時 = '" & agstrSystemDate & "' "
	xSql = xSql & " order by 社員CD, 店舗CD, 部署CD "

	Select Case cfMkArraySearchData(xSql, xSyainCnt, xSyainTbl, false)
		Case SQL_SUCCESS
		Case SQL_DATA_NONE
			'Call asErrorHTML(SQL_DATA_NONE)
			Exit Function
		Case Else
			Call csOutputLogTxt(err.number, "afUpdateShiftData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","ger160")
			Call asErrorHTML(99)
			Exit Function
	End Select

On Error Resume Next
	' 取得した1レコードずつシフト情報を取得してワークテーブルに更新
	For xIdx = 0 To xSyainCnt - 1
		' E_人員配置Fからシフト表出力対象の従業員のデータを取得
		xSql = "select 年月日, 出勤時間 + '-' + 退勤時間, 労働時間 "
		xSql = xSql & " from E_人員配置F "
		xSql = xSql & " where 企業CD = " & xSyainTbl(2, xIdx)
		xSql = xSql & " and 店舗CD = " & xSyainTbl(3, xIdx)
		xSql = xSql & " and 部署CD = " & xSyainTbl(4, xIdx)
		xSql = xSql & " and 社員CD = " & xSyainTbl(5, xIdx)
		xSql = xSql & " and 年月日 between '" & agstrNengetuFrom & "' and '" & agstrNengetuTo & "' "
		xSql = xSql & " order by 年月日 "

		Select Case cfMkArraySearchData(xSql, xShiftCnt, xShiftTbl, false)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afUpdateShiftData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","ger160")
			Call asErrorHTML(99)
			Exit Function
		End Select 

		' エラーデータが1件でもある場合はワーク更新は行わない
		xShiftTimeTotal = 0
		xShiftDateTotal = 0

		xSql = "update SVE_ｼﾌﾄ表15日 set "
		For xJdx = 0 To xShiftCnt - 1
			If xJdx > 0 Then
				xSql = xSql & ", "
			End If
			' 取得した情報でワークテーブルを更新するクエリを作成
			xSql = xSql & " 時間帯" & DateDiff("d", agstrNengetuFrom, xShiftTbl(0, xJdx)) + 1
			xSql = xSql & " = '" & xShiftTbl(1, xJdx) & "' "
			
			'ｼﾌﾄ時間を取得
			xSql = xSql & ", ｼﾌﾄ時間" & DateDiff("d", agstrNengetuFrom, xShiftTbl(0, xJdx)) + 1
			xSql = xSql & " = " & CCur(xShiftTbl(2, xJdx)) 

			' ｼﾌﾄ時間を合計
			xShiftTimeTotal = xShiftTimeTotal + CCur(xShiftTbl(2, xJdx))
			' ｼﾌﾄ日数をインクリメント
			xShiftDateTotal = xShiftDateTotal + 1
		Next
		xSql = xSql & ", ｼﾌﾄ時間 = " & xShiftTimeTotal
		xSql = xSql & ", ｼﾌﾄ日数 = " & xShiftDateTotal
		xSql = xSql & " where 企業CD = " & xSyainTbl(2, xIdx)
		xSql = xSql & " and 店舗CD = " & xSyainTbl(3, xIdx)
		xSql = xSql & " and 部署CD = " & xSyainTbl(4, xIdx)
		xSql = xSql & " and 社員CD = " & xSyainTbl(5, xIdx)

		objConn.Execute xSql
		xErrNumber = Err.Number
		xErrDescription = Err.Description
		If xErrNumber <> 0 Then
			Call csOutputLogTxt(err.number, "afUpdateShiftData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","ger160")
			Call asErrorHTML(99)
			Exit Function
		End If
	Next

	afUpdateShiftData = True
	Exit Function
End Function
%>
<%
Function afUpdateNinzu()
'************************************************************************
'*  関数名　　: Function afUpdateNinzu() 
'*  版数　　　: 001
'*  機能概要　: 必要人数をワークテーブルに登録
'*  引数　　　: 無し
'*  戻り値　　: True:正常, False:異常
'*  備考　　　:
'*  更新履歴　: 2007/12/10 Rev7.12.10 新規作成 by 安倍
'************************************************************************
	Dim xSql
	Dim xSubSql
	Dim xNinzuTbl()
	Dim xNinzuCnt
	Dim xIdx
	Dim xJdx
	Dim xBreakKey
	Dim xTempKey
	Dim xCurrentDate
	Dim xErrNumber
	Dim xErrDescription
	Dim xCount

	afUpdateNinzu = False
	
	' 必要人数を取得
	xSql = " select E_日別時間別人員F.企業CD, E_日別時間別人員F.店舗CD, E_日別時間別人員F.部署CD "
	xSql = xSql & ", E_日別時間別人員F.年月日, sum(E_日別時間別人員F.人数) "
	xSql = xSql & ", M_企業.企業略称, M_店舗.店舗名称, M_部署.部署名称 "
	xSql = xSql & " from E_日別時間別人員F "
	xSql = xSql & " inner join ( "
	xSql = xSql & " 	select 企業CD, 店舗CD, 部署CD from SVE_ｼﾌﾄ表15日 "
	xSql = xSql & " 	where SESSIONID = '" & agstrSessionID & "' and 作成日時 = '" & agstrSystemDate & "' "
	xSql = xSql & " 	group by 企業CD, 店舗CD, 部署CD "
	xSql = xSql & " ) as SVE_ｼﾌﾄ表15日 on "
	xSql = xSql & " 	E_日別時間別人員F.企業CD = SVE_ｼﾌﾄ表15日.企業CD and E_日別時間別人員F.店舗CD = SVE_ｼﾌﾄ表15日.店舗CD "
	xSql = xSql & " 	and E_日別時間別人員F.部署CD = SVE_ｼﾌﾄ表15日.部署CD "
	xSql = xSql & " left join M_企業 "
	xSql = xSql & " on E_日別時間別人員F.企業CD = M_企業.企業CD "
	xSql = xSql & " left join M_店舗 "
	xSql = xSql & " on E_日別時間別人員F.企業CD = M_店舗.企業CD "
	xSql = xSql & " and E_日別時間別人員F.店舗CD = M_店舗.店舗CD "
	xSql = xSql & " left join M_部署 "
	xSql = xSql & " on E_日別時間別人員F.企業CD = M_部署.企業CD "
	xSql = xSql & " and E_日別時間別人員F.部署CD = M_部署.部署CD "
	xSql = xSql & " where E_日別時間別人員F.年月日 between '" & agstrNengetuFrom & "' and '" & agstrNengetuTo & "' "
	xSql = xSql & " and E_日別時間別人員F.時間 = 99 and E_日別時間別人員F.分 = 99 "
	xSql = xSql & " group by E_日別時間別人員F.企業CD, E_日別時間別人員F.店舗CD, E_日別時間別人員F.部署CD , E_日別時間別人員F.年月日 "
	xSql = xSql & " ,M_企業.企業略称, M_店舗.店舗名称, M_部署.部署名称 "
	xSql = xSql & " order by E_日別時間別人員F.企業CD, E_日別時間別人員F.店舗CD, E_日別時間別人員F.部署CD , E_日別時間別人員F.年月日 "

	Select Case cfMkArraySearchData(xSql, xNinzuCnt, xNinzuTbl, false)
		Case SQL_SUCCESS
			xBreakKey = ""
			xCount = 0
			For xIdx = 0 To xNinzuCnt - 1
				' ブレークキーを設定 (企業CD + 店舗CD + 部署CD)
				xTempKey = Right("00000000" & xNinzuTbl(0, xIdx), 8) & Right("0000" & xNinzuTbl(1, xIdx), 4) & Right("0000" & xNinzuTbl(2, xIdx), 4)
				'If xBreakKey <> xTempKey Then
				'	' ブレークキーを変更
				'	xBreakKey = xTempKey
				'	xCount = xCount + 1
				'	xSubSql = ""

				'	xSql = " insert into SVE_ｼﾌﾄ表15日 ( "
				'	xSql = xSql & " SESSIONID, 作成日時, 企業CD, 店舗CD, 部署CD, 社員CD "
				'	xSql = xSql & ", 企業名称L, 店舗名称, 部署名称, 氏名 "
				'	xSql = xSql & ", 年月日, ｼﾌﾄ作成日時, 表示ﾌﾗｸﾞ, 店舗ﾌﾗｸﾞ"
				'	xSql = xSql & ", 項目1, 項目2, 項目3, 項目4, 項目5, 項目6, 項目7 "
				'	xSql = xSql & ", 項目8, 項目9, 項目10, 項目11, 項目12, 項目13, 項目14 "
				'	xSql = xSql & ", ｼﾌﾄ時間, ｼﾌﾄ日数 "
				'	xSql = xSql & " ) values ( "
				'	xSql = xSql & " '" & agstrSessionID & "', '" & agstrSystemDate & "' "
				'	xSql = xSql & ", " & xNinzuTbl(0, xIdx) & ", " & xNinzuTbl(1, xIdx) & ", " & xNinzuTbl(2, xIdx) & ", 0 "
				'	xSql = xSql & ", '" & xNinzuTbl(5, xIdx) & "', '" & xNinzuTbl(6, xIdx) & "', '" & xNinzuTbl(7, xIdx) & "',''"					
				'	xSql = xSql & ", '" & agstrNengetuFrom & "', '',1"
				'	If Request("selBusyo") = "NOSELECT" Then
				'		xSql = xSql & " ,1"
				'	Else
				'		xSql = xSql & " ,0"
				'	End if
				'	' 基点日を判定用に設定
				'	xCurrentDate = agstrNengetuFrom
				'	For xJdx = 1 To 14
				'		If xCurrentDate = xNinzuTbl(3, xIdx) Then
				'			xSql = xSql & ", '" & xNinzuTbl(4, xIdx) & "' "
				'			'xIdx = xIdx + 1
				'		Else
				'			xSql = xSql & ", '' "
				'		End If
				'		' 翌日を設定
				'		xCurrentDate = Format(DateAdd("d", 1, xCurrentDate), "yyyy/mm/dd")
				'	Next
				'	xSql = xSql & ", 0, 0 "
				'	xSql = xSql & " ) "
		
				'	objConn.Execute xSql
				'	xErrNumber = Err.Number
				'	xErrDescription = Err.Description
				'	If xErrNumber <> 0 Then
				'		Call csOutputLogTxt(err.number, "afUpdateNinzu(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","ger160")
				'		Call asErrorHTML(99)
				'		Exit Function
				'	End If
				'Else
					xSubSql = ""
					' 基点日を判定用に設定
					xCurrentDate = agstrNengetuFrom
					For xJdx = 0 + xCount To 13 + xCount
						If xCurrentDate = xNinzuTbl(3, xIdx) Then
							if xSubSql = "" then
								xSubSql = xSubSql & "必要人数" & (xJdx + 1 - xCount) & "=" & xNinzuTbl(4, xIdx) & " "
							else
								xSubSql = xSubSql & ",必要人数" & (xJdx + 1 - xCount) & "=" & xNinzuTbl(4, xIdx) & " "
							end if
						End If
						' 翌日を設定
						xCurrentDate = Format(DateAdd("d", 1, xCurrentDate), "yyyy/mm/dd")
					Next
					
					xSql = " update SVE_ｼﾌﾄ表15日 set "
					'xSql = xSql & " 社員CD = 0"
					xSql = xSql & xSubSql
					xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
					xSql = xSql & " AND 作成日時 = '" & agstrSystemdate & "'"
					xSql = xSql & " and 企業CD = " & xNinzuTbl(0, xIdx)
					xSql = xSql & " and 店舗CD = " & xNinzuTbl(1, xIdx)
					xSql = xSql & " and 部署CD = " & xNinzuTbl(2, xIdx)
					'xSql = xSql & " and 社員CD = 0"
					'xSql = xSql & " and 表示ﾌﾗｸﾞ = 1"
					objConn.Execute xSql
					xErrNumber = Err.Number
					xErrDescription = Err.Description
					If xErrNumber <> 0 Then
						Call csOutputLogTxt(err.number, "afUpdateNinzu(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","ger160")
						Call asErrorHTML(99)
						Exit Function
					End If
				
				'End If

			Next

		Case SQL_DATA_NONE
		Case Else
			Call csOutputLogTxt(err.number, "afUpdateNinzu(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","ger160")
			Call asErrorHTML(99)
			Exit Function
	End Select

	afUpdateNinzu = True
	Exit Function
End Function
%>

<%
Function afUpdateWkData()
'************************************************************************
'*  関数名　　: function afUpdateWkData() 
'*  版数　　　: 001
'*  機能概要　: WKデータ更新
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　: 
'*  更新履歴　: 2010/02/15 Ver 001 版数を001とする by 弓山
'************************************************************************
	Dim xSql
	Dim xIdx
	Dim xJdx
	Dim xstrJoinSql
	Dim xstrItemKigyoCD_L
	Dim xstrItemKigyoNM_L
	Dim xstrItemKigyoDisp_R
	Dim xstrItemTenpoNM
	Dim xlngJskTenpoCnt
	Dim xarrJskTenpoTbl()
	
	dim agstrWHERE
	dim agstrWHERE_YOSAN
	dim agstrWHERE_ZEN
	dim agstrJOIN_BHOLIDAY
	
	dim xintTempDateCnt
	
	afUpdateWkData = False

On Error Resume Next
	
	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(apstrKigyoCd, apstrTenpoCd, apstrKigyoKbn, "WK_TBL", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'エラー
		apintError = 99
		Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error","ger160")
		Exit Function
	End If

	'----------------------------------------------
	'帳票表示名称を更新
	'----------------------------------------------
	xSql = ""
	xSql = ""
	xSql = xSql & "UPDATE SVE_ｼﾌﾄ表15日" 
	xSql = xSql & "   SET 企業CDL  = WK_マスタ.企業CDL"
	xSql = xSql & "     , 企業名称L  = WK_マスタ.企業名称L"
	xSql = xSql & "     , 店舗名称  = WK_マスタ.店舗名称"
	xSql = xSql & "     , 企業名称R  = WK_マスタ.企業名称R"
	xSql = xSql & "  FROM SVE_ｼﾌﾄ表15日" 
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "(SELECT WK_TBL.企業CD"
	xSql = xSql & "     , " & xstrItemKigyoCD_L   & " AS 企業CDL"
	xSql = xSql & "     , " & xstrItemKigyoNM_L   & " AS 企業名称L"
	xSql = xSql & "     , WK_TBL.店舗CD"
	xSql = xSql & "     , " & xstrItemTenpoNM     & " AS 店舗名称"
	xSql = xSql & "     , " & xstrItemKigyoDisp_R & " AS 企業名称R"
	xSql = xSql & "  FROM "
	xSql = xSql & " (select * "
	xSql = xSql & "  FROM SVE_ｼﾌﾄ表15日" 
	xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & agstrSystemdate & "'"
	xSql = xSql & "       ) WK_TBL"
	xSql = xSql & xstrJoinSql
	xSql = xSql & " )WK_マスタ "
	xSql = xSql & "    ON SVE_ｼﾌﾄ表15日" & ".企業CD = WK_マスタ.企業CD"
	xSql = xSql & "   AND SVE_ｼﾌﾄ表15日" & ".店舗CD = WK_マスタ.店舗CD"
	xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & agstrSystemdate & "'"
	
	'SQL実行
	objConn.EXECUTE xSql
	If err <> 0 Then
		'エラー
	    apintError = 99
		Call csOutputLogTxt(err.number, "afUpdateWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar590")
		Exit Function
	End If	
	
	afUpdateWkData = True
	
end function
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
'*  更新履歴　: 2010/02/15 Ver 001 版数を001とする by 弓山
'************************************************************************
	Dim xSql
	Dim xobjSvf		'帳票エンジン
	
On Error Resume Next
	
	afReportHTML = False
	
	
	'帳票データ抽出用SQL
	xSql = ""
	xSql = "SELECT * "
	xSql = xSql & " FROM SVE_ｼﾌﾄ表15日"
	xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & " AND 作成日時 = '" & agstrSystemdate & "'"
	xSql = xSql & " ORDER BY 企業CD,店舗CD,部署CD,社員CD"
	
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, True)
		Case SQL_NG
			'SQLエラー
			apintError = 99
			Call csOutputLogTxt(err.number, "afReportHTML(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","ger160")
			Exit Function
		Case SQL_DATA_NONE
			'データ無し
			apintError = SQL_DATA_NONE
			Exit Function
	End Select
	
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "ger160.xml"
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	'直接設定
	'xobjSvf.AddItemAssign "対象年月"     , apintYear & "年" & apintMonth & "月度"
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(True, apstrSysDate)
	End If
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

%>
	<script Language="JavaScript">
	<!--
		parent.fraCommand.asEnablePreviewButton();
	//-->
	</script>
<%
	
	'帳票表示HTMLの生成
	If bRunSuccess Then
		Call SendActiveXHTML_PDF(false,"parent.fraCommand.afPreview();")
	Else
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()
	
	afReportHTML = True
End Function
%>

<%
Function afOpenRpt()
'************************************************************************
'*  関数名　　: Function afOpenRpt() 
'*  版数　　　: 001
'*  機能概要　: 帳票出力を実施
'*  引数　　　: 無し
'*  戻り値　　: True:正常, False:異常
'*  備考　　　:
'*  更新履歴　: 2007/12/10 Rev7.12.10 新規作成 by 安倍
'************************************************************************
dim agstrSQL

	afOpenRpt = False
	
	'■検索結果ﾌﾟﾚﾋﾞｭｰ■
	
	'ｱｸﾃｨﾌﾞﾚﾎﾟｰﾄ作成
	'★★★★ここから★★★★★
	'-----ﾜｰｸ抽出SQL
	agstrSQL = "SELECT * "
	agstrSQL = agstrSQL & " FROM SVE_ｼﾌﾄ表15日"
	agstrSQL = agstrSQL & " WHERE SESSIONID = '" & agstrSessionID & "'"
	agstrSQL = agstrSQL & " AND 作成日時 = '" & agstrSystemdate & "'"
	agstrSQL = agstrSQL & " ORDER BY 企業CD,店舗CD,部署CD,表示ﾌﾗｸﾞ,社員CD"

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(2)
'☆☆☆　Satus表示　☆☆☆☆

	Set rptServer = server.CreateObject (AR2_COMMON & ".RptServer")

	'デバッグ用のログを出力します。
	rptServer.Debugging = false
	rptServer.RPXName = ("ger160.rpx")
	rptServer.SQL = agstrSQL
	rptServer.CommandTime = RPT_TIMEOUT
	rptServer.ConnectString = DB_CONNECTSTRING_ARPT
	rptServer.RptPath = RPT_OUTPUT_PATH
	rptServer.RpxPath = RPX_PATH
	'ﾊﾟﾗﾒｰﾀ指定(ﾍﾟｰｼﾞ・日付・時間・指定日・日付指定・出力区分)
	rptServer.PagePtn = Request("hidPage")
	rptServer.DatePtn = Request("hidDate")
	rptServer.TimePtn = Request("hidTime")
	'WebサーバーにRDFファイルを保存し、ファイル名を取得します。
	fName = rptServer.SaveToRDFFile()

	%>
	<script Language="JavaScript">
	<!--
		parent.fraCommand.asEnablePreviewButton();
	//-->
	</script>
	<%
	
	' 操作監視履歴に処理終了を記録
	If PG_KANSHI = "ON" Then
		Call cfSrchWriteEndLog(false, agstrSystemDate)
	End If

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

	If  fName <> ""  Then ' 成功
		'ActiveX Controlのコードを作成します。
		Call SendActiveXHTML(false,"parent.fraCommand.afPreview();")
	Else '<!-- rptServer.RunReport() 失敗 -->
		Call SendRunReportError()
	End If
			
	Set rptServer = Nothing

	Call CloseAndCleanup()
	
	afOpenRpt = True
	
End Function
%>

<%
Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: apintError :エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/10 Rev7.12.10 新規作成 by 安倍
'************************************************************************
	Dim apstrMsg  'エラーメッセージ
	
	select case apintError
	case 1
		apstrMsg = "該当する社員が存在しませんでした"
	case 2,3
		apstrMsg = "勤怠基本マスタが登録されていません"
	case 4
		apstrMsg = "従業員コード『" & aglngSyainCd & "』は『" & agstrErrMD & "』に他店舗へのシフトが設定されています"
	case 5
		apstrMsg = "従業員コード『" & aglngSyainCd & "』は『" & agstrErrMD & "』に他部署へのシフトが設定されています"
	case 6
		apstrMsg = "従業員コード『" & aglngSyainCd & "』は『" & agstrErrMD & "』に複数の時間帯に対してシフトが設定されています"
	case SQL_DATA_NONE
		apstrMsg = "検索データはありませんでした"
	case SQL_NG,WORK_SET_ERR
		apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	case SQL_DATA_DEL
		apstrMsg = "ユーザによりデータが削除されています<br>検索をやり直してください"
	case else
		apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆
	
	'HTML作成
%>
<body onload="frmCommand.submit();afSendSyainNm();">
	<table width=100% height=100%>
		<form action="command.asp" method="post" name="frmCommand" target="fraCommand"></form>
		<tr><td align=center valign=center>
			<strong><font color="red"><%=apstrMsg%></font></strong>
		</td></tr>
	</table>
</body>

<script Language="JavaScript">
<!--
	ajButtonOn();
	function afSendSyainNm()
	{
		parent.list.idSyainNm.innerText = " " + "<%=agstrSyainNm%>";
	}
//-->
</script>
</html>
	
<%
	' 操作監視履歴に処理終了を記録
	If CStr(apintError) <> "0" And PG_KANSHI = "ON" Then
		Call cfSrchWriteEndLog(false, agstrSystemDate)
	End If
end sub
%>

