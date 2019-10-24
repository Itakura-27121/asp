<%@ Language=VBScript %>
<% option explicit%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<%

Response.Buffer = TRUE 

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
%>

<%
'************************************************************************
'*  ファイル名　  : crw.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 会計レポートのプレビュー画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2001/08/02 Ver 001 版数を001とする  by 田中
'*  更新履歴　　　: 2005/02/14 Ver 002 任意支払項目計算対応・AR2化  by toho大森
'*  更新履歴　　　: 2005/02/23 Ver 003 FC対応版統合  by toho大森
'*  更新履歴      : 2006/11/20 Rev 6.11.21 クレジット明細を下部（チケット売上）に表示できる機能追加 by 安倍
'*  更新履歴      : 2008/01/10 Rev 8.1.10 SQLServer2005での動作時の不具合に対応 by 安倍
'*  更新履歴      : 2008/08/25 Rev 8.8.25 FROM-TOの範囲を1日間にした場合の不具合修正 by M.Iiduka
'*  更新履歴      : 2008/11/05 Rev 8.11.05 支払区分取得部修正 by Yamamura
'*  更新履歴      : 2009/09/25 Rev 9.9.25  10件以上のﾁｹｯﾄ表示に対応、閉店店舗対応 by 鈴木
'*  更新履歴　    : 2010/02/08 Rev 10.2.08  ｻﾞｰ、SVR対応、帳票SVF化対応 by 大庭
'*  更新履歴　　　: 2011/02/08 Rev 11.2,8  総売上表示対応 by 神田
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">
<script language="javascript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

function ajPrevOn(){
	parent.fraCommand.imgPreview.disabled=false;
	parent.fraCommand.imgPreview.src="../images/preview.gif";
}

-->
</script>
</head>

<%
	
'◆ 変数宣言 ◆
Dim apstrNow					'ﾌﾟﾚﾋﾞｭｰ押下時間
Dim apFcOwnerKigyoCd			'ﾛｸﾞｲﾝ企業CD(FCｵｰﾅｰ企業)
Dim apFcOwnerKigyoNm			'ﾛｸﾞｲﾝ企業名(FCｵｰﾅｰ企業)
Dim apstrSelKigyoCd				'選択企業コード
Dim aplngSelKigyoCd				'検索対象企業CD
Dim apstrSelKigyoNm				'選択企業名所
Dim apintHasuuKbn				'端数値引区分(0:オフ,1:オン)

Dim aglngKigyoCd				'引継企業CD
Dim agintJyoken					'引継検索条件【1:年度 2:月度 3:日】
	
Dim apstrTenpoData				'選択店舗データ
Dim agstrMeisaiTenpo			'選択店舗CD
Dim agstrMeisaiData				'選択店舗CD(カンマ区切り)
Dim agintTenpoCnt				'選択店舗件数

Dim apintGokeiFlg				'総合計フラグ
Dim agintRuikeiFlg				'累計表示フラグ

Dim agintUrikbnFlg				'売上区分マスタの支払項目判定フラグ(0:データなし,1:企業1本,2:店舗設定あり)

Dim agintYearF					'対象年FROM
Dim agintMonthF					'対象月FROM
Dim agintDateF					'対象日FROM
Dim agintYearT					'対象年TO
Dim agintMonthT					'対象月TO
Dim agintDateT					'対象日TO

Dim agstrDateF					'明細対象期間FROM
Dim agstrDateT					'明細対象期間TO
Dim agstrRuikeiDateF			'累計対象期間FROM
Dim agstrRuikeiDateT			'累計対象期間TO
Dim apstrDateF_F				'明細対象期間FROM(日付)
Dim apstrDateF_T				'明細対象期間FROM_To(日付)
Dim apstrDateT_F				'明細対象期間TO_From(日付)
Dim apstrDateT_T				'明細対象期間TO(日付)

Dim agstrHeader					'対象期間ヘッダ
Dim agstrKessanM				'決算月
Dim agstrKessanD				'決算日
Dim agintNendoFlg				'年度ﾌﾗｸﾞ
Dim agintGetudoFlg				'月度ﾌﾗｸﾞ
Dim agstrTaishoF
Dim agstrTaishoT

Dim aglngMeisaiHyouji			' 明細表示(1: チケット優先 2:クレジット優先)
Dim apintUriageKbn				' 表示金額(0: 純売上 1: 総売上)

Dim agstrSql					'SQL文
Dim agstrSql2					'SQL文

'*********************************** add-start Rev 9.9.25 By 鈴木 閉店店舗対応
Dim apblnFlgTenpoNoSel			'店舗選択無しフラグ
'*********************************** add-end   Rev 9.9.25 By 鈴木
	
	'メイン
	call asMain

'☆☆☆　Satus表示　☆☆☆☆
	call csClsPGSTATUS()	'異常終了時対応
'☆☆☆　Satus表示　☆☆☆☆

Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/08/02 Ver 001 版数を001とする  by 田中
'*  更新履歴　: 2010/02/08 Rev 10.2.08  ｻﾞｰ、SVR対応、帳票SVF化対応 by 大庭
'************************************************************************
	Dim apintRecCont		'ｶｳﾝﾄ
	Dim xSql				'SQL
	Dim xResult				'検索結果
	Dim xCnt				'検索結果件数
	Dim xTaisyoKigyo()		'対象企業(FCｻﾞｰ)
	Dim xIdx				'ｲﾝﾃﾞｯｸｽ
	Dim xStatus				'ｽﾃｰﾀｽ表示回数(ｶｳﾝﾄﾀﾞｳﾝ)
	Dim xDataFlg			'ﾃﾞｰﾀ有無ﾌﾗｸﾞ

On Error Resume Next
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub

'☆☆☆　Satus表示　☆☆☆☆
	apcntStatus=20
	Call csSetPGSTATUS_H()
'☆☆☆　Satus表示　☆☆☆☆

	'DB接続
	If Not(cfConnectDatabase) Then
		Call csOutputLogTxt(Err.Number, "asMain: " & Err.Description, "Error", Session("PROCID"))
		Call asErrorHTML(99)
		Exit Sub
	End If
	apstrNow=Format(now(),"yyyy/mm/dd") & " " & Format(now(),"hh:nn:ss")

	'操作監視履歴(検索開始)
	If PG_KANSHI = "ON" Then
		Call cfSrchWriteLog(False, apstrNow)
	End If


	'◆ 引継データセット ◆
	If Request("selKigyoList") = "" Then
		'通常版
		apstrSelKigyoCd  = Session("Wk_ComCd")
		apFcOwnerKigyoCd = ""
		apFcOwnerKigyoNm = ""
	Else
		'ジー機能
		apstrSelKigyoCd	 = Request("selKigyoList")	
		apFcOwnerKigyoCd = Session("Wk_ComCd")			'FCジー企業CD
		apFcOwnerKigyoNm = Session("WK_ComName")		'FCジー企業名
	End If
	apstrTenpoData = Request("selTenpoList")						'引継選択店舗CD
	agintJyoken    = cint(Request("rdoJyoken"))						'引継検索条件【1:年度 2:月度 3:日】
	agintYearF     = Request("TaisyoFrom_Year")						'FROM年
	agintMonthF    = Right("00" & Request("TaisyoFrom_Month"),2)	'FROM月
	agintDateF     = Right("00" & Request("TaisyoFrom_Day"),2)		'FROM日
	agintYearT     = Request("TaisyoTo_Year")						'TO年
	agintMonthT    = Right("00" & Request("TaisyoTo_Month"),2)		'TO月
	agintDateT     = Right("00" & Request("TaisyoTo_Day"),2)		'TO日
	' 明細表示
	aglngMeisaiHyouji = 1
	If Request("rdoMeisaiHyouji") <> "" Then
		aglngMeisaiHyouji = Request("rdoMeisaiHyouji")
	End If
	
	'表示金額
	apintUriageKbn = 0
	If Request("rdoUriageKbn") <> "" Then
		apintUriageKbn = Cint(Request("rdoUriageKbn"))
	End If

	'変数初期化
	xDataFlg = false	
	apstrDateF_F = ""
	apstrDateT_T = ""
	apintGokeiFlg = 1

	'◆ メイン処理 ◆

	'表示対象企業取得(企業単位)
	xSql = " SELECT M_企業.企業CD,決算日,決算月,月度ﾌﾗｸﾞ,年度ﾌﾗｸﾞ,企業略称,IsNull(端数値引区分,0)"
	xSql = xSql & " FROM M_企業"
    xSql = xSql & " LEFT JOIN M_売上基本"
    xSql = xSql & " ON M_企業.企業CD=M_売上基本.企業CD"

	select case Right(Trim(CStr(SESSION("PROCID"))), 1)
	case "0" 
		xSql = xSql & " WHERE M_企業.企業CD=" & Session("Wk_ComCd")
	case "1"
		'ジー機能の場合
		xSql = xSql & " INNER JOIN (SELECT 企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd
		If left(apstrTenpoData,8) <> "NOSELECT" Then
			'店舗選択で選択無し以外選択の場合
			xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)) IN (" & apstrTenpoData & ")"
		End If
		If apstrSelKigyoCd <> "0" Then
			'選択企業あり
			xSql = xSql & " AND M_店舗.企業CD=" & apstrSelKigyoCd
		End If
		xSql = xSql & " GROUP BY 企業CD) M_店舗 "
		xSql = xSql & "   ON M_企業.企業CD=M_店舗.企業CD"
	case "2"
		'ジー機能の場合
		xSql = xSql & " INNER JOIN (SELECT 企業CD FROM M_店舗 WHERE (企業CD=" & apFcOwnerKigyoCd & " or FCｻﾞｰ企業CD=" & apFcOwnerKigyoCd & ")"
		If left(apstrTenpoData,8) <> "NOSELECT" Then
			'店舗選択で選択無し以外選択の場合
			xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)) IN (" & apstrTenpoData & ")"
		End If
		If apstrSelKigyoCd <> "0" Then
			'選択企業あり
			xSql = xSql & " AND M_店舗.企業CD=" & apstrSelKigyoCd
		End If
		xSql = xSql & " GROUP BY 企業CD) M_店舗 "
		xSql = xSql & "   ON M_企業.企業CD=M_店舗.企業CD"
	case "3"
		xSql = xSql & " INNER JOIN (SELECT 企業CD FROM M_SVR担当店舗 WHERE (ﾛｸﾞｲﾝ企業CD=" & Session("Wk_ComCd") & " and ﾛｸﾞｲﾝﾕｰｻﾞID='" & SESSION("LOGONID") & "')"
		If left(apstrTenpoData,8) <> "NOSELECT" Then
			'店舗選択で選択無し以外選択の場合
			xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)) IN ("
			dim xTemp
			xTemp=split(apstrTenpoData,",")
			for xIdx =0 to ubound(xTemp)
				if xIdx <> ubound(xTemp) then
					xSql = xSql & "'" & trim(xTemp(xIdx)) & "',"
				else
					xSql = xSql & "'" & trim(xTemp(xIdx)) & "')"
				end if
			next
		End If
		xSql = xSql & " GROUP BY 企業CD) M_店舗 "
		xSql = xSql & "   ON M_企業.企業CD=M_店舗.企業CD"		
	end select

	

'    If apFcOwnerKigyoCd <> "" Then
'		'ジー機能の場合
'		xSql = xSql & " INNER JOIN (SELECT 企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd
'		If left(apstrTenpoData,8) <> "NOSELECT" Then
'			'店舗選択で選択無し以外選択の場合
'			xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)) IN (" & apstrTenpoData & ")"
'		End If
'		If apstrSelKigyoCd <> "0" Then
'			'選択企業あり
'			xSql = xSql & " AND M_店舗.企業CD=" & apstrSelKigyoCd
'		End If
'		xSql = xSql & " GROUP BY 企業CD) M_店舗 "
'		xSql = xSql & "   ON M_企業.企業CD=M_店舗.企業CD"
'	End If
'	If apstrSelKigyoCd <> "0" Then
'		'選択企業あり
'		xSql = xSql & " WHERE M_企業.企業CD=" & apstrSelKigyoCd
'	End If

	xSql = xSql & " ORDER BY M_企業.企業CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xCnt, xTaisyoKigyo, False)
		Case SQL_DATA_NONE,SQL_DATA_DEL
			'データ無し処理
			Call asErrorHTML(0)
			Exit Sub
		Case SQL_NG
			'Dbエラー時処理
			Call csOutputLogTxt(Err.Number, "asMain: " & Err.Description & ": " & xSql, "Error", Session("PROCID"))
			Call asErrorHTML(99)
			Exit Sub
	End Select	
	
	'取得した企業分繰り返す
	For xIdx = 0 To (xCnt - 1)
		'企業データを変数にセット
		agstrKessanD    = CInt(xTaisyoKigyo(1,xIdx))	'決算日
		agstrKessanM    = CInt(xTaisyoKigyo(2,xIdx))	'決算月
		agintGetudoFlg  = CInt(xTaisyoKigyo(3,xIdx))	'月度ﾌﾗｸﾞ
		agintNendoFlg   = CInt(xTaisyoKigyo(4,xIdx))	'年度ﾌﾗｸﾞ
		aplngSelKigyoCd = xTaisyoKigyo(0,xIdx)			'企業CD
		apstrSelKigyoNm = xTaisyoKigyo(5,xIdx)			'企業名称
		apintHasuuKbn   = CInt(xTaisyoKigyo(6,xIdx))	'端数値引区分(0:オフ,1:オン)
		
		'選択店舗データを取得 & 存在チェック
		If afGetMeisai() = False Then
			Call asErrorHTML(99)
			Call cfCloseDatabase
			Exit Sub
		End If
		
		'対象日付・累積日付を取得
		Call afGetHiduke()

'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

		'SQL文作成：ワークデータ作成
		Call asMakeSQL(apstrNow)	
		
		'SQL実行
		xCnt = 0
		objConn.commandtimeout = 120
	    Server.ScriptTimeout = 120
		objConn.EXECUTE agstrSql,xCnt
		
		'エラーチェック
		If err<>0 Then
			Call csOutputLogTxt(Err.Number, "asMain: " & Err.Description & ": " & agstrSql, "Error", Session("PROCID"))
			Call asErrorHTML(99)
			Call cfCloseDatabase
			Exit Sub
		End If

		If xCnt > 0 Then
			'ﾃﾞｰﾀ有り
			xDataFlg = True
		End If

'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

		If xCnt>0 Then
			'ワークデータ更新：支払項目1・2算出
			If not(afUpdWK(apstrNow)) Then
				Call asErrorHTML(99)
				Call cfCloseDatabase
				Exit Sub
			End If
		End If

	Next
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	'データ存在チェック
	If Not(xDataFlg) Then
		Call asErrorHTML(0)
		Call cfCloseDatabase
		Exit Sub
	End If
		
	'SQL文実行：総合計データ作成(総合計表示フラグONで且つ店舗未選択時)
	If CStr(apintGokeiFlg)="1" And left(apstrTenpoData,8)="NOSELECT" Then
		If Not(afTotalSQL(apstrNow)) Then
			Call asErrorHTML(99)
			Call cfCloseDatabase
			Exit Sub
		End If
	End If

'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆	

	'チケット売上反映
	If Not(afUpdTikectCredit(apstrNow)) Then
		Call asErrorHTML(99)
		Call cfCloseDatabase
		Exit Sub
	End If

'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆	
	
	'帳票出力用項目の更新
	If Not(afUpdWK5()) Then
		Call asErrorHTML(99)
		Call cfCloseDatabase
		Exit Sub
	End If
	
'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	'◆ レポート表示 ◆
	If afReportHTML() = False Then
		Exit Sub
	End If

	'DB切断
	Call cfCloseDatabase

End Sub
%>

<%
sub afGetHiduke()
'************************************************************************
'*  関数名　　: function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 対象日付・累積日付を取得
'*  引数　　　: 無し
'*  戻り値　　: true : 成功  false : 失敗
'*  備考　　　:
'*  更新履歴　: 2001/08/02 Ver 001 版数を001とする  by 田中
'************************************************************************
	
Dim xKessanM				'決算月

Dim apstrChkFrom				'月度（年度）チェック用日付FROM
Dim apstrChkTo					'月度（年度）チェック用日付TO

Dim xDateF_F				'明細対象期間FROM(日付)
Dim xDateF_T				'明細対象期間FROM_To(日付)
Dim xDateT_F				'明細対象期間TO_From(日付)
Dim xDateT_T				'明細対象期間TO(日付)

Dim apintF
Dim apintT
	
	'◇ 対象期間を設定する ◇
	select case agintJyoken
	'----- 年度指定 -----
	case 1
		'①明細対象期間FROM
		agstrDateF = agintYearF
		call csChangeNendo(agstrDateF,cint(agstrKessanM),cint(agstrKessanD), _
							cint(agintNendoFlg),cint(agintGetudoFlg),xDateF_F,xDateF_T)
		'②明細対象期間TO
		agstrDateT = agintYearT
		call csChangeNendo(agstrDateT,cint(agstrKessanM),cint(agstrKessanD), _
							cint(agintNendoFlg),cint(agintGetudoFlg),xDateT_F,xDateT_T)
		'対象期間ヘッダ
'' chg-sta 2006/11/30
		If Left(agstrDateF, 4) <> Left(agstrDateT, 4) Then
			agstrHeader = Left(agstrDateF,4) & "年度" & " ～ " & Left(agstrDateT,4) & "年度　　"
		Else
			agstrHeader = Left(agstrDateF, 4) & "年度　　"
		End If
		agstrHeader = agstrHeader & Left(xDateF_F,4) & "年" & Mid(xDateF_F,6,2) & "月"
		agstrHeader = agstrHeader & Right(xDateF_F,2) & "日" & " ～ "
		agstrHeader = agstrHeader & Left(xDateT_T,4) & "年" & Mid(xDateT_T,6,2) & "月"
		agstrHeader = agstrHeader & Right(xDateT_T,2) & "日"
''		agstrHeader = Left(agstrDateF,4) & "年度" & " ～ " & Left(agstrDateT,4) & "年度　　" & _
''					  Left(xDateF_F,4) & "年" & Mid(xDateF_F,6,2) & "月" & _
''								Right(xDateF_F,2) & "日" & _
''					  " ～ " & _
''					  Left(xDateT_T,4) & "年" & Mid(xDateT_T,6,2) & "月" & _
''								Right(xDateT_T,2) & "日"
'' chg-end 2006/11/30
		'累計表示無し
		agintRuikeiFlg = 0

	'----- 月度指定 ------
	case 2
		'①明細対象期間FROM
		agstrDateF = agintYearF & "/" & agintMonthF
		call csGetGetudoDate(agstrDateF,cint(agstrKessanD),cint(agintGetudoFlg), _
								xDateF_F,xDateF_T)
		'②明細対象期間TO
		agstrDateT = agintYearT & "/" & agintMonthT
		call csGetGetudoDate(agstrDateT,cint(agstrKessanD),cint(agintGetudoFlg), _
								xDateT_F,xDateT_T)

		xKessanM = cint(agstrKessanM) + 1
		if (xKessanM = 13) then
			xKessanM  = "01"
		else
			xKessanM = right("00" & xKessanM,2)
		end if
		
		'年度チェック
		if (cfGetNendo(agstrDateF,cint(agstrKessanM),cint(agintNendoFlg)) = _
				cfGetNendo(agstrDateT,cint(agstrKessanM),cint(agintNendoFlg))) then
			'＜累計表示あり＞
			agintRuikeiFlg = 1
		else
			'＜累計表示無し＞
			agintRuikeiFlg = 0
		end if

		'③累計対象日FROM
'		if (xKessanM <= agintMonthF) or (xKessanM = "12") then
		if (xKessanM <= agintMonthF) then
			agstrRuikeiDateF = agintYearF & "/" & xKessanM
		else
			agstrRuikeiDateF = agintYearF - 1 & "/" & xKessanM
		end if

		'④累計対象日TO
		agstrRuikeiDateT = agintYearT & "/" & agintMonthT

		'年をまたぐとき	2001/11/01		  
'		if agstrKessanD <> "99" and mid(apstrDateF_F,6,2) = "12" then	
'			'開始年のとき
'			if agintNendoFlg = "0" then
'				apintF = 0
'				apintT = 1
'			else
'			'終了年のとき
'				apintF = -1
'				apintT = 0
'			end if	
'		else
'			'またがないときは何も足さない
'			apintF = 0
'			apintT = 0
'		end if				

		'対象期間ヘッダ
'' chg-sta 2006/11/30
		If Left(agstrDateF, 7) <> Left(agstrDateT, 7) Then
			agstrHeader = Left(agstrDateF,4) & "年" & Mid(agstrDateF,6,2) & "月度" & " ～ " 
			agstrHeader = agstrHeader & Left(agstrDateT,4) & "年" & Mid(agstrDateT,6,2) & "月度"
		Else
			agstrHeader = Left(agstrDateF,4) & "年" & Mid(agstrDateF,6,2) & "月度"
		End If
		agstrHeader = agstrHeader & "　　" & Left(xDateF_F,4) & "年" & Mid(xDateF_F,6,2) & "月"
		agstrHeader = agstrHeader & Right(xDateF_F,2) & "日" & " ～ "
		agstrHeader = agstrHeader & Left(xDateT_T,4) & "年" & Mid(xDateT_T,6,2) & "月"
		agstrHeader = agstrHeader & Right(xDateT_T,2) & "日"
''		agstrHeader = Left(agstrDateF,4) & "年" & Mid(agstrDateF,6,2) & "月度" & " ～ " 
''		agstrHeader = agstrHeader & Left(agstrDateT,4) & "年" & _
''									Mid(agstrDateT,6,2) & "月度"
''		agstrHeader = agstrHeader & "　　" & _
''					  Left(xDateF_F,4) & "年" & Mid(xDateF_F,6,2) & "月" & _
''					  Right(xDateF_F,2) & "日" & _
''					  " ～ " & _
''					  Left(xDateT_T,4) & "年" & Mid(xDateT_T,6,2) & "月" & _
''					  Right(xDateT_T,2) & "日"
'' chg-end 2006/11/30

	'----- 日指定 -----
	case 3
		'①明細対象期間FROM
		agstrDateF = agintYearF & "/" & agintMonthF & "/" & agintDateF
		'②明細対象期間TO
		agstrDateT = agintYearT & "/" & agintMonthT & "/" & agintDateT

		apstrChkFrom = cfChangeNengetudo(agstrDateF,cint(agstrKessanM), _
							cint(agstrKessanD),cint(agintNendoFlg),cint(agintGetudoFlg))
		apstrChkTo = cfChangeNengetudo(agstrDateT,cint(agstrKessanM), _
							cint(agstrKessanD),cint(agintNendoFlg),cint(agintGetudoFlg))
		
		if (apstrChkFrom = apstrChkTo) then
			'＜累計表示あり＞
			agintRuikeiFlg = 1
		else
			'＜累計表示なし＞
			agintRuikeiFlg = 0
		end if

		'③累計対象日FROM
		if (agstrKessanD = 99) then
			agstrRuikeiDateF = left(agstrDateF,8) & "01"
		else
			if (right(agstrDateF,2) > right("00" & agstrKessanD,2)) then
				agstrRuikeiDateF = left(agstrDateF,8) & right("00" & agstrKessanD,2)
				agstrRuikeiDateF = left(agstrDateF,8) & right("00" & datepart("d",dateadd("d",1,agstrRuikeiDateF)),2)
			else
				agstrRuikeiDateF = left(agstrDateF,8) & right("00" & agstrKessanD,2)
				agstrRuikeiDateF = left(agstrDateF,8) & right("00" & datepart("d",dateadd("d",1,agstrRuikeiDateF)),2)
				agstrRuikeiDateF = datepart("yyyy",dateadd("m",-1,agstrRuikeiDateF)) & "/" & right("00" & datepart("m",dateadd("m",-1,agstrRuikeiDateF)),2) & "/" & right(agstrRuikeiDateF,2)
			end if
		end if
		
		'④累計対象日TO
		agstrRuikeiDateT = agintYearT & "/" & agintMonthT & "/" & agintDateT

		'対象期間ヘッダ
		'FROM～TOが同じ日は、天候も表示する
		if agstrDateF = agstrDateT then
			agstrHeader = Left(agstrDateF,4) & "年" & _
						  Mid(agstrDateF,6,2) & "月" & _
						  Right(agstrDateF,2) & "日" & _
						  " " & _
						  afGetWeekDay(agstrDateF)
		else
			agstrHeader = Left(agstrDateF,4) & "年" & _
						  Mid(agstrDateF,6,2) & "月" & _
						  Right(agstrDateF,2) & "日" & _
						  " ～ " & _
						  Left(agstrDateT,4) & "年" & _
						  Mid(agstrDateT,6,2) & "月" & _
						  Right(agstrDateT,2) & "日"
		end if
	end select
	
	if xDateF_F <> apstrDateF_F and apstrDateF_F <> "" then
		apintGokeiFlg=0
	end if
	if xDateT_T <> apstrDateT_T and apstrDateT_T <> "" then
		apintGokeiFlg=0
	end if

	apstrDateF_F = xDateF_F
	apstrDateF_T = xDateF_T
	apstrDateT_F = xDateT_F
	apstrDateT_T = xDateT_T

end sub
%>

<%
function afGetHasuKbn()
'************************************************************************
'*  関数名　　: function afGetHasuKbn() 
'*  版数　　　: 001
'*  機能概要　: 端数値引区分取得
'*  引数　　　: 無し
'*  戻り値　　: True : 成功  False : 失敗
'*  備考　　　: ◆未使用◆
'*  更新履歴　: 2001/11/20 Ver 001 版数を001とする  by 大谷
'************************************************************************

	afGetHasuKbn = false
	
	'M_売上基本より端数値引区分を取得
	'SQL文	
	agstrSql = "Select 端数値引区分 From M_売上基本 Where 企業CD=" & aplngSelKigyoCd & ""
	
	'検索データの取得
	select case cfGetSearchData(agstrSql,apintHasuuKbn,true)
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(1)
		exit function
	case SQL_NG
	'Dbエラー時処理
		Call csOutputLogTxt(Err.Number, "afGetHasuKbn: " & Err.Description & ": " & agstrSql, "Error", Session("PROCID"))
		call asErrorHTML(99)
		exit function
	end select	
	
	afGetHasuKbn = true
	
end function
%>

<%
function afGetMeisai()
'************************************************************************
'*  関数名　　: function afGetMeisai() 
'*  版数　　　: 001
'*  機能概要　: 選択店舗データを取得 & 存在チェック
'*  引数　　　: 無し
'*  戻り値　　: true : 成功  false : 失敗
'*  備考　　　: 
'*  更新履歴　: 2001/08/02 Ver 001 版数を001とする  by 田中
'*          　: 2009/09/25 Ver 002 閉店店舗対応 by 鈴木
'************************************************************************
	
Dim apstrTemp			'検索結果格納変数
Dim apintTenpoData		'選択店舗データ
Dim agstrTenpoData		'選択店舗データ(配列)
	
Dim apstrNM				'日別 OR 月別
Dim apstrFileNM			'存在チェック用ファイル名
Dim apstrSql			'存在チェック用SQL
Dim apstrFieldNM		'存在チェック用フィールド名
Dim aplngTenpoCd		'存在チェック用店舗CD
	
Dim apintIndex			'ループカウンタ
Dim apintCnt			'ループカウンタ
Dim apintIdx			'ループカウンタ
Dim apintKaisi			'開始文字位置
Dim apintStart			'開始文字位置
Dim apintFlg			'データなしフラグ
	
	'◆ 戻り値セット ◆
	afGetMeisai = false
	
	'◆ 選択店舗データを取得 ◆
	apintTenpoData	= Replace(Request("selTenpoList")," ","")
	agstrTenpoData  = Split(cstr(apintTenpoData),",",-1,1)
	
'*********************************** add-start Ver 002 By 鈴木 閉店店舗対応
	apblnFlgTenpoNoSel = agstrTenpoData(0) = "NOSELECT"
'*********************************** add-end   Ver 002 By 鈴木
	
	'「選択なし」が選択された場合
	if agstrTenpoData(0) = "NOSELECT" then
		agstrMeisaiTenpo = Request("hidTenpoData")
		agintTenpoCnt = clng(Request("hidTenpoTotalData"))
		
		apintKaisi = 1
		for apintIndex = 1 to agintTenpoCnt
			if (agstrMeisaiData = "") then
'				agstrMeisaiData = Mid(Request("hidTenpoData"),apintKaisi,4)
				agstrMeisaiData = Mid(Request("hidTenpoData"),apintKaisi,12)
			else
'				agstrMeisaiData = agstrMeisaiData & ", " & Mid(Request("hidTenpoData"),apintKaisi,4)
				agstrMeisaiData = agstrMeisaiData & ", " & Mid(Request("hidTenpoData"),apintKaisi,12)
			end if
'			apintKaisi = apintKaisi + 4
			apintKaisi = apintKaisi + 12
		next
		
'		apintGokeiFlg = 1
		
	'それ以外の場合	
	else
		agstrMeisaiTenpo = ""
		for apintIndex = 0 to ubound(agstrTenpoData)
'			agstrMeisaiTenpo = agstrMeisaiTenpo & Right("0000" & agstrTenpoData(apintIndex),4)
			agstrMeisaiTenpo = agstrMeisaiTenpo & agstrTenpoData(apintIndex)
		next
			
		agintTenpoCnt = clng(ubound(agstrTenpoData)) + 1
		agstrMeisaiData = Request("selTenpoList")
		
'		apintGokeiFlg = 0
	end if
	
	'◆ 戻り値セット ◆
	afGetMeisai = true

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
'*  更新履歴　: 2010/02/08 Ver 10.2.8　SVF化対応 by 大庭
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xobjSvf		'帳票エンジン
	Dim xIdx

On Error Resume Next
	
	afReportHTML = False

	'帳票データ抽出用SQL
	xSql = ""
	xSql = xSql & "SELECT SVA_売上日報.*"
	xSql = xSql & "     , Right('00000000' + convert(varchar,SVA_売上日報.企業CD), 9) + Right('00000' + convert(varchar,SVA_売上日報.店舗CD), 5) As 改ページキー"
	For xIdx = 1 To 5
		xSql = xSql & "     , SVA_売上日報_ﾁｹｯﾄ.ﾁｹｯﾄCD"   & xIdx & " As 表示ﾁｹｯﾄCD"   & xIdx
		xSql = xSql & "     , SVA_売上日報_ﾁｹｯﾄ.ﾁｹｯﾄ名称" & xIdx & " As 表示ﾁｹｯﾄ名称" & xIdx
		xSql = xSql & "     , SVA_売上日報_ﾁｹｯﾄ.件数"     & xIdx & " As 表示件数"     & xIdx
		xSql = xSql & "     , SVA_売上日報_ﾁｹｯﾄ.金額"     & xIdx & " As 表示金額"     & xIdx
		xSql = xSql & "     , SVA_売上日報_ﾁｹｯﾄ.売上区分" & xIdx & " As 表示売上区分" & xIdx
	Next
	xSql = xSql & "     , case when SVA_売上日報_ﾁｹｯﾄ.連番<=2 then 0 else 1 end as ﾁｹｯﾄﾍｯﾀﾞｷｰ"
	xSql = xSql & "  FROM SVA_売上日報"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       SVA_売上日報_ﾁｹｯﾄ"
	xSql = xSql & "    ON SVA_売上日報.SESSIONID = SVA_売上日報_ﾁｹｯﾄ.SESSIONID"
	xSql = xSql & "   AND SVA_売上日報.作成日時  = SVA_売上日報_ﾁｹｯﾄ.作成日時"
	xSql = xSql & "   AND SVA_売上日報.企業CD    = SVA_売上日報_ﾁｹｯﾄ.企業CD"
	xSql = xSql & "   AND SVA_売上日報.店舗CD    = SVA_売上日報_ﾁｹｯﾄ.店舗CD"
	xSql = xSql & " WHERE SVA_売上日報.SESSIONID = '" & SESSION.SessionID & "'"
	xSql = xSql & "   AND SVA_売上日報.作成日時  = '" & apstrNow & "'"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       case when SVA_売上日報.企業CD=" & session("WK_COMCD") & " then 0 else 1 end"
	xSql = xSql & "     , SVA_売上日報.企業CD"
	xSql = xSql & "     , SVA_売上日報.店舗CD"
	xSql = xSql & "     , SVA_売上日報_ﾁｹｯﾄ.連番"
		
	
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, false)
		Case SQL_NG
			'SQLエラー
			asDisplayMsg(99)
			Exit Function
		Case SQL_DATA_NONE
			'データ無し
			asDisplayMsg(1)
			Exit Function
	End Select
	
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "gar010.xml"
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	Select Case agintJyoken
		Case 1
			xobjSvf.AddItemAssign "条件項目名", "年 計"
		Case 2
			xobjSvf.AddItemAssign "条件項目名", "月 計"
		Case 3			
			xobjSvf.AddItemAssign "条件項目名", "日 計"
	End Select
	xobjSvf.AddItemAssign "売上実績", Cstr(apintUriageKbn)
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing


	'操作監視履歴(検索終了)
	if PG_KANSHI="ON" then
		call cfSrchWriteEndLog(false,apstrNow)
	end if
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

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
	Call CloseAndCleanup()
	
	afReportHTML = True

End Function
%>

<%
function afOpenRpt()
'''************************************************************************
'''*  関数名　　: function afOpenRpt() 
'''*  版数　　　: 001
'''*  機能概要　: レポート表示
'''*  引数　　　: 無し
'''*  戻り値　　: true : 成功  false : 失敗
'''*  備考　　　:
'''*  更新履歴　: 2001/08/02 Ver 001 版数を001とする  by 田中
'''*            : 2009/09/25 Ver 002 10件以上のﾁｹｯﾄ表示に対応 by 鈴木
'''************************************************************************
''	Dim xIdx
''	Dim apvalTblData()		'検索結果データ
''	Dim apvalTblCnt			'検索結果データ
''	
''On Error Resume Next
''	
''	agstrSql = ""
''	agstrSql = agstrSql & "SELECT SVA_売上日報.*"
''	agstrSql = agstrSql & "     , Right('00000000' + SVA_売上日報.企業CD, 9) + Right('00000' + SVA_売上日報.店舗CD, 5) As ｸﾞﾙｰﾋﾟﾝｸﾞCD"
''	For xIdx = 1 To 5
''		agstrSql = agstrSql & "     , IsNull(SVA_売上日報_ﾁｹｯﾄ.ﾁｹｯﾄCD"   & xIdx & ", 0) As 表示ﾁｹｯﾄCD"   & xIdx
''		agstrSql = agstrSql & "     , IsNull(SVA_売上日報_ﾁｹｯﾄ.ﾁｹｯﾄ名称" & xIdx & ", '') As 表示ﾁｹｯﾄ名称" & xIdx
''		agstrSql = agstrSql & "     , IsNull(SVA_売上日報_ﾁｹｯﾄ.件数"     & xIdx & ", 0) As 表示件数"     & xIdx
''		agstrSql = agstrSql & "     , IsNull(SVA_売上日報_ﾁｹｯﾄ.金額"     & xIdx & ", 0) As 表示金額"     & xIdx
''		agstrSql = agstrSql & "     , IsNull(SVA_売上日報_ﾁｹｯﾄ.売上区分" & xIdx & ", 0) As 表示売上区分" & xIdx
''	Next
''	agstrSql = agstrSql & "  FROM SVA_売上日報"
''	agstrSql = agstrSql & "  LEFT JOIN"
''	agstrSql = agstrSql & "       SVA_売上日報_ﾁｹｯﾄ"
''	agstrSql = agstrSql & "    ON SVA_売上日報.SESSIONID = SVA_売上日報_ﾁｹｯﾄ.SESSIONID"
''	agstrSql = agstrSql & "   AND SVA_売上日報.作成日時  = SVA_売上日報_ﾁｹｯﾄ.作成日時"
''	agstrSql = agstrSql & "   AND SVA_売上日報.企業CD    = SVA_売上日報_ﾁｹｯﾄ.企業CD"
''	agstrSql = agstrSql & "   AND SVA_売上日報.店舗CD    = SVA_売上日報_ﾁｹｯﾄ.店舗CD"
''	agstrSql = agstrSql & " WHERE SVA_売上日報.SESSIONID = '" & SESSION.SessionID & "'"
''	agstrSql = agstrSql & "   AND SVA_売上日報.作成日時  = '" & apstrNow & "'"
''	agstrSql = agstrSql & " ORDER BY"
''	agstrSql = agstrSql & "       SVA_売上日報.企業CD"
''	agstrSql = agstrSql & "     , SVA_売上日報.店舗CD"
''	agstrSql = agstrSql & "     , SVA_売上日報_ﾁｹｯﾄ.連番"
''
''	Set rptServer = server.CreateObject(AR2_COMMON & ".RptServer")
''
''	'デバッグ用のログを出力します。
''	rptServer.Debugging = false
''	rptServer.RPXName = ("gar010.rpx")
''	rptServer.SQL=agstrSql
''	rptServer.CommandTime = RPT_TIMEOUT
''	rptServer.ConnectString = DB_CONNECTSTRING_ARPT
''	rptServer.RptPath = RPT_OUTPUT_PATH
''	rptServer.RpxPath = RPX_PATH
''	'ﾊﾟﾗﾒｰﾀ指定(ﾍﾟｰｼﾞ・日付・時間・指定日・日付指定・出力区分)
''	rptServer.PagePtn = Request("hidPage")
''	rptServer.DatePtn = Request("hidDate")
''	rptServer.TimePtn = Request("hidTime")
''	'WebサーバーにRDFファイルを保存し、ファイル名を取得します。
''	fname = rptServer.SaveToRDFFile()
''
''	'操作監視履歴(検索終了)
''	if PG_KANSHI="ON" then
''		call cfSrchWriteEndLog(false,apstrNow)
''	end if
''
'''☆☆☆　Satus表示　☆☆☆☆
''	call csSetPGSTATUS_F()
''	call csClsPGSTATUS()
'''☆☆☆　Satus表示　☆☆☆☆
''
''%>
''<script language="javascript">
''<!--
''	ajPrevOn();
''//-->
''</script>
''<%				
''
''	If  fName<>""  Then ' 成功
''		call cfCloseDatabase
''		'ActiveX Controlのコードを作成します。
''		Call SendActiveXHTML2(false,"parent.fraCommand.afPreview();")
''''		Call SendActiveXHTML(false,"parent.fraCommand.afPreview();")
''	Else '<!-- rptServer.RunReport() 失敗 -->
''		Call csOutputLogTxt(Err.Number, "afOpenRpt: " & Err.Description & ": " & agstrSql, "Error", Session("PROCID"))
''		Call SendRunReportError()
''	End If
''			
''	Set rptServer = Nothing
''
''	Call CloseAndCleanup()
''
''	'★★★★ここまで★★★★★
''	
''	'◆ 戻り値セット ◆
''	afOpenRpt = true
''	
end function
%>

<%
function afUpdWK(pNow)
'************************************************************************
'*  関数名　　: function afUpdWK(pNow) 
'*  版数　　　: 001
'*  機能概要　: WKの支払部分更新
'*  引数　　　: pNow:作成日時
'*  戻り値　　: true : 成功  false : 失敗
'*  備考　　　:
'*  更新履歴　: 2003/01/17 Ver 001 版数を001とする  by 山村
'*  更新履歴　: 2005/02/15 Ver 002 売上区分ﾏｽﾀの優先順位適用と支払項目回数・金額計算追加  by toho大森
'************************************************************************
Dim xSql
Dim xIdx
Dim apDefKbn()
Dim apDefKbnCnt
Dim apTenKbn()
Dim apTenKbnCnt

Dim i
Dim xKai
Dim xKin
Dim xRKai
Dim xRKin

on error resume next

	afUpdWK = false

	agintUrikbnFlg = 0		'売上区分マスタの支払項目判定フラグ(0:データなし,1:企業1本,2:店舗設定あり)
	
	'◆売上区分マスタデータの反映◆
	'企業全体分設定があるか検索
	xSql = "SELECT 売上区分CD,支払項目名 FROM M_売上区分 "
	xSql = xSql & "WHERE 企業CD = " & aplngSelKigyoCd & " AND 店舗CD = 0 AND 売上区分 = 6 "
	xSql = xSql & "ORDER BY 優先順位,売上区分CD"

	'検索データの取得
	select case cfMkArraySearchData(xSql,apDefKbnCnt,apDefKbn,false)
	case SQL_NG
	'エラー
		Call csOutputLogTxt(Err.Number, "afUpdWK: " & Err.Description & ": " & xSql, "Error", Session("PROCID"))
		exit function
	case SQL_SUCCESS
		if cint(apDefKbnCnt)>2 then
			apDefKbnCnt = 2
		end if
	end select	

	'店舗分設定があるか検索
	xSql = "SELECT 売上区分CD,支払項目名 FROM M_売上区分 "
'	xSql = xSql & "WHERE 企業CD = " & aplngSelKigyoCd & " AND 店舗CD = 0 AND 売上区分 = 6 "
	xSql = xSql & "WHERE 企業CD = " & aplngSelKigyoCd & " AND 店舗CD <> 0 AND 売上区分 = 6 "
	xSql = xSql & "ORDER BY 優先順位,売上区分CD"

	'検索データの取得
	select case cfMkArraySearchData(xSql,apTenKbnCnt,apTenKbn,false)
	case SQL_NG			'エラー
		Call csOutputLogTxt(Err.Number, "afUpdWK: " & Err.Description & ": " & xSql, "Error", Session("PROCID"))
		exit function
	case SQL_SUCCESS	'データあり(店舗分)
		agintUrikbnFlg = 2		'売上区分マスタの支払項目判定フラグ(0:データなし,1:企業1本,2:店舗設定あり)

		for xIdx = 0 to agintTenpoCnt - 1
			xKai  = ""
			xKin  = ""
			xRKai = ""
			xRKin = ""
			'更に選択店舗データとマッチするマスタデータを検索
			xSql = "SELECT 売上区分CD,支払項目名 FROM M_売上区分 "
			xSql = xSql & "WHERE 企業CD = " & aplngSelKigyoCd & " "
'			xSql = xSql & "AND 店舗CD = " & cint(mid(agstrMeisaiTenpo,cint(xIdx)*4+1,4)) & " "
			xSql = xSql & "AND 店舗CD = " & cint(mid(agstrMeisaiTenpo,cint(xIdx)*12+9,4)) & " "
			xSql = xSql & "AND 売上区分 = 6 "
			xSql = xSql & "ORDER BY 優先順位,売上区分CD"

			'検索データの取得
			select case cfMkArraySearchData(xSql,apTenKbnCnt,apTenKbn,false)
			case SQL_NG			'エラー
				Call csOutputLogTxt(Err.Number, "afUpdWK: " & Err.Description & ": " & xSql, "Error", Session("PROCID"))
				exit function
			case SQL_SUCCESS	'データあり(特定店舗分)
				xSql = "UPDATE SVA_売上日報 SET " 
				xSql = xSql & " 支払1CD = " & apTenKbn(0,0) 
				xSql = xSql & ",支払1項目名 = '" & apTenKbn(1,0) & "'"
				xSql = xSql & ",支払1回数 = 計" & apTenKbn(0,0) & "回数"
				xSql = xSql & ",支払1金額 = 計" & apTenKbn(0,0) & "金額"
				xSql = xSql & ",R支払1回数 = R計" & apTenKbn(0,0) & "回数"
				xSql = xSql & ",R支払1金額 = R計" & apTenKbn(0,0) & "金額"

				'集計対象の支払項目を文字列連結：下部のSQLにて使用
				select case cint(apTenKbnCnt)	'支払項目のレコード数に応じてその他金額を求める
				case 1,2		'支払項目が1～2つの場合：2つまでは帳票表示可能なのでその他金額は0
					xKai  = "0"
					xKin  = "0"
					xRKai = "0"
					xRKin = "0"
				case else		'支払項目が3つ以上の場合
					for i=2 to apTenKbnCnt - 1
						xKai = xKai & "計" & apTenKbn(0,i) & "回数+"
						xKin = xKin & "計" & apTenKbn(0,i) & "金額+"
						xRKai = xRKai & "R計" & apTenKbn(0,i) & "回数+"
						xRKin = xRKin & "R計" & apTenKbn(0,i) & "金額+"
					next
					'文字列末尾の余計な符号をカット
					xKai = left(xKai,len(xKai) - 1)
					xKin = left(xKin,len(xKin) - 1)
					xRKai = left(xRKai,len(xRKai) - 1)
					xRKin = left(xRKin,len(xRKin) - 1)
				end select

				if cint(apTenKbnCnt)=1 then
					'支払項目1つの場合：その他分はマスタの支払項目1番目以外全てとなる
					xSql = xSql & ",その他回数  = (" & xKai & ")"
					xSql = xSql & ",その他金額  = (" & xKin & ")"
					xSql = xSql & ",Rその他回数 = (" & xRKai & ")"
					xSql = xSql & ",Rその他金額 = (" & xRKin & ")"
					xSql = xSql & ",表示区分 = 1"
				else
					'支払項目2つの場合：その他分はマスタの支払項目1～2番目以外全てとなる
					xSql = xSql & ",支払2CD = " & apTenKbn(0,1) 
					xSql = xSql & ",支払2項目名 = '" & apTenKbn(1,1) & "'" 
					xSql = xSql & ",支払2回数 = 計" & apTenKbn(0,1) & "回数"
					xSql = xSql & ",支払2金額 = 計" & apTenKbn(0,1) & "金額"
					xSql = xSql & ",その他回数 = (" & xKai & ")"
					xSql = xSql & ",その他金額 = (" & xKin & ")"
					xSql = xSql & ",R支払2回数 = R計" & apTenKbn(0,1) & "回数"
					xSql = xSql & ",R支払2金額 = R計" & apTenKbn(0,1) & "金額"
					xSql = xSql & ",Rその他回数 = (" & xRKai & ")"
					xSql = xSql & ",Rその他金額 = (" & xRKin & ")"
					xSql = xSql & ",表示区分 = 2"
				end if

'				xSql = xSql & ",総合計表示区分 = 0 " 
				xSql = xSql & " WHERE 企業CD = " & aplngSelKigyoCd 
'				xSql = xSql & "   AND 店舗CD = " & cint(mid(agstrMeisaiTenpo,cint(xIdx)*4+1,4)) 
				xSql = xSql & "   AND 店舗CD = " & cint(mid(agstrMeisaiTenpo,cint(xIdx)*12+9,4)) 
				xSql = xSql & "   AND 作成日時 = '" & pNow & "'" 
				xSql = xSql & "   AND SESSIONID = '" & SESSION.SessionID & "'"

			case SQL_DATA_NONE	'特定店舗データなし⇒企業全体分を使用
				if cint(apDefKbnCnt) <> 0 then
					xSql = "UPDATE SVA_売上日報 SET " 
					xSql = xSql & " 支払1CD = " & apDefKbn(0,0) 
					xSql = xSql & ",支払1項目名 = '" & apDefKbn(1,0) & "'"
					xSql = xSql & ",支払1回数 = 計" & apDefKbn(0,0) & "回数"
					xSql = xSql & ",支払1金額 = 計" & apDefKbn(0,0) & "金額"
					xSql = xSql & ",R支払1回数 = R計" & apDefKbn(0,0) & "回数"
					xSql = xSql & ",R支払1金額 = R計" & apDefKbn(0,0) & "金額"

					'集計対象の支払項目を文字列連結：下部のSQLにて使用
					select case cint(apDefKbnCnt)	'支払項目のレコード数に応じてその他金額を求める
					case 1,2		'支払項目が1～2つの場合：2つまでは帳票表示可能なのでその他金額は0
						xKai  = "0"
						xKin  = "0"
						xRKai = "0"
						xRKin = "0"
					case else		'支払項目が3つ以上の場合
						for i=2 to apDefKbnCnt - 1
							xKai = xKai & "計" & apDefKbn(0,i) & "回数+"
							xKin = xKin & "計" & apDefKbn(0,i) & "金額+"
							xRKai = xRKai & "R計" & apDefKbn(0,i) & "回数+"
							xRKin = xRKin & "R計" & apDefKbn(0,i) & "金額+"
						next
						'文字列末尾の余計な符号をカット
						xKai = left(xKai,len(xKai) - 1)
						xKin = left(xKin,len(xKin) - 1)
						xRKai = left(xRKai,len(xRKai) - 1)
						xRKin = left(xRKin,len(xRKin) - 1)
					end select

					if cint(apDefKbnCnt)=1 then
						'支払項目1つの場合：その他分は支払項目1の分以外全てとなる
						xSql = xSql & ",その他回数  = (" & xKai & ")"
						xSql = xSql & ",その他金額  = (" & xKin & ")"
						xSql = xSql & ",Rその他回数 = (" & xRKai & ")"
						xSql = xSql & ",Rその他金額 = (" & xRKin & ")"
						xSql = xSql & ",表示区分 = 1"
					else
						'支払項目2つの場合：その他分は支払項目1+2の分以外全てとなる
						xSql = xSql & ",支払2CD = " & apDefKbn(0,1) 
						xSql = xSql & ",支払2項目名 = '" & apDefKbn(1,1) & "'" 
						xSql = xSql & ",支払2回数 = 計" & apDefKbn(0,1) & "回数"
						xSql = xSql & ",支払2金額 = 計" & apDefKbn(0,1) & "金額"
						xSql = xSql & ",その他回数 = (" & xKai & ")"
						xSql = xSql & ",その他金額 = (" & xKin & ")"
						xSql = xSql & ",R支払2回数 = R計" & apDefKbn(0,1) & "回数"
						xSql = xSql & ",R支払2金額 = R計" & apDefKbn(0,1) & "金額"
						xSql = xSql & ",Rその他回数 = (" & xRKai & ")"
						xSql = xSql & ",Rその他金額 = (" & xRKin & ")"
						xSql = xSql & ",表示区分 = 2"
					end if

'					xSql = xSql & ",総合計表示区分 = 0 " 
					xSql = xSql & " WHERE 企業CD = " & aplngSelKigyoCd 
					'xSql = xSql & "   AND 店舗CD = " & cint(mid(agstrMeisaiTenpo,cint(xIdx)*4+1,4)) 
					xSql = xSql & "   AND 店舗CD = " & cint(mid(agstrMeisaiTenpo,cint(xIdx)*12+9,4))
					xSql = xSql & "   AND 作成日時 = '" & pNow & "'" 
					xSql = xSql & "   AND SESSIONID = '" & SESSION.SessionID & "'"
				end if
			end select	

			objConn.EXECUTE xSql
			if err<>0 then
				Call csOutputLogTxt(Err.Number, "afUpdWK: " & Err.Description & ": " & xSql, "Error", Session("PROCID"))
				exit function
			end if
		next
	case else		'データなし⇒企業全体分を使用
		if cint(apDefKbnCnt) <> 0 then
			agintUrikbnFlg = 1		'売上区分マスタの支払項目判定フラグ(0:データなし,1:企業1本,2:店舗設定あり)

			xSql = "UPDATE SVA_売上日報 SET " 
			xSql = xSql & " 支払1CD = " & apDefKbn(0,0) 
			xSql = xSql & ",支払1項目名 = '" & apDefKbn(1,0) & "'"
			xSql = xSql & ",支払1回数 = 計" & apDefKbn(0,0) & "回数"
			xSql = xSql & ",支払1金額 = 計" & apDefKbn(0,0) & "金額"
			xSql = xSql & ",R支払1回数 = R計" & apDefKbn(0,0) & "回数"
			xSql = xSql & ",R支払1金額 = R計" & apDefKbn(0,0) & "金額"

			'集計対象の支払項目を文字列連結：下部のSQLにて使用
			select case cint(apDefKbnCnt)	'支払項目のレコード数に応じてその他金額を求める
			case 1,2		'支払項目が1～2つの場合：2つまでは帳票表示可能なのでその他金額は0
				xKai  = "0"
				xKin  = "0"
				xRKai = "0"
				xRKin = "0"
			case else		'支払項目が3つ以上の場合
				for i=2 to apDefKbnCnt - 1
					xKai = xKai & "計" & apDefKbn(0,i) & "回数+"
					xKin = xKin & "計" & apDefKbn(0,i) & "金額+"
					xRKai = xRKai & "R計" & apDefKbn(0,i) & "回数+"
					xRKin = xRKin & "R計" & apDefKbn(0,i) & "金額+"
				next
				'文字列末尾の余計な符号をカット
				xKai = left(xKai,len(xKai) - 1)
				xKin = left(xKin,len(xKin) - 1)
				xRKai = left(xRKai,len(xRKai) - 1)
				xRKin = left(xRKin,len(xRKin) - 1)
			end select

			if cint(apDefKbnCnt)=1 then
				'支払項目1つの場合：その他分は支払項目1の分以外全てとなる
				xSql = xSql & ",その他回数  = (" & xKai & ")"
				xSql = xSql & ",その他金額  = (" & xKin & ")"
				xSql = xSql & ",Rその他回数 = (" & xRKai & ")"
				xSql = xSql & ",Rその他金額 = (" & xRKin & ")"
				xSql = xSql & ",表示区分 = 1"
			else
				'支払項目2つの場合：その他分は支払項目1+2の分以外全てとなる
				xSql = xSql & ",支払2CD = " & apDefKbn(0,1) 
				xSql = xSql & ",支払2項目名 = '" & apDefKbn(1,1) & "'" 
				xSql = xSql & ",支払2回数 = 計" & apDefKbn(0,1) & "回数"
				xSql = xSql & ",支払2金額 = 計" & apDefKbn(0,1) & "金額"
				xSql = xSql & ",その他回数 = (" & xKai & ")"
				xSql = xSql & ",その他金額 = (" & xKin & ")"
				xSql = xSql & ",R支払2回数 = R計" & apDefKbn(0,1) & "回数"
				xSql = xSql & ",R支払2金額 = R計" & apDefKbn(0,1) & "金額"
				xSql = xSql & ",Rその他回数 = (" & xRKai & ")"
				xSql = xSql & ",Rその他金額 = (" & xRKin & ")"
				xSql = xSql & ",表示区分 = 2"
			end if
'			xSql = xSql & ",総合計表示区分 = 1 " 
			xSql = xSql & " WHERE 企業CD = " & aplngSelKigyoCd
			xSql = xSql & "   AND 作成日時 = '" & pNow & "'" 
			xSql = xSql & "   AND SESSIONID = '" & SESSION.SessionID & "'"
'			xSql = xSql & "   AND 店舗CD <> 99999"

			objConn.EXECUTE xSql
			if err<>0 then
				Call csOutputLogTxt(Err.Number, "afUpdWK: " & Err.Description & ": " & xSql, "Error", Session("PROCID"))
				exit function
			end if
		end if
	end select	
	
	afUpdWK = true
	
end function
%>

<%
Function afUpdTikectCredit(apstrNow)
'************************************************************************
'*  関数名　　: function afUpdTikectCredit
'*  版数　　　: 001
'*  機能概要　: 作成されたワークテーブルのチケット情報部分を更新
'*  引数　　　: apstrNow:作成日時
'*  戻り値　　: true : 成功  false : 失敗
'*  備考　　　:
'*  更新履歴　: 2006/11/20 Ver001 クレジット明細表示対応 by 安倍
'*          　: 2009/09/25 Ver002 10件以上のクレジット表示に対応 by 鈴木
'************************************************************************
	Dim xSql
	Dim xWkTbl()
	Dim xWkCnt
	Dim xIdx
	Dim xJdx
	Dim xKdx
	Dim xintLoopCnt
	Dim xKigyoCd
	Dim xTenpoCd
	Dim xArrTicket()

	afUpdTikectCredit = False

	' 既にSVA_売上日報に登録されたデータを取得
	xSql = "select 企業CD, 店舗CD from SVA_売上日報 "
	xSql = xSql & " where SESSIONID = '" & SESSION.SessionID & "' "
	xSql = xSql & " and 作成日時 = '" & apstrNow & "' "
	xSql = xSql & " order by 企業CD, 店舗CD "

	Select Case cfMkArraySearchData(xSql, xWkCnt, xWkTbl, False)
		Case SQL_NG, SQL_DATA_NONE
			Call csOutputLogTxt(Err.Number, "afUpdTikectCredit: " & Err.Description & ": " & xSql, "Error", Session("PROCID"))
			Exit Function
	End Select

	' 取得した件数分処理
	For xIdx = 0 To xWkCnt - 1
		' 企業CD, 店舗CD, 処理件数に初期値を設定
		xKigyoCd = xWkTbl(0, xIdx)
		xTenpoCd = xWkTbl(1, xIdx)
		
		'配列にダミーデータ作成
		Erase xArrTicket
		Redim xArrTicket(4, 0)

		If CLng(xTenpoCd) <> 99999 Then
			'通常ページ
			If aglngMeisaiHyouji = 1 Then
				'チケット優先の場合
				If Not(afUpdWK2(apstrNow, xKigyoCd, xTenpoCd, xArrTicket)) Then
					Exit Function
				End If
				If Not(afUpdWK3(apstrNow, xKigyoCd, xTenpoCd, xArrTicket)) Then
					Exit Function
				End If
			Else
				'クレジット優先の場合
				If Not(afUpdWK3(apstrNow, xKigyoCd, xTenpoCd, xArrTicket)) Then
					Exit Function
				End If
				If Not(afUpdWK2(apstrNow, xKigyoCd, xTenpoCd, xArrTicket)) Then
					Exit Function
				End If
			End If
			
			'取得したﾁｹｯﾄﾃﾞｰﾀ配列をﾜｰｸに登録(5件につき1レコード)、帳票の枠線表示のために最低でも2レコード登録する
			If UBound(xArrTicket,2) <> 0 Then
				xintLoopCnt = Fix((UBound(xArrTicket,2) - 1) / 5)
				If xintLoopCnt = 0 Then
					xintLoopCnt = 1
				End If
			Else
				xintLoopCnt = 1
			End If
			
			'ダミーデータ以外のデータがある場合のみ実行
			For xJdx = 0 To xintLoopCnt
				xSql = ""
				xSql = xSql & "INSERT INTO SVA_売上日報_ﾁｹｯﾄ ( "
				xSql = xSql & "       SESSIONID"
				xSql = xSql & "     , 作成日時"
				xSql = xSql & "     , 企業CD"
				xSql = xSql & "     , 店舗CD"
				xSql = xSql & "     , 連番"
				For xKdx = 1 To 5
					xSql = xSql & "     , ﾁｹｯﾄCD" & xKdx
					xSql = xSql & "     , ﾁｹｯﾄ名称" & xKdx
					xSql = xSql & "     , 件数" & xKdx
					xSql = xSql & "     , 金額" & xKdx
					xSql = xSql & "     , 売上区分" & xKdx
				Next
				xSql = xSql & ") VALUES ("
				xSql = xSql & "       '" & Session.SessionID & "'"
				xSql = xSql & "     , '" & apstrNow & "'"
				xSql = xSql & "     ,  " & xKigyoCd
				xSql = xSql & "     ,  " & xTenpoCd
				xSql = xSql & "     ,  " & (xJdx + 1)
				For xKdx = 1 To 5
					If ((xJdx * 5) + xKdx) <= UBound(xArrTicket,2) Then
						'データが存在する場合
						xSql = xSql & "     ,  " & xArrTicket(0, ((xJdx * 5) + xKdx))
						xSql = xSql & "     , '" & xArrTicket(1, ((xJdx * 5) + xKdx)) & "'"
						xSql = xSql & "     ,  " & xArrTicket(2, ((xJdx * 5) + xKdx))
						xSql = xSql & "     ,  " & xArrTicket(3, ((xJdx * 5) + xKdx))
						xSql = xSql & "     ,  " & xArrTicket(4, ((xJdx * 5) + xKdx))
					Else
						'データが存在しない場合
						xSql = xSql & "     , Null"
						xSql = xSql & "     , Null"
						xSql = xSql & "     , Null"
						xSql = xSql & "     , Null"
						xSql = xSql & "     , Null"
					End If
				Next
				xSql = xSql & ")"
					
				'SQL実行
				objConn.Execute xSql
				If Err <> 0 Then
					Call csOutputLogTxt(Err.Number, "afUpdTikectCredit: " & Err.Description & ": " & xSql, "Error", Session("PROCID"))
					Exit Function
				End If
					
			Next
			
		Else
			'総合計ページ
			If Not(afUpdWK4(apstrNow, xKigyoCd)) Then
				Exit Function
			End If
			
		End If
		
		
	Next

	afUpdTikectCredit = True
	Exit Function
End Function
%>

<%
function afUpdWK2(pNow, pKigyoCd, pTenpoCd, pArrData)
'************************************************************************
'*  関数名　　: function afUpdWK2() 
'*  版数　　　: 001
'*  機能概要　: WKの支払部分更新
'*  引数　　　: pNow:作成日時 pKigyoCd:対象企業CD, pTenpoCd:対象店舗CD pArrData:ﾁｹｯﾄﾃﾞｰﾀ配列
'*  戻り値　　: true : 成功  false : 失敗
'*  備考　　　:
'*  更新履歴　: 2005/02/15 Ver001 版数を001とする  by toho大森
'*            : 2006/11/20 Ver002 クレジット明細表示対応 by 安倍
'*          　: 2009/09/25 Ver003 10件以上のクレジット表示に対応 by 鈴木
'************************************************************************
	Dim xSql
	Dim xIdx
	Dim xstrChicketF				'チケット売上ファイル
	Dim xstrWhereDateC				'SQL文の日付部分（チケットF）
	Dim xChicket()
	Dim xChicketCnt

On Error Resume Next
	
	afUpdWK2 = False
	
	'◆ 使用するファイル名・フィールド名・対象日付・累計日付を取得 ◆
	Select Case agintJyoken
		Case 1	'年指定の場合
			xstrChicketF    = "A_月別ﾁｹｯﾄ売上F"
		    xstrWhereDateC  = " AND 売上年度 BETWEEN '" & agstrDateF & "' AND '" & agstrDateT & "' "
		Case 2	'月指定の場合
			xstrChicketF    = "A_月別ﾁｹｯﾄ売上F"
		    xstrWhereDateC  = " AND 売上年月 BETWEEN '" & agstrDateF & "' AND '" & agstrDateT & "' "
		Case 3	'日指定の場合
			xstrChicketF    = "A_日別ﾁｹｯﾄ売上F"
		    xstrWhereDateC  = " AND 売上日 BETWEEN '" & agstrDateF & "' AND '" & agstrDateT & "' "
	End Select	

	'売上支払明細ファイル
	xSql = "SELECT 企業CD,店舗CD,ﾁｹｯﾄCD,ﾁｹｯﾄ名称,"
	xSql = xSql & "SUM(件数) AS 件数,"
	xSql = xSql & "SUM(金額) AS 金額 "
	xSql = xSql & "FROM " & xstrChicketF & " "
	xSql = xSql & " where 企業CD = " & pKigyoCd
	xSql = xSql & " and 店舗CD = " & pTenpoCd
	xSql = xSql & " " & xstrWhereDateC & " " 
	xSql = xSql & "GROUP BY 企業CD,店舗CD,ﾁｹｯﾄCD,ﾁｹｯﾄ名称 " 
	xSql = xSql & "ORDER BY 企業CD,店舗CD,ﾁｹｯﾄCD " 
	'検索データの取得
	Select Case cfMkArraySearchData(xSql, xChicketCnt, xChicket, False)
		Case SQL_NG
			'エラー
			Call csOutputLogTxt(Err.Number, "afUpdWK2: " & Err.Description & ": " & xSql, "Error", Session("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
			'データ無しの場合
			afUpdWK2 = True
			Exit Function
	End Select	
	
	'取得データごとに配列に追加
	For xIdx = 0 To (xChicketCnt - 1)
		
		'配列確保
		Redim Preserve pArrData(4, (UBound(pArrData, 2) + 1))
		'確保した配列にデータ挿入
		pArrData(0, UBound(pArrData, 2)) = xChicket(2, xIdx)
		pArrData(1, UBound(pArrData, 2)) = xChicket(3, xIdx)
		pArrData(2, UBound(pArrData, 2)) = xChicket(4, xIdx)
		pArrData(3, UBound(pArrData, 2)) = xChicket(5, xIdx)
		pArrData(4, UBound(pArrData, 2)) = "2"
		
	Next
	
	'正常終了
	afUpdWK2 = True
	
End Function
%>

<%
Function afUpdWK3(pNow, pKigyoCd, pTenpoCd, pArrData)
'************************************************************************
'*  関数名　　: function afUpdWK3() 
'*  版数　　　: 001
'*  機能概要　: クレジット情報更新
'*  引数　　　: pNow:作成日時 pKigyoCd:対象企業CD, pTenpoCd:対象店舗CD pArrData:ﾁｹｯﾄﾃﾞｰﾀ配列
'*  戻り値　　: true : 成功  false : 失敗
'*  備考　　　:
'*  更新履歴　: 2006/11/20 Ver001 クレジット明細表示対応 by 安倍
'*          　: 2009/09/25 Ver002 10件以上のクレジット表示に対応 by 鈴木
'************************************************************************
	Dim xSql
	Dim xIdx
	
	Dim apUriKbn()
	Dim apUriKbnCnt

	Dim apstrCreditF
	Dim apstrWhereDate
	Dim apCredit()
	Dim apCreditCnt

	afUpdWK3 = False

	' 処理対象の企業・店舗に対して売上区分の設定があるか調べる
	xSql = "select 企業CD, 店舗CD, 売上区分CD, 支払項目名 from M_売上区分 "
	xSql = xSql & " where 企業CD = " & pKigyoCd & " and 店舗CD = " & pTenpoCd
	xSql = xSql & " and 売上区分 = 1 and 支払項目名 <> '' "
	xSql = xSql & " order by 売上区分CD "
	Select Case cfMkArraySearchData(xSql, apUriKbnCnt, apUriKbn, False)
		Case SQL_NG
			Call csOutputLogTxt(Err.Number, "afUpdWK3: " & Err.Description & ": " & xSql, "Error", Session("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
			' 企業単位での売上区分の設定があるか調べる
			xSql = "select 企業CD, 店舗CD, 売上区分CD, 支払項目名 from M_売上区分 "
			xSql = xSql & " where 企業CD = " & pKigyoCd & " and 店舗CD = 0 "
			xSql = xSql & " and 売上区分 = 1 and 支払項目名 <> '' "
			xSql = xSql & " order by 売上区分CD "
			Select Case cfMkArraySearchData(xSql, apUriKbnCnt, apUriKbn, False)
				Case SQL_NG
					Call csOutputLogTxt(Err.Number, "afUpdWK3: " & Err.Description & ": " & xSql, "Error", Session("PROCID"))
					Exit Function
				Case SQL_DATA_NONE
					' クレジットの情報はないので処理終了
					afUpdWK3 = True
					Exit Function
			End Select
	End Select

	' 使用するテーブル、対象日付を設定
	Select Case agintJyoken
		Case 1		' 年が選択されている場合
			apstrCreditF = "A_月別売上支払明細F"
			apstrWhereDate = " and left(売上年月, 4) between '" & agstrDateF & "' and '" & agstrDateT & "' "
		Case 2		' 月が選択されている場合
			apstrCreditF = "A_月別売上支払明細F"
			apstrWhereDate = " and 売上年月 between '" & agstrDateF & "' and '" & agstrDateT & "' "
		Case 3		' 日が選択されている場合
			apstrCreditF = "A_日別売上支払明細F"
			apstrWhereDate = " and 売上日 between '" & agstrDateF & "' and '" & agstrDateT & "' "
	End Select

	For xIdx = 0 To apUriKbnCnt - 1

		' 取得した売上区分(クレジット)分データを探して更新
		xSql = "select 企業CD, 店舗CD "
		xSql = xSql & ", " & apUriKbn(2, xIdx) & " as ﾁｹｯﾄCD "
		xSql = xSql & ", '" & apUriKbn(3, xIdx) & "' as ﾁｹｯﾄ名称 "
		xSql = xSql & ", sum(計" & apUriKbn(2, xIdx) & "回数) as 件数 "
		xSql = xSql & ", sum(計" & apUriKbn(2, xIdx) & "金額) as 金額 "
		xSql = xSql & " from " & apstrCreditF
		xSql = xSql & " where 企業CD = " & pKigyoCd
		xSql = xSql & " and 店舗CD = " & pTenpoCd
		xSql = xSql & apstrWhereDate
		xSql = xSql & " group by 企業CD, 店舗CD "
	
		Select Case cfMkArraySearchData(xSql, apCreditCnt, apCredit, False)
			Case SQL_NG
				Call csOutputLogTxt(Err.Number, "afUpdWK3: " & Err.Description & ": " & xSql, "Error", Session("PROCID"))
				Exit Function
			Case SQL_DATA_NONE
				' 対象データ無しなので次のレコードへ
			Case SQL_SUCCESS
				' 件数と金額が共に0の場合はこのクレジットの情報処理を行わない
				If CLng(apCredit(4, 0)) <> 0 And CLng(apCredit(5, 0)) Then
					
					'配列確保
					Redim Preserve pArrData(4, (UBound(pArrData, 2) + 1))
					'確保した配列にデータ挿入
					pArrData(0, UBound(pArrData, 2)) = apCredit(2, 0)
					pArrData(1, UBound(pArrData, 2)) = apCredit(3, 0)
					pArrData(2, UBound(pArrData, 2)) = apCredit(4, 0)
					pArrData(3, UBound(pArrData, 2)) = apCredit(5, 0)
					pArrData(4, UBound(pArrData, 2)) = "1"

				End If
		End Select
		
	Next 

	'正常終了
	afUpdWK3 = True
	
End Function
%>

<%
Function afUpdWK4(pNow, pKigyoCd)
'************************************************************************
'*  関数名　　: function afUpdWK4() 
'*  版数　　　: 001
'*  機能概要　: 総合計ページ用チケット/クレジット情報更新
'*  引数　　　: pNow:作成日時 pKigyoCd:対象企業CD
'*  戻り値　　: true : 成功  false : 失敗
'*  備考　　　:
'*  更新履歴　: 2006/11/20 Ver001 クレジット明細表示対応 by 安倍
'*          　: 2009/09/25 Ver002 10件以上のクレジット表示に対応 by 鈴木
'************************************************************************
	Dim xSql
	Dim xIdx
	Dim xJdx
	Dim xintLoopCnt
	Dim xblnDataNoneFlg
	Dim apWkTbl()
	Dim apWkCnt

	afUpdWK4 = False
	
	'SQL作成
	xSql = ""
	xSql = xSql & "SELECT SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , Min(企業CD) As 企業CD"
	xSql = xSql & "     , Min(ﾁｹｯﾄCD) As ﾁｹｯﾄCD"
	xSql = xSql & "     , ﾁｹｯﾄ名称"
	xSql = xSql & "     , Sum(回数) As 回数"
	xSql = xSql & "     , Sum(金額) As 金額"
	xSql = xSql & "     , 売上区分"
	xSql = xSql & "  FROM ("
	For xIdx = 1 To 5
		If xIdx > 1 Then
			xSql = xSql & " UNION "
		End If
		xSql = xSql & "SELECT SESSIONID"
		xSql = xSql & "     , 作成日時"
		xSql = xSql & "     , 企業CD"
		xSql = xSql & "     , ﾁｹｯﾄCD" & xIdx & " As ﾁｹｯﾄCD "
		xSql = xSql & "     , ﾁｹｯﾄ名称" & xIdx & " As ﾁｹｯﾄ名称"
		xSql = xSql & "     , 売上区分" & xIdx & " As 売上区分 "
		xSql = xSql & "     , Sum(件数" & xIdx & ") As 回数"
		xSql = xSql & "     , Sum(金額" & xIdx & ") As 金額 "
		xSql = xSql & "  FROM SVA_売上日報_ﾁｹｯﾄ"
		xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "   AND 作成日時  = '" & pNow & "'"
		If CLng(pKigyoCd) <> 99999999 Then
			xSql = xSql & "   AND 企業CD = " & pKigyoCd
		End If
		xSql = xSql & "   AND (売上区分" & xIdx & " = 1 Or 売上区分" & xIdx & " = 2) "
		xSql = xSql & " GROUP BY"
		xSql = xSql & "       SESSIONID"
		xSql = xSql & "     , 作成日時"
		xSql = xSql & "     , 企業CD"
		xSql = xSql & "     , ﾁｹｯﾄCD" & xIdx
		xSql = xSql & "     , ﾁｹｯﾄ名称" & xIdx
		xSql = xSql & "     , 売上区分" & xIdx
	Next
	xSql = xSql & "       ) As TBL_ﾁｹｯﾄ中間 "
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       TBL_ﾁｹｯﾄ中間.SESSIONID"
	xSql = xSql & "     , TBL_ﾁｹｯﾄ中間.作成日時"
	xSql = xSql & "     , TBL_ﾁｹｯﾄ中間.ﾁｹｯﾄ名称"
	xSql = xSql & "     , TBL_ﾁｹｯﾄ中間.売上区分"
	If aglngMeisaiHyouji = 1 Then
		xSql = xSql & " ORDER BY TBL_ﾁｹｯﾄ中間.売上区分 Desc, ﾁｹｯﾄCD "
	Else
		xSql = xSql & " ORDER BY TBL_ﾁｹｯﾄ中間.売上区分, ﾁｹｯﾄCD "
	End If
	'SQL実行
	Select Case cfMkArraySearchData(xSql, apWkCnt, apWkTbl, false)
		Case SQL_NG
			Call csOutputLogTxt(Err.Number, "afUpdWK4: " & Err.Description & ": " & xSql, "Error", Session("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
			' 更新対象なし
			xblnDataNoneFlg = True
		Case SQL_SUCCESS
			xblnDataNoneFlg = False
	End Select
	
	'ワークへの登録処理実行(5件につき1レコード)、帳票の枠線表示のため最低2レコードは登録
	If Not xblnDataNoneFlg Then
		xintLoopCnt = Fix(UBound(apWkTbl,2) / 5)
		If xintLoopCnt = 0 Then
			xintLoopCnt = 1
		End If
	Else
		xintLoopCnt = 1
	End If
	
	For xIdx = 0 To xintLoopCnt
		xSql = ""
		xSql = xSql & "INSERT INTO SVA_売上日報_ﾁｹｯﾄ ( "
		xSql = xSql & "       SESSIONID"
		xSql = xSql & "     , 作成日時"
		xSql = xSql & "     , 企業CD"
		xSql = xSql & "     , 店舗CD"
		xSql = xSql & "     , 連番"
		For xJdx = 1 To 5
			xSql = xSql & "     , ﾁｹｯﾄCD" & xJdx
			xSql = xSql & "     , ﾁｹｯﾄ名称" & xJdx
			xSql = xSql & "     , 件数" & xJdx
			xSql = xSql & "     , 金額" & xJdx
			xSql = xSql & "     , 売上区分" & xJdx
		Next
		xSql = xSql & ") VALUES ("
		xSql = xSql & "       '" & Session.SessionID & "'"
		xSql = xSql & "     , '" & pNow & "'"
		xSql = xSql & "     ,  " & pKigyoCd
		xSql = xSql & "     , 99999"
		xSql = xSql & "     ,  " & (xIdx + 1)
		For xJdx = 1 To 5
			If Not xblnDataNoneFlg Then
				If ((xIdx * 5) + xJdx - 1) <= UBound(apWkTbl,2) Then
					'データが存在する場合
					xSql = xSql & "     ,  " & apWkTbl(3, ((xIdx * 5) + xJdx - 1))
					xSql = xSql & "     , '" & apWkTbl(4, ((xIdx * 5) + xJdx - 1)) & "'"
					xSql = xSql & "     ,  " & apWkTbl(5, ((xIdx * 5) + xJdx - 1))
					xSql = xSql & "     ,  " & apWkTbl(6, ((xIdx * 5) + xJdx - 1))
					xSql = xSql & "     ,  " & apWkTbl(7, ((xIdx * 5) + xJdx - 1))
				Else
					'データが存在しない場合
					xSql = xSql & "     , Null"
					xSql = xSql & "     , Null"
					xSql = xSql & "     , Null"
					xSql = xSql & "     , Null"
					xSql = xSql & "     , Null"
				End If
			Else
				xSql = xSql & "     , Null"
				xSql = xSql & "     , Null"
				xSql = xSql & "     , Null"
				xSql = xSql & "     , Null"
				xSql = xSql & "     , Null"
			End If
		Next
		xSql = xSql & ")"
				
		'SQL実行
		objConn.Execute xSql
		If Err <> 0 Then
			Call csOutputLogTxt(Err.Number, "afUpdWK4: " & Err.Description & ": " & xSql, "Error", Session("PROCID"))
			Exit Function
		End If
				
	Next

	'正常終了
	afUpdWK4 = True
	
End Function
%>
<%
Function afUpdWK5()
'************************************************************************
'*  関数名　　: Function afUpdWK5() 
'*  版数　　　: 001
'*  機能概要　: 帳票出力用項目の更新
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/02/08 Ver 10.2.8　SVF化対応 by 大庭
'*  更新履歴　: 2011/02/08 Rev 11.2,8  総売上表示対応 by 神田
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xIdx

	Dim xstrJoinSql
	Dim xstrItemKigyoCD_L
	Dim xstrItemKigyoNM_L
	Dim xstrItemKigyoNM_R
	Dim xstrItemTenpoNM
	Dim xlngJskTenpoCnt
	Dim xarrJskTenpoTbl()
	Dim xUriageKin			'表示金額
	
On Error Resume Next
	
	afUpdWK5 = False
	
	'表示金額をｾｯﾄ
	If apintUriageKbn = 1 Then
		xUriageKin = "総売上"
	Else
		xUriageKin = "純売上"
	End If
	
	'----------------------------------------------
	'　残りの項目をUPDATE
	'----------------------------------------------	
	xSql = ""
	xSql = xSql & "UPDATE SVA_売上日報 set "
	xSql = xSql & " 組単価=case when 組数=0 then 0 else round(" & xUriageKin & "/組数,0) end "	
	xSql = xSql & ",客単価=case when 客数=0 then 0 else round(" & xUriageKin & "/客数,0) end "
	xSql = xSql & ",席回転率=case when 席数=0 then 0 else round(客数/席数/有効日数*100,0)/100 end "
	xSql = xSql & ",席単価=case when 席数=0 then 0 else round(" & xUriageKin & "/席数/有効日数,0) end "
	xSql = xSql & ",坪回転率=case when 坪数=0 then 0 else round(客数/坪数/有効日数*100,0)/100 end "
	xSql = xSql & ",坪単価=case when 坪数=0 then 0 else round(" & xUriageKin & "/坪数/有効日数,0) end "
	xSql = xSql & ",人時生産性=case when 実労働時間=0 then 0 else round(" & xUriageKin & "/実労働時間,0) end "
	xSql = xSql & ",人時接客数=case when 実労働時間=0 then 0 else round(客数/実労働時間*1000,0)/1000 end "
	xSql = xSql & ",売上予算比=case when 売上予算=0 then 0 else round(" & xUriageKin & "/売上予算*100*100,0)/100 end "
	xSql = xSql & ",客数予算比=case when 客数予算=0 then 0 else round(客数/客数予算*100*100,0)/100 end "
	xSql = xSql & ",実労働時間 = round(実労働時間*100,0)/100 "
	
	xSql = xSql & ",R総売上 = case when 累計ﾌﾗｸﾞ=0 then null else R総売上 end "
	xSql = xSql & ",R割引件数 = case when 累計ﾌﾗｸﾞ=0 then null else R割引件数 end "
	xSql = xSql & ",R割引金額 = case when 累計ﾌﾗｸﾞ=0 then null else R割引金額 end "
	xSql = xSql & ",R値引件数 = case when 累計ﾌﾗｸﾞ=0 then null else R値引件数 end "
	xSql = xSql & ",R値引金額 = case when 累計ﾌﾗｸﾞ=0 then null else R値引金額 end "
	xSql = xSql & ",R販促券件数 = case when 累計ﾌﾗｸﾞ=0 then null else R販促券件数 end "
	xSql = xSql & ",R販促券金額 = case when 累計ﾌﾗｸﾞ=0 then null else R販促券金額 end "
	xSql = xSql & ",Rｻｰﾋﾞｽ料 = case when 累計ﾌﾗｸﾞ=0 then null else Rｻｰﾋﾞｽ料 end "
	xSql = xSql & ",R純売上 = case when 累計ﾌﾗｸﾞ=0 then null else R純売上 end "
	xSql = xSql & ",R外税対象売上 = case when 累計ﾌﾗｸﾞ=0 then null else R外税対象売上 end "
	xSql = xSql & ",R内税対象売上 = case when 累計ﾌﾗｸﾞ=0 then null else R内税対象売上 end "
	xSql = xSql & ",R非課税対象売上 = case when 累計ﾌﾗｸﾞ=0 then null else R非課税対象売上 end "
	xSql = xSql & ",R消費税 = case when 累計ﾌﾗｸﾞ=0 then null else R消費税 end "
	xSql = xSql & ",R内税消費税 = case when 累計ﾌﾗｸﾞ=0 then null else R内税消費税 end "
	xSql = xSql & ",R組数 = case when 累計ﾌﾗｸﾞ=0 then null else R組数 end "
	xSql = xSql & ",R客数 = case when 累計ﾌﾗｸﾞ=0 then null else R客数 end "
	xSql = xSql & ",R現金売上件数 = case when 累計ﾌﾗｸﾞ=0 then null else R現金売上件数 end "
	xSql = xSql & ",R現金売上金額 = case when 累計ﾌﾗｸﾞ=0 then null else R現金売上金額 end "
	xSql = xSql & ",Rｸﾚｼﾞｯﾄ売上件数 = case when 累計ﾌﾗｸﾞ=0 then null else Rｸﾚｼﾞｯﾄ売上件数 end "
	xSql = xSql & ",Rｸﾚｼﾞｯﾄ売上金額 = case when 累計ﾌﾗｸﾞ=0 then null else Rｸﾚｼﾞｯﾄ売上金額 end "
	xSql = xSql & ",R金券売上件数 = case when 累計ﾌﾗｸﾞ=0 then null else R金券売上件数 end "
	xSql = xSql & ",R金券売上金額 = case when 累計ﾌﾗｸﾞ=0 then null else R金券売上金額 end "
	xSql = xSql & ",Rｸｰﾎﾟﾝ売上釣銭あり件数 = case when 累計ﾌﾗｸﾞ=0 then null else Rｸｰﾎﾟﾝ売上釣銭あり件数 end "
	xSql = xSql & ",Rｸｰﾎﾟﾝ売上釣銭あり金額 = case when 累計ﾌﾗｸﾞ=0 then null else Rｸｰﾎﾟﾝ売上釣銭あり金額 end "
	xSql = xSql & ",Rｸｰﾎﾟﾝ売上釣銭なし件数 = case when 累計ﾌﾗｸﾞ=0 then null else Rｸｰﾎﾟﾝ売上釣銭なし件数 end "
	xSql = xSql & ",Rｸｰﾎﾟﾝ売上釣銭なし金額 = case when 累計ﾌﾗｸﾞ=0 then null else Rｸｰﾎﾟﾝ売上釣銭なし金額 end "
	xSql = xSql & ",R掛売売上件数 = case when 累計ﾌﾗｸﾞ=0 then null else R掛売売上件数 end "
	xSql = xSql & ",R掛売売上金額 = case when 累計ﾌﾗｸﾞ=0 then null else R掛売売上金額 end "
	xSql = xSql & ",R端数値引件数 = case when 累計ﾌﾗｸﾞ=0 then null else R端数値引件数 end "
	xSql = xSql & ",R端数値引金額 = case when 累計ﾌﾗｸﾞ=0 then null else R端数値引金額 end "
	xSql = xSql & ",R戻し件数 = case when 累計ﾌﾗｸﾞ=0 then null else R戻し件数 end "
	xSql = xSql & ",R戻し金額 = case when 累計ﾌﾗｸﾞ=0 then null else R戻し金額 end "
	xSql = xSql & ",R訂正件数 = case when 累計ﾌﾗｸﾞ=0 then null else R訂正件数 end "
	xSql = xSql & ",R訂正金額 = case when 累計ﾌﾗｸﾞ=0 then null else R訂正金額 end "
	xSql = xSql & ",R準備金 = case when 累計ﾌﾗｸﾞ=0 then null else R準備金 end "
	xSql = xSql & ",R入金件数 = case when 累計ﾌﾗｸﾞ=0 then null else R入金件数 end "
	xSql = xSql & ",R入金金額 = case when 累計ﾌﾗｸﾞ=0 then null else R入金金額 end "
	xSql = xSql & ",R出金件数 = case when 累計ﾌﾗｸﾞ=0 then null else R出金件数 end "
	xSql = xSql & ",R出金金額 = case when 累計ﾌﾗｸﾞ=0 then null else R出金金額 end "
	xSql = xSql & ",R返金件数 = case when 累計ﾌﾗｸﾞ=0 then null else R返金件数 end "
	xSql = xSql & ",R返金金額 = case when 累計ﾌﾗｸﾞ=0 then null else R返金金額 end "
	xSql = xSql & ",Rﾚｼﾞ残高 = case when 累計ﾌﾗｸﾞ=0 then null else Rﾚｼﾞ残高 end "
	xSql = xSql & ",R銀行入金額 = case when 累計ﾌﾗｸﾞ=0 then null else R銀行入金額 end "
	xSql = xSql & ",R釣銭回収額 = case when 累計ﾌﾗｸﾞ=0 then null else R釣銭回収額 end "
	xSql = xSql & ",R過不足 = case when 累計ﾌﾗｸﾞ=0 then null else R過不足 end "
	xSql = xSql & ",R仕入準備金 = case when 累計ﾌﾗｸﾞ=0 then null else R仕入準備金 end "
	xSql = xSql & ",R仕入金 = case when 累計ﾌﾗｸﾞ=0 then null else R仕入金 end "
	xSql = xSql & ",R繰越準備金 = case when 累計ﾌﾗｸﾞ=0 then null else R繰越準備金 end "
	xSql = xSql & ",R入金後過不足 = case when 累計ﾌﾗｸﾞ=0 then null else R入金後過不足 end "
	xSql = xSql & ",R値引後売上 = case when 累計ﾌﾗｸﾞ=0 then null else R値引後売上 end "
	xSql = xSql & ",R合計 = case when 累計ﾌﾗｸﾞ=0 then null else R合計 end "
	xSql = xSql & ",R理論残高 = case when 累計ﾌﾗｸﾞ=0 then null else R理論残高 end "
	xSql = xSql & ",R有効日数 = case when 累計ﾌﾗｸﾞ=0 then null else R有効日数 end "
	xSql = xSql & ",R客数予算 = case when 累計ﾌﾗｸﾞ=0 then null else R客数予算 end "
	xSql = xSql & ",R売上予算 = case when 累計ﾌﾗｸﾞ=0 then null else R売上予算 end "
	xSql = xSql & ",R実労働時間 = case when 累計ﾌﾗｸﾞ=0 then null else round(R実労働時間*100,0)/100 end "
	xSql = xSql & ",R組単価 = case when 累計ﾌﾗｸﾞ=0 then null else case when R組数=0 then 0 else round(R" & xUriageKin & "/R組数,0) end end "
	xSql = xSql & ",R客単価 = case when 累計ﾌﾗｸﾞ=0 then null else case when R客数=0 then 0 else round(R" & xUriageKin & "/R客数,0) end end "
	xSql = xSql & ",R席回転率 = case when 累計ﾌﾗｸﾞ=0 then null else case when 席数=0 then 0 else round(R客数/席数/R有効日数*100,0)/100 end end "
	xSql = xSql & ",R席単価 = case when 累計ﾌﾗｸﾞ=0 then null else case when 席数=0 then 0 else round(R" & xUriageKin & "/席数/R有効日数,0) end end "
	xSql = xSql & ",R坪回転率 = case when 累計ﾌﾗｸﾞ=0 then null else case when 坪数=0 then 0 else round(R客数/坪数/R有効日数*100,0)/100 end end "
	xSql = xSql & ",R坪単価 = case when 累計ﾌﾗｸﾞ=0 then null else case when 坪数=0 then 0 else round(R" & xUriageKin & "/坪数/R有効日数,0) end end"
	xSql = xSql & ",R人時生産性 = case when 累計ﾌﾗｸﾞ=0 then null else case when R実労働時間=0 then 0 else round(R" & xUriageKin & "/R実労働時間,0) end end "
	xSql = xSql & ",R人時接客数 = case when 累計ﾌﾗｸﾞ=0 then null else case when R実労働時間=0 then 0 else round(R客数/R実労働時間*1000,0)/1000 end end "
	xSql = xSql & ",R売上予算比 = case when 累計ﾌﾗｸﾞ=0 then null else case when R売上予算=0 then 0 else round(R" & xUriageKin & "/R売上予算*100*100,0)/100 end end "
	xSql = xSql & ",R客数予算比 = case when 累計ﾌﾗｸﾞ=0 then null else case when R客数予算=0 then 0 else round(R客数/R客数予算*100*100,0)/100 end end "
	xSql = xSql & ",R支払1回数 = case when 累計ﾌﾗｸﾞ=0 then null else R支払1回数 end "
	xSql = xSql & ",R支払1金額 = case when 累計ﾌﾗｸﾞ=0 then null else R支払1金額 end "
	xSql = xSql & ",R支払2回数 = case when 累計ﾌﾗｸﾞ=0 then null else R支払2回数 end "
	xSql = xSql & ",R支払2金額 = case when 累計ﾌﾗｸﾞ=0 then null else R支払2金額 end "
	xSql = xSql & ",Rその他回数 = case when 累計ﾌﾗｸﾞ=0 then null else Rその他回数 end "
	xSql = xSql & ",Rその他金額 = case when 累計ﾌﾗｸﾞ=0 then null else Rその他金額 end "
	
	xSql = xSql & ",対象期間=case when 検索条件=3 and 対象日FROM=対象日TO "
	xSql = xSql & "		then case 天候 "
	xSql = xSql & "			when 0 then 対象期間 + '　　天候：未入力'"
	xSql = xSql & "			when 1 then 対象期間 + '　　天候：晴'"
	xSql = xSql & "			when 2 then 対象期間 + '　　天候：曇'"
	xSql = xSql & "			when 3 then 対象期間 + '　　天候：雨'"
	xSql = xSql & "			when 4 then 対象期間 + '　　天候：雪'"
	xSql = xSql & "			when 5 then 対象期間 + '　　天候：その他'"
	xSql = xSql & "			else 対象期間 end"
	xSql = xSql & "	else 対象期間 end"
	
	xSql = xSql & ",ｸｰﾎﾟﾝ差額= 合計-( 現金売上金額+ ｸﾚｼﾞｯﾄ売上金額+ 金券売上金額+ ｸｰﾎﾟﾝ売上釣銭あり金額+ ｸｰﾎﾟﾝ売上釣銭なし金額+ 掛売売上金額+ 支払1金額+ 支払2金額+ その他金額)"
	xSql = xSql & ",Rｸｰﾎﾟﾝ差額=case when 累計ﾌﾗｸﾞ=0 then null "
	xSql = xSql & "      else R合計-(R現金売上金額+Rｸﾚｼﾞｯﾄ売上金額+R金券売上金額+Rｸｰﾎﾟﾝ売上釣銭あり金額+Rｸｰﾎﾟﾝ売上釣銭なし金額+R掛売売上金額+R支払1金額+R支払2金額+Rその他金額) end "

	
	xSql = xSql & " WHERE SVA_売上日報.SESSIONID = '" & SESSION.SessionID & "'"
	xSql = xSql & "   AND SVA_売上日報.作成日時  = '" & apstrNow & "'"

	'SQL実行
	xCnt = 0
	objConn.commandtimeout = 120
	Server.ScriptTimeout = 120
	objConn.EXECUTE xSql,xCnt
		
	'エラーチェック
	If err<>0 Then
		Call csOutputLogTxt(Err.Number, "afUpdWK5: " & Err.Description & ": " & xSql, "Error", Session("PROCID"))
		Call asErrorHTML(99)
		Exit function
	End If
	
	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(trim(session("Wk_ComCd")), trim(session("Wk_BrcCd")), trim(session("wk_ComType")), "WK_TBL", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoNM_R _
						, xstrItemTenpoNM, false) Then
		'エラー
		asDisplayMsg(99)
		Call csOutputLogTxt(err.number, "afUpdWK5(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error",Session("PROCID"))
		Exit Function
	End If


	'----------------------------------------------
	'　企業情報をUPDATE
	'----------------------------------------------		
	xSql = ""	
	xSql = xSql & "UPDATE SVA_売上日報 set "
	xSql = xSql & " 企業CDL=WK_企業CDL"
	xSql = xSql & ",企業名称L=WK_企業名称L"
	if right(session("ProcId"),1)="2" then 
		xSql = xSql & ",企業名称R=case when SVA_売上日報.企業CD = " & session("Wk_ComCd") & " then '' else WK_企業名称R end"
	else
		xSql = xSql & ",企業名称R=WK_企業名称R"
	end if
	xSql = xSql & ",店舗名称=WK_店舗名称"
	
	xSql = xSql & " FROM ("
	xSql = xSql & " select SESSIONID,作成日時,WK_TBL.企業CD,WK_TBL.店舗CD"
	xSql = xSql & "," & xstrItemKigyoCD_L & " WK_企業CDL," & xstrItemKigyoNM_L & " WK_企業名称L"
	xSql = xSql & "," & xstrItemKigyoNM_R & " WK_企業名称R"
	xSql = xSql & "," & xstrItemTenpoNM & " WK_店舗名称 "

	xSql = xSql & " from SVA_売上日報 WK_TBL "
	xSql = xSql & xstrJoinSql
	xSql = xSql & ") WK_TBL"

	xSql = xSql & " WHERE WK_TBL.SESSIONID=SVA_売上日報.SESSIONID"
	xSql = xSql & "   and WK_TBL.作成日時= SVA_売上日報.作成日時"
	xSql = xSql & "   and WK_TBL.企業CD=SVA_売上日報.企業CD"
	xSql = xSql & "   and WK_TBL.店舗CD=SVA_売上日報.店舗CD"
	xSql = xSql & "   and SVA_売上日報.SESSIONID = '" & SESSION.SessionID & "'"
	xSql = xSql & "   and SVA_売上日報.作成日時  = '" & apstrNow & "'"

	'SQL実行
	xCnt = 0
	objConn.commandtimeout = 120
	Server.ScriptTimeout = 120
	objConn.EXECUTE xSql,xCnt
		
	'エラーチェック
	If err<>0 Then
		Call csOutputLogTxt(Err.Number, "afUpdWK5: " & Err.Description & ": " & xSql, "Error", Session("PROCID"))
		Call asErrorHTML(99)
		Exit function
	End If
	
	'通常版の場合のみ、総合計のﾚｺｰﾄﾞにも企業情報をUPDATE
	If Right(Trim(CStr(SESSION("PROCID"))), 1) = "0" Then 
		xSql = xSql & "UPDATE SVA_売上日報 set "
		xSql = xSql & " 企業CDL=WK_企業CDL"
		xSql = xSql & ",企業名称L=WK_企業名称L"
		xSql = xSql & " from (select distinct 企業CD,企業CDL WK_企業CDL,企業名称L WK_企業名称L from SVA_売上日報"
		xSql = xSql & "        where SVA_売上日報.SESSIONID = '" & SESSION.SessionID & "'"
		xSql = xSql & "          and SVA_売上日報.作成日時  = '" & apstrNow & "'"
		xSql = xSql & "          and SVA_売上日報.店舗CD<> 99999) WK_TBL"
		xSql = xSql & " WHERE WK_TBL.企業CD=SVA_売上日報.企業CD"
		xSql = xSql & "   and SVA_売上日報.店舗CD=99999"
		
		'SQL実行
		xCnt = 0
		objConn.commandtimeout = 120
		Server.ScriptTimeout = 120
		objConn.EXECUTE xSql,xCnt
			
		'エラーチェック
		If err<>0 Then
			Call csOutputLogTxt(Err.Number, "afUpdWK5: " & Err.Description & ": " & xSql, "Error", Session("PROCID"))
			Call asErrorHTML(99)
			Exit function
		End If		
		
	end if
	

	
	afUpdWK5 = true
	
end function

%>

<%
Sub asMakeSQL(pNow)
'************************************************************************
'*  関数名　　: Sub asMakeSQL(pNow) 
'*  版数　　　: 001
'*  機能概要　: SQL文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/08/02 Ver 001 版数を001とする  by 田中
'*  更新履歴　: 2005/02/14 Ver 002 任意支払項目計算対応・AR2化  by toho大森
'*  更新履歴　: 2010/02/10 Ver 10.2.8 ｻﾞｰ、SVR対応 帳票SVF化  by 大庭
'************************************************************************
	
'◆ 変数宣言 ◆
Dim apstrUriageF		'売上ファイル
Dim apstrUriageMF		'売上支払明細ファイル
Dim apstrYosanF			'売上予算ファイル
Dim apstrJitudoF		'実働時間ファイル
Dim apstrUriNM			'売上ファイル・売上予算ファイルのフィールド名
Dim apstrDateNM			'実働時間ファイルのフィールド名

Dim apstrUriagebiF		'対象日付FROM
Dim apstrUriagebiT		'対象日付TO
Dim apstrRuikeibiF		'累計日付FROM
Dim apstrRuikeibiT		'累計日付TO

Dim apstrWhereDateU		'SQL文の日付部分（売上F）
Dim apstrWhereDateY		'SQL文の日付部分（予算F）
Dim apstrWhereDateJ		'SQL文の日付部分（実働F)

Dim apstrWhereDateRU	'SQL文の累計日付部分（売上F）
Dim apstrWhereDateRY	'SQL文の累計日付部分（予算F）
Dim apstrWhereDateRJ	'SQL文の累計日付部分（実働F）

Dim apstrDate1			'抽出条件の日付1
Dim apstrDate2			'抽出条件の日付2
Dim apstrDate3			'抽出条件の日付3
Dim apstrDate4			'抽出条件の日付4

Dim apstrDateR1			'抽出条件の累計日付1
Dim apstrDateR2			'抽出条件の累計日付2
Dim apstrDateR3			'抽出条件の累計日付3
Dim apstrDateR4			'抽出条件の累計日付4

Dim apstrSQL1					
Dim apstrSQL2					
Dim apstrSQL3					

Dim xTenpoMSQL			'絞込み店舗マスタSQL

	'◆ 使用するファイル名・フィールド名・対象日付・累計日付を取得 ◆
	select case agintJyoken
	case 1
	'年指定の場合
        apstrUriageF = "A_月別売上F"
        apstrUriageMF = "A_月別売上支払明細F"
        apstrYosanF  = "A_月別売上予算F"
        apstrJitudoF = "B_月別実働時間F"

        apstrUriNM  = "売上年度"
        apstrDateNM = "年度"
        
        apstrUriagebiF = agstrDateF
        apstrUriagebiT = agstrDateT
        
        apstrRuikeibiF = agstrDateF
        apstrRuikeibiT = agstrDateT

		'（日計）売上F
        apstrWhereDateU = "AND " & apstrUriageF & "." & apstrUriNM & " BETWEEN '" & apstrUriagebiF & "' AND '" & apstrUriagebiT & "' "
		'予算F
        apstrWhereDateY = "AND " & apstrYosanF & "." & apstrUriNM & " BETWEEN '" & apstrUriagebiF & "' AND '" & apstrUriagebiT & "' "
		'実働F
        apstrWhereDateJ = "AND " & apstrJitudoF & "." & apstrDateNM & " BETWEEN '" & apstrUriagebiF & "' AND '" & apstrUriagebiT & "' "

        '（累計）売上F
        apstrWhereDateRU = "AND " & apstrUriageF & "." & apstrUriNM & " BETWEEN '" & apstrRuikeibiF & "' AND '" & apstrRuikeibiT & "' "
		'予算F
        apstrWhereDateRY = "AND " & apstrYosanF & "." & apstrUriNM & " BETWEEN '" & apstrRuikeibiF & "' AND '" & apstrRuikeibiT & "' "
 		'実働F
        apstrWhereDateRJ = "AND " & apstrJitudoF & "." & apstrDateNM & " BETWEEN '" & apstrRuikeibiF & "' AND '" & apstrRuikeibiT & "' "

		apstrSQL1 = "NULL,NULL,NULL,NULL,NULL,NULL,NULL,NULL,NULL,NULL,NULL,NULL,NULL,NULL,"
		apstrSQL2 = ""
		apstrSQL3 = "NULL,NULL,NULL,NULL,"
	case 2
    '月指定の場合
        apstrUriageF = "A_月別売上F"
        apstrUriageMF = "A_月別売上支払明細F"
		apstrYosanF  = "A_月別売上予算F"
        apstrJitudoF = "B_月別実働時間F"
        
        apstrUriNM  = "売上年月"
        apstrDateNM = "年月"

        apstrUriagebiF = agstrDateF
        apstrUriagebiT = agstrDateT
        
        apstrRuikeibiF = agstrRuikeiDateF
        apstrRuikeibiT = agstrRuikeiDateT

		'（日計）売上F
        apstrWhereDateU = "AND " & apstrUriageF & "." & apstrUriNM & " BETWEEN '" & apstrUriagebiF & "' AND '" & apstrUriagebiT & "' "
		'予算F
        apstrWhereDateY = "AND " & apstrYosanF & "." & apstrUriNM & " BETWEEN '" & apstrUriagebiF & "' AND '" & apstrUriagebiT & "' "
		'実働F
        apstrWhereDateJ = "AND " & apstrJitudoF & "." & apstrDateNM & " BETWEEN '" & apstrUriagebiF & "' AND '" & apstrUriagebiT & "' "

        '（累計）売上F
        apstrWhereDateRU = "AND " & apstrUriageF & "." & apstrUriNM & " BETWEEN '" & apstrRuikeibiF & "' AND '" & apstrRuikeibiT & "' "
		'予算F
        apstrWhereDateRY = "AND " & apstrYosanF & "." & apstrUriNM & " BETWEEN '" & apstrRuikeibiF & "' AND '" & apstrRuikeibiT & "' "
 		'実働F
        apstrWhereDateRJ = "AND " & apstrJitudoF & "." & apstrDateNM & " BETWEEN '" & apstrRuikeibiF & "' AND '" & apstrRuikeibiT & "' "

		apstrSQL1 = "NULL,NULL,NULL,NULL,NULL,NULL,NULL,NULL,NULL,NULL,NULL,NULL,NULL,NULL,"
		apstrSQL2 = ""
		apstrSQL3 = "NULL,NULL,NULL,NULL,"
	case 3
	'日指定の場合
		apstrUriageF = "A_日別売上F"
		apstrUriageMF = "A_日別売上支払明細F"
		apstrYosanF = "A_日別売上予算F"

'***** Rev 1.4.1 Begin 2002/01/10 By J.Y
'        apstrJitudoF = "B_日別実働時間F"
        apstrJitudoF = "VA_日別実働時間"
'***** Rev 1.4.1 End
        
        apstrUriNM = "売上日"
        apstrDateNM = "年月日"
        
        apstrUriagebiF = agstrDateF
        apstrUriagebiT = agstrDateT
        
        apstrRuikeibiF = agstrRuikeiDateF
        apstrRuikeibiT = agstrRuikeiDateT

		'（日計）売上F
        apstrWhereDateU = "AND " & apstrUriageF & "." & apstrUriNM & " BETWEEN '" & apstrUriagebiF & "' AND '" & apstrUriagebiT & "' "
		'予算F
        apstrWhereDateY = "AND " & apstrYosanF & "." & apstrUriNM & " BETWEEN '" & apstrUriagebiF & "' AND '" & apstrUriagebiT & "' "
		'実働F
        apstrWhereDateJ = "AND " & apstrJitudoF & "." & apstrDateNM & " BETWEEN '" & apstrUriagebiF & "' AND '" & apstrUriagebiT & "' "

        '（累計）売上F
        apstrWhereDateRU = "AND " & apstrUriageF & "." & apstrUriNM & " BETWEEN '" & apstrRuikeibiF & "' AND '" & apstrRuikeibiT & "' "
		'予算F
        apstrWhereDateRY = "AND " & apstrYosanF & "." & apstrUriNM & " BETWEEN '" & apstrRuikeibiF & "' AND '" & apstrRuikeibiT & "' "
 		'実働F
        apstrWhereDateRJ = "AND " & apstrJitudoF & "." & apstrDateNM & " BETWEEN '" & apstrRuikeibiF & "' AND '" & apstrRuikeibiT & "' "

		apstrSQL1 = "WA_売上F.仕入準備金,WA_売上F.仕入金,WA_売上F.繰越準備金,WA_売上F.入金後過不足," 
		apstrSQL1 =	apstrSQL1 & "WA_売上F.金種10000,WA_売上F.金種5000,WA_売上F.金種2000," 
		apstrSQL1 =	apstrSQL1 & "WA_売上F.金種1000,WA_売上F.金種500,WA_売上F.金種100," 
		apstrSQL1 =	apstrSQL1 & "WA_売上F.金種50,WA_売上F.金種10,WA_売上F.金種5,WA_売上F.金種1,"

		apstrSQL2 = "SUM(" & apstrUriageF & ".仕入準備金) AS 仕入準備金," 
		apstrSQL2 =	apstrSQL2 & "SUM(" & apstrUriageF & ".仕入金) AS 仕入金," 
		apstrSQL2 = apstrSQL2 & "SUM(" & apstrUriageF & ".繰越準備金) AS 繰越準備金," 
		apstrSQL2 = apstrSQL2 & "SUM(" & apstrUriageF & ".入金後過不足) AS 入金後過不足," 
		apstrSQL2 = apstrSQL2 & "SUM(" & apstrUriageF & ".金種10000) AS 金種10000," 
		apstrSQL2 = apstrSQL2 & "SUM(" & apstrUriageF & ".金種5000) AS 金種5000," 
		apstrSQL2 = apstrSQL2 & "SUM(" & apstrUriageF & ".金種2000) AS 金種2000," 
		apstrSQL2 = apstrSQL2 & "SUM(" & apstrUriageF & ".金種1000) AS 金種1000," 
		apstrSQL2 = apstrSQL2 & "SUM(" & apstrUriageF & ".金種500) AS 金種500," 
		apstrSQL2 =	apstrSQL2 & "SUM(" & apstrUriageF & ".金種100) AS 金種100," 
		apstrSQL2 =	apstrSQL2 & "SUM(" & apstrUriageF & ".金種50) AS 金種50," 
		apstrSQL2 =	apstrSQL2 & "SUM(" & apstrUriageF & ".金種10) AS 金種10," 
		apstrSQL2 =	apstrSQL2 & "SUM(" & apstrUriageF & ".金種5) AS 金種5," 
		apstrSQL2 =	apstrSQL2 & "SUM(" & apstrUriageF & ".金種1) AS 金種1,"

		apstrSQL3 = "WA_R売上F.R仕入準備金,WA_R売上F.R仕入金,WA_R売上F.R繰越準備金,WA_R売上F.R入金後過不足,"
	end select

	'店舗指定
'	if trim(apFcOwnerKigyoCd)="" then		'通常時は選択店舗のみ
'		xTenpoMSQL = " (SELECT * FROM M_店舗 WHERE 企業CD=" & aplngSelKigyoCd & ""
'		if left(apstrTenpoData,8)<>"NOSELECT" then
'			xTenpoMSQL = xTenpoMSQL & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8) "
'			xTenpoMSQL = xTenpoMSQL & "+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)) IN (" & apstrTenpoData & ")"
'		end if
'		xTenpoMSQL = xTenpoMSQL & ") M_店舗 "
'	else									'FC時はオーナー企業で且つ選択店舗のみ
'		xTenpoMSQL = " (SELECT * FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd
'		if left(apstrTenpoData,8)<>"NOSELECT" then
'			xTenpoMSQL = xTenpoMSQL & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8) "
'			xTenpoMSQL = xTenpoMSQL & "+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)) IN (" & apstrTenpoData & ")"
'		end if
'		xTenpoMSQL = xTenpoMSQL & " AND 企業CD=" & aplngSelKigyoCd & ") M_店舗 "
'	end if
    
	xTenpoMSQL = " (SELECT M_店舗.* FROM M_店舗 WHERE 企業CD=" & aplngSelKigyoCd & ""
	if left(apstrTenpoData,8)<>"NOSELECT" then
		xTenpoMSQL = xTenpoMSQL & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8) "
		xTenpoMSQL = xTenpoMSQL & "+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)) IN (" & apstrTenpoData & ")"
	end if
    
	select case Right(Trim(CStr(SESSION("PROCID"))), 1)
	case "0" 
	case "1" 
		xTenpoMSQL = xTenpoMSQL & " AND FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd
	case "2" 
		xTenpoMSQL = xTenpoMSQL & " AND (企業CD=" & apFcOwnerKigyoCd & "or FCｻﾞｰ企業CD=" & apFcOwnerKigyoCd & ")"
	case "3"
		xTenpoMSQL = xTenpoMSQL & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8) "
		xTenpoMSQL = xTenpoMSQL & "+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)) IN ("
		xTenpoMSQL = xTenpoMSQL & " select CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8) "
		xTenpoMSQL = xTenpoMSQL & "+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)) from M_SVR担当店舗"
		xTenpoMSQL = xTenpoMSQL & " WHERE ﾛｸﾞｲﾝ企業CD=" & Session("Wk_ComCd") & " and ﾛｸﾞｲﾝﾕｰｻﾞID='" & SESSION("LOGONID") & "')"
	end select
    xTenpoMSQL = xTenpoMSQL & ") M_店舗 "
    
    '◆ SQL文作成 ◆
    '◇ 抽出項目 ◇
    '売上ファイルより抽出
    agstrSql = "INSERT INTO SVA_売上日報 " 
	agstrSql = agstrSql & "(SESSIONID,作成日時,FCKEY,企業CD,店舗CD,天候,店舗名称,席数,坪数,総売上,割引件数, " 
	agstrSql = agstrSql & " 割引金額,値引件数,値引金額,販促券件数,販促券金額,ｻｰﾋﾞｽ料,純売上,外税対象売上, " 
	agstrSql = agstrSql & " 内税対象売上,非課税対象売上,消費税,内税消費税,組数,客数,現金売上件数, " 
	agstrSql = agstrSql & " 現金売上金額,ｸﾚｼﾞｯﾄ売上件数,ｸﾚｼﾞｯﾄ売上金額,金券売上件数,金券売上金額, " 
	agstrSql = agstrSql & " ｸｰﾎﾟﾝ売上釣銭あり件数,ｸｰﾎﾟﾝ売上釣銭あり金額,ｸｰﾎﾟﾝ売上釣銭なし件数, " 
	agstrSql = agstrSql & " ｸｰﾎﾟﾝ売上釣銭なし金額,掛売売上件数,掛売売上金額,端数値引件数,端数値引金額, " 
	agstrSql = agstrSql & " 戻し件数,戻し金額,訂正件数,訂正金額,準備金,入金件数,入金金額,出金件数,出金金額, " 
	agstrSql = agstrSql & " 返金件数,返金金額,ﾚｼﾞ残高,銀行入金額,釣銭回収額,過不足,仕入準備金,仕入金, " 
	agstrSql = agstrSql & " 繰越準備金,入金後過不足,金種10000,金種5000,金種2000,金種1000,金種500,金種100, " 
	agstrSql = agstrSql & " 金種50,金種10,金種5,金種1,値引後売上,合計,ｸｰﾎﾟﾝ差額,理論残高,有効日数, " 
	agstrSql = agstrSql & " 客数予算,売上予算,実労働時間,"
	if agintRuikeiFlg = 1 then
		agstrSql = agstrSql & " R総売上,R割引件数,R割引金額,R値引件数,R値引金額, " 
		agstrSql = agstrSql & " R販促券件数,R販促券金額,Rｻｰﾋﾞｽ料,R純売上,R外税対象売上,R内税対象売上, " 
		agstrSql = agstrSql & " R非課税対象売上,R消費税,R内税消費税,R組数,R客数,R現金売上件数,R現金売上金額, " 
		agstrSql = agstrSql & " Rｸﾚｼﾞｯﾄ売上件数,Rｸﾚｼﾞｯﾄ売上金額,R金券売上件数,R金券売上金額, " 
		agstrSql = agstrSql & " Rｸｰﾎﾟﾝ売上釣銭あり件数,Rｸｰﾎﾟﾝ売上釣銭あり金額,Rｸｰﾎﾟﾝ売上釣銭なし件数, " 
		agstrSql = agstrSql & " Rｸｰﾎﾟﾝ売上釣銭なし金額,R掛売売上件数,R掛売売上金額,R端数値引件数, " 
		agstrSql = agstrSql & " R端数値引金額,R戻し件数,R戻し金額,R訂正件数,R訂正金額,R準備金,R入金件数, " 
		agstrSql = agstrSql & " R入金金額,R出金件数,R出金金額,R返金件数,R返金金額,Rﾚｼﾞ残高,R銀行入金額, " 
		agstrSql = agstrSql & " R釣銭回収額,R過不足,R仕入準備金,R仕入金,R繰越準備金,R入金後過不足,R値引後売上, " 
		agstrSql = agstrSql & " R合計,Rｸｰﾎﾟﾝ差額,R理論残高,R有効日数,R客数予算,R売上予算,R実労働時間, " 
	end if
	agstrSql = agstrSql & " 支払1CD,支払1項目名,支払2CD,支払2項目名,計1回数,計1金額,計2回数,計2金額,計3回数, " 
	agstrSql = agstrSql & " 計3金額,計4回数,計4金額,計5回数,計5金額,計6回数,計6金額,計7回数,計7金額, " 
	agstrSql = agstrSql & " 計8回数,計8金額,計9回数,計9金額,計10回数,計10金額,計11回数,計11金額, " 
	agstrSql = agstrSql & " 計12回数,計12金額,計13回数,計13金額,計14回数,計14金額,計15回数,計15金額, " 
	agstrSql = agstrSql & " 計16回数,計16金額,計17回数,計17金額,計18回数,計18金額,計19回数,計19金額, " 
	agstrSql = agstrSql & " 計20回数,計20金額,計21回数,計21金額,"
	if agintRuikeiFlg = 1 then
		agstrSql = agstrSql & " R計1回数,R計1金額,R計2回数,R計2金額, " 
		agstrSql = agstrSql & " R計3回数,R計3金額,R計4回数,R計4金額,R計5回数,R計5金額,R計6回数,R計6金額, " 
		agstrSql = agstrSql & " R計7回数,R計7金額,R計8回数,R計8金額,R計9回数,R計9金額,R計10回数,R計10金額, " 
		agstrSql = agstrSql & " R計11回数,R計11金額,R計12回数,R計12金額,R計13回数,R計13金額,R計14回数, " 
		agstrSql = agstrSql & " R計14金額,R計15回数,R計15金額,R計16回数,R計16金額,R計17回数,R計17金額, " 
		agstrSql = agstrSql & " R計18回数,R計18金額,R計19回数,R計19金額,R計20回数,R計20金額,R計21回数,R計21金額, " 
	end if
	'agstrSql = agstrSql & " R計21金額,表示区分,総合計表示区分,企業名称,対象期間,対象日FROM,対象日TO, " 
	agstrSql = agstrSql & " 表示区分,総合計表示区分,対象期間,対象日FROM,対象日TO, " 
	agstrSql = agstrSql & " 累計対象日FROM,累計対象日TO,検索条件,累計ﾌﾗｸﾞ " 
	'agstrSql = agstrSql & " ｼﾞｰ企業CD,ｼﾞｰ企業名称 "
	agstrSql = agstrSql & ") " 

	agstrSql = agstrSql & "SELECT DISTINCT '" & SESSION.SessionID & "','" & pNow & "'," 
	agstrSql = agstrSql & "RIGHT('000000000'+CONVERT(VARCHAR," & apstrUriageF & ".企業CD),9)+RIGHT('00000'+CONVERT(VARCHAR," & apstrUriageF & ".店舗CD),5) AS FCKEY,"
	agstrSql = agstrSql & "" & apstrUriageF & ".企業CD," 
	agstrSql = agstrSql & "" & apstrUriageF & ".店舗CD,"
	
	'日指定 & 対象日付FROM～対象日付TOが同じ場合、売上ファイルより天候を抽出
    if (agintJyoken = 3) and (agstrDateF = agstrDateT) then
		agstrSql = agstrSql & "" & apstrUriageF & ".天候,"
 	else
		agstrSql = agstrSql & "0 AS 天候,"
	end if
    
    'M_店舗より抽出
    agstrSql = agstrSql & "M_店舗.店舗名称,M_店舗.席数,M_店舗.坪数,"
				
	'日計を抽出			
	agstrSql = agstrSql & "WA_売上F.総売上," 
	agstrSql = agstrSql & "WA_売上F.割引件数,WA_売上F.割引金額," 
	agstrSql = agstrSql & "WA_売上F.値引件数,WA_売上F.値引金額," 
	agstrSql = agstrSql & "WA_売上F.販促券件数,WA_売上F.販促券金額," 
	agstrSql = agstrSql & "WA_売上F.ｻｰﾋﾞｽ料,WA_売上F.純売上," 
	agstrSql = agstrSql & "WA_売上F.外税対象売上,WA_売上F.内税対象売上,WA_売上F.非課税対象売上," 
	agstrSql = agstrSql & "WA_売上F.消費税,WA_売上F.内税消費税," 
	agstrSql = agstrSql & "WA_売上F.組数,WA_売上F.客数," 
	agstrSql = agstrSql & "WA_売上F.現金売上件数,WA_売上F.現金売上金額," 
	agstrSql = agstrSql & "WA_売上F.ｸﾚｼﾞｯﾄ売上件数,WA_売上F.ｸﾚｼﾞｯﾄ売上金額," 
	agstrSql = agstrSql & "WA_売上F.金券売上件数,WA_売上F.金券売上金額,"	
	agstrSql = agstrSql & "WA_売上F.ｸｰﾎﾟﾝ売上釣銭あり件数,WA_売上F.ｸｰﾎﾟﾝ売上釣銭あり金額," 
	agstrSql = agstrSql & "WA_売上F.ｸｰﾎﾟﾝ売上釣銭なし件数,WA_売上F.ｸｰﾎﾟﾝ売上釣銭なし金額," 
	agstrSql = agstrSql & "WA_売上F.掛売売上件数,WA_売上F.掛売売上金額," 
	agstrSql = agstrSql & "WA_売上F.端数値引件数,WA_売上F.端数値引金額," 
	agstrSql = agstrSql & "WA_売上F.戻し件数,WA_売上F.戻し金額," 
	agstrSql = agstrSql & "WA_売上F.訂正件数,WA_売上F.訂正金額," 
	agstrSql = agstrSql & "WA_売上F.準備金," 
	agstrSql = agstrSql & "WA_売上F.入金件数,WA_売上F.入金金額," 
	agstrSql = agstrSql & "WA_売上F.出金件数,WA_売上F.出金金額," 
	agstrSql = agstrSql & "WA_売上F.返金件数,WA_売上F.返金金額," 
	agstrSql = agstrSql & "WA_売上F.ﾚｼﾞ残高,WA_売上F.銀行入金額," 
	agstrSql = agstrSql & "WA_売上F.釣銭回収額,WA_売上F.過不足," 
	agstrSql = agstrSql & "" & apstrSQL1 & " " 
	agstrSql = agstrSql & "WA_売上F.値引後売上,WA_売上F.合計,WA_売上F.ｸｰﾎﾟﾝ差額,WA_売上F.理論残高,WA_売上F.有効日数," 
	agstrSql = agstrSql & "(CASE WHEN WA_売上予算F.客数予算 IS NULL THEN 0 ELSE WA_売上予算F.客数予算 END) AS 客数予算," 
	agstrSql = agstrSql & "(CASE WHEN WA_売上予算F.売上予算 IS NULL THEN 0 ELSE WA_売上予算F.売上予算 END) AS 売上予算," 
	agstrSql = agstrSql & "(CASE WHEN WB_実働時間F.実労働時間 IS NULL THEN 0 ELSE WB_実働時間F.実労働時間 END) AS 実労働時間,"
	
	'累計を抽出
	if agintRuikeiFlg = 1 then
		agstrSql = agstrSql & "WA_R売上F.R総売上," 
		agstrSql = agstrSql & "WA_R売上F.R割引件数,WA_R売上F.R割引金額," 
		agstrSql = agstrSql & "WA_R売上F.R値引件数,WA_R売上F.R値引金額," 
		agstrSql = agstrSql & "WA_R売上F.R販促券件数,WA_R売上F.R販促券金額," 
		agstrSql = agstrSql & "WA_R売上F.Rｻｰﾋﾞｽ料,WA_R売上F.R純売上," 
		agstrSql = agstrSql & "WA_R売上F.R外税対象売上,WA_R売上F.R内税対象売上,WA_R売上F.R非課税対象売上," 
		agstrSql = agstrSql & "WA_R売上F.R消費税,WA_R売上F.R内税消費税," 
		agstrSql = agstrSql & "WA_R売上F.R組数,WA_R売上F.R客数," 
		agstrSql = agstrSql & "WA_R売上F.R現金売上件数,WA_R売上F.R現金売上金額," 
		agstrSql = agstrSql & "WA_R売上F.Rｸﾚｼﾞｯﾄ売上件数,WA_R売上F.Rｸﾚｼﾞｯﾄ売上金額," 
		agstrSql = agstrSql & "WA_R売上F.R金券売上件数,WA_R売上F.R金券売上金額," 
		agstrSql = agstrSql & "WA_R売上F.Rｸｰﾎﾟﾝ売上釣銭あり件数,WA_R売上F.Rｸｰﾎﾟﾝ売上釣銭あり金額," 
		agstrSql = agstrSql & "WA_R売上F.Rｸｰﾎﾟﾝ売上釣銭なし件数,WA_R売上F.Rｸｰﾎﾟﾝ売上釣銭なし金額," 
		agstrSql = agstrSql & "WA_R売上F.R掛売売上件数,WA_R売上F.R掛売売上金額," 
		agstrSql = agstrSql & "WA_R売上F.R端数値引件数,WA_R売上F.R端数値引金額," 
		agstrSql = agstrSql & "WA_R売上F.R戻し件数,WA_R売上F.R戻し金額," 
		agstrSql = agstrSql & "WA_R売上F.R訂正件数,WA_R売上F.R訂正金額," 
		agstrSql = agstrSql & "WA_R売上F.R準備金," 
		agstrSql = agstrSql & "WA_R売上F.R入金件数,WA_R売上F.R入金金額," 
		agstrSql = agstrSql & "WA_R売上F.R出金件数,WA_R売上F.R出金金額," 
		agstrSql = agstrSql & "WA_R売上F.R返金件数,WA_R売上F.R返金金額," 
		agstrSql = agstrSql & "WA_R売上F.Rﾚｼﾞ残高,WA_R売上F.R銀行入金額," 
		agstrSql = agstrSql & "WA_R売上F.R釣銭回収額,WA_R売上F.R過不足," 
		agstrSql = agstrSql & "" & apstrSQL3 & " " 
		agstrSql = agstrSql & "WA_R売上F.R値引後売上,WA_R売上F.R合計,WA_R売上F.Rｸｰﾎﾟﾝ差額,WA_R売上F.R理論残高,WA_R売上F.R有効日数," 
		agstrSql = agstrSql & "(CASE WHEN WA_R売上予算F.R客数予算 IS NULL THEN 0 ELSE WA_R売上予算F.R客数予算 END) AS R客数予算," 
		agstrSql = agstrSql & "(CASE WHEN WA_R売上予算F.R売上予算 IS NULL THEN 0 ELSE WA_R売上予算F.R売上予算 END) AS R売上予算," 
		agstrSql = agstrSql & "(CASE WHEN WB_R実働時間F.R実労働時間 IS NULL THEN 0 ELSE WB_R実働時間F.R実労働時間 END) AS R実労働時間, "
	end if

	agstrSql = agstrSql & "0,'',0,'',計1回数,計1金額,計2回数,計2金額,計3回数,計3金額 "
	agstrSql = agstrSql & ",計4回数,計4金額,計5回数,計5金額,計6回数,計6金額,計7回数,計7金額 "
	agstrSql = agstrSql & ",計8回数,計8金額,計9回数,計9金額,計10回数,計10金額,計11回数,計11金額 "
	agstrSql = agstrSql & ",計12回数,計12金額,計13回数,計13金額,計14回数,計14金額,計15回数,計15金額 "
	agstrSql = agstrSql & ",計16回数,計16金額,計17回数,計17金額,計18回数,計18金額,計19回数,計19金額 "
	agstrSql = agstrSql & ",計20回数,計20金額,計21回数,計21金額 "
	
	if agintRuikeiFlg = 1 then
		agstrSql = agstrSql & ",R計1回数,R計1金額,R計2回数,R計2金額,R計3回数,R計3金額 "
		agstrSql = agstrSql & ",R計4回数,R計4金額,R計5回数,R計5金額,R計6回数,R計6金額,R計7回数,R計7金額 "
		agstrSql = agstrSql & ",R計8回数,R計8金額,R計9回数,R計9金額,R計10回数,R計10金額,R計11回数,R計11金額 "
		agstrSql = agstrSql & ",R計12回数,R計12金額,R計13回数,R計13金額,R計14回数,R計14金額,R計15回数,R計15金額 "
		agstrSql = agstrSql & ",R計16回数,R計16金額,R計17回数,R計17金額,R計18回数,R計18金額,R計19回数,R計19金額 "
		agstrSql = agstrSql & ",R計20回数,R計20金額,R計21回数,R計21金額 "
	end if
	agstrSql = agstrSql & ",0,0"
	
	'AR2対応追加項目
'	agstrSql = agstrSql & ",'" & apstrSelKigyoNm & "' AS 企業名称 "
	agstrSql = agstrSql & ",'" & agstrHeader & "' AS 対象期間 "
	agstrSql = agstrSql & ",'" & agstrDateF  & "' AS 対象日FROM "
	agstrSql = agstrSql & ",'" & agstrDateT  & "' AS 対象日TO "
	agstrSql = agstrSql & ",'" & agstrRuikeiDateF & "' AS 累計対象日FROM "
	agstrSql = agstrSql & ",'" & agstrRuikeiDateT & "' AS 累計対象日TO "
	agstrSql = agstrSql & ","  & agintJyoken & "  AS 検索条件 "
	agstrSql = agstrSql & ","  & agintRuikeiFlg   & " AS 累計ﾌﾗｸﾞ "

	'FC対応追加項目
'	if trim(apFcOwnerKigyoCd)="" then
'		agstrSql = agstrSql & ",NULL AS ｼﾞｰ企業CD "
'	else
'		agstrSql = agstrSql & ","  & apFcOwnerKigyoCd & " AS ｼﾞｰ企業CD "
'	end if
'	agstrSql = agstrSql & ",'"  & apFcOwnerKigyoNm & "' AS ｼﾞｰ企業名称 "

	'◇ 抽出ファイル ◇
	'売上ファイル
	agstrSql = agstrSql & "FROM " & apstrUriageF & " " 
	agstrSql = agstrSql & "INNER JOIN " & xTenpoMSQL
	agstrSql = agstrSql & "ON " & apstrUriageF & ".企業CD=M_店舗.企業CD " 
	agstrSql = agstrSql & "AND " & apstrUriageF & ".店舗CD=M_店舗.店舗CD "
				
'	if (agintJyoken = 3) then
'		agstrSql = agstrSql & _
'			"AND A_日別売上F.売上日 >= case when M_店舗.開店日 is null then '9999/99/99' else M_店舗.開店日 end " & _
'			"AND A_日別売上F.売上日 <= case when M_店舗.閉店日 is null then '9999/99/99' else M_店舗.閉店日 end "
'	end if
    
    '----- 日計 -----
    '売上ファイル
    agstrSql = agstrSql & "INNER JOIN " 
	agstrSql = agstrSql & "(SELECT " & apstrUriageF & ".企業CD," 
	agstrSql = agstrSql & "" & apstrUriageF & ".店舗CD,"
				
	'日指定 & 対象日付FROM～対象日付TOが同じ場合、売上ファイルより天候を抽出
'    if (agintJyoken = 3) and (agstrDateF = agstrDateT) then
'		agstrSql = agstrSql & "" & apstrUriageF & ".天候,"
'	else
'		agstrSql = agstrSql & "0 AS 天候,"
'    end if
	if (agintJyoken = 3) and (agstrDateF = agstrDateT) then
		agstrSql = agstrSql & "" & apstrUriageF & ".売上日,"
	end if
				
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".総売上) AS 総売上," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".割引件数) AS 割引件数," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".割引金額) AS 割引金額," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".値引件数) AS 値引件数," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".値引金額) AS 値引金額," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".販促券件数) AS 販促券件数," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".販促券金額) AS 販促券金額," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".ｻｰﾋﾞｽ料) AS ｻｰﾋﾞｽ料," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".純売上) AS 純売上," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".外税対象売上) AS 外税対象売上," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".内税対象売上) AS 内税対象売上," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".非課税対象売上) AS 非課税対象売上," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".消費税) AS 消費税," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".内税消費税) AS 内税消費税," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".組数) AS 組数," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".客数) AS 客数," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".現金売上件数) AS 現金売上件数," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".現金売上金額) AS 現金売上金額," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".ｸﾚｼﾞｯﾄ売上件数) AS ｸﾚｼﾞｯﾄ売上件数," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".ｸﾚｼﾞｯﾄ売上金額) AS ｸﾚｼﾞｯﾄ売上金額," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".金券売上件数) AS 金券売上件数," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".金券売上金額) AS 金券売上金額," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".ｸｰﾎﾟﾝ売上釣銭あり件数) AS ｸｰﾎﾟﾝ売上釣銭あり件数," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".ｸｰﾎﾟﾝ売上釣銭あり金額) AS ｸｰﾎﾟﾝ売上釣銭あり金額," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".ｸｰﾎﾟﾝ売上釣銭なし件数) AS ｸｰﾎﾟﾝ売上釣銭なし件数," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".ｸｰﾎﾟﾝ売上釣銭なし金額) AS ｸｰﾎﾟﾝ売上釣銭なし金額," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".掛売売上件数) AS 掛売売上件数," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".掛売売上金額) AS 掛売売上金額," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".端数値引件数) AS 端数値引件数," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".端数値引金額) AS 端数値引金額," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".戻し件数) AS 戻し件数," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".戻し金額) AS 戻し金額," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".訂正件数) AS 訂正件数," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".訂正金額) AS 訂正金額," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".準備金) AS 準備金," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".入金件数) AS 入金件数," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".入金金額) AS 入金金額," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".出金件数) AS 出金件数," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".出金金額) AS 出金金額," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".返金件数) AS 返金件数," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".返金金額) AS 返金金額," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".ﾚｼﾞ残高) AS ﾚｼﾞ残高," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".銀行入金額) AS 銀行入金額," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".釣銭回収額) AS 釣銭回収額," 
	agstrSql = agstrSql & "SUM(" & apstrUriageF & ".過不足) AS 過不足," 
	agstrSql = agstrSql & "" & apstrSQL2 & " " 
	agstrSql = agstrSql & "(CASE WHEN " & apintHasuuKbn & " = 0 " 
	agstrSql = agstrSql & "THEN SUM([総売上]-[割引金額]-[値引金額]-[販促券金額]) " 
	agstrSql = agstrSql & "ELSE SUM([総売上]-[割引金額]-[値引金額]-[販促券金額]-[端数値引金額]) END) AS 値引後売上," 
	agstrSql = agstrSql & "(CASE WHEN " & apintHasuuKbn & " = 0 " 
	agstrSql = agstrSql & "THEN SUM([純売上]+[消費税]) " 
	agstrSql = agstrSql & "ELSE SUM([純売上]+[消費税]-[端数値引金額]) END) AS 合計," 
'	agstrSql = agstrSql & "(CASE WHEN " & apintHasuuKbn & " = 0 " 
'	agstrSql = agstrSql & "THEN SUM([純売上]+[消費税]-[現金売上金額]-[ｸﾚｼﾞｯﾄ売上金額]-[金券売上金額]-[ｸｰﾎﾟﾝ売上釣銭あり金額]-[ｸｰﾎﾟﾝ売上釣銭なし金額]-[掛売売上金額]-[端数値引金額]) " 
'	agstrSql = agstrSql & "ELSE SUM([純売上]+[消費税]-[現金売上金額]-[ｸﾚｼﾞｯﾄ売上金額]-[金券売上金額]-[ｸｰﾎﾟﾝ売上釣銭あり金額]-[ｸｰﾎﾟﾝ売上釣銭なし金額]-[掛売売上金額]) END) AS ｸｰﾎﾟﾝ差額," 
	agstrSql = agstrSql & "0 AS ｸｰﾎﾟﾝ差額," 
	agstrSql = agstrSql & "SUM([準備金]+[現金売上金額]+[入金金額]-[出金金額]-[返金金額]) AS 理論残高,"
	
	if (agintJyoken = 3) then
	'日指定
		agstrSql = agstrSql & "COUNT(" & apstrUriageF & ".企業CD) AS 有効日数 "
	else
	'月・年指定
		agstrSql = agstrSql & "SUM(" & apstrUriageF & ".売上件数) AS 有効日数 "
	end if
				
	agstrSql = agstrSql & ",SUM(CASE WHEN 計1回数 IS NULL THEN 0 ELSE 計1回数 END) AS 計1回数"
	agstrSql = agstrSql & ",SUM(CASE WHEN 計2回数 IS NULL THEN 0 ELSE 計2回数 END) AS 計2回数"
	agstrSql = agstrSql & ",SUM(CASE WHEN 計3回数 IS NULL THEN 0 ELSE 計3回数 END) AS 計3回数"
	agstrSql = agstrSql & ",SUM(CASE WHEN 計4回数 IS NULL THEN 0 ELSE 計4回数 END) AS 計4回数"
	agstrSql = agstrSql & ",SUM(CASE WHEN 計5回数 IS NULL THEN 0 ELSE 計5回数 END) AS 計5回数"
	agstrSql = agstrSql & ",SUM(CASE WHEN 計6回数 IS NULL THEN 0 ELSE 計6回数 END) AS 計6回数"
	agstrSql = agstrSql & ",SUM(CASE WHEN 計7回数 IS NULL THEN 0 ELSE 計7回数 END) AS 計7回数"
	agstrSql = agstrSql & ",SUM(CASE WHEN 計8回数 IS NULL THEN 0 ELSE 計8回数 END) AS 計8回数"
	agstrSql = agstrSql & ",SUM(CASE WHEN 計9回数 IS NULL THEN 0 ELSE 計9回数 END) AS 計9回数"
	agstrSql = agstrSql & ",SUM(CASE WHEN 計10回数 IS NULL THEN 0 ELSE 計10回数 END) AS 計10回数"
	agstrSql = agstrSql & ",SUM(CASE WHEN 計11回数 IS NULL THEN 0 ELSE 計11回数 END) AS 計11回数"
	agstrSql = agstrSql & ",SUM(CASE WHEN 計12回数 IS NULL THEN 0 ELSE 計12回数 END) AS 計12回数"
	agstrSql = agstrSql & ",SUM(CASE WHEN 計13回数 IS NULL THEN 0 ELSE 計13回数 END) AS 計13回数"
	agstrSql = agstrSql & ",SUM(CASE WHEN 計14回数 IS NULL THEN 0 ELSE 計14回数 END) AS 計14回数"
	agstrSql = agstrSql & ",SUM(CASE WHEN 計15回数 IS NULL THEN 0 ELSE 計15回数 END) AS 計15回数"
	agstrSql = agstrSql & ",SUM(CASE WHEN 計16回数 IS NULL THEN 0 ELSE 計16回数 END) AS 計16回数"
	agstrSql = agstrSql & ",SUM(CASE WHEN 計17回数 IS NULL THEN 0 ELSE 計17回数 END) AS 計17回数"
	agstrSql = agstrSql & ",SUM(CASE WHEN 計18回数 IS NULL THEN 0 ELSE 計18回数 END) AS 計18回数"
	agstrSql = agstrSql & ",SUM(CASE WHEN 計19回数 IS NULL THEN 0 ELSE 計19回数 END) AS 計19回数"
	agstrSql = agstrSql & ",SUM(CASE WHEN 計20回数 IS NULL THEN 0 ELSE 計20回数 END) AS 計20回数"
	agstrSql = agstrSql & ",SUM(CASE WHEN 計21回数 IS NULL THEN 0 ELSE 計21回数 END) AS 計21回数"
	agstrSql = agstrSql & ",SUM(CASE WHEN 計1金額 IS NULL THEN 0 ELSE 計1金額 END) AS 計1金額"
	agstrSql = agstrSql & ",SUM(CASE WHEN 計2金額 IS NULL THEN 0 ELSE 計2金額 END) AS 計2金額"
	agstrSql = agstrSql & ",SUM(CASE WHEN 計3金額 IS NULL THEN 0 ELSE 計3金額 END) AS 計3金額"
	agstrSql = agstrSql & ",SUM(CASE WHEN 計4金額 IS NULL THEN 0 ELSE 計4金額 END) AS 計4金額"
	agstrSql = agstrSql & ",SUM(CASE WHEN 計5金額 IS NULL THEN 0 ELSE 計5金額 END) AS 計5金額"
	agstrSql = agstrSql & ",SUM(CASE WHEN 計6金額 IS NULL THEN 0 ELSE 計6金額 END) AS 計6金額"
	agstrSql = agstrSql & ",SUM(CASE WHEN 計7金額 IS NULL THEN 0 ELSE 計7金額 END) AS 計7金額"
	agstrSql = agstrSql & ",SUM(CASE WHEN 計8金額 IS NULL THEN 0 ELSE 計8金額 END) AS 計8金額"
	agstrSql = agstrSql & ",SUM(CASE WHEN 計9金額 IS NULL THEN 0 ELSE 計9金額 END) AS 計9金額"
	agstrSql = agstrSql & ",SUM(CASE WHEN 計10金額 IS NULL THEN 0 ELSE 計10金額 END) AS 計10金額"
	agstrSql = agstrSql & ",SUM(CASE WHEN 計11金額 IS NULL THEN 0 ELSE 計11金額 END) AS 計11金額"
	agstrSql = agstrSql & ",SUM(CASE WHEN 計12金額 IS NULL THEN 0 ELSE 計12金額 END) AS 計12金額"
	agstrSql = agstrSql & ",SUM(CASE WHEN 計13金額 IS NULL THEN 0 ELSE 計13金額 END) AS 計13金額"
	agstrSql = agstrSql & ",SUM(CASE WHEN 計14金額 IS NULL THEN 0 ELSE 計14金額 END) AS 計14金額"
	agstrSql = agstrSql & ",SUM(CASE WHEN 計15金額 IS NULL THEN 0 ELSE 計15金額 END) AS 計15金額"
	agstrSql = agstrSql & ",SUM(CASE WHEN 計16金額 IS NULL THEN 0 ELSE 計16金額 END) AS 計16金額"
	agstrSql = agstrSql & ",SUM(CASE WHEN 計17金額 IS NULL THEN 0 ELSE 計17金額 END) AS 計17金額"
	agstrSql = agstrSql & ",SUM(CASE WHEN 計18金額 IS NULL THEN 0 ELSE 計18金額 END) AS 計18金額"
	agstrSql = agstrSql & ",SUM(CASE WHEN 計19金額 IS NULL THEN 0 ELSE 計19金額 END) AS 計19金額"
	agstrSql = agstrSql & ",SUM(CASE WHEN 計20金額 IS NULL THEN 0 ELSE 計20金額 END) AS 計20金額 "
	agstrSql = agstrSql & ",SUM(CASE WHEN 計21金額 IS NULL THEN 0 ELSE 計21金額 END) AS 計21金額 "

	agstrSql = agstrSql & "FROM " & apstrUriageF & " " 
	agstrSql = agstrSql & "LEFT JOIN " & apstrUriageMF & " " 
	agstrSql = agstrSql & "ON " & apstrUriageF & ".企業CD = " & apstrUriageMF & ".企業CD " 
	agstrSql = agstrSql & "AND " & apstrUriageF & ".店舗CD = " & apstrUriageMF & ".店舗CD " 

	if cint(agintJyoken) = 3 then
		agstrSql = agstrSql & "AND " & apstrUriageF & ".売上日 = " & apstrUriageMF & ".売上日 " 
	else	
		agstrSql = agstrSql & "AND " & apstrUriageF & ".売上年月 = " & apstrUriageMF & ".売上年月 " 
	end if

	agstrSql = agstrSql & "INNER JOIN " & xTenpoMSQL
	agstrSql = agstrSql & "ON " & apstrUriageF & ".企業CD=M_店舗.企業CD " 
	agstrSql = agstrSql & "AND " & apstrUriageF & ".店舗CD=M_店舗.店舗CD "

'	if agintJyoken = 3 then
'		agstrSql = agstrSql & _
'		"AND A_日別売上F.売上日 >= case when M_店舗.開店日 is null then '9999/99/99' else M_店舗.開店日 end " & _
'		"AND A_日別売上F.売上日 <= case when M_店舗.閉店日 is null then '9999/99/99' else M_店舗.閉店日 end "
'	end if
		
	agstrSql = agstrSql & "WHERE " & apstrUriageF & ".企業CD=" & aplngSelKigyoCd & " " 
'	agstrSql = agstrSql & "AND " & apstrUriageF & ".店舗CD IN (" & agstrMeisaiData & ") " 
	If Not apblnFlgTenpoNoSel Then
		agstrSql = agstrSql & "AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR," & apstrUriageF & ".企業CD),8) "
		agstrSql = agstrSql & "+RIGHT('000' + CONVERT(VARCHAR," & apstrUriageF & ".店舗CD),4)) "
		agstrSql = agstrSql & "IN (" & agstrMeisaiData & ") " 
	End If
	
	agstrSql = agstrSql & apstrWhereDateU & " " 
	agstrSql = agstrSql & "GROUP BY " & apstrUriageF & ".企業CD," & apstrUriageF & ".店舗CD "

	'日指定 & 対象日付FROM～対象日付TOが同じ場合、売上ファイルより天候を抽出
	if (agintJyoken = 3) and (agstrDateF = agstrDateT) then
		'agstrSql = agstrSql & "," & apstrUriageF & ".天候) "
		agstrSql = agstrSql & "," & apstrUriageF & ".売上日) "
	else
		agstrSql = agstrSql & ")"
	end if
				
	agstrSql = agstrSql & "AS WA_売上F " 
	agstrSql = agstrSql & "ON " & apstrUriageF & ".企業CD=WA_売上F.企業CD " 
	agstrSql = agstrSql & "AND " & apstrUriageF & ".店舗CD=WA_売上F.店舗CD "

	'日指定 & 対象日付FROM～対象日付TOが同じ場合、売上ファイルより天候を抽出
	if (agintJyoken = 3) and (agstrDateF = agstrDateT) then
		'agstrSql = agstrSql & "AND " & apstrUriageF & ".天候=WA_売上F.天候 "
		agstrSql = agstrSql & "AND " & apstrUriageF & ".売上日=WA_売上F.売上日 "
	end if
	
    '売上予算ファイル
    agstrSql = agstrSql & "LEFT JOIN " 
    agstrSql = agstrSql & "(SELECT " & apstrYosanF & ".企業CD," 
    agstrSql = agstrSql & "" & apstrYosanF & ".店舗CD," 
    agstrSql = agstrSql & " SUM(" & apstrYosanF & ".客数) AS 客数予算," 
    agstrSql = agstrSql & " SUM(" & apstrYosanF & ".金額) AS 売上予算 " 
    agstrSql = agstrSql & " FROM " & apstrYosanF & " "

'	if agintJyoken = 3 then
'		agstrSql = agstrSql & "Inner Join " & _
'			"M_店舗 " & _
'			"On A_日別売上予算F.企業CD=M_店舗.企業CD " & _
'			"And A_日別売上予算F.店舗CD=M_店舗.店舗CD " & _
'			"AND A_日別売上予算F.売上日 >= case when M_店舗.開店日 is null then '9999/99/99' else M_店舗.開店日 end " & _
'			"AND A_日別売上予算F.売上日 <= case when M_店舗.閉店日 is null then '9999/99/99' else M_店舗.閉店日 end "
'	end if			

	agstrSql = agstrSql & "WHERE " & apstrYosanF & ".企業CD=" & aplngSelKigyoCd & " " 
'	agstrSql = agstrSql & "AND " & apstrYosanF & ".店舗CD IN (" & agstrMeisaiData & ") " 
	If Not apblnFlgTenpoNoSel Then
		agstrSql = agstrSql & "AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR," & apstrYosanF & ".企業CD),8) "
		agstrSql = agstrSql & "+RIGHT('000' + CONVERT(VARCHAR," & apstrYosanF & ".店舗CD),4)) "
		agstrSql = agstrSql & "IN (" & agstrMeisaiData & ") " 
	End If

	agstrSql = agstrSql & "" & apstrWhereDateY & " " 
	agstrSql = agstrSql & "GROUP BY " & apstrYosanF & ".企業CD," & apstrYosanF & ".店舗CD) " 
	agstrSql = agstrSql & "AS WA_売上予算F " 
	agstrSql = agstrSql & "ON " & apstrUriageF & ".企業CD=WA_売上予算F.企業CD AND " & apstrUriageF & ".店舗CD=WA_売上予算F.店舗CD "
    
    '実働時間ファイル
    agstrSql = agstrSql & "LEFT JOIN " 
    agstrSql = agstrSql & "(SELECT " & apstrJitudoF & ".企業CD," 
    agstrSql = agstrSql & "" & apstrJitudoF & ".店舗CD," 
    agstrSql = agstrSql & " SUM(" & apstrJitudoF & ".実労働時間) AS 実労働時間 " 
    agstrSql = agstrSql & " FROM " & apstrJitudoF & " "

	if agintJyoken = 3 then
		agstrSql = agstrSql & "INNER JOIN " 
		agstrSql = agstrSql & "M_店舗 " 
		agstrSql = agstrSql & "ON VA_日別実働時間.企業CD=M_店舗.企業CD " 
		agstrSql = agstrSql & "AND VA_日別実働時間.店舗CD=M_店舗.店舗CD " 
'			"AND VA_日別実働時間.年月日 >= case when M_店舗.開店日 is null then '9999/99/99' else M_店舗.開店日 end " & _
'			"AND VA_日別実働時間.年月日 <= case when M_店舗.閉店日 is null then '9999/99/99' else M_店舗.閉店日 end "
	end if		

	agstrSql = agstrSql & "WHERE " & apstrJitudoF & ".企業CD=" & aplngSelKigyoCd & " " 
'	agstrSql = agstrSql & "AND " & apstrJitudoF & ".店舗CD IN (" & agstrMeisaiData & ") "
	If Not apblnFlgTenpoNoSel Then
		agstrSql = agstrSql & "AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR," & apstrJitudoF & ".企業CD),8) "
		agstrSql = agstrSql & "+RIGHT('000' + CONVERT(VARCHAR," & apstrJitudoF & ".店舗CD),4)) "
		agstrSql = agstrSql & "IN (" & agstrMeisaiData & ") " 
	End If

	agstrSql = agstrSql & "" & apstrWhereDateJ & " " 
	agstrSql = agstrSql & "GROUP BY " & apstrJitudoF & ".企業CD," & apstrJitudoF & ".店舗CD) " 
	agstrSql = agstrSql & "AS WB_実働時間F " 
	agstrSql = agstrSql & "ON " & apstrUriageF & ".企業CD=WB_実働時間F.企業CD " 
	agstrSql = agstrSql & "AND " & apstrUriageF & ".店舗CD=WB_実働時間F.店舗CD "
	
	'----- 累計 -----
	'売上ファイル
	if agintRuikeiFlg = 1 then
		agstrSql = agstrSql & "LEFT JOIN " 
		agstrSql = agstrSql & "(SELECT " & apstrUriageF & ".企業CD," 
		agstrSql = agstrSql & "" & apstrUriageF & ".店舗CD," 
		agstrSql = agstrSql & "SUM(" & apstrUriageF & ".総売上) AS R総売上," 
		agstrSql = agstrSql & "SUM(" & apstrUriageF & ".割引件数) AS R割引件数," 
		agstrSql = agstrSql & "SUM(" & apstrUriageF & ".割引金額) AS R割引金額," 
		agstrSql = agstrSql & "SUM(" & apstrUriageF & ".値引件数) AS R値引件数," 
		agstrSql = agstrSql & "SUM(" & apstrUriageF & ".値引金額) AS R値引金額," 
		agstrSql = agstrSql & "SUM(" & apstrUriageF & ".販促券件数) AS R販促券件数," 
		agstrSql = agstrSql & "SUM(" & apstrUriageF & ".販促券金額) AS R販促券金額," 
		agstrSql = agstrSql & "SUM(" & apstrUriageF & ".ｻｰﾋﾞｽ料) AS Rｻｰﾋﾞｽ料," 
		agstrSql = agstrSql & "SUM(" & apstrUriageF & ".純売上) AS R純売上," 
		agstrSql = agstrSql & "SUM(" & apstrUriageF & ".外税対象売上) AS R外税対象売上," 
		agstrSql = agstrSql & "SUM(" & apstrUriageF & ".内税対象売上) AS R内税対象売上," 
		agstrSql = agstrSql & "SUM(" & apstrUriageF & ".非課税対象売上) AS R非課税対象売上," 
		agstrSql = agstrSql & "SUM(" & apstrUriageF & ".消費税) AS R消費税," 
		agstrSql = agstrSql & "SUM(" & apstrUriageF & ".内税消費税) AS R内税消費税," 
		agstrSql = agstrSql & "SUM(" & apstrUriageF & ".組数) AS R組数," 
		agstrSql = agstrSql & "SUM(" & apstrUriageF & ".客数) AS R客数," 
		agstrSql = agstrSql & "SUM(" & apstrUriageF & ".現金売上件数) AS R現金売上件数," 
		agstrSql = agstrSql & "SUM(" & apstrUriageF & ".現金売上金額) AS R現金売上金額," 
		agstrSql = agstrSql & "SUM(" & apstrUriageF & ".ｸﾚｼﾞｯﾄ売上件数) AS Rｸﾚｼﾞｯﾄ売上件数," 
		agstrSql = agstrSql & "SUM(" & apstrUriageF & ".ｸﾚｼﾞｯﾄ売上金額) AS Rｸﾚｼﾞｯﾄ売上金額," 
		agstrSql = agstrSql & "SUM(" & apstrUriageF & ".金券売上件数) AS R金券売上件数," 
		agstrSql = agstrSql & "SUM(" & apstrUriageF & ".金券売上金額) AS R金券売上金額," 
		agstrSql = agstrSql & "SUM(" & apstrUriageF & ".ｸｰﾎﾟﾝ売上釣銭あり件数) AS Rｸｰﾎﾟﾝ売上釣銭あり件数," 
		agstrSql = agstrSql & "SUM(" & apstrUriageF & ".ｸｰﾎﾟﾝ売上釣銭あり金額) AS Rｸｰﾎﾟﾝ売上釣銭あり金額," 
		agstrSql = agstrSql & "SUM(" & apstrUriageF & ".ｸｰﾎﾟﾝ売上釣銭なし件数) AS Rｸｰﾎﾟﾝ売上釣銭なし件数," 
		agstrSql = agstrSql & "SUM(" & apstrUriageF & ".ｸｰﾎﾟﾝ売上釣銭なし金額) AS Rｸｰﾎﾟﾝ売上釣銭なし金額," 
		agstrSql = agstrSql & "SUM(" & apstrUriageF & ".掛売売上件数) AS R掛売売上件数," 
		agstrSql = agstrSql & "SUM(" & apstrUriageF & ".掛売売上金額) AS R掛売売上金額," 
		agstrSql = agstrSql & "SUM(" & apstrUriageF & ".端数値引件数) AS R端数値引件数," 
		agstrSql = agstrSql & "SUM(" & apstrUriageF & ".端数値引金額) AS R端数値引金額," 
		agstrSql = agstrSql & "SUM(" & apstrUriageF & ".戻し件数) AS R戻し件数," 
		agstrSql = agstrSql & "SUM(" & apstrUriageF & ".戻し金額) AS R戻し金額," 
		agstrSql = agstrSql & "SUM(" & apstrUriageF & ".訂正件数) AS R訂正件数," 
		agstrSql = agstrSql & "SUM(" & apstrUriageF & ".訂正金額) AS R訂正金額," 
		agstrSql = agstrSql & "SUM(" & apstrUriageF & ".準備金) AS R準備金," 
		agstrSql = agstrSql & "SUM(" & apstrUriageF & ".入金件数) AS R入金件数," 
		agstrSql = agstrSql & "SUM(" & apstrUriageF & ".入金金額) AS R入金金額," 
		agstrSql = agstrSql & "SUM(" & apstrUriageF & ".出金件数) AS R出金件数," 
		agstrSql = agstrSql & "SUM(" & apstrUriageF & ".出金金額) AS R出金金額," 
		agstrSql = agstrSql & "SUM(" & apstrUriageF & ".返金件数) AS R返金件数," 
		agstrSql = agstrSql & "SUM(" & apstrUriageF & ".返金金額) AS R返金金額," 
		agstrSql = agstrSql & "SUM(" & apstrUriageF & ".ﾚｼﾞ残高) AS Rﾚｼﾞ残高," 
		agstrSql = agstrSql & "SUM(" & apstrUriageF & ".銀行入金額) AS R銀行入金額," 
		agstrSql = agstrSql & "SUM(" & apstrUriageF & ".釣銭回収額) AS R釣銭回収額," 
		agstrSql = agstrSql & "SUM(" & apstrUriageF & ".過不足) AS R過不足," 
		agstrSql = agstrSql & "(CASE WHEN " & apintHasuuKbn & " = 0 " 
		agstrSql = agstrSql & "THEN SUM([総売上]-[割引金額]-[値引金額]-[販促券金額]) " 
		agstrSql = agstrSql & "ELSE SUM([総売上]-[割引金額]-[値引金額]-[販促券金額]-[端数値引金額]) END) AS R値引後売上," 
		agstrSql = agstrSql & "(CASE WHEN " & apintHasuuKbn & " = 0 " 
		agstrSql = agstrSql & "THEN SUM([純売上]+[消費税]) " 
		agstrSql = agstrSql & "ELSE SUM([純売上]+[消費税]-[端数値引金額]) END) AS R合計," 
	'    agstrSql = agstrSql & "(CASE WHEN " & apintHasuuKbn & " = 0 " 
	'    agstrSql = agstrSql & "THEN SUM([純売上]+[消費税]-[現金売上金額]-[ｸﾚｼﾞｯﾄ売上金額]-[金券売上金額]-[ｸｰﾎﾟﾝ売上釣銭あり金額]-[ｸｰﾎﾟﾝ売上釣銭なし金額]-[掛売売上金額]-[端数値引金額]) " 
	'    agstrSql = agstrSql & "ELSE SUM([純売上]+[消費税]-[現金売上金額]-[ｸﾚｼﾞｯﾄ売上金額]-[金券売上金額]-[ｸｰﾎﾟﾝ売上釣銭あり金額]-[ｸｰﾎﾟﾝ売上釣銭なし金額]-[掛売売上金額]) END) AS Rｸｰﾎﾟﾝ差額," 
	    agstrSql = agstrSql & "0 AS Rｸｰﾎﾟﾝ差額," 
	    agstrSql = agstrSql & "SUM([準備金]+[現金売上金額]+[入金金額]-[出金金額]-[返金金額]) AS R理論残高,"
				
		if (agintJyoken = 3) then
		'日指定
			agstrSql = agstrSql & "SUM(" & apstrUriageF & ".仕入準備金) AS R仕入準備金," 
			agstrSql = agstrSql & "SUM(" & apstrUriageF & ".仕入金) AS R仕入金," 
			agstrSql = agstrSql & "SUM(" & apstrUriageF & ".繰越準備金) AS R繰越準備金," 
			agstrSql = agstrSql & "SUM(" & apstrUriageF & ".入金後過不足) AS R入金後過不足," 
			agstrSql = agstrSql & "COUNT(" & apstrUriageF & ".企業CD) AS R有効日数 "
		else
		'月・年指定
			agstrSql = agstrSql & "SUM(" & apstrUriageF & ".売上件数) AS R有効日数 "
		end if
				
		agstrSql = agstrSql & ",SUM(CASE WHEN 計1回数 IS NULL THEN 0 ELSE 計1回数 END) AS R計1回数"
		agstrSql = agstrSql & ",SUM(CASE WHEN 計2回数 IS NULL THEN 0 ELSE 計2回数 END) AS R計2回数"
		agstrSql = agstrSql & ",SUM(CASE WHEN 計3回数 IS NULL THEN 0 ELSE 計3回数 END) AS R計3回数"
		agstrSql = agstrSql & ",SUM(CASE WHEN 計4回数 IS NULL THEN 0 ELSE 計4回数 END) AS R計4回数"
		agstrSql = agstrSql & ",SUM(CASE WHEN 計5回数 IS NULL THEN 0 ELSE 計5回数 END) AS R計5回数"
		agstrSql = agstrSql & ",SUM(CASE WHEN 計6回数 IS NULL THEN 0 ELSE 計6回数 END) AS R計6回数"
		agstrSql = agstrSql & ",SUM(CASE WHEN 計7回数 IS NULL THEN 0 ELSE 計7回数 END) AS R計7回数"
		agstrSql = agstrSql & ",SUM(CASE WHEN 計8回数 IS NULL THEN 0 ELSE 計8回数 END) AS R計8回数"
		agstrSql = agstrSql & ",SUM(CASE WHEN 計9回数 IS NULL THEN 0 ELSE 計9回数 END) AS R計9回数"
		agstrSql = agstrSql & ",SUM(CASE WHEN 計10回数 IS NULL THEN 0 ELSE 計10回数 END) AS R計10回数"
		agstrSql = agstrSql & ",SUM(CASE WHEN 計11回数 IS NULL THEN 0 ELSE 計11回数 END) AS R計11回数"
		agstrSql = agstrSql & ",SUM(CASE WHEN 計12回数 IS NULL THEN 0 ELSE 計12回数 END) AS R計12回数"
		agstrSql = agstrSql & ",SUM(CASE WHEN 計13回数 IS NULL THEN 0 ELSE 計13回数 END) AS R計13回数"
		agstrSql = agstrSql & ",SUM(CASE WHEN 計14回数 IS NULL THEN 0 ELSE 計14回数 END) AS R計14回数"
		agstrSql = agstrSql & ",SUM(CASE WHEN 計15回数 IS NULL THEN 0 ELSE 計15回数 END) AS R計15回数"
		agstrSql = agstrSql & ",SUM(CASE WHEN 計16回数 IS NULL THEN 0 ELSE 計16回数 END) AS R計16回数"
		agstrSql = agstrSql & ",SUM(CASE WHEN 計17回数 IS NULL THEN 0 ELSE 計17回数 END) AS R計17回数"
		agstrSql = agstrSql & ",SUM(CASE WHEN 計18回数 IS NULL THEN 0 ELSE 計18回数 END) AS R計18回数"
		agstrSql = agstrSql & ",SUM(CASE WHEN 計19回数 IS NULL THEN 0 ELSE 計19回数 END) AS R計19回数"
		agstrSql = agstrSql & ",SUM(CASE WHEN 計20回数 IS NULL THEN 0 ELSE 計20回数 END) AS R計20回数"
		agstrSql = agstrSql & ",SUM(CASE WHEN 計21回数 IS NULL THEN 0 ELSE 計21回数 END) AS R計21回数"
		agstrSql = agstrSql & ",SUM(CASE WHEN 計1金額 IS NULL THEN 0 ELSE 計1金額 END) AS R計1金額"
		agstrSql = agstrSql & ",SUM(CASE WHEN 計2金額 IS NULL THEN 0 ELSE 計2金額 END) AS R計2金額"
		agstrSql = agstrSql & ",SUM(CASE WHEN 計3金額 IS NULL THEN 0 ELSE 計3金額 END) AS R計3金額"
		agstrSql = agstrSql & ",SUM(CASE WHEN 計4金額 IS NULL THEN 0 ELSE 計4金額 END) AS R計4金額"
		agstrSql = agstrSql & ",SUM(CASE WHEN 計5金額 IS NULL THEN 0 ELSE 計5金額 END) AS R計5金額"
		agstrSql = agstrSql & ",SUM(CASE WHEN 計6金額 IS NULL THEN 0 ELSE 計6金額 END) AS R計6金額"
		agstrSql = agstrSql & ",SUM(CASE WHEN 計7金額 IS NULL THEN 0 ELSE 計7金額 END) AS R計7金額"
		agstrSql = agstrSql & ",SUM(CASE WHEN 計8金額 IS NULL THEN 0 ELSE 計8金額 END) AS R計8金額"
		agstrSql = agstrSql & ",SUM(CASE WHEN 計9金額 IS NULL THEN 0 ELSE 計9金額 END) AS R計9金額"
		agstrSql = agstrSql & ",SUM(CASE WHEN 計10金額 IS NULL THEN 0 ELSE 計10金額 END) AS R計10金額"
		agstrSql = agstrSql & ",SUM(CASE WHEN 計11金額 IS NULL THEN 0 ELSE 計11金額 END) AS R計11金額"
		agstrSql = agstrSql & ",SUM(CASE WHEN 計12金額 IS NULL THEN 0 ELSE 計12金額 END) AS R計12金額"
		agstrSql = agstrSql & ",SUM(CASE WHEN 計13金額 IS NULL THEN 0 ELSE 計13金額 END) AS R計13金額"
		agstrSql = agstrSql & ",SUM(CASE WHEN 計14金額 IS NULL THEN 0 ELSE 計14金額 END) AS R計14金額"
		agstrSql = agstrSql & ",SUM(CASE WHEN 計15金額 IS NULL THEN 0 ELSE 計15金額 END) AS R計15金額"
		agstrSql = agstrSql & ",SUM(CASE WHEN 計16金額 IS NULL THEN 0 ELSE 計16金額 END) AS R計16金額"
		agstrSql = agstrSql & ",SUM(CASE WHEN 計17金額 IS NULL THEN 0 ELSE 計17金額 END) AS R計17金額"
		agstrSql = agstrSql & ",SUM(CASE WHEN 計18金額 IS NULL THEN 0 ELSE 計18金額 END) AS R計18金額"
		agstrSql = agstrSql & ",SUM(CASE WHEN 計19金額 IS NULL THEN 0 ELSE 計19金額 END) AS R計19金額"
		agstrSql = agstrSql & ",SUM(CASE WHEN 計20金額 IS NULL THEN 0 ELSE 計20金額 END) AS R計20金額 "
		agstrSql = agstrSql & ",SUM(CASE WHEN 計21金額 IS NULL THEN 0 ELSE 計21金額 END) AS R計21金額 "
	
					
		agstrSql = agstrSql & "FROM " & apstrUriageF & " " 
		agstrSql = agstrSql & "LEFT JOIN " & apstrUriageMF & " "
		agstrSql = agstrSql & "ON " & apstrUriageF & ".企業CD = " & apstrUriageMF & ".企業CD "  
		agstrSql = agstrSql & "AND " & apstrUriageF & ".店舗CD = " & apstrUriageMF & ".店舗CD " 

		if cint(agintJyoken) = 3 then
			agstrSql = agstrSql & "AND " & apstrUriageF & ".売上日 = " & apstrUriageMF & ".売上日 " 
		else	
			agstrSql = agstrSql & "AND " & apstrUriageF & ".売上年月 = " & apstrUriageMF & ".売上年月 " 
		end if

		if agintJyoken = 3 then
			agstrSql = agstrSql & "INNER JOIN " & xTenpoMSQL
			agstrSql = agstrSql & "ON A_日別売上F.企業CD=M_店舗.企業CD " 
			agstrSql = agstrSql & "AND A_日別売上F.店舗CD=M_店舗.店舗CD " 
	'			"AND A_日別売上F.売上日 >= case when M_店舗.開店日 is null then '9999/99/99' else M_店舗.開店日 end " & _
	'			"AND A_日別売上F.売上日 <= case when M_店舗.閉店日 is null then '9999/99/99' else M_店舗.閉店日 end "
		end if			

		agstrSql = agstrSql & "WHERE " & apstrUriageF & ".企業CD=" & aplngSelKigyoCd & " " 
	'	agstrSql = agstrSql & "AND " & apstrUriageF & ".店舗CD IN (" & agstrMeisaiData & ") " 
		If Not apblnFlgTenpoNoSel Then
			agstrSql = agstrSql & "AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR," & apstrUriageF & ".企業CD),8) "
			agstrSql = agstrSql & "+RIGHT('000' + CONVERT(VARCHAR," & apstrUriageF & ".店舗CD),4)) "
			agstrSql = agstrSql & "IN (" & agstrMeisaiData & ") " 
		End If

		agstrSql = agstrSql & "" & apstrWhereDateRU & " " 
		agstrSql = agstrSql & "GROUP BY " & apstrUriageF & ".企業CD," & apstrUriageF & ".店舗CD) " 
		agstrSql = agstrSql & "AS WA_R売上F " 
		agstrSql = agstrSql & "ON " & apstrUriageF & ".企業CD=WA_R売上F.企業CD " 
		agstrSql = agstrSql & "AND " & apstrUriageF & ".店舗CD=WA_R売上F.店舗CD "
					
		'売上予算ファイル
	    agstrSql = agstrSql & "LEFT JOIN " 
	    agstrSql = agstrSql & "(SELECT " & apstrYosanF & ".企業CD," 
	    agstrSql = agstrSql & "" & apstrYosanF & ".店舗CD," 
	    agstrSql = agstrSql & "SUM(" & apstrYosanF & ".客数) AS R客数予算," 
	    agstrSql = agstrSql & "SUM(" & apstrYosanF & ".金額) AS R売上予算 " 
	    agstrSql = agstrSql & "FROM " & apstrYosanF & " " 

	'	if agintJyoken = 3 then
	'		agstrSql = agstrSql & "Inner Join " & _
	'			"M_店舗 " & _
	'			"On A_日別売上予算F.企業CD=M_店舗.企業CD " & _
	'			"And A_日別売上予算F.店舗CD=M_店舗.店舗CD " & _
	'			"AND A_日別売上予算F.売上日 >= case when M_店舗.開店日 is null then '9999/99/99' else M_店舗.開店日 end " & _
	'			"AND A_日別売上予算F.売上日 <= case when M_店舗.閉店日 is null then '9999/99/99' else M_店舗.閉店日 end "
	'	end if			

		agstrSql = agstrSql & "WHERE " & apstrYosanF & ".企業CD=" & aplngSelKigyoCd & " " 
	'    agstrSql = agstrSql & "AND " & apstrYosanF & ".店舗CD IN (" & agstrMeisaiData & ") " 
		If Not apblnFlgTenpoNoSel Then
			agstrSql = agstrSql & "AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR," & apstrYosanF & ".企業CD),8) "
			agstrSql = agstrSql & "+RIGHT('000' + CONVERT(VARCHAR," & apstrYosanF & ".店舗CD),4)) "
			agstrSql = agstrSql & "IN (" & agstrMeisaiData & ") " 
		End If

	    agstrSql = agstrSql & "" & apstrWhereDateRY & " " 
	    agstrSql = agstrSql & "GROUP BY " & apstrYosanF & ".企業CD," & apstrYosanF & ".店舗CD) " 
	    agstrSql = agstrSql & "AS WA_R売上予算F " 
	    agstrSql = agstrSql & "ON " & apstrUriageF & ".企業CD=WA_R売上予算F.企業CD " 
	    agstrSql = agstrSql & "AND " & apstrUriageF & ".店舗CD=WA_R売上予算F.店舗CD "
	    
		'実働時間ファイル
		agstrSql = agstrSql & "LEFT JOIN " 
	    agstrSql = agstrSql & "(SELECT " & apstrJitudoF & ".企業CD," 
	    agstrSql = agstrSql & "" & apstrJitudoF & ".店舗CD," 
	    agstrSql = agstrSql & "SUM(" & apstrJitudoF & ".実労働時間) AS R実労働時間 " 
	    agstrSql = agstrSql & "FROM " & apstrJitudoF & " "

	    if agintJyoken = 3 then
			agstrSql = agstrSql & "INNER JOIN " & xTenpoMSQL
			agstrSql = agstrSql & "ON VA_日別実働時間.企業CD=M_店舗.企業CD " 
			agstrSql = agstrSql & "AND VA_日別実働時間.店舗CD=M_店舗.店舗CD " 
	'			"AND VA_日別実働時間.年月日 >= case when M_店舗.開店日 is null then '9999/99/99' else M_店舗.開店日 end " & _
	'			"AND VA_日別実働時間.年月日 <= case when M_店舗.閉店日 is null then '9999/99/99' else M_店舗.閉店日 end "
		end if		

		agstrSql = agstrSql & "WHERE " & apstrJitudoF & ".企業CD=" & aplngSelKigyoCd & " " 
	'    agstrSql = agstrSql & "AND " & apstrJitudoF & ".店舗CD IN (" & agstrMeisaiData & ") " 
		If Not apblnFlgTenpoNoSel Then
			agstrSql = agstrSql & "AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR," & apstrJitudoF & ".企業CD),8) "
			agstrSql = agstrSql & "+RIGHT('000' + CONVERT(VARCHAR," & apstrJitudoF & ".店舗CD),4)) "
			agstrSql = agstrSql & "IN (" & agstrMeisaiData & ") " 
		End If

	    agstrSql = agstrSql & "" & apstrWhereDateRJ & " " 
	    agstrSql = agstrSql & "GROUP BY " & apstrJitudoF & ".企業CD," & apstrJitudoF & ".店舗CD) " 
	    agstrSql = agstrSql & "AS WB_R実働時間F " 
	    agstrSql = agstrSql & "ON " & apstrUriageF & ".企業CD=WB_R実働時間F.企業CD " 
	    agstrSql = agstrSql & "AND " & apstrUriageF & ".店舗CD=WB_R実働時間F.店舗CD "
	end if

	'◇ 昇順 ◇
	agstrSql = agstrSql & "ORDER BY " & apstrUriageF & ".店舗CD"

end sub
%>

<%
function afTotalSQL(pNow)
'************************************************************************
'*  関数名　　: afTotalSQL() 
'*  版数　　　: 001
'*  機能概要　: 総合計計算
'*  引数　　　: pNow:作成日時
'*  戻り値　　: true : 成功  false : 失敗
'*  備考　　　:
'*  更新履歴　: 2004/05/20 Ver 001 版数を001とする  by 山村
'************************************************************************

	On Error Resume Next
	
	afTotalSQL = false

	'┌───────────────┐
	'│　◆◆◆　総　合　計　◆◆◆　│
	'└───────────────┘
	agstrSql2 = "INSERT INTO SVA_売上日報 " 
	agstrSql2 = agstrSql2 & "(SESSIONID,作成日時,FCKEY,企業CD,店舗CD,天候,店舗名称,席数,坪数,総売上,割引件数, " 
	agstrSql2 = agstrSql2 & " 割引金額,値引件数,値引金額,販促券件数,販促券金額,ｻｰﾋﾞｽ料,純売上,外税対象売上, " 
	agstrSql2 = agstrSql2 & " 内税対象売上,非課税対象売上,消費税,内税消費税,組数,客数,現金売上件数, " 
	agstrSql2 = agstrSql2 & " 現金売上金額,ｸﾚｼﾞｯﾄ売上件数,ｸﾚｼﾞｯﾄ売上金額,金券売上件数,金券売上金額, " 
	agstrSql2 = agstrSql2 & " ｸｰﾎﾟﾝ売上釣銭あり件数,ｸｰﾎﾟﾝ売上釣銭あり金額,ｸｰﾎﾟﾝ売上釣銭なし件数, " 
	agstrSql2 = agstrSql2 & " ｸｰﾎﾟﾝ売上釣銭なし金額,掛売売上件数,掛売売上金額,端数値引件数,端数値引金額, " 
	agstrSql2 = agstrSql2 & " 戻し件数,戻し金額,訂正件数,訂正金額,準備金,入金件数,入金金額,出金件数,出金金額, " 
	agstrSql2 = agstrSql2 & " 返金件数,返金金額,ﾚｼﾞ残高,銀行入金額,釣銭回収額,過不足,仕入準備金,仕入金, " 
	agstrSql2 = agstrSql2 & " 繰越準備金,入金後過不足,金種10000,金種5000,金種2000,金種1000,金種500,金種100, " 
	agstrSql2 = agstrSql2 & " 金種50,金種10,金種5,金種1,値引後売上,合計,ｸｰﾎﾟﾝ差額,理論残高,有効日数, " 
	agstrSql2 = agstrSql2 & " 客数予算,売上予算,実労働時間,R総売上,R割引件数,R割引金額,R値引件数,R値引金額, " 
	agstrSql2 = agstrSql2 & " R販促券件数,R販促券金額,Rｻｰﾋﾞｽ料,R純売上,R外税対象売上,R内税対象売上, " 
	agstrSql2 = agstrSql2 & " R非課税対象売上,R消費税,R内税消費税,R組数,R客数,R現金売上件数,R現金売上金額, " 
	agstrSql2 = agstrSql2 & " Rｸﾚｼﾞｯﾄ売上件数,Rｸﾚｼﾞｯﾄ売上金額,R金券売上件数,R金券売上金額, " 
	agstrSql2 = agstrSql2 & " Rｸｰﾎﾟﾝ売上釣銭あり件数,Rｸｰﾎﾟﾝ売上釣銭あり金額,Rｸｰﾎﾟﾝ売上釣銭なし件数, " 
	agstrSql2 = agstrSql2 & " Rｸｰﾎﾟﾝ売上釣銭なし金額,R掛売売上件数,R掛売売上金額,R端数値引件数, " 
	agstrSql2 = agstrSql2 & " R端数値引金額,R戻し件数,R戻し金額,R訂正件数,R訂正金額,R準備金,R入金件数, " 
	agstrSql2 = agstrSql2 & " R入金金額,R出金件数,R出金金額,R返金件数,R返金金額,Rﾚｼﾞ残高,R銀行入金額, " 
	agstrSql2 = agstrSql2 & " R釣銭回収額,R過不足,R仕入準備金,R仕入金,R繰越準備金,R入金後過不足,R値引後売上, " 
	agstrSql2 = agstrSql2 & " R合計,Rｸｰﾎﾟﾝ差額,R理論残高,R有効日数,R客数予算,R売上予算,R実労働時間,支払1CD, " 
	agstrSql2 = agstrSql2 & " 支払1項目名,支払2CD,支払2項目名,計1回数,計1金額,計2回数,計2金額,計3回数, " 
	agstrSql2 = agstrSql2 & " 計3金額,計4回数,計4金額,計5回数,計5金額,計6回数,計6金額,計7回数,計7金額, " 
	agstrSql2 = agstrSql2 & " 計8回数,計8金額,計9回数,計9金額,計10回数,計10金額,計11回数,計11金額, " 
	agstrSql2 = agstrSql2 & " 計12回数,計12金額,計13回数,計13金額,計14回数,計14金額,計15回数,計15金額, " 
	agstrSql2 = agstrSql2 & " 計16回数,計16金額,計17回数,計17金額,計18回数,計18金額,計19回数,計19金額, " 
	agstrSql2 = agstrSql2 & " 計20回数,計20金額,計21回数,計21金額,R計1回数,R計1金額,R計2回数,R計2金額, " 
	agstrSql2 = agstrSql2 & " R計3回数,R計3金額,R計4回数,R計4金額,R計5回数,R計5金額,R計6回数,R計6金額, " 
	agstrSql2 = agstrSql2 & " R計7回数,R計7金額,R計8回数,R計8金額,R計9回数,R計9金額,R計10回数,R計10金額, " 
	agstrSql2 = agstrSql2 & " R計11回数,R計11金額,R計12回数,R計12金額,R計13回数,R計13金額,R計14回数, " 
	agstrSql2 = agstrSql2 & " R計14金額,R計15回数,R計15金額,R計16回数,R計16金額,R計17回数,R計17金額, " 
	agstrSql2 = agstrSql2 & " R計18回数,R計18金額,R計19回数,R計19金額,R計20回数,R計20金額,R計21回数, " 
	agstrSql2 = agstrSql2 & " R計21金額,表示区分,総合計表示区分,その他回数,その他金額,Rその他回数,Rその他金額, " 
	agstrSql2 = agstrSql2 & " 支払1回数,支払1金額,支払2回数,支払2金額,R支払1回数,R支払1金額,R支払2回数,R支払2金額, "
	'agstrSql2 = agstrSql2 & " 企業名称,対象期間,対象日FROM,対象日TO,累計対象日FROM,累計対象日TO,検索条件,累計ﾌﾗｸﾞ " 
	agstrSql2 = agstrSql2 & " 対象期間,対象日FROM,対象日TO,累計対象日FROM,累計対象日TO,検索条件,累計ﾌﾗｸﾞ " 
	'agstrSql2 = agstrSql2 & " ｼﾞｰ企業CD,ｼﾞｰ企業名称 "
	agstrSql2 = agstrSql2 & ") " 

	agstrSql2 = agstrSql2 & "SELECT DISTINCT '" & SESSION.SessionID & "','" & pNow & "'," 
	agstrSql2 = agstrSql2 & "'99999999999999' AS FCKEY," 
	'通常版の場合は企業CDを出力
	if trim(apFcOwnerKigyoCd)="" then
		agstrSql2 = agstrSql2 & aplngSelKigyoCd & " AS 企業CD," 
	else
		agstrSql2 = agstrSql2 & "99999999 AS 企業CD," 
	end if
	agstrSql2 = agstrSql2 & "99999 AS 店舗CD,"
	agstrSql2 = agstrSql2 & "9 AS 天候,"
	agstrSql2 = agstrSql2 & "'総合計' AS 店舗名称,0 AS 席数,0 AS 坪数,"

	agstrSql2 = agstrSql2 & "SUM(総売上) AS 総売上," 
	agstrSql2 = agstrSql2 & "SUM(割引件数) AS 割引件数,SUM(割引金額) AS 割引金額," 
	agstrSql2 = agstrSql2 & "SUM(値引件数) AS 値引件数,SUM(値引金額) AS 値引金額," 
	agstrSql2 = agstrSql2 & "SUM(販促券件数) AS 販促券件数,SUM(販促券金額) AS 販促券金額," 
	agstrSql2 = agstrSql2 & "SUM(ｻｰﾋﾞｽ料) AS ｻｰﾋﾞｽ料,SUM(純売上) AS 純売上," 
	agstrSql2 = agstrSql2 & "SUM(外税対象売上) AS 外税対象売上,SUM(内税対象売上) AS 内税対象売上," 
	agstrSql2 = agstrSql2 & "SUM(非課税対象売上) AS 非課税対象売上," 
	agstrSql2 = agstrSql2 & "SUM(消費税) AS 消費税,SUM(内税消費税) AS 内税消費税," 
	agstrSql2 = agstrSql2 & "SUM(組数) AS 組数,SUM(客数) AS 客数," 
	agstrSql2 = agstrSql2 & "SUM(現金売上件数) AS 現金売上件数,SUM(現金売上金額) AS 現金売上金額," 
	agstrSql2 = agstrSql2 & "SUM(ｸﾚｼﾞｯﾄ売上件数) AS ｸﾚｼﾞｯﾄ売上件数,SUM(ｸﾚｼﾞｯﾄ売上金額) AS ｸﾚｼﾞｯﾄ売上金額," 
	agstrSql2 = agstrSql2 & "SUM(金券売上件数) AS 金券売上件数,SUM(金券売上金額) AS 金券売上金額," 
	agstrSql2 = agstrSql2 & "SUM(ｸｰﾎﾟﾝ売上釣銭あり件数) AS ｸｰﾎﾟﾝ売上釣銭あり件数," 
	agstrSql2 = agstrSql2 & "SUM(ｸｰﾎﾟﾝ売上釣銭あり金額) AS ｸｰﾎﾟﾝ売上釣銭あり金額," 
	agstrSql2 = agstrSql2 & "SUM(ｸｰﾎﾟﾝ売上釣銭なし件数) AS ｸｰﾎﾟﾝ売上釣銭なし件数," 
	agstrSql2 = agstrSql2 & "SUM(ｸｰﾎﾟﾝ売上釣銭なし金額) AS ｸｰﾎﾟﾝ売上釣銭なし金額," 
	agstrSql2 = agstrSql2 & "SUM(掛売売上件数) AS 掛売売上件数,SUM(掛売売上金額) AS 掛売売上金額," 
	agstrSql2 = agstrSql2 & "SUM(端数値引件数) AS 端数値引件数,SUM(端数値引金額) AS 端数値引金額," 
	agstrSql2 = agstrSql2 & "SUM(戻し件数) AS 戻し件数,SUM(戻し金額) AS 戻し金額," 
	agstrSql2 = agstrSql2 & "SUM(訂正件数) AS 訂正件数,SUM(訂正金額) AS 訂正金額," 
	agstrSql2 = agstrSql2 & "SUM(準備金) AS 準備金," 
	agstrSql2 = agstrSql2 & "SUM(入金件数) AS 入金件数,SUM(入金金額) AS 入金金額," 
	agstrSql2 = agstrSql2 & "SUM(出金件数) AS 出金件数,SUM(出金金額) AS 出金金額," 
	agstrSql2 = agstrSql2 & "SUM(返金件数) AS 返金件数,SUM(返金金額) AS 返金金額," 
	agstrSql2 = agstrSql2 & "SUM(ﾚｼﾞ残高) AS ﾚｼﾞ残高,SUM(銀行入金額) AS 銀行入金額," 
	agstrSql2 = agstrSql2 & "SUM(釣銭回収額) AS 釣銭回収額,SUM(過不足) AS 過不足," 
    agstrSql2 = agstrSql2 & "SUM(仕入準備金) AS 仕入準備金,SUM(仕入金) AS 仕入金,"
    agstrSql2 = agstrSql2 & "SUM(繰越準備金) AS 繰越準備金,SUM(入金後過不足) AS 入金後過不足,"
	agstrSql2 = agstrSql2 & "SUM(金種10000) AS 金種10000,SUM(金種5000) AS 金種5000," 
	agstrSql2 = agstrSql2 & "SUM(金種2000) AS 金種2000,SUM(金種1000) AS 金種1000," 
	agstrSql2 = agstrSql2 & "SUM(金種500) AS 金種500,SUM(金種100) AS 金種100," 
	agstrSql2 = agstrSql2 & "SUM(金種50) AS 金種50,SUM(金種10) AS 金種10," 
	agstrSql2 = agstrSql2 & "SUM(金種5) AS 金種5,SUM(金種1) AS 金種1," 
	agstrSql2 = agstrSql2 & "SUM(値引後売上) AS 値引後売上,SUM(合計) AS 合計,SUM(ｸｰﾎﾟﾝ差額) AS ｸｰﾎﾟﾝ差額," 
	agstrSql2 = agstrSql2 & "SUM(理論残高) AS 理論残高,SUM(有効日数) AS 有効日数,SUM(客数予算) AS 客数予算," 
	agstrSql2 = agstrSql2 & "SUM(売上予算) AS 売上予算,SUM(実労働時間) AS 実労働時間,"

	agstrSql2 = agstrSql2 & "SUM(R総売上) AS R総売上," 
	agstrSql2 = agstrSql2 & "SUM(R割引件数) AS R割引件数,SUM(R割引金額) AS R割引金額," 
	agstrSql2 = agstrSql2 & "SUM(R値引件数) AS R値引件数,SUM(R値引金額) AS R値引金額," 
	agstrSql2 = agstrSql2 & "SUM(R販促券件数) AS R販促券件数,SUM(R販促券金額) AS R販促券金額," 
	agstrSql2 = agstrSql2 & "SUM(Rｻｰﾋﾞｽ料) AS Rｻｰﾋﾞｽ料,SUM(R純売上) AS R純売上," 
	agstrSql2 = agstrSql2 & "SUM(R外税対象売上) AS R外税対象売上,SUM(R内税対象売上) AS R内税対象売上," 
	agstrSql2 = agstrSql2 & "SUM(R非課税対象売上) AS R非課税対象売上," 
	agstrSql2 = agstrSql2 & "SUM(R消費税) AS R消費税,SUM(R内税消費税) AS R内税消費税," 
	agstrSql2 = agstrSql2 & "SUM(R組数) AS R組数,SUM(R客数) AS R客数," 
	agstrSql2 = agstrSql2 & "SUM(R現金売上件数) AS R現金売上件数,SUM(R現金売上金額) AS R現金売上金額," 
	agstrSql2 = agstrSql2 & "SUM(Rｸﾚｼﾞｯﾄ売上件数) AS Rｸﾚｼﾞｯﾄ売上件数,SUM(Rｸﾚｼﾞｯﾄ売上金額) AS Rｸﾚｼﾞｯﾄ売上金額," 
	agstrSql2 = agstrSql2 & "SUM(R金券売上件数) AS R金券売上件数,SUM(R金券売上金額) AS R金券売上金額," 
	agstrSql2 = agstrSql2 & "SUM(Rｸｰﾎﾟﾝ売上釣銭あり件数) AS Rｸｰﾎﾟﾝ売上釣銭あり件数," 
	agstrSql2 = agstrSql2 & "SUM(Rｸｰﾎﾟﾝ売上釣銭あり金額) AS Rｸｰﾎﾟﾝ売上釣銭あり金額," 
	agstrSql2 = agstrSql2 & "SUM(Rｸｰﾎﾟﾝ売上釣銭なし件数) AS Rｸｰﾎﾟﾝ売上釣銭なし件数," 
	agstrSql2 = agstrSql2 & "SUM(Rｸｰﾎﾟﾝ売上釣銭なし金額) AS Rｸｰﾎﾟﾝ売上釣銭なし金額," 
	agstrSql2 = agstrSql2 & "SUM(R掛売売上件数) AS R掛売売上件数,SUM(R掛売売上金額) AS R掛売売上金額," 
	agstrSql2 = agstrSql2 & "SUM(R端数値引件数) AS R端数値引件数,SUM(R端数値引金額) AS R端数値引金額," 
	agstrSql2 = agstrSql2 & "SUM(R戻し件数) AS R戻し件数,SUM(R戻し金額) AS R戻し金額," 
	agstrSql2 = agstrSql2 & "SUM(R訂正件数) AS R訂正件数,SUM(R訂正金額) AS R訂正金額," 
	agstrSql2 = agstrSql2 & "SUM(R準備金) AS R準備金," 
	agstrSql2 = agstrSql2 & "SUM(R入金件数) AS R入金件数,SUM(R入金金額) AS R入金金額," 
	agstrSql2 = agstrSql2 & "SUM(R出金件数) AS R出金件数,SUM(R出金金額) AS R出金金額," 
	agstrSql2 = agstrSql2 & "SUM(R返金件数) AS R返金件数,SUM(R返金金額) AS R返金金額," 
	agstrSql2 = agstrSql2 & "SUM(Rﾚｼﾞ残高) AS Rﾚｼﾞ残高,SUM(R銀行入金額) AS R銀行入金額," 
	agstrSql2 = agstrSql2 & "SUM(R釣銭回収額) AS R釣銭回収額,SUM(R過不足) AS R過不足," 
    agstrSql2 = agstrSql2 & "SUM(仕入準備金) AS R仕入準備金,SUM(仕入金) AS R仕入金,"
    agstrSql2 = agstrSql2 & "SUM(繰越準備金) AS R繰越準備金,SUM(入金後過不足) AS R入金後過不足,"
	agstrSql2 = agstrSql2 & "SUM(R値引後売上) AS R値引後売上,SUM(R合計) AS R合計,SUM(Rｸｰﾎﾟﾝ差額) AS Rｸｰﾎﾟﾝ差額," 
	agstrSql2 = agstrSql2 & "SUM(R理論残高) AS R理論残高,SUM(R有効日数) AS R有効日数,SUM(R客数予算) AS R客数予算," 
	agstrSql2 = agstrSql2 & "SUM(R売上予算) AS R売上予算,SUM(R実労働時間) AS R実労働時間,"

	'売上区分マスタの支払項目が1:企業1本で、且つ通常版の場合は項目名を出力
	if agintUrikbnFlg = 1 and trim(apFcOwnerKigyoCd)="" then
		agstrSql2 = agstrSql2 & "MIN(支払1CD) AS 支払1CD,MIN(支払1項目名) AS 支払1項目名,"
		agstrSql2 = agstrSql2 & "MIN(支払2CD) AS 支払2CD,MIN(支払2項目名) AS 支払2項目名,"
	else
		agstrSql2 = agstrSql2 & "NULL AS 支払1CD,'' AS 支払1項目名,NULL AS 支払2CD,'' AS 支払2項目名,"
	end if

	agstrSql2 = agstrSql2 & "SUM(計1回数) AS 計1回数,SUM(計1金額) AS 計1金額,"
	agstrSql2 = agstrSql2 & "SUM(計2回数) AS 計2回数,SUM(計2金額) AS 計2金額,"
	agstrSql2 = agstrSql2 & "SUM(計3回数) AS 計3回数,SUM(計3金額) AS 計3金額,"
	agstrSql2 = agstrSql2 & "SUM(計4回数) AS 計4回数,SUM(計4金額) AS 計4金額,"
	agstrSql2 = agstrSql2 & "SUM(計5回数) AS 計5回数,SUM(計5金額) AS 計5金額,"
	agstrSql2 = agstrSql2 & "SUM(計6回数) AS 計6回数,SUM(計6金額) AS 計6金額,"
	agstrSql2 = agstrSql2 & "SUM(計7回数) AS 計7回数,SUM(計7金額) AS 計7金額,"
	agstrSql2 = agstrSql2 & "SUM(計8回数) AS 計8回数,SUM(計8金額) AS 計8金額,"
	agstrSql2 = agstrSql2 & "SUM(計9回数) AS 計9回数,SUM(計9金額) AS 計9金額,"
	agstrSql2 = agstrSql2 & "SUM(計10回数) AS 計10回数,SUM(計10金額) AS 計10金額,"
	agstrSql2 = agstrSql2 & "SUM(計11回数) AS 計11回数,SUM(計11金額) AS 計11金額,"
	agstrSql2 = agstrSql2 & "SUM(計12回数) AS 計12回数,SUM(計12金額) AS 計12金額,"
	agstrSql2 = agstrSql2 & "SUM(計13回数) AS 計13回数,SUM(計13金額) AS 計13金額,"
	agstrSql2 = agstrSql2 & "SUM(計14回数) AS 計14回数,SUM(計14金額) AS 計14金額,"
	agstrSql2 = agstrSql2 & "SUM(計15回数) AS 計15回数,SUM(計15金額) AS 計15金額,"
	agstrSql2 = agstrSql2 & "SUM(計16回数) AS 計16回数,SUM(計16金額) AS 計16金額,"
	agstrSql2 = agstrSql2 & "SUM(計17回数) AS 計17回数,SUM(計17金額) AS 計17金額,"
	agstrSql2 = agstrSql2 & "SUM(計18回数) AS 計18回数,SUM(計18金額) AS 計18金額,"
	agstrSql2 = agstrSql2 & "SUM(計19回数) AS 計19回数,SUM(計19金額) AS 計19金額,"
	agstrSql2 = agstrSql2 & "SUM(計20回数) AS 計20回数,SUM(計20金額) AS 計20金額,"
	agstrSql2 = agstrSql2 & "SUM(計21回数) AS 計21回数,SUM(計21金額) AS 計21金額,"
	agstrSql2 = agstrSql2 & "SUM(R計1回数) AS R計1回数,SUM(R計1金額) AS R計1金額,"
	agstrSql2 = agstrSql2 & "SUM(R計2回数) AS R計2回数,SUM(R計2金額) AS R計2金額,"
	agstrSql2 = agstrSql2 & "SUM(R計3回数) AS R計3回数,SUM(R計3金額) AS R計3金額,"
	agstrSql2 = agstrSql2 & "SUM(R計4回数) AS R計4回数,SUM(R計4金額) AS R計4金額,"
	agstrSql2 = agstrSql2 & "SUM(R計5回数) AS R計5回数,SUM(R計5金額) AS R計5金額,"
	agstrSql2 = agstrSql2 & "SUM(R計6回数) AS R計6回数,SUM(R計6金額) AS R計6金額,"
	agstrSql2 = agstrSql2 & "SUM(R計7回数) AS R計7回数,SUM(R計7金額) AS R計7金額,"
	agstrSql2 = agstrSql2 & "SUM(R計8回数) AS R計8回数,SUM(R計8金額) AS R計8金額,"
	agstrSql2 = agstrSql2 & "SUM(R計9回数) AS R計9回数,SUM(R計9金額) AS R計9金額,"
	agstrSql2 = agstrSql2 & "SUM(R計10回数) AS R計10回数,SUM(R計10金額) AS R計10金額,"
	agstrSql2 = agstrSql2 & "SUM(R計11回数) AS R計11回数,SUM(R計11金額) AS R計11金額,"
	agstrSql2 = agstrSql2 & "SUM(R計12回数) AS R計12回数,SUM(R計12金額) AS R計12金額,"
	agstrSql2 = agstrSql2 & "SUM(R計13回数) AS R計13回数,SUM(R計13金額) AS R計13金額,"
	agstrSql2 = agstrSql2 & "SUM(R計14回数) AS R計14回数,SUM(R計14金額) AS R計14金額,"
	agstrSql2 = agstrSql2 & "SUM(R計15回数) AS R計15回数,SUM(R計15金額) AS R計15金額,"
	agstrSql2 = agstrSql2 & "SUM(R計16回数) AS R計16回数,SUM(R計16金額) AS R計16金額,"
	agstrSql2 = agstrSql2 & "SUM(R計17回数) AS R計17回数,SUM(R計17金額) AS R計17金額,"
	agstrSql2 = agstrSql2 & "SUM(R計18回数) AS R計18回数,SUM(R計18金額) AS R計18金額,"
	agstrSql2 = agstrSql2 & "SUM(R計19回数) AS R計19回数,SUM(R計19金額) AS R計19金額,"
	agstrSql2 = agstrSql2 & "SUM(R計20回数) AS R計20回数,SUM(R計20金額) AS R計20金額,"
	agstrSql2 = agstrSql2 & "SUM(R計21回数) AS R計21回数,SUM(R計21金額) AS R計21金額,"

	'売上区分マスタの支払項目が1:企業1本で、且つ通常版の場合は項目名を出力
	if agintUrikbnFlg = 1 and trim(apFcOwnerKigyoCd)="" then
		agstrSql2 = agstrSql2 & "2,1,"		'表示区分に2(支払項目1・2表示)、総合計表示区分に1をセット
		agstrSql2 = agstrSql2 & "SUM(その他回数)  AS その他回数, SUM(その他金額)  AS その他金額,"
		agstrSql2 = agstrSql2 & "SUM(Rその他回数) AS Rその他回数,SUM(Rその他金額) AS Rその他金額,"
		agstrSql2 = agstrSql2 & "SUM(支払1回数)  AS 支払1回数, SUM(支払1金額)  AS 支払1金額,"
		agstrSql2 = agstrSql2 & "SUM(支払2回数)  AS 支払2回数, SUM(支払2金額)  AS 支払2金額,"
		agstrSql2 = agstrSql2 & "SUM(R支払1回数) AS R支払1回数,SUM(R支払1金額) AS R支払1金額,"
		agstrSql2 = agstrSql2 & "SUM(R支払2回数) AS R支払2回数,SUM(R支払2金額) AS R支払2金額"
	else
		agstrSql2 = agstrSql2 & "0,1,"		'表示区分に0(支払項目1・2非表示)、総合計表示区分に1をセット
		agstrSql2 = agstrSql2 & "SUM(支払1回数) + SUM(支払2回数) + SUM(その他回数) AS その他回数,"
		agstrSql2 = agstrSql2 & "SUM(支払1金額) + SUM(支払2金額) + SUM(その他金額) AS その他金額,"
		agstrSql2 = agstrSql2 & "SUM(R支払1回数) + SUM(R支払2回数) + SUM(Rその他回数) AS Rその他回数,"
		agstrSql2 = agstrSql2 & "SUM(R支払1金額) + SUM(R支払2金額) + SUM(Rその他金額) AS Rその他金額,"
		agstrSql2 = agstrSql2 & "0 AS 支払1回数,0 AS 支払1金額,0 AS 支払2回数,0 AS 支払2金額,"
		agstrSql2 = agstrSql2 & "0 AS R支払1回数,0 AS R支払1金額,0 AS R支払2回数,0 AS R支払2金額"
	end if

	'AR2対応追加項目
	'通常版の場合は企業名を出力
'	if trim(apFcOwnerKigyoCd)="" then
'		agstrSql2 = agstrSql2 & ",'" & apstrSelKigyoNm & "' AS 企業名称 "
'	else
'		agstrSql2 = agstrSql2 & ",'総合計' AS 企業名称 "
'	end if
	agstrSql2 = agstrSql2 & ",'" & agstrHeader & "' AS 対象期間 "
	agstrSql2 = agstrSql2 & ",'" & agstrDateF  & "' AS 対象日FROM "
	agstrSql2 = agstrSql2 & ",'" & agstrDateT  & "' AS 対象日TO "
	agstrSql2 = agstrSql2 & ",'" & agstrRuikeiDateF & "' AS 累計対象日FROM "
	agstrSql2 = agstrSql2 & ",'" & agstrRuikeiDateT & "' AS 累計対象日TO "
	agstrSql2 = agstrSql2 & ","  & agintJyoken & "  AS 検索条件 "
	agstrSql2 = agstrSql2 & ","  & agintRuikeiFlg   & " AS 累計ﾌﾗｸﾞ "

	'FC対応追加項目
'	if trim(apFcOwnerKigyoCd)="" then
'		agstrSql2 = agstrSql2 & ",NULL AS ｼﾞｰ企業CD "
'	else
'		agstrSql2 = agstrSql2 & ","  & apFcOwnerKigyoCd & " AS ｼﾞｰ企業CD "
'	end if

'	agstrSql2 = agstrSql2 & ",'"  & apFcOwnerKigyoNm & "' AS ｼﾞｰ企業名称 "

	agstrSql2 = agstrSql2 & "FROM SVA_売上日報 " 
	agstrSql2 = agstrSql2 & "WHERE SESSIONID = '" & SESSION.SessionID & "'"
	agstrSql2 = agstrSql2 & "  AND 作成日時 = '" & pNow & "'" 
'FC対応
'	agstrSql2 = agstrSql2 & "  AND 企業CD = " & aplngSelKigyoCd 

	objconn.execute agstrSql2
	if err<>0 then
		Call csOutputLogTxt(Err.Number, "afTotalSQL: " & Err.Description & ": " & agstrSql2, "Error", Session("PROCID"))
		exit function
	end if
	
	afTotalSQL = True

end function
%>

<%
function afGetWeekDay(apstrDate)
'************************************************************************
'*  関数名　　: function afGetWeekDay(apstrDate) 
'*  版数　　　: 001
'*  機能概要　: 曜日取得
'*  引数　　　: apstrDate : 日付
'*  戻り値　　: 曜日名
'*  備考　　　:
'*  更新履歴　: 2001/08/02 Ver 001 版数を001とする  by 田中
'************************************************************************
	
	select case WeekDay(apstrDate)
	case 1
		afGetWeekDay = "(日)"
	case 2
		afGetWeekDay = "(月)"
	case 3
		afGetWeekDay = "(火)"
	case 4
		afGetWeekDay = "(水)"
	case 5
		afGetWeekDay = "(木)"
	case 6
		afGetWeekDay = "(金)"
	case 7
		afGetWeekDay = "(土)"
	end select		

end function
%>

<%
Sub asErrorHTML(apintErrorCd)
'************************************************************************
'*  関数名　　: Sub asErrorHTML(apintErrorCd) 
'*  版数　　　: 001
'*  機能概要　: エラー時のHTML文作成
'*  引数　　　: apintErrorCd :エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/08/02 Ver 001 版数を001とする  by 田中
'*  更新履歴　: 2001/08/02 Ver 001 版数を001とする  by 田中
'************************************************************************

	Dim apstrMsg  'エラーメッセージ

	if cint(apintErrorCd)<>99 then
		'操作監視履歴(検索終了)
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(false,apstrNow)
		end if
	end if
	
	'エラー分別
	select case apintErrorCd
	case 0
		apstrMsg = "検索データはありませんでした"
	case 1
		apstrMsg = "売上基本マスタがありませんでした"
	case 99
		apstrMsg = "処理がタイムアウトになりました。<br>時間をおいて再度実行してください"
	end select

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆
	
	'HTML作成
%>

	<body onload="ajPrevOn();">
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red"><strong><% = apstrMsg %><strong></font>
	</td></tr>
	</table>
	</center>

	</body>
	</html>
	
<%
end sub
%>
