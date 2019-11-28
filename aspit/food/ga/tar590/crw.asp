<%@ Language=VBScript %>
<% option explicit%>
 <%
Response.Buffer = TRUE 

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->	
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<%
'************************************************************************
'*  ファイル名　    : crw.asp
'*  版数			: 001
'*  機能概要		: レポート表示
'*  備考			:
'*  更新履歴　　	: 2005/04/15 Ver 001 版数を001とする by nishimura
'*                  : 2005/11/08 Rev 5.11.9 業績報告書改善対応 by 安倍
'*                  : 2008/01/22 Rev 8.1.22 新環境バグ対応＊2005互換モードによるバグ修正
'*                  :                       エラー時のログ追加               by M.Iiduka
'*					: Rev 12.5.14 M_売上業態基本を見るように修正 by 神田
'*					:             業績報告書②水光熱の算出方法の修正 by 神田
'*					: Rev 14.12.24 売上金額、税区分を追加 by 内田
'*                　: Rev 19.10.7 No.19_025 業績報告書の値が桁数オーバーした際に＊になる件の改修(s-920)  by 川浪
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

    function ajPrevOn() {
        parent.fraCommand.imgPreview.disabled = false;
        parent.fraCommand.imgPreview.src = "../images/preview.gif";
    }

    //-->
</script>
<%
Dim aplngKigyoCd				'所属企業CD
dim apstrKigyoCd				'所属企業CD
Dim apstrTenpoCd				'選択店舗CD
Dim apstrTenpoCd1				'選択店舗CD
Dim apstrKigyoKbn				'企業区分
Dim apstrDateF					'対象日FROM
Dim apstrDateT					'対象日TO
Dim apstrDateT_Disp				'対象日TO(空行作成用に未来日付を格納)
Dim apstrDateF_Z				'前年対象日FROM
Dim apstrDateT_Z				'前年対象日TO
Dim apstrDate					'対象期間
Dim apstrServerName             'ｻｰﾊﾞｰ名


Dim apstrSessionID				'SESSIONID
Dim apstrSysDate				'システム日付
Dim agstrNengetu				'画面指定月度
Dim agSoKbn						'出力時間区分
Dim agEigyoTime					'営業開始時間
Dim apstrKessanM				'決算月
Dim apstrKessanD				'決算日
Dim agintNendoFlg				'年度ﾌﾗｸﾞ
Dim agintGetudoFlg				'月度ﾌﾗｸﾞ
Dim agAddZennen					'前年同日から前年同曜日の日付との差
'ワーク編集用
Dim xWork_KaisyaNm
Dim xWork_Date
Dim xWork_TenpCd
Dim xWork_TenpNm
Dim xWork_Titlenm(9)
Dim	agHyoKbn					'帳票種類
Dim	agOutKbn					'検索条件
Dim xWork_Exist					'1:対象レコード有
Dim apUriageKbn                 '売上金額(0:純売上 1:総売上)
Dim apZeikbn                    '税区分(0:税込 1:税抜き)

Dim apintError					'ｴﾗｰｺｰﾄﾞ	

'ループ処理用変数
Dim aparrKigyoLoopDataTbl		'企業CDﾙｰﾌﾟの配列
Dim aparrTenpoCSVLoopDataTbl	'企業CDﾙｰﾌﾟで処理対象となる店舗CDCSVの配列
Dim apstrLoopKigyoCd			'ﾙｰﾌﾟ処理内企業CD
Dim apstrLoopTenpoCdCSV			'ﾙｰﾌﾟ処理内店舗CDCSV
Dim apintKigyoCdLoopCnt			'企業CDﾙｰﾌﾟの件数

Dim apUriageZeiKbn              '売上金額、税区分

'■定数■
Const agDinnerTime = "17:00"	'ﾃﾞｨﾅｰﾀｲﾑ
Const agDummyDate = "0001/01/01"	
Const agDummyDate2 = "9999/99/99"

Const P_CON_JUNURI_ZEIKOMI = 0  '純売上+税込
Const P_CON_JUNURI_ZEINUKI = 1  '純売上+税抜	
Const P_CON_SOUURI_ZEIKOMI = 2  '総売上+税込
Const P_CON_SOUURI_ZEINUKI = 3  '総売上+税抜

	call asMain

Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/10/29 Ver 001 版数を001とする  by 山村
'*          　: 2010/03/13 Ver 002 SVR対応・SVF化　機能追加 by 弓山
'*			  : Rev 14.12.24 売上金額、税区分を追加 by 内田
'*          　: Rev 19.10.7 No.19_025 業績報告書の値が桁数オーバーした際に＊になる件の改修(s-920)  by 川浪
'************************************************************************

	Dim xIdx				'ﾙｰﾌﾟｶｳﾝﾀ
    Dim xobjWshNetwork      'ｻｰﾊﾞｰ名取得用

	'ｾｯｼｮﾝﾁｪｯｸ
	If Not cfSessionChk Then Exit Sub

'☆☆☆　Satus表示　☆☆☆☆
	apcntStatus = 20
	Call csSetPGSTATUS_H()
'☆☆☆　Satus表示　☆☆☆☆
	
	'DB接続
	If Not(cfConnectDatabase) Then
		Call asErrorHTML(99)
		Exit Sub
	End If

    
    '----------------------------------------------
    '　サーバー名の取得
    '----------------------------------------------
    Set xobjWshNetwork = CreateObject("WScript.Network")
     apstrServerName = Left(xobjWshNetwork.ComputerName, 20)
    Set xobjWshNetwork = Nothing

	aplngKigyoCd   = Session("wk_ComCD")	
	apstrKigyoCd   = Trim(CStr(Session("wk_ComCD")))
	apstrSessionID = Session.SessionID
	apstrSysDate   = cfSetDatetime
	apstrTenpoCd   = Request("selTenpo")
	'｢店舗選択なし｣を含む場合
	apstrTenpoCd = Replace(apstrTenpoCd,"NOSELECT,","")	
	apstrTenpoCd = Replace(apstrTenpoCd,"NOSELECT","")
	
	apstrTenpoCd1 = Trim(CStr(Session("wk_BrcCD")))		'店舗CD
	apstrKigyoKbn = Trim(CStr(Session("wk_ComType")))	'企業区分	
	
	agHyoKbn = Request("hidHyoKbn")			'帳票種類
	agOutKbn = Request("hidOutKbn")			'検索条件
	apUriageKbn = Request("hidUriageKbn")	'売上金額
	apZeikbn = Request("hidZeiKbn")			'税区分
	
	'売上金額、税区分により実績に使用する値を判定
	If CInt(apUriageKbn) = 0 Then
	    If CInt(apZeikbn) = 0 Then
	        '純売上+税込
	        apUriageZeiKbn = P_CON_JUNURI_ZEIKOMI
	    Else
	        '純売上+税抜
	        apUriageZeiKbn = P_CON_JUNURI_ZEINUKI
	    End If
	Else
	    If CInt(apZeikbn) = 0 Then
	        '総売上+税込
	        apUriageZeiKbn = P_CON_SOUURI_ZEIKOMI
	    Else
	        '総売上+税抜
	        apUriageZeiKbn = P_CON_SOUURI_ZEINUKI
	    End If
	End If
	
	'店舗別
	If agOutKbn = "0" Then
		agstrNengetu = Request("selYear") & "/" & Request("selMonth")
	End If

	'操作監視履歴(検索開始)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteLog(false,apstrSysDate)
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
	aplngKigyoCd = aparrKigyoLoopDataTbl(xIdx)
	apstrTenpoCd = aparrTenpoCSVLoopDataTbl(xIdx)
		
	'処理対象店舗がある場合のみ以降の処理を行う
	If apstrTenpoCd <> "" Then

	'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(1)
	'☆☆☆　Satus表示　☆☆☆☆
		
		'企業マスタ取得、日付範囲のｾｯﾄ
		If Not afGetKigyoM() Then
			Exit Sub
		End If

		'ﾃﾞｰﾀ取得
		If Not(afGetData()) =false Then
			'「プレビュー」押下時
			If (afUpdateWkData = False) Then
				Call asErrorHTML(apintError)
				Exit Sub
			End If
		 End If

	End If

Next

	
	'「プレビュー」押下時
	If (afReportHTML = False) Then
		Call asErrorHTML(apintError)
		Exit Sub
	End If
	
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
'*          　: Rev 19.10.7 No.19_025 業績報告書の値が桁数オーバーした際に＊になる件の改修(s-920)  by 川浪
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
		If Not cfGetTenpoCSV(apstrKigyoCd, Session("LogonId"), 0, Right(Session("PROCID"),1), xstrReqSelTenpoCSV, True, True, "", False) Then
			Call csOutputLogTxt(err.number, "asMain(crw.asp):店舗CSV取得ｴﾗｰ", "Error", "tar590")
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
	xSql = xSql & "  FROM M_企業 with ( nolock ) "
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
	End Select
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       M_企業.企業CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempTbl, False)	
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afSetOutputKigyoTenpo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "tar590")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			apintErrCd = 0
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
Function afGetKigyoM()
'************************************************************************
'*  関数名　　: Function afGetKigyoM() 
'*  版数　　　: 001
'*  機能概要　: 企業マスタ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/04/15 Ver 001 版数を001とする  by nisimura
'*  　　　　　: Rev 12.5.14 M_売上業態基本を見るように修正 by 神田
'*          　: Rev 19.10.7 No.19_025 業績報告書の値が桁数オーバーした際に＊になる件の改修(s-920)  by 川浪
'************************************************************************
Dim xSql					'SQL文字列
Dim apstrKigyoData()		'ﾃﾞｰﾀ
Dim aglngKigyoCnt
Dim xIdx

	afGetKigyoM = False
	
	'SQL文作成
	xSql = "SELECT M_企業.企業CD "
	xSql = xSql & " , M_企業.企業略称 "
	xSql = xSql & " , 決算月 "
	xSql = xSql & " , 決算日 "
	xSql = xSql & " , 年度ﾌﾗｸﾞ "
	xSql = xSql & " , 月度ﾌﾗｸﾞ "
	xSql = xSql & " , 売上初期日付 "
	xSql = xSql & " , M_売上基本.出力時間区分 "
	For xIdx = 0 To 47
		xSql = xSql & " , 出力順" & xIdx
	Next 
	xSql = xSql & "  FROM M_企業 with ( nolock ) "
	xSql = xSql & "  LEFT JOIN M_企業修正 "
	xSql = xSql & "    ON M_企業.企業CD = M_企業修正.企業CD "
	xSql = xSql & "   AND M_企業.企業CD = " & aplngKigyoCd
	xSql = xSql & "  LEFT JOIN M_売上基本 "
	xSql = xSql & "    ON M_企業.企業CD = M_売上基本.企業CD "
	xSql = xSql & " WHERE M_企業.企業CD = " & aplngKigyoCd
	'検索データの取得
	Select Case cfMkArraySearchData(xSql,aglngKigyoCnt,apstrKigyoData,false)
		Case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
			Call asErrorHTML(10)
			Exit Function
		Case SQL_NG
		'Dbエラー時処理
			Call csOutputLogTxt(err.number, "afGetKigyoM(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "tar590")
			Call asErrorHTML(99)
			Exit Function
		Case SQL_SUCCESS
			If apstrKigyoData(7,0) = "" Then
				Call asErrorHTML(3)
				Exit Function
			End If
	End Select

	'決算日を求める
	apstrKessanM = cfZeroFmt(apstrKigyoData(2,0),2)	'決算月
	apstrKessanD = cfZeroFmt(apstrKigyoData(3,0),2)	'決算日
	agintNendoFlg  = CInt(apstrKigyoData(4,0))		'年度ﾌﾗｸﾞ
	agintGetudoFlg = CInt(apstrKigyoData(5,0))		'月度ﾌﾗｸﾞ

	If apstrKigyoData(6,0)="" Or isNull(apstrKigyoData(6,0)) Then
		apstrKigyoData(6,0) = 0
	End If
		
	'店舗別
	If agOutKbn = "0" Then
		'→対象月度の日付範囲を取得
		Call csGetGetudoDate(agstrNengetu,apstrKessanD,agintGetudoFlg,apstrDateF,apstrDateT)
		apstrDateT_Disp = apstrDateT
'		'未来日付の場合はシステム日付までを表示
'		if apstrDateT > apstrSysDate then
'			apstrDateT = format(apstrSysDate,"yyyy/mm/dd")
'		end if
	'日別
	Else
		'→画面指定範囲を取得
		apstrDateF = Request("selYear_Fr") & "/" & Request("selMonth_Fr") & "/" & Request("selDay_Fr")
		apstrDateT = Request("selYear_To") & "/" & Request("selMonth_To") & "/" & Request("selDay_To")
		apstrDateT_Disp = apstrDateT
	End If
	
	If apstrKigyoData(7,0)="" Or IsNull(apstrKigyoData(7,0)) Then
		apstrKigyoData(7,0) = 0
	End If
	
	agSoKbn = CInt(apstrKigyoData(7,0))				'出力時間区分
	For xIdx = 0 To 47
		'営業開始時間取得
		If apstrKigyoData(8 + xIdx,0) = "1" Then
			agEigyoTime = Mid(100 + (xIdx \ 2),2,2) & ":" & Mid(100 + (xIdx Mod 2) * 30,2,2)
			Exit For
		End If
	Next 
	
	'前年同曜日を取得
	apstrDateF_Z = afZennenDate(apstrDateF,-1)
	apstrDateT_Z = afZennenDate(apstrDateT,-1)
	'前年同曜日の加算日付を取得
	agAddZennen = datediff("d",apstrDateF_Z,apstrDateF)
	
	'対象期間
	'店舗別
	If agOutKbn = "0" Then
		apstrDate = Request("selYear") & "年" & Request("selMonth") & "月度   "
	Else
		apstrDate = ""
	End If
	
	apstrDate = apstrDate & Left(apstrDateF,4) & "年" & Mid(apstrDateF,6,2) & "月" & Right(apstrDateF,2) & "日 ～ "
	apstrDate = apstrDate & Left(apstrDateT,4) & "年" & Mid(apstrDateT,6,2) & "月" & Right(apstrDateT,2) & "日"
	
	afGetKigyoM = True

End Function
%>

<% 
function afZennenDate(pDate,pSpanYear)
'************************************************************************
'*  関数名　　: afZennenDate
'*  版数　　　: 001
'*  機能概要　: 前年日付取得
'*  引数　　　: pDate:対象日付,pSpanYear:-1
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2004/10/29 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xDate
Dim xDiff

	xDate=Dateadd("yyyy",pSpanYear,pDate)
	xDiff=WeekDay(xDate)-WeekDay(pDate)
	if Abs(xDiff)<4 then
		xDate=Format(DateAdd("d",-xDiff,xDate),"yyyy/mm/dd")
	else
		xDate=Format(DateAdd("d",7-xDiff,xDate),"yyyy/mm/dd")
	end if

	afZennenDate = xDate
	
end function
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
	If Not cfGetRptDispConf(apstrKigyoCd, apstrTenpoCd1, apstrKigyoKbn, "WK_TBL", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'エラー
		apintError = 99
		Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error","tar590")
		Exit Function
	End If

	'----------------------------------------------
	'帳票表示名称を更新
	'----------------------------------------------
	xSql = ""
	xSql = ""
	xSql = xSql & "UPDATE SVA_業績報告" & cint(agHyoKbn) + 1
	xSql = xSql & "   SET 企業CDL  = WK_マスタ.企業CDL"
	xSql = xSql & "     , 企業名称L  = WK_マスタ.企業名称L"
	xSql = xSql & "     , 店舗名称  = WK_マスタ.店舗名称"
	'xSql = xSql & "     , 企業名称R  = WK_マスタ.企業名称R"
	xSql = xSql & "  FROM SVA_業績報告" & cint(agHyoKbn) + 1
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "(SELECT WK_TBL.企業CD"
	xSql = xSql & "     , " & xstrItemKigyoCD_L   & " AS 企業CDL"
	xSql = xSql & "     , " & xstrItemKigyoNM_L   & " AS 企業名称L"
	xSql = xSql & "     , WK_TBL.店舗CD"
	xSql = xSql & "     , " & xstrItemTenpoNM     & " AS 店舗名称"
	xSql = xSql & "     , " & xstrItemKigyoDisp_R & " AS 企業名称R"
	xSql = xSql & "  FROM "
	xSql = xSql & " (select * "
	xSql = xSql & "  FROM SVA_業績報告" & cint(agHyoKbn) + 1
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & apstrSysDate & "'"
    xSql = xSql & "   AND サーバー名 = '" & apstrServerName & "'"
	xSql = xSql & "       ) WK_TBL"
	xSql = xSql & xstrJoinSql
	xSql = xSql & " )WK_マスタ "
	xSql = xSql & "    ON SVA_業績報告" & cint(agHyoKbn) + 1 & ".企業CD = WK_マスタ.企業CD"
	xSql = xSql & "   AND SVA_業績報告" & cint(agHyoKbn) + 1 & ".店舗CD = WK_マスタ.店舗CD"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & apstrSysDate & "'"
    xSql = xSql & "   AND サーバー名 = '" & apstrServerName & "'"
	
	'SQL実行
	objConn.EXECUTE xSql
	If err <> 0 Then
		'エラー
	    apintError = 99
		Call csOutputLogTxt(err.number, "afUpdateWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tar590")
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
'*			  : Rev 14.12.24 売上金額、税区分を追加 by 内田
'************************************************************************
	Dim xSql
	Dim xobjSvf		'帳票エンジン
	Dim xUriageZeiKbn
	
On Error Resume Next
	
	afReportHTML = False
	
	Select Case apUriageZeiKbn
	Case P_CON_JUNURI_ZEIKOMI
	    xUriageZeiKbn = "純売上（税込）"
	Case P_CON_JUNURI_ZEINUKI
	    xUriageZeiKbn = "純売上（税抜）"
	Case P_CON_SOUURI_ZEIKOMI
	    xUriageZeiKbn = "総売上（税込）"
	Case Else
	    xUriageZeiKbn = "総売上（税抜）"
	End Select
	
	'帳票データ抽出用SQL
	xSql = ""
	xSql = xSql & "SELECT * "
	If Cint(agHyoKbn) = 1 Then
	xSql = xSql & "     , ISNULL(改ﾍﾟｰｼﾞﾌﾗｸﾞ,'NULL') AS 改ﾍﾟｰｼﾞﾌﾗｸﾞ1"
	End If
	xSql = xSql & "     , '売上実績には" & xUriageZeiKbn & "を使用しています' AS 売上実績区分"
	'xSql = xSql & "     , RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4) AS 改ページキー"
	xSql = xSql & "  FROM SVA_業績報告" & cint(agHyoKbn) + 1
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & " ORDER BY 企業CD,業態地区CD,店舗CD,"
	If Cint(agHyoKbn) = 1 Then
		' SVA_業績報告2が対象
		xSql = xSql & " 改ﾍﾟｰｼﾞﾌﾗｸﾞ1, "
	End If
	xSql = xSql & " 年月日"
	
	
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, True)
		Case SQL_NG
			'SQLエラー
			apintError = 99
			Call csOutputLogTxt(err.number, "afReportHTML(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","tar590")
			Exit Function
		Case SQL_DATA_NONE
			'データ無し
			apintError = SQL_DATA_NONE
			Exit Function
	End Select
	
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	
	if agHyoKbn = 0 then
		if agOutKbn="0" then
			xobjSvf.pLayoutFileName = "tar590_2.xml"
		else
			'店舗別
			xobjSvf.pLayoutFileName = "tar590_1.xml"
		end if
	else 
		if agOutKbn="0" then
			xobjSvf.pLayoutFileName = "tar590_4.xml"
		else
			'店舗別
			xobjSvf.pLayoutFileName = "tar590_3.xml"
		end if
	end if
	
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
<script language="javascript">
<!--
    ajPrevOn();
    //-->
</script>
<%
	
	'帳票表示HTMLの生成
	If bRunSuccess Then
		Call SendActiveXHTML_PDF(False, "parent.fraCommand.afPreview(2);")
	Else
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()
	
	afReportHTML = True
End Function
%>

<%
function afOpenRpt()
'************************************************************************
'*  関数名　　: function afOpenRpt() 
'*  版数　　　: 001
'*  機能概要　: ﾚﾎﾟｰﾄ表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/09/18 Ver 001 版数を001とする  by 中本
'************************************************************************
Dim xSql		'SQL
Dim xHedDate	'帳票ﾍｯﾀﾞｰ

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	'ワークからデータを抽出
	xSql = "SELECT * FROM WA_業績報告" & cint(agHyoKbn) + 1
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & " AND 作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & " ORDER BY "
	If Cint(agHyoKbn) = 1 Then
		' SVA_業績報告2が対象
		xSql = xSql & " 改ﾍﾟｰｼﾞﾌﾗｸﾞ, "
	End If
	xSql = xSql & " 業態地区CD,店舗CD,年月日"

	'ｱｸﾃｨﾌﾞﾚﾎﾟｰﾄ作成
	'★★★★ここから★★★★★
	Set rptServer = server.CreateObject(AR2_COMMON & ".RptServer")

	'デバッグ用のログを出力します。
	rptServer.Debugging = false
	rptServer.RPXName = ("tar59" & cint(agHyoKbn) & ".rpx")
	rptServer.SQL=xSql
	rptServer.CommandTime = RPT_TIMEOUT
	rptServer.ConnectString = DB_CONNECTSTRING_ARPT
	rptServer.RptPath = RPT_OUTPUT_PATH
	rptServer.RpxPath = RPX_PATH
	'ﾊﾟﾗﾒｰﾀ指定(ﾍﾟｰｼﾞ・日付・時間・指定日・日付指定・出力区分)
	rptServer.PagePtn = Request("hidPage")
	rptServer.DatePtn = Request("hidDate")
	rptServer.TimePtn = Request("hidTime")
	'WebサーバーにRDFファイルを保存し、ファイル名を取得します。
	fname = rptServer.SaveToRDFFile()

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆
%>
<script language="javascript">
<!--
    ajPrevOn();
    //-->
</script>
<%
				
	If  fname<>""  Then ' 成功
		'操作監視履歴(検索終了)
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(false,apstrSysDate)
		end if
		call cfCloseDatabase
			
		'ActiveX Controlのコードを作成します。
		Call SendActiveXHTML(false,"parent.fraCommand.afPreview();")
			
	Else '<!-- rptServer.RunReport() 失敗 -->
			
		Call SendRunReportError()
	End If
			
	Set rptServer = Nothing

	Call CloseAndCleanup()
	
    'データベース接続解除
	call cfCloseDatabase

	'★★★★ここまで★★★★★

	afOpenRpt = SQL_SUCCESS

end function
%>

<%
Sub asErrorHTML(pError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: apintError(IN):SQL_DATA_NONE･･･ﾃﾞｰﾀ無し・SQL_NG･･･ﾃﾞｰﾀﾍﾞｰｽｴﾗｰ
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/10/29 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xMsg  'エラーメッセージ
	
	'エラー分別
	select case pError
	case SQL_DATA_NONE
		'操作監視履歴(検索終了)
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(false,apstrSysDate)
		end if
		xMsg = "検索データはありませんでした"
	case else
		xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
	
	'call cfCloseDatabase
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆
	
	'HTML作成
%>
<body onload = "ajPrevOn();">

	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red"><strong><% = xMsg%><strong></font>
	</td></tr>
	</table>

</body>
</html>
	
<%
end sub
%>

<%
Function afGetData
'************************************************************************
'*  関数名　　: afGetData
'*  版数　　　: 001
'*  機能概要　: 対象ﾃﾞｰﾀ取得・ワーク作成
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2005/04/17 Ver 001 版数を001とする  by nishimura
'*            : 2005/11/08 Rev 5.11.9 業績報告書改善対応 by 安倍
'************************************************************************

	afGetData = False
	
	On error Resume Next
	
	'対象レコード無し(初期状態)にセット
	xWork_Exist = 0

	'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(3)
	'☆☆☆　Satus表示　☆☆☆☆
	
	'業績報告書①
	If agHyoKbn = "0" Then
		
		'実績データ抽出(当年)
		If afInsWork1_J_T = False Then
			Call asErrorHTML(99)
			Exit Function
		End If

		'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(3)
		'☆☆☆　Satus表示　☆☆☆☆

		'実績データ抽出(前年)
		If afInsWork1_J_Z = False Then
			Call asErrorHTML(99)
			Exit Function
		End If

		'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(3)
		'☆☆☆　Satus表示　☆☆☆☆

		'予測データ抽出
		If afInsWork1_YSK = False Then
			Call asErrorHTML(99)
			Exit Function
		End If

		'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(3)
		'☆☆☆　Satus表示　☆☆☆☆

		'予算データ抽出
		If afInsWork1_YSN = False Then
			Call asErrorHTML(99)
			Exit Function
		End If

		'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(3)
		'☆☆☆　Satus表示　☆☆☆☆

		'提供率抽出
		If afInsWork1_Teikyoritu = False Then		
			Call asErrorHTML(99)
			Exit Function
		End If

		'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(3)
		'☆☆☆　Satus表示　☆☆☆☆

		'店別
		If agOutKbn = "0" Then			
			'ワークに月度の空行作成
			Select Case  afInsWork1_Karagyo()
				Case SQL_NG
					Call asErrorHTML(99)
					Exit Function
				Case SQL_DATA_NONE
					Exit Function
			End Select
		End If
		
	'業績報告書②
	Else
		
		'実績データ抽出(当年)
		If afInsWork2_J_T = False Then
			Call asErrorHTML(99)
			Exit Function
		End If

		'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(2)
		'☆☆☆　Satus表示　☆☆☆☆
		
		'仕入実績データ抽出
		If afInsWork2_Siire = False Then
			Call asErrorHTML(99)
			Exit Function
		End If

		'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(1)
		'☆☆☆　Satus表示　☆☆☆☆

		'実績データ抽出(前年)
		If afInsWork2_J_Z = False Then
			Call asErrorHTML(99)
			Exit Function
		End If

		'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(3)
		'☆☆☆　Satus表示　☆☆☆☆

		'業績データ抽出
		If afInsWork2_Gyoseki = False Then
			Call asErrorHTML(99)
			Exit Function
		End If

		'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(3)
		'☆☆☆　Satus表示　☆☆☆☆

		'日別実働時間データ抽出(当年)
		If afInsWork2_Jitudo_T = False Then
			Call asErrorHTML(99)
			Exit Function
		End If

		'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(3)
		'☆☆☆　Satus表示　☆☆☆☆

		'日別実働時間データ抽出(前年)
		If afInsWork2_Jitudo_Z = False Then
			Call asErrorHTML(99)
			Exit Function
		End If

		'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(3)
		'☆☆☆　Satus表示　☆☆☆☆
		
		'店別
		If agOutKbn = "0" Then
			'ワークに月度の空行作成
			Select Case  afInsWork2_Karagyo
				Case SQL_NG
					Call asErrorHTML(99)
					Exit Function
				Case SQL_DATA_NONE
					Exit Function
			End select
		End If

	End If

	afGetData = True

End Function
%>

<%
Function afInsWork1_J_T
'************************************************************************
'*  関数名　　: afInsWork1_J_T
'*  版数　　　: 001
'*  機能概要　: ワーク作成(当年実績データ)
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2005/04/17 Ver 001 版数を001とする  by nishimura
'*  　　　　　: Rev 12.5.14 M_売上業態基本を見るように修正 by 神田
'*			  : Rev 14.12.24 売上金額、税区分を追加 by 内田
'*          　: Rev 19.10.7 No.19_025 業績報告書の値が桁数オーバーした際に＊になる件の改修(s-920)  by 川浪
'************************************************************************
Dim xSql
Dim xCnt
Dim xIdx
	
On Error Resume Next
	
	'--------------------------------------------------------------------
	'当年実績データを抽出
	'--------------------------------------------------------------------
	'①A_日別売上F抽出から対象日付データを抽出しワークに挿入
	'--------------------------------------------------------------------
	xSql = "INSERT INTO SVA_業績報告1 "
	xSql = xSql & "([SESSIONID], [作成日時], [出力区分], [企業CD], [企業名称L]"
	xSql = xSql & ", [業態地区CD],[業態地区名称]"
	xSql = xSql & ", [店舗CD], [店舗名称]"
	xSql = xSql & ", [既存店区分]"
	xSql = xSql & ", [年月日], [曜日], [天候], [月度], [期間]"
	xSql = xSql & ", [客数予測]"		 
	xSql = xSql & ", [客数実績]"
	xSql = xSql & ", [客数前年]"		
	xSql = xSql & ", [客数予測ﾗﾝﾁ]"		
	xSql = xSql & ", [客数実績ﾗﾝﾁ]"		
	xSql = xSql & ", [客数前年ﾗﾝﾁ]"		
	xSql = xSql & ", [客数予測ﾃﾞｨﾅｰ]"		
	xSql = xSql & ", [客数実績ﾃﾞｨﾅｰ]"		
	xSql = xSql & ", [客数前年ﾃﾞｨﾅｰ]"		
	xSql = xSql & ", [組数]"
	xSql = xSql & ", [売上予測]"		
	xSql = xSql & ", [売上予算]"		
	xSql = xSql & ", [売上実績]"		
	xSql = xSql & ", [前年実績]"		
	xSql = xSql & ", [売上実績ﾗﾝﾁ]"		
	xSql = xSql & ", [前年実績ﾗﾝﾁ]"		
	xSql = xSql & ", [売上実績ﾃﾞｨﾅｰ]"	
	xSql = xSql & ", [前年実績ﾃﾞｨﾅｰ]"	
	xSql = xSql & ", [提供率_17時以前]"
	xSql = xSql & ", [提供率_17時以降]"
    xSql = xSql & ", [サーバー名]"
	xSql = xSql & ") "
	'** SELECT **
	xSql = xSql & "SELECT "
	xSql = xSql & "'" & apstrSessionID & "'"
	xSql = xSql & ",'" & apstrSysDate & "'"
	If agOutKbn = "0" Then
	'(店舗別)
		'出力区分
		xSql = xSql & ",0"
		xSql = xSql & ",A_日別売上F.企業CD"
		xSql = xSql & ",M_企業.企業名称"
		xSql = xSql & ",0"						'業態地区コード
		xSql = xSql & ",''"						'業態地区名称
		xSql = xSql & ",A_日別売上F.店舗CD"
		xSql = xSql & ",M_店舗.店舗名称"
		'既存店区分
		xSql = xSql & ",CASE WHEN ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ開始日付,'" & agDummyDate & "') <= '" & apstrDateF_Z & "'"
		xSql = xSql & "       AND ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ終了日付,'" & agDummyDate2 & "') >= '" & apstrDateT & "'"
		xSql = xSql & "      THEN 1 ELSE 0 END AS 既存店区分 "
		xSql = xSql & ",A_日別売上F.売上日"
		'曜日
		xSql = xSql & ",LEFT(DATENAME(WEEKDAY,A_日別売上F.売上日),1) AS 曜日"
		'天候
		xSql = xSql & ",CASE WHEN A_日別売上F.天候 = 1 THEN '晴' ELSE "
		xSql = xSql & " CASE WHEN A_日別売上F.天候 = 2 THEN '曇' ELSE "
		xSql = xSql & " CASE WHEN A_日別売上F.天候 = 3 THEN '雨' ELSE "
		xSql = xSql & " CASE WHEN A_日別売上F.天候 = 4 THEN '雪' ELSE "
		xSql = xSql & " CASE WHEN A_日別売上F.天候 = 5 THEN '他' ELSE "
		xSql = xSql & " '' END END END END END AS 天候"
		'月度
		xSql = xSql & ",'" & agstrNengetu & "'"
		'範囲
		xSql = xSql & ",'" & apstrDate & "'"
		xSql = xSql & ",0 "				'客数予測
		xSql = xSql & ",A_日別売上F.客数 AS 客数実績"
		xSql = xSql & ",0 "				'客数前年
		xSql = xSql & ",0 "				'客数予測ﾗﾝﾁ
		xSql = xSql & ",0 "				'客数実績ﾗﾝﾁ
		xSql = xSql & ",0 "				'客数前年ﾗﾝﾁ
		xSql = xSql & ",0 "				'客数予測ﾃﾞｨﾅｰ
		xSql = xSql & ",0 "				'客数実績ﾃﾞｨﾅｰ
		xSql = xSql & ",0 "				'客数前年ﾃﾞｨﾅｰ
		xSql = xSql & ",A_日別売上F.組数 AS 組数"
		xSql = xSql & ",0 "				'売上予測
		xSql = xSql & ",0 "				'売上予算
	    Select Case apUriageZeiKbn
	    Case P_CON_JUNURI_ZEIKOMI
    		xSql = xSql & ",A_日別売上F.純売上 + A_日別売上F.消費税 AS 売上実績 "
	    Case P_CON_JUNURI_ZEINUKI
    		xSql = xSql & ",A_日別売上F.純売上 AS 売上実績 "
	    Case P_CON_SOUURI_ZEIKOMI
    		xSql = xSql & ",A_日別売上F.総売上 + A_日別売上F.消費税 + A_日別売上F.値割引税 AS 売上実績 "
	    Case Else
    		xSql = xSql & ",A_日別売上F.総売上 AS 売上実績 "
	    End Select
		xSql = xSql & ",0 "				'前年実績 
		xSql = xSql & ",0 "				'売上実績ﾗﾝﾁ
		xSql = xSql & ",0 "				'前年実績ﾗﾝﾁ
		xSql = xSql & ",0 "				'売上実績ﾃﾞｨﾅｰ
		xSql = xSql & ",0 "				'前年実績ﾃﾞｨﾅｰ
		xSql = xSql & ",0 "				'提供率_17時以前
		xSql = xSql & ",0 "				'提供率_17時以降
        xSql = xSql & ",'" & apstrServerName & "'"    'サーバー名
	Else
	'(地区・業態別)
		'出力区分
		xSql = xSql & ",1"
		xSql = xSql & ",A_日別売上F.企業CD"
		xSql = xSql & ",M_企業.企業名称"
		If agOutKbn = "1" Then
		'地区別
			xSql = xSql & ",M_店舗.地区CD"			'地区コード
			xSql = xSql & ",M_地区.地区名称"		'地区名称
		Else
		'業態別
			xSql = xSql & ",M_店舗.業態CD"			'業態コード
			xSql = xSql & ",M_業態.業態名称"		'業態名称
		End If
		xSql = xSql & ",A_日別売上F.店舗CD"
		xSql = xSql & ",M_店舗.店舗名称"
		'既存店区分
		xSql = xSql & ",CASE WHEN ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ開始日付,'" & agDummyDate & "') <= '" & apstrDateF_Z & "'"
		xSql = xSql & "       AND ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ終了日付,'" & agDummyDate2 & "') >= '" & apstrDateT & "'"
		xSql = xSql & "      THEN 1 ELSE 0 END AS 既存店区分 "
		'売上日
		xSql = xSql & ",'" & agDummyDate & "'"
		'曜日
		xSql = xSql & ",''"
		'天候
		xSql = xSql & ",''"
		'月度
		xSql = xSql & ",''"
		'範囲
		xSql = xSql & ",'" & apstrDate & "'"
		xSql = xSql & ",0 "				'客数予測
		xSql = xSql & ",SUM(ISNULL(A_日別売上F.客数,0)) AS 客数実績"
		xSql = xSql & ",0 "				'客数前年
		xSql = xSql & ",0 "				'客数予測ﾗﾝﾁ
		xSql = xSql & ",0 "				'客数実績ﾗﾝﾁ
		xSql = xSql & ",0 "				'客数前年ﾗﾝﾁ
		xSql = xSql & ",0 "				'客数予測ﾃﾞｨﾅｰ
		xSql = xSql & ",0 "				'客数実績ﾃﾞｨﾅｰ
		xSql = xSql & ",0 "				'客数前年ﾃﾞｨﾅｰ
		xSql = xSql & ",SUM(ISNULL(A_日別売上F.組数,0)) AS 組数"
		xSql = xSql & ",0 "				'売上予測
		xSql = xSql & ",0 "				'売上予算
	    Select Case apUriageZeiKbn
	    Case P_CON_JUNURI_ZEIKOMI
    		xSql = xSql & ",SUM(ISNULL(A_日別売上F.純売上 + A_日別売上F.消費税,0)) AS 売上実績 "
	    Case P_CON_JUNURI_ZEINUKI
    		xSql = xSql & ",SUM(ISNULL(A_日別売上F.純売上,0)) AS 売上実績 "
	    Case P_CON_SOUURI_ZEIKOMI
    		xSql = xSql & ",SUM(ISNULL(A_日別売上F.総売上 + A_日別売上F.消費税 + A_日別売上F.値割引税,0)) AS 売上実績 "
	    Case Else
    		xSql = xSql & ",SUM(ISNULL(A_日別売上F.総売上,0)) AS 売上実績 "
	    End Select
		xSql = xSql & ",0 "				'前年実績 
		xSql = xSql & ",0 "				'売上実績ﾗﾝﾁ
		xSql = xSql & ",0 "				'前年実績ﾗﾝﾁ
		xSql = xSql & ",0 "				'売上実績ﾃﾞｨﾅｰ
		xSql = xSql & ",0 "				'前年実績ﾃﾞｨﾅｰ
		xSql = xSql & ",0 "				'提供率_17時以前
		xSql = xSql & ",0 "				'提供率_17時以降
        xSql = xSql & ",'" & apstrServerName & "'"    'サーバー名
	End If
	'** FROM **
	xSql = xSql & "  FROM A_日別売上F with ( nolock ) "
	xSql = xSql & "  LEFT JOIN M_店舗 "
	xSql = xSql & "    ON A_日別売上F.企業CD = M_店舗.企業CD "
	xSql = xSql & "   AND A_日別売上F.店舗CD = M_店舗.店舗CD "
	xSql = xSql & "  LEFT JOIN M_店舗詳細 "
	xSql = xSql & "    ON A_日別売上F.企業CD = M_店舗詳細.企業CD "
	xSql = xSql & "   AND A_日別売上F.店舗CD = M_店舗詳細.店舗CD "
	xSql = xSql & "  LEFT JOIN M_企業 "
	xSql = xSql & "    ON A_日別売上F.企業CD = M_企業.企業CD "
	If agOutKbn = "1" Then
	'(地区別)
		xSql = xSql & "  LEFT JOIN M_地区 "
		xSql = xSql & "    ON M_店舗.企業CD = M_地区.企業CD "
		xSql = xSql & "   AND M_店舗.地区CD = M_地区.地区CD "
	ElseIf agOutKbn = "2" Then
	'(業態別)
		xSql = xSql & "  LEFT JOIN M_業態 "
		xSql = xSql & "    ON M_店舗.企業CD = M_業態.企業CD "
		xSql = xSql & "   AND M_店舗.業態CD = M_業態.業態CD "
	End If
	'** WHERE **
	xSql = xSql & "WHERE "
	xSql = xSql & " A_日別売上F.企業CD = " & aplngKigyoCd
	'店舗範囲
	If Trim(apstrTenpoCd) <> "" Then
		xSql = xSql & " AND A_日別売上F.店舗CD IN (" & apstrTenpoCd & ")"
	End If
	'対象日付
	xSql = xSql & " AND A_日別売上F.売上日 >= '" & apstrDateF & "'"
	xSql = xSql & " AND A_日別売上F.売上日 <= '" & apstrDateT & "'"
	'店舗のみ出力
	xSql = xSql & " AND M_店舗.店舗区分 = 0 "
	If agOutKbn <> "0" Then
	'(地区・業態別)
		xSql = xSql & " GROUP BY"
		xSql = xSql & "  A_日別売上F.企業CD "
		xSql = xSql & " ,M_企業.企業名称 "
		xSql = xSql & " ,A_日別売上F.店舗CD "
		xSql = xSql & " ,M_店舗.店舗名称 "
		xSql = xSql & " ,CASE WHEN ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ開始日付,'" & agDummyDate & "') <= '" & apstrDateF_Z & "'"
		xSql = xSql & "        AND ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ終了日付,'" & agDummyDate2 & "') >= '" & apstrDateT & "'"
		xSql = xSql & "       THEN 1 ELSE 0 END"
		If agOutKbn = "1" Then
			xSql = xSql & " ,M_店舗.地区CD "
			xSql = xSql & " ,M_地区.地区名称 "
		Else
			xSql = xSql & " ,M_店舗.業態CD "
			xSql = xSql & " ,M_業態.業態名称 "
		End If
	End If
	'** 実行 **
	objConn.execute xSql,xCnt
	If err<>0 Then
		'エラー
		Call csOutputLogTxt(err.number, "afInsWork1_J_T(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "tar590")
		Exit Function
	End If
	If xCnt > 0 Then
		'対象データ有
		xWork_Exist = 1
	End If
	
	'--------------------------------------------------------------------
	'②A_日別売上F抽出から対象日付(ﾗﾝﾁﾀｲﾑ・ﾃﾞｨﾅｰﾀｲﾑ)データを抽出し
	'  ワークに挿入
	'--------------------------------------------------------------------
	xSql = "SELECT "
	xSql = xSql & "   A_日別時間売上F.企業CD AS 企業CD "
	xSql = xSql & " , M_企業.企業名称 "
	'(店舗別)
	If agOutKbn = "0" Then
		xSql = xSql & " , 0 AS 業態地区CD "
		xSql = xSql & " , '' AS 業態地区名称 "
		xSql = xSql & " , A_日別時間売上F.店舗CD AS 店舗CD "
		xSql = xSql & " , M_店舗.店舗名称 "
		xSql = xSql & " , A_日別時間売上F.売上日 "
		'曜日
		xSql = xSql & " , LEFT(DATENAME(WEEKDAY,A_日別時間売上F.売上日),1) AS 曜日 "
	'(地区・業態別)
	Else
		'(地区別)
		If agOutKbn = "1" Then
			xSql = xSql & " , M_店舗.地区CD AS 業態地区CD "		'地区コード
			xSql = xSql & " , M_地区.地区名称 AS 業態地区名称 "	'地区名称
		'(業態別)
		Else
			xSql = xSql & " , M_店舗.業態CD AS 業態地区CD "		'業態コード
			xSql = xSql & " , M_業態.業態名称 AS 業態地区名称 "	'業態名称
		End If
		xSql = xSql & " , A_日別時間売上F.店舗CD AS 店舗CD "
		xSql = xSql & " , M_店舗.店舗名称 "
		xSql = xSql & " , '" & agDummyDate & "' AS 売上日 "
		xSql = xSql & " , '' AS 曜日 "
	End If
	'ランチタイム客数
	xSql = xSql & " ,  CASE WHEN ISNULL(M_売上業態基本.出力時間区分, M_売上基本.出力時間区分) = 0 "
				'精算客数
	xSql = xSql & "         THEN SUM(ISNULL( "
	xSql = xSql & "    CASE WHEN "
	xSql = xSql & "       CASE WHEN SUBSTRING(ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間),1,2) <= SUBSTRING('" & agDinnerTime & "',1,2) "
	xSql = xSql & "            THEN CASE WHEN "
	xSql = xSql & "                      時間 * 60 + 分 >= SUBSTRING(ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間),1,2) * 60 + SUBSTRING(ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間),4,2) "
	xSql = xSql & "                  AND 時間 * 60 + 分 <  SUBSTRING('" & agDinnerTime & "',1,2) * 60 + SUBSTRING('" & agDinnerTime & "',4,2) "
	xSql = xSql & "                      THEN 'OK' ELSE 'NG' END "
	xSql = xSql & "            ELSE CASE WHEN ( "
	xSql = xSql & "                      時間 * 60 + 分 >= SUBSTRING(ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間),1,2) * 60 + SUBSTRING(ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間),4,2) "
	xSql = xSql & "                   OR 時間 * 60 + 分 <  SUBSTRING('" & agDinnerTime & "',1,2) * 60 + SUBSTRING('" & agDinnerTime & "',4,2) "
	xSql = xSql & "                           ) "
	xSql = xSql & "                      THEN 'OK' ELSE 'NG' END "
	xSql = xSql & "            END = 'OK' "
	xSql = xSql & "        THEN "
	xSql = xSql & "             S客数 "
	xSql = xSql & "        ELSE "
	xSql = xSql & "             0 "
	xSql = xSql & "        END "
	xSql = xSql & "                          , 0)) "
				'オーダー客数
	xSql = xSql & "         ELSE SUM(ISNULL( "
	xSql = xSql & "    CASE WHEN "
	xSql = xSql & "       CASE WHEN SUBSTRING(ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間),1,2) <= SUBSTRING('" & agDinnerTime & "',1,2) "
	xSql = xSql & "            THEN CASE WHEN "
	xSql = xSql & "                      時間 * 60 + 分 >= SUBSTRING(ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間),1,2) * 60 + SUBSTRING(ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間),4,2) "
	xSql = xSql & "                  AND 時間 * 60 + 分 <  SUBSTRING('" & agDinnerTime & "',1,2) * 60 + SUBSTRING('" & agDinnerTime & "',4,2) "
	xSql = xSql & "                      THEN 'OK' ELSE 'NG' END "
	xSql = xSql & "            ELSE CASE WHEN ( "
	xSql = xSql & "                      時間 * 60 + 分 >= SUBSTRING(ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間),1,2) * 60 + SUBSTRING(ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間),4,2) "
	xSql = xSql & "                   OR 時間 * 60 + 分 <  SUBSTRING('" & agDinnerTime & "',1,2) * 60 + SUBSTRING('" & agDinnerTime & "',4,2) "
	xSql = xSql & "                           ) "
	xSql = xSql & "                      THEN 'OK' ELSE 'NG' END "
	xSql = xSql & "            END = 'OK' "
	xSql = xSql & "        THEN "
	xSql = xSql & "             O客数 "
	xSql = xSql & "        ELSE "
	xSql = xSql & "             0 "
	xSql = xSql & "        END "
	xSql = xSql & "                         , 0)) "
	xSql = xSql & "    END AS 客数 "
	'ランチタイム金額
	xSql = xSql & " ,  CASE WHEN ISNULL(M_売上業態基本.出力時間区分, M_売上基本.出力時間区分) = 0 "
				'精算金額
	xSql = xSql & "         THEN SUM(ISNULL( "
	xSql = xSql & "    CASE WHEN "
	xSql = xSql & "       CASE WHEN SUBSTRING(ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間),1,2) <= SUBSTRING('" & agDinnerTime & "',1,2) "
	xSql = xSql & "            THEN CASE WHEN "
	xSql = xSql & "                      時間 * 60 + 分 >= SUBSTRING(ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間),1,2) * 60 + SUBSTRING(ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間),4,2) "
	xSql = xSql & "                  AND 時間 * 60 + 分 <  SUBSTRING('" & agDinnerTime & "',1,2) * 60 + SUBSTRING('" & agDinnerTime & "',4,2) "
	xSql = xSql & "                      THEN 'OK' ELSE 'NG' END "
	xSql = xSql & "            ELSE CASE WHEN ( "
	xSql = xSql & "                      時間 * 60 + 分 >= SUBSTRING(ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間),1,2) * 60 + SUBSTRING(ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間),4,2) "
	xSql = xSql & "                   OR 時間 * 60 + 分 <  SUBSTRING('" & agDinnerTime & "',1,2) * 60 + SUBSTRING('" & agDinnerTime & "',4,2) "
	xSql = xSql & "                           ) "
	xSql = xSql & "                      THEN 'OK' ELSE 'NG' END "
	xSql = xSql & "            END = 'OK' "
	xSql = xSql & "        THEN "
	xSql = xSql & "             S金額 "
	xSql = xSql & "        ELSE "
	xSql = xSql & "             0 "
	xSql = xSql & "        END "
	xSql = xSql & "                          , 0)) "
				'オーダー金額
	xSql = xSql & "         ELSE SUM(ISNULL( "
	xSql = xSql & "    CASE WHEN "
	xSql = xSql & "       CASE WHEN SUBSTRING(ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間),1,2) <= SUBSTRING('" & agDinnerTime & "',1,2) "
	xSql = xSql & "            THEN CASE WHEN "
	xSql = xSql & "                      時間 * 60 + 分 >= SUBSTRING(ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間),1,2) * 60 + SUBSTRING(ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間),4,2) "
	xSql = xSql & "                  AND 時間 * 60 + 分 <  SUBSTRING('" & agDinnerTime & "',1,2) * 60 + SUBSTRING('" & agDinnerTime & "',4,2) "
	xSql = xSql & "                      THEN 'OK' ELSE 'NG' END "
	xSql = xSql & "            ELSE CASE WHEN ( "
	xSql = xSql & "                      時間 * 60 + 分 >= SUBSTRING(ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間),1,2) * 60 + SUBSTRING(ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間),4,2) "
	xSql = xSql & "                   OR 時間 * 60 + 分 <  SUBSTRING('" & agDinnerTime & "',1,2) * 60 + SUBSTRING('" & agDinnerTime & "',4,2) "
	xSql = xSql & "                           ) "
	xSql = xSql & "                      THEN 'OK' ELSE 'NG' END "
	xSql = xSql & "            END = 'OK' "
	xSql = xSql & "        THEN "
	xSql = xSql & "             O金額 "
	xSql = xSql & "        ELSE "
	xSql = xSql & "             0 "
	xSql = xSql & "        END "
	xSql = xSql & "                         , 0)) "
	xSql = xSql & "    END AS 金額 "
	'既存店区分
	xSql = xSql & " , CASE WHEN ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ開始日付,'" & agDummyDate & "') <= '" & apstrDateF_Z & "'"
	xSql = xSql & "         AND ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ終了日付,'" & agDummyDate2 & "') >= '" & apstrDateT & "'"
	xSql = xSql & "        THEN 1 ELSE 0 END AS 既存店区分 "
	xSql = xSql & "  FROM A_日別時間売上F with ( nolock ) "
	xSql = xSql & "  LEFT JOIN M_店舗 "
	xSql = xSql & "    ON A_日別時間売上F.企業CD = M_店舗.企業CD "
	xSql = xSql & "   AND A_日別時間売上F.店舗CD = M_店舗.店舗CD "
	xSql = xSql & "  LEFT JOIN M_店舗詳細 "
	xSql = xSql & "    ON A_日別時間売上F.企業CD = M_店舗詳細.企業CD "
	xSql = xSql & "   AND A_日別時間売上F.店舗CD = M_店舗詳細.店舗CD "
	xSql = xSql & "  LEFT JOIN M_企業 "
	xSql = xSql & "    ON A_日別時間売上F.企業CD = M_企業.企業CD "
	xSql = xSql & "  LEFT JOIN M_売上基本 "
	xSql = xSql & "    ON M_店舗.企業CD = M_売上基本.企業CD "
	xSql = xSql & "  LEFT JOIN M_売上業態基本 "
	xSql = xSql & "    ON M_店舗.企業CD = M_売上業態基本.企業CD "
	xSql = xSql & "   AND M_店舗.業態CD = M_売上業態基本.業態CD "
	If agOutKbn = "1" Then
	'(地区別)
		xSql = xSql & "  LEFT JOIN M_地区 "
		xSql = xSql & "    ON M_店舗.企業CD = M_地区.企業CD "
		xSql = xSql & "   AND M_店舗.地区CD = M_地区.地区CD "
	ElseIf agOutKbn = "2" Then
	'(業態別)
		xSql = xSql & "  LEFT JOIN M_業態 "
		xSql = xSql & "    ON M_店舗.企業CD = M_業態.企業CD "
		xSql = xSql & "   AND M_店舗.業態CD = M_業態.業態CD "
	End If
	xSql = xSql & " WHERE A_日別時間売上F.企業CD = " & aplngKigyoCd
	'店舗範囲
	If Trim(apstrTenpoCd) <> "" Then
		xSql = xSql & "   AND A_日別時間売上F.店舗CD IN (" & apstrTenpoCd & ")"
	End If
	'対象日付
	xSql = xSql & "   AND A_日別時間売上F.売上日 >= '" & apstrDateF & "'"
	xSql = xSql & "   AND A_日別時間売上F.売上日 <= '" & apstrDateT & "'"
	'店舗のみ出力
	xSql = xSql & "   AND M_店舗.店舗区分 = 0 "

	xSql = xSql & " GROUP BY "
	'(店舗別)
	If agOutKbn = "0" Then
		xSql = xSql & "   A_日別時間売上F.企業CD "
		xSql = xSql & " , A_日別時間売上F.店舗CD "
		xSql = xSql & " , A_日別時間売上F.売上日 "
		xSql = xSql & " , M_企業.企業名称 "
		xSql = xSql & " , M_店舗.店舗名称 "
		xSql = xSql & " , CASE WHEN ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ開始日付,'" & agDummyDate & "') <= '" & apstrDateF_Z & "'"
		xSql = xSql & "         AND ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ終了日付,'" & agDummyDate2 & "') >= '" & apstrDateT & "'"
		xSql = xSql & "        THEN 1 ELSE 0 END "
	Else
		xSql = xSql & "   A_日別時間売上F.企業CD "
		xSql = xSql & " , A_日別時間売上F.店舗CD "
		xSql = xSql & " , M_企業.企業名称 "
		xSql = xSql & " , M_店舗.店舗名称 "
		xSql = xSql & " , CASE WHEN ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ開始日付,'" & agDummyDate & "') <= '" & apstrDateF_Z & "'"
		xSql = xSql & "         AND ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ終了日付,'" & agDummyDate2 & "') >= '" & apstrDateT & "'"
		xSql = xSql & "        THEN 1 ELSE 0 END "
		'(地区別)
		If agOutKbn = "1" Then
			xSql = xSql & " , M_店舗.地区CD "
			xSql = xSql & " , M_地区.地区名称 "
		'(業態別)
		Else
			xSql = xSql & " , M_店舗.業態CD "
			xSql = xSql & " , M_業態.業態名称 "
		End If
	End If
	xSql = xSql & " , ISNULL(M_売上業態基本.出力時間区分, M_売上基本.出力時間区分) "
	xSql = xSql & " , ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間) "
    objRs.Open xSql, objConn
	If err<>0 Then
		Call csOutputLogTxt(err.number, "afInsWork1_J_T(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "tar590")
		Exit Function
	End If
	If objRs.EOF = False Then
		xWork_Exist = 1			'対象データ有
	End If
	
	Do Until objRs.EOF
		
		'ワークにUpdate
		'ランチとディナー項目を更新
		xSql = "UPDATE SVA_業績報告1 SET "
		xSql = xSql & " 客数実績ﾗﾝﾁ = " & objRs("客数")
		xSql = xSql & ",客数実績ﾃﾞｨﾅｰ = 客数実績 - " & objRs("客数")
		xSql = xSql & ",売上実績ﾗﾝﾁ = " & objRs("金額")
		xSql = xSql & ",売上実績ﾃﾞｨﾅｰ = 売上実績 - " & objRs("金額")
		'** WHERE **
		xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & "   AND 作成日時 = '" & apstrSysDate & "'"
		xSql = xSql & "   AND 企業CD = " & objRs("企業CD")
		xSql = xSql & "   AND 店舗CD = " & objRs("店舗CD")
		xSql = xSql & "   AND 年月日 = '" & objRs("売上日") & "'"
        xSql = xSql & "   AND サーバー名 = '" & apstrServerName & "'"
		'** 実行 **
		objConn.execute xSql,xCnt
		If err<>0 Then
			Call csOutputLogTxt(err.number, "afInsWork1_J_T(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "tar590")
			Exit Function
		End If
		
		If xCnt = 0 Then
		'ワークデータが存在しない場合は、ワークにInsert
			xSql = "INSERT INTO SVA_業績報告1 "
			xSql = xSql & "([SESSIONID], [作成日時], [出力区分], [企業CD], [企業名称L]"
			xSql = xSql & ", [業態地区CD],[業態地区名称]"
			xSql = xSql & ", [店舗CD], [店舗名称]"
			xSql = xSql & ", [既存店区分]"
			xSql = xSql & ", [年月日], [曜日], [月度], [期間]"
			xSql = xSql & ", [客数予測]"		 
			xSql = xSql & ", [客数実績]"
			xSql = xSql & ", [客数前年]"		
			xSql = xSql & ", [客数予測ﾗﾝﾁ]"		
			xSql = xSql & ", [客数実績ﾗﾝﾁ]"		
			xSql = xSql & ", [客数前年ﾗﾝﾁ]"		
			xSql = xSql & ", [客数予測ﾃﾞｨﾅｰ]"		
			xSql = xSql & ", [客数実績ﾃﾞｨﾅｰ]"		
			xSql = xSql & ", [客数前年ﾃﾞｨﾅｰ]"		
			xSql = xSql & ", [組数]"
			xSql = xSql & ", [売上予測]"		
			xSql = xSql & ", [売上予算]"		
			xSql = xSql & ", [売上実績]"		
			xSql = xSql & ", [前年実績]"		
			xSql = xSql & ", [売上実績ﾗﾝﾁ]"		
			xSql = xSql & ", [前年実績ﾗﾝﾁ]"		
			xSql = xSql & ", [売上実績ﾃﾞｨﾅｰ]"	
			xSql = xSql & ", [前年実績ﾃﾞｨﾅｰ]"	
			xSql = xSql & ", [提供率_17時以前]"
			xSql = xSql & ", [提供率_17時以降]"
            xSql = xSql & ", [サーバー名]"				
			xSql = xSql & ") VALUES ("
			xSql = xSql & "'" & apstrSessionID & "'"
			xSql = xSql & ",'" & apstrSysDate & "'"
			'出力区分
			If agOutKbn = "0" Then
				'店舗別
				xSql = xSql & ",0"
			Else
				'業態・地区別
				xSql = xSql & ",1"
			End If
			xSql = xSql & ","  & objRs("企業CD")
			xSql = xSql & ",'" & objRs("企業名称") & "'"
			xSql = xSql & ","  & objRs("業態地区CD")			'業態地区コード
			xSql = xSql & ",'" & objRs("業態地区名称") & "'"	'業態地区名称
			xSql = xSql & ","  & objRs("店舗CD")
			xSql = xSql & ",'" & objRs("店舗名称") & "'"
			'既存店区分
			xSql = xSql & ","  & objRs("既存店区分")
			xSql = xSql & ",'" & objRs("売上日") & "'"
			'曜日
			xSql = xSql & ",'" & objRs("曜日") & "'"
			'月度
			If agOutKbn = "0" Then
				'店舗別
				xSql = xSql & ",'" & agstrNengetu & "'"
			Else
				'業態・地区別
				xSql = xSql & ",''"
			End If
			'範囲
			xSql = xSql & ",'" & apstrDate & "'"
			xSql = xSql & ",0 "					'客数予測
			xSql = xSql & ",0 "					'客数実績
			xSql = xSql & ",0 "					'客数前年
			xSql = xSql & ",0 "					'客数予測ﾗﾝﾁ
			xSql = xSql & "," & objRs("客数")	'客数実績ﾗﾝﾁ
			xSql = xSql & ",0 "					'客数前年ﾗﾝﾁ
			xSql = xSql & ",0 "					'客数予測ﾃﾞｨﾅｰ
			xSql = xSql & ",-" & objRs("客数")	'客数実績ﾃﾞｨﾅｰ
			xSql = xSql & ",0 "					'客数前年ﾃﾞｨﾅｰ
			xSql = xSql & ",0 "					'組数
			xSql = xSql & ",0 "					'売上予測
			xSql = xSql & ",0 "					'売上予算
			xSql = xSql & ",0 "					'売上実績
			xSql = xSql & ",0 "					'前年実績 
			xSql = xSql & "," & objRs("金額")	'売上実績ﾗﾝﾁ
			xSql = xSql & ",0 "					'前年実績ﾗﾝﾁ
			xSql = xSql & ",-" & objRs("金額")	'売上実績ﾃﾞｨﾅｰ
			xSql = xSql & ",0 "					'前年実績ﾃﾞｨﾅｰ
			xSql = xSql & ",0 "					'提供率_17時以前
			xSql = xSql & ",0 "					'提供率_17時以降
            xSql = xSql & ",'" & apstrServerName & "'"    'サーバー名
			xSql = xSql & ")"
			'** 実行 **
			objConn.execute xSql,xCnt
			If err<>0 Then
				'エラー
				Call csOutputLogTxt(err.number, "afInsWork1_J_T(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "tar590")
				Exit Function
			End If
		End If		
		
		objRs.MoveNext
	Loop
	
	objRs.Close          

	'「ディナー = 終日 - ランチ」なので、再度UPDATEをかける
	xSql = ""
	xSql = xSql & " UPDATE SVA_業績報告1 "
	xSql = xSql & " SET 客数実績ﾃﾞｨﾅｰ = 客数実績 - 客数実績ﾗﾝﾁ"
	xSql = xSql & "    ,売上実績ﾃﾞｨﾅｰ = 売上実績 - 売上実績ﾗﾝﾁ "
	'** WHERE **
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & "   AND 企業CD = " & aplngKigyoCd
    xSql = xSql & "   AND サーバー名 = '" & apstrServerName & "'"
	'** 実行 **
	objConn.execute xSql,xCnt
	If err<>0 Then
		'エラー
		Call csOutputLogTxt(err.number, "afInsWork1_J_T(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "tar590")
		Exit Function
	End If

	afInsWork1_J_T = True

End Function
%>

<%
Function afInsWork1_J_Z
'************************************************************************
'*  関数名　　: afInsWork1_J_Z
'*  版数　　　: 001
'*  機能概要　: ワーク作成(前年実績データ)
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2005/04/17 Ver 001 版数を001とする  by nishimura
'*			  : Rev 14.12.24 売上金額、税区分を追加 by 内田
'*          　: Rev 19.10.7 No.19_025 業績報告書の値が桁数オーバーした際に＊になる件の改修(s-920)  by 川浪
'************************************************************************
Dim xSql
Dim xCnt
Dim xIdx

On Error Resume Next

	afInsWork1_J_Z = False
	
	'--------------------------------------------------------------------
	'前年実績データを抽出
	'--------------------------------------------------------------------
	'①A_日別売上F抽出から対象日付データを抽出しワークに挿入
	'--------------------------------------------------------------------
	xSql = xSql & "SELECT "
	xSql = xSql & " A_日別売上F.企業CD "
	xSql = xSql & ",M_企業.企業名称 "
	If agOutKbn = "0" Then
	'(店舗別)
		xSql = xSql & ",0 AS 業態地区CD"					
		xSql = xSql & ",'' AS 業態地区名称"	
		xSql = xSql & ",A_日別売上F.店舗CD AS 店舗CD,M_店舗.店舗名称"
		'前年同曜日の日付を今年度の日付に変換
		xSql = xSql & ",CONVERT(VARCHAR,YEAR(DATEADD(d," & agAddZennen & ",A_日別売上F.売上日))) + '/' "
		xSql = xSql & " + SUBSTRING(CONVERT(VARCHAR,100 + MONTH(DATEADD(d," & agAddZennen & ",A_日別売上F.売上日))),2,2) + '/' "
		xSql = xSql & " + SUBSTRING(CONVERT(VARCHAR,100 + DAY(DATEADD(d," & agAddZennen & ",A_日別売上F.売上日))),2,2)"
		xSql = xSql & " AS 売上日"
		'曜日
		xSql = xSql & ",LEFT(DATENAME(WEEKDAY,"
		xSql = xSql & "CONVERT(VARCHAR,YEAR(DATEADD(d," & agAddZennen & ",A_日別売上F.売上日))) + '/' "
		xSql = xSql & " + SUBSTRING(CONVERT(VARCHAR,100 + MONTH(DATEADD(d," & agAddZennen & ",A_日別売上F.売上日))),2,2) + '/' "
		xSql = xSql & " + SUBSTRING(CONVERT(VARCHAR,100 + DAY(DATEADD(d," & agAddZennen & ",A_日別売上F.売上日))),2,2)"
		xSql = xSql & "),1) AS 曜日"
		xSql = xSql & ",A_日別売上F.客数 AS 客数実績"
		xSql = xSql & ",A_日別売上F.組数 AS 組数"
	    Select Case apUriageZeiKbn
	    Case P_CON_JUNURI_ZEIKOMI
    		xSql = xSql & ",A_日別売上F.純売上 + A_日別売上F.消費税 AS 売上実績 "
	    Case P_CON_JUNURI_ZEINUKI
    		xSql = xSql & ",A_日別売上F.純売上 AS 売上実績 "
	    Case P_CON_SOUURI_ZEIKOMI
    		xSql = xSql & ",A_日別売上F.総売上 + A_日別売上F.消費税 + A_日別売上F.値割引税 AS 売上実績 "
	    Case Else
    		xSql = xSql & ",A_日別売上F.総売上 AS 売上実績 "
	    End Select
	Else
	'(地区・業態別)
		If agOutKbn = "1" Then
		'(地区別)
			xSql = xSql & ",M_店舗.地区CD AS 業態地区CD"	'地区コード
			xSql = xSql & ",M_地区.地区名称 AS 業態地区名称"'地区名称
		Else
		'(業態別)
			xSql = xSql & ",M_店舗.業態CD AS 業態地区CD"	'業態コード
			xSql = xSql & ",M_業態.業態名称 AS 業態地区名称"'業態名称
		End If
		xSql = xSql & ",A_日別売上F.店舗CD AS 店舗CD,M_店舗.店舗名称"
		xSql = xSql & ",'" & agDummyDate & "' AS 売上日"
		xSql = xSql & ",'' AS 曜日"	
		xSql = xSql & ",SUM(ISNULL(A_日別売上F.客数,0)) AS 客数実績"
		xSql = xSql & ",SUM(ISNULL(A_日別売上F.組数,0)) AS 組数"
	    Select Case apUriageZeiKbn
	    Case P_CON_JUNURI_ZEIKOMI
    		xSql = xSql & ",SUM(ISNULL(A_日別売上F.純売上 + A_日別売上F.消費税,0)) AS 売上実績 "
	    Case P_CON_JUNURI_ZEINUKI
    		xSql = xSql & ",SUM(ISNULL(A_日別売上F.純売上,0)) AS 売上実績 "
	    Case P_CON_SOUURI_ZEIKOMI
    		xSql = xSql & ",SUM(ISNULL(A_日別売上F.総売上 + A_日別売上F.消費税 + A_日別売上F.値割引税,0)) AS 売上実績 "
	    Case Else
    		xSql = xSql & ",SUM(ISNULL(A_日別売上F.総売上,0)) AS 売上実績 "
	    End Select
	End If
	'既存店区分
	xSql = xSql & ",CASE WHEN ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ開始日付,'" & agDummyDate & "') <= '" & apstrDateF_Z & "'"
	xSql = xSql & "       AND ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ終了日付,'" & agDummyDate2 & "') >= '" & apstrDateT & "'"
	xSql = xSql & "      THEN 1 ELSE 0 END AS 既存店区分 "
	'** FROM **
	xSql = xSql & "  FROM A_日別売上F with ( nolock ) "
	xSql = xSql & "  LEFT JOIN M_店舗 "
	xSql = xSql & "    ON A_日別売上F.企業CD = M_店舗.企業CD "
	xSql = xSql & "   AND A_日別売上F.店舗CD = M_店舗.店舗CD "
	xSql = xSql & "  LEFT JOIN M_店舗詳細 "
	xSql = xSql & "    ON A_日別売上F.企業CD = M_店舗詳細.企業CD "
	xSql = xSql & "   AND A_日別売上F.店舗CD = M_店舗詳細.店舗CD "
	xSql = xSql & "  LEFT JOIN M_企業 "
	xSql = xSql & "    ON A_日別売上F.企業CD = M_企業.企業CD "
	If agOutKbn = "1" Then
	'(地区別)
		xSql = xSql & "  LEFT JOIN M_地区 "
		xSql = xSql & "    ON M_店舗.企業CD = M_地区.企業CD "
		xSql = xSql & "   AND M_店舗.地区CD = M_地区.地区CD "
	ElseIf agOutKbn = "2" Then
	'(業態別)
		xSql = xSql & "  LEFT JOIN M_業態 "
		xSql = xSql & "    ON M_店舗.企業CD = M_業態.企業CD "
		xSql = xSql & "   AND M_店舗.業態CD = M_業態.業態CD "
	End If
	'** WHERE **
	xSql = xSql & "WHERE "
	xSql = xSql & " A_日別売上F.企業CD = " & aplngKigyoCd
	'店舗範囲
	If Trim(apstrTenpoCd) <> "" Then
		xSql = xSql & " AND A_日別売上F.店舗CD IN (" & apstrTenpoCd & ")"
	End If
	'対象日付(前年)
	xSql = xSql & " AND A_日別売上F.売上日 >= '" & apstrDateF_Z & "'"
	xSql = xSql & " AND A_日別売上F.売上日 <= '" & apstrDateT_Z & "'"
	'店舗のみ出力
	xSql = xSql & " AND M_店舗.店舗区分 = 0 "
	If agOutKbn <> "0" Then
	'(地区・業態別)
		xSql = xSql & " GROUP BY "
		xSql = xSql & "  A_日別売上F.企業CD "
		xSql = xSql & " ,A_日別売上F.店舗CD "
		xSql = xSql & " ,M_企業.企業名称 "
		xSql = xSql & " ,M_店舗.店舗名称 "
		xSql = xSql & " ,CASE WHEN ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ開始日付,'" & agDummyDate & "') <= '" & apstrDateF_Z & "'"
		xSql = xSql & "        AND ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ終了日付,'" & agDummyDate2 & "') >= '" & apstrDateT & "'"
		xSql = xSql & "       THEN 1 ELSE 0 END"
		If agOutKbn = "1" Then
		'(地区別)
			xSql = xSql & " ,M_店舗.地区CD "
			xSql = xSql & " ,M_地区.地区名称 "
		Else
		'(業態別)
			xSql = xSql & " ,M_店舗.業態CD "
			xSql = xSql & " ,M_業態.業態名称 "
		End If
	End If
	'** 実行 **
    objRs.Open xSql, objConn
	If err<>0 Then
		Call csOutputLogTxt(err.number, "afInsWork1_J_Z(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "tar590")
		Exit Function
	End If
	If objRs.EOF = False Then
	'対象データ有
		xWork_Exist = 1
	End If
	
	Do Until objRs.EOF
		
		'ワークにUpdate
		xSql = "UPDATE SVA_業績報告1 SET "
		xSql = xSql & " 客数前年 = " & objRs("客数実績")
		xSql = xSql & ",前年実績 = " & objRs("売上実績")
		'** WHERE **
		xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & "   AND 作成日時 = '" & apstrSysDate & "'"
		xSql = xSql & "   AND 企業CD = " & objRs("企業CD")
		xSql = xSql & "   AND 店舗CD = " & objRs("店舗CD")
		xSql = xSql & "   AND 年月日 = '" & objRs("売上日") & "'"
        xSql = xSql & "   AND サーバー名 = '" & apstrServerName & "'"
		'**	実行 **
		objConn.execute xSql,xCnt
		If err<>0 Then
			Call csOutputLogTxt(err.number, "afInsWork1_J_Z(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "tar590")
			Exit Function
		End If
		If xCnt=0 Then
			'ワークにInsert
			xSql = "INSERT INTO SVA_業績報告1 "
			xSql = xSql & "([SESSIONID], [作成日時], [出力区分], [企業CD], [企業名称L]"
			xSql = xSql & ", [業態地区CD], [業態地区名称]"
			xSql = xSql & ", [店舗CD], [店舗名称]"
			xSql = xSql & ", [既存店区分]"
			xSql = xSql & ", [年月日], [曜日], [月度], [期間]"
			xSql = xSql & ", [客数予測]"		 
			xSql = xSql & ", [客数実績]"
			xSql = xSql & ", [客数前年]"		
			xSql = xSql & ", [客数予測ﾗﾝﾁ]"		
			xSql = xSql & ", [客数実績ﾗﾝﾁ]"		
			xSql = xSql & ", [客数前年ﾗﾝﾁ]"		
			xSql = xSql & ", [客数予測ﾃﾞｨﾅｰ]"		
			xSql = xSql & ", [客数実績ﾃﾞｨﾅｰ]"		
			xSql = xSql & ", [客数前年ﾃﾞｨﾅｰ]"		
			xSql = xSql & ", [組数]"
			xSql = xSql & ", [売上予測]"		
			xSql = xSql & ", [売上予算]"		
			xSql = xSql & ", [売上実績]"		
			xSql = xSql & ", [前年実績]"		
			xSql = xSql & ", [売上実績ﾗﾝﾁ]"		
			xSql = xSql & ", [前年実績ﾗﾝﾁ]"		
			xSql = xSql & ", [売上実績ﾃﾞｨﾅｰ]"	
			xSql = xSql & ", [前年実績ﾃﾞｨﾅｰ]"	
			xSql = xSql & ", [提供率_17時以前]"
			xSql = xSql & ", [提供率_17時以降]"
            xSql = xSql & ", [サーバー名]"
			xSql = xSql & ") VALUES ("
			xSql = xSql & "'"  & apstrSessionID & "'"
			xSql = xSql & ",'" & apstrSysDate & "'"
			'出力区分
			If agOutKbn = "0" Then
				xSql = xSql & ",0" 
			Else
				xSql = xSql & ",1"
			End If
			xSql = xSql & ","  & objRs("企業CD")
			xSql = xSql & ",'" & objRs("企業名称") & "'"
			xSql = xSql & ","  & objRs("業態地区CD")
			xSql = xSql & ",'" & objRs("業態地区名称") & "'"
			xSql = xSql & ","  & objRs("店舗CD")
			xSql = xSql & ",'" & objRs("店舗名称") & "'"
			'既存店区分
			xSql = xSql & ","  & objRs("既存店区分")
			xSql = xSql & ",'" & objRs("売上日") & "'"
			'曜日
			xSql = xSql & ",'" & objRs("曜日") & "'"
			'月度
			If agOutKbn = "0" Then
				'店舗別
				xSql = xSql & ",'" & agstrNengetu & "'"
			Else
				xSql = xSql & ",''"
			End If
			'範囲
			xSql = xSql & ",'" & apstrDate & "'"
			xSql = xSql & ",0 "						'客数予測
			xSql = xSql & ",0 "						'客数実績
			xSql = xSql & "," & objRs("客数実績")	'客数前年
			xSql = xSql & ",0 "						'客数予測ﾗﾝﾁ
			xSql = xSql & ",0 "						'客数実績ﾗﾝﾁ
			xSql = xSql & ",0 "						'客数前年ﾗﾝﾁ
			xSql = xSql & ",0 "						'客数予測ﾃﾞｨﾅｰ
			xSql = xSql & ",0 "						'客数実績ﾃﾞｨﾅｰ
			xSql = xSql & ",0 "						'客数前年ﾃﾞｨﾅｰ
			xSql = xSql & ",0 "						'組数
			xSql = xSql & ",0 "						'売上予測
			xSql = xSql & ",0 "						'売上予算
			xSql = xSql & ",0 "						'売上実績
			xSql = xSql & "," & objRs("売上実績")	'前年実績
			xSql = xSql & ",0 "						'売上実績ﾗﾝﾁ
			xSql = xSql & ",0 "						'前年実績ﾗﾝﾁ
			xSql = xSql & ",0 "						'売上実績ﾃﾞｨﾅｰ
			xSql = xSql & ",0 "						'前年実績ﾃﾞｨﾅｰ
			xSql = xSql & ",0 "						'提供率_17時以前
			xSql = xSql & ",0 "						'提供率_17時以降
            xSql = xSql & ",'" & apstrServerName & "'"    'サーバー名
			xSql = xSql & ")"
			'** 実行 **
			objConn.execute xSql,xCnt
			If err<>0 Then
				'エラー
				Call csOutputLogTxt(err.number, "afInsWork1_J_Z(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "tar590")
				Call asErrorHTML(99)
				Exit Function
			End If
		End If		
		
		objRs.MoveNext
	Loop
	
	objRs.Close      	
	
	'--------------------------------------------------------------------
	'②A_日別売上F抽出から対象日付(ﾗﾝﾁﾀｲﾑ・ﾃﾞｨﾅｰﾀｲﾑ)データを抽出し
	'  ワークに挿入
	'--------------------------------------------------------------------
	xSql = "SELECT "
	xSql = xSql & "   A_日別時間売上F.企業CD "
	xSql = xSql & " , M_企業.企業名称 "
	If agOutKbn = "0" Then
	'(店舗別)
		xSql = xSql & " , 0 AS 業態地区CD "
		xSql = xSql & " , '' AS 業態地区名称 "
		xSql = xSql & " , A_日別時間売上F.店舗CD AS 店舗CD "
		xSql = xSql & " , M_店舗.店舗名称 "
		'前年同曜日の日付を今年度の日付に変換
		xSql = xSql & " , CONVERT(VARCHAR,YEAR(DATEADD(d," & agAddZennen & ",A_日別時間売上F.売上日))) + '/' "
		xSql = xSql & " + SUBSTRING(CONVERT(VARCHAR,100 + MONTH(DATEADD(d," & agAddZennen & ",A_日別時間売上F.売上日))),2,2) + '/' "
		xSql = xSql & " + SUBSTRING(CONVERT(VARCHAR,100 + DAY(DATEADD(d," & agAddZennen & ",A_日別時間売上F.売上日))),2,2)"
		xSql = xSql & " AS 売上日"
		'曜日
		xSql = xSql & " , LEFT(DATENAME(WEEKDAY,"
		xSql = xSql & "CONVERT(VARCHAR,YEAR(DATEADD(d," & agAddZennen & ",A_日別時間売上F.売上日))) + '/' "
		xSql = xSql & " + SUBSTRING(CONVERT(VARCHAR,100 + MONTH(DATEADD(d," & agAddZennen & ",A_日別時間売上F.売上日))),2,2) + '/' "
		xSql = xSql & " + SUBSTRING(CONVERT(VARCHAR,100 + DAY(DATEADD(d," & agAddZennen & ",A_日別時間売上F.売上日))),2,2)"
		xSql = xSql & "),1) AS 曜日"
	Else
	'(地区・業態別)
		If agOutKbn = "1" Then
		'(地区別)
			xSql = xSql & " , M_店舗.地区CD AS 業態地区CD "		'地区コード
			xSql = xSql & " , M_地区.地区名称 AS 業態地区名称 "	'地区名称
		Else
		'(業態別)
			xSql = xSql & " , M_店舗.業態CD AS 業態地区CD "		'業態コード
			xSql = xSql & " , M_業態.業態名称 AS 業態地区名称 "	'業態名称
		End If
		xSql = xSql & " , A_日別時間売上F.店舗CD AS 店舗CD "
		xSql = xSql & " , M_店舗.店舗名称 "
		xSql = xSql & " , '" & agDummyDate & "' AS 売上日 "
		xSql = xSql & " , '' AS 曜日 "
	End If
	'ランチタイム客数
	xSql = xSql & " ,  CASE WHEN ISNULL(M_売上業態基本.出力時間区分, M_売上基本.出力時間区分) = 0 "
				'精算客数
	xSql = xSql & "         THEN SUM(ISNULL( "
	xSql = xSql & "    CASE WHEN "
	xSql = xSql & "       CASE WHEN SUBSTRING(ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間),1,2) <= SUBSTRING('" & agDinnerTime & "',1,2) "
	xSql = xSql & "            THEN CASE WHEN "
	xSql = xSql & "                      時間 * 60 + 分 >= SUBSTRING(ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間),1,2) * 60 + SUBSTRING(ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間),4,2) "
	xSql = xSql & "                  AND 時間 * 60 + 分 <  SUBSTRING('" & agDinnerTime & "',1,2) * 60 + SUBSTRING('" & agDinnerTime & "',4,2) "
	xSql = xSql & "                      THEN 'OK' ELSE 'NG' END "
	xSql = xSql & "            ELSE CASE WHEN ( "
	xSql = xSql & "                      時間 * 60 + 分 >= SUBSTRING(ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間),1,2) * 60 + SUBSTRING(ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間),4,2) "
	xSql = xSql & "                   OR 時間 * 60 + 分 <  SUBSTRING('" & agDinnerTime & "',1,2) * 60 + SUBSTRING('" & agDinnerTime & "',4,2) "
	xSql = xSql & "                           ) "
	xSql = xSql & "                      THEN 'OK' ELSE 'NG' END "
	xSql = xSql & "            END = 'OK' "
	xSql = xSql & "        THEN "
	xSql = xSql & "             S客数 "
	xSql = xSql & "        ELSE "
	xSql = xSql & "             0 "
	xSql = xSql & "        END "
	xSql = xSql & "                          , 0)) "
				'オーダー客数
	xSql = xSql & "         ELSE SUM(ISNULL( "
	xSql = xSql & "    CASE WHEN "
	xSql = xSql & "       CASE WHEN SUBSTRING(ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間),1,2) <= SUBSTRING('" & agDinnerTime & "',1,2) "
	xSql = xSql & "            THEN CASE WHEN "
	xSql = xSql & "                      時間 * 60 + 分 >= SUBSTRING(ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間),1,2) * 60 + SUBSTRING(ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間),4,2) "
	xSql = xSql & "                  AND 時間 * 60 + 分 <  SUBSTRING('" & agDinnerTime & "',1,2) * 60 + SUBSTRING('" & agDinnerTime & "',4,2) "
	xSql = xSql & "                      THEN 'OK' ELSE 'NG' END "
	xSql = xSql & "            ELSE CASE WHEN ( "
	xSql = xSql & "                      時間 * 60 + 分 >= SUBSTRING(ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間),1,2) * 60 + SUBSTRING(ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間),4,2) "
	xSql = xSql & "                   OR 時間 * 60 + 分 <  SUBSTRING('" & agDinnerTime & "',1,2) * 60 + SUBSTRING('" & agDinnerTime & "',4,2) "
	xSql = xSql & "                           ) "
	xSql = xSql & "                      THEN 'OK' ELSE 'NG' END "
	xSql = xSql & "            END = 'OK' "
	xSql = xSql & "        THEN "
	xSql = xSql & "             O客数 "
	xSql = xSql & "        ELSE "
	xSql = xSql & "             0 "
	xSql = xSql & "        END "
	xSql = xSql & "                         , 0)) "
	xSql = xSql & "    END AS 客数 "
	'ランチタイム金額
	xSql = xSql & " ,  CASE WHEN ISNULL(M_売上業態基本.出力時間区分, M_売上基本.出力時間区分) = 0 "
				'精算金額
	xSql = xSql & "         THEN SUM(ISNULL( "
	xSql = xSql & "    CASE WHEN "
	xSql = xSql & "       CASE WHEN SUBSTRING(ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間),1,2) <= SUBSTRING('" & agDinnerTime & "',1,2) "
	xSql = xSql & "            THEN CASE WHEN "
	xSql = xSql & "                      時間 * 60 + 分 >= SUBSTRING(ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間),1,2) * 60 + SUBSTRING(ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間),4,2) "
	xSql = xSql & "                  AND 時間 * 60 + 分 <  SUBSTRING('" & agDinnerTime & "',1,2) * 60 + SUBSTRING('" & agDinnerTime & "',4,2) "
	xSql = xSql & "                      THEN 'OK' ELSE 'NG' END "
	xSql = xSql & "            ELSE CASE WHEN ( "
	xSql = xSql & "                      時間 * 60 + 分 >= SUBSTRING(ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間),1,2) * 60 + SUBSTRING(ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間),4,2) "
	xSql = xSql & "                   OR 時間 * 60 + 分 <  SUBSTRING('" & agDinnerTime & "',1,2) * 60 + SUBSTRING('" & agDinnerTime & "',4,2) "
	xSql = xSql & "                           ) "
	xSql = xSql & "                      THEN 'OK' ELSE 'NG' END "
	xSql = xSql & "            END = 'OK' "
	xSql = xSql & "        THEN "
	xSql = xSql & "             S金額 "
	xSql = xSql & "        ELSE "
	xSql = xSql & "             0 "
	xSql = xSql & "        END "
	xSql = xSql & "                          , 0)) "
				'オーダー金額
	xSql = xSql & "         ELSE SUM(ISNULL( "
	xSql = xSql & "    CASE WHEN "
	xSql = xSql & "       CASE WHEN SUBSTRING(ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間),1,2) <= SUBSTRING('" & agDinnerTime & "',1,2) "
	xSql = xSql & "            THEN CASE WHEN "
	xSql = xSql & "                      時間 * 60 + 分 >= SUBSTRING(ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間),1,2) * 60 + SUBSTRING(ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間),4,2) "
	xSql = xSql & "                  AND 時間 * 60 + 分 <  SUBSTRING('" & agDinnerTime & "',1,2) * 60 + SUBSTRING('" & agDinnerTime & "',4,2) "
	xSql = xSql & "                      THEN 'OK' ELSE 'NG' END "
	xSql = xSql & "            ELSE CASE WHEN ( "
	xSql = xSql & "                      時間 * 60 + 分 >= SUBSTRING(ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間),1,2) * 60 + SUBSTRING(ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間),4,2) "
	xSql = xSql & "                   OR 時間 * 60 + 分 <  SUBSTRING('" & agDinnerTime & "',1,2) * 60 + SUBSTRING('" & agDinnerTime & "',4,2) "
	xSql = xSql & "                           ) "
	xSql = xSql & "                      THEN 'OK' ELSE 'NG' END "
	xSql = xSql & "            END = 'OK' "
	xSql = xSql & "        THEN "
	xSql = xSql & "             O金額 "
	xSql = xSql & "        ELSE "
	xSql = xSql & "             0 "
	xSql = xSql & "        END "
	xSql = xSql & "                         , 0)) "
	xSql = xSql & "    END AS 金額 "
	'既存店区分
	xSql = xSql & " , CASE WHEN ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ開始日付,'" & agDummyDate & "') <= '" & apstrDateF_Z & "'"
	xSql = xSql & "         AND ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ終了日付,'" & agDummyDate2 & "') >= '" & apstrDateT & "'"
	xSql = xSql & "        THEN 1 ELSE 0 END AS 既存店区分 "
	'** FROM **
	xSql = xSql & "  FROM A_日別時間売上F with ( nolock ) "
	xSql = xSql & "  LEFT JOIN M_店舗 "
	xSql = xSql & "    ON A_日別時間売上F.企業CD = M_店舗.企業CD "
	xSql = xSql & "   AND A_日別時間売上F.店舗CD = M_店舗.店舗CD "
	xSql = xSql & "  LEFT JOIN M_店舗詳細 "
	xSql = xSql & "    ON A_日別時間売上F.企業CD = M_店舗詳細.企業CD "
	xSql = xSql & "   AND A_日別時間売上F.店舗CD = M_店舗詳細.店舗CD "
	xSql = xSql & "  LEFT JOIN M_企業 "
	xSql = xSql & "    ON A_日別時間売上F.企業CD = M_企業.企業CD "
	xSql = xSql & "  LEFT JOIN M_売上基本 "
	xSql = xSql & "    ON M_店舗.企業CD = M_売上基本.企業CD "
	xSql = xSql & "  LEFT JOIN M_売上業態基本 "
	xSql = xSql & "    ON M_店舗.企業CD = M_売上業態基本.企業CD "
	xSql = xSql & "   AND M_店舗.業態CD = M_売上業態基本.業態CD "
	If agOutKbn = "1" Then
	'(地区別)
		xSql = xSql & "  LEFT JOIN M_地区 "
		xSql = xSql & "    ON M_店舗.企業CD = M_地区.企業CD "
		xSql = xSql & "   AND M_店舗.地区CD = M_地区.地区CD "
	ElseIf agOutKbn = "2" Then
	'(業態別)
		xSql = xSql & "  LEFT JOIN M_業態 "
		xSql = xSql & "    ON M_店舗.企業CD = M_業態.企業CD "
		xSql = xSql & "   AND M_店舗.業態CD = M_業態.業態CD "
	End If
	'** WEHRE **
	xSql = xSql & "WHERE "
	xSql = xSql & " A_日別時間売上F.企業CD = " & aplngKigyoCd
	'店舗範囲
	If Trim(apstrTenpoCd) <> "" Then
		xSql = xSql & "   AND A_日別時間売上F.店舗CD IN (" & apstrTenpoCd & ")"
	End If
	'対象日付
	xSql = xSql & "   AND A_日別時間売上F.売上日 >= '" & apstrDateF_Z & "'"
	xSql = xSql & "   AND A_日別時間売上F.売上日 <= '" & apstrDateT_Z & "'"
	'店舗のみ出力
	xSql = xSql & "   AND M_店舗.店舗区分 = 0 "
	xSql = xSql & " GROUP BY "
	'既存店区分
	xSql = xSql & " CASE WHEN ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ開始日付,'" & agDummyDate & "') <= '" & apstrDateF_Z & "'"
	xSql = xSql & "       AND ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ終了日付,'" & agDummyDate2 & "') >= '" & apstrDateT & "'"
	xSql = xSql & "      THEN 1 ELSE 0 END , "
	If agOutKbn = "0" Then
	'(店舗別)
		xSql = xSql & "   A_日別時間売上F.企業CD "
		xSql = xSql & " , A_日別時間売上F.店舗CD "
		xSql = xSql & " , A_日別時間売上F.売上日 "
		xSql = xSql & " , M_企業.企業名称 "
		xSql = xSql & " , M_店舗.店舗名称 "
	Else
	'(地区・業態別)
		xSql = xSql & "   A_日別時間売上F.企業CD "
		xSql = xSql & " , A_日別時間売上F.店舗CD "
		xSql = xSql & " , M_企業.企業名称 "
		xSql = xSql & " , M_店舗.店舗名称 "
		If agOutKbn = "1" Then
		'(地区別)
			xSql = xSql & " , M_店舗.地区CD "
			xSql = xSql & " , M_地区.地区名称 "
		Else
		'(業態別)
			xSql = xSql & " , M_店舗.業態CD "
			xSql = xSql & " , M_業態.業態名称 "
		End If
	End If
	xSql = xSql & " , ISNULL(M_売上業態基本.出力時間区分, M_売上基本.出力時間区分) "
	xSql = xSql & " , ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間) "
    objRs.Open xSql, objConn
	If err<>0 Then
		Call csOutputLogTxt(err.number, "afInsWork1_J_Z(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "tar590")
		Exit Function
	End If
	If objRs.EOF = False Then
		'対象データ有
		xWork_Exist = 1
	End If
	
	Do Until objRs.EOF

		'ワークにUpdate
		xSql = "UPDATE SVA_業績報告1 SET "
		xSql = xSql & " 客数前年ﾗﾝﾁ = " & objRs("客数")
		xSql = xSql & ",客数前年ﾃﾞｨﾅｰ = 客数前年 - " & objRs("客数")
		xSql = xSql & ",前年実績ﾗﾝﾁ = " & objRs("金額")
		xSql = xSql & ",前年実績ﾃﾞｨﾅｰ = 前年実績 - " & objRs("金額")
		'** WHERE **
		xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & "   AND 作成日時 = '" & apstrSysDate & "'"
		xSql = xSql & "   AND 企業CD = " & objRs("企業CD")
		xSql = xSql & "   AND 店舗CD = " & objRs("店舗CD")
		xSql = xSql & "   AND 年月日 = '" & objRs("売上日") & "'"
        xSql = xSql & "   AND サーバー名 = '" & apstrServerName & "'"
		'** 実行 **
		objConn.execute xSql,xCnt
		If err<>0 Then
			Call csOutputLogTxt(err.number, "afInsWork1_J_Z(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "tar590")
			Exit Function
		End If
		If xCnt=0 Then
			'ワークにInsert
			xSql = "INSERT INTO SVA_業績報告1 "
			xSql = xSql & "([SESSIONID], [作成日時], [出力区分], [企業CD], [企業名称L]"
			xSql = xSql & ", [業態地区CD],[業態地区名称]"
			xSql = xSql & ", [店舗CD], [店舗名称]"
			xSql = xSql & ", [既存店区分]"
			xSql = xSql & ", [年月日], [曜日], [月度], [期間]"
			xSql = xSql & ", [客数予測]"
			xSql = xSql & ", [客数実績]"
			xSql = xSql & ", [客数前年]"
			xSql = xSql & ", [客数予測ﾗﾝﾁ]"
			xSql = xSql & ", [客数実績ﾗﾝﾁ]"
			xSql = xSql & ", [客数前年ﾗﾝﾁ]"
			xSql = xSql & ", [客数予測ﾃﾞｨﾅｰ]"
			xSql = xSql & ", [客数実績ﾃﾞｨﾅｰ]"
			xSql = xSql & ", [客数前年ﾃﾞｨﾅｰ]"
			xSql = xSql & ", [組数]"
			xSql = xSql & ", [売上予測]"
			xSql = xSql & ", [売上予算]"
			xSql = xSql & ", [売上実績]"
			xSql = xSql & ", [前年実績]"
			xSql = xSql & ", [売上実績ﾗﾝﾁ]"
			xSql = xSql & ", [前年実績ﾗﾝﾁ]"
			xSql = xSql & ", [売上実績ﾃﾞｨﾅｰ]"
			xSql = xSql & ", [前年実績ﾃﾞｨﾅｰ]"
			xSql = xSql & ", [提供率_17時以前]"
			xSql = xSql & ", [提供率_17時以降]"
            xSql = xSql & ", [サーバー名]"
			xSql = xSql & ") VALUES ("
			xSql = xSql & "'"  & apstrSessionID & "'"
			xSql = xSql & ",'" & apstrSysDate & "'"
			'出力区分
			If agOutKbn = "0" Then
				xSql = xSql & ",0 "
			Else
				xSql = xSql & ",1 "
			End If
			xSql = xSql & ","  & objRs("企業CD")
			xSql = xSql & ",'" & objRs("企業名称") & "'"
			xSql = xSql & ",0 "					'業態地区コード
			xSql = xSql & ",NULL "				'業態地区名称
			xSql = xSql & ","  & objRs("店舗CD")
			xSql = xSql & ",'" & objRs("店舗名称") & "'"
			'既存店区分
			xSql = xSql & ","  & objRs("既存店区分")
			xSql = xSql & ",'" & objRs("売上日") & "'"
			'曜日
			xSql = xSql & ",'" & objRs("曜日") & "'"
			'月度
			If agOutKbn = "0" Then
				'店舗別
				xSql = xSql & ",'" & agstrNengetu & "'"
			Else
				xSql = xSql & ",''"
			End If
			'範囲
			xSql = xSql & ",'" & apstrDate & "'"
			xSql = xSql & ",0 "					'客数予測
			xSql = xSql & ",0 "					'客数実績
			xSql = xSql & ",0 "					'客数前年
			xSql = xSql & ",0 "					'客数予測ﾗﾝﾁ
			xSql = xSql & ",0 "					'客数実績ﾗﾝﾁ
			xSql = xSql & "," & objRs("客数")	'客数前年ﾗﾝﾁ
			xSql = xSql & ",0 "					'客数予測ﾃﾞｨﾅｰ
			xSql = xSql & ",0 "					'客数実績ﾃﾞｨﾅｰ
			xSql = xSql & ",-" & objRs("客数")	'客数前年ﾃﾞｨﾅｰ
			xSql = xSql & ",0 "					'組数
			xSql = xSql & ",0 "					'売上予測
			xSql = xSql & ",0 "					'売上予算
			xSql = xSql & ",0 "					'売上実績
			xSql = xSql & ",0 "					'前年実績 
			xSql = xSql & ",0 "					'売上実績ﾗﾝﾁ
			xSql = xSql & "," & objRs("金額")	'前年実績ﾗﾝﾁ
			xSql = xSql & ",0 "					'売上実績ﾃﾞｨﾅｰ
			xSql = xSql & ",-" & objRs("金額")	'前年実績ﾃﾞｨﾅｰ
			xSql = xSql & ",0 "					'提供率_17時以前
			xSql = xSql & ",0 "					'提供率_17時以降
             xSql = xSql & ",'" & apstrServerName & "'"    'サーバー名
			xSql = xSql & ")"
			'** 実行 **
			objConn.execute xSql,xCnt
			'エラー
			If err<>0 Then
				Call csOutputLogTxt(err.number, "afInsWork1_J_Z(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "tar590")
				Exit Function
			End If
		End If
		
		objRs.MoveNext
	Loop
	
	objRs.Close

	'「ディナー = 終日 - ランチ」なので、再度UPDATEをかける
	xSql = ""
	xSql = xSql & " UPDATE SVA_業績報告1 "
	xSql = xSql & " SET 客数前年ﾃﾞｨﾅｰ = 客数前年 - 客数前年ﾗﾝﾁ "
	xSql = xSql & "    ,前年実績ﾃﾞｨﾅｰ = 前年実績 - 前年実績ﾗﾝﾁ "
	'** WHERE **
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & "   AND 企業CD = " & aplngKigyoCd
    xSql = xSql & "   AND サーバー名 = '" & apstrServerName & "'"
	'** 実行 **
	objConn.execute xSql,xCnt
	If err<>0 Then
		'エラー
		Call csOutputLogTxt(err.number, "afInsWork1_J_T(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "tar590")
		Exit Function
	End If

	afInsWork1_J_Z = True

End Function
%>

<%
Function afInsWork1_YSK
'************************************************************************
'*  関数名　　: afInsWork1_YSK
'*  版数　　　: 001
'*  機能概要　: ワーク作成(当年予測データ)
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2005/04/17 Ver 001 版数を001とする  by nishimura
'*          　: Rev 19.10.7 No.19_025 業績報告書の値が桁数オーバーした際に＊になる件の改修(s-920)  by 川浪
'************************************************************************
Dim xSql
Dim xCnt
Dim xIdx

On Error Resume Next

	afInsWork1_YSK = False
	
	'--------------------------------------------------------------------
	'当年予測データを抽出
	'--------------------------------------------------------------------
	'①A_日別売上予測F抽出から対象日付データを抽出しワークに挿入
	'--------------------------------------------------------------------
	xSql = xSql & "SELECT "
	xSql = xSql & " A_日別売上予測F.企業CD"
	xSql = xSql & ",M_企業.企業名称"
	If agOutKbn = "0" Then
	'(店舗別)
		xSql = xSql & ",0 AS 業態地区CD"
		xSql = xSql & ",'' AS 業態地区名称"	
		xSql = xSql & ",A_日別売上予測F.店舗CD AS 店舗CD"
		xSql = xSql & ",M_店舗.店舗名称"
		xSql = xSql & ",A_日別売上予測F.売上日"
		'曜日
		xSql = xSql & ",LEFT(DATENAME(WEEKDAY,A_日別売上予測F.売上日),1) AS 曜日"
		xSql = xSql & ",A_日別売上予測F.客数 AS 客数"
		xSql = xSql & ",A_日別売上予測F.金額 AS 金額 "
	Else
		If agOutKbn = "1" Then
		'(地区別)
			xSql = xSql & ",M_店舗.地区CD AS 業態地区CD"	'地区コード
			xSql = xSql & ",M_地区.地区名称 AS 業態地区名称"'地区名称
		Else
		'(業態別)
			xSql = xSql & ",M_店舗.業態CD AS 業態地区CD"	'業態コード
			xSql = xSql & ",M_業態.業態名称 AS 業態地区名称"'業態名称
		End If
		xSql = xSql & ",A_日別売上予測F.店舗CD AS 店舗CD,M_店舗.店舗名称"
		xSql = xSql & ",'" & agDummyDate & "' AS 売上日"
		xSql = xSql & ",'' AS 曜日"	
		xSql = xSql & ",SUM(ISNULL(A_日別売上予測F.客数,0)) AS 客数"
		xSql = xSql & ",SUM(ISNULL(A_日別売上予測F.金額,0)) AS 金額 "
	End If
	'既存店区分
	xSql = xSql & ",CASE WHEN ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ開始日付,'" & agDummyDate & "') <= '" & apstrDateF_Z & "'"
	xSql = xSql & "	      AND ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ終了日付,'" & agDummyDate2 & "') >= '" & apstrDateT & "'"
	xSql = xSql & "      THEN 1 ELSE 0 END AS 既存店区分 "
	'** FROM **
	xSql = xSql & "  FROM A_日別売上予測F with ( nolock ) "
	xSql = xSql & "  LEFT JOIN M_店舗 "
	xSql = xSql & "    ON A_日別売上予測F.企業CD = M_店舗.企業CD "
	xSql = xSql & "   AND A_日別売上予測F.店舗CD = M_店舗.店舗CD "
	xSql = xSql & "  LEFT JOIN M_店舗詳細 "
	xSql = xSql & "    ON A_日別売上予測F.企業CD = M_店舗詳細.企業CD "
	xSql = xSql & "   AND A_日別売上予測F.店舗CD = M_店舗詳細.店舗CD "
	xSql = xSql & "  LEFT JOIN M_企業 "
	xSql = xSql & "    ON A_日別売上予測F.企業CD = M_企業.企業CD "
	If agOutKbn = "1" Then
	'(地区別)
		xSql = xSql & "  LEFT JOIN M_地区 "
		xSql = xSql & "    ON M_店舗.企業CD = M_地区.企業CD "
		xSql = xSql & "   AND M_店舗.地区CD = M_地区.地区CD "
	Elseif agOutKbn = "2" Then
	'(業態別)
		xSql = xSql & "  LEFT JOIN M_業態 "
		xSql = xSql & "    ON M_店舗.企業CD = M_業態.企業CD "
		xSql = xSql & "   AND M_店舗.業態CD = M_業態.業態CD "
	End If
	'** WHERE **
	xSql = xSql & "WHERE "
	xSql = xSql & " A_日別売上予測F.企業CD = " & aplngKigyoCd
	'店舗範囲
	If trim(apstrTenpoCd) <> "" Then
		xSql = xSql & " AND A_日別売上予測F.店舗CD IN (" & apstrTenpoCd & ")"
	End If
	'対象日付
	xSql = xSql & " AND A_日別売上予測F.売上日 >= '" & apstrDateF & "'"
	xSql = xSql & " AND A_日別売上予測F.売上日 <= '" & apstrDateT & "'"
	'店舗のみ出力
	xSql = xSql & " AND M_店舗.店舗区分 = 0 "
	If agOutKbn <> "0" Then
	'(業態・地区別)
		xSql = xSql & " GROUP BY "
		xSql = xSql & " A_日別売上予測F.企業CD "
		xSql = xSql & ",A_日別売上予測F.店舗CD "
		xSql = xSql & ",M_企業.企業名称 "
		xSql = xSql & ",M_店舗.店舗名称 "
		'既存店区分
		xSql = xSql & ",CASE WHEN ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ開始日付,'" & agDummyDate & "') <= '" & apstrDateF_Z & "'"
		xSql = xSql & "       AND ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ終了日付,'" & agDummyDate2 & "') >= '" & apstrDateT & "'"
		xSql = xSql & "      THEN 1 ELSE 0 END "
		If agOutKbn = "1" Then
		'(地区別)
			xSql = xSql & ",M_店舗.地区CD "
			xSql = xSql & ",M_地区.地区名称 "
		Else
		'(業態別)
			xSql = xSql & ",M_店舗.業態CD "
			xSql = xSql & ",M_業態.業態名称 "
		End If
	End If
	'** 実行 **
    objRs.Open xSql, objConn
	If err<>0 Then
		Call csOutputLogTxt(err.number, "afInsWork1_YSK(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "tar590")
		Exit Function
	End If
	If objRs.EOF = False Then
		'対象データ有
		xWork_Exist = 1
	End If
	
	Do Until objRs.EOF
		
		'ワークにUpdate
		xSql = "UPDATE SVA_業績報告1 SET "
		xSql = xSql & " 客数予測 = " & objRs("客数")
		xSql = xSql & ",売上予測 = " & objRs("金額")
		xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & "   AND 作成日時 = '" & apstrSysDate & "'"
		xSql = xSql & "   AND 企業CD = " & objRs("企業CD")
		xSql = xSql & "   AND 店舗CD = " & objRs("店舗CD")
		xSql = xSql & "   AND 年月日 = '" & objRs("売上日") & "'"
        xSql = xSql & "   AND サーバー名 = '" & apstrServerName & "'"
		'** 実行 **
		objConn.execute xSql,xCnt
		If err<>0 Then
			Call csOutputLogTxt(err.number, "afInsWork1_YSK(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "tar590")
			Exit Function
		End If
		If xCnt=0 Then
			'ワークにInsert
			xSql = "INSERT INTO SVA_業績報告1 "
			xSql = xSql & "([SESSIONID], [作成日時], [出力区分], [企業CD], [企業名称L]"
			xSql = xSql & ", [業態地区CD], [業態地区名称]"
			xSql = xSql & ", [店舗CD], [店舗名称]"
			xSql = xSql & ", [既存店区分]"
			xSql = xSql & ", [年月日], [曜日], [月度], [期間]"
			xSql = xSql & ", [客数予測]"
			xSql = xSql & ", [客数実績]"
			xSql = xSql & ", [客数前年]"
			xSql = xSql & ", [客数予測ﾗﾝﾁ]"
			xSql = xSql & ", [客数実績ﾗﾝﾁ]"
			xSql = xSql & ", [客数前年ﾗﾝﾁ]"
			xSql = xSql & ", [客数予測ﾃﾞｨﾅｰ]"
			xSql = xSql & ", [客数実績ﾃﾞｨﾅｰ]"
			xSql = xSql & ", [客数前年ﾃﾞｨﾅｰ]"
			xSql = xSql & ", [組数]"
			xSql = xSql & ", [売上予測]"
			xSql = xSql & ", [売上予算]"
			xSql = xSql & ", [売上実績]"
			xSql = xSql & ", [前年実績]"
			xSql = xSql & ", [売上実績ﾗﾝﾁ]"
			xSql = xSql & ", [前年実績ﾗﾝﾁ]"
			xSql = xSql & ", [売上実績ﾃﾞｨﾅｰ]"
			xSql = xSql & ", [前年実績ﾃﾞｨﾅｰ]"
			xSql = xSql & ", [提供率_17時以前]"
			xSql = xSql & ", [提供率_17時以降]"
            xSql = xSql & ", [サーバー名]"
			xSql = xSql & ") VALUES ("
			xSql = xSql & "'"  & apstrSessionID & "'"
			xSql = xSql & ",'" & apstrSysDate & "'"
			'出力区分
			If agOutKbn = "0" Then
				xSql = xSql & ",0 "
			Else
				xSql = xSql & ",1 "
			End If
			xSql = xSql & ","  & objRs("企業CD")
			xSql = xSql & ",'" & objRs("企業名称") & "'"
			xSql = xSql & ","  & objRs("業態地区CD")
			xSql = xSql & ",'" & objRs("業態地区名称") & "'"
			xSql = xSql & ","  & objRs("店舗CD")
			xSql = xSql & ",'" & objRs("店舗名称") & "'"
			'既存店区分
			xSql = xSql & ","  & objRs("既存店区分")
			xSql = xSql & ",'" & objRs("売上日") & "'"
			'曜日
			xSql = xSql & ",'" & objRs("曜日") & "'"
			'月度
			If agOutKbn = "0" Then
				'店舗別
				xSql = xSql & ",'" & agstrNengetu & "'"
			Else
				xSql = xSql & ",''"
			End If
			'範囲
			xSql = xSql & ",'" & apstrDate & "'"
			xSql = xSql & "," & objRs("客数")		'客数予測
			xSql = xSql & ",0 "						'客数実績
			xSql = xSql & ",0 "						'客数前年
			xSql = xSql & ",0 "						'客数予測ﾗﾝﾁ
			xSql = xSql & ",0 "						'客数実績ﾗﾝﾁ
			xSql = xSql & ",0 "						'客数前年ﾗﾝﾁ
			xSql = xSql & ",0 "						'客数予測ﾃﾞｨﾅｰ
			xSql = xSql & ",0 "						'客数実績ﾃﾞｨﾅｰ
			xSql = xSql & ",0 "						'客数前年ﾃﾞｨﾅｰ
			xSql = xSql & ",0 "						'組数
			xSql = xSql & "," & objRs("金額")		'売上予測
			xSql = xSql & ",0 "						'売上予算
			xSql = xSql & ",0 "						'売上実績
			xSql = xSql & ",0 "						'前年実績
			xSql = xSql & ",0 "						'売上実績ﾗﾝﾁ
			xSql = xSql & ",0 "						'前年実績ﾗﾝﾁ
			xSql = xSql & ",0 "						'売上実績ﾃﾞｨﾅｰ
			xSql = xSql & ",0 "						'前年実績ﾃﾞｨﾅｰ
			xSql = xSql & ",0 "						'提供率_17時以前
			xSql = xSql & ",0 "						'提供率_17時以降
            xSql = xSql & ",'" & apstrServerName & "'"    'サーバー名
			xSql = xSql & ")"
			'** 実行 **
			objConn.execute xSql,xCnt
			'エラー
			If err<>0 Then
				Call csOutputLogTxt(err.number, "afInsWork1_YSK(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "tar590")
				Call asErrorHTML(99)
				Exit Function
			End If
		End If
		
		objRs.MoveNext
	Loop
	
	objRs.Close      	
	
	'--------------------------------------------------------------------
	'②A_日別時間売上予測F抽出から対象日付(ﾗﾝﾁﾀｲﾑ・ﾃﾞｨﾅｰﾀｲﾑ)データを抽出し
	'  ワークに挿入
	'--------------------------------------------------------------------
	xSql = "SELECT "
	xSql = xSql & "   A_日別時間売上予測F.企業CD "
	xSql = xSql & " , M_企業.企業名称 "
	If agOutKbn = "0" Then
	'(店舗別)
		xSql = xSql & " , 0 AS 業態地区CD "
		xSql = xSql & " , '' AS 業態地区名称 "
		xSql = xSql & " , A_日別時間売上予測F.店舗CD AS 店舗CD "
		xSql = xSql & " , M_店舗.店舗名称 "
		xSql = xSql & " , A_日別時間売上予測F.売上日 "
		'曜日
		xSql = xSql & " , LEFT(DATENAME(WEEKDAY,A_日別時間売上予測F.売上日),1) AS 曜日 "
	Else
	'(地区・業態別)
		If agOutKbn = "1" Then
		'(地区別)
			xSql = xSql & " , M_店舗.地区CD AS 業態地区CD "		'地区コード
			xSql = xSql & " , M_地区.地区名称 AS 業態地区名称 "	'地区名称
		Else
		'(業態別)
			xSql = xSql & " , M_店舗.業態CD AS 業態地区CD "		'業態コード
			xSql = xSql & " , M_業態.業態名称 AS 業態地区名称 "	'業態名称
		End If
		xSql = xSql & " , A_日別時間売上予測F.店舗CD AS 店舗CD "
		xSql = xSql & " , M_店舗.店舗名称 "
		xSql = xSql & " , '" & agDummyDate & "' AS 売上日 "
		xSql = xSql & " , '' AS 曜日 "
	End If
	'ランチタイム客数
	xSql = xSql & " , SUM(ISNULL( "
	xSql = xSql & "    CASE WHEN "
	xSql = xSql & "       CASE WHEN SUBSTRING(ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間),1,2) <= SUBSTRING('" & agDinnerTime & "',1,2) "
	xSql = xSql & "            THEN CASE WHEN "
	xSql = xSql & "                      時間 * 60 + 分 >= SUBSTRING(ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間),1,2) * 60 + SUBSTRING(ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間),4,2) "
	xSql = xSql & "                  AND 時間 * 60 + 分 <  SUBSTRING('" & agDinnerTime & "',1,2) * 60 + SUBSTRING('" & agDinnerTime & "',4,2) "
	xSql = xSql & "                      THEN 'OK' ELSE 'NG' END "
	xSql = xSql & "            ELSE CASE WHEN ( "
	xSql = xSql & "                      時間 * 60 + 分 >= SUBSTRING(ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間),1,2) * 60 + SUBSTRING(ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間),4,2) "
	xSql = xSql & "                   OR 時間 * 60 + 分 <  SUBSTRING('" & agDinnerTime & "',1,2) * 60 + SUBSTRING('" & agDinnerTime & "',4,2) "
	xSql = xSql & "                           ) "
	xSql = xSql & "                      THEN 'OK' ELSE 'NG' END "
	xSql = xSql & "            END = 'OK' "
	xSql = xSql & "         THEN "
	xSql = xSql & "             客数 "
	xSql = xSql & "         ELSE "
	xSql = xSql & "             0 "
	xSql = xSql & "    END "
	xSql = xSql & "                          , 0)) AS 客数 "
	'ランチタイム客数
	xSql = xSql & " , SUM(ISNULL( "
	xSql = xSql & "    CASE WHEN "
	xSql = xSql & "       CASE WHEN SUBSTRING(ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間),1,2) <= SUBSTRING('" & agDinnerTime & "',1,2) "
	xSql = xSql & "            THEN CASE WHEN "
	xSql = xSql & "                      時間 * 60 + 分 >= SUBSTRING(ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間),1,2) * 60 + SUBSTRING(ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間),4,2) "
	xSql = xSql & "                  AND 時間 * 60 + 分 <  SUBSTRING('" & agDinnerTime & "',1,2) * 60 + SUBSTRING('" & agDinnerTime & "',4,2) "
	xSql = xSql & "                      THEN 'OK' ELSE 'NG' END "
	xSql = xSql & "            ELSE CASE WHEN ( "
	xSql = xSql & "                      時間 * 60 + 分 >= SUBSTRING(ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間),1,2) * 60 + SUBSTRING(ISNULL(M_売上業態基本.開始時間, M_売上基本.開始時間),4,2) "
	xSql = xSql & "                   OR 時間 * 60 + 分 <  SUBSTRING('" & agDinnerTime & "',1,2) * 60 + SUBSTRING('" & agDinnerTime & "',4,2) "
	xSql = xSql & "                           ) "
	xSql = xSql & "                      THEN 'OK' ELSE 'NG' END "
	xSql = xSql & "            END = 'OK' "
	xSql = xSql & "         THEN "
	xSql = xSql & "             金額 "
	xSql = xSql & "         ELSE "
	xSql = xSql & "             0 "
	xSql = xSql & "    END "
	xSql = xSql & "                          , 0)) AS 金額 "
	'既存店区分
	xSql = xSql & " , CASE WHEN ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ開始日付,'" & agDummyDate & "') <= '" & apstrDateF_Z & "'"
	xSql = xSql & "         AND ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ終了日付,'" & agDummyDate2 & "') >= '" & apstrDateT & "'"
	xSql = xSql & "        THEN 1 ELSE 0 END AS 既存店区分 "
	'** FROM **
	xSql = xSql & "  FROM A_日別時間売上予測F with ( nolock ) "
	xSql = xSql & "  LEFT JOIN M_店舗 "
	xSql = xSql & "    ON A_日別時間売上予測F.企業CD = M_店舗.企業CD "
	xSql = xSql & "   AND A_日別時間売上予測F.店舗CD = M_店舗.店舗CD "
	xSql = xSql & "  LEFT JOIN M_店舗詳細 "
	xSql = xSql & "    ON A_日別時間売上予測F.企業CD = M_店舗詳細.企業CD "
	xSql = xSql & "   AND A_日別時間売上予測F.店舗CD = M_店舗詳細.店舗CD "
	xSql = xSql & "  LEFT JOIN M_企業 "
	xSql = xSql & "    ON A_日別時間売上予測F.企業CD = M_企業.企業CD "
	If agOutKbn = "1" Then
	'(地区別)
		xSql = xSql & "  LEFT JOIN M_地区 "
		xSql = xSql & "    ON M_店舗.企業CD = M_地区.企業CD "
		xSql = xSql & "   AND M_店舗.地区CD = M_地区.地区CD "
	ElseIf agOutKbn = "2" Then
	'(業態別)
		xSql = xSql & "  LEFT JOIN M_業態 "
		xSql = xSql & "    ON M_店舗.企業CD = M_業態.企業CD "
		xSql = xSql & "   AND M_店舗.業態CD = M_業態.業態CD "
	End If
	xSql = xSql & "  LEFT JOIN M_売上基本 "
	xSql = xSql & "    ON M_店舗.企業CD = M_売上基本.企業CD "
	xSql = xSql & "  LEFT JOIN M_売上業態基本 "
	xSql = xSql & "    ON M_店舗.企業CD = M_売上業態基本.企業CD "
	xSql = xSql & "   AND M_店舗.業態CD = M_売上業態基本.業態CD "
	'** WHERE **
	xSql = xSql & " WHERE "
	xSql = xSql & " A_日別時間売上予測F.企業CD = " & aplngKigyoCd
	'店舗範囲
	If Trim(apstrTenpoCd) <> "" Then
		xSql = xSql & "   AND A_日別時間売上予測F.店舗CD IN (" & apstrTenpoCd & ")"
	End If
	'対象日付
	xSql = xSql & "   AND A_日別時間売上予測F.売上日 >= '" & apstrDateF & "'"
	xSql = xSql & "   AND A_日別時間売上予測F.売上日 <= '" & apstrDateT & "'"
	'店舗のみ出力
	xSql = xSql & "   AND M_店舗.店舗区分 = 0 "
	'** GROUP BY **
	xSql = xSql & " GROUP BY "
	'既存店区分
	xSql = xSql & " CASE WHEN ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ開始日付,'" & agDummyDate & "') <= '" & apstrDateF_Z & "'"
	xSql = xSql & "       AND ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ終了日付,'" & agDummyDate2 & "') >= '" & apstrDateT & "'"
	xSql = xSql & "      THEN 1 ELSE 0 END , "
	If agOutKbn = "0" Then
	'(店舗別)
		xSql = xSql & "   A_日別時間売上予測F.企業CD "
		xSql = xSql & " , A_日別時間売上予測F.店舗CD "
		xSql = xSql & " , A_日別時間売上予測F.売上日 "
		xSql = xSql & " , M_企業.企業名称 "
		xSql = xSql & " , M_店舗.店舗名称 "
	Else
	'(地区・業態別)
		xSql = xSql & "   A_日別時間売上予測F.企業CD "
		xSql = xSql & " , A_日別時間売上予測F.店舗CD "
		xSql = xSql & " , M_企業.企業名称 "
		xSql = xSql & " , M_店舗.店舗名称 "
		If agOutKbn = "1" Then
		'(地区別)
			xSql = xSql & " , M_店舗.地区CD "
			xSql = xSql & " , M_地区.地区名称 "
		Else
		'(業態別)
			xSql = xSql & " , M_店舗.業態CD "
			xSql = xSql & " , M_業態.業態名称 "
		End If
	End If
	objRs.Open xSql, objConn
	If err<>0 Then
		Call csOutputLogTxt(err.number, "afInsWork1_YSK(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "tar590")
		Exit Function
	End If
	If objRs.EOF = False Then
		'対象データ有
		xWork_Exist = 1
	End If
	
	Do Until objRs.EOF
		
		'ワークにUpdate
		xSql = "UPDATE SVA_業績報告1 SET "
		xSql = xSql & " 客数予測ﾗﾝﾁ = " & objRs("客数")
		xSql = xSql & ",客数予測ﾃﾞｨﾅｰ = 客数予測 - " & objRs("客数")
		xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & "   AND 作成日時 = '" & apstrSysDate & "'"
		xSql = xSql & "   AND 企業CD = " & objRs("企業CD")
		xSql = xSql & "   AND 店舗CD = " & objRs("店舗CD")
		xSql = xSql & "   AND 年月日 = '" & objRs("売上日") & "'"
        xSql = xSql & "   AND サーバー名 = '" & apstrServerName & "'"
		'** 実行 **
		objConn.execute xSql,xCnt
		If err<>0 Then
			Call csOutputLogTxt(err.number, "afInsWork1_YSK(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "tar590")
			Exit Function
		End If
		If xCnt=0 Then
			'ワークにInsert
			xSql = "INSERT INTO SVA_業績報告1 "
			xSql = xSql & "([SESSIONID], [作成日時], [出力区分], [企業CD], [企業名称L]"
			xSql = xSql & ", [業態地区CD],[業態地区名称]"
			xSql = xSql & ", [店舗CD], [店舗名称]"
			xSql = xSql & ", [既存店区分]"
			xSql = xSql & ", [年月日], [曜日], [月度], [期間]"
			xSql = xSql & ", [客数予測]"
			xSql = xSql & ", [客数実績]"
			xSql = xSql & ", [客数前年]"
			xSql = xSql & ", [客数予測ﾗﾝﾁ]"
			xSql = xSql & ", [客数実績ﾗﾝﾁ]"
			xSql = xSql & ", [客数前年ﾗﾝﾁ]"
			xSql = xSql & ", [客数予測ﾃﾞｨﾅｰ]"
			xSql = xSql & ", [客数実績ﾃﾞｨﾅｰ]"
			xSql = xSql & ", [客数前年ﾃﾞｨﾅｰ]"
			xSql = xSql & ", [組数]"
			xSql = xSql & ", [売上予測]"
			xSql = xSql & ", [売上予算]"
			xSql = xSql & ", [売上実績]"
			xSql = xSql & ", [前年実績]"
			xSql = xSql & ", [売上実績ﾗﾝﾁ]"
			xSql = xSql & ", [前年実績ﾗﾝﾁ]"
			xSql = xSql & ", [売上実績ﾃﾞｨﾅｰ]"
			xSql = xSql & ", [前年実績ﾃﾞｨﾅｰ]"
			xSql = xSql & ", [提供率_17時以前]"
			xSql = xSql & ", [提供率_17時以降]"
            xSql = xSql & ", [サーバー名]"
			xSql = xSql & ") VALUES ("
			xSql = xSql & "'"  & apstrSessionID & "'"
			xSql = xSql & ",'" & apstrSysDate & "'"
			'出力区分
			If agOutKbn = "0" Then
				xSql = xSql & ",0 "
			Else
				xSql = xSql & ",1 "
			End If
			xSql = xSql & ","  & objRs("企業CD")
			xSql = xSql & ",'" & objRs("企業名称") & "'"
			xSql = xSql & ","  & objRs("業態地区CD")
			xSql = xSql & ",'" & objRs("業態地区名称") & "'"
			xSql = xSql & ","  & objRs("店舗CD")
			xSql = xSql & ",'" & objRs("店舗名称") & "'"
			'既存店区分
			xSql = xSql & ","  & objRs("既存店区分")
			xSql = xSql & ",'" & objRs("売上日") & "'"
			'曜日
			xSql = xSql & ",'" & objRs("曜日") & "'"
			'月度
			If agOutKbn = "0" Then
				'店舗別
				xSql = xSql & ",'" & agstrNengetu & "'"
			Else
				xSql = xSql & ",''"
			End If
			'範囲
			xSql = xSql & ",'" & apstrDate & "'"
			xSql = xSql & ",0 "					'客数予測
			xSql = xSql & ",0 "					'客数実績
			xSql = xSql & ",0 "					'客数前年
			xSql = xSql & "," & objRs("客数")	'客数予測ﾗﾝﾁ
			xSql = xSql & ",0 "					'客数実績ﾗﾝﾁ
			xSql = xSql & ",0 "					'客数前年ﾗﾝﾁ
			xSql = xSql & ",-" & objRs("客数")	'客数予測ﾃﾞｨﾅｰ
			xSql = xSql & ",0 "					'客数実績ﾃﾞｨﾅｰ
			xSql = xSql & ",0 "					'客数前年ﾃﾞｨﾅｰ
			xSql = xSql & ",0 "					'組数
			xSql = xSql & ",0 "					'売上予測
			xSql = xSql & ",0 "					'売上予算
			xSql = xSql & ",0 "					'売上実績
			xSql = xSql & ",0 "					'前年実績 
			xSql = xSql & ",0 " 				'売上実績ﾗﾝﾁ
			xSql = xSql & ",0 "					'前年実績ﾗﾝﾁ
			xSql = xSql & ",0 "					'売上実績ﾃﾞｨﾅｰ
			xSql = xSql & ",0 "					'前年実績ﾃﾞｨﾅｰ
			xSql = xSql & ",0 "					'提供率_17時以前
			xSql = xSql & ",0 "					'提供率_17時以降
            xSql = xSql & ",'" & apstrServerName & "'"    'サーバー名
			xSql = xSql & ")"
			'** 実行 **
			objConn.execute xSql,xCnt
			'エラー
			If err<>0 Then
				Call csOutputLogTxt(err.number, "afInsWork1_YSK(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "tar590")
				Exit Function
			End If
		End If
		
		objRs.MoveNext
	Loop
	
	objRs.Close

	'「ディナー = 終日 - ランチ」なので、再度UPDATEをかける
	xSql = ""
	xSql = xSql & " UPDATE SVA_業績報告1 "
	xSql = xSql & " SET 客数予測ﾃﾞｨﾅｰ = 客数予測 - 客数予測ﾗﾝﾁ "
	'** WHERE **
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & "   AND 企業CD = " & aplngKigyoCd
    xSql = xSql & "   AND サーバー名 = '" & apstrServerName & "'"
	'** 実行 **
	objConn.execute xSql,xCnt
	If err<>0 Then
		'エラー
		Call csOutputLogTxt(err.number, "afInsWork1_J_T(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "tar590")
		Exit Function
	End If

	afInsWork1_YSK = True

End Function
%>

<%
Function afInsWork1_YSN
'************************************************************************
'*  関数名　　: afInsWork1_YSN
'*  版数　　　: 001
'*  機能概要　: ワーク作成(当年予算データ)
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2005/04/17 Ver 001 版数を001とする  by nishimura
'*          　: Rev 19.10.7 No.19_025 業績報告書の値が桁数オーバーした際に＊になる件の改修(s-920)  by 川浪
'************************************************************************
Dim xSql
Dim xCnt
Dim xIdx

On Error Resume Next


	afInsWork1_YSN = False
	
	'--------------------------------------------------------------------
	'当年予算データを抽出
	'--------------------------------------------------------------------
	'①A_日別売上予算F抽出から対象日付データを抽出しワークに挿入
	'--------------------------------------------------------------------
	xSql = xSql & "SELECT "
	xSql = xSql & " A_日別売上予算F.企業CD"
	xSql = xSql & ",M_企業.企業名称"
	If agOutKbn = "0" Then
	'(店舗別)
		xSql = xSql & ",0 AS 業態地区CD"
		xSql = xSql & ",'' AS 業態地区名称"
		xSql = xSql & ",A_日別売上予算F.店舗CD AS 店舗CD"
		xSql = xSql & ",M_店舗.店舗名称"
		xSql = xSql & ",A_日別売上予算F.売上日"
		'曜日
		xSql = xSql & ",LEFT(DATENAME(WEEKDAY,A_日別売上予算F.売上日),1) AS 曜日"
		xSql = xSql & ",A_日別売上予算F.金額 AS 金額 "
	Else
	'(地区・業態別)
		If agOutKbn = "1" Then
		'(地区別)
			xSql = xSql & ",M_店舗.地区CD AS 業態地区CD"	'地区コード
			xSql = xSql & ",M_地区.地区名称 AS 業態地区名称"'地区名称
		Else
		'(業態別)
			xSql = xSql & ",M_店舗.業態CD AS 業態地区CD"	'業態コード
			xSql = xSql & ",M_業態.業態名称 AS 業態地区名称"'業態名称
		End If
		xSql = xSql & ",A_日別売上予算F.店舗CD AS 店舗CD"
		xSql = xSql & ",M_店舗.店舗名称"
		xSql = xSql & ",'" & agDummyDate & "' AS 売上日"
		xSql = xSql & ",'' AS 曜日"
		xSql = xSql & ",SUM(ISNULL(A_日別売上予算F.金額,0)) AS 金額 "
	End If
	'既存店区分
	xSql = xSql & ",CASE WHEN ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ開始日付,'" & agDummyDate & "') <= '" & apstrDateF_Z & "'"
	xSql = xSql & "       AND ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ終了日付,'" & agDummyDate2 & "') >= '" & apstrDateT & "'"
	xSql = xSql & "      THEN 1 ELSE 0 END AS 既存店区分 "
	'** FROM **
	xSql = xSql & "  FROM A_日別売上予算F with ( nolock ) "
	xSql = xSql & "  LEFT JOIN M_店舗 "
	xSql = xSql & "    ON A_日別売上予算F.企業CD = M_店舗.企業CD "
	xSql = xSql & "   AND A_日別売上予算F.店舗CD = M_店舗.店舗CD "
	xSql = xSql & "  LEFT JOIN M_店舗詳細 "
	xSql = xSql & "    ON A_日別売上予算F.企業CD = M_店舗詳細.企業CD "
	xSql = xSql & "   AND A_日別売上予算F.店舗CD = M_店舗詳細.店舗CD "
	xSql = xSql & "  LEFT JOIN M_企業 "
	xSql = xSql & "    ON A_日別売上予算F.企業CD = M_企業.企業CD "
	If agOutKbn = "1" Then
	'(地区別)
		xSql = xSql & "  LEFT JOIN M_地区 "
		xSql = xSql & "    ON M_店舗.企業CD = M_地区.企業CD "
		xSql = xSql & "   AND M_店舗.地区CD = M_地区.地区CD "
	ElseIf agOutKbn = "2" Then
	'(業態別)
		xSql = xSql & "  LEFT JOIN M_業態 "
		xSql = xSql & "    ON M_店舗.企業CD = M_業態.企業CD "
		xSql = xSql & "   AND M_店舗.業態CD = M_業態.業態CD "
	End If
	'** WHERE **
	xSql = xSql & "WHERE "
	xSql = xSql & " A_日別売上予算F.企業CD = " & aplngKigyoCd
	'店舗範囲
	If Trim(apstrTenpoCd) <> "" Then
		xSql = xSql & " AND A_日別売上予算F.店舗CD IN (" & apstrTenpoCd & ")"
	End If
	'対象日付
	xSql = xSql & " AND A_日別売上予算F.売上日 >= '" & apstrDateF & "'"
	xSql = xSql & " AND A_日別売上予算F.売上日 <= '" & apstrDateT & "'"
	'店舗のみ出力
	xSql = xSql & " AND M_店舗.店舗区分 = 0 "
	If agOutKbn <> "0" Then
	'(業態・地区別)
		xSql = xSql & " GROUP BY"
		xSql = xSql & " A_日別売上予算F.企業CD"
		xSql = xSql & ",A_日別売上予算F.店舗CD"
		xSql = xSql & ",M_企業.企業名称"
		xSql = xSql & ",M_店舗.店舗名称"
		'既存店区分
		xSql = xSql & ",CASE WHEN ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ開始日付,'" & agDummyDate & "') <= '" & apstrDateF_Z & "'"
		xSql = xSql & "       AND ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ終了日付,'" & agDummyDate2 & "') >= '" & apstrDateT & "'"
		xSql = xSql & "      THEN 1 ELSE 0 END"
		If agOutKbn = "1" Then
		'(地区別)
			xSql = xSql & ",M_店舗.地区CD"
			xSql = xSql & ",M_地区.地区名称"
		Else
		'(業態別)
			xSql = xSql & ",M_店舗.業態CD"
			xSql = xSql & ",M_業態.業態名称"
		End If
	End If
	'** 実行 **
    objRs.Open xSql, objConn
	If err<>0 Then
		Call csOutputLogTxt(err.number, "afInsWork1_YSN(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "tar590")
		Exit Function
	End If
	If objRs.EOF = false Then
		'対象データ有
		xWork_Exist = 1
	End If
	
	Do until objRs.EOF
		
		'ワークにUpdate
		xSql = "UPDATE SVA_業績報告1 SET "
		xSql = xSql & " 売上予算 = " & objRs("金額")
		xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & "   AND 作成日時 = '" & apstrSysDate & "'"
		xSql = xSql & "   AND 企業CD = " & objRs("企業CD")
		xSql = xSql & "   AND 店舗CD = " & objRs("店舗CD")
		xSql = xSql & "   AND 年月日 = '" & objRs("売上日") & "'"
        xSql = xSql & "   AND サーバー名 = '" & apstrServerName & "'"
		'** 実行 **
		objConn.execute xSql,xCnt
		If err<>0 Then
			Call csOutputLogTxt(err.number, "afInsWork1_YSN(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "tar590")
			Exit Function
		End If
		If xCnt=0 Then
			'ワークにInsert
			xSql = "INSERT INTO SVA_業績報告1 "
			xSql = xSql & "([SESSIONID], [作成日時], [出力区分], [企業CD], [企業名称L]"
			xSql = xSql & ", [業態地区CD], [業態地区名称]"
			xSql = xSql & ", [店舗CD], [店舗名称]"
			xSql = xSql & ", [既存店区分]"
			xSql = xSql & ", [年月日], [曜日], [月度], [期間]"
			xSql = xSql & ", [客数予測]"
			xSql = xSql & ", [客数実績]"
			xSql = xSql & ", [客数前年]"
			xSql = xSql & ", [客数予測ﾗﾝﾁ]"
			xSql = xSql & ", [客数実績ﾗﾝﾁ]"
			xSql = xSql & ", [客数前年ﾗﾝﾁ]"
			xSql = xSql & ", [客数予測ﾃﾞｨﾅｰ]"
			xSql = xSql & ", [客数実績ﾃﾞｨﾅｰ]"
			xSql = xSql & ", [客数前年ﾃﾞｨﾅｰ]"
			xSql = xSql & ", [組数]"
			xSql = xSql & ", [売上予測]"
			xSql = xSql & ", [売上予算]"
			xSql = xSql & ", [売上実績]"
			xSql = xSql & ", [前年実績]"
			xSql = xSql & ", [売上実績ﾗﾝﾁ]"
			xSql = xSql & ", [前年実績ﾗﾝﾁ]"
			xSql = xSql & ", [売上実績ﾃﾞｨﾅｰ]"
			xSql = xSql & ", [前年実績ﾃﾞｨﾅｰ]"
			xSql = xSql & ", [提供率_17時以前]"
			xSql = xSql & ", [提供率_17時以降]"
            xSql = xSql & ", [サーバー名]"
			xSql = xSql & ") VALUES ("
			xSql = xSql & "'"  & apstrSessionID & "'"
			xSql = xSql & ",'" & apstrSysDate & "'"
			'出力区分
			If agOutKbn = "0" Then
				xSql = xSql & ",0 "
			Else
				xSql = xSql & ",1 "
			End If
			xSql = xSql & ","  & objRs("企業CD")
			xSql = xSql & ",'" & objRs("企業名称") & "'"
			xSql = xSql & ","  & objRs("業態地区CD")
			xSql = xSql & ",'" & objRs("業態地区名称") & "'"
			xSql = xSql & ","  & objRs("店舗CD")
			xSql = xSql & ",'" & objRs("店舗名称") & "'"
			'既存店区分
			xSql = xSql & ","  & objRs("既存店区分")
			xSql = xSql & ",'" & objRs("売上日") & "'"
			'曜日
			xSql = xSql & ",'" & objRs("曜日") & "'"
			'月度
			If agOutKbn = "0" Then
				'店舗別
				xSql = xSql & ",'" & agstrNengetu & "'"
			Else
				xSql = xSql & ",''"
			End If
			'範囲
			xSql = xSql & ",'" & apstrDate & "'"
			xSql = xSql & ",0 "						'客数予測
			xSql = xSql & ",0 "						'客数実績
			xSql = xSql & ",0 "						'客数前年
			xSql = xSql & ",0 "						'客数予測ﾗﾝﾁ
			xSql = xSql & ",0 "						'客数実績ﾗﾝﾁ
			xSql = xSql & ",0 "						'客数前年ﾗﾝﾁ
			xSql = xSql & ",0 "						'客数予測ﾃﾞｨﾅｰ
			xSql = xSql & ",0 "						'客数実績ﾃﾞｨﾅｰ
			xSql = xSql & ",0 "						'客数前年ﾃﾞｨﾅｰ
			xSql = xSql & ",0 "						'組数
			xSql = xSql & ",0 "						'売上予測
			xSql = xSql & "," & objRs("金額")		'売上予算
			xSql = xSql & ",0 "						'売上実績
			xSql = xSql & ",0 "						'前年実績
			xSql = xSql & ",0 "						'売上実績ﾗﾝﾁ
			xSql = xSql & ",0 "						'前年実績ﾗﾝﾁ
			xSql = xSql & ",0 "						'売上実績ﾃﾞｨﾅｰ
			xSql = xSql & ",0 "						'前年実績ﾃﾞｨﾅｰ
			xSql = xSql & ",0 "						'提供率_17時以前
			xSql = xSql & ",0 "						'提供率_17時以降
            xSql = xSql & ",'" & apstrServerName & "'"    'サーバー名
			xSql = xSql & ")"
			'** 実行 **
			objConn.execute xSql,xCnt
			'エラー
			If err<>0 Then
				Call csOutputLogTxt(err.number, "afInsWork1_YSN(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "tar590")
				Call asErrorHTML(99)
				Exit Function
			End If
		End If
		
		objRs.MoveNext
	Loop
	
	objRs.Close
	
	afInsWork1_YSN = True

End Function
%>

<%
Function afInsWork1_Teikyoritu
'************************************************************************
'*  関数名　　: afInsWork1_Teikyoritu
'*  版数　　　: 001
'*  機能概要　: ワーク作成(提供率)
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2005/04/17 Ver 001 版数を001とする  by nishimura
'*          　: Rev 19.10.7 No.19_025 業績報告書の値が桁数オーバーした際に＊になる件の改修(s-920)  by 川浪
'************************************************************************
Dim xSql
Dim xCnt
Dim xIdx

On Error Resume Next

	afInsWork1_Teikyoritu = False
	
	'--------------------------------------------------------------------
	'提供率データを抽出
	'--------------------------------------------------------------------
	'①A_日別業績F抽出から対象日付データを抽出しワークに挿入
	'--------------------------------------------------------------------
	xSql = xSql & "SELECT "
	xSql = xSql & " A_日別業績F.企業CD"
	xSql = xSql & ",M_企業.企業名称"
	If agOutKbn = "0" Then
	'(店舗別)
		xSql = xSql & ",0 AS 業態地区CD"					
		xSql = xSql & ",'' AS 業態地区名称"	
		xSql = xSql & ",A_日別業績F.店舗CD AS 店舗CD"
		xSql = xSql & ",M_店舗.店舗名称"
		xSql = xSql & ",A_日別業績F.売上日"
		'曜日
		xSql = xSql & ",LEFT(DATENAME(WEEKDAY,A_日別業績F.売上日),1) AS 曜日"
		xSql = xSql & ",A_日別業績F.提供率_17時以前 AS 提供率_17時以前"
		xSql = xSql & ",A_日別業績F.提供率_17時以降 AS 提供率_17時以降 "
	Else
	'(地区・業態別)
		If agOutKbn = "1" Then
		'(地区別)
			xSql = xSql & ",M_店舗.地区CD AS 業態地区CD"	'地区コード
			xSql = xSql & ",M_地区.地区名称 AS 業態地区名称"'地区名称
		Else
		'(業態別)
			xSql = xSql & ",M_店舗.業態CD AS 業態地区CD"	'業態コード
			xSql = xSql & ",M_業態.業態名称 AS 業態地区名称"'業態名称
		End If
		xSql = xSql & ",A_日別業績F.店舗CD AS 店舗CD"
		xSql = xSql & ",M_店舗.店舗名称"
		xSql = xSql & ",'" & agDummyDate & "' AS 売上日"
		xSql = xSql & ",'' AS 曜日"
		'提供率の平均を取得
		xSql = xSql & ",CASE WHEN SUM(CASE WHEN A_日別業績F.提供率_17時以前 > 0 OR A_日別業績F.提供率_17時以降 > 0 THEN 1 ELSE 0 END ) > 0 "
		xSql = xSql & "      THEN "
		xSql = xSql & "           SUM(ISNULL(A_日別業績F.提供率_17時以前,0))/SUM(CASE WHEN A_日別業績F.提供率_17時以前 > 0 OR A_日別業績F.提供率_17時以降 > 0 THEN 1 ELSE 0 END )"
		xSql = xSql & "      ELSE 0 "
		xSql = xSql & "  END AS 提供率_17時以前"
		xSql = xSql & ",CASE WHEN SUM(CASE WHEN A_日別業績F.提供率_17時以前 > 0 OR A_日別業績F.提供率_17時以降 > 0 THEN 1 ELSE 0 END ) > 0 "
		xSql = xSql & "      THEN "
		xSql = xSql & "           SUM(ISNULL(A_日別業績F.提供率_17時以降,0))/SUM(CASE WHEN A_日別業績F.提供率_17時以前 > 0 OR A_日別業績F.提供率_17時以降 > 0 THEN 1 ELSE 0 END )"
		xSql = xSql & "      ELSE 0 "
		xSql = xSql & "  END AS 提供率_17時以降"
	End If
	'既存店区分
	xSql = xSql & ",CASE WHEN ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ開始日付,'" & agDummyDate & "') <= '" & apstrDateF_Z & "'"
	xSql = xSql & "       AND ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ終了日付,'" & agDummyDate2 & "') >= '" & apstrDateT & "'"
	xSql = xSql & "      THEN 1 ELSE 0 END AS 既存店区分 "
	'** FROM **
	xSql = xSql & "  FROM A_日別業績F with ( nolock ) "
	xSql = xSql & "  LEFT JOIN M_店舗 "
	xSql = xSql & "    ON A_日別業績F.企業CD = M_店舗.企業CD "
	xSql = xSql & "   AND A_日別業績F.店舗CD = M_店舗.店舗CD "
	xSql = xSql & "  LEFT JOIN M_店舗詳細 "
	xSql = xSql & "    ON A_日別業績F.企業CD = M_店舗詳細.企業CD "
	xSql = xSql & "   AND A_日別業績F.店舗CD = M_店舗詳細.店舗CD "
	xSql = xSql & "  LEFT JOIN M_企業 "
	xSql = xSql & "    ON A_日別業績F.企業CD = M_企業.企業CD "
	If agOutKbn = "1" Then
	'(地区別)
		xSql = xSql & "  LEFT JOIN M_地区 "
		xSql = xSql & "    ON M_店舗.企業CD = M_地区.企業CD "
		xSql = xSql & "   AND M_店舗.地区CD = M_地区.地区CD "
	ElseIf agOutKbn = "2" Then
	'(業態別)
		xSql = xSql & "  LEFT JOIN M_業態 "
		xSql = xSql & "    ON M_店舗.企業CD = M_業態.企業CD "
		xSql = xSql & "   AND M_店舗.業態CD = M_業態.業態CD "
	End If
	'** WHERE **
	xSql = xSql & "WHERE "
	xSql = xSql & " A_日別業績F.企業CD = " & aplngKigyoCd
	'店舗範囲
	If Trim(apstrTenpoCd) <> "" Then
		xSql = xSql & " AND A_日別業績F.店舗CD IN (" & apstrTenpoCd & ")"
	End If
	'対象日付
	xSql = xSql & " AND A_日別業績F.売上日 >= '" & apstrDateF & "'"
	xSql = xSql & " AND A_日別業績F.売上日 <= '" & apstrDateT & "'"
	'店舗のみ出力
	xSql = xSql & " AND M_店舗.店舗区分 = 0 "
	If agOutKbn <> "0" Then
	'(業態・地区別)
		xSql = xSql & " GROUP BY"
		xSql = xSql & " A_日別業績F.企業CD"
		xSql = xSql & ",A_日別業績F.店舗CD"
		xSql = xSql & ",M_企業.企業名称"
		xSql = xSql & ",M_店舗.店舗名称"
		'既存店区分
		xSql = xSql & ",CASE WHEN ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ開始日付,'" & agDummyDate & "') <= '" & apstrDateF_Z & "'"
		xSql = xSql & "       AND ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ終了日付,'" & agDummyDate2 & "') >= '" & apstrDateT & "'"
		xSql = xSql & "      THEN 1 ELSE 0 END"
		If agOutKbn = "1" Then
		'(地区別)
			xSql = xSql & ",M_店舗.地区CD"
			xSql = xSql & ",M_地区.地区名称"
		Else
		'(業態別)
			xSql = xSql & ",M_店舗.業態CD"
			xSql = xSql & ",M_業態.業態名称"
		End If
	End If
	'** 実行 **
    objRs.Open xSql, objConn
	If err<>0 Then
		Call csOutputLogTxt(err.number, "afInsWork1_Teikyoritu(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "tar590")
		Exit Function
	End If
	If objRs.EOF = False Then
		'対象データ有
		xWork_Exist = 1
	End If
	
	Do Until objRs.EOF
		
		'ワークにUpdate
		xSql = "UPDATE SVA_業績報告1 SET "
		xSql = xSql & " 提供率_17時以前 = " & objRs("提供率_17時以前")
		xSql = xSql & ",提供率_17時以降 = " & objRs("提供率_17時以降")
		xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & "   AND 作成日時 = '" & apstrSysDate & "'"
		xSql = xSql & "   AND 企業CD = " & objRs("企業CD")
		xSql = xSql & "   AND 店舗CD = " & objRs("店舗CD")
		xSql = xSql & "   AND 年月日 = '" & objRs("売上日") & "'"
        xSql = xSql & "   AND サーバー名 = '" & apstrServerName & "'"
		'** 実行 **
		objConn.execute xSql,xCnt
		If err<>0 Then
			Call csOutputLogTxt(err.number, "afInsWork1_Teikyoritu(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "tar590")
			Exit Function
		End If
		If xCnt=0 Then
			'ワークにInsert
			xSql = "INSERT INTO SVA_業績報告1 "
			xSql = xSql & "([SESSIONID], [作成日時], [出力区分], [企業CD], [企業名称L]"
			xSql = xSql & ", [業態地区CD], [業態地区名称]"
			xSql = xSql & ", [店舗CD], [店舗名称]"
			xSql = xSql & ", [既存店区分]"
			xSql = xSql & ", [年月日], [曜日], [月度], [期間]"
			xSql = xSql & ", [客数予測]"
			xSql = xSql & ", [客数実績]"
			xSql = xSql & ", [客数前年]"
			xSql = xSql & ", [客数予測ﾗﾝﾁ]"
			xSql = xSql & ", [客数実績ﾗﾝﾁ]"
			xSql = xSql & ", [客数前年ﾗﾝﾁ]"
			xSql = xSql & ", [客数予測ﾃﾞｨﾅｰ]"
			xSql = xSql & ", [客数実績ﾃﾞｨﾅｰ]"
			xSql = xSql & ", [客数前年ﾃﾞｨﾅｰ]"
			xSql = xSql & ", [組数]"
			xSql = xSql & ", [売上予測]"
			xSql = xSql & ", [売上予算]"
			xSql = xSql & ", [売上実績]"
			xSql = xSql & ", [前年実績]"
			xSql = xSql & ", [売上実績ﾗﾝﾁ]"
			xSql = xSql & ", [前年実績ﾗﾝﾁ]"
			xSql = xSql & ", [売上実績ﾃﾞｨﾅｰ]"
			xSql = xSql & ", [前年実績ﾃﾞｨﾅｰ]"
			xSql = xSql & ", [提供率_17時以前]"
			xSql = xSql & ", [提供率_17時以降]"
            xSql = xSql & ", [サーバー名]"
			xSql = xSql & ") VALUES ("
			xSql = xSql & "'"  & apstrSessionID & "'"
			xSql = xSql & ",'" & apstrSysDate & "'"
			'出力区分
			If agOutKbn = "0" Then
				xSql = xSql & ",0 "
			Else
				xSql = xSql & ",1 "
			End If
			xSql = xSql & ","  & objRs("企業CD")
			xSql = xSql & ",'" & objRs("企業名称") & "'"
			xSql = xSql & ","  & objRs("業態地区CD")
			xSql = xSql & ",'" & objRs("業態地区名称") & "'"
			xSql = xSql & ","  & objRs("店舗CD")
			xSql = xSql & ",'" & objRs("店舗名称") & "'"
			'既存店区分
			xSql = xSql & ","  & objRs("既存店区分")
			xSql = xSql & ",'" & objRs("売上日") & "'"
			'曜日
			xSql = xSql & ",'" & objRs("曜日") & "'"
			'月度
			If agOutKbn = "0" Then
				'店舗別
				xSql = xSql & ",'" & agstrNengetu & "'"
			Else
				xSql = xSql & ",''"
			End If
			'範囲
			xSql = xSql & ",'" & apstrDate & "'"
			xSql = xSql & ",0 "						'客数予測
			xSql = xSql & ",0 "						'客数実績
			xSql = xSql & ",0 "						'客数前年
			xSql = xSql & ",0 "						'客数予測ﾗﾝﾁ
			xSql = xSql & ",0 "						'客数実績ﾗﾝﾁ
			xSql = xSql & ",0 "						'客数前年ﾗﾝﾁ
			xSql = xSql & ",0 "						'客数予測ﾃﾞｨﾅｰ
			xSql = xSql & ",0 "						'客数実績ﾃﾞｨﾅｰ
			xSql = xSql & ",0 "						'客数前年ﾃﾞｨﾅｰ
			xSql = xSql & ",0 "						'組数
			xSql = xSql & ",0 "						'売上予測
			xSql = xSql & ",0 "						'売上予算
			xSql = xSql & ",0 "						'売上実績
			xSql = xSql & ",0 "						'前年実績
			xSql = xSql & ",0 "						'売上実績ﾗﾝﾁ
			xSql = xSql & ",0 "						'前年実績ﾗﾝﾁ
			xSql = xSql & ",0 "						'売上実績ﾃﾞｨﾅｰ
			xSql = xSql & ",0 "						'前年実績ﾃﾞｨﾅｰ
			xSql = xSql & "," & objRs("提供率_17時以前")	'提供率_17時以前
			xSql = xSql & "," & objRs("提供率_17時以降")	'提供率_17時以降
            xSql = xSql & ",'" & apstrServerName & "'"    'サーバー名
			xSql = xSql & ")"
			'** 実行 **
			objConn.execute xSql,xCnt
			'エラー
			If err<>0 Then
				Call csOutputLogTxt(err.number, "afInsWork1_Teikyoritu(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "tar590")
				Call asErrorHTML(99)
				Exit Function
			End If
		End If
		
		objRs.MoveNext
	Loop
	
	objRs.Close
	
	afInsWork1_Teikyoritu = True

End Function
%>

<%
Function afInsWork1_Karagyo
'************************************************************************
'*  関数名　　: afInsWork1_Karagyo
'*  版数　　　: 001
'*  機能概要　: ワーク作成(月度の空行)
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2005/04/17 Ver 001 版数を001とする  by nishimura
'*          　: Rev 19.10.7 No.19_025 業績報告書の値が桁数オーバーした際に＊になる件の改修(s-920)  by 川浪
'************************************************************************
Dim xSql
Dim xCnt
Dim xIdx

On Error Resume Next

	afInsWork1_Karagyo = SQL_NG
	
	'ワーク抽出
	xSql = "SELECT * FROM SVA_業績報告1 with ( nolock ) "
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & "   AND 企業CD = " & aplngKigyoCd
    xSql = xSql & "   AND サーバー名 = '" & apstrServerName & "'"
	xSql = xSql & " ORDER BY 店舗CD,年月日"
	'** 実行 **
	objRs.Open xSql, objConn
	If err<>0 Then
		Call csOutputLogTxt(err.number, "afInsWork1_Karagyo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "tar590")
		Exit Function
	End If
	'データ存在チェック
	If objRs.EOF = True Then
		objRs.Close
		afInsWork1_Karagyo = SQL_DATA_NONE
		Exit function
	End If
    
    '変数に格納
    xWork_KaisyaNm = objRs("企業名称")
    xWork_TenpCd = objRs("店舗CD")
    xWork_TenpNm = objRs("店舗名称")
    xWork_Date = apstrDateF
 
    Do Until objRs.EOF
        
        '店舗or社員ブレイク
        If CStr(xWork_TenpCd) <> CStr(objRs("店舗CD")) Then
        
			Do Until Format(xWork_Date,"yyyymmdd") > Format(apstrDateT_Disp,"yyyymmdd")
				'空行作成
				If afInsWork1_Karagyo2 = False Then
					Exit Function
				End If
				'1日加算
				xWork_Date = DateAdd("d",1,xWork_Date)
			Loop
			
			'変数に格納
			xWork_KaisyaNm = objRs("企業名称")
			xWork_TenpCd = objRs("店舗CD")
			xWork_TenpNm = objRs("店舗名称")
			xWork_Date = apstrDateF
			
		End If
			
		'日付ブレイク
		Do Until Format(xWork_Date,"yyyymmdd") = Format(objRs("年月日"),"yyyymmdd")
			
			'空行作成
			If afInsWork1_Karagyo2 = False Then
				Exit Function
			End If			
			'1日加算
			xWork_Date = DateAdd("d",1,xWork_Date)

		Loop
			
		'1日加算
		xWork_Date = DateAdd("d",1,xWork_Date)
        
        objRs.MoveNext
	Loop
   
    '終了処理
	Do Until Format(xWork_Date,"yyyymmdd") > Format(apstrDateT_Disp,"yyyymmdd")
				
		'空行作成
		If afInsWork1_Karagyo2 = False Then
			Exit Function
		End If
		'1日加算
		xWork_Date = DateAdd("d",1,xWork_Date)
								
	Loop

	objRs.Close         
		
	afInsWork1_Karagyo = SQL_SUCCESS

End Function
%>

<%
Function afInsWork1_Karagyo2()
'************************************************************************
'*  関数名　　: afInsWork1_Karagyo2
'*  版数　　　: 001
'*  機能概要　: ワーク作成（空行）　
'*  引数　　　: 無し
'*  戻り値　　: True:成功,False:失敗
'*  備考　　　:
'*  更新履歴　: 2005/03/25 Ver 001 版数を001とする  by nishimura
'*          　: Rev 19.10.7 No.19_025 業績報告書の値が桁数オーバーした際に＊になる件の改修(s-920)  by 川浪
'************************************************************************
Dim xSql
Dim xCnt

On Error Resume Next

	afInsWork1_Karagyo2 = False
	
	'--------------------------------------------------------------------
	'ワークに空行を挿入
	'--------------------------------------------------------------------
	xSql = "INSERT INTO SVA_業績報告1 "
	xSql = xSql & "([SESSIONID], [作成日時], [出力区分], [企業CD], [企業名称L]"
	xSql = xSql & ", [業態地区CD], [業態地区名称]"
	xSql = xSql & ", [店舗CD], [店舗名称]"
	xSql = xSql & ", [既存店区分]"
	xSql = xSql & ", [年月日], [曜日], [月度], [期間]"
	xSql = xSql & ", [客数予測]"
	xSql = xSql & ", [客数実績]"
	xSql = xSql & ", [客数前年]"
	xSql = xSql & ", [客数予測ﾗﾝﾁ]"
	xSql = xSql & ", [客数実績ﾗﾝﾁ]"
	xSql = xSql & ", [客数前年ﾗﾝﾁ]"
	xSql = xSql & ", [客数予測ﾃﾞｨﾅｰ]"
	xSql = xSql & ", [客数実績ﾃﾞｨﾅｰ]"
	xSql = xSql & ", [客数前年ﾃﾞｨﾅｰ]"
	xSql = xSql & ", [組数]"
	xSql = xSql & ", [売上予測]"
	xSql = xSql & ", [売上予算]"
	xSql = xSql & ", [売上実績]"
	xSql = xSql & ", [前年実績]"
	xSql = xSql & ", [売上実績ﾗﾝﾁ]"
	xSql = xSql & ", [前年実績ﾗﾝﾁ]"
	xSql = xSql & ", [売上実績ﾃﾞｨﾅｰ]"
	xSql = xSql & ", [前年実績ﾃﾞｨﾅｰ]"
	xSql = xSql & ", [提供率_17時以前]"
	xSql = xSql & ", [提供率_17時以降]"
    xSql = xSql & ", [サーバー名]"
	xSql = xSql & ") VALUES ("
	xSql = xSql & "'"  & apstrSessionID & "'"
	xSql = xSql & ",'" & apstrSysDate & "'"
	'出力区分
	If agOutKbn = "0" Then
		xSql = xSql & ",0 "
	Else
		xSql = xSql & ",1 "
	End If
	xSql = xSql & ","  & aplngKigyoCd
	xSql = xSql & ",'" & xWork_KaisyaNm & "'"
	xSql = xSql & ",0 "				'業態CD
	xSql = xSql & ",NULL "			'業態名称
	xSql = xSql & "," & xWork_TenpCd
	xSql = xSql & ",'" & xWork_TenpNm & "'"
	'既存店区分(仮に0をｾｯﾄ)
	xSql = xSql & ",0"
	xSql = xSql & ",'" & xWork_Date & "'"
	'曜日
	xSql = xSql  & ", LEFT(DATENAME(WEEKDAY,'" & xWork_Date & "'),1)"
	'月度
	If agOutKbn = "0" Then
		'店舗別
		xSql = xSql & ",'" & agstrNengetu & "'"
	Else
		xSql = xSql & ",''"
	End If
	'範囲
	xSql = xSql & ",'" & apstrDate & "'"
	xSql = xSql & ",0 "						'客数予測
	xSql = xSql & ",0 "						'客数実績
	xSql = xSql & ",0 "						'客数前年
	xSql = xSql & ",0 "						'客数予測ﾗﾝﾁ
	xSql = xSql & ",0 "						'客数実績ﾗﾝﾁ
	xSql = xSql & ",0 "						'客数前年ﾗﾝﾁ
	xSql = xSql & ",0 "						'客数予測ﾃﾞｨﾅｰ
	xSql = xSql & ",0 "						'客数実績ﾃﾞｨﾅｰ
	xSql = xSql & ",0 "						'客数前年ﾃﾞｨﾅｰ
	xSql = xSql & ",0 "						'組数
	xSql = xSql & ",0 "						'売上予測
	xSql = xSql & ",0 "						'売上予算
	xSql = xSql & ",0 "						'売上実績
	xSql = xSql & ",0 "						'前年実績
	xSql = xSql & ",0 "						'売上実績ﾗﾝﾁ
	xSql = xSql & ",0 "						'前年実績ﾗﾝﾁ
	xSql = xSql & ",0 "						'売上実績ﾃﾞｨﾅｰ
	xSql = xSql & ",0 "						'前年実績ﾃﾞｨﾅｰ
	xSql = xSql & ",0 "						'提供率_17時以前
	xSql = xSql & ",0 "						'提供率_17時以降
    xSql = xSql & ",'" & apstrServerName & "'"    'サーバー名
	xSql = xSql & ")"
    '** 実行 **
	objConn.execute xSql,xCnt
	'エラー
	If err<>0 Then
		Call csOutputLogTxt(err.number, "afInsWork1_Karagyo2(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "tar590")
		Exit Function
	End If

	afInsWork1_Karagyo2 = True
	
End Function
%>

<%
Function afInsWork2_J_T
'************************************************************************
'*  関数名　　: afInsWork2_J_T
'*  版数　　　: 001
'*  機能概要　: ワーク作成(当年実績データ)
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2005/04/17 Ver 001 版数を001とする  by nishimura
'*            : 2005/11/08 Rev 5.11.9 業績報告書改善対応 by 安倍
'*			  : Rev 14.12.24 売上金額、税区分を追加 by 内田
'************************************************************************
Dim xSql
Dim xCnt
Dim xIdx

On Error Resume Next

	'--------------------------------------------------------------------
	'当年実績データを抽出
	'--------------------------------------------------------------------
	'①A_日別売上F抽出から対象日付データを抽出しワークに挿入
	'--------------------------------------------------------------------
	xSql = "INSERT INTO SVA_業績報告2 "
	xSql = xSql & "([SESSIONID], [作成日時], [出力区分], [企業CD], [企業名称L]"
	xSql = xSql & ", [業態地区CD],[業態地区名称]"
	xSql = xSql & ", [店舗CD], [店舗名称]"
	xSql = xSql & ", [既存店区分]"
	xSql = xSql & ", [年月日], [曜日], [天候], [月度], [期間]"
	xSql = xSql & ", [売上実績]"
	xSql = xSql & ", [前年実績]"
	xSql = xSql & ", [実労働時間]"
	xSql = xSql & ", [前年実労働時間]"
	xSql = xSql & ", [人数]"
	xSql = xSql & ", [前年人数]"
	xSql = xSql & ", [人件費]"
	xSql = xSql & ", [過不足]"
	xSql = xSql & ", [ｶﾞｽ]"
	xSql = xSql & ", [水道]"
	xSql = xSql & ", [電気_100V]"
	xSql = xSql & ", [電気_200V]"
	xSql = xSql & ", [仕入金]"
	xSql = xSql & ", [原体原価]"
	xSql = xSql & ", [ｽﾀﾝﾊﾞｲ原価]"
	xSql = xSql & ", [商品原価]"
	For xIdx = 1 To 9
		xSql = xSql & ", [項目" & xIdx & "]"
	Next
	For xIdx = 1 To 9
		xSql = xSql & ", [項目ﾀｲﾄﾙ" & xIdx & "]"
	Next
	xSql = xSql & ", [改ﾍﾟｰｼﾞﾌﾗｸﾞ] "
    xSql = xSql & ", [サーバー名]"
	xSql = xSql & ") "
	xSql = xSql & "SELECT "
	xSql = xSql & "'"  & apstrSessionID & "'"
	xSql = xSql & ",'" & apstrSysDate & "'"
	If agOutKbn = "0" Then
	'(店舗別)
		'出力区分
		xSql = xSql & ",0"
		xSql = xSql & ",A_日別売上F.企業CD"
		xSql = xSql & ",M_企業.企業名称"
		xSql = xSql & ",0"						'業態地区コード
		xSql = xSql & ",''"						'業態地区名称
		xSql = xSql & ",A_日別売上F.店舗CD,M_店舗.店舗名称"
		'既存店区分
		xSql = xSql & ",CASE WHEN ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ開始日付,'" & agDummyDate & "') <= '" & apstrDateF_Z & "'"
		xSql = xSql & "       AND ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ終了日付,'" & agDummyDate2 & "') >= '" & apstrDateT & "'"
		xSql = xSql & "      THEN 1 ELSE 0 END AS 既存店区分 "
		xSql = xSql & ",A_日別売上F.売上日"
		'曜日
		xSql = xSql & ",LEFT(DATENAME(WEEKDAY,A_日別売上F.売上日),1) AS 曜日"
		'天候
		xSql = xSql & ",CASE WHEN A_日別売上F.天候 = 1 THEN '晴' ELSE "
		xSql = xSql & " CASE WHEN A_日別売上F.天候 = 2 THEN '曇' ELSE "
		xSql = xSql & " CASE WHEN A_日別売上F.天候 = 3 THEN '雨' ELSE "
		xSql = xSql & " CASE WHEN A_日別売上F.天候 = 4 THEN '雪' ELSE "
		xSql = xSql & " CASE WHEN A_日別売上F.天候 = 5 THEN '他' ELSE "
		xSql = xSql & " '' END END END END END AS 天候"
		'月度
		xSql = xSql & ",'" & agstrNengetu & "'"
		'範囲
		xSql = xSql & ",'" & apstrDate & "'"
		'売上実績
	    Select Case apUriageZeiKbn
	    Case P_CON_JUNURI_ZEIKOMI
    		xSql = xSql & ",A_日別売上F.純売上 + A_日別売上F.消費税 AS 売上実績 "
	    Case P_CON_JUNURI_ZEINUKI
    		xSql = xSql & ",A_日別売上F.純売上 AS 売上実績 "
	    Case P_CON_SOUURI_ZEIKOMI
    		xSql = xSql & ",A_日別売上F.総売上 + A_日別売上F.消費税 + A_日別売上F.値割引税 AS 売上実績 "
	    Case Else
    		xSql = xSql & ",A_日別売上F.総売上 AS 売上実績 "
	    End Select
		'前年実績
		xSql = xSql & ",0"
		'実労働時間
		xSql = xSql & ",0"
		'前年実労働時間
		xSql = xSql & ",0"
		'人数
		xSql = xSql & ",0"
		'前年人数
		xSql = xSql & ",0"
		'人件費
		xSql = xSql & ",0"
		'過不足
		xSql = xSql & ",A_日別売上F.過不足 AS 過不足"
		'ｶﾞｽ
		xSql = xSql & ",0"
		'水道
		xSql = xSql & ",0"
		'電気_100V
		xSql = xSql & ",0"
		'電気_200V
		xSql = xSql & ",0"
		'仕入金
		xSql = xSql & ",0"
		'原体原価
		xSql = xSql & ",0"
		'ｽﾀﾝﾊﾞｲ原価
		xSql = xSql & ",0"
		'商品原価
		xSql = xSql & ",0"
		For xIdx = 1 To 9
			xSql = xSql & ",0"
		Next
		For xIdx = 1 To 9
			'企業設定を表示
			xSql = xSql & ",ISNULL(M_FFF業績項目.項目名" & xIdx
			xSql = xSql & "       ,ISNULL(M_FFF業績項目2.項目名" & xIdx
			xSql = xSql & "              ,ISNULL(M_FFF業績項目3.項目名" & xIdx  & ",''))) AS 項目名" & xIdx
		Next
		' 改ﾍﾟｰｼﾞﾌﾗｸﾞ
		xSql = xSql & ", ISNULL(M_FFF業績項目3.優先順位,0) "
        xSql = xSql & ",'" & apstrServerName & "'"    'サーバー名
	Else
	'(地区・業態別)
		'出力区分
		xSql = xSql & ",1"
		xSql = xSql & ",A_日別売上F.企業CD,M_企業.企業名称"
		If agOutKbn = "1" Then
		'(地区別)
			xSql = xSql & ",M_店舗.地区CD"			'地区コード
			xSql = xSql & ",M_地区.地区名称"		'地区名称
		Else
		'(業態別)
			xSql = xSql & ",M_店舗.業態CD"			'業態コード
			xSql = xSql & ",M_業態.業態名称"		'業態名称
		End If
		xSql = xSql & ",A_日別売上F.店舗CD"
		xSql = xSql & ",M_店舗.店舗名称"
		'既存店区分
		xSql = xSql & ",CASE WHEN ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ開始日付,'" & agDummyDate & "') <= '" & apstrDateF_Z & "'"
		xSql = xSql & "       AND ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ終了日付,'" & agDummyDate2 & "') >= '" & apstrDateT & "'"
		xSql = xSql & "      THEN 1 ELSE 0 END AS 既存店区分 "
		'売上日
		xSql = xSql & ",'" & agDummyDate & "'"
		'曜日
		xSql = xSql & ",''"
		'天候
		xSql = xSql & ",''"
		'月度
		xSql = xSql & ",''"
		'範囲
		xSql = xSql & ",'" & apstrDate & "'"
		'売上実績
	    Select Case apUriageZeiKbn
	    Case P_CON_JUNURI_ZEIKOMI
    		xSql = xSql & ",SUM(ISNULL(A_日別売上F.純売上 + A_日別売上F.消費税,0)) AS 売上実績 "
	    Case P_CON_JUNURI_ZEINUKI
    		xSql = xSql & ",SUM(ISNULL(A_日別売上F.純売上,0)) AS 売上実績 "
	    Case P_CON_SOUURI_ZEIKOMI
    		xSql = xSql & ",SUM(ISNULL(A_日別売上F.総売上 + A_日別売上F.消費税 + A_日別売上F.値割引税,0)) AS 売上実績 "
	    Case Else
    		xSql = xSql & ",SUM(ISNULL(A_日別売上F.総売上,0)) AS 売上実績 "
	    End Select
		'前年実績
		xSql = xSql & ",0"
		'労働時間
		xSql = xSql & ",0"
		'前年労働時間
		xSql = xSql & ",0"
		'人数
		xSql = xSql & ",0"
		'前年人数
		xSql = xSql & ",0"
		'人件費
		xSql = xSql & ",0"
		'過不足
		xSql = xSql & ",SUM(ISNULL(A_日別売上F.過不足,0)) AS 過不足"
		'ｶﾞｽ
		xSql = xSql & ",0"
		'水道
		xSql = xSql & ",0"
		'電気_100V
		xSql = xSql & ",0"
		'電気_200V
		xSql = xSql & ",0"
		'仕入金
		xSql = xSql & ",0"
		'原体原価
		xSql = xSql & ",0"
		'ｽﾀﾝﾊﾞｲ原価
		xSql = xSql & ",0"
		'商品原価
		xSql = xSql & ",0"
		For xIdx = 1 To 9
			xSql = xSql & ",0"
		Next
		For xIdx = 1 To 9
			xSql = xSql & ",ISNULL(M_FFF業績項目.項目名" & xIdx
			xSql = xSql & "       ,ISNULL(M_FFF業績項目2.項目名" & xIdx
			xSql = xSql & "              ,ISNULL(M_FFF業績項目3.項目名" & xIdx  & ",''))) AS 項目名" & xIdx
		Next
		' 改ﾍﾟｰｼﾞﾌﾗｸﾞ
		xSql = xSql & ",ISNULL(M_FFF業績項目.優先順位"
		xSql = xSql & "        ,ISNULL(M_FFF業績項目2.優先順位"
		xSql = xSql & "               ,ISNULL(M_FFF業績項目3.優先順位,0))) AS 優先順位 "
        xSql = xSql & ",'" & apstrServerName & "'"    'サーバー名
	End If
	'** FROM **
	xSql = xSql & "  FROM A_日別売上F with ( nolock ) "
	xSql = xSql & "  LEFT JOIN M_店舗 "
	xSql = xSql & "    ON A_日別売上F.企業CD = M_店舗.企業CD "
	xSql = xSql & "   AND A_日別売上F.店舗CD = M_店舗.店舗CD "
	xSql = xSql & "  LEFT JOIN M_店舗詳細 "
	xSql = xSql & "    ON A_日別売上F.企業CD = M_店舗詳細.企業CD "
	xSql = xSql & "   AND A_日別売上F.店舗CD = M_店舗詳細.店舗CD "
	xSql = xSql & "  LEFT JOIN M_企業 "
	xSql = xSql & "    ON A_日別売上F.企業CD = M_企業.企業CD "
	' 店舗が一致
	xSql = xSql & "  LEFT JOIN (SELECT * FROM M_FFF業績項目 with ( nolock ) WHERE M_FFF業績項目.業態CD = 0) M_FFF業績項目 "
	xSql = xSql & "    ON A_日別売上F.企業CD = M_FFF業績項目.企業CD "
	xSql = xSql & "   AND A_日別売上F.店舗CD = M_FFF業績項目.店舗CD "
	' 業態が一致
	xSql = xSql & "  LEFT JOIN (SELECT * FROM M_FFF業績項目 with ( nolock ) WHERE M_FFF業績項目.店舗CD = 0) M_FFF業績項目2 "
	xSql = xSql & "    ON A_日別売上F.企業CD = M_FFF業績項目2.企業CD "
	xSql = xSql & "   AND M_店舗.業態CD = M_FFF業績項目2.業態CD "
	' 企業が一致
	xSql = xSql & "  LEFT JOIN (SELECT * FROM M_FFF業績項目 with ( nolock ) "
	xSql = xSql & "              WHERE M_FFF業績項目.店舗CD = 0 AND M_FFF業績項目.業態CD = 0) M_FFF業績項目3 "
	xSql = xSql & "    ON A_日別売上F.企業CD = M_FFF業績項目3.企業CD "
	If agOutKbn = "1" Then
	'(地区別)
		xSql = xSql & "  LEFT JOIN M_地区 "
		xSql = xSql & "    ON M_店舗.企業CD = M_地区.企業CD "
		xSql = xSql & "   AND M_店舗.地区CD = M_地区.地区CD "
	ElseIf agOutKbn = "2" Then
	'(業態別)
		xSql = xSql & "  LEFT JOIN M_業態 "
		xSql = xSql & "    ON M_店舗.企業CD = M_業態.企業CD "
		xSql = xSql & "   AND M_店舗.業態CD = M_業態.業態CD "
	End If
	'** WHERE **
	xSql = xSql & " WHERE "
	xSql = xSql & " A_日別売上F.企業CD = " & aplngKigyoCd
	'店舗範囲
	If Trim(apstrTenpoCd) <> "" Then
		xSql = xSql & " AND A_日別売上F.店舗CD IN (" & apstrTenpoCd & ")"
	End If
	'対象日付
	xSql = xSql & " AND A_日別売上F.売上日 >= '" & apstrDateF & "'"
	xSql = xSql & " AND A_日別売上F.売上日 <= '" & apstrDateT & "'"
	'店舗のみ出力
	xSql = xSql & " AND M_店舗.店舗区分 = 0 "
	If agOutKbn <> "0" Then
	'(地区・業態別)
		xSql = xSql & " GROUP BY"
		xSql = xSql & " A_日別売上F.企業CD"
		xSql = xSql & ",M_企業.企業名称"
		xSql = xSql & ",A_日別売上F.店舗CD"
		xSql = xSql & ",M_店舗.店舗名称"
		xSql = xSql & ",CASE WHEN ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ開始日付,'" & agDummyDate & "') <= '" & apstrDateF_Z & "'"
		xSql = xSql & "       AND ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ終了日付,'" & agDummyDate2 & "') >= '" & apstrDateT & "'"
		xSql = xSql & "      THEN 1 ELSE 0 END"
		For xIdx = 1 To 9
			xSql = xSql & ",M_FFF業績項目.項目名" & xIdx
		Next
		For xIdx = 1 To 9
			xSql = xSql & ",M_FFF業績項目2.項目名" & xIdx
		Next
		For xIdx = 1 To 9
			xSql = xSql & ",M_FFF業績項目3.項目名" & xIdx
		Next
		xSql = xSql & ",M_FFF業績項目.優先順位"
		xSql = xSql & ",M_FFF業績項目2.優先順位"
		xSql = xSql & ",M_FFF業績項目3.優先順位"
		If agOutKbn = "1" Then
			xSql = xSql & ",M_店舗.地区CD,M_地区.地区名称"
		Else
			xSql = xSql & ",M_店舗.業態CD,M_業態.業態名称"
		End If
	End If
	'** 実行 **
	objConn.execute xSql,xCnt
	If err<>0 Then
		'エラー
		Call csOutputLogTxt(err.number, "afInsWork2_J_T(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "tar590")
		Exit Function
	End If
	If xCnt > 0 Then
		'対象データ有
		xWork_Exist = 1
	End If
	
	afInsWork2_J_T = True

End Function	
%>

<%
Function afInsWork2_J_Z
'************************************************************************
'*  関数名　　: afInsWork2_J_Z
'*  版数　　　: 001
'*  機能概要　: ワーク作成(前年実績データ)
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2005/04/17 Ver 001 版数を001とする  by nishimura
'*            : 2005/11/08 Rev 5.11.9 業績報告書改善対応 by 安倍
'*			  : Rev 14.12.24 売上金額、税区分を追加 by 内田
'************************************************************************
Dim xSql
Dim xCnt
Dim xIdx

On Error Resume Next

	afInsWork2_J_Z = False
	
	'--------------------------------------------------------------------
	'前年実績データを抽出
	'--------------------------------------------------------------------
	'①A_日別売上F抽出から対象日付データを抽出しワークに挿入
	'--------------------------------------------------------------------
	xSql = xSql & "SELECT "
	xSql = xSql & " A_日別売上F.企業CD,M_企業.企業名称"
	If agOutKbn = "0" Then
	'(店舗別)
		xSql = xSql & ",0 AS 業態地区CD"
		xSql = xSql & ",'' AS 業態地区名称"
		xSql = xSql & ",A_日別売上F.店舗CD AS 店舗CD,M_店舗.店舗名称"
		'前年同曜日の日付を今年度の日付に変換
		xSql = xSql & ",CONVERT(VARCHAR,YEAR(DATEADD(d," & agAddZennen & ",A_日別売上F.売上日))) + '/' "
		xSql = xSql & " + SUBSTRING(CONVERT(VARCHAR,100 + MONTH(DATEADD(d," & agAddZennen & ",A_日別売上F.売上日))),2,2) + '/' "
		xSql = xSql & " + SUBSTRING(CONVERT(VARCHAR,100 + DAY(DATEADD(d," & agAddZennen & ",A_日別売上F.売上日))),2,2)"
		xSql = xSql & " AS 売上日"
		'曜日
		xSql = xSql & ",LEFT(DATENAME(WEEKDAY,"
		xSql = xSql & "CONVERT(VARCHAR,YEAR(DATEADD(d," & agAddZennen & ",A_日別売上F.売上日))) + '/' "
		xSql = xSql & " + SUBSTRING(CONVERT(VARCHAR,100 + MONTH(DATEADD(d," & agAddZennen & ",A_日別売上F.売上日))),2,2) + '/' "
		xSql = xSql & " + SUBSTRING(CONVERT(VARCHAR,100 + DAY(DATEADD(d," & agAddZennen & ",A_日別売上F.売上日))),2,2)"
		xSql = xSql & "),1) AS 曜日"
	    Select Case apUriageZeiKbn
	    Case P_CON_JUNURI_ZEIKOMI
    		xSql = xSql & ",A_日別売上F.純売上 + A_日別売上F.消費税 AS 売上実績 "
	    Case P_CON_JUNURI_ZEINUKI
    		xSql = xSql & ",A_日別売上F.純売上 AS 売上実績 "
	    Case P_CON_SOUURI_ZEIKOMI
    		xSql = xSql & ",A_日別売上F.総売上 + A_日別売上F.消費税 + A_日別売上F.値割引税 AS 売上実績 "
	    Case Else
    		xSql = xSql & ",A_日別売上F.総売上 AS 売上実績 "
	    End Select
		'項目ﾀｲﾄﾙ
		For xIdx = 1 To 9
			'企業設定を表示
			xSql = xSql & ",ISNULL(M_FFF業績項目.項目名" & xIdx
			xSql = xSql & "       ,ISNULL(M_FFF業績項目2.項目名" & xIdx
			xSql = xSql & "              ,ISNULL(M_FFF業績項目3.項目名" & xIdx  & ",''))) AS 項目名" & xIdx
		Next
		xSql = xSql & ", ISNULL(M_FFF業績項目3.優先順位,0) AS 改ﾍﾟｰｼﾞﾌﾗｸﾞ "
	Else
	'(地区・業態別)
		If agOutKbn = "1" Then
		'(地区別)
			xSql = xSql & ",M_店舗.地区CD AS 業態地区CD"	'地区コード
			xSql = xSql & ",M_地区.地区名称 AS 業態地区名称"'地区名称
		Else
		'(業態別)
			xSql = xSql & ",M_店舗.業態CD AS 業態地区CD"	'業態コード
			xSql = xSql & ",M_業態.業態名称 AS 業態地区名称"'業態名称
		End If
		xSql = xSql & ",A_日別売上F.店舗CD AS 店舗CD"
		xSql = xSql & ",M_店舗.店舗名称"
		xSql = xSql & ",'" & agDummyDate & "' AS 売上日"
		xSql = xSql & ",'' AS 曜日"	
	    Select Case apUriageZeiKbn
	    Case P_CON_JUNURI_ZEIKOMI
    		xSql = xSql & ",SUM(ISNULL(A_日別売上F.純売上 + A_日別売上F.消費税,0)) AS 売上実績 "
	    Case P_CON_JUNURI_ZEINUKI
    		xSql = xSql & ",SUM(ISNULL(A_日別売上F.純売上,0)) AS 売上実績 "
	    Case P_CON_SOUURI_ZEIKOMI
    		xSql = xSql & ",SUM(ISNULL(A_日別売上F.総売上 + A_日別売上F.消費税 + A_日別売上F.値割引税,0)) AS 売上実績 "
	    Case Else
    		xSql = xSql & ",SUM(ISNULL(A_日別売上F.総売上,0)) AS 売上実績 "
	    End Select
		'項目ﾀｲﾄﾙ
		For xIdx = 1 To 9
			xSql = xSql & ",ISNULL(M_FFF業績項目.項目名" & xIdx
			xSql = xSql & "       ,ISNULL(M_FFF業績項目2.項目名" & xIdx
			xSql = xSql & "              ,ISNULL(M_FFF業績項目3.項目名" & xIdx  & ",''))) AS 項目名" & xIdx
		Next
		xSql = xSql & ",ISNULL(M_FFF業績項目.優先順位"
		xSql = xSql & "        ,ISNULL(M_FFF業績項目2.優先順位"
		xSql = xSql & "               ,ISNULL(M_FFF業績項目3.優先順位,0))) AS 改ﾍﾟｰｼﾞﾌﾗｸﾞ "
	End If
	'既存店区分
	xSql = xSql & ",CASE WHEN ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ開始日付,'" & agDummyDate & "') <= '" & apstrDateF_Z & "'"
	xSql = xSql & "       AND ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ終了日付,'" & agDummyDate2 & "') >= '" & apstrDateT & "'"
	xSql = xSql & "      THEN 1 ELSE 0 END AS 既存店区分 "
	'** FROM **
	xSql = xSql & " FROM A_日別売上F with ( nolock ) "
	xSql = xSql & "LEFT JOIN M_店舗 ON"
	xSql = xSql & " A_日別売上F.企業CD = M_店舗.企業CD"
	xSql = xSql & " AND A_日別売上F.店舗CD = M_店舗.店舗CD "
	xSql = xSql & "LEFT JOIN M_店舗詳細 ON"
	xSql = xSql & " A_日別売上F.企業CD = M_店舗詳細.企業CD"
	xSql = xSql & " AND A_日別売上F.店舗CD = M_店舗詳細.店舗CD "
	xSql = xSql & "LEFT JOIN M_企業 ON "
	xSql = xSql & " A_日別売上F.企業CD = M_企業.企業CD "
	' 店舗が一致
	xSql = xSql & " LEFT JOIN (SELECT * FROM M_FFF業績項目 with ( nolock ) WHERE M_FFF業績項目.業態CD = 0) M_FFF業績項目 ON "
	xSql = xSql & " A_日別売上F.企業CD = M_FFF業績項目.企業CD "
	xSql = xSql & " AND A_日別売上F.店舗CD = M_FFF業績項目.店舗CD  "
	' 業態が一致
	xSql = xSql & " LEFT JOIN (SELECT * FROM M_FFF業績項目 with ( nolock ) WHERE M_FFF業績項目.店舗CD = 0) M_FFF業績項目2 ON "
	xSql = xSql & " A_日別売上F.企業CD = M_FFF業績項目2.企業CD "
	xSql = xSql & " AND M_店舗.業態CD = M_FFF業績項目2.業態CD "
	' 企業が一致
	xSql = xSql & " LEFT JOIN (SELECT * FROM M_FFF業績項目 with ( nolock ) "
	xSql = xSql & " WHERE M_FFF業績項目.店舗CD = 0 AND M_FFF業績項目.業態CD = 0) M_FFF業績項目3 ON  "
	xSql = xSql & " A_日別売上F.企業CD = M_FFF業績項目3.企業CD  "
	'(地区別)
	if agOutKbn = "1" then
		xSql = xSql & "LEFT JOIN M_地区 ON "
		xSql = xSql & " M_店舗.企業CD = M_地区.企業CD"
		xSql = xSql & " AND M_店舗.地区CD = M_地区.地区CD "
	'(業態別)
	elseif agOutKbn = "2" then
		xSql = xSql & "LEFT JOIN M_業態 ON"
		xSql = xSql & " M_店舗.企業CD = M_業態.企業CD"
		xSql = xSql & " AND M_店舗.業態CD = M_業態.業態CD "
	end if
	
	xSql = xSql & "WHERE "
	xSql = xSql & " A_日別売上F.企業CD = " & aplngKigyoCd
	'店舗範囲
	if trim(apstrTenpoCd) <> "" then
		xSql = xSql & " AND A_日別売上F.店舗CD IN (" & apstrTenpoCd & ")"
	end if
	'対象日付(前年)
	xSql = xSql & " AND A_日別売上F.売上日 >= '" & apstrDateF_Z & "'"
	xSql = xSql & " AND A_日別売上F.売上日 <= '" & apstrDateT_Z & "'"
	'店舗のみ出力
	xSql = xSql & " AND M_店舗.店舗区分 = 0 "
	
	'(店舗別)
	if agOutKbn <> "0" then
		xSql = xSql & " GROUP BY "
		xSql = xSql & " A_日別売上F.企業CD,A_日別売上F.店舗CD,M_企業.企業名称,M_店舗.店舗名称"
		xSql = xSql & ",CASE WHEN ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ開始日付,'" & agDummyDate & "') <= '" & apstrDateF_Z & "'"
		xSql = xSql & " AND ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ終了日付,'" & agDummyDate2 & "') >= '" & apstrDateT & "'"
		xSql = xSql & " THEN 1 ELSE 0 END"
		for xIdx = 1 to 9
			xSql = xSql & ",M_FFF業績項目.項目名" & xIdx 
		next 
		for xIdx = 1 to 9
			xSql = xSql & ",M_FFF業績項目2.項目名" & xIdx 
		next 
		for xIdx = 1 to 9
			xSql = xSql & ",M_FFF業績項目3.項目名" & xIdx 
		next 
'' add-sta 
		xSql = xSql & ", M_FFF業績項目.優先順位, M_FFF業績項目2.優先順位, M_FFF業績項目3.優先順位 "
'' add-end
		'(地区別)
		if agOutKbn = "1" then
			xSql = xSql & ",M_店舗.地区CD,M_地区.地区名称"
		'(業態別)
		else
			xSql = xSql & ",M_店舗.業態CD,M_業態.業態名称"
		end if
	end if	
	
    objRs.Open xSql, objConn
    
	if err<>0 then
		call csOutputLogTxt(err.number, "afInsWork2_J_Z(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "tar590")
		exit Function
	end if
	if objRs.EOF = false then
		xWork_Exist = 1			'対象データ有
	end if
	
	do until objRs.EOF
		
		'ワークにUpdate
		xSql = "UPDATE SVA_業績報告2 SET "
		xSql = xSql & " 前年実績 = " & objRs("売上実績")
		
		xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & " AND 作成日時 = '" & apstrSysDate & "'"
		xSql = xSql & " AND 企業CD = " & objRs("企業CD")
		xSql = xSql & " AND 店舗CD = " & objRs("店舗CD")
		xSql = xSql & " AND 年月日 = '" & objRs("売上日") & "'"
        xSql = xSql & " AND サーバー名 = '" & apstrServerName & "'"
		
		objConn.execute xSql,xCnt
	
		if err<>0 then
			call csOutputLogTxt(err.number, "afInsWork2_J_Z(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "tar590")
			exit Function
		end if
		if xCnt=0 then
			'ワークにInsert
			xSql = "INSERT INTO SVA_業績報告2 "
			xSql = xSql & "([SESSIONID], [作成日時], [出力区分], [企業CD], [企業名称L]"
			xSql = xSql & ", [業態地区CD], [業態地区名称]"
			xSql = xSql & ", [店舗CD], [店舗名称]"
			xSql = xSql & ", [既存店区分]"
			xSql = xSql & ", [年月日], [曜日], [月度], [期間]"
			xSql = xSql & ", [売上実績]"		 
			xSql = xSql & ", [前年実績]"
			xSql = xSql & ", [実労働時間]"		 
			xSql = xSql & ", [前年実労働時間]"		
			xSql = xSql & ", [人数]"		 
			xSql = xSql & ", [前年人数]"		  
			xSql = xSql & ", [人件費]"		
			xSql = xSql & ", [過不足]"		
			xSql = xSql & ", [ｶﾞｽ]"		
			xSql = xSql & ", [水道]"	
			xSql = xSql & ", [電気_100V]"	
			xSql = xSql & ", [電気_200V]"	
			xSql = xSql & ", [仕入金]"	
			xSql = xSql & ", [原体原価]"	
			xSql = xSql & ", [ｽﾀﾝﾊﾞｲ原価]"	
			xSql = xSql & ", [商品原価]"	
			for xIdx = 1 to 9
				xSql = xSql & ", [項目" & xIdx & "]"
			next 	
			for xIdx = 1 to 9
				xSql = xSql & ", [項目ﾀｲﾄﾙ" & xIdx & "]"
			next 	
'' add-sta 2005/11/08 Rev 5.11.9 by Abe
			xSql = xSql & ", [改ﾍﾟｰｼﾞﾌﾗｸﾞ] "
'' add-end 2005/11/08 Rev 5.11.9 by Abe
            xSql = xSql & ", [サーバー名]"
			xSql = xSql & ") VALUES ("
			
			xSql = xSql & "'" & apstrSessionID & "'"
			xSql = xSql & ",'" & apstrSysDate & "'"
			'出力区分
			if agOutKbn = "0" then
				xSql = xSql & ",0" 
			else
				xSql = xSql & ",1"
			end if
			xSql = xSql & "," & objRs("企業CD") & ",'" & objRs("企業名称") & "'"
			xSql = xSql & "," & objRs("業態地区CD") & ",'" & objRs("業態地区名称") & "'"
			xSql = xSql & "," & objRs("店舗CD") & ",'" & objRs("店舗名称") & "'"
			'既存店区分
			xSql = xSql & "," & objRs("既存店区分")
			xSql = xSql & ",'" & objRs("売上日") & "'"
			'曜日
			xSql = xSql & ",'" & objRs("曜日") & "'"
			'月度
			if agOutKbn = "0" then					'店舗別
				xSql = xSql & ",'" & agstrNengetu & "'"
			else
				xSql = xSql & ",''"
			end if
			'範囲
			'xSql = xSql & ",'" & apstrDateF & apstrDateT_Disp & "'"
			xSql = xSql & ",'" & apstrDate & "'"
			
			xSql = xSql & ",0," & objRs("売上実績")
			xSql = xSql & ",0,0,0,0,0,0,0,0,0,0,0,0,0,0 "
''			xSql = xSql & "," & objRs("売上実績")
''			xSql = xSql & ",0,0,0,0,0,0,0,0,0,0,0,0,0,0,0 "
			for xIdx = 1 to 9
				xSql = xSql & ",0"
			next 	
			for xIdx = 1 to 9
				xSql = xSql & ",'" & objRs("項目名" & xIdx) & "'"
			next 	
'' add-sta 2005/11/08 Rev 5.11.9 by Abe
			' 改ﾍﾟｰｼﾞﾌﾗｸﾞ
''			xSql = xSql & ", ''"
			xSql = xSql & ", '" & objRs("改ﾍﾟｰｼﾞﾌﾗｸﾞ") & "'"
'' add-end 2005/11/08 Rev 5.11.9 by Abe
            xSql = xSql & ",'" & apstrServerName & "'"    'サーバー名
			xSql = xSql & ")"
			
			objConn.execute xSql,xCnt
			'エラー
			if err<>0 then
				call csOutputLogTxt(err.number, "afInsWork2_J_Z(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "tar590")
				call asErrorHTML(99)
				exit Function
			end if	
			
		end if		
		
		objRs.MoveNext
		
	loop
	
	objRs.Close      	
	
	afInsWork2_J_Z = true

end Function

Function afInsWork2_Gyoseki
'************************************************************************
'*  関数名　　: afInsWork2_Gyoseki
'*  版数　　　: 001
'*  機能概要　: ワーク作成(業績データ)
'*  引数　　　: 無し
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　:
'*  更新履歴　: 2005/04/17 Ver 001 版数を001とする  by nishimura
'*            : 2005/11/08 Rev 5.11.9 業績報告書改善対応 by 安倍
'*            : 2008/01/22 Rev 8.1.22 新環境バグ対応＊2005互換モードによるバグ修正 by M.Iiduka
'*          　: Rev 19.10.7 No.19_025 業績報告書の値が桁数オーバーした際に＊になる件の改修(s-920)  by 川浪
'************************************************************************
Dim xSql
Dim xCnt
Dim xIdx

On Error Resume Next

	afInsWork2_Gyoseki = False
	
	'--------------------------------------------------------------------
	'業績データを抽出
	'--------------------------------------------------------------------
	'①A_日別業績F抽出から対象日付データを抽出しワークに挿入
	'--------------------------------------------------------------------
	
	If agOutKbn <> "0" Then
	'(地区・業態別)
		'店別に抽出したデータを地区・業態でグループ化し抽出
		xSql = xSql & "SELECT"
		xSql = xSql & " 企業CD"
		xSql = xSql & ",企業名称"
		xSql = xSql & ",業態地区CD"
		xSql = xSql & ",業態地区名称"
		xSql = xSql & ",店舗CD"
		xSql = xSql & ",店舗名称"
		xSql = xSql & ",'" & agDummyDate & "' AS 売上日"
		xSql = xSql & ",'' AS 曜日"
		xSql = xSql & ",SUM(ISNULL(ｶﾞｽ,0)) AS ｶﾞｽ "
		xSql = xSql & ",SUM(ISNULL(水道,0)) AS 水道 "
		xSql = xSql & ",SUM(ISNULL(電気_100V,0)) AS 電気_100V "
		xSql = xSql & ",SUM(ISNULL(電気_200V,0)) AS 電気_200V "
		xSql = xSql & ",SUM(ISNULL(原体原価,0)) AS 原体原価"
		xSql = xSql & ",SUM(ISNULL(ｽﾀﾝﾊﾞｲ原価,0)) AS ｽﾀﾝﾊﾞｲ原価"
		xSql = xSql & ",SUM(ISNULL(商品原価,0)) AS 商品原価"
		For xIdx = 1 To 9
			xSql = xSql & ",SUM(ISNULL(項目" & xIdx & ",0)) AS 項目" & xIdx
		Next
		For xIdx = 1 To 9
			xSql = xSql & ",項目名" & xIdx
		Next
		xSql = xSql & ",既存店区分"
		xSql = xSql & ", 改ﾍﾟｰｼﾞﾌﾗｸﾞ "
		xSql = xSql & " FROM ("
	End If
	
	'--------------------------------------------------------------------
	'売上日単位に抽出
	'--------------------------------------------------------------------
	xSql = xSql & " SELECT"
	xSql = xSql & " A_日別業績F.企業CD"
	xSql = xSql & ",M_企業.企業名称"
	If agOutKbn = "0" Then
	'(店舗別)
		xSql = xSql & ",0 AS 業態地区CD"
		xSql = xSql & ",'' AS 業態地区名称"
	ElseIf agOutKbn = "1" Then
	'(地区別)
		xSql = xSql & ",M_店舗.地区CD AS 業態地区CD"	'地区コード
		xSql = xSql & ",M_地区.地区名称 AS 業態地区名称"'地区名称
	Else
	'(業態別)
		xSql = xSql & ",M_店舗.業態CD AS 業態地区CD"	'業態コード
		xSql = xSql & ",M_業態.業態名称 AS 業態地区名称"'業態名称
	End If
	xSql = xSql & ",A_日別業績F.店舗CD AS 店舗CD"
	xSql = xSql & ",M_店舗.店舗名称"
	xSql = xSql & ",A_日別業績F.売上日 AS 売上日"
	'曜日
	xSql = xSql & ",LEFT(DATENAME(WEEKDAY,A_日別業績F.売上日),1) AS 曜日"
	'--------------------------------------------------------------------
	'ｶﾞｽ、水道、電気_100V、電気_200V取得  ※「当日のデータ － 直近過去データ」で計算される
	'--------------------------------------------------------------------
	'ｶﾞｽ
	xSql = xSql & ",CASE WHEN ISNULL(WK_ｶﾞｽ.ｶﾞｽ,0) - ISNULL(WK_ｶﾞｽ.近日過去ｶﾞｽ,0) >= 0 "
	xSql = xSql & "      THEN ISNULL(WK_ｶﾞｽ.ｶﾞｽ,0) - ISNULL(WK_ｶﾞｽ.近日過去ｶﾞｽ,0) "
	xSql = xSql & "      ELSE 10000 + ( ISNULL(WK_ｶﾞｽ.ｶﾞｽ,0) - ISNULL(WK_ｶﾞｽ.近日過去ｶﾞｽ,0) ) "
	xSql = xSql & " END AS ｶﾞｽ "
	'水道
	xSql = xSql & ",CASE WHEN ISNULL(WK_水道.水道,0) - ISNULL(WK_水道.近日過去水道,0) >= 0 "
	xSql = xSql & "      THEN ISNULL(WK_水道.水道,0) - ISNULL(WK_水道.近日過去水道,0) "
	xSql = xSql & "      ELSE 10000 + ( ISNULL(WK_水道.水道,0) - ISNULL(WK_水道.近日過去水道,0) ) "
	xSql = xSql & " END AS 水道 "
	'電気_100V
	xSql = xSql & ",CASE WHEN ISNULL(WK_電気_100V.電気_100V,0) - ISNULL(WK_電気_100V.近日過去電気_100V,0) >= 0 "
	xSql = xSql & "      THEN ISNULL(WK_電気_100V.電気_100V,0) - ISNULL(WK_電気_100V.近日過去電気_100V,0) "
	xSql = xSql & "      ELSE 100000 + ( ISNULL(WK_電気_100V.電気_100V,0) - ISNULL(WK_電気_100V.近日過去電気_100V,0) ) "
	xSql = xSql & " END AS 電気_100V "
	'電気_200V
	xSql = xSql & ",CASE WHEN ISNULL(WK_電気_200V.電気_200V,0) - ISNULL(WK_電気_200V.近日過去電気_200V,0) >= 0 "
	xSql = xSql & "      THEN ISNULL(WK_電気_200V.電気_200V,0) - ISNULL(WK_電気_200V.近日過去電気_200V,0) "
	xSql = xSql & "      ELSE 100000 + ( ISNULL(WK_電気_200V.電気_200V,0) - ISNULL(WK_電気_200V.近日過去電気_200V,0) ) "
	xSql = xSql & " END AS 電気_200V "
	'--------------------------------------------------------------------
	'原体原価、ｽﾀﾝﾊﾞｲ原価、商品原価、項目1～9
	'--------------------------------------------------------------------
	xSql = xSql & ",A_日別業績F.原体原価 AS 原体原価"
	xSql = xSql & ",A_日別業績F.ｽﾀﾝﾊﾞｲ原価 AS ｽﾀﾝﾊﾞｲ原価"
	xSql = xSql & ",A_日別業績F.商品原価 AS 商品原価"
	For xIdx = 1 To 9
		xSql = xSql & ",A_日別業績F.項目" & xIdx & " AS 項目" & xIdx
	Next
	'既存店区分
	xSql = xSql & ",CASE WHEN ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ開始日付,'" & agDummyDate & "') <= '" & apstrDateF_Z & "'"
	xSql = xSql & "       AND ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ終了日付,'" & agDummyDate2 & "') >= '" & apstrDateT & "'"
	xSql = xSql & "      THEN 1 ELSE 0 END AS 既存店区分 "
	If agOutKbn = "0" Then
	'(店舗別)
		'項目ﾀｲﾄﾙ
		For xIdx = 1 To 9
			'企業設定を表示
			xSql = xSql & ",ISNULL(M_FFF業績項目.項目名" & xIdx
			xSql = xSql & "       ,ISNULL(M_FFF業績項目2.項目名" & xIdx
			xSql = xSql & "              ,ISNULL(M_FFF業績項目3.項目名" & xIdx  & ",''))) AS 項目名" & xIdx
		Next
		' 改ﾍﾟｰｼﾞﾌﾗｸﾞ
		xSql = xSql & ", ISNULL(M_FFF業績項目3.優先順位,0) AS 改ﾍﾟｰｼﾞﾌﾗｸﾞ "
	Else
	'(地区・業態別)
		For xIdx = 1 To 9
			xSql = xSql & ",ISNULL(M_FFF業績項目.項目名" & xIdx
			xSql = xSql & "       ,ISNULL(M_FFF業績項目2.項目名" & xIdx
			xSql = xSql & "              ,ISNULL(M_FFF業績項目3.項目名" & xIdx  & ",''))) AS 項目名" & xIdx
		Next
		' 改ﾍﾟｰｼﾞﾌﾗｸﾞ
		xSql = xSql & ",ISNULL(M_FFF業績項目.優先順位"
		xSql = xSql & "       ,ISNULL(M_FFF業績項目2.優先順位"
		xSql = xSql & "              ,ISNULL(M_FFF業績項目3.優先順位,0))) AS 改ﾍﾟｰｼﾞﾌﾗｸﾞ "
	End If
	xSql = xSql & "  FROM A_日別業績F with ( nolock ) "
	xSql = xSql & "  LEFT JOIN M_店舗 "
	xSql = xSql & "    ON A_日別業績F.企業CD = M_店舗.企業CD "
	xSql = xSql & "   AND A_日別業績F.店舗CD = M_店舗.店舗CD "
	xSql = xSql & "  LEFT JOIN M_店舗詳細 "
	xSql = xSql & "    ON A_日別業績F.企業CD = M_店舗詳細.企業CD "
	xSql = xSql & "   AND A_日別業績F.店舗CD = M_店舗詳細.店舗CD "
	xSql = xSql & "  LEFT JOIN M_企業 "
	xSql = xSql & "    ON A_日別業績F.企業CD = M_企業.企業CD "
	' 店舗が一致
	xSql = xSql & "  LEFT JOIN (SELECT * FROM M_FFF業績項目 with ( nolock ) WHERE M_FFF業績項目.業態CD = 0) M_FFF業績項目 "
	xSql = xSql & "    ON A_日別業績F.企業CD = M_FFF業績項目.企業CD "
	xSql = xSql & "   AND A_日別業績F.店舗CD = M_FFF業績項目.店舗CD "
	' 業態が一致
	xSql = xSql & "  LEFT JOIN (SELECT * FROM M_FFF業績項目 with ( nolock ) WHERE M_FFF業績項目.店舗CD = 0) M_FFF業績項目2 "
	xSql = xSql & "    ON A_日別業績F.企業CD = M_FFF業績項目2.企業CD "
	xSql = xSql & "   AND M_店舗.業態CD = M_FFF業績項目2.業態CD "
	' 企業が一致
	xSql = xSql & "  LEFT JOIN (SELECT * FROM M_FFF業績項目 with ( nolock ) "
	xSql = xSql & "              WHERE M_FFF業績項目.店舗CD = 0 AND M_FFF業績項目.業態CD = 0) M_FFF業績項目3 "
	xSql = xSql & "    ON A_日別業績F.企業CD = M_FFF業績項目3.企業CD "
	If agOutKbn = "1" Then
	'(地区別)
		xSql = xSql & "  LEFT JOIN M_地区 "
		xSql = xSql & "    ON M_店舗.企業CD = M_地区.企業CD "
		xSql = xSql & "   AND M_店舗.地区CD = M_地区.地区CD "
	ElseIf agOutKbn = "2" Then
	'(業態別)
		xSql = xSql & "  LEFT JOIN M_業態 "
		xSql = xSql & "    ON M_店舗.企業CD = M_業態.企業CD "
		xSql = xSql & "   AND M_店舗.業態CD = M_業態.業態CD "
	End If
	'指定範囲直近のMAX(売上日)のｶﾞｽ,水道,電気_100V,電気_200V
	'ガス
	xSql = xSql & "  LEFT JOIN ( "
	xSql = xSql & "       SELECT A_日別業績F.企業CD "
	xSql = xSql & "            , A_日別業績F.店舗CD "
	xSql = xSql & "            , A_日別業績F.売上日 "
	xSql = xSql & "            , A_日別業績F.ｶﾞｽ "
	xSql = xSql & "            , lag(A_日別業績F.ｶﾞｽ) over (partition by A_日別業績F.企業CD,A_日別業績F.店舗CD order by MAX(CASE WHEN A_日別業績F.売上日 > TBL_ｶﾞｽ.売上日 THEN TBL_ｶﾞｽ.売上日 ELSE '' END) ) as 近日過去ｶﾞｽ "
	xSql = xSql & "         FROM A_日別業績F "
	xSql = xSql & "         LEFT JOIN ( "
	xSql = xSql & "              SELECT 企業CD "
	xSql = xSql & "                   , 店舗CD "
	xSql = xSql & "                   , 売上日 "
	xSql = xSql & "                   , ｶﾞｽ "
	xSql = xSql & "                FROM A_日別業績F with ( nolock ) "
	xSql = xSql & "               WHERE 企業CD = " & aplngKigyoCd
	xSql = xSql & "                 AND 店舗CD IN (" & apstrTenpoCd & ") "
	xSql = xSql & "                 AND 売上日 <= '" & apstrDateT & "' "
	xSql = xSql & "                 AND ｶﾞｽ <> 0 "
	xSql = xSql & "                   ) AS TBL_ｶﾞｽ "
	xSql = xSql & "           ON A_日別業績F.企業CD = TBL_ｶﾞｽ.企業CD "
	xSql = xSql & "          AND A_日別業績F.店舗CD = TBL_ｶﾞｽ.店舗CD "
	xSql = xSql & "        WHERE A_日別業績F.企業CD = " & aplngKigyoCd
	xSql = xSql & "          AND A_日別業績F.店舗CD IN (" & apstrTenpoCd & ") "
	xSql = xSql & "          AND A_日別業績F.売上日 >= dateadd(d, -31,'" & apstrDateF & "' )"
	xSql = xSql & "          AND A_日別業績F.売上日 <= '" & apstrDateT & "' "
	xSql = xSql & "          AND A_日別業績F.ｶﾞｽ <> 0 "
	xSql = xSql & "        GROUP BY A_日別業績F.企業CD "
	xSql = xSql & "            , A_日別業績F.店舗CD "
	xSql = xSql & "            , A_日別業績F.売上日 "
	xSql = xSql & "            , A_日別業績F.ｶﾞｽ "
	xSql = xSql & "            ) AS WK_ｶﾞｽ "
	xSql = xSql & "    ON A_日別業績F.企業CD = WK_ｶﾞｽ.企業CD "
	xSql = xSql & "   AND A_日別業績F.店舗CD = WK_ｶﾞｽ.店舗CD "
	xSql = xSql & "   AND A_日別業績F.売上日 = WK_ｶﾞｽ.売上日 "
	'水道
	xSql = xSql & "  LEFT JOIN ( "
	xSql = xSql & "       SELECT A_日別業績F.企業CD "
	xSql = xSql & "            , A_日別業績F.店舗CD "
	xSql = xSql & "            , A_日別業績F.売上日 "
	xSql = xSql & "            , A_日別業績F.水道 "
	xSql = xSql & "            , lag(A_日別業績F.水道) over (partition by A_日別業績F.企業CD,A_日別業績F.店舗CD order by MAX(CASE WHEN A_日別業績F.売上日 > TBL_水道.売上日 THEN TBL_水道.売上日 ELSE '' END) )   as 近日過去水道 "
	xSql = xSql & "         FROM A_日別業績F with ( nolock ) "
	xSql = xSql & "         LEFT JOIN ( "
	xSql = xSql & "              SELECT 企業CD "
	xSql = xSql & "                   , 店舗CD "
	xSql = xSql & "                   , 売上日 "
	xSql = xSql & "                   , 水道 "
	xSql = xSql & "                FROM A_日別業績F with ( nolock ) "
	xSql = xSql & "               WHERE 企業CD = " & aplngKigyoCd
	xSql = xSql & "                 AND 店舗CD IN (" & apstrTenpoCd & ") "
	xSql = xSql & "                 AND 売上日 <= '" & apstrDateT & "' "
	xSql = xSql & "                 AND 水道 <> 0 "
	xSql = xSql & "                   ) AS TBL_水道 "
	xSql = xSql & "           ON A_日別業績F.企業CD = TBL_水道.企業CD "
	xSql = xSql & "          AND A_日別業績F.店舗CD = TBL_水道.店舗CD "
	xSql = xSql & "        WHERE A_日別業績F.企業CD = " & aplngKigyoCd
	xSql = xSql & "          AND A_日別業績F.店舗CD IN (" & apstrTenpoCd & ") "
	xSql = xSql & "          AND A_日別業績F.売上日 >= dateadd(d, -31,'" & apstrDateF &  "' )"
	xSql = xSql & "          AND A_日別業績F.売上日 <= '" & apstrDateT & "' "
	xSql = xSql & "          AND A_日別業績F.水道 <> 0 "
	xSql = xSql & "        GROUP BY A_日別業績F.企業CD "
	xSql = xSql & "            , A_日別業績F.店舗CD "
	xSql = xSql & "            , A_日別業績F.売上日 "
	xSql = xSql & "            , A_日別業績F.水道 "
	xSql = xSql & "            ) AS WK_水道 "
	xSql = xSql & "    ON A_日別業績F.企業CD = WK_水道.企業CD "
	xSql = xSql & "   AND A_日別業績F.店舗CD = WK_水道.店舗CD "
	xSql = xSql & "   AND A_日別業績F.売上日 = WK_水道.売上日 "
	'電気_100V
	xSql = xSql & "  LEFT JOIN ( "
	xSql = xSql & "       SELECT A_日別業績F.企業CD "
	xSql = xSql & "            , A_日別業績F.店舗CD "
	xSql = xSql & "            , A_日別業績F.売上日 "
	xSql = xSql & "            , A_日別業績F.電気_100V "
	xSql = xSql & "            , lag(A_日別業績F.電気_100V) over (partition by A_日別業績F.企業CD,A_日別業績F.店舗CD order by MAX(CASE WHEN A_日別業績F.売上日 > TBL_電気_100V.売上日 THEN TBL_電気_100V.売上日 ELSE '' END) )  as 近日過去電気_100V "
	xSql = xSql & "         FROM A_日別業績F "
	xSql = xSql & "         LEFT JOIN ( "
	xSql = xSql & "              SELECT 企業CD "
	xSql = xSql & "                   , 店舗CD "
	xSql = xSql & "                   , 売上日 "
	xSql = xSql & "                   , 電気_100V "
	xSql = xSql & "                FROM A_日別業績F with ( nolock ) "
	xSql = xSql & "               WHERE 企業CD = " & aplngKigyoCd
	xSql = xSql & "                 AND 店舗CD IN (" & apstrTenpoCd & ") "
	xSql = xSql & "                 AND 売上日 <= '" & apstrDateT & "' "
	xSql = xSql & "                 AND 電気_100V <> 0 "
	xSql = xSql & "                   ) AS TBL_電気_100V "
	xSql = xSql & "           ON A_日別業績F.企業CD = TBL_電気_100V.企業CD "
	xSql = xSql & "          AND A_日別業績F.店舗CD = TBL_電気_100V.店舗CD "
	xSql = xSql & "        WHERE A_日別業績F.企業CD = " & aplngKigyoCd
	xSql = xSql & "          AND A_日別業績F.店舗CD IN (" & apstrTenpoCd & ") "
	xSql = xSql & "          AND A_日別業績F.売上日 >= dateadd(d, -31,'" & apstrDateF & "') "
	xSql = xSql & "          AND A_日別業績F.売上日 <= '" & apstrDateT & "' "
	xSql = xSql & "          AND A_日別業績F.電気_100V <> 0 "
	xSql = xSql & "        GROUP BY A_日別業績F.企業CD "
	xSql = xSql & "            , A_日別業績F.店舗CD "
	xSql = xSql & "            , A_日別業績F.売上日 "
	xSql = xSql & "            , A_日別業績F.電気_100V "
	xSql = xSql & "            ) AS WK_電気_100V "
	xSql = xSql & "    ON A_日別業績F.企業CD = WK_電気_100V.企業CD "
	xSql = xSql & "   AND A_日別業績F.店舗CD = WK_電気_100V.店舗CD "
	xSql = xSql & "   AND A_日別業績F.売上日 = WK_電気_100V.売上日 "
	'電気_200V
	xSql = xSql & "  LEFT JOIN ( "
	xSql = xSql & "       SELECT A_日別業績F.企業CD "
	xSql = xSql & "            , A_日別業績F.店舗CD "
	xSql = xSql & "            , A_日別業績F.売上日 "
	xSql = xSql & "            , A_日別業績F.電気_200V "
	xSql = xSql & "            , lag(A_日別業績F.電気_200V) over (partition by A_日別業績F.企業CD,A_日別業績F.店舗CD order by MAX(CASE WHEN A_日別業績F.売上日 > TBL_電気_200V.売上日 THEN TBL_電気_200V.売上日 ELSE '' END) )  as 近日過去電気_200V "
	xSql = xSql & "         FROM A_日別業績F "
	xSql = xSql & "         LEFT JOIN ( "
	xSql = xSql & "              SELECT 企業CD "
	xSql = xSql & "                   , 店舗CD "
	xSql = xSql & "                   , 売上日 "
	xSql = xSql & "                   , 電気_200V "
	xSql = xSql & "                FROM A_日別業績F with ( nolock ) "
	xSql = xSql & "               WHERE 企業CD = " & aplngKigyoCd
	xSql = xSql & "                 AND 店舗CD IN (" & apstrTenpoCd & ") "
	xSql = xSql & "                 AND 売上日 <= '" & apstrDateT & "' "
	xSql = xSql & "                 AND 電気_200V <> 0 "
	xSql = xSql & "                   ) AS TBL_電気_200V "
	xSql = xSql & "           ON A_日別業績F.企業CD = TBL_電気_200V.企業CD "
	xSql = xSql & "          AND A_日別業績F.店舗CD = TBL_電気_200V.店舗CD "
	xSql = xSql & "        WHERE A_日別業績F.企業CD = " & aplngKigyoCd
	xSql = xSql & "          AND A_日別業績F.店舗CD IN (" & apstrTenpoCd & ") "
	xSql = xSql & "          AND A_日別業績F.売上日 >= dateadd(d, -31,'" & apstrDateF & "' )"
	xSql = xSql & "          AND A_日別業績F.売上日 <= '" & apstrDateT & "' "
	xSql = xSql & "          AND A_日別業績F.電気_200V <> 0 "
	xSql = xSql & "        GROUP BY A_日別業績F.企業CD "
	xSql = xSql & "            , A_日別業績F.店舗CD "
	xSql = xSql & "            , A_日別業績F.売上日 "
	xSql = xSql & "            , A_日別業績F.電気_200V "
	xSql = xSql & "            ) AS WK_電気_200V "
	xSql = xSql & "    ON A_日別業績F.企業CD = WK_電気_200V.企業CD "
	xSql = xSql & "   AND A_日別業績F.店舗CD = WK_電気_200V.店舗CD "
	xSql = xSql & "   AND A_日別業績F.売上日 = WK_電気_200V.売上日 "
	'** WHERE **
	xSql = xSql & " WHERE "
	xSql = xSql & " A_日別業績F.企業CD = " & aplngKigyoCd
	'店舗範囲
	If Trim(apstrTenpoCd) <> "" Then
		xSql = xSql & " AND A_日別業績F.店舗CD IN (" & apstrTenpoCd & ")"
	End If
	'対象日付(前年)
	xSql = xSql & " AND A_日別業績F.売上日 >= '" & apstrDateF & "'"
	xSql = xSql & " AND A_日別業績F.売上日 <= '" & apstrDateT & "'"
	'店舗のみ出力
	xSql = xSql & " AND M_店舗.店舗区分 = 0 "
	If agOutKbn <> "0" Then
	'(地区・業態別)
		xSql = xSql & ") 日別業績"
		xSql = xSql & " GROUP BY "
		xSql = xSql & " 企業CD "
		xSql = xSql & ",企業名称 "
		xSql = xSql & ",業態地区CD "
		xSql = xSql & ",業態地区名称 "
		xSql = xSql & ",店舗CD "
		xSql = xSql & ",店舗名称 "
		xSql = xSql & ",既存店区分 "
		For xIdx = 1 To 9
			xSql = xSql & ",項目名" & xIdx
		Next
		xSql = xSql & ",改ﾍﾟｰｼﾞﾌﾗｸﾞ "
	End If	
	'** 実行 **
    objRs.Open xSql, objConn
	If err<>0 Then
		Call csOutputLogTxt(err.number, "afInsWork2_Gyoseki(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "tar590")
		Exit Function
	End If
	If objRs.EOF = False Then
		'対象データ有
		xWork_Exist = 1
	End If
	
	Do Until objRs.EOF
		
		'ワークにUpdate
		xSql = "UPDATE SVA_業績報告2 SET "
		xSql = xSql & " ｶﾞｽ = " & CCur(objRs("ｶﾞｽ"))
		xSql = xSql & ",水道 = " & CCur(objRs("水道"))
		xSql = xSql & ",電気_100V = " & CCur(objRs("電気_100V"))
		xSql = xSql & ",電気_200V = " & CCur(objRs("電気_200V"))
		xSql = xSql & ",原体原価 = " & objRs("原体原価")
		xSql = xSql & ",ｽﾀﾝﾊﾞｲ原価 = " & objRs("ｽﾀﾝﾊﾞｲ原価")
		xSql = xSql & ",商品原価 = " & objRs("商品原価")
		For xIdx = 1 To 9
			xSql = xSql & ",項目" & xIdx & " = " & objRs("項目" & xIdx)
		Next
		xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & "   AND 作成日時 = '" & apstrSysDate & "'"
		xSql = xSql & "   AND 企業CD = " & objRs("企業CD")
		xSql = xSql & "   AND 店舗CD = " & objRs("店舗CD")
		xSql = xSql & "   AND 年月日 = '" & objRs("売上日") & "'"
        xSql = xSql & "   AND サーバー名 = '" & apstrServerName & "'"
		'** 実行 **
		objConn.execute xSql,xCnt
		If err<>0 Then
			Call csOutputLogTxt(err.number, "afInsWork2_Gyoseki(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "tar590")
			Exit Function
		End If
		If xCnt=0 Then
			'ワークにInsert
			xSql = "INSERT INTO SVA_業績報告2 "
			xSql = xSql & "([SESSIONID], [作成日時], [出力区分], [企業CD], [企業名称L]"
			xSql = xSql & ", [業態地区CD], [業態地区名称]"
			xSql = xSql & ", [店舗CD], [店舗名称]"
			xSql = xSql & ", [既存店区分]"
			xSql = xSql & ", [年月日], [曜日], [月度], [期間]"
			xSql = xSql & ", [売上実績]"
			xSql = xSql & ", [前年実績]"
			xSql = xSql & ", [実労働時間]"
			xSql = xSql & ", [前年実労働時間]"
			xSql = xSql & ", [人数]"
			xSql = xSql & ", [前年人数]"
			xSql = xSql & ", [人件費]"
			xSql = xSql & ", [過不足]"
			xSql = xSql & ", [ｶﾞｽ]"
			xSql = xSql & ", [水道]"
			xSql = xSql & ", [電気_100V]"
			xSql = xSql & ", [電気_200V]"
			xSql = xSql & ", [仕入金]"
			xSql = xSql & ", [原体原価]"
			xSql = xSql & ", [ｽﾀﾝﾊﾞｲ原価]"
			xSql = xSql & ", [商品原価]"
			For xIdx = 1 To 9
				xSql = xSql & ", [項目" & xIdx & "]"
			Next 	
			For xIdx = 1 To 9
				xSql = xSql & ", [項目ﾀｲﾄﾙ" & xIdx & "]"
			Next
			xSql = xSql & ", [改ﾍﾟｰｼﾞﾌﾗｸﾞ] "
            xSql = xSql & ", [サーバー名]"
			xSql = xSql & ") VALUES ("
			xSql = xSql & "'"  & apstrSessionID & "'"
			xSql = xSql & ",'" & apstrSysDate & "'"
			'出力区分
			If agOutKbn = "0" Then
				xSql = xSql & ",0" 
			Else
				xSql = xSql & ",1"
			End If
			xSql = xSql & ","  & objRs("企業CD")
			xSql = xSql & ",'" & objRs("企業名称") & "'"
			xSql = xSql & ","  & objRs("業態地区CD")
			xSql = xSql & ",'" & objRs("業態地区名称") & "'"
			xSql = xSql & ","  & objRs("店舗CD")
			xSql = xSql & ",'" & objRs("店舗名称") & "'"
			'既存店区分
			xSql = xSql & ","  & objRs("既存店区分")
			xSql = xSql & ",'" & objRs("売上日") & "'"
			'曜日
			xSql = xSql & ",'" & objRs("曜日") & "'"
			'月度
			If agOutKbn = "0" Then
				'店舗別
				xSql = xSql & ",'" & agstrNengetu & "'"
			Else
				xSql = xSql & ",''"
			End If
			'範囲
			xSql = xSql & ",'" & apstrDate & "'"
			'売上実績
			xSql = xSql & ",0 "
			'前年実績
			xSql = xSql & ",0"
			'実労働時間
			xSql = xSql & ",0 "
			'前年実労働時間
			xSql = xSql & ",0"
			'人数
			xSql = xSql & ",0 "
			'前年人数
			xSql = xSql & ",0"
			'人件費
			xSql = xSql & ",0"
			'過不足
			xSql = xSql & ",0"
			'ｶﾞｽ
			xSql = xSql & "," & CCur(objRs("ｶﾞｽ"))
			'水道
			xSql = xSql & "," & CCur(objRs("水道"))
			'電気_100V
			xSql = xSql & "," & CCur(objRs("電気_100V"))
			'電気_200V
			xSql = xSql & "," & CCur(objRs("電気_200V"))
			'仕入金
			xSql = xSql & ",0"
			'原体原価
			xSql = xSql & "," & objRs("原体原価")
			'ｽﾀﾝﾊﾞｲ原価
			xSql = xSql & "," & objRs("ｽﾀﾝﾊﾞｲ原価")
			'商品原価
			xSql = xSql & "," & objRs("商品原価")
			For xIdx = 1 To 9
				xSql = xSql & "," & objRs("項目" & xIdx)
			Next
			For xIdx = 1 To 9
				xSql = xSql & ",'" & objRs("項目名" & xIdx) & "'"
			Next
			' 改ﾍﾟｰｼﾞﾌﾗｸﾞ
			xSql = xSql & ", '" & objRs("改ﾍﾟｰｼﾞﾌﾗｸﾞ") & "'"
            xSql = xSql & ",'" & apstrServerName & "'"    'サーバー名
			xSql = xSql & ")"
			'** 実行 **
			objConn.execute xSql,xCnt
			If err<>0 Then
				'エラー
				Call csOutputLogTxt(err.number, "afInsWork2_Gyoseki(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "tar590")
				Call asErrorHTML(99)
				Exit Function
			End If
		End If
		
		objRs.MoveNext
	Loop
	
	objRs.Close
	
	afInsWork2_Gyoseki = True

End Function
%>

<%
Function afInsWork2_Jitudo_T
'************************************************************************
'*  関数名　　: afInsWork2_Jitudo_T
'*  版数　　　: 001
'*  機能概要　: ワーク作成(日別実働時間データ)
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2005/04/17 Ver 001 版数を001とする  by nishimura
'*            : 2005/11/08 Rev 5.11.9 業績報告書改善対応 by 安倍
'*          　: Rev 19.10.7 No.19_025 業績報告書の値が桁数オーバーした際に＊になる件の改修(s-920)  by 川浪
'************************************************************************
Dim xSql
Dim xCnt
Dim xIdx

On Error Resume Next

	afInsWork2_Jitudo_T = False
	
	'--------------------------------------------------------------------
	'日別実働時間データを抽出
	'--------------------------------------------------------------------
	'①B_日別実働時間F抽出から対象日付データを抽出しワークに挿入
	'--------------------------------------------------------------------
	xSql = xSql & "SELECT "
	xSql = xSql & " B_日別実働時間F.企業CD"
	xSql = xSql & ",M_企業.企業名称"
	If agOutKbn = "0" Then
	'(店舗別)
		xSql = xSql & ",0 AS 業態地区CD"
		xSql = xSql & ",'' AS 業態地区名称"	
		xSql = xSql & ",B_日別実働時間F.店舗CD AS 店舗CD"
		xSql = xSql & ",M_店舗.店舗名称"
		xSql = xSql & ",B_日別実働時間F.年月日 AS 売上日"
		'曜日
		xSql = xSql & ",LEFT(DATENAME(WEEKDAY,B_日別実働時間F.年月日),1) AS 曜日"
		xSql = xSql & ",SUM(ISNULL(B_日別実働時間F.人件費,0)) AS 人件費"
		xSql = xSql & ",SUM(ISNULL(B_日別実働時間F.実労働時間,0)) AS 実労働時間"
		xSql = xSql & ",SUM(ISNULL(B_日別実働時間F.人数,0)) AS 人数"
		'項目ﾀｲﾄﾙ
		For xIdx = 1 To 9
			'企業設定を表示
			xSql = xSql & ",ISNULL(M_FFF業績項目.項目名" & xIdx
			xSql = xSql & "       ,ISNULL(M_FFF業績項目2.項目名" & xIdx
			xSql = xSql & "              ,ISNULL(M_FFF業績項目3.項目名" & xIdx  & ",''))) AS 項目名" & xIdx
		Next
		'改ﾍﾟｰｼﾞﾌﾗｸﾞ
		xSql = xSql & ", ISNULL(M_FFF業績項目3.優先順位,0) AS 改ﾍﾟｰｼﾞﾌﾗｸﾞ "
	Else
	'(地区・業態別)
		If agOutKbn = "1" Then
		'(地区別)
			xSql = xSql & ",M_店舗.地区CD AS 業態地区CD"	'地区コード
			xSql = xSql & ",M_地区.地区名称 AS 業態地区名称"'地区名称
		Else
		'(業態別)
			xSql = xSql & ",M_店舗.業態CD AS 業態地区CD"	'業態コード
			xSql = xSql & ",M_業態.業態名称 AS 業態地区名称"'業態名称
		End If
		xSql = xSql & ",B_日別実働時間F.店舗CD AS 店舗CD"
		xSql = xSql & ",M_店舗.店舗名称"
		xSql = xSql & ",'" & agDummyDate & "' AS 売上日"
		xSql = xSql & ",'' AS 曜日"
		xSql = xSql & ",SUM(ISNULL(B_日別実働時間F.人件費,0)) AS 人件費"
		xSql = xSql & ",SUM(ISNULL(B_日別実働時間F.実労働時間,0)) AS 実労働時間"
		xSql = xSql & ",SUM(ISNULL(B_日別実働時間F.人数,0)) AS 人数"
		'項目ﾀｲﾄﾙ
		For xIdx = 1 To 9
			xSql = xSql & ",ISNULL(M_FFF業績項目.項目名" & xIdx
			xSql = xSql & "       ,ISNULL(M_FFF業績項目2.項目名" & xIdx
			xSql = xSql & "              ,ISNULL(M_FFF業績項目3.項目名" & xIdx  & ",''))) AS 項目名" & xIdx
		Next
		'改ﾍﾟｰｼﾞﾌﾗｸﾞ
		xSql = xSql & ",ISNULL(M_FFF業績項目.優先順位"
		xSql = xSql & "       ,ISNULL(M_FFF業績項目2.優先順位"
		xSql = xSql & "              ,ISNULL(M_FFF業績項目3.優先順位,0))) AS 改ﾍﾟｰｼﾞﾌﾗｸﾞ"
	End If
	'既存店区分
	xSql = xSql & ",CASE WHEN ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ開始日付,'" & agDummyDate & "') <= '" & apstrDateF_Z & "'"
	xSql = xSql & "       AND ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ終了日付,'" & agDummyDate2 & "') >= '" & apstrDateT & "'"
	xSql = xSql & "      THEN 1 ELSE 0 END AS 既存店区分 "
	'** FROM **
	xSql = xSql & "  FROM B_日別実働時間F with ( nolock ) "
	xSql = xSql & "  LEFT JOIN M_店舗 "
	xSql = xSql & "    ON B_日別実働時間F.企業CD = M_店舗.企業CD "
	xSql = xSql & "   AND B_日別実働時間F.店舗CD = M_店舗.店舗CD "
	xSql = xSql & "  LEFT JOIN M_店舗詳細 "
	xSql = xSql & "    ON B_日別実働時間F.企業CD = M_店舗詳細.企業CD "
	xSql = xSql & "   AND B_日別実働時間F.店舗CD = M_店舗詳細.店舗CD "
	xSql = xSql & "  LEFT JOIN M_企業 "
	xSql = xSql & "    ON B_日別実働時間F.企業CD = M_企業.企業CD "
	' 店舗が一致
	xSql = xSql & "  LEFT JOIN (SELECT * FROM M_FFF業績項目 with ( nolock ) WHERE M_FFF業績項目.業態CD = 0) M_FFF業績項目 "
	xSql = xSql & "    ON B_日別実働時間F.企業CD = M_FFF業績項目.企業CD "
	xSql = xSql & "   AND B_日別実働時間F.店舗CD = M_FFF業績項目.店舗CD "
	' 業態が一致
	xSql = xSql & "  LEFT JOIN (SELECT * FROM M_FFF業績項目 with ( nolock ) WHERE M_FFF業績項目.店舗CD = 0) M_FFF業績項目2 "
	xSql = xSql & "    ON B_日別実働時間F.企業CD = M_FFF業績項目2.企業CD "
	xSql = xSql & "   AND M_店舗.業態CD = M_FFF業績項目2.業態CD "
	' 企業が一致
	xSql = xSql & "  LEFT JOIN (SELECT * FROM M_FFF業績項目 with ( nolock ) "
	xSql = xSql & "              WHERE M_FFF業績項目.店舗CD = 0 AND M_FFF業績項目.業態CD = 0) M_FFF業績項目3 "
	xSql = xSql & "    ON B_日別実働時間F.企業CD = M_FFF業績項目3.企業CD "
	If agOutKbn = "1" Then
	'(地区別)
		xSql = xSql & "  LEFT JOIN M_地区 "
		xSql = xSql & "    ON M_店舗.企業CD = M_地区.企業CD "
		xSql = xSql & "   AND M_店舗.地区CD = M_地区.地区CD "
	ElseIf agOutKbn = "2" Then
	'(業態別)
		xSql = xSql & "  LEFT JOIN M_業態 "
		xSql = xSql & "    ON M_店舗.企業CD = M_業態.企業CD "
		xSql = xSql & "   AND M_店舗.業態CD = M_業態.業態CD "
	End If
	'** WHERE **
	xSql = xSql & " WHERE "
	xSql = xSql & " B_日別実働時間F.企業CD = " & aplngKigyoCd
	'店舗範囲
	If Trim(apstrTenpoCd) <> "" Then
		xSql = xSql & " AND B_日別実働時間F.店舗CD IN (" & apstrTenpoCd & ")"
	End If
	'対象日付(前年)
	xSql = xSql & " AND B_日別実働時間F.年月日 >= '" & apstrDateF & "'"
	xSql = xSql & " AND B_日別実働時間F.年月日 <= '" & apstrDateT & "'"
	'店舗のみ出力
	xSql = xSql & " AND M_店舗.店舗区分 = 0 "
	xSql = xSql & " GROUP BY "
	xSql = xSql & " B_日別実働時間F.企業CD "
	xSql = xSql & ",B_日別実働時間F.店舗CD "
	xSql = xSql & ",M_企業.企業名称 "
	xSql = xSql & ",M_店舗.店舗名称"
	xSql = xSql & ",CASE WHEN ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ開始日付,'" & agDummyDate & "') <= '" & apstrDateF_Z & "'"
	xSql = xSql & "       AND ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ終了日付,'" & agDummyDate2 & "') >= '" & apstrDateT & "'"
	xSql = xSql & "      THEN 1 ELSE 0 END"
	For xIdx = 1 To 9
		xSql = xSql & ",M_FFF業績項目.項目名" & xIdx
	Next
	For xIdx = 1 To 9
		xSql = xSql & ",M_FFF業績項目2.項目名" & xIdx
	Next
	For xIdx = 1 To 9
		xSql = xSql & ",M_FFF業績項目3.項目名" & xIdx
	Next
	xSql = xSql & ", M_FFF業績項目.優先順位, M_FFF業績項目2.優先順位, M_FFF業績項目3.優先順位 "
	If agOutKbn = "0" Then
	'(店舗別)
		xSql = xSql & ",B_日別実働時間F.年月日 "
	Else
		If agOutKbn = "1" Then
		'(地区別)
			xSql = xSql & ",M_店舗.地区CD "
			xSql = xSql & ",M_地区.地区名称 "
		Else
		'(業態別)
			xSql = xSql & ",M_店舗.業態CD "
			xSql = xSql & ",M_業態.業態名称 "
		End If
	End If
	'** 実行 **
	objRs.Open xSql, objConn
	If err<>0 Then
		Call csOutputLogTxt(err.number, "afInsWork2_Jitudo_T(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "tar590")
		Exit Function
	End If
	If objRs.EOF = False Then
		'対象データ有
		xWork_Exist = 1
	End If
	
	Do Until objRs.EOF
		
		'ワークにUpdate
		xSql = "UPDATE SVA_業績報告2 SET "
		xSql = xSql & " 人件費 = " & objRs("人件費")
		xSql = xSql & ",実労働時間 = " & objRs("実労働時間")
		xSql = xSql & ",人数 = " & objRs("人数")
		xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & "   AND 作成日時 = '" & apstrSysDate & "'"
		xSql = xSql & "   AND 企業CD = " & objRs("企業CD")
		xSql = xSql & "   AND 店舗CD = " & objRs("店舗CD")
		xSql = xSql & "   AND 年月日 = '" & objRs("売上日") & "'"
        xSql = xSql & "   AND サーバー名 = '" & apstrServerName & "'"
		'** 実行 **
		objConn.execute xSql,xCnt
		If err<>0 Then
			Call csOutputLogTxt(err.number, "afInsWork2_Jitudo_T(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "tar590")
			Exit Function
		End If
		If xCnt=0 Then
			'ワークにInsert
			xSql = "INSERT INTO SVA_業績報告2 "
			xSql = xSql & "([SESSIONID], [作成日時], [出力区分], [企業CD], [企業名称L]"
			xSql = xSql & ", [業態地区CD], [業態地区名称]"
			xSql = xSql & ", [店舗CD], [店舗名称]"
			xSql = xSql & ", [既存店区分]"
			xSql = xSql & ", [年月日], [曜日], [月度], [期間]"
			xSql = xSql & ", [売上実績]"
			xSql = xSql & ", [前年実績]"
			xSql = xSql & ", [実労働時間]"
			xSql = xSql & ", [前年実労働時間]"
			xSql = xSql & ", [人数]"
			xSql = xSql & ", [前年人数]"
			xSql = xSql & ", [人件費]"
			xSql = xSql & ", [過不足]"
			xSql = xSql & ", [ｶﾞｽ]"
			xSql = xSql & ", [水道]"
			xSql = xSql & ", [電気_100V]"
			xSql = xSql & ", [電気_200V]"
			xSql = xSql & ", [仕入金]"
			xSql = xSql & ", [原体原価]"
			xSql = xSql & ", [ｽﾀﾝﾊﾞｲ原価]"
			xSql = xSql & ", [商品原価]"
			For xIdx = 1 To 9
				xSql = xSql & ", [項目" & xIdx & "]"
			Next
			For xIdx = 1 To 9
				xSql = xSql & ", [項目ﾀｲﾄﾙ" & xIdx & "]"
			Next
			xSql = xSql & ", [改ﾍﾟｰｼﾞﾌﾗｸﾞ] "
            xSql = xSql & ", [サーバー名]"
			xSql = xSql & ") VALUES ("
			xSql = xSql & "'"  & apstrSessionID & "'"
			xSql = xSql & ",'" & apstrSysDate & "'"
			'出力区分
			If agOutKbn = "0" Then
				xSql = xSql & ",0"
			Else
				xSql = xSql & ",1"
			End If
			xSql = xSql & ","  & objRs("企業CD")
			xSql = xSql & ",'" & objRs("企業名称") & "'"
			xSql = xSql & ","  & objRs("業態地区CD")
			xSql = xSql & ",'" & objRs("業態地区名称") & "'"
			xSql = xSql & ","  & objRs("店舗CD")
			xSql = xSql & ",'" & objRs("店舗名称") & "'"
			'既存店区分
			xSql = xSql & ","  & objRs("既存店区分")
			xSql = xSql & ",'" & objRs("売上日") & "'"
			'曜日
			xSql = xSql & ",'" & objRs("曜日") & "'"
			'月度
			If agOutKbn = "0" Then
				'店舗別
				xSql = xSql & ",'" & agstrNengetu & "'"
			Else
				xSql = xSql & ",''"
			End If
			'範囲
			xSql = xSql & ",'" & apstrDate & "'"
			'売上実績
			xSql = xSql & ",0 "
			'前年実績
			xSql = xSql & ",0"
			'実労働時間
			xSql = xSql & "," & objRs("実労働時間") 
			'前年実労働時間
			xSql = xSql & ",0"
			'人数
			xSql = xSql & "," & objRs("人数") 
			'前年人数
			xSql = xSql & ",0"
			'人件費
			xSql = xSql & "," & objRs("人件費") 
			'過不足
			xSql = xSql & ",0"
			'ｶﾞｽ
			xSql = xSql & ",0"
			'水道
			xSql = xSql & ",0"
			'電気_100V
			xSql = xSql & ",0"
			'電気_200V
			xSql = xSql & ",0"
			'仕入金
			xSql = xSql & ",0"
			'原体原価
			xSql = xSql & ",0"
			'ｽﾀﾝﾊﾞｲ原価
			xSql = xSql & ",0"
			'商品原価
			xSql = xSql & ",0"
			For xIdx = 1 To 9
				xSql = xSql & ",0"
			Next
			For xIdx = 1 To 9
				xSql = xSql & ",'" & objRs("項目名" & xIdx) & "'"
			Next
			' 改ﾍﾟｰｼﾞﾌﾗｸﾞ
			xSql = xSql & ", '" & objRs("改ﾍﾟｰｼﾞﾌﾗｸﾞ") & "'"
            xSql = xSql & ",'" & apstrServerName & "'"    'サーバー名
			xSql = xSql & ")"
			'** 実行 **
			objConn.execute xSql,xCnt
			'エラー
			If err<>0 Then
				Call csOutputLogTxt(err.number, "afInsWork2_Jitudo_T(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "tar590")
				Call asErrorHTML(99)
				Exit Function
			End If
		End If
		
		objRs.MoveNext
	Loop
	
	objRs.Close
	
	afInsWork2_Jitudo_T = True

End Function
%>

<%
Function afInsWork2_Jitudo_Z
'************************************************************************
'*  関数名　　: afInsWork2_Jitudo_Z
'*  版数　　　: 001
'*  機能概要　: ワーク作成(前年日別実働時間データ)
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2005/04/17 Ver 001 版数を001とする  by nishimura
'*            : 2005/11/08 Rev 5.11.9 業績報告書改善対応 by 安倍
'*            : 2008/01/22 Rev 8.1.22 新環境バグ対応＊INSERTの[人件費]部分を修正 by M.Iiduka
'************************************************************************
Dim xSql
Dim xCnt
Dim xIdx

On Error Resume Next

	afInsWork2_Jitudo_Z = False
	
	'--------------------------------------------------------------------
	'日別実働時間データを抽出
	'--------------------------------------------------------------------
	'①B_日別実働時間F抽出から対象日付データを抽出しワークに挿入
	'--------------------------------------------------------------------
	xSql = xSql & "SELECT "
	xSql = xSql & " B_日別実働時間F.企業CD"
	xSql = xSql & ",M_企業.企業名称"
	If agOutKbn = "0" Then
	'(店舗別)
		xSql = xSql & ",0 AS 業態地区CD"
		xSql = xSql & ",'' AS 業態地区名称"
		xSql = xSql & ",B_日別実働時間F.店舗CD AS 店舗CD"
		xSql = xSql & ",M_店舗.店舗名称"
		'前年同曜日の日付を今年度の日付に変換
		xSql = xSql & ",CONVERT(VARCHAR,YEAR(DATEADD(d," & agAddZennen & ",B_日別実働時間F.年月日))) + '/' "
		xSql = xSql & " + SUBSTRING(CONVERT(VARCHAR,100 + MONTH(DATEADD(d," & agAddZennen & ",B_日別実働時間F.年月日))),2,2) + '/' "
		xSql = xSql & " + SUBSTRING(CONVERT(VARCHAR,100 + DAY(DATEADD(d," & agAddZennen & ",B_日別実働時間F.年月日))),2,2)"
		xSql = xSql & " AS 売上日"
		'曜日
		xSql = xSql & ",LEFT(DATENAME(WEEKDAY,"
		xSql = xSql & "CONVERT(VARCHAR,YEAR(DATEADD(d," & agAddZennen & ",B_日別実働時間F.年月日))) + '/' "
		xSql = xSql & " + SUBSTRING(CONVERT(VARCHAR,100 + MONTH(DATEADD(d," & agAddZennen & ",B_日別実働時間F.年月日))),2,2) + '/' "
		xSql = xSql & " + SUBSTRING(CONVERT(VARCHAR,100 + DAY(DATEADD(d," & agAddZennen & ",B_日別実働時間F.年月日))),2,2)"
		xSql = xSql & "),1) AS 曜日"
		xSql = xSql & ",SUM(ISNULL(B_日別実働時間F.実労働時間,0)) AS 実労働時間"
		xSql = xSql & ",SUM(ISNULL(B_日別実働時間F.人数,0)) AS 人数"
		'項目ﾀｲﾄﾙ
		For xIdx = 1 To 9
			'企業設定を表示
			xSql = xSql & ",ISNULL(M_FFF業績項目.項目名" & xIdx
			xSql = xSql & "       ,ISNULL(M_FFF業績項目2.項目名" & xIdx
			xSql = xSql & "              ,ISNULL(M_FFF業績項目3.項目名" & xIdx  & ",''))) AS 項目名" & xIdx
		Next
		' 改ﾍﾟｰｼﾞﾌﾗｸﾞ
		xSql = xSql & ",ISNULL(M_FFF業績項目3.優先順位,0) AS 改ﾍﾟｰｼﾞﾌﾗｸﾞ"
	Else
	'(地区・業態別)
		If agOutKbn = "1" Then
		'(地区別)
			xSql = xSql & ",M_店舗.地区CD AS 業態地区CD"	'地区コード
			xSql = xSql & ",M_地区.地区名称 AS 業態地区名称"'地区名称
		Else
		'(業態別)
			xSql = xSql & ",M_店舗.業態CD AS 業態地区CD"	'業態コード
			xSql = xSql & ",M_業態.業態名称 AS 業態地区名称"'業態名称
		End If
		xSql = xSql & ",B_日別実働時間F.店舗CD AS 店舗CD"
		xSql = xSql & ",M_店舗.店舗名称"
		xSql = xSql & ",'" & agDummyDate & "' AS 売上日"
		xSql = xSql & ",'' AS 曜日"
		xSql = xSql & ",SUM(ISNULL(B_日別実働時間F.実労働時間,0)) AS 実労働時間"
		xSql = xSql & ",SUM(ISNULL(B_日別実働時間F.人数,0)) AS 人数"
		'項目ﾀｲﾄﾙ
		For xIdx = 1 To 9
			xSql = xSql & ",ISNULL(M_FFF業績項目.項目名" & xIdx
			xSql = xSql & "       ,ISNULL(M_FFF業績項目2.項目名" & xIdx
			xSql = xSql & "              ,ISNULL(M_FFF業績項目3.項目名" & xIdx  & ",''))) AS 項目名" & xIdx
		Next
		'改ﾍﾟｰｼﾞﾌﾗｸﾞ
		xSql = xSql & ",ISNULL(M_FFF業績項目.優先順位"
		xSql = xSql & "       ,ISNULL(M_FFF業績項目2.優先順位"
		xSql = xSql & "              ,ISNULL(M_FFF業績項目3.優先順位,0))) AS 改ﾍﾟｰｼﾞﾌﾗｸﾞ "
	End If
	'既存店区分
	xSql = xSql & ",CASE WHEN ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ開始日付,'" & agDummyDate & "') <= '" & apstrDateF_Z & "'"
	xSql = xSql & "       AND ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ終了日付,'" & agDummyDate2 & "') >= '" & apstrDateT & "'"
	xSql = xSql & "      THEN 1 ELSE 0 END AS 既存店区分 "
	xSql = xSql & "  FROM B_日別実働時間F with ( nolock ) "
	xSql = xSql & "  LEFT JOIN M_店舗 "
	xSql = xSql & "    ON B_日別実働時間F.企業CD = M_店舗.企業CD "
	xSql = xSql & "   AND B_日別実働時間F.店舗CD = M_店舗.店舗CD "
	xSql = xSql & "  LEFT JOIN M_店舗詳細 "
	xSql = xSql & "    ON B_日別実働時間F.企業CD = M_店舗詳細.企業CD "
	xSql = xSql & "   AND B_日別実働時間F.店舗CD = M_店舗詳細.店舗CD "
	xSql = xSql & "  LEFT JOIN M_企業 "
	xSql = xSql & "    ON B_日別実働時間F.企業CD = M_企業.企業CD "
	' 店舗が一致
	xSql = xSql & "  LEFT JOIN (SELECT * FROM M_FFF業績項目 with ( nolock ) WHERE M_FFF業績項目.業態CD = 0) M_FFF業績項目 "
	xSql = xSql & "    ON B_日別実働時間F.企業CD = M_FFF業績項目.企業CD "
	xSql = xSql & "   AND B_日別実働時間F.店舗CD = M_FFF業績項目.店舗CD "
	' 業態が一致
	xSql = xSql & "  LEFT JOIN (SELECT * FROM M_FFF業績項目 with ( nolock ) WHERE M_FFF業績項目.店舗CD = 0) M_FFF業績項目2 "
	xSql = xSql & "    ON B_日別実働時間F.企業CD = M_FFF業績項目2.企業CD "
	xSql = xSql & "   AND M_店舗.業態CD = M_FFF業績項目2.業態CD "
	' 企業が一致
	xSql = xSql & "  LEFT JOIN (SELECT * FROM M_FFF業績項目 with ( nolock ) "
	xSql = xSql & "              WHERE M_FFF業績項目.店舗CD = 0 AND M_FFF業績項目.業態CD = 0) M_FFF業績項目3 "
	xSql = xSql & "    ON B_日別実働時間F.企業CD = M_FFF業績項目3.企業CD "
	If agOutKbn = "1" Then
	'(地区別)
		xSql = xSql & "  LEFT JOIN M_地区 "
		xSql = xSql & "    ON M_店舗.企業CD = M_地区.企業CD "
		xSql = xSql & "   AND M_店舗.地区CD = M_地区.地区CD "
	ElseIf agOutKbn = "2" Then
	'(業態別)
		xSql = xSql & "  LEFT JOIN M_業態 "
		xSql = xSql & "    ON M_店舗.企業CD = M_業態.企業CD "
		xSql = xSql & "   AND M_店舗.業態CD = M_業態.業態CD "
	End If
	'** WHERE **
	xSql = xSql & " WHERE "
	xSql = xSql & " B_日別実働時間F.企業CD = " & aplngKigyoCd
	'店舗範囲
	If Trim(apstrTenpoCd) <> "" Then
		xSql = xSql & " AND B_日別実働時間F.店舗CD IN (" & apstrTenpoCd & ")"
	End If
	'対象日付(前年)
	xSql = xSql & " AND B_日別実働時間F.年月日 >= '" & apstrDateF_Z & "'"
	xSql = xSql & " AND B_日別実働時間F.年月日 <= '" & apstrDateT_Z & "'"
	'店舗のみ出力
	xSql = xSql & " AND M_店舗.店舗区分 = 0 "
	If agOutKbn <> "0" Then
	'(地区別、業態別)
		xSql = xSql & " GROUP BY "
		xSql = xSql & " B_日別実働時間F.企業CD"
		xSql = xSql & ",B_日別実働時間F.店舗CD"
		xSql = xSql & ",M_企業.企業名称"
		xSql = xSql & ",M_店舗.店舗名称"
		xSql = xSql & ",CASE WHEN ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ開始日付,'" & agDummyDate & "') <= '" & apstrDateF_Z & "'"
		xSql = xSql & "       AND ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ終了日付,'" & agDummyDate2 & "') >= '" & apstrDateT & "'"
		xSql = xSql & "      THEN 1 ELSE 0 END"
		For xIdx = 1 To 9
			xSql = xSql & ",M_FFF業績項目.項目名" & xIdx
		Next
		For xIdx = 1 To 9
			xSql = xSql & ",M_FFF業績項目2.項目名" & xIdx
		Next
		For xIdx = 1 To 9
			xSql = xSql & ",M_FFF業績項目3.項目名" & xIdx
		Next
		xSql = xSql & ", M_FFF業績項目.優先順位"
		xSql = xSql & ", M_FFF業績項目2.優先順位"
		xSql = xSql & ", M_FFF業績項目3.優先順位 "
		'(地区別)
		If agOutKbn = "1" Then
			xSql = xSql & ",M_店舗.地区CD"
			xSql = xSql & ",M_地区.地区名称"
		'(業態別)
		Else
			xSql = xSql & ",M_店舗.業態CD"
			xSql = xSql & ",M_業態.業態名称"
		End If
	Else
	'(店舗別)
		xSql = xSql & " GROUP BY "
		xSql = xSql & " B_日別実働時間F.企業CD"
		xSql = xSql & ",M_企業.企業名称"
		xSql = xSql & ",B_日別実働時間F.店舗CD"
		xSql = xSql & ",M_店舗.店舗名称"
		xSql = xSql & ",CONVERT(VARCHAR,YEAR(DATEADD(d," & agAddZennen & ",B_日別実働時間F.年月日))) + '/' "
		xSql = xSql & " + SUBSTRING(CONVERT(VARCHAR,100 + MONTH(DATEADD(d," & agAddZennen & ",B_日別実働時間F.年月日))),2,2) + '/' "
		xSql = xSql & " + SUBSTRING(CONVERT(VARCHAR,100 + DAY(DATEADD(d," & agAddZennen & ",B_日別実働時間F.年月日))),2,2)"
		xSql = xSql & ",LEFT(DATENAME(WEEKDAY,"
		xSql = xSql & "CONVERT(VARCHAR,YEAR(DATEADD(d," & agAddZennen & ",B_日別実働時間F.年月日))) + '/' "
		xSql = xSql & " + SUBSTRING(CONVERT(VARCHAR,100 + MONTH(DATEADD(d," & agAddZennen & ",B_日別実働時間F.年月日))),2,2) + '/' "
		xSql = xSql & " + SUBSTRING(CONVERT(VARCHAR,100 + DAY(DATEADD(d," & agAddZennen & ",B_日別実働時間F.年月日))),2,2)"
		xSql = xSql & "),1)"
		'項目ﾀｲﾄﾙ
		For xIdx = 1 To 9
			'企業設定を表示
			xSql = xSql & ",ISNULL(M_FFF業績項目.項目名" & xIdx
			xSql = xSql & "       ,ISNULL(M_FFF業績項目2.項目名" & xIdx
			xSql = xSql & "              ,ISNULL(M_FFF業績項目3.項目名" & xIdx  & ",''))) "
		Next
		' 改ﾍﾟｰｼﾞﾌﾗｸﾞ
		xSql = xSql & ",ISNULL(M_FFF業績項目3.優先順位,0) "
		xSql = xSql & ",CASE WHEN ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ開始日付,'" & agDummyDate & "') <= '" & apstrDateF_Z & "'"
		xSql = xSql & "       AND ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ終了日付,'" & agDummyDate2 & "') >= '" & apstrDateT & "'"
		xSql = xSql & "      THEN 1 ELSE 0 END "
	End If
	'** 実行 **
	objRs.Open xSql, objConn
	If err<>0 Then
		Call csOutputLogTxt(err.number, "afInsWork2_Jitudo_Z(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "tar590")
		Exit Function
	End If
	If objRs.EOF = False Then
		'対象データ有
		xWork_Exist = 1
	End If
	
	Do Until objRs.EOF
		
		'ワークにUpdate
		xSql = "UPDATE SVA_業績報告2 SET "
		xSql = xSql & " 前年実労働時間 = " & objRs("実労働時間")
		xSql = xSql & ",前年人数 = " & objRs("人数")
		xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & "   AND 作成日時 = '" & apstrSysDate & "'"
		xSql = xSql & "   AND 企業CD = " & objRs("企業CD")
		xSql = xSql & "   AND 店舗CD = " & objRs("店舗CD")
		xSql = xSql & "   AND 年月日 = '" & objRs("売上日") & "'"
        xSql = xSql & "   AND サーバー名 = '" & apstrServerName & "'"
		'** 実行 **
		objConn.execute xSql,xCnt
		If err<>0 Then
			Call csOutputLogTxt(err.number, "afInsWork2_Jitudo_Z(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "tar590")
			Exit Function
		End If
		If xCnt=0 Then
			'ワークにInsert
			xSql = "INSERT INTO SVA_業績報告2 "
			xSql = xSql & "([SESSIONID], [作成日時], [出力区分], [企業CD], [企業名称L]"
			xSql = xSql & ", [業態地区CD], [業態地区名称]"
			xSql = xSql & ", [店舗CD], [店舗名称]"
			xSql = xSql & ", [既存店区分]"
			xSql = xSql & ", [年月日], [曜日], [月度], [期間]"
			xSql = xSql & ", [売上実績]"
			xSql = xSql & ", [前年実績]"
			xSql = xSql & ", [実労働時間]"
			xSql = xSql & ", [前年実労働時間]"
			xSql = xSql & ", [人数]"
			xSql = xSql & ", [前年人数]"
			xSql = xSql & ", [人件費]"
			xSql = xSql & ", [過不足]"
			xSql = xSql & ", [ｶﾞｽ]"
			xSql = xSql & ", [水道]"
			xSql = xSql & ", [電気_100V]"
			xSql = xSql & ", [電気_200V]"
			xSql = xSql & ", [仕入金]"
			xSql = xSql & ", [原体原価]"
			xSql = xSql & ", [ｽﾀﾝﾊﾞｲ原価]"
			xSql = xSql & ", [商品原価]"
			For xIdx = 1 To 9
				xSql = xSql & ", [項目" & xIdx & "]"
			Next
			For xIdx = 1 To 9
				xSql = xSql & ", [項目ﾀｲﾄﾙ" & xIdx & "]"
			Next
			xSql = xSql & ", [改ﾍﾟｰｼﾞﾌﾗｸﾞ] "
            xSql = xSql & ", [サーバー名]"
			xSql = xSql & ") VALUES ("
			xSql = xSql & "'"  & apstrSessionID & "'"
			xSql = xSql & ",'" & apstrSysDate & "'"
			'出力区分
			If agOutKbn = "0" Then
				xSql = xSql & ",0" 
			Else
				xSql = xSql & ",1"
			End If
			xSql = xSql & ","  & objRs("企業CD")
			xSql = xSql & ",'" & objRs("企業名称") & "'"
			xSql = xSql & ","  & objRs("業態地区CD")
			xSql = xSql & ",'" & objRs("業態地区名称") & "'"
			xSql = xSql & ","  & objRs("店舗CD")
			xSql = xSql & ",'" & objRs("店舗名称") & "'"
			'既存店区分
			xSql = xSql & ","  & objRs("既存店区分")
			xSql = xSql & ",'" & objRs("売上日") & "'"
			'曜日
			xSql = xSql & ",'" & objRs("曜日") & "'"
			'月度
			If agOutKbn = "0" Then
				'店舗別
				xSql = xSql & ",'" & agstrNengetu & "'"
			Else
				xSql = xSql & ",''"
			End If
			'範囲
			xSql = xSql & ",'" & apstrDate & "'"
			'売上実績
			xSql = xSql & ",0 "
			'前年実績
			xSql = xSql & ",0"
			'実労働時間
			xSql = xSql & ",0"
			'前年実労働時間
			xSql = xSql & "," & objRs("実労働時間") 
			'人数
			xSql = xSql & ",0"
			'前年人数
			xSql = xSql & "," & objRs("人数") 
			'人件費
			xSql = xSql & ",0"
			'過不足
			xSql = xSql & ",0"
			'ｶﾞｽ
			xSql = xSql & ",0"
			'水道
			xSql = xSql & ",0"
			'電気_100V
			xSql = xSql & ",0"
			'電気_200V
			xSql = xSql & ",0"
			'仕入金
			xSql = xSql & ",0"
			'原体原価
			xSql = xSql & ",0"
			'ｽﾀﾝﾊﾞｲ原価
			xSql = xSql & ",0"
			'商品原価
			xSql = xSql & ",0"
			For xIdx = 1 To 9
				xSql = xSql & ",0"
			Next
			For xIdx = 1 To 9
				xSql = xSql & ",'" & objRs("項目名" & xIdx) & "'"
			Next
			' 改ﾍﾟｰｼﾞﾌﾗｸﾞ
			xSql = xSql & ", '" & objRs("改ﾍﾟｰｼﾞﾌﾗｸﾞ") & "'"
            xSql = xSql & ",'" & apstrServerName & "'"    'サーバー名
			xSql = xSql & ")"
			'** 実行 **
			objConn.execute xSql,xCnt
			'エラー
			If err<>0 Then
				Call csOutputLogTxt(err.number, "afInsWork2_Jitudo_Z(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "tar590")
				Call asErrorHTML(99)
				Exit Function
			End If
		End If
		
		objRs.MoveNext
	Loop
	
	objRs.Close
	
	afInsWork2_Jitudo_Z = True

End Function
%>

<%
Function afInsWork2_Karagyo
'************************************************************************
'*  関数名　　: afInsWork2_Karagyo
'*  版数　　　: 001
'*  機能概要　: ワーク作成(月度の空行)
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2005/04/17 Ver 001 版数を001とする  by nishimura
'************************************************************************
	Dim xSql
	Dim xCnt		
	Dim xIdx

on error resume next

	afInsWork2_Karagyo = SQL_NG
	
	'ワーク抽出
	xSql = "SELECT * FROM SVA_業績報告2 with ( nolock ) "
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & " AND 作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & " AND 企業CD = " & aplngKigyoCd
	xSql = xSql & " ORDER BY 店舗CD,年月日"
	
    objRs.Open xSql, objConn
    
    'データ存在チェック
    if objRs.EOF = true then
		objRs.Close
		afInsWork2_Karagyo = SQL_DATA_NONE
		exit function
    end if
    
    '変数に格納
    xWork_KaisyaNm = objRs("企業名称")
    xWork_TenpCd = objRs("店舗CD")
    xWork_TenpNm = objRs("店舗名称")
    for xIdx = 1 to 9
		xWork_Titlenm(xIdx) = objRs("項目ﾀｲﾄﾙ" & xIdx)
	next 
    xWork_Date = apstrDateF
	
    do until objRs.EOF
        
        '店舗or社員ブレイク
        if cstr(xWork_TenpCd) <> cstr(objRs("店舗CD")) then
        
			do until format(xWork_Date,"yyyymmdd") > format(apstrDateT_Disp,"yyyymmdd")
				
				'空行作成
				if afInsWork2_Karagyo2 = false then
					exit function
				end if
				'1日加算
				xWork_Date = DateAdd("d",1,xWork_Date)
								
			loop
			
			'変数に格納
			xWork_KaisyaNm = objRs("企業名称")
			xWork_TenpCd = objRs("店舗CD")
			xWork_TenpNm = objRs("店舗名称")
			for xIdx = 1 to 9
				xWork_Titlenm(xIdx) = objRs("項目ﾀｲﾄﾙ" & xIdx)
			next 
			xWork_Date = apstrDateF
			
		end if
			
		'日付ブレイク
		do until format(xWork_Date,"yyyymmdd") = format(objRs("年月日"),"yyyymmdd")
			
			'空行作成
			if afInsWork2_Karagyo2 = false then
				exit function
			end if			
			'1日加算
			xWork_Date = DateAdd("d",1,xWork_Date)

		loop
			
		'1日加算
		xWork_Date = DateAdd("d",1,xWork_Date)
        
        objRs.MoveNext
            
    loop
   
    '終了処理
	do until format(xWork_Date,"yyyymmdd") > format(apstrDateT_Disp,"yyyymmdd")
				
		'空行作成
		if afInsWork2_Karagyo2 = false then
			exit function
		end if
		'1日加算
		xWork_Date = DateAdd("d",1,xWork_Date)
								
	loop

	objRs.Close         
		
	afInsWork2_Karagyo = SQL_SUCCESS

end Function

function afInsWork2_Karagyo2()
'************************************************************************
'*  関数名　　: afInsWork2_Karagyo2
'*  版数　　　: 001
'*  機能概要　: ワーク作成（空行）　
'*  引数　　　: 無し
'*  戻り値　　: True:成功,False:失敗
'*  備考　　　:
'*  更新履歴　: 2005/03/25 Ver 001 版数を001とする  by nishimura
'*          　: Rev 19.10.7 No.19_025 業績報告書の値が桁数オーバーした際に＊になる件の改修(s-920)  by 川浪
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xIdx
on error resume next

	afInsWork2_Karagyo2 = false
	
	'--------------------------------------------------------------------
	'ワークに空行を挿入
	'--------------------------------------------------------------------
	xSql = "INSERT INTO SVA_業績報告2 "
	xSql = xSql & "([SESSIONID], [作成日時], [出力区分], [企業CD], [企業名称L]"
	xSql = xSql & ", [業態地区CD], [業態地区名称]"
	xSql = xSql & ", [店舗CD], [店舗名称]"
	xSql = xSql & ", [既存店区分]"
	xSql = xSql & ", [年月日], [曜日], [月度], [期間]"
	xSql = xSql & ", [売上実績]"		 
	xSql = xSql & ", [前年実績]"
	xSql = xSql & ", [実労働時間]"		 
	xSql = xSql & ", [前年実労働時間]"
	xSql = xSql & ", [人数]"		 
	xSql = xSql & ", [前年人数]"		  	 
	xSql = xSql & ", [人件費]"		
	xSql = xSql & ", [過不足]"		
	xSql = xSql & ", [ｶﾞｽ]"		
	xSql = xSql & ", [水道]"	
	xSql = xSql & ", [電気_100V]"	
	xSql = xSql & ", [電気_200V]"	
	xSql = xSql & ", [仕入金]"	
	xSql = xSql & ", [原体原価]"	
	xSql = xSql & ", [ｽﾀﾝﾊﾞｲ原価]"	
	xSql = xSql & ", [商品原価]"	
	for xIdx = 1 to 9
		xSql = xSql & ", [項目" & xIdx & "]"
	next 	
	for xIdx = 1 to 9
		xSql = xSql & ", [項目ﾀｲﾄﾙ" & xIdx & "]"
	next 
'' add-sta 2005/11/08 Rev 5.11.9 by Abe
	xSql = xSql & ", [改ﾍﾟｰｼﾞﾌﾗｸﾞ] "
'' add-end 2005/11/08 Rev 5.11.9 by Abe
    xSql = xSql & ", [サーバー名]"
	xSql = xSql & ") VALUES ("
				
	xSql = xSql & "'" & apstrSessionID & "'"
	xSql = xSql & ",'" & apstrSysDate & "'"
	'出力区分
	if agOutKbn = "0" then
		xSql = xSql & ",0 "
	else
		xSql = xSql & ",1 "
	end if
	xSql = xSql & "," & aplngKigyoCd & ",'" & xWork_KaisyaNm & "'"
	xSql = xSql & ",0 "				'業態CD
	xSql = xSql & ",NULL "			'業態名称
	xSql = xSql & "," & xWork_TenpCd & ",'" & xWork_TenpNm & "'"
	'既存店区分(仮に0をｾｯﾄ)
	xSql = xSql & ",0"
	xSql = xSql & ",'" & xWork_Date & "'"
	'曜日
	xSql = xSql  & ", LEFT(DATENAME(WEEKDAY,'" & xWork_Date & "'),1)"
	'月度
	if agOutKbn = "0" then			'店舗別
		xSql = xSql & ",'" & agstrNengetu & "'"
	else
		xSql = xSql & ",''"
	end if
	
	'範囲
	'xSql = xSql & ",'" & apstrDateF & apstrDateT_Disp & "'"
	xSql = xSql & ",'" & apstrDate & "'"

	'売上実績
	xSql = xSql & ",0 "
	'前年実績
	xSql = xSql & ",0"
	'実労働時間
	xSql = xSql & ",0"
	'前年実労働時間
	xSql = xSql & ",0" 
	'人数
	xSql = xSql & ",0"
	'前年人数
	xSql = xSql & ",0"
	'人件費
	xSql = xSql & ",0"
	'過不足
	xSql = xSql & ",0"
	'ｶﾞｽ
	xSql = xSql & ",0"
	'水道
	xSql = xSql & ",0"
	'電気_100V
	xSql = xSql & ",0"
	'電気_200V
	xSql = xSql & ",0"
	'仕入金
	xSql = xSql & ",0"
	'原体原価
	xSql = xSql & ",0"
	'ｽﾀﾝﾊﾞｲ原価
	xSql = xSql & ",0"
	'商品原価
	xSql = xSql & ",0"
	for xIdx = 1 to 9
		xSql = xSql & ",0"
	next 	
	for xIdx = 1 to 9
		xSql = xSql & ",'" & xWork_Titlenm(xIdx) & "'"
	next 			
'' add-sta 2005/11/08 Rev 5.11.9 by Abe
	' 改ﾍﾟｰｼﾞﾌﾗｸﾞ
	xSql = xSql & ", 0"
'' add-end 2005/11/08 Rev 5.11.9 by Abe
    xSql = xSql & ",'" & apstrServerName & "'"    'サーバー名
				
	xSql = xSql & ")"
    
	objConn.execute xSql,xCnt
	
	'エラー
	if err<>0 then
		call csOutputLogTxt(err.number, "afInsWork2_Karagyo2(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "tar590")
		exit Function
	end if	

	afInsWork2_Karagyo2 = true
	
end function

Function afInsWork2_Siire
'************************************************************************
'*  関数名　　: afInsWork2_Siire
'*  版数　　　: 001
'*  機能概要　: ワーク作成(仕入実績データ)
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2005/04/17 Ver 001 版数を001とする  by nishimura
'*            : 2005/11/08 Rev 5.11.9 業績報告書改善対応 by 安倍
'*            : 2006/08/28 Rev 6.8.28 SQL若干改善 by 山村
'*			  : Rev 14.12.24 売上金額、税区分を追加 by 内田
'*            : Rev 17.8.16 【保守対応】返品伝票をマイナスで計算するよう修正  by 西野
'*          　: Rev 19.10.7 No.19_025 業績報告書の値が桁数オーバーした際に＊になる件の改修(s-920)  by 川浪
'************************************************************************
Dim xSql
Dim xCnt
Dim xIdx

On Error Resume Next

	afInsWork2_Siire = False
	
	'--------------------------------------------------------------------
	'仕入実績データを抽出
	'--------------------------------------------------------------------
	'①S_仕入伝票HFから対象日付データを抽出しワークに挿入
	'--------------------------------------------------------------------
	xSql = xSql & "SELECT "
	xSql = xSql & " S_仕入伝票HF.企業CD"
	xSql = xSql & ",M_企業.企業名称"
	If agOutKbn = "0" Then
	'(店舗別)
		xSql = xSql & ",0 AS 業態地区CD"
		xSql = xSql & ",'' AS 業態地区名称"	
		xSql = xSql & ",S_仕入伝票HF.店舗CD AS 店舗CD"
		xSql = xSql & ",M_店舗.店舗名称"
		xSql = xSql & ",S_仕入伝票HF.精算仕入日 AS 売上日"
		'曜日
		xSql = xSql & ",LEFT(DATENAME(WEEKDAY,S_仕入伝票HF.精算仕入日),1) AS 曜日"
		If CInt(apZeikbn) = 0 Then
            '税込
		    xSql = xSql & ",SUM(CASE WHEN 伝票区分 = 1 THEN -1 ELSE 1 END * (ISNULL(S_仕入伝票HF.店舗伝票合計金額 + S_仕入伝票HF.店舗伝票外税消費税金額,0))) AS 仕入金額"
		Else
            '税抜
		    xSql = xSql & ",SUM(CASE WHEN 伝票区分 = 1 THEN -1 ELSE 1 END * (ISNULL(S_仕入伝票HF.店舗伝票合計金額,0))) AS 仕入金額"
		End If
		'項目ﾀｲﾄﾙ
		For xIdx = 1 To 9
			'企業設定を表示
			xSql = xSql & ",ISNULL(M_FFF業績項目.項目名" & xIdx
			xSql = xSql & "       ,ISNULL(M_FFF業績項目2.項目名" & xIdx
			xSql = xSql & "              ,ISNULL(M_FFF業績項目3.項目名" & xIdx  & ",''))) AS 項目名" & xIdx
		Next
		'改ﾍﾟｰｼﾞﾌﾗｸﾞ
		xSql = xSql & ",ISNULL(M_FFF業績項目3.優先順位,0) AS 改ﾍﾟｰｼﾞﾌﾗｸﾞ "
	Else
	'(地区・業態別)
		If agOutKbn = "1" Then
		'(地区別)
			xSql = xSql & ",M_店舗.地区CD AS 業態地区CD"	'地区コード
			xSql = xSql & ",M_地区.地区名称 AS 業態地区名称"'地区名称
		Else
		'(業態別)
			xSql = xSql & ",M_店舗.業態CD AS 業態地区CD"	'業態コード
			xSql = xSql & ",M_業態.業態名称 AS 業態地区名称"'業態名称
		End If
		xSql = xSql & ",S_仕入伝票HF.店舗CD AS 店舗CD"
		xSql = xSql & ",M_店舗.店舗名称"
		xSql = xSql & ",'" & agDummyDate & "' AS 売上日"
		xSql = xSql & ",'' AS 曜日"
		If CInt(apZeikbn) = 0 Then
            '税込
		    xSql = xSql & ",SUM(CASE WHEN 伝票区分 = 1 THEN -1 ELSE 1 END * (ISNULL(S_仕入伝票HF.店舗伝票合計金額 + S_仕入伝票HF.店舗伝票外税消費税金額,0))) AS 仕入金額"
		Else
            '税抜
		    xSql = xSql & ",SUM(CASE WHEN 伝票区分 = 1 THEN -1 ELSE 1 END * (ISNULL(S_仕入伝票HF.店舗伝票合計金額,0))) AS 仕入金額"
		End If
		'項目ﾀｲﾄﾙ
		For xIdx = 1 To 9
			xSql = xSql & ",ISNULL(M_FFF業績項目.項目名" & xIdx
			xSql = xSql & "       ,ISNULL(M_FFF業績項目2.項目名" & xIdx
			xSql = xSql & "              ,ISNULL(M_FFF業績項目3.項目名" & xIdx  & ",''))) AS 項目名" & xIdx
		Next
		' 改ﾍﾟｰｼﾞﾌﾗｸﾞ
		xSql = xSql & ",ISNULL(M_FFF業績項目.優先順位"
		xSql = xSql & "       ,ISNULL(M_FFF業績項目2.優先順位"
		xSql = xSql & "              ,ISNULL(M_FFF業績項目3.優先順位,0))) AS 改ﾍﾟｰｼﾞﾌﾗｸﾞ "
	End If
	'既存店区分
	xSql = xSql & ",CASE WHEN ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ開始日付,'" & agDummyDate & "') <= '" & apstrDateF_Z & "'"
	xSql = xSql & "       AND ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ終了日付,'" & agDummyDate2 & "') >= '" & apstrDateT & "'"
	xSql = xSql & "      THEN 1 ELSE 0 END AS 既存店区分 "
	'** FROM **
	xSql = xSql & "  FROM M_店舗 with ( nolock )"
	xSql = xSql & "  LEFT JOIN (SELECT * FROM S_仕入伝票HF with ( nolock ) "
	xSql = xSql & "             WHERE S_仕入伝票HF.企業CD = " & aplngKigyoCd
	'店舗範囲
	If trim(apstrTenpoCd) <> "" Then
		xSql = xSql & "           AND S_仕入伝票HF.店舗CD IN (" & apstrTenpoCd & ")"
	End If
	'対象日付
	xSql = xSql & "               AND S_仕入伝票HF.精算仕入日 >= '" & apstrDateF & "'"
	xSql = xSql & "               AND S_仕入伝票HF.精算仕入日 <= '" & apstrDateT & "') S_仕入伝票HF "
	xSql = xSql & "    ON M_店舗.企業CD = S_仕入伝票HF.企業CD "
	xSql = xSql & "   AND M_店舗.店舗CD = S_仕入伝票HF.店舗CD "
	xSql = xSql & "  LEFT JOIN M_店舗詳細 "
	xSql = xSql & "    ON S_仕入伝票HF.企業CD = M_店舗詳細.企業CD "
	xSql = xSql & "   AND S_仕入伝票HF.店舗CD = M_店舗詳細.店舗CD "
	xSql = xSql & "  LEFT JOIN M_企業 "
	xSql = xSql & "    ON S_仕入伝票HF.企業CD = M_企業.企業CD "
	' 店舗が一致
	xSql = xSql & "  LEFT JOIN (SELECT * FROM M_FFF業績項目 with ( nolock ) WHERE M_FFF業績項目.業態CD = 0) M_FFF業績項目 "
	xSql = xSql & "    ON S_仕入伝票HF.企業CD = M_FFF業績項目.企業CD "
	xSql = xSql & "   AND S_仕入伝票HF.店舗CD = M_FFF業績項目.店舗CD "
	' 業態が一致
	xSql = xSql & "  LEFT JOIN (SELECT * FROM M_FFF業績項目 with ( nolock ) WHERE M_FFF業績項目.店舗CD = 0) M_FFF業績項目2 "
	xSql = xSql & "    ON S_仕入伝票HF.企業CD = M_FFF業績項目2.企業CD "
	xSql = xSql & "   AND M_店舗.業態CD = M_FFF業績項目2.業態CD "
	' 企業が一致
	xSql = xSql & "  LEFT JOIN (SELECT * FROM M_FFF業績項目 with ( nolock ) "
	xSql = xSql & "              WHERE M_FFF業績項目.店舗CD = 0 AND M_FFF業績項目.業態CD = 0) M_FFF業績項目3 "
	xSql = xSql & "    ON S_仕入伝票HF.企業CD = M_FFF業績項目3.企業CD "
	If agOutKbn = "1" Then
	'(地区別)
		xSql = xSql & "  LEFT JOIN M_地区 "
		xSql = xSql & "    ON M_店舗.企業CD = M_地区.企業CD "
		xSql = xSql & "   AND M_店舗.地区CD = M_地区.地区CD "
	ElseIf agOutKbn = "2" Then
	'(業態別)
		xSql = xSql & "  LEFT JOIN M_業態 "
		xSql = xSql & "    ON M_店舗.企業CD = M_業態.企業CD "
		xSql = xSql & "   AND M_店舗.業態CD = M_業態.業態CD "
	End If
	'** WHERE **
	xSql = xSql & " WHERE "
	xSql = xSql & " S_仕入伝票HF.企業CD = " & aplngKigyoCd
	'店舗範囲
	If trim(apstrTenpoCd) <> "" Then
		xSql = xSql & " AND S_仕入伝票HF.店舗CD IN (" & apstrTenpoCd & ")"
	End If
	'対象日付
	xSql = xSql & " AND S_仕入伝票HF.精算仕入日 >= '" & apstrDateF & "'"
	xSql = xSql & " AND S_仕入伝票HF.精算仕入日 <= '" & apstrDateT & "'"
	'店舗のみ出力
	xSql = xSql & " AND M_店舗.店舗区分 = 0 "
	'** GROUP BY **
	xSql = xSql & " GROUP BY "
	xSql = xSql & " S_仕入伝票HF.企業CD"
	xSql = xSql & ",S_仕入伝票HF.店舗CD"
	xSql = xSql & ",M_企業.企業名称"
	xSql = xSql & ",M_店舗.店舗名称"
	xSql = xSql & ",CASE WHEN ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ開始日付,'" & agDummyDate & "') <= '" & apstrDateF_Z & "'"
	xSql = xSql & "       AND ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ終了日付,'" & agDummyDate2 & "') >= '" & apstrDateT & "'"
	xSql = xSql & "      THEN 1 ELSE 0 END"
	For xIdx = 1 To 9
		xSql = xSql & ",M_FFF業績項目.項目名" & xIdx
	Next
	For xIdx = 1 To 9
		xSql = xSql & ",M_FFF業績項目2.項目名" & xIdx
	Next
	For xIdx = 1 To 9
		xSql = xSql & ",M_FFF業績項目3.項目名" & xIdx
	Next
	xSql = xSql & ", M_FFF業績項目.優先順位"
	xSql = xSql & ", M_FFF業績項目2.優先順位"
	xSql = xSql & ", M_FFF業績項目3.優先順位 "
	'(店舗別)
	If agOutKbn = "0" Then
		xSql = xSql & ",S_仕入伝票HF.精算仕入日" 
	'(地区別)
	ElseIf agOutKbn = "1" Then
		xSql = xSql & ",M_店舗.地区CD"
		xSql = xSql & ",M_地区.地区名称"
	'(業態別)
	ElseIf agOutKbn = "2" Then
		xSql = xSql & ",M_店舗.業態CD"
		xSql = xSql & ",M_業態.業態名称"
	End If
	'** 実行 **
	objRs.Open xSql, objConn
	If err<>0 Then
		Call csOutputLogTxt(err.number, "afInsWork2_Siire(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "tar590")
		Exit Function
	End If
	If objRs.EOF = False Then
		'対象データ有
		xWork_Exist = 1
	End If
	
	Do Until objRs.EOF
		
		'ワークにUpdate
		xSql = "UPDATE SVA_業績報告2 SET "
		xSql = xSql & " 仕入金 = " & objRs("仕入金額")
		xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & "   AND 作成日時 = '" & apstrSysDate & "'"
		xSql = xSql & "   AND 企業CD = " & objRs("企業CD")
		xSql = xSql & "   AND 店舗CD = " & objRs("店舗CD")
		xSql = xSql & "   AND 年月日 = '" & objRs("売上日") & "'"
        xSql = xSql & "   AND サーバー名 = '" & apstrServerName & "'"
		'** 実行 **
		objConn.execute xSql,xCnt
		If err<>0 Then
			Call csOutputLogTxt(err.number, "afInsWork2_Siire(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "tar590")
			Exit Function
		End If
		If xCnt=0 Then
			'ワークにInsert
			xSql = "INSERT INTO SVA_業績報告2 "
			xSql = xSql & "([SESSIONID], [作成日時], [出力区分], [企業CD], [企業名称L]"
			xSql = xSql & ", [業態地区CD], [業態地区名称]"
			xSql = xSql & ", [店舗CD], [店舗名称]"
			xSql = xSql & ", [既存店区分]"
			xSql = xSql & ", [年月日], [曜日], [月度], [期間]"
			xSql = xSql & ", [売上実績]"
			xSql = xSql & ", [前年実績]"
			xSql = xSql & ", [実労働時間]"
			xSql = xSql & ", [前年実労働時間]"
			xSql = xSql & ", [人数]"
			xSql = xSql & ", [前年人数]"
			xSql = xSql & ", [人件費]"
			xSql = xSql & ", [過不足]"
			xSql = xSql & ", [ｶﾞｽ]"
			xSql = xSql & ", [水道]"
			xSql = xSql & ", [電気_100V]"
			xSql = xSql & ", [電気_200V]"
			xSql = xSql & ", [仕入金]"
			xSql = xSql & ", [原体原価]"
			xSql = xSql & ", [ｽﾀﾝﾊﾞｲ原価]"
			xSql = xSql & ", [商品原価]"
			For xIdx = 1 To 9
				xSql = xSql & ", [項目" & xIdx & "]"
			Next
			For xIdx = 1 To 9
				xSql = xSql & ", [項目ﾀｲﾄﾙ" & xIdx & "]"
			Next
			xSql = xSql & ", [改ﾍﾟｰｼﾞﾌﾗｸﾞ] "
            xSql = xSql & ", [サーバー名]"
			xSql = xSql & ") VALUES ("
			xSql = xSql & "'"  & apstrSessionID & "'"
			xSql = xSql & ",'" & apstrSysDate & "'"
			'出力区分
			If agOutKbn = "0" Then
				xSql = xSql & ",0" 
			Else
				xSql = xSql & ",1"
			End If
			xSql = xSql & ","  & objRs("企業CD")
			xSql = xSql & ",'" & objRs("企業名称") & "'"
			xSql = xSql & ","  & objRs("業態地区CD")
			xSql = xSql & ",'" & objRs("業態地区名称") & "'"
			xSql = xSql & ","  & objRs("店舗CD")
			xSql = xSql & ",'" & objRs("店舗名称") & "'"
			'既存店区分
			xSql = xSql & ","  & objRs("既存店区分")
			xSql = xSql & ",'" & objRs("売上日") & "'"
			'曜日
			xSql = xSql & ",'" & objRs("曜日") & "'"
			'月度
			If agOutKbn = "0" Then
				'店舗別
				xSql = xSql & ",'" & agstrNengetu & "'"
			Else
				xSql = xSql & ",''"
			End If
			'範囲
			xSql = xSql & ",'" & apstrDate & "'"
			'売上実績
			xSql = xSql & ",0 "
			'前年実績
			xSql = xSql & ",0"
			'実労働時間
			xSql = xSql & ",0" 
			'前年実労働時間
			xSql = xSql & ",0"
			'人数
			xSql = xSql & ",0"
			'前年人数
			xSql = xSql & ",0"
			'人件費
			xSql = xSql & ",0"
			'過不足
			xSql = xSql & ",0"
			'ｶﾞｽ
			xSql = xSql & ",0"
			'水道
			xSql = xSql & ",0"
			'電気_100V
			xSql = xSql & ",0"
			'電気_200V
			xSql = xSql & ",0"
			'仕入金
			xSql = xSql & "," & objRs("仕入金額")
			'原体原価
			xSql = xSql & ",0"
			'ｽﾀﾝﾊﾞｲ原価
			xSql = xSql & ",0"
			'商品原価
			xSql = xSql & ",0"
			For xIdx = 1 To 9
				xSql = xSql & ",0"
			Next
			For xIdx = 1 To 9
				xSql = xSql & ",'" & objRs("項目名" & xIdx) & "'"
			Next
			' 改ﾍﾟｰｼﾞﾌﾗｸﾞ
			xSql = xSql & ", '" & objRs("改ﾍﾟｰｼﾞﾌﾗｸﾞ") & "'"
            xSql = xSql & ",'" & apstrServerName & "'"    'サーバー名
			xSql = xSql & ")"
			'** 実行 **
			objConn.execute xSql,xCnt
			'エラー
			If err<>0 Then
				Call csOutputLogTxt(err.number, "afInsWork2_Siire(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "tar590")
				Call asErrorHTML(99)
				Exit Function
			End If
		End If
		
		objRs.MoveNext
	Loop
	
	objRs.Close
	
	afInsWork2_Siire = True

End Function

Function afInsWork2_KaiPage
'************************************************************************
'*  関数名　　: afInsWork2_KaiPage
'*  版数　　　: 001
'*  機能概要　: ワーク作成(項目名毎改ページ)
'*  引数　　　: なし
'*  戻り値　　: 正常: SQL_SUCCESS, 対象データなし: SQL_DATA_NONE, 異常時: SQL_NG
'*  備考　　　:
'*  更新履歴　: 2005/11/08 Rev 5.11.9 新規作成 by 安倍
'*          　: Rev 19.10.7 No.19_025 業績報告書の値が桁数オーバーした際に＊になる件の改修(s-920)  by 川浪
'************************************************************************
	Dim xSql
	Dim xCnt		
on error resume next

	afInsWork2_KaiPage = SQL_NG

	' 対象レコードが存在するか調べる
	xSql = " SELECT * FROM SVA_業績報告2 with ( nolock ) "
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "' "
	xSql = xSql & " AND 作成日時 = '" & apstrSysDate & "' "

	objRs.Open xSql, objConn

	' データ存在チェック
	If objRs.EOF = True Then
		afInsWork2_KaiPage = SQL_DATA_NONE
	Else
		' 改ﾍﾟｰｼﾞ条件設定クエリを作成
		xSql = " UPDATE SVA_業績報告2 SET "
		xSql = xSql & " 	改ﾍﾟｰｼﾞﾌﾗｸﾞ = W_SVA_業績報告2.改ﾍﾟｰｼﾞﾌﾗｸﾞ "
		xSql = xSql & " FROM "
		xSql = xSql & " 	(SELECT "
		xSql = xSql & " 		CONVERT(varchar, RIGHT('0000' + CONVERT(varchar, MIN(業態地区CD)), 4)) "
		xSql = xSql & " 		+ CONVERT(varchar, RIGHT('0000' + CONVERT(varchar, MIN(店舗CD)), 4)) AS 改ﾍﾟｰｼﾞﾌﾗｸﾞ "
		xSql = xSql & " 		, 項目ﾀｲﾄﾙ1,項目ﾀｲﾄﾙ2,項目ﾀｲﾄﾙ3,項目ﾀｲﾄﾙ4,項目ﾀｲﾄﾙ5, "
		xSql = xSql & " 		項目ﾀｲﾄﾙ6,項目ﾀｲﾄﾙ7,項目ﾀｲﾄﾙ8,項目ﾀｲﾄﾙ9 "
		xSql = xSql & " 	FROM "
		xSql = xSql & " 		SVA_業績報告2 with ( nolock ) "
		xSql = xSql & " 	WHERE "
		xSql = xSql & " 		SESSIONID = '" & apstrSessionID & "' "
		xSql = xSql & " 	AND	作成日時 = '" & apstrSysDate & "' "
		xSql = xSql & " 	GROUP BY "
		xSql = xSql & " 		項目ﾀｲﾄﾙ1,項目ﾀｲﾄﾙ2,項目ﾀｲﾄﾙ3,項目ﾀｲﾄﾙ4,項目ﾀｲﾄﾙ5, "
		xSql = xSql & " 		項目ﾀｲﾄﾙ6,項目ﾀｲﾄﾙ7,項目ﾀｲﾄﾙ8,項目ﾀｲﾄﾙ9 "
		xSql = xSql & " 	) W_SVA_業績報告2 "
		xSql = xSql & " WHERE "
		xSql = xSql & " 	SVA_業績報告2.SESSIONID = '" & apstrSessionID & "' "
		xSql = xSql & " 	AND SVA_業績報告2.作成日時 = '" & apstrSysDate & "' "
		xSql = xSql & " 	AND (SVA_業績報告2.項目ﾀｲﾄﾙ1 = W_SVA_業績報告2.項目ﾀｲﾄﾙ1 "
		xSql = xSql & " 	AND SVA_業績報告2.項目ﾀｲﾄﾙ2 = W_SVA_業績報告2.項目ﾀｲﾄﾙ2 "
		xSql = xSql & " 	AND SVA_業績報告2.項目ﾀｲﾄﾙ3 = W_SVA_業績報告2.項目ﾀｲﾄﾙ3 "
		xSql = xSql & " 	AND SVA_業績報告2.項目ﾀｲﾄﾙ4 = W_SVA_業績報告2.項目ﾀｲﾄﾙ4 "
		xSql = xSql & " 	AND SVA_業績報告2.項目ﾀｲﾄﾙ5 = W_SVA_業績報告2.項目ﾀｲﾄﾙ5 "
		xSql = xSql & " 	AND SVA_業績報告2.項目ﾀｲﾄﾙ6 = W_SVA_業績報告2.項目ﾀｲﾄﾙ6 "
		xSql = xSql & " 	AND SVA_業績報告2.項目ﾀｲﾄﾙ7 = W_SVA_業績報告2.項目ﾀｲﾄﾙ7 "
		xSql = xSql & " 	AND SVA_業績報告2.項目ﾀｲﾄﾙ8 = W_SVA_業績報告2.項目ﾀｲﾄﾙ8 "
		xSql = xSql & " 	AND SVA_業績報告2.項目ﾀｲﾄﾙ9 = W_SVA_業績報告2.項目ﾀｲﾄﾙ9) "
	
		objConn.execute xSql, xCnt
	
		If err <> 0 Then
			call csOutputLogTxt(err.number, "afInsWork2_KaiPage(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "tar590")
			Exit Function
		End IF

		afInsWork2_KaiPage = SQL_SUCCESS
	End If

	objRs.Close
End Function
%>
