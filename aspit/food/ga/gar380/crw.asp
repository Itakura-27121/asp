<%@ Language=VBScript %>
<% option explicit%>
<%
Response.Buffer = TRUE 
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->	<% 'ステータス表示ファイル %>
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<%
'************************************************************************
'*  ファイル名	: crw.asp
'*  版数			: 001
'*  機能概要		: レポート表示
'*  備考			:
'*  更新履歴　　	: 2003/05/13 Ver 001 版数を001とする  by 山村
'*                  : 2010/03/15 Rev 10.3.15 FCｼﾞｰ・SVR対応、帳票SVF対応  by 後藤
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

//-->
</script>

<%
'ログイン情報
Dim aglngKigyoCd				'所属企業コード
Dim agintTenpoKbn				'店舗区分
Dim apstrSessionID				'SessionId
Dim apstrSystemDate				'ｼｽﾃﾑ日付
Dim apstrSvrUserId          	'ﾛｸﾞｲﾝﾕｰｻﾞｰID
Dim apFcOwnerKigyoCd			'FCｵｰﾅｰ企業
Dim apstrTenpoCd				'店舗CD
Dim apstrKigyoKbn				'企業区分

'マスタ情報
Dim agstrRank()					'ABCﾗﾝｸ格納用
'検索条件
Dim agintJyoken					'検索条件(年度/月度/日)
Dim agstrDateF					'対象日FROM
Dim agstrDateT					'対象日TO
Dim agintSort					'ｿｰﾄ順
Dim agstrRankValue				'選択ﾗﾝｸ
Dim agintTimeKbn				'出力区分(時間帯/時間)
Dim agstrselTimeTbl				'時間帯
Dim agstrFromTime				'時間FROM
Dim agstrToTime					'時間To
Dim agstrPrevTime				'出力時間区分
Dim agstrStartTime				'営業開始時間
Dim agintPrevTani				'出力パターン
Dim agintPreKbn					'出力区分
Dim agintCD						'条件CD(店舗/地区/業態)
Dim agstrselTenpo				'選択店舗
Dim agintCyouHyo				'帳票選択
Dim apstrReqSelTenpoCSV			'出力対象店舗リスト

Dim apstrSelKigyoCd				'選択企業コード
Dim apstrSelKigyoNm				'企業名称

Dim apstrKessanD				'決算日
Dim apstrKessanM				'決算月
Dim apintNendoFlg				'年度ﾌﾗｸﾞ
Dim apintGetudoFlg				'月度ﾌﾗｸﾞ

'Dim apstrDateF					'明細対象期間FROM
'Dim apstrDateT					'明細対象期間TO
'Dim apstrDateF_F				'明細対象期間FROM(日付)
'Dim apstrDateF_T				'明細対象期間FROM_To(日付)
'Dim apstrDateT_F				'明細対象期間TO_From(日付)
'Dim apstrDateT_T				'明細対象期間TO(日付)
'Dim apstrHeader					'対象期間ヘッダ
'Dim apGokeiFlg					'総合計表示ﾌﾗｸﾞ(非表示固定)

Dim apRankA						'Aランク
Dim apRankB						'Bランク
Dim apGyotai					'業態CD
Dim apDataFlg				'データ有無

'ﾚﾎﾟｰﾄ用変数
Dim agstrRPTHeader				'対象日ﾍｯﾀﾞ(ﾚﾎﾟｰﾄﾍｯﾀﾞ)
Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
Dim strWkSql

	'----------------------------------------------
	'　ﾒｲﾝ処理
	'----------------------------------------------
	call asMain

	'----------------------------------------------
	'　DB接続解除
	'----------------------------------------------
	Call cfCloseDatabase

Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/05/13 Ver 001 版数を001とする  by 山村
'*            : 2010/03/15 Rev 10.3.15 FCｼﾞｰ・SVR対応、帳票SVF対応  by 後藤
'************************************************************************
Dim xTenpoData		'店舗選択ﾃﾞｰﾀ(ｶﾝﾏ区切り)
Dim xTemp			'Temp
Dim xSelField		'選択条件(フィールド名)
Dim xSql			'SQL文字列
Dim xCnt			'ﾃﾞｰﾀ件数
Dim xIdx			'INDEX
Dim xResult			'処理結果
Dim xTaisyoKigyo()	'対象企業ﾃﾞｰﾀ

	'ｾｯｼｮﾝﾁｪｯｸ
	if not cfSessionChk then exit sub
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_H()
	apcntStatus = 20
'☆☆☆　Satus表示　☆☆☆☆

	apDataFlg = false

	'帳票作成処理開始ﾒｯｾｰｼﾞ制御関数
	'call csClrRPTSTATUS()
	'帳票作成処理開始ﾒｯｾｰｼﾞ表示
	'call csSetRPTSTATUS()
	
	'----------------------------------------------
	'引継情報取得、セッション値取得
	'----------------------------------------------
	aglngKigyoCd = Session("wk_ComCD")						'企業CD
	apstrTenpoCd	 = Trim(CStr(Session("wk_BrcCD")))		'店舗CD
	apstrKigyoKbn    = Trim(CStr(Session("wk_ComType")))	'企業区分

	agintTenpoKbn = request("hidTenpoKbn")					'店舗区分
	if agintTenpoKbn = "1" then
		xTemp = replace(Request("selTenpo")," ","")	'選択店舗ｾｯﾄ
		agstrselTenpo = xTemp
	else
		agstrselTenpo = Session("wk_BrcCD")
	end if
	agintSort = Request("rdoSort")					'ｿｰﾄ順
	agintPreKbn = Request("rdoTenpoTani")			'出力区分
	agintTimeKbn = Request("rdoJikanTani")			'出力区分
	apstrSelKigyoCd	 = Request("selKigyoList")		'引継選択企業CD

	'引継企業CD
	If Right(Trim(CStr(SESSION("PROCID"))), 1) = 1 Then
		'FCｼﾞｰ機能
		apFcOwnerKigyoCd = Session("wk_ComCD")		'FCｵｰﾅｰ企業
	End If
	
	apstrSessionID   = session.SessionID			'SESSIONID	
	apstrSystemDate  = cfSetDatetime()				'システム日付
	apstrSvrUserId   = Session("LogonId")			'ﾛｸﾞｲﾝﾕｰｻﾞｰID

	if agintTimeKbn = "1" then
	'時間帯
		agstrselTimeTbl = Request("selTime")		'時間帯	
	else
	'時間
		agstrFromTime = ccur(Request("selFHour")) + ccur(Request("selFMin")/60)
		agstrToTime = ccur(Request("selTHour")) + ccur(Request("selTMin")/60)
	end if
	agstrStartTime = ccur(left(Request("hidSTime"),2)) + ccur(right(Request("hidSTime"),2)/60)
	agstrPrevTime = Request("hidPrevTime")		'出力時間区分
	agintPrevTani = Request("rdoPrevTani")		'出力パターン
	agstrRankValue = Request("selRankList")		'選択ﾗﾝｸ
	agintJyoken = Request("rdoJyoken")			'検索条件(年度/月度/日)
	agintCD = Request("selCD")					'条件CD(地区/業態のリスト)
	
	'出力区分
	select case agintPreKbn
	case "1"	'地区
		agintCyouHyo = Request("rdoList")
	case "2"	'業態
		agintCyouHyo = Request("rdoList")
	case "3"	'店舗(明細)
		agintCyouHyo = 1
	case "4"	'総合計
		agintCyouHyo = 2
	end select
	
'2010/03/15 Ver 10.3.15 UPD-Start
	'----------------------------------------------
	'ＤＢ接続
	'----------------------------------------------
	if cfConnectDatabase = false then exit sub

	'操作監視履歴(検索開始)
	if PG_KANSHI="ON" then
		call cfSrchWriteLog(false,apstrSystemDate)
	end if

	'----------------------------------------------
	'出力対象店舗リスト取得(実績取得の為、閉店店舗含む)
	'----------------------------------------------
	If Not cfGetTenpoCSV(aglngKigyoCd, apstrSvrUserId, 0, Right(Session("PROCID"),1), apstrReqSelTenpoCSV, False, True, "", False) Then
		Call csOutputLogTxt(err.number, "asMain(crw.asp):店舗CSV取得ｴﾗｰ", "Error", "gar380")
		Call asErrorHTML(99)
		Exit Sub
	End If
	
	'帳票選択
	select case cint(agintPreKbn)
	case 1
		xSelField="地区CD"
		if cint(agintCyouHyo)=2 then
		'地区計表示
			xSql = " SELECT 企業CD,地区CD,COUNT(ARANK),COUNT(BRANK)"
			xSql = xSql & " FROM (SELECT M_店舗.企業CD,M_店舗.地区CD"
			xSql = xSql & ", IsNull(M_売上業態基本.ABCﾗﾝｸ_A,M_売上基本.ABCﾗﾝｸ_A) ARANK"
			xSql = xSql & ", IsNull(M_売上業態基本.ABCﾗﾝｸ_B,M_売上基本.ABCﾗﾝｸ_B) BRANK"
			xSql = xSql & " FROM M_店舗"
			xSql = xSql & " INNER JOIN M_売上基本 ON M_店舗.企業CD=M_売上基本.企業CD"
			xSql = xSql & " LEFT JOIN M_売上業態基本 ON M_店舗.企業CD=M_売上業態基本.企業CD AND M_店舗.業態CD=M_売上業態基本.業態CD"

			Select Case Right(Trim(CStr(SESSION("PROCID"))), 1)
			Case "0"
				'通常機能の場合
				xSql = xSql & " WHERE 店舗区分=0"
				If apstrSelKigyoCd <> "0" Then
					'選択企業あり
					xSql = xSql & " AND M_店舗.企業CD=" & apstrSelKigyoCd
				End If
				If agintCD <> "NOSELECT" Then
					'地区選択で選択無し以外選択の場合
					xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('000' + CONVERT(VARCHAR,地区CD),4)) IN (" & agintCD & ")"
				End If
			Case "1"
				'FCｼﾞｰ機能の場合
				xSql = xSql & " WHERE 店舗区分=0"
				xSql = xSql & "   AND FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd
				If Left(agintCD,8) <> "NOSELECT" Then
					'地区選択で選択無し以外選択の場合
					xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,"
					xSql = xSql & xSelField & "),4)) IN (" & agintCD & ")"
				End If
				If apstrSelKigyoCd <> "0" Then
					'選択企業あり
					xSql = xSql & " AND M_店舗.企業CD=" & apstrSelKigyoCd
				End If
			Case "3"
				'SVR機能の場合
				xSql = xSql & " INNER JOIN (SELECT 企業CD FROM M_SVR担当店舗 WHERE (ﾛｸﾞｲﾝ企業CD=" & aglngKigyoCd & " and ﾛｸﾞｲﾝﾕｰｻﾞID='" & apstrSvrUserId & "')"
				xSql = xSql & " GROUP BY 企業CD) M_担当店舗 "
				xSql = xSql & "   ON M_店舗.企業CD=M_担当店舗.企業CD"
				xSql = xSql & " WHERE 店舗区分=0"
				If Left(agintCD,8) <> "NOSELECT" Then
					'地区選択で選択無し以外選択の場合
					xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,"
					xSql = xSql & xSelField & "),4)) IN (" & agintCD & ")"
				End If
			End Select
			
			xSql = xSql & " GROUP BY M_店舗.企業CD,M_店舗.地区CD"
			xSql = xSql & ",M_売上業態基本.ABCﾗﾝｸ_A,M_売上基本.ABCﾗﾝｸ_A,M_売上業態基本.ABCﾗﾝｸ_B,M_売上基本.ABCﾗﾝｸ_B) WK_対象"
			xSql = xSql & " GROUP BY 企業CD,地区CD"
			xSql = xSql & " HAVING COUNT(ARANK)>1 OR COUNT(BRANK)>1"
			xResult = cfMkArraySearchData(xSql,xCnt,xTaisyoKigyo,false)		
			select case xResult
			case SQL_DATA_NONE,SQL_DATA_DEL
			'データ無し処理(続行)
			case SQL_NG
			'Dbエラー時処理
				call asErrorHTML(99)
				call csOutputLogTxt(err.number, "asMain(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar380")
				exit sub
			case else
				call asErrorHTML(5)
				exit sub
			end select	
		end if
	case 2
		xSelField="業態CD"
	case 3
		xSelField="店舗CD"
	case else
		xSelField=""
	end select

	if cint(agintPreKbn)=1 or cint(agintPreKbn)=4 then

		'表示対象企業取得(企業単位)
		xSql = " SELECT M_企業.企業CD,決算日,決算月,月度ﾌﾗｸﾞ,年度ﾌﾗｸﾞ,企業略称,ABCﾗﾝｸ_A,ABCﾗﾝｸ_B,キーCD"
		xSql = xSql & " FROM M_企業"

		Select Case Right(Trim(CStr(SESSION("PROCID"))), 1)
		Case "0" 
			'通常機能の場合
			xSql = xSql & " INNER JOIN (SELECT 企業CD FROM M_店舗 WHERE 店舗区分=0"
			If cint(agintPreKbn)=3 Then
				If left(agstrselTenpo,8)<>"0" And CInt(agintPreKbn)<>4 Then
					'店舗選択ありの場合、且つ、総合計でない場合
					xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('000' + CONVERT(VARCHAR,"
					xSql = xSql & xSelField & "),4)) IN (" & agstrselTenpo & ")"
				End If
			Else
				If agintCD<>"NOSELECT" And CInt(agintPreKbn)<>4 Then
					'地区選択ありの場合、且つ、総合計でない場合
					xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('000' + CONVERT(VARCHAR,"
					xSql = xSql & xSelField & "),4)) IN (" & agintCD & ")"
				End If
			End If
			If apstrSelKigyoCd <> "0" Then
				'選択企業あり
				xSql = xSql & " AND M_店舗.企業CD=" & apstrSelKigyoCd
			End If
			xSql = xSql & " GROUP BY 企業CD) M_店舗 "
			xSql = xSql & "   ON M_企業.企業CD=M_店舗.企業CD"
			If apstrSelKigyoCd <> "0" Then
				'選択企業あり
				xSql = xSql & " AND M_店舗.企業CD=" & apstrSelKigyoCd
			End If
		Case "1"
			'FCｼﾞｰ機能の場合
			xSql = xSql & " INNER JOIN (SELECT 企業CD FROM M_店舗 WHERE 店舗区分=0 AND FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd
			If cint(agintPreKbn)=3 Then
				If left(agstrselTenpo,8)<>"NOSELECT" And CInt(agintPreKbn)<>4 Then
					'店舗選択ありの場合、且つ、総合計でない場合
					xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,"
					xSql = xSql & xSelField & "),4)) IN (" & agstrselTenpo & ")"
				End If
			Else
				If Left(agintCD,8)<>"NOSELECT" And CInt(agintPreKbn)<>4 Then
					'地区選択ありの場合、且つ、総合計でない場合
					xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,"
					xSql = xSql & xSelField & "),4)) IN (" & agintCD & ")"
				End If
			End If
			If apstrSelKigyoCd <> "0" Then
				'選択企業あり
				xSql = xSql & " AND M_店舗.企業CD=" & apstrSelKigyoCd
			End If
			xSql = xSql & " GROUP BY 企業CD) M_店舗 "
			xSql = xSql & "   ON M_企業.企業CD=M_店舗.企業CD"
			If apstrSelKigyoCd <> "0" Then
				'選択企業あり
				xSql = xSql & " AND M_企業.企業CD=" & apstrSelKigyoCd
			End If
		Case "3"
			'SVR機能の場合
			xSql = xSql & " INNER JOIN (SELECT 企業CD FROM M_店舗 WHERE 店舗区分=0"
			If cint(agintPreKbn)=3 Then
				If left(agstrselTenpo,8)<>"NOSELECT" And CInt(agintPreKbn)<>4 Then
					'店舗選択ありの場合、且つ、総合計でない場合
					xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,"
					xSql = xSql & xSelField & "),4)) IN (" & agstrselTenpo & ")"
				End If
			Else
				If Left(agintCD,8)<>"NOSELECT" And CInt(agintPreKbn)<>4 Then
					'地区選択ありの場合、且つ、総合計でない場合
					xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,"
					xSql = xSql & xSelField & "),4)) IN (" & agintCD & ")"
				End If
			End If
			xSql = xSql & " GROUP BY 企業CD) M_店舗 "
			xSql = xSql & "   ON M_企業.企業CD=M_店舗.企業CD"
			xSql = xSql & " INNER JOIN (SELECT 企業CD FROM M_SVR担当店舗 WHERE (ﾛｸﾞｲﾝ企業CD=" & aglngKigyoCd & " and ﾛｸﾞｲﾝﾕｰｻﾞID='" & apstrSvrUserId & "')"
			xSql = xSql & " GROUP BY 企業CD) M_SVR担当店舗 "
			xSql = xSql & "   ON M_企業.企業CD=M_SVR担当店舗.企業CD"		
		End Select

		If CInt(agintPreKbn)=1 Then		'地区
			xSql = xSql & " INNER JOIN"
			xSql = xSql & " (SELECT 企業CD,0 キーCD,ABCﾗﾝｸ_A,ABCﾗﾝｸ_B FROM M_売上基本 UNION"
			'地区計のときは、地区毎にループ
			if cint(agintCyouHyo)=2 and cint(agintPreKbn)=1 then
				xSql = xSql & "  SELECT M_売上業態基本.企業CD,地区CD キーCD,ABCﾗﾝｸ_A,ABCﾗﾝｸ_B FROM M_売上業態基本"
				xSql = xSql & "  LEFT JOIN M_地区 ON M_売上業態基本.企業CD = M_地区.企業CD) M_基本"
			else  
				xSql = xSql & "  SELECT 企業CD,業態CD キーCD,ABCﾗﾝｸ_A,ABCﾗﾝｸ_B FROM M_売上業態基本) M_基本"			
			end if
		Else					'総合計
			xSql = xSql & " INNER JOIN"
			xSql = xSql & " (SELECT 企業CD,0 キーCD,ABCﾗﾝｸ_A,ABCﾗﾝｸ_B FROM M_売上基本) M_基本"
		End If
		xSql = xSql & " ON  M_企業.企業CD=M_基本.企業CD"
	
		xSql = xSql & " ORDER BY M_企業.企業CD,M_基本.キーCD"
	else

		xSql = " SELECT M_企業.企業CD,決算日,決算月,月度ﾌﾗｸﾞ,年度ﾌﾗｸﾞ,企業略称,IsNull(M_売上業態基本.ABCﾗﾝｸ_A,M_売上基本.ABCﾗﾝｸ_A),IsNull(M_売上業態基本.ABCﾗﾝｸ_B,M_売上基本.ABCﾗﾝｸ_B),M_店舗.業態CD"
		xSql = xSql & " FROM M_企業"

		Select Case Right(Trim(CStr(SESSION("PROCID"))), 1)
		Case "0" 
			'通常機能の場合
			xSql = xSql & " INNER JOIN (SELECT 企業CD,業態CD FROM M_店舗 WHERE 店舗区分=0"
			If cint(agintPreKbn)=3 Then
				If left(agstrselTenpo,8)<>"0" And CInt(agintPreKbn)<>4 Then
					'店舗選択ありの場合、且つ、総合計でない場合
					xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('000' + CONVERT(VARCHAR,"
					xSql = xSql & xSelField & "),4)) IN (" & agstrselTenpo & ")"
				End If
			Else
				If agintCD<>"NOSELECT" And CInt(agintPreKbn)<>4 Then
					'店舗選択ありの場合、且つ、総合計でない場合
					xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('000' + CONVERT(VARCHAR,"
					xSql = xSql & xSelField & "),4)) IN (" & agintCD & ")"
				End If
			End If
			If apstrSelKigyoCd <> "0" Then
				'選択企業あり
				xSql = xSql & " AND M_店舗.企業CD=" & apstrSelKigyoCd
			End If
			xSql = xSql & " GROUP BY 企業CD,業態CD) M_店舗 "
			xSql = xSql & "   ON M_企業.企業CD=M_店舗.企業CD"
			If apstrSelKigyoCd <> "0" Then
				'選択企業あり
				xSql = xSql & " AND M_店舗.企業CD=" & apstrSelKigyoCd
			End If
		Case "1"
			'FCｼﾞｰ機能の場合
			xSql = xSql & " INNER JOIN (SELECT 企業CD,業態CD FROM M_店舗 WHERE 店舗区分=0 AND FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd
			If cint(agintPreKbn)=3 Then
				If left(agstrselTenpo,8)<>"NOSELECT" And CInt(agintPreKbn)<>4 Then
					'店舗選択ありの場合、且つ、総合計でない場合
					xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,"
					xSql = xSql & xSelField & "),4)) IN (" & agstrselTenpo & ")"
				End If
			Else
				If Left(agintCD,8)<>"NOSELECT" And CInt(agintPreKbn)<>4 Then
					'店舗選択ありの場合、且つ、総合計でない場合
					xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,"
					xSql = xSql & xSelField & "),4)) IN (" & agintCD & ")"
				End If
			End If
			If apstrSelKigyoCd <> "0" Then
				'選択企業あり
				xSql = xSql & " AND M_店舗.企業CD=" & apstrSelKigyoCd
			End If
			xSql = xSql & " GROUP BY 企業CD,業態CD) M_店舗 "
			xSql = xSql & "   ON M_企業.企業CD=M_店舗.企業CD"
			If apstrSelKigyoCd <> "0" Then
				'選択企業あり
				xSql = xSql & " AND M_企業.企業CD=" & apstrSelKigyoCd
			End If
		Case "3"
			'SVR機能の場合
			xSql = xSql & " INNER JOIN (SELECT 企業CD,業態CD FROM M_店舗 WHERE 店舗区分=0"
			If cint(agintPreKbn)=3 Then
				If left(agstrselTenpo,8)<>"NOSELECT" And CInt(agintPreKbn)<>4 Then
					'店舗選択ありの場合、且つ、総合計でない場合
					xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,"
					xSql = xSql & xSelField & "),4)) IN (" & agstrselTenpo & ")"
				End If
			Else
				If Left(agintCD,8)<>"NOSELECT" And CInt(agintPreKbn)<>4 Then
					'店舗選択ありの場合、且つ、総合計でない場合
					xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,"
					xSql = xSql & xSelField & "),4)) IN (" & agintCD & ")"
				End If
			End If
			xSql = xSql & " GROUP BY 企業CD,業態CD) M_店舗 "
			xSql = xSql & "   ON M_企業.企業CD=M_店舗.企業CD"
			xSql = xSql & " INNER JOIN (SELECT 企業CD FROM M_SVR担当店舗 WHERE (ﾛｸﾞｲﾝ企業CD=" & aglngKigyoCd & " and ﾛｸﾞｲﾝﾕｰｻﾞID='" & apstrSvrUserId & "')"
			xSql = xSql & " GROUP BY 企業CD) M_SVR担当店舗 "
			xSql = xSql & "   ON M_企業.企業CD=M_SVR担当店舗.企業CD"		
		End Select

		xSql = xSql & " INNER JOIN M_売上基本"
		xSql = xSql & " ON  M_店舗.企業CD=M_売上基本.企業CD"
		xSql = xSql & " LEFT JOIN M_売上業態基本"
		xSql = xSql & " ON  M_店舗.企業CD=M_売上業態基本.企業CD"
		xSql = xSql & " AND M_店舗.業態CD=M_売上業態基本.業態CD"
	
		xSql = xSql & " GROUP BY M_企業.企業CD,決算日,決算月,月度ﾌﾗｸﾞ,年度ﾌﾗｸﾞ,企業略称,M_売上業態基本.ABCﾗﾝｸ_A,M_売上基本.ABCﾗﾝｸ_A,M_売上業態基本.ABCﾗﾝｸ_B,M_売上基本.ABCﾗﾝｸ_B,M_店舗.業態CD"
		xSql = xSql & " ORDER BY M_企業.企業CD,M_店舗.業態CD"
	end if
	xResult = cfMkArraySearchData(xSql,xCnt,xTaisyoKigyo,false)		
	select case xResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(SQL_DATA_NONE)
		exit sub
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "asMain(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar380")
		exit sub
	end select	
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	'対象企業分ループ
	for xIdx=0 to xCnt-1	

		'◆ メイン処理 ◆
		apstrSelKigyoCd = xTaisyoKigyo(0,xIdx)		'企業CD
		apstrSelKigyoNm = xTaisyoKigyo(5,xIdx)		'企業名称
		
		apstrKessanD = xTaisyoKigyo(1,xIdx)			'決算日
		apstrKessanM = xTaisyoKigyo(2,xIdx)			'決算月
		apintNendoFlg = cint(xTaisyoKigyo(4,xIdx))	'年度ﾌﾗｸﾞ
		apintGetudoFlg = cint(xTaisyoKigyo(3,xIdx))	'月度ﾌﾗｸﾞ

		apRankA = xTaisyoKigyo(6,xIdx)				'Aランク
		apRankB = xTaisyoKigyo(7,xIdx)				'Bランク
		apGyotai = xTaisyoKigyo(8,xIdx)				'業態CD
		
		'対象日付・累積日付を取得

		'日付ﾃﾞｰﾀｹﾞｯﾄ
		if (afGetHiduke=false) then
			exit sub
		end if

'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

'時間帯別ABC分析は総合計なし
'		'対象範囲比較
'		if xWk_DateF_F<>apstrDateF_F and xWk_DateF_F<>"" then
'			xTotalFlg=false
'		end if
'		if xWk_DateT_T<>apstrDateT_T and xWk_DateT_T<>"" then
'			xTotalFlg=false
'		end if
'		if xWk_RankA<>cstr(apRankA) and xWk_RankA<>"" then
'			xTotalFlg=false
'		end if
'		if xWk_RankB<>cstr(apRankB) and xWk_RankB<>"" then
'			xTotalFlg=false
'		end if
'		if (cint(agintPreKbn)=4 and xIdx=xCnt-1) or cint(agintPreKbn)<>4 then
'			if not(xTotalFlg) and cint(agintPreKbn)=4 then
'				if xWk_RankA<>cstr(apRankA) or xWk_RankB<>cstr(apRankB) then
'					call asErrorHTML(5)
'				else
'					call asErrorHTML(4)
'				end if					
'				exit sub
'			end if
				
		'WK作成
		if Not(afCreateWKTbl()) then	
			call asErrorHTML(99)
			exit sub
		end if

'		end if
			
'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

'時間帯別ABC分析は総合計なし
'		xWk_DateF_F=apstrDateF_F
'		xWk_DateT_T=apstrDateT_T
'		xWk_RankA=cstr(apRankA)
'		xWk_RankB=cstr(apRankB)

	next
	
	if Not(apDataFlg) then
		call asErrorHTML(SQL_DATA_NONE)
		exit sub
	end if


'	'日付ﾃﾞｰﾀｹﾞｯﾄ
'	if (afGetHiduke=false) then
'		exit sub
'	end if

	if Not(afWkUpdate) then
		exit sub
	end if

'2010/03/15 Ver 10.3.15 UPD-End

	
	'----------------------------------------------
	'検索結果表示(SVF出力)
	'----------------------------------------------
'	if (afOpenRpt=false) then
	If (afOpenReportHTML=false) Then
		Exit Sub
	End If

end sub
%>

<%
Function afGetHiduke
'************************************************************************
'*  関数名　　: Function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 対象日付・累積日付ｹﾞｯﾄ
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2003/05/13 Ver 001 版数を001とする  by 山村
'*            : 2010/03/15 Rev 10.3.15 FCｼﾞｰ・SVR対応(対象企業ループ内に移行)  by 後藤
'************************************************************************
Dim xSql			'SQL
Dim xTempCnt		'Tmep件数
Dim xTempData()		'検索データ
Dim xResult			'検索結果

Dim xKessanDay		'決算日
Dim xKessanMonth	'決算月
Dim xYearFlg		'年度ﾌﾗｸﾞ	
Dim xMonthFlg		'月度ﾌﾗｸﾞ

'対象期間
Dim xYearFrom		'年FROM
Dim xMonthFrom		'月FROM
Dim xDayFrom		'日FROM
Dim xYearTo			'年TO
Dim xMonthTo		'月TO
Dim xDayTo			'日TO
Dim xTempFromF		'FROM(yyyy/mm/dd)		
Dim xTempToF		'TO(yyyy/mm/dd)	
Dim xTempFromT		'FROM(yyyy/mm/dd)	
Dim xTempToT		'TO(yyyy/mm/dd)	

	afGetHiduke = false
	
'	'決算情報取得
'	xSql = "SELECT 月度ﾌﾗｸﾞ,年度ﾌﾗｸﾞ,決算日,決算月 FROM M_企業 WHERE 企業CD = " & aglngKigyoCd
'	xResult = cfMkArraySearchData(xSql,xTempCnt,xTempData,true)
'	Select Case xResult
'	case SQL_NG,SQL_DATA_NONE
'	'ｴﾗｰ/検索ﾃﾞｰﾀ無し
'		call asErrorHTML(xResult)
'		exit function
'	end select
'	
'	xMonthFlg = xTempData(0,0)				'月度ﾌﾗｸﾞ
'	xYearFlg = xTempData(1,0)				'年度ﾌﾗｸﾞ
'	xKessanDay = cstr(xTempData(2,0))		'決算日
'	xKessanMonth = cstr(xTempData(3,0))		'決算月
		
	xMonthFlg = apintGetudoFlg				'月度ﾌﾗｸﾞ
	xYearFlg = apintNendoFlg				'年度ﾌﾗｸﾞ
	xKessanDay = apstrKessanD				'決算日
	xKessanMonth = apstrKessanM				'決算月
		
	xYearFrom = Request("TaisyoFrom_Year")
	xMonthFrom = right("00" & Request("TaisyoFrom_Month"),2)
	xDayFrom = right("00" & Request("TaisyoFrom_Day"),2)
	xYearTo = Request("TaisyoTo_Year")
	xMonthTo = right("00" & Request("TaisyoTo_Month"),2)
	xDayTo = right("00" & Request("TaisyoTo_Day"),2)

	Select Case agintJyoken
	'年度指定
	Case "1"
		call csChangeNendo(xYearFrom,xKessanMonth,xKessanDay,xYearFlg,xMonthFlg,xTempFromF,xTempToF)
		call csChangeNendo(xYearTo,xKessanMonth,xKessanDay,xYearFlg,xMonthFlg,xTempFromT,xTempToT)
	
		call csGetGetudo(xTempFromF,xKessanDay,xMonthFlg,agstrDateF)	'対象期間FROM
		call csGetGetudo(xTempToT,xKessanDay,xMonthFlg,agstrDateT)		'対象期間TO
		
		'ﾍｯﾀﾞ
		agstrRPTHeader = "対象年： " & left(xYearFrom,4) & "年度" & _
					     " ～ " & left(xYearTo,4) & "年度" & _
					     "　　" & _
					     left(xTempFromF,4) & "年" & _
					     mid(xTempFromF,6,2) & "月" & _
					     right(xTempFromF,2) & "日" & _
					     " ～ " & _
					     left(xTempToT,4) & "年" & _
					     mid(xTempToT,6,2) & "月" & _
					     right(xTempToT,2) & "日" 
			
	'月度指定
	Case "2"		
		agstrDateF = xYearFrom & "/" & xMonthFrom	'対象期間FROM
		agstrDateT = xYearTo & "/" & xMonthTo		'対象期間TO
		
		call csGetGetudoDate(agstrDateF,xKessanDay,xMonthFlg,xTempFromF,xTempToF)
		call csGetGetudoDate(agstrDateT,xKessanDay,xMonthFlg,xTempFromT,xTempToT)
		
		'ﾍｯﾀﾞ
		agstrRPTHeader = "対象月： " & _
						 xYearFrom & "年" & xMonthFrom & "月度" & _
						 " ～ " & _ 
						 xYearTo & "年" & xMonthTo & "月度"
		
		agstrRPTHeader = agstrRPTHeader & _
						 "　　" & _
						 left(xTempFromF,4) & "年" & _
				 		 mid(xTempFromF,6,2) & "月" & _
						 right(xTempFromF,2) & "日" & _
						 " ～ " & _
						 left(xTempToT,4) & "年" & _
						 mid(xTempToT,6,2) & "月" & _
						 right(xTempToT,2) & "日"
	'日指定
	Case "3"
		'対象日FROM
		agstrDateF = xYearFrom & "/" & xMonthFrom & "/" & xDayFrom
		'対象日TO
		agstrDateT = xYearTo & "/" & xMonthTo & "/" & xDayTo

		'ﾍｯﾀﾞ
		'期間が1日の場合はFrom,To表示しない
		'FROM～TOが同じ日は、曜日も表示する
		if agstrDateF = agstrDateT then
			agstrRPTHeader = "対象日： " & left(agstrDateF,4) & "年" & _
							 mid(agstrDateF,6,2) & "月" & _
							 right(agstrDateF,2) & "日" & _
						     " " & _
						     afGetWeekDay(agstrDateF)
		else
			agstrRPTHeader = "対象日：" & left(agstrDateF,4) & "年" & _
							 mid(agstrDateF,6,2) & "月" & _
							 right(agstrDateF,2) & "日" & _
							 " ～ " & _
							 left(agstrDateT,4) & "年" & _
							 mid(agstrDateT,6,2) & "月" & _
							 right(agstrDateT,2) & "日"
		end if

	End Select

	afGetHiduke = true

end Function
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
'*  更新履歴　: 2001/10/01 Ver 001 版数を001とする  by 中本
'*          　: 2009/04/28 Ver 002 帳票の企業名称をM_企業の企業略称に変更 by 鈴木
'************************************************************************
Dim xCreateTime		'ｼｽﾃﾑ日付(ﾚﾎﾟｰﾄ作成日時)

	afOpenRpt = false

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next

	apstrSessionID = SESSION.SessionID
	'作成日時ｾｯﾄ
	xCreateTime = Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")

	'ABCランク取得
	if (afGetRank=false) then exit function

	if Not(afCreateWKTbl(xCreateTime)) then exit function	

	'SQL作成
	strWkSql = " SELECT * FROM WA_時間帯別ABC分析 " & _
	           " WHERE SESSIONID = '" & apstrSessionID & "' AND 作成日時 = '" & xCreateTime & "'" & _
	           " ORDER BY 企業CD,上位CD,店舗CD,時間帯CD"
	if agintPrevTani = "2" then
		strWkSql = strWkSql & ",ﾒﾆｭｰ部門CD,ｸﾞﾙｰﾌﾟKey"
	end if
	select case agintsort 
	case 2		'数量順
		strWkSql = strWkSql & ",数量 desc,売価金額 desc,粗利 desc,ﾒﾆｭｰCD asc" 
	case 3		'粗利順
		strWkSql = strWkSql & ",粗利 desc,数量 desc,売価金額 desc,ﾒﾆｭｰCD asc" 
	case else	'金額順
		strWkSql = strWkSql & ",売価金額 desc,数量 desc,粗利 desc,ﾒﾆｭｰCD asc" 
	end select			

'*************************************************************************************************

	'ｱｸﾃｨﾌﾞﾚﾎﾟｰﾄ作成
	'★★★★ここから★★★★★

	Set rptServer = CreateObject(AR_GAR380 & ".ReportServer")
	rptServer.rptConnectString = DB_CONNECTSTRING_ARPT
	rptServer.SQL = strWkSql
	iWhichRpt = CInt(Request.QueryString("cboReport"))

	rptServer.Report = cint(RPT_GAR380)
	rptServer.EnhancedLogging=False
	rptServer.RptPath = RPT_OUTPUT_PATH

	'ﾊﾟﾗﾒｰﾀ指定(ﾍﾟｰｼﾞ・日付・時間・企業名・対象年月日・表示順・表示単位・SQL・合計SQL・各項目合計値・各ランク)
	rptServer.PagePtn				= Request("hidPage")
	rptServer.DatePtn				= Request("hidDate")
	rptServer.timePtn				= Request("hidTime")
	rptServer.SessionId				= apstrSessionID
	rptServer.RecordTime			= xCreateTime
	rptServer.gar380_KigyoCD		= aglngKigyoCd
	'upd-sta******************************** 2009/04/28 by 鈴木
	'企業名取得
	Dim strKigyoNM
	Dim strSql
	strSql = ""
	strSql = strSql & "SELECT 企業略称"
	strSql = strSql & "  FROM M_企業"
	strSql = strSql & " WHERE 企業CD = " & aglngKigyoCd
	If (cfGetSearchData(strSql, strKigyoNM, True) <> SQL_SUCCESS) Then
		'取得エラー
		call asErrorHTML(99)
		Exit Function
	End If
	rptServer.gar380_KigyoNM      = CStr(strKigyoNM)
	'rptServer.gar380_KigyoNM		= Session("wk_ComName")
	'upd-end******************************** 2009/04/28 by 鈴木
	rptServer.gar380_Taisyobi		= agstrRPTHeader
	rptServer.gar380_Sort			= agintsort
	rptServer.gar380_TenpoTani		= agintPreKbn
	rptServer.gar380_PrevTani		= agintPrevTani
	rptServer.gar380_RankA			= agstrRank(0,0)
	rptServer.gar380_RankB			= agstrRank(1,0)
	rptServer.gar380_RankValue		= agstrRankValue
	rptServer.gar380_SQL_GK			= agintCyouHyo
	rptServer.SQL					= strWkSql
		
	'レポートを作成します。
	bRunSuccess = rptServer.RunReport()

	fName = rptServer.FileName
				
	If  bRunSuccess  Then ' 成功			
		'ActiveX Controlのコードを作成します。
		Call SendActiveXHTML(false,"parent.fraCommand.afPreview();")
	Else '<!-- rptServer.RunReport() 失敗 -->
		Call SendRunReportError()
	End If
			
	Set rptServer = Nothing
	Call CloseAndCleanup()

	'★★★★ここまで★★★★★

	afOpenRpt = true

end function
%>

<%
Function afOpenReportHTML()
'************************************************************************
'*  関数名　　: Function afOpenReportHTML() 
'*  版数　　　: 001
'*  機能概要　: 帳票表示HTMLの作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/03/15 Rev 10.3.15 SVF化対応 by 後藤
'************************************************************************
Dim xSql
Dim xobjSvf		'帳票エンジン
	
On Error Resume Next
	
	afOpenReportHTML = False
	
'	'ABCランク取得
'	If (afGetRank=false) Then Exit Function
'	If Not(afCreateWKTbl(apstrSystemDate)) Then Exit Function	
	
	'----------------------------------------------
	'  帳票データ抽出用SQL
	'----------------------------------------------
	strWkSql = ""
	strWkSql = strWkSql & " SELECT SVA_時間帯別ABC分析.* "
	strWkSql = strWkSql & "        , '" & agstrRPTHeader & "' AS 対象期間"
	strWkSql = strWkSql & "        , '" & agintsort & "'      AS 出力順"
	strWkSql = strWkSql & "        , '" & agintPreKbn & "'    AS 出力区分"
	strWkSql = strWkSql & "        , '" & agintPrevTani & "'  AS 出力ﾊﾟﾀｰﾝ"
	strWkSql = strWkSql & "        , '" & agintCyouHyo & "'   AS 帳票選択"
	'改ページキー
	If CInt(agintCyouHyo)=2 Then
		If CInt(apintTenpoTan)=4 And Request("selKigyoList")="0" Then
			strWkSql = strWkSql & "     , '99999999999999'"
			strWkSql = strWkSql & "     + RIGHT('000' + CONVERT(Varchar,時間帯CD), 3) AS 改ページキー"
		Else
			strWkSql = strWkSql & "     , RIGHT('00000000' + CONVERT(Varchar,企業CD), 8)"
			strWkSql = strWkSql & "     + RIGHT('000' + CONVERT(Varchar,時間帯CD), 3) AS 改ページキー"
		End If
	Else
		Select Case agintPreKbn
			Case 3	'店舗別
				strWkSql = strWkSql & "     , RIGHT('00000000' + CONVERT(Varchar,企業CD), 8)"
				strWkSql = strWkSql & "     + RIGHT('00000' + CONVERT(Varchar,店舗CD), 5)"
				strWkSql = strWkSql & "     + RIGHT('000' + CONVERT(Varchar,時間帯CD), 3) AS 改ページキー"
			Case 4	'総合計
				strWkSql = strWkSql & "     , '99999999999999'"
				strWkSql = strWkSql & "     + RIGHT('000' + CONVERT(Varchar,時間帯CD), 3) AS 改ページキー"
			Case Else	'地区別,業態別
				strWkSql = strWkSql & "     , RIGHT('00000000' + CONVERT(Varchar,企業CD), 8)"
				strWkSql = strWkSql & "     + RIGHT('0000' + CONVERT(Varchar,上位CD), 4)"
				strWkSql = strWkSql & "     + RIGHT('00000' + CONVERT(Varchar,店舗CD), 5)"
				strWkSql = strWkSql & "     + RIGHT('000' + CONVERT(Varchar,時間帯CD), 3) AS 改ページキー"
		End Select
	End If

	strWkSql = strWkSql & "   FROM SVA_時間帯別ABC分析 "
	strWkSql = strWkSql & " WHERE SESSIONID = '" & apstrSessionID & "' AND 作成日時 = '" & apstrSystemDate & "'"
	'ランクが選択されている場合は絞り込み
	If agstrRankValue <> "NOSELECT" Then			
		strWkSql = strWkSql & "AND ランク = '" & agstrRankValue & "' "		
	End If			
	strWkSql = strWkSql & " ORDER BY 企業CD,上位CD,店舗CD,時間帯CD"
	If agintPrevTani = "2" Then
		strWkSql = strWkSql & ",ﾒﾆｭｰ部門CD,ｸﾞﾙｰﾌﾟKey"
	End If
	Select Case agintsort 
	Case 2		'数量順
		strWkSql = strWkSql & ",数量 DESC,売価金額 DESC,粗利 DESC,ﾒﾆｭｰCD ASC" 
	Case 3		'粗利順
		strWkSql = strWkSql & ",粗利 DESC,数量 DESC,売価金額 DESC,ﾒﾆｭｰCD ASC" 
	Case Else	'金額順
		strWkSql = strWkSql & ",売価金額 DESC,数量 DESC,粗利 DESC,ﾒﾆｭｰCD ASC" 
	End Select			


	'----------------------------------------------
	'  帳票出力処理
	'----------------------------------------------
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	Select Case agintPrevTani
		Case 1		'メニュー別
			xobjSvf.pLayoutFileName = "gar380_1.xml"
		Case Else	'部門別, グループ別
			xobjSvf.pLayoutFileName = "gar380_2.xml"
	End Select
	
	'データ抽出SQL
	xobjSvf.pSql = strWkSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(True, apstrSystemDate)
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
	
	afOpenReportHTML = True
End Function
%>

<%
function afCreateWKTbl() 
'************************************************************************
'*  関数名　　: afCreateWKTbl()
'*  版数　　　: 001
'*  機能概要　: WK作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/05/14 Ver 001 版数を001とする  by 山村
'*            : 2010/03/15 Rev 10.3.15 FCｼﾞｰ・SVR対応、帳票SVF対応  by 後藤
'************************************************************************
Dim xTblNm		'検索対象テーブル
Dim xUriTblNm	'日別売上F or 月別売上F
Dim xFldNm		'検索対象テーブル検索Key
Dim xSql		'SQL
Dim xField      'SQL(FIELD)
Dim xFieldRate  'SQL(構成比計算項目)
Dim xJoin       'SQL(JOIN句)
Dim xWhere		'SQL(WHERE句)
Dim xGroup      'SQL(GROUP BY句)
Dim xRecCnt		'実行件数
Dim xPrvKbn		'出力時間区分 O:ｵｰﾀﾞｰ,S:精算
Dim xBumonJoin  'ﾒﾆｭｰ部門(JOIN句)
Dim xBumonField 'ﾒﾆｭｰ部門CD
Dim xBumonGroup 'ﾒﾆｭｰ部門(GROUP BY句)
Dim xFTime      'FROMTIME
Dim xTTime      'TOTIME
Dim xstrItemKigyoCD_L	'企業CDL
Dim xstrItemKigyoNM_L	'企業名称L
Dim xstrItemKigyoDisp_R '企業名称R
Dim xstrJoinSql			'帳票表示設定情報取得用の結合SQL
Dim xstrItemTenpoNM		'表示項目名_店舗名称

On Error Resume Next

	afCreateWKTbl = false	'戻値初期化
	if agstrPrevTime ="0" then
		'出力時間区分 S:精算
		xPrvKbn = "S"
	else
		'出力時間区分 O:ｵｰﾀﾞｰ
		xPrvKbn = "O"
	end if
	'検索条件によって使用ﾌｧｲﾙを変更する
	if agintJyoken = "3" then
		xTblNm = "A_日別時間別ﾒﾆｭｰF"
		xUriTblNm = "A_日別売上F"
		xFldNm = "売上日"
	else
		xTblNm = "A_月別時間別ﾒﾆｭｰF"
		xUriTblNm = "A_月別売上F"
		xFldNm = "売上年月"
	end if
	
	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(aglngKigyoCd, apstrTenpoCd, apstrKigyoKbn, xTblNm, "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'エラー
		apintError = 99
		Call csOutputLogTxt(err.number, "asWkCreate(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error","gar380")
		Exit Function
	End If
	
	select case agintSort
	case 1
		xFieldRate = xPrvKbn & "売価金額"
	case 2
		xFieldRate = xPrvKbn & "数量"
	case else
		xFieldRate = xPrvKbn & "売価金額 - " & xPrvKbn & "原価金額"
	end select 
	
	if agintPrevTani = "2" then
	'ﾒﾆｭｰ部門別
		xBumonField = "," & xTblNm & ".ﾒﾆｭｰ部門CD," & xTblNm & ".ﾒﾆｭｰ部門名称"
		xBumonField = xBumonField & "," & xTblNm & ".ﾒﾆｭｰｸﾞﾙｰﾌﾟCD," & xTblNm & ".ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
		xBumonJoin = " AND " & xTblNm & ".ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = WK_合計.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD "
		xBumonJoin = xBumonJoin & " AND " & xTblNm & ".ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 = WK_合計.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 "
		xBumonJoin = xBumonJoin & " AND " & xTblNm & ".ﾒﾆｭｰ部門CD = WK_合計.ﾒﾆｭｰ部門CD "
		xBumonJoin = xBumonJoin & " AND " & xTblNm & ".ﾒﾆｭｰ部門名称 = WK_合計.ﾒﾆｭｰ部門名称 "
	end if
	
	xSql = "INSERT INTO SVA_時間帯別ABC分析 ("
	xSql = xSql & " SESSIONID"
	xSql = xSql & ",作成日時"
	xSql = xSql & ",企業CD"
	xSql = xSql & ",企業CDL"
	xSql = xSql & ",企業名称L"
	xSql = xSql & ",曜日区分"
	xSql = xSql & ",天候"
	xSql = xSql & ",時間帯CD"
	xSql = xSql & ",時間帯名称"
	xSql = xSql & ",上位CD"
	xSql = xSql & ",上位名称"
	xSql = xSql & ",店舗CD"
	xSql = xSql & ",店舗名称"
	xSql = xSql & ",ｸﾞﾙｰﾌﾟKey"
	xSql = xSql & ",ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xSql = xSql & ",ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xSql = xSql & ",ﾒﾆｭｰ部門CD"
	xSql = xSql & ",ﾒﾆｭｰ部門名称"
	xSql = xSql & ",ﾒﾆｭｰCD"
	xSql = xSql & ",ﾒﾆｭｰ名称"
	xSql = xSql & ",原価率"
	xSql = xSql & ",数量"
	xSql = xSql & ",売価"
	xSql = xSql & ",売価金額"
	xSql = xSql & ",原価"
	xSql = xSql & ",原価金額"
	xSql = xSql & ",粗利"
	xSql = xSql & ",対比項目"
'	xSql = xSql & ",合計)"
	xSql = xSql & ",合計"
	xSql = xSql & ",RANKA"
	xSql = xSql & ",RANKB"
	xSql = xSql & ",構成比"
	xSql = xSql & ",累計比"
	xSql = xSql & ",ランク"
	xSql = xSql & ",企業名称R"
	xSql = xSql & ",順位"
	xSql = xSql & ")"

'	xSql = xSql & " SELECT "
	xSql = xSql & " SELECT DISTINCT "
	xSql = xSql & " '" & apstrSessionID & "'"
	xSql = xSql & ",'" & apstrSystemDate & "'"
'	xSql = xSql & "," & aglngKigyoCd
	xSql = xSql & "," & apstrSelKigyoCd
	xSql = xSql & "," & xstrItemKigyoCD_L & " AS 企業CDL"	'企業CDL
	xSql = xSql & "," & xstrItemKigyoNM_L & " AS 企業名称L"	'企業名称L

	'曜日区分,天候(日指定で1日のときは天候と曜日区分を取得)
	if agintCyouHyo="1" and agintJyoken = "3" and agstrDateF = agstrDateT then
		xField = ",A_日別売上F.曜日区分"
		xField = xField & ",A_日別売上F.天候"
		xSql = xSql & xField
		xGroup = xGroup & xField
	else
		xSql = xSql & ",0"
		xSql = xSql & ",0"
	end if
	if agintTimeKbn = "1" then
		xSql = xSql & ",M_時間帯.出力順"
		xSql = xSql & ",M_時間帯.時間帯名称 + '(' + RIGHT('00' + CONVERT(varchar,M_時間帯.開始時間),2) + ':' + RIGHT('00' + CONVERT(varchar,M_時間帯.開始分),2) + ' ～ ' + RIGHT('00' + CONVERT(varchar,M_時間帯.終了時間),2) + ':' + RIGHT('00' + CONVERT(varchar,M_時間帯.終了分),2) + ')'"
		xGroup = xGroup & ",M_時間帯.出力順,M_時間帯.時間帯名称,M_時間帯.開始時間,M_時間帯.開始分,M_時間帯.終了時間,M_時間帯.終了分"
	else
		if cint(Request("selFHour"))>=24 then
			xFTime = right("00" & cint(Request("selFHour"))-24,2) & ":" & Request("selFMin")
		else
			xFTime = Request("selFHour") & ":" & Request("selFMin")
		end if
		if cint(Request("selTHour"))>=24 then
			xTTime = right("00" & cint(Request("selTHour"))-24,2) & ":" & Request("selTMin")
		else
			xTTime = Request("selTHour") & ":" & Request("selTMin")
		end if
		xSql = xSql & ",0"
		xSql = xSql & ",'(" & xFTime & " ～ " & xTTime & ")'"
	end if
	'上位CD・名称
	select case cstr(agintPreKbn)
	case "1"	'地区
		xField = ",M_店舗.地区CD"
		xField = xField & ",M_地区.地区名称"
		xField = xField & "," & xTblNm & ".店舗CD"
'		xField = xField & ",M_店舗.店舗名称"
		xField = xField & "," & xstrItemTenpoNM
		xSql = xSql & xField
'		if Left(agintCD,8) <> "NOSELECT" then
''			xWhere = " AND M_店舗.地区CD = " & agintCD
'			xWhere = " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+"
'			xWhere = xWhere & "RIGHT('000' + CONVERT(VARCHAR,M_店舗.地区CD),4)) IN (" & agintCD & ")"
'		end if
'		xJoin = " LEFT JOIN M_店舗 "
		xJoin = " INNER JOIN M_店舗 "
		xJoin = xJoin & "  ON " & xTblNm & ".企業CD = M_店舗.企業CD"
		xJoin = xJoin & " AND " & xTblNm & ".店舗CD = M_店舗.店舗CD"
		If CLng(apGyotai)<>0 Then
			if cint(agintCyouHyo)=2 and cint(agintPreKbn)=1 then '地区計のとき
				xJoin = xJoin & " AND M_店舗.地区CD =" & apGyotai
				xWhere = " AND M_店舗.地区CD =" & apGyotai
			else
				xJoin = xJoin & " AND M_店舗.業態CD =" & apGyotai
				xWhere = " AND M_店舗.業態CD =" & apGyotai
			end if
			If Right(Trim(CStr(SESSION("PROCID"))), 1)="0" Then
				If Left(agintCD,8) <> "NOSELECT" Then
					xJoin = xJoin & " AND M_店舗.地区CD =" & agintCD
					xWhere = xWhere & " AND CONVERT(NUMERIC,RIGHT('000' + CONVERT(VARCHAR,M_店舗.地区CD),4)) IN (" & agintCD & ")"
				End If
			Else	'FCｼﾞｰ機能・SVR機能
				If Left(agintCD,8) <> "NOSELECT" Then
					xJoin = xJoin & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+"
					xJoin = xJoin & "RIGHT('000' + CONVERT(VARCHAR,M_店舗.地区CD),4)) IN (" & agintCD & ")"
					xWhere = " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+"
					xWhere = xWhere & "RIGHT('000' + CONVERT(VARCHAR,M_店舗.地区CD),4)) IN (" & agintCD & ")"
				End If
			End If
		Else
			xJoin = xJoin & " AND Not M_店舗.業態CD IN (SELECT 業態CD FROM M_売上業態基本 WHERE 企業CD=" & apstrSelKigyoCd & ")"
			xWhere = " AND Not M_店舗.業態CD IN (SELECT 業態CD FROM M_売上業態基本 WHERE 企業CD=" & apstrSelKigyoCd & ")"
'			If CInt(agintCyouHyo)=1 And CInt(agintPreKbn)=1 Then '地区明細のとき
				If Right(Trim(CStr(SESSION("PROCID"))), 1)="0" Then
					If Left(agintCD,8) <> "NOSELECT" Then
						xJoin = xJoin & " AND M_店舗.地区CD =" & agintCD
						xWhere = xWhere & " AND CONVERT(NUMERIC,RIGHT('000' + CONVERT(VARCHAR,M_店舗.地区CD),4)) IN (" & agintCD & ")"
					End If
				Else	'FCｼﾞｰ機能・SVR機能
					If Left(agintCD,8) <> "NOSELECT" Then
						xJoin = xJoin & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+"
						xJoin = xJoin & "RIGHT('000' + CONVERT(VARCHAR,M_店舗.地区CD),4)) IN (" & agintCD & ")"
						xWhere = " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+"
						xWhere = xWhere & "RIGHT('000' + CONVERT(VARCHAR,M_店舗.地区CD),4)) IN (" & agintCD & ")"
					End If
				End If
'			End If
		End If
		'出力対象店舗を条件に設定
		If Right(Trim(CStr(SESSION("PROCID"))), 1)="0" Then
			'通常機能
			xJoin = xJoin & " AND CONVERT(NUMERIC,RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4)) IN (" & apstrReqSelTenpoCSV & ")"
			xWhere = xWhere & " AND CONVERT(NUMERIC,RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4)) IN (" & apstrReqSelTenpoCSV & ")"
		Else
			'FCｼﾞｰ・SVR
			xJoin = xJoin & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4)) IN (" & apstrReqSelTenpoCSV & ")"
			xWhere = xWhere & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4)) IN (" & apstrReqSelTenpoCSV & ")"
		End If

		xJoin = xJoin & " LEFT JOIN M_地区 "
		xJoin = xJoin & "  ON M_店舗.企業CD = M_地区.企業CD"
		xJoin = xJoin & " AND M_店舗.地区CD = M_地区.地区CD"
		xJoin = xJoin & " LEFT JOIN (SELECT SUM(" & xFieldRate & ") AS 構成比項目, " & xTblNm & ".企業CD,店舗CD "
		if agintTimeKbn = "1" then
			xJoin = xJoin & " ,M_時間帯.出力順"
			xJoin = xJoin & xBumonField
			xJoin = xJoin & " FROM " & xTblNm 
			xJoin = xJoin & " INNER JOIN M_時間帯 "
			xJoin = xJoin & " ON M_時間帯.企業CD = " & xTblNm & ".企業CD "
			xJoin = xJoin & " AND CASE WHEN 売上時 + 売上分 / 60 <= " & agstrStartTime & " THEN 売上時 + 売上分 / 60 + 24 ELSE 売上時 + 売上分 / 60 END >= M_時間帯.開始時間 + M_時間帯.開始分 / 60"   
			xJoin = xJoin & " AND CASE WHEN 売上時 + 売上分 / 60 <= " & agstrStartTime & " THEN 売上時 + 売上分 / 60 + 24 ELSE 売上時 + 売上分 / 60 END "
			xJoin = xJoin & " < CASE WHEN M_時間帯.終了時間 + M_時間帯.終了分 / 60 <= " & agstrStartTime & " THEN M_時間帯.終了時間 + M_時間帯.終了分 / 60 + 24 ELSE M_時間帯.終了時間 + M_時間帯.終了分 / 60 END "
			if agstrselTimeTbl <> "NOSELECT" then
				xJoin = xJoin & " AND M_時間帯.出力順 = " & agstrselTimeTbl
			end if  
			xJoin = xJoin & " WHERE " & xTblNm & "." & xFldNm & " BETWEEN '" & agstrDateF & "' AND '" & agstrDateT & "'"
'			xJoin = xJoin & " AND " & xTblNm & ".企業CD = " & aglngKigyoCd
			xJoin = xJoin & " AND " & xTblNm & ".企業CD = " & apstrSelKigyoCd
			xJoin = xJoin & " GROUP BY " & xTblNm & ".企業CD,店舗CD,M_時間帯.出力順"
			xJoin = xJoin & xBumonField & ") WK_合計"
			xJoin = xJoin & " ON " & xTblNm & ".企業CD = WK_合計.企業CD " 
			xJoin = xJoin & " AND " & xTblNm & ".店舗CD = WK_合計.店舗CD " 
			xJoin = xJoin & " AND M_時間帯.出力順 = WK_合計.出力順 " 
			xJoin = xJoin & xBumonJoin
		else  
			xJoin = xJoin & xBumonField
			xJoin = xJoin & " FROM " & xTblNm 
			xJoin = xJoin & " WHERE " & xTblNm & "." & xFldNm & " BETWEEN '" & agstrDateF & "' AND '" & agstrDateT & "'"
'			xJoin = xJoin & " AND " & xTblNm & ".企業CD = " & aglngKigyoCd
			xJoin = xJoin & " AND " & xTblNm & ".企業CD = " & apstrSelKigyoCd
			xJoin = xJoin & " AND CASE WHEN 売上時 + 売上分 / 60 <= " & agstrStartTime & " THEN 売上時 + 売上分 / 60 + 24 ELSE 売上時 + 売上分 / 60 END BETWEEN " & agstrFromTime & " AND " & agstrToTime
			xJoin = xJoin & " GROUP BY " & xTblNm & ".企業CD,店舗CD"
			xJoin = xJoin & xBumonField & ") WK_合計"
			xJoin = xJoin & " ON " & xTblNm & ".企業CD = WK_合計.企業CD " 
			xJoin = xJoin & " AND " & xTblNm & ".店舗CD = WK_合計.店舗CD " 
			xJoin = xJoin & xBumonJoin
		end if
		xGroup = xGroup & xField
	case "2"	'業態	
		xField = ",M_店舗.業態CD"
		xField = xField & ",M_業態.業態名称"
		xField = xField & "," & xTblNm & ".店舗CD"
'		xField = xField & ",M_店舗.店舗名称"
		xField = xField & "," & xstrItemTenpoNM
		xSql = xSql & xField
'		if agintCD <> "NOSELECT" then
''			xWhere = " AND M_店舗.業態CD = " & agintCD
'			xWhere = " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+"
'			xWhere = xWhere & "RIGHT('000' + CONVERT(VARCHAR,M_店舗.業態CD),4)) IN (" & agintCD  & ")"
'		end if
'		xJoin = " LEFT JOIN M_店舗 "
		xJoin = " INNER JOIN M_店舗 "
		xJoin = xJoin & "  ON " & xTblNm & ".企業CD = M_店舗.企業CD"
		xJoin = xJoin & " AND " & xTblNm & ".店舗CD = M_店舗.店舗CD"
		If CLng(apGyotai)<>0 Then
			xJoin = xJoin & " AND M_店舗.業態CD =" & apGyotai
			xWhere = " AND M_店舗.業態CD =" & apGyotai
		Else
			xJoin = xJoin & " AND Not M_店舗.業態CD IN (SELECT 業態CD FROM M_売上業態基本 WHERE 企業CD=" & apstrSelKigyoCd & ")"
			xWhere = " AND Not M_店舗.業態CD IN (SELECT 業態CD FROM M_売上業態基本 WHERE 企業CD=" & apstrSelKigyoCd & ")"
		End If
		'出力対象店舗を条件に設定
		If Right(Trim(CStr(SESSION("PROCID"))), 1)="0" Then
			'通常機能
			xJoin = xJoin & " AND CONVERT(NUMERIC,RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4)) IN (" & apstrReqSelTenpoCSV & ")"
			xWhere = xWhere & " AND CONVERT(NUMERIC,RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4)) IN (" & apstrReqSelTenpoCSV & ")"
		Else
			'FCｼﾞｰ・SVR
			xJoin = xJoin & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4)) IN (" & apstrReqSelTenpoCSV & ")"
			xWhere = xWhere & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4)) IN (" & apstrReqSelTenpoCSV & ")"
		End If

		xJoin = xJoin & " LEFT JOIN M_業態 "
		xJoin = xJoin & "  ON M_店舗.企業CD = M_業態.企業CD"
		xJoin = xJoin & " AND M_店舗.業態CD = M_業態.業態CD"
		xJoin = xJoin & " LEFT JOIN (SELECT SUM(" & xFieldRate & ") AS 構成比項目," & xTblNm & ".企業CD,店舗CD "
		if agintTimeKbn = "1" then
			xJoin = xJoin & " ,M_時間帯.出力順"
			xJoin = xJoin & xBumonField
			xJoin = xJoin & " FROM " & xTblNm 
			xJoin = xJoin & " INNER JOIN M_時間帯 "
			xJoin = xJoin & " ON M_時間帯.企業CD = " & xTblNm & ".企業CD "
			xJoin = xJoin & " AND CASE WHEN 売上時 + 売上分 / 60 <= " & agstrStartTime & " THEN 売上時 + 売上分 / 60 + 24 ELSE 売上時 + 売上分 / 60 END >= M_時間帯.開始時間 + M_時間帯.開始分 / 60"   
			xJoin = xJoin & " AND CASE WHEN 売上時 + 売上分 / 60 <= " & agstrStartTime & " THEN 売上時 + 売上分 / 60 + 24 ELSE 売上時 + 売上分 / 60 END "
			xJoin = xJoin & " < CASE WHEN M_時間帯.終了時間 + M_時間帯.終了分 / 60 <= " & agstrStartTime & " THEN M_時間帯.終了時間 + M_時間帯.終了分 / 60 + 24 ELSE M_時間帯.終了時間 + M_時間帯.終了分 / 60 END "
			if agstrselTimeTbl <> "NOSELECT" then
				xJoin = xJoin & " AND M_時間帯.出力順 = " & agstrselTimeTbl
			end if  
			xJoin = xJoin & " WHERE " & xTblNm & "." & xFldNm & " BETWEEN '" & agstrDateF & "' AND '" & agstrDateT & "'"
'			xJoin = xJoin & " AND " & xTblNm & ".企業CD = " & aglngKigyoCd
			xJoin = xJoin & " AND " & xTblNm & ".企業CD = " & apstrSelKigyoCd
			xJoin = xJoin & " GROUP BY " & xTblNm & ".企業CD,店舗CD,M_時間帯.出力順"
			xJoin = xJoin & xBumonField & ") WK_合計"
			xJoin = xJoin & " ON " & xTblNm & ".企業CD = WK_合計.企業CD " 
			xJoin = xJoin & " AND " & xTblNm & ".店舗CD = WK_合計.店舗CD " 
			xJoin = xJoin & " AND M_時間帯.出力順 = WK_合計.出力順 " 
			xJoin = xJoin & xBumonJoin
		else  
			xJoin = xJoin & xBumonField
			xJoin = xJoin & " FROM " & xTblNm 
			xJoin = xJoin & " WHERE " & xTblNm & "." & xFldNm & " BETWEEN '" & agstrDateF & "' AND '" & agstrDateT & "'"
'			xJoin = xJoin & " AND " & xTblNm & ".企業CD = " & aglngKigyoCd
			xJoin = xJoin & " AND " & xTblNm & ".企業CD = " & apstrSelKigyoCd
			xJoin = xJoin & " AND CASE WHEN 売上時 + 売上分 / 60 <= " & agstrStartTime & " THEN 売上時 + 売上分 / 60 + 24 ELSE 売上時 + 売上分 / 60 END BETWEEN " & agstrFromTime & " AND " & agstrToTime
			xJoin = xJoin & " GROUP BY " & xTblNm & ".企業CD,店舗CD"
			xJoin = xJoin & xBumonField & ") WK_合計"
			xJoin = xJoin & " ON " & xTblNm & ".企業CD = WK_合計.企業CD " 
			xJoin = xJoin & " AND " & xTblNm & ".店舗CD = WK_合計.店舗CD " 
			xJoin = xJoin & xBumonJoin
		end if
		xGroup = xGroup & xField
	case "3"	'店舗
		xField = ",0"
		xField = xField & ",''"
		xField = xField & "," & xTblNm & ".店舗CD"
'		xField = xField & ",M_店舗.店舗名称"
		xField = xField & "," & xstrItemTenpoNM
		xSql = xSql & xField
'		if agstrselTenpo <> "0" then
'			xWhere = " AND " & xTblNm & ".店舗CD IN (" & agstrselTenpo & ")"
'		end if
'		xJoin = " LEFT JOIN M_店舗 "
		xJoin = " INNER JOIN M_店舗 "
		xJoin = xJoin & "  ON " & xTblNm & ".企業CD = M_店舗.企業CD"
		xJoin = xJoin & " AND " & xTblNm & ".店舗CD = M_店舗.店舗CD"
		If CLng(apGyotai)<>0 Then
			xJoin = xJoin & " AND M_店舗.業態CD =" & apGyotai
			xWhere = " AND M_店舗.業態CD =" & apGyotai
		Else
			xJoin = xJoin & " AND Not M_店舗.業態CD IN (SELECT 業態CD FROM M_売上業態基本 WHERE 企業CD=" & apstrSelKigyoCd & ")"
			xWhere = " AND Not M_店舗.業態CD IN (SELECT 業態CD FROM M_売上業態基本 WHERE 企業CD=" & apstrSelKigyoCd & ")"
		End If
		If Right(Trim(CStr(SESSION("PROCID"))), 1)="0" Then
			If left(agstrselTenpo,8)<>"0" Then
				xWhere = xWhere & " AND CONVERT(NUMERIC,RIGHT('000' + CONVERT(VARCHAR,"
				xWhere = xWhere & xTblNm & ".店舗CD),4)) IN (" & agstrselTenpo & ")"
			End If
		Else	'FCｼﾞｰ機能・SVR機能
			If left(agstrselTenpo,8)<>"NOSELECT" Then
				xWhere = xWhere & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR," & xTblNm & ".企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,"
				xWhere = xWhere & xTblNm & ".店舗CD),4)) IN (" & agstrselTenpo & ")"
			End If
		End If
		'出力対象店舗を条件に設定
		If Right(Trim(CStr(SESSION("PROCID"))), 1)="0" Then
			'通常機能
			xJoin = xJoin & " AND CONVERT(NUMERIC,RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4)) IN (" & apstrReqSelTenpoCSV & ")"
			xWhere = xWhere & " AND CONVERT(NUMERIC,RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4)) IN (" & apstrReqSelTenpoCSV & ")"
		Else
			'FCｼﾞｰ・SVR
			xJoin = xJoin & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4)) IN (" & apstrReqSelTenpoCSV & ")"
			xWhere = xWhere & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4)) IN (" & apstrReqSelTenpoCSV & ")"
		End If

		xJoin = xJoin & " LEFT JOIN (SELECT SUM(" & xFieldRate & ") AS 構成比項目," & xTblNm & ".企業CD,店舗CD "
		if agintTimeKbn = "1" then
			xJoin = xJoin & " ,M_時間帯.出力順"
			xJoin = xJoin & xBumonField
			xJoin = xJoin & " FROM " & xTblNm 
			xJoin = xJoin & " INNER JOIN M_時間帯 "
			xJoin = xJoin & " ON M_時間帯.企業CD = " & xTblNm & ".企業CD "
			xJoin = xJoin & " AND CASE WHEN 売上時 + 売上分 / 60 <= " & agstrStartTime & " THEN 売上時 + 売上分 / 60 + 24 ELSE 売上時 + 売上分 / 60 END >= M_時間帯.開始時間 + M_時間帯.開始分 / 60"   
			xJoin = xJoin & " AND CASE WHEN 売上時 + 売上分 / 60 <= " & agstrStartTime & " THEN 売上時 + 売上分 / 60 + 24 ELSE 売上時 + 売上分 / 60 END "
			xJoin = xJoin & " < CASE WHEN M_時間帯.終了時間 + M_時間帯.終了分 / 60 <= " & agstrStartTime & " THEN M_時間帯.終了時間 + M_時間帯.終了分 / 60 + 24 ELSE M_時間帯.終了時間 + M_時間帯.終了分 / 60 END "
			if agstrselTimeTbl <> "NOSELECT" then
				xJoin = xJoin & " AND M_時間帯.出力順 = " & agstrselTimeTbl
			end if  
			xJoin = xJoin & " WHERE " & xTblNm & "." & xFldNm & " BETWEEN '" & agstrDateF & "' AND '" & agstrDateT & "'"
'			xJoin = xJoin & " AND " & xTblNm & ".企業CD = " & aglngKigyoCd
			xJoin = xJoin & " AND " & xTblNm & ".企業CD = " & apstrSelKigyoCd
			xJoin = xJoin & " GROUP BY " & xTblNm & ".企業CD,店舗CD,M_時間帯.出力順"
			xJoin = xJoin & xBumonField & ") WK_合計"
			xJoin = xJoin & " ON " & xTblNm & ".企業CD = WK_合計.企業CD " 
			xJoin = xJoin & " AND " & xTblNm & ".店舗CD = WK_合計.店舗CD " 
			xJoin = xJoin & " AND M_時間帯.出力順 = WK_合計.出力順 " 
			xJoin = xJoin & xBumonJoin
		else  
			xJoin = xJoin & xBumonField
			xJoin = xJoin & " FROM " & xTblNm 
			xJoin = xJoin & " WHERE " & xTblNm & "." & xFldNm & " BETWEEN '" & agstrDateF & "' AND '" & agstrDateT & "'"
'			xJoin = xJoin & " AND " & xTblNm & ".企業CD = " & aglngKigyoCd
			xJoin = xJoin & " AND " & xTblNm & ".企業CD = " & apstrSelKigyoCd
			xJoin = xJoin & " AND CASE WHEN 売上時 + 売上分 / 60 <= " & agstrStartTime & " THEN 売上時 + 売上分 / 60 + 24 ELSE 売上時 + 売上分 / 60 END BETWEEN " & agstrFromTime & " AND " & agstrToTime
			xJoin = xJoin & " GROUP BY " & xTblNm & ".企業CD,店舗CD"
			xJoin = xJoin & xBumonField & ") WK_合計"
			xJoin = xJoin & " ON " & xTblNm & ".企業CD = WK_合計.企業CD " 
			xJoin = xJoin & " AND " & xTblNm & ".店舗CD = WK_合計.店舗CD " 
			xJoin = xJoin & xBumonJoin
		end if
		xGroup = xGroup & "," & xTblNm & ".店舗CD"
		xGroup = xGroup & ",M_店舗.店舗名称"
	case else	'総合計
		xSql = xSql & ",0"
		xSql = xSql & ",''"
		xSql = xSql & ",0"
		xSql = xSql & ",''"
		xJoin = " INNER JOIN M_店舗 "
		xJoin = xJoin & "  ON " & xTblNm & ".企業CD = M_店舗.企業CD"
		xJoin = xJoin & " AND " & xTblNm & ".店舗CD = M_店舗.店舗CD"
		'出力対象店舗を条件に設定
		If Right(Trim(CStr(SESSION("PROCID"))), 1)="0" Then
			'通常機能
			xJoin = xJoin & " AND CONVERT(NUMERIC,RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4)) IN (" & apstrReqSelTenpoCSV & ")"
			xWhere = xWhere & " AND CONVERT(NUMERIC,RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4)) IN (" & apstrReqSelTenpoCSV & ")"
		Else
			'FCｼﾞｰ・SVR
			xJoin = xJoin & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4)) IN (" & apstrReqSelTenpoCSV & ")"
			xWhere = xWhere & " AND CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4)) IN (" & apstrReqSelTenpoCSV & ")"
		End If
		xJoin = xJoin & " LEFT JOIN (SELECT SUM(" & xFieldRate & ") AS 構成比項目," & xTblNm & ".企業CD "
		if agintTimeKbn = "1" then
			xJoin = xJoin & " ,M_時間帯.出力順"
			xJoin = xJoin & xBumonField
			xJoin = xJoin & " FROM " & xTblNm 
			xJoin = xJoin & " INNER JOIN M_時間帯 "
			xJoin = xJoin & " ON M_時間帯.企業CD = " & xTblNm & ".企業CD "
			xJoin = xJoin & " AND CASE WHEN 売上時 + 売上分 / 60 <= " & agstrStartTime & " THEN 売上時 + 売上分 / 60 + 24 ELSE 売上時 + 売上分 / 60 END >= M_時間帯.開始時間 + M_時間帯.開始分 / 60"   
			xJoin = xJoin & " AND CASE WHEN 売上時 + 売上分 / 60 <= " & agstrStartTime & " THEN 売上時 + 売上分 / 60 + 24 ELSE 売上時 + 売上分 / 60 END "
			xJoin = xJoin & " < CASE WHEN M_時間帯.終了時間 + M_時間帯.終了分 / 60 <= " & agstrStartTime & " THEN M_時間帯.終了時間 + M_時間帯.終了分 / 60 + 24 ELSE M_時間帯.終了時間 + M_時間帯.終了分 / 60 END "
			if agstrselTimeTbl <> "NOSELECT" then
				xJoin = xJoin & " AND M_時間帯.出力順 = " & agstrselTimeTbl
			end if  
			xJoin = xJoin & " WHERE " & xTblNm & "." & xFldNm & " BETWEEN '" & agstrDateF & "' AND '" & agstrDateT & "'"
'			xJoin = xJoin & " AND " & xTblNm & ".企業CD = " & aglngKigyoCd
			if Request("selKigyoList")<>"0" then
				xJoin = xJoin & " AND " & xTblNm & ".企業CD = " & Request("selKigyoList")
			else
				xJoin = xJoin & " AND " & xTblNm & ".企業CD = " & apstrSelKigyoCd
			end if
			xJoin = xJoin & " GROUP BY " & xTblNm & ".企業CD,M_時間帯.出力順"
			xJoin = xJoin & xBumonField & ") WK_合計"
			xJoin = xJoin & " ON " & xTblNm & ".企業CD = WK_合計.企業CD " 
			xJoin = xJoin & " AND M_時間帯.出力順 = WK_合計.出力順 " 
			xJoin = xJoin & xBumonJoin
		else  
			xJoin = xJoin & xBumonField
			xJoin = xJoin & " FROM " & xTblNm 
			xJoin = xJoin & " WHERE " & xTblNm & "." & xFldNm & " BETWEEN '" & agstrDateF & "' AND '" & agstrDateT & "'"
'			xJoin = xJoin & " AND " & xTblNm & ".企業CD = " & aglngKigyoCd
			if Request("selKigyoList")<>"0" then
				xJoin = xJoin & " AND " & xTblNm & ".企業CD = " & Request("selKigyoList")
			else
				xJoin = xJoin & " AND " & xTblNm & ".企業CD = " & apstrSelKigyoCd
			end if
			xJoin = xJoin & " AND CASE WHEN 売上時 + 売上分 / 60 <= " & agstrStartTime & " THEN 売上時 + 売上分 / 60 + 24 ELSE 売上時 + 売上分 / 60 END BETWEEN " & agstrFromTime & " AND " & agstrToTime
			xJoin = xJoin & " GROUP BY " & xTblNm & ".企業CD"
			xJoin = xJoin & xBumonField & ") WK_合計"
			xJoin = xJoin & " ON " & xTblNm & ".企業CD = WK_合計.企業CD " 
			xJoin = xJoin & xBumonJoin
		end if
	end select
	if agintPrevTani = "2" then
		xSql = xSql & ",CONVERT(varchar," & xTblNm & ".ﾒﾆｭｰ部門CD)+" & xTblNm & ".ﾒﾆｭｰ部門名称+CONVERT(varchar," & xTblNm & ".ﾒﾆｭｰｸﾞﾙｰﾌﾟCD)+" & xTblNm & ".ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	else
		xSql = xSql & ",''"
	end if
	xSql = xSql & "," & xTblNm & ".ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	xSql = xSql & "," & xTblNm & ".ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
	xSql = xSql & "," & xTblNm & ".ﾒﾆｭｰ部門CD"
	xSql = xSql & "," & xTblNm & ".ﾒﾆｭｰ部門名称"
	xSql = xSql & "," & xTblNm & ".ﾒﾆｭｰCD"
	xSql = xSql & "," & xTblNm & ".ﾒﾆｭｰ名称"
'	xSql = xSql & ",CASE WHEN SUM(" & xTblNm & "." & xPrvKbn & "売価金額) = 0 THEN 0 ELSE SUM(" & xTblNm & "." & xPrvKbn & "原価金額) / SUM(" & xTblNm & "." & xPrvKbn & "売価金額) * 100 END"
'	xSql = xSql & ",SUM(" & xTblNm & "." & xPrvKbn & "数量)"
'	xSql = xSql & ",SUM(" & xTblNm & ".売価)"
'	xSql = xSql & ",SUM(" & xTblNm & "." & xPrvKbn & "売価金額)"
'	xSql = xSql & ",SUM(" & xTblNm & ".原価)"
'	xSql = xSql & ",SUM(" & xTblNm & "." & xPrvKbn & "原価金額)"
'	xSql = xSql & ",SUM(" & xTblNm & "." & xPrvKbn & "売価金額 - " & xTblNm & "." & xPrvKbn & "原価金額)"	'粗利
'	xSql = xSql & ",SUM(" & xTblNm & "." & xFieldRate & ")"
 	xSql = xSql & ",WK_数量.原価率"
 	xSql = xSql & ",WK_数量.数量"
 	xSql = xSql & ",WK_数量.売価"
 	xSql = xSql & ",WK_数量.売価金額"
 	xSql = xSql & ",WK_数量.原価"
 	xSql = xSql & ",WK_数量.原価金額"
 	xSql = xSql & ",WK_数量.粗利"
 	xSql = xSql & ",WK_数量.対比項目"
	xSql = xSql & ",WK_合計.構成比項目"
	xSql = xSql & "," & apRankA
	xSql = xSql & "," & apRankB
	xSql = xSql & ",0,0,''"
	xSql = xSql & "," & xstrItemKigyoDisp_R & " AS 企業名称R"	'企業名称R
	xSql = xSql & ",0 AS 順位"			'順位
	
	xSql = xSql & " FROM " & xTblNm 
	xSql = xSql & " LEFT JOIN " & xUriTblNm 
	xSql = xSql & " ON " & xTblNm & ".企業CD = " & xUriTblNm & ".企業CD " 
	xSql = xSql & " AND " & xTblNm & ".店舗CD = " & xUriTblNm & ".店舗CD " 
	xSql = xSql & " AND " & xTblNm & "." & xFldNm & " = " & xUriTblNm & "." & xFldNm
	
	if agintTimeKbn = "1" then
		xSql = xSql & " INNER JOIN M_時間帯 "
		xSql = xSql & " ON M_時間帯.企業CD = " & xTblNm & ".企業CD "
		xSql = xSql & " AND CASE WHEN 売上時 + 売上分 / 60 <= " & agstrStartTime & " THEN 売上時 + 売上分 / 60 + 24 ELSE 売上時 + 売上分 / 60 END >= M_時間帯.開始時間 + M_時間帯.開始分 / 60"   
		xSql = xSql & " AND CASE WHEN 売上時 + 売上分 / 60 <= " & agstrStartTime & " THEN 売上時 + 売上分 / 60 + 24 ELSE 売上時 + 売上分 / 60 END "
		xSql = xSql & " < CASE WHEN M_時間帯.終了時間 + M_時間帯.終了分 / 60 <= " & agstrStartTime & " THEN M_時間帯.終了時間 + M_時間帯.終了分 / 60 + 24 ELSE M_時間帯.終了時間 + M_時間帯.終了分 / 60 END "
		if agstrselTimeTbl <> "NOSELECT" then
			xSql = xSql & " AND M_時間帯.出力順 = " & agstrselTimeTbl
		end if    
	end if
	'JOIN句
	xSql = xSql & xJoin
	'WK_数量のJOIN句
	xSql = xSql & "LEFT JOIN (SELECT CASE WHEN SUM(" & xTblNm & "." & xPrvKbn & "売価金額) = 0 THEN 0 ELSE SUM(" & xTblNm & "." & xPrvKbn & "原価金額) / SUM(" & xTblNm & "." & xPrvKbn & "売価金額) * 100 END AS 原価率"
	xSql = xSql & ",SUM(" & xTblNm & "." & xPrvKbn & "数量) AS 数量"
	xSql = xSql & ",SUM(" & xTblNm & ".売価) AS 売価"
	xSql = xSql & ",SUM(" & xTblNm & "." & xPrvKbn & "売価金額) AS 売価金額"
	xSql = xSql & ",SUM(" & xTblNm & ".原価) AS 原価"
	xSql = xSql & ",SUM(" & xTblNm & "." & xPrvKbn & "原価金額) AS 原価金額"
	xSql = xSql & ",SUM(" & xTblNm & "." & xPrvKbn & "売価金額 - " & xTblNm & "." & xPrvKbn & "原価金額) AS 粗利"
	xSql = xSql & ",SUM(" & xTblNm & "." & xFieldRate & ") AS 対比項目"
	if cstr(agintPreKbn)="4" then	'総合計
		xSql = xSql & "," & xTblNm & ".企業CD"
	else
		xSql = xSql & "," & xTblNm & ".企業CD,店舗CD"
	end if
	xSql = xSql & ",ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称,ﾒﾆｭｰCD,ﾒﾆｭｰ名称"
	if agintTimeKbn = "1" then
		xSql = xSql & " ,M_時間帯.出力順"
		xSql = xSql & " FROM " & xTblNm 
		xSql = xSql & " INNER JOIN M_時間帯 "
		xSql = xSql & " ON M_時間帯.企業CD = " & xTblNm & ".企業CD "
		xSql = xSql & " AND CASE WHEN 売上時 + 売上分 / 60 <= " & agstrStartTime & " THEN 売上時 + 売上分 / 60 + 24 ELSE 売上時 + 売上分 / 60 END >= M_時間帯.開始時間 + M_時間帯.開始分 / 60"   
		xSql = xSql & " AND CASE WHEN 売上時 + 売上分 / 60 <= " & agstrStartTime & " THEN 売上時 + 売上分 / 60 + 24 ELSE 売上時 + 売上分 / 60 END "
		xSql = xSql & " < CASE WHEN M_時間帯.終了時間 + M_時間帯.終了分 / 60 <= " & agstrStartTime & " THEN M_時間帯.終了時間 + M_時間帯.終了分 / 60 + 24 ELSE M_時間帯.終了時間 + M_時間帯.終了分 / 60 END "
		if agstrselTimeTbl <> "NOSELECT" then
			xSql = xSql & " AND M_時間帯.出力順 = " & agstrselTimeTbl
		end if  
		xSql = xSql & " WHERE " & xTblNm & "." & xFldNm & " BETWEEN '" & agstrDateF & "' AND '" & agstrDateT & "'"
		if cstr(agintPreKbn)="4" then	'総合計
			if Request("selKigyoList")<>"0" then	'企業選択あり
				xSql = xSql & " AND " & xTblNm & ".企業CD = " & Request("selKigyoList")
			else
				xSql = xSql & " AND " & xTblNm & ".企業CD = " & apstrSelKigyoCd
			end if
			xSql = xSql & " GROUP BY " & xTblNm & ".企業CD,M_時間帯.出力順"
		else
			xSql = xSql & " AND " & xTblNm & ".企業CD = " & apstrSelKigyoCd
			xSql = xSql & " GROUP BY " & xTblNm & ".企業CD,店舗CD,M_時間帯.出力順"
		end if
	else  
		xSql = xSql & " FROM " & xTblNm 
		xSql = xSql & " WHERE " & xTblNm & "." & xFldNm & " BETWEEN '" & agstrDateF & "' AND '" & agstrDateT & "'"
		if cstr(agintPreKbn)="4" then	'総合計
			if Request("selKigyoList")<>"0" then	'企業選択あり
				xSql = xSql & " AND " & xTblNm & ".企業CD = " & Request("selKigyoList")
			else
				xSql = xSql & " AND " & xTblNm & ".企業CD = " & apstrSelKigyoCd
			end if
			xSql = xSql & " AND CASE WHEN 売上時 + 売上分 / 60 <= " & agstrStartTime & " THEN 売上時 + 売上分 / 60 + 24 ELSE 売上時 + 売上分 / 60 END BETWEEN " & agstrFromTime & " AND " & agstrToTime
			xSql = xSql & " GROUP BY " & xTblNm & ".企業CD"
		else
			xSql = xSql & " AND " & xTblNm & ".企業CD = " & apstrSelKigyoCd
			xSql = xSql & " AND CASE WHEN 売上時 + 売上分 / 60 <= " & agstrStartTime & " THEN 売上時 + 売上分 / 60 + 24 ELSE 売上時 + 売上分 / 60 END BETWEEN " & agstrFromTime & " AND " & agstrToTime
			xSql = xSql & " GROUP BY " & xTblNm & ".企業CD,店舗CD"
		end if
	end if
	xSql = xSql & "           ,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称,ﾒﾆｭｰCD,ﾒﾆｭｰ名称"
	xSql = xSql & "  ) WK_数量 "
	xSql = xSql & " ON " & xTblNm & ".企業CD = WK_数量.企業CD " 
	if cstr(agintPreKbn)<>"4" then	'総合計以外
		xSql = xSql & " AND " & xTblNm & ".店舗CD = WK_数量.店舗CD " 
	end if
	xSql = xSql & " AND " & xTblNm & ".ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = WK_数量.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD "
	xSql = xSql & " AND " & xTblNm & ".ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 = WK_数量.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 "
	xSql = xSql & " AND " & xTblNm & ".ﾒﾆｭｰ部門CD = WK_数量.ﾒﾆｭｰ部門CD "
	xSql = xSql & " AND " & xTblNm & ".ﾒﾆｭｰ部門名称 = WK_数量.ﾒﾆｭｰ部門名称 "
	xSql = xSql & " AND " & xTblNm & ".ﾒﾆｭｰCD = WK_数量.ﾒﾆｭｰCD "
	xSql = xSql & " AND " & xTblNm & ".ﾒﾆｭｰ名称 = WK_数量.ﾒﾆｭｰ名称 "
	if agintTimeKbn = "1" then
		xSql = xSql & " AND M_時間帯.出力順 = WK_数量.出力順 " 
	end if
	'帳票設定用SQL
	xSql = xSql & xstrJoinSql
	xSql = xSql & " WHERE " & xTblNm & "." & xFldNm & " BETWEEN '" & agstrDateF & "' AND '" & agstrDateT & "'"
	If CInt(agintPreKbn)=4 Then
		if Request("selKigyoList")<>"0" then	'企業選択あり
			xSql = xSql & " AND " & xTblNm & ".企業CD = " & Request("selKigyoList")
		else
			xSql = xSql & " AND " & xTblNm & ".企業CD = " & apstrSelKigyoCd
		end if
	Else
		xSql = xSql & " AND " & xTblNm & ".企業CD = " & apstrSelKigyoCd
	End If
	xSql = xSql & xWhere
	if agintTimeKbn = "2" then
		xSql = xSql & " AND CASE WHEN 売上時 + 売上分 / 60 <= " & agstrStartTime & " THEN 売上時 + 売上分 / 60 + 24 ELSE 売上時 + 売上分 / 60 END BETWEEN " & agstrFromTime & " AND " & agstrToTime
	end if

'	xSql = xSql & " GROUP BY "
'	xSql = xSql & xTblNm & ".ﾒﾆｭｰｸﾞﾙｰﾌﾟCD," & xTblNm & ".ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称"
'	xSql = xSql & "," & xTblNm & ".ﾒﾆｭｰ部門CD," & xTblNm & ".ﾒﾆｭｰ部門名称"
'	xSql = xSql & "," & xTblNm & ".ﾒﾆｭｰCD," & xTblNm & ".ﾒﾆｭｰ名称,WK_合計.構成比項目"
'	xSql = xSql & xGroup

'	if Not(cfConnectDatabase) then
'		exit function
'	end if
	
'	Response.Write xSql
'	Response.End
	objConn.execute xSql,xRecCnt
	
	if err.number <> 0 then
		call csOutputLogTxt(err.number, "afCreateWKTbl(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar380")
		call asErrorHTML(99)
		exit function
'	elseif xRecCnt = 0 then
'		call asErrorHTML(SQL_DATA_NONE)
'		exit function
	end if
			
'	'ﾃﾞｰﾀﾍﾞｰｽｸﾛｰｽﾞ
'	call cfCloseDatabase
	
	If xRecCnt <> 0 Then
		'明細データあり
		apDataFlg=true
	End If
			
	afCreateWKTbl = true	'戻値設定
	
end function
%>

<%
function afWkUpdate()
'************************************************************************
'*  関数名　　: function afWkUpdate()
'*  版数　　　: 001
'*  機能概要　: SVA_時間帯別ABC分析の更新
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/03/15 Rev 10.3.15 SVF化対応 by 後藤
'*            : 2012/05/10 Rev 12.5.10 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
Dim xSql
Dim xResult
Dim xCnt
Dim xTemp
Dim xTempData()
	
	afWkUpdate = false
	
	xSql = "SELECT SESSIONID,作成日時,企業CD,時間帯CD,上位CD,店舗CD"								' 0～ 5列
	xSql = xSql & ",ｸﾞﾙｰﾌﾟKey,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称,ﾒﾆｭｰCD,ﾒﾆｭｰ名称"	' 6～12列
	xSql = xSql & ",数量,売価金額,原価金額,対比項目,合計,RANKA,RANKB"								'13～19列
	xSql = xSql & " FROM SVA_時間帯別ABC分析"
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & " AND 作成日時 = '" & apstrSystemDate & "'"
	xSql = xSql & " ORDER BY 企業CD,上位CD,店舗CD,時間帯CD"
	If agintPrevTani = "2" Then
		xSql = xSql & ",ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰ部門CD,ｸﾞﾙｰﾌﾟKey"
	End If
	Select Case CInt(agintSort) 
	Case 2		'数量順
		xSql = xSql & ",数量 DESC,売価金額 DESC,粗利 DESC,ﾒﾆｭｰCD ASC"
	Case 3		'粗利順
		xSql = xSql & ",粗利 DESC,数量 DESC,売価金額 DESC,ﾒﾆｭｰCD ASC"
	Case Else	'金額順
		xSql = xSql & ",売価金額 DESC,数量 DESC,粗利 DESC,ﾒﾆｭｰCD ASC"
	End Select
	
	xResult = cfMkArraySearchData(xSql,xCnt,xTempData,false)
	Select Case xResult
	Case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		Call asErrorHTML(SQL_DATA_NONE)
		Exit Function
	Case SQL_NG
	'Dbエラー時処理
		Call asErrorHTML(99)
		Call csOutputLogTxt(err.number, "afWkUpdate(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar380")
		Exit Function
	End Select
	
	Dim xTmpKigyoCd
	Dim xTmpTikuGyotaiCd
	Dim xTmpTenpoCd
	Dim xTmpBmnKey
	Dim xTmpJikantaiCd
	Dim xRuikei
	Dim xIdx
	Dim xJuni
	xTmpKigyoCd = 0
	xTmpTikuGyotaiCd = 0
	xTmpTenpoCd = 0
	xTmpBmnKey = 0
	xTmpJikantaiCd = 0
	xRuikei = 0
	xJuni = 0
	For xIdx=0 To xCnt-1
		Dim xBaika
		Dim xGenka
		Dim xKouseiRate
		Dim xRuikeiRate
		Dim xRankText
		If CLng(xTmpKigyoCd) <> CLng(xTempData(2,xIdx)) _
			OR CLng(xTmpTikuGyotaiCd) <> CLng(xTempData(4,xIdx)) _
			OR CLng(xTmpTenpoCd) <> CLng(xTempData(5,xIdx)) _
			OR xTmpBmnKey <> xTempData(6,xIdx) _
			OR CLng(xTmpJikantaiCd) <> CLng(xTempData(3,xIdx)) Then
			xTmpKigyoCd = xTempData(2,xIdx)
			xTmpTikuGyotaiCd = xTempData(4,xIdx)
			xTmpTenpoCd = xTempData(5,xIdx)
			xTmpBmnKey = xTempData(6,xIdx)
			xTmpJikantaiCd = xTempData(3,xIdx)
			xRuikei = 0
			xJuni = 0
		End If
		'売価、原価
		If CCur(xTempData(13,xIdx)) = 0 Then
			xBaika = 0
			xGenka = 0
		Else
			xBaika = CCur(xTempData(14,xIdx)) / CCur(xTempData(13,xIdx))
			xGenka = CCur(xTempData(15,xIdx)) / CCur(xTempData(13,xIdx))
		End If
		
		'構成比、累計比
		xRuikei = xRuikei + CCur(xTempData(16,xIdx))
		If CLng(xTempData(17,xIdx)) = 0 Then
			xKouseiRate = 0
			xRuikeiRate = 0
		Else
			xKouseiRate = CCur(xTempData(16,xIdx)) / CCur(xTempData(17,xIdx)) * 100
			xRuikeiRate = xRuikei / CCur(xTempData(17,xIdx)) * 100
		End If

		'ランク
		If xRuiKeiRate - xKouseiRate < CCur(xTempData(18,xIdx)) Then
			xRankText = "A"
		ElseIf xRuiKeiRate - xKouseiRate < CCur(xTempData(19,xIdx)) Then
			xRankText = "B"
		Else
			xRankText = "C"
		End If
		
		'順位
		xJuni = xJuni + 1
		
		xSql = "UPDATE SVA_時間帯別ABC分析 SET"
		xSql = xSql & " 売価 = " & xBaika
		xSql = xSql & ",原価 = " & xGenka
		xSql = xSql & ",構成比 = " & xKouseiRate
		xSql = xSql & ",累計比 = " & xRuikeiRate
		xSql = xSql & ",ランク = '" & xRankText & "'"
		xSql = xSql & ",順位 = " & xJuni
		xSql = xSql & " WHERE SESSIONID = '" & xTempData(0,xIdx) & "'"
		xSql = xSql & " AND 作成日時 = '" & xTempData(1,xIdx) & "'"
		xSql = xSql & " AND 企業CD = " & xTempData(2,xIdx)
		xSql = xSql & " AND 時間帯CD = " & xTempData(3,xIdx)
		xSql = xSql & " AND 上位CD = " & xTempData(4,xIdx)
		xSql = xSql & " AND 店舗CD = " & xTempData(5,xIdx)
		xSql = xSql & " AND ｸﾞﾙｰﾌﾟKey = '" & xTempData(6,xIdx) & "'"
		xSql = xSql & " AND ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = " & xTempData(7,xIdx)
		xSql = xSql & " AND ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 = '" & xTempData(8,xIdx) & "'"
		xSql = xSql & " AND ﾒﾆｭｰ部門CD = " & xTempData(9,xIdx)
		xSql = xSql & " AND ﾒﾆｭｰ部門名称 = '" & xTempData(10,xIdx) & "'"
		xSql = xSql & " AND ﾒﾆｭｰCD = '" & xTempData(11,xIdx) & "'"
		xSql = xSql & " AND ﾒﾆｭｰ名称 = '" & xTempData(12,xIdx) & "'"
		objConn.execute xSql,xTemp
		
		If err<>0 Then
			Call asErrorHTML(99)
			Call csOutputLogTxt(err.number, "afWkUpdate(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar380")
			Exit Function
		End If
		
		If xTemp<>1 Then
			Call asErrorHTML(99)
			Exit Function
		End If
	Next
	
	afWkUpdate = true
	
end function
%>

<%
function afGetRank()
'************************************************************************
'*  関数名　　: function afGetRank() 
'*  版数　　　: 001
'*  機能概要　: ABCﾗﾝｸ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/05/13 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql		'SQL文
Dim xTemp		'取得件数
Dim xResult		'検索結果

	afGetRank = false
	
	xSql = "SELECT ABCﾗﾝｸ_A,ABCﾗﾝｸ_B FROM M_売上基本 WHERE 企業CD = " & aglngKigyoCd 
 
	xResult = cfMkArraySearchData(xSql,xTemp,agstrRank,true)
	Select Case xResult
	case SQL_NG,SQL_DATA_NONE
	'ｴﾗｰ/検索ﾃﾞｰﾀ無し
		call asErrorHTML(xResult)
		exit function
	end select

	afGetRank = true

End function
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
'*  更新履歴　: 2010/03/15 Rev 10.3.15 SVF化対応 by 後藤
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
Sub asErrorHTML(pErrcd)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: pErrcd：エラーコード
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/05/13 Ver 001 版数を001とする  by 山村
'*			　: 2010/03/15 Rev 10.3.15 SVF化対応 by 後藤
'************************************************************************
Dim xMsg  'エラーメッセージ

	'エラー分別
	select case pErrcd
		case SQL_DATA_NONE
			xMsg = "検索データはありませんでした"
		case SQL_DATA_DEL
			xMsg = "ユーザによりデータが削除されています<br>検索をやり直してください"
		case 3
			xMsg = "売上基本マスタに必要なデータが存在しませんでした"
		case 5
			xMsg = "ランクの設定が異なりますので合計は表示できません<br>同一条件になるように条件を絞って検索してください"
		case ELSE
			xMsg = "処理がタイムアウトになりました</br>時間をおいて再度実行してください"
	end select

	if cint(pErrcd)<>99 then
		'操作監視履歴(検索終了)
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(false,apstrSystemDate)
		end if
	end if

'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_F()
		call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆
	
	'HTML作成
'<body onload="setTimeout('csClrRPTSTATUS()',3000)">-->
%>
<body onload="ajPrevOn();">

	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center">
			<font color="red"><strong><% = xMsg%><strong></font></td></tr>
	</table>
	</center>

</body>
</html>
	
<%
end sub
%>