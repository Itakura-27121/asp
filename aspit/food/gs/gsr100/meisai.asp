<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Buffer = TRUE 

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt

'************************************************************************
'*  ファイル名  : meisai.asp
'*  機能概要    : 明細画面を表示
'*  備考        :
'*  更新履歴    : 2001/03/29 Ver 001 版数を001とする  by 白石
'*              : 2009/02/17 Ver 9.2.17 イートアンド対応 by 北原
'*              : Rev 21.12.3  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6&32 by 吉村
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->

<html>
<head>

<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PURCHASE_STYLESHEET %>">
<script Language="JavaScript">
<!--

function afCommandOK() {
	parent.fraCommand.document.imgPreview.removeAttribute("disabled");
	parent.fraCommand.document.imgPreview.src = "../images/preview.gif"
}

//ブラウザの戻るボタンを無効化
history.forward();

-->
</script>
</head>

<%

	Dim xSQL
	Dim agstrSessionID			'SESSIONID
	Dim agstrSystemDate			'システム日付
		
	Dim aglngKigyoCd			'引継企業CD
	Dim aglngTenpoCd			'引継店舗CD
	Dim agstrShiireFrom			'引継仕入日FROM
	Dim agstrShiireTo			'引継仕入日TO
	Dim agstrKaishiYM1			'開始年月１
	Dim agstrKaishiYM2			'開始年月２
	Dim agstrKaishiYM3			'開始年月３
	Dim agstrKaishiYM4			'開始年月４
	Dim agstrKaishiYM5			'開始年月５
	Dim agstrKaishiYM6			'開始年月６
	Dim agstrKaishiYM7			'開始年月７
	Dim agstrKaishiYM8			'開始年月８
	Dim agstrKaishiYM9			'開始年月９
	Dim agstrKaishiYM10			'開始年月１０
	Dim agstrKaishiYM11			'開始年月１１
	Dim agstrKaishiYM12			'開始年月１２
	
	Dim agstrKaishiM1			'開始月１
	Dim agstrKaishiM2			'開始月２
	Dim agstrKaishiM3			'開始月３
	Dim agstrKaishiM4			'開始月４
	Dim agstrKaishiM5			'開始月５
	Dim agstrKaishiM6			'開始月６
	Dim agstrKaishiM7			'開始月７
	Dim agstrKaishiM8			'開始月８
	Dim agstrKaishiM9			'開始月９
	Dim agstrKaishiM10			'開始月１０
	Dim agstrKaishiM11			'開始月１１
	Dim agstrKaishiM12			'開始月１２
	
	Dim agstrHonbu				'０：本部 １：店舗
	Dim agstrTani				'０：地区 １：業態
	Dim agstrMeisai
	
	Dim aglngTotalData			'検索データ総数
	Dim agstrTblData()			'検索データ
	Dim agstrResultFlg			'検索結果フラグ
	Dim agintChikuKei           '地区計
	Dim agintHyouji             '総合計
	Dim agintYusen				'自社仕入先CD優先(0:仕入先CD優先 1:自社仕入先CD優先)
	Dim apSyuName
	Dim apintTencd
	
	Dim apstrMonth 
	Dim apstrYear 
	Dim apstrDay 
	DIm apstrDate
	Dim apSyuFlg
	Dim apstrKikan
	Dim xAllCnt

'ループ処理用変数
	Dim aparrKigyoLoopDataTbl		'企業CDﾙｰﾌﾟの配列
	Dim aparrTenpoCSVLoopDataTbl	'企業CDﾙｰﾌﾟで処理対象となる店舗CDCSVの配列
	Dim apstrLoopKigyoCd			'ﾙｰﾌﾟ処理内企業CD
	Dim apstrLoopTenpoCdCSV			'ﾙｰﾌﾟ処理内店舗CDCSV
	Dim apintKigyoCdLoopCnt			'企業CDﾙｰﾌﾟの件数

	Dim xstrReqSelKigyoCSV			'前画面選択企業CDのCSV
	Dim xstrReqSelTenpoCSV			'前画面選択店舗CDのCSV(ｼﾞｰｻﾞｰSVRの場合は企業CD+店舗CD)
	Dim xstrReqSelTenpoCSV2			'前画面選択店舗CDのCSV(店舗CD)
	Dim aglngSelTenpoCd				'選択店舗CD
	Dim aglngSelKigyoCd				'選択企業CD
	Dim apblnFlgTenpoNoSelect		'店舗選択無しフラグ
	Dim apblnFlgTenpoMultiSelect	'店舗複数選択フラグ
	Dim apblnFlgCalc				'計算ﾌﾗｸﾞ	0:本部計算,1:店舗計算
	
	Dim xstrJoinSql
	Dim xstrItemKigyoCD_L
	Dim xstrItemKigyoNM_L
	Dim xstrItemKigyoDisp_R
	Dim xstrItemTenpoNM
	Dim xlngJskTenpoCnt
	Dim xarrJskTenpoTbl()	

	Dim xstrJoinSql2
	Dim xstrItemKigyoCD_L2
	Dim xstrItemKigyoNM_L2
	Dim xstrItemKigyoDisp_R2
	Dim xstrItemTenpoNM2
	Dim xlngJskTenpoCnt2
	Dim xarrJskTenpoTbl2()	
	
	'メイン
	call asMain
	
Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
		
	'SESSIONID
	agstrSessionID = session.SessionID
	
	'システム日付	
	agstrSystemDate = cfSetDatetime()
	
	'引継企業CD
	aglngKigyoCd = Request("hidKigyoCd")
	
	'引継店舗CD
	aglngTenpoCd = Request("hidTenpoCd")
	
	'集計単位(0:地区別,1:業態別)
	agstrTani = Request("radTani_T")
	
	'明細単位(0:店舗,1:部門,2:店舗/部門)
	agstrMeisai = Request("rdoMeisai")

	'引継仕入日From
	if (Request("ShiireFrom_Month") = 12) then
		agstrShiireFrom = Request("ShiireFrom_Year") & "/01/01" 
	else
		apstrMonth = Request("ShiireFrom_Month") + 1
		apstrMonth = right("00" & apstrMonth,2)
		apstrYear  = Request("ShiireFrom_Year") - 1
		apstrYear  = right("0000" & apstrYear,4)
		agstrShiireFrom = apstrYear & "/" & apstrMonth & "/01" 
	end if
		
	'引継仕入日To
	apstrDate = Request("ShiireFrom_Year") & "/" & Request("ShiireFrom_Month")  & "/01" 
	apstrDay = dateadd("m",1,apstrDate)				
	apstrDay = dateadd("d",-1,apstrDay)				
	agstrShiireTo = apstrDay 
	
	'対象期間取得
	apstrKikan = left(agstrShiireFrom,4) & "年" & mid(agstrShiireFrom,6,2) & "月" & " ～ " & _
				 left(agstrShiireTo,4)   & "年" & mid(agstrShiireTo,6,2)   & "月"
	
	agstrKaishiYM1  = left(agstrShiireFrom,7)
	agstrKaishiYM2  = left(dateadd("m",1,agstrShiireFrom),7)
	agstrKaishiYM3  = left(dateadd("m",2,agstrShiireFrom),7)
	agstrKaishiYM4  = left(dateadd("m",3,agstrShiireFrom),7)
	agstrKaishiYM5  = left(dateadd("m",4,agstrShiireFrom),7)
	agstrKaishiYM6  = left(dateadd("m",5,agstrShiireFrom),7)
	agstrKaishiYM7  = left(dateadd("m",6,agstrShiireFrom),7)
	agstrKaishiYM8  = left(dateadd("m",7,agstrShiireFrom),7)
	agstrKaishiYM9  = left(dateadd("m",8,agstrShiireFrom),7)
	agstrKaishiYM10 = left(dateadd("m",9,agstrShiireFrom),7)
	agstrKaishiYM11 = left(dateadd("m",10,agstrShiireFrom),7)
	agstrKaishiYM12 = left(agstrShiireTo,7)
	
	agstrKaishiM1  = cint(right(agstrKaishiYM1,2))
	agstrKaishiM2  = cint(right(agstrKaishiYM2,2))
	agstrKaishiM3  = cint(right(agstrKaishiYM3,2))
	agstrKaishiM4  = cint(right(agstrKaishiYM4,2))
	agstrKaishiM5  = cint(right(agstrKaishiYM5,2))
	agstrKaishiM6  = cint(right(agstrKaishiYM6,2))
	agstrKaishiM7  = cint(right(agstrKaishiYM7,2))
	agstrKaishiM8  = cint(right(agstrKaishiYM8,2))
	agstrKaishiM9  = cint(right(agstrKaishiYM9,2))
	agstrKaishiM10 = cint(right(agstrKaishiYM10,2))
	agstrKaishiM11 = cint(right(agstrKaishiYM11,2))
	agstrKaishiM12 = cint(right(agstrKaishiYM12,2))

	agstrHonbu = SESSION("WK_COMTYPE")
	apSyuFlg = SESSION("WK_COMTYPE")

	if agstrTani = 0 then
		apSyuName = "地区"
	else
		apSyuName = "業態"
	end if
	
	'地区計
	agintChikuKei = Request("rdoChiku")
	
	'総合計
	agintHyouji = Request("rdoHyouji")

	' 仕入先CD優先区分を取得
	if Request("rdoYusen") = "1" then
		'自社仕入先CDを優先
		agintYusen = 1
	else
		agintYusen = 0
	end if

	'データベース接続
	if not cfConnectDatabase then
		call asErrorHTML(1)
		exit sub
	end if

	'----------------------------------------------
	'　処理対象企業、店舗の設定
	'----------------------------------------------
	If Not afSetOutputKigyoTenpo() Then
		call asErrorHTML(1)
		Exit Sub
	End If

	'明細表示
	call asMeisaiHTML
	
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
'*  更新履歴　: 2010/04/06 Ver 001 版数を001とする by 樋野
'************************************************************************
'	Dim xSql
	Dim xIdx
	Dim xJdx
	Dim xintTempCnt
	Dim xarrTempTbl()
	Dim xarrTempTenpos
	Dim xTenpoCd
	
On Error Resume Next
	
	afSetOutputKigyoTenpo = False
	
	'店舗選択フラグを初期化
	apblnFlgTenpoNoSelect    = False
	apblnFlgTenpoMultiSelect = False

	'前画面入力値を取得

	xstrReqSelKigyoCSV = Replace(CStr(Request("selKigyo")), " ", "")
	xstrReqSelTenpoCSV = Replace(CStr(Request("selDataTenpo")), " ", "")

	'店舗選択無しの場合、全店舗分のCSV文字列を取得する
	If InStr(xstrReqSelTenpoCSV, "NOSELECT") <> 0 Then			'店舗選択無
		apblnFlgTenpoNoSelect  = True
		If Not cfGetTenpoCSV(aglngKigyoCd, Session("LogonId"), "", Right(Session("PROCID"),1), xstrReqSelTenpoCSV, true, True, "", false) Then
			Call csOutputLogTxt(err.number, "afSetOutputKigyoTenpo(meisai.asp):店舗CSV取得ｴﾗｰ", "Error", "gsr100")
			call asErrorHTML(1)
			Exit Function
		End If
	Else														'店舗選択有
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
	End Select
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       M_企業.企業CD"
	'SQL実行

	Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempTbl, false)	
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afSetOutputKigyoTenpo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gsr100")
			Call asErrorHTML(1)
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			call asErrorHTML(0)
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
	
	afSetOutputKigyoTenpo = True
		
End Function
%>

<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/30 Ver 001 版数を001とする  by 白石
'*            : 2009/02/17 Ver 9.2.17 イートアンド対応 by 北原
'*            : 2010/04/06 Ver 10.4.6 SVF帳票対応 by 樋野
'************************************************************************
Dim xIdx

	'☆☆☆☆　Status表示　☆☆☆☆
		call csSetPGSTATUS_H()
		apcntStatus = 20
	'☆☆☆☆　Status表示　☆☆☆☆	

	' 操作監視履歴に開始を記録
	if PG_KANSHI = "ON" then
		call cfSrchWriteLog(false, agstrSystemDate)
	end If

	if not afKigyoInfoGet() then exit sub
	
	'計算情報取得
	call afCalcFlgGet 

	xAllCnt = 0
	'----------------------------------------------
	'　企業毎ループでワーク登録処理実行
	'----------------------------------------------
	'▽▽▽▽ 企業毎ループここから ▽▽▽▽
	For xIdx = 0 To (apintKigyoCdLoopCnt - 1)
	
		'処理対象企業CD、店舗CDのセット
		apstrLoopKigyoCd	= aparrKigyoLoopDataTbl(xIdx)
		apstrLoopTenpoCdCSV	= aparrTenpoCSVLoopDataTbl(xIdx)

		'対象データ取得
		if not afGetData() then exit sub

'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
		
	Next
	'△△△△ 企業毎ループここまで △△△△
  
 	'総合計対象データ取得
	if not	afGetDataS() then exit sub
 
 	'データなし
	if xAllCnt = 0 then
		if PG_KANSHI = "ON" Then
			'操作監視履歴意終了を出力
			call cfSrchWriteEndLog(false, agstrSystemDate)
		end If
		call asErrorHTML(0)
		exit sub
	end if	
	
	'☆☆☆☆　Status表示　☆☆☆☆
		call csSetPGSTATUS_Bar(3)
	'☆☆☆☆　Status表示　☆☆☆☆
		
	'レポート表示	
	call afOpenRpt

end sub
%>	

<%
sub afCalcFlgGet()
'************************************************************************
'*  関数名　　: function afCalcFlgGet
'*  版数　　　: 001
'*  機能概要　: 計算フラグ取得
'*  引数　　　: 無し
'*  戻り値　　: なし
'*  備考　　　:	apblnFlgCalc 0:本部,1:店舗
'*  更新履歴　: 2010/04/06 Ver 10.4.6 SVF帳票対応 by 樋野
'************************************************************************
	
	if agstrHonbu = 3 then							'本部のとき
		apblnFlgCalc = 0							'本部計算
		select case Right(Session("PROCID"), 1)
		case  "1"									'ｼﾞｰ			
			apblnFlgCalc = 1						'店舗計算
		case  "3"									'SVR
			apblnFlgCalc = 0						'本部計算
		end select
	else											'本部以外
		apblnFlgCalc = 1							'店舗計算
		select case Right(Session("PROCID"), 1)
		case  "1"									'ｼﾞｰ			
			apblnFlgCalc = 1						'店舗計算
		case  "3"									'SVR
			apblnFlgCalc = 0						'本部計算
		end select
	end if

end sub
%>	

<%
function afGetData()
'************************************************************************
'*  関数名　　: function afGetData
'*  版数　　　: 001
'*  機能概要　: 処理対象のデータをワークにinsert
'*  引数　　　: 無し
'*  戻り値　　: true;成功 false;失敗
'*  備考　　　:
'*  更新履歴　: 2009/02/17 Ver 9.2.17 新規作成 by 北原
'*          　: 2010/04/06 Ver 10.4.6 SVF帳票対応 by 樋野
'************************************************************************

'Dim xSql 
Dim xCnt

On Error Resume Next

	afGetData = false
	
'***--------------***
'***①部門明細作成***
'***--------------***

	if agstrMeisai<>0 and agstrMeisai<>3 then
	
		xSql = "INSERT INTO SVS_仕入先別仕入高推移 "
		xSql = xSql & "	SELECT '"
		xSql = xSql & agstrSessionID    & "','"
		xSql = xSql & agstrSystemDate   & "','"
		xSql = xSql & apstrLoopKigyoCd  & "',"
		xSql = xSql & xstrItemKigyoCD_L & ","		'企業CDL
		xSql = xSql & xstrItemKigyoNM_L & ","		'企業名称L
		
		'--地区指定時
		if agstrTani = 0 then
			xSql = xSql & "	M_地区.地区CD,"
			xSql = xSql & "	MAX(M_地区.地区名称),"
		else
			xSql = xSql & "	M_業態.業態CD,"
			xSql = xSql & "	MAX(M_業態.業態名称),"
		end if
	
		xSql = xSql & "	S_仕入月次実績F.店舗CD,"
		xSql = xSql & xstrItemTenpoNM & ","
		xSql = xSql & xstrItemKigyoDisp_R & ","	'企業名称R
		xSql = xSql & "	S_仕入月次実績F.部門CD,"
		xSql = xSql & "	MAX(M_部門.部門名称),"
		
		'--優先出力指定
		if agintYusen = 1 then
			'自社仕入先CDを優先
			xSql = xSql & " case when M_企業仕入先.自社仕入先CD <> '' then "
			xSql = xSql & " isnull(right(M_企業仕入先.自社仕入先CD, 8), right(convert(varchar, S_仕入月次実績F.仕入先CD), 8)) else "
			xSql = xSql & " right(convert(varchar, S_仕入月次実績F.仕入先CD),8) end as 仕入先CD, "
		else
			'仕入先CDを優先
			xSql = xSql & " right(convert(varchar,S_仕入月次実績F.仕入先CD),8) as 仕入先CD, "
		end if
		
		xSql = xSql & "	MAX(M_企業仕入先.仕入先略称),"

		'--本部の時のみ本部単価使用
		if apblnFlgCalc = 0 then
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM1 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s1,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM2 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s2,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM3 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s3,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM4 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s4,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM5 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s5,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM6 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s6,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM7 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s7,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM8 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s8,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM9 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s9,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM10 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s10,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM11 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s11,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM12 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s12,"
		else
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM1 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s1,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM2 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s2,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM3 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s3,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM4 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s4,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM5 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s5,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM6 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s6,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM7 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s7,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM8 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s8,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM9 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s9,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM10 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s10,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM11 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s11,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM12 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s12,"
		end if
		
		xSql = xSql & "convert(varchar," & agstrKaishiM1 & "),"
		xSql = xSql & "convert(varchar," & agstrKaishiM2 & "),"
		xSql = xSql & "convert(varchar," & agstrKaishiM3 & "),"
		xSql = xSql & "convert(varchar," & agstrKaishiM4 & "),"
		xSql = xSql & "convert(varchar," & agstrKaishiM5 & "),"
		xSql = xSql & "convert(varchar," & agstrKaishiM6 & "),"
		xSql = xSql & "convert(varchar," & agstrKaishiM7 & "),"
		xSql = xSql & "convert(varchar," & agstrKaishiM8 & "),"
		xSql = xSql & "convert(varchar," & agstrKaishiM9 & "),"
		xSql = xSql & "convert(varchar," & agstrKaishiM10 & "),"
		xSql = xSql & "convert(varchar," & agstrKaishiM11 & "),"
		xSql = xSql & "convert(varchar," & agstrKaishiM12 & "),"
		xSql = xSql & "'" & apSyuName & "'"
		xSql = xSql & ", S_仕入月次実績F.仕入先CD as ASPIT仕入先CD ,"
		xSql = xSql & "'" & apstrKikan  & "'"
		xSql = xSql & " FROM "	
		xSql = xSql & "	S_仕入月次実績F"
		xSql = xSql & " INNER JOIN"
		xSql = xSql & " (SELECT 企業CD, 店舗CD, 店舗名称, 地区CD, 業態CD"
		xSql = xSql & " FROM M_店舗) AS WK_TBL "
		xSql = xSql & " ON	WK_TBL.店舗CD=S_仕入月次実績F.店舗CD "
		xSql = xSql & " AND	WK_TBL.企業CD=S_仕入月次実績F.企業CD "
		xSql = xSql & " LEFT JOIN M_企業仕入先"
		xSql = xSql & " ON	S_仕入月次実績F.企業CD=M_企業仕入先.企業CD "
		xSql = xSql & " AND	S_仕入月次実績F.仕入先CD=M_企業仕入先.仕入先CD "
		xSql = xSql & " LEFT JOIN M_部門"
		xSql = xSql & " ON	S_仕入月次実績F.企業CD=M_部門.企業CD "
		xSql = xSql & " AND	S_仕入月次実績F.店舗CD=M_部門.店舗CD "
		xSql = xSql & " AND	S_仕入月次実績F.部門CD=M_部門.部門CD "
		
		'--地区指定時
		if agstrTani = 0 then
			xSql = xSql & " LEFT JOIN M_地区 "
			xSql = xSql & " ON	M_地区.企業CD=S_仕入月次実績F.企業CD "
			xSql = xSql & " AND	M_地区.地区CD=WK_TBL.地区CD "
		else
			xSql = xSql & " LEFT JOIN M_業態	"
			xSql = xSql & " ON	M_業態.企業CD=S_仕入月次実績F.企業CD "
			xSql = xSql & " AND	M_業態.業態CD=WK_TBL.業態CD "
		end if
		xSql = xSql & xstrJoinSql
		
		xSql = xSql & " WHERE "
		xSql = xSql & "	S_仕入月次実績F.企業CD= " & apstrLoopKigyoCd & " AND "
		
		'--店舗指定時
'		if apblnFlgTenpoNoSelect = false then
 			xSql = xSql & "	S_仕入月次実績F.店舗CD IN (" & apstrLoopTenpoCdCSV & ") AND "
'		end if

		xSql = xSql & "	S_仕入月次実績F.仕入年月 >= '" & agstrKaishiYM1 & "' AND "
		xSql = xSql & "	S_仕入月次実績F.仕入年月 <= '" & agstrKaishiYM12 & "' "
		
		xSql = xSql & " group by "
		xSql = xSql & "	S_仕入月次実績F.企業CD,"
		xSql = xSql & "	S_仕入月次実績F.店舗CD,"
		xSql = xSql & "	S_仕入月次実績F.部門CD,"
		xSql = xSql & "	M_企業仕入先.自社仕入先CD, "
		xSql = xSql & "	S_仕入月次実績F.仕入先CD," 
		if xstrItemKigyoCD_L <> "NULL" then
			xSql = xSql & xstrItemKigyoCD_L & ","
		end if
		if xstrItemKigyoNM_L <> "NULL" then
			xSql = xSql & xstrItemKigyoNM_L    & ","
		end if
		if xstrItemKigyoDisp_R <> "NULL" then
			xSql = xSql & xstrItemKigyoDisp_R  & ","
		end if		
		if xstrItemTenpoNM <> "NULL" then
			xSql = xSql & xstrItemTenpoNM  & ","
		end if		

		'--地区指定時
		if agstrTani = 0 then
			xSql = xSql & "	M_地区.地区CD"
		else
			xSql = xSql & "	M_業態.業態CD"
		end if

		objConn.execute xSql,xCnt
			
		'エラー
		if err <> 0 then
			call asErrorHTML(1)
			call csOutputLogTxt(err.number, "afGetData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gsr100")
			exit function
		end if
		
		xAllCnt = xAllCnt + xCnt
	
	end if

'***--------------***
'***②店舗明細作成***
'***--------------***

	if agstrMeisai<>1 and agstrMeisai<>3 then

		xSql = "INSERT INTO SVS_仕入先別仕入高推移 "
		xSql = xSql & "	SELECT '"
		xSql = xSql & agstrSessionID   & "','"
		xSql = xSql & agstrSystemDate  & "','"
		xSql = xSql & apstrLoopKigyoCd & "',"
		xSql = xSql & xstrItemKigyoCD_L2 & "," 		'企業CDL
		xSql = xSql & xstrItemKigyoNM_L2 & ","		'企業名称L

		'--地区指定時
		if agstrTani = 0 then
			xSql = xSql & "	M_地区.地区CD,"
			xSql = xSql & "	MAX(M_地区.地区名称),"
		else
			xSql = xSql & "	M_業態.業態CD,"
			xSql = xSql & "	MAX(M_業態.業態名称),"
		end if

		xSql = xSql & "	S_仕入月次実績F.店舗CD,"
		xSql = xSql & xstrItemTenpoNM2 & ","
 		xSql = xSql & xstrItemKigyoDisp_R2 & ","			'企業名称R
		xSql = xSql & "	99999,"
		xSql = xSql & "'',"
		
		'--優先出力指定
		if agintYusen = 1 then
			' 自社仕入先CDを優先
			 xSql = xSql & " case when M_企業仕入先.自社仕入先CD <> '' then "
			 xSql = xSql & " isnull(right(M_企業仕入先.自社仕入先CD, 8), right(convert(varchar,S_仕入月次実績F.仕入先CD), 8)) else "
			 xSql = xSql & " right(convert(varchar,S_仕入月次実績F.仕入先CD), 8) end as 仕入先CD, "
		else
			'仕入先CDを優先
			xSql = xSql & " right(convert(varchar,S_仕入月次実績F.仕入先CD), 8) as 仕入先CD, "
		end if
		
		xSql = xSql & "	MAX(M_企業仕入先.仕入先略称),"
		
		'--本部の時のみ本部単価使用
		if apblnFlgCalc = 0 then	
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM1 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s1,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM2 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s2,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM3 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s3,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM4 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s4,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM5 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s5,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM6 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s6,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM7 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s7,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM8 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s8,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM9 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s9,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM10 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s10,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM11 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s11,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM12 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s12,"		
		else
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM1 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s1,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM2 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s2,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM3 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s3,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM4 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s4,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM5 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s5,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM6 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s6,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM7 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s7,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM8 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s8,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM9 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s9,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM10 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s10,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM11 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s11,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM12 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s12,"		
		end if

		xSql = xSql & "convert(varchar," & agstrKaishiM1 & "),"
		xSql = xSql & "convert(varchar," & agstrKaishiM2 & "),"
		xSql = xSql & "convert(varchar," & agstrKaishiM3 & "),"
		xSql = xSql & "convert(varchar," & agstrKaishiM4 & "),"
		xSql = xSql & "convert(varchar," & agstrKaishiM5 & "),"
		xSql = xSql & "convert(varchar," & agstrKaishiM6 & "),"
		xSql = xSql & "convert(varchar," & agstrKaishiM7 & "),"
		xSql = xSql & "convert(varchar," & agstrKaishiM8 & "),"
		xSql = xSql & "convert(varchar," & agstrKaishiM9 & "),"
		xSql = xSql & "convert(varchar," & agstrKaishiM10 & "),"
		xSql = xSql & "convert(varchar," & agstrKaishiM11 & "),"
		xSql = xSql & "convert(varchar," & agstrKaishiM12 & "),"
		xSql = xSql & "'" & apSyuName & "'"
		xSql = xSql & ", S_仕入月次実績F.仕入先CD as ASPIT仕入先CD, "
		xSql = xSql & "'" & apstrKikan  & "'"
		xSql = xSql & " FROM "	
		xSql = xSql & "	S_仕入月次実績F, "
		xSql = xSql & "(SELECT WK_TBL.*, "
		xSql = xSql & "WK_企業_L.企業CD   AS 企業CD_L , "
		xSql = xSql & "WK_企業_L.企業略称 AS 企業略称_L," 
		xSql = xSql & "WK_企業_L.企業名称 AS 企業名称_L," 
		xSql = xSql & "WK_企業_R.企業CD   AS 企業CD_R, "
		xSql = xSql & "WK_企業_R.企業略称 AS 企業略称_R, "
		xSql = xSql & "WK_企業_R.企業名称 AS 企業名称_R "
		xSql = xSql & "FROM"
		xSql = xSql & "  (SELECT * FROM M_店舗) AS WK_TBL "
		xSql = xSql &     xstrJoinSql & ") AS WK_企業情報,"
		xSql = xSql & "M_企業仕入先,"
		
		'--地区指定時
		if agstrTani = 0 then
			xSql = xSql & "M_地区 "
		else
			xSql = xSql & "M_業態 "
		end if	
			
		xSql = xSql & "WHERE "
		xSql = xSql & "	S_仕入月次実績F.企業CD= " & apstrLoopKigyoCd & " AND "
		
		'--店舗指定時
		if apintTencd <> "0" then
			xSql = xSql & "	S_仕入月次実績F.店舗CD IN (" & apstrLoopTenpoCdCSV & ") AND "
		end if
		
		xSql = xSql & "	WK_企業情報.店舗CD=S_仕入月次実績F.店舗CD AND"
		xSql = xSql & "	WK_企業情報.企業CD=S_仕入月次実績F.企業CD AND"

		'--地区指定時
		if agstrTani = 0 then
			xSql = xSql & "	M_地区.企業CD=S_仕入月次実績F.企業CD AND"
			xSql = xSql & "	M_地区.地区CD=WK_企業情報.地区CD AND"
		else
			xSql = xSql & "	M_業態.企業CD=S_仕入月次実績F.企業CD AND"
			xSql = xSql & "	M_業態.業態CD=WK_企業情報.業態CD AND"
		end if

		xSql = xSql & "	S_仕入月次実績F.企業CD=M_企業仕入先.企業CD AND"
		xSql = xSql & "	S_仕入月次実績F.仕入先CD=M_企業仕入先.仕入先CD AND"
		xSql = xSql & "	S_仕入月次実績F.仕入年月 >= '" & agstrKaishiYM1 & "' AND "
		xSql = xSql & "	S_仕入月次実績F.仕入年月 <= '" & agstrKaishiYM12 & "' "
	
		xSql = xSql & " group by "
		xSql = xSql & "	S_仕入月次実績F.企業CD,"
		xSql = xSql & "	S_仕入月次実績F.店舗CD,"
		xSql = xSql & "	M_企業仕入先.自社仕入先CD, "
		xSql = xSql & "	S_仕入月次実績F.仕入先CD,"
		xSql = xSql & "	WK_企業情報.企業CD," 
		xSql = xSql & "	WK_企業情報.企業CD_L," 
		xSql = xSql & "	WK_企業情報.企業略称_L, " 
		xSql = xSql & "	WK_企業情報.企業名称_L, " 
		xSql = xSql & "	WK_企業情報.企業略称_R, " 
		xSql = xSql & "	WK_企業情報.企業名称_R, "
		xSql = xSql & "	WK_企業情報.店舗名称, "
		if xstrItemKigyoDisp_R2 <> "NULL" then
			xSql = xSql & 	xstrItemKigyoDisp_R2 & ","
		end if
	
		'--地区指定時
		if agstrTani = 0 then
			xSql = xSql & "	M_地区.地区CD"
		else
			xSql = xSql & "	M_業態.業態CD"
		end if

		objConn.execute xSql,xCnt

		'エラー
		if err <> 0 then
			call asErrorHTML(1)
			call csOutputLogTxt(err.number, "afGetData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gsr100")
			exit function
		end if
	
		xAllCnt = xAllCnt + xCnt

	end if

'***----------------***
'***③合計用明細作成***
'***----------------***

	if agintChikuKei = 0 then
		
		xSql = "INSERT INTO SVS_仕入先別仕入高推移 "
		xSql = xSql & "	SELECT '"
		xSql = xSql & agstrSessionID    & "','"
		xSql = xSql & agstrSystemDate   & "','"
		xSql = xSql & apstrLoopKigyoCd  & "',"			'企業CD
		xSql = xSql & xstrItemKigyoCD_L2 & "," 			'企業CDL
		xSql = xSql & xstrItemKigyoNM_L2 & ","			'企業名称L

		'--地区指定時
		if agstrTani = 0 then
			xSql = xSql & "	M_地区.地区CD,"			'地区CD
			xSql = xSql & "	MAX(M_地区.地区名称),"	'地区名
			xSql = xSql & "	99999,"					'店舗CD
			xSql = xSql & "'地区合計',"				'店舗名
		else
			xSql = xSql & "	M_業態.業態CD,"			'地区CD
			xSql = xSql & "	MAX(M_業態.業態名称),"	'地区名
			xSql = xSql & "	99999,"					'店舗CD
			xSql = xSql & "'業態合計',"				'店舗名
		end if

		xSql = xSql & xstrItemKigyoDisp_R2 & ","	'企業名称R
		xSql = xSql & "	99999,"						'部門CD
		xSql = xSql & "'',"							'部門名

		'--優先出力指定
		if agintYusen = 1 then
			'自社仕入先CDを優先
			xSql = xSql & " case when M_企業仕入先.自社仕入先CD <> '' then "
			xSql = xSql & " isnull(right(M_企業仕入先.自社仕入先CD, 8), right(convert(varchar,S_仕入月次実績F.仕入先CD), 8)) else "
			xSql = xSql & " right(convert(varchar,S_仕入月次実績F.仕入先CD), 8) end as 仕入先CD, "
		else
			'仕入先CDを優先 '
			xSql = xSql & " right(convert(varchar,S_仕入月次実績F.仕入先CD), 8) as 仕入先CD, "
		end if

		xSql = xSql & "	MAX(M_企業仕入先.仕入先略称),"

		'--本部の時のみ本部単価使用
		if apblnFlgCalc = 0 then
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM1 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s1,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM2 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s2,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM3 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s3,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM4 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s4,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM5 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s5,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM6 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s6,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM7 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s7,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM8 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s8,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM9 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s9,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM10 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s10,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM11 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s11,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM12 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s12,"
		else
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM1 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s1,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM2 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s2,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM3 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s3,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM4 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s4,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM5 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s5,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM6 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s6,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM7 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s7,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM8 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s8,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM9 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s9,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM10 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s10,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM11 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s11,"
			xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM12 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s12,"
		end if

		xSql = xSql & "convert(varchar," & agstrKaishiM1 & "),"
		xSql = xSql & "convert(varchar," & agstrKaishiM2 & "),"
		xSql = xSql & "convert(varchar," & agstrKaishiM3 & "),"
		xSql = xSql & "convert(varchar," & agstrKaishiM4 & "),"
		xSql = xSql & "convert(varchar," & agstrKaishiM5 & "),"
		xSql = xSql & "convert(varchar," & agstrKaishiM6 & "),"
		xSql = xSql & "convert(varchar," & agstrKaishiM7 & "),"
		xSql = xSql & "convert(varchar," & agstrKaishiM8 & "),"
		xSql = xSql & "convert(varchar," & agstrKaishiM9 & "),"
		xSql = xSql & "convert(varchar," & agstrKaishiM10 & "),"
		xSql = xSql & "convert(varchar," & agstrKaishiM11 & "),"
		xSql = xSql & "convert(varchar," & agstrKaishiM12 & "),"
		xSql = xSql & "'" & apSyuName & "'"
		xSql = xSql & ", S_仕入月次実績F.仕入先CD as ASPIT仕入先CD, "
		xSql = xSql & "'" & apstrKikan  & "'"
		xSql = xSql & " FROM "	
		xSql = xSql & "	S_仕入月次実績F, "
		xSql = xSql & "(SELECT WK_TBL.*, "
		xSql = xSql & "WK_企業_L.企業CD   AS 企業CD_L , "
		xSql = xSql & "WK_企業_L.企業略称 AS 企業略称_L," 
		xSql = xSql & "WK_企業_L.企業名称 AS 企業名称_L," 
		xSql = xSql & "WK_企業_R.企業CD   AS 企業CD_R, "
		xSql = xSql & "WK_企業_R.企業略称 AS 企業略称_R, "
		xSql = xSql & "WK_企業_R.企業名称 AS 企業名称_R "
		xSql = xSql & "FROM"
		xSql = xSql & "  (SELECT * FROM M_店舗) AS WK_TBL "
		xSql = xSql &     xstrJoinSql & ") AS WK_企業情報,"
		xSql = xSql & "M_企業仕入先,"
	
		'--地区指定時
		if agstrTani = 0 then
			xSql = xSql & "M_地区 "
		else
			xSql = xSql & "M_業態 "
		end if
				
		xSql = xSql & "WHERE "
		xSql = xSql & "	S_仕入月次実績F.企業CD = " & apstrLoopKigyoCd & " AND "
	
		'-- 店舗指定時
		if apintTencd <> "0" then
			xSql = xSql & "	S_仕入月次実績F.店舗CD IN (" & apstrLoopTenpoCdCSV & ") AND "
		end if

		xSql = xSql & "	WK_企業情報.店舗CD=S_仕入月次実績F.店舗CD AND"
		xSql = xSql & "	WK_企業情報.企業CD=S_仕入月次実績F.企業CD AND"

		'--地区指定時
		if agstrTani = 0 then
			xSql = xSql & "	M_地区.企業CD=S_仕入月次実績F.企業CD AND"
			xSql = xSql & "	M_地区.地区CD=WK_企業情報.地区CD AND"
		else
			xSql = xSql & "	M_業態.企業CD=S_仕入月次実績F.企業CD AND"
			xSql = xSql & "	M_業態.業態CD=WK_企業情報.業態CD AND"
		end if

		xSql = xSql & "	S_仕入月次実績F.企業CD=M_企業仕入先.企業CD AND"
		xSql = xSql & "	S_仕入月次実績F.仕入先CD=M_企業仕入先.仕入先CD AND"
		xSql = xSql & "	S_仕入月次実績F.仕入年月 >= '" & agstrKaishiYM1 & "' AND "
		xSql = xSql & "	S_仕入月次実績F.仕入年月 <= '" & agstrKaishiYM12 & "' "
	
		xSql = xSql & " group by "
		xSql = xSql & "	S_仕入月次実績F.企業CD,"
		xSql = xSql & "	M_企業仕入先.自社仕入先CD, "
		xSql = xSql & "	S_仕入月次実績F.仕入先CD," 
		xSql = xSql & "	WK_企業情報.企業CD_L," 
		xSql = xSql & "	WK_企業情報.企業略称_L, " 
		xSql = xSql & "	WK_企業情報.企業名称_L, " 
		if xstrItemKigyoDisp_R2 <> "NULL" then
			xSql = xSql & 	xstrItemKigyoDisp_R2 & ","
		end if

		'--地区指定時
		if agstrTani = 0 then
			xSql = xSql & "	M_地区.地区CD "
		else
			xSql = xSql & "	M_業態.業態CD "
		end if

		objConn.execute xSql,xCnt

		'エラー
		if err <> 0 then
			call asErrorHTML(1)
			call csOutputLogTxt(err.number, "afGetData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gsr100")
			exit function
		end if
		
		xAllCnt = xAllCnt + xCnt

	end if

'***------------------***
'***⑤企業計用明細作成***	'ｼﾞｰ、ｻﾞｰのとき
'***------------------***
	
	select case Right(Session("PROCID"), 1)
	case  "1" , "2"  
'		if agintHyouji = 0 then
			xSql = "INSERT INTO SVS_仕入先別仕入高推移 "
			xSql = xSql & "	SELECT '"
			xSql = xSql & agstrSessionID    & "','"
			xSql = xSql & agstrSystemDate   & "','"
			xSql = xSql & apstrLoopKigyoCd  & "',"				'企業CD
			xSql = xSql & xstrItemKigyoCD_L2 & "," 				'企業CDL
			xSql = xSql & xstrItemKigyoNM_L2 & ","				'企業名称L
			xSql = xSql & "	99999,"								'地区CD
			xSql = xSql & "'企業合計',"							'地区名
			xSql = xSql & "	99999,"								'店舗CD
			xSql = xSql & "'企業合計',"							'店舗名
			xSql = xSql & xstrItemKigyoDisp_R2 & ","			'企業名称R
			xSql = xSql & "	99999,"								'部門CD
			xSql = xSql & "'',"									'部門名
		
			'--優先出力指定
			if agintYusen = 1 then
				'自社仕入先CDを優先
				xSql = xSql & " case when M_企業仕入先.自社仕入先CD <> '' then "
				xSql = xSql & " isnull(right(M_企業仕入先.自社仕入先CD, 8),right(convert(varchar,S_仕入月次実績F.仕入先CD), 8)) else "
				xSql = xSql & " right(convert(varchar,S_仕入月次実績F.仕入先CD), 8) end as 仕入先CD, "
			else
				'仕入先CDを優先
				xSql = xSql & " right(convert(varchar,S_仕入月次実績F.仕入先CD), 8) as 仕入先CD, "
			end if

			xSql = xSql & "	MAX(M_企業仕入先.仕入先略称),"
	
			'--本部の時のみ本部単価使用
			if apblnFlgCalc = 0 then
				xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM1 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s1,"
				xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM2 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s2,"
				xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM3 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s3,"
				xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM4 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s4,"
				xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM5 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s5,"
				xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM6 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s6,"
				xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM7 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s7,"
				xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM8 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s8,"
				xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM9 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s9,"
				xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM10 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s10,"
				xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM11 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s11,"
				xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM12 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s12,"
			else
				xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM1 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s1,"
				xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM2 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s2,"
				xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM3 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s3,"
				xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM4 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s4,"
				xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM5 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s5,"
				xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM6 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s6,"
				xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM7 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s7,"
				xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM8 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s8,"
				xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM9 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s9,"
				xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM10 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s10,"
				xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM11 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s11,"
				xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM12 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s12,"
			end if
		
			xSql = xSql & "convert(varchar," & agstrKaishiM1 & "),"
			xSql = xSql & "convert(varchar," & agstrKaishiM2 & "),"
			xSql = xSql & "convert(varchar," & agstrKaishiM3 & "),"
			xSql = xSql & "convert(varchar," & agstrKaishiM4 & "),"
			xSql = xSql & "convert(varchar," & agstrKaishiM5 & "),"
			xSql = xSql & "convert(varchar," & agstrKaishiM6 & "),"
			xSql = xSql & "convert(varchar," & agstrKaishiM7 & "),"
			xSql = xSql & "convert(varchar," & agstrKaishiM8 & "),"
			xSql = xSql & "convert(varchar," & agstrKaishiM9 & "),"
			xSql = xSql & "convert(varchar," & agstrKaishiM10 & "),"
			xSql = xSql & "convert(varchar," & agstrKaishiM11 & "),"
			xSql = xSql & "convert(varchar," & agstrKaishiM12 & "),"
			xSql = xSql & "'" & apSyuName & "'"
			
			xSql = xSql & ", S_仕入月次実績F.仕入先CD as ASPIT仕入先CD ,"
			xSql = xSql & "'" & apstrKikan  & "'"
			xSql = xSql & " FROM "	
			xSql = xSql & "	S_仕入月次実績F, "
			xSql = xSql & "(SELECT WK_TBL.*, "
			xSql = xSql & "WK_企業_L.企業CD   AS 企業CD_L , "
			xSql = xSql & "WK_企業_L.企業略称 AS 企業略称_L," 
			xSql = xSql & "WK_企業_L.企業名称 AS 企業名称_L," 
			xSql = xSql & "WK_企業_R.企業CD   AS 企業CD_R, "
			xSql = xSql & "WK_企業_R.企業略称 AS 企業略称_R, "
			xSql = xSql & "WK_企業_R.企業名称 AS 企業名称_R "
			xSql = xSql & "FROM"
			xSql = xSql & "  (SELECT * FROM M_店舗) AS WK_TBL "
			xSql = xSql &     xstrJoinSql & ") AS WK_企業情報,"
			xSql = xSql & "M_企業仕入先,"

			'--地区指定時
			if agstrTani = 0 then
				xSql = xSql & "M_地区 "
			else
				xSql = xSql & "M_業態 "
			end if
					
			xSql = xSql & "WHERE "
			xSql = xSql & "	S_仕入月次実績F.企業CD = " & apstrLoopKigyoCd & " AND "
				
			'--店舗指定時
			if apintTencd <> "0" then
				xSql = xSql & "	S_仕入月次実績F.店舗CD IN (" & apstrLoopTenpoCdCSV & ") AND "
			end if

			xSql = xSql & "	WK_企業情報.企業CD=S_仕入月次実績F.企業CD AND"
			xSql = xSql & "	WK_企業情報.店舗CD=S_仕入月次実績F.店舗CD AND"

			'--地区指定時
			if agstrTani = 0 then
				xSql = xSql & "	M_地区.企業CD=S_仕入月次実績F.企業CD AND"
				xSql = xSql & "	M_地区.地区CD=WK_企業情報.地区CD AND"
			else
				xSql = xSql & "	M_業態.企業CD=S_仕入月次実績F.企業CD AND"
				xSql = xSql & "	M_業態.業態CD=WK_企業情報.業態CD AND"
			end if

			xSql = xSql & "	S_仕入月次実績F.企業CD=M_企業仕入先.企業CD AND"
			xSql = xSql & "	S_仕入月次実績F.仕入先CD=M_企業仕入先.仕入先CD AND"
			xSql = xSql & "	S_仕入月次実績F.仕入年月 >= '" & agstrKaishiYM1 & "' AND "
			xSql = xSql & "	S_仕入月次実績F.仕入年月 <= '" & agstrKaishiYM12 & "'"
	
			xSql = xSql & " group by "
			xSql = xSql & "	S_仕入月次実績F.企業CD,"
			xSql = xSql & "	M_企業仕入先.自社仕入先CD, "
			xSql = xSql & "	S_仕入月次実績F.仕入先CD," 
			xSql = xSql & "	WK_企業情報.企業CD_L,"
			if xstrItemKigyoDisp_R2 <> "NULL" then
				xSql = xSql & 	xstrItemKigyoDisp_R2 & ","
			end if
			xSql = xSql & "	WK_企業情報.企業略称_L, " 
			xSql = xSql & "	WK_企業情報.企業名称_L " 

			objConn.execute xSql,xCnt
			
			'エラー
			if err <> 0 then
				call asErrorHTML(1)
				call csOutputLogTxt(err.number, "afGetData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gsr100")
				exit function
			end if
		
			xAllCnt = xAllCnt + xCnt

'		end if
	end select

	'☆☆☆☆　Status表示　☆☆☆☆
		call csSetPGSTATUS_Bar(3)
	'☆☆☆☆　Status表示　☆☆☆☆
	
	afGetData = true

	
end function
%>

<%
function afGetDataS()
'************************************************************************
'*  関数名　　: function afGetDataS
'*  版数　　　: 001
'*  機能概要　: 処理対象のデータをワークにinsert(ｼﾞ－ｻﾞｰ時総合計)
'*  引数　　　: 無し
'*  戻り値　　: true;成功 false;失敗
'*  備考　　　:
'*  更新履歴　: 2010/04/06 Ver 10.4.6 SVF帳票対応 by 樋野
'************************************************************************

Dim xSql 
Dim xCnt

On Error Resume Next

	afGetDataS = false

'***------------------***
'***⑥総合計用明細作成***	'ｼﾞｰ、ｻﾞｰ以外のとき
'***------------------***

	select case Right(Session("PROCID"), 1)
		case  "0" 
			if agintHyouji = 0 then
				xSql = "INSERT INTO SVS_仕入先別仕入高推移 "
				xSql = xSql & "	SELECT '"
				xSql = xSql & agstrSessionID   & "','"
				xSql = xSql & agstrSystemDate  & "',"
				xSql = xSql & "	99999999,"								'企業CD
				xSql = xSql & xstrItemKigyoCD_L2 & "," 					'企業CDL
				xSql = xSql & xstrItemKigyoNM_L2 & ","					'企業名称L
				xSql = xSql & "	99999,"									'地区CD
				xSql = xSql & "'総合計',"								'地区名
				xSql = xSql & "	99999,"									'店舗CD
				xSql = xSql & "'総合計',"								'店舗名
				xSql = xSql & xstrItemKigyoDisp_R2 & ","				'企業名称R
				xSql = xSql & "	99999,"									'部門CD
				xSql = xSql & "'',"										'部門名
			
				'--優先出力指定
				if agintYusen = 1 then
					'自社仕入先CDを優先
					xSql = xSql & " case when M_企業仕入先.自社仕入先CD <> '' then "
					xSql = xSql & " isnull(right(M_企業仕入先.自社仕入先CD, 8),right(convert(varchar,S_仕入月次実績F.仕入先CD), 8)) else "
					xSql = xSql & " right(convert(varchar,S_仕入月次実績F.仕入先CD), 8) end as 仕入先CD, "
				else
					'仕入先CDを優先
					xSql = xSql & " right(convert(varchar,S_仕入月次実績F.仕入先CD), 8) as 仕入先CD, "
				end if

				xSql = xSql & "	MAX(M_企業仕入先.仕入先略称),"
	
				'--本部の時のみ本部単価使用
				if apblnFlgCalc = 0 then
					xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM1 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s1,"
					xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM2 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s2,"
					xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM3 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s3,"
					xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM4 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s4,"
					xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM5 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s5,"
					xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM6 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s6,"
					xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM7 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s7,"
					xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM8 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s8,"
					xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM9 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s9,"
					xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM10 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s10,"
					xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM11 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s11,"
					xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM12 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s12,"
				else
					xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM1 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s1,"
					xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM2 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s2,"
					xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM3 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s3,"
					xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM4 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s4,"
					xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM5 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s5,"
					xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM6 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s6,"
					xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM7 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s7,"
					xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM8 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s8,"
					xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM9 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s9,"
					xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM10 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s10,"
					xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM11 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s11,"
					xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM12 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s12,"
				end if
				
				xSql = xSql & "convert(varchar," & agstrKaishiM1 & "),"
				xSql = xSql & "convert(varchar," & agstrKaishiM2 & "),"
				xSql = xSql & "convert(varchar," & agstrKaishiM3 & "),"
				xSql = xSql & "convert(varchar," & agstrKaishiM4 & "),"
				xSql = xSql & "convert(varchar," & agstrKaishiM5 & "),"
				xSql = xSql & "convert(varchar," & agstrKaishiM6 & "),"
				xSql = xSql & "convert(varchar," & agstrKaishiM7 & "),"
				xSql = xSql & "convert(varchar," & agstrKaishiM8 & "),"
				xSql = xSql & "convert(varchar," & agstrKaishiM9 & "),"
				xSql = xSql & "convert(varchar," & agstrKaishiM10 & "),"
				xSql = xSql & "convert(varchar," & agstrKaishiM11 & "),"
				xSql = xSql & "convert(varchar," & agstrKaishiM12 & "),"
				xSql = xSql & "'" & apSyuName & "'"
				
				xSql = xSql & ", S_仕入月次実績F.仕入先CD as ASPIT仕入先CD ,"
				xSql = xSql & "'" & apstrKikan  & "'"
				xSql = xSql & " FROM "	
				xSql = xSql & "	S_仕入月次実績F, "
				xSql = xSql & "(SELECT WK_TBL.*, "
				xSql = xSql & "WK_企業_L.企業CD   AS 企業CD_L , "
				xSql = xSql & "WK_企業_L.企業略称 AS 企業略称_L," 
				xSql = xSql & "WK_企業_L.企業名称 AS 企業名称_L,"
				xSql = xSql & "WK_企業_R.企業CD   AS 企業CD_R, "
				xSql = xSql & "WK_企業_R.企業略称 AS 企業略称_R, "
				xSql = xSql & "WK_企業_R.企業名称 AS 企業名称_R "
				xSql = xSql & "FROM"
				xSql = xSql & "  (SELECT * FROM M_店舗) AS WK_TBL "
				xSql = xSql &     xstrJoinSql & ") AS WK_企業情報,"
				xSql = xSql & "M_企業仕入先,"
	
				'--地区指定時
				if agstrTani = 0 then
					xSql = xSql & "M_地区 "
				else
					xSql = xSql & "M_業態 "
				end if
				xSql = xSql & "WHERE "
				'--店舗指定時
				xSql = xSql & "	S_仕入月次実績F.企業CD = " & aglngKigyoCd & " AND "
				if apintTencd <> "0" then
					xSql = xSql & "	S_仕入月次実績F.店舗CD IN (" & apstrLoopTenpoCdCSV & ") AND "
				end if

				xSql = xSql & "	WK_企業情報.企業CD=S_仕入月次実績F.企業CD AND"
				xSql = xSql & "	WK_企業情報.店舗CD=S_仕入月次実績F.店舗CD AND"

				'--地区指定時
				if agstrTani = 0 then
					xSql = xSql & "	M_地区.企業CD=S_仕入月次実績F.企業CD AND"
					xSql = xSql & "	M_地区.地区CD=WK_企業情報.地区CD AND"
				else
					xSql = xSql & "	M_業態.企業CD=S_仕入月次実績F.企業CD AND"
					xSql = xSql & "	M_業態.業態CD=WK_企業情報.業態CD AND"
				end if

				xSql = xSql & "	S_仕入月次実績F.企業CD=M_企業仕入先.企業CD AND"
				xSql = xSql & "	S_仕入月次実績F.仕入先CD=M_企業仕入先.仕入先CD AND"
				xSql = xSql & "	S_仕入月次実績F.仕入年月 >= '" & agstrKaishiYM1 & "' AND "
				xSql = xSql & "	S_仕入月次実績F.仕入年月 <= '" & agstrKaishiYM12 & "'"
	
				xSql = xSql & " group by "
				xSql = xSql & "	S_仕入月次実績F.企業CD,"
				xSql = xSql & "	M_企業仕入先.自社仕入先CD, "
				xSql = xSql & "	S_仕入月次実績F.仕入先CD," 
				xSql = xSql & "	WK_企業情報.企業CD_L," 
				if xstrItemKigyoDisp_R2 <> "NULL" then
					xSql = xSql & 	xstrItemKigyoDisp_R2 & ","
				end if
				xSql = xSql & "	WK_企業情報.企業略称_L, " 
				xSql = xSql & "	WK_企業情報.企業名称_L " 
				
				objConn.execute xSql,xCnt
				
				'エラー
				if err <> 0 then	
					call asErrorHTML(1)
					call csOutputLogTxt(err.number, "afGetData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gsr100")
					exit function
				end if
			
				xAllCnt = xAllCnt + xCnt

			end if


'***------------------***
'***⑥総合計用明細作成***	'ｼﾞｰ、ｻﾞｰのとき
'***------------------***
		case  "1" , "2"  , "3"  
			if agintHyouji = 0 then
				xSql = "INSERT INTO SVS_仕入先別仕入高推移 "
				xSql = xSql & "	SELECT '"
				xSql = xSql & agstrSessionID   & "','"
				xSql = xSql & agstrSystemDate  & "',"
				xSql = xSql & "	99999999,"							'企業CD
				xSql = xSql & " 99999999" & "," 					'企業CDL
				xSql = xSql & "''" & ","							'企業名称L
				xSql = xSql & "	99999,"								'地区CD
				xSql = xSql & "'総合計',"							'地区名
				xSql = xSql & "	99999,"								'店舗CD
				xSql = xSql & "'総合計',"							'店舗名
				xSql = xSql & "''" & ","							'企業名称R
				xSql = xSql & "	99999,"								'部門CD
				xSql = xSql & "'',"									'部門名
		
				'--優先出力指定
				if agintYusen = 1 then
					'自社仕入先CDを優先
					xSql = xSql & " case when M_企業仕入先.自社仕入先CD <> '' then "
					xSql = xSql & " isnull(right(M_企業仕入先.自社仕入先CD, 8),right(convert(varchar,S_仕入月次実績F.仕入先CD), 8)) else "
					xSql = xSql & " right(convert(varchar,S_仕入月次実績F.仕入先CD), 8) end as 仕入先CD, "
				else
					'仕入先CDを優先
					xSql = xSql & " right(convert(varchar,S_仕入月次実績F.仕入先CD), 8) as 仕入先CD, "
				end if

				xSql = xSql & "	MAX(M_企業仕入先.仕入先略称),"

				'--本部の時のみ本部単価使用
				if apblnFlgCalc = 0 then
					xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM1 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s1,"
					xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM2 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s2,"
					xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM3 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s3,"
					xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM4 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s4,"
					xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM5 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s5,"
					xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM6 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s6,"
					xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM7 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s7,"
					xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM8 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s8,"
					xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM9 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s9,"
					xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM10 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s10,"
					xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM11 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s11,"
					xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM12 & "' then S_仕入月次実績F.仕入実績金額 else 0 end) as s12,"
				else
					xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM1 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s1,"
					xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM2 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s2,"
					xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM3 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s3,"
					xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM4 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s4,"
					xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM5 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s5,"
					xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM6 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s6,"
					xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM7 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s7,"
					xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM8 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s8,"
					xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM9 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s9,"
					xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM10 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s10,"
					xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM11 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s11,"
					xSql = xSql & "	sum(case when S_仕入月次実績F.仕入年月 = '" & agstrKaishiYM12 & "' then S_仕入月次実績F.店舗仕入実績金額 else 0 end) as s12,"
				end if
					
				xSql = xSql & "convert(varchar," & agstrKaishiM1 & "),"
				xSql = xSql & "convert(varchar," & agstrKaishiM2 & "),"
				xSql = xSql & "convert(varchar," & agstrKaishiM3 & "),"
				xSql = xSql & "convert(varchar," & agstrKaishiM4 & "),"
				xSql = xSql & "convert(varchar," & agstrKaishiM5 & "),"
				xSql = xSql & "convert(varchar," & agstrKaishiM6 & "),"
				xSql = xSql & "convert(varchar," & agstrKaishiM7 & "),"
				xSql = xSql & "convert(varchar," & agstrKaishiM8 & "),"
				xSql = xSql & "convert(varchar," & agstrKaishiM9 & "),"
				xSql = xSql & "convert(varchar," & agstrKaishiM10 & "),"
				xSql = xSql & "convert(varchar," & agstrKaishiM11 & "),"
				xSql = xSql & "convert(varchar," & agstrKaishiM12 & "),"
				xSql = xSql & "'" & apSyuName & "'"
					
				xSql = xSql & ", S_仕入月次実績F.仕入先CD as ASPIT仕入先CD ,"
				xSql = xSql & "'" & apstrKikan  & "'"
				xSql = xSql & " FROM "	
				xSql = xSql & "	S_仕入月次実績F, "
				xSql = xSql & "(SELECT WK_TBL.*, "
				xSql = xSql & "WK_企業_L.企業CD   AS 企業CD_L , "
				xSql = xSql & "WK_企業_L.企業略称 AS 企業略称_L," 
				xSql = xSql & "WK_企業_L.企業名称 AS 企業名称_L," 
				xSql = xSql & "WK_企業_R.企業CD   AS 企業CD_R, "
				xSql = xSql & "WK_企業_R.企業略称 AS 企業略称_R, "
				xSql = xSql & "WK_企業_R.企業名称 AS 企業名称_R "
				xSql = xSql & "FROM"
				xSql = xSql & "  (SELECT * FROM M_店舗) AS WK_TBL "
				xSql = xSql &     xstrJoinSql & ") AS WK_企業情報,"
				xSql = xSql & "M_企業仕入先,"
	
				'--地区指定時
				if agstrTani = 0 then
					xSql = xSql & "M_地区 "
				else
					xSql = xSql & "M_業態 "
				end if
				xSql = xSql & "WHERE "
				xSql = xSql & " Convert(Numeric,  Right('0000000' + Convert(Varchar, S_仕入月次実績F.企業CD) ,8)"
				xSql = xSql & "                       + Right('000' + Convert(Varchar, S_仕入月次実績F.店舗CD), 4) ) IN (" & xstrReqSelTenpoCSV & ")"
				xSql = xSql & " AND "
				xSql = xSql & "	WK_企業情報.企業CD=S_仕入月次実績F.企業CD AND"
				xSql = xSql & "	WK_企業情報.店舗CD=S_仕入月次実績F.店舗CD AND"

				'--地区指定時
				if agstrTani = 0 then
					xSql = xSql & "	M_地区.企業CD=S_仕入月次実績F.企業CD AND"
					xSql = xSql & "	M_地区.地区CD=WK_企業情報.地区CD AND"
				else
					xSql = xSql & "	M_業態.企業CD=S_仕入月次実績F.企業CD AND"
					xSql = xSql & "	M_業態.業態CD=WK_企業情報.業態CD AND"
				end if

				xSql = xSql & "	S_仕入月次実績F.企業CD=M_企業仕入先.企業CD AND"
				xSql = xSql & "	S_仕入月次実績F.仕入先CD=M_企業仕入先.仕入先CD AND"
				xSql = xSql & "	S_仕入月次実績F.仕入年月 >= '" & agstrKaishiYM1 & "' AND "
				xSql = xSql & "	S_仕入月次実績F.仕入年月 <= '" & agstrKaishiYM12 & "'"
	
				xSql = xSql & " group by "
				if agintYusen = 1 then		'自社仕入先CDを優先
 					xSql = xSql & "	M_企業仕入先.自社仕入先CD, "
					xSql = xSql & "	S_仕入月次実績F.仕入先CD "
 				else						'仕入先CDを優先
					xSql = xSql & "	S_仕入月次実績F.仕入先CD " 
				end if

				objConn.execute xSql,xCnt

				'エラー
				if err <> 0 then
					call asErrorHTML(1)
					call csOutputLogTxt(err.number, "afGetData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gsr100")
					exit function
				end if
			end if
			xAllCnt = xAllCnt + 1

		end select

	afGetDataS = true

end function
%>

<%
function afKigyoInfoGet()
'************************************************************************
'*  関数名　　: function afKigyoInfoGet
'*  版数　　　: 001
'*  機能概要　: 企業情報取得
'*  引数　　　: 無し
'*  戻り値　　: true;成功 false;失敗
'*  備考　　　:
'*  更新履歴　: 2010/04/06 Ver 10.4.6 新規作成 by 樋野
'************************************************************************
	Dim xSql
	Dim xCnt

	afKigyoInfoGet = false

	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(aglngKigyoCd, aglngTenpoCd, agstrHonbu, _
							"WK_TBL", "企業CD", "店舗CD", _
							xstrJoinSql, _
							xstrItemKigyoCD_L, xstrItemKigyoNM_L, _
							xstrItemKigyoDisp_R, xstrItemTenpoNM, _
							false) Then
		'エラー
		call asErrorHTML(1)
		Call csOutputLogTxt(err.number, "afKigyoInfoGet(meisai.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error","gsr100")

		Exit Function
	End If
	
	'----------------------------------------------
	'　帳票表示設定を取得2
	'----------------------------------------------
	If Not cfGetRptDispConf2(aglngKigyoCd, aglngTenpoCd, agstrHonbu, _
							"WK_企業情報", "企業CD", "店舗CD", _
							xstrJoinSql2, _
							xstrItemKigyoCD_L2, xstrItemKigyoNM_L2, _
							xstrItemKigyoDisp_R2, xstrItemTenpoNM2, _
							false) Then
		'エラー
		call asErrorHTML(1)
		Call csOutputLogTxt(err.number, "afKigyoInfoGet(meisai.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error","gsr100")

		Exit Function
	End If	

	afKigyoInfoGet = true

end function
%>

<%
Function cfGetRptDispConf2(vKigyoCd, vTenpoCd, vUserKbn, vDataTableName, vJoinItemNameKigyo, vJoinItemNameTenpo _
						, ByRef rstrJoinSql2, ByRef rstrItemKigyoL_CD2, ByRef rstrItemKigyoL_NM2, ByRef rstrItemKigyoR_Disp2 _
						, ByRef rstrItemTenpoNM2, vFlgConnectDB)
'*******************************************************************************************************************
'*  関数名　　: Sub cfGetRptDispConf2()
'*  版数　　　: 001
'*  機能概要　: 帳票表示設定を取得する
'*  引数　　　: vKigyoCd            : 企業CD
'*			  : vTenpoCd            : 店舗CD
'*			  : vUserKbn            : 利用者区分
'*			  : vDataTableName      : 結合対象テーブル名
'*			  : vJoinItemNameKigyo2 : 結合対象テーブル内の企業CDを保持する項目名
'*			  : vJoinItemNameTenpo2 : 結合対象テーブル内の店舗CDを保持する項目名
'*			  : rstrJoinSql2        : (OUT)帳票表示設定情報取得用の結合SQL
'*			  : rstrItemKigyoL_CD2  : (OUT)表示項目名_企業LCD
'*			  : rstrItemKigyoL_NM2  : (OUT)表示項目名_企業L名称
'*			  : rstrItemKigyoR_Disp2 : (OUT)表示項目名_企業R
'*			  : rstrItemTenpoNM2    : (OUT)表示項目名_店舗名称
'*			  : vFlgConnectDB       : DB接続ﾌﾗｸﾞ(True:接続する、接続しない)
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2010/04/06 Ver001 新規作成 by 樋野
'*******************************************************************************************************************
'	Dim xSql
	Dim xDataCnt
	Dim xDataTbl()
	Dim xblnZeeTenpo
	Dim xblnZarTenpo
	
	cfGetRptDispConf2 = False
	
On Error Resume Next
	
	'ﾃﾞﾌｫﾙﾄ値をｾｯﾄ
	xblnZeeTenpo = False
	xblnZarTenpo = False
	rstrItemKigyoL_CD2  = "WK_企業情報.企業CD_L"
	rstrItemKigyoL_NM2  = "WK_企業情報.企業略称_L"
	rstrItemTenpoNM2    = "WK_企業情報.店舗名称"

	If vUserKbn <> "4" Then
		'店舗ﾕｰｻﾞ以外の場合
		Select Case Right(Trim(CStr(SESSION("PROCID"))), 1)
			Case "0"	'通常
				rstrItemKigyoR_Disp2 = "NULL"
			Case "1"	'ｼﾞｰ
				rstrItemKigyoR_Disp2 = "'企業(R)  : ' + Convert(Varchar, WK_企業情報.企業CD_R) + '  '"
			Case "2"	'ｻﾞｰ
				rstrItemKigyoR_Disp2 = "'企業(E)  : ' + Convert(Varchar, WK_企業情報.企業CD_R) + '  '"
			Case "3"	'SVR
				rstrItemKigyoR_Disp2 = "NULL"
				rstrItemTenpoNM2     = "CASE WHEN " & vDataTableName & "." & vJoinItemNameKigyo & " = " & vKigyoCd & " THEN WK_企業情報.店舗名称 ELSE WK_企業情報.店舗名称 + '(' + WK_企業情報.企業名称_R + ')' END"
			Case Else	'ｼﾞｰ
		End Select
	Else
		'店舗ﾕｰｻﾞの場合
		xSql = ""
		xSql = xSql & "SELECT FCｵｰﾅｰ企業CD"
		xSql = xSql & "     , FCｻﾞｰ企業CD"
		xSql = xSql & "  FROM M_店舗"
		xSql = xSql & " WHERE 企業CD = " & vKigyoCd
		xSql = xSql & "   AND 店舗CD = " & vTenpoCd
		xSql = xSql & "   AND 真FC区分 = 1"
		xSql = xSql & "   AND ((FCｵｰﾅｰ企業CD <> 0) OR (FCｻﾞｰ企業CD <> 0))"
		Select Case cfMkArraySearchData(xSql, xDataCnt, xDataTbl, vFlgConnectDB)
			Case SQL_NG
				Exit Function
			Case SQL_DATA_NONE
				rstrItemKigyoR_Disp2 = "NULL"
			Case SQL_SUCCESS
				xblnZeeTenpo = (Trim(CStr(xDataTbl(0, 0))) <> "0")
				xblnZarTenpo = (Not xblnZeeTenpo)
				rstrItemKigyoR_Disp2 = "'企業(R)  : ' + Convert(Varchar, WK_企業情報.企業CD_R) + '  '"
		End Select
	End If

	'SQL作成
	xSql = ""
	xSql = xSql & "SELECT 表示ﾌﾗｸﾞL"
	xSql = xSql & "     , 表示名称区分L"
	xSql = xSql & "     , 表示ﾌﾗｸﾞR"
	xSql = xSql & "     , 表示名称区分R"
	xSql = xSql & "  FROM (SELECT M_帳票表示設定.*"
	xSql = xSql & "          FROM M_帳票表示設定 WITH(NOLOCK)"
	xSql = xSql & "         WHERE EXISTS"
	xSql = xSql & "               (SELECT *"
	xSql = xSql & "                  FROM M_帳票表示設定 WK_企業情報 WITH(NOLOCK) "
	xSql = xSql & "                 WHERE M_帳票表示設定.企業CD     = WK_企業情報.企業CD"
	xSql = xSql & "                   AND (   WK_企業情報.店舗CD = " & vTenpoCd
	xSql = xSql & "                        OR WK_企業情報.店舗CD = 0"
	xSql = xSql & "                       )"
	xSql = xSql & "                HAVING M_帳票表示設定.店舗CD = MAX(WK_企業情報.店舗CD)"
	xSql = xSql & "               )"
	xSql = xSql & "       ) M_帳票表示設定"
	xSql = xSql & " WHERE 企業CD = " & vKigyoCd
	xSql = xSql & "   AND (   店舗CD = 0"
	xSql = xSql & "        OR 店舗CD = " & vTenpoCd
	xSql = xSql & "       )"

	'SQL実行
	Select Case cfMkArraySearchData(xSql, xDataCnt, xDataTbl, vFlgConnectDB)
		Case SQL_NG
			Exit Function
		Case SQL_DATA_NONE
			If (rstrItemKigyoR_Disp2 <> "NULL") Then
				rstrItemKigyoR_Disp2 = rstrItemKigyoR_Disp2 + " + WK_企業情報.企業略称_R"
			End If
		Case SQL_SUCCESS
			If (rstrItemKigyoL_CD2 <> "NULL") Then
				If (CInt(Trim(xDataTbl(0, 0))) = 0) Then
					rstrItemKigyoL_CD2 = "NULL"
					rstrItemKigyoL_NM2 = "NULL"
				Else
					If Trim(xDataTbl(1, 0)) = "0" Then
						rstrItemKigyoL_NM2 = "WK_企業情報.企業名称_L"
					End If
				End If
			End If
			If (rstrItemKigyoR_Disp2 <> "NULL") Then
				If (CInt(Trim(xDataTbl(2, 0))) = 0) Then
					rstrItemKigyoR_Disp2 = "NULL"
				Else
					If Trim(xDataTbl(3, 0)) = "0" Then
						rstrItemKigyoR_Disp2 = rstrItemKigyoR_Disp2 + " + WK_企業情報.企業名称_R"
					Else
						rstrItemKigyoR_Disp2 = rstrItemKigyoR_Disp2 + " + WK_企業情報.企業略称_R"
					End If
				End If
			End If
	End Select

	'左右の企業CDが同じ場合、右の企業名は非表示
	If rstrItemKigyoR_Disp2 <> "NULL" Then
		rstrItemKigyoR_Disp2 = " CASE WHEN WK_企業情報.企業CD_L = WK_企業情報.企業CD_R THEN NULL ELSE " & rstrItemKigyoR_Disp2 & " END "
	End If
	
	'正常終了
	cfGetRptDispConf2 = True
End Function
%>

<%
function afOpenRpt()
'************************************************************************
'*  関数名　　: sub afOpenRpt() 
'*  版数　　　: 001
'*  機能概要　: レポート表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/02/17 Ver 9.2.17 新規作成 by 北原
'*          　: 2010/04/06 Ver 10.4.6 SVF帳票対応 by 樋野
'************************************************************************
Dim xSql
Dim xobjSvf

	'ﾜｰｸ抽出SQL
	xSql = "select * ,"
	xSql = xSql & agstrTani & " as 出力単位 ,"
	xSql = xSql & " RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('00000' + CONVERT(Varchar,地区CD), 5) AS 改ページキー "
	xSql = xSql & "from SVS_仕入先別仕入高推移"
	xSql = xSql & " where SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & " and 作成日時 = '" & agstrSystemDate & "'"
	xSql = xSql & " order by 企業CD, 地区CD, 店舗CD, convert(int,部門CD), case when isnumeric(仕入先CD) = 1 then 0 else 1 end, "
	xSql = xSql & " case when isnumeric(仕入先CD)=1 then replicate('0',38-DATALENGTH(仕入先CD))+ 仕入先CD else 仕入先CD end "

	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, true)
		Case SQL_NG
			'SQLエラー
			call asErrorHTML(SQL_NG)
			Call csOutputLogTxt(err.number, "afOpenRpt(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gsr100")
			Exit Function
		Case SQL_DATA_NONE
			'データ無し
			call asErrorHTML(SQL_DATA_NONE)
			Exit Function
	End Select

	'☆☆☆☆　Status表示　☆☆☆☆
		call csSetPGSTATUS_Bar(3)
	'☆☆☆☆　Status表示　☆☆☆☆	
				
	'帳票エンジンのオブジェクト生成												     
	Set xobjSvf = New SvfAccessor

	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "gsr100.xml"
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")

	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing

 	'操作監視履歴(検索終了)
	if (bRunSuccess and PG_KANSHI="ON") then
		call cfSrchWriteEndLog(true, agstrSystemDate)
	end If

	call csSetPGSTATUS_F()
	call csClsPGSTATUS()


%>
<script language="javascript">
<!--

	//２重クリック防止
	afCommandOK();
	
//-->
</script>
<%

	'帳票表示HTMLの生成
	if bRunSuccess then
		call SendActiveXHTML_PDF(false, "parent.fraCommand.afPreview();")
	else
		call SendRunReportError()
	end if
	call CloseAndCleanup()
				

   'データベース接続解除
	call cfCloseDatabase

end function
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
'*  更新履歴　:2001/03/30 Ver 001 版数を001とする  by 白石
'************************************************************************
	
	Dim apstrMsg  'エラーメッセージ
	
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()

	'エラー分別
	select case apintError
		case 0
			apstrMsg = "検索データはありませんでした"
		case 1
			apstrMsg = "(処理がタイムアウトになりました,時間をおいて再度実行してください)"
		case SQL_DATA_NONE
			apstrMsg = "検索データはありませんでした"
		Case SQL_NG
			apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select
	
	'HTML作成
%>
<!--	<body onload="setTimeout('csClrRPTSTATUS()',3000)"> -->
	<body onload="afCommandOK();">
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
	' 操作監視履歴に処理終了を記録
	If CStr(apintError) <> "0" And PG_KANSHI = "ON" Then
		Call cfSrchWriteEndLog(false, agstrSystemDate)
	End If
end sub
%>
