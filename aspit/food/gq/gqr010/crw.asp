<%@ Language=VBScript %>
<% option explicit%>
<%
'************************************************************************
'*  ファイル名  : crw.asp
'*  機能概要    : 帳票プレビュー表示
'*  備考        :
'*  更新履歴    : 2007/11/30 Rev 7.11.30 新規作成  by 弥富 → 山村
'*              : 2008/01/30 Rev 8.1.30 バグ修正  by 山村
'*              : 2008/06/03 Rev 8.6.3 反応率のバグ修正　by大庭
'*              : 2008/06/27 Rev 8.6.27 反応率ありのときも計画ONLYのデータを表示するよう変更 by 大庭
'*              : 2010/04/19 Rev 10.4.19  SVF対応 by 弓山
'*              : 2010/06/08 Rev 10.6.8 販促計画が複数件(担当者違い)時のエラー修正 by M.Iiduka
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************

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
<link rel="StyleSheet" type="text/css" href="<% = GI_STYLESHEET %>">

<script language="javascript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//プレビュー実行後のコマンド画面の変更処理(検索データ有り) → プレビューボタン使用可能
function CommandRedrawOK()
{
	parent.fraCommand.imgKensaku.removeAttribute("disabled");
	parent.fraCommand.imgKensaku.src="../images/preview.gif";
}

//-->
</script>
<%

Dim agstrSessionID		'ｾｯｼｮﾝID
Dim agstrUserID			'ﾕｰｻﾞｰID
Dim agintTenpoKbn		'店舗区分（0:店舗 1:本部 2:配送部門）
Dim agstrDateTime		'作成日時

Dim agstrPrcID			'GQR010;通常 GQR011;FCｼﾞｰ GQR012;FCｻﾞｰ GAR013;SVR
Dim agstrFromDate		'開始日（yyyy/mm/dd）
Dim agstrToDate			'終了日（yyyy/mm/dd）
Dim agstrFromToDate		'対象範囲(ワーク出力用 yyyy年mm月dd日～yyyy年mm月dd日)

Dim apintWkCnt
dim apintWkCntloop

Dim apstrTenpoCd				'選択店舗CD
Dim apstrKigyoCd				'選択企業CD
Dim apstrKigyoKbn				'企業区分

Dim aglngKigyoCd				'引継企業CD
Dim aglngTenpoCd				'引継店舗CD
Dim apintKigyoCdLoopCnt			'企業CDﾙｰﾌﾟの回数 - 1
Dim aparrKigyoLoopDataTbl		'企業CDﾙｰﾌﾟの配列
Dim aparrTenpoCSVLoopDataTbl	'企業CDﾙｰﾌﾟで処理対象となる店舗CDCSVの配列

Dim apintError 

'データ抽出用
Dim agstrSQL			'抽出用SQL


	call Main

Sub Main()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　　　: 2007/11/30 Rev 7.11.30 新規作成  by 弥富 → 山村
'************************************************************************
	Dim xIdxKigyo		'企業毎ループ用Idx
	Dim xOldTenpoCd
	Dim xKigyoCd
	Dim xFlg            'データ存在チェック用フラグ

	'セッションチェック
	if not cfSessionChk then exit sub

	agstrSessionID = session.SessionID			'ｾｯｼｮﾝID
	agintTenpoKbn  = Request("hidTenpoKbn")     '店舗区分
	agstrDateTime  = cfSetDatetime			    '現在日時
	agstrPrcID     = Request("hidProcId")		'GQR010;通常 GQR011;FCｼﾞｰ GQR012;FCｻﾞｰ GAR013;SVR
	
	apstrKigyoCd	= Trim(CStr(Session("wk_ComCD")))				'企業CD
	apstrTenpoCd	= Trim(CStr(Session("wk_BrcCD")))				'店舗CD
	apstrKigyoKbn   = Trim(CStr(Session("wk_ComType")))				'企業区分
	
	call csSetPGSTATUS_H()
	apcntStatus = 20
	
	'データベース接続
	if not cfConnectDatabase then
		call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
		exit sub
	end if
	
	' 操作監視履歴に開始を記録
	if PG_KANSHI = "ON" then
		call cfSrchWriteLog(false, agstrDateTime)
	end If

	'抽出範囲取得（yyyy/mm/dd）
	agstrFromDate  = Cstr(Request("selHizuke_StartY")) & "/" & _
				     right("0"& Cstr(Request("selHizuke_StartM")),2) & "/" & _
				     right("0"& Cstr(Request("selHizuke_StartD")),2)
	agstrToDate    = Cstr(Request("selHizuke_EndY")) & "/" & _
				     right("0"& Cstr(Request("selHizuke_EndM")),2) & "/" & _
				     right("0"& Cstr(Request("selHizuke_EndD")),2)
	'抽出範囲取得(ワーク出力用 yyyy年mm月dd日～yyyy年mm月dd日)
	agstrFromToDate = left(agstrFromDate,4) & "年" & mid(agstrFromDate,6,2) & "月" & right(agstrFromDate,2) & "日～" & _
					  left(agstrToDate,4) & "年" & mid(agstrToDate,6,2) & "月" & right(agstrToDate,2) & "日"
	
	
	'☆☆☆☆　Status表示　☆☆☆☆
	call csSetPGSTATUS_Bar(2)
	'☆☆☆☆　Status表示　☆☆☆☆
	
	apintWkCnt=0
	'対象データ取得
	if Not(afWkIns()) then
		call asMsgHTML("WKテーブルの作成に失敗しました","")
		exit sub
	end if
	if apintWkCntloop>0 then
		xFlg=true
	end if
	
	'1件も該当データがなかった場合
	if xFlg = false then 
		if PG_KANSHI = "ON" Then
			' 操作監視履歴意終了を出力
			call cfSrchWriteEndLog(true, agstrDateTime)
		end If
		call asMsgHTML("検索データはありませんでした","")
		exit sub
	end if
	
	'ワークテーブル更新
	If (afUpdateWkData = False) Then
		call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
		Exit Sub
	End If
	
	'レポート表示	
	call afReportHTML

end sub
%>

<%
Function afWkIns()
'************************************************************************
'*  関数名　　: Function afWkIns
'*  版数　　　: 001
'*  機能概要　: 処理対象のデータを取得
'*  引数　　　: 無し
'*  戻り値　　: SQL_DATA_NONE ﾃﾞｰﾀ無し,SQL_NG 異常終了 SQL_SUCCESS 成功
'*  備考　　　:
'*  更新履歴　: 2007/11/19 Rev 7.11.19 新規作成  by 弥富 → 山村
'*  更新履歴　: 2008/06/03 Rev 8.6.3 反応率のバグ修正　by大庭
'*  更新履歴　: 2008/06/27 Rev 8.6.27 反応率ありのときも計画ONLYのデータを表示するよう変更 by 大庭
'*  更新履歴　: 2009/07/30 Rev 9.7.30 販促ﾁﾗｼJOIN条件のバグ修正 by 大庭
'*  更新履歴　: 2009/08/27 Rev 9.8.27 一部をafcreatedataに分離
'*  更新履歴　: 2010/04/19 Rev 10.4.19  SVF対応 by 弓山
'************************************************************************ 
Dim xTenpoCd

Dim xFcKigyoCd		'FC企業
Dim XFcKigyoNm		'FC企業名称
Dim xWhere			'ﾃﾞｰﾀ絞込み条件
Dim xKigyoCd		'

'Rev9,8,24
Dim xint			'テーブル作成インデックス
Dim xkigyo			'選択企業
Dim apTenpotbl		'店舗テーブル

Dim xIdx			'ﾙｰﾌﾟｶｳﾝﾀ			

xint=0
'by Seike

'on error resume next

	afWkIns=false

	'対象店舗CD取得
	xTenpoCd=Request("selTenpo")
'	select case agstrPrcID
'	case "GQR010"
'		xFcKigyoCd=0
'		XFcKigyoNm="''"
'		xWhere = " WHERE 企業CD=" & Session("Wk_ComCD")
'		if left(xTenpoCd,8)<>"NOSELECT" then
'			xWhere = xWhere & " AND 店舗CD IN (" & xTenpoCd & ")"
'		end if
'		xKigyoCd = Session("Wk_ComCD")
'		call afCreatedata(xFcKigyoCd,XFcKigyoNm,xWhere,xKigyoCd,afWkIns)

'	case "GQR011"
'		if left(xTenpoCd,8)<>"NOSELECT" then
'			apTenpotbl = Split(Request("selTenpo"),", ")
'			if not Request("selKigyo")=0 then
'				Do until xInt = ubound(apTenpotbl)+1
'					if xint=0 then
'						xTenpoCd = cint(right(apTenpotbl(xInt),4))
'					else
'						xTenpoCd = xTenpoCd & "," & cint(right(apTenpotbl(xInt),4))
'					end if
'					xint =xint + 1
'				loop
'			end if
'			if Request("selKigyo")=0 then
'				xWhere = " WHERE RIGHT('0000000'+convert(varchar,企業CD),8)+RIGHT('000'+convert(varchar,店舗CD),4) "
'				xWhere = xWhere & " IN (" &  xTenpoCd  & ")"
'				xKigyoCd = "SELECT 企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & Session("Wk_ComCD") 
'			else
'				xKigyoCd = Request("selKigyo")
'				xWhere = " WHERE 企業CD=" & Request("selKigyo")
'				xWhere = xWhere & " AND 店舗CD IN (" & xTenpoCd & ")"
'			end if
'			xFcKigyoCd=Session("Wk_ComCD")
'			XFcKigyoNm="'企業(E)：" & xFcKigyoCd & " ' + (SELECT 企業略称 FROM M_企業 WHERE 企業CD=" & xFcKigyoCd & ")"
'			call afCreatedata(xFcKigyoCd,XFcKigyoNm,xWhere,xKigyoCd,afWkIns)
'		else
'			if Request("selKigyo")=0 then
'				xWhere = " WHERE RIGHT('0000000'+convert(varchar,企業CD),8)+RIGHT('000'+convert(varchar,店舗CD),4) "
'				xWhere = xWhere & " IN (SELECT RIGHT('0000000'+convert(varchar,企業CD),8)+RIGHT('000'+convert(varchar,店舗CD),4) "
'				xWhere = xWhere & " FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & Session("Wk_ComCD") & ")"
'				xKigyoCd = "SELECT 企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & Session("Wk_ComCD") 
'			else
'				xWhere = " WHERE 企業CD=" & Request("selKigyo")
'				xKigyoCd = Request("selKigyo")
'			end if
'			xWhere = xWhere & " AND 店舗CD IN (SELECT 店舗CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & Session("Wk_ComCD") & ")"
'			xKigyoCd = "SELECT 企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & Session("Wk_ComCD") 
'			xFcKigyoCd=Session("Wk_ComCD")
'			XFcKigyoNm="'企業(E)：" & xFcKigyoCd & " ' + (SELECT 企業略称 FROM M_企業 WHERE 企業CD=" & xFcKigyoCd & ")"
'			call afCreatedata(xFcKigyoCd,XFcKigyoNm,xWhere,xKigyoCd,afWkIns)
'		end if
'	case "GQR012"
'		if left(xTenpoCd,8)<>"NOSELECT" then
'			apTenpotbl = Split(Request("selTenpo"),", ")
'			if Request("selKigyo")=0 then
'				Do until xInt = ubound(apTenpotbl)+1
'					if clng(left(apTenpotbl(xInt),8))=0 then
'						if xint=0 then
'							xTenpoCd = Session("Wk_ComCD") & right(apTenpotbl(xInt),4)
'						else
'							xTenpoCd = xTenpoCd & "," & Session("Wk_ComCD") & right(apTenpotbl(xInt),4)
'						end if
'					else
'						if xint=0 then
'							xTenpoCd = apTenpotbl(xInt)
'						else
'							xTenpoCd = xTenpoCd & "," & apTenpotbl(xInt)
'						end if
'					end if
'					xint =xint + 1
'				loop
'			else
'				Do until xInt = ubound(apTenpotbl)+1
'					if xint=0 then
'						xTenpoCd = cint(right(apTenpotbl(xInt),4))
'					else
'						xTenpoCd = xTenpoCd & "," & cint(right(apTenpotbl(xInt),4))
'					end if
'					xint =xint + 1
'				loop
'			end if
'			if Request("selKigyo")=0 then
'				xWhere = " WHERE RIGHT('0000000'+convert(varchar,企業CD),8)+RIGHT('000'+convert(varchar,店舗CD),4) "
'				xWhere = xWhere & " IN (" &  xTenpoCd  & ")"
'				xKigyoCd = "SELECT 企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & Session("Wk_ComCD") & " OR 企業CD=" & Session("Wk_ComCD") 
'			else
'				xWhere = " WHERE 企業CD=" & Request("selKigyo")
'				xKigyoCd = Request("selKigyo")
'				xWhere = xWhere & " AND 店舗CD IN (" & xTenpoCd & ")"
'			end if
'			xFcKigyoCd=Session("Wk_ComCD")
'			XFcKigyoNm="'企業(R)：" & xFcKigyoCd & " ' + (SELECT 企業略称 FROM M_企業 WHERE 企業CD=" & xFcKigyoCd & ")"
'			call afCreatedata(xFcKigyoCd,XFcKigyoNm,xWhere,xKigyoCd,afWkIns)
'		else
'			if Request("selKigyo")=0 then
'				xWhere = " WHERE (RIGHT('00000000'+convert(varchar,企業CD),8)+RIGHT('0000'+convert(varchar,店舗CD),4) IN (SELECT RIGHT('00000000'+convert(varchar,convert(varchar,企業CD)),8)+RIGHT('0000'+convert(varchar,店舗CD),4) FROM M_店舗 WHERE FCｻﾞｰ企業CD=" & Session("Wk_ComCD") & ")"
'				xWhere = xWhere & " OR 企業CD = " & Session("Wk_ComCD") & ")"
'				xKigyoCd = "SELECT 企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & Session("Wk_ComCD") & " OR 企業CD=" & Session("Wk_ComCD") 
'			else
'				xWhere = " WHERE 企業CD=" & Request("selKigyo")
'				xWhere = xWhere & " AND 店舗CD IN (SELECT 店舗CD FROM M_店舗 WHERE FCｻﾞｰ企業CD=" & Session("Wk_ComCD") & ")"
'				xKigyoCd = Request("selKigyo")
'			end if
'			xFcKigyoCd=Session("Wk_ComCD")
'			XFcKigyoNm="'企業(R)：" & xFcKigyoCd & " ' + (SELECT 企業略称 FROM M_企業 WHERE 企業CD=" & xFcKigyoCd & ")"
'			call afCreatedata(xFcKigyoCd,XFcKigyoNm,xWhere,xKigyoCd,afWkIns)
'		end if
		
'	case "GQR013"
	
		'if left(xTenpoCd,8)="NOSELECT" then
			'xWhere = " WHERE (RIGHT('0000000'+convert(varchar,企業CD),8)+RIGHT('000'+convert(varchar,店舗CD),4) IN (SELECT RIGHT('0000000'+convert(varchar,企業CD),8)+RIGHT('000'+convert(varchar,店舗CD),4) FROM M_SVR担当店舗 WHERE ﾛｸﾞｲﾝ企業CD=" & Session("Wk_ComCD") & " AND ﾛｸﾞｲﾝﾕｰｻﾞID='" & Session("LogonID") & "'))"
		'else
		'	xWhere = " WHERE (RIGHT('0000000'+convert(varchar,企業CD),8)+RIGHT('000'+convert(varchar,店舗CD),4) IN (" & xTenpoCd & "))"
		'end if
		
		'xKigyoCd = " SELECT RIGHT('0000000'+convert(varchar,企業CD),8) FROM M_SVR担当店舗 WHERE ﾛｸﾞｲﾝ企業CD=" & Session("Wk_ComCD") & " AND ﾛｸﾞｲﾝﾕｰｻﾞID='" & Session("LogonID") & "' GROUP BY RIGHT('0000000'+convert(varchar,企業CD),8) "
	
'	End select


		
	If Not afSetOutputKigyoTenpo() Then
		Exit Function
	End If
		
		'----------------------------------------------
	'　企業毎ループでワーク登録処理実行
	'----------------------------------------------
	'▽▽▽▽ 企業毎ループここから ▽▽▽▽
	For xIdx = 0 To (apintKigyoCdLoopCnt - 1)
	
		'処理対象企業CD、店舗CDのセット
		
		aglngKigyoCd = aparrKigyoLoopDataTbl(xIdx)
		aglngTenpoCd = aparrTenpoCSVLoopDataTbl(xIdx)
		
		xWhere = " WHERE 企業CD=" & aglngKigyoCd

		if agstrPrcID = "GQR010" then
			if left(xTenpoCd,8)<>"NOSELECT" then
				xWhere = xWhere & " AND 店舗CD IN (" & aglngTenpoCd & ")"
			end if
		else
			xWhere = xWhere & " AND 店舗CD IN (" & aglngTenpoCd & ")"
		end if
		
		xKigyoCd = aglngKigyoCd
		
		xFcKigyoCd=0
		XFcKigyoNm=""
		call afCreatedata(xFcKigyoCd,XFcKigyoNm,xWhere,xKigyoCd,afWkIns)
	
	Next
	
	
	'if afWkIns=true then
	'	call cfCloseDatabase
	'end if
	
	'☆☆☆☆　Status表示　☆☆☆☆
	call csSetPGSTATUS_Bar(2)
	'☆☆☆☆　Status表示　☆☆☆☆

end function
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
'*  更新履歴　: 2010/04/24 Ver 001 版数を001とする by 弓山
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
			Call csOutputLogTxt(err.number, "asMain(crw.asp):店舗CSV取得ｴﾗｰ", "Error", "gqr010")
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
	End Select
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       M_企業.企業CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempTbl, False)	
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afSetOutputKigyoTenpo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gqr010")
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
Function afCreatedata(xFcKigyoCd,XFcKigyoNm,xWhere,xKigyoCd,afWkIns)
'************************************************************************
'*  関数名　　: Function afCreatedata
'*  版数　　　: 001
'*  機能概要　: 処理対象のデータを取得
'*  引数　　　: (xFcKigyoCd,XFcKigyoNm,xWhere,xKigyoCd)
'*  戻り値　　: SQL_DATA_NONE ﾃﾞｰﾀ無し,SQL_NG 異常終了 SQL_SUCCESS 成功
'*  備考　　　:
'*  更新履歴　: 2009/08/27 afWkInsを分離 by Seike
'*  更新履歴　: 2010/04/19 Rev 10.4.19  SVF対応 by 弓山
'*  更新履歴　: 2010/06/08 Rev 10.6.8 販促計画が複数件(担当者違い)時のエラー修正 by M.Iiduka
'************************************************************************ 
Dim xOutputPtn		'出力ﾊﾟﾀｰﾝ
Dim xGroupKey		'ｸﾞﾙｰﾌﾟｷｰ
Dim xGroupKey2		'ｸﾞﾙｰﾌﾟｷｰ
on error resume next
	afWkIns=false
	
	select case Request("hidJouken")
	case "0"
		xOutputPtn = "エリア別"
		xGroupKey = "M_店舗住所.ｴﾘｱCD"
		xGroupKey2 = "M_店舗住所.ｴﾘｱCD"
	case "1"
		xOutputPtn = "日別"
		xGroupKey = "TBL_販促実績.年月日"
		xGroupKey2 = "TBL_販促計画.予定日"
	case "2"
		xOutputPtn = "配布方法別"
		xGroupKey = "TBL_販促実績.配布方法区分"
		xGroupKey2 = "TBL_販促計画.配布方法区分"
	end select

	agstrSQL = "INSERT INTO SVQ_ﾁﾗｼ配布実績 ( "
	agstrSQL = agstrSQL & " SESSIONID, 作成日時, 企業CD, 企業名称L, 店舗CD, 店舗名称"
	agstrSQL = agstrSQL & ",ｴﾘｱCD, ｴﾘｱ名称, 日付, 地域CD, 地域名称, 配布方法区分, 配布方法"
	agstrSQL = agstrSQL & ",ﾁﾗｼ識別番号, ﾁﾗｼ,  計画, 実績"
	agstrSQL = agstrSQL & ",達成率, 反応率,反応件数, 世帯数"
	agstrSQL = agstrSQL & ",担当者CD, 担当者, 開始, 終了"
	agstrSQL = agstrSQL & ",人数, 時間, 複数担当ﾌﾗｸﾞ, 対象期間, 出力条件"
	'agstrSQL = agstrSQL & ",FC企業CD,FC企業名称,GroupKey,改頁Key) "
	agstrSQL = agstrSQL & ",GroupKey) "
	
	agstrSQL = agstrSQL & " SELECT 販促実績.* "
	agstrSQL = agstrSQL & " FROM ( "
	
	agstrSQL = agstrSQL & " SELECT '" & agstrSessionID & "' as SESSIONID, '" & agstrDateTime & "' AS 作成日時"
	agstrSQL = agstrSQL &		  ",TBL_販促実績.企業CD,M_企業.企業略称"
	agstrSQL = agstrSQL &		  ",TBL_販促実績.店舗CD,M_店舗.店舗名称"
	agstrSQL = agstrSQL &         ",isnull(M_店舗住所.ｴﾘｱCD,0) AS ｴﾘｱCD, M_ｴﾘｱ.ｴﾘｱ名称, TBL_販促実績.年月日"
	agstrSQL = agstrSQL &         ",isnull(TBL_販促実績.地域CD,0) AS 地域CD ,M_店舗住所.地域名称"
	agstrSQL = agstrSQL &         ",TBL_販促実績.配布方法区分,M_ﾁﾗｼ配布方法.配布方法"
	agstrSQL = agstrSQL &         ",TBL_販促実績.ﾁﾗｼ識別CD"
	agstrSQL = agstrSQL &         ",isnull(M_販促ﾁﾗｼ店舗.ﾁﾗｼ名称,isnull(M_販促ﾁﾗｼ業態.ﾁﾗｼ名称,M_販促ﾁﾗｼ全店.ﾁﾗｼ名称)) as ﾁﾗｼ名称"
	agstrSQL = agstrSQL &		  ",TBL_販促実績.配布計画,TBL_販促実績.配布部数"
	agstrSQL = agstrSQL &		  ",CASE WHEN TBL_販促実績.配布計画=0 THEN 0 ELSE TBL_販促実績.配布部数/TBL_販促実績.配布計画 END AS 達成率"
	'反応率
	if Request("chkReaction")="1" then
		agstrSQL = agstrSQL &	  ",CASE WHEN TBL_販促実績.配布部数=0 THEN 0 ELSE TBL_販促実績.反応件数/TBL_販促実績.配布部数 END AS 対応率,TBL_販促実績.反応件数"
	else
		agstrSQL = agstrSQL &	  ",NULL 対応率 ,0 対応件数"
	end if
	agstrSQL = agstrSQL &		  ",M_店舗住所.世帯数"
	agstrSQL = agstrSQL &		  ",TBL_販促実績.配布担当者CD,CASE WHEN TBL_販促実績.配布担当者CD=0 THEN TBL_販促実績.配布業者名称 ELSE M_社員.氏名 END 担当者"
	agstrSQL = agstrSQL &		  ",TBL_販促実績.配布開始時刻,TBL_販促実績.配布終了時刻,TBL_販促実績.人数,TBL_販促実績.配布時間"
	agstrSQL = agstrSQL &         ",1 AS 複数担当ﾌﾗｸﾞ ,'" & agstrFromToDate & "' AS 対象期間,'" & xOutputPtn & "' AS 出力条件"
	'FC情報
	'agstrSQL = agstrSQL &		  "," & xFcKigyoCd & "," & xFcKigyoNm 
	agstrSQL = agstrSQL &		  "," & xGroupKey & " AS GROUPKEY "
	'agstrSQL = agstrSQL &         ",RIGHT('00000000'+convert(varchar,TBL_販促実績.企業CD),8)+RIGHT('0000'+convert(varchar,TBL_販促実績.店舗CD),4)"

	'実績ﾃﾞｰﾀ
	agstrSQL = agstrSQL & " FROM (SELECT TMP_販促実績.企業CD,TMP_販促実績.店舗CD"
	agstrSQL = agstrSQL &              ",TMP_販促実績.地域CD,TMP_販促実績.配布方法区分"
	agstrSQL = agstrSQL &              ",TMP_販促実績.年月日,TMP_販促実績.ﾁﾗｼ識別CD"
	agstrSQL = agstrSQL &		       ",TMP_販促実績.配布開始時刻,TMP_販促実績.配布終了時刻,TMP_販促実績.配布担当者CD"
	agstrSQL = agstrSQL &		       ",TMP_販促実績.配布時間,TMP_販促実績.人数"
	agstrSQL = agstrSQL &			   ",TMP_販促実績.配布部数"
	agstrSQL = agstrSQL &		       ",TMP_販促実績.配布業者名称,IsNull(TMP_販促計画.配布計画,0) 配布計画"
	'反応率あり
	if Request("chkReaction")="1" then
		agstrSQL = agstrSQL &	       ",COUNT(TMP_売上伝票.売上伝票番号) 反応件数"
	end if
	agstrSQL = agstrSQL &       " FROM"
	agstrSQL = agstrSQL &          " (SELECT 企業CD,店舗CD,年月日,地域CD,配布方法区分,ﾁﾗｼ識別CD,配布担当者CD,配布業者名称,配布開始時刻,配布終了時刻"
	agstrSQL = agstrSQL &                  ",SUM(配布時間) 配布時間,SUM(人数) 人数,SUM(配布部数) 配布部数"
	agstrSQL = agstrSQL &          " FROM (SELECT "
	agstrSQL = agstrSQL &                       " 企業CD,店舗CD,年月日,地域CD,配布方法区分,ﾁﾗｼ識別CD" 
	agstrSQL = agstrSQL &				        ",CASE WHEN 配布開始時刻 = '' THEN 0 ELSE CONVERT(numeric,CASE WHEN 配布開始時刻 >= 配布終了時刻"
	agstrSQL = agstrSQL &						                " THEN 1440-DATEDIFF(n,配布終了時刻,配布開始時刻)"
	agstrSQL = agstrSQL &							            " ELSE DATEDIFF(n,配布開始時刻,配布終了時刻) END) / 60 END 配布時間"
	agstrSQL = agstrSQL &                       ",CASE WHEN 配布担当者CD=0 THEN 0 ELSE 1 END 人数,配布部数"
	'反応率あり
	if Request("chkReaction")="1" then
		agstrSQL = agstrSQL &                  ",0 配布担当者CD,'' 配布業者名称,'' 配布開始時刻,'' 配布終了時刻"
	else
		agstrSQL = agstrSQL &                  ",配布担当者CD,配布業者名称,配布開始時刻,配布終了時刻"
	end if
	agstrSQL = agstrSQL &                " FROM Q_販促実績F"
	agstrSQL = agstrSQL &                  xWhere
	agstrSQL = agstrSQL &                 " AND Q_販促実績F.年月日 BETWEEN '" & agstrFromDate &"' AND '" & agstrToDate & "'"
	if Request("selHaihu")<>"NOSELECT" then
		agstrSQL = agstrSQL &             " AND Q_販促実績F.配布方法区分=" & Request("selHaihu")
	end if	
'	if Request("txtChirashi")<>"" then
'		agstrSQL = agstrSQL &             " AND ﾁﾗｼ識別CD IN (SELECT ﾁﾗｼ識別番号 FROM M_販促ﾁﾗｼ WHERE 企業CD IN (" & xKigyoCd & ") AND ﾁﾗｼ名称 LIKE '%" & Request("txtChirashi") & "%')"
'	end if
	agstrSQL = agstrSQL &                 " AND Q_販促実績F.削除日付 ='') TMP_販促"
	agstrSQL = agstrSQL &            " GROUP BY 企業CD,店舗CD,年月日,地域CD,配布方法区分,ﾁﾗｼ識別CD,配布担当者CD,配布業者名称,配布開始時刻,配布終了時刻) TMP_販促実績"
	agstrSQL = agstrSQL &       " LEFT JOIN (SELECT 企業CD,店舗CD,地域CD,予定日,ﾁﾗｼ識別CD,配布方法区分,SUM(配布部数) 配布計画"
	agstrSQL = agstrSQL &                  " FROM Q_販促計画F WHERE 削除日付=''"
	agstrSQL = agstrSQL &		           " GROUP BY 企業CD,店舗CD,地域CD,予定日,ﾁﾗｼ識別CD,配布方法区分"
	agstrSQL = agstrSQL &				   ") TMP_販促計画"
	agstrSQL = agstrSQL &         " ON TMP_販促実績.企業CD=TMP_販促計画.企業CD"
	agstrSQL = agstrSQL &        " AND TMP_販促実績.店舗CD=TMP_販促計画.店舗CD"
	agstrSQL = agstrSQL &        " AND TMP_販促実績.地域CD=TMP_販促計画.地域CD"
	agstrSQL = agstrSQL &        " AND TMP_販促実績.配布方法区分=TMP_販促計画.配布方法区分"
	agstrSQL = agstrSQL &        " AND TMP_販促実績.ﾁﾗｼ識別CD=TMP_販促計画.ﾁﾗｼ識別CD"
	agstrSQL = agstrSQL &        " AND TMP_販促実績.年月日=TMP_販促計画.予定日"
	'反応率あり
	if Request("chkReaction")="1" then
		agstrSQL = agstrSQL &   " LEFT JOIN (SELECT 企業CD,店舗CD,地域CD,売上日,売上伝票番号 FROM A_宅配売上伝票HF"
		agstrSQL = agstrSQL &              " WHERE 売上日 BETWEEN '" & agstrFromDate & "' AND '" & Format(DateAdd("d",5,agstrToDate),"yyyy/mm/dd") & "' AND 取消ﾌﾗｸﾞ=0) TMP_売上伝票"
		agstrSQL = agstrSQL &     " ON TMP_販促実績.企業CD=TMP_売上伝票.企業CD"
		agstrSQL = agstrSQL &    " AND TMP_販促実績.店舗CD=TMP_売上伝票.店舗CD"
		agstrSQL = agstrSQL &    " AND TMP_販促実績.地域CD=TMP_売上伝票.地域CD"
		agstrSQL = agstrSQL &    " AND TMP_販促実績.年月日<=TMP_売上伝票.売上日"
		agstrSQL = agstrSQL &    " AND DateAdd(d,5,TMP_販促実績.年月日)>TMP_売上伝票.売上日"
	end if
	agstrSQL = agstrSQL &       " GROUP BY TMP_販促実績.企業CD,TMP_販促実績.店舗CD"
	agstrSQL = agstrSQL &                ",TMP_販促実績.地域CD,TMP_販促実績.配布方法区分"
	agstrSQL = agstrSQL &                ",TMP_販促実績.年月日,TMP_販促実績.ﾁﾗｼ識別CD"
	agstrSQL = agstrSQL &			     ",TMP_販促実績.配布開始時刻,TMP_販促実績.配布終了時刻"
	agstrSQL = agstrSQL &			     ",TMP_販促実績.配布部数,配布計画,TMP_販促実績.配布時間,TMP_販促実績.人数"
	agstrSQL = agstrSQL &				 ",TMP_販促実績.配布業者名称,TMP_販促実績.配布担当者CD) TBL_販促実績"
	'企業JOIN
	agstrSQL = agstrSQL & " LEFT JOIN M_企業"
	agstrSQL = agstrSQL &   " ON TBL_販促実績.企業CD = M_企業.企業CD"
	'店舗JOIN
	agstrSQL = agstrSQL & " LEFT JOIN M_店舗"
	agstrSQL = agstrSQL &   " ON TBL_販促実績.企業CD = M_店舗.企業CD"
	agstrSQL = agstrSQL &  " AND TBL_販促実績.店舗CD = M_店舗.店舗CD"
	'店舗住所JOIN
	agstrSQL = agstrSQL & " LEFT JOIN M_店舗住所"
	agstrSQL = agstrSQL &   " ON TBL_販促実績.企業CD = M_店舗住所.企業CD"
	agstrSQL = agstrSQL &  " AND TBL_販促実績.店舗CD = M_店舗住所.店舗CD"
	agstrSQL = agstrSQL &  " AND TBL_販促実績.地域CD = M_店舗住所.地域CD"
	'ｴﾘｱJOIN
	agstrSQL = agstrSQL & " LEFT JOIN M_ｴﾘｱ"
	agstrSQL = agstrSQL &   " ON M_店舗住所.企業CD = M_ｴﾘｱ.企業CD"
	agstrSQL = agstrSQL &  " AND M_店舗住所.店舗CD = M_ｴﾘｱ.店舗CD"
	agstrSQL = agstrSQL &  " AND M_店舗住所.ｴﾘｱCD = M_ｴﾘｱ.ｴﾘｱCD"
	'ﾁﾗｼ配布方法JOIN
	agstrSQL = agstrSQL & " LEFT JOIN M_ﾁﾗｼ配布方法"
	agstrSQL = agstrSQL &   " ON TBL_販促実績.企業CD = M_ﾁﾗｼ配布方法.企業CD"
	agstrSQL = agstrSQL &  " AND TBL_販促実績.配布方法区分 = M_ﾁﾗｼ配布方法.配布方法区分"
	'販促ﾁﾗｼJOIN
	agstrSQL = agstrSQL & " LEFT JOIN (SELECT 企業CD,ﾁﾗｼ識別番号,ﾁﾗｼ名称,業態CD,店舗CD FROM M_販促ﾁﾗｼ GROUP BY 企業CD,ﾁﾗｼ識別番号,ﾁﾗｼ名称,業態CD,店舗CD) M_販促ﾁﾗｼ全店"
	agstrSQL = agstrSQL &   " ON TBL_販促実績.企業CD = M_販促ﾁﾗｼ全店.企業CD"
	agstrSQL = agstrSQL &  " AND TBL_販促実績.ﾁﾗｼ識別CD = M_販促ﾁﾗｼ全店.ﾁﾗｼ識別番号"
	agstrSQL = agstrSQL &  " AND M_販促ﾁﾗｼ全店.業態CD=0"
	agstrSQL = agstrSQL &  " AND M_販促ﾁﾗｼ全店.店舗CD=0"
		
	agstrSQL = agstrSQL & " LEFT JOIN (SELECT 企業CD,ﾁﾗｼ識別番号,ﾁﾗｼ名称,業態CD,店舗CD FROM M_販促ﾁﾗｼ GROUP BY 企業CD,ﾁﾗｼ識別番号,ﾁﾗｼ名称,業態CD,店舗CD) M_販促ﾁﾗｼ業態"
	agstrSQL = agstrSQL &   " ON TBL_販促実績.企業CD = M_販促ﾁﾗｼ業態.企業CD"
	agstrSQL = agstrSQL &  " AND TBL_販促実績.ﾁﾗｼ識別CD = M_販促ﾁﾗｼ業態.ﾁﾗｼ識別番号"
	agstrSQL = agstrSQL &  " AND M_店舗.業態CD=M_販促ﾁﾗｼ業態.業態CD "
	agstrSQL = agstrSQL &  " AND M_販促ﾁﾗｼ業態.店舗CD=0"
		
	agstrSQL = agstrSQL & " LEFT JOIN (SELECT 企業CD,ﾁﾗｼ識別番号,ﾁﾗｼ名称,業態CD,店舗CD FROM M_販促ﾁﾗｼ GROUP BY 企業CD,ﾁﾗｼ識別番号,ﾁﾗｼ名称,業態CD,店舗CD) M_販促ﾁﾗｼ店舗"
	agstrSQL = agstrSQL &   " ON TBL_販促実績.企業CD = M_販促ﾁﾗｼ店舗.企業CD"
	agstrSQL = agstrSQL &  " AND TBL_販促実績.ﾁﾗｼ識別CD = M_販促ﾁﾗｼ店舗.ﾁﾗｼ識別番号"
	agstrSQL = agstrSQL &  " AND M_販促ﾁﾗｼ店舗.業態CD=0 "
	agstrSQL = agstrSQL &  " AND TBL_販促実績.店舗CD=M_販促ﾁﾗｼ店舗.店舗CD"
	'社員JOIN
	agstrSQL = agstrSQL & " LEFT JOIN M_社員"
	agstrSQL = agstrSQL &   " ON TBL_販促実績.企業CD = M_社員.企業CD"
	agstrSQL = agstrSQL &  " AND TBL_販促実績.配布担当者CD = M_社員.社員CD"
	
	agstrSQL = agstrSQL &  ") AS 販促実績"
	if Request("txtChirashi")<>"" then
		agstrSQL = agstrSQL & " WHERE  ﾁﾗｼ名称 LIKE '%" & Request("txtChirashi") & "%'"
	end if
	
	'反応率なし
	'if Request("chkReaction")<>"1" then
	
		'計画Only
		agstrSQL = agstrSQL & " UNION"
		
		agstrSQL = agstrSQL & " SELECT 販促計画.* "
		agstrSQL = agstrSQL & " FROM ( "
		
		agstrSQL = agstrSQL & " SELECT '" & agstrSessionID & "' AS SESSIONID, '" & agstrDateTime & "' AS 作成日時"
		agstrSQL = agstrSQL &		  ",TBL_販促計画.企業CD,M_企業.企業略称"
		agstrSQL = agstrSQL &		  ",TBL_販促計画.店舗CD,M_店舗.店舗名称"
		agstrSQL = agstrSQL &         ",isnull(M_店舗住所.ｴﾘｱCD,0) AS ｴﾘｱCD ,M_ｴﾘｱ.ｴﾘｱ名称,TBL_販促計画.予定日"
		agstrSQL = agstrSQL &         ",isnull(TBL_販促計画.地域CD,0) AS 地域CD, M_店舗住所.地域名称"
		agstrSQL = agstrSQL &         ",TBL_販促計画.配布方法区分,M_ﾁﾗｼ配布方法.配布方法"
		agstrSQL = agstrSQL &         ",TBL_販促計画.ﾁﾗｼ識別CD"
		agstrSQL = agstrSQL &         ",isnull(M_販促ﾁﾗｼ店舗.ﾁﾗｼ名称,isnull(M_販促ﾁﾗｼ業態.ﾁﾗｼ名称,M_販促ﾁﾗｼ全店.ﾁﾗｼ名称)) as ﾁﾗｼ名称"
		agstrSQL = agstrSQL &		  ",TBL_販促計画.配布部数,0 AS 実績"
		agstrSQL = agstrSQL &		  ",0 AS 達成率,NULL AS 反応率, 0 AS 反応件数 "
		agstrSQL = agstrSQL &		  ",M_店舗住所.世帯数"
		agstrSQL = agstrSQL &		  ",0 配布担当者CD,'' AS 担当者"
		agstrSQL = agstrSQL &		  ",'' AS 開始 ,'' AS 終了 ,0 AS 人数 ,0 AS 時間 "
		agstrSQL = agstrSQL &         ",1 AS 複数担当ﾌﾗｸﾞ ,'" & agstrFromToDate & "' AS 対象期間 ,'" & xOutputPtn & "' AS 出力条件 "
		'FC情報
		'agstrSQL = agstrSQL &		  "," & xFcKigyoCd & "," & xFcKigyoNm 
		agstrSQL = agstrSQL &		  "," & xGroupKey2 & " AS GROUPKEY "
		'agstrSQL = agstrSQL &         ",RIGHT('00000000'+CONVERT(VARCHAR,TBL_販促計画.企業CD),8)+RIGHT('0000'+CONVERT(VARCHAR,TBL_販促計画.店舗CD),4)"
	
		'実績ﾃﾞｰﾀ
		agstrSQL = agstrSQL & " FROM (SELECT TMP_販促計画.企業CD,TMP_販促計画.店舗CD"
		agstrSQL = agstrSQL &              ",TMP_販促計画.地域CD,TMP_販促計画.配布方法区分"
		agstrSQL = agstrSQL &              ",TMP_販促計画.予定日,TMP_販促計画.ﾁﾗｼ識別CD"
		agstrSQL = agstrSQL &			   ",SUM(TMP_販促計画.配布部数) 配布部数,0 配布担当者CD"
		agstrSQL = agstrSQL &       " FROM"
		agstrSQL = agstrSQL &          " (SELECT *"
		agstrSQL = agstrSQL &          " FROM Q_販促計画F"
		agstrSQL = agstrSQL &       xWhere
		agstrSQL = agstrSQL &            " AND Q_販促計画F.予定日 BETWEEN '" & agstrFromDate &"' AND '" & agstrToDate & "'"
		if Request("selHaihu")<>"NOSELECT" then
			agstrSQL = agstrSQL &        " AND Q_販促計画F.配布方法区分=" & Request("selHaihu")
		end if	
'		if Request("txtChirashi")<>"" then
'			agstrSQL = agstrSQL &        " AND ﾁﾗｼ識別CD IN (SELECT ﾁﾗｼ識別番号 FROM M_販促ﾁﾗｼ WHERE 企業CD IN (" & xKigyoCd & ") AND ﾁﾗｼ名称 LIKE '%" & Request("txtChirashi") & "%')"
'		end if
		agstrSQL = agstrSQL &            " AND Q_販促計画F.削除日付 ='') TMP_販促計画"
		agstrSQL = agstrSQL &       " LEFT JOIN (SELECT 企業CD,店舗CD,地域CD,年月日,ﾁﾗｼ識別CD,配布方法区分 FROM Q_販促実績F WHERE 削除日付='') TMP_販促実績"
		agstrSQL = agstrSQL &         " ON TMP_販促計画.企業CD=TMP_販促実績.企業CD"
		agstrSQL = agstrSQL &        " AND TMP_販促計画.店舗CD=TMP_販促実績.店舗CD"
		agstrSQL = agstrSQL &        " AND TMP_販促計画.地域CD=TMP_販促実績.地域CD"
		agstrSQL = agstrSQL &        " AND TMP_販促計画.配布方法区分=TMP_販促実績.配布方法区分"
		agstrSQL = agstrSQL &        " AND TMP_販促計画.ﾁﾗｼ識別CD=TMP_販促実績.ﾁﾗｼ識別CD"
		agstrSQL = agstrSQL &        " AND TMP_販促計画.予定日=TMP_販促実績.年月日"
		agstrSQL = agstrSQL &       " WHERE TMP_販促実績.企業CD Is Null"
		agstrSQL = agstrSQL &       " GROUP BY TMP_販促計画.企業CD,TMP_販促計画.店舗CD"
		agstrSQL = agstrSQL &                ",TMP_販促計画.地域CD,TMP_販促計画.配布方法区分"
		agstrSQL = agstrSQL &                ",TMP_販促計画.予定日,TMP_販促計画.ﾁﾗｼ識別CD) TBL_販促計画"
		
		'企業JOIN
		agstrSQL = agstrSQL & " LEFT JOIN M_企業"
		agstrSQL = agstrSQL &   " ON TBL_販促計画.企業CD = M_企業.企業CD"
		'店舗JOIN
		agstrSQL = agstrSQL & " LEFT JOIN M_店舗"
		agstrSQL = agstrSQL &   " ON TBL_販促計画.企業CD = M_店舗.企業CD"
		agstrSQL = agstrSQL &  " AND TBL_販促計画.店舗CD = M_店舗.店舗CD"
		'店舗住所JOIN
		agstrSQL = agstrSQL & " LEFT JOIN M_店舗住所"
		agstrSQL = agstrSQL &   " ON TBL_販促計画.企業CD = M_店舗住所.企業CD"
		agstrSQL = agstrSQL &  " AND TBL_販促計画.店舗CD = M_店舗住所.店舗CD"
		agstrSQL = agstrSQL &  " AND TBL_販促計画.地域CD = M_店舗住所.地域CD"
		'ｴﾘｱJOIN
		agstrSQL = agstrSQL & " LEFT JOIN M_ｴﾘｱ"
		agstrSQL = agstrSQL &   " ON M_店舗住所.企業CD = M_ｴﾘｱ.企業CD"
		agstrSQL = agstrSQL &  " AND M_店舗住所.店舗CD = M_ｴﾘｱ.店舗CD"
		agstrSQL = agstrSQL &  " AND M_店舗住所.ｴﾘｱCD = M_ｴﾘｱ.ｴﾘｱCD"
		'ﾁﾗｼ配布方法JOIN
		agstrSQL = agstrSQL & " LEFT JOIN M_ﾁﾗｼ配布方法"
		agstrSQL = agstrSQL &   " ON TBL_販促計画.企業CD = M_ﾁﾗｼ配布方法.企業CD"
		agstrSQL = agstrSQL &  " AND TBL_販促計画.配布方法区分 = M_ﾁﾗｼ配布方法.配布方法区分"
		'販促ﾁﾗｼJOIN
		agstrSQL = agstrSQL & " LEFT JOIN (SELECT 企業CD,ﾁﾗｼ識別番号,ﾁﾗｼ名称,業態CD,店舗CD FROM M_販促ﾁﾗｼ GROUP BY 企業CD,ﾁﾗｼ識別番号,ﾁﾗｼ名称,業態CD,店舗CD) M_販促ﾁﾗｼ全店"
		agstrSQL = agstrSQL &   " ON TBL_販促計画.企業CD = M_販促ﾁﾗｼ全店.企業CD"
		agstrSQL = agstrSQL &  " AND TBL_販促計画.ﾁﾗｼ識別CD = M_販促ﾁﾗｼ全店.ﾁﾗｼ識別番号"
		agstrSQL = agstrSQL &  " AND M_販促ﾁﾗｼ全店.業態CD=0"
		agstrSQL = agstrSQL &  " AND M_販促ﾁﾗｼ全店.店舗CD=0"
		
		agstrSQL = agstrSQL & " LEFT JOIN (SELECT 企業CD,ﾁﾗｼ識別番号,ﾁﾗｼ名称,業態CD,店舗CD FROM M_販促ﾁﾗｼ GROUP BY 企業CD,ﾁﾗｼ識別番号,ﾁﾗｼ名称,業態CD,店舗CD) M_販促ﾁﾗｼ業態"
		agstrSQL = agstrSQL &   " ON TBL_販促計画.企業CD = M_販促ﾁﾗｼ業態.企業CD"
		agstrSQL = agstrSQL &  " AND TBL_販促計画.ﾁﾗｼ識別CD = M_販促ﾁﾗｼ業態.ﾁﾗｼ識別番号"
		agstrSQL = agstrSQL &  " AND M_店舗.業態CD=M_販促ﾁﾗｼ業態.業態CD "
		agstrSQL = agstrSQL &  " AND M_販促ﾁﾗｼ業態.店舗CD=0"
		
		agstrSQL = agstrSQL & " LEFT JOIN (SELECT 企業CD,ﾁﾗｼ識別番号,ﾁﾗｼ名称,業態CD,店舗CD FROM M_販促ﾁﾗｼ GROUP BY 企業CD,ﾁﾗｼ識別番号,ﾁﾗｼ名称,業態CD,店舗CD) M_販促ﾁﾗｼ店舗"
		agstrSQL = agstrSQL &   " ON TBL_販促計画.企業CD = M_販促ﾁﾗｼ店舗.企業CD"
		agstrSQL = agstrSQL &  " AND TBL_販促計画.ﾁﾗｼ識別CD = M_販促ﾁﾗｼ店舗.ﾁﾗｼ識別番号"
		agstrSQL = agstrSQL &  " AND M_販促ﾁﾗｼ店舗.業態CD=0 "
		agstrSQL = agstrSQL &  " AND TBL_販促計画.店舗CD=M_販促ﾁﾗｼ店舗.店舗CD"
		
		'社員JOIN
		agstrSQL = agstrSQL & " LEFT JOIN M_社員"
		agstrSQL = agstrSQL &   " ON TBL_販促計画.企業CD = M_社員.企業CD"
		agstrSQL = agstrSQL &  " AND TBL_販促計画.配布担当者CD = M_社員.社員CD"
	'end if
		
		agstrSQL = agstrSQL &  ") AS 販促計画"
		if Request("txtChirashi")<>"" then
			agstrSQL = agstrSQL & " WHERE  ﾁﾗｼ名称 LIKE '%" & Request("txtChirashi") & "%'"
		end if

	'Sql実行
	objConn.execute agstrSQL,apintWkCnt
	'エラー
	apintWkCntloop=apintWkCntloop+apintWkCnt
	if err<>0 then
		call csOutputLogTxt(err.number, "afWkIns(crw.asp):" & err.Description & "【SQL】" & agstrSQL, "Error",agstrPrcID)
		'データベース接続解除
		call cfCloseDatabase
		exit Function
	end if	
	
	agstrSQL=""
	if apintWkCnt>0 and  Request("chkReaction")<>"1" then
		agstrSQL = "INSERT INTO SVQ_ﾁﾗｼ配布実績 ( "
		agstrSQL = agstrSQL & " SESSIONID, 作成日時, 企業CD, 企業名称L, 店舗CD, 店舗名称"
		agstrSQL = agstrSQL & ",ｴﾘｱCD, ｴﾘｱ名称, 日付, 地域CD, 地域名称, 配布方法区分, 配布方法"
		agstrSQL = agstrSQL & ",ﾁﾗｼ識別番号, ﾁﾗｼ,  計画, 実績"
		agstrSQL = agstrSQL & ",達成率, 反応率,反応件数, 世帯数"
		agstrSQL = agstrSQL & ",担当者CD, 担当者, 開始, 終了"
		agstrSQL = agstrSQL & ",人数, 時間, 複数担当ﾌﾗｸﾞ, 対象期間, 出力条件"
		'agstrSQL = agstrSQL & ",FC企業CD,FC企業名称,GroupKey,改頁Key) "
		agstrSQL = agstrSQL & ",GroupKey) "
		agstrSQL = agstrSQL & " SELECT SESSIONID, 作成日時, 企業CD, 企業名称L, 店舗CD, 店舗名称"
		agstrSQL = agstrSQL &        ",ｴﾘｱCD, ｴﾘｱ名称, 日付, 地域CD, 地域名称, 配布方法区分, 配布方法"
		agstrSQL = agstrSQL &        ",ﾁﾗｼ識別番号, ﾁﾗｼ,  計画, SUM(実績)"
		agstrSQL = agstrSQL &        ",case when 計画 = 0 then 0 else SUM(実績)/計画 end 達成率,NULL 反応率,0, 世帯数"
		agstrSQL = agstrSQL &        ",0 担当者CD,'' 担当者,'' 開始,'' 終了"
		agstrSQL = agstrSQL &        ",SUM(人数), SUM(時間),0 複数担当ﾌﾗｸﾞ, 対象期間, 出力条件"
		'agstrSQL = agstrSQL &        ",FC企業CD,FC企業名称,GroupKey,改頁Key"
		agstrSQL = agstrSQL &        ",GroupKey"
		agstrSQL = agstrSQL & " FROM SVQ_ﾁﾗｼ配布実績"
		agstrSQL = agstrSQL & " WHERE SESSIONID = '" & agstrSessionID & "'"
		agstrSQL = agstrSQL &   " AND 作成日時 = '" & agstrDateTime & "'"	
		agstrSQL = agstrSQL & " GROUP BY SESSIONID, 作成日時, 企業CD, 企業名称L, 店舗CD, 店舗名称"
		agstrSQL = agstrSQL &        ",ｴﾘｱCD, ｴﾘｱ名称, 日付, 地域CD, 地域名称, 配布方法区分, 配布方法"
		agstrSQL = agstrSQL &        ",ﾁﾗｼ識別番号, ﾁﾗｼ,  計画"
		agstrSQL = agstrSQL &        ", 反応率, 世帯数"
		agstrSQL = agstrSQL &        ", 対象期間, 出力条件"
		'agstrSQL = agstrSQL &        ",FC企業CD,FC企業名称,GroupKey,改頁Key "
		agstrSQL = agstrSQL &        ",GroupKey "
		agstrSQL = agstrSQL &   " HAVING COUNT(作成日時)>1"	
		
		objConn.execute agstrSQL
		'エラー
		if err<>0 then
			call csOutputLogTxt(err.number, "afWkIns(crw.asp):" & err.Description & "【SQL】" & agstrSQL, "Error",agstrPrcID)
			'データベース接続解除
			call cfCloseDatabase
			exit Function
		end if	
		
		agstrSQL = "UPDATE SVQ_ﾁﾗｼ配布実績 SET"
		agstrSQL = agstrSQL & " 計画=0"
		agstrSQL = agstrSQL & ",達成率=NULL"
		agstrSQL = agstrSQL & ",人数=0"
		agstrSQL = agstrSQL & ",地域名称=''"
		agstrSQL = agstrSQL & ",配布方法=''"
		agstrSQL = agstrSQL & ",ﾁﾗｼ=''"
		agstrSQL = agstrSQL & " FROM SVQ_ﾁﾗｼ配布実績"
		agstrSQL = agstrSQL & " INNER JOIN (SELECT * FROM SVQ_ﾁﾗｼ配布実績"
		agstrSQL = agstrSQL &             " WHERE SESSIONID = '" & agstrSessionID & "'"
		agstrSQL = agstrSQL &             " AND 作成日時 = '" & agstrDateTime & "'"	
		agstrSQL = agstrSQL &             " AND 複数担当ﾌﾗｸﾞ=0) TMP_UP対象"	
		agstrSQL = agstrSQL &    " ON SVQ_ﾁﾗｼ配布実績.SESSIONID=TMP_UP対象.SESSIONID"
		agstrSQL = agstrSQL &   " AND SVQ_ﾁﾗｼ配布実績.作成日時=TMP_UP対象.作成日時"
		agstrSQL = agstrSQL &   " AND SVQ_ﾁﾗｼ配布実績.企業CD=TMP_UP対象.企業CD"
		agstrSQL = agstrSQL &   " AND SVQ_ﾁﾗｼ配布実績.店舗CD=TMP_UP対象.店舗CD"
		agstrSQL = agstrSQL &   " AND SVQ_ﾁﾗｼ配布実績.日付=TMP_UP対象.日付"
		agstrSQL = agstrSQL &   " AND SVQ_ﾁﾗｼ配布実績.地域CD=TMP_UP対象.地域CD"
		agstrSQL = agstrSQL &   " AND SVQ_ﾁﾗｼ配布実績.配布方法区分=TMP_UP対象.配布方法区分"
		agstrSQL = agstrSQL &   " AND SVQ_ﾁﾗｼ配布実績.ﾁﾗｼ識別番号=TMP_UP対象.ﾁﾗｼ識別番号"
		agstrSQL = agstrSQL &   " WHERE SVQ_ﾁﾗｼ配布実績.複数担当ﾌﾗｸﾞ=1"
		objConn.execute agstrSQL
		'エラー
		if err<>0 then
			call csOutputLogTxt(err.number, "afWkIns(crw.asp):" & err.Description & "【SQL】" & agstrSQL, "Error",agstrPrcID)
			'データベース接続解除
			call cfCloseDatabase
			exit Function
		end if	

	end if
	afWkIns=true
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
	If Not cfGetRptDispConf(apstrKigyoCd, apstrTenpoCd, apstrKigyoKbn, "WK_TBL", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'エラー
		Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error","gqr010")
		Exit Function
	End If

	'----------------------------------------------
	'帳票表示名称を更新
	'----------------------------------------------
	xSql = ""
	xSql = xSql & "UPDATE SVQ_ﾁﾗｼ配布実績" 
	xSql = xSql & "   SET 企業CDL  = WK_マスタ.企業CDL"
	xSql = xSql & "     , 企業名称L  = WK_マスタ.企業名称L"
	xSql = xSql & "     , 店舗名称  = WK_マスタ.店舗名称"
	xSql = xSql & "     , 企業名称R  = WK_マスタ.企業名称R"
	xSql = xSql & "  FROM SVQ_ﾁﾗｼ配布実績" 
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "(SELECT WK_TBL.企業CD"
	xSql = xSql & "     , " & xstrItemKigyoCD_L   & " AS 企業CDL"
	xSql = xSql & "     , " & xstrItemKigyoNM_L   & " AS 企業名称L"
	xSql = xSql & "     , WK_TBL.店舗CD"
	xSql = xSql & "     , " & xstrItemTenpoNM     & " AS 店舗名称"
	xSql = xSql & "     , " & xstrItemKigyoDisp_R & " AS 企業名称R"
	xSql = xSql & "  FROM "
	xSql = xSql & " (select * "
	xSql = xSql & "  FROM SVQ_ﾁﾗｼ配布実績" 
	xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & agstrDateTime & "'"
	xSql = xSql & "       ) WK_TBL"
	xSql = xSql & xstrJoinSql
	xSql = xSql & " )WK_マスタ "
	xSql = xSql & "    ON SVQ_ﾁﾗｼ配布実績" & ".企業CD = WK_マスタ.企業CD"
	xSql = xSql & "   AND SVQ_ﾁﾗｼ配布実績" & ".店舗CD = WK_マスタ.店舗CD"
	xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & agstrDateTime & "'"
	
	'SQL実行
	objConn.EXECUTE xSql
	If err <> 0 Then
		'エラー
	    Call csOutputLogTxt(err.number, "afUpdateWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gqr010")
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
	Dim xKey
	Dim xobjSvf		'帳票エンジン
	
On Error Resume Next
	
	afReportHTML = False
	
	
	'帳票データ抽出用SQL
	select case Request("hidJouken")
		case 0
			xKey = "エリアCD"
		case 1
			xKey = "日付"
		case 2
			xKey = "配布方法区分"
	end select
	
	xSql = "select SVQ_ﾁﾗｼ配布実績.*,複数担当ﾌﾗｸﾞ*実績 真実績,複数担当ﾌﾗｸﾞ*時間 真時間"
	xSql = xSql & " ,世帯数Key計,世帯数店舗計"	
	xSql = xSql & " from SVQ_ﾁﾗｼ配布実績"

	xSql = xSql & " left join "
	xSql = xSql & " ("
	xSql = xSql & " select SESSIONID,作成日時,企業CD,店舗CD," & xKey
	xSql = xSql & " ,sum(世帯数) 世帯数Key計"
	xSql = xSql & " from (select distinct SESSIONID,作成日時,企業CD,店舗CD,地域CD,世帯数," & xKey
	xSql = xSql & "		  from SVQ_ﾁﾗｼ配布実績 ) WK"
	xSql = xSql & " where SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "   and 作成日時 = '" & agstrDateTime & "'"		
	xSql = xSql & " group by SESSIONID,作成日時,企業CD,店舗CD," & xKey
	
	xSql = xSql & " ) TMP_世帯数Key計"
	xSql = xSql & " on  SVQ_ﾁﾗｼ配布実績.SESSIONID=TMP_世帯数Key計.SESSIONID"
	xSql = xSql & " and SVQ_ﾁﾗｼ配布実績.作成日時=TMP_世帯数Key計.作成日時"
	xSql = xSql & " and SVQ_ﾁﾗｼ配布実績.企業CD=TMP_世帯数Key計.企業CD"
	xSql = xSql & " and SVQ_ﾁﾗｼ配布実績.店舗CD=TMP_世帯数Key計.店舗CD"
	xSql = xSql & " and SVQ_ﾁﾗｼ配布実績."& xKey & "=TMP_世帯数Key計." & xKey
	
	xSql = xSql & " left join "
	xSql = xSql & " ("
	xSql = xSql & " select SESSIONID,作成日時,企業CD,店舗CD"
	xSql = xSql & " ,sum(世帯数) 世帯数店舗計"
	xSql = xSql & " from (select distinct SESSIONID,作成日時,企業CD,店舗CD,地域CD,世帯数" 
	xSql = xSql & "		  from SVQ_ﾁﾗｼ配布実績 ) WK"
	xSql = xSql & " where SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "   and 作成日時 = '" & agstrDateTime & "'"		
	xSql = xSql & " group by SESSIONID,作成日時,企業CD,店舗CD"
	
	xSql = xSql & " ) TMP_世帯数店舗計"
	xSql = xSql & " on  SVQ_ﾁﾗｼ配布実績.SESSIONID=TMP_世帯数店舗計.SESSIONID"
	xSql = xSql & " and SVQ_ﾁﾗｼ配布実績.作成日時=TMP_世帯数店舗計.作成日時"
	xSql = xSql & " and SVQ_ﾁﾗｼ配布実績.企業CD=TMP_世帯数店舗計.企業CD"
	xSql = xSql & " and SVQ_ﾁﾗｼ配布実績.店舗CD=TMP_世帯数店舗計.店舗CD"

	xSql = xSql & " where  SVQ_ﾁﾗｼ配布実績.SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & " and  SVQ_ﾁﾗｼ配布実績.作成日時 = '" & agstrDateTime & "'"	

	'帳票の出力順を判断する
	if Request("chkReaction") <> "1" Then
	
		select case Request("hidJouken")
		case 0
			xSql = xSql & " ORDER BY  SVQ_ﾁﾗｼ配布実績.企業CD, SVQ_ﾁﾗｼ配布実績.店舗CD, SVQ_ﾁﾗｼ配布実績.ｴﾘｱCD, SVQ_ﾁﾗｼ配布実績.地域CD, SVQ_ﾁﾗｼ配布実績.日付, SVQ_ﾁﾗｼ配布実績.配布方法区分, SVQ_ﾁﾗｼ配布実績.ﾁﾗｼ識別番号, SVQ_ﾁﾗｼ配布実績.担当者CD "
		case 1
			xSql = xSql & " ORDER BY  SVQ_ﾁﾗｼ配布実績.企業CD, SVQ_ﾁﾗｼ配布実績.店舗CD, SVQ_ﾁﾗｼ配布実績.日付, SVQ_ﾁﾗｼ配布実績.ｴﾘｱCD, SVQ_ﾁﾗｼ配布実績.地域CD, SVQ_ﾁﾗｼ配布実績.配布方法区分, SVQ_ﾁﾗｼ配布実績.ﾁﾗｼ識別番号, SVQ_ﾁﾗｼ配布実績.担当者CD "
		case 2
			xSql = xSql & " ORDER BY  SVQ_ﾁﾗｼ配布実績.企業CD, SVQ_ﾁﾗｼ配布実績.店舗CD, SVQ_ﾁﾗｼ配布実績.配布方法区分, SVQ_ﾁﾗｼ配布実績.ｴﾘｱCD,SVQ_ﾁﾗｼ配布実績.地域CD,SVQ_ﾁﾗｼ配布実績.日付,SVQ_ﾁﾗｼ配布実績.ﾁﾗｼ識別番号,SVQ_ﾁﾗｼ配布実績.担当者CD "
		end select
	else
		select case Request("hidJouken")
		case 0
			xSql = xSql & " ORDER BY  SVQ_ﾁﾗｼ配布実績.企業CD, SVQ_ﾁﾗｼ配布実績.店舗CD, SVQ_ﾁﾗｼ配布実績.ｴﾘｱCD, SVQ_ﾁﾗｼ配布実績.地域CD, SVQ_ﾁﾗｼ配布実績.日付, SVQ_ﾁﾗｼ配布実績.ﾁﾗｼ識別番号 "
		case 1
			xSql = xSql & " ORDER BY  SVQ_ﾁﾗｼ配布実績.企業CD, SVQ_ﾁﾗｼ配布実績.店舗CD, SVQ_ﾁﾗｼ配布実績.日付, SVQ_ﾁﾗｼ配布実績.ｴﾘｱCD, SVQ_ﾁﾗｼ配布実績.地域CD, SVQ_ﾁﾗｼ配布実績.担当者CD "
		case 2
			xSql = xSql & " ORDER BY  SVQ_ﾁﾗｼ配布実績.企業CD, SVQ_ﾁﾗｼ配布実績.店舗CD, SVQ_ﾁﾗｼ配布実績.配布方法区分, SVQ_ﾁﾗｼ配布実績.ｴﾘｱCD, SVQ_ﾁﾗｼ配布実績.地域CD, SVQ_ﾁﾗｼ配布実績.日付, SVQ_ﾁﾗｼ配布実績.ﾁﾗｼ識別番号 "
		end select
	end if
	
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, True)
		Case SQL_NG
			'SQLエラー
			call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
			Call csOutputLogTxt(err.number, "afReportHTML(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gqr010")
			Exit Function
		Case SQL_DATA_NONE
			'データ無し
			call asMsgHTML("検索データはありませんでした","")
			Exit Function
	End Select
	
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "gqr010.xml"
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	'直接設定
	IF Request("chkReaction") ="1" then
		xobjSvf.AddItemAssign "反応率ﾌﾗｸﾞ"     , 1
	Else
		xobjSvf.AddItemAssign "反応率ﾌﾗｸﾞ"     , 0
	End IF
	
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
	<!--//２重クリック防止
		CommandRedrawOK();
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
sub afOpenRpt()
'************************************************************************
'*  関数名　　: sub afOpenRpt() 
'*  版数　　　: 001
'*  機能概要　: レポート表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/04 Rev 7.12.4 新規作成  by 弥富
'************************************************************************
Dim xSql
Dim xKey

	'ワーク抽出ＳＱＬ
	
	select case Request("hidJouken")
		case 0
			xKey = "エリアCD"
		case 1
			xKey = "日付"
		case 2
			xKey = "配布方法区分"
	end select
	
	xSql = "select SVQ_ﾁﾗｼ配布実績.*,複数担当ﾌﾗｸﾞ*実績 真実績,複数担当ﾌﾗｸﾞ*時間 真時間"
	'if Request("chkReaction")<>"1" then
		'xSql = xSql & ",CASE WHEN 複数担当ﾌﾗｸﾞ=0 THEN 1 ELSE 0 END * 世帯数 真世帯数"
	'else
	'	xSql = xSql & ",世帯数 真世帯数"
	'end if
	xSql = xSql & " ,世帯数Key計,世帯数店舗計"	

	'if request("chkReaction") = "1" then
		xSql = xSql & " ,'" & request("chkReaction") & "' as 反応率ﾌﾗｸﾞ"
	'else
	'	xSql = xSql & " ,'' as 反応率ﾌﾗｸﾞ"
	'end if
	
	xSql = xSql & " from SVQ_ﾁﾗｼ配布実績"

	xSql = xSql & " left join "
	xSql = xSql & " ("
	xSql = xSql & " select SESSIONID,作成日時,企業CD,店舗CD," & xKey
	xSql = xSql & " ,sum(世帯数) 世帯数Key計"
	xSql = xSql & " from (select distinct SESSIONID,作成日時,企業CD,店舗CD,地域CD,世帯数," & xKey
	xSql = xSql & "		  from SVQ_ﾁﾗｼ配布実績 ) WK"
	xSql = xSql & " where SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "   and 作成日時 = '" & agstrDateTime & "'"		
	xSql = xSql & " group by SESSIONID,作成日時,企業CD,店舗CD," & xKey
	
	xSql = xSql & " ) TMP_世帯数Key計"
	xSql = xSql & " on  SVQ_ﾁﾗｼ配布実績.SESSIONID=TMP_世帯数Key計.SESSIONID"
	xSql = xSql & " and SVQ_ﾁﾗｼ配布実績.作成日時=TMP_世帯数Key計.作成日時"
	xSql = xSql & " and SVQ_ﾁﾗｼ配布実績.企業CD=TMP_世帯数Key計.企業CD"
	xSql = xSql & " and SVQ_ﾁﾗｼ配布実績.店舗CD=TMP_世帯数Key計.店舗CD"
	xSql = xSql & " and SVQ_ﾁﾗｼ配布実績."& xKey & "=TMP_世帯数Key計." & xKey
	
	xSql = xSql & " left join "
	xSql = xSql & " ("
	xSql = xSql & " select SESSIONID,作成日時,企業CD,店舗CD"
	xSql = xSql & " ,sum(世帯数) 世帯数店舗計"
	xSql = xSql & " from (select distinct SESSIONID,作成日時,企業CD,店舗CD,地域CD,世帯数" 
	xSql = xSql & "		  from SVQ_ﾁﾗｼ配布実績 ) WK"
	xSql = xSql & " where SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "   and 作成日時 = '" & agstrDateTime & "'"		
	xSql = xSql & " group by SESSIONID,作成日時,企業CD,店舗CD"
	
	xSql = xSql & " ) TMP_世帯数店舗計"
	xSql = xSql & " on  SVQ_ﾁﾗｼ配布実績.SESSIONID=TMP_世帯数店舗計.SESSIONID"
	xSql = xSql & " and SVQ_ﾁﾗｼ配布実績.作成日時=TMP_世帯数店舗計.作成日時"
	xSql = xSql & " and SVQ_ﾁﾗｼ配布実績.企業CD=TMP_世帯数店舗計.企業CD"
	xSql = xSql & " and SVQ_ﾁﾗｼ配布実績.店舗CD=TMP_世帯数店舗計.店舗CD"

	xSql = xSql & " where  SVQ_ﾁﾗｼ配布実績.SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & " and  SVQ_ﾁﾗｼ配布実績.作成日時 = '" & agstrDateTime & "'"	

	'帳票の出力順を判断する
	if Request("chkReaction") <> "1" Then
	
		select case Request("hidJouken")
		case 0
			xSql = xSql & " ORDER BY  SVQ_ﾁﾗｼ配布実績.企業CD, SVQ_ﾁﾗｼ配布実績.店舗CD, SVQ_ﾁﾗｼ配布実績.ｴﾘｱCD, SVQ_ﾁﾗｼ配布実績.地域CD, SVQ_ﾁﾗｼ配布実績.日付, SVQ_ﾁﾗｼ配布実績.配布方法区分, SVQ_ﾁﾗｼ配布実績.ﾁﾗｼ識別番号, SVQ_ﾁﾗｼ配布実績.担当者CD "
		case 1
			xSql = xSql & " ORDER BY  SVQ_ﾁﾗｼ配布実績.企業CD, SVQ_ﾁﾗｼ配布実績.店舗CD, SVQ_ﾁﾗｼ配布実績.日付, SVQ_ﾁﾗｼ配布実績.ｴﾘｱCD, SVQ_ﾁﾗｼ配布実績.地域CD, SVQ_ﾁﾗｼ配布実績.配布方法区分, SVQ_ﾁﾗｼ配布実績.ﾁﾗｼ識別番号, SVQ_ﾁﾗｼ配布実績.担当者CD "
		case 2
			xSql = xSql & " ORDER BY  SVQ_ﾁﾗｼ配布実績.企業CD, SVQ_ﾁﾗｼ配布実績.店舗CD, SVQ_ﾁﾗｼ配布実績.配布方法区分, SVQ_ﾁﾗｼ配布実績.ｴﾘｱCD,SVQ_ﾁﾗｼ配布実績.地域CD,SVQ_ﾁﾗｼ配布実績.日付,SVQ_ﾁﾗｼ配布実績.ﾁﾗｼ識別番号,SVQ_ﾁﾗｼ配布実績.担当者CD "
		end select
	else
		select case Request("hidJouken")
		case 0
			xSql = xSql & " ORDER BY  SVQ_ﾁﾗｼ配布実績.企業CD, SVQ_ﾁﾗｼ配布実績.店舗CD, SVQ_ﾁﾗｼ配布実績.ｴﾘｱCD, SVQ_ﾁﾗｼ配布実績.地域CD, SVQ_ﾁﾗｼ配布実績.日付, SVQ_ﾁﾗｼ配布実績.ﾁﾗｼ識別番号 "
		case 1
			xSql = xSql & " ORDER BY  SVQ_ﾁﾗｼ配布実績.企業CD, SVQ_ﾁﾗｼ配布実績.店舗CD, SVQ_ﾁﾗｼ配布実績.日付, SVQ_ﾁﾗｼ配布実績.ｴﾘｱCD, SVQ_ﾁﾗｼ配布実績.地域CD, SVQ_ﾁﾗｼ配布実績.担当者CD "
		case 2
			xSql = xSql & " ORDER BY  SVQ_ﾁﾗｼ配布実績.企業CD, SVQ_ﾁﾗｼ配布実績.店舗CD, SVQ_ﾁﾗｼ配布実績.配布方法区分, SVQ_ﾁﾗｼ配布実績.ｴﾘｱCD, SVQ_ﾁﾗｼ配布実績.地域CD, SVQ_ﾁﾗｼ配布実績.日付, SVQ_ﾁﾗｼ配布実績.ﾁﾗｼ識別番号 "
		end select
	end if

	'☆☆☆☆　Status表示　☆☆☆☆
	call csSetPGSTATUS_Bar(3)
	'☆☆☆☆　Status表示　☆☆☆☆
				
	'ｱｸﾃｨﾌﾞﾚﾎﾟｰﾄ作成
	Set rptServer = server.CreateObject(AR2_COMMON & ".RptServer")

	'デバッグ用のログを出力します。
	rptServer.Debugging = false
	rptServer.RPXName = ("gqr010.rpx")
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

	call csSetPGSTATUS_F()
	call csClsPGSTATUS()

%>
<script language="javascript">
<!--//２重クリック防止
	CommandRedrawOK();
//-->
</script>
<%
				
	If fname<> "" Then ' 成功
		Call cfConnectDatabase
		'操作監視履歴(検索終了)
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(False, agstrDateTime)
		end if
			
		'ActiveX Controlのコードを作成します。
		Call SendActiveXHTML2(false,"parent.fraCommand.afPreview();")
			
	Else '<!-- rptServer.RunReport() 失敗 -->
			
		Call SendRunReportError()
	End If
			
	Set rptServer = Nothing

	Call CloseAndCleanup()

end sub
%>

<%
Sub asMsgHTML(apstrMsg1,apstrMsg2)
'************************************************************************
'*  関数名　　: Sub asMsgHTML() 
'*  版数　　　: 001
'*  機能概要　: メッセージHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/08/16 Rev 7.8.16 新規作成  by 弥富
'************************************************************************

	call csClsPGSTATUS()

	'HTML作成
	%>
	<body OnLoad="CommandRedrawOK();">
	<CENTER>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<center>
				<font color="red">
				<strong><%=apstrMsg1%><BR><%=apstrMsg2%>
				</strong>
				</font>
			</center>
			</td>
		</tr>
	</table>
	</CENTER>
	</BODY>
	</HTML>
<%
end sub
%>