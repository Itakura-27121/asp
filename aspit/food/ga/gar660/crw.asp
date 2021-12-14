<%@ Language=VBScript %>
<% option explicit%>
<%
'************************************************************************
'*  ファイル名  : crw.asp
'*  機能概要    : 帳票出力
'*  備考        : gar660～663共通
'*  更新履歴    : 2007/12/13 Rev 7.12.13 新規作成  by 大庭
'*  更新履歴    : 2007/12/13 Rev 7.12.13 新規作成  by 大庭
'*              : 2009/06/05 Rev 9.6.5   店舗検索ポップアップを追加
'*              :                        日別データ出力に対応 By 鈴木
'*              : 2009/07/13 Rev 9.7.13  ジー企業時の企業選択条件を変更  by 鈴木
'*              : 2010/3/10 Rev 10.3.10 SVR化対応 by 大庭
'*              : Rev 18.6.19 No.18_024 宅配システム営業日報人件費率計算式変更(s-854) 検索条件に人件費率計算追加 by tamura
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

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_StyleSheet %>">
<script language="javascript">

<!--
//ブラウザの戻るボタンを無効化
history.forward();


//ｽﾃｰﾀｽｳｨﾝﾄﾞｳ表示
var subWin
function csOpenStatusWin(xSession,xCreDate,xCount,xExeData,xStyle){
	var url
	var option
	var intLeft
	var intTop

	intLeft = (screen.width - 400) / 2;
	intTop = (screen.height - 100) / 2;
	if(intLeft<0) intLeft = 0;
	if(intTop<0) intTop = 0;
	
	url = '../../common/status.asp';
	url = url + '?int_SessionID=' + xSession + '&str_creDate=' + xCreDate + '&int_count=' + xCount + '&str_exe=' + xExeData + '&str_style=' + xStyle;

	option = 'width=400,height=100,left=' + intLeft + ',top=' + intTop + ','
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)

}

//プレビュー実行後のコマンド画面の変更処理(検索データ有り) → プレビューボタン使用可能
function CommandRedrawOK()
{
	parent.fraCommand.imgKensaku.removeAttribute("disabled");
	parent.fraCommand.imgKensaku.src="../images/preview.gif";
}

-->
</script>

<%

Dim agstrSessionID		'ｾｯｼｮﾝID
Dim agstrUserID			'ﾕｰｻﾞｰID
Dim agstrDateTime		'作成日時
'*********************** add-start Ver002 By 鈴木 日別データ出力に対応
Dim agstrDateFrom		'期間開始日
Dim agstrDateTo			'期間終了日
'*********************** add-end   Ver002 By 鈴木
Dim agstrPrcID			'GAR660;通常 GAR661;FCｼﾞｰ GAR662;FCｻﾞｰ GAR663;SVR
Dim aglngKigyoCd		'ログイン企業
Dim agstrCommand		'VBへの引数
Dim agintPhase	        '出力ﾌﾗｸﾞ(0:ﾜｰｸﾃｰﾌﾞﾙ作成,1:ｱｸﾃｨﾌﾞﾚﾎﾟｰﾄ出力,999:ﾃﾞ-ﾀﾍﾞｰｽｴﾗｰ処理)


	call Main

Sub Main()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/13 Rev 7.12.13 新規作成  by 大庭
'*			  : Rev 18.6.19 No.18_024 宅配システム営業日報人件費率計算式変更(s-854) 検索条件に人件費率計算追加 by tamura
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub

	aglngKigyoCd   = Session("wk_ComCD")
	agstrPrcID     = Session("PROCID")          'GAR660:通常,GAR661:FCｼﾞｰ,GAR662:FCｻﾞｰ,GAR663:SV
	agstrUserID	   = Session("LogonID")			'ﾕｰｻﾞｰID
	agintPhase = cint(request("hidPhase"))		'0:ﾜｰｸﾃｰﾌﾞﾙ作成,1:ｱｸﾃｨﾌﾞﾚﾎﾟｰﾄ出力,999:ｴﾗｰ処理
	if agintPhase=0 then
		agstrSessionID = session.SessionID		'ｾｯｼｮﾝID
		agstrDateTime  = cfSetDatetime			'現在日時
'*********************** add-start Ver002 By 鈴木 日別データ出力に対応
		agstrDateFrom  = request("selHizuke_StartY") & "/" & right("0" & request("selHizuke_StartM"),2)& "/" & right("0" & request("selHizuke_StartD"),2)
		agstrDateto    = request("selHizuke_EndY") & "/" & right("0" & request("selHizuke_EndM"),2)& "/" & right("0" & request("selHizuke_EndD"),2)
'*********************** add-end   Ver002 By 鈴木		
	else
		agstrSessionID = request("hidSessionID")
		agstrDateTime  = request("hidDateTime")
'*********************** add-start Ver002 By 鈴木 日別データ出力に対応
		agstrDateFrom  = request("hidDateFrom")
		agstrDateto    = request("hidDateTo")
'*********************** add-end   Ver002 By 鈴木		
	end if
	

	select case agintPhase
		case 0		'更新処理
		
			'データベース接続
			if not cfConnectDatabase then
				exit sub
			end if
	
			' 操作監視履歴に開始を記録
			if PG_KANSHI = "ON" then
				call cfSrchWriteLog(false, agstrDateTime)
				call cfCloseDatabase  '接続解除	
			end If
	
			'ワークテーブル作成
			call asMkWorkTbl
		
		case 1		'レポート表示
			'call afOpenRpt
			
			'SVF化対応
			call afReportHTML
			
		case 999	'エラー処理
		
			'データベース接続
			if not cfConnectDatabase then
				exit sub
			end if	
			'操作監視履歴(検索終了)
			if PG_KANSHI="ON" then
				call cfSrchWriteEndLog(False, agstrDateTime)
			end if
			
			asDisplayMsg(request("hidErrCd"))
			
	end select
	
%>	
<body>
<form action="crw.asp" method="POST" name="frmSyuturyoku" target="_self" onsubmit="return false">
	<input type="hidden" name="hidPhase" value="0">
	<input type="hidden" name="hidSessionID" value="<%=agstrSessionID%>">
	<input type="hidden" name="hidDateTime" value="<%=agstrDateTime%>">
	<input type="hidden" name="hidDateFrom" value="<%=agstrDateFrom%>">
	<input type="hidden" name="hidDateTo" value="<%=agstrDateTo%>">
	<input type="hidden" name="hidFormat" value="<%=request("hidFormat")%>">
	<input type="hidden" name="hidOutKbn" value="<%=request("hidOutKbn")%>">
	<input type="hidden" name="hidJinkenhiritsuKeisan" value="<%=request("hidJinkenhiritsuKeisan")%>">
	<input type="hidden" name="hidErrCd">
	<input type="hidden" name="hidPage" value="<%=request("hidPage")%>">
	<input type="hidden" name="hidDate" value="<%=request("hidDate")%>">
	<input type="hidden" name="hidTime" value="<%=request("hidTime")%>">
</form>
</body>
<%
end sub

sub asMkWorkTbl
'************************************************************************
'*  関数名　　: sub asMkWorkTbl() 
'*  版数　　　: 001
'*  機能概要　: ワークテーブル作成処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: VB(gap660.exe)にて処理実行
'*  更新履歴　: 2007/12/13 Rev 7.12.13 新規作成  by 大庭
'*  　        : 2009/06/05 Ver 002 日別データ出力に対応  by 鈴木
'*  　        : 2009/07/13 Ver 003 ジー・ザー企業時の企業選択条件を変更  by 鈴木
'*			  : Rev 18.6.19 No.18_024 宅配システム営業日報人件費率計算式変更(s-854) 検索条件に人件費率計算追加 by tamura
'************************************************************************

Dim xIdx
Dim xEXE
Dim xTenpoCd
Dim xKigyoTenpoCd

	
	'対象の全企業CD+店舗CDを8桁+4桁ﾌｫｰﾏｯﾄして格納
	select case agstrPrcID
	
		case "GAR660"           '通常時
			'選択なし
			if instr(request("selTenpo") , "NOSELECT") <> 0 then
				xTenpoCd=split(request("hidAllTenpoCd"), ", ")
			else
				xTenpoCd=split(request("selTenpo"), ", ")
			end if
			
			for xIdx = 0 to ubound(xTenpoCd)
				xKigyoTenpoCd = xKigyoTenpoCd & RIGHT("0000000" & cstr(aglngKigyoCd),8) & RIGHT("000" & cstr(xTenpoCd(xIdx)),4)
			next
			
		Case "GAR661","GAR662"	'FCジー・ザー
			If InStr(Request("selTenpo") , "NOSELECT") <> 0 Then
				'店舗選択なしの場合
				xTenpoCd = split(request("hidAllKigyoTenpoCd"),", ")
			Else
				'店舗選択ありの場合
				xTenpoCd=split(request("selTenpo"), ", ")
			End If
			For xIdx = 0 To Ubound(xTenpoCd)
				If (CStr(Request("selKigyo")) = "0") Then
					'企業選択無しの場合
					xKigyoTenpoCd = xKigyoTenpoCd & xTenpoCd(xIdx)
				Else
					'企業選択有の場合
					If CLng(Left(xTenpoCd(xIdx), 8)) = CLng(Request("selKigyo")) Then
						'指定企業と一致する店舗データのみ対象とする
						xKigyoTenpoCd = xKigyoTenpoCd & xTenpoCd(xIdx)
					End If
				End If
			Next

		case "GAR663"	        'SV
			if instr(request("selTenpo") , "NOSELECT") <> 0 then
				xTenpoCd=request("hidAllTenpoCd")
			else
				xTenpoCd=request("selTenpo")
			end if
			xKigyoTenpoCd = replace(xTenpoCd,", ","")
	end select


	'gap660.exe に渡すパラメータ作成
	agstrCommand = cstr(aglngKigyoCd)					'自企業
	agstrCommand = agstrCommand & ", " & agstrSessionID	'ｾｯｼｮﾝID
	agstrCommand = agstrCommand & ", " & agstrDateTime  '作成日時
	agstrCommand = agstrCommand & ", " & agstrDateFrom
	agstrCommand = agstrCommand & ", " & agstrDateTo
	agstrCommand = agstrCommand & ", " & cstr(request("hidFormat"))			'出力ﾌｫｰﾏｯﾄ
	agstrCommand = agstrCommand & ", " & cstr(request("hidShiireKingaku"))	'本部金額/店舗金額
	agstrCommand = agstrCommand & ", " & ASPIT_TYPE
	agstrCommand = agstrCommand & ", " & agstrPrcID							'プログラムID
	agstrCommand = agstrCommand & ", " & xKigyoTenpoCd                      '対象企業CD+対象店舗CD
	agstrCommand = agstrCommand & ", " & cstr(request("hidOutKbn"))			'出力区分
	agstrCommand = agstrCommand & ", " & cstr(request("hidJinkenhiritsuKeisan"))	'人件費率計算
	
	'gap660.exe 起動
	xEXE="gap660.exe " & agstrCommand
%>
<script language="JavaScript">
<!--
	csOpenStatusWin('<%=agstrSessionID%>','<%=agstrDateTime%>',5,'<%=xEXE%>','<%=SELL_StyleSheet%>');
 -->
</script>
<%


end sub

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
'*			  : Rev 18.6.19 No.18_024 宅配システム営業日報人件費率計算式変更(s-854) 検索条件に人件費率計算追加 by tamura
'************************************************************************
	Dim xSql
	Dim xobjSvf		'帳票エンジン
	Dim xCnt

	Dim xstrJoinSql
	Dim xstrItemKigyoCD_L
	Dim xstrItemKigyoNM_L
	Dim xstrItemKigyoNM_R
	Dim xstrItemTenpoNM
	Dim xlngJskTenpoCnt
	Dim xarrJskTenpoTbl()	

On Error Resume Next
	
	afReportHTML = False
	
	'データベース接続
	if not cfConnectDatabase then
		exit Function
	end if
	
	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(Session("wk_ComCD"), Session("wk_BrcCD"), Session("wk_ComType"), "WK_TBL", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoNM_R _
						, xstrItemTenpoNM, false) Then
		'エラー
		asDisplayMsg(99)
		Call csOutputLogTxt(err.number, "afReportHTML(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error",session("ProcId"))
		Exit Function
	End If

	'----------------------------------------------
	'　企業情報をUPDATE
	'----------------------------------------------	
	xSql = "UPDATE SVA_営業日報 set "
	xSql = xSql & " 企業CDL=WK_企業CDL"
	xSql = xSql & ",企業名称L=WK_企業名称L"
	if right(session("ProcId"),1)="2" then 
		xSql = xSql & ",企業名称R=case when SVA_営業日報.企業CD = " & session("Wk_ComCd") & " then '' else WK_企業名称R end"
	else
		xSql = xSql & ",企業名称R=WK_企業名称R"
	end if
	xSql = xSql & ",店舗名称=WK_店舗名称"
	
	xSql = xSql & " FROM ("
	xSql = xSql & " select SESSIONID,作成日時,WK_TBL.企業CD,WK_TBL.店舗CD"
	xSql = xSql & "," & xstrItemKigyoCD_L & " WK_企業CDL," & xstrItemKigyoNM_L & " WK_企業名称L"
	xSql = xSql & "," & xstrItemKigyoNM_R & " WK_企業名称R"
	xSql = xSql & "," & xstrItemTenpoNM & " WK_店舗名称 "

	xSql = xSql & " from SVA_営業日報 WK_TBL "
	xSql = xSql & xstrJoinSql
	xSql = xSql & ") WK_TBL"

	xSql = xSql & " WHERE WK_TBL.SESSIONID=SVA_営業日報.SESSIONID"
	xSql = xSql & "   and WK_TBL.作成日時= SVA_営業日報.作成日時"
	xSql = xSql & "   and WK_TBL.企業CD=SVA_営業日報.企業CD"
	xSql = xSql & "   and WK_TBL.店舗CD=SVA_営業日報.店舗CD"
	xSql = xSql & "   and SVA_営業日報.SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "   and SVA_営業日報.作成日時  = '" & agstrDateTime & "'"

	'SQL実行
	objConn.EXECUTE xSql,xCnt
	
	'エラーチェック
	If err<>0 Then
		Call csOutputLogTxt(err.number, "afReportHTML(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",session("ProcId"))				
		asDisplayMsg(99)
		Exit function
	End If
	

	'----------------------------------------------
	'ワーク抽出ＳＱＬ
	'----------------------------------------------
	xSql = "SELECT * ,"
	xSql = xSql & "'※ 対応未完了は" & left(agstrDateTime,4) & "年" & mid(agstrDateTime,6,2) & "月" & mid(agstrDateTime,9,2) & "日時点での対応未完了件数です' as 本日 "
	xSql = xSql & ",RIGHT('00000000' + CONVERT(Varchar,SVA_営業日報.企業CD), 8)+RIGHT('00000000' + CONVERT(Varchar,SVA_営業日報.店舗CD), 4) + SVA_営業日報.対象期間 AS 改ページキー "
	xSql = xSql & ",SVA_営業日報.対象期間 as 対象日"
	xSql = xSql & ",case when isnull(回収_銀行入金_担当,'')='' then '' else '担当者：'+回収_銀行入金_担当+')' end as 回収担当表示"
	If (CStr(Request("hidOutKbn")) = "1") Or (agstrDateFrom = agstrDateTo) Then
		xSql = xSql & ",0 as 期間指定ﾌﾗｸﾞ"
	else
		xSql = xSql & ",1 as 期間指定ﾌﾗｸﾞ"	
	end if
	xSql = xSql & "," & Request("hidJinkenhiritsuKeisan") & " as 人件費率計算"	
	xSql = xSql & " FROM SVA_営業日報"
	xSql = xSql & " left join  SVA_営業日報_時間帯別"
	xSql = xSql & "   on  SVA_営業日報.SESSIONID= SVA_営業日報_時間帯別.SESSIONID"
	xSql = xSql & "   and SVA_営業日報.作成日時= SVA_営業日報_時間帯別.作成日時"
	xSql = xSql & "   and SVA_営業日報.企業CD= SVA_営業日報_時間帯別.企業CD"
	xSql = xSql & "   and SVA_営業日報.店舗CD= SVA_営業日報_時間帯別.店舗CD"
	If (CStr(Request("hidOutKbn")) = "1") Or (agstrDateFrom = agstrDateTo) Then
		xSql = xSql & "   AND Left(SVA_営業日報.対象期間,11)= Left(SVA_営業日報_時間帯別.対象期間,11)"
	Else
		xSql = xSql & "   AND SVA_営業日報.対象期間= SVA_営業日報_時間帯別.対象期間"
	End If
	xSql = xSql & " WHERE SVA_営業日報.SESSIONID ='" & agstrSessionID & "'"
	xSql = xSql & "   and SVA_営業日報.作成日時 ='" & agstrDateTime & "'"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       SVA_営業日報.店舗CD"
	xSql = xSql & "     , SVA_営業日報.対象期間"
		
	
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, false)
		Case SQL_NG
			'SQLエラー
			asDisplayMsg(99)
			Call csOutputLogTxt(err.number, "afReportHTML(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",session("ProcId"))				
			Exit Function
		Case SQL_DATA_NONE
			'データ無し
			asDisplayMsg(1)
			Exit Function
	End Select
	
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	select case  trim(request("hidFormat"))
	case "0"
		xobjSvf.pLayoutFileName = "gar660.xml"
	case "1"
		xobjSvf.pLayoutFileName = "gar660_1.xml"
	case "2"
		xobjSvf.pLayoutFileName = "gar660_2.xml"
	end select
	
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
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(True, agstrDateTime)
	End If
	
%>
<script language="javascript">
<!--
	CommandRedrawOK();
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
sub afOpenRpt()
'************************************************************************
'*  関数名　　: sub afOpenRpt() 
'*  版数　　　: 001
'*  機能概要　: レポート表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/13 Rev 7.12.13 新規作成  by 大庭
'*  更新履歴　: 2009/06/05 Ver 002 日別データ出力に対応  by 鈴木
'************************************************************************
Dim xSql

	on error resume next
	'データベース接続
	if not cfConnectDatabase then
		exit sub
	end if

	'ワーク抽出ＳＱＬ
	xSql = "SELECT * ," & request("hidFormat") & " as 出力ﾌｫｰﾏｯﾄ,"
	xSql = xSql & "'※ 対応未完了は" & left(agstrDateTime,4) & "年" & mid(agstrDateTime,6,2) & "月" & mid(agstrDateTime,9,2) & "日時点での対応未完了件数です' as 本日 "
	'*********************** add-start Ver002 By 鈴木 日別データ出力に対応
	xSql = xSql & "     , Convert(Varchar,WA_営業日報.店舗CD) + WA_営業日報.対象期間 AS グループCD "
	'*********************** add-end   Ver002 By 鈴木
	xSql = xSql & " FROM WA_営業日報"
	xSql = xSql & " left join  WA_営業日報_時間帯別"
	xSql = xSql & "   on  WA_営業日報.SESSIONID= WA_営業日報_時間帯別.SESSIONID"
	xSql = xSql & "   and WA_営業日報.作成日時= WA_営業日報_時間帯別.作成日時"
	xSql = xSql & "   and WA_営業日報.企業CD= WA_営業日報_時間帯別.企業CD"
	xSql = xSql & "   and WA_営業日報.店舗CD= WA_営業日報_時間帯別.店舗CD"
	'*********************** add-start Ver002 By 鈴木 日別データ出力に対応
	If (CStr(Request("hidOutKbn")) = "1") Or (agstrDateFrom = agstrDateTo) Then
		xSql = xSql & "   AND Left(WA_営業日報.対象期間,11)= Left(WA_営業日報_時間帯別.対象期間,11)"
	Else
		xSql = xSql & "   AND WA_営業日報.対象期間= WA_営業日報_時間帯別.対象期間"
	End If
	'*********************** add-end   Ver002 By 鈴木
	xSql = xSql & " WHERE WA_営業日報.SESSIONID ='" & agstrSessionID & "'"
	xSql = xSql & "   and WA_営業日報.作成日時 ='" & agstrDateTime & "'"
	'*********************** add-start Ver002 By 鈴木 日別データ出力に対応
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       WA_営業日報.店舗CD"
	xSql = xSql & "     , WA_営業日報.対象期間"
	'*********************** add-end   Ver002 By 鈴木
	'ｱｸﾃｨﾌﾞﾚﾎﾟｰﾄ作成
	Set rptServer = server.CreateObject(AR2_COMMON & ".RptServer")

	'デバッグ用のログを出力します。
	rptServer.Debugging = false
	rptServer.RPXName = ("gar660.rpx")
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

%>
<script language="javascript">
<!--
	CommandRedrawOK();
-->
</script>
<%
					
	If fname<> "" Then ' 成功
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
    'データベース接続解除
	call cfCloseDatabase

end sub

%>
<script language="javascript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

-->
</script>
<%
'************************************************************************
'*  関数名　　: csExecute(xFlg)
'*  機能概要　: バッチ終了後の処理
'*  引数　　　: xFlg 999:異常終了
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2007/12/13 Rev 7.12.13 新規作成  by 大庭
'************************************************************************
%>
<script language="JavaScript">
function csExecute(xFlg){

	switch (xFlg)
	{
		case 100:
			document.frmSyuturyoku.hidPhase.value="1";
			break;
		case 998:	//データなし
			document.frmSyuturyoku.hidPhase.value="999";
			document.frmSyuturyoku.hidErrCd.value="1";
			break;
		case 999:	//データベースエラー
			document.frmSyuturyoku.hidPhase.value="999";
			document.frmSyuturyoku.hidErrCd.value="99";
	}
		document.frmSyuturyoku.submit();
}
</script>
<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名      : asDisplayMsg()
'*  版数        : 001
'*  機能概要    : メッセージ表示HTML文作成
'*  引数        : apintMsgCd:メッセージCD
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2007/09/12 Rev 001 版数を001とする  by 田村
'************************************************************************
Dim apstrMsg
	
	select case apintMsgCd
		case 1
			apstrMsg = "検索データはありませんでした"
		case 99
			apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
%>
<script language="javascript">
<!--
	CommandRedrawOK();
-->
</script>

<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = SELL_StyleSheet  %>">
</head>
	
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
			<center>
			<font color="red"><strong><%=apstrMsg%></strong></font>
<%
end sub
%>			</center>
		</td>
	</tr>
	</table>
</body>
<!-- Err.Number : <% =Err.Number %> -->
<!-- Err.Description : <% =Err.Description %> -->
</html>

