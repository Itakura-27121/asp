<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Buffer = TRUE 
Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
DIM iWhichRpt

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
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/03/02 Ver 001 版数を001とする  by 田中
'*          　　　: Rev 19.6.28 No.18_015 軽減税率対応(s-57) by 白水
'************************************************************************

%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Buying_StyleSheet %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

function ajPrevOn(){
	parent.fraCommand.imgPreview.disabled=false;
	parent.fraCommand.imgPreview.src="../images/preview.gif";
}

//-->
</script>
</head>

<%

Dim xSQL
	
Dim agstrSessionID			'SESSIONID
Dim agstrSystemDate			'システム日付
	
Dim aglngKigyoCd			'引継企業CD
Dim aglngTenpoCd			'引継店舗CD
Dim aglngKigyoKbn			'引継企業区分
Dim agstrTaisyo				'引継対象日
Dim agstrTaisyo2			'引継対象日2
	
Dim aglngTotalData			'検索データ総数
Dim agstrTblData()			'検索データ
Dim agstrResultFlg			'検索結果フラグ
	
		
	'メイン
	call asMain
'☆☆☆　Satus表示　☆☆☆☆
	call csClsPGSTATUS()	'異常終了時対応
'☆☆☆　Satus表示　☆☆☆☆
	
Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	
'☆☆☆　Satus表示　☆☆☆☆
	apcntStatus=20
	call csSetPGSTATUS_H()
'☆☆☆　Satus表示　☆☆☆☆
	'システム日付	
	agstrSystemDate = cfSetDatetime()
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	'DB接続
	if Not(cfConnectDatabase) then
		call asErrorHTML(99)
		exit sub
	end if
'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	'操作監視履歴(検索開始)
	if PG_KANSHI="ON" then
		call cfSrchWriteLog(false,agstrSystemDate)
	end if
'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	'帳票作成処理開始ﾒｯｾｰｼﾞ制御関数
'	call csClrRPTSTATUS()
	'帳票作成処理開始ﾒｯｾｰｼﾞ表示
'	call csSetRPTSTATUS()

	'レポート表示
	call asOpenRpt

end sub
%>

<%
Sub asOpenRpt()
'************************************************************************
'*  関数名　　: Sub asOpenRpt() 
'*  版数　　　: 003
'*  機能概要　: レポート表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/02 Ver 001 版数を001とする  by 田中
'*          　: 2009/04/28 Ver 002 帳票の企業名称をM_企業の企業略称に変更 by 鈴木
'*          　: 2010/05/06 Ver 003 SVF帳票化対応 by 樋野
'*          　: Rev 19.6.28 No.18_015 軽減税率対応(s-57) by 白水
'************************************************************************
Dim xCommand		'ｺﾏﾝﾄﾞ
Dim xErr	
Dim xSQL			'SQL 
Dim xobjSvf			'帳票エンジン
Dim xCnt 
Dim aglngYusenCd
Dim xarrTempDataTbl()	'一時データ保持配列
Dim xintTempDataCnt		'一時データ件数
Dim agstrReducedTaxRateStartFlg	'軽減税率開始ﾌﾗｸﾞ(0:開始前 1:開始後)
Dim agstrProcedureName  'プロシージャ名用変数
Dim agstrWorkTableName  'ワークテーブル名用変数
Dim agstrLayoutFileName 'レイアウトファイル名用変数

On error Resume next	
	'******引継データセット******
	'SESSIONID
	agstrSessionID = session.SessionID
	
	
	'引継企業CD
	aglngKigyoCd   = Session("Wk_ComCd")
	'引継店舗CD
	aglngTenpoCd   = Session("wk_BrcCD")
	'引継企業区分				
	aglngKigyoKbn  = Session("wk_ComType")	
	
	
	'引継対象日					
	agstrTaisyo = Request("Taisyo_Year") & "/" & Request("Taisyo_Month") & "/" & Request("Taisyo_Day")
	agstrTaisyo = Format(agstrTaisyo,"yyyy/mm/dd")
	
    '軽減税率開始ﾌﾗｸﾞ
	agstrReducedTaxRateStartFlg = 0

	'******全ての仕入先で締年月が(M_ｺﾝﾄﾛｰﾙ.軽減税率開始日)より前のデータが存在するかチェック******
	xSQL = ""
	xSQL = xSQL & " SELECT  "
	xSQL = xSQL & "   仕入先CD "
	xSQL = xSQL & " FROM  "
	xSQL = xSQL & "   M_企業仕入先 WITH(NOLOCK)"
	xSQL = xSQL & " WHERE 企業CD = " & aglngKigyoCd 
	xSQL = xSQL & "   AND dbo.fn_GetGetsudo('" & agstrTaisyo & "', M_企業仕入先.締日, 1) <  "
	xSQL = xSQL & "   ( SELECT  "
	xSQL = xSQL & "       LEFT(軽減税率開始日,7) "
	xSQL = xSQL & "     FROM M_ｺﾝﾄﾛｰﾙ WITH(NOLOCK)"
	xSQL = xSQL & "     WHERE ID = 1 "
	xSQL = xSQL & "    ) "
	'SQL実行		
	Select Case cfMkArraySearchDataSecond(xSQL, xintTempDataCnt, xarrTempDataTbl, False)	
		Case SQL_NG
			call asErrorHTML(99)
			call csOutputLogTxt(err.number, "asOpenRpt(meisai.asp):" & err.Description & "【SQL】" & xSQL, "Error","gkr030")
			Exit sub
		Case SQL_DATA_NONE
			'データ無し
	        agstrReducedTaxRateStartFlg = 1 '軽減税率開始
	End Select


	'******ワークテーブルの作成******
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

    '名称切替
	if agstrReducedTaxRateStartFlg = 0 then
        agstrProcedureName  = "PK_SVK_買掛金残高照会"
        agstrWorkTableName  = "SVK_買掛残高照会"
        agstrLayoutFileName = "gkr030.xml"
    else
        agstrProcedureName  = "PK_SVK_買掛金残高照会k"
        agstrWorkTableName  = "SVK_買掛残高照会k"
        agstrLayoutFileName = "gkr030k.xml"
    end if		
	
	'ｵﾌﾞｼﾞｪｸﾄ生成
	Set xCommand = Server.CreateObject ("ADODB.Command")
	
	'SVK_買掛残高照会作成
	With xCommand
		'ｺﾈｸﾄ
		Set .ActiveConnection = objConn
		'TimeOut時間の設定
		.CommandTimeout = SQL_TIMEOUT
		'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
		.CommandType = 4
		'ｽﾄｱﾄﾞ名設定	
		.CommandText = agstrProcedureName

		'ﾊﾟﾗﾒｰﾀ設定
		.Parameters.Append .CreateParameter("Return_Value",3,4)						'結果戻り値
		.Parameters.Append .CreateParameter("KigyoCd ",3,1,,aglngKigyoCd)			'企業CD
		.Parameters.Append .CreateParameter("SessionID",200,1,20,agstrSessionID)	'SESSIONID
		.Parameters.Append .CreateParameter("SystemDate",200,1,19,agstrSystemDate)	'システム日付
		.Parameters.Append .CreateParameter("Taisyo ",200,1,10,agstrTaisyo)			'対象日
 		.Parameters.Append .CreateParameter("YusenKbn",3,1,,Request("radYusenCd"))	'仕入先CD優先区分
		
		'実行
		.Execute	
		
		If Err.number <> 0 Then
			'エラー時、ログ出力
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & "ｽﾄｱﾄﾞ:" & agstrProcedureName, "Error", "gkr030")
			call asErrorHTML(1)
			exit sub
		end if		
	end with
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	
	'戻り値により画面表示
	xErr=xCommand.Parameters("Return_Value").Value

	'エラーチェック
	if Not(xErr=0 and xErr<>"") then
		if xErr="" then
			xErr=99
		end if
		select case xErr
		case 100
		'M_企業仕入先にデータ無し
			call asErrorHTML(0)
			exit sub
		case 200
		'該当データ無し
			call asErrorHTML(1)
			exit sub
		case else
		'その他のDBエラー
			call asErrorHTML(2)
			exit sub		
		end select
	end if
	
	agstrTaisyo = Request("Taisyo_Year") & "年" & right("00" & Request("Taisyo_Month"),2) & "月" & right("00" & Request("Taisyo_Day"),2) & "日" 
	
	'ｵﾌﾞｼﾞｪｸﾄ解放
	Set xCommand = Nothing


	xSQL = "UPDATE " & agstrWorkTableName & " set "
	xSQL = xSQL & " 店舗CD='" & aglngTenpoCd & "'"
	xSQL = xSQL & ",対象日='" & agstrTaisyo & "'"
	xSQL = xSQL & " WHERE " & agstrWorkTableName & ".SESSIONID = '" & agstrSessionID & "'"
	xSQL = xSQL & "   and " & agstrWorkTableName & ".作成日時  = '" & agstrSystemDate & "'"	
	'SQL実行
	xCnt = 0
	objConn.commandtimeout = 120
	Server.ScriptTimeout   = 120
	objConn.EXECUTE xSQL,xCnt
		
	'エラーチェック
	if err<>0 then
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "asOpenRpt(meisai.asp):" & err.Description & "【SQL】" & xSQL, "Error","gkr030")
		exit sub		
	end if	
	
	
	Dim xstrJoinSql
	Dim xstrItemKigyoCD_L
	Dim xstrItemKigyoNM_L
	Dim xstrItemKigyoDisp_R
	Dim xstrItemTenpoNM
	Dim xlngJskTenpoCnt
	Dim xarrJskTenpoTbl()
	
On Error Resume Next

	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	if not cfGetRptDispConf(aglngKigyoCd, aglngTenpoCd, aglngKigyoKbn, _
							"WK_TBL", "企業CD", "店舗CD", _
							xstrJoinSql, _
							xstrItemKigyoCD_L, xstrItemKigyoNM_L , _
							xstrItemKigyoDisp_R, xstrItemTenpoNM , _
							false) then					
		'エラー
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "asOpenRpt(meisai.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error","gkr030")
 		exit sub
	end if

	xSQL = ""
	xSQL = "UPDATE " & agstrWorkTableName & " set "
	xSQL = xSQL & " 企業CDL=WK_企業CDL"
	xSQL = xSQL & ",企業名称L=WK_企業名称L"
	xSQL = xSQL & ",店舗名称=WK_店舗名称"
	xSQL = xSQL & " FROM ("
	xSQL = xSQL & " select "
	xSQL = xSQL & " SESSIONID,"
	xSQL = xSQL & " 作成日時,"
	xSQL = xSQL & " WK_TBL.企業CD" & ","
	xSQL = xSQL & " WK_TBL.店舗CD" & ","
	xSQL = xSQL & xstrItemKigyoCD_L	  & " AS WK_企業CDL"	& ","
	xSQL = xSQL & xstrItemKigyoNM_L   & " AS WK_企業名称L"	& ","
	xSQL = xSQL & xstrItemKigyoDisp_R & " AS WK_企業名称R"	& ","
	xSQL = xSQL & xstrItemTenpoNM     & " AS WK_店舗名称 " 
	xSQL = xSQL & " from " & agstrWorkTableName & " WK_TBL "
	xSQL = xSQL & xstrJoinSql
	xSQL = xSQL & ") WK_TBL"
	xSQL = xSQL & " WHERE WK_TBL.SESSIONID=" & agstrWorkTableName & ".SESSIONID"
	xSQL = xSQL & "   and WK_TBL.作成日時= " & agstrWorkTableName & ".作成日時"
	xSQL = xSQL & "   and WK_TBL.企業CD=" & agstrWorkTableName & ".企業CD"
	xSQL = xSQL & "   and " & agstrWorkTableName & ".SESSIONID = '" & agstrSessionID & "'"
	xSQL = xSQL & "   and " & agstrWorkTableName & ".作成日時  = '" & agstrSystemDate & "'"

	'SQL実行
	xCnt = 0
	objConn.commandtimeout = 120
	Server.ScriptTimeout   = 120
	objConn.EXECUTE xSQL,xCnt
		
	'エラーチェック
	if err<>0 then
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "asOpenRpt(meisai.asp):" & err.Description & "【SQL】" & xSQL, "Error","gkr030")
		exit sub		
	end if	
	
	
'SVF帳票作成
'★★★★ここから★★★★★

	'帳票データの存在チェック

	xSQL	= ""
	xSQL	= " SELECT * " & _
			  "  , '00000000000' AS 改ページキー" & _
			  " From " & agstrWorkTableName & " " & _
			  " WHERE SESSIONID = '" & agstrSessionID & "' and" & _
			  " 作成日時 = '" & agstrSystemDate & "'" & _
			  " order by CASE WHEN IsNumeric(支払先CD)=1 THEN 0 ELSE 1 END,支払先CD"
	Select Case csIsReportDataExist(xSQL, false)
		Case SQL_NG
			'SQLエラー
			call asErrorHTML(99)
			call csOutputLogTxt(err.number, "asOpenRpt(meisai.asp):" & err.Description & "【SQL】" & xSQL, "Error","gkr030")
			Exit sub
		Case SQL_DATA_NONE
			'データ無し
			call asErrorHTML(1)
			Exit sub
	End Select									

'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = agstrLayoutFileName

	'データ抽出SQL
	xobjSvf.pSql = xSQL
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	
	'オブジェクトの破棄
	Set xobjSvf = No
	
	'操作監視履歴(検索終了)
	if PG_KANSHI="ON" then
		call cfSrchWriteEndLog(false,agstrSystemDate)
	end if

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆
%>
<script Language="JavaScript">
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

'★★★★ここまで★★★★★
	
    'データベース接続解除
	call cfCloseDatabase
	
end sub
%>	

<%
Sub asErrorHTML(pErr)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: apintError :エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/02 Ver 001 版数を001とする  by 田中
'************************************************************************
Dim xMsg  'エラーメッセージ

	if cint(pErr)=0 then
		'操作監視履歴(検索終了)
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(false,agstrSystemDate)
		end if
	end if
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆
	
	'エラー分別
	select case pErr
	case 0
		xMsg = "企業仕入先マスタに必要なデータがありませんでした"
	case 1
		xMsg = "WKテーブルの作成に失敗しました"
	case else
		xMsg = "データベースエラー(管理者に問い合わせてください)"
	end select
	
	'HTML作成
%>
<body onload="ajPrevOn();">

	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center">
		<font color="red" ><strong><% = xMsg%><strong></font>
	</td></tr>
	</table>
	</center>

</body>
</html>
	
<%
end sub
%>
