<%@ Language=VBScript %>
<% option explicit%>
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
<title>入金確定書(プレビュー)</title>
<link rel="StyleSheet" type="text/css" href="<% = BUYING_STYLESHEET %>">

<script language="javascript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//Windowを閉じる 
function asCloseWin(){
	top.window.close();
}

function afAblePreview() {
	parent.opener.document.imgKensaku.src = '../images/kensakukaishi.gif';
	parent.opener.document.imgKensaku.disabled = false;
	parent.opener.document.imgPreview.src = '../images/preview.gif';
	parent.opener.document.imgPreview.disabled = false;
}

-->
</script>
<%
Dim agbolPageFlg
Dim xSQL

dim aglngShiiresakiCd			'引継仕入先CD
dim agstrUserId					'引継ﾕｰｻﾞID
	
Dim aglngKigyoCnt				'対象企業CD総数
Dim aglngKigyoCnt_Meisai		'対象企業CD（明細有り）総数

Dim agstrShimeYM				'締年月

dim agstrKigyoCd				'引継企業CD
dim agstrKigyoCd_Meisai			'引継企業CD（明細有り）

dim aglngResultFlg				'WKテーブル作成プロシージャ実行結果
Dim apstrSysDate			'更新日付セット
Dim apReducedTaxRateStartDate			'軽減税率開始日
Dim apReducedTaxRateStartFlag			'0:締年月が軽減税率開始前 1:締年月が軽減税率開始後

'メイン
call Main

sub Main()
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	apcntStatus = 20
	Call csSetPGSTATUS_H()

	'明細表示
	call asMeisaiHTML	

End sub
%>
	
<%
sub asMeisaiHTML
'************************************************************************
'*  関数名　　: Sub asMeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/02/22 Ver 001 版数を001とする  by 中本
'*  更新履歴　: 2001/11/26 Ver 002 検索条件追加対応(データ取得・変換・Wk)  by 宮城
'*			　: 2010/03/17 Rev 10.3.23 SVF対応 by 弓山
'*			  : 2010/08/04 Rev 10.8.04 表示区分追加 by 樋野
'************************************************************************
	dim apintIndex				'ループカウンタ
	dim apintIndex2				'ループカウンタ
	dim apintMeisaiFlg			'明細有無フラグ
	dim apKigyoCd				'企業CD
	dim apKigyoCd_Meisai		'明細ありの企業CD
	dim apobjCommand			'ｺﾏﾝﾄﾞ
	Dim aplngcChecked_Meisai	'対象企業CD（明細有り）
	Dim apstrKigyoCd_Tenpo
	Dim aplngKigyoCd_TenpoCnt
	dim apShiiresakiCnt_All
	dim apstrShiiresaki_All
	dim aparrSyuturyoku
	Dim apSQL
	Dim apTempCnt
	Dim apTempData()

	Dim xobjSvf		'帳票エンジン

	On Error Resume Next
	
	'M_仕入先存在チェック

	'2001/05/22 fujita コメント
	'if afShiiresakiMChk(Replace(Request("chkSentaku")," ","")) = false then exit sub
	
	'引継値セット
'	agstrUserId = Request("hidUserId")
	aglngShiiresakiCd = clng(Request("hidShiiresakiCd"))
	agstrShimeYM = Request("hidShimeYM")
    apReducedTaxRateStartDate = Request("hidReducedTaxRateStartDate")
    If Left(apReducedTaxRateStartDate, 7) <= agstrShimeYM Then
        apReducedTaxRateStartFlag = 1
    Else
        apReducedTaxRateStartFlag = 0
    End If
	'選択企業CD
	apKigyoCd = Split(Replace(Request("chkSentaku")," ",""),",")
	'apKigyoCd_Meisai = Split(Replace(Request("chkMeisai")," ",""),",")
	
	'企業CDセット 全件
	apstrShiiresaki_All = Split(Replace(Request("hidShiirecd")," ",""),",")
	
	'企業CD件数セット 全件
	apShiiresakiCnt_All = ubound(apstrShiiresaki_All)
	
	
	'ラジオボタンの値を取得  2001/11/20 miyagi 
	aparrSyuturyoku = Request("chkMeisai0")
	for apintIndex = 1 to apShiiresakiCnt_All
		aparrSyuturyoku = aparrSyuturyoku & "," & Request("chkMeisai" & apintIndex & "")	
	next
	aparrSyuturyoku = Split(aparrSyuturyoku,",")
	
	'選択企業CD件数セット
	aglngKigyoCnt = ubound(apKigyoCd)

	'ラジオボタン件数（明細有り）セット
	aglngKigyoCnt_Meisai = ubound(aparrSyuturyoku)
	
	'選択企業CDセット
	agstrKigyoCd = ""
	for apintIndex = 0 to aglngKigyoCnt
		agstrKigyoCd = agstrKigyoCd & Right("00000000" & apKigyoCd(apintIndex),8)
	next
		
	
	'企業Cdセット
	agstrKigyoCd_Meisai = ""
	aglngKigyoCnt_Meisai = -1
	apstrKigyoCd_Tenpo = ""
	aplngKigyoCd_TenpoCnt = -1
	for apintIndex = 0 to aglngKigyoCnt	'選択数
		apintIndex2 = 0
		'検索条件別に企業CDを振り分ける
		do until apintIndex2 > apShiiresakiCnt_All	'全件数
			if apstrShiiresaki_All(apintIndex2) = apKigyoCd(apintIndex) then	'全件分の企業CD = 選択企業CD
				select case cint(aparrSyuturyoku(apintIndex2))	'出力方法配列(全件分)
				case 0	'伝票単位
					agstrKigyoCd_Meisai = agstrKigyoCd_Meisai & Right("00000000" & apKigyoCd(apintIndex),8)
					aglngKigyoCnt_Meisai = aglngKigyoCnt_Meisai + 1
					exit do
				case 1	'明細なし
					exit do
				case 2	'店舗単位
					apstrKigyoCd_Tenpo = apstrKigyoCd_Tenpo & Right("00000000" & apKigyoCd(apintIndex),8)
					aplngKigyoCd_TenpoCnt = aplngKigyoCd_TenpoCnt + 1
					exit do
				end select
			end if
			apintIndex2 = apintIndex2 + 1	
		loop
	next
	
	'企業CD（明細有り）セット
	'agstrKigyoCd_Meisai = ""
	'aplngcChecked_Meisai = -1
	'for apintIndex = 0 to aglngKigyoCnt_Meisai
	'	apintIndex2 = 0
		'選択チェックされていないものを省く
	'	do while apintIndex2 <=	aglngKigyoCnt
	'		if apKigyoCd(apintIndex2) = apKigyoCd_Meisai(apintIndex) then
	'			agstrKigyoCd_Meisai = agstrKigyoCd_Meisai & Right("00000000" & apKigyoCd_Meisai(apintIndex),8)
	'			aplngcChecked_Meisai = aplngcChecked_Meisai + 1
	'			exit do
	'		end if
	'		apintIndex2 = apintIndex2 + 1	
	'	loop
	'next

	'作成日時セット
	apstrSysDate = cfSetDatetime()

	'DB接続
	call cfConnectDatabase

	If PG_KANSHI = "ON" Then
		Call cfSrchWriteLog(false, apstrSysDate)
	End If
	Call csSetPGSTATUS_Bar(1)

	'ｵﾌﾞｼﾞｪｸﾄ生成
	Set apobjCommand = Server.CreateObject ("ADODB.Command")
	
	'入金確定書WK作成処理
	With apobjCommand
		'ｺﾈｸﾄ
		Set .ActiveConnection = objConn
		'TimeOut時間の設定
		.CommandTimeout = SQL_TIMEOUT
		'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
		.CommandType = 4
		'ｽﾄｱﾄﾞ名設定	
		.CommandText = "PK_SVK_入金確定書"
		'ﾊﾟﾗﾒｰﾀ設定
		.Parameters.Append .CreateParameter("Return_Value",3,4)									            '結果戻り値
		.Parameters.Append .CreateParameter("SessionID",200,1,20,SESSION.SessionID)				            'ｾｯｼｮﾝID
		.Parameters.Append .CreateParameter("WkTime",200,1,19,apstrSysDate)						            '作成日時
		.Parameters.Append .CreateParameter("WkTime_sq",200,1,21,"'" & apstrSysDate & "'")		            '作成日時シングルクォート付き
		.Parameters.Append .CreateParameter("ShiiresakiCd",3,1,,aglngShiiresakiCd)				            '企業CD
		.Parameters.Append .CreateParameter("ShimeYM",200,1,8,agstrShimeYM)						            '締年月
		.Parameters.Append .CreateParameter("KigyoData",200,1,1600,agstrKigyoCd)				            '明細データ
		.Parameters.Append .CreateParameter("KigyoData_Meisai",200,1,1600,agstrKigyoCd_Meisai)	            '明細データ
		.Parameters.Append .CreateParameter("KigyoData_Tenpo",200,1,1600,apstrKigyoCd_Tenpo)	            '店舗集計明細データ
		.Parameters.Append .CreateParameter("KigyoCnt",3,1,,aglngKigyoCnt)						            '明細カウント
		.Parameters.Append .CreateParameter("KigyoCnt_Meisai",3,1,,aglngKigyoCnt_Meisai)		            '明細カウント
		.Parameters.Append .CreateParameter("KigyoCnt_Tenpo",3,1,,aplngKigyoCd_TenpoCnt)		            '店舗集計明細カウント
		.Parameters.Append .CreateParameter("ReduceTaxRateStartFlag",3,1,,apReducedTaxRateStartFlag)		'軽減税率開始フラグ

		Err.number = 0

		'実行
		.Execute
		If Err.number <> 0 Then
			'エラー時、ログ出力
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & "ｽﾄｱﾄﾞ:PK_SVK_入金確定書", "Error", "gkr100")
			
			%>
			<body onload="afAblePreview();">
			<center>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
			<td NOWRAP align="center">
					<font color="red">
					<strong>WKテーブルの作成に失敗しました</strong>
					</font>
					<p>
					<p>
					<form target="RptFrame" id=form1 name=form1>
						<input type="button" value="閉じる" style="HEIGHT: 25px; WIDTH: 80px" id="button1" name="button1" onclick="asCloseWin();">
					</form>
			</td></tr>
			</table>		
			</center>
			</body>
			</html>
			<%
			exit sub
		End If
		
		'戻り値により画面表示
		IF apobjCommand.Parameters("Return_Value").Value <> 0 then
			select case apobjCommand.Parameters("Return_Value").Value
			case 100
			'企業仕入先マスタにデータナシ
				%>
				<body onload="afAblePreview();">
				<center>
				<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
				<tr align="center">
				<td NOWRAP align="center">
						<font color="red">
						<strong>企業仕入先マスタにデータがありませんでした</strong>
						</font>
						<p>
						<p>
						<form target="RptFrame" id=form1 name=form1>
							<input type="button" value="閉じる" style="HEIGHT: 25px; WIDTH: 80px" id="button1" name="button1" onclick="asCloseWin();">
						</form>
				</td></tr>
				</table>		
				</center>
				</body>
				</html>
				<%
				exit sub
			case else
			'その他のDBエラー
				%>
				<body onload="afAblePreview();">
				<center>
				<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
				<tr align="center">
				<td NOWRAP align="center">
						<font color="red">
						<strong>データベースエラー(管理者に問い合わせてください)</strong>
						</font>
						<p>
						<p>
						<form target="RptFrame" id=form1 name=form1>
							<input type="button" value="閉じる" style="HEIGHT: 25px; WIDTH: 80px" id="button1" name="button1" onclick="asCloseWin();">
						</form>
				</td></tr>
				</table>		
				</center>
				</body>
				</html>
				<%
				exit sub		
			end select
		end if	
	End With

	'ｵﾌﾞｼﾞｪｸﾄ解放
	Set apobjCommand = Nothing

	'----------------------------------------------
	'　DB接続解除
	'----------------------------------------------
	Call cfCloseDatabase

	'ｱｸﾃｨﾌﾞﾚﾎﾟｰﾄ作成
	'★★★★ここから★★★★★
	Call csSetPGSTATUS_Bar(5)

	apSQL = "select "
	apSQL = apSQL & " SVK_入金確定書HF.SESSIONID ,"
	apSQL = apSQL & " SVK_入金確定書HF.作成日時 ,"
	apSQL = apSQL & " SVK_入金確定書HF.企業CD ,"
	apSQL = apSQL & " SVK_入金確定書HF.仕入先CD ,"
	apSQL = apSQL & " 郵便番号 ,"
	apSQL = apSQL & " 住所1行目 ,"
	apSQL = apSQL & " 住所2行目 ,"
	apSQL = apSQL & " 仕入先名称 ,"
	apSQL = apSQL & " 代表者名 ,"
	apSQL = apSQL & " SVK_入金確定書HF.締日 ,"
	apSQL = apSQL & " SVK_入金確定書HF.支払日 ,"
	apSQL = apSQL & " 前回残高 ,"
	apSQL = apSQL & " 支払額 ,"
	apSQL = apSQL & " 仕入額 ,"
	apSQL = apSQL & " 消費税額 ,"
	apSQL = apSQL & " 仕入合計額 ,"
	apSQL = apSQL & " 今回支払額 ,"
	apSQL = apSQL & " 自社住所1 ,"
	apSQL = apSQL & " 自社住所2 ,"
	apSQL = apSQL & " 自社名称 ,"
	apSQL = apSQL & " 自社TEL ,"
	apSQL = apSQL & " 行番号 ,"
	apSQL = apSQL & " 日付 ,"
	apSQL = apSQL & " 伝票区分 ,"
	apSQL = apSQL & " 伝票番号 ,"
	apSQL = apSQL & " 店舗CD ,"
	apSQL = apSQL & " 店舗名称 ,"
	apSQL = apSQL & " 区分 ,"
	apSQL = apSQL & " 金額 ,"
	apSQL = apSQL & " SVK_入金確定書MF.消費税計算区分 ,"
	apSQL = apSQL & " 消費税 ,"
	apSQL = apSQL & " 表示区分 "
    If apReducedTaxRateStartFlag = 1 Then
	    apSQL = apSQL & " , 項目別合計 "
	    apSQL = apSQL & " , 非課税対象フラグ "
    End If
	apSQL = apSQL & " from SVK_入金確定書HF "
    If apReducedTaxRateStartFlag = 1 Then
	    apSQL = apSQL & " inner join SVK_入金確定書kMF AS SVK_入金確定書MF "
    Else
	    apSQL = apSQL & " inner join SVK_入金確定書MF "
    End If
	apSQL = apSQL & "  ON SVK_入金確定書HF.企業CD    = SVK_入金確定書MF.企業CD "
	apSQL = apSQL & " and SVK_入金確定書HF.SESSIONID = SVK_入金確定書MF.SESSIONID "
	apSQL = apSQL & " and SVK_入金確定書HF.作成日時  = SVK_入金確定書MF.作成日時 "
	apSQL = apSQL & " and SVK_入金確定書HF.仕入先CD  = SVK_入金確定書MF.仕入先CD "
	apSQL = apSQL & " where SVK_入金確定書HF.SESSIONID = '" & SESSION.SessionID & "' "
	apSQL = apSQL & " and SVK_入金確定書HF.作成日時 = '" & apstrSysDate & "' "
	apSQL = apSQL & " order by SVK_入金確定書MF.企業CD, SVK_入金確定書MF.伝票区分, SVK_入金確定書MF.日付 "
	apSQL = apSQL & " , SVK_入金確定書MF.店舗CD, SVK_入金確定書MF.行番号 "
    If apReducedTaxRateStartFlag = 1 Then
	    apSQL = apSQL & " , SVK_入金確定書MF.明細区分 "
	    apSQL = apSQL & " , SVK_入金確定書MF.項目別合計 "
    End If

'	' 対象データがあるか調べる
'	Select Case cfMkArraySearchData(apSQL, apTempCnt, apTempData, false)
'		Case SQL_DATA_NONE, SQL_DATA_DEL
'			Call asDataNoneHTML()
'			Exit Sub
'		Case SQL_NG
'			Call asErrorHTML()
'			Exit Sub
'	End Select

	'帳票データの存在チェック
	Select Case csIsReportDataExist(apSQL, True)
		Case SQL_NG
			'エラー時、ログ出力
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & apSQL, "Error", "gkr100")
			'SQLエラー
			Call asErrorHTML()
 			Exit Sub
		Case SQL_DATA_NONE
			'データ無し
			Call asDataNoneHTML()
			Exit Sub
	End Select
	

	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
    If apReducedTaxRateStartFlag = 1 Then
	    xobjSvf.pLayoutFileName = "gkr100k.xml"
    Else
	    xobjSvf.pLayoutFileName = "gkr100.xml"
    End If
	'データ抽出SQL
	xobjSvf.pSql = apSQL
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")

	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing


'	Set rptServer = server.CreateObject (AR2_COMMON & ".RptServer")

'	rptServer.Debugging = false
'	rptServer.RPXName = ("gkr100.rpx")
'	rptServer.SQL = apSQL
'	rptServer.CommandTime = RPT_TIMEOUT
'	rptServer.ConnectString = DB_CONNECTSTRING_ARPT
'	rptServer.RptPath = RPT_OUTPUT_PATH
'	rptServer.RpxPath = RPX_PATH
'	rptServer.PagePtn = Request("hidPage")
'	rptServer.DatePtn = Request("hidDate")
'	rptServer.TimePtn = Request("hidTime")
'	fname = rptServer.SaveToRDFFile()

	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()

%>
<script language="JavaScript">
<!--//
afAblePreview();
//-->
</script>
<%

	If fname <> "" Then
		If PG_KANSHI = "ON" Then
			Call cfSrchWriteEndLog(false, apstrSysDate)
		End If

'		Call cfCloseDatabase
'		Call SendActiveXHTML(true, "opener.parent.fraCommand.afPreview();")

		Call SendActiveXHTML_PDF(true, "opener.parent.fraCommand.afPreview();")

	Else
		Call SendRunReportError()
	End If

	Set rptServer = Nothing

	Call CloseAndCleanup()

''		Set rptServer = CreateObject(AR_GKR100 & ".ReportServer")
''		rptServer.rptConnectString = DB_CONNECTSTRING_ARPT
''			
''		iWhichRpt = CInt(Request.QueryString("cboReport"))
''
''		rptServer.Report = cint(RPT_GKR100)
''
''		rptServer.EnhancedLogging=False
''		rptServer.RptPath = RPT_OUTPUT_PATH
''
''		rptServer.SQL = " SELECT * FROM WK_入金確定書HF" & _
''						" INNER JOIN WK_入金確定書MF ON" & _
''						" WK_入金確定書HF.企業CD =  WK_入金確定書MF.企業CD AND" & _
''						" WK_入金確定書HF.SESSIONID =  WK_入金確定書MF.SESSIONID AND" & _
''						" WK_入金確定書HF.作成日時 =  WK_入金確定書MF.作成日時 AND" & _
''						" WK_入金確定書HF.仕入先CD = WK_入金確定書MF.仕入先CD" & _   
''						" WHERE WK_入金確定書HF.SESSIONID = '" & SESSION.SessionID & "' AND WK_入金確定書HF.作成日時='" & apstrSysDate & "'" & _
''						" ORDER BY WK_入金確定書MF.企業CD,WK_入金確定書MF.伝票区分,WK_入金確定書MF.日付,WK_入金確定書MF.店舗CD,WK_入金確定書MF.行番号"
''
''		'ﾊﾟﾗﾒｰﾀ指定(ﾍﾟｰｼﾞ・日付・時間)
''		rptServer.PagePtn = Request("hidPage")
''		rptServer.DatePtn = Request("hidDate")
''		rptServer.timePtn = Request("hidTime")
''			
''		'レポートを作成します。
''		bRunSuccess = rptServer.RunReport()
''
''		fName = rptServer.FileName
''				
''		If  bRunSuccess  Then ' 成功
''			
''			'ActiveX Controlのコードを作成します。
''			Call SendActiveXHTML(true,"opener.parent.fraCommand.afPreview();")
''			
''		Else '<!-- rptServer.RunReport() 失敗 -->
''			
''			Call SendRunReportError()
''		End If
''			
''		Set rptServer = Nothing
''
''		Call CloseAndCleanup()
''
''	'★★★★ここまで★★★★★

	'DB接続解除
	call cfCloseDatabase

end sub
%>

<%
Sub asDataNoneHTML()
'************************************************************************
'*  関数名　　: Sub asDataNone_HTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 山本
'************************************************************************
	If PG_KANSHI = "ON" Then
		Call cfSrchWriteEndLog(false, apstrSysDate)
	End If

	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()

	'HTML作成
	%>
	<body onload="afAblePreview();">
	<table width="100%" height="100%">
	<TR align="center" ><TD align=center>
	<strong><font color="red">検索データはありませんでした</font></strong>
	<p>
	<form target="RptFrame">
	<input type="button" value="閉じる" style="HEIGHT: 25px; WIDTH: 80px" id="button1" name="button1" onclick="asCloseWin();">
	</form>
	</TD>
	</TR>
	</TABLE>
	</body>
	</html>
	<%
end sub

Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: 異常エラー時
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/09/08 Rev 6.9.8. 新規作成 by 安倍
'************************************************************************
	If PG_KANSHI = "ON" Then
		Call cfSrchWriteEndLog(false, apstrSysDate)
	End If

	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()

	'HTML作成
	%>
	<body onload="afAblePreview();">
	<table width="100%" height="100%">
	<TR align="center" ><TD align=center>
	<strong><font color="red">データベースエラー(管理者に問い合せてください)</font></strong>
	<p>
	<form target="RptFrame">
	<input type="button" value="閉じる" style="HEIGHT: 25px; WIDTH: 80px" id="button1" name="button1" onclick="asCloseWin();">
	</form>
	</TD>
	</TR>
	</TABLE>
	</body>
	</html>
	<%
end sub
%>

<%
Function afShiiresakiMChk(apstrShiiresakiCd)
'************************************************************************
'*  関数名　　: Sub afShiiresakiMChk() 
'*  版数　　　: 001
'*  機能概要　: 仕入先マスタ存在チェック
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/02/13 Ver 001 版数を001とする  by 中本
'************************************************************************

	afShiiresakiMChk = false

	'データベース接続
	call cfConnectDatabase

	'データ重複チェック
	xStr ="select 仕入先CD From M_仕入先 " 
	xStr = xStr & "where 仕入先CD IN (" & apstrShiiresakiCd & ")" 

	objRS.Open xStr,objConn

	if objRS.EOF=true then
		%>
		<body onload="afAblePreview();">
		<center>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
		<td NOWRAP align="center">
				<font color="red">
				<strong>仕入先マスタにデータがありませんでした</strong>
				</font>
				<p>
				<p>
				<form target="RptFrame" id=form1 name=form1>
					<input type="button" value="閉じる" style="HEIGHT: 25px; WIDTH: 80px" id="button1" name="button1" onclick="asCloseWin();">
				</form>
		</td></tr>
		</table>		
		</center>
		</body>
		</html>
		<%
		objRS.Close
		Set objRS = Nothing
		objConn.Close
		Set objConn = Nothing
		exit function
	end if
	
	objRS.Close

	afShiiresakiMChk = true
	
end function
%>


