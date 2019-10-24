<%@ Language=VBScript %>
<%
'************************************************************************
'*  ファイル名　  : crw.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 
'*  備考　　　　　:
'*  更新履歴　　　: 2001/10/31 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>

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
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GC_STYLESHEET %>">

<script language="javascript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//検索実行後のコマンド画面の変更処理(検索データ無し)
function CommandRedrawNone()
{
	parent.fraCommand.location.href="command.asp"
}
-->
</script></head>
<%


Dim agvalTblData()		'検索結果データ
Dim agvalTblCnt			'検索結果データ
Dim agstrSQL
Dim agstrKigyoCd		'企業CD

Dim agstrKigyoTbl()
Dim i
Dim xTemp

	call Main

Sub Main()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/24 Ver 001 版数を001とする  by 志藤
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub

	agstrKigyoCd	= Session("wk_ComCD")		'企業CD

	if afDataKoushin=false then exit sub

	'帳票作成処理開始ﾒｯｾｰｼﾞ制御関数
	call csClrRPTSTATUS()
	'帳票作成処理開始ﾒｯｾｰｼﾞ表示
	call csSetRPTSTATUS()
	
	call afGetData

end sub
%>

<%
function afDataKoushin()
'************************************************************************
'*  関数名　　: function afDataKoushin() 
'*  版数　　　: 001
'*  機能概要　: データ更新
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/10/19 Ver 001 版数を001とする  by 志藤
'************************************************************************
dim aplngRecCnt			'更新件数
dim apstrKoushinTime	'更新時間
dim xTempTbl()

	afDataKoushin = false
	
	'データ登録
	if cfConnectDatabase = false then	'DB接続
		agintError = 99
		exit function
	end if
	
	on error resume next
	
	'トランザクション開始
	objConn.BeginTrans
	
	'更新時間取得
	apstrKoushinTime = cfSetDatetime()
	
	for i=0 to cint(Request("hidDataCnt_Zumi"))
		if Request("hidHakko" & i) = "1" then
			xTemp = clng(Request("hidHakkoKaisu" & i)) + 1		'発行回数
			'C_請求締Fの更新
			xStr = "UPDATE C_請求締F SET "
			xStr = xStr & "発行回数 = " & xTemp & ", "
			xStr = xStr & "ﾕｰｻﾞID = '" & Session("LogonID") & "', "
			xStr = xStr & "更新日付 = '" & apstrKoushinTime & "' "
			xStr = xStr & "WHERE 企業CD = " & agstrKigyoCd & " "
			xStr = xStr & "AND 請求番号 = " & Request("hidSeikyuBango_Zumi" & i)
			objConn.execute xStr,aplngRecCnt
			'エラーチェック
			if err <> 0 then
				objConn.RollbackTrans
				'ｴﾗｰﾛｸﾞ
				Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				call cfCloseDatabase	'DB接続解除
				call asKoushinHTML(1)
				exit function
			end if
		end if
	next
		
	objConn.CommitTrans
	
	'企業情報取得
	xStr = "SELECT 企業名称,所在地郵便番号,所在地1,所在地2,電話番号 "
	xStr = xStr & "FROM M_企業 WHERE 企業CD = " & agstrKigyoCd
	select case cfMkArraySearchData(xStr,xTemp,agstrKigyoTbl,false)	
	case SQL_SUCCESS
	case SQL_DATA_NONE
		call cfCloseDatabase	'DB接続解除
		call asKoushinHTML(1)
		exit function
	case SQL_NG
	'エラー
		call cfCloseDatabase	'DB接続解除
		call asKoushinHTML(1)
		exit function
	end select
				
	call cfCloseDatabase	'DB接続解除

	afDataKoushin = true
End function
%>

<%
sub afGetData
'************************************************************************
'*  関数名　　: sub afGetData()
'*  版数　　　: 001
'*  機能概要　: C_入金F、C_売掛F、M_店舗、M_得意先よりデータ抽出
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/10/25 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim xWhere
Dim xTempTbl()

	'Where条件
	xWhere = ""
	for i=0 to cint(Request("hidDataCnt_Zumi"))
		if Request("hidHakko" & i) = "1" then
			if xWhere = "" then
				xWhere = "WHERE ((C_請求締F.得意先CD = " & Request("hidTokuisaki_Zumi" & i) & " AND C_請求締F.締日 = '" & Request("hidShimebi_Zumi" & i) & "' "
				xWhere = xWhere & " AND C_請求締F.請求番号 = " & Request("hidSeikyuBango_Zumi" & i) & ") "
			else
				xWhere = xWhere & " OR (C_請求締F.得意先CD = " & Request("hidTokuisaki_Zumi" & i) & " AND C_請求締F.締日 = '" & Request("hidShimebi_Zumi" & i) & "' "
				xWhere = xWhere & " AND C_請求締F.請求番号 = " & Request("hidSeikyuBango_Zumi" & i) & ") "
			end if
		end if
	next
	xWhere = xWhere & ") AND C_請求締F.企業CD = " & Session("wk_ComCD") & " "
	
	agstrSQL = "SELECT M_得意先.得意先CD,M_得意先.得意先名称,M_得意先.部署名,M_得意先.氏名,"	
	agstrSQL = agstrSQL & "M_得意先.郵便番号,M_得意先.住所1,M_得意先.住所2,M_得意先.電話番号,M_得意先.締日 as 掛締日,C_請求締F.締日,"
	agstrSQL = agstrSQL & "C_請求締F.前回残高,C_請求締F.入金額 AS 締入金額,C_請求締F.売掛金額,C_入金F.入金日,"
	agstrSQL = agstrSQL & "C_入金F.入金伝票番号 AS 伝票番号,C_入金F.店舗CD,"
	agstrSQL = agstrSQL & "店舗名称 = CASE "
	agstrSQL = agstrSQL & "WHEN C_入金F.入金方法 = 0 THEN '振込' "
	agstrSQL = agstrSQL & "WHEN C_入金F.入金方法 = 1 THEN '現金' "
	agstrSQL = agstrSQL & "WHEN C_入金F.入金方法 = 2 THEN '小切手' "
	agstrSQL = agstrSQL & "WHEN C_入金F.入金方法 = 3 THEN '手形' "
	agstrSQL = agstrSQL & "WHEN C_入金F.入金方法 = 4 THEN '相殺' "
	agstrSQL = agstrSQL & "END,"
	agstrSQL = agstrSQL & "Sum(C_入金F.入金額) AS 入金額,9999999999 AS 食事代,1 AS 切替,1 AS 控,C_請求締F.請求番号 "
	agstrSQL = agstrSQL & "FROM ((M_得意先 INNER JOIN C_請求締F ON (M_得意先.企業CD = C_請求締F.企業CD) "	
	agstrSQL = agstrSQL & "AND (M_得意先.得意先CD = C_請求締F.得意先CD) AND M_得意先.締日<>0) "	
	agstrSQL = agstrSQL & "INNER JOIN C_入金F ON (C_請求締F.企業CD = C_入金F.企業CD) "
	agstrSQL = agstrSQL & "AND (C_請求締F.得意先CD = C_入金F.得意先CD) AND (C_請求締F.請求番号 = C_入金F.請求番号)) "
	agstrSQL = agstrSQL & "INNER JOIN M_店舗 ON (C_入金F.企業CD = M_店舗.企業CD) AND (C_入金F.店舗CD = M_店舗.店舗CD) "
	agstrSQL = agstrSQL & xWhere
	agstrSQL = agstrSQL & "GROUP BY M_得意先.得意先CD,M_得意先.得意先名称,M_得意先.部署名,M_得意先.氏名,"
	agstrSQL = agstrSQL & "M_得意先.郵便番号,M_得意先.住所1,M_得意先.住所2,M_得意先.電話番号,M_得意先.締日,C_請求締F.締日,"
	agstrSQL = agstrSQL & "C_請求締F.前回残高,C_請求締F.入金額,C_請求締F.売掛金額,C_請求締F.請求番号,"
	agstrSQL = agstrSQL & "C_入金F.店舗CD,C_入金F.入金伝票番号,C_入金F.入金日,C_入金F.入金方法 "
	agstrSQL = agstrSQL & "UNION ALL "
	agstrSQL = agstrSQL & "SELECT M_得意先.得意先CD,M_得意先.得意先名称,M_得意先.部署名,M_得意先.氏名,M_得意先.郵便番号,"
	agstrSQL = agstrSQL & "M_得意先.住所1,M_得意先.住所2,M_得意先.電話番号,M_得意先.締日 as 掛締日,C_請求締F.締日,C_請求締F.前回残高,"
	agstrSQL = agstrSQL & "C_請求締F.入金額,C_請求締F.売掛金額,C_売掛F.売上日,C_売掛F.伝票番号,C_売掛F.店舗CD,"
	agstrSQL = agstrSQL & "M_店舗.店舗名称,9999999999,C_売掛F.売掛金額,2,1 AS 控,C_請求締F.請求番号 "
	agstrSQL = agstrSQL & "FROM ((M_得意先 INNER JOIN C_請求締F ON (M_得意先.企業CD = C_請求締F.企業CD) "
	agstrSQL = agstrSQL & "AND (M_得意先.得意先CD = C_請求締F.得意先CD)) "
	agstrSQL = agstrSQL & "INNER JOIN C_売掛F ON (C_請求締F.企業CD = C_売掛F.企業CD) AND "
	agstrSQL = agstrSQL & "(C_請求締F.請求番号 = C_売掛F.請求番号) AND (C_請求締F.得意先CD = C_売掛F.得意先CD)) "
	agstrSQL = agstrSQL & "INNER JOIN M_店舗 ON (C_売掛F.企業CD = M_店舗.企業CD) AND (C_売掛F.店舗CD = M_店舗.店舗CD) "
	agstrSQL = agstrSQL & xWhere
	if Request("hidHikae") = "1" then
		agstrSQL = agstrSQL & " UNION ALL "
		agstrSQL = agstrSQL & "SELECT M_得意先.得意先CD,M_得意先.得意先名称,M_得意先.部署名,M_得意先.氏名,"	
		agstrSQL = agstrSQL & "M_得意先.郵便番号,M_得意先.住所1,M_得意先.住所2,M_得意先.電話番号,M_得意先.締日 as 掛締日,C_請求締F.締日,"
		agstrSQL = agstrSQL & "C_請求締F.前回残高,C_請求締F.入金額 AS 締入金額,C_請求締F.売掛金額,C_入金F.入金日,"
		agstrSQL = agstrSQL & "C_入金F.入金伝票番号 AS 伝票番号,C_入金F.店舗CD,"
		agstrSQL = agstrSQL & "店舗名称 = CASE "
		agstrSQL = agstrSQL & "WHEN C_入金F.入金方法 = 0 THEN '振込' "
		agstrSQL = agstrSQL & "WHEN C_入金F.入金方法 = 1 THEN '現金' "
		agstrSQL = agstrSQL & "WHEN C_入金F.入金方法 = 2 THEN '小切手' "
		agstrSQL = agstrSQL & "WHEN C_入金F.入金方法 = 3 THEN '手形' "
		agstrSQL = agstrSQL & "WHEN C_入金F.入金方法 = 4 THEN '相殺' "
		agstrSQL = agstrSQL & "END,"
		agstrSQL = agstrSQL & "Sum(C_入金F.入金額) AS 入金額,9999999999 AS 食事代,1 AS 切替,2 AS 控,C_請求締F.請求番号 "
		agstrSQL = agstrSQL & "FROM ((M_得意先 INNER JOIN C_請求締F ON (M_得意先.企業CD = C_請求締F.企業CD) "	
		agstrSQL = agstrSQL & "AND (M_得意先.得意先CD = C_請求締F.得意先CD) AND M_得意先.締日<>0) "	
		agstrSQL = agstrSQL & "INNER JOIN C_入金F ON (C_請求締F.企業CD = C_入金F.企業CD) "
		agstrSQL = agstrSQL & "AND (C_請求締F.得意先CD = C_入金F.得意先CD) AND (C_請求締F.請求番号 = C_入金F.請求番号)) "
		agstrSQL = agstrSQL & "INNER JOIN M_店舗 ON (C_入金F.企業CD = M_店舗.企業CD) AND (C_入金F.店舗CD = M_店舗.店舗CD) "
		agstrSQL = agstrSQL & xWhere
		agstrSQL = agstrSQL & "GROUP BY M_得意先.得意先CD,M_得意先.得意先名称,M_得意先.部署名,M_得意先.氏名,"
		agstrSQL = agstrSQL & "M_得意先.郵便番号,M_得意先.住所1,M_得意先.住所2,M_得意先.電話番号,M_得意先.締日,C_請求締F.締日,"
		agstrSQL = agstrSQL & "C_請求締F.前回残高,C_請求締F.入金額,C_請求締F.売掛金額,C_請求締F.請求番号,"
		agstrSQL = agstrSQL & "C_入金F.店舗CD,C_入金F.入金伝票番号,C_入金F.入金日,C_入金F.入金方法 "
		agstrSQL = agstrSQL & "UNION ALL "
		agstrSQL = agstrSQL & "SELECT M_得意先.得意先CD,M_得意先.得意先名称,M_得意先.部署名,M_得意先.氏名,M_得意先.郵便番号,"
		agstrSQL = agstrSQL & "M_得意先.住所1,M_得意先.住所2,M_得意先.電話番号,M_得意先.締日 as 掛締日,C_請求締F.締日,C_請求締F.前回残高,"
		agstrSQL = agstrSQL & "C_請求締F.入金額,C_請求締F.売掛金額,C_売掛F.売上日,C_売掛F.伝票番号,C_売掛F.店舗CD,"
		agstrSQL = agstrSQL & "M_店舗.店舗名称,9999999999,C_売掛F.売掛金額,2,2 AS 控,C_請求締F.請求番号 "
		agstrSQL = agstrSQL & "FROM ((M_得意先 INNER JOIN C_請求締F ON (M_得意先.企業CD = C_請求締F.企業CD) "
		agstrSQL = agstrSQL & "AND (M_得意先.得意先CD = C_請求締F.得意先CD)) "
		agstrSQL = agstrSQL & "INNER JOIN C_売掛F ON (C_請求締F.企業CD = C_売掛F.企業CD) AND "
		agstrSQL = agstrSQL & "(C_請求締F.請求番号 = C_売掛F.請求番号) AND (C_請求締F.得意先CD = C_売掛F.得意先CD)) "
		agstrSQL = agstrSQL & "INNER JOIN M_店舗 ON (C_売掛F.企業CD = M_店舗.企業CD) AND (C_売掛F.店舗CD = M_店舗.店舗CD) "
		agstrSQL = agstrSQL & xWhere
	end if
	agstrSQL = agstrSQL & "order by 22,10,1,21,20,14,16,15"
'	agstrSQL = agstrSQL & "ORDER BY 21,9,1,20,19,14"

	select case cfMkArraySearchData(agstrSQL,xTemp,xTempTbl,True)
	case SQL_NG
	'エラー
		call asMsgHTML("データベースエラー(管理者に問い合わせてください)","")
	case SQL_DATA_NONE
	'検索データ無し
		call asMsgHTML("検索データはありませんでした","")
	case SQL_SUCCESS
	'検索データあり
		call afOpenRpt
	end select

end sub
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
'*  更新履歴　: 2001/10/24 Ver 001 版数を001とする  by 志藤
'************************************************************************
	dim agstrHeader

	'①データベース接続
	call cfConnectDatabase
	
	'②レポート表示
	'ｱｸﾃｨﾌﾞﾚﾎﾟｰﾄ作成
	'★★★★ここから★★★★★

	Set rptServer = CreateObject(AR_GCF020 & ".ReportServer")
			
	rptServer.rptConnectString = DB_CONNECTSTRING_ARPT

	rptServer.Report = cint(RPT_GCF020)

	rptServer.EnhancedLogging=False
	rptServer.RptPath = RPT_OUTPUT_PATH
		
	rptServer.SQL = agstrSQL

	'ﾊﾟﾗﾒｰﾀ指定(ﾍﾟｰｼﾞ・日付・時間・企業CD・企業名・年月)
	rptServer.PagePtn = Request("hidPage")
	rptServer.DatePtn = Request("hidDate")
	rptServer.timePtn = Request("hidTime")

	rptServer.gcf020_KigyoNm = agstrKigyoTbl(0,0)				'企業名称
	rptServer.gcf020_KigyoYubin = agstrKigyoTbl(1,0)			'企業郵便番号
	rptServer.gcf020_KigyoAddress1 = agstrKigyoTbl(2,0)			'企業住所1
	rptServer.gcf020_KigyoAddress2 = agstrKigyoTbl(3,0)			'企業住所2
	rptServer.gcf020_KigyoTel =	agstrKigyoTbl(4,0)				'企業電話番号
	
	'レポートを作成します。
	bRunSuccess = rptServer.RunReport()

	fName = rptServer.FileName
				
	If  bRunSuccess  Then ' 成功
			
		'ActiveX Controlのコードを作成します。
		Call SendActiveXHTML(false,"")'"parent.fraCommand.afPreview();") 2001/12/18 By J.Y
			
	Else '<!-- rptServer.RunReport() 失敗 -->
			
		Call SendRunReportError()
	End If
			
	Set rptServer = Nothing

	Call CloseAndCleanup()

	'★★★★ここまで★★★★★

    '③データベース接続解除
	call cfCloseDatabase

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
'*  更新履歴　: 2001/10/03 Ver 001 版数を001とする  by 志藤
'************************************************************************

	'HTML作成
	%>
	<BODY OnLoad="CommandRedrawNone();setTimeout('csClrRPTSTATUS()',3000);">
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

<%
Sub asKoushinHTML(apintErr)
'************************************************************************
'*  関数名　　: Sub asKoushinHTML() 
'*  版数　　　: 001
'*  機能概要　: 更新不可HTML文作成
'*  引数　　　: apintErr HTML選択コード
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/04 Ver 001 版数を001とする  by 志藤
'************************************************************************

select case apintErr 
case 1
'更新失敗
%>
	<body OnLoad="CommandRedrawNone();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
	<center>
	<font color="red" ><strong>請求締データの更新に失敗しました<br></strong></font>
	</center>
	</td></tr></table>
	</body>
	</html>
<%
end select
End Sub
%>
