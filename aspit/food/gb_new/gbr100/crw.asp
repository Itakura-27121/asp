<%@ Language=VBScript %>
<% option explicit%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<% 'ins-sta Rev 5.4.4 by nishimura %>
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->	
<% 'ins-end Rev 5.4.4 %>
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ?t?@?C?????@  : crw.asp
'*  ?A???@?@?@?@?@: 001
'*  ?@?\?T?v?@?@?@: ?R?}???h?a?E?d?\?|
'*  ?o?l?@?@?@?@?@:
'*  ?X?V???d?@?@?@: 2001/10/02 Ver 001 ?A???d001?A?・?e  by ?E?μ?T?c
'*  ?@?@?@?@?@?@?@: 2004/02/04 Ver 002 ?l???i?I?]?A?o?a?a?I?d?@?\?I??    by toho?a?X
'*  ?@?@?@?@?@?@?@: 2004/02/05 Ver 003 ?{?^???n?d?N???b?N?h?~  by toho?a?X
'*  ?@?@?@?@?@?@?@: 2004/02/05 Rev 5.4.4 ???[?N?Erpx?d?g?p?B?[???????C?A by nishimura
'*                : 2008/01/11 Ver 8.1.11 新環境バグ対応＊asDisplayMsg追加 by 飯塚
'*                : 2009/06/12 Ver 9.6.12 FCｼﾞｰ時、企業「選択なし」追加 + コメント削除 by 大庭
'*                : 2010/2/24 Ver 10.2.24 帳票SVF対応、FCR・SVR対応 By 大庭
'*  　　　　　　　: Rev 12.10.27 時間は小数第3位で四捨五入するように修正 by 神田
'************************************************************************
%>

<%
Response.Buffer = TRUE 

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
Dim agstrDateN_F				'?I?U?u?OFROM
Dim agstrDateN_T				'?I?U?u?OTO
Dim agstrDateG_F				'?I?U?u?O???xFROM
Dim agstrDateG_T				'?I?U?u?O???xTO
Dim agstrKessanD				'???Z?u
Dim agstrKessanM				'???Z??
dim agintNendoFlg
dim agstrNendo
dim agintGetudoFlg
dim agstrGetudo
'ins-sta Rev 5.4.4 by nishimura 
Dim agProgcnt
Dim agProgval
'???[?N?O?W?p
Dim xWork_KaisyaCdL
Dim xWork_KaisyaNmL
Dim xWork_KaisyaNmR
Dim xWork_Date
Dim xWork_TenpCd
Dim xWork_TenpNm
Dim xWork_BreakeTenpCd
'ins-end Rev 5.4.4
Dim xWork_KaisyaCd
%>


<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = WORK_StyleSheet %>">

<script language="javascript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//プレビュー実行後のコマンド画面の変更処理(検索データ有り) → プレビューボタン使用可能
function CommandRedrawOK()
{
	//ins-sta Rev 5.4.4 by nishimura ２重クリック防止
	//parent.fraCommand.location.href="command.asp";
	parent.fraCommand.imgKensaku.disabled=false;
	parent.fraCommand.imgKensaku.src="../images/preview.gif";
	//ins-end Rev 5.4.4
}
-->
</script>
<%


Dim agvalTblData()		'検索結果データ
Dim agvalTblCnt			'検索結果データ

Dim agstrSessionID		'ｾｯｼｮﾝID
Dim agstrUserID			'ﾕｰｻﾞｰID
Dim agintKigyoCd		'企業CD
Dim agintTenpoKbn		'店舗区分(0：店舗 1:本部)

Dim agstrNengetu		'年月
Dim agstrDateF			'日付FROM
Dim agstrDateT			'日付TO
Dim agstrSysDate		'ｼｽﾃﾑ日付

Dim agstrSelTenpo		'選択店舗CD
Dim agintSelTenpoCnt	'選択店舗件数
Dim agintI				'ﾙｰﾌﾟｶｳﾝﾀ
Dim agstrSQL			'SQL文
Dim agstrShimebi()		'締め日
Dim aglngHasu			'端数処理
Dim agSelSearch			'検索条件(0:従業員別 1:部署別)

Dim agintBreakKbn		'店舗ブレーク切替フラグ → 追加
Dim agintJyugyoKbn		'従業員区分(0:全て 1:社員 2:PA) → 追加

	call Main

Sub Main()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/02 Ver 001 版数を001とする  by にしむら
'*  　　　　　: 2004/02/04 Ver 002 人件費の従業員区分選択機能対応    by toho大森
'*            : 2009/06/12 Ver 9.6.12 FCｼﾞｰ時、企業「選択なし」追加  by 大庭
'*                : 2010/2/24 Ver 10.2.24 帳票SVF対応、FCR・SVR対応 By 大庭
'************************************************************************
Dim xIdx

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'データベース接続
    Call cfConnectDatabase
	
	agstrSysDate = cfSetDatetime()
	
	If PG_KANSHI = "ON" Then
		' 操作監視履歴に開始を記録
		Call cfSrchWriteLog(False, agstrSysDate)
	End If

	agstrSessionID	= Request("hidSessionId")	'ｾｯｼｮﾝID
	agstrUserID		= Request("hidUserId")		'ﾕｰｻﾞｰID
	
	agintKigyoCd = Request("selKigyoList")
	
	agintTenpoKbn	= Request("hidTenpoKbn")	'店舗区分
	agSelSearch		= Request("SelSearch")		'検索条件

	agintBreakKbn	= Request("hidBreakKbn")	'店舗ブレーク切替フラグ → 追加
	agintJyugyoKbn	= Request("hidJyugyoKbn")	'従業員区分(0:全て 1:社員 2:PA) → 追加

	if (agintTenpoKbn = 1) then
	'本部
		agstrSelTenpo	= Request("selTenpo")	'選択店舗CD 
	else
	'店舗
		agstrSelTenpo	= Request("hidTenpoCd")	'店舗CD
	end if
	
	agstrDateF = request("FromYear") & "/" &  right("00" & request("FromMonth"),2) & "/" & right("00" & request("FromDay"),2)
	agstrDateT = request("ToYear") & "/" & right("00" & request("ToMonth"),2) & "/" & right("00" & request("ToDay"),2)
	
	'call afOpenRpt2

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_H()
	apcntStatus = 20
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	'ワーク作成
	if afInsWork <> SQL_SUCCESS then
		exit sub
	end if	
	
	'レポート表示
	call afReportHTML
	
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
'*  更新履歴　: 2010/2/24 Ver 10.2.24 帳票SVF対応、FCR・SVR対応 By 大庭
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xobjSvf		'帳票エンジン
	Dim xIdx

On Error Resume Next
	
	afReportHTML = False

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	'帳票データ抽出用SQL
	xSql = "SELECT *"
	if agintBreakKbn <> "0" then
		xSql = xSql & ",right('0000000'+convert(varchar,SVB_勤怠集計表_部署.企業CD),8)+"
		xSql = xSql & " right('000'+convert(varchar,SVB_勤怠集計表_部署.店舗CD),4) as 改ページキー"
	else
		xSql = xSql & ",right('0000000'+convert(varchar,SVB_勤怠集計表_部署.企業CD),8) as 改ページキー"		
	end if 
	xSql = xSql & " FROM SVB_勤怠集計表_部署 "
	xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & " AND 作成日時 = '" & agstrSysDate & "'"
	xSql = xSql & " ORDER BY case when 企業CD=" & session("Wk_ComCd") & " then 0 else 企業CD end,店舗CD,年月日"	
	
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, false)
		Case SQL_NG
			'SQLエラー
			call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
			Exit Function
		Case SQL_DATA_NONE
			'データ無し
			call asMsgHTML("検索データはありませんでした","")
			Exit Function
	End Select
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆	
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "gbr100.xml"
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
	if PG_KANSHI="ON" then
		call cfSrchWriteEndLog(false,agstrSysDate)
	end if
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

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
''sub afOpenRpt2()
'''************************************************************************
'''*  関数名　　: sub afOpenRpt2() 
'''*  版数　　　: 001
'''*  機能概要　: レポート表示
'''*  引数　　　: 無し
'''*  戻り値　　: 無し
'''*  備考　　　:
'''*  更新履歴　: 2001/10/03 Ver 001 版数を001とする  by にしむら
'''*  　　　　　: 2004/02/04 Ver 002 人件費の従業員区分選択機能対応    by toho大森
'''*            : 2005/04/04 Rev 5.4.4 by nishimura ワーク・rpx使用
'''************************************************************************
''
''	Dim xStr
''	
'''☆☆☆　Satus表示　☆☆☆☆
''	call csSetPGSTATUS_H()
''	apcntStatus = 20
''	call csSetPGSTATUS_Bar(1)
'''☆☆☆　Satus表示　☆☆☆☆
''	
''	'ワーク作成
''	if afInsWork <> SQL_SUCCESS then
''		exit sub
''	end if
''	
''	'ワーク抽出ＳＱＬ
''	xStr = "SELECT *"
''	if ccur(agintKigyoCd) = ccur(Session("wk_ComCD")) then
''		xStr = xStr & ",'' as FC企業"
''	else		
''		xStr = xStr & ",'企業名(E) ： " & Session("wk_ComCd") & " " & Session("wk_ComName") & "' as FC企業"
''	end if
''	xStr = xStr & " FROM SVB_勤怠集計表_部署 "
''	xStr = xStr & " WHERE SESSIONID = '" & agstrSessionID & "'"
''	xStr = xStr & " AND 作成日時 = '" & agstrSysDate & "'"
''	xStr = xStr & " ORDER BY 企業CD,店舗CD,年月日"
''
'''☆☆☆　Satus表示　☆☆☆☆
''	call csSetPGSTATUS_Bar(5)
'''☆☆☆　Satus表示　☆☆☆☆
''	
''	'ｱｸﾃｨﾌﾞﾚﾎﾟｰﾄ作成
''	'★★★★ここから★★★★★
''	Set rptServer = server.CreateObject(AR2_COMMON & ".RptServer")
''
''	'デバッグ用のログを出力します。
''	rptServer.Debugging = false
''	rptServer.RPXName = ("gbr100.rpx")
''	rptServer.SQL=xstr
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
'''☆☆☆　Satus表示　☆☆☆☆
''	call csSetPGSTATUS_F()
''	call csClsPGSTATUS()
'''☆☆☆　Satus表示　☆☆☆☆
''
%>
<script language="javascript">
<!--//２重クリック防止
//	CommandRedrawOK();
//-->
</script>
<%
''				
''	If  fname<>""  Then ' 成功
''		'操作監視履歴(検索終了)
''		if PG_KANSHI="ON" then
''			call cfSrchWriteEndLog(false,agstrSysDate)
''		end if
''		call cfCloseDatabase
''			
''		'ActiveX Controlのコードを作成します。
''		Call SendActiveXHTML2(false,"parent.fraCommand.afPreview();")
''			
''	Else '<!-- rptServer.RunReport() 失敗 -->
''			
''		Call SendRunReportError()
''	End If
''			
''	Set rptServer = Nothing
''
''	Call CloseAndCleanup()
''
''    'データベース接続解除
''	call cfCloseDatabase
''
''	'★★★★ここまで★★★★★		
''	
''end sub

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
'*  更新履歴　: 2001/10/03 Ver 001 版数を001とする  by にしむら
'*  　　　　　: 2004/02/05 Ver 002 ボタン二重クリック防止  by toho大森
'************************************************************************
'HTML作成
'ins-sta Rev 5.4.4 by nishimura	
'☆☆☆　Satus表示　☆☆☆☆
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆	
'ins-end Rev 5.4.4
	%>
	<!--<body onload="setTimeout('csClrRPTSTATUS()',3000)">-->

	<body OnLoad="CommandRedrawOK();">
	<center>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<center>
				<font color="red">
				<strong><%=apstrMsg1%><br><%=apstrMsg2%>
				</strong>
				</font>
			</center>
			</td>
		</tr>
	</table>
	</center>
	</body>
	</html>
	<%
end sub
%>

<%
function afInsWork()
'************************************************************************
'*  関数名　　: afInsWork
'*  版数　　　: 001
'*  機能概要　: データ抽出
'*  引数　　　: 無し
'*  戻り値　　: SQL_DATA_NONE･･･ﾃﾞｰﾀ無し,SQL_NG･･･ﾃﾞｰﾀﾍﾞｰｽｴﾗｰ,SQL_SUCCESS…成功
'*  備考　　　:
'*  更新履歴　: 2005/04/04 Ver 001 版数を001とする  by nishimura
'*            : 2009/06/12 Ver 9.6.12 FCｼﾞｰ時、企業「選択なし」追加  by 大庭
'*            : 2010/2/24 Ver 10.2.24 帳票SVF対応、FCR・SVR対応 (ﾚｽﾎﾟﾝｽ対応)　By 大庭
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xIdx 
	Dim xTempo
	Dim xSqlYMD
	
	Dim xstrJoinSql
	Dim xstrItemKigyoCD_L
	Dim xstrItemKigyoNM_L
	Dim xstrItemKigyoNM_R
	Dim xstrItemTenpoNM	
	
	afInsWork = SQL_NG
	
	ON ERROR RESUME NEXT
	
	
	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(Trim(Session("wk_ComCD")), Trim(Session("wk_BrcCD")), trim(Session("wk_ComType")), "M_店舗", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoNM_R _
						, xstrItemTenpoNM, False) Then
		'エラー	
		call csOutputLogTxt(err.number, "afInsWork(meisai.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error","gbr100")
		call asErrorHTML(99)
		exit Function		
	End If
		
	
	'--------------------------------------------------------------------
	'①B_日別実働時間F,A_日別売上Fから対象データを抽出し、ワークにInsert
	'--------------------------------------------------------------------
	xSql = "INSERT INTO SVB_勤怠集計表_部署 "
	xSql = xSql & "([SESSIONID], [作成日時]"
	xSql = xSql & ", [企業CD]"', [企業名称]"
	xSql = xSql & ", [企業CDL], [企業名称L], [企業名称R]"
	xSql = xSql & ", [店舗CD], [店舗名称]"
	'xSql = xSql & ", [改頁店舗CD]"
	xSql = xSql & ", [期間]"
	xSql = xSql & ", [年月日]"
	'xSql = xSql & ", [曜日区分], [曜日]"
	xSql = xSql & ", [表示年月日]"
	xSql = xSql & ", [曜日]"
	xSql = xSql & ", [人数]"
	xSql = xSql & ", [実労働時間]"
	xSql = xSql & ", [人件費]"
	xSql = xSql & ", [売上]"
	xSql = xSql & ", [構成比]"
	xSql = xSql & ", [人時売上高]"
	xSql = xSql & ", [客数]"
	xSql = xSql & ", [人時接客数]"
	xSql = xSql & ", [ﾎｰﾙ時間]"
	xSql = xSql & ", [ﾎｰﾙ人件費]"
	xSql = xSql & ", [ｷｯﾁﾝ時間]"
	xSql = xSql & ", [ｷｯﾁﾝ人件費]"
	xSql = xSql & ", [社員区分]"
	xSql = xSql & ") "
	
	xSql = xSql & "SELECT "
	xSql = xSql &  "'" & agstrSessionID & "','" & agstrSysDate & "',"
	'xSql = xSql &  "日別実働F.企業CD,M_企業.企業名称,"
	xSql = xSql &  "日別実働F.企業CD,"'M_企業.企業略称,"	
	'xSql = xSql &  "日別実働F.店舗CD,M_店舗.店舗名称,"
	xSql = xSql & "" & xstrItemKigyoCD_L & " AS 企業CDL,"
	xSql = xSql & "" & xstrItemKigyoNM_L & " AS 企業名称L,"
	if right(session("ProcId"),1)="2" then 
		xSql = xSql & "case when 日別実働F.企業CD=" & session("Wk_ComCd") & " then '' else " & xstrItemKigyoNM_R & " end AS 企業名称R,"
	else
		xSql = xSql & xstrItemKigyoNM_R & " AS 企業名称R,"
	end if
	xSql = xSql & "M_店舗.店舗CD," & xstrItemTenpoNM   & " AS 店舗名称,"
'	'改頁する場合
'	if agintBreakKbn <> "0" then
'		xSql = xSql &  "right('0000000' + convert(varchar,日別実働F.企業CD),8) "
'		xSql = xSql &  "  + right('000' + convert(varchar,日別実働F.店舗CD),4) as 改頁店舗CD,"
'	'改頁しない場合
'	else
'		xSql = xSql &  "日別実働F.企業CD as 改頁店舗CD,"
'	end if
	xSql = xSql &  "'" & mid(agstrDateF,1,4) & "年" & mid(agstrDateF,6,2) & "月" & mid(agstrDateF,9,2) & "日(" & weekdayname(weekday(agstrDateF),true) & ")～"
	xSql = xSql &  mid(agstrDateT,1,4) & "年" & mid(agstrDateT,6,2) & "月" & mid(agstrDateT,9,2) & "日(" & weekdayname(weekday(agstrDateT),true) & ")',"	
	xSql = xSql &  "日別実働F.年月日,"
	xSql = xSql &  "right(日別実働F.年月日,2),"
'	xSql = xSql &  "DATEPART(WEEKDAY,日別実働F.年月日) AS 曜日区分,"
	xSql = xSql &  "LEFT(DATENAME(WEEKDAY,日別実働F.年月日),1) AS 曜日,"
	xSql = xSql &  "日別実働F.人数,"
	'少数第3位を切捨
'	xSql = xSql &  "FLOOR(日別実働F.実労働時間 * 100) / 100 AS 実労働時間,"
	xSql = xSql &  "日別実働F.実労働時間 AS 実労働時間,"
	'少数第1位を四捨五入
	xSql = xSql &  "ROUND(日別実働F.人件費 ,0) AS 人件費,"
	xSql = xSql &  "A_日別売上F.純売上 AS 売上,"
	'構成比(人件費/売上*100)
	xSql = xSql &  "CASE WHEN A_日別売上F.純売上 = 0 THEN NULL ELSE "
	xSql = xSql &  "ROUND(日別実働F.人件費 / A_日別売上F.純売上 * 100 * 10,0) / 10 END AS 構成比,"
	'人時売上高(売上/実労働時間)
	xSql = xSql &  "CASE WHEN 日別実働F.実労働時間 = 0 THEN NULL ELSE "
	xSql = xSql &  "ROUND((A_日別売上F.純売上 / 日別実働F.実労働時間 * 1000),0) / 1000 END AS 人時売上高,"
	xSql = xSql &  "A_日別売上F.客数 AS 客数,"	
	'人時接客数(客数/実労働時間)
	xSql = xSql &  "CASE WHEN 日別実働F.実労働時間 = 0 THEN NULL ELSE "
	xSql = xSql &  "ROUND((A_日別売上F.客数 / 日別実働F.実労働時間 * 1000),0) / 1000 END AS 人時接客数,"
'	xSql = xSql &  "FLOOR(日別実働F.ﾎｰﾙ時間 * 100) / 100 AS ﾎｰﾙ時間,"
	xSql = xSql &  "日別実働F.ﾎｰﾙ時間 AS ﾎｰﾙ時間,"	
	xSql = xSql &  "ROUND(日別実働F.ﾎｰﾙ人件費,0) AS ﾎｰﾙ人件費,"	
'	xSql = xSql &  "FLOOR(日別実働F.ｷｯﾁﾝ時間 * 100) / 100 AS ｷｯﾁﾝ時間,"	
	xSql = xSql &  "日別実働F.ｷｯﾁﾝ時間 AS ｷｯﾁﾝ時間,"	
	xSql = xSql &  "ROUND(日別実働F.ｷｯﾁﾝ人件費,0) AS ｷｯﾁﾝ人件費,"	
	xSql = xSql &  agintJyugyoKbn & " "
	
	xSql = xSql &  "FROM "	
	xSql = xSql &  "M_企業"	
	xSql = xSql &  " RIGHT JOIN "
	xSql = xSql &  "M_店舗"	
	xSql = xSql &  " ON M_企業.企業CD = M_店舗.企業CD"
	xSql = xSql &  " RIGHT JOIN"
	
	'(B_日別実働時間F)
	xSql = xSql &  " (SELECT B_日別実働時間F.企業CD AS 企業CD,"	
	xSql = xSql &  " B_日別実働時間F.店舗CD AS 店舗CD,"	
	xSql = xSql &  " B_日別実働時間F.年月日 AS 年月日,"	
	xSql = xSql &  " SUM(B_日別実働時間F.人数) AS 人数,"
	xSql = xSql &  " SUM(B_日別実働時間F.実労働時間) AS 実労働時間,"
	xSql = xSql &  " SUM(B_日別実働時間F.人件費) AS 人件費,"
	'全員の場合
	if agintJyugyoKbn = "0" then
		xSql = xSql &  " SUM(CASE M_部署.部署上位CD "
		xSql = xSql &  " WHEN 0 THEN B_日別実働時間F.実労働時間 ELSE 0 END ) AS ﾎｰﾙ時間,"	
		xSql = xSql &  " SUM(CASE M_部署.部署上位CD "	
		xSql = xSql &  " WHEN 0 THEN B_日別実働時間F.人件費 ELSE 0 END ) AS ﾎｰﾙ人件費,"	
		xSql = xSql &  " SUM(CASE M_部署.部署上位CD "	
		xSql = xSql &  " WHEN 1 THEN B_日別実働時間F.実労働時間 ELSE 0 END ) AS ｷｯﾁﾝ時間,"	
		xSql = xSql &  " SUM(CASE M_部署.部署上位CD "	
		xSql = xSql &  " WHEN 1 THEN B_日別実働時間F.人件費 ELSE 0 END ) AS ｷｯﾁﾝ人件費 "		
	'社員の場合
	elseif agintJyugyoKbn = "1" then
		xSql = xSql &  " SUM(CASE M_部署.部署上位CD "	
		xSql = xSql &  " WHEN 0 THEN B_日別実働時間F.社員実労H ELSE 0 END ) AS ﾎｰﾙ時間,"	
		xSql = xSql &  " SUM(CASE M_部署.部署上位CD "	
		xSql = xSql &  " WHEN 0 THEN B_日別実働時間F.社員人件費 ELSE 0 END ) AS ﾎｰﾙ人件費,"	
		xSql = xSql &  " SUM(CASE M_部署.部署上位CD "	
		xSql = xSql &  " WHEN 1 THEN B_日別実働時間F.社員実労H ELSE 0 END ) AS ｷｯﾁﾝ時間,"	
		xSql = xSql &  " SUM(CASE M_部署.部署上位CD "	
		xSql = xSql &  " WHEN 1 THEN B_日別実働時間F.社員人件費 ELSE 0 END ) AS ｷｯﾁﾝ人件費 "	
	'PA/Aの場合
	elseif agintJyugyoKbn = "2" then
		xSql = xSql &  " SUM(CASE M_部署.部署上位CD "	
		xSql = xSql &  " WHEN 0 THEN B_日別実働時間F.PA実労H ELSE 0 END ) AS ﾎｰﾙ時間,"	
		xSql = xSql &  " SUM(CASE M_部署.部署上位CD "	
		xSql = xSql &  " WHEN 0 THEN B_日別実働時間F.PA人件費 ELSE 0 END ) AS ﾎｰﾙ人件費,"	
		xSql = xSql &  " SUM(CASE M_部署.部署上位CD "	
		xSql = xSql &  " WHEN 1 THEN B_日別実働時間F.PA実労H ELSE 0 END ) AS ｷｯﾁﾝ時間,"	
		xSql = xSql &  " SUM(CASE M_部署.部署上位CD "	
		xSql = xSql &  " WHEN 1 THEN B_日別実働時間F.PA人件費 ELSE 0 END ) AS ｷｯﾁﾝ人件費 "	
	end if
	xSql = xSql & " FROM B_日別実働時間F"	
	xSql = xSql & " INNER JOIN"	
	xSql = xSql & " M_部署 ON"	
	xSql = xSql & " (B_日別実働時間F.企業CD = M_部署.企業CD)"	
	xSql = xSql & " AND (B_日別実働時間F.部署CD = M_部署.部署CD)"	
	xSql = xSql & " GROUP BY B_日別実働時間F.企業CD,"	
	xSql = xSql & " B_日別実働時間F.店舗CD,"
	xSql = xSql & " B_日別実働時間F.年月日"
	xSql = xSql & " ) AS 日別実働F"	
	xSql = xSql & " ON  M_店舗.企業CD = 日別実働F.企業CD"	
	xSql = xSql & " AND M_店舗.店舗CD = 日別実働F.店舗CD"
	
	'(A_日別売上F)
	xSql = xSql & " LEFT JOIN A_日別売上F ON"
	xSql = xSql & " (A_日別売上F.企業CD = 日別実働F.企業CD)"
	xSql = xSql & " AND (A_日別売上F.店舗CD = 日別実働F.店舗CD)"
	xSql = xSql & " AND (A_日別売上F.売上日 = 日別実働F.年月日) "

	xSql = xSql & xstrJoinSql

		
	select case right(session("ProcId"),1)
	case "0"
	'★通常ﾛｸﾞｲﾝ時
		xSql = xSql & " WHERE 日別実働F.企業CD = " & agintKigyoCd
	case "1"
	'★FCオーナでログイン時
		xSql = xSql & " WHERE M_店舗.FCｵｰﾅｰ企業CD = " & Session("wk_ComCD")
	case "2"
	'★FCザーでログイン時
		xSql = xSql & " WHERE (M_店舗.企業CD=" & Session("wk_ComCD") & " or M_店舗.FCｻﾞｰ企業CD = " & Session("wk_ComCD") & ")"
	case "3"
		xSql = xSql & " INNER JOIN M_SVR担当店舗 "
		xSql = xSql & "   ON  M_店舗.企業CD = M_SVR担当店舗.企業CD"	
		xSql = xSql & "   AND M_店舗.店舗CD = M_SVR担当店舗.店舗CD"
		xSql = xSql & " WHERE M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD=" & Session("wk_ComCD")
		xSql = xSql & "   AND M_SVR担当店舗.ﾛｸﾞｲﾝﾕｰｻﾞID='" & Session("LogonID") & "'"
	end select
	
	'企業指定有り
	if cstr(agintKigyoCd)<>0 then
		select case right(session("ProcId"),1)
		case "1","2"
			xSql = xSql & " AND 日別実働F.企業CD = " & agintKigyoCd
		end select
	end if
	
	'店舗指定有り
	if instr(agstrSelTenpo,"NOSELECT")=0 then
		select case right(session("ProcId"),1)
		case "0"
			'★通常ﾛｸﾞｲﾝ時
			xSql = xSql & " AND 日別実働F.店舗CD IN (" & agstrSelTenpo & ")"
		case else
			'★通常ﾛｸﾞｲﾝ時以外
			xTempo = split(agstrSelTenpo,",")
			xSql = xSql & " AND right('0000000'+convert(varchar,日別実働F.企業CD),8) + right('000'+convert(varchar,日別実働F.店舗CD),4)"
			xSql = xSql & "  in ("
			for xIdx = 0 to ubound(xTempo)
				if xIdx <>  ubound(xTempo) then
					xSql = xSql & "'" & trim(xTempo(xIdx)) & "',"
				else
					xSql = xSql & "'" & trim(xTempo(xIdx)) & "')"
				end if
			next		
		end select
	end if
	xSql = xSql & " AND 日別実働F.年月日 >= '" & agstrDateF & "'"
	xSql = xSql & " AND 日別実働F.年月日 <= '" & agstrDateT & "'"	
	xSql = xSql & " AND ((日別実働F.人数 <> 0)"
	xSql = xSql & " OR (日別実働F.ﾎｰﾙ時間 <> 0)"
	xSql = xSql & " OR (日別実働F.ﾎｰﾙ人件費 <> 0)"
	xSql = xSql & " OR (日別実働F.ｷｯﾁﾝ時間 <> 0)"
	xSql = xSql & " OR (日別実働F.ｷｯﾁﾝ人件費 <> 0))"
			
	objConn.execute xSql,xCnt
	
	if err<>0 then
		call asMsgHTML("データベースエラー(管理者に問い合わせてください)","")
		call csOutputLogTxt(err.number, "afInsWork(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		exit Function
	end if
	
	'対象データ無し
	if xCnt = 0 then
		call asMsgHTML("検索データはありませんでした","")
		afInsWork = SQL_DATA_NONE
		
		If PG_KANSHI = "ON" Then
			' 操作監視履歴に終了を記録
			Call cfSrchWriteEndLog(False, agstrSysDate)
		End If
		exit Function
	end if
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(4)
	agProgcnt = 0
	agProgval = 0
'☆☆☆　Satus表示　☆☆☆☆
	
	'--------------------------------------------------------------------
	'②対象日付の空行作成
	'--------------------------------------------------------------------
	'ワーク抽出
	xStr = "SELECT * ,isnull(convert(varchar,企業CDL),'null') 企業CDL2 FROM SVB_勤怠集計表_部署 "
	xStr = xStr & " WHERE SESSIONID = '" & agstrSessionID & "'"
	xStr = xStr & " AND 作成日時 = '" & agstrSysDate & "'"
	xStr = xStr & " ORDER BY 店舗CD,年月日"
	
    objRs.Open xStr, objConn
    
    '変数に格納
    xWork_KaisyaCd = objRs("企業CD")
    xWork_KaisyaCdL = objRs("企業CDL2")
    xWork_KaisyaNmL = objRs("企業名称L")
    xWork_KaisyaNmR = objRs("企業名称R")
    xWork_TenpCd = objRs("店舗CD")
    xWork_TenpNm = objRs("店舗名称")
    'xWork_BreakeTenpCd = objRs("改頁店舗CD")
    xWork_Date = agstrDateF
 
    do until objRs.EOF
        
        '店舗ブレイク
        if cstr(xWork_KaisyaCd) <> cstr(objRs("企業CD")) or cstr(xWork_TenpCd) <> cstr(objRs("店舗CD")) then
        
			do until format(xWork_Date,"yyyymmdd") > format(agstrDateT,"yyyymmdd")
				
'				'空行作成
'				if afInsWork_Karagyo = false then
'					exit function
'				end if

				if xSqlYMD = "" then 
					xSqlYMD = "select '" & format(xWork_Date,"yyyy/mm/dd") & "' 年月日"
				else					
					xSqlYMD = xSqlYMD & " union select '" & format(xWork_Date,"yyyy/mm/dd") & "'"
				end if 	

				'1日加算
				xWork_Date = DateAdd("d",1,xWork_Date)
								
			loop
			
			'空行一括作成
			if afInsWork_Karagyo_ALL(xSqlYMD) = false then
				exit function
			end if				
			
			'変数に格納
			xWork_KaisyaCd = objRs("企業CD")
			xWork_KaisyaCdL = objRs("企業CDL2")
			xWork_KaisyaNmL = objRs("企業名称L")
			xWork_KaisyaNmR = objRs("企業名称R")
			xWork_TenpCd = objRs("店舗CD")
			xWork_TenpNm = objRs("店舗名称")
			'xWork_BreakeTenpCd = objRs("改頁店舗CD")
			xWork_Date = agstrDateF
			xSqlYMD=""
			
		end if
			
		'日付ブレイク
		do until format(xWork_Date,"yyyymmdd") = format(objRs("年月日"),"yyyymmdd")
			
'			'空行作成
'			if afInsWork_Karagyo = false then
'				exit function
'			end if			

			if xSqlYMD = "" then 
				xSqlYMD = "select '" & format(xWork_Date,"yyyy/mm/dd") & "' 年月日"
			else					
				xSqlYMD = xSqlYMD & " union select '" & format(xWork_Date,"yyyy/mm/dd") & "'"
			end if 	
		
			'1日加算
			xWork_Date = DateAdd("d",1,xWork_Date)

		loop
			
		'1日加算
		xWork_Date = DateAdd("d",1,xWork_Date)
        
        objRs.MoveNext
    
'☆☆☆　Satus表示　☆☆☆☆
		agProgcnt = agProgcnt + 10 / xcnt
		if agProgval <> cint(agProgcnt) then
			call csSetPGSTATUS_Bar(cint(agProgcnt) - agProgval)
			agProgval = cint(agProgcnt)
		end if
'☆☆☆　Satus表示　☆☆☆☆
        
    loop
   
    '終了処理
	do until format(xWork_Date,"yyyymmdd") > format(agstrDateT,"yyyymmdd")
				
'		'空行作成
'		if afInsWork_Karagyo = false then
'			exit function
'		end if

		if xSqlYMD = "" then 
			xSqlYMD = "select '" & format(xWork_Date,"yyyy/mm/dd") & "' 年月日"
		else					
			xSqlYMD = xSqlYMD & " union select '" & format(xWork_Date,"yyyy/mm/dd") & "'"
		end if 	

		'1日加算
		xWork_Date = DateAdd("d",1,xWork_Date)
								
	loop

	'空行一括作成
	if afInsWork_Karagyo_ALL(xSqlYMD) = false then
		exit function
	end if	

	objRs.Close  	
	
	afInsWork = SQL_SUCCESS
	
end function

function afInsWork_Karagyo_All(vSqlYmd)
'************************************************************************
'*  関数名　　: afInsWork_Karagyo_All
'*  版数　　　: 001
'*  機能概要　: ワーク作成（空行）　
'*  引数　　　: 無し
'*  戻り値　　: True:成功,False:失敗
'*  備考　　　:
'*  更新履歴  : 2010/2/24 Ver 10.2.24 帳票SVF対応、FCR・SVR対応 (ﾚｽﾎﾟﾝｽ対応)　By 大庭
'************************************************************************
	Dim xSql
	Dim xCnt
	
	afInsWork_Karagyo_All = false
	
	if vSqlYMD = "" then
		afInsWork_Karagyo_ALL = True
		exit function
	end if
	
	ON ERROR RESUME NEXT
	
	'--------------------------------------------------------------------
	'ワークに空行を挿入
	'--------------------------------------------------------------------
	xSql = "INSERT INTO [SVB_勤怠集計表_部署] "
	xSql = xSql & "([SESSIONID], [作成日時], [企業CD], [企業CDL], [企業名称L], [企業名称R], [店舗CD], [店舗名称], [期間], [年月日], [表示年月日], [曜日], [人数], [実労働時間], [人件費], [売上], [構成比], [人時売上高], [客数], [人時接客数], [ﾎｰﾙ時間], [ﾎｰﾙ人件費], [ｷｯﾁﾝ時間], [ｷｯﾁﾝ人件費], [社員区分]) "
	xSql = xSql & " select "
	xSql = xSql & "'" & agstrSessionID & "','" & agstrSysDate & "'"
	xSql = xSql & ", " & xWork_KaisyaCd & ", " & xWork_KaisyaCdL & ""
	xSql = xSql & ",'" & xWork_KaisyaNmL & "', '" & xWork_KaisyaNmR & "'"
	xSql = xSql & "," & xWork_TenpCd & ",'" & xWork_TenpNm & "'"
	xSql = xSql & ",'" & mid(agstrDateF,1,4) & "年" & mid(agstrDateF,6,2) & "月" & mid(agstrDateF,9,2) & "日(" & weekdayname(weekday(agstrDateF),true) & ")～"
	xSql = xSql &  mid(agstrDateT,1,4) & "年" & mid(agstrDateT,6,2) & "月" & mid(agstrDateT,9,2) & "日(" & weekdayname(weekday(agstrDateT),true) & ")'"	
	xSql = xSql & ",WK空行年月日.年月日"
	xSql = xSql & ",right(WK空行年月日.年月日,2)"
	xSql = xSql & ", LEFT(DATENAME(WEEKDAY,WK空行年月日.年月日),1)"
	xSql = xSql & ",case when WK空行年月日.年月日>'" & left(agstrSysDate,10) & "' then NULL else 0 end "
	xSql = xSql & ",case when WK空行年月日.年月日>'" & left(agstrSysDate,10) & "' then NULL else 0 end "
	xSql = xSql & ",case when WK空行年月日.年月日>'" & left(agstrSysDate,10) & "' then NULL else 0 end "
	xSql = xSql & ",NULL,NULL,NULL,NULL,NULL"
	xSql = xSql & ",case when WK空行年月日.年月日>'" & left(agstrSysDate,10) & "' then NULL else 0 end "
	xSql = xSql & ",case when WK空行年月日.年月日>'" & left(agstrSysDate,10) & "' then NULL else 0 end "
	xSql = xSql & ",case when WK空行年月日.年月日>'" & left(agstrSysDate,10) & "' then NULL else 0 end "
	xSql = xSql & ",case when WK空行年月日.年月日>'" & left(agstrSysDate,10) & "' then NULL else 0 end "
	
	xSql = xSql & ", " & agintJyugyoKbn 

	xSql = xSql  & " from (" & vSqlYMD & ") as WK空行年月日"    
    
	objConn.execute xSql,xCnt
	'エラー
	if err<>0 then
		call asMsgHTML("データベースエラー(管理者に問い合わせてください)","")
		call csOutputLogTxt(err.number, "afInsWork_Karagyo_All(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		exit Function
	end if	

	afInsWork_Karagyo_All = true
	
end function

''function afInsWork_Karagyo()
'''************************************************************************
'''*  関数名　　: afInsWork_Karagyo
'''*  版数　　　: 001
'''*  機能概要　: ワーク作成（空行）　
'''*  引数　　　: 無し
'''*  戻り値　　: True:成功,False:失敗
'''*  備考　　　:
'''*  更新履歴　: 2005/03/25 Ver 001 版数を001とする  by nishimura
'''************************************************************************
''	Dim xSql
''	Dim xCnt
''	
''	afInsWork_Karagyo = false
''	
''	'--------------------------------------------------------------------
''	'ワークに空行を挿入
''	'--------------------------------------------------------------------
''	xSql = "INSERT INTO [SVB_勤怠集計表_部署] "
''	xSql = xSql & "([SESSIONID], [作成日時], [企業CD], [企業名称L], [店舗CD], [店舗名称], [期間], [年月日], [曜日], [人数], [実労働時間], [人件費], [売上], [構成比], [人時売上高], [客数], [人時接客数], [ﾎｰﾙ時間], [ﾎｰﾙ人件費], [ｷｯﾁﾝ時間], [ｷｯﾁﾝ人件費], [社員区分]) VALUES ("
''
''	xSql = xSql &  "'" & agstrSessionID & "','" & agstrSysDate & "'"
''	xSql = xSql & ", " & xWork_KaisyaCd & ", '" & xWork_KaisyaNm & "'"
''	xSql = xSql & "," & xWork_TenpCd & ",'" & xWork_TenpNm & "'"
'''	xSql = xSql & "," & xWork_BreakeTenpCd
''	xSql = xSql & ",'" & mid(agstrDateF,1,4) & "年" & mid(agstrDateF,6,2) & "月" & mid(agstrDateF,9,2) & "日(" & weekdayname(weekday(agstrDateF),true) & ")～"
''	xSql = xSql &  mid(agstrDateT,1,4) & "年" & mid(agstrDateT,6,2) & "月" & mid(agstrDateT,9,2) & "日(" & weekdayname(weekday(agstrDateT),true) & ")'"	
''	xSql = xSql & ",'" & xWork_Date & "'"
'''	xSql = xSql & ", DATEPART(WEEKDAY,'" & xWork_Date & "')"
''	xSql = xSql & ", LEFT(DATENAME(WEEKDAY,'" & xWork_Date & "'),1)"
''	'未来日付
''	if cdate(xWork_Date) > cdate(agstrSysDate) then
''		xSql = xSql & ",NULL,NULL,NULL,NULL,NULL,NULL,NULL,NULL,NULL,NULL,NULL,NULL,"
''	else
''		xSql = xSql & ",0,0,0,NULL,NULL,NULL,NULL,NULL,0,0,0,0,"
''	end if
''	xSql = xSql &  agintJyugyoKbn 
''
''	xSql = xSql & ")"
''    
''	objConn.execute xSql,xCnt
''	'エラー
''	if err<>0 then
''		call asMsgHTML("データベースエラー(管理者に問い合わせてください)","")
''		call csOutputLogTxt(err.number, "afInsWork_Karagyo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
''		exit Function
''	end if	
''
''	afInsWork_Karagyo = true
''	
''end function
%>
