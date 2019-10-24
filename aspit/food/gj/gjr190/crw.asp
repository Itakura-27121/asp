<%@ Language=VBScript %>
<% option explicit%>
<%
'************************************************************************
'*	ファイル名	: crw.asp
'*	機能概要	: 帳票出力
'*	備考		: 
'*	更新履歴	: 2009/02/09 Ver 001 版数を001とする  by 東嶋
'*				: 2010/03/14 Rev 10.3.14 SVF化対応  by 大庭
'*				: Rev 12.8.10 バックアップセンター対応 by 吉村
'************************************************************************

Response.Buffer = TRUE 

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
dim xSql
dim wkGrupNm
%>

<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->	
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">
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

	
}
function CommandRedrawOK()
{
	parent.fraCommand.imgHakko.disabled=false;
	parent.fraCommand.document.imgHakko.src="../images/preview.gif";
}

-->
</script>

<%


Dim agstrSessionID		'ｾｯｼｮﾝID
Dim agstrUserID			'ﾕｰｻﾞｰID
Dim agstrDateTime		'作成日時

Dim agstrPrcID			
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
'*  更新履歴　: 2009/02/09 Ver 001 版数を001とする  by 東嶋
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub

	aglngKigyoCd = Session("wk_ComCD")
	'Session("PROCID") = "GJR190"
	agstrUserID	= Session("LogonID")			'ﾕｰｻﾞｰID
	agintPhase = cint(request("hidPhase"))		'0:ﾜｰｸﾃｰﾌﾞﾙ作成,1:ｱｸﾃｨﾌﾞﾚﾎﾟｰﾄ出力,999:ｴﾗｰ処理
	'if agintPhase=0 then
		agstrSessionID = session.SessionID		'ｾｯｼｮﾝID
		agstrDateTime  = cfSetDatetime()		'現在日時
	'else
	'	agstrSessionID=request("hidSessionID")
	'	agstrDateTime=request("hidDateTime")
	'end if
	
	
''	agintPhase = 1
''	
''	select case agintPhase
''	case 1		'レポート表示
''		
''		'☆☆☆　Satus表示　☆☆☆☆
''		'call csClsPGSTATUS()	'異常終了時対応
''		'☆☆☆　Satus表示　☆☆☆☆
''
''		'選択データを更新
''		if Request("hidHakkoKbn") = 1 then
''			if not cfUpdateSentakuData then
''				exit sub
''			end if
''		end if
''		
''		if PG_KANSHI = "ON" then
''			call cfSrchWriteLog(true, agstrDateTime)
''		'call cfCloseDatabase  '接続解除	
''		end If
''		
''		'レポート表示
''		if afGetDataNm() = false then
''			exit sub
''		end if
''		
''		
''		if asMkWorkTbl()= false then
''			exit sub
''		end if
''		
''		if cfDataChkWk() = true then
''			call afOpenRpt
''			call asDisplayMsg(0)
''		else
''		
''			'exit sub
''		end if
''		
''	case 999	'エラー処理
''		'データベース接続
''		if not cfConnectDatabase then
''			exit sub
''		end if	
''		'操作監視履歴(検索終了)
''		if PG_KANSHI="ON" then
''			call cfSrchWriteEndLog(False, agstrDateTime)
''		end if
''			
''		asDisplayMsg(request("hidErrCd"))
''			
''	end select


	'操作監視履歴登録
	if PG_KANSHI = "ON" then
		call cfSrchWriteLog(true, agstrDateTime)	
	end If
	
	'ワーク作成
	if asMkWorkTbl()= false then
		exit sub
	end if	
	
	'帳票出力（SVF使用）
	call afReportHTML	

exit sub
%>	
<body>
<form action="crw.asp" method="POST" name="frmSyuturyoku" target="_self" onsubmit="return false">
	<input type="hidden" name="hidPhase">
	<input type="hidden" name="hidSessionID" value="<%=agstrSessionID%>">
	<input type="hidden" name="hidDateTime" value="<%=agstrDateTime%>">
	<input type="hidden" name="hidFormat" value="<%=request("hidFormat")%>">
	<input type="hidden" name="hidErrCd">
	<input type="hidden" name="hidPage" value="<%=request("hidPage")%>">
	<input type="hidden" name="hidDate" value="<%=request("hidDate")%>">
	<input type="hidden" name="hidTime" value="<%=request("hidTime")%>">
</form>
</body>
<%
end sub

function asMkWorkTbl
'************************************************************************
'*	関数名		: sub asMkWorkTbl() 
'*	機能概要	: ワークテーブル作成処理
'*	引数		: 無し
'*	備考		: VB(gjp200.exe)にて処理実行
'*	更新履歴	: 2009/02/09 Ver 001 版数を001とする  by 東嶋
'*				: Rev 12.8.10 バックアップセンター対応 by 吉村
'************************************************************************

Dim xIdx
Dim xEXE
dim xNouhinbi
dim xJuchubi

dim xstrSimeHNS 
dim xstrSimeFrom
dim xstrSimeTo

	on error resume next
	
	asMkWorkTbl= false
		'データベース接続
	if not cfConnectDatabase then
		Call csOutputLogTxt(err.number, "asMkWorkTbl(crw.asp):ﾃﾞｰﾀﾍﾞｰｽ接続ｴﾗｰ:" & err.Description, "Error", SESSION("PROCID"))
		call asDisplayMsg(999)
		exit function
	end if
	
	'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_H()
	apcntStatus=20
	call csSetPGSTATUS_Bar(5)
	'☆☆☆　Satus表示　☆☆☆☆
	
	'配送ｸﾞﾙｰﾌﾟ名称取得
	if afGetDataNm = false then
		exit function
	end if
	
	'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(5)
	'☆☆☆　Satus表示　☆☆☆☆	
	
	xNouhinbi = Request("TaishoFrom_Year") & "/" & right("0" & Request("TaishoFrom_Month"),2)& "/" & right("0" & Request("TaishoFrom_Day"),2)
	 
	if Request("TaishoTo_Year")=0 or Request("TaishoTo_Month")=0 or Request("TaishoTo_Day")=0 then
		xJuchubi = null
	else
		xJuchubi = Request("TaishoTo_Year") & "/" & right("0" & Request("TaishoTo_Month"),2)& "/" & right("0" & Request("TaishoTo_Day"),2)
	end if
	
	xSql = "INSERT INTO [SVJ_未受信ﾘｽト]"
	xSql = xSql & "([SESSIONID]"
	xSql = xSql & ",[作成日時]"
	xSql = xSql & ",[仕入先CD]"
	xSql = xSql & ",[仕入先名称]"
	xSql = xSql & ",[営業所CD]"
	xSql = xSql & ",[営業所名称]"
	xSql = xSql & ",[配送ﾙｰﾄｸﾞﾙｰﾌﾟCD]"
	xSql = xSql & ",[配送ﾙｰﾄｸﾞﾙｰﾌﾟ名称]"
	xSql = xSql & ",[配送ﾙｰﾄCD]"
	xSql = xSql & ",[配送ﾙｰﾄ名称]"
	xSql = xSql & ",[企業CD]"
	xSql = xSql & ",[店舗CD]"
	xSql = xSql & ",[店舗名称]"
	xSql = xSql & ",[電話番号]"
	xSql = xSql & ",[FAX番号]"
	xSql = xSql & ",[最終受注日]"
	xSql = xSql & ",[休日店舗]"
	xSql = xSql & ",[納品日]"
	xSql = xSql & ",[締日時]"
	xSql = xSql & ",[受注日]"
	xSql = xSql & ",[店休日基点])"
	xSql = xSql & " "
	'****** SELECT 句 ******
	xSql = xSql & "SELECT"
	xSql = xSql & " " & agstrSessionID
	xSql = xSql & ",'" & agstrDateTime & "'"
	xSql = xSql & ",[M_企業仕入先].[仕入先CD]"
	xSql = xSql & ",[M_仕入先].[仕入先略称] AS [仕入先名称]"
	xSql = xSql & ",ISNULL([M_仕入先営業所設定].[営業所CD], 0) AS [営業所CD]"
	xSql = xSql & ",ISNULL([M_仕入先営業所].[営業所名称], '営業所未設定') AS [営業所名称]"
	xSql = xSql & ",ISNULL([M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ].[配送ﾙｰﾄｸﾞﾙｰﾌﾟCD], 0) AS [配送ﾙｰﾄｸﾞﾙｰﾌﾟCD]"
	xSql = xSql & ",'" & wkGrupNm & "' AS [配送ﾙｰﾄｸﾞﾙｰﾌﾟ名称]"
	xSql = xSql & ",ISNULL(CAST([M_配送ﾙｰﾄ].[配送ﾙｰﾄCD] AS NUMERIC), 99999) AS [配送ﾙｰﾄCD]"
	xSql = xSql & ",(CASE WHEN [M_配送ﾙｰﾄ].[配送ﾙｰﾄCD] IS NULL THEN '配送ルート未設定' ELSE [M_配送ﾙｰﾄ].[配送ﾙｰﾄ名称] END) AS [配送ﾙｰﾄ名称]"
	xSql = xSql & ",[M_企業仕入先].[企業CD]"
	xSql = xSql & ",[M_店舗].[店舗CD]"
	xSql = xSql & ",[M_店舗].[店舗名称]"
	xSql = xSql & ",[M_店舗].[電話番号]"
	xSql = xSql & ",[M_店舗].[FAX番号]"
	xSql = xSql & ",最終受注日取得用.[最終受注日]"
	xSql = xSql & ",(CASE WHEN M_店休日.[年月日] IS NULL THEN null ELSE '○' END) AS [休日店舗]"
	xSql = xSql & ",'" & xNouhinbi & "' AS [納品日]"
	xSql = xSql & ",'" & Request("TxtstrWk") & "' AS [締日時]"
	xSql = xSql & ",'" & xJuchubi & "' AS [受注日]"
	If Request("rdoCompName") <> 0 Then
		xSql = xSql & ",'受注日' AS [店休日基点]"
	Else
		xSql = xSql & ",'納品日' AS [店休日基点]"
	End If
	'****** FROM 句 ******
	xSql = xSql & " FROM [M_店舗仕入先選択]"
	xSql = xSql & " INNER JOIN [M_企業仕入先]"
	xSql = xSql & "  ON [M_企業仕入先].[企業CD] = [M_店舗仕入先選択].[企業CD]"
	xSql = xSql & " AND [M_企業仕入先].[仕入先CD] = [M_店舗仕入先選択].[仕入先CD]"
	xSql = xSql & " INNER JOIN [M_店舗]"
	xSql = xSql & "  ON [M_店舗].[企業CD] = [M_店舗仕入先選択].[企業CD]"
	xSql = xSql & " AND [M_店舗].[店舗CD] = [M_店舗仕入先選択].[店舗CD]"
	xSql = xSql & " LEFT JOIN [M_店舗詳細]"
	xSql = xSql & "  ON [M_店舗詳細].[企業CD] = [M_店舗仕入先選択].[企業CD]"
	xSql = xSql & " AND [M_店舗詳細].[店舗CD] = [M_店舗仕入先選択].[店舗CD]"
	xSql = xSql & " LEFT JOIN [M_仕入先営業所設定]"
	xSql = xSql & "  ON [M_仕入先営業所設定].[企業CD] = [M_店舗仕入先選択].[企業CD]"
	xSql = xSql & " AND [M_仕入先営業所設定].[店舗CD] = [M_店舗仕入先選択].[店舗CD]"
	xSql = xSql & " AND [M_仕入先営業所設定].[仕入先CD] = [M_店舗仕入先選択].[仕入先CD]"
	xSql = xSql & " LEFT JOIN [M_仕入先営業所]"
	xSql = xSql & "  ON [M_仕入先営業所].[仕入先CD] = [M_仕入先営業所設定].[仕入先CD]"
	xSql = xSql & " AND [M_仕入先営業所].[営業所CD] = [M_仕入先営業所設定].[営業所CD]"
	xSql = xSql & " LEFT JOIN [M_仕入先]"
	xSql = xSql & "  ON [M_仕入先].[仕入先CD] = [M_店舗仕入先選択].[仕入先CD]"
	xSql = xSql & " LEFT JOIN [M_配送ﾙｰﾄ設定]"
	xSql = xSql & "  ON [M_配送ﾙｰﾄ設定].[仕入先CD] = [M_店舗仕入先選択].[仕入先CD]"
	xSql = xSql & " AND [M_配送ﾙｰﾄ設定].[営業所CD] = ISNULL([M_仕入先営業所設定].[営業所CD], 0)"
	xSql = xSql & " AND EXISTS (SELECT * FROM [M_配送ﾙｰﾄﾊﾟﾀｰﾝ]"
	xSql = xSql & " WHERE [M_配送ﾙｰﾄﾊﾟﾀｰﾝ].[仕入先CD] = [M_配送ﾙｰﾄ設定].[仕入先CD]"
	xSql = xSql & " AND [M_配送ﾙｰﾄﾊﾟﾀｰﾝ].[営業所CD] = [M_配送ﾙｰﾄ設定].[営業所CD]"
	xSql = xSql & " AND [M_配送ﾙｰﾄﾊﾟﾀｰﾝ].[企業CD] = [M_店舗仕入先選択].[企業CD]"
	xSql = xSql & " AND [M_配送ﾙｰﾄﾊﾟﾀｰﾝ].[店舗CD] = [M_店舗仕入先選択].[店舗CD]"
	xSql = xSql & " AND [M_配送ﾙｰﾄﾊﾟﾀｰﾝ].[配送ﾙｰﾄCD] = [M_配送ﾙｰﾄ設定].[配送ﾙｰﾄCD]"
	xSql = xSql & ")"
	xSql = xSql & " AND [M_配送ﾙｰﾄ設定].[仕入先CD] = " & aglngKigyoCd
	xSql = xSql & " AND [M_配送ﾙｰﾄ設定].[営業所CD] = " & Request("selEigyo") 
	xSql = xSql & " AND [M_配送ﾙｰﾄ設定].[配送ﾙｰﾄｸﾞﾙｰﾌﾟCD] = " & Request("selHaisoG")
	xSql = xSql & " LEFT JOIN [M_配送ﾙｰﾄ]"
	xSql = xSql & "  ON [M_配送ﾙｰﾄ].[仕入先CD] = [M_配送ﾙｰﾄ設定].[仕入先CD]"
	xSql = xSql & " AND [M_配送ﾙｰﾄ].[営業所CD] = [M_配送ﾙｰﾄ設定].[営業所CD]"
	xSql = xSql & " AND [M_配送ﾙｰﾄ].[配送ﾙｰﾄCD] = [M_配送ﾙｰﾄ設定].[配送ﾙｰﾄCD]"
	xSql = xSql & " LEFT JOIN [M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ]"
	xSql = xSql & "  ON [M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ].[仕入先CD] = [M_配送ﾙｰﾄ設定].[仕入先CD]"
	xSql = xSql & " AND [M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ].[営業所CD] = [M_配送ﾙｰﾄ設定].[営業所CD]"
	xSql = xSql & " AND [M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ].[配送ﾙｰﾄｸﾞﾙｰﾌﾟCD] = [M_配送ﾙｰﾄ設定].[配送ﾙｰﾄｸﾞﾙｰﾌﾟCD]"
	xSql = xSql & " LEFT JOIN [M_店休日]"
	xSql = xSql & "  ON [M_店休日].[企業CD] = [M_店舗仕入先選択].[企業CD]"
	xSql = xSql & " AND [M_店休日].[店舗CD] = [M_店舗仕入先選択].[店舗CD]"
	If Request("rdoCompName") <> 0 Then
		xSql = xSql & " AND [M_店休日].[年月日] = '" & xJuchubi & "'"
	Else
		xSql = xSql & " AND [M_店休日].[年月日] = '" & xNouhinbi & "'"
	End If
	xSql = xSql & " AND [M_店休日].[納品区分] = 1"
	'*** 最終受注日取得用 の LEFT JOIN
	xSql = xSql & " LEFT JOIN ("
	xSql = xSql & "  SELECT"
	xSql = xSql & "    TMP発注.企業CD"
	xSql = xSql & "   ,TMP発注.店舗CD"
	xSql = xSql & "   ,TMP発注.仕入先CD"
	xSql = xSql & "   ,TMP発注.営業所CD"
	xSql = xSql & "   ,MAX(TMP発注.発注日) AS 最終受注日"
	xSql = xSql & "  FROM"
	xSql = xSql & " ("
	xSql = xSql & "  SELECT"
	xSql = xSql & "    H_発注F.企業CD"
	xSql = xSql & "   ,H_発注F.店舗CD"
	xSql = xSql & "   ,H_発注F.仕入先CD"
	xSql = xSql & "   ,H_発注F.営業所CD"
	xSql = xSql & "   ,H_発注F.発注日"
	xSql = xSql & "  FROM H_発注F"
	xSql = xSql & "  WHERE 発注締ﾌﾗｸﾞ = 1"
	xSql = xSql & " ) AS TMP発注"
	xSql = xSql & " GROUP BY TMP発注.企業CD,TMP発注.店舗CD,TMP発注.仕入先CD,TMP発注.営業所CD"
	xSql = xSql & ") AS 最終受注日取得用"
	xSql = xSql & "  ON 最終受注日取得用.[企業CD] = [M_店舗仕入先選択].[企業CD]"
	xSql = xSql & " AND 最終受注日取得用.[店舗CD] = [M_店舗仕入先選択].[店舗CD]"
	xSql = xSql & " AND 最終受注日取得用.[仕入先CD] = [M_店舗仕入先選択].[仕入先CD]"
	xSql = xSql & " AND 最終受注日取得用.[営業所CD] = ISNULL(M_仕入先営業所設定.[営業所CD], 0)"
	'****** WHERE 句 ******
	xSql = xSql & " WHERE ISNULL([M_店舗詳細].[aspitデータ終了日付], '9999/99/99') > '" &  xNouhinbi & "'"
	xSql = xSql & "   AND M_店舗仕入先選択.仕入先CD = " & aglngKigyoCd		'ログイン仕入先（条件）
	If Request("selKigyo") <> "NOSELECT" Then								'企業（条件）
		xSql = xSql & "   AND M_店舗仕入先選択.企業CD = " & Request("selKigyo")
	End If
	If Request("selEigyo") <> "" Then										'営業所CD（条件）
		xSql = xSql & "   AND ISNULL(M_仕入先営業所設定.営業所CD, 0) = " & Request("selEigyo")
	End If
	If Request("selHaisoG") <> "NOSELECT" Then								'配送ﾙｰﾄｸﾞﾙｰﾌﾟCD（条件）
		xSql = xSql & "   AND (M_配送ﾙｰﾄ設定.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD = " & Request("selHaisoG") & " OR M_配送ﾙｰﾄ設定.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD IS NULL)"
	End If
	If Request("selHaisoR") <> "NOSELECT" Then								'配送ﾙｰﾄCD（条件）
		If Request("selHaisoR") = 99999 Then
			xSql = xSql & "   AND M_配送ﾙｰﾄ設定.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD IS NULL"
		Else
			xSql = xSql & "   AND M_配送ﾙｰﾄﾊﾟﾀｰﾝ.配送ﾙｰﾄCD = " & Request("selHaisoR")
		End If
	End If
	If Request("chkKamoku") = "" Then										'休日店舗（条件）
		xSql = xSql & "   AND M_店休日.年月日 IS NULL"
	End If
	'発注データ受注済み店舗を除外
	xSql = xSql & "   AND NOT EXISTS"
	xSql = xSql & " (SELECT * FROM H_発注F"
	xSql = xSql & " WHERE H_発注F.[企業CD] = [M_店舗仕入先選択].[企業CD]"
	xSql = xSql & "   AND H_発注F.[店舗CD] = [M_店舗仕入先選択].[店舗CD]"
	xSql = xSql & "   AND H_発注F.[仕入先CD] = [M_店舗仕入先選択].[仕入先CD]"
	xSql = xSql & "   AND H_発注F.[営業所CD] = ISNULL(M_仕入先営業所設定.[営業所CD], 0)"
	xSql = xSql & "   AND H_発注F.[納品日] = '" &  xNouhinbi & "'"
	If Not(Request("TaishoTo_Year") = 0 or Request("TaishoTo_Month") = 0 or Request("TaishoTo_Day") = 0) Then
		xSql = xSql & "   AND H_発注F.[発注日] = '" &  xJuchubi & "'"
	End If
	xSql = xSql & "   AND ("
	xSql = xSql & "        (H_発注F.[発注締ﾌﾗｸﾞ] = 1"
	If Request("TxtstrWk") <> "" Then
		xstrSimeHNS = Request("TxtstrWk")
		xstrSimeFrom = left(xstrSimeHNS,14)
		xstrSimeTo = right(xstrSimeHNS, 5)  & ":00"
		If format(xstrSimeTo,"hh:nn:ss") >= left(xstrSimeTo,2) & ":00:00" and format(xstrSimeTo,"hh:nn:ss") < left(xstrSimeTo,2) & ":30:00" Then  '締め日時範囲
			xSql = xSql & "   AND H_発注F.[締日時] between '" &  xstrSimeFrom & "00:00' and '" &  xstrSimeFrom & "29:59' "
		Else
			xSql = xSql & "   AND H_発注F.[締日時] between '" &  xstrSimeFrom & "30:00' and '" &  xstrSimeFrom & "59:59' "
		End If
	End If
	xSql = xSql & "        )"
	If Request("bkcenter") = "1" Then
		xSql = xSql & "     OR"
		xSql = xSql & "    (H_発注F.[発注締ﾌﾗｸﾞ] = 0"
		If Request("TxtstrWk") <> "" Then
			xstrSimeHNS = Request("TxtstrWk")
			xstrSimeFrom = left(xstrSimeHNS,14)
			xstrSimeTo = right(xstrSimeHNS, 5)
			xSql = xSql & " AND EXISTS"
			xSql = xSql & " (SELECT * FROM [VM_企業店舗食材]"
			xSql = xSql & "  WHERE [VM_企業店舗食材].[企業CD] = H_発注F.[企業CD]"
			xSql = xSql & "    AND [VM_企業店舗食材].[店舗CD] = H_発注F.[店舗CD]"
			xSql = xSql & "    AND [VM_企業店舗食材].[企業食材CD] = H_発注F.[企業食材CD]"
			xSql = xSql & "    AND EXISTS"
			xSql = xSql & "   (SELECT * FROM [H_締準備F]"
			xSql = xSql & "    WHERE [H_締準備F].[企業CD] = H_発注F.[企業CD]"
			xSql = xSql & "      AND [H_締準備F].[店舗CD] = H_発注F.[店舗CD]"
			xSql = xSql & "      AND [H_締準備F].[仕入先CD] = H_発注F.[仕入先CD]"
			xSql = xSql & "      AND [H_締準備F].[営業所CD] = H_発注F.[営業所CD]"
			xSql = xSql & "      AND [H_締準備F].[配送ﾊﾟﾀｰﾝCD] = (CASE WHEN H_発注F.[納品日] < [VM_企業店舗食材].[新仕入先開始日] THEN [VM_企業店舗食材].[配送ﾊﾟﾀｰﾝCD] ELSE [VM_企業店舗食材].[新配送ﾊﾟﾀｰﾝCD] END)"
			If format(xstrSimeTo,"hh:nn:ss") >= left(xstrSimeTo,2) & ":00:00" and format(xstrSimeTo,"hh:nn:ss") < left(xstrSimeTo,2) & ":30:00" Then  '締め日時範囲
				xSql = xSql & "  AND [H_締準備F].[発注日] + ' ' + [H_締準備F].[締時間] between '" &  xstrSimeFrom & "00' and '" &  xstrSimeFrom & "29' "
			Else
				xSql = xSql & "  AND [H_締準備F].[発注日] + ' ' + [H_締準備F].[締時間] between '" &  xstrSimeFrom & "30' and '" &  xstrSimeFrom & "59' "
			End If
			xSql = xSql & "   )"
			xSql = xSql & " )"
		End If
		xSql = xSql & "    )"
	End If
	xSql = xSql & "       )"
	xSql = xSql & " )"
	'発注データ受注済み店舗を除外
	If Request("bkcenter") = "1" Then
		'バックアップセンター
		xSql = xSql & "   AND NOT EXISTS"
		xSql = xSql & " (SELECT * FROM H_発注予定F"
		xSql = xSql & "  LEFT JOIN H_締対象日付F"
		xSql = xSql & "   ON H_締対象日付F.仕入先CD = H_発注予定F.仕入先CD"
		xSql = xSql & "  AND H_締対象日付F.企業CD = H_発注予定F.企業CD"
		xSql = xSql & "  AND H_締対象日付F.店舗CD = H_発注予定F.店舗CD"
		xSql = xSql & "  AND H_締対象日付F.配送ﾊﾟﾀｰﾝCD = H_発注予定F.配送ﾊﾟﾀｰﾝCD"
		xSql = xSql & "  AND H_締対象日付F.締対象納品日 >= H_発注予定F.納品日"
		xSql = xSql & " WHERE H_発注予定F.[企業CD] = [M_店舗仕入先選択].[企業CD]"
		xSql = xSql & "   AND H_発注予定F.[店舗CD] = [M_店舗仕入先選択].[店舗CD]"
		xSql = xSql & "   AND H_発注予定F.[仕入先CD] = [M_店舗仕入先選択].[仕入先CD]"
		xSql = xSql & "   AND H_発注予定F.[営業所CD] = ISNULL(M_仕入先営業所設定.[営業所CD], 0)"
		xSql = xSql & "   AND H_発注予定F.[発注日] = ''"
		xSql = xSql & "   AND H_発注予定F.[納品日] = '" &  xNouhinbi & "'"
		If Not(Request("TaishoTo_Year") = 0 or Request("TaishoTo_Month") = 0 or Request("TaishoTo_Day") = 0) Then
			xSql = xSql & "   AND H_締対象日付F.[発注日] = '" &  xJuchubi & "'"
		End If
		xSql = xSql & " )"
	End If
	xSql = xSql & ""
	If (Request.ServerVariables("SERVER_NAME") = "cos100") Then	'デバッグログ
		Call csOutputLogTxt(err.number, "asMkWorkTbl(crw.asp):【SQL】" & xSql, "Debug", SESSION("PROCID"))
	End If

	'call asDisplayMsg(999)
	objConn.execute xSQL
	if err<>0 then
		Call csOutputLogTxt(err.number, "asMkWorkTbl(crw.asp):" & err.Description & "【SQL】" & xSQL, "Error", SESSION("PROCID"))
		
		call asDisplayMsg(999)
		exit function
	end if
	
	'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(5)
	'☆☆☆　Satus表示　☆☆☆☆
	
	asMkWorkTbl= true
	
%>
<script language="JavaScript">
<!--
	csOpenStatusWin('<%=agstrSessionID%>','<%=agstrDateTime%>',5,'<%=xEXE%>','<%=REFER_STYLESHEET%>');
 -->
</script>
<%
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

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	xSql = "SELECT * "
	xSql = xSql & ",left(納品日,4) + '年' + SUBSTRING(納品日,6,2) + '月' + SUBSTRING(納品日,9,2) + '日' as 納品日表示 " 
	xSql = xSql & ",case when 締日時='' then '' else"
	xSql = xSql & " left(締日時,4) + '年' + SUBSTRING(締日時,6,2) + '月' + SUBSTRING(締日時,9,2) + '日 ' "
	xSql = xSql & " + SUBSTRING(締日時,12,2) + '時' + SUBSTRING(締日時,15,2) + '分' end as 締日時表示 "
	xSql = xSql & ",case when 受注日='' then '' else"
	xSql = xSql & " left(受注日,4) + '年' + SUBSTRING(受注日,6,2) + '月' + SUBSTRING(受注日,9,2) + '日' end as 受注日表示 " 
	
	xSql = xSql & "FROM SVJ_未受信ﾘｽト "
	xSql = xSql & "WHERE SESSIONID ='" & agstrSessionID & "' AND 作成日時 ='" & agstrDateTime & "' "
	xSql = xSql & "ORDER BY 配送ﾙｰﾄCD,企業CD,店舗CD"
	
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, false)
		Case SQL_NG
			'SQLエラー
			call asDisplayMsg(999)
			Exit Function
		Case SQL_DATA_NONE
			'データ無し
			call asDisplayMsg(1)
			
			if PG_KANSHI="ON" then
				call cfSrchWriteEndLog(False, agstrDateTime)
			end if
			Exit Function
	End Select
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆	
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "gjr190.xml"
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
		call cfSrchWriteEndLog(False, agstrDateTime)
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
		Call SendActiveXHTML_PDF(False, "parent.fraCommand.afFrmInfo();")
	Else
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()
	
	afReportHTML = True

End Function
%>

<%
function cfUpdateSentakuData()
'************************************************************************
'*  関数名　　: sub cfUpdateSentakuData() 
'*  版数　　　: 001
'*  機能概要　: 選択データを更新
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/02/09 Ver 001 版数を001とする  by 東嶋
'************************************************************************
Dim xIdx
Dim xSQL
Dim xINS
Dim xRecCnt
Dim xBuff()
Dim xCnt
Dim xPageCnt
Dim xKey
Dim xDenpyo

	cfUpdateSentakuData = false
	
	on error resume next



	'データベース接続
	if not cfConnectDatabase then
		Call csOutputLogTxt(err.number, "cfUpdateSentakuData(crw.asp):ﾃﾞｰﾀﾍﾞｰｽ接続ｴﾗｰ:" & err.Description, "Error", SESSION("PROCID"))
		call asDisplayMsg(999)
		exit function
	end if

	'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)	
	'☆☆☆　Satus表示　☆☆☆☆
	
	'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(2)	
	'☆☆☆　Satus表示　☆☆☆☆


	cfUpdateSentakuData = true
end function
%>
<%

function cfDataChkWk()
'************************************************************************
'*  関数名　　: sub cfDataChkWk() 
'*  版数　　　: 001
'*  機能概要　: データ存在チェック
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/02/09 Ver 001 版数を001とする  by 東嶋
'************************************************************************
Dim xSql
dim xRecCnt
dim xBuff
	cfDataChkWk = false
on error resume next

	xSql = "SELECT * FROM SVJ_未受信ﾘｽト "
	xSql = xSql & "WHERE SESSIONID ='" & agstrSessionID & "' AND 作成日時 ='" & agstrDateTime & "' "


    Select Case cfMkArraySearchData(xSQL,xRecCnt,xBuff,true)
   Case SQL_DATA_NONE
   

		call asDisplayMsg(1)
		exit function
    Case SQL_SUCCESS

    End Select
	
	cfDataChkWk = true
end function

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
'*  更新履歴　: 2009/02/09 Ver 001 版数を001とする  by 東嶋
'************************************************************************
Dim xSql
dim xRecCnt
dim xBuff
	on error resume next

	'データベース接続
	if not cfConnectDatabase then
		exit sub
	end if

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(16)
'☆☆☆　Satus表示　☆☆☆☆

	'ワーク抽出ＳＱＬ
	


	
	xSql = "SELECT * FROM SVJ_未受信ﾘｽト "
	xSql = xSql & "WHERE SESSIONID ='" & agstrSessionID & "' AND 作成日時 ='" & agstrDateTime & "' "
	xSql = xSql & "ORDER BY 配送ﾙｰﾄCD,企業CD,店舗CD"



 	
	'ｱｸﾃｨﾌﾞﾚﾎﾟｰﾄ作成
	Set rptServer = server.CreateObject(AR2_COMMON & ".RptServer")

	'デバッグ用のログを出力します。
	rptServer.Debugging = false
	rptServer.RPXName = ("GJR190.rpx")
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
	<script language="JavaScript">
	<!--
	CommandRedrawOK();
	-->
	</script>
	<%
				
	If fname<> "" Then ' 成功
		'操作監視履歴(検索終了)
		'if PG_KANSHI="ON" then
		'	call cfSrchWriteEndLog(False, agstrDateTime)
		'end if
		'ActiveX Controlのコードを作成します。

		Call SendActiveXHTML(false,"parent.fraCommand.afFrmInfo();")
		call cfSrchWriteEndLog(false,agstrDateTime)
						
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
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名      : asDisplayMsg()
'*  版数        : 001
'*  機能概要    : メッセージ表示HTML文作成
'*  引数        : apintMsgCd:メッセージCD
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2009/02/09 Ver 001 版数を001とする  by 東嶋
'************************************************************************
Dim apstrMsg
	
	
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()

	
	select case apintMsgCd
		case 1
			apstrMsg = "検索データはありませんでした" 



			%>
			<script language="JavaScript">
			<!--
			CommandRedrawOK();
			-->
			</script>
			<%

		case 99
			apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
			%>
			<script language="JavaScript">
			<!--
			CommandRedrawOK();
			-->
			</script>
			<%
			
		case 999
			apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
			%>
			<script language="JavaScript">
			<!--
			CommandRedrawOK();
			-->
			</script>
			<%
			
		case else
			
	end select
	
	if PG_KANSHI="ON" then
		call cfSrchWriteEndLog(true, agstrDateTime)
	end if

%>


<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET  %>">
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

</html>


<%
function afGetDataNm()
'************************************************************************
'*  関数名　　: Sub afGetDataNm() 
'*  版数　　　: 001
'*  機能概要　: 配送ﾙｰﾄｸﾞﾙｰﾌﾟ名称を取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/02/09 Ver 001 版数を001とする  by 東嶋
'************************************************************************
dim xTemp

	afGetDataNm = false

	'M_ｺﾝﾄﾛｰﾙからデータ取得
	xStr = "SELECT 配送ﾙｰﾄｸﾞﾙｰﾌﾟ名称 FROM M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ "
	xStr = xStr & " WHERE (((M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.仕入先CD)=" & aglngKigyoCd & ") "
	xStr = xStr & " AND ((M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.営業所CD)="& Request("selEigyo")  & ") "
	xStr = xStr & " AND ((M_配送ﾙｰﾄｸﾞﾙｰﾌﾟ.配送ﾙｰﾄｸﾞﾙｰﾌﾟCD)=" & Request("selHaisoG") & ")) "
	
	select case cfGetSearchData(xStr,xTemp,false)
	case SQL_DATA_NONE
	'なし
		call asDisplayMsg(99)
		exit function
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetDataNm(crw.asp):" & err.Description & "【SQL】" & xStr, "Error", SESSION("PROCID"))
		call asDisplayMsg(999)
		exit function
	end select
	
	wkGrupNm =  xTemp	

	afGetDataNm = true
	
End function
%>
