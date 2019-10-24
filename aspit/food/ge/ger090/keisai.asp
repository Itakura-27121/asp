<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Buffer = TRUE 

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
Dim SyainNM

'************************************************************************
'*  ファイル名　  : keisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/12/19 Ver 001 版数を001とする  by にしむら
'*  　　　　　　　: Rev 12.1.18 No.303 新勤怠管理一次(E_月給人件費FのJOIN) by 吉村
'*                : Rev 18.2.15  No.18_004 ASPITサーバー移行に伴うプログラム改修(s-826) SQLNCLI使用停止。除算エラー対応 by tamura
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>

<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% =  GE_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//-->
-->
</script>
</head>

<%
'使用する変数
Dim agstrSessionID				'SESSIONID
Dim agstrSystemDate				'システム日付
Dim agstrSyainCd				'社員ＣＤ	
Dim aglngKigyoCd				'引継企業CD
Dim agstrNengetu				'引継年月
Dim aglngTenpoCd				'引継店舗CD
Dim agstrAllKigyoTenpoCd		'全企業店舗CD
dim agstrSyainNm				'社員名称				'必要なし
dim agintHasuFlg				'0:切上,1:切捨,2:四捨五入
Dim aglngTotalData				'検索データ総数
Dim agstrTblData()				'検索データ
Dim agstrResultFlg				'検索結果フラグ
Dim apblnDegugMode			'デバッグモード
	apblnDegugMode = False

const WORK_SET_ERR = -500		'Work作成時のエラー

	'メイン
	call asMain
	
Sub asMain()
	dim xTempCnt				'店舗ｶｳﾝﾄ
	
	'セッションチェック
	if not cfSessionChk then exit sub

'☆☆☆　Satus表示　☆☆☆☆
	apcntStatus=20
	call csSetPGSTATUS_H()
'☆☆☆　Satus表示　☆☆☆☆

	'■変数値取得■
	agstrSessionID = Session.SessionID				'SESSIONID
	agstrSystemDate = cfSetDatetime()				'システム日付
	'引継企業CD	
	aglngKigyoCd = Request("selKigyo")	
	'引継店舗CD
	If InStr(Request("selTenpo"), "NOSELECT") <> 0 Then	
		aglngTenpoCd = Request("selTenpo")
		If Not cfGetTenpoCSV(Trim(CStr(Session("wk_ComCD"))), Session("LogonId"), 0, Right(Session("PROCID"),1), agstrAllKigyoTenpoCd, True, True, "", true) Then
			Call csOutputLogTxt(err.number, "asMain(crw.asp):店舗CSV取得ｴﾗｰ", "Error", Session("PROCID"))
			Call asErrorHTML(SQL_NG)
			Exit sub
		End If
	else
		aglngTenpoCd = Request("selTenpo")
	end if
	'引継年月
	agstrNengetu = Request("Taisho_Year") & "/" & right("00" & Request("Taisho_Month"),2) 
	
	' 操作監視履歴テーブルに処理開始を記録
	If PG_KANSHI = "ON" Then
		Call cfSrchWriteLog(true, agstrSystemDate)
	End If
	
	'■勤怠基本マスタ存在チェック■
	if not afGetStartTime then	
		exit sub
	end if 

	'■ﾜｰｸ作成■
	if afMakeWk() = false then
		exit sub
	end if

	'■レポート表示■
	'月間シフト人件費率表
	call asOpenRptShift
	
	
end sub
%>

<%
function afGetStartTime()
'************************************************************************
'*  関数名　　: afGetStartTime() 
'*  版数　　　: 001
'*  機能概要　: M_勤怠基本から金額計算端数取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功,False:失敗
'*  備考　　　: 勤怠基本マスタ存在チェック
'*  更新履歴　: 2001/12/04 Ver 001 版数を001とする  by にしむら
'************************************************************************
	dim apstrSql				'検索SQL文
	
	afGetStartTime = false
	agintHasuFlg = 0
	
	'■□ M_勤怠基本取得 □■
	apstrSql = "SELECT 金額計算端数 FROM M_勤怠基本"
	apstrSql = apstrSql & " WHERE 企業CD = " & Session("wk_ComCD")
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(5)
'☆☆☆　Satus表示　☆☆☆☆

	agstrResultFlg = cfMkArraySearchData(apstrSql,aglngTotalData,agstrTblData,True)
	
	select case agstrResultFlg	
	case SQL_DATA_NONE
		'該当データ無し時
		call asErrorHTML(3)
		exit function	
	case SQL_DATA_DEL
		'他ユーザからのデータ削除時
		call asErrorHTML(agstrResultFlg)
		exit function	
	case SQL_NG
		'エラー時
        call csOutputLogTxt(err.number, "asGetData(keisai.asp):" & err.Description & "【SQL】" & apstrSql, "Error",Session("PROCID"))
		call asErrorHTML(agstrResultFlg)
		exit function	
	case SQL_SUCCESS
		agintHasuFlg = cint(agstrTblData(0,0))			
	end select

	afGetStartTime = true
	
end function
%>

<%
Sub asOpenRptShift()
'************************************************************************
'*  関数名　　: asOpenRptShift
'*  版数　　　: 001
'*  機能概要　: レポート表示(月間ｼﾌﾄ人件費率)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/19 Ver 001 版数を001とする  by にしむら
'*            : 2007/02/22 Ver 7.2.22 ボタンdisabled制御追加  by 飯塚
'*            : 2010/04/06 Rev 10.4.6 SVF対応 by tamura
'************************************************************************
dim apintError		'ｴﾗｰｺｰﾄﾞ
dim apstrSQL
dim apTemp
Dim xobjSvf			'帳票エンジン

	'DB接続
	if Not(cfConnectDatabase) then
		call asErrorHTML(99)
		exit sub
	end if
	
	'■レポート表示■

	apstrSQL = "SELECT *, "
	apstrSQL = apstrSQL & " RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4) AS 改ページキー "
	apstrSQL = apstrSQL & " FROM SVE_月間ｼﾌﾄ人件費率表 "
	apstrSQL = apstrSQL & "WHERE SESSIONID = '" &agstrSessionID & "' "
	apstrSQL = apstrSQL & "AND 作成日時 = '" & agstrSystemDate & "' "
	apstrSQL = apstrSQL & " ORDER BY 企業CD,店舗CD,年月日 "

	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "ger090.xml"
	'データ抽出SQL
	xobjSvf.pSql = apstrSQL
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
		Call cfSrchWriteEndLog(True, agstrSystemDate)
	End If
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

%>
<script language="javascript">
<!--
	parent.fraCommand.asEnablePreviewButton();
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
	

%>
</body>
</html>
<%	
end sub
%>	

<%
function afMakeWk()
'************************************************************************
'*  関数名　　: function afMakeWk() 
'*  版数　　　: 001
'*  機能概要　: WKﾃｰﾌﾞﾙ作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/04/06 Rev 10.4.6 新規作成 by tamura
'*  　　　　　: Rev 12.1.18 No.303 新勤怠管理一次(E_月給人件費FのJOIN) by 吉村
'*            : Rev 18.2.15  No.18_004 ASPITサーバー移行に伴うプログラム改修(s-826) SQLNCLI使用停止。除算エラー対応 by tamura
'************************************************************************
Dim apstrSQL			'sql
Dim xCnt				'ｲﾝｻｰﾄﾚｺｰﾄﾞ数
Dim apstrDate
Dim apstrDateF			'対象年月初日
Dim apstrDateT			'対象年月末日
'帳票表示設定用-sta
Dim xstrJoinSql				
Dim xstrItemKigyoCD_L
Dim xstrItemKigyoNM_L
Dim xstrItemKigyoCD_R
Dim xstrItemKigyoDisp_R
Dim xstrItemTenpoNM
'帳票表示設定用-end

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next

	afMakeWk = false

	'対象日付抽出
	apstrDate = left(agstrNengetu,4) & "年" & cstr(cint(right(agstrNengetu,2))) & "月"
	apstrDateF = agstrNengetu & "/01"
	apstrDateT = dateadd("d",-1,dateadd("m",1,apstrDateF))

	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(Trim(CStr(Session("wk_ComCD"))), Trim(CStr(Session("wk_BrcCD"))), Trim(CStr(Session("wk_ComType"))), "TEMP_店舗", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, true) Then
		'エラー
		Call csOutputLogTxt(err.number, "afMakeWk(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error",Session("PROCID"))
		call asErrorHTML(SQL_NG)
		Exit Function
	End If
		

	'DB接続
	if Not(cfConnectDatabase) then
		call asErrorHTML(SQL_NG)
		exit function
	end if
	
		
	'帳票用データ抽出 → ワークテーブルへINSERT
	apstrSQL = ""
	apstrSQL = apstrSQL & "INSERT INTO SVE_月間ｼﾌﾄ人件費率表 "
	apstrSQL = apstrSQL & "(SESSIONID,作成日時,企業CD,企業CDL,企業名称L,店舗CD,店舗名称,企業名称R "
	apstrSQL = apstrSQL & ",対象年月,年月日,売上予算,人件費,ｼﾌﾄ人数,ｼﾌﾄ時間 "
	apstrSQL = apstrSQL & ") "
	

	apstrSQL = apstrSQL & " SELECT '" & agstrSessionID & "','" & agstrSystemDate & "',"
	apstrSQL = apstrSQL & " TEMP_店舗.企業CD," & xstrItemKigyoCD_L & "," & xstrItemKigyoNM_L & ",TEMP_店舗.店舗CD," & xstrItemTenpoNM & " AS 店舗名称,"
	apstrSQL = apstrSQL & xstrItemKigyoDisp_R & ",'" & apstrDate & "' AS 対象年月,TEMP_期間.日付,"
	apstrSQL = apstrSQL & " ISNULL(金額,0) AS 売上予算,"
	'人件費
	select case agintHasuFlg
		case 0	'切上げ
			apstrSQL = apstrSQL & " ROUND(ISNULL(人件費,0) + 0.9,0,1) AS 人件費, "
		case 1	'切捨て
			apstrSQL = apstrSQL & " ROUND(ISNULL(人件費,0),0,1) AS 人件費, "
		case 2	'四捨五入
			apstrSQL = apstrSQL & " ROUND(ISNULL(人件費,0),0) AS 人件費, "
	end select
	apstrSQL = apstrSQL & " ISNULL(ｼﾌﾄ人数,0) AS ｼﾌﾄ人数,ISNULL(ｼﾌﾄ時間,0) AS ｼﾌﾄ時間 "

	apstrSQL = apstrSQL & " FROM (SELECT 年月日 AS 日付 FROM Z_年月日 WITH(NOLOCK) WHERE 年月日 BETWEEN '" & apstrDateF & "' AND '" & apstrDateT & "') TEMP_期間 "
	apstrSQL = apstrSQL & " CROSS JOIN  "
	apstrSQL = apstrSQL & " (SELECT 企業CD,店舗CD,店舗名称 FROM M_店舗 "
	apstrSQL = apstrSQL & " WHERE  EXISTS(SELECT A_日別売上予算F.店舗CD FROM A_日別売上予算F "
	'店舗条件
	if Session("PROCID") = "GER090" then
		apstrSQL = apstrSQL & "				WHERE      A_日別売上予算F.企業CD = " & aglngKigyoCd
		If InStr(aglngTenpoCd, "NOSELECT") <> 0 Then	
			apstrSQL = apstrSQL & "				AND A_日別売上予算F.店舗CD IN (" & agstrAllKigyoTenpoCd & ") "
		else
			apstrSQL = apstrSQL & "				AND A_日別売上予算F.店舗CD IN (" & aglngTenpoCd & ") "
		end if
	else
		If InStr(aglngTenpoCd, "NOSELECT") <> 0 Then	
			apstrSQL = apstrSQL & "				WHERE CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,A_日別売上予算F.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,A_日別売上予算F.店舗CD),4)) IN (" & agstrAllKigyoTenpoCd & ")"
		else
			apstrSQL = apstrSQL & "				WHERE CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,A_日別売上予算F.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,A_日別売上予算F.店舗CD),4)) IN (" & aglngTenpoCd & ")"
		end if		
	end if
	'企業条件
	if aglngKigyoCd <> 0 then
		apstrSQL = apstrSQL & "				AND A_日別売上予算F.企業CD = " & aglngKigyoCd
	end if
	apstrSQL = apstrSQL & "				AND A_日別売上予算F.売上日 >= '" & apstrDateF & "' "
	apstrSQL = apstrSQL & "				AND A_日別売上予算F.売上日 <= '" & apstrDateT & "' "
	apstrSQL = apstrSQL & "				AND A_日別売上予算F.企業CD = M_店舗.企業CD "
	apstrSQL = apstrSQL & "				AND A_日別売上予算F.店舗CD = M_店舗.店舗CD) "
	apstrSQL = apstrSQL & " OR  EXISTS(SELECT E_人員配置F.店舗CD FROM E_人員配置F "
	'店舗条件
	if Session("PROCID") = "GER090" then
		apstrSQL = apstrSQL & "				WHERE      E_人員配置F.企業CD = " & aglngKigyoCd
		If InStr(aglngTenpoCd, "NOSELECT") <> 0 Then	
			apstrSQL = apstrSQL & "				AND E_人員配置F.店舗CD IN (" & agstrAllKigyoTenpoCd & ") "
		else
			apstrSQL = apstrSQL & "				AND E_人員配置F.店舗CD IN (" & aglngTenpoCd & ") "
		end if
	else
		If InStr(aglngTenpoCd, "NOSELECT") <> 0 Then	
			apstrSQL = apstrSQL & "				WHERE CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,E_人員配置F.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,E_人員配置F.店舗CD),4)) IN (" & agstrAllKigyoTenpoCd & ")"
		else
			apstrSQL = apstrSQL & "				WHERE CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,E_人員配置F.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,E_人員配置F.店舗CD),4)) IN (" & aglngTenpoCd & ")"
		end if		
	end if
	'企業条件
	if aglngKigyoCd <> 0 then
		apstrSQL = apstrSQL & "				AND E_人員配置F.企業CD = " & aglngKigyoCd
	end if
	apstrSQL = apstrSQL & "				AND E_人員配置F.年月日 >= '" & apstrDateF & "' "
	apstrSQL = apstrSQL & "				AND E_人員配置F.年月日 <= '" & apstrDateT & "' "
	apstrSQL = apstrSQL & "				AND E_人員配置F.企業CD = M_店舗.企業CD "
	apstrSQL = apstrSQL & "				AND E_人員配置F.店舗CD = M_店舗.店舗CD) "
	apstrSQL = apstrSQL & " ) TEMP_店舗 "

	apstrSQL = apstrSQL & " LEFT JOIN A_日別売上予算F "
	apstrSQL = apstrSQL & " ON TEMP_店舗.企業CD = A_日別売上予算F.企業CD "
	apstrSQL = apstrSQL & " AND TEMP_店舗.店舗CD = A_日別売上予算F.店舗CD "
	apstrSQL = apstrSQL & " AND TEMP_期間.日付 = A_日別売上予算F.売上日 "
	apstrSQL = apstrSQL & " LEFT JOIN  "
	apstrSQL = apstrSQL & " (SELECT 企業CD,店舗CD,年月日,"
	apstrSQL = apstrSQL & " SUM(人件費) AS 人件費,COUNT(社員CD) AS ｼﾌﾄ人数,SUM(ｼﾌﾄ時間) AS ｼﾌﾄ時間 "
	'↓E_月給人件費Fに関する小手先の月給対応実装。応援の考慮はしている。
	apstrSQL = apstrSQL & " FROM (SELECT E_人員配置F.企業CD,E_人員配置F.店舗CD,E_人員配置F.社員CD,E_人員配置F.年月日,SUM(人件費)"
	apstrSQL = apstrSQL & " + ISNULL((CASE WHEN E_人員配置F.年月日 = E_月給人件費F.実績月末日 THEN E_月給人件費F.月末人件費 ELSE E_月給人件費F.日割人件費 END)"
	apstrSQL = apstrSQL & " * (CASE WHEN 当日労働時間 = 0 THEN 0 ELSE SUM(E_人員配置F.労働時間) / 当日労働時間 END), 0) AS 人件費,SUM(労働時間) AS ｼﾌﾄ時間"
	apstrSQL = apstrSQL & " FROM E_人員配置F"
	apstrSQL = apstrSQL & " LEFT JOIN E_月給人件費F ON E_月給人件費F.企業CD = E_人員配置F.企業CD AND E_月給人件費F.社員CD = E_人員配置F.社員CD AND E_月給人件費F.年月 = LEFT(E_人員配置F.年月日, 7)"
	apstrSQL = apstrSQL & " LEFT JOIN (SELECT 企業CD,社員CD,年月日,SUM(労働時間) AS 当日労働時間 FROM E_人員配置F GROUP BY 企業CD,社員CD,年月日) AS 当日配置"
	apstrSQL = apstrSQL & " ON 当日配置.企業CD = E_人員配置F.企業CD AND 当日配置.社員CD = E_人員配置F.社員CD AND 当日配置.年月日 = E_人員配置F.年月日"
	apstrSQL = apstrSQL & " GROUP BY E_人員配置F.企業CD,E_人員配置F.店舗CD,E_人員配置F.社員CD,E_人員配置F.年月日"
	apstrSQL = apstrSQL & " ,E_月給人件費F.実績月末日,E_月給人件費F.月末人件費,E_月給人件費F.日割人件費,当日配置.当日労働時間"
	apstrSQL = apstrSQL & " )WK_E_人員配置F "
	apstrSQL = apstrSQL & " GROUP BY 企業CD,店舗CD,年月日 "
	apstrSQL = apstrSQL & " )E_人員配置F "
	apstrSQL = apstrSQL & " ON TEMP_店舗.企業CD = E_人員配置F.企業CD "
	apstrSQL = apstrSQL & " AND TEMP_店舗.店舗CD = E_人員配置F.店舗CD "
	apstrSQL = apstrSQL & " AND TEMP_期間.日付 = E_人員配置F.年月日	 "
	apstrSQL = apstrSQL & xstrJoinSql
	If apblnDegugMode Then
		call csOutputLogTxt(err.number, "afMakeWk(keisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Debug",Session("PROCID"))
	End If
	
	xCnt=0	
	objConn.execute apstrSQL,xCnt

    
	if err<>0 then
		call csOutputLogTxt(err.number, "afMakeWk(keisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error",Session("PROCID"))
		call asErrorHTML(SQL_NG)
		exit function
	end if
	
	'ﾃﾞｰﾀﾍﾞｰｽｸﾛｰｽﾞ
	call cfCloseDatabase
	
	if xCnt=0 then
		call asErrorHTML(SQL_DATA_NONE)
		exit Function
	end if
		
	afMakeWk = true
	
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
'*  更新履歴　: 2001/12/19 Ver 001 版数を001とする  by にしむら
'************************************************************************
	Dim apstrMsg  'エラーメッセージ
	
	select case apintError
	case 3
		apstrMsg = "勤怠基本マスタが登録されていません"
	case SQL_DATA_NONE
		apstrMsg = "検索データはありませんでした"
	case SQL_NG,WORK_SET_ERR
		apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	case SQL_DATA_DEL
		apstrMsg = "ユーザによりデータが削除されています<br>検索をやり直してください"
	case else
		apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆
	
	'HTML作成
	%>
	<!--<body onload="frmCommand.submit();setTimeout('csClrRPTSTATUS()',3000);">-->
	<body onload="parent.fraCommand.asEnablePreviewButton();">
	<table width=100% height=100%>
	<form action="command.asp" method="post" name="frmCommand" target="command"></form>
	<tr><td align=center valign=center>
		<strong><font color="red"><%=apstrMsg%></font></strong>
	</td></tr></table>
</body>
</html>
	
<%
	' 操作監視履歴に処理終了を記録
	If CStr(apintError) <> "0" And PG_KANSHI = "ON" Then
		Call cfSrchWriteEndLog(false, agstrSystemDate)
	End If
	
end sub
%>
