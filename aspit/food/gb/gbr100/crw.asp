<%@ Language=VBScript %>
<%
'************************************************************************
'*  ファイル名　  : crw.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/10/02 Ver 001 版数を001とする  by にしむら
'*  　　　　　　　: 2004/02/04 Ver 002 人件費の従業員区分選択機能対応    by toho大森
'*  　　　　　　　: 2004/02/05 Ver 003 ボタン二重クリック防止  by toho大森
'*  　　　　	　: 2010/2/24 Ver 10.2.24 帳票SVR化対応、閉店対応 by 大庭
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
Dim agstrDateN_F				'対象期間FROM
Dim agstrDateN_T				'対象期間TO
Dim agstrDateG_F				'対象期間月度FROM
Dim agstrDateG_T				'対象期間月度TO
Dim agstrKessanD				'決算日
Dim agstrKessanM				'決算月
dim agintNendoFlg
dim agstrNendo
dim agintGetudoFlg
dim agstrGetudo

%>

<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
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
	parent.fraCommand.location.href="command.asp";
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

Dim xWork_KaisyaCd
Dim xWork_KaisyaCdL
Dim xWork_KaisyaNmL
Dim xWork_KaisyaNmR
Dim xWork_Date
Dim xWork_TenpCd
Dim xWork_TenpNm
Dim agProgcnt
Dim agProgval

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
'*  　　　　　: 2010/2/24 Ver 10.2.24 帳票SVR化対応、閉店対応 by 大庭
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub

	'帳票作成処理開始ﾒｯｾｰｼﾞ制御関数
	'call csClrRPTSTATUS()
	'帳票作成処理開始ﾒｯｾｰｼﾞ表示
	'call csSetRPTSTATUS()

	agstrSessionID	= Request("hidSessionId")	'ｾｯｼｮﾝID
	agstrUserID		= Request("hidUserId")		'ﾕｰｻﾞｰID
	agintKigyoCd	= Request("hidKigyoCd")		'企業CD
	agintTenpoKbn	= Request("hidTenpoKbn")	'店舗区分
	'agstrNengetu	= Request("Taisho_Year") & "/" & Request("Taisho_Month")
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
	
	'---ins-sta 2001/11/09 by にしむら
	'締日取得
	'if not afGetShimebi then exit sub
	'検索条件の日付ﾃﾞｰﾀ取得
	'if (afGetHiduke=false) then
	'	call asErrorHTML
	'	exit sub
	'end if
	'agstrDateF			= agstrDateG_F
	'agstrDateT			= agstrDateG_T
	'---ins-end 2001/11/09 
	'検索日付条件変更　みやぎ
	agstrDateF			= request("FromYear") & "/" &  right("00" & request("FromMonth"),2) & "/" & right("00" & request("FromDay"),2)
	agstrDateT			= request("ToYear") & "/" & right("00" & request("ToMonth"),2) & "/" & right("00" & request("ToDay"),2)
	'<従業員別>
'	if agSelSearch = "0" then
'		call afGetData1
	'<部署別>
'	else
'		call afGetData2
'	end if 
	
	
'SVF化対応----------↓↓↓
	'データベース接続
    Call cfConnectDatabase	
	
	agstrSysDate = cfSetDatetime()
	
	'操作監視履歴
	if PG_KANSHI="ON" then
		call cfSrchWriteLog(false,agstrSysDate)
	end if	
	
	'ワーク登録
	if afInsWork = false then 
		exit sub
	end if		

	'帳票表示（SVF使用）
	call afReportHTML
	
'SVR化対応----------↑↑↑

end sub
%>

<%
function afInsWork
'************************************************************************
'*  関数名　　: function afInsWork()
'*  版数　　　: 001
'*  機能概要　: SVB_勤怠一覧表_部署別にデータ作成
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新日付  : 2010/2/24 Ver 10.2.24 帳票SVR化対応、閉店対応 by 大庭
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xSqlYMD

	Dim xstrJoinSql
	Dim xstrItemKigyoCD_L
	Dim xstrItemKigyoNM_L
	Dim xstrItemKigyoNM_R
	Dim xstrItemTenpoNM	
	
	afInsWork = false
	
	ON ERROR RESUME NEXT
	
	'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_H()
	apcntStatus = 20
	call csSetPGSTATUS_Bar(1)
	'☆☆☆　Satus表示　☆☆☆☆
	
	
	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(Trim(Session("wk_ComCD")), Trim(Session("wk_BrcCD")), trim(Session("wk_ComType")), "VB_勤怠一覧表_部署別", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoNM_R _
						, xstrItemTenpoNM, False) Then
		'エラー	
		call csOutputLogTxt(err.number, "afInsWork(meisai.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error","gbr100")
		call asMsgHTML("データベースエラー(管理者に問い合わせてください)","")
		exit Function		
	End If
	
	'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
	'☆☆☆　Satus表示　☆☆☆☆

	'===========================該当データ抽出===========================
	'明細1行を1ﾚｺｰﾄﾞとするﾋﾞｭｰ「VB_勤怠一覧表_部署別」よりワーク作成
	'====================================================================

	xSql = ""
	xSql = xSql & " INSERT INTO SVB_勤怠集計表_部署 "
	xSql = xSql & " (SESSIONID "
	xSql = xSql & " ,作成日時 "
	xSql = xSql & " ,企業CD "
	xSql = xSql & " ,企業CDL "
	xSql = xSql & " ,企業名称L "
	xSql = xSql & " ,企業名称R "
	xSql = xSql & " ,店舗CD "
	xSql = xSql & " ,店舗名称 "
	xSql = xSql & " ,期間 "
	xSql = xSql & " ,年月日 "
	xSql = xSql & " ,表示年月日 "
	xSql = xSql & " ,曜日 "
	xSql = xSql & " ,人数 "
	xSql = xSql & " ,実労働時間 "
	xSql = xSql & " ,人件費 "
	xSql = xSql & " ,売上 "
	xSql = xSql & " ,構成比 "
	xSql = xSql & " ,人時売上高 "
	xSql = xSql & " ,客数 "
	xSql = xSql & " ,人時接客数 "
	xSql = xSql & " ,ﾎｰﾙ時間 "
	xSql = xSql & " ,ﾎｰﾙ人件費 "
	xSql = xSql & " ,ｷｯﾁﾝ時間 "
	xSql = xSql & " ,ｷｯﾁﾝ人件費 "
	xSql = xSql & " ,社員区分) "
	xSql = xSql & " SELECT "
	xSql = xSql & "'" & agstrSessionID  & "','" & agstrSysDate & "'"
	xSql = xSql & ",VB_勤怠一覧表_部署別.企業CD"
	xSql = xSql & "," & xstrItemKigyoCD_L & " AS 企業CDL"
	xSql = xSql & "," & xstrItemKigyoNM_L & " AS 企業名称L"
	if right(session("ProcId"),1)="2" then 
		xSql = xSql & ",case when VB_勤怠一覧表_部署別.企業CD=" & session("Wk_ComCd") & " then '' else "	 & xstrItemKigyoNM_R & " end AS 企業名称"
	else
		xSql = xSql & "," & xstrItemKigyoNM_R & " AS 企業名称R"
	end if		
	xSql = xSql & ",VB_勤怠一覧表_部署別.店舗CD," & xstrItemTenpoNM   & " AS 店舗名称"
	xSql = xSql & ",'" & mid(agstrDateF,1,4) & "年" & mid(agstrDateF,6,2) & "月" & mid(agstrDateF,9,2) & "日(" & weekdayname(weekday(agstrDateF),true) & ")～"
	xSql = xSql &  mid(agstrDateT,1,4) & "年" & mid(agstrDateT,6,2) & "月" & mid(agstrDateT,9,2) & "日(" & weekdayname(weekday(agstrDateT),true) & ")'"	
	xSql = xSql & ",年月日"
	xSql = xSql & ",right(年月日,2)"
	xSql = xSql & ",LEFT(DATENAME(WEEKDAY,年月日),1) AS 曜日"
	xSql = xSql & ",人数"
	xSql = xSql & ",FLOOR(実労働時間 * 100) / 100 AS 実労働時間" '少数第3位を切捨
	xSql = xSql & ",人件費 AS 人件費"                            'レポート側で端数処理（合計値に影響のため）
	xSql = xSql & ",売上"
	xSql = xSql & ",CASE WHEN 売上 = 0 THEN NULL ELSE "          '構成比(人件費/売上*100) 少数第2位を四捨五入
	xSql = xSql & " ROUND(人件費 / 売上 * 100 * 10,0) / 10 END AS 構成比"	
	xSql = xSql & ",CASE WHEN 実労働時間 = 0 THEN NULL ELSE "    '人時売上高(売上/実労働時間) 少数第4位を四捨五入
	xSql = xSql & " ROUND((売上 / 実労働時間 * 1000),0) / 1000 END AS 人時売上高"
	xSql = xSql & ",客数"
	xSql = xSql & ",CASE WHEN 実労働時間 = 0 THEN NULL ELSE "    '人時接客数(客数/実労働時間) 少数第4位を四捨五入
	xSql = xSql & " ROUND((客数 / 実労働時間 * 1000),0) / 1000 END AS 人時接客数"
	select case agintJyugyoKbn
	case "0"	'全て
		xSql = xSql & ",FLOOR(ﾎｰﾙ時間 * 100) / 100 as ﾎｰﾙ時間"
		xSql = xSql & ",ﾎｰﾙ人件費 as ﾎｰﾙ人件費"
		xSql = xSql & ",FLOOR(ｷｯﾁﾝ時間 * 100) / 100 as ｷｯﾁﾝ時間"
		xSql = xSql & ",ｷｯﾁﾝ人件費 as ｷｯﾁﾝ人件費"
	case "1"	'社員
		xSql = xSql & ",FLOOR(社員ﾎｰﾙ時間 * 100) / 100 as ﾎｰﾙ時間"
		xSql = xSql & ",社員ﾎｰﾙ人件費 as ﾎｰﾙ人件費"
		xSql = xSql & ",FLOOR(社員ｷｯﾁﾝ時間 * 100) / 100 as ｷｯﾁﾝ時間"
		xSql = xSql & ",社員ｷｯﾁﾝ人件費 as ｷｯﾁﾝ人件費"
	case "2"	'PA
		xSql = xSql & ",FLOOR(PAﾎｰﾙ時間 * 100) / 100 as ﾎｰﾙ時間"
		xSql = xSql & ",PAﾎｰﾙ人件費 as ﾎｰﾙ人件費"
		xSql = xSql & ",FLOOR(PAｷｯﾁﾝ時間 * 100) / 100 as ｷｯﾁﾝ時間"
		xSql = xSql & ",PAｷｯﾁﾝ人件費 as ｷｯﾁﾝ人件費"
	end select 
	xSql = xSql & "," & agintJyugyoKbn & " as 社員区分 "
	xSql = xSql & " from VB_勤怠一覧表_部署別"
	xSql = xSql & xstrJoinSql
	
	xSql = xSql & " WHERE VB_勤怠一覧表_部署別.企業CD = " & agintKigyoCd 
	'店舗指定時
	if (agstrSelTenpo <> "0") then
		xSql = xSql & " AND VB_勤怠一覧表_部署別.店舗CD IN (" & agstrSelTenpo & ")"
	end if 
	xSql = xSql & " AND 年月日 >= '" & agstrDateF & "'"

	xSql = xSql & " AND 年月日 <= '" & agstrDateT & "'"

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
	call csSetPGSTATUS_Bar(1)
	agProgcnt = 0
	agProgval = 0
	'☆☆☆　Satus表示　☆☆☆☆
	
	
	'--------------------------------------------------------------------
	'②対象日付の空行作成
	'--------------------------------------------------------------------
	'ワーク抽出
	xStr = "SELECT * ,isnull(convert(varchar,企業CDL),'null') as 企業CDL2 FROM SVB_勤怠集計表_部署 "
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
    xWork_Date = agstrDateF
 
    do until objRs.EOF
        
        '店舗ブレイク
        if cstr(xWork_KaisyaCd) <> cstr(objRs("企業CD")) or cstr(xWork_TenpCd) <> cstr(objRs("店舗CD")) then
        
			do until format(xWork_Date,"yyyymmdd") > format(agstrDateT,"yyyymmdd")
			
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
			xWork_Date = agstrDateF
			xSqlYMD=""
			
		end if
			
		'日付ブレイク
		do until format(xWork_Date,"yyyymmdd") = format(objRs("年月日"),"yyyymmdd")	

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

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆	

	afInsWork = true
	
end function
%>


<%
function afInsWork_Karagyo_All(vSqlYmd)
'************************************************************************
'*  関数名　　: afInsWork_Karagyo_All
'*  版数　　　: 001
'*  機能概要　: ワーク作成（空行）　
'*  引数　　　: 無し
'*  戻り値　　: True:成功,False:失敗
'*  備考　　　:
'*  更新日付  : 2010/2/24 Ver 10.2.24 帳票SVR化対応、閉店対応 by 大庭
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
'*  更新日付  : 2010/2/24 Ver 10.2.24 帳票SVR化対応、閉店対応 by 大庭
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
	xSql = xSql & " ORDER BY 企業CD,店舗CD,年月日"	
	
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
	xobjSvf.pLayoutFileName = "gbro100.xml"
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
sub afGetData1()
'************************************************************************
'*  関数名　　: sub afGetData1()
'*  版数　　　: 001
'*  機能概要　: 勤怠集計表(従業員別)
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 大谷
'************************************************************************

	'検索データの取得
	select case cfMkArraySearchData(agstrSQL,agvalTblCnt,agvalTblData,True)
	case SQL_NG
	'エラー
		call asMsgHTML("データベースエラー(管理者に問い合わせてください)","")
	case SQL_DATA_NONE
	'検索データ無し
		call asMsgHTML("検索データはありませんでした","")
	case SQL_SUCCESS
	'検索データあり
		call afOpenRpt1
	end select

end sub
%>

<%
sub afGetData2
'************************************************************************
'*  関数名　　: sub afGetData2()
'*  版数　　　: 001
'*  機能概要　: M_店舗、M_B_日別実働時間、M_部署よりデータ抽出
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/10/03 Ver 001 版数を001とする  by にしむら
'*  　　　　　: 2004/02/04 Ver 002 人件費の従業員区分選択機能対応    by toho大森
'************************************************************************
	
	'===========================該当データ抽出============================
	'明細1行を1ﾚｺｰﾄﾞとするﾋﾞｭｰ「VB_勤怠一覧表_部署別」を作成
	'該当年月のﾚｺｰﾄﾞがあれば抽出し、年月9999/99のﾚｺｰﾄﾞ(KeyBreak用)も一緒に抽出する
	'====================================================================
	
	'＜該当年月ﾃﾞｰﾀ＞
	'人件費の従業員区分選択機能対応 → 追加
'	agstrSQL = "SELECT * FROM vb_勤怠一覧表_部署別"
	agstrSQL = "SELECT 店舗名称,企業CD,店舗CD,年月日,人数,実労働時間,人件費, "
	'従業員区分
	select case agintJyugyoKbn
	case "0"	'全て
		agstrSQL = agstrSQL & "ﾎｰﾙ時間,ﾎｰﾙ人件費,ｷｯﾁﾝ時間,ｷｯﾁﾝ人件費, "
	case "1"	'社員
		agstrSQL = agstrSQL & "社員ﾎｰﾙ時間 AS ﾎｰﾙ時間,社員ﾎｰﾙ人件費 AS ﾎｰﾙ人件費, "
		agstrSQL = agstrSQL & "社員ｷｯﾁﾝ時間 AS ｷｯﾁﾝ時間,社員ｷｯﾁﾝ人件費 AS ｷｯﾁﾝ人件費, "
	case "2"	'PA
		agstrSQL = agstrSQL & "PAﾎｰﾙ時間 AS ﾎｰﾙ時間,PAﾎｰﾙ人件費 AS ﾎｰﾙ人件費, "
		agstrSQL = agstrSQL & "PAｷｯﾁﾝ時間 AS ｷｯﾁﾝ時間,PAｷｯﾁﾝ人件費 AS ｷｯﾁﾝ人件費, "
	end select 
	agstrSQL = agstrSQL & "売上,客数 "
	agstrSQL = agstrSQL & "FROM vb_勤怠一覧表_部署別 "
	'ここまで

	agstrSQL = agstrSQL & " WHERE 企業CD = " & agintKigyoCd 
	'店舗指定時
	if (agstrSelTenpo <> "0") then
		agstrSQL = agstrSQL & " AND 店舗CD IN (" & agstrSelTenpo & ")"
	end if 
	agstrSQL = agstrSQL & " AND 年月日 >= '" & agstrDateF & "'"

	'02/09/10 コメント miyagi
	'if agstrSysDate < agstrDateT then
	'	agstrSQL = agstrSQL & " AND 年月日 <= '" & agstrSysDate & "'"
	'else
		agstrSQL = agstrSQL & " AND 年月日 <= '" & agstrDateT & "'"
	'end if 

	'＜9999年99月ﾃﾞｰﾀ＞
	'食事対応版--コメント 02/09/10
	'agstrSQL = agstrSQL & " UNION SELECT 店舗名称,企業CD,店舗CD,'9999/99/99',0,0,0,0,0,0,0,0,0,0,0,0,0"
	agstrSQL = agstrSQL & " UNION SELECT 店舗名称,企業CD,店舗CD,'9999/99/99',0,0,0,0,0,0,0,0,0"
	agstrSQL = agstrSQL & " FROM vb_勤怠一覧表_部署別"
	
	agstrSQL = agstrSQL & " WHERE 企業CD = " & agintKigyoCd 
	'店舗指定時
	if (agstrSelTenpo <> "0") then
		agstrSQL = agstrSQL & " AND 店舗CD IN (" & agstrSelTenpo & ")"
	end if 
	agstrSQL = agstrSQL & " AND 年月日 >= '" & agstrDateF & "'"
	'02/09/10 コメント miyagi
	'if agstrSysDate < agstrDateT then
	'	agstrSQL = agstrSQL & " AND 年月日 <= '" & agstrSysDate & "'"
	'else
		agstrSQL = agstrSQL & " AND 年月日 <= '" & agstrDateT & "'"
	'end if 
	agstrSQL = agstrSQL & " ORDER BY 企業CD,店舗CD,年月日"

'	Response.Write agstrSQL

	'===========================検索データの取得===========================
	select case cfMkArraySearchData(agstrSQL,agvalTblCnt,agvalTblData,True)
	case SQL_NG
	'エラー
		call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
	case SQL_DATA_NONE
	'検索データ無し
		call asMsgHTML("検索データはありませんでした","")
	case SQL_SUCCESS
	'検索データあり
		call afOpenRpt2
	end select

end sub
%>

<%
sub afOpenRpt1()
'************************************************************************
'*  関数名　　: sub afOpenRpt1() 
'*  版数　　　: 001
'*  機能概要　: レポート表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/09 Ver 001 版数を001とする  by 大谷
'************************************************************************
	
end sub

%>
<%
sub afOpenRpt2()
'************************************************************************
'*  関数名　　: sub afOpenRpt2() 
'*  版数　　　: 001
'*  機能概要　: レポート表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/03 Ver 001 版数を001とする  by にしむら
'*  　　　　　: 2004/02/04 Ver 002 人件費の従業員区分選択機能対応    by toho大森
'************************************************************************

	'①データベース接続
	call cfConnectDatabase
	
	'②レポート表示
	'ｱｸﾃｨﾌﾞﾚﾎﾟｰﾄ作成
	'★★★★ここから★★★★★
	
	Set rptServer = CreateObject(AR_GBR100 & ".ReportServer")
	
	rptServer.rptConnectString = DB_CONNECTSTRING_ARPT

	rptServer.Report = cint(RPT_GBR100)

	rptServer.EnhancedLogging=False
	rptServer.RptPath = RPT_OUTPUT_PATH
		
	rptServer.SQL = agstrSQL

	'ﾊﾟﾗﾒｰﾀ指定(ﾍﾟｰｼﾞ・日付・時間・企業CD・企業名・年月)
	rptServer.PagePtn = Request("hidPage")
	rptServer.DatePtn = Request("hidDate")
	rptServer.timePtn = Request("hidTime")

	rptServer.gbr100_KigyoCd = agintKigyoCd
	rptServer.gbr100_KigyoNm = Session("wk_ComName")
	rptServer.gbr100_Nengetu = left(agstrDateF,4) & "年" & mid(agstrDateF,6,2) & "月" & right(agstrDateF,2) & "日(" & weekdayname(weekday(agstrDateF),true) & ") ～ " & _
			left(agstrDateT,4) & "年" & mid(agstrDateT,6,2) & "月" & right(agstrDateT,2) & "日(" & weekdayname(weekday(agstrDateT),true) & ")"
	rptServer.gbr100_Staday = agstrDateF
	rptServer.gbr100_Endday = agstrDateT

	'人件費分計対応 → 追加
	rptServer.gbr100_Break = agintBreakKbn		'店舗ブレーク切替フラグ
	rptServer.gbr100_Jyugyoin = agintJyugyoKbn	'従業員区分(0:全て 1:社員 2:PA)

	'レポートを作成します。
	bRunSuccess = rptServer.RunReport()

	fName = rptServer.FileName
				
	If  bRunSuccess  Then ' 成功
%>
		<body OnLoad="CommandRedrawOK();"></body>
<%
		'ActiveX Controlのコードを作成します。
		Call SendActiveXHTML(false,"parent.fraCommand.afPreview();")
			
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
function afGetShimebi()
'************************************************************************
'*  関数名　　: function afGetShimebi() 
'*  版数　　　: 001
'*  機能概要　: 締め日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/03 Ver 001 版数を001とする  by にしむら
'************************************************************************
Dim apstrSql
Dim apintRecCnt

	afGetShimebi = false
	
	agstrSysDate = left(cfSetDatetime(),10) 'ｼｽﾃﾑ日付	
	
	'店舗マスタからデータ取得
	apstrSql = "SELECT 締日,月度ﾌﾗｸﾞ,金額計算端数 " _
			 & "FROM M_勤怠基本 " _
			 & "WHERE 企業CD = " & agintKigyoCd & ""
			 
	select case cfMkArraySearchData(apstrSql,apintRecCnt,agstrShimebi,True)
	case SQL_NG
	'エラー
		call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
		exit function
		
	case SQL_DATA_NONE
	'検索データ無し
		call asMsgHTML("締日が設定されていません","")
		exit function
		
	case SQL_SUCCESS
		if (agstrShimebi(0,0)="0") or isnull(agstrShimebi(0,0)) then
			call asMsgHTML("締日が設定されていません","")
			exit function
		end if
	end select

	'端数処理
	aglngHasu = agstrShimebi(2,0)

	call csGetGetudoDate(agstrNengetu,agstrShimebi(0,0),agstrShimebi(1,0),agstrDateF,agstrDateT)
	
	afGetShimebi = true
	
End function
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
'☆☆☆　Satus表示　☆☆☆☆
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆		
	
	%>
	<!--<body onload="setTimeout('csClrRPTSTATUS()',3000)">-->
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

<%
function afGetHiduke()
'************************************************************************
'*  関数名　　: function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/11/09 Ver 001 版数を001とする  by にしむら
'************************************************************************
	Dim apstrSql				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
    dim i
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)
	
	'決算月・決算日を抽出
	apstrSql = " SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業" & _
			   " WHERE 企業CD=" & agintKigyoCd

	Select Case cfMkArraySearchData(apstrSql,apintKensu,apstrData,true)
	case SQL_NG
	'ｴﾗｰ
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 3
		exit function
	case SQL_SUCCESS
	end select
		
	'決算日を求める
	agstrKessanD = right("00" & apstrData(1,0),2) '決算日
	agstrKessanM = right("00" & apstrData(0,0),2) '決算月
	agintNendoFlg = apstrData(2,0)	'年度ﾌﾗｸﾞ
	agintGetudoFlg = apstrData(3,0)	'月度ﾌﾗｸﾞ

'	'月度を検索
'	agstrGetudo=cfChangeNengetudo(agstrSysDate,agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg)
'	'年度を検索
'	agstrNendo= left(agstrGetudo,4)
'	call csChangeNendo(left(agstrGetudo,4),right("00" & agstrKessanM,2),right("00" & agstrKessanD,2),agintNendoFlg,agintGetudoFlg,agstrDateN_F,agstrDateN_T)
	
	'指定された年月度の日付の範囲を取得
'	call csChangeGetudo(agstrNengetu,right("00" & agstrKessanM,2),right("00" & agstrKessanD,2),agintNendoFlg,agintGetudoFlg,agstrDateG_F,agstrDateG_T)

'----------------------------------------------S------------------------------------------------------
'BYはやしだ

	call csGetGetudoDate(agstrNengetu,agstrKessanD,agintGetudoFlg,agstrDateG_F,agstrDateG_T)

'----------------------------------------------E------------------------------------------------------

	afGetHiduke = true

End function
%>