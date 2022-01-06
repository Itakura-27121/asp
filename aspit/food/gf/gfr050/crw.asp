<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名	: default.asp
'*  機能概要		: 初期画面を表示
'*  備考			:
'*  更新履歴　　　　: 2001/12/19 Ver 001 版数を001とする  by 田代
'*  　　　　　　　　: 2009/07/22 Rev 9.7.22 FCｼﾞｰ・ｻﾞｰ対応 by 大庭
'*  　　　　　　　　: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#include FILE="../../common/CfxIE.inc"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GF_StyleSheet %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//二重クリック防止
function CommandReadrawOK(){
    parent.fraCommand.imgPreview.removeAttribute("disabled");
	parent.fraCommand.imgPreview.src="../images/preview.gif";

}

-->
</script>
</head>

<%
    Response.Buffer = true 

'共通
    Dim rptServer
    Dim fName
    Dim bRunSuccess
    Dim bHeaderAdded
    Dim iWhichRpt

    Dim aglngKigyoCd                '企業コード
    Dim agstrTaisyoubiFrom          '対象日付(From)
    Dim agstrTaisyoubiTo            '対象日付(To)
    Dim aglngKamokuCd               '科目コード
    Dim aglngTenpoCd                '店舗コード
    
	Dim agstrSessionID				'ｾｯｼｮﾝID
    Dim agTaisyobi_F				'対象日付(yyyy年mm月dd日)
    Dim agTaisyobi_T				'対象日付(yyyy年mm月dd日)
    Dim agstrDateTime
	Dim agstrUserID					'ﾕｰｻﾞｰID
	Dim agintTenpoKbn				'店舗区分（0：店舗 1:本部）
	Dim agintLogonKigyoCd			'ﾛｸﾞｵﾝ企業
	Dim apintError
    
	Call asMain
%>

<%
Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/19 Ver 001 版数を001とする  by 田代
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'帳票作成処理開始ﾒｯｾｰｼﾞ制御関数
	'Call csClrRPTSTATUS()
	'帳票作成処理開始ﾒｯｾｰｼﾞ表示
	'Call csSetRPTSTATUS()
	
	'現在日時
	agstrDateTime  = cfSetDatetime
	
	' 操作監視履歴に開始を記録
	if PG_KANSHI = "ON" then
		Call cfSrchWriteLog(true, agstrDateTime)
	end If
	
	'☆☆☆　Satus表示　☆☆☆☆
	apcntStatus = 20
	Call csSetPGSTATUS_H()
	Call csSetPGSTATUS_Bar(2)
	'☆☆☆　Satus表示　☆☆☆☆
	
	'情報取得
	Call asGetParams
	
	Call csSetPGSTATUS_Bar(3)
	
	'存在チェック
	if Not afChkExist then
		Call asErrorHTML(SQL_DATA_NONE)
		Exit Sub
	End If
	
	Call csSetPGSTATUS_Bar(3)
	
	'ワークテーブルにデータ登録
	If Not afCreateWkData Then
		Exit Sub
	End If
	
	Call csSetPGSTATUS_Bar(3)
	
	'帳票作成
	Call asCrtReport

end sub

Sub asGetParams()
'************************************************************************
'*  関数名　　: Sub asGetParams() 
'*  版数　　　: 001
'*  機能概要　: パラメータ情報の取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/19 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim apstrWork       'ワーク

    '企業コード
    aglngKigyoCd = Session("wk_ComCD")
    'ﾛｸﾞｲﾝ企業CD
    agintLogonKigyoCd = Session("wk_ComCD")
    'ﾛｸﾞｲﾝﾕｰｻﾞID
    agstrUserID = Session("LogonID")
    '対象日付(From)
    agstrTaisyoubiFrom = Request("selYearFrom") & "/" & Request("selMonthFrom") & "/" & Request("selDayFrom")
    agTaisyobi_F = Format(agstrTaisyoubiFrom,"yyyy年mm月dd日") & "(" & Format(agstrTaisyoubiFrom,"aaa") & ")"
    '対象日付(To)
    agstrTaisyoubiTo = Request("selYearTo") & "/" & Request("selMonthTo") & "/" & Request("selDayTo")
    agTaisyobi_T = Format(agstrTaisyoubiTo,"yyyy年mm月dd日") & "(" & Format(agstrTaisyoubiTo,"aaa") & ")"
    '科目コード
    aglngKamokuCd = Request("selKamoku")
    '店舗コード
    apstrWork = Request("selTenpo")
    if trim(apstrWork) = "" then
		apstrWork = "NOSELECT"
    end if
    aglngTenpoCd =  split(cstr(apstrWork),",",-1,1)
    
    '☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(2)
	'☆☆☆　Satus表示　☆☆☆☆
end sub

function afChkExist()
'************************************************************************
'*  関数名　　: function afChkExist() 
'*  版数　　　: 001
'*  機能概要　: SQL文の作成
'*  引数　　　: apintFlg:0=存在チェック,1=データ取得
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/19 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim apstrSQL        'SQL
    Dim apstrResutl     '戻り値            

    afChkExist = false  

	'SQL文作成
	apstrSQL = afCrtSQL(0)

    select case cfGetSearchData(apstrSQL,apstrResutl,true)
    case SQL_SUCCESS
        if apstrResutl = 0 then
		    Call asErrorHTML(SQL_DATA_NONE)
            exit function
        end if
    case SQL_DATA_NONE
		Call asErrorHTML(SQL_DATA_NONE)
        exit function
    case SQL_NG
		Call asErrorHTML(SQL_NG)
		Call csOutputLogTxt(err.number, "afChkExist(crw.asp):" & err.Description & "【SQL】" & apstrSQL, "Error",SESSION("PROCID"))
        exit function
    end select
    
    '☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(2)
	'☆☆☆　Satus表示　☆☆☆☆
    
    afChkExist = true
    
end function

Function afCreateWkData()
'************************************************************************
'*  関数名　　: Function afCreateWkData() 
'*  版数　　　: 001
'*  機能概要　: ワークテーブル作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/04/16 Ver 001 版数を001とする by oisi
'************************************************************************
	Dim apstrSql
	
	afCreateWkData = False
	
	'DB接続
	If Not(cfConnectDatabase) Then
		Call csOutputLogTxt(err.number, "asMain(crw.asp):DB接続ｴﾗｰ", "Error", SESSION("PROCID"))
		Call asErrorHTML(90)
		Exit Function
	End If
		
	'SQL文作成
	apstrSQL = afCrtSQL(1)
	If Not cfExecSql(apstrSQL) Then
		Call csOutputLogTxt(err.number, "asMain(crw.asp):ﾜｰｸ作成ｴﾗｰ", "Error", SESSION("PROCID"))
		Call asErrorHTML(90)
		Exit Function
	End If
		
	'企業CDL、企業名称L、企業名称R更新
	If Not afUpdateWorkDataDisplayName Then
		Call csOutputLogTxt(err.number, "asMain(crw.asp):ﾜｰｸ作成ｴﾗｰ", "Error", SESSION("PROCID"))
		Call asErrorHTML(90)
		Exit Function
	End If
		
	'DB切断
	Call cfCloseDatabase
	
	afCreateWkData = True
		
End Function

Function afUpdateWorkDataDisplayName()
'************************************************************************
'*  関数名		: afUpdateWorkDataDisplayName() 
'*  版数		: 001
'*  機能概要	: ワークデータの表示企業/店舗名を更新
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		:
'*				: 2010/03/23 Rev10.4.16 SVF対応 by oisi
'************************************************************************
	Dim xSqlCommon
	Dim xSql
	Dim xstrJoinSql
	Dim xstrItemKigyoCD_L
	Dim xstrItemKigyoNM_L
	Dim xstrItemKigyoDisp_R
	Dim xstrItemTenpoNM

'On Error Resume Next
	
    afUpdateWorkDataDisplayName = False
    
	'帳票表示設定を取得
	If Not cfGetRptDispConf(agintLogonKigyoCd, Session("wk_BrcCd"), Session("wk_ComType"), "SVF_経費実績表", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'エラー
		Call csOutputLogTxt(err.number, "afUpdateWorkDataDisplayName(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error",SESSION("PROCID"))
		apintError = 99
		Exit Function
	End If
	
	xSql = ""
	xSql = xSql & "UPDATE SVF_経費実績表"
	xSql = xSql & "   SET 企業CDL   = IsNull(" & xstrItemKigyoCD_L & ", 0)"
	xSql = xSql & "     , 企業名称L = " & xstrItemKigyoNM_L
	xSql = xSql & "     , 店舗名称  = " & xstrItemTenpoNM
	xSql = xSql & "     , 企業名称R = " & xstrItemKigyoDisp_R
	xSql = xSql & "  FROM SVF_経費実績表"
	xSql = xSql & xstrJoinSql
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & agstrDateTime & "'"
	'SQL実行
	objconn.execute xSql
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afUpdateWorkDataDisplayName(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		apintError = 99
		Exit Function
	End If
	
	'正常終了
	afUpdateWorkDataDisplayName = True
End Function

Sub asCrtReport()
'************************************************************************
'*  関数名　　: Sub asCrtReport() 
'*  版数　　　: 001
'*  機能概要　: レポートの作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/19 Ver 001 版数を001とする  by 田代
'*          　: 2009/04/28 Rev 9.4.28 帳票の企業名をM_企業の企業略称に変更 by 鈴木
'*  更新履歴　: 2009/07/22 Rev 9.7.22 FCｼﾞｰ・ｻﾞｰ対応 by 大庭
'************************************************************************
	Dim xobjSvf		'帳票エンジン
    Dim apstrSQL                'SQL 
	
	'SQL文作成
	apstrSQL = "SELECT *"
	apstrSQL = apstrSQL & ",CASE WHEN 企業CD = " & aglngKigyoCd & " THEN 0 ELSE 企業CD END SORT企業CD"
	apstrSQL = apstrSQL & " FROM SVF_経費実績表"
	apstrSQL = apstrSQL & " WHERE SESSIONID = '" & Session.SessionID & "'"
	apstrSQL = apstrSQL & " AND 作成日時  = '" & agstrDateTime & "'"
	apstrSQL = apstrSQL & " ORDER BY SORT企業CD,店舗CD"
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "gfr050.xml"
	'データ抽出SQL
	xobjSvf.pSql = apstrSQL
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing

	
%> 
	<script language="javascript">
	<!--//２重クリック防止
		CommandReadrawOK();
	//-->
	</script>
<%					
				
	if bRunSuccess then ' 成功
	
		Call SendActiveXHTML_PDF(False, "parent.fraCommand.afPreview();")
		
		' 操作監視履歴終了を出力
		Call cfSrchWriteEndLog(true, agstrDateTime)

	else '<!-- rptServer.RunReport() 失敗 -->
		Call SendRunReportError()
	end if

	Call CloseAndCleanup()

end sub

function afCrtSQL(apintFlg)
'************************************************************************
'*  関数名　　: function afCrtSQL() 
'*  版数　　　: 001
'*  機能概要　: SQL文の作成
'*  引数　　　: apintFlg:0=存在チェック,1=データ取得
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/19 Ver 001 版数を001とする  by 田代
'*  更新履歴　: 2009/07/22 Rev 9.7.22 FCｼﾞｰ・ｻﾞｰ対応 by 大庭
'************************************************************************
    Dim xSql    'SQL文
    Dim xIdx    'ループカウンタ
    Dim xWhere
    Dim xProcId
   
   xProcId = Right(SESSION("PROCID"),1)
   
    'WHERE文の生成    
    xWhere="F_経費実績F.年月日 BETWEEN '" & agstrTaisyoubiFrom & "' AND '" & agstrTaisyoubiTo & "'"
    
    '★科目CD
    if aglngKamokuCd <> "NOSELECT" then
        xWhere = xWhere & " AND F_経費実績F.科目CD=" & aglngKamokuCd
    end if
    
    '★企業CD
    Select Case xProcId
    Case "0"
		'通常版→自企業で絞込み
		xWhere = xWhere & " AND F_経費実績F.企業CD=" & aglngKigyoCd
    Case "1","2"
		'FCジー､ザー版→選択企業にて絞込み
		if trim(Request("selKigyo"))<>"-99" then
			if trim(Request("selKigyo"))="0" then
				xWhere = xWhere & " AND F_経費実績F.企業CD=" & aglngKigyoCd   '自企業
			else
				xWhere = xWhere & " AND F_経費実績F.企業CD=" & trim(Request("selKigyo"))
			end if
		end if
    Case "3"
		'SVR
		
    End Select
        
    '★店舗CD    
    if aglngTenpoCd(0) <> "NOSELECT" then
		'条件有り→選択店舗CDにて絞込み
		Select Case xProcId
		Case "0"
			xWhere = xWhere & " AND F_経費実績F.店舗CD IN (" & join(aglngTenpoCd,",") & ")"
		Case "1","2"
			xWhere = xWhere & " AND case when F_経費実績F.企業CD = " & aglngKigyoCd 
			xWhere = xWhere & "     then '00000000' else right('000000'+convert(varchar,F_経費実績F.企業CD),8) end "			
			xWhere = xWhere & "     +right('000'+convert(varchar,F_経費実績F.店舗CD),4) "
			xWhere = xWhere & "     IN (" 
			for xIdx= 0 to ubound(aglngTenpoCd)
				if  xIdx<> 0 then
					xWhere = xWhere & ","
				end if
				xWhere = xWhere & "'" & trim(aglngTenpoCd(xIdx)) & "'"
			next
			xWhere = xWhere & ")"
		Case "3"
			xWhere = xWhere & " AND right('000000'+convert(varchar,F_経費実績F.企業CD),8) "			
			xWhere = xWhere & "     +right('000'+convert(varchar,F_経費実績F.店舗CD),4) "
			xWhere = xWhere & "     IN (" 
			for xIdx= 0 to ubound(aglngTenpoCd)
				if  xIdx<> 0 then
					xWhere = xWhere & ","
				end if
				xWhere = xWhere & "'" & trim(aglngTenpoCd(xIdx)) & "'"
			next
			xWhere = xWhere & ")"
		Case Else
			Exit Function
		End Select
		
	else
		'選択なし→FCジー､ザー版の場合、ﾛｸﾞｲﾝ企業に紐づく全店で絞込み
		If xProcId = "0" Then
			xWhere = xWhere & " AND M_店舗.店舗区分=0"
		Else
			xWhere = xWhere & " AND right('000000'+convert(varchar,F_経費実績F.企業CD),8)+right('000'+convert(varchar,F_経費実績F.店舗CD),4) IN ("
			xWhere = xWhere & " select right('000000'+convert(varchar,M_店舗.企業CD),8)+right('000000'+convert(varchar,M_店舗.店舗CD),4)"
			Select Case xProcId
			Case "1"
				xWhere = xWhere & " from M_店舗 where M_店舗.FCｵｰﾅｰ企業CD=" & aglngKigyoCd & " AND M_店舗.店舗区分=0)"
			Case "2"
				xWhere = xWhere & " from M_店舗 where (M_店舗.企業CD=" & aglngKigyoCd & " or M_店舗.FCｻﾞｰ企業CD=" & aglngKigyoCd & ") AND M_店舗.店舗区分=0)"
			Case "3"
				xWhere = xWhere & " from M_店舗,M_SVR担当店舗"
				xWhere = xWhere & " where M_店舗.企業CD = M_SVR担当店舗.企業CD"
				xWhere = xWhere & " and M_店舗.店舗CD = M_SVR担当店舗.店舗CD"
				xWhere = xWhere & " and M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD = '" & aglngKigyoCd & "'"
				xWhere = xWhere & " and M_SVR担当店舗.ﾛｸﾞｲﾝﾕｰｻﾞID = '" & agstrUserId & "'"
				xWhere = xWhere & " and 店舗区分=0)"
			Case Else
				Exit Function
			End Select
		End If
    end if
    
    if apintFlg = 0 then
    '存在チェック
        xSql = "SELECT COUNT(F_経費実績F.店舗CD)"
        xSql = xSql & " FROM F_経費実績F"
        xSql = xSql & " INNER JOIN M_店舗 ON F_経費実績F.企業CD=M_店舗.企業CD"
        xSql = xSql & " AND F_経費実績F.店舗CD=M_店舗.店舗CD"
        xSql = xSql & " INNER JOIN M_科目 ON F_経費実績F.企業CD=M_科目.企業CD"
        xSql = xSql & " AND F_経費実績F.科目CD=M_科目.科目CD"
        xSql = xSql & " WHERE " & xWhere
    else
		'データ取得
		xSql = "INSERT INTO SVF_経費実績表"
		xSql = xSql & "("
		xSql = xSql & " SESSIONID"
		xSql = xSql & ",作成日時"
		xSql = xSql & ",企業CD"
		xSql = xSql & ",企業CDL"
		xSql = xSql & ",企業名称L"
		xSql = xSql & ",企業名称R"
		xSql = xSql & ",店舗CD"
		xSql = xSql & ",店舗名称"
		xSql = xSql & ",対象日"
		xSql = xSql & ",年月日"
		xSql = xSql & ",科目CD"
		xSql = xSql & ",科目名称"
		xSql = xSql & ",補助科目CD"
		xSql = xSql & ",補助科目名称"
		xSql = xSql & ",実績金額"
		xSql = xSql & ")"
		
		xSql = xSql & " SELECT"
		xSql = xSql & " '" & Session.SessionID & "' as SESSIONID"
		xSql = xSql & ",'" & agstrDateTime & "' as 作成日時"
		xSql = xSql & ",F_経費実績F.企業CD"
		xSql = xSql & ",0 as 企業CDL,'' as 企業名称L,'' as 企業名称R"
		xSql = xSql & ",F_経費実績F.店舗CD,M_店舗.店舗名称"
		xSql = xSql & ",'" & agTaisyobi_F & "～" & agTaisyobi_T & "' as 対象日"
		xSql = xSql & ",F_経費実績F.年月日"
		xSql = xSql & ",F_経費実績F.科目CD,M_科目.科目名称"
		xSql = xSql & ",F_経費実績F.補助科目CD,M_補助科目.補助科目名称"
		xSql = xSql & ",F_経費実績F.実績金額"
		'xSql = xSql & ",M_補助科目2.科目CD as 存在区分"
		'xSql = xSql & ",case when F_経費実績F.企業CD = " & aglngKigyoCd & " then 0 else F_経費実績F.企業CD end SORT企業CD"
		'xSql = xSql & ",'" & SESSION("PROCID") & "' as PROCID"
		'xSql = xSql & ",right('0000000'+convert(varchar,F_経費実績F.企業CD),8) + right('000'+convert(varchar,F_経費実績F.店舗CD),4) as 改頁店舗CD"
		xSql = xSql & " FROM F_経費実績F"
		xSql = xSql & " INNER JOIN M_店舗 ON F_経費実績F.企業CD=M_店舗.企業CD"
		xSql = xSql & " AND F_経費実績F.店舗CD=M_店舗.店舗CD"
		xSql = xSql & " INNER JOIN M_科目 ON F_経費実績F.企業CD=M_科目.企業CD"
		xSql = xSql & " AND F_経費実績F.科目CD=M_科目.科目CD"
		xSql = xSql & " LEFT JOIN M_補助科目 ON F_経費実績F.企業CD=M_補助科目.企業CD"
		xSql = xSql & " AND F_経費実績F.科目CD=M_補助科目.科目CD"
		xSql = xSql & " AND F_経費実績F.補助科目CD=M_補助科目.補助科目CD"
		'xSql = xSql & " LEFT JOIN (SELECT 企業CD,科目CD FROM M_補助科目"
		'xSql = xSql & " GROUP BY 企業CD,科目CD) AS M_補助科目2"
		'xSql = xSql & " ON F_経費実績F.企業CD=M_補助科目2.企業CD"
		'xSql = xSql & " AND F_経費実績F.科目CD=M_補助科目2.科目CD"
		xSql = xSql & " INNER JOIN M_企業 ON F_経費実績F.企業CD=M_企業.企業CD"   
		xSql = xSql & " WHERE " & xWhere
		xSql = xSql & " ORDER BY F_経費実績F.店舗CD,F_経費実績F.年月日"
		xSql = xSql & ",F_経費実績F.科目CD,F_経費実績F.補助科目CD"
    end if
		
	afCrtSQL = xSql
    
end function

Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: apintError
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/19 Ver 001 版数を001とする  by 田代
'************************************************************************
	Dim apstrMsg  'エラーメッセージ
	
	'エラー分別
	select case apintError
	Case 1
		apstrMsg = "検索データはありませんでした"
	Case SQL_DATA_NONE
		apstrMsg = "検索データはありませんでした"
	Case SQL_NG
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	Case SQL_DATA_DEL
		apstrMsg = "ユーザによりデータが削除されています<br>検索をやり直してください"
	Case 90
		apstrMsg = "データベース接続エラー(管理者に問い合わせてください)"
	Case 99
		apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
	
	'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
	'☆☆☆　Satus表示　☆☆☆☆
	
	' 操作監視履歴終了を出力
	Call cfSrchWriteEndLog(true, agstrDateTime)
	
	'HTML作成
%>
	<!--<body onload="setTimeout('csClrRPTSTATUS()',3000)">-->
	<body>
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red"><strong><% = apstrMsg%><strong></font>
	</td></tr>
	</table>
	</center>

	</body>
	</html>
<script language="javascript">
<!--//２重クリック防止
	CommandReadrawOK();
//-->
</script>
<%
end sub
%>