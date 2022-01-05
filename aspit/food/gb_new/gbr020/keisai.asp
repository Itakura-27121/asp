<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名      : keisai.asp
'*  機能概要        : 明細画面を表示
'*  備考            :
'*  更新履歴        : 2001/08/20 Ver 001 版数を001とする  by ﾐﾔｷﾞ
'*                  : 2006/06/05 Ver 6.6.5 検索条件追加
'*                                         FCザー対応 by T.Yoshimura
'*					: 2007/08/21 Rev 7.8.21 検索条件に「日付範囲指定」追加 by 田村
'*                  : 2009/06/04 Rev 9.6.4 InsLog削除(テキストログがはかれるように修正) by M.Iiduka
'*                  : 2010/03/01 Rev 10.3.1 帳票SVF化、SVR対応、ﾚｽﾎﾟﾝｽ対応（空行の登録方法変更） by大庭
'*                  : 2010/11/24 Rev 10.11.24 修正データ表示対応、勤務区分追加対応
'*                  :                         FCジー・ザー・SVR従業員ポップアップ対応 by M.Iiduka
'*                  : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>

<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->	
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/cKintai.asp" -->
<%
Response.Buffer = TRUE 

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
Dim SyainNM

Dim agProgcnt
Dim agProgval

%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% =  WORK_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

<% '2006/06/13 Ver 6.6.5 by T.Yoshimura----MODIFY frame name="command" => frame name="fraCommand" %>
function ajPrevOn(){
    parent.fraCommand.imgKensaku.removeAttribute("disabled");
	parent.fraCommand.imgKensaku.src="../images/preview.gif";
}

-->
</script>
</head>

<%

	Dim xSQL
	Dim agstrSessionID			'SESSIONID
	Dim agstrSystemDate			'システム日付
	Dim agstrSyainCd            '社員ＣＤ	
	Dim agstrNengetu_S			'日付範囲指定開始日
	Dim agstrNengetu_E			'日付範囲指定終了日	
	Dim aglngKigyoCd			'引継企業CD
	Dim agstrNengetu			'引継年月	(日付範囲指定終了日)	
	Dim agstrNengetuTo			'引継年月To
	Dim agstrNengetuFrom		'引継年月From
	Dim agstrNengetuToPA		'引継年月To
	Dim agstrNengetuFromPA		'引継年月From
	Dim aglngTenpoCd            '引継店舗CD
	Dim agCntNmData()			'カウント名称データ
	Dim aglngTotalData			'検索データ総数
	Dim agstrTblData()			'検索データ
	Dim agstrResultFlg			'検索結果フラグ
	Dim search					'検索条件フラグ(０：日別　１：従業員別(月度)　２：従業員別(範囲指定))
	Dim agintJugyoinKbn			'社員区分
	Dim agintDakokuSaiDisp		'打刻差異表示(０：しない　１：する)
	Dim agintDakokuNashiDisp	'打刻なしフラグ(１：自動生成データ／打刻なしデータ含む)
	
	Dim agintTenpoKbn			'引継店舗区分
	Dim agintKintaiSyuseiKbn	'勤怠修正区分
	Dim agstrBusyoCD			'部署CD
	Dim agstrKanrikbnCD			'管理区分CD
	
	Dim agSessionProcid			'SESSION("PROCID")
	Dim agFcZerKigyoCd			'FCザー企業CD
	Dim agFcZeeKigyoCd			'FCジー企業CD
	Dim agKigyoNm2				'企業名称2（M_企業.企業略称）
	Dim agKigyoAll				'FCザーで企業未指定時の企業リスト
	Dim agintHyojiShozoku		'表示所属
	Dim enableGroupBusyo		'出力単位（部署）
	Dim enableGroupKanrikbn		'出力単位（管理区分）
	Dim xWork_KaisyaCD
	Dim xWork_KaisyaCDL
	Dim xWork_KaisyaNmL
	Dim xWork_KaisyaNmR	
	Dim xWork_SyainCd
	Dim xWork_SyainNm
	Dim xWork_Date
	Dim xWork_Date_Fr
	Dim xWork_Date_To
	Dim xWork_TenpCd
	Dim xWork_TenpNm
	Dim xWork_SyainKbn
	Dim xWork_SyainKbnNm
	Dim xWork_BushoCd
	Dim xWork_BushoNm
	Dim xWork_KanrikbnCd
	Dim xWork_KanrikbnNm
	Dim xSqlYMD
	
	'メイン
	call asMain
	
    'データベース接続解除
	call cfCloseDatabase
	
Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'データベース接続
	call cfConnectDatabase
	
	agintTenpoKbn = request("hidTenpoKbn")
	agintKintaiSyuseiKbn = request("hidKintaiKbn")
	
	search = request("selSearch")
	agintJugyoinKbn	= request("cbxJugyoin")
	agstrBusyoCD = request("selBusyoList")
	agstrKanrikbnCD = request("selKanriKbnList")
	
	agSessionProcid = SESSION("PROCID")
	'企業CD
	if agSessionProcid = "GBR021" then
		' FCジー用
		aglngKigyoCd = request("selKigyoList")
		agFcZerKigyoCd = request("selKigyoList")
		agFcZeeKigyoCd = request("selFcZeeKigyoList")
		if aglngKigyoCd = "0" then
			aglngKigyoCd = request("selKigyoAll")
			agKigyoAll = Split(request("selKigyoAll"), ",")
		end if		
		
	elseif agSessionProcid = "GBR022" then
		' FCザー用
		aglngKigyoCd = request("selFcZeeKigyoList")
		agFcZerKigyoCd = request("selKigyoList")
		agFcZeeKigyoCd = request("selFcZeeKigyoList")
		if aglngKigyoCd = "0" then
			aglngKigyoCd = request("selKigyoAll")
			agKigyoAll = Split(request("selKigyoAll"), ",")
			agFcZeeKigyoCd = "0"

		elseif aglngKigyoCd = agFcZerKigyoCd then
			aglngKigyoCd = agFcZerKigyoCd
			agFcZerKigyoCd = "0"
			agFcZeeKigyoCd = "0"

		end if
	elseif agSessionProcid = "GBR023" then
		' SVR
		aglngKigyoCd = request("selKigyoList")
		agKigyoAll = Split(request("selKigyoList"), ",")		
	else
		' 通常版
		aglngKigyoCd = request("selKigyoList")
	end if
	
	'店舗CD
	if request("hidTenpo") = "NOSELECT" then
		aglngTenpoCd = ""
	else
		aglngTenpoCd = Request("hidTenpo")
	end if
	
	'社員CD
	if (request("txtSyainCd") = null or request("txtSyainCd") = "") then
		agstrSyainCd = ""
	else
		agstrSyainCd = request("txtSyainCd")
	end if
	'表示所属
	if (request("rdoHyojiShozoku") = null or request("rdoHyojiShozoku") = "") then
		agintHyojiShozoku = "1"
	else
		agintHyojiShozoku = request("rdoHyojiShozoku")
	end if
	'出力単位（部署）
	if request("chkEnableBusho") = "1" then
		enableGroupBusyo = true
	else
		enableGroupBusyo = false
	end if
	'出力単位（管理区分）
	if request("chkEnableKanrikbn") = "1" then
		enableGroupKanrikbn = true
	else
		enableGroupKanrikbn = false
	end if
	
	'打刻差異表示
	agintDakokuSaiDisp = request("selDakokuSaiDisp")
	'打刻なしフラグ
	agintDakokuNashiDisp = request("chkDakokuNashiDisp")
	if CStr(agintDakokuNashiDisp) <> "1" then
		agintDakokuNashiDisp = 0
	end if
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_H()
	apcntStatus = 20
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
'ins-end Rev 5.3.25

	select case search
	case 1,2	'従業員
		'レポート表示
		call asOpenRpt
	case 0		'年月日
		'レポート表示
		call asOpenRptDay
	end select
	
end sub
%>

<%
Sub asOpenRpt()
'************************************************************************
'*  関数名      : Sub asOpenRpt() 
'*  版数        : 001
'*  機能概要    : レポート表示(従業員別)
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2001/02/16 Ver 001 版数を001とする  by 田中
'*              : 2001/09/03 勤怠基本ﾏｽﾀから金額計算端数を抽出(人権費用)
'*              : 2006/06/05 Ver 6.6.5 検索条件追加
'*                                     FCザー対応 by T.Yoshimura
'*				: 2007/08/21 Rev 7.8.21 検索条件に「日付範囲指定」追加 by 田村
'*              : 2010/11/25 Rev 10.11.24 修正データ表示対応 by M.Iiduka
'************************************************************************
	
	'******変数宣言******
	Dim apobjCommand		'ｺﾏﾝﾄﾞ
	Dim aplngCnt
	Dim apintIdx
	Dim apstrDate
	Dim apKigyoAll
	
	Dim apSyainKbn
	'******引継データセット******
	'SESSIONID
	agstrSessionID = Session.SessionID
	
	'システム日付	
	agstrSystemDate = cfSetDatetime()

	'引継年月
	agstrNengetu = Request("selYear") & "/" & Request("selMonth")
	agstrNengetu_S = Request("selYear_S") & "/" & Request("selMonth_S") & "/" & Request("selDay_S")
	agstrNengetu_E = Request("selYear") & "/" & Request("selMonth") & "/" & Request("selDay")
	
	on error resume next
	
	if trim(agintTenpoKbn) = "0" and trim(agintKintaiSyuseiKbn) = "1" and trim(agstrSyainCd) <> "" then
		xSQL = "SELECT 社員区分 FROM M_社員 WHERE 企業CD IN (" & aglngKigyoCd  & ") AND 社員CD = " & agstrSyainCd
		select case cfGetSearchData(xSQL,apSyainKbn,true)
		case SQL_NG
			call csOutputLogTxt(err.number, "asOpenRpt(keisai.asp):" & err.Description & "【SQL】" & xSQL, "Error","gbr020")
			call asErrorHTML(99)
			exit sub
		end select			
		if apSyainKbn <> "" then
			if cint(apSyainKbn) = 0 then
				call asErrorHTML(4)
				exit sub
			end if
		end if
	end if
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	'******データの存在チェック******
	
	'操作監視履歴(検索開始)
	if PG_KANSHI="ON" then
		call cfSrchWriteLog(false,agstrSystemDate)
	end if
	if agstrSyainCd <> "" then

		apstrDate = Request("hidToday")
		apKigyoAll = Split(request("selKigyoAll"), ",")
		'SQL文
		xstr = "SELECT TOP 1 WM_社員.氏名 "
		xstr = xstr & ",CASE WHEN WM_社員.企業CD = " & SESSION("Wk_ComCd") & " THEN 0 ELSE 1 END 自社ﾌﾗｸﾞ,WM_社員.企業CD "
		xstr = xstr & "FROM (SELECT 企業CD,CASE WHEN 新店舗開始日 >= '" & apstrDate & "' THEN 店舗CD ELSE 新店舗CD END 店舗CD,社員CD,氏名,入社年月日,退社年月日,応援区分 FROM M_社員) WM_社員 "
		xstr = xstr & " INNER JOIN M_店舗 ON WM_社員.企業CD = M_店舗.企業CD AND WM_社員.店舗CD = M_店舗.店舗CD "
	
		select case CStr(agSessionProcid)
		case "GBR020"
			xstr = xstr & " WHERE WM_社員.企業CD = " & SESSION("Wk_ComCd")
		case "GBR021", "GBR022"
			' FCザー、企業選択なし
			xstr = xstr & " WHERE (" 
			For apintidx = 0 to UBound(apKigyoAll)
				if apintidx > 0 then
					xstr = xstr & " OR"
				end if
				xstr = xstr & " ("
				xstr = xstr & " WM_社員.企業CD = " & apKigyoAll(apintidx)		

				if CStr(SESSION("Wk_ComCd")) <> CStr(apKigyoAll(apintidx)) then
					xstr = xstr & " AND WM_社員.店舗CD IN ("
					select case CStr(agSessionProcid)
					case "GBR021"
						' FCジー用
						xstr = xstr & " SELECT 店舗CD FROM M_店舗 "
						xstr = xstr & " WHERE 企業CD = " & apKigyoAll(apintidx) & " AND FCｵｰﾅｰ企業CD = " & SESSION("Wk_ComCd") & ") "
					case "GBR022"
						' FCザー用
						xstr = xstr & " SELECT 店舗CD FROM M_店舗 "
						xstr = xstr & " WHERE 企業CD = " & apKigyoAll(apintidx) & " AND FCｻﾞｰ企業CD = " & SESSION("Wk_ComCd") & ") "	
					end select
				end if
				
				xstr = xstr & ")"
			Next
			xstr = xstr & " ) " 
		case "GBR023"
			' SVR用
			xstr = xstr & " INNER JOIN M_SVR担当店舗"
			xstr = xstr & "    ON M_店舗.企業CD = M_SVR担当店舗.企業CD"
			xstr = xstr & "   AND M_店舗.店舗CD = M_SVR担当店舗.店舗CD"
			xstr = xstr & " WHERE M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD = " & SESSION("Wk_ComCd")
			xstr = xstr & "   AND M_SVR担当店舗.ﾛｸﾞｲﾝﾕｰｻﾞID = '" & SESSION("LogonID") & "' "
		end select
		
		if CStr(SESSION("Wk_ComType")) = "4" then
			xstr = xstr & " AND (WM_社員.店舗CD = " & SESSION("Wk_BrcCd") & " OR WM_社員.応援区分=1) "
		end if
		xstr = xstr & " AND WM_社員.社員CD = " & agstrSyainCd
		'xstr = xstr & " AND WM_社員.入社年月日 <= '" & apstrDate & "' "
		'xstr = xstr & " AND (WM_社員.退社年月日 >= '" & apstrDate & "' OR WM_社員.退社年月日 IS NULL OR WM_社員.退社年月日='') "
		xstr = xstr & " ORDER BY 2,3"
		
		objRS.Open xStr,objConn
		if err<>0 then
			call csOutputLogTxt(err.number, "asOpenRpt(keisai.asp):" & err.Description & "【SQL】" & xstr, "Error","gbr020")
			call asErrorHTML(99)
			exit sub
		end if	
		if objRS.eof or objRS.bof then
			objRs.close			  '該当データ無し
			call asErrorHTML(1)
		%>
			<script Language="JavaScript">
					parent.list.idSyainNm.innerText = "";
			</script>
			<%	
			exit sub
		end if
		SyainNM = ""
		SyainNM = objrs("氏名")
		objRs.close
		%>
		<script Language="JavaScript">
			parent.list.idSyainNm.innerText = "<%=SyainNM%>";
		</script>
		<% 
	end if
		
	'★★★★★★★★★締日の存在チェック
	
	xStr = "SELECT 企業CD,ｶｳﾝﾄ1名称,ｶｳﾝﾄ2名称,ｶｳﾝﾄ3名称 FROM M_勤怠基本 WHERE 企業CD IN (" & aglngKigyoCd  & ")"
	select case cfMkArraySearchData(xStr,aplngCnt,agCntNmData,false)
	case SQL_SUCCESS
		Dim	xIdx2
		For xIdx2 = 0 to UBound(agCntNmData,2)
			agCntNmData(1,xIdx2) = afGetNoEmptyValue(agCntNmData(1,xIdx2), "ｶｳﾝﾄ1")
			agCntNmData(2,xIdx2) = afGetNoEmptyValue(agCntNmData(2,xIdx2), "ｶｳﾝﾄ2")
			agCntNmData(3,xIdx2) = afGetNoEmptyValue(agCntNmData(3,xIdx2), "ｶｳﾝﾄ3")
		Next
	case SQL_NG
		call csOutputLogTxt(err.number, "asOpenRpt(keisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gbr020")
		call asErrorHTML(99)
	case else
		call asErrorHTML(6)
		exit sub
	end select
		
	'ワーク作成
	if afInsWork_2 <> SQL_SUCCESS then
		exit sub
	end if
	
	'打刻差異表示："する"の場合、修正データの自動生成
	if CStr(agintDakokuSaiDisp) = "1" then
		call asCreateShuseiData
	end if
		
	'◆ レポート表示(SVF使用) ◆
	If afReportHTMLSyain() = False Then
		Exit Sub
	End If

%>
<script language="javascript">
<!--//２重クリック防止
//	ajPrevOn();
//-->
</script>
<%
	'★★★★ここまで★★★★★	
	
end sub
%>

<%
Function afReportHTMLSyain()
'************************************************************************
'*  関数名　　: Function afReportHTMLSyain() 
'*  版数　　　: 001
'*  機能概要　: 帳票表示HTMLの作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/02/08 Ver 10.2.8　SVF化対応 by 大庭
'*            : 2010/11/25 Rev 10.11.24 修正データ表示対応 by M.Iiduka
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xobjSvf		'帳票エンジン
	Dim xIdx
	Dim xSqlOrderElem

On Error Resume Next
	
	afReportHTMLSyain = False

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	'ワーク抽出ＳＱＬ
	xSql = "SELECT SVB_勤怠一覧表.* "
	xSql = xSql & ", right('0000000'+convert(varchar,企業CD),8)+right('0000'+convert(varchar,店舗CD1),8)+right('00000000'+convert(varchar,社員CD),8) AS 改ページキー"
	if search=1 then
		xSql = xSql & ",left(月度,4)+'年'+ SUBSTRING(月度,6,2)+'月度　　' "
		xSql = xSql & " +'[' +left(期間,4) + '年' + SUBSTRING(期間,6,2) + '月' + SUBSTRING(期間,9,2) + '日～'"
		xSql = xSql & " +SUBSTRING(期間,11,4) + '年' + SUBSTRING(期間,16,2) + '月' + SUBSTRING(期間,19,2) + '日]' as 年月度"
	else
		xSql = xSql & ",left(期間,4) + '年' + SUBSTRING(期間,6,2) + '月' + SUBSTRING(期間,9,2) + '日～'"
		xSql = xSql & " +SUBSTRING(期間,11,4) + '年' + SUBSTRING(期間,16,2) + '月' + SUBSTRING(期間,19,2) + '日' as 年月度"
	end if
	xSql = xSql & " ," & agintDakokuSaiDisp & " as 打刻差異表示," & agintDakokuNashiDisp & " as 打刻なし表示 "
	xSql = xSql & " FROM SVB_勤怠一覧表"
	xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & " AND 作成日時 = '" & agstrSystemDate & "'"
	xSql = xSql & " ORDER BY case when 企業CD=" & SESSION("Wk_ComCd") & " then 0 else 企業CD end,店舗CD1,社員CD,年月日"

	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, false)
		Case SQL_NG
			'SQLエラー
			call asErrorHTML(99)
			Exit Function
		Case SQL_DATA_NONE
			'データ無し
			call asErrorHTML(1)
			Exit Function
	End Select
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆	
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "gbr020_2.xml"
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
		call cfSrchWriteEndLog(false,agstrSystemDate)
	end if
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

%>
<script language="javascript">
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
	
	afReportHTMLSyain = True

End Function
%>
<%
Sub asOpenRptDay()
'************************************************************************
'*  関数名      : Sub asOpenRptDay() 
'*  版数        : 001
'*  機能概要    : レポート表示(日別)
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2001/02/16 Ver 001 版数を001とする  by 田中
'*              : 2001/09/03 勤怠基本ﾏｽﾀから金額計算端数を抽出(人権費用)
'*              : 2006/06/05 Ver 6.6.5 検索条件追加
'*                                     FCザー対応 by T.Yoshimura
'*              : 2010/03/01 Rev 10.3.1 帳票SVF化、SVR対応 by大庭
'*              : 2010/11/2 Rev 10.11.24 修正データ表示対応 by M.Iiduka
'************************************************************************
	Dim apobjCommand		'ｺﾏﾝﾄﾞ
	Dim apstrTemp()
	Dim aplngCnt
	Dim apstrTankaKaishi
	Dim apintidx
	Dim apSyainKbn
	Dim xSqlOrderElem
	Dim apstrDate
	Dim apKigyoAll
	
	On Error Resume Next
	
	'******引継データセット******
	'SESSIONID
	agstrSessionID = Session.SessionID
	
	'システム日付	
	agstrSystemDate = cfSetDatetime()

	'引継年月
	agstrNengetu = Request("selYear") & "/" & Request("selMonth") & "/" & request("selDay")
	
	
	if agintTenpoKbn = 0 and agintKintaiSyuseiKbn = 1 and agstrSyainCd <> "" then
		xSQL = "SELECT 社員区分 FROM M_社員 WHERE 企業CD IN (" & aglngKigyoCd  & ") AND 社員CD = " & agstrSyainCd
		select case cfGetSearchData(xSQL,apSyainKbn,true)
		case SQL_NG
			call csOutputLogTxt(err.number, "asOpenRptDay(keisai.asp):" & err.Description & "【SQL】" & xSQL, "Error","gbr020")
			call asErrorHTML(99)
			exit sub
		end select
		if apSyainKbn <> "" then
			if cint(apSyainKbn) = 0 then
				call asErrorHTML(4)
				exit sub
			end if
		end if
	end if

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆


	'******データの存在チェック******

	'操作監視履歴(検索開始)
	if PG_KANSHI="ON" then
		call cfSrchWriteLog(false,agstrSystemDate)
	end if
	if agstrSyainCd <> "" then
	
		apstrDate = Request("hidToday")
		apKigyoAll = Split(request("selKigyoAll"), ",")
		'SQL文
		xstr = "SELECT TOP 1 WM_社員.氏名 "
		xstr = xstr & ",CASE WHEN WM_社員.企業CD = " & SESSION("Wk_ComCd") & " THEN 0 ELSE 1 END 自社ﾌﾗｸﾞ,WM_社員.企業CD "
		xstr = xstr & "FROM (SELECT 企業CD,CASE WHEN 新店舗開始日 >= '" & apstrDate & "' THEN 店舗CD ELSE 新店舗CD END 店舗CD,社員CD,氏名,入社年月日,退社年月日,応援区分 FROM M_社員) WM_社員 "
		xstr = xstr & " INNER JOIN M_店舗 ON WM_社員.企業CD = M_店舗.企業CD AND WM_社員.店舗CD = M_店舗.店舗CD "
	
		select case CStr(agSessionProcid)
		case "GBR020"
			xstr = xstr & " WHERE WM_社員.企業CD = " & SESSION("Wk_ComCd")
		case "GBR021", "GBR022"		
			' FCザー、企業選択なし
			xstr = xstr & " WHERE (" 
			For apintidx = 0 to UBound(apKigyoAll)
				if apintidx > 0 then
					xstr = xstr & " OR"
				end if
				xstr = xstr & " ("
				xstr = xstr & " WM_社員.企業CD = " & apKigyoAll(apintidx)		

				if CStr(SESSION("Wk_ComCd")) <> CStr(apKigyoAll(apintidx)) then
					xstr = xstr & " AND WM_社員.店舗CD IN ("
					select case CStr(agSessionProcid)
					case "GBR021"
						' FCジー用
						xstr = xstr & " SELECT 店舗CD FROM M_店舗 "
						xstr = xstr & " WHERE 企業CD = " & apKigyoAll(apintidx) & " AND FCｵｰﾅｰ企業CD = " & SESSION("Wk_ComCd") & ") "
					case "GBR022"
						' FCザー用
						xstr = xstr & " SELECT 店舗CD FROM M_店舗 "
						xstr = xstr & " WHERE 企業CD = " & apKigyoAll(apintidx) & " AND FCｻﾞｰ企業CD = " & SESSION("Wk_ComCd") & ") "	
					end select
				end if
				
				xstr = xstr & ")"
			Next
			xstr = xstr & " ) " 
		case "GBR023"
			' SVR用
			xstr = xstr & " INNER JOIN M_SVR担当店舗"
			xstr = xstr & "    ON M_店舗.企業CD = M_SVR担当店舗.企業CD"
			xstr = xstr & "   AND M_店舗.店舗CD = M_SVR担当店舗.店舗CD"
			xstr = xstr & " WHERE M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD = " & SESSION("Wk_ComCd")
			xstr = xstr & "   AND M_SVR担当店舗.ﾛｸﾞｲﾝﾕｰｻﾞID = '" & SESSION("LogonID") & "' "
		end select
		
		if CStr(SESSION("Wk_ComType")) = "4" then
			xstr = xstr & " AND (WM_社員.店舗CD = " & SESSION("Wk_BrcCd") & " OR WM_社員.応援区分=1) "
		end if
		xstr = xstr & " AND WM_社員.社員CD = " & agstrSyainCd
		'xstr = xstr & " AND WM_社員.入社年月日 <= '" & apstrDate & "' "
		'xstr = xstr & " AND (WM_社員.退社年月日 >= '" & apstrDate & "' OR WM_社員.退社年月日 IS NULL OR WM_社員.退社年月日='') "
		xstr = xstr & " ORDER BY 2,3"

		objRS.Open xStr,objConn
		if err<>0 then
			call csOutputLogTxt(err.number, "asOpenRptDay(keisai.asp):" & err.Description & "【SQL】" & xstr, "Error","gbr020")
			call asErrorHTML(99)
			exit sub
		end if		
		if objRS.eof or objRS.bof then
	    	objRs.close			  '該当データ無し
			call asErrorHTML(1)
			%>
			<script Language="JavaScript">
				parent.list.idSyainNm.innerText = "";
			</script><%
			exit sub
		end if
		SyainNM = ""
		SyainNM = objrs("氏名")
		objRs.close
	%>
	<script Language="JavaScript">
		parent.list.idSyainNm.innerText = "<%=SyainNM%>";
	</script>
	<% 
	end if
	
	xStr = "SELECT 企業CD,ｶｳﾝﾄ1名称,ｶｳﾝﾄ2名称,ｶｳﾝﾄ3名称 FROM M_勤怠基本 WHERE 企業CD IN (" & aglngKigyoCd  & ")"
	select case cfMkArraySearchData(xStr,aplngCnt,agCntNmData,false)
	case SQL_SUCCESS
	case SQL_NG
		call csOutputLogTxt(err.number, "asOpenRptDay(keisai.asp):" & err.Description & "【SQL】" & xstr, "Error","gbr020")
		call asErrorHTML(99)
	case else
		call asErrorHTML(6)
		exit sub
	end select
		
	'ワーク作成
	if afInsWork_1 <> SQL_SUCCESS then
		exit sub
	end if
	
	'打刻差異表示："する"の場合、修正データの自動生成
	if CStr(agintDakokuSaiDisp) = "1" then
		call asCreateShuseiData
	end if
	
	'◆ レポート表示(SVF使用) ◆
	If afReportHTMLDay() = False Then
		Exit Sub
	End If

%>
<script language="javascript">
<!--
//	ajPrevOn();
//-->
</script>
<%

On Error GoTo 0
	'★★★★ここまで★★★★★
	
end sub
%>	


<%
Function afReportHTMLDay()
'************************************************************************
'*  関数名　　: Function afReportHTMLDay() 
'*  版数　　　: 001
'*  機能概要　: 帳票表示HTMLの作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/02/08 Ver 10.2.8　SVF化対応 by 大庭
'*            : 2010/11/25 Rev 10.11.24 修正データ表示対応 by M.Iiduka
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xobjSvf		'帳票エンジン
	Dim xIdx
	Dim xSqlOrderElem

On Error Resume Next
	
	afReportHTMLDay = False

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	'■ワーク抽出ＳＱＬ
	xSql = "select * , right('0000000'+convert(varchar,企業CD),8)+right('000'+convert(varchar,店舗CD1),4) AS 改ページキー"
	xSql = xSql & " ,SUBSTRING(年月日,1,4)+'年'+ SUBSTRING(年月日,6,2)+'月'+SUBSTRING(年月日,9,2)+'日('+曜日+')' as 対象日 "
	xSql = xSql & " ," & agintDakokuSaiDisp & " as 打刻差異表示," & agintDakokuNashiDisp & " as 打刻なし表示 "
	xSql = xSql & "FROM SVB_勤怠一覧表 "
	xSql = xSql & "WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & " AND 作成日時 = '" & agstrSystemDate & "'"
	xSql = xSql & " "
	xSqlOrderElem = "case when 企業CD=" & SESSION("Wk_ComCd") & " then 0 else 企業CD end,店舗CD1"
	if (enableGroupBusyo) then
		xSqlOrderElem = xSqlOrderElem & ",部署CD"
	end if
	if (enableGroupKanrikbn) then
		xSqlOrderElem = xSqlOrderElem & ",管理区分CD"
	end if
	xSqlOrderElem = xSqlOrderElem & ",応援ﾌﾗｸﾞ,店舗CD2,社員区分,社員CD,応援開始時間"
	xSql = xSql & "ORDER BY " & xSqlOrderElem

	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, false)
		Case SQL_NG
			'SQLエラー
			call asErrorHTML(99)
			Exit Function
		Case SQL_DATA_NONE
			'データ無し
			call asErrorHTML(1)
			Exit Function
	End Select
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆	
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "gbr020_1.xml"
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")

	if (enableGroupBusyo) then
		xobjSvf.AddItemAssign "部署表示区分", "1"
	else
		xobjSvf.AddItemAssign "部署表示区分", "0"
	end if
	if (enableGroupKanrikbn) then
		xobjSvf.AddItemAssign "管理区分表示区分", "1"
	else
		xobjSvf.AddItemAssign "管理区分表示区分", "0"
	end if
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing


	'操作監視履歴(検索終了)
	if PG_KANSHI="ON" then
		call cfSrchWriteEndLog(false,agstrSystemDate)
	end if
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

%>
<script language="javascript">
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
	
	afReportHTMLDay = True

End Function
%>

<%
Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名      : Sub asErrorHTML() 
'*  版数        : 001
'*  機能概要    : DBエラー時のHTML文作成
'*  引数        : apintError :エラーの種類
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2001/03/01 Ver 001 版数を001とする  by 田中
'************************************************************************
	Dim apstrMsg  'エラーメッセージ
	
	'エラー分別
	select case apintError
		case 0
			apstrMsg = "必要なデータがありませんでした"
		case 1		
			apstrMsg = "検索データはありませんでした"
		case 2
			apstrMsg = "処理がタイムアウトになりました<BR>時間をおいて再度実行してください"
		case 4
			apstrMsg = "対象となる社員がいません"
		case 5
			apstrMsg = "単価時間が設定されていません"
		case 6	
			apstrMsg = "勤怠基本マスタが設定されていません"
		case 25
			apstrMsg = "締日が設定されていません"
		
		case 99
			apstrMsg = "データベースエラー(管理者に問い合わせてください)"
		
	end select
	
	if apintError <> 99 then
		'操作監視履歴(検索終了)
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(false,agstrSystemDate)
		end if	
	end if
	

'☆☆☆　Satus表示　☆☆☆☆
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆	

	'HTML作成
%>
	<!--<body onload="setTimeout('csClrRPTSTATUS()',3000)">-->
	
	<body 
	<% 'ins-sta Rev 5.3.25 by nishimura %>
	onload="ajPrevOn();"
	<% 'ins-end Rev 5.3.25 %>
	>
	
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red"><strong><% = apstrMsg %><strong></font>
	</td></tr>
	</table>
	</center>

	</body>
	</html>
	
<%
end sub

function afInsWork_1()
'************************************************************************
'*  関数名      : afInsWork_1
'*  版数        : 001
'*  機能概要    : データ抽出(日別)
'*  引数        : 無し
'*  戻り値      : SQL_DATA_NONE･･･ﾃﾞｰﾀ無し,SQL_NG･･･ﾃﾞｰﾀﾍﾞｰｽｴﾗｰ,SQL_SUCCESS…成功
'*  備考        :
'*  更新履歴    : 2005/03/25 Ver 001 版数を001とする  by nishimura
'*              : 2006/06/02 Ver 6.6.5 検索条件追加
'*                                     FCザー対応 by T.Yoshimura
'*              : 2010/03/01 Rev 10.3.1 帳票SVF化、SVR対応 by大庭
'*              : 2010/11/25 Rev 10.11.24 修正データ表示対応、勤務区分追加対応 by M.Iiduka
'************************************************************************
	Dim xSql
	Dim xCnt1
	Dim xCnt2
	Dim xCnt3	
	Dim xIdx
	Dim xFlgFcZee
	
	afInsWork_1 = SQL_NG

	On Error Resume Next
		
	'--------------------------------------------------------------------
	'①B_勤怠Fから対象日データを抽出しワークに挿入(勤務実績)
	'--------------------------------------------------------------------
	xSql = "INSERT INTO SVB_勤怠一覧表 "
	xSql = xSql & "([SESSIONID], [作成日時]"
	xSql = xSql & ", [応援ﾌﾗｸﾞ]"
	xSql = xSql & ", [企業CD] "',[企業名称]"
	xSql = xSql & ", [社員CD],[社員CD表示], [氏名]"
	xSql = xSql & ", [年月日]"
	xSql = xSql & ", [曜日区分], [曜日]"
	xSql = xSql & ", [店舗CD1], [店舗名称1]"
	xSql = xSql & ", [店舗CD2],[店舗CD2表示], [店舗名称2]"
	xSql = xSql & ", [社員区分], [社員区分名]"
	xSql = xSql & ", [出勤区分], [出勤区分名]"
	xSql = xSql & ", [出勤時間], [退勤時間]"
	xSql = xSql & ", [休憩1開始時間], [休憩1終了時間]"
	xSql = xSql & ", [休憩2開始時間], [休憩2終了時間]"
	xSql = xSql & ", [休憩3開始時間], [休憩3終了時間]"
	xSql = xSql & ", [実労働時間]"
	xSql = xSql & ", [単価1時間], [単価2時間], [単価3時間], [単価4時間]"
	xSql = xSql & ", [休憩時間], [残業時間], [早出時間]"
	xSql = xSql & ", [人件費]"
	xSql = xSql & ", [ｶｳﾝﾄ1], [ｶｳﾝﾄ2], [ｶｳﾝﾄ3]"
	xSql = xSql & ", [ｶｳﾝﾄ1名称], [ｶｳﾝﾄ2名称], [ｶｳﾝﾄ3名称]"
	xSql = xSql & ", [応援開始時間]"
	xSql = xSql & ", [応援終了時間]"
	xSql = xSql & ", [部署CD], [部署名称]"
	xSql = xSql & ", [管理区分CD], [管理区分名称]"
	xSql = xSql & ", [修正ﾌﾗｸﾞ], [打刻なしﾌﾗｸﾞ]"
	xSql = xSql & ") "
	
	xSql = xSql & "SELECT "
	xSql = xSql &  "'" & agstrSessionID & "','" & agstrSystemDate & "',"
	xSql = xSql & "0 AS OEN_KBN,"
	xSql = xSql & "B_勤怠F.企業CD AS 企業CD, "'M_企業.企業略称 AS 企業名称,"
	xSql = xSql & "B_勤怠F.社員CD AS 社員CD, B_勤怠F.社員CD AS 社員CD表示, M_社員.氏名 AS 氏名,"
	xSql = xSql & "B_勤怠F.年月日 AS 年月日,"
	xSql = xSql & "DATEPART(WEEKDAY,B_勤怠F.年月日) AS 曜日区分,"
	xSql = xSql & "LEFT(DATENAME(WEEKDAY,B_勤怠F.年月日),1) AS 曜日,"
	
	xSql = xSql & "B_勤怠F.店舗CD AS 店舗CD1,M_店舗.店舗名称 AS 店舗名称1,"
	'xSql = xSql & "B_勤怠F.店舗CD AS 店舗CD2,M_店舗.店舗名称 AS 店舗名称2,"
	xSql = xSql & "B_勤怠F.店舗CD AS 店舗CD2,'','',"
	xSql = xSql & "M_社員.社員区分 AS 社員区分,"
	xSql = xSql & "(CASE WHEN M_社員.社員区分=0 THEN '社' ELSE"
	xSql = xSql & " (CASE WHEN M_社員.社員区分=1 THEN 'Ｐ' ELSE 'Ａ' END) END) AS 社員区分名"
	xSql = xSql & ",B_勤怠F.勤務区分"
	xSql = xSql & ",(CASE WHEN B_勤怠F.勤務区分=0 THEN '通常' ELSE"
	xSql = xSql & " (CASE WHEN B_勤怠F.勤務区分=1 THEN '休出' ELSE"
	xSql = xSql & " (CASE WHEN B_勤怠F.勤務区分=2 THEN '公休' ELSE"
	xSql = xSql & " (CASE WHEN B_勤怠F.勤務区分=3 THEN '有給' ELSE"
	xSql = xSql & " (CASE WHEN B_勤怠F.勤務区分=4 THEN '代休' ELSE"
	xSql = xSql & " (CASE WHEN B_勤怠F.勤務区分=5 THEN '欠勤' ELSE"
	xSql = xSql & " (CASE WHEN B_勤怠F.勤務区分=6 THEN '忌引' ELSE"
	xSql = xSql & " (CASE WHEN B_勤怠F.勤務区分=7 THEN '特休' ELSE"
	xSql = xSql & " (CASE WHEN B_勤怠F.勤務区分=8 THEN 'その他' ELSE"
	xSql = xSql & " (CASE WHEN B_勤怠F.勤務区分=9 THEN '半休' ELSE ''"
	xSql = xSql & " END) END) END) END) END) END) END) END) END) END) AS 勤務区分名"
	xSql = xSql & ",B_勤怠F.出勤時間,B_勤怠F.退勤時間"
	xSql = xSql & ",B_勤怠F.休憩1開始時間,B_勤怠F.休憩1終了時間"
	xSql = xSql & ",B_勤怠F.休憩2開始時間,B_勤怠F.休憩2終了時間"
	xSql = xSql & ",B_勤怠F.休憩3開始時間,B_勤怠F.休憩3終了時間"
	xSql = xSql & ", B_勤怠F.実労働時間 AS 実労働時間"
	for xIdx = 1 to 4
		xSql = xSql & ", B_勤怠F.単価" & xIdx & "時間 AS 単価" & xIdx & "時間"
	next 
	xSql = xSql & ", B_勤怠F.休憩1時間 + B_勤怠F.休憩2時間 + B_勤怠F.休憩3時間 AS 休憩時間"
	xSql = xSql & ", B_勤怠F.残業時間 AS 残業時間"
	xSql = xSql & ",B_勤怠F.早出時間"
	xSql = xSql & ",B_勤怠F.人件費"
	xSql = xSql & ",B_勤怠F.ｶｳﾝﾄ1,B_勤怠F.ｶｳﾝﾄ2,B_勤怠F.ｶｳﾝﾄ3 "

'Rev10.2.19 ﾊﾞｸﾞ修正	
	xSql = xSql & ",case when isnull(M_勤怠基本.ｶｳﾝﾄ1名称,'')='' then 'ｶｳﾝﾄ1' else M_勤怠基本.ｶｳﾝﾄ1名称 end "
	xSql = xSql & ",case when isnull(M_勤怠基本.ｶｳﾝﾄ2名称,'')='' then 'ｶｳﾝﾄ2' else M_勤怠基本.ｶｳﾝﾄ2名称 end "
	xSql = xSql & ",case when isnull(M_勤怠基本.ｶｳﾝﾄ3名称,'')='' then 'ｶｳﾝﾄ3' else M_勤怠基本.ｶｳﾝﾄ3名称 end "

'	Dim	xIdx2
'	Dim	xFlgCntNm
'	xFlgCntNm = false
'	For xIdx2 = 0 to UBound(agCntNmData,2)
'		if CStr(agCntNmData(0,xIdx2)) = CStr(xWork_KaisyaCD) then
'			xSql = xSql & ",'" & agCntNmData(1,xIdx2) & "','" & agCntNmData(2,xIdx2) & "','" & agCntNmData(3,xIdx2) & "'"
'			xFlgCntNm = true
'			Exit For
'		end if
'	Next
'	if xFlgCntNm = false then
'		xSql = xSql & ",'" & agCntNmData(1,0) & "','" & agCntNmData(2,0) & "','" & agCntNmData(3,0) & "'"
'	end if


	'ﾀﾞﾐｰKey
	xSql = xSql & ",'00:00' "
	xSql = xSql & ",'00:00' "
	xSql = xSql & ",M_部署.部署CD"
	xSql = xSql & ",M_部署.部署名称"
	xSql = xSql & ",ISNULL(M_管理区分.管理区分CD,0) AS 管理区分CD"
	xSql = xSql & ",ISNULL(M_管理区分.管理区分名称,'') AS 管理区分名称"
	xSql = xSql & ",B_勤怠修正F.修正ﾌﾗｸﾞ"
	xSql = xSql & ",B_勤怠修正F.打刻なしﾌﾗｸﾞ"
	xSql = xSql & " "
	xSql = xSql & "FROM ((M_企業"
	xSql = xSql & " "
	xSql = xSql & "INNER JOIN B_勤怠F"
	xSql = xSql & " ON M_企業.企業CD = B_勤怠F.企業CD)"
	xSql = xSql & " "
	xSql = xSql & "INNER JOIN M_店舗"
	xSql = xSql & " ON (B_勤怠F.企業CD = M_店舗.企業CD)"
	xSql = xSql & " AND (B_勤怠F.店舗CD = M_店舗.店舗CD))"
	xSql = xSql & " "
	xSql = xSql & "INNER JOIN M_社員"
	xSql = xSql & " ON B_勤怠F.社員CD = M_社員.社員CD"
	xSql = xSql & " AND B_勤怠F.企業CD = M_社員.企業CD"
	xSql = xSql & " "
	xSql = xSql & "LEFT JOIN M_部署"
	xSql = xSql & " ON B_勤怠F.企業CD = M_部署.企業CD"
	xSql = xSql & " AND B_勤怠F.部署CD = M_部署.部署CD"
	xSql = xSql & " "
	xSql = xSql & "LEFT JOIN M_管理区分"
	xSql = xSql & " ON B_勤怠F.企業CD = M_管理区分.企業CD"
	xSql = xSql & " AND M_社員.管理区分 = M_管理区分.管理区分CD"
	xSql = xSql & " "
	xSql = xSql & "LEFT JOIN M_勤怠基本"
	xSql = xSql & " ON B_勤怠F.企業CD = M_勤怠基本.企業CD"
	xSql = xSql & " "
	xSql = xSql & "LEFT JOIN B_勤怠修正F"
	xSql = xSql & " ON B_勤怠F.企業CD = B_勤怠修正F.企業CD"
	xSql = xSql & " AND B_勤怠F.社員CD = B_勤怠修正F.社員CD"
	xSql = xSql & " AND B_勤怠F.年月日 = B_勤怠修正F.年月日"
	xSql = xSql & " "

	if agSessionProcid <> "GBR023" then 
	
		'if aglngKigyoCd = request("selKigyoAll") then
		if aglngKigyoCd = request("selKigyoAll") and CStr(request("selKigyoCnt")) <> "2" and aglngTenpoCd = "" then
			' FCザー、企業選択なし
			xSql = xSql & "WHERE"
			For xIdx = 0 to UBound(agKigyoAll)
				if xIdx > 0 then
					xSql = xSql & " OR"
				end if
				xSql = xSql & " ("
				xSql = xSql & " (B_勤怠F.企業CD = " & agKigyoAll(xIdx) & ")"
				xSql = xSql & " AND (B_勤怠F.年月日='" & agstrNengetu & "')"
				xSql = xSql & " AND (B_勤怠F.勤務区分<>2)"
				if agSessionProcid = "GBR021" then
					' FCジー用
					xSql = xSql & " AND M_店舗.FCｵｰﾅｰ企業CD = " & session("Wk_ComCd")
				elseif agSessionProcid = "GBR022" then
					if CStr(agKigyoAll(xIdx)) <> CStr(session("Wk_ComCd")) then
						' FCザー用
						xSql = xSql & " AND M_店舗.FCｻﾞｰ企業CD = " & session("Wk_ComCd")
					end if
				end if				
				if agstrSyainCd <> "" then
					xSql = xSql & " AND B_勤怠F.社員CD = " & agstrSyainCd
				end if
				if agintJugyoinKbn = 0 then
					xSql = xSql & " AND M_社員.社員区分 = 0"
				elseif agintJugyoinKbn = 1 then
					xSql = xSql & " AND M_社員.社員区分 <> 0"
				end if
				xSql = xSql & ")"
			Next
		else
			if agSessionProcid = "GBR020" then
				xSql = xSql & "WHERE (B_勤怠F.企業CD = " & aglngKigyoCd & ")"
			else
				if aglngTenpoCd = "" then
					xSql = xSql & "WHERE (B_勤怠F.企業CD = " & aglngKigyoCd & ")"
				else
					xSql = xSql & "WHERE (B_勤怠F.企業CD = " & left(aglngTenpoCd,8) & ")"
				end if
			end if
			xSql = xSql & " AND (B_勤怠F.年月日='" & agstrNengetu & "')"
			xSql = xSql & " AND (B_勤怠F.勤務区分<>2)"
		' FCザー対応
		'	'FCオーナでログイン時
			if agSessionProcid = "GBR021" then
				' FCジー用
				xSql = xSql & " AND M_店舗.FCｵｰﾅｰ企業CD = " & session("Wk_ComCd")
			elseif agSessionProcid = "GBR022" then
				' FCザー用
				if aglngTenpoCd = "" then
					if CStr(aglngKigyoCd) <> CStr(session("Wk_ComCd")) then
						xSql = xSql & " AND M_店舗.FCｻﾞｰ企業CD = " & session("Wk_ComCd")
					end if
				else
					if CStr(left(aglngTenpoCd,8)) <> CStr(session("Wk_ComCd")) then
						xSql = xSql & " AND M_店舗.FCｻﾞｰ企業CD = " & session("Wk_ComCd")
					end if
				end if
			else
				' 通常版
			end if
			
			if agstrSyainCd <> "" then
				xSql = xSql & " AND B_勤怠F.社員CD = " & agstrSyainCd & " "
		    end if
		    if aglngTenpoCd <> "" then
				if agSessionProcid = "GBR020" then
					xSql = xSql  & " AND B_勤怠F.店舗CD = " & aglngTenpoCd
				else
					xSql = xSql  & " AND B_勤怠F.店舗CD = " & right(aglngTenpoCd,4)
				end if
			else
				select case CStr(agSessionProcid)
				case "GBR021"
					' FCジー用
					xSql = xSql & " AND B_勤怠F.店舗CD IN ("
					xSql = xSql & "   SELECT 店舗CD FROM M_店舗 "
					xSql = xSql & "   WHERE 企業CD = " & aglngKigyoCd & " AND FCｵｰﾅｰ企業CD = " & SESSION("Wk_ComCd") & ") "
				case "GBR022"
					' FCザー用
					if CStr(aglngKigyoCd) <> CStr(session("Wk_ComCd")) then
						xSql = xSql & " AND B_勤怠F.店舗CD IN ("
						xSql = xSql & "   SELECT 店舗CD FROM M_店舗 "
						xSql = xSql & "   WHERE 企業CD = " & aglngKigyoCd & " AND FCｻﾞｰ企業CD = " & SESSION("Wk_ComCd") & ") "	
					end if
				end select
		    end if
		    if agintJugyoinKbn = 0 then
				xSql = xSql  & " AND M_社員.社員区分 = 0"
		    elseif agintJugyoinKbn = 1 then
				xSql = xSql  & " AND M_社員.社員区分 <> 0"
		    end if
			if IsNull(agstrBusyoCD) = False and agstrBusyoCD <> "" then
				if InStr(agstrBusyoCD, "NOSELECT") = 0 then
					xSql = xSql & " AND B_勤怠F.部署CD IN (" & agstrBusyoCD & ")"
				end if
			end if
			if IsNull(agstrKanrikbnCD) = False and agstrKanrikbnCD <> "" then
				if InStr(agstrKanrikbnCD, "NOSELECT") = 0 then
					xSql = xSql & " AND M_社員.管理区分 IN (" & agstrKanrikbnCD & ")"
				end if
			end if
		end if
    else
    	'SVR版　
		xSql = xSql & " INNER JOIN M_SVR担当店舗 "
		xSql = xSql & "   ON  M_店舗.企業CD=M_SVR担当店舗.企業CD"
		xSql = xSql & "   AND M_店舗.店舗CD=M_SVR担当店舗.店舗CD"
		xSql = xSql & " WHERE ﾛｸﾞｲﾝ企業CD=" & session("Wk_ComCd")
		xSql = xSql & "   AND ﾛｸﾞｲﾝﾕｰｻﾞID='" & session("LogonId") & "'"
		xSql = xSql & "   AND B_勤怠F.年月日='" & agstrNengetu & "' "
		xSql = xSql & "   AND B_勤怠F.勤務区分<>2 "

		if aglngTenpoCd <> "" then
			xSql = xSql  & " AND right('0000000' +convert(varchar,M_店舗.企業CD),8)+"
			xSql = xSql  & "     right('000' +convert(varchar,M_店舗.店舗CD),4) in ('" & aglngTenpoCd & "')"
		end if
		if agstrSyainCd <> "" then
			xSql = xSql & " AND B_勤怠F.社員CD = " & agstrSyainCd & " "
	    end if		
		if agintJugyoinKbn = 0 then
				xSql = xSql  & " AND M_社員.社員区分 = 0"
		elseif agintJugyoinKbn = 1 then
			xSql = xSql  & " AND M_社員.社員区分 <> 0"
		end if
		if IsNull(agstrBusyoCD) = False and agstrBusyoCD <> "" then
			if InStr(agstrBusyoCD, "NOSELECT") = 0 then
				xSql = xSql & " AND M_部署.部署CD IN (" & agstrBusyoCD & ")"
			end if
		end if
		if IsNull(agstrKanrikbnCD) = False and agstrKanrikbnCD <> "" then
			if InStr(agstrKanrikbnCD, "NOSELECT") = 0 then
				xSql = xSql & " AND M_管理区分.管理区分CD IN (" & agstrKanrikbnCD & ")"
			end if
		end if
    end if   
    
	objConn.execute xSql,xCnt1
	
	if err<>0 then
		call csOutputLogTxt(err.number, "afInsWork_1(keisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gbr020")
		call asErrorHTML(99)
		exit Function
	end if

	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(5)
'☆☆☆　Satus表示　☆☆☆☆

	'--------------------------------------------------------------------
	'②B_応援Fから対象日データを抽出しワークに挿入(応援者[入])
	'--------------------------------------------------------------------
	xSql = "INSERT INTO SVB_勤怠一覧表 "
	xSql = xSql & "([SESSIONID], [作成日時]"
	xSql = xSql & ", [応援ﾌﾗｸﾞ]"
	xSql = xSql & ", [企業CD]"', [企業名称]"
	xSql = xSql & ", [社員CD], [社員CD表示], [氏名]"
	xSql = xSql & ", [年月日]"
	xSql = xSql & ", [曜日区分], [曜日]"
	xSql = xSql & ", [店舗CD1], [店舗名称1]"
	xSql = xSql & ", [店舗CD2], [店舗CD2表示], [店舗名称2]"
	xSql = xSql & ", [社員区分], [社員区分名]"
	xSql = xSql & ", [出勤区分], [出勤区分名]"
	xSql = xSql & ", [出勤時間], [退勤時間]"
	xSql = xSql & ", [応援開始時間], [応援終了時間]"
	xSql = xSql & ", [応援時間]"
	xSql = xSql & ", [応援単価1時間], [応援単価2時間], [応援単価3時間], [応援単価4時間]"
	xSql = xSql & ", [応援残業時間], [応援人件費]"
	xSql = xSql & ", [部署CD], [部署名称]"
	xSql = xSql & ", [管理区分CD], [管理区分名称]"
	xSql = xSql & ") "
	
	xSql = xSql & "SELECT "
	xSql = xSql &  "'" & agstrSessionID & "','" & agstrSystemDate & "',"
	xSql = xSql & "1 AS OEN_KBN,"
	xSql = xSql & "B_応援F.企業CD AS 企業CD,"' M_企業.企業略称 AS 企業名称,"
	xSql = xSql & "B_応援F.社員CD AS 社員CD, B_応援F.社員CD AS 社員CD表示, M_社員.氏名 AS 氏名,"
	xSql = xSql & "B_応援F.年月日 AS 年月日,"
	xSql = xSql & "DATEPART(WEEKDAY,B_応援F.年月日) AS 曜日区分,"
	xSql = xSql & "LEFT(DATENAME(WEEKDAY,B_応援F.年月日),1) AS 曜日,"
	xSql = xSql & "B_応援F.店舗CD AS 店舗CD1,M_店舗1.店舗名称 AS 店舗名称1,"
	'xSql = xSql & "B_勤怠F.店舗CD AS 店舗CD2,M_店舗2.店舗名称 AS 店舗名称2,"
	xSql = xSql & "B_勤怠F.店舗CD AS 店舗CD2,B_勤怠F.店舗CD AS 店舗CD2表示,': '+M_店舗2.店舗名称 AS 店舗名称2,"
	xSql = xSql & "M_社員.社員区分 AS 社員区分,"
	xSql = xSql & "(CASE WHEN M_社員.社員区分=0 THEN '社' ELSE"
	xSql = xSql & " (CASE WHEN M_社員.社員区分=1 THEN 'Ｐ' ELSE 'Ａ' END) END) AS 社員区分名"
	xSql = xSql & ",B_勤怠F.勤務区分"
	xSql = xSql & ",(CASE WHEN B_勤怠F.勤務区分=0 THEN '通常' ELSE"
	xSql = xSql & " (CASE WHEN B_勤怠F.勤務区分=1 THEN '休出' ELSE"
	xSql = xSql & " (CASE WHEN B_勤怠F.勤務区分=2 THEN '公休' ELSE"
	xSql = xSql & " (CASE WHEN B_勤怠F.勤務区分=3 THEN '有給' ELSE"
	xSql = xSql & " (CASE WHEN B_勤怠F.勤務区分=4 THEN '代休' ELSE"
	xSql = xSql & " (CASE WHEN B_勤怠F.勤務区分=5 THEN '欠勤' ELSE"
	xSql = xSql & " (CASE WHEN B_勤怠F.勤務区分=6 THEN '忌引' ELSE"
	xSql = xSql & " (CASE WHEN B_勤怠F.勤務区分=7 THEN '特休' ELSE"
	xSql = xSql & " (CASE WHEN B_勤怠F.勤務区分=8 THEN 'その他' ELSE"
	xSql = xSql & " (CASE WHEN B_勤怠F.勤務区分=9 THEN '半休' ELSE ''"
	xSql = xSql & " END) END) END) END) END) END) END) END) END) END) AS 勤務区分名"
	xSql = xSql & ",B_勤怠F.出勤時間,B_勤怠F.退勤時間"
	'応援開始時間がｾｯﾄされていない場合、ﾀﾞﾐｰKeyをｾｯﾄ
	xSql = xSql & ",ISNULL(B_応援F.応援開始時間,'  :  ') AS 応援開始時間"
	xSql = xSql & ",ISNULL(B_応援F.応援終了時間,'  :  ') AS 応援終了時間"
	xSql = xSql & ",B_応援F.実労働時間 AS 実労働時間"
	for xIdx = 1 to 4
		xSql = xSql & ",B_応援F.単価" & xIdx & "時間 AS 単価" & xIdx & "時間"
	next 
	xSql = xSql & ",B_応援F.残業時間 AS 残業時間"
	xSql = xSql & ",B_応援F.人件費 "
	xSql = xSql & ",M_部署.部署CD"
	xSql = xSql & ",M_部署.部署名称"
	xSql = xSql & ",ISNULL(M_管理区分.管理区分CD,0) AS 管理区分CD"
	xSql = xSql & ",ISNULL(M_管理区分.管理区分名称,'') AS 管理区分名称"	
	xSql = xSql & " "
	xSql = xSql & "FROM ((M_企業"
	xSql = xSql & " "
	xSql = xSql & "INNER JOIN B_応援F"
	xSql = xSql & " ON M_企業.企業CD = B_応援F.企業CD)"
	xSql = xSql & " "
	xSql = xSql & "INNER JOIN (SELECT * FROM M_店舗) AS M_店舗1"
	xSql = xSql & " ON (B_応援F.企業CD = M_店舗1.企業CD)"
	xSql = xSql & " AND (B_応援F.店舗CD = M_店舗1.店舗CD))"
	xSql = xSql & " "
	xSql = xSql & "INNER JOIN M_社員"
	xSql = xSql & " ON B_応援F.社員CD = M_社員.社員CD"
	xSql = xSql & " AND B_応援F.企業CD = M_社員.企業CD"
	xSql = xSql & " "
	xSql = xSql & "LEFT JOIN B_勤怠F"
	xSql = xSql & " ON ((B_応援F.企業CD = B_勤怠F.企業CD)"
	xSql = xSql & " AND (B_応援F.年月日 = B_勤怠F.年月日)"
	xSql = xSql & " AND (B_応援F.社員CD = B_勤怠F.社員CD))"
	xSql = xSql & " "
	xSql = xSql & "INNER JOIN (SELECT * FROM M_店舗) AS M_店舗2"
	xSql = xSql & " ON (B_勤怠F.企業CD = M_店舗2.企業CD)"
	xSql = xSql & " AND (B_勤怠F.店舗CD = M_店舗2.店舗CD)"
	xSql = xSql & " "
	xSql = xSql & "LEFT JOIN M_部署"
	xSql = xSql & " ON B_応援F.企業CD = M_部署.企業CD"
	xSql = xSql & " AND B_応援F.部署CD = M_部署.部署CD"
	xSql = xSql & " "
	xSql = xSql & "LEFT JOIN M_管理区分"
	xSql = xSql & " ON B_応援F.企業CD = M_管理区分.企業CD"
	xSql = xSql & " AND M_社員.管理区分 = M_管理区分.管理区分CD"
	xSql = xSql & " "
	
	if agSessionProcid <> "GBR023" then 	
		'if aglngKigyoCd = request("selKigyoAll") then
		if aglngKigyoCd = request("selKigyoAll") and CStr(request("selKigyoCnt")) <> "2" and aglngTenpoCd = "" then
			' FCザー、企業選択なし
			xSql = xSql & "WHERE"
			For xIdx = 0 to UBound(agKigyoAll)
				if xIdx > 0 then
					xSql = xSql & " OR"
				end if
				xSql = xSql & " ("
				xSql = xSql & " (B_応援F.企業CD = " & agKigyoAll(xIdx) & ")"
				xSql = xSql & " AND (B_応援F.年月日='" & agstrNengetu & "')"
'				if agKigyoAll(xIdx) <> agFcZerKigyoCd then
'					xSql = xSql & " AND M_店舗1.FCｻﾞｰ企業CD = " & agFcZerKigyoCd
'				end if
				if agSessionProcid = "GBR021" then
					' FCジー用
					xSql = xSql & " AND M_店舗1.FCｵｰﾅｰ企業CD = " & session("Wk_ComCd")
				elseif agSessionProcid = "GBR022" then
					if CStr(agKigyoAll(xIdx)) <> CStr(session("Wk_ComCd")) then
						' FCザー用
						xSql = xSql & " AND M_店舗1.FCｻﾞｰ企業CD = " & session("Wk_ComCd")
					end if
				end if					
				if agstrSyainCd <> "" then
					xSql = xSql & " AND B_応援F.社員CD = " & agstrSyainCd
				end if
				if agintJugyoinKbn = 0 then
					xSql = xSql & " AND M_社員.社員区分 = 0"
				elseif agintJugyoinKbn = 1 then
					xSql = xSql & " AND M_社員.社員区分 <> 0"
				end if
				xSql = xSql & ")"
			Next
		else
			if agSessionProcid = "GBR020" then
				xSql = xSql & "WHERE (B_応援F.企業CD = " & aglngKigyoCd & ")"
			else
				if aglngTenpoCd = "" then
					xSql = xSql & "WHERE (B_応援F.企業CD = " & aglngKigyoCd & ")"
				else
					xSql = xSql & "WHERE (B_応援F.企業CD = " & left(aglngTenpoCd,8) & ")"
				end if
			end if
			xSql = xSql & " AND (B_応援F.年月日='" & agstrNengetu & "')"
		' FCザー対応
		'	'FCオーナでログイン時
			if agSessionProcid = "GBR021" then
				' FCジー用
				xSql = xSql & " AND M_店舗1.FCｵｰﾅｰ企業CD = " & session("Wk_ComCd")
			elseif agSessionProcid = "GBR022" then
				' FCザー用
				if aglngTenpoCd = "" then
					if CStr(aglngKigyoCd) <> CStr(session("Wk_ComCd")) then
						xSql = xSql & " AND M_店舗1.FCｻﾞｰ企業CD = " & session("Wk_ComCd")
					end if
				else
					if CStr(left(aglngTenpoCd,8)) <> CStr(session("Wk_ComCd")) then
						xSql = xSql & " AND M_店舗1.FCｻﾞｰ企業CD = " & session("Wk_ComCd")
					end if
				end if
			else
				' 通常版
			end if
			
			if agstrSyainCd <> "" then
				xSql = xSql & " AND B_応援F.社員CD = " & agstrSyainCd & " "
		    end if
		    if aglngTenpoCd <> "" then
				if agSessionProcid = "GBR020" then
					xSql = xSql  & " AND B_応援F.店舗CD = " & aglngTenpoCd
				else
					xSql = xSql  & " AND B_応援F.店舗CD = " & right(aglngTenpoCd,4)
				end if
			else
				select case CStr(agSessionProcid)
				case "GBR021"
					' FCジー用
					xSql = xSql & " AND B_応援F.店舗CD IN ("
					xSql = xSql & "   SELECT 店舗CD FROM M_店舗 "
					xSql = xSql & "   WHERE 企業CD = " & aglngKigyoCd & " AND FCｵｰﾅｰ企業CD = " & SESSION("Wk_ComCd") & ") "
				case "GBR022"
					' FCザー用
					if CStr(aglngKigyoCd) <> CStr(session("Wk_ComCd")) then
						xSql = xSql & " AND B_応援F.店舗CD IN ("
						xSql = xSql & "   SELECT 店舗CD FROM M_店舗 "
						xSql = xSql & "   WHERE 企業CD = " & aglngKigyoCd & " AND FCｻﾞｰ企業CD = " & SESSION("Wk_ComCd") & ") "	
					end if
				end select
		    end if
		    if agintJugyoinKbn = 0 then
				xSql = xSql  & " AND M_社員.社員区分 = 0"
		    elseif agintJugyoinKbn = 1 then
				xSql = xSql  & " AND M_社員.社員区分 <> 0"
		    end if
		'2006/05/31 Ver 6.6.5 by T.Yoshimura----BEGIN
			if IsNull(agstrBusyoCD) = False and agstrBusyoCD <> "" then
				if InStr(agstrBusyoCD, "NOSELECT") = 0 then
					xSql = xSql & " AND B_勤怠F.部署CD IN (" & agstrBusyoCD & ")"
				end if
			end if
			if IsNull(agstrKanrikbnCD) = False and agstrKanrikbnCD <> "" then
				if InStr(agstrKanrikbnCD, "NOSELECT") = 0 then
					xSql = xSql & " AND M_社員.管理区分 IN (" & agstrKanrikbnCD & ")"
				end if
			end if
		end if
    else
        'SVR版　
		xSql = xSql & " INNER JOIN M_SVR担当店舗 "
		xSql = xSql & "   ON  M_店舗1.企業CD=M_SVR担当店舗.企業CD"
		xSql = xSql & "   AND M_店舗1.店舗CD=M_SVR担当店舗.店舗CD"
		xSql = xSql & " WHERE ﾛｸﾞｲﾝ企業CD=" & session("Wk_ComCd")
		xSql = xSql & "   AND ﾛｸﾞｲﾝﾕｰｻﾞID='" & session("LogonId") & "'"
		xSql = xSql & "   AND B_応援F.年月日='" & agstrNengetu & "' "

		if aglngTenpoCd <> "" then
			xSql = xSql  & " AND right('0000000' +convert(varchar,M_店舗1.企業CD),8)+"
			xSql = xSql  & "     right('000' +convert(varchar,M_店舗1.店舗CD),4) in ('" & aglngTenpoCd & "')"
		end if
		if agstrSyainCd <> "" then
			xSql = xSql & " AND B_応援F.社員CD = " & agstrSyainCd & " "
	    end if		
		if agintJugyoinKbn = 0 then
				xSql = xSql  & " AND M_社員.社員区分 = 0"
		elseif agintJugyoinKbn = 1 then
			xSql = xSql  & " AND M_社員.社員区分 <> 0"
		end if
		if IsNull(agstrBusyoCD) = False and agstrBusyoCD <> "" then
			if InStr(agstrBusyoCD, "NOSELECT") = 0 then
				xSql = xSql & " AND M_部署.部署CD IN (" & agstrBusyoCD & ")"
			end if
		end if
		if IsNull(agstrKanrikbnCD) = False and agstrKanrikbnCD <> "" then
			if InStr(agstrKanrikbnCD, "NOSELECT") = 0 then
				xSql = xSql & " AND M_管理区分.管理区分CD IN (" & agstrKanrikbnCD & ")"
			end if
		end if
	end if
    
	objConn.execute xSql,xCnt2
	
	if err<>0 then
		call csOutputLogTxt(err.number, "afInsWork_1(keisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gbr020")
		call asErrorHTML(99)
		exit Function
	end if	
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(5)
'☆☆☆　Satus表示　☆☆☆☆
	
	'--------------------------------------------------------------------
	'③B_応援Fから対象日データを抽出しワークに挿入(応援者[出])
	'--------------------------------------------------------------------
	xSql = "INSERT INTO SVB_勤怠一覧表 "
	xSql = xSql & "([SESSIONID], [作成日時]"
	xSql = xSql & ", [応援ﾌﾗｸﾞ]"
	xSql = xSql & ", [企業CD]"', [企業名称]"
	xSql = xSql & ", [社員CD], [社員CD表示], [氏名]"
	xSql = xSql & ", [年月日]"
	xSql = xSql & ", [曜日区分], [曜日]"
	xSql = xSql & ", [店舗CD1], [店舗名称1]"
	xSql = xSql & ", [店舗CD2], [店舗CD2表示], [店舗名称2]"
	xSql = xSql & ", [社員区分], [社員区分名]"
	xSql = xSql & ", [出勤区分], [出勤区分名]"
	xSql = xSql & ", [出勤時間], [退勤時間]"
	xSql = xSql & ", [応援開始時間], [応援終了時間]"
	xSql = xSql & ", [応援時間]"
	xSql = xSql & ", [応援単価1時間], [応援単価2時間], [応援単価3時間], [応援単価4時間]"
	xSql = xSql & ", [応援残業時間], [応援人件費]"
	xSql = xSql & ", [部署CD], [部署名称]"
	xSql = xSql & ", [管理区分CD], [管理区分名称]"
	xSql = xSql & ") "
	
	xSql = xSql & "SELECT "
	xSql = xSql &  "'" & agstrSessionID & "','" & agstrSystemDate & "',"
	xSql = xSql & "2 AS OEN_KBN,"
	xSql = xSql & "B_応援F.企業CD AS 企業CD,"' M_企業.企業略称 AS 企業名称,"
	xSql = xSql & "B_応援F.社員CD AS 社員CD, B_応援F.社員CD AS 社員CD表示, M_社員.氏名 AS 氏名,"
	xSql = xSql & "B_応援F.年月日 AS 年月日,"
	xSql = xSql & "DATEPART(WEEKDAY,B_応援F.年月日) AS 曜日区分,"
	xSql = xSql & "LEFT(DATENAME(WEEKDAY,B_応援F.年月日),1) AS 曜日,"
	xSql = xSql & "B_勤怠F.店舗CD AS 店舗CD2,M_店舗2.店舗名称 AS 店舗名称2,"
	'xSql = xSql & "B_応援F.店舗CD AS 店舗CD1,M_店舗1.店舗名称 AS 店舗名称1,"
	xSql = xSql & "B_応援F.店舗CD AS 店舗CD2,B_応援F.店舗CD AS 店舗CD2表示,': '+M_店舗1.店舗名称 AS 店舗名称2,"
	xSql = xSql & "M_社員.社員区分 AS 社員区分,"
	xSql = xSql & "(CASE WHEN M_社員.社員区分=0 THEN '社' ELSE"
	xSql = xSql & " (CASE WHEN M_社員.社員区分=1 THEN 'Ｐ' ELSE 'Ａ' END) END) AS 社員区分名"
	xSql = xSql & ",B_勤怠F.勤務区分"
	xSql = xSql & ",(CASE WHEN B_勤怠F.勤務区分=0 THEN '通常' ELSE"
	xSql = xSql & " (CASE WHEN B_勤怠F.勤務区分=1 THEN '休出' ELSE"
	xSql = xSql & " (CASE WHEN B_勤怠F.勤務区分=2 THEN '公休' ELSE"
	xSql = xSql & " (CASE WHEN B_勤怠F.勤務区分=3 THEN '有給' ELSE"
	xSql = xSql & " (CASE WHEN B_勤怠F.勤務区分=4 THEN '代休' ELSE"
	xSql = xSql & " (CASE WHEN B_勤怠F.勤務区分=5 THEN '欠勤' ELSE"
	xSql = xSql & " (CASE WHEN B_勤怠F.勤務区分=6 THEN '忌引' ELSE"
	xSql = xSql & " (CASE WHEN B_勤怠F.勤務区分=7 THEN '特休' ELSE"
	xSql = xSql & " (CASE WHEN B_勤怠F.勤務区分=8 THEN 'その他' ELSE"
	xSql = xSql & " (CASE WHEN B_勤怠F.勤務区分=9 THEN '半休' ELSE ''"
	xSql = xSql & " END) END) END) END) END) END) END) END) END) END) AS 勤務区分名"
	xSql = xSql & ",B_勤怠F.出勤時間,B_勤怠F.退勤時間"
	'応援開始時間がｾｯﾄされていない場合、ﾀﾞﾐｰKeyをｾｯﾄ
	xSql = xSql & ",ISNULL(B_応援F.応援開始時間,'  :  ') AS 応援開始時間"
	xSql = xSql & ",ISNULL(B_応援F.応援終了時間,'  :  ') AS 応援終了時間"
	xSql = xSql & ",B_応援F.実労働時間 AS 実労働時間"
	for xIdx = 1 to 4
		xSql = xSql & ",B_応援F.単価" & xIdx & "時間 AS 単価" & xIdx & "時間"
	next 
	xSql = xSql & ",B_応援F.残業時間 AS 残業時間"
	xSql = xSql & ",B_応援F.人件費 "
	xSql = xSql & ",M_部署.部署CD"
	xSql = xSql & ",M_部署.部署名称"
	xSql = xSql & ",ISNULL(M_管理区分.管理区分CD,0) AS 管理区分CD"
	xSql = xSql & ",ISNULL(M_管理区分.管理区分名称,'') AS 管理区分名称"
	
	xSql = xSql & " "
	xSql = xSql & "FROM ((M_企業"
	xSql = xSql & " "
	xSql = xSql & "INNER JOIN B_応援F"
	xSql = xSql & " ON M_企業.企業CD = B_応援F.企業CD)"
	xSql = xSql & " "
	xSql = xSql & "INNER JOIN (SELECT * FROM M_店舗) AS M_店舗1"
	xSql = xSql & " ON (B_応援F.企業CD = M_店舗1.企業CD)"
	xSql = xSql & " AND (B_応援F.店舗CD = M_店舗1.店舗CD))"
	xSql = xSql & " "
	xSql = xSql & "INNER JOIN M_社員"
	xSql = xSql & " ON B_応援F.社員CD = M_社員.社員CD"
	xSql = xSql & " AND B_応援F.企業CD = M_社員.企業CD"
	xSql = xSql & " "
	xSql = xSql & "LEFT JOIN B_勤怠F"
	xSql = xSql & " ON ((B_応援F.企業CD = B_勤怠F.企業CD)"
	xSql = xSql & " AND (B_応援F.年月日 = B_勤怠F.年月日)"
	xSql = xSql & " AND (B_応援F.社員CD = B_勤怠F.社員CD))"
	xSql = xSql & " "
	xSql = xSql & "INNER JOIN (SELECT * FROM M_店舗) AS M_店舗2"
	xSql = xSql & " ON (B_勤怠F.企業CD = M_店舗2.企業CD)"
	xSql = xSql & " AND (B_勤怠F.店舗CD = M_店舗2.店舗CD)"
	xSql = xSql & " "
	xSql = xSql & "LEFT JOIN M_部署"
	xSql = xSql & " ON B_応援F.企業CD = M_部署.企業CD"
	xSql = xSql & " AND B_応援F.部署CD = M_部署.部署CD"
	xSql = xSql & " "
	xSql = xSql & "LEFT JOIN M_管理区分"
	xSql = xSql & " ON B_応援F.企業CD = M_管理区分.企業CD"
	xSql = xSql & " AND M_社員.管理区分 = M_管理区分.管理区分CD"
	xSql = xSql & " "
	
	if agSessionProcid <> "GBR023" then
		'if aglngKigyoCd = request("selKigyoAll") then
		if aglngKigyoCd = request("selKigyoAll") and CStr(request("selKigyoCnt")) <> "2" and aglngTenpoCd = "" then
			' FCザー、企業選択なし
			xSql = xSql & " WHERE"
			For xIdx = 0 to UBound(agKigyoAll)
				if xIdx > 0 then
					xSql = xSql & " OR"
				end if
				xSql = xSql & " ("
				xSql = xSql & " (B_応援F.企業CD = " & agKigyoAll(xIdx) & ")"
				xSql = xSql & " AND (B_応援F.年月日='" & agstrNengetu & "')"
				if agSessionProcid = "GBR021" then
					' FCジー用
					xSql = xSql & " AND M_店舗2.FCｵｰﾅｰ企業CD = " & session("Wk_ComCd")
				elseif agSessionProcid = "GBR022" then
					if CStr(agKigyoAll(xIdx)) <> CStr(session("Wk_ComCd")) then
						' FCザー用
						xSql = xSql & " AND M_店舗2.FCｻﾞｰ企業CD = " & session("Wk_ComCd")
					end if
				end if					
				if agstrSyainCd <> "" then
					xSql = xSql & " AND B_応援F.社員CD = " & agstrSyainCd
				end if
				if agintJugyoinKbn = 0 then
					xSql = xSql & " AND M_社員.社員区分 = 0"
				elseif agintJugyoinKbn = 1 then
					xSql = xSql & " AND M_社員.社員区分 <> 0"
				end if
				xSql = xSql & ")"
			Next
		else
			if agSessionProcid = "GBR020" then
				xSql = xSql & "WHERE (B_応援F.企業CD = " & aglngKigyoCd & ")"
			else
				if aglngTenpoCd = "" then
					xSql = xSql & "WHERE (B_応援F.企業CD = " & aglngKigyoCd & ")"
				else
					xSql = xSql & "WHERE (B_応援F.企業CD = " & left(aglngTenpoCd,8) & ")"
				end if
			end if
			xSql = xSql & " AND (B_応援F.年月日='" & agstrNengetu & "')"
		' FCザー対応
		'	'FCオーナでログイン時
			if agSessionProcid = "GBR021" then
				' FCジー用
				xSql = xSql & " AND M_店舗2.FCｵｰﾅｰ企業CD = " & session("Wk_ComCd")
			elseif agSessionProcid = "GBR022" then
				' FCザー用
				if aglngTenpoCd = "" then
					if CStr(aglngKigyoCd) <> CStr(session("Wk_ComCd")) then
						xSql = xSql & " AND M_店舗2.FCｻﾞｰ企業CD = " & session("Wk_ComCd")
					end if
				else
					if CStr(left(aglngTenpoCd,8)) <> CStr(session("Wk_ComCd")) then
						xSql = xSql & " AND M_店舗2.FCｻﾞｰ企業CD = " & session("Wk_ComCd")
					end if
				end if
			else
				' 通常版
			end if
			
			if agstrSyainCd <> "" then
				xSql = xSql & " AND B_応援F.社員CD = " & agstrSyainCd & " "
		    end if
		    if aglngTenpoCd <> "" then
				if agSessionProcid = "GBR020" then
					xSql = xSql  & " AND B_勤怠F.店舗CD = " & aglngTenpoCd
				else
					xSql = xSql  & " AND B_勤怠F.店舗CD = " & right(aglngTenpoCd,4)
				end if
			else
				select case CStr(agSessionProcid)
				case "GBR021"
					' FCジー用
					xSql = xSql & " AND B_勤怠F.店舗CD IN ("
					xSql = xSql & "   SELECT 店舗CD FROM M_店舗 "
					xSql = xSql & "   WHERE 企業CD = " & aglngKigyoCd & " AND FCｵｰﾅｰ企業CD = " & SESSION("Wk_ComCd") & ") "
				case "GBR022"
					' FCザー用
					if CStr(aglngKigyoCd) <> CStr(session("Wk_ComCd")) then
						xSql = xSql & " AND B_勤怠F.店舗CD IN ("
						xSql = xSql & "   SELECT 店舗CD FROM M_店舗 "
						xSql = xSql & "   WHERE 企業CD = " & aglngKigyoCd & " AND FCｻﾞｰ企業CD = " & SESSION("Wk_ComCd") & ") "	
					end if
				end select
		    end if
		    if agintJugyoinKbn = 0 then
				xSql = xSql  & " AND M_社員.社員区分 = 0"
		    elseif agintJugyoinKbn = 1 then
				xSql = xSql  & " AND M_社員.社員区分 <> 0"
		    end if
			if IsNull(agstrBusyoCD) = False and agstrBusyoCD <> "" then
				if InStr(agstrBusyoCD, "NOSELECT") = 0 then
					xSql = xSql & " AND B_勤怠F.部署CD IN (" & agstrBusyoCD & ")"
				end if
			end if
			if IsNull(agstrKanrikbnCD) = False and agstrKanrikbnCD <> "" then
				if InStr(agstrKanrikbnCD, "NOSELECT") = 0 then
					xSql = xSql & " AND M_社員.管理区分 IN (" & agstrKanrikbnCD & ")"
				end if
			end if
		end if
    else
        'SVR版　
		xSql = xSql & " INNER JOIN M_SVR担当店舗 "
		xSql = xSql & "   ON  M_店舗2.企業CD=M_SVR担当店舗.企業CD"
		xSql = xSql & "   AND M_店舗2.店舗CD=M_SVR担当店舗.店舗CD"
		xSql = xSql & " WHERE ﾛｸﾞｲﾝ企業CD=" & session("Wk_ComCd")
		xSql = xSql & "   AND ﾛｸﾞｲﾝﾕｰｻﾞID='" & session("LogonId") & "'"
		xSql = xSql & "   AND B_応援F.年月日='" & agstrNengetu & "' "

		if aglngTenpoCd <> "" then
			xSql = xSql  & " AND right('0000000' +convert(varchar,M_店舗2.企業CD),8)+"
			xSql = xSql  & "     right('000' +convert(varchar,M_店舗2.店舗CD),4) in ('" & aglngTenpoCd & "')"
		end if
		if agstrSyainCd <> "" then
			xSql = xSql & " AND B_応援F.社員CD = " & agstrSyainCd & " "
	    end if		
		if agintJugyoinKbn = 0 then
				xSql = xSql  & " AND M_社員.社員区分 = 0"
		elseif agintJugyoinKbn = 1 then
			xSql = xSql  & " AND M_社員.社員区分 <> 0"
		end if
		if IsNull(agstrBusyoCD) = False and agstrBusyoCD <> "" then
			if InStr(agstrBusyoCD, "NOSELECT") = 0 then
				xSql = xSql & " AND M_部署.部署CD IN (" & agstrBusyoCD & ")"
			end if
		end if
		if IsNull(agstrKanrikbnCD) = False and agstrKanrikbnCD <> "" then
			if InStr(agstrKanrikbnCD, "NOSELECT") = 0 then
				xSql = xSql & " AND M_管理区分.管理区分CD IN (" & agstrKanrikbnCD & ")"
			end if
		end if
	end if
    
	objConn.execute xSql,xCnt3
	
	if err<>0 then
		call csOutputLogTxt(err.number, "afInsWork_1(keisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gbr020")
		call asErrorHTML(99)
		exit Function
	end if		

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(5)
'☆☆☆　Satus表示　☆☆☆☆
	
	'対象データ無し
	if xCnt1 + xCnt2 + xCnt3 = 0 then
		call asErrorHTML(1)
		afInsWork_1 = SQL_DATA_NONE
		exit Function
	end if
	
	'--------------------------------------------------------------------
	'④FC時、自企業店舗以外からの応援について、氏名、応援元をマスク
	'--------------------------------------------------------------------
	if xCnt2 > 0 then
		Dim xCnt4
		if agSessionProcid = "GBR021" then
			' FCジー用
			xSql = "UPDATE SVB_勤怠一覧表"
			xSql = xSql & " SET 氏名='＊＊＊＊＊＊＊＊',店舗名称2=': その他店舗'"
			xSql = xSql & " ,社員CD表示='****',店舗CD2表示='****'"
			xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
			xSql = xSql & " AND 作成日時 = '" & agstrSystemDate & "'"
			'xSql = xSql & " AND 店舗CD2 IN (SELECT 店舗CD FROM M_店舗"  'Rev10.2.19 ﾊﾞｸﾞ修正
			xSql = xSql & " AND right('0000000' +convert(varchar,企業CD),8)+"
			xSql = xSql & "     right('000' +convert(varchar,店舗CD2),4) IN ("
			xSql = xSql & "     SELECT right('0000000' +convert(varchar,企業CD),8)+"
			xSql = xSql & "     right('000' +convert(varchar,店舗CD),4) FROM M_店舗 "
			'if aglngKigyoCd = request("selKigyoAll") then
			if aglngKigyoCd = request("selKigyoAll") and CStr(request("selKigyoCnt")) <> "2" then
				' FCジー、企業選択なし
				xSql = xSql & " WHERE"
				xFlgFcZee = false
				For xIdx = 0 to UBound(agKigyoAll)
					if xFlgFcZee = true then
						xSql = xSql & " OR"
					end if
					xSql = xSql & " (企業CD=" & agKigyoAll(xIdx) & " AND FCｵｰﾅｰ企業CD<>" & agFcZerKigyoCd & ")"
					xFlgFcZee = true
				Next
			else
				xSql = xSql & " WHERE 企業CD=" & aglngKigyoCd & " AND FCｵｰﾅｰ企業CD<>" & agFcZeeKigyoCd
			end if
			xSql = xSql & ")"			
			xSql = xSql & " AND 応援ﾌﾗｸﾞ=1"
			objConn.execute xSql,xCnt4
			if err<>0 then
				call csOutputLogTxt(err.number, "afInsWork_1(keisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gbr020")
				call asErrorHTML(99)
				exit Function
			end if
		elseif agSessionProcid = "GBR022" and agFcZerKigyoCd <> "0" then
			' FCザー用
			xSql = "UPDATE SVB_勤怠一覧表"
			xSql = xSql & " SET 氏名='＊＊＊＊＊＊＊＊',店舗名称2=': その他店舗'"
			xSql = xSql & " ,社員CD表示='****',店舗CD2表示='****'"
			xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
			xSql = xSql & " AND 作成日時 = '" & agstrSystemDate & "'"
			'xSql = xSql & " AND 店舗CD2 IN (SELECT 店舗CD FROM M_店舗"  'Rev10.2.19 ﾊﾞｸﾞ修正
			xSql = xSql & " AND right('0000000' +convert(varchar,企業CD),8)+"
			xSql = xSql & "     right('000' +convert(varchar,店舗CD2),4) IN ("
			xSql = xSql & "     SELECT right('0000000' +convert(varchar,企業CD),8)+"
			xSql = xSql & "     right('000' +convert(varchar,店舗CD),4) FROM M_店舗 "
			'if aglngKigyoCd = request("selKigyoAll") then
			if aglngKigyoCd = request("selKigyoAll") and CStr(request("selKigyoCnt")) <> "2" then
				' FCザー、企業選択なし
				xSql = xSql & " WHERE"
				xFlgFcZee = false
				For xIdx = 0 to UBound(agKigyoAll)
					if xFlgFcZee = true then
						xSql = xSql & " OR"
					end if
					if agKigyoAll(xIdx) <> agFcZerKigyoCd then
						xSql = xSql & " (企業CD=" & agKigyoAll(xIdx) & " AND FCｻﾞｰ企業CD<>" & agFcZerKigyoCd & ")"
						xFlgFcZee = true
					end if
				Next
			else
				xSql = xSql & " WHERE 企業CD=" & aglngKigyoCd & " AND FCｻﾞｰ企業CD<>" & agFcZerKigyoCd
			end if
			xSql = xSql & ")"
			xSql = xSql & " AND 応援ﾌﾗｸﾞ=1"
			objConn.execute xSql,xCnt4
			if err<>0 then
				call csOutputLogTxt(err.number, "afInsWork_1(keisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gbr020")
				call asErrorHTML(99)
				exit Function
			end if
		
		elseif agSessionProcid = "GBR023" then
			xSql = "UPDATE SVB_勤怠一覧表"
			xSql = xSql & " SET 氏名='＊＊＊＊＊＊＊＊',店舗名称2=': その他店舗'"
			xSql = xSql & " ,社員CD表示='****',店舗CD2表示='****'"
			xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
			xSql = xSql & " AND 作成日時 = '" & agstrSystemDate & "'"
			xSql = xSql & " AND right('0000000' +convert(varchar,企業CD),8)+"
			xSql = xSql & "     right('000' +convert(varchar,店舗CD2),4) NOT IN ("
			xSql = xSql & "     SELECT right('0000000' +convert(varchar,企業CD),8)+"
			xSql = xSql & "     right('000' +convert(varchar,店舗CD),4) FROM M_SVR担当店舗 "
			xSql = xSql & "     WHERE ﾛｸﾞｲﾝ企業CD=" & session("Wk_ComCd")
			xSql = xSql & "       AND ﾛｸﾞｲﾝﾕｰｻﾞID='" & session("LogonId") & "')"
			xSql = xSql & " AND 応援ﾌﾗｸﾞ=1"
			objConn.execute xSql,xCnt4
			if err<>0 then
				call csOutputLogTxt(err.number, "afInsWork_1(keisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gbr020")
				call asErrorHTML(99)
				exit Function
			end if
		end if			
	end if
	'--------------------------------------------------------------------
	'⑤FC時、自企業店舗以外への応援について、応援先をマスク
	'--------------------------------------------------------------------
	if xCnt3 > 0 then
		Dim xCnt5
		if agSessionProcid = "GBR021" then
			' FCジー用
			xSql = "UPDATE SVB_勤怠一覧表"
			xSql = xSql & " SET 店舗名称2=': その他店舗'"
			xSql = xSql & " ,店舗CD2表示='****'"
			xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
			xSql = xSql & " AND 作成日時 = '" & agstrSystemDate & "'"
			'xSql = xSql & " AND 店舗CD2 IN (SELECT 店舗CD FROM M_店舗"  'Rev10.2.19 ﾊﾞｸﾞ修正
			xSql = xSql & " AND right('0000000' +convert(varchar,企業CD),8)+"
			xSql = xSql & "     right('000' +convert(varchar,店舗CD2),4) IN ("
			xSql = xSql & "     SELECT right('0000000' +convert(varchar,企業CD),8)+"
			xSql = xSql & "     right('000' +convert(varchar,店舗CD),4) FROM M_店舗 "
			'if aglngKigyoCd = request("selKigyoAll") then
			if aglngKigyoCd = request("selKigyoAll") and CStr(request("selKigyoCnt")) <> "2" then
				' FCジー、企業選択なし
				xSql = xSql & " WHERE"
				xFlgFcZee = false
				For xIdx = 0 to UBound(agKigyoAll)
					if xFlgFcZee = true then
						xSql = xSql & " OR"
					end if
					xSql = xSql & " (企業CD=" & agKigyoAll(xIdx) & " AND FCｵｰﾅｰ企業CD<>" & agFcZerKigyoCd & ")"
					xFlgFcZee = true
				Next
			else			
				xSql = xSql & " WHERE 企業CD=" & aglngKigyoCd & " AND FCｵｰﾅｰ企業CD<>" & agFcZeeKigyoCd
			end if
			xSql = xSql & ")"			
			xSql = xSql & " AND 応援ﾌﾗｸﾞ=2"
			objConn.execute xSql,xCnt5
			if err<>0 then
				call csOutputLogTxt(err.number, "afInsWork_1(keisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gbr020")
				call asErrorHTML(99)
				exit Function
			end if
		elseif agSessionProcid = "GBR022" and agFcZerKigyoCd <> "0" then
			' FCザー用
			xSql = "UPDATE SVB_勤怠一覧表"
			xSql = xSql & " SET 店舗名称2=': その他店舗'"
			xSql = xSql & " ,店舗CD2表示='****'"
			xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
			xSql = xSql & " AND 作成日時 = '" & agstrSystemDate & "'"
			'xSql = xSql & " AND 店舗CD2 IN (SELECT 店舗CD FROM M_店舗"  'Rev10.2.19 ﾊﾞｸﾞ修正
			xSql = xSql & " AND right('0000000' +convert(varchar,企業CD),8)+"
			xSql = xSql & "     right('000' +convert(varchar,店舗CD2),4) IN ("
			xSql = xSql & "     SELECT right('0000000' +convert(varchar,企業CD),8)+"
			xSql = xSql & "     right('000' +convert(varchar,店舗CD),4) FROM M_店舗 "
			
			'if aglngKigyoCd = request("selKigyoAll") then
			if aglngKigyoCd = request("selKigyoAll") and CStr(request("selKigyoCnt")) <> "2" then
				' FCザー、企業選択なし
				xSql = xSql & " WHERE"
				xFlgFcZee = false
				For xIdx = 0 to UBound(agKigyoAll)
					if xFlgFcZee = true then
						xSql = xSql & " OR"
					end if
					if agKigyoAll(xIdx) <> agFcZerKigyoCd then
						xSql = xSql & " (企業CD=" & agKigyoAll(xIdx) & " AND FCｻﾞｰ企業CD<>" & agFcZerKigyoCd & ")"
						xFlgFcZee = true
					end if
				Next
			else
				xSql = xSql & " WHERE 企業CD=" & aglngKigyoCd & " AND FCｻﾞｰ企業CD<>" & agFcZerKigyoCd
			end if
			xSql = xSql & ")"
			xSql = xSql & " AND 応援ﾌﾗｸﾞ=2"
			objConn.execute xSql,xCnt5
			if err<>0 then
				call csOutputLogTxt(err.number, "afInsWork_1(keisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gbr020")
				call asErrorHTML(99)
				exit Function
			end if
		elseif agSessionProcid = "GBR023" then
			xSql = "UPDATE SVB_勤怠一覧表"
			xSql = xSql & " SET 店舗名称2=': その他店舗'"
			xSql = xSql & " ,店舗CD2表示='****'"
			xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
			xSql = xSql & " AND 作成日時 = '" & agstrSystemDate & "'"
			xSql = xSql & " AND right('0000000' +convert(varchar,企業CD),8)+"
			xSql = xSql & "     right('000' +convert(varchar,店舗CD2),4) NOT IN ("
			xSql = xSql & "     SELECT right('0000000' +convert(varchar,企業CD),8)+"
			xSql = xSql & "     right('000' +convert(varchar,店舗CD),4) FROM M_SVR担当店舗 "
			xSql = xSql & "     WHERE ﾛｸﾞｲﾝ企業CD=" & session("Wk_ComCd")
			xSql = xSql & "       AND ﾛｸﾞｲﾝﾕｰｻﾞID='" & session("LogonId") & "')"
			xSql = xSql & " AND 応援ﾌﾗｸﾞ=2"
			objConn.execute xSql,xCnt5
			if err<>0 then
				call csOutputLogTxt(err.number, "afInsWork_1(keisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gbr020")
				call asErrorHTML(99)
				exit Function
			end if		
					
		end if
	end if
	
	'----------------------------------------------
	'⑥帳票表示設定を取得
	'----------------------------------------------
	Dim xstrJoinSql
	Dim xstrItemKigyoCD_L
	Dim xstrItemKigyoNM_L
	Dim xstrItemKigyoNM_R
	Dim xstrItemTenpoNM	
	
	If Not cfGetRptDispConf(trim(session("Wk_ComCd")), trim(session("Wk_BrcCd")), trim(session("wk_ComType")), "WK_店舗計", "企業CD", "店舗CD1" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoNM_R _
						, xstrItemTenpoNM, false) Then
		'エラー
		asDisplayMsg(99)
		Call csOutputLogTxt(err.number, "afUpdWK5(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error",Session("PROCID"))
		Exit Function
	End If	
	
	'--------------------------------------------------------------------
	'⑦店舗毎の合計ﾃﾞｰﾀと、企業表示情報をUPDATE
	'--------------------------------------------------------------------
	xSql = "UPDATE SVB_勤怠一覧表 set "
	xSql = xSql & " 勤怠時間店舗計=isnull(勤怠時間,0)"
	xSql = xSql & ",応援入時間店舗計=isnull(応援入時間,0)"
	xSql = xSql & ",応援出時間店舗計=isnull(応援出時間,0)"
	xSql = xSql & ",実働時間店舗計=isnull(勤怠時間,0)+isnull(応援入時間,0)-isnull(応援出時間,0)"
	xSql = xSql & ",勤怠人件費店舗計=isnull(勤怠人件費,0)"
	xSql = xSql & ",応援入人件費店舗計=isnull(応援入人件費,0)"
	xSql = xSql & ",応援出人件費店舗計=isnull(応援出人件費,0)"
	xSql = xSql & ",実働人件費店舗計=isnull(勤怠人件費,0)+isnull(応援入人件費,0)-isnull(応援出人件費,0)"

	xSql = xSql & ",企業CDL=" & xstrItemKigyoCD_L 
	xSql = xSql & ",企業名称L=" & xstrItemKigyoNM_L
	if right(session("ProcId"),1)="2" then 
		xSql = xSql & ",企業名称R=case when WK_店舗計.企業CD = " & session("Wk_ComCd") & " then '' else " & xstrItemKigyoNM_R & " end"
	else
		xSql = xSql & ",企業名称R=" & xstrItemKigyoNM_R
	end if		
	xSql = xSql & ",店舗名称1=" & xstrItemTenpoNM
	xSql = xSql & ",ｴﾗｰ= case when 応援ﾌﾗｸﾞ=0 "
	xSql = xSql & "       then case when 出勤区分<=1 and 実労働時間=0 then '*' else '' end"
	xSql = xSql & "       else case when (出勤区分<=1 and 応援時間=0) or 出勤区分>1 then '*' else '' end"
	xSql = xSql & "      end "
	xSql = xSql & " "
	xSql = xSql & "from ("
	xSql = xSql & "   select 企業CD,店舗CD1,"
	xSql = xSql & "   sum(実労働時間) as 勤怠時間,"
	xSql = xSql & "   sum(case when 応援ﾌﾗｸﾞ=1 then 応援時間 else 0 end) as 応援入時間,"
	xSql = xSql & "   sum(case when 応援ﾌﾗｸﾞ=2 then 応援時間 else 0 end) as 応援出時間,"
	xSql = xSql & "   sum(人件費) as 勤怠人件費,"
	xSql = xSql & "   sum(case when 応援ﾌﾗｸﾞ=1 then 応援人件費 else 0 end) as 応援入人件費,"
	xSql = xSql & "   sum(case when 応援ﾌﾗｸﾞ=2 then 応援人件費 else 0 end) as 応援出人件費 "
	xSql = xSql & "   from SVB_勤怠一覧表 "
	xSql = xSql & "   WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "     AND 作成日時 = '" & agstrSystemDate & "'"	
	xSql = xSql & "   group by 企業CD,店舗CD1 "
	xSql = xSql & ") WK_店舗計 "
	xSql = xSql & xstrJoinSql
	xSql = xSql & " "
	xSql = xSql & "WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "  AND 作成日時 = '" & agstrSystemDate & "'"	
	xSql = xSql & "  AND SVB_勤怠一覧表.企業CD=WK_店舗計.企業CD"
	xSql = xSql & "  AND SVB_勤怠一覧表.店舗CD1=WK_店舗計.店舗CD1"
	
	objConn.execute xSql,xCnt5
	if err<>0 then
		call csOutputLogTxt(err.number, "afInsWork_1(keisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gbr020")
		call asErrorHTML(99)
		exit Function
	end if	
	
	
	afInsWork_1 = SQL_SUCCESS
	
end function

function afInsWork_2()
'************************************************************************
'*  関数名      : afInsWork_2
'*  版数        : 001
'*  機能概要    : データ抽出(従業員別)
'*  引数        : 無し
'*  戻り値      : SQL_DATA_NONE･･･ﾃﾞｰﾀ無し,SQL_NG･･･ﾃﾞｰﾀﾍﾞｰｽｴﾗｰ,SQL_SUCCESS…成功
'*  備考        :
'*  更新履歴    : 2005/03/25 Ver 001 版数を001とする  by nishimura
'*              : 2006/06/05 Ver 6.6.5 検索条件追加
'*                                     FCザー対応 by T.Yoshimura
'*				: 2007/08/21 Rev 7.8.21 検索条件に「日付範囲指定」追加 by 田村
'*              : 2010/03/01 Rev 10.3.1 帳票SVF化、SVR対応、ﾚｽﾎﾟﾝｽUP（空行の挿入方法変更） by大庭
'*              : 2010/11/25 Rev 10.11.24 修正データ表示対応、勤務区分追加対応 by M.Iiduka
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xIdx
	Dim xHizuke
	
	Dim xstrJoinSql
	Dim xstrItemKigyoCD_L
	Dim xstrItemKigyoNM_L
	Dim xstrItemKigyoNM_R
	Dim xstrItemTenpoNM		
	
	On Error Resume Next
		
	afInsWork_2 = SQL_NG
	
	'----------------------------------------------
	'①帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(Trim(Session("wk_ComCD")), Trim(Session("wk_BrcCD")), trim(Session("wk_ComType")), "M_店舗", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoNM_R _
						, xstrItemTenpoNM, False) Then
		'エラー	
		call csOutputLogTxt(err.number, "afInsWork(meisai.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error","gbr180")
		call asErrorHTML(99)
		exit Function		
	End If	
	
	'--------------------------------------------------------------------
	'②B_勤怠Fから対象月度データを抽出しワークに挿入
	'--------------------------------------------------------------------
	xSql = "INSERT INTO [dbo].[SVB_勤怠一覧表]"
'	if search=1 then	'月度
'		xSql = xSql & " ([SESSIONID], [作成日時], [企業CD], [企業名称], [社員CD], [氏名], [月度], [期間], [年月日], [曜日区分], [曜日], [応援ﾌﾗｸﾞ], [店舗CD1], [店舗名称1], [店舗CD2], [店舗名称2], [社員区分], [社員区分名], [出勤区分], [出勤区分名], [出勤時間], [退勤時間], [休憩1開始時間], [休憩1終了時間], [休憩2開始時間], [休憩2終了時間], [休憩3開始時間], [休憩3終了時間], [実労働時間], [単価1時間], [単価2時間], [単価3時間], [単価4時間], [休憩時間], [残業時間], [早出時間], [人件費], [ｶｳﾝﾄ1], [ｶｳﾝﾄ2], [ｶｳﾝﾄ3],[ｶｳﾝﾄ1名称],[ｶｳﾝﾄ2名称],[ｶｳﾝﾄ3名称],[応援開始時間],[部署CD],[部署名称],[管理区分CD],[管理区分名称]) "
'	else				'日付範囲
'		xSql = xSql & " ([SESSIONID], [作成日時], [企業CD], [企業名称], [社員CD], [氏名], [期間], [年月日], [曜日区分], [曜日], [応援ﾌﾗｸﾞ], [店舗CD1], [店舗名称1], [店舗CD2], [店舗名称2], [社員区分], [社員区分名], [出勤区分], [出勤区分名], [出勤時間], [退勤時間], [休憩1開始時間], [休憩1終了時間], [休憩2開始時間], [休憩2終了時間], [休憩3開始時間], [休憩3終了時間], [実労働時間], [単価1時間], [単価2時間], [単価3時間], [単価4時間], [休憩時間], [残業時間], [早出時間], [人件費], [ｶｳﾝﾄ1], [ｶｳﾝﾄ2], [ｶｳﾝﾄ3],[ｶｳﾝﾄ1名称],[ｶｳﾝﾄ2名称],[ｶｳﾝﾄ3名称],[応援開始時間],[部署CD],[部署名称],[管理区分CD],[管理区分名称]) "
'	end if
	if search=1 then	'月度
		xSql = xSql & " ([SESSIONID], [作成日時], [企業CD], [企業CDL], [企業名称L], [企業名称R], [社員CD], [氏名], [月度], [期間], [年月日], [曜日区分], [曜日], [応援ﾌﾗｸﾞ], [店舗CD1], [店舗名称1], [店舗CD2], [店舗名称2], [社員区分], [社員区分名], [出勤区分], [出勤区分名], [出勤時間], [退勤時間], [休憩1開始時間], [休憩1終了時間], [休憩2開始時間], [休憩2終了時間], [休憩3開始時間], [休憩3終了時間], [実労働時間], [単価1時間], [単価2時間], [単価3時間], [単価4時間], [休憩時間], [残業時間], [早出時間], [人件費], [ｶｳﾝﾄ1], [ｶｳﾝﾄ2], [ｶｳﾝﾄ3],[ｶｳﾝﾄ1名称],[ｶｳﾝﾄ2名称],[ｶｳﾝﾄ3名称],[応援開始時間],[応援終了時間],[部署CD],[部署名称],[管理区分CD],[管理区分名称],[ｴﾗｰ],[修正ﾌﾗｸﾞ],[打刻なしﾌﾗｸﾞ]) "
	else				'日付範囲
		xSql = xSql & " ([SESSIONID], [作成日時], [企業CD], [企業CDL], [企業名称L], [企業名称R], [社員CD], [氏名], [期間], [年月日], [曜日区分], [曜日], [応援ﾌﾗｸﾞ], [店舗CD1], [店舗名称1], [店舗CD2], [店舗名称2], [社員区分], [社員区分名], [出勤区分], [出勤区分名], [出勤時間], [退勤時間], [休憩1開始時間], [休憩1終了時間], [休憩2開始時間], [休憩2終了時間], [休憩3開始時間], [休憩3終了時間], [実労働時間], [単価1時間], [単価2時間], [単価3時間], [単価4時間], [休憩時間], [残業時間], [早出時間], [人件費], [ｶｳﾝﾄ1], [ｶｳﾝﾄ2], [ｶｳﾝﾄ3],[ｶｳﾝﾄ1名称],[ｶｳﾝﾄ2名称],[ｶｳﾝﾄ3名称],[応援開始時間],[応援終了時間],[部署CD],[部署名称],[管理区分CD],[管理区分名称],[ｴﾗｰ],[修正ﾌﾗｸﾞ],[打刻なしﾌﾗｸﾞ]) "
	end if	
	xSql = xSql & "SELECT "
	xSql = xSql &  "'" & agstrSessionID & "','" & agstrSystemDate & "'"
'	xSql = xSql & ", B_勤怠F.企業CD", M_企業.企業略称"
	xSql = xSql & ", B_勤怠F.企業CD "
	xSql = xSql & ", " & xstrItemKigyoCD_L & " AS 企業CDL"
	xSql = xSql & ", " & xstrItemKigyoNM_L & " AS 企業名称L"
	if right(session("ProcId"),1)="2" then 
		xSql = xSql & ", case when B_勤怠F.企業CD=" & session("Wk_ComCd") & " then '' else "	 & xstrItemKigyoNM_R & " end AS 企業名称R"	
	else
		xSql = xSql & "," & xstrItemKigyoNM_R & " AS 企業名称R"
	end if	
	xSql = xSql & ", B_勤怠F.社員CD, M_社員.氏名"
	if search=1 then
		xSql = xSql & ",'" & agstrNengetu & "' AS 月度"
		xSql = xSql & ",CASE WHEN M_社員.社員区分 = 0 THEN "
		xSql = xSql & " dbo.fn_GetGetsudoHanni2( '" & agstrNengetu & "', M_勤怠基本.締日, M_勤怠基本.月度ﾌﾗｸﾞ) ELSE "
		xSql = xSql & " dbo.fn_GetGetsudoHanni2( '" & agstrNengetu & "', M_勤怠基本.締日PA, M_勤怠基本.月度ﾌﾗｸﾞPA) END AS 期間"
	else
		xSql = xSql & ",'" & agstrNengetu_S & agstrNengetu_E & "' AS 期間"
	end if
	xSql = xSql & ", B_勤怠F.年月日"
	xSql = xSql & ", DATEPART(WEEKDAY,B_勤怠F.年月日) AS 曜日区分"
	xSql = xSql & ", LEFT(DATENAME(WEEKDAY,B_勤怠F.年月日),1) AS 曜日"
	xSql = xSql & ", 0 AS 応援フラグ"
'	xSql = xSql & ", M_店舗.店舗CD, M_店舗.店舗名称"
	xSql = xSql & ", M_店舗.店舗CD," & xstrItemTenpoNM   & " AS 店舗名称"	
	xSql = xSql & ", 0,''"
	xSql = xSql & ", M_社員.社員区分"
	xSql = xSql & ", CASE WHEN M_社員.社員区分 = 0 THEN '社' ELSE"
	xSql = xSql & "  CASE WHEN M_社員.社員区分 = 1 THEN 'Ｐ' ELSE 'Ａ' END END AS 社員区分名"
	xSql = xSql & ", B_勤怠F.勤務区分"
	xSql = xSql & ",(CASE WHEN B_勤怠F.勤務区分=0 THEN '通常' ELSE"
	xSql = xSql & " (CASE WHEN B_勤怠F.勤務区分=1 THEN '休出' ELSE"
	xSql = xSql & " (CASE WHEN B_勤怠F.勤務区分=2 THEN '公休' ELSE"
	xSql = xSql & " (CASE WHEN B_勤怠F.勤務区分=3 THEN '有給' ELSE"
	xSql = xSql & " (CASE WHEN B_勤怠F.勤務区分=4 THEN '代休' ELSE"
	xSql = xSql & " (CASE WHEN B_勤怠F.勤務区分=5 THEN '欠勤' ELSE"
	xSql = xSql & " (CASE WHEN B_勤怠F.勤務区分=6 THEN '忌引' ELSE"
	xSql = xSql & " (CASE WHEN B_勤怠F.勤務区分=7 THEN '特休' ELSE"
	xSql = xSql & " (CASE WHEN B_勤怠F.勤務区分=8 THEN 'その他' ELSE"
	xSql = xSql & " (CASE WHEN B_勤怠F.勤務区分=9 THEN '半休' ELSE ''"
	xSql = xSql & " END) END) END) END) END) END) END) END) END) END) AS 勤務区分名"
	xSql = xSql & ", B_勤怠F.出勤時間, B_勤怠F.退勤時間"
	xSql = xSql & ", B_勤怠F.休憩1開始時間, B_勤怠F.休憩1終了時間"
	xSql = xSql & ", B_勤怠F.休憩2開始時間, B_勤怠F.休憩2終了時間"
	xSql = xSql & ", B_勤怠F.休憩3開始時間, B_勤怠F.休憩3終了時間"
	xSql = xSql & ", B_勤怠F.実労働時間 AS 実労働時間"
	for xIdx = 1 to 4
		xSql = xSql & ", B_勤怠F.単価" & xIdx & "時間 AS 単価" & xIdx & "時間"
	next 	
	xSql = xSql & ", B_勤怠F.休憩1時間 + B_勤怠F.休憩2時間 + B_勤怠F.休憩3時間 AS 休憩時間"
	xSql = xSql & ", B_勤怠F.残業時間 AS 残業時間"
	
	xSql = xSql & ", B_勤怠F.早出時間"
	
	xSql = xSql & ", B_勤怠F.人件費"
	xSql = xSql & ", B_勤怠F.ｶｳﾝﾄ1, B_勤怠F.ｶｳﾝﾄ2, B_勤怠F.ｶｳﾝﾄ3 "

'Rev10.2.19 ﾊﾞｸﾞ修正	
	xSql = xSql & ",case when isnull(M_勤怠基本.ｶｳﾝﾄ1名称,'')='' then 'ｶｳﾝﾄ1' else M_勤怠基本.ｶｳﾝﾄ1名称 end "
	xSql = xSql & ",case when isnull(M_勤怠基本.ｶｳﾝﾄ2名称,'')='' then 'ｶｳﾝﾄ2' else M_勤怠基本.ｶｳﾝﾄ2名称 end "
	xSql = xSql & ",case when isnull(M_勤怠基本.ｶｳﾝﾄ3名称,'')='' then 'ｶｳﾝﾄ3' else M_勤怠基本.ｶｳﾝﾄ3名称 end "

'	Dim	xIdx2
'	Dim	xFlgCntNm
'	xFlgCntNm = false
'	For xIdx2 = 0 to UBound(agCntNmData,2)
'		if CStr(agCntNmData(0,xIdx2)) = CStr(xWork_KaisyaCD) then
'			xSql = xSql & ",'" & agCntNmData(1,xIdx2) & "','" & agCntNmData(2,xIdx2) & "','" & agCntNmData(3,xIdx2) & "'"
'			xFlgCntNm = true
'			Exit For
'		end if
'	Next
'	if xFlgCntNm = false then
'		xSql = xSql & ",'" & agCntNmData(1,0) & "','" & agCntNmData(2,0) & "','" & agCntNmData(3,0) & "'"
'	end if
	'ﾀﾞﾐｰKey
	xSql = xSql & ",'  :  ' "
	xSql = xSql & ",'  :  ' "
	xSql = xSql & ",M_部署.部署CD"
	xSql = xSql & ",M_部署.部署名称"
	xSql = xSql & ",ISNULL(M_管理区分.管理区分CD,0) AS 管理区分CD"
	xSql = xSql & ",ISNULL(M_管理区分.管理区分名称,'') AS 管理区分名称"
	'ｴﾗｰ
	xSql = xSql & ",case when B_勤怠F.勤務区分<=1 "  '通常 or 休出
	xSql = xSql & "  then case when B_勤怠F.実労働時間 =0 then '*' else '' end"
	xSql = xSql & "  else case when B_勤怠F.実労働時間<>0 then '*' else '' end"
	xSql = xSql & " end as ｴﾗｰ "
	xSql = xSql & ",B_勤怠修正F.修正ﾌﾗｸﾞ"
	xSql = xSql & ",B_勤怠修正F.打刻なしﾌﾗｸﾞ"
	xSql = xSql & " "
	
	xSql = xSql & "FROM B_勤怠F"
	xSql = xSql & " "
	xSql = xSql & "LEFT JOIN M_勤怠基本"
	xSql = xSql & " ON B_勤怠F.企業CD = M_勤怠基本.企業CD"
	xSql = xSql & " "
	xSql = xSql & "LEFT JOIN M_社員"
	xSql = xSql & " ON B_勤怠F.企業CD = M_社員.企業CD"
	xSql = xSql & " AND B_勤怠F.社員CD = M_社員.社員CD"
	xSql = xSql & " "
	xSql = xSql & "LEFT JOIN M_企業"
	xSql = xSql & " ON B_勤怠F.企業CD = M_企業.企業CD"
	xSql = xSql & " "
	xSql = xSql & "LEFT JOIN M_店舗"
	xSql = xSql & " ON B_勤怠F.企業CD = M_店舗.企業CD"
	if agintHyojiShozoku = "0" then
		xSql = xSql & " AND (CASE WHEN"
		xSql = xSql & " (CASE WHEN 新店舗開始日 = '9999/99/99'"
		xSql = xSql & " THEN 1 ELSE DATEDIFF(day,GETDATE(),新店舗開始日)"
		xSql = xSql & " END) > 0"
		xSql = xSql & " THEN M_社員.店舗CD ELSE M_社員.新店舗CD"
		xSql = xSql & " END) = M_店舗.店舗CD"
	else
		xSql = xSql & " AND B_勤怠F.店舗CD = M_店舗.店舗CD"
	end if
	xSql = xSql & " "
	xSql = xSql & "LEFT JOIN M_部署"
	xSql = xSql & " ON B_勤怠F.企業CD = M_部署.企業CD"
	if agintHyojiShozoku = "0" then
		xSql = xSql & " AND (CASE WHEN"
		xSql = xSql & " (CASE WHEN 新店舗開始日 = '9999/99/99'"
		xSql = xSql & " THEN 1 ELSE DATEDIFF(day,GETDATE(),新店舗開始日)"
		xSql = xSql & " END) > 0"
		xSql = xSql & " THEN M_社員.部署CD ELSE M_社員.新部署CD"
		xSql = xSql & " END) = M_部署.部署CD"
	else
		xSql = xSql & " AND B_勤怠F.部署CD = M_部署.部署CD"
	end if
	xSql = xSql & " "
	xSql = xSql & "LEFT JOIN M_管理区分"
	xSql = xSql & " ON B_勤怠F.企業CD = M_管理区分.企業CD"
	xSql = xSql & " AND M_社員.管理区分 = M_管理区分.管理区分CD"
	xSql = xSql & " "
	xSql = xSql & "LEFT JOIN B_勤怠修正F"
	xSql = xSql & " ON B_勤怠F.企業CD = B_勤怠修正F.企業CD"
	xSql = xSql & " AND B_勤怠F.社員CD = B_勤怠修正F.社員CD"
	xSql = xSql & " AND B_勤怠F.年月日 = B_勤怠修正F.年月日"
	xSql = xSql & " "
	
	xSql = xSql & xstrJoinSql
	xSql = xSql & " "
	
	if agSessionProcid <> "GBR023" then 
	
		'if aglngKigyoCd = request("selKigyoAll") then
		if aglngKigyoCd = request("selKigyoAll") and CStr(request("selKigyoCnt")) <> "2" and aglngTenpoCd = "" then
			' FCザー、企業選択なし
			xSql = xSql & "WHERE"
			For xIdx = 0 to UBound(agKigyoAll)
				if xIdx > 0 then
					xSql = xSql & " OR"
				end if
				xSql = xSql & " ("
				xSql = xSql & " (B_勤怠F.企業CD = " & agKigyoAll(xIdx) & ")"
				if search=1 then
					xSql = xSql  & " AND CASE WHEN M_社員.社員区分 = 0"
					xSql = xSql  & " THEN dbo.fn_GetGetsudo(B_勤怠F.年月日, M_勤怠基本.締日, M_勤怠基本.月度ﾌﾗｸﾞ)"
					xSql = xSql  & " ELSE dbo.fn_GetGetsudo(B_勤怠F.年月日, M_勤怠基本.締日PA, M_勤怠基本.月度ﾌﾗｸﾞPA) END"
					xSql = xSql  & " = '" & agstrNengetu & "'"
				else
					xSql = xSql  & " AND B_勤怠F.年月日 BETWEEN '" & agstrNengetu_S & "' AND '" & agstrNengetu_E & "'" 
				end if
				if agSessionProcid = "GBR021" then
					' FCジー用
					xSql = xSql & " AND M_店舗.FCｵｰﾅｰ企業CD = " & session("Wk_ComCd")
				elseif agSessionProcid = "GBR022" then
					if CStr(agKigyoAll(xIdx)) <> CStr(session("Wk_ComCd")) then
						' FCザー用
						xSql = xSql & " AND M_店舗.FCｻﾞｰ企業CD = " & session("Wk_ComCd")
					end if
				end if				
				if agstrSyainCd <> "" then
					xSql = xSql & " AND B_勤怠F.社員CD = " & agstrSyainCd
				end if
				if agintJugyoinKbn = 0 then
					xSql = xSql & " AND M_社員.社員区分 = 0"
				elseif agintJugyoinKbn = 1 then
					xSql = xSql & " AND M_社員.社員区分 <> 0"
				end if
				xSql = xSql & ")"
			Next
		else
			if agSessionProcid = "GBR020" then
				xSql = xSql & "WHERE (B_勤怠F.企業CD = " & aglngKigyoCd & ")"
			else
				if aglngTenpoCd = "" then
					xSql = xSql & "WHERE (B_勤怠F.企業CD = " & aglngKigyoCd & ")"
				else
					xSql = xSql & "WHERE (B_勤怠F.企業CD = " & left(aglngTenpoCd,8) & ")"
				end if
			end if
			
			if search=1 then
				xSql = xSql  & " AND CASE WHEN M_社員.社員区分 = 0 THEN "
				xSql = xSql  & " dbo.fn_GetGetsudo(B_勤怠F.年月日, M_勤怠基本.締日, M_勤怠基本.月度ﾌﾗｸﾞ) ELSE "
				xSql = xSql  & " dbo.fn_GetGetsudo(B_勤怠F.年月日, M_勤怠基本.締日PA, M_勤怠基本.月度ﾌﾗｸﾞPA) END = '" & agstrNengetu & "'"
			else
				xSql = xSql  & " AND B_勤怠F.年月日 BETWEEN '" & agstrNengetu_S & "' AND '" & agstrNengetu_E & "'" 
			end if
		' FCザー対応
		'	'FCオーナでログイン時
			if agSessionProcid = "GBR021" then
				' FCジー用
				xSql = xSql & " AND M_店舗.FCｵｰﾅｰ企業CD = " & session("Wk_ComCd")
			elseif agSessionProcid = "GBR022" then
				' FCザー用
				if aglngTenpoCd = "" then
					if CStr(aglngKigyoCd) <> CStr(session("Wk_ComCd")) then
						xSql = xSql & " AND M_店舗.FCｻﾞｰ企業CD = " & session("Wk_ComCd")
					end if
				else
					if CStr(left(aglngTenpoCd,8)) <> CStr(session("Wk_ComCd")) then
						xSql = xSql & " AND M_店舗.FCｻﾞｰ企業CD = " & session("Wk_ComCd")
					end if
				end if
			else
				' 通常版
			end if
			
			if agstrSyainCd <> "" then
				xSql = xSql & " AND B_勤怠F.社員CD = " & agstrSyainCd & " "
		    end if
		    if aglngTenpoCd <> "" then
				if agSessionProcid = "GBR020" then
					xSql = xSql  & " AND M_店舗.店舗CD = " & aglngTenpoCd
				else
					xSql = xSql  & " AND M_店舗.店舗CD = " & right(aglngTenpoCd,4)
				end if
			else
				select case CStr(agSessionProcid)
				case "GBR021"
					' FCジー用
					xSql = xSql & " AND M_店舗.店舗CD IN ("
					xSql = xSql & "   SELECT 店舗CD FROM M_店舗 "
					xSql = xSql & "   WHERE 企業CD = " & aglngKigyoCd & " AND FCｵｰﾅｰ企業CD = " & SESSION("Wk_ComCd") & ") "
				case "GBR022"
					' FCザー用
					if CStr(aglngKigyoCd) <> CStr(session("Wk_ComCd")) then
						xSql = xSql & " AND M_店舗.店舗CD IN ("
						xSql = xSql & "   SELECT 店舗CD FROM M_店舗 "
						xSql = xSql & "   WHERE 企業CD = " & aglngKigyoCd & " AND FCｻﾞｰ企業CD = " & SESSION("Wk_ComCd") & ") "	
					end if
				end select
		    end if
		    if agintJugyoinKbn = 0 then
				xSql = xSql  & " AND M_社員.社員区分 = 0"
		    elseif agintJugyoinKbn = 1 then
				xSql = xSql  & " AND M_社員.社員区分 <> 0"
		    end if
			if IsNull(agstrBusyoCD) = False and agstrBusyoCD <> "" then
				if InStr(agstrBusyoCD, "NOSELECT") = 0 then
					xSql = xSql & " AND M_部署.部署CD IN (" & agstrBusyoCD & ")"
				end if
			end if
			if IsNull(agstrKanrikbnCD) = False and agstrKanrikbnCD <> "" then
				if InStr(agstrKanrikbnCD, "NOSELECT") = 0 then
					xSql = xSql & " AND M_管理区分.管理区分CD IN (" & agstrKanrikbnCD & ")"
				end if
			end if
		end if
	else
	'SVR版　
		xSql = xSql & " LEFT JOIN M_SVR担当店舗 "
		xSql = xSql & "   ON  M_店舗.企業CD=M_SVR担当店舗.企業CD"
		xSql = xSql & "   AND M_店舗.店舗CD=M_SVR担当店舗.店舗CD"
		xSql = xSql & " WHERE ﾛｸﾞｲﾝ企業CD=" & session("Wk_ComCd")
		xSql = xSql & "   AND ﾛｸﾞｲﾝﾕｰｻﾞID='" & session("LogonId") & "'"
		xSql = xSql & "   AND ("
		For xIdx = 0 to UBound(agKigyoAll)
			if xIdx > 0 then
				xSql = xSql & " OR"
			end if
			xSql = xSql & " ("
			xSql = xSql & " (B_勤怠F.企業CD = " & agKigyoAll(xIdx) & ")"
			if search=1 then
				xSql = xSql  & " AND CASE WHEN M_社員.社員区分 = 0"
				xSql = xSql  & " THEN dbo.fn_GetGetsudo(B_勤怠F.年月日, M_勤怠基本.締日, M_勤怠基本.月度ﾌﾗｸﾞ)"
				xSql = xSql  & " ELSE dbo.fn_GetGetsudo(B_勤怠F.年月日, M_勤怠基本.締日PA, M_勤怠基本.月度ﾌﾗｸﾞPA) END"
				xSql = xSql  & " = '" & agstrNengetu & "'"
			else
				xSql = xSql  & " AND B_勤怠F.年月日 BETWEEN '" & agstrNengetu_S & "' AND '" & agstrNengetu_E & "'" 
			end if
			xSql = xSql & ")"		
		next
		xSql = xSql & " )"
		if aglngTenpoCd <> "" then
			xSql = xSql  & " AND right('0000000' +convert(varchar,M_店舗.企業CD),8)+"
			xSql = xSql  & "     right('000' +convert(varchar,M_店舗.店舗CD),4) in ('" & aglngTenpoCd & "')"
		end if
		if agstrSyainCd <> "" then
			xSql = xSql & " AND B_勤怠F.社員CD = " & agstrSyainCd & " "
	    end if		
		if agintJugyoinKbn = 0 then
				xSql = xSql  & " AND M_社員.社員区分 = 0"
		elseif agintJugyoinKbn = 1 then
			xSql = xSql  & " AND M_社員.社員区分 <> 0"
		end if
		if IsNull(agstrBusyoCD) = False and agstrBusyoCD <> "" then
			if InStr(agstrBusyoCD, "NOSELECT") = 0 then
				xSql = xSql & " AND M_部署.部署CD IN (" & agstrBusyoCD & ")"
			end if
		end if
		if IsNull(agstrKanrikbnCD) = False and agstrKanrikbnCD <> "" then
			if InStr(agstrKanrikbnCD, "NOSELECT") = 0 then
				xSql = xSql & " AND M_管理区分.管理区分CD IN ('" & agstrKanrikbnCD & "')"
			end if
		end if
	
	end if		
	
	objConn.execute xSql,xCnt
	'エラー
	if err<>0 then
		call csOutputLogTxt(err.number, "afInsWork_2(keisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gbr020")
		call asErrorHTML(99)
		exit Function
	end if	
	'検索データ無し
	if xCnt = 0 then
		call asErrorHTML(1)
		afInsWork_2 = SQL_DATA_NONE
		exit Function
	end if

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(4)
	agProgcnt = 0
	agProgval = 0
'☆☆☆　Satus表示　☆☆☆☆
	
	'--------------------------------------------------------------------
	'②月度の空行作成
	'--------------------------------------------------------------------
	
	'ワーク抽出
	'xStr = "SELECT * FROM SVB_勤怠一覧表 "
	
	xStr = "SELECT 企業CD,企業名称L,isnull(convert(varchar,企業CDL),'null') 企業CDL,企業名称R,社員CD,氏名,期間,店舗CD1,店舗名称1"
	xStr = xStr & ",isnull(社員区分,0) 社員区分,社員区分名, 部署CD,部署名称,管理区分CD,管理区分名称,年月日 "
	xStr = xStr & ""
	xStr = xStr & " FROM SVB_勤怠一覧表 "
	xStr = xStr & " WHERE SESSIONID = '" & agstrSessionID & "'"
	xStr = xStr & " AND 作成日時 = '" & agstrSystemDate & "'"
	xStr = xStr & " ORDER BY 企業CD,店舗CD1,社員CD, 年月日"
	
    objRs.Open xStr, objConn
    
    '変数に格納
	xWork_KaisyaCD = objRs("企業CD")
	xWork_KaisyaCDL = objRs("企業CDL")
    xWork_KaisyaNmL = objRs("企業名称L")
    xWork_KaisyaNmR = objRs("企業名称R")
    xWork_SyainCd = objRs("社員CD")
    xWork_SyainNm = objRs("氏名")
    xWork_Date_Fr = cDate(left(objRs("期間"),10))
    xWork_Date_To = cDate(mid(objRs("期間"),11,10))
    xWork_TenpCd = objRs("店舗CD1")
    xWork_TenpNm = objRs("店舗名称1")
    xWork_SyainKbn = objRs("社員区分")
    xWork_SyainKbnNm = objRs("社員区分名")
	xWork_BushoCd = objRs("部署CD")
	xWork_BushoNm = objRs("部署名称")
	xWork_KanrikbnCd = objRs("管理区分CD")
	xWork_KanrikbnNm = objRs("管理区分名称")
    xWork_Date = xWork_Date_Fr
 
    do until objRs.EOF
        
        '企業or店舗or社員ブレイク
        if cstr(xWork_KaisyaCD) <> cstr(objRs("企業CD")) or _
				cstr(xWork_TenpCd) <> cstr(objRs("店舗CD1")) or _
				cstr(xWork_SyainCd) <> cstr(objRs("社員CD")) then
        
			do until format(xWork_Date,"yyyymmdd") > format(xWork_Date_To,"yyyymmdd")
				
				'空行作成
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
			xWork_KaisyaCD = objRs("企業CD")
			xWork_KaisyaCDL = objRs("企業CDL")
			xWork_KaisyaNmL = objRs("企業名称L")
			xWork_KaisyaNmR = objRs("企業名称R")
			xWork_SyainCd = objRs("社員CD")
			xWork_SyainNm = objRs("氏名")
			xWork_Date_Fr = cDate(left(objRs("期間"),10))
			xWork_Date_To = cDate(mid(objRs("期間"),11,10))
			xWork_TenpCd = objRs("店舗CD1")
			xWork_TenpNm = objRs("店舗名称1")
			xWork_SyainKbn = objRs("社員区分")
			xWork_SyainKbnNm = objRs("社員区分名")
			xWork_BushoCd = objRs("部署CD")
			xWork_BushoNm = objRs("部署名称")
			xWork_KanrikbnCd = objRs("管理区分CD")
			xWork_KanrikbnNm = objRs("管理区分名称")
			xWork_Date = xWork_Date_Fr
			xSqlYMD=""
			
		end if
			
		'日付ブレイク
		do until format(xWork_Date,"yyyymmdd") = format(objRs("年月日"),"yyyymmdd")
			
			'空行作成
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
	do until format(xWork_Date,"yyyymmdd") > format(xWork_Date_To,"yyyymmdd")
				
		'空行作成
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
	
	afInsWork_2 = SQL_SUCCESS
	
end function

function afInsWork_Karagyo_ALL(vSqlYMD)
'************************************************************************
'*  関数名      : afInsWork_Karagyo_ALL
'*  版数        : 001
'*  機能概要    : ワーク作成（空行）　
'*  引数        : vSqlYMD ：空行登録対象の日付抽出用SQL
'*  戻り値      : True:成功,False:失敗
'*  備考        :
'*  更新履歴　	: 2010/03/01 Rev 10.3.1 ﾚｽﾎﾟﾝｽ対応（空行を従業員ごとに一括登録） by大庭
'************************************************************************
	Dim xSql
	Dim xCnt
	
	on error resume next
	afInsWork_Karagyo_ALL = false
	
	if vSqlYMD = "" then
		afInsWork_Karagyo_ALL = True
		exit function
	end if
	
	'--------------------------------------------------------------------
	'ワークに空行(公休)を挿入
	'--------------------------------------------------------------------
	xSql = "INSERT INTO [dbo].[SVB_勤怠一覧表]"
	xSql = xSql & " ([SESSIONID], [作成日時], [企業CD], [企業CDL], [企業名称L], [企業名称R],"
	xSql = xSql & "  [社員CD], [氏名], [月度], [期間], [年月日], [曜日区分], [曜日], [応援ﾌﾗｸﾞ],"
	xSql = xSql & "  [店舗CD1], [店舗名称1], [店舗CD2], [店舗名称2], [社員区分], [社員区分名], "
	xSql = xSql & "  [出勤区分], [出勤区分名], [ｶｳﾝﾄ1名称], [ｶｳﾝﾄ2名称], [ｶｳﾝﾄ3名称],"
	xSql = xSql & "  [応援開始時間],[応援終了時間],[部署CD],[部署名称],[管理区分CD],[管理区分名称]) "
	xSql = xSql &  " select "
	xSql = xSql &  "'" & agstrSessionID & "','" & agstrSystemDate & "'"
	xSql = xSql & ", " & xWork_KaisyaCD & ", " & xWork_KaisyaCDL & ""
	xSql = xSql & ",'" & xWork_KaisyaNmL & "', '" & xWork_KaisyaNmR & "'"
	xSql = xSql & ", " & xWork_SyainCd & ", '" & xWork_SyainNm & "'"
	if search=1 then
		xSql = xSql & ",'" & agstrNengetu & "'"
	else	
		xSql = xSql & ",''"
	end if
	xSql = xSql & ",'" & xWork_Date_Fr & xWork_Date_To & "'"
	xSql = xSql & ",WK空行年月日.年月日"
	xSql = xSql & ", DATEPART(WEEKDAY,WK空行年月日.年月日)"
	xSql = xSql & ", LEFT(DATENAME(WEEKDAY,WK空行年月日.年月日),1)"
	xSql = xSql & ", 0"
	xSql = xSql & "," & xWork_TenpCd & ",'" & xWork_TenpNm & "'"
	xSql = xSql & ", 0,''"
	xSql = xSql & "," & xWork_SyainKbn & ",'" & xWork_SyainKbnNm & "'"
	xSql = xSql & ", 2,'公休'"	
	xSql = xSql & ",case when isnull(M_勤怠基本.ｶｳﾝﾄ1名称,'')='' then 'ｶｳﾝﾄ1' else M_勤怠基本.ｶｳﾝﾄ1名称 end "
	xSql = xSql & ",case when isnull(M_勤怠基本.ｶｳﾝﾄ2名称,'')='' then 'ｶｳﾝﾄ2' else M_勤怠基本.ｶｳﾝﾄ2名称 end "
	xSql = xSql & ",case when isnull(M_勤怠基本.ｶｳﾝﾄ3名称,'')='' then 'ｶｳﾝﾄ3' else M_勤怠基本.ｶｳﾝﾄ3名称 end "
	xSql = xSql & ",'  :  ' "
	xSql = xSql & ",'  :  ' "
	xSql = xSql & ", " & xWork_BushoCd & ", '" & xWork_BushoNm & "'"
	xSql = xSql & ", " & xWork_KanrikbnCd & ", '" & xWork_KanrikbnNm & "'"
	xSql = xSql  & " from (" & vSqlYMD & ") as WK空行年月日"
	xSql = xSql  & " left join M_勤怠基本"
	xSql = xSql  & "   ON M_勤怠基本.企業CD=" & xWork_KaisyaCD
   
	objConn.execute xSql,xCnt
	'エラー
	if err<>0 then
		call csOutputLogTxt(err.number, "afInsWork_Karagyo_ALL(keisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gbr020")
		call asErrorHTML(99)
		exit Function
	end if	

	afInsWork_Karagyo_ALL = true
	
end function

function asCreateShuseiData()
'************************************************************************
'*  関数名      : asCreateShuseiData
'*  版数        : 001
'*  機能概要    : 修正データ作成(B_勤怠修正Fがない場合、自動作成)　
'*  引数        : なし
'*  戻り値      : True:成功,False:失敗
'*  備考        :
'*  更新履歴　	: 2010/11/25 Rev 10.11.24 修正データ表示対応 by M.Iiduka
'************************************************************************
Dim xSql
Dim xIdx
Dim xIdx2
Dim xTemp
Dim xTempData()
Dim xRndKbn(1, 7)	'丸め区分((0,*):丸め単位 (1,*):丸め区分[0:切上,1:切捨])
Dim xMarume
Dim xUpdFlg1
Dim xUpdFlg2
	
	on error resume next
	asCreateShuseiData = false

	xSql = "SELECT B_勤怠F.企業CD,B_勤怠F.社員CD,B_勤怠F.年月日 "
	xSql = xSql & " ,B_勤怠F.打刻出勤時間,B_勤怠F.打刻退勤時間"
	xSql = xSql & " ,B_勤怠F.打刻休憩1開始時間,B_勤怠F.打刻休憩1終了時間"
	xSql = xSql & " ,B_勤怠F.打刻休憩2開始時間,B_勤怠F.打刻休憩2終了時間"
	xSql = xSql & " ,B_勤怠F.打刻休憩3開始時間,B_勤怠F.打刻休憩3終了時間"
	xSql = xSql & " ,B_勤怠F.出勤時間,B_勤怠F.退勤時間"
	xSql = xSql & " ,B_勤怠F.休憩1開始時間,B_勤怠F.休憩1終了時間"
	xSql = xSql & " ,B_勤怠F.休憩2開始時間,B_勤怠F.休憩2終了時間"
	xSql = xSql & " ,B_勤怠F.休憩3開始時間,B_勤怠F.休憩3終了時間"
	xSql = xSql & " ,M_勤怠基本.出勤時間,M_勤怠基本.休憩時間"
	xSql = xSql & " FROM SVB_勤怠一覧表"
	xSql = xSql & " INNER JOIN B_勤怠F"
	xSql = xSql & " ON SVB_勤怠一覧表.企業CD = B_勤怠F.企業CD"
	xSql = xSql & " AND SVB_勤怠一覧表.社員CD = B_勤怠F.社員CD"
	xSql = xSql & " AND SVB_勤怠一覧表.年月日 = B_勤怠F.年月日"
	xSql = xSql & " INNER JOIN M_勤怠基本"
	xSql = xSql & " ON SVB_勤怠一覧表.企業CD = M_勤怠基本.企業CD"
	xSql = xSql & " WHERE SVB_勤怠一覧表.SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & " AND SVB_勤怠一覧表.作成日時 = '" & agstrSystemDate & "'"
	xSql = xSql & " AND SVB_勤怠一覧表.修正ﾌﾗｸﾞ IS NULL"
   
	select case cfMkArraySearchData(xSql,xTemp,xTempData,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "asCreateShuseiData(keisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gbr020")
		call asErrorHTML(99)
		exit function
	case SQL_SUCCESS
		for xIdx = 0 to xTemp - 1
			'入力データを配列にセット
			xRndKbn(0, 0) = CInt(xTempData(19, xIdx))  '出勤
			xRndKbn(1, 0) = 0						   '切上げ
			xRndKbn(0, 1) = CInt(xTempData(19, xIdx))  '退勤
			xRndKbn(1, 1) = 1                          '切捨て
			xRndKbn(0, 2) = CInt(xTempData(20, xIdx))  '休憩1開始
			xRndKbn(1, 2) = 1                          '切捨て
			xRndKbn(0, 3) = CInt(xTempData(20, xIdx))  '休憩1終了
			xRndKbn(1, 3) = 0                          '切上げ
			xRndKbn(0, 4) = CInt(xTempData(20, xIdx))  '休憩2開始
			xRndKbn(1, 4) = 1                          '切捨て
			xRndKbn(0, 5) = CInt(xTempData(20, xIdx))  '休憩2終了
			xRndKbn(1, 5) = 0                          '切上げ	
			xRndKbn(0, 6) = CInt(xTempData(20, xIdx))  '休憩3開始
			xRndKbn(1, 6) = 1                          '切捨て
			xRndKbn(0, 7) = CInt(xTempData(20, xIdx))  '休憩3終了
			xRndKbn(1, 7) = 0                          '切上げ
			
			xUpdFlg1 = 0
			xUpdFlg2 = 0
			for xIdx2 = 0 to 7		
				'打刻時間の丸め処理
				xMarume = cfRoundTime(right(xTempData(xIdx2+3,xIdx),5), xRndKbn(0, xIdx2), xRndKbn(1, xIdx2))
				'打刻時間と入力時間のチェック処理
				call cfChangeTime(xMarume, xTempData(xIdx2+11,xIdx),xUpdFlg1,xUpdFlg2)
			next

			'更新ﾃﾞｰﾀを登録
			xSql = ""
			xSql = xSql & " INSERT INTO B_勤怠修正F ("
			xSql = xSql & " 企業CD, 社員CD, 年月日, 修正ﾌﾗｸﾞ, 打刻なしﾌﾗｸﾞ, ﾕｰｻﾞID, 更新日付)"
			xSql = xSql & " VALUES ("
			xSql = xSql & "" & xTempData(0,xIdx)
			xSql = xSql & ", " & xTempData(1,xIdx)
			xSql = xSql & ", '" & xTempData(2,xIdx) & "'"
			xSql = xSql & ", " & xUpdFlg1
			xSql = xSql & ", " & xUpdFlg2
			xSql = xSql & ", '" & session("LogonId") & "'"
			xSql = xSql & ", '" & cfSetDatetime & "')"
			'Inset処理
			objConn.execute xSql
			if err<>0 then
				'ﾛｸﾞ出力
				call csOutputLogTxt(err.number, "asCreateShuseiData(keisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gbr020")
				call asErrorHTML(99)
				exit function
			end if

		next
	end select
	
	'WKに修正ﾌﾗｸﾞ,打刻なしﾌﾗｸﾞを反映
	if xTemp>0 then
		xSql = ""
		xSql = xSql & " UPDATE SVB_勤怠一覧表 "
		xSql = xSql & " SET 修正ﾌﾗｸﾞ=B_勤怠修正F.修正ﾌﾗｸﾞ,打刻なしﾌﾗｸﾞ=B_勤怠修正F.打刻なしﾌﾗｸﾞ"
		xSql = xSql & " FROM SVB_勤怠一覧表"
		xSql = xSql & " LEFT JOIN B_勤怠修正F"
		xSql = xSql & "  ON SVB_勤怠一覧表.企業CD = B_勤怠修正F.企業CD"
		xSql = xSql & " AND SVB_勤怠一覧表.社員CD = B_勤怠修正F.社員CD"
		xSql = xSql & " AND SVB_勤怠一覧表.年月日 = B_勤怠修正F.年月日"
		xSql = xSql & " WHERE SVB_勤怠一覧表.SESSIONID = '" & agstrSessionID & "'"
		xSql = xSql & " AND SVB_勤怠一覧表.作成日時 = '" & agstrSystemDate & "'"
		xSql = xSql & " AND SVB_勤怠一覧表.修正ﾌﾗｸﾞ IS NULL"
		objConn.execute xSql
		if err<>0 then
			'ﾛｸﾞ出力
			call csOutputLogTxt(err.number, "asCreateShuseiData(keisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gbr020")
			call asErrorHTML(99)
			exit function
		end if
	end if
	
	asCreateShuseiData = true
	
end function

'function afInsWork_Karagyo()
''************************************************************************
''*  関数名      : afInsWork_Karagyo
''*  版数        : 001
''*  機能概要    : ワーク作成（空行）　
''*  引数        : 無し
''*  戻り値      : True:成功,False:失敗
''*  備考        :
''*  更新履歴    : 2005/03/25 Ver 001 版数を001とする  by nishimura
''*              : 2006/06/06 Ver 6.6.5 SQL修正 by T.Yoshimura
''*				: 2007/08/21 Rev 7.8.21 検索条件に「日付範囲指定」追加 by 田村
''************************************************************************
'	Dim xSql
'	Dim xCnt
'	
'	on error resume next
'	afInsWork_Karagyo = false
'	
'	'--------------------------------------------------------------------
'	'ワークに空行(公休)を挿入
'	'--------------------------------------------------------------------
'	xSql = "INSERT INTO [dbo].[SVB_勤怠一覧表]"
''	if search=1 then	'月度
''		xSql = xSql & " ([SESSIONID], [作成日時], [企業CD], [企業名称], [社員CD], [氏名], [月度], [期間], [年月日], [曜日区分], [曜日], [応援ﾌﾗｸﾞ], [店舗CD1], [店舗名称1], [店舗CD2], [店舗名称2], [社員区分], [社員区分名], [出勤区分], [出勤区分名], [ｶｳﾝﾄ1名称], [ｶｳﾝﾄ2名称], [ｶｳﾝﾄ3名称], [応援開始時間],[部署CD],[部署名称],[管理区分CD],[管理区分名称]) VALUES ("
''	else				'日付範囲
''		xSql = xSql & " ([SESSIONID], [作成日時], [企業CD], [企業名称], [社員CD], [氏名], [期間], [年月日], [曜日区分], [曜日], [応援ﾌﾗｸﾞ], [店舗CD1], [店舗名称1], [店舗CD2], [店舗名称2], [社員区分], [社員区分名], [出勤区分], [出勤区分名], [ｶｳﾝﾄ1名称], [ｶｳﾝﾄ2名称], [ｶｳﾝﾄ3名称], [応援開始時間],[部署CD],[部署名称],[管理区分CD],[管理区分名称]) VALUES ("
''	end if
'	if search=1 then	'月度
'		xSql = xSql & " ([SESSIONID], [作成日時], [企業CD], [社員CD], [氏名], [月度], [期間], [年月日], [曜日区分], [曜日], [応援ﾌﾗｸﾞ], [店舗CD1], [店舗名称1], [店舗CD2], [店舗名称2], [社員区分], [社員区分名], [出勤区分], [出勤区分名], [ｶｳﾝﾄ1名称], [ｶｳﾝﾄ2名称], [ｶｳﾝﾄ3名称], [応援開始時間],[部署CD],[部署名称],[管理区分CD],[管理区分名称]) VALUES ("
'	else				'日付範囲
'		xSql = xSql & " ([SESSIONID], [作成日時], [企業CD], [社員CD], [氏名], [期間], [年月日], [曜日区分], [曜日], [応援ﾌﾗｸﾞ], [店舗CD1], [店舗名称1], [店舗CD2], [店舗名称2], [社員区分], [社員区分名], [出勤区分], [出勤区分名], [ｶｳﾝﾄ1名称], [ｶｳﾝﾄ2名称], [ｶｳﾝﾄ3名称], [応援開始時間],[部署CD],[部署名称],[管理区分CD],[管理区分名称]) VALUES ("
'	end if	
'	xSql = xSql &  "'" & agstrSessionID & "','" & agstrSystemDate & "'"
'	xSql = xSql  & ", " & xWork_KaisyaCD & ""', '" & xWork_KaisyaNm & "'"
'	xSql = xSql  & ", " & xWork_SyainCd & ", '" & xWork_SyainNm & "'"
'	if search=1 then
'		xSql = xSql  & ",'" & agstrNengetu & "'"
'	end if
'	xSql = xSql  & ",'" & xWork_Date_Fr & xWork_Date_To & "'"
'	xSql = xSql  & ",'" & xWork_Date & "'"
'	xSql = xSql  & ", DATEPART(WEEKDAY,'" & xWork_Date & "')"
'	xSql = xSql  & ", LEFT(DATENAME(WEEKDAY,'" & xWork_Date & "'),1)"
'	xSql = xSql  & ", 0"
'	xSql = xSql  & "," & xWork_TenpCd & ",'" & xWork_TenpNm & "'"
'	xSql = xSql  & ", 0,''"
'	xSql = xSql  & "," & xWork_SyainKbn & ",'" & xWork_SyainKbnNm & "'"
'	xSql = xSql  & ", 2,'公休'"	
'	
'	Dim	xIdx2
'	Dim	xFlgCntNm
'	xFlgCntNm = false
'	For xIdx2 = 0 to UBound(agCntNmData,2)
'		if CStr(agCntNmData(0,xIdx2)) = CStr(xWork_KaisyaCD) then
'			xSql = xSql & ",'" & agCntNmData(1,xIdx2) & "','" & agCntNmData(2,xIdx2) & "','" & agCntNmData(3,xIdx2) & "'"
'			xFlgCntNm = true
'			Exit For
'		end if
'	Next
'	if xFlgCntNm = false then
'		xSql = xSql & ",'" & agCntNmData(1,0) & "','" & agCntNmData(2,0) & "','" & agCntNmData(3,0) & "'"
'	end if
'	'ﾀﾞﾐｰKey
'	xSql = xSql  & ",'  :  ' "
'	xSql = xSql  & ", " & xWork_BushoCd & ", '" & xWork_BushoNm & "'"
'	xSql = xSql  & ", " & xWork_KanrikbnCd & ", '" & xWork_KanrikbnNm & "'"
'	xSql = xSql  & ")"
'   
'	objConn.execute xSql,xCnt
'	'エラー
'	if err<>0 then
'		call csOutputLogTxt(err.number, "afInsWork_Karagyo(keisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gbr020")
'		call asErrorHTML(99)
'		exit Function
'	end if	
'
'	afInsWork_Karagyo = true
'	
'end function
'
'function afGetNoEmptyValue(inValue, defaultValue)
'	if IsNull(inValue) or IsEmpty(inValue) or inValue = "" then
'		afGetNoEmptyValue = defaultValue
'	else
'		afGetNoEmptyValue = inValue
'	end if
'end function
%>
