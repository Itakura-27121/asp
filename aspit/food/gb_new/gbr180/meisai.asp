<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名    : meisai.asp
'*  版数          : 001
'*  機能概要      : 明細画面を表示
'*  備考          :
'*  更新履歴　	  : 2008/07/11 Rev 8.7.11 新規作成  by M.Iiduka
'*  更新履歴　	  : 2010/02/16 Rev 10.2.16 帳票SVF化、SVR対応、ﾚｽﾎﾟﾝｽ対応（空行の登録方法変更） by大庭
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
	Dim search					'検索条件フラグ(1:月度 2:範囲指定)
	Dim agintJugyoinKbn			'社員区分
	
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
	
	'メイン
	call asMain
	
	'データベース切断
	call cfCloseDatabase
	
Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'DB接続
	if Not(cfConnectDatabase) then
		call asDisplayMsg(99)
		exit sub
	end if
	
	agintTenpoKbn = request("hidTenpoKbn")
	agintKintaiSyuseiKbn = request("hidKintaiKbn")
	
	search = request("selSearch")
	agintJugyoinKbn	= request("cbxJugyoin")
	agstrBusyoCD = request("selBusyoList")
	agstrKanrikbnCD = request("selKanriKbnList")
	
	agSessionProcid = SESSION("PROCID")
	'企業CD
	if agSessionProcid = "GBR181" then
		' FCジー用
		aglngKigyoCd = request("selKigyoList")
		agFcZerKigyoCd = request("selKigyoList")
		agFcZeeKigyoCd = request("selFcZeeKigyoList")
		if aglngKigyoCd = "0" then
			aglngKigyoCd = request("selKigyoAll")
			agKigyoAll = Split(request("selKigyoAll"), ",")
'			agFcZeeKigyoCd = "0"
		end if		
'		xSQL = "SELECT 企業略称 FROM M_企業 WHERE 企業CD = " & agFcZeeKigyoCd
'		select case cfGetSearchData(xSQL,agKigyoNm2,false)
'		case SQL_NG
'			call csOutputLogTxt(err.number, "asMain(meisai.asp):" & err.Description & "【SQL】" & xSQL, "Error","gbr180")
'			call asErrorHTML(99)
'			exit sub
'		case SQL_DATA_NONE
'			call asErrorHTML(0)
'			exit sub
'		end select
		
	elseif agSessionProcid = "GBR182" then
		' FCザー用
		aglngKigyoCd = request("selFcZeeKigyoList")
		agFcZerKigyoCd = request("selKigyoList")
		agFcZeeKigyoCd = request("selFcZeeKigyoList")
		if aglngKigyoCd = "0" then
			aglngKigyoCd = request("selKigyoAll")
			agKigyoAll = Split(request("selKigyoAll"), ",")
			agFcZeeKigyoCd = "0"
'			xSQL = "SELECT 企業略称 FROM M_企業 WHERE 企業CD = " & agFcZerKigyoCd
'			select case cfGetSearchData(xSQL,agKigyoNm2,false)
'			case SQL_NG
'				call csOutputLogTxt(err.number, "asMain(meisai.asp):" & err.Description & "【SQL】" & xSQL, "Error","gbr180")
'				call asErrorHTML(99)
'				exit sub
'			case SQL_DATA_NONE
'				call asErrorHTML(0)
'				exit sub
'			end select
		elseif aglngKigyoCd = agFcZerKigyoCd then
			aglngKigyoCd = agFcZerKigyoCd
			agFcZerKigyoCd = "0"
			agFcZeeKigyoCd = "0"
		else
'			xSQL = "SELECT 企業略称 FROM M_企業 WHERE 企業CD = " & agFcZerKigyoCd
'			select case cfGetSearchData(xSQL,agKigyoNm2,false)
'			case SQL_NG
'				call csOutputLogTxt(err.number, "asMain(meisai.asp):" & err.Description & "【SQL】" & xSQL, "Error","gbr180")
'				call asErrorHTML(99)
'				exit sub
'			case SQL_DATA_NONE
'				call asErrorHTML(0)
'				exit sub
'			end select
		end if
	elseif agSessionProcid = "GBR183" then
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
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_H()
	apcntStatus = 20
'☆☆☆　Satus表示　☆☆☆☆

	'レポート表示
	call asOpenRpt
	
end sub
%>

<%
Sub asOpenRpt()
'************************************************************************
'*  関数名      : Sub asOpenRpt() 
'*  版数        : 001
'*  機能概要    : レポート表示
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　	: 2008/07/11 Rev 8.7.11 新規作成  by M.Iiduka
'*  更新履歴　	: 2010/02/16 Rev 10.2.16 帳票SVF化、SVR対応 by大庭
'************************************************************************
	
	'******変数宣言******
	Dim apobjCommand		'ｺﾏﾝﾄﾞ
	Dim aplngCnt
	Dim apintIdx
	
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
	
	if agintTenpoKbn = 0 and agintKintaiSyuseiKbn = 1 and agstrSyainCd <> "" then
		xSQL = "SELECT 社員区分 FROM M_社員 WHERE 企業CD IN (" & aglngKigyoCd  & ") AND 社員CD = " & agstrSyainCd
		select case cfGetSearchData(xSQL,apSyainKbn,false)
		case SQL_NG
			call csOutputLogTxt(err.number, "asOpenRpt(meisai.asp):" & err.Description & "【SQL】" & xSQL, "Error","gbr180")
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
	if agstrSyainCd <> "" and aglngKigyoCd <> request("selKigyoAll") then

		xstr = "SELECT 氏名 FROM M_社員 WHERE 企業CD IN (" & aglngKigyoCd  & ") AND 社員CD = " & agstrSyainCd
		
		objRs.Open xStr,objConn
		if err<>0 then
			call csOutputLogTxt(err.number, "asOpenRpt(meisai.asp):" & err.Description & "【SQL】" & xstr, "Error","gbr180")
			call asErrorHTML(99)
			exit sub
		end if	
		if objRs.eof or objRs.bof then
			objRs.close			  '該当データ無し
			call asErrorHTML(1)
		%>
			<script Language="JavaScript">
					parent.fraList.idSyainNm.innerText = "";
			</script>
			<%	
			exit sub
		end if
		SyainNM = ""
		SyainNM = objRs("氏名")
		objRs.close
		%>
		<script Language="JavaScript">
			parent.fraList.idSyainNm.innerText = "<%=SyainNM%>";
		</script>
		<% 
	end if
		
	'★★★★★★★★★締日の存在チェック
	
	xStr = "SELECT * FROM M_勤怠基本 WHERE 企業CD IN (" & aglngKigyoCd  & ")"
	select case cfMkArraySearchData(xStr,aplngCnt,agCntNmData,false)
	case SQL_NG
		call csOutputLogTxt(err.number, "asOpenRpt(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gbr180")
		call asErrorHTML(99)
	case SQL_DATA_NONE
		call asErrorHTML(6)
		exit sub
	end select
		
	
	'ワーク作成
	if afInsWork <> SQL_SUCCESS then
		exit sub
	end if

	'◆ レポート表示(SVF使用) ◆
	If afReportHTML() = False Then
		Exit Sub
	End If


'	'ワーク抽出ＳＱＬ
'	xStr = "SELECT SVB_ﾀｲﾑｶｰﾄﾞ.* "
'	xStr = xStr & ", right('0000' + convert(varchar, 店舗CD), 8) + right('00000000' + convert(varchar, 社員CD), 8) AS 店舗社員CD"
'	if agSessionProcid = "GBR181" then
'		' FCジー用
'		xStr = xStr & ",'" & agFcZeeKigyoCd & "' KigyoCD2"
'		xStr = xStr & ",'企業(E)：" & agFcZeeKigyoCd & " " & agKigyoNm2 & "' KigyoCDNm2"
'	elseif agSessionProcid = "GBR182" and agFcZerKigyoCd <> "0" then
'		' FCザー用
'		xStr = xStr & ",'" & agFcZerKigyoCd & "' KigyoCD2"
'		xStr = xStr & ",'企業(R)：" & agFcZerKigyoCd & " " & agKigyoNm2 & "' KigyoCDNm2"
'	else
'		' 通常版
'		xStr = xStr & ",'' KigyoCD2"
'		xStr = xStr & ",'' KigyoCDNm2"
'	end if
'	xStr = xStr & " FROM SVB_ﾀｲﾑｶｰﾄﾞ"
'	xStr = xStr & " WHERE SESSIONID = '" & agstrSessionID & "'"
'	xStr = xStr & " AND 作成日時 = '" & agstrSystemDate & "'"
'	xStr = xStr & " ORDER BY 企業CD,店舗CD,社員CD,年月日"
'	
'☆☆☆　Satus表示　☆☆☆☆
'	call csSetPGSTATUS_Bar(5)
'☆☆☆　Satus表示　☆☆☆☆
	
'	'ｱｸﾃｨﾌﾞﾚﾎﾟｰﾄ作成
'	'★★★★ここから★★★★★
'On Error Resume Next
'	Set rptServer = server.CreateObject(AR2_COMMON & ".RptServer")
'
'	'デバッグ用のログを出力します。
'	rptServer.Debugging = false
'	rptServer.RPXName = ("gbr180.rpx")
'	rptServer.SQL=xstr
'	rptServer.CommandTime = RPT_TIMEOUT
'	rptServer.ConnectString = DB_CONNECTSTRING_ARPT
'	rptServer.RptPath = RPT_OUTPUT_PATH
'	rptServer.RpxPath = RPX_PATH
	'ﾊﾟﾗﾒｰﾀ指定(ﾍﾟｰｼﾞ・日付・時間・指定日・日付指定・出力区分)
'	rptServer.PagePtn = Request("hidPage")
'	rptServer.DatePtn = Request("hidDate")
'	rptServer.TimePtn = Request("hidTime")
'	'WebサーバーにRDFファイルを保存し、ファイル名を取得します。
'	fname = rptServer.SaveToRDFFile()
'
''☆☆☆　Satus表示　☆☆☆☆
'	call csSetPGSTATUS_F()
'	call csClsPGSTATUS()
''☆☆☆　Satus表示　☆☆☆☆
%>
<script language="javascript">
<!--//２重クリック防止
	//parent.fraCommand.afDisabled_Off();
//-->
</script>
<%
				
'	If  fname<>""  Then ' 成功
'		'操作監視履歴(検索終了)
'		if PG_KANSHI="ON" then
'			call cfSrchWriteEndLog(false,agstrSystemDate)
'		end if
'			
'		'ActiveX Controlのコードを作成します。
'		Call SendActiveXHTML2(false,"parent.fraCommand.afPreview();")
'			
'	Else '<!-- rptServer.RunReport() 失敗 -->
'			
'		Call SendRunReportError()
'	End If
'			
'	Set rptServer = Nothing
'
'	Call CloseAndCleanup()
'
'On Error GoTo 0
	'★★★★ここまで★★★★★	
	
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
	xSql = "select * , right('0000000' + convert(varchar, 企業CD), 8)+right('000' + convert(varchar, 店舗CD), 4) + right('0000000' + convert(varchar, 社員CD), 8) AS 改ページキー"
	if search=1 then
		xSql = xSql & ",left(月度,4)+'年'+ SUBSTRING(月度,6,2)+'月度　　' "
		xSql = xSql & " +'[' +left(期間,4) + '年' + SUBSTRING(期間,6,2) + '月' + SUBSTRING(期間,9,2) + '日～'"
		xSql = xSql & " +SUBSTRING(期間,11,4) + '年' + SUBSTRING(期間,16,2) + '月' + SUBSTRING(期間,19,2) + '日]' as 年月度"
	else
		xSql = xSql & ",left(期間,4) + '年' + SUBSTRING(期間,6,2) + '月' + SUBSTRING(期間,9,2) + '日～'"
		xSql = xSql & " +SUBSTRING(期間,11,4) + '年' + SUBSTRING(期間,16,2) + '月' + SUBSTRING(期間,19,2) + '日' as 年月度"
	end if
	xSql = xSql & " FROM SVB_ﾀｲﾑｶｰﾄﾞ"
	xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & " AND 作成日時 = '" & agstrSystemDate & "'"
	xSql = xSql & " ORDER BY case when 企業CD=" & SESSION("Wk_ComCd") & " then 0 else 企業CD end,店舗CD,社員CD,年月日"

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
	xobjSvf.pLayoutFileName = "gbr180.xml"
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
	parent.fraCommand.afDisabled_Off();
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
function afInsWork()
'************************************************************************
'*  関数名      : afInsWork
'*  版数        : 001
'*  機能概要    : データ抽出
'*  引数        : 無し
'*  戻り値      : SQL_DATA_NONE･･･ﾃﾞｰﾀ無し,SQL_NG･･･ﾃﾞｰﾀﾍﾞｰｽｴﾗｰ,SQL_SUCCESS…成功
'*  備考        :
'*  更新履歴　	: 2008/07/11 Rev 8.7.11 新規作成  by M.Iiduka
'*  更新履歴　	: 2010/02/16 Rev 10.2.16 帳票SVF化、ﾚｽﾎﾟﾝｽ対応（空行を従業員ごとに一括登録） by大庭
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xIdx
	Dim xHizuke
	Dim xCount      'WK取得データカウント
	Dim xKinmu()    'WK取得データ配列
	
	Dim xstrJoinSql
	Dim xstrItemKigyoCD_L
	Dim xstrItemKigyoNM_L
	Dim xstrItemKigyoNM_R
	Dim xstrItemTenpoNM	
	
	Dim xSqlYMD
	
	On Error Resume Next
		
	afInsWork = SQL_NG
	
	'----------------------------------------------
	'　帳票表示設定を取得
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
	'①B_勤怠Fから対象月度データを抽出しワークに挿入
	'--------------------------------------------------------------------
	xSql = "INSERT INTO SVB_ﾀｲﾑｶｰﾄﾞ"
'	xSql = xSql & " ([SESSIONID], [作成日時], [企業CD], [企業名称], [社員CD], [氏名]"
'	xSql = xSql & " , [月度], [期間], [年月日], [曜日区分], [曜日], [店舗CD], [店舗名称], [社員区分], [社員区分名]"
'	xSql = xSql & " , [月度], [期間], [年月日], [曜日区分], [曜日], [店舗CD], [店舗名称], [社員区分], [社員区分名]"	

	xSql = xSql & " ([SESSIONID], [作成日時], [企業CD] "
	xSql = xSql & " , [企業CDL], [企業名称L], [企業名称R],[店舗CD], [店舗名称]"
	xSql = xSql & " , [社員CD], [氏名],[月度], [期間], [年月日], [曜日区分], [曜日], [社員区分], [社員区分名]"	
	
	xSql = xSql & " , [出勤区分], [出勤区分名], [打刻出勤時間], [打刻退勤時間]"
	xSql = xSql & " , [打刻休憩1開始時間], [打刻休憩1終了時間], [打刻休憩2開始時間], [打刻休憩2終了時間], [打刻休憩3開始時間], [打刻休憩3終了時間]"
	xSql = xSql & " , [部署CD],[部署名称],[管理区分CD],[管理区分名称]) "
	xSql = xSql & "SELECT "
	xSql = xSql &  "'" & agstrSessionID & "','" & agstrSystemDate & "'"

'	xSql = xSql & ",B_勤怠F.企業CD, M_企業.企業略称"

	xSql = xSql & ",B_勤怠F.企業CD "
	xSql = xSql & "," & xstrItemKigyoCD_L & " AS 企業CDL"
	xSql = xSql & "," & xstrItemKigyoNM_L & " AS 企業名称L"
	if right(session("ProcId"),1)="2" then 
		xSql = xSql & ",case when B_勤怠F.企業CD=" & session("Wk_ComCd") & " then '' else "	 & xstrItemKigyoNM_R & " end AS 企業名称R"
	else
		xSql = xSql & "," & xstrItemKigyoNM_R & " AS 企業名称R"
	end if
	xSql = xSql & ",M_店舗.店舗CD," & xstrItemTenpoNM   & " AS 店舗名称"	
	xSql = xSql & ",B_勤怠F.社員CD, M_社員.氏名"
	if search=1 then
		xSql = xSql & ",'" & agstrNengetu & "' AS 月度"
		xSql = xSql & ",CASE WHEN M_社員.社員区分 = 0 THEN "
		xSql = xSql & " dbo.fn_GetGetsudoHanni2( '" & agstrNengetu & "', M_勤怠基本.締日, M_勤怠基本.月度ﾌﾗｸﾞ) ELSE "
		xSql = xSql & " dbo.fn_GetGetsudoHanni2( '" & agstrNengetu & "', M_勤怠基本.締日PA, M_勤怠基本.月度ﾌﾗｸﾞPA) END AS 期間"
	else
		xSql = xSql & ",'' AS 月度"
		xSql = xSql & ",'" & agstrNengetu_S & agstrNengetu_E & "' AS 期間"
	end if
	xSql = xSql & ",B_勤怠F.年月日"
	xSql = xSql & ",DATEPART(WEEKDAY,B_勤怠F.年月日) AS 曜日区分"
	xSql = xSql & ",LEFT(DATENAME(WEEKDAY,B_勤怠F.年月日),1) AS 曜日"
'	xSql = xSql & ",M_店舗.店舗CD, M_店舗.店舗名称"
	xSql = xSql & ",M_社員.社員区分"
	xSql = xSql & ",CASE WHEN M_社員.社員区分 = 0 THEN '社' ELSE"
	xSql = xSql & " CASE WHEN M_社員.社員区分 = 1 THEN 'Ｐ' ELSE 'Ａ' END END AS 社員区分名"
	xSql = xSql & ",B_勤怠F.勤務区分"
	xSql = xSql & ",(CASE WHEN B_勤怠F.勤務区分=0 THEN '通常' ELSE"
	xSql = xSql & " (CASE WHEN B_勤怠F.勤務区分=1 THEN '休出' ELSE"
	xSql = xSql & " (CASE WHEN B_勤怠F.勤務区分=2 THEN '公休' ELSE"
	xSql = xSql & " (CASE WHEN B_勤怠F.勤務区分=3 THEN '有給' ELSE"
	xSql = xSql & " (CASE WHEN B_勤怠F.勤務区分=4 THEN '代休' ELSE"
	xSql = xSql & " (CASE WHEN B_勤怠F.勤務区分=5 THEN '欠勤' ELSE '忌引'"
	xSql = xSql & " END) END) END) END) END) END) AS 勤務区分名"
	xSql = xSql & ",RIGHT(B_勤怠F.打刻出勤時間,5), RIGHT(B_勤怠F.打刻退勤時間,5)"
	xSql = xSql & ",ISNULL(RIGHT(B_勤怠F.打刻休憩1開始時間,5),''),ISNULL(RIGHT(B_勤怠F.打刻休憩1終了時間,5),'')"
	xSql = xSql & ",ISNULL(RIGHT(B_勤怠F.打刻休憩2開始時間,5),''),ISNULL(RIGHT(B_勤怠F.打刻休憩2終了時間,5),'')"
	xSql = xSql & ",ISNULL(RIGHT(B_勤怠F.打刻休憩3開始時間,5),''),ISNULL(RIGHT(B_勤怠F.打刻休憩3終了時間,5),'')"
	xSql = xSql & ",M_部署.部署CD"
	xSql = xSql & ",M_部署.部署名称"
	xSql = xSql & ",ISNULL(M_管理区分.管理区分CD,0) AS 管理区分CD"
	xSql = xSql & ",ISNULL(M_管理区分.管理区分名称,'') AS 管理区分名称"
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
	xSql = xSql & " AND M_社員.管理区分 = M_管理区分.管理区分CD "
	
	xSql = xSql & xstrJoinSql
	xSql = xSql & " "
	
	if agSessionProcid <> "GBR183" then 

		if aglngKigyoCd = request("selKigyoAll") then
			' FCザー、企業選択なし
			xSql = xSql & "WHERE ("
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
				'if agKigyoAll(xIdx) <> agFcZerKigyoCd then
				'	xSql = xSql & " AND M_店舗.FCｻﾞｰ企業CD = " & agFcZerKigyoCd
				'end if
				if agSessionProcid = "GBR181" then
					' FCジー用
					xSql = xSql & " AND M_店舗.FCｵｰﾅｰ企業CD = " & agFcZeeKigyoCd
				elseif agSessionProcid = "GBR182" and agKigyoAll(xIdx) <> agFcZerKigyoCd then
					' FCザー用
					xSql = xSql & " AND M_店舗.FCｻﾞｰ企業CD = " & agFcZerKigyoCd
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
			xSql = xSql & ")"
		else
			xSql = xSql  & "WHERE B_勤怠F.企業CD = " & aglngKigyoCd
			if search=1 then
				xSql = xSql  & " AND CASE WHEN M_社員.社員区分 = 0 THEN "
				xSql = xSql  & " dbo.fn_GetGetsudo(B_勤怠F.年月日, M_勤怠基本.締日, M_勤怠基本.月度ﾌﾗｸﾞ) ELSE "
				xSql = xSql  & " dbo.fn_GetGetsudo(B_勤怠F.年月日, M_勤怠基本.締日PA, M_勤怠基本.月度ﾌﾗｸﾞPA) END = '" & agstrNengetu & "'"
			else
				xSql = xSql  & " AND B_勤怠F.年月日 BETWEEN '" & agstrNengetu_S & "' AND '" & agstrNengetu_E & "'" 
			end if
		' FCザー対応
		'	'FCオーナでログイン時
			if agSessionProcid = "GBR181" then
				' FCジー用
				xSql = xSql & " AND M_店舗.FCｵｰﾅｰ企業CD = " & agFcZeeKigyoCd
			elseif agSessionProcid = "GBR182" and agFcZerKigyoCd <> "0" then
				' FCザー用
				xSql = xSql & " AND M_店舗.FCｻﾞｰ企業CD = " & agFcZerKigyoCd
			else
				' 通常版
			end if
			
			if agstrSyainCd <> "" then
				xSql = xSql & " AND B_勤怠F.社員CD = " & agstrSyainCd & " "
		    end if
		    if aglngTenpoCd <> "" then
				xSql = xSql  & " AND M_店舗.店舗CD = " & aglngTenpoCd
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
			xSql = xSql  & "     right('000' +convert(varchar,M_店舗.店舗CD),4) in ('" & trim(aglngTenpoCd) & "')"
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
	xSql = xSql & " AND (B_勤怠F.打刻出勤時間 is not null OR B_勤怠F.打刻退勤時間 is not null"
	xSql = xSql & " OR B_勤怠F.打刻出勤時間 <> '' OR B_勤怠F.打刻退勤時間 <> '')"
	
	objConn.execute xSql,xCnt
	'エラー
	if err<>0 then
'		CALL csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call csOutputLogTxt(err.number, "afInsWork(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gbr180")
		call asErrorHTML(99)
		exit Function
	else
'		CALL csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if	
	'検索データ無し
	if xCnt = 0 then
		call asErrorHTML(1)
		afInsWork = SQL_DATA_NONE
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
	xStr = "SELECT 企業CD,企業名称L,社員CD,氏名,期間,店舗CD,店舗名称"
	xStr = xStr & ",isnull(社員区分,0) 社員区分,社員区分名, 部署CD,部署名称,管理区分CD,管理区分名称,年月日 "
	xStr = xStr & ",isnull(convert(varchar,企業CDL),'null') 企業CDL,企業名称R"
	xStr = xStr & " FROM SVB_ﾀｲﾑｶｰﾄﾞ "
	xStr = xStr & " WHERE SESSIONID = '" & agstrSessionID & "'"
	xStr = xStr & " AND 作成日時 = '" & agstrSystemDate & "'"
	xStr = xStr & " ORDER BY 企業CD, 店舗CD,社員CD, 年月日"
	
	Select Case cfMkArraySearchData(xStr,xCount,xKinmu,false)
	case SQL_NG
		call csOutputLogTxt(err.number, "afInsWork(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gbr180")
		call asErrorHTML(99)
		exit function
	end select
    
    '変数に格納
	xWork_KaisyaCD = xKinmu(0,0)
    xWork_KaisyaCDL = xKinmu(14,0)
    xWork_KaisyaNmL = xKinmu(1,0)
    xWork_KaisyaNmR = xKinmu(15,0)
    xWork_SyainCd = xKinmu(2,0)
    xWork_SyainNm = xKinmu(3,0)
    xWork_Date_Fr = cDate(left(xKinmu(4,0),10))
    xWork_Date_To = cDate(mid(xKinmu(4,0),11,10))
    xWork_TenpCd = xKinmu(5,0)
    xWork_TenpNm = xKinmu(6,0)
    xWork_SyainKbn = xKinmu(7,0)
    xWork_SyainKbnNm = xKinmu(8,0)
	xWork_BushoCd = xKinmu(9,0)
	xWork_BushoNm = xKinmu(10,0)
	xWork_KanrikbnCd = xKinmu(11,0)
	xWork_KanrikbnNm = xKinmu(12,0)
    xWork_Date = xWork_Date_Fr
    xSqlYMD = ""
 
    For xIdx = 0 to xCount - 1
        
        '企業or店舗or社員ブレイク
        if cstr(xWork_KaisyaCD) <> cstr(xKinmu(0,xIdx)) or cstr(xWork_TenpCd) <> cstr(xKinmu(5,xIdx)) or cstr(xWork_SyainCd) <> cstr(xKinmu(2,xIdx)) then
        
			do until format(xWork_Date,"yyyymmdd") > format(xWork_Date_To,"yyyymmdd")
				
				'空行作成
				'if afInsWork_Karagyo = false then
				'	exit function
				'end if
				
				if xSqlYMD = "" then 
					xSqlYMD = "select '" & format(xWork_Date,"yyyy/mm/dd") & "' 年月日"
				else					
					xSqlYMD = xSqlYMD & " union select '" & format(xWork_Date,"yyyy/mm/dd") & "'"
				end if 		
				
				'1日加算
				xWork_Date = DateAdd("d",1,xWork_Date)
								
			loop

			'空行一括作成
			if afInsWork_Karagyo_ALL(xSqlYMD)  = false then
				exit function
			end if
			
			'変数に格納
			xWork_KaisyaCD = xKinmu(0,xIdx)
			xWork_KaisyaCDL = xKinmu(14,xIdx)
			xWork_KaisyaNmL = xKinmu(1,xIdx)
			xWork_KaisyaNmR = xKinmu(15,xIdx)
			xWork_SyainCd = xKinmu(2,xIdx)
			xWork_SyainNm = xKinmu(3,xIdx)
			xWork_Date_Fr = cDate(left(xKinmu(4,xIdx),10))
			xWork_Date_To = cDate(mid(xKinmu(4,xIdx),11,10))
			xWork_TenpCd = xKinmu(5,xIdx)
			xWork_TenpNm = xKinmu(6,xIdx)
			xWork_SyainKbn = xKinmu(7,xIdx)
			xWork_SyainKbnNm = xKinmu(8,xIdx)
			xWork_BushoCd = xKinmu(9,xIdx)
			xWork_BushoNm = xKinmu(10,xIdx)
			xWork_KanrikbnCd = xKinmu(11,xIdx)
			xWork_KanrikbnNm = xKinmu(12,xIdx)
			xWork_Date = xWork_Date_Fr
			xSqlYMD = ""
		end if
			
		'日付ブレイク
		do until format(xWork_Date,"yyyymmdd") = format(xKinmu(13,xIdx),"yyyymmdd")
			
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
        
    
'☆☆☆　Satus表示　☆☆☆☆
		agProgcnt = agProgcnt + 10 / xcnt
		if agProgval <> cint(agProgcnt) then
			call csSetPGSTATUS_Bar(cint(agProgcnt) - agProgval)
			agProgval = cint(agProgcnt)
		end if
'☆☆☆　Satus表示　☆☆☆☆
        
    next
   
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
	
	afInsWork = SQL_SUCCESS
	
end function


function afInsWork_Karagyo_ALL(vSqlYMD)
'************************************************************************
'*  関数名      : afInsWork_Karagyo_ALL
'*  版数        : 001
'*  機能概要    : ワーク作成（空行）　
'*  引数        : vSqlYMD ：空行登録対象の日付抽出用SQL
'*  戻り値      : True:成功,False:失敗
'*  備考        :
'*  更新履歴　	: 2010/02/16 Rev 10.2.16 ﾚｽﾎﾟﾝｽ対応（空行を従業員ごとに一括登録） by大庭
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xKinmuKbn   '勤務区分
	Dim xKinmuNm    '勤務区分名称
	Dim xCount      '勤務区分取得データカウント
	Dim xKinmu()    '勤務区分取得データ配列
	
	on error resume next
	afInsWork_Karagyo_ALL = false
	
	if vSqlYMD = "" then
		afInsWork_Karagyo_ALL = True
		exit function
	end if
	
	xSql = "INSERT INTO SVB_ﾀｲﾑｶｰﾄﾞ"
	xSql = xSql & " ([SESSIONID], [作成日時], [企業CD],[企業CDL], [企業名称L], [企業名称R], [社員CD], [氏名]"
	xSql = xSql & " , [月度], [期間], [年月日], [曜日区分], [曜日], [店舗CD], [店舗名称], [社員区分], [社員区分名]"
	xSql = xSql & " , [出勤区分], [出勤区分名], [打刻出勤時間], [打刻退勤時間]"
	xSql = xSql & " , [打刻休憩1開始時間], [打刻休憩1終了時間], [打刻休憩2開始時間], [打刻休憩2終了時間], [打刻休憩3開始時間], [打刻休憩3終了時間]"	
	xSql = xSql & " , [部署CD],[部署名称],[管理区分CD],[管理区分名称]) "
	xSql = xSql & " SELECT "
	xSql = xSql &  "'" & agstrSessionID & "','" & agstrSystemDate & "'"
	xSql = xSql  & ", " & xWork_KaisyaCD & "," & xWork_KaisyaCDL & ", '" & xWork_KaisyaNmL & "', '" & xWork_KaisyaNmR & "'"
	xSql = xSql  & ", " & xWork_SyainCd & ", '" & xWork_SyainNm & "'"
	if search=1 then
		xSql = xSql  & ",'" & agstrNengetu & "'"
	else
		xSql = xSql  & ",''"
	end if
	xSql = xSql  & ",'" & xWork_Date_Fr & xWork_Date_To & "'"
	xSql = xSql  & ",WK空行年月日.年月日"	
	xSql = xSql  & ", DATEPART(WEEKDAY,WK空行年月日.年月日)"
	xSql = xSql  & ", LEFT(DATENAME(WEEKDAY,WK空行年月日.年月日),1)"
	xSql = xSql  & "," & xWork_TenpCd & ",'" & xWork_TenpNm & "'"
	xSql = xSql  & "," & xWork_SyainKbn & ",'" & xWork_SyainKbnNm & "'"
	xSql = xSql  & ",isnull(勤務区分,2)"
	xSql = xSql  & ",case isnull(勤務区分,2)"
	xSql = xSql  & "  when 0 then '通常' when 1 then '休出' when 2 then '公休' when 3 then '有給'"
	xSql = xSql  & "  when 4 then '代休' when 5 then '欠勤' when 6 then '忌引' end "	
	xSql = xSql  & ",'','','','','','','',''"	
	xSql = xSql  & ", " & xWork_BushoCd & ", '" & xWork_BushoNm & "'"
	xSql = xSql  & ", " & xWork_KanrikbnCd & ", '" & xWork_KanrikbnNm & "'"
	
	xSql = xSql  & " from (" & vSqlYMD & ") as WK空行年月日"
	
	xSql = xSql  & " left join ("
	xSql = xSql  & "SELECT B_勤怠F.年月日,B_勤怠F.勤務区分 FROM B_勤怠F "
	xSql = xSql & "LEFT JOIN M_社員"
	xSql = xSql & " ON B_勤怠F.企業CD = M_社員.企業CD"
	xSql = xSql & " AND B_勤怠F.社員CD = M_社員.社員CD"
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
	xSql = xSql & " WHERE B_勤怠F.企業CD = " & xWork_KaisyaCD
	xSql = xSql & " AND B_勤怠F.社員CD = " & xWork_SyainCd
	xSql = xSql & " AND M_店舗.店舗CD = " & xWork_TenpCd
	xSql = xSql & " AND M_部署.部署CD = " & xWork_BushoCd
    xSql = xSql & ") WK勤務区分"
	xSql = xSql & " on WK空行年月日.年月日=WK勤務区分.年月日"
   
	objConn.execute xSql,xCnt
	'エラー
	if err<>0 then
		call csOutputLogTxt(err.number, "afInsWork_Karagyo_ALL(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gbr180")
		call asErrorHTML(99)
		exit Function
	end if	
	
	afInsWork_Karagyo_ALL = true
	
end function

''function afInsWork_Karagyo()
'''************************************************************************
'''*  関数名      : afInsWork_Karagyo
'''*  版数        : 001
'''*  機能概要    : ワーク作成（空行）　
'''*  引数        : 無し
'''*  戻り値      : True:成功,False:失敗
'''*  備考        :
'''*  更新履歴　	: 2008/07/11 Rev 8.7.11 新規作成  by M.Iiduka
'''************************************************************************
''	Dim xSql
''	Dim xCnt
''	Dim xKinmuKbn   '勤務区分
''	Dim xKinmuNm    '勤務区分名称
''	Dim xCount      '勤務区分取得データカウント
''	Dim xKinmu()    '勤務区分取得データ配列
''	
''	on error resume next
''	afInsWork_Karagyo = false
''	
''	'--------------------------------------------------------------------
''	'勤務区分取得
''	'--------------------------------------------------------------------
''	xSql = "SELECT B_勤怠F.勤務区分 FROM B_勤怠F "
''	xSql = xSql & "LEFT JOIN M_社員"
''	xSql = xSql & " ON B_勤怠F.企業CD = M_社員.企業CD"
''	xSql = xSql & " AND B_勤怠F.社員CD = M_社員.社員CD"
''	xSql = xSql & " "
''	xSql = xSql & "LEFT JOIN M_店舗"
''	xSql = xSql & " ON B_勤怠F.企業CD = M_店舗.企業CD"
''	if agintHyojiShozoku = "0" then
''		xSql = xSql & " AND (CASE WHEN"
''		xSql = xSql & " (CASE WHEN 新店舗開始日 = '9999/99/99'"
''		xSql = xSql & " THEN 1 ELSE DATEDIFF(day,GETDATE(),新店舗開始日)"
''		xSql = xSql & " END) > 0"
''		xSql = xSql & " THEN M_社員.店舗CD ELSE M_社員.新店舗CD"
''		xSql = xSql & " END) = M_店舗.店舗CD"
''	else
''		xSql = xSql & " AND B_勤怠F.店舗CD = M_店舗.店舗CD"
''	end if
''	xSql = xSql & " "
''	xSql = xSql & "LEFT JOIN M_部署"
''	xSql = xSql & " ON B_勤怠F.企業CD = M_部署.企業CD"
''	if agintHyojiShozoku = "0" then
''		xSql = xSql & " AND (CASE WHEN"
''		xSql = xSql & " (CASE WHEN 新店舗開始日 = '9999/99/99'"
''		xSql = xSql & " THEN 1 ELSE DATEDIFF(day,GETDATE(),新店舗開始日)"
''		xSql = xSql & " END) > 0"
''		xSql = xSql & " THEN M_社員.部署CD ELSE M_社員.新部署CD"
''		xSql = xSql & " END) = M_部署.部署CD"
''	else
''		xSql = xSql & " AND B_勤怠F.部署CD = M_部署.部署CD"
''	end if
''	xSql = xSql & " WHERE B_勤怠F.企業CD = " & xWork_KaisyaCD
''	xSql = xSql & " AND B_勤怠F.社員CD = " & xWork_SyainCd
''	xSql = xSql & " AND B_勤怠F.年月日 = '" & xWork_Date & "'"
''	xSql = xSql & " AND M_店舗.店舗CD = " & xWork_TenpCd
''	xSql = xSql & " AND M_部署.部署CD = " & xWork_BushoCd
''	
''	Select Case cfMkArraySearchData(xSql,xCount,xKinmu,false)
''
''	case SQL_NG
''		call csOutputLogTxt(err.number, "afInsWork_Karagyo(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gbr180")
''		call asErrorHTML(99)
''		exit function
''	case SQL_DATA_NONE
''		'変数に格納
''		xKinmuKbn = 2
''		xKinmuNm = "公休"
''	case SQL_SUCCESS
''		'変数に格納
''		xKinmuKbn = xKinmu(0,0)
''		select case CStr(xKinmuKbn)
''		case "0"
''			xKinmuNm = "通常"
''		case "1"
''			xKinmuNm = "休出"
''		case "2"
''			xKinmuNm = "公休"
''		case "3"
''			xKinmuNm = "有給"
''		case "4"
''			xKinmuNm = "代休"
''		case "5"
''			xKinmuNm = "欠勤"
''		case "6"
''			xKinmuNm = "忌引"
''		end select
''	end select
''	
''	'--------------------------------------------------------------------
''	'ワークに空行(公休)を挿入
''	'--------------------------------------------------------------------
''	xSql = "INSERT INTO SVB_ﾀｲﾑｶｰﾄﾞ"
''	xSql = xSql & " ([SESSIONID], [作成日時], [企業CD],[企業CDL], [企業名称L], [企業名称R], [社員CD], [氏名]"
''	xSql = xSql & " , [月度], [期間], [年月日], [曜日区分], [曜日], [店舗CD], [店舗名称], [社員区分], [社員区分名]"
''	xSql = xSql & " , [出勤区分], [出勤区分名], [打刻出勤時間], [打刻退勤時間]"
''	xSql = xSql & " , [打刻休憩1開始時間], [打刻休憩1終了時間], [打刻休憩2開始時間], [打刻休憩2終了時間], [打刻休憩3開始時間], [打刻休憩3終了時間]"	
''	xSql = xSql & " , [部署CD],[部署名称],[管理区分CD],[管理区分名称]) "
''	xSql = xSql & " VALUES("
''	xSql = xSql &  "'" & agstrSessionID & "','" & agstrSystemDate & "'"
''	xSql = xSql  & ", " & xWork_KaisyaCD & "," & xWork_KaisyaCDL & ", '" & xWork_KaisyaNmL & "', '" & xWork_KaisyaNmR & "'"
''	xSql = xSql  & ", " & xWork_SyainCd & ", '" & xWork_SyainNm & "'"
''	if search=1 then
''		xSql = xSql  & ",'" & agstrNengetu & "'"
''	else
''		xSql = xSql  & ",''"
''	end if
''	xSql = xSql  & ",'" & xWork_Date_Fr & xWork_Date_To & "'"
''	xSql = xSql  & ",'" & xWork_Date & "'"
''	xSql = xSql  & ", DATEPART(WEEKDAY,'" & xWork_Date & "')"
''	xSql = xSql  & ", LEFT(DATENAME(WEEKDAY,'" & xWork_Date & "'),1)"
''	xSql = xSql  & "," & xWork_TenpCd & ",'" & xWork_TenpNm & "'"
''	xSql = xSql  & "," & xWork_SyainKbn & ",'" & xWork_SyainKbnNm & "'"
''	xSql = xSql  & "," & xKinmuKbn & ",'" & xKinmuNm & "','','','','','','','',''"	
''	xSql = xSql  & ", " & xWork_BushoCd & ", '" & xWork_BushoNm & "'"
''	xSql = xSql  & ", " & xWork_KanrikbnCd & ", '" & xWork_KanrikbnNm & "'"
''	xSql = xSql  & ")"
''   
''	objConn.execute xSql,xCnt
''	'エラー
''	if err<>0 then
'''		CALL csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
''		call csOutputLogTxt(err.number, "afInsWork_Karagyo(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gbr180")
''		call asErrorHTML(99)
''		exit Function
''	else
'''		CALL csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
''	end if	
''
''	afInsWork_Karagyo = true
''	
''end function
''
''function afGetNoEmptyValue(inValue, defaultValue)
''	if IsNull(inValue) or IsEmpty(inValue) or inValue = "" then
''		afGetNoEmptyValue = defaultValue
''	else
''		afGetNoEmptyValue = inValue
''	end if
''end function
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
'*  更新履歴　	: 2008/07/11 Rev 8.7.11 新規作成  by M.Iiduka
'************************************************************************
	Dim apstrMsg  'エラーメッセージ
	
	'エラー分別
	select case apintError
		case 0
			apstrMsg = "必要なデータがありませんでした"
		case 1
		
			'操作監視履歴(検索終了)
			if PG_KANSHI="ON" then
				call cfSrchWriteEndLog(false,agstrSystemDate)
			end if
			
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

'☆☆☆　Satus表示　☆☆☆☆
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆	

	'HTML作成
%>	
	<body onload="parent.fraCommand.afDisabled_Off();">
	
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
%>