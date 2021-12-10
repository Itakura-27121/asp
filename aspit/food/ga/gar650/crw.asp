<%@ Language=VBScript %>
<% option explicit%>
<%Response.Buffer = TRUE%>
<%
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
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
'************************************************************************
'*  ファイル名  : crw.asp
'*  機能概要    : 帳票プレビュー表示
'*  備考        :
'*  更新履歴    : 2007/09/12 Rev 7.9.12 新規作成  by 田村
'*              : 2010/02/08 Ver 10.2.8　SVF化対応 by 大庭
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************
	
	Dim apstrSessionID		'ｾｯｼｮﾝID
	Dim apstrUserID			'ﾕｰｻﾞｰID
	Dim apstrDateTime		'作成日時
	Dim apstrKigyoCd		'企業CD
	Dim apstrTenpoCd		'店舗CD
	Dim apstrKigyoKbn		'企業区分
	Dim apstrPrcID			'GAR650;通常 GAR651;FCｼﾞｰ GAR652;FCｻﾞｰ GAR653;SVR
	Dim xKigyoCd			'選択企業（ループ用）
	Dim apintSyuturyokuFlag	'出力ﾌﾗｸﾞ(0:ﾜｰｸﾃｰﾌﾞﾙ作成,1:ｱｸﾃｨﾌﾞﾚﾎﾟｰﾄ出力,999:ﾃﾞ-ﾀﾍﾞｰｽｴﾗｰ処理)
	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_StyleSheet %>">
<script language="javascript">
<!--

// ｽﾃｰﾀｽｳｨﾝﾄﾞｳ表示
var subWin
function csOpenStatusWin(xSession,xCreDate,xCount,xExeData,xStyle) 
{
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

	subWin = window.open(url,'subWindow',option)
}

// プレビュー実行後のコマンド画面の変更処理(検索データ有り) → プレビューボタン使用可能
function CommandRedrawOK()
{
	parent.fraCommand.imgKensaku.removeAttribute("disabled");
	parent.fraCommand.imgKensaku.src="../images/preview.gif";
}

-->
</script>

<%
	'主処理
	Call asMain
%>

<%
Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/09/12 Rev 7.9.12 新規作成  by 田村
'************************************************************************

	'セッションチェック
	If Not cfSessionChk Then Exit Sub

	apstrKigyoCd   = Trim(CStr(Session("wk_ComCD")))	'企業CD
	apstrTenpoCd   = Trim(CStr(Session("wk_BrcCD")))	'店舗CD
	apstrKigyoKbn  = Trim(CStr(Session("wk_ComType")))	'企業区分	
	apstrPrcID     = Trim(CStr(Session("PROCID")))		'GAR650:通常,GAR651:FCｼﾞｰ,GAR652:FCｻﾞｰ,GAR653:SV
	apstrUserID	   = Trim(CStr(Session("LogonID")))		'ﾕｰｻﾞｰID
	apintSyuturyokuFlag = CInt(Request("hidSyuturyokuFlag"))		'出力ﾌﾗｸﾞ(0:ﾜｰｸﾃｰﾌﾞﾙ作成,1:ｱｸﾃｨﾌﾞﾚﾎﾟｰﾄ出力,999:ﾃﾞ-ﾀﾍﾞｰｽｴﾗｰ処理
	If apintSyuturyokuFlag = 0 Then
		apstrSessionID = session.SessionID			'ｾｯｼｮﾝID
		apstrDateTime  = cfSetDatetime			    '現在日時
	Else
		apstrSessionID = Request("hidSessionID")
		apstrDateTime  = Request("hidDateTime")
	End If
	
%>	
<body>
<form action="crw.asp" method="POST" name="frmSyuturyoku" target="_self" onsubmit="return false">
	<input type="hidden" name="hidSyuturyokuFlag" value="0" >
	<input type="hidden" name="hidSessionID"      value="<%= apstrSessionID%>">
	<input type="hidden" name="hidDateTime"       value="<%= apstrDateTime%>">
	<input type="hidden" name="hidErrFlag"        value="0">
	<input type="hidden" name="hidHyojiJyuni1"    value="<%= Request("hidHyojiJyuni1")%>">
	<input type="hidden" name="hidHyojiJyuni2"    value="<%= Request("hidHyojiJyuni2")%>">
	<input type="hidden" name="hidPage"           value="<%= Request("hidPage")%>">
	<input type="hidden" name="hidDate"           value="<%= Request("hidDate")%>">
	<input type="hidden" name="hidTime"           value="<%= Request("hidTime")%>">
</form>
</body>
<%
	
	'DB接続
	If Not cfConnectDatabase Then
		asDisplayMsg(99)
		Call csOutputLogTxt(err.number, "asMain(crw.asp):DB接続ｴﾗｰ(" & err.Description & ")", "Error","gar650")
		Exit Sub
	End If
	
	Select Case apintSyuturyokuFlag
		'更新処理
		Case 0
		
			' 操作監視履歴に開始を記録
			If PG_KANSHI = "ON" Then
				Call cfSrchWriteLog(False, apstrDateTime)
			End If
			
			If (Right(apstrPrcID, 1) = "1") Or (Right(apstrPrcID, 1) = "2") Then
				If InStr(Request("selKigyoList"), "NOSELECT") <> 0 Then
					'選択無しを選択時 対象の全企業を抽出
					xKigyoCd =Split(request("hidAllKigyoCd"),", ") 
				Else
					xKigyoCd = Split(Request("selKigyoList"),", ") 
				End If
			End If
			
			'Exe起動でワークデータ登録
			Call asUpdate
			
		'レポート表示
		Case 1
						
			Call afReportHTML
			
		'エラー処理
		Case 999
		
			'操作監視履歴(検索終了)
			If PG_KANSHI="ON" Then
				Call cfSrchWriteEndLog(False, apstrDateTime)
			End If
			
			asDisplayMsg(request("hidErrFlag"))
			
	End Select
	
	'DB接続解除
	Call cfCloseDatabase
	
End Sub
%>

<%
Sub asUpdate()
'************************************************************************
'*  関数名　　: Sub asUpdate() 
'*  版数　　　: 001
'*  機能概要　: ワークテーブル作成処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: VB(gap650.exe)にて処理実行
'*  更新履歴　: 2007/09/12 Rev 7.9.12 新規作成  by 田村
'************************************************************************
	Dim xIdx
	Dim xEXE
	Dim xstrCommand

	xstrCommand = RIGHT("00000000" & apstrKigyoCd, 8)							'自企業
	xstrCommand = xstrCommand & cstr(right("0000000000000000000" & apstrSessionID,20))	'ｾｯｼｮﾝID
	xstrCommand = xstrCommand & cstr(apstrDateTime)								'作成日時
	xstrCommand = xstrCommand & cstr(request("rdoKensakuJyoken"))					'検索条件
	xstrCommand = xstrCommand & cstr(request("selYear") & "/" & right("0" & request("selMonth"),2))
	xstrCommand = xstrCommand & cstr(request("rdoHyojiJyuni1"))				 	'表示順位(全国or業態or地区)
	xstrCommand = xstrCommand & cstr(request("rdoHyojiJyuni2"))				 	'表示順位(ﾗﾝｷﾝｸﾞor店舗)
	xstrCommand = xstrCommand & cstr(request("rdoSyukeiKbn"))						'週計区分
	xstrCommand = xstrCommand & ASPIT_TYPE
	xstrCommand = xstrCommand & apstrPrcID										'ﾛｸﾞｲﾝﾕｰｻﾞID
	'売上金額(検索条件=0"売上金額")時
	if cint(request("rdoKensakuJyoken"))=0 then										'売上金額
		xstrCommand = xstrCommand & cstr(request("rdoUriageKingaku"))				'(総売上or純売上)
		xstrCommand = xstrCommand & cstr(request("rdoZei"))						'(税抜or税込)
	end if
	select case apstrPrcID
		case "GAR650"'通常時は選択企業なし
			'なし
		case "GAR651","GAR652"	'FCジー、ザー
			'選択企業
			
			for xIdx=0 to UBound(xKigyoCd)
				xstrCommand = xstrCommand & right("00000000" & cstr(xKigyoCd(xIdx)),8)
			next			
		case "GAR653"	'SV
			'ﾛｸﾞｲﾝﾕｰｻﾞｰID
			xstrCommand = xstrCommand & apstrUserID
	end select

	xEXE="gap650.exe " & xstrCommand
%>
<script language="JavaScript">
<!--
	csOpenStatusWin('<%=apstrSessionID%>','<%=apstrDateTime%>',5,'<%=xEXE%>','<%=SELL_StyleSheet%>');
 -->
</script>
<%
End Sub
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
	Dim xobjSvf		'帳票エンジン
	
	Dim xstrJoinSql
	Dim xstrItemKigyoCD_L
	Dim xstrItemKigyoNM_L
	Dim xstrItemKigyoNM_R
	Dim xstrItemTenpoNM
	Dim xlngJskTenpoCnt
	Dim xarrJskTenpoTbl()	

On Error Resume Next
	
	afReportHTML = False

	
	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(apstrKigyoCd, apstrTenpoCd, apstrKigyoKbn, "WK_TBL", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoNM_R _
						, xstrItemTenpoNM, false) Then
		'エラー
		asDisplayMsg(99)
		Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error","gar650")
		Exit Function
	End If

	'----------------------------------------------
	'　企業情報をUPDATE
	'----------------------------------------------	
	xSql = ""
	xSql = xSql & "update SVA_日別売上ﾗﾝｷﾝｸﾞ set"
	xSql = xSql & " 企業CDL= WK_企業CDL"
	xSql = xSql & ",企業名称L=WK_企業名称L"
	select case Right(Trim(CStr(SESSION("PROCID"))), 1) 
	case "2"
		xSql = xSql & ",企業名称R=case when SVA_日別売上ﾗﾝｷﾝｸﾞ.企業CD=" & session("WK_COMCD") & " then '' else WK_企業名称R end"	
	case else
		xSql = xSql & ",企業名称R=WK_企業名称R"
	end select
	xSql = xSql & " from SVA_日別売上ﾗﾝｷﾝｸﾞ "
	select case Right(Trim(CStr(SESSION("PROCID"))), 1) 
	case "0","3"
		xSql = xSql & "left join ("
		xSql = xSql & "  select " & xstrItemKigyoCD_L & " WK_企業CDL," & xstrItemKigyoNM_L & " WK_企業名称L,null WK_企業名称R from M_企業 WK_企業_L"
		xSql = xSql & ")WK_企業_L"
		xSql = xSql & "  on SVA_日別売上ﾗﾝｷﾝｸﾞ.企業CD=WK_企業_L.WK_企業CDL"
	case "1","2"
		xSql = xSql & "left join ("
		xSql = xSql & "  select " & xstrItemKigyoCD_L & " WK_企業CDL," & xstrItemKigyoNM_L & " WK_企業名称L "
		xSql = xSql & "         ,WK_企業_R.企業CD," & xstrItemKigyoNM_R & " WK_企業名称R"
		xSql = xSql & "  from (select * from M_企業 where 企業CD=" & apstrKigyoCd & ") WK_企業_L"
		xSql = xSql & "  left join (select 企業CD as 企業CDR,* from M_企業 ) WK_企業_R"
		xSql = xSql & "    on WK_企業_L.企業CD=企業CDR) WK_企業"
		xSql = xSql & "  on  SVA_日別売上ﾗﾝｷﾝｸﾞ.企業CD=企業CDR"	
		xSql = xSql & "  and SVA_日別売上ﾗﾝｷﾝｸﾞ.企業CD<>" & apstrKigyoCd			
	end select
	
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & apstrDateTime & "'"
	
	'SQL実行
	objConn.EXECUTE xSql
	If err <> 0 Then
		'SQLエラー
		asDisplayMsg(99)
		Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar650")				
		Exit Function
	End If
		
	
	'帳票データ抽出用SQL
	xSql = ""
	xSql = xSql & "SELECT *"
	if apstrPrcID<>"GAR653" then		'通常,FCｼﾞｰ,FCｻﾞｰ
		xSql = xSql & "     , RIGHT('0' + CONVERT(Varchar,頁ﾌﾗｸﾞ), 2)+RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) AS 改ページキー"
	else								'SV時
		xSql = xSql & "     , RIGHT('0' + CONVERT(Varchar,頁ﾌﾗｸﾞ), 2) AS 改ページキー"
	end if
	xSql = xSql & "     , case when 集計ﾌﾗｸﾞ=0 then RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + "
	xSql = xSql & "         RIGHT('000' + CONVERT(Varchar,KeyCD),4) else 'sum' end as HeaderKey"
	xSql = xSql & "     , " & cint(request("hidHyojiJyuni1")) & " as HeaderFlg"
	xSql = xSql & "     , case when 出力条件= 0 then left(売上区分,2)+'('+税区分+')' else '' end as 税表示"
	xSql = xSql & "     , case when 出力条件= 0 then '売上金額' else '客数' end as 出力条件名称"
	xSql = xSql & "  FROM SVA_日別売上ﾗﾝｷﾝｸﾞ"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & apstrDateTime & "'"	
	xSql = xSql & " ORDER BY  "

	if apstrPrcID<>"GAR653" then		'通常,FCｼﾞｰ,FCｻﾞｰ
		if cint(request("hidHyojiJyuni1"))=0 then	'検索条件:全国
			if cint(request("hidHyojiJyuni2"))=0 then	'表示順:ﾗﾝｷﾝｸﾞ
				xSql = xSql & " case when 企業CD=" & apstrKigyoCd &  " then 0 else 企業CD end,頁ﾌﾗｸﾞ,集計ﾌﾗｸﾞ,ISNULL(月計順位,999),店舗CD,KeyCD"
			else										'表示順:店舗
				xSql = xSql & " case when 企業CD=" & apstrKigyoCd &  " then 0 else 企業CD end,頁ﾌﾗｸﾞ,集計ﾌﾗｸﾞ,店舗CD,KeyCD"
			end if	
		else										'検索条件:業態or地区
			if cint(request("hidHyojiJyuni2"))=0 then	'表示順:ﾗﾝｷﾝｸﾞ
				xSql = xSql & " case when 企業CD=" & apstrKigyoCd &  " then 0 else 企業CD end,頁ﾌﾗｸﾞ,集計ﾌﾗｸﾞ,KeyCD,ISNULL(Key順位,999),店舗CD"
			else										'表示順:店舗
				xSql = xSql & " case when 企業CD=" & apstrKigyoCd &  " then 0 else 企業CD end,頁ﾌﾗｸﾞ,集計ﾌﾗｸﾞ,KeyCD,店舗CD"
			end if	
		end if
	else								'SV時
		if cint(request("hidHyojiJyuni1"))=0 then	'検索条件:全国
			if cint(request("hidHyojiJyuni2"))=0 then	'表示順:ﾗﾝｷﾝｸﾞ
				xSql = xSql & " 頁ﾌﾗｸﾞ,集計ﾌﾗｸﾞ,ISNULL(月計順位,999),case when 企業CD=" & apstrKigyoCd &  " then 0 else 企業CD end,店舗CD,KeyCD"
			else										'表示順:店舗
				xSql = xSql & " 頁ﾌﾗｸﾞ,集計ﾌﾗｸﾞ,case when 企業CD=" & apstrKigyoCd &  " then 0 else 企業CD end,店舗CD,KeyCD"
			end if	
		else										'検索条件:業態or地区
			if cint(request("hidHyojiJyuni2"))=0 then	'表示順:ﾗﾝｷﾝｸﾞ
				xSql = xSql & " 頁ﾌﾗｸﾞ,集計ﾌﾗｸﾞ,KeyCD,ISNULL(Key順位,999),case when 企業CD=" & apstrKigyoCd &  " then 0 else 企業CD end,店舗CD"
			else										'表示順:店舗
				xSql = xSql & " 頁ﾌﾗｸﾞ,集計ﾌﾗｸﾞ,KeyCD,case when 企業CD=" & apstrKigyoCd &  " then 0 else 企業CD end,店舗CD"
			end if	
		end if
	end if
		
	
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, false)
		Case SQL_NG
			'SQLエラー
			asDisplayMsg(99)
			Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar650")
			Exit Function
		Case SQL_DATA_NONE
			'データ無し
			asDisplayMsg(1)
			Exit Function
	End Select
	
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "gar650.xml"
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")

	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(True, apstrDateTime)
	End If
	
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

<script language="javascript">
<!--
// ブラウザの戻るボタンを無効化
history.forward();
-->
</script>

<%
'************************************************************************
'*  関数名　　: csExecute(xFlg)
'*  機能概要　: バッチ終了後の処理
'*  引数　　　: xFlg 999:異常終了
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2007/09/12 Rev 7.9.12 新規作成  by 田村
'************************************************************************
%>
<script language="JavaScript">
function csExecute(xFlg){

	switch (xFlg)
	{
		case 100:
			document.frmSyuturyoku.hidSyuturyokuFlag.value="1";
			break;
		case 998:	// データなし
			document.frmSyuturyoku.hidSyuturyokuFlag.value="999";
			document.frmSyuturyoku.hidErrFlag.value="1";
			break;
		case 999:	// データベースエラー
			document.frmSyuturyoku.hidSyuturyokuFlag.value="999";
			document.frmSyuturyoku.hidErrFlag.value="99";
	}
	
	document.frmSyuturyoku.submit();
}
</script>


<%
Sub asDisplayMsg(vintMsgCd)
'************************************************************************
'*  関数名      : asDisplayMsg()
'*  版数        : 001
'*  機能概要    : メッセージ表示HTML文作成
'*  引数        : vintMsgCd:メッセージCD
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2007/09/12 Rev 001 版数を001とする  by 田村
'************************************************************************
	Dim xstrMsg
	
	Select Case vintMsgCd
		Case 1
			xstrMsg = "検索データはありませんでした"
		Case 99
			xstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	End Select
	
%>
<script language="javascript">
<!--
	CommandRedrawOK();
-->
</script>

<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = SELL_StyleSheet  %>">
</head>
	
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
			<center>
			<font color="red"><strong><%= xstrMsg%></strong></font>
<%
End Sub
%>			</center>
		</td>
	</tr>
	</table>
</body>
<!-- Err.Number : <% =Err.Number %> -->
<!-- Err.Description : <% =Err.Description %> -->
</html>

