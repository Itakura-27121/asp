<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="common_vbs.asp"-->
<!--#INCLUDE FILE="../common/common_vbs_sf.asp"-->
<%
'************************************************************************
'*  ファイル名	: ajax_meisai_check.asp
'*  機能概要	: 明細選択時のajax処理
'*  備考		:
'*  更新履歴    : Rev 12.11.6 新規作成 by 神田
'*              : Rev 17.10.5  No.17_050 セッションチェックを cfSessionCheck_sf() に置き換え by 松尾
'*              : Rev 20.7.10  No.148 商品情報検索機能の税率項目追加とデータ連携仕様改修（s-1064） by 鈴木
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xstrSessionId
	Dim xstrWorkDateTime
	Dim xstrSeqNoCsv
	Dim xstrCheked
	Dim xintMeisaiKubun
	Dim xTempCnt
	Dim xTempTbl()
	Dim xlngShohinCount
	Dim xlngCheckCount
	
On Error Resume Next
	
	'選択済みデータ配列
	Dim apSelectedTbl()
	Dim apSelectedCnt
	Const CON_ORDER   = 0	'表示順
	Const CON_DISPLAY = 1	'画面表示名称
	Const CON_KEYCODE = 2	'リンク押下時引数
	
	'POSTされた値を取得
	xstrSessionId    = Trim(CStr(Request("hidSessionId")))
	xstrWorkDateTime = Trim(CStr(Request("hidWorkDateTime")))
	xstrSeqNoCsv     = Trim(CStr(Request("hidSeqNoCsv")))
	xstrCheked       = Trim(CStr(Request("hidChecked")))
	xintMeisaiKubun  = CInt(Trim(CStr(Request("hidMeisaiKubun"))))
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_sf) Then
		Response.End
	End If
	
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabaseSecond = False Then
		Response.End
	End If
	
	
	'--------------------------------------------------------
	' ワークの選択フラグを更新
	'--------------------------------------------------------
	If xstrSeqNoCsv <> "" Then
		xSql = ""
		xSql = xSql & "UPDATE WUR_K_見積検索結果"
		xSql = xSql & "   SET 選択ﾌﾗｸﾞ = " & cfIIf((xstrCheked = "true"), 1, 0)
		xSql = xSql & " WHERE SESSIONID = '" & xstrSessionId & "'"
		xSql = xSql & "   AND 作成日時  = '" & xstrWorkDateTime & "'"
		xSql = xSql & "   AND 表示順 IN (" & xstrSeqNoCsv & ")"
		Select Case xintMeisaiKubun
			Case P_CON_MEISAI_KUBUN_MITUMORI
				xSql = xSql & "   AND 行番号 = 0"
			Case P_CON_MEISAI_KUBUN_SHOHIN
				xSql = xSql & "   AND 行番号 <> 0"
		End Select
		'SQL実行
		objConn.execute(xSql)
		If err <> 0 Then
			Call cfCloseDatabase
			Call csOutputLogTxt(err.number, "(ajax_meisai_check.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
			Response.End
		End If
	End If
	
	
	'--------------------------------------------------------
	' ワークから選択済み一覧を取得
	'--------------------------------------------------------
	xSql = ""
	Select Case xintMeisaiKubun
		Case P_CON_MEISAI_KUBUN_MITUMORI
			xSql = xSql & "SELECT 表示順"
			xSql = xSql & "     , 見積書番号"
			xSql = xSql & "     , 見積書番号 AS キーコード"
			xSql = xSql & "  FROM WUR_K_見積検索結果 WITH(NOLOCK) "
			xSql = xSql & " WHERE 行番号 = 0"

		Case P_CON_MEISAI_KUBUN_SHOHIN
			xSql = xSql & "SELECT WUR_K_見積検索結果.表示順"
			xSql = xSql & "     , CASE WHEN UM_K商品マスタ基本属性部.仕入先CD IS NULL"
			xSql = xSql & "            THEN UR_K見積書MF.商品名称"
			xSql = xSql & "            ELSE ISNULL(UM_K商品マスタ基本属性部.商品名漢字,'')"
			xSql = xSql & "       END "
			xSql = xSql & "       + CASE WHEN WK_検索結果.件数 > 1 THEN '(' + CONVERT(varchar,WK_検索結果.件数) + ')' ELSE '' END"
			xSql = xSql & "     , ISNULL(M_DFS_U商品情報_検索.JIコード, '') AS JIコード"
			xSql = xSql & "  FROM WUR_K_見積検索結果 WITH(NOLOCK) "
			
			xSql = xSql & " INNER JOIN"
			xSql = xSql & "       (SELECT SESSIONID"
			xSql = xSql & "             , 作成日時"
			xSql = xSql & "             , 表示番号"
			xSql = xSql & "             , MIN(表示順) AS 表示順"
			xSql = xSql & "             , COUNT(表示順) AS 件数"
			xSql = xSql & "          FROM WUR_K_見積検索結果 WITH(NOLOCK) "
			xSql = xSql & "         WHERE SESSIONID = '" & Session.SessionID & "'"
			xSql = xSql & "           AND 作成日時  = '" & agstrDefault_WorkDateTime & "'"
			xSql = xSql & "           AND 行番号 <> 0"
			xSql = xSql & "           AND 選択ﾌﾗｸﾞ  = 1"
			xSql = xSql & "         GROUP BY SESSIONID,作成日時,表示番号"
			xSql = xSql & "       ) WK_検索結果"
			xSql = xSql & "    ON WUR_K_見積検索結果.SESSIONID = WK_検索結果.SESSIONID"
			xSql = xSql & "   AND WUR_K_見積検索結果.作成日時  = WK_検索結果.作成日時"
			xSql = xSql & "   AND WUR_K_見積検索結果.表示順    = WK_検索結果.表示順"
			
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       UR_K見積書HF WITH(NOLOCK) "
			xSql = xSql & "    ON UR_K見積書HF.仕入先CD   = " & Session("wk_ComCD")
			xSql = xSql & "   AND UR_K見積書HF.見積書番号 = WUR_K_見積検索結果.見積書番号"
			
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       UR_K見積書MF WITH(NOLOCK) "
			xSql = xSql & "    ON UR_K見積書MF.仕入先CD   = " & Session("wk_ComCD")
			xSql = xSql & "   AND UR_K見積書MF.見積書番号 = WUR_K_見積検索結果.見積書番号"
			xSql = xSql & "   AND UR_K見積書MF.行番号     = WUR_K_見積検索結果.行番号"
			
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       UM_K会計単位マスタ WITH(NOLOCK) "
			xSql = xSql & "    ON UM_K会計単位マスタ.仕入先CD = " & Session("wk_ComCD")
			xSql = xSql & "   AND UM_K会計単位マスタ.会計単位 = UR_K見積書HF.会計単位"
			
			xSql = xSql & "  LEFT JOIN "
			xSql = xSql & "       M_DFS_U商品情報_検索 WITH(NOLOCK) "
			xSql = xSql & "    ON M_DFS_U商品情報_検索.グループコード = UM_K会計単位マスタ.グループコード"
			xSql = xSql & "   AND M_DFS_U商品情報_検索.自社商品コード = UR_K見積書MF.国分商品コード"
			xSql = xSql & "   AND ISNULL(UR_K見積書MF.国分商品コード,'') <> ''"
			
			xSql = xSql & "  LEFT JOIN "
			xSql = xSql & "       UM_K商品マスタ基本属性部 WITH(NOLOCK) "
			xSql = xSql & "    ON UM_K商品マスタ基本属性部.仕入先CD       = UR_K見積書MF.仕入先CD"
			xSql = xSql & "   AND UM_K商品マスタ基本属性部.グループコード = UM_K会計単位マスタ.グループコード"
			xSql = xSql & "   AND UM_K商品マスタ基本属性部.国分商品コード = UR_K見積書MF.国分商品コード"
			xSql = xSql & "   AND ISNULL(UR_K見積書MF.国分商品コード,'') <> ''"
			
			xSql = xSql & " WHERE WUR_K_見積検索結果.行番号 <> 0"
	End Select
	xSql = xSql & "   AND WUR_K_見積検索結果.SESSIONID = '" & xstrSessionId & "'"
	xSql = xSql & "   AND WUR_K_見積検索結果.作成日時  = '" & xstrWorkDateTime & "'"
	xSql = xSql & "   AND WUR_K_見積検索結果.選択ﾌﾗｸﾞ  = 1"
	xSql = xSql & " ORDER BY WUR_K_見積検索結果.表示順"
	Select Case cfMkArraySearchDataSecond(xSql, apSelectedCnt, apSelectedTbl, False)
		Case SQL_NG
			Call cfCloseDatabase
			Call csOutputLogTxt(err.number, "(ajax_meisai_check.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
			Response.End
	End Select
	
	
	'--------------------------------------------------------
	' 選択商品件数を取得
	'--------------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT ISNULL(COUNT(*), 0)"
	xSql = xSql & "  FROM WUR_K_見積検索結果 WITH(NOLOCK) "
	Select Case xintMeisaiKubun
		Case P_CON_MEISAI_KUBUN_MITUMORI
			xSql = xSql & " WHERE WUR_K_見積検索結果.行番号 = 0 "

		Case P_CON_MEISAI_KUBUN_SHOHIN
			xSql = xSql & " INNER JOIN"
			xSql = xSql & "       (SELECT SESSIONID"
			xSql = xSql & "             , 作成日時"
			xSql = xSql & "             , 表示番号"
			xSql = xSql & "             , MIN(表示順) AS 表示順"
			xSql = xSql & "          FROM WUR_K_見積検索結果 WITH(NOLOCK) "
			xSql = xSql & "         WHERE SESSIONID = '" & Session.SessionID & "'"
			xSql = xSql & "           AND 作成日時  = '" & agstrDefault_WorkDateTime & "'"
			xSql = xSql & "           AND 行番号 <> 0"
			xSql = xSql & "           AND 選択ﾌﾗｸﾞ  = 1"
			xSql = xSql & "         GROUP BY SESSIONID,作成日時,表示番号"
			xSql = xSql & "       ) WK_検索結果"
			xSql = xSql & "    ON WUR_K_見積検索結果.SESSIONID = WK_検索結果.SESSIONID"
			xSql = xSql & "   AND WUR_K_見積検索結果.作成日時  = WK_検索結果.作成日時"
			xSql = xSql & "   AND WUR_K_見積検索結果.表示順    = WK_検索結果.表示順"
			xSql = xSql & " WHERE WUR_K_見積検索結果.行番号 <> 0"
	End Select
	xSql = xSql & "   AND WUR_K_見積検索結果.SESSIONID = '" & xstrSessionId & "'"
	xSql = xSql & "   AND WUR_K_見積検索結果.作成日時  = '" & xstrWorkDateTime & "'"
	xSql = xSql & "   AND WUR_K_見積検索結果.選択ﾌﾗｸﾞ  = 1"
	Select Case cfMkArraySearchDataSecond(xSql, xTempCnt, xTempTbl, False)
		Case SQL_NG, SQL_DATA_NONE
			Call cfCloseDatabase
			Call csOutputLogTxt(err.number, "(ajax_meisai_check.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
			Response.End
		Case SQL_SUCCESS
			xlngShohinCount = CLng(xTempTbl(0, 0))
	End Select


	'--------------------------------------------------------
	' 選択件数を取得
	'--------------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT ISNULL(COUNT(*), 0)"
	xSql = xSql & "  FROM WUR_K_見積検索結果 WITH(NOLOCK) "
	Select Case xintMeisaiKubun
		Case P_CON_MEISAI_KUBUN_MITUMORI
			xSql = xSql & " WHERE WUR_K_見積検索結果.行番号 = 0 "
		Case P_CON_MEISAI_KUBUN_SHOHIN
			xSql = xSql & " WHERE WUR_K_見積検索結果.行番号 <> 0"
	End Select
	xSql = xSql & "   AND WUR_K_見積検索結果.SESSIONID = '" & xstrSessionId & "'"
	xSql = xSql & "   AND WUR_K_見積検索結果.作成日時  = '" & xstrWorkDateTime & "'"
	xSql = xSql & "   AND WUR_K_見積検索結果.選択ﾌﾗｸﾞ  = 1"
	Select Case cfMkArraySearchDataSecond(xSql, xTempCnt, xTempTbl, False)
		Case SQL_NG, SQL_DATA_NONE
			Call cfCloseDatabase
			Call csOutputLogTxt(err.number, "(ajax_meisai_check.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
			Response.End
		Case SQL_SUCCESS
			xlngCheckCount = CLng(xTempTbl(0, 0))
	End Select



	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' HTML作成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
<div class="SelectedShohinBlock_Even" style="text-align:right;">選択済件数：<%If xlngShohinCount = 0 Then%>0<%Else%><%= FormatNumber(xlngShohinCount, 0, 0, 0, -1)%><%End If%>件</div>
<%
Dim xstrCsv
xstrCsv = ""
If apSelectedCnt > 0 Then
	For xIdx = 0 To UBound(apSelectedTbl, 2)
%>
<div class="SelectedShohinBlock_<%If xIdx Mod 2 = 1 Then%>Odd<%Else%>Even<%End If%>">
	<%Select Case xintMeisaiKubun%>
	<%Case P_CON_MEISAI_KUBUN_MITUMORI%>
	見積書番号：<span class="forLinkText" onclick="afPopupMitumoriInfo('<%= apSelectedTbl(CON_KEYCODE, xIdx)%>');"><%= apSelectedTbl(CON_DISPLAY, xIdx)%></span>
	<%Case P_CON_MEISAI_KUBUN_SHOHIN%>
		<%If CStr(apSelectedTbl(CON_KEYCODE, xIdx)) <> "" Then%>
	<span class="forLinkText" onclick="afPopupShohinInfo('<%= apSelectedTbl(CON_KEYCODE, xIdx)%>');"><%= apSelectedTbl(CON_DISPLAY, xIdx)%></span>
		<%Else%>
	<%= apSelectedTbl(CON_DISPLAY, xIdx)%>
		<%End If%>
	<%End Select%>
</div>
<%
		If xstrCsv <> "" Then
			xstrCsv = xstrCsv & ","
		End If
		xstrCsv = xstrCsv & apSelectedTbl(CON_ORDER, xIdx)
	Next
End If
%>
<input type="hidden" id="hidSelectedSeqNoCsv"    value="<%= xstrCsv%>">
<input type="hidden" id="hidSelectedShohinCount" value="<%= xlngCheckCount%>">