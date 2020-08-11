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
'*  更新履歴	: Rev 11.7.24 新規作成 by 鈴木
'*              : Rev 17.10.5  No.17_050 セッションチェックを cfSessionCheck_sf() に置き換え by 松尾
'*              : Rev 20.7.31  No.148 商品情報検索機能の税率項目追加とデータ連携仕様改修（s-1064） by 鈴木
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
	
On Error Resume Next
	
	'選択済みデータ配列
	' 列0 : 連番
	' 列1 : JIコード
	' 列2 : メーカーコード
	' 列3 : JANメーカーコード
	' 列4 : カテゴリーコード_大
	' 列5 : カテゴリーコード_中
	' 列6 : カテゴリーコード_小
	' 列7 : 表示名称
	Dim apSelectedTbl()
	Dim apSelectedCnt
	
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
		xSql = xSql & "UPDATE WM_DFS検索結果"
		xSql = xSql & "   SET 選択ﾌﾗｸﾞ = " & cfIIf((xstrCheked = "true"), 1, 0)
		xSql = xSql & " WHERE SESSIONID = '" & xstrSessionId & "'"
		xSql = xSql & "   AND 作成日時  = '" & xstrWorkDateTime & "'"
		xSql = xSql & "   AND 表示順 IN (" & xstrSeqNoCsv & ")"
		Select Case xintMeisaiKubun
			Case P_CON_MEISAI_KUBUN_SHOHIN
				xSql = xSql & "   AND JIコード <> ''"
			Case P_CON_MEISAI_KUBUN_MAKER
				xSql = xSql & "   AND JIコード = ''"
				xSql = xSql & "   AND JANメーカーコード <> ''"
			Case P_CON_MEISAI_KUBUN_MAKER_KOKUBU
				xSql = xSql & "   AND JIコード = ''"
				xSql = xSql & "   AND メーカーコード <> ''"
			Case P_CON_MEISAI_KUBUN_CATEGORY
				xSql = xSql & "   AND JIコード = ''"
				xSql = xSql & "   AND カテゴリーコード_大 <> ''"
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
	xSql = xSql & "SELECT WM_DFS検索結果.表示順"
	xSql = xSql & "     , WM_DFS検索結果.JIコード"
	xSql = xSql & "     , WM_DFS検索結果.JANメーカーコード"
	xSql = xSql & "     , WM_DFS検索結果.メーカーコード"
	xSql = xSql & "     , WM_DFS検索結果.カテゴリーコード_大"
	xSql = xSql & "     , WM_DFS検索結果.カテゴリーコード_中"
	xSql = xSql & "     , WM_DFS検索結果.カテゴリーコード_小"
	Select Case xintMeisaiKubun
		Case P_CON_MEISAI_KUBUN_SHOHIN
			xSql = xSql & "     , CASE WHEN IsNull(UM_K商品マスタ基本属性部.国分商品コード, '') = ''"
			xSql = xSql & "            THEN IsNull(UM_K商品マスタ基本属性部.JANコード, M_DFS商品情報_基本.共通商品コード)"
			xSql = xSql & "            ELSE IsNull(UM_K商品マスタ基本属性部.国分商品コード, '')"
			xSql = xSql & "        END + ' ' + IsNull(UM_K商品マスタ基本属性部.商品名漢字, M_DFS商品情報_基本.商品名_長) AS 表示名称"
			xSql = xSql & "  FROM WM_DFS検索結果"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       UM_K商品マスタ基本属性部 WITH(NOLOCK)"
			xSql = xSql & "    ON UM_K商品マスタ基本属性部.仕入先CD = " & Session("wk_ComCd")
			xSql = xSql & "   AND UM_K商品マスタ基本属性部.グループコード = WM_DFS検索結果.グループコード"
			xSql = xSql & "   AND UM_K商品マスタ基本属性部.JIコード = WM_DFS検索結果.JIコード"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_DFS商品情報_基本"
			xSql = xSql & "    ON WM_DFS検索結果.JIコード = M_DFS商品情報_基本.JIコード"
			xSql = xSql & " WHERE WM_DFS検索結果.JIコード <> ''"
		Case P_CON_MEISAI_KUBUN_MAKER
			xSql = xSql & "     , WM_DFS検索結果.JANメーカーコード + ' ' + IsNull(MNT_DFSﾒｰｶｰ.ﾒｰｶｰ正式名称, '') AS 表示名称"
			xSql = xSql & "  FROM WM_DFS検索結果"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       MNT_DFSﾒｰｶｰ"
			xSql = xSql & "    ON WM_DFS検索結果.JANメーカーコード = MNT_DFSﾒｰｶｰ.JANメーカーコード"
			xSql = xSql & " WHERE WM_DFS検索結果.JIコード = ''"
			xSql = xSql & "   AND WM_DFS検索結果.JANメーカーコード <> ''"
		Case P_CON_MEISAI_KUBUN_MAKER_KOKUBU
			xSql = xSql & "     , WM_DFS検索結果.メーカーコード + ' ' + IsNull(UM_Kメーカーマスタ.メーカー漢字名称, '') AS 表示名称"
			xSql = xSql & "  FROM WM_DFS検索結果"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       UM_Kメーカーマスタ"
			xSql = xSql & "    ON WM_DFS検索結果.メーカーコード = UM_Kメーカーマスタ.メーカーコード"
			xSql = xSql & " WHERE WM_DFS検索結果.JIコード = ''"
			xSql = xSql & "   AND WM_DFS検索結果.メーカーコード <> ''"
		Case P_CON_MEISAI_KUBUN_CATEGORY
			xSql = xSql & "     ,   WM_DFS検索結果.カテゴリーコード_大 + ' ' + WK_カテゴリ大.分類名称 + ' > '"
			xSql = xSql & "       + WM_DFS検索結果.カテゴリーコード_小 + ' ' + WK_カテゴリ中.分類名称 + ' > '"
			xSql = xSql & "       + WM_DFS検索結果.カテゴリーコード_小 + ' ' + WK_カテゴリ小.分類名称 AS 表示名称"
			xSql = xSql & "  FROM WM_DFS検索結果"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       MNT_DFS商品カテゴリ WK_カテゴリ大"
			xSql = xSql & "    ON WM_DFS検索結果.カテゴリーコード_大 = WK_カテゴリ大.カテゴリコード_大" 
			xSql = xSql & "   AND WK_カテゴリ大.レコード種別 = '1'"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       MNT_DFS商品カテゴリ WK_カテゴリ中"
			xSql = xSql & "    ON WM_DFS検索結果.カテゴリーコード_大 = WK_カテゴリ中.カテゴリコード_大" 
			xSql = xSql & "   AND WM_DFS検索結果.カテゴリーコード_中 = WK_カテゴリ中.カテゴリコード_中" 
			xSql = xSql & "   AND WK_カテゴリ中.レコード種別 = '2'"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       MNT_DFS商品カテゴリ WK_カテゴリ小"
			xSql = xSql & "    ON WM_DFS検索結果.カテゴリーコード_大 = WK_カテゴリ小.カテゴリコード_大" 
			xSql = xSql & "   AND WM_DFS検索結果.カテゴリーコード_中 = WK_カテゴリ小.カテゴリコード_中" 
			xSql = xSql & "   AND WM_DFS検索結果.カテゴリーコード_小 = WK_カテゴリ小.カテゴリコード_小"
			xSql = xSql & " WHERE WM_DFS検索結果.JIコード = ''"
			xSql = xSql & "   AND WM_DFS検索結果.カテゴリーコード_大 <> ''"
	End Select
	xSql = xSql & "   AND WM_DFS検索結果.SESSIONID = '" & xstrSessionId & "'"
	xSql = xSql & "   AND WM_DFS検索結果.作成日時  = '" & xstrWorkDateTime & "'"
	xSql = xSql & "   AND WM_DFS検索結果.選択ﾌﾗｸﾞ  = 1"
	xSql = xSql & " ORDER BY WM_DFS検索結果.表示順"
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
	If xintMeisaiKubun = P_CON_MEISAI_KUBUN_SHOHIN Then
		xSql = xSql & "SELECT IsNull(COUNT(*), 0)"
	Else
		xSql = xSql & "SELECT IsNull(SUM(件数), 0)"
	End If
	xSql = xSql & "  FROM WM_DFS検索結果"
	xSql = xSql & " WHERE WM_DFS検索結果.SESSIONID = '" & xstrSessionId & "'"
	xSql = xSql & "   AND WM_DFS検索結果.作成日時  = '" & xstrWorkDateTime & "'"
	xSql = xSql & "   AND WM_DFS検索結果.選択ﾌﾗｸﾞ  = 1"
	Select Case xintMeisaiKubun
		Case P_CON_MEISAI_KUBUN_SHOHIN
			xSql = xSql & "   AND WM_DFS検索結果.JIコード <> ''"
		Case P_CON_MEISAI_KUBUN_MAKER
			xSql = xSql & "   AND WM_DFS検索結果.JIコード = ''"
			xSql = xSql & "   AND WM_DFS検索結果.JANメーカーコード <> ''"
		Case P_CON_MEISAI_KUBUN_MAKER_KOKUBU
			xSql = xSql & "   AND WM_DFS検索結果.JIコード = ''"
			xSql = xSql & "   AND WM_DFS検索結果.メーカーコード <> ''"
		Case P_CON_MEISAI_KUBUN_CATEGORY
			xSql = xSql & "   AND WM_DFS検索結果.JIコード = ''"
			xSql = xSql & "   AND WM_DFS検索結果.カテゴリーコード_大 <> ''"
	End Select
	Select Case cfMkArraySearchDataSecond(xSql, xTempCnt, xTempTbl, False)
		Case SQL_NG, SQL_DATA_NONE
			Call cfCloseDatabase
			Call csOutputLogTxt(err.number, "(ajax_meisai_check.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
			Response.End
		Case SQL_SUCCESS
			xlngShohinCount = CLng(xTempTbl(0, 0))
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
<div class="SelectedShohinBlock_Even" style="text-align:right;">選択商品数：<%If xlngShohinCount = 0 Then%>0<%Else%><%= FormatNumber(xlngShohinCount, 0, 0, 0, -1)%><%End If%>件</div>
<%
Dim xstrCsv
xstrCsv = ""
If apSelectedCnt > 0 Then
	For xIdx = 0 To UBound(apSelectedTbl, 2)
%>
<div class="SelectedShohinBlock_<%If xIdx Mod 2 = 1 Then%>Odd<%Else%>Even<%End If%>">
	<%Select Case xintMeisaiKubun%>
	<%Case P_CON_MEISAI_KUBUN_SHOHIN%>
	<span class="forLinkText" onclick="afPopupShohinInfo('<%= apSelectedTbl(1, xIdx)%>');"><%= apSelectedTbl(7, xIdx)%>&nbsp;</span>
	<%Case P_CON_MEISAI_KUBUN_MAKER%>
	<span class="forLinkText" onclick="afShohinMeisai_JyokenJanMaker('<%= apSelectedTbl(2, xIdx)%>');"><%= apSelectedTbl(7, xIdx)%>&nbsp;</span>
	<%Case P_CON_MEISAI_KUBUN_MAKER_KOKUBU%>
	<span class="forLinkText" onclick="afShohinMeisai_JyokenKokubuMaker('<%= apSelectedTbl(3, xIdx)%>');"><%= apSelectedTbl(7, xIdx)%>&nbsp;</span>
	<%Case P_CON_MEISAI_KUBUN_CATEGORY%>
	<span class="forLinkText" onclick="afShohinMeisai_JyokenCategory('<%= apSelectedTbl(4, xIdx)%>','<%= apSelectedTbl(5, xIdx)%>','<%= apSelectedTbl(6, xIdx)%>');"><%= apSelectedTbl(7, xIdx)%>&nbsp;</span>
	<%End Select%>
</div>
<%
		If xstrCsv <> "" Then
			xstrCsv = xstrCsv & ","
		End If
		xstrCsv = xstrCsv & apSelectedTbl(0, xIdx)
	Next
End If
%>
<input type="hidden" id="hidSelectedSeqNoCsv"    value="<%= xstrCsv%>">
<input type="hidden" id="hidSelectedShohinCount" value="<%= xlngShohinCount%>">