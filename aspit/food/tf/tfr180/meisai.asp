<%@ Language=VBScript %>
<% Option Explicit %>
<!-- meisai.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../tfr180/const.asp"-->
<%
'************************************************************************
'*  ファイル名　　: meisai.asp
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　: 
'*  更新履歴　　　: Rev 12.12.3 新規作成 by 福岡
'************************************************************************
%>

<%
Response.Charset = "Shift_JIS"

Dim apstrSelKigyoCd			'選択企業CD
Dim apstrSelTenpoIdx		'選択店舗INDEX
Dim apstrSelKamokuCd		'選択科目CD
Dim apstrSelKamokuCdArray	'選択科目CD配列
Dim apstrSelKamokuNm		'選択科目名
Dim apstrSelKamokuNmArray()	'選択科目名配列

	'メイン
	Call asMain
	
	'データベース切断
	Call cfCloseDatabase

	If apintErrCd <> 0 Then
		'エラー画面表示
		Call asMakeErrorHtml()
	End If


Sub asMain()
	
	Dim xIdx
	Dim xSelKamokuWk
	Dim xSelKamokuWk2

	'ｾｯｼｮﾝﾁｪｯｸ
	If Not(cfSessionCheck_t) Then
		Exit Sub
	End If
	
	'DB接続
	If Not(cfConnectDatabase) Then
		Exit Sub
	End If

	apintErrCd = 0
	'ｾｯｼｮﾝ値の取得
	aplngLogonKigyoCd = CLng(Trim(CStr(Session("wk_ComCD"))))
	aplngTenpoCd	  = CLng(Trim(CStr(Session("wk_BrcCD"))))
	apintTenpoKbn	  = 9
	apintFcMode       = CInt(Right(Session("PROCID"),1))
	apstrLogonUserId  = Session("LOGONID")
	
	'フェーズ決定
	apstrPhase = CStr(Trim(Request("processing")))

	'引継項目(検索部)
	apstrTargetDateKubun = CStr(Trim(Request("rdoTargetDateKubun")))	'対象期間[0:単日指定/1:範囲指定]
	apstrTargetDateFrom  = CStr(Trim(Request("hidDateFrom")))			'対象期間(年月日From)[yyyy/mm/dd]
	apstrTargetDateTo    = CStr(Trim(Request("hidDateTo")))				'対象期間(年月日To)[yyyy/mm/dd]
	apstrSelKigyoCd      = CStr(Trim(Request("selKigyo")))				'選択企業CD
	apstrSelTenpoIdx     = CStr(Trim(Request("selTenpo")))				'選択店舗CDのINDEX
	apstrSelKamokuCd     = CStr(Trim(Request("selKamoku")))				'選択科目CD
	Call asCheckNoSelect(apstrSelKamokuCd)								'配列が0(選択なし)を含む場合0に変換
	If apstrSelKamokuCd <> "0" Then
		apstrSelKamokuCdArray = split(apstrSelKamokuCd,",")				'選択科目CD配列
	End If
	If CStr(Session("wk_ComType")) <> CON_TENPO Then'店舗以外
		apstrOutputOrder     = CStr(Trim(Request("rdoOutputOrder")))	'出力順[1:店舗/2:地区/3:業態/4:企業]
		apstrTotalOnly       = CStr(Trim(Request("chkTotalOnly")))		'合計のみ
	Else
		apstrOutputOrder     = P_CON_SEARCH_ORDER_TENPO					'出力順[1:店舗(固定)]
		apstrTotalOnly       = 0										'合計のみ[0固定]
	End If
	apstrSelKamokuNm     = CStr(Trim(Unescape(Request("hidKamokuNm"))))	'選択科目名

	xSelKamokuWk = split(apstrSelKamokuNm,",")
	For xIdx = 0 To Ubound(xSelKamokuWk)
		If xSelKamokuWk(xIdx) = "選択無し" Then
			Redim apstrSelKamokuNmArray(1)
			apstrSelKamokuNmArray(0) = ""
			Exit For
		Else	
			Redim Preserve apstrSelKamokuNmArray(xIdx+1)
			xSelKamokuWk2 = split(xSelKamokuWk(xIdx),":")
			apstrSelKamokuNmArray(xIdx) = xSelKamokuWk2(1)
		End If
	Next

	'明細部引継項目
	apstrSessionId  = CStr(Trim(Request("SessionId")))		'SESSIONID
	apstrCreateDate = CStr(Trim(Request("CreateDate")))		'作成日時
	If apstrSessionId = "" Then
		apstrSessionId  = Session.SessionID		'SESSIONID
	End If
	If apstrCreateDate = "" Then
		apstrCreateDate = cfSetDatetime()		'作成日時
	End If
	apstrSystemDate = cfSetDatetime()	'システム日付


	'ヘッダーデータを取得
	If Not afGetMeisaiHeader() Then Exit Sub
	'明細データを取得
	If Not afGetMeisaiDetail() Then Exit Sub

	'◆◆データ表示◆◆
	'明細の条件部表示
	Call asCreateHtml_RedFrame()
	'明細表示
	Call asCreateHtml_Meisai()
	
End Sub
%>

<%
Function afGetMeisaiHeader()
'************************************************************************
'*  関数名　　　: Function afGetMeisaiHeader()
'*  機能概要　　: 明細画面ヘッダー取得
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.3 新規作成 by 福岡
'************************************************************************
Dim xSql
Dim xIdx

	afGetMeisaiHeader = False

	xSql = ""
	xSql = xSql & " SELECT 科目CD "
	xSql = xSql & "      , 科目名称 "
	xSql = xSql & "   FROM M_小口現金科目 WITH(NOLOCK) "
	xSql = xSql & "   INNER JOIN ( "
	xSql = xSql &         cfGetSelectedTenpoSubQuery(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenbi, apstrSelKigyoCd, apstrSelTenpoIdx)
	xSql = xSql &              ") WK_SubQuery "
	xSql = xSql & "     ON M_小口現金科目.企業CD = WK_SubQuery.企業CD "
	xSql = xSql & "  WHERE 小口区分 = 1"
	If apstrSelKamokuCd <> "0" Then
		For xIdx = 0 To Ubound(apstrSelKamokuNmArray) - 1
			If xIdx = 0 Then
				xSql = xSql & " AND ("
			Else
				xSql = xSql & " OR "
			End If
			xSql = xSql & " (科目CD = " & apstrSelKamokuCdArray(xIdx)
			xSql = xSql & " AND 科目名称 = '" & apstrSelKamokuNmArray(xIdx) & "')"
		Next
		xSql = xSql & ")"
	End If
	xSql = xSql & "  GROUP BY 科目CD"
	xSql = xSql & "         , 科目名称"
	xSql = xSql & "  ORDER BY 科目CD"
	xSql = xSql & "         , 科目名称"
%>
<p><%'=xSql%>
<%

	Select Case cfMkArraySearchData(xSql, apstrMeisaiHeaderCnt, apstrMeisaiHeaderData, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetMeisaiHeader(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
		'検索データ無し
			apintErrCd = P_CON_ERR_DATA_NONE
			Exit Function
	End Select

	afGetMeisaiHeader = True
End Function
%>

<%
Function afGetMeisaiDetail()
'************************************************************************
'*  関数名　　　: Function afGetMeisaiDetail()
'*  機能概要　　: 明細画面データ取得
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.3 新規作成 by 福岡
'************************************************************************
Dim xSql
Dim xWhere
Dim xJoinTenpo
Dim xJoinKoguchi
Dim xJoinKamoku
Dim xJoinHeiten
Dim xIdx

	afGetMeisaiDetail = False
	
	'店舗絞込
	xJoinTenpo = ""
	xJoinTenpo = xJoinTenpo & " INNER JOIN ( "
	xJoinTenpo = xJoinTenpo &         cfGetSelectedTenpoSubQuery(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenbi, apstrSelKigyoCd, apstrSelTenpoIdx)
	xJoinTenpo = xJoinTenpo &              ") WK_SubQuery "
	xJoinTenpo = xJoinTenpo & "    ON M_店舗.企業CD = WK_SubQuery.企業CD "
	xJoinTenpo = xJoinTenpo & "   AND M_店舗.店舗CD = WK_SubQuery.店舗CD "

	xJoinKoguchi = ""
	xJoinKoguchi = xJoinKoguchi & "   LEFT JOIN ( "
	xJoinKoguchi = xJoinKoguchi & "              SELECT F_小口現金出金F.企業CD"
	xJoinKoguchi = xJoinKoguchi & "                   , F_小口現金出金F.店舗CD "
	xJoinKoguchi = xJoinKoguchi & "                   , F_小口現金出金F.年月日 "
	xJoinKoguchi = xJoinKoguchi & "                   , F_小口現金出金F.金額 "
	xJoinKoguchi = xJoinKoguchi & "                   , M_小口現金科目.科目CD "
	xJoinKoguchi = xJoinKoguchi & "                   , M_小口現金科目.科目名称 "
	xJoinKoguchi = xJoinKoguchi & "                FROM F_小口現金出金F WITH(NOLOCK) "
	xJoinKoguchi = xJoinKoguchi & "                INNER JOIN M_小口現金科目 WITH(NOLOCK) "
	xJoinKoguchi = xJoinKoguchi & "                        ON F_小口現金出金F.企業CD = M_小口現金科目.企業CD "
	xJoinKoguchi = xJoinKoguchi & "                       AND F_小口現金出金F.科目CD = M_小口現金科目.科目CD "
	xJoinKoguchi = xJoinKoguchi & "              ) 科目出金"
	xJoinKoguchi = xJoinKoguchi & "          ON M_店舗.企業CD = 科目出金.企業CD "
	xJoinKoguchi = xJoinKoguchi & "         AND M_店舗.店舗CD = 科目出金.店舗CD "

	If apstrTargetDateKubun = P_CON_SEARCH_TARGET_DAY Then
		xJoinKoguchi = xJoinKoguchi & "     AND 科目出金.年月日 = '" & apstrTargetDateFrom & "'"
	Else
		xJoinKoguchi = xJoinKoguchi & "     AND 科目出金.年月日 BETWEEN '" _
									& apstrTargetDateFrom & "' AND '" & apstrTargetDateTo & "'"
	End If

	If apstrSelKamokuCd <> "0" Then
		For xIdx = 0 To Ubound(apstrSelKamokuNmArray) - 1
			If xIdx = 0 Then
				xJoinKoguchi = xJoinKoguchi & " AND ("
			Else
				xJoinKoguchi = xJoinKoguchi & " OR "
			End If
			xJoinKoguchi = xJoinKoguchi & " (科目出金.科目CD = " & apstrSelKamokuCdArray(xIdx)
			xJoinKoguchi = xJoinKoguchi & " AND 科目出金.科目名称 = '" & apstrSelKamokuNmArray(xIdx) & "')"
		Next
		xJoinKoguchi = xJoinKoguchi & ")"
	End If

	xJoinHeiten = ""
	'JOIN(M_店舗詳細 ←閉店店舗用)
	xJoinHeiten = xJoinHeiten & "  LEFT JOIN "
	xJoinHeiten = xJoinHeiten & "       M_店舗詳細 "
	xJoinHeiten = xJoinHeiten & "    ON M_店舗.企業CD = M_店舗詳細.企業CD "
	xJoinHeiten = xJoinHeiten & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD "
	'JOIN(M_企業修正 ←閉店店舗用)
	xJoinHeiten = xJoinHeiten & "  LEFT JOIN "
	xJoinHeiten = xJoinHeiten & "       M_企業修正 "
	xJoinHeiten = xJoinHeiten & "    ON M_店舗.企業CD = M_企業修正.企業CD "
	
	xWhere = ""
	'閉店店舗の場合は金額が1以上(実績あり)、それ以外は金額が0以上(実績なし)を取得する
	xWhere = xWhere & "  WHERE (CASE WHEN "
	xWhere = xWhere & "            (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xWhere = xWhere & "                  THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xWhere = xWhere & "                  ELSE '9999/99/99' END)>='" & apstrTargetDateFrom & "'"
	xWhere = xWhere & "             THEN 0 ELSE 1 END) <= ISNULL(金額,0) "

	xSql = ""
	Select Case apstrOutputOrder
	Case P_CON_SEARCH_ORDER_TENPO
		xSql = xSql & " SELECT "
		xSql = xSql & "        9999 "
		xSql = xSql & "      , '' "
		xSql = xSql & "      , M_店舗.店舗CD "
		xSql = xSql & "      , M_店舗.店舗名称 "
		xSql = xSql & "      , ISNULL(SUM(科目出金.金額),0) "
		For xIdx = 0 To Ubound(apstrMeisaiHeaderData, 2)
			xSql = xSql & "  , SUM(CASE WHEN 科目出金.科目CD = " & apstrMeisaiHeaderData(0,xIdx) & " AND 科目出金.科目名称 = '" & apstrMeisaiHeaderData(1,xIdx)  & "' THEN 科目出金.金額 ELSE 0 END)  "
		Next
		xSql = xSql & "   FROM M_店舗 WITH(NOLOCK) "
		xSql = xSql & xJoinTenpo & xJoinKoguchi & xJoinHeiten
		xSql = xSql & xWhere
		xSql = xSql & "  GROUP BY M_店舗.店舗CD"
		xSql = xSql & "         , M_店舗.店舗名称 "
		xSql = xSql & "  ORDER BY CONVERT(NUMERIC,M_店舗.店舗CD) "
	Case P_CON_SEARCH_ORDER_CHIKU
		xSql = xSql & " SELECT "
		xSql = xSql & "        M_地区.地区CD "
		xSql = xSql & "      , M_地区.地区名称 "
		xSql = xSql & "      , M_店舗.店舗CD "
		xSql = xSql & "      , M_店舗.店舗名称 "
		xSql = xSql & "      , ISNULL(SUM(科目出金.金額),0) "
		For xIdx = 0 To Ubound(apstrMeisaiHeaderData, 2)
			xSql = xSql & "  , SUM(CASE WHEN 科目出金.科目CD = " & apstrMeisaiHeaderData(0,xIdx) & " AND 科目出金.科目名称 = '" & apstrMeisaiHeaderData(1,xIdx)  & "' THEN 科目出金.金額 ELSE 0 END)  "
		Next
		xSql = xSql & "   FROM M_地区 WITH(NOLOCK) "
		xSql = xSql & "   INNER JOIN M_店舗 WITH(NOLOCK) "
		xSql = xSql & "     ON M_地区.企業CD = M_店舗.企業CD "
		xSql = xSql & "    AND M_地区.地区CD = M_店舗.地区CD "
		xSql = xSql & xJoinTenpo & xJoinKoguchi & xJoinHeiten
		xSql = xSql & xWhere
		xSql = xSql & "  GROUP BY M_地区.地区CD"
		xSql = xSql & "         , M_地区.地区名称 "
		xSql = xSql & "         , M_店舗.店舗CD "
		xSql = xSql & "         , M_店舗.店舗名称 "
		xSql = xSql & "  ORDER BY CONVERT(NUMERIC,M_地区.地区CD) "
		xSql = xSql & "         , M_地区.地区名称 "
		xSql = xSql & "         , CONVERT(NUMERIC,M_店舗.店舗CD) "
	Case P_CON_SEARCH_ORDER_GYOTA
		xSql = xSql & " SELECT "
		xSql = xSql & "        M_業態.業態CD "
		xSql = xSql & "      , M_業態.業態名称 "
		xSql = xSql & "      , M_店舗.店舗CD "
		xSql = xSql & "      , M_店舗.店舗名称 "
		xSql = xSql & "      , ISNULL(SUM(科目出金.金額),0) "
		For xIdx = 0 To Ubound(apstrMeisaiHeaderData, 2)
			xSql = xSql & "  , SUM(CASE WHEN 科目出金.科目CD = " & apstrMeisaiHeaderData(0,xIdx) & " AND 科目出金.科目名称 = '" & apstrMeisaiHeaderData(1,xIdx)  & "' THEN 科目出金.金額 ELSE 0 END)  "
		Next
		xSql = xSql & "   FROM M_業態 WITH(NOLOCK) "
		xSql = xSql & "   INNER JOIN M_店舗 WITH(NOLOCK) "
		xSql = xSql & "     ON M_業態.企業CD = M_店舗.企業CD "
		xSql = xSql & "    AND M_業態.業態CD = M_店舗.業態CD "
		xSql = xSql & xJoinTenpo & xJoinKoguchi & xJoinHeiten
		xSql = xSql & xWhere
		xSql = xSql & "  GROUP BY M_業態.業態CD"
		xSql = xSql & "         , M_業態.業態名称 "
		xSql = xSql & "         , M_店舗.店舗CD "
		xSql = xSql & "         , M_店舗.店舗名称 "
		xSql = xSql & "  ORDER BY CONVERT(NUMERIC,M_業態.業態CD) "
		xSql = xSql & "         , M_業態.業態名称 "
		xSql = xSql & "         , CONVERT(NUMERIC,M_店舗.店舗CD) "
	Case P_CON_SEARCH_ORDER_KIGYO
		xSql = xSql & " SELECT "
		xSql = xSql & "        M_企業.企業CD "
		xSql = xSql & "      , CASE WHEN M_企業.企業CD = " & aplngLogonKigyoCd & " THEN '(自企業)' ELSE M_企業.企業略称 END "
		xSql = xSql & "      , M_店舗.店舗CD "
		xSql = xSql & "      , M_店舗.店舗名称 "
		xSql = xSql & "      , ISNULL(SUM(科目出金.金額),0) "
		For xIdx = 0 To Ubound(apstrMeisaiHeaderData, 2)
			xSql = xSql & "  , SUM(CASE WHEN 科目出金.科目CD = " & apstrMeisaiHeaderData(0,xIdx) & " AND 科目出金.科目名称 = '" & apstrMeisaiHeaderData(1,xIdx)  & "' THEN 科目出金.金額 ELSE 0 END)  "
		Next
		xSql = xSql & "   FROM M_企業 WITH(NOLOCK) "
		xSql = xSql & "   INNER JOIN M_店舗 WITH(NOLOCK) "
		xSql = xSql & "     ON M_企業.企業CD = M_店舗.企業CD "
		xSql = xSql & xJoinTenpo & xJoinKoguchi & xJoinHeiten
		xSql = xSql & xWhere
		xSql = xSql & "  GROUP BY M_企業.企業CD"
		xSql = xSql & "         , M_企業.企業略称 "
		xSql = xSql & "         , M_店舗.店舗CD "
		xSql = xSql & "         , M_店舗.店舗名称 "
		xSql = xSql & "  ORDER BY CONVERT(NUMERIC,CASE WHEN M_企業.企業CD = " & aplngLogonKigyoCd & " THEN 0 ELSE M_企業.企業CD END) "
		xSql = xSql & "         , CONVERT(NUMERIC,M_店舗.店舗CD) "
	End Select
%>
<p><%'=xSql%>
<%

	Select Case cfMkArraySearchData(xSql, apstrMeisaiDetailCnt, apstrMeisaiDetailData, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetMeisaiDetail(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
		'検索データ無し
			apintErrCd = P_CON_ERR_DATA_NONE
			Exit Function
	End Select

	afGetMeisaiDetail = True

End Function
%>

<%
Sub asCreateHtml_RedFrame()
'************************************************************************
'*  関数名　　　: Function asCreateHtml_RedFrame()
'*  機能概要　　: 検索条件HTML作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.3 新規作成 by 福岡
'************************************************************************
Dim xTarget			'対象期間
Dim xOutputOrder	'出力順

	'単日指定の場合
	If apstrTargetDateKubun = P_CON_SEARCH_TARGET_DAY Then
		'日付を変換(YYYY/MM/DD⇒YYYY年MM月DD日(曜日)
		xTarget = afFormatDate(apstrTargetDateFrom)
	Else
		'日付範囲を変換(YYYY/MM/DD⇒YYYY年MM月DD日(曜日)
		xTarget = afFormatDate(apstrTargetDateFrom) & "～" & afFormatDate(apstrTargetDateTo)
	End If

	Select Case apstrOutputOrder
	Case P_CON_SEARCH_ORDER_TENPO
		xOutputOrder = "店舗"
	Case P_CON_SEARCH_ORDER_CHIKU
		xOutputOrder = "地区"
	Case P_CON_SEARCH_ORDER_GYOTA
		xOutputOrder = "業態"
	Case P_CON_SEARCH_ORDER_KIGYO
		xOutputOrder = "企業"
	End Select
%>

<!-- 検索条件 -->
<div class="divMeisaiFrame">
<table>
	<tr>
		<td width="100px">対象期間</td>
		<td>&nbsp;&nbsp;：&nbsp;&nbsp;</td>
		<td nowrap><%= xTarget %></td>
		<td width="50px"></td>
<%
If CStr(Session("wk_ComType")) <> CON_TENPO Then'店舗以外
%>
		<td width="50px">出力順</td>
		<td width="10px">：</td>
		<td nowrap><%= xOutputOrder %></td>
<%
End If
%>
	</tr>
</table>
<%
If CStr(Session("wk_ComType")) <> CON_TENPO Then'店舗以外
%>
<br>
<table>
	<tr>
		<td width="100px" class="minColor"></td>
		<td>&nbsp;&nbsp;：&nbsp;&nbsp;</td>
		<td>各列の最小値</td>
		<td width="50px"></td>
		<td width="100px" class="maxColor"></td>
		<td>&nbsp;&nbsp;：&nbsp;&nbsp;</td>
		<td>各列の最大値</td>
	</tr>
</table>
<%
End If
%>
</div>

<%
End Sub
%>

<%
Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名　　　: Sub asCreateHtml_Meisai()
'*  機能概要　　: 明細画面のHTML作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.3 新規作成 by 福岡
'************************************************************************
Dim xIdx
Dim xIdy

Dim xNextSumCd						'次の地区／業態／企業CD
Dim xNextSumNm						'次の地区／業態／企業名
Dim xSubTotalKamoku()				'地区／業態／企業毎の科目小計(2次元)
Dim xTotalKamoku()					'下の科目毎の合計
Dim xTotalTenpo()					'右の店舗毎の合計
Dim xTotal							'右下の総合計
Dim xAvgCnt()						'平均算出用分母
Dim xAvgData						'平均

Dim xMaxValue()						'科目最大値
Dim xMinValue()						'科目最小値

Dim xTableWidth						'テーブル幅
Dim xSumNm							'地区／業態／企業名

Const CON_HEAD_KAMOKU_CD  = 0		'科目CD
Const CON_HEAD_KAMOKU_NM  = 1		'科目名称

Const CON_DATA_SUM_CD  = 0			'集計CD(地区CD／業態CD／企業CD)
Const CON_DATA_SUM_NM  = 1			'集計名(地区名／業態名／企業名)
Const CON_DATA_TENPO_CD  = 2		'店舗CD
Const CON_DATA_TENPO_NM  = 3		'店舗名
Const CON_DATA_TOTAL  = 4			'合計金額
Const CON_DATA_SUM_START  = 5		'科目金額開始
Const CON_NEXT_SUM_END_CD = 99999999'集計CD終端
Const CON_NEXT_SUM_END_NM  = ""		'集計名終端

Const CON_WIDTH_TENPO_CD  = 40		'テーブル幅：店舗CD
Const CON_WIDTH_TENPO_NM  = 220		'テーブル幅：店舗名
Const CON_WIDTH_KAMOKU  = 90		'テーブル幅：科目○○
Const CON_WIDTH_TOTAL  = 70			'テーブル幅：合計


	'◆◆◆科目計・平均・合計・最大・最少を求めるための変数を初期化◆◆◆
	Redim xSubTotalKamoku(Ubound(apstrMeisaiHeaderData,2),1)'科目小計
	Redim xTotalKamoku(Ubound(apstrMeisaiHeaderData,2))		'科目合計
	Redim xTotalTenpo(Ubound(apstrMeisaiHeaderData,2))		'店舗合計
	Redim xAvgCnt(Ubound(apstrMeisaiHeaderData,2))			'0以外の金額の数(平均を求めるための分母)
	Redim xMaxValue(Ubound(apstrMeisaiHeaderData,2))		'最大値
	Redim xMinValue(Ubound(apstrMeisaiHeaderData,2))		'最小値
	'科目の数だけループ
	For xIdx = 0 To Ubound(apstrMeisaiHeaderData,2)
		xSubTotalKamoku(xIdx,0) = 0							'科目小計の科目数分0をセット
		xTotalKamoku(xIdx) = 0								'科目合計の科目数分0をセット
		xAvgCnt(xIdx) = 0									'0以外の金額の数の科目数分0をセット
		xMaxValue(xIdx) = 0									'最大値の科目数分0をセット
		xMinValue(xIdx) = ""								'最小値の科目数分""(数値より大きい文字)をセット
	Next
	xTotalTenpo(0) = 0
	xTotal = 0

	'◆◆◆色変更用に科目金額の最大・最少を求める◆◆◆
	'xMaxValue()に科目金額最大をセット
	'xMinValue()に科目金額最小をセット
	'横ループ(科目単位)
	For xIdx = 0 To Ubound(apstrMeisaiHeaderData,2)
		'縦ループ(店舗単位)
		For xIdy = 0 To Ubound(apstrMeisaiDetailData,2)
			'科目金額が0円でない場合
			If apstrMeisaiDetailData(CON_DATA_SUM_START+xIdx, xIdy) <> 0 Then
				'科目金額＞科目金額最大ワークの場合
				If apstrMeisaiDetailData(CON_DATA_SUM_START+xIdx, xIdy) > xMaxValue(xIdx) Then
					'科目金額最大ワークに科目金額をセット
					xMaxValue(xIdx) = apstrMeisaiDetailData(CON_DATA_SUM_START+xIdx, xIdy)
				End If
				'科目金額＜科目金額最小ワークの場合
				If apstrMeisaiDetailData(CON_DATA_SUM_START+xIdx, xIdy) < xMinValue(xIdx) Then
					'科目金額最小ワークに科目金額をセット
					xMinValue(xIdx) = apstrMeisaiDetailData(CON_DATA_SUM_START+xIdx, xIdy)
				End If
			End If
		Next
	Next

	'◆◆◆科目の可変に合わせて明細テーブルの幅を設定◆◆◆
	xTableWidth = CON_WIDTH_TENPO_CD _
		        + (CON_WIDTH_TENPO_NM) _
			    + CON_WIDTH_KAMOKU * (Ubound(apstrMeisaiHeaderData,2) + 1) _
				+ CON_WIDTH_TOTAL

	'◆◆◆地区／業態／企業計、および合計の計算◆◆◆
	Dim xSumCnt		'地区／業態／企業数
	Dim xSumCntWk		'地区／業態／企業数ワーク
	xSumCnt = 1
	'縦ループ(店舗単位)
	For xIdy = 0 To Ubound(apstrMeisaiDetailData,2)
		'横ループ(科目単位)
		For xIdx = 0 To Ubound(apstrMeisaiHeaderData,2)
			'金額が0じゃない場合
			If apstrMeisaiDetailData(CON_DATA_SUM_START+xIdx,xIdy) <> 0 Then
				'地区計／業態計／企業計
				xSubTotalKamoku(xIdx,xSumCnt-1) = xSubTotalKamoku(xIdx,xSumCnt-1) + apstrMeisaiDetailData(CON_DATA_SUM_START+xIdx,xIdy)
				'合計
				xTotalKamoku(xIdx) = xTotalKamoku(xIdx) + apstrMeisaiDetailData(CON_DATA_SUM_START+xIdx,xIdy)
				'店舗明細無しがチェックOFFの場合
				If apstrTotalOnly = 0 Then
					'平均用の分母
					xAvgCnt(xIdx) = xAvgCnt(xIdx) + 1
				End If
			End If
		Next

		'店舗毎の合計
		xTotalTenpo(xSumCnt-1) = xTotalTenpo(xSumCnt-1) + apstrMeisaiDetailData(CON_DATA_TOTAL,xIdy)
		'全体合計
		xTotal = xTotal + apstrMeisaiDetailData(CON_DATA_TOTAL,xIdy)

'		'横ループ(科目単位)
'		For xIdx = 0 To Ubound(xSubTotalKamoku)
'			'店舗毎の合計
'			xTotalTenpo(xSumCnt-1) = xTotalTenpo(xSumCnt-1) + xSubTotalKamoku(xIdx,xSumCnt-1)
'			'全体合計
'			xTotal = xTotal + xSubTotalKamoku(xIdx,xSumCnt-1)
'		Next
		
		'最終データではない場合
		If xIdy < Ubound(apstrMeisaiDetailData,2) Then
			'次の地区／業態／企業CDをセット
			xNextSumCd = apstrMeisaiDetailData(CON_DATA_SUM_CD,xIdy+1)
			'次の地区／業態／企業名をセット
			xNextSumNm = apstrMeisaiDetailData(CON_DATA_SUM_NM,xIdy+1)
		Else
			'終端コードをセット
			xNextSumCd = CON_NEXT_SUM_END_CD
			xNextSumNm = CON_NEXT_SUM_END_NM
		End If
		'次の地区／業態／企業が異なる場合
		If CLng(apstrMeisaiDetailData(CON_DATA_SUM_CD,xIdy)) <> CLng(xNextSumCd) Or _
			apstrMeisaiDetailData(CON_DATA_SUM_NM,xIdy) <> xNextSumNm Then
			'地区／業態／企業計を追加
			Redim Preserve xSubTotalKamoku(Ubound(apstrMeisaiHeaderData,2),xSumCnt+1)
			'初期化
			For xIdx = 0 To Ubound(apstrMeisaiHeaderData,2)
				xSubTotalKamoku(xIdx,xSumCnt) = 0
			Next
			Redim Preserve xTotalTenpo(xSumCnt+1)
			xTotalTenpo(xSumCnt) = 0
			xSumCnt = xSumCnt +1
		End If
	Next

	'店舗明細無しがチェックONの場合、平均用の分母は科目計より求める
	If apstrTotalOnly = 1 Then
		For xIdy = 0 To Ubound(xSubTotalKamoku,2) - 1
			For xIdx = 0 To Ubound(xSubTotalKamoku)
				If xSubTotalKamoku(xIdx,xIdy) <> 0 Then
					'平均用の分母
					xAvgCnt(xIdx) = xAvgCnt(xIdx) + 1
				End If
			Next
		Next
	End If
			
	xSumCntWk = xSumCnt
	xSumCnt = 1
%>
<!-- 明細 -->
<table class="tbl_radius tbl_shadow tbl_center" width="<%=xTableWidth%>px" style="margin:5px;">
<colgroup>
	<col width="<%=CON_WIDTH_TENPO_CD%>px"><%'店舗%>
	<col width="<%=CON_WIDTH_TENPO_NM%>px"><%'店舗名%>
<%	For xIdx = 0 To Ubound(apstrMeisaiHeaderData,2)%>
	<col width="<%=CON_WIDTH_KAMOKU%>px"><%'科目○○%>
<%	Next%>
	<col width="<%=CON_WIDTH_TOTAL%>px"><%'合計%>
</colgroup>
	<thead>
		<tr>
			<td class="cell_header cell_center">店舗</td>
			<td class="cell_header cell_center">店舗名</td>
<%	For xIdx = 0 To Ubound(apstrMeisaiHeaderData,2)%>
			<td class="cell_header cell_center"><%=apstrMeisaiHeaderData(CON_HEAD_KAMOKU_CD,xIdx)%><br><%=apstrMeisaiHeaderData(CON_HEAD_KAMOKU_NM,xIdx)%></td><%'科目○○%>
<%	Next%>
			<td class="cell_header cell_center">合計</td>
		</tr>
	</thead>
	<tbody>
<%	For xIdy = 0 To Ubound(apstrMeisaiDetailData,2)
		'店舗明細無しがチェックOFFの場合
		If apstrTotalOnly = 0 Then
%>
		<tr>
			<td class="cell_field cell_right"><%= apstrMeisaiDetailData(CON_DATA_TENPO_CD,xIdy) %></td>
			<td class="cell_field cell_left"><%= apstrMeisaiDetailData(CON_DATA_TENPO_NM,xIdy) %></td>
		<%	For xIdx = 0 To Ubound(apstrMeisaiHeaderData,2)
				If CStr(Session("wk_ComType")) <> CON_TENPO Then'店舗以外
					If xMaxValue(xIdx) <> 0 And xMaxValue(xIdx) = apstrMeisaiDetailData(CON_DATA_SUM_START+xIdx,xIdy) Then
			%>
			<td class="cell_right tdMeisai maxColor"><%= FormatNumber(apstrMeisaiDetailData(CON_DATA_SUM_START+xIdx,xIdy),0,-1,0,-1) %></td>
			<%
					ElseIf xMinValue(xIdx) <> "" And xMinValue(xIdx) = apstrMeisaiDetailData(CON_DATA_SUM_START+xIdx,xIdy) Then
			%>
			<td class="cell_right tdMeisai minColor"><%= FormatNumber(apstrMeisaiDetailData(CON_DATA_SUM_START+xIdx,xIdy),0,-1,0,-1) %></td>
			<%
					Else
			%>
			<td class="cell_field cell_right"><%= FormatNumber(apstrMeisaiDetailData(CON_DATA_SUM_START+xIdx,xIdy),0,-1,0,-1) %></td>
			<%
					End If
				Else
			%>
			<td class="cell_field cell_right"><%= FormatNumber(apstrMeisaiDetailData(CON_DATA_SUM_START+xIdx,xIdy),0,-1,0,-1) %></td>
			<%
				End If
			Next
			%>
			<td class="cell_field cell_field_sum1 cell_right"><%= FormatNumber(apstrMeisaiDetailData(CON_DATA_TOTAL,xIdy),0,-1,0,-1) %></td>
		</tr>
<%
		End If
		
		'最終データではない場合
		If xIdy < Ubound(apstrMeisaiDetailData,2) Then
			'次の地区／業態／企業CDをセット
			xNextSumCd = apstrMeisaiDetailData(CON_DATA_SUM_CD,xIdy+1)
			'次の地区／業態／企業名をセット
			xNextSumNm = apstrMeisaiDetailData(CON_DATA_SUM_NM,xIdy+1)
		Else
			'終端コードをセット
			xNextSumCd = CON_NEXT_SUM_END_CD
			xNextSumNm = CON_NEXT_SUM_END_NM
		End If
		
		'出力順が店舗以外の場合
		If apstrOutputOrder <> P_CON_SEARCH_ORDER_TENPO Then
			'次の地区／業態／企業が異なる場合は計を出力
			If CLng(apstrMeisaiDetailData(CON_DATA_SUM_CD,xIdy)) <> CLng(xNextSumCd) Or _
				apstrMeisaiDetailData(CON_DATA_SUM_NM,xIdy) <> xNextSumNm Then
				'地区／業態／企業計のラベルセット
				Select Case apstrOutputOrder
				Case P_CON_SEARCH_ORDER_CHIKU
					xSumNm = "《地区計》  "
				Case P_CON_SEARCH_ORDER_GYOTA
					xSumNm = "《業態計》  "
				Case P_CON_SEARCH_ORDER_KIGYO
					xSumNm = "《企業計》  "
				End Select
				'地区／業態／企業のコードと名称をセット
				xSumNm = xSumNm & apstrMeisaiDetailData(CON_DATA_SUM_CD,xIdy) & "：" _
				                & apstrMeisaiDetailData(CON_DATA_SUM_NM,xIdy) 
%>
		<tr>
			<td class="cell_field cell_field_subtotal cell_left" colspan="2"><%=xSumNm%></td>
			<%
				For xIdx = 0 To Ubound(apstrMeisaiHeaderData,2)%>
			<td class="cell_field cell_field_subtotal cell_right"><%=FormatNumber(xSubTotalKamoku(xIdx,xSumCnt-1),0,-1,0,-1)%></td>
			<%
				Next
			%>
			<%
				'店舗明細無しがチェックOFFの場合
				If apstrTotalOnly = 0 Then
			%>
			<td class="cell_field cell_field_subtotal cell_right"><%=FormatNumber(xTotalTenpo(xSumCnt-1),0,-1,0,-1)%></td>
			<%
				Else
			%>
			<td class="cell_field cell_field_sum1 cell_right"><%=FormatNumber(xTotalTenpo(xSumCnt-1),0,-1,0,-1)%></td>
			<%
				End If
			%>
		</tr>
<%
				'地区／業態／企業のカウントアップ
				xSumCnt = xSumCnt +1
			End If
		End If
%>
<%	Next%>
<%
		If CStr(Session("wk_ComType")) <> CON_TENPO Then'店舗以外
%>
		<tr>
			<td class="cell_field cell_field_sum2 cell_right" colspan="2">平均</td>
	<%	For xIdx = 0 To Ubound(apstrMeisaiHeaderData,2)
			If xAvgCnt(xIdx) <> 0 Then
				xAvgData = xTotalKamoku(xIdx)/xAvgCnt(xIdx)
			Else
				xAvgData = 0
			End If
	%>
			<td class="cell_field cell_field_sum2 cell_right"><%=FormatNumber(xAvgData,0,-1,0,-1)%></td>
	<%	Next%>
			<td class="cell_field cell_field_sum1 cell_right"></td>
		</tr>
<%
		End If
%>
		<tr>
			<td class="cell_field cell_field_sum1 cell_right" colspan="2">合計</td>
	<%
		For xIdx = 0 To Ubound(apstrMeisaiHeaderData,2)
	%>
			<td class="cell_field cell_field_sum1 cell_right"><%=FormatNumber(xTotalKamoku(xIdx),0,-1,0,-1)%></td>
	<%	Next%>
			<td class="cell_field cell_field_sum1 cell_right"><%=FormatNumber(xTotal,0,-1,0,-1)%></td>
		</tr>
	</tbody>
</table>
<%
End Sub
%>

<%
Sub asCheckNoSelect(ByRef rstrList)
'************************************************************************
'*	関数名			: Sub asCheckNoSelect
'*	機能概要		: カンマ区切りリスト文字列が"0"を含む時、"0"にする。
'*	引数			: ByRef rstrList :カンマ区切りリスト文字列(INOUT)
'*	備考			:
'*  更新履歴		: default.aspに準じる
'************************************************************************
Dim xTmpArr
Dim xTmp
	xTmpArr = Split(rstrList, ",")
	For Each xTmp In xTmpArr
		If Trim(xTmp) = "0" Then
			rstrList = "0"
			Exit For
		End If
	Next
End Sub
%>

<%
Function afFormatDate(vDate)
'************************************************************************
'*  関数名　　　: Function afFormatDate()
'*  機能概要　　: YYYY/MM/DD⇒YYYY年MM月DD日(曜日)への変換
'*  引数　　　　: 日付(YYYY/MM/DD)
'*  戻り値　　　: 日付(YYYY年MM月DD日(曜日))
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.3 新規作成 by 福岡
'************************************************************************
	afFormatDate = Left(vDate, 4)   & "年" _
				&  Mid(vDate, 6, 2) & "月" _
				&  Right(vDate, 2)  & "日" _
				& "（" & WeekdayName(WeekDay(vDate),true) & "）"

End Function 
%>
