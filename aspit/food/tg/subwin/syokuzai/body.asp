<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : body.asp
'*  版数        : 001
'*  機能概要    : 食材一覧画面を表示
'*  備考        :
'*  更新履歴    : 2006/02/28 Rev 1.0.0 版数を001とする by toho大森
'*              : Rev 23.2.20   V2A9-104 食材マスタ自動削除プログラム構築 削除予定食材を非表示とする by 川上
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../../common/include.asp"-->
<!--#INCLUDE FILE="../../../common_t/vbs_sql_shokuzai.asp"-->
<!--#INCLUDE FILE="../../../common_t/vbs_vbscript.asp"-->
<!--#INCLUDE FILE="../../../common_t/vbs_const.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title></title>
<link rel="StyleSheet" type="text/css" href="../<% = SUBWIN_STYLESHEET %>">
</head>

<%
	Dim agvalTblData()		'検索結果データ
	Dim agintRcdNum			'レコードナンバー
	Dim agintTotalData		'検索データ総数
	Dim agintResultFlg      '検索結果フラグ
	Dim agintIndex			'カウンタ
	Dim aglngKigyoCd		'検索条件・引数(企業CD)
	dim agstrKaishibi		'検索条件・引数(仕入先開始日)
	dim agstrTenpoCd		'検索条件・引数(店舗ｺｰﾄﾞ)
	dim agstrTaisyoYM		'検索条件・引数(対象年月)
	
	If Request("hidKensakuHoukou") = "" Then
		Call asEditDefault()
	Else
		Call asEditTable()
	End If
%>

<%
Sub asEditDefault()
%>
	<body>
	</body>
	</html>
<%
End Sub
%>
<%
Sub asEditTable()
	dim apintSyokuzai_From		'検索条件(食材CDFROM)
	dim apintSyokuzai_To		'検索条件(食材CDTO)
	dim apstrSyokuzai_Nm		'検索条件(食材名称)
	dim apstrBumonCd			'検索条件・引数(部門ｺｰﾄﾞ)
	dim apstrHaisoPatternCd		'検索条件・引数(配送ﾊﾟﾀｰﾝｺｰﾄﾞ)

	dim apstrSQL				'SQL文格納変数
	
	Dim xObjArgument
    '共通SQL関数用オブジェクト生成
    Set xObjArgument = New Argument_TenpoShiyoShokuzai
    
    xObjArgument.Select_KigyoItem = True
    xObjArgument.Select_ShiiresakiItem = True
	
	'検索食材CD
	apintSyokuzai_From = Request("txtFrom")
	apintSyokuzai_To = Request("txtTo")
	
	'検索食材名
	if Request("txtKana")="" then
		apstrSyokuzai_Nm = ""
	else
		apstrSyokuzai_Nm = Request("txtKana")
	end if

	'引継情報
	agstrKaishibi = Request.QueryString("cgstrKaishibi")
	agstrTenpoCd = Request.QueryString("cgstrTenpoCd")
	apstrBumonCd = Request.QueryString("cgstrBumonCd")
	apstrHaisoPatternCd = Request.QueryString("cgstrHaisoPatternCd")

	'対象日の月度を求める
	if afGetHiduke() = false then exit sub
	
	'データベース接続
	if cfConnectDatabase = false then
		exit sub
	end if
	
	' SELECT
	apstrSQL = apstrSQL & " SELECT DISTINCT"
	apstrSQL = apstrSQL & "  [SYOKUZAI].[企業食材CD]"
	apstrSQL = apstrSQL & " ,[SYOKUZAI].[企業食材名称]" 
	apstrSQL = apstrSQL & " FROM  (" & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument) & ") AS SYOKUZAI "
    If CInt(apstrHaisoPatternCd) <> 0 Then
        apstrSQL = apstrSQL & " INNER JOIN [M_配送部門追加配送ﾊﾟﾀｰﾝ] ON"
        apstrSQL = apstrSQL & "     [SYOKUZAI].[企業CD] = [M_配送部門追加配送ﾊﾟﾀｰﾝ].[企業CD]"
        apstrSQL = apstrSQL & " AND [SYOKUZAI].[企業食材CD] = [M_配送部門追加配送ﾊﾟﾀｰﾝ].[企業食材CD]"
        apstrSQL = apstrSQL & " AND [M_配送部門追加配送ﾊﾟﾀｰﾝ].[配送ﾊﾟﾀｰﾝCD] = " & CInt(apstrHaisoPatternCd)
    End If
	apstrSQL = apstrSQL & " WHERE [SYOKUZAI].[企業CD]=" & Session("wk_ComCD") & " "
	apstrSQL = apstrSQL & " AND   [SYOKUZAI].[店舗CD]=" & agstrTenpoCd & " "
	apstrSQL = apstrSQL & " AND   [SYOKUZAI].[取扱開始日]<='" & agstrKaishibi & "' "
	apstrSQL = apstrSQL & " AND   [SYOKUZAI].[取扱終了日]>'" & agstrKaishibi & "' "
	apstrSQL = apstrSQL & " AND NOT ("
	apstrSQL = apstrSQL & "      [SYOKUZAI].[ロス管理対象区分] = 0 AND "
	apstrSQL = apstrSQL & "      [SYOKUZAI].[半製品区分] = 1 "
	apstrSQL = apstrSQL & "     )"
	'削除予定食材は除外
    apstrSQL = apstrSQL & " AND EXISTS "
    apstrSQL = apstrSQL & "(SELECT * FROM [M_企業食材]"
    apstrSQL = apstrSQL & " WHERE [M_企業食材].[企業CD] = [SYOKUZAI].[企業CD]"
    apstrSQL = apstrSQL & " AND [M_企業食材].[企業食材CD] = [SYOKUZAI].[企業食材CD]"
    apstrSQL = apstrSQL & " AND ISNULL([M_企業食材].[削除予定日付], '9999/99/99') = '9999/99/99'"
    apstrSQL = apstrSQL & ")"
	if (apintSyokuzai_From <> "") then	'企業食材CD FROM・TO
		apstrSQL = apstrSQL & "AND [SYOKUZAI].[企業食材CD] >= '" & apintSyokuzai_From & "' "
	end if
	if (apintSyokuzai_To <> "") then
		apstrSQL = apstrSQL & "AND [SYOKUZAI].[企業食材CD] <= '" & apintSyokuzai_To & "' "
	end if
	if apstrSyokuzai_Nm <> "" then '企業食材名称
		apstrSQL = apstrSQL & "AND [SYOKUZAI].[企業食材名称] like '%" & apstrSyokuzai_Nm & "%' "
	end if

	apstrSQL = apstrSQL & " ORDER BY [SYOKUZAI].[企業食材CD] "

	'apstrSQL = "SELECT VM_企業店舗食材.企業食材CD,VM_企業店舗食材.企業食材名称 "
	'apstrSQL = apstrSQL & "FROM VM_企業店舗食材 " 
	'apstrSQL = apstrSQL & "WHERE VM_企業店舗食材.企業CD=" & Session("wk_ComCD") & " "
	'apstrSQL = apstrSQL & "AND   VM_企業店舗食材.店舗CD=" & agstrTenpoCd & " "
	'apstrSQL = apstrSQL & "AND   VM_企業店舗食材.取扱開始日<='" & agstrKaishibi & "' "
	'apstrSQL = apstrSQL & "AND   VM_企業店舗食材.取扱終了日>'" & agstrKaishibi & "' "
	'if (apintSyokuzai_From <> "") then	'企業食材CD FROM・TO
	'	apstrSQL = apstrSQL & "AND VM_企業店舗食材.企業食材CD >= '" & apintSyokuzai_From & "' "
	'end if
	'if (apintSyokuzai_To <> "") then
	'	apstrSQL = apstrSQL & "AND VM_企業店舗食材.企業食材CD <= '" & apintSyokuzai_To & "' "
	'end if
	'if apstrSyokuzai_Nm <> "" then '企業食材名称
	'	apstrSQL = apstrSQL & "AND VM_企業店舗食材.企業食材名称 like '%" & apstrSyokuzai_Nm & "%' "
	'end if
	'apstrSQL = apstrSQL & " ORDER BY VM_企業店舗食材.企業食材CD "
	
	'検索開始レコード位置設定
	agintRcdNum = Request("hidRcdNumber")

	'検索データの取得
	agintResultFlg = cfMkSearchTbl(apstrSQL,Request("hidKensakuHoukou"),CInt(Request("selHyoujiKensuList")),agintRcdNum,agintTotalData,agvalTblData,true)
	
	select case agintResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		call asNullHTML
	case SQL_DATA_DEL,SQL_NG
	'DBエラー時の処理
		call asErrorHTML		
	case else
	'HTML文作成
		call asEditHTML
	end select
	
	
	
End Sub
%>
<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/13 Ver 001 版数を001とする  by nakamoto
'************************************************************************
	'HTML作成
	%>
	<body>
	
	<% 
	'ページ判定処理
	select case agintResultFlg
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
		'検索結果データ表示
		call asKekkaTbl
		%>
		</body>
		</html>
		<%
	case BUTTON_BACK
	'最後のページのときの処理
		%>
		<table WIDTH="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
			<tr>
				<td NOWRAP align="center" height="27px" valign="top">
				<input type="button" value="前のデータ" id="button1" name="button1" onclick="beforedata.submit();"></td>
				<td NOWRAP align="center" height="27px" valign="top">
				<input type="button" value="次のデータ" id="button1" name="button1" disabled>
				</td>
			</tr>
		</table>
		<%
		'検索結果データ表示
		call asKekkaTbl
		Call asEditBack
		%>
		</body>
		</html>
		<%
	case BUTTON_BOTH
	'途中のページのときの処理
		%>
		<table WIDTH="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
			<tr>
				<td NOWRAP align="center" height="27px" valign="top">
				<input type="button" value="前のデータ" id="button1" name="button1" onclick="beforedata.submit();"></td>
				<td NOWRAP align="center" height="27px" valign="top">
				<input type="button" value="次のデータ" id="button1" name="button1" onclick="nextdata.submit();"></td>
			</tr>
		</table>
		<%
		'検索結果データ表示
		call asKekkaTbl
		Call asEditBack
		Call asEditNext

		%>
		</body>
		</html>
		<%
	case BUTTON_NEXT
		%>
		<table WIDTH="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
			<tr>
				<td NOWRAP align="center" height="27px" valign="top">
				<input type="button" value="前のデータ" id="button1" name="button1" disabled>
				</td>
				<td NOWRAP align="center" height="27px" valign="top">
				<input type="button" value="次のデータ" id="button1" name="button1" onclick="nextdata.submit();"></td>
			</tr>
		</table>
		<%
		'検索結果データ表示
		call asKekkaTbl
		Call asEditNext
		%>
		</body>
		</html>
		<%
	end select %>


<script language="JavaScript">
<!--

function fncSetValue(apstrSyoCd,apstrSyoNm,apstrShiireCd,apstrGyoshokuCd){
//	parent.close();
	<%=Request("cgstrProc") %>
	parent.close();
}
//-->
</script>

<%
end sub
%>

<%
Sub asKekkaTbl()
'************************************************************************
'*  関数名　　: Sub KekkaTbl() 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/13 Ver 001 版数を001とする  by nakamoto
'************************************************************************
Dim apintIndex

	%>

	<table WIDTH="300px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = SUBWIN_TABLE_BORDERCOLOR %>" bordercolordark="<% = SUBWIN_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>">
	<tr ALIGN="center">
		<td NOWRAP bgcolor="<% = SUBWIN_TABLE_TITLE %>" height="15px">
		<font color="white">件数：</font>
		<font color="white"><strong><% = agintTotalData %></strong></font>
		<font color="white">
		件（<% = agintRcdNum/CInt(Request("selHyoujiKensuList"))+1%> / <% = (agintTotalData + CInt(Request("selHyoujiKensuList"))-1)\CInt(Request("selHyoujiKensuList")) %>ページ）
		</font>
		</td>
	</tr>
	</table>

	<table WIDTH="300px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = SUBWIN_TABLE_BORDERCOLOR %>" bordercolordark="<% = SUBWIN_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>">
	<tr>
	<td width="100px" height="15px" align="center" bgcolor="<% = SUBWIN_TABLE_TITLE %>">
		<font color="white">コード</font>
	</td>
	<td width="200px" height="15px" align="center" bgcolor="<% = SUBWIN_TABLE_TITLE %>">
		<font color="white">食材略称</font>
	</td>
	</tr>
	<%
	apintIndex = 0
	Do until apintIndex> ubound(agvalTblData,2) 
		%>
		<tr bgcolor="<% = SUBWIN_TABLE_FIELD %>">
			<!--食材CD-->
			<td width="100px" align="right">
				<a href="JavaScript:fncSetValue('<%= agvalTblData(0,apintIndex) %>','<%= agvalTblData(1,apintIndex) %>',0,0)">
				<% = agvalTblData(0,apintIndex) %></a></td>
			<!--食材名称-->
			<td width="200px">
				<a href="JavaScript:fncSetValue('<%= agvalTblData(0,apintIndex) %>','<%= agvalTblData(1,apintIndex) %>'),0,0">
				<% = cfSetSpace(agvalTblData(1,apintIndex)) %></a></td>
		</tr>
		<%
		apintIndex = apintIndex + 1
	Loop
	%>
	</table>
	<%
end sub
%>


<%
Sub asNullHTML()
'************************************************************************
'*  関数名　　: Sub asNullHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/13 Ver 001 版数を001とする  by nakamoto
'************************************************************************

	'HTML作成
	%>
	<body>
	<center>
	<strong><font color="red">検索データはありませんでした</font></strong>
	<p>
	</center>
	</body>
	</html>
	<%
end sub
%>

<%
Sub asDelHTML()
'************************************************************************
'*  関数名　　: Sub asDelHTML() 
'*  版数　　　: 001
'*  機能概要　: ユーザからのデータ削除時の処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/13 Ver 001 版数を001とする  by nakamoto
'************************************************************************

	'HTML作成
	%>
	<body>
	<center>
	<strong><font color="red">処理がタイムアウトになりました<br>時間をおいて再度実行してください</font></strong>
	<p>
	</center>
	</body>
	</html>
	<%
end sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: asErrorHTML 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/13 Ver 001 版数を001とする  by nakamoto
'************************************************************************
'HTML作成
%>
<body>
<center>
<strong><font color="red">処理がタイムアウトになりました<br>時間をおいて再度実行してください</font></strong>
</center>
</body>
</html>
<%
end sub
%>

<%
Sub asEditBack()
	Call asEditPageMove(2)
End Sub

Sub asEditNext()
	Call asEditPageMove(1)
End Sub

Sub asEditPageMove(xHoukou)
	Dim xstrAction
	Dim xstrFormName
	xstrAction = ""
	xstrAction = xstrAction & "body.asp"
	xstrAction = xstrAction & "?cgstrKaishibi=" & Trim(Request.QueryString("cgstrKaishibi"))
	xstrAction = xstrAction & "&cgstrTenpoCd="  & Trim(Request.QueryString("cgstrTenpoCd"))
	xstrAction = xstrAction & "&cgstrBumonCd="  & Trim(Request.QueryString("cgstrBumonCd"))
	xstrAction = xstrAction & "&cgstrHuriKbn="  & Trim(Request.QueryString("cgstrHuriKbn"))
	xstrAction = xstrAction & "&cgstrHaisoPatternCd="  & Trim(Request.QueryString("cgstrHaisoPatternCd"))
	xstrAction = xstrAction & "&cgstrProc="     & Trim(Request.QueryString("cgstrProc"))
	If xHoukou = 1 Then
		xstrFormName = "nextdata"
	Else
		xstrFormName = "beforedata"
	End If
%>
<form action="<%=xstrAction%>" method="post" name="<%=xstrFormName%>" target="fraBody">
	<input type="hidden" name="hidKensakuHoukou"   value="<%=xHoukou%>">
	<input type="hidden" name="hidRcdNumber"       value="<%=agintRcdNum %>">
	<input type="hidden" name="selHyoujiKensuList" value="<%=Request("selHyoujiKensuList") %>">
	<input type="hidden" name="txtFrom"            value="<%=Request("txtFrom") %>">
	<input type="hidden" name="txtTo"              value="<%=Request("txtTo") %>">
	<input type="hidden" name="txtKana"            value="<%=Request("txtKana") %>">
</form>
<%
End Sub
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
'*  更新履歴　: 2002/02/04 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apstrSql				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
	Dim apstrKessanD			'決算日
	Dim apstrKessanM			'決算月
	Dim apintNendoFlg			'年度ﾌﾗｸﾞ
	Dim apintGetudoFlg			'月度ﾌﾗｸﾞ
	
	'決算月・決算日を抽出
	apstrSql = " SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業" & _
			   " WHERE 企業CD=" & Session("wk_ComCD")

	Select Case cfMkArraySearchData(apstrSql,apintKensu,apstrData,true)
	case SQL_SUCCESS
	case SQL_NG
	'エラー
		call asErrorHTML()
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asNullHTML()
		exit function
	end select
		
	apstrKessanD = right("00" & apstrData(1,0),2)	'決算日
	apstrKessanM = right("00" & apstrData(0,0),2)	'決算月
	apintNendoFlg = apstrData(2,0)					'年度ﾌﾗｸﾞ
	apintGetudoFlg = apstrData(3,0)					'月度ﾌﾗｸﾞ
	
	'対象月度を求める
	call csGetGetudo(agstrKaishibi,apstrKessanD,apintGetudoFlg,agstrTaisyoYM)
	
	afGetHiduke = true

End function
%>

