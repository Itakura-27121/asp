<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../food/common/include.asp"-->
<!--#INCLUDE FILE="../portal/common/include.asp"-->
<!--#INCLUDE FILE="../food/common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : ichiranmeisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 会員情報検索結果画面を表示
'*  備考　　　　　: 
'*  更新履歴　　  : 2009/08/27 Rev 9.8.27 新規作成  by M.Iiduka
'*  更新履歴      : 2011/01/26 Rev 11.1.26 iPad/iPhone対応を追加  by 神田
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PORTAL_STYLESHEET %>">
</head>
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</script>

<%
Dim agvalTblData()		'検索結果データ
Dim agintRcdNum			'レコードナンバー
Dim agintHyoujiKensu	'表示件数
Dim agintTotalData		'検索データ総数
Dim agintResultFlg      '検索結果フラグ
Dim agHyojiTaisyo		'引継ぎ表示対象フラグ
Dim agstrSqlWhere       'SQL-WHERE部
Dim agstrHoziJouken     '保持条件
Dim agintKensakuHoukou	'検索方向

'明細表示設定
Const P_CON_MAX_WIDTH             = 776		'最大表示横幅
Const P_CON_DISPLAY_WIDTH         = 720		'表示横幅
Const P_CON_MAX_INDENT_RANK       = 5		'最大インデント階層数
Const P_CON_TITLE_DROP_LENGTH     = 46		'ﾀｲﾄﾙ省略開始Length
	
	'メイン処理
	call asMain()

    'データベース接続解除
	call cfCloseDatabase
	
Sub asMain()

	'セッションチェック
	if not cfPortalSessionChk then exit sub
	
	'引継ぎデータをセット
	if Request("hidHyojiTaisyo") = "" then
		agHyojiTaisyo = 1
	else
		agHyojiTaisyo = Request("hidHyojiTaisyo")
	end if
	'表示件数
	agintHyoujiKensu = cint(Request("selHyoujiKensuList"))
	'保持条件
	agstrHoziJouken = Request("hidHoziJouken")
	'検索方向
	agintKensakuHoukou = Request("hidKensakuHoukou")
	if CStr(agintKensakuHoukou) = "" then
		agintKensakuHoukou = 0
	end if
	
	'データベース接続
	if not cfConnectDatabase then 
		call csOutputLogTxt(err.number, "asMain(list.asp):データベース接続エラー " &  err.Description, "Error","pdl")
		asErrorHTML(99)
		exit sub
	end if

	select case CStr(Request("hidListPhase"))
	case "9" 'どこからか戻ってきた場合
		agstrHoziJouken = Replace(agstrHoziJouken,"％","%")
	end select
	
	'お知らせデータ取得
	if not afGetOsiraseData then exit sub	
	
	'検索画面表示
	call asEditHTML()

End Sub
%>
<%
Function afGetOsiraseData()
'************************************************************************
'*  関数名　　: Function afGetOsiraseData() 
'*  版数　　　: 001
'*  機能概要　: お知らせデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/08/27 Rev 9.8.27 新規作成  by M.Iiduka
'************************************************************************
Dim xSql
Dim xIdx
Dim apstrKeyword
Dim xAndOr
Dim xShokiFlg
Dim xKeisaiFrom
Dim xKeisaiTo
	
	afGetOsiraseData = false

	apstrKeyword = replace(Request("txtKeyword"),"　"," ")
	apstrKeyword = Trim(apstrKeyword)
	apstrKeyword=Split(apstrKeyword," ")
	
	xSql = "SELECT isnull(重要ﾌﾗｸﾞ,0),CASE WHEN isnull(ファイル名1K,'') = '' THEN 0 ELSE 1 END AS ファイル有無フラグ "
	xSql = xSql & ",タイトル,サブタイトル,掲載開始日,投稿番号 FROM MP_お知らせ "
	xSql = xSql & " WHERE LEFT(投稿番号,3) = 'OSI'"
	
	'管理者でない場合
	if Session("ComType") <> 1 then
		xSql = xSql & " AND 投稿番号 IN ("
		xSql = xSql & "SELECT MP_お知らせ.投稿番号 FROM MP_お知らせ WHERE 投稿対象区分 = 1 "
		xSql = xSql & "UNION "
		xSql = xSql & "SELECT M_お知らせ投稿先.投稿番号 FROM MP_お知らせ LEFT JOIN M_お知らせ投稿先 ON MP_お知らせ.投稿番号= M_お知らせ投稿先.投稿番号 "
		xSql = xSql & "WHERE MP_お知らせ.投稿対象区分=2 AND M_お知らせ投稿先.利用区分 = " & Session("ComType") & " "
		xSql = xSql & "UNION "
		xSql = xSql & "SELECT M_お知らせ投稿先.投稿番号 FROM MP_お知らせ LEFT JOIN M_お知らせ投稿先 ON MP_お知らせ.投稿番号= M_お知らせ投稿先.投稿番号 "
		if CStr(Session("ComType")) = "4" then '店舗ログイン時は企業区分=3として検索
			xSql = xSql & "WHERE MP_お知らせ.投稿対象区分=3 AND M_お知らせ投稿先.企業区分 = 3 "
		else
			xSql = xSql & "WHERE MP_お知らせ.投稿対象区分=3 AND M_お知らせ投稿先.企業区分 = " & Session("ComType") & " "
		end if
		xSql = xSql & "AND M_お知らせ投稿先.企業CD = " & Session("ComCD") & " "
		xSql = xSql & "UNION "
		xSql = xSql & "SELECT M_お知らせ投稿先.投稿番号 FROM MP_お知らせ LEFT JOIN M_お知らせ投稿先 ON MP_お知らせ.投稿番号= M_お知らせ投稿先.投稿番号 "
		xSql = xSql & "LEFT JOIN M_ﾒﾆｭｰ管理 ON M_お知らせ投稿先.ﾒﾆｭｰ番号 = M_ﾒﾆｭｰ管理.ﾒﾆｭｰ番号 "
		xSql = xSql & "WHERE MP_お知らせ.投稿対象区分=4 AND M_ﾒﾆｭｰ管理.企業CD = " & Session("ComCD") & " "
		xSql = xSql & "AND M_ﾒﾆｭｰ管理.ﾕｰｻﾞID = '" & Session("LogonID") & "' "
		xSql = xSql & "UNION "
		xSql = xSql & "SELECT M_お知らせ投稿先.投稿番号 FROM MP_お知らせ LEFT JOIN M_お知らせ投稿先 ON MP_お知らせ.投稿番号= M_お知らせ投稿先.投稿番号 "
		xSql = xSql & "WHERE MP_お知らせ.投稿対象区分 = 5 AND M_お知らせ投稿先.企業CD = " & Session("ComCD") & " "
		xSql = xSql & "AND M_お知らせ投稿先.店舗CD = " & Session("BrcCD") & " "
		xSql = xSql & "AND M_お知らせ投稿先.ﾕｰｻﾞID = '" & Session("LogonID") & "' "
		xSql = xSql & ") "
		
		'未来投稿データは対象外
		xSql = xSql & " AND 掲載開始日<=convert(datetime,'" & left(cfSetDatetime(),10) & "') "
	end if
	
	if ((CStr(Request("selKeisaiYFrom"))="" or CStr(Request("selKeisaiYFrom"))="") and _
			(CStr(Request("selKeisaiYTo"))="" or CStr(Request("selKeisaiYTo"))="")) then
		xSql = xSql & " AND 掲載開始日<=convert(datetime,'" & left(cfSetDatetime(),10) & "') "
		xSql = xSql & " AND 掲載終了日 >= convert(datetime,'" & left(cfSetDatetime(),10) & "')"
	end if

	'カテゴリー
	if CStr(Request("selCategory")) <> "0" then
		agstrSqlWhere = agstrSqlWhere & " AND ｶﾃｺﾞﾘCD = " & Request("selCategory") & " "
	end if
	'投稿対象
	if CStr(Request("selToukoutaishou")) <> "0" then
		agstrSqlWhere = agstrSqlWhere & " AND 投稿対象区分 = " & Request("selToukoutaishou") & " "
	end if
	
	'[掲載開始日]変数セット
	if CStr(Request("selKeisaiYFrom")) = "" then
		xKeisaiFrom = "1/01/01"
	else
		xKeisaiFrom = Request("selKeisaiYFrom") & "/" & right("00" & Request("selKeisaiMFrom"),2) & "/" & right("00" & Request("selKeisaiDFrom"),2)
	end if
	'[掲載終了日]変数セット
	if CStr(Request("selKeisaiYTo")) = "" then
		xKeisaiTo = "9999/12/31"
	else
		xKeisaiTo = Request("selKeisaiYTo") & "/" & right("00" & Request("selKeisaiMTo"),2) & "/" & right("00" & Request("selKeisaiDTo"),2)
	end if
	'掲載期間
	if CStr(Request("selKeisaiYFrom")) <> "" or CStr(Request("selKeisaiYTo")) <> "" then
		agstrSqlWhere = agstrSqlWhere & " AND((掲載開始日 BETWEEN convert(datetime,'" & xKeisaiFrom & "') AND convert(datetime,'" & xKeisaiTo & "'))"
		agstrSqlWhere = agstrSqlWhere & "  or (掲載終了日 BETWEEN convert(datetime,'" & xKeisaiFrom & "') AND convert(datetime,'" & xKeisaiTo & "')) "
		agstrSqlWhere = agstrSqlWhere & "  or (掲載開始日 <= convert(datetime,'" & xKeisaiFrom & "') AND 掲載終了日 >= convert(datetime,'" & xKeisaiTo & "'))) "
	end if
	
	'添付資料
	select case CStr(Request("rdoTemp"))
	case "0" 'なし
		agstrSqlWhere = agstrSqlWhere & " AND isnull(ファイル名1K,'') = ''"
	case "1" 'あり
		agstrSqlWhere = agstrSqlWhere & " AND isnull(ファイル名1K,'') <> ''"
	end select
	'重要
	if CStr(Request("hidJuyo")) = "1" then
		agstrSqlWhere = agstrSqlWhere & " AND 重要フラグ = 1 "
	end if
	'キーワード
	if Ubound(apstrKeyword) >= 0 then
		if CStr(Request("rdoAndOr")) = "1" then
			xAndOr = "OR"
		else
			xAndOr = "AND"
		end if
		
		agstrSqlWhere = agstrSqlWhere & " AND ("
		
		'タイトル・内容 両チェック-------------------------------------------------------
		if CStr(Request("hidTitle")) = "1" and CStr(Request("hidNaiyou")) = "1" then
			agstrSqlWhere = agstrSqlWhere & "("
			xShokiFlg = 0
			for xIdx=0 to Ubound(apstrKeyword) 'タイトル
				if CStr(apstrKeyword(xIdx)) <> "" then
					if xShokiFlg = 0 then
						agstrSqlWhere = agstrSqlWhere & "(タイトル LIKE '%" & Replace(Replace(Replace(apstrKeyword(xIdx),"?","??"),"%","?%"),"_","?_") & "%' ESCAPE '?') "
						xShokiFlg = 1
					else
						agstrSqlWhere = agstrSqlWhere & xAndOr & " (タイトル LIKE '%" & Replace(Replace(Replace(apstrKeyword(xIdx),"?","??"),"%","?%"),"_","?_") & "%' ESCAPE '?') "
					end if
				end if
			next
			agstrSqlWhere = agstrSqlWhere & ") or ("
			xShokiFlg = 0
			for xIdx=0 to Ubound(apstrKeyword) '内容
				if CStr(apstrKeyword(xIdx)) <> "" then
					if xShokiFlg = 0 then
						agstrSqlWhere = agstrSqlWhere & "(内容 LIKE '%" & Replace(Replace(Replace(apstrKeyword(xIdx),"?","??"),"%","?%"),"_","?_") & "%' ESCAPE '?') "
						xShokiFlg = 1
					else
						agstrSqlWhere = agstrSqlWhere & xAndOr & " (内容 LIKE '%" & Replace(Replace(Replace(apstrKeyword(xIdx),"?","??"),"%","?%"),"_","?_") & "%' ESCAPE '?') "
					end if
				end if
			next		
			agstrSqlWhere = agstrSqlWhere & ")"
		end if
		'-------------------------------------------------------------------------------
		
		'タイトルのみチェック------------------------------------------------------------
		if CStr(Request("hidTitle")) = "1" and CStr(Request("hidNaiyou")) <> "1" then
			xShokiFlg = 0
			for xIdx=0 to Ubound(apstrKeyword) 'タイトル
				if CStr(apstrKeyword(xIdx)) <> "" then
					if xShokiFlg = 0 then
						agstrSqlWhere = agstrSqlWhere & "(タイトル LIKE '%" & Replace(Replace(Replace(apstrKeyword(xIdx),"?","??"),"%","?%"),"_","?_") & "%' ESCAPE '?') "
						xShokiFlg = 1
					else
						agstrSqlWhere = agstrSqlWhere & xAndOr & " (タイトル LIKE '%" & Replace(Replace(Replace(apstrKeyword(xIdx),"?","??"),"%","?%"),"_","?_") & "%' ESCAPE '?') "
					end if
				end if
			next
		end if
		'--------------------------------------------------------------------------------

		'内容のみチェック----------------------------------------------------------------
		if CStr(Request("hidTitle")) <> "1" and CStr(Request("hidNaiyou")) = "1" then
			xShokiFlg = 0
			for xIdx=0 to Ubound(apstrKeyword) '内容
				if CStr(apstrKeyword(xIdx)) <> "" then
					if xShokiFlg = 0 then
						agstrSqlWhere = agstrSqlWhere & "(内容 LIKE '%" & Replace(Replace(Replace(apstrKeyword(xIdx),"?","??"),"%","?%"),"_","?_") & "%' ESCAPE '?') "
						xShokiFlg = 1
					else
						agstrSqlWhere = agstrSqlWhere & xAndOr & " (内容 LIKE '%" & Replace(Replace(Replace(apstrKeyword(xIdx),"?","??"),"%","?%"),"_","?_") & "%' ESCAPE '?') "
					end if
				end if
			next
		end if
		'--------------------------------------------------------------------------------
		
		agstrSqlWhere = agstrSqlWhere & ") "
	end if
	
	agstrSqlWhere = agstrSqlWhere & agstrHoziJouken
	
	xSql = xSql & " " & agstrSqlWhere
	xSql = xSql & " ORDER BY 掲載開始日 desc,更新日付 desc "
		
	'検索開始レコード位置設定
	agintRcdNum = Request("hidRcdNumber")
	'検索データの取得
	agintResultFlg = cfMkSearchTbl(xSql,agintKensakuHoukou,agintHyoujiKensu,agintRcdNum,agintTotalData,agvalTblData,false)
	select case agintResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		call asErrorHTML(1)
		exit function
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		call asErrorHTML(2)
		exit function
	case SQL_NG
	'DBエラー時の処理
		call asErrorHTML(99)
		Call csOutputLogTxt(err.number, "afGetOsiraseData(list.asp):" & err.Description & "【SQL】" & xSql, "Error","inf")
		exit function
	end select

	afGetOsiraseData = true

End Function
%>
<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索画面表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/08/27 Rev 9.8.27 新規作成  by M.Iiduka
'************************************************************************
Dim xIdx
%>
<script Language="JavaScript">
<!--
function MovePage(xNum)
{
	frmChgPage.hidRcdNumber.value=<%=agintHyoujiKensu%> * (xNum - 2);
	frmChgPage.submit();
}
//-->
</script>
<body onload="parent.fraKensaku.frmKensaku.hidKensakuFlg.value=1;" style="margin:0px;">
<table cellspacing="0" cellpadding="0" border="0" width="750px" height="100%">
	<tr><td valign="top" height="25px">
	<%
	'ページ判定処理
	select case agintResultFlg
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
	%>
		<table cellspacing="0" cellpadding="0" border="0" width="730px" height="25px" align="center">
			<tr>
				<td align="left" width="20%">&nbsp;</td>
				<td NOWRAP height="21px" align="center" width="60%">
					<font style="font-size:12">件数：</font>
					<font style="font-size:12"><strong><% = agintTotalData %></strong></font>
				<% if CLng(clng(agintTotalData)+clng(agintHyoujiKensu)-1)\clng(agintHyoujiKensu)>1 then	%>
					<font style="font-size:12">件（</font>
					<select name="selPage" style="WIDTH: 45px" onchange="MovePage(this.value);">
					<%for xIdx=1 to (clng(agintTotalData)+clng(agintHyoujiKensu)-1)\clng(agintHyoujiKensu)
						if xIdx = clng(agintRcdNum)/clng(agintHyoujiKensu)+1 then
							%><option value="<%=xIdx%>" selected><%=xIdx%></option><%
						else
							%><option value="<%=xIdx%>"><%=xIdx%></option><%
						end if
					next%></select>
					<font style="font-size:12"> / <% = (clng(agintTotalData)+clng(agintHyoujiKensu)-1)\clng(agintHyoujiKensu) %>ページ）
					</font>
				<% else %>
					<font style="font-size:12">件</font>
				<% end if %>
				</td>
				<td align="right" width="20%">&nbsp;</td>
			</tr>
		</table>
	</td></tr>
		<%
		'検索結果データ表示
		call asKekkaTbl
		call asChgPage

	case BUTTON_BACK
	'最後のページのときの処理
	%>
		<table cellspacing="0" cellpadding="0" border="0" align="left" width="750px">	
			<tr valign="bottom">
			<td align="left" width="200px"><a href="javascript:beforedata.submit();">前の<%=agintHyoujiKensu%>件</a></td>
			<td NOWRAP height="21px" align="center" width="350px">
				<font style="font-size:12">件数：</font>
				<font style="font-size:12"><strong><% = agintTotalData %></strong></font>
				<font style="font-size:12">件（</font>
				<select name="selPage" style="WIDTH: 45px" onchange="MovePage(this.value);">
				<%for xIdx=1 to (clng(agintTotalData)+clng(agintHyoujiKensu)-1)\clng(agintHyoujiKensu)
					if xIdx = clng(agintRcdNum)/clng(agintHyoujiKensu)+1 then
						%><option value="<%=xIdx%>" selected><%=xIdx%></option><%
					else
						%><option value="<%=xIdx%>"><%=xIdx%></option><%
					end if
				next%></select>
				<font style="font-size:12"> / <% = (clng(agintTotalData)+clng(agintHyoujiKensu)-1)\clng(agintHyoujiKensu) %>ページ）
				</font>
			</td>
			<td align="right" width="200px">&nbsp;</td></tr>
		</table>
	</td></tr>
		<%
		'検索結果データ表示
		call asKekkaTbl
		call asEditBack
		call asChgPage

	case BUTTON_BOTH
	'途中のページのときの処理
	%>
	<table cellspacing="0" cellpadding="0" border="0" align="left" width="750px">	
		<tr valign="bottom">
		<td align="left" width="200px"><a href="javascript:beforedata.submit();">前の<%=agintHyoujiKensu%>件</a></td>
		<td NOWRAP height="21px" align="center" width="350px">
			<font style="font-size:12">件数：</font>
			<font style="font-size:12"><strong><% = agintTotalData %></strong></font>
			<font style="font-size:12">件（</font>
			<select name="selPage" style="WIDTH: 45px" onchange="MovePage(this.value);">
			<%for xIdx=1 to (clng(agintTotalData)+clng(agintHyoujiKensu)-1)\clng(agintHyoujiKensu)
				if xIdx = clng(agintRcdNum)/clng(agintHyoujiKensu)+1 then
					%><option value="<%=xIdx%>" selected><%=xIdx%></option><%
				else
					%><option value="<%=xIdx%>"><%=xIdx%></option><%
				end if
			next%></select>
			<font style="font-size:12"> / <% = (clng(agintTotalData)+clng(agintHyoujiKensu)-1)\clng(agintHyoujiKensu) %>ページ）
			</font>
		</td>
		<td align="right" width="200px">&nbsp;&nbsp;&nbsp;<a href="javascript:nextdata.submit();">次の<%=agintHyoujiKensu%>件</a></td></tr>
	</table>
	</td></tr>
		<%
		'検索結果データ表示
		call asKekkaTbl
		call asEditBack
		call asEditNext
		call asChgPage

	case BUTTON_NEXT
	%>
	<table cellspacing="0" cellpadding="0" border="0" align="left" width="750px">	
		<tr valign="bottom">
		<td align="left" width="200px">&nbsp;</td>
		<td NOWRAP height="21px" align="center" width="350px">
			<font style="font-size:12">件数：</font>
			<font style="font-size:12"><strong><% = agintTotalData %></strong></font>
			<font style="font-size:12">件（</font>
			<select name="selPage" style="WIDTH: 45px" onchange="MovePage(this.value);">
			<%for xIdx=1 to (clng(agintTotalData)+clng(agintHyoujiKensu)-1)\clng(agintHyoujiKensu)
				if xIdx = clng(agintRcdNum)/clng(agintHyoujiKensu)+1 then
					%><option value="<%=xIdx%>" selected><%=xIdx%></option><%
				else
					%><option value="<%=xIdx%>"><%=xIdx%></option><%
				end if
			next%></select>
			<font style="font-size:12"> / <% = (clng(agintTotalData)+clng(agintHyoujiKensu)-1)\clng(agintHyoujiKensu) %>ページ）
			</font>
		</td>
		<td align="right" width="200px">&nbsp;&nbsp;&nbsp;<a href="javascript:nextdata.submit();">次の<%=agintHyoujiKensu%>件</a></td>		
	</table>
	</td></tr>
	<%
		'検索結果データ表示
		call asKekkaTbl
		call asEditNext
		call asChgPage
	end select 
	%>
</table>
</body>
</html>

<%
End Sub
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
'*  更新履歴　: 2009/08/27 Rev 9.8.27 新規作成  by M.Iiduka
'************************************************************************
Const IchiranHeadColor = "#ffcc00"					'一覧見出し行の背景色
Const IchiranLineColor1 = "#fafad2"					'一覧行の背景色(偶数行)
Const IchiranLineColor2 = "#ffe4b5"					'一覧行の背景色(奇数行)
Const conTitleLength = 30
Const conShimeiLength = 18

Dim xIdx
Dim xChecked
Dim xColor
%>
<tr><td valign="top" height="25px">
	<table border="0" align="left" width="730px" height="100%">
	<tr bgcolor="<%=IchiranHeadColor%>" height="22px">			
		<th width="5%">重要</th>	
		<th width="5%">添付</th>
		<th width="29%">タイトル</th>
		<th width="*">概要</th>
		<th width="15%">投稿日</th>					
	</tr>
	</table>
</td></tr>
<tr><td valign="top">
<%If Cstr(Trim(Session("LogonDevice"))) <> G_CON_IPAD And Cstr(Trim(Session("LogonDevice"))) <> G_CON_IPHONE Then%>
	<!--iPad,iPhoneﾛｸﾞｵﾝ時以外は、ｽｸﾛｰﾙさせる-->
	<div id="divList" style="height:100%;overflow-y:auto;">
<%End If%>
	<table border="0" align="left" width="730px">
<%'▼ﾙｰﾌﾟ開始
for xIdx = 0 to ubound(agvalTblData,2) 
	'背景色の設定
	if Int((xIdx+1)/2+0.4) = Round((xIdx+1)/2+0.4) then
		xColor = IchiranLineColor1
	else
		xColor = IchiranLineColor2
	end if%>	
		<tr bgcolor="<%=xColor%>" height="22px">
		<%if CStr(agvalTblData(0,xIdx))="1" then  %>
			<td width="5%" align="center"><img src="../image/mark/caution.gif" WIDTH="5" HEIGHT="16">&nbsp;</td>
		<%else  %>
			<td width="5%" align="center">&nbsp;</td>
		<%end if  %>
		<%if CStr(agvalTblData(1,xIdx))="0" then  %>
			<td width="5%" align="center">&nbsp;</td>
		<%else  %>
			<td width="5%" align="center"><img src="../image/mark/ix_leaf.gif" WIDTH="14" HEIGHT="18">&nbsp;</td>
		<%end if  %>
			<td width="29%" align="left" nowrap>
				<div style="width:205px; text-overflow:ellipsis; overflow:hidden; color:#0000CD;">
					<a href="javascript:frmList.hidToukouNo.value='<%=agvalTblData(5,xIdx)%>';frmList.submit();" style="color:#0000CD;"><%=agvalTblData(2,xIdx)%></a>
				</div></td>
			<td width="*" align="left" nowrap>
				<div style="width:330px; text-overflow:ellipsis; overflow:hidden;"><%=agvalTblData(3,xIdx)%></div></td>
			<td width="15%" align="center"><%=agvalTblData(4,xIdx)%></td>
		</tr>
<%next
'▲ﾙｰﾌﾟ終了%>
	</table>
<%If Cstr(Trim(Session("LogonDevice"))) <> G_CON_IPAD And Cstr(Trim(Session("LogonDevice"))) <> G_CON_IPHONE Then%>
	</div><!--divListの終わり-->
<%End If%>
</td></tr>

<form action="meisai.asp" method="post" id="frmList" name="frmList" target="_parent">
	<input type="hidden" name="hidKensakuHoukou" value="<%=agintKensakuHoukou%>">
	<input type="hidden" name="hidRcdNumber" value="<%=Request("hidRcdNumber")%>">
	<input type="hidden" name="hidPhase" value="1">
	<input type="hidden" name="hidToukouNo" value="0">
	<input type="hidden" name="hidKensakuFlg" value="<%=Request("hidKensakuFlg")%>">
	<input type="hidden" name="hidHoziJouken" value="<%=agstrSqlWhere%>">
	<input type="hidden" name="hidTitle" value="<%=Request("hidTitle")%>">
	<input type="hidden" name="hidNaiyou" value="<%=Request("hidNaiyou")%>">
	<input type="hidden" name="txtKeyword" value="<%=Request("txtKeyword")%>">
	<input type="hidden" name="rdoAndOr" value="<%=Request("rdoAndOr")%>">
	<input type="hidden" name="hidJuyo" value="<%=Request("hidJuyo")%>">
	<input type="hidden" name="selKeisaiYFrom" value="<%=Request("selKeisaiYFrom")%>">
	<input type="hidden" name="selKeisaiMFrom" value="<%=Request("selKeisaiMFrom")%>">
	<input type="hidden" name="selKeisaiDFrom" value="<%=Request("selKeisaiDFrom")%>">
	<input type="hidden" name="selKeisaiYTo" value="<%=Request("selKeisaiYTo")%>">
	<input type="hidden" name="selKeisaiMTo" value="<%=Request("selKeisaiMTo")%>">
	<input type="hidden" name="selKeisaiDTo" value="<%=Request("selKeisaiDTo")%>">
	<input type="hidden" name="selToukoutaishou" value="<%=Request("selToukoutaishou")%>">
	<input type="hidden" name="selCategory" value="<%=Request("selCategory")%>">
	<input type="hidden" name="hidSentaku" value="<%=Request("hidSentaku")%>">
	<!--遷移からの戻り時、検索条件項目にセットする値↓-->
	<input type="hidden" name="hidHoziKensu" value="<%=Request("hidHoziKensu")%>">
	<input type="hidden" name="hidHoziCategory" value="<%=Request("hidHoziCategory")%>">
	<input type="hidden" name="hidHoziToukouTaishou" value="<%=Request("hidHoziToukouTaishou")%>">
	<input type="hidden" name="hidHoziKeyword" value="<%=Request("hidHoziKeyword")%>">
	<input type="hidden" name="hidHoziAndOr" value="<%=Request("hidHoziAndOr")%>">
	<input type="hidden" name="hidHoziKeywordTitle" value="<%=Request("hidHoziKeywordTitle")%>">
	<input type="hidden" name="hidHoziKeywordNaiyou" value="<%=Request("hidHoziKeywordNaiyou")%>">
	<input type="hidden" name="hidHoziDateFromY" value="<%=Request("hidHoziDateFromY")%>">
	<input type="hidden" name="hidHoziDateFromM" value="<%=Request("hidHoziDateFromM")%>">
	<input type="hidden" name="hidHoziDateFromD" value="<%=Request("hidHoziDateFromD")%>">
	<input type="hidden" name="hidHoziDateToY" value="<%=Request("hidHoziDateToY")%>">
	<input type="hidden" name="hidHoziDateToM" value="<%=Request("hidHoziDateToM")%>">
	<input type="hidden" name="hidHoziDateToD" value="<%=Request("hidHoziDateToD")%>">
	<input type="hidden" name="hidHoziTemp" value="<%=Request("hidHoziTemp")%>">
	<input type="hidden" name="hidHoziJuyo" value="<%=Request("hidHoziJuyo")%>">
	<input type="hidden" name="hidHoziSentaku" value="<%=Request("hidHoziSentaku")%>">
	<!--遷移からの戻り時、検索条件項目にセットする値↑-->
</form>

<%
end sub
%>

<%
Sub asChgPage()
'************************************************************************
'*  関数名　　: asChgPage 
'*  版数　　　: 001
'*  機能概要　: ページ遷移
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/08/27 Rev 9.8.27 新規作成  by M.Iiduka
'************************************************************************
	'HTML作成
%>
	<form action="list.asp" method="post" name="frmChgPage" target="fraList">
		<input type="hidden" name="hidKensakuHoukou" value="1">
		<input type="hidden" name="hidRcdNumber" value="<%=agintRcdNum%>">
		<input type="hidden" name="selHyoujiKensuList" value="<%=agintHyoujiKensu%>">
		
		<input type="hidden" name="hidKensakuFlg" value="<%=Request("hidKensakuFlg")%>">
		<input type="hidden" name="hidHoziJouken" value="<%=agstrSqlWhere%>">
		<input type="hidden" name="hidTitle" value="<%=Request("hidTitle")%>">
		<input type="hidden" name="hidNaiyou" value="<%=Request("hidNaiyou")%>">
		<input type="hidden" name="txtKeyword" value="<%=Request("txtKeyword")%>">
		<input type="hidden" name="rdoAndOr" value="<%=Request("rdoAndOr")%>">
		<input type="hidden" name="hidJuyo" value="<%=Request("hidJuyo")%>">
		<input type="hidden" name="selKeisaiYFrom" value="<%=Request("selKeisaiYFrom")%>">
		<input type="hidden" name="selKeisaiMFrom" value="<%=Request("selKeisaiMFrom")%>">
		<input type="hidden" name="selKeisaiDFrom" value="<%=Request("selKeisaiDFrom")%>">
		<input type="hidden" name="selKeisaiYTo" value="<%=Request("selKeisaiYTo")%>">
		<input type="hidden" name="selKeisaiMTo" value="<%=Request("selKeisaiMTo")%>">
		<input type="hidden" name="selKeisaiDTo" value="<%=Request("selKeisaiDTo")%>">
		<input type="hidden" name="selToukoutaishou" value="<%=Request("selToukoutaishou")%>">
		<input type="hidden" name="selCategory" value="<%=Request("selCategory")%>">
		<input type="hidden" name="hidSentaku" value="<%=Request("hidSentaku")%>">
		<!--遷移からの戻り時、検索条件項目にセットする値↓-->
		<input type="hidden" name="hidHoziKensu" value="<%=Request("hidHoziKensu")%>">
		<input type="hidden" name="hidHoziCategory" value="<%=Request("hidHoziCategory")%>">
		<input type="hidden" name="hidHoziToukouTaishou" value="<%=Request("hidHoziToukouTaishou")%>">
		<input type="hidden" name="hidHoziKeyword" value="<%=Request("hidHoziKeyword")%>">
		<input type="hidden" name="hidHoziAndOr" value="<%=Request("hidHoziAndOr")%>">
		<input type="hidden" name="hidHoziKeywordTitle" value="<%=Request("hidHoziKeywordTitle")%>">
		<input type="hidden" name="hidHoziKeywordNaiyou" value="<%=Request("hidHoziKeywordNaiyou")%>">
		<input type="hidden" name="hidHoziDateFromY" value="<%=Request("hidHoziDateFromY")%>">
		<input type="hidden" name="hidHoziDateFromM" value="<%=Request("hidHoziDateFromM")%>">
		<input type="hidden" name="hidHoziDateFromD" value="<%=Request("hidHoziDateFromD")%>">
		<input type="hidden" name="hidHoziDateToY" value="<%=Request("hidHoziDateToY")%>">
		<input type="hidden" name="hidHoziDateToM" value="<%=Request("hidHoziDateToM")%>">
		<input type="hidden" name="hidHoziDateToD" value="<%=Request("hidHoziDateToD")%>">
		<input type="hidden" name="hidHoziTemp" value="<%=Request("hidHoziTemp")%>">
		<input type="hidden" name="hidHoziJuyo" value="<%=Request("hidHoziJuyo")%>">
		<input type="hidden" name="hidHoziSentaku" value="<%=Request("hidHoziSentaku")%>">
		<!--遷移からの戻り時、検索条件項目にセットする値↑-->
	</form>
<%
End Sub
%>

<%
Sub asEditBack()
'************************************************************************
'*  関数名　　: asEditBack 
'*  版数　　　: 001
'*  機能概要　: 前へリンク押下
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/08/27 Rev 9.8.27 新規作成  by M.Iiduka
'************************************************************************
	'HTML作成
%>
	<form action="list.asp" method="post" name="beforedata" target="fraList">
		<input type="hidden" name="hidKensakuHoukou" value="2">
		<input type="hidden" name="hidRcdNumber" value="<%=agintRcdNum%>">
		<input type="hidden" name="selHyoujiKensuList" value="<%=agintHyoujiKensu%>">
		
		<input type="hidden" name="hidKensakuFlg" value="<%=Request("hidKensakuFlg")%>">
		<input type="hidden" name="hidHoziJouken" value="<%=agstrSqlWhere%>">
		<input type="hidden" name="hidTitle" value="<%=Request("hidTitle")%>">
		<input type="hidden" name="hidNaiyou" value="<%=Request("hidNaiyou")%>">
		<input type="hidden" name="txtKeyword" value="<%=Request("txtKeyword")%>">
		<input type="hidden" name="rdoAndOr" value="<%=Request("rdoAndOr")%>">
		<input type="hidden" name="hidJuyo" value="<%=Request("hidJuyo")%>">
		<input type="hidden" name="selKeisaiYFrom" value="<%=Request("selKeisaiYFrom")%>">
		<input type="hidden" name="selKeisaiMFrom" value="<%=Request("selKeisaiMFrom")%>">
		<input type="hidden" name="selKeisaiDFrom" value="<%=Request("selKeisaiDFrom")%>">
		<input type="hidden" name="selKeisaiYTo" value="<%=Request("selKeisaiYTo")%>">
		<input type="hidden" name="selKeisaiMTo" value="<%=Request("selKeisaiMTo")%>">
		<input type="hidden" name="selKeisaiDTo" value="<%=Request("selKeisaiDTo")%>">
		<input type="hidden" name="selToukoutaishou" value="<%=Request("selToukoutaishou")%>">
		<input type="hidden" name="selCategory" value="<%=Request("selCategory")%>">
		<input type="hidden" name="hidSentaku" value="<%=Request("hidSentaku")%>">
		<!--遷移からの戻り時、検索条件項目にセットする値↓-->
		<input type="hidden" name="hidHoziKensu" value="<%=Request("hidHoziKensu")%>">
		<input type="hidden" name="hidHoziCategory" value="<%=Request("hidHoziCategory")%>">
		<input type="hidden" name="hidHoziToukouTaishou" value="<%=Request("hidHoziToukouTaishou")%>">
		<input type="hidden" name="hidHoziKeyword" value="<%=Request("hidHoziKeyword")%>">
		<input type="hidden" name="hidHoziAndOr" value="<%=Request("hidHoziAndOr")%>">
		<input type="hidden" name="hidHoziKeywordTitle" value="<%=Request("hidHoziKeywordTitle")%>">
		<input type="hidden" name="hidHoziKeywordNaiyou" value="<%=Request("hidHoziKeywordNaiyou")%>">
		<input type="hidden" name="hidHoziDateFromY" value="<%=Request("hidHoziDateFromY")%>">
		<input type="hidden" name="hidHoziDateFromM" value="<%=Request("hidHoziDateFromM")%>">
		<input type="hidden" name="hidHoziDateFromD" value="<%=Request("hidHoziDateFromD")%>">
		<input type="hidden" name="hidHoziDateToY" value="<%=Request("hidHoziDateToY")%>">
		<input type="hidden" name="hidHoziDateToM" value="<%=Request("hidHoziDateToM")%>">
		<input type="hidden" name="hidHoziDateToD" value="<%=Request("hidHoziDateToD")%>">
		<input type="hidden" name="hidHoziTemp" value="<%=Request("hidHoziTemp")%>">
		<input type="hidden" name="hidHoziJuyo" value="<%=Request("hidHoziJuyo")%>">
		<input type="hidden" name="hidHoziSentaku" value="<%=Request("hidHoziSentaku")%>">
		<!--遷移からの戻り時、検索条件項目にセットする値↑-->
	</form>
<%
End Sub
%>

<%
Sub asEditNext()
'************************************************************************
'*  関数名　　: asEditNext 
'*  版数　　　: 001
'*  機能概要　: 次へリンク押下
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/08/27 Rev 9.8.27 新規作成  by M.Iiduka
'************************************************************************
	'HTML作成
%>
	<form action="list.asp" method="post" name="nextdata" target="fraList">
		<input type="hidden" name="hidKensakuHoukou" value="1">
		<input type="hidden" name="hidRcdNumber" value="<%=agintRcdNum%>">
		<input type="hidden" name="selHyoujiKensuList" value="<%=agintHyoujiKensu%>">
		
		<input type="hidden" name="hidKensakuFlg" value="<%=Request("hidKensakuFlg")%>">
		<input type="hidden" name="hidHoziJouken" value="<%=agstrSqlWhere%>">
		<input type="hidden" name="hidTitle" value="<%=Request("hidTitle")%>">
		<input type="hidden" name="hidNaiyou" value="<%=Request("hidNaiyou")%>">
		<input type="hidden" name="txtKeyword" value="<%=Request("txtKeyword")%>">
		<input type="hidden" name="rdoAndOr" value="<%=Request("rdoAndOr")%>">
		<input type="hidden" name="hidJuyo" value="<%=Request("hidJuyo")%>">
		<input type="hidden" name="selKeisaiYFrom" value="<%=Request("selKeisaiYFrom")%>">
		<input type="hidden" name="selKeisaiMFrom" value="<%=Request("selKeisaiMFrom")%>">
		<input type="hidden" name="selKeisaiDFrom" value="<%=Request("selKeisaiDFrom")%>">
		<input type="hidden" name="selKeisaiYTo" value="<%=Request("selKeisaiYTo")%>">
		<input type="hidden" name="selKeisaiMTo" value="<%=Request("selKeisaiMTo")%>">
		<input type="hidden" name="selKeisaiDTo" value="<%=Request("selKeisaiDTo")%>">
		<input type="hidden" name="selToukoutaishou" value="<%=Request("selToukoutaishou")%>">
		<input type="hidden" name="selCategory" value="<%=Request("selCategory")%>">
		<input type="hidden" name="hidSentaku" value="<%=Request("hidSentaku")%>">
		<!--遷移からの戻り時、検索条件項目にセットする値↓-->
		<input type="hidden" name="hidHoziKensu" value="<%=Request("hidHoziKensu")%>">
		<input type="hidden" name="hidHoziCategory" value="<%=Request("hidHoziCategory")%>">
		<input type="hidden" name="hidHoziToukouTaishou" value="<%=Request("hidHoziToukouTaishou")%>">
		<input type="hidden" name="hidHoziKeyword" value="<%=Request("hidHoziKeyword")%>">
		<input type="hidden" name="hidHoziAndOr" value="<%=Request("hidHoziAndOr")%>">
		<input type="hidden" name="hidHoziKeywordTitle" value="<%=Request("hidHoziKeywordTitle")%>">
		<input type="hidden" name="hidHoziKeywordNaiyou" value="<%=Request("hidHoziKeywordNaiyou")%>">
		<input type="hidden" name="hidHoziDateFromY" value="<%=Request("hidHoziDateFromY")%>">
		<input type="hidden" name="hidHoziDateFromM" value="<%=Request("hidHoziDateFromM")%>">
		<input type="hidden" name="hidHoziDateFromD" value="<%=Request("hidHoziDateFromD")%>">
		<input type="hidden" name="hidHoziDateToY" value="<%=Request("hidHoziDateToY")%>">
		<input type="hidden" name="hidHoziDateToM" value="<%=Request("hidHoziDateToM")%>">
		<input type="hidden" name="hidHoziDateToD" value="<%=Request("hidHoziDateToD")%>">
		<input type="hidden" name="hidHoziTemp" value="<%=Request("hidHoziTemp")%>">
		<input type="hidden" name="hidHoziJuyo" value="<%=Request("hidHoziJuyo")%>">
		<input type="hidden" name="hidHoziSentaku" value="<%=Request("hidHoziSentaku")%>">
		<!--遷移からの戻り時、検索条件項目にセットする値↑-->
	</form>
<%
End Sub
%>
<%
Sub asErrorHTML(apintErrCD)
'************************************************************************
'*  関数名　　: asErrorHTML 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/08/27 Rev 9.8.27 新規作成  by M.Iiduka
'************************************************************************
	'HTML作成
%>
<body onload="parent.fraKensaku.frmKensaku.hidKensakuFlg.value=1;">
<center>
	<table cellspacing="0" cellpadding="0" border="0" align="left" width="750px" height="90%">	
	<tr align="center">
	<td>
		<% select case apintErrCD %>
		<% case "1" %>
		<strong><font color="red">検索データはありませんでした</font></strong>
		<% case "2" %>
		<strong><font color="red">他のユーザによりデータが削除されています</font></strong>
		<% case "99" %>
		<strong><font color="red">データベースエラー(管理者に問い合わせてください)</font></strong>
		<% end select %>
	</td>
	</tr>
	</table>
<form action="list.asp" method="post" id="frmList" name="frmList" target="_parent">
<input type="hidden" name="hidHoziJouken" value="<%=agstrSqlWhere%>">
<!--遷移からの戻り時、検索条件項目にセットする値↓-->
<input type="hidden" name="hidHoziKensu" value="<%=Request("hidHoziKensu")%>">
<input type="hidden" name="hidHoziCategory" value="<%=Request("hidHoziCategory")%>">
<input type="hidden" name="hidHoziToukouTaishou" value="<%=Request("hidHoziToukouTaishou")%>">
<input type="hidden" name="hidHoziKeyword" value="<%=Request("hidHoziKeyword")%>">
<input type="hidden" name="hidHoziAndOr" value="<%=Request("hidHoziAndOr")%>">
<input type="hidden" name="hidHoziKeywordTitle" value="<%=Request("hidHoziKeywordTitle")%>">
<input type="hidden" name="hidHoziKeywordNaiyou" value="<%=Request("hidHoziKeywordNaiyou")%>">
<input type="hidden" name="hidHoziDateFromY" value="<%=Request("hidHoziDateFromY")%>">
<input type="hidden" name="hidHoziDateFromM" value="<%=Request("hidHoziDateFromM")%>">
<input type="hidden" name="hidHoziDateFromD" value="<%=Request("hidHoziDateFromD")%>">
<input type="hidden" name="hidHoziDateToY" value="<%=Request("hidHoziDateToY")%>">
<input type="hidden" name="hidHoziDateToM" value="<%=Request("hidHoziDateToM")%>">
<input type="hidden" name="hidHoziDateToD" value="<%=Request("hidHoziDateToD")%>">
<input type="hidden" name="hidHoziTemp" value="<%=Request("hidHoziTemp")%>">
<input type="hidden" name="hidHoziJuyo" value="<%=Request("hidHoziJuyo")%>">
<input type="hidden" name="hidHoziSentaku" value="<%=Request("hidHoziSentaku")%>">
<!--遷移からの戻り時、検索条件項目にセットする値↑-->
</form>
</center>
</body>	
</html>
<%
End sub
%>