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
'*  ファイル名  : list.asp
'*  機能概要    : ダウンロード検索結果画面を表示
'*  備考        : 
'*  更新履歴    : 2009/09/14 Rev 9.9.14 新規作成  by M.Iiduka
'*              : Rev 22.1.11  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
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
Dim agHyojiTaisyo		'引継ぎ表示対象フラグ
Dim agstrSqlWhere       'SQL-WHERE部
Dim agstrHoziJouken     '保持条件
	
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

	'保持条件
	agstrHoziJouken = Replace(Request("hidHoziJouken"),"％","%")
	
	'データベース接続
	if not cfConnectDatabase then 
		call csOutputLogTxt(err.number, "asMain(list.asp):データベース接続エラー " &  err.Description, "Error","pdl")
		asErrorHTML(99)
		exit sub
	end if

	'ダウンロードデータ取得
	if not afGetDownloadData then exit sub	
	
	'検索画面表示
	call asKekkaTbl()

End Sub
%>
<%
Function afGetDownloadData()
'************************************************************************
'*  関数名　　: Function afGetDownloadData() 
'*  版数　　　: 001
'*  機能概要　: ダウンロードデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/09/14 Rev 9.9.14 新規作成  by M.Iiduka
'************************************************************************
Dim xSql
Dim xIdx
Dim apstrKeyword
Dim xAndOr
Dim xShokiFlg
Dim xKeisaiFrom
Dim xKeisaiTo
	
	afGetDownloadData = false

	apstrKeyword = replace(Request("txtKeyword"),"　"," ")
	apstrKeyword = Trim(apstrKeyword)
	apstrKeyword=Split(apstrKeyword," ")
	
	xSql = "SELECT CASE WHEN 掲載開始日 >= convert(varchar(10),DATEADD(day,-7,current_timestamp),111)"
	xSql = xSql & " AND 掲載開始日 <= convert(varchar(10),current_timestamp,111)"
	xSql = xSql & " THEN 1 ELSE 0 END NEWFLG "
	xSql = xSql & ",項目名,概要,掲載開始日,掲載終了日,M_ﾀﾞｳﾝﾛｰﾄﾞ.ﾌｧｲﾙ区分,M_ﾀﾞｳﾝﾛｰﾄﾞﾌｧｲﾙ区分.ﾌｧｲﾙ区分名称,投稿番号 "
	xSql = xSql & " FROM M_ﾀﾞｳﾝﾛｰﾄﾞ LEFT JOIN M_ﾀﾞｳﾝﾛｰﾄﾞﾌｧｲﾙ区分 "
	xSql = xSql & " ON M_ﾀﾞｳﾝﾛｰﾄﾞ.ﾌｧｲﾙ区分 = M_ﾀﾞｳﾝﾛｰﾄﾞﾌｧｲﾙ区分.ﾌｧｲﾙ区分  "
	xSql = xSql & " WHERE LEFT(投稿番号,3) = 'PDL' "
	
	'管理者でない場合
	if Session("ComType") <> 1 then
		xSql = xSql & "AND 投稿番号 IN ("
		xSql = xSql & "SELECT M_ﾀﾞｳﾝﾛｰﾄﾞ.投稿番号 FROM M_ﾀﾞｳﾝﾛｰﾄﾞ WHERE 投稿対象区分 = 1 "
		xSql = xSql & "UNION "
		xSql = xSql & "SELECT M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.投稿番号 FROM M_ﾀﾞｳﾝﾛｰﾄﾞ LEFT JOIN M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先 ON M_ﾀﾞｳﾝﾛｰﾄﾞ.投稿番号= M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.投稿番号 "
		xSql = xSql & "WHERE M_ﾀﾞｳﾝﾛｰﾄﾞ.投稿対象区分=2 AND M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.利用区分 = " & Session("ComType") & " "
		xSql = xSql & "UNION "
		xSql = xSql & "SELECT M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.投稿番号 FROM M_ﾀﾞｳﾝﾛｰﾄﾞ LEFT JOIN M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先 ON M_ﾀﾞｳﾝﾛｰﾄﾞ.投稿番号= M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.投稿番号 "
		if CStr(Session("ComType")) = "4" then '店舗ログイン時は企業区分=3として検索
			xSql = xSql & "WHERE M_ﾀﾞｳﾝﾛｰﾄﾞ.投稿対象区分=3 AND M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.企業区分 = 3 "
		else
			xSql = xSql & "WHERE M_ﾀﾞｳﾝﾛｰﾄﾞ.投稿対象区分=3 AND M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.企業区分 = " & Session("ComType") & " "
		end if
		xSql = xSql & "AND M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.企業CD = " & Session("ComCD") & " "
		xSql = xSql & "UNION "
		xSql = xSql & "SELECT M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.投稿番号 FROM M_ﾀﾞｳﾝﾛｰﾄﾞ LEFT JOIN M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先 ON M_ﾀﾞｳﾝﾛｰﾄﾞ.投稿番号= M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.投稿番号 "
		xSql = xSql & "LEFT JOIN M_ﾒﾆｭｰ管理 ON M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.ﾒﾆｭｰ番号 = M_ﾒﾆｭｰ管理.ﾒﾆｭｰ番号 "
		xSql = xSql & "WHERE M_ﾀﾞｳﾝﾛｰﾄﾞ.投稿対象区分=4 AND M_ﾒﾆｭｰ管理.企業CD = " & Session("ComCD") & " "
		xSql = xSql & "AND M_ﾒﾆｭｰ管理.ﾕｰｻﾞID = '" & Session("LogonID") & "' "
		xSql = xSql & "UNION "
		xSql = xSql & "SELECT M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.投稿番号 FROM M_ﾀﾞｳﾝﾛｰﾄﾞ LEFT JOIN M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先 ON M_ﾀﾞｳﾝﾛｰﾄﾞ.投稿番号= M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.投稿番号 "
		xSql = xSql & "WHERE M_ﾀﾞｳﾝﾛｰﾄﾞ.投稿対象区分 = 5 AND M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.企業CD = " & Session("ComCD") & " "
		xSql = xSql & "AND M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.店舗CD = " & Session("BrcCD") & " "
		xSql = xSql & "AND M_ﾀﾞｳﾝﾛｰﾄﾞ投稿先.ﾕｰｻﾞID = '" & Session("LogonID") & "' "
		xSql = xSql & ") "
		
		'未来投稿データは対象外
		xSql = xSql & "AND 掲載開始日 <= convert(varchar(10),current_timestamp,111) "
	end if
	
	'ファイル区分
	if CStr(Request("selFileKbn")) <> "0" then
		agstrSqlWhere = agstrSqlWhere & " AND M_ﾀﾞｳﾝﾛｰﾄﾞ.ﾌｧｲﾙ区分 = " & Request("selFileKbn") & " "
	end if
	'キーワード
	if Ubound(apstrKeyword) >= 0 then
		if CStr(Request("rdoAndOr")) = "1" then
			xAndOr = "OR"
		else
			xAndOr = "AND"
		end if
		
		agstrSqlWhere = agstrSqlWhere & " AND ("
		
		'項目名・概要 両チェック-------------------------------------------------------
		if CStr(Request("hidKoumoku")) = "1" and CStr(Request("hidGaiyou")) = "1" then
			agstrSqlWhere = agstrSqlWhere & "("
			xShokiFlg = 0
			for xIdx=0 to Ubound(apstrKeyword) '項目名			
				if CStr(apstrKeyword(xIdx)) <> "" then
					if xShokiFlg = 0 then
						agstrSqlWhere = agstrSqlWhere & "(項目名 LIKE '%" & Replace(Replace(Replace(apstrKeyword(xIdx),"?","??"),"%","?%"),"_","?_") & "%'  ESCAPE '?') "
						xShokiFlg = 1
					else
						agstrSqlWhere = agstrSqlWhere & xAndOr & " (項目名 LIKE '%" & Replace(Replace(Replace(apstrKeyword(xIdx),"?","??"),"%","?%"),"_","?_") & "%'  ESCAPE '?') "
					end if
				end if
			next
			agstrSqlWhere = agstrSqlWhere & ") or ("
			xShokiFlg = 0
			for xIdx=0 to Ubound(apstrKeyword) '概要
				if CStr(apstrKeyword(xIdx)) <> "" then
					if xShokiFlg = 0 then
						agstrSqlWhere = agstrSqlWhere & "(概要 LIKE '%" & Replace(Replace(Replace(apstrKeyword(xIdx),"?","??"),"%","?%"),"_","?_") & "%'  ESCAPE '?') "
						xShokiFlg = 1
					else
						agstrSqlWhere = agstrSqlWhere & xAndOr & " (概要 LIKE '%" & Replace(Replace(Replace(apstrKeyword(xIdx),"?","??"),"%","?%"),"_","?_") & "%'  ESCAPE '?') "
					end if
				end if
			next		
			agstrSqlWhere = agstrSqlWhere & ")"
		end if
		'-------------------------------------------------------------------------------
		
		'項目名のみチェック------------------------------------------------------------
		if CStr(Request("hidKoumoku")) = "1" and CStr(Request("hidGaiyou")) <> "1" then
			xShokiFlg = 0
			for xIdx=0 to Ubound(apstrKeyword) '項目名
				if CStr(apstrKeyword(xIdx)) <> "" then
					if xShokiFlg = 0 then
						agstrSqlWhere = agstrSqlWhere & "(項目名 LIKE '%" & Replace(Replace(Replace(apstrKeyword(xIdx),"?","??"),"%","?%"),"_","?_") & "%'  ESCAPE '?') "
						xShokiFlg = 1
					else
						agstrSqlWhere = agstrSqlWhere & xAndOr & " (項目名 LIKE '%" & Replace(Replace(Replace(apstrKeyword(xIdx),"?","??"),"%","?%"),"_","?_") & "%'  ESCAPE '?') "
					end if
				end if
			next
		end if
		'--------------------------------------------------------------------------------

		'概要のみチェック----------------------------------------------------------------
		if CStr(Request("hidKoumoku")) <> "1" and CStr(Request("hidGaiyou")) = "1" then
			xShokiFlg = 0
			for xIdx=0 to Ubound(apstrKeyword) '概要
				if CStr(apstrKeyword(xIdx)) <> "" then
					if xShokiFlg = 0 then
						agstrSqlWhere = agstrSqlWhere & "(概要 LIKE '%" & Replace(Replace(Replace(apstrKeyword(xIdx),"?","??"),"%","?%"),"_","?_") & "%'  ESCAPE '?') "
						xShokiFlg = 1
					else
						agstrSqlWhere = agstrSqlWhere & xAndOr & " (概要 LIKE '%" & Replace(Replace(Replace(apstrKeyword(xIdx),"?","??"),"%","?%"),"_","?_") & "%'  ESCAPE '?') "
					end if
				end if
			next
		end if
		'--------------------------------------------------------------------------------
		
		agstrSqlWhere = agstrSqlWhere & ") "
	end if
	
	'[掲載開始日]変数セット
	if CStr(Request("selKeisaiYFrom")) = "" then
		xKeisaiFrom = "0000/00/00"
	else
		xKeisaiFrom = Request("selKeisaiYFrom") & "/" & right("00" & Request("selKeisaiMFrom"),2) & "/" & right("00" & Request("selKeisaiDFrom"),2)
	end if
	'[掲載終了日]変数セット
	if CStr(Request("selKeisaiYTo")) = "" then
		xKeisaiTo = "9999/99/99"
	else
		xKeisaiTo = Request("selKeisaiYTo") & "/" & right("00" & Request("selKeisaiMTo"),2) & "/" & right("00" & Request("selKeisaiDTo"),2)
	end if
	'掲載期間
	if CStr(Request("selKeisaiYFrom")) <> "" or CStr(Request("selKeisaiYTo")) <> "" then
		agstrSqlWhere = agstrSqlWhere & " AND((掲載開始日 BETWEEN '" & xKeisaiFrom & "' AND '" & xKeisaiTo & "')"
		agstrSqlWhere = agstrSqlWhere & "  or (掲載終了日 BETWEEN '" & xKeisaiFrom & "' AND '" & xKeisaiTo & "') "
		agstrSqlWhere = agstrSqlWhere & "  or (掲載開始日 <= '" & xKeisaiFrom & "' AND 掲載終了日 >= '" & xKeisaiTo & "')) "
	end if
	
	'新着
	if CStr(Request("rdoJouken")) = "1" then
		agstrSqlWhere = agstrSqlWhere & " AND (CASE WHEN 掲載開始日 >= convert(varchar(10),DATEADD(day,-7,current_timestamp),111)"
		agstrSqlWhere = agstrSqlWhere & "		AND 掲載開始日 <= convert(varchar(10),current_timestamp,111) THEN 1 ELSE 0 END) = 1 "
	end if
	'掲載対象
	if CStr(Request("selTaishou")) <> "0" then
		agstrSqlWhere = agstrSqlWhere & " AND 投稿対象区分 = " & Request("selTaishou") & " "
	end if	
	
	agstrSqlWhere = agstrSqlWhere & agstrHoziJouken
	
	xSql = xSql & " " & agstrSqlWhere
	xSql = xSql & " ORDER BY M_ﾀﾞｳﾝﾛｰﾄﾞ.ﾌｧｲﾙ区分,表示順,投稿番号 "
	
	'検索データの取得
	select case cfMkArraySearchData(xSql,agintRcdNum,agvalTblData,false)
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
		Call csOutputLogTxt(err.number, "afGetDownloadData(list.asp):" & err.Description & "【SQL】" & xSql, "Error","pdl")
		exit function
	end select

	afGetDownloadData = true

End Function
%>
<%
Sub asKekkaTbl()
'************************************************************************
'*  関数名      : Sub KekkaTbl() 
'*  機能概要    : 検索結果のテーブルHTML文作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2009/09/14 Rev 9.9.14 新規作成  by M.Iiduka
'*              : Rev 22.1.11  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
Const IchiranHeadColor = "#ffcc00"					'一覧見出し行の背景色
Const IchiranLineColor1 = "#fafad2"					'一覧行の背景色(偶数行)
Const IchiranLineColor2 = "#ffe4b5"					'一覧行の背景色(奇数行)

Dim xIdx
Dim xChecked
Dim xColor
Dim xFileKbn
%>
<body style="margin: 0">
<form action="meisai.asp" method="post" id="frmList" name="frmList" target="_parent">
<div id="divTop" style="position:absolute; width:100%; z-index:2; top: 0px;">
    <table cellspacing="0" cellpadding="0" border="0" align="left" width="780px">
    <tr>
        <td>
            <table border="0" align="left" width="750px">
            <tr bgcolor="<%=IchiranHeadColor%>" height="22px">
            	<th width="40px" bgcolor="#ffffec"></th>
            	<th width="210px">項目名</th> 
            	<th width="300px">概要</th>
            	<th width="100px">掲載開始日</th>
            	<th width="100px">掲載終了日</th>
            </tr>
            </table>
        </td>
    </tr>
    </table>
</div>
<tr><td>
<div id="divList" style="position:absolute; width:780px; height:85%; overflow: auto;z-index:1; top: 25px;">
<table border="0" align="left" width="750px">
<% 
xFileKbn = ""

for xIdx = 0 to ubound(agvalTblData,2) %>
<%
	'背景色の設定
	if Int((xIdx+1)/2+0.4) = Round((xIdx+1)/2+0.4) then
		xColor = IchiranLineColor1
	else
		xColor = IchiranLineColor2
	end if
	
	'[ﾌｧｲﾙ区分の見出し出力]
	if CStr(agvalTblData(5,xIdx)) <> CStr(xFileKbn) then
%>
	<tr bgcolor="<%=IchiranHeadColor%>" height="22px">
		<td width="40px" bgcolor="#ffffec"></td>	
		<td bgcolor="palegreen" colspan="4">&nbsp;■&nbsp;<%=agvalTblData(6,xIdx)%></td>			
	</tr>
<%
	end if
	xFileKbn = agvalTblData(5,xIdx)
%>
<tr bgcolor="<%=xColor%>" height="22px">
<% if CStr(agvalTblData(0,xIdx))="1" then %>
		<td width="40px" align="right" bgcolor="#ffffec"><img src="../image/mark/new.gif" WIDTH="26" HEIGHT="11">&nbsp;</td>
<% else %>
		<td width="40px" align="right" bgcolor="#ffffec">&nbsp;</td>
<% end if %>
		<td width="*" align="left" nowrap>
		<div style="width:205px; text-overflow:ellipsis; overflow:hidden; color:#0000CD;">
			<a href="javascript:frmList.hidToukouNo.value='<%=agvalTblData(7,xIdx)%>';frmList.submit();" style="color:#0000CD;"><%=agvalTblData(1,xIdx)%></a>
		</div></td>
		<td width="*" align="left" nowrap>
		<div style="width:290px; text-overflow:ellipsis; overflow:hidden;">
			<%=agvalTblData(2,xIdx)%>
		</div></td>
		<td width="100px" align="center"><%=left(agvalTblData(3,xIdx),4)%>年<%=mid(agvalTblData(3,xIdx),6,2)%>月<%=right(agvalTblData(3,xIdx),2)%>日</td>
		<% if CStr(agvalTblData(4,xIdx)) = "9999/99/99" then %>
			<td width="100px" align="center">&nbsp;</td>
		<% else %>
			<td width="100px" align="center"><%=left(agvalTblData(4,xIdx),4)%>年<%=mid(agvalTblData(4,xIdx),6,2)%>月<%=right(agvalTblData(4,xIdx),2)%>日</td>		
		<% end if %>
</tr>
<% next %>
</table>
</div>
</td></tr>
<input type="hidden" name="hidPhase" value="1">
<input type="hidden" name="hidToukouNo" value="0">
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
<input type="hidden" name="hidHoziFileKbn" value="<%=Request("hidHoziFileKbn")%>">
<input type="hidden" name="hidHoziKeyword" value="<%=Request("hidHoziKeyword")%>">
<input type="hidden" name="hidHoziKeywordKoumoku" value="<%=Request("hidHoziKeywordKoumoku")%>">
<input type="hidden" name="hidHoziKeywordGaiyou" value="<%=Request("hidHoziKeywordGaiyou")%>">
<input type="hidden" name="hidHoziAndOr" value="<%=Request("hidHoziAndOr")%>">
<input type="hidden" name="hidHoziDateFromY" value="<%=Request("hidHoziDateFromY")%>">
<input type="hidden" name="hidHoziDateFromM" value="<%=Request("hidHoziDateFromM")%>">
<input type="hidden" name="hidHoziDateFromD" value="<%=Request("hidHoziDateFromD")%>">
<input type="hidden" name="hidHoziDateToY" value="<%=Request("hidHoziDateToY")%>">
<input type="hidden" name="hidHoziDateToM" value="<%=Request("hidHoziDateToM")%>">
<input type="hidden" name="hidHoziDateToD" value="<%=Request("hidHoziDateToD")%>">
<input type="hidden" name="hidHoziNew" value="<%=Request("hidHoziNew")%>">
<input type="hidden" name="hidHoziTaishou" value="<%=Request("hidHoziTaishou")%>">
<input type="hidden" name="hidHoziSentaku" value="<%=Request("hidHoziSentaku")%>">
<!--遷移からの戻り時、検索条件項目にセットする値↑-->

</form>
</body>
<%
end sub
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
'*  更新履歴　: 2001/01/18 Ver 001 版数を001とする  by Yama。
'************************************************************************
	'HTML作成
%>
<body>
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
<input type="hidden" name="hidHoziFileKbn" value="<%=Request("hidHoziFileKbn")%>">
<input type="hidden" name="hidHoziKeyword" value="<%=Request("hidHoziKeyword")%>">
<input type="hidden" name="hidHoziKeywordKoumoku" value="<%=Request("hidHoziKeywordKoumoku")%>">
<input type="hidden" name="hidHoziKeywordGaiyou" value="<%=Request("hidHoziKeywordGaiyou")%>">
<input type="hidden" name="hidHoziAndOr" value="<%=Request("hidHoziAndOr")%>">
<input type="hidden" name="hidHoziDateFromY" value="<%=Request("hidHoziDateFromY")%>">
<input type="hidden" name="hidHoziDateFromM" value="<%=Request("hidHoziDateFromM")%>">
<input type="hidden" name="hidHoziDateFromD" value="<%=Request("hidHoziDateFromD")%>">
<input type="hidden" name="hidHoziDateToY" value="<%=Request("hidHoziDateToY")%>">
<input type="hidden" name="hidHoziDateToM" value="<%=Request("hidHoziDateToM")%>">
<input type="hidden" name="hidHoziDateToD" value="<%=Request("hidHoziDateToD")%>">
<input type="hidden" name="hidHoziNew" value="<%=Request("hidHoziNew")%>">
<input type="hidden" name="hidHoziTaishou" value="<%=Request("hidHoziTaishou")%>">
<input type="hidden" name="hidHoziSentaku" value="<%=Request("hidHoziSentaku")%>">
<!--遷移からの戻り時、検索条件項目にセットする値↑-->
</form>
</center>
</body>	
</html>
<%
End sub
%>