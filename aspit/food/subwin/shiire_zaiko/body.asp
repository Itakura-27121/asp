<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　　: body.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索結果を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2011/06/15 Ver 001 版数を001とする by 神田
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%= SUBWIN_STYLESHEET %>">
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function fncSetValue(vShiireCd,vShiireNm){

	var jMutchFlg = false;	//マッチフラグ
	var jIdx				//繰り返し処理用添え字

	//選択仕入先コードと等しい仕入先コードをリストボックスの範囲より検索し
	//一致した行を選択行とする
	for (jIdx=0; jIdx<parent.opener.document.<%= Request.QueryString("selShiire") %>.length ;jIdx++){
		//選択CDが引数である場合その行を選択状態とする。
		if (vShiireCd == parent.opener.document.<%= Request.QueryString("selShiire") %>[jIdx].value) {
			parent.opener.document.<%= Request.QueryString("selShiire") %>[jIdx].selected = true;
			jMutchFlg = true;
			break;
		} 	
	}

	//もしリストボックスに無いときは最終行に追加し、
	//一致した行を選択行とする
	if (jMutchFlg == false){
		parent.opener.document.<%= Request.QueryString("selShiire") %>.length = jIdx + 1;
	    parent.opener.document.<%= Request.QueryString("selShiire") %>[jIdx].value = vShiireCd;
	    parent.opener.document.<%= Request.QueryString("selShiire") %>[jIdx].text = vShiireNm;
		parent.opener.document.<%= Request.QueryString("selShiire") %>[jIdx].selected = true;
	}

	parent.opener.document.<%= Request.QueryString("selShiire") %>.focus();

<%if Request.QueryString("apstrFunc") <> "undefined" and Request.QueryString("apstrFunc") <> "" then%>
	parent.opener.<%= Request.QueryString("apstrFunc") %>;
<%end if%>

	parent.close();
}

//-->
</script>
</head>
<%
Dim apstrDataArray()	'検索結果データ
Dim apintRcdNum			'レコードナンバー
Dim aplngDataCnt		'検索データ総数
Dim apintResultFlg      '検索結果フラグ


	If Request("hidKensakuHoukou") = "" Then
		'ﾃﾞﾌｫﾙﾄ(何も無い)画面を表示
		Call asEditDefault()
	Else
		'検索開始
		Call asEditTable()
	End If
%>


<%
Sub asEditDefault()
'************************************************************************
'*  関数名　　　: Sub asEditDefault() 
'*  版数　　　　: 001
'*  機能概要　　: ﾃﾞﾌｫﾙﾄ画面の表示
'*  引数　　　　: 無し
'*  戻り値　　　: 無し
'*  備考　　　　:
'*  更新履歴　　: 2011/06/15 Ver 001 版数を001とする by 神田
'************************************************************************
%>
<body>
</body>
</html>
<%
End Sub
%>

<%
Sub asEditTable()
'************************************************************************
'*  関数名　　　: Sub asEditTable() 
'*  版数　　　　: 001
'*  機能概要　　: 検索開始
'*  引数　　　　: 無し
'*  戻り値　　　: 無し
'*  備考　　　　:
'*  更新履歴　　: 2011/06/15 Ver 001 版数を001とする by 神田
'************************************************************************
Dim xCdFrom		'検索条件(仕入先CD FROM)
Dim xCdTo		'検索条件(仕入先CD TO)
Dim xName		'検索条件(仕入先名称)
Dim xSql		'SQL文

	'値の設定
	If Request("txtFrom") = "" Then
		xCdFrom = 0
	Else
		xCdFrom = Clng(Request("txtFrom"))
	End If

	If Request("txtTo") = "" Then
		xCdTo = 99999999
	Else
		xCdTo = Clng(Request("txtTo"))
	End If
	
	If Request("txtKana") = "" Then
		xName = ""
	Else
		xName = Request("txtKana")
	End If
	'検索開始レコード位置設定
	apintRcdNum = Request("hidRcdNumber")

	If Trim(Request.QueryString("apstrKigyo")) <> "" And Trim(Request.QueryString("apstrKigyo")) <> "null" And Trim(Request.QueryString("apstrKigyo")) <> "NOSELECT" Then
	'企業CDが存在する場合
		If Trim(Request.QueryString("apstrTenpo")) = "" Or Trim(Request.QueryString("apstrTenpo")) = "null" Or Trim(Request.QueryString("apstrTenpo")) = "NOSELECT" Then
		'店舗CDが設定無し(本部)の場合
			'SQL文
			xSql = ""
			xSql = xSql & " SELECT M_取引設定.仕入先CD,M_仕入先.仕入先略称"
			xSql = xSql & "   FROM M_取引設定"
			xSql = xSql & "  INNER JOIN M_食材在庫情報_卸"
			xSql = xSql & "     ON M_取引設定.企業CD = M_食材在庫情報_卸.企業CD"
			xSql = xSql & "    AND M_取引設定.仕入先CD = M_食材在庫情報_卸.業者CD"
			xSql = xSql & "  INNER JOIN M_仕入先"
			xSql = xSql & "     ON M_取引設定.仕入先CD = M_仕入先.仕入先CD"
			xSql = xSql & "  WHERE M_取引設定.企業CD = " & Request.QueryString("apstrKigyo")
			xSql = xSql & "    AND M_取引設定.卸在庫管理使用区分 = 1"
			xSql = xSql & "    AND M_食材在庫情報_卸.在庫管理区分1 <> 0"
			xSql = xSql & "    AND M_仕入先.仕入先CD >= " & xCdFrom
			xSql = xSql & "    AND M_仕入先.仕入先CD <= " & xCdTo
			If xName <> "" Then
				xSql = xSql & "   AND M_仕入先.仕入先略称 LIKE '%" & xName & "%'"
			End If
			xSql = xSql & "  GROUP BY M_取引設定.仕入先CD,M_仕入先.仕入先略称"
			xSql = xSql & "  ORDER BY M_取引設定.仕入先CD"
		Else
		'店舗CDが選択された(店舗)の場合
			xSql = ""
			xSql = xSql & " SELECT M_取引設定.仕入先CD,M_仕入先.仕入先略称"
			xSql = xSql & "   FROM M_取引設定"
			xSql = xSql & "  INNER JOIN M_食材在庫情報_卸"
			xSql = xSql & "     ON M_取引設定.企業CD = M_食材在庫情報_卸.企業CD"
			xSql = xSql & "    AND M_取引設定.仕入先CD = M_食材在庫情報_卸.業者CD"
			xSql = xSql & "  INNER JOIN M_仕入先"
			xSql = xSql & "     ON M_取引設定.仕入先CD = M_仕入先.仕入先CD"
			xSql = xSql & "  INNER JOIN M_店舗仕入先選択"
			xSql = xSql & "     ON M_取引設定.企業CD = M_店舗仕入先選択.企業CD"
			xSql = xSql & "    AND M_取引設定.仕入先CD = M_店舗仕入先選択.仕入先CD"
			xSql = xSql & "  WHERE M_取引設定.企業CD = " & Request.QueryString("apstrKigyo")
			xSql = xSql & "    AND M_店舗仕入先選択.店舗CD = " & Request.QueryString("apstrTenpo")
			xSql = xSql & "    AND M_取引設定.卸在庫管理使用区分 = 1"
			xSql = xSql & "    AND M_食材在庫情報_卸.在庫管理区分1 <> 0"
			xSql = xSql & "    AND M_仕入先.仕入先CD >= " & xCdFrom
			xSql = xSql & "    AND M_仕入先.仕入先CD <= " & xCdTo
			If xName <> "" Then
				xSql = xSql & "   AND M_仕入先.仕入先略称 LIKE '%" & xName & "%'"
			End If
			xSql = xSql & "  GROUP BY M_取引設定.仕入先CD,M_仕入先.仕入先略称"
			xSql = xSql & "  ORDER BY M_取引設定.仕入先CD"

		End If
		'検索データの取得
		apintResultFlg = cfMkSearchTbl(xSql,Request("hidKensakuHoukou"),CInt(Request("selHyoujiKensuList")),apintRcdNum,aplngDataCnt,apstrDataArray,true)
	Else
		apintResultFlg = SQL_DATA_NONE
	End If
	
	Select Case apintResultFlg
		Case SQL_DATA_NONE
		'データ無し処理
			Call asMessageHtml(SQL_DATA_NONE)

		Case SQL_DATA_DEL
		'他ユーザからのデータ削除時の処理
			Call asMessageHtml(SQL_DATA_DEL)

		Case SQL_NG
		'DBエラー時の処理
		'ｴﾗｰﾛｸﾞ出力
			Call csOutputLogTxt(err.number, "asEditTable(body.asp):" & err.Description & "【SQL】" & xSql, "Error","shiire_zaiko")
			Call asMessageHtml(SQL_NG)

		Case Else
		'HTML文作成
			Call asEditHTML()
	End Select

End Sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　　: Sub asEditHTML() 
'*  版数　　　　: 001
'*  機能概要　　: 検索データ表示HTML文作成
'*  引数　　　　: 無し
'*  戻り値　　　: 無し
'*  備考　　　　:
'*  更新履歴　　: 2011/06/15 Ver 001 版数を001とする by 神田
'************************************************************************
'HTML作成
%>
<body>
	
<% 
'ページ判定処理
Select Case apintResultFlg
	Case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
		'検索結果データ表示
		Call asKekkaTbl

	Case BUTTON_BACK
	'最後のページのときの処理
%>
		<table width="100%" align="center" border="0" cellspacing="0" cellpadding="0">
			<tr>
				<td nowrap align=center height=27px valign=top>
					<input type="button" value="前のデータ" id=button1 name=button1 
					 onclick=beforedata.submit();>
				</td>
				<td nowrap align=center height=27px valign=top>
					<input type="button" value="次のデータ" id=button1 name=button1 disabled>
				</td>
			</tr>
		</table>
<%
		'検索結果データ表示
		Call asKekkaTbl
		Call asEditBack

	Case BUTTON_BOTH
	'途中のページのときの処理
%>
		<table width="100%" align="center" border="0" cellspacing="0" cellpadding="0">
			<tr>
				<td nowrap align=center height=27px valign=top>
					<input type="button" value="前のデータ" id=button1 name=button1 
					 onclick=beforedata.submit();>
				</td>
				<td nowrap align=center height=27px valign=top>
					<input type="button" value="次のデータ" id=button1 name=button1
					 onclick=nextdata.submit();>
				</td>
			</tr>
		</table>
		<%
		'検索結果データ表示
		Call asKekkaTbl
		Call asEditBack
		Call asEditNext

	Case BUTTON_NEXT
%>
		<table width="100%" align="center" border="0" cellspacing="0" cellpadding="0">
			<tr>
				<td nowrap align=center height=27px valign=top>
					<INPUT type="button" value="前のデータ" id=button1 name=button1 disabled>
				</td>
				<td nowrap align=center height=27px valign=top>
					<INPUT type="button" value="次のデータ" id=button1 name=button1
					 onclick=nextdata.submit();>
				</td>
			</tr>
		</table>
<%
		'検索結果データ表示
		Call asKekkaTbl
		Call asEditNext

End Select
%>
</body>
</html>
<%
End Sub
%>

<%
Sub asKekkaTbl()
'************************************************************************
'*  関数名　　　: Sub asKekkaTbl() 
'*  版数　　　　: 001
'*  機能概要　　: 検索結果のテーブルHTML文作成
'*  引数　　　　: 無し
'*  戻り値　　　: 無し
'*  備考　　　　:
'*  更新履歴　　: 2011/06/15 Ver 001 版数を001とする by 神田
'************************************************************************
Dim xIdx
%>
<table width="240px" align="center" border="1" cellspacing="1" cellpadding="2" bordercolor="<% = SUBWIN_TABLE_BORDERCOLOR %>" 
 bordercolordark="<% = SUBWIN_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td nowrap align="center" height="15px" bgcolor="<% = SUBWIN_TABLE_TITLE %>">
			<font color=white>件数：</font>
			<font color=white><strong><% = aplngDataCnt %></strong></font>
			<font color=white>
				件（<% = apintRcdNum/CInt(Request("selHyoujiKensuList"))+1%> / <% = (aplngDataCnt + CInt(Request("selHyoujiKensuList"))-1)\CInt(Request("selHyoujiKensuList")) %>ページ）
			</font>
		</td>
	</tr>
</table>

<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
<table width="240px" height="20px" align="center" border="1" cellspacing="1" cellpadding="2" bordercolor="<% = SUBWIN_TABLE_BORDERCOLOR %>" 
 bordercolordark="<% = SUBWIN_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td width="55px" height="15px" align="center" bgcolor="<% = SUBWIN_TABLE_TITLE %>">
			<font color=white>コード</font>
		</td>
		<td width="200px" height="15px" align="center" bgcolor="<% = SUBWIN_TABLE_TITLE %>">
			<font color=white>仕入先名称</font>
		</td>
	</tr>
<%
xIdx = 0
Do until xIdx > Ubound(apstrDataArray,2) 
%>
	<tr bgcolor=<% = SUBWIN_TABLE_FIELD %>>
		<!--仕入先CD-->
		<td width="55px" align="right">
			<a href="JavaScript:fncSetValue(<%= apstrDataArray(0,xIdx) %>,'<%= apstrDataArray(1,xIdx) %>')"><% = apstrDataArray(0,xIdx) %></a>
		</td>
		<!--仕入先名称-->
		<td width=200px>
			<a href="JavaScript:fncSetValue(<%= apstrDataArray(0,xIdx) %>,'<%= apstrDataArray(1,xIdx) %>')"><% = cfSetSpace(apstrDataArray(1,xIdx)) %></a>
		</td>
	</tr>
<%
	xIdx = xIdx + 1
Loop
%>
</table>
<%
End Sub
%>

<%
Sub asEditBack()
'************************************************************************
'*  関数名　　　: Sub asEditBack() 
'*  版数　　　　: 001
'*  機能概要　　: 前へ戻るﾎﾞﾀﾝ用ﾌｫｰﾑ作成
'*  引数　　　　: 無し
'*  戻り値　　　: 無し
'*  備考　　　　:
'*  更新履歴　　: 2011/06/15 Ver 001 版数を001とする by 神田
'************************************************************************
%>
<form action="body.asp?selShiire=<%=Request.QueryString("selShiire")%>&apstrKigyo=<%=Request.QueryString("apstrKigyo")%>&apstrTenpo=<%=Request.QueryString("apstrTenpo")%>&apstrFunc=<%=Request.QueryString("apstrFunc")%>" method="post" name="beforedata" target="fraBody">
	<input type="hidden" name="hidKensakuHoukou"	value=2>
	<input type="hidden" name="hidRcdNumber"		value=<% = apintRcdNum %>>
	<input type="hidden" name="selHyoujiKensuList"	value=<% = Request("selHyoujiKensuList") %>>
	<input type="hidden" name="txtFrom"				value=<% = Request("txtFrom") %>>
	<input type="hidden" name="txtTo"				value=<% = Request("txtTo") %>>
	<input type="hidden" name="txtKana"				value=<% = Request("txtKana") %>>
</form>
<%
End Sub
%>

<%
Sub asEditNext()
'************************************************************************
'*  関数名　　　: Sub asEditNext() 
'*  版数　　　　: 001
'*  機能概要　　: 次へ進むﾎﾞﾀﾝ用ﾌｫｰﾑ作成
'*  引数　　　　: 無し
'*  戻り値　　　: 無し
'*  備考　　　　:
'*  更新履歴　　: 2011/06/15 Ver 001 版数を001とする by 神田
'************************************************************************
%>
<form action="body.asp?selShiire=<%=Request.QueryString("selShiire")%>&apstrKigyo=<%=Request.QueryString("apstrKigyo")%>&apstrTenpo=<%=Request.QueryString("apstrTenpo")%>&apstrFunc=<%=Request.QueryString("apstrFunc")%>" method="post" name="nextdata" target="fraBody">
	<input type="hidden" name="hidKensakuHoukou"	value=1>
	<input type="hidden" name="hidRcdNumber"		value=<% = apintRcdNum %>>
	<input type="hidden" name="selHyoujiKensuList"	value=<% = Request("selHyoujiKensuList") %>>
	<input type="hidden" name="txtFrom"				value=<% = Request("txtFrom") %>>
	<input type="hidden" name="txtTo"				value=<% = Request("txtTo") %>>
	<input type="hidden" name="txtKana"				value=<% = Request("txtKana") %>>
</form>
<%
End Sub
%>

<%
Sub asMessageHtml(vMsgCd)
'************************************************************************
'*  関数名　　　: Sub asMessageHtml() 
'*  版数　　　　: 001
'*  機能概要　　: ﾒｯｾｰｼﾞ表示HTML
'*  引数　　　　: vMsgCd : ﾒｯｾｰｼﾞCD
'*  戻り値　　　: 無し
'*  備考　　　　:
'*  更新履歴　　: 2011/06/15 Ver 001 版数を001とする by 神田
'************************************************************************
Dim xMsg

	Select Case vMsgCd
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			xMsg = "検索データはありませんでした"

		Case SQL_DATA_DEL
		'ﾃﾞｰﾀ削除
			xMsg = "ユーザによりデータが削除されています。<br>検索をやり直してください。"

		Case SQL_NG
		'ｴﾗｰ
			xMsg = "処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
	End Select
%>
<body>
	<center>
		<strong><font color="red"><%=xMsg%></font></strong>
	</center>
</body>
</html>
<%
End Sub
%>
