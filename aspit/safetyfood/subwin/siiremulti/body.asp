<%@ Language=VBScript %>
<% Option Explicit %>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title></title>
<link rel="StyleSheet" type="text/css" href="../ss_subwin.css">
</head>



<body>
<%
Dim apvalTblData()		'検索結果データ
Dim apintRcdNum			'レコードナンバー
Dim apintTotalData		'検索データ総数
Dim apintResultFlg      '検索結果フラグ

	Call asMain
%>
</body>
</html>

<%
Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/10/14 Ver 001 版数を001とする  by 神田
'************************************************************************

	If Request("hidKensakuHoukou") <> "" Then
		'検索ﾃﾞｰﾀ取得
		If afGetData() = False Then
			Exit Sub
		Else
			'HTML表示
			Call asEditHTML()	
		End If		
	End If

End Sub
%>

<%
Function afGetData()
'************************************************************************
'*  関数名　　: Function afGetData()
'*  版数　　　: 001
'*  機能概要　: 検索ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: True:取得成功 / False:取得失敗
'*  備考　　　:
'*  更新履歴　: 2010/10/14 Ver 001 版数を001とする  by 神田
'************************************************************************
Dim xFrom	'検索条件(仕入先ｺｰﾄﾞFROM)
Dim xTo		'検索条件(仕入先ｺｰﾄﾞTO)
Dim xNm		'検索条件(仕入先名称)
Dim xSql	'SQL文

	afGetData = False

	'*** 検索条件のｾｯﾄ ***
	If Request("txtFrom")="" Then
		xFrom = 0
	Else
		xFrom = Ccur(Request("txtFrom"))
	End If

	If Request("txtTo")="" Then
		xTo = 99999999
	Else
		xTo = Ccur(Request("txtTo"))
	End If
	
	If Request("txtKana")="" Then
		xNm = ""
	Else
		xNm = Request("txtKana")
	End If
	
		
	'*** SQL文 ***
	xSql = ""
	xSql = xSql & "SELECT M_企業仕入先.仕入先CD"
	xSql = xSql & "     , M_企業仕入先.仕入先略称"
	xSql = xSql & "  FROM M_企業仕入先"
	If Trim(CStr(Session("wk_ComType"))) = CON_TENPO Then
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       M_店舗仕入先選択"
		xSql = xSql & "    ON M_企業仕入先.企業CD   = M_店舗仕入先選択.企業CD"
		xSql = xSql & "   AND M_企業仕入先.仕入先CD = M_店舗仕入先選択.仕入先CD"
		xSql = xSql & "   AND M_店舗仕入先選択.店舗CD = " & Session("wk_BrcCD")
	End If
	xSql = xSql & " WHERE M_企業仕入先.企業CD = " & Session("wk_ComCD")
	xSql = xSql & "   AND M_企業仕入先.仕入先CD >= " & xFrom
	xSql = xSql & "   AND M_企業仕入先.仕入先CD <= " & xTo
	If xNm <> "" Then
		xSql = xSql & "  AND M_企業仕入先.仕入先略称 LIKE '%" & xNm & "%'"
	End If
	xSql = xSql & " ORDER BY M_企業仕入先.仕入先CD"
	
	'検索開始レコード位置設定
	apintRcdNum = Request("hidRcdNumber")

	'検索データの取得
	apintResultFlg = cfMkSearchTbl(xSql,Request("hidKensakuHoukou"),CInt(Request("selHyoujiKensuList")),apintRcdNum,apintTotalData,apvalTblData,true)
	
	Select Case apintResultFlg
	Case SQL_DATA_NONE
	'データ無し処理
		Call asErrorHTML("None")
		Exit Function
	Case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		Call asErrorHTML("Del")
		Exit Function
	Case SQL_NG
	'DBエラー時の処理
		Call asErrorHTML("Err")
		Exit Function
		
	End Select
	
	afGetData = True
	
End Function
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML表示
'*  引数　　　: 無し
'*  戻り値　　: True:取得成功 / False:取得失敗
'*  備考　　　:
'*  更新履歴　: 2010/10/14 Ver 001 版数を001とする  by 神田
'************************************************************************
Dim xButtonBack	'前へﾎﾞﾀﾝ
Dim xButtonNext	'次へﾎﾞﾀﾝ
Dim xIndex

'****** 改ﾍﾟｰｼﾞﾎﾞﾀﾝ表示判別 ******

	Select Case apintResultFlg
	Case BUTTON_NONE
	'ﾎﾞﾀﾝ無し
		xButtonBack="&nbsp;"
		xButtonNext="&nbsp;"

	Case BUTTON_BACK
	'前へﾎﾞﾀﾝ
		xButtonBack="<INPUT type='button' value='前のデータ' id=button1 name=button1 onclick=beforedata.submit();>"
		xButtonNext="<INPUT type='button' value='次のデータ' id=button1 name=button1 disabled>"

	Case BUTTON_BOTH
	'両ﾎﾞﾀﾝ
		xButtonBack="<INPUT type='button' value='前のデータ' id=button1 name=button1 onclick=beforedata.submit();>"
		xButtonNext="<INPUT type='button' value='次のデータ' id=button1 name=button1 onclick=nextdata.submit();>"

	Case BUTTON_NEXT
	'次へﾎﾞﾀﾝ
		xButtonBack="<INPUT type='button' value='前のデータ' id=button1 name=button1 disabled>"
		xButtonNext="<INPUT type='button' value='次のデータ' id=button1 name=button1 onclick=nextdata.submit();>"
		
	End Select


'****** HTML表示 ******
%>	<!-- ﾎﾞﾀﾝ表示 -->
	<table width="100%" class="tblCommand">
		<tr>
			<td nowrap align=center height=27px valign=top>
				<%=xButtonBack%>
			</td>
			<td nowrap align=center height=27px valign=top>
				<%=xButtonNext%>
			</td>
		</tr>
	</table>

	<!-- 明細表示 -->
	<table class="tblTitle" width="290px" align="center">
		<tr ALIGN="center">
			<td class="tdHead" nowrap height="15px">
				件数：<strong><% = apintTotalData %></strong>件（<% = apintRcdNum/CInt(Request("selHyoujiKensuList"))+1%> / <% = (apintTotalData + CInt(Request("selHyoujiKensuList"))-1)\CInt(Request("selHyoujiKensuList")) %>ページ）
			</td>
		</tr>
	</table>
	<table class="tblTitle" width="290px" align="center">
		<tr>
			<td class="tdHead" width="55px" height="15px" align="center">
				コード
			</td>
			<td class="tdHead" width="200px" height="15px" align="center">
				仕入先略称
			</td>
		</tr>
		<%For xIndex = 0 To UBound(apvalTblData,2)%>
		<tr>
			<!--仕入先CD-->
			<td class="tdData" width="55px" align="right">
				<a href="JavaScript:fncSetValue(<%= apvalTblData(0,xIndex) %>,'<%= apvalTblData(1,xIndex) %>')"><% = apvalTblData(0,xIndex) %></a>
			</td>
			<!--仕入先略称-->
			<td class="tdData" width="200px">
				<a href="JavaScript:fncSetValue(<%= apvalTblData(0,xIndex) %>,'<%= apvalTblData(1,xIndex) %>')"><% = cfSetSpace(apvalTblData(1,xIndex)) %></a>
			</td>
		</tr>
		<%Next%>
	</table>

	<%'ﾌｫｰﾑ処理%>
	<%If apintResultFlg = BUTTON_BACK Or apintResultFlg = BUTTON_BOTH Then%>
	<form action="body.asp?selSiire=<%=Request.QueryString("selSiire")%>&cgintTenpoCd=<%=Request.QueryString("cgintTenpoCd")%>" method="post" name="beforedata" target="fraBody">
		<input type="hidden" name="hidKensakuHoukou"	value=2>
		<input type="hidden" name="hidRcdNumber"		value=<%=apintRcdNum%>>
		<input type="hidden" name="selHyoujiKensuList"	value=<%=Request("selHyoujiKensuList")%>>
		<input type="hidden" name="txtFrom"				value=<%=Request("txtFrom")%>>
		<input type="hidden" name="txtTo"				value=<%=Request("txtTo")%>>
		<input type="hidden" name="txtKana"				value=<%=Request("txtKana")%>>
	</form>
	<%End If%>

	<%If apintResultFlg = BUTTON_NEXT Or apintResultFlg = BUTTON_BOTH Then%>
	<form action="body.asp?selSiire=<%=Request.QueryString("selSiire")%>&cgintTenpoCd=<%=Request.QueryString("cgintTenpoCd")%>" method="post" name="nextdata" target="fraBody">
		<input type="hidden" name="hidKensakuHoukou"	value=1>
		<input type="hidden" name="hidRcdNumber"		value=<%=apintRcdNum%>>
		<input type="hidden" name="selHyoujiKensuList"	value=<%=Request("selHyoujiKensuList")%>>
		<input type="hidden" name="txtFrom"				value=<%=Request("txtFrom")%>>
		<input type="hidden" name="txtTo"				value=<%=Request("txtTo")%>>
		<input type="hidden" name="txtKana"				value=<%=Request("txtKana")%>>
	</form>
	<%End If%>

<script language="JavaScript">
<!--
function fncSetValue(intSiireCd,strSiireNm)
{
	var blnMutchFlg		//マッチフラグ
	var intIdx			//繰り返し処理用添え字
		
	blnMutchFlg = false;
	
	//選択仕入先コードと等しい仕入先コードをリストボックスの範囲より検索し
	//一致した行を選択行とする		
	for (intIdx=0; intIdx<parent.opener.document.<%= Request.QueryString("selSiire") %>.length ;intIdx++){
		//選択CDが引数である場合その行を選択状態とする。
		if (intSiireCd == parent.opener.document.<%= Request.QueryString("selSiire") %>[intIdx].value) {
			parent.opener.document.<%= Request.QueryString("selSiire") %>[intIdx].selected = true
			parent.opener.document.<%= Request.QueryString("selSiire") %>[0].selected = false
			blnMutchFlg = true
			break
		} 	
	}
}
//-->
</script>

<%
End Sub
%>

<%
Sub asErrorHTML(xMode)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰ時のHTML文作成
'*  引数　　　: xMode:ｴﾗｰﾓｰﾄﾞ
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/10/14 Ver 001 版数を001とする  by 神田
'************************************************************************
Dim xMsg

	Select Case xMode
	
	Case "None"
	'検索ﾃﾞｰﾀ無し
		xMsg = "検索データはありませんでした"
	Case "Del"
	'ﾕｰｻﾞからのﾃﾞｰﾀ削除
		xMsg = "ユーザによりデータが削除されています。<BR>検索をやり直してください。"
	Case "Err"
	'DBｴﾗｰ
		xMsg = "データベースエラー(管理者に問い合わせてください)"
	End Select
%>
	<center>
		<strong><font color="red"><%=xMsg%></font></strong>
	</center>
<%
End Sub
%>