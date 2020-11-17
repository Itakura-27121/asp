<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : body.asp
'*  機能概要    : 業態検索ウィンドウ（body部）
'*  備考        : 
'*  更新履歴    : Rev 20.11.16 No.165 食の安心情報サービスへのアレルゲン一覧表の機能追加（s-1037） by 鈴木
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title></title>
<link rel="StyleSheet" type="text/css" href="../ss_subwin.css">
<script src="../../../food/common/javascript/jquery.js"></script>
</head>
<body>

<%
Dim apvalTblData()		'検索結果データ
Dim apintRcdNum			'レコードナンバー
Dim apintTotalData		'検索データ総数
Dim apintResultFlg      '検索結果フラグ

If Request("hidKensakuHoukou") <> "" Then
	'検索ﾃﾞｰﾀ取得
	If afGetData() = True Then
		'HTML表示
		Call asEditHTML()
	End If
End If

%>

</body>
</html>

<%
Function afGetData()
'************************************************************************
'*  関数名    : Function afGetData()
'*  機能概要  : 検索ﾃﾞｰﾀ取得
'*  引数      : 無し
'*  戻り値    : True:取得成功 / False:取得失敗
'*  備考      : 
'*  更新履歴  : Rev 20.11.16 新規作成 by 鈴木
'************************************************************************
Dim xFrom	'検索条件(コードFROM)
Dim xTo		'検索条件(コードTO)
Dim xNm		'検索条件(名称)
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
	xSql = xSql & "SELECT 業態CD"
	xSql = xSql & "     , 業態名称"
	xSql = xSql & "  FROM M_業態"
	xSql = xSql & " WHERE EXISTS"
	xSql = xSql & "       (SELECT *"
	xSql = xSql & "          FROM MT_店舗選択表示"
	xSql = xSql & "          LEFT JOIN"
	xSql = xSql & "               M_店舗"
	xSql = xSql & "            ON M_店舗.企業CD = MT_店舗選択表示.表示企業CD"
	xSql = xSql & "           AND M_店舗.店舗CD = MT_店舗選択表示.表示店舗CD"
	xSql = xSql & "         WHERE MT_店舗選択表示.ﾛｸﾞｵﾝ企業CD = " & Session("wk_ComCD")
	xSql = xSql & "           AND M_店舗.企業CD = M_業態.企業CD"
	xSql = xSql & "           AND M_店舗.業態CD = M_業態.業態CD"
	xSql = xSql & "       )"
	xSql = xSql & "   AND M_業態.業態CD >= " & xFrom
	xSql = xSql & "   AND M_業態.業態CD <= " & xTo
	If xNm <> "" Then
		xSql = xSql & "   AND M_業態.業態名称 LIKE '%" & xNm & "%'"
	End If
	xSql = xSql & " ORDER BY 1"
	
	'検索開始レコード位置設定
	apintRcdNum = Request("hidRcdNumber")

	'検索データの取得
	apintResultFlg = cfMkSearchTbl(xSql, Request("hidKensakuHoukou"), CInt(Request("selHyoujiKensuList")), apintRcdNum, apintTotalData, apvalTblData, true)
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
'*  関数名    : Sub asEditHTML() 
'*  機能概要  : HTML表示
'*  引数      : 無し
'*  戻り値    : True:取得成功 / False:取得失敗
'*  備考      : 
'*  更新履歴  : Rev 20.11.16 新規作成 by 鈴木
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

%>
<!-- ﾎﾞﾀﾝ表示 -->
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
		<td class="tdHead" width="30px" height="15px" align="center">
			 &nbsp;
		</td>
		<td class="tdHead" width="45px" height="15px" align="center">
			コード
		</td>
		<td class="tdHead" width="180px" height="15px" align="center">
			名称
		</td>
	</tr>
	<%For xIndex = 0 To UBound(apvalTblData,2)%>
	<tr>
		<td class="tdData" width="30px" height="15px" align="center">
			 <input type="checkbox" id="chkGyotai_<%= apvalTblData(0,xIndex) %>" onclick="fncSetValue(<%= apvalTblData(0,xIndex) %>, this)">
		</td>
		<td class="tdData" width="45px" align="right">
			<% = apvalTblData(0, xIndex) %>&nbsp;
		</td>
		<td class="tdData" width="180px">
			<% = apvalTblData(1, xIndex) %>&nbsp;
		</td>
	</tr>
	<%Next%>
</table>

<%'ﾌｫｰﾑ処理%>
<%If apintResultFlg = BUTTON_BACK Or apintResultFlg = BUTTON_BOTH Then%>
<form action="body.asp" method="post" name="beforedata" target="fraBody">
	<input type="hidden" name="hidKensakuHoukou"	value=2>
	<input type="hidden" name="hidRcdNumber"		value=<%=apintRcdNum%>>
	<input type="hidden" name="selHyoujiKensuList"	value=<%=Request("selHyoujiKensuList")%>>
	<input type="hidden" name="txtFrom"				value=<%=Request("txtFrom")%>>
	<input type="hidden" name="txtTo"				value=<%=Request("txtTo")%>>
	<input type="hidden" name="txtKana"				value=<%=Request("txtKana")%>>
</form>
<%End If%>

<%If apintResultFlg = BUTTON_NEXT Or apintResultFlg = BUTTON_BOTH Then%>
<form action="body.asp" method="post" name="nextdata" target="fraBody">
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
$(function(){
	//チェックボックスの初期状態取得
	<%For xIndex = 0 To UBound(apvalTblData,2)%>
	$("#chkGyotai_<%= apvalTblData(0,xIndex) %>")[0].checked = parent.opener.$("#selGyotai_<%= apvalTblData(0,xIndex) %>")[0].selected;
	<%Next%>
});

function fncSetValue(intCd, objChkBox)
{
	//チェックボックス変更を親画面のセレクトに連動
	parent.opener.$("#selGyotai_" + intCd)[0].selected = objChkBox.checked;
	//ONにした場合、"全ての、、"要素の選択はキャンセル
	if (objChkBox.checked) {
		parent.opener.$("#selGyotai_noselect")[0].selected = false;
	}
	//selectedの要素がなくなった場合、"全ての、、"を選択
	if (parent.opener.$("#selGyotai :selected").length == 0) {
		parent.opener.$("#selGyotai_noselect")[0].selected = true;
	}
	//cheangeトリガ発火
	parent.opener.$("#selGyotai").trigger('change');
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