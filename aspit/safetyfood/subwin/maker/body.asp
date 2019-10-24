<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../ss_subwin.css">
</head>
<%
	Dim agvalTblData()		'検索結果データ
	Dim agintRcdNum			'レコードナンバー
	Dim agintTotalData		'検索データ総数
	Dim agintResultFlg      '検索結果フラグ
	Dim agintIndex			'カウンタ
	Dim aglngGyosyaCd       '引継業者ｺｰド
	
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
	Dim apstrMaker_Nm		'検索条件(メーカー名)
	Dim apstrSQL			'SQL文格納変数
	
	If Request("txtKana")="" Then
		apstrMaker_Nm = ""
	Else
		apstrMaker_Nm = Request("txtKana")
	End If
	
	'引継業者CD
	aglngGyosyaCd = Trim(Request("hidGyosyaCd"))

	apstrSQL = "SELECT DISTINCT[メーカー名（正式メーカー名)] "
	apstrSQL = apstrSQL & "FROM ( "
	'ASPIT側登録情報
	apstrSQL = apstrSQL & "SELECT M_FDB商品情報_商品基本他.* "
	apstrSQL = apstrSQL & "FROM M_FDB商品情報_商品基本他 "
	apstrSQL = apstrSQL & "INNER JOIN M_FDBﾒｰｶｰ登録商品 "
	apstrSQL = apstrSQL & "ON M_FDB商品情報_商品基本他.ﾒｰｶｰｺｰﾄﾞ = M_FDBﾒｰｶｰ登録商品.ﾒｰｶｰｺｰﾄﾞ "
	apstrSQL = apstrSQL & "AND M_FDB商品情報_商品基本他.ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ = M_FDBﾒｰｶｰ登録商品.ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ "
	apstrSQL = apstrSQL & "AND M_FDB商品情報_商品基本他.共通商品ｺｰﾄﾞ = M_FDBﾒｰｶｰ登録商品.共通商品ｺｰﾄﾞ "
	apstrSQL = apstrSQL & "AND M_FDBﾒｰｶｰ登録商品.非公開ﾌﾗｸﾞ = 0 "
	apstrSQL = apstrSQL & "AND ((M_FDBﾒｰｶｰ登録商品.指定業者CD = 0) OR (M_FDBﾒｰｶｰ登録商品.指定業者CD = " & aglngGyosyaCd & ")) "
	apstrSQL = apstrSQL & "INNER JOIN (SELECT M_ﾒｰｶｰ.ﾒｰｶｰCD "
	apstrSQL = apstrSQL & "FROM M_ﾒｰｶｰ "
	apstrSQL = apstrSQL & "INNER JOIN M_ﾒｰｶｰ仕入先 "
	apstrSQL = apstrSQL & "ON M_ﾒｰｶｰ.ASPITﾒｰｶｰCD = M_ﾒｰｶｰ仕入先.ASPITﾒｰｶｰCD "
	apstrSQL = apstrSQL & "WHERE M_ﾒｰｶｰ仕入先.関連仕入先CD = " & aglngGyosyaCd
	apstrSQL = apstrSQL & ") AS AAA "
	apstrSQL = apstrSQL & "ON M_FDB商品情報_商品基本他.ﾒｰｶｰｺｰﾄﾞ = AAA.ﾒｰｶｰCD "
	apstrSQL = apstrSQL & "WHERE M_FDB商品情報_商品基本他.業者CD = 0 "
	apstrSQL = apstrSQL & "	OR M_FDB商品情報_商品基本他.業者CD = " & aglngGyosyaCd & " "
	
	'ファイネット情報
	apstrSQL = apstrSQL & "UNION "
	apstrSQL = apstrSQL & "SELECT M_FDB商品情報_商品基本他.* "
	apstrSQL = apstrSQL & "FROM M_FDB商品情報_商品基本他 "
	apstrSQL = apstrSQL & "LEFT JOIN (SELECT M_ﾒｰｶｰ.ﾒｰｶｰCD "
	apstrSQL = apstrSQL & "FROM M_ﾒｰｶｰ "
	apstrSQL = apstrSQL & "INNER JOIN M_ﾒｰｶｰ仕入先 "
	apstrSQL = apstrSQL & "ON M_ﾒｰｶｰ.ASPITﾒｰｶｰCD = M_ﾒｰｶｰ仕入先.ASPITﾒｰｶｰCD "
	apstrSQL = apstrSQL & "WHERE M_ﾒｰｶｰ仕入先.関連仕入先CD = " & aglngGyosyaCd
	apstrSQL = apstrSQL & ") AS AAA "
	apstrSQL = apstrSQL & "ON M_FDB商品情報_商品基本他.ﾒｰｶｰｺｰﾄﾞ = AAA.ﾒｰｶｰCD "
	apstrSQL = apstrSQL & "INNER JOIN M_FDBﾒｰｶｰ登録商品 "
	apstrSQL = apstrSQL & "ON M_FDB商品情報_商品基本他.ﾒｰｶｰｺｰﾄﾞ = M_FDBﾒｰｶｰ登録商品.ﾒｰｶｰｺｰﾄﾞ "
	apstrSQL = apstrSQL & "AND M_FDB商品情報_商品基本他.ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ = M_FDBﾒｰｶｰ登録商品.ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ "
	apstrSQL = apstrSQL & "AND M_FDB商品情報_商品基本他.共通商品ｺｰﾄﾞ = M_FDBﾒｰｶｰ登録商品.共通商品ｺｰﾄﾞ "
	apstrSQL = apstrSQL & "AND M_FDBﾒｰｶｰ登録商品.非公開ﾌﾗｸﾞ = 0 "
	apstrSQL = apstrSQL & "WHERE AAA.ﾒｰｶｰCD IS NULL "
	apstrSQL = apstrSQL & "AND EXISTS (SELECT * FROM M_仕入先 WHERE 仕入先CD = 3 AND FINET使用区分 = 1) "
	apstrSQL = apstrSQL & "AND M_FDB商品情報_商品基本他.業者CD = 0 "
	
	'自社の登録情報
	apstrSQL = apstrSQL & "UNION "
	apstrSQL = apstrSQL & "SELECT M_FDB商品情報_商品基本他.* "
	apstrSQL = apstrSQL & "FROM M_FDB商品情報_商品基本他 "
	apstrSQL = apstrSQL & "WHERE M_FDB商品情報_商品基本他.業者CD = " & aglngGyosyaCd
	
	apstrSQL = apstrSQL & ") WWW "	
	apstrSQL = apstrSQL & "LEFT JOIN M_FDBASPIT使用期間 "
	apstrSQL = apstrSQL & "ON WWW.業者CD = M_FDBASPIT使用期間.業者CD "
	apstrSQL = apstrSQL & "AND WWW.ﾒｰｶｰｺｰﾄﾞ = M_FDBASPIT使用期間.ﾒｰｶｰｺｰﾄﾞ "
	apstrSQL = apstrSQL & "AND WWW.ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ = M_FDBASPIT使用期間.ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ "
	apstrSQL = apstrSQL & "AND WWW.共通商品ｺｰﾄﾞ = M_FDBASPIT使用期間.共通商品ｺｰﾄﾞ "
		
	apstrSQL = apstrSQL & "WHERE [メーカー名（正式メーカー名）] IS NOT NULL "
	apstrSQL = apstrSQL & "AND [メーカー名（正式メーカー名）] <> '' "
	apstrSQL = apstrSQL & "AND ISNULL(M_FDBASPIT使用期間.ASPIT使用開始日,'0000/00/00') <= '" & Format(now(),"yyyy/mm/dd") & "' "
	apstrSQL = apstrSQL & "AND ISNULL(M_FDBASPIT使用期間.ASPIT使用終了日,'9999/99/99') >= '" & Format(now(),"yyyy/mm/dd") & "' "

	If apstrMaker_Nm <> "" Then
		apstrSQL = apstrSQL & "AND( [メーカー名（正式メーカー名）]  LIKE '%" & apstrMaker_Nm & "%'"
		apstrSQL = apstrSQL & " OR [メーカー名（正式メーカーカナ名）]  LIKE '%" & apstrMaker_Nm & "%' )"
	End If
	apstrSQL = apstrSQL & " ORDER BY [メーカー名（正式メーカー名）]"
	
	'検索開始レコード位置設定
	agintRcdNum = Request("hidRcdNumber")

	'検索データの取得
	agintResultFlg = cfMkSearchTbl(apstrSQL,Request("hidKensakuHoukou"),CInt(Request("selHyoujiKensuList")),agintRcdNum,agintTotalData,agvalTblData,true)
	
	Select Case agintResultFlg
	Case SQL_DATA_NONE
	'データ無し処理
		Call asNullHTML
	Case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		Call asDelHTML
	Case SQL_NG
	'DBエラー時の処理
		Call asErrorHTML		
	Case Else
	'HTML文作成
		Call asEditHTML
	End Select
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
'*  更新履歴　: 2008/12/02 Rev 8.12.15 新規作成  by 北原
'************************************************************************
%>
<body>
<% 
	
	'ページ判定処理
	Select Call agintResultFlg
	Call BUTTON_NONE
	'初回検索時,残りデータ無しの処理
		'検索結果データ表示
		Call asKekkaTbl
%>
</body>
</html>
<%
	Case BUTTON_BACK
	'最後のページのときの処理
%>
<table width="100%" class="tblCommand">
	<tr>
		<td nowrap align="center" height="27px" valign="top">
		<input type="button" value="前のデータ" id="button1" name="button1" onclick="beforedata.submit();"></td>
		<td nowrap align="center" height="27px" valign="top">
		<input type="button" value="次のデータ" id="button1" name="button1" disabled>
		</td>
	</tr>
</table>
<%
		'検索結果データ表示
		Call asKekkaTbl
		Call asEditBack
%>
</body>
</html>
<%
	Case BUTTON_BOTH
	'途中のページのときの処理
%>
<table width="100%" class="tblCommand">
	<tr>
		<td nowrap align="center" height="27px" valign="top">
		<input type="button" value="前のデータ" id="button1" name="button1" onclick="beforedata.submit();"></td>
		<td nowrap align="center" height="27px" valign="top">
		<input type="button" value="次のデータ" id="button1" name="button1" onclick="nextdata.submit();"></td>
	</tr>
</table>
<%
		'検索結果データ表示
		Call asKekkaTbl
		Call asEditBack
		Call asEditNext
%>
</body>
</html>
<%
	Case BUTTON_NEXT
%>
<table width="100%" class="tblCommand">
	<tr>
		<td nowrap align="center" height="27px" valign="top">
		<input type="button" value="前のデータ" id="button1" name="button1" disabled>
		</td>
		<td nowrap align="center" height="27px" valign="top">
		<input type="button" value="次のデータ" id="button1" name="button1" onclick="nextdata.submit();"></td>
	</tr>
</table>
<%
		'検索結果データ表示
		Call asKekkaTbl
		Call asEditNext
%>
</body>
</html>
<%
	End Select
%>
<script language="JavaScript">
<!--
var setObjrct
function fncSetValue(iMakerNm){
    
	parent.opener.document.<%=Request("txtMakerNm")%>.value = iMakerNm;
	
	parent.opener.document.<%=Request("txtMakerNm")%>.focus();
	parent.close();
}

//-->
</script>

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
'*  更新履歴　: 2008/12/02 Rev 8.12.15 新規作成  by 北原
'************************************************************************
	Dim apintIndex
%>
<table class="tblTitle" width="290px" align="center">
<tr align="center">
	<td nowrap class="tdHead" height="15px">
		件数：
		<strong><% = agintTotalData %></strong>
		件（<% = agintRcdNum/CInt(Request("selHyoujiKensuList"))+1%> / <% = (agintTotalData + CInt(Request("selHyoujiKensuList"))-1)\CInt(Request("selHyoujiKensuList")) %>ページ）
	</td>
</tr>
</table>
<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
<table class="tblTitle" width="290px" height="20px" align="center">
<tr>
	<td class="tdHead" height="15px" align="center">名称</td>
</tr>
<%
	apintIndex = 0
	Do until apintIndex> ubound(agvalTblData,2) 
%>
<tr>
	<td class="tdData">
		<a href="JavaScript:fncSetValue('<%= agvalTblData(0,apintIndex) %>');"><%= cfSetSpace(agvalTblData(0,apintIndex)) %></a></td>
</tr>
<%
		apintIndex = apintIndex + 1
	Loop
%>
</table>
<%
End Sub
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
'*  更新履歴　: 2008/12/02 Rev 8.12.19 新規作成  by 北原
'************************************************************************
%>
<body>
<center>
<strong><font color="red">検索データはありませんでした</font></strong>
<p>
</center>
</body>
</html>
<%
End Sub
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
'*  更新履歴　: 2008/12/02 Rev 8.12.19 新規作成  by 北原
'************************************************************************
%>
<body>
<center>
<strong><font color="red">ユーザによりデータが削除されています。<br>
検索をやり直してください。</font></strong>
<p>
</center>
</body>
</html>
<%
End Sub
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
'*  更新履歴　: 2008/12/02 Rev 8.12.19 新規作成  by 北原
'************************************************************************
%>
<body>
<center>
<strong><font color="red">データベースエラー(管理者に問い合わせてください)</font></strong>
</center>
</body>
</html>
<%
End Sub
%>

<%
Sub asEditBack()
%>
<form action="body.asp" method="post" name="beforedata" target="fraBody">
<input type="hidden" name="hidKensakuHoukou" value="2">
<input type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
<input type="hidden" name="selHyoujiKensuList" value="<% = Request("selHyoujiKensuList") %>">
<input type="hidden" name="txtFrom" value="<% = Request("txtFrom") %>">
<input type="hidden" name="txtTo" value="<% = Request("txtTo") %>">
<input type="hidden" name="txtKana" value="<% = Request("txtKana") %>">
<input type="hidden" name="hidGyosyaCd" value="<% = aglngGyosyaCd%>">
<input type="hidden" name="txtMakerNm" value="<% = Request("txtMakerNm") %>">
</form>
<%
End Sub
%>


<%
Sub asEditNext()
%>
<form action="body.asp" method="post" name="nextdata" target="fraBody">
<input type="hidden" name="hidKensakuHoukou" value="1">
<input type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
<input type="hidden" name="selHyoujiKensuList" value="<% = Request("selHyoujiKensuList") %>">
<input type="hidden" name="txtFrom" value="<% = Request("txtFrom") %>">
<input type="hidden" name="txtTo" value="<% = Request("txtTo") %>">
<input type="hidden" name="txtKana" value="<% = Request("txtKana") %>">
<input type="hidden" name="hidGyosyaCd" value="<% = aglngGyosyaCd%>">
<input type="hidden" name="txtMakerNm" value="<% = Request("txtMakerNm") %>">
</form>
<%
End Sub
%>
