<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../../../food/common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../../common/ss_fm.css">
</head>


<%
	Dim agvalTblData()		'検索結果データ
	Dim agintRcdNum			'レコードナンバー
	Dim agintTotalData		'検索データ総数
	Dim agintResultFlg      '検索結果フラグ
	Dim agintIndex			'カウンタ

	If Request("hidKensakuHoukou") = "" Then
		Call asEditDefault()
	Else
		Call asEditTable()
	End If
%>


<%
Sub asEditDefault()
%>
	<body bgcolor="papayawhip">
	</body>
	</html>
<%
End Sub
%>
<%
Sub asEditTable()
	dim apstrMaker_Nm		'検索条件(メーカー名)
	dim xSql	        	'SQL文格納変数
	
	if Request("txtKana")="" then
		apstrMaker_Nm = ""
	else
		apstrMaker_Nm = Request("txtKana")
	end if
		
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT DISTINCT"
	xSql = xSql & "       M_FDB商品情報_商品基本他.[メーカー名（正式メーカー名）] "
	xSql = xSql & "  FROM M_FDB商品情報_商品基本他 "
	'結合テーブル（ログイン種別別）
	Select Case CStr(Session("WK_ComType"))
		Case CON_SIIRE	'業者ログイン
			
			
			
			
			
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_FDBﾒｰｶｰ登録商品"
			xSql = xSql & "    ON M_FDB商品情報_商品基本他.業者CD = 0"
			xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード = M_FDBﾒｰｶｰ登録商品.メーカーコード"
			xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDBﾒｰｶｰ登録商品.メーカープライベートコード "
			xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード = M_FDBﾒｰｶｰ登録商品.共通商品コード"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_FDBASPIT使用期間"
			xSql = xSql & "    ON M_FDB商品情報_商品基本他.業者CD = M_FDBASPIT使用期間.業者CD"
			xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード = M_FDBASPIT使用期間.メーカーコード"
			xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDBASPIT使用期間.メーカープライベートコード"
			xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード = M_FDBASPIT使用期間.共通商品コード"
		Case Else
			xSql = xSql & " INNER JOIN"
			xSql = xSql & "       (SELECT M_FDB商品関連_FDB.企業CD"
			xSql = xSql & "             , M_FDB商品関連_FDB.業者CD"
			xSql = xSql & "             , M_FDB商品関連_FDB.業者食材CD"
			xSql = xSql & "             , M_FDB商品関連_FDB.メーカーコード"
			xSql = xSql & "             , M_FDB商品関連_FDB.メーカープライベートコード"
			xSql = xSql & "             , M_FDB商品関連_FDB.共通商品コード"
			xSql = xSql & "             , M_FDB商品関連_FDB.FDBFLG"
			xSql = xSql & "          FROM (SELECT MAX(企業CD) 企業CD"
			xSql = xSql & "                     , 業者CD"
			xSql = xSql & "                     , 業者食材CD"
			xSql = xSql & "                  FROM M_FDB商品関連"
			xSql = xSql & "                 WHERE 企業CD IN (0," & Session("wk_ComCD") & ")"
			xSql = xSql & "                 GROUP BY 業者CD,業者食材CD"
			xSql = xSql & "               ) M_FDB商品関連_企業"
			xSql = xSql & "          LEFT JOIN"
			xSql = xSql & "               M_FDB商品関連 M_FDB商品関連_FDB"
			xSql = xSql & "            ON M_FDB商品関連_企業.業者CD = M_FDB商品関連_FDB.業者CD"
			xSql = xSql & "           AND M_FDB商品関連_企業.企業CD = M_FDB商品関連_FDB.企業CD"
			xSql = xSql & "           AND M_FDB商品関連_企業.業者食材CD = M_FDB商品関連_FDB.業者食材CD"
			xSql = xSql & "       ) M_FDB商品関連"
			xSql = xSql & "    ON M_FDB商品情報_商品基本他.業者CD = CASE WHEN M_FDB商品関連.FDBFLG = 0"
			xSql = xSql & "                                              THEN M_FDB商品関連.業者CD "
			xSql = xSql & "                                              ELSE 0 END "
			xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード = M_FDB商品関連.メーカーコード "
			xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード =M_FDB商品関連.メーカープライベートコード "
			xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード = M_FDB商品関連.共通商品コード "		
			xSql = xSql & " INNER JOIN"
			xSql = xSql & "       M_業者企業食材"
			xSql = xSql & "    ON (M_FDB商品関連.企業CD = 0 OR M_FDB商品関連.企業CD = M_業者企業食材.企業CD) "
			xSql = xSql & "   AND M_FDB商品関連.業者CD = M_業者企業食材.業者CD "
			xSql = xSql & "   AND M_FDB商品関連.業者食材CD = M_業者企業食材.業者食材CD "
	End Select
	'検索条件（ログイン種別別）
	Select Case CStr(Session("WK_ComType"))
		Case CON_SIIRE	'仕入先ログイン
			xSql = xSql & " WHERE (   M_FDB商品情報_商品基本他.業者CD = " & Session("WK_ComCd")
			'                         ファイネット登録情報(業者がファイネットに参加している場合)
			xSql = xSql & "        OR (    M_FDB商品情報_商品基本他.業者CD = 0"
			xSql = xSql & "            AND M_FDBﾒｰｶｰ登録商品.ﾌｧｲﾈｯﾄﾌﾗｸﾞ    = 1"
			xSql = xSql & "            AND M_FDBﾒｰｶｰ登録商品.非公開ﾌﾗｸﾞ    = 0"
			xSql = xSql & "            AND M_FDBﾒｰｶｰ登録商品.ASPITﾒｰｶｰCD   = 0"
			xSql = xSql & "            AND (   M_FDBﾒｰｶｰ登録商品.指定業者CD = 0"
			xSql = xSql & "                 OR M_FDBﾒｰｶｰ登録商品.指定業者CD = " & Session("WK_ComCd")
			xSql = xSql & "                )"
			xSql = xSql & "            AND (SELECT FINET使用区分"
			xSql = xSql & "                   FROM M_仕入先"
			xSql = xSql & "                  WHERE 仕入先CD = " & Session("WK_ComCd")
			xSql = xSql & "                ) = 1"
			xSql = xSql & "           )"
			'                         関連付けされているメーカーがASPIT上で登録した情報
			xSql = xSql & "        OR (    M_FDB商品情報_商品基本他.業者CD  = 0"
			xSql = xSql & "            AND M_FDB商品情報_商品基本他.メーカーコード IN (SELECT M_ﾒｰｶｰ.ﾒｰｶｰCD"
			xSql = xSql & "                                                              FROM M_ﾒｰｶｰ"
			xSql = xSql & "                                                             INNER JOIN"
			xSql = xSql & "                                                                   M_ﾒｰｶｰ仕入先"
			xSql = xSql & "                                                                ON M_ﾒｰｶｰ.ASPITﾒｰｶｰCD = M_ﾒｰｶｰ仕入先.ASPITﾒｰｶｰCD"
			xSql = xSql & "                                                             WHERE M_ﾒｰｶｰ仕入先.関連仕入先CD = " & Session("WK_ComCd")
			xSql = xSql & "                                                           )"
			xSql = xSql & "            AND M_FDBﾒｰｶｰ登録商品.ﾌｧｲﾈｯﾄﾌﾗｸﾞ     = 0"
			xSql = xSql & "            AND M_FDBﾒｰｶｰ登録商品.非公開ﾌﾗｸﾞ     = 0"
			xSql = xSql & "            AND (   M_FDBﾒｰｶｰ登録商品.指定業者CD = 0"
			xSql = xSql & "                 OR M_FDBﾒｰｶｰ登録商品.指定業者CD = " & Session("WK_ComCd")
			xSql = xSql & "                )"
			xSql = xSql & "            AND CASE WHEN M_FDBASPIT使用期間.ASPIT使用開始日 IS NULL OR M_FDBASPIT使用期間.ASPIT使用開始日 = ''"
			xSql = xSql & "                     THEN '0000/00/00'"
			xSql = xSql & "                     ELSE M_FDBASPIT使用期間.ASPIT使用開始日"
			xSql = xSql & "                 END <= '" & Format(now(),"yyyy/mm/dd") & "'"
			xSql = xSql & "            AND CASE WHEN M_FDBASPIT使用期間.ASPIT使用終了日 IS NULL OR M_FDBASPIT使用期間.ASPIT使用終了日 = ''"
			xSql = xSql & "                     THEN '9999/99/99'"
			xSql = xSql & "                     ELSE M_FDBASPIT使用期間.ASPIT使用終了日"
			xSql = xSql & "                 END >= '" & Format(now(),"yyyy/mm/dd") & "'"
			xSql = xSql & "           )"
			xSql = xSql & "       )"
		Case Else
			xSql = xSql & " WHERE M_業者企業食材.企業CD = '" & Session("wk_ComCD") & "'"
			'FDBログイン時のみ
			If request("hidKbn") = "1" Then
			    xSql = xSql & " AND M_業者企業食材.業者CD IN (SELECT 企業CD FROM M_FDBﾄｰﾎｰ企業CD)"
			End If
	End Select

	'FDBログイン時→TOHOの業者食材にひもづくもののみ
	If request("hidKbn") = "1"  Then
	    xSql = xSql & " AND M_業者企業食材.業者CD IN (SELECT 企業CD FROM M_FDBﾄｰﾎｰ企業CD)"
	End If
	
	'メーカー名称
	If request("txtKana") <> "" Then
		
		xSql = xSql & " AND (M_FDB商品情報_商品基本他.[メーカー名（正式メーカー名）] like '%" & request("txtKana") & "%'"
		xSql = xSql & "   OR M_FDB商品情報_商品基本他.[メーカー名（正式メーカーカナ名）] like '%" & request("txtKana") & "%')"
	End If
	    
	xSql = xSql & "GROUP BY "
	xSql = xSql & "  M_FDB商品情報_商品基本他.[メーカー名（正式メーカー名）] "
	
	xSql = xSql & "ORDER BY "
	xSql = xSql & "  M_FDB商品情報_商品基本他.[メーカー名（正式メーカー名）]"	'SQL文
	
	'検索開始レコード位置設定
	agintRcdNum = Request("hidRcdNumber")

	'検索データの取得
	agintResultFlg = cfMkSearchTbl(xSql,Request("hidKensakuHoukou"),CInt(Request("selHyoujiKensuList")),agintRcdNum,agintTotalData,agvalTblData,true)
	
	select case agintResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		call asNullHTML
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		call asDelHTML
	case SQL_NG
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
'*  更新履歴　: 2008/12/02 Rev 8.12.19 新規作成  by 北原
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
		<table width="320px" class="tblCommand">
			<tr>
				<td nowrap align="left" height="27px" valign="top">
				<input type="button" value="前のデータ" id="button1" name="button1" onclick="beforedata.submit();"
				style="width:80px;height:23px;background-color:tomato;color:white;"></td>
				<td nowrap align="right" height="27px" valign="top">
				<input type="button" value="次のデータ" id="button1" name="button1" 
				style="width:80px;height:23px;background-color:tomato;color:white;" disabled>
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
		<table width="320px" class="tblCommand">
			<tr>
				<td nowrap align="left" height="27px" valign="top">
				<input type="button" value="前のデータ" id="button1" name="button1" onclick="beforedata.submit();"
				style="width:80px;height:23px;background-color:tomato;color:white;"></td>
				<td nowrap align="right" height="27px" valign="top">
				<input type="button" value="次のデータ" id="button1" name="button1" onclick="nextdata.submit();"
				style="width:80px;height:23px;background-color:tomato;color:white;"></td>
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
		<table width="320px" class="tblCommand">
			<tr>
				<td nowrap align="left" height="27px" valign="top">
				<input type="button" value="前のデータ" id="button1" name="button1" disabled
				style="width:80px;height:23px;background-color:tomato;color:white;">
				</td>
				<td nowrap align="right" height="27px" valign="top">
				<input type="button" value="次のデータ" id="button1" name="button1" onclick="nextdata.submit();"
				style="width:80px;height:23px;background-color:tomato;color:white;"></td>
			</tr>
		</table>
		<%
		'検索結果データ表示
		call asKekkaTbl
		call asEditNext
		%>
		</body>
		</html>
		<%
	end select %>

<script language="JavaScript">
<!--
function fncSetValue(iMakerNm)
{
	    parent.window.opener.parent.fraKensaku_k.frmKensaku.hidMakerName.value = iMakerNm;
	    top.window.close();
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
'*  更新履歴　: 2008/12/02 Rev 8.12.19 新規作成  by 北原
'************************************************************************
Dim apintIndex

	%>
<table width="320px" align="center" border="1" cellspacing="1" cellpadding="1" bordercolor="black">
	<tr align="center">
		<td nowrap height="15px" class="tdHead">
		<font color="white">件数：
		<strong color="white"><% = agintTotalData %></strong>
		件（<% = agintRcdNum/CInt(Request("selHyoujiKensuList"))+1%> / <% = (agintTotalData + CInt(Request("selHyoujiKensuList"))-1)\CInt(Request("selHyoujiKensuList")) %>ページ）
		</font></td>
	</tr>
	</table>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
<table width="320px" align="center" border="1" cellspacing="1" cellpadding="1" bordercolor="black">
<!--名称ラベル-->
		<tr>
			<td colspan="3" WIDTH="100%" align="center" class="tdHead">
				<font color="white">名称</font>
			</td>
		</tr>
	<%
	apintIndex = 0
	Do until apintIndex> ubound(agvalTblData,2) 
		%>
		<tr class="tdData">
			<!--メーカー名-->
			<td><a href="JavaScript:fncSetValue('<%= agvalTblData(0,apintIndex) %>');"><%= cfSetSpace(agvalTblData(0,apintIndex)) %></a></td>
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
'*  更新履歴　: 2008/12/02 Rev 8.12.19 新規作成  by 北原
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
'*  更新履歴　: 2008/12/02 Rev 8.12.19 新規作成  by 北原
'************************************************************************

	'HTML作成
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
'*  更新履歴　: 2008/12/02 Rev 8.12.19 新規作成  by 北原
'************************************************************************

	'HTML作成
	%>
	<body>
	<center>
	<strong><font color="red">データベースエラー(管理者に問い合わせてください)</font></strong>
	</center>
	</body>
	</html>
	<%
end sub
%>
<%
Sub asEditBack()
%>
		<form action="body.asp?selKigyo=<%=Request.QueryString("selKigyo")%>" method="post" name="beforedata" target="fraBody">
		<input type="hidden" name="hidKensakuHoukou" value="2">
		<input type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = Request("selHyoujiKensuList") %>">
		<input type="hidden" name="txtFrom" value="<% = Request("txtFrom") %>">
		<input type="hidden" name="txtTo" value="<% = Request("txtTo") %>">
		<input type="hidden" name="txtKana" value="<% = Request("txtKana") %>">
		<input type="hidden" name="hidKbn" value="<% = Request("hidKbn") %>">
		</form>
<%
End Sub
%>
<%
Sub asEditNext()
%>
		<form action="body.asp?selKigyo=<%=Request.QueryString("selKigyo")%>" method="post" name="nextdata" target="fraBody">
		<input type="hidden" name="hidKensakuHoukou" value="1">
		<input type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = Request("selHyoujiKensuList") %>">
		<input type="hidden" name="txtFrom" value="<% = Request("txtFrom") %>">
		<input type="hidden" name="txtTo" value="<% = Request("txtTo") %>">
		<input type="hidden" name="txtKana" value="<% = Request("txtKana") %>">
		<input type="hidden" name="hidKbn" value="<% = Request("hidKbn") %>">
		</form>
<%
End Sub
%>
