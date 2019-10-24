<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="../ss_subwin.css">
</HEAD>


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
	<BODY>
	</BODY>
	</HTML>
<%
End Sub
%>
<%
Sub asEditTable()
	dim apintKigyo_From		'検索条件(企業FROM)
	dim apintKigyo_To		'検索条件(企業TO)
	dim apstrKigyo_Nm		'検索条件(企業名称)
	dim apstrSQL			'SQL文格納変数

	if Request("txtFrom")="" then
		apintKigyo_From = 0
	else
		apintKigyo_From = clng(Request("txtFrom"))
	end if

	if Request("txtTo")="" then
		apintKigyo_To = 99999999
	else
		apintKigyo_To = clng(Request("txtTo"))
	end if
	
	if Request("txtKana")="" then
		apstrKigyo_Nm = ""
	else
		apstrKigyo_Nm = Request("txtKana")
	end if
	
		
	'■Rev9.10.30	upd-sta■
	'SQL文
	'apstrSQL = " SELECT M_企業.企業CD,M_企業.企業略称" & _
	'			" FROM M_企業,M_企業選択 " & _
	'			" WHERE M_企業.企業CD = M_企業選択.企業CD" & _
	'			" AND M_企業選択.仕入先CD=" & Session("wk_ComCD") & _
	'			" AND M_企業.企業CD >=" & apintKigyo_From & _
	'			" AND M_企業.企業CD <=" & apintKigyo_To
	apstrSQL = " SELECT M_企業.企業CD, M_企業.企業略称 FROM M_企業 "
	apstrSQL = apstrSQL & " INNER JOIN M_企業選択 ON M_企業選択.企業CD = M_企業.企業CD "
	apstrSQL = apstrSQL & " INNER JOIN M_企業修正 ON M_企業修正.企業CD = M_企業.企業CD "
	apstrSQL = apstrSQL & " WHERE M_企業.企業CD = M_企業選択.企業CD "
	apstrSQL = apstrSQL & " AND M_企業選択.仕入先CD = " & Session("wk_ComCD")
	apstrSQL = apstrSQL & " AND M_企業.企業CD >=" & apintKigyo_From
	apstrSQL = apstrSQL & " AND M_企業.企業CD <=" & apintKigyo_To
	apstrSQL = apstrSQL & " AND M_企業修正.食の安心情報サービス使用区分 = 1 "
	'■by Seike		upd-end■
	if apstrKigyo_Nm <> "" then
		apstrSQL = apstrSQL & " and 企業略称 like '%" & apstrKigyo_Nm & "%'"
	end if
	apstrSQL = apstrSQL & " ORDER BY M_企業選択.企業CD"
	
	'検索開始レコード位置設定
	agintRcdNum = Request("hidRcdNumber")

	'検索データの取得
	agintResultFlg = cfMkSearchTbl(apstrSQL,Request("hidKensakuHoukou"),CInt(Request("selHyoujiKensuList")),agintRcdNum,agintTotalData,agvalTblData,true)
	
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
'*  更新履歴　: 2008/12/02 Rev 8.12.15 新規作成  by 北原
'*			  : 2009/10/30 Rev 9.10.30 検索SQL修正	by Seike
'************************************************************************
	'HTML作成
	%>
	<BODY>
	
	<% 
	'ページ判定処理
	select case agintResultFlg
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
		'検索結果データ表示
		call asKekkaTbl
		%>
		</BODY>
		</HTML>
		<%
	case BUTTON_BACK
	'最後のページのときの処理
		%>
		<TABLE WIDTH=100% ALIGN=center BORDER=0 CELLSPACING=0 CELLPADDING=0>
			<TR>
				<TD NOWRAP align=center height=27px valign=top>
				<INPUT type="button" value="前のデータ" id=button1 name=button1 
				onclick=beforedata.submit();></TD>
				<TD NOWRAP align=center height=27px valign=top>
				<INPUT type="button" value="次のデータ" id=button1 name=button1 disabled>
				</TD>
			</TR>
		</TABLE>
		<%
		'検索結果データ表示
		call asKekkaTbl
		Call asEditBack
		%>
		</BODY>
		</HTML>
		<%
	case BUTTON_BOTH
	'途中のページのときの処理
		%>
		<TABLE WIDTH=100% ALIGN=center BORDER=0 CELLSPACING=0 CELLPADDING=0>
			<TR>
				<TD NOWRAP align=center height=27px valign=top>
				<INPUT type="button" value="前のデータ" id=button1 name=button1
				onclick=beforedata.submit();></TD>
				<TD NOWRAP align=center height=27px valign=top>
				<INPUT type="button" value="次のデータ" id=button1 name=button1
				onclick=nextdata.submit();></TD>
			</TR>
		</TABLE>
		<%
		'検索結果データ表示
		call asKekkaTbl
		Call asEditBack
		Call asEditNext
		%>
		</BODY>
		</HTML>
		<%
	case BUTTON_NEXT
		%>
		<TABLE WIDTH=100% ALIGN=center BORDER=0 CELLSPACING=0 CELLPADDING=0>
			<TR>
				<TD NOWRAP align=center height=27px valign=top>
				<INPUT type="button" value="前のデータ" id=button1 name=button1 disabled>
				</TD>
				<TD NOWRAP align=center height=27px valign=top>
				<INPUT type="button" value="次のデータ" id=button1 name=button1 
				onclick=nextdata.submit();></TD>
			</TR>
		</TABLE>
		<%
		'検索結果データ表示
		call asKekkaTbl
		Call asEditNext
		%>
		</BODY>
		</HTML>
		<%
	end select %>

<script language="JavaScript">
<!--
function fncSetValue(iKigyoCd,iKigyoNm){
	var intKigyoCd		//企業コード
	var strKigyoNm		//企業名称
	var blnMutchFlg		//マッチフラグ
	var intIdx			//繰り返し処理用添え字

	blnMutchFlg = false;
	intKigyoCd = iKigyoCd;
	strKigyoNm = iKigyoNm;

<%
	'選択企業コードと等しい企業コードをリストボックスの範囲より検索し
	'一致した行を選択行とする
%>	

	for (intIdx=0; intIdx<parent.opener.document.<%= Request.QueryString("selKigyo") %>.length ;intIdx++){
		//選択CDが引数である場合その行を選択状態とする。
		if (intKigyoCd == parent.opener.document.<%= Request.QueryString("selKigyo") %>[intIdx].value) {
			parent.opener.document.<%= Request.QueryString("selKigyo") %>[intIdx].selected = true
			parent.opener.document.<%= Request.QueryString("selKigyo") %>[0].selected = false
			// ↓↓↓ add-start 2009/11/09 By 鈴木 セレクトボックスのonchangeイベントを強制実行
			if (parent.opener.document.<%= Request.QueryString("selKigyo") %>.onchange != undefined) {
				parent.opener.document.<%= Request.QueryString("selKigyo") %>.onchange();
			}
			// ↑↑↑ add-end   2009/11/09 By 鈴木
			blnMutchFlg = true
			// ↓↓↓ add-start 2014/08/02 By 鶴田
			parent.opener.document.frmMeisai.selSiire.focus();
			parent.close();
			// ↑↑↑ add-end   2014/08/02 By 鶴田
			break
		} 	
	}

<%
	'もしリストボックスに無いときは最終行に追加し、
	'一致した行を選択行とする
%>				
	if (blnMutchFlg == false){
		parent.opener.document.<%= Request.QueryString("selKigyo") %>.length = intIdx + 1;
	    parent.opener.document.<%= Request.QueryString("selKigyo") %>[intIdx].value = iKigyoCd;
	    parent.opener.document.<%= Request.QueryString("selKigyo") %>[intIdx].text = iKigyoNm;
		parent.opener.document.<%= Request.QueryString("selKigyo") %>[intIdx].selected = true
		parent.opener.document.<%= Request.QueryString("selKigyo") %>[0].selected = false
	}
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
'*  更新履歴　: 2008/12/02 Rev 8.12.15 新規作成  by 北原
'************************************************************************
	Dim apintIndex
%>
<table class="tblTitle" width="290px" align="center">
<tr align="center">
	<td class="tdHead" nowrap height="15px">
		件数：
		<strong><% = agintTotalData %></strong>
		件（<% = agintRcdNum/CInt(Request("selHyoujiKensuList"))+1%> / <% = (agintTotalData + CInt(Request("selHyoujiKensuList"))-1)\CInt(Request("selHyoujiKensuList")) %>ページ）
	</td>
</tr>
</table>
<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
<table class="tblTitle" width="290px" height="20px" align="center">
<tr>
	<td class="tdHead" width="55px" height="15px" align="center">コード</td>
	<td class="tdHead" width="200px" height="15px" align="center">企業名称</td>
</tr>
<%
	apintIndex = 0
	Do until apintIndex> ubound(agvalTblData,2) 
%>
<tr>
	<!--企業CD-->
	<td class="tdData" width="55px" align="right"><a href="JavaScript:fncSetValue(<%= agvalTblData(0,apintIndex) %>,'<%= agvalTblData(1,apintIndex) %>')"><% = agvalTblData(0,apintIndex) %></a></TD>
	<!--企業名称-->
	<td class="tdData" width="200px"><a href="JavaScript:fncSetValue(<%= agvalTblData(0,apintIndex) %>,'<%= agvalTblData(1,apintIndex) %>')"><%= cfSetSpace(agvalTblData(1,apintIndex)) %></a></TD>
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
'*  更新履歴　: 2008/12/02 Rev 8.12.15 新規作成  by 北原
'************************************************************************

	'HTML作成
	%>
	<BODY>
	<CENTER>
	<STRONG><FONT color=red>検索データはありませんでした</FONT></STRONG>
	<P>
	</CENTER>
	</BODY>
	</HTML>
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
'*  更新履歴　: 2008/12/02 Rev 8.12.15 新規作成  by 北原
'************************************************************************

	'HTML作成
	%>
	<BODY>
	<CENTER>
	<STRONG><FONT color=red>ユーザによりデータが削除されています。<BR>
	検索をやり直してください。</FONT></STRONG>
	<P>
	</CENTER>
	</BODY>
	</HTML>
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
'*  更新履歴　: 2008/12/02 Rev 8.12.15 新規作成  by 北原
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
		<FORM action="body.asp?selKigyo=<%=Request.QueryString("selKigyo")%>" method="post" name="beforedata" target="fraBody">
		<INPUT type="hidden" name="hidKensakuHoukou" value=2>
		<INPUT type="hidden" name="hidRcdNumber" value=<% = agintRcdNum %>>
		<INPUT type="hidden" name="selHyoujiKensuList" value=<% = Request("selHyoujiKensuList") %>>
		<INPUT type="hidden" name="txtFrom" value=<% = Request("txtFrom") %>>
		<INPUT type="hidden" name="txtTo" value=<% = Request("txtTo") %>>
		<INPUT type="hidden" name="txtKana" value=<% = Request("txtKana") %>>
		</FORM>
<%
End Sub
%>
<%
Sub asEditNext()
%>
		<FORM action="body.asp?selKigyo=<%=Request.QueryString("selKigyo")%>" method="post" name="nextdata" target="fraBody">
		<INPUT type="hidden" name="hidKensakuHoukou" value=1>
		<INPUT type="hidden" name="hidRcdNumber" value=<% = agintRcdNum %>>
		<INPUT type="hidden" name="selHyoujiKensuList" value=<% = Request("selHyoujiKensuList") %>>
		<INPUT type="hidden" name="txtFrom" value=<% = Request("txtFrom") %>>
		<INPUT type="hidden" name="txtTo" value=<% = Request("txtTo") %>>
		<INPUT type="hidden" name="txtKana" value=<% = Request("txtKana") %>>
		</FORM>
<%
End Sub
%>
