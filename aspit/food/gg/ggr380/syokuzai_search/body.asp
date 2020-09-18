<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../../common/include.asp"-->
<!--#INCLUDE FILE="../../../common/putlog.asp" -->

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
	
	call asMain	
	
Sub asMain()

Dim xIdx			'カウンタ
Dim xFrom			'検索条件(食材CDFROM)
Dim xTo				'検索条件(食材CDTO)
Dim xLikeNm			'検索条件(食材名称)
Dim xToriDate		'検索条件(仕入日)
Dim xSql			'SQL文格納変数
Dim xDaibunrui		'検索条件(大分類)
Dim xKikaku  		'検索条件(規格)
Dim xHandling		'検索条件(取扱)
Dim xBCCD			'物流センターCD
Dim xBCSCD			'物流センター仕入先CD
	
	'セッションチェック
	if not cfSessionChk then exit sub

	If Request("hidKensakuHoukou") = "" Then
		Call asDispHTML("3")
		exit sub
	End If
	
	xDaibunrui = Request("selDaibunrui")
	xToriDate = cfSetDatetime()
	xBCCD = Request("hidButsuCenCd")
	xBCSCD = Request("hidButsuCenShiireCd")
	
	xFrom = (Request("txtFrom"))
	xTo = (Request("txtTo"))
	xLikeNm = Request("txtKana")
	xKikaku = Request("txtKikaku")
	xHandling = Request("rdoHandling")
	
    xSql = "SELECT DISTINCT"
	xSql = xSql & " M_業者企業食材.企業食材CD"
	xSql = xSql & ",M_業者企業食材.企業食材名称"
	xSql = xSql & ",M_業者企業食材.業者食材CD"
	xSql = xSql & ",M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰ仕入先CD"
	xSql = xSql & ",M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰCD"
	xSql = xSql & ",M_業者企業食材.規格"
	'From
	xSql = xSql & " FROM M_物流ｾﾝﾀｰ取扱商品"
	xSql = xSql & "	LEFT JOIN "
	xSql = xSql & "		( "
	xSql = xSql & "			SELECT "
	xSql = xSql & "				 M_業者企業食材.業者CD "
	xSql = xSql & "				,M_業者企業食材.企業CD "
	xSql = xSql & "				,M_業者企業食材.企業食材CD "
    xSql = xSql & "				,M_業者企業食材.業者食材CD "
	xSql = xSql & "				,M_企業食材.企業食材名称 "
	xSql = xSql & "				,M_業者企業食材.規格 "
	xSql = xSql & "				,M_業者企業食材.単価単位 "
	xSql = xSql & "				,M_業者企業食材.発注単位 "
	xSql = xSql & "				,M_業者企業食材.大分類CD "
    xSql = xSql & "				,M_業者企業食材.取扱開始日 "
    xSql = xSql & "				,M_業者企業食材.取扱終了日 "
	xSql = xSql & "			FROM "
	xSql = xSql & "				M_企業食材 "
	xSql = xSql & "			INNER JOIN "
	xSql = xSql & "				M_業者企業食材 "
	xSql = xSql & "				ON  M_企業食材.企業CD=M_業者企業食材.企業CD "
	xSql = xSql & "				AND M_企業食材.企業食材CD=M_業者企業食材.企業食材CD "
	xSql = xSql & "				AND M_企業食材.旧食材ID=M_業者企業食材.食材ID "
	xSql = xSql & "		) M_業者企業食材 "
	xSql = xSql & "			ON  M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰ仕入先CD = M_業者企業食材.業者CD "
	xSql = xSql & "			AND M_物流ｾﾝﾀｰ取扱商品.企業CD = M_業者企業食材.企業CD "
	xSql = xSql & "			AND M_物流ｾﾝﾀｰ取扱商品.企業食材CD = M_業者企業食材.企業食材CD "
	'Where
	xSql = xSql & " WHERE M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰ仕入先CD = " & Request("hidButsuCenShiireCd")
	xSql = xSql &   " AND M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰCD = " & Request("hidButsuCenCd")
	if xFrom<>"" then
		xSql = xSql & " AND M_業者企業食材.企業食材CD >= '" & Trim(xFrom) & "'"
	end if
	if xTo<>"" then
		xSql = xSql & " AND M_業者企業食材.企業食材CD <= '" & Trim(xTo) & "'"
	end if
	if xLikeNm<>"" then
		xSql = xSql & " AND M_業者企業食材.企業食材名称 LIKE '%" & Trim(xLikeNm) & "%'"
	end if
	if xDaibunrui<>"NOSELECT" then
		xSql = xSql & " AND M_業者企業食材.大分類CD = " & Trim(xDaibunrui)
	end if
	if xKikaku<>"" then
		xSql = xSql & " AND M_業者企業食材.規格 LIKE '%" & Trim(xKikaku) & "%'"
	end if
	if xHandling="0" then '取扱中
		xSql = xSql &   " AND M_業者企業食材.取扱開始日 <= '" & Trim(xToriDate) & "'"
		xSql = xSql &   " AND ISNULL(M_業者企業食材.取扱終了日,'9999/99/99') >= '" & Trim(xToriDate) & "'"
	end if
	if xHandling="1" then '全て
		xSql = xSql &   " AND M_業者企業食材.取扱開始日 <= '" & Trim(xToriDate) & "'"
	end if
	if xHandling="2" then '取扱終了
		xSql = xSql &   " AND ISNULL(M_業者企業食材.取扱終了日,'9999/99/99') <  '" & Trim(xToriDate) & "'"
	end if
	'Order
	xSql = xSql & " ORDER BY 1"
	
	'検索開始レコード位置設定
	agintRcdNum = Request("hidRcdNumber")
	
	'検索データの取得
	agintResultFlg = cfMkSearchTbl(xSql,Request("hidKensakuHoukou"),CInt(Request("selHyoujiKensuList")),agintRcdNum,agintTotalData,agvalTblData,true)
	
	select case agintResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		call asDispHTML("1")
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		call asDispHTML("2")
	case SQL_NG
	'DBエラー時の処理
		'ｴﾗｰﾛｸﾞ出力
		call csOutputLogTxt(err.number, "asMain(body.asp):" & err.Description & "【SQL】" & xSql, "Error","gsf050_subSyokuzai")
		call asDispHTML("99")		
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
'*  更新履歴　: 2001/01/18 Ver 001 版数を001とする  by Yama。
'*          　: 2007/01/16 Ver 002 全面見直し  by Yamamura。
'*            : Rev 20.8.12  No.156 イートアンド様ホールディングス化に伴う分社化対応（s-1067） by 松尾
'************************************************************************
Dim xBackBtn
Dim xNextBtn
Dim xVisibleFlg
Dim xIdx

	xVisibleFlg=0
	'ページ判定処理
	select case agintResultFlg
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
		xVisibleFlg=1
	case BUTTON_BACK
	'最後のページのときの処理
		xBackBtn=""
		xNextBtn="disabled"
	case BUTTON_BOTH
	'途中のページのときの処理
		xBackBtn=""
		xNextBtn=""
	case BUTTON_NEXT
		xBackBtn="disabled"
		xNextBtn=""
	end select 
%>
<body>

	<form action="body.asp" method="post" name="frmPage" target="_self">
<%
	if xVisibleFlg=0 then	'複数頁の場合のみ表示
%>
	<table WIDTH="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<tr>
			<td NOWRAP align="center" height="27px" valign="top">
			<input type="button" value="前のデータ" id="button1" name="button1" <%=xBackBtn%> onclick="frmPage.hidKensakuHoukou.value=2;frmPage.submit();"></td>
			<td NOWRAP align="center" height="27px" valign="top">
			<input type="button" value="次のデータ" id="button1" name="button1" <%=xNextBtn%> onclick="frmPage.hidKensakuHoukou.value=1;frmPage.submit();"></td>
		</tr>
	</table>
<%
	end if
	'検索結果データ表示
%>
	<table WIDTH="100%" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = SUBWIN_TABLE_BORDERCOLOR %>" 
	 bordercolordark="<% = SUBWIN_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>">
	<tr ALIGN="center" height="20px">
		<td NOWRAP bgcolor="<% = SUBWIN_TABLE_TITLE %>">
			<font color="white">件数：</font>
			<font color="white"><strong><% = agintTotalData %></strong></font>
			<font color="white">件（<% = agintRcdNum/CInt(Request("selHyoujiKensuList"))+1%> / <% = (agintTotalData + CInt(Request("selHyoujiKensuList"))-1)\CInt(Request("selHyoujiKensuList")) %>ページ）</font></td>
	</tr>
	</table>

	<table WIDTH="100%" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = SUBWIN_TABLE_BORDERCOLOR %>" 
	 bordercolordark="<% = SUBWIN_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>">
	<tr bgcolor="<% = SUBWIN_TABLE_TITLE %>" height="20px">
		<td width="70px"align="center" ><font color="white">コード</font></td>
		<td width="*" align="center" ><font color="white">食材名称【規格】</font></td></tr>
<%
	for xIdx=0 to ubound(agvalTblData,2) 
%>
	<tr bgcolor="<% = SUBWIN_TABLE_FIELD %>" height="20px">
		<td align="right"><a href="javascript:jfncSetValue('<%= xIdx %>');"><% = agvalTblData(0,xIdx) %></a></td>
		<td align="left"><a href="javascript:jfncSetValue('<%= xIdx %>');"><% = cfSetSpace(agvalTblData(1,xIdx)) %>
		<% if agvalTblData(5,xIdx) <> "" then %>【<% = agvalTblData(5,xIdx) %>】<% end if%></a>
			<input type="hidden" NAME="hidKigyoSyoCd" VALUE="<%= agvalTblData(0,xIdx) %>">
			<input type="hidden" NAME="hidKigyoSyoNm" VALUE="<%= agvalTblData(1,xIdx) %>">
			<input type="hidden" NAME="hidGyosyaSyoCd" VALUE="<%= agvalTblData(2,xIdx) %>">
			<input type="hidden" NAME="hidButsuCd" VALUE="<%= CStr(Right("00000000" & agvalTblData(3,xIdx),8)) & CStr(Right("0000" & agvalTblData(4,xIdx),4)) %>">
			<input type="hidden" NAME="hidKikaku" VALUE="<%= agvalTblData(5,xIdx) %>"></td></tr>
<%
	next
%>
	</table>
		<input type="hidden" name="hidKensakuHoukou" value="1">
		<input type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = Request("selHyoujiKensuList") %>">
		<input type="hidden" name="txtFrom" value="<% = Request("txtFrom") %>">
		<input type="hidden" name="txtTo" value="<% = Request("txtTo") %>">
		<input type="hidden" name="txtKana" value="<% = Request("txtKana") %>">
		<input type="hidden" name="hidKigyoCd" value="<%=Request("hidKigyoCd")%>">
		<input type="hidden" name="hidTenpoCd" value="<%=Request("hidTenpoCd")%>">
		<input type="hidden" name="hidShiiresakiCd" value="<%=Request("hidShiiresakiCd")%>">
		<input type="hidden" name="hisSeisanDate" value="<%=Request("hisSeisanDate")%>">
		<input type="hidden" name="hidShiireDate" value="<%=Request("hidShiireDate")%>">
		<input type="hidden" name="selDaibunrui" value="<%=Request("selDaibunrui")%>">
		<input type="hidden" name="txtKikaku" value="<%=Request("txtKikaku")%>">
		<input type="hidden" name="rdoHandling" value="<%=Request("rdoHandling")%>">
		<input type="hidden" name="hidButsuCenShiireCd" value="<%=Request("hidButsuCenShiireCd")%>">
		<input type="hidden" name="hidButsuCenCd" value="<%=Request("hidButsuCenCd")%>">
	</form>
	
</body>
</html>

<script language="JavaScript">
<!--
function jfncSetValue(jSelIdx){
	var jDenpLine;
	//jDenpLine=-1
	//	do {
	//		jDenpLine++;
	//		if (jDenpLine>5) {break;}
	//		}
	//	while (parent.opener.frmBatch.hidKoushin[jDenpLine].value != 9) 
	
	//if (Number(parent.opener.parent.fraHeadder.frmHeadder.hidShiiresakiCd.value.substr(4,8))!=<!--%=clng(Request("hidShiiresakiCd"))%-->) {
	//if (Number(parent.opener.parent.fraBatch.frmBatch.hidShiiresakiCd.value.substr(4,8))!=<!--%=clng(Request("hidShiiresakiCd"))%-->) {
	//	alert("不正な操作を行なった可能性があります。食材ウィンドウを閉じて再度検索しなおしてください。");
	//	return;
	//}

	if (frmPage.elements["hidKigyoSyoCd"].length==null) {
		parent.opener.frmBatch.hidShokuzaiCd.value = frmPage.elements["hidKigyoSyoCd"].value;
		if (frmPage.elements["hidKikaku"].value!="") {
			parent.opener.txtShokuzai.innerText = "(" + frmPage.elements["hidKigyoSyoCd"].value + ")" + frmPage.elements["hidKigyoSyoNm"].value + "【" + frmPage.elements["hidKikaku"].value + "】";
			parent.opener.frmBatch.hidShokuzaiName.value = "(" + frmPage.elements["hidKigyoSyoCd"].value + ")" + frmPage.elements["hidKigyoSyoNm"].value + "【" + frmPage.elements["hidKikaku"].value + "】";
		} else {
			parent.opener.txtShokuzai.innerText = "(" + frmPage.elements["hidKigyoSyoCd"].value + ")" + frmPage.elements["hidKigyoSyoNm"].value;
			parent.opener.frmBatch.hidShokuzaiName.value = "(" + frmPage.elements["hidKigyoSyoCd"].value + ")" + frmPage.elements["hidKigyoSyoNm"].value;
		}
	} else {
		parent.opener.frmBatch.hidShokuzaiCd.value = frmPage.hidKigyoSyoCd[jSelIdx].value;
		if (frmPage.hidKikaku[jSelIdx].value!="") {
			parent.opener.txtShokuzai.innerText = "(" + frmPage.hidKigyoSyoCd[jSelIdx].value + ")" + frmPage.hidKigyoSyoNm[jSelIdx].value + "【" + frmPage.hidKikaku[jSelIdx].value + "】";
			parent.opener.frmBatch.hidShokuzaiName.value = "(" + frmPage.hidKigyoSyoCd[jSelIdx].value + ")" + frmPage.hidKigyoSyoNm[jSelIdx].value + "【" + frmPage.hidKikaku[jSelIdx].value + "】";
		} else {
			parent.opener.txtShokuzai.innerText = "(" + frmPage.hidKigyoSyoCd[jSelIdx].value + ")" + frmPage.hidKigyoSyoNm[jSelIdx].value;
			parent.opener.frmBatch.hidShokuzaiName.value = "(" + frmPage.hidKigyoSyoCd[jSelIdx].value + ")" + frmPage.hidKigyoSyoNm[jSelIdx].value;
		}
	}

	if (true) {
		parent.close();
	}
	else {
		self.window.focus();
	}
}

//-->
</script>

<%
end sub
%>

<%
Sub asDispHTML(pErr)
'************************************************************************
'*  関数名　　: Sub asDispHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/01/16 Ver 001 版数を001とする  by Yamamura。
'************************************************************************
Dim xMsg

	select case pErr
	case "1"
		xMsg="検索データはありませんでした"
	case "2"
		xMsg="ユーザによりデータが削除されています。<br>検索をやり直してください。"
	case "99"
		xMsg="処理がタイムアウトになりました<BR>時間をおいて再度実行してください"
	case else
	end select
	
	'HTML作成
%>
<body>

	<center>
	<strong><font color="red"><%=xMsg%></font></strong><p>
	</center>

</body>
</html>

<%
end sub
%>

