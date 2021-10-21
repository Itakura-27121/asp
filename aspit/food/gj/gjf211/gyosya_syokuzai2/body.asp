<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  改修時の変更ファイル検出用
'*
'*  更新履歴    : Rev 21.10.20 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応 by 吉村
'************************************************************************
%>
<!--#INCLUDE FILE="../../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title></title>
<link rel="StyleSheet" type="text/css" href="<% = "../../../common/ss_subwin.css" %>">
<link rel="StyleSheet" type="text/css" href="<% = "../../gjf211/gjf211.css" %>">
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
	dim apstrSQL				'SQL文格納変数
	Dim apstrWkNew

	if Request("txtFrom")="" then
		apintSyokuzai_From = ""
	else
		apintSyokuzai_From = CStr(Request("txtFrom"))
	end if

	if Request("txtTo")="" then
		apintSyokuzai_To = "ZZZZZZZZZZZZZ"
	else
		apintSyokuzai_To = CStr(Request("txtTo"))
	end if
	
	if Request("txtKana")="" then
		apstrSyokuzai_Nm = ""
	else
		apstrSyokuzai_Nm = Request("txtKana")
	end if
		
	'SQL文
	apstrSQL = "SELECT DISTINCT 業者食材CD,業者食材名称"
	apstrSQL = apstrSQL & " FROM M_業者企業食材 " 
	apstrSQL = apstrSQL & " WHERE (M_業者企業食材.業者CD = " & Session("wk_ComCD") & ")"						'実際は仕入先CD
	apstrSQL = apstrSQL & " AND (M_業者企業食材.業者食材CD BETWEEN '" & apintSyokuzai_From & "' AND '" & apintSyokuzai_To & "')"
	'企業が指定されていれば条件に指定
	if Request.QueryString("cgintSiireCd") <> "NOSELECT" then
		apstrSQL = apstrSQL & " AND (M_業者企業食材.企業CD = " & Request.QueryString("cgintSiireCd") & ")"	'実際は企業CD
	end if

	if apstrSyokuzai_Nm <> "" then
		apstrSQL = apstrSQL & " AND (M_業者企業食材.業者食材名称 LIKE '%" & apstrSyokuzai_Nm & "%')"
	end if

	apstrSQL = apstrSQL & " ORDER BY M_業者企業食材.業者食材CD"
'	Response.Write apstrSQL
	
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
'*  更新履歴　: 2001/01/18 Ver 001 版数を001とする  by Yama。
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
		%>
		<!--戻るボタン用フォーム-->
		<form action="body.asp?selSyokuzai=<%=Request.QueryString("selSyokuzai")%>&amp;cgintSiireCd=<%=Request.QueryString("cgintSiireCd")%>" method="post" name="beforedata" target="fraBody">
		<input type="hidden" name="hidKensakuHoukou" value="2">
		<input type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = Request("selHyoujiKensuList") %>">
		<input type="hidden" name="txtFrom" value="<% = Request("txtFrom") %>">
		<input type="hidden" name="txtTo" value="<% = Request("txtTo") %>">
		<input type="hidden" name="txtKana" value="<% = Request("txtKana") %>">
		<input type="hidden" name="cgstrProc" value="<% = Request("cgstrProc") %>">		<!--INS	HAYASHIDA-->
		</form>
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
		%>
		<!--戻るボタン用フォーム-->
		<form action="body.asp?selSyokuzai=<%=Request.QueryString("selSyokuzai")%>&amp;cgintSiireCd=<%=Request.QueryString("cgintSiireCd")%>" method="post" name="beforedata" target="fraBody">
		<input type="hidden" name="hidKensakuHoukou" value="2">
		<input type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = Request("selHyoujiKensuList") %>">
		<input type="hidden" name="txtFrom" value="<% = Request("txtFrom") %>">
		<input type="hidden" name="txtTo" value="<% = Request("txtTo") %>">
		<input type="hidden" name="txtKana" value="<% = Request("txtKana") %>">
		<input type="hidden" name="cgstrProc" value="<% = Request("cgstrProc") %>">		<!--INS	HAYASHIDA-->
		</form>
		<!--次ボタン用フォーム-->
		<form action="body.asp?selSyokuzai=<%=Request.QueryString("selSyokuzai")%>&amp;cgintSiireCd=<%=Request.QueryString("cgintSiireCd")%>" method="post" name="nextdata" target="fraBody">
		<input type="hidden" name="hidKensakuHoukou" value="1">
		<input type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = Request("selHyoujiKensuList") %>">
		<input type="hidden" name="txtFrom" value="<% = Request("txtFrom") %>">
		<input type="hidden" name="txtTo" value="<% = Request("txtTo") %>">
		<input type="hidden" name="txtKana" value="<% = Request("txtKana") %>">
		<input type="hidden" name="cgstrProc" value="<% = Request("cgstrProc") %>">		<!--INS	HAYASHIDA-->
		</form>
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
		%>
		<!--次ボタン用フォーム-->
		<form action="body.asp?selSyokuzai=<%=Request.QueryString("selSyokuzai")%>&amp;cgintSiireCd=<%=Request.QueryString("cgintSiireCd")%>" method="post" name="nextdata" target="fraBody">
		<input type="hidden" name="hidKensakuHoukou" value="1">
		<input type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = Request("selHyoujiKensuList") %>">
		<input type="hidden" name="txtFrom" value="<% = Request("txtFrom") %>">
		<input type="hidden" name="txtTo" value="<% = Request("txtTo") %>">
		<input type="hidden" name="txtKana" value="<% = Request("txtKana") %>">
		<input type="hidden" name="cgstrProc" value="<% = Request("cgstrProc") %>">		<!--INS	HAYASHIDA-->
		</form>
		</body>
		</html>
		<%
	end select %>
<script language="JavaScript">
<!--
//bottom.asp内で宣言しているチェック済コードの保持配列をここで宣言
var apClickedList = window.parent.fraBottom.apClickedList;

function fncSetValue(apstrSyoCd,apstrSyoNm){
	<%=Request("cgstrProc") %>
}

//次へなど方向キー押下時クリック済データを検証する
function asInitialize_SubWin(){
    if(apClickedList.length > 0){
        for(var i = 0 ; i<document.getElementsByName("hidShokuzaiCode").length;i++){
            //クリック済データにはリンク表示を紫にする
            if(afIsExistClickList(document.getElementsByName("hidShokuzaiCode")[i].value)){
                document.getElementById("linkShokuzaiCode_"+ i).style.color = "#800080";
                document.getElementById("linkShokuzaiName_"+ i).style.color = "#800080";           
            }
        }
    }
}

//クリックされたリンクを紫にする処理を書く
function asChangeTextColor(xData,xId){
    document.getElementById("linkShokuzaiCode_"+ xId).style.color = "#800080";
    document.getElementById("linkShokuzaiName_"+ xId).style.color = "#800080";
    //クリック済データの保持のため、配列に入れる
    asArrayClickedData(xData);
}

//クリック済データの配列作成
function asArrayClickedData(vClickData){
        if(!afIsExistClickList(vClickData)){
            apClickedList.push(vClickData);
        }
}

//対象引数でClick済みデータを探索する
// true : データ有り  ,  false : データ無し
function afIsExistClickList(vClickData){
    for(var xIdx = 0 ; xIdx < apClickedList.length; xIdx++){
        if(apClickedList[xIdx] == vClickData){
            return true;
        }
    }
    return false;
}

asInitialize_SubWin();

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
'*  更新履歴　: 2001/01/18 Ver 001 版数を001とする  by Yama。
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
	<td width="110px" height="15px" align="center" bgcolor="<% = SUBWIN_TABLE_TITLE %>"><font color="white">コード</font></td>
	<td width="190px" height="15px" align="center" bgcolor="<% = SUBWIN_TABLE_TITLE %>"><font color="white">業者食材名称</font></td>
	</tr>
	<%
	apintIndex = 0
	Do until apintIndex> ubound(agvalTblData,2) 
		%>
		<tr bgcolor="<% = SUBWIN_TABLE_FIELD %>">
			<!--食材CD-->
			<td width="110px" align="right"><span class="forLinkText" id="linkShokuzaiCode_<%=apintIndex %>" onclick="asChangeTextColor('<%= agvalTblData(0,apintIndex) %>',<% =apintIndex%>); JavaScript:fncSetValue('<%= agvalTblData(0,apintIndex) %>','<%=cfSetSpace(agvalTblData(1,apintIndex)) %>')"><%= agvalTblData(0,apintIndex) %></span>
                <input type="hidden" name="hidShokuzaiCode" value="<%= agvalTblData(0,apintIndex) %>"/>
			</td>
			<!--食材名称-->
			<td width="190px">
                <span class="forLinkText" id="linkShokuzaiName_<%=apintIndex %>" onclick="asChangeTextColor('<%= agvalTblData(0,apintIndex) %>',<%= apintIndex%>); JavaScript:fncSetValue('<%= agvalTblData(0,apintIndex) %>','<%=cfSetSpace(agvalTblData(1,apintIndex)) %>')"><%=cfSetSpace(agvalTblData(1,apintIndex)) %></span>
			</td>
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
'*  更新履歴　: 2001/01/18 Ver 001 版数を001とする  by Yama。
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
'*  更新履歴　: 2001/01/18 Ver 001 版数を001とする  by Yama。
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
'*  更新履歴　: 2001/01/18 Ver 001 版数を001とする  by Yama。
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
