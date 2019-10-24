<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ロケーション一覧(検索)画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2010/11/18 Ver 001 版数を001とする  by 神田
'************************************************************************
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%=Master_StyleSheet%>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//検索内容のチェック
function afChkSearch()
{	
	//全角から半角へ変更(txtFrom)
	<% csToHankaku "document.frmSearch.txtFrom" %>
	//数値チェック(txtFrom)
	<% csIsNumeric "document.frmSearch.txtFrom" %>
	//全角から半角へ変更(txtTo)
	<% csToHankaku "document.frmSearch.txtTo" %>
	//数値チェック(txtTo)
	<% csIsNumeric "document.frmSearch.txtTo" %>
	//大小比較チェック
	<% csNumcompare "document.frmSearch.txtFrom","document.frmSearch.txtTo" %>
	//名称検索SQLチェック
	<% csChkSQL "document.frmSearch.txtSrchName" %>
	//名称チェック
	<% csChkLength "document.frmSearch.txtSrchName","20" %>
	return true;
}


//明細画面に渡す項目ｾｯﾄ
//xECd:営業所CD xCd:ﾛｹｰｼｮﾝ番号
function afDataSend(xECd,xCd)
{
	frmMeisai.hidEigyouCd.value = xECd;
	frmMeisai.hidLocatNo.value = xCd;
}

//表示件数セット
function asSetCookie(apintKensu)
{
	parent.fraCommand.document.frmKensaku.selHyoujiKensuList.value=apintKensu;
	csSetCookie("DefaultKensu",apintKensu);
}

//-->
</script>

<%
	Call csSetCookie

'▼▼ 変数 ▼▼
Dim apintHyoujiKensu	'表示件数	
Dim aplngFrom			'検索範囲From
Dim aplngTo				'検索範囲To
Dim apstrSrchName		'検索条件名称
Dim aplngRcdNum			'レコードナンバー
Dim apintSrchHoukou		'検索方向
Dim apstrTblData()		'検索結果データ	
Dim aplngTotalData		'検索データ総数
Dim apstrResultFlg      '検索結果フラグ
Dim apstrEigyouTbl()	'営業所格納変数
Dim aplngCnt			'カウンタ
'▲▲▲▲▲▲▲

	'メイン
	Call asMain


Sub asMain()

	'セッションチェック
	If Not cfSessionChk Then Exit Sub

	'ﾃﾞｰﾀﾍﾞｰｽ接続
	If Not cfConnectDatabase() Then
		Call asErrorHTML(99)
		Exit Sub
	End If


	'検索方向
	apintSrchHoukou = Request("hidKensakuHoukou")
	'表示件数
	apintHyoujiKensu = Request("selHyoujiKensuList")
	'検索開始ﾚｺｰﾄﾞ位置設定
	aplngRcdNum = Request("hidRcdNumber")

	
	If Request("hidKensakuHoukou") <> "" Then
		'検索結果一覧を表示
		If Not afGetData() Then Exit Sub
		
		Call asEditListHtml		
		
	Else
		'検索画面を表示
		If CStr(Session("Wk_BrcCd")) = "0" Then
			'営業所情報を取得
			If Not afGetEigyoName() Then Exit Sub
		End If
		
		Call asEditSearchHtml
		
	End If

End Sub
%>

<%
Function afGetData()
'************************************************************************
'*  関数名　　: Function afGetData()
'*  版数　　　: 001
'*  機能概要　: ﾛｹｰｼｮﾝﾏｽﾀ情報を取得
'*  引数　　　: 無し
'*  戻り値　　: True:取得成功 / False:取得失敗orﾃﾞｰﾀ無し
'*  備考　　　:
'*  更新履歴　: 2010/11/18 Ver 001 版数を001とする  by 神田
'************************************************************************
Dim xSql

	afGetData = False
	
	'***** SQL文 *****
	xSql = ""
	xSql = xSql & " SELECT * FROM"
	xSql = xSql & 	"("
	xSql = xSql & 		" SELECT"
	xSql = xSql & 		" M_ﾛｹｰｼｮﾝ.営業所CD"
	xSql = xSql & 		",M_仕入先営業所.営業所略称"
	xSql = xSql & 		",M_ﾛｹｰｼｮﾝ.棚番"
	xSql = xSql & 		",M_ﾛｹｰｼｮﾝ.ﾛｹｰｼｮﾝ名称"
	xSql = xSql &		",M_ﾛｹｰｼｮﾝ.仕入先CD"
	xSql = xSql & 		" FROM M_ﾛｹｰｼｮﾝ"
	xSql = xSql & 		" INNER JOIN M_仕入先営業所"
	xSql = xSql & 		" ON M_ﾛｹｰｼｮﾝ.仕入先CD = M_仕入先営業所.仕入先CD"
	xSql = xSql & 		" AND M_ﾛｹｰｼｮﾝ.営業所CD = M_仕入先営業所.営業所CD"
	xSql = xSql & 		" AND M_ﾛｹｰｼｮﾝ.仕入先CD = " & Clng(Session("wk_ComCD"))
	xSql = xSql & 	" UNION"
	xSql = xSql & 		" SELECT"
	xSql = xSql & 		" M_ﾛｹｰｼｮﾝ.営業所CD"
	xSql = xSql & 		",'設定なし' AS 営業所略称"
	xSql = xSql & 		",M_ﾛｹｰｼｮﾝ.棚番"
	xSql = xSql & 		",M_ﾛｹｰｼｮﾝ.ﾛｹｰｼｮﾝ名称"
	xSql = xSql &		",M_ﾛｹｰｼｮﾝ.仕入先CD"
	xSql = xSql & 		" FROM M_ﾛｹｰｼｮﾝ"
	xSql = xSql & 		" WHERE M_ﾛｹｰｼｮﾝ.営業所CD = 0"
	xSql = xSql & 		" AND M_ﾛｹｰｼｮﾝ.仕入先CD = " & Clng(Session("wk_ComCD"))
	xSql = xSql & 	" ) AS TBL_ﾛｹｰｼｮﾝ"
	xSql = xSql & " WHERE 仕入先CD = " & Clng(Session("wk_ComCD"))
	'営業所CD
	If Request("selEigyosho") <> "" Then
		'検索条件で入力された場合
		xSql = xSql & " AND   営業所CD IN (" & Request("selEigyosho") & ")"
	Else
		If Session("Wk_BrcCd") <> 0 Then
			'営業所でﾛｸﾞｲﾝ時
			xSql = xSql & " AND   営業所CD = " & Clng(Session("Wk_BrcCd"))
		End If
	End If
	'番号From
	If Request("txtFrom") <> "" Then
		xSql = xSql & " AND   棚番 >= " & Request("txtFrom")
	End If
	'番号To
	If Request("txtTo") <> "" Then
		xSql = xSql & " AND   棚番 <= " & Request("txtTo")
	End If
	'名称
	If Request("txtSrchName") <> "" Then
		xSql = xSql & " AND   ﾛｹｰｼｮﾝ名称 LIKE '%" & Request("txtSrchName") & "%'"
	End If
	'表示順
	xSql = xSql & " ORDER BY 営業所CD,棚番"
	'***** 検索データの取得 *****
	apstrResultFlg = cfMkSearchTbl(xSql,apintSrchHoukou,CInt(apintHyoujiKensu),aplngRcdNum,aplngTotalData,apstrTblData,true)
	Select Case apstrResultFlg
		Case SQL_NG
		'エラー時の処理
			Call csOutputLogTxt(err.number, "afGetData(list.asp):" & err.Description, "Error","gmfh30")
			Call asErrorHTML(SQL_NG)
			Exit Function
		
		Case SQL_DATA_NONE
		'データ無し処理
			Call asErrorHTML(SQL_DATA_NONE)
			Exit Function

		Case SQL_DATA_DEL
		'他ユーザからのデータ削除時の処理
			Call asErrorHTML(SQL_DATA_DEL)
			Exit Function
	End Select

	afGetData = True

End Function
%>

<%
Function afGetEigyoName()
'************************************************************************
'*  関数名　　: Function afGetEigyoName()
'*  版数　　　: 001
'*  機能概要　: 営業所名称を取得
'*  引数　　　: 無し
'*  戻り値　　: True:取得成功 / False:取得失敗orﾃﾞｰﾀ無し
'*  備考　　　:
'*  更新履歴　: 2010/11/18 Ver 001 版数を001とする  by 神田
'************************************************************************
Dim xSql
Dim xCnt

	afGetEigyoName = False
	
	'***** SQL文 *****
	xSql = ""
	xSql = xSql & " SELECT 営業所CD, 営業所略称"
	xSql = xSql & " FROM M_仕入先営業所"
	xSql = xSql & " WHERE 仕入先CD = " & Clng(Session("wk_ComCD"))
	xSql = xSql & " UNION SELECT 0, '設定なし'"
	xSql = xSql & " ORDER BY 営業所CD"
	'***** ﾃﾞｰﾀ取得 *****
	Select Case cfMkArraySearchData(xSql,xCnt,apstrEigyouTbl,True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetEigyoName(list.asp):" & err.Description, "Error","gmfh30")
			Call asErrorHTML(SQL_NG)
			Exit function
	End Select
	
	afGetEigyoName = True

End Function
%>

<%
Sub asEditListHtml()
'************************************************************************
'*  関数名　　: Sub asEditListHtml() 
'*  版数　　　: 001
'*  機能概要　: 検索ﾃﾞｰﾀ一覧表示HTML文
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/11/18 Ver 001 版数を001とする  by 神田
'************************************************************************
'HTML作成
Dim xNextBtn	'次へﾎﾞﾀﾝ制御用
Dim xBackBtn	'前へﾎﾞﾀﾝ制御用
Dim xBeforeCd	'一つ前の営業所CD

	'ページ判定処理
	Select Case apstrResultFlg
		Case BUTTON_NONE
		'初回検索時,残りデータ無しの処理
		
		Case BUTTON_BACK
		'最後のページのときの処理
			xNextBtn="disabled"
			xBackBtn=""
			
		Case BUTTON_BOTH
		'途中のページのときの処理
			xNextBtn=""
			xBackBtn=""
			
		Case BUTTON_NEXT
		'最初のページのときの処理
			xNextBtn=""
			xBackBtn="disabled"
	End Select%>

<body>

<%'■■ﾎﾞﾀﾝ表示■■	
If apstrResultFlg <> BUTTON_NONE Then%>
	<table width=100% align=center border=0 cellspacing=0 cellpadding=0>
		<tr>
			<td nowrap align=center height=27px valign=top>
				<input type="button" value="前のデータ" id=button1 name=button1 <%=xBackBtn%>
				onclick="frmChgPage.hidKensakuHoukou.value=2;frmChgPage.submit();">
			</td>
			<td nowrap align=center height=27px valign=top>
				<input type="button" value="次のデータ" id=button1 name=button1 <%=xNextBtn%>
				onclick="frmChgPage.hidKensakuHoukou.value=1;frmChgPage.submit();">
			</td>
		</tr>
	</table>
<%End If
	
'■■検索結果■■%>
	<table width="240px" align="center" border="1" cellspacing="1" cellpadding="2" bordercolor="<%=MASTER_TABLE_BORDERCOLOR%>" 
	 bordercolordark="<%=MASTER_TABLE_BORDERCOLORDARK%>" bordercolorlight="<%=MASTER_TABLE_BORDERCOLORLIGHT%>">
		<tr align="center">
			<td nowrap bgcolor=<%=MASTER_TABLE_TITLE%> height=15px>
				<font color=white>件数：</font>
				<font color=white><strong><%=aplngTotalData%></strong></font>
				<font color=white>
				件（<%=aplngRcdNum/CInt(apintHyoujiKensu)+1%> / <%=(aplngTotalData+CInt(apintHyoujiKensu)-1)\CInt(apintHyoujiKensu)%>ページ)</font>
			</td>
		</tr>
	</table>

	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table width="240px" height=20px align="center" border="1" cellspacing="1" cellpadding="1" bordercolor="<%=MASTER_TABLE_BORDERCOLOR%>" 
	 bordercolordark="<%=MASTER_TABLE_BORDERCOLORDARK%>" bordercolorlight="<%=MASTER_TABLE_BORDERCOLORLIGHT%>">
		<tr>
			<td width=50px height=15px align=center bgcolor="<%=MASTER_TABLE_TITLE%>">
				<font color=white>番号</font>
			</td>
			<td width=190px height=15px align=center bgcolor="<%=MASTER_TABLE_TITLE%>">
				<font color=white>ロケーション名</font>
			</td>
		</tr>
	<%xBeforeCd = ""
	For aplngCnt = 0 To Ubound(apstrTblData,2)
		'一つ前の営業所CDと異なる場合、営業所名称ﾀｲﾄﾙ表示
		If Clng(apstrTblData(0,aplngCnt)) <> xBeforeCd Then%>
		<tr bgcolor="<%=MASTER_TABLE_SUBFIELD%>">
			<td  colspan=2>
			<!--営業所名称-->
				<%=apstrTblData(1,aplngCnt)%>
			</td>
		</tr>
		<%End If%>	
		<tr bgcolor="<%=MASTER_TABLE_FIELD%>">
			<!--番号-->
			<td width=50px align=right>
				<a href="javascript:afDataSend(<%=apstrTblData(0,aplngCnt)%>,<%=apstrTblData(2,aplngCnt)%>);frmMeisai.submit();">
				<%=apstrTblData(2,aplngCnt)%></a>
			</td>
			<!--ﾛｹｰｼｮﾝ名-->
			<td width=190px>
				<a href="javascript:afDataSend(<%=apstrTblData(0,aplngCnt)%>,<%=apstrTblData(2,aplngCnt)%>);frmMeisai.submit();">
				<%=apstrTblData(3,aplngCnt)%></a>
			</td>
		</tr>
	<%xBeforeCd = Clng(apstrTblData(0,aplngCnt))
	Next%>
		<form action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai" onsubmit="return false">
			<input type="hidden" name="hidPhase" value="0">
			<input type="hidden" name="hidEigyouCd">
			<input type="hidden" name="hidLocatNo">
		</form>
	</table>	
	<form action="list.asp" method="post" name="frmChgPage" target="fraList">
		<input type="hidden" name="hidKensakuHoukou">
		<input type="hidden" name="hidRcdNumber"		value=<%=aplngRcdNum%>>
		<input type="hidden" name="selHyoujiKensuList"	value=<%=apintHyoujiKensu%>>
		<input type="hidden" name="txtFrom"				value=<%=aplngFrom%>>
		<input type="hidden" name="txtTo"				value=<%=aplngTo%>>
		<input type="hidden" name="txtSrchName"			value=<%=apstrSrchName%>>
	</form>
</body>
</html>
<%
End Sub
%>

<%
Sub asEditSearchHtml()
'************************************************************************
'*  関数名　　: Sub asEditSearchHtml() 
'*  版数　　　: 001
'*  機能概要　: 検索画面作成HTML文
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/11/18 Ver 001 版数を001とする  by 神田
'************************************************************************
%>

<body onload="document.frmSearch.txtFrom.focus();">
<center>
	<form action="list.asp" method="post" name="frmSearch" target="fraList">
		<input type="hidden" name="hidKensakuHoukou" value="0">
		<input type="hidden" name="hidRcdNumber" value="0">
		
		<table width="240px" height=20px align="center" border="1" cellspacing="1" cellpadding="2" bordercolor=<%=MASTER_TABLE_BORDERCOLOR%> 
		 bordercolordark=<%=MASTER_TABLE_BORDERCOLORDARK%> bordercolorlight=<%=MASTER_TABLE_BORDERCOLORLIGHT%>>
			<tr bgcolor=<%=MASTER_TABLE_TITLE%>>
				<td align="center">
					<font color=white>ロケーション検索</font>
				</td>
			</tr>
		</table>
		
		<table width="240px" height=20px border="1" cellspacing="1" cellpadding="2" bordercolor="<%=MASTER_TABLE_BORDERCOLOR%>" 
		 bordercolordark="<%=MASTER_TABLE_BORDERCOLORDARK%>" bordercolorlight="<%=MASTER_TABLE_BORDERCOLORLIGHT%>">
	<!--表示件数-->
		<tr>
			<td nowrap width="65px" bgcolor="<%=MASTER_TABLE_TITLE%>">
				<font color="white">表示件数</font>
			</td>
			<td nowrap bgcolor="<%=MASTER_TABLE_FIELD%>">
				<select size="1" id="HyoujiKensuList" name="selHyoujiKensuList" style="width:45px">
				<%For aplngCnt=5 To 25 Step 5
					If aplngCnt = Cint(apintHyoujiKensu) Then%>
					<option value="<%=aplngCnt%>" selected><%=aplngCnt%></option>
					<%Else%>
					<option value="<%=aplngCnt%>"><%=aplngCnt%></option>
					<%End If
				Next%>
				</select>件
			</td>
		</tr>
	<%If CStr(Session("Wk_BrcCd")) = "0" Then%>
	<!--営業所-->
		<tr>
			<td nowrap width="65px" bgcolor="<%=MASTER_TABLE_TITLE%>">
				<font color="white">営業所</font>
			</td>
			<td nowrap bgcolor="<%=MASTER_TABLE_FIELD%>">
			
				<select size="5" name="selEigyosho" style="width:100%" multiple="multiple">
				<%For aplngCnt = 0 To Ubound(apstrEigyouTbl,2)%>
					<option value="<%=apstrEigyouTbl(0,aplngCnt)%>"><%=apstrEigyouTbl(1,aplngCnt)%></option>
				<%Next%>
				</select>
			</td>
		</tr>
	<%End If%>
	<!--番号-->
		<tr>
			<td nowrap width=65px bgcolor="<%=MASTER_TABLE_TITLE%>">
				<font color=white>番号</font>
			</td>
			<td nowrap bgcolor="<%=MASTER_TABLE_FIELD%>">
				<input type="text" name="txtFrom" style="height: 22px; width: 63px" maxlength=4 style="text-align:right">
				～
				<input type="text" name="txtTo" style="height: 22px; width: 63px" maxlength=4 style="text-align:right">
			</td>
		</tr>
	<!--名称-->
		<tr>
			<td nowrap width=65px bgcolor="<%=MASTER_TABLE_TITLE%>">
				<font color=white >名称</font>
			</td>
			<td nowrap bgcolor="<%=MASTER_TABLE_FIELD%>">
				＊<input type="text" name="txtSrchName" style="height: 22px; width: 135px" maxlength="20">＊
			</td>
		</tr>
	</table>
	<P>
		<input type="button" value="検索" style="height: 25px; width: 70px"
		 onclick=" if (afChkSearch()){asSetCookie(frmSearch.selHyoujiKensuList.value);frmSearch.submit();}" id=button1 name=button1>
		<input type="reset" value="クリア" style="height: 25px; width: 70px" id=reset1 name=reset1>
		</form>
	</center>
</body>
</html>

<%
End Sub
%>

<%
Sub asErrorHTML(xErrCd)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: xErrCd:ｴﾗｰCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/11/18 Ver 001 版数を001とする  by 神田
'************************************************************************
Dim xErrMsg

	Select Case xErrCd
		Case SQL_DATA_NONE
			xErrMsg = "検索データはありませんでした。"
			
		Case SQL_DATA_DEL
			xErrMsg = "ユーザによりデータが削除されています。<br>検索をやり直してください。"
			
		Case SQL_NG
			xErrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください。"
		
		Case 99
			xErrMsg = "データベース接続に失敗しました。"
	End Select

'HTML作成
%>
<body>
	<center>
	<strong><font color="red"><%=xErrMsg%></font></strong>
	<p>
	<form action="list.asp" method="post" name="frmMeisai" target="fraList" >
		<input type="submit" value="検索画面に戻る" id="button1" name="subBack">
		<input type="hidden" name="selHyoujiKensuList" value="<%=apintHyoujiKensu%>">
	</form>
	</center>
</body>
</html>

<%
End Sub
%>