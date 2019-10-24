<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : kakunin.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 確認画面を表示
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
//-->
</script>
<%
	 
	'メイン
	Call asMain


Sub asMain()

	'セッションチェック
	If Not cfSessionChk() Then Exit Sub

	'データベース接続
	If Not cfConnectDatabase() then
		Call asErrorHTML("99")
		Exit Sub
	End If
	
	Select Case Request("hidPhase")
		Case 7
		'登録
			If Not afTourokuChk("Touroku") Then Exit Sub
		Case 8
		'更新
			If Not afTourokuChk("Koushin") Then Exit Sub
		Case 9
		'削除
			If Not afTourokuChk("Delete") Then Exit Sub
	End Select

	'HTML表示
	Call asEdithtml
	

End sub
%>

<%
Sub asEdithtml()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 登録確認のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/11/18 Ver 001 版数を001とする  by 神田
'************************************************************************					
Dim xKakuninMsg
Dim xPhase
Dim xBtnName

	'項目設定
	Select Case Request("hidPhase")
		Case 7
		'登録
			xKakuninMsg = "以下の内容で登録しますか？"
			xPhase = 3
			xBtnName = "登録"
		Case 8
		'更新
			xKakuninMsg = "以下の内容で更新しますか？"
			xPhase = 1
			xBtnName = "更新"
		Case 9
		'削除
			xKakuninMsg = "以下の内容を削除しますか？"
			xPhase = 1
			xBtnName = "削除"
	End Select%>
	
<body>
<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
	<table border=0 cellspacing=0 cellpadding=0 align=center height=100% width=100%>
	<tr align=center>
		<td nowrap align=center>		
			<p><center>
			<font color=red><%=xKakuninMsg%></font>
			</center>
			<input type="hidden" name="hidPhase" value="<%=xPhase%>">
<%'*****確認ﾃﾞｰﾀ************************************************************************************%>
			<table width="400px" align="center" border="1" cellspacing="0" cellpadding="0" bordercolor="<%=MASTER_TABLE_BORDERCOLOR%>" 
			 bordercolordark="<%=MASTER_TABLE_BORDERCOLORDARK%>" bordercolorlight="<%=MASTER_TABLE_BORDERCOLORLIGHT%>">	
				<tr>
					<td width=120px bgcolor="<%=MASTER_TABLE_TITLE%>">
						<font color=white>営業所名</font>
					</td>
					<td nowrap height=26px bgcolor="<%=MASTER_TABLE_FIELD%>">
						<label><%=Request("hidEigyoName")%></label>
						<input type="hidden" name="hidEigyouCd" value="<%=Request("hidEigyouCd")%>">
						<input type="hidden" name="hidEigyoName" value="<%=Request("hidEigyoName")%>">
					</td>
				</tr>
				<tr>
				    <td width=120px bgcolor="<%=MASTER_TABLE_TITLE%>">
						<font color=white>ロケーション番号</font>
					</td>
				    <td nowrap height=26px bgcolor="<%=MASTER_TABLE_FIELD%>">
						&nbsp;<label><%=Request("hidLocatNo")%></label>
						<input type="hidden" name="hidLocatNo" value="<%=Request("hidLocatNo")%>">
					</td>
				</tr>
				<tr>
				    <td width=120px bgcolor="<%=MASTER_TABLE_TITLE%>">
						<font color=white>ロケーション名称</font>
					</td>
				    <td nowrap height=26px bgcolor="<%=MASTER_TABLE_FIELD%>">
						&nbsp;<label><%=Request("hidLocatName")%></label>
						<input type="hidden" name="hidLocatName" value="<%=Request("hidLocatName")%>">
					</td>
				</tr>
				<tr>
				    <td width=120px bgcolor="<%=MASTER_TABLE_TITLE%>">
						<font color=white>表示順</font>
					</td>
				    <td nowrap height=26px bgcolor="<%=MASTER_TABLE_FIELD%>">
						&nbsp;<label><%=Request("hidHyoujiJun")%></label>
						<input type="hidden" name="hidHyoujiJun" value="<%=Request("hidHyoujiJun")%>">
					</td>
				</tr>
			</table>
			<p>
			<table align=center border=0 cellpadding=0 cellspacing=2 width="340px">
				<tr>
					<td align=center>
						<input type="button" value="<%=xBtnName%>" style="height:25px; width:110px" id=button1 name=button1
						 onclick= "frmKoushin.hidPhase.value=<%=Request("hidPhase")%>;frmKoushin.submit();">
					</td>
					<td align=center>
						<input type="submit" value="戻る" style="height:25px; width:110px" id=button2 name=button2>
					</td>
				</tr>
			</table>
<%'*************************************************************************************************%>			
		</td>
	</tr>
</table>
</form>
</body>
</html>

<%
End Sub
%>

<%
Function afTourokuChk(xMode)
'************************************************************************
'*  関数名　　: Function afTourokuChk()
'*  版数　　　: 001
'*  機能概要　: ﾃﾞｰﾀ存在ﾁｪｯｸ
'*  引数　　　: xMode:ﾓｰﾄﾞ(登録or更新or削除)
'*  戻り値　　: True:ﾁｪｯｸ成功 / False:ﾁｪｯｸ失敗
'*  備考　　　: ﾃﾞｰﾀﾍﾞｰｽは接続解除する
'*  更新履歴　: 2010/11/18 Ver 001 版数を001とする  by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()

	afTourokuChk = False
	
	'***** SQL文 *****
	xSql = ""
	xSql = xSql & " SELECT 仕入先CD"
	xSql = xSql & " FROM M_ﾛｹｰｼｮﾝ"
	xSql = xSql & " WHERE 仕入先CD =" & Clng(Session("wk_ComCD")) 
	xSql = xSql & " AND   営業所CD =" & Request("hidEigyouCd")
	xSql = xSql & " AND   棚番 =" & Request("hidLocatNo")
	'***** 検索データの取得 *****
	Select Case cfMkArraySearchData(xSql,xCnt,xData,True)
		Case SQL_NG
		'エラー時の処理
			Call csOutputLogTxt(err.number, "afTourokuChk(kakunin.asp):" & err.Description, "Error","gmfh30")
			Call asErrorHTML(SQL_NG)
			Exit Function
		
		Case SQL_DATA_NONE
		'データ無し処理
			If xMode <> "Touroku" Then
			'登録以外時はｴﾗｰ
				Call asErrorHTML(xMode)
				Exit Function
			End If

		Case SQL_DATA_DEL
		'他ユーザからのデータ削除時の処理
			If xMode <> "Touroku" Then
			'登録以外時はｴﾗｰ
				Call asErrorHTML(xMode)
				Exit Function
			End If
			
		Case SQL_SUCCESS
		'データ有り
			If xMode = "Touroku" Then
			'登録時はｴﾗｰ
				Call asErrorHTML(xMode)
				Exit Function
			End If
	End Select
	
	afTourokuChk = True
	

End Function
%>

<%
Sub asErrorHTML(xErrCd)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラー時のHTML文作成
'*  引数　　　: xErrCd:ｴﾗｰCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/11/18 Ver 001 版数を001とする  by 神田
'************************************************************************
Dim xErrMsg
Dim xPhase

	Select Case Cstr(xErrCd)
	
		Case Cstr("Touroku")
		'登録
			xErrMsg = "ロケーション番号「" & Request("hidLocatNo") & "」はすでに登録済みです"
			xPhase  = 3
		
		Case Cstr("Koushin")
		'更新
			xErrMsg = "ロケーション番号「" & Request("hidLocatNo") & "」は、他のユーザにより<br>すでにデータが削除されています"
		
		Case Cstr("Delete")
		'削除
			xErrMsg = "ロケーション番号「" & Request("hidLocatNo") & "」は、他のユーザにより<br>すでにデータが削除されています"
			
		Case Cstr(SQL_NG)
			xErrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください。"
		
		Case "99"
			xErrMsg = "データベース接続に失敗しました。"
			
	End Select
	
'HTML作成
%>
<body>
	<table border=0 cellspacing=0 cellpadding=0 align=center height=100% width=100%>
		<tr align=center>
			<td nowrap align=center>
				<center>
				<font color=red><strong><%=xErrMsg%></strong></font>
				<p>
			<%If xPhase <> "" Then%>
				<form action="meisai.asp" method="post" target="_self" name="frmBackMeisai">
					<input type="hidden" name="hidPhase"		value="<%=xPhase%>">
					<input type="hidden" name="hidEigyouCd"		value="<%=Request("hidEigyouCd")%>">
					<input type="hidden" name="hidEigyoName"	value="<%=Request("hidEigyoName")%>">
					<input type="hidden" name="hidLocatNo"		value="<%=Request("hidLocatNo")%>">
					<input type="hidden" name="hidLocatName"	value="<%=Request("hidLocatName")%>">
					<input type="hidden" name="hidHyoujiJun"	value="<%=Request("hidHyoujiJun")%>">
					<input type="submit" value="戻る" style="height: 25px; width: 110px" id=reset1 name=reset1>
				</form>
			<%End If%>
				</center>
			</td>
		</tr>
	</table>
</body>
</html>

<%
End Sub
%>