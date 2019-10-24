<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 取扱商品マスタの明細画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2010/08/09 Ver 001 版数を001とする  by 神田
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="vbscript_const.asp" -->
<!--#INCLUDE FILE="javascript.asp" -->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%=MASTER_STYLESHEET%>">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
<%
	call csFuncIsBlank
	call csFuncIsNumeric2
	call csFuncToHankaku
	call csFuncChkLength
	call csFuncChkSQL
	call csFuncChkZenkaku
	call csFuncIsNumeric
%>

//ﾍﾟｰｼﾞ番号切替処理
function asjMovePage(jNum,jKensu)
{
	frmMeisai.hidKensakuHoukou.value=1;
	frmMeisai.hidRcdNumber.value= jKensu * (jNum - 2);
	frmMeisai.submit();
}



-->
</script>
</head>

<%
'▼▼ﾌｨｰﾙﾄﾞ用変数▼▼

'○○各項目○○
Dim apintGyoshaCd		'業者CD
Dim apstrGShokuzaiCD	'業者食材ｺｰﾄﾞ
Dim apstrGShokuzaiNm	'業者食材名称
Dim apstrKikaku			'規格
Dim apstrToriFrom		'取扱開始日
Dim apstrToriTo			'取扱終了日
Dim apintSettei			'業者企業食材設定

'○○検索ﾃﾞｰﾀ用変数○○
Dim apstrResultFlg		'検索ﾃﾞｰﾀ結果ﾌﾗｸﾞ
Dim apintKensakuHoukou	'検索方向
Dim apstrKensu			'表示件数
Dim apintRcdNumber		'検索開始ﾚｺｰﾄﾞ位置
Dim aplngTotalData		'検索結果ﾚｺｰﾄﾞ数
Dim apstrTblData()		'結果格納配列

Dim apstrDate	'検索条件(取扱日)

'▲▲ﾌｨｰﾙﾄﾞ用変数▲▲


	'メイン
	call asMain
%>
</html>

<%	
Sub asMain()
'************************************************************************
'*  関数名　　: sub asMain()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2010/08/09 Ver 001 版数を001とする  by 神田
'************************************************************************

	'セッションチェック
	If Not cfSessionChk Then Exit Sub

	Call afGetData


End Sub
%>

<%
Function afGetData()
'************************************************************************
'*  関数名　　: Function afGetData()
'*  版数　　　: 001
'*  機能概要　: 検索条件より明細ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: True :ﾃﾞｰﾀ取得成功
'*			  : False:ﾃﾞｰﾀ取得失敗
'*  備考　　　:
'*  更新履歴　: 2010/08/09 Ver 001 版数を001とする  by 神田
'************************************************************************
	Dim xSql	'SQL文
	
	afGetData = False
	
	'■■ﾃﾞｰﾀｾｯﾄ■■
	'取扱日ｾｯﾄ
	If Request("hidSrchYear") <> "" Then
		apstrDate =	Request("hidSrchYear") & "/" & _
				Right("00" & Request("hidSrchMonth"),2) & "/" & _
				Right("00" & Request("hidSrchDay"),2)
	Else
		apstrDate = ""
	End If

	If Request("hidSrchDate") <> "" Then
		apstrDate = Request("hidSrchDate")
	End If
	
	apintKensakuHoukou	= Request("hidKensakuHoukou")	'検索方向
	apstrKensu			= Request("hidSrchKensu")		'表示件数
	apintRcdNumber		= Request("hidRcdNumber")		'検索開始ﾚｺｰﾄﾞ位置
	
	
	'■■SQL文■■
	xSql = ""
	
	'●●業者企業食材設定が"設定済分"OR"未設定分"がされた場合●●
	If Cstr(Request("hidSrchSettei")) <> "0" Then
		xSql = xSql & " SELECT M_食材.業者食材CD,"
		xSql = xSql & "        M_食材.業者食材名称,"
		xSql = xSql & "        M_食材.規格,"
		xSql = xSql & "        M_食材.取扱開始日,"
		xSql = xSql & "        M_食材.取扱終了日,"
		xSql = xSql & "        M_食材.業者企業食材設定"
		xSql = xSql & " FROM("
	End If
	
	'▽▽共通SQL文▽▽
	xSql = xSql & " SELECT DISTINCT"
	xSql = xSql & "        M_業者食材.業者食材CD,"
	xSql = xSql & "        M_業者食材.業者食材名称,"
	xSql = xSql & "        M_業者食材.規格,"
	xSql = xSql & "        M_業者食材.取扱開始日,"
	xSql = xSql & "        M_業者食材.取扱終了日,"
	xSql = xSql & "        CASE WHEN M_業者企業食材.食材ID IS NULL THEN 0"
	xSql = xSql & "        ELSE 1 END AS 業者企業食材設定"
	xSql = xSql & " FROM M_業者食材"
	xSql = xSql & " LEFT JOIN M_業者企業食材"
	xSql = xSql & " ON  M_業者食材.業者CD = M_業者企業食材.業者CD"
	xSql = xSql & " AND M_業者食材.業者食材CD = M_業者企業食材.業者食材CD"
	xSql = xSql & " WHERE M_業者食材.業者CD = " & Clng(Request("hidGyoshaCd"))
	
	'業者食材ｺｰﾄﾞ(From)が入力された場合
	If Cstr(Request("hidSrchShokuCdFrom")) <> "" Then
		xSql = xSql & " AND M_業者食材.業者食材CD >= '" & Cstr(Request("hidSrchShokuCdFrom")) & "'"
	End If
	
	'業者食材ｺｰﾄﾞ(To)が入力された場合
	If Cstr(Request("hidSrchShokuCdTo")) <> "" Then
		xSql = xSql & " AND M_業者食材.業者食材CD <= '" & Cstr(Request("hidSrchShokuCdTo")) & "'"
	End If
	
	'業者食材名称が入力された場合
	If Cstr(Request("hidSrchShokuNm")) <> "" Then
		xSql = xSql & " AND M_業者食材.業者食材名称 LIKE '%" & Cstr(Request("hidSrchShokuNm")) & "%'"
	End If
	
	'取扱日が入力された場合
	If apstrDate <> "" Then
		xSql = xSql & " AND M_業者食材.取扱開始日 <= '" & apstrDate & "'"
		xSql = xSql & " AND M_業者食材.取扱終了日 >= '" & apstrDate & "'"
	End If
	'△△共通SQL文△△
	
	'●●業者企業食材設定が"設定済分"OR"未設定分"が選択された場合●●
	Select Case Cstr(Request("hidSrchSettei"))
	
	Case "1"	'設定済分
		xSql = xSql & ") AS M_食材"
		xSql = xSql & " WHERE M_食材.業者企業食材設定 = 1"
		xSql = xSql & " ORDER BY M_食材.業者食材CD"
		
	Case "2"	'未設定分
		xSql = xSql & ") AS M_食材"
		xSql = xSql & " WHERE M_食材.業者企業食材設定 = 0"
		xSql = xSql & " ORDER BY M_食材.業者食材CD"
	
	Case ""		'選択されていない場合
		xSql = xSql & " ORDER BY M_業者食材.業者食材CD"
			
	End Select
	

	'■■検索データの取得■■
					'cfMkSearchTbl(SQL文、検索方向、表示件数、検索開始ﾚｺｰﾄﾞ位置、検索結果ﾚｺｰﾄﾞ数、結果格納配列、ﾃﾞｰﾀﾍﾞｰｽ接続解除）
	apstrResultFlg = cfMkSearchTbl(xSql,apintKensakuHoukou,apstrKensu,apintRcdNumber,aplngTotalData,apstrTblData,True)
	
	Select Case apstrResultFlg
	Case SQL_DATA_NONE,SQL_DATA_DEL	'データ無し処理	
		Call csDisplayMsg(SQL_DATA_NONE,"","")
		Exit Function
		
	Case SQL_NG			'エラー時
		Call csDisplayMsg(SQL_NG,"","")
		Exit Function
		
	Case Else			'HTML文作成
		Call asEditHTML
	End Select
	
	afGetData = True

End Function
%>


<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/08/09 Ver 001 版数を001とする  by 神田
'************************************************************************
	Dim xIdx		'ｶｳﾝﾀ
	Dim xButtonBack	'前へﾎﾞﾀﾝ
	Dim xButtonNext	'次へﾎﾞﾀﾝ


	'■■改ページボタン表示判別■■
	Select Case apstrResultFlg
	Case BUTTON_NONE
	'ボタン無し
		xButtonBack="&nbsp;"
		xButtonNext="&nbsp;"
	Case BUTTON_NEXT
	'次へボタン
		xButtonBack="&nbsp;"
		xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='frmMeisai.hidKensakuHoukou.value=1;frmMeisai.hidPhase.value=1;frmMeisai.submit();'>"
	Case BUTTON_BACK
	'前へボタン
		xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='frmMeisai.hidKensakuHoukou.value=2;frmMeisai.hidPhase.value=1;frmMeisai.submit();'>"
		xButtonNext="&nbsp;"
	Case BUTTON_BOTH
	'両ボタン
		xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='frmMeisai.hidKensakuHoukou.value=2;frmMeisai.hidPhase.value=1;frmMeisai.submit();'>"
		xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='frmMeisai.hidKensakuHoukou.value=1;frmMeisai.hidPhase.value=1;frmMeisai.submit();'>"
	End Select

	
	'■■HTML作成■■%>
<body>
<center>
	<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
	<div id="Layer_Top" style="position:absolute; width:1015px; z-index:2; top: 5px; left: 0px;">
	
	<!--件数ﾎﾞﾀﾝ部-->
	<table WIDTH="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<tr>
			<td NOWRAP align="center" valign="top">
			</td>
			<!--ボタン表示-->
			<td width="50%" align="center">
				<table align="center" border="0" cellPadding="0" cellSpacing="0" width="100%">
					<tr height="21px">
						<td NOWRAP align="right" width="50%">
							<%=xButtonBack%>
						</td>
						<td NOWRAP width="250px">
							<table align="center" border="1" cellPadding="0" cellSpacing="0" width="100%">
								<tr height="21px">
									<td NOWRAP bgcolor="<%=MASTER_TABLE_TITLE %>" align="center" width="100%" border="1">
										<font color="white">件数：</font>
										<font color="white"><strong><%=aplngTotalData%></strong></font>
										<font color="white">件（</font>
										<select name="selPage" style="WIDTH: 45px" onchange="asjMovePage(frmMeisai.selPage.value,<%=apstrKensu%>);">
										<%For xIdx=1 To (Clng(aplngTotalData)+Clng(apstrKensu)-1)\Clng(apstrKensu)%>
											<%If xIdx = Clng(apintRcdNumber)/Clng(apstrKensu)+1 Then%>
												<option value="<%=xIdx%>" selected><%=xIdx%></option>
											<%Else%>
												<option value="<%=xIdx%>"><%=xIdx%></option>
											<%End If%>
										<%Next%></select>
										<font color="white"> / <%=(Clng(aplngTotalData)+Clng(apstrKensu)-1)\Clng(apstrKensu)%>ページ）</font>
									</td>
								</tr>
							</table>
						</td>
						<td NOWRAP align="left" width="50%">
							<%=xButtonNext%>
						</td>
					</tr>
				</table>
			</td>
		</tr>
	</table>
	
	<!--ﾃﾞｰﾀ部-->
	<table align="center" border="1" cellspacing="1" cellpadding="1" width="970px"
		 bordercolor="<%=MASTER_TABLE_BORDERCOLOR%>" bordercolordark="<%=MASTER_TABLE_BORDERCOLORDARK%>" bordercolorlight="<%=MASTER_TABLE_BORDERCOLORLIGHT%>">
		<!--見出し部-->
		<tr bgcolor="<%=MASTER_TABLE_TITLE%>" height="20px">
			<td nowrap width="15%" height="14px" align="center" bgcolor="<%=MASTER_TABLE_TITLE%>">
				<font color="white">業者食材ｺｰﾄﾞ</font>
			</td>
			<td nowrap width="25%" height="14px" align="center" bgcolor="<%=MASTER_TABLE_TITLE%>">
				<font color="white">業者食材名称</font>
			</td>
			<td nowrap width="25%" height="14px" align="center" bgcolor="<%=MASTER_TABLE_TITLE%>">
				<font color="white">規格</font>
			</td>
			<td nowrap width="10%" height="14px" align="center" bgcolor="<%=MASTER_TABLE_TITLE%>">
				<font color="white">取扱開始日</font>
			</td>
			<td nowrap width="10%" height="14px" align="center" bgcolor="<%=MASTER_TABLE_TITLE%>">
				<font color="white">取扱終了日</font>
			</td>
			<td nowrap width="15%" height="14px" align="center" bgcolor="<%=MASTER_TABLE_TITLE%>">
				<font color=white>業者企業食材設定</font>
			</td>
		</tr>
		<!--明細部-->
		<%For xIdx =0 To Ubound(apstrTblData,2)%>
		<tr bgcolor="<%=MASTER_TABLE_FIELD%>" height="20px">
			<!--業者食材コード-->
			<td nowrap width="15%" height="14px" align="left">
				<a href="javascript:csjCloseSubwin_Input();asjOpenSubWindow('default_input.asp','<%=Session("wk_ComCD")%>','<%=apstrTblData(0,xIdx)%>','<%=G_CON_KOSHIN%>');">
				<%=apstrTblData(0,xIdx)%>
				</a>
				&nbsp			
				<input type="hidden" name="hidSyokuzaiCd" value="<%'=apstrTblData(2,xIdx)%>">
			</td>
			<!--業者食材名称-->
			<td nowrap width="25%" height="14px" align="left">
				<a href="javascript:csjCloseSubwin_Input();asjOpenSubWindow('default_input.asp','<%=Session("wk_ComCD")%>','<%=apstrTblData(0,xIdx)%>','<%=G_CON_KOSHIN%>');">
				<%=apstrTblData(1,xIdx)%>
				</a>
				&nbsp
				<input type="hidden" name="hidSyokuzaiCd" value="<%'=apstrTblData(2,xIdx)%>">
			</td>
			<!--規格-->
			<td nowrap width="25%" height="14px" align="left"><%=apstrTblData(2,xIdx)%>&nbsp
				<input type="hidden" name="hidSyokuzaiCd" value="<%'=apstrTblData(2,xIdx)%>">
			</td>
			<!--取扱開始日-->
			<td nowrap width="10%" height="14px" align="right"><%=apstrTblData(3,xIdx)%>&nbsp
				<input type="hidden" name="hidSyokuzaiCd" value="<%'=apstrTblData(2,xIdx)%>">
			</td>
			<!--取扱終了日-->
			<td nowrap width="10%" height="14px" align="right">
				<%If apstrTblData(4,xIdx) <> "9999/99/99" Then%>
					<%=apstrTblData(4,xIdx)%>
				<%End If%>
				&nbsp
				<input type="hidden" name="hidSyokuzaiCd" value="<%'=apstrTblData(2,xIdx)%>">
			</td>
			<!--業者企業食材設定-->
			<td nowrap width="15%" height="14px" align="center">
				<a href="javascript:csjCloseSubwin_Input();asjOpenSubWindow('../gmfh20/default.asp','<%=Session("wk_ComCD")%>','<%=apstrTblData(0,xIdx)%>','');">
				<%If apstrTblData(5,xIdx) = 0 Then%>
					無
				<%Else%>
					有
				<%End If%>
				</a>
				&nbsp
				<input type="hidden" name="hidSyokuzaiCd" value="<%'=apstrTblData(2,xIdx)%>">
			</td>
		</tr>
		<%Next%>
	</table>
		
	<!--hidden項目-->
	<input type="hidden" name="hidSrchKensu"	value="<%=apstrKensu%>">			<!--表示件数-->
	<input type="hidden" name="hidKensakuHoukou">									<!--検索方向-->
	<input type="hidden" name="hidRcdNumber"	value="<%=apintRcdNumber%>">		<!--開始ﾚｺｰﾄﾞ位置-->
	<input type="hidden" name="hidPhase">
	<!--検索条件-->
	<input type="hidden" name="hidSrchSettei"		value="<%=Cstr(Request("hidSrchSettei"))%>">		<!--業者企業食材設定-->
	<input type="hidden" name="hidSrchShokuCdFrom"	value="<%=Cstr(Request("hidSrchShokuCdFrom"))%>">	<!--業者食材ｺｰﾄﾞFrom-->
	<input type="hidden" name="hidSrchShokuCdTo"	value="<%=Cstr(Request("hidSrchShokuCdTo"))%>">		<!--業者食材ｺｰﾄﾞTo-->
	<input type="hidden" name="hidSrchShokuNm"		value="<%=Cstr(Request("hidSrchShokuNm"))%>">		<!--業者食材名称-->
	<input type="hidden" name="hidSrchDate"			value="<%=apstrDate%>">								<!--取扱日-->
	<input type="hidden" name="hidGyoshaCd"			value="<%=Clng(Request("hidGyoshaCd"))%>">			<!--業者CD-->
	
	</div>
	</form>
</center>
</body>

<%
End Sub
%>
