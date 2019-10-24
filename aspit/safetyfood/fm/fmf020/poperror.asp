<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp" -->
<%
'************************************************************************
'*  ファイル名　  : poperror.asp
'*  版数　　　　　: 001
'*  機能概要　　　: エラー項目ﾎﾟｯﾌﾟｱｯﾌﾟｳｨﾝﾄﾞｳを表示
'*  備考　　　　　: 
'*  更新履歴　    : 2008/12/18  新規作成  by 土井 
'*				  : 2010/01/11 Rev 10.01.04 警告ﾒｯｾｰｼﾞ出力対応 by 池松   
'*				  : 2010/06/29 Rev 10.6.29 食の安心改善対応（一時保存、複写機能他） by M.Iiduka
'************************************************************************

	'主処理
	Call asMain
%>

<%
Sub asMain

	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'項目名表示
	Call asEditHTML()
	
End Sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 画面表示
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/04 Rev 8.11.04 新規作成  by 土井
'*            : 2010/01/11 Rev 10.01.04 警告ﾒｯｾｰｼﾞ出力対応 by 池松   
'*			  : 2010/06/29 Rev 10.6.29 食の安心改善対応（一時保存、複写機能他） by M.Iiduka
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xMsg
	Dim xTemp
	Dim xTitleMsg
	Dim apstrErr()
	Dim apstrWarn()
	Dim xblnFlgErr
	Dim xblnFlgWarn
	
	xblnFlgErr = False
	xblnFlgWarn = False
	
	'SQL生成
	xSql = ""
	xSql = xSql & "SELECT DISTINCT"
	xSql = xSql & "       CASE WM_FDB商品情報登録ｴﾗｰ.ﾏｽﾀ区分"
	xSql = xSql & "            WHEN 0 THEN '商品情報'"
	xSql = xSql & "            WHEN 1 THEN 'ITF情報'"
	xSql = xSql & "            WHEN 2 THEN '内訳情報'"
	xSql = xSql & "            WHEN 3 THEN '画像情報'"
	xSql = xSql & "            ELSE ''"
	xSql = xSql & "        END AS ﾏｽﾀ区分名"
	xSql = xSql & "     , IsNull(M_FDBﾏｽﾀｶﾃｺﾞﾘｰ管理.ｶﾃｺﾞﾘｰ名称, '') AS ｶﾃｺﾞﾘｰ名称"
	xSql = xSql & "     , WM_FDB商品情報登録ｴﾗｰ.項目名"
	xSql = xSql & "     , WM_FDB商品情報登録ｴﾗｰ.エラー内容"
	xSql = xSql & "     , WM_FDB商品情報登録ｴﾗｰ.ﾏｽﾀ区分"
	xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.ｶﾃｺﾞﾘｰCD"
	xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.表示順"
	xSql = xSql & "  FROM WM_FDB商品情報登録ｴﾗｰ"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_FDBﾏｽﾀ項目名管理"
	xSql = xSql & "    ON WM_FDB商品情報登録ｴﾗｰ.ﾏｽﾀ区分 = M_FDBﾏｽﾀ項目名管理.ﾏｽﾀ識別CD"
	xSql = xSql & "   AND WM_FDB商品情報登録ｴﾗｰ.項目名  = M_FDBﾏｽﾀ項目名管理.項目名"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_FDBﾏｽﾀｶﾃｺﾞﾘｰ管理"
	xSql = xSql & "    ON M_FDBﾏｽﾀ項目名管理.ﾏｽﾀ識別CD = M_FDBﾏｽﾀｶﾃｺﾞﾘｰ管理.ﾏｽﾀ識別CD"
	xSql = xSql & "   AND M_FDBﾏｽﾀ項目名管理.ｶﾃｺﾞﾘｰCD  = M_FDBﾏｽﾀｶﾃｺﾞﾘｰ管理.ｶﾃｺﾞﾘｰCD"
	xSql = xSql & " WHERE WM_FDB商品情報登録ｴﾗｰ.SESSIONID = '" & Session.SessionID & "' "
	xSql = xSql & "   AND WM_FDB商品情報登録ｴﾗｰ.作成日時  = '" & Request("hidWkTime") & "'"
	xSql = xSql & "   AND WM_FDB商品情報登録ｴﾗｰ.警告ﾌﾗｸﾞ  = __REPLACE__" '←警告ﾌﾗｸﾞの抽出条件値は後で設定
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       M_FDBﾏｽﾀ項目名管理.ｶﾃｺﾞﾘｰCD"
	xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.表示順"
	
	'エラー情報取得
	Select Case cfMkArraySearchData(Replace(xSql, "__REPLACE__", "0"), xTemp, apstrErr, True)
		Case SQL_SUCCESS  'データ有り
			xblnFlgErr = True
	End Select
	
	'警告情報の取得
	Select Case cfMkArraySearchData(Replace(xSql, "__REPLACE__", "1"), xTemp, apstrWarn, True)
		Case SQL_SUCCESS
			xblnFlgWarn = True
	End Select
	
	'表示ﾒｯｾｰｼﾞの設定
	If xblnFlgErr Then
		xTitleMsg = "登録エラー"
		xMsg = "&nbsp;&nbsp;以下の箇所の入力に不備がありました。<br>&nbsp;&nbsp;修正を行って再度「登録実行」ボタンを押してください。"
	ElseIf xblnFlgWarn Then
		xTitleMsg = "警告"
		xMsg = "&nbsp;&nbsp;登録は成功しましたが、以下の警告があります。<br>&nbsp;&nbsp;ご確認ください。"
	End If

%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title><%=xTitleMsg%></title>
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
</head>
<script language="JavaScript">
<!--
//親画面遷移処理
function afPageMove(xMasterKbn,xCategry)
{
	var apIndex
	
	//■■■リスト部セット■■■■■■■■■■■■■■■■■■■■■■■■■
	//マスタ区分
	opener.parent.fraList.document.frmList.selectID.value = xMasterKbn;
	opener.parent.fraList.document.frmList.hidSelectID.value = xMasterKbn;
	opener.parent.fraList.document.frmList.hidBeforeSelectID.value = xMasterKbn;
	
	opener.parent.fraList.document.frmList.submit();
	
	//■■■明細部セット■■■■■■■■■■■■■■■■■■■■■■■■■■
	if(opener.parent.fraMeisai.document.frmMeisai.hidMastCtgryId.value!=3){//画像情報以外
		if(opener.parent.fraMeisai.document.frmMeisai.hidMastCtgryId.value!=1){//ITF以外
			opener.parent.fraMeisai.document.frmMeisai.makerCd.value = opener.parent.fraMeisai.document.frmMeisai.input2.value;
			opener.parent.fraMeisai.document.frmMeisai.makerPrvCd.value = opener.parent.fraMeisai.document.frmMeisai.input3.value;
			opener.parent.fraMeisai.document.frmMeisai.cmGoodsCd.value = opener.parent.fraMeisai.document.frmMeisai.input4.value;
			opener.parent.fraMeisai.document.frmMeisai.wkMakerCd.value = opener.parent.fraMeisai.document.frmMeisai.input2.value;
			opener.parent.fraMeisai.document.frmMeisai.wkMakerPrvCd.value = opener.parent.fraMeisai.document.frmMeisai.input3.value;
			opener.parent.fraMeisai.document.frmMeisai.wkCmGoodsCd.value = opener.parent.fraMeisai.document.frmMeisai.input4.value;
		}else{//ITF
			opener.parent.fraMeisai.document.frmMeisai.makerCd.value = opener.parent.fraMeisai.document.frmMeisai.input3.value;
			opener.parent.fraMeisai.document.frmMeisai.makerPrvCd.value = opener.parent.fraMeisai.document.frmMeisai.input4.value;
			opener.parent.fraMeisai.document.frmMeisai.cmGoodsCd.value = opener.parent.fraMeisai.document.frmMeisai.input5.value;
			opener.parent.fraMeisai.document.frmMeisai.wkMakerCd.value = opener.parent.fraMeisai.document.frmMeisai.input3.value;
			opener.parent.fraMeisai.document.frmMeisai.wkMakerPrvCd.value = opener.parent.fraMeisai.document.frmMeisai.input4.value;
			opener.parent.fraMeisai.document.frmMeisai.wkCmGoodsCd.value = opener.parent.fraMeisai.document.frmMeisai.input5.value;
		}
	}
	//マスタ区分
	opener.parent.fraMeisai.document.frmMeisai.hidMastCtgryId.value = xMasterKbn;
	//項目名
	opener.parent.fraMeisai.document.frmMeisai.hidCtgryId.value = xCategry;
	
	opener.parent.fraMeisai.document.frmMeisai.hidPhase.value = 1;
	opener.parent.fraMeisai.document.frmMeisai.hidHyojiFlg.value = 1;

	opener.parent.fraMeisai.document.frmMeisai.submit();
	
}
-->
</script>
<body>
<form name="frmError" action="poperror.asp" method="post" target="_self">
	<table  width="100%" >
	<tr>
		<td>
			<font class="font03"><% = xMsg %></font>
		</td>
	</tr>
	</table>
	<table width="100%" bordercolor="black" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1">
	<tr>
		<td class="tdHead" width="15%">
			<font class="font01">&nbsp;&nbsp;マスタ区分</font>
		</td>
		<td class="tdHead" width="15%">
			<font class="font01">&nbsp;&nbsp;カテゴリー名</font>
		</td>
		<td class="tdHead" width="25%">
			<font class="font01">&nbsp;&nbsp;項目名</font>
		</td>
		<td class="tdHead" width="45%">
			<font class="font01">&nbsp;&nbsp;エラー内容</font>
		</td>
	</tr>
<%If xblnFlgErr Then%>
	<%For xIdx = 0 to UBound(apstrErr, 2) %>
	<tr>
		<td class="tdData">&nbsp;&nbsp;<%= apstrErr(0, xIdx)%></td>
		<td class="tdData">&nbsp;&nbsp;<a class="tdData" href="javascript:afPageMove(<%= apstrErr(4, xIdx)%>,<%= apstrErr(5, xIdx)%>);">
		<%= apstrErr(1, xIdx)%></a></td>
		<td class="tdData">&nbsp;&nbsp;<%= apstrErr(2, xIdx)%></td>
		<td class="tdData">&nbsp;&nbsp;<%= apstrErr(3, xIdx)%></td>
	</tr>
	<%Next%>
<%ElseIf xblnFlgWarn Then%>
	<%For xIdx = 0 to ubound(apstrWarn, 2) %>
	<tr>
		<td class="tdData">&nbsp;&nbsp;<%= apstrWarn(0, xIdx)%></td>
		<td class="tdData">&nbsp;&nbsp;<a class="tdData" href="javascript:afPageMove(<%= apstrWarn(4, xIdx)%>,<%= apstrWarn(5, xIdx)%>);">
		<%= apstrWarn(1, xIdx)%></a></td>
		<td class="tdData">&nbsp;&nbsp;<%= apstrWarn(2, xIdx)%></td>
		<td class="tdData">&nbsp;&nbsp;<%= apstrWarn(3, xIdx)%></td>
	</tr>
	<%Next%>
<%End If%>
	</table>
	<br>
	<table  width="90%"  ALIGN="center" height="50">
	<tr align="center">
		<td width="50%">
			<input type="button" name="btnClose" value="閉じる" onclick="top.window.close();" style="width:110px;">
		</td>
	</tr>
	</table>
	<input type="hidden" name="hidPhase">
</form>
</body>
</html>
<%End Sub%>
