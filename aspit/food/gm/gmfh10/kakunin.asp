<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : kakunin.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 取扱商品マスタのデータ更新を確認
'*  備考　　　　　:
'*  更新履歴　	  : 2010/08/09 Ver 001 版数を001とする  by 神田
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="vbscript_const.asp" -->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%=Master_StyleSheet%>">
<title>取扱商品マスタ</title>
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
</head>

<%
'▼▼ﾌｨｰﾙﾄﾞ用変数▼▼

'○○ﾌｪｰｽﾞ変数○○
Dim apintPhase_Toroku	'登録・更新・削除ﾎﾞﾀﾝ押下時のPhase
Dim apintPhase_Return	'戻るﾎﾞﾀﾝ押下時のPhase
Dim apstrButtonname		'フォームボタン名(value)
Dim apstrMsg			'ﾎﾞﾀﾝ下のﾒｯｾｰｼﾞ

'○○単位ﾃﾞｰﾀ変数○○
Dim apstrTaniData()		'単位検索結果データ
Dim aplntTaniCnt		'単位検索データ総数
Dim apintResultFlg		'検索結果フラグ

Dim apstrGSM			'エラーメッセージ
Dim apintFDBKbn

Dim apstrToriFrom		'取扱開始日	
Dim apstrToriTo			'取扱終了日

Dim apintDltCnt			'削除ﾃﾞｰﾀ関連付件数

'▲▲ﾌｨｰﾙﾄﾞ用変数▲▲
	

	'メイン
	Call asMain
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

	'取扱開始日をｾｯﾄ
	apstrToriFrom	= cfFormatDate(Right("0000" & Request("selToriFromYear"),4),Request("selToriFromMonth"),Request("selToriFromDay"))	
	
	'取扱終了日をｾｯﾄ
	If Request("selToriToYear") <> "" Then
		apstrToriTo		= cfFormatDate(Right("0000" & Request("selToriToYear"),4),Request("selToriToMonth"),Request("selToriToDay"))	
	Else
		apstrToriTo		= "9999/99/99"
	End If


	'====処理ﾎﾞﾀﾝ名・ﾎﾞﾀﾝ押下時Phaseｾｯﾄ====
	Select Case Cint(Request("hidPhase"))
	
	'削除
	Case G_CON_DELETE
		
		'削除の可・不可ﾁｪｯｸ
		If cfChkDltEnable(Request("hidGyoshaCd"),Request("txtGSyokuzaiCd")) = False Then Exit Sub
		
		'削除ﾃﾞｰﾀ関連付け件数取得
		If afCntDltData() = False Then Exit Sub
		
		'値ｾｯﾄ
		apstrButtonname = "削除"
		apintPhase_Toroku = G_CON_DELETE
		apintPhase_Return = G_CON_UPCANCEL			
		apstrMsg = "以下の内容を削除しますか？"
		'関連件数がある場合
		If apintDltCnt > 0 Then		
			apstrMsg = apstrMsg & "<br>業者企業食材に" & apintDltCnt & "件の関連付けが設定されています。"
		End If
		
	'登録
	Case G_CON_SHINKI,G_CON_TCANCEL,G_CON_FUKUSHA
	
		'データチェック
		If Not afTourokuChk() Then Exit Sub	

		'値ｾｯﾄ
		apstrButtonname = "登録"
		apintPhase_Toroku = G_CON_TOROKU
		apintPhase_Return = G_CON_TCANCEL
		apstrMsg = "以下の内容を登録しますか？"
	
	'更新
	Case G_CON_KOSHIN,G_CON_UPCANCEL
	
		'値ｾｯﾄ
		apstrButtonname = "更新"
		apintPhase_Toroku = G_CON_UPDATE
		apintPhase_Return = G_CON_UPCANCEL
		apstrMsg = "以下の内容で更新しますか？"
		
	End Select
%>

<%'■■html■■%>	
<body>
	<table BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%>
		<tr align=center>
			<td NOWRAP align=center>
				<form action="meisai_toriatsukai.asp" method="post" name="frmKoushin" target="_self">
				<p>
				<%Call asEdithtml%>	
				</form>
			</td>
		</tr>
	</table>
</body>

<%
End sub
%>


<%
Function afTourokuChk()
'************************************************************************
'*  関数名　　: Function afTourokuChk()
'*  版数　　　: 001
'*  機能概要　: データ登録時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True :成功
'*			  : False:失敗
'*  備考　　　:
'*  更新履歴　: 2010/08/09 Ver 001 版数を001とする  by 神田
'************************************************************************
	
	Dim xResult
	Dim xSql
	Dim xCnt
	Dim xData()
	Dim xMsg
	
	afTourokuChk = False
	
	'■■ﾃﾞｰﾀの重複ﾁｪｯｸ■■
	xSql = ""
	xSql = xSql &" SELECT 業者CD,業者食材CD"
	xSql = xSql &" FROM   M_業者食材"
	xSql = xSql &" WHERE  業者CD =" & Request("hidGyoshaCd")
	xSql = xSql &" AND    業者食材CD = '" & Request("txtGSyokuzaiCd") & "'"

	'検索ﾃﾞｰﾀの取得
	xResult = cfMkArraySearchData(xSql,xCnt,xData,True)
	
	Select Case xResult
	Case SQL_SUCCESS	'ﾃﾞｰﾀ有(ﾃﾞｰﾀ重複)処理
		xMsg = "業者コード「" & Request("hidGyoshaCd") & "」・<br>" & _
				"業者食材コード「" & Request("txtGSyokuzaiCd") & "」は、すでに登録済みです"
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
				<tr align="center">
					<td NOWRAP align="center">
						<center>
						<font color="red"><strong><%=xMsg%></strong></font>
							<p>
							<form action="meisai_toriatsukai.asp" method="post" target="_self" id=form1 name="frmMeisai_tori">
							
								<%'hidden項目%>
								<input type="hidden" name="hidPhase" value="<%=Request("hidPhase")%>" >		<%'ﾌｪｰｽﾞ%>
								<%Call asHiddenToMeisai%>
											    
								<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id=btnReturn name=btnReturn>
							</form>
						</center>
					</td>
				</tr>
			</table>
		</body>	
		<%
		Exit Function
		
	Case SQL_NG 		'ｴﾗｰ時
		Call csDisplayMsg(SQL_NG,"","")
		Exit Function
		
	End Select
	
	afTourokuChk = True

End Function
%>


<%
Sub asEdithtml()
'************************************************************************
'*  関数名　　: Sub asEdithtml() 
'*  版数　　　: 001
'*  機能概要　: データ確認時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/08/09 Ver 001 版数を001とする  by 神田
'************************************************************************

	Dim Idx
	Dim apstrWork

	
	'■■単価単位ﾃﾞｰﾀ取得■■
	If cfGetTani(aplntTaniCnt,apstrTaniData) = False Then
		Exit Sub
	End If
	
	'■■HTML作成■■
	%>
	
	<%'ﾎﾞﾀﾝ部%>
	<table align=center border=0 cellPadding=0 cellSpacing=2 width="340px">
		<tr>
			<td align=center>
				<input type="button" value="<%=apstrButtonname%>" style="HEIGHT: 25px; WIDTH: 110px"
				 onclick= "frmKoushin.hidPhase.value=<%=apintPhase_Toroku%>;frmKoushin.submit();" id=btnToroku_1 name=btnToroku_1>
			</td>
			<td align=center>
				<input type="button" value="戻る" style="HEIGHT: 25px; WIDTH: 110px"
				 onclick= "frmKoushin.hidPhase.value=<%=apintPhase_Return%>;frmKoushin.submit();" id=btnReturn_1 name=btnReturn_1>
			</td>
		</tr>
	</table>
	<center><font color=red><%=apstrMsg%></font></center>

	<%'明細部%>
	<table WIDTH="500px"  ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<%=MASTER_TABLE_BORDERCOLOR%> 
	 bordercolordark=<%=MASTER_TABLE_BORDERCOLORDARK%> bordercolorlight=<%=MASTER_TABLE_BORDERCOLORLIGHT%>>
	
	<!--業者食材ｺｰﾄﾞ-->
	<tr>
		<td width="120px" height="24px" bgcolor="<%=MASTER_TABLE_TITLE%>">
			<font color="white">業者食材コード</font>
		</td>
		<td height="24px" noWrap bgcolor="<%=MASTER_TABLE_FIELD%>">&nbsp;<LABEL><%=Request("txtGSyokuzaiCd")%></LABEL>
		</td>   
	</tr>

	<!--JANｺｰﾄﾞ-->
	<tr>
		<td width="120px" height="24px" bgcolor="<%=MASTER_TABLE_TITLE%>">
			<font color="white">JANコード</font>
		</td>
		<td height="24px" noWrap bgcolor="<%=MASTER_TABLE_FIELD%>">&nbsp;<LABEL><%=Request("txtJanCd")%></LABEL>
		</td>  
	</tr>

	<!--業者食材名称-->
	<tr>
		<td width="120px" height="24px" bgcolor="<%=MASTER_TABLE_TITLE%>">
			<font color="white">業者食材名称</font>
		</td>
		<td height="24px" noWrap bgcolor="<%=MASTER_TABLE_FIELD%>">&nbsp;<LABEL><%=Request("txtGSyokuzaiNm")%></LABEL>
		</td>   
	</tr>

	<!--業者食材カナ名称-->
	<tr>
		<td width="120px" height="24px" bgcolor="<%=MASTER_TABLE_TITLE%>">
			<font color="white">業者食材カナ名称</font>
		</td>
		<td height="24px" noWrap bgcolor="<%=MASTER_TABLE_FIELD%>">&nbsp;<LABEL><%=Request("txtGSyokuzaiNmk")%></LABEL>
		</td>
		</tr>

	<!--規格-->
	<tr>
		<td width="120px" height="24px" bgcolor="<%=MASTER_TABLE_TITLE%>">
			<font color="white">規格</font>
		</td>
		<td height="24px" noWrap bgcolor="<%=MASTER_TABLE_FIELD%>">&nbsp;<LABEL><%=Request("txtKikaku")%></LABEL>
		</td>   
	</tr>
	
	<!--規格カナ名称-->
	<tr>
		<td width="120px" height="24px" bgcolor="<%=MASTER_TABLE_TITLE%>">
			<font color="white">規格カナ名称</font>
		</td>
		<td height="24px" noWrap bgcolor="<%=MASTER_TABLE_FIELD%>">&nbsp;<LABEL><%=Request("txtKikakuKana")%></LABEL>
		</td>   
	</tr>

	<!--取扱開始日-->
	<tr>
		<td width="120px" height="24px" bgcolor="<%=MASTER_TABLE_TITLE%>">
			<font color="white">取扱開始日</font>
		</td>
	<%	If  apstrToriFrom = "9999/99/99" Then 
			apstrWork = "　"
		Else
			apstrWork = apstrToriFrom
		End If%>
		<td height="24px" noWrap bgcolor="<%=MASTER_TABLE_FIELD%>">&nbsp;<LABEL><%=apstrWork%></LABEL>
		</td>
	</tr>

	<!--取扱終了日-->
	<tr>
		<td width="120px" height="24px" bgcolor="<%=MASTER_TABLE_TITLE%>">
			<font color="white">取扱終了日</font>
		</td>
	<%	If  apstrToriTo = "9999/99/99" Then 
			apstrWork = "　"
		Else
			apstrWork = apstrToriTo
		End If	%>
		<td height="24px" noWrap bgcolor="<%=MASTER_TABLE_FIELD%>">&nbsp;<LABEL><%=apstrWork%></LABEL>
		</td>
	</tr>
	
	<!--単価単位-->
	<tr>
		<td width="120px" height="24px" bgcolor="<%=MASTER_TABLE_TITLE%>">
			<font color="white">単価単位</font>
		</td>
		<td height="24px" noWrap bgcolor="<%=MASTER_TABLE_FIELD%>">&nbsp;
		<%Idx = 0%>
		<%Do until Idx > ubound(apstrTaniData,2)%>
			<%If Clng(apstrTaniData(0,Idx)) = Clng(Request("selTanTani")) Then%>
				<LABEL><%=apstrTaniData(1,Idx)%></LABEL>
			<%End If%> 
			<%Idx = Idx + 1%>
		<%Loop%>
		</td>   
	</tr>
	
	<!--発注単位-->
	<tr>
		<td width="120px" height="24px" bgcolor="<%=MASTER_TABLE_TITLE%>">
			<font color="white">発注単位</font>
		</td>
		<td height="24px" noWrap bgcolor="<%=MASTER_TABLE_FIELD%>">&nbsp;
		<%Idx = 0%>
		<%Do until Idx > ubound(apstrTaniData,2)%>
			<%If Clng(apstrTaniData(0,Idx)) = Clng(Request("selHacyuTani")) Then%>
				<LABEL><%=apstrTaniData(1,Idx)%></LABEL>
		<%End If%>
		<%Idx = Idx + 1%>
		<%Loop%>
		</td>   
	</tr>
	
	<!--発注入数-->
	<tr>
		<td width="120px" height="24px" bgcolor="<%=MASTER_TABLE_TITLE%>">
			<font color="white">発注入数</font>
		</td>
		<td height="24px" noWrap bgcolor="<%=MASTER_TABLE_FIELD%>">&nbsp;<LABEL><%=FormatNumber(Request("txtHacyuIri"),3,-1,0,-1)%></LABEL>
		</td>   
	</tr>

	<!--消費税区分-->
	<tr>
		<td width="120px" height="24px" bgcolor="<%=MASTER_TABLE_TITLE%>">
			<font color="white">消費税区分</font>
		</td>
		<td height="24px" noWrap bgcolor="<%=MASTER_TABLE_FIELD%>">&nbsp;
		<%Select Case Request("selSZeiKbn")%>
			<%Case "0"%>
				<LABEL>外税</LABEL>
			<%Case "1"%>
				<LABEL>内税</LABEL>
			<%Case "2"%>
				<LABEL>非課税</LABEL>
		<%End Select%>
		</td>   
	</tr>
	
	<!--発注区分-->
	<tr>
		<td width="120px" height="24px" bgcolor="<%=MASTER_TABLE_TITLE%>">
			<font color="white">発注区分</font>
		</td>
		<td height="24px" noWrap bgcolor="<%=MASTER_TABLE_FIELD%>">&nbsp;
		<%Select Case Request("selHacchuKbn")%>
			<%Case "0"%>
				<LABEL>通常</LABEL>
			<%Case "1"%>
				<LABEL>二次店発注</LABEL>
		<%End Select%>
		</td> 
	</tr>
	
	<!--物流区分-->
	<tr>
		<td width="120px" height="24px" bgcolor="<%=MASTER_TABLE_TITLE%>">
			<font color="white">物流区分</font>
		</td>
		<td height="24px" noWrap bgcolor="<%=MASTER_TABLE_FIELD%>">&nbsp;
		<%Select Case Request("selButuKbn")%>
			<%Case "0"%>
				<LABEL>直送</LABEL>
			<%Case "1"%>
				<LABEL>一括物流</LABEL>
			<%Case "2"%>
				<LABEL>共同配送</LABEL>
		<%End Select%>
		</td> 
	</tr>
	
	<!--諸口区分-->
	<tr>
		<td width="120px" height="24px" bgcolor="<%=MASTER_TABLE_TITLE%>">
			<font color="white">諸口区分</font>
		</td>
		<td height="24px" noWrap bgcolor="<%=MASTER_TABLE_FIELD%>">&nbsp;
		<%Select Case Request("selSyokutiKbn")%>
			<%Case "0"%>
				<LABEL></LABEL>
			<%Case "1"%>
				<LABEL>諸口</LABEL>
		<%End Select%>
		</td> 
	</tr> 

	<!--仕入価格-->
	<tr>
		<td width="120px" height="24px" bgcolor="<%=MASTER_TABLE_TITLE%>">
			<font color="white">仕入価格</font>
		</td>
		<td height="24px" noWrap bgcolor="<%=MASTER_TABLE_FIELD%>">&nbsp;<LABEL><%=FormatNumber(Request("txtShiire"),3,-1,0,-1)%></LABEL>
		</td>   
	</tr>	
	
	<!--売価-->
	<tr>
		<td width="120px" height="24px" bgcolor="<%=MASTER_TABLE_TITLE%>">
			<font color="white">売価</font>
		</td>
		<td height="24px" noWrap bgcolor="<%=MASTER_TABLE_FIELD%>">&nbsp;<LABEL><%=FormatNumber(Request("txtBaika"),3,-1,0,-1)%></LABEL>
		</td>   
	</tr>		
	
	
<%'FDB区分のﾁｪｯｸ%>
<%If Trim(Request("hidFDBKbn")) = "1" Then%>

	<!--商品情報管理区分-->
	<tr>
		<td width="120px" height="24px" bgcolor="<%=MASTER_TABLE_TITLE%>">
			<font color="white">商品情報管理区分</font>
		</td>
		<td height="24px" noWrap bgcolor="<%=MASTER_TABLE_FIELD%>">&nbsp;
		<%If Request("rdoShohinkbn") = 0 Then%>
			<LABEL>対象</LABEL>
		<%Else%>
			<LABEL>対象外</LABEL>
		<%End If%>
		</td>
	</tr>

	<!--関連商品情報-->
	<tr>
		<td width="120px" height="24px" bgcolor="<%=MASTER_TABLE_TITLE%>">
			<font color="white">関連商品情報</font>
		</td>
		<td height="24px" noWrap bgcolor="<%=MASTER_TABLE_FIELD%>">&nbsp;<LABEL><%=Request("txtShohinName")%>				
		</td>
	</tr>
<%End If%>	
	<p>
	
	<%'ﾎﾞﾀﾝ部%>
	<table align=center border=0 cellPadding=0 cellSpacing=2 width="340px">
	<tr>
		<td align=center>
			<input type="button" value="<%=apstrButtonname%>" style="HEIGHT: 25px; WIDTH: 110px"
			 onclick= "frmKoushin.hidPhase.value=<%=apintPhase_Toroku%>;frmKoushin.submit();" id=btnToroku_2 name=btnToroku_2>
		</td>
		<td align=center>
			<input type="button" value="戻る" style="HEIGHT: 25px; WIDTH: 110px"
			 onclick= "frmKoushin.hidPhase.value=<%=apintPhase_Return%>;frmKoushin.submit();" id=btnReturn_2 name=btnReturn_2>
		</td>
			
		<%'hidden項目設定%>
		<input type="hidden" name="hidPhase">		<%'ﾌｪｰｽﾞ%>
		<%Call asHiddenToMeisai%>
	</table>		

<%
End sub
%>

<%
Sub asHiddenToMeisai()
'************************************************************************
'*  関数名　　: Sub asHiddenToMeisai() 
'*  版数　　　: 001
'*  機能概要　: meisai_toriatsukaiへのhidden項目設定
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: hidPhaseは含まれてない
'*  更新履歴　: 2010/08/09 Ver 001 版数を001とする  by 神田
'************************************************************************
%>
	<%'基本情報の受け渡し%>
	<input type="hidden" name="hidID"			value="<%=Request("hidID")%>" >				<%'%>
	<input type="hidden" name="hidGyoshaCd"		value="<%=Request("hidGyoshaCd")%>">		<%'業者CD%>

	<%'項目情報の受け渡し%>
	<input type="hidden" name="hidGSyokuzaiCd"	value="<%=Request("txtGSyokuzaiCd")%>">		<%'業者食材ｺｰﾄﾞ%>
	<input type="hidden" name="hidJanCd"		value="<%=Request("txtJanCd")%>">			<%'JANｺｰﾄﾞ%>
	<input type="hidden" name="hidGSyokuzaiNm"	value="<%=Request("txtGSyokuzaiNm")%>">		<%'業者食材名称%>
	<input type="hidden" name="hidGSyokuzaiKana"value="<%=Request("txtGSyokuzaiNmk")%>">	<%'業者食材カナ名称%>
	<input type="hidden" name="hidKikaku"		value="<%=Request("txtKikaku")%>">			<%'規格%>
	<input type="hidden" name="hidKikakuKana"	value="<%=Request("txtKikakuKana")%>">		<%'規格カナ名称%>
	<input type="hidden" name="hidToriFrom"		value="<%=apstrToriFrom%>">					<%'取扱開始日%>
	<input type="hidden" name="hidToriTo"		value="<%=apstrToriTo%>">					<%'取扱終了日%>
	<input type="hidden" name="hidTanTani"		value="<%=Request("selTanTani")%>">			<%'単価単位%>
	<input type="hidden" name="hidHacyuTani"	value="<%=Request("selHacyuTani")%>">		<%'発注単位%>
	<input type="hidden" name="hidHacyuIri"		value="<%=Request("txtHacyuIri")%>">		<%'発注入数%>
	<input type="hidden" name="hidSZeiKbn"		value="<%=Request("selSZeiKbn")%>">			<%'消費税区分%>
	<input type="hidden" name="hidHacchuKbn"	value="<%=Request("selHacchuKbn")%>">		<%'発注区分%>
	<input type="hidden" name="hidButuKbn"		value="<%=Request("selButuKbn")%>">			<%'物流区分%>
	<input type="hidden" name="hidSyokutiKbn"	value="<%=Request("selSyokutiKbn")%>">		<%'諸口区分%>
	<input type="hidden" name="hidShiire"		value="<%=Request("txtShiire")%>">			<%'仕入価格%>
	<input type="hidden" name="hidBaika"		value="<%=Request("txtBaika")%>">			<%'売価%>
	<input type="hidden" name="hidShohinkbn"	value="<%=Request("rdoShohinkbn")%>">		<%'商品情報管理区分%>
	<input type="hidden" name="hidShohinName"	value="<%=Request("txtShohinName")%>">		<%'関連商品情報(FDB商品名)%>
				
	<%'商品情報の受け渡し%>
	<input type="hidden" name="hidMakerCd"		value="<%=Request("hidMakerCd")%>">			<%'ﾒｰｶｰｺｰﾄﾞ%>
	<input type="hidden" name="hidMakerPCd"		value="<%=Request("hidMakerPCd")%>">		<%'ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ%>
	<input type="hidden" name="hidCoShohin"		value="<%=Request("hidCoShohin")%>">		<%'共通商品ｺｰﾄﾞ%>
	<input type="hidden" name="hidFDBFLG"		value="<%=Request("hidFDBFLG")%>">			<%'FDBFLG%>
	<input type="hidden" name="hidITFCode"		value="<%=Request("hidITFCode")%>">			<%'ITFｺｰﾄﾞ%>
<%
End Sub
%>


<%
Function afCntDltData()
'************************************************************************
'*  関数名　　: Function afCntDltData()
'*  版数　　　: 001
'*  機能概要　: 削除ﾃﾞｰﾀ関連付の件数取得
'*  引数　　　: 無し
'*  戻り値　　: True :取得成功
'*			  : False:取得失敗
'*  備考　　　:
'*  更新履歴　: 2010/08/09 Ver 001 版数を001とする  by 神田
'************************************************************************

	Dim xSql	'SQL文
	Dim xResult	'検索結果
	Dim xData()	'検索ﾃﾞｰﾀ

	afCntDltData = False

	'■■'SQL文■■
	xSql = ""
	xSql = xSql & " SELECT 食材ID"
	xSql = xSql & " FROM M_業者企業食材"
	xSql = xSql & " WHERE M_業者企業食材.業者CD =" & Request("hidGyoshaCd")
	xSql = xSql & " AND M_業者企業食材.業者食材CD = '" & Request("txtGSyokuzaiCd") & "'"
	
	'検索データの取得
	xResult = cfMkArraySearchData(xSql,apintDltCnt,xData,True)
		
	If xResult = SQL_NG Then	'ｴﾗｰ時
		Call csDisplayMsg(SQL_NG,"","")
		Exit Function
	End If
	
	afCntDltData = True
	
End Function
%>

<%
Sub asDisplayMsg(xMsgCd,xRtnBtn)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: xMsgCd  :ﾒｯｾｰｼﾞCD
'*			  : xRtnBtn :戻るﾎﾞﾀﾝ(1:表示)・(2:非表示)
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/08/09 Ver 001 版数を001とする  by 神田
'************************************************************************

Dim xMsg	'表示ﾒｯｾｰｼﾞ文

	Select Case xMsgCd
	
	Case 1				'ﾃﾞｰﾀ重複処理
		xMsg = "業者コード「" & Request("hidGyoshaCd") & "」・<br>" & _
				"業者食材コード「" & Request("txtGSyokuzaiCd") & "」は、すでに登録済みです"
	
	Case SQL_DATA_NONE	'ﾃﾞｰﾀ無し
		xMsg = "検索データはありませんでした。"
	
	Case SQL_NG			'ｴﾗｰ
		xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	
	Case SQL_SUCCESS	'関連食材表示
		xMsg = "企業食材マスタが関連付けられているため削除できません。"
			
	End Select
	%>

	<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
					<center>
					<font color="red"><strong><%=xMsg%></strong></font>
						<p>
						<form action="meisai_toriatsukai.asp" method="post" target="_self" id=form1 name="frmMeisai_tori">
						
							<%'hidden項目%>
							<input type="hidden" name="hidPhase" value="<%=Request("hidPhase")%>" >		<%'ﾌｪｰｽﾞ%>
							<%Call asHiddenToMeisai%>
										    
							<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id=btnReturn name=btnReturn>
						</form>
					</center>
				</td>
			</tr>
		</table>
	</body>

<%
End Sub
%>