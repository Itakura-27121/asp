<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名      : kakunin.asp
'*  版数            : 001
'*  機能概要        : メーカーマスタのデータ更新を確認
'*  備考            :
'*  更新履歴        : 2009/04/15 Ver 001 版数を001とする  by 田中
'*  更新履歴        : 2011/05/18 Rev 11.05.18 申請項目追加 by 佐藤
'*					: 2024/01/5 Rev 24.01.5 V2A9-98 食の安心情報サービス　リニューアル（s-1162） by 中間
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</head>

<SCRIPT Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</SCRIPT>

<%
	Dim agstrButtonNM			'フォームボタン名(value)
	'Dim agstrButtonNM			'フォームボタン名(value)
	
	'メイン
	call asMain
	
Sub asMain()

	Dim apintPhase	'フェーズ
	Dim apstrMsg	'メッセージ
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	select case Request("hidPhase")
	case 7
	'削除
		if not afSakujoChk then exit sub
		apintPhase = 1
		apstrMsg = "以下の内容を削除しますか？"
		agstrButtonNM = "削除"
	case 8
	'新規登録
		'データチェック
		if not afTourokuChk then exit sub
		apintPhase = 3
		apstrMsg = "以下の内容を登録しますか？"
		agstrButtonNM = "登録"
	case 9
	'更新
		'データチェック
		if not afKoushinChk then exit sub
		apintPhase = 1
		apstrMsg = "以下の内容で更新しますか？"
		agstrButtonNM = "更新"
	End select
%>
<body>
	<table border="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center">
			<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
			<p>
			<center><strong><font color="red"><%=apstrMsg%></font></strong></center>
			<input type="hidden" name="hidPhase" value="<%=apintPhase%>">
			<input type="hidden" name="hidAspitMakerCd" value="<%=Request("hidAspitMakerCd")%>">
			<input type="hidden" name="hidMakerNm_S" value="<%=Request("hidMakerNm_S")%>">
			<input type="hidden" name="hidMakerKana_S" value="<%=Request("hidMakerKana_S")%>">
			<input type="hidden" name="hidMakerRyaku_S" value="<%=Request("hidMakerRyaku_S")%>">
			<input type="hidden" name="hidMakerRyakuKana_S" value="<%=Request("hidMakerRyakuKana_S")%>">
			<input type="hidden" name="hidHanei" value="<%=Request("hidHanei")%>">
			<input type="hidden" name="hidID_K" value="<%=Request("hidID_K")%>">
			
<%
	call asEditHTML
%>
			
			</form>
		</td>
	</tr>
	</table>
</body>
</html>

<%
End sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名      : Sub asEditHTML()
'*  版数        : 001
'*  機能概要    : 検索データ無し時のHTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2009/04/15 Ver 001 版数を001とする  by 田中
'*  更新履歴    : 2011/05/18 Rev 11.05.18 緊急連絡先項目追加 by 佐藤
'*              : 2024/02/07 Rev 24.2.7   V2A9-965 食の安心情報サービス　メーカー無償化に伴うASPIT利用開始時の規約表示機能（s-1292） by 森口
'************************************************************************

	'HTML作成
	%>
	<table width="520px" align="center" border="1" CELLSPACING="1" CELLPADDING="1"
	 bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>"
	 bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>"
	 bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<colgroup width="180px" bgcolor="<% = MASTER_TABLE_TITLE %>"></colgroup>
	<colgroup bgcolor="<% = MASTER_TABLE_FIELD %>"></colgroup>
	<tr height="27px">
		<td nowrap><font color="white">ログインコード</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("txtAspitMakerCd") %></label>
			<input type="hidden" name=txtAspitMakerCd value="<% = Request("txtAspitMakerCd") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">メーカーコード区分</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("hidMakerCdKbnNm") %></label>
			<input type="hidden" name="selMakerCdKbnList" value="<% = Request("selMakerCdKbnList") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">メーカーコード</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("txtMakerCd") %></label>
			<input type="hidden" name=txtMakerCd value="<% = Request("txtMakerCd") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">メーカー名称</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("txtMakerNm") %></label>
			<input type="hidden" name=txtMakerNm value="<% = Request("txtMakerNm") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">メーカーカナ名称</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("txtMakerKana") %></label>
			<input type="hidden" name="txtMakerKana" value="<% = Request("txtMakerKana") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">メーカー略称</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("txtMakerRyaku") %></label>
			<input type="hidden" name="txtMakerRyaku" value="<% = Request("txtMakerRyaku") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">メーカー略称ｶﾅ名称</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("txtMakerRyakuKana") %></label>
			<input type="hidden" name="txtMakerRyakuKana" value="<% = Request("txtMakerRyakuKana") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">代表者名</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("txtDaihyoNm") %></label>
			<input type="hidden" name="txtDaihyoNm" value="<% = Request("txtDaihyoNm") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">所在地郵便番号</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("txtPostNo") %></label>
			<input type="hidden" name="txtPostNo" value="<% = Request("txtPostNo") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">所在地１</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("txtAddress1Nm") %></label>
			<input type="hidden" name="txtAddress1Nm" value="<% = Request("txtAddress1Nm") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">所在地２</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("txtAddress2Nm") %></label>
			<input type="hidden" name="txtAddress2Nm" value="<% = Request("txtAddress2Nm") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">電話番号</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("txtTelNo") %></label>
			<input type="hidden" name="txtTelNo" value="<% = Request("txtTelNo") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">FAX番号</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("txtFaxNo") %></label>
			<input type="hidden" name="txtFaxNo" value="<% = Request("txtFaxNo")%>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">ASP担当窓口</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("txtAspTantou") %></label>
			<input type="hidden" name="txtAspTantou" value="<% = Request("txtAspTantou") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">ASP担当窓口連絡先</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("txtAspRenrakusaki") %></label>
			<input type="hidden" name="txtAspRenrakusaki" value="<% = Request("txtAspRenrakusaki") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("txtAspMail") %></label>
			<input type="hidden" name="txtAspMail" value="<% = Request("txtAspMail") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">ASP担当窓口副窓口</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("txtAspSubTantou") %></label>
			<input type="hidden" name="txtAspSubTantou" value="<% = Request("txtAspSubTantou") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">ASP担当窓口副窓口連絡先</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("txtAspSubRenrakusaki") %></label>
			<input type="hidden" name="txtAspSubRenrakusaki" value="<% = Request("txtAspSubRenrakusaki") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">ASP担当窓口副窓口ﾒｰﾙｱﾄﾞﾚｽ</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("txtAspSubMail") %></label>
			<input type="hidden" name="txtAspSubMail" value="<% = Request("txtAspSubMail") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">FDB使用区分</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("hidFdbUseKbnNm") %></label>
			<input type="hidden" name="selFdbUseKbnList" value="<% = Request("selFdbUseKbnList") %>">
		</td>
	</tr>
    <tr height="27px">
		<td nowrap><font color="white">利用規約ページ表示区分</font></td>
		<td nowrap>
            <% select case Request("radRiyoKiyakuKubun")
                case 0	%>
                    &nbsp;<label>表示しない</label>
                <% case 1 %>
                    &nbsp;<label>表示する</label>
                <% case 2 %>
                    &nbsp;<label>表示する　※同意済</label>
		    <% end select %>
            &nbsp;<label></label>
		<input type="hidden" name="radRiyoKiyakuKubun" value="<% = Request("radRiyoKiyakuKubun") %>"></td>
	</tr>  
	<tr height="27px" align="center">
		<td nowrap colspan = 2><font color="white">緊急連絡先</font></td>
	</tr>	
	<tr height="27px">
		<td nowrap><font color="white">【緊急】FAX</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("txtFaxNo_K") %></label>
			<input type="hidden" name="txtFaxNo_K" value="<% = Request("txtFaxNo_K") %>">
		</td>
	</tr>	
	<tr height="27px">
		<td nowrap><font color="white">【緊急】担当窓口</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("txtTantou_K") %></label>
			<input type="hidden" name="txtTantou_K" value="<% = Request("txtTantou_K") %>">
		</td>
	</tr>
	<tr height="27px">
		<td nowrap><font color="white">【緊急】電話番号</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("txtTelNo_K") %></label>
			<input type="hidden" name="txtTelNo_K" value="<% = Request("txtTelNo_K") %>">
		</td>
	</tr>		
	<tr height="27px">
		<td nowrap><font color="white">【緊急】ﾒｰﾙｱﾄﾞﾚｽ</font></td>
		<td nowrap>
			&nbsp;<label><% = Request("txtMail_K") %></label>
			<input type="hidden" name="txtMail_K" value="<% = Request("txtMail_K") %>">
		</td>
	</tr>		
	
	</table>
		<table width="520px" align="center" border="0" CELLSPACING="1" CELLPADDING="1">
		<tr height="27px">
			<td nowrap colspan = 2>
			<%	if agstrButtonNM <> "削除" then %>
				<%	if Request("chkOshirase") = "1" then %>
	
						<font color="red">ASPITからのお知らせを自動登録する</font>
				<%	else %>
						<font color="red">ASPITからのお知らせを自動登録しない</font>
				<%	end if %>
			<%	end if %>
			<input type="hidden" name="chkOshirase" value="<% = Request("chkOshirase") %>">
			</td>
		</tr>						
		</table>	
	<p>
	<table align="center" border="0" CELLPADDING="0" CELLSPACING="2" width="340px">
		<td align=center>
			<input type="button" value="<% = agstrButtonNM %>" style="HEIGHT: 25px; WIDTH: 100px"
			 onclick= "frmKoushin.hidPhase.value=<% = Request("hidPhase") %>;frmKoushin.submit();" id="button1" name="button1">
		</td>
		<td align=center>
			<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 100px" id="button2" name="button2">
		</td>
	</table>
<%
End sub
%>

<%
function afTourokuChk()
'************************************************************************
'*  関数名      : Sub afTourokuChk()
'*  版数        : 001
'*  機能概要    : データ登録時のチェック
'*  引数        : 無し
'*  戻り値      : True 成功, False 失敗
'*  備考        :
'*  更新履歴    : 2009/04/15 Ver 001 版数を001とする  by 田中
'*  更新履歴    : 2011/05/18 Rev 11.05.18 緊急連絡先項目追加 by 佐藤
'*				: 2024/01/5 Rev 24.01.5 V2A9-98 食の安心情報サービス　リニューアル（s-1162） by 中間
'************************************************************************
	Dim strErrMsg
	
	afTourokuChk = false
	
	if not(cfConnectDatabase) then
		call asErrorHTML
		exit function
	end if
	'データ重複チェック
	xStr ="select ASPITﾒｰｶｰCD from M_ﾒｰｶｰ"
	xStr = xStr & " where ASPITﾒｰｶｰCD = " & Request("txtAspitMakerCd") 
	
	objRS.Open xStr,objConn
	
	if objRS.EOF = false then
		if clng(objRS("ASPITﾒｰｶｰCD")) = clng(Request("txtAspitMakerCd")) then
			strErrMsg = "ログインコード「" & Request("txtAspitMakerCd") & "」はすでに登録済みです"
		end if
%>
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center">
		<center>
		<font color="red"><strong><% = strErrMsg %></strong></font>
		<p>
		<form action="meisai.asp" method="post" target="fraMeisai" id="form1" name="frmJuhuku">
			<input type="hidden" name="hidPhase" value="3">
			<input type="hidden" name="txtAspitMakerCd" value="<% = Request("txtAspitMakerCd") %>">
			<input type="hidden" name="selMakerCdKbnList" value="<% = Request("selMakerCdKbnList") %>">
			<input type="hidden" name="txtMakerCd" value="<% = Request("txtMakerCd") %>">
			<input type="hidden" name="txtMakerNm" value="<% = Request("txtMakerNm") %>">
			<input type="hidden" name="txtMakerKana" value="<% = Request("txtMakerKana") %>">
			<input type="hidden" name="txtMakerRyaku" value="<% = Request("txtMakerRyaku") %>">
			<input type="hidden" name="txtMakerRyakuKana" value="<% = Request("txtMakerRyakuKana") %>">
			<input type="hidden" name="txtDaihyoNm" value="<% = Request("txtDaihyoNm") %>">
			<input type="hidden" name="txtPostNo" value="<% = Request("txtPostNo") %>">
			<input type="hidden" name="txtAddress1Nm" value="<% = Request("txtAddress1Nm") %>">
			<input type="hidden" name="txtAddress2Nm" value="<% = Request("txtAddress2Nm") %>">
			<input type="hidden" name="txtTelNo" value="<% = Request("txtTelNo") %>">
			<input type="hidden" name="txtFaxNo" value="<% = Request("txtFaxNo") %>">
			<input type="hidden" name="txtShihon" value="<% = Request("txtShihon") %>">
			<input type="hidden" name="txtNensyo" value="<% = Request("txtNensyo") %>">
			<input type="hidden" name="txtJyugyoin" value="<% = Request("txtJyugyoin") %>">
			<input type="hidden" name="txtAspTantou" value="<% = Request("txtAspTantou") %>">
			<input type="hidden" name="txtAspRenrakusaki" value="<% = Request("txtAspRenrakusaki") %>">
			<input type="hidden" name="txtAspMail" value="<% = Request("txtAspMail") %>">
			<input type="hidden" name="txtAspSubTantou" value="<% = Request("txtAspSubTantou") %>">
			<input type="hidden" name="txtAspSubRenrakusaki" value="<% = Request("txtAspSubRenrakusaki") %>">
			<input type="hidden" name="txtAspSubMail" value="<% = Request("txtAspSubMail") %>">
			<input type="hidden" name="selFdbUseKbnList" value="<% = Request("selFdbUseKbnList") %>">
			<input type="hidden" name="hidFtpOutPath" value="<% =request("hidFtpOutPath")%>">
			<input type="hidden" name="hidHyojiKbn" value="<%=Request("hidHyojiKbn")%>">
			
			<!-- 緊急連絡先 -->
			<input type="hidden" name="txtFaxNo_K" value="<% = Request("txtFaxNo_K") %>">
			<input type="hidden" name="txtTantou_K" value="<% = Request("txtTantou_K") %>">
			<input type="hidden" name="txtTelNo_K" value="<% = Request("txtTelNo_K") %>">
			<input type="hidden" name="txtMail_K" value="<% = Request("txtMail_K") %>">
			
			<input type="hidden" name="hidAspitMakerCd" value="<%=Request("hidAspitMakerCd")%>">
			<input type="hidden" name="chkOshirase" value="<%=Request("chkOshirase")%>">
			
			
			<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 100px" id="reset1" name="subBack">
		</form>
		</center>
		</td>
	</tr>
	</table>
</body>
</html>
<%
	else
		afTourokuChk = true
	end if
	
	call cfCloseDatabase

end function
%>

<%
function afKoushinChk()
'************************************************************************
'*  関数名      : function afKoushinChk()
'*  版数        : 001
'*  機能概要    : データ更新時のチェック
'*  引数        : 無し
'*  戻り値      : True 成功, False 失敗
'*  備考        :
'*  更新履歴    : 2009/04/15 Ver 001 版数を001とする  by 田中
'************************************************************************

	afKoushinChk = false
	
	if not(cfConnectDatabase) then
		call asErrorHTML
		exit function
	end if
	
	'データ削除チェック
	xStr = "select AspitﾒｰｶｰCD from M_ﾒｰｶｰ where ASPITﾒｰｶｰCD = " & Request("txtAspitMakerCd")
	
	objRS.Open xStr,objConn
	
	if objRS.EOF then
%>
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
		<center>
		<font color="red">
<!--			<strong>メーカーコード「<% = Request("txtAspitMakerCd") %>」は、他のユーザにより<br>
			すでにデータが削除されています</strong>
-->
			<strong>他のユーザによりすでにデータが削除されています</strong>
		</font>
		
		</center>
		</td>
	</tr>
	</table>
</body>
</html>
<%
	else
		afKoushinChk = true
	end if
	
	call cfCloseDatabase

end function
%>

<%
function afSakujoChk()
'************************************************************************
'*  関数名      : function afSakujoChk()
'*  版数        : 001
'*  機能概要    : データ削除時のチェック
'*  引数        : 無し
'*  戻り値      : True 成功, False 失敗
'*  備考        :
'*  更新履歴    : 2009/04/15 Ver 001 版数を001とする  by 田中
'************************************************************************

	afSakujoChk = false
	
	if not(cfConnectDatabase) then
		call asErrorHTML
		exit function
	end if
	
	xStr = "select AspitﾒｰｶｰCD from M_ﾒｰｶｰ仕入先 where ASPITﾒｰｶｰCD = " & Request("txtAspitMakerCd")
	
	objRS.Open xStr,objConn
	
	if objRS.EOF = false then
%>
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
		<center>
		<font color="red"><strong>他のマスタで使用されているため削除できません</strong></font>
		</center>
		</td>
	</tr>
	</table>
</body>
</html>
<%
	else
		afSakujoChk = true
	end if
	
	call cfCloseDatabase

end function
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名      : Sub asErrorHTML()
'*  版数        : 001
'*  機能概要    : DBエラー時のHTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2009/04/15 Ver 001 版数を001とする by 田中
'************************************************************************

	'HTML作成
%>
<body>
	<center>
	<strong><font color="red">データベースエラー<br>(管理者に問い合わせてください)</font></strong>
	</center>
</body>
</html>
<%
end sub
%>
