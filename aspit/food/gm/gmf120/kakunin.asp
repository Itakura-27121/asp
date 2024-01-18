<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : kakunin.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 仕入先営業所マスタのデータ更新を確認
'*  備考　　　　　:
'*  更新履歴　　　: 2001/02/08 Ver 001 版数を001とする  by 田中
'*				  : 2001/04/12 Ver 003 ログイン仕入先のみ営業所設定でするように変更
'*				  : 2003/01/29 Ver 004 食材データサーバーパス、食材データローカルパス追加
'*				  : 2011/05/17 Ver 11.5.17 申請情報・緊急連絡先情報の追加、お知らせ自動登録機能追加  by 高木
'*                : Rev 16.10.13 No.16_044 SFTPでのデータ連携 by 力久
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->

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
	Dim aglngShiiresakiCd
	
	Dim agintAspitInfoChk			'--- ASPITからのお知らせ自動登録ﾌﾗｸﾞ（"on":自動登録する、"on"以外:自動登録しない）
	Dim agintReflectUpdatedFlg		'--- 反映更新ﾌﾗｸﾞ（0:未押下、1:押下済み、2:押下済み後、確認画面遷移済み）

	'メイン
	call asMain
	
Sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	aglngShiiresakiCd =  Session("wk_ComCD")
	
	agintAspitInfoChk = Request("chkAspitInfo")	
	agintReflectUpdatedFlg = Request("hidReflectUpdatedFlg")
	'--- 反映更新ボタンが押下済みの場合、反映更新ボタンを再表示しない（ﾌﾗｸﾞ=2）にする
	if agintReflectUpdatedFlg = "1" then agintReflectUpdatedFlg = "2"
	
	Select case Request("hidPhase")
	case 7
	'削除
		'データチェック
		if not afDelChk then exit sub
		%>
		<body>
		<table border=0 cellspacing=0 cellpadding=0 align=center height=100% width=100%>
		<tr align=center><td nowrap align=center>
		<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
		<p><center><font color=red >以下の内容を削除しますか？</font></center>
		<input type="hidden" name="hidPhase" value="1">
		<%
		agstrButtonNM = "削除"
		call asEditHTML
	case 8
	'新規登録
		'データチェック
		if not afTourokuChk then exit sub
		%>
		<body>
		<table border=0 cellspacing=0 cellpadding=0 align=center height=100% width=100%>
		<tr align=center><td nowrap align=center>
		<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
		<p><center><font color=red >以下の内容を登録しますか？</font></center>
		<input type="hidden" name="hidPhase" value="3">
		<%
		agstrButtonNM = "登録"
		call asEditHTML
	case 9
	'更新
		'データチェック
		if not afKoushinChk then exit sub
		%>
		<body>
		<table border=0 cellspacing=0 cellpadding=0 align=center height=100% width=100%>
		<tr align=center><td nowrap align=center>
		<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
		<p><center><font color=red >以下の内容で更新しますか？</font></center>
		<input type="hidden" name="hidPhase" value="1">
		<%
		agstrButtonNM = "更新"
		call asEditHTML
	End select
End sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/08 Ver 001 版数を001とする  by 田中
'*			  : 2011/05/17 Ver 11.5.17 申請情報・緊急連絡先情報の追加、お知らせ自動登録機能追加  by 高木
'*            : Rev 16.10.13 No.16_044 SFTPでのデータ連携 by 力久
'*            : Rev 24.1.18　V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 伊藤
'************************************************************************

Dim xAspitInfoMsg

	'HTML作成
	%>
	<table width="495px" align="center" border="1" cellspacing="0" cellpadding="0" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
	bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	  <!--<tr>
		<td width="180px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color=white>仕入先コード</font></td>
		<td nowrap height="27px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("hidShiiresakiCd") %></label>  
			<input type="hidden" name=hidShiiresakiCd value="<% = Request("hidShiiresakiCd") %>"></td></tr>
	  <tr>
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color=white>仕入先名称</font></td>    
	    <td nowrap height="27px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("hidShiiresakiNm") %></label>  
			<input type="hidden" name="hidShiiresakiNm" value="<% = Request("hidShiiresakiNm") %>"></td></tr>
	  <tr>-->
	    <td bgcolor=<% = MASTER_TABLE_TITLE %>><font color=white>営業所コード</font></td>
	    <td nowrap width="315px" height="27px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtEigyosyoCd") %></label>
			<input type="hidden" name=hidEigyosyoCd value="<% = Request("txtEigyosyoCd") %>"></td></tr>
	  <tr>
	    <td bgcolor=<% = MASTER_TABLE_TITLE %>><font color=white>営業所名称</font></td>
	    <td nowrap width="315px" height="27px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtEigyosyoNm") %></label>
			<input type="hidden" name=hidEigyosyoNm value="<% = Request("txtEigyosyoNm") %>"></td></tr>
	  <tr>
	    <td bgcolor=<% = MASTER_TABLE_TITLE %>><font color=white>営業所カナ名称</font></td>
	    <td nowrap width="315px" height="27px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtEigyosyoKana") %></label>
			<input type="hidden" name=hidEigyosyoKana value="<% = Request("txtEigyosyoKana") %>"></td></tr>
	  <tr>
	    <td bgcolor=<% = MASTER_TABLE_TITLE %>><font color=white>営業所略称</font></td>
	    <td nowrap width="315px" height="27px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtEigyosyoRyaku") %></label>
			<input type="hidden" name=hidEigyosyoRyaku value="<% = Request("txtEigyosyoRyaku") %>"></td></tr>
	  <tr>
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">代表者名</font></td>
		<td nowrap width="315px" height="27px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtDaihyoNm") %></label>
			<input type="hidden" name="hidDaihyoNm" value="<% = Request("txtDaihyoNm") %>"></td></tr>
	  <tr>
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">所在地郵便番号</font></td>
		<td nowrap width="315px" height="27px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtPostNo") %></label>
			<input type="hidden" name="hidPostNo" value="<% = Request("txtPostNo") %>"></td></tr>
	  <tr>
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">所在地１</font></td>
		<td nowrap width="315px" height="27px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtAddress1Nm") %></label>
			<input type="hidden" name="hidAddress1Nm" value="<% = Request("txtAddress1Nm") %>"></td></tr>
	  <tr>
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">所在地２</font></td>
		<td nowrap width="315px" height="27px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtAddress2Nm") %></label>
			<input type="hidden" name="hidAddress2Nm" value="<% = Request("txtAddress2Nm") %>"></td></tr>
	  <tr>
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">電話番号</font></td>
		<td nowrap width="315px" height="27px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtTelNo") %></label>
			<input type="hidden" name="hidTelNo" value="<% = Request("txtTelNo") %>"></td></tr>
	  <tr>
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">FAX番号</font></td>
		<td nowrap width="315px" height="27px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtFaxNo") %></label>
			<input type="hidden" name="hidFaxNo" value="<% = Request("txtFaxNo")%>"></td></tr>
	  <tr>
	    <td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">ASP担当窓口</font></td>
	    <td nowrap width="315px" height=27px bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtAspTantou") %></label>
			<input type="hidden" name="hidAspTantou" value="<% = Request("txtAspTantou") %>"></td></tr>
	  <tr>
	    <td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">ASP担当窓口連絡先</font></td>
	    <td nowrap width="315px" height="27px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtAspRenrakusaki") %></label>
			<input type="hidden" name="hidAspRenrakusaki" value="<% = Request("txtAspRenrakusaki") %>"></td></tr>
	  <tr>
	    <td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ</font></td>
	    <td nowrap width="315px" height="27px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtAspMail") %></label>
			<input type="hidden" name="hidAspMail" value="<% = Request("txtAspMail") %>"></td></tr>
	  <tr>
	    <td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">ASP担当窓口副窓口</font></td>
	    <td nowrap width="315px" height="27px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtAspSubTantou") %></label>
			<input type="hidden" name="hidAspSubTantou" value="<% = Request("txtAspSubTantou") %>"></td></tr>
	  <tr>
	    <td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">ASP担当窓口副窓口連絡先</font></td>
	    <td nowrap width="315px" height="27px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtAspSubRenrakusaki") %></label>
			<input type="hidden" name="hidAspSubRenrakusaki" value="<% = Request("txtAspSubRenrakusaki") %>"></td></tr>
	  <tr>
	    <td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">ASP担当窓口副窓口ﾒｰﾙｱﾄﾞﾚｽ</font></td>
	    <td nowrap width="315px" height="27px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtAspSubMail") %></label>
			<input type="hidden" name="hidAspSubMail" value="<% = Request("txtAspSubMail") %>"></td></tr>
	  <tr>
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">発注区分</font></td>
		<td nowrap width="315px" height="27px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("hidHattyuNm") %></label>
			<input type="hidden" name="hidselHattyuList" value="<% = Request("selHattyuList") %>"></td></tr>  
	  <tr>
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">TOHO連携受注ファイル形式</font></td>
		<td nowrap width="315px" height="27px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("hidJutyuFileKbnNm") %></label>
			<input type="hidden" name="hidJutyuFileKbn" value="<% = Request("JutyuFileKbn") %>"></td></tr>  
	  <tr>
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">発注FAX番号1</font></td>
		<td nowrap width="315px" height="27px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtHattyuFax1") %></label>
			<input type="hidden" name="hidHattyuFax1" value="<% = Request("txtHattyuFax1") %>"></td></tr>  
	  <tr>
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">発注FAX番号2</font></td>
		<td nowrap width="315px" height="27px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtHattyuFax2") %></label>
			<input type="hidden" name="hidHattyuFax2" value="<% = Request("txtHattyuFax2") %>"></td></tr>  
	  <tr>	
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">ﾌｧｲﾙ出力先区分</font></td>
		<td nowrap width="315px" height="27px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% cwStr(Request("hidFileOutputKubunNm")) %></label>
			<input type="hidden" name="hidFileOutputKubunNm_Kakunin" value="<% cwStr(Request("hidFileOutputKubunNm")) %>">
			<input type="hidden" name="hidFileOutputKubun_Kakunin" value="<% cwStr(Request("hidFileOutputKubun")) %>"></td></tr>
	  <tr>	
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">受注データサーバーパス</font></td>
		<td nowrap width="315px" height="27px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtJyutyusv") %></label>
			<input type="hidden" name="hidJyutyusv" value="<% = Request("txtJyutyusv") %>"></td></tr>	    		       
	  <tr>
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">受注データローカルパス</font></td>
		<td nowrap width="315px" height="27px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtJyutyulocal") %></label>
			<input type="hidden" name="hidJyutyulocal" value="<% = Request("txtJyutyulocal") %>"></td></tr>
	  <tr>
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">出庫データサーバーパス</font></td>
		<td nowrap width="315px" height="27px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtSyukkosv") %></label>
			<input type="hidden" name="hidSyukkosv" value="<% = Request("txtSyukkosv") %>"></td></tr>
	  <tr>
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">出庫データローカルパス</font></td>
		<td nowrap width="315px" height="27px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtSyukkolocal") %></label>
			<input type="hidden" name="hidSyukkolocal" value="<% = Request("txtSyukkolocal") %>"></td></tr>
<!--2003/01/29 ADD_S-->
	  <tr>
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">食材データサーバーパス</font></td>
		<td nowrap width="315px" height="27px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtSyokuzaisv") %></label>
			<input type="hidden" name="hidSyokuzaisv" value="<% = Request("txtSyokuzaisv") %>"></td></tr>
	  <tr>
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">食材データローカルパス</font></td>
		<td nowrap width="315px" height="27px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtSyokuzailocal") %></label>
			<input type="hidden" name="hidSyokuzailocal" value="<% = Request("txtSyokuzailocal") %>"></td></tr>
<!--2003/01/29 ADD_E-->			
	  <%'■緊急連絡先情報%>
		<tr height="27px">
		  <td bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" colspan="2"><font color="white">緊急連絡先</font></td>
		</tr>
		<tr>
		  <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">【緊急】FAX</font></td>
		  <td nowrap width="315px" height="27px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("txtFaxNo_Kinkyu") %></label>
			<input type="hidden" name="hidFaxNo_Kinkyu" value="<% = Request("txtFaxNo_Kinkyu") %>"></td></tr>
		  </td>
		</tr>
		<tr>
		  <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">【緊急】担当者</font></td>
		  <td nowrap width="315px" height="27px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("txtTantou_Kinkyu") %></label>
			<input type="hidden" name="hidTantou_Kinkyu" value="<% = Request("txtTantou_Kinkyu") %>"></td></tr>
		  </td>
		</tr>
		<tr>
		  <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">【緊急】電話番号</font></td>
		  <td nowrap width="315px" height="27px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("txtTelNo_Kinkyu") %></label>
			<input type="hidden" name="hidTelNo_Kinkyu" value="<% = Request("txtTelNo_Kinkyu") %>"></td></tr>
		  </td>
		</tr>
		<tr>
		  <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">【緊急】ﾒｰﾙｱﾄﾞﾚｽ</font></td>
		  <td nowrap width="315px" height="27px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("txtMail_Kinkyu") %></label>
			<input type="hidden" name="hidMail_Kinkyu" value="<% = Request("txtMail_Kinkyu") %>"></td></tr>
		  </td>
		</tr>

			<input type="hidden" name="hidJusinPath" value="<%=Request("hidJusinPath")%>">
			<input type="hidden" name="hidSousinPath" value="<%=Request("hidSousinPath")%>">
			<input type="hidden" name="hidSyokuzaiPath" value="<%=Request("hidSyokuzaiPath")%>">	<!--2003/01/29 ADD-->
			
			<input type="hidden" name="hidEigyosyoNm_Shinsei" value="<% = Request("hidEigyosyoNm_Shinsei") %>">
			<input type="hidden" name="hidEigyosyoKana_Shinsei" value="<% = Request("hidEigyosyoKana_Shinsei") %>">
			<input type="hidden" name="hidEigyosyoRyaku_Shinsei" value="<% = Request("hidEigyosyoRyaku_Shinsei") %>">
			<input type="hidden" name="hidReflectUpdatedFlg" value="<% = agintReflectUpdatedFlg %>">
			<input type="hidden" name="hidEigyosyoCd_Shinsei" value="<% = Request("hidEigyosyoCd_Shinsei") %>">
			<input type="hidden" name="hidShinseiChk" value="<% = Request("hidShinseiChk") %>">
	</table>       
	<table width="495px" align="center" >
	<tr>
	  <td align="left">
	  <%
		if agstrButtonNM <> "削除" then
			'--- お知らせ自動登録の表示
			if agintAspitInfoChk = "on" then
				xAspitInfoMsg = "ASPITからのお知らせを自動登録する"
			else
				xAspitInfoMsg = "ASPITからのお知らせを自動登録しない"
			end if		
	  %>
	  	&nbsp;<font color=red><%= xAspitInfoMsg%>
	  <%end if%>
		<input type="hidden" name="chkAspitInfo" value="<% = agintAspitInfoChk %>">
	  </td></tr>
	</table>
	<p>
	<table align=center border=0 cellPadding=0 cellSpacing=2 width="340px">
	  <td align=center>
		<input type="button" value="<% = agstrButtonNM %>" style="HEIGHT: 25px; WIDTH: 110px"
		onclick= "frmKoushin.hidPhase.value=<% = Request("hidPhase") %>;frmKoushin.submit();" id="button1" name="button1"></td>
	  <td align=center>
		<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="button2" name="button2"></td>
	</table>
	</form>
	</td></tr></table>
	</body>
	</html>
<%
End sub
%>

<%
function afTourokuChk()
'************************************************************************
'*  関数名　　: Sub afTourokuChk() 
'*  版数　　　: 001
'*  機能概要　: データ登録時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/02/08 Ver 001 版数を001とする  by 田中
'*			  : 2011/05/17 Ver 11.5.17 申請情報・緊急連絡先情報の追加、お知らせ自動登録機能追加  by 高木
'*            : Rev 16.10.13 No.16_044 SFTPでのデータ連携 by 力久
'*            : Rev 24.1.18　V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 伊藤
'************************************************************************
	
	afTourokuChk = true
	
	call cfConnectDatabase
		
	'データ重複チェック
	xStr ="Select 仕入先CD,営業所CD from M_仕入先営業所"
	xStr = xStr & " where 仕入先CD = " & aglngShiiresakiCd & " and 営業所CD = " & Request("txtEigyosyoCd")
	
	objRS.Open xStr,objConn
	
	if objRS.EOF = false then
		afTourokuChk = false
		%>
		<body>
		<table border=0 cellspacing=0 cellpadding=0 align=center height=100% width=100%>
		<tr align=center><td nowrap align=center>
		<center><font color=red ><strong>営業所コード「<% = Request("txtEigyosyoCd") %>」はすでに登録済みです</strong></font>
		<p>
		<form action="meisai.asp" method="post" target="fraMeisai" id="form1" name="frmJuhuku">
			<input type="hidden" name="hidPhase" value="3">
			<!--<input type="hidden" name="hidShiiresakiCd" value="<% = Request("hidShiiresakiCd") %>">-->
			<input type="hidden" name="hidEigyosyoCd" value="<% = Request("txtEigyosyoCd") %>">
			<input type="hidden" name="hidEigyosyoNm" value="<% = Request("txtEigyosyoNm") %>">
			<input type="hidden" name="hidEigyosyoKana" value="<% = Request("txtEigyosyoKana") %>">
			<input type="hidden" name="hidEigyosyoRyaku" value="<% = Request("txtEigyosyoRyaku") %>">
			<input type="hidden" name="hidDaihyoNm" value="<% = Request("txtDaihyoNm") %>">
			<input type="hidden" name="hidPostNo" value="<% = Request("txtPostNo") %>">
			<input type="hidden" name="hidAddress1Nm" value="<% = Request("txtAddress1Nm") %>">
			<input type="hidden" name="hidAddress2Nm" value="<% = Request("txtAddress2Nm") %>">
			<input type="hidden" name="hidTelNo" value="<% = Request("txtTelNo") %>">
			<input type="hidden" name="hidFaxNo" value="<% = Request("txtFaxNo") %>">
			<input type="hidden" name="hidAspTantou" value="<% = Request("txtAspTantou") %>">
			<input type="hidden" name="hidAspRenrakusaki" value="<% = Request("txtAspRenrakusaki") %>">
			<input type="hidden" name="hidAspMail" value="<% = Request("txtAspMail") %>">
			<input type="hidden" name="hidAspSubTantou" value="<% = Request("txtAspSubTantou") %>">
			<input type="hidden" name="hidAspSubRenrakusaki" value="<% = Request("txtAspSubRenrakusaki") %>">
			<input type="hidden" name="hidAspSubMail" value="<% = Request("txtAspSubMail") %>">
			<input type="hidden" name="hidselHattyuList" value="<% = Request("selHattyuList") %>">
			<input type="hidden" name="hidJutyuFileKbn" value="<% = Request("JutyuFileKbn") %>">
			<input type="hidden" name="hidHattyuFax1" value="<% = Request("txtHattyuFax1") %>">
			<input type="hidden" name="hidHattyuFax2" value="<% = Request("txtHattyuFax2") %>">
			<input type="hidden" name="hidJyutyusv" value="<% = Request("txtJyutyusv") %>">
			<input type="hidden" name="hidJyutyulocal" value="<% = Request("txtJyutyulocal") %>">
			<input type="hidden" name="hidSyukkosv" value="<% = Request("txtSyukkosv") %>">
			<input type="hidden" name="hidSyukkolocal" value="<% = Request("txtSyukkolocal") %>">
<!--2003/01/29 ADD_S-->
			<input type="hidden" name="hidSyokuzaisv" value="<% = Request("txtSyokuzaisv") %>">
			<input type="hidden" name="hidSyokuzailocal" value="<% = Request("txtSyokuzailocal") %>">
<!--2003/01/29 ADD_E-->
			<input type="hidden" name="hidJusinPath" value="<%=Request("hidJusinPath")%>">
			<input type="hidden" name="hidSousinPath" value="<%=Request("hidSousinPath")%>">
			<input type="hidden" name="hidSyokuzaiPath" value="<%=Request("hidSyokuzaiPath")%>">	<!--2003/01/29 ADD-->
	  <%'■緊急連絡先情報%>
			<input type="hidden" name="hidFaxNo_Kinkyu" value="<% = Request("txtFaxNo_Kinkyu") %>">
			<input type="hidden" name="hidTantou_Kinkyu" value="<% = Request("txtTantou_Kinkyu") %>">
			<input type="hidden" name="hidTelNo_Kinkyu" value="<% = Request("txtTelNo_Kinkyu") %>">
			<input type="hidden" name="hidMail_Kinkyu" value="<% = Request("txtMail_Kinkyu") %>">

			<input type="hidden" name="hidReflectUpdatedFlg" value="<% = agintReflectUpdatedFlg %>">
			<input type="hidden" name="chkAspitInfo" value="<% = agintAspitInfoChk %>">
			<input type="hidden" name="hidEigyosyoCd_Shinsei" value="<% = Request("hidEigyosyoCd_Shinsei") %>">
			<input type="hidden" name="hidShinseiChk" value="<% = Request("hidShinseiChk") %>">
	        <input type="hidden" name="hidFileOutputKubun_Kakunin"      value="<% cwStr(Request("hidFileOutputKubun")) %>">

			<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="subBack">
		</form>
		</center>
		</td></tr></table>
		</body>
		</html>
		<%
	end if
	
	call cfCloseDatabase
end function
%>

<%
function afKoushinChk()
'************************************************************************
'*  関数名　　: Sub afKoushinChk() 
'*  版数　　　: 001
'*  機能概要　: データ更新時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/02/08 Ver 001 版数を001とする  by 田中
'************************************************************************

	afKoushinChk = true
	
	call cfConnectDatabase
	
	'データ削除チェック
	xStr ="Select 仕入先CD,営業所CD from M_仕入先営業所"
	xStr = xStr & " where 仕入先CD = " & aglngShiiresakiCd & " and 営業所CD = " & Request("txtEigyosyoCd")
	
	objRS.Open xStr,objConn
	
	if objRS.EOF then
		afKoushinChk = false
		%>
		<body>
		<table border=0 cellspacing=0 cellpadding=0 align=center height=100% width=100%>
		<tr align=center><td nowrap align=center>
		<center><font color=red ><strong>営業所コード「<% = Request("txtEigyosyoCd") %>」は、ユーザにより<br>
		すでにデータが削除されています</strong></font>
		</center>
		</td></tr></table>
		</body>
		</html>
		<%
	end if
	
	call cfCloseDatabase
end function
%>

<%
function afDelChk()
'************************************************************************
'*  関数名　　: Sub afDelChk() 
'*  版数　　　: 001
'*  機能概要　: データ削除時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/02/08 Ver 001 版数を001とする  by 田中
'************************************************************************

	afDelChk = true
	
	call cfConnectDatabase
	
	'データ削除チェック
	xStr ="Select 仕入先CD,営業所CD from M_仕入先営業所"
	xStr = xStr & " where 仕入先CD = " & aglngShiiresakiCd & " and 営業所CD = " & Request("txtEigyosyoCd")
	
	objRS.Open xStr,objConn
	
	if objRS.EOF then
		afDelChk = false
		%>
		<body>
		<table border=0 cellspacing=0 cellpadding=0 align=center height=100% width=100%>
		<tr align=center><td nowrap align=center>
		<center><font color=red ><strong>営業所コード「<% = Request("txtEigyosyoCd") %>」は、ユーザにより<br>
		すでにデータが削除されています</strong></font>
		</center>
		</td></tr></table>
		</body>
		</html>
		<%
	end if
	
	call cfCloseDatabase
end function
%>