<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : kakunin.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 請求情報マスタメンテのデータ更新を確認
'*  備考　　　　　:
'*  更新履歴　　　: 2004/12/16 Ver 001 版数を001とする  by Motono
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>

<%
	
	Dim agstrButtonNM			'フォームボタン名(value)
	
	'メイン
	call asMain
	
Sub asMain()

	Dim apintPhase	'ﾌｪｰｽﾞ
	Dim apstrMsg	'ﾒｯｾｰｼﾞ
	
	'セッションチェック
	if not cfSessionChk then exit sub

	select case Request("hidPhase")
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
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center">
			<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
			<p><center><strong><font color="red" size="4"><%=apstrMsg%></font></strong></center>
			<input type="hidden" name="hidPhase" value="<%=apintPhase%>">
<%	
	call asEditHTML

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
'*  更新履歴　: 2004/12/16 Ver 001 版数を001とする  by Motono
'************************************************************************
	Dim apstrTemp

	'HTML作成
	%>
	<table width="495px" align="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr height="27px">
	    <td width="180px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">企業コード</font></td>
	    <td nowrap width="315px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("txtKigyoCd") %></label>
			<input type="hidden" name="txtKigyoCd" value="<% = Request("txtKigyoCd") %>"></td></tr>
	<tr height="27px">
	    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">企業名称</font></td>
	    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("txtKigyoNm") %></label>
			<input type="hidden" name="txtKigyoNm" value="<% = Request("txtKigyoNm") %>"></td></tr>
	<tr height="27px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">企業略称</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("txtKigyoRyaku") %></label>
			<input type="hidden" name="txtKigyoRyaku" value="<% = Request("txtKigyoRyaku") %>"></td></tr>
	<tr height="27px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">企業カナ名称</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("txtKigyoKana") %></label>
			<input type="hidden" name="txtKigyoKana" value="<% = Request("txtKigyoKana") %>"></td></tr>
	<tr height="27px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">代表者名</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("txtDaihyoNm") %></label>
			<input type="hidden" name="txtDaihyoNm" value="<% = Request("txtDaihyoNm") %>"></td></tr>
	<tr height="27px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">所在地郵便番号</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("txtPostNo") %></label>
			<input type="hidden" name="txtPostNo" value="<% = Request("txtPostNo") %>"></td></tr>
	<tr height="27px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">所在地１</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("txtAddress1Nm") %></label>
			<input type="hidden" name="txtAddress1Nm" value="<% = Request("txtAddress1Nm") %>"></td></tr>
	<tr height="27px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">所在地２</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("txtAddress2Nm") %></label>
			<input type="hidden" name="txtAddress2Nm" value="<% = Request("txtAddress2Nm") %>"></td></tr>
	<tr height="27px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">電話番号</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("txtTelNo") %></label>
			<input type="hidden" name="txtTelNo" value="<% = Request("txtTelNo") %>"></td></tr>
	<tr height="27px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">FAX番号</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("txtFaxNo") %></label>
			<input type="hidden" name="txtFaxNo" value="<% = Request("txtFaxNo")%>"></td></tr>
	<tr height="27px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">資本金</font></td>
<%
		apstrTemp = formatnumber(Request("txtShihon"),0,-1,0,-1)	
%>
		<td nowrap align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = apstrTemp %></label>
			<input type="hidden" name="txtShihon" value="<% = Request("txtShihon") %>"></td></tr>
	<tr height="27px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">年商</font></td>
<%
		apstrTemp = formatnumber(Request("txtNensyo"),0,-1,0,-1)
%>
		<td nowrap align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = apstrTemp %></label>
			<input type="hidden" name="txtNensyo" value="<% = Request("txtNensyo") %>"></td></tr>
	<tr height="27px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">従業員数</font></td>
<%
	if Request("txtJyugyoin")="" then	
		apstrTemp="0"
	else
		apstrTemp = formatnumber(Request("txtJyugyoin"),0,-1,0,-1)
	end if
%>
		<td nowrap align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = apstrTemp %></label>
			<input type="hidden" name="txtJyugyoin" value="<% = Request("txtJyugyoin") %>"></td></tr>
	<tr height="27px">
	    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ASP担当窓口</font></td>
	    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("txtAspTantou") %></label>
			<input type="hidden" name="txtAspTantou" value="<% = Request("txtAspTantou") %>"></td></tr>
	<tr height="27px">
	    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ASP担当窓口連絡先</font></td>
	    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("txtAspRenrakusaki") %></label>
			<input type="hidden" name="txtAspRenrakusaki" value="<% = Request("txtAspRenrakusaki") %>"></td></tr>
	<tr height="27px">
	    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ</font></td>
	    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("txtAspMail") %></label>
			<input type="hidden" name="txtAspMail" value="<% = Request("txtAspMail") %>"></td></tr>
	<tr height="27px">
	    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ASP担当窓口副窓口</font></td>
	    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("txtAspSubTantou") %></label>
			<input type="hidden" name="txtAspSubTantou" value="<% = Request("txtAspSubTantou") %>"></td></tr>
	<tr height="27px">
	    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ASP担当窓口副窓口連絡先</font></td>
	    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("txtAspSubRenrakusaki") %></label>
			<input type="hidden" name="txtAspSubRenrakusaki" value="<% = Request("txtAspSubRenrakusaki") %>"></td></tr>
	<tr height="27px">
	    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ASP担当窓口副窓口ﾒｰﾙｱﾄﾞﾚｽ</font></td>
	    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("txtAspSubMail") %></label>
			<input type="hidden" name="txtAspSubMail" value="<% = Request("txtAspSubMail") %>"></td></tr>
	<tr height="27px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">取引銀行</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidGinkoNm") %></label>
			<input type="hidden" name="selGinkoCdList" value="<% = Request("selGinkoCdList") %>"></td></tr>
	<tr height="27px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">取引銀行支店</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidShitenNm") %></label>
			<input type="hidden" name="selShitenCdList" value="<% = Request("selShitenCdList") %>"></td></tr>
	<tr height="27px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">預金種別</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidYokinNm") %></label>
			<input type="hidden" name="selYokinList" value="<% = Request("selYokinList") %>"></td></tr>
	<tr height="27px">
	    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">口座番号</font></td>
	    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("txtKouzaNo") %></label>
			<input type="hidden" name="txtKouzaNo" value="<% = Request("txtKouzaNo") %>"></td></tr>
	<tr height="27px">
	    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">口座名</font></td>
	    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("txtKouzaNm") %></label>
			<input type="hidden" name="txtKouzaNm" value="<% = Request("txtKouzaNm") %>"></td></tr>
	<tr height="27px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">決算月</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;
			<label><% = Request("selKessanMList") %>&nbsp;
				<% if (cint(Request("radNendo")) = 0) then %>
					(開始年）	
				<% else %>
					(終了年）	
				<% end if %>
			</label>
			<input type="hidden" name="selKessanMList" value="<% = Request("selKessanMList") %>">
			<input type="hidden" name="radNendo" value="<% = Request("radNendo") %>">
		</td>
	</tr>
	<tr height="27px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">決算日</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;
			<label><% = Request("hidKessanDNm") %>&nbsp;
				<% if (cint(Request("radGetudo")) = 0) then %>
					(開始月）	
				<% else %>
					(終了月）	
				<% end if %>
			</label>
			<input type="hidden" name="selKessanDList" value="<% = Request("selKessanDList") %>">
			<input type="hidden" name="radGetudo" value="<% = Request("radGetudo") %>">
		</td>
	</tr>
<!--	<tr height="27px">		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">発注締時間１</font></td>		<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtHattyu1") %></label>			<input type="hidden" name="txtHattyu1" value="<% = Request("txtHattyu1") %>"></td></tr>	<tr height="27px">		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">発注締時間２</font></td>		<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtHattyu2") %></label>			<input type="hidden" name="txtHattyu2" value="<% = Request("txtHattyu2") %>"></td></tr>	<tr height="27px">		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">発注締時間３</font></td>		<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtHattyu3") %></label>			<input type="hidden" name="txtHattyu3" value="<% = Request("txtHattyu3") %>"></td></tr> 	<tr height="27px">		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">発注締時間４</font></td>		<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtHattyu4") %></label>			<input type="hidden" name="txtHattyu4" value="<% = Request("txtHattyu4") %>"></td></tr> -->
	<tr height="27px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">締日</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidShimeNm") %></label>
			<input type="hidden" name="selShimeList" value="<% = Request("selShimeList") %>"></td></tr> 
	<tr height="27px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">支払サイト</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidShiharaiNm") %></label>
			<input type="hidden" name="selShiharaiList" value="<% = Request("selShiharaiList") %>"></td></tr>  
	<tr height="27px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">支払日</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidShiharaiDNm") %></label>
			<input type="hidden" name="selShiharaiDList" value="<% = Request("selShiharaiDList") %>"></td></tr>    	
	<tr height="27px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">支払方法</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidShiharaihouNm") %></label>
			<input type="hidden" name="selShiharaihouList" value="<% = Request("selShiharaihouList") %>"></td></tr>
	<tr height="27px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">合計端数桁数</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidHasuuketaNm") %></label>
			<input type="hidden" name="selHasuuketaList" value="<% = Request("selHasuuketaList") %>"></td></tr>
	<tr height="27px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">合計端数処理区分</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidHasuusyoriNm") %></label>
			<input type="hidden" name="selHasuusyoriList" value="<% = Request("selHasuusyoriList") %>"></td></tr>
	<tr height="27px">	
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">消費税区分</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidZeiNm") %></label>
			<input type="hidden" name="selZeiList" value="<% = Request("selZeiList") %>"></td></tr>	    		       
	<tr height="27px">	
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">消費税計算区分</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidZeikeisanNm") %></label>
			<input type="hidden" name="selZeikeisanList" value="<% = Request("selZeikeisanList") %>"></td></tr>	    		       
	<tr height="27px">	
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">消費税端数桁数</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidZeiketaNm") %></label>
			<input type="hidden" name="selZeiketaList" value="<% = Request("selZeiketaList") %>"></td></tr>	    		       
	<tr height="27px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">消費税端数処理区分</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidZeisyoriNm") %></label>
			<input type="hidden" name="selZeisyoriList" value="<% = Request("selZeisyoriList") %>"></td></tr>
	<tr height="27px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">仕入開始伝票番号</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("txtShiireKaishiNo") %></label>
			<input type="hidden" name="txtShiireKaishiNo" value="<% = Request("txtShiireKaishiNo") %>"></td></tr> 
	<tr height="27px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">仕入終了伝票番号</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("txtShiireSyuryoNo") %></label>
			<input type="hidden" name="txtShiireSyuryoNo" value="<% = Request("txtShiireSyuryoNo") %>"></td></tr>  
	<tr height="27px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">仕入最終伝票番号</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("txtShiireSaisyuNo") %></label>
			<input type="hidden" name="txtShiireSaisyuNo" value="<% = Request("txtShiireSaisyuNo") %>"></td></tr>    	
	<tr height="27px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">支払開始伝票番号</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("txtShiharaiKaishiNo") %></label>
			<input type="hidden" name="txtShiharaiKaishiNo" value="<% = Request("txtShiharaiKaishiNo") %>"></td></tr>
	<tr height="27px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">支払終了伝票番号</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("txtShiharaiSyuryoNo") %></label>
			<input type="hidden" name="txtShiharaiSyuryoNo" value="<% = Request("txtShiharaiSyuryoNo") %>"></td></tr>
	<tr height="27px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">支払最終伝票番号</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("txtShiharaiSaisyuNo") %></label>
			<input type="hidden" name="txtShiharaiSaisyuNo" value="<% = Request("txtShiharaiSaisyuNo") %>"></td></tr>
	<tr height="27px">	
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">単価訂正区分</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidTankaNm") %></label>
			<input type="hidden" name="selTankaList" value="<% = Request("selTankaList") %>"></td></tr>	   
	<tr height="27px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">売掛開始伝票番号</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("txtUrikakeKaishiNo") %></label>
			<input type="hidden" name="txtUrikakeKaishiNo" value="<% = Request("txtUrikakeKaishiNo") %>"></td></tr>
	<tr height="27px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">売掛終了伝票番号</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("txtUrikakeSyuryoNo") %></label>
			<input type="hidden" name="txtUrikakeSyuryoNo" value="<% = Request("txtUrikakeSyuryoNo") %>"></td></tr>
	<tr height="27px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">売掛最終伝票番号</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("txtUrikakeSaisyuNo") %></label>
			<input type="hidden" name="txtUrikakeSaisyuNo" value="<% = Request("txtUrikakeSaisyuNo") %>"></td></tr>
<!--	<tr height="27px">			<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">週初日</font></td>		<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("selSyusyonichiList_Month") & "月" & Request("selSyusyonichiList_Day") & "日"%></label>			<input type="hidden" name="selSyusyonichiList" value="<% = Request("selSyusyonichiList_Month") & "/" & Request("selSyusyonichiList_Day")%>"></td></tr>	-->   
	<tr height="27px">	
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">週初曜日</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidSyuSyoyoubiList_Nm") %></label>
			<input type="hidden" name="selSyuSyoyoubiList" value="<% = Request("selSyuSyoyoubiList") %>"></td></tr>	   			       
	<tr height="27px">	
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">仕入ﾃﾞｰﾀ(FTP)作成区分</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidShiireKbnNm") %></label>
			<input type="hidden" name="selShiireKbn" value="<% = Request("selShiireKbn") %>"></td></tr>	   			       
	<tr height="27px">	
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">使用食材設定区分</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidSyokuzaiKbnNm") %></label>
			<input type="hidden" name="selSyokuzaiKbn" value="<% = Request("selSyokuzaiKbn") %>"></td></tr>	   			       
	</table>
	<p>
	<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
		<td align="center">
			<input type="button" value="<% = agstrButtonNM %>" style="HEIGHT: 25px; WIDTH: 100px" onclick="frmKoushin.hidPhase.value=<% = Request("hidPhase") %>;frmKoushin.submit();" id="button1" name="button1"></td>
		<td align="center">
			<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 100px" id="button2" name="button2"></td>
	</table>
	</form></td></tr>
	</table>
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
'*  更新履歴　: 2004/12/16 Ver 001 版数を001とする  by Motono
'************************************************************************

	afTourokuChk = false
	
	if not(cfConnectDatabase) then
		call asErrorHTML
		exit function
	end if
	
	'データ重複チェック
	xStr ="select 企業CD from M_企業 where 企業CD = " & Request("txtKigyoCd")
	
	objRS.Open xStr,objConn
	
	if objRS.EOF = false then
%>
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td nowrap align="center">
		<center><font color="red" size="4"><strong>企業CD「<% = Request("txtKigyoCd") %>」はすでに登録済みです</strong></font>
		<p>
		<form action="meisai.asp" method="post" target="fraMeisai" id="form1" name="frmJuhuku">
			<input type="hidden" name="hidPhase" value="3">
			<input type="hidden" name="txtKigyoCd" value="<% = Request("txtKigyoCd") %>">
			<input type="hidden" name="txtKigyoNm" value="<% = Request("txtKigyoNm") %>">
			<input type="hidden" name="txtKigyoRyaku" value="<% = Request("txtKigyoRyaku") %>">
			<input type="hidden" name="txtKigyoKana" value="<% = Request("txtKigyoKana") %>">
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
			<input type="hidden" name="selGinkoCdList" value="<% = Request("selGinkoCdList") %>">
			<input type="hidden" name="selShitenCdList" value="<% = Request("selShitenCdList") %>">
			<input type="hidden" name="selYokinList" value="<% = Request("selYokinList") %>">
			<input type="hidden" name="txtKouzaNo" value="<% = Request("txtKouzaNo") %>">
			<input type="hidden" name="txtKouzaNm" value="<% = Request("txtKouzaNm") %>">
			<input type="hidden" name="selKessanMList" value="<% = Request("selKessanMList") %>">
			<input type="hidden" name="radNendo" value="<% = Request("radNendo") %>">
			<input type="hidden" name="selKessanDList" value="<% = Request("selKessanDList") %>">
			<input type="hidden" name="radGetudo" value="<% = Request("radGetudo") %>">
			<!--<input type="hidden" name="txtHattyu1" value="<% = Request("txtHattyu1") %>">			<input type="hidden" name="txtHattyu2" value="<% = Request("txtHattyu2") %>">			<input type="hidden" name="txtHattyu3" value="<% = Request("txtHattyu3") %>">			<input type="hidden" name="txtHattyu4" value="<% = Request("txtHattyu4") %>">-->
			<input type="hidden" name="selShimeList" value="<% = Request("selShimeList") %>">
			<input type="hidden" name="selShiharaiList" value="<% = Request("selShiharaiList") %>">
			<input type="hidden" name="selShiharaiDList" value="<% = Request("selShiharaiDList") %>">
			<input type="hidden" name="selShiharaihouList" value="<% = Request("selShiharaihouList") %>">
			<input type="hidden" name="selHasuuketaList" value="<% = Request("selHasuuketaList") %>">
			<input type="hidden" name="selHasuusyoriList" value="<% = Request("selHasuusyoriList") %>">
			<input type="hidden" name="selZeiList" value="<% = Request("selZeiList") %>">
			<input type="hidden" name="selZeikeisanList" value="<% = Request("selZeikeisanList") %>">
			<input type="hidden" name="selZeiketaList" value="<% = Request("selZeiketaList") %>">
			<input type="hidden" name="selZeisyoriList" value="<% = Request("selZeisyoriList") %>">
			<input type="hidden" name="txtShiireKaishiNo" value="<% = Request("txtShiireKaishiNo") %>">
			<input type="hidden" name="txtShiireSyuryoNo" value="<% = Request("txtShiireSyuryoNo") %>">
			<input type="hidden" name="txtShiireSaisyuNo" value="<% = Request("txtShiireSaisyuNo") %>">
			<input type="hidden" name="txtShiharaiKaishiNo" value="<% = Request("txtShiharaiKaishiNo") %>">
			<input type="hidden" name="txtShiharaiSyuryoNo" value="<% = Request("txtShiharaiSyuryoNo") %>">
			<input type="hidden" name="txtShiharaiSaisyuNo" value="<% = Request("txtShiharaiSaisyuNo") %>">
			<input type="hidden" name="selTankaList" value="<% = Request("selTankaList") %>">
			<input type="hidden" name="selHyoujiKensuList" value="<% = Request("selHyoujiKensuList") %>">
			<input type="hidden" name="selShiireKbn" value="<% = Request("selShiireKbn") %>">   			       
			<input type="hidden" name="selSyokuzaiKbn" value="<% = Request("selSyokuzaiKbn") %>"></td></tr>	   			       
			<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 100px" id="reset1" name="subBack">
		</form>
		</center>
		</td></tr>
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
'*  関数名　　: Sub afKoushinChk() 
'*  版数　　　: 001
'*  機能概要　: データ更新時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2004/12/16 Ver 001 版数を001とする  by Motono
'************************************************************************

	afKoushinChk = false
	
	if not(cfConnectDatabase) then
		call asErrorHTML
		exit function
	end if
	
	'データ削除チェック
	xStr = "select 企業CD from M_企業 where 企業CD = " & Request("txtKigyoCd")
	
	objRS.Open xStr,objConn
	
	if objRS.EOF then
		%>
		<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center"><td NOWRAP align="center">
		<center><font color="red" size="4"><strong>企業CD「<% = Request("txtKigyoCd") %>」は、ユーザにより<br>
		すでにデータが削除されています</strong></font>
		</center>
		</td></tr></table>
		</body>
		</html>
		<%
	end if
	
	call cfCloseDatabase
	afKoushinChk = true

end function
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/12/16 Ver 001 版数を001とする  by Motono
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
