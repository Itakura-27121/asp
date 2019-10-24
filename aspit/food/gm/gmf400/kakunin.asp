<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : kakunin.asp
'*  版数　　　　　: 003
'*  機能概要　　　: M_組織下位のデータ更新を確認
'*  備考　　　　　:
'*  更新履歴　　　: 2000/02/26 Ver 001 版数を001とする  by 中本
'*				  : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'*				  : 2010/07/15 Ver 003 買掛締承認区分追加　by 樋野
'*　　　　　　　　: 2010/12/14 Rev 10.12.14 食材自動承認区分を追加　by 神田
'*　　　　　　　　: 2011/04/08 Rev 11.4.8   ﾏｽﾀ単価自動反映区分を追加　by 江﨑
'*　　　　　　　　: 2011/09/20 Rev 11.9.20 店舗仕入単価設定区分を追加 by 橋本
'*	　　　　　　　: 2012/01/25 Rev 12.1.25 支払区分追加 by 酒匂
'*	　　　　　　　: 2013/06/17 Rev 13.6.17 センターフィー対応(広島駅弁当) by 酒匂
'*	　　　　　　　: 2014/01/07 Rev 14.1.7  新受発注対応 by 江﨑
'*				  : 2014/05/27 Rev 14.5.27  発注締時間・店舗単価強制自動反映区分の非表示対応 by 佐藤
'*				  : 2014/06/13 Rev 14.6.13 食材自動切換区分追加 by 江﨑
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
	
//自社仕入先CD重複確認ﾁｪｯｸ
function afChkKakunin(){
	if(frmKoushin.button1.value!="削除"){
		if(frmKoushin.hidJufukuCd.value != ""){
			if (confirm("自社仕入先CDが重複していますが、よろしいですか？")==false){return false;}
		}
	}
	return true;
}

-->
</script>

</head>
<%
	Dim agstrButtonNM		'フォームボタン名(value)
	Dim apJufukuCd			'自社仕入先CD(重複用)
Dim agstrDenpyoSeigyoKubun(3)		'伝票制御区分
Dim agstrDenpyoSeigyoKubunDetail(3)	'伝票制御区分（詳細説明）
	agstrDenpyoSeigyoKubun(0) = "無し"
	agstrDenpyoSeigyoKubun(1) = "発注分常時"
	agstrDenpyoSeigyoKubun(2) = "双方確定後(発注分常時)"
	agstrDenpyoSeigyoKubun(3) = "双方確定後"
	agstrDenpyoSeigyoKubunDetail(0) = "<table width=""100%"" BORDER=""1"" CELLSPACING=""0"" CELLPADDING=""0""" _
						  & " bordercolor=" & MASTER_TABLE_BORDERCOLOR _
						  & " bordercolordark=" & MASTER_TABLE_BORDERCOLORDARK _
						  & " bordercolorlight=" & MASTER_TABLE_BORDERCOLORLIGHT & ">" _
						  & "<tr HEIGHT=""23px""><td nowrap>発注伝票</td><td>買掛締実行以後、伝票訂正できません</td></tr>" _
						  & "<tr HEIGHT=""23px""><td nowrap>企業起票新規伝票</td><td>買掛締実行以後、伝票訂正できません</td></tr>" _
						  & "<tr HEIGHT=""23px""><td nowrap>仕入先起票新規伝票</td><td>買掛締実行以後、伝票訂正できません</td></tr>" _
						  & "</table>"
	agstrDenpyoSeigyoKubunDetail(1) = "<table width=""100%"" BORDER=""1"" CELLSPACING=""0"" CELLPADDING=""0""" _
						  & " bordercolor=" & MASTER_TABLE_BORDERCOLOR _
						  & " bordercolordark=" & MASTER_TABLE_BORDERCOLORDARK _
						  & " bordercolorlight=" & MASTER_TABLE_BORDERCOLORLIGHT & ">" _
						  & "<tr HEIGHT=""23px""><td nowrap>発注伝票</td><td>受注時から常に、伝票訂正できません</td></tr>" _
						  & "<tr HEIGHT=""23px""><td nowrap>企業起票新規伝票</td><td>買掛締実行以後、伝票訂正できません</td></tr>" _
						  & "<tr HEIGHT=""23px""><td nowrap>仕入先起票新規伝票</td><td>買掛締実行以後、伝票訂正できません</td></tr>" _
						  & "</table>"
	agstrDenpyoSeigyoKubunDetail(2) = "<table width=""100%"" BORDER=""1"" CELLSPACING=""0"" CELLPADDING=""0""" _
						  & " bordercolor=" & MASTER_TABLE_BORDERCOLOR _
						  & " bordercolordark=" & MASTER_TABLE_BORDERCOLORDARK _
						  & " bordercolorlight=" & MASTER_TABLE_BORDERCOLORLIGHT & ">" _
						  & "<tr HEIGHT=""23px""><td nowrap>発注伝票</td><td>受注時から常に、伝票訂正できません</td></tr>" _
						  & "<tr HEIGHT=""23px""><td nowrap>企業起票新規伝票</td><td>出荷完了以後、伝票訂正できません</td></tr>" _
						  & "<tr HEIGHT=""23px""><td nowrap>仕入先起票新規伝票</td><td>検品完了以後、伝票訂正できません</td></tr>" _
						  & "</table>"
	agstrDenpyoSeigyoKubunDetail(3) = "<table width=""100%"" BORDER=""1"" CELLSPACING=""0"" CELLPADDING=""0""" _
						  & " bordercolor=" & MASTER_TABLE_BORDERCOLOR _
						  & " bordercolordark=" & MASTER_TABLE_BORDERCOLORDARK _
						  & " bordercolorlight=" & MASTER_TABLE_BORDERCOLORLIGHT & ">" _
						  & "<tr HEIGHT=""23px""><td nowrap>発注伝票</td><td>出荷と検品が双方完了以後、伝票訂正できません</td></tr>" _
						  & "<tr HEIGHT=""23px""><td nowrap>企業起票新規伝票</td><td>出荷完了以後、伝票訂正できません</td></tr>" _
						  & "<tr HEIGHT=""23px""><td nowrap>仕入先起票新規伝票</td><td>検品完了以後、伝票訂正できません</td></tr>" _
						  & "</table>"
	
	
Const CON_KIGYOCD_HIROSHIMAEKIBEN = "27451231"
	
	'メイン
	call Main
	
Sub Main()
	'セッションチェック
	if not cfSessionChk then exit sub
	Select case Request("hidPhase")
	case 7
	'削除
		'データチェック
		if not afDelChk then exit sub
		%>
		<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center"><td NOWRAP align="center">
		<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
		<p><center><font color="red">以下の内容を削除しますか？</font></center>
		<input type="hidden" name="hidPhase" value="1">
		<input type="hidden" name="hidKigyoCd" value=<%=Request("hidKigyoCd")%>>
		<%
		agstrButtonNM = "削除"
		call asEditHTML
	case 8
	'新規登録
		'データチェック
		if not afTourokuChk then exit sub
		if not asSoubahin then exit sub
		%>
		<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center"><td NOWRAP align="center">
		<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
		<p><center><font color="red">以下の内容を登録しますか？</font></center>
		<input type="hidden" name="hidPhase" value="3">
		<input type="hidden" name="hidKigyoCd" value=<%=Request("hidKigyoCd")%>>
		<input type="hidden" name="hidJufukuCd" value=<%=apJufukuCd%>>
		<%
		agstrButtonNM = "登録"
		call asEditHTML
	case 9
	'更新
		'データチェック
		if not afKoushinChk then exit sub
		if not asSoubahin then exit sub
		%>
		<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center"><td NOWRAP align="center">
		<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
		<p><center><font color="red">以下の内容で更新しますか？</font></center>
		<input type="hidden" name="hidPhase" value="1">
		<input type="hidden" name="hidKigyoCd" value=<%=Request("hidKigyoCd")%>>
		<input type="hidden" name="hidJufukuCd" value=<%=apJufukuCd%>>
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
'*  版数　　　: 002
'*  機能概要　: 確認画面のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/12/18 Ver 001 版数を001とする  by 中本
'*			  : 2010/07/15 Ver 002 買掛締承認区分追加　by 樋野
'*　　　　　　: 2010/12/14 Rev 10.12.14 食材自動承認区分を追加　by 神田
'*　　　　　　: 2011/04/08 Rev 11.4.8   ﾏｽﾀ単価自動反映区分を追加　by 江﨑
'*　　　　　　: 2011/09/20 Rev 11.9.20 店舗仕入単価設定区分を追加 by 橋本
'*	　　　　　: 2012/01/25 Rev 12.1.25 支払区分追加 by 酒匂
'*	　　　　　: 2013/06/17 Rev 13.6.17 センターフィー対応(広島駅弁当) by 酒匂
'*	　　　　　: 2014/01/07 Rev 14.1.7  新受発注対応 by 江﨑
'*				  : 2014/05/27 Rev 14.5.27  発注締時間・店舗単価強制自動反映区分の非表示対応 by 佐藤
'*	　　　　　: 2014/06/13 Rev 14.6.13 食材自動切換区分追加 by 江﨑
'************************************************************************

	'HTML作成
%>
	<table align="center" border="1" cellpadding="0" cellSpacing="0" width="650px" HEIGHT="26px" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	  <tr>
	    <td height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">仕入先コード</font></td>
	    <td noWrap width="470px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidShiiresakiCd") %></label>
	    <input type="hidden" name="hidShiiresakiCd" value="<% = Request("hidShiiresakiCd") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>> <font color="white">仕入先名称</font></td>
	    <td noWrap width="470px"  height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidShiiresakiNm") %></label>
	    <input type="hidden" name="hidShiiresakiNm" value="<% = Request("hidShiiresakiNm") %>"></td></tr>
	  <tr>
	    <td height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">仕入先ｶﾅ名称</font></td>
	    <td noWrap width="470px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidShiiresakiKanaNm") %></label>
	    <input type="hidden" name="hidShiiresakiKanaNm" value="<% = Request("hidShiiresakiKanaNm") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>> <font color="white">仕入先略称</font></td>
	    <td noWrap width="470px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("txtShiiresakiRyakuNm") %></label>
	    <input type="hidden" name="hidShiiresakiRyakuNm" value="<% = Request("txtShiiresakiRyakuNm") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>> <font color="white">代表者名</font></td>
	    <td noWrap width="470px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidDaihyoNm") %></label>
	    <input type="hidden" name="hidDaihyoNm" value="<% = Request("hidDaihyoNm") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>> <font color="white">所在地郵便番号</font></td>
	    <td noWrap width="470px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidZip") %></label>
	    <input type="hidden" name="hidZip" value="<% = Request("hidZip") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>> <font color="white">所在地1</font></td>
	    <td noWrap width="470px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidShozaichi1") %></label>
	    <input type="hidden" name="hidShozaichi1" value="<% = Request("hidShozaichi1") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>> <font color="white">所在地2</font></td>
	    <td noWrap width="470px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidShozaichi2") %></label>
	    <input type="hidden" name="hidShozaichi2" value="<% = Request("hidShozaichi2") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>> <font color="white">電話番号</font></td>
	    <td noWrap width="470px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidTelNo") %></label>
	    <input type="hidden" name="hidTelNo" value="<% = Request("hidTelNo") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>> <font color="white">FAX番号</font></td>
	    <td noWrap width="470px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidFaxNo") %></label>
	    <input type="hidden" name="hidFaxNo" value="<% = Request("hidFaxNo") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>> <font color="white">ASP担当窓口</font></td>
	    <td noWrap width="470px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidASPMadoguchi") %></label>
	    <input type="hidden" name="hidASPMadoguchi" value="<% = Request("hidASPMadoguchi") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>> <font color="white">ASP担当窓口連絡先</font></td>
	    <td noWrap width="470px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidASPRenrakusaki") %></label>
	    <input type="hidden" name="hidASPRenrakusaki" value="<% = Request("hidASPRenrakusaki") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>> <font color="white">ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ</font></td>
	    <td noWrap width="470px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidASPMailAddress") %></label>
	    <input type="hidden" name="hidASPMailAddress" value="<% = Request("hidASPMailAddress") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>> <font color="white">ASP担当窓口副窓口</font></td>
	    <td noWrap width="470px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidASPMadoguchi_Sub") %></label>
	    <input type="hidden" name="hidASPMadoguchi_Sub" value="<% = Request("hidASPMadoguchi_Sub") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>> <font color="white">ASP担当窓口副窓口連絡先</font></td>
	    <td noWrap width="470px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidASPRenrakusaki_Sub") %></label>
	    <input type="hidden" name="hidASPRenrakusaki_Sub" value="<% = Request("hidASPRenrakusaki_Sub") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>> <font color="white">ASP担当窓口副窓口ﾒｰﾙｱﾄﾞﾚｽ</font></td>
	    <td noWrap width="470px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidASPMailAddress_Sub") %></label>
	    <input type="hidden" name="hidASPMailAddress_Sub" value="<% = Request("hidASPMailAddress_Sub") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>> <font color="white">取引銀行</font></td>
	    <td noWrap width="470px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidGinkoNm") %></label>
	    <input type="hidden" name="hidGinkoList" value="<% = Request("selGinkoList") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>> <font color="white">取引銀行支店</font></td>
	    <td noWrap width="470px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidGinkoShitenNm") %></label>
	    <input type="hidden" name="hidGinkoShitenList" value="<% = Request("hidShitenCd") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>> <font color="white">預金種別</font></td>
	    <td noWrap width="470px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidYokinSyubetuNm") %></label>
	    <input type="hidden" name="hidYokinSyubetuList" value="<% = Request("selYokinSyubetuList") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>> <font color="white">口座番号</font></td>
	    <td noWrap width="470px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("txtKozaNo") %></label>
	    <input type="hidden" name="hidKozaNo" value="<% = Request("txtKozaNo") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>> <font color="white">口座名</font></td>
	    <td noWrap width="470px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("txtKozaNm") %></label>
	    <input type="hidden" name="hidKozaNm" value="<% = Request("txtKozaNm") %>"></td></tr>
	 <!-- 2014/05/27 削除
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>> <font color="white">発注締時間</font></td>
	    <td noWrap width="470px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("selHacchuShimeJikanList") %></label>
	    <input type="hidden" name="selHacchuShimeJikanList" value="<% = Request("selHacchuShimeJikanList") %>"></td></tr>
	 -->
	 <!-- 2014/05/27 追加 -->
	  <input type="hidden" name="selHacchuShimeJikanList" value="<% = Request("selHacchuShimeJikanList") %>">
	  <tr>
	  
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>> <font color="white">締日</font></td>
	    <td noWrap width="470px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidShimebiNm") %></label>
	    <input type="hidden" name="hidShimebiList" value="<% = Request("selShimebiList") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>> <font color="white">支払ｻｲﾄ</font></td>
	    <td noWrap width="470px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidShiharaiSiteNm") %></label>
	    <input type="hidden" name="hidShiharaiSiteList" value="<% = Request("selShiharaiSiteList") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>> <font color="white">支払日</font></td>
	    <td noWrap width="470px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidShiharaibiNm") %></label>
	    <% select case cstr(trim(Request("rdoShiharaiKbn")))%>
	    <% case "1"%>
	    &nbsp;<label>土日祝祭日前</label>
	    <% case "2"%>
	    &nbsp;<label>土日祝祭日明け</label>
	    <% case "0"%>
	    &nbsp;<label>土日祝祭日考慮しない</label>
	    <% end select %>
	    
	    <input type="hidden" name="hidShiharaibiList" value="<% = Request("selShiharaibiList") %>">
	    <input type="hidden" name="hidShiharaiKbnRdo" value="<% = Request("rdoShiharaiKbn") %>">
	    </td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>> <font color="white">支払方法</font></td>
	    <td noWrap width="470px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidShiharaiHouhouNm") %></label>
	    <input type="hidden" name="hidShiharaiHouhouList" value="<% = Request("selShiharaiHouhouList") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>> <font color="white">合計端数桁数</font></td>
	    <td noWrap width="470px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidGokeiHasuKetasuNm") %></label>
	    <input type="hidden" name="hidGokeiHasuKetasuList" value="<% = Request("selGokeiHasuKetasuList") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>> <font color="white">合計端数処理区分</font></td>
	    <td noWrap width="470px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidGokeiHasuKbnNm") %></label>
	    <input type="hidden" name="hidGokeiHasuKbnList" value="<% = Request("selGokeiHasuKbnList") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>> <font color="white">消費税区分</font></td>
	    <td noWrap width="470px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidShohizeiKbnNm") %></label>
	    <input type="hidden" name="hidShohizeiKbnList" value="<% = Request("selShohizeiKbnList") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>> <font color="white">消費税計算区分</font></td>
	    <td noWrap width="470px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidShohizeiKeisanKbnNm") %></label>
	    <input type="hidden" name="hidShohizeiKeisanKbnList" value="<% = Request("selShohizeiKeisanKbnList") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>> <font color="white">消費税端数桁数</font></td>
	    <td noWrap width="470px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidShohizeiHasuKetasuNm") %></label>
	    <input type="hidden" name="hidShohizeiHasuKetasuList" value="<% = Request("selShohizeiHasuKetasuList") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>> <font color="white">消費税端数処理区分</font></td>
	    <td noWrap width="470px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidShohizeiHasuKbnNm") %></label>
	    <input type="hidden" name="hidShohizeiHasuKbnList" value="<% = Request("selShohizeiHasuKbnList") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>> <font color="white">発注区分</font></td>
	    <td noWrap width="470px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidHacchuKbnNm") %></label>
	    <input type="hidden" name="hidHacchuKbnNm" value="<% = Request("hidHacchuKbnNm") %>">
	    <input type="hidden" name="hidHacchuKbn" value="<% = Request("hidHacchuKbn") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>> <font color="white">発注FAX番号1</font></td>
	    <td noWrap width="470px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidHacchuFaxNo1") %></label>
	    <input type="hidden" name="hidHacchuFaxNo1" value="<% = Request("hidHacchuFaxNo1") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>> <font color="white">発注FAX番号2</font></td>
	    <td noWrap width="470px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidHacchuFaxNo2") %></label>
	    <input type="hidden" name="hidHacchuFaxNo2" value="<% = Request("hidHacchuFaxNo2") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>> <font color="white">支払通知書明細区分</font></td>
	    <td noWrap width="470px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidShiharaituchishoKbnNm") %></label>
	    <input type="hidden" name="hidShiharaiKbnList" value="<% = Request("selShiharaiKbnList") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>> <font color="white">自社開始伝票番号</font></td>
	    <td noWrap width="470px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidJisyaDenpyoNo_Start") %></label>
	    <input type="hidden" name="hidJisyaDenpyoNo_Start" value="<% = Request("hidJisyaDenpyoNo_Start") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>> <font color="white">自社終了伝票番号</font></td>
	    <td noWrap width="470px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidJisyaDenpyoNo_End") %></label>
	    <input type="hidden" name="hidJisyaDenpyoNo_End" value="<% = Request("hidJisyaDenpyoNo_End") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>> <font color="white">自社最終伝票番号</font></td>
	    <td noWrap width="470px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidJisyaDenpyoNo_Last") %></label>
	    <input type="hidden" name="hidJisyaDenpyoNo_Last" value="<% = Request("hidJisyaDenpyoNo_Last") %>"></td></tr>

	  <tr><!--2006/09/21 追加   田中-->
	    <td HEIGHT="" bgcolor=<% = MASTER_TABLE_TITLE %>> <font color="white">伝票制御区分</font></td>
	    <td noWrap width="470px" height="" bgcolor="<% = MASTER_TABLE_FIELD %>">
	    &nbsp;<% =agstrDenpyoSeigyoKubun(request("hidDenpyoSeigyoKbn")) %><br>
		<div id="labelDenpyoSeigyoKubunDetail">
	    	<% = agstrDenpyoSeigyoKubunDetail(cint(Request("hidDenpyoSeigyoKbn"))) %>
		</div>
	    <input type="hidden" name="hidDenpyoSeigyoKbn" value="<% = Request("hidDenpyoSeigyoKbn") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>> <font color="white">相場品使用区分</font></td>
	    <td noWrap width="470px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
	    <%if request("hidSoubahin") = 0 then%>
	    &nbsp;<label>不可</label>
	    <%else%>
	    &nbsp;<label>可</label>
	    <%end if%>
	    <input type="hidden" name="hidSoubahin" value="<% = Request("hidSoubahin") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>> <font color="white">業者委任ﾌﾗｸﾞ</font></td>
	    <td noWrap width="470px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidIninNm") %></label>
	    <input type="hidden" name="hidInin" value="<% = Request("hidInin") %>"></td></tr>
	   <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>> <font color="white">自社仕入先コード</font></td>
	    <td noWrap width="470px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidJisyaCD") %></label>
	    <input type="hidden" name="hidJisyaCD" value="<% = Request("hidJisyaCD") %>"></td></tr>
	  <tr><!--2010/07/15 追加   樋野-->
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>> <font color="white">買掛締承認区分</font></td>
	    <td noWrap width="470px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidKsSyoninKbnNm") %></label>
	    <input type="hidden" name="hidKsSyoninKbn" value="<% = Request("hidKsSyoninKbn") %>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>> <font color="white">食材自動承認区分</font></td>
	    <td noWrap width="470px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><%=Request("hidAutoShoninKbnNm")%></label>
	    <input type="hidden" name="hidAutoShoninKbn" value="<%=Request("hidAutoShoninKbn")%>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>> <font color="white">マスタ単価自動反映区分</font></td>
	    <td noWrap width="470px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><%=Request("hidAutoMasutaKbnNm")%></label>
	    <input type="hidden" name="hidAutoMasutaKbn" value="<%=Request("hidAutoMasutaKbn")%>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>> <font color="white">店舗仕入単価設定区分</font></td>
	    <td noWrap width="470px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><%=Request("hidTenpoSiireTankaKbnNm")%></label>
	    <input type="hidden" name="hidTenpoSiireTankaKbn" value="<%=Request("hidTenpoSiireTankaKbn")%>"></td></tr>

	<%If CStr(SESSION("WK_ComCD")) = CON_KIGYOCD_HIROSHIMAEKIBEN Then%>			    
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>> <font color="white">センターフィー</font></td>
	    <td noWrap width="470px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<%If Request("hidCeneterFee") = 0 Then %>
			&nbsp;<label>対象外</label>
			<%Else %>
			&nbsp;<label>対象</label>
			<%End If %>
	    <input type="hidden" name="hidCeneterFee" value="<%=Request("hidCeneterFee")%>"></td></tr>
	   <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>> <font color="white">値引率</font></td>
	    <td noWrap width="470px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<%If Request("txtCenterFeeNebikiiritsu") <> "" Then %>
			&nbsp;<label><% = Formatnumber(Request("txtCenterFeeNebikiiritsu"),2,,,0)%>%
			<%Else %>
			&nbsp;
			<%End If %>
			</label>
	    <input type="hidden" name="txtCenterFeeNebikiiritsu" value="<%=Request("txtCenterFeeNebikiiritsu")%>"></td></tr>	  
	   <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>> <font color="white">企業食材</font></td>
	    <td noWrap width="470px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			&nbsp;<label><%=Request("hidCeneterFeeSyokuzaiNm")%></label>
	    <input type="hidden" name="hidCeneterFeeSyokuzaiCd" value="<%=Request("hidCeneterFeeSyokuzaiCd")%>">
	    <input type="hidden" name="hidCeneterFeeSyokuzaiNm" value="<%=Request("hidCeneterFeeSyokuzaiNm")%>"></td></tr>	
	<%End If %> 	     
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>> <font color="white">OBメンテ区分</font></td>
	    <td noWrap width="470px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><%=Request("hidOBMenteKbnNm")%></label>
	    <input type="hidden" name="hidOBMenteKbn" value="<%=Request("hidOBMenteKbn")%>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>> <font color="white">承認２重化使用フラグ</font></td>
	    <td noWrap width="470px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><%=Request("hidSyoninFlgNm")%></label>
	    <input type="hidden" name="hidSyoninFlg" value="<%=Request("hidSyoninFlg")%>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>> <font color="white">調整伝票出力店舗</font></td>
	    <td noWrap width="470px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><%=Request("hidDenpyoOutputTenpoNm")%></label>
	    <input type="hidden" name="hidDenpyoOutputTenpo" value="<%=Request("hidDenpyoOutputTenpo")%>"></td></tr>
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>> <font color="white">発注未使用区分</font></td>
	    <td noWrap width="470px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><%=Request("hidHattyuUseKbnNm")%></label>
	    <input type="hidden" name="hidHattyuUseKbn" value="<%=Request("hidHattyuUseKbn")%>"></td></tr>
	  <!-- 2014/05/27 削除
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>> <font color="white">店舗単価強制自動反映区分</font></td>
	    <td noWrap width="470px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><%=Request("hidTenpoTankaHaneiKbnNm")%></label>
	    </td></tr>
	  -->
	  <!-- 2014/05/27 追加 -->
	  <input type="hidden" name="hidTenpoTankaHaneiKbn" value="<%=Request("hidTenpoTankaHaneiKbn")%>">
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>> <font color="white">伝票単価制御区分</font></td>
	    <td noWrap width="470px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><%=Request("hidDenpyoTankaSeigyoKbnNm")%></label>
	    <input type="hidden" name="hidDenpyoTankaSeigyoKbn" value="<%=Request("hidDenpyoTankaSeigyoKbn")%>"></td></tr>
	  <!-- 2014/06/13 追加 -->
	  <tr>
	    <td HEIGHT="26px" bgcolor=<% = MASTER_TABLE_TITLE %>> <font color="white">食材自動切換区分</font></td>
	    <td noWrap width="470px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><%=Request("hidShokuzaiJidoKirikaeKbnNm")%></label>
        <%
        If Request("hidShokuzaiJidoKirikaeKbn") = "" Then
        %>
	        <input type="hidden" name="hidShokuzaiJidoKirikaeKbn" value="0">
        <%
        Else
        %>
	        <input type="hidden" name="hidShokuzaiJidoKirikaeKbn" value="<%=Request("hidShokuzaiJidoKirikaeKbn")%>">
        <%
        End If
        %>
	    </td>
	  </tr>
	</table>
	<p>
	<table align="center" border="0" cellPadding="0" cellSpacing="2" width="350px">
	  <td NOWRAP align="center">
		<input type="button" value="<% = agstrButtonNM %>" style="HEIGHT: 25px; WIDTH: 110px" onclick="if (afChkKakunin()){frmKoushin.hidPhase.value=<% = Request("hidPhase") %>;frmKoushin.submit();}" id="button1" name="button1"></td>
	  <td NOWRAP align="center">
		<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="button2" name="subBack"></td>
	</table>
	<input type="hidden" name="hidHacchuShimeJikan1" value="<% = Request("hidHacchuShimeJikan1") %>">
	<input type="hidden" name="hidHacchuShimeJikan2" value="<% = Request("hidHacchuShimeJikan2") %>">
	<input type="hidden" name="hidHacchuShimeJikan3" value="<% = Request("hidHacchuShimeJikan3") %>">
	<input type="hidden" name="hidHacchuShimeJikan4" value="<% = Request("hidHacchuShimeJikan4") %>">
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
'*  更新履歴　: 2000/02/26 Ver 001 版数を001とする  by 中本
'************************************************************************

	afTourokuChk = true
	
	call cfConnectDatabase
	
	'データ重複チェック
	xStr ="select 仕入先CD from M_企業仕入先" 
	xStr = xStr & " where 企業CD = " & Request("hidKigyoCd") & " and 仕入先CD = " & Request("hidShiiresakiCd")  
	objRS.Open xStr,objConn
	if objRS.EOF=false then
		afTourokuChk = false
		%>
		<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%"><tr align="center"><td NOWRAP align="center">
		<center><font color="red"><strong>仕入先コード「<% = Request("hidShiiresakiCd") %>」はすでに登録済みです</strong></font>
		<p>
		</center>
		</td></tr></table>
		</body>
		</html>
		<%
	end if
	objRS.Close
	Set objRS = Nothing
	objConn.Close
	Set objConn = Nothing
	
	'自社仕入先CD重複確認ﾁｪｯｸ
	if Request("hidJisyaCD") <> "" then
		xStr = ""
		xStr = xStr & " SELECT 自社仕入先CD FROM M_企業仕入先"
		xStr = xStr & " WHERE 企業CD = " & Request("hidKigyoCd")
		xStr = xStr & " AND 自社仕入先CD = '" & Request("hidJisyaCD") & "'"
		xStr = xStr & " AND 仕入先CD <> '" & Request("hidShiiresakiCd") & "'"		
	
		Select Case cfGetSearchData(xStr,apJufukuCd,true)
			case SQL_NG
				call csOutputLogTxt(Err.Number, "afTourokuChk(kakunin.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf400")
				%>
				<body>
				<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%"><tr align="center"><td NOWRAP align="center">
				<center><font color="red"><strong>データベースエラー(管理者に問い合わせてください)</strong></font>
				</center>
				</td></tr></table>
				</body>
				</html>
				<%
				afKoushinChk = false
				exit function
			case SQL_DATA_NONE
				apJufukuCd = ""
		end select
	else
		apJufukuCd = ""
	end if	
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
'*  更新履歴　: 2000/02/26 Ver 001 版数を001とする  by 中本
'************************************************************************

	afKoushinChk = true
	
	call cfConnectDatabase
	
	'データ削除チェック
	xStr ="select 仕入先CD from M_企業仕入先" 
	xStr = xStr & " where 企業CD = " & Request("hidKigyoCd") & " and 仕入先CD = " & Request("hidShiiresakiCd")  
	objRS.Open xStr,objConn
	if objRS.EOF then
		afKoushinChk = false
		%>
		<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%"><tr align="center"><td NOWRAP align="center">
		<center><font color="red"><strong>仕入先コード「<% = Request("hidShiiresakiCd") %>」は、ユーザにより<br>
		すでにデータが削除されてます</strong></font>
		</center>
		</td></tr></table>
		</body>
		</html>
		<%
	end if
	objRS.Close
	Set objRS = Nothing
	objConn.Close
	Set objConn = Nothing
	
	'自社仕入先CD重複確認ﾁｪｯｸ
	if Request("hidJisyaCD") <> "" then
		xStr = ""
		xStr = xStr & " SELECT 自社仕入先CD FROM M_企業仕入先"
		xStr = xStr & " WHERE 企業CD = " & Request("hidKigyoCd")
		xStr = xStr & " AND 自社仕入先CD = '" & Request("hidJisyaCD") & "'"
		xStr = xStr & " AND 仕入先CD <> '" & Request("hidShiiresakiCd") & "'"		
	
		Select Case cfGetSearchData(xStr,apJufukuCd,true)
			case SQL_NG
				call csOutputLogTxt(Err.Number, "afKoushinChk(kakunin.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf400")
				%>
				<body>
				<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%"><tr align="center"><td NOWRAP align="center">
				<center><font color="red"><strong>データベースエラー(管理者に問い合わせてください)</strong></font>
				</center>
				</td></tr></table>
				</body>
				</html>
				<%
				afKoushinChk = false
				exit function
			case SQL_DATA_NONE
				apJufukuCd = ""
		end select
	else
		apJufukuCd = ""
	end if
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
'*  更新履歴　: 2000/02/27 Ver 001 版数を001とする  by 中本
'************************************************************************

	afDelChk = true
	
	call cfConnectDatabase
	
	'データ削除チェック
	xStr ="select 仕入先CD from M_企業仕入先" 
	xStr = xStr & " where 企業CD = " & Request("hidKigyoCd") & " and 仕入先CD = " & Request("hidShiiresakiCd")  
	objRS.Open xStr,objConn
	if objRS.EOF then
		afDelChk = false
		%>
		<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%"><tr align="center"><td NOWRAP align="center">
		<center><font color="red"><strong>仕入先コード「<% = Request("hidShiiresakiCd") %>」は、ユーザにより<br>
		すでにデータが削除されてます</strong></font>
		</center>
		</td></tr></table>
		</body>
		</html>
		<%
	end if
	objRS.Close
	Set objRS = Nothing
	objConn.Close
	Set objConn = Nothing
end function
%>
<%
function asSoubahin()
'************************************************************************
'*  関数名　　: function asSoubahin() 
'*  版数　　　: 001
'*  機能概要　: 相場品データのチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/12/13 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apstrsql
Dim apstrTemp

	if request("hidSoubahin") = 0 then
		asSoubahin = false
		apstrsql = "select 企業CD from VM_企業店舗食材 "
		apstrsql = apstrsql & " where 企業CD = " & Request("hidKigyoCd") & ""
		'仕入先をWhere条件に追加 2002/02/20 yamamura ---s
		apstrsql = apstrsql & " and (仕入先CD = " & Request("hidShiiresakiCd") & ""
		apstrsql = apstrsql & " or 新仕入先CD = " & Request("hidShiiresakiCd") & ")"
		'仕入先をWhere条件に追加 2002/02/20 yamamura ---e
		apstrsql = apstrsql & " and 相場品区分 = 2"
		apstrsql = apstrsql & " and 諸口区分 <> 1"
	
		if cfGetSearchData(apstrsql,apstrTemp,true) = SQL_SUCCESS then
			%>
			<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%"><tr align="center"><td NOWRAP align="center">
			<center><font color="red"><strong>相場品の食材が既に存在しているため<br>相場品使用区分を不可にする事はできません</strong></font>
			</center>
			</td></tr></table>
			</body>
			</html>
			<%
			exit function
		end if
	end if	
	asSoubahin = true
end function
%>