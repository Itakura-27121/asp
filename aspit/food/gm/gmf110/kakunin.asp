<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_core.asp"-->
<%
'************************************************************************
'*  ファイル名　  : kakunin.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 仕入先マスタのデータ更新を確認
'*  備考　　　　　:
'*  更新履歴　　　: 2001/02/05 Ver 001 版数を001とする  by 田中
'*  更新履歴　	　: 2009/01/20 Rev 9.1.20 項目『FDB使用区分』『FDB担当窓口ﾒｰﾙｱﾄﾞﾚｽ』追加、新規・複写時の戻り先バグ修正 by 大庭
'*  更新履歴　　　: 2009/05/29 Rev 9.5.29 項目『Finet使用区分』追加 by 土井
'*                : 2011/05/18 Rev 11.5.18 ユーザー項目変更申請対応 by 江崎
'*  　　　　　　　: 2012/10/11 Rev 12.10.1 掲示板ﾒｰﾙ送信対応 by 井上
'*                : Rev 15.7.14 No.14_037 各種メール受信設定 メール送信設定ボタンの削除 by 福岡
'*                : Rev 16.10.13 No.16_044 SFTPでのデータ連携 by 力久
'*                : Rev 17.3.2  レスポンス対応（銀行・銀行支店セレクトをajaxにて処理）WITH(NOLOCK)追加 by 酒匂
'*                : Rev 19.3.14 No.18_015 軽減税率対応(s-57) 適格請求書発行事業者登録番号、代表消費税率区分追加 by田原
'*                : Rev 23.5.31　V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190） by 森口
'*                : Rev 24.1.16　V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 伊藤
'*                : Rev 24.9.30 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257） by 高柳
'************************************************************************
Const CON_DEBUG="Debug"
'Const CON_DEBUG=""

Const INITIALS_SEIKYUSYO_HAKKOU_ZIGYOSYA_NO = "T"
%>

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
//-->
</SCRIPT>
<%
	
	Dim agstrButtonNM			'フォームボタン名(value)
    Dim apintPhase
	Dim agstrMessage            '登録・更新時明細上表示メッセージ
	'メイン
	call asMain
	call cfCloseDatabase
	
Sub asMain()
    Dim xMsg

	'セッションチェック
	if not cfSessionChk then exit sub
	'call cfConnectDatabase
	'ﾃﾞｰﾀﾍﾞｰｽ接続
	if Not(cfConnectDatabase) then
		'ｴﾗｰﾛｸﾞ出力
		call csOutputLogTxt(err.number, "asMain(kakunin.asp):ﾃﾞｰﾀﾍﾞｰｽ接続失敗", "Error","gmf110")
		call asDispHTML(99)
		exit sub
	end if
	
	'フェイズ設定
	apintPhase = cfTryCLng(Request("hidPhase"), 0)						
	
	select case apintPhase
	case 7
	'削除
		'データチェック
		if not afDelChk then exit sub
		xMsg="以下の内容を削除しますか？"
		agstrButtonNM = "削除"
	case 8
	'新規登録
		'データチェック
		if not afTourokuChk then exit sub
		xMsg = agstrMessage
		agstrButtonNM = "登録"
	case 9
	'更新
		'データチェック
		if not afKoushinChk then exit sub
		xMsg = agstrMessage
		agstrButtonNM = "更新"
	End select
	
%>
<body>
	<table BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%>
	<tr align=center><td NOWRAP align=center>
	<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
		<p><center><font color=red><b><%=xMsg%></b></font></center>
		<%if apintPhase=8 then  '新規登録%>
		<input type="hidden" name="hidPhase" value="3">
		<%else%>
		<input type="hidden" name="hidPhase" value="1">
		<%end if%>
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
'*  更新履歴　: 2001/02/05 Ver 001 版数を001とする  by 田中
'*  更新履歴　: 2009/01/20 Rev 9.1.20 項目『FDB使用区分』『FDB担当窓口ﾒｰﾙｱﾄﾞﾚｽ』追加 by 大庭
'*  　　　　　: 2009/05/29 Rev 9.5.29 項目『Finet使用区分』追加 by 土井
'*  　　　　　: 2012/10/11 Rev 12.10.1 項目『お知らせﾒｰﾙ送信設定』の項目名変更
'*            :                        明細幅の調整                            by 井上
'*            : Rev 15.7.14 No.14_037 各種メール受信設定 メール送信設定ボタンの削除 by 福岡
'*            : Rev 16.10.13 No.16_044 SFTPでのデータ連携 by 力久
'*            : Rev 19.3.14 No.18_015 軽減税率対応(s-57) 適格請求書発行事業者登録番号、代表消費税率区分追加 by田原
'*            : Rev 23.5.31　V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190） by 森口
'*            : Rev 24.1.16　V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 伊藤
'*            : Rev 24.9.30 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257） by 高柳
'************************************************************************
	Dim apstrJidoStr		'Aspitからのお知らせを自動登録する/しない文字列

	'HTML作成
	%>
	<table width="587px" align="center" border="1" cellspacing="1" cellpadding="1" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
	bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	<tr height="26px">
	    <td width="180px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color=white>仕入先コード</font></td>
	    <td nowrap height="27px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtShiiresakiCd") %></label>
			<input type="hidden" name=hidShiiresakiCd value="<% = Request("txtShiiresakiCd") %>"></td></tr>
	<tr height="26px">
	    <td bgcolor=<% = MASTER_TABLE_TITLE %>><font color=white>仕入先名称</font></td>
	    <td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtShiiresakiNm") %></label>
			<input type="hidden" name=hidShiiresakiNm value="<% = Request("txtShiiresakiNm") %>"></td></tr>
	<tr height="26px">
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">仕入先カナ名称</font></td>
		<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtShiiresakiKana") %></label>
			<input type="hidden" name="hidShiiresakiKana" value="<% = Request("txtShiiresakiKana") %>"></td></tr>
	<tr height="26px">
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">仕入先略称</font></td>
		<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtShiiresakiRyaku") %></label>
			<input type="hidden" name="hidShiiresakiRyaku" value="<% = Request("txtShiiresakiRyaku") %>"></td></tr>
	<tr height="26px">
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">代表者名</font></td>
		<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtDaihyoNm") %></label>
			<input type="hidden" name="hidDaihyoNm" value="<% = Request("txtDaihyoNm") %>"></td></tr>
	<tr height="26px">
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">所在地郵便番号</font></td>
		<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtPostNo") %></label>
			<input type="hidden" name="hidPostNo" value="<% = Request("txtPostNo") %>"></td></tr>
	<tr height="26px">
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">所在地１</font></td>
		<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtAddress1Nm") %></label>
			<input type="hidden" name="hidAddress1Nm" value="<% = Request("txtAddress1Nm") %>"></td></tr>
	<tr height="26px">
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">所在地２</font></td>
		<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtAddress2Nm") %></label>
			<input type="hidden" name="hidAddress2Nm" value="<% = Request("txtAddress2Nm") %>"></td></tr>
	<tr height="26px">
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">電話番号</font></td>
		<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtTelNo") %></label>
			<input type="hidden" name="hidTelNo" value="<% = Request("txtTelNo") %>"></td></tr>
	<tr height="26px">
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">FAX番号</font></td>
		<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtFaxNo") %></label>
			<input type="hidden" name="hidFaxNo" value="<% = Request("txtFaxNo")%>"></td></tr>
	<tr height="26px">
	    <td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">ASP担当窓口</font></td>
	    <td nowrap width="382px" height=27px bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtAspTantou") %></label>
			<input type="hidden" name="hidAspTantou" value="<% = Request("txtAspTantou") %>"></td></tr>
	<tr height="26px">
	    <td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">ASP担当窓口連絡先</font></td>
	    <td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtAspRenrakusaki") %></label>
			<input type="hidden" name="hidAspRenrakusaki" value="<% = Request("txtAspRenrakusaki") %>"></td></tr>
	<tr height="26px">
	    <td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ</font></td>
	    <td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtAspMail") %></label>
			<input type="hidden" name="hidAspMail" value="<% = Request("txtAspMail") %>"></td></tr>
	<tr height="26px">
	    <td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">ASP担当窓口副窓口</font></td>
	    <td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtAspSubTantou") %></label>
			<input type="hidden" name="hidAspSubTantou" value="<% = Request("txtAspSubTantou") %>"></td></tr>
	<tr height="26px">
	    <td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">ASP担当窓口副窓口連絡先</font></td>
	    <td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtAspSubRenrakusaki") %></label>
			<input type="hidden" name="hidAspSubRenrakusaki" value="<% = Request("txtAspSubRenrakusaki") %>"></td></tr>
	<tr height="26px">
	    <td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">ASP担当窓口副窓口ﾒｰﾙｱﾄﾞﾚｽ</font></td>
	    <td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtAspSubMail") %></label>
			<input type="hidden" name="hidAspSubMail" value="<% = Request("txtAspSubMail") %>"></td></tr>
	<tr height="26px">
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">取引銀行</font></td>
		<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("hidGinkoNm") %></label>
			<input type="hidden" name="hidGinkoCd" value="<% = Request("selGinkoCdList") %>"></td></tr>
	<tr height="26px">
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">取引銀行支店</font></td>
		<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("hidShitenNm") %></label>
			<input type="hidden" name="hidGinkoshitenCd" value="<% = Request("selShitenCdList") %>"></td></tr>
	<tr height="26px">
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">預金種別</font></td>
		<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("hidYokinNm") %></label>
			<input type="hidden" name="hidselYokinList" value="<% = Request("selYokinList") %>"></td></tr>
	<tr height="26px">
	    <td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">口座番号</font></td>
	    <td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtKouzaNo") %></label>
			<input type="hidden" name="hidKouzaNo" value="<% = Request("txtKouzaNo") %>"></td></tr>
	<tr height="26px">
	    <td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">口座名</font></td>
	    <td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtKouzaNm") %></label>
			<input type="hidden" name="hidKouzaNm" value="<% = Request("txtKouzaNm") %>"></td></tr>
    <tr height="26px">
        <td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">適格請求書発行事業者登録番号</font></td>
        <td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>
            <%if Request("txtSeikyusyoHakkouZigyosyaNo") <> "" then	%>
                &nbsp;<label><%=INITIALS_SEIKYUSYO_HAKKOU_ZIGYOSYA_NO%><% = Request("txtSeikyusyoHakkouZigyosyaNo") %></label>
		    <%end if%>
            <input type="hidden" name="hidSeikyusyoHakkouZigyosyaNo" value="<%=Request("txtSeikyusyoHakkouZigyosyaNo")%>">
		</td>
    </tr>
    <tr height="26px">
        <td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">代表消費税率区分</font></td>
        <td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>
            <%	if Request("radDaihyoTaxRateKubun") = "0" then %>
                &nbsp;<label>軽減税率</label>
            <%	else %>
                &nbsp;<label>標準税率</label>
		    <%	end if %>
            <input type="hidden" name="hidDaihyoTaxRateKubun" value="<%=Request("radDaihyoTaxRateKubun")%>">
		</td>
    </tr>
	<tr height="26px">
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">合計端数桁数</font></td>
		<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("hidHasuuketaNm") %></label>
			<input type="hidden" name="hidselHasuuketaList" value="<% = Request("selHasuuketaList") %>"></td></tr> 
	<tr height="26px">
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">合計端数処理区分</font></td>
		<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("hidHasuusyoriNm") %></label>
			<input type="hidden" name="hidselHasuusyoriList" value="<% = Request("selHasuusyoriList") %>"></td></tr> 
	<tr height="26px">
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">消費税区分</font></td>
		<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("hidZeiNm") %></label>
			<input type="hidden" name="hidselZeiList" value="<% = Request("selZeiList") %>"></td></tr>  
	<tr height="26px">
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">消費税計算区分</font></td>
		<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("hidZeikeisanNm") %></label>
			<input type="hidden" name="hidselZeikeisanList" value="<% = Request("selZeikeisanList") %>"></td></tr>    	
	<tr height="26px">
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">消費税端数桁数</font></td>
		<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("hidZeiketaNm") %></label>
			<input type="hidden" name="hidselZeiketaList" value="<% = Request("selZeiketaList") %>"></td></tr> 
	<tr height="26px">
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">消費税端数処理区分</font></td>
		<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("hidZeisyoriNm") %></label>
			<input type="hidden" name="hidselZeisyoriList" value="<% = Request("selZeisyoriList") %>"></td></tr> 
	<tr height="26px">
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">発注区分</font></td>
		<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("hidHattyuNm") %></label>
			<input type="hidden" name="hidselHattyuList" value="<% = Request("selHattyuList") %>"></td></tr>  
	<tr height="26px">
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">TOHO連携受注ファイル形式区分</font></td>
		<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("hidJyutyuFileKbnNm") %></label>
			<input type="hidden" name="hidJyutyuFileKbn" value="<% = Request("hidJyutyuFileKbn") %>"></td></tr>  
	<tr height="26px">
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">FTPｴﾗｰ送信区分</font></td>
		<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("hidFtpErrorNm") %></label>
			<input type="hidden" name="hidFtpError" value="<% = Request("hidFtpError") %>"></td></tr>  
	<tr height="26px">
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">発注FAX番号1</font></td>
		<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtHattyuFax1") %></label>
			<input type="hidden" name="hidHattyuFax1" value="<% = Request("txtHattyuFax1") %>"></td></tr>  
	<tr height="26px">
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">発注FAX番号2</font></td>
		<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtHattyuFax2") %></label>
			<input type="hidden" name="hidHattyuFax2" value="<% = Request("txtHattyuFax2") %>"></td></tr>  
	<tr height="26px">
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">支払通知書明細区分</font></td>
		<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("hidMeisaiNm") %></label>
			<input type="hidden" name="hidselMeisaiList" value="<% = Request("selMeisaiList") %>"></td></tr>    	
	<tr height="26px">
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">自社開始伝票番号</font></td>
		<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtKaishiNo") %></label>
			<input type="hidden" name="hidKaishiNo" value="<% = Request("txtKaishiNo") %>"></td></tr>
	<tr height="26px">
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">自社終了伝票番号</font></td>
		<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtSyuryoNo") %></label>
			<input type="hidden" name="hidSyuryoNo" value="<% = Request("txtSyuryoNo") %>"></td></tr>
	<tr height="26px">
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">自社最終伝票番号</font></td>
		<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtSaisyuNo") %></label>
			<input type="hidden" name="hidSaisyuNo" value="<% = Request("txtSaisyuNo") %>"></td></tr>
	<tr height="26px">
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">ﾌｧｲﾙ出力先区分</font></td>
		<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("hidFileOutputKubunNm") %></label>
			<input type="hidden" name="hidFileOutputKubunNm_Kakunin" value="<% cwStr(Request("hidFileOutputKubunNm")) %>">
			<input type="hidden" name="hidFileOutputKubun_Kakunin" value="<% cwStr(Request("hidFileOutputKubun")) %>"></td></tr>
	<tr height="26px">
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">受注データサーバーパス</font></td>
		<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtJyutyusv") %></label>
			<input type="hidden" name="hidJyutyusv" value="<% = Request("txtJyutyusv") %>"></td></tr>	    		       
	<tr height="26px">
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">受注データローカルパス</font></td>
		<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtJyutyulocal") %></label>
			<input type="hidden" name="hidJyutyulocal" value="<% = Request("txtJyutyulocal") %>"></td></tr>
	<tr height="26px">
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">出庫データサーバーパス</font></td>
		<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtSyukkosv") %></label>
			<input type="hidden" name="hidSyukkosv" value="<% = Request("txtSyukkosv") %>"></td></tr>
	<tr height="26px">
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">出庫データローカルパス</font></td>
		<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtSyukkolocal") %></label>
			<input type="hidden" name="hidSyukkolocal" value="<% = Request("txtSyukkolocal") %>"></td></tr>
	<tr height="26px">
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">支払データサーバーパス</font></td>
		<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtShiharaisv") %></label>
			<input type="hidden" name="hidShiharaisv" value="<% = Request("txtShiharaisv") %>"></td></tr>
	<tr height="26px">
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">支払データローカルパス</font></td>
		<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtShiharailocal") %></label>
			<input type="hidden" name="hidShiharailocal" value="<% = Request("txtShiharailocal") %>"></td></tr>
	<tr height="26px">
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">食材データサーバーパス</font></td>
		<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtSyokuzaisv") %></label>
			<input type="hidden" name="hidSyokuzaisv" value="<% = Request("txtSyokuzaisv") %>"></td></tr>
	<tr height="26px">
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">食材データローカルパス</font></td>
		<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtSyokuzailocal") %></label>
			<input type="hidden" name="hidSyokuzailocal" value="<% = Request("txtSyokuzailocal") %>"></td></tr>
			<input type="hidden" name="hidJusinPath" value="<%=Request("hidJusinPath")%>">
			<input type="hidden" name="hidSousinPath" value="<%=Request("hidSousinPath")%>">
	<tr height="26px">
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">食の安心情報サービス</font></td>
		<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("hidFDBKbnNm") %></label>
			<input type="hidden" name="hidFDBKbn" value="<% = Request("hidFDBKbn") %>"></td></tr>  
	<tr height="26px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">FDB担当窓口ﾒｰﾙｱﾄﾞﾚｽ</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("txtFDBMail") %></label>
			<input type="hidden" name="hidFDBMail" style="HEIGHT:22px;WIDTH:270px" maxlength="50" value="<%=request("txtFDBMail")%>">
		</td></tr>	
	<tr height="26px">
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">FDB加入</font></td>
		<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("hidFinetKbnNm") %></label>
			<input type="hidden" name="hidFinetKbn" value="<% = Request("hidFinetKbn") %>"></td></tr>  
	<tr height="26px">
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">営業所無しユーザ全営業所操作ﾌﾗｸﾞ</font></td>
        <td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>
		    <% if Request("chkNoEigyoUserAllOperationFlg") then %>
		        &nbsp;<label>営業所ログイン指定無しの場合、全営業所を参照可とする</label>
		        <input type="hidden" name="chkNoEigyoUserAllOperationFlg" value="1">
		    <% else %>
		        &nbsp;<label>営業所ログイン指定無しの場合、全営業所を参照可としない</label>
		        <input type="hidden" name="chkNoEigyoUserAllOperationFlg" value="0">
		    <%	end if %>
        </td>
	</tr>  
	<tr height="26px">
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">利用規約ページ表示区分</font></td>
		<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>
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
	<tr height="26px">	
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">電子帳簿利用設定(納品明細書)</font></td>
		<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>
<%              If CLng(Request("radDensiChoboRiyouSetteiNouhin")) = 0 Then%>
                    &nbsp;<label>利用しない</label>
<%              Else %>
                    &nbsp;<label>利用する</label>
<%              End If %>
			<input type="hidden" name="radDensiChoboRiyouSetteiNouhin" value="<% = Request("radDensiChoboRiyouSetteiNouhin") %>">
		</td>
	</tr>
	<tr height="26px">	
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">電子帳簿利用開始年月(納品明細書)</font></td>
		<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %>>
			&nbsp;<label>
<%              If CLng(Request("radDensiChoboRiyouSetteiNouhin")) = 0 Then%>       
<%              ElseIf CStr(request("hidDensiChoboStartYMNouhin")) <> "" Then %>
                    <% = Left(CStr(request("hidDensiChoboStartYMNouhin")),4)%>年 &nbsp; <% = Right(CStr(Request("hidDensiChoboStartYMNouhin")),2) %>月
<%              End If %>
			</label>
            <input type="hidden" name="hidDensiChoboStartYMNouhin" value="<% = CStr(request("hidDensiChoboStartYMNouhin"))%>" />
		</td>
	</tr>
	<tr height="26px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"colspan="2" align="center"><font color="white">緊急連絡先</font></td>
	</tr>
	<tr height="26px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">【緊急】FAX</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("txtKinkyuFax") %></label>
			<input type="hidden" name="hidKinkyuFax" value="<% = Request("txtKinkyuFax") %>"></td></tr>
	<tr height="26px">
	    <td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">【緊急】担当窓口</font></td>
	    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("txtKinkyuTanto") %></label>
			<input type="hidden" name="hidKinkyuTanto" value="<% = Request("txtKinkyuTanto") %>"></td></tr> 
	<tr height="26px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">【緊急】電話番号</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("txtKinkyuTelNo") %></label>
			<input type="hidden" name="hidKinkyuTelNo" value="<% = Request("txtKinkyuTelNo") %>"></td></tr>
	<tr height="26px">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">【緊急】ﾒｰﾙｱﾄﾞﾚｽ</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("txtKinkyuMail") %></label>
			<input type="hidden" name="hidKinkyuMail"value="<% = Request("txtKinkyuMail") %>"></td></tr> 
	</table>
	
	<table align="center" border="0" cellpadding="0" cellspacing="2" width="587px">
	<tr height="26px">
		<td nowrap colspan = 2>
		
			<%	if agstrButtonNM <> "削除" then %>
				<%	if Request("chkOshirase") = "1" then %>
	
						<font color="red">ASPITからのお知らせを自動登録する</font>
				<%	else %>
						<font color="red">ASPITからのお知らせを自動登録しない</font>
				<%	end if %>
			<%	end if %>			
		
		</td></tr>
	</table>

	<input type="hidden" name="hidHaneiFlg" value="<% = Request("hidHaneiFlg") %>">
	<input type="hidden" name="hidKinkyuID" value="<% = Request("hidKinkyuID") %>">
	<input type="hidden" name="chkOshirase" value="<% = Request("chkOshirase") %>">
	<!--<input type="hidden" name="hidJidoIns" value="<% = Request("chkJidoIns") %>"> -->
	<input type="hidden" name="hidSinseiShiiresakiCD" value="<% = Request("hidSinseiShiiresakiCD") %>">
	<input type="hidden" name="hidSinseiShiiresakiNm" value="<% = Request("hidSinseiShiiresakiNm") %>">
	<input type="hidden" name="hidSinseiShiiresakiKana" value="<% = Request("hidSinseiShiiresakiKana") %>">
	<input type="hidden" name="hidSinseiShiiresakiRyaku" value="<% = Request("hidSinseiShiiresakiRyaku") %>">
	
	<p>
	<table align=center border=0 cellPadding=0 cellSpacing=2 width="340px">
	<tr height="26px"><td align=center>
		<input type="button" value="<% = agstrButtonNM %>" style="HEIGHT: 25px; WIDTH: 110px"
		onclick= "frmKoushin.hidPhase.value=<% = apintPhase %>;frmKoushin.submit();" id="button1" name="button1"></td>
	<td align=center>
		<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="button2" name="button2"></td></tr>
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
'*  更新履歴　: 2001/02/05 Ver 001 版数を001とする  by 田中
'*            : Rev 15.7.14 No.14_037 各種メール受信設定 メール送信設定ボタンの削除 by 福岡
'*            : Rev 17.3.2  レスポンス対応（銀行・銀行支店セレクトをajaxにて処理）WITH(NOLOCK)追加 by 酒匂
'*            : Rev 19.3.14 No.18_015 軽減税率対応(s-57) 適格請求書発行事業者登録番号、代表消費税率区分追加 by田原
'*            : Rev 24.1.16　V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 伊藤
'*            : Rev 24.9.30 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257） by 高柳
'************************************************************************

	afTourokuChk = false
	
	'ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ ---s
	'call csOutputLogTxt(err.number, "afTourokuChk(kakunin.asp):登録ﾁｪｯｸ", CON_DEBUG,"gmf110")
	'ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ ---e	
	
	'データ重複チェック
	xStr = "select 仕入先CD from M_仕入先 WITH(NOLOCK) where 仕入先CD = " & Request("txtShiiresakiCd")
	
	objRS.Open xStr,objConn,3
	
	if err<>0 then
		'ｴﾗｰﾛｸﾞ出力
		call csOutputLogTxt(err.number, "afTourokuChk(kakunin.asp):[" & ERR.DESCRIPTION & "]", "Error","gmf110")
		call asDispHTML(99)
		exit function
	end if
	
	if objRS.EOF = false then
%>
<body>
	<table border=0 cellspacing=0 cellpadding=0 align=center height=100% width=100%>
	<tr align=center><td nowrap align=center>
	<center><font color=red ><strong>仕入先コード「<% = Request("txtShiiresakiCd") %>」はすでに登録済みです</strong></font>
	<p>
	<form action="meisai.asp" method="post" target="fraMeisai" id="form1" name="frmJuhuku">
		<input type="hidden" name="hidPhase" value="3">
		<input type="hidden" name="hidShiiresakiCd" value="<% = Request("txtShiiresakiCd") %>">
		<input type="hidden" name="hidShiiresakiNm" value="<% = Request("txtShiiresakiNm") %>">
		<input type="hidden" name="hidShiiresakiKana" value="<% = Request("txtShiiresakiKana") %>">
		<input type="hidden" name="hidShiiresakiRyaku" value="<% = Request("txtShiiresakiRyaku") %>">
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
		<input type="hidden" name="hidGinkoCd" value="<% = Request("selGinkoCdList") %>">
		<input type="hidden" name="hidGinkoshitenCd" value="<% = Request("selShitenCdList") %>">
		<input type="hidden" name="hidselYokinList" value="<% = Request("selYokinList") %>">
		<input type="hidden" name="hidKouzaNo" value="<% = Request("txtKouzaNo") %>">
		<input type="hidden" name="hidKouzaNm" value="<% = Request("txtKouzaNm") %>">
        <input type="hidden" name="hidSeikyusyoHakkouZigyosyaNo" value="<% = Request("txtSeikyusyoHakkouZigyosyaNo") %>">
        <input type="hidden" name="hidDaihyoTaxRateKubun" value="<% = Request("radDaihyoTaxRateKubun") %>">
		<input type="hidden" name="hidselHasuuketaList" value="<% = Request("selHasuuketaList") %>">
		<input type="hidden" name="hidselHasuusyoriList" value="<% = Request("selHasuusyoriList") %>">
		<input type="hidden" name="hidselZeiList" value="<% = Request("selZeiList") %>">
		<input type="hidden" name="hidselZeikeisanList" value="<% = Request("selZeikeisanList") %>">
		<input type="hidden" name="hidselZeiketaList" value="<% = Request("selZeiketaList") %>">
		<input type="hidden" name="hidselZeisyoriList" value="<% = Request("selZeisyoriList") %>">
		<input type="hidden" name="hidselHattyuList" value="<% = Request("selHattyuList") %>">
		<input type="hidden" name="hidJyutyuFileKbn" value="<% = Request("hidJyutyuFileKbn") %>">
		<input type="hidden" name="hidFtpError" value="<% = Request("hidFtpError") %>">
		<input type="hidden" name="hidHattyuFax1" value="<% = Request("txtHattyuFax1") %>">
		<input type="hidden" name="hidHattyuFax2" value="<% = Request("txtHattyuFax2") %>">
		<input type="hidden" name="hidselMeisaiList" value="<% = Request("selMeisaiList") %>">
		<input type="hidden" name="hidKaishiNo" value="<% = Request("txtKaishiNo") %>">
		<input type="hidden" name="hidSyuryoNo" value="<% = Request("txtSyuryoNo") %>">
		<input type="hidden" name="hidSaisyuNo" value="<% = Request("txtSaisyuNo") %>">
		<input type="hidden" name="hidJyutyusv" value="<% = Request("txtJyutyusv") %>">
		<input type="hidden" name="hidJyutyulocal" value="<% = Request("txtJyutyulocal") %>">
		<input type="hidden" name="hidSyukkosv" value="<% = Request("txtSyukkosv") %>">
		<input type="hidden" name="hidSyukkolocal" value="<% = Request("txtSyukkolocal") %>">
		<input type="hidden" name="hidShiharaisv" value="<% = Request("txtShiharaisv") %>">
		<input type="hidden" name="hidShiharailocal" value="<% = Request("txtShiharailocal") %>">
		<input type="hidden" name="hidSyokuzaisv" value="<% = Request("txtSyokuzaisv") %>">
		<input type="hidden" name="hidSyokuzailocal" value="<% = Request("txtSyokuzailocal") %>">
		<input type="hidden" name="hidJusinPath" value="<%=Request("hidJusinPath")%>">
		<input type="hidden" name="hidSousinPath" value="<%=Request("hidSousinPath")%>">
		<input type="hidden" name="hidFDBKbn" value="<% = Request("hidFDBKbn") %>">
		<input type="hidden" name="hidFDBMail" value="<% = Request("txtFDBMail") %>">		
		<input type="hidden" name="hidFinetKbn" value="<% = Request("hidFinetKbn") %>">
        <input type="hidden" name="radDensiChoboRiyouSetteiNouhin" value="<% = Request("radDensiChoboRiyouSetteiNouhin") %>">
        <input type="hidden" name="hidDensiChoboStartYMNouhin" value="<% = Request("hidDensiChoboStartYMNouhin") %>">
		<input type="hidden" name="hidKinkyuID" value="<% = Request("hidKinkyuID") %>">
		<input type="hidden" name="hidKinkyuFax" value="<% = Request("txtKinkyuFax") %>">
		<input type="hidden" name="hidKinkyuTanto" value="<% = Request("txtKinkyuTanto") %>">
		<input type="hidden" name="hidKinkyuTelNo" value="<% = Request("txtKinkyuTelNo") %>">
		<input type="hidden" name="hidKinkyuMail"value="<% = Request("txtKinkyuMail") %>">
		<input type="hidden" name="chkOshirase" value="<%=Request("chkOshirase")%>"> 
	    <input type="hidden" name="hidFileOutputKubun_Kakunin"      value="<% cwStr(Request("hidFileOutputKubun")) %>">
		<!--<input type="hidden" name="hidJidoIns"value="<% = Request("chkJidoIns") %>">-->
		<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="subBack">
	</form>
	</center>
	</td></tr></table>
	
</body>
</html>
<%
    else
        if CLng(Request("radDensiChoboRiyouSetteiNouhin")) = 1 Then
            if CStr(request("hidDensiChoboStartYMNouhin")) < Cstr(Year(Now) & "/" & Format("00",Month(now))) then
                agstrMessage = agstrMessage & "電子帳簿利用開始年月(納品明細書)に過去年月が指定されています。"      
            end if
        end if
        if agstrMessage = "" then
            agstrMessage = "以下の内容を登録しますか？"
        else
            agstrMessage = agstrMessage &  "このまま登録してよろしいですか？"
        end if

	
	
	
	

    afTourokuChk = true
    end if
'	call cfCloseDatabase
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
'*  更新履歴　: 2001/02/05 Ver 001 版数を001とする  by 田中
'*            : Rev 17.3.2  レスポンス対応（銀行・銀行支店セレクトをajaxにて処理）WITH(NOLOCK)追加 by 酒匂
'*            : Rev 24.9.30 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257） by 高柳
'************************************************************************

	afKoushinChk = true
	
'	call cfConnectDatabase
	
	'ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ ---s
	'call csOutputLogTxt(err.number, "afKoushinChk(kakunin.asp):更新ﾁｪｯｸ", CON_DEBUG,"gmf110")
	'ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ ---e	

	'データ削除チェック
	xStr = "select 仕入先CD from M_仕入先 WITH(NOLOCK) where 仕入先CD = " & Request("txtShiiresakiCd")
	
	objRS.Open xStr,objConn,3

	if err<>0 then
		'ｴﾗｰﾛｸﾞ出力
		call csOutputLogTxt(err.number, "afKoushinChk(kakunin.asp):[" & ERR.DESCRIPTION & "]", "Error","gmf110")
		call asDispHTML(99)
		exit function
	end if
	
	if objRS.EOF then
		afKoushinChk = false
		call asDispHTML(1)
    else
        if CLng(Request("radDensiChoboRiyouSetteiNouhin")) = 1 then
            if CStr(request("hidDensiChoboStartYMNouhin")) < Cstr(Year(Now) & "/" & Format("00",Month(now))) then
                agstrMessage = agstrMessage & "電子帳簿利用開始年月(納品明細書)に過去年月が指定されています。"      
            end if
        end if
        if agstrMessage = "" then
            agstrMessage = "以下の内容を更新しますか？"
        else
            agstrMessage = agstrMessage & "このまま更新してよろしいですか？"
        end if
	end if
'	call cfCloseDatabase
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
'*  更新履歴　: 2001/02/05 Ver 001 版数を001とする  by 田中
'*  　　　　　: 2012/10/11 Rev 12.10.1 取得テーブルをM_仕入先営業所に修正　by 井上
'*            : Rev 17.3.2  レスポンス対応（銀行・銀行支店セレクトをajaxにて処理）WITH(NOLOCK)追加 by 酒匂
'************************************************************************

	afDelChk = false
	
	'call cfConnectDatabase

	'ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ ---s
	'call csOutputLogTxt(err.number, "afDelChk(kakunin.asp):削除ﾁｪｯｸ", CON_DEBUG,"gmf110")
	'ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ ---e	
	
	'データ削除チェック
	xStr = "select 仕入先CD from M_仕入先 WITH(NOLOCK) where 仕入先CD = " & Request("txtShiiresakiCd")
	
	objRS.Open xStr,objConn,3

	if err<>0 then
		'ｴﾗｰﾛｸﾞ出力
		call csOutputLogTxt(err.number, "afDelChk(kakunin.asp):[" & ERR.DESCRIPTION & "]", "Error","gmf110")
		call asDispHTML(99)
		exit function
	end if
	
	if objRS.EOF then
		call asDispHTML(1)
		exit function
	end if

	objRS.close
	
	xStr = "select 仕入先CD from M_企業仕入先 WITH(NOLOCK) where 仕入先CD = " & Request("txtShiiresakiCd")
	xStr = xStr & "UNION select 仕入先CD from M_仕入先営業所 WITH(NOLOCK) where 仕入先CD = " & Request("txtShiiresakiCd")
	xStr = xStr & "UNION select 仕入先CD from M_企業選択 WITH(NOLOCK) where 仕入先CD = " & Request("txtShiiresakiCd")
	objRS.Open xStr,objConn,3
	
	if err<>0 then
		'ｴﾗｰﾛｸﾞ出力
		call csOutputLogTxt(err.number, "afDelChk(kakunin.asp):[" & ERR.DESCRIPTION & "]", "Error","gmf110")
		call asDispHTML(99)
		exit function
	end if
			
	if not(objRS.EOF) then
		call asDispHTML(2)
		exit function
	end if
	
	afDelChk = true
	
end function
%>

<%
sub asDispHTML(pCd)
'************************************************************************
'*  関数名　　: Sub asDispHTML() 
'*  版数　　　: 001
'*  機能概要　: HTMLﾒｯｾｰｼﾞ表示
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2006/12/21 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xMsg

	select case cint(pCd)
	case 1
		xMsg="仕入先コード「" & Request("txtShiiresakiCd") & "」は、ユーザにより<br>すでにデータが削除されています"
	case 2
		xMsg="他のマスタ(企業仕入先,企業選択,仕入先営業所)で使用されていますので削除できません"
	case else
		xMsg = "データベースエラー(管理者に問い合わせてください)"
	end select
%>
<body>

	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center"><td nowrap align="center">
	<center><font color="red"><strong><%=xMsg%></strong></font>
	</center>
	</td></tr></table>

</body>
</html>
<%

end sub
%>
