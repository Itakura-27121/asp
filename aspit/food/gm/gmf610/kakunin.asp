<%@ Language=VBScript %><% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : kakunin.asp
'*  版数　　　　　: 1.0.0
'*  機能概要　　　: 社員マスタのデータ更新を確認
'*  備考　　　　　:
'*  更新履歴　　　: 2001/07/13 Ver 1.0.0 版数を001とする  by 志藤
'************************************************************************
%>
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</HEAD>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
<%
	Dim agstrButtonname		'フォームボタン名(value)
	Dim agstrSyainKbnNm(2)  '社員区分名称
	Dim agstrSeibetuNm(1)   '性別名称
	Dim agstrKikonKbnNm(1)  '既婚区分名称
	Dim agstrKojoKbnNm(1)	'控除区分名称
	Dim agstrShiftRankNm(2) 'ｼﾌﾄﾗﾝｸ名称
	Dim agstrOuenKbnNm(1)	'応援区分名称
	Dim agstrKyuyoKbnNm(2)	'給与区分名称
	Dim agstrKotuhiKbnNm(1) '交通費区分名称
	Dim agstrSyukkinNm(1)	'出勤区分名

	Dim agNengoTbl()		'年号配列
	Dim agNengoTbl_B()		'年号配列(生年月日並び順)
	Dim agintPhase
	
	Dim agstrMsg
	
	'メイン
	call asMain
%>



<%	
Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	call asSetName()	'名称配列設定
	
	Select case Request("hidPhase")
	case 7
	'削除
		agstrButtonname = "削除"
		agstrMsg = "以下の内容を削除しますか？"
		agintPhase = 1
		call asEdithtml
	case 8
	'登録
		'データチェック
		if not afTourokuhid then exit sub
		agstrButtonname = "登録"
		agstrMsg = "以下の内容を登録しますか？"
		agintPhase = 3
		call asEdithtml
	case 9
	'更新
		'データチェック
		if not afKoushinhid then exit sub
		agstrButtonname = "更新"
		agstrMsg = "以下の内容で更新しますか？"
		agintPhase = 1
		call asEdithtml
	End select
End sub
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
'*  更新履歴　: 2001/07/11 Ver 1.0.0 版数を001とする  by 志藤
'************************************************************************
dim xTemp
dim xTemp2

	'HTML作成
	%>
<BODY>
	<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%>
	<TR>
		<TD NOWRAP align="center">
		<FORM action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
		<TABLE align=center border=0 cellPadding=0 cellSpacing=2 width="340px">
		<TR>
		<TD align="center">
			<INPUT type="button" value="<% = agstrButtonname %>" style="HEIGHT: 25px; WIDTH: 110px"
			 onclick= "frmKoushin.hidPhase.value=<% = Request("hidPhase") %>;frmKoushin.submit();" id=button1 name=button1></TD>
		<TD align="center">
			<INPUT type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id=button2 name=button2></TD></tr>
		<tr><td align="center" colspan="2"><br><b><FONT color=red ><%=agstrMsg%></FONT></b>
			<INPUT type="hidden" name="hidPhase" value="<%=agintPhase%>">
		</TABLE>
	
	<table WIDTH="480px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
	 bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	<TR>
		<td width="33%" height="22px" bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">従業員コード</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="2">&nbsp;<LABEL><% = Request("hidSyainCd") %></LABEL>
			<INPUT type="hidden" name="hidSyainCd" value="<% = Request("hidSyainCd") %>"></TD></TR>
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">氏名</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="2">&nbsp;<LABEL><% = Request("hidSyainNm") %></LABEL>
			<INPUT type="hidden" name="hidSyainNm" value="<% = Request("hidSyainNm") %>"></TD></TR>
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">ｶﾅ氏名</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="2">&nbsp;<LABEL><% = Request("hidKana") %></LABEL>
			<INPUT type="hidden" name="hidKana" value="<% = Request("hidKana") %>"></TD></TR>
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">従業員区分</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="2">&nbsp;<LABEL><% = agstrSyainKbnNm(Request("selKubun")) %></LABEL>
			<INPUT type="hidden" name="selKubun" value="<% = Request("selKubun") %>">
			<INPUT type="hidden" name="hidID" value="<% = Request("hidID") %>"></TD></TR>
<!--	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">ID番号</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = Request("hidID") %></LABEL>
			</TD></TR>-->
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">性別</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="2">&nbsp;<LABEL><% = agstrSeibetuNm(Request("selSeibetsu")) %></LABEL>
			<INPUT type="hidden" name="selSeibetsu" value="<% = Request("selSeibetsu") %>"></TD></TR>
<%'項目追加 2001/08/23 by yamamura----s%>
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">既婚情報</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="2">&nbsp;<LABEL><% = agstrKikonKbnNm(Request("selKikon")) %></LABEL>
			<INPUT type="hidden" name="selKikon" value="<% = Request("selKikon") %>"></TD></TR>
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">控除</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="2">&nbsp;<LABEL><% = agstrKojoKbnNm(Request("selKoujo")) %></LABEL>
			<INPUT type="hidden" name="selKoujo" value="<% = Request("selKoujo") %>"></TD></TR>
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">ｼﾌﾄ用ﾗﾝｸ</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="2">&nbsp;<LABEL><% = agstrShiftRankNm(Request("selShift")) %></LABEL>
			<INPUT type="hidden" name="selShift" value="<% = Request("selShift") %>"></TD></TR>
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">応援区分</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="2">&nbsp;<LABEL><% = agstrOuenKbnNm(Request("selOuen")) %></LABEL>
			<INPUT type="hidden" name="selOuen" value="<% = Request("selOuen") %>"></TD></TR>
<%'項目追加 2001/08/23 by yamamura----e%>
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">生年月日</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="2">&nbsp;<LABEL><% = Request("hidBirthdayNm") %></LABEL>
			<INPUT type="hidden" name="hidBirthday" value="<% = Request("hidBirthday") %>"></TD></TR>
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">郵便番号</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="2">&nbsp;<LABEL><% = Request("hidYubin") %></LABEL>
			<INPUT type="hidden" name="hidYubin" value="<% = Request("hidYubin") %>"></TD></TR>
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">住所1</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="2">&nbsp;<LABEL><% = Request("hidAddress1") %></LABEL>
			<INPUT type="hidden" name="hidAddress1" value="<% = Request("hidAddress1") %>"></TD></TR>
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">住所2</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="2">&nbsp;<LABEL><% = Request("hidAddress2") %></LABEL>
			<INPUT type="hidden" name="hidAddress2" value="<% = Request("hidAddress2") %>"></TD></TR>
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">電話番号</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="2">&nbsp;<LABEL><% = Request("hidTel") %></LABEL>
			<INPUT type="hidden" name="hidTel" value="<% = Request("hidTel") %>"></TD></TR>   
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">携帯電話番号</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="2">&nbsp;<LABEL><% = Request("hidKeitai") %></LABEL>
			<INPUT type="hidden" name="hidKeitai" value="<% = Request("hidKeitai") %>"></TD></TR>    
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">ﾒｰﾙｱﾄﾞﾚｽ</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="2">&nbsp;<LABEL><% = Request("hidMail") %></LABEL>
			<INPUT type="hidden" name="hidMail" value="<% = Request("hidMail") %>"></TD></TR>    
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">入社年月日</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="2">&nbsp;<LABEL><% = Request("hidNyusyabiNm") %></LABEL>
			<INPUT type="hidden" name="hidNyusyabi" value="<% = Request("hidNyusyabi") %>"></TD></TR>    
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">退社年月日</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="2">&nbsp;<LABEL><% = Request("hidTaisyabiNm") %></LABEL>
			<INPUT type="hidden" name="hidTaisyabi" value="<% = Request("hidTaisyabi") %>"></TD></TR>    
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">新店舗開始日</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="2">&nbsp;<LABEL><% = Request("selTenpoKaishiNm") %></LABEL>
		<INPUT type="hidden" name="selTenpoKaishi" value="<% = Request("selTenpoKaishi") %>"></TD></TR>  
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">店舗名称</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="2">&nbsp;<LABEL><% = Request("hidTenpoNm") %></LABEL>
		<INPUT type="hidden" name="selTenpo" value="<% = Request("selTenpo") %>"></TD></TR>  
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">部署名称</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="2">&nbsp;<LABEL><% = Request("hidBusyoNm") %></LABEL>
		<INPUT type="hidden" name="selBusyo" value="<% = Request("selBusyo") %>"></TD></TR>  
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">新店舗名称</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="2">&nbsp;<LABEL><% = Request("hidTenpoNm_N") %></LABEL>
		<INPUT type="hidden" name="selTenpo_N" value="<% = Request("selTenpo_N") %>"></TD></TR>  
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">新部署名称</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="2">&nbsp;<LABEL><% = Request("hidBusyoNm_N") %></LABEL>
		<INPUT type="hidden" name="selBusyo_N" value="<% = Request("selBusyo_N") %>"></TD></TR> 
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">給与区分</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="2">&nbsp;<LABEL><% = agstrKyuyoKbnNm(Request("selKyuyo")) %></LABEL>
		<INPUT type="hidden" name="selKyuyo" value="<% = Request("selKyuyo") %>"></TD></TR>  
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">新単価開始日</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="2">&nbsp;<LABEL><% = Request("hidTankaKaishiNm") %></LABEL>
		<INPUT type="hidden" name="hidTankaKaishi" value="<% = Request("hidTankaKaishi") %>"></TD></TR>  
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">単価1</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="2">&nbsp;<LABEL><% = Request("hidTanka1") %></LABEL>
		<INPUT type="hidden" name="hidTanka1" value="<% = Request("hidTanka1") %>"></TD></TR>  
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">単価2</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="2">&nbsp;<LABEL><% = Request("hidTanka2") %></LABEL>
		<INPUT type="hidden" name="hidTanka2" value="<% = Request("hidTanka2") %>"></TD></TR>  
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">単価3</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="2">&nbsp;<LABEL><% = Request("hidTanka3") %></LABEL>
		<INPUT type="hidden" name="hidTanka3" value="<% = Request("hidTanka3") %>"></TD></TR>
<%'項目追加 2001/08/23 by yamamura----s%>
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">単価4</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="2">&nbsp;<LABEL><% = Request("hidTanka4") %></LABEL>
			<INPUT type="hidden" name="hidTanka4" value="<% = Request("hidTanka4") %>"></TD></TR>
<%'項目追加 2001/08/23 by yamamura----s%>
	<%if Request("hidTanka1_N") = "" then
		xTemp = 0
		xTemp2 = ""
	else
		xTemp = Request("hidTanka1_N")
		xTemp2 = Request("hidTanka1_N")
	end if%>
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">新単価1</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="2">&nbsp;<LABEL><% = xTemp2 %></LABEL>
			<INPUT type="hidden" name="hidTanka1_N" value="<% = xTemp %>"></TD></TR>  
	<%if Request("hidTanka2_N") = "" then
		xTemp = 0
		xTemp2 = ""
	else
		xTemp = Request("hidTanka2_N")
		xTemp2 = Request("hidTanka2_N")
	end if%>	
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">新単価2</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="2">&nbsp;<LABEL><% = xTemp2 %></LABEL>
			<INPUT type="hidden" name="hidTanka2_N" value="<% = xTemp %>"></TD></TR>  
	<%if Request("hidTanka3_N") = "" then
		xTemp = 0
		xTemp2 = ""
	else
		xTemp = Request("hidTanka3_N")
		xTemp2 = Request("hidTanka3_N")
	end if%>
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">新単価3</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="2">&nbsp;<LABEL><% = xTemp2 %></LABEL>
			<INPUT type="hidden" name="hidTanka3_N" value="<% = xTemp %>"></TD></TR> 
<%'項目追加 2001/08/23 by yamamura----s%>
	<%if Request("hidTanka4_N") = "" then
		xTemp = 0
		xTemp2 = ""
	else
		xTemp = Request("hidTanka4_N")
		xTemp2 = Request("hidTanka4_N")
	end if%>
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">新単価4</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="2">&nbsp;<LABEL><% = xTemp2 %></LABEL>
			<INPUT type="hidden" name="hidTanka4_N" value="<% = xTemp %>"></TD></TR> 
<%'項目追加 2001/08/23 by yamamura----e%>
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">交通費区分</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="2">&nbsp;<LABEL><% = agstrKotuhiKbnNm(Request("selKoutsuKubun")) %></LABEL>
			<INPUT type="hidden" name="selKoutsuKubun" value="<% = Request("selKoutsuKubun") %>"></TD></TR>  
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">交通費</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="2">&nbsp;<LABEL><% = Request("hidKoutsuhi") %></LABEL>
			<INPUT type="hidden" name="hidKoutsuhi" value="<% = Request("hidKoutsuhi") %>"></TD></TR> 
	<tr height="26px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2" align="center" height="22">
			<font color="white">出勤可能曜日</font></td>
		<td width = "34%" bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" height="22">
			<font color="white">シフト時間</font></td>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" height="22">
			<font color="white">基本勤務時間</font></td></tr>   
	<TR height="22px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="8%" rowspan="3" align="center">
			<font color="white">日</font></td>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">区分</font></td>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = agstrSyukkinNm(Request("hidSunday")) %></LABEL>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;</LABEL>
			<INPUT type="hidden" name="hidSunday" value="<% = Request("hidSunday") %>"></TD></TR> 
	<TR height="22px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">開始時間</font></td>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidKaishi_Sun"),Request("hidSunday")) %></LABEL>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidBKaishi_Sun"),0) %></LABEL>
			<INPUT type="hidden" name="hidKaishi_Sun" value="<% = Request("hidKaishi_Sun") %>"></TD> 
			<INPUT type="hidden" name="hidBKaishi_Sun" value="<% = Request("hidBKaishi_Sun") %>"></TD></TR> 
	<TR height="22px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">終了時間</font></td>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidOwari_Sun"),Request("hidSunday")) %></LABEL>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidBOwari_Sun"),0) %></LABEL>
			<INPUT type="hidden" name="hidOwari_Sun" value="<% = Request("hidOwari_Sun") %>"></TD> 
			<INPUT type="hidden" name="hidBOwari_Sun" value="<% = Request("hidBOwari_Sun") %>"></TD></TR> 
	<TR height="22px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="40px" rowspan="3" align="center">
			<font color="white">月</font></td>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">区分</font></td>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = agstrSyukkinNm(Request("hidMonday")) %></LABEL>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;</LABEL>
			<INPUT type="hidden" name="hidMonday" value="<% = Request("hidMonday") %>"></TD></TR> 
	<TR height="22px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">開始時間</font></td>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidKaishi_Mon"),Request("hidMonday")) %></LABEL>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidBKaishi_Mon"),0) %></LABEL>
			<INPUT type="hidden" name="hidKaishi_Mon" value="<% = Request("hidKaishi_Mon") %>"></TD> 
			<INPUT type="hidden" name="hidBKaishi_Mon" value="<% = Request("hidBKaishi_Mon") %>"></TD></TR> 
	<TR height="22px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">終了時間</font></td>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidOwari_Mon"),Request("hidMonday")) %></LABEL>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidBOwari_Mon"),0) %></LABEL>
			<INPUT type="hidden" name="hidOwari_Mon" value="<% = Request("hidOwari_Mon") %>"></TD> 
			<INPUT type="hidden" name="hidBOwari_Mon" value="<% = Request("hidBOwari_Mon") %>"></TD></TR> 
	<TR height="22px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="40px" rowspan="3" align="center">
		<font color="white">火</font></td>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">区分</font></td>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = agstrSyukkinNm(Request("hidTuesday")) %></LABEL>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;</LABEL>
			<INPUT type="hidden" name="hidTuesday" value="<% = Request("hidTuesday") %>"></TD></TR> 
	<TR height="22px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">開始時間</font></td>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidKaishi_Tue"),Request("hidTuesday")) %></LABEL>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidBKaishi_Tue"),0) %></LABEL>
			<INPUT type="hidden" name="hidKaishi_Tue" value="<% = Request("hidKaishi_Tue") %>"></TD> 
			<INPUT type="hidden" name="hidBKaishi_Tue" value="<% = Request("hidBKaishi_Tue") %>"></TD></TR> 
	<TR height="22px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">終了時間</font></td>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidOwari_Tue"),Request("hidTuesday")) %></LABEL>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidBOwari_Tue"),0) %></LABEL>
			<INPUT type="hidden" name="hidOwari_Tue" value="<% = Request("hidOwari_Tue") %>"></TD>
			<INPUT type="hidden" name="hidBOwari_Tue" value="<% = Request("hidBOwari_Tue") %>"></TD></TR> 
	<TR height="22px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="40px" rowspan="3" align="center">
		<font color="white">水</font></td>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">区分</font></td>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = agstrSyukkinNm(Request("hidWednesday")) %></LABEL>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;</LABEL>
			<INPUT type="hidden" name="hidWednesday" value="<% = Request("hidWednesday") %>"></TD></TR> 
	<TR height="22px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">開始時間</font></td>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidKaishi_Wed"),Request("hidWednesday")) %></LABEL>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidBKaishi_Wed"),0) %></LABEL>
			<INPUT type="hidden" name="hidKaishi_Wed" value="<% = Request("hidKaishi_Wed") %>"></TD>
			<INPUT type="hidden" name="hidBKaishi_Wed" value="<% = Request("hidBKaishi_Wed") %>"></TD></TR> 
	<TR height="22px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">終了時間</font></td>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidOwari_Wed"),Request("hidWednesday")) %></LABEL>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidBOwari_Wed"),0) %></LABEL>
			<INPUT type="hidden" name="hidOwari_Wed" value="<% = Request("hidOwari_Wed") %>"></TD>
			<INPUT type="hidden" name="hidBOwari_Wed" value="<% = Request("hidBOwari_Wed") %>"></TD></TR> 
	<TR height="22px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="40px" rowspan="3" align="center">
		<font color="white">木</font></td>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">区分</font></td>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = agstrSyukkinNm(Request("hidThursday")) %></LABEL>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;</LABEL>
			<INPUT type="hidden" name="hidThursday" value="<% = Request("hidThursday") %>"></TD></TR> 
	<TR height="22px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">開始時間</font></td>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidKaishi_Thu"),Request("hidThursday")) %></LABEL>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidBKaishi_Thu"),0) %></LABEL>
			<INPUT type="hidden" name="hidKaishi_Thu" value="<% = Request("hidKaishi_Thu") %>"></TD></TR> 
			<INPUT type="hidden" name="hidBKaishi_Thu" value="<% = Request("hidBKaishi_Thu") %>"></TD></TR> 
	<TR height="22px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">終了時間</font></td>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidOwari_Thu"),Request("hidThursday")) %></LABEL>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidBOwari_Thu"),0) %></LABEL>
			<INPUT type="hidden" name="hidOwari_Thu" value="<% = Request("hidOwari_Thu") %>"></TD> 
			<INPUT type="hidden" name="hidBOwari_Thu" value="<% = Request("hidBOwari_Thu") %>"></TD></TR> 
	<TR height="22px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="40px" rowspan="3" align="center">
		<font color="white">金</font></td>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">区分</font></td>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = agstrSyukkinNm(Request("hidFriday")) %></LABEL>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;</LABEL>
			<INPUT type="hidden" name="hidFriday" value="<% = Request("hidFriday") %>"></TD></TR> 
	<TR height="22px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">開始時間</font></td>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidKaishi_Fri"),Request("hidFriday")) %></LABEL>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidBKaishi_Fri"),0) %></LABEL>
			<INPUT type="hidden" name="hidKaishi_Fri" value="<% = Request("hidKaishi_Fri") %>"></TD> 
			<INPUT type="hidden" name="hidBKaishi_Fri" value="<% = Request("hidBKaishi_Fri") %>"></TD></TR> 
	<TR height="22px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">終了時間</font></td>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidOwari_Fri"),Request("hidFriday")) %></LABEL>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidBOwari_Fri"),0) %></LABEL>
			<INPUT type="hidden" name="hidOwari_Fri" value="<% = Request("hidOwari_Fri") %>"></TD>
			<INPUT type="hidden" name="hidBOwari_Fri" value="<% = Request("hidBOwari_Fri") %>"></TD></TR> 
	<TR height="22px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="40px" rowspan="3" align="center">
		<font color="white">土</font></td>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">区分</font></td>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = agstrSyukkinNm(Request("hidSaturday")) %></LABEL>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;</LABEL>
			<INPUT type="hidden" name="hidSaturday" value="<% = Request("hidSaturday") %>"></TD></TR> 
	<TR height="22px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">開始時間</font></td>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidKaishi_Sat"),Request("hidSaturday")) %></LABEL>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidBKaishi_Sat"),0) %></LABEL>
			<INPUT type="hidden" name="hidKaishi_Sat" value="<% = Request("hidKaishi_Sat") %>"></TD>
			<INPUT type="hidden" name="hidBKaishi_Sat" value="<% = Request("hidBKaishi_Sat") %>"></TD></TR> 
	<TR height="22px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">終了時間</font></td>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidOwari_Sat"),Request("hidSaturday")) %></LABEL>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidBOwari_Sat"),0) %></LABEL>
			<INPUT type="hidden" name="hidOwari_Sat" value="<% = Request("hidOwari_Sat") %>"></TD> 
			<INPUT type="hidden" name="hidBOwari_Sat" value="<% = Request("hidBOwari_Sat") %>"></TD></TR> 
	<TR height="22px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="40px" rowspan="3" align="center">
		<font color="white">祝祭</font></td>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">区分</font></td>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = agstrSyukkinNm(Request("hidSyukusai")) %></LABEL>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;</LABEL>
			<INPUT type="hidden" name="hidSyukusai" value="<% = Request("hidSyukusai") %>"></TD></TR> 
	<TR height="22px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">開始時間</font></td>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidKaishi_Syu"),Request("hidSyukusai")) %></LABEL>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidBKaishi_Syu"),0) %></LABEL>
			<INPUT type="hidden" name="hidKaishi_Syu" value="<% = Request("hidKaishi_Syu") %>"></TD> 
			<INPUT type="hidden" name="hidBKaishi_Syu" value="<% = Request("hidBKaishi_Syu") %>"></TD></TR> 
	<TR height="22px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">終了時間</font></td>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidOwari_Syu"),Request("hidSyukusai")) %></LABEL>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidBOwari_Syu"),0) %></LABEL>
			<INPUT type="hidden" name="hidOwari_Syu" value="<% = Request("hidOwari_Syu") %>"></TD>		
			<INPUT type="hidden" name="hidBOwari_Syu" value="<% = Request("hidBOwari_Syu") %>"></TD></TR> 		
	</table>
	<P><TABLE align=center border=0 cellPadding=0 cellSpacing=2 width="340px">
	<TR>
	<TD align=center>
		<INPUT type="button" value="<% = agstrButtonname %>" style="HEIGHT: 25px; WIDTH: 110px"
		 onclick= "frmKoushin.hidPhase.value=<% = Request("hidPhase") %>;frmKoushin.submit();" id=button1 name=button1></TD>
	<TD align=center>
		<INPUT type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id=button2 name=button2></TD>
	</TABLE></FORM></TD></TR></TABLE></BODY></HTML>
<%
End sub
%>

<%
function afTourokuhid()
'************************************************************************
'*  関数名　　: Sub afTourokuhid() 
'*  版数　　　: 001
'*  機能概要　: データ登録時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/07/11 Ver 1.0.0 版数を001とする  by 志藤
'************************************************************************

	afTourokuhid = true
	
	'データベース接続
	call cfConnectDatabase
	
	'データ重複チェック
	xStr = "SELECT 社員CD FROM M_社員 WHERE 企業CD = " & Session("wk_ComCD") & " "
	xStr = xStr & "AND 社員CD = " & Request("hidSyainCd")
	objRS.Open xStr,objConn
	if objRS.EOF=false then
		afTourokuhid = false
		%>
		<BODY>
			<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%><TR align=center><TD NOWRAP align=center>
			<CENTER><FONT color=red ><STRONG>従業員コード「<% = Request("hidSyainCd") %>」はすでに登録済みです</STRONG></FONT>
			<P><FORM action="meisai.asp" method="post" target="fraMeisai">
			<INPUT type="hidden" name="hidPhase" value="3">
			<INPUT type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px">
			<INPUT type="hidden" name="hidSyainCd" value="<% = Request("hidSyainCd") %>">
			<INPUT type="hidden" name="selKubun" value="<% = Request("selKubun") %>">
			<INPUT type="hidden" name="hidID" value="<% = Request("hidID") %>">
			<INPUT type="hidden" name="hidSyainNm" value="<% = Request("hidSyainNm") %>">
			<INPUT type="hidden" name="hidKana" value="<% = Request("hidKana") %>">
			<INPUT type="hidden" name="selSeibetsu" value="<% = Request("selSeibetsu") %>">
			<INPUT type="hidden" name="selKikon" value="<% = Request("selKikon") %>">
			<INPUT type="hidden" name="selKoujo" value="<% = Request("selKoujo") %>">
			<INPUT type="hidden" name="selShift" value="<% = Request("selShift") %>">
			<INPUT type="hidden" name="selOuen" value="<% = Request("selOuen") %>">
			<INPUT type="hidden" name="hidBirthday" value="<% = Request("hidBirthday") %>">
			<INPUT type="hidden" name="hidYubin" value="<% = Request("hidYubin") %>">
			<INPUT type="hidden" name="hidAddress1" value="<% = Request("hidAddress1") %>">
			<INPUT type="hidden" name="hidAddress2" value="<% = Request("hidAddress2") %>">
			<INPUT type="hidden" name="hidTel" value="<% = Request("hidTel") %>">
			<INPUT type="hidden" name="hidKeitai" value="<% = Request("hidKeitai") %>">
			<INPUT type="hidden" name="hidMail" value="<% = Request("hidMail") %>">
			<INPUT type="hidden" name="hidNyusyabi" value="<% = Request("hidNyusyabi") %>">
			<INPUT type="hidden" name="hidTaisyabi" value="<% = Request("hidTaisyabi") %>">
			<INPUT type="hidden" name="selTenpoKaishi" value="<% = Request("selTenpoKaishi") %>">
			<INPUT type="hidden" name="selTenpo" value="<% = Request("selTenpo") %>">
			<INPUT type="hidden" name="selBusyo" value="<% = Request("selBusyo") %>">
			<INPUT type="hidden" name="selTenpo_N" value="<% = Request("selTenpo_N") %>">
			<INPUT type="hidden" name="selBusyo_N" value="<% = Request("selBusyo_N") %>">
			<INPUT type="hidden" name="selKyuyo" value="<% = Request("selKyuyo") %>">
			<INPUT type="hidden" name="hidTankakaishi" value="<% = Request("hidTankakaishi") %>">
			<INPUT type="hidden" name="hidTanka1" value="<% = Request("hidTanka1") %>">
			<INPUT type="hidden" name="hidTanka2" value="<% = Request("hidTanka2") %>">
			<INPUT type="hidden" name="hidTanka3" value="<% = Request("hidTanka3") %>">
			<INPUT type="hidden" name="hidTanka4" value="<% = Request("hidTanka4") %>">
			<INPUT type="hidden" name="hidTanka1_N" value="<% = Request("hidTanka1_N") %>">
			<INPUT type="hidden" name="hidTanka2_N" value="<% = Request("hidTanka2_N") %>">
			<INPUT type="hidden" name="hidTanka3_N" value="<% = Request("hidTanka3_N") %>">
			<INPUT type="hidden" name="hidTanka4_N" value="<% = Request("hidTanka4_N") %>">
			<INPUT type="hidden" name="selKoutsuKubun" value="<% = Request("selKoutsuKubun") %>">
			<INPUT type="hidden" name="hidKoutsuhi" value="<% = Request("hidKoutsuhi") %>">
			<INPUT type="hidden" name="hidSunday" value="<% = Request("hidSunday") %>">
			<INPUT type="hidden" name="hidKaishi_Sun" value="<% = Request("hidKaishi_Sun") %>">
			<INPUT type="hidden" name="hidOwari_Sun" value="<% = Request("hidOwari_Sun") %>">
			<INPUT type="hidden" name="hidMonday" value="<% = Request("hidMonday") %>">
			<INPUT type="hidden" name="hidKaishi_Mon" value="<% = Request("hidKaishi_Mon") %>">
			<INPUT type="hidden" name="hidOwari_Mon" value="<% = Request("hidOwari_Mon") %>">
			<INPUT type="hidden" name="hidTuesday" value="<% = Request("hidTuesday") %>">
			<INPUT type="hidden" name="hidKaishi_Tue" value="<% = Request("hidKaishi_Tue") %>">
			<INPUT type="hidden" name="hidOwari_Tue" value="<% = Request("hidOwari_Tue") %>">
			<INPUT type="hidden" name="hidWednesday" value="<% = Request("hidWednesday") %>">
			<INPUT type="hidden" name="hidKaishi_Wed" value="<% = Request("hidKaishi_Wed") %>">
			<INPUT type="hidden" name="hidOwari_Wed" value="<% = Request("hidOwari_Wed") %>">
			<INPUT type="hidden" name="hidThursday" value="<% = Request("hidThursday") %>">
			<INPUT type="hidden" name="hidKaishi_Thu" value="<% = Request("hidKaishi_Thu") %>">
			<INPUT type="hidden" name="hidOwari_Thu" value="<% = Request("hidOwari_Thu") %>">
			<INPUT type="hidden" name="hidFriday" value="<% = Request("hidFriday") %>">
			<INPUT type="hidden" name="hidKaishi_Fri" value="<% = Request("hidKaishi_Fri") %>">
			<INPUT type="hidden" name="hidOwari_Fri" value="<% = Request("hidOwari_Fri") %>">
			<INPUT type="hidden" name="hidSaturday" value="<% = Request("hidSaturday") %>">
			<INPUT type="hidden" name="hidKaishi_Sat" value="<% = Request("hidKaishi_Sat") %>">
			<INPUT type="hidden" name="hidOwari_Sat" value="<% = Request("hidOwari_Sat") %>">
			<INPUT type="hidden" name="hidSyukusai" value="<% = Request("hidSyukusai") %>">
			<INPUT type="hidden" name="hidKaishi_Syu" value="<% = Request("hidKaishi_Syu") %>">
			<INPUT type="hidden" name="hidOwari_Syu" value="<% = Request("hidOwari_Syu") %>">
			
			<INPUT type="hidden" name="hidBKaishi_Sun" value="<% = Request("hidBKaishi_Sun") %>">
			<INPUT type="hidden" name="hidBOwari_Sun" value="<% = Request("hidBOwari_Sun") %>">
			<INPUT type="hidden" name="hidBKaishi_Mon" value="<% = Request("hidBKaishi_Mon") %>">
			<INPUT type="hidden" name="hidBOwari_Mon" value="<% = Request("hidBOwari_Mon") %>">
			<INPUT type="hidden" name="hidBKaishi_Tue" value="<% = Request("hidBKaishi_Tue") %>">
			<INPUT type="hidden" name="hidBOwari_Tue" value="<% = Request("hidBOwari_Tue") %>">
			<INPUT type="hidden" name="hidBKaishi_Wed" value="<% = Request("hidBKaishi_Wed") %>">
			<INPUT type="hidden" name="hidBOwari_Wed" value="<% = Request("hidBOwari_Wed") %>">
			<INPUT type="hidden" name="hidBKaishi_Thu" value="<% = Request("hidBKaishi_Thu") %>">
			<INPUT type="hidden" name="hidBOwari_Thu" value="<% = Request("hidBOwari_Thu") %>">
			<INPUT type="hidden" name="hidBKaishi_Fri" value="<% = Request("hidBKaishi_Fri") %>">
			<INPUT type="hidden" name="hidBOwari_Fri" value="<% = Request("hidBOwari_Fri") %>">
			<INPUT type="hidden" name="hidBKaishi_Sat" value="<% = Request("hidBKaishi_Sat") %>">
			<INPUT type="hidden" name="hidBOwari_Sat" value="<% = Request("hidBOwari_Sat") %>">
			<INPUT type="hidden" name="hidBKaishi_Syu" value="<% = Request("hidBKaishi_Syu") %>">
			<INPUT type="hidden" name="hidBOwari_Syu" value="<% = Request("hidBOwari_Syu") %>">
			</FORM></CENTER></TD></TR></TABLE>
	</BODY>
	</HTML>

		<%
	end if
	'データベース接続解除
	call cfCloseDatabase
end function
%>

<%
function afKoushinhid()
'************************************************************************
'*  関数名　　: Sub afKoushinhid() 
'*  版数　　　: 001
'*  機能概要　: データ更新時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/07/11 Ver 1.0.0 版数を001とする  by 志藤
'************************************************************************

	afKoushinhid = true

	'データベース接続
	call cfConnectDatabase
	
	'データ削除チェック
	xStr = "SELECT 社員CD FROM M_社員 WHERE 企業CD = " & Session("wk_ComCD") & " "
	xStr = xStr & "AND 社員CD = " & Request("hidSyainCd")
	objRS.Open xStr,objConn
	if objRS.EOF then
		afKoushinhid = false
		%>
		<BODY>
			<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%>
			<TR align=center>
				<TD NOWRAP align=center>
				<CENTER>
					<FONT color=red ><STRONG>従業員コード「<% = Request("hidSyainCd") %>」は、ユーザにより<BR>
				すでにデータが削除されています</STRONG></FONT>	</CENTER></TD></TR>
			</TABLE>
			</BODY>
		</HTML>
		<%
	end if
	
	'データベース接続解除
	call cfCloseDatabase
end function
%>

<%
Sub asSetName()
'************************************************************************
'*  関数名　　: asSetName() 
'*  版数　　　: 001
'*  機能概要　: 区分名等のセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/04/02 Ver 1.0.0 版数を001とする  by 山村
'************************************************************************
	
	'社員区分名称
	agstrSyainKbnNm(0) = "社員"  
	agstrSyainKbnNm(1) = "パート"  
	agstrSyainKbnNm(2) = "アルバイト"  
	'性別名称
	agstrSeibetuNm(0) = "男" 
	agstrSeibetuNm(1) = "女" 
	'既婚区分名称
	agstrKikonKbnNm(0) = "未婚"
	agstrKikonKbnNm(1) = "既婚"
	'控除区分名称  
	agstrKojoKbnNm(0) = "無"
	agstrKojoKbnNm(1) = "有"
	'ｼﾌﾄﾗﾝｸ名称
	agstrShiftRankNm(0) = "Ａ" 
	agstrShiftRankNm(1) = "Ｂ" 
	agstrShiftRankNm(2) = "Ｃ" 
	'応援区分名称
	agstrOuenKbnNm(0) = "無"	
	agstrOuenKbnNm(1) = "有"	
	'給与区分名称
	agstrKyuyoKbnNm(0) = "月給"
	agstrKyuyoKbnNm(1) = "日給"
	agstrKyuyoKbnNm(2) = "時給"
	'交通費区分名称	
	agstrKotuhiKbnNm(0) = "月単位"
	agstrKotuhiKbnNm(1) = "日単位"
	'出勤区分
	agstrSyukkinNm(0) = "出勤"
	agstrSyukkinNm(1) = "公休"
	
end Sub
%>

<%
function afSetTime(xTime,xFlg)
'************************************************************************
'*  関数名　　: afSetTime() 
'*  版数　　　: 001
'*  機能概要　: 時間の再セット
'*  引数　　　: xTime:時間 xFlg:出勤区分
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/04/02 Ver 1.0.0 版数を001とする  by 山村
'************************************************************************

	if cint(xFlg)=1 then
		afSetTime = ""
	else
		afSetTime = xTime
	end if
	
end function
%>

