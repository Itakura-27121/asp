<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名　  : kakunin.asp
'*  版数　　　　　: 1.0.0
'*  機能概要　　　: 社員マスタのデータ更新を確認
'*  備考　　　　　:
'*  更新履歴　　　: 2001/07/13 Ver 1.0.0 版数を001とする  by 志藤
'*                  2005/03/16 Ver 5.3.16 項目追加(出退勤管理区分、
'*                             基本単価、新基本単価  by 後藤
'*                : 2005/04/25 Ver 5.4.25 FC対応 by 後藤
'*                : 2006/05/15 Ver 6.5.18 管理区分の項目追加 by T.Yoshimura
'*                : 2007/01/25 Ver 7.1.25 項目追加(単価UP適用区分,新単価UP適用区分,日給,新日給)
'*																				by 姫原
'*                : 2007/11/30 Rev 7.11.29 シフトパターンでのシフト時間選択機能追加
'*                                         ログ出力追加 by 安倍
'*                : 2009/12/15 Rev 9.12.15 休憩自動打刻対応 by Seike
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/cTime.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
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
	Dim agstrKanriKbnNm	'管理区分名称
	Dim agNengoTbl()		'年号配列
	Dim agNengoTbl_B()		'年号配列(生年月日並び順)
	Dim agintPhase
	Dim agstrMsg
	Dim agstrShuttaikinKbn(1)	'出退勤管理区分
	Dim aglngFcOwnerKigyoCd			'FCｵｰﾅｰ企業CD
	Dim aglngKigyoCd				'企業CD
	
	'メイン
	call asMain
%>



<%	
Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub

	aglngFcOwnerKigyoCd = Request("hidFcOwnerKigyoCd")
	aglngKigyoCd = Request("selKigyo")
	
	If afSetName = False Then
		Exit Sub
	End If
	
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
'*              2005/03/16 Ver 5.3.16 項目追加(出退勤管理区分、
'*                         基本単価、新基本単価  by 後藤
'*            : 2005/04/25 Ver.5.4.25 FC対応 by 後藤
'*            : 2006/05/15 Ver 6.5.18 管理区分の項目追加 by T.Yoshimura
'*            : 2009/12/15 Rev 9.12.15 休憩自動打刻対応 by Seike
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
	<% if Request("hidFcOwnerKigyoCd") <> "" then %>
		<TR>
			<td width="33%" height="22px" bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="3"><font color="white">企業名称</font></td>
			<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="3">&nbsp;<LABEL><% = Request("hidKigyoNm") %></LABEL>
				<INPUT type="hidden" name="selKigyo" value="<% = aglngKigyoCd %>"></TD></TR>  
	<% end if %>
	<TR>
		<td width="33%" height="22px" bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="3"><font color="white">従業員コード</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="3">&nbsp;<LABEL><% = Request("hidSyainCd") %></LABEL>
			<INPUT type="hidden" name="hidSyainCd" value="<% = Request("hidSyainCd") %>"></TD></TR>
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="3"><font color="white">氏名</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="3">&nbsp;<LABEL><% = Request("hidSyainNm") %></LABEL>
			<INPUT type="hidden" name="hidSyainNm" value="<% = Request("hidSyainNm") %>"></TD></TR>
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="3"><font color="white">ｶﾅ氏名</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="3">&nbsp;<LABEL><% = Request("hidKana") %></LABEL>
			<INPUT type="hidden" name="hidKana" value="<% = Request("hidKana") %>"></TD></TR>
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="3"><font color="white">従業員区分</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="3">&nbsp;<LABEL><% = agstrSyainKbnNm(Request("selKubun")) %></LABEL>
			<INPUT type="hidden" name="selKubun" value="<% = Request("selKubun") %>">
			<INPUT type="hidden" name="hidID" value="<% = Request("hidID") %>"></TD></TR>
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="3"><font color="white">管理区分</font></td>
<%
		Dim xKanriKbnIdx
		Dim xKanriKbnSelectedNm
		xKanriKbnSelectedNm = "選択なし"
		if IsArray(agstrKanriKbnNm) then
			For xKanriKbnIdx = 0 to uBound(agstrKanriKbnNm, 2)
				if CStr(agstrKanriKbnNm(0, xKanriKbnIdx)) = Request("selKanriKubun") then
					xKanriKbnSelectedNm = agstrKanriKbnNm(1, xKanriKbnIdx)
					Exit For
				end if
			next
		end if
%>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="3">&nbsp;<LABEL><% = xKanriKbnSelectedNm %></LABEL>
			<INPUT type="hidden" name="selKanriKubun" value="<% = Request("selKanriKubun") %>"></TD></TR>
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="3"><font color="white">性別</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="3">&nbsp;<LABEL><% = agstrSeibetuNm(Request("selSeibetsu")) %></LABEL>
			<INPUT type="hidden" name="selSeibetsu" value="<% = Request("selSeibetsu") %>"></TD></TR>
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="3"><font color="white">既婚情報</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="3">&nbsp;<LABEL><% = agstrKikonKbnNm(Request("selKikon")) %></LABEL>
			<INPUT type="hidden" name="selKikon" value="<% = Request("selKikon") %>"></TD></TR>
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="3"><font color="white">控除</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="3">&nbsp;<LABEL><% = agstrKojoKbnNm(Request("selKoujo")) %></LABEL>
			<INPUT type="hidden" name="selKoujo" value="<% = Request("selKoujo") %>"></TD></TR>
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="3"><font color="white">ｼﾌﾄ用ﾗﾝｸ</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="3">&nbsp;<LABEL><% = agstrShiftRankNm(Request("selShift")) %></LABEL>
			<INPUT type="hidden" name="selShift" value="<% = Request("selShift") %>"></TD></TR>
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="3"><font color="white">応援区分</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="3">&nbsp;<LABEL><% = agstrOuenKbnNm(Request("selOuen")) %></LABEL>
			<INPUT type="hidden" name="selOuen" value="<% = Request("selOuen") %>"></TD></TR>
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="3"><font color="white">出退勤管理区分</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="3">&nbsp;<LABEL><% = agstrShuttaikinKbn(Request("selShuttaikin")) %></LABEL>
			<INPUT type="hidden" name="selShuttaikin" value="<% = Request("selShuttaikin") %>"></TD></TR>
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="3"><font color="white">生年月日</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="3">&nbsp;<LABEL><% = Request("hidBirthdayNm") %></LABEL>
			<INPUT type="hidden" name="hidBirthday" value="<% = Request("hidBirthday") %>"></TD></TR>
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="3"><font color="white">郵便番号</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="3">&nbsp;<LABEL><% = Request("hidYubin") %></LABEL>
			<INPUT type="hidden" name="hidYubin" value="<% = Request("hidYubin") %>"></TD></TR>
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="3"><font color="white">住所1</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="3">&nbsp;<LABEL><% = Request("hidAddress1") %></LABEL>
			<INPUT type="hidden" name="hidAddress1" value="<% = Request("hidAddress1") %>"></TD></TR>
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="3"><font color="white">住所2</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="3">&nbsp;<LABEL><% = Request("hidAddress2") %></LABEL>
			<INPUT type="hidden" name="hidAddress2" value="<% = Request("hidAddress2") %>"></TD></TR>
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="3"><font color="white">電話番号</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="3">&nbsp;<LABEL><% = Request("hidTel") %></LABEL>
			<INPUT type="hidden" name="hidTel" value="<% = Request("hidTel") %>"></TD></TR>   
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="3"><font color="white">携帯電話番号</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="3">&nbsp;<LABEL><% = Request("hidKeitai") %></LABEL>
			<INPUT type="hidden" name="hidKeitai" value="<% = Request("hidKeitai") %>"></TD></TR>    
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="3"><font color="white">ﾒｰﾙｱﾄﾞﾚｽ</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="3">&nbsp;<LABEL><% = Request("hidMail") %></LABEL>
			<INPUT type="hidden" name="hidMail" value="<% = Request("hidMail") %>"></TD></TR>    
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="3"><font color="white">入社年月日</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="3">&nbsp;<LABEL><% = Request("hidNyusyabiNm") %></LABEL>
			<INPUT type="hidden" name="hidNyusyabi" value="<% = Request("hidNyusyabi") %>"></TD></TR>    
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="3"><font color="white">退社年月日</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="3">&nbsp;<LABEL><% = Request("hidTaisyabiNm") %></LABEL>
			<INPUT type="hidden" name="hidTaisyabi" value="<% = Request("hidTaisyabi") %>"></TD></TR>    
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="3"><font color="white">新店舗開始日</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="3">&nbsp;<LABEL><% = Request("selTenpoKaishiNm") %></LABEL>
		<INPUT type="hidden" name="selTenpoKaishi" value="<% = Request("selTenpoKaishi") %>"></TD></TR>  
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="3"><font color="white">店舗名称</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="3">&nbsp;<LABEL><% = Request("hidTenpoNm") %></LABEL>
		<INPUT type="hidden" name="selTenpo" value="<% = Request("selTenpo") %>"></TD></TR>  
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="3"><font color="white">部署名称</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="3">&nbsp;<LABEL><% = Request("hidBusyoNm") %></LABEL>
		<INPUT type="hidden" name="selBusyo" value="<% = Request("selBusyo") %>"></TD></TR>  
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="3"><font color="white">新店舗名称</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="3">&nbsp;<LABEL><% = Request("hidTenpoNm_N") %></LABEL>
		<INPUT type="hidden" name="selTenpo_N" value="<% = Request("selTenpo_N") %>"></TD></TR>  
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="3"><font color="white">新部署名称</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="3">&nbsp;<LABEL><% = Request("hidBusyoNm_N") %></LABEL>
		<INPUT type="hidden" name="selBusyo_N" value="<% = Request("selBusyo_N") %>"></TD></TR> 
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="3"><font color="white">給与区分</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="3">&nbsp;<LABEL><% = agstrKyuyoKbnNm(Request("selKyuyo")) %></LABEL>
		<INPUT type="hidden" name="selKyuyo" value="<% = Request("selKyuyo") %>"></TD></TR>  
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="3"><font color="white">新単価開始日</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="3">&nbsp;<LABEL><% = Request("hidTankaKaishiNm") %></LABEL>
		<INPUT type="hidden" name="hidTankaKaishi" value="<% = Request("hidTankaKaishi") %>"></TD></TR>  
		
	<%select case Request("hidUpKbn")
		case 1
			xTemp = 1
			xTemp2 = "単価UP適用する"
		case 2
			xTemp = 2
			xTemp2 = "単価UP適用しない"
		case else	
			xTemp = 0
			xTemp2 = "基本設定に準拠"
		end select%>

	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="3"><font color="white">単価UP適用区分</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="3">&nbsp;<LABEL><% = xTemp2 %></LABEL>
			<INPUT type="hidden" name="hidUpKbn" value="<% = xTemp %>"></TD></TR>  

	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="3"><font color="white">基本単価</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="3">&nbsp;<LABEL><% = Request("hidKihonTanka") %></LABEL>
		<INPUT type="hidden" name="hidKihonTanka" value="<% = Request("hidKihonTanka") %>"></TD></TR>  
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="3"><font color="white">単価1</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="3">&nbsp;<LABEL><% = Request("hidTanka1") %></LABEL>
		<INPUT type="hidden" name="hidTanka1" value="<% = Request("hidTanka1") %>"></TD></TR>  
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="3"><font color="white">単価2</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="3">&nbsp;<LABEL><% = Request("hidTanka2") %></LABEL>
		<INPUT type="hidden" name="hidTanka2" value="<% = Request("hidTanka2") %>"></TD></TR>  
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="3"><font color="white">単価3</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="3">&nbsp;<LABEL><% = Request("hidTanka3") %></LABEL>
		<INPUT type="hidden" name="hidTanka3" value="<% = Request("hidTanka3") %>"></TD></TR>
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="3"><font color="white">単価4</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="3">&nbsp;<LABEL><% = Request("hidTanka4") %></LABEL>
			<INPUT type="hidden" name="hidTanka4" value="<% = Request("hidTanka4") %>"></TD></TR>
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="3"><font color="white">日給</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="3">&nbsp;<LABEL><% = Request("hidDaily") %></LABEL>
			<INPUT type="hidden" name="hidDaily" value="<% = Request("hidDaily") %>"></TD></TR>

	<%if Request("hidUpKbn_N") = "" then
		xTemp = 0
		xTemp2 = "基本設定に準拠"
	  else
	  	select case Request("hidUpKbn_N")
		case 1
			xTemp = 1
			xTemp2 = "単価UP適用する"
		case 2
			xTemp = 2
			xTemp2 = "単価UP適用しない"
		case else	
			xTemp = 0
			xTemp2 = "基本設定に準拠"
		end select
	  end if	
	%>

	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="3"><font color="white">新単価UP適用区分</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="3">&nbsp;<LABEL><% = xTemp2 %></LABEL>
			<INPUT type="hidden" name="hidUpKbn_N" value="<% = xTemp %>"></TD></TR>  

	<%if Request("hidKihonTanka_N") = "" then
		xTemp = 0
	  else
		xTemp = Request("hidKihonTanka_N")
	  end if%>
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="3"><font color="white">新基本単価</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="3">&nbsp;<LABEL><% = xTemp %></LABEL>
			<INPUT type="hidden" name="hidKihonTanka_N" value="<% = xTemp %>"></TD></TR>  
	<%if Request("hidTanka1_N") = "" then
		xTemp = 0
	  else
		xTemp = Request("hidTanka1_N")
	  end if%>
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="3"><font color="white">新単価1</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="3">&nbsp;<LABEL><% = xTemp %></LABEL>
			<INPUT type="hidden" name="hidTanka1_N" value="<% = xTemp %>"></TD></TR>  

	<%if Request("hidTanka2_N") = "" then
		xTemp = 0
	  else
		xTemp = Request("hidTanka2_N")
	  end if%>
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="3"><font color="white">新単価2</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="3">&nbsp;<LABEL><% = xTemp %></LABEL>
			<INPUT type="hidden" name="hidTanka2_N" value="<% = xTemp %>"></TD></TR>  

	<%if Request("hidTanka3_N") = "" then
		xTemp = 0
	  else
		xTemp = Request("hidTanka3_N")
	  end if%>
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="3"><font color="white">新単価3</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="3">&nbsp;<LABEL><% = xTemp %></LABEL>
			<INPUT type="hidden" name="hidTanka3_N" value="<% = xTemp %>"></TD></TR> 
	<%if Request("hidTanka4_N") = "" then
		xTemp = 0
	  else
		xTemp = Request("hidTanka4_N")
	  end if%>
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="3"><font color="white">新単価4</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="3">&nbsp;<LABEL><% = xTemp %></LABEL>
			<INPUT type="hidden" name="hidTanka4_N" value="<% = xTemp %>"></TD></TR> 
	<%if Request("hidDaily_N") = "" then
		xTemp = 0
	  else
		xTemp = Request("hidDaily_N")
	  end if%>
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="3"><font color="white">新日給</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="3">&nbsp;<LABEL><% = xTemp %></LABEL>
			<INPUT type="hidden" name="hidDaily_N" value="<% = xTemp %>"></TD></TR> 
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="3"><font color="white">交通費区分</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="3">&nbsp;<LABEL><% = agstrKotuhiKbnNm(Request("selKoutsuKubun")) %></LABEL>
			<INPUT type="hidden" name="selKoutsuKubun" value="<% = Request("selKoutsuKubun") %>"></TD></TR>  
	<TR>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="3"><font color="white">交通費</font></td>
		<TD noWrap height="22px" bgcolor=<% = MASTER_TABLE_FIELD %> colspan="3">&nbsp;<LABEL><% = Request("hidKoutsuhi") %></LABEL>
			<INPUT type="hidden" name="hidKoutsuhi" value="<% = Request("hidKoutsuhi") %>"></TD></TR> 
	<tr height="26px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="3" align="center" height="22">
			<font color="white">出勤可能曜日</font></td>
		<td width = "34%" bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" height="22">
			<font color="white">シフト時間</font></td>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" height="22">
			<font color="white">基本勤務時間</font></td>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" height="22">
			<font color="white">休憩時間</font></td></tr>
	<%'▼日曜日▼%>
	<TR height="22px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="8%" rowspan="3" align="center">
			<font color="white">日</font></td>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">区分</font></td>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">超過時間</font></td>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = agstrSyukkinNm(Request("hidSunday")) %></LABEL>
			<INPUT type="hidden" name="hidSunday" value="<% = Request("hidSunday") %>"></TD> 
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afTime(Request("hidBKinmu_Sun")) %></LABEL>
			<INPUT type="hidden" name="hidBKinmu_Sun" value="<% = Request("hidBKinmu_Sun") %>"></TD>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL>&nbsp;</LABEL></TD></TR>
	<TR height="22px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">開始時間</font></td>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidKaishi_Sun"),Request("hidSunday")) %></LABEL>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidBKaishi_Sun"),0) %></LABEL>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidAKaishi_Sun"),0) %></LABEL>
			<INPUT type="hidden" name="hidKaishi_Sun" value="<% = Request("hidKaishi_Sun") %>"></TD> 
			<INPUT type="hidden" name="hidBKaishi_Sun" value="<% = Request("hidBKaishi_Sun") %>"></TD>
			<INPUT type="hidden" name="hidAKaishi_Sun" value="<% = Request("hidAKaishi_Sun") %>"></TD></TR> 
	<TR height="22px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">終了時間</font></td>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidOwari_Sun"),Request("hidSunday")) %></LABEL>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidBOwari_Sun"),0) %></LABEL>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidAOwari_Sun"),0) %></LABEL>
			<INPUT type="hidden" name="hidOwari_Sun" value="<% = Request("hidOwari_Sun") %>"></TD> 
			<INPUT type="hidden" name="hidBOwari_Sun" value="<% = Request("hidBOwari_Sun") %>"></TD>
			<INPUT type="hidden" name="hidAOwari_Sun" value="<% = Request("hidAOwari_Sun") %>"></TD></TR> 
	<%'▼月曜日▼%>
	<TR height="22px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="40px" rowspan="3" align="center">
			<font color="white">月</font></td>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">区分</font></td>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">超過時間</font></td>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = agstrSyukkinNm(Request("hidMonday")) %></LABEL>
			<INPUT type="hidden" name="hidMonday" value="<% = Request("hidMonday") %>"></TD> 
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afTime(Request("hidBKinmu_Mon")) %></LABEL>
			<INPUT type="hidden" name="hidBKinmu_Mon" value="<% = Request("hidBKinmu_Mon") %>"></TD>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL>&nbsp;</LABEL></TD></TR>
	<TR height="22px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">開始時間</font></td>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidKaishi_Mon"),Request("hidMonday")) %></LABEL>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidBKaishi_Mon"),0) %></LABEL>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidAKaishi_Mon"),0) %></LABEL>
			<INPUT type="hidden" name="hidKaishi_Mon" value="<% = Request("hidKaishi_Mon") %>"></TD> 
			<INPUT type="hidden" name="hidBKaishi_Mon" value="<% = Request("hidBKaishi_Mon") %>"></TD>
			<INPUT type="hidden" name="hidAKaishi_Mon" value="<% = Request("hidAKaishi_Mon") %>"></TD></TR> 
	<TR height="22px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">終了時間</font></td>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidOwari_Mon"),Request("hidMonday")) %></LABEL>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidBOwari_Mon"),0) %></LABEL>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidAOwari_Mon"),0) %></LABEL>
			<INPUT type="hidden" name="hidOwari_Mon" value="<% = Request("hidOwari_Mon") %>"></TD> 
			<INPUT type="hidden" name="hidBOwari_Mon" value="<% = Request("hidBOwari_Mon") %>"></TD>
			<INPUT type="hidden" name="hidAOwari_Mon" value="<% = Request("hidAOwari_Mon") %>"></TD></TR> 
	<%'▼火曜日▼%>
	<TR height="22px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="40px" rowspan="3" align="center">
		<font color="white">火</font></td>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">区分</font></td>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">超過時間</font></td>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = agstrSyukkinNm(Request("hidTuesday")) %></LABEL>
			<INPUT type="hidden" name="hidTuesday" value="<% = Request("hidTuesday") %>"></TD> 
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afTime(Request("hidBKinmu_Tue")) %></LABEL>
			<INPUT type="hidden" name="hidBKinmu_Tue" value="<% = Request("hidBKinmu_Tue") %>"></TD>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL>&nbsp;</LABEL></TD></TR>
	<TR height="22px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">開始時間</font></td>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidKaishi_Tue"),Request("hidTuesday")) %></LABEL>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidBKaishi_Tue"),0) %></LABEL>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidAKaishi_Tue"),0) %></LABEL>
			<INPUT type="hidden" name="hidKaishi_Tue" value="<% = Request("hidKaishi_Tue") %>"></TD> 
			<INPUT type="hidden" name="hidBKaishi_Tue" value="<% = Request("hidBKaishi_Tue") %>"></TD>
			<INPUT type="hidden" name="hidAKaishi_Tue" value="<% = Request("hidAKaishi_Tue") %>"></TD></TR> 
	<TR height="22px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">終了時間</font></td>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidOwari_Tue"),Request("hidTuesday")) %></LABEL>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidBOwari_Tue"),0) %></LABEL>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidAOwari_Tue"),0) %></LABEL>
			<INPUT type="hidden" name="hidOwari_Tue" value="<% = Request("hidOwari_Tue") %>"></TD>
			<INPUT type="hidden" name="hidBOwari_Tue" value="<% = Request("hidBOwari_Tue") %>"></TD>
			<INPUT type="hidden" name="hidAOwari_Tue" value="<% = Request("hidAOwari_Tue") %>"></TD></TR> 
	<%'▼水曜日▼%>
	<TR height="22px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="40px" rowspan="3" align="center">
		<font color="white">水</font></td>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">区分</font></td>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">超過時間</font></td>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = agstrSyukkinNm(Request("hidWednesday")) %></LABEL>
			<INPUT type="hidden" name="hidWednesday" value="<% = Request("hidWednesday") %>"></TD> 
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afTime(Request("hidBKinmu_Wed")) %></LABEL>
			<INPUT type="hidden" name="hidBKinmu_Wed" value="<% = Request("hidBKinmu_Wed") %>"></TD>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL>&nbsp;</LABEL></TD></TR>
	<TR height="22px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">開始時間</font></td>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidKaishi_Wed"),Request("hidWednesday")) %></LABEL>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidBKaishi_Wed"),0) %></LABEL>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidAKaishi_Wed"),0) %></LABEL>
			<INPUT type="hidden" name="hidKaishi_Wed" value="<% = Request("hidKaishi_Wed") %>"></TD>
			<INPUT type="hidden" name="hidBKaishi_Wed" value="<% = Request("hidBKaishi_Wed") %>"></TD>
			<INPUT type="hidden" name="hidAKaishi_Wed" value="<% = Request("hidAKaishi_Wed") %>"></TD></TR> 
	<TR height="22px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">終了時間</font></td>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidOwari_Wed"),Request("hidWednesday")) %></LABEL>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidBOwari_Wed"),0) %></LABEL>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidAOwari_Wed"),0) %></LABEL>
			
			<INPUT type="hidden" name="hidOwari_Wed" value="<% = Request("hidOwari_Wed") %>"></TD>
			<INPUT type="hidden" name="hidBOwari_Wed" value="<% = Request("hidBOwari_Wed") %>"></TD>
			<INPUT type="hidden" name="hidAOwari_Wed" value="<% = Request("hidAOwari_Wed") %>"></TD></TR> 
	<%'▼木曜日▼%>
	<TR height="22px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="40px" rowspan="3" align="center">
		<font color="white">木</font></td>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">区分</font></td>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">超過時間</font></td>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = agstrSyukkinNm(Request("hidThursday")) %></LABEL>
			<INPUT type="hidden" name="hidThursday" value="<% = Request("hidThursday") %>"></TD> 
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afTime(Request("hidBKinmu_Thu")) %></LABEL>
			<INPUT type="hidden" name="hidBKinmu_Thu" value="<% = Request("hidBKinmu_Thu") %>"></TD>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL>&nbsp;</LABEL></TD></TR>
	<TR height="22px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">開始時間</font></td>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidKaishi_Thu"),Request("hidThursday")) %></LABEL>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidBKaishi_Thu"),0) %></LABEL>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidAKaishi_Thu"),0) %></LABEL>
			<INPUT type="hidden" name="hidKaishi_Thu" value="<% = Request("hidKaishi_Thu") %>"></TD>
			<INPUT type="hidden" name="hidBKaishi_Thu" value="<% = Request("hidBKaishi_Thu") %>"></TD>
			<INPUT type="hidden" name="hidAKaishi_Thu" value="<% = Request("hidAKaishi_Thu") %>"></TD></TR> 
	<TR height="22px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">終了時間</font></td>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidOwari_Thu"),Request("hidThursday")) %></LABEL>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidBOwari_Thu"),0) %></LABEL>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidAOwari_Thu"),0) %></LABEL>
			
			<INPUT type="hidden" name="hidOwari_Thu" value="<% = Request("hidOwari_Thu") %>"></TD> 
			<INPUT type="hidden" name="hidBOwari_Thu" value="<% = Request("hidBOwari_Thu") %>"></TD>
			<INPUT type="hidden" name="hidAOwari_Thu" value="<% = Request("hidAOwari_Thu") %>"></TD></TR> 
	<%'▼金曜日▼%>
	<TR height="22px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="40px" rowspan="3" align="center">
		<font color="white">金</font></td>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">区分</font></td>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">超過時間</font></td>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = agstrSyukkinNm(Request("hidFriday")) %></LABEL>
			<INPUT type="hidden" name="hidFriday" value="<% = Request("hidFriday") %>"></TD>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afTime(Request("hidBKinmu_Fri")) %></LABEL>
			<INPUT type="hidden" name="hidBKinmu_Fri" value="<% = Request("hidBKinmu_Fri") %>"></TD>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL>&nbsp;</LABEL></TD></TR>
	<TR height="22px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">開始時間</font></td>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidKaishi_Fri"),Request("hidFriday")) %></LABEL>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidBKaishi_Fri"),0) %></LABEL>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidAKaishi_Fri"),0) %></LABEL>
			<INPUT type="hidden" name="hidKaishi_Fri" value="<% = Request("hidKaishi_Fri") %>"></TD> 
			<INPUT type="hidden" name="hidBKaishi_Fri" value="<% = Request("hidBKaishi_Fri") %>"></TD>
			<INPUT type="hidden" name="hidAKaishi_Fri" value="<% = Request("hidAKaishi_Fri") %>"></TD></TR> 
	<TR height="22px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">終了時間</font></td>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidOwari_Fri"),Request("hidFriday")) %></LABEL>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidBOwari_Fri"),0) %></LABEL>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidAOwari_Fri"),0) %></LABEL>
			<INPUT type="hidden" name="hidOwari_Fri" value="<% = Request("hidOwari_Fri") %>"></TD>
			<INPUT type="hidden" name="hidBOwari_Fri" value="<% = Request("hidBOwari_Fri") %>"></TD>
			<INPUT type="hidden" name="hidAOwari_Fri" value="<% = Request("hidAOwari_Fri") %>"></TD></TR> 
	<%'▼土曜日▼%>
	<TR height="22px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="40px" rowspan="3" align="center">
		<font color="white">土</font></td>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">区分</font></td>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">超過時間</font></td>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = agstrSyukkinNm(Request("hidSaturday")) %></LABEL>
			<INPUT type="hidden" name="hidSaturday" value="<% = Request("hidSaturday") %>"></TD> 
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afTime(Request("hidBKinmu_Sat")) %></LABEL>
			<INPUT type="hidden" name="hidBKinmu_Sat" value="<% = Request("hidBKinmu_Sat") %>"></TD>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL>&nbsp;</LABEL></TD></TR>
	<TR height="22px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">開始時間</font></td>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidKaishi_Sat"),Request("hidSaturday")) %></LABEL>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidBKaishi_Sat"),0) %></LABEL>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidAKaishi_Sat"),0) %></LABEL>
			<INPUT type="hidden" name="hidKaishi_Sat" value="<% = Request("hidKaishi_Sat") %>"></TD>
			<INPUT type="hidden" name="hidBKaishi_Sat" value="<% = Request("hidBKaishi_Sat") %>"></TD>
			<INPUT type="hidden" name="hidAKaishi_Sat" value="<% = Request("hidAKaishi_Sat") %>"></TD></TR> 
	<TR height="22px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">終了時間</font></td>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidOwari_Sat"),Request("hidSaturday")) %></LABEL>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidBOwari_Sat"),0) %></LABEL>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidAOwari_Sat"),0) %></LABEL>
			<INPUT type="hidden" name="hidOwari_Sat" value="<% = Request("hidOwari_Sat") %>"></TD> 
			<INPUT type="hidden" name="hidBOwari_Sat" value="<% = Request("hidBOwari_Sat") %>"></TD>
			<INPUT type="hidden" name="hidAOwari_Sat" value="<% = Request("hidAOwari_Sat") %>"></TD></TR> 
	<%'▼祝祭日▼%>
	<TR height="22px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="40px" rowspan="3" align="center">
		<font color="white">祝祭</font></td>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">区分</font></td>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">超過時間</font></td>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = agstrSyukkinNm(Request("hidSyukusai")) %></LABEL>
			<INPUT type="hidden" name="hidSyukusai" value="<% = Request("hidSyukusai") %>"></TD>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afTime(Request("hidBKinmu_Syu")) %></LABEL>
			<INPUT type="hidden" name="hidBKinmu_Syu" value="<% = Request("hidBKinmu_Syu") %>"></TD>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL>&nbsp;</LABEL></TD></TR>
	<TR height="22px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">開始時間</font></td>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidKaishi_Syu"),Request("hidSyukusai")) %></LABEL>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidBKaishi_Syu"),0) %></LABEL>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidAKaishi_Syu"),0) %></LABEL>
			<INPUT type="hidden" name="hidKaishi_Syu" value="<% = Request("hidKaishi_Syu") %>"></TD> 
			<INPUT type="hidden" name="hidBKaishi_Syu" value="<% = Request("hidBKaishi_Syu") %>"></TD>
			<INPUT type="hidden" name="hidAKaishi_Syu" value="<% = Request("hidAKaishi_Syu") %>"></TD></TR> 
	<TR height="22px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2"><font color="white">終了時間</font></td>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidOwari_Syu"),Request("hidSyukusai")) %></LABEL>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidBOwari_Syu"),0) %></LABEL>
		<TD noWrap bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<LABEL><% = afSetTime(Request("hidAOwari_Syu"),0) %></LABEL>
			<INPUT type="hidden" name="hidOwari_Syu" value="<% = Request("hidOwari_Syu") %>"></TD>		
			<INPUT type="hidden" name="hidBOwari_Syu" value="<% = Request("hidBOwari_Syu") %>"></TD>	
			<INPUT type="hidden" name="hidAOwari_Syu" value="<% = Request("hidAOwari_Syu") %>"></TD></TR> 		
		<input type="hidden" name="hidFcOwnerKigyoCd" value=<% = Request("hidFcOwnerKigyoCd") %>>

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
'*              2005/03/16 Ver 5.3.16 項目追加(出退勤管理区分、
'*                         基本単価、新基本単価  by 後藤
'*            : 2005/04/25 Ver.5.4.25 FC対応 by 後藤
'*            : 2009/12/15 Rev 9.12.15 休憩自動打刻対応 by Seike
'************************************************************************

	afTourokuhid = true
	
	'データベース接続
	call cfConnectDatabase

	On Error Resume Next
	
	'データ重複チェック
	xStr = "SELECT 社員CD FROM M_社員 WHERE 企業CD = " & aglngKigyoCd & " "
	xStr = xStr & "AND 社員CD = " & Request("hidSyainCd")
	objRS.Open xStr,objConn

	If Err <> 0 Then
		Call csOutputLogTxt(Err.Number, "afTourokuhid(kakunin.asp):" & Err.Description & ":" & xStr, "Error", "gmf610")
		Call asDisplayMsg(99)
		Exit Function
	End If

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
			<INPUT type="hidden" name="selKanriKubun" value="<% = Request("selKanriKubun") %>">
			<INPUT type="hidden" name="hidID" value="<% = Request("hidID") %>">
			<INPUT type="hidden" name="hidSyainNm" value="<% = Request("hidSyainNm") %>">
			<INPUT type="hidden" name="hidKana" value="<% = Request("hidKana") %>">
			<INPUT type="hidden" name="selSeibetsu" value="<% = Request("selSeibetsu") %>">
			<INPUT type="hidden" name="selKikon" value="<% = Request("selKikon") %>">
			<INPUT type="hidden" name="selKoujo" value="<% = Request("selKoujo") %>">
			<INPUT type="hidden" name="selShift" value="<% = Request("selShift") %>">
			<INPUT type="hidden" name="selOuen" value="<% = Request("selOuen") %>">
			<INPUT type="hidden" name="selShuttaikin" value="<% = Request("selShuttaikin") %>">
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
			<INPUT type="hidden" name="hidKihonTanka" value="<% = Request("hidKihonTanka") %>">
			<INPUT type="hidden" name="hidTanka1" value="<% = Request("hidTanka1") %>">
			<INPUT type="hidden" name="hidTanka2" value="<% = Request("hidTanka2") %>">
			<INPUT type="hidden" name="hidTanka3" value="<% = Request("hidTanka3") %>">
			<INPUT type="hidden" name="hidTanka4" value="<% = Request("hidTanka4") %>">
			<INPUT type="hidden" name="hidKihonTanka_N" value="<% = Request("hidKihonTanka_N") %>">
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
			<INPUT type="hidden" name="hidDaily" value="<% = Request("hidDaily") %>">
			<INPUT type="hidden" name="hidDaily_N" value="<% = Request("hidDaily_N") %>">
			<INPUT type="hidden" name="hidUpKbn" value="<% = Request("hidUpKbn") %>">
			<INPUT type="hidden" name="hidUpKbn_N" value="<% = Request("hidUpKbn_N") %>">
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
			<INPUT type="hidden" name="hidBKinmu_Sun" value="<% = Request("hidBKinmu_Sun") %>">
			<INPUT type="hidden" name="hidBKinmu_Mon" value="<% = Request("hidBKinmu_Mon") %>">
			<INPUT type="hidden" name="hidBKinmu_Tue" value="<% = Request("hidBKinmu_Tue") %>">
			<INPUT type="hidden" name="hidBKinmu_Wed" value="<% = Request("hidBKinmu_Wed") %>">
			<INPUT type="hidden" name="hidBKinmu_Thu" value="<% = Request("hidBKinmu_Thu") %>">
			<INPUT type="hidden" name="hidBKinmu_Fri" value="<% = Request("hidBKinmu_Fri") %>">
			<INPUT type="hidden" name="hidBKinmu_Sat" value="<% = Request("hidBKinmu_Sat") %>">
			<INPUT type="hidden" name="hidBKinmu_Syu" value="<% = Request("hidBKinmu_Syu") %>">
			<INPUT type="hidden" name="hidFcOwnerKigyoCd" value="<% = aglngFcOwnerKigyoCd %>">
			<INPUT type="hidden" name="hidKigyoNm" value="<% = Request("hidKigyoNm") %>">
			<INPUT type="hidden" name="selKigyo" value="<% = aglngKigyoCd %>">
			<%'▼Rev 9.12.15	add▼%>
			<INPUT type="hidden" name="hidAKaishi_Sun" value="<% = Request("hidAKaishi_Sun") %>">
			<INPUT type="hidden" name="hidAOwari_Sun" value="<% = Request("hidAOwari_Sun") %>">
			<INPUT type="hidden" name="hidAKaishi_Mon" value="<% = Request("hidAKaishi_Mon") %>">
			<INPUT type="hidden" name="hidAOwari_Mon" value="<% = Request("hidAOwari_Mon") %>">
			<INPUT type="hidden" name="hidAKaishi_Tue" value="<% = Request("hidAKaishi_Tue") %>">
			<INPUT type="hidden" name="hidAOwari_Tue" value="<% = Request("hidAOwari_Tue") %>">
			<INPUT type="hidden" name="hidAKaishi_Wed" value="<% = Request("hidAKaishi_Wed") %>">
			<INPUT type="hidden" name="hidAOwari_Wed" value="<% = Request("hidAOwari_Wed") %>">
			<INPUT type="hidden" name="hidAKaishi_Thu" value="<% = Request("hidAKaishi_Thu") %>">
			<INPUT type="hidden" name="hidAOwari_Thu" value="<% = Request("hidAOwari_Thu") %>">
			<INPUT type="hidden" name="hidAKaishi_Fri" value="<% = Request("hidAKaishi_Fri") %>">
			<INPUT type="hidden" name="hidAOwari_Fri" value="<% = Request("hidAOwari_Fri") %>">
			<INPUT type="hidden" name="hidAKaishi_Sat" value="<% = Request("hidAKaishi_Sat") %>">
			<INPUT type="hidden" name="hidAOwari_Sat" value="<% = Request("hidAOwari_Sat") %>">
			<INPUT type="hidden" name="hidAKaishi_Syu" value="<% = Request("hidAKaishi_Syu") %>">
			<INPUT type="hidden" name="hidAOwari_Syu" value="<% = Request("hidAOwari_Syu") %>">
			<%'▲by Seike		end▲%>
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
	
	On Error Resume Next

	'データ削除チェック
	xStr = "SELECT 社員CD FROM M_社員 WHERE 企業CD = " & aglngKigyoCd & " "
	xStr = xStr & "AND 社員CD = " & Request("hidSyainCd")
	objRS.Open xStr,objConn

	If Err <> 0 Then
		Call csOutputLogTxt(Err.Number, "afKoushinhid(kakunin.asp):" & Err.Description & ":" & xStr, "Error", "gmf610")
		Call asDisplayMsg(99)
		Exit Function
	End If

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
Function afSetName()
'************************************************************************
'*  関数名　　: afSetName() 
'*  版数　　　: 001
'*  機能概要　: 区分名等のセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/04/02 Ver 1.0.0 版数を001とする  by 山村
'*              2005/03/16 Ver 5.3.16 項目追加(出退勤管理区分、
'*                         基本単価、新基本単価  by 後藤
'*            : 2006/05/15 Ver 6.5.18 管理区分の項目追加 by T.Yoshimura
'************************************************************************
	afSetName = True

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

	agstrShuttaikinKbn(0) = "出退勤管理"
	agstrShuttaikinKbn(1) = "出勤管理"

	'管理区分名称
	Dim xTempData()
	Dim xTemp
	Dim xKanriKbnIdx
	if aglngKigyoCd <> "" then
		xStr = "select 管理区分CD,管理区分名称 from M_管理区分 where 企業CD = " & aglngKigyoCd
		xStr = xStr & " order by 管理区分CD"

On Error Resume Next
		Select Case cfMkArraySearchData(xStr, xTemp, xTempData, True)
			Case SQL_SUCCESS
				redim agstrKanriKbnNm(1,xTemp-1)
				for xKanriKbnIdx = 0 to xTemp-1
					agstrKanriKbnNm(0,xKanriKbnIdx) = xTempData(0, xKanriKbnIdx)
					agstrKanriKbnNm(1,xKanriKbnIdx) = xTempData(1, xKanriKbnIdx)
				next
			Case SQL_DATA_NONE
			Case Else
				Call csOutputLogTxt(Err.Number, "afSetName(kakunin.asp):" & Err.Description & ":" & xStr, "Error", "gmf610")
				Call asDisplayMsg(99)
				afSetName = False
				Exit Function
		End Select
	end if
end Function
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

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/11 Ver 1.0.0 版数を001とする  by 志藤
'*            : 2005/04/25 Ver 5.4.25 メッセージ追加 by 後藤
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "勤怠基本マスタが登録されていません"
	case Else
		apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select	
	
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
	</head>
	<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong><%=apstrMsg%></strong></font>
				</center></td></tr>
		</table>
	</body>
	</html>
	<% 

End sub
%>


