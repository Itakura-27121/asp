<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="const470.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : kakunin.asp
'*  機能概要　　　: 業者企業食材マスタのデータ更新を確認
'*  備考　　　　　:
'*  更新履歴　	  : 2001/03/16 Ver 001 版数を001とする  by 大谷
'*          　    : 2005/02/22 Rev 5.2.16 配送区分等の追加　by Motono
'*　　　　　　　　: 2011/01/17 Rev 11.1.17 業者取扱開始日・終了日の追加　by 神田
'*　         　 　: 2011/03/11 Rev 11.3.11 業者取扱開始日／終了日を非表示に by M.Iiduka
'*　        　	  : 2013/06/06 Rev 13.6.6  項目『ロス管理対象区分』『新半製品開始日』『新半製品原価』追加 by 佐藤
'*                : Rev 14.6.17 項目『商品情報管理区分』メンテナンスを可能とする by 森川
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
	Dim agstrKigyoData()	'企業検索結果データ
	Dim aglntKigyoCnt		'企業検索データ総数
	Dim agstrTaniData()		'単位検索結果データ
	Dim aglntTaniCnt		'単位検索データ総数
	Dim agstrSiireData()	'仕入先検索結果データ
	Dim aglntSiireCnt		'仕入先検索データ総数
	Dim agintResultFlg		'検索結果フラグ

'ﾌｨｰﾙﾄﾞ用変数
Dim aglngKigyoCd		'企業CD
Dim agstrKShokuCd		'企業食材CD
Dim agstrKShokuNm		'企業食材名称
Dim agstrKShokuNmK		'企業食材カナ名称
Dim aglngHanseihin		'半製品区分
Dim aglngDaiCd			'大分類CD
Dim aglngChuCd			'中分類CD
Dim aglngHaisoCd		'配送部門CD
Dim aglngChotani		'調理単位
Dim agdblChoritu		'調理倍率
Dim agdblHaiki			'廃棄率
Dim aglngShiireKbn		'仕入区分
Dim aglngKeihiKbn		'経費区分
Dim aglngTana			'棚番

Dim aglngShokuzaiID		'食材ID
Dim aglngGyoshaCd		'業者CD
Dim agstrGShokuCd		'業者食材CD
Dim agstrGShokuNm		'業者食材名称
Dim agstrGShokuNmK		'業者食材カナ名称
Dim agstrKikaku			'規格
Dim agstrKikakuK		'規格カナ名称
Dim agstrToriFrom		'取扱開始日
Dim agstrToriTo			'取扱終了日
'add sta Rev 11.1.17
Dim apstrGToriFrom		'業者取扱開始日
Dim apstrGToriTo		'業者取扱終了日
'add end Rev 11.1.17
Dim agstrSTan			'新単価開始日
Dim agdblHTanka			'本部単価
Dim agdblTTanka			'店舗単価
Dim agdblHSTanka		'本部新単価
Dim agdblTSTanka		'店舗新単価
Dim aglngTanTani		'単価単位
Dim aglngHaTani			'発注単位
Dim agdblHacchuIrisu	'発注入数
Dim aglngShohiKbn		'消費税区分
Dim aglngHacchuKbn		'発注区分
Dim aglngButuKbn		'物流区分
'追加 Rev 1.1.0 by yamamura -------s
Dim agintSyokutiKbn		'諸口区分
Dim agintSoubahinKbn	'相場品区分
'追加 Rev 1.1.0 by yamamura -------e
Dim agdblIrisu			'入数
Dim agdbcHurikae		'振替単価
Dim agintPhase
'∞∞∞ 項目追加 05/02/17 ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞
Dim aglngHaisoKbn				'配送区分
Dim agstrNewHurikaeDt 			'新振替単価開始日
	Dim agstrNewHurikaeDtY 			'新振替単価開始日(年)
	Dim agstrNewHurikaeDtM 			'新振替単価開始日(月)
	Dim agstrNewHurikaeDtD 			'新振替単価開始日(日)
Dim aglngHurikaeKbn	 			'振替単価適用区分
Dim aglngNewHurikaeKbn	 		'新振替単価適用区分
Dim aglngNewHurikae	 			'新振替単価
'∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞

'' add-sta 2005/08/04 by H.Abe Rev5.8.4
Dim aglngTenpoTankaKbn			' 単価適用区分
Dim aglngShinTenpoTankaKbn		' 新単価適用区分
Dim aglngHaisoPatternCd			' 配送パターンCD
Dim agstrHaisoPatternNm			' 配送パターン名称
'' add-end 2005/08/04 by H.Abe Rev5.8.4

Dim agdblGenka			'原価

Dim aglngInfoPtn		'情報パターン（1:半製品 2:本部発注＆半製品 3:業者 4:本部発注＆業者）

Dim agstrProgId			'gmf480からﾘﾝｸ時使用

Dim agstrGSM			'業者食材名(諸口重複チェック用)

Dim agstrJisyakanri		'自社管理項目
Dim apintTokusyuFlg			'食材特殊フォーマット使用フラグ

Dim apintLossKbn			'ロス管理対象区分 2013/06/06 add sato
Dim agstrHanseihinFrom		'新半製品開始日 2013/06/06 add sato
Dim agdblHanseihinGenka		'新半製品原価 2013/06/06 add sato

Dim apintShohinInfoKanriDispFlg '商品情報管理区分表示ﾌﾗｸﾞ(0:表示しない 1:表示する)
Dim agintShohinInfoKanriKbn     '商品情報管理区分（0:対象 1:対象外）


	'メイン
	call asMain
	
Sub asMain()
'************************************************************************
'*  関数名　　: sub asMain()
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 大谷
'*            : 2005/02/22 Rev 5.2.16 配送区分等の追加　by Motono 
'*            : 2005/08/04 Rev 5.8.4 配送パターン追加対応 by 安倍
'*　        　: 2013/06/06 Rev 13.6.6  項目『ロス管理対象区分』『新半製品開始日』『新半製品原価』追加 by 佐藤
'*            : Rev 14.6.17 項目『商品情報管理区分』メンテナンスを可能とする by 森川
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub
	'ﾌｨｰﾙﾄﾞ設定
	aglngKigyoCd	= Request("hidKigyoCd")		'企業コード
	
	agstrKShokuCd	= Request("txtKShokuCd")	'企業食材コード
	agstrKShokuNm	= Request("txtKShokuNm")	'企業食材名称
	agstrKShokuNmK	= Request("txtKShokuNmK")	'企業食材カナ名称
	agdblChoritu	= Formatnumber(cfSetZero(Request("txtChoritu")),3,-1,0,-1)	'調理倍率
	agdblHaiki		= Formatnumber(cfSetZero(Request("txtHaiki")),1,-1,0,0)		'廃棄率

	aglngGyoshaCd	= Request("selGyosha")		'業者食材コード
	agstrGShokuCd	= Request("txtGShokuCd")	'業者食材コード
	agstrGShokuNm	= Request("txtGShokuNm")	'業者食材名称
	agstrGShokuNmK	= Request("txtGShokuNmK")	'業者食材カナ名称
	agstrKikaku		= Request("txtKikaku")		'規格
	agstrKikakuK	= Request("txtKikakuK")		'規格カナ名称
	agstrJisyakanri = Request("txtJisyakanri")	'自社管理項目

	'2013/06/06 add --
	apintLossKbn = Request("rdoLossKbn")		'ロス管理対象区分
	if Request("selHanseihinFromYear") <> "" then
		agstrHanseihinFrom	= cfFormatDate(right("0000" & Request("selHanseihinFromYear"),4),Request("selHanseihinFromMonth"),Request("selHanseihinFromDay"))	'新半製品開始日
	else
		agstrHanseihinFrom	= "9999/99/99"	'新半製品開始日
	end if
	agdblHanseihinGenka		= Formatnumber(cfSetZero(Request("txtHanseihinGenka")),2,-1,0,-1)	'新半製品原価
	'2013/06/06 add --
	
	apintShohinInfoKanriDispFlg = cfSetZero(Request("hidShohinInfoKanriDispFlg"))
	agintShohinInfoKanriKbn = cfSetZero(Request("rdoShohinInfoKanriKbn"))   '商品情報管理区分
	
	if Request("selToriFromYear") <> "" then
		agstrToriFrom	= cfFormatDate(right("0000" & Request("selToriFromYear"),4),Request("selToriFromMonth"),Request("selToriFromDay"))	'取扱開始日
	else
		agstrToriFrom	= cfFormatDate(9999,Request("selToriFromMonth"),Request("selToriFromDay"))	'取扱開始日
	end if
	
	if Request("selToriToYear") <> "" then
		agstrToriTo		= cfFormatDate(right("0000" & Request("selToriToYear"),4),Request("selToriToMonth"),Request("selToriToDay"))	'取扱終了日
	else
		agstrToriTo		= cfFormatDate(9999,Request("selToriToMonth"),Request("selToriToDay"))	'取扱終了日
	end if
	
	if Request("selSTanYear") <> "" then
		agstrSTan		= cfFormatDate(right("0000" & Request("selSTanYear"),4),Request("selSTanMonth"),Request("selSTanDay"))	'新単価開始日
	else
		agstrSTan		= cfFormatDate(9999,Request("selSTanMonth"),Request("selSTanDay"))	'新単価開始日
	end if
	
	agdblHTanka		= Formatnumber(cfSetZero(Request("txtHTanka")),2,-1,0,-1)	'本部単価
	agdblTTanka		= Formatnumber(cfSetZero(Request("txtTTanka")),2,-1,0,-1)	'店舗単価
	agdblHSTanka	= Formatnumber(cfSetZero(Request("txtHSTanka")),2,-1,0,-1)	'本部新単価
	agdblTSTanka	= Formatnumber(cfSetZero(Request("txtTSTanka")),2,-1,0,-1)	'店舗新単価
	agdblHacchuIrisu= Formatnumber(cfSetZero(Request("txtHacchu")),3,-1,0,-1)	'発注入数

	agdblIrisu		= Formatnumber(cfSetZero(Request("txtIrisu")),3,-1,0,-1)	'入数
	agdbcHurikae	= Formatnumber(cfSetZero(Request("txtHurikae")),2,-1,0,-1)	'振替単価

	agdblGenka		= Formatnumber(cfSetZero(Request("txtGenka")),2,-1,0,-1)	'原価
'∞∞∞ 項目追加 05/02/17 ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞
	aglngHaisoKbn		= Request("hidHaisoKbn")				'配送区分
	if (Request("NewHurikaeDt")="") then
		agstrNewHurikaeDt = "9999/99/99"
	else
		agstrNewHurikaeDt	= Right("0000" & Request("NewHurikaeDt"),10)    	'新振替単価開始日
	end if	
	agstrNewHurikaeDtY	= Left(agstrNewHurikaeDt,4)		'新振替単価開始日(年)
	agstrNewHurikaeDtM	= Mid(agstrNewHurikaeDt,6,2)			'新振替単価開始日(月)
	agstrNewHurikaeDtD	= Right(agstrNewHurikaeDt,2)			'新振替単価開始日(日)
	aglngHurikaeKbn		= Request("rdotanka")					'振替単価適用区分
	aglngNewHurikaeKbn	= Request("rdoNewtanka")				'新振替単価適用区分
	aglngNewHurikae		= Formatnumber(cfSetZero(Request("txtNewHurikae")),2,-1,0,0) 	'新振替単価
'∞∞∞ 項目追加 05/02/17 ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞

	' 店舗単価適用区分
	aglngTenpoTankaKbn = Request("hidTenpoTankaKbn")
	If aglngTenpoTankaKbn = "" Or IsNull(aglngTenpoTankaKbn) Then
		' 値が未設定の場合はデフォルト値(固定金額)を設定
		aglngTenpoTankaKbn = 2
	End If

	' 店舗新単価適用区分
	aglngShinTenpoTankaKbn = Request("hidShinTenpoTankaKbn")
	If aglngShinTenpoTankaKbn = "" Or IsNull(aglngShinTenpoTankaKbn) Then
		' 値が未設定の場合はデフォルト値(固定金額)を設定
		aglngShinTenpoTankaKbn = 2
	End If

	' 配送パターンCD
	aglngHaisoPatternCd = cfSetZero(Request("selHaisoPattern"))
	' 配送パターン名称
	agstrHaisoPatternNm = Request("hidHaisoPatternNm")

	aglngInfoPtn	= Request("hidInfoPtn")		'情報パターン
	aglngShokuzaiID	= Request("hidShokuzaiID")	'食材ID

	agstrProgId		= Request("hidProgID")		'ﾌﾟﾛｸﾞﾗﾑID
	
	agintPhase = cint(Request("hidPhase"))
	
	
	
	
	Select case agintPhase
	case P_KDEL,P_GDEL,P_ADEL
		agstrButtonname = "削除"
	'削除
		%>
		<BODY>
			<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%>
			<TR align=center>
				<TD NOWRAP align=center>
				<FORM action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
				<TABLE align=center border=0 cellPadding=0 cellSpacing=2 width="340px">
				<tr>
					<TD align=center>
						<INPUT type="button" value="<% = agstrButtonname %>" style="HEIGHT: 25px; WIDTH: 110px"
						 onclick= "frmKoushin.hidPhase.value=<% = agintPhase %>;frmKoushin.submit();" name=button1>
					</TD>
					<TD align=center>
						<INPUT type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" name=button2>
					</TD>
				</TABLE>
				<P><CENTER><FONT color=red>以下の内容を削除しますか？</FONT></CENTER>
			<%
				select case agintPhase
				case P_KDEL 
			%>		<INPUT type="hidden" name="hidPhase" value="<%=P_CKUPD%>">
			<%	case P_GDEL
			%>		<INPUT type="hidden" name="hidPhase" value="<%=P_CGUPD%>">
					<%if request("hidXphase") <> "" then%>
						<input type="hidden" name="hidXphase" value="<%=request("hidXphase")%>">
					<%end if%>
			<%	case P_ADEL 
			%>		<INPUT type="hidden" name="hidPhase" value="<%=P_CKUPD%>">
			<%
				end select
		
		call asEdithtml
	case P_KADD,P_GADD
	'登録
		'データチェック
		if not afTourokuChk then exit sub
		agstrButtonname = "登録"
		%>
		<BODY>
			<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%>
			<TR align=center>
				<TD NOWRAP align=center>
				<FORM action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
				<TABLE align=center border=0 cellPadding=0 cellSpacing=2 width="340px">
				<tr>
					<TD align=center>
						<INPUT type="button" value="<% = agstrButtonname %>" style="HEIGHT: 25px; WIDTH: 110px"
						 onclick= "frmKoushin.hidPhase.value=<% = agintPhase %>;frmKoushin.submit();" name=button1>
					</TD>
					<TD align=center>
						<INPUT type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" name=button2>
					</TD>
				</TABLE>
				<P><CENTER><FONT color=red >以下の内容を登録しますか？</FONT></CENTER>
			<%
				if agintPhase=P_KADD then
			%>		<INPUT type="hidden" name="hidPhase" value="<%=P_CKADD%>">
			<%
				else
			%>		<INPUT type="hidden" name="hidPhase" value="<%=P_CGADD%>">
			<%
				end if
		call asEdithtml
	case P_KUPD,P_GUPD,P_CUPD
	'更新
		'データチェック
		if not afKoushinChk then exit sub
		agstrButtonname = "更新"
		%>
		<BODY>
			<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%>
			<TR align=center>
				<TD NOWRAP align=center>
				<FORM action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
				<TABLE align=center border=0 cellPadding=0 cellSpacing=2 width="340px">
				<tr>
					<TD align=center>
						<INPUT type="button" value="<% = agstrButtonname %>" style="HEIGHT: 25px; WIDTH: 110px"
						 onclick= "frmKoushin.hidPhase.value=<% = agintPhase %>;frmKoushin.submit();" name=button1>
					</TD>
					<TD align=center>
						<INPUT type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" name=button2>
					</TD>
				</TABLE>
				<P><CENTER><FONT color=red >以下の内容で更新しますか？</FONT></CENTER>
			<%
				select case agintPhase
				case P_KUPD
			%>		<INPUT type="hidden" name="hidPhase" value="<%=P_CKUPD%>">
			<%
				case P_GUPD
			%>		<INPUT type="hidden" name="hidPhase" value="<%=P_CGUPD%>">
					<%if request("hidXphase") <> "" then%>
						<input type="hidden" name="hidXphase" value="<%=request("hidXphase")%>">
					<%end if%>
			<%
				case P_CUPD
			%>		<INPUT type="hidden" name="hidPhase" value="<%=P_CNUPD%>">
			<%
				end select
		call asEdithtml
	End select
End sub
%>

<%
Sub asEdithtml()
'************************************************************************
'*  関数名　　: Sub asEdithtml() 
'*  機能概要　: データ確認時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/16 Ver 001 版数を001とする  by 大谷
'*			  : 2010/08/02 Rev 10.8.2 PB/NB区分を追加　by 神田
'*            : Rev 14.6.17 項目『商品情報管理区分』メンテナンスを可能とする by 森川
'************************************************************************
Dim xLossNm
Dim xShohinInfoNm


	xLossNm = ""
	'HTML作成
	%>
	<table WIDTH="500px"  ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
	 bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>

	
	
	<tr>
		<td width="25%" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">企業食材コード</font>
		</td>
		<td  height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=3>
			&nbsp;<LABEL><% = agstrKShokuCd %></LABEL>
		</td>   
	</tr>

	<tr>
		<td height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">企業食材名称</font>
		</td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=3>
			&nbsp;<LABEL><% = agstrKShokuNm %></LABEL>
		</td>   
	</tr>

	<tr>
		<td height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">企業食材カナ名称</font>
		</td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=3>
			&nbsp;<LABEL><% = agstrKShokuNmK %></LABEL>
		</td>   
	</tr>
<% if cint(agintPhase)<P_GUPD or cint(agintPhase)=P_ADEL then  %>
	<tr>
		<td height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">半製品区分</font>
		</td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=3>
			&nbsp;<LABEL><% = Request("hidHanseihinNm") %></LABEL>
		</td>   
	</tr>

	<tr>
		<td height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">大分類</font>
		</td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=3>
			&nbsp;<LABEL><% = Request("hidDaiNm") %></LABEL>
		</td>   
	</tr>

	<tr>
		<td height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">中分類</font>
		</td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=3>
			&nbsp;<LABEL><% = Request("hidChuNm") %></LABEL>
		</td>   
	</tr>

	<tr>
		<td height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">配送部門</font>
		</td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=3>
			&nbsp;<LABEL><% = Request("hidHaisoNm") %></LABEL>
		</td>   
	</tr>

	<tr>
		<td height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">調理単位</font>
		</td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=3>
			&nbsp;<LABEL><% = Request("hidChoTaniNm") %></LABEL>
		</td>   
	</tr>

	<tr>
		<td height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">調理倍率</font>
		</td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=3>
			&nbsp;<LABEL><% = agdblChoritu %></LABEL>
		</td>   
	</tr>

	<tr>
		<td height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">廃棄率</font>
		</td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=3>
			&nbsp;<LABEL><% = agdblHaiki %></LABEL>
		</td>   
	</tr>

	<tr>
		<td height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">仕入区分</font>
		</td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=3>
			&nbsp;<LABEL><% = Request("hidShiireKbnNm") %></LABEL>
		</td>   
	</tr>

	<tr>
		<td height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">経費区分</font>
		</td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=3>
			&nbsp;<LABEL><% = Request("hidKeihiKbnNm") %></LABEL>
		</td>   
	</tr>
<%if apintShohinInfoKanriDispFlg = "1" And Request("selHanseihin") = "0" Then
'--*食の安心情報ｻｰﾋﾞｽを使用する場合 かつ 半製品区分が"食材"の場合のみ表示する
    If agintShohinInfoKanriKbn = "1" Then
        xShohinInfoNm = "対象外"
    Else
        xShohinInfoNm = "対象"
    End If
%>
    <tr height="24px">
		<td  width="25%" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">商品情報管理区分</font></td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=3>
		    &nbsp;<LABEL><%=xShohinInfoNm%></LABEL>
			<input name="rdoShohinInfoKanriKbn" type="hidden" value="<%=agintShohinInfoKanriKbn%>">
		</td>
	</tr>	

<%end if %>	
	<tr>
		<td height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">棚番</font>
		</td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=3>
			&nbsp;<LABEL><% = Request("hidTanaNm") %></LABEL>
		</td>   
	</tr>
	
<%'---Rev 10.8.2-------s%>	
	<tr>
		<td height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">PBNB区分</font>
		</td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=3>
			&nbsp;<LABEL><% = Request("hidPBNBKbnNm") %></LABEL>
		</td>   
	</tr>
<%'---Rev 10.8.2-------e%>	
<%'---Rev 13.2.7-------s%>	
<% if (Request("hidTokusyuFlg") = 1 or Request("hidTokusyuFlg") = 2) then%>
	<tr>
		<td height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">自社管理区分</font>
		</td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=3>
			&nbsp;<LABEL><% = Request("hidJisyakanri") %></LABEL>
		</td>   
	</tr>
<% end if%>
<%'---Rev 13.2.7-------e%>	
<%'---Rev 13.6.6-------s%>	
<% if (Request("hidTokusyuFlg") = 2) then

	select case Request("rdoLossKbn")
	case "0"
		xLossNm = "対象外"
	case "1"
		xLossNm = "対象(棚ロス、廃棄ロス)"
	case "2"
		xLossNm = "対象(廃棄ロスのみ)"
	end select

%>

	<tr>
		<td height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">ロス管理対象区分</font>
		</td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=3>
			&nbsp;<LABEL><% = xLossNm %></LABEL>
		</td>   
	</tr>
<% end if%>

<%'---Rev 13.6.6-------e%>
	<%
	select case aglngInfoPtn 
	case 1 
		call asHanseihinHTML
	case 2 
		call asHonbuHTML
		call asHanseihinHTML
	case 3 
		if agintPhase<>P_KDEL then
			call asGyoshaHTML
		end if
	case 4 
		call asHonbuHTML
		if agintPhase<>P_KDEL then
			call asGyoshaHTML
		end if
	end select 
else
	call asGyoshaHTML
end if

'追加 2001/06/27 by yamamura --s	
	if agintPhase>=P_GADD and request("hidXphase") = "" and request("hidProgID") <> "GMF430" then

	Dim apintTikuCnt		'地区数
	Dim apstrTikuData()		'地区ﾃﾞｰﾀ
	Dim apintTenpoCnt		'店舗数
	Dim apstrTenpoData()	'店舗ﾃﾞｰﾀ
	Dim apintResultFlg		'検索結果
	Dim apTempTenpo
	Dim apTempTiku
	Dim apintIdx
	
		'地区ﾃﾞｰﾀ取得
		xStr = "SELECT 地区CD,地区名称 FROM M_地区 WHERE 企業CD = " & aglngKigyoCd & " AND 地区CD IN (" & Request("selTikuList") & ") ORDER BY 地区CD"
		apintResultFlg = cfMkArraySearchData(xStr,apintTikuCnt,apstrTikuData,True)
		select case agintResultFlg
		case SQL_NG
		'Dbエラー時処理
			call csOutputLogTxt(err.number & err.Description, "asEdithtml(kakunin.asp)【SQL】" & xStr , "Error","gmf470")
			call asDisplayMsg(99)
			exit sub
		case SQL_SUCCESS
			apintIdx = 0
			Do until apintIdx > apintTikuCnt - 1
				if apTempTiku <> "" then apTempTiku = apTempTiku & "<br>&nbsp;"  
				apTempTiku = apTempTiku & apstrTikuData(1,apintIdx)
				apintIdx = apintIdx + 1
			loop
		end select

		'店舗ﾃﾞｰﾀ取得
		xStr = "SELECT 店舗CD,店舗名称 FROM M_店舗 WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD IN (" & Request("selTenpoList") & ") ORDER BY 店舗CD"
		apintResultFlg = cfMkArraySearchData(xStr,apintTenpoCnt,apstrTenpoData,True)
		select case agintResultFlg
		case SQL_NG
		'Dbエラー時処理
			call csOutputLogTxt(err.number & err.Description, "asEdithtml(kakunin.asp)【SQL】" & xStr , "Error","gmf470")
			call asDisplayMsg(99)
			exit sub
		case SQL_SUCCESS
			apintIdx = 0
			Do until apintIdx > apintTenpoCnt - 1
				if apTempTenpo <> "" then apTempTenpo = apTempTenpo & "<br>&nbsp;"  
				apTempTenpo = apTempTenpo & apstrTenpoData(1,apintIdx)
				apintIdx = apintIdx + 1
			loop
		end select
	
	%>
	

	<tr>
		<td height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">選択地区</font>
		</td>
		<td height="24px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=3>
			&nbsp;<LABEL><% = apTempTiku %></LABEL>
		</td>   
	</tr>
	<tr>
		<td height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">選択店舗</font>
		</td>
		<td height="24px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=3>
			&nbsp;<LABEL><% = apTempTenpo %></LABEL>
		</td>   
	</tr>
	<%
	end if
'追加 2001/06/27 by yamamura --e	%>

	</TABLE>
	<P>
	<TABLE align=center border=0 cellPadding=0 cellSpacing=2 width="340px">
	<tr>
		<TD align=center>
			<INPUT type="button" value="<% = agstrButtonname %>" style="HEIGHT: 25px; WIDTH: 110px"
			 onclick= "frmKoushin.hidPhase.value=<% = agintPhase %>;frmKoushin.submit();" name=button1>
		</TD>
		<TD align=center>
			<INPUT type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" name=button2>
		</TD>
	</TABLE>

<%
	call asHiddenHTML
%>

	
	</FORM></TD></TR>
	</TABLE>
	</BODY>
	</HTML>
<%
End sub
%>

<%Sub asGyoshaHTML 
'************************************************************************
'*  関数名　　: Sub asGyoshaHTML() 
'*  機能概要　: 
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/03/16 Ver 001 版数を001とする  by 大谷
'************************************************************************
%>
	<tr height='24px'>
		<td bgcolor='<% = MASTER_TABLE_TITLE %>' align='center' COLSPAN='4'>
			<font color='white'>業者情報</font>
		</td>
	</tr>

	<tr>
		<td width="25%" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">業者名称</font>
		</td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=3>
			&nbsp;<LABEL><% = Request("hidGyoshaNm") %></LABEL>
		</td>   
	</tr>

	<tr>
		<td height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">業者食材コード</font>
		</td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=3>
			&nbsp;<LABEL><% = agstrGShokuCd %></LABEL>
		</td>   
	</tr>

	<tr>
		<td height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">業者食材名称</font>
		</td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=3>
			&nbsp;<LABEL><% = agstrGShokuNm %></LABEL>
		</td>   
	</tr>

	<tr>
		<td height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">業者食材カナ名称</font>
		</td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=3>
			&nbsp;<LABEL><% = agstrGShokuNmK %></LABEL>
		</td>   
	</tr>

	<tr>
		<td height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">規格</font>
		</td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=3>
			&nbsp;<LABEL><% = agstrKikaku %></LABEL>
		</td>   
	</tr>

	<tr>
		<td height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">規格カナ名称</font>
		</td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=3>
			&nbsp;<LABEL><% = agstrKikakuK %></LABEL>
		</td>   
	</tr>

<!-- add-sta 2005/08/04 by H.Abe Rev5.8.4 -->
	<tr>
		<td height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">配送パターン</font>
		</td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=3>
			&nbsp;<LABEL><% = agstrHaisoPatternNm %></LABEL>
		</td>   
	</tr>
<!-- add-end 2005/08/04 by H.Abe Rev5.8.4 -->

	<tr>
		<td height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">取扱開始日</font>
		</td>
		<td height="24px" width="25%" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=3>
			&nbsp;<LABEL><% = agstrToriFrom %></LABEL>
		</td>
	</tr>

	<tr>
		<td height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">取扱終了日</font>
		</td>
		<td height="24px" width="25%" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=3>
		<%	if (agstrToriTo = "9999/99/99") then %>
				&nbsp;<LABEL>　</LABEL>
		<%	else %>
				&nbsp;<LABEL><% = agstrToriTo %></LABEL>
		<%	end if %>
		</td>
	</tr>

	<tr>
		<td height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">新単価開始日</font>
		</td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=3>
		<%	if (agstrSTan = "9999/99/99") then %>
				&nbsp;<LABEL>　</LABEL>
		<%	else %>
				&nbsp;<LABEL><% = agstrSTan %></LABEL>
		<%	end if %>
		</td>   
	</tr>

	<tr>
		<td height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">本部単価</font>
		</td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="3">
			&nbsp;<LABEL><% = agdblHTanka %></LABEL>
		</td>   
	</tr>
	<tr>
		<td height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">本部新単価</font>
		</td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="3">
			&nbsp;<LABEL><% = agdblHSTanka %></LABEL>
		</td>   
	</tr>

	<tr>
		<td height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">店舗単価</font>
		</td>
		<td width="25%" height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			&nbsp;<LABEL><% = agdblTTanka %></LABEL>
		</td>   
		<td width="55%" height="24px" nowrap bgcolor="<%= MASTER_TABLE_FIELD %>" colspan="2">
	<%	If aglngTenpoTankaKbn = 0 Then %>
			<LABEL>UP率(%)</LABEL>
	<%	ElseIf aglngTenpoTankaKbn = 1 Then %>
			<LABEL>UP金額</LABEL>
	<%	Else %>
			<LABEL>固定金額</LABEL>
	<%	End If %>
		</td>
	</tr>
	<tr>
		<td height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">店舗新単価</font>
		</td>
		<td width="25%" height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			&nbsp;<LABEL><% = agdblTSTanka %></LABEL>
		</td>   
		<td width="55%" height="24px" nowrap bgcolor="<%= MASTER_TABLE_FIELD %>" colspan="2">
	<%	If aglngShinTenpoTankaKbn = 0 Then %>
			<LABEL>UP率(%)</LABEL>
	<%	ElseIf aglngShinTenpoTankaKbn = 1 Then %>
			<LABEL>UP金額</LABEL>
	<%	Else %>
			<LABEL>固定金額</LABEL>
	<%	End If %>
		</td>
	</tr>

	<tr>
		<td height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">単価単位</font>
		</td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=3>
			&nbsp;<LABEL><% = Request("hidTanTaniNm") %></LABEL>
		</td>   
	</tr>

	<tr>
		<td height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">発注単位</font>
		</td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=3>
			&nbsp;<LABEL><% = Request("hidHaTaniNm") %></LABEL>
		</td>   
	</tr>

	<tr>
		<td height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">発注入数</font>
		</td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=3>
			&nbsp;<LABEL><% = agdblHacchuIrisu %></LABEL>
		</td>   
	</tr>

	<tr>
		<td height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">消費税区分</font>
		</td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=3>
			&nbsp;<LABEL><% = Request("hidShohiKbnNm") %></LABEL>
		</td>   
	</tr>

	<tr>
		<td height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">発注区分</font>
		</td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=3>
			&nbsp;<LABEL><% = Request("hidHacchuKbnNm") %></LABEL>
		</td>   
	</tr>

	<tr>
		<td height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">物流区分</font>
		</td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=3>
			&nbsp;<LABEL><% = Request("hidButuKbnNm") %></LABEL>
		</td>   
	</tr>
	<tr>
		<td height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">諸口区分</font>
		</td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=3>
			&nbsp;<LABEL><% = Request("hidSyokutiKbnNm") %></LABEL>
		</td>   
	</tr>
	<tr>
		<td height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">相場品区分</font>
		</td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=4>
			&nbsp;<LABEL><% = Request("hidSoubahinKbnNm") %></LABEL>
		</td>   
	</tr>


<%End sub%>

<%Sub asHonbuHTML 
'************************************************************************
'*  関数名　　: Sub asHonbuHTML() 
'*  機能概要　: 
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/03/16 Ver 001 版数を001とする  by 大谷
'*            : 2005/02/22 Rev 5.2.16 配送区分等の追加　by Motono 
'************************************************************************
Dim xRdoName(2)
Dim xNewDate

	xRdoName(0)="UP率(%)"
	xRdoName(1)="UP金額"
	xRdoName(2)="固定金額"

	if agstrNewHurikaeDt="9999/99/99" then
		xNewDate=""
	else
		xNewDate=agstrNewHurikaeDt
	end if
%>

	<tr height='24px'>
		<td bgcolor='<% = MASTER_TABLE_TITLE %>' align='center' COLSPAN='4'>
			<font color='white'>本部発注情報</font>
		</td>
	</tr>

	<tr>
		<td width="25%" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">在庫単位</font>
		</td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=3>
			&nbsp;<LABEL><% = Request("hidZaikoTaniNm") %></LABEL>
		</td>   
	</tr>

	<tr>
		<td height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">発注単位</font>
		</td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=3>
			&nbsp;<LABEL><% = Request("hidHHaTaniNm") %></LABEL>
		</td>   
	</tr>

	<tr>
		<td height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">入数</font>
		</td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=3>
			&nbsp;<LABEL><% = agdblIrisu %></LABEL>
		</td>   
	</tr>
<%'∞∞∞ 項目追加 05/02/17 S ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞%>
	<!--新振替単価開始日-->
	<tr>
	    <td align="left" height="24px" bgcolor=<% = MASTER_TABLE_TITLE %>>
			<font color="white">新振替単価開始日</font></td>
	    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" align="left" colspan="3">
			&nbsp;<%=xNewDate%></td></tr>
<%'∞∞∞ 項目追加 05/02/17 E ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞%>
	<tr>
		<td height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">振替単価</font></td>
		<td height="24px" width="25%" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=2>
			&nbsp;<LABEL><% = agdbcHurikae %></LABEL></td>  
<%'∞∞∞ 項目追加 05/02/17 S ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞%>
	<!--振替単価適用区分-->
		<td noWrap HEIGHT="24px" width='55%' bgcolor=<% = MASTER_TABLE_FIELD %>>
			&nbsp;<%=xRdoName(aglngHurikaeKbn)%></td></tr>
	<!--新振替単価-->
    <tr>
		<td height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">新振替単価</font></td>
		<td HEIGHT="24px" width='25%' bgcolor=<% = MASTER_TABLE_FIELD %> colspan=2>
			&nbsp;<LABEL><%=aglngNewHurikae%></LABEL></td>
	<!--新振替単価適用区分-->
		<td noWrap HEIGHT="24px" width='55%' bgcolor="<% = MASTER_TABLE_FIELD %>">
			&nbsp;<%=xRdoName(aglngNewHurikaeKbn)%></td></tr>
<%'∞∞∞ 項目追加 05/02/17 E ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞%>
	</tr>
<%End sub%>

<%Sub asHanseihinHTML 
'************************************************************************
'*  関数名　　: Sub asHanseihinHTML() 
'*  機能概要　: 
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/03/16 Ver 001 版数を001とする  by 大谷
'************************************************************************
%>

	<tr height='24px'>
		<td bgcolor='<% = MASTER_TABLE_TITLE %>' align='center' COLSPAN='4'>
			<font color='white'>半製品情報</font>
		</td>
	</tr>

	<tr>
		<td width="25%" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">新半製品開始日</font>
		</td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=3>
		<%	if (agstrHanseihinFrom = "9999/99/99") then %>
				&nbsp;<LABEL>　</LABEL>
		<%	else %>
				&nbsp;<LABEL><% = agstrHanseihinFrom %></LABEL>
		<%	end if %>		
		
		</td>   
	</tr>
	
	<tr>
		<td width="25%" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">原価</font>
		</td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=3>
			&nbsp;<LABEL><% = agdblGenka %></LABEL>
		</td>   
	</tr>
	
	<tr>
		<td width="25%" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">新半製品原価</font>
		</td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=3>
			&nbsp;<LABEL><% = agdblHanseihinGenka %></LABEL>
		</td>   
	</tr>
	
<%	If CLng(aglngInfoPtn) = 1 Then %>
	<tr>
		<td width="25%" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">在庫単位</font>
		</td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=3>
			&nbsp;<LABEL><% = Request("hidZaikoTaniNm") %></LABEL>
		</td>   
	</tr>
<%	End If %>

<%End sub%>

<%Sub asHiddenHTML 
'************************************************************************
'*  関数名　　: Sub asHiddenHTML() 
'*  機能概要　: 
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/03/16 Ver 001 版数を001とする  by 大谷
'*            : 2005/02/22 Rev 5.2.16 配送区分等の追加　by Motono 
'*            : 2005/08/04 Rev 5.8.4 配送パターン追加対応 by 安倍
'*			  : 2010/08/02 Rev 10.8.2 PB/NB区分・商品情報を追加　by 神田
'*　　　　　　: 2011/01/17 Rev 11.1.17 業者取扱開始日・終了日の追加　by 神田
'************************************************************************
%>


	<input type="hidden" name="hidKigyoCd"		value="<%= Request("hidKigyoCd")%>">
	<input type="hidden" name="hidInfoPtn"		value="<%= aglngInfoPtn%>">
	<input type="hidden" name="hidProgID"		value="<%= agstrProgId%>">

	<input type="hidden" name="hidShokuzaiID"	value="<%= Request("hidShokuzaiID")%>">
	<input type="hidden" name="txtKShokuCd"		value="<%= agstrKShokuCd %>">
	<input type="hidden" name="txtKShokuNm"		value="<%= agstrKShokuNm %>">
	<input type="hidden" name="txtKShokuNmk"	value="<%= agstrKShokuNmK %>">
	<input type="hidden" name="selHanseihin"	value="<%= Request("selHanseihin") %>">
	<input type="hidden" name="selDai"			value="<%= Request("selDai") %>">
	<input type="hidden" name="selChu"			value="<%= Request("selChu") %>">
	<input type="hidden" name="selHaiso"		value="<%= Request("selHaiso") %>">
	<input type="hidden" name="selChoTani"		value="<%= Request("selChoTani") %>">
	<input type="hidden" name="txtChoritu"		value="<%= agdblChoritu %>">
	<input type="hidden" name="txtHaiki"		value="<%= agdblHaiki %>">
	<input type="hidden" name="selShiireKbn"	value="<%= Request("selShiireKbn") %>">
	<input type="hidden" name="selKeihiKbn"		value="<%= Request("selKeihiKbn") %>">
	<input type="hidden" name="selTana"			value="<%= Request("selTana") %>">
<%'---Rev 10.8.2------s%>
	<input type="hidden" name="selPbNbKbn"		value="<%= Request("selPbNbKbn") %>">
<%'---Rev 10.8.2------e%>
	<input type="hidden" name="txtJisyakanri"	value="<%= agstrJisyakanri %>">
	
	<input type="hidden" name="selGyosha"		value="<%= Request("selGyosha") %>">
	<input type="hidden" name="txtGShokuCd"		value="<%= agstrGShokuCd %>">
	<input type="hidden" name="txtGShokuNm"		value="<%= agstrGShokuNm %>">
	<input type="hidden" name="txtGShokuNmK"	value="<%= agstrGShokuNmK %>">
	<input type="hidden" name="txtKikaku"		value="<%= agstrKikaku %>">
	<input type="hidden" name="txtKikakuK"		value="<%= agstrKikakuK %>">
	
	<input type="hidden" name="selToriFromYear"		value="<%= left(agstrToriFrom,4) %>">
	<input type="hidden" name="selToriFromMonth"	value="<%= mid(agstrToriFrom,6,2) %>">
	<input type="hidden" name="selToriFromDay"		value="<%= right(agstrToriFrom,2) %>">
	
	<input type="hidden" name="selToriToYear"		value="<%= left(agstrToriTo,4) %>">
	<input type="hidden" name="selToriToMonth"		value="<%= mid(agstrToriTo,6,2) %>">
	<input type="hidden" name="selToriToDay"		value="<%= right(agstrToriTo,2) %>">

<%'add sta Rev 11.1.17	業者取扱開始日・終了日%>
	<input type="hidden" name="selGToriFromYear"	value="<%= left(apstrGToriFrom,4) %>">
	<input type="hidden" name="selGToriFromMonth"	value="<%= mid(apstrGToriFrom,6,2) %>">
	<input type="hidden" name="selGToriFromDay"		value="<%= right(apstrGToriFrom,2) %>">
	
	<input type="hidden" name="selGToriToYear"		value="<%= left(apstrGToriTo,4) %>">
	<input type="hidden" name="selGToriToMonth"		value="<%= mid(apstrGToriTo,6,2) %>">
	<input type="hidden" name="selGToriToDay"		value="<%= right(apstrGToriTo,2) %>">
<%'add end Rev 11.1.17%>

	<input type="hidden" name="selSTanYear"			value="<%= left(agstrSTan,4) %>">
	<input type="hidden" name="selSTanMonth"		value="<%= mid(agstrSTan,6,2) %>">
	<input type="hidden" name="selSTanDay"			value="<%= right(agstrSTan,2) %>">
	
	<input type="hidden" name="txtHTanka"		value="<%= agdblHTanka %>">
	<input type="hidden" name="txtHSTanka"		value="<%= agdblHSTanka %>">
	<input type="hidden" name="txtTTanka"		value="<%= agdblTTanka %>">
	<input type="hidden" name="txtTSTanka"		value="<%= agdblTSTanka %>">
	<input type="hidden" name="selTanTani"		value="<%= Request("selTanTani") %>">
	<input type="hidden" name="selHaTani"		value="<%= Request("selHaTani") %>">
	<input type="hidden" name="txtHacchu"		value="<%= agdblHacchuIrisu %>">
	<input type="hidden" name="selShohiKbn"		value="<%= Request("selShohiKbn") %>">
	<input type="hidden" name="selHacchuKbn"	value="<%= Request("selHacchuKbn") %>">
	<input type="hidden" name="selButuKbn"		value="<%= Request("selButuKbn") %>">
	<input type="hidden" name="selSyokutiKbn"	value="<%= Request("selSyokutiKbn") %>">
	<input type="hidden" name="selSoubahinKbn"		value="<%= Request("selSoubahinKbn") %>">
	
	<input type="hidden" name="selZaiko"		value="<%= Request("selZaiko") %>">
	<input type="hidden" name="selHacchu"		value="<%= Request("selHacchu") %>">
	<input type="hidden" name="txtIrisu"		value="<%= agdblIrisu %>">
	<input type="hidden" name="txtHurikae"		value="<%= agdbcHurikae %>">
	
	<input type="hidden" name="txtGenka"		value="<%= agdblGenka %>">			

<%
'追加 2001/06/27 by yamamura --s%>

	<input type="hidden" name="hidHanseihinNm" value="<%=Request("hidHanseihinNm")%>">
	<input type="hidden" name="hidDaiNm" value="<%=Request("hidDaiNm")%>">
	<input type="hidden" name="hidChuNm" value="<%=Request("hidChuNm")%>">
	<input type="hidden" name="hidHaisoNm" value="<%=Request("hidHaisoNm")%>">
	<input type="hidden" name="hidChoTaniNm" value="<%=Request("hidChoTaniNm")%>">
	<input type="hidden" name="hidShiireKbnNm" value="<%=Request("hidShiireKbnNm")%>">
	<input type="hidden" name="hidKeihiKbnNm" value="<%=Request("hidKeihiKbnNm")%>">
	<input type="hidden" name="hidTanaNm" value="<%=Request("hidTanaNm")%>">

	<%'---Rev 10.8.2---------s%>
	<input type="hidden" name="hidPbNbKbnNm" value="<%=Request("hidPbNbKbnNm")%>">

	<!--<input type="hidden" name="hidTokusyuFlg"	value="<%=Request("hidTokusyuFlg")%>">-->
	<input type="hidden" name="hidJisyakanri"	value="<%=agstrJisyakanri%>">

	<!--商品情報-->
	<input type="hidden" name="hidMakerCD"		value="<%=Request("hidMakerCD")%>">
	<input type="hidden" name="hidMakerPCd"		value="<%=Request("hidMakerPCd")%>">
	<input type="hidden" name="hidKyotuShohinCD"value="<%=Request("hidKyotuShohinCD")%>">
	<input type="hidden" name="hidFDBFLG"		value="<%=Request("hidFDBFLG")%>">
	<input type="hidden" name="hidTBLFLG"		value="<%=Request("hidTBLFLG")%>">		
	<%'---Rev 10.8.2------e%>

	
<% if Request("selTikuList")<>"" or Request("selTenpoList")<>"" then	%>
	<input type="hidden" name="hidSinSiire" value="0">
<% else %>
	<input type="hidden" name="hidSinSiire" value="<%=Request("hidSinSiire")%>">
<% end if %>
	<input type="hidden" name="selTikuList" value="<%=Request("selTikuList")%>">
	<input type="hidden" name="selTenpoList" value="<%=Request("selTenpoList")%>">
<%'--- 2001/06/27 by yamamura --e%>
<%'∞∞∞ 項目追加 05/02/17 S ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞%>
	<INPUT type="hidden" name="hidHaisoKbn" value="<%=Request("hidHaisoKbn")%>">
	<INPUT type="hidden" name="NewHurikaeDt" value="<%=agstrNewHurikaeDt%>">
		<INPUT type="hidden" name="hidNewHurikaeDtY" value="<%=agstrNewHurikaeDtY%>">
		<INPUT type="hidden" name="hidNewHurikaeDtM" value="<%=agstrNewHurikaeDtM%>">
		<INPUT type="hidden" name="hidNewHurikaeDtD" value="<%=agstrNewHurikaeDtD%>">
	<INPUT type="hidden" name="hidHurikaeKbn" value="<%=aglngHurikaeKbn%>">
	<INPUT type="hidden" name="hidNewHurikaeKbn" value="<%=aglngNewHurikaeKbn%>">
	<INPUT type="hidden" name="txtNewHurikae" value="<%=cfSetZero(Request("txtNewHurikae"))%>">
<%'∞∞∞ 項目追加 05/02/17 E ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞%>
<!-- add-sta 2005/08/04 by H.Abe Rev5.8.4 -->
	<input type="hidden" name="hidTenpoTankaKbn" value="<%= aglngTenpoTankaKbn%>">
	<input type="hidden" name="hidShinTenpoTankaKbn" value="<%= aglngShinTenpoTankaKbn%>">
	<input type="hidden" name="rdTenpoTankaKbn" value="<%= aglngTenpoTankaKbn%>">
	<input type="hidden" name="rdShinTenpoTankaKbn" value="<%= aglngShinTenpoTankaKbn%>">
	<input type="hidden" name="selHaisoPattern" value="<%= aglngHaisoPatternCd%>">
	<input type="hidden" name="hidHaisoPatternNm" value="<%= agstrHaisoPatternNm%>">
<!-- add-end 2005/08/04 by H.Abe Rev5.8.4 -->

	<%'---Rev 13.6.6---------s%>
	<input type="hidden" name="rdoLossKbn"		value="<%=apintLossKbn%>">
	<input type="hidden" name="selHanseihinFromYear"	value="<%= left(agstrHanseihinFrom,4) %>">
	<input type="hidden" name="selHanseihinFromMonth"	value="<%= mid(agstrHanseihinFrom,6,2) %>">
	<input type="hidden" name="selHanseihinFromDay"		value="<%= right(agstrHanseihinFrom,2) %>">	
	<input type="hidden" name="txtHanseihinGenka"		value="<%=agdblHanseihinGenka%>">
	<%'---Rev 13.6.6---------e%>
	
<%End sub%>

<%
function afTourokuChk()
'************************************************************************
'*  関数名　　: Sub afTourokuChk() 
'*  機能概要　: データ登録時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/03/16 Ver 001 版数を001とする  by 大谷
'*  更新履歴　: 2001/12/14 Ver 002 諸口重複チェック・相場品使用区分チェック追加  by 宮城
'************************************************************************

	afTourokuChk = false
	
	'データベース接続
	call cfConnectDatabase

	if agstrGShokuCd <> "" then
	
		xStr = "select 業者CD from M_業者企業食材 " _
		     & "where 業者CD = " & aglngGyoshaCd & " and 業者食材CD  = '" & agstrGShokuCd & "' and 企業CD = " & aglngKigyoCd
		
		objRS.Open xStr,objConn
		if not(objRS.EOF) then
			%>
			<BODY>
				<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%><TR align=center><TD NOWRAP align=center>
				<CENTER><FONT color=red><STRONG>
					業者食材マスタの<br>
					業者コード「<% = aglngGyoshaCd %>」・業者食材コード「<% = agstrGShokuCd  %>」・企業コード「<% = aglngKigyoCd  %>」は、<br>
					登録済みです</strong></font>
				<P>
				<FORM action="meisai.asp" method="post" target="fraMeisai" name=form1>
					<INPUT type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" name=reset1>
			<%if request("hidXphase") <> "" then%>
					<input type="hidden" name="hidPhase" value="<%=P_CGUPD%>">
			<%else
				select case agintPhase
				case P_KADD
			%>		<INPUT type="hidden" name="hidPhase" value="<%=P_CKADD%>">
			<%
				case P_GADD
			%>		<INPUT type="hidden" name="hidPhase" value="<%=P_CGADD%>">
			<%
				end select
			end if
			call asHiddenHTML
					%>
					
				</FORM></CENTER></TD></TR>
				</TABLE>
			</BODY>
			</HTML>
			<%
			'データベース接続解除
			call cfCloseDatabase
			exit function
		end if
		objRS.close	

	end if
	
	if agintPhase < P_GADD then
	
		'データ重複チェック
		xStr = "select 企業CD from M_企業食材 where 企業CD = " & aglngKigyoCd & " and 企業食材CD = '" & agstrKShokuCd & "'"
		objRS.Open xStr,objConn
		if not(objRS.EOF) then
			%>
			<BODY>
				<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%><TR align=center><TD NOWRAP align=center>
				<CENTER><FONT color=red ><STRONG>
					企業食材マスタの<br>
					企業コード「<% = aglngKigyoCd %>」・企業食材コード「<% = agstrKShokuCd  %>」は登録済みです</strong></font>
				<P>
				<FORM action="meisai.asp" method="post" target="fraMeisai" name=form1>
					<INPUT type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" name=reset1>
			<%
				select case agintPhase
				case P_KADD
			%>		<INPUT type="hidden" name="hidPhase" value="<%=P_CKADD%>">
			<%
				case P_GADD
			%>		<INPUT type="hidden" name="hidPhase" value="<%=P_CGADD%>">
			<%
				end select
				call asHiddenHTML
					%>
					
				</FORM></CENTER></TD></TR>
				</TABLE>
			</BODY>
			</HTML>
			<%
			'データベース接続解除
			call cfCloseDatabase
			exit function
		end if
		objRS.close
	end if
	
	if Request("selSyokutiKbn") = 1 then
		if asChkSyokuchi() = false then
					%>
				<BODY>
					<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%><TR align=center><TD NOWRAP align=center>
					<CENTER><FONT color=red ><STRONG>
						業者食材名称「<% = agstrGSM  %>」が既に諸口として登録済みです</strong></font>
					<P>
					<FORM action="meisai.asp" method="post" target="fraMeisai" name=form1>
						<INPUT type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" name=reset1>
				<%  select case agintPhase
					case P_KADD
				%>		<INPUT type="hidden" name="hidPhase" value="<%=P_CKADD%>">
				<%
					case P_GADD
				%>		<INPUT type="hidden" name="hidPhase" value="<%=P_CGADD%>">
				<%	end select
					call asHiddenHTML%>
						</FORM></CENTER></TD></TR>
					</TABLE>
				</BODY>
				</HTML>
				<%
			'データベース接続解除
			call cfCloseDatabase
			exit function
		end if
	else
		if cint(Request("selSoubahinKbn")) = 2 then
			if asSoubahinShiyou() = false then
						%>
					<BODY>
						<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%><TR align=center><TD NOWRAP align=center>
						<CENTER><FONT color=red ><STRONG><% = agstrGSM  %></strong></font>
						<P>
						<FORM action="meisai.asp" method="post" target="fraMeisai" name=form1>
							<INPUT type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" name=reset1>
					<%	select case agintPhase
						case P_KADD
					%>		<INPUT type="hidden" name="hidPhase" value="<%=P_CKADD%>">
					<%
						case P_GADD
					%>		<INPUT type="hidden" name="hidPhase" value="<%=P_CGADD%>">
					<%	end select
						call asHiddenHTML%>							
						</FORM></CENTER></TD></TR>
						</TABLE>
					</BODY>
					</HTML>
					<%
				'データベース接続解除
				call cfCloseDatabase
				exit function
			end if
		end if
	end if
	'データベース接続解除
	call cfCloseDatabase		

	afTourokuChk = true
	
end function
%>

<%
function afKoushinChk()
'************************************************************************
'*  関数名　　: Sub afKoushinChk() 
'*  機能概要　: データ更新時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/03/16 Ver 001 版数を001とする  by 大谷
'*  更新履歴　: 2001/12/14 Ver 002 諸口重複チェック・相場品使用区分チェック追加  by 宮城
'************************************************************************

	afKoushinChk = false

	'データベース接続
	call cfConnectDatabase
	
	if (aglngShokuzaiID<>"0") then
		
		if agstrGShokuCd <> "" then
	
			xStr = "select 業者CD from M_業者企業食材 " _
			     & "where 業者CD = " & aglngGyoshaCd & " and 業者食材CD  = '" & agstrGShokuCd & "' " & _
			       "and 企業CD = " & aglngKigyoCd & " and 食材ID <> " & aglngShokuzaiID
			
			objRS.Open xStr,objConn
			if not(objRS.EOF) then
				%>
				<BODY>
					<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%><TR align=center><TD NOWRAP align=center>
					<CENTER><FONT color=red ><STRONG>
						業者食材マスタの<br>
						業者コード「<% = aglngGyoshaCd %>」・業者食材コード「<% = agstrGShokuCd  %>」・企業コード「<% = aglngKigyoCd  %>」は、<br>
						登録済みです</strong></font>
					<P>
					<FORM action="meisai.asp" method="post" target="fraMeisai" name=form1>
						<INPUT type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" name=reset1>
						<%if cint(request("hidXphase")) <> "" then%>
							<input type="hidden" name="hidPhase" value="<%=P_CGUPD%>">
						<%else%>
							<INPUT type="hidden" name="hidPhase" value="<%=P_CKUPD%>">
						<%end if
							call asHiddenHTML
						%>						
					</FORM></CENTER></TD></TR>
					</TABLE>
				</BODY>
				</HTML>
				<%
				'データベース接続解除
				call cfCloseDatabase
				exit function
			end if
			objRS.close	

		end if
		'★業者企業食材マスタのデータ削除チェック
		xStr = "select 業者CD from M_業者企業食材 where 食材ID = " & aglngShokuzaiID
		objRS.Open xStr,objConn
	
		if objRS.EOF then
			
			%>
			<BODY>
				<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%>
				<TR align=center>
					<TD NOWRAP align=center>
					<CENTER>
						<FONT color=red ><STRONG>
						業者企業食材マスタの<br>
						業者コード「<% = aglngGyoshaCd %>」・業者食材コード「<% = agstrGShokuCd %>」・企業コード「<% = aglngKigyoCd %>」は、<br>
						ユーザによりすでにデータが削除されています</STRONG></FONT>	</CENTER></TD></TR>
				</TABLE>
				</BODY>
			</HTML>
			<%
			'データベース接続解除
			call cfCloseDatabase
			exit function
		end if
		objRS.close
	end if	
	
	if Request("selSyokutiKbn") = 0 then
		if Request("selSoubahinKbn") = 2 then
			if asSoubahinShiyou() = false then
						%>
					<BODY>
						<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%><TR align=center><TD NOWRAP align=center>
						<CENTER><FONT color=red ><STRONG><% = agstrGSM  %></strong></font>
						</CENTER></TD></TR>
						</TABLE>
					</BODY>
					</HTML>
					<%
				'データベース接続解除
				call cfCloseDatabase
				exit function
			end if
		end if
	end if
	
	
	if agintPhase <> P_GUPD then

		'★企業食材マスタのデータ削除チェック
		xStr = "select 企業CD from M_企業食材 where 企業CD = " & aglngKigyoCd & " and 企業食材CD = '" & agstrKShokuCd & "'"
		objRS.Open xStr,objConn
	
		if objRS.EOF then
			%>
			<BODY>
				<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%>
				<TR align=center>
					<TD NOWRAP align=center>
					<CENTER>
						<FONT color=red ><STRONG>
						企業食材マスタの<br>企業コード「<% = aglngKigyoCd %>」・企業食材コード「<% = agstrKShokuCd %>」は、<br>
						ユーザによりすでにデータが削除されています
						</STRONG></FONT>	
					</CENTER></TD></TR>
				</TABLE>
				</BODY>
			</HTML>
			<%
			'データベース接続解除
			call cfCloseDatabase
			exit function
		end if	
	
	end if
	afKoushinChk = true
	
	'データベース接続解除
	call cfCloseDatabase
end function

%>
<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/06/27 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 99
		apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select	
	
	if agstrProgId = "GMF480" and  apintMsgCd <= 6 then%>
		<body onload="parent.opener.asListSubmit();">
<%	else%>
		<body>
<%	end if%>	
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

function asChkSyokuchi()
'************************************************************************
'*  関数名　　: function asChkSyokuchi() 
'*  機能概要　: 諸口の重複チェック
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: データベース接続後のみ有効
'*  更新履歴　: 2001/12/12 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apstrsql 

	agstrGSM = ""
	asChkSyokuchi = false
	asChkSyokuchi = true

	exit function
	apstrsql = "select 企業CD,業者食材名称 from M_業者企業食材"
	apstrsql = apstrsql & " where 業者CD = " & aglngGyoshaCd & ""
	apstrsql = apstrsql & " AND 企業CD = " & aglngKigyoCd & ""
	apstrsql = apstrsql & " AND 諸口区分 = 1"
	objRS.Open apstrsql,objConn
	if objRS.EOF = false then
		agstrGSM = objRS("業者食材名称")
		objRS.close
		exit function
	end if
	objRS.close
	asChkSyokuchi = true
end function

function asSoubahinShiyou()
'************************************************************************
'*  関数名　　: function asSoubahinShiyou() 
'*  機能概要　: 相場品使用区分チェック
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: データベース接続後のみ有効
'*  更新履歴　: 2001/12/14 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apstrsql 

	agstrGSM = ""
	asSoubahinShiyou = false
	apstrsql = "select 相場品使用区分 from M_企業仕入先"
	apstrsql = apstrsql & " where 仕入先CD = " & aglngGyoshaCd & ""
	apstrsql = apstrsql & " AND 企業CD = " & aglngKigyoCd 
	objRS.Open apstrsql,objConn
	if objRS.EOF then
	    call csOutputLogTxt(err.number, "asSoubahinShiyou(kakunin.asp):DATA_NONE【SQL】" & apstrsql, "Error","gmf470")
		agstrGSM = "企業仕入先マスタが他のユーザにより削除されています"
		objRS.close
		exit function
	else
		if cint(objRS("相場品使用区分")) = 0 then
			agstrGSM = "相場品使用区分が「使用不可」のため「相場品」の登録はできません"
			objRS.close
			exit function
		end if
	end if
	objRS.close
	asSoubahinShiyou = true
end function
%>
