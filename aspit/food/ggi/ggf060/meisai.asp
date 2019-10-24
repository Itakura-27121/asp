<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/02/05 Ver 001 版数を001とする  by 中本
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************

	Dim agintRcdNum					'レコードナンバー
	Dim aglngTotalData				'検索データ総数
	Dim agstrTblData()				'検索結果データ
	Dim agblnResultFlg				'検索結果フラグ
	Dim agintHyojiKensu				'検索結果の表示件数
	Dim agintError					'ｴﾗｰ用変数

	Dim agstrTaisyobi				'対象年月日
	Dim agstrTaisyoYM				'対象年月
	Dim aglngKigyoCd				'企業CD
	Dim aglngTenpoCd				'店舗ｺｰﾄﾞ
	Dim aglngBumonCd				'部門ｺｰﾄﾞ
	Dim agintKensakuHoko			'検索方向
'	Dim agintTenpoKbn				'店舗区分

	Dim agstrShimeYM_Last			'締年月	
	Dim agstrZKanriDate_F			'在庫ファイル更新可能期間From
	Dim	agstrZKanriDate_T			'在庫ファイル更新可能期間To
	Dim agintTankaKbn				'単価計算区分(0:最終仕入単価、1:月別総平均単価)
	Dim agstrKessanD				'決算日
    Dim agstrKessanM				'決算月
    Dim agintNendoFlg				'年度ﾌﾗｸﾞ
    Dim agintGetudoFlg				'月度ﾌﾗｸﾞ
	Dim agstrTankaNm					
	Dim agstrProcID					'処理ID
	
	'取得データ列インデックス
	Const COL_RIYUCD = 0			'理由CD
	Const COL_RIYUNM = 1			'理由名
	Const COL_SYOKUZAICD = 2		'食材CD
	Const COL_SYOKUZAINM = 3		'食材名
	Const COL_SURYO = 4				'廃棄数量
	Const COL_TANI = 5				'単位
	Const COL_TANKA = 6				'単価
	Const COL_KINGAKU = 7			'廃棄金額

%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//明細画面の値を取得
function afSendData(agintPhase,aglngRiyuCd,agstrRiyuNm,aglngSyokuzaiCd,agstrSyokuzaiNm
				   ,aglngSuryo,agstrTaniNm,aglngTanka,aglngKingaku)
{

	document.frmSendData.hidPhase.value = agintPhase;	            //処理ﾌｪｰｽﾞ
	document.frmSendData.hidRiyuCd.value = aglngRiyuCd;		        //廃棄理由ｺｰﾄﾞ
	document.frmSendData.hidRiyuNm.value = agstrRiyuNm;	            //廃棄理由名称
	document.frmSendData.hidSyokuzaiCd.value = aglngSyokuzaiCd;	    //企業食材CD
	document.frmSendData.hidSyokuzaiNm.value = agstrSyokuzaiNm;	    //企業食材名称
	document.frmSendData.hidSuryo.value = aglngSuryo;               //数量
	document.frmSendData.hidTaniNm.value = agstrTaniNm;				//単位名
	document.frmSendData.hidTanka.value = aglngTanka;				//単価
	document.frmSendData.hidKingaku.value = aglngKingaku;			//金額

	frmSendData.submit();
	
}

//コマンド画面の変更処理(締処理済み時)
function afCommandRedraw(apstrProcID,apintSrchFlg)
{

	if(apstrProcID!=''){
		parent.fraCommand.location.href="command.asp?hidProcID=" + apstrProcID + "&hidSrchFlg=" + apintSrchFlg;
	}else{
		parent.fraCommand.location.href="command.asp?hidProcID=" + apstrProcID + "&hidSrchFlg=1";
	}

}
//入力画面の変更処理(締処理済み時)
function afNyuryokuRedraw()
{
	parent.fraUpdate.location.href="../null.asp";
}


//前ページまたは次ページ押下時、入力部編集中か？
function afEditChk()
{

	//在庫管理可能期間内か？
	if((document.frmBeforedata.hidZKanriDate_F.value<=document.frmBeforedata.hidTaisyobi.value) &&
	  (document.frmBeforedata.hidTaisyobi.value<=document.frmBeforedata.hidZKanriDate_T)){
		//食材CDが指定されてたら編集中と判断
		if (parent.fraUpdate.document.frmNyuryoku.hidSyokuzaiCd.value!=0){
			//改ページ確認
		    if (confirm("変更された内容が無効になります。よろしいですか？")==false){
		        return false;
		    }
		}
	}
	
	return true;
}

//-->
</script>

<%
	'メイン
	call asMain
	
sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub

	'パラメータ情報の取得
	call asGetParams
	
	'明細表示
	call asMeisaiHTML	
	
End sub
%>

<%
Sub asGetParams()
'************************************************************************
'*  関数名　　: Sub asGetParams() 
'*  版数　　　: 001
'*  機能概要　: パラメータ情報の取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/05 Ver 001 版数を001とする  by 中本
'************************************************************************
	
	'企業コード
	aglngKigyoCd = Session("wk_ComCD")

	'表示件数
	agintHyojiKensu = 7

	'処理ID
	agstrProcID = Request("hidProcID")

	'対象年月日
	if Request("hidTaisyobi") = "" then
		agstrTaisyobi = Request("TaisyoYear") _
					    & "/" & Right("00" & Request("TaisyoMonth"),2) _
  					    & "/" & Right("00" & Request("TaisyoDay"),2) 
 	else
		agstrTaisyobi = Request("hidTaisyobi")
	end if

	'店舗コード
	if Request("hidTenpoCd") = ""  then
		aglngTenpoCd = Request("selTenpo")
	else
		aglngTenpoCd = Request("hidTenpoCd")
	end if
	
	'部門コード
	if Request("hidBumonCd") = ""  then
		aglngBumonCd = Request("selBumon")
	else
		aglngBumonCd = Request("hidBumonCd")
	end if

	'検索方向
	if Request("hidKensakuHoko") = ""  then
		agintKensakuHoko = 0
	else
		agintKensakuHoko = Request("hidKensakuHoko")
	end if

	'検索開始レコード位置設定
	agintRcdNum = Request("hidRcdNumber")
	
	'決算月、決算日
	agstrKessanD = Request("hidKessanD")
    agstrKessanM = Request("hidKessanM")
	'年ﾌﾗｸﾞ、月ﾌﾗｸﾞ
    agintNendoFlg = Request("hidNendoFlg")
    agintGetudoFlg = Request("hidGetudoFlg")

	'在庫締年月
	agstrShimeYM_Last = Request("hidYM_Shime_Last")
    
	'在庫ファイル更新可能範囲
	agstrZKanriDate_F = Request("hidZKanriDate_F")
	agstrZKanriDate_T = Request("hidZKanriDate_T")
    
    '単価計算区分
    agintTankaKbn = Request("hidTankaKbn")
    
    '店舗区分
'    agintTenpoKbn = Request("hidTenpoKbn")

End sub
%>

<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/05 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apstrSql 
	
	'SQL文作成
	call asMakeSql(apstrSql)

	'検索データの取得
	agblnResultFlg = cfMkSearchTbl(apstrSql,agintKensakuHoko,Cint(agintHyojiKensu),agintRcdNum,aglngTotalData,agstrTblData,True)

	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		'検索データ総数設定
		aglngTotalData = 0
		agintError = agblnResultFlg
		call asErrorHTML()
		exit sub
	case SQL_NG
	'エラー
		agintError = SQL_NG
		call asErrorHTML()
		exit sub
	case else
	'検索データ表示
		call asEditHTML
	end select	
End sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/05 Ver 001 版数を001とする  by 中本
'************************************************************************
	'HTML作成
%>
<%	if (agstrZKanriDate_F <= agstrTaisyobi) and (agstrTaisyobi <= agstrZKanriDate_T) then %>		
		<BODY onload="JavaScript:afSendData('0','0','','0','','0','','0','0');afCommandRedraw('<%=agstrProcID%>','1');"> 
<%	else%>
		<BODY onload="JavaScript:afNyuryokuRedraw();afCommandRedraw('<%=agstrProcID%>','0');">
<%	end if%>
	
	<!--ボタン・件数部-->
	<TABLE ALIGN=center BORDER="0" CELLSPACING="0" CELLPADDING="0" width=720>
		<TR>
			<TD width=20% >　</TD>
			<TD width=60% align=center>
<%	'ページ判定処理
	select case agblnResultFlg
	
	'初回検索時,残りデータ無しの処理
	case BUTTON_NONE%>
		<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1">
			<TR>
				<TD width=25%>　
					<LABEL style="WIDTH: 75px" width=75></LABEL></TD>
<%	'最後のページのときの処理
	case BUTTON_BACK%>
		<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1">
			<TR>
				<TD  width=25% align=right>　
					<INPUT type="button" value="前のデータ" name=btnBefore style="WIDTH: 75px" width=75 
					onclick="if(afEditChk()){frmBeforedata.submit();}"></TD>

<%	'途中のページのときの処理
	case BUTTON_BOTH%>
		<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1">
			<TR>
				<TD  width=25% align=right>　
					<INPUT type="button" value="前のデータ" name=btnBefore style="WIDTH: 75px" width=75 
					onclick="if(afEditChk()){frmBeforedata.submit();}"></TD>

<%	'最初のページのときの処理
	case BUTTON_NEXT%>
		<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1">
			<TR>
				<TD width=25% align=right>　
					<LABEL style="WIDTH: 75px" width=75></LABEL></TD>
<%	end select%>

				<TD width=50% align=center>
					<TABLE width=200 BORDER="1" CELLSPACING="0" CELLPADDING="0"
						   bordercolor		=<% = GG_TABLE_BORDERCOLOR %> 
						   bordercolordark	=<% = GG_TABLE_BORDERCOLORDARK %> 
						   bordercolorlight	=<% = GG_TABLE_BORDERCOLORLIGHT %>>
							<TR>		
							<TD NOWRAP ALIGN="center" bgcolor=<% = GG_TABLE_TITLE %> height=21px>
								<FONT color=white>件数：</FONT>
								<FONT color=white><STRONG><% = aglngTotalData %></STRONG></FONT>
								<FONT color=white>件（<% = agintRcdNum/agintHyojiKensu+1%> / <% = (Clng(aglngTotalData)+agintHyojiKensu-1)\agintHyojiKensu %>ページ）
								</FONT></TD>
							</TR>	
					</TABLE>	
				</TD>
				<TD width=25% align=left>

<%	if (agblnResultFlg = BUTTON_BOTH) or (agblnResultFlg = BUTTON_NEXT) then%>
				<INPUT type="button" value="次のデータ" name=btnAfter style="WIDTH: 75px" width=75 
				onclick="if(afEditChk()){frmNextdata.submit();}">
<%	end if%>
				</TD></TR></TABLE>			

<%	call asKekkaTbl	%>

	</TD>
	</TR>
		<FORM action="meisai.asp" method="post" name="frmBeforedata" target="fraMeisai">
			<INPUT type="hidden" name="hidKensakuHoko" value=2>									
			<INPUT type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
			<INPUT type="hidden" name="hidTotalData" value="<% = aglngTotalData %>">
			<INPUT type="hidden" name="hidHyojiKensu" value="<% = agintHyojiKensu %>">
			<INPUT type="hidden" name="hidTaisyobi" value="<% = agstrTaisyobi %>">
			<INPUT type="hidden" name="hidTaisyoYM" value="<% = agstrTaisyobi %>">
			<INPUT type="hidden" name="hidTenpoCd" value="<% = aglngTenpoCd %>">
			<INPUT type="hidden" name="hidBumonCd" value="<% = aglngBumonCd %>">
			<INPUT type="hidden" name="hidYM_Shime_Last" value="<% = agstrShimeYM_Last %>">
			<input type="hidden" name="hidZKanriDate_F" value="<%= agstrZKanriDate_F%>">
			<input type="hidden" name="hidZKanriDate_T" value="<%= agstrZKanriDate_T%>">
			<INPUT type="hidden" name="hidKessanD" value="<% = agstrKessanD %>">
			<INPUT type="hidden" name="hidKessanM" value="<% = agstrKessanM %>">
			<INPUT type="hidden" name="hidNendoFlg" value="<% = agintNendoFlg %>">
			<INPUT type="hidden" name="hidGetudoFlg" value="<% = agintGetudoFlg %>">
			<INPUT type="hidden" name="hidTankaKbn" value="<% = agintTankaKbn %>">
			<input type="hidden" name="hidProcID" value="<% = agstrProcID %>">
		</FORM>
		
		<!--次ボタン用フォーム-->
		<FORM action="meisai.asp" method="post" name="frmNextdata" target="fraMeisai">
			<INPUT type="hidden" name="hidKensakuHoko" value=1>
			<INPUT type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
			<INPUT type="hidden" name="hidTotalData" value="<% = aglngTotalData %>">
			<INPUT type="hidden" name="hidHyojiKensu" value="<% = agintHyojiKensu %>">
			<INPUT type="hidden" name="hidTaisyobi" value="<% = agstrTaisyobi %>">
			<INPUT type="hidden" name="hidTenpoCd" value="<% = aglngTenpoCd %>">
			<INPUT type="hidden" name="hidBumonCd" value="<% = aglngBumonCd %>">
			<INPUT type="hidden" name="hidYM_Shime_Last" value="<% = agstrShimeYM_Last %>">
			<input type="hidden" name="hidZKanriDate_F" value="<%= agstrZKanriDate_F%>">
			<input type="hidden" name="hidZKanriDate_T" value="<%= agstrZKanriDate_T%>">
			<INPUT type="hidden" name="hidKessanD" value="<% = agstrKessanD %>">
			<INPUT type="hidden" name="hidKessanM" value="<% = agstrKessanM %>">
			<INPUT type="hidden" name="hidNendoFlg" value="<% = agintNendoFlg %>">
			<INPUT type="hidden" name="hidGetudoFlg" value="<% = agintGetudoFlg %>">
			<INPUT type="hidden" name="hidTankaKbn" value="<% = agintTankaKbn %>">
			<input type="hidden" name="hidProcID" value="<% = agstrProcID %>">
		</FORM>

		<!--入力部用フォーム-->
<%	if (agstrZKanriDate_F <= agstrTaisyobi) and (agstrTaisyobi <= agstrZKanriDate_T) then %>		
		<FORM action="update.asp" method="post" name="frmSendData" target="fraUpdate">
			<INPUT type="hidden" name="hidPhase">
			<INPUT type="hidden" name="hidTaisyobi" value="<% = agstrTaisyobi %>">
			<INPUT type="hidden" name="hidTaisyoYM" value="<% = agstrTaisyoYM %>">
			<INPUT type="hidden" name="hidTenpoCd" value="<% = aglngTenpoCd %>">
			<INPUT type="hidden" name="hidBumonCd" value="<% = aglngBumonCd %>">
			<INPUT type="hidden" name="hidRiyuCd">
			<INPUT type="hidden" name="hidRiyuNm">
			<INPUT type="hidden" name="hidSyokuzaiCd">
			<INPUT type="hidden" name="hidSyokuzaiNm">
			<INPUT type="hidden" name="hidSuryo">
			<INPUT type="hidden" name="hidTaniNm">
			<INPUT type="hidden" name="hidTanka">
			<INPUT type="hidden" name="hidKingaku">
			<INPUT type="hidden" name="hidYM_Shime_Last" value="<% = agstrShimeYM_Last %>">
			<input type="hidden" name="hidZKanriDate_F" value="<%= agstrZKanriDate_F%>">
			<input type="hidden" name="hidZKanriDate_T" value="<%= agstrZKanriDate_T%>">
			<INPUT type="hidden" name="hidKessanD" value="<% = agstrKessanD %>">
			<INPUT type="hidden" name="hidKessanM" value="<% = agstrKessanM %>">
			<INPUT type="hidden" name="hidNendoFlg" value="<% = agintNendoFlg %>">
			<INPUT type="hidden" name="hidGetudoFlg" value="<% = agintGetudoFlg %>">
			<INPUT type="hidden" name="hidTankaKbn" value="<% = agintTankaKbn %>">
			<input type="hidden" name="hidExeFlg" value="99">							    <!--実行フラグ(99：未実行)-->
			<input type="hidden" name="hidProcID" value="<% = agstrProcID %>">
		</FORM>
<%	end if%>
	</table>

	</BODY>
	</HTML>

<%
end sub
%>

<%
Sub asKekkaTbl()
'************************************************************************
'*  関数名　　: Sub asKekkaTbl() 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 	
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/05 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim aplngIdx		'ループカウンタ
	Dim apstrLinkHtml	'在庫締処理前の場合は変更可能に
	%>
	<table WIDTH="740px" height="30px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" 
									bordercolor=<% = GG_TABLE_BORDERCOLOR %> 
									bordercolordark=<% = GG_TABLE_BORDERCOLORDARK %> 
									bordercolorlight=<% = GG_TABLE_BORDERCOLORLIGHT %>>
		<tr>
			<td noWrap width="200px" height="26px" bgcolor=<% = GG_TABLE_TITLE %> ALIGN="center"> 
											<font color="white">廃棄理由</font></td>
			<td noWrap width="*" height="26px" bgcolor=<% = GG_TABLE_TITLE %> ALIGN="center"> 
											<font color="white">食材名【規格】</font></td>
			<td noWrap width="90px" height="26px" bgcolor=<% = GG_TABLE_TITLE %> ALIGN="center"> 
											<font color="white">廃棄数量</font></td>
			<td noWrap width="70px" height="26px" bgcolor=<% = GG_TABLE_TITLE %> ALIGN="center"> 
											<font color="white">単位</font></td>
			<td noWrap width="90px" height="26px" bgcolor=<% = GG_TABLE_TITLE %> ALIGN="center"> 
											<font color="white">単価</font></td>
			<td noWrap width="90px" height="26px" bgcolor=<% = GG_TABLE_TITLE %> ALIGN="center"> 
											<font color="white">金額</font></td>
		</tr>
		
		
<%		for aplngIdx = 0 to ubound(agstrTblData,2)%>
				<tr height="15px">
					<td noWrap bgcolor=<%= GG_TABLE_FIELD %> ALIGN="left">
											<%= cfSetSpace(agstrTblData(COL_RIYUNM,aplngIdx)) %></td>
					<td noWrap bgcolor=<% = GG_TABLE_FIELD %> ALIGN="left">
<%					if (agstrZKanriDate_F <= agstrTaisyobi) and (agstrTaisyobi <= agstrZKanriDate_T) then %>		
						<a href="JavaScript:afSendData('1','<%=agstrTblData(COL_RIYUCD,aplngIdx)%>'
													  ,'<%=agstrTblData(COL_RIYUNM,aplngIdx)%>'
													  ,'<%=agstrTblData(COL_SYOKUZAICD,aplngIdx)%>'
													  ,'<%=agstrTblData(COL_SYOKUZAINM,aplngIdx)%>'
													  ,'<%=agstrTblData(COL_SURYO,aplngIdx)%>'
													  ,'<%=agstrTblData(COL_TANI,aplngIdx)%>'
													  ,'<%=agstrTblData(COL_TANKA,aplngIdx)%>'
													  ,'<%=agstrTblData(COL_KINGAKU,aplngIdx)%>');">
													  <%= left(cfSetSpace(agstrTblData(COL_SYOKUZAINM,aplngIdx)),24) %></a></td>
<%					else%>
						<%= left(cfSetSpace(agstrTblData(COL_SYOKUZAINM,aplngIdx)),24) %></td>													  
<%					end if%>						  
					<td noWrap bgcolor=<%= GG_TABLE_FIELD %> ALIGN="right">
											<%= FormatNumber(cfSetZero(agstrTblData(COL_SURYO,aplngIdx)),3,,,-1) %></td>
					<td noWrap bgcolor=<%= GG_TABLE_FIELD %> ALIGN="left">
											<%= cfSetSpace(agstrTblData(COL_TANI,aplngIdx)) %></td>
					<td noWrap bgcolor=<%= GG_TABLE_FIELD %> ALIGN="right">
											<%= FormatNumber(cfSetZero(agstrTblData(COL_TANKA,aplngIdx)),2,,,-1) %></td>
					<td noWrap bgcolor=<%= GG_TABLE_FIELD %> ALIGN="right">
											<%= FormatNumber(cfSetZero(agstrTblData(COL_KINGAKU,aplngIdx)),0) %></td>
				</tr>
<%		next%>

<!--ﾒﾆｭｰ画面に戻る-->
<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
</form>
	
<!--ﾛｸﾞｲﾝID入力画面に戻る-->
<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
</form>
	</table>
<%
end sub
%>

<%
Sub asMakeSql(apstrSQL)
'************************************************************************
'*  関数名　　: Sub asMakeSql() 
'*  版数　　　: 001
'*  機能概要　: SQL作成
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/05 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim aplngZaikoFlg		'参照ファイル・・・0：食材廃棄F　1：在庫履歴F
	Dim apstrDate

	'対象年月取得
	call csGetGetudo(agstrTaisyobi,agstrKessanD,agintGetudoFlg,agstrTaisyoYM)
	
	'最新締日<対象年月か？
	if agstrShimeYM_Last<agstrTaisyoYM then		
		aplngZaikoFlg = 0	'食材F参照
	else
		aplngZaikoFlg = 1	'在庫履歴F参照

		'単価計算区分
		if agintTankaKbn = "0" then	
			agstrTankaNm = "当月末最終仕入出庫単価"
		else
			agstrTankaNm = "当月末月別総平均単価"
		end if
	end if	

	'SQL------------------------------------------------------------------------------------------------------------------
	apstrSQL = ""
	apstrSQL = apstrSQL & "SELECT G_食材廃棄F.廃棄理由CD"
	apstrSQL = apstrSQL & "     , M_廃棄理由.廃棄理由名称"
	apstrSQL = apstrSQL & "     , G_食材廃棄F.企業食材CD"
	apstrSQL = apstrSQL & "     , IsNull(VM_企業店舗食材.企業食材名称, '')"
	apstrSQL = apstrSQL & "        + CASE WHEN IsNull(VM_企業店舗食材.規格, '') = ''"
	apstrSQL = apstrSQL & "               THEN ''"
	apstrSQL = apstrSQL & "               ELSE '【' + VM_企業店舗食材.規格 + '】'"
	apstrSQL = apstrSQL & "           END "
	apstrSQL = apstrSQL & "     , Sum(G_食材廃棄F.廃棄数量)"
	apstrSQL = apstrSQL & "     , M_単位.単位名称 "
	'在庫履歴F参照時
	if aplngZaikoFlg = 1 then
		apstrSQL = apstrSQL & "     , G_在庫履歴F." & agstrTankaNm & ", Sum(G_在庫履歴F." & agstrTankaNm & "*G_食材廃棄F.廃棄数量) "
	else
		apstrSQL = apstrSQL & "     , G_食材廃棄F.廃棄単価, Sum(G_食材廃棄F.廃棄金額) "
	end if
	apstrSQL = apstrSQL & "  FROM (((G_食材廃棄F LEFT JOIN M_廃棄理由 ON (G_食材廃棄F.廃棄理由CD=M_廃棄理由.廃棄理由CD) "
	apstrSQL = apstrSQL & "AND (G_食材廃棄F.廃棄区分=M_廃棄理由.廃棄区分) " 
	apstrSQL = apstrSQL & "AND (G_食材廃棄F.企業CD=M_廃棄理由.企業CD)) "
	apstrSQL = apstrSQL & "INNER JOIN VM_企業店舗食材 ON (VM_企業店舗食材.企業食材CD=G_食材廃棄F.企業食材CD) " 
	apstrSQL = apstrSQL & "AND (VM_企業店舗食材.店舗CD=G_食材廃棄F.店舗CD)" 
	apstrSQL = apstrSQL & "AND (VM_企業店舗食材.企業CD=G_食材廃棄F.企業CD))"
	apstrSQL = apstrSQL & "LEFT JOIN M_単位 ON "
	apstrSQL = apstrSQL & "(CASE WHEN VM_企業店舗食材.新仕入先開始日>G_食材廃棄F.廃棄日 THEN "
	apstrSQL = apstrSQL & "VM_企業店舗食材.単価単位 ELSE VM_企業店舗食材.新単価単位 END)=M_単位.単位CD) "	
	'在庫履歴F参照時
	if aplngZaikoFlg = 1 then	
		apstrSQL = apstrSQL & "LEFT JOIN G_在庫履歴F ON (G_在庫履歴F.企業食材CD = G_食材廃棄F.企業食材CD) "
		apstrSQL = apstrSQL & "AND (G_在庫履歴F.部門CD = G_食材廃棄F.部門CD) "
		apstrSQL = apstrSQL & "AND (G_在庫履歴F.店舗CD = G_食材廃棄F.店舗CD) "
		apstrSQL = apstrSQL & "AND (G_在庫履歴F.企業CD = G_食材廃棄F.企業CD) "
		apstrSQL = apstrSQL & "AND (G_在庫履歴F.年月='" & agstrTaisyoYM & "') "
	end if

	apstrSQL = apstrSQL & "WHERE ((G_食材廃棄F.企業CD=" & aglngKigyoCd & ") " 
	apstrSQL = apstrSQL & "AND (G_食材廃棄F.店舗CD=" & aglngTenpoCd & ") "
	apstrSQL = apstrSQL & "AND (G_食材廃棄F.部門CD=" & aglngBumonCd & ") "
	apstrSQL = apstrSQL & "AND (G_食材廃棄F.廃棄日='" & agstrTaisyobi & "') "
	apstrSQL = apstrSQL & "AND (G_食材廃棄F.廃棄区分=1) "		'食材廃棄分のみ

	apstrSQL = apstrSQL & ")"
	apstrSQL = apstrSQL & " GROUP BY"
	apstrSQL = apstrSQL & "       G_食材廃棄F.廃棄理由CD"
	apstrSQL = apstrSQL & "     , M_廃棄理由.廃棄理由名称" 
	apstrSQL = apstrSQL & "     , G_食材廃棄F.企業食材CD"
	apstrSQL = apstrSQL & "     , VM_企業店舗食材.企業食材名称"
	apstrSQL = apstrSQL & "     , VM_企業店舗食材.規格"
	apstrSQL = apstrSQL & "     , G_食材廃棄F.廃棄区分"
	apstrSQL = apstrSQL & "     , M_単位.単位名称"
	'在庫履歴F参照時
	if aplngZaikoFlg = 1 then	
		apstrSQL = apstrSQL & ",G_在庫履歴F." & agstrTankaNm 
	else
		apstrSQL = apstrSQL & ",G_食材廃棄F.廃棄単価"
	end if
	apstrSQL = apstrSQL & " ORDER BY G_食材廃棄F.廃棄理由CD, G_食材廃棄F.企業食材CD" 
	

end sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/05 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apstrMsg  'エラーメッセージ
	
	'エラー分別
	select case agintError
		case SQL_DATA_NONE
			apstrMsg = "検索データはありませんでした"
		case SQL_DATA_DEL
			apstrMsg = "ユーザによりデータが削除されています<br>検索をやり直してください"
		case ELSE
			apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
	
	'HTML作成
%>
<%	if (agintError = SQL_DATA_NONE) and (agstrZKanriDate_F <= agstrTaisyobi) and (agstrTaisyobi <= agstrZKanriDate_T) then%>	
		<BODY onload="JavaScript:afSendData('0','0','','0','','0','','0','0');afCommandRedraw('<%=agstrProcID%>','1');">
<%	else%>
		<body onload="JavaScript:afNyuryokuRedraw();afCommandRedraw('<%=agstrProcID%>','0');">
<%	end if%>	
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red"><strong><% = apstrMsg%><strong></font>
	</td></tr>
	</table>
	</center>

	<!--入力部用フォーム-->
<%	if (agintError = SQL_DATA_NONE) and (agstrZKanriDate_F <= agstrTaisyobi) and (agstrTaisyobi <= agstrZKanriDate_T) then%>	
	<FORM action="update.asp" method="post" name="frmSendData" target="fraUpdate">
		<INPUT type="hidden" name="hidPhase">
		<INPUT type="hidden" name="hidTaisyobi" value="<% = agstrTaisyobi %>">
		<INPUT type="hidden" name="hidTaisyoYM" value="<% = agstrTaisyoYM %>">
		<INPUT type="hidden" name="hidTenpoCd" value="<% = aglngTenpoCd %>">
		<INPUT type="hidden" name="hidBumonCd" value="<% = aglngBumonCd %>">
		<INPUT type="hidden" name="hidRiyuCd">
		<INPUT type="hidden" name="hidRiyuNm">
		<INPUT type="hidden" name="hidSyokuzaiCd">
		<INPUT type="hidden" name="hidSyokuzaiNm">
		<INPUT type="hidden" name="hidSuryo">
		<INPUT type="hidden" name="hidTaniNm">
		<INPUT type="hidden" name="hidTanka">
		<INPUT type="hidden" name="hidKingaku">
		<INPUT type="hidden" name="hidYM_Shime_Last" value="<% = agstrShimeYM_Last %>">
		<input type="hidden" name="hidZKanriDate_F" value="<%= agstrZKanriDate_F%>">
		<input type="hidden" name="hidZKanriDate_T" value="<%= agstrZKanriDate_T%>">
		<INPUT type="hidden" name="hidKessanD" value="<% = agstrKessanD %>">
		<INPUT type="hidden" name="hidKessanM" value="<% = agstrKessanM %>">
		<INPUT type="hidden" name="hidNendoFlg" value="<% = agintNendoFlg %>">
		<INPUT type="hidden" name="hidGetudoFlg" value="<% = agintGetudoFlg %>">
		<INPUT type="hidden" name="hidTankaKbn" value="<% = agintTankaKbn %>">
		<input type="hidden" name="hidExeFlg" value="99">							    <!--実行フラグ(99：未実行)-->
		<input type="hidden" name="hidProcID" value="<% = agstrProcID %>">
	</FORM>
<%	end if%>
	</body>
	</html>
	
<%
end sub
%>
