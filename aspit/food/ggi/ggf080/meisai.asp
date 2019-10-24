<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/02/14 Ver 001 版数を001とする  by 中本
'*                : Rev 12.9.9  新ﾚｼﾋﾟに対応 by 酒匂
'* 　　　　     　: Rev 13.7.9 レシピ展開方法変更(アイビー) by 福岡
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

	Dim agstrShimeYM_Last			'締年月	
	Dim agstrZKanriDate_F			'在庫ファイル更新可能期間From
	Dim	agstrZKanriDate_T			'在庫ファイル更新可能期間To
	Dim agstrKessanD				'決算日
    Dim agstrKessanM				'決算月
    Dim agintNendoFlg				'年度ﾌﾗｸﾞ
    Dim agintGetudoFlg				'月度ﾌﾗｸﾞ
	Dim agstrTankaNm					
	Dim agstrProcID					'処理ID
	
	'取得データ列インデックス
	Const COL_RIYUCD = 0			'理由CD
	Const COL_RIYUNM = 1			'理由名
	Const COL_MENUKBN = 2			'ﾒﾆｭｰ区分
	Const COL_MENUCD = 3			'ﾒﾆｭｰCD
	Const COL_MENUNM = 4			'ﾒﾆｭｰ名
	Const COL_SURYO = 5				'廃棄数量
	Const COL_BAIKA = 6				'売価
	Const COL_GENKA = 7				'原価
	Const COL_SYINKYUKBN = 8	    '新旧区分
	Const COL_GYOTENKBN = 9		    '業店区分
' Add -S- Rev 13.7.9
	Const COL_TANNINM = 12		    '単位名称
' Add -E- Rev 13.7.9

%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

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
function afSendData(agintPhase,aglngRiyuCd,agstrRiyuNm,aglngMenuKbn,aglngMenuCd,agstrMenuNm
// Upd -S- Rev 13.7.9
//				   , aglngSuryo, agBaika, aglngGenka, apstrShinKyuKbn, apstrGyoTenKbn)
// Upd -E- Rev 13.7.9
				   , aglngSuryo, agBaika, aglngGenka, apstrShinKyuKbn, apstrGyoTenKbn, apstrTanniNm)
{

	document.frmSendData.hidPhase.value = agintPhase;	        //処理ﾌｪｰｽﾞ
	document.frmSendData.hidRiyuCd.value = aglngRiyuCd;		    //廃棄理由ｺｰﾄﾞ
	document.frmSendData.hidRiyuNm.value = agstrRiyuNm;	        //廃棄理由名称
	document.frmSendData.hidMenuKbn.value = aglngMenuKbn;	    //ﾒﾆｭｰ区分
	document.frmSendData.hidMenuCd.value = aglngMenuCd;			//ﾒﾆｭｰｺｰﾄﾞ
	document.frmSendData.hidMenuNm.value = agstrMenuNm;         //ﾒﾆｭｰ名
	document.frmSendData.hidSuryo.value = aglngSuryo;			//数量
	document.frmSendData.hidBaika.value = agBaika;				//売価
	document.frmSendData.hidGenka.value = aglngGenka;			//原価
	document.frmSendData.hidShinKyuKbn.value = apstrShinKyuKbn;     //新旧区分
	document.frmSendData.hidGyoTenKbn.value = apstrGyoTenKbn;       //業店区分
// Add -S- Rev 13.7.9
	document.frmSendData.hidTanniNm.value = apstrTanniNm;        //単位名称
// Add -E- Rev 13.7.9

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
	parent.fraUpdate.location.href="error.asp?errorCd=9";
}

//前ページまたは次ページ押下時、入力部編集中か？
function afEditChk()
{

	//在庫管理可能期間内か？
	if((document.frmBeforedata.hidZKanriDate_F.value<=document.frmBeforedata.hidTaisyobi.value) &&
	  (document.frmBeforedata.hidTaisyobi.value<=document.frmBeforedata.hidZKanriDate_T)){
		//食材CDが指定されてたら編集中と判断
		if (parent.fraUpdate.document.frmNyuryoku.hidMenuCd.value!=0){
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
'*  更新履歴　: 2002/02/14 Ver 001 版数を001とする  by 中本
'************************************************************************
	
	'企業コード
	aglngKigyoCd = Session("wk_ComCD")

	'表示件数
	agintHyojiKensu = 10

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
'*  更新履歴　: 2002/02/14 Ver 001 版数を001とする  by 中本
'* 　　 　　  : Rev 13.7.9 レシピ展開方法変更(アイビー) by 福岡
'************************************************************************
	Dim apstrSql 
	
	'対象年月取得
	call csGetGetudo(agstrTaisyobi,agstrKessanD,agintGetudoFlg,agstrTaisyoYM)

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
		call csOutputLogTxt(err.number, "asMeisaiHTML(meisai.asp):" & err.Description & "【SQL】" & apstrSql, "Error","ggf080")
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
'*  更新履歴　: 2002/02/14 Ver 001 版数を001とする  by 中本
'* 　　 　　  : Rev 13.7.9 レシピ展開方法変更(アイビー) by 福岡
'************************************************************************
	'HTML作成
%>
<%	if (agstrZKanriDate_F <= agstrTaisyobi) and (agstrTaisyobi <= agstrZKanriDate_T) then %>		
		<BODY onload="JavaScript:afSendData('0','0','','0','0','','0','0','0','0','0');afCommandRedraw('<%=agstrProcID%>','1');"> 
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
			<INPUT type="hidden" name="hidKensakuHoko" value="2">									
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
			<INPUT type="hidden" name="hidProcID" value="<% = agstrProcID %>">
		</FORM>
		
		<!--次ボタン用フォーム-->
		<FORM action="meisai.asp" method="post" name="frmNextdata" target="fraMeisai">
			<INPUT type="hidden" name="hidKensakuHoko" value="1">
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
			<INPUT type="hidden" name="hidProcID" value="<% = agstrProcID %>">
		</FORM>

<%	if (agstrZKanriDate_F <= agstrTaisyobi) and (agstrTaisyobi <= agstrZKanriDate_T) then %>		
		<!--入力部用フォーム-->
		<FORM action="update.asp" method="post" name="frmSendData" target="fraUpdate">
			<INPUT type="hidden" name="hidPhase">
			<INPUT type="hidden" name="hidTaisyobi" value="<% = agstrTaisyobi %>">
			<INPUT type="hidden" name="hidTaisyoYM" value="<% = agstrTaisyoYM %>">
			<INPUT type="hidden" name="hidTenpoCd" value="<% = aglngTenpoCd %>">
			<INPUT type="hidden" name="hidBumonCd" value="<% = aglngBumonCd %>">
			<INPUT type="hidden" name="hidRiyuCd">
			<INPUT type="hidden" name="hidRiyuNm">
			<INPUT type="hidden" name="hidMenuKbn">
			<INPUT type="hidden" name="hidMenuCd">
			<INPUT type="hidden" name="hidMenuNm">
			<INPUT type="hidden" name="hidSuryo">
			<INPUT type="hidden" name="hidBaika">
			<INPUT type="hidden" name="hidGenka">
			<INPUT type="hidden" name="hidShinKyuKbn">
			<INPUT type="hidden" name="hidGyoTenKbn">
<%' Add -S- Rev 13.7.9 %>
	    	<INPUT type="hidden" name="hidTanniNm">
<%' Add -E- Rev 13.7.9 %>
			<INPUT type="hidden" name="hidYM_Shime_Last" value="<% = agstrShimeYM_Last %>">
			<input type="hidden" name="hidZKanriDate_F" value="<%= agstrZKanriDate_F%>">
			<input type="hidden" name="hidZKanriDate_T" value="<%= agstrZKanriDate_T%>">
			<INPUT type="hidden" name="hidKessanD" value="<% = agstrKessanD %>">
			<INPUT type="hidden" name="hidKessanM" value="<% = agstrKessanM %>">
			<INPUT type="hidden" name="hidNendoFlg" value="<% = agintNendoFlg %>">
			<INPUT type="hidden" name="hidGetudoFlg" value="<% = agintGetudoFlg %>">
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
'*  更新履歴　: 2002/02/14 Ver 001 版数を001とする  by 中本
'* 　　　 　  : Rev 13.7.9 レシピ展開方法変更(アイビー) by 福岡
'************************************************************************
	Dim aplngIdx		'ループカウンタ
	Dim apstrLinkHtml	'在庫締処理前の場合は変更可能に
	%>
	<table WIDTH="750px" height="30px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" 
									bordercolor=<% = GG_TABLE_BORDERCOLOR %> 
									bordercolordark=<% = GG_TABLE_BORDERCOLORDARK %> 
									bordercolorlight=<% = GG_TABLE_BORDERCOLORLIGHT %>>
		<tr>
			<td noWrap width="70px" height="26px" bgcolor=<% = GG_TABLE_TITLE %> ALIGN="center"> 
											<font color="white">ﾒﾆｭｰ区分</font></td>
			<td noWrap width="140px" height="26px" bgcolor=<% = GG_TABLE_TITLE %> ALIGN="center"> 
											<font color="white">廃棄理由</font></td>
			<td noWrap width="180px" height="26px" bgcolor=<% = GG_TABLE_TITLE %> ALIGN="center"> 
											<font color="white">メニュー名</font></td>
			<td noWrap width="80px" height="26px" bgcolor=<% = GG_TABLE_TITLE %> ALIGN="center"> 
											<font color="white">廃棄数量</font></td>
<%' Add -S- Rev 13.7.9 %>
			<td noWrap width="80px" height="26px" bgcolor=<% = GG_TABLE_TITLE %> ALIGN="center"> 
											<font color="white">単位</font></td>
<%' Add -E- Rev 13.7.9 %>
			<td noWrap width="70px" height="26px" bgcolor=<% = GG_TABLE_TITLE %> ALIGN="center"> 
											<font color="white">売価</font></td>
			<td noWrap width="80px" height="26px" bgcolor=<% = GG_TABLE_TITLE %> ALIGN="center"> 
											<font color="white">売価金額</font></td>
			<td noWrap width="70px" height="26px" bgcolor=<% = GG_TABLE_TITLE %> ALIGN="center"> 
											<font color="white">原価</font></td>
			<td noWrap width="80px" height="26px" bgcolor=<% = GG_TABLE_TITLE %> ALIGN="center"> 
											<font color="white">原価金額</font></td>
		</tr>
		
<%		for aplngIdx = 0 to ubound(agstrTblData,2)%>
				<tr height="15px">
					<td noWrap bgcolor=<%= GG_TABLE_FIELD %> ALIGN="center">
<%					if agstrTblData(COL_MENUKBN,aplngIdx) = "0" then%>						  
							メニュー</td>
<%					else%>
							半製品</td>
<%					end if%>
					<td noWrap bgcolor=<% = GG_TABLE_FIELD %> ALIGN="left">
<%					if (agstrZKanriDate_F <= agstrTaisyobi) and (agstrTaisyobi <= agstrZKanriDate_T) then %>		
<%' Upd -S- Rev 13.7.9 %>
<!--
						<a href="JavaScript:afSendData('1','<%=agstrTblData(COL_RIYUCD,aplngIdx)%>'
													  ,'<%=agstrTblData(COL_RIYUNM,aplngIdx)%>'
													  ,'<%=agstrTblData(COL_MENUKBN,aplngIdx)%>'
													  ,'<%=agstrTblData(COL_MENUCD,aplngIdx)%>'
													  ,'<%=agstrTblData(COL_MENUNM,aplngIdx)%>'
													  ,'<%=agstrTblData(COL_SURYO,aplngIdx)%>'
													  ,'<%=agstrTblData(COL_BAIKA,aplngIdx)%>'
													  ,'<%=agstrTblData(COL_GENKA,aplngIdx)%>'
													  ,'<%=agstrTblData(COL_SYINKYUKBN,aplngIdx)%>'
													  ,'<%=agstrTblData(COL_GYOTENKBN,aplngIdx)%>')">
-->
						<a href="JavaScript:afSendData('1','<%=agstrTblData(COL_RIYUCD,aplngIdx)%>'
													  ,'<%=agstrTblData(COL_RIYUNM,aplngIdx)%>'
													  ,'<%=agstrTblData(COL_MENUKBN,aplngIdx)%>'
													  ,'<%=agstrTblData(COL_MENUCD,aplngIdx)%>'
													  ,'<%=agstrTblData(COL_MENUNM,aplngIdx)%>'
													  ,'<%=agstrTblData(COL_SURYO,aplngIdx)%>'
													  ,'<%=agstrTblData(COL_BAIKA,aplngIdx)%>'
													  ,'<%=agstrTblData(COL_GENKA,aplngIdx)%>'
													  ,'<%=agstrTblData(COL_SYINKYUKBN,aplngIdx)%>'
													  ,'<%=agstrTblData(COL_GYOTENKBN,aplngIdx)%>'
													  ,'<%=agstrTblData(COL_TANNINM,aplngIdx)%>')">
<%' Upd -E- Rev 13.7.9 %>
													  <%= cfSetSpace(agstrTblData(COL_RIYUNM,aplngIdx)) %></a></td>
<%					else%>
						<%= cfSetSpace(agstrTblData(COL_RIYUNM,aplngIdx)) %></td>													  
<%					end if%>
					<td noWrap bgcolor=<%= GG_TABLE_FIELD %> ALIGN="left">
											<%= left(cfSetSpace(agstrTblData(COL_MENUNM,aplngIdx)),24) %></td>
					<td noWrap bgcolor=<%= GG_TABLE_FIELD %> ALIGN="right">
											<%= FormatNumber(cfSetZero(agstrTblData(COL_SURYO,aplngIdx)),3,,,-1) %></td>
<%' Add -S- Rev 13.7.9 %>
					<td noWrap bgcolor=<%= GG_TABLE_FIELD %> ALIGN="center">
											<%= cfSetSpace(agstrTblData(COL_TANNINM,aplngIdx)) %></td>
<%' Add -E- Rev 13.7.9 %>
					<td noWrap bgcolor=<%= GG_TABLE_FIELD %> ALIGN="right">
<% if agstrTblData(COL_MENUKBN,aplngIdx) = "0" then%>
						<%= FormatNumber(cfSetZero(agstrTblData(COL_BAIKA,aplngIdx)),0) %>
<% else%>
						&nbsp;
<% end if%>
					</td>
					<td noWrap bgcolor=<%= GG_TABLE_FIELD %> ALIGN="right">
<% if agstrTblData(COL_MENUKBN,aplngIdx) = "0" then%>
						<%= FormatNumber(CCur(cfSetZero(agstrTblData(COL_BAIKA,aplngIdx)))*CCur(cfSetZero(agstrTblData(COL_SURYO,aplngIdx))),0) %></td>
<% else%>
						&nbsp;
<% end if%>
					<td noWrap bgcolor=<%= GG_TABLE_FIELD %> ALIGN="right">
<% if agstrTblData(COL_MENUKBN,aplngIdx) = "0" then%>
						<%= FormatNumber(cfSetZero(agstrTblData(COL_GENKA,aplngIdx)),0) %></td>
<% else %>
						<%= FormatNumber(cfSetZero(agstrTblData(COL_GENKA,aplngIdx)),2) %></td>
<% end if %>
					<td noWrap bgcolor=<%= GG_TABLE_FIELD %> ALIGN="right">
						<%= FormatNumber(CCur(cfSetZero(agstrTblData(COL_GENKA,aplngIdx)))*CCur(cfSetZero(agstrTblData(COL_SURYO,aplngIdx))),0) %></td>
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
'*  更新履歴　: 2002/02/14 Ver 001 版数を001とする  by 中本
'*            : Rev 12.5.23 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'* 　　　　 　: Rev 13.7.9 レシピ展開方法変更(アイビー) by 福岡
'************************************************************************
	dim apstrWhere 'Where句

	'Where句------------------------------------------------------------------------------------------------------------------
	apstrWhere = "WHERE (G_ﾒﾆｭｰ廃棄F.企業CD=" & aglngKigyoCd & ") "  
	apstrWhere = apstrWhere & "AND (G_ﾒﾆｭｰ廃棄F.店舗CD=" & aglngTenpoCd & ") "
	apstrWhere = apstrWhere & "AND (G_ﾒﾆｭｰ廃棄F.部門CD=" & aglngBumonCd & ") " 
	apstrWhere = apstrWhere & "AND (G_ﾒﾆｭｰ廃棄F.廃棄日='" & agstrTaisyobi & "') " 

	'SQL------------------------------------------------------------------------------------------------------------------
	apstrSQL = "SELECT G_ﾒﾆｭｰ廃棄F.廃棄理由CD, M_廃棄理由.廃棄理由名称,G_ﾒﾆｭｰ廃棄F.ﾒﾆｭｰ区分"
	apstrSQL = apstrSQL & ",CONVERT(varchar,VM_店舗使用ﾒﾆｭｰ.ﾒﾆｭｰCD) as ﾒﾆｭｰCD"
	apstrSQL = apstrSQL & ",VM_店舗使用ﾒﾆｭｰ.ﾒﾆｭｰ名称,G_ﾒﾆｭｰ廃棄F.廃棄数量,VM_店舗使用ﾒﾆｭｰ.売価,VM_店舗使用ﾒﾆｭｰ.原価 " 
	apstrSQL = apstrSQL & ",VM_店舗使用ﾒﾆｭｰ.新旧区分"
	apstrSQL = apstrSQL & ",VM_店舗使用ﾒﾆｭｰ.業店区分"	
	apstrSQL = apstrSQL & ",VM_店舗使用ﾒﾆｭｰ.ﾒﾆｭｰCD as SORT1,'0' as SORT2 "
'Add -S- Rev 13.7.9
	apstrSQL = apstrSQL & ",'' AS 単位名称 "
'Add -E- Rev 13.7.9
	apstrSQL = apstrSQL & "FROM (((G_ﾒﾆｭｰ廃棄F INNER JOIN M_店舗 ON" 
	apstrSQL = apstrSQL & "(G_ﾒﾆｭｰ廃棄F.企業CD = M_店舗.企業CD) AND (G_ﾒﾆｭｰ廃棄F.店舗CD = M_店舗.店舗CD)) "
	apstrSQL = apstrSQL & "LEFT JOIN M_廃棄理由 ON " 
	apstrSQL = apstrSQL & "(G_ﾒﾆｭｰ廃棄F.廃棄理由CD=M_廃棄理由.廃棄理由CD) AND (G_ﾒﾆｭｰ廃棄F.ﾒﾆｭｰ区分=M_廃棄理由.廃棄区分)" 
	apstrSQL = apstrSQL & "AND (G_ﾒﾆｭｰ廃棄F.企業CD=M_廃棄理由.企業CD)) "
	apstrSQL = apstrSQL & "INNER JOIN VM_店舗使用ﾒﾆｭｰ ON "
	apstrSQL = apstrSQL & "(G_ﾒﾆｭｰ廃棄F.ﾒﾆｭｰCD=CONVERT(varchar,VM_店舗使用ﾒﾆｭｰ.ﾒﾆｭｰCD)) " 
	apstrSQL = apstrSQL & "AND (M_店舗.業態CD=VM_店舗使用ﾒﾆｭｰ.業態CD) AND (G_ﾒﾆｭｰ廃棄F.店舗CD=VM_店舗使用ﾒﾆｭｰ.店舗CD) "
	apstrSQL = apstrSQL & "AND (G_ﾒﾆｭｰ廃棄F.企業CD=VM_店舗使用ﾒﾆｭｰ.企業CD)) " 
	apstrSQL = apstrSQL & apstrWhere
	apstrSQL = apstrSQL & "AND G_ﾒﾆｭｰ廃棄F.ﾒﾆｭｰ区分 = 0 "
	apstrSQL = apstrSQL & "AND VM_店舗使用ﾒﾆｭｰ.ﾒﾆｭｰ開始日 <= '" & agstrTaisyobi & "' "
	apstrSQL = apstrSQL & "AND VM_店舗使用ﾒﾆｭｰ.ﾒﾆｭｰ終了日 >= '" & agstrTaisyobi & "' "
	apstrSQL = apstrSQL & "UNION "
	apstrSQL = apstrSQL & "SELECT G_ﾒﾆｭｰ廃棄F.廃棄理由CD, M_廃棄理由.廃棄理由名称,G_ﾒﾆｭｰ廃棄F.ﾒﾆｭｰ区分"
	apstrSQL = apstrSQL & ",CONVERT(varchar,M_企業食材.企業食材CD) as ﾒﾆｭｰCD"
'Upd -S- Rev 13.7.9
'	apstrSQL = apstrSQL & ",M_企業食材.企業食材名称,G_ﾒﾆｭｰ廃棄F.廃棄数量,0,M_企業食材.半製品原価 " 
	apstrSQL = apstrSQL & ",M_企業食材.企業食材名称,ISNULL(MAX(G_ﾒﾆｭｰ廃棄F.廃棄数量), 0),0 " 
	apstrSQL = apstrSQL & ",CASE WHEN ISNULL(MAX(G_ﾒﾆｭｰ廃棄F.廃棄数量),0) <> 0 THEN ROUND(SUM(G_食材廃棄F.廃棄数量*G_食材廃棄F.廃棄単価)/MAX(G_ﾒﾆｭｰ廃棄F.廃棄数量), 2)  ELSE 0 END " 
'Upd -E- Rev 13.7.9
	apstrSQL = apstrSQL & ",0 as 新旧区分,1 as 業店区分"
	apstrSQL = apstrSQL & ",'0' as SORT1,M_企業食材.企業食材CD as SORT2 "
'Add -S- Rev 13.7.9
	apstrSQL = apstrSQL & ",M_単位.単位名称 AS 単位名称 "
'Add -E- Rev 13.7.9
	apstrSQL = apstrSQL & "FROM ((G_ﾒﾆｭｰ廃棄F INNER JOIN M_店舗 ON " 
	apstrSQL = apstrSQL & "(G_ﾒﾆｭｰ廃棄F.企業CD = M_店舗.企業CD) AND (G_ﾒﾆｭｰ廃棄F.店舗CD = M_店舗.店舗CD)) "
	apstrSQL = apstrSQL & "LEFT JOIN M_廃棄理由 ON (G_ﾒﾆｭｰ廃棄F.廃棄理由CD=M_廃棄理由.廃棄理由CD) "
	apstrSQL = apstrSQL & "AND (G_ﾒﾆｭｰ廃棄F.ﾒﾆｭｰ区分=M_廃棄理由.廃棄区分) AND (G_ﾒﾆｭｰ廃棄F.企業CD=M_廃棄理由.企業CD)) "
	apstrSQL = apstrSQL & "INNER JOIN M_企業食材 ON (G_ﾒﾆｭｰ廃棄F.ﾒﾆｭｰCD=M_企業食材.企業食材CD) "
	apstrSQL = apstrSQL & "AND (G_ﾒﾆｭｰ廃棄F.企業CD=M_企業食材.企業CD) AND M_企業食材.半製品区分=1 " 
'Add -S- Rev 13.7.9
	apstrSQL = apstrSQL & "LEFT JOIN G_食材廃棄F ON (G_ﾒﾆｭｰ廃棄F.企業CD=G_食材廃棄F.企業CD) "
	apstrSQL = apstrSQL & "AND (G_ﾒﾆｭｰ廃棄F.店舗CD=G_食材廃棄F.店舗CD) "
	apstrSQL = apstrSQL & "AND (G_ﾒﾆｭｰ廃棄F.部門CD=G_食材廃棄F.部門CD) "
	apstrSQL = apstrSQL & "AND (G_ﾒﾆｭｰ廃棄F.廃棄日=G_食材廃棄F.廃棄日) "
	apstrSQL = apstrSQL & "AND (G_ﾒﾆｭｰ廃棄F.ﾒﾆｭｰ区分=G_食材廃棄F.ﾒﾆｭｰ区分) "
	apstrSQL = apstrSQL & "AND (G_ﾒﾆｭｰ廃棄F.ﾒﾆｭｰCD=G_食材廃棄F.ﾒﾆｭｰCD) "
	apstrSQL = apstrSQL & "INNER JOIN VM_企業店舗食材 "
	apstrSQL = apstrSQL & "   ON (G_ﾒﾆｭｰ廃棄F.企業CD = VM_企業店舗食材.企業CD "
	apstrSQL = apstrSQL & "   AND G_ﾒﾆｭｰ廃棄F.店舗CD = VM_企業店舗食材.店舗CD "
	apstrSQL = apstrSQL & "   AND G_ﾒﾆｭｰ廃棄F.ﾒﾆｭｰCD = VM_企業店舗食材.企業食材CD) "
	apstrSQL = apstrSQL & "LEFT JOIN M_単位 "
	apstrSQL = apstrSQL & "  ON VM_企業店舗食材.本部在庫単位 = M_単位.単位CD "
'Add -E- Rev 13.7.9
	apstrSQL = apstrSQL & apstrWhere
	apstrSQL = apstrSQL & "AND G_ﾒﾆｭｰ廃棄F.ﾒﾆｭｰ区分 = 1 "
'Add -S- Rev 13.7.9
	apstrSQL = apstrSQL & "GROUP BY "
	apstrSQL = apstrSQL & "    G_ﾒﾆｭｰ廃棄F.廃棄理由CD "
	apstrSQL = apstrSQL & "  , M_廃棄理由.廃棄理由名称 "
	apstrSQL = apstrSQL & "  , G_ﾒﾆｭｰ廃棄F.ﾒﾆｭｰ区分 "
	apstrSQL = apstrSQL & "  , CONVERT(varchar,M_企業食材.企業食材CD) "
	apstrSQL = apstrSQL & "  , M_企業食材.企業食材名称 "
	apstrSQL = apstrSQL & "  , M_企業食材.企業食材CD "
	apstrSQL = apstrSQL & "  , M_単位.単位名称 "
'Add -E- Rev 13.7.9
	apstrSQL = apstrSQL & "ORDER BY G_ﾒﾆｭｰ廃棄F.ﾒﾆｭｰ区分,G_ﾒﾆｭｰ廃棄F.廃棄理由CD,SORT1,SORT2"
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
'*  更新履歴　: 2002/02/14 Ver 001 版数を001とする  by 中本
'* 　　　　 　: Rev 13.7.9 レシピ展開方法変更(アイビー) by 福岡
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
<% ' Upd -S- Rev 13.7.9 %>	
<!--
		<BODY onload="JavaScript:afSendData('0','0','','0','0','','0','0','0','0','0');afCommandRedraw('<%=agstrProcID%>','1');">
-->
		<BODY onload="JavaScript:afSendData('0','0','','0','0','','0','0','0','0','0');afCommandRedraw('<%=agstrProcID%>','1', '');">
<% ' Upd -E- Rev 13.7.9 %>	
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

<%	if (agintError = SQL_DATA_NONE) and (agstrZKanriDate_F <= agstrTaisyobi) and (agstrTaisyobi <= agstrZKanriDate_T) then%>	
	<!--入力部用フォーム-->
	<FORM action="update.asp" method="post" name="frmSendData" target="fraUpdate">
		<INPUT type="hidden" name="hidPhase">
		<INPUT type="hidden" name="hidTaisyobi" value="<% = agstrTaisyobi %>">
		<INPUT type="hidden" name="hidTaisyoYM" value="<% = agstrTaisyoYM %>">
		<INPUT type="hidden" name="hidTenpoCd" value="<% = aglngTenpoCd %>">
		<INPUT type="hidden" name="hidBumonCd" value="<% = aglngBumonCd %>">
		<INPUT type="hidden" name="hidRiyuCd">
		<INPUT type="hidden" name="hidRiyuNm">
		<INPUT type="hidden" name="hidMenuKbn">
		<INPUT type="hidden" name="hidMenuCd">
		<INPUT type="hidden" name="hidMenuNm">
		<INPUT type="hidden" name="hidSuryo">
		<INPUT type="hidden" name="hidBaika">
		<INPUT type="hidden" name="hidGenka">
		<INPUT type="hidden" name="hidShinKyuKbn">
		<INPUT type="hidden" name="hidGyoTenKbn">
<%' Add -S- Rev 13.7.9 %>
		<INPUT type="hidden" name="hidTanniNm">
<%' Add -E- Rev 13.7.9 %>
		<INPUT type="hidden" name="hidYM_Shime_Last" value="<% = agstrShimeYM_Last %>">
		<input type="hidden" name="hidZKanriDate_F" value="<%= agstrZKanriDate_F%>">
		<input type="hidden" name="hidZKanriDate_T" value="<%= agstrZKanriDate_T%>">
		<INPUT type="hidden" name="hidKessanD" value="<% = agstrKessanD %>">
		<INPUT type="hidden" name="hidKessanM" value="<% = agstrKessanM %>">
		<INPUT type="hidden" name="hidNendoFlg" value="<% = agintNendoFlg %>">
		<INPUT type="hidden" name="hidGetudoFlg" value="<% = agintGetudoFlg %>">
		<input type="hidden" name="hidExeFlg" value="99">							    <!--実行フラグ(99：未実行)-->
		<input type="hidden" name="hidProcID" value="<% = agstrProcID %>">
	</FORM>
<%	end if%>
	</body>
	</html>
	
<%
end sub
%>
