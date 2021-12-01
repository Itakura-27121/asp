<%@ Language=VBScript %><% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai.asp
'*  機能概要    : 検索条件を表示
'*  備考        :
'*  更新履歴    : 2005/10/24 Rev 5.10.27 by 安倍 新規作成
'*              : Rev 13.11.08 検索部に配送ﾊﾟﾀｰﾝ追加 by minenaga
'*              : Rev 14.02.21 新受発注移行判定追加 by Uchida
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();

// ダウンロードボタン押下時ハンドラ
function ajSubmit()
{
	var jIdx;
	var jIdx2;
	var jValue;

	// ダウンロードする項目がチェックされているか調べる
	for (jIdx=0;jIdx<frmDL.chkKoumoku.length;jIdx++){
		if (frmDL.chkKoumoku[jIdx].checked==true){
			// ダウンロードボタンを無効状態に設定
			frmDL.btnDL[0].disabled=true;
			frmDL.btnDL[1].disabled=true;

			// 振替日を取得
			frmDL.hidFromDate.value=parent.fraKensaku.frmKensaku.hidFromDate.value;
			frmDL.hidToDate.value=parent.fraKensaku.frmKensaku.hidToDate.value;

			// 対象区分を取得
			frmDL.hidTaisyoKbn.value=parent.fraKensaku.frmKensaku.hidTaisyoKbn.value;

			jValue="";
			// 振替元地区を取得
			for (jIdx2=0;jIdx2<parent.fraKensaku.frmKensaku.selChikuMoto.length;jIdx2++){
				if (parent.fraKensaku.frmKensaku.selChikuMoto[jIdx2].selected==true){
					if (jValue != ""){jValue=jValue+","}
					jValue=jValue+parent.fraKensaku.frmKensaku.selChikuMoto[jIdx2].value;
				}
			}
			frmDL.selChikuMoto.value=jValue;

			jValue="";
			// 振替先地区を取得
			for (jIdx2=0;jIdx2<parent.fraKensaku.frmKensaku.selChikuSaki.length;jIdx2++){
				if (parent.fraKensaku.frmKensaku.selChikuSaki[jIdx2].selected==true){
					if (jValue != ""){jValue=jValue+","}
					jValue=jValue+parent.fraKensaku.frmKensaku.selChikuSaki[jIdx2].value;
				}
			}
			frmDL.selChikuSaki.value=jValue;

			// 振替元業態を取得1
			jValue="";
			for (jIdx2=0;jIdx2<parent.fraKensaku.frmKensaku.selGyotaiMoto.length;jIdx2++){
				if (parent.fraKensaku.frmKensaku.selGyotaiMoto[jIdx2].selected==true){
					if (jValue!=""){jValue=jValue+","}
					jValue=jValue+parent.fraKensaku.frmKensaku.selGyotaiMoto[jIdx2].value;
				}
			}
			frmDL.selGyotaiMoto.value=jValue;

			// 振替先業態を取得
			jValue="";
			for (jIdx2=0;jIdx2<parent.fraKensaku.frmKensaku.selGyotaiSaki.length;jIdx2++){
				if (parent.fraKensaku.frmKensaku.selGyotaiSaki[jIdx2].selected==true){
					if (jValue!=""){jValue=jValue+","}
					jValue=jValue+parent.fraKensaku.frmKensaku.selGyotaiSaki[jIdx2].value;
				}
			}
			frmDL.selGyotaiSaki.value=jValue;

			// 振替元店舗を取得
			jValue="";
			for (jIdx2=0;jIdx2<parent.fraKensaku.frmKensaku.selTenpoMoto.length;jIdx2++){
				if (parent.fraKensaku.frmKensaku.selTenpoMoto[jIdx2].selected==true){
					if (jValue!=""){jValue=jValue+","}
					jValue=jValue+parent.fraKensaku.frmKensaku.selTenpoMoto[jIdx2].value;
				}
			}
			frmDL.selTenpoMoto.value=jValue;

			// 振替先店舗を取得
			jValue="";
			for (jIdx2=0;jIdx2<parent.fraKensaku.frmKensaku.selTenpoSaki.length;jIdx2++){
				if (parent.fraKensaku.frmKensaku.selTenpoSaki[jIdx2].selected==true){
					if (jValue!=""){jValue=jValue+","}
					jValue=jValue+parent.fraKensaku.frmKensaku.selTenpoSaki[jIdx2].value;
				}
			}
			frmDL.selTenpoSaki.value = jValue;

// add-sta 2014/02/21 新受発注移行判定追加 by Uchida
            //新受発注に移行している企業のみ
	        if(frmDL.hidIkoCompFlg.value == "1"){
			    <%'Rev 13.11.08 配送ﾊﾟﾀｰﾝCD追加 by minenaga %>
			    // 配送ﾊﾟﾀｰﾝCDを取得
			    jValue = "";
			    for (jIdx2 = 0; jIdx2 < parent.fraKensaku.frmKensaku.selHaisoPattern.length; jIdx2++) {
			        if (parent.fraKensaku.frmKensaku.selHaisoPattern[jIdx2].selected == true) {
			            if (jValue != "") { jValue = jValue + "," }
			            jValue = jValue + parent.fraKensaku.frmKensaku.selHaisoPattern[jIdx2].value;
			        }
			    }
			    frmDL.selHaisoPattern.value = jValue;
            }			
// add-end 2014/02/21 新受発注移行判定追加 by Uchida

			// 振替元部門を取得
			jValue="";
			for (jIdx2=0;jIdx2<parent.fraKensaku.frmKensaku.selBumonMoto.length;jIdx2++){
				if (parent.fraKensaku.frmKensaku.selBumonMoto[jIdx2].selected==true){
					if (jValue!=""){jValue=jValue+","}
					jValue=jValue+parent.fraKensaku.frmKensaku.selBumonMoto[jIdx2].value;
				}
			}
			frmDL.selBumonMoto.value=jValue;

			// 振替先部門を取得
			jValue="";
			for (jIdx2=0;jIdx2<parent.fraKensaku.frmKensaku.selBumonSaki.length;jIdx2++){
				if (parent.fraKensaku.frmKensaku.selBumonSaki[jIdx2].selected==true){
					if (jValue!=""){jValue=jValue+","}
					jValue=jValue+parent.fraKensaku.frmKensaku.selBumonSaki[jIdx2].value;
				}
			}
			frmDL.selBumonSaki.value=jValue;

			// 科目を取得
			jValue="";
			for (jIdx2=0;jIdx2<parent.fraKensaku.frmKensaku.selKamoku.length;jIdx2++){
				if (parent.fraKensaku.frmKensaku.selKamoku[jIdx2].selected==true){
					if (jValue!=""){jValue=jValue+","}
					jValue=jValue+parent.fraKensaku.frmKensaku.selKamoku[jIdx2].value;
				}
			}
			frmDL.selKamoku.value=jValue;

			// 大分類を取得
			jValue="";
			for (jIdx2=0;jIdx2<parent.fraKensaku.frmKensaku.selDBunrui.length;jIdx2++){
				if (parent.fraKensaku.frmKensaku.selDBunrui[jIdx2].selected==true){
					if (jValue!=""){jValue=jValue+","}
					jValue=jValue+parent.fraKensaku.frmKensaku.selDBunrui[jIdx2].value;
				}
			}
			frmDL.selDBunrui.value=jValue;

			// 範囲チェック
			if(afCheckInputValue() == false) {
				// ダウンロードボタンを有効状態に設定
				frmDL.btnDL[0].disabled=false;
				frmDL.btnDL[1].disabled=false;
				return ;
			}

			// 企業食材開始値を取得
			frmDL.txtSyokuFrom.value=parent.fraKensaku.frmKensaku.txtSyokuFrom.value;
			// 企業食材終了値を取得
			frmDL.txtSyokuTo.value=parent.fraKensaku.frmKensaku.txtSyokuTo.value;
			// 企業食材名称を取得
			frmDL.txtSyokuNm.value=parent.fraKensaku.frmKensaku.txtSyokuNm.value;
			// 管理番号開始値を取得
			frmDL.txtKanriNumberFrom.value = parent.fraKensaku.frmKensaku.txtKanriNumberFrom.value;
			// 管理番号終了値を取得
			frmDL.txtKanriNumberTo.value = parent.fraKensaku.frmKensaku.txtKanriNumberTo.value;
			ajOpenWin();
			frmDL.submit();
			return;
		}
	}
	alert("ダウンロードする項目を選択してください");
}
function ajAllChk(pFlg)
{
	var jIdx;
	for (jIdx=0;jIdx<frmDL.chkKoumoku.length;jIdx++){
		frmDL.chkKoumoku[jIdx].checked=pFlg;
	}
}

// 入力項目のチェック
function afCheckInputValue()
{
	if(parent.fraKensaku.frmKensaku.txtSyokuFrom.value != ""
	&& parent.fraKensaku.frmKensaku.txtSyokuTo.value != "") {
		// 食材CDの大小チェック
		if(parent.fraKensaku.frmKensaku.txtSyokuFrom.value > parent.fraKensaku.frmKensaku.txtSyokuTo.value) {
			alert("食材コードの範囲が不正です");
			parent.fraKensaku.frmKensaku.txtSyokuFrom.focus();
			return false;
		}
	}

	if(parent.fraKensaku.frmKensaku.txtKanriNumberFrom.value != ""
	&& parent.fraKensaku.frmKensaku.txtKanriNumberTo.value != "") {
		// 管理番号の大小チェック
		if(parent.fraKensaku.frmKensaku.txtKanriNumberFrom.value > parent.fraKensaku.frmKensaku.txtKanriNumberTo.value) {
			alert("管理番号の範囲が不正です");
			parent.fraKensaku.frmKensaku.txtKanriNumberFrom.focus();
			return false;
		}
	}
	return true;
}

var subWin;
//出力用aspをオープンする
function ajOpenWin(){
	ajWindowClose();
	var screenh=(parent.window.screen.height-140)/2;
	var screenw=(parent.window.screen.width-400)/2;
	
	subWin = window.open('','StatusWin','Width=400,Height=140,left=' + screenw + ',top=' + screenh + ',toolbar=no,menubar=no,scrollbar=no,status=no,location=no,resizable=no');
}

//ｻﾌﾞｳｨﾝﾄﾞｳのｸﾛｰｽﾞ
function ajWindowClose()
{
	if (subWin!=null){
		subWin.close();
	}
}

//-->
</script>
</head>

<%
'変数宣言
Dim aplngKigyoCd				'所属企業コード
Dim aplngTenpoCd				'所属店舗コード
Dim apintComType				'ComType(ログイン情報 3:本部,4:店舗)
Dim apintPhase					'ﾌｪｰｽﾞ
Dim apstrKoumoku()				'DL項目
Dim apstrSession				'SESSIONID
Dim apstrWkTime					'作成日時


' add-sta 2014/02/21 新受発注移行判定追加 by Uchida
Dim apintIkoCompFlg			    '新受発注移行完了フラグ(0:未移行 1:移行済)

'配送パターンの項目列番
Const P_CON_COL_HAISO_PATTERN_CD    = 35    '配送ﾊﾟﾀｰﾝCD
Const P_CON_COL_HAISO_PATTERN_NAME  = 36    '配送ﾊﾟﾀｰﾝ名称
' add-end 2014/02/21 新受発注移行判定追加 by Uchida

	if cfSessionChk then 
		'データベース接続
		if cfConnectDatabase then
			call asMain()
			call cfCloseDatabase
		else
			call asErrorHTML(99)
		end if
	end if
	

Sub asMain()

	aplngKigyoCd=Session("WK_ComCD")
	apstrSession=Session.SessionID
	apintComType=Session("Wk_ComType")
	apintPhase=Request("hidPhase")
' add-sta 2014/02/21 新受発注移行判定追加 by Uchida
	apintIkoCompFlg = CInt(Request("hidIkoCompFlg"))
' add-end 2014/02/21 新受発注移行判定追加 by Uchida
	'項目表示
	if Not(afGetData()) then
		exit sub
	end if
	call asMakeHTML
	
end sub

function afGetData()
'************************************************************************
'*  関数名　　: afGetData
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2005/10/24 Rev 5.10.27 by 安倍 新規作成
'*            : Rev 14.02.21 新受発注移行判定追加 by Uchida
'************************************************************************
Dim xSql
Dim xWhere
Dim xTemp

	afGetData=false
	
	xSql = "SELECT DL項目名,項目列番,集計区分"
	xSql = xSql & " FROM (SELECT * FROM M_振替実績DL管理 WHERE 利用区分=0 AND 企業CD=0"
	xSql = xSql & " UNION SELECT * FROM M_振替実績DL管理 WHERE 利用区分=" & apintComType 
	xSql = xSql & " UNION SELECT * FROM M_振替実績DL管理 WHERE 利用区分=0 AND 企業CD=" & aplngKigyoCd 
	xSql = xSql & " UNION SELECT * FROM M_振替実績DL管理 WHERE 利用区分=" & apintComType & " AND 企業CD=" & aplngKigyoCd & ") TBL_DL"

	' 集計単位のチェックボックスにチェックが入っているものを出力対象とする
	' 企業
	if Request("chkSoshikiK")<>"" then
		xWhere = xWhere & " OR SUM(条件_企業)>=1"
	end if	
	' 地区
	if Request("chkSoshikiC")<>"" then
		xWhere = xWhere & " OR SUM(条件_地区)>=1"
	end if	
	' 業態
	if Request("chkSoshikiG")<>"" then
		xWhere = xWhere & " OR SUM(条件_業態)>=1"
	end if	
	' 店舗
	if Request("chkSoshikiT")<>"" then
		xWhere = xWhere & " OR SUM(条件_店舗)>=1"
	end if	
	' 部門
	if Request("chkSoshikiB")<>"" then
		xWhere = xWhere & " OR SUM(条件_部門)>=1"
	end if	
	' 日付
	if Request("chkDenpyoH")<>"" then
		xWhere = xWhere & " OR SUM(条件_日付)>=1"
	end if	
	' 科目
	if Request("chkDenpyoK")<>"" then
		xWhere = xWhere & " OR SUM(条件_科目)>=1"
	end if	
	' 管理番号
	if Request("chkDenpyoKN")<>"" then
		xWhere = xWhere & " OR SUM(条件_管理番号)>=1"
	end if	
	' 大分類
	if Request("chkSyokuzaiD")<>"" then
		xWhere = xWhere & " OR SUM(条件_大分類)>=1"
	end if	
	' 中分類
	if Request("chkSyokuzaiC")<>"" then
		xWhere = xWhere & " OR SUM(条件_中分類)>=1"
	end if	
	' 食材
	if Request("chkSyokuzaiS")<>"" then
		xWhere = xWhere & " OR SUM(条件_食材)>=1"
	end if
	
	' チェックがひとつも設定されていない場合は全項目を出力対象とする
	if xWhere="" then
		xWhere = " OR SUM(条件基本)>=1"
	end if			
	
' add-sta 2014/02/21 新受発注移行判定追加 by Uchida
	'新受発注に移行していない企業は配送ﾊﾟﾀｰﾝの項目を表示しない
	If apintIkoCompFlg = 0 Then
		xSql = xSql & " WHERE 項目列番 <> " & P_CON_COL_HAISO_PATTERN_CD
		xSql = xSql & "   AND 項目列番 <> " & P_CON_COL_HAISO_PATTERN_NAME
    End If
' add-end 2014/02/21 新受発注移行判定追加 by Uchida
    
	xSql = xSql & " GROUP BY DL項目名,項目列番,集計区分,表示順位 HAVING " & MID(xWhere,5) & " ORDER BY 表示順位"

	select case cfMkArraySearchData(xSql,xTemp,apstrKoumoku,false)
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(1)
		exit function
	end select

	afGetData=true

end function

sub asMakeHTML
'************************************************************************
'*  関数名　　: asMakeHTML
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2005/10/24 Rev 5.10.27 by 安倍 新規作成
'*            : Rev 14.02.21 新受発注移行判定追加 by Uchida
'************************************************************************
Dim xIdx
Dim xBgColor
Dim xCtlNm
Dim xFlg

	xFlg=false
%>
<body onunload="ajWindowClose();">
	<center>
	<form action="download.asp" method="POST" name="frmDL" onsubmit="return false" target="StatusWin">
	<input type="button" value="全選択" name="btnChecked_All" style="WIDTH: 75px" onclick="ajAllChk(true);">&nbsp;
	<input type="button" value="選択解除" name="btnChecked_None" style="WIDTH: 75px" onclick="ajAllChk(false);">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
	<input type="button" name="btnDL" value="ダウンロード" style="width:100px" onclick="ajSubmit();">
	<br>
	<br>
	<!--検索条件-->
	<table ALIGN="center" WIDTH="350px" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = GG_TABLE_BORDERCOLOR %>" bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
	<tr height="22px">
		<td align="center" WIDTH="33%" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
			<font color="white">ダウンロード項目</font></td>
		<td align="center" width="17%" bgcolor="<% = GG_TABLE_FIELD %>" nowrap>要/不要</td>
		<td align="center" WIDTH="33%" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
			<font color="white">ダウンロード項目</font></td>
		<td align="center" width="17%" bgcolor="<% = GG_TABLE_FIELD %>" nowrap>要/不要</td></tr>
<%	for xIdx=0 to ubound(apstrKoumoku,2) step 2	%>
	<tr height="22px">
<%		select case cint(apstrKoumoku(2,xIdx))
		case 1	
			xBgColor="MediumBlue"
			xCtlNm="hidSum"
		case 2
			xBgColor="MidnightBlue"
			xCtlNm="hidAvg"
			xFlg=true
		case else
			xBgColor=GG_TABLE_TITLE
			xCtlNm="hidNormal"
		end select
%>
		<td align="left" bgcolor="<% = xBgColor %>" nowrap>
			<font color="white"><%=apstrKoumoku(0,xIdx)%></font></td>
		<td align="center" bgcolor="<% = GG_TABLE_FIELD %>" nowrap>
			<input type="checkbox" value="<%=apstrKoumoku(1,xIdx)%>" name="chkKoumoku" checked>
			<input type="hidden" name="<%=xCtlNm%>" value="<%=apstrKoumoku(1,xIdx)%>" ></td>
<%		if xIdx+1<=ubound(apstrKoumoku,2) then	
			select case cint(apstrKoumoku(2,xIdx+1))
			case 1	
				xBgColor="MediumBlue"
				xCtlNm="hidSum"
			case 2
				xBgColor="MidnightBlue"
				xCtlNm="hidAvg"
				xFlg=true
			case else
				xBgColor=GG_TABLE_TITLE
				xCtlNm="hidNormal"
			end select
%>
		<td align="left" bgcolor="<% = xBgColor %>" nowrap>
			<font color="white"><%=apstrKoumoku(0,xIdx+1)%></font></td>
		<td align="center" bgcolor="<% = GG_TABLE_FIELD %>" nowrap>
			<input type="checkbox" value="<%=apstrKoumoku(1,xIdx+1)%>" name="chkKoumoku" checked>
				<input type="hidden" name="<%=xCtlNm%>" value="<%=apstrKoumoku(1,xIdx+1)%>" >
			</td></tr>
<%		else	%>
		<td align="left" bgcolor="<% = GG_TABLE_FIELD %>" nowrap colspan="2">&nbsp;</td></tr>
<%		end if	%>
<%	next	%>
	</table>
	<table ALIGN="center" WIDTH="350px">
	<tr height="20px">
		<td align="center" WIDTH="10%" bgcolor="MediumBlue" nowrap>&nbsp;</td>
		<td align="left" WIDTH="*"  nowrap>集計項目</td>
<%	if xFlg=true then%>
		<td align="center" WIDTH="10%" bgcolor="MidnightBlue" nowrap>&nbsp;</td>
		<td align="left" WIDTH="60%" nowrap>
			<input type="radio" name="rdoAvg" value="0" checked>集計無
			<input type="radio" name="rdoAvg" value="2">最高値
			<input type="radio" name="rdoAvg" value="3">最安値</td>
<%	end if	%>
	</tr>		
	</table>
		ダウンロードファイル名：<input type="text" name="txtDLName" value="振替実績F" maxlength="30" >

	<br>
	<input type="hidden" name="hidPhase" value="1" >
	<input type="hidden" name="hidFromDate" value="<%=request("hidFromDate")%>">		<!-- 振替日 開始日 -->
	<input type="hidden" name="hidToDate" value="<%=request("hidToDate")%>">			<!-- 振替日 終了日 -->
	<input type="hidden" name="hidTaisyoKbn" value="<%=Request("hidTaisyoKbn")%>">		<!-- 対象区分 -->
<!-- add-sta 2005/12/09 by Abe -->
	<input type="hidden" name="hidTaisyoDate" value="<%=Request("hidTaisyoDate")%>">	<!-- -->
	<input type="hidden" name="hidMargeKbn" value="<%=Request("hidMargeKbn")%>">		<!-- データマージ区分 -->
<!-- add-end 2005/12/09 by Abe -->
	<input type="hidden" name="selChikuMoto" value="<%=request("selChikuMoto")%>">		<!-- 振替元地区 -->
	<input type="hidden" name="selChikuSaki" value="<%=request("selChikuSaki")%>">		<!-- 振替先地区 -->
	<input type="hidden" name="selGyotaiMoto" value="<%=request("selGyotaiMoto")%>">	<!-- 振替元業態 -->
	<input type="hidden" name="selGyotaiSaki" value="<%=request("selGyotaiSaki")%>">	<!-- 振替先業態 -->
	<input type="hidden" name="selTenpoMoto" value="<%=request("selTenpoMoto")%>">		<!-- 振替元店舗 -->
	<input type="hidden" name="selTenpoSaki" value="<%=request("selTenpoSaki")%>">		<!-- 振替先店舗 -->
<!-- Rev 13.11.08 -->
<%'配送ﾊﾟﾀｰﾝCD追加 by minenaga %>
    <% if Request("chkSoshikiT") <> "" Or xWhere="" then '店舗がチェックされた場合・全てチェック無しの場合のみ %>
	<input type="hidden" name="selHaisoPattern" value="<%=request("selHaisoPattern")%>"><!-- 配送ﾊﾟﾀｰﾝCD -->
	<% else %>
	<input type="hidden" name="selHaisoPattern" value="NODATA"><!-- 配送ﾊﾟﾀｰﾝCD -->
	<% end if %>
	<input type="hidden" name="selBumonMoto" value="<%=request("selBumonMoto")%>">		<!-- 振替元部門 -->
	<input type="hidden" name="selBumonSaki" value="<%=request("selBumonSaki")%>">		<!-- 振替先部門 -->
	<input type="hidden" name="selKamoku" value="<%=request("selKamoku")%>">			<!-- 科目 -->
	<input type="hidden" name="selDBunrui" value="<%=request("selDBunrui")%>">			<!-- 大分類 -->
	<input type="hidden" name="txtSyokuFrom" value="<%=request("txtSyokuFrom")%>">		<!-- 企業食材CD 開始値 -->
	<input type="hidden" name="txtSyokuTo" value="<%=request("txtSyokuTo")%>">			<!-- 企業食材CD 終了値 -->
	<input type="hidden" name="txtSyokuNm" value="<%=request("txtSyokuNm")%>">			<!-- 企業食材名称 -->
	<input type="hidden" name="txtKanriNumberFrom" value="<%=Request("txtKanriNumberFrom")%>">	<!-- 管理番号 開始値 -->
	<input type="hidden" name="txtKanriNumberTo" value="<%=Request("txtKanriNumberTo")%>">		<!-- 管理番号 終了値 -->
<!-- add-sta 2014/02/21 新受発注移行判定追加 by Uchida -->
	<input type="hidden" name="hidIkoCompFlg" value="<%= apintIkoCompFlg%>">
<!-- add-end 2014/02/21 新受発注移行判定追加 by Uchida -->
	<input type="button" value="全選択" name="btnChecked_All" style="WIDTH: 75px" onclick="ajAllChk(true);">&nbsp;
	<input type="button" value="選択解除" name="btnChecked_None" style="WIDTH: 75px" onclick="ajAllChk(false);">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
	<input type="button" name="btnDL" value="ダウンロード" style="width:100px" onclick="ajSubmit();">
	</center>
	</form>
	
</body>
</html>
<%
end sub
%>

<%
Sub asErrorHTML(pErr)
'************************************************************************
'*  関数名　　: Sub asErrorHTML(pErr) 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: pErr :エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2005/10/24 Rev 5.10.27 by 安倍 新規作成
'************************************************************************
Dim xMsg  'エラーメッセージ
	
	'エラー分別
	select case cint(pErr)
	case 1
		xMsg = "DLできる項目がありませんでした"
	case 99
		xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
	
%>
<body>
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red"><strong><% = xMsg %><strong></font>
	</td></tr>
	</table>
	</center>

</body>
</html>
	
<%
end sub
%>
