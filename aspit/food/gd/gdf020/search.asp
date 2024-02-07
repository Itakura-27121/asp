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
'*  ファイル名	: search.asp
'*  版数			: 001
'*  機能概要		: 検索条件表示
'*  備考			:
'*  更新履歴　　	: 2004/12/22 Ver 001 版数を001とする  by 山村
'*                  : 2006/06/19 Rev 6.6.22 検索条件追加に対応 by 安倍
'*                  : 2009/05/08 Rev 9.5.8 請求先にメーカーを追加 by 鈴木
'*                  : 2014/07/15 Rev 14.7.15 表示条件項目変更、WEB発行確定全選択,全選択解除ボタン追加　by 酒匂
'*                  : Rev 24.2.6  V2A9-936 ASPIT利用料請求時の請求書発行仕様変更（s-1284） by 伊藤
'************************************************************************
%>

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = GD_STYLESHEET %>">
</HEAD>

<SCRIPT Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//表示件数セット
function asSetCookie(jKensu)
{		
	csSetCookie("DefaultKensu",jKensu);
}

//デフォルト表示件数の取得
function asSetKensu()
{
	var jKensu = csGetCookie("DefaultKensu");
	if (jKensu==""){jKensu=15;}
		
	frmSearch.selHyoujiKensuList.value=jKensu;
}

function ajSetMonth(xValue)
{
	frmSearch.selYear.value=frmSearch.hidMonth[xValue].value.substr(0,4)
	frmSearch.selMonth.value=frmSearch.hidMonth[xValue].value.substr(5,2)
}

function asSetHyoujiJyouken(xValue){
	if ((xValue == 3) || (xValue == 6)) {
		// 企業・メーカーが選択された場合
		//frmSearch.chkKaikakeShime.disabled = true;
		//frmSearch.chkUrikakeSagaku.disabled = true;
		//frmSearch.chkMikenpin.disabled = true;
	}
	else{
		// 仕入先が選択された場合
		//frmSearch.chkKaikakeShime.disabled = false;
		//frmSearch.chkUrikakeSagaku.disabled = false;
		//frmSearch.chkMikenpin.disabled = false;
	}
}

function asReset(){
	frmSearch.reset();
	asSetKensu();
	// デフォルトは企業選択
	asSetHyoujiJyouken(3);
}
//-->
</SCRIPT>

<%
	Call csSetCookie
	Call csGetCookie

	Dim apdateDafault()	'初期表示年月
	Dim apintHyoujiKensu

   Call Main
   

Sub Main()
'************************************************************************
'*  関数名		: Main
'*  版数		: 001
'*  機能概要	: ﾒｲﾝ処理
'*  備考		:
'*  更新履歴　　: 2004/12/22 Ver 001 版数を001とする  by 山村
'*             : Rev 24.2.6  V2A9-936 ASPIT利用料請求時の請求書発行仕様変更（s-1284） by 伊藤
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xResult
	
On Error Resume Next
	
	xSql = " SELECT 企業今回締年月,取引先今回締年月,ﾒｰｶｰ今回締年月,[0円請求書発行停止年月]"
	xSql = xSql & " FROM D_請求ｺﾝﾄﾛｰﾙ"
	xSql = xSql & " WHERE ID=0"

	xResult = cfMkArraySearchData(xSql,xCnt,apdateDafault,True)
	Select Case xResult
		Case SQL_DATA_NONE,SQL_DATA_DEL
			'データ無し処理
			Call asDisplayMsg(1)
			Exit Sub
		Case SQL_NG
			'エラー
			Call asDisplayMsg(99)
			Exit Sub
	End Select

	apintHyoujiKensu = Request("selHyoujiKensuList")
	Call asEditHTML
	
End Sub

Sub asEditHTML()
'************************************************************************
'*  関数名		: asEditHTML
'*  版数		: 001
'*  機能概要	: HTML表示
'*  備考		:
'*  更新履歴　　: 2004/12/22 Ver 001 版数を001とする  by 山村
'*              : 2006/06/19 Rev 6.6.22 検索条件追加に対応 by 安倍
'*              : 2009/05/08 Rev 9.5.8 請求先にメーカーを追加 by 鈴木
'*				: 2011/05/24 Rev 11.5.24 ｺｰﾄﾞの表示を右寄せ表示対応 by 高木
'*              : 2014/07/15 Rev 14.7.15 表示条件項目変更、WEB発行確定全選択,全選択解除ボタン追加　by 酒匂
'*              : Rev 24.2.6  V2A9-936 ASPIT利用料請求時の請求書発行仕様変更（s-1284） by 伊藤
'************************************************************************
	Dim xIdx
%>	
<BODY onload="asSetKensu();asSetHyoujiJyouken(3);">
	<FORM action="list.asp" method="post" name="frmSearch" target="fraList" onsubmit="return false">
	<INPUT type="hidden" name="hidPhase" value="0">
	<TABLE width="100%" height="100%">
	<TR>
		<TD align="center" valign="middle">
			<TABLE BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = GD_TABLE_BORDERCOLOR %>" bordercolordark="<% = GD_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GD_TABLE_BORDERCOLORLIGHT %>">
			<TR height="23px">
				<TD NOWRAP WIDTH="70px" bgcolor="<% = GD_TABLE_TITLE %>" colspan="2">
					<FONT color="white">表示件数</FONT></TD>
				<TD noWrap WIDTH="100px" bgcolor="<% = GD_TABLE_FIELD %>">
					<SELECT size="1" name="selHyoujiKensuList" style="WIDTH:45px" > <!-- onchange="asSetCookie(this.value)"> -->
					<%
					For xIdx=5 To 50 Step 5
						If xIdx=CInt(apintHyoujiKensu) Then%>
						<OPTION value="<%=xIdx%>" selected><%=xIdx%></OPTION>
					<%	Else%>
						<OPTION value="<%=xIdx%>"><%=xIdx%></OPTION><%
						End If
					Next
					%>
					</SELECT>件</TD>
				<TD NOWRAP bgcolor="<% = GD_TABLE_TITLE %>" width="50px">
					<FONT color="white">ｺｰﾄﾞ</FONT></TD>
				<TD noWrap bgcolor="<% = GD_TABLE_FIELD %>" width="240px" colspan="2">
					<INPUT type="text" name="txtCdF" style="WIDTH:80px" maxlength="8" style="text-align:right"> ～
					<INPUT type="text" name="txtCdT" style="WIDTH:80px" maxlength="8" style="text-align:right"></TD>
				<TD noWrap bgcolor="<% = GD_TABLE_FIELD %>" rowspan="6" align="center" valign="middle">
					<INPUT type="button" value="リセット" style="WIDTH: 60px" name="resClear" onclick="asReset();"></TD>
			</TR>
			<TR height="23px">
				<TD NOWRAP bgcolor="<% = GD_TABLE_TITLE %>" colspan="2">
					<FONT color="white">請求先</FONT></TD>
				<TD noWrap bgcolor="<% = GD_TABLE_FIELD %>">
					<INPUT type="radio" value="3" name="rdoSeikyu" checked onclick="ajSetMonth(0);asSetHyoujiJyouken(3);">企業
					<INPUT type="radio" value="2" name="rdoSeikyu" onclick="ajSetMonth(1);asSetHyoujiJyouken(2);">取引先
					<INPUT type="radio" value="6" name="rdoSeikyu" onclick="ajSetMonth(2);asSetHyoujiJyouken(6);">メーカー</TD>
				<TD NOWRAP bgcolor="<% = GD_TABLE_TITLE %>">
					<FONT color="white">名称</FONT></TD>
				<TD noWrap bgcolor="<% = GD_TABLE_FIELD %>" colspan="2">
					＊<INPUT type="text" name="txtLikeName" style="WIDTH:200px" maxlength="30">＊</TD>
			</TR>
			<TR height="23px">
				<TD NOWRAP bgcolor="<% = GD_TABLE_TITLE %>" colspan="2">
					<FONT color="white">請求年月</FONT></TD>
				<TD noWrap bgcolor="<% = GD_TABLE_FIELD %>">
					<INPUT type="hidden" name="hidMonth" value="<%=apdateDafault(0,0)%>" >
					<INPUT type="hidden" name="hidMonth" value="<%=apdateDafault(1,0)%>" >
					<INPUT type="hidden" name="hidMonth" value="<%=apdateDafault(2,0)%>" >
					<INPUT type="hidden" name="hidZeroSeikyuSyoStopMonth" value="<%=apdateDafault(3,0)%>" >
					<%'年Fromセット%>
					<SELECT name="selYear" style="HEIGHT: 20px; WIDTH: 55px">
					<%
					For xIdx = CInt(left(apdateDafault(0,0),4))-1 To CInt(left(apdateDafault(0,0),4))+1
						If xIdx = CInt(left(apdateDafault(0,0),4)) Then	%>
							<OPTION value="<%=xIdx%>" selected><%=xIdx%></OPTION>
					<%	Else%>
							<OPTION value="<%=xIdx%>"><%=xIdx%></OPTION><%
						End If			
					Next
					%>
					</SELECT>年
					<%'月Fromセット%>
					<SELECT name="selMonth" style="HEIGHT: 20px; WIDTH: 40px">
					<%
					For xIdx = 1 To 12
						If xIdx = CInt(right(apdateDafault(0,0),2)) Then%>
							<OPTION value="<%=cfZeroFmt(xIdx,2)%>" selected><%=xIdx%></OPTION>
					<%	Else%>
							<OPTION value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></OPTION><%
						End If			
					Next 
					%>
					</SELECT>月</TD>
				<TD NOWRAP bgcolor="<% = GD_TABLE_TITLE %>">
					<FONT color="white">処理</FONT></TD>
				<TD noWrap bgcolor="<% = GD_TABLE_FIELD %>" colspan="2">
					<INPUT type="radio" name="rdoSyori" value="0" checked>未
					<INPUT type="radio" name="rdoSyori" value="1" >済
					<INPUT type="radio" name="rdoSyori" value="2" >全て</TD>
			</TR>
			<TR height="23px">
				<TD nowrap bgcolor="<%= GD_TABLE_TITLE %>" colspan="2">
					<FONT color="white">表示条件</FONT></TD>
				<TD nowrap bgcolor="<%= GD_TABLE_FIELD %>" colspan="4">
					<!-- Rev 14.7.15 delete-start
					<INPUT type="checkbox" name="chkKaikakeShime">買掛締済</INPUT>
					<INPUT type="checkbox" name="chkUrikakeSagaku">売掛差額無</INPUT>
					<INPUT type="checkbox" name="chkMikenpin">未検品無</INPUT>
					<INPUT type="checkbox" name="chkNyukinZumi">入金済</INPUT>
					     Rev 14.7.15 delete-end-->
					<INPUT type="checkbox" name="chkJidouHikiotoshi">自動引落分</INPUT>
					<INPUT type="checkbox" name="chkHurikomi">振込</INPUT>
					<INPUT type="checkbox" name="chkWebhakkou">WEB発行</INPUT>
					<INPUT type="checkbox" name="chkWebhakkoumikakute">WEB発行未確定</INPUT>
					<INPUT type="checkbox" name="chkZeroNo">0円含まない</INPUT>
					<INPUT type="checkbox" name="chkZeroOnly">0円のみ</INPUT>				    	
				</TD>
			</TR>
			<TR height="23px">
				<TD nowrap bgcolor="<%= GD_TABLE_TITLE %>" colspan="2">
					<FONT color="white">請求処理</font></TD>
				<TD nowrap bgcolor="<%= GD_TABLE_FIELD %>" colspan="4">
					<INPUT type="radio" name="rdoSeikyuType" value="1" checked>本請求処理</INPUT>
					<INPUT type="radio" name="rdoSeikyuType" value="0">仮請求処理 (次月調整金額入力処理時等に使用)</INPUT></TD>
			</TR>
			<TR height="23px">
				<TD nowrap bgcolor="<%= GD_TABLE_TITLE %>" colspan="2">
					<FONT color="white">優先順位</FONT></TD>
				<TD nowrap bgcolor="<%= GD_TABLE_FIELD %>" colspan="4">
					<INPUT type="radio" name="chkYusenzyuni" value="3"checked>全て</INPUT>
					<INPUT type="radio" name="chkYusenzyuni" value="2">高</INPUT>
					<INPUT type="radio" name="chkYusenzyuni" value="1">中</INPUT>
					<INPUT type="radio" name="chkYusenzyuni" value="0">低</INPUT>
			</TR>
			
			</TABLE>
		</TD>
	</TR>
	</TABLE>
	</CENTER>
	</FORM>
</BODY>
</HTML>
<%
End sub
%>

<%
Sub asDisplayMsg(pErr)
'************************************************************************
'*  関数名　　: asDisplayMsg 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/12/22 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xMsg

	Select Case pErr
	Case 1
		xMsg = "請求コントロールマスタが登録されていません"
	Case 99
		xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	End Select
	
%>
<BODY>
	<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<TR align="center">
			<TD NOWRAP align="center">
				<CENTER>
				<FONT color="red"><STRONG><%=xMsg%></STRONG></FONT>
				</CENTER>
			</TD>
		</TR>
	</TABLE>
</BODY>
</HTML>
<%
End Sub
%>
