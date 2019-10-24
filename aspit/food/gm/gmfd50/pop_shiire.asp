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
'*  ファイル名　　: pop_shiire.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 対象仕入先一覧画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2011/02/22 Rev 11.2.22 新規作成 by 神田
'************************************************************************
%>
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = SUBWIN_STYLESHEET %>">
<TITLE>対象仕入先選択入力支援</TITLE>
</HEAD>

<script Language="JavaScript">
<!--
//ブラウザの戻るﾎﾞﾀﾝの無効化
history.forward(); 

//全仕入先チェック処理
function asjAllChk(vFlg)
{
var jIdx;

	if (frmPopShiire.hidShiireCd[0]){
		for (jIdx=0; jIdx<frmPopShiire.chkShiire.length; jIdx++){
			if (vFlg==true){
				frmPopShiire.chkShiire[jIdx].checked = true;
			}else{
				frmPopShiire.chkShiire[jIdx].checked = false;
			}
		}
	}else{
		if (vFlg==true){
			frmPopShiire.chkShiire.checked = true;
		}else{
			frmPopShiire.chkShiire.checked = false;
		}
	}
}

//仕入先の反映処理
function asjSetShiire()
{
var jIdx;
var jIdx2;
var jShiireTxt='';

	if (frmPopShiire.hidShiireCd[0]){
		for (jIdx=0; jIdx<frmPopShiire.hidShiireCd.length; jIdx++){
			for (jIdx2=0; jIdx2<opener.frmMeisai.selTaishouShiire.length; jIdx2++){
				if (frmPopShiire.hidShiireCd[jIdx].value==opener.frmMeisai.selTaishouShiire[jIdx2].value){
					if (frmPopShiire.chkShiire[jIdx].checked==true){
						opener.frmMeisai.selTaishouShiire[jIdx2].selected=true;
						jShiireTxt = jShiireTxt + frmPopShiire.hidShiireCd[jIdx].value + ','
					}else{
						opener.frmMeisai.selTaishouShiire[jIdx2].selected=false;
					}
					break;
				}
			}
		}
	}else{
		if (frmPopShiire.chkShiire.checked==true){
			opener.frmMeisai.selTaishouShiire[0].selected=true;
			jShiireTxt = jShiireTxt + frmPopShiire.hidShiireCd.value + ','
		}else{
			opener.frmMeisai.selTaishouShiire[0].selected=false;
		}
	}
	jShiireTxt = jShiireTxt.substr(0,jShiireTxt.length-1)
	opener.frmMeisai.hidShiireChkdTxt.value = jShiireTxt

	window.close();
}

//入力ﾁｪｯｸ処理
function csjChkShiire()
{
var jIdx
var jFlg = 0

	if (frmPopShiire.hidShiireCd[0]){
		for (jIdx=0; jIdx<frmPopShiire.chkShiire.length; jIdx++){
			if (frmPopShiire.chkShiire[jIdx].checked==true){
				jFlg = 1;
			}
		}
	}else{
		if (frmPopShiire.chkShiire.checked==true){
			jFlg = 1;
		}
	}

	if (jFlg==0){
		alert('仕入先を選択してください');
		return false;
	}
	return true;
}
//-->
</script>

<%
Dim aplngFCJ_KigyoCd	'FCｼﾞｰ企業CD
Dim apstrFCJ_KigyoName	'FCｼﾞｰ企業名称
Dim apstrShiireTbl()	'仕入先データ
Dim apstrShiireTxt		'仕入先CD

	Call asMain()

	
Sub asMain()
'メイン処理

	'セッションチェック
	If cfSessionChk() = False Then
		Exit Sub
	End If
	
	'DB接続
	If cfConnectDatabase() = False Then
		Exit Sub
	End If
	
	'値設定
	aplngFCJ_KigyoCd	= Clng(Request("hidFCJ_KigyoCd"))
	apstrFCJ_KigyoName	= Request("hidFCJ_KigyoNm")
	apstrShiireTxt		= Request("hidShiireChkdTxt")
	
	'仕入先データ取得
	If afGetData() = True Then
		Call asEditHTML()
	End If

	'DB切断
	Call cfCloseDatabase

End Sub
%>

<%
Function afGetData()
'************************************************************************
'*  関数名　　: Function afGetData()
'*  版数　　　: 001
'*  機能概要　: 仕入先データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:取得成功 False:取得失敗
'*  備考　　　: 
'*  更新履歴　: 2011/02/22 Rev 11.2.22 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xIdx
Dim xIdx2
Dim xArray

	afGetData = False

	xSql = ""
	xSql = xSql & " SELECT DISTINCT "
	xSql = xSql & "  WK_店舗仕入先選択.仕入先CD "
	xSql = xSql & " ,M_仕入先.仕入先名称 "
	xSql = xSql & " ,'' AS Selectﾌﾗｸﾞ "
	xSql = xSql & " FROM "
	xSql = xSql & "    ("
	xSql = xSql & "     SELECT M_店舗仕入先選択.企業CD,M_店舗仕入先選択.店舗CD,M_店舗仕入先選択.仕入先CD,M_FCｼﾞｰ企業CD.FCｵｰﾅｰ企業CD "
	xSql = xSql & "     FROM M_店舗仕入先選択 "
	xSql = xSql & "     INNER JOIN "
	xSql = xSql & "         (SELECT M_店舗.企業CD, M_店舗.FCｵｰﾅｰ企業CD,M_店舗.店舗CD "
	xSql = xSql & "          FROM M_店舗 "
	xSql = xSql & "          LEFT JOIN M_企業 "
	xSql = xSql & "           ON M_店舗.FCｵｰﾅｰ企業CD = M_企業.企業CD "
	xSql = xSql & "          WHERE M_店舗.企業CD = " & Session("WK_ComCd")
	xSql = xSql & "          AND FCｵｰﾅｰ企業CD <> 0 "
	xSql = xSql & "         ) AS M_FCｼﾞｰ企業CD "
	xSql = xSql & "      ON M_店舗仕入先選択.企業CD = M_FCｼﾞｰ企業CD.企業CD "
	xSql = xSql & "      AND M_店舗仕入先選択.店舗CD = M_FCｼﾞｰ企業CD.店舗CD "
	xSql = xSql & "      AND M_FCｼﾞｰ企業CD.FCｵｰﾅｰ企業CD = " & aplngFCJ_KigyoCd
	xSql = xSql & "     UNION "
	xSql = xSql & "     SELECT M_店舗仕入先選択.企業CD,M_店舗仕入先選択.店舗CD,M_店舗仕入先選択.仕入先CD,M_FCｼﾞｰ企業CD.FCｵｰﾅｰ企業CD "
	xSql = xSql & "     FROM M_店舗仕入先選択 "
	xSql = xSql & "     INNER JOIN "
	xSql = xSql & "         (SELECT FCｻﾞｰ企業CD AS 企業CD, M_店舗.企業CD AS FCｵｰﾅｰ企業CD, M_店舗.店舗CD "
	xSql = xSql & "          FROM M_店舗 "
	xSql = xSql & "          LEFT JOIN M_企業 "
	xSql = xSql & "           ON M_店舗.企業CD =  M_企業.企業CD "
	xSql = xSql & "          WHERE FCｻﾞｰ企業CD = " & Session("WK_ComCd")
	xSql = xSql & "         ) AS M_FCｼﾞｰ企業CD "
	xSql = xSql & "      ON M_店舗仕入先選択.企業CD = M_FCｼﾞｰ企業CD.FCｵｰﾅｰ企業CD "
	xSql = xSql & "      AND M_店舗仕入先選択.店舗CD = M_FCｼﾞｰ企業CD.店舗CD "
	xSql = xSql & "      AND M_FCｼﾞｰ企業CD.FCｵｰﾅｰ企業CD = " & aplngFCJ_KigyoCd
	xSql = xSql & "     ) AS WK_店舗仕入先選択 "
	xSql = xSql & " LEFT JOIN M_仕入先 "
	xSql = xSql & "  ON WK_店舗仕入先選択.仕入先CD = M_仕入先.仕入先CD "

	Select Case cfMkArraySearchData(xSql,xCnt,apstrShiireTbl,false)
		Case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
			Call asDispHTML(SQL_DATA_NONE)
			Exit Function
		Case SQL_NG
		'エラー
			Call csOutputLogTxt(err.number, "afGetData(pop_shiire.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfd50")
			Call asDispHTML(SQL_NG)
			Exit Function
	End Select
	
	'Selectﾌﾗｸﾞの設定
	If apstrShiireTxt <> "" Then
		xArray = Split(apstrShiireTxt,",")
		For xIdx = 0 To Ubound(xArray,1)
			For xIdx2 = 0 To Ubound(apstrShiireTbl,2)
				If Clng(xArray(xIdx)) = Clng(apstrShiireTbl(0,xIdx2)) Then
					apstrShiireTbl(2,xIdx2) = "selected"
					Exit For
				End If
			Next
		Next
	End If
	
	
	afGetData = True
	
End Function
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML()
'*  版数　　　: 001
'*  機能概要　: 明細表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2011/02/22 Rev 11.2.22 新規作成 by 神田
'************************************************************************
Dim xIdx
%>
<body style="margin:0px; padding:0px;">
<form action="selTenpo.asp" method="post" name="frmPopShiire" target="_self" onsubmit="return false">
	<div id="divHedder" style="width:100%; height:65px; position:absolute; top:10px; left:0px;">
	<table width="350px" align="center" border="0" cellspacing="0" cellpadding="0">
		<tr>
			<td align="right">
				<input type="button" name="btnClose" value="閉じる" style="width:55px; height:23px;" onclick="window.close();">
				<input type="button" name="btnInput" value="設定" style="width:55px; height:23px;"onclick="if(csjChkShiire()==true){asjSetShiire();}">
			</td>
		</tr>
		<tr><td>&nbsp;</td></tr>
		<tr>
			<td align="left">
				<input type="button" name="btnAllCheck" value="全選択" style="width:70px; height:23px;"onclick="asjAllChk(true);">
				<input type="button" name="btnAllCancel" value="選択解除" style="width:70px; height:23px;"onclick="asjAllChk(false);">
			</td>
		</tr>
	</table>	
	</div>

	<div id="divMeisai" style="width:100%; height:465px; overflow-y:auto; position:absolute; top:75px; left:0px;">
	<table width="350px" align="center" border="1" cellspacing="1" cellpadding="1"
	 bordercolor="<%=SUBWIN_TABLE_BORDERCOLOR%>" bordercolordark="<%=SUBWIN_TABLE_BORDERCOLORDARK%>" bordercolorlight="<%=SUBWIN_TABLE_BORDERCOLORLIGHT%>">
		<tr height="26px">
			<td nowrap colspan="3" align="center" bgcolor="<%=SUBWIN_TABLE_TITLE%>">
				<font color="white">FCジー企業</font>
			</td>
		</tr>
		<tr height="26px">
			<td nowrap colspan="3" align="center" bgcolor="<%=SUBWIN_TABLE_FIELD%>"><%=apstrFCJ_KigyoName%>
			</td>
		</tr>
		<tr height="26px">
			<td nowrap width="10%" bgcolor="<%=SUBWIN_TABLE_TITLE%>">
				<font color="white">&nbsp;</font>
			</td>
			<td nowrap width="30%" align="center" bgcolor="<%=SUBWIN_TABLE_TITLE%>">
				<font color="white">仕入先CD</font>
			</td>
			<td nowrap width="60%" align="center" bgcolor="<%=SUBWIN_TABLE_TITLE%>">
				<font color="white">仕入先名</font>
			</td>
		</tr>
	<%For xIdx = 0 To Ubound(apstrShiireTbl,2)%>
		<tr height="26px">
			<td nowrap width="10%" align="center" bgcolor="<%=SUBWIN_TABLE_FIELD%>">
			<%If Cstr(apstrShiireTbl(2,xIdx))="selected" Then%>
				<input type="checkbox" name=chkShiire checked>
			<%Else%>
				<input type="checkbox" name=chkShiire>
			<%End If%>
			</td>
			<td nowrap width="30%" align="left" bgcolor="<%=SUBWIN_TABLE_FIELD%>"><%=apstrShiireTbl(0,xIdx)%>
			</td>
			<td nowrap width="60%" align="left" bgcolor="<%=SUBWIN_TABLE_FIELD%>"><%=apstrShiireTbl(1,xIdx)%>
			</td>
		</tr>
		<input type="hidden" name="hidShiireCd" value="<%=apstrShiireTbl(0,xIdx)%>">
	<%Next%>
	</table>
	</div>
</form>
</body>
</html>
<%
End Sub
%>

<%
Sub asDispHTML(vErrCd)
'************************************************************************
'*  関数名　　: Sub asDispHTML()
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: vErrCd:ｴﾗｰｺｰﾄﾞ
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/02/22 Rev 11.2.22 新規作成 by 神田
'************************************************************************
Dim xErrMsg

	Select Case Clng(vErrCd)
		Case SQL_DATA_NONE
			xErrMsg = "仕入先関連マスタに必要なデータが存在しませんでした"
		Case SQL_NG
			xErrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	End Select
%>
<body>
<form action="Javascript:window.close();" method="POST" name="frmClose" target="_parent" onsubmit="return false">
	<table height="100%" width=* align="center" border="0" cellspacing="0" cellpadding="0">
	<tr align="center">
		<td nowrap align="center">
			<center><font color="red"><strong><%=xErrMsg%></strong></font></center>
		</td>
	</tr>
	</table>
</form>
</body>
</html>
<%
End Sub
%>