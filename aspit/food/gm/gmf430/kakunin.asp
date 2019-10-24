<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="koushinchk.asp"-->
<%
'************************************************************************
'*  ファイル名　  : kakunin.asp
'*  機能概要　　　: M_企業食材のデータ更新を確認
'*  備考　　　　　:
'*  更新履歴　　　: 2002/03/25 Ver 001 版数を001とする  by 山村
'*                : 2005/07/29 Rev5.7.28 仕入先配送パターン追加対応 by 安倍
'*				  : 2010/07/30 Rev10.7.30 PB/NB区分を追加　by 神田
'*　　　　　　　　: 2011/01/11 Rev 11.1.11 食材関連対応 by 神田
'*　        　　　: 2013/02/05 Rev 13.2.5  項目『自社管理項目』追加 by 渡邉
'*　        　　　: 2013/05/29 Rev 13.5.29  項目『ロス管理対象区分』追加 by 佐藤
'*                : Rev 14.6.17 項目『商品情報管理区分』メンテナンスを可能とする by 森川
'************************************************************************
	Dim agstrSql			'SQL文字列
	Dim agstrButtonNm		'フォームボタン名(value)
	Dim agstrSiireKBN		'仕入区分
	Dim agstrKeihiKBN		'経費区分
	Dim agstrHanseihin		'半製品区分
	Dim aglngKyuSiire		'旧仕入先コード
	Dim aglngSinSiire		'新仕入先コード
	Dim aglngTyubunruiCd	'中分類コード(選択なしのときは0に変換する)
	Dim aglngDaibunruiCd	'中分類コード(選択なしのときは0に変換する)
	Dim agintFlg
	Dim agintSyokuKbn		'使用食材設定区分
	Dim NewHurikaeFlg	 			
'add sta Rev 11.1.11
	Dim apTenpoNm()			'使用できない店舗名
	Dim apTempCnt			'使用できない店舗数
	Dim apstrSelGyoutai		'選択が外れてしまった業態CD
	Dim apstrSelTenpo		'選択が外れてしまった店舗CD
	Dim apJissekiFlg		'実績存在ﾌﾗｸﾞ(0:実績無し 1:実績有り)
'add end Rev 11.1.11
	Const DATA_INS_INS=1			'新規(M_企業食材にない)
	Const DATA_INS_UPD=2			'新規(M_企業食材にある)
	Const DATA_UPD_OLD=3			'更新(旧仕入先)
	Const DATA_UPD_NEW=4			'更新(新仕入先)
	Const DATA_INS_INS_ICHIRAN=5			'一覧遷移時新規(M_企業食材にない)
	Const DATA_INS_UPD_ICHIRAN=6			'一覧遷移時新規(M_企業食材にある)
	Const DATA_UPD_OLD_ICHIRAN=7			'一覧遷移時更新(旧仕入先)
	Const DATA_UPD_NEW_ICHIRAN=8			'一覧遷移時更新(新仕入先)
	Const DATA_UPD_TT_ICHIRAN=9
	Const DATA_DELETE=10
	
	Dim	apstrToriStLeft 
	Dim	apstrToriStRight
	Dim apstrToriEnLeft 
	Dim apstrToriEnRight
	
	Dim apintTokusyuFlg				'食材特殊フォーマット使用フラグ
	Dim agstrJisyakanri				'自社管理項目
	
	Dim apintShohinInfoKanriDispFlg '商品情報管理区分表示ﾌﾗｸﾞ(0:表示しない 1:表示する)
    Dim agintShohinInfoKanriKbn     '商品情報管理区分（0:対象 1:対象外）

%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</head>

<SCRIPT Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

/*********検索実行後のコマンド画面の変更処理(検索データ無し)*************/
function CommandRedrawNone()
{
	parent.fraCommand.location.href="command.asp?hidCommandPhase=2&hidSyokuzaiCD=" + <%="'" & Request("hidSyokuzaiCd") & "'"%> + 
																 "&hidID=" + <%=request("hidID")%> +
																 "&hidKidouFlg=" + <%=request("hidKidouFlg")%> + 
  																 "&hidInsertFlg=" + <%=Request("hidPhase")%>;
}

/***業態・店舗一覧画面PopOpen***/
var SubPopIchiranWin
function asjOpenPopIchiran(vKigyoCd,vShokuCd,GyotaiCd,TenpoCd,vShokuKbn){
var jHidden
var jOption
	
	asjClosePopIchiran();

	jHidden = ''
	jHidden = jHidden + '?hidKigyoCd=' + vKigyoCd		//企業CD
	jHidden = jHidden + '&hidSyokuzaiCd=' + vShokuCd	//食材CD
	jHidden = jHidden + '&hidSelGyotaiCd=' + GyotaiCd	//(実績ﾁｪｯｸ対象)業態CD
	jHidden = jHidden + '&hidSelTenpoCd=' + TenpoCd		//(実績ﾁｪｯｸ対象)店舗CD
	jHidden = jHidden + '&hidShokuKbn=' + vShokuKbn		//使用食材設定区分
	
	jOption = ''
	jOption = jOption + 'width=400,height=300'
	jOption = jOption + ',scrollbars=no,toolbar=no,menubar=no,status=no,location=no'
	jOption = jOption + ',resizable=yes'

    SubPopIchiranWin = window.open('pop_ichiran.asp' + jHidden,'SubPopIchiranWin',jOption);
}

/***業態・店舗一覧画面PopClose***/
function asjClosePopIchiran(){

	if (SubPopIchiranWin!=null){
		if (SubPopIchiranWin.closed){
		}else{
		SubPopIchiranWin.close();
		}
	}
}

function asDisabled(){
		//更新・承認・削除ボタン、戻るボタンの二重クリック防止
		document.frmKoushin.btnKoushin.disabled = true;
		document.frmKoushin.btnBack.disabled = true;
		document.frmKoushin.btnKoushin2.disabled = true;
		document.frmKoushin.btnBack2.disabled = true;
}
//-->
</SCRIPT>

<%
	'メイン
	call Main
	
Sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	agintFlg = Request("hidPhase")
	
	if cstr(Request("NewHurikaeDt"))="9999/99/99" Then
		NewHurikaeFlg="1"
	end if
	
	Select case cint(agintFlg)
	case 1,2,3,4
	'登録
		agstrButtonNm = "承認"
		apstrToriStLeft = "取扱開始日(承認後)"
		apstrToriStRight = "取扱開始日(現状)"
		apstrToriEnLeft = "取扱終了日(承認後)"
		apstrToriEnRight = "取扱終了日(現状)"
	case else
	'更新
		if agintFlg >= 10 then
			agstrButtonNm = "削除"
		else
			agstrButtonNm = "更新"
		end if
		apstrToriStLeft = "取扱開始日"
		apstrToriStRight = "業者取扱開始日"
		apstrToriEnLeft = "取扱終了日"
		apstrToriEnRight = "業者取扱終了日"
	End select

'add sta Rev 11.1.11
	'ﾃﾞｰﾀﾍﾞｰｽ接続
	If Not cfConnectDatabase() Then
		Call asErrHTML(SQL_NG)
		Exit Sub
	End If
	
	'発注基本データ取得
	If Not afGetHKihonDate() Then
		apintTokusyuFlg = 0
	End If
	
	'ﾃﾞｰﾀ取得
	If Not afGetData() Then
		Call cfCloseDatabase
		Exit Sub
	End If
'add end Rev 11.1.11
''del sta Rev 11.1.11
''	xSql = "SELECT 使用食材設定区分 FROM M_企業修正 WHERE 企業CD=" & Session("WK_ComCd") 
''
''	agintSyokuKbn = "0" '初期化
''	call cfGetSearchData(xSql, agintSyokuKbn, true)
''del end Rev 11.1.11

	'データチェック
	if not afKoushinChk() then exit sub
	
	'html表示
	Call asEditHTML
	
End Sub
%>

<%
Function afGetData()
'************************************************************************
'*  関数名　　: Function afGetData()
'*  機能概要　: ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: True:取得成功 / False:取得失敗
'*  備考　　　:
'*  更新履歴　: 2011/01/11 Rev 11.1.11 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xResult
Dim xIdx
Dim xIdx2
Dim xMstSelGyoutai
Dim xMstSelTenpo
Dim xSelGyoutai
Dim xSelTenpo
Dim xExistFlg

	afGetData = False
	
	'◆使用食材設定区分◆◆
	agintSyokuKbn = "0" '初期化
	xSql = "SELECT 使用食材設定区分 FROM M_企業修正 WHERE 企業CD=" & Session("WK_ComCd")
    Select Case cfGetSearchData(xSql, agintSyokuKbn, False)
		Case SQL_NG
		'ｴﾗｰ処理
			Call csOutputLogTxt(err.number, "afGetData(kakunin.asp)" & "【SQL】" & xSql, "Error","gmf430")
			Call asErrHTML(SQL_NG)
			Exit Function
	End Select
	
	'◆使用できない店舗◆◆
	xSql = " SELECT M_店舗.店舗CD,M_店舗.店舗名称 FROM M_店舗"
	xSql = xSql & " LEFT JOIN M_業態 ON M_店舗.企業CD=M_業態.企業CD AND M_店舗.業態CD=M_業態.業態CD"
	if Request("hidSyokuKbn")="1" then
		xSql = xSql & " LEFT JOIN (SELECT * FROM M_使用食材選択 WHERE 企業CD=" & Session("WK_ComCd") 
		xSql = xSql & " AND 区分=0 AND 企業食材CD='" & Request("hidSyokuzaiCd") & "'"
		xSql = xSql & ") WK_業態食材 ON M_店舗.企業CD=WK_業態食材.企業CD AND M_店舗.業態CD=WK_業態食材.KeyCD"
	else
		xSql = xSql & " LEFT JOIN (SELECT * FROM M_業態 WHERE 企業CD=" & Session("WK_ComCd") 
		if Request("selGyotaiSyokuzai")<>"" then
			xSql = xSql & " AND 業態CD Not In (" & Request("selGyotaiSyokuzai") & ")"
		end if
		xSql = xSql & ") WK_業態食材 ON M_店舗.企業CD=WK_業態食材.企業CD AND M_店舗.業態CD=WK_業態食材.業態CD"
	end if
	if Request("hidSyokuKbn")="0" then
		xSql = xSql & " LEFT JOIN (SELECT * FROM M_使用食材選択 WHERE 企業CD=" & Session("WK_ComCd") 
		xSql = xSql & " AND 区分=1 AND 企業食材CD='" & Request("hidSyokuzaiCd") & "'"
		xSql = xSql & ") WK_店舗食材 ON M_店舗.企業CD=WK_店舗食材.企業CD AND M_店舗.店舗CD=WK_店舗食材.KeyCD"
	else
		xSql = xSql & " LEFT JOIN (SELECT * FROM M_店舗 WHERE 企業CD=" & Session("WK_ComCd") 
		if Request("selTenpoSyokuzai")<>"" then
			xSql = xSql & " AND 店舗CD Not In (" & Request("selTenpoSyokuzai") & ")"
		end if
		xSql = xSql & ") WK_店舗食材 ON M_店舗.企業CD=WK_店舗食材.企業CD AND M_店舗.店舗CD=WK_店舗食材.店舗CD"
	end if
	xSql = xSql & " WHERE M_店舗.企業CD=" & Session("WK_ComCd") 
	xSql = xSql & " AND (WK_業態食材.企業CD Is Not Null or WK_店舗食材.企業CD Is Not Null)"
	xSql = xSql & " ORDER BY M_店舗.店舗CD"

'chg sta Rev 11.1.11	
'	call cfMkArraySearchData(xSql,xTempCnt,xTenpoNm,true)
	xResult = cfMkArraySearchData(xSql,apTempCnt,apTenpoNm,False)
	Select Case xResult
		Case SQL_NG
		'ｴﾗｰ処理
			Call csOutputLogTxt(err.number, "afGetData(kakunin.asp)" & "【SQL】" & xSql, "Error","gmf430")
			Call asErrHTML(SQL_NG)
			Exit Function
		Case SQL_SUCCESS
			If CInt(agintFlg) <> DATA_INS_INS Then
			'更新時のみ店舗実績ﾃﾞｰﾀﾁｪｯｸ
				'**選択がはずれたCDを取得*****************************
				'初期値ｾｯﾄ
				apstrSelGyoutai = ""
				apstrSelTenpo   = ""
				'変更前選択ﾃﾞｰﾀ
				xMstSelGyoutai = Split(Request("hidMstSelGyoutai"),",")
				xMstSelTenpo   = Split(Request("hidMstSelTenpo"),",")
				'変更後選択ﾃﾞｰﾀ
				xSelGyoutai    = Split(Request("selGyotaiSyokuzai"),",")
				xSelTenpo      = Split(Request("selTenpoSyokuzai"),",")
				'業態
				If Request("hidSyokuKbn") <> 1 Then
					For xIdx = 0 To Ubound(xMstSelGyoutai)
						xExistFlg = 0
						For xIdx2 = 0 To Ubound(xSelGyoutai)
							If CStr(Trim(xMstSelGyoutai(xIdx))) = CStr(Trim(xSelGyoutai(xIdx2))) Then
								xExistFlg = 1
								Exit For
							End If
						Next
						If xExistFlg = 0 Then
							apstrSelGyoutai = apstrSelGyoutai & "," & CStr(Trim(xMstSelGyoutai(xIdx)))
						End If
					Next
					If apstrSelGyoutai <> "" Then
						apstrSelGyoutai = Right(apstrSelGyoutai,Len(apstrSelGyoutai)-1)
					End If
				End If
				'店舗
				If Request("hidSyokuKbn") <> 0 Then
					For xIdx = 0 To Ubound(xMstSelTenpo)
						xExistFlg = 0
						For xIdx2 = 0 To Ubound(xSelTenpo)
							If CStr(Trim(xMstSelTenpo(xIdx))) = CStr(Trim(xSelTenpo(xIdx2))) Then
								xExistFlg = 1
								Exit For
							End If
						Next
						If xExistFlg = 0 Then
							apstrSelTenpo = apstrSelTenpo & "," & CStr(Trim(xMstSelTenpo(xIdx)))
						End If
					Next
					If apstrSelTenpo <> "" Then
						apstrSelTenpo = Right(apstrSelTenpo,Len(apstrSelTenpo)-1)
					End If
				End If
				'**選択がはずれたCDに実績があるかﾁｪｯｸ*****************************
				If afChkTenpoJisseki(Session("WK_ComCd"),Request("hidSyokuzaiCd"),apstrSelGyoutai,_
									apstrSelTenpo,Request("hidSyokuKbn"),apJissekiFlg) = False Then
					Exit Function
				End If
			End If
	End Select
'chg end Rev 11.1.11
	
	Call cfCloseDatabase
	
	afGetData = True
	
End Function
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML()
'*  機能概要　: 確認画面のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/02 Ver 001 版数を001とする  by 林田
'*			  : 2010/07/30 Rev 10.7.30 PB/NB区分を追加　by 神田
'*　　　　　　: 2011/01/11 Rev 11.1.11 食材関連対応 by 神田
'*　    　　　: 2013/02/05 Rev 13.2.5  項目『自社管理項目』追加 by 渡邉
'*　    　　　: 2013/05/27 Rev 13.5.27 項目『ロス管理対象区分』追加 by 佐藤
'*            : Rev 14.6.17 項目『商品情報管理区分』メンテナンスを可能とする by 森川
'************************************************************************
Dim xTemp
Dim xTemp2
Dim xIdx
Dim xRdoName(2)
Dim xDispName(2)

Dim xLossNm
Dim xShohinInfoNm

	xRdoName(0)="UP率(%)"
	xRdoName(1)="UP金額"
	xRdoName(2)=""
	xDispName(0)="(UP率(%))"
	xDispName(1)="(UP金額)"
	xDispName(2)="(固定金額)"

''del sta Rev 11.1.11
''	on error resume next
''
''	xSql = " SELECT M_店舗.店舗CD,M_店舗.店舗名称,WK_業態食材.業態CD FROM M_店舗"
''	xSql = xSql & " LEFT JOIN M_業態 ON M_店舗.企業CD=M_業態.企業CD AND M_店舗.業態CD=M_業態.業態CD"
''	if Request("hidSyokuKbn")="1" then
''		xSql = xSql & " LEFT JOIN (SELECT * FROM M_使用食材選択 WHERE 企業CD=" & Session("WK_ComCd") 
''		xSql = xSql & " AND 区分=0 AND 企業食材CD='" & Request("hidSyokuzaiCd") & "'"
''		xSql = xSql & ") WK_業態食材 ON M_店舗.企業CD=WK_業態食材.企業CD AND M_店舗.業態CD=WK_業態食材.KeyCD"
''	else
''		xSql = xSql & " LEFT JOIN (SELECT * FROM M_業態 WHERE 企業CD=" & Session("WK_ComCd") 
''		if Request("selGyotaiSyokuzai")<>"" then
''			xSql = xSql & " AND 業態CD Not In (" & Request("selGyotaiSyokuzai") & ")"
''		end if
''		xSql = xSql & ") WK_業態食材 ON M_店舗.企業CD=WK_業態食材.企業CD AND M_店舗.業態CD=WK_業態食材.業態CD"
''	end if
''	if Request("hidSyokuKbn")="0" then
''		xSql = xSql & " LEFT JOIN (SELECT * FROM M_使用食材選択 WHERE 企業CD=" & Session("WK_ComCd") 
''		xSql = xSql & " AND 区分=1 AND 企業食材CD='" & Request("hidSyokuzaiCd") & "'"
''		xSql = xSql & ") WK_店舗食材 ON M_店舗.企業CD=WK_店舗食材.企業CD AND M_店舗.店舗CD=WK_店舗食材.KeyCD"
''	else
''		xSql = xSql & " LEFT JOIN (SELECT * FROM M_店舗 WHERE 企業CD=" & Session("WK_ComCd") 
''		if Request("selTenpoSyokuzai")<>"" then
''			xSql = xSql & " AND 店舗CD Not In (" & Request("selTenpoSyokuzai") & ")"
''		end if
''		xSql = xSql & ") WK_店舗食材 ON M_店舗.企業CD=WK_店舗食材.企業CD AND M_店舗.店舗CD=WK_店舗食材.店舗CD"
''	end if
''	xSql = xSql & " WHERE M_店舗.企業CD=" & Session("WK_ComCd") 
''	xSql = xSql & " AND (WK_業態食材.企業CD Is Not Null or WK_店舗食材.企業CD Is Not Null)"
''	xSql = xSql & " ORDER BY M_店舗.店舗CD"
	
''	call cfMkArraySearchData(xSql,xTempCnt,xTenpoNm,true)
''del end Rev 11.1.11

	xTemp="現状企業食材名称"
	xTemp2="現状企業食材カナ名称"

	'HTML作成
%>
<body onload="CommandRedrawNone();" onunload="asjClosePopIchiran();">
<form action="syonin.asp" method="post" name="frmKoushin" target="fraMeisai">

<%'●●ボタン項目↓↓↓●●%>
<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
 	<tr>
 		<td align="center">
 		<%if cint(agintFlg) >= 10 then%>
 		<input type="button" value="<% = agstrButtonNm %>" style="HEIGHT: 25px; WIDTH: 100px" name="btnKoushin"
			   onclick= "frmKoushin.hidPhase.value=10;asDisabled();frmKoushin.submit();" name="btnUpd">
 		<%	agintFlg = cint(agintFlg) - 10
 		 else%>
		<input type="button" value="<% = agstrButtonNm %>" style="HEIGHT: 25px; WIDTH: 100px" name="btnKoushin"
			   onclick= "asDisabled();frmKoushin.submit();" name="btnUpd">
		<%end if%>
		</td>	  
		<td align=center>
			<input type="button" value="戻る" style="HEIGHT: 25px; WIDTH: 100px" 
				   onclick= "frmKoushin.hidUpdate.value=0;asDisabled();frmKoushin.hidPhase.value=<%=Request("hidPhase")%>;frmKoushin.submit();" id=btnBack name=btnBack></td></tr>
</table>
<%'●●ボタン項目↑↑↑●●%>

<%'●●メッセージ及び確認項目↓↓↓●●%>
<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
<%'add sta Rev 11.1.11%>
<%If apJissekiFlg = 1 Then	'使用できない業態・店舗に実績がある場合%>
	<tr height="10px"><td></td></tr>
	<tr align="center">
		<td nowrap align="center">
		<font color="red"><strong>この食材を使用できない業態・店舗の中に、発注(仕入)実績のある業態・店舗が存在します。</strong></font>
		<a href="javascript:asjOpenPopIchiran('<%=Session("WK_ComCd")%>','<%=Request("hidSyokuzaiCd")%>','<%=apstrSelGyoutai%>','<%=apstrSelTenpo%>','<%=agintSyokuKbn%>');">
			<strong>業態・店舗一覧</strong></a>
		</td>
	</tr>
	<tr height="10px"><td></td></tr>
<%End If%>
<%'add end Rev 11.1.11%>
	<tr align="center">
		<td nowrap align="center">
		<p><center><font color="red">以下の内容で<%=agstrButtonNm%>しますか？</font></center>

	<%'◆◆ここから確認項目↓↓↓◆◆%>
	<center>
	<table border="1" width="530px" height="26px" cellspacing="1" align=center
	  bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>"
	  bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" 
	  bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	
	<!--企業食材コード-->
	<tr>
	    <td width="28%" align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">企業食材コード</font></td>
	    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" align="left" colspan="3">
			<%=Request("hidSyokuzaiCd")%></td></tr>
	<!--企業食材名称-->
	<tr>
	    <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">企業食材名称</font></td>
	    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" align="left" colspan="3">
			<%=Request("txtSyokuzaiNM")%></td></tr>
	<!--企業食材カナ名称-->
	<tr>
	    <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">企業食材カナ名称</font></td>
	    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" align="left" colspan="3">
			<%=Request("txtSyokuzaiKanaNM")%></td></tr>
	<%if cstr(request("hidKidouFlg")) <> "1"  and (cint(agintFlg) <> DATA_INS_INS) then%>
	<!--企業食材名称-->
	<tr>
	    <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white"><% = xTemp %></font></td>
	    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" align="left" colspan="3">
			<%=Request("hidKKSyokuzaiNM")%></td></tr>
	<!--企業食材カナ名称-->
	<tr>
	    <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white"><% = xTemp2 %></font></td>
	    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" align="left" colspan="3">
			<%=Request("hidKKSyokuzaiKanaNM")%></td></tr>
	<%end if%>
	<!--半製品区分-->
	<tr>
	    <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">半製品区分</font></td>
	    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="3">食材</td></tr>
	<!--規格-->
	<tr>
	    <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">規格</font></td>
	    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" align="left" colspan="3">
			<%=cfSetSpace(Request("hidKikaku"))%></td></tr>
	<!--規格カナ名称-->
	<tr>
	    <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">規格カナ名称</font></td>
	    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" align="left" colspan="3">
			<%=cfSetSpace(Request("hidKikakuKana"))%></td></tr>
	<!--取扱開始日-->
<tr>
	    <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white"><%=apstrToriStLeft%></font></td>
	    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" align="left">
			<%=Request("hidKaishiYMD")%></td>
	    <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white"><%=apstrToriStRight%></font></td>
	    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" align="left">
			<%=Request("hidGKaishiYMD")%></td></tr>
	<!--取扱終了日-->
	<tr>
	    <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white"><%=apstrToriEnLeft%></font></td>
	    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" align="left">
			<%=cfSetSpaceDate(Request("hidSyuryoYMD"))%></td>
	    <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white"><%=apstrToriEnRight%></font></td>
	    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" align="left">
			<%=cfSetSpaceDate(Request("hidGSyuryoYMD"))%></td></tr>
	<!--配送部門-->
    <tr>
		<td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">配送部門</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" align="left" colspan="3">
			<%=Request("hidHaisoBumonNM")%></td></tr>
	<!--単位名称-->
    <tr>
		<td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">調理単位</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" align="left" colspan="3">
			<%=Request("hidTanniNM")%></td></tr>
	<!--調理倍率-->
    <tr>
		<td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">調理倍率</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" align="left" colspan="3">
			<%=Formatnumber(Request("txtBairitu"),3,-1,0,0)%></td></tr>
	<!--廃棄率-->
    <tr>
		<td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">廃棄率</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" align="left" colspan="3">
			<%=Formatnumber(Request("txtHaiki"),1,-1,0,0)%></td></tr>
	<!--仕入区分-->
    <tr>
		<td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">仕入区分</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" align="left" colspan="3">
			<%=Request("hidSiireNM")%></td></tr>
	<!--経費区分-->
    <tr>
		<td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">経費区分</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" align="left" colspan="3">
			<%=Request("hidKeihiNM")%></td></tr>
	<!--商品情報管理区分-->
<%if  Request("hidShohinInfoKanriDispFlg") = "1" Then
    If Request("rdoShohinInfoKanriKbn") = "1" Then
        xShohinInfoNm = "対象外"
    Else
        xShohinInfoNm = "対象"
    End If
%>
    <tr height="24px">
		<td  width="25%" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">商品情報管理区分</font></td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="3">
		    <%=xShohinInfoNm%></td></tr>	

<%end if %>		
	<!--棚番-->
    <tr>
		<td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">棚番</font></td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" align="left" colspan="3">
			<%=Request("hidTanabanNM")%></td></tr>
<%if cint(agintFlg) <> DATA_INS_INS and request("hidIninFlg") = "1" and cstr(request("hidKidouFlg")) <> "1" then%>
	<tr>
		<td width="28%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">&nbsp;</td>
		<td width="36%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>" align="center">
		<% if cint(agintFlg) = DATA_INS_UPD then %>
			<font color="white">追加承認後</font></td>
		<% else	%>
			<font color="white">承認後</font></td>
		<% end if %>
		<td width="36%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" colspan="2">
			<font color="white">現状</font></td></tr>
	<!--大分類-->
	<tr>
	    <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">大分類</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" align="left">
			<%=Request("hidGDaibunruiNM")%></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" align="left" colspan="2">
			<%=Request("hidKDaibunruiNM")%></td></tr>
	<!--中分類-->
	<tr>
		<td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">中分類</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" align="left">
			<%=Request("hidGChubunruiNM")%></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" align="left" colspan="2">
			<%=Request("hidKChubunruiNM")%></td></tr>
<%else%>
	<!--大分類-->
	<tr>
	    <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">大分類</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" align="left" colspan="3">
			<%=Request("hidGDaibunruiNM")%></td></tr>
	<!--中分類-->
	<tr>
		<td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">中分類</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" align="left" colspan="3">
			<%=Request("hidGChubunruiNM")%></td></tr>
<%end if%>
		
<%	'----Rev 10.7.30---------------s%>		
	<!--PB/NB区分-->
    <tr>
		<td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">PB/NB区分</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" align="left" colspan="3">
			<%=Request("hidPbNbNM")%></td></tr>
<%	'----Rev 10.7.30---------------e%>

<%	'----Rev 13.2.5---------------s%>
		<!--自社管理区分-->
<%'if apintTokusyuFlg=1 then%>
<%if (apintTokusyuFlg=1 or apintTokusyuFlg=2) then%>
	<tr>
	    <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">自社管理項目</font></td>
	    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" align="left" colspan="3">
			<%=cfSetSpaceDate(Request("hidJisyakanri"))%></td></tr>
<%end if%>	
<%	'----Rev 13.2.5---------------e%>
<%	'----add end Rev 13.5.27---------------s%>
	<!--ロス管理対象区分-->
<%if (apintTokusyuFlg=2) then

	xLossNm = ""
	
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
	    <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">ロス管理対象区分</font></td>
	    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" align="left" colspan="3">
			<%=xLossNm%></td>
	</tr>
<%end if%>	
<%	'----Rev 13.2.5---------------e%>

	<!--使用できない店舗-->			
	<tr>
		<td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">使用できない店舗</font></td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="3">
			<%if apTempCnt="0" then
				Response.Write "なし"
			else
				for xIdx=0 to apTempCnt-1
					if xIdx>0 then
						Response.Write "，&nbsp;"
					end if
					Response.Write apTenpoNm(1,xIdx)
				next
			end if%>	</td></tr>
	</table>
	<br>

<%'∞∞∞ 項目追加 05/02/17 S ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞
	if Request("selHaisoBumon")<>"NOSELECT" and Request("selHaisoBumon")<>"0" then
'∞∞∞ 項目追加 05/02/17 S ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞%>
	<table border="1" width="530px" height="1" cellspacing="1" align="center">
	<tr>
	<td bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" height="26px" colspan="2">
		<font color="white">本部発注情報</font></td></tr>	
	<!--在庫単位-->
    <tr>
		<td width="28%" align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">在庫単位</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<%=Request("hidZaikoNM")%></td></tr>
	<!--発注単位-->
    <tr>
		<td width='28%' align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">発注単位</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<%=Request("hidHattyuNM")%></td></tr>
	<!--入数-->
    <tr>
		<td width='28%' align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">入数</font></td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<%=Formatnumber(Request("txtIrisu"),3,-1,0,-1)%></td></tr>
<%'∞∞∞ 項目追加 05/02/17 S ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞%>
	<!--新振替単価開始日-->
	<tr>
	    <td width='28%' align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">新振替単価開始日</font></td>
	    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" align="left">
			<%=cfSetSpaceDate(Request("NewHurikaeDt"))%></td></tr>
<%'∞∞∞ 項目追加 05/02/17 E ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞%>
	<!--振替単価-->
    <tr>
		<td width='28%' align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">振替単価<%=xRdoName(Request("rdotanka"))%></font></td>
		<td noWrap HEIGHT="26px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<%=Formatnumber(cfSetZero(Request("txtHurikae")),2,-1,0,-1)%></td>
<%'∞∞∞ 項目追加 05/02/17 S ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞%>
	<!--新振替単価-->
    <tr>
		<td width='28%' align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">新振替単価<%=xRdoName(Request("rdoNewtanka"))%></font></td>
		<%if Cstr(NewHurikaeFlg)<>"1" Then%>
			<td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
					<%=Formatnumber(cfSetZero(Request("txtNewHurikae")),2,-1,0,-1)%></td>
		<%else%>
			<td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp</td>
		<%end if%>
	</tr>
<%'∞∞∞ 項目追加 05/02/17 E ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞%>
	</table>
	<br>
<%	end if %>

	<%if cint(agintFlg) <> 10 then%>
	<table border="1" width="530px" height="1" cellspacing="1" align="center">
	<!--仕入先-->
	<tr>
	    <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">仕入先</font></td>
		<td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<%=cfSetSpace(Request("hidGGyosyaNM"))%></td></tr>
	<!--業者食材CD-->
	<tr>
	    <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">業者食材CD</font></td>
		<td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<%=cfSetSpace(Request("hidGsyokuzaiCD"))%></td></tr>
	<!--業者食材名称-->
	<tr>
	    <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">業者食材名称</font></td>
		<td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<%=cfSetSpace(Request("hidGGyosyaSyokuzaiNM"))%></td></tr>
	<!--業者食材ｶﾅ名称-->
	<tr>
	    <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">業者食材ｶﾅ名称</font></td>
		<td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<%=cfSetSpace(Request("hidGsyokuzaiKNM"))%></td></tr>
<!-- add-sta 2005/07/29 by H.Abe Rev5.7.29 -->
	<!-- 配送パターン -->
	<tr>
		<td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">配送パターン</font>
		</td>
		<td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<%=cfSetSpace(Request("hidHaisoPatternNm"))%>
		</td>
	</tr>
<!-- add-end 2005/07/29 by H.Abe Rev5.7.29 -->
    <tr>
		<td width="28%" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">&nbsp;</td>	
	<%	select case cint(agintFlg) 
		case DATA_INS_INS%>
			<td width="36%" bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" height="26px">
				<font color="white">承認後</font></td>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" height="26px">
				<font color="white">業者</font></td></tr>
	<%	case DATA_INS_UPD%>
			<td width="36%" bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" height="26px">
				<font color="white">追加承認後</font></td>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" height="26px">
				<font color="white">業者</font></td></tr>
	<%  case DATA_UPD_OLD_ICHIRAN,DATA_UPD_NEW_ICHIRAN,DATA_INS_UPD_ICHIRAN,DATA_UPD_TT_ICHIRAN,DATA_INS_INS_ICHIRAN%>
			<td width="36%" bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" height="26px">
				<font color="white">企業</font></td>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" height="26px">
				<font color="white">業者</font></td></tr>
	<%	case else	%>
			<td width="36%" bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" height="26px">
				<font color="white">承認後</font></td>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" height="26px">
				<font color="white">現状</font></td></tr>
	<%	end select	%>


	<!--新単価開始日-->
	<tr>
	    <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">新単価開始日</font></td>
	    <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<%=cfSetSpaceDate(Request("hidGSinTanka"))%></td>
	    <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<%=cfSetSpaceDate(Request("hidKSinTanka"))%></td></tr>
	<!--本部売価-->
    <tr>
		<td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">本部売価</font></td>
		<td height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" align="right">
			<%=Formatnumber(Request("txtGHTanka"),2,-1,0,-1)%></td>
		<td height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" align="right">
			<%=Formatnumber(Request("hidKHBaika"),2,-1,0,-1)%></td></tr>
	<!--本部新売価-->
    <tr>
		<td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">本部新売価</font></td>
		<td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<%=Formatnumber(Request("txtGNewHTanka"),2,-1,0,-1)%></td>
		<td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<%=Formatnumber(Request("hidKNewHBaika"),2,-1,0,-1)%></td></tr>
	<!--店舗売価-->
    <tr>
	<%	' 現状と承認後で区分が異なっているならば
		If Request("hidGTankaTekiyouKbn") <> Request("hidKTankaTekiyouKbn") Then %>
			<td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">店舗売価</font></td>
			<td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<%=Formatnumber(Request("txtGTTanka"),2,-1,0,-1)%> <%=xDispName(Request("hidGTankaTekiyouKbn"))%></td>
			<td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<%=Formatnumber(Request("hidKTBaika"),2,-1,0,-1)%> <%=xDispName(Request("hidKTankaTekiyouKbn"))%></td>
	<%	Else %>
			<td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">店舗売価<%=xRdoName(Request("hidKTankaTekiyouKbn"))%></font></td>
			<td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<%=Formatnumber(Request("txtGTTanka"),2,-1,0,-1)%></td>
			<td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<%=Formatnumber(Request("hidKTBaika"),2,-1,0,-1)%></td>
	<%	End If %>
	</tr>
	<!--店舗新売価-->
    <tr>
	<% ' 現状と承認後で区分が異なっているならば
		If Request("hidGShinTankaTekiyouKbn") <> Request("hidKShinTankaTekiyouKbn") Then %>
			<td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">店舗新売価</font></td>
			<td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<%=Formatnumber(Request("txtGNewTTanka"),2,-1,0,-1)%> <%=xDispName(Request("hidGShinTankaTekiyouKbn"))%></td>
			<td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<%=Formatnumber(Request("hidKNewTBaika"),2,-1,0,-1)%> <%=xDispName(Request("hidKShinTankaTekiyouKbn"))%></td>
	<%	Else %>
			<td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">店舗新売価<%=xRdoName(Request("hidKShinTankaTekiyouKbn"))%></font></td>
			<td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<%=Formatnumber(Request("txtGNewTTanka"),2,-1,0,-1)%></td>
			<td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<%=Formatnumber(Request("hidKNewTBaika"),2,-1,0,-1)%></td>
	<%	End If %>
	</tr>
	<!--前回新単価開始日-->
	<tr>
	    <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">前回新単価開始日</font></td>
	    <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<%=cfSetSpaceDate(Request("hidGZSinTanka"))%></td>
	    <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<%=cfSetSpaceDate(Request("hidKZSinTanka"))%></td></tr>
	<!--前回本部売価-->
    <tr>
		<td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">前回本部売価</font></td>
		<td height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" align="right">
			<%=Formatnumber(Request("hidGZHBaika"),2,-1,0,-1)%></td>
		<td height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" align="right">
			<%=Formatnumber(Request("hidKZHBaika"),2,-1,0,-1)%></td></tr>
	<!--前回本部新売価-->
    <tr>
		<td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">前回本部新売価</font></td>
		<td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<%=Formatnumber(Request("hidGZNewHBaika"),2,-1,0,-1)%></td>
		<td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<%=Formatnumber(Request("hidKZNewHBaika"),2,-1,0,-1)%></td></tr>
	<!--前回店舗売価-->
    <tr>
		<td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">前回店舗売価</font></td>
		<td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<%=Formatnumber(Request("hidGZTBaika"),2,-1,0,-1)%></td>
		<td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<%=Formatnumber(Request("hidKZTBaika"),2,-1,0,-1)%></td></tr>
	<!--前回店舗新売価-->
    <tr>
		<td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">前回店舗新売価</font></td>
		<td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<%=Formatnumber(Request("hidGZNewTBaika"),2,-1,0,-1)%></td>
		<td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<%=Formatnumber(Request("hidKZNewTBaika"),2,-1,0,-1)%></td></tr>
	<!--単価単位コード-->
    <tr>
		<td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">単価単位</font></td>
		<td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<%=Request("hidGTankaNm")%></td>
		<td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<%=Request("hidKTankaNm")%></td></tr>
	<!--発注単位コード-->
    <tr>
		<td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">発注単位</font></td>
		<td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<%=Request("hidGHTaniNm")%></td>
		<td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<%=Request("hidKHTaniNm")%></td></tr>
	<!--発注入数-->
    <tr>
		<td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">発注入数</font></td>
		<td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<%=Formatnumber(Request("txtGHIrisu"),3,-1,0,-1)%></td>
		<td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<%=Formatnumber(Request("hidKHIrisu"),3,-1,0,-1)%></td></tr>
	<!--消費税区分-->
    <tr>
		<td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">消費税区分</font></td>
		<td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<%=Request("hidGSyohizeiNm")%></td>
		<td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<%=Request("hidKSyohizeiNm")%></td></tr>
	<!--発注区分-->
    <tr>
		<td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">発注区分</font></td>
		<td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<%=Request("hidGhaccyukbnNm")%></td>
		<td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<%=Request("hidKhaccyukbnNm")%></td></tr>
		<!--物流区分-->
    <tr>
		<td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">物流区分</font></td>
		<td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<%=Request("hidGButuryuNM")%></td>
		<td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<%=Request("hidKButuryuNM")%></td></tr>
	<!--諸口区分-->
    <tr>
		<td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">諸口区分</font></td>
		<td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<%=Request("hidGSyokutiNm")%></td>
		<td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<%=Request("hidKSyokutiNm")%></td></tr>
	<!--相場品区分-->
    <tr>
		<td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">相場品区分</font></td>
		<td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<%=Request("hidGSoubahinNm")%></td>
		<td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<%=Request("hidKSoubahinNm")%></td></tr>

	<%end if%>
	</table>
	<br>
	<%'◆◆ここまで確認項目↑↑↑◆◆%>
	</td></tr>
</table>
<%'●●メッセージ及び確認項目↑↑↑●●%>

	<center>
<%'●●ボタン及びhidden項目↓↓↓●●%>
 	<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
	<%'◆◆ここからhidden項目↓↓↓◆◆%>
	<!--共通情報-->
	<input type="hidden" name="hidPhase"  value="<%=agintFlg%>">
	<input type="hidden" name="hidUpdate" value="1">
	  
	<!--企業情報-->
	<input type="hidden" name="hidSyokuzaiCd"		value="<%=Request("hidSyokuzaiCd")%>">
	<input type="hidden" name="txtSyokuzaiNM"		value="<%=Request("txtSyokuzaiNM")%>">
	<input type="hidden" name="txtSyokuzaiKanaNM"	value="<%=Request("txtSyokuzaiKanaNM")%>">
	<input type="hidden" name="hidSyokuzaiNM"		value="<%=Request("hidSyokuzaiNM")%>">
	<input type="hidden" name="hidSyokuzaiKanaNm"	value="<%=Request("hidSyokuzaiKanaNm")%>">
	<input type="hidden" name="hidKikaku"			value="<%=Request("hidKikaku")%>">
	<input type="hidden" name="hidKikakuKana"		value="<%=Request("hidKikakuKana")%>">
	<input type="hidden" name="hidKaishiYMD"		value="<%=Request("hidKaishiYMD")%>">
	<input type="hidden" name="hidSyuryoYMD"		value="<%=Request("hidSyuryoYMD")%>">
	<input type="hidden" name="hidSinSiireYMD"		value="<%=Request("hidSinSiireYMD")%>">
	<input type="hidden" name="selHaisoBumon"		value="<%=Request("selHaisoBumon")%>">
	<input type="hidden" name="selTani"				value="<%=Request("selTani")%>">
	<input type="hidden" name="txtBairitu"			value="<%=FormatNumber(Request("txtBairitu"),3,-1,0,0)%>">
	<input type="hidden" name="txtHaiki"			value="<%=FormatNumber(Request("txtHaiki"),1,-1,0,0)%>">
	<input type="hidden" name="selSiireKBN"			value="<%=Request("selSiireKBN")%>">
	<input type="hidden" name="selKeihiKBN"			value="<%=Request("selKeihiKBN")%>">
	<input type="hidden" name="selTanaban"			value="<%=Request("selTanaban")%>">
	<input type="hidden" name="selGyotaiSyokuzai"	value="<%=Request("selGyotaiSyokuzai")%>">
	<input type="hidden" name="selTenpoSyokuzai"	value="<%=Request("selTenpoSyokuzai")%>">
	<%	'----Rev 10.7.30---------------s%>	
	<input type="hidden" name="hidPbNbKBN"			value="<%=Request("selPbNb")%>">
	<%	'----Rev 10.7.30---------------e%>
	<%'add sta Rev 11.1.11%>
	<input type="hidden" name="hidKShokuCdFlg"		value="<%=Request("hidKShokuCdFlg")%>">　<%'企業食材CDﾌﾗｸﾞ(0:Label表示 1:Text表示)%>
	<input type="hidden" name="hidMstSelGyoutai"	value="<%=Request("hidMstSelGyoutai")%>">
	<input type="hidden" name="hidMstSelTenpo"		value="<%=Request("hidMstSelTenpo")%>">
	<%'add end Rev 11.1.11%>

	<!--配送部門-->
	<input type="hidden" name="selZaiko"	value="<%=Request("selZaiko")%>">
	<input type="hidden" name="selHattyu"	value="<%=Request("selHattyu")%>">
	<input type="hidden" name="txtIrisu"	value="<%=FormatNumber(cfSetZero(Request("txtIrisu")),3,-1,0,0)%>">
	<input type="hidden" name="txtHurikae"	value="<%=FormatNumber(cfSetZero(Request("txtHurikae")),2,-1,0,0)%>">

	<!--業者情報-->
	<input type="hidden" name="hidID"				value="<%=Request("hidID")%>">
	<input type="hidden" name="hidGyosyaCd"			value="<%=Request("hidGyosyaCd")%>">
	<input type="hidden" name="hidGGyosyaNM"		value="<%=Request("hidGGyosyaNM")%>">
	<input type="hidden" name="hidKGyosyaNM"		value="<%=Request("hidKGyosyaNM")%>">
	<input type="hidden" name="hidGGyosyaSyokuzaiNM"value="<%=Request("hidGGyosyaSyokuzaiNM")%>">
	<input type="hidden" name="hidKGyosyaSyokuzaiNM"value="<%=Request("hidKGyosyaSyokuzaiNM")%>">
	<input type="hidden" name="hidKKSyokuzaiNM"		value="<%=Request("hidKKSyokuzaiNM")%>">
	<input type="hidden" name="hidKKSyokuzaiKanaNM" value="<%=Request("hidKKSyokuzaiKanaNM")%>">
	<input type="hidden" name="selDaibunrui"		value="<%=Request("selDaibunrui")%>">
	<input type="hidden" name="selChubunrui"		value="<%=Request("selChubunrui")%>">
	<input type="hidden" name="hidKDaibunruiCd"		value="<%=Request("hidKDaibunruiCd")%>">
	<input type="hidden" name="hidKChubunruiCd"		value="<%=Request("hidKChubunruiCd")%>">
	<input type="hidden" name="hidGSinTanka"		value="<%=Request("hidGSinTanka")%>">
	<input type="hidden" name="hidKSinTanka"		value="<%=Request("hidKSinTanka")%>">
	<input type="hidden" name="txtGHTanka"			value="<%=FormatNumber(Request("txtGHTanka"),2,-1,0,0)%>">
	<input type="hidden" name="hidKHBaika"			value="<%=Request("hidKHBaika")%>">
	<input type="hidden" name="txtGNewHTanka"		value="<%=FormatNumber(Request("txtGNewHTanka"),2,-1,0,0)%>">
	<input type="hidden" name="hidKNewHBaika"		value="<%=Request("hidKNewHBaika")%>">
	<input type="hidden" name="txtGTTanka"			value="<%=FormatNumber(Request("txtGTTanka"),2,-1,0,0)%>">
	<input type="hidden" name="hidKTBaika"			value="<%=Request("hidKTBaika")%>">
	<input type="hidden" name="txtGNewTTanka"		value="<%=FormatNumber(Request("txtGNewTTanka"),2,-1,0,0)%>">
	<input type="hidden" name="hidKNewTBaika"		value="<%=Request("hidKNewTBaika")%>">
	<input type="hidden" name="hidGZSinTanka"		value="<%=Request("hidGZSinTanka")%>">
	<input type="hidden" name="hidKZSinTanka"		value="<%=Request("hidKZSinTanka")%>">
	<input type="hidden" name="hidGZHBaika"			value="<%=Request("hidGZHBaika")%>">
	<input type="hidden" name="hidKZHBaika"			value="<%=Request("hidKZHBaika")%>">
	<input type="hidden" name="hidGZNewHBaika"		value="<%=Request("hidGZNewHBaika")%>">
	<input type="hidden" name="hidKZNewHBaika"		value="<%=Request("hidKZNewHBaika")%>">
	<input type="hidden" name="hidGZTBaika"			value="<%=Request("hidGZTBaika")%>">
	<input type="hidden" name="hidKZTBaika"			value="<%=Request("hidKZTBaika")%>">
	<input type="hidden" name="hidGZNewTBaika"		value="<%=Request("hidGZNewTBaika")%>">
	<input type="hidden" name="hidKZNewTBaika"		value="<%=Request("hidKZNewTBaika")%>">
	<input type="hidden" name="selGHTanka"			value="<%=Request("selGHTanka")%>">
	<input type="hidden" name="selGTTanka"			value="<%=Request("selGTTanka")%>">
	<input type="hidden" name="hidKHTani"			value="<%=Request("hidKHTani")%>">
	<input type="hidden" name="hidKTTani"			value="<%=Request("hidKTTani")%>">
	<input type="hidden" name="hidKHIrisu"			value="<%=Request("hidKHIrisu")%>">
	<input type="hidden" name="txtGHIrisu"			value="<%=FormatNumber(Request("txtGHIrisu"),3,-1,0,0)%>">
	<input type="hidden" name="selGSyohizei"		value="<%=Request("selGSyohizei")%>">
	<input type="hidden" name="hidKSyohizei"		value="<%=Request("hidKSyohizei")%>">
	<input type="hidden" name="hidGSyokuti"			value="<%=Request("hidGSyokuti")%>">
	<input type="hidden" name="hidKSyokuti"			value="<%=Request("hidKSyokuti")%>">
	<input type="hidden" name="selGSoubahin"		value="<%=Request("selGSoubahin")%>">
	<input type="hidden" name="hidKSoubahin"		value="<%=Request("hidKSoubahin")%>">
	<input type="hidden" name="hidGsyokuzaiCD"		value="<%=Request("hidGsyokuzaiCD")%>">
	<input type="hidden" name="hidGsyokuzaiKNM"		value="<%=Request("hidGsyokuzaiKNM")%>">
	<input type="hidden" name="hidKButuryuNM"		value="<%=Request("hidKButuryuNM")%>">
	<input type="hidden" name="hidGButuryuNM"		value="<%=Request("hidGButuryuNM")%>">
	<input type="hidden" name="hidKButuryu"			value="<%=Request("hidKButuryu")%>">
	<input type="hidden" name="hidGButuryu"			value="<%=Request("hidGButuryu")%>">
	<input type="hidden" name="hidHaccyuKbn"		value="<%=Request("hidHaccyuKbn")%>">
	<input type="hidden" name="hidKidouFlg"			value="<%=request("hidKidouFlg")%>">
	<input type="hidden" name="hidIninFlg"			value="<%=request("hidIninFlg")%>">
	<input type="hidden" name="hidKhaccyukbn"		value="<%=request("hidKhaccyukbn")%>">
	<input type="hidden" name="hidGhaccyukbn"		value="<%=request("hidGhaccyukbn")%>">
	<%'∞∞∞ 項目追加 05/02/17 S ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞%>
	<input type="hidden" name="hidHaisoKbn"			value="<%=Request("hidHaisoKbn")%>">
	<%'新振替単価開始日
	Dim xNewHuriDate
	If Request("NewHurikaeDt") <> "" Then
		xNewHuriDate = Right("0000" & Request("NewHurikaeDt"),10)
	Else
		xNewHuriDate = ""
	End If%>
	<input type="hidden" name="NewHurikaeDt"		value="<%=xNewHuriDate%>">
		<input type="hidden" name="hidNewHurikaeDtY"value="<%=Left(xNewHuriDate,4)%>">
		<input type="hidden" name="hidNewHurikaeDtM"value="<%=Mid(xNewHuriDate,6,2)%>">
		<input type="hidden" name="hidNewHurikaeDtD"value="<%=Right(xNewHuriDate,2)%>">
	<input type="hidden" name="hidHurikaeKbn"		value="<%=Request("rdotanka")%>">
	<input type="hidden" name="hidNewHurikaeKbn"	value="<%=Request("rdoNewtanka")%>">
	<input type="hidden" name="txtNewHurikae"		value="<%=FormatNumber(cfSetZero(Request("txtNewHurikae")),2,-1,0,0)%>">
	<%'∞∞∞ 項目追加 05/02/17 E ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞%>
	<!-- add-sta 2005/07/29 by H.Abe Rev5.7.28 -->
	<input type="hidden" name="hidKTankaTekiyouKbn" value="<%= Request("hidKTankaTekiyouKbn") %>">
	<input type="hidden" name="hidGTankaTekiyouKbn" value="<%= Request("hidGTankaTekiyouKbn") %>">
	<input type="hidden" name="hidKShinTankaTekiyouKbn" value="<%= Request("hidKShinTankaTekiyouKbn") %>">
	<input type="hidden" name="hidGShinTankaTekiyouKbn" value="<%= Request("hidGShinTankaTekiyouKbn") %>">
	<input type="hidden" name="selHaisoPattern"		value="<%= Request("selHaisoPattern") %>">
	<input type="hidden" name="hidHaisoPatternCd"	value="<%= Request("hidHaisoPatternCd")%>">
	<input type="hidden" name="hidHaisoPatternNm"	value="<%= Request("hidHaisoPatternNm")%>">
	<!-- add-end 2005/07/29 by H.Abe Rev5.7.28 -->
	<%'add sta Rev 11.1.11	業者取扱開始日/業者取扱終了日を追加%>
	<input type="hidden" name="hidGKaishiYMD"		value="<%=Request("hidGKaishiYMD")%>">
	<input type="hidden" name="hidGSyuryoYMD"		value="<%=Request("hidGSyuryoYMD")%>">
	<%'add end Rev 11.1.11%>
	
	<input type="hidden" name="hidJisyakanri"		value="<%=Request("hidJisyakanri")%>">
	<input type="hidden" name="hidTokusyuFlg"		value="<%=Request("hidTokusyuFlg")%>">
	<%'add 2013/05/27 ロス管理対象区分%>
	<input type="hidden" name="rdoLossKbn"		value="<%=Request("rdoLossKbn")%>">
	
	<input type="hidden" name="hidShohinInfoKanriDispFlg"	value="<%=Request("hidShohinInfoKanriDispFlg")%>">
	<input type="hidden" name="rdoShohinInfoKanriKbn" value="<%=Request("rdoShohinInfoKanriKbn")%>">

	<input type="hidden" name="hidMotoSyokuzaiCdNone" value="<%=Request("hidMotoSyokuzaiCdNone")%>">
		
	<%'◆◆ここまでhidden項目↑↑↑◆◆%>

	
	
 	<tr>
	<td align="center">
		<input type="button" value="<% = agstrButtonNm %>" style="HEIGHT: 25px; WIDTH: 100px" name="btnKoushin2"
		   onclick= "asDisabled();frmKoushin.submit();" name="btnUpd"></td>	  
	<td align=center>
		<input type="button" value="戻る" style="HEIGHT: 25px; WIDTH: 100px" name="btnBack2"
		   onclick= "asDisabled();frmKoushin.hidUpdate.value=0;frmKoushin.hidPhase.value=<%=Request("hidPhase")%>;frmKoushin.submit();"></td></tr>
	</table>
<%'●●ボタン及びhidden項目↑↑↑●●%>

	</form>
</body>
</html>
<%
End sub
%>

<%
Function cfSetSpaceDate(ByVal apstrString)
'************************************************************************
'*  関数名　　: function cfSetSpaceDate()
'*  機能概要　: <TD>にNULLを表示するとき、見た目が悪いので全角スペースに変換する。
'*  　　　　　: 日付が'9999/99/99'のときにも全角スペースに変換する。
'*  引数　　　: ByVal apstrString 比較文字列
'*  戻り値　　: 文字列
'*  備考　　　:
'*  更新履歴　: 2001/05/16 Ver 001 版数を001とする  by 林田
'************************************************************************
	if isnull(apstrString) or apstrString="" or apstrString="9999/99/99" then
		cfSetSpaceDate = "　"
	else
		cfSetSpaceDate = apstrString
	end if
End function

%>

<%
Function cfSetSpaceBaika(ByVal apstrString)
'************************************************************************
'*  関数名　　: function cfSetSpaceBaika()
'*  機能概要　: 更新モードによってスペース表示に変える。
'*  引数　　　: ByVal apstrString 比較文字列
'*  　　　　　: apintMode 更新モード
'*  戻り値　　: 文字列
'*  備考　　　:
'*  更新履歴　: 2001/05/16 Ver 001 版数を001とする  by 林田
'************************************************************************
	if Request("hidPhase")="4" then
		cfSetSpaceBaika = "　"
	else
		cfSetSpaceBaika = Formatnumber(cfSetZero(apstrString),2,-1,0,-1)
	end if
End function
%>

<%
Function afChkTenpoJisseki(ByVal vKigyoCd, ByVal vShokuCd, ByVal vGyoutaiCd, ByVal vTenpoCd, ByVal vShokuKbn, ByRef rJissekiFlg)
'************************************************************************
'*  関数名　　: Function afChkTenpoJisseki()
'*  機能概要　: 使用できない業態・店舗が実績があるかどうかﾁｪｯｸ
'*  引数　　　: ByVal vKigyoCd  :企業CD
'*　　　　　　: ByVal vShokuCd  :食材CD
'*　　　　　　: ByVal vGyoutaiCd:業態CD(ｶﾝﾏ区切り)
'*　　　　　　: ByVal vTenpoCd  :店舗CD(ｶﾝﾏ区切り)
'*　　　　　　: ByVal vShokuKbn :使用食材設定区分(0:業態 ,1:店舗 ,9:複合)
'*　　　　　　: ByRef rJissekiFlg:実績ﾌﾗｸﾞ(0:実績無し 1:実績有り)
'*  戻り値　　: True:ﾁｪｯｸ成功 / False:ﾁｪｯｸ失敗
'*  備考　　　:
'*  更新履歴　: 2011/01/11 Rev 11.1.11 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
Dim xIdx
Dim xBeforeData

	afChkTenpoJisseki = False
	rJissekiFlg = 0
	
	'***** 業態の中に実績があるかﾁｪｯｸ *****
	If vShokuKbn <> 1 And vGyoutaiCd <> "" Then
		'--在庫ﾃﾞｰﾀ------
		xSql = ""
		xSql = xSql & " SELECT TOP 1 G_在庫F.企業CD FROM G_在庫F"
		xSql = xSql & " LEFT JOIN M_店舗"
		xSql = xSql & " ON M_店舗.企業CD = " & vKigyoCd
		xSql = xSql & " AND M_店舗.業態CD IN (" & vGyoutaiCd & ")"
		xSql = xSql & " WHERE G_在庫F.企業CD = " & vKigyoCd
		xSql = xSql & " AND G_在庫F.企業食材CD = '" & vShokuCd & "'"
		xSql = xSql & " AND G_在庫F.店舗CD = M_店舗.店舗CD"
		Select Case cfMkArraySearchData(xSql,xCnt,xData,False)
			Case SQL_NG
			'ｴﾗｰ処理
				Call csOutputLogTxt(err.number, "afChkTenpoJisseki(kakunin.asp)" & "【SQL】" & xSql, "Error","gmf430")
				Call asErrHTML(SQL_NG)
				Exit Function
			Case SQL_SUCCESS
			'ﾃﾞｰﾀ有
				rJissekiFlg = 1
				afChkTenpoJisseki = True
				Exit Function
		End Select
		'--発注ﾃﾞｰﾀ------
		xSql = ""
		xSql = xSql & " SELECT TOP 1 ID FROM H_発注F"
		xSql = xSql & " LEFT JOIN M_店舗"
		xSql = xSql & " ON M_店舗.企業CD = " & vKigyoCd
		xSql = xSql & " AND M_店舗.業態CD IN (" & vGyoutaiCd & ")"
		xSql = xSql & " WHERE H_発注F.企業CD = " & vKigyoCd
		xSql = xSql & " AND H_発注F.企業食材CD = '" & vShokuCd & "'"
		xSql = xSql & " AND H_発注F.店舗CD = M_店舗.店舗CD"
		Select Case cfMkArraySearchData(xSql,xCnt,xData,False)
			Case SQL_NG
			'ｴﾗｰ処理
				Call csOutputLogTxt(err.number, "afChkTenpoJisseki(kakunin.asp)" & "【SQL】" & xSql, "Error","gmf430")
				Call asErrHTML(SQL_NG)
				Exit Function
			Case SQL_SUCCESS
			'ﾃﾞｰﾀ有
				rJissekiFlg = 1
				afChkTenpoJisseki = True
				Exit Function
		End Select
		'--発注予定ﾃﾞｰﾀ------
		xSql = ""
		xSql = xSql & " SELECT TOP 1 ID FROM H_発注予定F"
		xSql = xSql & " LEFT JOIN M_店舗"
		xSql = xSql & " ON M_店舗.企業CD = " & vKigyoCd
		xSql = xSql & " AND M_店舗.業態CD IN (" & vGyoutaiCd & ")"
		xSql = xSql & " WHERE H_発注予定F.企業CD = " & vKigyoCd
		xSql = xSql & " AND H_発注予定F.企業食材CD = '" & vShokuCd & "'"
		xSql = xSql & " AND H_発注予定F.店舗CD = M_店舗.店舗CD"
		Select Case cfMkArraySearchData(xSql,xCnt,xData,False)
			Case SQL_NG
			'ｴﾗｰ処理
				Call csOutputLogTxt(err.number, "afChkTenpoJisseki(kakunin.asp)" & "【SQL】" & xSql, "Error","gmf430")
				Call asErrHTML(SQL_NG)
				Exit Function
			Case SQL_SUCCESS
			'ﾃﾞｰﾀ有
				rJissekiFlg = 1
				afChkTenpoJisseki = True
				Exit Function
		End Select
		'--仕入伝票ﾃﾞｰﾀ------
		xSql = ""
		xSql = xSql & " SELECT TOP 1 S_仕入伝票HF.企業CD FROM S_仕入伝票HF"
		xSql = xSql & " INNER JOIN S_仕入伝票MF"
		xSql = xSql & " ON S_仕入伝票HF.企業CD = S_仕入伝票MF.企業CD"
		xSql = xSql & " AND S_仕入伝票HF.企業伝票番号 = S_仕入伝票MF.企業伝票番号"
		xSql = xSql & " LEFT JOIN M_店舗"
		xSql = xSql & " ON M_店舗.企業CD = " & vKigyoCd
		xSql = xSql & " AND M_店舗.業態CD IN (" & vGyoutaiCd & ")"
		xSql = xSql & " WHERE S_仕入伝票HF.企業CD = " & vKigyoCd
		xSql = xSql & " AND S_仕入伝票MF.企業食材CD = '" & vShokuCd & "'"
		xSql = xSql & " AND S_仕入伝票HF.店舗CD = M_店舗.店舗CD"
		Select Case cfMkArraySearchData(xSql,xCnt,xData,False)
			Case SQL_NG
			'ｴﾗｰ処理
				Call csOutputLogTxt(err.number, "afChkTenpoJisseki(kakunin.asp)" & "【SQL】" & xSql, "Error","gmf430")
				Call asErrHTML(SQL_NG)
				Exit Function
			Case SQL_SUCCESS
			'ﾃﾞｰﾀ有
				rJissekiFlg = 1
				afChkTenpoJisseki = True
				Exit Function
		End Select
	End If

	'***** 店舗の中に実績があるかﾁｪｯｸ *****
	If vShokuKbn <> 0 And vTenpoCd <> "" Then
		'--在庫ﾃﾞｰﾀ------
		xSql = ""
		xSql = xSql & " SELECT TOP 1 G_在庫F.企業CD FROM G_在庫F"
		xSql = xSql & " WHERE G_在庫F.企業CD = " & vKigyoCd
		xSql = xSql & " AND G_在庫F.企業食材CD = '" & vShokuCd & "'"
		xSql = xSql & " AND G_在庫F.店舗CD IN (" & vTenpoCd & ")"
		Select Case cfMkArraySearchData(xSql,xCnt,xData,False)
			Case SQL_NG
			'ｴﾗｰ処理
				Call csOutputLogTxt(err.number, "afChkTenpoJisseki(kakunin.asp)" & "【SQL】" & xSql, "Error","gmf430")
				Call asErrHTML(SQL_NG)
				Exit Function
			Case SQL_SUCCESS
			'ﾃﾞｰﾀ有
				rJissekiFlg = 1
				afChkTenpoJisseki = True
				Exit Function
		End Select
		'--発注ﾃﾞｰﾀ------
		xSql = ""
		xSql = xSql & " SELECT TOP 1 ID FROM H_発注F"
		xSql = xSql & " WHERE H_発注F.企業CD = " & vKigyoCd
		xSql = xSql & " AND H_発注F.企業食材CD = '" & vShokuCd & "'"
		xSql = xSql & " AND H_発注F.店舗CD IN (" & vTenpoCd & ")"
		Select Case cfMkArraySearchData(xSql,xCnt,xData,False)
			Case SQL_NG
			'ｴﾗｰ処理
				Call csOutputLogTxt(err.number, "afChkTenpoJisseki(kakunin.asp)" & "【SQL】" & xSql, "Error","gmf430")
				Call asErrHTML(SQL_NG)
				Exit Function
			Case SQL_SUCCESS
			'ﾃﾞｰﾀ有
				rJissekiFlg = 1
				afChkTenpoJisseki = True
				Exit Function
		End Select
		'--発注予定ﾃﾞｰﾀ------
		xSql = ""
		xSql = xSql & " SELECT TOP 1 ID FROM H_発注予定F"
		xSql = xSql & " WHERE H_発注予定F.企業CD = " & vKigyoCd
		xSql = xSql & " AND H_発注予定F.企業食材CD = '" & vShokuCd & "'"
		xSql = xSql & " AND H_発注予定F.店舗CD IN (" & vTenpoCd & ")"
		Select Case cfMkArraySearchData(xSql,xCnt,xData,False)
			Case SQL_NG
			'ｴﾗｰ処理
				Call csOutputLogTxt(err.number, "afChkTenpoJisseki(kakunin.asp)" & "【SQL】" & xSql, "Error","gmf430")
				Call asErrHTML(SQL_NG)
				Exit Function
			Case SQL_SUCCESS
			'ﾃﾞｰﾀ有
				rJissekiFlg = 1
				afChkTenpoJisseki = True
				Exit Function
		End Select
		'--仕入伝票ﾃﾞｰﾀ------
		xSql = ""
		xSql = xSql & " SELECT TOP 1 S_仕入伝票HF.企業CD FROM S_仕入伝票HF"
		xSql = xSql & " INNER JOIN S_仕入伝票MF"
		xSql = xSql & " ON S_仕入伝票HF.企業CD = S_仕入伝票MF.企業CD"
		xSql = xSql & " AND S_仕入伝票HF.企業伝票番号 = S_仕入伝票MF.企業伝票番号"
		xSql = xSql & " WHERE S_仕入伝票HF.企業CD = " & vKigyoCd
		xSql = xSql & " AND S_仕入伝票MF.企業食材CD = '" & vShokuCd & "'"
		xSql = xSql & " AND S_仕入伝票HF.店舗CD IN (" & vTenpoCd & ")"
		Select Case cfMkArraySearchData(xSql,xCnt,xData,False)
			Case SQL_NG
			'ｴﾗｰ処理
				Call csOutputLogTxt(err.number, "afChkTenpoJisseki(kakunin.asp)" & "【SQL】" & xSql, "Error","gmf430")
				Call asErrHTML(SQL_NG)
				Exit Function
			Case SQL_SUCCESS
			'ﾃﾞｰﾀ有
				rJissekiFlg = 1
				afChkTenpoJisseki = True
				Exit Function
		End Select
	End If	
	
	afChkTenpoJisseki = True

End Function
%>

<%
Sub asErrHTML(ByVal vErrCd)
'************************************************************************
'*  関数名　　: asErrHTML() 
'*  機能概要　: ｴﾗｰ時html作成
'*  引数　　　: vErrCd:ｴﾗｰｺｰﾄﾞ
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/01/11 Rev 11.1.11 新規作成 by 神田
'************************************************************************
Dim xErrMsg
			
	Select Case clng(vErrCd)
		Case SQL_DATA_NONE

		Case SQL_NG
			xErrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
			
		Case DATA_DELETE

		Case SQL_SUCCESS

	End Select
%>
<body>
	<form action="Javascript:window.close();" method="POST" name="frmClose" target="_parent" onsubmit="return false">
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%">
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
End sub
%>

<%
Function afGetHKihonDate()
'************************************************************************
'*  関数名		: Function afGetHKihonDate()
'*  機能概要	: 発注基本データ取得
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		: 
'*　更新履歴　　: 2013/02/05 Rev 13.2.5  項目『自社管理項目』追加 by 渡邉
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
	
	afGetHKihonDate = False
	
	'M_発注基本
	xSql = ""
	xSql = xSql & "SELECT ISNULL(食材特殊フォーマット使用フラグ,0)"
	xSql = xSql & "  FROM M_発注基本"
	xSql = xSql & " WHERE 企業CD=" & SESSION("WK_ComCD")
	
		'SQL実行
	Select Case cfMkArraySearchData(xSql,xCnt,xData,False)
		case SQL_DATA_NONE
			apintTokusyuFlg = 0
		case SQL_NG
			call asDispHTML(SQL_NG)
			call csOutputLogTxt(err.number & err.Description, "afGetHKihonDate(kakunin.asp)" & xSql, "Error","gmf430")
			exit Function
		Case SQL_SUCCESS
			apintTokusyuFlg = Cint(xData(0,0))
	end select
		
	'正常終了
	afGetHKihonDate = True
	
End Function
%>