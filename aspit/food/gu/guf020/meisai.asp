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
'*  ファイル名      : meisai.asp
'*  版数            : 008
'*  機能概要        : 売掛伝票明細情報を表示
'*  備考            :
'*  更新履歴        : 2001/01/23 Ver 001 版数を001とする  by 林田
'*                  : 2001/05/02 Ver 002 出荷金額・買掛金額・差異金額の位置変更　by 田中
'*                  : 2001/11/05 Ver 003 返品伝票の表示修正　by 山村
'*                  : 2006/10/24 Ver 6.10.24 違算消込機能追加 by T.Yoshimura
'*                  : 2010/07/27 Ver 10.7.27 金額表示区分追加　by 樋野
'*  　　　　　　    : 2011/09/20 Rev 11.9.20 金額非表示対応 by y.ikematsu
'*  　　　　　　　  : 2019/05/27 Rev 19.5.27 No.18_015 軽減税率対応(s-57) by 石川
'*				    : 2024/01/11 Rev 24.1.11 V2A9-861トーホー様買掛システム（2次フェーズ）（s-1263） by 村山
'*				    : 2024/11/20 Rev 24.11.20 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257）by 横尾
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELLING_STYLESHEET %>">
<title>売掛明細照合</title>
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
</head>

<%
Const USE_TIMER = False	'性能調査有効フラグ
'グローバル定数定義
Const TABLE_WIDTH = "780px"
Const COL1_WIDTH = "70px"
Const COL2_WIDTH = "70px"
Const COL3_WIDTH = "80px"
Const COL4_WIDTH = "333px"
Const COL5_WIDTH = "141px"
Const COL6_WIDTH = "80px"
Const COL7_WIDTH = "80px"
Const COL8_WIDTH = "60px"
Const COL9_WIDTH = "60px"
Const COL10_WIDTH = "70px"
Const COL11_WIDTH = "70px"
Const COL12_WIDTH = "100px"
Const COL13_WIDTH = "80px"
Const COL14_WIDTH = "80px"
Const COL15_WIDTH = "100px"
Const COL16_WIDTH = "100px"

'グローバル変数定義
Dim agstrKigyo		'企業コード
Dim agstrTenpo		'店舗コード
Dim agstrSiire		'仕入先コード
Dim agstrDenpyoNo	'伝票番号
Dim agstrKingakuKbn	'金額表示区分
Dim agstrTblData()	'検索結果データ(売掛明細照合)
' --- add sta Rev 11.9.20 ---
Dim apstrKingakuHyojiFlg '金額表示ﾌﾗｸﾞ
' --- add end Rev 11.9.20 ---
Dim agintReducedTaxStartFlg '軽減税率開始ﾌﾗｸﾞ
' --- add end Rev 24.1.11 ---
Dim agintChoaiFlg       '帳合フラグ
Dim agstrJuchuShiire    '受注仕入先コード

	Call asTimerHtmlCommentStart
	Call asMain
	Call asTimerHtmlCommentEnd

Sub asMain()
'************************************************************************
'*  関数名      : Sub asMain()
'*  版数        : 006
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2001/01/23 Ver 001 版数を001とする  by 林田
'*              : 2001/04/13 金額の編集を追加(返品の場合)  by 林田
'*              : 2006/10/13 Ver 6.10.13 違算消込機能追加 by T.Yoshimura
'*              : 2010/07/27 Ver 10.7.27 金額表示区分追加 by 樋野
'*  　　　　　　: 2011/09/20 Rev 11.9.20 金額非表示対応 by y.ikematsu
'*				: 2024/01/11 Rev 24.1.11 V2A9-861トーホー様買掛システム（2次フェーズ）（s-1263） by 村山
'************************************************************************
Dim xSql
Dim xRecCont
Dim xIdx
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ １．セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ２．Session/Request変数取得
	agstrKigyo = Request("KigyoCD")
	agstrTenpo = Request("TenpoCD")
	agstrSiire = Session("wk_ComCD")
	agstrDenpyoNo = Request("DenpyoNo")
	agstrKingakuKbn = Request("KingakuKbn")
	if agstrKingakuKbn = "" then
		agstrKingakuKbn = 0
	end if
    if Request("isChoai") = "1" then
        agintChoaiFlg = 1
    else
        agintChoaiFlg = 0
    end if
    agstrJuchuShiire = Request("juchuShiiresakiCD")
' --- add sta Rev 11.9.20 ---
	apstrKingakuHyojiFlg = Request("KingakuHyoji")
' --- add end Rev 11.9.20 ---
	
	If Request("hidPhase") = 1 Then
		'@@@@@@@@@@@@@@@@@@@@@@ ３-1．違算消込
		If Not(afExecIsanTorikeshi(CLng(agstrKigyo),CLng(agstrDenpyoNo))) Then
			Exit Sub
		End If
		
		'@@@@@@@@@@@@@@@@@@@@@@ ３-2．結果表示
		Call asDisplayMsg(2)
		Exit Sub
	Else
		'@@@@@@@@@@@@@@@@@@@@@@ ４-1．売掛明細照合
		asTimeCheckPoint("売掛明細照合前")
        Dim xShiireCD
        if agintChoaiFlg = 1 then
            xShiireCD = CLng(agstrJuchuShiire)
        else
            xShiireCD = CLng(agstrSiire)
        end if

		xSql = afGetMeisaiShougouSQL(CLng(agstrKigyo),CLng(agstrTenpo),xShiireCD,CLng(agstrDenpyoNo))
		'検索データの取得
		'Response.Write vbCRLF & "<textarea name=""debug"" cols=""60"" rows=""8"">" & xSql & "</textarea>"
		'Response.End
		Select Case cfMkArraySearchData(xSql, xRecCont, agstrTblData, True)
		Case SQL_DATA_NONE,SQL_DATA_DEL
			'データ無し処理
			Call asDisplayMsg(1)
			Exit Sub
		Case SQL_NG
			Call csOutputLogTxt(err.number, "asMain(meisai.asp):" & err.Description & "【SQL】" & xSql , "Error", "GUF020")
			Call asDisplayMsg(99)
			Exit Sub
		End Select
		asTimeCheckPoint("売掛明細照合後")

        '軽減税率開始フラグを設定
        agintReducedTaxStartFlg = agstrTblData(18,0)
		
		'@@@@@@@@@@@@@@@@@@@@@@ ４-2．金額を編集する
		For xIdx=0 To UBound(agstrTblData,2)
			If agstrTblData(13,xIdx) = "1" Then
				'伝票区分が返品の場合はマイナス表示する
				agstrTblData(9,xIdx)  = Ccur(cfSetZero(agstrTblData(9,xIdx))) * (-1)
				agstrTblData(10,xIdx) = Ccur(cfSetZero(agstrTblData(10,xIdx))) * (-1)
				agstrTblData(4,xIdx)  = Ccur(cfSetZero(agstrTblData(4,xIdx))) * (-1)
				agstrTblData(5,xIdx) = Ccur(cfSetZero(agstrTblData(5,xIdx))) * (-1)
			End If
		Next
		
		'@@@@@@@@@@@@@@@@@@@@@@ ４-3．画面出力
		Call asCreate_HTML
		
	End If
	
End Sub


Sub asCreate_HTML()
'************************************************************************
'*  関数名      : asCreate_HTML()
'*  版数        : 001
'*  機能概要    : 画面表示HTML
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2001/01/23 Ver 001 版数を001とする  by 林田
'*              : 2006/10/24 Ver 6.10.24 違算消込機能追加 by T.Yoshimura
'*  　　　　　　: 2011/09/20 Rev 11.9.20 金額非表示対応 by y.ikematsu
'*              : 2019/05/21 Rev 19.05.21 No.18_015 軽減税率対応(s-57) by 石川
'************************************************************************
Dim xIdx	'ループカウンタ
Dim aplngSyukka		'出荷金額
Dim aplngKaikake	'買掛金額
%>
<body>
	<form method="post" name="Kakunin" target="fraMeisai" onsubmit="return false">
	<!--ボタン・件数部-->
	<table WIDTH="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr>
		<td width="30%">
			&nbsp;
		</td>
		<td width="50%" align="center">
		<table width="200px" BORDER="1" CELLSPACING="0" CELLPADDING="0"
		 BORDERCOLOR="<% = SELLING_TABLE_BORDERCOLOR %>"
		 BORDERCOLORDARK="<% = SELLING_TABLE_BORDERCOLORDARK %>"
		 BORDERCOLORLIGHT="<% = SELLING_TABLE_BORDERCOLORLIGHT %>">
		<tr HEIGHT="21px">
			<td ALIGN="center" BGCOLOR="<% = SELLING_TABLE_TITLE %>" NOWRAP>
				<font color="white">件数：</font>
				<font color="white"><strong><% = CLng(UBound(agstrTblData,2)) + 1 %></strong></font>
				<font color="white">件	</font>
			</td>
		</tr>
		</table>
		</td>
		<td width="20%">
			&nbsp;
		</td>
	</tr>
	</table>
	
	<table BORDER="1" CELLSPACING="1" CELLPADDING="2"
	 BORDERCOLOR="<% = SELLING_TABLE_BORDERCOLOR %>"
	 BORDERCOLORDARK="<% = SELLING_TABLE_BORDERCOLORDARK %>"
	 BORDERCOLORLIGHT="<% = SELLING_TABLE_BORDERCOLORLIGHT %>">
	<tr HEIGHT="26px">
		<td WIDTH="<% = COL1_WIDTH %>" ALIGN="center" BGCOLOR="<% = SELLING_TABLE_TITLE %>" NOWRAP>
			<font color="white">出荷金額</font>
		</td>
		<td WIDTH="<% = COL2_WIDTH %>" ALIGN="center" BGCOLOR="<% = SELLING_TABLE_TITLE %>" NOWRAP>
			<font color="white">買掛金額</font>
		</td>
		<td WIDTH="<% = COL3_WIDTH %>" ALIGN="center" BGCOLOR="<% = SELLING_TABLE_TITLE %>" NOWRAP>
			<font color="white">差異金額</font>
		</td>
		<td WIDTH="<% = COL4_WIDTH %>" ALIGN="center" BGCOLOR="<% = SELLING_TABLE_TITLE %>" NOWRAP>
			<font color="white">食材名</font>
		</td>
		<td WIDTH="<% = COL5_WIDTH %>" ALIGN="center" BGCOLOR="<% = SELLING_TABLE_TITLE %>" NOWRAP>
			<font color="white">規格</font>
		</td>
		<td WIDTH="<% = COL6_WIDTH %>" ALIGN="center" BGCOLOR="<% = SELLING_TABLE_TITLE %>" NOWRAP>
			<font color="white">出荷量</font>
		</td>
		<td WIDTH="<% = COL7_WIDTH %>" ALIGN="center" BGCOLOR="<% = SELLING_TABLE_TITLE %>" NOWRAP>
			<font color="white">買掛量</font>
		</td>
		<td WIDTH="<% = COL8_WIDTH %>" ALIGN="center" BGCOLOR="<% = SELLING_TABLE_TITLE %>" NOWRAP>
			<font color="white">単位</font>
		</td>
		<td WIDTH="<% = COL9_WIDTH %>" ALIGN="center" BGCOLOR="<% = SELLING_TABLE_TITLE %>" NOWRAP>
			<font color="white">入数</font>
		</td>
		<td WIDTH="<% = COL10_WIDTH %>" ALIGN="center" BGCOLOR="<% = SELLING_TABLE_TITLE %>" NOWRAP>
			<font color="white">出荷単価</font>
		</td>
		<td WIDTH="<% = COL11_WIDTH %>" ALIGN="center" BGCOLOR="<% = SELLING_TABLE_TITLE %>" NOWRAP>
			<font color="white">買掛単価</font>
		</td>
        <% if cint(Request("hdnOldFlg")) = 0 Then %>
		    <td WIDTH="<% = COL13_WIDTH %>" ALIGN="center" BGCOLOR="<% = SELLING_TABLE_TITLE %>" NOWRAP>
			    <font color="white">出荷税区分</font>
		    </td>
		    <td WIDTH="<% = COL14_WIDTH %>" ALIGN="center" BGCOLOR="<% = SELLING_TABLE_TITLE %>" NOWRAP>
			    <font color="white">買掛税区分</font>
		    </td>
            <% if agintReducedTaxStartFlg = 1 Then %>
		        <td WIDTH="<% = COL15_WIDTH %>" ALIGN="center" BGCOLOR="<% = SELLING_TABLE_TITLE %>" NOWRAP>
			        <font color="white">出荷税率区分</font>
		        </td>
		        <td WIDTH="<% = COL16_WIDTH %>" ALIGN="center" BGCOLOR="<% = SELLING_TABLE_TITLE %>" NOWRAP>
			        <font color="white">買掛税率区分</font>
		        </td>
            <% end if  %>
        <% end if  %>
		<td WIDTH="<% = COL12_WIDTH %>" ALIGN="center" BGCOLOR="<% = SELLING_TABLE_TITLE %>" NOWRAP>
			<font color="white">食材コード</font>
		</td>
	</tr>
<%
	For xIdx = 0 To UBound(agstrTblData,2)
		'出荷金額
		aplngSyukka = cfSetZero(agstrTblData(9,xIdx))
		'買掛金額
		aplngKaikake = cfSetZero(agstrTblData(10,xIdx))
%>	<tr height="15px">
		<!--出荷金額-->
		<td WIDTH="<% = COL1_WIDTH %>" ALIGN="right" BGCOLOR="<% = SELLING_TABLE_FIELD %>" NOWRAP>
<%		' --- upd sta Rev 11.9.20 --- %>
		   <%'= FormatNumber(aplngSyukka,0) %>
<%		   If apstrKingakuHyojiFlg = "1" Then %>
			   &nbsp;
<%		   Else
			   Response.Write FormatNumber(aplngSyukka,0)
		   End If
		' --- upd sta Rev 11.9.20 --- %>
		</td>
		<!--買掛金額-->
		<td WIDTH="<% = COL2_WIDTH %>" ALIGN="right" BGCOLOR="<% = SELLING_TABLE_FIELD %>" NOWRAP>
<%		' --- upd sta Rev 11.9.20 --- %>
			<%'= FormatNumber(aplngKaikake,0) %>
<%		   If apstrKingakuHyojiFlg = "1" Then %>
			   &nbsp;
<%		   Else
			   Response.Write FormatNumber(aplngKaikake,0)
		   End If
			
		' --- upd sta Rev 11.9.20 --- %>
		</td>
		<!--差異金額-->
		<td WIDTH="<% = COL3_WIDTH %>" ALIGN="right" BGCOLOR="<% = SELLING_TABLE_FIELD %>" NOWRAP>
<%		' --- upd sta Rev 11.9.20 --- %>
			<%'= FormatNumber(Clng(aplngSyukka)-Clng(aplngKaikake),0) %>
<%		   If apstrKingakuHyojiFlg = "1" Then %>
			   &nbsp;
<%		   Else
			   Response.Write FormatNumber(Clng(aplngSyukka)-Clng(aplngKaikake),0)
		   End If
		' --- upd sta Rev 11.9.20 --- %>
		</td>
		<!--食材名-->
		<td WIDTH="<% = COL4_WIDTH %>" ALIGN="left" BGCOLOR="<% = SELLING_TABLE_FIELD %>" NOWRAP>
			<%= cfSetSpace(agstrTblData(1,xIdx)) %>
		</td>
		<!--規格-->
		<td WIDTH="<% = COL5_WIDTH %>" ALIGN="left" BGCOLOR="<% = SELLING_TABLE_FIELD %>" NOWRAP>
			<%= cfSetSpace(agstrTblData(2,xIdx)) %>
		</td>
		<!--出荷量-->
		<td WIDTH="<% = COL6_WIDTH %>" ALIGN="right" BGCOLOR="<% = SELLING_TABLE_FIELD %>" NOWRAP>
			<%= FormatNumber(cfSetZero(agstrTblData(4,xIdx)),3,-1,0,-1) %>
		</td>
		<!--買掛量-->
		<td WIDTH="<% = COL7_WIDTH %>" ALIGN="right" BGCOLOR="<% = SELLING_TABLE_FIELD %>" NOWRAP>
			<%= FormatNumber(cfSetZero(agstrTblData(5,xIdx)),3,-1,0,-1) %>
		</td>
		<!--単位-->
		<td WIDTH="<% = COL8_WIDTH %>" ALIGN="left" BGCOLOR="<% = SELLING_TABLE_FIELD %>" NOWRAP>
			<%= cfSetSpace(agstrTblData(6,xIdx)) %>
		</td>
		<!--入数-->
		<td WIDTH="<% = COL9_WIDTH %>" ALIGN="right" BGCOLOR="<% = SELLING_TABLE_FIELD %>" NOWRAP>
			<%= FormatNumber(cfSetZero(agstrTblData(3,xIdx)),3,-1,0,-1) %>
		</td>
		<!--出荷単価-->
		<td WIDTH="<% = COL10_WIDTH %>" ALIGN="right" BGCOLOR="<% = SELLING_TABLE_FIELD %>" NOWRAP>
<%		' --- upd sta Rev 11.9.20 --- %>
			<%'= FormatNumber(cfSetZero(agstrTblData(7,xIdx)),2,-1,0,-1) %>
<%		   If apstrKingakuHyojiFlg = "1" Then %>
			   &nbsp;
<%		   Else
			   Response.Write FormatNumber(cfSetZero(agstrTblData(7,xIdx)),2,-1,0,-1)
		   End If
		' --- upd sta Rev 11.9.20 --- %>
		</td>
		<!--買掛単価-->
		<td WIDTH="<% = COL11_WIDTH %>" ALIGN="right" BGCOLOR="<% = SELLING_TABLE_FIELD %>" NOWRAP>

<%		' --- upd sta Rev 11.9.20 --- %>
			<%'= FormatNumber(cfSetZero(agstrTblData(8,xIdx)),2,-1,0,-1) %>
<%		   If apstrKingakuHyojiFlg = "1" Then %>
			   &nbsp;
<%		   Else
			   Response.Write FormatNumber(cfSetZero(agstrTblData(8,xIdx)),2,-1,0,-1)
		   End If
		' --- upd sta Rev 11.9.20 --- %>
		</td>
        <% if cint(Request("hdnOldFlg")) = 0 Then %>
    		<!--出荷税区分-->
		    <td WIDTH="<% = COL13_WIDTH %>" ALIGN="center" BGCOLOR="<% = SELLING_TABLE_FIELD %>" NOWRAP>
			    &nbsp;<%= agstrTblData(14,xIdx) %>&nbsp;
		    </td>
		    <!--買掛税区分-->
		    <td WIDTH="<% = COL14_WIDTH %>" ALIGN="center" BGCOLOR="<% = SELLING_TABLE_FIELD %>" NOWRAP>
			    &nbsp;<%= agstrTblData(15,xIdx) %>&nbsp;
		    </td>
            <% if agintReducedTaxStartFlg = 1 Then %>
		        <!--出荷税率区分-->
		        <td WIDTH="<% = COL15_WIDTH %>" ALIGN="center" BGCOLOR="<% = SELLING_TABLE_FIELD %>" NOWRAP>
			        &nbsp;<%= agstrTblData(16,xIdx) %>&nbsp;
		        </td>
		        <!--買掛税率区分-->
		        <td WIDTH="<% = COL16_WIDTH %>" ALIGN="center" BGCOLOR="<% = SELLING_TABLE_FIELD %>" NOWRAP>
			        &nbsp;<%= agstrTblData(17,xIdx) %>&nbsp;
		        </td>
            <% end if  %>
        <% end if  %>
		<!--食材コード-->
		<td WIDTH="<% = COL12_WIDTH %>" ALIGN="right" BGCOLOR="<% = SELLING_TABLE_FIELD %>" NOWRAP>
			<%= cfSetSpace(agstrTblData(0,xIdx)) %>
		</td>
	</tr>
<%
	Next
%>	</table>
	</form>
</body>
</html>
<%
End Sub


Function afExecIsanTorikeshi(apintKigyoCd,apintDenpyoNo)
'************************************************************************
'*  関数名      : Function afExecIsanTorikeshi()
'*  版数        : 001
'*  機能概要    : 違算消込の実行
'*  引数        : apintKigyoCd : 企業CD
'*              : apintDenpyoNo : 伝票CD
'*  戻り値      : True:成功、False:失敗
'*  備考        :
'*  更新履歴    : 2006/10/13 Ver 6.10.13 違算消込機能追加 by T.Yoshimura
'*  　　　　　　: 2019/05/27 Rev 19.5.27 No.18_015 軽減税率対応(s-57) by 石川
'************************************************************************
Dim apstrSysDate
Dim xSql
Dim xType
Dim xRecCont

On error resume next

	afExecIsanTorikeshi = False
	
	apstrSysDate = cfSetDatetime()
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ DB接続
	If Not(cfConnectDatabase) Then
		Call asDisplayMsg(90)
		Exit Function
	End If
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ テーブル存在チェック
	xSql = "SELECT CASE WHEN S_仕入伝票HF.企業伝票番号 IS NULL"
	xSql = xSql & " THEN (CASE WHEN S_売上伝票HF.企業伝票番号 IS NULL THEN 0 ELSE 1 END)"
	xSql = xSql & " ELSE (CASE WHEN S_売上伝票HF.企業伝票番号 IS NULL THEN 2 ELSE 3 END) END"
	xSql = xSql & " FROM (SELECT 企業CD,企業伝票番号 FROM S_仕入伝票HF"
	xSql = xSql & " WHERE 企業CD=" & apintKigyoCd & " AND 企業伝票番号=" & apintDenpyoNo
	xSql = xSql & ") AS S_仕入伝票HF"
	xSql = xSql & " LEFT JOIN (SELECT 企業CD,企業伝票番号 FROM S_売上伝票HF"
	xSql = xSql & " WHERE 企業CD=" & apintKigyoCd & " AND 企業伝票番号=" & apintDenpyoNo
	xSql = xSql & ") AS S_売上伝票HF"
	xSql = xSql & " ON S_売上伝票HF.企業CD=S_仕入伝票HF.企業CD AND S_売上伝票HF.企業伝票番号=S_仕入伝票HF.企業伝票番号"
	Select Case cfGetSearchData(xSql,xType,False)
	Case SQL_DATA_NONE
		'未検品の伝票は違算消込できません
'		Response.Write "<!--" & xSql & "-->"
		Call asDisplayMsg(3)
		Call cfCloseDatabase
		Exit Function
	Case SQL_NG
		Call csOutputLogTxt(err.number, "afExecIsanTorikeshi(meisai.asp):" & err.Description & "【SQL】" & xSql , "Error", "GUF020")
		Call asDisplayMsg(91)
		Call cfCloseDatabase
		Exit Function
	End Select
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ タイプ別処理
	Select Case CInt(xType)
	Case 0,1	'未検品
		'未検品の伝票は違算消込できません
		'ロジック上未到達（フェイルセーフ）
		Call asDisplayMsg(3)
		Call cfCloseDatabase
		Exit Function
	Case 2	'未出荷
		'ロジック上未到達（フェイルセーフ）
		Call asDisplayMsg(3)
		Call cfCloseDatabase
		Exit Function
	Case 3	'双方確定済み
		objConn.BeginTrans
		
		'S_売上伝票MFの更新（削除＆挿入）
		xSql = "DELETE FROM S_売上伝票MF WHERE 企業CD=" & apintKigyoCd & " AND 企業伝票番号=" & apintDenpyoNo
		objConn.EXECUTE xSql,xRecCont
		If err<>0 then
			Call csOutputLogTxt(err.number, "afExecIsanTorikeshi(meisai.asp):" & err.Description & "【SQL】" & xSql , "Error", "GUF020")
			Call asDisplayMsg(92)
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Function
		End If
		
		xSql = "INSERT INTO S_売上伝票MF (企業CD,企業伝票番号,行番号,企業食材CD,業者食材CD"
		xSql = xSql & ",発注数量,出荷数量,売上数量,店舗売上単価,店舗売上金額,売上単価,売上金額"
		xSql = xSql & ",ﾕｰｻﾞID,更新日付"
        xSql = xSql & ",消費税区分,消費税率区分,税抜単価,店舗税抜単価,単価消費税,店舗単価消費税 "
		xSql = xSql & ") SELECT 企業CD,企業伝票番号,行番号,企業食材CD,業者食材CD"
		xSql = xSql & ",発注数量,仕入数量,仕入数量,店舗仕入単価,店舗仕入金額,仕入単価,仕入金額"
		xSql = xSql & ",'" & Session("LogonID") & "','" & apstrSysDate & "'"
        xSql = xSql & ",消費税区分,消費税率区分,税抜単価,店舗税抜単価,単価消費税,店舗単価消費税 "
		xSql = xSql & " FROM S_仕入伝票MF"
		xSql = xSql & " WHERE 企業CD=" & apintKigyoCd & " AND 企業伝票番号=" & apintDenpyoNo
		objConn.EXECUTE xSql,xRecCont
		If err<>0 then
			Call csOutputLogTxt(err.number, "afExecIsanTorikeshi(meisai.asp):" & err.Description & "【SQL】" & xSql , "Error", "GUF020")
			Call asDisplayMsg(93)
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Function
		End If
		
		'S_売上伝票HFの更新
		xSql = "UPDATE S_売上伝票HF SET"
		xSql = xSql & " 売上日=S_仕入伝票HF.精算仕入日"
		xSql = xSql & ",店舗伝票合計金額=S_仕入伝票HF.店舗伝票合計金額"
		xSql = xSql & ",店舗伝票外税対象金額=S_仕入伝票HF.店舗伝票外税対象金額"
		xSql = xSql & ",店舗伝票外税消費税金額=S_仕入伝票HF.店舗伝票外税消費税金額"
		xSql = xSql & ",伝票合計金額=S_仕入伝票HF.伝票合計金額"
		xSql = xSql & ",伝票外税対象金額=S_仕入伝票HF.伝票外税対象金額"
		xSql = xSql & ",伝票外税消費税金額=S_仕入伝票HF.伝票外税消費税金額"
		xSql = xSql & ",ﾕｰｻﾞID='" & Session("LogonID") & "'"
		xSql = xSql & ",更新日付='" & apstrSysDate & "'"
        xSql = xSql & ",返品元年月 = S_仕入伝票HF.返品元年月 "
        xSql = xSql & ",旧税率ﾌﾗｸﾞ = S_仕入伝票HF.旧税率フラグ "
        xSql = xSql & ",店舗伝票外税対象金額_標準税率対象 = S_仕入伝票HF.店舗伝票外税対象金額_標準税率対象 "
        xSql = xSql & ",店舗伝票外税対象金額_軽減税率対象 = S_仕入伝票HF.店舗伝票外税対象金額_軽減税率対象 "
        xSql = xSql & ",店舗伝票外税消費税金額_標準税率対象 = S_仕入伝票HF.店舗伝票外税消費税金額_標準税率対象 "
        xSql = xSql & ",店舗伝票外税消費税金額_軽減税率対象 = S_仕入伝票HF.店舗伝票外税消費税金額_軽減税率対象 "
        xSql = xSql & ",伝票外税対象金額_標準税率対象 = S_仕入伝票HF.伝票外税対象金額_標準税率対象 "
        xSql = xSql & ",伝票外税対象金額_軽減税率対象 = S_仕入伝票HF.伝票外税対象金額_軽減税率対象 "
        xSql = xSql & ",伝票外税消費税金額_標準税率対象 = S_仕入伝票HF.伝票外税消費税金額_標準税率対象 "
        xSql = xSql & ",伝票外税消費税金額_軽減税率対象 = S_仕入伝票HF.伝票外税消費税金額_軽減税率対象 "
		xSql = xSql & " FROM S_仕入伝票HF"
		xSql = xSql & " WHERE S_仕入伝票HF.企業CD=S_売上伝票HF.企業CD"
		xSql = xSql & " AND S_仕入伝票HF.企業伝票番号=S_売上伝票HF.企業伝票番号"
		xSql = xSql & " AND S_売上伝票HF.企業CD=" & apintKigyoCd
		xSql = xSql & " AND S_売上伝票HF.企業伝票番号=" & apintDenpyoNo
		objConn.EXECUTE xSql,xRecCont
		If err<>0 then
			Call csOutputLogTxt(err.number, "afExecIsanTorikeshi(meisai.asp):" & err.Description & "【SQL】" & xSql , "Error", "GUF020")
			Call asDisplayMsg(94)
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Function
		End If
				
		'S_売上伝票ｻﾌﾞHFの更新
		xSql = "UPDATE S_売上伝票ｻﾌﾞHF SET"
        xSql = xSql & " 配送ﾊﾟﾀｰﾝCD = S_仕入伝票ｻﾌﾞHF.配送ﾊﾟﾀｰﾝCD "
        xSql = xSql & ",消費税率 = S_仕入伝票ｻﾌﾞHF.消費税率 "
        xSql = xSql & ",伝票内税消費税金額 = S_仕入伝票ｻﾌﾞHF.伝票内税消費税金額 "
        xSql = xSql & ",店舗伝票内税消費税金額 = S_仕入伝票ｻﾌﾞHF.店舗伝票内税消費税金額 "
        xSql = xSql & ",ﾕｰｻﾞID = S_仕入伝票ｻﾌﾞHF.ﾕｰｻﾞID "
        xSql = xSql & ",更新日付 = S_仕入伝票ｻﾌﾞHF.更新日付 "
        xSql = xSql & ",消費税率_軽減 = S_仕入伝票ｻﾌﾞHF.消費税率_軽減 "
        xSql = xSql & ",店舗伝票内税対象金額 = S_仕入伝票ｻﾌﾞHF.店舗伝票内税対象金額 "
        xSql = xSql & ",店舗伝票内税対象金額_標準税率対象 = S_仕入伝票ｻﾌﾞHF.店舗伝票内税対象金額_標準税率対象 "
        xSql = xSql & ",店舗伝票内税対象金額_軽減税率対象 = S_仕入伝票ｻﾌﾞHF.店舗伝票内税対象金額_軽減税率対象 "
        xSql = xSql & ",店舗伝票内税消費税金額_標準税率対象 = S_仕入伝票ｻﾌﾞHF.店舗伝票内税消費税金額_標準税率対象 "
        xSql = xSql & ",店舗伝票内税消費税金額_軽減税率対象 = S_仕入伝票ｻﾌﾞHF.店舗伝票内税消費税金額_軽減税率対象 "
        xSql = xSql & ",伝票内税対象金額 = S_仕入伝票ｻﾌﾞHF.伝票内税対象金額 "
        xSql = xSql & ",伝票内税対象金額_標準税率対象 = S_仕入伝票ｻﾌﾞHF.伝票内税対象金額_標準税率対象 "
        xSql = xSql & ",伝票内税対象金額_軽減税率対象 = S_仕入伝票ｻﾌﾞHF.伝票内税対象金額_軽減税率対象 "
        xSql = xSql & ",伝票内税消費税金額_標準税率対象 = S_仕入伝票ｻﾌﾞHF.伝票内税消費税金額_標準税率対象 "
        xSql = xSql & ",伝票内税消費税金額_軽減税率対象 = S_仕入伝票ｻﾌﾞHF.伝票内税消費税金額_軽減税率対象 "
        xSql = xSql & ",伝票非課税対象金額 = S_仕入伝票ｻﾌﾞHF.伝票非課税対象金額 "
        xSql = xSql & ",店舗伝票非課税対象金額 = S_仕入伝票ｻﾌﾞHF.店舗伝票非課税対象金額 "
		xSql = xSql & " FROM S_仕入伝票ｻﾌﾞHF"
		xSql = xSql & " WHERE S_仕入伝票ｻﾌﾞHF.企業CD=S_売上伝票ｻﾌﾞHF.企業CD"
		xSql = xSql & " AND S_仕入伝票ｻﾌﾞHF.企業伝票番号=S_売上伝票ｻﾌﾞHF.企業伝票番号"
		xSql = xSql & " AND S_売上伝票ｻﾌﾞHF.企業CD=" & apintKigyoCd
		xSql = xSql & " AND S_売上伝票ｻﾌﾞHF.企業伝票番号=" & apintDenpyoNo
		objConn.EXECUTE xSql,xRecCont
		If err<>0 then
			Call csOutputLogTxt(err.number, "afExecIsanTorikeshi(meisai.asp):" & err.Description & "【SQL】" & xSql , "Error", "GUF020")
			Call asDisplayMsg(94)
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Function
		End If

		xSql = "UPDATE S_入出荷予定伝票MF SET"
		xSql = xSql & " 出荷数量=S_仕入伝票MF.仕入数量"
		xSql = xSql & ",仕入数量=S_仕入伝票MF.仕入数量"
		xSql = xSql & ",店舗仕入単価=S_仕入伝票MF.店舗仕入単価"
		xSql = xSql & ",店舗仕入金額=S_仕入伝票MF.店舗仕入金額"
		xSql = xSql & ",仕入単価=S_仕入伝票MF.仕入単価"
		xSql = xSql & ",仕入金額=S_仕入伝票MF.仕入金額"
		xSql = xSql & ",ﾕｰｻﾞID='" & Session("LogonID") & "'"
		xSql = xSql & ",更新日付='" & apstrSysDate & "'"
        xSql = xSql & ",消費税区分=S_仕入伝票MF.消費税区分 "
        xSql = xSql & ",消費税率区分=S_仕入伝票MF.消費税率区分 "
        xSql = xSql & ",税抜単価=S_仕入伝票MF.税抜単価 "
        xSql = xSql & ",店舗税抜単価=S_仕入伝票MF.店舗税抜単価 "
        xSql = xSql & ",単価消費税=S_仕入伝票MF.単価消費税 "
        xSql = xSql & ",店舗単価消費税=S_仕入伝票MF.店舗単価消費税 "
		xSql = xSql & " FROM S_入出荷予定伝票MF"
		xSql = xSql & " LEFT JOIN S_仕入伝票MF"
		xSql = xSql & " ON S_入出荷予定伝票MF.企業CD=S_仕入伝票MF.企業CD"
		xSql = xSql & " AND S_入出荷予定伝票MF.企業伝票番号=S_仕入伝票MF.企業伝票番号"
		xSql = xSql & " AND S_入出荷予定伝票MF.行番号=S_仕入伝票MF.行番号"
		xSql = xSql & " WHERE S_入出荷予定伝票MF.企業CD=" & apintKigyoCd
		xSql = xSql & " AND S_入出荷予定伝票MF.企業伝票番号=" & apintDenpyoNo
		objConn.EXECUTE xSql,xRecCont
		If err<>0 then
			Call csOutputLogTxt(err.number, "afExecIsanTorikeshi(meisai.asp):" & err.Description & "【SQL】" & xSql , "Error", "GUF020")
			Call asDisplayMsg(96)
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Function
		End If
		
		'S_入出荷予定伝票HFの更新
		xSql = "UPDATE S_入出荷予定伝票HF SET"
		xSql = xSql & " 精算仕入日=S_仕入伝票HF.精算仕入日"
		xSql = xSql & ",店舗伝票合計金額=S_仕入伝票HF.店舗伝票合計金額"
		xSql = xSql & ",店舗伝票外税対象金額=S_仕入伝票HF.店舗伝票外税対象金額"
		xSql = xSql & ",店舗伝票外税消費税金額=S_仕入伝票HF.店舗伝票外税消費税金額"
		xSql = xSql & ",伝票合計金額=S_仕入伝票HF.伝票合計金額"
		xSql = xSql & ",伝票外税対象金額=S_仕入伝票HF.伝票外税対象金額"
		xSql = xSql & ",伝票外税消費税金額=S_仕入伝票HF.伝票外税消費税金額"
		xSql = xSql & ",ﾕｰｻﾞID='" & Session("LogonID") & "'"
		xSql = xSql & ",更新日付='" & apstrSysDate & "'"
        xSql = xSql & ",返品元年月 = S_仕入伝票HF.返品元年月 "
        xSql = xSql & ",旧税率ﾌﾗｸﾞ = S_仕入伝票HF.旧税率フラグ "
        xSql = xSql & ",店舗伝票外税対象金額_標準税率対象 = S_仕入伝票HF.店舗伝票外税対象金額_標準税率対象 "
        xSql = xSql & ",店舗伝票外税対象金額_軽減税率対象 = S_仕入伝票HF.店舗伝票外税対象金額_軽減税率対象 "
        xSql = xSql & ",店舗伝票外税消費税金額_標準税率対象 = S_仕入伝票HF.店舗伝票外税消費税金額_標準税率対象 "
        xSql = xSql & ",店舗伝票外税消費税金額_軽減税率対象 = S_仕入伝票HF.店舗伝票外税消費税金額_軽減税率対象 "
        xSql = xSql & ",伝票外税対象金額_標準税率対象 = S_仕入伝票HF.伝票外税対象金額_標準税率対象 "
        xSql = xSql & ",伝票外税対象金額_軽減税率対象 = S_仕入伝票HF.伝票外税対象金額_軽減税率対象 "
        xSql = xSql & ",伝票外税消費税金額_標準税率対象 = S_仕入伝票HF.伝票外税消費税金額_標準税率対象 "
        xSql = xSql & ",伝票外税消費税金額_軽減税率対象 = S_仕入伝票HF.伝票外税消費税金額_軽減税率対象 "
		xSql = xSql & " FROM S_仕入伝票HF"
		xSql = xSql & " WHERE S_仕入伝票HF.企業CD=S_入出荷予定伝票HF.企業CD"
		xSql = xSql & " AND S_仕入伝票HF.企業伝票番号=S_入出荷予定伝票HF.企業伝票番号"
		xSql = xSql & " AND S_入出荷予定伝票HF.企業CD=" & apintKigyoCd
		xSql = xSql & " AND S_入出荷予定伝票HF.企業伝票番号=" & apintDenpyoNo
		objConn.EXECUTE xSql,xRecCont
		If err<>0 then
			Call csOutputLogTxt(err.number, "afExecIsanTorikeshi(meisai.asp):" & err.Description & "【SQL】" & xSql , "Error", "GUF020")
			Call asDisplayMsg(97)
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Function
		End If
		
		'S_入出荷予定伝票ｻﾌﾞHF
		xSql = "UPDATE S_入出荷予定伝票ｻﾌﾞHF SET"
        xSql = xSql & " 配送ﾊﾟﾀｰﾝCD = S_仕入伝票ｻﾌﾞHF.配送ﾊﾟﾀｰﾝCD "
        xSql = xSql & ",消費税率 = S_仕入伝票ｻﾌﾞHF.消費税率 "
        xSql = xSql & ",伝票内税消費税金額 = S_仕入伝票ｻﾌﾞHF.伝票内税消費税金額 "
        xSql = xSql & ",店舗伝票内税消費税金額 = S_仕入伝票ｻﾌﾞHF.店舗伝票内税消費税金額 "
        xSql = xSql & ",ﾕｰｻﾞID = S_仕入伝票ｻﾌﾞHF.ﾕｰｻﾞID "
        xSql = xSql & ",更新日付 = S_仕入伝票ｻﾌﾞHF.更新日付 "
        xSql = xSql & ",消費税率_軽減 = S_仕入伝票ｻﾌﾞHF.消費税率_軽減 "
        xSql = xSql & ",店舗伝票内税対象金額 = S_仕入伝票ｻﾌﾞHF.店舗伝票内税対象金額 "
        xSql = xSql & ",店舗伝票内税対象金額_標準税率対象 = S_仕入伝票ｻﾌﾞHF.店舗伝票内税対象金額_標準税率対象 "
        xSql = xSql & ",店舗伝票内税対象金額_軽減税率対象 = S_仕入伝票ｻﾌﾞHF.店舗伝票内税対象金額_軽減税率対象 "
        xSql = xSql & ",店舗伝票内税消費税金額_標準税率対象 = S_仕入伝票ｻﾌﾞHF.店舗伝票内税消費税金額_標準税率対象 "
        xSql = xSql & ",店舗伝票内税消費税金額_軽減税率対象 = S_仕入伝票ｻﾌﾞHF.店舗伝票内税消費税金額_軽減税率対象 "
        xSql = xSql & ",伝票内税対象金額 = S_仕入伝票ｻﾌﾞHF.伝票内税対象金額 "
        xSql = xSql & ",伝票内税対象金額_標準税率対象 = S_仕入伝票ｻﾌﾞHF.伝票内税対象金額_標準税率対象 "
        xSql = xSql & ",伝票内税対象金額_軽減税率対象 = S_仕入伝票ｻﾌﾞHF.伝票内税対象金額_軽減税率対象 "
        xSql = xSql & ",伝票内税消費税金額_標準税率対象 = S_仕入伝票ｻﾌﾞHF.伝票内税消費税金額_標準税率対象 "
        xSql = xSql & ",伝票内税消費税金額_軽減税率対象 = S_仕入伝票ｻﾌﾞHF.伝票内税消費税金額_軽減税率対象 "
        xSql = xSql & ",伝票非課税対象金額 = S_仕入伝票ｻﾌﾞHF.伝票非課税対象金額 "
        xSql = xSql & ",店舗伝票非課税対象金額 = S_仕入伝票ｻﾌﾞHF.店舗伝票非課税対象金額 "
		xSql = xSql & " FROM S_仕入伝票ｻﾌﾞHF"
		xSql = xSql & " WHERE S_仕入伝票ｻﾌﾞHF.企業CD=S_入出荷予定伝票ｻﾌﾞHF.企業CD"
		xSql = xSql & " AND S_仕入伝票ｻﾌﾞHF.企業伝票番号=S_入出荷予定伝票ｻﾌﾞHF.企業伝票番号"
		xSql = xSql & " AND S_入出荷予定伝票ｻﾌﾞHF.企業CD=" & apintKigyoCd
		xSql = xSql & " AND S_入出荷予定伝票ｻﾌﾞHF.企業伝票番号=" & apintDenpyoNo
		objConn.EXECUTE xSql,xRecCont
		If err<>0 then
			CALL csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			Call asDisplayMsg(97)
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Function
		End If


        'S_違算伝票明細の削除
        If Cint(Request("hdnOldFlg"))=0 Then
		    xSql = "DELETE FROM S_違算伝票明細 WHERE 企業CD=" & apintKigyoCd & " AND 企業伝票番号=" & apintDenpyoNo
		    objConn.EXECUTE xSql,xRecCont
		    If err<>0 then
			    CALL csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			    Call asDisplayMsg(95)
			    objConn.RollbackTrans
			    Call cfCloseDatabase
			    Exit Function
		    End If
        End If

        'ストアドプロシージャ「PJ_売上伝票更新」の実行
        If Not(afExecute_PJUriageDenpyoUpdate(apintKigyoCd,apintDenpyoNo)) Then
            Call asDisplayMsg(99)
            objConn.RollbackTrans
        End If

		objConn.CommitTrans
	End Select
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ DB接続解除
	Call cfCloseDatabase
	
	afExecIsanTorikeshi = True
	
End Function


Function afGetMeisaiShougouSQL(apintKigyoCd,apintTenpoCd,apintSiiresakiCd,apintDenpyoNo)
'************************************************************************
'*  関数名      : Function afGetMeisaiShougouSQL()
'*  版数        : 001
'*  機能概要    : 買掛明細照合用のSQL取得
'*  引数        : apintKigyoCd : 企業CD
'*              : apintTenpoCd : 店舗CD
'*              : apintSiiresakiCd : 仕入先CD
'*              : apintDenpyoNo : 伝票CD
'*  戻り値      : SQL文字列
'*  備考        :
'*  更新履歴    : 2006/10/13 Ver 6.10.13 違算消込機能追加 by T.Yoshimura
'*              : 2010/07/27 Ver 10.7.27 金額表示区分追加 by 樋野
'*  　　　　　　: 2019/05/27 Rev 19.5.27 No.18_015 軽減税率対応(s-57) by 石川
'************************************************************************
Dim xSql
	
	xSql = "SELECT 売上伝票F.企業食材CD,VM_企業店舗食材.企業食材名称"				'企業食材CD,企業食材名称
	xSql = xSql & ",CASE WHEN (VM_企業店舗食材.仕入先CD=" & apintSiiresakiCd & ")"	'規格
	xSql = xSql & " AND (VM_企業店舗食材.企業CD=" & apintKigyoCd & ")"
	xSql = xSql & " AND (VM_企業店舗食材.店舗CD=" & apintTenpoCd & ") THEN VM_企業店舗食材.規格"
	xSql = xSql & " WHEN (VM_企業店舗食材.新仕入先CD=" & apintSiiresakiCd & ")"
	xSql = xSql & " AND (VM_企業店舗食材.企業CD=" & apintKigyoCd & ")"
	xSql = xSql & " AND (VM_企業店舗食材.店舗CD=" & apintTenpoCd & ") THEN VM_企業店舗食材.新規格"
	xSql = xSql & " ELSE NULL END"
	xSql = xSql & ",CASE WHEN (VM_企業店舗食材.仕入先CD=" & apintSiiresakiCd & ")"	'発注入数
	xSql = xSql & " AND (VM_企業店舗食材.企業CD=" & apintKigyoCd & ")"
	xSql = xSql & " AND (VM_企業店舗食材.店舗CD=" & apintTenpoCd & ") THEN VM_企業店舗食材.発注入数"
	xSql = xSql & " WHEN (VM_企業店舗食材.新仕入先CD=" & apintSiiresakiCd & ")"
	xSql = xSql & " AND (VM_企業店舗食材.企業CD=" & apintKigyoCd & ")"
	xSql = xSql & " AND (VM_企業店舗食材.店舗CD=" & apintTenpoCd & ") THEN VM_企業店舗食材.新発注入数"
	xSql = xSql & " ELSE NULL END"
	xSql = xSql & ",売上伝票F.売上数量,仕入伝票F.仕入数量"							'売上数量,仕入数量
	xSql = xSql & ",M_単位.単位名称"												'単位名称
	xSql = xSql & ",売上伝票F.売上単価,仕入伝票F.仕入単価"							'売上単価,仕入単価
	xSql = xSql & ",売上伝票F.売上金額,仕入伝票F.仕入金額"							'売上金額,仕入金額
	xSql = xSql & ",売上伝票F.行番号,売上伝票F.企業伝票番号,売上伝票F.伝票区分"		'行番号,企業伝票番号,伝票区分
    xSql = xSql & ",売上伝票F.売上消費税区分, 仕入伝票F.仕入消費税区分, 売上伝票F.売上消費税率区分, 仕入伝票F.仕入消費税率区分 "
    xSql = xSql & ",CASE WHEN ISNULL(仕入伝票F.精算仕入日,売上伝票F.売上日) >= M_ｺﾝﾄﾛｰﾙ.軽減税率開始日 "
	xSql = xSql & "      THEN 1 ELSE 0 END AS 軽減税率開始フラグ "
	xSql = xSql & " FROM ("
	'売上伝票F
	xSql = xSql & "(SELECT S_売上伝票HF.企業CD,S_売上伝票HF.店舗CD,S_売上伝票HF.企業伝票番号,S_売上伝票HF.売上日,S_売上伝票MF.行番号"
	xSql = xSql & ",S_売上伝票MF.企業食材CD,S_売上伝票HF.仕入先CD,S_売上伝票MF.売上数量"
	if agstrKingakuKbn = 0 then		'本部金額
		xSql = xSql & ",S_売上伝票MF.売上単価     AS 売上単価,S_売上伝票MF.売上金額     AS 売上金額"
	else							'店舗金額
		xSql = xSql & ",S_売上伝票MF.店舗売上単価 AS 売上単価,S_売上伝票MF.店舗売上金額 AS 売上金額"
	end if
	xSql = xSql & ",S_売上伝票HF.伝票区分"
    xSql = xSql & ", CASE S_売上伝票MF.消費税区分 WHEN 0 THEN '外税' WHEN 1 THEN '内税' WHEN 2 THEN '非課税' ELSE '' END 売上消費税区分 "
	xSql = xSql & ",CASE WHEN S_売上伝票HF.旧税率ﾌﾗｸﾞ = 1 "
	xSql = xSql & "      THEN '旧税率' "
	xSql = xSql & "      ELSE CASE S_売上伝票MF.消費税率区分 " 
	xSql = xSql & "           WHEN 0 THEN '軽減' "
	xSql = xSql & "           WHEN 1 THEN '標準' "
	xSql = xSql & "           ELSE '' END "
	xSql = xSql & "      END AS 売上消費税率区分 "
	xSql = xSql & " FROM S_売上伝票HF"
	xSql = xSql & " INNER JOIN S_売上伝票MF"
	xSql = xSql & " ON (S_売上伝票HF.企業CD = S_売上伝票MF.企業CD) AND (S_売上伝票HF.企業伝票番号 = S_売上伝票MF.企業伝票番号)"
	xSql = xSql & " WHERE (S_売上伝票HF.企業CD=" & apintKigyoCd & ")"
	xSql = xSql & " AND (S_売上伝票HF.店舗CD=" & apintTenpoCd & ")"
	xSql = xSql & " AND (S_売上伝票HF.企業伝票番号=" & apintDenpyoNo & ")"
	xSql = xSql & " AND (S_売上伝票HF.仕入先CD=" & apintSiiresakiCd & ")"
	xSql = xSql & ") AS 売上伝票F"
	'仕入伝票F
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & "(SELECT S_仕入伝票HF.企業CD,S_仕入伝票HF.店舗CD,S_仕入伝票HF.企業伝票番号,S_仕入伝票HF.精算仕入日,S_仕入伝票MF.行番号"
	xSql = xSql & ",S_仕入伝票MF.企業食材CD,S_仕入伝票HF.仕入先CD,S_仕入伝票MF.仕入数量"
	if agstrKingakuKbn = 0 then		'本部金額
		xSql = xSql & ",S_仕入伝票MF.仕入単価     AS 仕入単価,S_仕入伝票MF.仕入金額     AS 仕入金額"
	else							'店舗金額
		xSql = xSql & ",S_仕入伝票MF.店舗仕入単価 AS 仕入単価,S_仕入伝票MF.店舗仕入金額 AS 仕入金額"
	end if
	xSql = xSql & ",S_仕入伝票HF.伝票区分"
    xSql = xSql & ", CASE S_仕入伝票MF.消費税区分 WHEN 0 THEN '外税' WHEN 1 THEN '内税' WHEN 2 THEN '非課税' ELSE '' END 仕入消費税区分 "
    xSql = xSql & ",CASE WHEN S_仕入伝票HF.旧税率ﾌﾗｸﾞ = 1 "
	xSql = xSql & "      THEN '旧税率' "
	xSql = xSql & "      ELSE CASE S_仕入伝票MF.消費税率区分 " 
	xSql = xSql & "           WHEN 0 THEN '軽減' "
	xSql = xSql & "           WHEN 1 THEN '標準' "
	xSql = xSql & "           ELSE '' END "
	xSql = xSql & "      END AS 仕入消費税率区分 "
	xSql = xSql & " FROM S_仕入伝票HF"
	xSql = xSql & " INNER JOIN S_仕入伝票MF"
	xSql = xSql & " ON (S_仕入伝票HF.企業CD = S_仕入伝票MF.企業CD) AND (S_仕入伝票HF.企業伝票番号 = S_仕入伝票MF.企業伝票番号)"
	xSql = xSql & " WHERE (S_仕入伝票HF.企業CD=" & apintKigyoCd & ")"
	xSql = xSql & " AND (S_仕入伝票HF.店舗CD=" & apintTenpoCd & ")"
	xSql = xSql & " AND (S_仕入伝票HF.企業伝票番号=" & apintDenpyoNo & ")"
	xSql = xSql & " AND (S_仕入伝票HF.仕入先CD=" & apintSiiresakiCd & ")"
	xSql = xSql & ") AS 仕入伝票F"
	xSql = xSql & " ON (売上伝票F.仕入先CD = 仕入伝票F.仕入先CD)"
	xSql = xSql & " AND (売上伝票F.企業食材CD = 仕入伝票F.企業食材CD)"
	xSql = xSql & " AND (売上伝票F.行番号 = 仕入伝票F.行番号)"
	xSql = xSql & " AND (売上伝票F.企業伝票番号 = 仕入伝票F.企業伝票番号)"
	xSql = xSql & " AND (売上伝票F.店舗CD = 仕入伝票F.店舗CD)"
	xSql = xSql & " AND (売上伝票F.企業CD = 仕入伝票F.企業CD)"
	xSql = xSql & ")"
	'VM_企業店舗食材＆M_単位
	xSql = xSql & " LEFT JOIN VM_企業店舗食材"
	xSql = xSql & " ON (売上伝票F.企業食材CD = VM_企業店舗食材.企業食材CD)"
	xSql = xSql & " AND (売上伝票F.店舗CD = VM_企業店舗食材.店舗CD)"
	xSql = xSql & " AND (売上伝票F.企業CD = VM_企業店舗食材.企業CD)"
	xSql = xSql & " LEFT JOIN M_単位"
	xSql = xSql & " ON (CASE WHEN (VM_企業店舗食材.仕入先CD=" & apintSiiresakiCd & ")"
	xSql = xSql & " AND (VM_企業店舗食材.企業CD=" & apintKigyoCd & ")"
	xSql = xSql & " AND (VM_企業店舗食材.店舗CD=" & apintTenpoCd & ") THEN VM_企業店舗食材.単価単位"
	xSql = xSql & " WHEN VM_企業店舗食材.新仕入先CD=" & apintSiiresakiCd & ""
	xSql = xSql & " AND (VM_企業店舗食材.企業CD=" & apintKigyoCd & ")"
	xSql = xSql & " AND (VM_企業店舗食材.店舗CD=" & apintTenpoCd & ") THEN VM_企業店舗食材.新単価単位"
	xSql = xSql & " ELSE NULL END) = M_単位.単位CD"
	xSql = xSql & " LEFT JOIN M_ｺﾝﾄﾛｰﾙ WITH(NOLOCK) "    
	xSql = xSql & " ON M_ｺﾝﾄﾛｰﾙ.ID = 1 "
	xSql = xSql & " "
	xSql = xSql & "UNION"
	xSql = xSql & " "
	xSql = xSql & "SELECT 仕入伝票F.企業食材CD,VM_企業店舗食材.企業食材名称"		'企業食材CD,企業食材名称
	xSql = xSql & ",CASE WHEN (VM_企業店舗食材.仕入先CD=" & apintSiiresakiCd & ")"	'規格
	xSql = xSql & " AND (VM_企業店舗食材.企業CD=" & apintKigyoCd & ")"
	xSql = xSql & " AND (VM_企業店舗食材.店舗CD=" & apintTenpoCd & ") THEN VM_企業店舗食材.規格"
	xSql = xSql & " WHEN (VM_企業店舗食材.新仕入先CD=" & apintSiiresakiCd & ")"
	xSql = xSql & " AND (VM_企業店舗食材.企業CD=" & apintKigyoCd & ")"
	xSql = xSql & " AND (VM_企業店舗食材.店舗CD=" & apintTenpoCd & ") THEN VM_企業店舗食材.新規格"
	xSql = xSql & " ELSE NULL END"
	xSql = xSql & ",CASE WHEN (VM_企業店舗食材.仕入先CD=" & apintSiiresakiCd & ")"	'発注入数
	xSql = xSql & " AND (VM_企業店舗食材.企業CD=" & apintKigyoCd & ")"
	xSql = xSql & " AND (VM_企業店舗食材.店舗CD=" & apintTenpoCd & ") THEN VM_企業店舗食材.発注入数"
	xSql = xSql & " WHEN (VM_企業店舗食材.新仕入先CD=" & apintSiiresakiCd & ")"
	xSql = xSql & " AND (VM_企業店舗食材.企業CD=" & apintKigyoCd & ")"
	xSql = xSql & " AND (VM_企業店舗食材.店舗CD=" & apintTenpoCd & ") THEN VM_企業店舗食材.新発注入数"
	xSql = xSql & " ELSE NULL END"
	xSql = xSql & ",売上伝票F.売上数量,仕入伝票F.仕入数量"							'売上数量,仕入数量
	xSql = xSql & ",M_単位.単位名称"												'単位名称
	xSql = xSql & ",売上伝票F.売上単価,仕入伝票F.仕入単価"							'売上単価,仕入単価
	xSql = xSql & ",売上伝票F.売上金額,仕入伝票F.仕入金額"							'売上金額,仕入金額
	xSql = xSql & ",仕入伝票F.行番号,仕入伝票F.企業伝票番号,仕入伝票F.伝票区分"		'行番号,企業伝票番号,伝票区分
    xSql = xSql & ",売上伝票F.売上消費税区分, 仕入伝票F.仕入消費税区分, 売上伝票F.売上消費税率区分, 仕入伝票F.仕入消費税率区分 "
    xSql = xSql & ",CASE WHEN ISNULL(仕入伝票F.精算仕入日,売上伝票F.売上日) >= M_ｺﾝﾄﾛｰﾙ.軽減税率開始日 "
	xSql = xSql & "      THEN 1 ELSE 0 END AS 軽減税率開始フラグ "
	xSql = xSql & " FROM ("
	'仕入伝票F
	xSql = xSql & "(SELECT S_仕入伝票HF.企業CD,S_仕入伝票HF.店舗CD,S_仕入伝票HF.企業伝票番号,S_仕入伝票HF.精算仕入日,S_仕入伝票MF.行番号"
	xSql = xSql & ",S_仕入伝票MF.企業食材CD,S_仕入伝票HF.仕入先CD,S_仕入伝票MF.仕入数量"
	if agstrKingakuKbn = 0 then		'本部金額
		xSql = xSql & ",S_仕入伝票MF.仕入単価     AS 仕入単価,S_仕入伝票MF.仕入金額     AS 仕入金額"
	else							'店舗金額
		xSql = xSql & ",S_仕入伝票MF.店舗仕入単価 AS 仕入単価,S_仕入伝票MF.店舗仕入金額 AS 仕入金額"
	end if
	xSql = xSql & ",S_仕入伝票HF.伝票区分"
    xSql = xSql & ", CASE S_仕入伝票MF.消費税区分 WHEN 0 THEN '外税' WHEN 1 THEN '内税' WHEN 2 THEN '非課税' ELSE '' END 仕入消費税区分 "
    xSql = xSql & ",CASE WHEN S_仕入伝票HF.旧税率ﾌﾗｸﾞ = 1 "
	xSql = xSql & "      THEN '旧税率' "
	xSql = xSql & "      ELSE CASE S_仕入伝票MF.消費税率区分 " 
	xSql = xSql & "           WHEN 0 THEN '軽減' "
	xSql = xSql & "           WHEN 1 THEN '標準' "
	xSql = xSql & "           ELSE '' END "
	xSql = xSql & "      END AS 仕入消費税率区分 "
	xSql = xSql & " FROM S_仕入伝票HF"
	xSql = xSql & " INNER JOIN S_仕入伝票MF"
	xSql = xSql & " ON (S_仕入伝票HF.企業CD = S_仕入伝票MF.企業CD) AND (S_仕入伝票HF.企業伝票番号 = S_仕入伝票MF.企業伝票番号)"
	xSql = xSql & " WHERE (S_仕入伝票HF.企業CD=" & apintKigyoCd & ")"
	xSql = xSql & " AND (S_仕入伝票HF.店舗CD=" & apintTenpoCd & ")"
	xSql = xSql & " AND (S_仕入伝票HF.企業伝票番号=" & apintDenpyoNo & ")"
	xSql = xSql & " AND (S_仕入伝票HF.仕入先CD=" & apintSiiresakiCd & ")"
	xSql = xSql & ") AS 仕入伝票F"
	'売上伝票F
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & "(SELECT S_売上伝票HF.企業CD,S_売上伝票HF.店舗CD,S_売上伝票HF.企業伝票番号,S_売上伝票HF.売上日,S_売上伝票MF.行番号"
	xSql = xSql & ",S_売上伝票MF.企業食材CD,S_売上伝票HF.仕入先CD,S_売上伝票MF.売上数量"
	if agstrKingakuKbn = 0 then		'本部金額
		xSql = xSql & ",S_売上伝票MF.売上単価     AS 売上単価,S_売上伝票MF.売上金額     AS 売上金額"
	else							'店舗金額
		xSql = xSql & ",S_売上伝票MF.店舗売上単価 AS 売上単価,S_売上伝票MF.店舗売上金額 AS 売上金額"
	end if
	xSql = xSql & ",S_売上伝票HF.伝票区分"
    xSql = xSql & ", CASE S_売上伝票MF.消費税区分 WHEN 0 THEN '外税' WHEN 1 THEN '内税' WHEN 2 THEN '非課税' ELSE '' END 売上消費税区分 "
	xSql = xSql & ",CASE WHEN S_売上伝票HF.旧税率ﾌﾗｸﾞ = 1 "
	xSql = xSql & "      THEN '旧税率' "
	xSql = xSql & "      ELSE CASE S_売上伝票MF.消費税率区分 " 
	xSql = xSql & "           WHEN 0 THEN '軽減' "
	xSql = xSql & "           WHEN 1 THEN '標準' "
	xSql = xSql & "           ELSE '' END "
	xSql = xSql & "      END AS 売上消費税率区分 "
	xSql = xSql & " FROM S_売上伝票HF"
	xSql = xSql & " INNER JOIN S_売上伝票MF"
	xSql = xSql & " ON (S_売上伝票HF.企業CD = S_売上伝票MF.企業CD) AND (S_売上伝票HF.企業伝票番号 = S_売上伝票MF.企業伝票番号)"
	xSql = xSql & " WHERE (S_売上伝票HF.企業CD=" & apintKigyoCd & ")"
	xSql = xSql & " AND (S_売上伝票HF.店舗CD=" & apintTenpoCd & ")"
	xSql = xSql & " AND (S_売上伝票HF.企業伝票番号=" & apintDenpyoNo & ")"
	xSql = xSql & " AND (S_売上伝票HF.仕入先CD=" & apintSiiresakiCd & ")"
	xSql = xSql & ") AS 売上伝票F"
	xSql = xSql & " ON (仕入伝票F.仕入先CD = 売上伝票F.仕入先CD)"
	xSql = xSql & " AND (仕入伝票F.企業食材CD = 売上伝票F.企業食材CD)"
	xSql = xSql & " AND (仕入伝票F.行番号 = 売上伝票F.行番号)"
	xSql = xSql & " AND (仕入伝票F.企業伝票番号 = 売上伝票F.企業伝票番号)"
	xSql = xSql & " AND (仕入伝票F.企業CD = 売上伝票F.企業CD)"
	xSql = xSql & ")"
	'VM_企業店舗食材＆M_単位
	xSql = xSql & " LEFT JOIN VM_企業店舗食材"
	xSql = xSql & " ON (仕入伝票F.企業食材CD = VM_企業店舗食材.企業食材CD)"
	xSql = xSql & " AND (仕入伝票F.店舗CD = VM_企業店舗食材.店舗CD)"
	xSql = xSql & " AND (仕入伝票F.企業CD = VM_企業店舗食材.企業CD)"
	xSql = xSql & " LEFT JOIN M_単位"
	xSql = xSql & " ON (CASE WHEN (VM_企業店舗食材.仕入先CD=" & apintSiiresakiCd & ")"
	xSql = xSql & " AND (VM_企業店舗食材.企業CD=" & apintKigyoCd & ")"
	xSql = xSql & " AND (VM_企業店舗食材.店舗CD=" & apintTenpoCd & ") THEN VM_企業店舗食材.単価単位"
	xSql = xSql & " WHEN VM_企業店舗食材.新仕入先CD=" & apintSiiresakiCd & ""
	xSql = xSql & " AND (VM_企業店舗食材.企業CD=" & apintKigyoCd & ")"
	xSql = xSql & " AND (VM_企業店舗食材.店舗CD=" & apintTenpoCd & ") THEN VM_企業店舗食材.新単価単位"
	xSql = xSql & " ELSE NULL END) = M_単位.単位CD"
	xSql = xSql & " LEFT JOIN M_ｺﾝﾄﾛｰﾙ WITH(NOLOCK) "    
	xSql = xSql & " ON M_ｺﾝﾄﾛｰﾙ.ID = 1 "
	xSql = xSql & " ORDER BY 売上伝票F.行番号"
		
	afGetMeisaiShougouSQL=xSql
	
End Function

Function afExecute_PJUriageDenpyoUpdate(apintKigyoCd,apintDenpyoNo)
'************************************************************************
'*  関数名      : Function afExecute_PJUriageDenpyoUpdate
'*  機能概要    : ストアドプロシージャ「PJ_売上伝票更新」の実行
'*  引数        : apintKigyoCd  : 企業CD
'*              : apintDenpyoNo : 伝票CD
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 24.11.20 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257）by 横尾
'************************************************************************
Dim xCommand
	
	afExecute_PJUriageDenpyoUpdate = False
	
	Set xCommand = Server.CreateObject ("ADODB.Command")
	
	With xCommand
		'ｺﾈｸﾄ
		Set .ActiveConnection = objConn
		'TimeOut時間の設定
		.CommandTimeout = SQL_TIMEOUT
		'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
		.CommandType = 4
		'ｽﾄｱﾄﾞ名設定
		.CommandText = "PJ_売上伝票更新"
		
		'ﾊﾟﾗﾒｰﾀ設定
		.Parameters.Append .CreateParameter("kigyoCD", 3, 1, , apintKigyoCd)	    '企業CD
		.Parameters.Append .CreateParameter("kigyoDenpyoNo", 3, 1, ,apintDenpyoNo)	'企業伝票番号
		
		'実行
		.Execute   		
	End With
	
    If Err.number <> 0 Then
        Call csOutputLogTxt(Err.number, "afExecute_PJUriageDenpyoUpdate(meisai.asp):" & err.Description, "Error", apstrLogName)
        Exit Function
    End If

	Set xCommand = Nothing
	
	afExecute_PJUriageDenpyoUpdate = True
	
End Function

'************************************************************************
'*  関数名      : asTimerHtmlCommentStart()
'*  関数名      : asTimeCheckPoint(apMsg)
'*  関数名      : asTimerHtmlCommentEnd()
'*  機能概要    : 性能調査用
'************************************************************************
Dim agTimerFirst	'処理開始基点秒数
Dim agBuffer		'文字列バッファ
Sub asTimerHtmlCommentStart
	If USE_TIMER Then
		agTimerFirst = Timer
		agBuffer = vbCRLF & "<!-- Timer : 計測START -->"
	End If
End Sub
Sub asTimeCheckPoint(apMsg)
Dim apTime
	If USE_TIMER Then
		apTime = Timer - agTimerFirst
		agBuffer = agBuffer & vbCRLF & "<!-- Timer : " & Right("         " & FormatNumber(apTime,2),9) & " : " & apMsg & " -->"
	End If
End Sub
Sub asTimerHtmlCommentEnd
	If USE_TIMER Then
		agBuffer = agBuffer & vbCRLF & "<!-- Timer : 計測END -->" & vbCRLF
		Response.Write agBuffer
	End If
End Sub


Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名      : asDisplayMsg()
'*  版数        : 001
'*  機能概要    : メッセージ表示HTML文作成
'*  引数        : apintMsgCd:メッセージCD
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2000/01/24 Ver 001 版数を001とする  by 林田
'*              : 2006/10/24 Ver 6.10.24 違算消込機能追加 by T.Yoshimura
'************************************************************************
Dim apstrMsg
	Select Case apintMsgCd
	Case 1
		apstrMsg = "検索データはありませんでした"
	Case 2
		apstrMsg = "違算消込が完了しました"
'
'<script Language="JavaScript">
'<!--
'//強制再表示…すると副作用でウィンドウが即closeする
'	if (window.top.opener != undefined) {
'		if (window.top.opener.top.fraCommand != undefined) {
'			if (window.top.opener.top.fraCommand != undefined) {
'				if (window.top.opener.top.fraList != undefined) {
'					if(window.top.opener.top.fraCommand.afErrChk()){
'						window.top.opener.top.fraList.document.frmSearch.submit();
'					}
'				}
'			}
'		}
'	}
'-->
'</script>
'
	Case 3
		apstrMsg = "未検品の伝票は違算消込できません"
	Case Else
		apstrMsg = "データベースエラー<br>(管理者に問い合わせてください)"
	End Select
%>
<body onload="parent.fraCommand.asEnableButtons()">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr valign="center">
		<td NOWRAP ALIGN="center">
			<font color="red"><strong><%=apstrMsg%></strong></font><!--<%=apintMsgCd%>-->
		</td>
	</tr>
	</table>
</body>
<!-- <% =Err.Number %> : <% =Err.Description %> -->
</html>
<%
End Sub
%>
