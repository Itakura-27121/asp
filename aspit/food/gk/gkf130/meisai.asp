<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_core.asp"-->	<% 'VBScript標準関数ファイル（コア機能） %>
<%
'************************************************************************
'*  ファイル名  : meisai.asp
'*  機能概要    : 買掛伝票明細情報を表示
'*  備考        :
'*  更新履歴    : 2001/04/13 Ver 001 版数を001とする  by 林田
'*              : 2001/05/02 Ver 002 出荷金額・買掛金額・差異金額の位置変更　by 田中
'*              : 2001/11/05 Ver 003 返品伝票の表示修正　by 山村
'*              : 2005/11/22 Rev 5.11.22 店舗起動時の金額表示内容変更対応 by 安倍
'*              : 2006/10/13 Ver 6.10.13 違算消込機能追加 by T.Yoshimura
'*              : 2007/01/24 Rev 7.1.23 FCザー対応 by 香山
'*              : Rev 11.12.9  違算消込時に在庫Fの仕入数量更新処理を追加 by 鈴木
'*              : Rev 15.11.19 No.15_062 棚卸評価単価の計上仕様改善 G_在庫Fの更新方法修正 by 吉村
'*              : Rev 16.10.12 違算消込で数量0に訂正した場合に、その月に他の仕入データが無いと最終仕入単価が0で更新される不具合修正 by 森川
'*              : Rev 19.5.8 軽減税率対応(s-57)のため処理を追加 by 小川
'*              : Rev 19.7.31  【保守対応】LOOP JOIN 追加によるレスポンス対応 by tamura
'*              : Rev 21.1.21  No.181 在庫締と在庫操作のタイミング重複時の不正データ生成回避対応（s-1078） by 鈴木
'************************************************************************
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

	'グローバル変数定義
	Dim agstrKigyo		'企業コード
	Dim agstrTenpo		'店舗コード
	Dim agstrSiire		'仕入先コード
	Dim agstrDenpyoNo	'伝票番号
	Dim agstrTblData()	'検索結果データ(買掛明細照合)
	Dim agstrKingaku    '金額表示
	Dim apKaikakeShime	'締済みﾒｯｾｰｼﾞ
	Dim agintOldFlg     'レイアウト表示制御フラグ (0=新レイアウト 1=旧レイアウト)
	Dim agintReducedTaxStartFlg           '軽減税率開始ﾌﾗｸﾞ

	'企業情報
	Dim apintKigyoKessanMonth
	Dim apintKigyoKessanDay
	Dim apintKigyoNendoFlag
	Dim apintKigyoGetsudoFlag
	'在庫ｺﾝﾄﾛｰﾙ情報
	Dim apblnZaikoCtrlExists
	Dim apstrZaikoCtrlShimeYM
    Dim aplngKeihiKeijoKbn      '経費科目在庫計上区分(0:計上しない、1:計上する)
    Dim aplngTankaKbnS          '単価計算区分2(0:部門単位、1:店舗単位)
	'在庫締状況
	Dim apstrZaikoShimeJyokyoYM     '在庫締状況年月
	Dim apstrZaikoShimeJyokyoStatus '在庫締状況ｽﾃｰﾀｽ

%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = BUYING_STYLESHEET %>">
<title>買掛明細照合</title>
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
</head>

<%
	
	'主処理
	Call asMain

Sub asMain()
'************************************************************************
'*  関数名      : Sub asMain()
'*  版数        : 001
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2001/04/13 Ver 001 版数を001とする  by 林田
'*              : 2006/10/13 Ver 6.10.13 違算消込機能追加 by T.Yoshimura
'************************************************************************
	Dim xSql
	Dim xRecCont
	Dim xIdx
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'-------------------------------------------
	' 引継値取得
	'-------------------------------------------
	agstrKigyo = Request("hdnKigyoCD")
	agstrTenpo = Request("hdnTenpoCD")
	agstrSiire = Request("hdnShiiresakiCD")
	agstrDenpyoNo = Request("hdnDenpyoNo")
	agstrKingaku = Request("hdnKingakuKbn")

	agintOldFlg = Request("hdnOldFlg")
	agintReducedTaxStartFlg = Request("hdnReducedTaxStartFlg")

	If Request("hidPhase") = 1 Then
		'-------------------------------------------
		' 違算消込
		'-------------------------------------------
		
		'DB接続
		If Not(cfConnectDatabase) Then
			Call asDisplayMsg(90)
			Exit Sub
		End If
		
		'違算消込処理実行
		If Not(afExecIsanTorikeshi(CLng(agstrKigyo),CLng(agstrDenpyoNo))) Then
			'DB切断
			Call cfCloseDatabase
			Exit Sub
		End If
		
		'DB切断
		Call cfCloseDatabase
		
		'メッセージ表示
		Call asDisplayMsg(2)

	Else
		'-------------------------------------------
		' 買掛明細照合
		'-------------------------------------------
		xSql = afGetMeisaiShougouSQL(CLng(agstrKigyo),CLng(agstrTenpo),CLng(agstrSiire),CLng(agstrDenpyoNo))
		'検索データの取得
		Select Case cfMkArraySearchData(xSql, xRecCont, agstrTblData, True)
			Case SQL_DATA_NONE,SQL_DATA_DEL
				'データ無し処理
				Call asDisplayMsg(1)
				Exit Sub
			Case SQL_NG
				Call csOutputLogTxt(err.number, "asMain(meisai.asp):" & err.Description & "【SQL】" & xSql , "Error", "GKF130")
				Call asDisplayMsg(99)
				Exit Sub
		End Select
		
		'金額を編集する
		For xIdx=0 To UBound(agstrTblData,2)
			If agstrTblData(13,xIdx) = "1" Then
				'伝票区分が返品の場合はマイナス表示する
				agstrTblData(9,xIdx)  = Ccur(cfSetZero(agstrTblData(9,xIdx))) * (-1)
				agstrTblData(10,xIdx) = Ccur(cfSetZero(agstrTblData(10,xIdx))) * (-1)
				agstrTblData(4,xIdx)  = Ccur(cfSetZero(agstrTblData(4,xIdx))) * (-1)
				agstrTblData(5,xIdx) = Ccur(cfSetZero(agstrTblData(5,xIdx))) * (-1)
			End If
		Next
		
		'画面出力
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
'*  更新履歴    : 2001/04/13 Ver 001 版数を001とする  by 林田
'*              : 2006/10/13 Ver 6.10.13 違算消込機能追加 by T.Yoshimura
'*              : Rev 19.5.8 軽減税率対応(s-57)のため処理を追加 by 小川
'*                レイアウト表示制御フラグで新旧レイアウトの判断と項目の追加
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
		 BORDERCOLOR="<% = BUYING_TABLE_BORDERCOLOR %>"
		 BORDERCOLORDARK="<% = BUYING_TABLE_BORDERCOLORDARK %>"
		 BORDERCOLORLIGHT="<% = BUYING_TABLE_BORDERCOLORLIGHT %>">
		<tr HEIGHT="21px">
			<td ALIGN="center" BGCOLOR="<% = BUYING_TABLE_TITLE %>" NOWRAP>
				<font color=white>件数：</font>
				<font color=white><strong><% = CLng(UBound(agstrTblData,2)) + 1 %></strong></font>
				<font color=white>件	</font>
			</td>
		</tr>
		</table>
		</td>
		<td width="20%">
			&nbsp;
		</td>
	</tr>
	</table>
	
	<table width="<% = TABLE_WIDTH %>" BORDER="1" CELLSPACING="1" CELLPADDING="2"
	 BORDERCOLOR="<% = BUYING_TABLE_BORDERCOLOR %>"
	 BORDERCOLORDARK="<% = BUYING_TABLE_BORDERCOLORDARK %>"
	 BORDERCOLORLIGHT="<% = BUYING_TABLE_BORDERCOLORLIGHT %>">
	<tr HEIGHT="26px">
		<td WIDTH="<% = COL1_WIDTH %>" ALIGN="center" BGCOLOR="<% = BUYING_TABLE_TITLE %>" NOWRAP>
			<font color="white">出荷金額</font>
		</td>
		<td WIDTH="<% = COL2_WIDTH %>" ALIGN="center" BGCOLOR="<% = BUYING_TABLE_TITLE %>" NOWRAP>
			<font color="white">買掛金額</font>
		</td>
		<td WIDTH="<% = COL3_WIDTH %>" ALIGN="center" BGCOLOR="<% = BUYING_TABLE_TITLE %>" NOWRAP>
			<font color="white">差異金額</font>
		</td>
		<td WIDTH="<% = COL4_WIDTH %>" ALIGN="center" BGCOLOR="<% = BUYING_TABLE_TITLE %>" NOWRAP>
			<font color="white">食材名</font>
		</td>
		<td WIDTH="<% = COL5_WIDTH %>" ALIGN="center" BGCOLOR="<% = BUYING_TABLE_TITLE %>" NOWRAP>
			<font color="white">規格</font>
		</td>
		<td WIDTH="<% = COL6_WIDTH %>" ALIGN="center" BGCOLOR="<% = BUYING_TABLE_TITLE %>" NOWRAP>
			<font color="white">出荷量</font>
		</td>
		<td WIDTH="<% = COL7_WIDTH %>" ALIGN="center" BGCOLOR="<% = BUYING_TABLE_TITLE %>" NOWRAP>
			<font color="white">買掛量</font>
		</td>
		<td WIDTH="<% = COL8_WIDTH %>" ALIGN="center" BGCOLOR="<% = BUYING_TABLE_TITLE %>" NOWRAP>
			<font color="white">単位</font>
		</td>
		<td WIDTH="<% = COL9_WIDTH %>" ALIGN="center" BGCOLOR="<% = BUYING_TABLE_TITLE %>" NOWRAP>
			<font color="white">入数</font>
		</td>
		<td WIDTH="<% = COL10_WIDTH %>" ALIGN="center" BGCOLOR="<% = BUYING_TABLE_TITLE %>" NOWRAP>
			<font color="white">出荷単価</font>
		</td>
		<td WIDTH="<% = COL11_WIDTH %>" ALIGN="center" BGCOLOR="<% = BUYING_TABLE_TITLE %>" NOWRAP>
			<font color="white">買掛単価</font>
		</td>

        <% if agintOldFlg = 0 Then %>

		    <td WIDTH="<% = COL12_WIDTH %>" ALIGN="center" BGCOLOR="<% = BUYING_TABLE_TITLE %>" NOWRAP>
			    <font color="white">出荷税区分</font>
		    </td>
		    <td WIDTH="<% = COL12_WIDTH %>" ALIGN="center" BGCOLOR="<% = BUYING_TABLE_TITLE %>" NOWRAP>
			    <font color="white">買掛税区分</font>
		    </td>

            <% if agintReducedTaxStartFlg = 1 Then %>

		        <td WIDTH="<% = COL12_WIDTH %>" ALIGN="center" BGCOLOR="<% = BUYING_TABLE_TITLE %>" NOWRAP>
			        <font color="white">出荷税率区分</font>
		        </td>
		        <td WIDTH="<% = COL12_WIDTH %>" ALIGN="center" BGCOLOR="<% = BUYING_TABLE_TITLE %>" NOWRAP>
			        <font color="white">買掛税率区分</font>
		        </td>

            <% end if %>

        <% end if %>

		<td WIDTH="<% = COL12_WIDTH %>" ALIGN="center" BGCOLOR="<% = BUYING_TABLE_TITLE %>" NOWRAP>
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
		<td WIDTH="<% = COL1_WIDTH %>" ALIGN="right" BGCOLOR="<% = BUYING_TABLE_FIELD %>" NOWRAP>
			<%= FormatNumber(aplngSyukka,0) %>
		</td>
		<!--買掛金額-->
		<td WIDTH="<% = COL2_WIDTH %>" ALIGN="right" BGCOLOR="<% = BUYING_TABLE_FIELD %>" NOWRAP>
			<%= FormatNumber(aplngKaikake,0) %>
		</td>
		<!--差異金額-->
		<td WIDTH="<% = COL3_WIDTH %>" ALIGN="right" BGCOLOR="<% = BUYING_TABLE_FIELD %>" NOWRAP>
			<%= FormatNumber(Clng(aplngSyukka)-Clng(aplngKaikake),0) %>
		</td>
		<!--食材名-->
		<td WIDTH="<% = COL4_WIDTH %>" ALIGN="left" BGCOLOR="<% = BUYING_TABLE_FIELD %>" NOWRAP>
			<%= cfSetSpace(agstrTblData(1,xIdx)) %>
		</td>
		<!--規格-->
		<td WIDTH="<% = COL5_WIDTH %>" ALIGN="left" BGCOLOR="<% = BUYING_TABLE_FIELD %>" NOWRAP>
			<%= cfSetSpace(agstrTblData(2,xIdx)) %>
		</td>
		<!--出荷量-->
		<td WIDTH="<% = COL6_WIDTH %>" ALIGN="right" BGCOLOR="<% = BUYING_TABLE_FIELD %>" NOWRAP>
			<%= FormatNumber(cfSetZero(agstrTblData(4,xIdx)),3,-1,0,-1) %>
		</td>
		<!--買掛量-->
		<td WIDTH="<% = COL7_WIDTH %>" ALIGN="right" BGCOLOR="<% = BUYING_TABLE_FIELD %>" NOWRAP>
			<%= FormatNumber(cfSetZero(agstrTblData(5,xIdx)),3,-1,0,-1) %>
		</td>
		<!--単位-->
		<td WIDTH="<% = COL8_WIDTH %>" ALIGN="left" BGCOLOR="<% = BUYING_TABLE_FIELD %>" NOWRAP>
			<%= cfSetSpace(agstrTblData(6,xIdx)) %>
		</td>
		<!--入数-->
		<td WIDTH="<% = COL9_WIDTH %>" ALIGN="right" BGCOLOR="<% = BUYING_TABLE_FIELD %>" NOWRAP>
			<%= FormatNumber(cfSetZero(agstrTblData(3,xIdx)),3,-1,0,-1) %>
		</td>
		<!--出荷単価-->
		<td WIDTH="<% = COL10_WIDTH %>" ALIGN="right" BGCOLOR="<% = BUYING_TABLE_FIELD %>" NOWRAP>
			<%= FormatNumber(cfSetZero(agstrTblData(7,xIdx)),2,-1,0,-1) %>
		</td>
		<!--買掛単価-->
		<td WIDTH="<% = COL11_WIDTH %>" ALIGN="right" BGCOLOR="<% = BUYING_TABLE_FIELD %>" NOWRAP>
			<%= FormatNumber(cfSetZero(agstrTblData(8,xIdx)),2,-1,0,-1) %>
		</td>

        <% if agintOldFlg = 0 Then %>

		    <!--出荷税区分-->
		    <td WIDTH="<% = COL11_WIDTH %>" ALIGN="left" BGCOLOR="<% = BUYING_TABLE_FIELD %>" NOWRAP>
			    <%= cfSetSpace(agstrTblData(14,xIdx)) %>
		    </td>
		    <!--買掛税区分 -->
		    <td WIDTH="<% = COL11_WIDTH %>" ALIGN="left" BGCOLOR="<% = BUYING_TABLE_FIELD %>" NOWRAP>
			    <%= cfSetSpace(agstrTblData(15,xIdx)) %>
		    </td>
    
            <% if agintReducedTaxStartFlg = 1 Then %>

		        <!--出荷税率区分-->
		        <td WIDTH="<% = COL11_WIDTH %>" ALIGN="left" BGCOLOR="<% = BUYING_TABLE_FIELD %>" NOWRAP>
			        <%= cfSetSpace(agstrTblData(16,xIdx)) %>
		        </td>
		        <!--買掛税率区分 -->
		        <td WIDTH="<% = COL11_WIDTH %>" ALIGN="left" BGCOLOR="<% = BUYING_TABLE_FIELD %>" NOWRAP>
			        <%= cfSetSpace(agstrTblData(17,xIdx)) %>
		        </td>

            <% end if %>

        <% end if %>

		<!--食材コード-->
		<td WIDTH="<% = COL12_WIDTH %>" ALIGN="right" BGCOLOR="<% = BUYING_TABLE_FIELD %>" NOWRAP>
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
'*  機能概要    : 違算消込の実行
'*  引数        : apintKigyoCd : 企業CD
'*              : apintDenpyoNo : 伝票CD
'*  戻り値      : True:成功、False:失敗
'*  備考        :
'*  更新履歴    : 2006/10/13 Ver 6.10.13 違算消込機能追加 by T.Yoshimura
'*				: Rev 11.12.9 違算消込処理を外部化 by 鈴木
'*              : Rev 15.11.19 No.15_062 棚卸評価単価の計上仕様改善 [M_在庫ｺﾝﾄﾛｰﾙ]の[経費科目在庫計上区分],[単価計算区分2]の取得を追加 by 吉村
'************************************************************************
	Dim xstrSysDate
	Dim xSql
	Dim xRecCont
	Dim xKaikake
	Dim xDenp()
	Dim xTempCnt
	Dim xTempTbl()

On Error Resume Next

	afExecIsanTorikeshi = False
	
	
	'----------------------------------------------
	' 伝票存在チェック
	'----------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT CASE WHEN S_仕入伝票HF.企業伝票番号 IS NULL THEN 1 ELSE 0 END AS 未検品ﾌﾗｸﾞ"
	xSql = xSql & "     , S_売上伝票HF.売上日"
	xSql = xSql & "     , S_売上伝票HF.仕入先CD"
	xSql = xSql & "     , S_仕入伝票HF.精算仕入日"
	xSql = xSql & "  FROM (SELECT 企業CD,企業伝票番号,売上日,仕入先CD FROM S_売上伝票HF"
	xSql = xSql & "         WHERE 企業CD=" & apintKigyoCd & " AND 企業伝票番号=" & apintDenpyoNo
	xSql = xSql & "       ) AS S_売上伝票HF"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT 企業CD,企業伝票番号, 精算仕入日 FROM S_仕入伝票HF"
	xSql = xSql & "         WHERE 企業CD=" & apintKigyoCd & " AND 企業伝票番号=" & apintDenpyoNo
	xSql = xSql & "       ) AS S_仕入伝票HF"
	xSql = xSql & "    ON S_仕入伝票HF.企業CD=S_売上伝票HF.企業CD"
	xSql = xSql & "   AND S_仕入伝票HF.企業伝票番号=S_売上伝票HF.企業伝票番号"
	Select Case cfMkArraySearchData(xSql, xTempCnt, xDenp, False)
		Case SQL_DATA_NONE
			'未出荷の伝票は違算消込できません
			Call asDisplayMsg(3)
			Exit Function
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afExecIsanTorikeshi(meisai.asp):" & err.Description & "【SQL】" & xSql , "Error", "GKF130")
			Call asDisplayMsg(91)
			Exit Function
		Case SQL_SUCCESS
			If xDenp(0,0) = "1" Then
				'未検品
				Call asDisplayMsg(4)
				Exit Function
			End If
	End Select
	
	
	'----------------------------------------------
	' 買掛締チェック
	'----------------------------------------------
	apKaikakeShime=""
	xSql = "SELECT 買掛締年月日 FROM VK_買掛制御日"
	xSql = xSql & " WHERE 企業CD=" & apintKigyoCd
	xSql = xSql & " AND 仕入先CD=" & xDenp(2,0)
	xSql = xSql & " AND IsNull(買掛締年月日,'')>='" & xDenp(1,0) & "'"
	If cfGetSearchData(xSql, xKaikake, false) = SQL_SUCCESS Then 
		'買掛締済み
		If right(xKaikake,2)="99" Then
			apKaikakeShime = "買掛締済みです<BR>" & left(xKaikake,8) & "末日以前の精算仕入日の入力および修正はできません" 
		Else
			apKaikakeShime = "買掛締済みです<BR>" & xKaikake & "以前の精算仕入日の入力および修正はできません"
		End If
		Call asDisplayMsg(5)
		Exit Function
	End If
	
	
	'----------------------------------------------
	' 企業情報取得
	'----------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT 決算月"
	xSql = xSql & "     , 決算日"
	xSql = xSql & "     , 年度ﾌﾗｸﾞ"
	xSql = xSql & "     , 月度ﾌﾗｸﾞ"
	xSql = xSql & "  FROM M_企業"
	xSql = xSql & " WHERE 企業CD = " & apintKigyoCd
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afExecIsanTorikeshi(meisai.asp):" & err.Description & "【SQL】" & xSql , "Error", "GKF130")
			Call asDisplayMsg(91)
			Exit Function
		Case SQL_SUCCESS
			apintKigyoKessanMonth = CInt(xTempTbl(0,0))
			apintKigyoKessanDay   = CInt(xTempTbl(1,0))
			apintKigyoNendoFlag   = CInt(xTempTbl(2,0))
			apintKigyoGetsudoFlag = CInt(xTempTbl(3,0))
	End Select
	
	
	'----------------------------------------------
	' 在庫締状況チェック
	'----------------------------------------------
	apstrZaikoShimeJyokyoYM     = ""
	apstrZaikoShimeJyokyoStatus = ""
	xSql = ""
	xSql = xSql & "SELECT 企業CD"
	xSql = xSql & "     , 締年月"
	xSql = xSql & "     , 処理ｽﾃｰﾀｽ"
	xSql = xSql & "  FROM VG_在庫締最新状況"
	xSql = xSql & " WHERE 企業CD = " & apintKigyoCd
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afExecIsanTorikeshi(meisai.asp):" & err.Description & "【SQL】" & xSql , "Error", "GKF130")
			Call asDisplayMsg(91)
			Exit Function
		Case SQL_SUCCESS
			apstrZaikoShimeJyokyoYM     = CStr(xTempTbl(1,0))
			apstrZaikoShimeJyokyoStatus = CStr(xTempTbl(2,0))
			If apstrZaikoShimeJyokyoStatus = "1" Then
				Call csOutputLogTxt(err.number, "afExecIsanTorikeshi(meisai.asp):在庫締処理中のため違算消込できませんでした。時間をおいて再度実行してください。" , "Error", "GKF130")
				Call asDisplayMsg(6)
				Exit Function
			End If
	End Select
	
	
	'----------------------------------------------
	' 在庫ｺﾝﾄﾛｰﾙチェック
	'----------------------------------------------
	apblnZaikoCtrlExists = False
	apstrZaikoCtrlShimeYM = ""
    aplngKeihiKeijoKbn = 0
    aplngTankaKbnS = 0
	xSql = ""
	xSql = xSql & "SELECT IsNull(締年月, '')"
    xSql = xSql & ",経費科目在庫計上区分"
    xSql = xSql & ",単価計算区分2"
	xSql = xSql & "  FROM M_在庫ｺﾝﾄﾛｰﾙ"
	xSql = xSql & " WHERE 企業CD = " & apintKigyoCd
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afExecIsanTorikeshi(meisai.asp):" & err.Description & "【SQL】" & xSql , "Error", "GKF130")
			Call asDisplayMsg(91)
			Exit Function
		Case SQL_SUCCESS
			apblnZaikoCtrlExists = True
			apstrZaikoCtrlShimeYM = xTempTbl(0,0)
            aplngKeihiKeijoKbn = CLng(xTempTbl(1,0))
            aplngTankaKbnS = CLng(xTempTbl(2,0))
	End Select
	
	If apblnZaikoCtrlExists = True Then
		Dim xstrShimeYM
		Dim xStartYMD
		Dim xEndYMD
		Call csGetGetudo(xDenp(3,0), apintKigyoKessanDay, apintKigyoGetsudoFlag, xstrShimeYM)
		
		'指定精算仕入日が締処理済みかチェック
		xSql = ""
		xSql = xSql & "SELECT 締年月"
		xSql = xSql & "  FROM M_在庫ｺﾝﾄﾛｰﾙ"
		xSql = xSql & " WHERE 企業CD = " & apintKigyoCd
		xSql = xSql & "   AND 締年月 >= '" & xstrShimeYM & "'"
		Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "afExecIsanTorikeshi(meisai.asp):" & err.Description & "【SQL】" & xSql , "Error", "GKF130")
				Call asDisplayMsg(91)
				Exit Function
			Case SQL_SUCCESS
				'在庫締済のため違算消込不可
				Call csGetGetudoDate(xTempTbl(0,0), apintKigyoKessanDay, apintKigyoGetsudoFlag, xStartYMD, xEndYMD)
				apKaikakeShime = "在庫締済みです<BR>" & xEndYMD & "以前の精算仕入日の入力および修正はできません"
				Call asDisplayMsg(5)
				Exit Function
		End Select
		
		'指定精算仕入日が在庫管理期間内かチェック
		If apstrZaikoCtrlShimeYM <> "" Then
			'在庫締を行ったことがある場合
			xSql = ""
			xSql = xSql & "SELECT LEFT(REPLACE(CONVERT(varchar,DATEADD(m,3,締年月 + '/01'),120),'-','/'),7) AS 締年月"
			xSql = xSql & "  FROM M_在庫ｺﾝﾄﾛｰﾙ"
			xSql = xSql & " WHERE 企業CD = " & apintKigyoCd
			xSql = xSql & "   AND LEFT(REPLACE(CONVERT(varchar,DATEADD(m,2,締年月 + '/01'),120),'-','/'),7) < '" & xstrShimeYM & "'"
			Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
				Case SQL_NG
					Call csOutputLogTxt(err.number, "afExecIsanTorikeshi(meisai.asp):" & err.Description & "【SQL】" & xSql , "Error", "GKF130")
					Call asDisplayMsg(91)
					Exit Function
				Case SQL_SUCCESS
					'在庫管理期間外のため違算消込不可
					Call csGetGetudoDate(xTempTbl(0,0), apintKigyoKessanDay, apintKigyoGetsudoFlag, xStartYMD, xEndYMD)
					apKaikakeShime = "在庫締以降２ヶ月間のデータのみ修正可能です<br>" & xStartYMD & "以降の精算仕入日の修正はできません"
					Call asDisplayMsg(5)
					Exit Function
			End Select
		Else
			'まだ一度も在庫締めが行われていない場合(システム日付を元に範囲をチェック)
			xSql = ""
			xSql = xSql & "SELECT dbo.fn_GetGetsudo(LEFT(REPLACE(CONVERT(varchar,DATEADD(m,-1,GETDATE()),120),'-','/'),10), " & apintKigyoKessanDay & "," & apintKigyoGetsudoFlag & ")"
			Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
				Case SQL_NG, SQL_DATA_NONE
					Call csOutputLogTxt(err.number, "afExecIsanTorikeshi(meisai.asp):" & err.Description & "【SQL】" & xSql , "Error", "GKF130")
					Call asDisplayMsg(91)
					Exit Function
				Case SQL_SUCCESS
					If xTempTbl(0, 0) > xstrShimeYM Then
						xSql = ""
						xSql = xSql & "SELECT 終了日"
						xSql = xSql & "  FROM dbo.fn_GetGetsudoHanni(dbo.fn_GetGetsudo(LEFT(REPLACE(CONVERT(varchar,DATEADD(m,-2,GETDATE()),120),'-','/'),10), " & apintKigyoKessanDay & ", " & apintKigyoGetsudoFlag & "), " & apintKigyoKessanDay & ", " & apintKigyoGetsudoFlag & ")"
						Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
							Case SQL_NG, SQL_DATA_NONE
								Call csOutputLogTxt(err.number, "afExecIsanTorikeshi(meisai.asp):" & err.Description & "【SQL】" & xSql , "Error", "GKF130")
								Call asDisplayMsg(91)
								Exit Function
							Case SQL_SUCCESS
								apKaikakeShime = "『" & xTempTbl(0, 0) & "』以前の精算仕入日の修正はできません"
								Call asDisplayMsg(5)
								Exit Function
						End Select
					End If
			End Select
			xSql = ""
			xSql = xSql & "SELECT dbo.fn_GetGetsudo(LEFT(REPLACE(CONVERT(varchar,GETDATE(),120),'-','/'),10), " & apintKigyoKessanDay & "," & apintKigyoGetsudoFlag & ")"
			Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
				Case SQL_NG, SQL_DATA_NONE
					Call csOutputLogTxt(err.number, "afExecIsanTorikeshi(meisai.asp):" & err.Description & "【SQL】" & xSql , "Error", "GKF130")
					Call asDisplayMsg(91)
					Exit Function
				Case SQL_SUCCESS
					If xTempTbl(0, 0) < xstrShimeYM Then
						xSql = ""
						xSql = xSql & "SELECT 開始日"
						xSql = xSql & "  FROM dbo.fn_GetGetsudoHanni(dbo.fn_GetGetsudo(LEFT(REPLACE(CONVERT(varchar,DATEADD(m,1,GETDATE()),120),'-','/'),10), " & apintKigyoKessanDay & ", " & apintKigyoGetsudoFlag & "), " & apintKigyoKessanDay & ", " & apintKigyoGetsudoFlag & ")"
						Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
							Case SQL_NG, SQL_DATA_NONE
								Call csOutputLogTxt(err.number, "afExecIsanTorikeshi(meisai.asp):" & err.Description & "【SQL】" & xSql , "Error", "GKF130")
								Call asDisplayMsg(91)
								Exit Function
							Case SQL_SUCCESS
								apKaikakeShime = "『" & xTempTbl(0, 0) & "』以降の精算仕入日の修正はできません"
								Call asDisplayMsg(5)
								Exit Function
						End Select
					End If
			End Select
		End If
		
	End If
	
	'----------------------------------------------
	' 違算消込処理実行
	'----------------------------------------------
	objConn.BeginTrans
	If Not afExecIsanTorikeshiMain(apintKigyoCd, apintDenpyoNo) Then
		objConn.RollbackTrans
		Exit Function
	End If
	
	'----------------------------------------------
	' 在庫締状況チェック（コミット前）
	'----------------------------------------------
	If apblnZaikoCtrlExists = True Then
		xSql = ""
		xSql = xSql & "SELECT 企業CD"
		xSql = xSql & "     , 締年月"
		xSql = xSql & "     , 処理ｽﾃｰﾀｽ"
		xSql = xSql & "  FROM VG_在庫締最新状況"
		xSql = xSql & " WHERE 企業CD    = " & apintKigyoCd
		xSql = xSql & "   AND 締年月    = '" & apstrZaikoShimeJyokyoYM & "'"
		xSql = xSql & "   AND 処理ｽﾃｰﾀｽ = " & apstrZaikoShimeJyokyoStatus
		Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "afExecIsanTorikeshi(meisai.asp):" & err.Description & "【SQL】" & xSql , "Error", "GKF130")
				Call asDisplayMsg(91)
				objConn.RollbackTrans
				Exit Function
			Case SQL_DATA_NONE '締状況に変化あり
				Call csOutputLogTxt(err.number, "afExecIsanTorikeshi(meisai.asp):在庫締処理中のため違算消込できませんでした。時間をおいて再度実行してください。" , "Error", "GKF130")
				Call asDisplayMsg(6)
				objConn.RollbackTrans
				Exit Function
		End Select
	End If
	
	'コミット
	objConn.CommitTrans
	
	'正常終了
	afExecIsanTorikeshi = True
	
End Function




Function afExecIsanTorikeshiMain(apintKigyoCd, apintDenpyoNo)
'************************************************************************
'*  関数名      : Function afExecIsanTorikeshiMain()
'*  機能概要    : 違算消込処理を実行
'*  引数        : apintKigyoCd  : 企業CD
'*              : apintDenpyoNo : 伝票CD
'*  戻り値      : True:成功、False:失敗
'*  備考        : Rev 15.11.19ではいろいろと[PS_仕入伝票更新2014](Rev 15.10.28)を参照した改修を実施
'*  更新履歴    : Rev 11.12.9 afExecIsanTorikeshiから外部化してG_在庫F更新処理を追加 by 鈴木
'*              : Rev 15.11.19 No.15_062 棚卸評価単価の計上仕様改善 G_在庫Fの更新方法修正 by 吉村
'*              : Rev 16.10.12 違算消込で数量0に訂正した場合に、その月に他の仕入データが無いと最終仕入単価が0で更新される不具合修正 by 森川
'*              : Rev 19.5.8 軽減税率対応(s-57)のため処理を追加 by 小川
'*              　S_仕入伝票HF、S_仕入伝票MF、S_仕入伝票ｻﾌﾞHFに項目の追加と、違算消込を行った伝票を削除する処理を追加
'*              : Rev 19.7.31  【保守対応】LOOP JOIN 追加によるレスポンス対応 by tamura
'************************************************************************
	Dim xstrSysDate
	Dim xIdx
	Dim xSql
	Dim xRecCont
	Dim xTempCnt
	Dim xTempTbl()
	Dim xDenpyoTbl()
	Dim xZaikoShimeYM
	Dim xZaikoShimeStartYMD
	Dim xZaikoShimeEndYMD
	Dim xZaikoShimeTougetsuFlag
	Dim xTanaSaishinYMD
	Dim xTanaKikanSaishinYMD
	
    '在庫調整(追加)用変数
    Dim xstrDate_Prev               '精算仕入日(更新前)
    Dim xstrGetsudo_Prev            '精算仕入日月度(更新前)
    Dim xlngTsukiKbn                '月区分 (0:当月,1:翌月)
    Dim xlngTsukiKbn_Prev           '月区分(更新前) (0:当月,1:翌月)
    Dim xlngUpdateTypeOfLastShiire  '最終仕入更新区分 (0:更新なし、1:今回データで更新、2:既存仕入伝票データで更新)
    Dim xstrGetsudoNext_From        '翌月度範囲(From)
    Dim xstrGetsudoNext_To          '翌月度範囲(TO)
    Dim xstrTouLastShiireDate       '当月末最終仕入日
    Dim xcurTouLastHonbuTanka       '当月末本部最終仕入単価
    Dim xcurTouLastTenpoTanka       '当月末最終仕入単価
    Dim xstrYokuLastShiireDate      '翌月末最終仕入日
    Dim xcurYokuLastHonbuTanka      '翌月末本部最終仕入単価
    Dim xcurYokuLastTenpoTanka      '翌月末最終仕入単価
    
On Error Resume Next
	
	afExecIsanTorikeshiMain = False
	
	xstrSysDate = cfSetDatetime()
    xstrDate_Prev = ""
	
	'----------------------------------------------
	' 在庫調整(削除)
	'----------------------------------------------
	'M_在庫ｺﾝﾄﾛｰﾙが存在する企業のみ在庫調整(削除)を行う
	If apblnZaikoCtrlExists = True Then
		
		'伝票明細情報取得
		xSql = ""
		xSql = xSql & "SELECT S_仕入伝票HF.企業CD"
		xSql = xSql & "     , S_仕入伝票HF.店舗CD"
		xSql = xSql & "     , S_仕入伝票HF.部門CD"
		xSql = xSql & "     , S_仕入伝票MF.企業食材CD"
		xSql = xSql & "     , S_仕入伝票HF.精算仕入日"
        If aplngKeihiKeijoKbn = 0 Then
            '経費科目在庫計上区分=0（計上しない）の場合、経費科目は数量・金額を更新しない
            xSql = xSql & "     , CASE WHEN M_科目.経費区分 = 1 THEN 0 ELSE (CASE WHEN S_仕入伝票HF.伝票区分 = 1 THEN -1 ELSE 1 END * 仕入数量) END"
            xSql = xSql & "     , CASE WHEN M_科目.経費区分 = 1 THEN 0 ELSE (CASE WHEN S_仕入伝票HF.伝票区分 = 1 THEN -1 ELSE 1 END * 店舗仕入金額) END"
            xSql = xSql & "     , CASE WHEN M_科目.経費区分 = 1 THEN 0 ELSE (CASE WHEN S_仕入伝票HF.伝票区分 = 1 THEN -1 ELSE 1 END * 仕入金額) END"
        Else
    		xSql = xSql & "     , CASE WHEN S_仕入伝票HF.伝票区分 = 1 THEN -1 ELSE 1 END * 仕入数量"
    		xSql = xSql & "     , CASE WHEN S_仕入伝票HF.伝票区分 = 1 THEN -1 ELSE 1 END * 店舗仕入金額"
    		xSql = xSql & "     , CASE WHEN S_仕入伝票HF.伝票区分 = 1 THEN -1 ELSE 1 END * 仕入金額"
        End If
		xSql = xSql & "  FROM S_仕入伝票MF"
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       S_仕入伝票HF"
		xSql = xSql & "    ON S_仕入伝票MF.企業CD = S_仕入伝票HF.企業CD"
		xSql = xSql & "   AND S_仕入伝票MF.企業伝票番号 = S_仕入伝票HF.企業伝票番号"
        If aplngKeihiKeijoKbn = 0 Then
            xSql = xSql & " LEFT JOIN M_科目"
            xSql = xSql & " ON M_科目.企業CD = S_仕入伝票HF.企業CD"
            xSql = xSql & " AND M_科目.科目CD = S_仕入伝票HF.科目CD"
        End If
		xSql = xSql & " WHERE S_仕入伝票HF.企業CD = " & apintKigyoCd
		xSql = xSql & "   AND S_仕入伝票HF.企業伝票番号 = " & apintDenpyoNo
		xSql = xSql & " ORDER BY"
		xSql = xSql & "       S_仕入伝票MF.企業食材CD"
		Select Case cfMkArraySearchData(xSql, xTempCnt, xDenpyoTbl, False)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "afExecIsanTorikeshiMain(meisai.asp):" & err.Description & "【SQL】" & xSql , "Error", "GKF130")
				Call asDisplayMsg(92)
				Exit Function
		End Select
		
		'対象データが存在する場合のみ以降の処理を実行
		If xTempCnt > 0 Then
            '精算仕入日(在庫調整(削除)時)の保持
            xstrDate_Prev = CStr(xDenpyoTbl(4, xIdx))
            
			For xIdx = 0 To Ubound(xDenpyoTbl, 2)
				
				'G_在庫Fの存在チェック
				xZaikoShimeYM = ""
				xSql = ""
				xSql = xSql & "SELECT 年月"
				xSql = xSql & "     , REPLACE(CONVERT(varchar(7),DateAdd(m,1,CONVERT(datetime,年月 + '/01')),120),'-','/')"
				xSql = xSql & "  FROM G_在庫F"
				xSql = xSql & " WHERE 企業CD     =  " & xDenpyoTbl(0, xIdx)
				xSql = xSql & "   AND 店舗CD     =  " & xDenpyoTbl(1, xIdx)
				xSql = xSql & "   AND 部門CD     =  " & xDenpyoTbl(2, xIdx)
				xSql = xSql & "   AND 企業食材CD = '" & xDenpyoTbl(3, xIdx) & "'"
				Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
					Case SQL_NG
						Call csOutputLogTxt(err.number, "afExecIsanTorikeshiMain(meisai.asp):" & err.Description & "【SQL】" & xSql , "Error", "GKF130")
						Call asDisplayMsg(92)
						Exit Function
					Case SQL_SUCCESS
						'G_在庫Fの対象年月取得
						xZaikoShimeYM = xTempTbl(0, 0)
						'当月範囲内かチェック
						Call csGetGetudoDate(xTempTbl(0, 0), apintKigyoKessanDay, apintKigyoGetsudoFlag, xZaikoShimeStartYMD, xZaikoShimeEndYMD)
						If (xDenpyoTbl(4, xIdx) >= xZaikoShimeStartYMD) And (xDenpyoTbl(4, xIdx) <= xZaikoShimeEndYMD) Then
							xZaikoShimeTougetsuFlag = True
						Else
							'翌月範囲内かチェック
							Call csGetGetudoDate(xTempTbl(1, 0), apintKigyoKessanDay, apintKigyoGetsudoFlag, xZaikoShimeStartYMD, xZaikoShimeEndYMD)
							If (xDenpyoTbl(4, xIdx) >= xZaikoShimeStartYMD) And (xDenpyoTbl(4, xIdx) <= xZaikoShimeEndYMD) Then
								'翌月範囲内
								xZaikoShimeTougetsuFlag = False
							Else
								'在庫管理対象期間外の場合エラー
								apKaikakeShime = Left(xZaikoShimeYM, 4) & "年" & Right(xZaikoShimeYM,2) & "月の在庫締処理が行われていません"
								Call asDisplayMsg(5)
								Exit Function
							End If
						End If
				End Select
				
				'G_在庫Fのデータが存在する場合のみ以降の処理を実行
				If xZaikoShimeYM <> "" Then
					
					'最新棚卸日の取得
					xTanaSaishinYMD = "0000/00/00"
					xSql = ""
					xSql = xSql & "SELECT ISNULL(MAX(年月日), '0000/00/00')"
					xSql = xSql & "  FROM G_棚卸F"
					xSql = xSql & " WHERE 企業CD     =  " & xDenpyoTbl(0, xIdx)
				    xSql = xSql & "   AND 店舗CD     =  " & xDenpyoTbl(1, xIdx)
				    xSql = xSql & "   AND 部門CD     =  " & xDenpyoTbl(2, xIdx)
				    xSql = xSql & "   AND 企業食材CD = '" & xDenpyoTbl(3, xIdx) & "'"
					Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
						Case SQL_NG
							Call csOutputLogTxt(err.number, "afExecIsanTorikeshiMain(meisai.asp):" & err.Description & "【SQL】" & xSql , "Error", "GKF130")
							Call asDisplayMsg(92)
							Exit Function
						Case SQL_SUCCESS
							xTanaSaishinYMD = xTempTbl(0, 0)
					End Select
					
					'G_在庫Fの当月期間内の最新棚卸日の取得
					Dim xStartYMD
					Dim xEndYMD
					Call csGetGetudoDate(xZaikoShimeYM, apintKigyoKessanDay, apintKigyoGetsudoFlag, xStartYMD, xEndYMD)
					xTanaKikanSaishinYMD = "0000/00/00"
					xSql = ""
					xSql = xSql & "SELECT ISNULL(MAX(年月日),'0000/00/00')"
					xSql = xSql & "  FROM G_棚卸F"
					xSql = xSql & " WHERE 企業CD     =  " & xDenpyoTbl(0, xIdx)
				    xSql = xSql & "   AND 店舗CD     =  " & xDenpyoTbl(1, xIdx)
				    xSql = xSql & "   AND 部門CD     =  " & xDenpyoTbl(2, xIdx)
				    xSql = xSql & "   AND 企業食材CD = '" & xDenpyoTbl(3, xIdx) & "'"
				    xSql = xSql & "   AND 年月日 BETWEEN '" & xStartYMD & "' AND '" & xEndYMD & "'"					
					Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
						Case SQL_NG
							Call csOutputLogTxt(err.number, "afExecIsanTorikeshiMain(meisai.asp):" & err.Description & "【SQL】" & xSql , "Error", "GKF130")
							Call asDisplayMsg(92)
							Exit Function
						Case SQL_SUCCESS
							xTanaKikanSaishinYMD = xTempTbl(0, 0)
					End Select
					
					'G_在庫Fの更新
					xSql = ""
					xSql = xSql & "UPDATE G_在庫F"
					xSql = xSql & "   SET ﾕｰｻﾞID = '" & Session("LogonID") & "'"
					xSql = xSql & "     , 更新日付 = '" & xstrSysDate & "'"
					'当月分
					If xZaikoShimeTougetsuFlag = True Then
						xSql = xSql & "     , 当月仕入入庫数       = 当月仕入入庫数       - " & xDenpyoTbl(5, xIdx)
						xSql = xSql & "     , 当月仕入入庫金額     = 当月仕入入庫金額     - " & xDenpyoTbl(6, xIdx)
						xSql = xSql & "     , 当月本部仕入入庫金額 = 当月本部仕入入庫金額 - " & xDenpyoTbl(7, xIdx)
						If xDenpyoTbl(4, xIdx) <= xTanaKikanSaishinYMD Then
							xSql = xSql & "     , 当月棚卸出庫数   = 当月棚卸出庫数   - " & xDenpyoTbl(5, xIdx)
							xSql = xSql & "     , 当月棚卸出庫金額 = 当月棚卸出庫金額 - " & xDenpyoTbl(6, xIdx)
						End If
					End If
					'翌月分
					If xZaikoShimeTougetsuFlag = False Then
						xSql = xSql & "     , 翌月仕入入庫数       = 翌月仕入入庫数       - " & xDenpyoTbl(5, xIdx)
						xSql = xSql & "     , 翌月仕入入庫金額     = 翌月仕入入庫金額     - " & xDenpyoTbl(6, xIdx)
						xSql = xSql & "     , 翌月本部仕入入庫金額 = 翌月本部仕入入庫金額 - " & xDenpyoTbl(7, xIdx)
					End If
					If ((xZaikoShimeTougetsuFlag = False) Or (xZaikoShimeTougetsuFlag = True And xTanaKikanSaishinYMD = "0000/00/00")) And (xDenpyoTbl(4, xIdx) <= xTanaSaishinYMD) Then
						xSql = xSql & "     , 翌月棚卸出庫数   = 翌月棚卸出庫数   - " & xDenpyoTbl(5, xIdx)
						xSql = xSql & "     , 翌月棚卸出庫金額 = 翌月棚卸出庫金額 - " & xDenpyoTbl(6, xIdx)
					End If
					'現在数量
					If (xDenpyoTbl(4, xIdx) > xTanaSaishinYMD) Then
						xSql = xSql & "     , 現在庫数   = 現在庫数   - " & xDenpyoTbl(5, xIdx)
						xSql = xSql & "     , 現在庫金額 = 現在庫金額 - " & xDenpyoTbl(6, xIdx)
					End If
					xSql = xSql & " WHERE 企業CD     =  " & xDenpyoTbl(0, xIdx)
				    xSql = xSql & "   AND 店舗CD     =  " & xDenpyoTbl(1, xIdx)
				    xSql = xSql & "   AND 部門CD     =  " & xDenpyoTbl(2, xIdx)
				    xSql = xSql & "   AND 企業食材CD = '" & xDenpyoTbl(3, xIdx) & "'"
					objConn.EXECUTE xSql,xRecCont
					If err<>0 then
						Call csOutputLogTxt(err.number, "afExecIsanTorikeshiMain(meisai.asp):" & err.Description & "【SQL】" & xSql , "Error", "GKF130")
						Call asDisplayMsg(92)
						Exit Function
					End If
					
				End If
				
			Next
		End If
		
	End If
	
	
	'----------------------------------------------
	' 仕入伝票明細の削除 ⇒ 売上伝票から登録
	'----------------------------------------------
	'S_仕入伝票MFの削除
	xSql = ""
	xSql = xSql & "DELETE "
	xSql = xSql & "  FROM S_仕入伝票MF"
	xSql = xSql & " WHERE 企業CD = " & apintKigyoCd
	xSql = xSql & "   AND 企業伝票番号 = " & apintDenpyoNo
	objConn.EXECUTE xSql,xRecCont
	If err<>0 then
		Call csOutputLogTxt(err.number, "afExecIsanTorikeshiMain(meisai.asp):" & err.Description & "【SQL】" & xSql , "Error", "GKF130")
		Call asDisplayMsg(92)
		Exit Function
	End If
	'S_仕入伝票MFの挿入
	xSql = ""
	xSql = xSql & "INSERT INTO S_仕入伝票MF"
	xSql = xSql & "     ( 企業CD, 企業伝票番号, 行番号, 企業食材CD, 業者食材CD"
	xSql = xSql & "     , 発注数量, 出荷数量, 仕入数量, 店舗仕入単価, 店舗仕入金額, 仕入単価, 仕入金額"
	xSql = xSql & "     , ﾕｰｻﾞID, 更新日付"
	xSql = xSql & "     , 消費税区分, 消費税率区分, 税抜単価, 店舗税抜単価, 単価消費税, 店舗単価消費税"
	xSql = xSql & "     ) "
	xSql = xSql & "SELECT 企業CD, 企業伝票番号, 行番号, 企業食材CD, 業者食材CD"
	xSql = xSql & "     , 発注数量, 出荷数量, 売上数量, 店舗売上単価, 店舗売上金額, 売上単価, 売上金額"
	xSql = xSql & "     , '" & Session("LogonID") & "', '" & xstrSysDate & "'"
	xSql = xSql & "     , 消費税区分, 消費税率区分, 税抜単価, 店舗税抜単価, 単価消費税, 店舗単価消費税"
	xSql = xSql & "  FROM S_売上伝票MF"
	xSql = xSql & " WHERE 企業CD = " & apintKigyoCd
	xSql = xSql & "   AND 企業伝票番号 = " & apintDenpyoNo
	objConn.EXECUTE xSql,xRecCont
	If err<>0 then
		Call csOutputLogTxt(err.number, "afExecIsanTorikeshiMain(meisai.asp):" & err.Description & "【SQL】" & xSql , "Error", "GKF130")
		Call asDisplayMsg(93)
		Exit Function
	End If
	
	
	'----------------------------------------------
	' 仕入伝票ヘッダの更新
	'----------------------------------------------
	xSql = ""
	xSql = xSql & "UPDATE S_仕入伝票HF"
	xSql = xSql & "   SET 精算仕入日 = S_売上伝票HF.売上日"
	xSql = xSql & "     , 店舗伝票合計金額 = S_売上伝票HF.店舗伝票合計金額"
	xSql = xSql & "     , 店舗伝票外税対象金額 = S_売上伝票HF.店舗伝票外税対象金額"
	xSql = xSql & "     , 店舗伝票外税消費税金額 = S_売上伝票HF.店舗伝票外税消費税金額"
	xSql = xSql & "     , 伝票合計金額 = S_売上伝票HF.伝票合計金額"
	xSql = xSql & "     , 伝票外税対象金額 = S_売上伝票HF.伝票外税対象金額"
	xSql = xSql & "     , 伝票外税消費税金額 = S_売上伝票HF.伝票外税消費税金額"
	xSql = xSql & "     , ﾕｰｻﾞID = '" & Session("LogonID") & "'"
	xSql = xSql & "     , 更新日付 = '" & xstrSysDate & "'"
	xSql = xSql & "     , 返品元年月 = S_売上伝票HF.返品元年月"
	xSql = xSql & "     , 旧税率ﾌﾗｸﾞ = S_売上伝票HF.旧税率ﾌﾗｸﾞ"
	xSql = xSql & "     , 店舗伝票外税対象金額_標準税率対象 = S_売上伝票HF.店舗伝票外税対象金額_標準税率対象"
	xSql = xSql & "     , 店舗伝票外税対象金額_軽減税率対象 = S_売上伝票HF.店舗伝票外税対象金額_軽減税率対象"
	xSql = xSql & "     , 店舗伝票外税消費税金額_標準税率対象 = S_売上伝票HF.店舗伝票外税消費税金額_標準税率対象"
	xSql = xSql & "     , 店舗伝票外税消費税金額_軽減税率対象 = S_売上伝票HF.店舗伝票外税消費税金額_軽減税率対象"
	xSql = xSql & "     , 伝票外税対象金額_標準税率対象 = S_売上伝票HF.伝票外税対象金額_標準税率対象"
	xSql = xSql & "     , 伝票外税対象金額_軽減税率対象 = S_売上伝票HF.伝票外税対象金額_軽減税率対象"
	xSql = xSql & "     , 伝票外税消費税金額_標準税率対象 = S_売上伝票HF.伝票外税消費税金額_標準税率対象"
	xSql = xSql & "     , 伝票外税消費税金額_軽減税率対象 = S_売上伝票HF.伝票外税消費税金額_軽減税率対象"
	xSql = xSql & "  FROM S_売上伝票HF"
	xSql = xSql & " WHERE S_売上伝票HF.企業CD = S_仕入伝票HF.企業CD"
	xSql = xSql & "   AND S_売上伝票HF.企業伝票番号 = S_仕入伝票HF.企業伝票番号"
	xSql = xSql & "   AND S_仕入伝票HF.企業CD = " & apintKigyoCd
	xSql = xSql & "   AND S_仕入伝票HF.企業伝票番号 = " & apintDenpyoNo
	objConn.EXECUTE xSql,xRecCont
	If err<>0 then
		Call csOutputLogTxt(err.number, "afExecIsanTorikeshiMain(meisai.asp):" & err.Description & "【SQL】" & xSql , "Error", "GKF130")
		Call asDisplayMsg(94)
		Exit Function
	End If

	'----------------------------------------------
	' S_仕入伝票ｻﾌﾞHF
	'----------------------------------------------
	xSql = ""
	xSql = xSql & "UPDATE S_仕入伝票ｻﾌﾞHF"
	xSql = xSql & "   SET 配送ﾊﾟﾀｰﾝCD = S_売上伝票ｻﾌﾞHF.配送ﾊﾟﾀｰﾝCD"
	xSql = xSql & "     , 消費税率 = S_売上伝票ｻﾌﾞHF.消費税率"
	xSql = xSql & "     , 伝票内税消費税金額 = S_売上伝票ｻﾌﾞHF.伝票内税消費税金額"
	xSql = xSql & "     , 店舗伝票内税消費税金額 = S_売上伝票ｻﾌﾞHF.店舗伝票内税消費税金額"
	xSql = xSql & "     , ﾕｰｻﾞID = '" & Session("LogonID") & "'"
	xSql = xSql & "     , 更新日付 = '" & xstrSysDate & "'"
	xSql = xSql & "     , 消費税率_軽減 = S_売上伝票ｻﾌﾞHF.消費税率_軽減"
	xSql = xSql & "     , 店舗伝票内税対象金額 = S_売上伝票ｻﾌﾞHF.店舗伝票内税対象金額"
	xSql = xSql & "     , 店舗伝票内税対象金額_標準税率対象 = S_売上伝票ｻﾌﾞHF.店舗伝票内税対象金額_標準税率対象"
	xSql = xSql & "     , 店舗伝票内税対象金額_軽減税率対象 = S_売上伝票ｻﾌﾞHF.店舗伝票内税対象金額_軽減税率対象"
	xSql = xSql & "     , 店舗伝票内税消費税金額_標準税率対象 = S_売上伝票ｻﾌﾞHF.店舗伝票内税消費税金額_標準税率対象"
	xSql = xSql & "     , 店舗伝票内税消費税金額_軽減税率対象 = S_売上伝票ｻﾌﾞHF.店舗伝票内税消費税金額_軽減税率対象"
	xSql = xSql & "     , 伝票内税対象金額 = S_売上伝票ｻﾌﾞHF.伝票内税対象金額"
	xSql = xSql & "     , 伝票内税対象金額_標準税率対象 = S_売上伝票ｻﾌﾞHF.伝票内税対象金額_標準税率対象"
	xSql = xSql & "     , 伝票内税対象金額_軽減税率対象 = S_売上伝票ｻﾌﾞHF.伝票内税対象金額_軽減税率対象"
	xSql = xSql & "     , 伝票内税消費税金額_標準税率対象 = S_売上伝票ｻﾌﾞHF.伝票内税消費税金額_標準税率対象"
	xSql = xSql & "     , 伝票内税消費税金額_軽減税率対象 = S_売上伝票ｻﾌﾞHF.伝票内税消費税金額_軽減税率対象"
	xSql = xSql & "     , 伝票非課税対象金額 = S_売上伝票ｻﾌﾞHF.伝票非課税対象金額"
	xSql = xSql & "     , 店舗伝票非課税対象金額 = S_売上伝票ｻﾌﾞHF.店舗伝票非課税対象金額"
	xSql = xSql & "  FROM S_売上伝票ｻﾌﾞHF"
	xSql = xSql & " WHERE S_売上伝票ｻﾌﾞHF.企業CD = S_仕入伝票ｻﾌﾞHF.企業CD"
	xSql = xSql & "   AND S_売上伝票ｻﾌﾞHF.企業伝票番号 = S_仕入伝票ｻﾌﾞHF.企業伝票番号"
	xSql = xSql & "   AND S_売上伝票ｻﾌﾞHF.企業CD = " & apintKigyoCd
	xSql = xSql & "   AND S_売上伝票ｻﾌﾞHF.企業伝票番号 = " & apintDenpyoNo
	objConn.EXECUTE xSql,xRecCont
	If err<>0 then
		Call csOutputLogTxt(err.number, "afExecIsanTorikeshiMain(meisai.asp):" & err.Description & "【SQL】" & xSql , "Error", "GKF130")
		Call asDisplayMsg(97)
		Exit Function
	End If

	'----------------------------------------------
	' 違算消込時、消し込みした伝票はS_違算伝票明細から削除
	'----------------------------------------------
	'S_違算伝票明細から削除
	if agintOldFlg = 0 then
	    xSql = ""
	    xSql = xSql & "DELETE "
	    xSql = xSql & "  FROM S_違算伝票明細"
	    xSql = xSql & " WHERE 企業CD = " & apintKigyoCd
	    xSql = xSql & "   AND 企業伝票番号 = " & apintDenpyoNo
	    objConn.EXECUTE xSql,xRecCont
	    If err<>0 then
		    Call csOutputLogTxt(err.number, "afExecIsanTorikeshiMain(meisai.asp):" & err.Description & "【SQL】" & xSql , "Error", "GKF130")
		    Call asDisplayMsg(98)
		    Exit Function
	    End If
	End If
	
	'----------------------------------------------
	' 在庫調整(追加)
	'----------------------------------------------
	If apblnZaikoCtrlExists = True Then
		
		'伝票明細情報取得
		xSql = ""
		xSql = xSql & "SELECT S_仕入伝票HF.企業CD"
		xSql = xSql & "     , S_仕入伝票HF.店舗CD"
		xSql = xSql & "     , S_仕入伝票HF.部門CD"
		xSql = xSql & "     , S_仕入伝票MF.企業食材CD"
		xSql = xSql & "     , S_仕入伝票HF.精算仕入日"
        If aplngKeihiKeijoKbn = 0 Then
            '経費科目在庫計上区分=0（計上しない）の場合、経費科目は数量・金額を更新しない
            xSql = xSql & "     , CASE WHEN M_科目.経費区分 = 1 THEN 0 ELSE (CASE WHEN S_仕入伝票HF.伝票区分 = 1 THEN -1 ELSE 1 END * 仕入数量) END"
            xSql = xSql & "     , CASE WHEN M_科目.経費区分 = 1 THEN 0 ELSE (CASE WHEN S_仕入伝票HF.伝票区分 = 1 THEN -1 ELSE 1 END * 店舗仕入金額) END"
            xSql = xSql & "     , CASE WHEN M_科目.経費区分 = 1 THEN 0 ELSE (CASE WHEN S_仕入伝票HF.伝票区分 = 1 THEN -1 ELSE 1 END * 仕入金額) END"
        Else
    		xSql = xSql & "     , CASE WHEN S_仕入伝票HF.伝票区分 = 1 THEN -1 ELSE 1 END * 仕入数量"
    		xSql = xSql & "     , CASE WHEN S_仕入伝票HF.伝票区分 = 1 THEN -1 ELSE 1 END * 店舗仕入金額"
    		xSql = xSql & "     , CASE WHEN S_仕入伝票HF.伝票区分 = 1 THEN -1 ELSE 1 END * 仕入金額"
        End If
		xSql = xSql & "     , S_仕入伝票MF.店舗仕入単価"
		xSql = xSql & "     , S_仕入伝票MF.仕入単価"
		xSql = xSql & "     , S_仕入伝票HF.伝票区分"
		xSql = xSql & "  FROM S_仕入伝票MF"
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       S_仕入伝票HF"
		xSql = xSql & "    ON S_仕入伝票MF.企業CD = S_仕入伝票HF.企業CD"
		xSql = xSql & "   AND S_仕入伝票MF.企業伝票番号 = S_仕入伝票HF.企業伝票番号"
        If aplngKeihiKeijoKbn = 0 Then
            xSql = xSql & " LEFT JOIN M_科目"
            xSql = xSql & " ON M_科目.企業CD = S_仕入伝票HF.企業CD"
            xSql = xSql & " AND M_科目.科目CD = S_仕入伝票HF.科目CD"
        End If
		xSql = xSql & " WHERE S_仕入伝票HF.企業CD = " & apintKigyoCd
		xSql = xSql & "   AND S_仕入伝票HF.企業伝票番号 = " & apintDenpyoNo
		xSql = xSql & " ORDER BY"
		xSql = xSql & "       S_仕入伝票MF.企業食材CD"
		Select Case cfMkArraySearchData(xSql, xTempCnt, xDenpyoTbl, False)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "afExecIsanTorikeshiMain(meisai.asp):" & err.Description & "【SQL】" & xSql , "Error", "GKF130")
				Call asDisplayMsg(92)
				Exit Function
		End Select
		
		'対象データが存在する場合のみ以降の処理を実行
		If xTempCnt > 0 Then
			For xIdx = 0 To Ubound(xDenpyoTbl, 2)
				Dim xZaikoInsetFlag
				xZaikoInsetFlag = False
				
				'G_在庫Fの存在チェック
				xZaikoShimeYM = ""
				xSql = ""
				xSql = xSql & "SELECT 年月"
				xSql = xSql & "     , REPLACE(CONVERT(varchar(7),DateAdd(m,1,CONVERT(datetime,年月 + '/01')),120),'-','/')"
				xSql = xSql & "     , ISNULL(当月末最終仕入日, '')"
				xSql = xSql & "     , ISNULL(翌月末最終仕入日, '')"
				xSql = xSql & "  FROM G_在庫F"
				xSql = xSql & " WHERE 企業CD     =  " & xDenpyoTbl(0, xIdx)
				xSql = xSql & "   AND 店舗CD     =  " & xDenpyoTbl(1, xIdx)
				xSql = xSql & "   AND 部門CD     =  " & xDenpyoTbl(2, xIdx)
				xSql = xSql & "   AND 企業食材CD = '" & xDenpyoTbl(3, xIdx) & "'"
				Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
					Case SQL_NG
						Call csOutputLogTxt(err.number, "afExecIsanTorikeshiMain(meisai.asp):" & err.Description & "【SQL】" & xSql , "Error", "GKF130")
						Call asDisplayMsg(92)
						Exit Function
					Case SQL_DATA_NONE
						'G_在庫Fが存在しない場合、システム日付から当年月を取得する
						xSql = ""
						xSql = xSql & "SELECT 対象年月"
						xSql = xSql & "     , REPLACE(CONVERT(varchar(7),DateAdd(m,1,CONVERT(datetime,対象年月 + '/01')),120),'-','/')"
						If apstrZaikoCtrlShimeYM = "" Then
							'在庫締をまだ一度も実行していない場合 ⇒ システム日付-1ヶ月を使用
							xSql = xSql & "  FROM (SELECT CONVERT(varchar(7),dbo.fn_GetGetsudo(REPLACE(CONVERT(varchar(10),DateAdd(m,-1,GETDATE()),120),'-','/'), " & apintKigyoKessanDay & ", " & apintKigyoGetsudoFlag & ")) AS 対象年月"
							xSql = xSql & "       ) WK_TBL"
						Else
							'在庫締を実行したことがある場合 ⇒ 在庫締年月+1ヶ月を使用
							xSql = xSql & "  FROM (SELECT REPLACE(CONVERT(varchar(7),DateAdd(m,1,CONVERT(datetime,'" & apstrZaikoCtrlShimeYM & "' + '/01')),120),'-','/') AS 対象年月"
							xSql = xSql & "       ) WK_TBL"
						End If
						Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
							Case SQL_NG, SQL_DATA_NONE
								Call csOutputLogTxt(err.number, "afExecIsanTorikeshiMain(meisai.asp):" & err.Description & "【SQL】" & xSql , "Error", "GKF130")
								Call asDisplayMsg(92)
								Exit Function
							Case SQL_SUCCESS
								xZaikoShimeYM = xTempTbl(0, 0)
						End Select
						'G_在庫F登録フラグを立てる
						xZaikoInsetFlag = True
                        xstrTouLastShiireDate = ""
                        xstrYokuLastShiireDate = ""
                    Case Else
                        xstrTouLastShiireDate = CStr(xTempTbl(2, 0))
                        xstrYokuLastShiireDate = CStr(xTempTbl(3, 0))
				End Select
				'G_在庫Fの対象年月取得
				xZaikoShimeYM = xTempTbl(0, 0)
				'当月範囲内かチェック
				Call csGetGetudoDate(xTempTbl(0, 0), apintKigyoKessanDay, apintKigyoGetsudoFlag, xZaikoShimeStartYMD, xZaikoShimeEndYMD)
				If (xDenpyoTbl(4, xIdx) >= xZaikoShimeStartYMD) And (xDenpyoTbl(4, xIdx) <= xZaikoShimeEndYMD) Then
					xZaikoShimeTougetsuFlag = True
				Else
					'翌月範囲内かチェック
					Call csGetGetudoDate(xTempTbl(1, 0), apintKigyoKessanDay, apintKigyoGetsudoFlag, xZaikoShimeStartYMD, xZaikoShimeEndYMD)
					If (xDenpyoTbl(4, xIdx) >= xZaikoShimeStartYMD) And (xDenpyoTbl(4, xIdx) <= xZaikoShimeEndYMD) Then
						'翌月範囲内
						xZaikoShimeTougetsuFlag = False
					Else
						'在庫管理対象期間外の場合エラー
						apKaikakeShime = Left(xZaikoShimeYM, 4) & "年" & Right(xZaikoShimeYM,2) & "月の在庫締処理が行われていません"
						Call asDisplayMsg(5)
						Exit Function
					End If
				End If
                '対象月判定
                If xZaikoShimeTougetsuFlag Then
                    xlngTsukiKbn = 0
                Else
                    xlngTsukiKbn = 1
                End If
                Call csGetGetudo(xstrDate_Prev,apintKigyoKessanDay,apintKigyoGetsudoFlag,xstrGetsudo_Prev)
                If xstrGetsudo_Prev = CStr(xZaikoShimeYM) Then
                    xlngTsukiKbn_Prev = 0
                Else
                    xlngTsukiKbn_Prev = 1
                End If
				
				'G_在庫Fの登録or更新処理
				If xZaikoInsetFlag = True Then
                    If CLng(xDenpyoTbl(5, xIdx)) <> 0 Then
                        '在庫ファイルが存在しない場合、仕入数量≠０ならば、G_在庫Fへ登録
    					
    					'G_在庫F登録処理
    					xSql = ""
    					xSql = xSql & "INSERT INTO G_在庫F"
    					xSql = xSql & "     ( 企業CD"
    					xSql = xSql & "     , 店舗CD"
    					xSql = xSql & "     , 部門CD"
    					xSql = xSql & "     , 企業食材CD"
    					xSql = xSql & "     , 年月"
    					xSql = xSql & "     , 当月仕入入庫数"
    					xSql = xSql & "     , 当月仕入入庫金額"
    					xSql = xSql & "     , 当月本部仕入入庫金額"
    					xSql = xSql & "     , 翌月仕入入庫数"
    					xSql = xSql & "     , 翌月仕入入庫金額"
    					xSql = xSql & "     , 翌月本部仕入入庫金額"
    					xSql = xSql & "     , 現在庫数"
    					xSql = xSql & "     , 現在庫金額"
    					xSql = xSql & "     , 現移動平均単価"
    					xSql = xSql & "     , 当月末最終仕入日"
    					xSql = xSql & "     , 当月末本部最終仕入単価"
    					xSql = xSql & "     , 当月末最終仕入単価"
    					xSql = xSql & "     , 翌月末最終仕入日"
    					xSql = xSql & "     , 翌月末本部最終仕入単価"
    					xSql = xSql & "     , 翌月末最終仕入単価"
    					xSql = xSql & "     , ﾕｰｻﾞID"
    					xSql = xSql & "     , 更新日付"
    					xSql = xSql & ") VALUES"
    					xSql = xSql & "     ( " & xDenpyoTbl(0, xIdx)
    					xSql = xSql & "     , " & xDenpyoTbl(1, xIdx)
    					xSql = xSql & "     , " & xDenpyoTbl(2, xIdx)
    					xSql = xSql & "     , '" & xDenpyoTbl(3, xIdx) & "'"
    					xSql = xSql & "     , '" & xZaikoShimeYM & "'"
    					If xZaikoShimeTougetsuFlag = True Then
    						xSql = xSql & "     , " & xDenpyoTbl(5, xIdx)
    						xSql = xSql & "     , " & xDenpyoTbl(6, xIdx)
    						xSql = xSql & "     , " & xDenpyoTbl(7, xIdx)
    						xSql = xSql & "     , 0"
    						xSql = xSql & "     , 0"
    						xSql = xSql & "     , 0"
    					Else
    						xSql = xSql & "     , 0"
    						xSql = xSql & "     , 0"
    						xSql = xSql & "     , 0"
    						xSql = xSql & "     , " & xDenpyoTbl(5, xIdx)
    						xSql = xSql & "     , " & xDenpyoTbl(6, xIdx)
    						xSql = xSql & "     , " & xDenpyoTbl(7, xIdx)
    					End If
    					xSql = xSql & "     , " & xDenpyoTbl(5, xIdx)
    					xSql = xSql & "     , " & xDenpyoTbl(6, xIdx)
    					If xDenpyoTbl(5, xIdx) = "0" Then
    						xSql = xSql & "     , 0"
    					Else
    						xSql = xSql & "     , ROUND((" & xDenpyoTbl(6, xIdx) & " / " & xDenpyoTbl(5, xIdx) & "), 2)"
    					End If
                        If xZaikoShimeTougetsuFlag = True Then
        					xSql = xSql & "     , '" & xDenpyoTbl(4, xIdx) & "'"
                        Else
                            xSql = xSql & "     , NULL"
                        End If
    					xSql = xSql & "     , " & xDenpyoTbl(8, xIdx)
    					xSql = xSql & "     , " & xDenpyoTbl(9, xIdx)
    					xSql = xSql & "     , '" & xDenpyoTbl(4, xIdx) & "'"
    					xSql = xSql & "     , " & xDenpyoTbl(8, xIdx)
    					xSql = xSql & "     , " & xDenpyoTbl(9, xIdx)
    					xSql = xSql & "     , '" & Session("LogonID") & "'"
    					xSql = xSql & "     , '" & xstrSysDate & "'"
    					xSql = xSql & ")"
    					objConn.EXECUTE xSql,xRecCont
    					If err<>0 then
    						Call csOutputLogTxt(err.number, "afExecIsanTorikeshiMain(meisai.asp):" & err.Description & "【SQL】" & xSql , "Error", "GKF130")
    						Call asDisplayMsg(94)
    						Exit Function
    					End If
    					
                    End If
				Else
					
					'最新棚卸日の取得
					xTanaSaishinYMD = "0000/00/00"
					xSql = ""
					xSql = xSql & "SELECT ISNULL(MAX(年月日), '0000/00/00')"
					xSql = xSql & "  FROM G_棚卸F"
					xSql = xSql & " WHERE 企業CD     =  " & xDenpyoTbl(0, xIdx)
				    xSql = xSql & "   AND 店舗CD     =  " & xDenpyoTbl(1, xIdx)
				    xSql = xSql & "   AND 部門CD     =  " & xDenpyoTbl(2, xIdx)
				    xSql = xSql & "   AND 企業食材CD = '" & xDenpyoTbl(3, xIdx) & "'"
					Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
						Case SQL_NG
							Call csOutputLogTxt(err.number, "afExecIsanTorikeshiMain(meisai.asp):" & err.Description & "【SQL】" & xSql , "Error", "GKF130")
							Call asDisplayMsg(93)
							Exit Function
						Case SQL_SUCCESS
							xTanaSaishinYMD = xTempTbl(0, 0)
					End Select
					
					'G_在庫Fの当月期間内の最新棚卸日の取得
					Dim xStartYMD2
					Dim xEndYMD2
					Call csGetGetudoDate(xZaikoShimeYM, apintKigyoKessanDay, apintKigyoGetsudoFlag, xStartYMD2, xEndYMD2)
					xTanaKikanSaishinYMD = "0000/00/00"
					xSql = ""
					xSql = xSql & "SELECT ISNULL(MAX(年月日),'0000/00/00')"
					xSql = xSql & "  FROM G_棚卸F"
					xSql = xSql & " WHERE 企業CD     =  " & xDenpyoTbl(0, xIdx)
				    xSql = xSql & "   AND 店舗CD     =  " & xDenpyoTbl(1, xIdx)
				    xSql = xSql & "   AND 部門CD     =  " & xDenpyoTbl(2, xIdx)
				    xSql = xSql & "   AND 企業食材CD = '" & xDenpyoTbl(3, xIdx) & "'"
				    xSql = xSql & "   AND 年月日 BETWEEN '" & xStartYMD2 & "' AND '" & xEndYMD2 & "'"					
					Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
						Case SQL_NG
							Call csOutputLogTxt(err.number, "afExecIsanTorikeshiMain(meisai.asp):" & err.Description & "【SQL】" & xSql , "Error", "GKF130")
							Call asDisplayMsg(93)
							Exit Function
						Case SQL_SUCCESS
							xTanaKikanSaishinYMD = xTempTbl(0, 0)
					End Select
                    
                    '在庫F更新前判定・最終仕入更新区分 (0:更新なし、1:今回データで更新、2:既存仕入伝票データで更新)
                    xlngUpdateTypeOfLastShiire = 0
                    xSql = ""
                    xSql = xSql & "SELECT dbo.fn_GetUpdateTypeOfLastShiire"
                    xSql = xSql & "(" & xDenpyoTbl(10, xIdx)            '伝票区分
                    xSql = xSql & "," & xDenpyoTbl(5, xIdx)             '仕入数量
                    xSql = xSql & ",'" & xDenpyoTbl(4, xIdx) & "'"      '精算仕入日
                    xSql = xSql & ",'" & xstrDate_Prev & "'"            '精算仕入日(更新前)（※新規伝票時は空文字）
                    xSql = xSql & "," & xlngTsukiKbn                    '月区分 (0:当月,1:翌月)
                    xSql = xSql & "," & xlngTsukiKbn_Prev               '月区分(更新前) (0:当月,1:翌月)
                    xSql = xSql & ",'" & xstrTouLastShiireDate & "'"    '当月末最終仕入日
                    xSql = xSql & ",'" & xstrYokuLastShiireDate & "'"   '翌月末最終仕入日
                    xSql = xSql & ")"
                    Select Case cfGetSearchData(xSql, xlngUpdateTypeOfLastShiire, False)
                    Case SQL_SUCCESS
                        xlngUpdateTypeOfLastShiire = CLng(xlngUpdateTypeOfLastShiire)
                    Case Else
                        Call csOutputLogTxt(err.number, "afExecIsanTorikeshiMain(meisai.asp):" & err.Description & "【SQL】" & xSql , "Error", "GKF130")
                        Call asDisplayMsg(93)
                        Exit Function
                    End Select
					
                    If Not(xlngUpdateTypeOfLastShiire = 0 And CLng(xDenpyoTbl(5, xIdx)) = 0) Then
    					'G_在庫F更新処理
    					xSql = ""
    					xSql = xSql & "UPDATE G_在庫F"
    					xSql = xSql & "   SET ﾕｰｻﾞID = '" & Session("LogonID") & "'"
    					xSql = xSql & "     , 更新日付 = '" & xstrSysDate & "'"
    					'当月分
    					If xZaikoShimeTougetsuFlag = True Then
    						xSql = xSql & "     , 当月仕入入庫数 = 当月仕入入庫数 + " & xDenpyoTbl(5, xIdx)
    						xSql = xSql & "     , 当月仕入入庫金額 = 当月仕入入庫金額 + " & xDenpyoTbl(6, xIdx)
    						xSql = xSql & "     , 当月本部仕入入庫金額 = 当月本部仕入入庫金額 + " & xDenpyoTbl(7, xIdx)
    						If xDenpyoTbl(4, xIdx) <= xTanaKikanSaishinYMD Then
    							xSql = xSql & "     , 当月棚卸出庫数 = 当月棚卸出庫数 + " & xDenpyoTbl(5, xIdx)
    							xSql = xSql & "     , 当月棚卸出庫金額 = 当月棚卸出庫金額 + " & xDenpyoTbl(6, xIdx)
    						End If
                            If xlngUpdateTypeOfLastShiire = 1 Then
        						xSql = xSql & "     , 当月末最終仕入日 = CASE WHEN IsNull(当月末最終仕入日, '') <= '" & xDenpyoTbl(4, xIdx) & "'"
        						xSql = xSql & "                               THEN '" & xDenpyoTbl(4, xIdx) & "'"
        						xSql = xSql & "                               ELSE 当月末最終仕入日"
        						xSql = xSql & "                           END "
        						xSql = xSql & "     , 当月末最終仕入単価 = CASE WHEN IsNull(当月末最終仕入日, '') <= '" & xDenpyoTbl(4, xIdx) & "'"
        						xSql = xSql & "                                 THEN " & xDenpyoTbl(8, xIdx)
        						xSql = xSql & "                                 ELSE 当月末最終仕入単価"
        						xSql = xSql & "                             END "
        						xSql = xSql & "     , 当月末本部最終仕入単価 = CASE WHEN IsNull(当月末最終仕入日, '') <= '" & xDenpyoTbl(4, xIdx) & "'"
        						xSql = xSql & "                                     THEN " & xDenpyoTbl(9, xIdx)
        						xSql = xSql & "                                     ELSE 当月末本部最終仕入単価"
        						xSql = xSql & "                                 END "
                            End If
    					End If
    					'翌月分
    					If xZaikoShimeTougetsuFlag = False Then
    						xSql = xSql & "     , 翌月仕入入庫数 = 翌月仕入入庫数 + " & xDenpyoTbl(5, xIdx)
    						xSql = xSql & "     , 翌月仕入入庫金額 = 翌月仕入入庫金額 + " & xDenpyoTbl(6, xIdx)
    						xSql = xSql & "     , 翌月本部仕入入庫金額 = 翌月本部仕入入庫金額 + " & xDenpyoTbl(7, xIdx)
    					End If
    					If ((xZaikoShimeTougetsuFlag = False) Or (xZaikoShimeTougetsuFlag = True And xTanaKikanSaishinYMD = "0000/00/00")) And (xDenpyoTbl(4, xIdx) <= xTanaSaishinYMD) Then
    						xSql = xSql & "     , 翌月棚卸出庫数 = 翌月棚卸出庫数   - " & xDenpyoTbl(5, xIdx)
    						xSql = xSql & "     , 翌月棚卸出庫金額 = 翌月棚卸出庫金額 - " & xDenpyoTbl(6, xIdx)
    					End If
                        If xlngUpdateTypeOfLastShiire = 1 Then
        					xSql = xSql & "     , 翌月末最終仕入日 = CASE WHEN IsNull(翌月末最終仕入日, '') <= '" & xDenpyoTbl(4, xIdx) & "'"
        					xSql = xSql & "                               THEN '" & xDenpyoTbl(4, xIdx) & "'"
        					xSql = xSql & "                               ELSE 翌月末最終仕入日"
        					xSql = xSql & "                           END "
        					xSql = xSql & "     , 翌月末最終仕入単価 = CASE WHEN IsNull(翌月末最終仕入日, '') <= '" & xDenpyoTbl(4, xIdx) & "'"
        					xSql = xSql & "                                 THEN " & xDenpyoTbl(8, xIdx)
        					xSql = xSql & "                                 ELSE 翌月末最終仕入単価"
        					xSql = xSql & "                             END "
        					xSql = xSql & "     , 翌月末本部最終仕入単価 = CASE WHEN IsNull(翌月末最終仕入日, '') <= '" & xDenpyoTbl(4, xIdx) & "'"
        					xSql = xSql & "                                     THEN " & xDenpyoTbl(9, xIdx)
        					xSql = xSql & "                                     ELSE 翌月末本部最終仕入単価"
        					xSql = xSql & "                                 END "
                        End If
    					'現在数量
    					If (xDenpyoTbl(4, xIdx) > xTanaSaishinYMD) Then
    						xSql = xSql & "     , 現在庫数   = 現在庫数   + " & xDenpyoTbl(5, xIdx)
    						xSql = xSql & "     , 現在庫金額 = 現在庫金額 + " & xDenpyoTbl(6, xIdx)
    					End If
    					If (xDenpyoTbl(4, xIdx) > xTanaSaishinYMD) Then
    						xSql = xSql & "     , 現移動平均単価 = ROUND((CASE WHEN (現在庫数 + " & xDenpyoTbl(5, xIdx) & ") = 0"
    						xSql = xSql & "                                    THEN 0"
    						xSql = xSql & "                                    ELSE (現在庫金額 + " & xDenpyoTbl(6, xIdx) & ") / (現在庫数 + " & xDenpyoTbl(5, xIdx) & ")"
    						xSql = xSql & "                                END ), 2)"
    					Else
    						xSql = xSql & "     , 現移動平均単価 = ROUND((CASE WHEN 現在庫数 = 0"
    						xSql = xSql & "                                    THEN 0"
    						xSql = xSql & "                                    ELSE 現在庫金額 / 現在庫数"
    						xSql = xSql & "                                END ), 2)"
    					End If
    					xSql = xSql & " WHERE 企業CD     =  " & xDenpyoTbl(0, xIdx)
    				    xSql = xSql & "   AND 店舗CD     =  " & xDenpyoTbl(1, xIdx)
    				    xSql = xSql & "   AND 部門CD     =  " & xDenpyoTbl(2, xIdx)
    				    xSql = xSql & "   AND 企業食材CD = '" & xDenpyoTbl(3, xIdx) & "'"
    					
    					objConn.EXECUTE xSql,xRecCont
    					If err<>0 then
    						Call csOutputLogTxt(err.number, "afExecIsanTorikeshiMain(meisai.asp):" & err.Description & "【SQL】" & xSql , "Error", "GKF130")
    						Call asDisplayMsg(94)
    						Exit Function
    					End If
                    End If
					
                    If xlngUpdateTypeOfLastShiire = 2 Then
                        '既存仕入伝票データで最終仕入を更新
                        
                        '当月最終仕入情報取得
                        xSql = ""
                        xSql = xSql & "SELECT TOP 1"
                        xSql = xSql & " [S_仕入伝票HF].[精算仕入日]"
                        xSql = xSql & ",[S_仕入伝票MF].[仕入単価]"
                        xSql = xSql & ",[S_仕入伝票MF].[店舗仕入単価]"
                        xSql = xSql & " FROM [S_仕入伝票HF]"
                        xSql = xSql & " INNER JOIN [S_仕入伝票MF]"
                        xSql = xSql & " ON [S_仕入伝票MF].[企業CD] = [S_仕入伝票HF].[企業CD]"
                        xSql = xSql & " AND [S_仕入伝票MF].[企業伝票番号] = [S_仕入伝票HF].[企業伝票番号]"
                        xSql = xSql & " WHERE [S_仕入伝票HF].[企業CD] = " & xDenpyoTbl(0, xIdx)
                        xSql = xSql & " AND [S_仕入伝票HF].[店舗CD] = " & xDenpyoTbl(1, xIdx)
                        If aplngTankaKbnS <> 1 Then
                            xSql = xSql & " AND [S_仕入伝票HF].[部門CD] = " & xDenpyoTbl(2, xIdx)
                        End If
                        xSql = xSql & " AND [S_仕入伝票MF].[企業食材CD] = '" & xDenpyoTbl(3, xIdx) & "'"
                        xSql = xSql & " AND [S_仕入伝票MF].[仕入数量] > 0"
                        xSql = xSql & " AND [S_仕入伝票HF].[伝票区分] = 0"
                        xSql = xSql & " AND [S_仕入伝票HF].[精算仕入日] BETWEEN '" & xStartYMD2 & "' AND '" & xEndYMD2 & "'"
                        xSql = xSql & " ORDER BY"
                        xSql = xSql & " [S_仕入伝票HF].[精算仕入日] DESC"
                        xSql = xSql & ",[S_仕入伝票HF].[更新日付] DESC"
                        Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
                        Case SQL_SUCCESS
                            xstrTouLastShiireDate = CStr(xTempTbl(0, 0))
                            xcurTouLastHonbuTanka = CCur(xTempTbl(1, 0))
                            xcurTouLastTenpoTanka = CCur(xTempTbl(2, 0))
                        Case SQL_DATA_NONE
                            xstrTouLastShiireDate = ""
                            xcurTouLastHonbuTanka = 0
                            xcurTouLastTenpoTanka = 0
                        Case Else
                            Call csOutputLogTxt(err.number, "afExecIsanTorikeshiMain(meisai.asp):" & err.Description & "【SQL】" & xSql , "Error", "GKF130")
                            Call asDisplayMsg(95)
                            Exit Function
                        End Select
                        
                        '翌月範囲
                        Call csGetGetudoDate(DateAdd("m", 1, xZaikoShimeYM + "/01"), apintKigyoKessanDay, apintKigyoGetsudoFlag, xstrGetsudoNext_From, xstrGetsudoNext_To)
                        
                        '当月～翌月最終仕入情報取得
                        xSql = ""
                        xSql = xSql & "SELECT TOP 1"
                        xSql = xSql & " [S_仕入伝票HF].[精算仕入日]"
                        xSql = xSql & ",[S_仕入伝票MF].[仕入単価]"
                        xSql = xSql & ",[S_仕入伝票MF].[店舗仕入単価]"
                        xSql = xSql & " FROM [S_仕入伝票HF]"
                        xSql = xSql & " INNER JOIN [S_仕入伝票MF]"
                        xSql = xSql & " ON [S_仕入伝票MF].[企業CD] = [S_仕入伝票HF].[企業CD]"
                        xSql = xSql & " AND [S_仕入伝票MF].[企業伝票番号] = [S_仕入伝票HF].[企業伝票番号]"
                        xSql = xSql & " WHERE [S_仕入伝票HF].[企業CD] = " & xDenpyoTbl(0, xIdx)
                        xSql = xSql & " AND [S_仕入伝票HF].[店舗CD] = " & xDenpyoTbl(1, xIdx)
                        If aplngTankaKbnS <> 1 Then
                            xSql = xSql & " AND [S_仕入伝票HF].[部門CD] = " & xDenpyoTbl(2, xIdx)
                        End If
                        xSql = xSql & " AND [S_仕入伝票MF].[企業食材CD] = '" & xDenpyoTbl(3, xIdx) & "'"
                        xSql = xSql & " AND [S_仕入伝票MF].[仕入数量] > 0"
                        xSql = xSql & " AND [S_仕入伝票HF].[伝票区分] = 0"
                        xSql = xSql & " AND [S_仕入伝票HF].[精算仕入日] BETWEEN '" & xStartYMD2 & "' AND '" & xstrGetsudoNext_To & "'"
                        xSql = xSql & " ORDER BY"
                        xSql = xSql & " [S_仕入伝票HF].[精算仕入日] DESC"
                        xSql = xSql & ",[S_仕入伝票HF].[更新日付] DESC"
                        Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
                        Case SQL_SUCCESS
                            xstrYokuLastShiireDate = CStr(xTempTbl(0, 0))
                            xcurYokuLastHonbuTanka = CCur(xTempTbl(1, 0))
                            xcurYokuLastTenpoTanka = CCur(xTempTbl(2, 0))
                        Case SQL_DATA_NONE
                            xstrYokuLastShiireDate = ""
                            xcurYokuLastHonbuTanka = 0
                            xcurYokuLastTenpoTanka = 0
                        Case Else
                            Call csOutputLogTxt(err.number, "afExecIsanTorikeshiMain(meisai.asp):" & err.Description & "【SQL】" & xSql , "Error", "GKF130")
                            Call asDisplayMsg(95)
                            Exit Function
                        End Select
                        
                        '在庫F更新（最終仕入）
                        xSql = ""
                        xSql = xSql & "UPDATE G_在庫F SET"
                        xSql = xSql & " 当月末最終仕入日       = '" & xstrTouLastShiireDate & "'"
                        xSql = xSql & ",当月末本部最終仕入単価 = " & cfIIf(xstrTouLastShiireDate <> "", xcurTouLastHonbuTanka, "前月末本部最終仕入単価")
                        xSql = xSql & ",当月末最終仕入単価 = " & cfIIf(xstrTouLastShiireDate <> "", xcurTouLastTenpoTanka, "前月末最終仕入単価")
                        xSql = xSql & ",翌月末最終仕入日       = '" & xstrYokuLastShiireDate & "'"
                        xSql = xSql & ",翌月末本部最終仕入単価 = " & cfIIf(xstrYokuLastShiireDate <> "", xcurYokuLastHonbuTanka, "前月末本部最終仕入単価")
                        xSql = xSql & ",翌月末最終仕入単価     = " & cfIIf(xstrYokuLastShiireDate <> "", xcurYokuLastTenpoTanka, "前月末最終仕入単価")
                        xSql = xSql & ",ﾕｰｻﾞID = '" & Session("LogonID") & "'"
                        xSql = xSql & ",更新日付 = '" & xstrSysDate & "'"
                        xSql = xSql & " WHERE 企業CD = " & xDenpyoTbl(0, xIdx)
                        xSql = xSql & " AND 店舗CD = " & xDenpyoTbl(1, xIdx)
                        If aplngTankaKbnS <> 1 Then
                            xSql = xSql & " AND 部門CD = " & xDenpyoTbl(2, xIdx)
                        End If
                        xSql = xSql & " AND 企業食材CD = '" & xDenpyoTbl(3, xIdx) & "'"
                        If Not cfExecSql(xSql) Then
                            Call csOutputLogTxt(err.number, "afExecIsanTorikeshiMain(meisai.asp):" & err.Description & "【SQL】" & xSql , "Error", "GKF130")
                            Call asDisplayMsg(95)
                            Exit Function
                        End If
                    End If
				End If
				
                If aplngTankaKbnS = 1 And ((xZaikoInsetFlag And CLng(xDenpyoTbl(5, xIdx)) <> 0) Or xlngUpdateTypeOfLastShiire = 1) Then
                    '単価計算区分2=1（店舗単位）の場合、他部門の最終仕入単価情報を更新
                    xSql = ""
                    xSql = xSql & "UPDATE G_在庫F SET"
                    xSql = xSql & " ﾕｰｻﾞID = '" & Session("LogonID") & "'"
                    xSql = xSql & ",更新日付 = '" & xstrSysDate & "'"
                    If xZaikoShimeTougetsuFlag = True Then
                        xSql = xSql & ",当月末最終仕入日       = CASE WHEN (CASE WHEN 当月末最終仕入日 IS NULL THEN '' ELSE 当月末最終仕入日 END) <= '" & xDenpyoTbl(4, xIdx) & "' THEN '" & xDenpyoTbl(4, xIdx) & "' ELSE 当月末最終仕入日 END"
                        xSql = xSql & ",当月末本部最終仕入単価 = CASE WHEN (CASE WHEN 当月末最終仕入日 IS NULL THEN '' ELSE 当月末最終仕入日 END) <= '" & xDenpyoTbl(4, xIdx) & "' THEN " & xDenpyoTbl(8, xIdx) & " ELSE 当月末本部最終仕入単価 END"
                        xSql = xSql & ",当月末最終仕入単価     = CASE WHEN (CASE WHEN 当月末最終仕入日 IS NULL THEN '' ELSE 当月末最終仕入日 END) <= '" & xDenpyoTbl(4, xIdx) & "' THEN " & xDenpyoTbl(9, xIdx) & " ELSE 当月末最終仕入単価 END"
                    End If
                    xSql = xSql & ",翌月末最終仕入日       = CASE WHEN (CASE WHEN 翌月末最終仕入日 IS NULL THEN '' ELSE 翌月末最終仕入日 END) <= '" & xDenpyoTbl(4, xIdx) & "' THEN '" & xDenpyoTbl(4, xIdx) & "' ELSE 翌月末最終仕入日 END"
                    xSql = xSql & ",翌月末本部最終仕入単価 = CASE WHEN (CASE WHEN 翌月末最終仕入日 IS NULL THEN '' ELSE 翌月末最終仕入日 END) <= '" & xDenpyoTbl(4, xIdx) & "' THEN " & xDenpyoTbl(8, xIdx) & " ELSE 翌月末本部最終仕入単価 END"
                    xSql = xSql & ",翌月末最終仕入単価     = CASE WHEN (CASE WHEN 翌月末最終仕入日 IS NULL THEN '' ELSE 翌月末最終仕入日 END) <= '" & xDenpyoTbl(4, xIdx) & "' THEN " & xDenpyoTbl(9, xIdx) & " ELSE 翌月末最終仕入単価 END"
                    xSql = xSql & " WHERE 企業CD = " & xDenpyoTbl(0, xIdx)
                    xSql = xSql & " AND 店舗CD = " & xDenpyoTbl(1, xIdx)
                    xSql = xSql & " AND 部門CD <> " & xDenpyoTbl(2, xIdx)
                    xSql = xSql & " AND 企業食材CD = '" & xDenpyoTbl(3, xIdx) & "'"
                    If Not cfExecSql(xSql) Then
                        Call csOutputLogTxt(err.number, "afExecIsanTorikeshiMain(meisai.asp):" & err.Description & "【SQL】" & xSql , "Error", "GKF130")
                        Call asDisplayMsg(96)
                        Exit Function
                    End If
                End If
			Next
		End If
	End If
	
	
	'正常終了
	afExecIsanTorikeshiMain = True
	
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
'*              : Rev 19.5.8 軽減税率対応(s-57)のため処理を追加 by 小川
'*                消費税区分,消費税率区分の項目を取得し、取得した値を元に画面に表示する文字を判別する処理を追加
'*              : Rev 19.7.31  【保守対応】LOOP JOIN 追加によるレスポンス対応 by tamura
'************************************************************************
Dim apIsHonbu
Dim xSql
	
	if agstrKingaku = 1 then
		apIsHonbu = True
	Else
		apIsHonbu = False
	End If
	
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
	xSql = xSql & ",売上伝票F.売上消費税区分 "
	xSql = xSql & ",仕入伝票F.仕入消費税区分 "
	xSql = xSql & ",売上伝票F.売上消費税率区分 "
	xSql = xSql & ",仕入伝票F.仕入消費税率区分 "

	xSql = xSql & " FROM ("
	'売上伝票F
	xSql = xSql & "(SELECT S_売上伝票HF.企業CD,S_売上伝票HF.店舗CD,S_売上伝票HF.企業伝票番号,S_売上伝票MF.行番号"
	xSql = xSql & ",S_売上伝票MF.企業食材CD,S_売上伝票HF.仕入先CD,S_売上伝票MF.売上数量"
	If apIsHonbu Then
		xSql = xSql & ",S_売上伝票MF.売上単価 AS 売上単価,S_売上伝票MF.売上金額 AS 売上金額"
	Else
		xSql = xSql & ",S_売上伝票MF.店舗売上単価 AS 売上単価,S_売上伝票MF.店舗売上金額 AS 売上金額"
	End If
	xSql = xSql & ",S_売上伝票HF.伝票区分"

	xSql = xSql & ",CASE "
	xSql = xSql & "S_売上伝票MF.消費税区分  "
	xSql = xSql & "WHEN 0 THEN '外税'  "
	xSql = xSql & "WHEN 1 THEN '内税' "
	xSql = xSql & "WHEN 2 THEN '非課税'  "
	xSql = xSql & "ELSE ''  "
	xSql = xSql & "END 売上消費税区分  "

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
	xSql = xSql & "(SELECT S_仕入伝票HF.企業CD,S_仕入伝票HF.店舗CD,S_仕入伝票HF.企業伝票番号,S_仕入伝票MF.行番号"
	xSql = xSql & ",S_仕入伝票MF.企業食材CD,S_仕入伝票HF.仕入先CD,S_仕入伝票MF.仕入数量"
	If apIsHonbu Then
		xSql = xSql & ",S_仕入伝票MF.仕入単価 AS 仕入単価,S_仕入伝票MF.仕入金額 AS 仕入金額"
	Else
		xSql = xSql & ",S_仕入伝票MF.店舗仕入単価 AS 仕入単価,S_仕入伝票MF.店舗仕入金額 AS 仕入金額"
	End If
	xSql = xSql & ",S_仕入伝票HF.伝票区分"

	xSql = xSql & ",CASE "
	xSql = xSql & "S_仕入伝票MF.消費税区分 "
	xSql = xSql & "WHEN 0 THEN '外税' "
	xSql = xSql & "WHEN 1 THEN '内税' "
	xSql = xSql & "WHEN 2 THEN '非課税' "
	xSql = xSql & "ELSE '' "
	xSql = xSql & "END 仕入消費税区分 "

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
	xSql = xSql & ",売上伝票F.売上消費税区分 "
	xSql = xSql & ",仕入伝票F.仕入消費税区分 "
	xSql = xSql & ",売上伝票F.売上消費税率区分 "
	xSql = xSql & ",仕入伝票F.仕入消費税率区分 "

	xSql = xSql & " FROM ("
	'仕入伝票F
	xSql = xSql & "(SELECT S_仕入伝票HF.企業CD,S_仕入伝票HF.店舗CD,S_仕入伝票HF.企業伝票番号,S_仕入伝票MF.行番号"
	xSql = xSql & ",S_仕入伝票MF.企業食材CD,S_仕入伝票HF.仕入先CD,S_仕入伝票MF.仕入数量"
	If apIsHonbu Then
		xSql = xSql & ",S_仕入伝票MF.仕入単価 AS 仕入単価,S_仕入伝票MF.仕入金額 AS 仕入金額"
	Else
		xSql = xSql & ",S_仕入伝票MF.店舗仕入単価 AS 仕入単価,S_仕入伝票MF.店舗仕入金額 AS 仕入金額"
	End If
	xSql = xSql & ",S_仕入伝票HF.伝票区分"

	xSql = xSql & ",CASE "
	xSql = xSql & "S_仕入伝票MF.消費税区分 "
	xSql = xSql & "WHEN 0 THEN '外税' "
	xSql = xSql & "WHEN 1 THEN '内税' "
	xSql = xSql & "WHEN 2 THEN '非課税' "
	xSql = xSql & "ELSE '' "
	xSql = xSql & "END 仕入消費税区分 "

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
	xSql = xSql & "(SELECT S_売上伝票HF.企業CD,S_売上伝票HF.店舗CD,S_売上伝票HF.企業伝票番号,S_売上伝票MF.行番号"
	xSql = xSql & ",S_売上伝票MF.企業食材CD,S_売上伝票HF.仕入先CD,S_売上伝票MF.売上数量"
	If apIsHonbu Then
		xSql = xSql & ",S_売上伝票MF.売上単価 AS 売上単価,S_売上伝票MF.売上金額 AS 売上金額"
	Else
		xSql = xSql & ",S_売上伝票MF.店舗売上単価 AS 売上単価,S_売上伝票MF.店舗売上金額 AS 売上金額"
	End If
	xSql = xSql & ",S_売上伝票HF.伝票区分"

	xSql = xSql & ",CASE "
	xSql = xSql & "S_売上伝票MF.消費税区分  "
	xSql = xSql & "WHEN 0 THEN '外税'  "
	xSql = xSql & "WHEN 1 THEN '内税' "
	xSql = xSql & "WHEN 2 THEN '非課税'  "
	xSql = xSql & "ELSE ''  "
	xSql = xSql & "END 売上消費税区分  "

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
	xSql = xSql & " LEFT LOOP JOIN VM_企業店舗食材"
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
	xSql = xSql & " ORDER BY 売上伝票F.行番号"
	
	afGetMeisaiShougouSQL=xSql
	
End Function


Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名      : asDisplayMsg()
'*  版数        : 001
'*  機能概要    : メッセージ表示HTML文作成
'*  引数        : apintMsgCd:メッセージCD
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2001/04/13 Ver 001 版数を001とする  by 林田
'*              : 2006/10/13 Ver 6.10.13 違算消込機能追加 by T.Yoshimura
'*              : Rev 21.1.21  No.181 在庫締と在庫操作のタイミング重複時の不正データ生成回避対応（s-1078） by 鈴木
'************************************************************************
Dim apstrMsg
	Select Case apintMsgCd
	Case 1
		apstrMsg = "検索データはありませんでした"
	Case 2
		apstrMsg = "違算消込が完了しました"
	Case 3
		apstrMsg = "未出荷の伝票は違算消込できません"
	Case 4
		apstrMsg = "未検品の伝票は違算消込できません"
	Case 5
		apstrMsg = apKaikakeShime
	Case 6
		apstrMsg = "在庫締処理中のため違算消込できませんでした。時間をおいて再度実行してください。"
	Case Else
		'apstrMsg = "データベースエラー<br>(管理者に問い合わせてください)"
		apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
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
