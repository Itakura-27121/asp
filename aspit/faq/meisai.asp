<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../food/common/include.asp"-->
<!--#INCLUDE FILE="../food/common/putlog.asp"-->
<!--#INCLUDE FILE="../portal/common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: FAQ検索結果画面を表示
'*  備考　　　　　: 
'*  更新履歴　    : 2009/09/11 新規作成  by Seike
'*  更新履歴　    : 2011/01/26 Rev 11.1.26 iOS対応 by 神田
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = PORTAL_STYLESHEET %>">
</head>

<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

// 表示ページ選択セレクトボックス変更イベントハンドラ
function afMovePage(apHyoujiKensu,apintPage)
{
	document.nextdata.hidKensakuHoukou.value = 1;
	document.nextdata.hidRcdNumber.value = apHyoujiKensu * (apintPage - 2);
	document.nextdata.submit();
}

function afMovePageMAE(apHyoujiKensu,apintPage)
{	
	document.beforedata.hidKensakuHoukou.value = 2;
	document.beforedata.hidRcdNumber.value = apHyoujiKensu * (apintPage);
	document.beforedata.submit();

}
//-->
</script>

<%
Dim agvalTblData()		'検索結果ユーザデータ
Dim agintRcdNum			'レコードナンバー
Dim agintTotalData		'検索データ総数
Dim agintResultFlg      '検索結果フラグ
Dim agintIndex			'カウンタ
Dim agKeyWord			'引継ぎキーワード
'絞込みチェック
Dim agHyoziKensu		'表示件数
'検索条件
Dim agKensakuHoho		'検索方法(AND OR)
Dim agTitleFlg			'タイトル検索
Dim agNaiyoFlg			'内容検索
Dim agTokosyaFlg		'投稿者検索
Dim agKanriUserflg		'ユーザフラグ(管理者0:ユーザ1)
Dim agShiborikomiFlg	'引継ぎ絞込みチェックフラグ
Dim agstrSQL1			'検索結果SQL
Dim agstrSQL2			'検索結果SQL2
Dim agGyom				'業務名
Dim agYokuaru			'よくある質問フラグ
Dim agKaitouflg			'回答フラグ
Dim agTaisyoflg			'掲載対象フラグ

	
	'引継ぎデータをセット
	'ユーザー
	agKanriUserflg = Request("hidUserflg")
	'表示件数
	if Request("hidHyozikensu")	<> "" then
	agHyoziKensu = Request("hidHyozikensu")
	else
	agHyoziKensu=99999
	end if
	
	'検索キーワード
	agKeyWord = Trim(Request("hidKeyword"))	
	'検索方法
	if Request("hidKensakuHoho") = "0" then
		agKensakuHoho = 0
	else
		agKensakuHoho = 1
	end if
	
	'絞込み条件
	'タイトル
	if Request("hidSTitle") = "1" then
		agTitleFlg = 1
	else
		agTitleFlg = 0
	end if
	'内容
	if Request("hidSNaiyo") = "1" then
		agNaiyoFlg = 1
	else
		agNaiyoFlg = 0
	end if
	'投稿者
	if Request("hidSTokosya") = "1" then
		agTokosyaFlg = 1
	else
		agTokosyaFlg = 0
	end if
	'さらに絞込み
	if Request("hidSSentaku") = "1" then
		agShiborikomiFlg = 1
	else
		agShiborikomiFlg = 0
	end if
	'業務
	agGyom = Request("hidGyom")
	'agGyom = Request("chkGyom")
	'よくある質問フラグ
	if Request("chkYokuaru") = "1" then
		agYokuaru = 1
	else
		agYokuaru = 0
	end if
	'回答
	if Request("hidKaito") <> "" then
		agKaitouflg = Request("hidKaito")
	else
		agKaitouflg = 0
	end if
	'掲載対象
	if Request("hidKeisai") <> "" then
		agTaisyoflg = Request("hidKeisai")
	else
		agTaisyoflg = 0
	end if
	'SQL1
	agstrSQL1 = Trim(Request("hidSQL1"))
	
	'メイン処理
	call asMain()
	
    'データベース接続解除
	call cfCloseDatabase
	
'メイン処理
Sub asMain()

	'データベース接続
	if not cfConnectDatabase then 
		call csOutputLogTxt(err.number, "asMain(Meisai.asp):データベース接続エラー " &  err.Description, "Error","FAQ")
		asErrorHTML(999)
		exit sub
	end if
	'絞込みをする場合
	if agShiborikomiFlg = 1 AND (agstrSQL1<>"" OR agstrSQL2<>"") then
		'絞込みユーザデータ取得
		if not afGetUserData2 then exit sub
	else
		'初期時、または絞込みを行わない場合
		'ユーザデータ取得
		if not afGetUserData then exit sub	
	end if
		'検索画面表示
	call asEditHTML()
End Sub
%>

<%
Function afGetUserData()
'************************************************************************
'*  関数名　　: Function afGetUserData() 
'*  版数　　　: 001
'*  機能概要　: ユーザデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/11 Ver 001 版数を001とする  by Seike
'************************************************************************
Dim xSql
Dim xTemp
Dim xWhereFlg
Dim xKeywordTbl
Dim xKeywordNumber
Dim xIdx
Dim xOrflg
Dim xHoho
'by Seike

	'空白行でキーワードを区切っておく。
 	xKeywordTbl=split(Replace(agKeyWord,"　"," ")," ")
	xKeywordNumber=ubound(xKeywordTbl)+1
	'複数キーワード用に検索の方法を取り出しておく

	'like ESCAPEに対応するため特定の文字に?を付ける
	Do until xidx=xKeywordNumber
		xKeywordTbl(xidx) = Replace(xKeywordTbl(xidx),"?","??")
		xKeywordTbl(xidx) = Replace(xKeywordTbl(xidx),"_","?_")
		xKeywordTbl(xidx) = Replace(xKeywordTbl(xidx),"%","?%")
		xIdx=xIdx+1
	loop
	'検索方法を判断
	if agKensakuHoho = 0 then
		xHoho="AND"
	else
		xHoho="OR"
	end if

	afGetUserData = false

	xSql = ""
	xSQL = " SELECT distinct kn_問合せ.問合ID,Replace(件名,'<BR>',''),Replace(内容,'<BR>',''),回答内容,業務名称,kn_問合せ.更新日付,KN_回答.ファイル名,KN_業務一覧.業務CD FROM KN_問合せ"
	xSQL = xSQL & " left join KN_回答 on kn_問合せ.問合ID=kn_回答.問合ID"
	xSQL = xSQL & " left join KN_問合業務ﾘﾝｸ on kn_問合せ.問合ID=KN_問合業務ﾘﾝｸ.問合ID"
	xSQL = xSQL & " left join KN_業務一覧 on KN_問合業務ﾘﾝｸ.業務CD=KN_業務一覧.業務CD"
	if agKanriUserflg=0 then
		'修正後
		xSql = xSql & " left JOIN KN_業務ﾒﾆｭｰﾘﾝｸ ON KN_業務一覧.業務CD=KN_業務ﾒﾆｭｰﾘﾝｸ.業務CD"
		xSql = xSql & " inner JOIN (SELECT * FROM M_ﾒﾆｭｰ管理 WHERE ﾕｰｻﾞID='" & Session("LogonID") & "'"
		xSql = xSql & "			    AND 企業CD=" & Session("ComCd") & ") WK_ﾕｰｻﾞ管理"
		xSql = xSql & " ON KN_業務ﾒﾆｭｰﾘﾝｸ.ﾒﾆｭｰ番号=WK_ﾕｰｻﾞ管理.ﾒﾆｭｰ番号"
	end if
	xSQL = xSQL & " where 業務名称 <> '' "
	'業務選択時は選択業務に関する質問のみを表示
	if agGyom<>"" then
		xSQL = xSQL & " and KN_問合業務ﾘﾝｸ.業務CD IN (" & agGyom & ")"
	end if
	
	'よくある質問フラグ
	if agYokuaru=1 then 
	'よくある質問チェック時はよくある質問のみ検索
		xSQL = xSQL & " and よくある質問フラグ = 1"
	end if
	
	'回答
	if agKanriUserflg=0 or agKaitouflg = 1 then 
	'ユーザログイン時、回答有設定時は回答がある質問のみ表示
		xSQL = xSQL & " and 回答内容 <> ''"
	elseif agKaitouflg = 2 then
	'回答無し設定時は回答がない質問のみ表示
		xSQL = xSQL & " and isNULL(回答内容,'') = ''"
	end if

	'ユーザ表示区分
	if agKanriUserflg=0 or agTaisyoflg = 2 then
	'ユーザログイン時、掲載対象を一般に設定時はユーザ表示対象の質問のみを表示
		xSQL = xSQL & " and ﾕｰｻﾞ表示区分 = 1 "
	elseif agTaisyoflg = 1 then
	'掲載対象を管理者に設定時は管理者表示対象の質問のみを表示
		xSQL = xSQL & " and ﾕｰｻﾞ表示区分 = 0 "
	end if

'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■ｷｰﾜｰﾄﾞ入力有り■■■■■■■■■■■■■■■■■■■■■■■■■■■■
	if agKeyWord <> "" then
		xOrflg=0
		if  agTitleFlg<>0 or agNaiyoFlg<>0 or agTokosyaFlg<>0 then
			xSql = xSql & " and ( "
			if agTitleFlg<>0 then
				xIdx=0
				Do until xidx=xKeywordNumber
					if xidx=0 then
						xSql = xSql & " ((KN_問合せ.件名 LIKE '%" & xKeywordTbl(xidx) & "%' escape '?') "
					else
						xSql = xSql & xHoho & " (KN_問合せ.件名 LIKE '%" & xKeywordTbl(xidx) & "%' escape '?') "
					end if
					xIdx=xIdx+1
				loop
				xSql = xSql & ") "
				xOrflg=1
			end if
			
			if agNaiyoFlg<>0 then
				xIdx=0
				if xOrflg=1 then
					xSql = xSql & " or "
				end if
				Do until xidx=xKeywordNumber
					if xidx=0 then
						xSql = xSql & " ((KN_問合せ.内容 LIKE '%" & xKeywordTbl(xidx) & "%' escape '?') "
					else
						xSql = xSql & xHoho & " (KN_問合せ.内容 LIKE '%" & xKeywordTbl(xidx) & "%' escape '?') "
					end if
					xIdx=xIdx+1
				loop
				xSql = xSql & ") "
				xOrflg=1
			end if
			
			if agTokosyaFlg<>0 then
				xIdx=0
				if xOrflg=1 then
					xSql = xSql & " or "
				end if
				Do until xidx=xKeywordNumber
					if xidx=0 then
						xSql = xSql & " ((KN_問合せ.ﾕｰｻﾞID LIKE '%" & xKeywordTbl(xidx) & "%' escape '?') "
					else
						xSql = xSql & xHoho & " (KN_問合せ.ﾕｰｻﾞID LIKE '%" & xKeywordTbl(xidx) & "%' escape '?') "
					end if
					xIdx=xIdx+1
				loop
				xSql = xSql & ") "
				xOrflg=1
			end if
			
			xSql = xSql & ") "
		
		end if
	end if
	agstrSQL1 = xSql
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■変更ＰＯＩＮＴend■■■■■■■■■■■■■■■■■■■■■■■■■■■■
	xSQL = xSQL & " order by KN_業務一覧.業務CD asc , 更新日付 desc "
	'検索開始レコード位置設定
	agintRcdNum = Request("hidRcdNumber")
	'検索データの取得
	if agKanriUserflg=1 then
		agintResultFlg = cfMkSearchTbl(xSql,Request("hidKensakuHoukou"),agHyoziKensu,agintRcdNum,agintTotalData,agvalTblData,false)
	else
		agintResultFlg = cfMkSearchTbl(xSql,Request("hidKensakuHoukou"),agintTotalData,agintRcdNum,agintTotalData,agvalTblData,false)
	end if
		
	select case agintResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		call asErrorHTML(1)
		exit function
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		call asErrorHTML(2)
		exit function
	case SQL_NG
	'DBエラー時の処理
		call asErrorHTML(99)
		Call csOutputLogTxt(err.number, "afGetUserData(ichiranmeisai.asp):" & err.Description & "【SQL】" & xSql, "Error","FAQ")
		exit function
	end select

	afGetUserData = true

End Function
%>

<%
Function afGetUserData2()
'************************************************************************
'*  関数名　　: Function afGetUserData2() 
'*  版数　　　: 001
'*  機能概要　: 絞込みユーザデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/08 Ver 001 版数を001とする  by Seike
'************************************************************************
Dim xSql
Dim xSql2
Dim xTemp
Dim xWhereFlg

'Rev9.9.1 add
Dim xKeywordTbl
Dim xKeywordNumber
Dim xIdx
Dim xOrflg
Dim xHoho
'by Seike

	afGetUserData2 = false

	'空白行でキーワードを区切っておく。
 	xKeywordTbl=split(Replace(agKeyWord,"　"," ")," ")
	xKeywordNumber=ubound(xKeywordTbl)+1
	'like ESCAPEに対応するため特定の文字に?を付ける
	Do until xidx=xKeywordNumber
		xKeywordTbl(xidx) = Replace(xKeywordTbl(xidx),"?","??")
		xKeywordTbl(xidx) = Replace(xKeywordTbl(xidx),"_","?_")
		xKeywordTbl(xidx) = Replace(xKeywordTbl(xidx),"%","?%")
		xIdx=xIdx+1
	loop
	'検索方法を判断
	if agKensakuHoho=1 then
		xHoho="OR"
	else
		xHoho="AND"
	end if
	xSql = ""
	'使用停止中ユーザ以外
	
		if agstrSQL1 = "" then
			if not afGetUserData then exit function
		else
			xSql = agstrSQL1
			'if not (agGyom = "" and agKaitouflg = "0" and agTaisyoflg = "0") then
				'xSql = xSql & " and ( "
				'業務選択時は選択業務に関する質問のみを表示
				if agGyom<>"" then
					xSQL = xSQL & " and KN_問合業務ﾘﾝｸ.業務CD IN (" & agGyom & ")"
				end if
	
				'よくある質問フラグ
				if agYokuaru=1 then 
				'よくある質問チェック時はよくある質問のみ検索
					xSQL = xSQL & " and よくある質問フラグ = 1"
				end if
	
				'回答
				if agKanriUserflg=0 or agKaitouflg = 1 then 
				'ユーザログイン時、回答有設定時は回答がある質問のみ表示
					xSQL = xSQL & " and 回答内容 <> ''"
				elseif agKaitouflg = 2 then
				'回答無し設定時は回答がない質問のみ表示
					xSQL = xSQL & " and isNULL(回答内容,'') = ''"
				end if

				'ユーザ表示区分
				if agKanriUserflg=0 or agTaisyoflg = 2 then
				'ユーザログイン時、掲載対象を一般に設定時はユーザ表示対象の質問のみを表示
					xSQL = xSQL & " and ﾕｰｻﾞ表示区分 = 1 "
				elseif agTaisyoflg = 1 then
				'掲載対象を管理者に設定時は管理者表示対象の質問のみを表示
					xSQL = xSQL & " and ﾕｰｻﾞ表示区分 = 0 "
				end if
			'end if
			
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■ｷｰﾜｰﾄﾞ入力有り■■■■■■■■■■■■■■■■■■■■■■■■■■■■
			if agKeyWord <> "" then
				xOrflg=0
				if  agTitleFlg<>0 or agNaiyoFlg<>0 or agTokosyaFlg<>0 then
					xSql = xSql & " and ( "

					if agTitleFlg<>0 then
						xIdx=0
						Do until xidx=xKeywordNumber
							if xidx=0 then
								xSql = xSql & " ((KN_問合せ.件名 LIKE '%" & xKeywordTbl(xidx) & "%' escape '?') "
							else
								xSql = xSql & xHoho & " (KN_問合せ.件名 LIKE '%" & xKeywordTbl(xidx) & "%' escape '?') "
							end if
							xIdx=xIdx+1
						loop
						xSql = xSql & ") "
						xOrflg=1
					end if
					
					if agNaiyoFlg<>0 then
						xIdx=0
						if xOrflg=1 then
							xSql = xSql & " or "
						end if
						Do until xidx=xKeywordNumber
							if xidx=0 then
								xSql = xSql & " ((KN_問合せ.内容 LIKE '%" & xKeywordTbl(xidx) & "%' escape '?') "
							else
								xSql = xSql & xHoho & " (KN_問合せ.内容 LIKE '%" & xKeywordTbl(xidx) & "%' escape '?') "
							end if
							xIdx=xIdx+1
						loop
						xSql = xSql & ") "
						xOrflg=1
					end if
					
					if agTokosyaFlg<>0 then
						xIdx=0
						if xOrflg=1 then
							xSql = xSql & " or "
						end if
						Do until xidx=xKeywordNumber
							if xidx=0 then
								xSql = xSql & " ((KN_問合せ.ﾕｰｻﾞID LIKE '%" & xKeywordTbl(xidx) & "%' escape '?') "
							else
								xSql = xSql & xHoho & " (KN_問合せ.ﾕｰｻﾞID LIKE '%" & xKeywordTbl(xidx) & "%' escape '?') "
							end if
							xIdx=xIdx+1
						loop
						xSql = xSql & ") "
						xOrflg=1
					end if
					
					xSql = xSql & ") "
				
				end if
			end if
		end if
	agstrSQL1 = xSql
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■変更ＰＯＩＮＴend■■■■■■■■■■■■■■■■■■■■■■■■■■■■
	xSQL = xSQL & " order by KN_業務一覧.業務CD asc, 更新日付 desc "

	'検索開始レコード位置設定
	agintRcdNum = Request("hidRcdNumber")
	'検索データの取得
	agintResultFlg = cfMkSearchTbl(xSql,Request("hidKensakuHoukou"),agHyoziKensu,agintRcdNum,agintTotalData,agvalTblData,false)
	select case agintResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		call asErrorHTML(1)
		exit function
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		call asErrorHTML(2)
		exit function
	case SQL_NG
	'DBエラー時の処理
		call asErrorHTML(99)
		Call csOutputLogTxt(err.number, "afGetUserData2(ichiranmeisai.asp):" & err.Description & "【SQL】" & xSql, "Error","FAQ")
		exit function
	end select

	afGetUserData2 = true

End Function
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索画面表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/08 Ver 001 版数を001とする  by Seike
'************************************************************************
Dim xCnt1
Dim xCnt2

Dim xPagefirst
Dim xPagelast
xPagefirst=1

Dim xidx
if agKanriUserflg =1 then
	xPagelast=(agintTotalData/agHyoziKensu)
end if
'少数部での切り上げ処理
xPagelast=Fix((xPagelast + (9 * (10 ^ (-1 * (0 + 1))))) * (10 ^ 0)) / (10 ^ 0)
if agKanriUserflg =1 then
	xCnt1 = agintRcdNum + 1
	xCnt2 = agintRcdNum + agHyoziKensu
else
	xCnt1 = 1
	xCnt2 = agintTotalData
end if
	if agintTotalData < xCnt2 then
		xCnt2 = agintTotalData
	end if
%>

<body>
<table cellspacing="0" cellpadding="0" border="0" align="left" width="750px" height="100%">	
<%if agKanriUserflg =1 then%>
	<tr height="20px">
		<td>
			<table border="0" width="710px">
			<%if agintResultFlg = BUTTON_BOTH or agintResultFlg = BUTTON_BACK then%>
				<td align="left" width="15%">
					<a href="javascript:beforedata.submit();">前の<%=agHyoziKensu%>件</a>
				</td>
			<%else%>
				<td align="left" width="15%">
					&nbsp;
				</td>
			<%end if%>
				<td align="center" width="60%">
					件数:
					<strong><% = agintTotalData %></strong>
					件
					<% if agintResultFlg <> BUTTON_BACK then%>
						（&nbsp;<select name="selxPagefirst" onChange="afMovePage(<%=agHyoziKensu%>,this.value);">
					<%else%>
						（&nbsp;<select name="selxPagefirst" onChange="afMovePageMAE(<%=agHyoziKensu%>,this.value);">
					<%end if%>
						<%	For xidx = 1 To CLng((CLng(agintTotalData) + agHyoziKensu - 1) \ agHyoziKensu) 
								If xidx = CLng(agintRcdNum / agHyoziKensu + 1) Then	
						%>			<option value="<%=xidx%>" selected><%=xidx%></option>
						<%		Else %>
									<option value="<%=xidx%>"><%=xidx%></option>
						<%		End If %>
					<%	Next %>
						</select>&nbsp;/ <% = (Clng(agintTotalData)+agHyoziKensu-1)\agHyoziKensu %>ページ)
				</td>
				<%if agintResultFlg =BUTTON_BOTH or agintResultFlg = BUTTON_NEXT then%>
				<td align="right" width="15%">
					<a href="javascript:nextdata.submit();">次の<%=agHyoziKensu%>件</a>
				</td>
				<%else%>
				<td align="right" width="15%">
					&nbsp;
				</td>
				<%end if%>
			</table>
		</td>
	</tr>
<%end if%>
		<%
		'検索結果データ表示
		Call asKekkaTbl

		if agintResultFlg =BUTTON_BOTH or agintResultFlg = BUTTON_BACK then
			Call asEditBack
		end if
		
		if agintResultFlg = BUTTON_BOTH or agintResultFlg = BUTTON_NEXT then
			Call asEditNext
		end if
%>
</table>
<form name="hiddenSQL">
	<input type="hidden" name="hidSQL1" value="<%=agstrSQL1%>">
</form>
</body>
</html>
<%
End Sub
%>

<%
Sub asKekkaTbl()
'************************************************************************
'*  関数名　　: Sub KekkaTbl()
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/04/16 Ver 001 版数を001とする  by 土井
'************************************************************************
Const IchiranHeadColor = "#ffcc00"					'一覧見出し行の背景色
Const IchiranLineColor1 = "#fafad2"					'一覧行の背景色(偶数行)
Const IchiranLineColor2 = "#ffe4b5"					'一覧行の背景色(奇数行)
Const IchiranStopColor1 = "#cccccc"					'一覧行の背景色(利用停止偶数行)
Const IchiranStopColor2 = "#b2b2b2"					'一覧行の背景色(利用停止奇数行)
Const IchiranHeadColor2 = "palegreen"				'一覧見出し行の背景色
										

Dim apintIndex
Dim xbgcolor

Dim xToiawase'問合せ件名
Dim xNaiyou'内容

%>
	<tr height="20px">
		<td>
			<table width="710px" border="0" cellspacing="2" cellpadding="1">
				<tr height="20px" bgcolor="<%=IchiranHeadColor%>">
					<td width="200px" align="center" nowrap>問合せ件名</td>
					<td width="350px" align="center" nowrap>内容</td>
					<td width="100px" align="center" nowrap>最終更新日</td>
					<td width="30px"  align="center" nowrap>添付</td>
					<%if agKanriUserflg =1 then%>
					<td width="30px"  align="center" nowrap>回答</td>
					<%end if%>
				</tr>
			</table>
		</td>	
	</tr>
	<tr>
		<td valign="top">
		<%If Cstr(Trim(Session("LogonDevice"))) <> G_CON_IPAD And Cstr(Trim(Session("LogonDevice"))) <> G_CON_IPHONE Then%>
		<!--iPad,iPhoneﾛｸﾞｵﾝ時以外は、ｽｸﾛｰﾙさせる-->
			<div style="height:100%;overflow-y:auto;">
		<%End If%>
				<table width="710px" border="0" cellspacing="2" cellpadding="0">
				<%
				apintIndex = 0
				Do until apintIndex > ubound(agvalTblData,2)
				'xNaiyou = LeftB(agvalTblData(2,apintIndex),54)
				'if LenB(agvalTblData(2,apintIndex))>54 then
				'	xNaiyou = xNaiyou & "..."
				'end if
				'xToiawase = LeftB(agvalTblData(1,apintIndex),30)
				'if LenB(agvalTblData(1,apintIndex))>30 then
				'	xToiawase = xToiawase & "..."
				'end if
				%>
				<%if apintIndex=0 then%>
					<tr bgcolor="<%=IchiranHeadColor2%>" height="23px">
						<%if agKanriUserflg =1 then%>
						<td valign="middle" colspan="5" width="710px" nowrap>
						<%else%>
						<td valign="middle" colspan="4" width="710px" nowrap>
						<%end if%>
							<font color="blue">■<%=agvalTblData(4,apintIndex)%></font>
						</td>
					</tr>
				<%elseif agvalTblData(4,apintIndex) <> agvalTblData(4,apintIndex-1) then%>
					<tr bgcolor="<%=IchiranHeadColor2%>" height="23px">
						<%if agKanriUserflg =1 then%>
						<td valign="middle" colspan="5" width="710px" nowrap>
						<%else%>
						<td valign="middle" colspan="4" width="710px" nowrap>
						<%end if%>
							<font color="blue">■<%=agvalTblData(4,apintIndex)%></font>
						</td>
					</tr>
				<%end if%>
				<% if apintIndex mod 2 = 1 then 
					xbgcolor=1%>
					<tr bgcolor="<%=IchiranLineColor1%>" height="20px">
				<% else 
					xbgcolor=2%>
					<tr bgcolor="<%=IchiranLineColor2%>" height="20px">
				<% end if %>
						<%if agKanriUserflg =1 then%>

						<td width="*" nowrap>
						<Nobr>
							<div style="width:200px; overflow:hidden; text-overflow:ellipsis;">
							<!--
								<a href="Display.asp?hidPhase=2&hidID=<%=agvalTblData(0,apintIndex)%>" target="_parent">
									<%=xToiawase%>
								</a>
							-->
								<a href="javascript:frmMeisai<%=apintIndex%>.submit();">
									<%=agvalTblData(1,apintIndex)%>
								</a>
							</div>
						</Nobr>
						</td>
						<%else%>

						<td width="*" nowrap>
							<div style="width:200px; overflow:hidden; text-overflow:ellipsis;">
							<a href="javascript:frmMeisai<%=apintIndex%>.submit();">
								<%=agvalTblData(1,apintIndex)%>
							</a>

						<!--
							<a href="ToukouUser.asp?hidID=<%=agvalTblData(0,apintIndex)%>">
								<%=xToiawase%>
							</a>
						-->
							</div>
						</td>
						<%end if%>
						<td width="*" nowrap align="left">
							<div style="width:350px; overflow:hidden; text-overflow:ellipsis; ">
							<%=agvalTblData(2,apintIndex)%>
							</div>
						</td>
						<td width="100px" nowrap  align="left"><%=left(agvalTblData(5,apintIndex),10)%></td>
						<%if isnull(agvalTblData(6,apintIndex))=true then%>
						<td width="30px" align="center" nowrap>
							&nbsp;
						</td>
						<%else%>
						<td width="30px" align="center" nowrap>
							<IFRAME name="ifraFile" width="30px" height="21" src="filedownload.asp?hidID=<%=agvalTblData(0,apintIndex)%>&hidhyouzi=1&hidBgColor=<%=xbgcolor%>" scrolling="no" frameborder="0" marginheight=0 marginwidth=0 framespacing=0>
							</IFRAME>
						</td>
						<%end if%>
						<%if agKanriUserflg =1 then%>
							<%if isnull(agvalTblData(3,apintIndex)) = true then%>
							<td width="30px" align="center" nowrap>&nbsp;</td>
							<%else%>
							<td width="30px" align="center" nowrap>有</td>
							<%end if%>
						<%end if%>
						<%if agKanriUserflg =1 then%>
						<form action="Display.asp" method="POST" name="frmMeisai<%=apintIndex%>" target="_parent">
						<%else%>
						<form action="ToukouUser.asp" method="POST" name="frmMeisai<%=apintIndex%>" target="_parent">
						<%end if%>
							<input type="hidden" name="hidPhase" value="<%=agvalTblData(1,apintIndex)%>">
							<input type="hidden" name="hidID" value="<%=agvalTblData(0,apintIndex)%>">
							<input type="hidden" name="hidKigyoCD" value="<%=agvalTblData(2,apintIndex)%>">
							<input type="hidden" name="hidKeyword" value="<%=Request("hidKeyword")%>">
							<input type="hidden" name="hidSSentaku" value="<%=Request("hidSSentaku")%>">
							<input type="hidden" name="hidKensakuJoken" value="<%=Request("hidKensakuJoken")%>">
							<input type="hidden" name="hidSQL1" value="<%=Request("hidSQL1")%>">
							<input type="hidden" name="hidHyozikensu" value="<%=Request("hidHyozikensu")%>">
							<input type="hidden" name="hidKensakuHoho" value="<%=Request("hidKensakuHoho")%>">
							<input type="hidden" name="hidKaito"  value="<%=Request("hidKaito")%>">
							<input type="hidden" name="hidKeisai" value="<%=Request("hidKeisai")%>">
							<input type="hidden" name="hidSTitle" value="<%=Request("hidSTitle")%>">
							<input type="hidden" name="hidSNaiyo" value="<%=Request("hidSNaiyo")%>">
							<input type="hidden" name="hidSTokosya" value="<%=Request("hidSTokosya")%>">
							<input type="hidden" name="hidUserflg" value="<%=agKanriUserflg%>">
							<input type="hidden" name="hidGyom" value="<%=agGyom%>">
							<input type="hidden" name="hidYokuaru" value="<%=Request("hidYokuaru")%>">
							<input type="hidden" name="hidKensakuflg" value="<%=Request("hidKensakuflg")%>">
						</form>
					</tr>
					<%
					apintIndex = apintIndex + 1
				Loop
				%>
			</table>
	<%If Cstr(Trim(Session("LogonDevice"))) <> G_CON_IPAD And Cstr(Trim(Session("LogonDevice"))) <> G_CON_IPHONE Then%>
		</div>
	<%End If%>
	</td>
</tr>
<%
end sub
%>

<%
Sub asEditBack()
'************************************************************************
'*  関数名　　: asEditBack 
'*  版数　　　: 001
'*  機能概要　: 前へリンク押下
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/04/16 Ver 001 版数を001とする  by 土井
'************************************************************************
Dim xIdx
	'HTML作成
%>
	<form action="meisai.asp" method="post" name="beforedata" target="fraMeisai">
		<input type="hidden" name="hidKensakuHoukou" value="2">
		<input type="hidden" name="hidRcdNumber" value="<%=agintRcdNum%>">
		<input type="hidden" name="selHyoujiKensuList" value="<%=Request("selHyoujiKensuList")%>">
		<input type="hidden" name="hidKeyword" value="<%=agKeyWord%>">
		<input type="hidden" name="hidSSentaku" value="<%=agShiborikomiFlg%>">
		<input type="hidden" name="hidSQL1" value="<%=agstrSQL1%>">
		<input type="hidden" name="hidHyozikensu" value="<%=agHyoziKensu%>">
		<input type="hidden" name="hidKensakuJoken" value="<%=Request("hidKensakuJoken")%>">
		<input type="hidden" name="hidKensakuHoho" value="<%=Request("hidKensakuHoho")%>">
		<input type="hidden" name="hidUserflg" value="<%=agKanriUserflg%>">
		<input type="hidden" name="hidKaito"  value="<%=Request("hidKaito")%>">
		<input type="hidden" name="hidKeisai" value="<%=Request("hidKeisai")%>">
		<input type="hidden" name="hidSTitle" value="<%=Request("hidSTitle")%>">
		<input type="hidden" name="hidSNaiyo" value="<%=Request("hidSNaiyo")%>">
		<input type="hidden" name="hidSTokosya" value="<%=Request("hidSTokosya")%>">
		<input type="hidden" name="hidGyom" value="<%=agGyom%>">
		<input type="hidden" name="hidYokuaru" value="<%=Request("hidYokuaru")%>">
	</form>
<%
End Sub
%>

<%
Sub asEditNext()
'************************************************************************
'*  関数名　　: asEditNext 
'*  版数　　　: 001
'*  機能概要　: 次へリンク押下
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/04/16 Ver 001 版数を001とする  by 土井
'************************************************************************
Dim xIdx
	'HTML作成
%>
	<form action="meisai.asp" method="post" name="nextdata" target="fraMeisai">
		<input type="hidden" name="hidKensakuHoukou" value="1">
		<input type="hidden" name="hidRcdNumber" value="<%=agintRcdNum%>">
		<input type="hidden" name="selHyoujiKensuList" value="<%=Request("selHyoujiKensuList")%>">
		<input type="hidden" name="hidKeyword" value="<%=agKeyWord%>">
		<input type="hidden" name="hidSSentaku" value="<%=agShiborikomiFlg%>">
		<input type="hidden" name="hidSQL1" value="<%=agstrSQL1%>">
		<input type="hidden" name="hidHyozikensu" value="<%=agHyoziKensu%>">
		<input type="hidden" name="hidKensakuJoken" value="<%=Request("hidKensakuJoken")%>">
		<input type="hidden" name="hidKensakuHoho" value="<%=Request("hidKensakuHoho")%>">
		<input type="hidden" name="hidUserflg" value="<%=agKanriUserflg%>">
		<input type="hidden" name="hidKaito"  value="<%=Request("hidKaito")%>">
		<input type="hidden" name="hidKeisai" value="<%=Request("hidKeisai")%>">
		<input type="hidden" name="hidSTitle" value="<%=Request("hidSTitle")%>">
		<input type="hidden" name="hidSNaiyo" value="<%=Request("hidSNaiyo")%>">
		<input type="hidden" name="hidSTokosya" value="<%=Request("hidSTokosya")%>">
		<input type="hidden" name="hidGyom" value="<%=agGyom%>">
		<input type="hidden" name="hidYokuaru" value="<%=Request("hidYokuaru")%>">
	</form>
<%
End Sub
%>

<%
Sub asErrorHTML(apintErrCD)
'************************************************************************
'*  関数名　　: asErrorHTML 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/18 Ver 001 版数を001とする  by Yama。
'************************************************************************
	'HTML作成
%>
<body>
<center>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" height="90%" width="400px">
	<tr align="left">
	<td>
		<% select case apintErrCD %>
		<% case "1" %>
		<strong><font color="red">検索データはありませんでした</font></strong>
		<% case "2" %>
		<strong><font color="red">他のユーザによりデータが削除されています</font></strong>
		<% case "99" %>
		<strong><font color="red">データベースエラー(管理者に問い合わせてください)</font></strong>
		<% end select %>
	</td>
	</tr>
	</table>
</center>
</body>
</html>
<%
End sub
%>


<%
Sub asEditHTMLUSER()
'************************************************************************
'*  関数名　　: Sub asEditHTMLUSER()
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/04/16 Ver 001 版数を001とする  by 土井
'************************************************************************
Const IchiranHeadColor = "#ffcc00"					'一覧見出し行の背景色
Const IchiranLineColor1 = "#fafad2"					'一覧行の背景色(偶数行)
Const IchiranLineColor2 = "#ffe4b5"					'一覧行の背景色(奇数行)
Const IchiranStopColor1 = "#cccccc"					'一覧行の背景色(利用停止偶数行)
Const IchiranStopColor2 = "#b2b2b2"					'一覧行の背景色(利用停止奇数行)
Const IchiranHeadColor2 = "#33ffcc"					'一覧見出し行の背景色
										

Dim apintIndex
%>
<br clear=left>
<table width="750px" height="100%">
	<tr bgcolor="<%=IchiranHeadColor%>" height="22px">
		<th width="200px">問合せ件名</th>
		<th width="350px">内容</th>
		<th width="100px">最終更新日</th>
		<th width="30px" align="center">添付</th>
	</tr>
</table>
<div   style="height:100%;overflow-y:auto;">
	<table width="750px">
		<%
		apintIndex = 0
		Do until apintIndex > ubound(agvalTblData,2)
		%>
		<%if apintIndex=0 then%>
			<tr bgcolor="<%=IchiranHeadColor2%>">
				<td valign="bottom"  width="200">
					<font color="blue">■<%=agvalTblData(4,apintIndex)%></font>
				</td>
				<td width="350px"></td>
				<td width="100px"></td>
				<td width="30px"></td>
			</tr>
		<%elseif agvalTblData(4,apintIndex) <> agvalTblData(4,apintIndex-1) then%>
			<tr bgcolor="<%=IchiranHeadColor2%>">
				<td  valign="bottom"  width="200">
				<font color="blue">■<%=agvalTblData(4,apintIndex)%></font>
				</td>
				<td width="350px"></td>
				<td width="100px"></td>
				<td width="30px"></td>
			</tr>
		<%end if%>
		<% if apintIndex mod 2 = 1 then %>
			<tr bgcolor="<%=IchiranLineColor1%>" height="30px">
		<% else %>
			<tr bgcolor="<%=IchiranLineColor2%>" height="30px">
		<% end if %>
				<td width="200px"><%=agvalTblData(1,apintIndex)%></td>
				<td width="350px"><%=agvalTblData(2,apintIndex)%></td>
				<td width="100px"><%=left(agvalTblData(5,apintIndex),10)%></td>
				<%if agvalTblData(2,apintIndex)="" then%>
				<td width="30px" align="center"></td>
				<%else%>
				<td width="30px" align="center">添付</td>
				<%end if%>
				<form action="meisai.asp" method="POST" name="frmMeisai<%=apintIndex%>" target="_parent">
					<input type="hidden" name="hidUserID" value="<%=agvalTblData(4,apintIndex)%>">
					<input type="hidden" name="hidKigyoCD" value="<%=agvalTblData(0,apintIndex)%>">
					<input type="hidden" name="hidTenpoCD" value="<%=agvalTblData(2,apintIndex)%>">
					<input type="hidden" name="hidSiyoKbn" value="<%=agvalTblData(1,apintIndex)%>">
					<input type="hidden" name="hidKeyword" value="<%=Request("hidKeyword")%>">
					<input type="hidden" name="hidSSentaku" value="<%=Request("hidSSentaku")%>">
					<input type="hidden" name="hidKensakuJoken" value="<%=Request("hidKensakuJoken")%>">
					<input type="hidden" name="hidSQL1" value="<%=Request("hidSQL1")%>">
					<input type="hidden" name="hidHyozikensu" value="<%=Request("hidHyozikensu")%>">
					<input type="hidden" name="hidKensakuHoho" value="<%=Request("hidKensakuHoho")%>">
					<input type="hidden" name="hidYokuaru" value="<%=Request("hidYokuaru")%>">
					<input type="hidden" name="hidKensakuflg" value="<%=Request("hidKensakuflg")%>">
				</form> 
			</tr>
			<%
			apintIndex = apintIndex + 1
		Loop
		%>
	</table>
</div>
<%
end sub
%>
