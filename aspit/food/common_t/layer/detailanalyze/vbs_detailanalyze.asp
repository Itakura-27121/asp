<!-- vbs_detailanalyze.asp Rev 11.6.23 -->
<%
'************************************************************************
'*	ファイル名　: vbs_detailanalyze.asp
'*  版数　　　　: 11.6.23
'*  機能概要　　: 分析詳細レイヤー用データをセット
'*  備考　　　　:
'*  更新履歴　　: Rev 11.6.23 新規作成 by T.Yamamura
'************************************************************************
%>

<%
Dim aparrSeni()
Dim apstrProgID			'プログラムID名(tar010 or tar011 or tar012 or tar013)
Dim apintCnt

'文字コード設定	
Response.Clear()
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"
	
	'メイン
'	call asMakeMain
%>

<%
Sub asMakeMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 11.6.23
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　　: Rev 11.6.23 新規作成 by T.Yamamura
'************************************************************************
'On Error Resume Next
			
	apstrProgID     = SESSION("PROCID")
	apintCnt = 0
		
	'ボタン取得
	If Not(afGetDetailAnalyze()) Then
	'	エラーがあってもそのまま継続
	End If

	'ボタン取得(テスト)
'	Call afGetDetailAnalyzeTest()
	Call asMakeHtml()
	

End Sub
%>
<%
Function afGetDetailAnalyze()
'************************************************************************
'*  関数名　　: Function afGetDetailAnalyze
'*  版数　　　: 11.6.23
'*  機能概要　: 詳細分析レイヤーボタン用データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常 / False:異常
'*  備考　　　:
'*  更新履歴　　: Rev 11.6.23 新規作成 by T.Yamamura
'************************************************************************
Dim xSql

	on error resume next
	afGetDetailAnalyze = False

	xSql = ""
	xSql = xSql & " SELECT 表示ﾎﾞﾀﾝ名,LinkURL"
	xSql = xSql & " FROM MNT_詳細分析ﾒﾆｭｰ"
	
	'WHERE句
	xSql = xSql & " WHERE PROGID = '" & apstrProgID & "'"
	if Session("Wk_Comtype")="4" then
		xSql = xSql & " AND 利用者区分 = " & Session("Wk_ComType") 
	else
		'SVRも利用者区分=3のデータを使用
		xSql = xSql & " AND 利用者区分 = 3"
	end if
	xSql = xSql & " AND 企業CD IN ("
	xSql = xSql &                  " SELECT MAX(企業CD) FROM MNT_詳細分析ﾒﾆｭｰ WHERE PROGID = '" & apstrProgID & "'"
	if Session("Wk_Comtype")="4" then
		xSql = xSql & " AND 利用者区分 = " & Session("Wk_ComType") 
	else
		'SVRも利用者区分=3のデータを使用
		xSql = xSql & " AND 利用者区分 = 3"
	end if
	xSql = xSql & ")"
	'利用デバイスに応じて表示データを取得
	If cfEqDeviceType(G_CON_DEVICE_PC) Then
		xSql = xSql & " AND PC利用区分 = 1"		
	Else
		xSql = xSql & " AND ﾀﾌﾞﾚｯﾄ利用区分 = 1"		
	End If
	
	'ORDER BY句
	xSql = xSql & "	ORDER BY 表示順"
	'店舗CDﾃﾞｰﾀ取得
	Select Case cfMkArraySearchData(xSql, apintCnt, aparrSeni, true)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetDetailAnalyze(vbs_detailanalyze.asp):" & err.Description & "【SQL】" & xSql, "Error","ta_portal")
			Exit Function
	End Select

	afGetDetailAnalyze = True

End Function
%>
<%
Function asMakeHtml()
'************************************************************************
'*  関数名　　: Function asMakeHtml() 
'*  版数　　　: 11.6.23
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　　: Rev 11.6.23 新規作成 by T.Yamamura
'************************************************************************
Dim xIdx 'データ特定用
Dim xIdy '改行カウント用
Dim xIdz '行数

'初期化
xIdy = 0
xIdz = 1

%>
<form name="frmShousai">
    <%if apintCnt>0 then
		For xIdx=0 To UBound(aparrSeni,2) %>
			<%If xIdy = 3 then
				xIdz = xIdz + 1
				xIdy = 1
			Else
				xIdy = xIdy +1
			End If
		%> 
			<input type="hidden" name="btName[<%=xIdx%>]" value="<%=aparrSeni(0,xIdx)%>">
			<input type="hidden" name="btURL[<%=xIdx%>]" value="<%=aparrSeni(1,xIdx)%>">
		<% Next 
	end if
	%>
	<input type="hidden" name="hidLastRowNo" value="<%=xIdy%>">
	<input type="hidden" name="hidRecord" value="<%=xIdz%>">
	<input type="hidden" name="hidCount" value="<%=apintCnt%>">
	<input type="hidden" name="apstrProgID" value="<%=apstrProgID%>">
</form>
<%
End Function
%>
<%
Function afGetDetailAnalyzeTest()
'************************************************************************
'*  関数名　　: Function afGetDetailAnalyzeTest
'*  版数　　　: 11.6.23
'*  機能概要　: 詳細分析レイヤーボタン用データ用配列設定(テスト用、実際はテーブルより取得)
'*  引数　　　: 無し
'*  戻り値　　: True:正常 / False:異常
'*  備考　　　:
'*  更新履歴　　: Rev 11.6.23 新規作成 by T.Yamamura
'************************************************************************
Dim xIdx
Dim apintScreenId 'ユーザ判定用(実際は不要)

apintScreenId       = Right(SESSION("PROCID"),1) 'ユーザ判定用(実際は不要)



	Select Case apintScreenId 'テーブル取得データより配列を作成するため、実際は条件分岐不要
	Case "0"
		xIdx = "14"  '実際は取得したデータ配列のレコード数になる

		Redim aparrSeni(xIdx,2)
		 
		aparrSeni(0,0) = "売上日報"
		aparrSeni(1,0) = "営業報告"
		aparrSeni(2,0) = "営業日報"
		aparrSeni(3,0) = "時間別売上"
		aparrSeni(4,0) = "ﾒﾆｭｰ部門別売上"
		aparrSeni(5,0) = "客層別売上"
		aparrSeni(6,0) = "値割引明細・支払内訳"
		aparrSeni(7,0) = "売上報告書"
		aparrSeni(8,0) = "売上比較分析"
		aparrSeni(9,0) = "ABC分析"
		aparrSeni(10,0) = "時間帯別ABC分析"
		aparrSeni(11,0) = "ABCD分析"
		aparrSeni(12,0) = "商品別売上推移表"
		aparrSeni(13,0) = "店舗稼働状況表"
		aparrSeni(14,0) = "天気別売上状況"

		aparrSeni(0,1) = "../tar010/default.asp"
		aparrSeni(1,1) = "../tar020/default.asp"
		aparrSeni(2,1) = "../tar820/default.asp"
		aparrSeni(3,1) = "../tar030/default.asp"
		aparrSeni(4,1) = "../tar040/default.asp"
		aparrSeni(5,1) = "../tar150/default.asp"
		aparrSeni(6,1) = "../tar830/default.asp"
		aparrSeni(7,1) = "../tar050/default.asp"
		aparrSeni(8,1) = "../tar810/default.asp"
		aparrSeni(9,1) = "../tar160/default.asp"
		aparrSeni(10,1) = "../tar380/default.asp"
		aparrSeni(11,1) = "../tar170/default.asp"
		aparrSeni(12,1) = "../tar630/default.asp"
		aparrSeni(13,1) = "../tar220/default.asp"
		aparrSeni(14,1) = "../tar640/default.asp"

	Case "1"
		xIdx = "14"  '実際は取得したデータ配列のレコード数になる

		Redim aparrSeni(xIdx,2)
		 
		aparrSeni(0,0) = "売上日報(ｼﾞｰ)"
		aparrSeni(1,0) = "営業報告(ｼﾞｰ)"
		aparrSeni(2,0) = "営業日報(ｼﾞｰ)"
		aparrSeni(3,0) = "時間別売上(ｼﾞｰ)"
		aparrSeni(4,0) = "ﾒﾆｭｰ部門別売上(ｼﾞｰ)"
		aparrSeni(5,0) = "客層別売上(ｼﾞｰ)"
		aparrSeni(6,0) = "値割引明細・支払内訳(ｼﾞｰ)"
		aparrSeni(7,0) = "売上報告書(ｼﾞｰ)"
		aparrSeni(8,0) = "売上比較分析(ｼﾞｰ)"
		aparrSeni(9,0) = "ABC分析(ｼﾞｰ)"
		aparrSeni(10,0) = "時間帯別ABC分析(ｼﾞｰ)"
		aparrSeni(11,0) = "ABCD分析(ｼﾞｰ)"
		aparrSeni(12,0) = "商品別売上推移表(ｼﾞｰ)"
		aparrSeni(13,0) = "店舗稼働状況表(ｼﾞｰ)"
		aparrSeni(14,0) = "天気別売上状況(ｼﾞｰ)"

		aparrSeni(0,1) = "../tar011/default.asp"
		aparrSeni(1,1) = "../tar021/default.asp"
		aparrSeni(2,1) = "../tar821/default.asp"
		aparrSeni(3,1) = "../tar031/default.asp"
		aparrSeni(4,1) = "../tar041/default.asp"
		aparrSeni(5,1) = "../tar151/default.asp"
		aparrSeni(6,1) = "../tar831/default.asp"
		aparrSeni(7,1) = "../tar051/default.asp"
		aparrSeni(8,1) = "../tar811/default.asp"
		aparrSeni(9,1) = "../tar161/default.asp"
		aparrSeni(10,1) = "../tar381/default.asp"
		aparrSeni(11,1) = "../tar171/default.asp"
		aparrSeni(12,1) = "../tar631/default.asp"
		aparrSeni(13,1) = "../tar221/default.asp"
		aparrSeni(14,1) = "../tar641/default.asp"
	Case "2"
		xIdx = "14"  '実際は取得したデータ配列のレコード数になる

		Redim aparrSeni(xIdx,2)
		 
		aparrSeni(0,0) = "売上日報(ｻﾞｰ)"
		aparrSeni(1,0) = "営業報告(ｻﾞｰ)"
		aparrSeni(2,0) = "営業日報(ｻﾞｰ)"
		aparrSeni(3,0) = "時間別売上(ｻﾞｰ)"
		aparrSeni(4,0) = "ﾒﾆｭｰ部門別売上(ｻﾞｰ)"
		aparrSeni(5,0) = "客層別売上(ｻﾞｰ)"
		aparrSeni(6,0) = "値割引明細・支払内訳(ｻﾞｰ)"
		aparrSeni(7,0) = "売上報告書(ｻﾞｰ)"
		aparrSeni(8,0) = "売上比較分析(ｻﾞｰ)"
		aparrSeni(9,0) = "ABC分析(ｻﾞｰ)"
		aparrSeni(10,0) = "時間帯別ABC分析(ｻﾞｰ)"
		aparrSeni(11,0) = "ABCD分析(ｻﾞｰ)"
		aparrSeni(12,0) = "商品別売上推移表(ｻﾞｰ)"
		aparrSeni(13,0) = "店舗稼働状況表(ｻﾞｰ)"
		aparrSeni(14,0) = "天気別売上状況(ｻﾞｰ)"

		aparrSeni(0,1) = "../tar012/default.asp"
		aparrSeni(1,1) = "../tar022/default.asp"
		aparrSeni(2,1) = "../tar822/default.asp"
		aparrSeni(3,1) = "../tar032/default.asp"
		aparrSeni(4,1) = "../tar042/default.asp"
		aparrSeni(5,1) = "../tar152/default.asp"
		aparrSeni(6,1) = "../tar832/default.asp"
		aparrSeni(7,1) = "../tar052/default.asp"
		aparrSeni(8,1) = "../tar812/default.asp"
		aparrSeni(9,1) = "../tar162/default.asp"
		aparrSeni(10,1) = "../tar382/default.asp"
		aparrSeni(11,1) = "../tar172/default.asp"
		aparrSeni(12,1) = "../tar632/default.asp"
		aparrSeni(13,1) = "../tar222/default.asp"
		aparrSeni(14,1) = "../tar642/default.asp"
	Case "3"
		xIdx = "14"  '実際は取得したデータ配列のレコード数になる

		Redim aparrSeni(xIdx,2)
		 
		aparrSeni(0,0) = "売上日報(SVR)"
		aparrSeni(1,0) = "営業報告(SVR)"
		aparrSeni(2,0) = "営業日報(SVR)"
		aparrSeni(3,0) = "時間別売上(SVR)"
		aparrSeni(4,0) = "ﾒﾆｭｰ部門別売上(SVR)"
		aparrSeni(5,0) = "客層別売上(SVR)"
		aparrSeni(6,0) = "値割引明細・支払内訳(SVR)"
		aparrSeni(7,0) = "売上報告書(SVR)"
		aparrSeni(8,0) = "売上比較分析(SVR)"
		aparrSeni(9,0) = "ABC分析(SVR)"
		aparrSeni(10,0) = "時間帯別ABC分析(SVR)"
		aparrSeni(11,0) = "ABCD分析(SVR)"
		aparrSeni(12,0) = "商品別売上推移表(SVR)"
		aparrSeni(13,0) = "店舗稼働状況表(SVR)"
		aparrSeni(14,0) = "天気別売上状況(SVR)"

		aparrSeni(0,1) = "../tar013/default.asp"
		aparrSeni(1,1) = "../tar023/default.asp"
		aparrSeni(2,1) = "../tar823/default.asp"
		aparrSeni(3,1) = "../tar033/default.asp"
		aparrSeni(4,1) = "../tar043/default.asp"
		aparrSeni(5,1) = "../tar153/default.asp"
		aparrSeni(6,1) = "../tar833/default.asp"
		aparrSeni(7,1) = "../tar053/default.asp"
		aparrSeni(8,1) = "../tar813/default.asp"
		aparrSeni(9,1) = "../tar163/default.asp"
		aparrSeni(10,1) = "../tar383/default.asp"
		aparrSeni(11,1) = "../tar173/default.asp"
		aparrSeni(12,1) = "../tar633/default.asp"
		aparrSeni(13,1) = "../tar223/default.asp"
		aparrSeni(14,1) = "../tar643/default.asp"
	End Select
End Function
%>