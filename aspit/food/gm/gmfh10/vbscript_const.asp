<%
'************************************************************************
'*  ファイル名　  : vbscript_const.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 取扱商品ﾏｽﾀ用vbscript&Const値
'*  備考　　　　　:
'*  更新履歴	  : 2010/08/09 Ver 001 版数を001とする　by 神田
'************************************************************************
'■■■■■■■■■■■■■■■■■■■■■■■
'■					Const部					 ■
'■■■■■■■■■■■■■■■■■■■■■■■


'▼▼ﾌｨｰﾙﾄﾞ用定数▼▼

'ﾌｪｰｽﾞ
Const G_CON_SHINKI		= 1		'新規登録画面作成
Const G_CON_KOSHIN		= 2		'更新画面作成
Const G_CON_FUKUSHA		= 3		'複写登録画面作成
Const G_CON_DELETE		= 4		'削除ﾓｰﾄﾞ
Const G_CON_SHOKUZAI	= 5		'業者企業食材
Const G_CON_TCANCEL		= 6		'登録ｷｬﾝｾﾙ
Const G_CON_UPCANCEL	= 7		'更新ｷｬﾝｾﾙ
Const G_CON_TOROKU		= 8		'入力ﾃﾞｰﾀ登録ﾓｰﾄﾞ
Const G_CON_UPDATE		= 9		'入力ﾃﾞｰﾀ更新ﾓｰﾄﾞ

'ｴﾗｰﾒｯｾｰｼﾞ


'▲▲ﾌｨｰﾙﾄﾞ用定数▲▲


on error resume next

%>


<%
'■■■■■■■■■■■■■■■■■■■■■■■
'■					VBScript部				 ■
'■■■■■■■■■■■■■■■■■■■■■■■

%>
<%
Function cfGetTani(ByRef xCnt,ByRef xData)
'************************************************************************
'*  関数名　　: function cfGetTani() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の単位データ取得
'*  引数　　　: xCnt :ﾃﾞｰﾀ数
'*			  : xData:取得ﾃﾞｰﾀ
'*  戻り値　　: True :成功
'*			  : False:失敗
'*  備考　　　:
'*  更新履歴　: 2010/08/09 Ver 001 版数を001とする  by 神田
'************************************************************************

	Dim xResult
	Dim xSql
	
	cfGetTani = False

	'SQL文
	xStr = ""
	xStr = xStr & " SELECT 単位CD,単位名称"
	xStr = xStr & " FROM M_単位"
	xStr = xStr & " ORDER BY 単位CD" 
	
	xResult = cfMkArraySearchData(xStr,xCnt,xData,True)
	
	Select Case xResult
	Case SQL_NG
	'ｴﾗｰ時
		 Call csDisplayMsg(SQL_NG,"","")
		 Exit Function
	Case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
'		 Call asDisplayMsg(10,0)
		 Exit Function
	End Select

	cfGetTani = True
	
End Function
%>

<%
Function cfChkDltEnable(xGyoshaCd,xShokuzaiCd)
'************************************************************************
'*  関数名　　: Function cfChkDltEnable()
'*  版数　　　: 001
'*  機能概要　: ﾃﾞｰﾀ削除の可不可ﾁｪｯｸ
'*  引数　　　: xGyoshaCd   : 業者CD
'*			  : xShokuzaiCd : 業者食材CD
'*  戻り値　　: True :削除可
'*			  : False:削除不可 Or ｴﾗｰ
'*  備考　　　:
'*  更新履歴　: 2010/08/09 Ver 001 版数を001とする  by 神田
'************************************************************************

	Dim xSql	'SQL文
	Dim xResult	'検索結果
	Dim xCnt	'検索ﾃﾞｰﾀ総数
	Dim xData()	'検索ﾃﾞｰﾀ

	cfChkDltEnable = False

	'■■'SQL文■■
	xSql = ""
	xSql = xSql & " SELECT 食材ID"
	xSql = xSql & " FROM M_業者企業食材"
	xSql = xSql & " INNER JOIN M_企業食材"
	xSql = xSql & " ON M_企業食材.企業CD = M_業者企業食材.企業CD"
	xSql = xSql & " AND M_企業食材.企業食材CD = M_業者企業食材.企業食材CD"
	xSql = xSql & " WHERE M_業者企業食材.業者CD =" & xGyoshaCd
	xSql = xSql & " AND M_業者企業食材.業者食材CD = '" & xShokuzaiCd & "'"
	
	'検索データの取得
	xResult = cfMkArraySearchData(xSql,xCnt,xData,True)
		
	Select Case xResult
	
	'ﾃﾞｰﾀ有処理(ﾒｯｾｰｼﾞ表示)
	Case SQL_SUCCESS
		 Call csDisplayMsg(21,"","")
		 Exit Function
		 
	'Dbエラー時処理	 
	Case SQL_NG
		 Call csDisplayMsg(SQL_NG,"","")
		 Exit Function
	End Select
	
	cfChkDltEnable = True
	
End Function
%>

<%
Sub csDisplayMsg(xMsgCd,xGyoshaCd,xShokuCd)
'************************************************************************
'*  関数名　　: Sub csDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: xMsgCd  :ﾒｯｾｰｼﾞCD
'*			  : xGyoshaCd : 業者ｺｰﾄﾞ
'*			  : xShokuCd  : 業者食材ｺｰﾄﾞ
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/08/09 Ver 001 版数を001とする  by 神田
'************************************************************************

Dim xMsg	'表示ﾒｯｾｰｼﾞ文

	Select Case xMsgCd
	
	'処理終了ﾒｯｾｰｼﾞ
	Case 1
		xMsg = "登録が終了しました。"
	Case 2
		xMsg = "更新が終了しました。"
	Case 3
		xMsg = "削除が終了しました。"
	
	'各処理ﾒｯｾｰｼﾞ
	Case 11	'ﾃﾞｰﾀ重複処理
		xMsg = "業者コード「" & xGyoshaCd & "」・<br>" & _
				"業者食材コード「" & xShokuCd & "」は、すでに登録済みです"

	Case 12	'ﾃﾞｰﾀ削除
		xMsg ="業者食材コード「" & xShokuCd & "」は、他のユーザによりデータが削除されています。" 
	
	Case 21	'関連食材表示
		xMsg = "企業食材マスタが関連付けられているため削除できません。"
	
	'共通ﾒｯｾｰｼﾞ
	Case SQL_DATA_NONE	'ﾃﾞｰﾀ無し
		xMsg = "検索データはありませんでした。"
	
	Case SQL_NG	'ｴﾗｰ
		xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
				
	End Select
	%>

	<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
					<center>
					<font color="red"><strong><%=xMsg%></strong></font>
					</center>
				</td>
			</tr>
		</table>
	</body>

<%
End Sub
%>
