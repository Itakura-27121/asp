<!-- error.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<table height="70%" width="95%">
<tr>
	<td class="forMessage" style="text-align:center;">
			<%
			If apintDefault_ErrCd <> 0 Then
				If apstrKigyoShokuzaiCd = "" Then
					apstrKigyoShokuzaiCd = "【未設定】"
				End If
				Select Case apintDefault_ErrCd
					Case 1
						Response.Write(Replace(MSG_INF005, "{0}", "企業"))
					Case 2
						Response.Write(Replace(MSG_INF005, "{0}", "店舗"))
					Case 3
						Response.Write(Replace(MSG_INF005, "{0}", "大分類"))
					Case 4
						Response.Write(Replace(MSG_INF005, "{0}", "単位"))
					Case 5
						Response.Write(Replace(MSG_INF005, "{0}", "企業食材"))
					Case 6
						Response.Write("企業食材コード「 " & apstrKigyoShokuzaiCd & " 」は承認済みです。")
					Case 7
						Response.Write(Replace(MSG_INF005, "{0}", "業者食材"))
					Case 8
						Response.Write(Replace(MSG_INF005, "{0}", "仕入先"))
					'Case 9
					'	Response.Write(Replace(MSG_INF005, "{0}", "発注基本"))
					Case 10
						Response.Write("企業食材コードが使用コード最大値まで使用されています。自動付番出来ません。<br>" & _
									   "食材登録ルールを見直してください。")
					Case 11
						Response.Write("業者食材コードを半角" & apRegistRule.KigyoShokuzaiCdSuffixLength() & "文字以内で入力してください。")
					Case 12
						Response.Write("企業食材コード「" & apstrKigyoShokuzaiCd & "」は他のユーザーによりデータが削除されています。")
					Case 13
						Response.Write("企業食材コード「" & apstrKigyoShokuzaiCd & "」は他のユーザにより承認済みです。")
					Case 14
						Response.Write("企業食材コード「" & apstrKigyoShokuzaiCd & "」は他のユーザにより登録済みです。")
					Case 15
						Response.Write("業者食材マスタが他のユーザにより削除されています。")
					Case 16
						Response.Write("企業仕入先マスタが他のユーザにより削除されています。")
					Case 17
						Response.Write("相場品使用区分が「使用不可」のため「相場品」の登録はできません。")
					'Case 18
					'	Response.Write("業者食材名称「" & apstrErrMsgTemp & "」が既に諸口として登録済みです。")
					Case 19
						Response.Write("業者食材マスタの<br>" & _
									   "業者コード「" & aplngShiiresakiCd & "」・" & _
									   "業者食材コード「" & apstrGyoshaShokuzaiCd & "」・" & _
									   "企業コード「" & aplngLogonKigyoCd & "」は、<br>" & _
									   "登録済みです。")
					Case 20
						Response.Write("企業食材コード「" & apstrKigyoShokuzaiCd & "」は、店舗・地区設定されているので、削除できません。")
					Case 21
						Response.Write("指定の食材親コードは食材として登録がありません。")
					Case 22
						Response.Write("登録指定の食材親コードに食材親コードが設定されているため、親コードとして登録できません。")
					Case 23
						Response.Write("企業食材コード「 " & apstrKigyoShokuzaiCd & " 」は却下済みです。")
					Case 24
						Response.Write("企業食材コード「" & apstrKigyoShokuzaiCd & "」は他のユーザにより却下済みです。")
					Case 25
						Response.Write("自動付番した企業食材コード「" & apstrFailedKigyoShokuzaiCd & "」が他のユーザにより先に登録されました。<br>" & _
									   "企業食材コードが使用コード最大値まで使用されています。自動付番出来ません。<br>" & _
									   "食材登録ルールを見直してください。")
					Case 26
						Response.Write("企業食材コード「" & apstrKigyoShokuzaiCd & "」は、使用実績があるので、削除できません。")
					Case 27
						Response.Write("変更前の配送パターンで、発注締前のデータが存在します。<br>" & _
									   "対象データを０訂正してから、配送パターンの変更を行ってください。<br>" & _
									   "＜対象の配送パターン＞<br>" & _
									  apstrHaisouPatternRemoveErrorInfo)
					Case 28
						Response.Write("食材登録ルール設定の使用コード範囲外のコードが入力されています。")
                    Case 29
                        If apstrGyotaiList <> "" Or apstrTenpoList <> "" Then %>
                        <div id="idCommonMessageBlock" style="margin-top:20px; margin-bottom:20px;">
	                        <div class="forMessage" id="idAlertMessage" style="width:900px; text-align:center;">
		                        食材使用設定情報にて<br>
                                食材利用不可にした業態・店舗の中に<br>
                                <u>発注中（実績）の業態・店舗</u>が存在します。<br>
                                <br>
                                発注を取り消すか、締め時間を過ぎてから<br>
                                改めて設定してください。<br>
                                <br>
		                        <span class="forLinkText" id="idLinkGyotaiTenpoList">→発注中（実績）の業態・店舗一覧を確認する</span>
	                        </div>
	                        <form name="frmOpenGyotaiTenpoList" action="./gyotaiTenpoListWindow.asp" method="POST" target="WindowConfig" onsubmit="return false">
		                        <%'セッションチェック用hidden項目%>
		                        <%Call csSessionCheck_hiddenHtml()%>
		                        <input type="hidden" name="hidLogName" value="<% = apstrLogName %>" />
		                        <input type="hidden" name="hidGyotaiList" value="<% = apstrGyotaiList %>" />
		                        <input type="hidden" name="hidTenpoList" value="<% = apstrTenpoList %>" />
	                        </form>
                        </div>
                        <% End If                     
                    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
                        Response.Write(MSG_ERR001)
                    Case G_CON_RESULT_CODE_NG
                        Response.Write(MSG_ERR057)
					Case Else
						Response.Write(MSG_ERR001)
				End Select
			End If
			%>
	</td>
</tr>
</table>
