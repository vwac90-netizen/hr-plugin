# hr-plugin

인사 데이터로 직원 · 조직의 퇴직 위험을 상/중/하로 나누고, 그 결과를 HR 리스크 대시보드로 보여 주는 Claude 플러그인입니다. 스킬 두 개가 들어 있습니다.

| 스킬 | 언제 쓰나 | 결과 |
|---|---|---|
| `/hr-risk` | 월간 인사 데이터 엑셀(또는 CSV)로 퇴직 위험을 볼 때 | 퇴직 위험 결과 엑셀 · 3줄 요약 보고서 |
| `/make_dashboard` | hr-risk 결과 엑셀을 화면으로 보거나 팀장에게 나눠 줄 때 | HR용 `dashboard.html` · 공유용 `dashboard_share.html` |

- make_dashboard는 점수를 새로 계산하지 않습니다. 원본 인사 데이터를 함께 넣으면 근거 점수 본부 · 팀 평균까지 나옵니다.
- 팀장에게는 공유용 `dashboard_share.html`만 보냅니다.

## 설치

```
/plugin marketplace add vwac90-netizen/hr-plugin
/plugin install hr-plugin@hr-team
```
