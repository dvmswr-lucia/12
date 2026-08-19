# Lab Note

`index.html`을 더블클릭하면 실행되는 96 well qPCR 연구 노트 앱입니다.

- 날짜별 연구 업무 및 관찰 사항 기록
- 8행(A–H) × 12열(1–12)의 96 well plate 입력
- 8·16·24 … 96 wells 중 필요한 크기 선택
- 현재 선택 well부터 시료 번호의 시작~끝 범위 또는 쉼표 목록을 자동 입력
- 각 well별 시료 번호, DNA 농도, A260/A280 순도, Cq/Ct, 결과, 메모 기록
- 시료 배치표/수기 연구노트 사진 첨부 및 미리보기
- dsDNA 측정 Excel의 `Results summary` 탭에서 농도와 A260/A280·A260/A230 순도를 well 위치에 자동 반영
- qPCR Excel의 `Results` 탭에서 Well position·Target Name·Ct를 well 위치에 자동 반영
- 저장된 모든 실험을 Excel에서 바로 열 수 있는 `.xls` 파일로 내보내기
- JSON 형식 백업 및 팀원 기록 가져오기

## 팀 공용으로 사용하려면

현재 버전은 브라우저 로컬 저장소를 사용하므로 각 컴퓨터의 데이터가 분리됩니다. 연구실 전체가 동시에 같은 데이터를 다루려면 사용자 인증, 권한(작성자/관리자), 변경 이력 및 암호화된 클라우드 DB가 필요합니다. Supabase 또는 Firebase를 연결한 뒤 Vercel/Netlify/GitHub Pages 같은 HTTPS 호스팅에 올리면 됩니다. 민감한 연구/환자 유래 시료 정보는 기관의 보안·IRB 정책에 맞는 저장소만 사용하세요.
