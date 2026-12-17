/* AI 연결 설정: AI와 관련된 설정은 이 파일 한 곳에서만 바꿉니다. (구조는 docs/AI연결구조.md)
 *
 * 주의: 이 저장소는 공개(GitHub)입니다. API 키를 여기에 적지 마세요.
 * 앱이 부르는 곳(endpoint)은 키를 서버에서 따로 들고 있는 중계 서버여야 합니다.
 */
window.AI_CONFIG = {
  // 'off'   = 연결 안 함(지금 상태). 규칙 추천만 보여 줍니다.
  // 'proxy' = 아래 endpoint(중계 서버)로 요청을 보냅니다.
  mode: 'off',

  // 중계 서버 주소. 예) 'https://내-서버.example.com/recommend'  (mode가 'proxy'일 때만 씀)
  endpoint: '',

  // AI에게 매번 똑같이 보낼 고정 지시 파일
  systemPromptPath: 'prompts/system-prompt.md',

  // 이 시간(밀리초) 안에 답이 없으면 규칙 추천으로 바꿉니다.
  timeoutMs: 10000,

  // AI에게 후보로 보낼 오름 수의 최대값 (규칙 점수가 높은 순)
  maxCandidates: 23
};
