// archDiagram sample: the Sim Client SO-101 capture pipeline (one Docker
// container per rig) and how it reaches Sim Studio, drawn as a paper figure.
//
// node examples/arch-diagram.js preview/arch-diagram.pptx
const path = require("path");
const fs = require("fs");
const { createDeck } = require("../template");

const out = process.argv[2] || path.join(__dirname, "..", "preview", "arch-diagram.pptx");
fs.mkdirSync(path.dirname(out), { recursive: true });

const d = createDeck({ title: "프로젝트 중간 보고", usePresenterFile: false, palette: process.env.PALETTE || "navy" });
const { MX } = d;

const s = d.content("녹화 파이프라인", { lead: "녹화만 Rig별 Docker 컨테이너로 분리 — 인증·업로드는 호스트, 장치와 writer는 컨테이너" });

// rows (inches from the figure's top) and the box height
const R = [0.35, 1.15, 1.95, 2.75, 3.55];
const NH = 0.58;
const node = (id, title, sub, x, w, row, extra = {}) => ({ id, title, sub, x, y: R[row], w, h: NH, ...extra });

d.archDiagram(s, "pipeline", {
  x: MX, y: 1.95,
  dark: true,
  groups: [
    { label: "Sim Studio · 서버", x: 0, y: 0, w: 2.45, h: 4.35, tone: "tint" },
    { label: "Sim Client · 호스트 (Ubuntu PC)", x: 2.95, y: 0, w: 3.75, h: 4.35, tone: "plain" },
    { label: "capture-<rig> 컨테이너", x: 7.15, y: 0.75, w: 3.55, h: 3.6, tone: "dashed" },
    { label: "장치", x: 10.95, y: 0.75, w: 1.18, h: 3.6, tone: "grey" },
  ],
  nodes: [
    node("auth", "Auth", "client-login · PKCE", 0.17, 2.11, 0),
    node("rigfiles", "Rig 파일", "rig.yaml · 보정 · Task", 0.17, 2.11, 1),
    node("ws", "Client WebSocket", "/api/v1/ws/client", 0.17, 2.11, 2),
    node("web", "Capture 페이지", "Start · 미리보기 · 재생", 0.17, 2.11, 3),
    node("upload", "업로드 API", "이어 올리기 · recording.created", 0.17, 2.11, 4),

    node("dash", "대시보드 :4510", "로그인 · 토큰 (0600)", 3.1, 1.5, 0),
    node("rigsync", "Rig 동기화", "rig.yaml · ports.yaml", 3.1, 1.5, 1),
    node("runtime", "Runtime", "capture_start · save", 3.1, 1.5, 2),
    node("queue", "업로드 큐", "uploads/ · tar", 3.1, 1.5, 4),
    node("teleop", "단독 텔레옵 · 보정", "호스트에서 직접", 5.05, 1.5, 0),
    node("docker", "Docker 관리자", "준비 확인 · 실행 · 제어", 5.05, 1.5, 2, { strong: true }),
    node("episodes", "에피소드", "<task>/<ep>.lerobot", 5.05, 1.5, 4),

    node("worker", "Worker HTTP", ":8080 /v1", 7.3, 1.45, 2, { strong: true }),
    node("recorder", "녹화 · writer", "LeRobot v3.0", 7.3, 1.45, 4),
    node("arm", "리더→팔로워", "속도 제한 · 토크", 9.1, 1.45, 1),
    node("camera", "카메라 캡처", "단조 시계 · JPEG", 9.1, 1.45, 3),

    node("arms", "SO-101 팔", "리더 · 팔로워", 11.03, 1.02, 1),
    node("cams", "USB 카메라", "V4L2", 11.03, 1.02, 3),
  ],
  edges: [
    { from: "auth", to: "dash", both: true, step: 1, label: "로그인" },
    { from: "ws", to: "runtime", both: true, step: 2, label: "WS · 상태" },
    { from: "rigfiles", to: "rigsync", step: 3, label: "rig · 보정" },
    { from: "web", to: "ws", step: 4, label: "capture.start" },
    { from: "runtime", to: "docker", step: 5 },
    { from: "docker", to: "worker", step: 6, label: "실행" },
    { from: "rigsync", to: "arm", fromAt: 0.3, toAt: 0.3, pos: 0.3, label: "/rig (읽기 전용)" },
    { from: "worker", to: "recorder", dashed: true, label: "명령" },
    { from: "arm", to: "recorder", fromSide: "left", fromAt: 0.75, toSide: "right", via: [[8.92, R[1] + NH * 0.75], [8.92, R[4] + NH / 2]], step: 7 },
    { from: "camera", to: "recorder", fromSide: "left", toSide: "right", via: [[8.92, R[3] + NH / 2], [8.92, R[4] + NH / 2]] },
    { from: "arm", to: "arms", both: true },
    { from: "cams", to: "camera" },
    { from: "recorder", to: "episodes", step: 8, label: "저장" },
    { from: "episodes", to: "queue", step: 9, label: "tar" },
    { from: "queue", to: "upload", step: 10, label: "업로드" },
    { from: "teleop", to: "arms", toSide: "top", dashed: true, both: true, label: "Docker 없이 직접 구동" },
  ],
  legend: { solid: "명령 · 데이터", dashed: "기존 경로 · 제어", step: "진행 순서" },
});
d.caption(s, "pipeline-caption", "Figure 1. SO-101 녹화 파이프라인 — Rig별 Docker 컨테이너와 Sim Studio 연결", MX, 6.93, 9);

d.save(out).then((f) => console.log(f));
