// archDiagram sample in the white board style: panels with a bold title,
// nested sub-panels, titled list boxes, cylinders for storage, logos on boxes
// and panel corners -- a data collection → storage → training overview.
//
// node examples/arch-diagram.js preview/arch-diagram.pptx
const path = require("path");
const fs = require("fs");
const { createDeck } = require("../template");

const out = process.argv[2] || path.join(__dirname, "..", "preview", "arch-diagram.pptx");
fs.mkdirSync(path.dirname(out), { recursive: true });

const d = createDeck({ title: "프로젝트 중간 보고", usePresenterFile: false, palette: process.env.PALETTE || "navy" });
const { MX } = d;
const logo = (n) => path.join(__dirname, "..", "assets", "logos", `${n}.png`);

const s = d.content("모방 학습 데이터 흐름", { lead: "장비 구성과 텔레옵으로 에피소드를 모아 저장소에 올리고, 학습 서버가 데이터셋으로 내려받아 정책을 학습" });

const DOCKER = "1D7FD1";
// one row of boxes inside the lower sub-panels, and the list boxes above them
const ROW = 3.25;
const NH = 0.6;
const listBox = (id, title, items, x) => ({ id, title, items, x, y: 0.95, w: 1.7, h: 1.15 });

d.archDiagram(s, "flow", {
  x: MX, y: 1.9,
  style: "board",
  groups: [
    { label: "Data Collection", x: 0, y: 0, w: 6.35, h: 4.6, tone: "tint" },
    { id: "hw", label: "Hardware Configuration", x: 0.2, y: 0.5, w: 5.95, h: 1.8, tone: "sub" },
    { label: "Teleoperation", x: 0.2, y: 2.6, w: 2.85, h: 1.8, tone: "sub" },
    { label: "Data recording", x: 3.3, y: 2.6, w: 2.85, h: 1.8, tone: "sub" },
    { label: "Keeper Storage", corner: logo("keeper"), x: 7.3, y: 0, w: 1.8, h: 4.6, tone: "tint" },
    { label: "Training", note: "학습 서버", corner: [logo("docker"), logo("nvidia")], x: 9.6, y: 0, w: 2.53, h: 4.6, tone: "tint" },
  ],
  nodes: [
    listBox("master", "Master", ["Leader arm", "SpaceMouse · Gamepad", "VR"], 0.4),
    listBox("slave", "Slave", ["Follower arm", "FR3", "SO-101"], 2.325),
    listBox("sensors", "Sensors · Tools", ["Camera", "Gripper"], 4.25),

    { id: "leader", title: "Leader", sub: "관절 값 읽기", x: 0.4, y: ROW, w: 1.05, h: NH },
    { id: "follower", title: "Follower", sub: "목표 추종", x: 1.8, y: ROW, w: 1.05, h: NH },
    { id: "episode", title: "Episode", sub: "관절 · 영상", x: 3.5, y: ROW, w: 1.0, h: NH },
    { id: "dataset", title: "LeRobot", sub: "v3.0", x: 4.85, y: ROW, w: 1.1, h: NH, icon: logo("huggingface") },

    { id: "hwdb", title: "Hardware DB", sub: "rig · 보정", shape: "cylinder", x: 7.5, y: 0.75, w: 1.4, h: 1.15 },
    { id: "datadb", title: "Data DB", sub: "에피소드", shape: "cylinder", x: 7.5, y: ROW - 0.3, w: 1.4, h: 1.15 },

    { id: "pull", title: "Dataset", sub: "Task 별 내려받기", x: 9.82, y: 0.75, w: 2.09, h: NH, icon: logo("huggingface") },
    { id: "process", title: "Data processing", items: ["형식 변환 · 검증", "학습 / 평가 분리"], x: 9.82, y: 1.85, w: 2.09, h: 1.0 },
    { id: "train", title: "Policy 학습", sub: "컨테이너 · GPU", x: 9.82, y: ROW, w: 2.09, h: NH, accent: DOCKER, icon: logo("docker") },
  ],
  edges: [
    { from: "leader", to: "follower" },
    { from: "follower", to: "episode", step: 1 },
    { from: "episode", to: "dataset" },
    { from: "hw", to: "hwdb", toAt: 0.6, fromAt: (0.75 + 1.15 * 0.6 - 0.5) / 1.8, label: "rig.yaml" },
    { from: "dataset", to: "datadb", step: 2, label: "Task_name", pos: 0.565, toAt: 0.6, fromAt: 0.65 },
    { from: "datadb", to: "pull", fromSide: "right", fromAt: 0.6, toSide: "left", mid: 9.22, step: 3 },
    { from: "pull", to: "process" },
    { from: "process", to: "train" },
    { from: "hwdb", to: "datadb", dashed: true, label: "장비 이력" },
  ],
  legend: { solid: "데이터 흐름", dashed: "참조", step: "진행 순서", x: 7.4, y: 5.03 },
});
d.caption(s, "flow-caption", "Figure 1. 데이터 수집 → 저장 → 학습 — 흰 보드 스타일 구조도", MX, 6.93, 7);

d.save(out).then((f) => console.log(f));
