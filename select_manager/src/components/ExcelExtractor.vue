<template>
  <div>
    <h2>프로젝트 UI담당자 및 담당자 현황</h2>

    <input type="file" @change="handleFile" accept=".xlsx, .xls" />

    <div class="search-container">
      <input
        v-model="searchOpen"
        placeholder="오픈 날짜 검색"
        style="width: 200px; padding: 6px;"
      />
      <input
        v-model="searchProject"
        placeholder="프로젝트명 검색"
        style="width: 250px; padding: 6px;"
      />
      <input
        v-model="searchUI"
        placeholder="UI개발 담당자 이름 검색"
        style="width: 250px; padding: 6px;"
      />
    </div>

    <div class="search-container">
      <div>검색된 프로젝트 수: {{ filteredRows.length }}</div>
      <button
        @click="exportExcel"
        :disabled="filteredRows.length === 0"
        style="padding: 6px 12px;"
      >
        엑셀로 내보내기
      </button>
      <button @click="clearData" style="margin-top: 0px;">데이터 초기화</button>
    </div>

    <table v-if="filteredRows.length" style="width: 100%; border-collapse: collapse;">
      <thead>
        <tr>
          <th style="border: 1px solid #ccc; padding: 8px;">오픈 날짜</th>
          <th style="border: 1px solid #ccc; padding: 8px;">프로젝트명</th>
          <th style="border: 1px solid #ccc; padding: 8px;">요청팀</th>
          <th style="border: 1px solid #ccc; padding: 8px;">기획</th>
          <th style="border: 1px solid #ccc; padding: 8px;">화면안</th>
          <th style="border: 1px solid #ccc; padding: 8px;">디자인</th>
          <th style="border: 1px solid #ccc; padding: 8px;">UI개발 (클릭해서 수정)</th>
          <th style="border: 1px solid #ccc; padding: 8px;">웹개발</th>
        </tr>
      </thead>
      <tbody>
        <tr
          v-for="(row, idx) in filteredRows"
          :key="rowKey(row, idx)"
          :style="getBorderStyle(idx)"
        >
          <td style="border: 1px solid #ccc; padding: 8px;">{{ row.open }}</td>
          <td style="border: 1px solid #ccc; padding: 8px;">{{ row.project }}</td>
          <td style="border: 1px solid #ccc; padding: 8px;">{{ row.requestTeam || "-" }}</td>
          <td style="border: 1px solid #ccc; padding: 8px;">{{ row.planning || "-" }}</td>
          <td style="border: 1px solid #ccc; padding: 8px;">{{ row.screen || "-" }}</td>
          <td style="border: 1px solid #ccc; padding: 8px;">{{ row.design || "-" }}</td>
          <td style="border: 1px solid #ccc; padding: 8px;">
            <template v-if="editingKey === rowKey(row, idx)">
              <input
                v-model="editableUI[editingKey]"
                @blur="saveUI(row, idx)"
                @keydown.enter.prevent="saveUI(row, idx)"
                placeholder="담당자 입력"
                style="width: 150px; padding: 4px;"
              />
            </template>
            <template v-else>
              <span class="editable-ui"
                @click="startEditing(row, idx)"
                :title="'클릭해서 수정하기'"
              >
                {{ row.ui && row.ui !== "미지정" ? row.ui : "-" }}
              </span>
            </template>
          </td>
          <td style="border: 1px solid #ccc; padding: 8px;">{{ row.webDev || "-" }}</td>
        </tr>
      </tbody>
    </table>

    <div v-else style="margin-top: 20px; color: #888;">데이터가 없습니다.</div>
  </div>
</template>

<script setup>
import "../css/Excel.css";
import * as XLSX from "xlsx";
import { ref, computed, onMounted, nextTick } from "vue";

const rows = ref([]);
const searchOpen = ref("");
const searchProject = ref("");
const searchUI = ref("");

const editingKey = ref(null);
const editableUI = ref({});

const keyMap = {
  open: ["오픈", "오픈 날짜", "Open", "오픈날짜"],
  project: ["업무내역", "프로젝트명", "프로젝트", "Project"],
  requestTeam: ["요청팀"],
  planning: ["기획"],
  screen: ["화면안"],
  design: ["디자인"],
  ui: ["UI개발", "UI 담당자", "UI개발자"],
  webDev: ["웹개발"],
};

function findKey(row, candidates) {
  for (const key of candidates) {
    if (key in row) return key;
  }
  return undefined;
}

function handleFile(event) {
  const file = event.target.files[0];
  if (!file) return;

  const reader = new FileReader();
  reader.onload = (e) => {
    const data = new Uint8Array(e.target.result);
    const workbook = XLSX.read(data, { type: "array" });
    const sheetName = workbook.SheetNames[0];
    const worksheet = workbook.Sheets[sheetName];

    const json = XLSX.utils.sheet_to_json(worksheet, { defval: "", raw: false });
    if (json.length === 0) {
      rows.value = [];
      localStorage.removeItem("projectData");
      return;
    }

    const openKey = findKey(json[0], keyMap.open);
    const projectKey = findKey(json[0], keyMap.project);
    const requestTeamKey = findKey(json[0], keyMap.requestTeam);
    const planningKey = findKey(json[0], keyMap.planning);
    const screenKey = findKey(json[0], keyMap.screen);
    const designKey = findKey(json[0], keyMap.design);
    const uiKey = findKey(json[0], keyMap.ui);
    const webDevKey = findKey(json[0], keyMap.webDev);

    if (
      !openKey ||
      !projectKey ||
      !requestTeamKey ||
      !planningKey ||
      !screenKey ||
      !designKey ||
      !uiKey ||
      !webDevKey
    ) {
      alert(
        `엑셀에 필요한 컬럼명이 일부 누락되었습니다.\n확인된 컬럼 -
        오픈: ${openKey}, 프로젝트: ${projectKey}, 요청팀: ${requestTeamKey}, 기획: ${planningKey},
        화면안: ${screenKey}, 디자인: ${designKey}, UI개발: ${uiKey}, 웹개발: ${webDevKey}`
      );
      rows.value = [];
      localStorage.removeItem("projectData");
      return;
    }

    let lastOpen = "";
    const result = [];
    for (const row of json) {
      let open = row[openKey] ? String(row[openKey]).trim() : "";
      const project = row[projectKey] ? String(row[projectKey]).trim() : "";
      const requestTeam = row[requestTeamKey] ? String(row[requestTeamKey]).trim() : "";
      const planning = row[planningKey] ? String(row[planningKey]).trim() : "";
      const screen = row[screenKey] ? String(row[screenKey]).trim() : "";
      const design = row[designKey] ? String(row[designKey]).trim() : "";
      let ui = row[uiKey] ? String(row[uiKey]).trim() : "";
      const webDev = row[webDevKey] ? String(row[webDevKey]).trim() : "";

      if (!open) open = lastOpen;
      else lastOpen = open;

      if (!ui) ui = "미지정";

      if (project) {
        result.push({
          open,
          project,
          requestTeam,
          planning,
          screen,
          design,
          ui,
          webDev,
        });
      }
    }
    rows.value = result;

    editableUI.value = {};
    result.forEach((item, i) => {
      editableUI.value[rowKey(item, i)] = item.ui === "미지정" ? "" : item.ui;
    });

    localStorage.setItem("projectData", JSON.stringify(result));
  };
  reader.readAsArrayBuffer(file);
}

onMounted(() => {
  const saved = localStorage.getItem("projectData");
  if (saved) {
    try {
      const parsed = JSON.parse(saved);
      rows.value = parsed;

      editableUI.value = {};
      parsed.forEach((item, i) => {
        editableUI.value[rowKey(item, i)] = item.ui === "미지정" ? "" : item.ui;
      });
    } catch (e) {
      console.error("저장된 데이터 파싱 실패:", e);
      localStorage.removeItem("projectData");
    }
  }
});

function rowKey(row, idx) {
  return `${row.open}__${row.project}__${idx}`;
}

function startEditing(row, idx) {
  editingKey.value = rowKey(row, idx);
  if (!editableUI.value[editingKey.value]) {
    const found = rows.value.find((r, i) => rowKey(r, i) === editingKey.value);
    editableUI.value[editingKey.value] = found?.ui === "미지정" ? "" : found?.ui || "";
  }
  nextTick(() => {
    const input = document.querySelector("input[placeholder='담당자 입력']");
    if (input) input.focus();
  });
}

function saveUI(row, idx) {
  if (!editingKey.value) return;

  const newName = editableUI.value[editingKey.value]?.trim();

  const index = rows.value.findIndex((r, i) => rowKey(r, i) === editingKey.value);
  if (index !== -1) {
    if (newName) {
      rows.value[index].ui = newName;
      editableUI.value[editingKey.value] = newName;
      editingKey.value = null;
    } else {
      rows.value[index].ui = "미지정";
      editableUI.value[editingKey.value] = "";
      // editingKey.value 유지 (input 계속 보이게)
    }
  }
  localStorage.setItem("projectData", JSON.stringify(rows.value));
}

const filteredRows = computed(() => {
  return rows.value.filter((row) => {
    const openMatch = searchOpen.value
      ? String(row.open).toLowerCase().includes(searchOpen.value.toLowerCase())
      : true;
    const projectMatch = searchProject.value
      ? String(row.project).toLowerCase().includes(searchProject.value.toLowerCase())
      : true;
    const uiMatch = searchUI.value
      ? String(row.ui).toLowerCase().includes(searchUI.value.toLowerCase())
      : true;
    return openMatch && projectMatch && uiMatch;
  });
});

// 같은 날짜 범위 마지막 행에 두꺼운 테두리 적용
function getBorderStyle(idx) {
  if (idx === filteredRows.value.length - 1) {
    return "border-bottom: 3px solid #444;";
  }
  const curDate = filteredRows.value[idx].open;
  const nextDate = filteredRows.value[idx + 1]?.open;
  if (curDate !== nextDate) {
    return "border-bottom: 3px solid #444;";
  }
  return "border-bottom: 1px solid #eee;";
}

function clearData() {
  rows.value = [];
  searchOpen.value = "";
  searchProject.value = "";
  searchUI.value = "";
  editableUI.value = {};
  editingKey.value = null;
  localStorage.removeItem("projectData");
}

function exportExcel() {
  if (filteredRows.value.length === 0) {
    alert("내보낼 데이터가 없습니다.");
    return;
  }
  const dataToExport = filteredRows.value.map((row) => ({
    "오픈 날짜": row.open,
    "프로젝트명": row.project,
    "요청팀": row.requestTeam || "",
    "기획": row.planning || "",
    "화면안": row.screen || "",
    "디자인": row.design || "",
    "UI담당자": row.ui === "미지정" ? "" : row.ui,
    "웹개발": row.webDev || "",
  }));
  const worksheet = XLSX.utils.json_to_sheet(dataToExport);
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, worksheet, "프로젝트");
  XLSX.writeFile(workbook, "project_export.xlsx");
}
</script>

<style>
/* 스타일은 외부 Excel.css로 분리하셨다고 하셨으니, 내부 스타일은 비워두거나 필요 시 추가하세요 */
</style>
