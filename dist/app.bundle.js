/* APP_METADATA
{
  "nexusVersion": "1.0.0-beta.1",
  "bundleVersion": "1.0.0-beta.2"
}
*/
var App = (() => {
  var __defProp = Object.defineProperty;
  var __getOwnPropDesc = Object.getOwnPropertyDescriptor;
  var __getOwnPropNames = Object.getOwnPropertyNames;
  var __hasOwnProp = Object.prototype.hasOwnProperty;
  var __export = (target, all) => {
    for (var name in all)
      __defProp(target, name, { get: all[name], enumerable: true });
  };
  var __copyProps = (to, from, except, desc) => {
    if (from && typeof from === "object" || typeof from === "function") {
      for (let key of __getOwnPropNames(from))
        if (!__hasOwnProp.call(to, key) && key !== except)
          __defProp(to, key, { get: () => from[key], enumerable: !(desc = __getOwnPropDesc(from, key)) || desc.enumerable });
    }
    return to;
  };
  var __toCommonJS = (mod) => __copyProps(__defProp({}, "__esModule", { value: true }), mod);

  // src/app.js
  var app_exports = {};
  __export(app_exports, {
    engine: () => engine_exports,
    ui: () => ui_exports
  });

  // src/engine.js
  var engine_exports = {};
  __export(engine_exports, {
    importProgress: () => importProgress,
    updateTracker: () => updateTracker
  });

  // src/config.json
  var config_default = {
    TEMPLATE_TRACKER_ID: "18fYzPwB-_81qwOX1-mYxnEEMM5oo-vCeqhC8LIwxXWw",
    HUB_NAME: "Home",
    VERSION_CELL: "A4",
    REGION_TABS: [
      "V1 - Mondstadt & Liyue",
      "V2 - Inazuma",
      "V3 - Sumeru",
      "V4 - Fontaine",
      "V5 - Natlan",
      "V6 - Nod-Krai",
      "V7 - Snezhnaya"
    ]
  };

  // src/engine.js
  var { TEMPLATE_TRACKER_ID, HUB_NAME, REGION_TABS } = config_default;
  function updateTracker() {
    const currentTracker = SpreadsheetApp.getActiveSpreadsheet();
    if (currentTracker.getId() === TEMPLATE_TRACKER_ID) {
      throw new Error();
    }
    const templateTracker = SpreadsheetApp.openById(TEMPLATE_TRACKER_ID);
    const currentTabMap = createTabMap_(currentTracker);
    const templateTabMap = createTabMap_(templateTracker);
    const { missingTabs, outdatedTabs } = diffTabs_(currentTabMap, templateTabMap);
    const tabsToUpdate = [...missingTabs, ...outdatedTabs];
    if (tabsToUpdate.length === 0) {
      return {
        op: "update",
        status: "no-updates-available"
      };
    }
    const newTabMap = Object.fromEntries(
      tabsToUpdate.map((tabName) => {
        const templateTab = templateTabMap[tabName];
        return [
          tabName,
          templateTab.copyTo(currentTracker)
        ];
      })
    );
    const { tabsWithProgress, tabsWithoutProgress } = splitTabsByProgress_(outdatedTabs, currentTabMap);
    const trashBin = [...tabsWithoutProgress];
    const untransferredAchievements = [];
    if (tabsWithProgress.length > 0) {
      backUpTabs_(tabsWithProgress, currentTabMap);
      untransferredAchievements.push(
        ...transferAchievements_(tabsWithProgress, currentTabMap, newTabMap)
      );
      trashBin.push(
        ...getBackupsToDelete_(tabsWithProgress, untransferredAchievements)
      );
    }
    trashBin.forEach((tabName) => {
      currentTracker.deleteSheet(currentTabMap[tabName]);
    });
    Object.entries(newTabMap).forEach(([tabName, tab]) => {
      tab.setName(tabName);
    });
    syncTabPosition_(currentTracker, templateTabMap);
    updateHub_(currentTracker, currentTabMap, templateTabMap);
    if (untransferredAchievements.length > 0) {
      return {
        op: "update",
        status: "successful-with-warnings",
        untransferredAchievements
      };
    }
    return {
      op: "update",
      status: "successful"
    };
  }
  function importProgress(sourceTrackerId) {
    const currentTracker = SpreadsheetApp.getActiveSpreadsheet();
    const sourceTracker = SpreadsheetApp.openById(sourceTrackerId);
    const sourceTabMap = createTabMap_(sourceTracker, REGION_TABS);
    const sourceTabs = Object.keys(sourceTabMap);
    if (sourceTabs.length === 0) {
      return {
        op: "import",
        status: "no-valid-tabs-in-source",
        regionTabs: REGION_TABS
      };
    }
    const currentTabMap = createTabMap_(currentTracker, sourceTabs);
    const currentTabs = Object.keys(currentTabMap);
    if (currentTabs.length === 0) {
      return {
        op: "import",
        status: "no-valid-tabs-in-current",
        regionTabs: REGION_TABS
      };
    }
    const { tabsWithProgress } = splitTabsByProgress_(currentTabs, sourceTabMap);
    if (tabsWithProgress.length === 0) {
      return {
        op: "import",
        status: "no-import-data-available"
      };
    }
    const untransferredAchievements = transferAchievements_(tabsWithProgress, sourceTabMap, currentTabMap);
    if (untransferredAchievements.length > 0) {
      return {
        op: "import",
        status: "successful-with-warnings",
        untransferredAchievements
      };
    }
    return {
      op: "import",
      status: "successful"
    };
  }
  function createTabMap_(tracker, allowlist) {
    let tabEntries = tracker.getSheets().map((tab) => [tab.getName(), tab]);
    if (allowlist) {
      tabEntries = tabEntries.filter(([tabName]) => allowlist.includes(tabName));
    }
    return Object.fromEntries(tabEntries);
  }
  function diffTabs_(currentTabMap, templateTabMap) {
    const missingTabs = [];
    const outdatedTabs = [];
    REGION_TABS.forEach((tabName) => {
      const tab = currentTabMap[tabName];
      if (!tab) {
        missingTabs.push(tabName);
        return;
      }
      const templateTab = templateTabMap[tabName];
      const tabVersion = tab.getRange("A1").getValue();
      const templateTabVersion = templateTab.getRange("A1").getValue();
      if (tabVersion !== templateTabVersion) {
        outdatedTabs.push(tabName);
      }
    });
    return {
      missingTabs,
      outdatedTabs
    };
  }
  function splitTabsByProgress_(tabNames, tabMap) {
    const tabsWithProgress = [];
    const tabsWithoutProgress = [];
    tabNames.forEach((tabName) => {
      const tab = tabMap[tabName];
      const lastRow = tab.getLastRow();
      const hasProgress = lastRow > 0 && tab.getRange(1, 1, lastRow, 1).getValues().some(([value]) => value === true);
      if (hasProgress) {
        tabsWithProgress.push(tabName);
      } else {
        tabsWithoutProgress.push(tabName);
      }
    });
    return {
      tabsWithProgress,
      tabsWithoutProgress
    };
  }
  function backUpTabs_(tabNames, tabMap) {
    const timestamp = Utilities.formatDate(
      /* @__PURE__ */ new Date(),
      Session.getScriptTimeZone(),
      "yy-MM-dd HH:mm:ss"
    );
    tabNames.forEach((tabName) => {
      tabMap[tabName].setName(`[Backup] ${tabName} (${timestamp} UTC)`);
    });
  }
  function transferAchievements_(tabNames, srcTabMap, destTabMap) {
    const untransferredAchievements = [];
    tabNames.forEach((tabName) => {
      const srcTab = srcTabMap[tabName];
      const destTab = destTabMap[tabName];
      const srcAchievements = getSrcAchievements_(srcTab);
      const destAchievements = getDestAchievements_(destTab);
      const { matched, unmatched } = findMatches_(tabName, srcAchievements, destAchievements);
      if (matched.length > 0) {
        destTab.getRangeList(matched).setValue(true);
      }
      untransferredAchievements.push(...unmatched);
    });
    return untransferredAchievements;
  }
  function getSrcAchievements_(tab) {
    const columnsAB = tab.getRange(1, 1, tab.getLastRow(), 2).getValues();
    const srcAchievements = [];
    columnsAB.forEach(([isChecked, achievement], index) => {
      if (isChecked === true) {
        srcAchievements.push({
          achievement,
          srcRow: index + 1
        });
      }
    });
    return srcAchievements;
  }
  function getDestAchievements_(tab) {
    const lastRow = tab.getLastRow();
    const columnB = lastRow > 0 ? tab.getRange(1, 2, lastRow, 1).getValues() : [];
    const destAchievements = /* @__PURE__ */ new Map();
    columnB.forEach(([achievement], index) => {
      if (achievement !== "") {
        destAchievements.set(achievement, index + 1);
      }
    });
    return destAchievements;
  }
  function findMatches_(tabName, srcAchievements, destAchievements) {
    const matched = [];
    const unmatched = [];
    srcAchievements.forEach(({ achievement, srcRow }) => {
      const destRow = destAchievements.get(achievement);
      if (destRow !== void 0) {
        matched.push(`A${destRow}`);
      } else {
        unmatched.push({
          tabName,
          achievement,
          srcRow
        });
      }
    });
    return { matched, unmatched };
  }
  function getBackupsToDelete_(backups, untransferredAchievements) {
    const backupsToKeep = new Set(
      untransferredAchievements.map(({ tabName }) => tabName)
    );
    return backups.filter(
      (tabName) => !backupsToKeep.has(tabName)
    );
  }
  function syncTabPosition_(currentTracker) {
    const currentTabMap = createTabMap_(currentTracker, REGION_TABS);
    let position = 1;
    REGION_TABS.toReversed().forEach((tabName) => {
      currentTracker.setActiveSheet(currentTabMap[tabName]);
      currentTracker.moveActiveSheet(position++);
    });
  }
  function updateHub_(currentTracker, currentTabMap, templateTabMap) {
    if (currentTabMap[HUB_NAME]) {
      currentTracker.deleteSheet(currentTabMap[HUB_NAME]);
    }
    const newHub = templateTabMap[HUB_NAME].copyTo(currentTracker);
    newHub.setName(HUB_NAME);
    currentTracker.setActiveSheet(newHub);
    currentTracker.moveActiveSheet(1);
  }

  // src/ui.js
  var ui_exports = {};
  __export(ui_exports, {
    showImportPrompt: () => showImportPrompt,
    showModal: () => showModal,
    showSidebar: () => showSidebar
  });

  // src/metadata.json
  var metadata_default = {
    nexusVersion: "1.0.0-beta.1",
    bundleVersion: "1.0.0-beta.2"
  };

  // src/html/sidebar.html
  var sidebar_default = `<!DOCTYPE html>
<html lang="en">

<head>

  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">

  <title>Eternity Sidebar</title>

  <link rel="preconnect" href="https://fonts.googleapis.com">
  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
  <link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=Cinzel&family=Cinzel+Decorative&family=Zen+Kaku+Gothic+New:wght@400;500&family=Orbitron&display=swap">

  <style>
    * {
      box-sizing: border-box;
      margin: 0;
      padding: 0;
    }

    html,
    body {
      width: 100%;
      height: 100%;
      overflow: hidden;
    }

    body {
      display: flex;
      flex-direction: column;
      padding: 24px 16px;
      background-image:
        url('https://raw.githubusercontent.com/L1M17LE55/eternity/refs/heads/<?= branch ?>/assets/sidebar-background.webp');
      background-position: center bottom;
      background-size: cover;
      background-repeat: no-repeat;
    }

    header h1 {
      display: flex;
      justify-content: center;
      align-items: center;
      font-weight: 400;
      letter-spacing: 0.28em;
      color: #ffffff;
      text-shadow: 0 0 6px #ffffff;

      span:first-child {
        font-family: 'Cinzel', serif;
        font-size: 72px;
      }

      span:last-child {
        margin-left: -4px;
        font-family: 'Cinzel Decorative', serif;
        font-size: 32px;
      }
    }

    main {
      z-index: 1;
      display: flex;
      flex: 1;
      flex-direction: column;
      gap: 36px;
      margin-top: 36px;
    }

    .action-container {
      display: flex;
      flex-direction: column;
      align-items: center;
      gap: 8px;
      font-family: 'Zen Kaku Gothic New', sans-serif;

      button {
        display: flex;
        flex-direction: column;
        align-items: center;
        gap: 4px;
        width: 60%;
        border: none;
        background: transparent;
        font-family: inherit;
        font-size: 13px;
        font-weight: 500;
        letter-spacing: 0.2em;
        text-transform: uppercase;
        color: #ffffff;
        text-shadow: 0 0 6px rgba(255, 255, 255, 1);
        cursor: pointer;
        transition: 0.25s ease;

        &::after {
          content: "";
          width: 100%;
          height: 2px;
          background: linear-gradient(to bottom,
              rgba(255, 255, 255, 0.15) 0%,
              rgba(255, 255, 255, 0.85) 50%,
              rgba(255, 255, 255, 0.15) 100%);
          box-shadow: 0 0 6px rgba(255, 255, 255, 1);
          mask-image: linear-gradient(to right,
              transparent 0%,
              black 20%,
              black 80%,
              transparent 100%);
          mask-position: center;
          mask-size: 150% 100%;
          mask-repeat: no-repeat;
          transition: 0.25s ease;
        }

        &:not(:disabled):hover {
          text-shadow:
            0 0 6px rgba(255, 255, 255, 1),
            0 0 12px rgba(255, 255, 255, 1);

          &::after {
            width: 150%;
            mask-size: 100%;
          }
        }

        &:disabled {
          color: rgba(255, 255, 255, 0.5);
          text-shadow: none;
          cursor: wait;

          &::after {
            width: 100%;
            background: rgba(255, 255, 255, 0.25);
            box-shadow: none;
          }
        }
      }

      p {
        position: relative;
        isolation: isolate;
        padding: 8px 16px;
        font-size: 12px;
        font-weight: 400;
        line-height: 1.2;
        letter-spacing: 0.08em;
        text-align: center;
        color: rgba(255, 255, 255, 0.8);
        text-shadow: -2px 2px 4px rgba(0, 0, 0, 1);

        &::before {
          content: "";
          position: absolute;
          inset: 0;
          z-index: -1;
          background: radial-gradient(circle at center,
              rgba(0, 0, 0, 0.3) 0%,
              rgba(0, 0, 0, 0) 100%);
          backdrop-filter: blur(4px);
          mask-image: linear-gradient(to right,
              transparent 0%,
              black 10%,
              black 90%,
              transparent 100%);
        }
      }
    }

    footer {
      font-family: 'Orbitron', sans-serif;
      font-size: 8px;
      letter-spacing: 0.2em;
      text-align: center;
      text-transform: uppercase;
      color: #ffffff;
    }
  </style>

  <style>
    #petal-container {
      position: fixed;
      inset: 0;
      pointer-events: none;
      overflow: hidden;
      z-index: 0;
      perspective: 700px;

      .petal {
        position: absolute;
        top: -20px;
        width: 11px;
        height: 7px;
        background: linear-gradient(135deg,
            #fff2f9 0%,
            #ffc2e6 65%,
            #f495ce 100%);
        border-radius: 80% 15% 75% 25% / 75% 25% 80% 15%;
        box-shadow: 0 0 6px 1px rgba(255, 175, 230, 0.4);
        transform-style: preserve-3d;
        animation:
          fall linear infinite,
          drift ease-in-out infinite alternate,
          tumble ease-in-out infinite alternate;
        will-change: transform, opacity;
      }
    }

    @keyframes fall {
      0% {
        transform: translate3d(0, -30px, 0);
        opacity: 0;
      }

      15% {
        opacity: var(--max-opacity, 0.8);
      }

      85% {
        opacity: var(--max-opacity, 0.75);
      }

      100% {
        transform: translate3d(var(--wind-drift, 80px), 108vh, 0);
        opacity: 0;
      }
    }

    @keyframes drift {
      0% {
        margin-left: -12px;
      }

      100% {
        margin-left: 12px;
      }
    }

    @keyframes tumble {
      0% {
        rotate: 0.8 0.5 0.2 -28deg;
      }

      50% {
        rotate: 0.3 0.9 -0.2 35deg;
      }

      100% {
        rotate: -0.6 0.4 0.5 75deg;
      }
    }
  </style>

</head>

<body>

  <div id="petal-container"></div>

  <header>
    <h1><span>e</span><span>tERNity</span></h1>
  </header>

  <main>
    <div class="action-container">
      <button id="update-tracker">Update tracker</button>
      <p>
        Click "Update tracker" to get the latest changes from the template.<br>
        Current template version: <?= templateVersion ?>
      </p>
    </div>

    <div class="action-container">
      <button id="import-progress">Import progress</button>
      <p>
        Click "Import progress" to transfer your achievement progress from an old Wonders of the World checklist.
      </p>
    </div>
  </main>

  <footer>
    <small>
      Version <?= bundleVersion ?><br>
      by L1M17LE55
    </small>
  </footer>

  <script>
    function disableButtons(disabled) {
      document.querySelectorAll('button').forEach((button) => {
        button.disabled = disabled
      })
    }

    const updateButton = document.getElementById('update-tracker')
    updateButton.addEventListener('click', () => {
      disableButtons(true)

      google.script.run
        .withSuccessHandler(() => {
          disableButtons(false)
        })
        .withFailureHandler((error) => {
          disableButtons(false)
          console.error(error)
        })
        .invoke('showUpdateModal')
    })

    const importButton = document.getElementById('import-progress')
    importButton.addEventListener('click', () => {
      disableButtons(true)

      google.script.run
        .withSuccessHandler(() => {
          disableButtons(false)
        })
        .withFailureHandler((error) => {
          disableButtons(false)
          console.error(error)
        })
        .invoke('showImportPrompt')
    })
  </script>

  <script>
    const petalContainer = document.getElementById('petal-container')
    const petalCount = 9

    for (let i = 0; i < petalCount; i++) {
      const petal = document.createElement('span')
      petal.className = 'petal'
      petal.style.left = (-15 + Math.random() * 110) + '%'

      const depth = Math.random()
      const scale = (0.55 + depth * 0.6).toFixed(2)
      petal.style.scale = scale
      petal.style.setProperty('--max-opacity', (0.35 + depth * 0.45).toFixed(2))

      if (depth < 0.4) {
        petal.style.filter = 'blur(1px)'
      }

      const fallSpeed = (24 - depth * 6 + Math.random() * 4).toFixed(1) + 's'
      const driftSpeed = (4.5 + Math.random() * 3).toFixed(1) + 's'
      const tumbleSpeed = (4.0 + Math.random() * 3.5).toFixed(1) + 's'
      petal.style.animationDuration = \`\${fallSpeed}, \${driftSpeed}, \${tumbleSpeed}\`

      const fallDelay = (-Math.random() * 24).toFixed(1) + 's'
      const driftDelay = (-Math.random() * 7).toFixed(1) + 's'
      const tumbleDelay = (-Math.random() * 7).toFixed(1) + 's'
      petal.style.animationDelay = \`\${fallDelay}, \${driftDelay}, \${tumbleDelay}\`

      const windDrift = Math.round(45 + depth * 45 + Math.random() * 25) + 'px'
      petal.style.setProperty('--wind-drift', windDrift)

      const r1 = Math.round(65 + Math.random() * 20)
      const r2 = Math.round(15 + Math.random() * 20)
      petal.style.borderRadius = \`\${r1}% \${r2}% \${r1}% \${r2}%\`

      petalContainer.appendChild(petal)
    }
  </script>

</body>

</html>
`;

  // src/html/modal.html
  var modal_default = `<!DOCTYPE html>
<html lang="en">

<head>

  <meta charset="UTF-8">

  <title>Eternity Modal</title>

  <link rel="preconnect" href="https://fonts.googleapis.com">
  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
  <link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=Zen+Kaku+Gothic+New:wght@400;500;700;900&display=swap">

  <style>
    * {
      box-sizing: border-box;
      margin: 0;
      padding: 0;
    }

    html,
    body {
      width: 100%;
      height: 100%;
      overflow: hidden;
    }

    body {
      display: flex;
      flex-direction: column;
      font-family: 'Zen Kaku Gothic New', sans-serif;

      &::before {
        content: "";
        position: absolute;
        inset: 0 0 48px 0;
        z-index: -1;
        border-radius: 16px;
        background:
          url('https://raw.githubusercontent.com/L1M17LE55/eternity/refs/heads/<?= branch ?>/assets/modal-background.webp');
        background-position: center;
        background-size: cover;
        background-repeat: no-repeat;
      }
    }

    header h1 {
      margin: 16px;
      font-size: 16px;
      font-weight: 500;
      letter-spacing: 0.2em;
      text-align: center;
      text-transform: uppercase;
      color: #ffffff;
      text-shadow: 0 0 6px rgba(255, 255, 255, 1);
    }

    main {
      display: flex;
      flex: 1;
      flex-direction: column;
      width: 100%;
      min-height: 0;
      font-size: 13px;
      font-weight: 400;
      line-height: 1.4;
      letter-spacing: 0.08em;
      text-align: center;
      color: rgba(255, 255, 255, 1);
      text-shadow: -2px 2px 4px rgba(0, 0, 0, 1);
    }

    .frosted-glass {
      position: relative;
      isolation: isolate;

      &::before {
        content: "";
        position: absolute;
        inset: 0;
        z-index: -1;
        background: radial-gradient(circle at center,
            rgba(0, 0, 0, 0.3) 0%,
            rgba(0, 0, 0, 0) 100%);
        backdrop-filter: blur(4px);
        mask-image: linear-gradient(to right,
            transparent 0%,
            black 10%,
            black 90%,
            transparent 100%);
      }
    }

    #message {
      width: 82%;
      margin: 0 auto;
      padding: 8px 24px;
      overflow-y: auto;
      scrollbar-width: thin;
      scrollbar-gutter: stable both-edges;
      text-align: center;
      white-space: pre-line;
    }

    [hidden] {
      display: none !important;
    }

    #details {
      display: grid;
      grid-template-columns: minmax(0, 1fr);
      align-content: start;
      flex: 1;
      gap: 8px;
      width: 82%;
      margin: 8px auto 24px;
      overflow-y: auto;
      scrollbar-width: thin;
      scrollbar-gutter: stable both-edges;
      scrollbar-color: rgba(175, 142, 193, 0.3) transparent;
      font-size: 12px;

      &:not(:has(> :not([hidden]))) {
        display: none;
      }

      button,
      >.untransferred-tab:first-of-type {
        grid-row: 1;
        grid-column: 1;
      }

      button {
        position: sticky;
        top: 0px;
        z-index: 2;
        width: 48px;
        justify-self: end;
        margin-right: 24px;
        border: 1px solid rgba(0, 0, 0, 0.3);
        border-radius: 16px;
        background-color: rgba(175, 142, 193, 0.5);
        backdrop-filter: blur(4px);
        font-family: inherit;
        font-size: 10px;
        font-weight: 900;
        letter-spacing: 0.2em;
        text-transform: uppercase;
        color: rgba(0, 0, 0, 0.7);
        text-box: trim-both cap alphabetic;
        cursor: pointer;
        transition: 0.25s ease;

        &:hover {
          background-color: rgba(175, 142, 193, 0.7);
        }

        &:active {
          transform: scale(0.95);
        }
      }

      .untransferred-tab {
        font-size: inherit;
        font-weight: inherit;
        text-transform: uppercase;
      }

      .untransferred-achievements {
        display: grid;
        grid-template-columns: minmax(0, 1fr) 48px;
        gap: 2px 12px;
        padding: 4px 24px;
        text-align: left;

        .name {
          overflow: hidden;
          text-overflow: ellipsis;
          white-space: nowrap;
        }

        .row {
          font-size: 11px;
          color: rgba(255, 255, 255, 0.8);
          text-align: center;
        }
      }

      .region-tabs {
        display: grid;
        justify-content: center;
        padding: 4px 24px;
        font-size: 13px;
        text-align: left;
      }
    }

    footer {
      display: flex;
      justify-content: center;
      align-items: center;
      width: 100%;
      height: 48px;

      #spinner {
        width: 36px;
        height: 36px;
        animation: spin 1.5s linear infinite;
      }

      button {
        width: 80px;
        height: 32px;
        border: 2px solid #af8ec1;
        border-radius: 16px;
        background-color: none;
        font-family: inherit;
        font-size: 15px;
        font-weight: 700;
        letter-spacing: 0.2em;
        text-transform: uppercase;
        color: #af8ec1;
        text-box: trim-both cap alphabetic;
        cursor: pointer;
        transition: 0.25s ease;

        &:hover {
          background-color: #af8ec1;
          color: rgba(255, 255, 255, 1);
          text-shadow:
            0 0 3px #ffffff,
            0 0 6px #ffffff,
            0 0 12px #ffffff;
        }

        &:active {
          background-color: color-mix(in srgb, #af8ec1, black 10%);
          transform: scale(0.95);
        }
      }
    }

    @keyframes spin {
      100% {
        transform: rotate(360deg);
      }
    }
  </style>

  <style>
    .ember-container {
      position: absolute;
      inset: 0 0 48px 0;
      border-radius: 16px;
      overflow: hidden;
      z-index: 0;
      pointer-events: none;

      .ember {
        position: absolute;
        left: var(--x);
        top: var(--y);
        width: 7px;
        height: 7px;
        border-radius: 100%;
        background: #fff3b0;
        box-shadow:
          0 0 6px 2px rgba(255, 170, 40, 0.9),
          0 0 12px 4px rgba(255, 95, 10, 0.6);
        animation: float var(--t) ease-in infinite;
        animation-delay: var(--d);
      }
    }

    @keyframes float {
      0% {
        opacity: 0;
        transform: translate(0, 0) scale(calc(var(--s) * 0.6));
      }

      20% {
        opacity: 1;
      }

      70% {
        opacity: 0.85;
      }

      100% {
        opacity: 0;
        transform: translate(var(--dx), -140px) scale(calc(var(--s) * 0.2));
      }
    }
  </style>

</head>

<body>

  <div id="method-data" data-payload="<?= payload ?>"></div>

  <div class="ember-container">
    <span class="ember" style="--x: 15%; --y: 78%; --d: 0s;    --t: 4.5s; --dx: -18px; --s: 1.25;"></span>
    <span class="ember" style="--x: 20%; --y: 82%; --d: -0.9s; --t: 4.5s; --dx: 14px;  --s: 0.5;"></span>
    <span class="ember" style="--x: 16%; --y: 75%; --d: -1.8s; --t: 4.5s; --dx: -10px; --s: 1.0;"></span>
    <span class="ember" style="--x: 21%; --y: 84%; --d: -2.7s; --t: 4.5s; --dx: 20px;  --s: 0.65;"></span>
    <span class="ember" style="--x: 18%; --y: 73%; --d: -3.6s; --t: 4.5s; --dx: 6px;   --s: 0.45;"></span>

    <span class="ember" style="--x: 84%; --y: 78%; --d: -0.4s;  --t: 4.8s; --dx: 18px;  --s: 1.2;"></span>
    <span class="ember" style="--x: 79%; --y: 82%; --d: -1.36s; --t: 4.8s; --dx: -14px; --s: 0.55;"></span>
    <span class="ember" style="--x: 85%; --y: 75%; --d: -2.32s; --t: 4.8s; --dx: 12px;  --s: 0.95;"></span>
    <span class="ember" style="--x: 80%; --y: 84%; --d: -3.28s; --t: 4.8s; --dx: -18px; --s: 0.45;"></span>
    <span class="ember" style="--x: 82%; --y: 73%; --d: -4.24s; --t: 4.8s; --dx: 8px;   --s: 0.8;"></span>
  </div>

  <header>
    <h1 id="title"></h1>
  </header>

  <main>
    <p id="message" class="frosted-glass"></p>
    <div id="details">
      <button id="copy" hidden>Copy</button>
    </div>
  </main>

  <footer>
    <svg id="spinner" xmlns="http://www.w3.org/2000/svg" viewBox="0 0 314.09 314.09">
      <path fill="#af8ec1" d="M270,217.38l0,0a127.47,127.47,0,0,1-160.49,57.53c.77.05,43.6,2.93,57.78-7.87,0,0-69.5-8.18-68.47-83.46,0,0,8.51,14.64,23.84,14.64s25.89-18.39,25.89-36.45-21.46-41.22-45.65-41.22S38.61,141.08,47.78,221.07A127.39,127.39,0,0,1,80.21,56.12C79.26,57.54,55.83,92.51,58,110c0,0,42-56,106.57-17.28,0,0-17,0-24.65,13.26s2.9,31.62,18.51,40.69,46.43,2.15,58.58-18.76S231.57,62,157.81,29.71h.05A127.36,127.36,0,0,1,283.55,136.58c-.62-1.17-20.39-38.71-36.9-45.1.42.93,28.88,63.79-35.34,102,0,0,8-14.92,0-28s-29.22-12.45-44.61-3-23.9,39.85-11.26,60.47S206.61,267,270,217.38Z"/>
    </svg>
    <button id="ok" hidden>OK</button>
  </footer>

  <script>
    const STATUSES = {
      // Loading
      'updateTracker': {
        title: 'Updating...',
        message: \`This should take less than a minute.\\nPlease don't close this pop-up.\`
      },
      'importProgress': {
        title: 'Importing...',
        message: \`This should take less than a minute.\\nPlease don't close this pop-up.\`
      },
      // Update
      'update:successful': {
        title: 'Your tracker was updated',
        message: 'All your achievements were successfully transferred.'
      },
      'update:successful-with-warnings': {
        title: 'Your tracker was updated',
        message: \`Some achievements couldn't be transferred. \`
          + 'You can copy the list below and check them off in your tracker manually.',
        untransferredAchievements: true
      },
      'update:no-updates-available': {
        title: 'Your tracker is up to date',
        message: \`You're on the latest version. Check back later for new updates.\`
      },
      // Import
      'import:successful': {
        title: 'Your progress was imported',
        message: 'All your achievements were successfully transferred.'
      },
      'import:successful-with-warnings': {
        title: 'Your progress was imported',
        message: \`Some achievements couldn't be transferred. \`
          + 'You can copy the list below and check them off in your tracker manually.',
        untransferredAchievements: true
      },
      'import:no-import-data-available': {
        title: 'No achievements found',
        message: 'Make sure both of your spreadsheets follow the layout:\\n'
          + '- Checkboxes in column A\\n- Achievement names in column B'
      },
      'import:no-valid-tabs-in-current': {
        title: 'No tabs found',
        message: 'Your tracker has no tabs to import progress into. '
          + 'Make sure the tabs in both spreadsheets have these names:',
        regionTabs: true
      },
      'import:no-valid-tabs-in-source': {
        title: 'No tabs found',
        message: 'Your old checklist has no tabs to import progress from. '
          + 'Make sure the tabs in both spreadsheets have these names:',
        regionTabs: true
      }
    }

    const { method, args } = JSON.parse(document.getElementById('method-data').dataset.payload)

    const title = document.getElementById('title')
    const message = document.getElementById('message')
    const details = document.getElementById('details')
    const spinner = document.getElementById('spinner')
    const okButton = document.getElementById('ok')
    const copyButton = document.getElementById('copy')

    title.textContent = STATUSES[method].title
    message.textContent = STATUSES[method].message

    function renderUntransferredAchievements(untransferredAchievements) {
      const tabs = new Map()

      untransferredAchievements.forEach(({ tabName, srcRow, achievement }) => {
        if (!tabs.has(tabName)) {
          tabs.set(tabName, [])
        }

        tabs.get(tabName).push({ achievement, srcRow })
      })

      tabs.forEach((achievements, tab) => {
        const tabHeader = document.createElement('h2')
        tabHeader.className = 'untransferred-tab frosted-glass'
        tabHeader.textContent = tab

        const achievementContainer = document.createElement('div')
        achievementContainer.className = 'untransferred-achievements frosted-glass'

        achievements.forEach(({ achievement, srcRow }) => {
          const nameSpan = document.createElement('span')
          nameSpan.className = 'name'
          nameSpan.textContent = achievement

          const rowSpan = document.createElement('span')
          rowSpan.className = 'row'
          rowSpan.textContent = \`row \${srcRow}\`

          achievementContainer.append(nameSpan, rowSpan)
        })

        details.append(tabHeader, achievementContainer)
      })
    }

    function renderRegionTabs(regionTabs) {
      const tabList = document.createElement('div')
      tabList.className = 'region-tabs frosted-glass'

      regionTabs.forEach((tabName) => {
        tabList.append(tabName)
        tabList.append(document.createElement('br'))
      })

      details.append(tabList)
    }

    okButton.addEventListener('click', () => {
      google.script.host.close()
    })

    copyButton.addEventListener('click', () => {
      const lines = [...details.querySelectorAll('.untransferred-tab, .name')].map((el) => {
        if (el.classList.contains('untransferred-tab')) {
          return el.textContent
        }

        const row = el.nextElementSibling.textContent
        return \`\${el.textContent} (\${row})\`
      })

      navigator.clipboard.writeText(lines.join('\\n'))
    })

    google.script.run
      .withSuccessHandler((result) => {
        const statusKey = \`\${result.op}:\${result.status}\`
        const status = STATUSES[statusKey]

        title.textContent = status.title
        message.textContent = status.message

        if (status.untransferredAchievements) {
          renderUntransferredAchievements(result.untransferredAchievements)
          copyButton.hidden = false
        }

        if (status.regionTabs) {
          renderRegionTabs(result.regionTabs)
        }

        spinner.setAttribute('hidden', '')
        okButton.hidden = false
      })
      .withFailureHandler((error) => {
        title.textContent = 'Something went wrong :('
        message.textContent = error.message

        spinner.setAttribute('hidden', '')
        okButton.hidden = false
      })
      .invoke(method, ...args)
  </script>

</body>

</html>
`;

  // src/ui.js
  var { TEMPLATE_TRACKER_ID: TEMPLATE_TRACKER_ID2, HUB_NAME: HUB_NAME2, VERSION_CELL } = config_default;
  var getBranch = () => PropertiesService.getScriptProperties().getProperty("BRANCH") || "main";
  var getTemplateVersion = () => SpreadsheetApp.openById(TEMPLATE_TRACKER_ID2).getSheetByName(HUB_NAME2).getRange(VERSION_CELL).getDisplayValue();
  function showSidebar() {
    const template = HtmlService.createTemplate(sidebar_default);
    template.branch = getBranch();
    template.bundleVersion = metadata_default.bundleVersion;
    template.templateVersion = getTemplateVersion();
    const html = template.evaluate().setTitle("\u200B");
    SpreadsheetApp.getUi().showSidebar(html);
  }
  function showModal(method, ...args) {
    const template = HtmlService.createTemplate(modal_default);
    template.branch = getBranch();
    template.payload = JSON.stringify({ method, args });
    const html = template.evaluate().setWidth(600).setHeight(350);
    SpreadsheetApp.getUi().showModalDialog(html, "\u200B");
  }
  function showImportPrompt() {
    const ui = SpreadsheetApp.getUi();
    while (true) {
      const response = ui.prompt(
        "Import progress",
        "Paste a link to your old Wonders of the World checklist:",
        ui.ButtonSet.OK_CANCEL
      );
      if (response.getSelectedButton() !== ui.Button.OK) {
        return;
      }
      const checklistId = response.getResponseText().match(/\/d\/([^/]+)\//)?.[1];
      if (!checklistId) {
        ui.alert(
          `Couldn't recognize link :(`,
          "Please paste a link to Google Sheets.\n\nExample:\nhttps://docs.google.com/spreadsheets/d/[ID]/edit?usp=sharing",
          ui.ButtonSet.OK
        );
        continue;
      }
      if (checklistId === TEMPLATE_TRACKER_ID2) {
        ui.alert(
          "Wrong link :(",
          "You pasted a link to the template tracker\nPlease paste a link to your old checklist.",
          ui.ButtonSet.OK
        );
        continue;
      }
      if (checklistId === SpreadsheetApp.getActiveSpreadsheet().getId()) {
        ui.alert(
          "Wrong link :(",
          "You pasted a link to your current tracker.\nPlease paste a link to your old checklist.",
          ui.ButtonSet.OK
        );
        continue;
      }
      try {
        SpreadsheetApp.openById(checklistId);
      } catch (error) {
        ui.alert(error.message);
        continue;
      }
      return showModal("importProgress", checklistId);
    }
  }
  return __toCommonJS(app_exports);
})();
return App;
