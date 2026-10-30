const NEXUS_VERSION = '1.0.0-beta.1'

const CACHE_KEY = 'APP_BUNDLE'
const CACHE_TTL = 21600

const cache = () => CacheService.getScriptCache()
const props = () => PropertiesService.getScriptProperties()

let appInstance

const app = () => {
  if (!appInstance) {
    appInstance = new Function(getBundle_())()
  }
  return appInstance
}

function bootstrapApp() {
  clearAppCache_()
  app().ui.showSidebar()
}

function clearAppCache_() {
  if (props().getProperty('NEXUS_PURGED') === 'true') {
    cache().remove(CACHE_KEY)
    props().deleteProperty('NEXUS_PURGED')
  }
}

function getBundle_() {
  const cachedBundle = cache().get(CACHE_KEY)
  if (cachedBundle) {
    return cachedBundle
  }

  const fetchedBundle = fetchBundle_()
  cache().put(CACHE_KEY, fetchedBundle, CACHE_TTL)
  compareNexusVersions_(fetchedBundle)
  return fetchedBundle
}

function fetchBundle_() {
  const branch = props().getProperty('BRANCH') || 'main'
  const token = branch === 'main' ? null : props().getProperty('TOKEN')

  const url = token
    ? `https://api.github.com/repos/L1M17LE55/eternity/contents/dist/app.bundle.js?ref=${branch}`
    : `https://raw.githubusercontent.com/L1M17LE55/eternity/refs/heads/${branch}/dist/app.bundle.js`
  const options = { muteHttpExceptions: true }

  if (token) {
    options.headers = {
      'Authorization': `Bearer ${token}`,
      'Accept': 'application/vnd.github.raw+json',
      'X-GitHub-Api-Version': '2026-03-10'
    }
  }

  const response = UrlFetchApp.fetch(url, options)
  const statusCode = response.getResponseCode()

  if (statusCode === 404) {
    purgeNexusAndUpdate_()
    throw new Error('BUNDLE_NOT_FOUND')
  }

  if (statusCode !== 200) {
    const ui = SpreadsheetApp.getUi()
    ui.alert(
      'Something went wrong :(',
      'Please try again',
      ui.ButtonSet.OK
    )
    throw new Error(`HTTP_STATUS_${statusCode}`)
  }

  return response.getContentText()
}

function compareNexusVersions_(bundle) {
  const bundleNexusVersion = getMetadata_(bundle).nexusVersion
  if (NEXUS_VERSION !== bundleNexusVersion) {
    purgeNexusAndUpdate_()
    throw new Error('NEXUS_UPDATE_REQUIRED')
  }
}

function getMetadata_(bundle) {
  const metadata = bundle.match(/\/\* APP_METADATA\s*([\s\S]*?)\s*\*\//)
  if (!metadata) {
    purgeNexusAndUpdate_()
    throw new Error('METADATA_NOT_FOUND')
  }

  return JSON.parse(metadata[1])
}

function purgeNexusAndUpdate_() {
  props().deleteProperty('NEXUS')
  cache().remove('NEXUS')
  const ui = SpreadsheetApp.getUi()
  ui.alert(
    'Eternity app updated',
    'Please reopen the app',
    ui.ButtonSet.OK
  )
}

function showUpdateModal() {
  return app().ui.showModal('updateTracker')
}

function updateTracker() {
  return app().engine.updateTracker()
}

function showImportPrompt() {
  return app().ui.showImportPrompt()
}

function importProgress(checklistId) {
  return app().engine.importProgress(checklistId)
}

return {
  bootstrapApp,
  showUpdateModal,
  updateTracker,
  showImportPrompt,
  importProgress
}
