import metadata from './metadata.json'
import sidebar from './html/sidebar.html'
import modal from './html/modal.html'
import config from './config.json'

const { TEMPLATE_TRACKER_ID, HUB_NAME, VERSION_CELL } = config

const getBranch = () => PropertiesService.getScriptProperties().getProperty('BRANCH') || 'main'
const getTemplateVersion = () => SpreadsheetApp.openById(TEMPLATE_TRACKER_ID).getSheetByName(HUB_NAME).getRange(VERSION_CELL).getDisplayValue()

export function showSidebar() {
  const template = HtmlService.createTemplate(sidebar)
  template.branch = getBranch()
  template.bundleVersion = metadata.bundleVersion
  template.templateVersion = getTemplateVersion()

  const html = template.evaluate().setTitle('\u200B')
  SpreadsheetApp.getUi().showSidebar(html)
}

export function showModal(method, ...args) {
  const template = HtmlService.createTemplate(modal)
  template.branch = getBranch()
  template.payload = JSON.stringify({ method, args })

  const html = template.evaluate()
    .setWidth(600)
    .setHeight(350)
  SpreadsheetApp.getUi().showModalDialog(html, '\u200B')
}

export function showImportPrompt() {
  const ui = SpreadsheetApp.getUi()

  while (true) {
    const response = ui.prompt(
      'Import progress',
      'Paste a link to your old Wonders of the World checklist:',
      ui.ButtonSet.OK_CANCEL
    )

    if (response.getSelectedButton() !== ui.Button.OK) {
      return
    }

    const checklistId = response.getResponseText().match(/\/d\/([^/]+)\//)?.[1]
    if (!checklistId) {
      ui.alert(
        `Couldn't recognize link :(`,
        'Please paste a link to Google Sheets.\n\n'
        + 'Example:\n'
        + 'https://docs.google.com/spreadsheets/d/[ID]/edit?usp=sharing',
        ui.ButtonSet.OK
      )
      continue
    }

    if (checklistId === TEMPLATE_TRACKER_ID) {
      ui.alert(
        'Wrong link :(',
        'You pasted a link to the template tracker\n'
        + 'Please paste a link to your old checklist.',
        ui.ButtonSet.OK
      )
      continue
    }

    if (checklistId === SpreadsheetApp.getActiveSpreadsheet().getId()) {
      ui.alert(
        'Wrong link :(',
        'You pasted a link to your current tracker.\n'
        + 'Please paste a link to your old checklist.',
        ui.ButtonSet.OK
      )
      continue
    }

    try {
      SpreadsheetApp.openById(checklistId)
    } catch (error) {
      ui.alert(error.message)
      continue
    }

    return showModal('importProgress', checklistId)
  }
}
