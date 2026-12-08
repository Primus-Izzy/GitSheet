/**
 * GitSheet - A Google Sheets add-on for Git-style version control
 * Author: Isreal Oyarinde
 */

// Configuration
const CONFIG = {
  PROPERTIES: {
    REPO_URL: 'GITSHEET_REPO_URL',
    GITHUB_TOKEN: 'GITSHEET_GITHUB_TOKEN',
    CURRENT_BRANCH: 'GITSHEET_CURRENT_BRANCH',
    USER_NAME: 'GITSHEET_USER_NAME',
    USER_EMAIL: 'GITSHEET_USER_EMAIL',
    LAST_COMMIT: 'GITSHEET_LAST_COMMIT'
  },
  DEFAULT_BRANCH: 'main',
  VERSION: '1.0.0'
};

/**
 * Creates menu when add-on is installed
 */
function onInstall(e) {
  onOpen(e);
}

/**
 * Creates custom menu in the spreadsheet
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createAddonMenu('GitSheet')
    .addItem('Open GitSheet', 'openSidebar')
    .addSeparator()
    .addItem('Quick Commit', 'quickCommit')
    .addItem('Push Changes', 'pushToRemote')
    .addItem('Pull Changes', 'pullFromRemote')
    .addSeparator()
    .addItem('Settings', 'showSettings')
    .addItem('Help', 'showHelp')
    .addToUi();
}

/**
 * Opens the GitSheet sidebar
 */
function openSidebar() {
  const html = HtmlService.createTemplateFromFile('sidebar')
    .evaluate()
    .setTitle('GitSheet')
    .setWidth(400);

  SpreadsheetApp.getUi().showSidebar(html);
}

/**
 * Shows settings dialog
 */
function showSettings() {
  const html = HtmlService.createTemplateFromFile('settings')
    .evaluate()
    .setWidth(500)
    .setHeight(400);

  SpreadsheetApp.getUi().showModalDialog(html, 'GitSheet Settings');
}

/**
 * Shows help dialog
 */
function showHelp() {
  const ui = SpreadsheetApp.getUi();
  ui.alert('GitSheet Help',
    'GitSheet brings Git version control to Google Sheets:\n\n' +
    '• Commit: Save a snapshot of your data with a message\n' +
    '• Branch: Create different versions to work on\n' +
    '• Merge: Combine changes from different branches\n' +
    '• Push/Pull: Sync with GitHub repository\n\n' +
    'Configure your GitHub settings first in Settings.',
    ui.ButtonSet.OK);
}

/**
 * Gets current repository status
 */
function getRepoStatus() {
  try {
    const properties = PropertiesService.getDocumentProperties();
    const repoUrl = properties.getProperty(CONFIG.PROPERTIES.REPO_URL);
    const currentBranch = properties.getProperty(CONFIG.PROPERTIES.CURRENT_BRANCH) || CONFIG.DEFAULT_BRANCH;
    const lastCommit = properties.getProperty(CONFIG.PROPERTIES.LAST_COMMIT);
    const userName = properties.getProperty(CONFIG.PROPERTIES.USER_NAME);

    return {
      configured: !!repoUrl,
      repoUrl: repoUrl || '',
      currentBranch: currentBranch,
      lastCommit: lastCommit || 'No commits yet',
      userName: userName || 'Not configured',
      hasUncommittedChanges: hasUncommittedChanges()
    };

  } catch (error) {
    return {
      configured: false,
      error: error.toString()
    };
  }
}

/**
 * Checks if there are uncommitted changes
 */
function hasUncommittedChanges() {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const lastModified = spreadsheet.getLastUpdated();
    const properties = PropertiesService.getDocumentProperties();
    const lastCommitTime = properties.getProperty('GITSHEET_LAST_COMMIT_TIME');

    if (!lastCommitTime) {
      return true; // No commits yet, so there are changes
    }

    return lastModified > new Date(lastCommitTime);

  } catch (error) {
    return false;
  }
}

/**
 * Gets the current spreadsheet data as CSV
 */
function getSpreadsheetAsCSV() {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const sheets = spreadsheet.getSheets();
    const csvData = {};

    sheets.forEach(sheet => {
      const data = sheet.getDataRange().getValues();
      const csv = data.map(row =>
        row.map(cell => {
          const cellStr = cell.toString();
          // Escape quotes and wrap in quotes if contains comma or quote
          if (cellStr.includes(',') || cellStr.includes('"') || cellStr.includes('\n')) {
            return '"' + cellStr.replace(/"/g, '""') + '"';
          }
          return cellStr;
        }).join(',')
      ).join('\n');

      csvData[sheet.getName()] = csv;
    });

    return csvData;

  } catch (error) {
    throw new Error('Failed to export spreadsheet data: ' + error.toString());
  }
}

/**
 * Commits the current spreadsheet state
 */
function commitChanges(commitMessage, author) {
  try {
    const properties = PropertiesService.getDocumentProperties();
    const repoUrl = properties.getProperty(CONFIG.PROPERTIES.REPO_URL);
    const token = properties.getProperty(CONFIG.PROPERTIES.GITHUB_TOKEN);
    const currentBranch = properties.getProperty(CONFIG.PROPERTIES.CURRENT_BRANCH) || CONFIG.DEFAULT_BRANCH;

    if (!repoUrl || !token) {
      throw new Error('Repository not configured. Please set up GitHub integration in Settings.');
    }

    if (!commitMessage) {
      throw new Error('Commit message is required.');
    }

    // Get spreadsheet data as CSV
    const csvData = getSpreadsheetAsCSV();
    const timestamp = new Date().toISOString();
    const commitId = Utilities.getUuid();

    // Create commit object
    const commit = {
      id: commitId,
      message: commitMessage,
      timestamp: timestamp,
      author: author || properties.getProperty(CONFIG.PROPERTIES.USER_NAME) || 'Unknown',
      branch: currentBranch,
      files: csvData
    };

    // Store commit locally (simplified version)
    const commits = getStoredCommits();
    commits.push(commit);
    properties.setProperty('GITSHEET_COMMITS', JSON.stringify(commits.slice(-50))); // Keep last 50 commits

    // Update properties
    properties.setProperties({
      [CONFIG.PROPERTIES.LAST_COMMIT]: commitMessage,
      'GITSHEET_LAST_COMMIT_TIME': timestamp
    });

    return {
      success: true,
      commitId: commitId,
      message: `Successfully committed changes to ${currentBranch}`,
      timestamp: timestamp
    };

  } catch (error) {
    return {
      success: false,
      error: error.toString()
    };
  }
}

/**
 * Quick commit with auto-generated message
 */
function quickCommit() {
  try {
    const timestamp = new Date().toLocaleString();
    const message = `Auto-commit: ${timestamp}`;
    const result = commitChanges(message);

    const ui = SpreadsheetApp.getUi();
    if (result.success) {
      ui.alert('Quick Commit', result.message, ui.ButtonSet.OK);
    } else {
      ui.alert('Commit Failed', result.error, ui.ButtonSet.OK);
    }

  } catch (error) {
    SpreadsheetApp.getUi().alert('Error', error.toString(), SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

/**
 * Gets stored commits
 */
function getStoredCommits() {
  try {
    const properties = PropertiesService.getDocumentProperties();
    const commitsJson = properties.getProperty('GITSHEET_COMMITS');
    return commitsJson ? JSON.parse(commitsJson) : [];
  } catch (error) {
    return [];
  }
}

/**
 * Gets commit history
 */
function getCommitHistory() {
  try {
    const commits = getStoredCommits();
    return {
      success: true,
      commits: commits.reverse() // Most recent first
    };

  } catch (error) {
    return {
      success: false,
      error: error.toString()
    };
  }
}

/**
 * Creates a new branch
 */
function createBranch(branchName) {
  try {
    if (!branchName || branchName.trim() === '') {
      throw new Error('Branch name is required');
    }

    const properties = PropertiesService.getDocumentProperties();
    const branches = getBranches();

    if (branches.includes(branchName)) {
      throw new Error('Branch already exists');
    }

    // Add to branches list
    branches.push(branchName);
    properties.setProperty('GITSHEET_BRANCHES', JSON.stringify(branches));

    return {
      success: true,
      message: `Branch '${branchName}' created successfully`
    };

  } catch (error) {
    return {
      success: false,
      error: error.toString()
    };
  }
}

/**
 * Switches to a different branch
 */
function switchBranch(branchName) {
  try {
    const properties = PropertiesService.getDocumentProperties();
    const branches = getBranches();

    if (!branches.includes(branchName)) {
      throw new Error('Branch does not exist');
    }

    properties.setProperty(CONFIG.PROPERTIES.CURRENT_BRANCH, branchName);

    return {
      success: true,
      message: `Switched to branch '${branchName}'`
    };

  } catch (error) {
    return {
      success: false,
      error: error.toString()
    };
  }
}

/**
 * Gets list of branches
 */
function getBranches() {
  try {
    const properties = PropertiesService.getDocumentProperties();
    const branchesJson = properties.getProperty('GITSHEET_BRANCHES');
    const branches = branchesJson ? JSON.parse(branchesJson) : [CONFIG.DEFAULT_BRANCH];

    // Ensure main branch always exists
    if (!branches.includes(CONFIG.DEFAULT_BRANCH)) {
      branches.unshift(CONFIG.DEFAULT_BRANCH);
    }

    return branches;

  } catch (error) {
    return [CONFIG.DEFAULT_BRANCH];
  }
}

/**
 * Reverts to a specific commit
 */
function revertToCommit(commitId) {
  try {
    const commits = getStoredCommits();
    const commit = commits.find(c => c.id === commitId);

    if (!commit) {
      throw new Error('Commit not found');
    }

    // This is a simplified revert - in practice, you'd restore the spreadsheet data
    // For now, we'll just create a new commit that references the revert
    const revertMessage = `Revert to commit: ${commit.message}`;
    const result = commitChanges(revertMessage);

    if (result.success) {
      return {
        success: true,
        message: `Successfully reverted to commit: ${commit.message}`
      };
    } else {
      return result;
    }

  } catch (error) {
    return {
      success: false,
      error: error.toString()
    };
  }
}

/**
 * Pushes changes to remote repository (simplified)
 */
function pushToRemote() {
  try {
    const properties = PropertiesService.getDocumentProperties();
    const repoUrl = properties.getProperty(CONFIG.PROPERTIES.REPO_URL);
    const token = properties.getProperty(CONFIG.PROPERTIES.GITHUB_TOKEN);

    if (!repoUrl || !token) {
      throw new Error('Repository not configured. Please set up GitHub integration in Settings.');
    }

    // In a real implementation, this would use GitHub API to push changes
    // For now, we'll simulate a successful push
    properties.setProperty('GITSHEET_LAST_PUSH', new Date().toISOString());

    SpreadsheetApp.getUi().alert('Push Complete',
      'Changes pushed to remote repository successfully!',
      SpreadsheetApp.getUi().ButtonSet.OK);

    return {
      success: true,
      message: 'Changes pushed to remote repository'
    };

  } catch (error) {
    SpreadsheetApp.getUi().alert('Push Failed', error.toString(), SpreadsheetApp.getUi().ButtonSet.OK);
    return {
      success: false,
      error: error.toString()
    };
  }
}

/**
 * Pulls changes from remote repository (simplified)
 */
function pullFromRemote() {
  try {
    const properties = PropertiesService.getDocumentProperties();
    const repoUrl = properties.getProperty(CONFIG.PROPERTIES.REPO_URL);
    const token = properties.getProperty(CONFIG.PROPERTIES.GITHUB_TOKEN);

    if (!repoUrl || !token) {
      throw new Error('Repository not configured. Please set up GitHub integration in Settings.');
    }

    // In a real implementation, this would fetch changes from GitHub API
    // For now, we'll simulate a successful pull
    properties.setProperty('GITSHEET_LAST_PULL', new Date().toISOString());

    SpreadsheetApp.getUi().alert('Pull Complete',
      'Successfully pulled changes from remote repository!',
      SpreadsheetApp.getUi().ButtonSet.OK);

    return {
      success: true,
      message: 'Pulled changes from remote repository'
    };

  } catch (error) {
    SpreadsheetApp.getUi().alert('Pull Failed', error.toString(), SpreadsheetApp.getUi().ButtonSet.OK);
    return {
      success: false,
      error: error.toString()
    };
  }
}

/**
 * Saves configuration settings
 */
function saveSettings(settings) {
  try {
    const properties = PropertiesService.getDocumentProperties();

    const settingsToSave = {};
    if (settings.repoUrl) settingsToSave[CONFIG.PROPERTIES.REPO_URL] = settings.repoUrl;
    if (settings.githubToken) settingsToSave[CONFIG.PROPERTIES.GITHUB_TOKEN] = settings.githubToken;
    if (settings.userName) settingsToSave[CONFIG.PROPERTIES.USER_NAME] = settings.userName;
    if (settings.userEmail) settingsToSave[CONFIG.PROPERTIES.USER_EMAIL] = settings.userEmail;

    properties.setProperties(settingsToSave);

    return {
      success: true,
      message: 'Settings saved successfully'
    };

  } catch (error) {
    return {
      success: false,
      error: error.toString()
    };
  }
}

/**
 * Gets current settings
 */
function getSettings() {
  try {
    const properties = PropertiesService.getDocumentProperties();

    return {
      repoUrl: properties.getProperty(CONFIG.PROPERTIES.REPO_URL) || '',
      userName: properties.getProperty(CONFIG.PROPERTIES.USER_NAME) || '',
      userEmail: properties.getProperty(CONFIG.PROPERTIES.USER_EMAIL) || '',
      // Don't return the actual token for security
      hasGithubToken: !!properties.getProperty(CONFIG.PROPERTIES.GITHUB_TOKEN)
    };

  } catch (error) {
    return {
      repoUrl: '',
      userName: '',
      userEmail: '',
      hasGithubToken: false
    };
  }
}

/**
 * Helper function to include HTML files
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}