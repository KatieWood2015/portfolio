/**
 * ============================================================
 * RESUME TAILOR — Reusable Google Apps Script
 * ============================================================
 * 
 * SETUP (first time only):
 * 1. Go to https://script.google.com → New Project
 * 2. Left sidebar → Services (+) → add "Google Docs API" → Add
 * 3. Paste this entire script
 * 4. Click Run → tailorResume → Authorize when prompted
 *
 * For each new job: Claude gives you a new CONFIG block.
 * Paste it over the old one, run again.
 * ============================================================
 */

// ╔══════════════════════════════════════════════════════════════╗
// ║  CONFIG — Replace this section for each new job posting     ║
// ╚══════════════════════════════════════════════════════════════╝

var CONFIG = {

  docName: "Acme Corp - Product Growth Resume",

  wordSwaps: [
    { find: "tiger team", replace: "cross-functional team" },
    { find: "scoped problem area", replace: "scoped problem space" },
  ],

  bulletsToDelete: [
    "Full text of a bullet that isn't relevant to this role",
  ],

  bulletReorders: [
    { marker: "Start of the bullet to move", moveAfterMarker: "Start of the bullet it should follow" }
  ],

  removePortfolio: false,

};

// ╔══════════════════════════════════════════════════════════════╗
// ║  ENGINE — Don't edit below this line                        ║
// ╚══════════════════════════════════════════════════════════════╝

var SOURCE_DOC_ID = "YOUR_MASTER_RESUME_DOC_ID";

function tailorResume() {
  var sourceFile = DriveApp.getFileById(SOURCE_DOC_ID);
  var copy = sourceFile.makeCopy(CONFIG.docName);
  var docId = copy.getId();
  Logger.log("Created: " + copy.getUrl());
  
  // Step 1: Word swaps via Docs API
  if (CONFIG.wordSwaps && CONFIG.wordSwaps.length > 0) {
    var swapReqs = CONFIG.wordSwaps.map(function(s) {
      return { replaceAllText: { containsText: { text: s.find, matchCase: true }, replaceText: s.replace } };
    });
    Docs.Documents.batchUpdate({ requests: swapReqs }, docId);
    Logger.log("Word swaps: " + CONFIG.wordSwaps.length + " applied");
  }
  
  // Step 2: Delete bullets via DocumentApp
  if (CONFIG.bulletsToDelete && CONFIG.bulletsToDelete.length > 0) {
    deleteBullets_(docId, CONFIG.bulletsToDelete);
  }
  
  // Step 3: Reorder bullets via DocumentApp
  if (CONFIG.bulletReorders && CONFIG.bulletReorders.length > 0) {
    reorderBullets_(docId, CONFIG.bulletReorders);
  }
  
  // Step 4: Remove portfolio via Docs API
  if (CONFIG.removePortfolio) {
    removePortfolio_(docId);
  }
  
  // Step 5: Verify everything worked
  Logger.log("");
  Logger.log("=== VERIFICATION ===");
  verify_(docId);
  
  Logger.log("");
  Logger.log("=== DONE ===");
  Logger.log("Open: " + copy.getUrl());
  Logger.log("Delete any flagged orphan lines, then File > Download > PDF");
}

function deleteBullets_(docId, fullTexts) {
  var doc = DocumentApp.openById(docId);
  var body = doc.getBody();
  var deleted = 0;
  
  for (var i = 0; i < fullTexts.length; i++) {
    var searchResult = body.findText(escapeRegex_(fullTexts[i]));
    if (searchResult) {
      var element = searchResult.getElement();
      var para = element;
      while (para && para.getType() !== DocumentApp.ElementType.PARAGRAPH && 
             para.getType() !== DocumentApp.ElementType.LIST_ITEM) {
        para = para.getParent();
      }
      if (para) {
        var parent = para.getParent();
        if (parent) {
          parent.removeChild(para);
          deleted++;
          Logger.log("  Deleted: " + fullTexts[i].substring(0, 60) + "...");
        }
      }
    } else {
      Logger.log("  NOT FOUND: " + fullTexts[i].substring(0, 60) + "...");
    }
  }
  
  doc.saveAndClose();
  Logger.log("Deleted " + deleted + " paragraphs");
}

function reorderBullets_(docId, reorders) {
  var doc = DocumentApp.openById(docId);
  var body = doc.getBody();
  
  for (var i = 0; i < reorders.length; i++) {
    var r = reorders[i];
    
    var moveResult = body.findText(escapeRegex_(r.marker));
    if (!moveResult) {
      Logger.log("  Reorder: could not find '" + r.marker.substring(0, 40) + "'");
      continue;
    }
    var movePara = moveResult.getElement();
    while (movePara && movePara.getType() !== DocumentApp.ElementType.PARAGRAPH && 
           movePara.getType() !== DocumentApp.ElementType.LIST_ITEM) {
      movePara = movePara.getParent();
    }
    
    var afterResult = body.findText(escapeRegex_(r.moveAfterMarker));
    if (!afterResult) {
      Logger.log("  Reorder: could not find target '" + r.moveAfterMarker.substring(0, 40) + "'");
      continue;
    }
    var afterPara = afterResult.getElement();
    while (afterPara && afterPara.getType() !== DocumentApp.ElementType.PARAGRAPH && 
           afterPara.getType() !== DocumentApp.ElementType.LIST_ITEM) {
      afterPara = afterPara.getParent();
    }
    
    if (movePara && afterPara) {
      var moveText = movePara.asText().getText();
      var parent = movePara.getParent();
      
      var moveIndex = -1;
      var afterIndex = -1;
      for (var j = 0; j < parent.getNumChildren(); j++) {
        var childText = parent.getChild(j).asText().getText();
        if (childText.indexOf(r.marker) !== -1) moveIndex = j;
        if (childText.indexOf(r.moveAfterMarker) !== -1) afterIndex = j;
      }
      
      if (afterIndex !== -1 && moveIndex !== -1 && moveIndex !== afterIndex + 1) {
        var moveAttrs = movePara.asText().getAttributes(0);
        
        parent.removeChild(parent.getChild(moveIndex));
        
        afterIndex = -1;
        for (var j = 0; j < parent.getNumChildren(); j++) {
          if (parent.getChild(j).asText().getText().indexOf(r.moveAfterMarker) !== -1) {
            afterIndex = j;
            break;
          }
        }
        
        var insertIndex = afterIndex + 1;
        var newPara = parent.insertListItem(insertIndex, moveText);
        
        var siblingBullet = parent.getChild(afterIndex);
        if (siblingBullet.getType() === DocumentApp.ElementType.LIST_ITEM) {
          var siblingListItem = siblingBullet.asListItem();
          newPara.setGlyphType(siblingListItem.getGlyphType());
          newPara.setNestingLevel(siblingListItem.getNestingLevel());
          newPara.setListId(siblingListItem);
        }
        
        if (moveAttrs) {
          newPara.asText().setAttributes(moveAttrs);
        }
        
        Logger.log("  Moved '" + r.marker.substring(0, 40) + "...' after '" + r.moveAfterMarker.substring(0, 40) + "...'");
      }
    }
  }
  
  doc.saveAndClose();
  Logger.log("Reorder complete");
}

function removePortfolio_(docId) {
  Docs.Documents.batchUpdate({ requests: [
    {
      replaceAllText: {
        containsText: { text: "SQL, Python, R, Snowflake, Databricks, Tableau, Salesforce              |               ", matchCase: true },
        replaceText: "SQL, Python, R, Snowflake, Databricks, Tableau, Salesforce"
      }
    },
    {
      replaceAllText: {
        containsText: { text: "Portfolio:", matchCase: true },
        replaceText: ""
      }
    },
    {
      replaceAllText: {
        containsText: { text: " katiewood.netlify.app", matchCase: false },
        replaceText: ""
      }
    }
  ]}, docId);
  Logger.log("Portfolio removed");
}

/**
 * Verification: reads the final doc and checks that all changes landed correctly.
 */
function verify_(docId) {
  var doc = DocumentApp.openById(docId);
  var body = doc.getBody();
  var fullText = body.getText();
  var issues = [];
  
  // Check deleted bullets are gone
  if (CONFIG.bulletsToDelete) {
    for (var i = 0; i < CONFIG.bulletsToDelete.length; i++) {
      var bullet = CONFIG.bulletsToDelete[i];
      // Check for the first 40 chars (enough to be unique)
      var check = bullet.substring(0, 40);
      if (fullText.indexOf(check) !== -1) {
        issues.push("STILL PRESENT: " + check + "...");
      }
    }
  }
  
  // Check word swaps landed (old text should be gone, new text should be present)
  if (CONFIG.wordSwaps) {
    for (var i = 0; i < CONFIG.wordSwaps.length; i++) {
      var swap = CONFIG.wordSwaps[i];
      if (fullText.indexOf(swap.find) !== -1) {
        issues.push("SWAP NOT APPLIED: \"" + swap.find + "\" still present");
      }
      if (fullText.indexOf(swap.replace) === -1) {
        issues.push("SWAP MISSING: \"" + swap.replace + "\" not found");
      }
    }
  }
  
  // Check reorder landed
  if (CONFIG.bulletReorders) {
    for (var i = 0; i < CONFIG.bulletReorders.length; i++) {
      var r = CONFIG.bulletReorders[i];
      var markerPos = fullText.indexOf(r.marker);
      var afterPos = fullText.indexOf(r.moveAfterMarker);
      if (markerPos === -1) {
        issues.push("REORDER: moved bullet not found: " + r.marker.substring(0, 40) + "...");
      } else if (afterPos === -1) {
        issues.push("REORDER: target bullet not found: " + r.moveAfterMarker.substring(0, 40) + "...");
      } else if (markerPos < afterPos) {
        issues.push("REORDER: \"" + r.marker.substring(0, 30) + "...\" appears BEFORE \"" + r.moveAfterMarker.substring(0, 30) + "...\" — should be after");
      }
    }
  }
  
  // Check portfolio removed
  if (CONFIG.removePortfolio) {
    if (fullText.indexOf("katiewood.netlify.app") !== -1) {
      issues.push("PORTFOLIO: link still present");
    }
    if (fullText.indexOf("Portfolio:") !== -1) {
      issues.push("PORTFOLIO: 'Portfolio:' text still present");
    }
  }
  
  // Report
  if (issues.length === 0) {
    Logger.log("✓ All changes verified successfully!");
  } else {
    Logger.log("⚠ Found " + issues.length + " issue(s):");
    for (var i = 0; i < issues.length; i++) {
      Logger.log("  • " + issues[i]);
    }
  }
  
  doc.saveAndClose();
}

function escapeRegex_(str) {
  return str.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}
