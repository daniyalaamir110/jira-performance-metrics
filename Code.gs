const JIRA_EMAIL = "<JIRA_EMAIL>";
const JIRA_API_TOKEN = "<JIRA_API_TOKEN>";
const JIRA_DOMAIN = "<JIRA_DOMAIN>";
const JIRA_ENDPOINT = "/rest/api/3/search/jql";
const JIRA_EXPANSION = "&expand=changelog&fields=summary,priority,issuetype,status,assignee,reporter,created,comment,customfield_10151";
const PROJECT = "<PROJECT>";
const BASE_JQL = `project=${PROJECT}`;

const prepareApiEndpoint = jql => `${JIRA_DOMAIN}${JIRA_ENDPOINT}?jql=${encodeURIComponent(jql)}${JIRA_EXPANSION}`;

function weekdaysBetween(startDate, endDate) {
  let start = new Date(startDate);
  let end = new Date(endDate);

  if (start > end) [start, end] = [end, start];

  let totalHours = 0;
  let current = new Date(start);

  while (current < end) {
    const day = current.getDay(); // 0=Sun, 6=Sat
    if (day !== 0 && day !== 6) {
      totalHours++;
    }
    current.setHours(current.getHours() + 1);
  }

  return totalHours / 24; // convert hours back to days (float)
}

const fetchAllJiraIssues = (jql, maxResults = 100) => {
  const urlBase = prepareApiEndpoint(jql); // uses your existing helper
  const allIssues = [];
  let nextPageToken = null;

  while (true) {
    let url = `${urlBase}&maxResults=${maxResults}`;
    if (nextPageToken) {
      url += `&nextPageToken=${nextPageToken}`;
    }
    const response = UrlFetchApp.fetch(url, {
      method: "get", muteHttpExceptions: true,
      headers: {
        Authorization: `Basic ${Utilities.base64Encode(`${JIRA_EMAIL}:${JIRA_API_TOKEN}`)}`,
        Accept: "application/json",
      },
    });

    if (response.getResponseCode() !== 200) {
      throw new Error(`Jira API error: ${response.getContentText()}`);
    }

    const data = JSON.parse(response.getContentText());
    allIssues.push(...data.issues);

    if (data.isLast) {
      break;
    } else {
      nextPageToken = data.nextPageToken;
    }
  };

  return allIssues;
}

const Status = {
  TODO: "Todo",
  IN_PROGRESS: "In Progress",
  CODE_REVIEW: "Code review",
  READY_FOR_QA: "Ready FOR QA",
  IN_QA: "In QA",
  READY_FOR_PROD: "READY FOR PROD",
  IN_QA_PROD: "In QA (Prod)",
  DONE: "Done",
}

const STATUS_ORDER = [Status.TODO, Status.IN_PROGRESS, Status.CODE_REVIEW, Status.READY_FOR_QA, 
                      Status.IN_QA, Status.READY_FOR_PROD, Status.IN_QA_PROD, Status.DONE];

const toDays = ms => ms / (1000 * 60 * 60 * 24);

async function getDetailedJiraIssues() {
  var jql = "created >= 2025-04-01 AND created < 2025-10-01 AND (labels = EMPTY OR labels NOT IN (automation, a11y, DevOps, Mobile-Testing, BackendUnitTest, NotForQA)) AND (parent = EMPTY OR parent != HIR-3779) AND issueType IN (Bug, Task) AND status = Done ORDER BY created ASC";
  const issues = fetchAllJiraIssues(jql);

  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Jira Tickets");

  sheet.clear();

  // Header row
  var rows = [["Ticket", "Type", "Priority", "Summary", "Assignee", "Reporter",
               "Created", "Stage", "Stage Transitions", "Resolved Date", "Comments", "Started", "Completed", ...STATUS_ORDER]];

  issues.forEach(function(issue) {
    const key = issue.key;
    const link = `=HYPERLINK("${JIRA_DOMAIN}/browse/${key}", "${key}")`;
    const type = issue.fields.issuetype.name;
    const priority = issue.fields.priority.name;
    const summary = issue.fields.summary || "";
    const assignee = issue.fields.assignee ? issue.fields.assignee.displayName : "Unassigned";
    const reporter = issue.fields.reporter ? issue.fields.reporter.displayName : "";
    const created = new Date(issue.fields.created);
    const stage = issue.fields.status.name;
    const resolvedDate = issue.fields.customfield_10151 ? new Date(issue.fields.customfield_10151) : null;

    const statusDurations = {};
    for (const key in Status) {
      statusDurations[Status[key]] = 0;
    };

    var started = null;
    // var ready = null;
    var completed = null;

    // Extract transitions (status changes) from changelog
    const transitions = [];
    if (issue.changelog && issue.changelog.histories) {
      let currentTime = created;
      let lastStage = stage;
      issue.changelog.histories.reverse().forEach(function(history) {
        history.items.forEach(function(item) {
          if (item.field === "status") {
            const transitionTime = new Date(history.created);
            const from_ = item.fromString;
            const to = item.toString
            lastStage = to;
            transitions.push(`${transitionTime}: ${from_} → ${to}`);

            const isInaccurate = resolvedDate && (transitionTime > resolvedDate);
            const transitionTimeBounded = isInaccurate ? resolvedDate : transitionTime;

            statusDurations[from_] += Math.max(weekdaysBetween(currentTime, transitionTimeBounded), 0);
            currentTime = transitionTimeBounded;

            if (item.toString === 'In Progress' && !started) {
              started = new Date(history.created);
            }
            // // if (item.toString === 'READY FOR PROD') {
            // //   ready = new Date(history.created);
            // // }
            if (item.toString === 'Done') {
              completed = isInaccurate ? resolvedDate : new Date(history.created);
            }
          }
        });
        if (!started) {
          started = created;
        }
      });
      statusDurations[lastStage] += weekdaysBetween(currentTime, new Date())
    }
    const statusDurationsList = [];
    for (const key of STATUS_ORDER) {
      statusDurationsList.push(statusDurations[key]);
    }
    
    var transitionsFormatted = transitions.join("\n");

    // Extract comments with mentions
    const comments = [];
    if (issue.fields.comment && issue.fields.comment.comments) {
      issue.fields.comment.comments.forEach(function(comment) {
        var textParts = [];

        // Jira comment body is nested, we need to handle different node types
        comment.body.content.forEach(function(block) {
          block.content?.forEach(function(c) {
            if (c.type === "text") {
              textParts.push(c.text);
            } else if (c.type === "mention") {
              // Mentions are special nodes
              textParts.push(c.attrs.text + " ");
            } else if (c.type === "emoji") {
              textParts.push(c.attrs.shortName);
            }
          });
        });

        comments.push(
          comment.author.displayName +
          " (" + comment.created + "): " +
          textParts.join("")
        );
      });
    }
    const commentsFormatted = comments.join("\n---\n");

    rows.push([link, type, priority, summary, assignee, reporter, created, stage, transitionsFormatted, resolvedDate, commentsFormatted, started, completed, ...statusDurationsList]);
  });

  sheet.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
}

function buildBottleneckReport() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const jiraSheet = ss.getSheetByName("Jira Tickets");
  const outSheet = ss.getSheetByName("Bottlenecks and Workflow Efficiency") 
                    || ss.insertSheet("Bottlenecks and Workflow Efficiency");

  // Read data
  const data = jiraSheet.getDataRange().getValues();
  const header = data.shift(); // remove first row (headers)

  // Column indexes
  const col = {};
  header.forEach((h,i) => col[h.trim()] = i);

  // Helper to get month name & year
  function monthKey(date) {
    return Utilities.formatDate(new Date(date), ss.getSpreadsheetTimeZone(), "MMMM yyyy");
  }

  // Group by month: { "April 2025": [ {phaseValues}, ...] }
  const grouped = {};
  data.forEach(row => {
    // assumes ticket creation date is in a column named "Completed"
    const completedDate = new Date(row[col["Created"]]);
    const mKey = monthKey(completedDate);

    if (!grouped[mKey]) grouped[mKey] = [];

    // Map Jira statuses to phases
    const planning    = Number(row[col["Todo"]]) || 0;
    const development = Number(row[col["In Progress"]]) || 0;
    const codeReview  = Number(row[col["Code review"]]) || 0;
    const testing     = (Number(row[col["Ready FOR QA"]]) || 0) + (Number(row[col["In QA"]]) || 0);
    const release     = (Number(row[col["READY FOR PROD"]]) || 0) + (Number(row[col["In QA (Prod)"]]) || 0);

    grouped[mKey].push({
      "Planning": planning, 
      "Development": development, 
      "Code Review": codeReview, 
      "Testing": testing, 
      "Release": release
    });
  });

  // Compute avg/min/max for each month & phase
  const phases = ["Planning","Development","Code Review","Testing","Release"];
  const output = [];
  output.push([
    "Month",
    ...phases.flatMap(p => [
      p, null, null
    ])
  ]);
  output.push([
    null,
    ...phases.flatMap(p => [
      "Avg", "Min","Max"
    ])
  ])

  for (const [month, rows] of Object.entries(grouped)) {
    const rowOut = [month];
    phases.forEach(p => {
      const vals = rows.map(r => r[p]);
      const avg = vals.reduce((a,b) => a + b, 0) / vals.length;
      const min = Math.min(...vals);
      const max = Math.max(...vals);
      rowOut.push(avg, min, max);
    });
    output.push(rowOut);
  }

  // Clear and write
  outSheet.clearContents();
  outSheet.getRange(1,1,output.length,output[0].length).setValues(output);
}

// function buildCycleTimeReport() {
//   const ss = SpreadsheetApp.getActiveSpreadsheet();
//   const jiraSheet = ss.getSheetByName("Jira Tickets");
//   const outSheet = ss.getSheetByName("Cycle Time") 
//                     || ss.insertSheet("Cycle Time");

//   // Read Jira Tickets data
//   const data = jiraSheet.getDataRange().getValues();
//   const header = data.shift();

//   // Column indexes
//   const col = {};
//   header.forEach((h, i) => col[h.trim()] = i);

//   // Helper to get "Month Year" string
//   function monthKey(date) {
//     return Utilities.formatDate(new Date(date), ss.getSpreadsheetTimeZone(), "MMMM yyyy");
//   }

//   // Group tickets by month
//   const grouped = {};
//   data.forEach(row => {
//     const createdDate = new Date(row[col["Created"]]);  
//     const mKey = monthKey(createdDate);

//     if (!grouped[mKey]) grouped[mKey] = [];

//     // Cycle Time = all phases except Todo
//     const cycleTime =
//       (Number(row[col["In Progress"]]) || 0) +
//       (Number(row[col["Code review"]]) || 0) +
//       (Number(row[col["Ready FOR QA"]]) || 0) +
//       (Number(row[col["In QA"]]) || 0) +
//       (Number(row[col["READY FOR PROD"]]) || 0) +
//       (Number(row[col["In QA (Prod)"]]) || 0);

//     grouped[mKey].push(cycleTime);
//   });

//   // Build output table
//   const output = [["Month", "Cycle Time Avg", "Cycle Time Min", "Cycle Time Max"]];

//   for (const [month, vals] of Object.entries(grouped)) {
//     const avg = vals.reduce((a, b) => a + b, 0) / vals.length;
//     const min = Math.min(...vals);
//     const max = Math.max(...vals);
//     output.push([month, avg, min, max]);
//   }

//   // Clear and write results
//   outSheet.clearContents();
//   outSheet.getRange(1, 1, output.length, output[0].length).setValues(output);
// }

function buildCycleTimeReport() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const jiraSheet = ss.getSheetByName("Jira Tickets");
  const outSheet =
    ss.getSheetByName("Cycle Time") || ss.insertSheet("Cycle Time");

  // Read Jira Tickets data
  const data = jiraSheet.getDataRange().getValues();
  const header = data.shift();

  // Column indexes
  const col = {};
  header.forEach((h, i) => (col[h.trim()] = i));

  // Helper to get "Month Year" string
  function monthKey(date) {
    return Utilities.formatDate(
      new Date(date),
      ss.getSpreadsheetTimeZone(),
      "MMMM yyyy"
    );
  }

  // Normalize priority (keep simple buckets)
  function mapPriority(p) {
    const val = (p || "").toString().toLowerCase();
    if (val.includes("low")) return "Low";
    if (val.includes("medium")) return "Medium";
    if (val.includes("high")) return "High";
    return "Unspecified";
  }

  // Group tickets by month
  const grouped = {};
  const overall = {
    count: 0,
    cycleTimes: [],
    priorities: { Low: [], Medium: [], High: [], Unspecified: [] },
  };

  data.forEach((row) => {
    const type = (row[col["Type"]] || "").toString().toLowerCase();
    if (type !== "task") return; // filter only Task/Sub-task

    const createdDate = new Date(row[col["Created"]]);
    if (!createdDate || isNaN(createdDate)) return;
    const mKey = monthKey(createdDate);

    if (!grouped[mKey]) {
      grouped[mKey] = {
        cycleTimes: [],
        count: 0,
        priorities: { Low: [], Medium: [], High: [], Unspecified: [] },
      };
    }

    // Cycle Time = all phases except Todo
    const cycleTime =
      (Number(row[col["In Progress"]]) || 0) +
      (Number(row[col["Code review"]]) || 0) +
      (Number(row[col["Ready FOR QA"]]) || 0) +
      (Number(row[col["In QA"]]) || 0) +
      (Number(row[col["READY FOR PROD"]]) || 0) +
      (Number(row[col["In QA (Prod)"]]) || 0);

    const priority = mapPriority(row[col["Priority"]]);

    // Per month
    grouped[mKey].cycleTimes.push(cycleTime);
    grouped[mKey].count++;
    grouped[mKey].priorities[priority].push(cycleTime);

    // Overall
    overall.count++;
    overall.cycleTimes.push(cycleTime);
    overall.priorities[priority].push(cycleTime);
  });

  function avg(arr) {
    return arr.length > 0
      ? arr.reduce((a, b) => a + b, 0) / arr.length
      : 0;
  }

  // Build output table
  const output = [
    [
      "Month",
      "Ticket Count",
      "Cycle Time Avg",
      "Cycle Time Min",
      "Cycle Time Max",
      "Low Priority Count",
      "Low Priority Avg",
      "Medium Priority Count",
      "Medium Priority Avg",
      "High Priority Count",
      "High Priority Avg",
    ],
  ];

  for (const [month, info] of Object.entries(grouped)) {
    const avgCycle = avg(info.cycleTimes);
    const minCycle = Math.min(...info.cycleTimes);
    const maxCycle = Math.max(...info.cycleTimes);

    const row = [
      month,
      info.count,
      avgCycle,
      minCycle,
      maxCycle,
      info.priorities.Low.length,
      avg(info.priorities.Low),
      info.priorities.Medium.length,
      avg(info.priorities.Medium),
      info.priorities.High.length,
      avg(info.priorities.High),
    ];
    output.push(row);
  }

  // Add an "Overall" row at the bottom
  // output.push([
  //   "Overall",
  //   overall.count,
  //   avg(overall.cycleTimes),
  //   Math.min(...overall.cycleTimes),
  //   Math.max(...overall.cycleTimes),
  //   overall.priorities.Low.length,
  //   avg(overall.priorities.Low),
  //   overall.priorities.Medium.length,
  //   avg(overall.priorities.Medium),
  //   overall.priorities.High.length,
  //   avg(overall.priorities.High),
  // ]);

  // Clear and write results
  outSheet.clearContents();
  outSheet
    .getRange(1, 1, output.length, output[0].length)
    .setValues(output);
}

// function buildBugsDetectionReport() {
//   const ss = SpreadsheetApp.getActiveSpreadsheet();
//   const jiraSheet = ss.getSheetByName("Jira Tickets");
//   const outSheet =
//     ss.getSheetByName("Bugs Detection and Resolution") ||
//     ss.insertSheet("Bugs Detection and Resolution");

//   const data = jiraSheet.getDataRange().getValues();
//   const header = data.shift();

//   // Map header -> index
//   const col = {};
//   header.forEach((h, i) => (col[h.trim()] = i));

//   // Adjust these names to match your sheet headers
//   const TYPE_COL = col["Issue Type"] || col["Type"] || col["issuetype"];
//   const PRIORITY_COL = col["Priority"] || col["priority"];
//   const CREATED_COL = col["Created"];
//   const RESOLVED_COL = col["Completed"]; // use your custom field if present

//   function monthKey(date) {
//     return Utilities.formatDate(new Date(date), ss.getSpreadsheetTimeZone(), "MMMM yyyy");
//   }

//   // Collect all priorities we see for dynamic columns
//   const prioritiesSet = new Set();
//   const grouped = {}; // {month: {count:0, priorities:{}, resolutionTimes:[]}}
//   const cutoff = new Date("2025-04-01");

//   data.forEach((row) => {
//     const type = row[TYPE_COL];
//     if (!type || type.toString().toLowerCase() !== "bug") return;

//     const created = new Date(row[CREATED_COL]);
//     if (!created || isNaN(created) || created < cutoff) return;
//     const mKey = monthKey(created);

//     if (!grouped[mKey]) grouped[mKey] = { count: 0, priorities: {}, resolutionTimes: [] };

//     grouped[mKey].count++;

//     // priority counts
//     const priority = (row[PRIORITY_COL] || "Unspecified").toString();
//     prioritiesSet.add(priority);
//     grouped[mKey].priorities[priority] = (grouped[mKey].priorities[priority] || 0) + 1;

//     // resolution time in days
//     const resolved = new Date(row[RESOLVED_COL]);
//     if (resolved && !isNaN(resolved)) {
//       const diffDays = (resolved - created) / (1000 * 60 * 60 * 24);
//       grouped[mKey].resolutionTimes.push(diffDays);
//     }
//   });

//   const priorities = Array.from(prioritiesSet);

//   // Header row
//   const headerRow = [
//     "Month",
//     "Total Bugs",
//     ...priorities.map((p) => `${p} Priority Bugs`),
//     "Avg Resolution Time (days)",
//   ];

//   const output = [headerRow];

//   for (const [month, info] of Object.entries(grouped)) {
//     const avgRes =
//       info.resolutionTimes.length > 0
//         ? info.resolutionTimes.reduce((a, b) => a + b, 0) / info.resolutionTimes.length
//         : 0;
//     const row = [month, info.count];

//     // Priority counts in consistent column order
//     priorities.forEach((p) => row.push(info.priorities[p] || 0));

//     row.push(avgRes);
//     output.push(row);
//   }

//   // Write to sheet
//   outSheet.clearContents();
//   outSheet.getRange(1, 1, output.length, output[0].length).setValues(output);
// }

function buildBugsDetectionReport() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const jiraSheet = ss.getSheetByName("Jira Tickets");
  const outSheet =
    ss.getSheetByName("Bugs Detection and Resolution") ||
    ss.insertSheet("Bugs Detection and Resolution");

  const data = jiraSheet.getDataRange().getValues();
  const header = data.shift();

  // Map header -> index
  const col = {};
  header.forEach((h, i) => (col[h.trim()] = i));

  // Adjust these names to match your sheet headers
  const TYPE_COL = col["Issue Type"] || col["Type"] || col["issuetype"];
  const PRIORITY_COL = col["Priority"] || col["priority"];
  const CREATED_COL = col["Created"];
  const RESOLVED_COL = col["Completed"]; // or "Resolved" if that’s your column name

  function monthKey(date) {
    return Utilities.formatDate(
      new Date(date),
      ss.getSpreadsheetTimeZone(),
      "MMMM yyyy"
    );
  }

  // Normalize Jira priorities into 3 buckets
  function mapPriority(p) {
    const val = (p || "").toString().toLowerCase();
    if (val.includes("low")) return "Low";
    if (val.includes("medium")) return "Medium";
    if (val.includes("high")) return "High";
    return "Unspecified";
  }

  const grouped = {}; // {month: {count:0, priorities:{Low:count}, resolutionTimes:{Low:[..]}, overall:[]}}
  const cutoff = new Date("2025-04-01");

  data.forEach((row) => {
    const type = row[TYPE_COL];
    if (!type || type.toString().toLowerCase() !== "bug") return;

    const created = new Date(row[CREATED_COL]);
    if (!created || isNaN(created) || created < cutoff) return;
    const mKey = monthKey(created);

    if (!grouped[mKey]) {
      grouped[mKey] = {
        count: 0,
        priorities: { Low: 0, Medium: 0, High: 0, Unspecified: 0 },
        resolutionTimes: { Low: [], Medium: [], High: [], Unspecified: [] },
      };
    }

    grouped[mKey].count++;

    // normalize priority
    const priority = mapPriority(row[PRIORITY_COL]);
    grouped[mKey].priorities[priority]++;

    // resolution time in days
    const resolved = new Date(row[RESOLVED_COL]);
    if (resolved && !isNaN(resolved)) {
      const diffDays = weekdaysBetween(created, resolved);
      grouped[mKey].resolutionTimes[priority].push(diffDays);
    }
  });

  // Build header
  const headerRow = [
    "Month",
    "Total Bugs",
    "Low Priority Bugs",
    "Medium Priority Bugs",
    "High Priority Bugs",
    "Avg Resolution Time (Overall)",
    "Avg Resolution Time (Low)",
    "Avg Resolution Time (Medium)",
    "Avg Resolution Time (High)",
  ];

  const output = [headerRow];

  for (const [month, info] of Object.entries(grouped)) {
    // Overall average
    const allResTimes = [
      ...info.resolutionTimes.Low,
      ...info.resolutionTimes.Medium,
      ...info.resolutionTimes.High,
      ...info.resolutionTimes.Unspecified,
    ];
    const avgOverall =
      allResTimes.length > 0
        ? allResTimes.reduce((a, b) => a + b, 0) / allResTimes.length
        : 0;

    // Priority-specific averages
    function avg(arr) {
      return arr.length > 0 ? arr.reduce((a, b) => a + b, 0) / arr.length : 0;
    }

    const row = [
      month,
      info.count,
      info.priorities.Low,
      info.priorities.Medium,
      info.priorities.High,
      avgOverall,
      avg(info.resolutionTimes.Low),
      avg(info.resolutionTimes.Medium),
      avg(info.resolutionTimes.High),
    ];

    output.push(row);
  }

  // Write to sheet
  outSheet.clearContents();
  outSheet
    .getRange(1, 1, output.length, output[0].length)
    .setValues(output);
}


const runWorkflow = () => {
  getDetailedJiraIssues();
  console.log("====Generating Reports====")
  buildBottleneckReport();
  buildCycleTimeReport();
  buildBugsDetectionReport();
  console.log("====Reports Generated====")
}
