Office.onReady(() => {
  Office.actions.associate("validateNames", validateNames);
});

function validateNames(event) {
  const item = Office.context.mailbox.item;

  Promise.all([
    getRecipients(item),
    getBodyText(item)
  ])
  .then(([recipients, body]) => {
    const issues = findNameMismatches(recipients, body);

    if (issues.length > 0) {
      event.completed({
        allowEvent: false,
        errorMessage: "Possible name mismatch: " + issues.join(", ")
      });
    } else {
      event.completed({ allowEvent: true });
    }
  })
  .catch(err => {
    console.error("Error:", err);
    event.completed({ allowEvent: true }); // fail open
  });
}

// ------------------------------
// Recipient extraction
// ------------------------------
function getRecipients(item) {
  return new Promise((resolve, reject) => {
    item.to.getAsync(toResult => {
      if (toResult.status !== Office.AsyncResultStatus.Succeeded) {
        reject(toResult.error);
        return;
      }

      item.cc.getAsync(ccResult => {
        if (ccResult.status !== Office.AsyncResultStatus.Succeeded) {
          reject(ccResult.error);
          return;
        }

        const names = [
          ...toResult.value.map(r => r.displayName),
          ...ccResult.value.map(r => r.displayName)
        ];

        resolve(names);
      });
    });
  });
}

// ------------------------------
// Body extraction
// ------------------------------
function getBodyText(item) {
  return new Promise((resolve, reject) => {
    item.body.getAsync(Office.CoercionType.Text, result => {
      if (result.status !== Office.AsyncResultStatus.Succeeded) {
        reject(result.error);
        return;
      }
      resolve(result.value);
    });
  });
}

// ------------------------------
// Normalization
// ------------------------------
function normalize(name) {
  return name.toLowerCase().replace(/[^a-z]/g, "");
}

// ------------------------------
// Fuzzy matching
// ------------------------------
function similarity(a, b) {
  const distance = levenshtein(a, b);
  return 1 - distance / Math.max(a.length, b.length);
}

function levenshtein(a, b) {
  const matrix = [];

  for (let i = 0; i <= b.length; i++) matrix[i] = [i];
  for (let j = 0; j <= a.length; j++) matrix[0][j] = j;

  for (let i = 1; i <= b.length; i++) {
    for (let j = 1; j <= a.length; j++) {
      matrix[i][j] = Math.min(
        matrix[i - 1][j] + 1,
        matrix[i][j - 1] + 1,
        matrix[i - 1][j - 1] + (a[j - 1] === b[i - 1] ? 0 : 1)
      );
    }
  }

  return matrix[b.length][a.length];
}

// ------------------------------
// Mismatch detection
// ------------------------------
function findNameMismatches(recipients, body) {
  const issues = [];
  const words = body.split(/\s+/);

  recipients.forEach(name => {
    const normName = normalize(name);
    let foundMatch = false;

    words.forEach(word => {
      const normWord = normalize(word);
      if (normWord.length < 3) return;

      const score = similarity(normName, normWord);
      if (score >= 0.8) {
        foundMatch = true;
      }
    });

    if (!foundMatch) {
      issues.push(name);
    }
  });

  return issues;
}
