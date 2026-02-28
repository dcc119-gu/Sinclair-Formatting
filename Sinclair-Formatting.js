function onOpen() {
  DocumentApp.getUi()
    .createMenu('Interview Formatter')
    .addItem('Format Interview', 'formatInterview')
    .addToUi();
}

function formatInterview() {
  const doc = DocumentApp.getActiveDocument();
  const body = doc.getBody();
  let paragraphs = body.getParagraphs();

  // Tracks whether we are in an "Interviewer" block so that
  // paragraphs between Interviewer and Interviewee are bolded.
  let inInterviewerBlock = false;

  for (let i = 0; i < paragraphs.length; i++) {
    let para = paragraphs[i];
    let text = para.getText();

    if (!text) {
      continue;
    }

    let speakerType = null;
    let keyword = '';

    if (text.indexOf('Interviewer') !== -1) {
      speakerType = 'interviewer';
      keyword = 'Interviewer';
    } else if (text.indexOf('Interviewee') !== -1) {
      speakerType = 'interviewee';
      keyword = 'Interviewee';
    }

    // Non-speaker lines: bold only if we are between Interviewer and Interviewee.
    if (!speakerType) {
      para.setBold(inInterviewerBlock);
      continue;
    }

    // Ensure the speaker label starts the paragraph by splitting if needed.
    let keywordIndex = text.indexOf(keyword);
    if (keywordIndex > 0) {
      const before = text.substring(0, keywordIndex).trimEnd();
      const after = text.substring(keywordIndex).trimStart();

      para.editAsText().setText(before);
      body.insertParagraph(i + 1, after);

      // Refresh references so we operate on the new paragraph that starts with the keyword.
      paragraphs = body.getParagraphs();
      i += 1;
      para = paragraphs[i];
      text = para.getText();
    }

    // Ensure a blank paragraph before each speaker line.
    if (i > 0) {
      const prev = paragraphs[i - 1];
      if (prev.getText().trim() !== '') {
        body.insertParagraph(i, '');
        paragraphs = body.getParagraphs();
        i += 1;
        para = paragraphs[i];
        text = para.getText();
      }
    }

    if (speakerType === 'interviewer') {
      // "Interviewer" line: label + colon + the rest of the paragraph are bold.
      formatSpeakerLine(para, 'Interviewer', true);
      inInterviewerBlock = true;
    } else {
      // "Interviewee" line: only the "Interviewee:" label is bold,
      // text after stays unbolded until the next "Interviewer".
      formatSpeakerLine(para, 'Interviewee', false);
      inInterviewerBlock = false;
    }
  }
}

/**
 * Ensures the speaker keyword has a colon after it and applies bold formatting.
 * For interviewer lines, the entire line after the keyword is bold.
 * For interviewee lines, only the "Interviewee:" label is bold.
 */
function formatSpeakerLine(para, keyword, boldRestOfParagraph) {
  const textElement = para.editAsText();
  let text = textElement.getText();
  const originalIndex = text.indexOf(keyword);

  if (originalIndex === -1) {
    return;
  }

  let endOfKeyword = originalIndex + keyword.length;

  // Ensure a colon immediately after the keyword.
  if (text.charAt(endOfKeyword) !== ':') {
    textElement.insertText(endOfKeyword, ':');
    text = textElement.getText();
  }

  // Recalculate indices after the possible colon insertion.
  const labelStart = text.indexOf(keyword);
  const labelEndOfWord = labelStart + keyword.length - 1;
  const colonIndex = labelEndOfWord + 1; // the ":" character

  // Clear any existing bold on this line.
  textElement.setBold(false);

  // Bold the keyword plus the colon (e.g. "Interviewer:" or "Interviewee:").
  textElement.setBold(labelStart, colonIndex, true);

  // Optionally bold the rest of the paragraph (for interviewer lines).
  if (boldRestOfParagraph && colonIndex + 1 < text.length) {
    textElement.setBold(colonIndex + 1, text.length - 1, true);
  }
}