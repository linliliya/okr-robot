window.productionMilestones = [
  { label: '大纲提交', date: 'outlineDate', state: 'outlineState' },
  { label: '脚本提交', date: 'scriptDate', state: 'scriptState' },
  { label: '视频提交', date: 'videoDate', state: 'videoState' },
  { label: '视频确认', date: 'confirmDate', state: 'confirmState' },
  { label: '上线', date: 'expectedPublishDate', state: 'publishState' }
];

// Display only one publication event when the expected and actual dates coincide.
window.productionMilestoneRows = function (item) {
  const commercial = item.type === '商单';
  const rows = [];
  for (const milestone of window.productionMilestones) {
    const date = item[milestone.date];
    const state = commercial ? item[milestone.state] || '待完成' : '';
    if (milestone.date !== 'expectedPublishDate') {
      if (commercial) rows.push({ label: milestone.label, date, state });
      continue;
    }

    if (state === '不涉及') {
      rows.push({ label: '发布', date: null, state });
      continue;
    }
    const actual = item.publishDate;
    if (date && date === actual) {
      rows.push({ label: '预期/实际发布', date, state });
      continue;
    }
    if (date || (commercial && !actual)) rows.push({ label: '预期发布', date, state });
    if (actual) rows.push({ label: '实际发布', date: actual, state });
  }
  return rows;
};
