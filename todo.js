const fs = require('fs');
const path = require('path');
const ExcelJS = require('exceljs');

const FILE = path.join(__dirname, 'todos.xlsx');

// Load todos from Excel
async function loadData() {
    try {
        if (!fs.existsSync) return [];
        const workbook = new ExcelJS.Workbook(); // define workbook here
        await workbook.xlsx.readFile(FILE);
        const sheet = workbook.getWorksheet('Todos');
        if (!sheet) return [];
        const todos = [];
        sheet.eachRow((row, rowNumber) => {
            if (rowNumber === 1) return; // skip header
            const taskCell = row.getCell(1).value;
            const doneCell = row.getCell(2).value;
            const createdCell = row.getCell(3).value;

            const task = taskCell ? String(taskCell) : '';
            let done = false;
            if (doneCell === true || String(doneCell).toLowerCase() === 'true' || String(doneCell) === '1') done = true;

            let createdAt = null;
            if (createdCell instanceof Date) createdAt = createdCell;
            else if (createdCell) {
                // try parse if it's a string
                const parsed = new Date(String(createdCell));
                if (!Number.isNaN(parsed.getTime())) createdAt = parsed;
            }

            todos.push({ task, done, createdAt });
        });

        return todos;
    } catch (error) {
        console.error('Error loading todos:', error.message);
        return [];
    }
}

async function saveTodos(todos) {
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('Todos');

    // Columns and widths
    sheet.columns = [
        { header: 'Task', key: 'task', width: 60 },
        { header: 'Done', key: 'done', width: 12 },
        { header: 'Created At', key: 'createdAt', width: 22 },
    ];

    // Header styling
    const headerRow = sheet.getRow(1);
    headerRow.eachCell(cell => {
        cell.font = { bold: true, color: { argb: 'FFFFFFFF' } };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1F4E78' } }; // dark blue
        cell.alignment = { vertical: 'middle', horizontal: 'center' };
        cell.border = {
            top: { style: 'thin' }, left: { style: 'thin' },
            bottom: { style: 'thin' }, right: { style: 'thin' }
        };
    });

    // Add rows and style them
    todos.forEach(todo => {
        const row = sheet.addRow({
            task: todo.task,
            done: todo.done ? 'TRUE' : 'FALSE',
            createdAt: todo.createdAt instanceof Date ? todo.createdAt : (todo.createdAt ? String(todo.createdAt) : '')
        });

        // Row borders & alignment
        row.eachCell(cell => {
            cell.border = {
                top: { style: 'thin' }, left: { style: 'thin' },
                bottom: { style: 'thin' }, right: { style: 'thin' }
            };
            cell.alignment = { vertical: 'middle', horizontal: 'left', wrapText: true };
        });

        // If done -> strikethrough task and gray text; mark Done cell green
        if (todo.done) {
            const taskCell = row.getCell(1);
            taskCell.font = { strike: true, color: { argb: 'FF888888' } };
            const doneCell = row.getCell(2);
            doneCell.font = { bold: true };
            doneCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFCCFFCC' } }; // light green
        } else {
            const doneCell = row.getCell(2);
            doneCell.font = { bold: true };
            doneCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFCCCC' } }; // light red
        }
    });

    // Auto filter on header row (optional)
    sheet.autoFilter = { from: 'A1', to: `C${Math.max(1, todos.length + 1)}` };

    // Freeze header row
    sheet.views = [{ state: 'frozen', ySplit: 1 }];

    await workbook.xlsx.writeFile(FILE);
}


const [, , command, ...rest] = process.argv;
const args = rest;


(async () => {
    switch ((command || '').toLowerCase()) {
        case 'add': {
            const task = args.join(' ').trim();
            if (!task) { console.log('⚠️  Please provide a task: node todo.js add "Task name"'); process.exit(1); }
            const todos = await loadData();
            todos.push({ task, done: false, createdAt: new Date() });
            await saveTodos(todos);
            console.log(`✅ Added: "${task}"`);
            break;
        }

        case 'list': {
            const todos = await loadData();
            if (todos.length === 0) { console.log('📭 No tasks found.'); break; }
            todos.forEach((t, i) => {
                const status = t.done ? '✔' : ' ';
                const dateStr = t.createdAt ? (t.createdAt instanceof Date ? t.createdAt.toLocaleString() : t.createdAt) : '';
                console.log(`${i + 1}. [${status}] ${t.task}${dateStr ? ' — ' + dateStr : ''}`);
            });
            break;
        }

        case 'done': {
            const index = parseInt(args[0], 10) - 1;
            const todos = await loadData();
            if (isNaN(index) || index < 0 || index >= todos.length) { console.log('⚠️  Invalid task number. Usage: node todo.js done 1'); break; }
            todos[index].done = true;
            await saveTodos(todos);
            console.log(`🎉 Marked as done: "${todos[index].task}"`);
            break;
        }

        case 'delete': {
            const index = parseInt(args[0], 10) - 1;
            const todos = await loadData();
            if (isNaN(index) || index < 0 || index >= todos.length) { console.log('⚠️  Invalid task number. Usage: node todo.js delete 2'); break; }
            const removed = todos.splice(index, 1)[0];
            await saveTodos(todos);
            console.log(`🗑️  Deleted: "${removed.task}"`);
            break;
        }

        case 'help':
        case undefined:
        default:
            console.log(`
Usage:
  node todo.js add "Task name"   - Add a task
  node todo.js list              - List tasks
  node todo.js done <num>        - Mark task # as done
  node todo.js delete <num>      - Delete task #
Examples:
  node todo.js add "Learn Node"
  node todo.js list
  node todo.js done 1
`);
    }
})();