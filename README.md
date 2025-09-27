# Todo CLI with ExcelJS

A **Node.js command-line Todo app** that stores tasks in an Excel file (`todos.xlsx`) with:

- Add, list, mark done, and delete tasks
- Excel file automatically created with bold headers and color-coded status
- Created At column to track task timestamps
- Styled cells with ExcelJS for a professional look

## Usage

```bash
# Add a task
node todo.js add "Learn Node"

# List all tasks
node todo.js list

# Mark task #1 as done
node todo.js done 1

# Delete task #2
node todo.js delete 2
