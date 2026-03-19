# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

**CC-TEST** is a collection of interactive web games and projects. Currently contains a two-player Tic Tac Toe game.

- Repository: https://github.com/theTrucksGuy/CC-TEST
- Tech stack: Vanilla HTML, CSS, and JavaScript

## Architecture

Each game is a single self-contained HTML file with embedded CSS and JavaScript. This approach keeps things simple and requires no build process.

### Current Project Structure
- `tictactoe.html` - Two-player Tic Tac Toe game with score tracking

## How to Run

Open any `.html` file directly in a browser. No build step or development server required.

## Development Workflow

1. **Make changes** to HTML/CSS/JavaScript in the `.html` files
2. **Test locally** by opening the file in a browser
3. **Commit with clean messages** describing the feature/fix
4. **Push to GitHub** - changes will be automatically synced

### Git Commands
```bash
# Check status
git status

# Stage changes
git add <file>

# Commit with message
git commit -m "Brief description of change"

# Push to GitHub
git push origin master
```

## Code Style

- Use vanilla JavaScript (no frameworks unless necessary)
- Self-contained files: keep CSS and JS inline in HTML when possible
- Use semantic HTML and descriptive class names
- Keep functions focused and readable

## Adding New Games/Projects

Create a new `.html` file in the root directory with the same structure:
- Single file with embedded `<style>` and `<script>`
- Self-initializing JavaScript (no external build process)
- Descriptive HTML/CSS comments for complex sections

## Notes

- The user prefers clean, descriptive commit messages and regular pushes to GitHub for backup
- All project history is tracked on GitHub at: https://github.com/theTrucksGuy/CC-TEST
