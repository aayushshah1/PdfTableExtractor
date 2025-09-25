# Contributing to PDF Table Extractor

## Development Setup
1. Fork the repository
2. Create a virtual environment
3. Install development dependencies: `pip install -r requirements-dev.txt`
4. Run tests: `python -m pytest`

## Code Style
- Follow PEP 8
- Use type hints where possible
- Add docstrings to all functions
- Keep functions under 50 lines when possible

## Testing
- Add tests for new features
- Ensure all tests pass before submitting PR
- Test on multiple PDF formats if possible

## Git Workflow

### Creating a Pull Request
1. Create a feature branch: `git checkout -b feature/your-feature-name`
2. Make your changes and commit them with descriptive messages
3. Push to your fork: `git push origin feature/your-feature-name`
4. Create a pull request on GitHub

### Adding Changes to an Existing PR
If you need to make additional commits after creating a PR:
- Simply push new commits to the same branch
- The PR will automatically update with your new commits
- Add a comment explaining the changes
- No need to create a new PR

### Commit Messages
- Use clear, descriptive commit messages
- Start with a verb in present tense (e.g., "Add", "Fix", "Update")
- Keep the first line under 50 characters
- Add detailed description if needed

For more detailed Git workflow guidance, see [GIT_WORKFLOW_GUIDE.md](GIT_WORKFLOW_GUIDE.md).
