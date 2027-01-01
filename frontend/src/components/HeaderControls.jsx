import ThemeToggle from './ThemeToggle';
import { ToolSwitcherButton } from './ToolSwitcher';

/** The controls that close every tool header: switch tool, then light/dark. */
const HeaderControls = ({ compact = false }) => (
  <>
    <ToolSwitcherButton compact={compact} />
    <ThemeToggle compact />
  </>
);

export default HeaderControls;
