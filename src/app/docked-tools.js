/**
 * Tools that open docked beside the grid instead of over it, so the sheet stays visible and usable
 * while they are open. Kept in a module of its own, with no other imports, so that any dialog can
 * read it whatever its place in the load order.
 */
import ne from "react";

/**
 * Modes drawn in the dock. A tool listed here must work without a backdrop and without trapping
 * focus: it reads `DockedToolContext` and, when docked, leaves `aria-modal` off and lets Tab leave.
 */
const dockedToolModes = new Set([
  "search",
  "goToSpecial",
  "tracePrecedents",
  "traceDependents",
  "numberFormat",
  "cellStyle",
  "comments",
  "hyperlink",
  "validation",
  "conditional",
  "themes",
  "sort",
  "populationFilter",
  "names",
  "formulaWatches",
]);

/**
 * Docked tools that describe and change the current selection. They take a snapshot of the
 * workbook and the selection when they are drawn and refuse to apply to anything else, so they are
 * redrawn from scratch whenever either changes, and stay open after applying.
 */
const selectionFollowingToolModes = new Set([
  "numberFormat",
  "cellStyle",
  "comments",
  "hyperlink",
  "conditional",
  "themes",
]);

/**
 * `false` for a tool shown as a dialog. For a docked tool, `{ keepFocus }`: `keepFocus` is true
 * when the tool was redrawn because the user moved on in the grid, and must not take focus.
 */
const DockedToolContext = ne.createContext(false);

/**
 * Focus for a tool as it appears and disappears. As a dialog: focus moves into it, and returns to
 * where it was when the dialog closes. Docked: the same on opening, but a tool redrawn to follow
 * the selection leaves focus where the user put it, and closing only hands focus back when
 * nothing else has it.
 */
function useToolInitialFocus(findTarget) {
  const dockedTool = ne.useContext(DockedToolContext);
  ne.useEffect(() => {
    if (dockedTool && dockedTool.keepFocus) return;
    const previousElement = document.activeElement;
    findTarget()?.focus();
    return () => {
      if (
        dockedTool &&
        document.activeElement &&
        document.activeElement !== document.body
      )
        return;
      previousElement?.isConnected && previousElement.focus();
    };
  }, []);
}

export {
  DockedToolContext,
  dockedToolModes,
  selectionFollowingToolModes,
  useToolInitialFocus,
};
