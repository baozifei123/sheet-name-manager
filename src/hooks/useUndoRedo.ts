import { useCallback, useReducer } from 'react';

interface UndoState<T> {
  past: T[];
  present: T;
  future: T[];
}

type UndoAction<T> =
  | { type: 'COMMIT'; updater: T | ((prev: T) => T); maxHistory: number }
  | { type: 'UNDO' }
  | { type: 'REDO' }
  | { type: 'RESET'; next: T };

function undoReducer<T>(state: UndoState<T>, action: UndoAction<T>): UndoState<T> {
  switch (action.type) {
    case 'COMMIT': {
      const nextPresent =
        typeof action.updater === 'function'
          ? (action.updater as (prev: T) => T)(state.present)
          : action.updater;
      if (Object.is(nextPresent, state.present)) {
        return state;
      }
      const nextPast = [...state.past.slice(-(action.maxHistory - 1)), state.present];
      return {
        past: nextPast,
        present: nextPresent,
        future: [],
      };
    }
    case 'UNDO': {
      if (state.past.length === 0) return state;
      const previous = state.past[state.past.length - 1];
      return {
        past: state.past.slice(0, -1),
        present: previous,
        future: [state.present, ...state.future],
      };
    }
    case 'REDO': {
      if (state.future.length === 0) return state;
      const next = state.future[0];
      return {
        past: [...state.past, state.present],
        present: next,
        future: state.future.slice(1),
      };
    }
    case 'RESET':
      return {
        past: [],
        present: action.next,
        future: [],
      };
  }
}

/**
 * Pure reducer-based undo/redo hook safe under React 19 StrictMode (never calls nested setState).
 */
export function useUndoRedo<T>(initialValue: T, maxHistory = 40) {
  const [state, dispatch] = useReducer(undoReducer<T>, {
    past: [],
    present: initialValue,
    future: [],
  });

  const commit = useCallback(
    (updater: T | ((prev: T) => T)) => {
      dispatch({ type: 'COMMIT', updater, maxHistory });
    },
    [maxHistory],
  );

  const undo = useCallback(() => dispatch({ type: 'UNDO' }), []);
  const redo = useCallback(() => dispatch({ type: 'REDO' }), []);
  const reset = useCallback((next: T) => dispatch({ type: 'RESET', next }), []);

  return {
    present: state.present,
    canUndo: state.past.length > 0,
    canRedo: state.future.length > 0,
    commit,
    undo,
    redo,
    reset,
  };
}
