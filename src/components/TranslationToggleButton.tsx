import { useEffect, useState } from 'react';
import { SETTINGS, UI_TEXT } from '../config';
import type { DisplayLanguage, TranslationsState } from '../types';

interface TranslationToggleButtonProps {
  value: DisplayLanguage;
  onChange: (next: DisplayLanguage) => void;
  translationsState: TranslationsState;
}

export function TranslationToggleButton({
  value,
  onChange,
  translationsState,
}: TranslationToggleButtonProps) {
  const [showUnavailableNote, setShowUnavailableNote] = useState(false);

  const isUnavailable =
    translationsState.status === 'unavailable' ||
    translationsState.status === 'empty';

  // Clear note once translations become ready
  useEffect(() => {
    if (translationsState.status === 'ready') {
      setShowUnavailableNote(false);
    }
  }, [translationsState.status]);

  if (!SETTINGS.TRANSLATION_SWITCH_ENABLED) {
    return null;
  }

  const isEnglishActive = value === 'english' && !isUnavailable;
  const displayUnavailableNote =
    showUnavailableNote || (value === 'english' && isUnavailable);

  const handleClick = () => {
    if (value === 'english') {
      setShowUnavailableNote(false);
      onChange('original');
      return;
    }

    if (isUnavailable) {
      setShowUnavailableNote(true);
      return;
    }

    setShowUnavailableNote(false);
    onChange('english');
  };

  return (
    <div className="glass-translate-wrap">
      {displayUnavailableNote && (
        <span className="text-[12px] text-[#86868b]">
          {UI_TEXT.translationSwitch.unavailableNote}
        </span>
      )}
      <button
        type="button"
        aria-pressed={isEnglishActive}
        onClick={handleClick}
        className={`glass-translate-btn ${
          isEnglishActive ? 'glass-translate-btn-active' : ''
        }`}
      >
        {isEnglishActive
          ? UI_TEXT.translationSwitch.showOriginal
          : UI_TEXT.translationSwitch.translateToEnglish}
      </button>
    </div>
  );
}
