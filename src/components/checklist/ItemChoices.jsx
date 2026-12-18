import { useState } from 'react';
import { TextInput, SelectInput } from '../form/Inputs';
import { CheckList } from '../form/Choices';
import {
  CHECKLIST_ITEMS, MAX_ITEM_NAME, MAX_OTHER_ITEMS, REQUESTABLE_ITEMS, cleanItemName, listedName, orderChecked,
} from '../../features/forms/checklistForm';

const OTHER = '__other__';

/**
 * IN / OUT: the form's tick boxes, plus anything else named by hand (a Wi-Fi
 * adapter). An added item shows as a ticked box of its own; unticking it
 * takes it off.
 */
export function CheckedItems({ value = [], onChange, id }) {
  const [draft, setDraft] = useState('');
  const others = value.filter((name) => !listedName(name));
  const full = others.length >= MAX_OTHER_ITEMS;

  const add = () => {
    const name = cleanItemName(draft);
    if (!name) return;
    onChange(orderChecked([...value, name]));
    setDraft('');
  };

  return (
    <div className="ff-items-other">
      <CheckList value={value} onChange={(next) => onChange(orderChecked(next))} options={[...CHECKLIST_ITEMS, ...others]} />
      {!full && (
        <div className="ff-other-add">
          <TextInput
            id={id ? `${id}-other` : undefined}
            value={draft}
            maxLength={MAX_ITEM_NAME}
            placeholder="Something else? e.g. Wi-Fi adapter"
            aria-label="Other item"
            onChange={setDraft}
            onKeyDown={(event) => {
              if (event.key === 'Enter') { event.preventDefault(); add(); }
            }}
          />
          <button type="button" className="ff-add" onClick={add} disabled={!cleanItemName(draft)}>
            Add item
          </button>
        </div>
      )}
    </div>
  );
}

/**
 * One request line's item: the form's list, or "Other (type it)" for anything
 * else, which opens a box to name it.
 */
export function RequestItem({ row, setRow, index }) {
  const listed = listedName(row.item ?? '', REQUESTABLE_ITEMS);
  const other = row.other === true || (Boolean(row.item) && !listed);

  return (
    <>
      <SelectInput
        value={other ? OTHER : (listed ?? '')}
        onChange={(choice) => (choice === OTHER
          ? setRow({ ...row, item: listed ? '' : row.item, other: true })
          : setRow({ ...row, item: choice, other: false }))}
        options={[...REQUESTABLE_ITEMS, { value: OTHER, label: 'Other (type it)' }]}
        placeholder="Choose an item…"
        aria-label={`Item ${index + 1}`}
      />
      {other && (
        <TextInput
          value={row.item}
          maxLength={MAX_ITEM_NAME}
          placeholder="Name it, e.g. Wi-Fi adapter"
          aria-label={`Other item ${index + 1}`}
          onChange={(item) => setRow({ ...row, item, other: true })}
        />
      )}
    </>
  );
}
