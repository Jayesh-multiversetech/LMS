export type ViewMode = 'grid' | 'list';
export type SortField = 'title' | 'category' | 'duration' | 'author';
export type SortDirection = 'asc' | 'desc';

export interface ViewState {
  mode: ViewMode;
  sortField: SortField;
  sortDirection: SortDirection;
}

export const sortCourses = <T extends { [key: string]: any }>(
  items: T[],
  field: SortField,
  direction: SortDirection
): T[] => {
  return [...items].sort((a, b) => {
    let valueA = field === 'author' ? a.Author.Title : a[field.charAt(0).toUpperCase() + field.slice(1)];
    let valueB = field === 'author' ? b.Author.Title : b[field.charAt(0).toUpperCase() + field.slice(1)];

    if (typeof valueA === 'string') valueA = valueA.toLowerCase();
    if (typeof valueB === 'string') valueB = valueB.toLowerCase();

    if (valueA < valueB) return direction === 'asc' ? -1 : 1;
    if (valueA > valueB) return direction === 'asc' ? 1 : -1;
    return 0;
  });
};