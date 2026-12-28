export namespace LibMenu {

  export type MenuItem = [string, () => void];

  export interface Menu {
    title: string,
    items: MenuStructureItem[]
  }

  export type MenuStructureItem = MenuItem | Menu | "---"

  let uiReference = SpreadsheetApp.getUi();

  export function BuildMenu(prefix: string, menuStructure: MenuStructureItem, parentMenu: GoogleAppsScript.Base.Menu | null) {

    if (parentMenu == null && !(menuStructure as Menu).items) {
      throw new Error("Malformed JSON structure; root item must be a Menu")
    }

    if (menuStructure === "---") {
      parentMenu?.addSeparator();
    }
    else if ((menuStructure as Menu).items) {
      const itemMenu = menuStructure as Menu;
      const newMenu = uiReference.createMenu(itemMenu.title);

      itemMenu.items.forEach(item => {
        BuildMenu(prefix, item, newMenu)
      })

      if (parentMenu == null) {
        return newMenu
      }

      parentMenu.addSubMenu(newMenu);
    }
    else {
      const [title, func] = menuStructure as MenuItem;
      parentMenu?.addItem(title, prefix + func.name)
    }

  }

}