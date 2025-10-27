import { SPFI } from "@pnp/sp";
import { getSP, LIBRARY_NAMES } from "./spService";
import { WebPartContext } from "@microsoft/sp-webpart-base";
import "@pnp/sp/files";
import "@pnp/sp/folders";
import '@pnp/sp/items/get-all';
import '@pnp/sp/webs';

export interface IMaterial {
  Id: number;
  Title: string;
  CourseId: number;
  SessionId?: number;
  FileUrl: string;
  FileType: string;
  UploadedBy: {
    Title: string;
    EMail: string;
  };
  Created: string;
  Modified: string;
}

export class MaterialService {
  private sp: SPFI;

  constructor(context: WebPartContext) {
    this.sp = getSP(context);
  }

  /**
   * Get materials for a course
   */
  public async getMaterialsByCourse(courseId: number): Promise<IMaterial[]> {
    return await (this.sp.web.lists
      .getByTitle(LIBRARY_NAMES.COURSE_MATERIALS)
      .items as any)
      .filter(`CourseId eq ${courseId}`)
      .select("*", "File", "UploadedBy/Title", "UploadedBy/EMail")
      .expand("File", "UploadedBy")
      .get();
  }

  /**
   * Get materials for a specific session
   */
  public async getMaterialsBySession(sessionId: number): Promise<IMaterial[]> {
    return await (this.sp.web.lists
      .getByTitle(LIBRARY_NAMES.COURSE_MATERIALS)
      .items as any)
      .filter(`SessionId eq ${sessionId}`)
      .select("*", "File", "UploadedBy/Title", "UploadedBy/EMail")
      .expand("File", "UploadedBy")
      .get();
  }

  /**
   * Upload a new material file
   */
  public async uploadMaterial(courseId: number, sessionId: number | null, file: File): Promise<IMaterial> {
    const library = this.sp.web.lists.getByTitle(LIBRARY_NAMES.COURSE_MATERIALS);

    // Create folder structure path
    const folderPath = `CourseMaterials/${courseId}${sessionId ? '/Sessions/' + sessionId : ''}`;

    // Ensure folder (use folders.addUsingPath or ensureFolder but typings vary; use REST-friendly approach)
    await (this.sp.web.getFolderByServerRelativePath(folderPath) as any).add();

    // Upload file using add method on files (cast to any for typing)
    const result = await (library.rootFolder.folders.getByUrl(folderPath).files as any).add(file.name, file, true);

    // Update metadata
    await (result.file.listItemAllFields as any).update({
      Title: file.name,
      CourseId: courseId,
      SessionId: sessionId,
      FileType: file.type
    });

    // Get the updated item
    const item = await (result.file.listItemAllFields as any).select(
      "*",
      "File",
      "UploadedBy/Title",
      "UploadedBy/EMail"
    ).expand("File", "UploadedBy")();

    return item as unknown as IMaterial;
  }

  /**
   * Delete a material
   */
  public async deleteMaterial(materialId: number): Promise<void> {
    await this.sp.web.lists
      .getByTitle(LIBRARY_NAMES.COURSE_MATERIALS)
      .items
      .getById(materialId)
      .delete();
  }

  /**
   * Get download URL for a material
   */
  public async getMaterialDownloadUrl(materialId: number): Promise<string> {
    const item = await this.sp.web.lists
      .getByTitle(LIBRARY_NAMES.COURSE_MATERIALS)
      .items
      .getById(materialId)
      .select("File/ServerRelativeUrl")
      .expand("File")();

    return item.File.ServerRelativeUrl;
  }
}