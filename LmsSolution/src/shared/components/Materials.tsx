import * as React from 'react';
import { useState, useEffect, useRef, useMemo, useCallback } from 'react';
import { usePermissions } from '../contexts/PermissionContext';
import {
  makeStyles,
  shorthands,
  mergeClasses,
  Table,
  TableHeader,
  TableRow,
  TableHeaderCell,
  TableBody,
  TableCell,
  Button,
  Dialog,
  DialogTrigger,
  DialogSurface,
  DialogTitle,
  DialogContent,
  DialogBody,
  DialogActions,
  Input,
  Label,
  tokens
} from '@fluentui/react-components';
import { 
  DocumentRegular, 
  DeleteRegular, 
  ArrowDownloadRegular as DownloadRegular, 
  AddRegular,
  DocumentPdfRegular,
  DocumentPrintRegular as DocumentPowerpointRegular
} from '@fluentui/react-icons';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { MaterialService, IMaterial } from '../../services/materialService';
import { LoadingState } from './LoadingState';
import { EmptyState } from './EmptyState';
import { ErrorState } from './ErrorState';
import { ConfirmDialog } from './ConfirmDialog';

interface IMaterialsProps {
  context: WebPartContext;
  courseId: number;
  sessionId?: number;
  overridePermissions?: boolean;
  isTrainer?: boolean;
}

const useStyles = (makeStyles({
  container: {
    display: 'flex',
    flexDirection: 'column',
    ...shorthands.gap(tokens.spacingVerticalXL),
  },
  table: {
    width: '100%',
  },
  fileIcon: {
    fontSize: tokens.fontSizeBase500,
    ...shorthands.margin(0, tokens.spacingHorizontalS, 0, 0),
  },
  fileCell: {
    display: 'flex',
    alignItems: 'center',
  },
  actions: {
    display: 'flex',
    ...shorthands.gap(tokens.spacingHorizontalS),
  },
  dropZone: {
    ...shorthands.border('2px', 'dashed', tokens.colorNeutralStroke1),
    ...shorthands.borderRadius(tokens.borderRadiusMedium),
    ...shorthands.padding(tokens.spacingVerticalXL),
    textAlign: 'center',
    cursor: 'pointer',
    ':hover': {
      borderColor: tokens.colorNeutralStroke1Hover,
      backgroundColor: tokens.colorNeutralBackground1Hover,
    },
  },
  dragActive: {
    borderColor: tokens.colorBrandStroke1,
    backgroundColor: tokens.colorBrandBackground2,
  }
} as any)) as any;

export const Materials: React.FC<IMaterialsProps> = ({
  context,
  courseId,
  sessionId,
  overridePermissions = false,
}) => {
  const { permissions } = usePermissions();
  const canManageMaterials = overridePermissions || permissions?.canManageCourses;
  const styles = useStyles();
  const [materials, setMaterials] = useState<IMaterial[]>([]);
  const [isLoading, setIsLoading] = useState(true);
  const [error, setError] = useState<string | null>(null);
  const [isDragging, setIsDragging] = useState(false);
  const [isUploading, setIsUploading] = useState(false);
  const fileInputRef = useRef<HTMLInputElement>(null);

  const materialService = useMemo(() => new MaterialService(context), [context]);

  const loadMaterials = useCallback(async () => {
    try {
      setIsLoading(true);
      const data = sessionId
        ? await materialService.getMaterialsBySession(sessionId)
        : await materialService.getMaterialsByCourse(courseId);
      setMaterials(data);
      setError(null);
    } catch (err) {
      setError('Failed to load materials');
      console.error('Error loading materials:', err);
    } finally {
      setIsLoading(false);
    }
  }, [courseId, sessionId, materialService]);

  useEffect(() => {
    loadMaterials();
  }, [loadMaterials]);

  const getFileIcon = (fileType: string) => {
    if (fileType.includes('pdf')) return <DocumentPdfRegular />;
  if (fileType.includes('word')) return <DocumentRegular />;
  if (fileType.includes('excel') || fileType.includes('sheet')) return <DocumentRegular />;
    if (fileType.includes('powerpoint')) return <DocumentPowerpointRegular />;
    return <DocumentRegular />;
  };

  const handleFileSelect = async (files: FileList) => {
    if (!files.length) return;

    setIsUploading(true);
    try {
      const uploadPromises = Array.from(files).map(file =>
        materialService.uploadMaterial(courseId, sessionId || null, file)
      );

      const newMaterials = await Promise.all(uploadPromises);
      setMaterials(prev => [...prev, ...newMaterials]);
    } catch (err) {
      setError('Failed to upload file(s)');
      console.error('Upload error:', err);
    } finally {
      setIsUploading(false);
    }
  };

  const handleDrop = (e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging(false);
    handleFileSelect(e.dataTransfer.files);
  };

  const handleDelete = async (materialId: number) => {
    try {
      await materialService.deleteMaterial(materialId);
      setMaterials(prev => prev.filter(m => m.Id !== materialId));
    } catch (err) {
      setError('Failed to delete material');
      console.error('Delete error:', err);
    }
  };

  const handleDownload = async (materialId: number) => {
    try {
      const url = await materialService.getMaterialDownloadUrl(materialId);
      window.open(url, '_blank');
    } catch (err) {
      setError('Failed to download material');
      console.error('Download error:', err);
    }
  };

  if (isLoading) {
    return <LoadingState message="Loading materials..." />;
  }

  if (error) {
    return <ErrorState message={error} onRetry={loadMaterials} />;
  }

  return (
    <div className={`lms-template ${styles.container}`}>
      {canManageMaterials && (
        <div className={styles.header}>
          <input
            type="file"
            ref={fileInputRef}
            style={{ display: 'none' }}
            multiple
            onChange={e => e.target.files && handleFileSelect(e.target.files)}
          />
          <div
            className={`${styles.dropZone} ${isDragging ? styles.dragActive : ''}`}
            onDragOver={e => {
              e.preventDefault();
              setIsDragging(true);
            }}
            onDragLeave={() => setIsDragging(false)}
            onDrop={handleDrop}
            onClick={() => fileInputRef.current?.click()}
          >
            <AddRegular />
            <div>Drop files here or click to upload</div>
            {isUploading && <LoadingState message="Uploading..." size="tiny" />}
          </div>
        </div>
      )}

      {materials.length === 0 ? (
        <EmptyState
          title="No Materials Available"
          message={canManageMaterials ? "Upload materials for your learners" : "No materials have been added yet"}
          icon={<DocumentRegular />}
        />
      ) : (
        <Table className={styles.table}>
          <TableHeader>
            <TableRow>
              <TableHeaderCell>Name</TableHeaderCell>
              <TableHeaderCell>Uploaded By</TableHeaderCell>
              <TableHeaderCell>Date</TableHeaderCell>
              <TableHeaderCell>Actions</TableHeaderCell>
            </TableRow>
          </TableHeader>
          <TableBody>
            {materials.map(material => (
              <TableRow key={material.Id}>
                <TableCell className={styles.fileCell}>
                  <span className={styles.fileIcon}>
                    {getFileIcon(material.FileType)}
                  </span>
                  {material.Title}
                </TableCell>
                <TableCell>{material.UploadedBy.Title}</TableCell>
                <TableCell>
                  {new Date(material.Created).toLocaleDateString()}
                </TableCell>
                <TableCell>
                  <div className={styles.actions}>
                    <Button
                      icon={<DownloadRegular />}
                      onClick={() => handleDownload(material.Id)}
                    >
                      Download
                    </Button>
                    {canManageMaterials && (
                      <ConfirmDialog
                        title="Delete Material"
                        onConfirm={() => handleDelete(material.Id)}
                        trigger={
                          <Button
                            icon={<DeleteRegular />}
                            appearance="subtle"
                          >
                            Delete
                          </Button>
                        }
                      >
                        Are you sure you want to delete this material?
                      </ConfirmDialog>
                    )}
                  </div>
                </TableCell>
              </TableRow>
            ))}
          </TableBody>
        </Table>
      )}
    </div>
  );
};