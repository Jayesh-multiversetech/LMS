import * as React from 'react';
import * as ReactDOM from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { CourseDetail } from './components/CourseDetail';

export interface ICourseDetailWebPartProps {
  courseId: number;
}

export default class CourseDetailWebPart extends BaseClientSideWebPart<ICourseDetailWebPartProps> {
  private getCourseIdFromHash(): number {
    const hash = window.location.hash;
    const match = hash.match(/#\/course\/(\d+)/);
    return match ? parseInt(match[1], 10) : this.properties.courseId;
  }

  public render(): void {
    const element: React.ReactElement = React.createElement(
      CourseDetail,
      {
        courseId: this.getCourseIdFromHash(),
        context: this.context
      }
    );

  ReactDOM.render(element, this.domElement);
  }

  protected onDispose(): void {
  ReactDOM.unmountComponentAtNode(this.domElement);
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }
}