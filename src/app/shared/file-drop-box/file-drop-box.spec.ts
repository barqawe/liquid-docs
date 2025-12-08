import { ComponentFixture, TestBed } from '@angular/core/testing';

import { FileDropBox } from './file-drop-box';

describe('FileDropBox', () => {
  let component: FileDropBox;
  let fixture: ComponentFixture<FileDropBox>;

  beforeEach(async () => {
    await TestBed.configureTestingModule({
      imports: [FileDropBox]
    })
    .compileComponents();

    fixture = TestBed.createComponent(FileDropBox);
    component = fixture.componentInstance;
    await fixture.whenStable();
  });

  it('should create', () => {
    expect(component).toBeTruthy();
  });
});
