import { ComponentFixture, TestBed } from '@angular/core/testing';

import { ConvertingPage } from './converting-page';

describe('ConvertingPage', () => {
  let component: ConvertingPage;
  let fixture: ComponentFixture<ConvertingPage>;

  beforeEach(async () => {
    await TestBed.configureTestingModule({
      imports: [ConvertingPage]
    })
    .compileComponents();

    fixture = TestBed.createComponent(ConvertingPage);
    component = fixture.componentInstance;
    await fixture.whenStable();
  });

  it('should create', () => {
    expect(component).toBeTruthy();
  });
});
